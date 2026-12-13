"""주문서 취합 엔진 — openpyxl 만 사용 (Azure Functions Python 3.11 / 로컬 3.9+ 공통)

입력  : 여러 주문서(CSV·XLSX, 채널마다 열 이름 다름) + 재고표(선택) — 모두 (파일명, bytes) 형태
출력  : 통합 엑셀 1개 (bytes) + 리포트용 요약 dict
시트  : 요약 · 주문_통합 · 재고_빨간불 · 검수

원칙
  - 원본은 읽기만 한다. 결과는 새 파일.
  - 판단(품절/부족)은 수식 + 조건부 서식으로 넣어 고객이 숫자를 고치면 자동 갱신.
  - 같은 값을 파이썬으로도 계산해 리포트 메일·테스트에 쓴다(openpyxl 은 수식을 계산하지 않음).
"""
from __future__ import annotations

import csv
import datetime as dt
import io
import re
from collections import OrderedDict, defaultdict
from dataclasses import dataclass, field
from typing import Dict, Iterable, List, Optional, Tuple

from openpyxl import Workbook, load_workbook
from openpyxl.formatting.rule import FormulaRule
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter
from openpyxl.worksheet.datavalidation import DataValidation

# ── 표준 열 · 별칭 (고객마다 다른 열 이름은 여기에만 추가) ─────────────────
ORDER_COLS = ["주문일", "주문번호", "채널", "상품명", "수량", "단가", "금액", "출처파일"]
ORDER_ALIASES = {
    "주문일": ["주문일", "주문일자", "주문일시", "결제일", "날짜", "일자", "order_date", "date"],
    "주문번호": ["주문번호", "주문id", "주문코드", "order_id", "orderno", "order_no"],
    "채널": ["채널", "판매처", "쇼핑몰", "몰", "판매채널", "channel", "store"],
    "상품명": ["상품명", "품목", "품명", "제품", "제품명", "상품", "item", "product"],
    "수량": ["수량", "주문수량", "개수", "qty", "quantity"],
    "단가": ["단가", "판매가", "가격", "price", "unit_price"],
    "금액": ["금액", "매출", "결제금액", "주문금액", "합계", "총액", "amount", "total"],
}
STOCK_ALIASES = {
    "상품명": ORDER_ALIASES["상품명"],
    "현재재고": ["현재재고", "재고", "재고수량", "재고량", "stock", "on_hand"],
    "안전재고": ["안전재고", "최소재고", "기준재고", "적정재고", "min_stock", "safety_stock"],
}

# ── 디자인 시스템 (남색 헤더 · 신호등 3색 · 원화 쉼표) ────────────────────
NAVY = "1F3A5F"
HEAD_FILL = PatternFill("solid", fgColor=NAVY)
HEAD_FONT = Font(bold=True, color="FFFFFF")
TITLE_FONT = Font(bold=True, size=16, color=NAVY)
KPI_FONT = Font(bold=True, size=20, color=NAVY)
RED_FILL = PatternFill("solid", fgColor="F8D7DA")
RED_FONT = Font(bold=True, color="9C0006")
YELLOW_FILL = PatternFill("solid", fgColor="FFF3CD")
GREEN_FILL = PatternFill("solid", fgColor="D4EDDA")
TOTAL_FILL = PatternFill("solid", fgColor="E8EEF5")
INPUT_FILL = PatternFill("solid", fgColor="FFE699")
THIN = Side(style="thin", color="D0D7DE")
BORDER = Border(top=THIN, bottom=THIN, left=THIN, right=THIN)
WON = '#,##0"원"'
INT = "#,##0"


# ══════════════════════ 읽기 · 정규화 ══════════════════════
def _key(s) -> str:
    return re.sub(r"[\s_\-()/.]", "", str(s or "")).lower()


def map_header(header: List, aliases: Dict[str, List[str]]) -> Dict[str, int]:
    norm = [_key(h) for h in header]
    idx: Dict[str, int] = {}
    for std, names in aliases.items():
        for n in names:
            k = _key(n)
            if k in norm:
                idx[std] = norm.index(k)
                break
    return idx


def to_number(v):
    if v is None or v == "":
        return None
    if isinstance(v, bool):
        return int(v)
    if isinstance(v, (int, float)):
        return v
    s = re.sub(r"[^\d.\-]", "", str(v))
    if s in ("", "-", ".", "-."):
        return None
    f = float(s)
    return int(f) if f.is_integer() else f


def to_date(v) -> Optional[dt.date]:
    if v is None or v == "":
        return None
    if isinstance(v, dt.datetime):
        return v.date()
    if isinstance(v, dt.date):
        return v
    if isinstance(v, (int, float)) and 20000 < v < 80000:  # 엑셀 일련번호
        return dt.date(1899, 12, 30) + dt.timedelta(days=int(v))
    m = re.match(r"(\d{4})[-./년\s]*(\d{1,2})[-./월\s]*(\d{1,2})", str(v).strip())
    if m:
        return dt.date(int(m.group(1)), int(m.group(2)), int(m.group(3)))
    return None


def _decode_csv(data: bytes) -> str:
    for enc in ("utf-8-sig", "cp949", "euc-kr"):
        try:
            return data.decode(enc)
        except UnicodeDecodeError:
            continue
    raise ValueError("CSV 인코딩을 읽을 수 없음 (utf-8 / cp949 아님)")


def read_table(name: str, data: bytes) -> Tuple[List, List[List]]:
    """CSV/XLSX bytes → (헤더, 행들). 헤더는 위 10줄 중 글자 칸이 가장 많은 줄(제목줄 건너뜀)."""
    low = name.lower()
    if low.endswith(".csv"):
        rows = [r for r in csv.reader(io.StringIO(_decode_csv(data)))]
    elif low.endswith((".xlsx", ".xlsm")):
        wb = load_workbook(io.BytesIO(data), read_only=True, data_only=True)
        ws = wb.worksheets[0]
        rows = [list(r) for r in ws.iter_rows(values_only=True)]
        wb.close()
    else:
        raise ValueError(f"지원하지 않는 형식: {name} (csv/xlsx/xlsm 만)")
    rows = [r for r in rows if any(c not in (None, "") for c in r)]
    if not rows:
        return [], []
    best = max(range(min(10, len(rows))),
               key=lambda i: sum(isinstance(c, str) and c.strip() != "" for c in rows[i]))
    return rows[best], rows[best + 1:]


def classify(header: List) -> str:
    """헤더만 보고 'orders' / 'stock' / 'unknown' 판정."""
    o = map_header(header, ORDER_ALIASES)
    s = map_header(header, STOCK_ALIASES)
    if "현재재고" in s and "상품명" in s and "수량" not in o:
        return "stock"
    if "상품명" in o and ("수량" in o or "금액" in o):
        return "orders"
    return "unknown"


def _channel_from_name(name: str) -> str:
    stem = re.sub(r"\.[^.]+$", "", name.split("/")[-1])
    return re.sub(r"[_\-\s]*(주문서|주문|orders?)[_\-\s]*\d*$", "", stem, flags=re.I) or stem


@dataclass
class SourceStat:
    name: str
    kind: str
    rows_in: int = 0
    rows_used: int = 0
    amount: float = 0
    note: str = ""


@dataclass
class Result:
    orders: List[Dict] = field(default_factory=list)
    stock: List[Dict] = field(default_factory=list)
    sources: List[SourceStat] = field(default_factory=list)
    duplicates: int = 0

    # ── 파이썬 쪽 계산 (리포트·테스트용, 엑셀 수식과 같은 규칙) ──
    @property
    def total_qty(self):
        return sum(o["수량"] or 0 for o in self.orders)

    @property
    def total_amount(self):
        return sum(o["금액"] or 0 for o in self.orders)

    def by(self, key: str) -> "OrderedDict[str, Dict]":
        agg: Dict[str, Dict] = defaultdict(lambda: {"건수": 0, "수량": 0, "금액": 0})
        for o in self.orders:
            a = agg[o[key] or "(미지정)"]
            a["건수"] += 1
            a["수량"] += o["수량"] or 0
            a["금액"] += o["금액"] or 0
        return OrderedDict(sorted(agg.items(), key=lambda kv: -kv[1]["금액"]))

    def stock_status(self) -> List[Dict]:
        """재고_빨간불 시트 수식과 같은 규칙: 잔여 = 현재재고 - 주문수량, 잔여<=0 품절, 잔여<안전재고 부족."""
        ordered = {k: v["수량"] for k, v in self.by("상품명").items()}
        out = []
        for s in self.stock:
            used = ordered.get(s["상품명"], 0)
            left = (s["현재재고"] or 0) - used
            safe = s["안전재고"] or 0
            status = "품절" if left <= 0 else ("부족" if left < safe else "정상")
            out.append({**s, "주문수량": used, "예상잔여": left, "상태": status})
        return out

    @property
    def red_items(self) -> List[Dict]:
        return [s for s in self.stock_status() if s["상태"] != "정상"]


def collect(files: Iterable[Tuple[str, bytes]]) -> Result:
    """(파일명, bytes) 목록 → 정규화된 주문/재고 + 검수 통계. 주문번호+상품명 중복은 1건만."""
    res = Result()
    seen = set()
    for name, data in files:
        try:
            header, rows = read_table(name, data)
        except Exception as e:  # 깨진 파일 하나 때문에 아침 작업 전체가 멈추지 않게
            res.sources.append(SourceStat(name, "error", note=str(e)[:200]))
            continue
        kind = classify(header)
        st = SourceStat(name, kind, rows_in=len(rows))
        res.sources.append(st)
        if kind == "stock":
            idx = map_header(header, STOCK_ALIASES)
            for r in rows:
                g = lambda k: r[idx[k]] if k in idx and idx[k] < len(r) else None  # noqa: E731
                if not g("상품명"):
                    continue
                res.stock.append({"상품명": str(g("상품명")).strip(),
                                  "현재재고": to_number(g("현재재고")) or 0,
                                  "안전재고": to_number(g("안전재고")) or 0})
                st.rows_used += 1
        elif kind == "orders":
            idx = map_header(header, ORDER_ALIASES)
            default_ch = _channel_from_name(name)
            for r in rows:
                g = lambda k: r[idx[k]] if k in idx and idx[k] < len(r) else None  # noqa: E731
                product = g("상품명")
                if product in (None, "") or str(product).strip() in ("합계", "총계", "소계"):
                    continue
                qty = to_number(g("수량")) or 0
                price = to_number(g("단가"))
                amount = to_number(g("금액"))
                if amount is None and price is not None:
                    amount = price * qty
                if price is None and amount is not None and qty:
                    price = round(amount / qty)
                order_no = str(g("주문번호") or "").strip()
                key = (order_no, str(product).strip()) if order_no else None
                if key and key in seen:
                    res.duplicates += 1
                    continue
                if key:
                    seen.add(key)
                res.orders.append({
                    "주문일": to_date(g("주문일")),
                    "주문번호": order_no,
                    "채널": str(g("채널") or default_ch).strip(),
                    "상품명": str(product).strip(),
                    "수량": qty,
                    "단가": price or 0,
                    "금액": amount or 0,
                    "출처파일": name.split("/")[-1],
                })
                st.rows_used += 1
                st.amount += amount or 0
        else:
            st.note = "주문/재고 열을 찾지 못해 건너뜀 (ALIASES 에 열 이름 추가 필요)"
    res.orders.sort(key=lambda o: (o["주문일"] or dt.date.min, o["채널"], o["주문번호"]))
    return res


# ══════════════════════ 엑셀 만들기 ══════════════════════
def _header(ws, row: int, cols: List[str], widths: Optional[List[int]] = None):
    for i, c in enumerate(cols, 1):
        cell = ws.cell(row=row, column=i, value=c)
        cell.fill, cell.font, cell.border = HEAD_FILL, HEAD_FONT, BORDER
        cell.alignment = Alignment(horizontal="center", vertical="center")
        if widths:
            ws.column_dimensions[get_column_letter(i)].width = widths[i - 1]


def _orders_sheet(wb, res: Result):
    ws = wb.create_sheet("주문_통합")
    _header(ws, 1, ORDER_COLS, [12, 16, 12, 22, 8, 12, 14, 20])
    for r, o in enumerate(res.orders, 2):
        for c, k in enumerate(ORDER_COLS, 1):
            cell = ws.cell(row=r, column=c, value=o[k])
            cell.border = BORDER
            if k == "주문일" and o[k]:
                cell.number_format = "yyyy-mm-dd"
            elif k in ("단가", "금액"):
                cell.number_format = WON
            elif k == "수량":
                cell.number_format = INT
    last = max(2, len(res.orders) + 1)
    tr = last + 1
    ws.cell(row=tr, column=4, value="합계(필터 반영)").font = Font(bold=True)
    for col in ("E", "G"):
        c = ws[f"{col}{tr}"]
        c.value = f"=SUBTOTAL(9,{col}2:{col}{last})"
        c.font, c.fill = Font(bold=True), TOTAL_FILL
        c.number_format = WON if col == "G" else INT
    ws.freeze_panes = "A2"
    ws.auto_filter.ref = f"A1:H{last}"
    return last


def _stock_sheet(wb, res: Result, last_order_row: int):
    ws = wb.create_sheet("재고_빨간불")
    cols = ["상품명", "현재재고", "안전재고", "오늘주문수량", "예상잔여", "상태"]
    _header(ws, 1, cols, [22, 11, 11, 13, 11, 10])
    n = len(res.stock)
    if n == 0:
        ws["A2"] = "재고표가 입력 폴더에 없어 빨간불 판정을 건너뜀 (상품명·현재재고·안전재고 열이 있는 파일을 넣으세요)"
        return
    # 빨간불 먼저 보이도록 파이썬 판정 기준으로 정렬 (색 기준 정렬 대체)
    order = {"품절": 0, "부족": 1, "정상": 2}
    rows = sorted(res.stock_status(), key=lambda s: (order[s["상태"]], s["예상잔여"]))
    rng_p = f"주문_통합!$D$2:$D${last_order_row}"
    rng_q = f"주문_통합!$E$2:$E${last_order_row}"
    for r, s in enumerate(rows, 2):
        ws.cell(row=r, column=1, value=s["상품명"])
        for c, k in ((2, "현재재고"), (3, "안전재고")):
            cell = ws.cell(row=r, column=c, value=s[k])
            cell.fill, cell.number_format = INPUT_FILL, INT
        ws.cell(row=r, column=4, value=f"=SUMIFS({rng_q},{rng_p},A{r})").number_format = INT
        ws.cell(row=r, column=5, value=f"=B{r}-D{r}").number_format = INT
        ws.cell(row=r, column=6, value=f'=IF(E{r}<=0,"품절",IF(E{r}<C{r},"부족","정상"))')
        for c in range(1, 7):
            ws.cell(row=r, column=c).border = BORDER
    last = n + 1
    area = f"A2:F{last}"
    ws.conditional_formatting.add(area, FormulaRule(formula=['$F2="품절"'], fill=RED_FILL, font=RED_FONT, stopIfTrue=True))
    ws.conditional_formatting.add(area, FormulaRule(formula=['$F2="부족"'], fill=YELLOW_FILL, stopIfTrue=True))
    ws.conditional_formatting.add(f"F2:F{last}", FormulaRule(formula=['$F2="정상"'], fill=GREEN_FILL))
    dv = DataValidation(type="decimal", operator="greaterThanOrEqual", formula1="0",
                        error="재고는 0 이상 숫자만 입력", showErrorMessage=True)
    ws.add_data_validation(dv)
    dv.add(f"B2:C{last}")
    ws.cell(row=last + 2, column=1, value="빨간불(품절)").font = Font(bold=True)
    ws.cell(row=last + 2, column=2, value=f'=COUNTIF(F2:F{last},"품절")')
    ws.cell(row=last + 3, column=1, value="노란불(부족)").font = Font(bold=True)
    ws.cell(row=last + 3, column=2, value=f'=COUNTIF(F2:F{last},"부족")')
    ws.cell(row=last + 4, column=1, value="노란 칸(현재재고·안전재고)을 고치면 상태가 자동으로 바뀝니다.").font = Font(color="8A94A6")
    ws.freeze_panes = "A2"


def _summary_sheet(ws, res: Result, last: int, run_date: dt.date):
    ws.title = "요약"
    ws["A1"] = f"주문 자동 정리 리포트 — {run_date:%Y-%m-%d}"
    ws["A1"].font = TITLE_FONT
    ws["A2"] = "매일 아침 자동 생성 · 숫자는 '주문_통합' 시트를 수식으로 집계 (원본 파일은 수정하지 않음)"
    ws["A2"].font = Font(color="8A94A6")
    # 주문번호가 비어 있을 수 있으니 건수는 상품명 기준
    kpis = [("총 주문건수", f"=COUNTA(주문_통합!D2:D{last})", INT),
            ("총 수량", f"=SUM(주문_통합!E2:E{last})", INT),
            ("총 매출", f"=SUM(주문_통합!G2:G{last})", WON),
            ("재고 빨간불", "=COUNTIF(재고_빨간불!F:F,\"품절\")+COUNTIF(재고_빨간불!F:F,\"부족\")", INT)]
    for i, (label, formula, fmt) in enumerate(kpis):
        col = 1 + i * 2
        ws.cell(row=4, column=col, value=label).font = Font(bold=True, color="5A6B7F")
        c = ws.cell(row=5, column=col, value=formula)
        c.font, c.number_format = KPI_FONT, fmt
    ws["G5"].font = Font(bold=True, size=20, color="9C0006")

    def table(top: int, key: str, title: str):
        ws.cell(row=top, column=1, value=title).font = Font(bold=True, size=12, color=NAVY)
        _header(ws, top + 1, [key, "건수", "수량", "매출", "비중"])
        keys = list(res.by(key).keys())
        col = "C" if key == "채널" else "D"
        first = top + 2
        for j, k in enumerate(keys):
            r = first + j
            ws.cell(row=r, column=1, value=k)
            ws.cell(row=r, column=2, value=f"=COUNTIFS(주문_통합!${col}$2:${col}${last},$A{r})").number_format = INT
            ws.cell(row=r, column=3, value=f"=SUMIFS(주문_통합!$E$2:$E${last},주문_통합!${col}$2:${col}${last},$A{r})").number_format = INT
            ws.cell(row=r, column=4, value=f"=SUMIFS(주문_통합!$G$2:$G${last},주문_통합!${col}$2:${col}${last},$A{r})").number_format = WON
            ws.cell(row=r, column=5, value=f"=IF(SUM($D${first}:$D${first + len(keys) - 1})=0,0,D{r}/SUM($D${first}:$D${first + len(keys) - 1}))").number_format = "0.0%"
            for c in range(1, 6):
                ws.cell(row=r, column=c).border = BORDER
        tr = first + len(keys)
        ws.cell(row=tr, column=1, value="합계").font = Font(bold=True)
        for c, L in ((2, "B"), (3, "C"), (4, "D")):
            cell = ws.cell(row=tr, column=c, value=f"=SUM({L}{first}:{L}{tr - 1})")
            cell.font, cell.fill = Font(bold=True), TOTAL_FILL
            cell.number_format = WON if L == "D" else INT
        return tr + 2

    nxt = table(7, "채널", "채널별 매출")
    table(nxt, "상품명", "상품별 매출")
    for col, w in zip("ABCDEFGH", [22, 10, 14, 16, 10, 4, 16, 4]):
        ws.column_dimensions[col].width = w


def _audit_sheet(wb, res: Result, last: int):
    ws = wb.create_sheet("검수")
    ws["A1"] = "검수 — 납품 전 원본과 대조 (초안은 자동, 최종 확인은 사람)"
    ws["A1"].font = Font(bold=True, size=12, color=NAVY)
    _header(ws, 3, ["원본 파일", "종류", "원본 행수", "반영 행수", "원본 금액합(파이썬)", "통합시트 금액합(수식)", "일치", "비고"],
            [26, 9, 10, 10, 18, 20, 8, 44])
    r = 4
    for s in res.sources:
        ws.cell(row=r, column=1, value=s.name.split("/")[-1])
        ws.cell(row=r, column=2, value=s.kind)
        ws.cell(row=r, column=3, value=s.rows_in)
        ws.cell(row=r, column=4, value=s.rows_used)
        if s.kind == "orders":
            ws.cell(row=r, column=5, value=s.amount).number_format = WON
            ws.cell(row=r, column=6, value=f'=SUMIFS(주문_통합!$G$2:$G${last},주문_통합!$H$2:$H${last},"{s.name.split("/")[-1]}")').number_format = WON
            ws.cell(row=r, column=7, value=f'=IF(ROUND(E{r}-F{r},0)=0,"OK","확인")')
        ws.cell(row=r, column=8, value=s.note)
        for c in range(1, 9):
            ws.cell(row=r, column=c).border = BORDER
        r += 1
    ws.conditional_formatting.add(f"G4:G{r}", FormulaRule(formula=['$G4="확인"'], fill=RED_FILL, font=RED_FONT))
    ws.cell(row=r + 1, column=1, value="중복 제거(주문번호+상품명)").font = Font(bold=True)
    ws.cell(row=r + 1, column=3, value=res.duplicates)
    ws.cell(row=r + 2, column=1, value="통합 주문 행수").font = Font(bold=True)
    ws.cell(row=r + 2, column=3, value=len(res.orders))


def build_workbook(res: Result, run_date: Optional[dt.date] = None) -> bytes:
    run_date = run_date or dt.date.today()
    wb = Workbook()
    summary = wb.active
    last = _orders_sheet(wb, res)
    _stock_sheet(wb, res, last)
    _audit_sheet(wb, res, last)
    _summary_sheet(summary, res, last, run_date)
    wb.calculation.fullCalcOnLoad = True  # 엑셀/모바일에서 열 때 수식 즉시 재계산
    buf = io.BytesIO()
    wb.save(buf)
    return buf.getvalue()


def report_dict(res: Result, run_date: dt.date, output_name: str) -> Dict:
    """메일/Logic App 으로 보낼 요약 (JSON 직렬화 가능)."""
    return {
        "date": run_date.isoformat(),
        "output": output_name,
        "orders": len(res.orders),
        "qty": res.total_qty,
        "amount": res.total_amount,
        "duplicates_removed": res.duplicates,
        "by_channel": {k: v for k, v in res.by("채널").items()},
        "red_items": [{"상품명": s["상품명"], "예상잔여": s["예상잔여"], "안전재고": s["안전재고"], "상태": s["상태"]}
                      for s in res.red_items],
        "sources": [{"name": s.name.split("/")[-1], "kind": s.kind, "rows": s.rows_used, "note": s.note}
                    for s in res.sources],
        "errors": [s.name for s in res.sources if s.kind in ("error", "unknown")],
    }
