"""샘플 주문서 3개(+재고표) → 통합 엑셀 1개 검증.  실행: .venv/bin/python -m pytest -q"""
import datetime as dt
import io
import json
import sys
from pathlib import Path

import pytest
from openpyxl import load_workbook

ROOT = Path(__file__).resolve().parents[1]
sys.path.insert(0, str(ROOT))

from kit import notify  # noqa: E402
from kit.consolidate import build_workbook, classify, collect, read_table  # noqa: E402
from kit.pipeline import run_daily  # noqa: E402
from kit.storage import LocalFolder  # noqa: E402
from make_samples import make  # noqa: E402

DAY = dt.date(2026, 12, 13)
ORDER_FILES = ["스마트스토어_주문.csv", "쿠팡.csv", "자사몰_주문.xlsx"]


@pytest.fixture()
def sample_dir(tmp_path):
    return make(tmp_path / "in")


def _files(d, names=None):
    names = names or sorted(p.name for p in Path(d).iterdir())
    return [(n, (Path(d) / n).read_bytes()) for n in names]


# ── 읽기·정규화 ────────────────────────────────────────────
def test_read_each_format(sample_dir):
    h, rows = read_table("쿠팡.csv", (sample_dir / "쿠팡.csv").read_bytes())  # cp949
    assert h[2] == "품목" and len(rows) == 5
    h, rows = read_table("자사몰_주문.xlsx", (sample_dir / "자사몰_주문.xlsx").read_bytes())  # 제목줄 건너뜀
    assert h[3] == "제품명" and len(rows) == 4
    assert classify(read_table("재고.xlsx", (sample_dir / "재고.xlsx").read_bytes())[0]) == "stock"
    for n in ORDER_FILES:
        assert classify(read_table(n, (sample_dir / n).read_bytes())[0]) == "orders"


def test_three_orders_merge_values(sample_dir):
    res = collect(_files(sample_dir, ORDER_FILES))
    assert len(res.orders) == 12            # 5 + 4(중복 1 제거) + 3(합계행 제외)
    assert res.duplicates == 1
    assert res.total_qty == 23
    assert res.total_amount == 304000       # 108,000 + 139,000 + 57,000
    ch = res.by("채널")
    assert ch["스마트스토어"]["금액"] == 108000   # 채널 열 없음 → 파일명에서
    assert ch["쿠팡"]["금액"] == 139000           # 금액 열 없음 → 단가×수량
    assert ch["자사몰"]["금액"] == 57000
    dates = {o["주문일"] for o in res.orders}
    assert dates == {dt.date(2026, 12, 12), dt.date(2026, 12, 13)}  # 2026.12.12 / datetime 모두 정규화
    assert {s.rows_used for s in res.sources} == {5, 4, 3}


def test_stock_red_lights(sample_dir):
    res = collect(_files(sample_dir))
    status = {s["상품명"]: (s["예상잔여"], s["상태"]) for s in res.stock_status()}
    assert status == {"수분크림": (3, "부족"), "선크림": (0, "품절"), "립밤": (26, "정상"),
                      "클렌징폼": (10, "정상"), "핸드크림": (1, "부족"), "앰플": (0, "품절")}
    assert len(res.red_items) == 4


# ── 통합 엑셀 1개 ──────────────────────────────────────────
def test_three_files_to_one_workbook(sample_dir):
    res = collect(_files(sample_dir))
    wb = load_workbook(io.BytesIO(build_workbook(res, DAY)))
    assert wb.sheetnames == ["요약", "주문_통합", "재고_빨간불", "검수"]

    ws = wb["주문_통합"]
    assert [c.value for c in ws[1]] == ["주문일", "주문번호", "채널", "상품명", "수량", "단가", "금액", "출처파일"]
    data = [r for r in ws.iter_rows(min_row=2, max_row=13, values_only=True)]
    assert len(data) == 12 and sum(r[6] for r in data) == 304000
    assert {r[7] for r in data} == set(ORDER_FILES)
    assert ws["G14"].value == "=SUBTOTAL(9,G2:G13)"
    assert ws["G2"].number_format == '#,##0"원"'

    st = wb["재고_빨간불"]
    assert st["A2"].value in ("선크림", "앰플")              # 품절이 맨 위
    assert st["D2"].value.startswith("=SUMIFS(주문_통합!$E$2:$E$13")
    assert st["F2"].value == '=IF(E2<=0,"품절",IF(E2<C2,"부족","정상"))'
    rules = [r.formula[0] for rng in st.conditional_formatting for r in rng.rules]
    assert '$F2="품절"' in rules and '$F2="부족"' in rules     # 수식 기반 조건부 서식(빨간불)

    sm = wb["요약"]
    assert "2026-12-13" in sm["A1"].value
    assert sm["E5"].value == "=SUM(주문_통합!G2:G13)"
    assert sm["A9"].value == "쿠팡"                            # 매출 큰 채널부터

    au = wb["검수"]
    names = [au.cell(row=r, column=1).value for r in range(4, 8)]
    assert set(names) == set(ORDER_FILES) | {"재고.xlsx"}
    assert wb.calculation.fullCalcOnLoad is True


def test_workbook_without_stock_file(sample_dir):
    """재고표 없이 주문서 3개만 와도 엑셀 1개는 반드시 나온다."""
    wb = load_workbook(io.BytesIO(build_workbook(collect(_files(sample_dir, ORDER_FILES)), DAY)))
    assert "재고표가 입력 폴더에 없어" in wb["재고_빨간불"]["A2"].value


def test_broken_file_does_not_stop_run(sample_dir):
    files = _files(sample_dir, ORDER_FILES) + [("깨진파일.xlsx", b"not a zip"), ("메모.csv", "아무말,잡담\n1,2\n".encode())]
    res = collect(files)
    assert len(res.orders) == 12
    kinds = {s.name: s.kind for s in res.sources}
    assert kinds["깨진파일.xlsx"] == "error" and kinds["메모.csv"] == "unknown"


# ── 하루치 파이프라인 (Azure Function 이 호출하는 그 함수) ───────────
def test_run_daily_end_to_end(sample_dir, tmp_path):
    out = tmp_path / "out"
    rep = run_daily(LocalFolder(str(sample_dir), str(out)), run_date=DAY, report_mode="dryrun",
                    outbox=str(out / "outbox"))
    xlsx = out / "통합주문_20261213.xlsx"
    assert xlsx.exists() and rep["location"] == str(xlsx)
    assert sorted(p.name for p in out.glob("*.xlsx")) == ["통합주문_20261213.xlsx"]   # 결과는 1개
    assert rep["orders"] == 12 and rep["amount"] == 304000 and len(rep["red_items"]) == 4
    html = (out / "outbox" / "report_2026-12-13.html").read_text(encoding="utf-8")
    assert "재고 빨간불 4건" in html and "304,000원" in html
    saved = json.loads((out / "outbox" / "report_2026-12-13.json").read_text(encoding="utf-8"))
    assert saved["orders"] == 12
    # 원본은 그대로
    assert sorted(p.name for p in sample_dir.iterdir()) == sorted(ORDER_FILES + ["재고.xlsx"])


def test_local_folder_refuses_same_in_out(sample_dir):
    with pytest.raises(ValueError):
        LocalFolder(str(sample_dir), str(sample_dir)).save_output("x.xlsx", b"x")


def test_graph_payload_shape(sample_dir):
    res = collect(_files(sample_dir))
    from kit.consolidate import report_dict
    rep = report_dict(res, DAY, "통합주문_20261213.xlsx")
    body = notify.build_graph_message(rep, b"PK\x03\x04dummy", "recipient-a, recipient-b", None)
    msg = body["message"]
    assert [r["emailAddress"]["address"] for r in msg["toRecipients"]] == ["recipient-a", "recipient-b"]
    assert msg["attachments"][0]["@odata.type"] == "#microsoft.graph.fileAttachment"
    assert msg["subject"].startswith("[주문 자동정리] 2026-12-13 주문 12건 · 매출 304,000원 · 재고 빨간불 4건")
    big = notify.build_graph_message(rep, b"x" * (notify.GRAPH_ATTACH_LIMIT + 1), "recipient-a", "https://blob/x")
    assert "attachments" not in big["message"]                  # 3MB 초과 → 링크만


# ── Azure Function 정의 ──────────────────────────────────────
def test_schedule_kst_to_utc():
    fa = pytest.importorskip("function_app")
    assert fa.SCHEDULE_KST == "0 0 7 * * *"
    assert fa.kst_to_utc_cron("0 0 7 * * *") == "0 0 22 * * *"
    assert fa.kst_to_utc_cron("0 30 10 * * *") == "0 30 1 * * *"
    assert fa.kst_to_utc_cron("0 0 7 * * 1-5") == "0 0 22 * * 0-4"   # 평일 07시 KST


def test_function_app_registers_timer_and_http(monkeypatch, sample_dir, tmp_path):
    pytest.importorskip("azure.functions")
    import function_app as fa
    fns = {f.get_function_name(): f for f in fa.app.get_functions()}
    assert set(fns) == {"daily_orders", "run_now"}
    trig = fns["daily_orders"].get_trigger()
    assert trig.type == "timerTrigger" and trig.schedule == "%DAILY_SCHEDULE%"

    # 타이머 함수 본문을 실제로 실행 (로컬 저장소 + dryrun)
    monkeypatch.setenv("ORDERS_SOURCE", "local")
    monkeypatch.setenv("ORDERS_IN_DIR", str(sample_dir))
    monkeypatch.setenv("ORDERS_OUT_DIR", str(tmp_path / "fn_out"))
    monkeypatch.setenv("REPORT_MODE", "dryrun")
    monkeypatch.setenv("REPORT_OUTBOX", str(tmp_path / "fn_out" / "outbox"))

    class T:
        past_due = False
    fns["daily_orders"].get_user_function()(T())
    assert len(list((tmp_path / "fn_out").glob("통합주문_*.xlsx"))) == 1

    import azure.functions as func
    req = func.HttpRequest(method="POST", url="/api/run_now", params={"date": "2026-12-13"}, body=b"")
    resp = fns["run_now"].get_user_function()(req)
    assert resp.status_code == 200 and json.loads(resp.get_body())["amount"] == 304000


# ── 수식 독립 재계산 (openpyxl 은 계산을 안 하므로 formulas 엔진으로 엑셀처럼 계산해 대조) ──
def test_formulas_recalculate_like_excel(sample_dir, tmp_path):
    formulas = pytest.importorskip("formulas")
    out = tmp_path / "o"
    run_daily(LocalFolder(str(sample_dir), str(out)), run_date=DAY, report_mode="dryrun", outbox=str(out / "ob"))
    sol = formulas.ExcelModel().loads(str(out / "통합주문_20261213.xlsx")).finish().calculate()
    val = {}
    for k, v in sol.items():
        if "!" in k and hasattr(v, "value"):
            sh, cell = k.rsplit("!", 1)
            val[(sh.split("]")[-1].strip("'").upper(), cell.upper())] = v.value[0][0]
    g = lambda sh, c: val[(sh.upper(), c)]  # noqa: E731
    assert g("요약", "A5") == 12 and g("요약", "C5") == 23 and g("요약", "E5") == 304000 and g("요약", "G5") == 4
    st = {g("재고_빨간불", f"A{r}"): (g("재고_빨간불", f"E{r}"), g("재고_빨간불", f"F{r}")) for r in range(2, 8)}
    assert st["선크림"] == (0, "품절") and st["수분크림"] == (3, "부족") and st["립밤"] == (26, "정상")
    assert [g("검수", f"G{r}") for r in range(4, 8) if ("검수".upper(), f"G{r}") in val and g("검수", f"G{r}")] \
        .count("OK") == 3                                         # 주문서 3개 모두 원본 금액과 일치
