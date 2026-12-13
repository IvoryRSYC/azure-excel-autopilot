"""리허설용 샘플 주문서 3개 + 재고표 1개 생성 (채널마다 열 이름·인코딩·형식이 다른 실제 상황 재현)

  스마트스토어_주문.csv  UTF-8(BOM), 채널 열 없음 → 파일명에서 채널 추출
  쿠팡.csv              CP949, 금액 열 없음(단가×수량), 날짜 2026.12.12 형식, 중복 1행
  자사몰_주문.xlsx       제목줄·빈줄 뒤 헤더, '판매처'·'제품명' 별칭, 단가 없음, 맨 아래 '합계' 행
  재고.xlsx             상품명·현재재고·안전재고
사용: python3 make_samples.py [폴더=samples]
"""
import csv
import datetime as dt
import sys
from pathlib import Path

from openpyxl import Workbook


def make(d="samples"):
    d = Path(d)
    d.mkdir(parents=True, exist_ok=True)
    with open(d / "스마트스토어_주문.csv", "w", encoding="utf-8-sig", newline="") as f:
        w = csv.writer(f)
        w.writerow(["주문일자", "주문번호", "상품명", "수량", "판매가", "결제금액"])
        w.writerows([
            ["2026-12-12", "SS-001", "수분크림", 2, "20,000", "40,000"],
            ["2026-12-12", "SS-002", "선크림", 1, 15000, 15000],
            ["2026-12-12", "SS-003", "립밤", 3, 5000, 15000],
            ["2026-12-13", "SS-004", "수분크림", 1, 20000, 20000],
            ["2026-12-13", "SS-005", "클렌징폼", 2, 9000, 18000],
        ])
    with open(d / "쿠팡.csv", "w", encoding="cp949", newline="") as f:
        w = csv.writer(f)
        w.writerow(["주문일", "주문ID", "품목", "주문수량", "단가"])
        w.writerows([
            ["2026.12.12", "CP-101", "선크림", 4, 15000],
            ["2026.12.12", "CP-102", "핸드크림", 2, 7000],
            ["2026.12.13", "CP-103", "수분크림", 3, 20000],
            ["2026.12.13", "CP-104", "립밤", 1, 5000],
            ["2026.12.13", "CP-104", "립밤", 1, 5000],  # 중복(같은 주문 두 번 내려받음)
        ])
    wb = Workbook()
    ws = wb.active
    ws.title = "주문"
    ws.append(["자사몰 주문 내역 (12월)"])
    ws.append([])
    ws.append(["주문일", "주문번호", "판매처", "제품명", "수량", "금액"])
    ws.append([dt.datetime(2026, 12, 12, 10, 5), "JM-01", "자사몰", "수분크림", 1, 20000])
    ws.append([dt.datetime(2026, 12, 13, 9, 0), "JM-02", "자사몰", "선크림", 2, 30000])
    ws.append([dt.datetime(2026, 12, 13, 11, 30), "JM-03", "자사몰", "핸드크림", 1, 7000])
    ws.append([None, None, None, "합계", 4, 57000])
    wb.save(d / "자사몰_주문.xlsx")
    wb = Workbook()
    ws = wb.active
    ws.append(["상품명", "현재재고", "안전재고"])
    for r in [["수분크림", 10, 5], ["선크림", 7, 3], ["립밤", 30, 5], ["클렌징폼", 12, 4], ["핸드크림", 4, 2], ["앰플", 0, 2]]:
        ws.append(r)
    wb.save(d / "재고.xlsx")
    return d


if __name__ == "__main__":
    print(make(sys.argv[1] if len(sys.argv) > 1 else "samples"))
