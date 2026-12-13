"""Azure for Students($100 크레딧) 기준 월 비용 산정 → COST.md

단가·무료 할당량은 아래 PRICES 에 모아 두었다(USD, 공시가 기준 '추정'). 납품 전
https://azure.microsoft.com/pricing/calculator/ 에서 고객 지역(koreacentral)으로 재확인하고 숫자만 고치면 된다.
사용: python3 cost_estimate.py [--duration 10] [--mem-gb 0.5] [--krw 1400]
"""
import argparse
from pathlib import Path

PRICES = {
    # Functions Consumption (Linux/Windows): 구독당 매월 무료 1,000,000 실행 + 400,000 GB-s
    "cons_gbs": 0.000016, "cons_exec_per_m": 0.20, "cons_free_gbs": 400_000, "cons_free_exec": 1_000_000,
    # Flex Consumption(On Demand): 매월 무료 250,000 실행 + 100,000 GB-s, 인스턴스 메모리 2,048MB 기준 과금
    "flex_gbs": 0.000026, "flex_exec_per_m": 0.40, "flex_free_gbs": 100_000, "flex_free_exec": 250_000, "flex_mem_gb": 2.0,
    # Blob Storage (Standard LRS Hot) — 용량 + 트랜잭션(쓰기 10k당, 읽기 10k당)
    "blob_gb": 0.0208, "blob_write_10k": 0.065, "blob_read_10k": 0.005,
    # Functions 호스트가 타이머 잠금·상태 저장으로 쓰는 스토리지 트랜잭션(월, 실행 수와 무관한 기본량) — 추정
    "host_tx_month": 100_000,
    # Application Insights / Log Analytics: 월 5GB 무료 수집
    "ai_free_gb": 5.0, "ai_gb": 2.30,
    # Logic Apps Consumption (선택: 메일 중계) — 표준 커넥터(Office 365) 1회 실행당
    "la_builtin": 0.000025, "la_standard": 0.000125,
}


def estimate(runs: int, duration_s: float, mem_gb: float, files_per_run: int = 5, file_mb: float = 0.2,
             logic_app: bool = False, plan: str = "consumption"):
    P = PRICES
    if plan == "flex":
        gbs = runs * duration_s * P["flex_mem_gb"]
        fn = max(0, gbs - P["flex_free_gbs"]) * P["flex_gbs"] + max(0, runs - P["flex_free_exec"]) / 1e6 * P["flex_exec_per_m"]
    else:
        gbs = runs * duration_s * mem_gb
        fn = max(0, gbs - P["cons_free_gbs"]) * P["cons_gbs"] + max(0, runs - P["cons_free_exec"]) / 1e6 * P["cons_exec_per_m"]
    stored_gb = (files_per_run * file_mb + 0.1) * runs / 1024 + 0.05  # 입력 + 결과 누적(한 달)
    reads, writes = runs * (files_per_run + 2), runs * 2
    host_tx = P["host_tx_month"]
    storage = stored_gb * P["blob_gb"] + (writes + host_tx / 2) / 1e4 * P["blob_write_10k"] + (reads + host_tx / 2) / 1e4 * P["blob_read_10k"]
    logs_gb = runs * 0.0005
    ai = max(0, logs_gb - P["ai_free_gb"]) * P["ai_gb"]
    la = runs * (P["la_builtin"] * 2 + P["la_standard"]) if logic_app else 0.0
    return {"gbs": gbs, "functions": fn, "storage": storage, "appinsights": ai, "logicapp": la,
            "total": fn + storage + ai + la, "free_pct": 100 * gbs / (P["flex_free_gbs"] if plan == "flex" else P["cons_free_gbs"])}


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("--duration", type=float, default=10.0, help="1회 실행 시간(초, 콜드스타트 포함 보수값)")
    ap.add_argument("--mem-gb", type=float, default=0.5, help="Consumption 관측 메모리(GB, 보수값)")
    ap.add_argument("--krw", type=float, default=1400.0, help="환율 원/달러(추정)")
    ap.add_argument("-o", default="COST.md")
    a = ap.parse_args()

    scenarios = [
        ("월 1회 실행", 1, False, "consumption"),
        ("매일 07시 (월 30회)", 30, False, "consumption"),
        ("매일 + 수동 재실행 20회 + Logic App 메일", 50, True, "consumption"),
        ("매시간 (월 720회, 상한 확인용)", 720, False, "consumption"),
        ("매일 07시 · Flex Consumption", 30, False, "flex"),
    ]
    rows = []
    for name, runs, la, plan in scenarios:
        e = estimate(runs, a.duration, a.mem_gb, logic_app=la, plan=plan)
        rows.append((name, runs, e))

    credit = 100.0
    lines = [
        "# 월 비용 산정표 — Azure for Students($100 크레딧) · Functions Consumption",
        "",
        f"가정: 1회 실행 {a.duration:.0f}초(콜드스타트 포함 보수값, 로컬 실측 약 0.5초) · 메모리 {a.mem_gb} GB · "
        f"입력 5파일×0.2MB · 환율 {a.krw:,.0f}원/USD(추정). 단가는 `cost_estimate.py` PRICES(공시가 기반 추정).",
        "",
        "| 시나리오 | 실행/월 | GB-s 사용 | 무료 GB-s 대비 | Functions | Storage | App Insights | Logic Apps | 합계(USD) | 합계(원) | 12개월 누적 사용 |",
        "|---|---:|---:|---:|---:|---:|---:|---:|---:|---:|---|",
    ]
    for name, runs, e in rows:
        need = e["total"] * 12
        months = f"12개월 {need:.2f}$ (크레딧의 {need / credit * 100:.1f}%)"
        lines.append(f"| {name} | {runs:,} | {e['gbs']:,.0f} | {e['free_pct']:.3f}% | ${e['functions']:.4f} | ${e['storage']:.4f} | "
                     f"${e['appinsights']:.4f} | ${e['logicapp']:.4f} | **${e['total']:.3f}** | **{e['total'] * a.krw:,.0f}원** | {months} |")
    lines += [
        "",
        "## 읽는 법",
        "- **Functions 실행 비용은 0원**: 매일 실행해도 무료 할당량(400,000 GB-s · 100만 실행)의 0.04% 수준.",
        "- 실제로 청구될 수 있는 건 **스토리지**(Functions 호스트의 타이머 잠금·상태 저장 트랜잭션 + 파일 보관)뿐이며 보수적으로 잡아도 **월 약 500원(약 $0.35)**. 실행 횟수와 거의 무관한 고정분이다(추정 — 호스트 트랜잭션 월 10만 건 가정).",
        "- 즉 **월 1회든 매일이든 월 500원 안팎, 1년 내내 돌려도 $100 크레딧의 약 4%**. 크레딧 안에서는 고객 실결제 0원.",
        "- Application Insights 로그는 월 5GB 무료 한도 안 → 0원. 샘플링·로그 레벨은 `host.json` 에서 이미 낮춰 둠.",
        "- Logic Apps 메일 중계를 써도 회당 $0.0002 미만. Graph sendMail 은 고객의 M365 사서함 라이선스로 추가 비용 없음.",
        "",
        "## 주의 (납품 전 확인)",
        "- 숫자는 공시 단가 기반 **추정**이다. 고객 구독·지역의 [가격 계산기](https://azure.microsoft.com/pricing/calculator/) 값으로 `PRICES` 를 갱신.",
        "- Azure for Students 는 크레딧 소진 또는 12개월 경과 시 서비스가 중지된다(자동 과금 아님). 계속 쓰려면 종량제 업그레이드 필요 → 고객에게 사전 고지.",
        "- Linux Consumption 은 향후 단계적 종료가 공지되어 있어(신규 기능은 Flex Consumption 중심) 장기 운영 고객은 `PLAN=flex` 배포를 권장 — Flex도 위 표처럼 무료 할당량 안.",
        "- 학생 구독은 정책상 허용 지역이 제한될 수 있다. `koreacentral` 생성이 거부되면 허용 지역(예: `japaneast`, `eastasia`)으로 `LOCATION` 변경.",
        "- 예산 경보: 포털 > 비용 관리 > 예산에서 월 $1 경보를 걸어 두면 이상 과금을 즉시 알 수 있다.",
    ]
    Path(a.o).write_text("\n".join(lines) + "\n", encoding="utf-8")
    print("\n".join(lines[4:4 + 2 + len(rows)]))


if __name__ == "__main__":
    main()
