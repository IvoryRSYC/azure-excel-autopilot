# azure-excel-autopilot

[![test](https://github.com/IvoryRSYC/azure-excel-autopilot/actions/workflows/test.yml/badge.svg)](https://github.com/IvoryRSYC/azure-excel-autopilot/actions/workflows/test.yml)
[![License: MIT](https://img.shields.io/badge/License-MIT-blue.svg)](LICENSE)

**EN** — A serverless "excel autopilot" on Azure Functions (Python v2). Every morning at 07:00 KST it collects order sheets from several sales channels (CSV/XLSX, different column names and encodings), merges them into **one formatted Excel workbook** (summary, merged orders, low-stock red lights, audit sheet) and sends a report — no PC needs to be switched on.

**KO** — Azure Functions(Python v2) 기반 무인 엑셀 자동화 키트입니다. 매일 아침 07:00(KST)에 여러 판매 채널의 주문서(CSV/XLSX, 열 이름·인코딩 제각각)를 모아 **서식이 완성된 엑셀 1개**(요약 · 주문 통합 · 재고 빨간불 · 검수 시트)로 합치고 리포트를 보냅니다. PC를 켜 둘 필요가 없습니다.

---

## Architecture / 아키텍처

```mermaid
flowchart LR
    U[Shop owner<br/>주문서 업로드] -->|CSV / XLSX| IN[(Blob container<br/>orders-in)]
    T((Timer Trigger<br/>daily_orders<br/>07:00 KST)) --> F
    H((HTTP Trigger<br/>run_now)) --> F
    IN --> F[Azure Function<br/>kit.pipeline.run_daily]
    F --> C[kit.consolidate<br/>normalize · dedupe · build workbook]
    C --> OUT[(Blob container<br/>orders-out<br/>통합주문_YYYYMMDD.xlsx)]
    F --> N{kit.notify<br/>REPORT_MODE}
    N -->|graph| G[Microsoft Graph sendMail]
    N -->|logicapp| L[Logic App → Outlook]
    N -->|smtp| S[SMTP]
    N -->|dryrun| D[HTML/JSON preview files]
```

```
orders-in/ (CSV·XLSX, read-only)
   │  Timer 07:00 KST  ──►  function_app.py
   ▼
kit/storage.py   LocalFolder (tests) | BlobFolder (Azure)
kit/consolidate.py  column aliases → normalize → dedupe → openpyxl workbook
   │                 ├─ 요약 (KPI + SUMIFS by channel/product)
   │                 ├─ 주문_통합 (merged rows, SUBTOTAL, filter)
   │                 ├─ 재고_빨간불 (formula-based status + conditional formatting)
   │                 └─ 검수 (per-file source total vs merged total → OK)
   ▼
orders-out/통합주문_YYYYMMDD.xlsx  +  kit/notify.py (graph | logicapp | smtp | dryrun)
```

| Path | Role / 역할 |
|---|---|
| `function_app.py` | Timer `daily_orders` (`%DAILY_SCHEDULE%`) + HTTP `run_now`, `kst_to_utc_cron()` |
| `kit/consolidate.py` | CSV (UTF-8/CP949) & XLSX reader, header detection, column aliases, dedupe, workbook builder |
| `kit/storage.py` | `LocalFolder` / `BlobFolder`; refuses identical in/out folders (protects originals) |
| `kit/notify.py` | Report delivery: `dryrun`, `graph`, `logicapp`, `smtp` (stdlib only) |
| `kit/pipeline.py` | `run_daily()` — shared entry point for the Function and the local CLI |
| `run_local.py`, `make_samples.py` | Run without Azure / generate messy synthetic sample files |
| `deploy/deploy.sh` | Creates RG, storage, containers, Function App (Consumption or `PLAN=flex`), settings, zip deploy |
| `deploy/logicapp_report_relay.json` | Optional Logic App: HTTP → Outlook mail |
| `cost_estimate.py` → `COST.md` | Monthly cost table (all unit prices in one `PRICES` dict) |
| `docs/DELIVERY.md` | Deployment & acceptance runbook (Korean) |

---

## Local test / 로컬 테스트

Requires Python 3.9+ (Azure runtime is 3.11). No Azure account needed.
Python 3.9 이상이면 되고 Azure 계정은 필요 없습니다.

```bash
git clone https://github.com/IvoryRSYC/azure-excel-autopilot.git
cd azure-excel-autopilot
python3 -m venv .venv && source .venv/bin/activate
pip install -r requirements-dev.txt

python -m pytest -v                       # 12 tests / 테스트 12개
python make_samples.py samples            # synthetic sample files / 가짜 샘플 생성
python run_local.py --in samples --out out --date 2026-12-13
# → out/통합주문_20261213.xlsx  +  out/outbox/report_2026-12-13.html (mail preview)
```

What the tests cover / 테스트 범위:

- reading each format (UTF-8 BOM CSV, CP949 CSV, XLSX with a title row) / 형식별 읽기
- 3 order files → 12 orders, 1 duplicate removed, 23 units, 304,000 KRW / 3개 병합 값
- low-stock red lights (sold out / low) / 재고 빨간불 판정
- **3 files → 1 workbook**: sheet structure, formulas, number formats, conditional formatting
- missing stock file, broken files do not stop the run / 재고표 없음 · 깨진 파일 무시
- end-to-end daily run; originals untouched / 하루치 E2E, 원본 불변
- Graph sendMail payload (3 MB attachment limit → link only)
- KST → UTC NCRONTAB conversion, Function registration (timer + HTTP) and execution
- independent formula recalculation with the `formulas` engine matches Python totals / 수식 독립 재계산

CI runs the same suite on Python 3.10 and 3.11 (3.9 verified locally; GitHub's current Ubuntu runner no longer ships 3.9) (`.github/workflows/test.yml`).

---

## Why it costs ~0 KRW on the Consumption plan / Consumption 플랜 비용이 0원대인 이유

Assumptions: 10 s per run (conservative, incl. cold start; ~0.5 s measured locally), 0.5 GB memory, 1,400 KRW/USD. Full table: [`COST.md`](COST.md).
가정: 1회 10초(콜드스타트 포함 보수값), 메모리 0.5GB, 환율 1,400원/USD.

| Scenario / 시나리오 | Runs/month | GB-s used | Share of free grant | Functions | Total/month |
|---|---:|---:|---:|---:|---:|
| Monthly / 월 1회 | 1 | 5 | 0.001 % | $0 | ≈ $0.35 (≈ 490원) |
| Daily 07:00 / 매일 | 30 | 150 | 0.04 % | $0 | ≈ $0.35 (≈ 490원) |
| Daily + 20 manual + Logic App | 50 | 250 | 0.06 % | $0 | ≈ $0.36 (≈ 510원) |
| Hourly (upper bound) / 매시간 | 720 | 3,600 | 0.9 % | $0 | ≈ $0.38 (≈ 530원) |

- **Functions execution is free**: the Consumption plan includes a monthly free grant of 1,000,000 executions and 400,000 GB-s per subscription. A daily run uses ~0.04 % of it.
  **실행 비용 0원**: Consumption 플랜은 구독당 매월 100만 회 실행 + 400,000 GB-s가 무료이고, 매일 실행해도 0.04%만 씁니다.
- The only billable part is the **storage account** the Functions host needs (timer locks, state, files) — estimated at roughly $0.35/month, almost independent of how often it runs.
  실제로 청구될 수 있는 건 Functions 호스트용 **스토리지**뿐이며 실행 횟수와 거의 무관하게 월 약 $0.35(약 500원)로 추정됩니다.
- Application Insights stays inside the 5 GB/month free ingestion (sampling is enabled in `host.json`).
- On an Azure for Students subscription ($100 credit) one year of daily runs uses about 4 % of the credit.
  Azure for Students($100 크레딧)라면 1년 내내 매일 돌려도 크레딧의 약 4%입니다.

> These numbers are **estimates** based on public list prices. Re-check them with the [Azure pricing calculator](https://azure.microsoft.com/pricing/calculator/) for your region and update `PRICES` in `cost_estimate.py` (`python cost_estimate.py` regenerates `COST.md`). Set a budget alert (e.g. $1/month) in Cost Management.
> 숫자는 공시 단가 기반 **추정치**입니다. 지역별 가격 계산기로 확인 후 `PRICES`를 갱신하고, 비용 관리에서 월 $1 예산 경보를 걸어 두세요.

---

## Deploy / 배포 (summary)

```bash
brew install azure-cli            # optional: azure-functions-core-tools@4
az login
CUSTOMER=acme REPORT_MODE=dryrun ./deploy/deploy.sh        # Linux Consumption
CUSTOMER=acme PLAN=flex ./deploy/deploy.sh                  # Flex Consumption
```

The script only **creates** resources; deletion (`az group delete -n rg-orders-<name>`) is left to a human. Put secrets (`GRAPH_CLIENT_SECRET`, `SMTP_PASS`, `LOGICAPP_URL`) in Key Vault references — never in code or `local.settings.json` commits. See [`docs/DELIVERY.md`](docs/DELIVERY.md).
스크립트는 리소스 **생성만** 하며 삭제는 사람이 직접 합니다. 비밀값은 Key Vault 참조로 넣으세요.

---

## Limitations & caveats / 한계와 주의사항

1. **Not yet deployed to a live Azure subscription.** All tests run locally against `LocalFolder`; `BlobFolder` and `deploy.sh` are untested end-to-end. Do one rehearsal deployment first.
   **실제 Azure 배포는 아직 검증되지 않았습니다.** 테스트는 모두 로컬 폴더 기준이며, 먼저 리허설 배포를 1회 해 보세요.
2. **Mail delivery is payload-tested only.** Graph / Logic App / SMTP are not exercised against real services; the Logic App attachment expression should be saved and run once in the portal.
   메일 발송은 페이로드 형태만 테스트했습니다.
3. **Time zone:** Linux Consumption / Flex do not support `WEBSITE_TIME_ZONE` (AZFD0010), so the schedule is injected as UTC via `DAILY_SCHEDULE` (07:00 KST = `0 0 22 * * *`). `kst_to_utc_cron()` only supports a single hour value and rejects day-of-month fields when the day shifts.
   Linux 플랜은 시간대 설정이 안 되어 UTC로 변환해 넣습니다.
4. **Plan lifecycle:** Microsoft has announced the gradual retirement of Linux Consumption in favour of Flex Consumption; use `PLAN=flex` for long-running installations.
5. **Column mapping:** unknown column names are skipped and reported in the audit sheet; add them to `ORDER_ALIASES` / `STOCK_ALIASES` in `kit/consolidate.py`.
   모르는 열 이름은 건너뛰고 검수 시트에 표시합니다. 별칭에 추가하세요.
6. **Visual rendering** of the workbook (column widths, text overflow) was not checked in Excel/LibreOffice — values, formulas and style attributes are verified programmatically.
7. **Human review:** the automation produces the draft; for the first week someone should check the audit (검수) sheet against the source files.
   자동화는 초안까지입니다. 첫 1주일은 사람이 검수 시트를 원본과 대조하세요.
8. Student subscriptions may restrict regions; if `koreacentral` is denied, set `LOCATION` to an allowed region. Azure for Students stops services when the credit or 12 months run out (no automatic charges).

All sample data is synthetic. / 샘플 데이터는 모두 가짜입니다.

## License

[MIT](LICENSE)
