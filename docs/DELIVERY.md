# 배포·인수 절차 (Delivery runbook) — "PC를 켜지 않아도 매일 아침 자동 정리"

## 0. 의뢰 접수 직후 (30분)
1. 고객 주문서 샘플(채널별 1개씩) + 재고표를 받는다.
2. `python3 run_local.py --in 고객샘플 --out 리허설 --date YYYY-MM-DD` 실행.
3. `리허설/통합주문_*.xlsx` 의 **검수** 시트에서 파일별 `일치=OK` 를 확인하고, 원본 합계를 사람이 직접 대조한다.
   - 열을 못 찾으면(`unknown`) `kit/consolidate.py` 의 `ORDER_ALIASES` / `STOCK_ALIASES` 에 고객 열 이름을 추가한다.
4. `리허설/outbox/report_*.html` 을 고객에게 "아침 메일 미리보기"로 보낸다.

## 1. 고객 Azure 준비 (고객이 직접, 10분)
- Azure for Students 또는 종량제 구독. 고객이 우리 계정을 **구독 기여자**로 초대하거나, 화면 공유로 고객이 `az login`.
- 메일 방식 택1
  | 방식 | 고객 준비물 | 장점 | 단점 |
  |---|---|---|---|
  | `graph` | Entra 앱 등록 + Mail.Send(애플리케이션) + 관리자 동의 | 서버만으로 완결, 첨부 3MB | M365 관리자 권한 필요 |
  | `logicapp` | Logic App 생성 + Outlook 연결 로그인 | 관리자 동의 불필요, 개인 Outlook 가능 | 리소스 1개 추가 |
  | `smtp` | 네이버/Gmail 앱 비밀번호 | 가장 쉬움 | 비밀번호 관리 필요 |
  | `dryrun` | 없음 | 메일 없이 orders-out 에 파일만 | 고객이 직접 확인 |

## 2. 배포 (우리, 15분)
```bash
CUSTOMER=acme REPORT_TO="<REPORT_TO_ADDRESS>" REPORT_MODE=dryrun ./deploy/deploy.sh   # 기본 Consumption
# 장기 운영 고객: PLAN=flex 추가
```
- 스케줄: Linux 플랜은 시간대 설정 불가(AZFD0010) → `DAILY_SCHEDULE="0 0 22 * * *"`(UTC) = **매일 07:00 KST**. 스크립트가 자동 변환.
- 메일 비밀값(GRAPH_CLIENT_SECRET, SMTP_PASS, LOGICAPP_URL)은 Key Vault 참조로 넣고 화면·채팅에 남기지 않는다.

## 3. 인수 테스트 (고객과 함께, 10분)
1. 고객이 `orders-in` 컨테이너에 주문서를 올린다(Storage Explorer 또는 포털 업로드).
2. `run_now` HTTP 함수로 즉시 실행 → `orders-out/통합주문_YYYYMMDD.xlsx` 생성·메일 수신 확인.
3. 다음 날 07:00 자동 실행 로그 확인(Application Insights) 후 완료 처리.

## 4. 인계 문서에 넣을 것
- 업로드 위치 / 결과 위치 / 실행 시각 / 열 이름 추가 방법 / 비용표(COST.md) / 삭제 방법(`az group delete -n rg-orders-<고객>`)
- "초안은 자동, 최종 확인은 사람": 첫 1주일은 검수 시트를 고객이 확인하도록 안내.
