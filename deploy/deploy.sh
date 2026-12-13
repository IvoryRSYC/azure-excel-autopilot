#!/usr/bin/env bash
# 고객 Azure 구독에 무인 주문 정리 Function 배포 (Azure for Students / 종량제 공통)
#   사전: az login (고객 계정 또는 고객이 초대한 게스트) · Python 3.11 · (선택) Azure Functions Core Tools v4
#   사용: CUSTOMER=acme REPORT_TO="<REPORT_TO_ADDRESS>" ./deploy/deploy.sh
#   선택: PLAN=flex (Flex Consumption) · LOCATION=koreacentral · REPORT_MODE=graph|logicapp|smtp|dryrun
# 이 스크립트는 리소스를 '생성'만 한다. 삭제는 맨 아래 주석의 명령을 사람이 직접 실행.
set -euo pipefail
cd "$(dirname "$0")/.."

CUSTOMER="${CUSTOMER:?CUSTOMER=고객약칭(영문소문자) 필요}"
LOCATION="${LOCATION:-koreacentral}"
PLAN="${PLAN:-consumption}"
RG="rg-orders-${CUSTOMER}"
SUFFIX="$(echo -n "${CUSTOMER}$(az account show --query id -o tsv)" | shasum | cut -c1-6)"
ST="st${CUSTOMER//-/}${SUFFIX}"; ST="${ST:0:24}"
APP="func-orders-${CUSTOMER}-${SUFFIX}"
# Linux Consumption/Flex 는 WEBSITE_TIME_ZONE 미지원(AZFD0010) → 07:00 KST = 22:00 UTC(전날)
SCHEDULE_UTC="$(python3 -c 'from function_app import kst_to_utc_cron as f; print(f("0 0 7 * * *"))' 2>/dev/null || echo '0 0 22 * * *')"

echo "[1/6] 구독 확인"; az account show --query "{name:name, id:id, user:user.name}" -o table
echo "[2/6] 리소스 그룹 ${RG} (${LOCATION})"; az group create -n "$RG" -l "$LOCATION" -o none
echo "[3/6] 스토리지 ${ST} + 컨테이너 orders-in / orders-out"
az storage account create -n "$ST" -g "$RG" -l "$LOCATION" --sku Standard_LRS --kind StorageV2 \
   --min-tls-version TLS1_2 --allow-blob-public-access false -o none
CONN="$(az storage account show-connection-string -n "$ST" -g "$RG" -o tsv)"
for c in orders-in orders-out; do az storage container create -n "$c" --connection-string "$CONN" -o none; done

echo "[4/6] Function App ${APP} (${PLAN})"
if [ "$PLAN" = "flex" ]; then
  az functionapp create -n "$APP" -g "$RG" -s "$ST" --flexconsumption-location "$LOCATION" \
     --runtime python --runtime-version 3.11 -o none
else
  az functionapp create -n "$APP" -g "$RG" -s "$ST" --consumption-plan-location "$LOCATION" \
     --os-type Linux --runtime python --runtime-version 3.11 --functions-version 4 -o none
fi

echo "[5/6] 앱 설정 (비밀값은 화면에 출력하지 않음)"
az functionapp config appsettings set -n "$APP" -g "$RG" -o none --settings \
   DAILY_SCHEDULE="$SCHEDULE_UTC" ORDERS_SOURCE=blob ORDERS_IN_CONTAINER=orders-in ORDERS_OUT_CONTAINER=orders-out \
   REPORT_MODE="${REPORT_MODE:-dryrun}" REPORT_OUTBOX=/tmp/outbox REPORT_TO="${REPORT_TO:-}" REPORT_SENDER="${REPORT_SENDER:-}"
# Graph 사용 시(비밀값은 Key Vault 참조 권장):
#   az functionapp config appsettings set -n "$APP" -g "$RG" --settings GRAPH_TENANT_ID=... GRAPH_CLIENT_ID=... GRAPH_CLIENT_SECRET=@Microsoft.KeyVault(SecretUri=...)

echo "[6/6] 코드 배포 (원격 빌드)"
if command -v func >/dev/null; then
  func azure functionapp publish "$APP" --python
else
  rm -f /tmp/ms-azure-kit.zip
  zip -qr /tmp/ms-azure-kit.zip function_app.py host.json requirements.txt kit -x '*/__pycache__/*'
  az functionapp deployment source config-zip -g "$RG" -n "$APP" --src /tmp/ms-azure-kit.zip --build-remote true
fi

cat <<MSG

배포 완료.
  업로드 위치 : 스토리지 ${ST} / 컨테이너 orders-in   (주문서 csv/xlsx + 재고표)
  결과 위치   : orders-out/통합주문_YYYYMMDD.xlsx
  실행 시각   : 매일 07:00 KST (DAILY_SCHEDULE='${SCHEDULE_UTC}' UTC)
  즉시 실행   : az functionapp function keys list -g ${RG} -n ${APP} --function-name run_now  로 키 확인 후
                curl -X POST "https://${APP}.azurewebsites.net/api/run_now?code=<키>"
  로그        : az webapp log tail -g ${RG} -n ${APP}   또는 포털 > Application Insights
  삭제(사람이 직접): az group delete -n ${RG}
MSG
