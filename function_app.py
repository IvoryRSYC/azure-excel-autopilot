"""Azure Functions (Python v2 프로그래밍 모델) — 매일 아침 7시 무인 주문서 정리

  daily_orders  : Timer Trigger. 고객 기준 '매일 07:00(KST)' = NCRONTAB "0 0 7 * * *"
  run_now       : HTTP Trigger (function 키 필요). 고객 시연·수동 재실행용  POST /api/run_now?date=2026-12-13

시간대 주의 (MS Learn AZFD0010)
  Linux Consumption / Flex Consumption 은 WEBSITE_TIME_ZONE·TZ 를 지원하지 않아 CRON 이 UTC 로 해석된다.
  → 스케줄은 앱 설정 DAILY_SCHEDULE 로 주입하고, 배포 스크립트가 KST "0 0 7 * * *" 를 UTC "0 0 22 * * *" 로 바꿔 넣는다.
    (Windows 플랜이나 로컬 func start 에서 WEBSITE_TIME_ZONE="Korea Standard Time" 을 쓰면 "0 0 7 * * *" 그대로 사용)
"""
import datetime as dt
import json
import logging

import azure.functions as func

from kit import storage
from kit.pipeline import run_daily

SCHEDULE_KST = "0 0 7 * * *"  # 매일 아침 7시 (고객 기준 시각)


def kst_to_utc_cron(cron: str) -> str:
    """'초 분 시 일 월 요일' 6필드 NCRONTAB 의 '시' 를 KST→UTC(-9h) 로 바꾼다. 시가 단일 숫자일 때만 지원.
    날짜가 하루 앞당겨지므로 요일 필드가 있으면 하루 당긴다 (예: 월요일 07:00 KST = 일요일 22:00 UTC)."""
    s, m, h, d, mon, dow = cron.split()
    hour = int(h) - 9
    shift_day = hour < 0
    hour %= 24
    if shift_day and dow not in ("*", "?"):
        days = []
        for part in dow.split(","):
            if "-" in part:
                a, b = (int(x) for x in part.split("-"))
                days.append(f"{(a - 1) % 7}-{(b - 1) % 7}")
            else:
                days.append(str((int(part) - 1) % 7))
        dow = ",".join(days)
    if shift_day and d not in ("*", "?"):
        raise ValueError("일(day) 필드가 지정된 스케줄은 수동으로 UTC 변환하세요")
    return f"{s} {m} {hour} {d} {mon} {dow}"


app = func.FunctionApp(http_auth_level=func.AuthLevel.FUNCTION)


@app.timer_trigger(schedule="%DAILY_SCHEDULE%", arg_name="timer", run_on_startup=False, use_monitor=True)
def daily_orders(timer: func.TimerRequest) -> None:
    if timer.past_due:
        logging.warning("예정 시각을 지나 실행됨(past_due) — 앱 재시작/스케일 지연 가능성")
    rep = run_daily(storage.from_env())
    logging.info("daily_orders 결과: %s", json.dumps({k: rep[k] for k in ("date", "orders", "amount", "sent")},
                                                     ensure_ascii=False, default=str))
    if rep["errors"]:
        logging.error("읽지 못한 입력: %s", rep["errors"])  # Application Insights 경고 규칙에 연결


@app.route(route="run_now", methods=["POST"])
def run_now(req: func.HttpRequest) -> func.HttpResponse:
    q = req.params.get("date")
    try:
        run_date = dt.date.fromisoformat(q) if q else None
    except ValueError:
        return func.HttpResponse("date 는 YYYY-MM-DD", status_code=400)
    rep = run_daily(storage.from_env(), run_date=run_date)
    return func.HttpResponse(json.dumps(rep, ensure_ascii=False, default=str),
                             mimetype="application/json", status_code=200)
