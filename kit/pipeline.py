"""하루치 실행: 입력 수집 → 통합 엑셀 → 저장 → 리포트 발송. Azure Function·로컬 CLI 가 같은 함수를 쓴다."""
from __future__ import annotations

import datetime as dt
import logging
from typing import Dict, Optional

from . import notify
from .consolidate import build_workbook, collect, report_dict

KST = dt.timezone(dt.timedelta(hours=9))
log = logging.getLogger("ms-azure-kit")


def today_kst() -> dt.date:
    return dt.datetime.now(KST).date()


def run_daily(store, run_date: Optional[dt.date] = None, report_mode: Optional[str] = None,
              outbox: Optional[str] = None) -> Dict:
    run_date = run_date or today_kst()
    files = store.list_inputs()
    log.info("입력 파일 %d개", len(files))
    res = collect(files)
    name = f"통합주문_{run_date:%Y%m%d}.xlsx"
    xlsx = build_workbook(res, run_date)
    location = store.save_output(name, xlsx)
    rep = report_dict(res, run_date, name)
    rep["location"] = location
    if not files:
        rep["errors"].append("입력 폴더가 비어 있음")
    rep["sent"] = notify.send(rep, xlsx, link=location if location.startswith("http") else None,
                              mode=report_mode, outbox=outbox)
    log.info("완료: 주문 %d건 · 빨간불 %d건 · 발송 %s", rep["orders"], len(rep["red_items"]), rep["sent"].split(":")[0])
    return rep
