"""Azure 없이 로컬에서 하루치 실행 (리허설·고객 시연·장애 시 수동 처리)

  python3 run_local.py --in samples --out out                # dryrun: out/outbox 에 메일 미리보기
  python3 run_local.py --in 고객폴더 --out 납품 --date 2026-12-13
원본 폴더는 읽기만 한다.
"""
import argparse
import datetime as dt
import json
import logging

from kit.pipeline import run_daily
from kit.storage import LocalFolder

if __name__ == "__main__":
    ap = argparse.ArgumentParser()
    ap.add_argument("--in", dest="in_dir", default="samples")
    ap.add_argument("--out", dest="out_dir", default="out")
    ap.add_argument("--date", help="YYYY-MM-DD (기본: 오늘 KST)")
    ap.add_argument("--mode", default="dryrun", choices=["dryrun", "graph", "logicapp", "smtp"])
    a = ap.parse_args()
    logging.basicConfig(level=logging.INFO, format="%(levelname)s %(message)s")
    rep = run_daily(LocalFolder(a.in_dir, a.out_dir),
                    run_date=dt.date.fromisoformat(a.date) if a.date else None,
                    report_mode=a.mode, outbox=f"{a.out_dir}/outbox")
    print(json.dumps({k: rep[k] for k in ("date", "orders", "qty", "amount", "duplicates_removed", "location", "sent")},
                     ensure_ascii=False, indent=2, default=str))
    print("빨간불:", [f"{r['상품명']}({r['상태']})" for r in rep["red_items"]])
