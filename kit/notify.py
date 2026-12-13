"""결과 리포트 발송 — 앱 설정 REPORT_MODE 로 선택 (외부 라이브러리 없음, urllib/smtplib)

  dryrun   : 메일 본문(HTML)·JSON 을 파일로만 남김 (기본값 · 테스트 · 고객 리허설)
  graph    : Microsoft Graph sendMail (앱 등록 + Mail.Send 애플리케이션 권한 + 관리자 동의)
             필요: GRAPH_TENANT_ID, GRAPH_CLIENT_ID, GRAPH_CLIENT_SECRET, REPORT_SENDER, REPORT_TO
  logicapp : Logic App 'HTTP 요청 수신' 트리거 URL 로 JSON POST → Logic App 이 Outlook/Teams 로 전달
             필요: LOGICAPP_URL (SAS 포함 URL 은 비밀값 — Key Vault 참조 권장)
  smtp     : 일반 SMTP (네이버·Gmail 앱 비밀번호 등). 필요: SMTP_HOST, SMTP_PORT, SMTP_USER, SMTP_PASS, REPORT_TO

비밀값은 코드·로그에 남기지 않는다. 로그에는 모드와 성공 여부만.
"""
from __future__ import annotations

import base64
import html
import json
import os
import smtplib
import urllib.parse
import urllib.request
from email.message import EmailMessage
from pathlib import Path
from typing import Dict, Optional

XLSX_MIME = "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
GRAPH_ATTACH_LIMIT = 3 * 1024 * 1024  # sendMail 인라인 첨부 한도(약 3MB). 넘으면 링크만 보냄


def subject(rep: Dict) -> str:
    red = len(rep["red_items"])
    flag = f" · 재고 빨간불 {red}건" if red else ""
    return f"[주문 자동정리] {rep['date']} 주문 {rep['orders']}건 · 매출 {rep['amount']:,.0f}원{flag}"


def render_html(rep: Dict, link: Optional[str] = None) -> str:
    e = html.escape
    rows = "".join(f"<tr><td>{e(k)}</td><td align=right>{v['건수']:,}</td><td align=right>{v['금액']:,.0f}원</td></tr>"
                   for k, v in rep["by_channel"].items())
    reds = "".join(f"<tr style='background:#F8D7DA'><td>{e(r['상품명'])}</td><td align=right>{r['예상잔여']:,}</td>"
                   f"<td align=right>{r['안전재고']:,}</td><td><b>{e(r['상태'])}</b></td></tr>" for r in rep["red_items"])
    red_block = (f"<h3 style='color:#9C0006'>재고 빨간불 {len(rep['red_items'])}건</h3>"
                 f"<table border=1 cellpadding=4 cellspacing=0><tr><th>상품</th><th>예상잔여</th><th>안전재고</th><th>상태</th></tr>{reds}</table>"
                 if reds else "<p>재고 빨간불 없음</p>")
    err = (f"<p style='color:#9C0006'>읽지 못한 파일: {e(', '.join(rep['errors']))} (검수 시트 확인)</p>" if rep["errors"] else "")
    link_html = f"<p>파일: <a href='{e(link)}'>{e(rep['output'])}</a></p>" if link else ""
    return (f"<div style='font-family:Apple SD Gothic Neo,Malgun Gothic,sans-serif'>"
            f"<h2 style='color:#1F3A5F'>{e(rep['date'])} 주문 자동 정리</h2>"
            f"<p style='font-size:20px'><b>{rep['orders']:,}건</b> · 수량 <b>{rep['qty']:,}</b> · 매출 <b>{rep['amount']:,.0f}원</b></p>"
            f"<table border=1 cellpadding=4 cellspacing=0><tr><th>채널</th><th>건수</th><th>매출</th></tr>{rows}</table>"
            f"{red_block}{err}{link_html}<p style='color:#8A94A6'>중복 제거 {rep['duplicates_removed']}건 · "
            f"자세한 내용은 첨부 엑셀의 '검수' 시트를 확인하세요.</p></div>")


def _post_json(url: str, payload: Dict, headers: Optional[Dict] = None, timeout: int = 30) -> int:
    req = urllib.request.Request(url, data=json.dumps(payload).encode("utf-8"), method="POST",
                                 headers={"Content-Type": "application/json", **(headers or {})})
    with urllib.request.urlopen(req, timeout=timeout) as r:
        return r.status


def _graph_token(tenant: str, client_id: str, secret: str) -> str:
    body = urllib.parse.urlencode({"client_id": client_id, "client_secret": secret, "grant_type": "client_credentials",
                                   "scope": "https://graph.microsoft.com/.default"}).encode()
    req = urllib.request.Request(f"https://login.microsoftonline.com/{tenant}/oauth2/v2.0/token", data=body, method="POST")
    with urllib.request.urlopen(req, timeout=30) as r:
        return json.loads(r.read())["access_token"]


def build_graph_message(rep: Dict, xlsx: bytes, to: str, link: Optional[str]) -> Dict:
    msg = {"subject": subject(rep),
           "body": {"contentType": "HTML", "content": render_html(rep, link)},
           "toRecipients": [{"emailAddress": {"address": a.strip()}} for a in to.split(",") if a.strip()]}
    if len(xlsx) <= GRAPH_ATTACH_LIMIT:
        msg["attachments"] = [{"@odata.type": "#microsoft.graph.fileAttachment", "name": rep["output"],
                               "contentType": XLSX_MIME, "contentBytes": base64.b64encode(xlsx).decode()}]
    return {"message": msg, "saveToSentItems": True}


def send(rep: Dict, xlsx: bytes, link: Optional[str] = None, mode: Optional[str] = None,
         outbox: Optional[str] = None) -> str:
    mode = (mode or os.environ.get("REPORT_MODE", "dryrun")).lower()
    env = os.environ
    if mode == "dryrun":
        d = Path(outbox or env.get("REPORT_OUTBOX", "out/outbox"))
        d.mkdir(parents=True, exist_ok=True)
        stem = f"report_{rep['date']}"
        (d / f"{stem}.html").write_text(f"<h4>{html.escape(subject(rep))}</h4>" + render_html(rep, link), encoding="utf-8")
        (d / f"{stem}.json").write_text(json.dumps(rep, ensure_ascii=False, indent=2, default=str), encoding="utf-8")
        return f"dryrun:{d / stem}.html"
    if mode == "graph":
        token = _graph_token(env["GRAPH_TENANT_ID"], env["GRAPH_CLIENT_ID"], env["GRAPH_CLIENT_SECRET"])
        sender = urllib.parse.quote(env["REPORT_SENDER"])
        status = _post_json(f"https://graph.microsoft.com/v1.0/users/{sender}/sendMail",
                            build_graph_message(rep, xlsx, env["REPORT_TO"], link),
                            {"Authorization": f"Bearer {token}"})
        return f"graph:{status}"  # 성공 시 202 Accepted
    if mode == "logicapp":
        payload = {"subject": subject(rep), "html": render_html(rep, link), "report": rep, "link": link,
                   "fileName": rep["output"], "fileBase64": base64.b64encode(xlsx).decode() if len(xlsx) <= GRAPH_ATTACH_LIMIT else None}
        return f"logicapp:{_post_json(env['LOGICAPP_URL'], json.loads(json.dumps(payload, default=str)))}"
    if mode == "smtp":
        m = EmailMessage()
        m["Subject"], m["From"], m["To"] = subject(rep), env.get("REPORT_SENDER", env["SMTP_USER"]), env["REPORT_TO"]
        m.set_content("HTML 메일을 지원하는 프로그램에서 열어 주세요.")
        m.add_alternative(render_html(rep, link), subtype="html")
        m.add_attachment(xlsx, maintype="application", subtype="vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                         filename=rep["output"])
        with smtplib.SMTP_SSL(env["SMTP_HOST"], int(env.get("SMTP_PORT", "465")), timeout=30) as s:
            s.login(env["SMTP_USER"], env["SMTP_PASS"])
            s.send_message(m)
        return "smtp:sent"
    raise ValueError(f"알 수 없는 REPORT_MODE: {mode}")
