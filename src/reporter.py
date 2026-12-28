import html
import os
import smtplib
import ssl
from datetime import datetime
from email.message import EmailMessage
from pathlib import Path
from typing import Optional, Tuple
import pandas as pd

SHEET_ORDER = [
    "00_주목후보_TOP",
    "01_1차권역_유찰2~4회",
    "02_2차권역_유찰2~4회",
    "03_비압류_신탁_별도트랙",
    "04_위반건축물_원상복구검토",
    "05_특수권리_지료검토",
    "06_관찰군_0~1회_5회+",
    "99_가격일정_이상검증",
]


def save_excel(df_all: pd.DataFrame, summary_df: pd.DataFrame, kst_now: datetime) -> Path:
    path = Path(f"onbid_v2_{kst_now.strftime('%Y%m%d')}.xlsx")
    with pd.ExcelWriter(path, engine="openpyxl") as writer:
        summary_df.to_excel(writer, sheet_name="00_단계별요약", index=False)
        top_df = df_all[df_all["시트분류"].isin(["01_1차권역_유찰2~4회", "02_2차권역_유찰2~4회"])].sort_values(
            by=["종합점수(100)", "법인_CapRate(%)"], ascending=[False, False]
        ).head(15)
        top_df.to_excel(writer, sheet_name="00_주목후보_TOP", index=False)
        for sh in SHEET_ORDER[1:]:
            sub = df_all[df_all["시트분류"] == sh]
            sub.to_excel(writer, sheet_name=sh, index=False)
    return path


def build_email(summary_df: pd.DataFrame, df_all: pd.DataFrame, kst_now: datetime) -> Tuple[str, str, str]:
    ts = kst_now.strftime("%Y-%m-%d %H:%M")
    total_cnt = len(df_all)
    subject = f"[온비드 v2 브리핑] {ts} KST | 총 {total_cnt}건"

    lines = [f"■ 온비드 v2.0 주간 브리핑 ({ts} KST)", f"- 총 분석 건수: {total_cnt}건", ""]
    for _, r in summary_df.iterrows():
        lines.append(f"  · {r['시트']}: {r['건수']}건")
    plain = "\n".join(lines)

    rows_html = "".join(
        f"<tr><td style='padding:6px;border:1px solid #ddd;'>{html.escape(str(r['시트']))}</td>"
        f"<td style='padding:6px;border:1px solid #ddd;text-align:right;'>{int(r['건수'])}건</td></tr>"
        for _, r in summary_df.iterrows()
    )
    html_body = f"""<!DOCTYPE html>
<html lang="ko"><body style="font-family:sans-serif;max-width:720px;margin:0 auto;padding:16px;">
<h3>온비드 v2.0 주간 브리핑 ({html.escape(ts)} KST)</h3>
<table style="border-collapse:collapse;width:100%;font-size:13px;">
<thead><tr style="background:#f1f3f4;"><th style="padding:6px;border:1px solid #ddd;text-align:left;">분류</th><th style="padding:6px;border:1px solid #ddd;text-align:right;">건수</th></tr></thead>
<tbody>{rows_html}</tbody>
</table>
<p style="font-size:12px;color:#666;">※ 전체 물건과 100점 스코어, 실행상한은 첨부된 엑셀 파일(9개 시트)을 확인하세요.</p>
</body></html>"""
    return subject, plain, html_body


def send_mail(subject: str, plain: str, html_body: str, attachment: Optional[Path] = None) -> None:
    user = os.environ.get("SMTP_USER", "").strip()
    pw = os.environ.get("SMTP_PASS", "").strip().replace(" ", "")
    to_raw = os.environ.get("OVERRIDE_MAIL_TO", "").strip() or os.environ.get("MAIL_TO", "").strip()
    recipients = [x.strip() for x in to_raw.split(",") if x.strip()]
    if not (user and pw and recipients):
        print("[안내] SMTP Secret 미설정으로 메일 발송을 생략합니다.")
        return

    msg = EmailMessage()
    msg["Subject"] = subject
    msg["From"] = user
    msg["To"] = ", ".join(recipients)
    msg.set_content(plain)
    msg.add_alternative(html_body, subtype="html")
    if attachment and attachment.exists():
        msg.add_attachment(
            attachment.read_bytes(),
            maintype="application",
            subtype="vnd.openxmlformats-officedocument.spreadsheetml.sheet",
            filename=attachment.name,
        )

    with smtplib.SMTP_SSL("smtp.gmail.com", 465, context=ssl.create_default_context(), timeout=30) as s:
        s.login(user, pw)
        s.send_message(msg, from_addr=user, to_addrs=recipients)
    print(f"[완료] 이메일 발송 성공 ({len(recipients)}명)")
