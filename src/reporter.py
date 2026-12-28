import html
import os
import smtplib
import ssl
import urllib.parse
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


def _build_top_df(df_all: pd.DataFrame, limit: int = 15) -> pd.DataFrame:
    if df_all.empty or "시트분류" not in df_all.columns:
        return pd.DataFrame()
    return (
        df_all[df_all["시트분류"].isin(["01_1차권역_유찰2~4회", "02_2차권역_유찰2~4회"])]
        .sort_values(by=["종합점수(100)", "법인_CapRate(%)"], ascending=[False, False])
        .head(limit)
        .reset_index(drop=True)
    )


def _format_krw_man(val) -> str:
    try:
        n = int(float(val or 0))
        return f"{n // 10000:,}만" if n > 0 else "-"
    except (ValueError, TypeError):
        return "-"


def _build_onbid_url(mgmt_no: str) -> str:
    q = urllib.parse.quote(str(mgmt_no or "").strip())
    return f"https://www.onbid.co.kr/op/cta/cltrdtl/collateralDetailMoveableAssetsList.do?searchCltrMnmtNo={q}" if q else ""


def _build_migong_url(sido: str, sgg: str, name: str) -> str:
    query = f"{sido} {sgg} {name}".strip()
    return f"https://migong.kr/?search={urllib.parse.quote(query)}" if query else ""


def save_excel(df_all: pd.DataFrame, summary_df: pd.DataFrame, kst_now: datetime) -> Path:
    path = Path(f"onbid_v2_{kst_now.strftime('%Y%m%d')}.xlsx")
    top_df = _build_top_df(df_all, limit=15)

    with pd.ExcelWriter(path, engine="openpyxl") as writer:
        summary_df.to_excel(writer, sheet_name="00_단계별요약", index=False)
        top_df.to_excel(writer, sheet_name="00_주목후보_TOP", index=False)
        for sh in SHEET_ORDER[1:]:
            sub = df_all[df_all["시트분류"] == sh] if not df_all.empty else pd.DataFrame(columns=df_all.columns)
            sub.to_excel(writer, sheet_name=sh, index=False)
    return path


def _render_top_html_table(top_df: pd.DataFrame) -> str:
    if top_df.empty:
        return (
            "<div style='padding:12px;background:#f8f9fa;border:1px solid #dee2e6;"
            "font-size:13px;color:#495057;margin-top:8px;'>"
            "이번 실행에서 1·2차 권역 유찰 2~4회(주목후보 TOP) 기준을 통과한 물건이 없습니다. "
            "첨부 엑셀의 03~06 시트를 확인하세요.</div>"
        )

    rows_html = []
    for idx, r in top_df.iterrows():
        cid = str(r.get("관리번호", ""))
        name = str(r.get("물건명", ""))
        sido = str(r.get("시도", ""))
        sgg = str(r.get("시군구", ""))
        apsl = float(r.get("감정가(원)", 0) or 0)
        lowst = float(r.get("최저입찰가(원)", 0) or 0)
        ratio_pct = f"{(lowst / apsl * 100):.1f}%" if apsl > 0 else "-"
        usbd = int(r.get("유찰횟수", 0) or 0)
        rent = _format_krw_man(r.get("예상월세(원)", 0))
        cap_corp = f"{float(r.get('법인_CapRate(%)', 0) or 0):.2f}%"
        max_bid = _format_krw_man(r.get("실행상한_MaxBid(법인)", 0))
        score = int(r.get("종합점수(100)", 0) or 0)
        viol = str(r.get("위반여부", ""))
        mismatch = bool(r.get("용도불일치", False))
        tag = "⚠위반/불일치" if (viol == "Y" or mismatch) else "정상"
        tag_color = "#c62828" if "위반" in tag else "#1b5e20"

        onbid_url = _build_onbid_url(cid)
        migong_url = _build_migong_url(sido, sgg, name)

        links = []
        if onbid_url:
            links.append(f"<a href='{html.escape(onbid_url, quote=True)}' style='color:#1565c0;text-decoration:none;'>온비드</a>")
        if migong_url:
            links.append(f"<a href='{html.escape(migong_url, quote=True)}' style='color:#2e7d32;text-decoration:none;'>미공</a>")
        links_html = " · ".join(links) if links else "-"

        rows_html.append(
            f"<tr style='border-bottom:1px solid #e0e0e0;'>"
            f"<td style='padding:6px;border:1px solid #ddd;text-align:center;font-size:12px;'>{idx + 1}</td>"
            f"<td style='padding:6px;border:1px solid #ddd;font-size:12px;text-align:center;'>"
            f"<strong>{score}점</strong><br><span style='color:{tag_color};font-size:11px;'>{tag}</span></td>"
            f"<td style='padding:6px;border:1px solid #ddd;font-size:12px;'>"
            f"<strong>{html.escape(cid)}</strong><br>"
            f"{html.escape(sgg)} · {html.escape(name[:40])}{'...' if len(name) > 40 else ''}</td>"
            f"<td style='padding:6px;border:1px solid #ddd;text-align:right;font-size:12px;white-space:nowrap;'>"
            f"{_format_krw_man(lowst)}<br><span style='color:#666;font-size:11px;'>감정 {ratio_pct} / 유찰 {usbd}</span></td>"
            f"<td style='padding:6px;border:1px solid #ddd;text-align:right;font-size:12px;white-space:nowrap;'>"
            f"월 {rent}<br><strong style='color:#1b5e20;'>Cap {cap_corp}</strong></td>"
            f"<td style='padding:6px;border:1px solid #ddd;text-align:right;font-size:12px;white-space:nowrap;'>{max_bid}</td>"
            f"<td style='padding:6px;border:1px solid #ddd;text-align:center;font-size:12px;white-space:nowrap;'>{links_html}</td>"
            f"</tr>"
        )

    return (
        "<table cellspacing='0' cellpadding='0' style='border-collapse:collapse;width:100%;font-size:12px;margin-top:8px;'>"
        "<thead><tr style='background:#1F4E78;color:#ffffff;'>"
        "<th style='padding:7px;border:1px solid #ddd;'>#</th>"
        "<th style='padding:7px;border:1px solid #ddd;'>점수/상태</th>"
        "<th style='padding:7px;border:1px solid #ddd;text-align:left;'>관리번호 / 물건명</th>"
        "<th style='padding:7px;border:1px solid #ddd;text-align:right;'>최저가(비율/유찰)</th>"
        "<th style='padding:7px;border:1px solid #ddd;text-align:right;'>예상월세/Cap</th>"
        "<th style='padding:7px;border:1px solid #ddd;text-align:right;'>실행상한(법인)</th>"
        "<th style='padding:7px;border:1px solid #ddd;'>링크</th>"
        "</tr></thead>"
        f"<tbody>{''.join(rows_html)}</tbody>"
        "</table>"
    )


def build_email(summary_df: pd.DataFrame, df_all: pd.DataFrame, kst_now: datetime) -> Tuple[str, str, str]:
    ts = kst_now.strftime("%Y-%m-%d %H:%M")
    total_cnt = len(df_all)
    top_df = _build_top_df(df_all, limit=15)
    top_cnt = len(top_df)
    subject = f"[온비드 v2 브리핑] {ts} KST | 총 {total_cnt}건 (주목후보 {top_cnt}건)"

    # 1) 평문 요약
    lines = [
        f"■ 온비드 v2.0 주간 브리핑 ({ts} KST)",
        f"- 총 분석 건수: {total_cnt}건 / 주목후보 TOP: {top_cnt}건",
        "",
        "[1. 시트별 분류 건수]",
    ]
    for _, r in summary_df.iterrows():
        lines.append(f"  · {r['시트']}: {int(r['건수'])}건")

    if not top_df.empty:
        lines.append("")
        lines.append("[2. 주목후보 TOP 요약]")
        for idx, r in top_df.head(10).iterrows():
            lines.append(
                f"  {idx + 1}. [{int(r.get('종합점수(100)', 0))}점] {r.get('관리번호')} "
                f"({r.get('시군구')}) | 최저 {_format_krw_man(r.get('최저입찰가(원)'))} "
                f"| Cap {float(r.get('법인_CapRate(%)', 0)):.2f}% "
                f"| 상한 {_format_krw_man(r.get('실행상한_MaxBid(법인)'))}"
            )
    lines.append("")
    lines.append("※ 전체 9개 시트 및 세부 수치는 첨부된 엑셀 파일을 확인하세요.")
    plain = "\n".join(lines)

    # 2) HTML 요약 (네이버·모바일 메일 호환 인라인 스타일)
    summary_rows_html = "".join(
        f"<tr>"
        f"<td style='padding:6px 10px;border:1px solid #ddd;'>{html.escape(str(r['시트']))}</td>"
        f"<td style='padding:6px 10px;border:1px solid #ddd;text-align:right;'><strong>{int(r['건수'])}건</strong></td>"
        f"</tr>"
        for _, r in summary_df.iterrows()
    )
    top_table_html = _render_top_html_table(top_df)

    html_body = f"""<!DOCTYPE html>
<html lang="ko">
<body style="font-family:'Apple SD Gothic Neo','Malgun Gothic',Arial,sans-serif;max-width:860px;margin:0 auto;padding:16px;color:#222;">
  <h3 style="margin:0 0 6px;border-bottom:2px solid #1F4E78;padding-bottom:8px;">
    온비드 v2.0 주간 브리핑 ({html.escape(ts)} KST)
  </h3>
  <p style="font-size:13px;color:#555;margin:6px 0 14px;">
    총 분석: <strong>{total_cnt}건</strong> &nbsp;|&nbsp; 주목후보 TOP: <strong style="color:#1b5e20;">{top_cnt}건</strong>
  </p>

  <h4 style="margin:14px 0 6px;font-size:14px;color:#1F4E78;">1. 시트별 분류 건수</h4>
  <table cellspacing="0" cellpadding="0" style="border-collapse:collapse;width:100%;max-width:460px;font-size:13px;">
    <thead>
      <tr style="background:#f1f3f4;">
        <th style="padding:6px 10px;border:1px solid #ddd;text-align:left;">분류 시트</th>
        <th style="padding:6px 10px;border:1px solid #ddd;text-align:right;">건수</th>
      </tr>
    </thead>
    <tbody>{summary_rows_html}</tbody>
  </table>

  <h4 style="margin:20px 0 6px;font-size:14px;color:#1F4E78;">2. 주목후보 TOP (1·2차 권역 유찰 2~4회, 최대 15건)</h4>
  {top_table_html}

  <p style="font-size:12px;color:#666;margin-top:14px;">
    ※ 전체 물건·위반건축물·비압류/신탁 등 9개 시트 전체 데이터는 첨부된 엑셀 파일(<code>onbid_v2_{kst_now.strftime('%Y%m%d')}.xlsx</code>)을 확인하세요.<br>
    ※ 최종 입찰 전 반드시 온비드 공매재산명세서·최신 등기부등본·건축물대장 원문을 대조하세요.
  </p>
</body>
</html>"""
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
