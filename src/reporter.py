# src/reporter.py
# 온비드 v2.0 통합 Excel(9개 시트) 생성 및 단일 출처(Single Source of Truth) HTML/평문 이메일 발송 모듈

from __future__ import annotations

import html
import smtplib
import urllib.parse
from datetime import datetime
from email.message import EmailMessage
from typing import Dict, List, Tuple

import openpyxl
from openpyxl.styles import Alignment, Font, PatternFill
import pandas as pd

from classifier import apply_per_notice_cap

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


def build_verification_links(cltr_mnmt_no: str, addr: str) -> Dict[str, str]:
    """인간 수행 검증 영역(원문·입지·공법규제·시세)을 지원하는 원클릭 딥링크 6종"""
    clean_addr = str(addr or "").split(" 제")[0].strip()
    q_addr = urllib.parse.quote(clean_addr)
    q_no = urllib.parse.quote(str(cltr_mnmt_no or "").strip())

    return {
        "온비드_원문": f"https://www.onbid.co.kr/op/cta/cltrdtl/collateralDetailMoveableAssetsList.do?searchCltrMnmtNo={q_no}",
        "미공_입지분석": f"https://migong.kr/?search={q_addr}",
        "인포케어_공매검색": f"https://www.infocare.co.kr/main.asp?search={q_addr}",
        "토지이음_규제확인": f"https://www.eum.go.kr/web/ar/lu/luLandDet.jsp?search={q_addr}",
        "씨리얼_종합정보": f"https://seereal.lh.or.kr/main.do?search={q_addr}",
        "네이버부동산_시세": f"https://new.land.naver.com/search?sk={q_addr}",
    }


def build_top_candidates(
    buckets: Dict[str, List[dict]],
    top_n: int = 15,
    per_notice_cap: int = 2,
) -> pd.DataFrame:
    """
    1·2차 권역 유찰 2~4회(정상) 물건에서 동일 공고 상한(2건)을 적용해 주목후보 TOP 선별
    """
    pool: List[dict] = []
    pool.extend(buckets.get("01_1차권역_유찰2~4회", []))
    pool.extend(buckets.get("02_2차권역_유찰2~4회", []))

    if not pool:
        return pd.DataFrame()

    # 점수 내림차순, 동일 점수면 Cap Rate 내림차순 정렬
    pool_sorted = sorted(
        pool,
        key=lambda x: (float(x.get("종합점수", 0) or 0), float(x.get("예상_CapRate", 0) or 0)),
        reverse=True,
    )
    capped = apply_per_notice_cap(pool_sorted, cap=per_notice_cap)
    return pd.DataFrame(capped[:top_n])


def attach_links_to_df(df: pd.DataFrame) -> pd.DataFrame:
    """DataFrame에 6종 원클릭 딥링크 컬럼 부착"""
    if df is None or df.empty:
        return pd.DataFrame() if df is None else df

    df = df.copy()
    link_rows = []
    for _, row in df.iterrows():
        no = row.get("관리번호") or row.get("cltrMngNo") or row.get("CLTR_MNMT_NO") or ""
        addr = row.get("물건명") or row.get("LDNM_ADRS") or row.get("onbidCltrNm") or ""
        link_rows.append(build_verification_links(str(no), str(addr)))

    link_df = pd.DataFrame(link_rows, index=df.index)
    for col in link_df.columns:
        df[col] = link_df[col]
    return df


def build_summary_rows(buckets: Dict[str, List[dict]], top_df: pd.DataFrame) -> List[Tuple[str, int]]:
    """HTML·평문·엑셀 요약표가 공통으로 사용하는 단일 출처 집계"""
    rows: List[Tuple[str, int]] = [("00_주목후보_TOP", len(top_df))]
    for sheet in SHEET_ORDER[1:]:
        rows.append((sheet, len(buckets.get(sheet, []))))
    return rows


def _style_worksheet(ws: openpyxl.worksheet.worksheet.Worksheet) -> None:
    """헤더 서식·자동 열너비·URL 하이퍼링크 변환"""
    header_fill = PatternFill(start_color="1F4E78", end_color="1F4E78", fill_type="solid")
    header_font = Font(color="FFFFFF", bold=True, size=10)
    link_font = Font(color="0563C1", underline="single", size=10)

    for cell in ws[1]:
        cell.fill = header_fill
        cell.font = header_font
        cell.alignment = Alignment(horizontal="center", vertical="center")

    for row in ws.iter_rows(min_row=2):
        for cell in row:
            val = str(cell.value or "")
            if val.startswith("http://") or val.startswith("https://"):
                cell.hyperlink = val
                cell.font = link_font
                header_name = str(ws.cell(row=1, column=cell.column).value or "링크")
                cell.value = header_name

    for col in ws.columns:
        max_len = max((len(str(c.value or "")) for c in col), default=8)
        ws.column_dimensions[col[0].column_letter].width = min(max(max_len + 3, 12), 45)


def export_excel_report(
    buckets: Dict[str, List[dict]],
    output_path: str,
    top_n: int = 15,
    per_notice_cap: int = 2,
) -> Tuple[str, pd.DataFrame, List[Tuple[str, int]]]:
    """9개 시트 통합 Excel 파일 생성"""
    top_df = attach_links_to_df(build_top_candidates(buckets, top_n=top_n, per_notice_cap=per_notice_cap))
    summary_rows = build_summary_rows(buckets, top_df)
    summary_df = pd.DataFrame(summary_rows, columns=["분류 시트", "건수"])

    with pd.ExcelWriter(output_path, engine="openpyxl") as writer:
        summary_df.to_excel(writer, sheet_name="00_단계별요약", index=False)
        top_df.to_excel(writer, sheet_name="00_주목후보_TOP", index=False)

        for sheet in SHEET_ORDER[1:]:
            raw_list = buckets.get(sheet, [])
            df_sheet = attach_links_to_df(pd.DataFrame(raw_list)) if raw_list else pd.DataFrame()
            df_sheet.to_excel(writer, sheet_name=sheet[:31], index=False)

    wb = openpyxl.load_workbook(output_path)
    for ws in wb.worksheets:
        _style_worksheet(ws)
    wb.save(output_path)

    return output_path, top_df, summary_rows


def build_email_html(
    timestamp_str: str,
    total_count: int,
    top_df: pd.DataFrame,
    summary_rows: List[Tuple[str, int]],
) -> str:
    """단일 출처(summary_rows, top_df) 기반 HTML 브리핑 본문"""
    summary_trs = "".join(
        f"<tr><td style='padding:6px 10px;border:1px solid #d0d7de;'>{html.escape(name)}</td>"
        f"<td style='padding:6px 10px;border:1px solid #d0d7de;text-align:right;'>{cnt}건</td></tr>"
        for name, cnt in summary_rows
    )

    top_trs = []
    for idx, (_, r) in enumerate(top_df.iterrows(), 1):
        score = r.get("종합점수", "-")
        status = html.escape(str(r.get("상태", "정상")))
        no = html.escape(str(r.get("관리번호") or r.get("cltrMngNo") or ""))
        name = html.escape(str(r.get("물건명") or r.get("onbidCltrNm") or ""))
        min_bid = r.get("최저가", "-")
        ratio = r.get("감정비율", "-")
        usbd = r.get("유찰횟수", "-")
        rent = r.get("예상월세", "-")
        cap = r.get("예상_CapRate", "-")
        max_bid = r.get("실행상한_법인", "-")

        onbid_url = html.escape(str(r.get("온비드_원문", "")))
        migong_url = html.escape(str(r.get("미공_입지분석", "")))
        infocare_url = html.escape(str(r.get("인포케어_공매검색", "")))

        top_trs.append(
            f"<tr>"
            f"<td style='padding:6px;border:1px solid #d0d7de;text-align:center;'>{idx}</td>"
            f"<td style='padding:6px;border:1px solid #d0d7de;'>{score}점<br>{status}</td>"
            f"<td style='padding:6px;border:1px solid #d0d7de;'><b>{no}</b><br>{name}</td>"
            f"<td style='padding:6px;border:1px solid #d0d7de;'>{min_bid}<br>감정 {ratio}% / 유찰 {usbd}</td>"
            f"<td style='padding:6px;border:1px solid #d0d7de;'>월 {rent}<br>Cap {cap}%</td>"
            f"<td style='padding:6px;border:1px solid #d0d7de;'>{max_bid}</td>"
            f"<td style='padding:6px;border:1px solid #d0d7de;'>"
            f"<a href='{onbid_url}'>온비드</a> · "
            f"<a href='{migong_url}'>미공</a> · "
            f"<a href='{infocare_url}'>인포케어</a>"
            f"</td>"
            f"</tr>"
        )

    top_table = (
        "".join(top_trs)
        if top_trs
        else "<tr><td colspan='7' style='padding:12px;text-align:center;'>조건을 충족하는 주목후보가 없습니다.</td></tr>"
    )

    return f"""
    <html><body style="font-family:'Malgun Gothic',Arial,sans-serif;font-size:13px;color:#24292f;">
      <h2>온비드 v2.0 주간 브리핑 ({html.escape(timestamp_str)})</h2>
      <p><b>총 분석:</b> {total_count}건 | <b>주목후보 TOP:</b> {len(top_df)}건</p>
      <h3>1. 시트별 분류 건수</h3>
      <table style="border-collapse:collapse;margin-bottom:16px;">
        <tr style="background:#f6f8fa;">
          <th style="padding:6px 10px;border:1px solid #d0d7de;">분류 시트</th>
          <th style="padding:6px 10px;border:1px solid #d0d7de;">건수</th>
        </tr>
        {summary_trs}
      </table>
      <h3>2. 주목후보 TOP (1·2차 권역 유찰 2~4회, 동일 공고 최대 2건)</h3>
      <table style="border-collapse:collapse;width:100%;">
        <tr style="background:#f6f8fa;">
          <th style="padding:6px;border:1px solid #d0d7de;">#</th>
          <th style="padding:6px;border:1px solid #d0d7de;">점수/상태</th>
          <th style="padding:6px;border:1px solid #d0d7de;">관리번호/물건명</th>
          <th style="padding:6px;border:1px solid #d0d7de;">최저가(비율/유찰)</th>
          <th style="padding:6px;border:1px solid #d0d7de;">예상월세/Cap</th>
          <th style="padding:6px;border:1px solid #d0d7de;">실행상한(법인)</th>
          <th style="padding:6px;border:1px solid #d0d7de;">검증링크</th>
        </tr>
        {top_table}
      </table>
      <p style="margin-top:16px;color:#57606a;font-size:12px;">
        ※ 전체 물건·토지이음·씨리얼·네이버부동산 딥링크는 첨부된 Excel 파일을 확인하세요.<br>
        ※ 최종 입찰 전 반드시 온비드 공매재산명세서·최신 등기부등본·건축물대장 원문을 대조하세요.
      </p>
    </body></html>
    """


def send_briefing_email(
    smtp_user: str,
    smtp_pass: str,
    mail_to: str,
    subject: str,
    html_body: str,
    attachment_path: str,
) -> None:
    """SMTP(Gmail/Naver 자동 판별) 이메일 발송"""
    msg = EmailMessage()
    msg["Subject"] = subject
    msg["From"] = smtp_user
    msg["To"] = mail_to
    msg.set_content("HTML 브리핑 본문 및 첨부 Excel 파일을 확인해 주세요.")
    msg.add_alternative(html_body, subtype="html")

    with open(attachment_path, "rb") as f:
        data = f.read()
    filename = attachment_path.split("/")[-1]
    msg.add_attachment(
        data,
        maintype="application",
        subtype="vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        filename=filename,
    )

    host = "smtp.naver.com" if "naver.com" in smtp_user.lower() else "smtp.gmail.com"
    with smtplib.SMTP_SSL(host, 465) as smtp:
        smtp.login(smtp_user, smtp_pass)
        smtp.send_message(msg)
