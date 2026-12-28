import json
import os
from datetime import datetime, timedelta, timezone
from pathlib import Path
import pandas as pd
import yaml

from src.bld_registry_client import BldRegistryClient
from src.classifier import classify_item
from src.onbid_client import OnbidClient
from src.reporter import SHEET_ORDER, build_email, save_excel, send_mail
from src.valuation import evaluate_cashflow_and_score

KST = timezone(timedelta(hours=9))
SEEN_PATH = Path("seen_ids.json")


def load_seen() -> dict:
    if not SEEN_PATH.exists():
        return {}
    raw = json.loads(SEEN_PATH.read_text(encoding="utf-8"))
    if isinstance(raw, list):
        return {str(k): {"last_min_bid": 0, "last_usbd_nft": 0, "last_seen_dt": ""} for k in raw}
    out = {}
    for k, v in raw.items():
        if isinstance(v, dict):
            out[str(k)] = v
        else:
            out[str(k)] = {"last_min_bid": int(v or 0), "last_usbd_nft": 0, "last_seen_dt": ""}
    return out


def main() -> None:
    kst_now = datetime.now(KST)
    cfg = yaml.safe_load(Path("config.yaml").read_text(encoding="utf-8"))
    api_key = os.environ.get("DATA_GO_KR_KEY", "").strip()
    if not api_key:
        raise ValueError("DATA_GO_KR_KEY 환경변수가 비어 있습니다.")

    max_detail = int(os.environ.get("MAX_DETAIL_CALLS") or 60)
    if os.environ.get("MIN_CAP_RATE"):
        cfg["valuation"]["target_cap_rate"] = float(os.environ["MIN_CAP_RATE"]) / 100.0

    onbid = OnbidClient(api_key)
    bld = BldRegistryClient(api_key)

    max_apsl = cfg["filter"]["max_appraisal_krw"]
    raw_items = []
    for prpt, pvct, pages in [
        ("0007", "N", cfg["scan"]["list_pages_0007_normal"]),
        ("0007", "Y", cfg["scan"]["list_pages_0007_pvct"]),
        ("0005", "N", cfg["scan"]["list_pages_0005"]),
        ("0013", "N", cfg["scan"]["list_pages_0013"]),
    ]:
        items = onbid.fetch_list(prpt, pvct, max_pages=pages, max_appraisal=max_apsl)
        for it in items:
            it["prptDivCd"] = prpt
            it["pvctTrgtYn"] = pvct
            raw_items.append(it)

    # 중복 제거 및 감정가 상한 필터
    dedup = {}
    for it in raw_items:
        cid = str(it.get("cltrMngNo") or it.get("onbidCltrno") or "").strip()
        if not cid:
            continue
        it["관리번호"] = cid
        lowst_raw = str(it.get("lowstBidPrcIndctCont") or it.get("lowstBidPrc") or "0").replace(",", "")
        it["lowstBidPrc"] = float(lowst_raw) if lowst_raw.replace(".", "").isdigit() else 0.0
        apsl = float(it.get("apslEvlAmt") or 0)
        if apsl <= 0 or apsl > max_apsl:
            continue
        dedup[cid] = it

    candidates = list(dedup.values())[:max_detail]
    records = []
    for it in candidates:
        pnu = str(it.get("rdnmPnu") or "")
        bld_info = bld.check_building(pnu)
        it["bld_main_purps"] = bld_info["main_purps"]
        it["bld_viol_yn"] = bld_info["viol_yn"]
        it["bld_checked"] = bld_info["checked"]
        it["bld_mismatch"] = ("근린생활" in str(it.get("cltrUsgSclsCtgrNm") or "")) and ("주택" in bld_info["main_purps"])

        bucket, reason, note = classify_item(it, cfg)
        if bucket == "DROP":
            continue
        it["시트분류"] = bucket
        it["유찰원인태그"] = reason
        it["비고"] = note
        it.update(evaluate_cashflow_and_score(it, cfg))
        records.append({
            "관리번호": it["관리번호"],
            "물건명": it.get("onbidCltrNm", ""),
            "재산유형": it.get("prptDivNm", ""),
            "시도": it.get("lctnSdnm", ""),
            "시군구": it.get("lctnSggnm", ""),
            "감정가(원)": int(float(it.get("apslEvlAmt") or 0)),
            "최저입찰가(원)": int(it["lowstBidPrc"]),
            "유찰횟수": int(it.get("usbdNft") or 0),
            "건축물대장_주용도": it["bld_main_purps"],
            "위반여부": it["bld_viol_yn"],
            "용도불일치": it["bld_mismatch"],
            "시트분류": bucket,
            "유찰원인태그": reason,
            "비고": note,
            "예상월세(원)": it["예상월세(원)"],
            "개인_CapRate(%)": it["개인_CapRate(%)"],
            "법인_CapRate(%)": it["법인_CapRate(%)"],
            "실행상한_MaxBid(법인)": it["실행상한_MaxBid(법인)"],
            "종합점수(100)": it["종합점수(100)"],
        })

    df_all = pd.DataFrame(records) if records else pd.DataFrame(columns=["관리번호", "최저입찰가(원)", "유찰횟수", "시트분류", "종합점수(100)", "법인_CapRate(%)"])
    summary_rows = [{"시트": sh, "건수": int((df_all["시트분류"] == sh).sum())} for sh in SHEET_ORDER]
    summary_df = pd.DataFrame(summary_rows)

    excel_path = save_excel(df_all, summary_df, kst_now)
    subject, plain, html_body = build_email(summary_df, df_all, kst_now)
    send_mail(subject, plain, html_body, attachment=excel_path)

    # seen_ids.json 갱신 (zip 직접 참조로 row._2 AttributeError 영구 차단)
    seen = load_seen()
    today_str = kst_now.strftime("%Y-%m-%d")
    for cid, lowst, usbd in zip(df_all["관리번호"], df_all["최저입찰가(원)"], df_all["유찰횟수"]):
        seen[str(cid)] = {"last_min_bid": int(lowst), "last_usbd_nft": int(usbd), "last_seen_dt": today_str}
    SEEN_PATH.write_text(json.dumps(seen, ensure_ascii=False, indent=2), encoding="utf-8")
    print(f"[완료] onbid_v2 실행 종료 (총 {len(df_all)}건, seen {len(seen)}건)")
