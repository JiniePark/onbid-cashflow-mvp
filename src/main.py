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


def _parse_lowst(it: dict) -> float:
    raw = str(it.get("lowstBidPrcIndctCont") or it.get("lowstBidPrc") or "0").replace(",", "").strip()
    try:
        return float(raw) if raw and "비공개" not in raw else 0.0
    except ValueError:
        return 0.0


def main() -> None:
    kst_now = datetime.now(KST)
    cfg = yaml.safe_load(Path("config.yaml").read_text(encoding="utf-8"))
    api_key = os.environ.get("DATA_GO_KR_KEY", "").strip()
    if not api_key:
        raise ValueError("DATA_GO_KR_KEY 환경변수가 비어 있습니다.")

    max_detail = int(os.environ.get("MAX_DETAIL_CALLS") or 60)
    if os.environ.get("MIN_CAP_RATE"):
        cfg["valuation"]["target_cap_rate"] = float(os.environ["MIN_CAP_RATE"]) / 100.0

    seen = load_seen()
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

    # 1) 중복 제거 + 감정가 상한 + seen_ids 필터(신규 or 추가유찰/가격하락만 통과)
    dedup = {}
    for it in raw_items:
        cid = str(it.get("cltrMngNo") or it.get("onbidCltrno") or "").strip()
        if not cid:
            continue
        lowst = _parse_lowst(it)
        apsl = float(it.get("apslEvlAmt") or 0)
        usbd = int(it.get("usbdNft") or 0)
        if apsl <= 0 or apsl > max_apsl or lowst <= 0:
            continue

        prev = seen.get(cid)
        if prev and prev.get("last_min_bid", 0) > 0:
            # 기존보다 최저가가 내려가거나 유찰이 늘어난 경우에만 재알림
            if lowst >= prev["last_min_bid"] and usbd <= prev.get("last_usbd_nft", 0):
                continue

        it["관리번호"] = cid
        it["lowstBidPrc"] = lowst
        it["usbdNft"] = usbd
        dedup[cid] = it

    # 2) 전체 풀을 먼저 분류(classifier)한 뒤, 정상 버킷 우선으로 쿼터(60건) 배정
    buckets = {
        "01_1차권역_유찰2~4회": [],
        "02_2차권역_유찰2~4회": [],
        "03_비압류_신탁_별도트랙": [],
        "04_위반건축물_원상복구검토": [],
        "05_특수권리_지료검토": [],
        "06_관찰군_0~1회_5회+": [],
        "99_가격일정_이상검증": [],
    }
    for it in dedup.values():
        b, reason, note = classify_item(it, cfg)
        if b == "DROP":
            continue
        it["시트분류"] = b
        it["유찰원인태그"] = reason
        it["비고"] = note
        buckets.setdefault(b, []).append(it)

    print(
        "[1차분류 풀] "
        + " | ".join(f"{k}:{len(v)}" for k, v in buckets.items())
    )

    # 정상 물건 우선 선별 (1차 -> 2차 -> 특수/위반 -> 비압류 -> 관찰 -> 이상격리 순)
    q_t1 = cfg["scan"].get("detail_quota_tier1", 30)
    q_t2 = cfg["scan"].get("detail_quota_tier2", 15)
    q_b = cfg["scan"].get("detail_quota_track_b", 15)

    selected = []
    # 1차 권역 우선
    for b_name, quota in [
        ("01_1차권역_유찰2~4회", q_t1),
        ("02_2차권역_유찰2~4회", q_t2),
        ("04_위반건축물_원상복구검토", 5),
        ("05_특수권리_지료검토", 5),
        ("03_비압류_신탁_별도트랙", q_b),
        ("06_관찰군_0~1회_5회+", 10),
        ("99_가격일정_이상검증", 5),
    ]:
        if len(selected) >= max_detail:
            break
        take = min(quota, max_detail - len(selected))
        selected.extend(buckets.get(b_name, [])[:take])

    print(f"[선별 완료] 상세조회·교차검증 대상 {len(selected)}/{max_detail}건")

    # 3) 상세 API + 건축물대장 교차검증
    records = []
    for idx, it in enumerate(selected, 1):
        cid = it["관리번호"]
        cond_no = str(it.get("pbctCdtnNo") or "")
        print(f"  ({idx}/{len(selected)}) 상세·대장 조회: {cid}")

        detail = onbid.fetch_detail(cid, cond_no)
        if detail:
            # 상세 API에서 갱신된 주소·특이사항·위반 여부 반영
            if detail.get("zadrNm"):
                it["zadrNm"] = detail["zadrNm"]

        pnu = str(it.get("rdnmPnu") or detail.get("rdnmPnu") or "")
        bld_info = bld.check_building(pnu)
        it["bld_main_purps"] = bld_info["main_purps"]
        it["bld_viol_yn"] = bld_info["viol_yn"]
        it["bld_checked"] = bld_info["checked"]
        it["bld_mismatch"] = ("근린생활" in str(it.get("cltrUsgSclsCtgrNm") or "")) and ("주택" in bld_info["main_purps"])

        # 건축물대장 위반건축물 반영해 버킷 재확인
        if it["bld_viol_yn"] == "Y" and it["시트분류"].startswith(("01_", "02_")):
            it["시트분류"] = "04_위반건축물_원상복구검토"
            it["유찰원인태그"] = "위반·용도 추정"
            it["비고"] = "건축물대장 위반건축물 확인"

        it.update(evaluate_cashflow_and_score(it, cfg))
        records.append({
            "관리번호": cid,
            "물건명": it.get("onbidCltrNm", ""),
            "재산유형": it.get("prptDivNm", ""),
            "시도": it.get("lctnSdnm", ""),
            "시군구": it.get("lctnSggnm", ""),
            "감정가(원)": int(float(it.get("apslEvlAmt") or 0)),
            "최저입찰가(원)": int(it["lowstBidPrc"]),
            "유찰횟수": int(it.get("usbdNft") or 0),
            "입찰시작일": str(it.get("cltrBidBgngDt") or "")[:8],
            "건축물대장_주용도": it["bld_main_purps"],
            "위반여부": it["bld_viol_yn"],
            "용도불일치": it["bld_mismatch"],
            "시트분류": it["시트분류"],
            "유찰원인태그": it["유찰원인태그"],
            "비고": it["비고"],
            "예상월세(원)": it["예상월세(원)"],
            "개인_CapRate(%)": it["개인_CapRate(%)"],
            "법인_CapRate(%)": it["법인_CapRate(%)"],
            "실행상한_MaxBid(법인)": it["실행상한_MaxBid(법인)"],
            "종합점수(100)": it["종합점수(100)"],
        })

    df_all = (
        pd.DataFrame(records)
        if records
        else pd.DataFrame(columns=["관리번호", "최저입찰가(원)", "유찰횟수", "시트분류", "종합점수(100)", "법인_CapRate(%)"])
    )
    summary_rows = [{"시트": sh, "건수": int((df_all["시트분류"] == sh).sum())} for sh in SHEET_ORDER]
    summary_df = pd.DataFrame(summary_rows)

    excel_path = save_excel(df_all, summary_df, kst_now)
    subject, plain, html_body = build_email(summary_df, df_all, kst_now)
    send_mail(subject, plain, html_body, attachment=excel_path)

    today_str = kst_now.strftime("%Y-%m-%d")
    for cid, lowst, usbd in zip(df_all["관리번호"], df_all["최저입찰가(원)"], df_all["유찰횟수"]):
        seen[str(cid)] = {"last_min_bid": int(lowst), "last_usbd_nft": int(usbd), "last_seen_dt": today_str}
    SEEN_PATH.write_text(json.dumps(seen, ensure_ascii=False, indent=2), encoding="utf-8")
    print(f"[완료] onbid_v2 실행 종료 (총 {len(df_all)}건, seen {len(seen)}건)")
