from datetime import datetime, timedelta, timezone
from typing import Tuple

KST = timezone(timedelta(hours=9))

DROP_KEYWORDS = [
    "공유지분", "지분매각", "지분", "대지권미등기", "토지별도등기",
    "선순위가등기", "선순위가처분", "파산", "회생", "종중",
    "학교법인", "사회복지법인", "의료법인", "개발제한구역", "보전산지", "상수원보호구역",
]
VIOL_KEYWORDS = ["위반건축물", "이행강제금", "불법증축", "무단증축"]
SPECIAL_RIGHT_KEYWORDS = ["법정지상권", "차지권", "분묘기지권", "HUG", "인수조건변경", "선순위임차인", "당해세"]


def _parse_dt(val: str):
    s = str(val or "").strip()[:8]
    if len(s) == 8 and s.isdigit():
        return datetime.strptime(s, "%Y%m%d").replace(tzinfo=KST)
    return None


def classify_item(row: dict, cfg: dict) -> Tuple[str, str, str]:
    """(bucket, fail_reason_tag, right_note) 반환"""
    name = str(row.get("onbidCltrNm") or "")
    prpt = str(row.get("prptDivCd") or "")
    pvct = str(row.get("pvctTrgtYn") or "N")
    usbd = int(row.get("usbdNft") or 0)
    apsl = float(row.get("apslEvlAmt") or 0)
    lowst = float(row.get("lowstBidPrc") or 0)
    sgg = str(row.get("lctnSggnm") or "")
    sido = str(row.get("lctnSdnm") or "")
    bgng = _parse_dt(row.get("cltrBidBgngDt"))
    end = _parse_dt(row.get("cltrBidEndDt"))
    now = datetime.now(KST)

    if end and end < now - timedelta(days=1) and pvct != "Y":
        return "DROP", "마감경과", "입찰마감 경과"

    if any(kw in name for kw in DROP_KEYWORDS):
        return "DROP", "치명적권리/주체", "강제 배제 키워드 검출"

    # 진짜 이상가격(유찰 0회인데 감정가 11% 이하)만 99번 시트로 격리
    ratio = (lowst / apsl) if apsl > 0 else 0
    if apsl > 0 and ratio <= cfg["filter"]["anomaly_ratio_max"] and usbd == 0:
        return "99_가격일정_이상검증", "이상저가(10%이하)", "유찰 0회 과다할인"

    # 미래회차(D+45 초과)는 버킷을 막지 않고 비고 태그로만 표기
    future_note = ""
    if bgng and (bgng - now).days > cfg["filter"]["max_days_to_bid"]:
        future_note = f" [미래회차:{bgng.strftime('%Y-%m-%d')}]"

    if prpt in ("0005", "0013") or "신탁" in name:
        return "03_비압류_신탁_별도트랙", "비압류/신탁", f"트랙 B 별도 검토{future_note}"

    if row.get("bld_viol_yn") == "Y" or any(kw in name for kw in VIOL_KEYWORDS):
        return "04_위반건축물_원상복구검토", "위반·용도 추정", f"원상복구·이행강제금 확인{future_note}"

    if any(kw in name for kw in SPECIAL_RIGHT_KEYWORDS):
        return "05_특수권리_지료검토", "권리·명도 추정", f"등기부·지료/인수권리 확인{future_note}"

    f_min = cfg["filter"]["target_fail_min"]
    f_max = cfg["filter"]["target_fail_max"]
    if not (f_min <= usbd <= f_max):
        return "06_관찰군_0~1회_5회+", "공매·입지 추정", f"유찰 {usbd}회{future_note}"

    if any(t in sgg for t in cfg["regions"]["tier1"]):
        return "01_1차권역_유찰2~4회", "가격/고평가 추정", f"1차 중점권역{future_note}"
    if any(s in sido for s in cfg["regions"]["tier2_sido"]):
        return "02_2차권역_유찰2~4회", "가격/고평가 추정", f"2차 확대권역{future_note}"
    return "06_관찰군_0~1회_5회+", "공매·입지 추정", f"권역 외{future_note}"
