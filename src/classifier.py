# src/classifier.py
# 온비드 v2.0 물건 분류·이상가격 격리·권역 판정·동일 공고 쏠림 제한 모듈

from __future__ import annotations

import re
from datetime import datetime
from typing import Any, Dict, List, Tuple

# 1차 중점 권역 (시도, 시군구) 복합 매칭 — 부산 강서구 ↔ 서울 강서구 오탐 원천 차단
TIER1_PAIRS: List[Tuple[str, str]] = [
    ("서울", "강서구"),
    ("서울", "양천구"),
    ("서울", "구로구"),
    ("경기", "김포시"),
    ("경기", "고양시"),
    ("경기", "부천시"),
]

# 2차 확대 권역 (서울·경기 나머지)
TIER2_SIDO: List[str] = ["서울", "경기"]

# 강제 DROP 키워드 (해소 기간 불확실·치명적 권리 하자)
FORCE_DROP_KEYWORDS: List[str] = [
    "공유지분",
    "지분매각",
    "지분",
    "대지권미등기",
    "토지별도등기",
    "선순위가등기",
    "선순위가처분",
    "종중",
    "학교법인",
    "사회복지법인",
    "의료법인",
]

# 격리 유지(Keep & Tag) 키워드
VIOLATION_KEYWORDS: List[str] = [
    "위반건축물",
    "불법건축물",
    "무허가증축",
    "이행강제금",
    "용도변경위반",
    "경계침범",
]

SPECIAL_RIGHT_KEYWORDS: List[str] = [
    "법정지상권",
    "차지권",
    "분묘기지권",
    "유치권",
    "HUG",
    "인수조건변경",
    "선순위임차인",
    "대항력",
    "당해세",
    "교부청구",
]


def _safe_int(val: Any, default: int = 0) -> int:
    if val is None:
        return default
    try:
        s = str(val).replace(",", "").strip()
        if not s or s.lower() in ("none", "null", "nan"):
            return default
        return int(float(s))
    except (ValueError, TypeError):
        return default


def _safe_str(val: Any) -> str:
    if val is None:
        return ""
    s = str(val).strip()
    return "" if s.lower() in ("none", "null", "nan") else s


def extract_text_blob(item: Dict[str, Any]) -> str:
    """물건명·주소·특이사항·부대조건을 하나의 검색 문자열로 병합"""
    fields = [
        "onbidCltrNm", "CLTR_NM", "GOODS_NM",
        "ldnmAdrs", "LDNM_ADRS",
        "icdlCdtnCont", "pbctStatNm", "cltrUsgMclsCtgrNm", "cltrUsgSclsCtgrNm",
        "ersrExclRgtCont", "spclCond",
    ]
    return " ".join(_safe_str(item.get(f)) for f in fields if item.get(f))


def classify_tier(sido: str, sgg: str) -> str:
    """시도+시군구 조합으로 권역 분류 (부분일치 오탐 방지)"""
    sido_c = _safe_str(sido)
    sgg_c = _safe_str(sgg)

    for t_sido, t_sgg in TIER1_PAIRS:
        if t_sido in sido_c and t_sgg in sgg_c:
            return "1차권역"

    if any(t in sido_c for t in TIER2_SIDO):
        return "2차권역"

    return "기타권역"


def is_price_anomaly(
    appraisal_amt: int,
    min_bid_prc: int,
    usbd_nft: int,
) -> Tuple[bool, str]:
    """
    감정가 대비 최저가 비율 이상치 판별
    - 0원/누락
    - 유찰 0회 & 감정가 11% 이하 (보증금/오류 가격)
    - 유찰 1~4회 & 감정가 30% 미만 (공매 저감률 하한 위반, API 10% 오기재 방어)
    - 감정가 105% 초과 (오류)
    """
    if appraisal_amt <= 0 or min_bid_prc <= 0:
        return True, "금액누락/0원"

    ratio = (min_bid_prc / appraisal_amt) * 100.0
    if usbd_nft == 0 and ratio <= 11.0:
        return True, f"신건_비정상저가({ratio:.1f}%)"
    if 1 <= usbd_nft <= 4 and ratio < 30.0:
        return True, f"유찰{usbd_nft}회_비정상저가({ratio:.1f}%)"
    if ratio > 105.0:
        return True, f"감정가초과({ratio:.1f}%)"
    return False, ""


def is_schedule_anomaly(
    bid_bgng_dt: str,
    bid_end_dt: str,
    pvct_trgt_yn: str,
    max_days_ahead: int = 45,
) -> Tuple[bool, str]:
    """미래 회차(D+45일 초과) 또는 마감 경과(수의계약 불가) 여부 판별"""
    now = datetime.now()
    bgng = re.sub(r"\D", "", _safe_str(bid_bgng_dt))[:8]
    end = re.sub(r"\D", "", _safe_str(bid_end_dt))[:8]
    pvct = _safe_str(pvct_trgt_yn).upper()

    if len(bgng) == 8:
        try:
            d_bgng = datetime.strptime(bgng, "%Y%m%d")
            if (d_bgng - now).days > max_days_ahead:
                return True, f"미래회차({bgng})"
        except ValueError:
            pass

    if len(end) == 8 and pvct != "Y":
        try:
            d_end = datetime.strptime(end, "%Y%m%d")
            if d_end.date() < now.date():
                return True, f"마감경과({end})"
        except ValueError:
            pass

    return False, ""


def extract_building_group_key(item: Dict[str, Any]) -> str:
    """동일 공고번호(예: 2025-05679) 또는 동일 건물 주소 앞부분을 그룹 키로 추출"""
    cltr_no = _safe_str(item.get("cltrMngNo") or item.get("CLTR_MNMT_NO") or item.get("onbidCltrno"))
    m = re.match(r"^(\d{4}-\d{5})", cltr_no)
    if m:
        return m.group(1)
    addr = _safe_str(item.get("ldnmAdrs") or item.get("LDNM_ADRS") or item.get("onbidCltrNm"))
    return addr.split(" 제")[0].strip()[:30]


def apply_per_notice_cap(items: List[Dict[str, Any]], cap: int = 2) -> List[Dict[str, Any]]:
    """동일 공고(또는 동일 건물)당 최대 cap건(기본 2건)만 통과시켜 TOP 쏠림 방지"""
    counts: Dict[str, int] = {}
    out: List[Dict[str, Any]] = []
    for item in items:
        key = extract_building_group_key(item)
        if counts.get(key, 0) < cap:
            counts[key] = counts.get(key, 0) + 1
            out.append(item)
    return out


def classify_item(item: Dict[str, Any], prpt_div_cd: str = "0007") -> Dict[str, Any]:
    """
    단일 물건의 최종 버킷 및 리스크 태그 판정
    반환 bucket 값:
      - DROP
      - 99_가격일정_이상검증
      - 03_비압류_신탁_별도트랙
      - 04_위반건축물_원상복구검토
      - 05_특수권리_지료검토
      - 01_1차권역_유찰2~4회
      - 02_2차권역_유찰2~4회
      - 06_관찰군_0~1회_5회+
    """
    blob = extract_text_blob(item)
    sido = _safe_str(item.get("lctnSdnm") or item.get("LDNM_ADRS", "").split(" ")[0])
    sgg = _safe_str(item.get("lctnSggnm") or item.get("LDNM_ADRS"))

    apsl_amt = _safe_int(item.get("apslEvlAmt") or item.get("APSL_ASES_AVG_AMT"))
    min_bid = _safe_int(item.get("lowstBidPrcIndctCont") or item.get("MIN_BID_PRC"))
    usbd_nft = _safe_int(item.get("usbdNft") or item.get("USBD_NFT"))

    bid_bgng = _safe_str(item.get("cltrBidBgngDt") or item.get("PBCT_BEGN_DTM"))
    bid_end = _safe_str(item.get("cltrBidEndDt") or item.get("PBCT_CLS_DTM"))
    pvct = _safe_str(item.get("pvctTrgtYn"))

    # 1) 강제 DROP
    for kw in FORCE_DROP_KEYWORDS:
        if kw in blob:
            return {"bucket": "DROP", "reason": f"강제제외:{kw}", "tier": classify_tier(sido, sgg)}

    # 2) 가격·일정 이상 검증
    p_anom, p_reason = is_price_anomaly(apsl_amt, min_bid, usbd_nft)
    if p_anom:
        return {"bucket": "99_가격일정_이상검증", "reason": p_reason, "tier": classify_tier(sido, sgg)}

    s_anom, s_reason = is_schedule_anomaly(bid_bgng, bid_end, pvct)
    if s_anom:
        return {"bucket": "99_가격일정_이상검증", "reason": s_reason, "tier": classify_tier(sido, sgg)}

    tier = classify_tier(sido, sgg)

    # 3) 비압류 / 신탁 / 파산 별도 트랙
    if prpt_div_cd in ("0005", "0013") or "신탁" in blob:
        return {"bucket": "03_비압류_신탁_별도트랙", "reason": f"절차:{prpt_div_cd}", "tier": tier}

    # 4) 위반건축물 격리 유지
    for kw in VIOLATION_KEYWORDS:
        if kw in blob:
            return {"bucket": "04_위반건축물_원상복구검토", "reason": f"위반키워드:{kw}", "tier": tier}

    # 5) 특수권리 격리 유지
    for kw in SPECIAL_RIGHT_KEYWORDS:
        if kw in blob:
            return {"bucket": "05_특수권리_지료검토", "reason": f"특수권리:{kw}", "tier": tier}

    # 6) 정상 유찰 2~4회 (주력 트랙)
    if 2 <= usbd_nft <= 4:
        if tier == "1차권역":
            return {"bucket": "01_1차권역_유찰2~4회", "reason": "정상", "tier": tier}
        if tier == "2차권역":
            return {"bucket": "02_2차권역_유찰2~4회", "reason": "정상", "tier": tier}

    # 7) 관찰군 (0~1회 또는 5회+ 또는 기타 권역)
    return {"bucket": "06_관찰군_0~1회_5회+", "reason": f"유찰{usbd_nft}회/{tier}", "tier": tier}
