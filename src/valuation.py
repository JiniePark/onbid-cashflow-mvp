# src/valuation.py
# 온비드 v2.0 현금흐름·수익성·실행상한(개인/법인 병렬)·100점 평가 모듈
# main.py / reporter.py 와 모든 함수명·반환 키 100% 호환

from __future__ import annotations

import re
from typing import Any, Dict, Tuple


def _safe_int(val: Any, default: int = 0) -> int:
    if val is None:
        return default
    try:
        s = re.sub(r"[^\d.-]", "", str(val))
        if not s or s in ("-", "."):
            return default
        return int(float(s))
    except (ValueError, TypeError):
        return default


def _safe_str(val: Any) -> str:
    if val is None:
        return ""
    s = str(val).strip()
    return "" if s.lower() in ("none", "null", "nan") else s


def _fmt_manwon(amount_won: int) -> str:
    """원 단위 숫자를 '2,710만' 형식으로 포맷"""
    if amount_won <= 0:
        return "0만"
    return f"{round(amount_won / 10000):,}만"


def _extract_rent_from_detail(detail: Dict[str, Any], appraisal_amt: int) -> Tuple[int, int, str]:
    """
    상세 API(점유관계·임대차)에 보증금·월세 실측치가 있으면 우선 사용하고,
    없으면 감정가의 80% × 연 5.5% 보수적 벤치마크로 추정한다.
    반환: (보증금_원, 월세_원, 근거구분)
    """
    if isinstance(detail, dict):
        for list_key, label in (("ocpyRelList", "명세서(점유관계)"), ("leasInfList", "명세서(임대차)")):
            rows = detail.get(list_key)
            if isinstance(rows, list) and rows:
                dep_sum = 0
                rent_sum = 0
                for r in rows:
                    if not isinstance(r, dict):
                        continue
                    dep_sum += _safe_int(
                        r.get("grntAmt") or r.get("deposit") or r.get("leasGrntAmt") or r.get("rntGrtAmt")
                    )
                    rent_sum += _safe_int(
                        r.get("mmRnt") or r.get("rent") or r.get("mthRntAmt") or r.get("mnthRentAmt")
                    )
                if dep_sum > 0 or rent_sum > 0:
                    return dep_sum, rent_sum, label

    # 실측치 부재 시 보수적 벤치마크 (감정가 80% × 연 5.5%)
    est_price = int(appraisal_amt * 0.80)
    est_rent = int(round((est_price * 0.055) / 12.0, -4))
    est_deposit = est_rent * 15
    return est_deposit, est_rent, "추정(벤치마크)"


def _estimate_reserve(min_bid: int) -> int:
    """최저가 구간별 명도·수리·체납관리비 기본 예비비"""
    if min_bid < 100_000_000:
        return 5_000_000
    if min_bid < 300_000_000:
        return 10_000_000
    if min_bid < 500_000_000:
        return 15_000_000
    return 20_000_000


def evaluate_item(
    item: Dict[str, Any],
    detail: Dict[str, Any] | None = None,
    cfg: Dict[str, Any] | None = None,
) -> Dict[str, Any]:
    """
    단일 온비드 물건의 현금흐름·취득세(개인 vs 법인 병렬)·실행상한·100점 평가 수행.
    src/main.py 의 `from valuation import evaluate_item` 호출 규격에 맞춤.
    """
    detail = detail or {}
    cfg = cfg or {}

    target_cap = float(cfg.get("min_cap_rate", 7.5)) / 100.0
    if target_cap <= 0:
        target_cap = 0.075

    cltr_no = _safe_str(
        item.get("cltrMngNo") or item.get("CLTR_MNMT_NO") or item.get("onbidCltrno")
    )
    name = _safe_str(
        item.get("onbidCltrNm") or item.get("CLTR_NM") or item.get("GOODS_NM")
    )
    sido = _safe_str(item.get("lctnSdnm"))
    sgg = _safe_str(item.get("lctnSggnm"))
    usg_m = _safe_str(item.get("cltrUsgMclsCtgrNm"))
    usg_s = _safe_str(item.get("cltrUsgSclsCtgrNm"))
    full_name = f"{sgg}·{name}" if (sgg and sgg not in name) else name

    apsl_amt = _safe_int(
        item.get("apslEvlAmt") or item.get("APSL_ASES_AVG_AMT") or detail.get("apslEvlAmt")
    )
    min_bid = _safe_int(
        item.get("lowstBidPrcIndctCont") or item.get("MIN_BID_PRC") or detail.get("lowstBidPrcIndctCont")
    )
    usbd_nft = _safe_int(item.get("usbdNft") or item.get("USBD_NFT") or detail.get("usbdNft"))
    bid_end = _safe_str(item.get("cltrBidEndDt") or item.get("PBCT_CLS_DTM"))

    ratio = round((min_bid / apsl_amt) * 100.0, 1) if apsl_amt > 0 and min_bid > 0 else 0.0
    deposit, monthly_rent, rent_source = _extract_rent_from_detail(detail, apsl_amt)
    reserve = _estimate_reserve(min_bid)

    # 주택 여부 판별 (개인 1.3% vs 법인 12.4% / 비주택 공통 4.6%)
    is_housing = any(k in (usg_m + usg_s + name) for k in ("주거", "주택", "아파트", "다세대", "연립", "빌라", "단독", "다가구"))
    tax_rate_ind = 0.013 if is_housing else 0.046
    tax_rate_corp = 0.124 if is_housing else 0.046

    annual_rent = monthly_rent * 12
    annual_noi = int(annual_rent * 0.90)  # 공실·유지비 10% 보수적 차감

    # 법인 기준 실투입자본 및 Cap Rate
    corp_cost = int(min_bid * (1.0 + tax_rate_corp)) + reserve
    corp_equity = max(corp_cost - deposit, 10_000_000)
    cap_rate_corp = round((annual_noi / corp_equity) * 100.0, 2)

    # 개인 기준 실행상한 & 법인 기준 실행상한 (목표 Cap Rate 역산)
    max_bid_corp = int(max(((annual_noi / target_cap) + deposit - reserve) / (1.0 + tax_rate_corp), 0))
    max_bid_ind = int(max(((annual_noi / target_cap) + deposit - reserve) / (1.0 + tax_rate_ind), 0))

    # 100점 평가 (권리·트랙 30 + 대장/기본 15 + 수익성 20 + 임대근거 15 + 유찰·권역 20)
    bucket = _safe_str(item.get("_bucket"))
    tier = _safe_str(item.get("_tier"))

    score_rights = 30 if bucket in ("01_1차권역_유찰2~4회", "02_2차권역_유찰2~4회") else 18
    score_bld = 12  # 건축물대장 미연동 기본치
    score_yield = 20 if cap_rate_corp >= 10.0 else (15 if cap_rate_corp >= 7.5 else (10 if cap_rate_corp >= 5.0 else 4))
    score_rent = 15 if rent_source.startswith("명세서") else 6
    score_loc = 18 if tier == "1차권역" else (12 if tier == "2차권역" else 6)
    total_score = int(score_rights + score_bld + score_yield + score_rent + score_loc)

    return {
        "관리번호": cltr_no,
        "cltrMngNo": cltr_no,
        "종합점수": total_score,
        "권역": tier,
        "상태": _safe_str(item.get("_reason")) or "정상",
        "물건명": full_name,
        "시도": sido,
        "시군구": sgg,
        "용도": f"{usg_m}/{usg_s}".strip("/"),
        "감정가": _fmt_manwon(apsl_amt),
        "감정가_원": apsl_amt,
        "최저가": _fmt_manwon(min_bid),
        "최저가_원": min_bid,
        "감정비율": ratio,
        "유찰횟수": usbd_nft,
        "임대료근거": rent_source,
        "예상보증금": _fmt_manwon(deposit),
        "예상월세": _fmt_manwon(monthly_rent),
        "예상_CapRate": cap_rate_corp,
        "실행상한_법인": _fmt_manwon(max_bid_corp),
        "실행상한_법인_원": max_bid_corp,
        "실행상한_개인": _fmt_manwon(max_bid_ind),
        "입찰마감일": bid_end,
    }
