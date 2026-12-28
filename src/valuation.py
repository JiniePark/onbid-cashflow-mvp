def evaluate_cashflow_and_score(row: dict, cfg: dict) -> dict:
    apsl = float(row.get("apslEvlAmt") or 0)
    lowst = float(row.get("lowstBidPrc") or 0)
    usbd = int(row.get("usbdNft") or 0)
    reserve = float(cfg["valuation"]["repair_reserve_krw"])
    target_cap = float(cfg["valuation"]["target_cap_rate"])

    est_market = apsl * 0.80
    est_rent_m = round((est_market * 0.055) / 12, -4)
    est_deposit = est_rent_m * 15

    # 개인(1주택 보유 가정 8.4%) vs 법인(12.4%) 병렬 취득원가
    cost_ind = lowst * 1.084 + 1_000_000 + reserve
    cost_corp = lowst * 1.124 + 1_000_000 + reserve
    cap_ind = round(((est_rent_m * 12) / max(cost_ind - est_deposit, 10_000_000)) * 100, 2)
    cap_corp = round(((est_rent_m * 12) / max(cost_corp - est_deposit, 10_000_000)) * 100, 2)

    target_total = ((est_rent_m * 12) / max(target_cap, 0.001)) + est_deposit - reserve
    max_bid_corp = max(int(round((target_total - 1_000_000) / 1.124, -5)), 0)

    # 100점 배점: 권리·트랙(30) + 건축물대장(15) + 수익성(20) + 근거신뢰도(15) + 유찰·마진·권역(20)
    bucket = row.get("시트분류", "")
    s_right = 30 if bucket.startswith(("01_", "02_")) else (18 if bucket.startswith(("04_", "05_")) else 15)
    s_bld = 0 if row.get("bld_mismatch") else (15 if row.get("bld_checked") else 8)
    s_cap = 20 if cap_corp >= 8.5 else (15 if cap_corp >= 7.5 else (10 if cap_corp >= 6.0 else 5))
    s_evid = 8  # Phase 1.5 실거래 연동 시 15점까지 상향
    s_margin = 20 if (2 <= usbd <= 4 and bucket.startswith("01_")) else (14 if 2 <= usbd <= 4 else 8)

    return {
        "예상월세(원)": int(est_rent_m),
        "예상보증금(원)": int(est_deposit),
        "개인_CapRate(%)": cap_ind,
        "법인_CapRate(%)": cap_corp,
        "실행상한_MaxBid(법인)": max_bid_corp,
        "종합점수(100)": s_right + s_bld + s_cap + s_evid + s_margin,
    }
