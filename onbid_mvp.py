import json
import os
import re
import smtplib
import time
import urllib.parse
from email.message import EmailMessage
from pathlib import Path
import pandas as pd
import requests

# =========================================================
# 여기 숫자/설정만 나중에 원하시는 대로 바꾸면 됩니다
# =========================================================
MAX_MIN_BID = 500_000_000       # 최저입찰가 5억 원 미만
MIN_DISCOUNT_RATE = 20.0        # 감정가 대비 최소 20% 이상 할인
TARGET_YIELD = 0.075            # 목표 무대출 연 수익률 7.5%
ENTITY_TYPE = "INDIVIDUAL"      # "INDIVIDUAL"(개인) 또는 "CORP"(법인)
REPAIR_RESERVE = 10_000_000     # 명도·수리·체납관리비 예비비 1,000만 원
PRPT_DIV_CODES = ["0007", "0005", "0013"]  # 0007:압류(권리상세), 0005:기타일반, 0013:파산
PAGE_SIZE = 100                 # 페이지당 건수 (반복 끊김 시 50으로 축소 가능)
MAX_LIST_PAGES = 3              # 코드·수의계약별 최대 스캔 페이지
MAX_DETAIL_CALLS = 30           # 1회 실행당 상세 조회 상한(일일 1,000건 한도 보호)

# 네트워크 안정화 설정
REQUEST_SLEEP = 0.8             # 호출 간 대기시간(초)
TIMEOUT = (10, 35)              # (연결 제한시간, 응답 대기시간)
MAX_RETRIES = 4                 # 연결 끊김/일시 오류 시 최대 재시도 횟수
RETRY_BACKOFF = (2, 4, 8, 12)   # 재시도 대기시간(초)
RETRYABLE_STATUS = {429, 500, 502, 503, 504}

# =========================================================
# 환경변수 & 인증키 로드 (공백·줄바꿈 자동 제거)
# =========================================================
RAW_ENV_KEY = os.environ.get("DATA_GO_KR_KEY", "")
RAW_KEY = re.sub(r"\s+", "", RAW_ENV_KEY)
HAD_WHITESPACE = (RAW_ENV_KEY != RAW_KEY)

RAW_ENC_ENV = re.sub(r"\s+", "", os.environ.get("DATA_GO_KR_KEY_ENC", ""))
RAW_DEC_ENV = re.sub(r"\s+", "", os.environ.get("DATA_GO_KR_KEY_DEC", ""))

if not (RAW_KEY or RAW_ENC_ENV or RAW_DEC_ENV):
    raise SystemExit("DATA_GO_KR_KEY 환경변수가 비어 있습니다.")

SMTP_USER = os.environ.get("SMTP_USER", "").strip()
SMTP_PASS = os.environ.get("SMTP_PASS", "").replace(" ", "").strip()
MAIL_TO = os.environ.get("MAIL_TO", "").strip()

HEADERS = {
    "User-Agent": (
        "Mozilla/5.0 (Windows NT 10.0; Win64; x64) "
        "AppleWebKit/537.36 (KHTML, like Gecko) "
        "Chrome/126.0.0.0 Safari/537.36"
    ),
    "Accept": "application/json, text/plain, */*",
    "Accept-Language": "ko-KR,ko;q=0.9,en-US;q=0.8,en;q=0.7",
    "Connection": "close",
}

LIST_URL = "https://apis.data.go.kr/B010003/OnbidRlstListSrvc2/getRlstCltrList2"
DETAIL_URL = "https://apis.data.go.kr/B010003/OnbidRlstDtlSrvc2/getRlstDtlInf2"
SEEN_FILE = Path("seen_ids.json")

INCLUDE_CATS = ["근린", "상가", "업무", "오피스텔", "다가구", "다세대", "연립", "단독", "주택", "아파트", "주상복합", "점포", "숙박"]
EXCLUDE_EXACT = {"임야", "전", "답", "과수원", "묘지", "도로", "구거", "하천", "유지", "염전", "목장용지", "불용품"}
DROP_KW = ["대지권미등기", "토지별도등기", "법정지상권", "분묘"]
CHECK_KW = ["위반건축물", "임차권", "선순위", "대항력", "유치권", "가처분", "가등기", "교부청구", "HUG", "당해세"]


def log(msg: str) -> None:
    print(msg, flush=True)


def build_key_candidates() -> tuple[list[tuple[str, str]], set[str]]:
    """Encoding/Decoding 전송 후보 목록(중복 제거) 및 로그 마스킹용 토큰 집합 생성"""
    seed = RAW_KEY or RAW_ENC_ENV or RAW_DEC_ENV
    was_encoded = bool(re.search(r"%[0-9A-Fa-f]{2}", seed))

    dec_base = RAW_DEC_ENV or (urllib.parse.unquote(seed) if was_encoded else seed)
    enc_base = RAW_ENC_ENV or (seed if was_encoded else urllib.parse.quote(dec_base, safe=""))

    raw_candidates = [
        ("1_Encoding키_그대로전송", enc_base),
        ("2_Encoding키_전체인코딩", urllib.parse.quote(dec_base, safe="")),
        ("3_Encoding키_등호유지", urllib.parse.quote(dec_base, safe="=")),
        ("4_Decoding키_그대로전송", dec_base),
    ]
    if RAW_KEY:
        raw_candidates.append(("5_Secret원문_이중인코딩확인", urllib.parse.quote(RAW_KEY, safe="")))

    seen_vals = set()
    unique = []
    redact_tokens = set()
    for name, val in raw_candidates:
        if val:
            redact_tokens.add(val)
            redact_tokens.add(val.lower())
            redact_tokens.add(val.upper())
            if val not in seen_vals:
                seen_vals.add(val)
                unique.append((name, val))
    for base in (RAW_KEY, RAW_ENC_ENV, RAW_DEC_ENV, dec_base, enc_base):
        if base:
            redact_tokens.add(base)
    return unique, {t for t in redact_tokens if len(t) >= 8}


KEY_CANDIDATES, REDACT_TOKENS = build_key_candidates()
ACTIVE_KEY_STR = ""


def redact_key(text: str) -> str:
    if not text:
        return ""
    masked = text
    for secret in sorted(REDACT_TOKENS, key=len, reverse=True):
        masked = masked.replace(secret, "***")
    return masked


def build_url(base_url: str, key_str: str, other_params: dict) -> str:
    """serviceKey를 requests가 재인코딩하지 못하도록 쿼리스트링에 직접 조립"""
    qs = urllib.parse.urlencode(other_params)
    return f"{base_url}?serviceKey={key_str}&{qs}" if qs else f"{base_url}?serviceKey={key_str}"


def safe_get(url: str) -> requests.Response:
    """RemoteDisconnected·Timeout·5xx/429 일시 오류에 대해 자동 재시도"""
    last_err = None
    for attempt in range(1, MAX_RETRIES + 2):
        try:
            resp = requests.get(url, headers=HEADERS, timeout=TIMEOUT)
            if resp.status_code in RETRYABLE_STATUS and attempt <= MAX_RETRIES:
                wait = RETRY_BACKOFF[min(attempt - 1, len(RETRY_BACKOFF) - 1)]
                log(f"    [재시도 {attempt}/{MAX_RETRIES}] HTTP {resp.status_code} → {wait}초 대기 후 재호출")
                time.sleep(wait)
                continue
            return resp
        except (
            requests.exceptions.ConnectionError,
            requests.exceptions.Timeout,
            requests.exceptions.ChunkedEncodingError,
        ) as e:
            last_err = e
            if attempt > MAX_RETRIES:
                break
            wait = RETRY_BACKOFF[min(attempt - 1, len(RETRY_BACKOFF) - 1)]
            log(f"    [재시도 {attempt}/{MAX_RETRIES}] 연결 끊김/지연({type(e).__name__}) → {wait}초 대기 후 재호출")
            time.sleep(wait)
    raise RuntimeError(f"재시도 {MAX_RETRIES}회 초과: {redact_key(str(last_err))}")


def to_list(val) -> list:
    if isinstance(val, list):
        return val
    if isinstance(val, dict):
        return [val]
    return []


def parse_int(val) -> int:
    if val is None:
        return 0
    s = str(val).strip()
    if not s or "비공개" in s or not re.search(r"\d", s):
        return 0
    cleaned = re.sub(r"[^0-9.]", "", s)
    try:
        return int(float(cleaned))
    except ValueError:
        return 0


def has_meaningful_text(val) -> bool:
    if val is None:
        return False
    s = str(val).strip()
    return s not in ("", "-", "없음", "해당없음", "해당사항없음", "해당 없음", "N/A", "null", "None")


def parse_api_response(resp: requests.Response) -> tuple[str, list, int]:
    try:
        data = resp.json()
    except ValueError:
        raise RuntimeError(f"JSON 아님 (HTTP {resp.status_code}): {redact_key(resp.text[:500])}")

    root = data.get("response", data)
    header = root.get("header") or root
    code = str(header.get("resultCode", ""))
    if code == "03":  # NODATA_ERROR (물건 0건)
        return code, [], 0
    if code not in ("00", "0000", ""):
        msg = redact_key(str(header.get("resultMsg", "")))
        raise RuntimeError(f"온비드 API 오류 [{code}]: {msg}")

    body = root.get("body") or {}
    total_count = parse_int(body.get("totalCount"))
    items = body.get("items")
    raw_items = items.get("item") if isinstance(items, dict) else items
    return code, to_list(raw_items), total_count


def probe_auth_mode() -> str:
    """포털 안내에 따라 Encoding/Decoding 후보 중 실제 구동되는 키 전송 방식을 자동 탐지"""
    seed = RAW_KEY or RAW_ENC_ENV or RAW_DEC_ENV
    was_encoded = bool(re.search(r"%[0-9A-Fa-f]{2}", seed))
    has_special = any(c in seed for c in "+/=")
    log(
        f"[키 진단] 길이={len(seed)} | %인코딩포함={was_encoded} | "
        f"특수문자(+/=)포함={has_special} | 공백제거={HAD_WHITESPACE} | "
        f"분리Secret사용={bool(RAW_ENC_ENV or RAW_DEC_ENV)} | 후보수={len(KEY_CANDIDATES)}"
    )

    test_params = {
        "pageNo": 1,
        "numOfRows": 1,
        "resultType": "json",
        "prptDivCd": "0007",
        "pvctTrgtYn": "N",
    }

    for mode_name, key_str in KEY_CANDIDATES:
        url = build_url(LIST_URL, key_str, test_params)
        try:
            resp = safe_get(url)
        except (RuntimeError, requests.exceptions.RequestException) as e:
            log(f"[탐색 실패] {mode_name} → 연결 오류: {redact_key(str(e))}")
            continue

        ctype = resp.headers.get("Content-Type", "")
        server = resp.headers.get("Server", "")
        if resp.status_code != 200:
            body_preview = redact_key(resp.text[:400]).replace("\n", " ")
            log(f"[탐색 실패] {mode_name} → HTTP {resp.status_code} | Content-Type={ctype} | Server={server} | body={body_preview}")
            continue
        try:
            code, items, _ = parse_api_response(resp)
            log(f"[탐색 성공] 자동 채택 방식 = {mode_name} (resultCode={code}, 샘플={len(items)}건)")
            return key_str
        except RuntimeError as e:
            log(f"[탐색 실패] {mode_name} → HTTP 200이지만 API 거절: {e}")

    raise RuntimeError("인증키 자동 탐색 실패: 위 [탐색 실패] 로그 내용을 확인하세요.")


def request_api(url: str, params: dict) -> tuple[str, list, int]:
    full_url = build_url(url, ACTIVE_KEY_STR, params)
    resp = safe_get(full_url)
    if resp.status_code != 200:
        body_preview = redact_key(resp.text[:600]).replace("\n", " ")
        raise RuntimeError(
            f"HTTP {resp.status_code} 오류 | Content-Type={resp.headers.get('Content-Type')} | body={body_preview}"
        )
    return parse_api_response(resp)


def fetch_list() -> list[dict]:
    collected = {}
    failed_pages = 0
    for prpt_cd in PRPT_DIV_CODES:
        for pvct in ("N", "Y"):  # N: 일반입찰, Y: 수의계약가능
            for page in range(1, MAX_LIST_PAGES + 1):
                params = {
                    "pageNo": page,
                    "numOfRows": PAGE_SIZE,
                    "resultType": "json",
                    "prptDivCd": prpt_cd,
                    "pvctTrgtYn": pvct,
                    "dspsMthodCd": "0001",        # 매각만 (임대 제외)
                    "alcYn": "N",                 # 지분물건 제외
                    "lowstBidPrcStart": "1",
                    "lowstBidPrcEnd": str(MAX_MIN_BID - 1),
                }
                time.sleep(REQUEST_SLEEP)
                try:
                    code, items, total_count = request_api(LIST_URL, params)
                except Exception as e:
                    failed_pages += 1
                    log(f"[경고] prpt={prpt_cd} pvct={pvct} page={page} 건너뜀 → {redact_key(str(e))}")
                    break

                log(f"[목록] prpt={prpt_cd} pvct={pvct} page={page} → {len(items)}건 (전체 {total_count}건, code={code})")
                if code == "03" or not items:
                    break
                for it in items:
                    mng_no = str(it.get("cltrMngNo", "")).strip()
                    if mng_no and mng_no not in collected:
                        collected[mng_no] = it

                # 마지막 페이지 도달 시 불필요한 추가 호출 중단
                if len(items) < PAGE_SIZE or (total_count > 0 and page * PAGE_SIZE >= total_count):
                    break

    if not collected and failed_pages > 0:
        raise RuntimeError(f"목록 조회 실패 ({failed_pages}개 구간 오류, 수집 0건). 잠시 후 재실행하세요.")
    return list(collected.values())


def filter_candidates(rows: list[dict], seen: set) -> list[dict]:
    candidates = []
    for r in rows:
        mng_no = str(r.get("cltrMngNo", "")).strip()
        if not mng_no or mng_no in seen:
            continue
        if str(r.get("alcYn", "")).upper() == "Y":
            continue

        min_bid = parse_int(r.get("lowstBidPrcIndctCont"))
        appraised = parse_int(r.get("apslEvlAmt"))
        if not (0 < min_bid < MAX_MIN_BID):
            continue

        mcls = str(r.get("cltrUsgMclsCtgrNm", "")).strip()
        scls = str(r.get("cltrUsgSclsCtgrNm", "")).strip()
        cat_text = f"{mcls} {scls}"
        if (mcls == "토지") or (scls in EXCLUDE_EXACT) or not any(k in cat_text for k in INCLUDE_CATS):
            continue

        discount = round((1 - min_bid / appraised) * 100, 1) if appraised > 0 else 0.0
        if discount < MIN_DISCOUNT_RATE:
            continue

        r["_min_bid"] = min_bid
        r["_appraised"] = appraised
        r["_discount"] = discount
        candidates.append(r)

    candidates.sort(key=lambda x: x["_discount"], reverse=True)
    return candidates[:MAX_DETAIL_CALLS]


def fetch_detail(cltr_mng_no: str, pbct_cdtn_no: str) -> dict:
    params = {
        "pageNo": 1,
        "numOfRows": 10,
        "resultType": "json",
        "cltrMngNo": cltr_mng_no,
    }
    if pbct_cdtn_no:
        params["pbctCdtnNo"] = pbct_cdtn_no
    code, items, _ = request_api(DETAIL_URL, params)
    return items[0] if (code != "03" and items) else {}


def analyze_item(item: dict, d: dict) -> dict | None:
    paps_list = to_list(d.get("papsInf"))
    paps = paps_list[0] if paps_list and isinstance(paps_list[0], dict) else {}

    mng_no = str(item.get("cltrMngNo", "")).strip()
    prpt_cd = str(item.get("prptDivCd", ""))
    prpt_nm = str(item.get("prptDivNm", ""))
    mcls = str(item.get("cltrUsgMclsCtgrNm", ""))
    scls = str(item.get("cltrUsgSclsCtgrNm", ""))
    cat_text = f"{mcls} {scls}"
    name = str(item.get("onbidCltrNm", ""))
    addr = str(
        d.get("zadrNm")
        or d.get("cltrRadr")
        or f"{item.get('lctnSdnm', '')} {item.get('lctnSggnm', '')} {item.get('lctnEmdNm', '')}".strip()
    )

    min_bid = item["_min_bid"]
    appraised = item["_appraised"]
    discount = item["_discount"]

    dspl_vld = str(d.get("dsplVldCont") or "")
    purr_qlfc = str(d.get("purrQlfcCont") or "")
    pytn_mtrs = str(d.get("pytnMtrsCont") or "")
    ersr_excl = str(paps.get("ersrExclRgtCont") or "")
    stty_ebr = str(paps.get("sttyEbrVldCont") or "")
    etc_smry = str(paps.get("etcSmryCont") or "")
    utlz = str(d.get("utlzPscdCont") or "")
    icdl = str(d.get("icdlCdtnCont") or "")
    cltr_etc = str(d.get("cltrEtcCont") or "")
    all_txt = " ".join([name, dspl_vld, purr_qlfc, pytn_mtrs, ersr_excl, stty_ebr, etc_smry, utlz, icdl, cltr_etc])

    if any(k in all_txt for k in DROP_KW) or has_meaningful_text(stty_ebr):
        return None

    reasons = []
    if has_meaningful_text(dspl_vld):
        reasons.append("매각유효권리")
    if has_meaningful_text(ersr_excl):
        reasons.append("말소제외권리")
    if has_meaningful_text(purr_qlfc):
        reasons.append("매수인자격/선순위전세권")

    unerasable = [x for x in to_list(d.get("dtbtRqrMtrsList")) if isinstance(x, dict) and str(x.get("ersrPsblYn", "")).upper() == "N"]
    if unerasable:
        reasons.append(f"말소불가배분({len(unerasable)}건)")
    if str(item.get("crtnYn", "")).upper() == "Y":
        reasons.append("공고정정있음")
    for kw in CHECK_KW:
        if kw in all_txt:
            reasons.append(kw)

    is_commercial = any(k in cat_text for k in ["근린", "상가", "업무", "점포", "숙박"])
    if is_commercial:
        reasons.append("공부상용도교차확인")
    if prpt_cd != "0007":
        reasons.append("비압류재산(공고원문확인)")

    dedup_reasons = list(dict.fromkeys(reasons))
    rights_status = (
        f"CHECK_REQUIRED ({', '.join(dedup_reasons)})"
        if dedup_reasons
        else "PASS (등기부·명세서 원문확인 필수)"
    )

    ocpy_list = [x for x in to_list(d.get("ocpyRelList")) if isinstance(x, dict)]
    leas_list = [x for x in to_list(d.get("leasInfList")) if isinstance(x, dict)]
    ocpy_rent = sum(parse_int(x.get("rntAmt")) for x in ocpy_list)
    ocpy_dep = sum(parse_int(x.get("acpmGrteeAmt")) for x in ocpy_list)
    leas_rent = sum(parse_int(x.get("mthrAmt")) for x in leas_list)
    leas_dep = sum(parse_int(x.get("bidGrteeAmt")) for x in leas_list)

    if ocpy_rent > 0:
        monthly_rent, deposit, rent_src = ocpy_rent, ocpy_dep, "명세서(점유관계)"
    elif leas_rent > 0:
        monthly_rent, deposit, rent_src = leas_rent, leas_dep, "명세서(임대차)"
    else:
        est_market = appraised * 0.80 if appraised > 0 else min_bid * 1.30
        monthly_rent = int(round((est_market * 0.055) / 12, -4))
        deposit = monthly_rent * 15
        rent_src = "추정(벤치마크)"

    tax_rate = 0.046 if is_commercial else (0.124 if ENTITY_TYPE == "CORP" else 0.013)
    cash_in = max(min_bid * (1 + tax_rate) + REPAIR_RESERVE - deposit, 10_000_000)
    est_yield = round((monthly_rent * 12) / cash_in * 100, 2)
    max_bid = int(round((((monthly_rent * 12) / TARGET_YIELD) + deposit - REPAIR_RESERVE) / (1 + tax_rate), -5))

    apsl_list = to_list(d.get("apslEvlClgList"))
    apsl_url = str(apsl_list[0].get("urlAdr") or "") if (apsl_list and isinstance(apsl_list[0], dict)) else ""
    onbid_url = f"https://www.onbid.co.kr/op/cta/cltrdtl/collateralDetailMoveableAssetsList.do?searchCltrMnmtNo={urllib.parse.quote(mng_no)}"

    return {
        "권리상태": rights_status,
        "관리번호": mng_no,
        "재산유형": prpt_nm,
        "소재지": addr,
        "용도": f"{mcls} > {scls}",
        "감정가(원)": appraised,
        "최저입찰가(원)": min_bid,
        "할인율(%)": discount,
        "유찰횟수": parse_int(item.get("usbdNft")),
        "입찰구분": "수의계약가능" if str(item.get("pvctTrgtYn", "")).upper() == "Y" else "일반입찰",
        "입찰마감": str(item.get("cltrBidEndDt", "")),
        "임대료근거": rent_src,
        "보증금(원)": deposit,
        "월세(원)": monthly_rent,
        "추정연수익률(%)": est_yield,
        "가정실행상한(원)": max_bid,
        "적용취득세율(%)": round(tax_rate * 100, 1),
        "감정평가서URL": apsl_url,
        "온비드링크": onbid_url,
        "물건명": name,
    }


def send_email(df: pd.DataFrame, xlsx_path: Path):
    if not (SMTP_USER and SMTP_PASS and MAIL_TO):
        log("[안내] Gmail Secret 미설정으로 메일 발송은 건너뛰고 엑셀 파일만 저장합니다.")
        return

    msg = EmailMessage()
    msg["Subject"] = f"[온비드 5억 미만 수익형] 신규 후보 {len(df)}건"
    msg["From"] = SMTP_USER
    msg["To"] = MAIL_TO

    cols = ["권리상태", "관리번호", "재산유형", "소재지", "용도", "최저입찰가(원)", "할인율(%)", "임대료근거", "월세(원)", "추정연수익률(%)", "가정실행상한(원)"]
    table_html = df[cols].to_html(index=False, border=1, justify="left")
    html = f"""
    <h3>온비드 5억 원 미만 · 월세 현금흐름 후보 리포트 ({len(df)}건)</h3>
    <p>※ 수익률·실행상한은 참고용이며, 최종 입찰 전 반드시 첨부 엑셀의 원문 링크·공매재산명세서·최신 등기부를 확인하세요.</p>
    {table_html}
    """
    msg.set_content("상세 내용은 첨부된 엑셀 파일을 확인하세요.")
    msg.add_alternative(html, subtype="html")
    msg.add_attachment(
        xlsx_path.read_bytes(),
        maintype="application",
        subtype="vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        filename=xlsx_path.name,
    )

    with smtplib.SMTP_SSL("smtp.gmail.com", 465) as smtp:
        smtp.login(SMTP_USER, SMTP_PASS)
        smtp.send_message(msg)
    log(f"[완료] {MAIL_TO} 주소로 이메일 발송 성공!")


def main():
    global ACTIVE_KEY_STR
    ACTIVE_KEY_STR = probe_auth_mode()

    seen = set(json.loads(SEEN_FILE.read_text(encoding="utf-8"))) if SEEN_FILE.exists() else set()
    rows = fetch_list()
    candidates = filter_candidates(rows, seen)
    log(f"[필터] 전체 {len(rows)}건 중 상세조회 대상 {len(candidates)}건")

    results = []
    for idx, item in enumerate(candidates, 1):
        mng_no = str(item.get("cltrMngNo", ""))
        cond_no = str(item.get("pbctCdtnNo", ""))
        log(f"  ({idx}/{len(candidates)}) 상세조회: {mng_no}")
        time.sleep(REQUEST_SLEEP)
        try:
            detail = fetch_detail(mng_no, cond_no)
            analyzed = analyze_item(item, detail)
            if analyzed:
                results.append(analyzed)
        except Exception as e:
            log(f"    [건너뜀] {mng_no}: {redact_key(str(e))}")

    if not results:
        log("조건 충족 신규 물건 없음.")
        return

    df = pd.DataFrame(results).sort_values(by=["추정연수익률(%)", "할인율(%)"], ascending=[False, False])
    xlsx_path = Path("onbid_cashflow_under500m.xlsx")
    df.to_excel(xlsx_path, index=False)
    log(f"[저장] {xlsx_path} ({len(df)}건)")

    send_email(df, xlsx_path)

    seen.update(df["관리번호"].tolist())
    SEEN_FILE.write_text(json.dumps(sorted(seen), ensure_ascii=False, indent=2), encoding="utf-8")


if __name__ == "__main__":
    main()
