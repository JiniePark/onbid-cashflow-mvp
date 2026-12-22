import html
import json
import os
import re
import smtplib
import time
import urllib.parse
from datetime import datetime, timedelta, timezone
from email.message import EmailMessage
from pathlib import Path

import pandas as pd
import requests
from openpyxl import Workbook
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.utils import get_column_letter

# =========================================================
# 사용자 설정 영역 (필요 시 여기 숫자/옵션만 수정)
# =========================================================
TOP_MAX_MIN_BID = 1_000_000_000     # 1단계 최상위 기준: 10억 원 미만
MIN_BID_FLOOR = 1                   # 초소액(1천만 미만) 제외하려면 10_000_000으로 변경
MIN_DISCOUNT_RATE = 20.0            # 감정가 대비 최소 20% 이상 할인
TARGET_YIELD = 0.075                # 목표 무대출 연 수익률 7.5%
ENTITY_TYPE = "INDIVIDUAL"          # "INDIVIDUAL"(개인) 또는 "CORP"(법인)
SPLIT_MODE = "CUMULATIVE"           # "CUMULATIVE"(누적 여과: 10억↓>7억↓>5억↓>3억↓>1억↓) / "EXCLUSIVE"(비중복 구간)
EXPORT_SEPARATE_FILES = False       # True면 단계별 개별 xlsx 5개도 추가 저장
MAX_PER_NOTICE = 2                  # 동일 공고(0007)/동일 건물명(0005·0013)당 최대 선정 건수
RESEND_IF_LOWER = True              # seen_ids.json에 있어도 추가 유찰로 최저가 하락 시 재알림

# 재산유형별 스캔 페이지(1페이지=100건): 권리상세가 있는 압류재산(0007) 비중 확대
PRPT_DIV_CODES = ["0007", "0005", "0013"]  # 0007:압류, 0005:기타일반, 0013:파산
MAX_LIST_PAGES_BY_PRPT = {
    "0007": 6,
    "0005": 2,
    "0013": 1,
}

# 5단계 누적 여과 정의: (키, 시트명, 상한미만(원), 개별파일명)
STAGE_DEFS = [
    ("stage1", "1단계_10억미만", 1_000_000_000, "onbid_stage1_under1000m.xlsx"),
    ("stage2", "2단계_7억미만",    700_000_000, "onbid_stage2_under700m.xlsx"),
    ("stage3", "3단계_5억미만",    500_000_000, "onbid_stage3_under500m.xlsx"),
    ("stage4", "4단계_3억미만",    300_000_000, "onbid_stage4_under300m.xlsx"),
    ("stage5", "5단계_1억미만",    100_000_000, "onbid_stage5_under100m.xlsx"),
]

# 상세조회 쿼터 배정 (비중복 구간별 10건씩 = 최대 50건, 일일 1,000건 한도 보호)
QUOTA_BUCKETS = [
    ("7억~10억미만", 700_000_000, 1_000_000_000, 10),
    ("5억~7억미만",  500_000_000,   700_000_000, 10),
    ("3억~5억미만",  300_000_000,   500_000_000, 10),
    ("1억~3억미만",  100_000_000,   300_000_000, 10),
    ("1억미만",                1,   100_000_000, 10),
]

# =========================================================
# 환경변수 (GitHub Secrets)
# =========================================================
RAW_KEY = os.environ["DATA_GO_KR_KEY"].strip()
KEY_ENC_ENV = os.environ.get("DATA_GO_KR_KEY_ENC", "").strip()
KEY_DEC_ENV = os.environ.get("DATA_GO_KR_KEY_DEC", "").strip()
SMTP_USER = os.environ.get("SMTP_USER", "").strip()
SMTP_PASS = os.environ.get("SMTP_PASS", "").replace(" ", "").strip()
MAIL_TO = os.environ.get("MAIL_TO", "").strip()

LIST_URL = "https://apis.data.go.kr/B010003/OnbidRlstListSrvc2/getRlstCltrList2"
DETAIL_URL = "https://apis.data.go.kr/B010003/OnbidRlstDtlSrvc2/getRlstDtlInf2"
SEEN_FILE = Path("seen_ids.json")
KST = timezone(timedelta(hours=9))

INCLUDE_CATS = ["근린", "상가", "업무", "오피스텔", "다가구", "다세대", "연립", "단독", "주택", "아파트", "주상복합", "점포", "숙박"]
EXCLUDE_EXACT = {"임야", "전", "답", "과수원", "묘지", "도로", "구거", "하천", "유지", "염전", "목장용지", "불용품"}
DROP_KW = ["대지권미등기", "토지별도등기", "법정지상권", "분묘"]
CHECK_LOW_KW = ["위반건축물", "공부상용도교차확인", "공고정정있음"]
CHECK_HIGH_KW = [
    "매각유효권리", "말소제외권리", "말소불가배분", "매수인자격/선순위전세권",
    "임차권", "선순위", "대항력", "유치권", "가처분", "가등기", "교부청구", "HUG", "당해세",
]
ALL_CHECK_SCAN_KW = ["위반건축물", "임차권", "선순위", "대항력", "유치권", "가처분", "가등기", "교부청구", "HUG", "당해세"]

SESSION = requests.Session()
SESSION.headers.update({"User-Agent": "Mozilla/5.0 (compatible; OnbidCashflowMVP/2.0)"})

ACTIVE_AUTH_KEY = ""
SEEN_PRICE_DUMP = {"list": False, "detail": False}

OUTPUT_COLS = [
    "우선순위등급",
    "우선순위점수",
    "권리군",
    "가격상태",
    "권리상태",
    "금액단계",
    "관리번호",
    "온비드링크",
    "감정평가서URL",
    "재산유형",
    "소재지",
    "용도",
    "감정가(원)",
    "최저입찰가(원)",
    "할인율(%)",
    "유찰횟수",
    "입찰구분",
    "입찰마감",
    "마감상태",
    "임대료근거",
    "보증금(원)",
    "월세(원)",
    "추정연수익률(%)",
    "가정실행상한(원)",
    "적용예비비(원)",
    "적용취득세율(%)",
    "신규여부",
    "물건명",
    "감정평가서원문URL",
    "온비드원문URL",
]


def redact_key(text: str) -> str:
    if not text:
        return ""
    masked = text
    for k in {RAW_KEY, KEY_ENC_ENV, KEY_DEC_ENV, ACTIVE_AUTH_KEY}:
        if k and len(k) >= 8:
            masked = masked.replace(k, "***")
            masked = masked.replace(urllib.parse.quote(k, safe=""), "***")
            masked = masked.replace(urllib.parse.unquote(k), "***")
    return masked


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


def repair_reserve_for_bid(min_bid: int) -> int:
    if min_bid < 100_000_000:
        return 5_000_000
    if min_bid < 300_000_000:
        return 8_000_000
    if min_bid < 500_000_000:
        return 10_000_000
    if min_bid < 700_000_000:
        return 15_000_000
    return 20_000_000


def get_price_bucket_label(min_bid: int) -> str:
    for label, lo, hi, _ in QUOTA_BUCKETS:
        if lo <= min_bid < hi:
            return label
    return "기타"


def get_notice_group_key(r: dict) -> str:
    mng_no = str(r.get("cltrMngNo", "")).strip()
    prpt_cd = str(r.get("prptDivCd", "")).strip()
    if prpt_cd == "0007":
        parts = mng_no.split("-")
        if len(parts) >= 2:
            return f"0007:{parts[0]}-{parts[1]}"
    name = str(r.get("onbidCltrNm", "")).strip()
    base = re.sub(r"\s*(제?\d+동|제?지하?\d+층|제?\d+호|B?\d+호).*$", "", name).strip()
    return f"{prpt_cd}:{base[:30]}" if base else mng_no


def check_deadline_status(dt_str: str) -> str:
    digits = re.sub(r"\D", "", str(dt_str or ""))
    if len(digits) < 8:
        return "날짜미상"
    try:
        if len(digits) >= 12:
            dt = datetime.strptime(digits[:12], "%Y%m%d%H%M").replace(tzinfo=KST)
        else:
            dt = datetime.strptime(digits[:8], "%Y%m%d").replace(hour=23, minute=59, tzinfo=KST)
        now = datetime.now(KST)
        if dt < now:
            return "마감경과(확인필수)"
        days = (dt.date() - now.date()).days
        return f"D-{days}" if days > 0 else "금일마감"
    except ValueError:
        return "형식오류"


def detect_price_anomaly(min_bid: int, appraised: int, usbd_nft: int) -> str:
    if appraised <= 0 or min_bid <= 0:
        return "가격검증필요(감정가누락)"
    ratio = min_bid / appraised
    discount = (1 - ratio) * 100
    if abs(ratio - 0.10) <= 0.005:
        return "가격검증필요(감정가10%일치·보증금의심)"
    if usbd_nft == 0 and discount >= 50.0:
        return "가격검증필요(유찰0회·과다할인)"
    if discount >= 95.0:
        return "가격검증필요(할인95%이상)"
    return "정상"


def dump_price_fields(tag: str, obj: dict):
    """최초 1회 API 원본의 가격/날짜 관련 키를 로그에 출력해 최저입찰가 필드 진위 검증."""
    if SEEN_PRICE_DUMP[tag] or not isinstance(obj, dict):
        return
    SEEN_PRICE_DUMP[tag] = True
    matched = {}
    for k, v in obj.items():
        kl = k.lower()
        if any(tok in kl for tok in ("prc", "amt", "bid", "evl", "apsl", "dt", "nft")):
            if not isinstance(v, (dict, list)):
                matched[k] = v
    print(f"[가격진단:{tag}] 원본 키·값 = {json.dumps(matched, ensure_ascii=False)[:1200]}")


# =========================================================
# 인증키 자동 탐색 & 재시도 HTTP 호출
# =========================================================
def build_auth_candidates() -> list[tuple[str, str]]:
    candidates = []
    if KEY_ENC_ENV:
        candidates.append(("ENV_ENC_그대로전송", KEY_ENC_ENV))
    if KEY_DEC_ENV:
        candidates.append(("ENV_DEC_전체인코딩", urllib.parse.quote(KEY_DEC_ENV, safe="")))

    raw = RAW_KEY
    decoded = urllib.parse.unquote(raw)
    base_list = [
        ("1_Encoding키_그대로전송", raw),
        ("2_Encoding키_전체인코딩", urllib.parse.quote(decoded, safe="")),
        ("3_Encoding키_등호유지", urllib.parse.quote(decoded, safe="=")),
        ("4_Decoding키_그대로전송", decoded),
        ("5_Secret원문_이중인코딩확인", urllib.parse.quote(raw, safe="")),
    ]
    seen_vals = {v for _, v in candidates}
    for label, val in base_list:
        if val and val not in seen_vals:
            seen_vals.add(val)
            candidates.append((label, val))
    return candidates


def build_raw_url(base_url: str, key_str: str, params: dict) -> str:
    query_parts = [f"serviceKey={key_str}"]
    for k, v in params.items():
        if v is not None and str(v) != "":
            query_parts.append(f"{k}={urllib.parse.quote(str(v), safe='')}")
    return f"{base_url}?{'&'.join(query_parts)}"


def http_get_with_retry(url: str, timeout: int = 25, max_retries: int = 4) -> requests.Response:
    last_err = None
    for attempt in range(1, max_retries + 1):
        try:
            resp = SESSION.get(url, timeout=timeout)
            if resp.status_code in (500, 502, 503, 504) and attempt < max_retries:
                wait = attempt * 2
                print(f"    [재시도 {attempt}/{max_retries}] HTTP {resp.status_code} → {wait}초 대기 후 재호출")
                time.sleep(wait)
                continue
            return resp
        except (requests.exceptions.ConnectionError, requests.exceptions.Timeout, requests.exceptions.ChunkedEncodingError) as e:
            last_err = e
            if attempt < max_retries:
                wait = attempt * 2
                print(f"    [재시도 {attempt}/{max_retries}] 연결 끊김/지연({type(e).__name__}) → {wait}초 대기 후 재호출")
                time.sleep(wait)
            else:
                raise
    raise last_err


def parse_api_response(resp: requests.Response) -> tuple[str, int, list, str]:
    text_head = redact_key(resp.text[:500])
    try:
        data = resp.json()
    except ValueError:
        return "", 0, [], f"비JSON 응답(HTTP {resp.status_code}): {text_head}"

    root = data.get("response", data)
    header = root.get("header") or root
    code = str(header.get("resultCode", "")).strip()
    msg = str(header.get("resultMsg", "")).strip()
    if code == "03":
        return code, 0, [], msg
    if code not in ("00", "0000", ""):
        return code, 0, [], msg

    body = root.get("body") or {}
    total_cnt = parse_int(body.get("totalCount"))
    items = body.get("items")
    raw_items = items.get("item") if isinstance(items, dict) else items
    item_list = to_list(raw_items)
    if code == "" and not item_list:
        msg = f"빈 code 응답 원문 일부: {text_head}"
    return code, total_cnt, item_list, msg


def probe_auth_mode() -> str:
    global ACTIVE_AUTH_KEY
    candidates = build_auth_candidates()
    has_pct = "%" in RAW_KEY
    has_spec = any(ch in RAW_KEY for ch in "+/=")
    print(
        f"[키 진단] 길이={len(RAW_KEY)} | %인코딩포함={has_pct} | 특수문자(+/=)포함={has_spec} "
        f"| 분리Secret사용={bool(KEY_ENC_ENV or KEY_DEC_ENV)} | 후보수={len(candidates)}"
    )
    sample_params = {
        "pageNo": 1,
        "numOfRows": 1,
        "resultType": "json",
        "prptDivCd": "0007",
        "pvctTrgtYn": "N",
    }
    for label, key_str in candidates:
        ACTIVE_AUTH_KEY = key_str
        url = build_raw_url(LIST_URL, key_str, sample_params)
        try:
            resp = http_get_with_retry(url, timeout=20, max_retries=3)
            if resp.status_code == 200:
                code, _, items, msg = parse_api_response(resp)
                if code in ("00", "0000", "03"):
                    print(f"[탐색 성공] 자동 채택 방식 = {label} (resultCode={code}, 샘플={len(items)}건)")
                    return key_str
                print(f"[탐색 실패] {label} → resultCode={code}, msg={redact_key(msg)}")
            else:
                print(f"[탐색 실패] {label} → HTTP {resp.status_code}, body={redact_key(resp.text[:250])}")
        except Exception as e:
            print(f"[탐색 오류] {label} → {redact_key(str(e))}")
    raise RuntimeError("모든 인증키 전송 방식이 실패했습니다. 위 [탐색 실패] 로그를 확인하세요.")


def request_api(base_url: str, params: dict) -> tuple[str, int, list, str]:
    url = build_raw_url(base_url, ACTIVE_AUTH_KEY, params)
    resp = http_get_with_retry(url, timeout=25, max_retries=4)
    if resp.status_code != 200:
        raise RuntimeError(f"HTTP {resp.status_code}: {redact_key(resp.text[:250])}")
    return parse_api_response(resp)


# =========================================================
# 수집 · 필터 · 상세조회 · 분석
# =========================================================
def fetch_list() -> list[dict]:
    collected = {}
    for prpt_cd in PRPT_DIV_CODES:
        max_pages = MAX_LIST_PAGES_BY_PRPT.get(prpt_cd, 2)
        for pvct in ("N", "Y"):
            for page in range(1, max_pages + 1):
                params = {
                    "pageNo": page,
                    "numOfRows": 100,
                    "resultType": "json",
                    "prptDivCd": prpt_cd,
                    "pvctTrgtYn": pvct,
                    "dspsMthodCd": "0001",        # 매각만
                    "alcYn": "N",                 # 지분 제외
                    "lowstBidPrcStart": str(MIN_BID_FLOOR),
                    "lowstBidPrcEnd": str(TOP_MAX_MIN_BID),
                }
                try:
                    code, total_cnt, items, msg = request_api(LIST_URL, params)
                except Exception as e:
                    print(f"[목록 건너뜀] prpt={prpt_cd} pvct={pvct} page={page}: {redact_key(str(e))}")
                    break
                print(f"[목록] prpt={prpt_cd} pvct={pvct} page={page} → {len(items)}건 (전체 {total_cnt}건, code={code})")
                if code == "" and not items:
                    print(f"    [빈 code 진단] {msg}")
                    break
                if code == "03" or not items:
                    break
                for it in items:
                    dump_price_fields("list", it)
                    mng_no = str(it.get("cltrMngNo", "")).strip()
                    if mng_no and mng_no not in collected:
                        collected[mng_no] = it
                time.sleep(0.3)
    return list(collected.values())


def load_seen(path: Path) -> dict[str, int]:
    if not path.exists():
        return {}
    raw = json.loads(path.read_text(encoding="utf-8"))
    if isinstance(raw, dict):
        return {str(k): int(v or 0) for k, v in raw.items()}
    if isinstance(raw, list):
        return {str(x): 0 for x in raw}
    return {}


def filter_candidates_by_buckets(rows: list[dict], seen: dict[str, int]) -> list[dict]:
    bucket_pools: dict[str, list[dict]] = {label: [] for label, _, _, _ in QUOTA_BUCKETS}

    for r in rows:
        mng_no = str(r.get("cltrMngNo", "")).strip()
        if not mng_no:
            continue
        if str(r.get("alcYn", "")).upper() == "Y":
            continue

        min_bid = parse_int(r.get("lowstBidPrcIndctCont"))
        appraised = parse_int(r.get("apslEvlAmt"))
        if not (MIN_BID_FLOOR <= min_bid < TOP_MAX_MIN_BID):
            continue

        if mng_no in seen:
            prev_bid = seen[mng_no]
            if RESEND_IF_LOWER and prev_bid > 0 and min_bid < prev_bid:
                r["_is_new_tag"] = f"재알림(기존 {prev_bid:,}→{min_bid:,})"
            else:
                continue
        else:
            r["_is_new_tag"] = "신규"

        mcls = str(r.get("cltrUsgMclsCtgrNm", "")).strip()
        scls = str(r.get("cltrUsgSclsCtgrNm", "")).strip()
        cat_text = f"{mcls} {scls}"
        if (mcls == "토지") or (scls in EXCLUDE_EXACT) or not any(k in cat_text for k in INCLUDE_CATS):
            continue

        discount = round((1 - min_bid / appraised) * 100, 1) if appraised > 0 else 0.0
        if discount < MIN_DISCOUNT_RATE:
            continue

        usbd_nft = parse_int(r.get("usbdNft"))
        anomaly = detect_price_anomaly(min_bid, appraised, usbd_nft)

        r["_min_bid"] = min_bid
        r["_appraised"] = appraised
        r["_discount"] = discount
        r["_usbd_nft"] = usbd_nft
        r["_anomaly"] = anomaly
        r["_group_key"] = get_notice_group_key(r)

        bucket_label = get_price_bucket_label(min_bid)
        if bucket_label in bucket_pools:
            bucket_pools[bucket_label].append(r)

    selected = []
    group_counts: dict[str, int] = {}
    for label, _, _, quota in QUOTA_BUCKETS:
        pool = bucket_pools[label]
        # 압류재산(0007) 우선 → 정상가격 우선 → 할인율 내림차순
        pool.sort(
            key=lambda x: (
                1 if str(x.get("prptDivCd", "")) == "0007" else 0,
                1 if x["_anomaly"] == "정상" else 0,
                x["_discount"],
            ),
            reverse=True,
        )
        picked = 0
        for item in pool:
            if picked >= quota:
                break
            gkey = item["_group_key"]
            if group_counts.get(gkey, 0) >= MAX_PER_NOTICE:
                continue
            group_counts[gkey] = group_counts.get(gkey, 0) + 1
            selected.append(item)
            picked += 1
        print(f"[버킷 쿼터] {label}: 풀 {len(pool)}건 → 선정 {picked}/{quota}건 (동일공고 상한 {MAX_PER_NOTICE}건)")

    return selected


def fetch_detail(cltr_mng_no: str, pbct_cdtn_no: str) -> dict:
    params = {
        "pageNo": 1,
        "numOfRows": 10,
        "resultType": "json",
        "cltrMngNo": cltr_mng_no,
    }
    if pbct_cdtn_no:
        params["pbctCdtnNo"] = pbct_cdtn_no
    code, _, items, _ = request_api(DETAIL_URL, params)
    d = items[0] if (code != "03" and items) else {}
    if d:
        dump_price_fields("detail", d)
    return d


def classify_rights_tier(prpt_cd: str, dedup_reasons: list[str]) -> str:
    if prpt_cd != "0007":
        return "4군_NON_SEIZED"
    if not dedup_reasons:
        return "1군_PASS"
    joined = " ".join(dedup_reasons)
    if any(k in joined for k in CHECK_HIGH_KW):
        return "3군_CHECK_HIGH"
    if any(k in joined for k in CHECK_LOW_KW):
        return "2군_CHECK_LOW"
    return "3군_CHECK_HIGH"


def score_priority(
    rights_tier: str,
    est_yield: float,
    rent_src: str,
    min_bid: int,
    max_bid: int,
    discount: float,
    prpt_cd: str,
    pvct_yn: str,
    addr: str,
    price_status: str,
) -> tuple[int, str]:
    # 1) 권리 안정성 (35점)
    r_map = {
        "1군_PASS": 35,
        "2군_CHECK_LOW": 22,
        "3군_CHECK_HIGH": 10,
        "4군_NON_SEIZED": 8,
    }
    score = r_map.get(rights_tier, 8)

    # 2) 수익성 (25점)
    if est_yield >= 10.0:
        score += 25
    elif est_yield >= 7.5:
        score += 20
    elif est_yield >= 6.0:
        score += 12
    elif est_yield >= 4.5:
        score += 6

    # 3) 임대료 근거 신뢰도 (15점)
    score += 15 if "명세서" in rent_src else 5

    # 4) 안전마진·실행상한 (15점) — 가격 이상 시 제외
    if price_status == "정상":
        if min_bid <= max_bid:
            score += 10
        if discount >= 30.0:
            score += 5

    # 5) 입찰 접근성·지역 (10점)
    if prpt_cd == "0007":
        score += 5
    if pvct_yn == "Y":
        score += 2
    if any(s in addr for s in ("서울", "경기", "인천")):
        score += 3
    elif any(s in addr for s in ("부산", "대구", "대전", "광주", "울산", "세종")):
        score += 2
    else:
        score += 1

    # 등급 판정
    if price_status != "정상":
        grade = "보류_가격검증필요"
    elif rights_tier == "4군_NON_SEIZED":
        grade = "4순위_비압류별도"
    elif rights_tier == "1군_PASS" and score >= 65:
        grade = "1순위_즉시검토"
    elif rights_tier in ("1군_PASS", "2군_CHECK_LOW") and score >= 50:
        grade = "2순위_원문확인"
    else:
        grade = "3순위_심층검토"

    return score, grade


def analyze_item(item: dict, d: dict) -> dict | None:
    paps_list = to_list(d.get("papsInf"))
    paps = paps_list[0] if paps_list else {}

    mng_no = str(item.get("cltrMngNo", "")).strip()
    prpt_cd = str(item.get("prptDivCd", "")).strip()
    prpt_nm = str(item.get("prptDivNm", "")).strip()
    pvct_yn = str(item.get("pvctTrgtYn", "")).upper().strip()
    mcls = str(item.get("cltrUsgMclsCtgrNm", "")).strip()
    scls = str(item.get("cltrUsgSclsCtgrNm", "")).strip()
    cat_text = f"{mcls} {scls}"
    name = str(item.get("onbidCltrNm", "")).strip()
    addr = str(
        d.get("zadrNm")
        or d.get("cltrRadr")
        or f"{item.get('lctnSdnm', '')} {item.get('lctnSggnm', '')} {item.get('lctnEmdNm', '')}".strip()
    )

    min_bid = item["_min_bid"]
    appraised = item["_appraised"]
    discount = item["_discount"]
    usbd_nft = item["_usbd_nft"]
    price_status = item["_anomaly"]

    # 상세 응답의 감정가·최저가 불일치 교차 경고
    dtl_min_bid = parse_int(d.get("lowstBidPrcIndctCont"))
    if dtl_min_bid > 0 and dtl_min_bid != min_bid:
        price_status = f"가격검증필요(목록{min_bid:,}/상세{dtl_min_bid:,}불일치)"

    # 권리 텍스트 종합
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
        return None  # 치명적 특수권리 자동 제외(DROP)

    reasons = []
    if has_meaningful_text(dspl_vld):
        reasons.append("매각유효권리")
    if has_meaningful_text(ersr_excl):
        reasons.append("말소제외권리")
    if has_meaningful_text(purr_qlfc):
        reasons.append("매수인자격/선순위전세권")

    unerasable = [x for x in to_list(d.get("dtbtRqrMtrsList")) if str(x.get("ersrPsblYn", "")).upper() == "N"]
    if unerasable:
        reasons.append(f"말소불가배분({len(unerasable)}건)")
    if str(item.get("crtnYn", "")).upper() == "Y":
        reasons.append("공고정정있음")
    for kw in ALL_CHECK_SCAN_KW:
        if kw in all_txt:
            reasons.append(kw)

    is_commercial = any(k in cat_text for k in ("근린", "상가", "업무", "점포", "숙박"))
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
    rights_tier = classify_rights_tier(prpt_cd, dedup_reasons)

    # 임대료 근거 (점유관계 → 임대차 → 보수적 추정)
    ocpy_list = to_list(d.get("ocpyRelList"))
    leas_list = to_list(d.get("leasInfList"))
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

    # 금액대별 예비비 + 취득세율 반영 수익률 및 실행상한
    repair_reserve = repair_reserve_for_bid(min_bid)
    tax_rate = 0.046 if is_commercial else (0.124 if ENTITY_TYPE == "CORP" else 0.013)
    cash_in = max(min_bid * (1 + tax_rate) + repair_reserve - deposit, 10_000_000)
    est_yield = round((monthly_rent * 12) / cash_in * 100, 2)
    max_bid = int(round((((monthly_rent * 12) / TARGET_YIELD) + deposit - repair_reserve) / (1 + tax_rate), -5))

    priority_score, priority_grade = score_priority(
        rights_tier, est_yield, rent_src, min_bid, max_bid, discount,
        prpt_cd, pvct_yn, addr, price_status,
    )

    apsl_list = to_list(d.get("apslEvlClgList"))
    apsl_url = str(apsl_list[0].get("urlAdr") or "").strip() if apsl_list else ""
    onbid_url = (
        "https://www.onbid.co.kr/op/cta/cltrdtl/collateralDetailMoveableAssetsList.do"
        f"?searchCltrMnmtNo={urllib.parse.quote(mng_no)}"
    )
    bid_end = str(item.get("cltrBidEndDt", "")).strip()

    return {
        "우선순위등급": priority_grade,
        "우선순위점수": priority_score,
        "권리군": rights_tier,
        "가격상태": price_status,
        "권리상태": rights_status,
        "금액단계": get_price_bucket_label(min_bid),
        "관리번호": mng_no,
        "온비드링크": onbid_url,
        "감정평가서URL": apsl_url,
        "재산유형": prpt_nm,
        "소재지": addr,
        "용도": f"{mcls} > {scls}",
        "감정가(원)": appraised,
        "최저입찰가(원)": min_bid,
        "할인율(%)": discount,
        "유찰횟수": usbd_nft,
        "입찰구분": "수의계약가능" if pvct_yn == "Y" else "일반입찰",
        "입찰마감": bid_end,
        "마감상태": check_deadline_status(bid_end),
        "임대료근거": rent_src,
        "보증금(원)": deposit,
        "월세(원)": monthly_rent,
        "추정연수익률(%)": est_yield,
        "가정실행상한(원)": max_bid,
        "적용예비비(원)": repair_reserve,
        "적용취득세율(%)": round(tax_rate * 100, 1),
        "신규여부": item["_is_new_tag"],
        "물건명": name,
        "감정평가서원문URL": apsl_url,
        "온비드원문URL": onbid_url,
    }


def split_by_stages(df: pd.DataFrame) -> dict[str, pd.DataFrame]:
    stages: dict[str, pd.DataFrame] = {}
    upper_caps = [s[2] for s in STAGE_DEFS]
    for idx, (_, sheet_name, cap, _) in enumerate(STAGE_DEFS):
        if SPLIT_MODE == "EXCLUSIVE" and idx < len(STAGE_DEFS) - 1:
            lower_cap = upper_caps[idx + 1]
            sub = df[(df["최저입찰가(원)"] >= lower_cap) & (df["최저입찰가(원)"] < cap)].copy()
        else:
            sub = df[df["최저입찰가(원)"] < cap].copy()
        stages[sheet_name] = sub
    return stages


# =========================================================
# openpyxl 하이퍼링크 & 스타일 적용 엑셀 생성
# =========================================================
GRADE_FILLS = {
    "1순위_즉시검토": PatternFill("solid", fgColor="D9EAD3"),
    "2순위_원문확인": PatternFill("solid", fgColor="CFE2F3"),
    "3순위_심층검토": PatternFill("solid", fgColor="FFF2CC"),
    "4순위_비압류별도": PatternFill("solid", fgColor="EFEFEF"),
    "보류_가격검증필요": PatternFill("solid", fgColor="F4CCCC"),
}
HEADER_FILL = PatternFill("solid", fgColor="1F4E78")
HEADER_FONT = Font(color="FFFFFF", bold=True)
LINK_FONT = Font(color="0563C1", underline="single")
CURRENCY_COLS = {"감정가(원)", "최저입찰가(원)", "보증금(원)", "월세(원)", "가정실행상한(원)", "적용예비비(원)"}
PCT_1_COLS = {"할인율(%)", "적용취득세율(%)"}
PCT_2_COLS = {"추정연수익률(%)"}


def display_width(text: str) -> int:
    w = 0
    for ch in str(text):
        w += 2 if ord(ch) > 127 else 1
    return w


def write_styled_sheet(ws, df: pd.DataFrame, is_summary: bool = False):
    cols = list(df.columns)
    ws.append(cols)
    for col_idx, _ in enumerate(cols, 1):
        cell = ws.cell(row=1, column=col_idx)
        cell.fill = HEADER_FILL
        cell.font = HEADER_FONT
        cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
    ws.row_dimensions[1].height = 24

    for row_idx, row in enumerate(df.itertuples(index=False), start=2):
        grade_val = ""
        for col_idx, (col_name, val) in enumerate(zip(cols, row), 1):
            cell = ws.cell(row=row_idx, column=col_idx)
            if col_name == "우선순위등급":
                grade_val = str(val)

            if not is_summary and col_name in ("온비드링크", "감정평가서URL"):
                url = str(val or "").strip()
                if url.startswith(("http://", "https://")):
                    cell.value = "온비드 열기" if col_name == "온비드링크" else "감정평가서 열기"
                    cell.hyperlink = url
                    cell.font = LINK_FONT
                    cell.alignment = Alignment(horizontal="center", vertical="center")
                else:
                    cell.value = "없음"
                    cell.alignment = Alignment(horizontal="center", vertical="center")
            elif not is_summary and col_name in ("온비드원문URL", "감정평가서원문URL"):
                url = str(val or "").strip()
                cell.value = url
                if url.startswith(("http://", "https://")):
                    cell.hyperlink = url
                    cell.font = LINK_FONT
            else:
                cell.value = val
                if col_name in CURRENCY_COLS:
                    cell.number_format = "#,##0"
                elif col_name in PCT_1_COLS:
                    cell.number_format = "0.0"
                elif col_name in PCT_2_COLS:
                    cell.number_format = "0.00"
                if col_name in ("우선순위점수", "유찰횟수", "권리군", "금액단계", "마감상태", "입찰구분", "신규여부"):
                    cell.alignment = Alignment(horizontal="center", vertical="center")

        if not is_summary and grade_val in GRADE_FILLS:
            ws.cell(row=row_idx, column=1).fill = GRADE_FILLS[grade_val]

    # 열 너비 자동 조정 + 틀고정 + 자동필터
    for col_idx, col_name in enumerate(cols, 1):
        max_w = display_width(col_name) + 2
        if not is_summary and col_name in ("온비드링크", "감정평가서URL"):
            max_w = max(max_w, 15)
        elif not is_summary and col_name in ("온비드원문URL", "감정평가서원문URL"):
            max_w = 28
        else:
            for val in df[col_name].head(60):
                max_w = max(max_w, display_width(val) + 2)
        ws.column_dimensions[get_column_letter(col_idx)].width = min(max(max_w, 10), 42)

    ws.freeze_panes = "A2"
    if len(df) > 0:
        ws.auto_filter.ref = ws.dimensions


def build_summary_df(stages: dict[str, pd.DataFrame]) -> pd.DataFrame:
    rows = []
    for sheet_name, sdf in stages.items():
        if sdf.empty:
            rows.append({
                "금액단계시트": sheet_name, "전체건수": 0, "정상가격건수": 0, "가격이상건수": 0,
                "1군_PASS": 0, "2군_CHECK_LOW": 0, "3군_CHECK_HIGH": 0, "4군_비압류": 0,
                "1순위_즉시검토": 0, "2순위_원문확인": 0, "명세서실측임대료": 0, "평균추정수익률(%)": 0.0,
            })
            continue
        normal_df = sdf[sdf["가격상태"] == "정상"]
        rows.append({
            "금액단계시트": sheet_name,
            "전체건수": len(sdf),
            "정상가격건수": len(normal_df),
            "가격이상건수": len(sdf) - len(normal_df),
            "1군_PASS": int((sdf["권리군"] == "1군_PASS").sum()),
            "2군_CHECK_LOW": int((sdf["권리군"] == "2군_CHECK_LOW").sum()),
            "3군_CHECK_HIGH": int((sdf["권리군"] == "3군_CHECK_HIGH").sum()),
            "4군_비압류": int((sdf["권리군"] == "4군_NON_SEIZED").sum()),
            "1순위_즉시검토": int((sdf["우선순위등급"] == "1순위_즉시검토").sum()),
            "2순위_원문확인": int((sdf["우선순위등급"] == "2순위_원문확인").sum()),
            "명세서실측임대료": int(sdf["임대료근거"].str.contains("명세서", na=False).sum()),
            "평균추정수익률(%)": round(float(normal_df["추정연수익률(%)"].mean()), 2) if not normal_df.empty else 0.0,
        })
    return pd.DataFrame(rows)


def save_workbook(
    xlsx_path: Path,
    summary_df: pd.DataFrame,
    top_df: pd.DataFrame,
    stages: dict[str, pd.DataFrame],
    anomaly_df: pd.DataFrame,
):
    wb = Workbook()
    ws0 = wb.active
    ws0.title = "00_단계별요약"
    write_styled_sheet(ws0, summary_df, is_summary=True)

    ws_top = wb.create_sheet("00_투자우선순위_TOP")
    write_styled_sheet(ws_top, top_df)

    for sheet_name, sdf in stages.items():
        ws = wb.create_sheet(sheet_name)
        write_styled_sheet(ws, sdf)

    ws_anom = wb.create_sheet("99_가격이상_검증대기")
    write_styled_sheet(ws_anom, anomaly_df)

    wb.save(xlsx_path)


def save_single_stage_xlsx(path: Path, df: pd.DataFrame, title: str):
    wb = Workbook()
    ws = wb.active
    ws.title = title[:31]
    write_styled_sheet(ws, df)
    wb.save(path)


# =========================================================
# HTML + 평문 이메일 발송 (하이퍼링크 포함)
# =========================================================
def render_html_table(df: pd.DataFrame, cols: list[str]) -> str:
    if df.empty:
        return "<p>해당 조건 물건이 없습니다.</p>"
    ths = "".join(f"<th style='background:#1F4E78;color:#fff;padding:6px;white-space:nowrap;'>{html.escape(c)}</th>" for c in cols)
    trs = []
    for row in df[cols].itertuples(index=False):
        tds = []
        for col, val in zip(cols, row):
            if col in ("온비드링크", "감정평가서URL"):
                url = str(val or "").strip()
                if url.startswith(("http://", "https://")):
                    label = "온비드 열기" if col == "온비드링크" else "감정평가서"
                    tds.append(f"<td style='padding:5px;text-align:center;white-space:nowrap;'><a href='{html.escape(url, quote=True)}' target='_blank'>{label}</a></td>")
                else:
                    tds.append("<td style='padding:5px;text-align:center;'>없음</td>")
            elif col in CURRENCY_COLS and isinstance(val, (int, float)):
                tds.append(f"<td style='padding:5px;text-align:right;white-space:nowrap;'>{int(val):,}</td>")
            elif col in PCT_2_COLS and isinstance(val, (int, float)):
                tds.append(f"<td style='padding:5px;text-align:right;white-space:nowrap;'>{val:.2f}</td>")
            elif col in PCT_1_COLS and isinstance(val, (int, float)):
                tds.append(f"<td style='padding:5px;text-align:right;white-space:nowrap;'>{val:.1f}</td>")
            else:
                tds.append(f"<td style='padding:5px;'>{html.escape(str(val))}</td>")
        trs.append(f"<tr>{''.join(tds)}</tr>")
    return f"<table border='1' cellspacing='0' cellpadding='0' style='border-collapse:collapse;font-size:12px;'><thead><tr>{ths}</tr></thead><tbody>{''.join(trs)}</tbody></table>"


def send_email(summary_df: pd.DataFrame, top_df: pd.DataFrame, full_df: pd.DataFrame, anomaly_df: pd.DataFrame, xlsx_paths: list[Path]):
    if not (SMTP_USER and SMTP_PASS and MAIL_TO):
        print("[안내] Gmail Secret 미설정으로 메일 발송은 건너뛰고 엑셀 파일만 저장합니다.")
        return

    today = datetime.now(KST).strftime("%Y-%m-%d")
    anom_cnt = len(anomaly_df)
    normal_cnt = len(full_df) - anom_cnt

    msg = EmailMessage()
    msg["Subject"] = f"[온비드 5단계 여과 · {today}] 전체 {len(full_df)}건 (우선TOP {len(top_df)}건 / 가격검증 {anom_cnt}건)"
    msg["From"] = SMTP_USER
    msg["To"] = MAIL_TO

    # 평문 본문 (스팸 오탐 완화용 핵심 요약 포함)
    plain_lines = [
        f"온비드 공매 5단계 금액별 여과 리포트 ({today})",
        f"- 전체 수집·분석: {len(full_df)}건 (정상가격 {normal_cnt}건 / 가격검증필요 {anom_cnt}건)",
        f"- 권리분석 완료 투자우선순위 TOP(1~2순위): {len(top_df)}건",
        "",
        "[단계별 건수]",
    ]
    for r in summary_df.itertuples(index=False):
        plain_lines.append(f"  * {r.금액단계시트}: 전체 {r.전체건수}건 (정상 {r.정상가격건수}건 / PASS {r._asdict().get('1군_PASS', 0)}건)")
    plain_lines.append("")
    plain_lines.append("상세 표·하이퍼링크·단계별 시트는 첨부된 엑셀 파일을 확인하세요.")
    msg.set_content("\n".join(plain_lines))

    warn_html = ""
    if anom_cnt > 0:
        warn_html = (
            f"<div style='background:#FCE4D6;border:1px solid #C00000;padding:8px;margin:10px 0;'>"
            f"<b>⚠ 가격 이상 검증 경고 ({anom_cnt}건):</b> 감정가의 정확히 10%(입찰보증금 의심) 또는 유찰 0회 과다할인 물건이 감지되어 "
            f"<code>99_가격이상_검증대기</code> 시트로 격리했습니다. GitHub Actions 로그의 <code>[가격진단]</code> 줄을 확인해 주세요.</div>"
        )

    summary_html = render_html_table(summary_df, list(summary_df.columns))
    preview_df = top_df.head(15) if not top_df.empty else full_df.head(15)
    preview_title = "권리분석 완료 투자우선순위 TOP (최대 15건)" if not top_df.empty else "전체 분석 미리보기 (정상가격 TOP 없음 — 가격검증대기 포함 상위 15건)"
    preview_cols = [
        "우선순위등급", "우선순위점수", "권리군", "가격상태", "금액단계", "관리번호",
        "온비드링크", "감정평가서URL", "소재지", "용도", "최저입찰가(원)", "할인율(%)",
        "임대료근거", "월세(원)", "추정연수익률(%)", "가정실행상한(원)", "마감상태",
    ]
    preview_html = render_html_table(preview_df, preview_cols)

    body_html = f"""
    <html><body style='font-family:Malgun Gothic,Apple SD Gothic Neo,sans-serif;color:#222;'>
      <h3>온비드 5단계 금액별 여과 &amp; 투자우선순위 리포트 ({today})</h3>
      <p>기준: {SPLIT_MODE} (10억↓ → 7억↓ → 5억↓ → 3억↓ → 1억↓) · 동일공고 상한 {MAX_PER_NOTICE}건<br>
      ※ 모든 링크·수익률·실행상한은 1차 스크리닝 참고용이며, 최종 입찰 전 반드시 온비드 공매재산명세서·최신 등기부·건축물대장 원문을 대조하세요.</p>
      {warn_html}
      <h4>1. 단계별 요약 (Funnel)</h4>
      {summary_html}
      <h4>2. {preview_title}</h4>
      {preview_html}
      <p style='margin-top:14px;color:#555;font-size:12px;'>※ 전체 5단계 시트·원문 URL·권리사유는 첨부 엑셀 파일에 모두 들어 있습니다.</p>
    </body></html>
    """
    msg.add_alternative(body_html, subtype="html")

    for xp in xlsx_paths:
        msg.add_attachment(
            xp.read_bytes(),
            maintype="application",
            subtype="vnd.openxmlformats-officedocument.spreadsheetml.sheet",
            filename=xp.name,
        )

    with smtplib.SMTP_SSL("smtp.gmail.com", 465) as smtp:
        smtp.login(SMTP_USER, SMTP_PASS)
        smtp.send_message(msg)
    print(f"[완료] {MAIL_TO} 주소로 이메일 발송 성공! (첨부 {len(xlsx_paths)}개)")


def main():
    probe_auth_mode()
    seen = load_seen(SEEN_FILE)
    rows = fetch_list()
    candidates = filter_candidates_by_buckets(rows, seen)
    print(f"[필터] 전체 {len(rows)}건 중 5단계 균형 상세조회 대상 {len(candidates)}건")

    results = []
    for idx, item in enumerate(candidates, 1):
        mng_no = str(item.get("cltrMngNo", ""))
        cond_no = str(item.get("pbctCdtnNo", ""))
        print(f"  ({idx}/{len(candidates)}) 상세조회: {mng_no}")
        try:
            detail = fetch_detail(mng_no, cond_no)
            analyzed = analyze_item(item, detail)
            if analyzed:
                results.append(analyzed)
        except Exception as e:
            print(f"    [건너뜀] {mng_no}: {redact_key(str(e))}")
        time.sleep(0.3)

    if not results:
        print("조건 충족 신규 물건 없음.")
        return

    df = pd.DataFrame(results)[OUTPUT_COLS]
    df["_is_normal"] = (df["가격상태"] == "정상").astype(int)
    grade_order = {
        "1순위_즉시검토": 1,
        "2순위_원문확인": 2,
        "3순위_심층검토": 3,
        "4순위_비압류별도": 4,
        "보류_가격검증필요": 5,
    }
    df["_g_ord"] = df["우선순위등급"].map(grade_order).fillna(9)
    df = df.sort_values(
        by=["_is_normal", "_g_ord", "우선순위점수", "추정연수익률(%)", "할인율(%)"],
        ascending=[False, True, False, False, False],
    ).drop(columns=["_is_normal", "_g_ord"]).reset_index(drop=True)

    # 5단계 누적 재분류 + 우선순위 TOP + 가격이상 격리
    stages = split_by_stages(df)
    summary_df = build_summary_df(stages)
    top_df = df[
        (df["가격상태"] == "정상")
        & (df["우선순위등급"].isin(["1순위_즉시검토", "2순위_원문확인"]))
    ].reset_index(drop=True)
    anomaly_df = df[df["가격상태"] != "정상"].reset_index(drop=True)

    stamp = datetime.now(KST).strftime("%Y%m%d")
    main_xlsx = Path(f"onbid_priority_cascade_{stamp}.xlsx")
    save_workbook(main_xlsx, summary_df, top_df, stages, anomaly_df)
    xlsx_paths = [main_xlsx]
    print(f"[저장] {main_xlsx} (전체 {len(df)}건 / TOP {len(top_df)}건 / 가격검증 {len(anomaly_df)}건)")

    if EXPORT_SEPARATE_FILES:
        for _, sheet_name, _, fname in STAGE_DEFS:
            sp = Path(fname)
            save_single_stage_xlsx(sp, stages[sheet_name], sheet_name)
            xlsx_paths.append(sp)
            print(f"[추가저장] {sp} ({len(stages[sheet_name])}건)")

    send_email(summary_df, top_df, df, anomaly_df, xlsx_paths)

    for row in df[["관리번호", "최저입찰가(원)"]].itertuples(index=False):
        seen[str(row.관리번호)] = int(row._2)
    SEEN_FILE.write_text(json.dumps(dict(sorted(seen.items())), ensure_ascii=False, indent=2), encoding="utf-8")


if __name__ == "__main__":
    main()
