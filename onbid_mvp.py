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
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter

try:
    from zoneinfo import ZoneInfo

    KST = ZoneInfo("Asia/Seoul")
except Exception:
    KST = timezone(timedelta(hours=9))

# =========================================================
# 운영 설정 (필요 시 여기 숫자/옵션만 수정하세요)
# =========================================================
MAX_SCAN_BID = 1_000_000_000      # 최상단 수집 상한: 10억 원 미만
MIN_DISCOUNT_RATE = 20.0          # 감정가 대비 최소 할인율(%)
TARGET_YIELD = 0.075              # 목표 무대출 연 수익률 (7.5%)
ENTITY_TYPE = "INDIVIDUAL"        # "INDIVIDUAL"(개인) 또는 "CORP"(법인)
FILTER_MODE = "CUMULATIVE"        # "CUMULATIVE"(누적 여과) 또는 "EXCLUSIVE"(구간 비중복)
EXPORT_SEPARATE_FILES = False     # True면 5개 단계별 개별 .xlsx 파일도 추가 생성
EMAIL_TOP_LIMIT = 15              # 메일 HTML 본문 TOP 우선순위 표 최대 표시 건수

PRPT_DIV_CODES = ["0007", "0005", "0013"]  # 0007:압류(권리상세), 0005:기타일반, 0013:파산
PRPT_SCAN_PAGES = {
    "0007": 6,                    # 권리상세가 제공되는 압류재산 우선 확대 스캔(600건)
    "0005": 2,
    "0013": 2,
}
MAX_PER_NOTICE = 2                # 동일 공고번호(없으면 관리번호 앞자리)당 최대 선정 건수

# (시트명, 금액대라벨, 하한(이상), 상한(미만), 상세조회 쿼터, 구간별 예비비)
CASCADE_STAGES = [
    ("1단계_10억미만", "7억~10억미만", 700_000_000, 1_000_000_000, 10, 20_000_000),
    ("2단계_7억미만", "5억~7억미만", 500_000_000, 700_000_000, 10, 15_000_000),
    ("3단계_5억미만", "3억~5억미만", 300_000_000, 500_000_000, 10, 10_000_000),
    ("4단계_3억미만", "1억~3억미만", 100_000_000, 300_000_000, 10, 8_000_000),
    ("5단계_1억미만", "1억미만", 0, 100_000_000, 10, 5_000_000),
]

# API 호출 안정성 설정
REQUEST_TIMEOUT = (10, 35)        # (연결 타임아웃, 응답 타임아웃)
RETRY_DELAYS = [2, 4, 8, 12]      # 재시도 대기시간(초)
REQUEST_INTERVAL = 0.8            # 호출 간격(초)

# =========================================================
# 환경변수 & 인증키 로드 (공백·줄바꿈 자동 제거)
# =========================================================
RAW_ENV_KEY = os.environ.get("DATA_GO_KR_KEY", "")
RAW_KEY = re.sub(r"\s+", "", RAW_ENV_KEY)
HAD_WHITESPACE = RAW_ENV_KEY != RAW_KEY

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

INCLUDE_CATS = [
    "근린", "상가", "업무", "오피스텔", "다가구", "다세대",
    "연립", "단독", "주택", "아파트", "주상복합", "점포", "숙박",
]
EXCLUDE_EXACT = {
    "임야", "전", "답", "과수원", "묘지", "도로",
    "구거", "하천", "유지", "염전", "목장용지", "불용품",
}
DROP_KW = ["대지권미등기", "토지별도등기", "법정지상권", "분묘"]
CHECK_KW = [
    "위반건축물", "임차권", "선순위", "대항력", "유치권",
    "가처분", "가등기", "교부청구", "HUG", "당해세",
]
HIGH_RISK_TOKENS = (
    "매각유효권리",
    "말소제외권리",
    "매수인자격/선순위전세권",
    "말소불가배분",
    "임차권",
    "선순위",
    "대항력",
    "유치권",
    "가처분",
    "가등기",
    "교부청구",
    "HUG",
    "당해세",
)
GRADE_ORDER = {
    "1순위_즉시검토": 1,
    "2순위_원문확인": 2,
    "3순위_심층검토": 3,
    "4순위_비압류별도": 4,
    "보류_가격검증필요": 5,
}
SUMMARY_COLUMNS = [
    "금액단계시트",
    "전체건수",
    "정상가격건수",
    "가격이상건수",
    "1군_PASS",
    "2군_CHECK_LOW",
    "3군_CHECK_HIGH",
    "4군_비압류",
    "1순위_즉시검토",
    "2순위_원문확인",
    "명세서실측임대료",
    "평균추정수익률(%)",
]
DATA_COLUMNS = [
    "우선순위등급",
    "우선순위점수",
    "권리군",
    "가격상태",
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
    "마감상태",
    "입찰시작",
    "입찰마감",
    "임대료근거",
    "보증금(원)",
    "월세(원)",
    "추정연수익률(%)",
    "가정실행상한(원)",
    "적용예비비(원)",
    "적용취득세율(%)",
    "권리상태",
    "가격검증사유",
    "점수내역",
    "공고번호",
    "물건명",
    "온비드원문URL",
    "감정평가서원문URL",
]
EMAIL_TOP_COLUMNS = [
    "우선순위등급",
    "우선순위점수",
    "권리군",
    "가격상태",
    "금액단계",
    "관리번호",
    "온비드링크",
    "감정평가서URL",
    "소재지",
    "용도",
    "최저입찰가(원)",
    "할인율(%)",
    "임대료근거",
    "월세(원)",
    "추정연수익률(%)",
    "가정실행상한(원)",
    "마감상태",
]

# 전역 실행 상태
ACTIVE_KEY_STR = ""
_LOGGED_EMPTY_CODES: set[str] = set()
_LOGGED_LIST_SAMPLE = False
_LOGGED_DETAIL_SAMPLE = False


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
            redact_tokens.update((val, val.lower(), val.upper()))
            if val not in seen_vals:
                seen_vals.add(val)
                unique.append((name, val))
    for base in (RAW_KEY, RAW_ENC_ENV, RAW_DEC_ENV, dec_base, enc_base):
        if base:
            redact_tokens.add(base)
    return unique, {t for t in redact_tokens if len(t) >= 8}


KEY_CANDIDATES, REDACT_TOKENS = build_key_candidates()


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


def is_valid_http_url(url: str) -> bool:
    return bool(url) and url.strip().lower().startswith(("http://", "https://"))


def safe_get(url: str) -> requests.Response:
    """연결 끊김·지연·일시적 서버 오류 시 자동 재시도"""
    last_err = None
    for attempt in range(len(RETRY_DELAYS) + 1):
        try:
            resp = requests.get(url, headers=HEADERS, timeout=REQUEST_TIMEOUT)
            if resp.status_code in (429, 500, 502, 503, 504):
                status = resp.status_code
                resp.close()
                if attempt < len(RETRY_DELAYS):
                    delay = RETRY_DELAYS[attempt]
                    log(f"[재시도 {attempt + 1}/{len(RETRY_DELAYS)}] HTTP {status} → {delay}초 대기 후 재호출")
                    time.sleep(delay)
                    continue
                raise RuntimeError(f"HTTP {status} 오류 (재시도 초과)")
            return resp
        except (
            requests.exceptions.ConnectionError,
            requests.exceptions.Timeout,
            requests.exceptions.ChunkedEncodingError,
        ) as e:
            last_err = e
            if attempt < len(RETRY_DELAYS):
                delay = RETRY_DELAYS[attempt]
                log(
                    f"[재시도 {attempt + 1}/{len(RETRY_DELAYS)}] "
                    f"연결 끊김/지연({type(e).__name__}) → {delay}초 대기 후 재호출"
                )
                time.sleep(delay)
            else:
                raise RuntimeError(f"연결 실패(재시도 초과): {redact_key(str(e))}") from e
    raise RuntimeError(f"연결 실패: {redact_key(str(last_err))}")


def parse_api_response(resp: requests.Response) -> tuple[str, list, int]:
    try:
        data = resp.json()
    except ValueError:
        raise RuntimeError(f"JSON 아님 (HTTP {resp.status_code}): {redact_key(resp.text[:500])}")

    # 차세대 온비드 응답 구조(response.header / result / 루트) 통합 처리
    root = data.get("response", data) if isinstance(data, dict) else {}
    header = root.get("header") or (data.get("result") if isinstance(data, dict) else None) or root
    code = str(header.get("resultCode") or header.get("code") or "").strip() if isinstance(header, dict) else ""

    if not code:
        preview = redact_key(resp.text[:300]).replace("\n", " ")
        if preview not in _LOGGED_EMPTY_CODES and len(_LOGGED_EMPTY_CODES) < 3:
            _LOGGED_EMPTY_CODES.add(preview)
            log(f"[빈 code 진단] 빈 code 응답 원문 일부: {preview}")

    if code == "03":  # NODATA_ERROR (물건 0건)
        return code, [], 0
    if code not in ("00", "0000", ""):
        msg = redact_key(str(header.get("resultMsg", "") if isinstance(header, dict) else ""))
        raise RuntimeError(f"온비드 API 오류 [{code}]: {msg}")

    body = root.get("body") if isinstance(root, dict) else None
    if not isinstance(body, dict):
        body = data.get("body") if isinstance(data, dict) and isinstance(data.get("body"), dict) else {}

    total_count = parse_int(
        body.get("totalCount")
        or (root.get("totalCount") if isinstance(root, dict) else 0)
        or (data.get("totalCount") if isinstance(data, dict) else 0)
    )
    items_obj = body.get("items")
    if items_obj is None and isinstance(data, dict):
        items_obj = data.get("items")
    raw_items = items_obj.get("item") if isinstance(items_obj, dict) else items_obj
    return code, to_list(raw_items), total_count


def probe_auth_mode() -> str:
    """Encoding/Decoding 후보 중 실제 구동되는 키 전송 방식을 자동 탐지"""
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
        resp = safe_get(url)
        ctype = resp.headers.get("Content-Type", "")
        server = resp.headers.get("Server", "")
        if resp.status_code != 200:
            body_preview = redact_key(resp.text[:400]).replace("\n", " ")
            log(
                f"[탐색 실패] {mode_name} → HTTP {resp.status_code} | "
                f"Content-Type={ctype} | Server={server} | body={body_preview}"
            )
            continue
        try:
            code, items, _ = parse_api_response(resp)
            log(f"[탐색 성공] 자동 채택 방식 = {mode_name} (resultCode={code}, 샘플={len(items)}건)")
            return key_str
        except RuntimeError as e:
            log(f"[탐색 실패] {mode_name} → HTTP 200이지만 API 거절: {e}")

    hint = (
        "후보가 1개뿐이므로 Encoding/Decoding 차이 문제가 아닙니다. 승인 반영 대기·키 재복사·GitHub 해외 IP 차단 여부를 확인하세요."
        if len(KEY_CANDIDATES) == 1
        else "모든 Encoding/Decoding 방식이 거절되었습니다. 위 [탐색 실패] body 내용을 확인하세요."
    )
    raise RuntimeError(f"인증키 자동 탐색 실패: {hint}")


def request_api(url: str, params: dict) -> tuple[str, list, int]:
    full_url = build_url(url, ACTIVE_KEY_STR, params)
    resp = safe_get(full_url)
    if resp.status_code != 200:
        body_preview = redact_key(resp.text[:600]).replace("\n", " ")
        raise RuntimeError(
            f"HTTP {resp.status_code} 오류 | Content-Type={resp.headers.get('Content-Type')} | body={body_preview}"
        )
    return parse_api_response(resp)


def extract_diag_subset(obj: dict) -> dict:
    keywords = (
        "pbct", "cltrno", "pbanc", "bid", "prc", "amt",
        "rto", "nft", "dt", "nm", "icdl", "dtbt",
    )
    return {
        k: v for k, v in obj.items()
        if any(kw in k.lower() for kw in keywords) and len(str(v)) < 120
    }


def fetch_list() -> list[dict]:
    global _LOGGED_LIST_SAMPLE
    collected: dict[str, dict] = {}
    for prpt_cd in PRPT_DIV_CODES:
        max_pages = PRPT_SCAN_PAGES.get(prpt_cd, 2)
        for pvct in ("N", "Y"):  # N: 일반입찰, Y: 수의계약가능
            for page in range(1, max_pages + 1):
                params = {
                    "pageNo": page,
                    "numOfRows": 100,
                    "resultType": "json",
                    "prptDivCd": prpt_cd,
                    "pvctTrgtYn": pvct,
                    "dspsMthodCd": "0001",        # 매각만 (임대 제외)
                    "alcYn": "N",                 # 지분물건 제외
                    "lowstBidPrcStart": "1",
                    "lowstBidPrcEnd": str(MAX_SCAN_BID - 1),
                }
                try:
                    code, items, total_count = request_api(LIST_URL, params)
                except Exception as e:
                    log(f"[목록 건너뜀] prpt={prpt_cd} pvct={pvct} page={page}: {e}")
                    time.sleep(REQUEST_INTERVAL)
                    continue

                log(
                    f"[목록] prpt={prpt_cd} pvct={pvct} page={page} → "
                    f"{len(items)}건 (전체 {total_count}건, code={code})"
                )
                if items and not _LOGGED_LIST_SAMPLE:
                    _LOGGED_LIST_SAMPLE = True
                    log(f"[가격진단:list] 원본 키·값 = {json.dumps(extract_diag_subset(items[0]), ensure_ascii=False)}")

                if code == "03" or not items:
                    break
                for it in items:
                    mng_no = str(it.get("cltrMngNo", "")).strip()
                    if mng_no and mng_no not in collected:
                        collected[mng_no] = it
                if total_count > 0 and page * 100 >= total_count:
                    break
                time.sleep(REQUEST_INTERVAL)
    return list(collected.values())


def load_seen() -> dict[str, int | None]:
    """기존 리스트 형식과 신규 딕셔너리({관리번호: 최저입찰가}) 형식 모두 호환 로드"""
    if not SEEN_FILE.exists():
        return {}
    try:
        raw = json.loads(SEEN_FILE.read_text(encoding="utf-8"))
    except Exception as e:
        log(f"[경고] seen_ids.json 파싱 실패로 초기화합니다: {e}")
        return {}

    if isinstance(raw, list):
        return {str(x).strip(): None for x in raw if str(x).strip()}
    if isinstance(raw, dict):
        result: dict[str, int | None] = {}
        for k, v in raw.items():
            key = str(k).strip()
            if not key:
                continue
            val = parse_int(v) if v is not None else 0
            result[key] = val if val > 0 else None
        return result
    return {}


def save_seen(seen: dict[str, int | None]) -> None:
    cleaned = {k: seen[k] for k in sorted(seen.keys())}
    SEEN_FILE.write_text(json.dumps(cleaned, ensure_ascii=False, indent=2), encoding="utf-8")
    log(f"[저장] {SEEN_FILE} ({len(cleaned)}건 기록 완료)")


def get_notice_group_key(item: dict) -> str:
    pbanc = str(item.get("onbidPbancNo") or "").strip()
    if pbanc and pbanc not in ("0", "None", "null"):
        return f"PBANC:{pbanc}"
    mng_no = str(item.get("cltrMngNo") or "").strip()
    parts = mng_no.split("-")
    if len(parts) >= 2:
        return f"MNG:{parts[0]}-{parts[1]}"
    return f"MNG:{mng_no}"


def get_stage_meta(min_bid: int) -> tuple[str, str, int]:
    """(시트명, 구간라벨, 적용예비비) 반환"""
    for sheet_name, label, low, high, _, reserve in CASCADE_STAGES:
        if low <= min_bid < high:
            return sheet_name, label, reserve
    return CASCADE_STAGES[-1][0], CASCADE_STAGES[-1][1], CASCADE_STAGES[-1][5]


def detect_price_anomaly(appraised: int, min_bid: int, usbd_nft: int, discount: float) -> tuple[bool, str]:
    if appraised <= 0:
        return True, "감정가미확인"
    ratio = min_bid / appraised
    if 0.095 <= ratio <= 0.105:
        return True, f"감정가약10%(입찰보증금의심:{ratio * 100:.2f}%)"
    if usbd_nft == 0 and discount >= 40.0:
        return True, f"유찰0회과다할인({discount:.1f}%)"
    return False, "정상"


def filter_candidates(rows: list[dict], seen: dict[str, int | None]) -> list[dict]:
    buckets: dict[str, list[dict]] = {label: [] for _, label, *_ in CASCADE_STAGES}

    for r in rows:
        mng_no = str(r.get("cltrMngNo", "")).strip()
        if not mng_no:
            continue
        if str(r.get("alcYn", "")).upper() == "Y":
            continue

        min_bid = parse_int(r.get("lowstBidPrcIndctCont"))
        appraised = parse_int(r.get("apslEvlAmt"))
        if not (0 < min_bid < MAX_SCAN_BID):
            continue

        # 중복/재알림 판정: 이전보다 추가 유찰로 최저입찰가가 낮아진 경우 재알림 허용
        if mng_no in seen:
            prev_bid = seen[mng_no]
            if prev_bid is None or min_bid >= prev_bid:
                continue

        mcls = str(r.get("cltrUsgMclsCtgrNm", "")).strip()
        scls = str(r.get("cltrUsgSclsCtgrNm", "")).strip()
        cat_text = f"{mcls} {scls}"
        if (mcls == "토지") or (scls in EXCLUDE_EXACT) or not any(k in cat_text for k in INCLUDE_CATS):
            continue

        discount = round((1 - min_bid / appraised) * 100, 1) if appraised > 0 else 0.0
        if discount < MIN_DISCOUNT_RATE:
            continue

        usbd_nft = parse_int(r.get("usbdNft"))
        is_anom, anom_reason = detect_price_anomaly(appraised, min_bid, usbd_nft, discount)
        _, bucket_label, reserve = get_stage_meta(min_bid)

        r["_min_bid"] = min_bid
        r["_appraised"] = appraised
        r["_discount"] = discount
        r["_usbd_nft"] = usbd_nft
        r["_is_anomaly"] = is_anom
        r["_anomaly_reason"] = anom_reason
        r["_bucket_label"] = bucket_label
        r["_reserve"] = reserve
        buckets[bucket_label].append(r)

    selected: list[dict] = []
    notice_counts: dict[str, int] = {}

    for _, label, _, _, quota, _ in CASCADE_STAGES:
        pool = buckets[label]
        # 정상가격 → 압류재산(0007) → 유찰횟수 높은 순 → 할인율 높은 순
        pool.sort(
            key=lambda x: (
                x["_is_anomaly"],
                str(x.get("prptDivCd", "")) != "0007",
                -x["_usbd_nft"],
                -x["_discount"],
            )
        )
        picked = []
        for cand in pool:
            if len(picked) >= quota:
                break
            gkey = get_notice_group_key(cand)
            if notice_counts.get(gkey, 0) >= MAX_PER_NOTICE:
                continue
            notice_counts[gkey] = notice_counts.get(gkey, 0) + 1
            picked.append(cand)
        log(f"[버킷 쿼터] {label}: 풀 {len(pool)}건 → 선정 {len(picked)}/{quota}건 (동일공고 상한 {MAX_PER_NOTICE}건)")
        selected.extend(picked)

    return selected


def fetch_detail(cltr_mng_no: str, pbct_cdtn_no: str) -> dict:
    global _LOGGED_DETAIL_SAMPLE
    params = {
        "pageNo": 1,
        "numOfRows": 10,
        "resultType": "json",
        "cltrMngNo": cltr_mng_no,
    }
    if pbct_cdtn_no:
        params["pbctCdtnNo"] = pbct_cdtn_no
    code, items, _ = request_api(DETAIL_URL, params)
    detail = items[0] if (code != "03" and items) else {}
    if detail and not _LOGGED_DETAIL_SAMPLE:
        _LOGGED_DETAIL_SAMPLE = True
        log(f"[가격진단:detail] 원본 키·값 = {json.dumps(extract_diag_subset(detail), ensure_ascii=False)}")
    return detail


def format_dt_str(raw: str) -> str:
    s = re.sub(r"\D", "", str(raw or ""))
    if len(s) >= 12:
        return f"{s[0:4]}-{s[4:6]}-{s[6:8]} {s[8:10]}:{s[10:12]}"
    if len(s) >= 8:
        return f"{s[0:4]}-{s[4:6]}-{s[6:8]}"
    return str(raw or "").strip()


def calc_deadline_status(raw_end: str, today_kst) -> str:
    s = re.sub(r"\D", "", str(raw_end or ""))
    if len(s) < 8:
        return "일정확인"
    try:
        end_date = datetime.strptime(s[:8], "%Y%m%d").date()
    except ValueError:
        return "일정확인"
    diff = (end_date - today_kst).days
    if diff < 0:
        return "마감"
    if diff == 0:
        return "D-Day"
    return f"D-{diff}"


def classify_rights_group(prpt_cd: str, reasons: list[str]) -> str:
    if prpt_cd != "0007":
        return "4군_NON_SEIZED"
    if not reasons:
        return "1군_PASS"
    if any(r.startswith(tok) for r in reasons for tok in HIGH_RISK_TOKENS):
        return "3군_CHECK_HIGH"
    return "2군_CHECK_LOW"


def score_priority(
    prpt_cd: str,
    rights_group: str,
    is_anomaly: bool,
    est_yield: float,
    rent_src: str,
    min_bid: int,
    max_bid: int,
    discount: float,
    is_pvct: bool,
    addr: str,
) -> tuple[int, str, str]:
    # 1. 권리 안정성 (35점)
    s_rights = {
        "1군_PASS": 35,
        "2군_CHECK_LOW": 22,
        "3군_CHECK_HIGH": 10,
        "4군_NON_SEIZED": 8,
    }.get(rights_group, 8)

    # 2. 수익성 (25점)
    if est_yield >= 10.0:
        s_yield = 25
    elif est_yield >= 7.5:
        s_yield = 20
    elif est_yield >= 6.0:
        s_yield = 12
    elif est_yield >= 4.5:
        s_yield = 6
    else:
        s_yield = 0

    # 3. 임대료 근거 신뢰도 (15점)
    s_rent = 15 if rent_src.startswith("명세서") else 5

    # 4. 안전마진·실행상한 (15점) — 가격이상 의심 시 0점
    if is_anomaly:
        s_margin = 0
    else:
        s_margin = (10 if min_bid <= max_bid else 0) + (5 if discount >= 30.0 else 0)

    # 5. 입찰 접근성 (10점)
    metro_kws = ("서울", "경기", "인천")
    broad_kws = ("부산", "대구", "광주", "대전", "울산", "세종")
    if any(k in addr for k in metro_kws):
        s_region = 3
    elif any(k in addr for k in broad_kws):
        s_region = 2
    else:
        s_region = 1
    s_access = (5 if prpt_cd == "0007" else 0) + (2 if is_pvct else 0) + s_region

    total = s_rights + s_yield + s_rent + s_margin + s_access
    breakdown = f"권리{s_rights}/수익{s_yield}/임대{s_rent}/마진{s_margin}/접근{s_access}"

    if is_anomaly:
        grade = "보류_가격검증필요"
    elif rights_group == "1군_PASS" and total >= 65:
        grade = "1순위_즉시검토"
    elif rights_group in ("1군_PASS", "2군_CHECK_LOW") and total >= 50:
        grade = "2순위_원문확인"
    elif prpt_cd == "0007":
        grade = "3순위_심층검토"
    else:
        grade = "4순위_비압류별도"

    return total, grade, breakdown


def analyze_item(item: dict, d: dict, today_kst) -> dict | None:
    paps_list = to_list(d.get("papsInf"))
    paps = paps_list[0] if paps_list else {}

    mng_no = str(item.get("cltrMngNo", "")).strip()
    pbanc_no = str(item.get("onbidPbancNo") or d.get("onbidPbancNo") or "").strip()
    prpt_cd = str(item.get("prptDivCd", "")).strip()
    prpt_nm = str(item.get("prptDivNm", "")).strip()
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
    is_anomaly = item["_is_anomaly"]
    anomaly_reason = item["_anomaly_reason"]
    bucket_label = item["_bucket_label"]
    reserve = item["_reserve"]
    is_pvct = str(item.get("pvctTrgtYn", "")).upper() == "Y"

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

    reasons: list[str] = []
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
    for kw in CHECK_KW:
        if kw in all_txt:
            reasons.append(kw)

    is_commercial = any(k in cat_text for k in ("근린", "상가", "업무", "점포", "숙박"))
    if is_commercial:
        reasons.append("공부상용도교차확인")
    if prpt_cd != "0007":
        reasons.append("비압류재산(공고원문확인)")

    dedup_reasons = list(dict.fromkeys(reasons))
    rights_group = classify_rights_group(prpt_cd, dedup_reasons)
    rights_status = (
        f"CHECK_REQUIRED ({', '.join(dedup_reasons)})"
        if dedup_reasons
        else "PASS (등기부·명세서 원문확인 필수)"
    )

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

    tax_rate = 0.046 if is_commercial else (0.124 if ENTITY_TYPE == "CORP" else 0.013)
    cash_in = max(min_bid * (1 + tax_rate) + reserve - deposit, 10_000_000)
    est_yield = round((monthly_rent * 12) / cash_in * 100, 2)
    max_bid = int(round((((monthly_rent * 12) / TARGET_YIELD) + deposit - reserve) / (1 + tax_rate), -5))

    score, grade, breakdown = score_priority(
        prpt_cd=prpt_cd,
        rights_group=rights_group,
        is_anomaly=is_anomaly,
        est_yield=est_yield,
        rent_src=rent_src,
        min_bid=min_bid,
        max_bid=max_bid,
        discount=discount,
        is_pvct=is_pvct,
        addr=addr,
    )

    apsl_list = to_list(d.get("apslEvlClgList"))
    apsl_raw = str(apsl_list[0].get("urlAdr") or "").strip() if apsl_list else ""
    apsl_url = apsl_raw if is_valid_http_url(apsl_raw) else ""
    onbid_url = (
        "https://www.onbid.co.kr/op/cta/cltrdtl/collateralDetailMoveableAssetsList.do"
        f"?searchCltrMnmtNo={urllib.parse.quote(mng_no)}"
    )

    raw_bgng = str(item.get("cltrBidBgngDt") or d.get("cltrBidBgngDt") or "")
    raw_end = str(item.get("cltrBidEndDt") or d.get("cltrBidEndDt") or "")

    return {
        "우선순위등급": grade,
        "우선순위점수": score,
        "권리군": rights_group,
        "가격상태": "가격검증필요" if is_anomaly else "정상",
        "금액단계": bucket_label,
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
        "입찰구분": "수의계약가능" if is_pvct else "일반입찰",
        "마감상태": calc_deadline_status(raw_end, today_kst),
        "입찰시작": format_dt_str(raw_bgng),
        "입찰마감": format_dt_str(raw_end),
        "임대료근거": rent_src,
        "보증금(원)": deposit,
        "월세(원)": monthly_rent,
        "추정연수익률(%)": est_yield,
        "가정실행상한(원)": max_bid,
        "적용예비비(원)": reserve,
        "적용취득세율(%)": round(tax_rate * 100, 1),
        "권리상태": rights_status,
        "가격검증사유": anomaly_reason,
        "점수내역": breakdown,
        "공고번호": pbanc_no,
        "물건명": name,
        "온비드원문URL": onbid_url,
        "감정평가서원문URL": apsl_url,
    }


def sort_records(df: pd.DataFrame) -> pd.DataFrame:
    if df.empty:
        return pd.DataFrame(columns=DATA_COLUMNS)
    out = df.copy()
    out["_grade_rank"] = out["우선순위등급"].map(GRADE_ORDER).fillna(99)
    out = out.sort_values(
        by=["_grade_rank", "우선순위점수", "추정연수익률(%)", "할인율(%)"],
        ascending=[True, False, False, False],
    ).drop(columns=["_grade_rank"])
    return out.reindex(columns=DATA_COLUMNS).reset_index(drop=True)


def build_stage_frames(
    df_all: pd.DataFrame,
) -> tuple[pd.DataFrame, pd.DataFrame, dict[str, pd.DataFrame], pd.DataFrame]:
    summary_rows = []
    stage_dfs: dict[str, pd.DataFrame] = {}

    for sheet_name, _, low, high, _, _ in CASCADE_STAGES:
        if FILTER_MODE == "EXCLUSIVE":
            mask = (df_all["최저입찰가(원)"] >= low) & (df_all["최저입찰가(원)"] < high)
        else:
            mask = (df_all["최저입찰가(원)"] > 0) & (df_all["최저입찰가(원)"] < high)
        sub = sort_records(df_all[mask])
        stage_dfs[sheet_name] = sub

        normal = sub[sub["가격상태"] == "정상"]
        avg_yield = round(float(normal["추정연수익률(%)"].mean()), 2) if not normal.empty else 0.0
        summary_rows.append(
            {
                "금액단계시트": sheet_name,
                "전체건수": int(len(sub)),
                "정상가격건수": int(len(normal)),
                "가격이상건수": int((sub["가격상태"] != "정상").sum()),
                "1군_PASS": int((sub["권리군"] == "1군_PASS").sum()),
                "2군_CHECK_LOW": int((sub["권리군"] == "2군_CHECK_LOW").sum()),
                "3군_CHECK_HIGH": int((sub["권리군"] == "3군_CHECK_HIGH").sum()),
                "4군_비압류": int((sub["권리군"] == "4군_NON_SEIZED").sum()),
                "1순위_즉시검토": int((sub["우선순위등급"] == "1순위_즉시검토").sum()),
                "2순위_원문확인": int((sub["우선순위등급"] == "2순위_원문확인").sum()),
                "명세서실측임대료": int(sub["임대료근거"].astype(str).str.startswith("명세서").sum()),
                "평균추정수익률(%)": avg_yield,
            }
        )

    summary_df = pd.DataFrame(summary_rows, columns=SUMMARY_COLUMNS)
    top_df = sort_records(
        df_all[
            (df_all["가격상태"] == "정상")
            & (df_all["우선순위등급"].isin(["1순위_즉시검토", "2순위_원문확인"]))
        ]
    )
    anomaly_df = sort_records(df_all[df_all["가격상태"] != "정상"])
    return summary_df, top_df, stage_dfs, anomaly_df


def estimate_display_width(text: str) -> int:
    width = 0
    for ch in str(text):
        width += 2 if ord(ch) > 127 else 1
    return width


def style_worksheet(ws, df: pd.DataFrame, is_summary: bool = False) -> None:
    header_fill = PatternFill(start_color="1F4E78", end_color="1F4E78", fill_type="solid")
    header_font = Font(color="FFFFFF", bold=True, size=10)
    thin = Side(style="thin", color="D9D9D9")
    border = Border(left=thin, right=thin, top=thin, bottom=thin)

    fill_top1 = PatternFill(start_color="E2EFDA", end_color="E2EFDA", fill_type="solid")
    fill_top2 = PatternFill(start_color="FFF2CC", end_color="FFF2CC", fill_type="solid")
    fill_warn = PatternFill(start_color="FCE4D6", end_color="FCE4D6", fill_type="solid")
    link_font = Font(color="0563C1", underline="single", size=10)

    ws.freeze_panes = "A2"
    ws.row_dimensions[1].height = 26
    for col_idx in range(1, len(df.columns) + 1):
        cell = ws.cell(row=1, column=col_idx)
        cell.fill = header_fill
        cell.font = header_font
        cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        cell.border = border

    col_index_map = {name: i + 1 for i, name in enumerate(df.columns)}
    int_cols = {
        "감정가(원)", "최저입찰가(원)", "유찰횟수", "보증금(원)",
        "월세(원)", "가정실행상한(원)", "적용예비비(원)", "우선순위점수",
        "전체건수", "정상가격건수", "가격이상건수", "1군_PASS",
        "2군_CHECK_LOW", "3군_CHECK_HIGH", "4군_비압류",
        "1순위_즉시검토", "2순위_원문확인", "명세서실측임대료",
    }
    pct2_cols = {"추정연수익률(%)", "평균추정수익률(%)"}
    pct1_cols = {"할인율(%)", "적용취득세율(%)"}

    for row_idx in range(2, len(df) + 2):
        row_fill = None
        if not is_summary and "우선순위등급" in col_index_map:
            grade_val = str(ws.cell(row=row_idx, column=col_index_map["우선순위등급"]).value or "")
            if grade_val == "1순위_즉시검토":
                row_fill = fill_top1
            elif grade_val == "2순위_원문확인":
                row_fill = fill_top2
            elif grade_val == "보류_가격검증필요":
                row_fill = fill_warn

        for col_name, col_idx in col_index_map.items():
            cell = ws.cell(row=row_idx, column=col_idx)
            cell.border = border
            if row_fill:
                cell.fill = row_fill

            if col_name == "온비드링크":
                raw_url = str(cell.value or "").strip()
                if is_valid_http_url(raw_url):
                    cell.value = "온비드 열기"
                    cell.hyperlink = raw_url
                    cell.font = link_font
                else:
                    cell.value = "-"
                cell.alignment = Alignment(horizontal="center", vertical="center")
            elif col_name == "감정평가서URL":
                raw_url = str(cell.value or "").strip()
                if is_valid_http_url(raw_url):
                    cell.value = "감정평가서"
                    cell.hyperlink = raw_url
                    cell.font = link_font
                else:
                    cell.value = "-"
                cell.alignment = Alignment(horizontal="center", vertical="center")
            elif col_name in int_cols:
                cell.number_format = "#,##0"
                cell.alignment = Alignment(horizontal="right", vertical="center")
            elif col_name in pct2_cols:
                cell.number_format = "0.00"
                cell.alignment = Alignment(horizontal="right", vertical="center")
            elif col_name in pct1_cols:
                cell.number_format = "0.0"
                cell.alignment = Alignment(horizontal="right", vertical="center")
            else:
                cell.alignment = Alignment(vertical="center")

    if len(df.columns) > 0:
        ws.auto_filter.ref = f"A1:{get_column_letter(len(df.columns))}{max(len(df) + 1, 1)}"

    for col_name, col_idx in col_index_map.items():
        if col_name in ("온비드링크", "감정평가서URL"):
            ws.column_dimensions[get_column_letter(col_idx)].width = 14
            continue
        if col_name in ("온비드원문URL", "감정평가서원문URL"):
            ws.column_dimensions[get_column_letter(col_idx)].width = 24
            continue
        max_w = estimate_display_width(col_name) + 3
        if not df.empty:
            for val in df[col_name].head(100):
                max_w = max(max_w, estimate_display_width(str(val)) + 2)
        ws.column_dimensions[get_column_letter(col_idx)].width = min(max(max_w, 10), 48)


def write_styled_excel(xlsx_path: Path, sheets: list[tuple[str, pd.DataFrame, str, bool]]) -> None:
    with pd.ExcelWriter(xlsx_path, engine="openpyxl") as writer:
        for sheet_name, df, tab_color, is_summary in sheets:
            safe_name = sheet_name[:31]
            df.to_excel(writer, sheet_name=safe_name, index=False)
            ws = writer.sheets[safe_name]
            ws.sheet_properties.tabColor = tab_color
            style_worksheet(ws, df, is_summary=is_summary)


def export_reports(
    summary_df: pd.DataFrame,
    top_df: pd.DataFrame,
    stage_dfs: dict[str, pd.DataFrame],
    anomaly_df: pd.DataFrame,
    date_str: str,
) -> list[Path]:
    main_path = Path(f"onbid_priority_cascade_{date_str}.xlsx")
    sheets: list[tuple[str, pd.DataFrame, str, bool]] = [
        ("00_단계별요약", summary_df, "1F4E78", True),
        ("00_투자우선순위_TOP", top_df, "2E75B6", False),
    ]
    stage_colors = ["5B9BD5", "70AD47", "A9D18E", "FFC000", "ED7D31"]
    for idx, (stage_name, *_rest) in enumerate(CASCADE_STAGES):
        sheets.append((stage_name, stage_dfs[stage_name], stage_colors[idx % len(stage_colors)], False))
    sheets.append(("99_가격이상_검증대기", anomaly_df, "C00000", False))

    write_styled_excel(main_path, sheets)
    paths = [main_path]

    if EXPORT_SEPARATE_FILES:
        for stage_name, *_rest in CASCADE_STAGES:
            sep_path = Path(f"onbid_{stage_name}_{date_str}.xlsx")
            write_styled_excel(sep_path, [(stage_name, stage_dfs[stage_name], "2E75B6", False)])
            paths.append(sep_path)

    return paths


def render_html_table(df: pd.DataFrame, columns: list[str], link_cols: bool = False) -> str:
    th_style = "background:#1F4E78;color:#fff;padding:6px;white-space:nowrap;"
    headers = "".join(f"<th style='{th_style}'>{html.escape(col)}</th>" for col in columns)

    if df.empty:
        return (
            f"<table border='1' cellspacing='0' cellpadding='0' style='border-collapse:collapse;font-size:12px;'>"
            f"<thead><tr>{headers}</tr></thead>"
            f"<tbody><tr><td colspan='{len(columns)}' style='padding:8px;text-align:center;'>해당 건수 없음</td></tr></tbody>"
            f"</table>"
        )

    int_cols = {
        "최저입찰가(원)", "가정실행상한(원)", "월세(원)", "감정가(원)", "보증금(원)",
        "우선순위점수", "전체건수", "정상가격건수", "가격이상건수", "1군_PASS",
        "2군_CHECK_LOW", "3군_CHECK_HIGH", "4군_비압류", "1순위_즉시검토",
        "2순위_원문확인", "명세서실측임대료",
    }
    rows_html = []
    for _, row in df.iterrows():
        cells = []
        for col in columns:
            val = row.get(col, "")
            if link_cols and col == "온비드링크":
                url = str(val or "").strip()
                if is_valid_http_url(url):
                    cell = (
                        f"<td style='padding:5px;text-align:center;white-space:nowrap;'>"
                        f"<a href='{html.escape(url, quote=True)}' target='_blank'>온비드 열기</a></td>"
                    )
                else:
                    cell = "<td style='padding:5px;text-align:center;'>-</td>"
            elif link_cols and col == "감정평가서URL":
                url = str(val or "").strip()
                if is_valid_http_url(url):
                    cell = (
                        f"<td style='padding:5px;text-align:center;white-space:nowrap;'>"
                        f"<a href='{html.escape(url, quote=True)}' target='_blank'>감정평가서</a></td>"
                    )
                else:
                    cell = "<td style='padding:5px;text-align:center;'>-</td>"
            elif col in int_cols:
                cell = f"<td style='padding:5px;text-align:right;white-space:nowrap;'>{int(val):,}</td>"
            elif col == "추정연수익률(%)":
                cell = f"<td style='padding:5px;text-align:right;white-space:nowrap;'>{float(val):.2f}</td>"
            elif col == "할인율(%)":
                cell = f"<td style='padding:5px;text-align:right;white-space:nowrap;'>{float(val):.1f}</td>"
            else:
                cell = f"<td style='padding:5px;'>{html.escape(str(val))}</td>"
            cells.append(cell)
        rows_html.append(f"<tr>{''.join(cells)}</tr>")

    return (
        "<table border='1' cellspacing='0' cellpadding='0' style='border-collapse:collapse;font-size:12px;'>"
        f"<thead><tr>{headers}</tr></thead><tbody>{''.join(rows_html)}</tbody></table>"
    )


def send_email(
    df_all: pd.DataFrame,
    summary_df: pd.DataFrame,
    top_df: pd.DataFrame,
    anomaly_df: pd.DataFrame,
    xlsx_paths: list[Path],
    date_label: str,
) -> None:
    if not (SMTP_USER and SMTP_PASS and MAIL_TO):
        log("[안내] Gmail Secret 미설정으로 메일 발송은 건너뛰고 엑셀 파일만 저장합니다.")
        return

    normal_cnt = int((df_all["가격상태"] == "정상").sum())
    anom_cnt = int(len(anomaly_df))
    top_cnt = int(len(top_df))

    msg = EmailMessage()
    msg["Subject"] = (
        f"[온비드 5단계 여과 · {date_label}] 전체 {len(df_all)}건 "
        f"(우선TOP {top_cnt}건 / 가격검증 {anom_cnt}건)"
    )
    msg["From"] = SMTP_USER
    msg["To"] = MAIL_TO

    plain_lines = [
        f"온비드 공매 5단계 금액별 여과 리포트 ({date_label})",
        f"- 전체 수집·분석: {len(df_all)}건 (정상가격 {normal_cnt}건 / 가격검증필요 {anom_cnt}건)",
        f"- 권리분석 완료 투자우선순위 TOP(1~2순위): {top_cnt}건",
        "",
        "[단계별 건수]",
    ]
    for _, srow in summary_df.iterrows():
        plain_lines.append(
            f"  * {srow['금액단계시트']}: 전체 {int(srow['전체건수'])}건 "
            f"(정상 {int(srow['정상가격건수'])}건 / 1군_PASS {int(srow['1군_PASS'])}건)"
        )
    plain_lines.append("")
    plain_lines.append("상세 표·하이퍼링크·단계별 시트는 첨부된 엑셀 파일을 확인하세요.")
    msg.set_content("\n".join(plain_lines))

    warn_banner = ""
    if anom_cnt > 0:
        warn_banner = (
            "<div style='background:#FCE4D6;border:1px solid #C00000;padding:8px;margin:10px 0;'>"
            f"<b>⚠ 가격 이상 검증 경고 ({anom_cnt}건):</b> 감정가의 약 10%(입찰보증금 의심) 또는 "
            "유찰 0회 과다할인 물건이 감지되어 <code>99_가격이상_검증대기</code> 시트로 격리했습니다. "
            "GitHub Actions 로그의 <code>[가격진단]</code> 줄을 확인해 주세요.</div>"
        )

    summary_html = render_html_table(summary_df, SUMMARY_COLUMNS, link_cols=False)
    top_html = render_html_table(top_df.head(EMAIL_TOP_LIMIT), EMAIL_TOP_COLUMNS, link_cols=True)
    mode_desc = "10억↓ → 7억↓ → 5억↓ → 3억↓ → 1억↓" if FILTER_MODE == "CUMULATIVE" else "구간 비중복 분리"

    html_body = f"""<html><body style='font-family:Malgun Gothic,Apple SD Gothic Neo,sans-serif;color:#222;'>
      <h3>온비드 5단계 금액별 여과 &amp; 투자우선순위 리포트 ({html.escape(date_label)})</h3>
      <p>기준: {html.escape(FILTER_MODE)} ({html.escape(mode_desc)}) · 동일공고 상한 {MAX_PER_NOTICE}건<br>
      ※ 모든 링크·수익률·실행상한은 1차 스크리닝 참고용이며, 최종 입찰 전 반드시 온비드 공매재산명세서·최신 등기부·건축물대장 원문을 대조하세요.</p>
      {warn_banner}
      <h4>1. 단계별 요약 (Funnel)</h4>
      {summary_html}
      <h4>2. 권리분석 완료 투자우선순위 TOP (최대 {EMAIL_TOP_LIMIT}건)</h4>
      {top_html}
      <p style='margin-top:14px;color:#555;font-size:12px;'>※ 전체 5단계 시트·원문 URL·권리사유는 첨부 엑셀 파일에 모두 들어 있습니다.</p>
    </body></html>"""
    msg.add_alternative(html_body, subtype="html")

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
    log(f"[완료] {MAIL_TO} 주소로 이메일 발송 성공! (첨부 {len(xlsx_paths)}개)")


def main() -> None:
    global ACTIVE_KEY_STR
    ACTIVE_KEY_STR = probe_auth_mode()

    now_kst = datetime.now(KST)
    today_kst = now_kst.date()
    date_str = now_kst.strftime("%Y%m%d")
    date_label = now_kst.strftime("%Y-%m-%d")

    seen = load_seen()
    rows = fetch_list()
    candidates = filter_candidates(rows, seen)
    log(f"[필터] 전체 {len(rows)}건 중 5단계 균형 상세조회 대상 {len(candidates)}건")

    results = []
    for idx, item in enumerate(candidates, 1):
        mng_no = str(item.get("cltrMngNo", "")).strip()
        cond_no = str(item.get("pbctCdtnNo", "")).strip()
        log(f"  ({idx}/{len(candidates)}) 상세조회: {mng_no}")
        try:
            detail = fetch_detail(mng_no, cond_no)
            analyzed = analyze_item(item, detail, today_kst)
            if analyzed:
                results.append(analyzed)
        except Exception as e:
            log(f"    [건너뜀] {mng_no}: {e}")
        time.sleep(REQUEST_INTERVAL)

    if not results:
        log("조건 충족 신규 물건 없음.")
        return

    df_all = sort_records(pd.DataFrame(results))
    summary_df, top_df, stage_dfs, anomaly_df = build_stage_frames(df_all)
    xlsx_paths = export_reports(summary_df, top_df, stage_dfs, anomaly_df, date_str)
    log(
        f"[저장] {xlsx_paths[0]} "
        f"(전체 {len(df_all)}건 / TOP {len(top_df)}건 / 가격검증 {len(anomaly_df)}건)"
    )

    send_email(df_all, summary_df, top_df, anomaly_df, xlsx_paths, date_label)

    # 컬럼 직접 참조 방식으로 안전 갱신 (추가 유찰로 더 낮아진 가격일 때 갱신)
    for mng_no, min_bid in zip(df_all["관리번호"], df_all["최저입찰가(원)"]):
        key = str(mng_no).strip()
        if key and pd.notna(min_bid):
            new_bid = int(float(min_bid))
            prev_bid = seen.get(key)
            if prev_bid is None or new_bid < prev_bid:
                seen[key] = new_bid
    save_seen(seen)


if __name__ == "__main__":
    main()
