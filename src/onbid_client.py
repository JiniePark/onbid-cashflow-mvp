import time
import urllib.parse
from typing import Dict, List, Optional, Tuple
import requests

LIST_URL = "https://apis.data.go.kr/B010003/OnbidRlstListSrvc2/getRlstCltrList2"
DETAIL_URL = "https://apis.data.go.kr/B010003/OnbidRlstDtlSrvc2/getRlstDtlInf2"


class OnbidClient:
    def __init__(self, service_key: str, timeout: int = 20, max_retries: int = 4):
        self.raw_key = service_key.strip()
        self.enc_key = self.raw_key if "%" in self.raw_key else urllib.parse.quote(self.raw_key, safe="")
        self.timeout = timeout
        self.max_retries = max_retries
        self.session = requests.Session()
        self.session.headers.update({"User-Agent": "onbid-cashflow-mvp/2.0"})

    def _build_url(self, base_url: str, params: dict) -> str:
        # serviceKey 이중 인코딩 방지: 나머지 파라미터만 urlencode 후 직접 결합
        qs = urllib.parse.urlencode(params)
        return f"{base_url}?serviceKey={self.enc_key}&{qs}"

    def _parse_response(self, data: dict) -> Tuple[str, str, List[dict], int]:
        root = data.get("response", data) if isinstance(data, dict) else {}
        header = root.get("header") or data.get("result") or root
        body = root.get("body") or {}
        code = str(header.get("resultCode", header.get("code", ""))).strip()
        msg = str(header.get("resultMsg", header.get("msg", ""))).strip()
        total = int(body.get("totalCount") or 0)

        items_obj = body.get("items") or {}
        if isinstance(items_obj, dict):
            item = items_obj.get("item") or []
        elif isinstance(items_obj, list):
            item = items_obj
        else:
            item = []
        if isinstance(item, dict):
            item = [item]
        return code, msg, item, total

    def _request_json(self, base_url: str, params: dict) -> Tuple[str, str, List[dict], int]:
        url = self._build_url(base_url, params)
        last_err = ""
        for attempt in range(1, self.max_retries + 1):
            try:
                resp = self.session.get(url, timeout=self.timeout)
                if resp.status_code in (401, 403):
                    preview = (
                        resp.text[:200]
                        .replace("\n", " ")
                        .replace(self.enc_key, "***")
                        .replace(self.raw_key, "***")
                    )
                    print(f"[인증오류] HTTP {resp.status_code} (재시도 중단): {preview}")
                    return "ERR", f"HTTP {resp.status_code}", [], 0
                resp.raise_for_status()
                return self._parse_response(resp.json())
            except Exception as exc:
                last_err = f"{type(exc).__name__}: {exc}"
                if attempt < self.max_retries:
                    time.sleep(2 ** (attempt - 1))
        print(f"[경고] 온비드 API 재시도 초과: {last_err}")
        return "ERR", last_err, [], 0

    def fetch_list(
        self, prpt_div_cd: str, pvct_trgt_yn: str, max_pages: int = 1, max_appraisal: int = 500000000
    ) -> List[dict]:
        rows: List[dict] = []
        for page in range(1, max_pages + 1):
            params = {
                "pageNo": page,
                "numOfRows": 100,
                "resultType": "json",
                "prptDivCd": prpt_div_cd,
                "pvctTrgtYn": pvct_trgt_yn,
                "dspsMthodCd": "0001",
                "alcYn": "N",
                "lowstBidPrcEnd": max_appraisal,
            }
            code, msg, items, total = self._request_json(LIST_URL, params)
            print(f"[목록] prpt={prpt_div_cd} pvct={pvct_trgt_yn} page={page} -> {len(items)}건 (전체 {total}건, code={code})")
            if code in ("03", "NODATA_ERROR", "ERR") or not items:
                break
            rows.extend(items)
            if len(rows) >= total:
                break
            time.sleep(0.15)
        return rows

    def fetch_detail(self, cltr_mng_no: str, pbct_cdtn_no: Optional[str] = None) -> Dict:
        params = {
            "pageNo": 1,
            "numOfRows": 10,
            "resultType": "json",
            "cltrMngNo": cltr_mng_no,
        }
        if pbct_cdtn_no:
            params["pbctCdtnNo"] = pbct_cdtn_no
        code, _, items, _ = self._request_json(DETAIL_URL, params)
        if code == "00" and items:
            return items[0]
        return {}
