import time
import urllib.parse
from typing import Dict
import requests

BLD_URL = "https://apis.data.go.kr/1613000/BldRgstHubService/getBrTitleInfo"


class BldRegistryClient:
    def __init__(self, service_key: str, timeout: int = 15):
        self.raw_key = service_key.strip()
        self.service_key = urllib.parse.unquote(self.raw_key)
        self.session = requests.Session()
        self.timeout = timeout
        self._cache: Dict[str, dict] = {}

    def check_building(self, pnu: str) -> dict:
        """PNU 19자리 기준 건축물대장 표제부 조회(주용도·위반건축물 여부)"""
        if not pnu or len(pnu) < 19:
            return {"main_purps": "", "viol_yn": "", "checked": False}
        if pnu in self._cache:
            return self._cache[pnu]

        sigungu_cd = pnu[0:5]
        bjdong_cd = pnu[5:10]
        plat_gb_cd = "0" if pnu[10] == "1" else "1"
        bun = pnu[11:15]
        ji = pnu[15:19]

        params = {
            "serviceKey": self.raw_key if "%" in self.raw_key else self.service_key,
            "sigunguCd": sigungu_cd,
            "bjdongCd": bjdong_cd,
            "platGbCd": plat_gb_cd,
            "bun": bun,
            "ji": ji,
            "_type": "json",
            "numOfRows": 10,
            "pageNo": 1,
        }
        res = {"main_purps": "", "viol_yn": "", "checked": False}
        try:
            r = self.session.get(BLD_URL, params=params, timeout=self.timeout)
            if r.status_code == 200:
                items = (
                    r.json()
                    .get("response", {})
                    .get("body", {})
                    .get("items", {})
                    .get("item", [])
                )
                if isinstance(items, dict):
                    items = [items]
                if items:
                    first = items[0]
                    res = {
                        "main_purps": str(first.get("mainPurpsCdNm") or ""),
                        "viol_yn": str(first.get("vltnBldYn") or "N"),
                        "checked": True,
                    }
        except Exception:
            pass
        self._cache[pnu] = res
        time.sleep(0.05)
        return res
