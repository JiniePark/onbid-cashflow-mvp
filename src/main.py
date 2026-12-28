# src/main.py
# 온비드 v2.0 파이프라인 오케스트레이션
# - DATA_GO_KR_KEY 환경변수 검증 및 OnbidClient(service_key) 전달
# - fetch_list(prpt_div_cd=..., pvct_trgt_yn=..., max_pages=...) 필수 인자 완전 대응
# - 선분류 후 쿼터 배정 (상세조회 전 동일 공고 2건 상한 선적용)
# - classifier.py / reporter.py / valuation.py 버킷 키·컬럼명 단일화
# - 정상 발송 물건만 seen_ids.json 갱신 (이상치/보류 건 영구 누락 방지)

from __future__ import annotations

import json
import os
import sys
import traceback
from datetime import datetime, timedelta, timezone
from pathlib import Path
from typing import Any, Dict, List

import yaml

# src/ 내부 모듈 임포트 (루트에서 python onbid_mvp.py 실행 시 경로 보장)
ROOT_DIR = Path(__file__).resolve().parent.parent
if str(ROOT_DIR) not in sys.path:
    sys.path.insert(0, str(ROOT_DIR))
SRC_DIR = Path(__file__).resolve().parent
if str(SRC_DIR) not in sys.path:
    sys.path.insert(0, str(SRC_DIR))

from classifier import apply_per_notice_cap, classify_item  # noqa: E402
from onbid_client import OnbidClient  # noqa: E402
from reporter import (  # noqa: E402
    build_email_html,
    export_excel_report,
    send_briefing_email,
)
from valuation import evaluate_item  # noqa: E402

KST = timezone(timedelta(hours=9))
SEEN_FILE = ROOT_DIR / "seen_ids.json"
CONFIG_FILE = ROOT_DIR / "config.yaml"

ALL_BUCKETS = [
    "01_1차권역_유찰2~4회",
    "02_2차권역_유찰2~4회",
    "03_비압류_신탁_별도트랙",
    "04_위반건축물_원상복구검토",
    "05_특수권리_지료검토",
    "06_관찰군_0~1회_5회+",
    "99_가격일정_이상검증",
]


def load_config() -> Dict[str, Any]:
    if CONFIG_FILE.exists():
        with open(CONFIG_FILE, "r", encoding="utf-8") as f:
            return yaml.safe_load(f) or {}
    return {}


def load_seen_ids() -> Dict[str, Any]:
    if not SEEN_FILE.exists():
        return {}
    try:
        data = json.loads(SEEN_FILE.read_text(encoding="utf-8"))
        # 구버전(list) 호환 처리
        if isinstance(data, list):
            return {str(k): {"last_min_bid": 0, "last_usbd_nft": -1} for k in data}
        return data if isinstance(data, dict) else {}
    except Exception:
        return {}


def save_seen_ids(seen: Dict[str, Any]) -> None:
    SEEN_FILE.write_text(
        json.dumps(seen, ensure_ascii=False, indent=2),
        encoding="utf-8",
    )


def should_process(item: Dict[str, Any], seen: Dict[str, Any]) -> bool:
    """신규 물건이거나, 이전 대비 추가 유찰·최저가 하락이 발생한 경우에만 재처리"""
    cltr_no = str(
        item.get("cltrMngNo") or item.get("CLTR_MNMT_NO") or item.get("onbidCltrno") or ""
    ).strip()
    if not cltr_no:
        return False
    prev = seen.get(cltr_no)
    if not prev:
        return True

    try:
        curr_bid = int(
            float(
                str(item.get("lowstBidPrcIndctCont") or item.get("MIN_BID_PRC") or 0).replace(
                    ",", ""
                )
            )
        )
    except ValueError:
        curr_bid = 0
    try:
        curr_usbd = int(float(str(item.get("usbdNft") or item.get("USBD_NFT") or 0)))
    except ValueError:
        curr_usbd = 0

    prev_bid = int(prev.get("last_min_bid", 0) or 0)
    prev_usbd = int(prev.get("last_usbd_nft", -1) or -1)
    return (curr_usbd > prev_usbd) or (0 < curr_bid < prev_bid)


def main() -> None:
    now_kst = datetime.now(KST)
    ts_str = now_kst.strftime("%Y-%m-%d %H:%M KST")
    date_tag = now_kst.strftime("%Y%m%d")

    cfg = load_config()
    dry_run = os.environ.get("DRY_RUN", "false").strip().lower() == "true"
    per_notice_cap = int(cfg.get("per_notice_cap", 2))
    top_n = int(cfg.get("top_n", 15))
    max_detail_calls = int(os.environ.get("MAX_DETAIL_CALLS") or cfg.get("max_detail_calls", 60))

    service_key = os.environ.get("DATA_GO_KR_KEY", "").strip()
    if not service_key:
        raise ValueError("환경변수 DATA_GO_KR_KEY가 설정되지 않았습니다.")

    smtp_user = os.environ.get("SMTP_USER", "").strip()
    smtp_pass = os.environ.get("SMTP_PASS", "").strip()
    mail_to = (os.environ.get("OVERRIDE_MAIL_TO") or os.environ.get("MAIL_TO", "")).strip()

    seen = load_seen_ids()
    client = OnbidClient(service_key)

    # 1) 목록 수집 (0007 압류 우선 + 0005 비압류 + 0013 파산)
    #    fetch_list(prpt_div_cd, pvct_trgt_yn, max_pages) 필수 인자 모두 전달
    raw_items: List[Dict[str, Any]] = []
    targets = [
        ("0007", "N", 30),
        ("0005", "N", 4),
        ("0013", "N", 2),
    ]
    for prpt_cd, pvct_yn, max_pages in targets:
        items = client.fetch_list(
            prpt_div_cd=prpt_cd,
            pvct_trgt_yn=pvct_yn,
            max_pages=max_pages,
        )
        for it in items:
            it["_prpt_div_cd"] = prpt_cd
            it["_pvct_trgt_yn"] = pvct_yn
        raw_items.extend(items)

    # 2) 선분류 (1차 버킷 풀 구성)
    pool: Dict[str, List[Dict[str, Any]]] = {k: [] for k in ALL_BUCKETS}
    for it in raw_items:
        if not should_process(it, seen):
            continue
        cls_res = classify_item(it, prpt_div_cd=str(it.get("_prpt_div_cd", "0007")))
        bucket = cls_res["bucket"]
        if bucket == "DROP":
            continue
        it["_bucket"] = bucket
        it["_reason"] = cls_res["reason"]
        it["_tier"] = cls_res["tier"]
        pool[bucket].append(it)

    pool_summary = " | ".join(f"{k[:2]}:{len(v)}" for k, v in pool.items())
    print(f"[1차분류 풀] {pool_summary}", flush=True)

    # 3) 동일 공고 2건 상한 선적용 후 상세조회 쿼터 배정 (총 max_detail_calls 이내)
    quotas = [
        ("01_1차권역_유찰2~4회", 30),
        ("02_2차권역_유찰2~4회", 15),
        ("03_비압류_신탁_별도트랙", 15),
    ]
    selected: List[Dict[str, Any]] = []
    for b_name, q in quotas:
        if len(selected) >= max_detail_calls:
            break
        capped_pool = apply_per_notice_cap(pool[b_name], cap=per_notice_cap)
        take = min(q, max_detail_calls - len(selected))
        selected.extend(capped_pool[:take])

    # 남는 쿼터는 04/05/06 순으로 보충
    if len(selected) < max_detail_calls:
        for b_name in ("04_위반건축물_원상복구검토", "05_특수권리_지료검토", "06_관찰군_0~1회_5회+"):
            remain = max_detail_calls - len(selected)
            if remain <= 0:
                break
            capped_pool = apply_per_notice_cap(pool[b_name], cap=per_notice_cap)
            selected.extend(capped_pool[:remain])

    print(
        f"[선별 완료] 상세조회·교차검증 대상 {len(selected)}/{max_detail_calls}건 (동일 공고 상한 {per_notice_cap}건)",
        flush=True,
    )

    # 4) 상세 조회 + 평가 + 최종 버킷 적재
    buckets: Dict[str, List[Dict[str, Any]]] = {k: [] for k in ALL_BUCKETS}
    for idx, it in enumerate(selected, 1):
        cltr_no = str(
            it.get("cltrMngNo") or it.get("CLTR_MNMT_NO") or it.get("onbidCltrno") or ""
        ).strip()
        cond_no = str(it.get("pbctCdtnNo") or "")
        print(f"  ({idx}/{len(selected)}) 상세 조회: {cltr_no}", flush=True)
        try:
            detail = client.fetch_detail(cltr_no, cond_no)
        except TypeError:
            # fetch_detail(cltr_no) 1인자 시그니처 호환
            try:
                detail = client.fetch_detail(cltr_no)
            except Exception as e:
                print(f"    [상세조회 건너뜀] {cltr_no}: {e}", flush=True)
                detail = {}
        except Exception as e:
            print(f"    [상세조회 건너뜀] {cltr_no}: {e}", flush=True)
            detail = {}

        row = evaluate_item(it, detail, cfg=cfg)
        row["상태"] = it.get("_reason", "정상")
        row["권역"] = it.get("_tier", "")
        buckets[it["_bucket"]].append(row)

    total_analyzed = sum(len(v) for v in buckets.values())
    xlsx_path = str(ROOT_DIR / f"onbid_v2_{date_tag}.xlsx")

    # 5) Excel 생성 (9개 시트 + 원클릭 딥링크 6종)
    _, top_df, summary_rows = export_excel_report(
        buckets=buckets,
        output_path=xlsx_path,
        top_n=top_n,
        per_notice_cap=per_notice_cap,
    )

    # 6) 이메일 발송
    if smtp_user and smtp_pass and mail_to:
        subject = f"[온비드 v2 브리핑] {ts_str} | 총 {total_analyzed}건 (주목후보 {len(top_df)}건)"
        html_body = build_email_html(
            timestamp_str=ts_str,
            total_count=total_analyzed,
            top_df=top_df,
            summary_rows=summary_rows,
        )
        send_briefing_email(
            smtp_user=smtp_user,
            smtp_pass=smtp_pass,
            mail_to=mail_to,
            subject=subject,
            html_body=html_body,
            attachment_path=xlsx_path,
        )
        print(f"[완료] 이메일 발송 성공 ({mail_to})", flush=True)

    # 7) seen_ids.json 갱신 (dry_run이 아니고, 이상검증(99) 버킷이 아닌 물건만 기록)
    if not dry_run:
        for b_name, rows in buckets.items():
            if b_name == "99_가격일정_이상검증":
                continue
            for r in rows:
                c_no = str(r.get("관리번호") or r.get("cltrMngNo") or "").strip()
                if not c_no:
                    continue
                seen[c_no] = {
                    "last_min_bid": int(r.get("최저가_원", 0) or 0),
                    "last_usbd_nft": int(r.get("유찰횟수", 0) or 0),
                    "last_seen_dt": date_tag,
                }
        save_seen_ids(seen)
        print(f"[완료] onbid_v2 실행 종료 (총 {total_analyzed}건, seen {len(seen)}건)", flush=True)
    else:
        print(f"[완료] dry_run 모드 종료 (총 {total_analyzed}건, seen_ids 미갱신)", flush=True)


if __name__ == "__main__":
    try:
        main()
    except Exception:
        traceback.print_exc()
        sys.exit(1)
