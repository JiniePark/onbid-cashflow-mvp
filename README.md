# onbid-cashflow-mvp (v2.0)

차세대 온비드(15157207·15157247) 및 건축HUB 건축물대장(15134735) 기반 주간 현금흐름 공매 스크리닝 파이프라인입니다.

## 실행 구조
- 스케줄: 매주 일요일 08:00 KST (`0 23 * * 6`) + GitHub Actions `workflow_dispatch` 수동 실행
- 필수 Secrets: `DATA_GO_KR_KEY`, `SMTP_USER`, `SMTP_PASS`, `MAIL_TO`
- 선택 Secrets: `RONE_API_KEY`, `VWORLD_API_KEY`

## 산출물
- `onbid_v2_YYYYMMDD.xlsx` (9개 시트)
- HTML + 평문 단일 출처 요약 이메일
- `seen_ids.json` 자동 갱신 (추가 유찰·최저가 하락 시에만 재알림)
