# 데이터 스키마

인코딩은 UTF-8(BOM 허용), 날짜는 `YYYY-MM-DD`, 수치는 % 단위 소수(예: `2.1`).

## data/outlook_master.csv (append-only)

| 열 | 필수 | 값 / 설명 |
|---|---|---|
| record_id | O | `{기관코드}-{발표일}-{목표연도}-{기간코드}` 예: `BOK-2025-11-27-2026-Y` |
| institution | O | 한국은행, KDI, SERI, IMF, OECD, 세계은행, ADB, 현대경제연구원 … |
| inst_group | O | `핵심` / `보조` |
| report_name | O | 예: 경제전망보고서(2025.11), WEO October 2025 |
| release_type | O | `정기` / `수정` / `중간` / `Article IV` |
| release_date | O | 기관 공식 발표일 |
| target_year | O | 정수 (2024, 2025 …) |
| period | O | `연간` / `상반기` / `하반기` |
| basis | O | `전년대비`(연간) / `전년동기대비`(반기) |
| value | 확정 시 O | 실질 GDP 성장률 % |
| source_url | 확정 시 O | 원문 또는 보도자료 URL |
| source_page | - | PDF 페이지·표 번호 |
| evidence_quote | 확정 시 O | 수치가 나온 문장·표 제목 (짧게) |
| grade | 확정 시 O | `A` 원문 / `B` 공식 보도자료 / `C` 언론만 |
| status | O | `확정` / `미확인` / `해당없음` |
| supersedes | - | 정정 시 대체하는 record_id |
| drivers | - | 기관이 밝힌 상·하향 요인 (귀속 표현으로 요약) |
| collected_at | O | 수집일 |
| note | - | 수집·검증 메모 |

규칙
- `수정폭(revision_pp)`, `직전값(prev_value)`은 저장하지 않고 스크립트가 계산한다.
- 정정: 기존 행은 그대로 두고 새 행에 `supersedes`를 채운다. 스크립트는 대체된 행을 계산에서 뺀다.
- `해당없음` 행은 `value` 비우고 `source_url`(해당없음 근거)과 `note`를 채운다.

## data/actuals.csv

| 열 | 설명 |
|---|---|
| target_year | 연도 |
| period | `연간` / `상반기` / `하반기` |
| value | 실질 GDP 성장률 % |
| estimate_type | `속보` / `잠정` / `확정` |
| release_date | 발표일 |
| source_url | 출처 |

같은 연도·기간에 여러 행이 있으면 스크립트는 **가장 최근 발표**를 실적으로 쓴다.
