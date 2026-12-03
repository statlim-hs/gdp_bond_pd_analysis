# gdp_bond_pd_analysis

한국 GDP 성장률 전망을 기관별로 모아 추이를 비교하고, 채권 부도율(PD) 추세와 엮어 인사이트 보고서를 만드는 **Claude Code 스킬**입니다.
스킬 이름은 `kr-gdp-outlook-tracker`입니다.

---

## 1. 이 스킬이 대신하는 업무

분기마다 사람이 손으로 하던 다음 작업을 수집 → 검증 → 분석 → 보고서 순서로 처리합니다.

| 기존 수작업 | 스킬이 하는 일 |
|---|---|
| 한국은행·KDI·IMF·OECD 등의 경제전망 보도자료를 하나씩 찾아 성장률 숫자를 옮겨 적기 | 2024년 1월부터 실행일까지 발표된 회차를 일정표 기준으로 빠짐없이 찾아 수집합니다. 한국 수치가 없는 기관(세계은행 등)은 근거와 함께 "해당없음"으로 기록합니다 |
| 숫자가 맞는지, 기사 날짜와 발표일이 섞이지 않았는지 확인 | 출처 등급(A 원문 / B 공식 게시물 / C 언론 2곳 이상)을 매기고 정의(실질·전년대비)를 통일합니다. ±1%p 이상 바뀐 수치는 다시 확인하고, 검증 스크립트로 형식 오류를 막습니다 |
| 엑셀에 회차별 표를 만들고 수정폭·컨센서스 계산 | 기관·목표연도별 수정폭, 분기말 컨센서스(평균·범위), 국내 vs 국제 시각차, 실적 대비 전망 오차를 자동으로 계산합니다 |
| 사내 부도율 자료와 성장률을 비교해 코멘트 작성 | 등급 전이 엑셀에서 연도별 부도율과 등급 하향/상향 비율을 계산합니다. 성장률과 같이 움직이는지, 뒤따라 움직이는지(동행·후행)를 검증해 시사점을 씁니다 |
| 보고서 작성·배포 | 차트가 들어간 **단일 HTML 보고서**(목차·다크모드·인쇄 지원, 외부 연결 불필요)와 엑셀을 만듭니다 |
| 품질 점검 | 10점 만점 채점표로 스스로 평가합니다. 9.5점 미만이면 보완을 최대 2회 하고, 남은 한계는 보고서에 그대로 적습니다 |

### 역할 구성
스킬 안에서 세 역할이 순서대로 일합니다.
- **수집가:** 발표 일정표상 있어야 할 회차를 모두 찾아 수치와 근거를 남깁니다.
- **선별가:** 정의를 맞추고, 출처 등급을 매기고, 중복·이상치를 걸러 수정폭을 계산합니다.
- **편집자:** 보고서·인사이트를 쓰고 HTML로 만듭니다.

### 대상 기관
- **핵심:** 한국은행, KDI, IMF(WEO·연례협의), OECD
- **확인만 하는 기관:** SERI, 세계은행 (한국 개별 전망이 없으면 "해당없음")
- **보조:** ADB, 국내 민간연구소

---

## 2. 이렇게 말하면 호출됩니다

Claude Code에서 아래처럼 요청하면 스킬이 실행됩니다. `/kr-gdp-outlook-tracker`로 직접 불러도 됩니다.

- "분기말 경제전망 스크랩 해줘"
- "최신 GDP 성장률 전망 반영해서 보고서 만들어줘"
- "기관별 성장률 전망 비교해줘" / "GDP 성장률 전망 추이 정리해줘"
- "전망치 수정 이력 보여줘"
- "부도율 추세와 성장률 전망으로 인사이트 요약해줘"
- "9월말 기준으로 돌려줘" (기준일 지정)

### 실행 모드
| 실행 방식 | 기준일 | 결과 폴더 |
|---|---|---|
| **직접 실행** (기본값) | 실행일까지 발표된 모든 자료 | `outputs/YYYY-MM-DD_latest/` |
| 분기말 정기 실행 (예약 작업, 기준일을 분기말로 지정한 경우) | 그 분기말 | `outputs/YYYYQn/` |

---

## 3. 설치

### 3-1. 스킬 복사
이 저장소의 `skills/kr-gdp-outlook-tracker` 폴더를 Claude Code 스킬 폴더에 복사합니다.

**특정 프로젝트에서만 쓰기 (권장)**
```powershell
git clone https://github.com/statlim-hs/gdp_bond_pd_analysis.git
New-Item -ItemType Directory -Force "<내 프로젝트>\.claude\skills"
Copy-Item -Recurse gdp_bond_pd_analysis\skills\kr-gdp-outlook-tracker "<내 프로젝트>\.claude\skills\"
```

**모든 프로젝트에서 쓰기**
```powershell
Copy-Item -Recurse gdp_bond_pd_analysis\skills\kr-gdp-outlook-tracker "$env:USERPROFILE\.claude\skills\"
```
macOS·Linux는 `~/.claude/skills/`에 복사합니다.

### 3-2. Python 패키지
스크립트에는 Python 3.8 이상과 아래 패키지가 필요합니다.
```powershell
pip install pandas matplotlib openpyxl
```
Windows Anaconda를 쓴다면 Anaconda Prompt에서 실행하세요. 환경을 활성화하지 않으면 numpy DLL 오류가 날 수 있습니다.

### 3-3. (선택) 부도율 자료
프로젝트 폴더에 채권 등급 전이 엑셀을 넣으면 부도율 분석이 자동으로 추가됩니다(예: `채권부도율_2026.xlsx`). 형식은 다음과 같습니다.
- 연도별 블록마다 헤더 행이 `[연도, AAA, AA, A, BBB, BB, B, D, sum]` 순서로 옵니다.
- 그 아래에 기초등급 AAA~B 6행이 오고, 각 칸은 연말 등급별 건수입니다.

자세한 정의는 [`references/default_rate_method.md`](skills/kr-gdp-outlook-tracker/references/default_rate_method.md)에 있습니다.

### 3-4. (선택) 분기말 자동 실행
Claude 데스크톱 앱에서 "매 분기말 다음 날 아침에 이 스킬을 분기말 정기 모드로 실행하는 예약 작업 만들어줘"라고 요청하면 됩니다(예: cron `0 9 1 1,4,7,10 *`).

---

## 4. 결과물

### 폴더 구성
```
data/
  outlook_master.csv        # 누적 전망 데이터 (기관·발표일·목표연도·값·출처URL·근거인용·등급), 추가만 하고 수정하지 않음
  actuals.csv               # 한국은행 실적(속보·잠정)
  gdp_actual_worldbank.json # 장기 GDP 실적 (부도율 분석용)
  changelog.md              # 실행 이력
outputs/2026Q3/ 또는 outputs/2026-12-03_latest/
  report_*.html             # ★ 최종 보고서 (차트 내장 단일 파일)
  report_*.md, insight_*.md, scorecard_*.md   # HTML 원고
  outlook_tracker_*.xlsx    # 시트: master_raw, revisions, vintage_matrix, quarter_snapshots, error_vs_actual, coverage …
  chart_target_YYYY.png     # 목표연도별 발표 회차 추이
  chart_default_vs_gdp.png  # 부도율 vs GDP (부도율 자료가 있을 때)
  default_rate_*.csv        # 연도별·기간별 부도율, 동행·후행 검증표
```

### HTML 보고서 구성
**GDP 전망 보고서** (`templates/report_template.md`)
1. 3줄 요약: 새 발표, 최신 컨센서스, 가장 큰 수정
2. 직전 분기 대비 변경점
3. 목표연도별 빈티지 추이 (차트 + 최초→최신 누적 수정폭)
4. 분기말 컨센서스 스냅샷
5. 국내 vs 국제 기관 시각차
6. 반기 전년동기대비 전망
7. 실적 대비 전망 오차
8. 수집 현황 (확정·미확인·해당없음, 출처 등급 비율)
9. 출처

**부도율 인사이트** (`templates/insight_template.md`)
- 핵심 인사이트
- 최신 전망표
- 부도율 기간 비교
- 동행·후행 검증
- 향후 1~2년 시사점
- 한계

**채점표:** 7개 항목 10점 만점과 감점 사유

### 예시
- 예시 HTML 보고서(2026년 3분기말 기준): [`examples/report_2026Q3.html`](examples/report_2026Q3.html). 내려받아 브라우저로 열면 됩니다.
- 목표연도별 전망 추이 차트 예시:

  ![2026년 전망 추이](examples/images/chart_target_2026.png)

  ![2025년 전망 추이](examples/images/chart_target_2025.png)

> 예시는 공개된 기관 전망만으로 만든 것입니다. 부도율 분석 예시는 원자료가 사내 데이터라 포함하지 않았습니다.

---

## 5. 저장소 구성
```
skills/kr-gdp-outlook-tracker/
  SKILL.md                       # 본문: Context · Role · Rubric · Workflow · Tools · Guardrail
  scripts/build_tracker.py       # 검증·수정폭·컨센서스·엑셀·차트
  scripts/default_rate_analysis.py  # 등급전이 → 부도율·동행/후행 검증·차트
  scripts/build_html_report.py   # md 원고 → 차트 내장 단일 HTML
  references/institutions.md     # 기관별 발표 일정·수집 경로
  references/data_schema.md      # CSV 스키마
  references/default_rate_method.md # 부도율 분석 방법·판정 기준
  templates/report_template.md, templates/insight_template.md
examples/                        # 공개 데이터 기반 예시 결과물
```

---

## 6. 유의사항
- 기관 전망을 정리·비교하는 도구입니다. **투자 권유나 자체 성장률 전망이 아닙니다.** 컨센서스는 기관 전망의 단순 평균입니다.
- 성장률과 부도율의 상관·회귀는 관계의 방향을 확인하는 용도입니다. 설명력이 낮으면(R² 0.3 미만) 부도율 수치를 예측하지 않습니다.
- "유통 주의" 같은 사내 자료와 그 내용을 담은 보고서는 외부에 게시하지 않도록 스킬 규칙에 넣어 두었습니다.
- 확인하지 못한 수치는 지어내지 않고 "미확인"으로 남깁니다.

## License
[MIT](LICENSE)
