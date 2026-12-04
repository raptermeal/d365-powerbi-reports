# D365 리포트 포털 (코드 기반 Power BI / PBIP)

`D365 Report Description Management.xlsx`(리포트 사양서)를 읽어서 **홈 화면 · 리포트 50개 · 필터 · 표 · 샘플 데이터 · 모델**을 전부 자동 생성한다.
엑셀을 고치면 한 번 재실행으로 반영. 생성물은 모두 텍스트 파일(TMDL/PBIR/CSV)이라 git으로 관리 가능.

## 실행
```powershell
python scripts/build_all.py   # 엑셀 -> spec -> 샘플 데이터 -> 모델 -> 리포트
python scripts/validate.py    # 생성물 검증
```
클론 직후(엑셀 사양서는 레포에 없음): `python scripts/build_model.py`만 실행 → `DataFolder`가 이 폴더의 `data\` 경로로 채워짐.

그다음 Power BI Desktop에서 `SalesDashboard.pbip`을 열고 **새로 고침**.
(열려 있던 Desktop 창은 저장하지 말고 닫은 뒤 다시 열 것 — 저장하면 생성물을 덮어씀)

| 단계 | 스크립트 | 결과 |
|---|---|---|
| 1 | `extract_spec.py` | `spec/reports.json` — 카테고리, 리포트, Purpose, Filter, Result 컬럼(타입 추론), 샘플행 |
| 2 | `make_sample_data.py` | `data/*.csv` + `spec/catalog.json` |
| 3 | `build_model.py` | `SalesDashboard.SemanticModel/definition/` (tables, relationships, model) |
| 4 | `build_report.py` | `SalesDashboard.Report/definition/` (pages, visuals, bookmarks) |
| 5 | `build_paginated.py` | `paginated/*.rdl` (엑셀 다운로드용 Paginated Report) |
| - | `spec_rules.py` | 엑셀 Filter 필드 → 화면 필터/관계 규칙 (3·4단계 공용) |

## 화면
- **Home**: 엑셀 카테고리(A Inventory … M Report Calculator)별 카드, 카드 안 리포트 버튼 클릭 → 이동. 세로로 길어서 화면 폭 맞춤 + 스크롤
- **리포트 페이지(50개)**: 맨 위 리포트 이름 바 = 왼쪽 `카테고리 › 코드 리포트명`, 오른쪽 `[Search] [Export] [Home]` (Home = 리포트 목록 화면으로 이동)
  - `Export` 팝업: 형식 선택 Excel / CSV / PDF / Word / PowerPoint (현재 필터값, 전체 컬럼). 형식 목록은 `config/powerbi.json`의 `formats`
  - 상단 `Search` → **필터 팝업**: 엑셀 Filter 필드를 2열 × 최대 4행, 모든 칸 같은 높이(이름 위 + 선택창 아래), 드롭다운은 다중 선택.
    팝업 하단 왼쪽 `[Columns]`, 오른쪽 `[Search] [Reset]` — Search = 확인 및 조회(팝업 닫고 표 표시), Reset = 모든 필터·컬럼 선택 해제 → 기본 조회기간
  - `Columns` 팝업: 결과 컬럼 체크박스 목록 (필드 매개 변수 `cols_<code>`). 체크한 컬럼만 표에 표시, 아무것도 안 고르면 전체. `Done` = 필터 팝업으로 복귀
  - **조회는 Search를 눌러야 실행**: 처음엔 결과 표가 숨겨져 있어 쿼리가 돌지 않음. 팝업이 열려 있는 동안에도 표를 숨겨서
    필터를 바꾸는 중엔 조회 안 함. ✕로 닫으면 안내 화면으로
  - 결과 표: 상단 바 아래 전체 폭, 엑셀 Result 컬럼 순서/이름 그대로.
  - 기간 필터(From/To)는 필터 팝업 첫 줄 **Period**(프리셋 드롭다운) + **Date range**(시작일 ~ 종료일).
    기본 프리셋 `This month (to yesterday)` = **당월 1일 ~ 전일**. 프리셋 날짜는 새로 고침 때 `TODAY()`로 다시 계산되어 매일 자동으로 맞춰짐.
    다른 기간: Yesterday / Last 7 days / Last month / This year (to yesterday) / All dates (to yesterday).
    **Date range는 Period 옆 [Custom] 버튼을 눌러야 나타나고 적용됨** (그 전엔 꺼져 있음 — 프리셋과 겹쳐 의미 없는 조합 방지).
    [Presets]로 돌아가면 Date range는 해제되고 프리셋은 기본값으로 복귀
    다음 달에 다시 생성하지 않으면 칸에는 예전 기간이 보이지만, 저장된 값 그대로면 실제 조회는 오늘 기준 당월 1일 ~ 전일로 계산
- 결과 컬럼이 엑셀에 아직 없는 리포트(AR10, AP05, AP06, RC01)는 "Specification pending" 안내
- 화면 노출 글자는 영문. 엑셀의 베트남어 컬럼명은 `extract_spec.py`의 `HEADER_EN`에서 영문 매핑

### 필터 변환 규칙 (`spec_rules.py`)
| 엑셀 Filter | 화면 |
|---|---|
| From/To … Date | Period 프리셋 + Date range (첫 번째), 두 번째는 해당 날짜 컬럼 Between |
| Balance Date, As on | 기준일 Before |
| Month, Year | dim_date 드롭다운 |
| Legal/Company, Site, Warehouse, Item Group, Item, Customer(Group), Vendor(Group) | 공용 차원 드롭다운 |
| 그 외 | 결과 컬럼에 같은 이름이 있으면 그 컬럼 드롭다운 |
| Report Template, Summary, Group by, Aging Period 등 옵션성 항목 | 제외 |

필터는 최대 8칸. 넘는 필터는 뒤에서부터 제외 (AR06, GL02 등). 제외 목록은 `spec_rules.plan_filters()`의 `skipped`로 확인.

## 데이터 / 모델 (스타 스키마)
- **공용 차원**: `dim_legal_entity`, `dim_site`, `dim_warehouse`, `dim_item`, `dim_customer`, `dim_vendor`, `dim_date`
- **사실 테이블**: 리포트 1개 = 1개 (`fact_ar01_so_summary` 등). 모든 관계는 fact → dim 다:1 단방향
- **사실 테이블엔 차원 키만 저장**. 차원 속성(품목명, 단위, 품목그룹, 거래처명, 공급사명 등)은 사실 테이블에 없고
  표/엑셀 다운로드/필터에서 관계로 차원 테이블 컬럼을 사용 (`catalog.json`의 `from_dim`, `spec_rules.column_ref`)
- 필터나 차원 속성에 필요한데 엑셀 결과 컬럼에 없는 키(legal, item_number, posting_date 등)는 **기술 컬럼**으로 추가 (표에는 안 보임)
- 샘플 데이터: 2017-01-01 ~ 2026-11-28, 거래 리포트 약 3,800~6,500행 (월 30~55행), 마스터 리포트 60~120행, seed 고정. 값은 영문 합성 (엑셀 샘플의 번호 패턴/상태값은 재사용)
- 조회기간: `period_preset`(계산 테이블: 프리셋별 날짜, `dim_date`와 양방향 관계) → `dim_date` → 각 사실 테이블 기준 날짜 관계로 바로 필터.
  행 단위 측정값 필터 없음 (필요한 기간 행만 읽음). 프리셋 목록은 `spec_rules.PERIOD_PRESETS`
- 성능 설정: 자동 날짜/시간 끔(`__PBI_TimeIntelligenceEnabled = 0`), 사실 테이블 표시용 컬럼은 `isAvailableInMdx: false`
- 모든 테이블은 `fnGetTable("<entity>")`로 로드 (`expressions.tmdl`). **Databricks 전환 시 이 함수만 교체**

## Export (엑셀 다운로드) 설정 — Paginated Report
`paginated/<코드> <이름>.rdl`이 리포트마다 생성됨 (DAX로 시맨틱 모델 조회, 매개변수 = 화면 필터, 컬럼 = 전체).
**Power BI Desktop에서는 동작하지 않음** (Paginated Report는 Power BI 서비스에서만 실행). 설정 전엔 Export 팝업의 형식 버튼이 비활성 + 안내 문구,
설정 후엔 각 버튼이 **현재 필터값으로 해당 형식 파일을 바로 다운로드**하는 URL 버튼이 됨.

1. `SalesDashboard.pbip`를 Power BI 서비스 작업 공간에 게시
2. RDL 하나를 Power BI Report Builder로 열기 → 데이터 원본을 게시한 시맨틱 모델로 다시 연결 → 저장한 RDL의 `ConnectString` 값을
   `config/powerbi.json`의 `dataset_connect_string`에 복사 → `python scripts/build_all.py` (46개 RDL에 일괄 반영)
3. `paginated/*.rdl`을 같은 작업 공간에 업로드 (Pro 이상)
4. 각 보고서 URL의 ID(`.../rdlreports/<ID>`)를 `report_ids`에 `"AR01": "<ID>"` 형태로 입력, `report_url_base`의 `me`를 작업 공간 ID로 변경
5. `python scripts/build_all.py` → 다시 게시. 해당 리포트의 Export 팝업 버튼이 다운로드로 바뀜

## 스타일
`scripts/build_report.py` 상단 토큰: `COLOR`, `FONT`(글자 4단계: title 14 · body 13 · label 11 · data 10), `LAYOUT`, `STYLE`(역할별 글자 스타일: title, breadcrumb, body, note, label, data_note).
참고: MS 샘플 Corporate Spend (연회색 배경 + 흰 라운드 패널, Solar 팔레트, Segoe UI)

## 에이전트 스킬
`.agents/skills/`에 설치된 스킬(`find-skills`, `tmdl`)은 `skills-lock.json`에 고정됨.
클론 후 `.claude/skills/` 링크는 `npx skills experimental_install`로 복원 (`.gitignore`에서 제외됨).
