# NDT-Pro 통합 자재·비파괴검사 관리 앱 마스터 SDD v1.1

2027-01-02 기준. **한국지역난방 중앙지사(`central`) · 신인천 #1~4CC 발전설비(`sinincheon`) · 중소업체 건별/일식(`smb_general`)** 3개 사업장 프로필을 단일 통합 앱으로 안전하게 운영·유지보수하기 위한 최상위 설계서다.

## 문서 구성 (상호 참조)

| 문서 | 대상 범위 | 위치 |
|---|---|---|
| **통합 마스터 SDD (본 문서)** | 멀티사업장 아키텍처, 프로필 경계, 공용재고 격리, 중앙지사 1~4단계 이식, 미저장·외부변경 보호·복구, 대용량 최적화, PC 환경 자가진단, 운영·검증 기준 | `home/src/site_apps/central/SDD_NDT_PRO.md` |
| **신인천 #1~4CC SDD v1.6** | 발전설비 검사일보·기성·호기별 공사실행예산서·손익·5종 출력물·미저장/외부변경 보호·복구센터·성능 최적화 상세 | [SDD_SININCHEON.md](./SDD_SININCHEON.md) |
| **중소업체 건별·일식 SDD v1.6** | 중소업체 거래처/계약·유연 기성/명세서·실행예산·대시보드·미수금·임시복구 상세 | [SDD_SMB.md](./SDD_SMB.md) |
| **중앙지사 SDD v1.1** | 한국지역난방 중앙지사 원본 운영 설계(`7f47ca7c` 최신화, 3·5·7장 기준) | [SDD_CENTRAL.md](./SDD_CENTRAL.md) ([Google Docs 원본](https://docs.google.com/document/d/1ERgldV3wZ334uacBrfYrsqpxMSHyntju/edit)) |
| **중앙지사·신인천 일일기록 유지보수 가이드** | 일일기록·저장·백업·복구·회귀 테스트 운영 체크리스트 | [central-sinincheon-maintenance.md](../../../docs/central-sinincheon-maintenance.md) |

---

## 1. 통합 프로필 아키텍처 및 전환 원칙

```mermaid
flowchart TD
    subgraph L1["1계층 · 진입 및 프로필 제어"]
        M1["multi_app_launcher.py · 원클릭 프로필 전환 (프로세스 분리 재실행)"]
        M2["site_profile.py · 식별 색상 배너 (파랑:중앙 / 청록:신인천 / 주황:중소업체)"]
        M3["env_diagnostics.py · PC 환경·패키지·경로·잠금 자가진단"]
    end

    subgraph L2["2계층 · 화면 / UI 계층 (app.py · views/ · reports/)"]
        U0["공통 화면: 재고 · 입출고(표 검색) · 일일사용량 · 조회(표 검색) · 월별집계 · 예산서(입력폼 접기) · PMI 성적서"]
        U1["중앙지사 전용: 작업/감독일보(핫태핑·일괄출력) · 기성정산(NDT) · 손익 대시보드 · 업무현황/월마감"]
        U2["신인천 전용: 발전설비 검사일보 · PowerBillingView · 호기별 퀵바(1~4CC) · 변경 비교 · 복구 센터 · 월간 현황 · Ctrl+K"]
        U3["중소업체 전용: 거래처·계약 · 경량 결과서 · 시공사별 월원가 확정 · 업무 대시보드(자동추정·미수금)"]
    end

    subgraph L3["3계층 · 계산 · 보호 · 출력 엔진 (services/)"]
        S0["공통 안전·조회 엔진: data_loader · workbook_save · workbook_lock · inventory_backup(30세대) · daily_history_query · table_search"]
        S1["중앙지사 엔진: billing_claim_history · claim_balance · monthly_report_manager · batch_reports · work_overview"]
        S2["신인천 엔진: sinincheon_save(저널·롤백) · sinincheon_refresh(외부감지·미저장보호) · recovery_history · power_billing_claims · power_daily_profit"]
        S3["중소업체 엔진: client_contract_store · smb_budget · smb_dashboard · smb_profit · smb_receivables · template_library"]
    end

    subgraph L4["4계층 · 데이터 저장소 (공용재고 공유 + 업무 완전 분리)"]
        D0["공용재고 (3개 프로필 공유): central/data/Material_Inventory.xlsx (Materials · Transactions)"]
        D1["중앙지사 업무: Material_Inventory.xlsx 내부 시트 · daily_work_history.json · Google Sheets"]
        D2["신인천 업무: sinincheon/data/Operations_Data.xlsx · power_inspection/claims · clients_contracts.json"]
        D3["중소업체 업무: smb_general/data/Operations_Data.xlsx · clients_contracts.json · monthly_costs/미수금"]
        D4["PC별 임시저장: LOCALAPPDATA/NDT-Pro/(Power 또는 SMB)/daily-draft.json"]
    end

    L1 --> L2
    L2 <--> L3
    S0 <--> D0
    S0 <--> D4
    S1 <--> D1
    S2 <--> D2
    S3 <--> D3
```

진입점은 `home/src/site_apps/central/src/multi_app_launcher.py`(`멀티사업장_실행.bat`)다. 3개 운영 프로필은 **하나의 공용재고(`Material_Inventory.xlsx`)를 공유하되, 각 사업장의 업무·정산·설정·임시저장은 완전히 분리**한다.

| 프로필 ID | 표시명 | 사업 유형 (`site_type`) | 활성 탭 | 상단/하단 식별 색상 |
|---|---|---|---|---|
| `central` | 한국지역난방 중앙지사 | `kdhc` (지역난방 지사형) | 11개 (`손익 대시보드` 포함) | 파랑 (`#1565C0` / `#E3F2FD`) |
| `sinincheon` | #1~4CC 발전설비 비파괴검사 기술용역 | `annual_contract` (연간 단가계약형) | 11개 (`거래처·계약 관리` 포함) | 청록 (`#00695C` / `#E0F2F1`) |
| `smb_general` | 중소업체 건별/일식 (공용재고) | `smb_general` (중소업체 건별/일식형) | 10개 (`비파괴검사결과서`, `거래처·계약 관리` 포함) | 주황 (`#C65102` / `#FFF3E0`) |

### 프로필 전환 및 오입력 방지 원칙
- **프로세스 분리 전환**: 상단 컬러 배너 우측의 `⇄ 프로필 전환 ▾` 또는 상단 `프로필` 메뉴에서 다른 프로필을 선택하면 확인 후 현재 창(`app.on_closing()`)을 닫고 새 프로세스(`--profile <id>`)로 재실행한다. 같은 프로세스 안에서 탭만 교체하지 않으므로 메모리·전역 환경변수·캐시 혼입이 발생하지 않는다.
- **시각 식별**: 창 상단 슬림 컬러 배너와 우측 하단 컬러 배지에 프로필별 고정 색상(`SiteProfile.theme_colors()`)을 표시해 사업장 오입력을 방지한다.
- **미사용 템플릿 숨김**: 내장 기본 템플릿 `annual_contract` 프로필은 선택창과 원클릭 전환 메뉴(`list_switchable_profiles()`)에서 숨긴다.

---

## 2. 데이터 경로 및 격리 불변 규칙

| 데이터 종류 | 중앙지사 (`central`) | 신인천 (`sinincheon`) | 중소업체 (`smb_general`) |
|---|---|---|---|
| **공용재고 (`Materials`, `Transactions`)** | `central/data/Material_Inventory.xlsx` | 공용재고 공유 | 공용재고 공유 |
| **업무 시트 (`DailyUsage`, `MonthlyUsage`, `Budget`, `Settings`)** | `Material_Inventory.xlsx` 내부 시트 | `sinincheon/data/Operations_Data.xlsx` (`PMI_SININCHEON_REPORT_DATA_DIR` 우선) | `smb_general/data/Operations_Data.xlsx` (`PMI_SMB_SHARED_DATA_DIR` / 공유 폴더 우선) |
| **거래처·계약 (`clients_contracts.json`)** | 미사용 (기준자료 관리) | `sinincheon/data/` (엄격 검증 + 백업 + 잠금) | `smb_general/data/` (엄격 검증 + 백업 + 잠금) |
| **UI 설정 (`Material_Manager_Config.json`)** | `central/src/` 또는 Documents | `profiles/sinincheon/data/` | `profiles/smb_general/data/` |
| **PC 임시저장 (`daily-draft.json`)** | 중앙지사 복구 경로 | `%LOCALAPPDATA%/NDT-Pro/Power/<env>/sinincheon/` | `%LOCALAPPDATA%/NDT-Pro/SMB/<env>/smb_general/` |
| **구글 시트 동기화 / 삭제 큐** | 활성 (`is_central` 전용) | 비활성 (차단) | 비활성 (차단) |

### 절대 지켜야 할 프로필 경계 규칙 (금지 사항)
1. **중앙지사 전용 기본값 격리**: `is_central`이 아닌 프로필(`sinincheon`, `smb_general`)에는 중앙지사 전용 외주 기본 공수(`케이엔디이/고려검사/한국기계검사소`), 연간 경비/감가상각 기본 수량, 기본 발주처 `'한국지역난방공사'`, 핫태핑 규칙, 구글 시트 동기화/삭제 큐(`queue_inventory_deletions`)를 절대 적용하지 않는다. (`not is_smb` 대신 `is_central` 기준으로 분기)
2. **공용재고 무손상 보존**: 비중앙 프로필이 저장할 때 `Materials`·`Transactions` 해시가 변하지 않았으면 `Material_Inventory.xlsx`를 열거나 교체하지 않는다. 재고까지 저장할 때도 `Material_Inventory.xlsx`의 비재고 시트(중앙지사 `DailyUsage`, `MonthlyUsage`, `Budget`, `Settings`)를 그대로 보존한다.
3. **타 사업장 코드 격리**: `home/src/site_apps/central/src/` 내부 모듈은 항상 `site_apps.central.src.<submodule>` 경로로 import하며, `kogas`·`lotte`·`gyeongin` 모듈을 import하거나 수정하지 않는다(`test_site_isolation.py`로 자동 강제).
4. **운영 데이터 Git 제외**: `Material_Inventory.xlsx`, `Operations_Data.xlsx`, `profiles/*/data/*`, 로컬 `config.json`은 Git 커밋 대상에 포함하지 않는다.

---

## 3. 중앙지사 (`central`) SDD 1~4단계 통합 범위

`origin/중앙지사-안정` (`7f47ca7c`)의 SDD 핵심 기능을 멀티사업장 구조에 손실 없이 이식했다.

1. **1단계 · 기성 정산 (`NDT`)**: 회차 저장·이력(`billing_storage`, `billing_claim_history`), 미청구 물량 비교(`claim_balance`), 동시 실행 잠금(`operation_lock`), 구간/라인 캐스케이딩(`section_line_billing_dialog`), 엑셀 내보내기(`ndt_billing_excel_exporter`).
2. **2단계 · 작업/감독일보 및 보고서**: 기준자료 관리(`reference_data`), RT 물량 계산(`rt_quantities`), 검사 실적 검증(`inspection_review`), 일보 5슬롯 백업 복원(`history_restore`), 월간·누적 진도보고서 및 검증(`monthly_report_manager`, `report_checks`), PAUT 재검·야간 집계, 사진대지(`photo_log_manager`).
3. **3단계 · 경영 대시보드 및 마감 (`is_central` 전용)**: 일일 손익 대시보드(`pnl_dashboard_service`, `views/pnl_dashboard_tab`), 손익 검토(`pnl_review`), 재고 검토(`stock_review`), 업무 현황·월 마감(`work_overview`), 보고서 일괄 출력(`batch_reports`).
4. **4단계 · 재고 자동백업·표 검색·공통 안전장치**:
   - `services/inventory_backup.py` + `views/inventory_backup.py`: `save_data_impl` 저장 전 기존 파일 스냅샷(실패 시 덮어쓰기 중단) + 저장 후 최신 스냅샷(최대 30세대 유지, 실패 시 하단 경고 표시), 하단 `자료 백업` 메뉴 및 앱 시작 시 예약·손상 복원(`startup_restore`).
   - `views/table_search.py`: 현장 일일기록 조회(`daily_search`, `이번 달`/`지난달` 버튼, 자재·장비·작업자 독립 필터) 및 입출고 관리(`trans_search`, 건수 표시, 헤더 정렬, 장비 더블클릭 상세보기).
   - 하단 상태바: 재고 경로 이상 표시기, `화면 이동` 드롭다운, `자료 백업` 메뉴, 중앙지사 전용 `업무 현황 · 월 마감` 버튼.

---

## 4. 신인천 · 중소업체 · 공통 공사실행예산서 기준

- **신인천 (`sinincheon`)**: 1~6차 SDD(`SDD_SININCHEON.md`) + **호기별(`1~4CC 전체`, `1CC`, `2CC`, `3CC`, `4CC`) 공사실행예산서 및 기성·일일 손익 연동**.
  - 저장된 사전예산이 없는 호기 선택 시 `inspection_design.json` 기준 **설계 공급가액(검사비 + 공제료)**을 사전 계약금액에 자동 채움(`1~4CC 전체 = 959,552,182원`, `1CC = 214,590,265원` 등).
  - 상단 `🏭 호기별 실적` 퀵바로 현재 기간 작업이 있는 호기와 건수·금액을 한눈에 확인하고 1클릭 전환.
  - 동일 작업일 복수 호기 투입 시 각 호기에서는 호기 기록 기준 단순 일수로 집계하고, `1~4CC 전체`에서는 중복 없이 1일로 합산.
- **중소업체 (`smb_general`)**: 1~13차(`SDD_SMB.md`) — 시공사별·작업월 실행예산, 노무비 배분 기준, `월 원가 확정(손익 연동)`, 업무 대시보드(미확정 원가 자동산출 포함 토글 및 일괄 확정), 청구·수금(미수금), 명세서·성적서 출력.
- **공통 예산서 UX**: 상단 KPI 사전/사후 전환, `🔼 입력폼 숨기기`/`🔽 입력폼 펼치기`, `🔼 하단 일일기록 펼치기`(기본 숨김)를 3개 프로필 모두에 동일 적용.
- **성적서 인쇄 표준 (PMI 기준)**: A4 세로 성적서(PMI·MT·PT·UT·PAUT)는 `report_sheet_styler.py` 기준 외곽선 박스 폭 `190 mm × 높이 240 mm`, 여백(상 `0.82` / 좌우 `0.40` / 하 `0.25 in`), 바닥글 표 하단 약 `3 mm` 정렬을 적용하며 가로형 RT는 전용 규격을 유지한다.

---

## 5. 백업 · 복구 및 PC 환경 자가진단

### 자동 백업 · 미저장 보호 · 외부 변경 감지 · 복구 절차
1. **원자적 저장과 교차 프로세스 잠금 (`workbook_save.py`, `workbook_lock.py`, `workbook_state.py`)**: `save_data_impl`은 `save_workbooks`에 위임해 공용재고 → 업무 파일 순으로 파일 잠금을 획득하고, 사전 백업(`inventory_backup.snapshot`)과 교체 직전 SHA-256 원본 검증을 수행한다. 충돌 사본만 생성된 경우는 성공으로 간주하지 않는다.
2. **미저장 데이터 유실 방지 (`sinincheon_refresh.py`, `event_controller.py`)**: 창 닫기(`X`)와 원클릭 프로필 전환 시 미저장 표 수정(`has_edits` / `_data_dirty`)과 등록 대기 작업(`inspection_batch.plans`)을 확인한다. 저장 후 종료를 선택했을 때 저장이 실패하면 종료를 중단해 입력을 보존한다.
3. **업무 파일 외부 변경 자동 감지 (`sinincheon_refresh.py`)**: 탭 전환(재고·입출고·일일입력·조회·월별·일보·기성·예산)과 창 포커스 복귀(`<FocusIn>`, 3초 쓰로틀링) 시 원본 해시 변화를 감지한다. 로컬 수정이 없으면 자동 재조회·화면 갱신을 수행하고, 미저장 수정이 있으면 자동 덮어쓰기를 멈추고 하단 상태 표시줄에 보호 알림을 띄운다.
4. **변경 비교 · 수정본 보관 · 관리자 복구 센터 (`views/sinincheon_changes.py`, `views/recovery_center.py`, `services/recovery_history.py`)**: 저장 전 표 변경 내역(최대 100건)을 비교하고, 원본을 건드리지 않은 채 `backups/pending_edits/수정본_*.xlsx`(수식 문자열 리터럴 보존)로 사본을 보관한 뒤 최신본을 다시 불러올 수 있다. 장애·복구 이력(최대 100건)과 백업 무결성 검사는 관리자 복구 센터에서 확인한다.
5. **재고·업무 파일 복구 및 임시저장**: 하단 `자료 백업 → 백업 선택 · 다음 실행 시 복원`으로 스냅샷을 예약하면 다음 실행 시 건수 확인 후 복원한다(직전 파일은 `before_restore_*.xlsx` 보존). 신인천 업무 파일은 `.sinincheon_pending.json` 저널로 중단된 저장을 재실행 시 자동 검사·복구하며, `daily-draft.json` 임시저장 복구와 `.lock` 잔여 잠금 점검을 함께 지원한다.

### 대용량 데이터 성능 최적화 기준
- **로딩 차량 동기화 (`data_loader.py`)**: 일일기록 → 입출고 차량 정보 동기화를 O(N×M) 중첩 루프에서 `(날짜, 현장, MaterialID)` 사전 기반 O(N+M) 매핑으로 전환했다(1,500×1,500행 기준 약 `3.3초 → 28ms`).
- **조회·검색·달력·메모 (`daily_history_query.py`, `sinincheon_calendar.py`, `memo_details.py`, `daily_usage_view.py`)**: `datetime64` 날짜 fast-path, 작업자+근무조 벡터화 필터, 비어 있지 않은 `DailyMemo` 우선 집계, Treeview 렌더링 루프 외부 컬럼·단가·품목명 캐시 호이스팅을 적용해 10,000행 조회 약 `11ms`, 작업자+근무조 필터 약 `33ms`, 메모 인덱스 약 `9ms` 수준을 유지한다.

### PC 환경 · 경로 자가진단 (`env_diagnostics.py`)
- **실행**: 앱 내 `프로필` 메뉴(`PC 환경 · 경로 자가진단…`) 또는 탐색기에서 `home/src/site_apps/central/PC환경_진단.bat` 더블클릭.
- **점검 항목**: Python 버전, 필수/선택 패키지(`pandas`, `numpy`, `openpyxl`, `tkcalendar`, `xlsxwriter`, `Pillow`, `PyMuPDF`), 3개 프로필의 재고/업무 파일 연결 상태, 백업 개수, 잔여 `.lock` 파일 존재 여부.

### 다중 PC (회사 PC ↔ 집 PC) 운영 수칙
- 코드 동기화 기준 브랜치는 `origin/신인천`이다.
- 한 PC에서 앱을 완전히 종료하고 **Google Drive 동기화 완료**를 확인한 뒤 다른 PC에서 실행한다. (동일 프로필·동일 파일 동시 편집 금지)
- 안정화 기간 동안 기존 독립 워크트리(`C:/Users/jjch2/Desktop/PMI`, `중앙지사-안정`)와 `central/data` 수동 백업본은 비상 보험용으로 유지한다.

---

## 6. 자동화 검증 매트릭스

수정 후 아래 스위트로 프로필 경계와 핵심 산식을 검증한다 (`PYTHONPATH=home/src;home/tests`).

| 영역 | 핵심 테스트 파일 |
|---|---|
| **사업장 격리 · 컴파일** | `test_site_isolation.py` |
| **멀티사업장 · 프로필 전환 · 자가진단** | `test_central_multi_site_profiles.py`, `test_multi_ndt_app_features.py` |
| **중앙지사 1~4단계** | `test_central_billing_*.py`, `test_central_claim_balance.py`, `test_central_operation_lock.py`, `test_central_rt_quantities.py`, `test_central_report_checks.py`, `test_central_inspection_review.py`, `test_central_pnl_dashboard.py`, `test_central_work_overview.py`, `test_central_stock_review.py`, `test_central_table_search.py`, `test_central_inventory_backup.py`, `test_central_daily_recovery.py`, `test_central_form_recovery.py` |
| **표준 회귀 통합 실행기** | `home/tests/run_central_regression.py` (`py -3.13 -B home/tests/run_central_regression.py`, 129건) |
| **신인천 #1~4CC 1~6차 · 호기별 예산 · 보호/성능** | `test_sinincheon_save.py`, `test_sinincheon_refresh.py`, `test_sinincheon_history.py`, `test_sinincheon_shortcuts.py`, `test_daily_history_query.py`, `test_central_daily_services.py`, `test_sinincheon_record_guard.py`, `test_sinincheon_resources.py`, `test_sinincheon_daily_profit.py`, `test_sinincheon_reports.py`, `test_sinincheon_workflow.py` |
| **중소업체 1~13차** | `test_smb_budget.py`, `test_smb_dashboard.py`, `test_smb_daily_recovery.py`, `test_smb_profit.py`, `test_smb_receivables.py`, `test_smb_monthly_review.py` |

자동화 테스트 통과는 산식·저장·격리 검증을 의미하며, 최종 제출 전 실제 GUI 실행과 엑셀/PDF 인쇄 미리보기 육안 확인을 병행한다.

