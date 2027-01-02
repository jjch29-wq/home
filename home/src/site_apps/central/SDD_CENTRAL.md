# 한국지역난방공사 중앙지사 현장 관리 시스템 — SDD (Software Design Document)

- **문서 버전**: v1.1 (기준 브랜치 `중앙지사-안정` / 커밋 `7f47ca7c`, 2027-01-02 · 통합 앱 기준: [통합 마스터 SDD](./SDD_NDT_PRO.md))
- **적용 대상**: 한국지역난방공사 중앙지사 열수송관 비파괴검사용역 자재·작업일보·기성·손익·보고서 통합 관리 앱
- **문서 용도**:
  1. 사내 보고 · 발주처 기술제안서 및 착공 서류 첨부용 시스템 개요서
  2. 한국저작권위원회 프로그램 등록 · 지식재산권 검토용 기초 명세서
  3. 타 지사·신규 단가계약 현장 수평 전개(복제·커스터마이징) 표준 템플릿
  4. 담당자 인수인계 및 AI 협업(Spec-Driven Development) 유지보수 기준서

---

## 1. 시스템 개요 및 설계 원칙

### 1.1 시스템 목적
현장 비파괴검사(PAUT · RT · MT · PT · PMI) 용역에서 분산 관리되던 **자재/소모품 재고, 일일 현장 기록, 작업·감독일보, 기성 정산, 공사실행예산(사전/사후), 일일 손익, 발주처 제출 보고서**를 단일 데스크톱 앱에서 일관된 데이터로 통합 처리한다.

### 1.2 핵심 설계 원칙
1. **사업장 완전 격리 (Site Isolation)**: 중앙지사(`home/src/site_apps/central/`)는 타 사업장(`kogas`, `lotte`, `gyeongin` 등)과 코드·설정·데이터 경로를 일절 공유하지 않으며, 모든 내부 import는 `site_apps.central.src.*`로 한정한다.
2. **원본 데이터 무손실 우선 (Safety First)**: 저장 전 자동 스냅샷, 변경 충돌 감지, 비정상 종료 시 입력 복구, 기존 출력 파일 덮어쓰기 금지를 기본 동작으로 강제한다.
3. **계산·화면·출력 계층 분리**: 비즈니스 로직(`services/`), UI/대화상자(`views/`), 이벤트 조율(`controllers/`), 자동 검증(`home/tests/test_central_*.py`)을 분리해 신규 기능 추가 시 기존 기능 회귀를 차단한다.
4. **기준자료 외부화**: 단가·계약 예상물량·용접사 명단·계약 기본 정보는 코드 하드코딩 대신 외부 JSON(`central_reference_data.json`) 및 엑셀 불러오기로 관리해 타 현장 적용 비용을 최소화한다.

---

## 2. 전체 시스템 아키텍처

```mermaid
flowchart TD
    subgraph UI["3. 제어실 · UI 및 컨트롤러 (views/ · controllers/)"]
        U1["재고·입출고 · 일일사용량 · 월별집계"]
        U2["작업/감독일보 · 공정사진 · 기준자료 관리"]
        U3["기성 정산 · 회차 비교/미청구 대조"]
        U4["공사실행예산서(사전/사후) · 손익 대시보드"]
        U5["업무 현황/월 마감 점검 · 보고서 일괄 출력"]
        U6["비파괴검사 성적서/보고서 · PMI"]
    end

    subgraph SVC["2. 핵심 공정 · 계산/검증 엔진 (services/)"]
        S1["data_loader · inventory_backup · work_handoff"]
        S2["inspection_quantity · ot_calculator · labor_rates"]
        S3["ndt_calculator · billing_totals · claim_balance"]
        S4["pnl_dashboard_service · pnl_review"]
        S5["work_overview · report_checks · inspection_review"]
        S6["batch_reports · report_output · monthly_report_manager"]
    end

    subgraph DATA["1. 데이터 및 외부 연동 계층"]
        D1["Material_Inventory.xlsx (재고·입출고·일일·예산·단가)"]
        D2["daily_work_history.json (작업/감독일보 · 공정사진)"]
        D3["central_reference_data.json · billing_export.json"]
        D4["Google Drive 공유 폴더 · Google Sheets 모바일 동기화"]
    end

    subgraph OUT["4. 완제품 출하 · 보고서 발행"]
        O1["월간진도보고서 · 전체누적보고서 (Excel/PDF)"]
        O2["작업감독일보 (일자별 + 책갈피·연번 통합 PDF)"]
        O3["NDT 누계대장 · 주간업무보고서 · 기성청구내역서"]
        O4["실행예산서/정산서 · RT 품질보고서 · PMI 성적서"]
    end

    UI <--> SVC
    SVC <--> DATA
    SVC --> OUT
```

### 실행 진입점
| 구분 | 경로 | 역할 |
|---|---|---|
| 표준 실행기 | `home/src/site_apps/central/main.py` | 잠금 확인, 런타임 프로필 로드, 앱 실행 |
| 호환 실행기 | `home/src/한국지역난방 중앙지사.py` | 기존 배치/바로가기 호환 진입점 |
| 앱 본체 | `home/src/site_apps/central/src/app.py` | 메인 윈도우, 탭 수명주기, 공통 상태 조율 |
| 공통 테마 | `home/src/site_apps/central/src/views/desktop_theme.py` | 툴바·버튼·표 스타일 일괄 적용 |

---

## 3. 데이터 설계 및 안전·복구 구조

### 3.1 핵심 데이터 저장소
| 저장소 | 형식 | 주요 내용 | 관리 모듈 |
|---|---|---|---|
| `Material_Inventory.xlsx` | Excel (6개 시트) | `Materials`, `Transactions`, `MonthlyUsage`, `DailyUsage`, `Budget`, `Settings` | `services/data_loader.py` |
| `daily_work_history.json` | JSON (일자 키) | 일별 물량 누계, 장비·인원, `ndt_results`, 특이사항, `process_photos` | `daily_work_log_tab.py`, `data_sync.py` |
| `central_reference_data.json` | JSON | 계약 기본 정보, 규격별 예상물량, 용접사 명단 | `reference_data.py`, `contract_estimate_importer.py` |
| `billing_export.json` | JSON | 기성 정산 회차별 청구 이력, 금회 작성분 | `services/billing_storage.py`, `billing_claim_history.py` |
| `worker_roster.json` / `config.json` | JSON | 작업자 명단, 업체 목록, UI/경로 설정 | `runtime_config.py`, `tab_config_manager.py` |

### 3.2 데이터 보호 및 복구 흐름
```mermaid
flowchart LR
    A["사용자 저장 요청"] --> B{"원본 해시(SHA-256) 일치?"}
    B -- "불일치(외부 변경)" --> X["저장 중단 · 최신 자료 안내"]
    B -- "일치" --> C["이전 원본 자동 스냅샷 백업"]
    C --> D["임시 파일(.tmp) 생성 · 무결성 검증"]
    D --> E["원자적 교체 (os.replace)"]
    E --> F["최신 스냅샷 기록 · 인계 PC 정보 갱신"]
```

- **다중 PC 동시 작업 보호**: `operation_lock.py`(공유 폴더 잠금 + Google Drive 일시 `WinError 183` 재시도) 및 `services/work_handoff.py`(마지막 저장 PC·작업일 표시).
- **자동 백업 및 복원**: 재고 엑셀(`services/inventory_backup.py` · `views/inventory_backup.py`) 및 작업일보 이력(`services/history_restore.py` · `views/history_restore.py`).
- **작성 중 임시 복구**: 일일사용량·예산·작업일보 입력 도중 비정상 종료 대비(`views/daily_recovery.py`, `views/form_recovery.py`, `views/form_actions.py`).
- **레거시 데이터 방어**: 공백 중복 컬럼 자동 병합(`normalize_and_coalesce_columns`), `MaterialID` 결측·중복 시 `Series.map` 안전 필터링, 빈 보조행(`공사구분`/`근무구분` 단독) 자동 정리.

---

## 4. 핵심 기능 및 모듈 명세

### 4.1 자재 재고 · 일일사용량 · 입출고 관리
- **주요 모듈**: `views/stock_management_view.py`, `views/inout_view.py`, `views/daily_usage_view.py`, `views/daily_usage_form_controller.py`, `views/monthly_usage_view.py`, `views/table_search.py`
- **핵심 규칙**:
  - `OUT` 출고 수량 음수 정규화, 소모품(필름·MT/PT 약품)과 장비 구분, 재고 하한 알림 및 30일 소모 예측.
  - 일일사용량 화면에서 현장·날짜·작업자·OT·차량·RTK 재촬영 사유를 기록하고, 거래 내역(`Transactions`) 및 모바일/구글시트(`sync_google_sheet.py`)와 동기화.

### 4.2 작업/감독일보 및 기준자료 관리
- **주요 모듈**: `daily_work_log_tab.py`, `daily_work_log_exporter.py`, `rt_quantities.py`, `views/reference_data_dialog.py`, `services/contract_estimate_importer.py`
- **핵심 규칙**:
  - PAUT(관경별 길이 4자리 소수 `0.0000`, 본검사/재검사 분리, 주·야간 구분), RT(OR/RE 매수 및 구간별 판정), MT/PT(주·야간, 핫태핑/PAD 표기) 자동 집계.
  - `산출내역서 엑셀 불러오기`로 계약 단가·예상물량을 일괄 갱신하고, 야간 단가가 주간 자재비를 덮어쓰지 않도록 분리 처리.
  - 화면 편집 시 검사방법에 맞는 스마트 열 표시(PAUT 단독 시 핵심 14열) 및 빈 행 체크박스 숨김.

### 4.3 기성 정산 및 회차 비교 · 미청구 물량 대조
- **주요 모듈**: `ndt_billing_tab.py`, `section_line_billing_dialog.py`, `services/ndt_calculator.py`, `services/billing_totals.py`, `services/billing_claim_history.py`, `services/claim_balance.py`, `views/claim_balance.py`
- **핵심 규칙**:
  - 작업일보 전체 누계에서 **전회 청구 누계**와 **금회 작성분**을 분리 비교해 **미청구 후보**와 **초과 물량**을 자동 식별(RT는 매수, PAUT/MT/PT는 미터 단위).
  - 이전 회차 이력이 비어 있는 경우 미청구로 단정하지 않고 이력 확인 경고를 표시.

### 4.4 공사실행예산서(사전/사후) 및 일일 손익 대시보드
- **주요 모듈**: `views/budget_view.py`, `services/pnl_dashboard_service.py`, `views/pnl_dashboard_tab.py`, `views/pnl_review.py`
- **핵심 규칙**:
  - 상단 요약 바에서 **`사전원가` / `사후원가` 전환 스위치**가 하단 상세 탭과 연동되며, `계약금액(매출금액) - 총실행원가 = 영업이익` 산식을 일치시켜 표시.
  - 일일 손익 대시보드에서 감독일보 기성 매출 대비 투입 노무비·재료비·경비·감가상각을 집계하고 계약 물량 초과 위험을 표시.

### 4.5 업무 현황 · 월 마감 점검 및 보고서 일괄 출력
- **주요 모듈**: `services/work_overview.py`, `views/work_overview.py`, `services/report_checks.py`, `services/batch_reports.py`, `views/batch_reports.py`, `services/report_output.py`
- **핵심 규칙**:
  - **월 마감 점검**: 조회 월 일보 누락, 전일누계 불일치, 계약 예상량 초과, 공정사진 파일 누락, 미청구 물량, 재고·입출고 이상을 백그라운드 스레드에서 일괄 점검하고 관련 화면으로 즉시 이동.
  - **월간·누적 보고서 생성 전 검토 분리**: 보고서 생성 직전 팝업은 보고서 자체의 숫자·누계·누락 오류가 있을 때만 표시하고, 재고·입출고·기성·계약 예상량 초과는 `업무 현황` 창에서만 확인하도록 분리.
  - **보고서 일괄 출력 (6종)**:
    1. `01 월간진도보고서` (조회 월)
    2. `02 전체누적보고서` (첫 기록 ~ 조회 월 말)
    3. `03 작업감독일보` (`조회 월만` 또는 `첫 기록 ~ 조회 월 말 일자별 + 통합 PDF` 선택, 월/일자 PDF 책갈피 및 전체 연번 `Page 1 of N` 자동 부여)
    4. `04 NDT 누계대장` (첫 기록 ~ 조회 월 말)
    5. `05 주간업무보고서` (작업 주별 · 월 경계 분할)
    6. `06 기성청구내역서` (미리보기 선택 회차/라인)
  - **출력 안정성 및 양식 표준**:
    - 같은 달 재출력 시 새 폴더(`YYYY년 MM월 보고서 (N)`) 생성으로 기존 파일 덮어쓰기 원천 차단.
    - 배치 중 단일 Excel COM 세션(`pdf_session`) 재사용으로 다수 일자 PDF 변환 가속.
    - 작업감독일보 전 페이지 동일 가로 배율(`fitToWidth=1, fitToHeight=0`), 2줄 행(`핫태핑`/`PAD`) 높이 반영 하단 격자 맞춤, `구간정보` 단계별 한 줄 폰트 조절(`10pt → 9pt → 8pt`), `공정률/불량률` `0.0` 소수 통일, 불량칸 너비 확장.
    - 월간진도보고서 `7.0 사진대지` 좌우·상하 1:1 간격 및 `15 mm` 하단 여백, `4.0 용접결함` 가변 여백 적용.

---

## 5. 타 지사 · 신규 프로젝트 수평 전개(복제) 기준

새 사업장 앱이나 유사 현장 관리 프로젝트를 시작할 때 아래 표를 기준으로 **공통 코어는 그대로 재사용**하고 **현장별 교체 항목만 교체**한다.

| 구분 | 항목 | 처리 방식 |
|---|---|---|
| **공통 코어 (재사용)** | 데이터 로더·자동 백업·잠금·충돌 복구 (`data_loader`, `inventory_backup`, `operation_lock`, `form_recovery`) | 구조 그대로 복제 |
| **공통 코어 (재사용)** | 공통 테마·표 검색·업무 현황·보고서 일괄 출력·PDF 세션/병합 (`desktop_theme`, `table_search`, `work_overview`, `batch_reports`, `report_output`) | 구조 그대로 복제 |
| **현장별 교체 항목** | 계약 기본 정보, 규격별 예상물량, 용접사 명단 (`central_reference_data.json` + 산출내역서 엑셀) | 신규 현장 산출내역서로 교체 |
| **현장별 교체 항목** | 단가표·할증 규칙(주/야간, 재검, 핫태핑, PAD) (`ndt_calculator.py`, `labor_rates.py`) | 신규 현장 계약 조건 반영 |
| **현장별 교체 항목** | 발주처 지정 보고서 양식 (`월간진도보고서.xlsx`, 감독일보/성적서 레이아웃) | 신규 발주처 양식으로 교체 |
| **현장별 교체 항목** | 공유 드라이브 및 모바일 웹앱 연결 (`sync_config.json`, `google_sync_config.json`) | 신규 현장 전용 폴더·시트 지정 |

---

## 6. 품질 보증(QA) 및 운영 체계

### 6.1 자동화 테스트 체계
- **중앙지사 전용 테스트**: `home/tests/test_central_*.py` **93개 파일 (616+ 테스트 케이스)**
  - 저장 안전성·원자적 교체·백업(`test_central_storage_safety`, `test_central_inventory_backup`)
  - 작업일보·보고서 출력·페이지 맞춤(`test_central_daily_log_print`, `test_central_batch_reports`, `test_central_report_padding`, `test_central_report_output`)
  - 기성·예산·손익·업무현황(`test_central_claim_balance`, `test_central_budget_history`, `test_central_pnl_dashboard`, `test_central_work_overview`)
- **사업장 격리 테스트**: `home/tests/test_site_isolation.py` (6개 항목 — 전체 컴파일, 설정/이력 경로 분리, 타 사업장 import 차단)
- **CI 검증 환경**: GitHub Actions 테스트 의존성에 `PyMuPDF==1.27.2.3` 포함 (`batch_reports` 통합 PDF 책갈피·연번 검증 지원)

### 6.2 브랜치 및 배포 운영
| 브랜치 / 워크트리 | 경로 | 역할 |
|---|---|---|
| `중앙지사-안정` | `C:\Users\jjch2\Desktop\PMI` | 운영 기준 브랜치 (검증 완료 코드 반영 및 운영 실행) |
| `중앙지사-개발` | `C:\Users\jjch2\Desktop\PMI-DEV` | 개발·실험 브랜치 (개발 전용 데이터·설정 유지, 안정 변경분 주기적 병합) |

---

## 7. 다음 프로젝트 시작용 SDD 체크리스트

새 프로젝트를 시작할 때 이 문서를 복사해 아래 5개 항목을 먼저 채운 뒤 구현을 시작한다.

- [ ] **1. 현장·대상 정의**: 프로젝트명, 독립 폴더 경로, 격리 규칙 확정
- [ ] **2. 데이터 스키마**: 핵심 저장 파일(Excel/JSON/DB), 키 컬럼, 백업·잠금 위치 확정
- [ ] **3. 핵심 산식·예외 규칙**: 단가·수량·반올림·주야간·재검·빈 행 처리 규칙 명문화
- [ ] **4. 출력물 규격**: 엑셀/PDF 용지 방향·배율·여백·책갈피·파일명 규칙 확정
- [ ] **5. 필수 회귀 테스트 목록**: 저장 실패 롤백, 중복/결측 데이터 로드, 출력 레이아웃 검증 항목 등록

