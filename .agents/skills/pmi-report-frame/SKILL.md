---
name: pmi-report-frame
description: >-
  PMI 보고서 틀(pmi보고서 틀, PMI 표준 외곽선 박스)을 A4 세로 성적서(PMI, MT, PT, PAUT, UT, 사진대장 등)에
  적용할 때 사용한다. 내부 내용·열 구조는 건드리지 않고 외곽선 박스 폭 190 mm × 높이 240 mm, 여백(상단 0.82 / 좌우 0.40 /
  하단 0.25 in), 바닥글 표 하단선 아래 약 3 mm 정렬을 일관되게 맞출 때 사용한다. 가로형 RT 성적서에는 적용하지 않는다.
---

# PMI 보고서 틀 (표준 A4 세로 외곽선 박스 규격)

사용자가 **"pmi보고서 틀"**, **"PMI 보고서 틀"**, **"PMI 표준 외곽선 박스"** 적용을 요청하면, **각 성적서의 내부 셀 폭(열 너비)·열 비율·고정 항목 구조는 절대 건드리지 않고** 아래 검증된 표준 바깥 틀만 적용한다.

## 1. 표준 규격 (확정값)

- **용지 / 방향**: A4 세로 (`paperSize = 9`, `orientation = 'portrait'`)
- **인쇄 여백**:
  - `left = 0.40 in` (`10.16 mm`), `right = 0.40 in` (`10.16 mm`) → 내부 열 너비를 건드리지 않아도 인쇄 폭 약 **`190 mm`** (`189.7 mm`) 자동 통일
  - `top = 0.82 in` (`20.8 mm`)
  - `bottom = 0.25 in` (`6.35 mm`)
- **배율 / 정렬**:
  - `fitToPage = True`, `fitToWidth = 1`, `fitToHeight = 0`, `scale = None`
  - `horizontalCentered = True`, `verticalCentered = False`
  - `ws.HeaderFooter.alignWithMargins = True`
- **외곽선 박스 목표 크기**: **폭 `190 mm` × 높이 `240 mm`**
- **바닥글(VML) 위치**:
  - 한글 기본 글꼴(`돋움`/`굴림`/`맑은 고딕`/`바탕` 11pt) 기준 열 폭 환산(`13열 이하 7.58 px/char`, `20열 7.95 px/char`, 영문 `Calibri`/`Arial` 등은 `7.0 px/char`, 숨긴 열 제외)과 Excel 인쇄 미리보기 실측 보정(`13열 이하 × 0.894`, `20열 좁은 표지 × 0.983`, `20열 넓은 을지 × 0.953`)으로 `scale` 추정
  - `bottom_space_in = (297.0 / 25.4) - top_in - (total_height_pt * scale / 72.0)`
  - `footer = max(0.15, bottom_space_in - offset)` (실측 보정: 갑지 `0.31`, 20열 을지 `0.22`, 13열 을지 `0.36`) → 표 하단선 바로 아래 **약 `3 mm`** 위치에 겹침 없이 자동 배치
- **도장(직인) 위치 기준**:
  - 크기 `84 × 84 px` (`OneCellAnchor`, `row = 4`), 특정 열 고정 오프셋 대신 **각 시트의 `주문주/Customer` 시작 열 경계선 바로 왼쪽(`1~3 px` 여백)**에 열 너비를 역순으로 역산해 밀착 배치
  - (예: PMI 갑지 `L열` 앞, 일반 을지 20열 `M열` 앞, 플랜트 을지 13열 `K열` 앞 — 시트 구조에 따라 자동 밀착)
- **페이지 번호(`Page X of Y`) 위치 기준**:
  - `3행` 우측 끝 병합 셀(20열 `N3:T3`, 13열 `L3:M3` 등 보고서 끝 열까지 병합)에 **`horizontal = 'right'`, `vertical = 'center'`, `shrink_to_fit = True`**로 통일해, 갑지·을지 열 개수와 무관하게 모든 페이지 번호가 외곽선 박스 우측 끝에 나란히 정렬되도록 유지

## 2. 보고서별 적용 절차 (내부 셀 폭·내용 무변경 원칙)

기준 구현은 `home/src/site_apps/central/src/reports/report_sheet_styler.py`의 `_compute_pmi_print_scale()`, `_fit_pmi_box_height(target_box_mm=240.0)`, `_compute_pmi_footer_margin()`, `enforce_pmi_standard_print_layout()`이다.

1. **템플릿 구조 3가지만 먼저 확인한다 (열 너비는 원본 유지)**:
   - 인쇄 끝 열 (예: PMI `A:T`, PT `A:S`, PAUT `A:AJ`/`A:AH`)
   - 외곽선 박스 시작 행~끝 행 (예: PMI 갑지 `5..50`, 을지 `5..45`)
   - **탄력 구간(Stretch Zone)**: 높이를 늘리거나 줄여도 되는 행 범위
     - 갑지: 상단 로고·항목·검사조건·서명 칸은 절대 줄이지 않고 **`Remarks`/비고의 빈 행(공백만 있는 셀 포함)만** 역산 보정 (하한 `9.0 pt`, 상한 `60.0 pt`)
     - 을지: **데이터 행 구간만** 역산 보정 (글자 잘림 방지를 위해 하한 `16.0 pt`, 상한 `32.0 pt`)
     - 사진대장: 상단 헤더·설명 줄은 고정하고 **사진 칸 행 높이만** 역산 보정
2. **외곽선 박스 높이를 `240.0 mm`로 역산 보정**한 뒤 `_compute_pmi_footer_margin()`으로 바닥글을 자동 정렬한다.
3. **VML 바닥글 보존**: 템플릿 원본 `oddFooter`(`&G` 로고 포함)와 OpenXML `<headerFooter>` 자식 순서(`oddHeader → oddFooter → ...`)를 유지한다 (`mt_footer.py` 참고).
4. **PC 동기화 보호**: 로컬 `logo_settings_unified.json`이나 과거 양식 `.json`의 `MARGIN_*`, `CUSTOM_ROWS_*`, `CUSTOM_COLS_*` 잔여값이 표준 틀을 덮어쓰지 않도록 최종 저장 직전에 표준 레이아웃을 강제한다.

## 3. 적용 제외 및 검증

- **가로형 RT 보고서**에는 이 세로 규격을 적용하지 않는다.
- 수정 후 실제 템플릿에 메모리 적용해 갑지·을지 박스 높이(`~240 mm`)와 `footer` 값을 확인하고, `py_compile` 및 `home/tests/test_site_isolation.py` 등 관련 단위 테스트를 실행한다.

