---
name: multi-site-profile
description: NDT-Pro 멀티사업장 앱의 사업장·계약 프로필 선택창, VS Code 실행 설정, 프로필별 재고 공유 및 업무 데이터 경로를 유지보수할 때 사용한다. 개별 사업장만의 업무 기능 변경에는 적용하지 않는다.
---

# 멀티사업장 프로필

- 현재 브랜치와 작업 트리를 확인한다. 프로필 기능의 주요 코드는 `home/src/site_apps/central/`에 있다. 사업장 코드 변경 시 `home/src/site_apps/AGENTS.md`를 확인한다.
- VS Code Run and Debug의 `멀티사업장-프로필` 항목은 `home/src/site_apps/central/src/multi_app_launcher.py`를 `--pick-profile`로 실행한다. 선택창을 요구하는 경우 개별 사업장의 `main.py`를 진입점으로 지정하면 선택창을 건너뛴다. 실행 파일을 찾지 못하는 오류는 `.vscode/launch.json`에 지정된 Python 경로와 프로젝트의 `pyproject.toml`을 먼저 확인한다.
- 기본 프로필은 `central`, `annual_contract`, `smb_general`이며 정의는 `home/src/site_apps/central/profiles/`에 있다. `src/site_profile.py`에서 목록, 선택창, 활성 프로필 및 데이터 경로를 관리한다. 사용자가 추가한 프로필도 기존 목록 로딩을 통해 표시한다. 취소하면 업무 앱을 열지 않는다.
- 재고 공유 여부와 일일 사용량·이력 등 업무 데이터 경로를 별도로 확인한다. 재고를 공유하는 프로필도 업무 데이터가 섞이면 안 된다. 중소업체 공유 폴더 선택과 경로 검증은 기존 동작을 유지한다. 검증에 운영 데이터 쓰기가 필요하면 임시 데이터로 재현한다.
- 변경 범위에 맞춰 프로젝트 Python으로 `home/tests/test_central_multi_site_profiles.py`를 실행한다. 사업장 코드 변경 시 `home/tests/test_site_isolation.py`도 실행한다. 실행 설정만 변경했다면 진입점, 인자, 프로필 목록 및 선택창 호출을 확인한다. 실제 창을 확인했는지는 테스트 결과와 구분해 보고한다.
