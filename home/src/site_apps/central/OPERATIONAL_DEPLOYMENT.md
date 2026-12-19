# 중앙지사 정식 운영 배포

## 빌드

저장소 루트에서 다음 명령을 실행한다.

```powershell
powershell.exe -NoProfile -ExecutionPolicy Bypass -File home\src\site_apps\central\build_operational.ps1
```

결과물은 `.operational-build\dist\CentralOperational`에 생성된다. 폴더 전체를
배포하며 EXE만 따로 복사하지 않는다.

## 배포 전 확인

1. `중앙지사-안정` 브랜치와 원격의 차이가 0/0인지 확인한다.
2. Google Drive 동기화가 완료됐는지 확인한다.
3. 회사는 `F:\내 드라이브\07_Antigravity\PMI_Data\central`, 집은
   `G:\내 드라이브\07_Antigravity\PMI_Data\central`이 열리는지 확인한다.
4. 아래 자체 점검을 실행한다. 이 점검은 운영자료를 수정하지 않는다.

```powershell
.operational-build\dist\CentralOperational\CentralOperational.exe --self-test
```

종료 코드가 0이면 공유 폴더와 `data\Material_Inventory.xlsx`를 정상 인식한 것이다.

## 안전한 사용

- 회사와 집에서 앱을 동시에 실행하지 않는다.
- 앱은 공유 폴더의 `.central_operation.lock`을 60초마다 갱신한다. 정상 실행 중인
  잠금이 있으면 두 번째 앱은 시작하지 않는다.
- 앱이 비정상 종료되면 마지막 갱신 후 10분이 지난 잠금만 자동 회수한다.
- 한 PC에서 앱을 종료한 다음 Google Drive 동기화 완료를 확인하고 다른 PC에서 실행한다.
- 개인 시험판 `CentralPersonal`은 운영자료 공유용으로 사용하지 않는다.

## 되돌리기

문제가 생기면 새 앱을 종료하고 이전 배포 폴더를 다시 사용한다. 운영자료와 화면
설정은 배포 폴더 밖에 있으므로 실행파일을 되돌려도 삭제되지 않는다.
