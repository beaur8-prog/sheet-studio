# main 기준 배포

2026-12-12부터 Sheet Studio의 모든 플랫폼 변경과 최종 배포 이력은 `main`에 반영한다. 배포용 임시 브랜치를 최종 소스로 남기지 않는다. Git 반영과 공개 배포는 별개이며, 공개 릴리스·리토스 갱신은 사용자가 **“배포해줘”**라고 요청했을 때 수행한다.

## 현재 통합 기준

| 대상 | 최종 배포 기준 | main 반영 |
| --- | --- | --- |
| 데스크톱 소스 | Windows 0.7.51, `f2ffba94e339213d56cc546314d4fd3f67731e1a` | 버전·잠금 파일과 전체 코드 |
| Android 렌더러 | 1.0.7, `206c5bc6206677e0beec264fb6a4b33e6999aa14` | 병합 부모로 이력 보존; 공통 제품 코드는 데스크톱과 동일 |
| Android 호스트·배포 | `beaur8-prog/office-studio`의 main | 플랫폼별 배포 잠금 파일과 네이티브 호스트·검증 기록 |

데스크톱의 `package.json`은 0.7.51을 유지한다. Android 설치본의 별도 버전은 Office Studio의 `android/source-lock.json`과 `android/app/build.gradle`에서 관리하며, 호스트 설정으로 앱에 표시한다. 과거 APK의 버전·소스 커밋·해시를 새 빌드인 것처럼 바꾸지 않는다. Mac 등 기존 설치 파일은 실제 새 배포 요청 전까지 그대로다.

## 배포 순서

1. 변경을 검사한 뒤 main에 병합하고 원격에 푸시한다. 태그를 만들기 전에 main이 최신인지 확인한다.
2. main에 포함된 정확한 커밋에 버전 태그를 만든다. 새 Android 빌드도 Sheet main의 커밋을 고정하고 `ref`는 main으로 기록한다.
3. main에서 `node scripts/check-main-release.cjs <태그>`로 브랜치·원격 main 일치·태그의 main 포함 여부를 확인한다.
4. 명시적인 배포 요청에 따라 버전·검사·체크섬을 확인하고 게시한다. 기존 공유 페이지의 식별자를 유지한다.

GitHub의 두 데스크톱 릴리스 워크플로는 **main에서 실행 → main 포함 태그 검사 → 해당 태그 체크아웃** 순서를 강제한다. 기능 브랜치에서 실행하거나 main 밖의 태그를 지정하면 빌드·업로드 전에 중단한다. 개발 브랜치에서의 일반 빌드와 QA는 계속 허용한다.

## 통합 검증 · 2026-12-12

- Sheet 단위 검사 **561개 중 560 통과**, 기존 Windows 전용 1개 제외. 실제 Git 저장소로 기능 브랜치·분리된 태그 체크아웃·미커밋 변경·미푸시 main·main 밖 태그의 차단과 정상 main/태그 허용을 확인했다.
- 프런트엔드 0.7.51 빌드 및 384개 함수 문서 일치 검사 통과. `src`·`electron` 제품 코드는 기존 0.7.50과 동일하며 플랫폼별 버전 이력과 배포 도구를 통합한 작업이다.
- 실제 Sheet 저장소의 `v0.7.51`·`android-v1.0.7`, 공통 배포 저장소의 `v1.0.15`·`mac-v1.0.8`·`android-v1.0.16`이 main에 포함됨을 확인했다. 두 GitHub 저장소의 기본 브랜치도 main이다.
- 공통 배포 단위 검사 **34개 중 33 통과**, 인접 앱 체크아웃이 필요한 기존 검사 1개 제외. 통합 main의 Android API 35 네이티브 회귀 검사 **10개 전부 통과**, 188.251초. [main CI](https://github.com/beaur8-prog/office-studio/actions/runs/48949171856), [공통 호스트 통합 기록](https://github.com/beaur8-prog/office-studio/blob/main/android/qa/results/sheet-main-integration-20261212.md).

이번 작업은 Git 통합·배포 경로 검증이다. 새 공개 설치 파일·GitHub 릴리스·리토스 갱신은 수행하지 않았고 사용자 앱 설치·파일·복구 자료·클립보드는 변경하지 않았다. 실제 Windows/Mac 재설치·물리 Android 기기 검사는 이번 통합에서 다시 수행하지 않았다.
