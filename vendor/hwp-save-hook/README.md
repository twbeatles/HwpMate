# HWP 저장 유지 모듈

HwpMate의 파일 메뉴와 `--open-hwp-save-mode`는 한글 편집기용 프로세스를 시작합니다. 한글 2022 교육기관용 `12.0.0.4645` x86의 실행 파일 SHA-256이 일치해야 시작하며 프로파일러에서도 MVID, 메서드 서명과 토큰을 다시 검사합니다. 다른 빌드는 해시 검사에서 중단됩니다.

`HwpSaveHookProfiler.cpp`, `.def`, `Target.h`와 빌드 스크립트는 HwpLegacySave `13f2c70`의 `private/save-hook/profiler`에서 가져왔습니다. 검증된 빌드만 허용하고, 초기화 후 CLR 프로파일러 환경변수를 편집기에서 지워 편집기의 자식에 상속되지 않게 수정했습니다. CLR 헤더는 해당 프로젝트가 고정한 .NET 런타임 `v8.0.11`입니다. [HwpLegacySave](https://github.com/twbeatles/HwpLegacySave) · [CLR 헤더와 라이선스](inc/README.md)

일반 PyInstaller 빌드는 `hwpmate/resources/save_hook`의 x86 DLL과 MIT 고지 파일을 배포물에 포함합니다. DLL 재빌드에는 Visual Studio Build Tools의 MSVC x86 C++ 도구와 Windows SDK가 필요합니다.

```powershell
powershell -NoProfile -ExecutionPolicy Bypass -File vendor/hwp-save-hook/build.ps1
Copy-Item vendor/hwp-save-hook/bin/HwpSaveHookProfiler.dll hwpmate/resources/save_hook/HwpSaveHookProfiler.dll -Force
Get-FileHash hwpmate/resources/save_hook/HwpSaveHookProfiler.dll -Algorithm SHA256
```

재빌드 후 `hwpmate/services/hwp_save_hook.py`의 `PROFILER_SHA256`을 새 값으로 갱신합니다. `python hwptopdf-hwpx_v4.py --smoke`와 [편집기 저장 유지 검증](../../HWP_COM_SMOKE_TEST_CHECKLIST.md#편집기-hwp-저장-유지-모드)을 실행합니다.

편집기는 시작한 앱의 Windows 권한으로 실행됩니다. PyInstaller 배포가 관리자 권한으로 실행되면 편집기도 관리자 권한으로 시작합니다. `%LOCALAPPDATA%/HwpMate/save-hook`에 해시별 DLL과 세션 로그를 둡니다. `request-accepted`는 CLR이 요청을 접수한 상태이고, `compiled`는 대상 메서드의 재컴파일을 마친 상태입니다.

CLI의 `ready`는 시작 확인을 뜻합니다. GUI는 `compiled`가 확인될 때까지 적용 대기 상태를 표시하며, 편집기 시작 후 적용에 실패하면 **로그 열기**로 세션 로그를 표시합니다.
