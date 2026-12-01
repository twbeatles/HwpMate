# Project Audit

- 감사 대상은 HwpMate v9.2.5의 `main` 커밋 `e827603`이다.
- 감사일은 2026-12-01(KST)이다.
- 이 문서는 2026-11-07 감사와 조치 기록을 갱신한다. 이전 문서는 Git 이력의 `e827603:PROJECT_AUDIT.md`에서 확인할 수 있다.
- §1~§9의 이슈와 평가는 감사 시점의 소스를 기준으로 한다. 후속 변경과 검증 결과는 [개선 적용 현황](#개선-적용-현황-2026-12-01)에 기록했다.

## 1. Executive Summary

HwpMate는 GUI와 CLI가 백업, 출력 충돌 처리, COM 내보내기, 재시도 로직을 공유한다. 원본 확장자 보호, COM 소유 PID 확인, 서명 검증과 업데이트 롤백, 설정·리포트의 원자적 쓰기를 구현하고 있다. 기본 테스트는 411개 통과, 1개 건너뜀이다. 실제 한글과 배포 환경에서의 검증은 별도로 필요하다.

**전체 위험도는 High다.** 덮어쓰기 중 내보내기에 실패하면 기존 PDF가 사라질 수 있다. MCP에서는 여러 클라이언트가 기본 작업 디렉터리를 공유하면 중복 접수와 작업 상태 불일치가 발생하며, 작업이 큐에 있는 동안 바뀐 문서가 재승인 없이 변환에 전달된다.

| 먼저 볼 문제 | 우선순위 | 신뢰도 |
| --- | --- | --- |
| [ISSUE-001] 실패한 PDF 덮어쓰기가 기존 산출물을 없앰 | High | Confirmed |
| [ISSUE-002] MCP 서버가 작업 디렉터리를 공유할 때 멱등성과 복구 상태가 깨짐 | High | Confirmed |
| [ISSUE-003] MCP에서 제출 후 변경된 문서를 실행 직전에 차단하지 못함 | Medium | Confirmed |
| [ISSUE-004] HTML 본문 없는 변환은 성공하고, 정상 보조 파일은 MCP 검증에서 실패함 | Medium | Confirmed |
| [ISSUE-005] 잘린 ZIP 헤더만 있는 HWPX도 성공 처리됨 | Medium | Confirmed |

데이터 유실은 **이미 존재하던 PDF 산출물**에서 재현했다. 변환에 사용한 원본은 유지됐다. 기존 `.hwp`·`.hwpx`는 작업 계획과 실행 직전 보호를 받고, HWP 출력은 임시 폴더에서 검증한 뒤 반영한다. 이번 감사에서는 일반 변환 흐름의 원본 문서 유실을 확인하지 않았다. 우선 PDF 내보내기에 **검증 후 최종 경로 반영**을 적용하고, MCP 작업 저장소 소유권과 실행 직전 입력 검증을 이어서 수정한다.

## 2. Project Understanding

HwpMate는 Windows 10/11과 한컴오피스 한글 COM을 사용하는 HWP/HWPX 일괄 변환기다. 지원 출력은 PDF, DOCX, HWP/HWPX, HTML, ODT, TXT, RTF, PNG/JPG/BMP/GIF다. 별도로 특정 한글 2022 빌드의 HWP 저장 유지 모드와 서명 기반 자동 업데이트를 제공한다. README와 AGENTS를 확인했다. 루트에 `CLAUDE.md`가 없고, Git의 추적 파일 목록에도 같은 이름의 문서가 없다.

| 기능 | 진입점 → 검증·처리 → 저장·결과 |
| --- | --- |
| GUI 변환 | [루트 래퍼](hwptopdf-hwpx_v4.py) → [bootstrap](hwpmate/bootstrap.py) → [app.main](hwpmate/app.py#L591) → 관리자·단일 실행 확인 → `MainWindow` → 파일 선택·비동기 폴더 스캔 → [ConversionController.start_conversion](hwpmate/ui/main_window_controllers/conversion/controller.py#L414) → `TaskPlanner`·사전 점검 → `ConversionWorker` → 공통 변환 → 상태 시그널·결과 창·리포트 |
| CLI 변환 | 같은 래퍼에서 [`--input`](hwpmate/app.py#L362) → 경로·형식·출력 폴더 확인 → `TaskPlanner` → 실행 잠금 → 공통 변환 → CSV/JSON 및 종료 코드. 실행 대상이 없으면 COM 초기화 전에 건너뜀 리포트를 저장할 수 있다. |
| 공통 변환 | [execute_task](hwpmate/workers/conversion_worker/task_runner.py#L111) → 선택적 원본 백업 → 출력 경로 재할당 → [HWPConverter](hwpmate/services/hwp_converter/converter.py#L347) → COM `Open` → `SaveAs` 또는 PDF 인쇄 → 형식별 산출물 판정 → `Clear(option=1)` → 작업 상태·산출물·재시도 정보 |
| MCP | [`python -m hwpmate.mcp`](hwpmate/mcp/__main__.py) → [stdio 도구](hwpmate/mcp/server.py#L36) → 경로 정책·쿼터·계획 → 승인·멱등 키 → [JobManager](hwpmate/mcp/jobs.py#L132) → 파일당 CLI 자식 프로세스 → 개별 JSON 리포트 집계 → 상태·결과·산출물 검증 |
| 업데이트 | [UpdateController](hwpmate/ui/main_window_controllers/update.py#L115) → HTTPS 매니페스트·Ed25519 서명 확인 → 크기·해시 검증 후 스테이징 → 유휴 상태 확인 → 헬퍼·부모 종료 대기 → [교체](hwpmate/services/update_installer.py#L455) → `--smoke` → 재실행 또는 롤백 |
| HWP 저장 유지 | GUI 메뉴·파일 문맥 메뉴 또는 `--open-hwp-save-mode` → [launch_hwp_save_hook](hwpmate/services/hwp_save_hook.py#L179) → 설치본 해시·같은 Windows 세션의 한글 실행 여부 확인 → 번들 DLL 검증·캐시 → 편집기 실행 → 세션 로그로 시작 및 적용 상태 확인 |

- **상태와 저장소.** GUI 실행·계획·스캔 상태는 컨트롤러가 공유하며 변환 상태는 워커 시그널로 전달한다. GUI 설정은 홈 폴더의 `~/.hwp_converter_config.json`에 저장한다. 원본 백업은 문서 옆 `backup/`에 보관한다. MCP 계획은 메모리에 두고 작업·멱등 인덱스·파일별 로그와 리포트는 기본적으로 `%LOCALAPPDATA%/HwpMate/mcp/jobs`에 저장한다. 업데이트와 저장 모듈도 로컬 파일에 단계별 상태를 남긴다. DB와 SQL, DB 마이그레이션은 사용하지 않는다.
- **외부 의존성.** 런타임은 PySide6, pywin32, cryptography, olefile 및 설치된 한컴오피스에 의존한다. MCP SDK는 별도 의존성이다. PyInstaller의 onefile 배포에 한글 보안 승인 모듈과 저장 유지 DLL을 포함한다. 네트워크에 연결하는 주요 경로는 릴리스 매니페스트 및 업데이트 다운로드다. 업데이트 통신에는 요청 타임아웃이 있고, 다운로드한 실행 파일은 서명된 매니페스트의 크기·해시와 비교한다.
- **개발 규칙.** 기본 작업 브랜치는 `main`이다. COM 문서 닫기는 `Clear(option=1)`, 액션 `Execute`는 `PrintToPDFEx`로 제한한다. 창 제어·종료는 확인된 COM 소유 PID를 사용한다. DOCX/RTF의 확인 창 자동 계속 순서와 기존 출력 보호가 회귀 검증 대상이다. CI는 Windows/Python 3.15에서 pyright와 기본 pytest를 실행하며, 릴리스 워크플로는 Windows/Python 3.12에서 EXE 스모크를 수행한다.

## 3. Audit Coverage & Limitations

| 확인 영역 | 확인한 경로와 보호 로직 |
| --- | --- |
| GUI, CLI, 공통 변환 | CodeGraph MCP로 `_confirm_preflight_and_start_worker → ConversionWorker.run → execute_task`, `_run_cli_conversion → execute_task → HWPConverter._convert_file_impl`을 추적했다. `TaskPlanner`의 실행 직전 충돌 처리, 입력 경로, 백업, PDF 폴백, HWP 임시 출력, HWPX 서명, HTML/이미지 보조 산출물, 리포트 쓰기를 확인했다. |
| COM 수명과 종료 | 초기화·재순환·RPC 재연결, GUI 취소와 종료 대기, `select_com_launched_pids`와 PID별 창 제어, MCP 타임아웃 정리를 확인했다. PID 집합과 COM 런처 필터가 사용자가 평소에 연 한글 창을 대상으로 삼는 범위를 줄인다. |
| MCP | CodeGraph MCP로 `create_server → JobManager.submit → _run_job → _execute → run_cli`, 결과 조회와 `validate_job_outputs`를 추적했다. 허용 루트·UNC/reparse 정책, 입력 쿼터, 명시적 승인, `shell=False`, 작업 파일, 상태 복구를 확인했다. 사람 승인 자체는 문서에 명시된 대로 MCP 호스트 UI에 의존한다. |
| 저장·업데이트·별도 편집기 | CodeGraph MCP로 설정 로드·쓰기, 업데이트 헬퍼·교체·롤백, `open_hwp_save_mode → launch_hwp_save_hook → SaveHookSession`을 확인했다. Python 코드, 빌드 설정, 기존 테스트와 함께 인덱스에서 반환하지 않은 루트 래퍼 및 번들 C++의 ReJIT 상태 기록 부분을 직접 확인했다. |

**실행 근거**

- `.venv\Scripts\pyright.exe .`은 오류·경고·정보 모두 0건이었다.
- `.venv\Scripts\python.exe -m pytest -p no:cacheprovider`를 Windows ARM64, Python 3.15.2, PySide6 6.12.0, `QT_QPA_PLATFORM=offscreen`에서 실행했다. 기존 환경에는 선언된 필수 의존성 `olefile`이 없어 처음에는 10개 수집 오류가 났다. `olefile==0.47`만 저장소 밖 임시 디렉터리에 설치해 `PYTHONPATH`로 연결하고 다시 실행했다. 결과는 **411 passed, 1 skipped (111.44초)**였다. 건너뛴 테스트는 심볼릭 링크 생성 권한이 필요했다.
- 임시 문서와 모의 COM·CLI로 기존 PDF 소실, 잘린 HWPX의 성공 판정, 본문 없는 HTML 및 정상 HTML 리소스 검증 실패, 공유 상태 디렉터리에서 MCP 중복 제출과 잘못된 복구, 제출 후 변경된 입력의 CLI 전달, pywin32 누락 시 스모크 성공을 확인했다. 별도 검증 코드는 표준 입력으로 실행했고 표본 파일은 임시 폴더에 생성했다. 테스트 중 앱의 기본 로거가 사용자 프로필의 기존 진단 로그에 항목을 기록했다.
- 기본 pytest의 마커 정책대로 `com_real`, `gui_real`, `release_vm` 시나리오는 실행하지 않았다. 실제 한글의 버전별 내보내기·레이아웃·대화상자, 관리자 권한 GUI, 프린터 및 실행 파일 교체, 두 물리 볼륨 간 업데이트, GitHub 릴리스 다운로드는 미검증이다. Linux/macOS 변환은 제품 지원 범위 밖이며, 해당 환경의 MCP 기능 안내·오류 응답은 실행하지 않았다.
- CodeGraph 인덱스는 v1.6.4 추출 규칙 29, 실행 엔진은 v1.6.7 규칙 30이다. 인덱스를 재생성하지 않았다. Qt 시그널, COM 동적 호출, 서브프로세스 경계와 동명이 있는 `legacy/` 결과는 진입점과 현재 소스로 대조했다. 레거시 경로는 현행 진입점에서 호출되는 근거가 없어 운영 이슈에서 제외했다.

## 4. High-Risk Issues

### [ISSUE-001] PDF 덮어쓰기 실패로 기존 산출물 유실

- **위치** [TaskPlanner._blocks_output_path](hwpmate/services/task_planner.py#L271), [HWPConverter._convert_file_impl](hwpmate/services/hwp_converter/converter.py#L717), [remove_incomplete_output](hwpmate/services/hwp_print_settings/pdf_export.py#L46)
- **우선순위** High
- **신뢰도** Confirmed
- **문제** PDF 엔진이 최종 경로에 직접 쓴다. 실패 시 기존 PDF를 복원할 사본이 없고, 출력 검사가 실패하면 정리 코드가 그 경로를 삭제할 수 있다.
- **발생 조건** GUI 덮어쓰기 또는 CLI `--overwrite`로 기존 PDF를 대상으로 실행한다. COM이 기존 PDF를 불완전한 내용으로 바꾸고, 유효한 출력으로 폴백하지 못한다.
- **영향** 변환이 실패하고 이전 결과물까지 없어질 수 있다. 원본 백업에는 이 PDF가 들어 있지 않다.
- **근거** 임시 폴더의 기존 PDF 검사 통과 표본에 모의 `SaveAs`가 깨진 내용을 쓰고 인쇄 폴백을 실패시켰다. 실제 `execute_task`는 실패를 반환했고 최종 PDF는 없어졌다. 입력 HWP의 바이트는 그대로였다.
- **반증 확인** 기본 충돌 회피와 HWP/HWPX 확장자 보호는 명시적으로 덮어쓰는 PDF에 적용되지 않는다. 기존 산출물 스냅샷은 메타데이터이며 복구 가능한 사본이 아니다. `remove_new_attempt_artifacts`는 기존 경로를 건너뛰지만 PDF 검사 실패 시 별도의 `remove_incomplete_output`이 먼저 실행된다. 재시도도 이전 PDF를 복원할 수 없다.
- **호출/영향 범위** CodeGraph의 GUI `ConversionWorker.run`과 CLI `_run_cli_conversion`이 공통 `execute_task`를 거친다. MCP의 CLI 실행 경로는 덮어쓰기를 사용하지 않으므로 기존 PDF 덮어쓰기는 이 두 경로에 해당한다.
- **권장 수정 방향** 두 PDF 엔진 모두 대상과 같은 볼륨의 임시 경로에 쓰고, 검증된 출력만 최종 경로로 교체한다. 커밋 시점에 충돌·취소를 확인하고 실패한 시도의 임시 출력만 정리한다.
- **필요한 회귀 테스트** 기존 PDF 바이트를 기록하고 두 엔진 모두 실패, 잘못된 PDF 생성, 커밋 전 취소를 각각 주입한다. 세 조건에서 기존 바이트와 원본이 유지되어야 하며 검증을 통과한 성공 시에만 새 PDF로 교체되어야 한다.

### [ISSUE-002] MCP 작업 저장소를 공유하는 서버에서 중복 접수와 잘못된 복구

- **위치** [create_server](hwpmate/mcp/server.py#L36), [JobManager 초기화·저장](hwpmate/mcp/jobs.py#L132), [복구·제출](hwpmate/mcp/jobs.py#L268), [기본 작업 폴더](hwpmate/mcp/config.py#L45)
- **우선순위** High
- **신뢰도** Confirmed
- **문제** stdio 서버마다 별도의 메모리 큐, `RLock`, 멱등 인덱스를 만들면서 같은 기본 작업 디렉터리를 사용한다. 서버 시작 시 해당 디렉터리의 `queued`·`running` 상태를 종료한 서버의 기록으로 간주한다.
- **발생 조건** 같은 Windows 사용자 프로필의 서로 다른 MCP 클라이언트나 세션이 동일한 작업 디렉터리로 서버를 시작한다.
- **영향** 같은 키와 계획이 별도 job으로 접수되거나, 아직 살아 있는 서버의 작업이 디스크에서 `interrupted`로 바뀔 수 있다. 클라이언트별 상태가 달라지고, 실행 타이밍이 엇갈리면 중복 변환과 백업을 남길 수 있다.
- **근거** 같은 임시 작업 디렉터리를 쓰는 두 `JobManager`를 먼저 초기화한 뒤 같은 키·계획을 제출했다. 워커만 정지한 상태에서도 서로 다른 job ID가 저장됐다. 세 번째 매니저는 앞선 매니저의 대기 중 작업을 `interrupted`로 불러왔고 기존 매니저는 같은 job을 `queued`로 보았다.
- **반증 확인** 원자적 JSON 교체는 한 번의 파일 쓰기를 보호한다. 로드된 인덱스의 갱신이나 복구 권한은 프로세스 간에 조율하지 않는다. GUI와 CLI의 `SingleInstanceLock`은 개별 CLI 변환을 막을 수 있으나, MCP 접수·복구 또는 두 CLI가 순차 실행되는 경우의 중복 접수를 막지 않는다.
- **호출/영향 범위** CodeGraph의 `create_server → JobManager.submit → _start_locked → _run_job` 경로와 job 상태·결과·검증 조회에 해당한다. 단일 서버의 여러 도구 호출은 기존 `RLock`과 큐의 보호를 받는다.
- **권장 수정 방향** 작업 디렉터리마다 활성 소유자를 한 프로세스로 제한하거나, 작업 상태와 멱등 키를 같은 프로세스 간 트랜잭션으로 처리한다. 활성 소유권을 확보한 뒤에만 중단 기록을 복구한다.
- **필요한 회귀 테스트** 같은 경로로 stdio 서버 두 개를 실제 시작한다. 같은 멱등 키를 제출했을 때 job이 한 번만 접수되거나 두 번째 서버가 명확히 거절되어야 한다. 새 서버 시작이 첫 서버의 작업 상태를 바꾸지 않아야 하며, 소유자 종료 후에만 미완료 작업이 복구되어야 한다.

### [ISSUE-003] 승인 후 바뀐 입력을 MCP가 실행

- **위치** [planner_adapter.get_plan](hwpmate/mcp/planner_adapter.py#L309), [JobManager.submit](hwpmate/mcp/jobs.py#L286), [recheck_input](hwpmate/mcp/jobs.py#L67), [JobManager._execute](hwpmate/mcp/jobs.py#L411)
- **우선순위** Medium
- **신뢰도** Confirmed
- **문제** 미리보기에서 수집한 크기·수정 시각은 제출 시 확인하지만, 실행 전에는 허용 경로와 파일 존재만 다시 확인한다. 입력별 승인 시점 정보가 CLI를 호출하는 경로에 보존되지 않는다.
- **발생 조건** 제출 후 큐 대기 중이나 다중 문서 작업에서 앞쪽 파일을 처리하는 동안, 허용 루트의 같은 경로에 있는 문서가 수정 또는 교체된다.
- **영향** 사용자가 미리 본 파일과 실제 산출물의 근거가 되는 파일이 달라진다. 입력이 커지면 미리보기 쿼터도 실제 작업량을 보장하지 못한다.
- **근거** 임시 HWP를 미리보기·제출한 다음 내용을 바꾸고 실제 `_execute`를 호출했다. 모의 CLI에 변경된 파일의 경로가 전달됐다.
- **반증 확인** `get_plan`의 `PLAN_STALE`은 미리보기와 제출 사이의 변경을 잡는다. 실행 전 ACL과 reparse 검사는 허용 루트 밖 접근이나 경로 종류를 검사하며 같은 경로의 정상 파일 내용 변경은 거절하지 않는다.
- **호출/영향 범위** CodeGraph의 MCP 제출 도구에서 `JobManager.submit → _execute → run_cli`까지다. 일반 GUI 및 CLI 변환에 MCP 계획 승인 계약이 적용되지는 않는다.
- **권장 수정 방향** 입력별 승인 메타데이터를 job에 보존하고 각 CLI 실행 전에 비교한다. 차이가 있으면 해당 항목을 실행하지 않고 `PLAN_STALE`과 새 미리보기 필요 여부를 반환한다. 바이트 동일성까지 계약할 경우 읽기 스냅샷이나 해시의 비용을 따로 검증한다.
- **필요한 회귀 테스트** 첫 파일의 작업이 차단된 동안 두 번째 파일을 수정한다. 두 번째 CLI가 호출되지 않고 결과에 stale 사유가 남아야 한다. 같은 파일을 그대로 둔 대조 케이스는 정상 실행되어야 한다.

### [ISSUE-004] HTML 본문과 보조 산출물의 성공 기준이 어긋남

- **위치** [artifact_policy.is_artifact_candidate](hwpmate/services/artifact_policy.py#L45), [converter._artifact_ok](hwpmate/services/hwp_converter/converter.py#L663), [validate_job_outputs](hwpmate/mcp/validator.py#L54)
- **우선순위** Medium
- **신뢰도** Confirmed
- **문제** 공통 변환기는 변경된 보조 파일만 있어도 결과로 받아들인다. MCP 검증은 보고서의 HTML 보조 산출물에도 기본 HTML 확장자와 서명을 요구한다.
- **발생 조건** 한글의 내보내기가 HTML 본문 없이 리소스만 남기거나, 정상 내보내기가 HTML과 PNG/CSS 같은 리소스를 함께 생성한다.
- **영향** 첫 경우에는 열 수 있는 HTML 없이 성공으로 집계된다. 둘째 경우에는 정상 보조 파일 때문에 MCP에서 전체 검증에 실패한다.
- **근거** 모의 COM이 `in_files/asset.png`만 쓴 변환이 성공했다. 별도로 정상 `in.html`과 해당 이미지가 들어 있는 성공 보고서를 검증기에 넣었을 때 2개 중 1개만 통과했다.
- **반증 확인** 산출물 스냅샷은 변경과 크기를 보고, 공통 실행기의 추가 검사는 보고된 파일들의 존재와 크기만 확인한다. 어느 쪽도 HTML 본문을 필수로 요구하지 않는다. MCP 읽기 검증은 HTML 본문과 리소스의 역할을 구분하지 않는다.
- **호출/영향 범위** CodeGraph의 GUI 및 CLI 공통 변환 결과 집계와 MCP의 `hwpmate_validate_artifacts → validate_job_outputs`가 영향을 받는다.
- **권장 수정 방향** 허용된 이름의 본문 `.html` 또는 `.htm`이 있어야 성공으로 판정한다. 리포트에 기본·보조 산출물의 역할을 기록하고, 읽기 검증은 그 역할에 맞는 경로·형식 기준을 적용한다.
- **필요한 회귀 테스트** 리소스만 생성, 기존 본문을 갱신하지 않고 리소스만 변경, 새 HTML 및 CSS/PNG 동시 생성, 정상 결과에서 리소스 삭제를 각각 검사한다. 앞의 두 경우는 변환 실패, 세 번째는 전체 검증 통과, 마지막은 MCP 검증에서 누락 파일로 표시되어야 한다.

### [ISSUE-005] 손상된 HWPX가 성공으로 보고됨

- **위치** [validate_document_signature](hwpmate/services/hwp_converter/artifact_snapshot.py#L40), [HWPX 저장 완료 판정](hwpmate/services/hwp_converter/converter.py#L762), [MCP 서명 판정](hwpmate/mcp/validator.py#L21)
- **우선순위** Medium
- **신뢰도** Confirmed
- **문제** HWPX는 ZIP 로컬 헤더의 첫 4바이트로 판정한다. 중앙 디렉터리와 필수 문서 구조가 있는지 확인하지 않는다.
- **발생 조건** 내보내기가 성공을 반환했지만 파일이 중간에 잘렸거나, HWPX가 아닌 ZIP이 대상 경로에 기록된다.
- **영향** GUI·CLI가 읽을 수 없는 HWPX를 성공으로 집계하고, MCP의 서명 재검사도 이 유형을 통과시킬 수 있다.
- **근거** 모의 `SaveAs`가 `PK\x03\x04` 4바이트만 기록한 뒤 성공을 반환했을 때 실제 변환기가 성공을 보고했다.
- **반증 확인** 파일 변경·크기 검사와 OLE 거절은 이미 적용되어 있다. 4바이트짜리 신규 파일도 해당 조건을 만족한다. HWP 5의 OLE 구조 검사는 HWPX 분기에 적용되지 않는다. README가 설명한 ZIP 시그니처 검사는 실제 구현과 일치한다.
- **호출/영향 범위** CodeGraph의 `execute_task → HWPConverter._convert_file_impl` 이후 GUI/CLI 결과와, 별도로 같은 약식 판정을 사용하는 MCP 검증이 영향을 받는다.
- **권장 수정 방향** ZIP을 열 수 있는지 확인하고, 지원하는 한글 버전의 실제 산출물로 필수 HWPX 구조를 정의한다. 공통 변환과 MCP 검증에 동일한 판정 기준을 적용한다.
- **필요한 회귀 테스트** 잘린 로컬 헤더, 정상 ZIP이지만 문서 항목이 없는 파일, 필수 항목이 빠진 HWPX, 실제 한글 출력 HWPX를 비교한다. 마지막 입력만 성공해야 한다.

### [ISSUE-006] 다른 볼륨에서 실행한 포터블 EXE의 자동 업데이트 실패

- **위치** [resolve_update_staging_root](hwpmate/services/update_installer.py#L269), [apply_staged_update](hwpmate/services/update_installer.py#L455), [launch_update_helper](hwpmate/services/update_installer.py#L564)
- **우선순위** Medium
- **신뢰도** Likely
- **문제** 다운로드 파일은 사용자 로컬 데이터 경로에 있고, 헬퍼는 그 파일을 실행 파일 경로로 직접 `os.replace`한다. 대상 볼륨에 먼저 복사하는 단계가 없다.
- **발생 조건** 사용자 데이터가 `C:`에 있고 포터블 EXE가 `D:` 또는 외장 볼륨에서 실행된다.
- **영향** 다운로드·검증이 완료되어도 적용은 롤백으로 끝날 수 있다. 롤백이 성공하면 이전 버전은 복원된다.
- **근거** 기본 스테이징 경로와 대상 경로의 볼륨이 같다는 조건이 없다. 헬퍼 실행 시에도 원래 스테이지 경로를 넘긴다. Python의 `os.replace`는 다른 파일시스템 간에 실패할 수 있으며 Windows 이동 API는 볼륨 간 복사 옵션이 필요하다. 로컬 장비에서는 파일시스템 드라이브가 `C:`만 확인되어 실제 교차 볼륨 적용을 실행하지 않았다. [Python os.replace](https://docs.python.org/3/library/os.html#os.replace) · [Microsoft MoveFileExW](https://learn.microsoft.com/en-us/windows/win32/api/winbase/nf-winbase-movefileexw)
- **반증 확인** 백업이 설치본과 같은 폴더에 있고 교체 실패 시 롤백하는 점을 확인했다. 재시도는 같은 경로에서 같은 이동을 반복하므로 볼륨 차이를 해소하지 않는다.
- **호출/영향 범위** CodeGraph의 GUI `_apply_and_restart → launch_update_helper`와 자식 `_run_apply_update → apply_staged_update`에 해당한다.
- **권장 수정 방향** 기존 EXE를 옮기기 전에 새 파일을 대상 볼륨의 임시 경로에 복사하고 크기·해시를 다시 검증한다. 이후 같은 볼륨 안에서만 교체한다.
- **필요한 회귀 테스트** 스테이징과 치환 대상을 서로 다른 NTFS 볼륨에 배치한다. 성공 시 새 버전이 실행되어야 한다. 대상 볼륨 복사 실패 시 이전 EXE가 원위치에 유지되어야 한다.

### [ISSUE-007] 필수 pywin32 기능이 없어도 배포 스모크가 성공

- **위치** [app._run_smoke](hwpmate/app.py#L229), [apply_staged_update](hwpmate/services/update_installer.py#L528), [릴리스 워크플로](.github/workflows/release.yml#L59)
- **우선순위** Medium
- **신뢰도** Confirmed
- **문제** `PYWIN32_AVAILABLE=False`를 JSON에 표시하면서 스모크의 성공 상태와 종료 코드를 그대로 유지한다. 릴리스와 자동 업데이트의 통과 여부는 종료 코드로 결정된다.
- **발생 조건** EXE 부팅은 되지만 COM에 필요한 pywin32 모듈을 가져올 수 없다. cryptography, 업데이트 모듈 및 번들 DLL 무결성 검사는 통과한다.
- **영향** 일반 GUI 시작이나 변환이 실패하는 빌드가 스모크 게이트를 통과할 수 있다. 현재 배포 파일에 누락이 있는지는 미검증이다.
- **근거** 실제 `_run_smoke`에서 pywin32 가용성만 False로 모의하자 `status=ok`, 종료 코드 0을 확인했다.
- **반증 확인** 일반 GUI와 CLI에는 pywin32 차단 분기가 있다. 그러나 `main`은 그 분기보다 먼저 `--smoke`를 처리하며 업데이트 헬퍼와 CI는 JSON의 가용성 필드를 확인하지 않는다.
- **호출/영향 범위** CodeGraph에서 확인한 `app.main → _run_smoke`와 `apply_staged_update → subprocess.run([…, "--smoke"])`의 프로세스 경계에 해당한다.
- **권장 수정 방향** 필수 가져오기 실패를 스모크 오류로 만들고 비영 종료 코드를 반환한다. 한글 설치 및 실제 COM 내보내기 검사는 별도 체크리스트에서 유지한다.
- **필요한 회귀 테스트** pywin32 가져오기 실패를 주입하면 스모크가 0이 아닌 코드로 종료되어야 한다. 임시 EXE 업데이트 시험에서 스모크가 실패하면 이전 빌드로 롤백되어야 한다.

## 5. Potential Functional Gaps

- **Confirmed Gap — MCP 검증의 산출물 없음 상태.** 성공 항목만 순회하므로 건너뜀 또는 실패만 있는 완료 작업은 `checked=0, all_verified=true`로 응답한다. 이 응답을 임시 job으로 확인했다. API가 성공 항목만 검사한다는 문서와 합치되지만, 빈 결과를 별도 상태로 제공하면 클라이언트에서 검증 완료로 해석하는 일을 줄일 수 있다. [validator](hwpmate/mcp/validator.py#L65) · [도구 문서](docs/MCP_TOOLS.md#hwpmate_validate_artifacts-읽기)
- **Confirmed Gap — GUI·CLI의 멈춘 COM 호출에 대한 시간 제한.** GUI는 취소 상태와 확인된 소유 PID에 대한 강제 종료 절차가 있다. CLI의 작업 콜백은 항상 False이며 `KeyboardInterrupt` 처리는 Python으로 제어가 돌아와야 작동한다. MCP는 CLI 부모에서 타임아웃을 강제한다. 예약 실행 CLI에도 상위 프로세스에서 관리하는 제한 시간이 필요한지 검토할 수 있다. [CLI 실행](hwpmate/app.py#L487) · [MCP 타임아웃](hwpmate/mcp/runner.py#L165)
- **Likely Gap — 폴더 스캔 오류 요약.** 재귀 스캔에 사용하는 `os.walk`에는 `onerror`가 없고, 비재귀 스캔 오류는 디버그 로그에 남기는 경로가 있다. 읽지 못한 하위 폴더가 있는 배치에서 사용자에게 접근 실패를 건수로 보여주는 기능이 없다. GUI는 이미 모은 입력의 사전 점검을 수행하며, 이 문제는 작업 목록에 들어오지 못한 항목에 해당한다. 실제 ACL 실패는 별도 검증이 필요하다. [iter_supported_files](hwpmate/path_utils.py#L168)
- **추정 — HWP 임시 출력 경로의 길이.** 사전 점검은 최종 출력 경로를 기준으로 하고 HWP 변환은 `.hwpmate-…` 임시 하위 폴더를 추가한다. 확장 경로 후보가 있어도 COM 버전별 동작이 다를 수 있으므로 Windows 길이 경계의 실제 HWP 출력 확인이 필요하다. [사전 점검](hwpmate/ui/dialogs/preflight.py#L228) · [HWP 임시 저장](hwpmate/services/hwp_converter/converter.py#L611)

## 6. Documentation Mismatches

- README 테스트 배지는 390개 통과로 표시한다. 현재 커밋의 로컬 기본 실행에서는 411개가 통과했다. 본문의 ‘380개 이상’은 여전히 맞는다. [README 배지](README.md#L9)
- README는 `--smoke`를 필수 의존성 무결성 점검으로 소개하지만 pywin32가 불가용해도 성공할 수 있다. 현재 스모크가 COM 연결이나 실제 변환까지 수행하는 것처럼 읽힐 수 있는 예시 설명도 범위를 명확히 해야 한다. [README CLI](README.md#L151) · [스모크 구현](hwpmate/app.py#L229)
- README의 MCP ‘단일 worker’는 서버 인스턴스 안에서 성립한다. 동일 사용자 기본 작업 디렉터리를 공유하는 복수 stdio 서버의 동시 실행 조건과 복구 제약이 설명에 빠져 있다. [README MCP](README.md#L183) · [MCP 보안 문서](docs/MCP_SECURITY.md#L33)
- README는 CLI가 GUI나 다른 CLI 실행 중 오류 코드 1로 종료한다고 설명한다. 실제 변환 작업이 없는 건너뜀 전용 경로는 잠금을 확인하기 전에 리포트를 저장하고 0으로 종료한다. 이 경로는 COM을 사용하지 않으므로 동작 자체는 합리적이다. [README CLI](README.md#L160) · [CLI 조기 반환](hwpmate/app.py#L446)

## 7. Recommended Fix Plan

### Phase 1 — Immediate

1. ISSUE-001의 PDF 두 엔진을 임시 출력과 검증 후 교체 방식으로 바꾼다. 성공, 실패, 취소, 덮어쓰기 충돌에 대해 최종 경로의 바이트를 검사한다.
2. ISSUE-002의 MCP 작업 디렉터리 소유권을 프로세스 간에 조율하고, 멱등 확인과 복구를 그 경계 안에서 처리한다.
3. ISSUE-003의 승인 입력 메타데이터를 job에 포함하고 파일별 실행 직전에 확인한다.

### Phase 2 — Stability

1. ISSUE-004와 ISSUE-005에서 입출력 형식별 성공 기준을 명확히 한다. HTML 본문과 보조 파일을 구분하고 HWPX는 ZIP과 문서 구조를 검증한다.
2. ISSUE-006과 ISSUE-007에서 대상 볼륨 스테이징과 필수 의존성 스모크를 적용한다. 교체 전 실패 및 롤백을 실제 Windows 검증에 포함한다.
3. CLI 장기 정지와 폴더 스캔 실패가 사용자에게 어떻게 보고될지 정한다. 기존 GUI 재연결, 백업, 취소, MCP 타임아웃 동작과 함께 검사한다.

### Phase 3 — Structural

1. 변환·리포트·MCP 검증이 산출물 역할과 검증 결과를 공유하도록 한다. 기존 JSON 리포트와 작업 기록을 읽는 경로는 호환성을 유지한다.
2. Windows 실제 한글과 폐기 가능한 배포 VM에서 사용할 고정 샘플과 기대 결과를 둔다. 지원 한글 빌드와 배포 아키텍처 조합을 체크리스트에 명시한다.
3. 검증된 계약을 기준으로 README와 MCP 운영 문서를 갱신한다.

## 8. Test Recommendations

| 종류 | 입력과 조건 | 기대 결과 |
| --- | --- | --- |
| Unit | 유효한 기존 PDF에 대해 SaveAs가 잘린 출력을 만들고, PrintToPDFEx도 실패하도록 모의한다. 보존 여부를 두 엔진 우선순위로 반복한다. | 기존 PDF 바이트가 유지되고 변환은 실패한다. 유효 출력이 나왔을 때만 바뀐다. |
| Unit | 실제 HWPX, 헤더만 있는 파일, 비문서 ZIP, 손상된 문서 항목을 넣는다. HTML은 본문 단독, 리소스 단독, 본문 및 CSS/PNG를 넣는다. | 형식별 필수 구조를 갖춘 결과만 성공하고 HTML 보조 파일은 자기 역할에 맞게 검증된다. |
| Integration | GUI와 CLI에 같은 이름의 HWP/HWPX, 읽을 수 없는 입력, 이미 목표 형식인 입력, 출력 잠금을 준다. 별도로 설정 JSON을 손상시키고 리포트 폴더 쓰기를 차단한다. | 기존 원본이 유지되고 입력별 성공·실패·건너뜀 사유가 남는다. 설정은 기본값으로 복구되고 CLI 리포트 실패는 경고로 남는다. |
| End-to-End | 실제 Windows 한글에서 HWP/HWPX를 PDF, DOCX, HWP, HWPX, 다중 페이지 PNG로 변환한다. 한국어 경로, 암호 보호 문서, 모아찍기 문서 및 호환 확인 창을 포함한다. | 유효 포맷을 재개방할 수 있고 PDF·이미지 페이지 수가 맞는다. 비밀번호 문서는 이유가 기록되고, 자동 응답은 대상 PID에만 적용된다. |
| End-to-End | 실제 stdio에서 미리보기·호스트 승인·제출·결과 조회·검증을 한 번 수행하고, 이어서 미승인·만료 계획 입력을 시도한다. | 승인된 결과만 출력되고, 나머지는 계약된 오류와 함께 CLI 실행 없이 끝난다. |
| Concurrency | 동일 job 디렉터리의 MCP 서버 두 개가 같은 키로 제출하도록 실행한다. 별도 작업에서 첫 CLI가 대기하는 동안 두 번째 입력을 변경한다. | 같은 키에는 하나의 job이 존재하고 다른 서버가 활성 작업을 복구 처리하지 않는다. 수정된 두 번째 입력은 실행 전에 stale로 표시된다. |
| Regression | 기존 HWP/HWPX 출력 경로와 열린 별도 한글 편집기를 둔 상태에서 COM 연결 끊김, 배치 중 취소, 부모 프로세스 종료를 주입한다. | 원본과 기존 한글 문서는 유지된다. 복구 가능하면 현재 파일을 한 번 재시도하고, 불가하면 남은 작업 상태가 확정된다. 일반 편집기에는 창 제어·종료를 하지 않는다. |
| Platform-specific | Windows 10/11, 지원 x64/ARM64 배포, 실제 한글 버전별로 260자 전후 경로와 HWP 임시 출력 경로를 시험한다. 별도 볼륨 EXE, 모의 필수 모듈 누락, 스모크 실패를 배포 VM에서 검증한다. | 지원 경로는 정상 처리되고 차단 경로는 명시적으로 안내한다. 다른 볼륨에서도 교체가 되며, 스모크 실패 시 이전 빌드가 재실행된다. |
| Platform-specific | Linux/macOS에서 MCP 조회 도구를 열고 변환 제출을 시도한다. | 지원 여부가 일관되게 표시되고, 변환 시 `PLATFORM_UNSUPPORTED`를 반환한다. |

## 9. Final Assessment

| 평가 항목 | 판정 | 근거 |
| --- | --- | --- |
| Functional Correctness | Needs Work | 공통 경로와 정상 변환은 폭넓게 테스트되어 있으나 HTML/HWPX 성공 판정과 MCP의 승인 일치성에 결함이 있다. |
| Runtime Stability | Needs Work | COM 재연결·정리·재시도 방어는 있으나 복수 MCP 인스턴스가 같은 디스크 상태를 조율하지 못한다. |
| Data Integrity | High Risk | PDF 덮어쓰기 실패 시 이전 산출물을 잃을 수 있다. 기본 충돌 회피와 원본 HWP/HWPX 보호가 영향 범위를 줄인다. |
| Error Resilience | Needs Work | 실패 집계, 원자적 쓰기, 업데이트 롤백을 제공한다. 산출물 검증과 릴리스 스모크가 일부 실제 실패를 성공으로 남길 수 있다. |
| Cross-platform Robustness | Acceptable | Windows 전용 범위를 명시하고 MCP는 변환 시 플랫폼을 확인한다. Windows 볼륨·권한·한글 버전 차이와 비Windows 진단은 추가 검증이 필요하다. |
| Test Confidence | Acceptable | 411개 기본 테스트 통과와 pyright 오류 0건을 확인했다. 실제 COM 및 폐기형 배포 VM 검증은 이번 실행에 포함되지 않았다. |

**실제로 먼저 수정할 문제 3개**

1. PDF를 임시 파일에서 검증한 뒤 최종 경로에 반영해 실패 시 이전 산출물을 보존한다.
2. MCP 작업 디렉터리의 소유권과 멱등 처리를 조율해 복수 서버의 중복 접수 및 활성 작업 복구를 막는다.
3. MCP가 승인 후 변경된 입력을 CLI 실행 전에 감지하고 재승인을 요청하도록 한다.

### 개선 적용 현황 (2026-12-01)

| 감사 항목 | 적용 내용 |
| --- | --- |
| ISSUE-001 | 두 PDF 엔진이 서로 다른 임시 파일에 저장한다. 검증과 취소·충돌 확인을 거친 파일만 최종 경로로 옮긴다. |
| ISSUE-002·003 | stdio 서버는 작업 폴더 잠금을 획득한 뒤 이력을 로드한다. 제출 시 입력의 크기와 수정 시각을 저장하고 파일별 CLI 실행 직전에 다시 확인한다. |
| ISSUE-004·005 | HTML 성공에 새로 생성되거나 갱신된 본문이 필요하다. JSON은 본문과 보조 파일 역할을 기록한다. 공통 HWPX 검증은 ZIP과 본문 구조를 확인하며, MCP는 검증 대상 없음 상태를 별도로 반환한다. |
| ISSUE-006·007 | 볼륨이 다르면 기존 EXE를 옮기기 전에 대상 볼륨에 임시 복사하고 서명된 매니페스트의 크기·해시를 재확인한다. pywin32 로드 실패는 스모크와 배포 검증을 실패시킨다. |
| 기능 공백과 검증 문서 | CLI에 선택적 `--timeout`을 추가했다. GUI·CLI는 읽지 못한 스캔 경로의 건수와 예시를 표시한다. HWP 임시 경로를 줄이고 길이 경고를 남긴다. 합성 문서 생성 명령과 지원 환경별 점검 항목을 [체크리스트](HWP_COM_SMOKE_TEST_CHECKLIST.md)에 추가했다. |

- Windows ARM64 소스 환경과 한글 2022 `12.0.0.4645`에서 합성 문서를 만들어 검증했다. PDF 양쪽 엔진, HWP를 포함한 전체 출력 형식, 한글 경로에서의 CLI `--timeout` 정상 완료, HWP의 250·259·260자 경로 출력을 확인했다. 긴 HWP 경로에서는 COM SaveAs 실패 뒤 기존 GetTextFile 복구로 성공했다. COM 초기화는 현재 사용자 보안 모듈 레지스트리 등록과 앱 진단 로그 기록을 수행했다.
- 전체 pytest는 **426개 통과, 1개 건너뜀**이었다. 건너뛴 1개는 심볼릭 링크 생성 권한이 필요했다. 마지막 변환기·GUI 변경 후 관련 테스트 81개를 다시 통과했고, `pyright .`과 변경 파일 Ruff 검사도 통과했다.
- 실제 볼륨 간 EXE 교체와 롤백은 폐기 가능한 Windows VM과 두 볼륨이 필요하다. 이번에는 대상 볼륨 복사 흐름과 복사본 불일치 시 기존 EXE 보존을 모의했다. 관리자 GUI와 Linux/macOS 런타임은 이 환경에서 미검증이다.
