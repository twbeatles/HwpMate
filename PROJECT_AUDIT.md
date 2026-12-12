# Project Audit

감사일 2026-12-02 · 기준 커밋 **4419535** · HwpMate **v9.2.6**

## 1. Executive Summary

HwpMate의 GUI·CLI는 작업 실행기와 COM 변환기를 공유한다. MCP는 같은 CLI를 호출하고, 자동 업데이트는 서명과 파일 무결성을 확인한 뒤 실행 파일을 교체한다. 기본 테스트 427개와 타입 검사를 통과했다. 전체 위험도는 **Needs Work**다. 남은 문제는 기존 산출물을 교체할 때와 디스크 쓰기에 실패했을 때 집중된다.

| 우선순위 | 신뢰도 | 먼저 볼 문제 |
| --- | --- | --- |
| High | Confirmed | [ISSUE-001](#issue-001-이미지-덮어쓰기가-이전-산출물을-훼손하거나-이전-페이지를-남김) — 이미지 덮어쓰기 실패 시 이전 페이지가 훼손될 수 있고, 성공해도 새 문서에 없는 페이지가 남는다. |
| Medium | Confirmed | [ISSUE-002](#issue-002-mcp-작업-기록-저장-실패가-접수-상태를-남김) — 접수 기록 저장에 실패하면 실행 큐에 없는 작업이 메모리에 남아 후속 제출에 영향을 준다. |
| Medium | Confirmed | [ISSUE-003](#issue-003-업데이트-결과-기록에-실패하면-앱을-다시-실행하지-않음) — 업데이트 적용이나 롤백을 마쳐도 결과 JSON 쓰기에 실패하면 앱이 다시 열리지 않는다. |
| Medium | Confirmed | [ISSUE-004](#issue-004-mcp-보존-기간-만료-후에도-파일별-보고서와-로그가-남음) — MCP 보존 기간이 지나도 작업별 내부 파일이 계속 쌓인다. |

기존 이미지 산출물의 바이트 손실은 모의 COM의 부분 저장으로 재현했다. 같은 실험에서 입력 문서의 바이트는 유지됐다. 먼저 페이지 단위 출력을 검증한 뒤 교체하도록 바꾸고, 이어서 MCP 접수와 업데이트 재실행에서 디스크 오류를 처리해야 한다.

## 2. Project Understanding

한컴오피스 한글의 COM 인터페이스로 HWP/HWPX를 PDF, DOCX, HWP/HWPX, HTML, ODT, TXT, RTF, PNG/JPG/BMP/GIF로 일괄 변환하는 Windows 10/11 도구다. GUI·CLI는 PySide6, pywin32, cryptography, olefile에 의존한다. MCP SDK는 별도 런타임 의존성이다. PyInstaller 배포는 관리자 권한을 요청하는 단일 EXE에 한글 파일 접근 보안 DLL과 HWP 저장 유지 모듈을 포함한다. 저장 유지 모드는 지정한 한글 2022 빌드의 실행 파일 해시를 검사한다. [README](README.md) · [Claude 지침](claude.md) · [Codex 지침](AGENTS.md) · [런타임 의존성](requirements.txt) · [MCP 의존성](requirements-mcp.txt) · [빌드 설정](hwp_converter.spec)

| 기능 | 진입점 → 검증·처리 → 저장·결과 |
| --- | --- |
| GUI 변환 | [루트 스크립트](hwptopdf-hwpx_v4.py) → [bootstrap](hwpmate/bootstrap.py) → [app.main](hwpmate/app.py#L642) → 관리자·단일 인스턴스 확인 → 파일/폴더 선택과 스캔 → [변환 컨트롤러](hwpmate/ui/main_window_controllers/conversion/controller.py#L417) → 작업 계획·사전 점검 → [변환 워커](hwpmate/workers/conversion_worker/worker.py#L82) → 완료 시그널·결과 창·CSV/JSON/TXT. |
| CLI 변환 | [app.main](hwpmate/app.py#L642) → [입력 경로·형식 검증과 계획](hwpmate/app.py#L378) → 변환이 있을 때 단일 인스턴스 잠금·COM 초기화 → 공통 실행기 → 리포트·종료 코드. [시간 제한 분기](hwpmate/app.py#L586)는 자식 CLI를 감독하고 기한 초과 시 기록된 소유 PID를 기준으로 정리한다. |
| 공통 변환 | [TaskPlanner](hwpmate/services/task_planner.py#L33) → [execute_task](hwpmate/workers/conversion_worker/task_runner.py#L111) → 선택적 백업·실행 시점 출력 충돌 검사 → [HWPConverter](hwpmate/services/hwp_converter/converter.py#L352) → COM Open·SaveAs 또는 PDF 전용 인쇄 → 산출물 검사·Clear(1) → 감사 필드·재시도·성공/실패/건너뜀/취소 집계. |
| MCP | [python -m hwpmate.mcp](hwpmate/mcp/__main__.py) → [stdio 및 작업 디렉터리 잠금](hwpmate/mcp/server.py#L216) → [미리보기·경로 정책·쿼터](hwpmate/mcp/planner_adapter.py#L206) → 승인 토큰·멱등 키 → [작업 매니저](hwpmate/mcp/jobs.py#L287) → 파일별 경로·변경 여부 확인 → [CLI 자식 프로세스](hwpmate/mcp/runner.py#L165) → 상태·결과 조회와 [산출물 검증](hwpmate/mcp/validator.py). |
| 자동 업데이트 | [업데이트 컨트롤러](hwpmate/ui/main_window_controllers/update.py#L115) → HTTPS 요청·버전·만료·Ed25519 서명 검사 → 크기·SHA-256 확인 후 스테이징 → 유휴 상태 확인·헬퍼 시작 → 부모 종료 대기 → [EXE 교체·스모크·롤백](hwpmate/services/update_installer.py#L471) → 결과 JSON 및 앱 재실행. |
| HWP 저장 유지 | GUI 메뉴·파일 문맥 메뉴 또는 CLI 옵션 → [설치본·실행 중인 편집기 확인](hwpmate/services/hwp_save_hook.py#L179) → DLL 검증·캐시 → 한글 시작 → [세션 로그](hwpmate/services/hwp_save_hook.py#L38)로 모듈 적용 확인. |

데이터는 로컬 파일에 저장한다. GUI 설정은 홈 디렉터리의 JSON, 문서 백업은 원본 옆 backup/에 저장한다. MCP 계획은 메모리에 있고, 접수 기록과 멱등 인덱스는 작업 폴더의 JSON에, CLI 리포트·로그·소유 PID 기록은 작업별 하위 폴더에 저장한다. 업데이트는 별도 스테이징과 설치 폴더의 백업을 사용한다. DB, SQL, DB 마이그레이션은 감사 대상 경로에서 사용하지 않는다. 설정과 리포트의 임시 파일 교체는 파일 하나의 불완전한 쓰기를 줄인다. GUI 입력 잠금, GUI·CLI 인스턴스 잠금, MCP 작업 폴더 잠금은 각 실행 경로의 경합을 제어한다. [설정](hwpmate/config_repository.py#L166) · [리포트](hwpmate/ui/dialogs/atomic_io.py) · [변환 잠금](hwpmate/app_instance.py#L24) · [MCP 저장](hwpmate/mcp/jobs.py#L133)

## 3. Audit Coverage & Limitations

| 조사 영역 | 확인한 동작과 경계 |
| --- | --- |
| GUI·CLI | CodeGraph MCP로 GUI의 사용자 입력·사전 점검·워커와 CLI의 분기가 공통 execute_task로 합류하는 경로를 추적했다. 작업 충돌 처리, 백업, 스캔 오류 전달, 출력 검증, 결과 파일 저장 및 취소·종료를 확인했다. |
| COM·Windows | SaveAs 인자 폴백, PDF 엔진 폴백, HWP/PDF 임시 산출물, HWPX/HTML/이미지 판정, COM 연결 끊김 후 재연결과 재순환, PID 범위 내 창 제어와 종료를 확인했다. COM 호출 내부 동작 및 Win32 대화상자 시점은 자동 테스트의 대역과 별개다. |
| MCP | CodeGraph MCP로 create_server → JobManager.submit → _run_job → _execute → run_cli와 결과 검증 경로를 추적했다. 허용 루트·UNC/reparse 정책·입력 파일 쿼터·승인·멱등성·단일 worker·복구·보존 정책과 shell=False 실행을 검토했다. 사용자 승인 UI는 MCP 호스트의 책임이다. |
| 업데이트·편집기·설정 | 서명 확인·네트워크 요청 제한·스테이징·헬퍼·교체·롤백 및 재실행 순서를 추적했다. 설정 보정·저장, 저장 유지 모드의 설치본 검사·프로세스 시작·로그 판정을 확인했다. |

- **기본 테스트** Windows 11 AMD64, 일반 권한, Python 3.15.2, PySide6 6.12.0, QT_QPA_PLATFORM=offscreen에서 **427 passed, 17 warnings, 120.92초**. 명령은 python -m pytest -p no:cacheprovider였다. 요약의 17개는 설치된 LangSmith 플러그인의 Python 폐기 예정 API 경고였고, 실행 시작 시 pytest-asyncio 기본 설정 경고도 있었다. [테스트 설정](pytest.ini)
- **타입 검사** pyright .은 오류·경고·노트 각각 0건이다. [타입 설정](pyrightconfig.json)
- **추가 실행** 합성 바이트 파일의 한글 이름을 입력으로 소스 CLI를 실행해 동일 형식 건너뜀 1건, JSON 리포트, 원래 입력 바이트 보존과 종료 코드 0을 확인했다. 소스 --smoke는 pywin32·cryptography·저장 유지 DLL 검사와 종료 코드 0을 반환했다. 네 이슈는 임시 파일과 모의 COM·프로세스 또는 저장 실패 주입으로 검증했다. 프로브는 표준 입력에서 실행했다. 기본 테스트에는 stdio 프로토콜 및 모의 CLI 변환이 포함된다. 기본 테스트 과정에서 기본 앱 진단 로그에 항목이 기록될 수 있다. [스모크 진입점](hwpmate/app.py#L241) · [stdio 통합 테스트](tests/mcp/test_stdio_live.py)
- **환경 제한** com_real, gui_real, release_vm은 기본 마커 정책에 따라 실행 범위에서 제외했다. 실제 한글 변환·관리자 GUI·Win32 드롭과 대화상자·물리/가상 프린터·새 EXE 빌드 및 교체·두 물리 볼륨·라이브 GitHub 다운로드·Linux/macOS 실행은 미검증이다. 실제 사용자 문서나 배포 EXE를 실험 대상으로 사용하지 않았다. [실환경 확인 절차](HWP_COM_SMOKE_TEST_CHECKLIST.md)
- **CodeGraph 범위** MCP 인덱스를 우선 사용했다. 반환 길이 때문에 생략된 함수, 문서·워크플로, 테스트 조건과 Qt 시그널·COM·자식 프로세스 경계는 필요한 범위에서 직접 읽고 실행 결과와 대조했다. 동명 심벌이 검색된 legacy 경로는 현행 진입점에서 제외된다.

이전 감사의 주요 조치도 다시 확인했다. PDF 스테이징, stdio 작업 폴더 잠금, 파일별 실행 전 크기·수정 시각 검사, HTML 본문·리소스 검증, HWPX 구조 검사, 다른 볼륨에서의 업데이트 복사·재검증, pywin32 누락 시 스모크 실패는 현행 코드와 기본 테스트에 반영돼 있다. 볼륨 간 실제 EXE 교체는 위 실환경 제한에 해당한다. [직전 개선 커밋](https://github.com/twbeatles/HwpMate/commit/5562168)

## 4. High-Risk Issues

### [ISSUE-001] 이미지 덮어쓰기가 이전 산출물을 훼손하거나 이전 페이지를 남김

- **위치** TaskPlanner._blocks_output_path, HWPConverter._convert_file_impl, remove_new_attempt_artifacts. [경로 정책](hwpmate/services/task_planner.py#L283) · [변환기](hwpmate/services/hwp_converter/converter.py#L673) · [실패 산출물 정리](hwpmate/services/hwp_converter/artifact_snapshot.py#L126)
- **우선순위** High
- **신뢰도** Confirmed
- **문제** 이미지 SaveAs는 최종 폴더에 직접 쓴다. 실패해도 이미 바뀐 기존 페이지는 복원되지 않는다. 페이지가 줄어든 문서를 성공적으로 다시 변환할 때는 변경된 페이지만 결과에 포함하고 이전의 추가 페이지는 출력 폴더에 남긴다.
- **발생 조건** GUI에서 기존 파일 덮어쓰기를 켜거나 CLI에서 --overwrite를 사용하고, 동일한 출력 이름의 기존 페이지가 있는 상태에서 이미지로 변환한다. 부분 쓰기 뒤 실패하거나, 기존보다 페이지 수가 적은 문서를 새로 저장할 때 각각 나타난다.
- **영향** 재시도 후에도 실패하면 기존 페이지의 바이트를 잃을 수 있다. 성공했어도 폴더의 이미지를 이름순으로 전송하거나 묶으면 이전 문서의 페이지가 섞인다.
- **근거** 임시 폴더의 doc001.png와 doc002.png를 준비한 뒤 공통 execute_task에 페이지를 쓰는 모의 COM을 연결했다. 첫 페이지만 쓰고 True를 반환한 경우 성공 및 리포트 1개, 디스크에는 이전 두 번째 페이지가 남았다. 첫 페이지를 변경하고 False를 반환한 경우 변환 실패와 변경된 첫 페이지가 함께 남았다. 두 경우 모두 원본은 보존됐다.
- **반증 확인** 기본 충돌 회피와 MCP의 덮어쓰기 금지는 기존 페이지에 대한 쓰기를 피한다. 명시적인 덮어쓰기에서는 첫 보호가 해제된다. 스냅샷은 변경 감지에 쓰이며 이전 바이트를 저장하지 않는다. 실패 정리는 새 경로만 제거하고, 원본 문서 백업은 기존 이미지 산출물을 포함하지 않는다. PDF/HWP의 스테이징은 이미지 분기에 적용되지 않는다.
- **호출/영향 범위** CodeGraph의 GUI ConversionWorker.run 및 CLI _run_cli_conversion → execute_task → HWPConverter._convert_file_impl. PNG에서 재현했고 같은 이미지 산출물 정책을 JPG/BMP/GIF가 공유한다. [공통 작업 실행기](hwpmate/workers/conversion_worker/task_runner.py#L111) · [이미지 정책](hwpmate/services/artifact_policy.py#L11)
- **권장 수정 방향** 각 시도의 페이지 묶음을 임시 위치에서 생성·검증하고, 최종 반영 중 실패할 때 이전 묶음을 복구한다. 성공한 교체에서 빠진 이전 페이지는 해당 묶음의 소유 경로를 확인한 뒤 정리한다.
- **필요한 회귀 테스트** 기존 2페이지에서 1페이지로 줄인 경우 출력과 리포트가 일치해야 한다. 첫 페이지 쓰기 후 실패, 취소, 두 번째 파일 반영 실패를 주입하면 기존 두 페이지와 관련 없는 이웃 파일이 보존돼야 한다.

### [ISSUE-002] MCP 작업 기록 저장 실패가 접수 상태를 남김

- **위치** JobManager.submit, JobManager._persist, hwpmate_submit_conversion. [접수](hwpmate/mcp/jobs.py#L287) · [저장](hwpmate/mcp/jobs.py#L156) · [도구 진입점](hwpmate/mcp/server.py#L83)
- **우선순위** Medium
- **신뢰도** Confirmed
- **문제** 접수 함수는 작업 JSON을 커밋하기 전에 메모리의 _records에 작업을 등록한다. 저장이 실패하면 호출은 예외로 끝나지만 작업은 메모리에 queued 상태로 남고 활성 작업이나 실행 큐에 연결되지 않는다.
- **발생 조건** 접수 시 작업 폴더가 일시적으로 쓰기 불가하거나 작업 JSON의 임시 파일 교체가 실패한다.
- **영향** 저장 장애가 사라져도 같은 키로 수정된 계획을 제출하면 멱등 충돌로 거부된다. 원래 계획으로 재시도할 경우 새 작업 하나가 시작되지만 첫 기록은 서버 메모리에 남는다.
- **근거** 임시 MCP 작업 저장소에서 최초 JSON 교체에 PermissionError를 주입했다. 실행 큐와 활성 작업 없이 메모리에 queued 기록 하나가 남았다. 저장 장애 해제 후 동일 키의 다른 계획은 IDEMPOTENCY_CONFLICT를 반환했고, 동일 계획은 새 작업으로 한 번 접수됐지만 기존 기록과 임시 파일은 남았다.
- **반증 확인** 원자적 파일 교체는 최종 JSON을 보호하지만 메모리의 삽입을 되돌리지 않는다. 스레드·프로세스 잠금은 처리 순서를 직렬화하며 오류 시 상태를 복원하지 않는다. 도구 핸들러는 McpError만 제품 오류 응답으로 매핑한다. SDK가 예외를 받아도 JobManager의 메모리 상태는 그대로다.
- **호출/영향 범위** CodeGraph의 hwpmate_submit_conversion → JobManager.submit → _persist → _start_locked 또는 대기 큐. 같은 stdio 서버의 후속 제출에 영향을 준다.
- **권장 수정 방향** 최초 작업 기록이 저장된 뒤에 메모리·멱등성·대기열에 공개하거나, 저장 실패 시 변경을 철회한다. 쓰기 실패를 안정적인 제품 오류 코드로 보고한다.
- **필요한 회귀 테스트** 빈 큐와 이미 작업 중인 큐에서 각각 임시 파일 생성·최종 교체를 실패시킨다. 실패한 접수에는 실행과 메모리 기록이 없어야 하며, 장애 해제 뒤 같은 키를 한 번만 접수하고 재전송은 같은 ID를 반환해야 한다.

### [ISSUE-003] 업데이트 결과 기록에 실패하면 앱을 다시 실행하지 않음

- **위치** app._run_apply_update, app._relaunch, write_update_result. [헬퍼 처리](hwpmate/app.py#L295) · [재실행](hwpmate/app.py#L286) · [결과 기록](hwpmate/services/update_installer.py#L234)
- **우선순위** Medium
- **신뢰도** Confirmed
- **문제** 정상 설치와 롤백 완료 모두 결과 JSON을 쓰고 나서 앱을 다시 실행한다. 결과 쓰기 예외는 해당 분기 안에서 처리되지 않아 재실행까지 도달하지 않는다.
- **발생 조건** EXE 교체 또는 롤백은 끝났지만 결과 디렉터리의 권한, 용량, 공유 잠금 등의 문제로 결과 JSON을 기록할 수 없다.
- **영향** 업데이트를 시작한 기존 창은 이미 닫혀 있다. 사용자는 자동으로 새 창을 보거나 롤백 안내를 받지 못하고 설치 위치에서 앱을 다시 열어야 한다.
- **근거** 헬퍼 분기를 호출해 교체 성공과 명시적인 rolled_back 상태를 각각 모의하고, 결과 쓰기에 PermissionError를 주입했다. 두 분기에서 예외가 호출부까지 전파됐고 재실행 호출 횟수는 0이었다. 실제 EXE는 교체하지 않았다.
- **반증 확인** 설치 단계의 검증과 롤백은 실행 파일의 상태를 보호한다. 결과 기록은 해당 처리가 끝난 뒤 실행되며 자체 원자 쓰기가 성공을 보장하지 않는다. GUI는 헬퍼 실행 후 닫히므로 그 자리에서 쓰기 오류를 사용자에게 안내할 수 없다.
- **호출/영향 범위** CodeGraph의 UpdateController → launch_update_helper → app.main의 --apply-update 분기 → _run_apply_update → write_update_result / _relaunch. GUI 자동 업데이트 경로에 해당한다.
- **권장 수정 방향** 설치 상태 보고와 실행 재개를 독립된 단계로 처리한다. 결과 저장에 실패해도 온전한 설치본은 다시 실행하고 결과 기록 또는 프로세스 시작 실패를 진단할 수 있게 한다.
- **필요한 회귀 테스트** 교체 성공·롤백 성공에 대해 결과 쓰기 실패를 한 번씩 주입하고 재실행 호출이 각각 한 번 이루어지는지 확인한다. 롤백 자체가 실패한 경우에는 이를 성공으로 보고하거나 손상 상태의 EXE를 재실행하지 않아야 한다.

### [ISSUE-004] MCP 보존 기간 만료 후에도 파일별 보고서와 로그가 남음

- **위치** JobManager._cleanup_retention, JobManager._execute, runner.run_cli. [보존 정리](hwpmate/mcp/jobs.py#L229) · [파일별 저장](hwpmate/mcp/jobs.py#L413) · [CLI 로그](hwpmate/mcp/runner.py#L165)
- **우선순위** Medium
- **신뢰도** Confirmed
- **문제** 재시작 시 만료된 작업에서 최상위 JSON과 색인 항목은 정리되지만 작업별 하위 디렉터리의 리포트·로그·PID 기록은 계속 남는다.
- **발생 조건** MCP에서 변환을 실행하고 작업 보존 기간이 지난 뒤 같은 저장소로 서버를 다시 시작한다. 장기 실행 프로세스에서 정리가 시작 시점에만 수행되는 점도 보존 지연을 늘린다.
- **영향** 오래된 작업이 상태 조회에서 사라진 뒤에도 입력·출력 경로가 포함된 내부 파일이 로컬 디스크에 남을 수 있고, 작업량에 따라 디스크 사용량이 누적된다.
- **근거** 만료된 종료 작업과 파일별 리포트를 임시 저장소에 작성한 뒤 새 JobManager를 만들었다. 최상위 JSON은 없어지고 해당 하위 리포트는 남았다. 현재 보존 테스트는 레코드 및 최상위 임시 파일을 확인한다. [기존 테스트](tests/mcp/test_job_lifecycle.py#L299)
- **반증 확인** 파일별 로그 크기 제한은 파일 수와 하위 리포트의 수명을 제한하지 않는다. 인덱스 재구성과 작업 폴더 잠금은 동작하지만 하위 디렉터리를 지우는 호출은 이 만료 경로에 없다.
- **호출/영향 범위** CodeGraph의 run_stdio → create_server → JobManager 초기화 → _cleanup_retention. _execute와 run_cli가 생성한 내부 파일에 해당한다.
- **권장 수정 방향** 작업 폴더 안에서 해당 작업의 소유권이 확인된 내부 파일에 보존 정책을 적용한다. 정리에 실패하면 다음 기회에 다시 처리할 수 있도록 기록을 남기고, 원본이나 사용자 출력 폴더는 정리 대상에서 제외한다.
- **필요한 회귀 테스트** 만료·신규·실행 중 작업과 각각의 하위 파일을 만든다. 만료 작업의 내부 파일·메타데이터·색인만 정리되고, 사용자 출력·신규 작업·실행 중 기록은 그대로여야 한다.

## 5. Potential Functional Gaps

- **Confirmed Gap — PDF 완결성 검사.** 변환기는 최소 크기와 PDF 헤더를 확인한다. MCP는 비어 있지 않은 산출물의 헤더를 확인한다. 내용의 끝부분이나 구조가 완결됐는지까지 확인할 수 없다. 현재의 매직 검사 정책에 더해 실제 PDF를 열 수 있어야 하는 업무에서 필요한 검증 수준을 정할 수 있다. 실제 한글이 잘린 PDF를 반환하는 조건은 이번 감사에서 확인하지 않았다. [PDF 검사](hwpmate/services/hwp_print_settings/pdf_export.py#L31) · [MCP 검사](hwpmate/mcp/validator.py)
- **Confirmed Gap — CLI 시간 초과 후 완료 목록 복구.** 상위 프로세스가 제한 시간에 자식 CLI를 종료하면 이미 게시된 출력은 남고 최종 리포트는 없을 수 있다. 예약 작업에서 재시작 시 정확히 이어서 처리하려면 완료 단위 저장이 필요하다. 현재 제한은 README에 명시돼 있다. [CLI 시간 제한](hwpmate/app.py#L586) · [README](README.md#cli)
- **Likely Gap — 관리자·한글 버전별 배포 검증.** 현재 CI·릴리스 스모크는 Qt/COM 대역 및 의존성 로드를 검증한다. Windows/한글 버전별 실제 레이아웃, 다중 페이지 이미지, 관리자 드롭, 프린터 사용 가능 여부를 대표 환경에서 정기 검증하면 릴리스 회귀를 더 빨리 찾을 수 있다. [CI](.github/workflows/ci.yml) · [릴리스](.github/workflows/release.yml) · [실환경 체크리스트](HWP_COM_SMOKE_TEST_CHECKLIST.md)

## 6. Documentation Mismatches

- README는 업데이트 검증 실패 후 이전 버전을 다시 실행한다고 안내한다. 롤백은 완료했어도 결과 파일 쓰기에 실패하면 재실행이 생략된다. [README](README.md#features) · [헬퍼](hwpmate/app.py#L313)
- README의 파일 유실 해결 표현은 이미지 덮어쓰기에서 기존 페이지가 바뀐 뒤 실패한 재현 결과와 맞지 않는다. 레이아웃과 글꼴의 100% 보존 표현도 호환성 확인 창과 PDF 용지/모아찍기 제한을 안내하는 같은 문서의 설명보다 넓다. [주요 특징](README.md#features) · [FAQ](README.md#faq)
- MCP 보안 문서는 내부 작업 기록·로그·리포트의 위치에 이어 종료된 기록을 기본 7일 후 정리한다고 설명한다. 실행 시점은 서버 시작이고 정리 범위는 레코드·색인과 최상위 임시 파일이다. 내부 로그와 파일별 리포트가 남는 현재 범위를 명시할 필요가 있다. [MCP 보관 설명](docs/MCP_SECURITY.md#L49) · [정리 구현](hwpmate/mcp/jobs.py#L229)
- claude.md와 AGENTS.md는 페이지 파일의 접미어로 구분자 없음 또는 밑줄만 열거한다. 공통 이미지 정책의 정규식은 하이픈도 허용한다. 한글이 하이픈 형태를 실제로 생성하는지는 미검증이다. [Claude 지침](claude.md) · [Codex 지침](AGENTS.md) · [정규식](hwpmate/services/artifact_policy.py#L19)

## 7. Recommended Fix Plan

### Phase 1 — Immediate

- ISSUE-001의 이미지 산출물 교체를 먼저 수정한다. 검증된 페이지 묶음의 게시와 기존 결과의 복구를 함께 검증한 뒤 덮어쓰기를 배포한다.

### Phase 2 — Stability

- ISSUE-002에서 디스크 커밋과 접수 공개 순서를 정리하고, 실패 후 같은 키의 재시도를 검증한다.
- ISSUE-003에서 업데이트 결과 기록과 재실행을 분리한다. 적용·롤백 상태에 맞는 진단을 남기고, 실행 시작 실패도 확인할 수 있게 한다.
- ISSUE-004의 보존 범위와 실행 시점을 정의하고 내부 파일 정리를 추가한다. 사용자 출력 경로에 영향을 주지 않는지 검증한다.

### Phase 3 — Structural

- 여러 파일을 내보내는 형식의 검증·게시·복구를 공통 실행기의 명확한 경계로 둔다. 이미지의 페이지 묶음과 HTML의 리소스 관계는 각 형식의 규칙으로 유지한다.
- 릴리스 검증에 대표 Windows·한글 조합과 장애 주입 시나리오를 추가한다. PDF 검사 수준과 시간 제한 이후 CLI 재개 계약은 사용자 결과의 요구 수준에 맞춰 정한다.

## 8. Test Recommendations

| 유형 | 입력·조건 | 기대 결과 |
| --- | --- | --- |
| Unit | 기존 이미지 2페이지, 새 1페이지. 저장 실패·사용자 취소·최종 반영 실패를 각각 주입한다. | 성공 시 새 페이지와 리포트가 일치한다. 각 실패에서 기존 바이트, 원본, 이웃 파일이 유지된다. |
| Unit | 업데이트 성공과 롤백 성공 후 결과 JSON 생성 또는 교체에 PermissionError를 주입한다. | 설치 상태가 유지되고 각각 올바른 설치본을 한 번 재실행한다. |
| Integration | stdio에서 승인한 작업을 제출할 때 최초 JSON 커밋을 실패시킨 뒤 쓰기를 복구하고 동일 키 제출과 재전송을 수행한다. | 실패 요청은 제품 오류를 반환한다. 재시도는 실행 가능한 작업을 만들고 재전송은 같은 ID를 반환한다. |
| Concurrency | 같은 작업 폴더에 두 stdio 서버를 열고 첫 서버의 작업 진행 중에 두 번째 서버를 시작한다. 이어서 첫 서버에 동일한 승인 계획·키를 동시에 제출한다. | 두 번째 서버의 시작이 거부되고, 첫 서버에서는 단일 작업 ID와 단일 CLI 실행만 관찰된다. 활성 기록은 유지된다. |
| Regression | 만료된 종료 작업, 만료 전 종료 작업, 실행 중인 작업에 각각 리포트·로그·색인을 만든다. 사용자 출력도 별도로 둔다. | 보존 기간이 지난 종료 작업의 내부 기록만 정리된다. 첫 정리 실패는 권한 복구 뒤 다시 처리된다. |
| End-to-End | 합성 HWP/HWPX, 한글·공백 경로, 기존 출력이 있는 배치를 GUI·CLI·MCP로 실행한다. 동일 형식 입력과 읽을 수 없는 파일도 포함한다. | 형식별 실제 산출물을 열 수 있고 성공·실패·건너뜀·취소 합계가 요청 건수와 일치한다. 리포트의 경로·크기·내보내기 방식이 실제 결과와 일치한다. |
| Platform-specific | Windows의 서로 다른 한글 빌드, 관리자 GUI와 일반 권한 소스 CLI, 별도 볼륨의 포터블 EXE를 사용한다. | 드롭·사전 점검·호환성 창 처리, 제한 시간 뒤 소유 PID 정리, 타 볼륨 교체와 롤백을 검증한다. Linux/macOS의 MCP 기능 조회 및 변환 요청은 지원 범위를 명확히 보고해야 한다. |

## 9. Final Assessment

| 평가 항목 | 판정 | 근거 |
| --- | --- | --- |
| Functional Correctness | Needs Work | 기본 시나리오는 통과한다. 이미지 덮어쓰기 후 결과 폴더의 페이지 집합이 리포트와 어긋날 수 있다. |
| Runtime Stability | Acceptable | 잠금과 재연결·시간 제한이 있다. MCP 접수와 업데이트 완료는 개별 저장 실패에 영향을 받는다. |
| Data Integrity | Needs Work | 원본 보호와 PDF 스테이징은 갖춰져 있다. 기존 이미지 출력에 부분 쓰기가 남는 문제를 재현했다. |
| Error Resilience | Needs Work | 실패 집계와 롤백을 제공한다. 보조 상태 저장 실패가 정상적인 접수 복구와 업데이트 재실행을 가로막는다. |
| Cross-platform Robustness | Acceptable | Windows 전용 범위가 명시되어 있다. Windows 권한·한글 버전·볼륨 차이와 비Windows의 MCP 진단은 실환경 검증이 남아 있다. |
| Test Confidence | Acceptable | 기본 427개와 타입 검사를 통과했고 네 이슈의 실패 조건을 재현했다. 실제 한글·관리자 GUI·배포 EXE에 대한 이번 검증 범위는 제한적이다. |

**실제로 먼저 수정할 문제 3개**

1. 이미지 덮어쓰기를 검증된 페이지 묶음 단위로 반영해 실패 시 기존 결과를 복구하고 성공 시 이전 페이지가 섞이지 않게 한다.
2. MCP 작업 저장에 실패하면 접수·대기열·멱등 상태에 실행할 수 없는 기록이 남지 않게 한다.
3. 업데이트 및 롤백 완료 후 결과 파일 쓰기에 실패해도 설치본을 다시 실행하도록 한다.

### 후속 구현 (2026-12-02)

이 보고서의 판정은 상단 기준 커밋의 상태를 기록한다. 후속 변경에서는 네 이슈를 수정하고, 변환기와 MCP에서 PDF 끝 표시를 확인하며, CLI에 입력·산출물 해시를 검증하는 `--checkpoint`를 추가했다. 실제 한글 COM 회귀는 한글 2022·2024 전용 러너에서 실행할 수 있다. 관리자 GUI와 실제 볼륨 간 EXE 교체는 별도 검증 절차로 남긴다. [변경 이력](update_history.md) · [실환경 체크리스트](HWP_COM_SMOKE_TEST_CHECKLIST.md)

Windows 11 x64, 일반 권한, 한글 2022 `12.0.0.4645`에서 합성 입력으로 PNG 3쪽 → 1쪽 덮어쓰기, HTML, HWPX → HWP, PrintToPDFEx PDF, 체크포인트 재사용과 원본 해시 보존을 확인했다. 한글 2024 매트릭스는 해당 전용 러너가 필요하다.

기본 pytest **441개**, Pyright, 변경 Python 파일의 Ruff 검사, 소스 `--smoke`와 PyInstaller 빌드를 통과했다. [테스트 설정](pytest.ini) · [빌드 설정](hwp_converter.spec)

### HWP/HWPX 저장 후속 구현 (2026-12-03)

GUI와 CLI 공통 실행 경로에서 문서를 여는 중 같은 이름의 출력이 생기면 HWP와 HWPX가 이를 덮어쓰는 문제를 모의 COM으로 재현했다. 각 시도를 임시 경로에 격리하고 검증된 파일을 빈 경로에만 반영하도록 수정했다. MCP도 변환기와 같은 HWP 5·HWPX 구조 검사를 적용한다. [저장 구현](hwpmate/services/hwp_converter/converter.py) · [공통 검사](hwpmate/services/artifact_policy.py)

한글 2022·2024 COM 워크플로에 `GetTextFile` 강제 복구 및 재개방과 DOCX·RTF 호환 옵션 비교를 추가했다. [검증 절차](HWP_COM_SMOKE_TEST_CHECKLIST.md)

### 후속 감사 (2026-12-12) — E1·E2·E3·E4·E7 신규 기능 중심

이번 감사는 제품 코드를 수정하지 않고 보고서만 작성한다. 대상은 `main`(`eeb48b8`, 소스 `v9.2.7`) 위의 미커밋 E1·E2·E3·E4·E7 변경이다. E5/E6/E8은 이번 범위에 구현되지 않아 감사 대상에서 제외한다.

## 1. Executive Summary

| 항목 | 판정 |
| --- | --- |
| 전체 상태 | 조건부 양호 — 신규 기능의 정상 경로는 회귀 테스트로 보호되나, 문서 닫기 누락 1건(Medium)을 먼저 수정해야 한다 |
| 데이터 손상 가능성 | 낮음 — E1 스테이징은 실패 방향으로 안전하게 동작하고, 재현된 모든 실패에서 기존 출력·원본 바이트가 보존됐다 |
| 확인된 문제 | 4건 (Medium 1, Low 3) |
| 가능성 높은 문제 | 2건 (Medium 1, Low 1) |
| 추측성 제외 | TXT 인코딩 우려 등 5건은 근거 검토 후 기각하고 Findings에 반증으로 기록했다 |

**실제로 먼저 다룰 문제**: [ISSUE-001] 덮어쓰기 거부 시 문서 미종료, [ISSUE-003] 단일 형식 스테이징 경로 길이 미반영, E1 실기 검증(DOCX·RTF 호환 옵션 양쪽, ODT·TXT 열기).

## 2. Project Understanding

HwpMate는 설치된 한글 COM으로 HWP/HWPX를 일괄 변환한다. GUI(`MainWindow`+컨트롤러+worker), CLI(`app.main`→`_run_cli_conversion`), MCP(`stdio`→`preview`→승인→`JobManager`→파일별 CLI 자식)가 `TaskPlanner`와 `task_runner`/`HWPConverter`를 공유한다. 이번 변경은 네 형식의 직접 저장을 스테이징 반영으로 바꾸고(E1), MCP 집계에 종료 코드와 리포트 대조를 넣고(E2), CLI 읽기 전용 계획(E3)과 GUI 상태 필터·조치 연결(E4), 합성 배치 계측 하네스(E7)를 추가했다. 저장 방식은 JSONL 체크포인트·JSON 작업 기록·원본 백업 폴더이며, 외부 의존성은 한컴오피스 한글 COM, pywin32, PySide6, 보고서 서명의 cryptography다.

## 3. Audit Coverage & Limitations

- 확인한 모듈: `hwp_converter/converter.py`(E1 분기·`_try_saveas`·검증), `task_runner.py`(덮어쓰기 전달), `task_planner.py`(`allow_missing_output`·출력 경고), `mcp/jobs.py`·`report_reader.py`·`validator.py`(E2), `app.py`(E3), `ui/dialogs/preflight.py`·`result.py`·`main_window_controllers/conversion/controller.py`(E4), `tools/hwp_bench.py`(E7), `tests/mcp/fake_cli.py`와 신규 테스트 4종.
- 분석 도구: CodeGraph MCP는 이 세션에 도구가 없어 사용하지 못했다. 대신 `muse.search` 기반 호출·분기 추적, 직접 소스 열람, 전체 테스트·정적 검사, 아래 재현 프로브로 교차 검증했다.
- 수행한 테스트: 기본 `pytest` **474개 통과·1개 건너뜀**, `pyright` **오류 0건**, 변경 파일 `ruff` 통과, 금지 패턴 테스트(`test_forbidden_patterns.py`: `Clear(option=1)`·`PrintToPDFEx` 한정·`taskkill /PID`·소유 PID 판정) 통과.
- 재현 프로브(저장소 밖, `$env:TEMP`): `audit_probe_e1_close.py`(가짜 COM으로 E1 거부 경로 실행), `audit_probe_e3_dryrun.py`(중복 stem 계획 일치·`--timeout` 경로), 동일 stem 충돌·`allow_missing_output`·`--dry-run --timeout` 인라인 확인.
- 미확인 영역: 실제 한글 COM(스테이징 경로·호환 창·장기 배치), 관리자 GUI 오프스크린 외 동작, PyInstaller 빌드·릴리스 교체, 2022·2024 한글 빌드별 SaveAs 실측. E7 하네스는 앱 측 오버헤드만 측정하고 COM 실측은 `tools/hwp_com_smoke.py` 영역으로 남긴다.

## 4. Findings

### [ISSUE-001] 단일 형식 덮어쓰기 거부 경로가 열린 문서를 닫지 않는다

- 위치: [converter.py](hwpmate/services/hwp_converter/converter.py#L741) `_convert_file_impl` 단일 형식 스테이징 분기 (`previous_single` 검사 후 `return False`)
- 심각도 및 우선순위: Medium · 즉시 수정
- 신뢰도: Confirmed
- 문제 및 발생 조건: `overwrite=False`인데 실행 시점에 출력이 존재하면 `Open` 성공 **이후** 분기에서 `Clear(option=1)` 없이 반환한다. 계획 단계 이름 변경을 피한 TOCTOU나 변환기 직접 호출에서 발생한다.
- 실제 영향: 한글 세션에 문서가 열린 채 남는다. 같은 변환기를 재사용하는 다음 작업의 `Open` 동작에 간섭할 수 있다(후자는 실기 미확인).
- 코드·테스트 근거: 프로브 `audit_probe_e1_close.py` — `open_calls=1`, `save_calls=0`, `clear_calls=[]`, 기존 출력 바이트 보존. 반환은 `(False, '출력 경로에 이미 파일이 있습니다: a.docx')`로 정상이다.
- 반증 검토 및 보호 장치: HWP/HWPX([converter.py](hwpmate/services/hwp_converter/converter.py#L434))·PDF([converter.py](hwpmate/services/hwp_converter/converter.py#L436)) 검사는 `Open` 이전이라 무영향이다. 기존 출력·원본은 보존되며 실패 정리는 정상 동작한다.
- 호출 관계 및 영향 범위: [task_runner.py](hwpmate/workers/conversion_worker/task_runner.py#L179) `set_single_overwrite` → `convert_file` → 같은 `converter`로 다음 `execute_task` 계속. GUI·CLI 공통 경로에 영향한다.
- 권장 수정 방향: 해당 `return` 직전에 `hwp.Clear(option=1)`를 best-effort로 호출한다 ([AGENTS.md](AGENTS.md) 문서 종료 규칙과 일치).
- 회귀 테스트: 가짜 COM + 기존 출력 + `overwrite=False` → 실패 반환, `clear_calls==[1]`, 출력 바이트·원본 유지.

### [ISSUE-002] 미존재 출력 폴더 경고가 작업마다 중복된다

- 위치: [task_planner.py](hwpmate/services/task_planner.py#L120) 폴더 분기, [task_planner.py](hwpmate/services/task_planner.py#L191) 파일 분기 (`allow_missing_output` 경고)
- 심각도 및 우선순위: Low · 즉시 수정
- 신뢰도: Confirmed
- 문제 및 발생 조건: 존재 검사가 작업 루프 안에 있어 `allow_missing_output=True`(dry-run)에서는 작업 수만큼 동일 경고가 쌓인다. 2건 계획 프로브에서 동일 경고 2건을 확인했다.
- 실제 영향: 콘솔·계획 JSON 경고가 중복된다. 기능·판정에는 영향이 없다.
- 코드·테스트 근거: 동일 stem 충돌 인라인 프로브 `warnings`에 같은 문구 2건. 기존에는 첫 작업에서 `ValueError`로 중단돼 중복이 드러나지 않았다.
- 반증 검토 및 보호 장치: 경고 내용은 정확하고 실행 경로(폴더 자동 생성)와 일치한다.
- 호출 관계 및 영향 범위: `build_tasks` → `_run_cli_dry_run` 표시·`ConversionSummary.warnings`. GUI/실행 경로는 `allow_missing_output=False` 기본값이라 무영향이다.
- 권장 수정 방향: 폴더당 1회(또는 계획당 1회)만 경고한다.
- 회귀 테스트: 2건 dry-run 계획 → 해당 경고 1건, `out` 미생성 유지.

### [ISSUE-003] 단일 형식 스테이징 경로 길이가 사전 점검 추정에 빠져 있다

- 위치: [task_planner.py](hwpmate/services/task_planner.py) `_append_output_warnings`의 `staging_relative`(PDF/HWP/HWPX만), E1 스테이징 분기 [converter.py](hwpmate/services/hwp_converter/converter.py#L740)
- 심각도 및 우선순위: Medium · 안정성 개선
- 신뢰도: Likely
- 문제 및 발생 조건: E1은 최종 경로보다 임시 dir명과 `staged` 접두사분 긴 경로에 저장한다. 최종 240~260자 경로가 사전 점검의 임시 경로 경고를 통과하고 스테이징 쓰기에서만 실패할 수 있다.
- 실제 영향: 변환 실패(안전 방향, 기존 파일은 보존). 데이터 손실은 없다.
- 코드·테스트 근거: `staging_relative`에 DOCX·RTF·ODT·TXT 항목 없음(코드 대조). 스냅샷은 크기·`mtime_ns`·`ctime_ns` 비교라 길이 자체는 탐지하지 않는다.
- 반증 검토 및 보호 장치: 240자 경고 임계와 확장 경로 재시도가 대부분을 흡수한다. 실패해도 기존 출력은 스테이징 덕분에 보존된다.
- 호출 관계 및 영향 범위: `build_tasks` 경고 → `_run_cli_dry_run`/GUI 사전 점검 표시 → `HWPConverter` 단일 형식 분기.
- 권장 수정 방향: `staging_relative`에 단일 형식 추정(예: `staged`+접미사)을 추가한다.
- 회귀 테스트: 250자 합성 경로 배치 dry-run → 경고 존재, 실기에서 변환 성공.

### [ISSUE-004] `--dry-run --timeout` 조합이 시간 제한 감독을 조용히 우회한다

- 위치: [app.py](hwpmate/app.py#L778) `main` 분기 (`dry_run` 우선 반환)
- 심각도 및 우선순위: Low · 안정성 개선
- 신뢰도: Confirmed
- 문제 및 발생 조건: 두 옵션을 함께 주면 `_run_timed_cli`가 실행되지 않고 안내도 없다. 프로브 B2에서 감독 호출 0회를 확인했다.
- 실제 영향: dry-run은 수 초 내 종료라 실질 위험은 없으나, 사용자가 걸었다고 믿는 제한이 없다는 점이 표시되지 않는다.
- 코드·테스트 근거: 프로브 B2 `ret=0`, `timed_calls=0`, 출력에 timeout 언급 없음.
- 반증 검토 및 보호 장치: 우회 자체는 의도된 설계(dry-run은 COM·장시간 작업을 하지 않는다)이며 기능 오동작은 없다.
- 호출 관계 및 영향 범위: `main` → `_run_cli_conversion` dry-run 분기. 실행 경로와 무관하다.
- 권장 수정 방향: 안내 한 줄을 출력하거나 조합을 거부한다.
- 회귀 테스트: `--dry-run --timeout 5` 실행 → 안내 문구 존재, 감독 미호출.

### [ISSUE-005] 종료 충돌 경로가 미검증 CLI 경고를 그대로 집계한다

- 위치: [jobs.py](hwpmate/mcp/jobs.py#L588) `REPORT_MISMATCH` 분기 이후·충돌 분기의 `record.warnings.extend`
- 심각도 및 우선순위: Low · 안정성 개선
- 신뢰도: Likely
- 문제 및 발생 조건: 종료 코드와 성공 리포트가 충돌해도 리포트의 `warnings`를 그대로 작업 기록에 붙인다. 거짓·오류 CLI가 경고 문구를 주입할 수 있다.
- 실제 영향: 작업 상태·경고 표시 오염. MCP CLI는 허용 경로의 신뢰 실행이라 전제는 유지된다.
- 코드·테스트 근거: `_append_failure` 뒤 `warnings.extend(report.get("warnings", []))` 순서(코드 대조). 불일치 분기는 집계 전에 `continue`라 여기가 유일한 유입점이다.
- 반증 검토 및 보호 장치: 경고는 표시용이며 판정·검증에 쓰이지 않는다. `validate_job_outputs`는 실제 파일로만 판정한다.
- 호출 관계 및 영향 범위: `_execute` → 작업 기록 → `get_job_status`·`get_job_result` 표시.
- 권장 수정 방향: 충돌 기록 시 해당 리포트 경고는 제외하거나 출처 접두를 붙인다.
- 회귀 테스트: 경고 포함 exit1success 리포트 → 기록에 해당 CLI 경고 없음, 성공 행·실패 항목은 유지.

### [ISSUE-006] 재시도 확인 문구가 출력 설정을 과다 주장한다

- 위치: [result.py](hwpmate/ui/dialogs/result.py#L244) `_retry_confirm_text`의 "(현재 화면의 설정 적용)"
- 심각도 및 우선순위: Low · 즉시 수정
- 신뢰도: Confirmed
- 문제 및 발생 조건: 재시도는 이전 출력 경로를 그대로 쓰고 현재 출력 폴더 설정을 적용하지 않는 것이 설계다([controller.py](hwpmate/ui/main_window_controllers/conversion/controller.py#L793) `output_policy_note`). 문구는 설정 전반이 적용되는 듯 읽힌다.
- 실제 영향: 출력 폴더를 바꾼 뒤 재시도하면 안내와 달리 이전 위치에 쓴다(실행은 설계대로이며 사전 점검에 다시 표시된다).
- 코드·테스트 근거: 확인 문구와 `output_policy_note` 문구 대조. 표시 경로와 실제 재사용 경로는 일치한다.
- 반증 검토 및 보호 장치: 재시도 직후 사전 점검이 최종 경로를 다시 보여주므로 오인정 가능성은 낮다.
- 호출 관계 및 영향 범위: `ResultDialog._retry_failed` → `retry_failed_tasks` → 사전 점검 다이얼로그.
- 권장 수정 방향: "재시도 횟수·백업 등 현재 화면 설정 적용, 출력 위치는 이전 경로 유지" 취지로 문구를 정정한다.
- 회귀 테스트: 문구 스냅샷 + 표시 20건 경로와 전달 `failed` 목록 일치(후자는 기존 테스트 존재).

**기각한 가설(반증 포함)**: TXT 인코딩 우려 — 동일 볼륨 임시 경로라 파일시스템·인코딩이 달라지지 않는다. E3 중복 stem 불일치 우려 — 프로브에서 `dup (1).pdf` 조정과 경고가 계획에 그대로 반영됨을 확인했다. E3 타임아웃 우회 우려 — 우회는 의도된 분기이며 문제는 안내 부재([ISSUE-004])뿐이다. E2 busy·timeout·COM 불가 경로 변경 우려 — 조기 분기가 `first_nonzero_returncode` 설정보다 앞서 기존 판정을 유지한다. HWP/PDF 덮어쓰기 검사 우려 — `Open` 이전 검사라 [ISSUE-001]과 무관하다.

## 5. Potential Functional Gaps

- **확인된 공백 G-1**: E3 계획 JSON이 stdout이 아니라 `--report` 파일로 나간다(개선 계획서 문구와 다름). 의도적 단순화이며 `--help`·README에 명시돼 있다. 파이프 연결 자동화가 필요하면 stdout 옵션을 추가한다.
- **확인된 공백 G-2**: E2 `CLI_EXIT_MISMATCH` 분기(종료 비정상 + 집계 0건)는 정상·거짓 CLI로 도달할 수 없어 테스트가 없다. 방어 분기로 유지하되 단위 수준에서 직접 호출하는 테스트가 필요하다.
- **가능성 높은 공백 G-3**: E7 하네스는 앱 측 단계만 측정한다. COM 열기·저장·재연결 실비용, 타 한글 세션 공존, 200건 초과 부하는 실기 러너에서만 보인다.
- **검증 필요 가설 G-4**: 한글이 단일 형식 저장 시 요청 경로 외 부산물을 남기는지 실기로 확인하지 못했다. 남긴다면 임시 dir 정리가 함께 치우므로 무해할 가능성이 크다.
- 범위 외(결정됨): E5 이름 있는 프리셋, E6 GUI 재개, E8 MCP 배치 세션 재사용은 미구현이다.

## 6. Documentation Mismatches

- D-1: G-1과 동일 — 계획서 "stdout JSON" 문구와 구현(`--report` 파일) 차이. 문서는 구현 기준으로 정리돼 있으므로 사용상 혼선은 없다.
- D-2: [HWP_COM_SMOKE_TEST_CHECKLIST.md](HWP_COM_SMOKE_TEST_CHECKLIST.md)에 E1 실기 항목(DOCX·RTF 호환 옵션 양쪽, ODT·TXT 열기·합성 텍스트 보존, 부분 쓰기 후 기존 결과 보존)이 명시적 행으로 없다. E7 정착 전에 추가한다.
- D-3: 그 외 불일치 없음. README Q1(보안 모듈 표현)·Q2(권한 구분), [MCP_SECURITY.md](docs/MCP_SECURITY.md) 오류 코드 2종, 과거 설계 문서 2건의 현행 링크를 코드와 대조했고 어긋난 서술을 찾지 못했다.

## 7. Recommended Fix Plan

| 순서 | 내용 | 의존·난이도 |
| --- | --- | --- |
| 즉시 1 | [ISSUE-001] 거부 반환 전 `Clear(option=1)` | 없음 · 쉬움(가짜 COM 테스트 포함) |
| 즉시 2 | [ISSUE-002] 미존재 폴더 경고 1회화 | 없음 · 쉬움 |
| 즉시 3 | [ISSUE-006] 재시도 확인 문구 정정 | 없음 · 쉬움 |
| 안정성 1 | [ISSUE-003] 단일 형식 스테이징 길이 추정 추가 | 즉시 1 뒤 · 쉬움 |
| 안정성 2 | [ISSUE-004] `--dry-run --timeout` 안내 또는 거부 | 없음 · 쉬움 |
| 안정성 3 | [ISSUE-005] 충돌 리포트 경고 제외·출처 표시 | 없음 · 쉬움 |
| 안정성 4 | G-2·다이얼로그 `_retry_failed`·E4 대량 목록 테스트 보강 | 없음 · 보통 |
| 구조 1 | E1·E2 실기 검증 정착(D-2 체크리스트 반영, 2022·2024) | 환경 의존 · 어려움 |

## 8. Test Recommendations

- 단위: [ISSUE-001] Clear 회귀, [ISSUE-002] 경고 1건, `check_step_report` 5종 불일치(이미 존재), `CLI_EXIT_MISMATCH` 직접 호출, `_retry_confirm_text` 문구 스냅샷.
- 통합: 가짜 CLI 실subprocess 8종(이미 존재: exit1·행 누락·오입력·오포맷·수형·성공·혼합·busy/timeout), `nooutputs` 검증 실패(이미 존재), `_retry_failed` 확인 대화상자 모의(`QMessageBox.question` 패치).
- E2E: 합성 배치 GUI·CLI·MCP 실행에서 성공·실패·건너뜀·취소 합계와 리포트 경로·크기 대조(이미 회귀 존재, 실기 미실시).
- 동시성: MCP 단일 실행·외부 잠금 경합(이미 존재), dry-run 중 출력 폴더 생성 경합(계획은 읽기 전용이라 영향 없음 — 1건 추가 권장).
- 플랫폼별: 한글 2022·2024 × DOCX·RTF 호환 옵션 × ODT·TXT, 관리자 GUI와 일반 권한 소스 CLI, 별도 볼륨 스테이징. E7 하네스는 `--sizes 1,50,200 --drop-after N` 기준선을 릴리스마다 보관한다.

## 9. Final Assessment

| 평가 항목 | 판정 | 근거 |
| --- | --- | --- |
| 기능 정확성 | 양호(조건부) | 정상·충돌·실패 경로 474개 테스트 통과. [ISSUE-001] 한 건이 열린 문서 정리를 놓친다 |
| 안정성 | 양호 | 잠금·재연결·시간 제한·취소 경로가 유지되고 E2가 거짓 성공을 막는다. 장시간 실기 검증만 남았다 |
| 데이터 무결성 | 양호 | 스테이징·스냅샷·검증·실패 정리로 기존 출력과 원본이 보존됨을 재현·확인했다 |
| 오류 복구 | 양호 | 집계 불변식(건수 합계=행 수)이 충돌·불일치 주입 후에도 유지된다 |
| 호환성 | 제한적 확인 | Windows·PySide6 오프스크린·CP949 경로를 확인했다. 한글 빌드·권한·볼륨 실측은 미실시 |
| 테스트 신뢰도 | 양호 | 신규 26개 포함 전수 통과, 정적 검사 0건. 실기·다이얼로그 상호작용 일부는 간접 검증이다 |

**가장 먼저 수정할 문제 3개**

1. [ISSUE-001] — 열린 문서 미종료는 매 실행에 남아 다음 작업에 간섭할 수 있는 유일한 Medium 확인 건이다.
2. [ISSUE-003] — 경로 길이 가드 공백은 E1 스테이징이 새로 만든 실패 조건이라 사전 점검과 함께 닫아야 한다.
3. E1 실기 검증 착수(D-2 반영) — 모의로 증명한 보존이 실제 한글에서도 성립하는지 확인해야 E1 출시 전제가 충족된다.

### 후속 구현 (2026-12-12) — 감사 지적 반영

위 6건을 모두 수정하고 감사 권장 테스트·문서를 반영했다. [ISSUE-001] 거부 반환 전 `Clear(option=1)` 추가, [ISSUE-002] 미존재 폴더 경고 1회화, [ISSUE-003] 단일 형식 스테이징 길이 추정 추가, [ISSUE-004] `--dry-run --timeout` 안내, [ISSUE-005] 충돌 리포트 경고 제외, [ISSUE-006] 재시도 문구 정정. G-1 `--report -` stdout JSON, G-2 `CLI_EXIT_MISMATCH` 실subprocess 테스트, 재시도 대화상자 확인·취소 테스트, 기존 출력 경합 dry-run 테스트를 추가하고, 스모크 체크리스트에 E1 실기 4행을 넣었다. 기본 `pytest` **482개 통과·1개 건너뜀**, `pyright` **오류 0건**, `ruff` 통과. 남은 실기 검증(E1 DOCX·RTF·ODT·TXT, COM 실측)은 전용 러너 절차로 남는다.
