# HwpMate 프로젝트 구조 정밀 분석 (기능 확장용)

> **현행 안내 (2026-12-12):** 이 문서는 분석 당시의 기록이며, 제안 상태로 적힌 항목도 이후 구현된 것이 있다. MCP 사용법은 [docs/MCP.md](docs/MCP.md), [docs/MCP_TOOLS.md](docs/MCP_TOOLS.md), [docs/MCP_SECURITY.md](docs/MCP_SECURITY.md), 변환 검증 절차는 [HWP_COM_SMOKE_TEST_CHECKLIST.md](HWP_COM_SMOKE_TEST_CHECKLIST.md), 변경 이력은 [update_history.md](update_history.md)를 따른다.

## 1. 분석 범위
- 분석 일자: 2026-02-27
- 보강 일자: 2026-03-10
- 추가 보강 일자: 2026-03-18
- v8.7 반영 일자: 2026-04-27
- v9.0 반영 일자: 2026-08-04
- 인쇄 설정·PDF 내보내기 전략 반영 일자: 2026-08-04
- 기능 리스크 보강 일자: 2026-05-12
- MainWindow 컨트롤러 리팩토링 반영 일자: 2026-06-10
- 보안 세션·계획 잠금·DLL 무결성 반영 일자: 2026-08-03
- SOLID 패키지 분할 반영 일자: 2026-08-05
- 감사 잔여 개선( PID 가드·PDF 매직·확장 경로·변환 캐시·백업 상한 UI) 반영 일자: 2026-08-05
- MCP 서버 구조·2026-10-22 감사 조치(설정 검증·타임아웃 정리·권한 상승 감지) 반영 일자: 2026-10-22
- 2026-11-07 감사 조치(COM 실행 기반 소유 PID 판정·연결 끊김 즉시 재연결·보조 산출물 규칙 축소·사전 점검 제외 진행) 반영 일자: 2026-11-07
- 2026-12-02 감사 후속 구현에서 이미지·HTML 스테이징 및 게시 복구, PDF 끝 표시 검사, CLI 체크포인트, MCP 접수·보존, 업데이트 재실행 경로를 변경했다. [변경 이력](update_history.md)
- 대상 저장소: `D:\github\HwpMate`
- 분석 목적: "다양한 기능 추가"를 위한 현재 구조, 제약, 확장 포인트 파악

## 2. 참고한 문서
- `README.md`
- `claude.md`
- `gemini.md`
- `update_history.md`
- `HWP_COM_SMOKE_TEST_CHECKLIST.md`
- `hwp_converter.spec`
- `hwptopdf-hwpx_v4.py` (루트 엔트리포인트 래퍼)
- `hwpmate/` (현행 메인 코드)
- `legacy/hwptopdf-hwpx v3.py` (레거시 참고)

## 3. 저장소 구조 스냅샷

| 파일 | 상태 | 역할 |
|---|---|---|
| `hwptopdf-hwpx_v4.py` | 유지 | 패키지 진입용 얇은 래퍼 |
| `hwpmate/` | 모듈 분리 | 현재 메인 애플리케이션 (GUI + 변환엔진 + 워커 + DnD + 설정) |
| `legacy/hwptopdf-hwpx v3.py` | 참고용 | 레거시 tkinter 기반 버전 |
| `hwp_converter.spec` | 추적 | PyInstaller 빌드 설정 (경량화, `uac_admin=True`) |
| `tools/hwp_com_smoke.py` | 스크립트 | 실제 HWP COM 변환 보조 스모크 |
| `pyrightconfig.json` | 추적 | Pylance/pyright 공용 정적 분석 설정 |
| `.editorconfig` | 추적 | UTF-8/LF 편집 규칙 |
| `README.md` | 추적 | 사용자 관점 기능/설치/사용법 |
| `HWP_COM_SMOKE_TEST_CHECKLIST.md` | 추적 | 실제 한글 COM 수동 검증 체크리스트 |
| `claude.md` | 추적 | 핵심 로직 보존 지침(변경 주의사항) |
| `gemini.md` | 추적 | 유지보수/확장 지침(절대 변경 금지 영역 포함) |
| `update_history.md` | 추적 | 버전 이력, 기술적 문제 해결 기록 |
| `PROJECT_AUDIT.md` | 추적 | 기능 감사 리포트·권장안 반영 상태 |
| `hwpmate/resources/security/` | 추적 | FilePathCheck DLL + README (빌드 필수) |
| `hwpmate/services/hwp_security_*.py` | 추적 | 보안 모듈 설치·세션 정책 |
| `hwpmate/services/hwp_converter/` | 패키지 | COM 변환 엔진 (호환 re-export) |
| `hwpmate/services/hwp_print_settings/` | 패키지 | 인쇄 리셋·PDF 내보내기 |
| `hwpmate/windows_integration/` | 패키지 | OS 통합 (DnD·창 제어) |
| `hwpmate/workers/conversion_worker/` | 패키지 | 변환 워커 + GUI·CLI 공유 작업 실행기(`task_runner.py`) |
| `hwpmate/services/update_*.py` | 추적 | 서명 매니페스트 검증·다운로드·교체/롤백 |
| `scripts/` | 스크립트 | 업데이트 적용/매니페스트 생성/릴리즈 키 검증 |
| `hwpmate/ui/{dialogs,theme,main_window_ui}/` | 패키지 | UI 다이얼로그·테마·레이아웃 빌더 |
| `hwpmate/mcp/` | 패키지 | 로컬 stdio MCP 서버 (`python -m hwpmate.mcp`, Qt 비의존) |
| `docs/MCP*.md` | 추적 | MCP 설치·도구·보안·클라이언트 설정 |

현재 구조는 `hwpmate/` 기준 **기능별 하위 패키지** 아키텍처이며, 공개 import 경로는 `__init__.py` re-export로 유지하고 루트 래퍼·배포 흐름은 동일합니다.

## 4. 아키텍처 개요

### 4.1 실행 진입 흐름
1. `main()` 실행
2. `pywin32` 존재 확인
3. 관리자 권한(`is_admin`) 확인
4. `enable_drag_drop_for_admin()` 호출
5. `QApplication` 생성 후 `MainWindow` 실행
6. `showEvent()`에서 `NativeDropFilter` 설치 및 자식 윈도우까지 WM_DROPFILES 등록

### 4.2 주요 클래스/모듈 역할

| 구성요소 | 핵심 역할 |
|---|---|
| `config_repository.py` | 설정 저장/로드와 JSON 손상 백업 처리 |
| `path_utils.py` | 경로 정규화, 권한 검사, 지원 파일 스캔, 긴 경로 경고/확장 경로(`com_path_candidates`) |
| `models.py` | `AppConfig`, `ConversionTask`, `PlannedConversion`, `ConversionSummary`, `FormatSpec` 데이터 모델 |
| `services/file_selection_store.py` | 순서 유지 + 대소문자 비민감 중복 제거 |
| `services/task_planner.py` | 모드별 작업 생성, 동일 형식 건너뜀 분리, 출력 충돌 해소 |
| `services/hwp_converter/` | COM 연결·SaveAs/PDF 전략·Toolhelp PID (패키지; `com_types`/`process_snapshot`/`converter` 등). 소유 PID는 부모가 DcomLaunch(`svchost.exe`)인 한글만(`select_com_launched_pids`), 연결 끊김 HRESULT 감지·`is_alive()` |
| `services/artifact_policy.py` | 변환기·MCP 공통 HWP 5/HWPX 구조 검사와 산출물 후보 판정. 이미지 `{stem}NNN` 페이지 파일, HTML 같은 stem 파일·`{stem}_files` 폴더·`PIC*`(스냅샷 전용)를 판정하고 원본 `.hwp/.hwpx`를 보조 산출물에서 제외 |
| `services/hwp_print_settings/` | PrintMethod=0 리셋, PrintToPDFEx/RunToPDF, 가상 프린터 탐지 (물리 Print Execute 금지) |
| `services/hwp_security_module.py` | 보안승인 DLL 설치·SHA-256·HKCU 등록 |
| `services/hwp_security_session.py` | 전면화/자동 클릭 세션 정책 |
| `workers/file_scan_worker.py` | 파일/폴더를 비동기 배치 스캔 |
| `workers/conversion_worker/` | 순차 변환·백업·요약·engine_status (`worker`/`backup`/`summary`/`protocol`/`task_runner`) |
| `workers/conversion_worker/task_runner.py` | Qt 비의존 작업 실행기(백업 → 런타임 경로 할당 → 재시도 → 감사 필드, 재순환 재시도, 연결 끊김 시 작업당 1회 즉시 재연결·실패 시 `EngineUnavailableError`) — GUI 워커와 CLI 공유 |
| `windows_integration/hwp_dialog_responder.py` | 소유 PID 한정 「호환 문서(배치 변경)」 확인 창 자동 계속(Y 키) |
| `services/update_manifest.py`, `services/update_installer.py` | Ed25519 매니페스트, 스트리밍 다운로드, 부모 종료 대기·교체 재시도·롤백 상태·스테이징 정리 |
| `ui/main_window_controllers/update.py` | 업데이트 확인/다운로드/적용(변환 중 보류, 시작 확인 1회) |
| `windows_integration/` | 관리자 DnD·한글 창 전면화/숨김·모두 허용·NativeDropFilter |
| `ui/theme/` | `palette.py`(라이트/다크 색 토큰) → `stylesheet.py`(공용 QSS 템플릿) + `icons.py`(체크·화살표 PNG 런타임 생성) → `manager.py`(앱 전역 QSS·QPalette 적용) |
| `ui/toast.py`, `ui/widgets.py`, `ui/dialogs/` | 메인 창 내부 오버레이 토스트(불투명 배경 직접 그림)·드롭 영역/형식 카드·사전 점검/결과 다이얼로그 |
| `ui/main_window.py` | `MainWindow` import 경로를 유지하는 조립 루트와 호환 래퍼 |
| `ui/main_window_ui/` | 콜백 객체 기반 메인 윈도우 레이아웃 빌더 (`types`/`builder`) |
| `ui/main_window_controllers/state.py` | `MainWindowState` 런타임 상태 모델 |
| `ui/main_window_controllers/appearance.py` | 테마, 포맷 선택, 모드/출력 UI 활성 상태 |
| `ui/main_window_controllers/file_selection/` | 파일/폴더 선택, 파일 테이블, 비동기 스캔 수명주기 |
| `ui/main_window_controllers/conversion/` | 작업 계획, 사전 점검, 변환 워커, 결과/취소 처리 |
| `ui/main_window_controllers/native_drop.py` | 네이티브 WM_DROPFILES 초기화와 모드별 드롭 처리 |
| `ui/main_window_controllers/lifecycle/` | 메뉴, 단축키, 트레이, 설정 저장, 종료 이벤트 |
| `mcp/config.py` | `config.toml`·`HWPMATE_MCP_*` 로드, 타입·허용 루트 검증(`McpConfigError`), 고정 정책 키 경고 |
| `mcp/policy.py` | 허용 루트 containment·UNC·reparse 거부 |
| `mcp/planner_adapter.py` | 읽기 전용 미리보기(`TaskPlanner` 재사용)·`plan_id` TTL·stat 기반 `PLAN_STALE` |
| `mcp/jobs.py` | 단일 worker 큐·idempotency(원자 저장·기록 기반 재구성)·입력/출력 실행 직전 재검증·timeout/BUSY 미실행 기록 |
| `mcp/runner.py` | CLI subprocess(`shell=False`), 권한 상승(740) 감지, timeout 시 프로세스 트리 종료 + `--owned-pids-file` 소유 한글 PID 정리 |
| `mcp/report_reader.py`, `mcp/validator.py` | CLI `--report` 파싱·상태 분류, 산출물 존재·크기·매직 검증 |

> 공개 import 경로는 패키지 `__init__.py` re-export 로 유지됩니다.  
> 예: `from hwpmate.services.hwp_converter import HWPConverter`, `from hwpmate.windows_integration import NativeDropFilter`

### 4.3 데이터/상태 모델
- 설정 파일: `%USERPROFILE%\.hwp_converter_config.json`
- 기본 설정 키:
  - `config_version` (3), `theme`, `mode`, `format`, `include_sub`, `same_location`, `overwrite`
  - `backup_enabled`, `backup_max_files_per_stem` (기본 20), `retry_count`, `auto_accept_security_dialog`, `auto_continue_compat_dialog` (기본 True)
  - `pdf_export_mode` (`saveas_first` | `print_to_pdf_ex_first`)
- 추가 저장 키:
  - `folder_path`, `output_path`, `last_folder`, `last_output`, `last_file_dir`(파일 추가 대화상자 마지막 폴더)
- 결과 감사 필드: `save_format`, `export_method`, `progid_used`, `output_size`, `output_mtime` 등
- 런타임 주요 상태:
  - `self.file_list`, `self._file_set`
  - `MainWindowState.plan`, `tasks`, `last_summary`, `worker`, `scan_worker`
  - `MainWindowState.is_converting`, `scan_mode`, `force_kill_pending`, `close_after_worker`, `selected_format`
  - `MainWindow`의 기존 underscore 속성은 테스트/외부 호환용 property 래퍼로 유지

## 5. 실제 동작 플로우

### 5.1 파일 수집 플로우
1. 사용자 입력 (파일 선택, 폴더 선택, 네이티브 드롭)
2. `FileSelectionController.start_scan()`으로 `FileScanWorker` 실행
3. 배치별 `FileSelectionController.on_scan_batch_found()` 호출
4. `append_files_batch()`에서 중복 제거 + 테이블 렌더링
5. `on_scan_finished()`에서 상태 라벨 갱신

### 5.2 변환 플로우
1. `ConversionController.start_conversion()`
2. `collect_tasks()`로 `PlannedConversion` 생성
3. 필요 시 `adjust_output_paths()`로 충돌 회피 수 계산
4. `PreflightDialog`로 실행 대상/건너뜀/경고/입력·출력 차단 오류 확인
5. 실행 대상 없이 동일 형식 건너뜀만 있으면 즉시 `ResultDialog` 표시
6. 실행 대상이 있으면 `ConversionWorker` 시작
7. `ConversionWorker.run()` 내부
   - 워커 스레드 `pythoncom.CoInitialize()`
   - `HWPConverter.initialize()` 및 보안 모듈/PID 추적 경고 수집
   - 파일별 `task_runner.execute_task()`: 선택적 백업 → 런타임 출력 경로 재할당(원본 `.hwp/.hwpx` 보호) → `convert_file()`
   - `convert_file()`은 소유 PID가 있으면 「호환 문서」 확인 창 자동 계속 스레드를 함께 실행
   - 실패 시 설정된 횟수만큼 재시도, 200건마다 재순환(초기화 3회 재시도, 실패 시 남은 작업 즉시 실패 처리)
   - 실패 후 한글 연결이 끊겼으면(`is_alive()` False) 즉시 재연결해 같은 파일을 다시 시도, 재연결 실패 시 남은 작업 실패 처리
   - 취소 시 남은 task를 `취소됨`으로 마킹
   - 산출 파일/크기/수정 시각/COM 형식을 기록한 `ConversionSummary` 생성
8. `task_completed` 시그널 수신 후 `ResultDialog` 표시
9. 필요 시 실패 TXT / 결과 CSV·JSON 저장
10. `on_worker_finished()`에서 UI/시그널/상태 정리 및 종료 대기 처리

## 6. 기능 추가 시 반드시 지켜야 할 핵심 제약
(출처: `claude.md`, `gemini.md`, 코드 본문)

1. SaveAs 이중 전략 유지
- 2-파라미터 실패 시 3-파라미터(`""`) 재시도 로직 필수.
- `Open()`/`SaveAs()`가 명시적으로 `False`를 반환하면 실패로 처리.
- 출력 산출물이 새로 생성/갱신됐고 0바이트 초과인지 검증 유지.
- 이미지/HTML 계열은 같은 stem 기반 보조 산출물도 함께 수집.

2. 보안/팝업 제어 유지
- `RegisterModule("FilePathCheckDLL", ...)`
- `SetMessageBoxMode(0x00000001)`

3. 스레드 COM 초기화 유지
- 워커 스레드 진입 시 `pythoncom.CoInitialize()` 필수.

4. 자동 백업 로직 유지
- 백업 실패가 전체 변환 실패로 이어지지 않게 현재 방식을 유지.
- 백업명 충돌 방지를 위한 마이크로초/일련번호 전략 유지.
- 사용자가 백업을 끄는 경우를 제외하고 기본값은 백업 사용.
- 폴더 재귀 스캔에서 하위 `backup/` 폴더를 제외.

5. 관리자 권한 + 네이티브 DnD 경로 유지
- UIPI 우회용 WM_DROPFILES 처리 삭제 금지.
- 긴 경로 대응용 동적 버퍼 할당 유지.

6. 동일 형식 건너뜀/결과 요약 유지
- 동일 형식은 오류가 아니라 `건너뜀`으로 집계.
- 결과 화면과 결과 저장 파일은 `성공/실패/건너뜀/취소됨` 집계를 일관되게 사용.
- 동일 형식만 선택된 경우도 결과 저장 가능해야 함.
- 결과 CSV/JSON에는 `created_files`, `output_size`, `output_mtime`, `save_format`, `progid_used` 감사 필드를 유지.

7. 강제 종료 범위 제한 유지
- 시스템 전체 한글 프로세스 종료로 되돌리지 말고, 앱이 추적한 PID만 종료.

8. 배포 제약 고려
- `hwp_converter.spec`의 `hiddenimports`, `uac_admin=True`, excludes 전략을 손상시키지 말 것.

## 7. 확장성 평가

### 7.1 강점
- 비동기 스캔/변환 스레드 분리 완료.
- 변환 포맷 메타데이터(`FORMAT_TYPES`) 중심 확장 구조.
- `MainWindow`는 조립 루트로 축소되고 UI 런타임 책임이 컨트롤러별로 분리됨.
- 레이아웃 빌더는 `MainWindowCallbacks`로 시그널 연결을 주입받아 직접 underscore 메서드에 덜 결합됨.
- 변환 안정성 관련 폴백/예외 처리 경험치가 코드에 축적됨.

### 7.2 한계
- 컨트롤러가 Qt 위젯을 직접 다루므로 GUI 경계의 수동/오프스크린 검증은 계속 필요합니다.
- 실제 HWP COM 경로는 설치 환경 의존성이 커서 자동 테스트와 별도로 수동 검증 비중이 높습니다.
- 설정 스키마 마이그레이션은 기본값 병합 후 타입/범위 정규화를 수행하며, v8.7에서 `config_version=2`입니다.
- 향후 기능 추가 시 새 컨트롤러 책임 경계를 넘는 상호 호출이 늘어나지 않도록 주의해야 합니다.

## 8. 추천 기능 추가 항목 (우선순위)

### 8.1 단기(낮은 리스크)
1. 변환 프리셋 저장/불러오기
- 예: "PDF-사내공유", "DOCX-검수용"
- 영향 영역: 설정 로드/저장, UI(프리셋 콤보), `_save_settings`, `_start_conversion`

2. 출력 파일명 템플릿
- 예: `{name}_{date}` `{name}_{format}`
- 영향 영역: `_collect_tasks`, `_adjust_output_paths`

3. 백업 보존 정책 확장
- 예: 오래된 백업 자동 정리, 지정 폴더 백업
- 영향 영역: 설정, UI 옵션, `_create_backup`

### 8.2 중기(중간 리스크)
5. 작업 큐 저장/복원
- 대량 작업 중단 후 재실행용 큐 파일
- 영향 영역: `ConversionTask` 직렬화, `MainWindow`, 설정/파일 I/O

6. 변환 전 검증 대시보드
- "권한 없음", "경로 문제", "지원 안 되는 확장자" 사전 표시
- 영향 영역: `_collect_tasks`, 유틸 함수, UI 다이얼로그

7. 출력 후 후처리 훅
- 예: 변환 후 폴더 자동 열기, 파일 압축(zip), 로그 첨부
- 영향 영역: `_on_task_completed`, 새로운 후처리 서비스 함수

8. 사용자 로그 뷰어 탭
- Rotating 로그를 GUI에서 필터 조회
- 영향 영역: UI 탭 추가, 로그 파일 read-only 파서

### 8.3 장기(높은 리스크)
9. 플러그인형 포맷/후처리 확장
- 현재는 `FORMAT_TYPES` 고정 구조. 동적 확장으로 전환 시 설계 변경 필요.

10. 멀티 프로세스 변환 분산
- HWP COM 특성상 프로세스 안정성/라이선스/충돌 검증 선행 필요.

## 9. 안전한 구조 개선 제안
현재 패키지 분리 이후에도 아래 개선 여지는 남아 있습니다:

1. 컨트롤러 간 의존 방향 유지
- `MainWindow`를 경유한 위임은 호환용으로 유지하되, 신규 기능은 해당 책임 컨트롤러 안에서 먼저 닫히도록 설계

2. UI 액션 서비스화
- 폴더 열기, 실패 목록 내보내기, 사용자 알림 정책을 더 작은 서비스로 분리 가능

3. GUI/COM 검증 보강
- Qt 상호작용 테스트와 `tools/hwp_com_smoke.py`는 추가됐으므로, 실제 HWP COM 설치 환경에서는 스크립트와 수동 점검을 함께 사용할 수 있음

4. 빌드 자동화
- `pyright`, `pytest`, `pyinstaller`를 묶는 CI 스모크 파이프라인 추가 가능

## 10. 기능 추가 작업 시 권장 순서
1. `update_history.md`에 변경 목표/버전 초안 기록
2. UI 추가 전에 상태/설정 스키마를 먼저 설계
3. 워커 로직 변경 시 취소/강제종료 플로우 먼저 점검
4. `hwp_converter.spec` 영향 여부 확인 (새 의존성/hidden import)
5. 수동 테스트 체크리스트 실행

## 11. 수동 테스트 최소 체크리스트
1. 관리자 권한 실행 여부 확인
2. 파일 모드: 드래그 드롭/추가/제거/전체제거
3. 폴더 모드: 하위폴더 포함 on/off 파일 수 미리보기
4. 동일 형식 입력 건너뜀과 사전 점검 다이얼로그
5. 포맷별 변환 성공/실패 처리
6. overwrite on/off 파일명 충돌 처리
7. 결과 다이얼로그(실패 목록 저장, 산출물 감사 필드가 포함된 CSV/JSON 저장, 폴더 열기)
8. 취소 후 강제 종료 경로
9. 백업 옵션 on/off와 실패 자동 재시도
10. 앱 종료 시 트레이/토스트/워커 정리

## 12. 결론
- 이 프로젝트는 "안정화된 COM 자동화 + 고도화된 PyQt UI" 구조이며, 기능 확장 여지는 충분합니다.
- 다만 핵심 안정성 로직(SaveAs 폴백, COM 초기화, 네이티브 DnD)은 절대적인 보호 대상입니다.
- 가장 효율적인 확장 전략은 "설정/결과/검증/자동화 편의 기능"부터 단계적으로 추가하는 방식입니다.

## 13. 정적 분석 및 인코딩 기준 (2026-03-10)
- `pyrightconfig.json`이 저장소 기본 정적 분석 기준이며, `basic` 모드에서 오류 0건을 유지합니다.
- PySide6의 `menuBar()`, `statusBar()`, `style()`, `mimeData()` 등 `Optional` 반환값은 직접 체이닝하지 않고 로컬 변수 + `None` 가드로 처리합니다.
- COM 객체는 동적 호출 그대로 두지 않고 최소 `Protocol` 타입을 선언해 Pylance가 `None`/동적 속성 오류를 남기지 않게 유지합니다.
- 텍스트 파일은 `.editorconfig` 기준으로 UTF-8, LF, final newline을 사용합니다.

## 14. 버전 동기화 기준

### v9.1.2 UI/UX 리팩토링 (2026-10-02)
- 앱 버전과 PyInstaller 산출물 이름은 `9.1.2` / `HWP변환기_v9.1.2.exe`(릴리즈 `HwpMate-v9.1.2.exe`)입니다.
- 테마(`ui/theme/`: palette·stylesheet·icons·manager), 토스트 오버레이, 입력→변환 흐름 변경은 `update_history.md` 2026-10-02 항목을 참고하세요.

### v9.1.1 감사 조치 (2026-09-15)
- 앱 버전과 PyInstaller 산출물 이름은 `9.1.1` / `HWP변환기_v9.1.1.exe`(릴리즈 `HwpMate-v9.1.1.exe`)였습니다.
- 한글 2022(12.0.0.4605) 실측 기준: 이미지 산출물 `{stem}NNN`, ODT 형식 문자열 `ODF`, `Clear(3)` 원본 저장, 호환 문서 WPF 확인 창.
- GUI·CLI가 `task_runner`를 공유하며, CLI는 단일 인스턴스 잠금·`--report`·`--no-auto-continue`를 지원합니다.
- 실제 COM 검증: 11개 형식 × 2쪽 문서, 복합 문서(표·각주·다단·수식) DOCX/RTF/ODT/PDF/PNG, GUI 워커 E2E, CLI E2E 모두 성공 (`PROJECT_AUDIT.md` §10).

### v9.0 (2026-08-04)
- 공식 지원 Python 버전은 3.10 이상입니다.
- 앱 버전과 PyInstaller 산출물 이름은 `9.0` / `HWP변환기_v9.0.exe`입니다.
- README는 사용 방법·프로그램 설명 중심입니다.
- PDF: 기본 `saveas_first`, 인쇄 방식 1쪽씩 best-effort, 물리 Print Execute 금지 (`hwp_print_settings`).
- `.gitignore`는 `build/`, `dist/`, PyInstaller 중간 산출물, 캐시, `backup/`, COM 스모크/결과 리포트 산출물을 제외합니다.
- 실제 한글 COM 동작은 자동 테스트와 별도로 `HWP_COM_SMOKE_TEST_CHECKLIST.md` 기준 수동 검증이 필요합니다.

### v8.7 (2026-04-27, 참고)
- 당시 앱 버전과 산출물 이름은 `8.7` / `HWP변환기_v8.7.exe`였습니다.
- 2026-05-12 기능 리스크 보강 내역은 `update_history.md`와 본 구조 분석 문서에 반영되어 있습니다.
