# HWP COM 수동 검증 체크리스트

- 대상: 현재 소스 및 해당 릴리스 빌드
- 목적: 단위 테스트로 확인하기 어려운 한컴오피스 한글 COM 자동화, 관리자 권한 GUI, 실제 파일 저장 동작을 배포 전 확인합니다.

## 준비

- Windows 10/11 64-bit
- Python 3.10 이상 또는 검증 대상 포터블 EXE
- 한컴오피스 한글 2018 이상 설치
- 관리자 권한으로 앱 실행
- 테스트용 `.hwp`, `.hwpx` 문서 각 1개 이상
- CLI 보조 검증 시 관리자 권한 PowerShell에서 `python tools/hwp_com_smoke.py --input <샘플.hwp> --format PDF --output-dir <출력폴더>` 실행

실제 문서 없이 재현하려면 설치된 한글에서 합성 문서 두 개를 생성한다. 생성기는 고정된 90줄 입력을 사용하며, 파일 해시와 저장 메타데이터는 한글 버전 및 실행 환경에 따라 달라진다.

```powershell
$qaInput = Join-Path $env:TEMP ('hwpmate-qa-' + [guid]::NewGuid())
python tools/hwp_com_smoke.py --generate-fixtures $qaInput
python tools/hwp_com_smoke.py --input (Join-Path $qaInput 'sample.hwp') --formats PDF,DOCX,HWPX,HTML,PNG --output-dir (Join-Path $qaInput 'out')
python tools/hwp_com_smoke.py --input (Join-Path $qaInput 'sample.hwpx') --formats HWP,PDF --output-dir (Join-Path $qaInput 'out-hwpx')
```

### 검증 환경과 기대 결과

실제 COM 자동 회귀는 Actions의 **HwpMate COM regression**에서 실행한다. 정품 한글 2022 또는 2024와 PDF 프린터가 설치된 전용 Windows x64 러너를 각 버전에 맞는 `hwp-2022` 또는 `hwp-2024` 라벨로 등록한다. 한글을 실행할 수 있는 관리자 사용자 세션에서 러너를 운영한다. 러너가 준비되면 수동 실행할 수 있으며, `HWPMATE_COM_QA_ENABLED=true`를 설정하면 주간 일정에 포함된다. 자동 검증은 합성 HWP/HWPX, `GetTextFile` 복구 결과의 HWP 5 구조와 재개방, DOCX·RTF의 `savesametime` 사용 여부에 따른 대화상자 응답 횟수와 출력 비교, PDF 두 전략, 다중 페이지 PNG 및 원본 해시를 확인한다.

관리자 GUI 드롭·호환 대화상자와 서로 다른 실제 볼륨 간 포터블 EXE 교체·롤백은 아래 수동 항목에서 확인한다. 검증 결과에 Windows, 한글 버전과 빌드, 권한, PDF 엔진, 출력을 다시 열었는지 기록한다.

| 환경 | 확인할 동작 |
| --- | --- |
| Windows 10/11 x64, 지원 한글 2018/2020/2022/2024 설치 | 지원 버전별로 합성 HWP/HWPX 변환, PDF 양쪽 엔진, DOCX 확인 창, 3쪽 이미지, 출력 재개방을 확인한다. |
| Windows 11 ARM64 | ARM64 소스 실행 환경 또는 배포 대상 ARM64 빌드와 지원 한글 조합을 기록한다. 폴더 스캔, 긴 경로, 출력 검증 및 소유 PID 정리를 확인한다. |
| Windows의 한글 2022 교육기관용 12.0.0.4645 | 별도 HWP 저장 유지 모드에 대해 아래 전용 점검을 실행한다. |
| 폐기 가능한 Windows 배포 VM | 사용자 데이터와 다른 NTFS 볼륨에 포터블 EXE를 배치한다. 서명된 업데이트 적용과 결과 실행을 확인한다. 복사 실패와 스모크 실패를 각각 주입해 이전 EXE가 유지되는지 확인한다. |
| Linux/macOS MCP | stdio 기능 조회와 두 프로세스의 작업 폴더 잠금을 확인한다. 변환 제출은 `PLATFORM_UNSUPPORTED`로 끝나야 한다. |

- [ ] 실패한 PDF 덮어쓰기, 교체 전 취소, 교체 직전 외부 파일 생성을 모의해 기존 또는 외부 출력의 바이트가 유지되는지 비교한다.
- [ ] 250자, 259자, 260자 경계의 경로에서 HWP 임시 출력 이름과 최종 경로를 확인한다. GUI가 긴 경로를 사전 점검에서 안내하고, CLI가 실제 저장 실패와 정상 결과를 구분하는지 기록한다.

## 기본 실행

- [ ] 관리자 권한 실행 시 경고 없이 메인 창이 열린다.
- [ ] 일반 권한 실행 시 관리자 권한 필요 안내가 표시된다.
- [ ] 이미 실행 중인 상태에서 두 번째 앱을 실행하면 "이미 실행 중" 안내 후 종료된다.
- [ ] 파일 모드에서 `.hwp`, `.hwpx` 파일 추가가 가능하다.
- [ ] 폴더 모드에서 하위 폴더 포함 on/off에 따라 미리보기 파일 수가 바뀐다.
- [ ] 관리자 권한 상태에서도 탐색기 드래그 앤 드롭이 동작한다.

## 패키지 분할 회귀 확인 (2026-08-05)

- [ ] 기존 import 경로로 앱/스모크가 기동된다 (`hwpmate.services.hwp_converter`, `windows_integration` 등).
- [ ] PDF 변환 1건: SaveAs 폴백·`export_method` 감사 필드 정상.
- [ ] 관리자 DnD·보안 전면화 경로가 패키지 분리 후에도 동작한다.
- [ ] `pyinstaller hwp_converter.spec` 빌드 exe가 기동·변환 1건 성공한다.

## 감사 잔여 개선 회귀 (2026-08-05)

- [ ] **다른 한글 창을 연 채** 변환: 기존 편집 창이 숨겨지지 않는다 (PID 추적 성공/실패 각각).
- [ ] PID 추적 실패 시 상태바에 프로세스 추적 제한 표시, 강제 종료 비활성 안내.
- [ ] PDF SaveAs 경로 산출물이 유효한 PDF(`%PDF`)인지 확인. 손상 시 실패 또는 PrintToPDF 폴백.
- [ ] 변환 옵션 **PDF 내보내기** 콤보: SaveAs 우선 / PrintToPDFEx 우선 전환 후 재시작 없이 반영(설정 저장 포함).
- [ ] **백업 보관 개수** 스핀 변경 후 동일 파일 반복 변환 시 오래된 백업이 정리된다.
- [ ] 실패 재변환 preflight 중 `Ctrl+Enter`/변환 시작이 이중 워커를 띄우지 않는다.
- [ ] 폴더 스캔 후 약 2분 이상 대기했다가 변환 → 변환 직전 재스캔(또는 최신 캐시)이 동작한다.
- [ ] (가능 시) 경로 길이 240자 이상 샘플: 경고 표시. 260자 이상: 사전 점검에서 시작 차단.
- [ ] 암호 문서 Open 실패 시 결과/오류에 암호·보호 안내 문구가 보인다.

## 한글 2022 실측 결함 회귀 (2026-09-15)

- [ ] 전 형식 스모크: `python tools/hwp_com_smoke.py --input <2쪽 이상 샘플.hwp> --formats PDF,DOCX,HWPX,ODT,HTML,RTF,TXT,PNG,JPG,BMP,GIF --output-dir <폴더> --allow-non-admin` → 전부 `성공`.
- [ ] PNG/JPG/BMP/GIF 결과 `created_files`에 `문서001.png`, `문서002.png`…가 기록되고 실패로 판정되지 않는다.
- [ ] ODT 결과 `save_format`이 `ODF`이고 `.odt`(ZIP, `PK` 헤더)가 생성된다.
- [ ] 표·각주가 있는 문서 → DOCX/RTF 변환 시 「호환 문서 — 배치가 변경될 수 있습니다」 창에서 **멈추지 않고** 진행되며, 결과 경고에 자동 계속 횟수가 표시된다. (옵션을 끄면 창에서 멈추는지도 확인)
- [ ] 폴더에 `a.hwp`, `a.hwpx`를 두고 「기존 파일 덮어쓰기」 + HWP 변환 → 원본 `a.hwp`는 그대로이고 결과는 `a (1).hwp`, 사전 점검에 「원본 한글 문서 보호」 경고가 보인다.
- [ ] 폴더에 `report.hwp`만 두고 PNG 변환(같은 위치) → 출력 이름에 `(1)`이 붙지 않는다.
- [ ] `report.hwp`, `report_1.hwp`를 반복 변환(백업 보관 3) → `report_1`의 백업이 `report` 정리 때문에 사라지지 않는다.
- [ ] 하위 폴더가 많은 대형 폴더(스캔 수 초 이상) 또는 네트워크 드라이브에서 폴더 모드 변환이 사전 점검까지 진행된다.
- [ ] 업데이트 다운로드 완료 후 변환 중 「지금 재시작하여 적용」 → 적용이 보류되고 변환이 계속된다.
- [ ] CLI: GUI를 연 상태에서 `--input` 실행 시 "이미 실행 중" 오류로 종료, GUI 종료 후 `--report result.json`으로 결과가 저장되고 기본 백업이 생성된다.

## MainWindow 컨트롤러 분리 회귀 확인

- [ ] 테마 전환, 형식 카드 선택, 폴더/파일 모드 전환이 즉시 UI에 반영된다.
- [ ] 파일 모드에서 파일 추가, 선택 제거, 전체 제거 후 상태바 파일 수가 정확히 갱신된다.
- [ ] 폴더 모드에서 형식 변경 또는 하위 폴더 포함 on/off 변경 시 미리보기 스캔이 다시 시작된다.
- [ ] 시스템 트레이 열기/종료 메뉴와 `Ctrl+O`, `Ctrl+Shift+O`, `Ctrl+Enter`, `Esc` 단축키가 동작한다.
- [ ] 변환 중 입력 위젯이 비활성화되고, 취소 또는 완료 후 기존 상태로 복구된다.
- [ ] 변환 중 `Ctrl+Enter`, 메뉴의 파일 추가/폴더 선택/삭제, 네이티브 드롭이 새 작업이나 스캔을 시작하지 않는다.

## 변환

- [ ] HWP -> PDF 1건이 성공하고 결과 PDF가 0바이트보다 크다.
- [ ] HWPX -> PDF 1건이 성공하고 결과 PDF가 0바이트보다 크다.
- [ ] (가능 시) 인쇄방식이 모아찍기로 저장된 샘플 HWP → PDF 시 1쪽씩(모아찍기 해제)으로 나오는지 확인.
  - `pdf_export_mode=print_to_pdf_ex_first` 로 한 번, `saveas_first` 로 한 번 비교 권장.
- [ ] 기본 프린터가 **물리 프린터**인 PC에서 대량 PDF 변환 시 **실제 출력 0건** (Print Execute 미사용 회귀).
- [ ] 결과 JSON/CSV 에 `export_method` 필드가 채워지는지 확인 (`saveas_2` / `print_to_pdf_ex` 등).
- [ ] (가능 시) 비규격/B4 용지 문서 → SaveAs 우선 시 용지 크기 유지 여부 기록.
- [ ] HWP -> DOCX 1건이 성공한다.
- [ ] HWPX -> HWP 1건이 성공한다.
- [ ] HWP -> HWPX 1건이 성공한다.
- [ ] DOCX·RTF·ODT·TXT: 기존 출력이 있는 상태에서 모의 부분 쓰기 후 실패를 재현하면 기존 바이트가 보존된다 (E1 스테이징 반영).
- [ ] DOCX·RTF 호환 옵션 양쪽(`--try-savesametime`·`--no-try-savesametime`)에서 저장 순서와 출력 갱신 검사를 확인한다.
- [ ] ODT·TXT: 합성 텍스트 저장이 성공하고 빈 결과·무출력 실패 시 기존 결과가 유지된다.
- [ ] 덮어쓰기 미허용 + 기존 출력 조건에서 실패 후 한글 세션에 열린 문서가 남지 않는지 확인한다 (ISSUE-001 회귀).

## 한컴 업데이트 이후 HWP ↔ HWPX 저장 회귀 검증

한컴오피스 업데이트로 기본 저장 형식이 HWPX로 바뀌거나 저장 확인 창이 추가된 환경에서는 아래 항목을 추가로 확인합니다.

- [ ] `python tools/hwp_com_smoke.py --input <샘플.hwpx> --formats HWP,DOCX,PDF --output-dir <출력폴더>`를 실행한다. HWP의 `is_valid_hwp5`와 `hwp5_reopened`, PDF의 `is_valid_pdf`가 모두 `true`여야 한다.
- [ ] 별도 출력 폴더에서 `--formats HWP --hwp-get-text-file`로 다시 실행한다. `export_method`가 `get_text_file_hwp`이고 HWP 5 구조 검사와 재개방이 성공하는지 확인한다.
- [ ] `--password-input <암호문서>`로 암호 HWP와 HWPX를 각각 검증한다. `password_input_rejected`가 `true`이고 같은 세션에서 이어지는 일반 문서 변환이 성공해야 한다.
- [ ] DOCX·RTF를 별도 폴더에 `--try-savesametime`과 `--no-try-savesametime`으로 변환한다. `savesametime` 사용 시 `compat_dialog_responses`와 호환 창 출현 여부를 확인하고, 양쪽 파일의 본문과 서식을 비교한다.
- [ ] `--try-message-box-mode`로 확장 비트마스크를 시험할 때는 복구, 변환 계속, 변경 저장 확인창의 응답과 부작용을 기록한다.
- [ ] 고급 열기 옵션은 `--open-args`로 한 항목씩 바꾸고 변경 추적·구형 글꼴 문서의 PDF와 이미지를 비교한다.
- [ ] `python tools/hwp_com_export_probe.py --input <샘플.hwp> --output-dir <실험폴더>`로 BMP 및 PDF 후보를 점검한다. `FileSaveAsPdf`는 COM 등록 여부를, `CreatePageImage`는 페이지별 BMP 출력과 크기를 확인한다.
- [ ] `HWPX -> HWP` 변환 중 새 확인/안내 대화상자에서 멈추지 않는지 확인. 멈추는 경우 창 제목을 기록해 `hwpmate/windows_integration/hwp_dialog_responder.py`의 `COMPAT_DIALOG_TITLES` 보완 대상으로 반영.
- [ ] `HWP -> HWPX` 변환 결과 `.hwpx`가 실제 ZIP(`PK\x03\x04`) 시그니처로 저장되는지 확인.
- [ ] 이미지 형식(PNG/JPG/BMP/GIF) 중 1개 이상을 변환하고, 현재 한글 버전에서 생성되는 출력 형태를 기록한다.
- [ ] HTML 또는 이미지 변환에서 기본 파일 외 보조 산출물이 생기는 경우 결과 JSON의 `created_files`에 기록된다.
- [ ] 동일 형식 변환(HWP -> HWP 또는 HWPX -> HWPX)은 변환 없이 `건너뜀`으로 표시된다.

## 편집기 HWP 저장 유지 모드

- [ ] `--smoke`가 `hwp_save_hook_bundled: true`를 출력한다. PyInstaller로 만든 실행 파일에서도 같은 결과가 나와야 한다.
- [ ] 한글 2022 교육기관용 `12.0.0.4645`에서 한글 종료 후 **파일 → 한글 열기 (HWP 저장 유지)**를 선택한다. CLI는 `python hwptopdf-hwpx_v4.py --open-hwp-save-mode <샘플.hwp>`로 실행한다.
- [ ] 시작 확인 중에는 메뉴가 비활성화되고, 시작 확인이 끝나면 다시 활성화된다. `request-accepted` 상태에서 **적용 대기**, `compiled` 상태에서 **적용 확인**이 표시된다. 이후 실패가 감지되면 경고의 **로그 열기**로 같은 세션의 로그가 열린다.
- [ ] 파일 개별 선택 모드에서 문서 한 개를 선택해 우클릭하고 **HWP 저장 유지 모드로 열기**를 선택한다. 그 문서가 한글에서 열리며, 선택이 없거나 여러 개를 선택한 경우에는 이 메뉴가 표시되지 않는다.
- [ ] 스크래치 HWP를 편집하고 `.hwp`로 새로 저장한다. 생성된 파일의 실제 구조가 HWP 5이며 같은 이름의 `.hwpx`가 생성되지 않았는지 확인한다. `%LOCALAPPDATA%/HwpMate/save-hook/session-*.log`에는 동일 PID의 `il-installed`와 `compiled` 기록이 있어야 한다.
- [ ] 한글이 열린 상태와 지원 목록에 없는 빌드에서 실행을 요청한다. 상태 메시지를 확인하고 새 편집 프로세스가 생성되지 않았는지 확인한다.
- [ ] HwpMate를 종료한 뒤 별도로 열린 편집기의 문서를 계속 편집할 수 있는지 확인한다.

## 안전장치

- [ ] 변환 전 `backup/` 폴더에 원본 백업이 생성된다.
- [ ] 원본 백업 옵션을 끄면 `backup/` 파일이 새로 생성되지 않는다.
- [ ] 백업 보관 개수 설정을 낮추면(예: 3) 초과 백업이 정리된다.
- [ ] 기존 `backup/` 폴더가 있는 폴더를 변환해도 하위 백업 파일은 변환 대상에 포함되지 않는다.
- [ ] 출력 파일명이 충돌하면 번호 또는 타임스탬프가 붙은 새 이름으로 저장된다.
- [ ] PNG/HTML 등 보조 산출물이 이미 있는 경우에도 덮어쓰기 해제 상태에서는 새 이름으로 저장된다.
- [ ] `기존 파일 덮어쓰기`가 켜져 있어도 같은 실행 배치 안의 중복 출력 경로는 새 이름으로 분리된다.
- [ ] 기존 출력 파일이 갱신되지 않은 경우 기존 파일 존재만으로 성공 처리되지 않는다.
- [ ] 실패 자동 재시도 횟수를 0~3으로 바꿀 수 있다.

## 결과와 종료

- [ ] 사전 점검 다이얼로그에 실행 대상, 건너뜀, 출력 경로, 백업 설정, 입력/출력 차단 오류, HWP COM ProgID 상태가 표시된다.
- [ ] 결과 다이얼로그에 성공/실패/건너뜀/취소됨 집계가 표시된다.
- [ ] 결과 CSV 저장 시 `retry_count`, `backup_file`, `backup_error`, `created_files`, `output_size`, `output_mtime`, `save_format`, `progid_used` 열이 포함된다.
- [ ] 결과 JSON 저장 시 `created_files`가 배열로 저장되고 동일 감사 필드가 포함된다.
- [ ] 결과 TXT/CSV/JSON 저장 중 실패해도 `.tmp` 파일이 남거나 부분 파일이 최종 결과로 보이지 않는다.
- [ ] 보안 모듈 등록 실패 또는 앱 소유 PID 추적 실패 시 결과 경고에 표시된다.
- [ ] 최초 변환 후 `%LOCALAPPDATA%\HwpMate\security\FilePathCheckerModuleExample.dll` 이 생성된다.
- [ ] 보안 모듈 정상 설치 환경에서 파일 Open 시 허용 팝업이 뜨지 않거나 현저히 줄어든다.
- [ ] 변환 중 콘솔(`tasklist` 등) 창이 반복 플래시되지 않는다.
- [ ] 변환 중 앱 소유 한글 **메인 편집 창**이 장시간 전면에 남지 않는다(연결·Open 직후 best-effort 숨김; 기동 순간 짧은 깜빡임은 허용).
- [ ] 보안·허용 대화상자는 숨기지 않고 전면화/확인 가능하다.
- [ ] 변환 중 다른 한글 문서를 편집해도 편집 창 포커스가 과도하게 탈취되지 않는다(소유 PID/보안 창 위주).
- [ ] 「모두 허용」 자동 시도 옵션을 끄면 자동 클릭이 수행되지 않는다.
- [ ] 폴더 미리보기 스캔이 진행 중일 때 변환 시작 → 스캔 완료 후 캐시로 계획되고 UI가 장시간 멈추지 않는다.
- [ ] 스캔/계획 대기 중 변환 연타·드롭·폴더 변경이 차단된다 (`is_planning`).
- [ ] 설정만 복원한 폴더로 앱을 다시 열면 미리보기 스캔이 자동 시작된다.
- [ ] 스캔 후 파일을 대량 삭제하고 변환하면 캐시 신선도 경고 또는 재스캔 유도가 동작한다.
- [ ] 실패 목록 TXT 저장이 동작한다.
- [ ] 변환 중 취소가 동작하고 남은 항목이 `취소됨`으로 표시된다.
- [ ] 무응답 상태에서 강제 종료는 앱이 띄운 한글 프로세스에만 적용된다.
- [ ] 변환 중 창 닫기 시 취소/종료 대기 흐름이 동작한다.
- [ ] 실패가 포함된 작업 완료 후 상태바의 한글 상태가 즉시 정상 대기로 덮이지 않는다.
