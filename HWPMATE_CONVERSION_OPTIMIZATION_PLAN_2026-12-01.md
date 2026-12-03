# HwpMate 변환 최적화 및 HWPX 강제전환 방어 구현 우선순위 계획서

> **대상 저장소:** `twbeatles/HwpMate` (`d:\twbeatles-repos\HwpMate`)
> **참고 저장소:** `twbeatles/HwpLegacySave` (`d:\twbeatles-repos\HwpLegacySave-clean`, 커밋 기준 v1.4.3 / `67ee920` 작업 트리)
> **작성일:** 2026-12-01 (KST)
> **기반 근거:** 한컴오피스 한글 2022 (`Office 2022\HOffice120\Bin`, `Hwp.exe` `12.0.0.4645` SHA-256 `8211F34ED67E169C7A957A91BBACB6AA0DED64F642C3E5B112B1EA56CD6BCDD4`) 바이너리 정적 역공학(REA CLI + TypeLib + `pefile` + `dumpbin /DISASM`) 및 `HwpLegacySave` 설계·감사 문서 분석
> **상태** HWP 5 출력 복구와 편집기 저장 유지 모드를 구현했습니다. 후속 변경에서 HWP/HWPX 출력 충돌 보호와 공통 구조 검사, 실제 COM 회귀를 보강했습니다. 메시지박스 확장과 P2 후보는 비교 단계입니다. [변경 이력](update_history.md) · [COM 검증 절차](HWP_COM_SMOKE_TEST_CHECKLIST.md)

---

## 0. 에이전트 최상위 실행 원칙 및 절대 불변식

이 문서를 받아 구현을 수행하는 코딩 에이전트는 **코드를 수정하기 전에** [AGENTS.md](AGENTS.md) 및 [tests/test_forbidden_patterns.py](tests/test_forbidden_patterns.py)의 규칙을 반드시 준수해야 한다.

1. **문서 닫기:** 항상 `Clear(option=1)`(버림)만 사용한다. `Clear(2)`/`Clear(3)`은 원본을 디스크에 저장하므로 **절대 금지**.
2. **물리 인쇄 금지:** `CreateAction("Print").Execute` 등 `PrintToPDFEx` 이외의 `.Execute()` 호출 금지.
3. **강제 종료·창 제어 범위:** `taskkill`은 반드시 `/PID` 지정만 사용(`/IM` 전역 종료 금지). `owned_pids`는 toolhelp 단독 차집합이 아니라 `select_com_launched_pids`로 COM(`svchost.exe`) 실행 여부를 검증한 PID만 확정한다.
4. **GUI·CLI 공통 경로:** 변환 로직은 `HWPConverter`([converter.py](hwpmate/services/hwp_converter/converter.py))와 `task_runner`([task_runner.py](hwpmate/workers/conversion_worker/task_runner.py))가 공유한다. GUI 전용/CLI 전용으로 분기 누락을 만들지 않는다.
5. **원본 문서·기존 산출물 보호:** 기존 `.hwp`/`.hwpx` 경로를 출력으로 덮어쓰지 않는다(`TaskPlanner`). 실패 시 정리(`remove_new_attempt_artifacts`)는 시도 전에 이미 존재했던 파일을 절대 삭제하지 않는다.
6. **인코딩·포맷·검증 게이트:** `.editorconfig` 기준 `utf-8` / `LF` 줄바꿈을 유지한다. 각 단계 완료 후 `pytest`와 `pyright .`(0 errors)를 반드시 통과시킨다.
7. **추측 금지:** 정적 역공학으로 확인한 플래그라도 실제 한글 COM 동작(레이아웃·부작용·에러 메시지)은 반드시 [tools/hwp_com_smoke.py](tools/hwp_com_smoke.py) 실측으로 확인한 뒤 기본값으로 승격한다.

---

## 1. 역공학 및 `HwpLegacySave` 분석 요약

### 1.1 한컴 2022 바이너리에서 확인된 변환 마찰 원인

| 영역 | 현재 `HwpMate` 동작 | 바이너리 정적 분석 사실 (`HOffice120\Bin`) | 영향 |
|---|---|---|---|
| **메시지박스 모드** | [converter.py#L208](hwpmate/services/hwp_converter/converter.py#L208)에서 `hwp.SetMessageBoxMode(0x00000001)` 호출 | `HwpAutomation.dll` `0x10090d70`→`0x10090e30` 디코더는 24비트를 `MB_*` 니블별(4비트)로 해석. `0x1`은 **`MB_OK` 1종만** 자동 OK 처리. `OK/Cancel`(`0x10`/`0x20`), `Yes/No`(`0x10000`/`0x20000`), `Yes/No/Cancel`(`0x1000`/`0x2000`/`0x4000`) 등은 통과됨. `HwpApp.dll` 다수 분기도 `0x10` 및 상위 워드 `0x00010000`/`0x00020000`을 검사. | 확인/경고 창 다수가 여전히 뜰 수 있음 |
| **Open 옵션** | [converter.py#L416](hwpmate/services/hwp_converter/converter.py#L416)에서 `hwp.Open(input_str, "", "forceopen:true")`만 전달 | `HwpApp.dll` `CHncFileArg::_IsTrue`: `suspendpassword` 기본 `0`(암호 문서 시 모달 창 띄워 COM 무한 대기), `lock` 기본 `1`(잠금), `versionwarning` 기본 `(mode>>4)&1^1`(버전 경고), `dsnotverify` 기본 `0`(전자서명 검증 팝업 `0x2FB`), `noscript` 기본 `0`(스크립트 경고/실행), `notrackchange`/`trackchangefinal` 기본 `0`. *(주의: `suspendsignature:true`는 에러 `0x08000008`로 열기 자체를 중단)* | 암호 문서 Hang, 잠금·경고 팝업 노출 |
| **"호환 문서" 창** | [hwp_dialog_responder.py](hwpmate/windows_integration/hwp_dialog_responder.py) 스레드가 DOCX·RTF 저장 시 `"호환 문서"` WPF 창에 `'Y'` 키 전송 | `HwpApp.dll` `0x1004a299..0x1004a339`: `"clipboard"` 또는 `"savesametime"`이 참이면 호환성 검사 루프 및 `0x1004a950`(`IDD_CHECK_COMPATIBILITY_DOCUMENT_*`) 창 호출을 **완전히 건너뜀**. `HwpAppModule.dll` `0x1006e9ac`도 내부에서 `"savesametime:true"`를 사용. | 백그라운드 키 전송 지연·창 깜빡임 발생 |
| **COM ProgID 순서** | [constants.py#L84-L88](hwpmate/constants.py#L84-L88): `HWPControl.HwpCtrl.1` → `HwpObject.HwpObject` → `HWPFrame.HwpObject` | 현재 64/32비트 레지스트리에서 앞 2개 ProgID는 **미등록(`NOT FOUND`)**, `HWPFrame.HwpObject`(`.1`, `.2`)만 32비트 `WOW6432Node`에 등록됨. | 매 초기화마다 2회 CLSID 조회 실패 후 3번째로 폴백 |
| **`.hwp` 출력 검증** | [artifact_snapshot.py](hwpmate/services/hwp_converter/artifact_snapshot.py)의 `validate_document_signature`가 `OLE2_MAGIC`/`HWP3_MAGIC`/`ZIP_MAGIC` 헤더(32B)는 이미 검사하나, CFB 내부 `FileHeader`/`DocInfo` 스트림과 HWP5 버전·최소 크기 검증 및 `GetTextFile("HWP", "")` 폴백은 없음 | 교육기관용·공공기관용 `Hwp.exe`(`12.0.0.4645`)는 `ConvertToHwpxPath`로 `.hwp`를 `.hwpx`로 강제 전환함. 헤더 외 내부 구조 손상·부수 `.hwpx` 생성 시 추가 검증 및 자동 폴백 복구가 필요. | 헤더 검증은 동작 중(`0418f75`)이나 CFB 내부 손상 검증 및 실패 시 우회 복구 부재 |

### 1.2 `HwpLegacySave` 분석 및 `HwpMate` 적용 시사점

[HwpLegacySave](file:///d:/twbeatles-repos/HwpLegacySave-clean/README.md) 설계·호환성·감사 문서를 분석한 결과, 한컴의 `.hwpx` 강제 전환 구조와 방어 기법은 다음 두 갈래로 명확히 구분된다.

1. **한컴 2022(및 2018·2020·2024 2026-11 패치)의 HWPX 강제 전환 메커니즘**
   - `Hwp.exe`(`12.0.0.4645` x86 .NET Framework 4 WPF)의 `Hwp.HwpFrame::DoSaveDocument` / `DoSaveActiveDocument`가 저장 실행 직전 `Hwp.HwpFrame::ConvertToHwpxPath(ref string path, ref string format)`를 호출한다.
   - `ConvertToHwpxPath`는 ① `.hwp` 확장자, ② `"HWP30"` 아님, ③ 로컬 `file://` URI, ④ `HncCertificationProxy.IsGovernmentProduct()` 또는 `IsEducationProduct()` 참 — 이 4가지 조건이 맞으면 **사용자 환경설정과 무관하게** 경로를 `.hwpx`(`GetUniqueHwpxPath`)로, 형식을 `"HWPX"`로 바꾼 뒤 저장하고 안내 팝업(`ShowHwpxConvertedMessage`)을 띄운다.
   - `HwpLegacySave`는 이를 막기 위해 `Hwp.exe` 실행 시 x86 CLR 프로파일러(`HwpSaveHookProfiler.dll`, `COR_ENABLE_PROFILING=1`)를 붙이고, SHA-256·MVID·토큰 또는 IL 지문(`IsGovernmentProduct`/`IsEducationProduct` + `GetUniqueHwpxPath`)을 검증한 뒤 **`ConvertToHwpxPath`를 `false` 반환하도록 ReJIT**한다.

2. **`HwpMate`에서의 직접적 의미 (두 가지 방어 계층)**
   - **계층 1 — `HwpMate` 일괄 변환 파이프라인 자체의 HWP5 보장 (낮은 위험, 즉시 구현 가능):**
     - `HwpAutomation.dll` → `HwpAppModule.dll` → `HwpApp.dll`을 거치는 COM `SaveAs(..., "HWP")`는 `Hwp.exe`의 UI Actor(`SaveActor`, `SaveAsActor`) → `HwpFrame::DoSaveDocument`를 거치지 않으므로 `12.0.0.4645`에서는 직접 HWP5를 쓴다.
     - 현재 `main`(`0418f75`)에 `validate_document_signature`([artifact_snapshot.py](hwpmate/services/hwp_converter/artifact_snapshot.py))가 추가되어 `OLE2`/`HWP3`/`ZIP` 1차 매직 헤더 검사는 이미 동작 중이다. 여기에 **`SavedFileInspector` 수준(최소 크기 512B + CFB 내부 `FileHeader` `"HWP Document File"` v5 + `DocInfo` 존재 여부)으로 확장**하면 헤더만 맞고 본문이 비어 있거나 손상된 파일까지 차단할 수 있다.
     - 또한 `HwpLegacySave`의 [HwpxExport.cs](file:///d:/twbeatles-repos/HwpLegacySave-clean/private/save-hook/core/Execution/HwpxExport.cs#L347-L355)가 **실기 검증**했듯이, COM `hwp.GetTextFile("HWP", "")`는 `ConvertToHwpxPath`나 `SaveAs` 필터를 우회해 순수 Base64 HWP5 바이너리 스트림을 직접 반환한다. 이를 `SaveAs(..., "HWP")` 실패/오생성 시 폴백으로 넣으면 교육/공공기관용 한글에서도 HWP5 출력을 이중으로 보장할 수 있다.
   - **계층 2 — 사용자가 한글 GUI/세션에서 저장할 때의 HWPX 강제 전환 방지 (고위험·아키텍처 확장, P3):**
     - `HwpMate`가 DCOM(`DispatchEx`)으로 띄우는 `Hwp.exe -Automation`은 `DcomLaunch`(`svchost.exe`)가 부모이므로 부모 환경변수(`COR_ENABLE_PROFILING`)를 상속하지 못한다.
     - 따라서 `HwpMate`가 직접 사용자 한글 세션을 HWP 유지 모드로 띄우거나 자동화 프로세스까지 ReJIT로 보호하려면 `HwpLegacySave` 방식(x86 네이티브 CLR 프로파일러 + 빌드 검사기 + 단독 실행 후 ROT 바인딩 또는 `HwpSaveHook` 런처 연동)이 별도 모듈/옵션으로 필요하다.

---

## 2. 구현 우선순위 로드맵 (P0 → P3)

### 한눈에 보는 우선순위 표

| ID | 작업명 | 우선순위 | 예상 난이도 | 회귀 위험 | 실기 검증 필요 |
|---|---|---|---|---|---|
| **P0-1** | `Open()` 방어 옵션 확장 (`suspendpassword`, `lock`, `versionwarning`, `dsnotverify`, `noscript`) | **P0** | 낮음 | 낮음 | 필수 (암호/서명/구버전 샘플) |
| **P0-2** | `SetMessageBoxMode` 확장 비트마스크 적용 | **P0** | 낮음 | 중-낮음 | 필수 (대화상자 자동응답 부작용) |
| **P0-3** | `HWP_PROGIDS` 우선순위 재정렬 (`HWPFrame.HwpObject` 선두) | **P0** | 낮음 | 매우 낮음 | 권장 |
| **P0-4** | `SaveAs` 3-인자 `"savesametime:true"`로 `"호환 문서"` 창 선제 우회 | **P0** | 중-낮음 | 중간 (`AGENTS.md` SaveAs 폴백 순서 조율) | 필수 (DOCX/RTF 비교) |
| **P1-1** | `.hwp` 산출물 HWP5/OLE2 무결성 검증 & HWPX(`PK`) 강제전환 차단 (`SavedFileInspector` 정책 이식) | **P1** | 중간 | 낮음 | 필수 |
| **P1-2** | `HWP` 변환 실패/HWPX 오생성 시 `GetTextFile("HWP", "")` Base64 폴백 (`HwpxExport` 전략 이식) | **P1** | 중간 | 낮음 | 필수 (HWPX→HWP 실측) |
| **P1-3** | `tools/hwp_com_smoke.py`에 HWP5 검증·암호/호환문서 스모크 케이스 추가 | **P1** | 낮음 | 없음 | - |
| **P2-1** | 고급 `Open` 옵션 (`notrackchange`, `trackchangefinal`, `hft2ttf`, `backup:false`, `recovery`) 검증 및 옵션화 | **P2** | 중간 | 중간 (렌더링 차이 가능) | 필수 (변경추적/구폰트 문서) |
| **P2-2** | 창 플래시 추가 완화 (`IXHwpWindows.Item(0).Visible = False` 및 `WindowStyle` 실측) | **P2** | 낮음 | 낮음 | 필수 |
| **P2-3** | PDF `FileSaveAsPdf` 액션 / 이미지 `CreatePageImage` 스파이크 비교 | **P2** | 중-높음 | 높음 | 필수 (전수 품질 비교) |
| **P3-1** | `HwpLegacySave` 연동을 통한 **한글 세션/UI의 HWPX 강제전환 방지** (컴패니언 진단·런치 또는 ReJIT 내장 ADR) | **P3** | 높음 | 높음 (백신/서명/빌드/PID 소유권) | 필수 |

---

## 3. P0 상세 작업 지시서 (즉시 실행 가능 · 최고 ROI)

### [P0-1] `Open()` 방어 옵션 확장 (암호 Hang·잠금·경고창 차단)

- **수정 파일:**
  - [hwpmate/constants.py](hwpmate/constants.py) (상수 정의 권장)
  - [hwpmate/services/hwp_converter/converter.py#L416](hwpmate/services/hwp_converter/converter.py#L416)
- **현재 코드:**
  ```python
  open_result = hwp.Open(input_str, "", "forceopen:true")
  ```
- **변경 지침:**
  - 기본 Open 인자 문자열 상수를 아래 조합으로 정의한다.
    ```python
    DEFAULT_OPEN_ARGS = (
        "forceopen:true;lock:false;suspendpassword:true;"
        "versionwarning:false;dsnotverify:true;noscript:true"
    )
    ```
  - **금지 사항:** `"suspendsignature:true"`는 넣지 않는다. `HwpApp.dll` `0x104c580e`에서 전자서명 문서 열기를 에러 `0x08000008`로 즉시 중단시키기 때문이다. 서명 검증 팝업만 건너뛰고 변환을 계속하려면 반드시 **`dsnotverify:true`**(`0x101460cc`)만 사용한다.
  - 암호 문서가 `suspendpassword:true`로 열기 실패하면 `HwpApp.dll` `0x104c52ff`가 내부 정리 후 `Open()`이 `False`를 반환하므로, 기존 실패 분기(`Clear(option=1)` + `_open_failure_message`)가 그대로 동작하며 배치 Hang을 막는다.
- **검증 및 테스트:**
  - [tests/test_hwp_converter.py](tests/test_hwp_converter.py): `Open()` 3번째 인자에 필수 키들이 모두 포함되는지 단언하는 단위 테스트 추가.
  - 실측: 암호 걸린 `.hwp`/`.hwpx` 파일 넣었을 때 입력 대기 창 없이 실패 처리 후 다음 파일이 정상 변환되는지 확인.

### [P0-2] `SetMessageBoxMode` 확장 비트마스크 적용

- **수정 파일:**
  - [hwpmate/constants.py](hwpmate/constants.py)
  - [hwpmate/services/hwp_converter/converter.py#L208](hwpmate/services/hwp_converter/converter.py#L208)
- **현재 코드:**
  ```python
  hwp.SetMessageBoxMode(0x00000001)
  ```
- **변경 지침:**
  - `HwpAutomation.dll` `0x10090d70` / `0x10090e30` 디코더 기준 니블별 의미는 다음과 같다:
    - `0x00000001`: `MB_OK` → OK(`1`)
    - `0x00000010`: `MB_OKCANCEL` → OK(`1`) (참고: `0x20`은 Cancel)
    - `0x00000400`: `MB_ABORTRETRYIGNORE` → Ignore(`5`) (참고: `0x100` Abort, `0x200` Retry)
    - `0x00001000`: `MB_YESNOCANCEL` → Yes(`6`) (참고: `0x2000` No, `0x4000` Cancel)
    - `0x00010000`: `MB_YESNO` → Yes(`6`) (참고: `0x20000` No)
    - `0x00200000`: `MB_RETRYCANCEL` → Cancel(`2`) (참고: `0x100000` Retry)
  - 우선 적용 권장 상수(예: `HWP_MESSAGE_BOX_MODE = 0x00211411` 또는 안전 위주의 `0x00011011`):
    - **에이전트 주의:** `Yes`(`0x1000` / `0x10000`)와 `No`(`0x2000` / `0x20000`) 중 어떤 선택이 모든 예외 경고("변경 내용을 저장할까요?", "복구 파일을 불러올까요?", "변환을 계속할까요?")에 가장 안전한지는 스모크 테스트로 확인해야 한다. (현재 닫기는 항상 `Clear(1)`이므로 닫기 시 저장 질문은 안 뜨지만, `Open`/`SaveAs` 중 예기치 않은 `Yes/No` 창을 고려해 `HWP_MESSAGE_BOX_MODE`를 상수로 분리하고 근거 주석을 남긴다.)
- **검증 및 테스트:**
  - `test_hwp_converter.py`: `initialize()` 시 `SetMessageBoxMode` 인자 검증 업데이트.

### [P0-3] `HWP_PROGIDS` 우선순위 재정렬

- **수정 파일:**
  - [hwpmate/constants.py#L84-L88](hwpmate/constants.py#L84-L88)
- **변경 지침:**
  - 현재 레지스트리(64/32비트 뷰)에 실제 등록된 `HWPFrame.HwpObject` 계열을 선두로 올리고, 구버전 호환 ProgID를 폴백으로 유지한다:
    ```python
    HWP_PROGIDS = [
        "HWPFrame.HwpObject",
        "HWPFrame.HwpObject.2",
        "HWPFrame.HwpObject.1",
        "HWPControl.HwpCtrl.1",
        "HwpObject.HwpObject",
    ]
    ```
  - [hwpmate/services/hwp_converter/converter.py](hwpmate/services/hwp_converter/converter.py)의 `get_registered_hwp_progids()`와 연결 순회 로직이 리스트 전체를 순회하므로 하위 호환성은 깨지지 않는다.

### [P0-4] `"호환 문서"` WPF 확인창 `savesametime:true` 우회 전략

- **수정 파일:**
  - [hwpmate/services/hwp_converter/converter.py#L502-L548](hwpmate/services/hwp_converter/converter.py#L502-L548)
  - (관련 문서/테스트) [AGENTS.md](AGENTS.md), [tests/test_hwp_converter.py](tests/test_hwp_converter.py)
- **설계 제약 및 주의사항 (`AGENTS.md` 충돌 방지):**
  - [AGENTS.md](AGENTS.md)는 현재 *"2-인자 `SaveAs` 호출 후 3-인자 `SaveAs(..., "")`로 폴백하는 구조를 유지"*라고 명시한다.
  - 그러나 2-인자 `SaveAs(output, "OOXML")`을 **먼저** 부르면 한글 2022가 `"호환 문서"` 창을 띄운 뒤 `HwpDialogAutoResponder`가 0.2초 폴링 후 `'Y'` 키를 보내야 닫힌다.
  - 반면 3-인자 `SaveAs(output, format_name, "savesametime:true")`를 부르면 `HwpApp.dll` `0x1004a2c0`에서 호환성 다이얼로그 루프(`0x1004a950`) 진입 자체를 건너뛴다.
- **구현 방안:**
  1. `auto_continue_compat_dialog`가 `True`이고 `format_key in {"DOCX", "RTF"}`(또는 `SaveAs` 호환 경고가 뜰 수 있는 비-네이티브 포맷)인 경우:
     - **1순위:** `hwp.SaveAs(output_str, format_name, "savesametime:true")` (호환성 다이얼로그 우회 시도; `export_method = "saveas_3_savesametime"` 또는 기존 `"saveas_3"` 유지 여부는 감사 필드 호환성 기준 확인)
     - **2순위:** 2-인자 `hwp.SaveAs(output_str, format_name)` (구버전 COM 3-인자 미지원 대비 폴백)
     - **3순위:** 3-인자 `hwp.SaveAs(output_str, format_name, "")`
  2. `auto_continue_compat_dialog`가 `False`이면 기존 순서(2-인자 → 3-인자 `""`) 그대로 유지.
  3. **`HwpDialogAutoResponder`는 제거하지 않고 이중 안전장치로 유지**한다(`savesametime`이 먹히지 않는 구/신 버전 대비).
  4. 구현 시 `AGENTS.md`의 "SaveAs 폴백" 문구도 실측 결과에 맞춰 함께 동기화한다.
- **검증 조건:**
  - `DOCX`/`RTF` 스모크 변환 시 `"호환 문서"` 창이 화면에 한 번도 뜨지 않고 성공하는지, 그리고 기존 `'Y'` 키 응답으로 만든 DOCX와 문서 본문·서식이 동일한지 실측 비교 후 기본 활성화한다.

---

## 4. P1 상세 작업 지시서 (`HwpLegacySave` 기반 HWP5 무결성 보장 · HWPX 강제전환 방어)

> **목표:** 사용자가 `HwpMate`에서 `HWP` 형식으로 변환할 때(특히 `.hwpx` → `.hwp` 일괄 변환) 한글 교육기관용·공공기관용 또는 차기 패치에 의해 `.hwpx`로 강제 전환되거나 비정상 파일이 생성되는 것을 **파이프라인 레벨에서 탐지·차단·자동 우회**한다.

### [P1-1] `.hwp` 산출물 HWP5/OLE2 무결성 검증 심화 (`SavedFileInspector` 정책 확장)

- **참고 원본:** `HwpLegacySave`의 [SavedFileInspector.cs](file:///d:/twbeatles-repos/HwpLegacySave-clean/private/save-hook/core/Inspection/SavedFileInspector.cs) 및 [inspect_format.py](file:///d:/twbeatles-repos/HwpLegacySave-clean/tools/inspect_format.py)
- **현황 (`origin/main` `0418f75`):**
  - [hwpmate/services/hwp_converter/artifact_snapshot.py](hwpmate/services/hwp_converter/artifact_snapshot.py)의 `validate_document_signature` 및 [converter.py](hwpmate/services/hwp_converter/converter.py)가 1차 32B 매직 시그니처(`OLE2_MAGIC`/`HWP3_MAGIC`/`ZIP_MAGIC`) 검사는 이미 수행한다.
  - 따라서 **중복 구현하지 말고 기존 `validate_document_signature`(또는 하위 헬퍼)를 확장**한다.
- **확장 대상 파일:**
  - [hwpmate/services/hwp_converter/artifact_snapshot.py](hwpmate/services/hwp_converter/artifact_snapshot.py) (`validate_document_signature` 확장)
  - [hwpmate/services/artifact_policy.py](hwpmate/services/artifact_policy.py)
  - [hwpmate/services/hwp_converter/converter.py](hwpmate/services/hwp_converter/converter.py) (`sig_error` 시 P1-2 폴백 연계)
- **추가 검증 규칙 (기존 1차 매직 검사 유지 + 2차 구조 검사 보강):**
  1. **최소 크기 및 매직 검사 유지:**
     - 기존 `OLE2_MAGIC`/`HWP3_MAGIC`/`ZIP_MAGIC` 분기를 유지하되, OLE2 기반 HWP5의 최소 섹터 크기(≥ 512바이트) 미달 파일을 실패로 분류한다.
  2. **2차 CFB 내부 구조 검사 (`olefile` 또는 경량 CFB/UTF-16LE 엔트리 검사):**
     - `OLE2_MAGIC` 통과 시 `FileHeader` 스트림 존재 및 앞 32바이트(`"HWP Document File"`) + 버전 바이트(`[35] == 5`), `DocInfo` 스트림 크기 > 0까지 확인한다 (`PyInstaller` 빌드의 `hwp_converter.spec` `EXCLUDES`에 영향 주지 않도록 순수 Python `struct` 기반 소형 CFB 헤더/디렉터리 섹터 리더 작성 권장 — 외부 패키지 추가 불필요).
  3. **부수 `.hwpx` 생성 감시:**
     - `ConvertToHwpxPath` 같은 우회 동작이 `report.hwp` 대신 `report.hwpx` 또는 `report (1).hwpx`를 만들어 놓고 실패할 수 있으므로, `format_key == "HWP"`일 때 실패 시 정리 로직이 새로 생긴 의도치 않은 `.hwpx`까지 추적·정리할 수 있게 점검한다(단, 원래 폴더에 있던 `.hwpx` 원본 삭제 금지 불변식 엄수!).

### [P1-2] `HWP` 변환 실패/HWPX 오생성 시 `GetTextFile("HWP", "")` Base64 폴백

- **참고 원본:** `HwpLegacySave`의 [HwpxExport.cs#L234-L356](file:///d:/twbeatles-repos/HwpLegacySave-clean/private/save-hook/core/Execution/HwpxExport.cs#L234-L356)
- **수정 파일:**
  - [hwpmate/services/hwp_converter/converter.py](hwpmate/services/hwp_converter/converter.py)
  - [hwpmate/models.py#L88-L89](hwpmate/models.py#L88-L89) (`export_method` 값 문서화/상수 추가)
- **동작 설계:**
  1. `format_key == "HWP"`에서 `_try_saveas()`가 실패하거나, 생성된 파일이 **P1-1의 HWP5 검증을 통과하지 못한 경우** (예: ZIP/HWPX로 잘못 저장됨):
  2. 이미 열려 있는 문서(`hwp.Open(...)` 상태, 아직 `Clear(1)` 전)에서 `encoded = hwp.GetTextFile("HWP", "")`를 호출한다.
  3. 반환 문자열 끝의 `NUL(\x00)`과 공백/개행을 제거하고 Base64 디코딩하여 임시 파일(같은 출력 폴더 내 원자적 임시 파일)에 기록한다. (주의: 기존 파일이 있던 덮어쓰기 모드라면 `remove_incomplete_output` 규칙과 충돌하지 않게 임시 파일에서 **P1-1 검증을 먼저 통과한 뒤** `os.replace`로 목적지 파일에 원자적으로 교체한다.)
  4. 검증 통과 시 `self.last_save_format = "HWP"`, `self.last_export_method = "get_text_file_hwp"`로 기록한다.
  5. **절대 규칙:** 원본 `.hwp`/`.hwpx` 덮어쓰기 금지(`TaskPlanner.allocate_output_path`)는 선행 단계에서 이미 보장되므로 훼손하지 않는다.
- **검증 및 테스트:**
  - 단위 테스트: `SaveAs(..., "HWP")`가 ZIP(`PK\x03\x04`) 가짜 파일을 쓴 경우 P1-1이 이를 거부하고 `GetTextFile("HWP", "")` 폴백으로 유효 HWP5 파일을 복구하는지 테스트 + 기존 파일이 있던 경우 실패 시 원본 비삭제 검증.
  - 실측: 설치된 한글 2022 교육기관용(`12.0.0.4645`)에서 `.hwpx` 문서를 `HWP`로 변환할 때 `SaveAs`와 `GetTextFile("HWP", "")` 폴백 둘 다 유효 HWP5가 나오는지 `inspect_format.py` 및 한글 재개방으로 확인.

### [P1-3] `tools/hwp_com_smoke.py` 스모크 검증 보강

- **수정 파일:**
  - [tools/hwp_com_smoke.py](tools/hwp_com_smoke.py)
- **변경 지침:**
  - 스모크 리포트 JSON에 `HWP` 결과의 `is_valid_hwp5`(OLE2 + `FileHeader` + `DocInfo`) 체크 필드 추가.
  - `HWPX → HWP`, `DOCX`("호환 문서" 무응답 확인), `PDF`(마법 바이트) 1회 일괄 실행 결과 출력.

---

## 5. P2 상세 작업 지시서 (품질·UX 최적화 — 실측 검증 후 적용)

### [P2-1] 세부 `Open()` 인자(`notrackchange`, `trackchangefinal`, `hft2ttf`, `backup:false`, `recovery`) 검증

- **근거 (`HwpApp.dll`):**
  - `notrackchange:true`(`0x104c5013`): 변경추적 UI/경고 분기 우회
  - `trackchangefinal:true`(`0x104d1857`): 변경추적이 포함된 문서를 최종본 기준으로 표시 설정
  - `hft2ttf:true`(`0x104c8f0f`, `0x103fbf7e`): 구형 한컴 `HFT` 글꼴을 TTF 변환 경로로 처리 (`HPrint.UseHft2Ttf`와 연관)
  - `backup:false`(`0x104c923e`): 한글 자체 자동 백업 비활성화(HwpMate가 자체 `backup/` 수행)
- **주의사항:**
  - `trackchangefinal:true`와 `hft2ttf:true`는 PDF/이미지 **시각적 결과물**을 바꿀 수 있으므로 무조건 켜지 말고, ① 실제 변경추적 문서·HFT 폰트 문서 비교 테스트를 먼저 수행하고, ② 필요 시 `AppConfig` 설정/체크박스 또는 CLI 플래그로 노출한다.

### [P2-2] 창 플래시 완화 (`IXHwpWindows.Item(0).Visible = False` 비교 실측)

- **근거 (`HwpObject.tlb` / `Hwp.exe` IL):**
  - `HwpAutomation.dll` `0x100317e0` (`XHwpWindows`) → `IXHwpWindow.Visible = False` 호출을 `initialize()` 직후 및 `Open()` 직전/직후에 조합해 현재 Win32 `SW_HIDE`([hwp_window_control.py#L67](hwpmate/windows_integration/hwp_window_control.py#L67)) 대비 창 깜빡임(`Open` 후 재표시)이 더 줄어드는지 실측한다.
  - 단, 보안 모듈 등록 실패 시 보안 허용 창이 가려지지 않도록 [hwp_security_session.py](hwpmate/services/hwp_security_session.py) 정책과 충돌하지 않아야 한다.

### [P2-3] `FileSaveAsPdf` 액션 및 `CreatePageImage` 스파이크 평가

- **근거 (`HwpAppModule.dll` / `HwpAutomation.dll`):**
  - `HwpAppModule.dll` 액션 테이블에는 `PrintToPDFEx`(`0x10498450`) 외에 `FileSaveAsPdf`(`0x104ba9d0`), `FileSaveAsPdfOption`(`0x10498230`)이 존재한다.
  - `HwpAutomation.dll` `0x1002e760` (`CreatePageImage`)는 페이지 번호·해상도·색심도를 지정해 단일 이미지를 생성한다.
- **지침:** 현행 `SaveAs` / `PrintToPDFEx`를 섣불리 교체하지 말고, `tools/` 아래 실험 스크립트로 용지 여백·모아찍기·표/수식 깨짐·속도를 비교한 뒤 유의미한 우위가 입증된 경우에만 백업 모드로 편입한다.

---

## 6. P3 상세 작업 지시서 (`HwpLegacySave` 아키텍처 편입 — 한글 일반/세션의 HWPX 강제전환 방지)

> **목적:** "일괄 변환기(`HwpMate`)" 내부뿐만 아니라, **교육기관용·공공기관용 한글(2022 `12.0.0.4645` 및 호환 .NET 빌드)에서 문서 저장 시 `.hwpx`로 강제 전환되는 현상 자체**를 `HwpMate`에서도 방어·지원하기 위한 장기 설계.

**구현 결정**

옵션 B의 프로파일러와 독립 편집기 시작만 내장했습니다. `hwpmate/services/hwp_save_hook.py`가 머신 레지스트리에서 Hwp.exe를 찾고 검증된 SHA-256과 번들 DLL 해시를 확인합니다. 프로파일러는 실행 중인 모듈의 MVID, 메서드 서명과 토큰을 다시 확인합니다. 현재 지원 범위는 검증된 한글 2022 교육기관용 `12.0.0.4645` x86입니다.

GUI는 **파일 → 한글 열기 (HWP 저장 유지)** 또는 단일 선택 문서의 우클릭 메뉴로 시작합니다. 시작 확인 중에는 중복 실행을 막고, 상태 표시줄에 적용 대기와 적용 확인을 표시합니다. 실패 안내에서 세션 로그를 열 수 있습니다. CLI는 `--open-hwp-save-mode [문서 경로]`로 시작합니다. 편집기 프로세스는 변환 엔진의 소유 PID 집합에서 관리하지 않습니다. 빌드·라이선스는 [번들 모듈 설명](vendor/hwp-save-hook/README.md)에 기록했습니다.

### 6.1 기술적 현실과 제약 (필수 인지)

1. **`ConvertToHwpxPath` 위치:** 강제 HWPX 전환(`Hwp.HwpFrame::ConvertToHwpxPath`)은 `Hwp.exe` 내부 .NET WPF 저장 UI 경로에 있다.
2. **COM `DispatchEx`의 한계:** `HwpMate`가 평소처럼 `DispatchEx("HWPFrame.HwpObject")`를 호출하면 DCOM(`svchost.exe`)이 `Hwp.exe -Automation`을 띄우므로 `HwpMate`의 환경변수(`COR_ENABLE_PROFILING=1`)가 **자식 한글로 전달되지 않는다.**
3. **패키징/보안 제약:**
   - `HwpMate`는 PyInstaller + `uac_admin=True` 환경이고, `HwpSaveHookProfiler.dll`은 x86 네이티브 C++ DLL(CLR `ICorProfilerCallback5` ReJIT)이다.
   - 프로파일러 DLL 주입 방식은 기관 보안/백신 솔루션(EDR)에서 탐지 대상이 될 수 있으므로 **반드시 opt-in(사용자 선택) 및 fail-safe(해시/IL 지문 불일치 시 무개입) 원칙**을 따라야 한다.
   - `HwpMate`의 엄격한 소유 PID 규칙([process_snapshot.py](hwpmate/services/hwp_converter/process_snapshot.py))과 충돌하지 않게, "변환용 COM 세션"과 "사용자 편집용 HWP 유지 실행"의 프로세스 관리를 명확히 분리해야 한다.

### 6.2 권장 구현 옵션 비교

| 구분 | 설명 | 장점 | 단점 / 비용 | 권장도 |
|---|---|---|---|---|
| **옵션 A (컴패니언 진단 + `HwpSaveHook` 연동)** | `HwpMate`가 설치된 `Hwp.exe`의 .NET/x86/IL 지문(`ConvertToHwpxPath` 존재 여부, `IsGovernmentProduct`/`IsEducationProduct` 호출)을 Python PE/CLI-메타데이터 검사기로 판독해 UI/진단에 표시. 이미 PC에 `HwpSaveHook`이 있으면 연동 실행, 없으면 GitHub `twbeatles/HwpLegacySave` 안내. | `HwpMate`에 C++/MSBuild 네이티브 DLL 빌드 체인을 섞지 않음. `uac_admin`·백신 오탐 리스크 분리. | 사용자가 별도 도구 설치 필요. | **1차 권장 (P3-A)** |
| **옵션 B (`HwpSaveHookProfiler.dll` 직접 번들 + 런처 내장)** | `HwpLegacySave`의 `profiler/`(x86 DLL)와 해시·IL 지문 게이트(`HwpBuildInspector` 동등 로직)를 `hwpmate/resources/profiler/`로 포팅. GUI에 "한글 (HWP 저장 유지) 열기" 도구 추가 및 `CreateProcess` 기반 실행(이때 `owned_pids` 자동 종료 대상에는 절대 넣지 않음). | 단일 앱(`HwpMate`)만으로 일괄 변환 + HWP 저장 유지 런칭 모두 제공 가능. | PyInstaller 빌드/MSVC x86 툴체인 의존성 증가, 코드서명/백신 대응 부담 2배, COM 실행 vs 사용자 실행 PID 구분 엄격 관리 필요. | **2차 검토 (P3-B)** |

### 6.3 에이전트가 P3 구현 시 반드시 지킬 설계 규칙 (`HwpLegacySave` 설계 계승)

- **Fail-safe 게이트 필수:** 대상 `Hwp.exe`가 `Verified` SHA-256 또는 `Compatible`(.NET + x86 + `ConvertToHwpxPath` 시그니처 + IL 내 `IsGovernmentProduct`/`IsEducationProduct` & `GetUniqueHwpxPath` 존재) 조건을 모두 만족하지 못하면 **절대** `COR_ENABLE_PROFILING`을 설정하지 않는다.
- **원본 무수정 원칙:** 디스크 위의 `Hwp.exe`와 디지털 서명을 수정하지 않으며, 런처가 띄운 프로세스 메모리에만 적용한다.
- **단독 PID 격리:** 사용자 편집용으로 띄운 `Hwp.exe`에는 `HWPConverter.kill_owned_processes()`나 `_suppress_hwp_ui_flash()`(SW_HIDE)가 **절대** 개입하지 않도록 `owned_pids`에 편입하지 않는다.

---

## 7. 에이전트 실행 순서 및 최종 검증 체크리스트

### 권장 실행 순서

1. **Step 1 (P0-1 ~ P0-3):** `constants.py`, `converter.py` 수정 → 단위 테스트 보강 → `pytest` & `pyright .` 통과.
2. **Step 2 (P0-4):** `"savesametime:true"` 적용 및 `SaveAs` 폴백 순서 테스트 업데이트 → DOCX/RTF 실측 비교(창 미표시 + 결과 동일성) → `AGENTS.md` 동기화.
3. **Step 3 (P1-1 ~ P1-3):** `is_valid_hwp5_file` + `GetTextFile("HWP", "")` 폴백 구현 → 단위/통합 테스트 추가 → `tools/hwp_com_smoke.py`에 HWPX→HWP 검증 추가 및 관리자 권한 실측.
4. **Step 4 (문서 & 동기화):** [README.md](README.md), [PROJECT_AUDIT.md](PROJECT_AUDIT.md), [update_history.md](update_history.md), [HWP_COM_SMOKE_TEST_CHECKLIST.md](HWP_COM_SMOKE_TEST_CHECKLIST.md) 갱신.
5. **Step 5 (P2 → P3):** 별도 브랜치/스파이크로 실측 비교 후 P2 기능 선별 편입 및 P3 옵션 A/B 결정.

### 최종 검증 게이트

```powershell
# 1. 정적 타입 & 린트 & 금지 패턴
pyright .
pytest

# 2. 실제 한글 2022 COM 스모크 (관리자 권한 권장)
python tools/hwp_com_smoke.py --input "<샘플.hwp>" --formats PDF,DOCX,PNG,HTML --output-dir "<출력폴더>"
python tools/hwp_com_smoke.py --input "<샘플.hwpx>" --formats HWP,PDF --output-dir "<출력폴더>"

# 3. PyInstaller 빌드 확인 (P1/P3 리소스 추가 시 hwp_converter.spec 동기화)
pyinstaller hwp_converter.spec
```
