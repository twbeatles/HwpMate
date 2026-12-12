# HwpMate — 한글(HWP/HWPX) to PDF·Word·이미지 초고속 일괄 변환기

<p align="center">
  <a href="https://github.com/twbeatles/HwpMate/releases/latest">
    <img src="https://img.shields.io/badge/Release-v9.2.8-blue.svg?style=for-the-badge&logo=github" alt="Latest Release" />
  </a>
  <img src="https://img.shields.io/badge/Platform-Windows_10%2F11_(64--bit)-lightgrey.svg?style=for-the-badge&logo=windows" alt="Platform" />
  <img src="https://img.shields.io/badge/Python-3.10+-3776AB.svg?style=for-the-badge&logo=python&logoColor=white" alt="Python 3.10+" />
  <img src="https://github.com/twbeatles/HwpMate/actions/workflows/ci.yml/badge.svg?branch=main" alt="Windows CI" />
  <img src="https://img.shields.io/badge/Type%20Check-Pyright%200%20Errors-blueviolet.svg?style=for-the-badge" alt="Type Check" />
</p>

<p align="center">
  <strong>한컴오피스 한글 문서(HWP, HWPX)를 PDF, Word(DOCX), 이미지(PNG, JPG), TXT 등으로 단 몇 번의 클릭 또는 명령어 하나로 대량 일괄 변환하는 Windows 데스크톱 & CLI 도구입니다.</strong><br>
  <em>High-Performance Batch Converter for Hancom Hangul (.hwp, .hwpx to PDF, DOCX, Images & Text)</em>
</p>

---

> ### 🚀 [초고속 다운로드 (무설치 포터블)]
> Python 설치나 복잡한 환경 설정 없이, 아래 링크에서 단일 실행 파일(`.exe`)을 다운로드하여 즉시 사용하실 수 있습니다.
> 
> 👉 **[최신 버전 HwpMate-v9.2.8.exe 다운로드 (GitHub Releases)](https://github.com/twbeatles/HwpMate/releases/latest)**<br>
> *(x64용입니다. ARM64 PC는 v9.2.1 에셋을 사용하세요. 다운로드 후 마우스 오른쪽 버튼을 클릭하여 **'관리자 권한으로 실행'**해 주세요.)*

---

## 📌 목차
- [주요 특징 (Why HwpMate?)](#features)
- [변환 지원 포맷](#supported-formats)
- [시스템 요구사항](#requirements)
- [1분 퀵스타트 (GUI 사용법)](#quick-start)
- [커맨드라인(CLI) 자동화 변환](#cli)
- [AI 에이전트 연동 (MCP)](#mcp)
- [주요 단축키](#shortcuts)
- [자주 묻는 질문 및 문제 해결 (FAQ)](#faq)
- [개발자 및 기여 가이드](#developer-guide)
- [관련 프로젝트](#related-projects)

---

## <a id="features"></a>✨ 주요 특징 (Why HwpMate?)

HwpMate는 한글 문서를 일괄 변환하며, 보안 확인 창 처리, COM 재연결, 원본 백업과 출력 충돌 방지 기능을 제공합니다.

* ⚡ **초고속 대량 일괄 변환 (Batch Conversion)**:
  폴더 전체(하위 폴더 포함 가능) 또는 원하는 파일들을 드래그 앤 드롭하여 수백 개의 문서를 한 번에 고속 변환합니다.
* 🛡️ **한컴 보안 승인 팝업 자동 처리**:
  한컴오피스의 귀찮은 “접근 허용” 확인 창을 차단하는 보안 모듈(`FilePathChecker`)을 자동 내장 및 등록하며, 미등록 환경에서도 팝업을 자동 감지하여 창 전면화 및 자동 클릭을 지원합니다.
* ⏩ **“호환 문서 — 배치가 변경될 수 있습니다” 확인 창 자동 계속**:
  DOCX·RTF 저장 시 호환 확인창을 생략하는 옵션을 먼저 시도합니다. 창이 뜨면 앱이 소유한 한글 프로세스에서 「계속」을 선택합니다. 변환 옵션에서 자동 계속을 끌 수 있습니다.
* **한글 편집기에서 HWP 저장 유지**
  한글 2022 교육기관용 `12.0.0.4645`의 검증된 빌드에서는 **파일 → 한글 열기 (HWP 저장 유지)**로 편집기를 시작할 수 있습니다. 저장 유지 모듈이 HwpMate에 포함되어 있습니다. 같은 Windows 세션에 열려 있는 한글을 닫고 메뉴를 사용하세요.
  파일 개별 선택 모드에서는 문서 한 개를 선택하고 우클릭해 **HWP 저장 유지 모드로 열기**를 선택할 수 있습니다. 상태 표시줄에서 한글 실행과 저장 유지 모듈 적용을 확인하며, 실패 안내의 **로그 열기**에서 세션 로그를 볼 수 있습니다.
* 🔄 **메모리 누수 제로 (200건 단위 프로세스 자동 재순환)**:
  대량 문서 변환 시 한컴 프로세스가 느려지거나 멈추는 현상을 방지하기 위해, 200건 변환마다 백그라운드 한글 COM 인스턴스를 무결하게 재순환(Recycle)합니다. 변환 도중 한글 프로세스가 비정상 종료되면(RPC 연결 끊김) **즉시 다시 연결해 같은 파일을 한 번 더 시도**하고, 결과 리포트에 재연결 경고를 남깁니다. 재연결에도 실패하면 남은 작업을 실패로 표시하고 중단합니다.
* 💾 **철저한 원본 보호 및 안전 백업**:
  변환 작업 전 원본 문서를 `backup/` 폴더에 자동으로 안전하게 복사하며, 중복 파일 덮어쓰기 방지 및 백업 수량 순환 보관(파일당 1~100개)을 지원합니다. 「기존 파일 덮어쓰기」를 켜도 **기존 `.hwp`/`.hwpx` 원본 문서는 절대 덮어쓰지 않고** 새 이름으로 저장합니다.
* 🎯 **듀얼 PDF 엔진 탑재**:
  고품질 벡터 그래픽을 유지하는 **SaveAs(용지 품질 우선)** 모드와 인쇄 설정 왜곡을 완화하는 **PrintToPDFEx(모아찍기 해제 우선)** 모드를 자유롭게 선택할 수 있으며, 산출물 유효성 검증 실패 시 자동 교차 폴백됩니다.
* 🔒 **Ed25519 전자 서명 기반 자동 업데이트**:
  새 버전 출시 시 앱 내에서 원클릭으로 안전하게 업데이트됩니다. 서명·해시·크기 검증에 실패한 파일은 교체하지 않으며, 교체 후 실행 검증(`--smoke`)에 실패하면 이전 버전으로 **자동 롤백**하고 다시 실행합니다. 변환 작업 중에는 업데이트 적용이 보류됩니다.
  포터블 EXE가 다운로드 폴더와 다른 볼륨에 있으면 대상 볼륨으로 복사하고 재검증한 뒤 교체합니다.
* 💻 **직관적인 모던 GUI & 헤드리스 CLI 지원**:
  초보자를 위한 미려하고 직관적인 GUI 화면과, 업무 자동화·배치 스크립트를 위한 터미널 CLI 명령어를 모두 제공합니다.
* 🤖 **AI 에이전트 연동 (로컬 MCP 서버)**:
  Codex·Claude Code 등 에이전트가 명시적 승인 하에 변환을 계획·실행·검증할 수 있는 `stdio` 전용 MCP 서버(`python -m hwpmate.mcp`)를 제공합니다. 미리보기→승인→제출→검증 흐름, 단일 worker, 원본 보호 정책을 그대로 따릅니다.

---

## <a id="supported-formats"></a>📂 변환 지원 포맷

`.hwp` 및 최신 표준 포맷인 `.hwpx` 문서를 다양한 형태의 문서와 이미지로 변환할 수 있습니다.

| 구분 | 지원 포맷 | 확장자 | 특징 및 주요 용도 |
| :--- | :--- | :--- | :--- |
| **문서** | **PDF** | `.pdf` | 전자결재, 공문서 배포, 인쇄용 표준 문서 (듀얼 엔진 지원) |
| | **MS Word** | `.docx` | Microsoft Office Word 호환 문서로 변환 |
| | **한글 표준** | `.hwpx` | 레거시 HWP 문서를 최신 개방형 HWPX 포맷으로 일괄 업그레이드 |
| | **한글 문서** | `.hwp` | HWPX를 기존 HWP 5.0 포맷으로 다운그레이드 변환 |
| | **웹 문서** | `.html` | 웹 브라우저 열람 및 웹 퍼블리싱용 HTML 변환 |
| | **오픈 오피스** | `.odt` | ODF 표준 오피스 문서 변환 |
| | **텍스트/서식** | `.txt`, `.rtf` | 텍스트 데이터 추출 및 서식 있는 텍스트 |
| **이미지** | **PNG / JPG** | `.png`, `.jpg` | 고화질 페이지별 이미지 추출 (웹 게시, 썸네일용) |
| | **BMP / GIF** | `.bmp`, `.gif` | 비압축 비트맵 및 웹 이미지 변환 |

> [!NOTE]
> * 입력 문서가 이미 목표 형식인 경우(예: HWP로 변환할 때 `.hwp` 입력)는 **자동으로 건너뜁니다.**
> * 같은 이름의 결과 파일이 이미 있으면 기본적으로 `이름 (1).pdf`처럼 새 이름으로 저장합니다. PDF 덮어쓰기는 임시 출력을 검증한 뒤 기존 PDF를 교체하므로 내보내기 실패나 교체 전 취소 시 이전 결과를 보존합니다. 기존 `.hwp`/`.hwpx` 문서는 항상 보호합니다.
> * 이미지(PNG/JPG/BMP/GIF)는 한글이 `문서001.png`, `문서002.png`처럼 페이지별로 저장합니다. 임시 위치에서 페이지를 확인한 뒤 묶음으로 반영합니다. 덮어쓰기가 완료되면 새 문서에 없는 이전 페이지를 정리합니다. HTML도 본문과 리소스를 검증한 뒤 반영하며, 기존에 공유되는 이미지 이름에 다른 내용이 있으면 충돌을 보고합니다.
> * 반영 도중 프로세스가 강제 종료돼 `.hwpmate-output-backup-*` 폴더가 남으면 `restore.json`에서 보관 파일과 원래 출력 경로를 확인할 수 있습니다.
> * PDF는 헤더와 마지막 `%%EOF` 표시를 검사해 끝부분이 잘린 결과를 걸러냅니다. 렌더링과 레이아웃 품질은 형식과 한글 버전에 따라 달라질 수 있습니다.
> * 암호가 걸린 문서나 손상된 파일은 변환 단계에서 **실패**로 집계되고, 결과 리포트에 암호·보호 안내가 함께 표시됩니다.
> * HWP와 HWPX는 임시 위치에서 검증한 뒤 빈 출력 경로에만 반영합니다. 변환 중 다른 파일이 해당 경로에 생기면 충돌을 보고합니다. HWP 5는 OLE2 컨테이너의 `FileHeader`와 `DocInfo`를 확인하고, HWPX는 ZIP 패키지와 문서 헤더·본문 구조를 검사합니다. HWP 저장 실패나 형식 불일치 시 한글이 반환한 HWP 5 데이터로 복구를 시도합니다. HTML 출력은 새로 생성되거나 갱신된 HTML 본문이 있어야 성공으로 집계합니다.

---

## <a id="requirements"></a>💻 시스템 요구사항

* **운영체제**: Windows 10 또는 Windows 11 (64-bit 권장)
* **필수 소프트웨어**: **한컴오피스 한글 2018 이상** (2018, 2020, 2022, 2024 등 정식 설치 버전)
* **실행 권한**: **관리자 권한** (한글 COM 컴포넌트 제어 및 보안 모듈 레지스트리 등록에 필수)
* *배포용 실행 파일(`.exe`) 사용 시 Python 설치는 전혀 필요 없습니다.*
* *소스 실행은 Python 3.10 이상(GUI/CLI), MCP 서버의 설정 파일(`config.toml`) 사용은 Python 3.11 이상이 필요합니다.*

---

## <a id="quick-start"></a>⚡ 1분 퀵스타트 (GUI 사용법)

```
[1. 파일/폴더 추가]  ➔  [2. 변환 포맷 선택]  ➔  [3. 사전 점검 & 변환 시작]  ➔  [4. 결과 리포트]
   (드래그 앤 드롭)         (PDF / DOCX 등)             (Ctrl + Enter)          (성공/실패 즉시 확인)
```

### 1단계: 프로그램 실행
다운로드한 `HwpMate-v9.2.8.exe` 파일을 마우스 우클릭한 뒤 **[관리자 권한으로 실행]**을 클릭합니다.

### 2단계: 문서 또는 폴더 추가
* **폴더 통째로 변환할 때**: 상단 모드를 **[폴더 일괄 변환]**으로 두고, 변환할 폴더를 창으로 끌어다 놓거나 `[폴더 선택]`을 누릅니다. (하위 폴더를 포함하려면 체크박스 선택)
* **선택한 파일만 변환할 때**: 모드를 **[파일 개별 선택]**으로 두고, 파일들을 마우스로 드래그 앤 드롭하여 추가합니다.

### 3단계: 변환 포맷 선택
상단의 형식 카드에서 변환하고자 하는 목표 형식(**PDF**, **DOCX**, **PNG** 등)을 클릭합니다.

### 4단계: 변환 시작
* 우측 하단의 **[변환 시작]** 버튼을 누르거나 단축키 `Ctrl + Enter`를 누릅니다.
* **사전 점검(Preflight Check)** 팝업에서 총 변환 대상 개수, 예상 건너뜀, 저장 경로를 확인하고 [확인]을 누르면 변환이 진행됩니다.
* 입력 파일 없음·읽기 불가·경로 260자 이상·출력 폴더 쓰기 불가 같은 차단 오류가 일부 항목에만 있으면 **[문제 N개 제외하고 시작]**으로 나머지만 변환할 수 있습니다. 제외한 항목은 결과에 「건너뜀」과 사유로 남습니다.
* 결과 창의 「실패만 재변환」은 **이전 변환과 같은 출력 경로**에 다시 저장합니다(그 사이 바꾼 출력 폴더 설정은 적용하지 않음).
* 변환이 완료되면 결과 창에서 성공/실패 통계를 확인하고, 실패한 파일만 원클릭으로 재시도하거나 결과 폴더를 즉시 열 수 있습니다.

---

## <a id="cli"></a>⚙️ 커맨드라인(CLI) 자동화 변환

HwpMate는 GUI 창 없이 윈도우 작업 스케줄러, 배치 파일(`.bat`), 파이썬 스크립트 등과 연동할 수 있는 강력한 **헤드리스 커맨드라인 모드**를 제공합니다.

옵션 표는 현재 소스 기준입니다. 배포 EXE에서 지원하는 옵션은 해당 빌드의 `--help`로 확인할 수 있습니다.

### CLI 사용 예시

```powershell
# 1. 단일 파일 변환 (HWP -> PDF)
HwpMate-v9.2.8.exe --input "C:\문서\보고서.hwp" --format PDF

# 2. 폴더 전체 일괄 변환 (하위 폴더 포함, MS Word DOCX로 변환)
HwpMate-v9.2.8.exe --input "C:\업무자료" --format DOCX --recursive --output "C:\변환완료"

# 3. 초고속 변환 (백업 생성 안 함, 기존 파일 덮어쓰기)
HwpMate-v9.2.8.exe --input "C:\문서폴더" --format PDF --overwrite --no-backup

# 4. 모아찍기 해제 인쇄 모드로 PDF 변환 (실패 시 2회 재시도)
HwpMate-v9.2.8.exe --input "C:\공문서" --format PDF --pdf-export-mode print_to_pdf_ex_first --retry 2

# 5. 결과를 JSON으로 저장 (CSV는 .csv 확장자)
HwpMate-v9.2.8.exe --input "C:\문서폴더" --format DOCX --report "C:\변환결과\result.json"

# 6. pywin32·업데이트 모듈·번들 DLL 로드 및 무결성 점검
HwpMate-v9.2.8.exe --smoke

# 7. 실행 전 배치 계획만 확인 (출력·백업·체크포인트를 만들지 않음)
HwpMate-v9.2.8.exe --input "C:\업무자료" --format DOCX --recursive --output "C:\변환완료" --dry-run --report "C:\변환결과\plan.json"

# 8. 한글 편집기에서 HWP 저장 유지 모드로 문서 열기
HwpMate-v9.2.8.exe --open-hwp-save-mode "C:\문서\보고서.hwp"
```

> CLI는 GUI와 같은 변환 엔진(백업 → 출력 충돌 회피 → 재시도 → 산출물 검증)을 사용합니다. 실행할 변환이 있을 때 GUI나 다른 CLI가 잠금을 보유하면 종료 코드 1을 반환합니다. 건너뜀만 있는 작업은 COM 초기화 전에 리포트를 저장하고 종료 코드 0을 반환합니다. 변환 실패·취소가 없으면 종료 코드 0이며, 리포트 저장 실패와 일부 하위 경로의 스캔 실패는 경고에 표시합니다.
>
> 예약 작업에서는 `--timeout 900`처럼 초 단위 제한 시간을 지정할 수 있습니다. 기한이 지나면 종료 코드 124를 반환하고 변환용 자식 프로세스와 확인된 소유 한글만 정리합니다. 시간 초과 전 완료된 출력은 남을 수 있으며 최종 리포트는 생성되지 않을 수 있습니다.
> `--checkpoint "C:\변환결과\progress.jsonl"`을 함께 지정하면 각 성공 직후 진행 기록을 저장합니다. 같은 명령을 다시 실행할 때 입력과 산출물의 SHA-256이 같은 작업은 이전 성공으로 집계합니다. 게시 후 체크포인트에 기록되기 전에 중단된 파일은 재변환할 수 있습니다. 체크포인트 기록에 실패하면 완료된 출력은 보존하고 종료 코드 1을 반환합니다. 체크포인트에는 문서와 결과 경로가 포함됩니다.

### CLI 옵션 상세 안내

| 옵션 | 단축키 | 기본값 | 설명 |
| :--- | :---: | :---: | :--- |
| `--input` | `-i` | (필수) | 변환할 HWP/HWPX 단일 파일 또는 폴더 경로 |
| `--format` | `-f` | `PDF` | 변환 목표 형식 (`PDF`, `DOCX`, `HWPX`, `HWP`, `PNG`, `JPG`, `TXT` 등) |
| `--output` | `-o` | 원본 위치 | 변환 결과물이 저장될 폴더 경로 (생략 시 원본과 같은 위치에 생성) |
| `--recursive` | `-r` | `False` | 폴더 입력 시 하위 폴더의 모든 한글 문서를 재귀적으로 탐색하여 변환 |
| `--overwrite` | | `False` | 결과 경로에 동일 이름 파일이 존재할 경우 덮어쓰기 |
| `--no-backup` | | `False` | 변환 전 원본 파일 백업(`backup/` 폴더) 생성을 건너뜀 |
| `--retry` | | `1` | 변환 실패 시 자동 재시도 횟수 (`0` ~ `3`) |
| `--timeout SECONDS` | | `0` | CLI 전체 실행 제한 시간(초). `0`은 제한 없음 |
| `--checkpoint FILE.jsonl` | | (없음) | 성공한 작업을 파일별로 기록하고 같은 명령에서 검증 후 재사용 |
| `--dry-run` | | `False` | 실행하지 않고 변환 대상·예상 출력·경고만 표시. 출력 폴더·백업·체크포인트를 만들지 않고 COM을 호출하지 않음. `--report` 지정 시 계획 JSON/CSV 저장, `--report -` 지정 시 계획 JSON을 stdout으로 출력 |
| `--pdf-export-mode` | | `saveas_first` | PDF 엔진 우선순위 (`saveas_first`: 용지 품질 / `print_to_pdf_ex_first`: 모아찍기 완화) |
| `--report` | | (없음) | 변환 결과를 CSV 또는 JSON 파일로 저장 (감사 필드 포함). 확장자가 `.json`이면 JSON, 그 외는 확장자를 `.csv`로 바꿔 CSV로 저장 (예: `report.txt` → `report.csv`) |
| `--no-auto-continue` | | `False` | 한글 「호환 문서(배치가 변경될 수 있습니다)」 확인 창에 자동으로 계속하지 않음 |
| `--smoke` | | `False` | GUI 없이 pywin32, 업데이트 모듈, 번들 DLL을 점검. 실제 한글 COM 연결·내보내기는 별도 검증 |
| `--open-hwp-save-mode [문서]` | | (없음) | 지원 빌드의 별도 한글 편집기를 실행합니다. 문서 경로를 생략하면 편집기만 엽니다. |

---

## <a id="mcp"></a>🤖 AI 에이전트 연동 (MCP)

HwpMate는 로컬 `stdio` 전용 MCP 서버를 내장합니다. 에이전트는 `preview → (사용자 승인) → submit → status/result → validate` 흐름으로만 변환을 실행하며, 기존 GUI·CLI의 변환 엔진·원본 보호·단일 실행 잠금을 그대로 사용합니다.

한 MCP 작업 디렉터리는 서버 한 개가 사용합니다. 같은 폴더를 두 번째 서버가 열면 `JOB_STORE_BUSY`로 종료합니다. 실행 직전 크기나 수정 시각이 바뀐 입력은 `PLAN_STALE`로 기록하며, 새 미리보기와 승인이 필요합니다.

```powershell
pip install -r requirements-mcp.txt
python -m hwpmate.mcp
```

> **요구 사항:** Python 3.11 이상, `config.toml`의 허용 루트(`input_roots`/`output_roots`, **목록 형식**) 설정.
> 배포 exe는 관리자 권한을 요구하므로, 일반 권한 에이전트에서는 `cli_executable`에 소스 진입점(`hwptopdf-hwpx_v4.py`)을 지정하세요. 자세한 내용은 [docs/MCP.md](docs/MCP.md#실행-권한-중요)를 참고하세요.

자세한 도구 레퍼런스·보안 모델·클라이언트 설정은 [docs/MCP.md](docs/MCP.md), [docs/MCP_TOOLS.md](docs/MCP_TOOLS.md), [docs/MCP_SECURITY.md](docs/MCP_SECURITY.md), [docs/MCP_CLIENT_SETUP.md](docs/MCP_CLIENT_SETUP.md)를 참고하세요.

---

## <a id="shortcuts"></a>⌨️ 주요 단축키

| 단축키 | 동작 |
| :--- | :--- |
| `Ctrl + Enter` | **변환 시작** (사전 점검 창 호출) |
| `Esc` | **변환 작업 취소** |
| `Ctrl + O` | 파일 추가 대화상자 열기 |
| `Ctrl + Shift + O` | 폴더 선택 대화상자 열기 |
| `Delete` | 파일 목록에서 선택한 항목 제거 |
| `Ctrl + Delete` | 파일 목록 전체 비우기 |
| `F1` | 프로그램 정보 및 단축키 안내 |

---

## <a id="faq"></a>❓ 자주 묻는 질문 및 문제 해결 (FAQ)

### Q1. 한글 프로그램의 "접근 허용" 보안 확인 창이 계속 뜹니다.
> **A:** HwpMate는 한컴 공식 보안 모듈(`FilePathCheckerModuleExample.dll`)을 내장하고 있어, 변환 시작 시 자동으로 레지스트리에 등록하여 보안 창이 뜨지 않도록 시도합니다. 등록에 실패할 수 있으며, 그 경우 [허용 창 자동 클릭] 기능이 보조로 동작하므로 화면 뒤 작업 표시줄을 확인해 주세요.  
> 만약 보안 창이 계속 뜬다면 프로그램을 반드시 **[관리자 권한으로 실행]**했는지 확인해 주세요. 백신 프로그램 등에 의해 임시 등록이 차단된 경우에도 같은 보조 동작이 적용됩니다.

### Q2. 반드시 '관리자 권한'으로 실행해야 하나요?
> **A:** 배포 EXE와 GUI는 관리자 권한이 필요합니다. Windows의 COM 자동화 인터페이스를 통해 백그라운드 한글 프로세스를 안정적으로 제어하고 보안 모듈 레지스트리를 연동하려면 관리자 권한이 요구됩니다.  
> 소스 직접 실행 CLI(`hwptopdf-hwpx_v4.py --input ...`)는 관리자 권한 없이도 실행되지만, 보안 모듈 등록과 백그라운드 제어 안정성이 떨어질 수 있습니다. 일반 권한 MCP 호스트에서는 소스 진입점을 권장하며, 자세한 실행 권한 구분은 [docs/MCP.md](docs/MCP.md#실행-권한-중요)를 참고하세요.

### Q3. 한컴오피스 한글이 설치되어 있지 않은 PC나 리눅스(Linux)에서도 동작하나요?
> **A:** 변환에는 **한컴오피스 한글 2018 이상이 설치된 Windows 환경**이 필요합니다. 표, 수식, 레이아웃과 글꼴은 출력 형식이나 한글 버전에 따라 달라질 수 있습니다.

### Q4. PDF로 변환했을 때 2쪽 모아찍기나 용지 크기가 어긋납니다.
> **A:** 이전에 한글 프로그램에서 사용했던 인쇄 모아찍기 캐시가 남아있을 경우 발생할 수 있습니다. 변환 옵션에서 **[PDF 내보내기 모드]**를 `PrintToPDFEx 우선 (모아찍기 완화)`으로 변경하여 변환해 보세요. HwpMate는 변환 시 1쪽씩 기본 인쇄 설정으로 자동 초기화를 시도합니다.

### Q5. "경로가 너무 깁니다(MAX_PATH 260자)" 경고가 나옵니다.
> **A:** Windows 기본 파일 시스템 제한(260자)으로 인해 한글 COM 엔진이 긴 경로의 파일을 열지 못할 수 있습니다. HwpMate의 사전 점검(Preflight) 기능이 이를 미리 감지하여 변환 실패를 방지합니다. 폴더 경로를 `C:\문서`와 같이 상위 드라이브 쪽으로 이동하여 실행하시는 것을 권장합니다.

### Q6. DOCX 변환 중 “호환 문서 — 문서 내용의 배치가 변경될 수 있습니다. 저장을 계속할까요?” 창이 떠서 멈춥니다.
> **A:** 한글이 호환 형식(DOCX, RTF 등) 저장 시 띄우는 확인 창입니다. HwpMate는 옵션 **「호환 형식 저장 확인 창 「계속」 자동 선택」**(기본 켜짐)으로 앱이 띄운 한글 프로세스의 이 창에 자동으로 「계속」합니다. 결과 리포트에 자동 처리 횟수가 표시되며, 변환된 문서는 원본과 배치가 다를 수 있으니 확인해 주세요. CLI에서 끄려면 `--no-auto-continue`를 사용합니다.

### Q7. 변환 중 한글 프로그램을 만져도 되나요?
> **A:** 변환 작업이 진행되는 동안에는 백그라운드에서 한글 프로세스가 초고속으로 문서를 열고 닫으므로, **한글 창을 직접 클릭하거나 조작하지 마세요.** 원활한 변환을 위해 변환 시작 전 열려있는 다른 한글 문서를 모두 저장하고 닫아주시는 것이 좋습니다.
>
> HwpMate는 **COM(DcomLaunch)이 띄운 한글 프로세스만** 앱 소유로 추적합니다. 변환 도중 탐색기에서 `.hwp`를 더블클릭해 연 한글은 추적 대상이 아니므로 창이 숨겨지거나 「강제 종료」·MCP 시간 초과 정리로 종료되지 않습니다. 다만 같은 한글 프로그램을 변환과 동시에 쓰면 느려질 수 있으니 변환이 끝난 뒤 사용하는 것을 권장합니다.

### Q8. 자동 업데이트 도중 PC가 꺼져서 실행 파일이 사라졌습니다.
> **A:** 업데이트는 기존 실행 파일을 `<실행파일명>.exe.v<이전버전>.bak`으로 옮긴 뒤 새 파일을 제자리로 옮기는 두 단계로 진행됩니다. 두 단계 사이에서 중단되어 실행 파일이 없다면, 같은 폴더의 가장 최근 `*.exe.v*.bak` 파일 이름에서 `.v<버전>.bak`을 지워 원래 이름(예: `HwpMate-v9.2.8.exe`)으로 바꾸면 이전 버전으로 복구됩니다. 복구 후 앱에서 업데이트를 다시 적용하면 됩니다.

---

## <a id="developer-guide"></a>🛠️ 개발자 및 기여 가이드

파이썬 개발 환경에서 직접 실행하거나 코드를 수정하고 빌드하려는 경우 아래 지침을 따릅니다.

### 1. 환경 설정 및 의존성 설치
```bash
git clone https://github.com/twbeatles/HwpMate.git
cd HwpMate

# 개발용 의존성 설치 (PySide6, pywin32, cryptography, pytest 등)
pip install -r requirements-dev.txt
```

### 2. 소스코드 직접 실행
```powershell
# 관리자 권한 PowerShell에서 실행
python hwptopdf-hwpx_v4.py
```

### 3. 단일 실행 파일(EXE) 빌드
```powershell
pyinstaller --noconfirm --clean hwp_converter.spec
```
빌드가 완료되면 `dist/` 폴더 내에 단일 실행 파일이 생성됩니다.

### 4. 품질 검증 및 테스트 실행
Windows CI에서 단위·통합 테스트와 타입 검사를 실행합니다. 한글 2022·2024가 설치된 전용 Windows 러너에서는 실제 COM 변환 회귀 검증을 실행할 수 있습니다. 러너 설정과 수동 검증 절차는 [HWP COM 체크리스트](HWP_COM_SMOKE_TEST_CHECKLIST.md)를 참고하세요.
```powershell
# 정적 타입 검사
pyright .

# 전체 테스트 슈트 실행
pytest
```

---

## <a id="related-projects"></a>🔗 관련 프로젝트

* **단순·대량 HWP/HWPX 변환 (Batch Converter):** [HwpMate](https://github.com/twbeatles/HwpMate) (현재 저장소)
* **HWP 서식 편집, 매크로, 템플릿 자동화, 문서 관리:** [HwpMaster](https://github.com/twbeatles/HwpMaster)

---

## 🏷️ 검색 키워드 및 GitHub Topics
`hwp-to-pdf` `hwpx-to-pdf` `hwp-converter` `hwpx-converter` `batch-converter` `hwp-to-docx` `hancom-hangul` `hwp-to-image` `hwp-automation` `windows-batch` `한글-pdf-변환` `hwp-대량변환` `한글-word-변환`

