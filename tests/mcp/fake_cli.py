"""테스트 전용 가짜 HwpMate CLI.

실제 argparse 인터페이스(--input/--format/--output/--report/--retry)를 흉내내며
ConversionSummary.to_json_dict() 형태의 보고서를 기록한다.
동작은 환경 변수로 제어한다:
  HWPMATE_FAKECLI_MODE: ok(기본) | busy | noreport | sleep
      | exit1success | exit1skipped | wronginput | wrongformat | extrarow
      | norows | badstatus | nooutputs (종료 코드·집계 일치 테스트용)
  HWPMATE_FAKECLI_SLEEP: sleep 모드 대기 초
  HWPMATE_FAKECLI_FAIL_NAMES: 실패로 처리할 입력 basename 목록 (쉼표 구분)
  HWPMATE_FAKECLI_BUSY_NAMES / HWPMATE_FAKECLI_SLEEP_NAMES: 해당 입력에만 busy/sleep 적용
  HWPMATE_FAKECLI_SPAWN_CHILD=1: 한글 프로세스 대역으로 장시간 자식을 띄우고
      --owned-pids-file 에 PID를 기록 (정상 종료 시에는 자식 종료 후 빈 목록 기록)
프로덕션 코드가 아니며 테스트에서 subprocess로만 실행한다.
"""

from __future__ import annotations

import argparse
import json
import os
import sys
import time
from pathlib import Path


def main() -> int:
    parser = argparse.ArgumentParser()
    parser.add_argument("--input", default="")
    parser.add_argument("--format", default="PDF")
    parser.add_argument("--output", default="")
    parser.add_argument("--report", default="")
    parser.add_argument("--retry", default="1")
    parser.add_argument("--pdf-export-mode", default="saveas_first")
    parser.add_argument("--owned-pids-file", default="")
    args = parser.parse_args()

    def _names(key: str) -> set[str]:
        return {
            name.strip().lower()
            for name in os.environ.get(key, "").split(",")
            if name.strip()
        }

    mode = os.environ.get("HWPMATE_FAKECLI_MODE", "ok")
    input_name = Path(args.input).name.lower()
    if input_name in _names("HWPMATE_FAKECLI_BUSY_NAMES"):
        mode = "busy"
    elif input_name in _names("HWPMATE_FAKECLI_SLEEP_NAMES"):
        mode = "sleep"
    child_pid = 0
    if os.environ.get("HWPMATE_FAKECLI_SPAWN_CHILD") == "1" and args.owned_pids_file:
        import subprocess

        # 실제 한글은 DcomLaunch 가 띄워 CLI 프로세스 트리 밖에 있으므로,
        # 중간 프로세스를 거쳐 트리에서 분리된 손자로 띄운다.
        launcher = (
            "import subprocess, sys; "
            "p = subprocess.Popen([sys.executable, '-c', 'import time; time.sleep(120)'], "
            "stdout=subprocess.DEVNULL, stderr=subprocess.DEVNULL, stdin=subprocess.DEVNULL); "
            "print(p.pid)"
        )
        done = subprocess.run(
            [sys.executable, "-c", launcher], capture_output=True, text=True, timeout=30
        )
        child_pid = int(done.stdout.strip())
        Path(args.owned_pids_file).write_text(
            json.dumps({"pids": [child_pid]}), encoding="utf-8"
        )
    if mode == "busy":
        print(
            "[오류] HwpMate(GUI 또는 다른 CLI)가 이미 실행 중입니다. 종료한 뒤 다시 실행하세요.",
            file=sys.stderr,
        )
        return 1
    if mode == "nocom":
        print("[오류] 한글 COM 초기화 실패: fake", file=sys.stderr)
        return 1
    if mode == "sleep":
        time.sleep(float(os.environ.get("HWPMATE_FAKECLI_SLEEP", "30")))
    if mode == "noreport":
        return 1
    if child_pid:
        import signal

        os.kill(child_pid, signal.SIGTERM)
        Path(args.owned_pids_file).write_text(
            json.dumps({"pids": []}), encoding="utf-8"
        )

    fail_names = {
        name.strip().lower()
        for name in os.environ.get("HWPMATE_FAKECLI_FAIL_NAMES", "").split(",")
        if name.strip()
    }
    input_path = Path(args.input)
    fmt = str(args.format).upper()
    ext_map = {
        "PDF": ".pdf",
        "DOCX": ".docx",
        "TXT": ".txt",
        "HWP": ".hwp",
        "HWPX": ".hwpx",
    }
    ext = ext_map.get(fmt, ".pdf")
    out_dir = Path(args.output) if args.output else input_path.parent
    out_dir.mkdir(parents=True, exist_ok=True)
    output_file = out_dir / (input_path.stem + ext)

    failed = input_path.name.lower() in fail_names
    if not failed:
        output_file.write_bytes(b"%PDF-1.4\nfake\n%%EOF\n")
    task = {
        "input_file": str(input_path),
        "output_file": str(output_file),
        "status": "실패" if failed else "성공",
        "detail": "fake failure" if failed else "",
        "retry_count": 0,
        "backup_file": "",
        "backup_error": "",
        "created_files": [] if failed else [str(output_file)],
        "output_size": "" if failed else output_file.stat().st_size,
        "output_mtime": "",
        "save_format": fmt,
        "export_method": "saveas_2",
        "progid_used": "Fake.Hwp",
    }
    payload = {
        "summary": {
            "format_type": fmt,
            "total_requested": 1,
            "success_count": 0 if failed else 1,
            "failed_count": 1 if failed else 0,
            "skipped_count": 0,
            "canceled_count": 0,
            "elapsed_seconds": 0.01,
            "progid_used": "Fake.Hwp",
            "warnings": [],
        },
        "tasks": [task],
    }
    if mode == "wronginput":
        task["input_file"] = str(input_path.parent / "other.hwp")
    elif mode == "wrongformat":
        payload["summary"]["format_type"] = "TXT"
    elif mode == "extrarow":
        payload["tasks"].append(dict(task))
    elif mode == "norows":
        payload["tasks"] = []
    elif mode == "badstatus":
        task["status"] = "완료됨"
    elif mode == "nooutputs":
        task["created_files"] = []
        task["output_file"] = ""
    elif mode == "exit1skipped":
        # G-2: 비정상 종료 + 전부 건너뜀 리포트 (집계 0건 충돌).
        task["status"] = "건너뜀"
        task["detail"] = "already target format"
        task["created_files"] = []
        task["output_file"] = str(input_path)
        payload["summary"]["success_count"] = 0
        payload["summary"]["failed_count"] = 0
        payload["summary"]["skipped_count"] = 1
        payload["summary"]["canceled_count"] = 0
    # ISSUE-005 테스트용: 충돌 리포트에 미검증 경고를 실을 수 있다.
    injected_warning = os.environ.get("HWPMATE_FAKECLI_WARN", "")
    if injected_warning:
        payload["summary"]["warnings"] = [injected_warning]
    if args.report:
        report_path = Path(args.report)
        report_path.parent.mkdir(parents=True, exist_ok=True)
        report_path.write_text(
            json.dumps(payload, ensure_ascii=False, indent=2), encoding="utf-8"
        )
    if mode in {"exit1success", "exit1skipped"}:
        return 1
    if mode in {"wronginput", "wrongformat", "extrarow", "norows", "badstatus"}:
        return 0
    return 1 if failed else 0


if __name__ == "__main__":
    raise SystemExit(main())
