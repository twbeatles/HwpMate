from __future__ import annotations

from pathlib import Path
import subprocess
from typing import Any

import pytest

from hwpmate.app import _parse_args, _run_cli_conversion


class MockCliConverter:
    def __init__(self) -> None:
        self.progid_used = "HWPControl.HwpCtrl.1"
        self.pdf_export_mode = "saveas_first"

    def initialize(self, *, manage_com_apartment: bool = True) -> bool:
        return True

    def convert_file(
        self, in_p: Any, out_p: Any, fmt: str = "PDF", *, cancel_check: Any = None
    ) -> tuple[bool, str | None]:
        del cancel_check
        return True, None

    def cleanup(self) -> None:
        pass


class FakeLock:
    def __init__(self, available: bool = True) -> None:
        self.available = available
        self.released = False

    def try_lock(self) -> bool:
        return self.available

    def release(self) -> None:
        self.released = True


def test_parse_args_cli() -> None:
    args = _parse_args(
        [
            "--input",
            "test.hwp",
            "--format",
            "DOCX",
            "--output",
            "out_dir",
            "--recursive",
            "--overwrite",
        ]
    )
    assert args.input == "test.hwp"
    assert args.format == "DOCX"
    assert args.output == "out_dir"
    assert args.recursive is True
    assert args.overwrite is True


def test_timeout_supervisor_uses_private_pid_file_and_reports_timeout(
    monkeypatch: pytest.MonkeyPatch, capsys: pytest.CaptureFixture
) -> None:
    from hwpmate import app
    from hwpmate.mcp import runner

    calls: list = []

    class Child:
        def wait(self, timeout):
            if timeout == 2:
                raise subprocess.TimeoutExpired(["hwpmate"], timeout)
            return 1

    child = Child()

    def spawn(command, **_):
        assert command[-2] == "--timeout=0"
        assert command[command.index("--checkpoint") + 1] == "progress.jsonl"
        pids_path = Path(command[-1].split("=", 1)[1])
        assert pids_path.parent.exists()
        calls.append(pids_path)
        return child

    monkeypatch.setattr(app.subprocess, "Popen", spawn)
    monkeypatch.setattr(runner, "terminate_cli_process_tree", lambda process: calls.append(process))
    monkeypatch.setattr(runner, "cleanup_owned_hwp_processes", lambda path: calls.append(path))
    assert app.main(["--input", "example.hwp", "--timeout", "2", "--checkpoint", "progress.jsonl"]) == 124
    assert calls[1:] == [child, calls[0]]
    assert "제한 시간 초과" in capsys.readouterr().err


def test_smoke_fails_when_win32_import_is_unavailable(
    monkeypatch: pytest.MonkeyPatch,
) -> None:
    from hwpmate import app

    reports: list[dict] = []
    monkeypatch.setattr(app, "PYWIN32_AVAILABLE", False)
    monkeypatch.setattr(app, "_print_json_line", lambda result, **_: reports.append(result))
    assert app.main(["--smoke"]) == 1
    assert reports[0]["status"] == "error"
    assert reports[0]["pywin32_available"] is False


def test_cli_conversion_file_not_found() -> None:
    args = _parse_args(["--input", "non_existent_file_path_xyz.hwp"])
    ret = _run_cli_conversion(args)
    assert ret == 1


def test_cli_conversion_invalid_format(tmp_path: Path) -> None:
    doc = tmp_path / "test.hwp"
    doc.write_bytes(b"dummy")
    args = _parse_args(["--input", str(doc), "--format", "INVALID_EXT"])
    ret = _run_cli_conversion(args)
    assert ret == 1


def test_cli_conversion_success(
    tmp_path: Path, monkeypatch: pytest.MonkeyPatch
) -> None:
    doc = tmp_path / "test.hwp"
    doc.write_bytes(b"dummy")

    import hwpmate.app as app_module

    monkeypatch.setattr(app_module, "PYWIN32_AVAILABLE", True)
    monkeypatch.setattr(app_module, "HWPConverter", MockCliConverter)
    monkeypatch.setattr(app_module, "SingleInstanceLock", lambda: FakeLock())

    args = _parse_args(
        ["--input", str(doc), "--format", "PDF", "--output", str(tmp_path / "out")]
    )
    ret = _run_cli_conversion(args)
    assert ret == 0


class ScriptedCliConverter(MockCliConverter):
    """호출마다 준비된 결과를 반환하고, 성공 시 산출물을 만든다."""

    instances: list[ScriptedCliConverter] = []
    script: list[bool] = []

    def __init__(self) -> None:
        super().__init__()
        self.calls = 0
        self.auto_continue_compat_dialogs = True
        ScriptedCliConverter.instances.append(self)

    def convert_file(
        self, in_p: Any, out_p: Any, fmt: str = "PDF", *, cancel_check: Any = None
    ) -> tuple[bool, str | None]:
        del in_p, fmt, cancel_check
        self.calls += 1
        ok = self.script.pop(0) if self.script else True
        if ok:
            Path(out_p).write_bytes(b"%PDF-1.4")
            self.last_created_files = [Path(out_p)]
            return True, None
        return False, "temporary COM failure"


def _patch_cli(
    monkeypatch: pytest.MonkeyPatch, *, script: list[bool], lock: FakeLock | None = None
) -> None:
    import hwpmate.app as app_module
    import hwpmate.workers.conversion_worker.task_runner as runner_module

    ScriptedCliConverter.instances = []
    ScriptedCliConverter.script = list(script)
    monkeypatch.setattr(app_module, "PYWIN32_AVAILABLE", True)
    monkeypatch.setattr(app_module, "HWPConverter", ScriptedCliConverter)
    monkeypatch.setattr(app_module, "SingleInstanceLock", lambda: lock or FakeLock())
    monkeypatch.setattr(runner_module, "RETRY_DELAY_SECONDS", 0)


def test_cli_applies_retry_count(
    tmp_path: Path, monkeypatch: pytest.MonkeyPatch
) -> None:
    doc = tmp_path / "a.hwp"
    doc.write_bytes(b"dummy")
    _patch_cli(monkeypatch, script=[False, False, True])

    ret = _run_cli_conversion(
        _parse_args(["--input", str(doc), "--retry", "2", "--no-backup"])
    )

    assert ret == 0
    assert ScriptedCliConverter.instances[0].calls == 3


def test_cli_checkpoint_resumes_after_interrupt_and_checks_artifacts(
    tmp_path: Path, monkeypatch: pytest.MonkeyPatch
) -> None:
    import json

    input_dir = tmp_path / "inputs"
    input_dir.mkdir()
    for name in ("a.hwp", "b.hwp"):
        (input_dir / name).write_bytes(name.encode())
    output = tmp_path / "out"
    checkpoint = tmp_path / "progress.jsonl"
    report = tmp_path / "report.json"
    args = _parse_args([
        "--input", str(input_dir), "--output", str(output), "--no-backup",
        "--checkpoint", str(checkpoint), "--report", str(report),
    ])
    _patch_cli(monkeypatch, script=[])
    convert = ScriptedCliConverter.convert_file

    def interrupt(engine, in_p, out_p, *pos, **kw):
        if Path(in_p).stem == "b":
            raise KeyboardInterrupt
        return convert(engine, in_p, out_p, *pos, **kw)

    with monkeypatch.context() as m:
        m.setattr(ScriptedCliConverter, "convert_file", interrupt)
        assert _run_cli_conversion(args) == 1
    assert (output / "a.pdf").is_file()
    assert not (output / "b.pdf").exists()
    with checkpoint.open("ab") as stream:
        stream.write(b'{"incomplete write')

    assert _run_cli_conversion(args) == 0
    assert ScriptedCliConverter.instances[-1].calls == 1
    data = json.loads(report.read_text(encoding="utf-8"))
    assert data["summary"]["success_count"] == 2
    assert not any("출력 경로 충돌" in warning for warning in data["summary"]["warnings"])
    assert not (output / "a (1).pdf").exists()

    (output / "a.pdf").write_bytes(b"changed outside HwpMate")
    assert _run_cli_conversion(args) == 0
    assert ScriptedCliConverter.instances[-1].calls == 1
    assert (output / "a (1).pdf").is_file()
    assert (output / "a.pdf").read_bytes() == b"changed outside HwpMate"


def test_cli_creates_backup_by_default(
    tmp_path: Path, monkeypatch: pytest.MonkeyPatch
) -> None:
    doc = tmp_path / "a.hwp"
    doc.write_bytes(b"dummy")
    _patch_cli(monkeypatch, script=[True])

    ret = _run_cli_conversion(_parse_args(["--input", str(doc)]))

    assert ret == 0
    backups = list((tmp_path / "backup").glob("a_*.hwp"))
    assert len(backups) == 1


def test_cli_reports_skipped_same_format_and_writes_json_report(
    tmp_path: Path, monkeypatch: pytest.MonkeyPatch, capsys
) -> None:
    import json

    (tmp_path / "x.hwp").write_bytes(b"dummy")
    (tmp_path / "y.hwpx").write_bytes(b"dummy")
    report = tmp_path / "out" / "result.json"
    _patch_cli(monkeypatch, script=[True])

    ret = _run_cli_conversion(
        _parse_args(
            [
                "--input",
                str(tmp_path),
                "--format",
                "HWPX",
                "--no-backup",
                "--report",
                str(report),
            ]
        )
    )

    assert ret == 0
    assert "건너뜀 1건" in capsys.readouterr().out
    data = json.loads(report.read_text(encoding="utf-8"))
    assert data["summary"]["success_count"] == 1
    assert data["summary"]["skipped_count"] == 1


def test_cli_empty_folder_returns_error_without_exception(
    tmp_path: Path, monkeypatch: pytest.MonkeyPatch, capsys
) -> None:
    _patch_cli(monkeypatch, script=[])

    ret = _run_cli_conversion(_parse_args(["--input", str(tmp_path)]))

    assert ret == 1
    assert "변환할 파일이 없습니다" in capsys.readouterr().err


def test_cli_rejects_non_hwp_input(
    tmp_path: Path, monkeypatch: pytest.MonkeyPatch
) -> None:
    doc = tmp_path / "a.docx"
    doc.write_bytes(b"dummy")
    _patch_cli(monkeypatch, script=[])

    assert _run_cli_conversion(_parse_args(["--input", str(doc)])) == 1
    assert ScriptedCliConverter.instances == []


def test_cli_refuses_when_single_instance_lock_is_held(
    tmp_path: Path, monkeypatch: pytest.MonkeyPatch
) -> None:
    doc = tmp_path / "a.hwp"
    doc.write_bytes(b"dummy")
    _patch_cli(monkeypatch, script=[True], lock=FakeLock(available=False))

    assert _run_cli_conversion(_parse_args(["--input", str(doc)])) == 1
    assert ScriptedCliConverter.instances == []


def test_cli_no_auto_continue_flag_disables_compat_dialog_response(
    tmp_path: Path, monkeypatch: pytest.MonkeyPatch
) -> None:
    doc = tmp_path / "a.hwp"
    doc.write_bytes(b"dummy")
    _patch_cli(monkeypatch, script=[True])

    _run_cli_conversion(
        _parse_args(["--input", str(doc), "--no-backup", "--no-auto-continue"])
    )

    assert ScriptedCliConverter.instances[0].auto_continue_compat_dialogs is False


def test_cli_survives_non_utf8_console_output(
    tmp_path: Path, monkeypatch: pytest.MonkeyPatch
) -> None:
    """실 COM 현장 결함 회귀: cp949 콘솔에서 ⚠️ 경고 출력이 UnicodeEncodeError 로 죽지 않는다."""
    import io
    import sys as sys_module

    doc = tmp_path / "a.hwp"
    doc.write_bytes(b"dummy")
    out = tmp_path / "out"
    out.mkdir()
    (out / "a.pdf").write_bytes(b"planted")  # 충돌 경고(⚠️) 경로를 강제한다.
    _patch_cli(monkeypatch, script=[True])

    ascii_out = io.TextIOWrapper(io.BytesIO(), encoding="ascii")
    ascii_err = io.TextIOWrapper(io.BytesIO(), encoding="ascii")
    monkeypatch.setattr(sys_module, "stdout", ascii_out)
    monkeypatch.setattr(sys_module, "stderr", ascii_err)

    ret = _run_cli_conversion(
        _parse_args(["--input", str(doc), "--format", "PDF", "--output", str(out)])
    )

    assert ret == 0
    assert (out / "a.pdf").read_bytes() == b"planted"


class PidTrackingCliConverter(ScriptedCliConverter):
    """초기화 시 소유 한글 PID 를 가진 것처럼 동작하고, 변환 중 기록 파일을 관찰한다."""

    observed: list[dict] = []
    pids_file: Path | None = None

    def __init__(self) -> None:
        super().__init__()
        self.owned_pids: set[int] = set()

    def initialize(self, *, manage_com_apartment: bool = True) -> bool:
        self.owned_pids = {4321}
        return True

    def convert_file(
        self, in_p: Any, out_p: Any, fmt: str = "PDF", *, cancel_check: Any = None
    ) -> tuple[bool, str | None]:
        import json

        assert PidTrackingCliConverter.pids_file is not None
        PidTrackingCliConverter.observed.append(
            json.loads(PidTrackingCliConverter.pids_file.read_text(encoding="utf-8"))
        )
        return super().convert_file(in_p, out_p, fmt, cancel_check=cancel_check)

    def cleanup(self) -> None:
        self.owned_pids.clear()


def test_cli_records_and_clears_owned_pids_file(
    tmp_path: Path, monkeypatch: pytest.MonkeyPatch
) -> None:
    import json

    import hwpmate.app as app_module

    doc = tmp_path / "a.hwp"
    doc.write_bytes(b"dummy")
    pids_file = tmp_path / "state" / "pids.json"
    _patch_cli(monkeypatch, script=[True])
    PidTrackingCliConverter.observed = []
    PidTrackingCliConverter.pids_file = pids_file
    monkeypatch.setattr(app_module, "HWPConverter", PidTrackingCliConverter)

    ret = _run_cli_conversion(
        _parse_args(
            ["--input", str(doc), "--no-backup", "--owned-pids-file", str(pids_file)]
        )
    )

    assert ret == 0
    assert PidTrackingCliConverter.observed == [{"pids": [4321]}]
    assert json.loads(pids_file.read_text(encoding="utf-8")) == {"pids": []}


def test_cli_owned_pids_option_is_optional(
    tmp_path: Path, monkeypatch: pytest.MonkeyPatch
) -> None:
    doc = tmp_path / "a.hwp"
    doc.write_bytes(b"dummy")
    _patch_cli(monkeypatch, script=[True])
    assert _run_cli_conversion(_parse_args(["--input", str(doc), "--no-backup"])) == 0
    assert not list(tmp_path.glob("*.pids.json"))


def test_cli_dry_run_matches_planner_without_side_effects(
    tmp_path: Path, monkeypatch: pytest.MonkeyPatch, capsys: pytest.CaptureFixture
) -> None:
    """E3: 계획만 실행하면 출력·백업·체크포인트·COM을 건드리지 않는다."""
    import json

    import hwpmate.app as app_module

    src = tmp_path / "src"
    (src / "sub").mkdir(parents=True)
    (src / "a.hwp").write_bytes(b"dummy")
    (src / "sub" / "한글 문서.hwp").write_bytes(b"dummy")
    out = tmp_path / "out"
    report = tmp_path / "plan.json"
    checkpoint = tmp_path / "resume.jsonl"

    def _boom(*args: Any, **kwargs: Any) -> Any:
        raise AssertionError("dry-run에서는 호출 금지")

    monkeypatch.setattr(app_module, "HWPConverter", _boom)
    monkeypatch.setattr(app_module, "SingleInstanceLock", _boom)
    monkeypatch.setattr(app_module, "PYWIN32_AVAILABLE", False)

    args = _parse_args(
        [
            "--input", str(src), "--format", "PDF", "--output", str(out),
            "--recursive", "--dry-run", "--report", str(report),
            "--checkpoint", str(checkpoint),
        ]
    )
    assert _run_cli_conversion(args) == 0
    assert not out.exists()
    assert not checkpoint.exists()
    assert list(tmp_path.rglob("backup")) == []

    payload = json.loads(report.read_text(encoding="utf-8"))
    assert payload["summary"]["format_type"] == "PDF"
    assert payload["summary"]["total_requested"] == 2
    # ISSUE-002: 2건 계획에서도 미존재 폴더 경고는 1건이다.
    assert sum("실행 시 생성" in w for w in payload["summary"]["warnings"]) == 1
    planned = {
        (task["input_file"], task["output_file"]) for task in payload["tasks"]
    }
    assert planned == {
        (str(src / "a.hwp"), str(out / "a.pdf")),
        (str(src / "sub" / "한글 문서.hwp"), str(out / "sub" / "한글 문서.pdf")),
    }
    assert {task["status"] for task in payload["tasks"]} == {"대기"}

    text = capsys.readouterr().out
    assert "dry-run" in text
    assert "다시 조정될 수 있습니다" in text
    assert "--checkpoint는 실행 전용" in text


def test_cli_dry_run_with_timeout_announces_no_limit(
    tmp_path: Path, monkeypatch: pytest.MonkeyPatch, capsys: pytest.CaptureFixture
) -> None:
    """ISSUE-004: --dry-run --timeout이면 감독 미적용을 알리고 실행하지 않는다."""
    import hwpmate.app as app_module

    monkeypatch.setattr(app_module, "PYWIN32_AVAILABLE", False)
    called: list = []
    monkeypatch.setattr(
        app_module, "_run_timed_cli", lambda *a, **k: called.append(1) or 99
    )
    doc = tmp_path / "a.hwp"
    doc.write_bytes(b"dummy")

    ret = app_module.main(["--input", str(doc), "--dry-run", "--timeout", "5"])

    assert ret == 0
    assert called == []
    assert "--timeout을 적용하지 않습니다" in capsys.readouterr().out


def test_cli_dry_run_stdout_json_reports_plan_without_files(
    tmp_path: Path, monkeypatch: pytest.MonkeyPatch, capsys: pytest.CaptureFixture
) -> None:
    """G-1: --report - 지정 시 계획 JSON을 stdout으로 출력한다."""
    import json

    import hwpmate.app as app_module

    monkeypatch.setattr(app_module, "PYWIN32_AVAILABLE", False)
    src = tmp_path / "src"
    src.mkdir()
    (src / "a.hwp").write_bytes(b"dummy")

    args = _parse_args(
        ["--input", str(src), "--format", "PDF", "--dry-run", "--report", "-"]
    )
    assert _run_cli_conversion(args) == 0
    payload = json.loads(capsys.readouterr().out.splitlines()[-1])
    assert payload["summary"]["format_type"] == "PDF"
    assert payload["summary"]["total_requested"] == 1
    assert payload["tasks"][0]["status"] == "대기"
    assert list(tmp_path.iterdir()) == [src]


def test_cli_dry_run_existing_output_is_renamed_not_touched(
    tmp_path: Path, monkeypatch: pytest.MonkeyPatch
) -> None:
    """경합: 실행 중 생긴 기존 출력과 겹쳐도 계획은 이름 변경으로 피한다."""
    import json

    import hwpmate.app as app_module

    monkeypatch.setattr(app_module, "PYWIN32_AVAILABLE", False)
    src = tmp_path / "src"
    src.mkdir()
    (src / "a.hwp").write_bytes(b"dummy")
    out = tmp_path / "out"
    out.mkdir()
    deployed = out / "a.pdf"
    deployed.write_bytes(b"deployed")

    args = _parse_args(
        ["--input", str(src), "--format", "PDF", "--output", str(out), "--dry-run",
         "--report", str(tmp_path / "plan.json")]
    )
    assert _run_cli_conversion(args) == 0
    payload = json.loads((tmp_path / "plan.json").read_text(encoding="utf-8"))
    assert payload["tasks"][0]["output_file"].endswith("a (1).pdf")
    assert deployed.read_bytes() == b"deployed"


def test_cli_dry_run_missing_output_folder_reports_without_creating(
    tmp_path: Path, monkeypatch: pytest.MonkeyPatch, capsys: pytest.CaptureFixture
) -> None:
    """E3: 출력 폴더 미존재는 만들지 않고 계획+경고로 알린다."""
    import hwpmate.app as app_module

    monkeypatch.setattr(app_module, "PYWIN32_AVAILABLE", False)
    src = tmp_path / "src"
    src.mkdir()
    (src / "a.hwp").write_bytes(b"dummy")
    out = tmp_path / "no-such-out"

    args = _parse_args(
        ["--input", str(src), "--format", "PDF", "--output", str(out), "--dry-run"]
    )
    assert _run_cli_conversion(args) == 0
    assert not out.exists()
    assert "실행 시 생성" in capsys.readouterr().out
