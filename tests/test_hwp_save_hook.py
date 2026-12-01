from __future__ import annotations

import os
import subprocess
import sys
import time
from pathlib import Path
from typing import cast
from unittest.mock import Mock

import pytest

from hwpmate.services import hwp_save_hook as hook


def test_bundled_profiler_matches_pinned_binary() -> None:
    profiler = hook.bundled_profiler()
    assert hook.sha256_file(profiler) == hook.PROFILER_SHA256
    image = profiler.read_bytes()
    pe_header = int.from_bytes(image[60:64], "little")
    assert image[pe_header:pe_header + 6] == b"PE\0\0\x4c\x01"


@pytest.mark.skipif(sys.platform != "win32", reason="Windows editor launch")
def test_unsupported_hwp_never_reaches_child_launch(monkeypatch, tmp_path: Path) -> None:
    target = tmp_path / "Hwp.exe"
    target.write_bytes(b"unknown build")
    monkeypatch.setattr(hook, "_installed_hwp", lambda: target)
    start = Mock(side_effect=AssertionError("unexpected editor launch"))
    monkeypatch.setattr(hook, "_start_editor", start)

    with pytest.raises(hook.SaveHookError, match="지원 목록"):
        hook.launch_hwp_save_hook()
    start.assert_not_called()


def test_child_environment_uses_only_the_bundled_profiler(monkeypatch, tmp_path: Path) -> None:
    bundle = tmp_path / "bundle"
    external = tmp_path / "system"
    monkeypatch.setattr(sys, "_MEIPASS", str(bundle), raising=False)
    monkeypatch.setenv("PATH", os.pathsep.join([str(bundle / "Qt"), str(external)]))
    monkeypatch.setenv("CORECLR_ENABLE_PROFILING", "1")
    monkeypatch.setenv("COR_PROFILER_PATH_64", "external.dll")
    monkeypatch.setenv("HWP_SAVEHOOK_TARGET_MODE", "compatible")
    monkeypatch.setenv("_PYI_PARENT_PROCESS_LEVEL", "1")
    profiler = tmp_path / "profiler.dll"
    log = tmp_path / "session.log"

    env = hook._child_environment(profiler, log)

    assert env["PATH"] == str(external)
    assert env["COR_ENABLE_PROFILING"] == "1"
    assert env["COR_PROFILER_PATH_32"] == str(profiler)
    assert env["HWP_SAVEHOOK_LOG"] == str(log)
    assert {"CORECLR_ENABLE_PROFILING", "COR_PROFILER_PATH_64", "HWP_SAVEHOOK_TARGET_MODE", "_PYI_PARENT_PROCESS_LEVEL"}.isdisjoint(env)
    assert os.environ["COR_PROFILER_PATH_64"] == "external.dll"


def test_startup_state_requires_current_pid_and_target_token(tmp_path: Path) -> None:
    process = Mock(pid=19)
    process.poll.return_value = None
    log = tmp_path / "session.log"
    session = hook.SaveHookSession(cast(subprocess.Popen[bytes], process), log, time.monotonic() + 60)
    log.write_text("[pid 1] ReJITState: token=0x06000244 state=compiled\n", encoding="utf-8-sig")
    assert session.startup_state() == "pending"

    with log.open("a", encoding="utf-8") as handle:
        handle.write("[pid 19] ReJITState: token=0x06000244 state=request-accepted\n")
    assert session.startup_state() == "ready"
    assert session.application_state() == "waiting"

    with log.open("a", encoding="utf-8") as handle:
        handle.write("[pid 19] ReJITState: token=0x06000244 state=compiled\n")
        handle.write("[pid 19] ReJITState: token=0x06000244 state=request-accepted\n")
    assert session.application_state() == "applied"

    with log.open("a", encoding="utf-8") as handle:
        handle.write("[pid 19] ReJITState: token=0x06000244 state=failed\n")
    assert session.startup_state() == "failed"
    assert session.application_state() == "failed"
