"""Launch a separate editor with the bundled HWP save hook."""

from __future__ import annotations

import ctypes
import os
import re
import subprocess
import sys
import time
from dataclasses import dataclass
from pathlib import Path
from tempfile import NamedTemporaryFile, mkstemp
from typing import Literal
from uuid import UUID

from ..constants import SUPPORTED_EXTENSIONS
from ..logging_config import get_logger
from .hwp_converter.process_snapshot import HWP_PROCESS_NAMES, _snapshot_process_table
from .hwp_security_module import sha256_file
from .update_installer import clean_bootloader_env

logger = get_logger(__name__)

PROFILER_DLL = "HwpSaveHookProfiler.dll"
PROFILER_SHA256 = "40e4f9404cf60be7e8b88df8c5852eff8225c78cc3b10dafdd606a9b1834ab28"
HWP_EXE_SHA256 = "8211f34ed67e169c7a957a91bbacb6aa0ded64f642c3e5b112b1ea56cd6bcdd4"
PROFILER_CLSID = "{E72ECB74-8EC7-43AE-B9F1-C03CAC1CACD3}"
_STARTUP_TIMEOUT = 12.0
_TARGET_TOKEN = "0x06000244"


class SaveHookError(RuntimeError):
    """The editor could not be started in a verified save-hook session."""


@dataclass(frozen=True)
class SaveHookSession:
    process: subprocess.Popen[bytes]
    log_path: Path
    deadline: float

    def _rejit_states(self) -> set[str]:
        try:
            lines = self.log_path.read_text(encoding="utf-8-sig").splitlines()
        except (OSError, UnicodeError):
            return set()
        prefix = f"[pid {self.process.pid}] ReJITState: token={_TARGET_TOKEN} state="
        return {line.partition(prefix)[2] for line in lines if prefix in line}

    def startup_state(self) -> Literal["pending", "ready", "failed", "unconfirmed"]:
        states = self._rejit_states()
        if "failed" in states or self.process.poll() is not None:
            return "failed"
        if states & {"request-accepted", "il-installed", "compiled"}:
            return "ready"
        return "pending" if time.monotonic() < self.deadline else "unconfirmed"

    def application_state(self) -> Literal["waiting", "applied", "failed", "closed"]:
        states = self._rejit_states()
        if "failed" in states:
            return "failed"
        if self.process.poll() is not None:
            return "closed"
        return "applied" if "compiled" in states else "waiting"


def bundled_profiler() -> Path:
    return Path(__file__).resolve().parents[1] / "resources" / "save_hook" / PROFILER_DLL


def _installed_hwp() -> Path:
    import winreg

    # HKLM's 32-bit machine registration describes the verified x86 editor.
    access = winreg.KEY_READ | winreg.KEY_WOW64_32KEY
    classes = r"SOFTWARE\Classes"
    try:
        with winreg.OpenKey(winreg.HKEY_LOCAL_MACHINE, classes + r"\HWPFrame.HwpObject\CLSID", 0, access) as key:
            clsid, _ = winreg.QueryValueEx(key, "")
        clsid = "{" + str(UUID(str(clsid))) + "}"
        with winreg.OpenKey(winreg.HKEY_LOCAL_MACHINE, classes + rf"\CLSID\{clsid}\LocalServer32", 0, access) as key:
            command, _ = winreg.QueryValueEx(key, "")
    except (OSError, ValueError) as exc:
        raise SaveHookError("설치된 한글 2022 실행 경로를 찾을 수 없습니다.") from exc
    match = re.match(r'^\s*(?:"([^"]+\.exe)"|([^"\r\n]+?\.exe))(?=\s|$)', os.path.expandvars(str(command)), re.IGNORECASE)
    if match is None:
        raise SaveHookError("설치된 한글 실행 경로를 확인할 수 없습니다.")
    path = Path(match.group(1) or match.group(2))
    if not path.is_absolute() or path.name.lower() != "hwp.exe":
        raise SaveHookError("설치된 한글 실행 경로를 확인할 수 없습니다.")
    return path.resolve(strict=True)


def _require_idle_editor() -> None:
    import pywintypes
    import win32ts

    process_table = _snapshot_process_table()
    if process_table is None:
        raise SaveHookError("실행 중인 한글을 확인할 수 없습니다.")
    current_session = win32ts.ProcessIdToSessionId(os.getpid())
    for pid, (image, _) in process_table.items():
        if image not in HWP_PROCESS_NAMES:
            continue
        try:
            session = win32ts.ProcessIdToSessionId(pid)
        except pywintypes.error as exc:
            # A process that exited after the snapshot no longer prevents launch.
            if exc.winerror == 87:
                continue
            raise SaveHookError("실행 중인 한글의 세션을 확인할 수 없습니다.") from exc
        if session == current_session:
            raise SaveHookError("한글에서 작업을 저장하고 창을 닫은 뒤 HWP 저장 유지 모드로 여세요.")


def _stage_profiler(runtime_dir: Path) -> Path:
    source = bundled_profiler()
    if sha256_file(source) != PROFILER_SHA256:
        raise SaveHookError("번들 저장 모듈의 무결성 검사에 실패했습니다.")
    cache = runtime_dir / PROFILER_SHA256
    cache.mkdir(parents=True, exist_ok=True)
    dest = cache / PROFILER_DLL
    if not dest.is_file():
        with NamedTemporaryFile(dir=cache, delete=False) as handle:
            temporary = Path(handle.name)
            try:
                handle.write(source.read_bytes())
                handle.close()
                if sha256_file(temporary) != PROFILER_SHA256:
                    raise SaveHookError("저장 모듈 복사본의 무결성 검사에 실패했습니다.")
                temporary.rename(dest)
            finally:
                temporary.unlink(missing_ok=True)
    if sha256_file(dest) != PROFILER_SHA256:
        raise SaveHookError("사용자 폴더의 저장 모듈 무결성 검사에 실패했습니다.")
    return dest


def _child_environment(profiler: Path, log_path: Path) -> dict[str, str]:
    env = clean_bootloader_env()
    bundle = getattr(sys, "_MEIPASS", None)
    if bundle:
        for name in ("PATH", "QT_PLUGIN_PATH", "QML2_IMPORT_PATH"):
            if name in env:
                env[name] = os.pathsep.join(
                    item for item in env[name].split(os.pathsep)
                    if not Path(item.strip('"')).is_relative_to(Path(bundle))
                )
    for key in list(env):
        if key.upper().startswith(("COR_PROFILER", "CORECLR_PROFILER", "HWP_SAVEHOOK_")) or key.upper() in {
            "COR_ENABLE_PROFILING", "CORECLR_ENABLE_PROFILING",
        }:
            del env[key]
    env.update({
        "COR_ENABLE_PROFILING": "1",
        "COR_PROFILER": PROFILER_CLSID,
        "COR_PROFILER_PATH": str(profiler),
        "COR_PROFILER_PATH_32": str(profiler),
        "HWP_SAVEHOOK_LOG": str(log_path),
    })
    return env


def _start_editor(command: list[str], cwd: Path, env: dict[str, str]) -> subprocess.Popen[bytes]:
    bundle = getattr(sys, "_MEIPASS", None)
    if not bundle:
        return subprocess.Popen(command, cwd=cwd, env=env)
    kernel32 = ctypes.windll.kernel32
    if not kernel32.SetDllDirectoryW(None):
        raise SaveHookError("한글 실행에 필요한 DLL 검색 경로를 설정할 수 없습니다.")
    try:
        return subprocess.Popen(command, cwd=cwd, env=env)
    finally:
        if not kernel32.SetDllDirectoryW(str(bundle)):
            logger.error("PyInstaller DLL 검색 경로 복원 실패")


def launch_hwp_save_hook(document: Path | None = None) -> SaveHookSession:
    if sys.platform != "win32":
        raise SaveHookError("HWP 저장 유지 모드는 Windows에서 사용할 수 있습니다.")

    try:
        import pywintypes
        import win32event
    except ImportError as exc:
        raise SaveHookError("HWP 저장 유지 모드에 필요한 Windows 모듈을 불러올 수 없습니다.") from exc

    try:
        target = _installed_hwp()
        if sha256_file(target) != HWP_EXE_SHA256:
            raise SaveHookError("이 한글 빌드는 HWP 저장 유지 모드 지원 목록에 없습니다. 지원 빌드는 한글 2022 교육기관용 12.0.0.4645입니다.")
        command = [str(target)]
        if document is not None:
            document = document.resolve(strict=True)
            if not document.is_file() or document.suffix.lower() not in SUPPORTED_EXTENSIONS:
                raise SaveHookError("열 수 있는 한글 문서(.hwp 또는 .hwpx)를 지정하세요.")
            command.append(str(document))

        mutex = win32event.CreateMutex(pywintypes.SECURITY_ATTRIBUTES(), False, r"Local\HwpSaveHook.Launch")
        try:
            handle = int(mutex)
            if win32event.WaitForSingleObject(handle, 0) not in {win32event.WAIT_OBJECT_0, win32event.WAIT_ABANDONED}:
                raise SaveHookError("한글 시작 작업이 진행 중입니다.")
            try:
                _require_idle_editor()
                runtime = Path(os.environ["LOCALAPPDATA"]).resolve() / "HwpMate" / "save-hook"
                profiler = _stage_profiler(runtime)
                fd, name = mkstemp(prefix="session-", suffix=".log", dir=runtime)
                os.close(fd)
                log_path = Path(name)
                try:
                    process = _start_editor(command, target.parent, _child_environment(profiler, log_path))
                except (OSError, SaveHookError):
                    log_path.unlink(missing_ok=True)
                    raise
                return SaveHookSession(process, log_path, time.monotonic() + _STARTUP_TIMEOUT)
            finally:
                win32event.ReleaseMutex(handle)
        finally:
            mutex.Close()
    except (ImportError, KeyError, OSError, pywintypes.error) as exc:
        raise SaveHookError(f"한글 저장 유지 모드를 시작할 수 없습니다. {exc}") from exc
