from __future__ import annotations

import argparse
import ctypes
import json
import sys
import time
from pathlib import Path
from tempfile import TemporaryDirectory
from typing import Any, cast

ROOT = Path(__file__).resolve().parents[1]
if str(ROOT) not in sys.path:
    sys.path.insert(0, str(ROOT))

from hwpmate.constants import (  # noqa: E402 -- sys.path bootstrap above
    DEFAULT_OPEN_ARGS,
    FORMAT_TYPES,
    HWP_MESSAGE_BOX_MODE,
    HWP_MESSAGE_BOX_MODE_CANDIDATE,
)
from hwpmate.models import ConversionSummary, ConversionTask  # noqa: E402 -- sys.path bootstrap above
from hwpmate.path_utils import com_path_candidates  # noqa: E402 -- sys.path bootstrap above
from hwpmate.services.hwp_converter import HWPConverter, get_registered_hwp_progids  # noqa: E402 -- sys.path bootstrap above
from hwpmate.services.hwp_converter.artifact_snapshot import is_valid_hwp5_file  # noqa: E402 -- sys.path bootstrap above
from hwpmate.services.hwp_converter.com_types import HwpAutomation, is_com_failure_result  # noqa: E402 -- sys.path bootstrap above
from hwpmate.services.hwp_converter.process_snapshot import _snapshot_hwp_pids  # noqa: E402 -- sys.path bootstrap above
from hwpmate.services.hwp_print_settings import is_valid_pdf_file  # noqa: E402 -- sys.path bootstrap above


def is_admin() -> bool:
    try:
        return bool(ctypes.windll.shell32.IsUserAnAdmin())
    except Exception:
        return False


def parse_format_set(value: str) -> list[str]:
    formats: list[str] = []
    for raw in value.split(","):
        format_type = raw.strip().upper()
        if not format_type:
            continue
        if format_type not in FORMAT_TYPES:
            raise ValueError(f"Unsupported format: {format_type}")
        if format_type not in formats:
            formats.append(format_type)
    if not formats:
        raise ValueError("At least one output format is required")
    return formats


def parse_args() -> argparse.Namespace:
    parser = argparse.ArgumentParser(
        description="Run real HWP COM smoke conversions and write one JSON report."
    )
    input_source = parser.add_mutually_exclusive_group(required=True)
    input_source.add_argument("--input", help="Input .hwp or .hwpx file")
    input_source.add_argument(
        "--generate-fixtures", type=Path, metavar="NEW_DIRECTORY",
        help="Generate synthetic sample.hwp and sample.hwpx in a new folder, then exit.",
    )
    parser.add_argument(
        "--format", default="", help="Single output format (compatibility alias)"
    )
    parser.add_argument(
        "--formats",
        default="PDF",
        help="Comma-separated formats, e.g. PDF,DOCX,PNG,HTML",
    )
    parser.add_argument(
        "--output-dir", default="", help="Output directory. Defaults to input folder."
    )
    parser.add_argument(
        "--result-json",
        default="",
        help="Result JSON path. Defaults to output directory.",
    )
    parser.add_argument(
        "--allow-non-admin", action="store_true", help="Run even when not elevated."
    )
    parser.add_argument("--try-savesametime", action=argparse.BooleanOptionalAction, default=None)
    parser.add_argument("--try-message-box-mode", action="store_true", help="Try the expanded message box mask.")
    parser.add_argument("--open-args", default=DEFAULT_OPEN_ARGS, help="Override the exact COM Open option string for comparison.")
    parser.add_argument("--password-input", type=Path, help="First try this password-protected document in the same COM session.")
    parser.add_argument("--hwp-get-text-file", action="store_true", help="Simulate SaveAs failure to exercise real COM GetTextFile for HWP.")
    return parser.parse_args()


class _FailedSaveAsProbe:
    def __init__(self, hwp: HwpAutomation) -> None:
        self.hwp = hwp

    def __getattr__(self, name: str) -> Any:
        return getattr(self.hwp, name)

    def SaveAs(self, path: str, format_name: str, options: str = "") -> bool:
        return False


def run_smoke(
    input_file: Path,
    formats: list[str],
    output_dir: Path,
    *,
    allow_non_admin: bool,
    try_savesametime: bool | None = None,
    message_box_mode: int = HWP_MESSAGE_BOX_MODE,
    open_args: str = DEFAULT_OPEN_ARGS,
    password_input: Path | None = None,
    hwp_get_text_file: bool = False,
) -> tuple[ConversionSummary, int, dict[str, dict[str, object]]]:
    warnings: list[str] = []
    if not is_admin():
        message = (
            "Administrator privileges are recommended for HWP COM smoke verification."
        )
        if not allow_non_admin:
            raise PermissionError(message)
        warnings.append(message)
    if not get_registered_hwp_progids():
        warnings.append("No registered HWP COM ProgID was detected before conversion.")

    started = time.perf_counter()
    tasks: list[ConversionTask] = []
    checks: dict[str, dict[str, object]] = {}
    for format_type in formats:
        format_dir = output_dir / format_type
        format_dir.mkdir(parents=True, exist_ok=True)
        task = ConversionTask(
            input_file=input_file,
            output_file=format_dir
            / f"{input_file.stem}{FORMAT_TYPES[format_type].ext}",
        )
        converter = HWPConverter()
        converter.open_args = open_args
        converter.message_box_mode = message_box_mode
        if try_savesametime is not None:
            converter.try_savesametime = try_savesametime
        result_checks: dict[str, object] = {}
        checks[str(task.output_file)] = result_checks
        if password_input is not None and not tasks:
            result_checks["password_input_rejected"] = False
        try:
            converter.initialize()
            hwp = converter.hwp
            assert hwp is not None
            if password_input is not None and not tasks:
                with TemporaryDirectory(dir=output_dir) as probe_dir:
                    probe_output = Path(probe_dir) / f"password-probe{FORMAT_TYPES[format_type].ext}"
                    succeeded, error = converter.convert_file(password_input, probe_output, format_type)
                result_checks["password_input_rejected"] = (
                    not succeeded and error is not None and "HWP Open" in error
                )
                result_checks["password_input_error"] = error
            before_responses = converter.compat_dialog_responses
            if format_type == "HWP" and hwp_get_text_file:
                converter.hwp = cast(HwpAutomation, _FailedSaveAsProbe(hwp))
            success, error = converter.convert_file(
                input_file, task.output_file, format_type
            )
            converter.hwp = hwp
            if format_type in {"DOCX", "RTF"}:
                result_checks["compat_dialog_responses"] = converter.compat_dialog_responses - before_responses
            if format_type == "HWP":
                valid_hwp5 = success and is_valid_hwp5_file(task.output_file)
                result_checks["is_valid_hwp5"] = valid_hwp5
                if success and not valid_hwp5:
                    success, error = False, "Output failed the HWP 5 structure check."
                if valid_hwp5:
                    reopened = any(
                        not is_com_failure_result(hwp.Open(path, "HWP", open_args))
                        for path in com_path_candidates(task.output_file)
                    )
                    result_checks["hwp5_reopened"] = reopened
                    hwp.Clear(option=1)
                    if not reopened:
                        success, error = False, "Hancom could not reopen the HWP 5 output."
            if format_type == "PDF":
                result_checks["is_valid_pdf"] = success and is_valid_pdf_file(task.output_file)
            task.status = "성공" if success else "실패"
            task.error = error
            task.created_files = list(converter.last_created_files)
            task.output_size = converter.last_output_size
            task.output_mtime = converter.last_output_mtime
            task.save_format = converter.last_save_format
            task.export_method = converter.last_export_method
            task.progid_used = converter.progid_used
            if converter.security_module_registered is False:
                warnings.append(
                    f"{format_type}: security module registration failed: {converter.security_module_error or ''}"
                )
            if converter.process_tracking_warning:
                warnings.append(f"{format_type}: {converter.process_tracking_warning}")
        except Exception as exc:
            task.status = "실패"
            task.error = str(exc)
        finally:
            # Release the smoke check's extra COM reference before teardown.
            hwp = None
            if format_type == "HWP":
                result_checks.setdefault("is_valid_hwp5", False)
                result_checks.setdefault("hwp5_reopened", False)
            if format_type == "PDF":
                result_checks.setdefault("is_valid_pdf", False)
            converter.cleanup()
        tasks.append(task)

    summary = ConversionSummary(
        format_type=",".join(formats),
        tasks=tasks,
        warnings=warnings,
        elapsed_seconds=time.perf_counter() - started,
    )
    failed_probe = any(check.get("password_input_rejected") is False for check in checks.values())
    return summary, int(summary.failed_count > 0 or failed_probe), checks


def generate_fixtures(output: Path) -> None:
    if _snapshot_hwp_pids():
        raise RuntimeError("Close other Hangul windows before generating fixtures.")
    manifest = ROOT / "docs/quality/com_evidence/fixture_manifest.json"
    lines = json.loads(manifest.read_text(encoding="utf-8"))["lines"]
    output.mkdir(parents=True, exist_ok=False)
    converter = HWPConverter()
    try:
        converter.initialize()
        editor = converter.hwp
        if editor is None:
            raise RuntimeError("Hangul COM is unavailable.")
        set_text = getattr(editor, "SetTextFile", None)
        if not callable(set_text) or not set_text("\r\n".join(lines), "TEXT", ""):
            raise RuntimeError("Hangul could not insert the synthetic fixture text.")
        for format_type in ("HWP", "HWPX"):
            path = output / f"sample.{format_type.lower()}"
            result = editor.SaveAs(str(path), format_type, "")
            if is_com_failure_result(result) or not path.is_file():
                raise RuntimeError(f"Hangul could not save {path.name}.")
            print(path)
    finally:
        converter.cleanup()


def main() -> int:
    args = parse_args()
    if args.generate_fixtures is not None:
        if not args.allow_non_admin and not is_admin():
            print("HWP COM smoke requires elevation (or --allow-non-admin).", file=sys.stderr)
            return 3
        try:
            generate_fixtures(args.generate_fixtures.resolve())
        except (OSError, RuntimeError) as exc:
            print(f"Fixture generation failed: {exc}", file=sys.stderr)
            return 1
        return 0
    input_file = Path(args.input).resolve()
    if not input_file.is_file():
        print(f"Input file not found: {input_file}", file=sys.stderr)
        return 2
    if args.password_input is not None and not args.password_input.is_file():
        print(f"Password-protected input file not found: {args.password_input}", file=sys.stderr)
        return 2
    try:
        formats = parse_format_set(args.format or args.formats)
    except ValueError as exc:
        print(str(exc), file=sys.stderr)
        return 2

    output_dir = (
        Path(args.output_dir).resolve() if args.output_dir else input_file.parent
    )
    output_dir.mkdir(parents=True, exist_ok=True)
    result_json = (
        Path(args.result_json).resolve()
        if args.result_json
        else output_dir / f"hwp_com_smoke_{int(time.time())}.json"
    )
    try:
        summary, exit_code, checks = run_smoke(
            input_file, formats, output_dir, allow_non_admin=args.allow_non_admin,
            try_savesametime=args.try_savesametime,
            message_box_mode=HWP_MESSAGE_BOX_MODE_CANDIDATE if args.try_message_box_mode else HWP_MESSAGE_BOX_MODE,
            open_args=args.open_args,
            password_input=args.password_input.resolve() if args.password_input is not None else None,
            hwp_get_text_file=args.hwp_get_text_file,
        )
    except PermissionError as exc:
        print(str(exc), file=sys.stderr)
        return 3

    report = summary.to_json_dict()
    for task in report["tasks"]:
        task.update(checks.get(task["output_file"], {}))
    with result_json.open("w", encoding="utf-8") as handle:
        json.dump(report, handle, ensure_ascii=False, indent=2)
        handle.write("\n")
    print(f"Result JSON: {result_json}")
    for task in summary.tasks:
        if task.status == "성공":
            print(
                f"{task.output_file.suffix}: {', '.join(str(path) for path in task.created_files) or task.output_file}"
            )
        else:
            print(f"{task.output_file.suffix}: {task.detail}", file=sys.stderr)
    return exit_code


if __name__ == "__main__":
    raise SystemExit(main())
