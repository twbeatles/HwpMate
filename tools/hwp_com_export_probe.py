"""Compare experimental COM exports on a disposable output path."""

from __future__ import annotations

import argparse
import hashlib
import json
import sys
import time
from pathlib import Path
from tempfile import mkdtemp
from typing import Any, cast

from PySide6.QtGui import QImage, QImageReader

ROOT = Path(__file__).resolve().parents[1]
if str(ROOT) not in sys.path:
    sys.path.insert(0, str(ROOT))

from hwpmate.constants import DEFAULT_OPEN_ARGS  # noqa: E402 -- sys.path bootstrap above
from hwpmate.services.hwp_converter import HWPConverter, is_com_failure_result  # noqa: E402 -- sys.path bootstrap above
from hwpmate.services.hwp_print_settings import PDF_EXPORT_PRINT_TO_PDF_EX_FIRST  # noqa: E402 -- sys.path bootstrap above


def image_info(path: Path) -> dict[str, object]:
    reader = QImageReader(str(path))
    size = reader.size()
    digest = hashlib.sha256()
    with path.open("rb") as handle:
        for chunk in iter(lambda: handle.read(1024 * 1024), b""):
            digest.update(chunk)
    pixel_format = bytes(reader.format().data()).decode("ascii")
    image = reader.read().convertToFormat(QImage.Format.Format_RGB32)
    pixels = image.constBits()
    return {
        "file": path.name,
        "bytes": path.stat().st_size,
        "width": size.width(),
        "height": size.height(),
        "format": pixel_format,
        "sha256": digest.hexdigest(),
        "pixel_sha256": hashlib.sha256(pixels).hexdigest() if pixels is not None else None,
    }


def run_probe(source: Path, output_dir: Path, dpi: int, open_args: str) -> dict[str, object]:
    converter = HWPConverter()
    converter.open_args = open_args
    report: dict[str, object] = {"source": str(source), "open_args": open_args, "dpi": dpi}
    try:
        converter.initialize()
        for name, fmt in (("saveas_bmp", "BMP"), ("saveas_pdf", "PDF"), ("print_to_pdf_ex", "PDF")):
            if name == "print_to_pdf_ex":
                converter.pdf_export_mode = PDF_EXPORT_PRINT_TO_PDF_EX_FIRST
            started = time.perf_counter()
            ok, error = converter.convert_file(source, output_dir / f"{name}.{fmt.lower()}", fmt)
            report[name] = {
                "success": ok,
                "error": error,
                "method": converter.last_export_method,
                "elapsed_seconds": time.perf_counter() - started,
                "files": [image_info(path) if fmt == "BMP" else path.name for path in converter.last_created_files],
            }

        hwp = cast(Any, converter.hwp)
        opened_at = time.perf_counter()
        if is_com_failure_result(hwp.Open(str(source), "", open_args)):
            raise RuntimeError("HWP Open returned failure for the export probe")
        try:
            # Inspect availability only. The plan allows executing PrintToPDFEx only.
            try:
                report["file_save_as_pdf_action_available"] = hwp.CreateAction("FileSaveAsPdf") is not None
            except Exception as exc:
                report["file_save_as_pdf_action_available"] = False
                report["file_save_as_pdf_action_error"] = str(exc)

            started = time.perf_counter()
            pages: list[dict[str, object]] = []
            for index in range(int(hwp.PageCount)):
                path = output_dir / f"page-image-{index + 1:03}.bmp"
                try:
                    call_started = time.perf_counter()
                    ok = not is_com_failure_result(hwp.CreatePageImage(str(path), index, dpi, 24, "BMP"))
                    page: dict[str, object] = {
                        "page": index + 1,
                        "success": ok and path.is_file(),
                        "call_seconds": time.perf_counter() - call_started,
                    }
                    if path.is_file():
                        page.update(image_info(path))
                except Exception as exc:
                    page = {"page": index + 1, "success": False, "error": str(exc)}
                pages.append(page)
            report["create_page_image"] = {"elapsed_seconds": time.perf_counter() - started, "pages": pages}
        finally:
            hwp.Clear(option=1)
            hwp = None
        report["image_probe_elapsed_seconds"] = time.perf_counter() - opened_at
    finally:
        converter.cleanup()
    return report


def main() -> int:
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("--input", required=True, type=Path)
    parser.add_argument("--output-dir", required=True, type=Path)
    parser.add_argument("--dpi", type=int, default=120)
    parser.add_argument("--open-args", default=DEFAULT_OPEN_ARGS)
    args = parser.parse_args()
    source = args.input.resolve()
    if not source.is_file() or args.dpi <= 0:
        parser.error("provide an existing input file and a positive resolution")
    args.output_dir.mkdir(parents=True, exist_ok=True)
    output_dir = Path(mkdtemp(prefix="hwp-export-probe-", dir=args.output_dir.resolve()))
    report = run_probe(source, output_dir, args.dpi, args.open_args)
    result_path = output_dir / "report.json"
    result_path.write_text(json.dumps(report, ensure_ascii=False, indent=2) + "\n", encoding="utf-8")
    print(result_path)
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
