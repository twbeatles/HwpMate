from __future__ import annotations

import base64
import struct
from io import BytesIO
from pathlib import Path
from zipfile import ZipFile

import pytest

from hwpmate.constants import HWP_MESSAGE_BOX_MODE, HWP_PROGIDS
from hwpmate.services.hwp_converter import HWPConverter
from hwpmate.services.artifact_policy import OLE2_MAGIC, is_valid_hwp5_file


class FakeHwp:
    def __init__(
        self,
        *,
        open_result: bool | int = True,
        save_results=None,
        write_output: bool = True,
        write_output_on_failure: bool = False,
        output_content: bytes = b"%PDF-1.4\n%%EOF\n",
        aux_suffix: str | None = None,
    ) -> None:
        self.open_result = open_result
        self.save_results = list(save_results or [True])
        self.write_output = write_output
        self.write_output_on_failure = write_output_on_failure
        self.output_content = output_content
        self.aux_suffix = aux_suffix
        self.save_calls: list[tuple[str, str, str | None]] = []
        self.clear_calls: list[int] = []
        self.open_options: list[str] = []
        self.message_box_mode: int | None = None
        self.encoded_hwp: str | None = None
        self.get_text_file_calls: list[tuple[str, str]] = []

    def RegisterModule(self, module_name: str, module_name_alias: str):
        del module_name, module_name_alias

    def SetMessageBoxMode(self, mode: int):
        self.message_box_mode = mode

    def Open(self, path: str, format_name: str, options: str):
        del path, format_name
        self.open_options.append(options)
        return self.open_result

    def GetTextFile(self, format_name: str, options: str):
        self.get_text_file_calls.append((format_name, options))
        return self.encoded_hwp

    def SaveAs(self, path: str, format_name: str, options: str | None = None):
        self.save_calls.append((path, format_name, options))
        result = self.save_results.pop(0) if self.save_results else True
        if (result is True or self.write_output_on_failure) and self.write_output:
            Path(path).write_bytes(self.output_content)
        if result is True and self.aux_suffix:
            output = Path(path)
            aux_path = output.with_name(
                f"{output.stem}{self.aux_suffix}{output.suffix}"
            )
            aux_path.write_bytes(self.output_content)
        return result

    def Clear(self, option: int = 0):
        self.clear_calls.append(option)

    def Quit(self):
        return None


def build_converter(fake_hwp: FakeHwp) -> HWPConverter:
    converter = HWPConverter()
    converter.hwp = fake_hwp
    converter.is_initialized = True
    return converter


def test_initialize_prefers_frame_progid_and_uses_configured_message_box_mode(monkeypatch) -> None:
    import hwpmate.services.hwp_converter.converter as converter_impl

    fake = FakeHwp()
    progids: list[str] = []

    class Client:
        @staticmethod
        def Dispatch(progid: str) -> FakeHwp:
            progids.append(progid)
            return fake

    monkeypatch.setattr(converter_impl, "require_pywin32", lambda: (object(), Client))
    monkeypatch.setattr(converter_impl, "ensure_hwp_security_module", lambda: (True, "", "module"))
    monkeypatch.setattr(converter_impl, "_snapshot_hwp_pids", set)
    monkeypatch.setattr(converter_impl.time, "sleep", lambda _: None)

    assert HWPConverter().initialize(manage_com_apartment=False)
    assert progids == ["HWPFrame.HwpObject"]
    assert HWP_PROGIDS[:3] == ["HWPFrame.HwpObject", "HWPFrame.HwpObject.2", "HWPFrame.HwpObject.1"]
    assert fake.message_box_mode == HWP_MESSAGE_BOX_MODE


def test_open_uses_protective_options(tmp_path: Path) -> None:
    source = tmp_path / "source.hwp"
    source.write_bytes(b"input")
    fake = FakeHwp(open_result=False)

    assert not build_converter(fake).convert_file(source, tmp_path / "output.pdf")[0]
    assert set(fake.open_options[0].split(";")) == {
        "forceopen:true", "lock:false", "suspendpassword:true", "versionwarning:false",
        "dsnotverify:true", "noscript:true",
    }
    assert fake.clear_calls == [1]


def test_kill_owned_processes_skips_pid_not_in_live_hwp_snapshot(monkeypatch) -> None:
    import hwpmate.services.hwp_converter.converter as converter_impl
    import hwpmate.services.hwp_converter.process_snapshot as process_snapshot

    converter = HWPConverter()
    converter.owned_pids = {111, 222}
    monkeypatch.setattr(process_snapshot, "_snapshot_hwp_pids", lambda: {222})
    monkeypatch.setattr(converter_impl, "_snapshot_hwp_pids", lambda: {222})
    calls: list[tuple[list[str], object | None]] = []

    def fake_run(args, **kwargs):
        calls.append((list(args), kwargs.get("creationflags")))

        class Result:
            returncode = 0

        return Result()

    monkeypatch.setattr(converter_impl.subprocess, "run", fake_run)

    assert converter.kill_owned_processes() is True
    assert len(calls) == 1
    assert calls[0][0] == ["taskkill", "/PID", "222", "/F"]
    assert calls[0][1] == converter_impl._CREATE_NO_WINDOW
    assert converter.owned_pids == set()


def test_try_set_xhw_windows_visible_sets_all_items() -> None:
    class FakeWindow:
        def __init__(self) -> None:
            self.Visible = True

    class FakeXWindows:
        def __init__(self) -> None:
            self.Count = 2
            self.items = [FakeWindow(), FakeWindow()]

        def Item(self, index: int):
            return self.items[index]

    class FakeHwpWithWindows(FakeHwp):
        def __init__(self) -> None:
            super().__init__()
            self.XHwpWindows = FakeXWindows()

    fake = FakeHwpWithWindows()
    converter = build_converter(fake)
    assert converter._try_set_xhw_windows_visible(False) is True
    assert all(w.Visible is False for w in fake.XHwpWindows.items)


def test_suppress_hwp_ui_flash_calls_visible_and_windows_helper(monkeypatch) -> None:
    import hwpmate.windows_integration as wi

    fake = FakeHwp()
    converter = build_converter(fake)
    converter.owned_pids = {42}
    visible_calls: list[bool] = []
    helper_calls: list[set[int] | None] = []

    monkeypatch.setattr(
        converter,
        "_try_set_xhw_windows_visible",
        lambda visible: visible_calls.append(visible) or True,
    )

    def fake_suppress(pids=None):
        helper_calls.append(pids)
        return (1, 0)

    monkeypatch.setattr(wi, "suppress_hwp_ui_flash", fake_suppress)

    converter._suppress_hwp_ui_flash()

    assert visible_calls == [False]
    assert helper_calls == [{42}]


def test_cleanup_does_not_uninitialize_unowned_com_apartment(monkeypatch) -> None:
    import hwpmate.services.hwp_converter.converter as converter_impl

    class FakePythoncom:
        def __init__(self) -> None:
            self.uninit_calls = 0

        def CoUninitialize(self) -> None:
            self.uninit_calls += 1

    fake = FakePythoncom()
    monkeypatch.setattr(converter_impl, "pythoncom", fake)
    converter = HWPConverter()
    converter.is_initialized = True
    converter.hwp = FakeHwp()
    converter._com_apartment_owned = False

    converter.cleanup()

    assert fake.uninit_calls == 0
    assert converter.is_initialized is False


def test_convert_file_pdf_saveas_first_skips_print_when_saveas_ok(
    tmp_path: Path, monkeypatch
) -> None:
    """기본 saveas_first: SaveAs 성공 시 PrintToPDFEx 를 호출하지 않는다."""
    import hwpmate.services.hwp_converter.converter as converter_impl

    monkeypatch.setattr(converter_impl, "DOCUMENT_LOAD_DELAY", 0)
    print_calls: list[object] = []

    def fake_export(hwp, path, **kwargs):
        del hwp, path, kwargs
        print_calls.append(1)
        return False, None

    monkeypatch.setattr(
        converter_impl, "try_export_pdf_via_print_to_pdf_ex", fake_export
    )
    monkeypatch.setattr(converter_impl, "apply_default_print_settings", lambda h: True)

    source = tmp_path / "a.hwp"
    source.write_text("x", encoding="utf-8")
    output = tmp_path / "a.pdf"
    fake = FakeHwp()
    converter = build_converter(fake)
    converter.pdf_export_mode = "saveas_first"

    success, error = converter.convert_file(source, output, "PDF")

    assert success is True
    assert error is None
    assert len(fake.save_calls) == 1
    assert print_calls == []
    assert converter.last_export_method == "saveas_2"


def test_suppress_hwp_ui_flash_skips_hwnd_when_no_owned_pids(monkeypatch) -> None:
    """소유 PID 없으면 HWND 전역 조작(suppress)을 호출하지 않는다."""

    calls: list[object] = []

    def fake_suppress(pids):
        calls.append(pids)
        return 0, 0

    monkeypatch.setattr(
        "hwpmate.windows_integration.suppress_hwp_ui_flash",
        fake_suppress,
    )
    converter = HWPConverter()
    converter.hwp = FakeHwp()
    converter.is_initialized = True
    converter.owned_pids = set()
    converter._suppress_hwp_ui_flash()
    assert calls == []

    converter.owned_pids = {42}
    converter._suppress_hwp_ui_flash()
    assert calls == [{42}]


def test_convert_file_pdf_saveas_invalid_magic_fails_or_falls_back(
    tmp_path: Path, monkeypatch
) -> None:
    """SaveAs 가 비-PDF 바이트를 쓰면 실패(폴백 실패 시)로 판정한다."""
    import hwpmate.services.hwp_converter.converter as converter_impl

    monkeypatch.setattr(converter_impl, "DOCUMENT_LOAD_DELAY", 0)
    monkeypatch.setattr(converter_impl, "apply_default_print_settings", lambda h: True)
    monkeypatch.setattr(
        converter_impl,
        "try_export_pdf_via_print_to_pdf_ex",
        lambda *a, **k: (False, None),
    )

    source = tmp_path / "a.hwp"
    source.write_text("x", encoding="utf-8")
    output = tmp_path / "a.pdf"
    fake = FakeHwp(output_content=b"NOT-A-PDF")
    converter = build_converter(fake)
    converter.pdf_export_mode = "saveas_first"

    success, error = converter.convert_file(source, output, "PDF")

    assert success is False
    assert error is not None
    assert "PDF" in error or "매직" in error


def test_convert_file_pdf_print_first_skips_saveas_when_print_ok(
    tmp_path: Path, monkeypatch
) -> None:
    """print_to_pdf_ex_first: PrintToPDFEx 성공 시 SaveAs 를 호출하지 않는다."""
    import hwpmate.services.hwp_converter.converter as converter_impl

    monkeypatch.setattr(converter_impl, "DOCUMENT_LOAD_DELAY", 0)

    source = tmp_path / "a.hwp"
    source.write_text("x", encoding="utf-8")
    output = tmp_path / "a.pdf"
    fake = FakeHwp()

    def fake_export(hwp, path, **kwargs):
        del hwp, kwargs
        Path(path).write_bytes(b"%PDF-1.4\nx\n%%EOF\n")
        return True, "print_to_pdf_ex"

    monkeypatch.setattr(
        converter_impl, "try_export_pdf_via_print_to_pdf_ex", fake_export
    )
    monkeypatch.setattr(converter_impl, "apply_default_print_settings", lambda h: True)

    converter = build_converter(fake)
    converter.pdf_export_mode = "print_to_pdf_ex_first"
    success, error = converter.convert_file(source, output, "PDF")

    assert success is True
    assert error is None
    assert not fake.save_calls
    assert converter.last_export_method == "print_to_pdf_ex"
    assert output.exists()


def test_convert_file_pdf_saveas_first_falls_back_to_print(
    tmp_path: Path, monkeypatch
) -> None:
    import hwpmate.services.hwp_converter.converter as converter_impl

    monkeypatch.setattr(converter_impl, "DOCUMENT_LOAD_DELAY", 0)
    monkeypatch.setattr(converter_impl, "apply_default_print_settings", lambda h: True)

    def fake_export(hwp, path, **kwargs):
        del hwp, kwargs
        Path(path).write_bytes(b"%PDF-1.4\nfallback\n%%EOF\n")
        return True, "print_to_pdf_ex"

    monkeypatch.setattr(
        converter_impl, "try_export_pdf_via_print_to_pdf_ex", fake_export
    )

    source = tmp_path / "a.hwp"
    source.write_text("x", encoding="utf-8")
    output = tmp_path / "a.pdf"
    fake = FakeHwp(save_results=[False, False], write_output=False)
    converter = build_converter(fake)
    converter.pdf_export_mode = "saveas_first"

    success, error = converter.convert_file(source, output, "PDF")

    assert success is True
    assert error is None
    assert converter.last_export_method == "print_to_pdf_ex"


def test_convert_file_pdf_falls_back_to_saveas_when_print_to_pdf_ex_fails(
    tmp_path: Path, monkeypatch
) -> None:
    import hwpmate.services.hwp_converter.converter as converter_impl

    monkeypatch.setattr(converter_impl, "DOCUMENT_LOAD_DELAY", 0)
    monkeypatch.setattr(
        converter_impl,
        "try_export_pdf_via_print_to_pdf_ex",
        lambda h, p, **kw: (False, None),
    )
    monkeypatch.setattr(converter_impl, "apply_default_print_settings", lambda h: True)

    source = tmp_path / "a.hwp"
    source.write_text("x", encoding="utf-8")
    output = tmp_path / "a.pdf"
    fake = FakeHwp()
    converter = build_converter(fake)
    converter.pdf_export_mode = "print_to_pdf_ex_first"

    success, error = converter.convert_file(source, output, "PDF")

    assert success is True
    assert error is None
    assert len(fake.save_calls) == 1
    assert fake.save_calls[0][1] == "PDF"
    assert converter.last_export_method == "saveas_2"


def test_convert_file_respects_cancel_check(tmp_path: Path, monkeypatch) -> None:
    import hwpmate.services.hwp_converter.converter as converter_impl

    monkeypatch.setattr(converter_impl, "DOCUMENT_LOAD_DELAY", 0)
    source = tmp_path / "a.hwp"
    source.write_text("x", encoding="utf-8")
    output = tmp_path / "a.pdf"
    fake = FakeHwp()

    success, error = build_converter(fake).convert_file(
        source, output, "PDF", cancel_check=lambda: True
    )
    assert success is False
    assert error == "사용자 취소"
    assert not fake.save_calls


def test_convert_file_docx_skips_print_settings_control(
    tmp_path: Path, monkeypatch
) -> None:
    import hwpmate.services.hwp_converter.converter as converter_impl

    monkeypatch.setattr(converter_impl, "DOCUMENT_LOAD_DELAY", 0)
    reset_calls: list[object] = []
    monkeypatch.setattr(
        converter_impl,
        "apply_default_print_settings",
        lambda h: reset_calls.append(h) or True,
    )
    monkeypatch.setattr(
        converter_impl,
        "try_export_pdf_via_print_to_pdf_ex",
        lambda h, p: (_ for _ in ()).throw(AssertionError("PDF 경로 호출 금지")),
    )

    source = tmp_path / "a.hwp"
    source.write_text("x", encoding="utf-8")
    output = tmp_path / "a.docx"
    fake = FakeHwp()

    success, error = build_converter(fake).convert_file(source, output, "DOCX")

    assert success is True
    assert error is None
    assert reset_calls == []
    assert len(fake.save_calls) == 1
    assert fake.save_calls[0][1] == "OOXML"


def test_convert_file_fails_when_open_returns_false(tmp_path: Path) -> None:
    source = tmp_path / "a.hwp"
    source.write_text("x", encoding="utf-8")
    output = tmp_path / "a.pdf"
    fake = FakeHwp(open_result=False)

    success, error = build_converter(fake).convert_file(source, output, "PDF")

    assert success is False
    assert error is not None and "문서 열기 실패" in error
    assert not fake.save_calls
    assert fake.clear_calls == [1]


def test_convert_file_fails_when_open_returns_zero(tmp_path: Path) -> None:
    source = tmp_path / "a.hwp"
    source.write_text("x", encoding="utf-8")
    output = tmp_path / "a.pdf"
    fake = FakeHwp(open_result=0)

    success, error = build_converter(fake).convert_file(source, output, "PDF")

    assert success is False
    assert error is not None and "문서 열기 실패" in error
    assert not fake.save_calls


def test_is_com_failure_result_normalizes_false_and_zero() -> None:
    from hwpmate.services.hwp_converter import is_com_failure_result

    assert is_com_failure_result(False) is True
    assert is_com_failure_result(0) is True
    assert is_com_failure_result(True) is False
    assert is_com_failure_result(1) is False
    assert is_com_failure_result(None) is False


def test_convert_file_falls_back_when_saveas_returns_false(tmp_path: Path) -> None:
    source = tmp_path / "a.hwp"
    source.write_text("x", encoding="utf-8")
    output = tmp_path / "a.pdf"
    fake = FakeHwp(save_results=[False, True])

    success, error = build_converter(fake).convert_file(source, output, "PDF")

    assert success is True
    assert error is None
    assert len(fake.save_calls) == 2
    assert fake.save_calls[1][2] == ""


def test_convert_file_fails_when_output_file_is_missing(tmp_path: Path) -> None:
    source = tmp_path / "a.hwp"
    source.write_text("x", encoding="utf-8")
    output = tmp_path / "a.pdf"
    fake = FakeHwp(write_output=False)

    success, error = build_converter(fake).convert_file(source, output, "PDF")

    assert success is False
    assert error is not None and "생성되지 않았습니다" in error


def test_convert_file_fails_when_existing_output_is_not_updated(tmp_path: Path) -> None:
    source = tmp_path / "a.hwp"
    source.write_text("x", encoding="utf-8")
    output = tmp_path / "a.pdf"
    output.write_bytes(b"old")
    fake = FakeHwp(write_output=False)

    success, error = build_converter(fake).convert_file(source, output, "PDF")

    assert success is False
    assert error is not None and "갱신되지 않았습니다" in error


def test_convert_file_fails_when_output_file_is_empty(tmp_path: Path) -> None:
    source = tmp_path / "a.hwp"
    source.write_text("x", encoding="utf-8")
    output = tmp_path / "a.pdf"
    fake = FakeHwp(output_content=b"")

    success, error = build_converter(fake).convert_file(source, output, "PDF")

    assert success is False
    assert error is not None and "비어 있습니다" in error


def test_convert_file_removes_new_docx_artifact_when_saveas_fails(
    tmp_path: Path,
) -> None:
    source = tmp_path / "a.hwp"
    source.write_text("x", encoding="utf-8")
    output = tmp_path / "a.docx"
    fake = FakeHwp(
        save_results=[False] * 6, write_output_on_failure=True
    )

    success, error = build_converter(fake).convert_file(source, output, "DOCX")

    assert success is False
    assert error is not None
    assert not output.exists()


def test_convert_file_preserves_existing_docx_when_failed_export_does_not_change_it(
    tmp_path: Path,
) -> None:
    source = tmp_path / "a.hwp"
    source.write_text("x", encoding="utf-8")
    output = tmp_path / "a.docx"
    output.write_bytes(b"existing")
    fake = FakeHwp(save_results=[False] * 6, write_output=False)

    success, _ = build_converter(fake).convert_file(source, output, "DOCX")

    assert success is False
    assert output.read_bytes() == b"existing"


def test_convert_file_accepts_auxiliary_image_artifact(tmp_path: Path) -> None:
    source = tmp_path / "a.hwp"
    source.write_text("x", encoding="utf-8")
    output = tmp_path / "a.png"
    fake = FakeHwp(write_output=False, aux_suffix="_001", output_content=b"x")
    converter = build_converter(fake)

    success, error = converter.convert_file(source, output, "PNG")

    assert success is True
    assert error is None
    assert converter.last_created_files == [tmp_path / "a_001.png"]
    assert converter.last_output_size == 1
    assert converter.last_save_format == "PNG"


def test_convert_file_accepts_hwp_page_numbered_images(tmp_path: Path) -> None:
    # 한글 2022 실측: 요청 경로 대신 {stem}001.png 만 생성된다.
    source = tmp_path / "sample.hwp"
    source.write_text("x", encoding="utf-8")
    output = tmp_path / "sample.png"
    fake = FakeHwp(write_output=False, aux_suffix="001", output_content=b"img")
    converter = build_converter(fake)

    success, error = converter.convert_file(source, output, "PNG")

    assert success is True, error
    assert converter.last_created_files == [tmp_path / "sample001.png"]
    assert source.read_text(encoding="utf-8") == "x"


@pytest.mark.parametrize("mode", ["shorter", "save_failed", "cancel", "publish_failed", "publish_cancel", "fallback"])
def test_image_export_publishes_complete_page_sets(tmp_path: Path, monkeypatch, mode: str) -> None:
    import os

    from hwpmate.services.hwp_converter import converter as converter_impl

    monkeypatch.setattr(converter_impl, "DOCUMENT_LOAD_DELAY", 0)
    source = tmp_path / "doc.hwp"
    source.write_bytes(b"source")
    first, second = tmp_path / "doc001.png", tmp_path / "doc002.png"
    first.write_bytes(b"old one")
    second.write_bytes(b"old two")
    neighbor = tmp_path / "doc0010.png"
    neighbor.write_bytes(b"unrelated")
    canceled = False

    class FakePages(FakeHwp):
        def SaveAs(self, path, format_name, options=None):
            nonlocal canceled
            base = Path(path)
            base.with_name("doc001.png").write_bytes(b"new one")
            if mode in {"publish_failed", "publish_cancel"} or (mode == "fallback" and options is None):
                base.with_name("doc002.png").write_bytes(b"partial two")
            canceled = mode == "cancel"
            return mode != "save_failed" and not (mode == "fallback" and options is None)

    if mode == "publish_failed":
        if os.name == "nt":
            original_rename = Path.rename

            def rename(path, target):
                if path.name == "doc002.png" and Path(target) == second:
                    raise PermissionError("publication blocked")
                return original_rename(path, target)

            monkeypatch.setattr(Path, "rename", rename)
        else:
            original_link = os.link

            def link(path, target):
                if Path(path).name == "doc002.png" and Path(target) == second:
                    raise PermissionError("publication blocked")
                return original_link(path, target)

            monkeypatch.setattr(os, "link", link)

    engine = build_converter(FakePages())
    def is_canceled() -> bool:
        return canceled or (mode == "publish_cancel" and first.is_file() and first.read_bytes() == b"new one")

    success, _ = engine.convert_file(source, tmp_path / "doc.png", "PNG", cancel_check=is_canceled)
    assert success == (mode in {"shorter", "fallback"})
    if success:
        assert first.read_bytes() == b"new one"
        assert not second.exists()
        assert engine.last_created_files == [first]
    else:
        assert first.read_bytes() == b"old one"
        assert second.read_bytes() == b"old two"
    assert source.read_bytes() == b"source"
    assert neighbor.read_bytes() == b"unrelated"
    assert not any(path.is_dir() for path in tmp_path.iterdir())


def test_convert_file_odt_uses_odf_then_falls_back_to_odt(tmp_path: Path) -> None:
    source = tmp_path / "a.hwp"
    source.write_text("x", encoding="utf-8")
    output = tmp_path / "a.odt"
    # ODF: 일반 경로 2/3-param, 확장 경로 2/3-param 모두 실패 → ODT 일반 경로 2-param 성공
    fake = FakeHwp(
        save_results=[False, False, False, False, True], output_content=b"PK\x03\x04"
    )
    converter = build_converter(fake)

    success, error = converter.convert_file(source, output, "ODT")

    assert success is True, error
    assert [call[1] for call in fake.save_calls] == ["ODF", "ODF", "ODF", "ODF", "ODT"]
    assert converter.last_save_format == "ODT"


def test_convert_file_odt_prefers_odf_format_name(tmp_path: Path) -> None:
    source = tmp_path / "a.hwp"
    source.write_text("x", encoding="utf-8")
    output = tmp_path / "a.odt"
    fake = FakeHwp(output_content=b"PK\x03\x04")
    converter = build_converter(fake)

    success, _ = converter.convert_file(source, output, "ODT")

    assert success is True
    assert fake.save_calls[0][1] == "ODF"
    assert converter.last_save_format == "ODF"


def test_convert_file_success_survives_clear_error(tmp_path: Path) -> None:
    class ClearFailsAfterSave(FakeHwp):
        def Clear(self, option: int = 0):
            super().Clear(option)
            if self.save_calls:
                raise RuntimeError("clear failed")

    source = tmp_path / "a.hwp"
    source.write_text("x", encoding="utf-8")
    output = tmp_path / "a.docx"
    fake = ClearFailsAfterSave(output_content=b"PK")
    converter = build_converter(fake)

    success, error = converter.convert_file(source, output, "DOCX")

    assert success is True, error


def test_cleanup_discards_document_instead_of_saving() -> None:
    fake = FakeHwp()
    converter = build_converter(fake)

    converter.cleanup()

    # 한글 Clear: 1=버림, 2/3=저장 (원본 문서가 디스크에 저장될 수 있음)
    assert fake.clear_calls == [1]


def test_convert_file_runs_compat_dialog_responder_for_owned_pids(
    tmp_path: Path, monkeypatch
) -> None:
    from typing import Any

    import hwpmate.windows_integration as wi

    created: list[Any] = []

    class FakeResponder:
        def __init__(self, pids_provider):
            self.pids_provider = pids_provider
            self.response_count = 2
            self.entered = False
            created.append(self)

        def __enter__(self):
            self.entered = True
            return self

        def __exit__(self, *exc):
            return None

    monkeypatch.setattr(wi, "HwpDialogAutoResponder", FakeResponder)
    source = tmp_path / "a.hwp"
    source.write_text("x", encoding="utf-8")
    fake = FakeHwp(output_content=b"PK")
    converter = build_converter(fake)
    converter.owned_pids = {4321}

    success, _ = converter.convert_file(source, tmp_path / "a.docx", "DOCX")

    assert success is True
    assert len(created) == 1
    assert created[0].pids_provider() == {4321}
    assert converter.compat_dialog_responses == 2


def test_convert_file_skips_compat_responder_without_owned_pids_or_when_disabled(
    tmp_path: Path, monkeypatch
) -> None:
    import hwpmate.windows_integration as wi

    created: list[object] = []
    monkeypatch.setattr(
        wi, "HwpDialogAutoResponder", lambda provider: created.append(provider)
    )
    source = tmp_path / "a.hwp"
    source.write_text("x", encoding="utf-8")

    converter = build_converter(FakeHwp(output_content=b"PK"))
    converter.convert_file(source, tmp_path / "a.docx", "DOCX")

    disabled = build_converter(FakeHwp(output_content=b"PK"))
    disabled.owned_pids = {4321}
    disabled.auto_continue_compat_dialogs = False
    disabled.convert_file(source, tmp_path / "b.docx", "DOCX")

    assert created == []


def _hwp5_bytes(*, major_version: int = 5, doc_info_size: int = 4) -> bytes:
    """Minimal CFB with one directory, mini FAT, mini stream, and FAT sector."""
    free, end, fat_marker = 0xFFFFFFFF, 0xFFFFFFFE, 0xFFFFFFFD
    header = bytearray(512)
    header[:8] = OLE2_MAGIC
    struct.pack_into("<5H", header, 24, 0x3E, 3, 0xFFFE, 9, 6)
    struct.pack_into("<9I", header, 40, 0, 1, 0, 0, 4096, 1, 1, end, 0)
    struct.pack_into("<109I", header, 76, 3, *([free] * 108))

    def entry(name: str, kind: int, *, start: int, size: int, left: int = free, child: int = free) -> bytes:
        result = bytearray(128)
        encoded = (name + "\0").encode("utf-16-le")
        result[:len(encoded)] = encoded
        struct.pack_into("<HBBIII", result, 64, len(encoded), kind, 1, left, free, child)
        struct.pack_into("<IQ", result, 116, start, size)
        return bytes(result)

    directory = (
        entry("Root Entry", 5, start=2, size=320, child=1)
        + entry("FileHeader", 2, start=0, size=256, left=2)
        + entry("DocInfo", 2, start=4 if doc_info_size else end, size=doc_info_size)
        + bytes(128)
    )
    mini_fat = struct.pack("<128I", 1, 2, 3, end, end, *([free] * 123))
    mini_stream = bytearray(512)
    mini_stream[:17] = b"HWP Document File"
    mini_stream[35] = major_version
    mini_stream[256:260] = b"info"
    fat = struct.pack("<128I", end, end, end, fat_marker, *([free] * 124))
    return bytes(header) + directory + mini_fat + bytes(mini_stream) + fat


@pytest.mark.parametrize("data", [OLE2_MAGIC + bytes(64), _hwp5_bytes(major_version=4), _hwp5_bytes(doc_info_size=0)])
def test_hwp5_structure_rejects_invalid_files(tmp_path: Path, data: bytes) -> None:
    output = tmp_path / "invalid.hwp"
    output.write_bytes(data)
    assert not is_valid_hwp5_file(output)


def test_convert_file_hwp_accepts_valid_structure(tmp_path: Path) -> None:
    source = tmp_path / "sample.hwpx"
    source.write_bytes(b"PK\x03\x04dummy")
    output = tmp_path / "sample.hwp"
    ole2_bytes = _hwp5_bytes()
    fake = FakeHwp(output_content=ole2_bytes)
    converter = build_converter(fake)

    success, error = converter.convert_file(source, output, "HWP")

    assert success is True, error
    assert error is None
    assert fake.save_calls[0][1] == "HWP"
    assert output.read_bytes() == ole2_bytes
    assert fake.get_text_file_calls == []
    assert fake.clear_calls == [1]


def test_convert_file_hwp_rejects_hwpx_zip_masquerading_as_hwp(
    tmp_path: Path,
) -> None:
    source = tmp_path / "sample.hwpx"
    source.write_bytes(b"PK\x03\x04dummy")
    output = tmp_path / "sample.hwp"
    fake = FakeHwp(output_content=b"PK\x03\x04fake_hwpx")
    converter = build_converter(fake)

    success, error = converter.convert_file(source, output, "HWP")

    assert success is False
    assert error is not None and "HWPX/ZIP" in error
    assert not output.exists()


@pytest.mark.parametrize("save_result", [True, False])
def test_hwp_recovers_through_get_text_file_and_removes_staged_hwpx(tmp_path: Path, save_result: bool) -> None:
    class ForcedHwpx(FakeHwp):
        def SaveAs(self, path: str, format_name: str, options: str | None = None):
            staged = Path(path)
            staged.with_suffix(".hwpx").write_bytes(b"PK\x03\x04forced")
            staged.with_name(f"{staged.stem} (1).hwpx").write_bytes(b"PK\x03\x04forced")
            return super().SaveAs(path, format_name, options)

    source = tmp_path / "report.hwpx"
    source.write_bytes(b"PK\x03\x04source")
    sibling = tmp_path / "report (1).hwpx"
    sibling.write_bytes(b"PK\x03\x04existing")
    output = tmp_path / "report.hwp"
    fake = ForcedHwpx(output_content=b"PK\x03\x04bad", save_results=[save_result] * 4)
    encoded = base64.b64encode(_hwp5_bytes()).decode("ascii")
    fake.encoded_hwp = f"{encoded[:96]}\r\n{encoded[96:]}\x00\r\n "
    converter = build_converter(fake)

    assert converter.convert_file(source, output, "HWP") == (True, None)
    assert converter.last_export_method == "get_text_file_hwp"
    assert converter.last_created_files == [output]
    assert output.read_bytes() == _hwp5_bytes()
    assert fake.get_text_file_calls == [("HWP", "")]
    assert fake.clear_calls == [1]
    assert source.read_bytes() == b"PK\x03\x04source"
    assert sibling.read_bytes() == b"PK\x03\x04existing"
    assert set(tmp_path.iterdir()) == {source, sibling, output}


def test_hwp_failed_recovery_rejects_header_only_output(tmp_path: Path) -> None:
    source = tmp_path / "source.hwpx"
    source.write_bytes(b"PK\x03\x04source")
    output = tmp_path / "output.hwp"
    fake = FakeHwp(output_content=b"HWP Document File")
    fake.encoded_hwp = base64.b64encode(OLE2_MAGIC + bytes(512)).decode("ascii")

    success, error = build_converter(fake).convert_file(source, output, "HWP")

    assert not success and error and "GetTextFile" in error
    assert fake.get_text_file_calls == [("HWP", "")]
    assert set(tmp_path.iterdir()) == {source}


@pytest.mark.parametrize(("auto_continue", "expected_options"), [(True, ["savesametime:true", None, ""]), (False, [None, ""])])
def test_compat_saveas_fallback_order(tmp_path: Path, auto_continue: bool, expected_options: list[str | None]) -> None:
    source = tmp_path / "source.hwp"
    source.write_bytes(b"input")
    fake = FakeHwp(save_results=[False] * (len(expected_options) - 1) + [True])
    converter = build_converter(fake)
    converter.auto_continue_compat_dialogs = auto_continue

    assert converter.convert_file(source, tmp_path / "output.docx", "DOCX") == (True, None)
    assert [options for _, _, options in fake.save_calls] == expected_options
    assert converter.last_export_method == "saveas_3"


def test_compat_saveas_falls_back_when_first_call_produces_no_file(tmp_path: Path) -> None:
    class MissingOutput(FakeHwp):
        def SaveAs(self, path: str, format_name: str, options: str | None = None):
            self.write_output = options != "savesametime:true"
            return super().SaveAs(path, format_name, options)

    source = tmp_path / "source.hwp"
    source.write_bytes(b"input")
    fake = MissingOutput()
    converter = build_converter(fake)

    assert converter.convert_file(source, tmp_path / "output.rtf", "RTF") == (True, None)
    assert [options for _, _, options in fake.save_calls] == ["savesametime:true", None]
    assert converter.last_export_method == "saveas_2"


def _hwpx_bytes() -> bytes:
    archive = BytesIO()
    with ZipFile(archive, "w") as zipped:
        zipped.writestr("mimetype", "application/hwp+zip")
        zipped.writestr("Contents/header.xml", "<head/>")
        zipped.writestr("Contents/section0.xml", "<sec/>")
        zipped.writestr("Contents/content.hpf", """
            <package><manifest>
              <item id="header" href="Contents/header.xml"/>
              <item id="section0" href="Contents/section0.xml"/>
            </manifest><spine><itemref idref="header"/><itemref idref="section0"/></spine>
            </package>
        """)
    return archive.getvalue()


def test_convert_file_hwpx_requires_document_structure(tmp_path: Path) -> None:
    source = tmp_path / "sample.hwp"
    source.write_bytes(OLE2_MAGIC)

    ok_out = tmp_path / "ok.hwpx"
    ok_conv = build_converter(FakeHwp(output_content=_hwpx_bytes()))
    success, error = ok_conv.convert_file(source, ok_out, "HWPX")
    assert success is True, error

    bad_out = tmp_path / "bad.hwpx"
    bad_conv = build_converter(
        FakeHwp(output_content=b"\xd0\xcf\x11\xe0\xa1\xb1\x1a\xe1")
    )
    success2, error2 = bad_conv.convert_file(source, bad_out, "HWPX")
    assert success2 is False
    assert error2 is not None and "HWP/OLE2" in error2
    assert not bad_out.exists()

    for data in (b"PK\x03\x04hwpx", _hwpx_bytes()[:-16]):
        broken = build_converter(FakeHwp(output_content=data))
        success, error = broken.convert_file(source, bad_out, "HWPX")
        assert not success and error and "ZIP/문서 구조" in error
        assert not bad_out.exists()


@pytest.mark.parametrize("format_type", ["HWP", "HWPX"])
@pytest.mark.parametrize("conflict_time", ["before_open", "during_open", "before_publish"])
def test_hancom_document_export_preserves_competing_output(
    tmp_path: Path, format_type: str, conflict_time: str
) -> None:
    source = tmp_path / ("source.hwpx" if format_type == "HWP" else "source.hwp")
    source.write_bytes(b"source")
    output = tmp_path / f"output.{format_type.lower()}"
    existing = b"competing output"
    if conflict_time == "before_open":
        output.write_bytes(existing)

    class CompetingOutput(FakeHwp):
        def Open(self, path: str, format_name: str, options: str):
            if conflict_time == "during_open":
                output.write_bytes(existing)
            return super().Open(path, format_name, options)

        def Clear(self, option: int = 0):
            if conflict_time == "before_publish":
                output.write_bytes(existing)
            return super().Clear(option)

    fake = CompetingOutput(output_content=_hwp5_bytes() if format_type == "HWP" else _hwpx_bytes())
    converter = build_converter(fake)

    success, error = converter.convert_file(source, output, format_type)

    assert not success and error and "출력 경로" in error
    assert output.read_bytes() == existing
    assert source.read_bytes() == b"source"
    assert set(tmp_path.iterdir()) == {source, output}
    assert converter.last_created_files == []
    assert fake.clear_calls == ([] if conflict_time == "before_open" else [1])


def test_hwpx_saveas_attempts_do_not_reuse_failed_output(tmp_path: Path) -> None:
    source = tmp_path / "source.hwp"
    source.write_bytes(b"source")
    output = tmp_path / "output.hwpx"

    class StaleOutput(FakeHwp):
        def SaveAs(self, path: str, format_name: str, options: str | None = None):
            self.save_calls.append((path, format_name, options))
            if len(self.save_calls) == 1:
                Path(path).write_bytes(_hwpx_bytes())
                return False
            return True

    fake = StaleOutput()
    success, error = build_converter(fake).convert_file(source, output, "HWPX")

    assert not success and error
    assert [options for _, _, options in fake.save_calls[:2]] == [None, ""]
    assert not output.exists()
    assert set(tmp_path.iterdir()) == {source}


@pytest.mark.parametrize("mode", ["saveas_first", "print_to_pdf_ex_first"])
@pytest.mark.parametrize("failure", ["invalid", "cancel", "collision"])
def test_failed_pdf_export_preserves_existing_or_competing_output(
    tmp_path: Path, monkeypatch: pytest.MonkeyPatch, mode: str, failure: str
) -> None:
    from hwpmate.services.hwp_converter import converter as converter_impl

    monkeypatch.setattr(converter_impl, "DOCUMENT_LOAD_DELAY", 0)
    source = tmp_path / "a.hwp"
    source.write_bytes(b"source document")
    output = tmp_path / "a.pdf"
    prior = b"%PDF-1.4\nprevious"
    output.write_bytes(prior)
    canceled = False

    def produce(path: str) -> None:
        nonlocal canceled
        Path(path).write_bytes(b"broken" if failure == "invalid" else b"%PDF-1.4\nnew\n%%EOF\n")
        assert Path(path) != output
        if failure == "cancel":
            canceled = True
        if failure == "collision":
            output.write_bytes(b"independent external update")

    class FakePdf(FakeHwp):
        def SaveAs(self, path, format_name, options=None):
            produce(path)
            return True

    def print_pdf(_hwp, path, **_):
        produce(path)
        return True, "print_to_pdf_ex"

    monkeypatch.setattr(converter_impl, "try_export_pdf_via_print_to_pdf_ex", print_pdf)
    engine = build_converter(FakePdf())
    engine.pdf_export_mode = mode
    success, _ = engine.convert_file(source, output, "PDF", cancel_check=lambda: canceled)
    assert not success
    assert output.read_bytes() == (b"independent external update" if failure == "collision" else prior)
    assert source.read_bytes() == b"source document"
    assert set(tmp_path.iterdir()) == {source, output}


def test_html_requires_changed_body_and_reports_actual_htm(tmp_path: Path) -> None:
    class FakeHtml(FakeHwp):
        def SaveAs(self, path, format_name, options=None):
            output = Path(path)
            output.with_suffix(".css").write_text("body {}", encoding="utf-8")
            if self.write_output:
                output.with_suffix(".htm").write_text("<html>body</html>", encoding="utf-8")
            return True

    source = tmp_path / "a.hwp"
    source.write_bytes(b"source")
    output = tmp_path / "a.html"
    engine = build_converter(FakeHtml(write_output=False))
    success, error = engine.convert_file(source, output, "HTML")
    assert not success and error and "HTML 본문" in error
    assert not output.with_suffix(".css").exists()

    engine = build_converter(FakeHtml())
    assert engine.convert_file(source, output, "HTML") == (True, None)
    assert engine.last_output_size == output.with_suffix(".htm").stat().st_size
    assert set(engine.last_created_files) == {output.with_suffix(".htm"), output.with_suffix(".css")}


def test_html_shared_resource_is_reused_only_when_identical(tmp_path: Path) -> None:
    class FakeHtml(FakeHwp):
        def SaveAs(self, path, format_name, options=None):
            output = Path(path)
            output.write_text('<html><img src="PICAB.png"></html>', encoding="utf-8")
            output.with_name("PICAB.png").write_bytes(self.output_content)
            return True

    source = tmp_path / "doc.hwp"
    source.write_bytes(b"source")
    asset = tmp_path / "PICAB.png"
    asset.write_bytes(b"shared")
    output = tmp_path / "doc.html"
    engine = build_converter(FakeHtml(output_content=b"changed"))
    assert not engine.convert_file(source, output, "HTML")[0]
    assert not output.exists()
    assert asset.read_bytes() == b"shared"
    engine = build_converter(FakeHtml(output_content=b"shared"))
    assert engine.convert_file(source, output, "HTML")[0]
    assert set(engine.last_created_files) == {output, asset}


@pytest.mark.parametrize(
    ("format_type", "suffix"),
    [("DOCX", ".docx"), ("RTF", ".rtf"), ("ODT", ".odt"), ("TXT", ".txt")],
)
def test_single_file_format_preserves_existing_output_on_partial_failure(
    tmp_path: Path, format_type: str, suffix: str
) -> None:
    """E1: SaveAs가 부분 데이터를 쓰고 실패해도 기존 결과는 그대로 둔다."""
    source = tmp_path / "a.hwp"
    source.write_bytes(b"source")
    output = tmp_path / f"a{suffix}"
    output.write_bytes(b"existing")
    fake = FakeHwp(
        save_results=[False] * 12,
        write_output_on_failure=True,
        output_content=b"partial-new",
    )

    success, error = build_converter(fake).convert_file(source, output, format_type)

    assert success is False
    assert error is not None
    assert output.read_bytes() == b"existing"
    assert source.read_bytes() == b"source"


@pytest.mark.parametrize(
    ("format_type", "suffix"),
    [("DOCX", ".docx"), ("RTF", ".rtf"), ("ODT", ".odt"), ("TXT", ".txt")],
)
def test_single_file_format_rejects_empty_staged_output(
    tmp_path: Path, format_type: str, suffix: str
) -> None:
    """E1: 임시 저장 결과가 비어 있으면 실패하고 기존 결과는 그대로 둔다."""
    source = tmp_path / "a.hwp"
    source.write_bytes(b"source")
    output = tmp_path / f"a{suffix}"
    output.write_bytes(b"existing")
    fake = FakeHwp(output_content=b"")

    success, error = build_converter(fake).convert_file(source, output, format_type)

    assert success is False
    assert error is not None and "비어 있습니다" in error
    assert output.read_bytes() == b"existing"


@pytest.mark.parametrize(
    ("format_type", "suffix"),
    [("DOCX", ".docx"), ("RTF", ".rtf"), ("ODT", ".odt"), ("TXT", ".txt")],
)
def test_single_file_format_publishes_staged_output_once(
    tmp_path: Path, format_type: str, suffix: str
) -> None:
    """E1: 성공 시 임시 저장 결과를 최종 경로에 한 번만 반영한다."""
    source = tmp_path / "a.hwp"
    source.write_bytes(b"source")
    output = tmp_path / f"a{suffix}"
    fake = FakeHwp(output_content=b"new-data")
    converter = build_converter(fake)

    success, error = converter.convert_file(source, output, format_type)

    assert success is True, error
    assert output.read_bytes() == b"new-data"
    assert converter.last_created_files == [output]
    leftover = [path for path in tmp_path.iterdir() if path.is_dir()]
    assert leftover == []


def test_single_file_format_respects_overwrite_false(tmp_path: Path) -> None:
    """E1: 덮어쓰기 미허용 시 기존 출력을 건드리지 않고 실패한다."""
    source = tmp_path / "a.hwp"
    source.write_bytes(b"source")
    output = tmp_path / "a.docx"
    output.write_bytes(b"existing")
    fake = FakeHwp(output_content=b"new-data")
    converter = build_converter(fake)
    converter.set_single_overwrite(False)

    success, error = converter.convert_file(source, output, "DOCX")

    assert success is False
    assert error is not None and "이미 파일이 있습니다" in error
    assert output.read_bytes() == b"existing"
    # ISSUE-001: Open 이후 거부 경로에서도 열린 문서를 버린다.
    assert fake.clear_calls == [1]
    assert fake.save_calls == []
