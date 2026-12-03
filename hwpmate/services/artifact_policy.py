from __future__ import annotations

import os
import re
from pathlib import Path
from struct import error as StructError
from xml.etree import ElementTree
from zipfile import BadZipFile, ZipFile

import olefile

from ..constants import BACKUP_DIR_NAME, SUPPORTED_EXTENSIONS

AUXILIARY_ARTIFACT_FORMATS = frozenset({"HTML", "PNG", "JPG", "BMP", "GIF"})
IMAGE_ARTIFACT_FORMATS = frozenset({"PNG", "JPG", "BMP", "GIF"})
MAX_AUXILIARY_SCAN_FILES = 500

# 한글 2022(12.0) 실측: 이미지 SaveAs 는 요청 경로 대신 페이지마다
# "{stem}001.png", "{stem}002.png" 처럼 구분자 없이 3자리 번호를 붙여 저장한다.
# 자릿수를 넓히면 형제 문서 "report1.hwp" 의 "report1001.png" 를 "report" 의 페이지로 오인한다.
# 폴더는 만들지 않으므로 이미지 형식에서는 폴더를 산출물로 보지 않는다.
_IMAGE_PAGE_SUFFIX = re.compile(r"^[_-]?\d{3}$")
# 한글 2022 HTML 저장 시 본문 이미지·수식은 문서 이름과 무관한 "PIC388B.png" 형태로 생성된다.
_HTML_EMBEDDED_IMAGE = re.compile(r"^PIC[0-9A-F]+\.(png|jpe?g|gif|bmp|wmf|emf)$", re.IGNORECASE)
# HTML 보조 폴더로 인정하는 이름 (웹 페이지 저장의 일반 관례). "{stem}_2024" 같은 형제 폴더는 제외.
_HTML_ASSET_DIR_SUFFIXES = ("_files", ".files")

# 산출물 후보에서 제외: 원본 한글 문서는 절대 산출물로 취급하지 않는다.
PROTECTED_SOURCE_EXTENSIONS = frozenset(ext.lower() for ext in SUPPORTED_EXTENSIONS)
EXCLUDED_ARTIFACT_DIR_NAMES = frozenset({BACKUP_DIR_NAME.lower()})


def uses_auxiliary_artifacts(format_type: str) -> bool:
    return format_type.upper() in AUXILIARY_ARTIFACT_FORMATS


def is_html_asset_dir_name(name: str, stem: str) -> bool:
    """HTML 보조 폴더 이름인지 ({stem}_files, {stem}.files)."""
    stem_key = stem.lower()
    if not stem_key:
        return False
    return name.lower() in {stem_key + suffix for suffix in _HTML_ASSET_DIR_SUFFIXES}


def is_html_document(path: Path, output_file: Path) -> bool:
    return (
        path.parent == output_file.parent
        and path.stem.casefold() == output_file.stem.casefold()
        and path.suffix.lower() in {".html", ".htm"}
    )


def has_complete_pdf_markers(path: Path, *, min_bytes: int = 8) -> bool:
    """Check the PDF header and final EOF line with bounded reads."""
    try:
        with path.open("rb") as stream:
            size = stream.seek(0, os.SEEK_END)
            if size < min_bytes:
                return False
            stream.seek(0)
            if stream.read(5) != b"%PDF-":
                return False
            stream.seek(max(0, size - 8192))
            tail = stream.read(8192).rstrip(b"\x00\t\n\f\r ")
        return tail.endswith((b"\n%%EOF", b"\r%%EOF"))
    except OSError:
        return False


def is_valid_hwpx_file(path: Path) -> bool:
    """Check the package and its declared document sections without extracting files."""
    try:
        with ZipFile(path) as archive:
            with archive.open("mimetype") as mime:
                if mime.read(20) != b"application/hwp+zip":
                    return False
            with archive.open("Contents/content.hpf") as container:
                package = ElementTree.parse(container).getroot()
            if package.tag.rsplit("}", 1)[-1] != "package":
                return False
            manifest = {
                item.get("id"): item.get("href", "")
                for item in package.findall("./{*}manifest/{*}item")
            }
            sections = [
                manifest.get(item.get("idref"), "")
                for item in package.findall("./{*}spine/{*}itemref")
            ]
            if not sections or not all(sections):
                return False
            names = set(archive.namelist())
            header = "Contents/header.xml"
            section_paths = {
                section if section in names else f"Contents/{section}"
                for section in sections
            } - {header}
            if not section_paths:
                return False
            documents = {name: "sec" for name in section_paths}
            documents[header] = "head"
            for name, root_name in documents.items():
                with archive.open(name) as entry:
                    nodes = ElementTree.iterparse(entry, events=("start", "end"))
                    _, root = next(nodes)
                    if root.tag.rsplit("}", 1)[-1] != root_name:
                        return False
                    for event, node in nodes:
                        if event == "end":
                            node.clear()
            return True
    except (BadZipFile, ElementTree.ParseError, KeyError, OSError, RuntimeError, ValueError, StopIteration):
        return False


OLE2_MAGIC = b"\xd0\xcf\x11\xe0\xa1\xb1\x1a\xe1"
HWP_FILE_HEADER_SIGNATURE = b"HWP Document File"
ZIP_MAGIC = b"PK\x03\x04"


def is_valid_hwp5_file(path: Path) -> bool:
    """HWP 5 CFB의 루트 FileHeader와 읽을 수 있는 DocInfo를 검사한다."""
    try:
        if path.stat().st_size < 512:
            return False
        with olefile.OleFileIO(str(path), raise_defects=olefile.DEFECT_INCORRECT) as ole:
            with ole.openstream("FileHeader") as stream:
                header = stream.read(257)
            if len(header) != 256 or header[:32].rstrip(b"\0") != HWP_FILE_HEADER_SIGNATURE:
                return False
            if header[35] != 5:
                return False
            size = ole.get_size("DocInfo")
            if size <= 0:
                return False
            with ole.openstream("DocInfo") as stream:
                stream.seek(0, 2)
                return stream.tell() == size
    except (OSError, TypeError, ValueError, IndexError, OverflowError, RecursionError, StructError):
        return False


def validate_document_signature(path: Path, format_type: str) -> str | None:
    """저장 형식에 맞는 서명과 문서 구조를 검사하고 실패 시 이유를 반환한다."""
    fmt = format_type.upper()
    if fmt not in {"HWP", "HWPX"}:
        return None
    try:
        with path.open("rb") as handle:
            header = handle.read(32)
    except OSError as exc:
        return f"출력 파일 시그니처를 읽을 수 없습니다: {path.name} ({exc})"

    if fmt == "HWP":
        if header.startswith(ZIP_MAGIC):
            return (
                f"유효한 HWP 문서가 아닙니다 (실제 형식이 HWPX/ZIP으로 저장됨): {path.name}"
            )
        if not header.startswith(OLE2_MAGIC):
            return f"유효한 HWP 문서가 아닙니다 (매직 시그니처 검사 실패): {path.name}"
        if not is_valid_hwp5_file(path):
            return f"유효한 HWP 5 문서가 아닙니다 (OLE2/FileHeader/DocInfo 검사 실패): {path.name}"
        return None

    if header.startswith(OLE2_MAGIC):
        return (
            f"유효한 HWPX 문서가 아닙니다 (실제 형식이 HWP/OLE2로 저장됨): {path.name}"
        )
    if not header.startswith(ZIP_MAGIC):
        return f"유효한 HWPX 문서가 아닙니다 (매직 시그니처 검사 실패): {path.name}"
    if not is_valid_hwpx_file(path):
        return f"유효한 HWPX 문서가 아닙니다 (ZIP/문서 구조 검사 실패): {path.name}"
    return None


def is_protected_source_path(path: Path) -> bool:
    """변환 입력이 될 수 있는 원본 한글 문서 경로인지 (확장자 기준)."""
    return path.suffix.lower() in PROTECTED_SOURCE_EXTENSIONS


def is_artifact_candidate(
    path: Path,
    output_file: Path,
    format_type: str,
    *,
    for_conflict: bool = False,
) -> bool:
    """output_file 변환의 산출물(기본/보조)로 볼 수 있는 경로인지.

    - 기본 출력 파일 이름은 항상 후보
    - 원본 한글 문서(.hwp/.hwpx)와 앱 백업 폴더는 제외
    - 이미지 형식은 같은 확장자의 페이지 파일만 ({stem}001, {stem}_001). 폴더는 제외
    - HTML 은 같은 stem 의 파일({stem}.htm, {stem}.css 등)과 {stem}_files / {stem}.files 폴더만.
      "{stem}_final.html" 같은 형제 파일은 제외
    - HTML 의 문서 이름과 무관한 PIC* 이미지는 변경 감지(스냅샷)용 후보일 뿐 충돌로 보지 않는다
    """
    name = path.name
    if name.lower() == output_file.name.lower():
        return True
    if not uses_auxiliary_artifacts(format_type):
        return False
    fmt = format_type.upper()
    try:
        is_dir = path.is_dir()
    except OSError:
        return False
    if is_dir:
        if name.lower() in EXCLUDED_ARTIFACT_DIR_NAMES:
            return False
        return fmt == "HTML" and is_html_asset_dir_name(name, output_file.stem)
    if is_protected_source_path(path):
        return False
    stem_key = output_file.stem.lower()
    if not stem_key:
        return False
    if fmt in IMAGE_ARTIFACT_FORMATS:
        if path.suffix.lower() != output_file.suffix.lower():
            return False
        base_key = path.stem.lower()
        if not base_key.startswith(stem_key):
            return False
        return bool(_IMAGE_PAGE_SUFFIX.match(base_key[len(stem_key) :]))
    if fmt == "HTML" and not for_conflict and _HTML_EMBEDDED_IMAGE.match(name):
        return True
    return path.stem.lower() == stem_key


def artifact_key(path: Path) -> str:
    return os.path.normcase(str(path.resolve() if path.exists() else path.absolute()))


def iter_candidate_artifact_paths(
    output_file: Path,
    format_type: str,
    *,
    include_nested: bool = True,
    nested_limit: int | None = MAX_AUXILIARY_SCAN_FILES,
) -> list[Path]:
    candidates: dict[str, Path] = {artifact_key(output_file): output_file}
    if not uses_auxiliary_artifacts(format_type):
        return list(candidates.values())

    parent = output_file.parent
    if not parent.exists():
        return list(candidates.values())

    nested_count = 0
    try:
        for child in parent.iterdir():
            if not is_artifact_candidate(child, output_file, format_type):
                continue
            if child.is_file():
                candidates[artifact_key(child)] = child
                continue
            if child.is_dir() and include_nested:
                if nested_limit is not None and nested_count >= nested_limit:
                    continue
                try:
                    for nested in child.rglob("*"):
                        if not nested.is_file() or is_protected_source_path(nested):
                            continue
                        if nested_limit is not None and nested_count >= nested_limit:
                            break
                        candidates[artifact_key(nested)] = nested
                        nested_count += 1
                except OSError:
                    continue
    except OSError:
        return list(candidates.values())

    return list(candidates.values())


def existing_artifact_conflicts(output_file: Path, format_type: str) -> list[Path]:
    conflicts: dict[str, Path] = {}
    if output_file.exists():
        conflicts[artifact_key(output_file)] = output_file

    if not uses_auxiliary_artifacts(format_type):
        return list(conflicts.values())

    parent = output_file.parent
    if not parent.exists():
        return list(conflicts.values())

    try:
        for child in parent.iterdir():
            if child == output_file:
                continue
            if is_artifact_candidate(
                child, output_file, format_type, for_conflict=True
            ):
                conflicts[artifact_key(child)] = child
    except OSError:
        return list(conflicts.values())

    return sorted(conflicts.values(), key=lambda path: str(path).lower())
