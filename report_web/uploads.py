"""Bound untrusted Office packages before any report reader or COM process runs."""

import re
import zipfile
import zlib
from pathlib import Path
from typing import BinaryIO
from xml.parsers import expat

from daily_input_validation import InputValidationError

MAX_UPLOAD_BYTES = 300 * 1024 * 1024
MAX_REQUEST_BYTES = 512 * 1024 * 1024
MAX_EXPANDED_BYTES = 1024 * 1024 * 1024
MAX_PARTS = 10000
CHUNK = 1024 * 1024
_MAIN = {
    ".xlsx": ("xl/workbook.xml", "workbook"),
    ".xlsm": ("xl/workbook.xml", "workbook"),
    ".pptx": ("ppt/presentation.xml", "presentation"),
}
_ACTIVE = re.compile(r"macroenabled|vbaproject|macrosheet|activex", re.I)


def _manifest(stream: BinaryIO, main: str) -> set[str]:
    # Decode the manifest with an XML parser, including non-UTF-8 documents.
    xml_parts = set()
    expected = "spreadsheetml.sheet" if main.startswith("xl/") else "presentationml.presentation"
    found = False

    def entry(name, attrs):
        nonlocal found
        content = attrs.get("ContentType", "").lower()
        if _ACTIVE.search(content):
            _reject()
        part = attrs.get("PartName", "").lstrip("/").lower()
        if content.endswith(("+xml", "/xml")):
            xml_parts.add(part)
        if part == main:
            if (
                found
                or content != f"application/vnd.openxmlformats-officedocument.{expected}.main+xml"
            ):
                raise ValueError("Unexpected Office content type")
            found = True

    parser = _xml_parser()
    parser.StartElementHandler = entry
    parser.ParseFile(stream)
    if not found:
        raise ValueError("Missing main Office content type")
    return xml_parts


def _reject(*_args):
    raise InputValidationError("Unsafe Office content. Re-export without macros, DDE or DTD.")


def _xml_parser():
    parser = expat.ParserCreate(namespace_separator=" ")
    parser.StartDoctypeDeclHandler = _reject
    parser.EntityDeclHandler = _reject
    parser.ExternalEntityRefHandler = _reject
    return parser


def _check_xml(stream: BinaryIO, root: str | None, inspect_links: bool) -> None:
    parser = _xml_parser()

    def element(name, attrs):
        nonlocal root
        tag = name.rsplit(" ", 1)[-1]
        if root is not None:
            if tag != root:
                raise ValueError("Unexpected Office part")
            root = None
        if tag in ("ddeLink", "oleLink"):
            _reject()
        if not inspect_links:
            parser.StartElementHandler = None

    if root or inspect_links:
        parser.StartElementHandler = element
    parser.ParseFile(stream)


def _check_office(path: Path) -> None:
    main, root = _MAIN[path.suffix.lower()]
    with path.open("rb") as raw:
        if raw.read(4) != b"PK\x03\x04":
            raise ValueError("Not an Office archive")
    with zipfile.ZipFile(path) as archive:
        parts = archive.infolist()
        if len(parts) > MAX_PARTS or sum(p.file_size for p in parts) > MAX_EXPANDED_BYTES:
            raise InputValidationError("Office file exceeds the expanded size or part limit.")
        names = set()
        for part in parts:
            name = part.filename.casefold()
            if (
                name in names
                or name.startswith("/")
                or "\\" in name
                or ":" in name
                or ".." in name.split("/")
                or part.flag_bits & 1
                or part.compress_type not in (zipfile.ZIP_STORED, zipfile.ZIP_DEFLATED)
            ):
                raise ValueError("Invalid Office part")
            names.add(name)
            if "vbaproject" in name or "/macrosheets/" in name or "/activex/" in name:
                _reject()
        manifest = archive.getinfo("[Content_Types].xml")
        if manifest.file_size > 4 * CHUNK:
            raise ValueError("Invalid content types")
        with archive.open(manifest) as stream:
            xml_parts = _manifest(stream, main)
        archive.getinfo(main)
        archive.getinfo("_rels/.rels")
        for part in parts:
            name = part.filename.lower()
            if name in xml_parts or name.endswith((".xml", ".rels", ".vml", ".svg")):
                with archive.open(part) as stream:
                    _check_xml(
                        stream, root if name == main else None, name.startswith("xl/externallinks/")
                    )


def validate_upload(path: Path, display_name: str | None = None) -> None:
    suffix = path.suffix.lower()
    if suffix == ".csv":
        with path.open("rb") as stream:
            sample = stream.read(CHUNK)
            if not sample.strip() or sample.startswith(
                (b"PK\x03\x04", b"\xd0\xcf\x11\xe0", b"%PDF-")
            ):
                raise InputValidationError("Expected a non-empty CSV text file.")
            if sample.startswith((b"\xff\xfe", b"\xfe\xff")):
                try:
                    with path.open(encoding="utf-16") as text:
                        while chunk := text.read(CHUNK):
                            if "\x00" in chunk:
                                raise InputValidationError("Invalid CSV content.")
                except UnicodeError as exc:
                    raise InputValidationError("Invalid UTF-16 CSV content.") from exc
                return
            while sample:
                if b"\x00" in sample:
                    raise InputValidationError("Expected CSV text, not binary data.")
                sample = stream.read(CHUNK)
        return
    if suffix not in _MAIN:
        raise InputValidationError("Unsupported report file type.")
    try:
        _check_office(path)
    except InputValidationError:
        raise
    except (
        ValueError,
        KeyError,
        LookupError,
        zipfile.BadZipFile,
        expat.ExpatError,
        zlib.error,
        EOFError,
    ) as exc:
        raise InputValidationError(
            f"{display_name or path.name}: Cannot read Office file. Re-export it and retry."
        ) from exc
