"""Read-only per-conversion `.docx` OOXML XML parse cache.

Opens the bounded ZIP archive once, loads raw bytes for `word/document.xml`,
`word/styles.xml`, and `word/numbering.xml`, and parses each XML tree at most
once on demand. `word/header*.xml` parts are streamed lazily on demand with
per-member fail-soft handling and a cumulative decompressed byte cap.
"""

from __future__ import annotations

import re
import zipfile
import zlib
from collections.abc import Callable
from dataclasses import dataclass
from pathlib import Path
from xml.etree import ElementTree as ET

from report_to_wechat.adapters.ooxml.zip_guard import (
    ZipGuardError,
    open_bounded_zip,
    read_bounded_info,
)

WORD_NS = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"
STRICT_WORD_NS = "http://purl.oclc.org/ooxml/wordprocessingml/main"
_SUPPORTED_WORD_NS = frozenset((WORD_NS, STRICT_WORD_NS))
_HEADER_PART_RE = re.compile(r"word/header\d*\.xml$")
MAX_HEADER_TOTAL_BYTES = 4 * 1024 * 1024
_ZIP_ERRORS = (ZipGuardError, OSError, zipfile.BadZipFile, zlib.error, KeyError)
_HEADER_ERRORS = (*_ZIP_ERRORS, EOFError, ET.ParseError)


def resolve_word_ns(root: ET.Element, expected_local: str) -> str | None:
    """Return Transitional or Strict WordprocessingML namespace for `root`, or None."""
    if not root.tag.startswith("{") or "}" not in root.tag:
        return None
    ns, local = root.tag[1:].split("}", 1)
    if local != expected_local or ns not in _SUPPORTED_WORD_NS:
        return None
    return ns


@dataclass(slots=True)
class _CachedXmlPart:
    expected_local: str
    present: bool
    raw: bytes | None
    parsed: bool = False
    part: tuple[ET.Element, str] | None = None
    parse_error: bool = False

    def load(self) -> tuple[ET.Element, str] | None:
        if self.parsed:
            return self.part
        self.parsed = True
        raw, self.raw = self.raw, None
        if raw is None:
            return None
        try:
            root = ET.fromstring(raw)
        except ET.ParseError:
            self.parse_error = True
            return None
        ns = resolve_word_ns(root, self.expected_local)
        if ns is None:
            return None
        self.part = (root, ns)
        return self.part


class DocxPackage:
    """Read-only lazy XML parse cache for a single `.docx` file."""

    __slots__ = (
        "_document",
        "_has_headers",
        "_header_texts",
        "_headers_loaded",
        "_numbering",
        "_styles",
        "path",
    )

    def __init__(
        self,
        path: Path,
        *,
        document_bytes: bytes | None,
        styles_bytes: bytes | None,
        numbering_bytes: bytes | None,
        has_headers: bool = False,
    ) -> None:
        self.path = path
        self._document = _CachedXmlPart(
            "document", document_bytes is not None, document_bytes
        )
        self._styles = _CachedXmlPart("styles", styles_bytes is not None, styles_bytes)
        self._numbering = _CachedXmlPart(
            "numbering", numbering_bytes is not None, numbering_bytes
        )
        self._has_headers = has_headers
        self._headers_loaded = False
        self._header_texts: tuple[str, ...] = ()

    def document_part(self) -> tuple[ET.Element, str] | None:
        """Return cached `(doc_root, doc_ns)` for `word/document.xml`, or None."""
        return self._document.load()

    def styles_part(self) -> tuple[ET.Element, str] | None:
        """Return cached `(styles_root, styles_ns)` for `word/styles.xml`, or None."""
        return self._styles.load()

    def numbering_part(self) -> tuple[ET.Element, str] | None:
        """Return cached `(numbering_root, numbering_ns)` for `word/numbering.xml`, or None."""
        return self._numbering.load()

    @property
    def styles_present(self) -> bool:
        """True if `word/styles.xml` existed in the archive."""
        return self._styles.present

    @property
    def styles_parse_error(self) -> bool:
        """True if `word/styles.xml` failed XML parsing."""
        self._styles.load()
        return self._styles.parse_error

    @property
    def numbering_present(self) -> bool:
        """True if `word/numbering.xml` existed in the archive."""
        return self._numbering.present

    @property
    def numbering_parse_error(self) -> bool:
        """True if `word/numbering.xml` failed XML parsing."""
        self._numbering.load()
        return self._numbering.parse_error

    def header_texts(
        self,
        extractor: Callable[[ET.Element, str], str],
        *,
        max_total_bytes: int = MAX_HEADER_TOTAL_BYTES,
    ) -> tuple[str, ...]:
        """Lazily stream and cache `word/header*.xml` texts, fail-soft per member."""
        if self._headers_loaded:
            return self._header_texts
        self._headers_loaded = True
        if self._has_headers:
            self._header_texts = read_bounded_headers(
                self.path, extractor, max_total_bytes=max_total_bytes
            )
        return self._header_texts


def _extract_single_header(
    archive: zipfile.ZipFile,
    info: zipfile.ZipInfo,
    remaining: int,
    extractor: Callable[[ET.Element, str], str],
) -> tuple[str | None, int]:
    if remaining <= 0 or info.file_size > remaining:
        return None, remaining
    try:
        with archive.open(info) as member:
            raw = member.read(remaining + 1)
        if len(raw) > remaining:
            return None, remaining
        remaining -= len(raw)
        hdr_root = ET.fromstring(raw)
    except _HEADER_ERRORS:
        return None, remaining
    hdr_ns = resolve_word_ns(hdr_root, "hdr")
    return (
        (extractor(hdr_root, hdr_ns), remaining)
        if hdr_ns is not None
        else (None, remaining)
    )


def read_bounded_headers(
    source: Path,
    extractor: Callable[[ET.Element, str], str],
    *,
    max_total_bytes: int = MAX_HEADER_TOTAL_BYTES,
) -> tuple[str, ...]:
    """Stream `word/header*.xml` parts on demand with per-member fail-soft and byte cap."""
    if source.suffix.lower() != ".docx":
        return ()
    try:
        archive = open_bounded_zip(source)
    except _ZIP_ERRORS:
        return ()
    texts: list[str] = []
    remaining = max_total_bytes
    with archive:
        for info in archive.infolist():
            if not _HEADER_PART_RE.match(info.filename):
                continue
            text, remaining = _extract_single_header(
                archive, info, remaining, extractor
            )
            if text is not None:
                texts.append(text)
    return tuple(texts)


def _read_first_part(
    archive: zipfile.ZipFile,
    first: dict[str, zipfile.ZipInfo],
    name: str,
) -> bytes | None:
    info = first.get(name)
    if info is None:
        return None
    return read_bounded_info(archive, info)


def open_docx_package(source: Path) -> DocxPackage | None:
    """Open `source` once with bounded ZIP guards and return a lazy `DocxPackage`, or None."""
    if source.suffix.lower() != ".docx":
        return None
    try:
        with open_bounded_zip(source) as archive:
            infos = archive.infolist()
            first = {info.filename: info for info in reversed(infos)}
            doc_bytes = _read_first_part(archive, first, "word/document.xml")
            styles_bytes = _read_first_part(archive, first, "word/styles.xml")
            num_bytes = _read_first_part(archive, first, "word/numbering.xml")
            has_headers = any(_HEADER_PART_RE.match(info.filename) for info in infos)
    except _ZIP_ERRORS:
        return None
    return DocxPackage(
        source,
        document_bytes=doc_bytes,
        styles_bytes=styles_bytes,
        numbering_bytes=num_bytes,
        has_headers=has_headers,
    )
