"""OOXML .pptx slide-count inspection and bounded OLE .ppt encryption detection."""

from __future__ import annotations

import os
import struct
import zipfile
from dataclasses import dataclass
from pathlib import Path
from typing import IO, BinaryIO
from xml.etree import ElementTree as ET

from report_to_wechat.adapters.ooxml.zip_guard import (
    MAX_PART_BYTES,
    ZipGuardError,
    open_bounded_zip,
    read_bounded_member,
)
from report_to_wechat.domain.self_check import PptxSlideCounts

_TRANSITIONAL_P_NS = "http://schemas.openxmlformats.org/presentationml/2006/main"
_STRICT_P_NS = "http://purl.oclc.org/ooxml/presentationml/main"
_TRANSITIONAL_R_NS = (
    "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
)
_STRICT_R_NS = "http://purl.oclc.org/ooxml/officeDocument/relationships"
_PRESENTATION_NS_MAP: dict[str, tuple[str, str]] = {
    f"{{{_TRANSITIONAL_P_NS}}}presentation": (_TRANSITIONAL_P_NS, _TRANSITIONAL_R_NS),
    f"{{{_STRICT_P_NS}}}presentation": (_STRICT_P_NS, _STRICT_R_NS),
}
_SLIDE_ROOT_TAGS = frozenset((f"{{{_TRANSITIONAL_P_NS}}}sld", f"{{{_STRICT_P_NS}}}sld"))
_ZIP_LOCAL_MAGIC = b"PK\x03\x04"

_OLE_MAGIC = b"\xd0\xcf\x11\xe0\xa1\xb1\x1a\xe1"
_OLE_HEADER_BYTES = 512
_OLE_DIR_ENTRY_BYTES = 128
_OLE_STREAM_TYPE = 2
_OLE_MAX_REG_SECTOR = 0xFFFFFFFA
_OLE_MAX_DIFAT_SECTORS = 1024
_OLE_MAX_DIR_SECTORS = 4096
_ENCRYPTED_STREAM_NAMES = frozenset(("EncryptedSummary", "EncryptionInfo"))


@dataclass(frozen=True, slots=True)
class _OleHeader:
    sector_size: int
    first_dir_sector: int
    fat_sectors: tuple[int, ...]
    file_size: int


class _BoundedBinaryReader:
    """Wrap a ZIP member stream and abort if uncompressed reads exceed `max_bytes`."""

    def __init__(self, stream: IO[bytes], max_bytes: int) -> None:
        self._stream = stream
        self._remaining = max_bytes

    def read(self, size: int = -1) -> bytes:
        to_read = self._remaining + 1 if size < 0 else min(size, self._remaining + 1)
        data = self._stream.read(to_read)
        if len(data) > self._remaining:
            raise ZipGuardError("part_too_large")
        self._remaining -= len(data)
        return data


def is_pptx_zip_package(source: Path) -> bool:
    """Return True when `source` starts with the standard ZIP local-header magic bytes."""
    try:
        with source.open("rb") as handle:
            return handle.read(4) == _ZIP_LOCAL_MAGIC
    except OSError:
        return False


def _read_sector(
    handle: BinaryIO,
    sector_id: int,
    sector_size: int,
    file_size: int,
) -> bytes | None:
    offset = (sector_id + 1) * sector_size
    if offset < 0 or offset + sector_size > file_size:
        return None
    handle.seek(offset)
    data = handle.read(sector_size)
    return data if len(data) == sector_size else None


def _collect_fat_sectors(
    handle: BinaryIO,
    header_bytes: bytes,
    sector_size: int,
    file_size: int,
) -> tuple[int, ...]:
    fat_sectors = [
        sid
        for sid in struct.unpack_from("<109I", header_bytes, 76)
        if sid <= _OLE_MAX_REG_SECTOR
    ]
    next_difat, num_difat = struct.unpack_from("<II", header_bytes, 68)
    entries_per_sector = sector_size // 4 - 1
    seen: set[int] = set()
    steps = min(num_difat, _OLE_MAX_DIFAT_SECTORS)
    while next_difat <= _OLE_MAX_REG_SECTOR and steps > 0 and next_difat not in seen:
        seen.add(next_difat)
        raw = _read_sector(handle, next_difat, sector_size, file_size)
        if raw is None:
            break
        values = struct.unpack(f"<{entries_per_sector + 1}I", raw)
        fat_sectors.extend(sid for sid in values[:-1] if sid <= _OLE_MAX_REG_SECTOR)
        next_difat = values[-1]
        steps -= 1
    return tuple(fat_sectors)


def _read_ole_header(handle: BinaryIO) -> _OleHeader | None:
    handle.seek(0, os.SEEK_END)
    file_size = handle.tell()
    if file_size < _OLE_HEADER_BYTES:
        return None
    handle.seek(0)
    header = handle.read(_OLE_HEADER_BYTES)
    if len(header) != _OLE_HEADER_BYTES or header[:8] != _OLE_MAGIC:
        return None
    sector_shift = struct.unpack_from("<H", header, 30)[0]
    if sector_shift not in (9, 12):
        return None
    sector_size = 1 << sector_shift
    first_dir_sector = struct.unpack_from("<I", header, 48)[0]
    fat_sectors = _collect_fat_sectors(handle, header, sector_size, file_size)
    return _OleHeader(sector_size, first_dir_sector, fat_sectors, file_size)


def _next_fat_sector(
    handle: BinaryIO,
    ole: _OleHeader,
    sector_id: int,
) -> int | None:
    entries_per_fat = ole.sector_size // 4
    fat_index, slot = divmod(sector_id, entries_per_fat)
    if fat_index >= len(ole.fat_sectors):
        return None
    fat_sector = ole.fat_sectors[fat_index]
    offset = (fat_sector + 1) * ole.sector_size + slot * 4
    if offset + 4 > ole.file_size:
        return None
    handle.seek(offset)
    raw = handle.read(4)
    return struct.unpack("<I", raw)[0] if len(raw) == 4 else None


def _dir_sector_has_encrypted_stream(sector: bytes) -> bool:
    for pos in range(0, len(sector), _OLE_DIR_ENTRY_BYTES):
        entry = sector[pos : pos + _OLE_DIR_ENTRY_BYTES]
        if len(entry) < _OLE_DIR_ENTRY_BYTES:
            break
        if entry[66] != _OLE_STREAM_TYPE:
            continue
        name_len = struct.unpack_from("<H", entry, 64)[0]
        if name_len < 2 or name_len > 64 or name_len % 2 != 0:
            continue
        name = entry[: name_len - 2].decode("utf-16-le", "ignore")
        if name in _ENCRYPTED_STREAM_NAMES:
            return True
    return False


def is_ppt_encrypted(source: Path) -> bool:
    """Detect password-protected `.ppt` by inspecting OLE directory stream entries.

    Uses bounded sector seeks rather than loading the entire presentation into memory,
    avoiding false positives when slide text mentions `EncryptedSummary`.
    """
    try:
        with source.open("rb") as handle:
            ole = _read_ole_header(handle)
            if ole is None:
                return False
            sector_id = ole.first_dir_sector
            seen: set[int] = set()
            while (
                sector_id <= _OLE_MAX_REG_SECTOR
                and sector_id not in seen
                and len(seen) < _OLE_MAX_DIR_SECTORS
            ):
                seen.add(sector_id)
                sector = _read_sector(handle, sector_id, ole.sector_size, ole.file_size)
                if sector is None:
                    return False
                if _dir_sector_has_encrypted_stream(sector):
                    return True
                next_sid = _next_fat_sector(handle, ole, sector_id)
                if next_sid is None:
                    return False
                sector_id = next_sid
            return False
    except OSError:
        return False


def _slide_part_name(target: str) -> str:
    return target.lstrip("/") if target.startswith("/") else "ppt/" + target


def _is_slide_hidden(archive: zipfile.ZipFile, info: zipfile.ZipInfo) -> bool:
    if info.file_size > MAX_PART_BYTES:
        raise ZipGuardError("part_too_large")
    with archive.open(info) as stream:
        bounded = _BoundedBinaryReader(stream, MAX_PART_BYTES)
        for _, elem in ET.iterparse(bounded, events=("start",)):
            if elem.tag not in _SLIDE_ROOT_TAGS:
                raise ValueError("unsupported_slide_namespace")
            show = (elem.get("show") or "").strip().lower()
            return show in {"0", "false"}
    raise ValueError("empty_slide_xml")


def _count_hidden_slides(
    archive: zipfile.ZipFile,
    listed_ids: list[str],
    targets: dict[str, str],
) -> int:
    first_by_name: dict[str, zipfile.ZipInfo] = {}
    for entry in archive.infolist():
        first_by_name.setdefault(entry.filename, entry)
    hidden = 0
    for rel_id in listed_ids:
        target = targets.get(rel_id, "")
        slide_info = first_by_name.get(_slide_part_name(target))
        if slide_info is not None and _is_slide_hidden(archive, slide_info):
            hidden += 1
    return hidden


def _parse_slide_inventory(
    pres_bytes: bytes,
    rels_bytes: bytes,
) -> tuple[list[str], dict[str, str]]:
    root = ET.fromstring(pres_bytes)
    ns_pair = _PRESENTATION_NS_MAP.get(root.tag)
    if ns_pair is None:
        raise ValueError("unsupported_presentation_namespace")
    p_ns, r_ns = ns_pair
    rels = ET.fromstring(rels_bytes)
    id_list = root.find(f"{{{p_ns}}}sldIdLst")
    rel_id_attr = f"{{{r_ns}}}id"
    listed = (
        [entry.get(rel_id_attr) or "" for entry in id_list]
        if id_list is not None
        else []
    )
    targets: dict[str, str] = {}
    for rel in rels:
        rel_id = rel.get("Id")
        if rel_id:
            targets[rel_id] = rel.get("Target") or ""
    return listed, targets


def pptx_slide_counts(source: Path) -> PptxSlideCounts | None:
    """Return total and hidden slide counts for `.pptx` from `sldIdLst`, or None if unreadable.

    Supports both Transitional and Strict OOXML namespaces and ignores orphan slides.
    """
    if source.suffix.lower() != ".pptx":
        return None
    try:
        with open_bounded_zip(source) as archive:
            pres_bytes = read_bounded_member(archive, "ppt/presentation.xml")
            rels_bytes = read_bounded_member(archive, "ppt/_rels/presentation.xml.rels")
            if pres_bytes is None or rels_bytes is None:
                return None
            listed, targets = _parse_slide_inventory(pres_bytes, rels_bytes)
            hidden = _count_hidden_slides(archive, listed, targets)
            return PptxSlideCounts(total=len(listed), hidden=hidden)
    except (
        ZipGuardError,
        OSError,
        zipfile.BadZipFile,
        ET.ParseError,
        KeyError,
        ValueError,
    ):
        return None
