"""Bounded ZIP and EOCD readers guarding against zip bombs and huge central directories."""

from __future__ import annotations

import os
import tempfile
import zipfile
from pathlib import Path
from typing import IO, BinaryIO

MAX_ZIP_ENTRIES = 5000
MAX_PART_BYTES = 100 * 1024 * 1024
CENTRAL_HEADER_SIZE = 46
MAX_ZIP_RECORD_BOUND = 50000
_EOCD_TAIL_WINDOW = 65535 + 22
_EOCD_MIN_LEN = 22
_EOCD_SIGNATURE = b"PK\x05\x06"
_CENTRAL_DIR_SIGNATURE = b"PK\x01\x02"
_ZIP64_LOCATOR_SIGNATURE = b"PK\x06\x07"
_ZIP64_LOCATOR_LEN = 20


class ZipGuardError(RuntimeError):
    """Raised when a ZIP package violates EOCD, entry-count, duplicate, or part-size limits."""


def _locate_eocd(handle: BinaryIO, file_size: int) -> tuple[int, bytes] | None:
    if file_size < _EOCD_MIN_LEN:
        return None
    handle.seek(file_size - _EOCD_MIN_LEN)
    end_rec = handle.read(_EOCD_MIN_LEN)
    if (
        len(end_rec) == _EOCD_MIN_LEN
        and end_rec[:4] == _EOCD_SIGNATURE
        and end_rec[-2:] == b"\x00\x00"
    ):
        return file_size - _EOCD_MIN_LEN, end_rec
    tail_start = max(0, file_size - _EOCD_TAIL_WINDOW)
    handle.seek(tail_start)
    tail = handle.read()
    index = tail.rfind(_EOCD_SIGNATURE)
    if index < 0:
        return None
    return tail_start + index, tail[index:]


def _has_zip64_locator(handle: BinaryIO, eocd_offset: int) -> bool:
    if eocd_offset < _ZIP64_LOCATOR_LEN:
        return False
    handle.seek(eocd_offset - _ZIP64_LOCATOR_LEN)
    return handle.read(4) == _ZIP64_LOCATOR_SIGNATURE


def _parse_eocd_fields(candidate: bytes) -> tuple[int, int, int] | None:
    if len(candidate) < _EOCD_MIN_LEN:
        return None
    comment_len = int.from_bytes(candidate[20:22], "little")
    if _EOCD_MIN_LEN + comment_len != len(candidate):
        return None
    disk_num = int.from_bytes(candidate[4:6], "little")
    cd_disk = int.from_bytes(candidate[6:8], "little")
    entries_this_disk = int.from_bytes(candidate[8:10], "little")
    count = int.from_bytes(candidate[10:12], "little")
    directory_bytes = int.from_bytes(candidate[12:16], "little")
    offset = int.from_bytes(candidate[16:20], "little")
    if disk_num != 0 or cd_disk != 0 or entries_this_disk != count:
        return None
    if count == 0xFFFF or directory_bytes == 0xFFFFFFFF or offset == 0xFFFFFFFF:
        return None
    return count, directory_bytes, offset


def _validate_eocd_candidate(
    handle: BinaryIO,
    candidate: bytes,
    file_size: int,
) -> tuple[int, int] | None:
    fields = _parse_eocd_fields(candidate)
    if fields is None:
        return None
    count, directory_bytes, offset = fields
    if offset + directory_bytes + len(candidate) != file_size:
        return None
    if directory_bytes < CENTRAL_HEADER_SIZE:
        return None
    handle.seek(offset)
    if handle.read(4) != _CENTRAL_DIR_SIGNATURE:
        return None
    return count, directory_bytes


def zip_entry_count(path: Path) -> int | None:
    """Read the EOCD-reported entry count before constructing `ZipFile`, or return None.

    Validates the exact EOCD record that Python's `zipfile` will consume, bounding
    central-directory allocation before `ZipInfo` objects are constructed. Rejects
    ZIP64 records, multi-disk headers, invalid offsets, and spoofed EOCD signatures.
    """
    try:
        with path.open("rb") as handle:
            handle.seek(0, os.SEEK_END)
            file_size = handle.tell()
            located = _locate_eocd(handle, file_size)
            if located is None:
                return None
            eocd_offset, candidate = located
            if _has_zip64_locator(handle, eocd_offset):
                return None
            parsed = _validate_eocd_candidate(handle, candidate, file_size)
            if parsed is None:
                return None
            count, directory_bytes = parsed
    except OSError:
        return None
    if directory_bytes // CENTRAL_HEADER_SIZE > MAX_ZIP_RECORD_BOUND:
        return None
    return count


def open_bounded_zip(
    path: Path,
    *,
    max_entries: int = MAX_ZIP_ENTRIES,
    reject_duplicates: bool = False,
) -> zipfile.ZipFile:
    """Open a ZIP archive after bounded EOCD, entry-count, and optional duplicate checks.

    Raises `ZipGuardError` on malformed EOCD, bad ZIP format, too many entries, or duplicates.
    """
    reported = zip_entry_count(path)
    if reported is None:
        raise ZipGuardError("bad_zip")
    if reported > max_entries:
        raise ZipGuardError("too_many_entries")
    try:
        archive = zipfile.ZipFile(str(path), "r")
    except (OSError, zipfile.BadZipFile) as exc:
        raise ZipGuardError("bad_zip") from exc
    infos = archive.infolist()
    if len(infos) > max_entries:
        archive.close()
        raise ZipGuardError("too_many_entries")
    if reject_duplicates and len({info.filename for info in infos}) != len(infos):
        archive.close()
        raise ZipGuardError("duplicate_entries")
    return archive


def read_bounded_info(
    archive: zipfile.ZipFile,
    info: zipfile.ZipInfo,
    *,
    max_bytes: int = MAX_PART_BYTES,
) -> bytes:
    """Read a specific `ZipInfo` member if its uncompressed size is within `max_bytes`.

    Raises `ZipGuardError("part_too_large")` when `info.file_size > max_bytes`.
    """
    if info.file_size > max_bytes:
        raise ZipGuardError("part_too_large")
    return archive.read(info)


def read_bounded_member(
    archive: zipfile.ZipFile,
    name: str,
    *,
    max_bytes: int = MAX_PART_BYTES,
) -> bytes | None:
    """Read the first archive entry named `name` within `max_bytes`, or return None if absent.

    Using the first matching `ZipInfo` prevents duplicate-name entries from bypassing
    uncompressed-size validation.
    """
    target = next((info for info in archive.infolist() if info.filename == name), None)
    if target is None:
        return None
    return read_bounded_info(archive, target, max_bytes=max_bytes)


def is_same_file_target(src: Path, dst: Path) -> bool:
    """Return True when `src` and `dst` resolve to the same file, including hard/symlinks."""
    if src.resolve() == dst.resolve():
        return True
    if dst.exists():
        try:
            return os.path.samefile(src, dst)
        except OSError:
            return False
    return False


def _copy_bounded_stream(
    reader: IO[bytes],
    writer: IO[bytes],
    *,
    max_bytes: int = MAX_PART_BYTES,
) -> None:
    copied = 0
    while True:
        chunk = reader.read(1 << 20)
        if not chunk:
            return
        copied += len(chunk)
        if copied > max_bytes:
            raise ZipGuardError("part_too_large")
        writer.write(chunk)


def _write_stored_contents(
    archive: zipfile.ZipFile,
    infos: list[zipfile.ZipInfo],
    replacements: dict[str, bytes],
    target: Path,
    *,
    max_bytes: int = MAX_PART_BYTES,
) -> None:
    pending = dict(replacements)
    with zipfile.ZipFile(target, "w", compression=zipfile.ZIP_STORED) as out:
        for info in infos:
            clone = zipfile.ZipInfo(info.filename, date_time=info.date_time)
            clone.compress_type = zipfile.ZIP_STORED
            clone.external_attr = info.external_attr
            if info.filename in pending:
                out.writestr(clone, pending.pop(info.filename))
                continue
            with archive.open(info) as reader, out.open(clone, "w") as writer:
                _copy_bounded_stream(reader, writer, max_bytes=max_bytes)
        default_dt = infos[0].date_time if infos else (1980, 1, 1, 0, 0, 0)
        for name, data in pending.items():
            clone = zipfile.ZipInfo(name, date_time=default_dt)
            clone.compress_type = zipfile.ZIP_STORED
            out.writestr(clone, data)


def write_bounded_stored_zip(
    archive: zipfile.ZipFile,
    infos: list[zipfile.ZipInfo],
    replacements: dict[str, bytes],
    dst: Path,
    *,
    max_bytes: int = MAX_PART_BYTES,
) -> None:
    """Copy `archive` with `replacements` into a staged `ZIP_STORED` file and atomically publish `dst`.

    Validates every copied member against `max_bytes` before opening the staging file and while
    streaming, and removes the staging file if any write or CRC error occurs.
    """
    for info in infos:
        if info.filename not in replacements and info.file_size > max_bytes:
            raise ZipGuardError("part_too_large")
    dst.parent.mkdir(parents=True, exist_ok=True)
    with tempfile.NamedTemporaryFile(
        dir=dst.parent,
        prefix=f".{dst.name}.",
        suffix=".tmp",
        delete=False,
    ) as staged:
        tmp_path = Path(staged.name)
    try:
        _write_stored_contents(
            archive, infos, replacements, tmp_path, max_bytes=max_bytes
        )
        os.replace(tmp_path, dst)
    except BaseException:
        tmp_path.unlink(missing_ok=True)
        raise
