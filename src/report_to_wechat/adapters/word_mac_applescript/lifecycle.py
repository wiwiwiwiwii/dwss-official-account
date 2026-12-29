"""macOS Word operational safety: `flock`, atomic `owner.json`, orphan recovery, and preflight checks."""

from __future__ import annotations

import contextlib
import enum
import json
import os
import secrets
import shutil
import struct
import subprocess
import zipfile
from collections.abc import Callable, Iterator, Sequence
from dataclasses import asdict, dataclass
from pathlib import Path
from types import ModuleType
from typing import BinaryIO, assert_never
from xml.etree import ElementTree as ET

from report_to_wechat.adapters import ooxml
from report_to_wechat.adapters.word_mac_applescript.scripts import (
    CLEANUP_TIMEOUT_S,
    ORPHAN_CLEANUP_SCRIPT,
    QUIT_IF_EMPTY_SCRIPT,
    WORD_BUNDLE_ID,
    WORK_PREFIX,
    default_osascript_finder,
    default_osascript_runner,
    normalize_alerts,
    normalize_security,
    run_cmd,
)
from report_to_wechat.app.ports import ConversionError, LogCallback

_fcntl_mod: ModuleType | None
try:
    import fcntl as _imported_fcntl

    _fcntl_mod = _imported_fcntl
except ImportError:  # pragma: no cover - Windows host running mac unit tests
    _fcntl_mod = None

DEFAULT_WORD_CONTAINER_TMP = (
    Path.home() / "Library/Containers/com.microsoft.Word/Data/tmp"
)
DEFAULT_WORD_LOCK_FILE = (
    Path.home() / "Library/Application Support/报告转公众号/word-mac.lock"
)

_APP_DIRS = (Path("/Applications"), Path.home() / "Applications")
_OLE_MAGIC = b"\xd0\xcf\x11\xe0\xa1\xb1\x1a\xe1"
_OLE_MAX_REG_SECTOR = 0xFFFFFFFA
_OLE_ENCRYPTED_STREAMS = frozenset(("EncryptionInfo", "EncryptedSummary"))
_DOCX_ROOT_NS = {
    f"{{{ns}}}document": ns
    for ns in (
        "http://schemas.openxmlformats.org/wordprocessingml/2006/main",
        "http://purl.oclc.org/ooxml/wordprocessingml/main",
    )
}
_PAGE1_BOOKMARK = "_r2wx_page1"


def _noop_log(_message: str) -> None:
    return None


class WordProbeStatus(enum.Enum):
    """Result classification for probing running Microsoft Word processes."""

    RUNNING = "running"
    NOT_RUNNING = "not_running"
    UNAVAILABLE = "unavailable"


@dataclass(frozen=True, slots=True)
class WordProcessIdentity:
    """Running Microsoft Word identity combining PID and OS start timestamp."""

    pid: int
    lstart: str


@dataclass(frozen=True, slots=True)
class WordProcessProbe:
    """Structured outcome of `word_identity_probe` distinguishing absent vs ambiguous."""

    status: WordProbeStatus
    identity: WordProcessIdentity | None = None


@dataclass(frozen=True, slots=True)
class OwnerRecord:
    """Persisted `owner.json` state for crash-safe orphan and setting recovery."""

    pid: int
    word_pid: int | None
    word_lstart: str
    started: bool
    token: str
    paths: tuple[str, ...]
    saved_security: str
    saved_alerts: str
    abandoned: bool = False


def _is_word_bundle(candidate: Path) -> bool:
    return candidate.suffix == ".app" and (candidate / "Contents/Info.plist").is_file()


def find_word_app() -> Path | None:
    """Locate `Microsoft Word.app` in standard application folders or Spotlight."""
    for folder in _APP_DIRS:
        if _is_word_bundle(cand := folder / "Microsoft Word.app"):
            return cand
    try:
        res = run_cmd(
            ["mdfind", f"kMDItemCFBundleIdentifier == '{WORD_BUNDLE_ID}'"], 10.0
        )
    except (OSError, subprocess.SubprocessError):
        return None
    return next(
        (c for s in res.stdout.splitlines() if _is_word_bundle(c := Path(s.strip()))),
        None,
    )


def default_pid_alive(pid: int) -> bool:
    """Return True if `pid` appears alive or cannot be disproven."""
    if pid <= 0:
        return False
    try:
        os.kill(int(pid), 0)
        return True
    except ProcessLookupError:
        return False
    except (OSError, ValueError, TypeError):
        return True


def default_word_process_probe() -> WordProcessProbe:
    """Probe running Microsoft Word processes, distinguishing absent vs unavailable/ambiguous."""
    try:
        res = run_cmd(["ps", "-axo", "pid=,lstart=,comm="], 5.0)
    except (OSError, subprocess.SubprocessError):
        return WordProcessProbe(WordProbeStatus.UNAVAILABLE)
    if res.returncode != 0:
        return WordProcessProbe(WordProbeStatus.UNAVAILABLE)
    suffix = "/Contents/MacOS/Microsoft Word"
    matches = [
        WordProcessIdentity(int(p[0]), " ".join(p[1:6]))
        for line in res.stdout.splitlines()
        if len(p := line.strip().split(None, 6)) == 7
        and p[0].isdigit()
        and (p[6].strip().endswith(suffix) or p[6].strip() == "Microsoft Word")
    ]
    if not matches:
        return WordProcessProbe(WordProbeStatus.NOT_RUNNING)
    return (
        WordProcessProbe(WordProbeStatus.RUNNING, matches[0])
        if len(matches) == 1
        else WordProcessProbe(WordProbeStatus.UNAVAILABLE)
    )


def default_word_identity() -> WordProcessIdentity | None:
    """Return the unique running Word process `(pid, lstart)`, or None."""
    probe = default_word_process_probe()
    return probe.identity if probe.status is WordProbeStatus.RUNNING else None


@dataclass(frozen=True, slots=True)
class MacWordDeps:
    """Injectable OS collaborators for `MacAppleScriptWordHost` and orphan cleanup."""

    runner: Callable[[str, Sequence[str], float], str] = default_osascript_runner
    osascript_finder: Callable[[], str | None] = default_osascript_finder
    word_finder: Callable[[], Path | None] = find_word_app
    pid_alive: Callable[[int], bool] = default_pid_alive
    word_identity_probe: Callable[[], WordProcessProbe] = default_word_process_probe


@contextlib.contextmanager
def word_process_lock(lock_file: Path | None = None) -> Iterator[None]:
    """Serialize all macOS Word AppleScript operations via `fcntl.flock`."""
    target = DEFAULT_WORD_LOCK_FILE if lock_file is None else lock_file
    target.parent.mkdir(parents=True, exist_ok=True)
    with target.open("a+", encoding="utf-8") as handle:
        if _fcntl_mod is not None:
            _fcntl_mod.flock(handle.fileno(), _fcntl_mod.LOCK_EX)
        try:
            yield
        finally:
            if _fcntl_mod is not None:
                with contextlib.suppress(OSError):
                    _fcntl_mod.flock(handle.fileno(), _fcntl_mod.LOCK_UN)


@dataclass(frozen=True, slots=True)
class _OleMeta:
    major_ver: int
    sector_size: int
    mini_size: int
    first_dir: int
    mini_cutoff: int
    fat_sectors: tuple[int, ...]
    file_size: int


def _ole_seek_read(handle: BinaryIO, offset: int, size: int, file_size: int) -> bytes:
    if offset < 0 or size <= 0 or offset + size > file_size:
        return b""
    handle.seek(offset)
    data = handle.read(size)
    return data if len(data) == size else b""


def _ole_fat_sectors(
    handle: BinaryIO, hdr: bytes, sec_size: int, file_size: int
) -> tuple[int, ...]:
    fat = [s for s in struct.unpack_from("<109I", hdr, 76) if s <= _OLE_MAX_REG_SECTOR]
    next_d, num_d = struct.unpack_from("<II", hdr, 68)
    seen: set[int] = set()
    steps = min(num_d, 1024)
    while next_d <= _OLE_MAX_REG_SECTOR and steps > 0 and next_d not in seen:
        seen.add(next_d)
        raw = _ole_seek_read(handle, (next_d + 1) * sec_size, sec_size, file_size)
        if not raw:
            break
        vals = struct.unpack(f"<{sec_size // 4}I", raw)
        fat.extend(s for s in vals[:-1] if s <= _OLE_MAX_REG_SECTOR)
        next_d, steps = vals[-1], steps - 1
    return tuple(fat)


def _ole_open(handle: BinaryIO) -> _OleMeta | None:
    handle.seek(0, os.SEEK_END)
    file_size = handle.tell()
    hdr = _ole_seek_read(handle, 0, 512, file_size)
    if not hdr or hdr[:8] != _OLE_MAGIC:
        return None
    major_ver, sec_shift, mini_shift = struct.unpack_from("<HHH", hdr, 28)
    if sec_shift not in (9, 12):
        return None
    sec_size = 1 << sec_shift
    mini_size = (1 << mini_shift) if 4 <= mini_shift <= sec_shift else 0
    first_dir, mini_cutoff = struct.unpack_from("<I4xI", hdr, 48)
    fat = _ole_fat_sectors(handle, hdr, sec_size, file_size)
    return _OleMeta(
        major_ver, sec_size, mini_size, first_dir, mini_cutoff, fat, file_size
    )


def _ole_next_sector(handle: BinaryIO, ole: _OleMeta, sec_id: int) -> int | None:
    fat_idx, slot = divmod(sec_id, ole.sector_size // 4)
    if fat_idx >= len(ole.fat_sectors):
        return None
    raw = _ole_seek_read(
        handle,
        (ole.fat_sectors[fat_idx] + 1) * ole.sector_size + slot * 4,
        4,
        ole.file_size,
    )
    return struct.unpack("<I", raw)[0] if raw else None


def _ole_walk_fat(handle: BinaryIO, ole: _OleMeta, start: int, hops: int) -> int | None:
    cur: int | None = start
    seen: set[int] = set()
    for _ in range(hops):
        if cur is None or cur > _OLE_MAX_REG_SECTOR or cur in seen:
            return None
        seen.add(cur)
        cur = _ole_next_sector(handle, ole, cur)
    return cur if cur is not None and cur <= _OLE_MAX_REG_SECTOR else None


def _ole_read_fib12(
    handle: BinaryIO,
    ole: _OleMeta,
    word_doc: tuple[int, int],
    root: tuple[int, int] | None,
) -> bytes:
    start_sec, size = word_doc
    if size < 12 or start_sec > _OLE_MAX_REG_SECTOR:
        return b""
    if size >= ole.mini_cutoff:
        return _ole_seek_read(
            handle, (start_sec + 1) * ole.sector_size, 12, ole.file_size
        )
    if root is None or ole.mini_size < 16 or start_sec * ole.mini_size + 12 > root[1]:
        return b""
    hops, in_sec = divmod(start_sec * ole.mini_size, ole.sector_size)
    sec_id = _ole_walk_fat(handle, ole, root[0], hops)
    if sec_id is None:
        return b""
    return _ole_seek_read(
        handle, (sec_id + 1) * ole.sector_size + in_sec, 12, ole.file_size
    )


def _ole_scan_sector_entries(
    sector: bytes, size_fmt: str
) -> tuple[bool, tuple[int, int] | None, tuple[int, int] | None]:
    root_entry: tuple[int, int] | None = None
    word_doc: tuple[int, int] | None = None
    for pos in range(0, len(sector) - 127, 128):
        entry = sector[pos : pos + 128]
        obj_type, name_len = entry[66], struct.unpack_from("<H", entry, 64)[0]
        if obj_type not in (2, 5) or not (2 <= name_len <= 64 and name_len % 2 == 0):
            continue
        meta = (
            struct.unpack_from("<I", entry, 116)[0],
            struct.unpack_from(size_fmt, entry, 120)[0],
        )
        if obj_type == 5:
            root_entry = root_entry or meta
            continue
        name = entry[: name_len - 2].decode("utf-16-le", "ignore")
        if name in _OLE_ENCRYPTED_STREAMS:
            return True, root_entry, word_doc
        if name == "WordDocument":
            word_doc = word_doc or meta
    return False, root_entry, word_doc


def _ole_scan_streams(
    handle: BinaryIO, ole: _OleMeta
) -> tuple[bool, tuple[int, int] | None, tuple[int, int] | None]:
    sec_id: int | None = ole.first_dir
    seen: set[int] = set()
    root_entry: tuple[int, int] | None = None
    word_doc: tuple[int, int] | None = None
    size_fmt = "<Q" if ole.major_ver >= 4 else "<I"
    while (
        sec_id is not None
        and sec_id <= _OLE_MAX_REG_SECTOR
        and sec_id not in seen
        and len(seen) < 4096
    ):
        seen.add(sec_id)
        off = (sec_id + 1) * ole.sector_size
        sector = _ole_seek_read(handle, off, ole.sector_size, ole.file_size)
        if not sector:
            break
        has_enc, found_root, found_doc = _ole_scan_sector_entries(sector, size_fmt)
        if has_enc:
            return True, root_entry, word_doc
        root_entry, word_doc = root_entry or found_root, word_doc or found_doc
        sec_id = _ole_next_sector(handle, ole, sec_id)
    return False, root_entry, word_doc


def is_word_encrypted(src: Path) -> bool:
    """Detect password-encrypted OLE `.docx` (`EncryptionInfo`) and `.doc` (FIB `fEncrypted`)."""
    try:
        with src.open("rb") as handle:
            ole = _ole_open(handle)
            if ole is None:
                return False
            has_enc, root_entry, word_doc = _ole_scan_streams(handle, ole)
            if has_enc or word_doc is None:
                return has_enc
            fib12 = _ole_read_fib12(handle, ole, word_doc, root_entry)
            return len(fib12) == 12 and bool(
                struct.unpack_from("<H", fib12, 10)[0] & 0x0100
            )
    except OSError:
        return False


def ensure_not_encrypted(src: Path) -> None:
    """Raise `ConversionError` immediately when `src` is password-protected."""
    if is_word_encrypted(src):
        raise ConversionError(
            "该 Word 文档已设置打开密码或加密保护，请先解除密码后再转换。"
        )


def _validate_docx_xml(doc_bytes: bytes, *, require_page1_bookmark: bool) -> None:
    try:
        root = ET.fromstring(doc_bytes)
    except ET.ParseError as exc:
        raise ConversionError(f"Word 生成的 .docx 探测文件 XML 无效：{exc}") from exc
    ns = _DOCX_ROOT_NS.get(root.tag)
    if ns is None or root.find(f"{{{ns}}}body") is None:
        raise ConversionError("Word 生成的 .docx 探测文件缺少合法文档结构。")
    p1_bms = [
        e
        for e in root.iter(f"{{{ns}}}bookmarkStart")
        if e.get(f"{{{ns}}}name") == _PAGE1_BOOKMARK
    ]
    if any(not e.get(f"{{{ns}}}id", "").strip() for e in p1_bms):
        raise ConversionError("Word 生成的 .docx 探测文件首页书签无效。")
    if require_page1_bookmark and not p1_bms:
        raise ConversionError("Word 生成的 .docx 探测文件缺少首页书签。")


def validate_docx_probe(path: Path, *, require_page1_bookmark: bool = False) -> None:
    """Validate `.docx` probe: reject duplicate ZIP entries and verify `word/document.xml`."""
    if path.is_symlink() or not path.is_file() or path.stat().st_size == 0:
        raise ConversionError("Word 未生成有效的 .docx 探测文件。")
    try:
        with ooxml.open_bounded_zip(path, reject_duplicates=True) as archive:
            doc_bytes = ooxml.read_bounded_member(archive, "word/document.xml")
    except (ooxml.ZipGuardError, OSError, zipfile.BadZipFile) as exc:
        raise ConversionError(f"Word 生成的 .docx 探测文件无效：{exc}") from exc
    if not doc_bytes:
        raise ConversionError("Word 生成的 .docx 探测文件缺少正文内容。")
    _validate_docx_xml(doc_bytes, require_page1_bookmark=require_page1_bookmark)


def write_owner_record(workdir: Path, record: OwnerRecord) -> None:
    """Atomically write `owner.json` inside `workdir` via temp sibling + `os.replace`."""
    tmp_path = workdir / f".owner.{os.getpid()}.{secrets.token_hex(4)}.tmp"
    try:
        tmp_path.write_text(
            json.dumps(asdict(record), ensure_ascii=False), encoding="utf-8"
        )
        os.replace(tmp_path, workdir / "owner.json")
    except OSError:
        with contextlib.suppress(OSError):
            tmp_path.unlink(missing_ok=True)
        raise


def _as_optional_int(value: object) -> int | None:
    return value if isinstance(value, int) and not isinstance(value, bool) else None


def _canonical_sandbox_child(resolved_dir: Path, raw: object) -> str | None:
    if not isinstance(raw, str) or not raw.strip() or "\n" in raw or "\r" in raw:
        return None
    cand = Path(raw)
    if cand.is_symlink() or cand.name in ("", ".", ".."):
        return None
    with contextlib.suppress(OSError):
        if cand.parent.resolve() == resolved_dir:
            return str(resolved_dir / cand.name)
    return None


def _validate_sandbox_paths(workdir: Path, raw_paths: object) -> tuple[str, ...] | None:
    if raw_paths is None:
        return ()
    if not isinstance(raw_paths, list):
        return None
    resolved_dir = workdir.resolve()
    out: list[str] = []
    for item in raw_paths:
        canonical = _canonical_sandbox_child(resolved_dir, item)
        if canonical is None:
            return None
        if canonical not in out:
            out.append(canonical)
    return tuple(out)


def _load_valid_owner_dict(workdir: Path) -> dict[str, object] | None:
    suffix = workdir.name.removeprefix(WORK_PREFIX)
    if workdir.is_symlink() or not workdir.is_dir() or suffix in ("", workdir.name):
        return None
    try:
        raw: object = json.loads((workdir / "owner.json").read_text(encoding="utf-8"))
    except (OSError, ValueError):
        return None
    return raw if isinstance(raw, dict) else None


def read_owner_record(workdir: Path) -> OwnerRecord | None:
    """Parse and validate `owner.json` from `workdir`; reject mismatched token or paths."""
    raw = _load_valid_owner_dict(workdir)
    if raw is None:
        return None
    pid, token = _as_optional_int(raw.get("pid")), raw.get("token")
    paths = _validate_sandbox_paths(workdir, raw.get("paths"))
    if (
        pid is None
        or not isinstance(token, str)
        or token.strip() != workdir.name
        or paths is None
    ):
        return None
    return OwnerRecord(
        pid=pid,
        word_pid=_as_optional_int(raw.get("word_pid")),
        word_lstart=str(raw.get("word_lstart") or "").strip(),
        started=bool(raw.get("started")),
        token=workdir.name,
        paths=paths,
        saved_security=normalize_security(str(raw.get("saved_security") or "unknown")),
        saved_alerts=normalize_alerts(str(raw.get("saved_alerts") or "unknown")),
        abandoned=bool(raw.get("abandoned", False)),
    )


class _OrphanOutcome(enum.Enum):
    SKIPPED = "skipped"
    CLEANED = "cleaned"
    UNRESOLVED = "unresolved"


def _maybe_quit_verified_word(
    expected: WordProcessIdentity, deps: MacWordDeps, on_log: LogCallback
) -> None:
    fresh = deps.word_identity_probe()
    if fresh.status is not WordProbeStatus.RUNNING or fresh.identity != expected:
        return
    try:
        deps.runner(QUIT_IF_EMPTY_SCRIPT, (), CLEANUP_TIMEOUT_S)
    except (OSError, RuntimeError) as exc:
        on_log(f"[warn] 退出空 Microsoft Word 进程失败：{exc}")


def _rmtree(path: Path) -> None:
    with contextlib.suppress(OSError):
        shutil.rmtree(path)


def _cleanup_running_orphan(
    workdir: Path,
    record: OwnerRecord,
    cur_ident: WordProcessIdentity,
    deps: MacWordDeps,
    on_log: LogCallback,
) -> _OrphanOutcome:
    if record.word_pid is None or not record.word_lstart:
        on_log("[warn] Word 遗留记录缺少进程身份，已保留现场未触碰当前 Word。")
        return _OrphanOutcome.UNRESOLVED
    if cur_ident != WordProcessIdentity(record.word_pid, record.word_lstart):
        _rmtree(workdir)
        return _OrphanOutcome.CLEANED
    if "unknown" in (record.saved_security, record.saved_alerts):
        on_log("[warn] Word 遗留记录缺少原始设置，已保留现场未覆盖当前设置。")
        return _OrphanOutcome.UNRESOLVED
    args = ["\n".join(record.paths), record.saved_security, record.saved_alerts]
    try:
        reply = deps.runner(ORPHAN_CLEANUP_SCRIPT, args, CLEANUP_TIMEOUT_S)
    except (OSError, RuntimeError) as exc:
        on_log(f"[warn] 清理 Word 遗留文档失败，已保留现场以便下次重试：{exc}")
        return _OrphanOutcome.UNRESOLVED
    if reply.startswith("cleaned|unreadable="):
        on_log(f"[warn] 已跳过 {reply.partition('=')[2]} 份路径不可读的 Word 文档。")
    if record.started:
        _maybe_quit_verified_word(cur_ident, deps, on_log)
    _rmtree(workdir)
    return _OrphanOutcome.CLEANED


def _cleanup_single_orphan(
    workdir: Path, deps: MacWordDeps, on_log: LogCallback
) -> _OrphanOutcome:
    record = read_owner_record(workdir)
    if record is None or (not record.abandoned and deps.pid_alive(record.pid)):
        return _OrphanOutcome.SKIPPED
    probe = deps.word_identity_probe()
    if probe.status is WordProbeStatus.NOT_RUNNING:
        _rmtree(workdir)
        return _OrphanOutcome.CLEANED
    if probe.status is WordProbeStatus.UNAVAILABLE or probe.identity is None:
        on_log("[warn] 无法唯一确认 Microsoft Word 进程身份，已保留遗留记录以便重试。")
        return _OrphanOutcome.UNRESOLVED
    if probe.status is WordProbeStatus.RUNNING:
        return _cleanup_running_orphan(workdir, record, probe.identity, deps, on_log)
    assert_never(probe.status)


def _recover_orphans(
    resolved_tmp: Path, deps: MacWordDeps, on_log: LogCallback
) -> tuple[int, int]:
    if not resolved_tmp.is_dir():
        return 0, 0
    sp = f"{WORK_PREFIX}session-"
    out: list[_OrphanOutcome] = []
    with contextlib.suppress(OSError):
        paths = list(resolved_tmp.glob(WORK_PREFIX + "*"))
        paths.sort(key=lambda p: (not p.name.startswith(sp), p.name))
        out = [_cleanup_single_orphan(p, deps, on_log) for p in paths]
    return (out.count(_OrphanOutcome.CLEANED), out.count(_OrphanOutcome.UNRESOLVED))


def recover_word_orphans_strict(
    container_tmp: Path, deps: MacWordDeps, on_log: LogCallback
) -> int:
    """Recover orphans under an already-held lock; raise `ConversionError` if any remain unresolved."""
    cleaned, unresolved = _recover_orphans(container_tmp, deps, on_log)
    if unresolved > 0:
        raise ConversionError(
            "存在未能恢复的 Microsoft Word 遗留会话，为避免污染 Word 设置已中止本次操作，请检查或关闭 Word 后重试。"
        )
    return cleaned


def cleanup_word_orphans(
    *,
    container_tmp: Path | None = None,
    lock_file: Path | None = None,
    deps: MacWordDeps | None = None,
    on_log: LogCallback = _noop_log,
    locked: bool = False,
) -> int:
    """Recover dead-worker or abandoned Word sandboxes with strict PID+lstart gating."""
    tmp = container_tmp or DEFAULT_WORD_CONTAINER_TMP
    with contextlib.nullcontext() if locked else word_process_lock(lock_file):
        return _recover_orphans(tmp, deps or MacWordDeps(), on_log)[0]
