"""PE import verification, MSVC CRT bundling, Win32 RT_VERSION editing, and path-leak scanning."""

from __future__ import annotations

import ctypes
import os
import re
import shutil
import struct
import sys
import zipfile
from dataclasses import dataclass
from pathlib import Path

from packaging.build_meta import APP_DISPLAY_NAME, BuildMetadata

CRT_REQUIRED: frozenset[str] = frozenset(
    {"msvcp140.dll", "vcruntime140.dll", "vcruntime140_1.dll", "concrt140.dll"}
)
CRT_PATTERN = re.compile(r"(?:msvcp|vcruntime|concrt|vcomp)\d.*\.dll", re.IGNORECASE)


@dataclass(frozen=True, slots=True)
class _PeSection:
    rva: int
    span: int
    raw_offset: int
    raw_size: int


@dataclass(frozen=True, slots=True)
class _PeLayout:
    image_base: int
    directories_offset: int
    directory_count: int
    sections: tuple[_PeSection, ...]


def emit(message: str) -> None:
    """Write a progress line to stdout without using banned `print` calls."""
    sys.stdout.write(f"{message}\n")
    sys.stdout.flush()


def find_crt_directory(explicit: Path | None = None) -> Path:
    """Locate the x64 MSVC redistributable CRT directory containing required DLLs."""
    candidates: list[Path] = [explicit] if explicit is not None else []
    if explicit is None:
        for env_var in ("ProgramFiles", "ProgramFiles(x86)"):
            base = os.environ.get(env_var)
            if not base:
                continue
            vs_root = Path(base) / "Microsoft Visual Studio"
            candidates.extend(
                sorted(
                    vs_root.glob("*/*/VC/Redist/MSVC/*/x64/Microsoft.VC*.CRT"),
                    reverse=True,
                )
            )
    for candidate in candidates:
        resolved = candidate.expanduser().resolve()
        if not resolved.is_dir():
            continue
        names = {item.name.lower() for item in resolved.glob("*.dll")}
        if CRT_REQUIRED.issubset(names):
            return resolved
    raise ValueError(
        "Missing x64 MSVC redistributable DLLs; pass --crt-dir <Microsoft.VC143.CRT>"
    )


def copy_crt_dlls(source_dir: Path, python_root: Path) -> None:
    """Copy verified x64 MSVC CRT DLLs next to `python.exe`."""
    for path in sorted(source_dir.iterdir()):
        if not path.is_file() or not CRT_PATTERN.fullmatch(path.name):
            continue
        pe_imports(path)
        data = path.read_bytes()
        pe_offset = int(struct.unpack_from("<I", data, 0x3C)[0])
        machine = int(struct.unpack_from("<H", data, pe_offset + 4)[0])
        if machine != 0x8664:
            raise ValueError(f"MSVC runtime DLL must be x64: {path}")
        shutil.copy2(path, python_root / path.name.lower())


def _parse_pe_layout(data: bytes) -> _PeLayout:
    if data[:2] != b"MZ":
        raise ValueError("missing DOS header")
    pe = int(struct.unpack_from("<I", data, 0x3C)[0])
    if data[pe : pe + 4] != b"PE\0\0":
        raise ValueError("missing PE header")
    _, section_count = struct.unpack_from("<HH", data, pe + 4)
    optional_size = int(struct.unpack_from("<H", data, pe + 20)[0])
    optional = pe + 24
    magic = int(struct.unpack_from("<H", data, optional)[0])
    if magic == 0x20B:
        image_base = int(struct.unpack_from("<Q", data, optional + 24)[0])
        directories = optional + 112
    elif magic == 0x10B:
        image_base = int(struct.unpack_from("<I", data, optional + 28)[0])
        directories = optional + 96
    else:
        raise ValueError("unrecognized optional header magic")
    dir_count = int(struct.unpack_from("<I", data, directories - 4)[0])
    sections = _parse_sections(data, optional + optional_size, int(section_count))
    return _PeLayout(image_base, directories, dir_count, sections)


def _parse_sections(
    data: bytes, table_offset: int, section_count: int
) -> tuple[_PeSection, ...]:
    sections: list[_PeSection] = []
    for index in range(section_count):
        entry = table_offset + index * 40
        vsize, rva, raw_size, raw_offset = struct.unpack_from("<IIII", data, entry + 8)
        sections.append(
            _PeSection(
                int(rva), max(int(vsize), int(raw_size)), int(raw_offset), int(raw_size)
            )
        )
    return tuple(sections)


def _rva_to_offset(sections: tuple[_PeSection, ...], rva: int) -> int:
    for sec in sections:
        if sec.rva <= rva < sec.rva + sec.span:
            if rva - sec.rva >= sec.raw_size:
                raise ValueError("import RVA points outside raw section data")
            return sec.raw_offset + (rva - sec.rva)
    raise ValueError("import RVA points outside PE sections")


def _read_import_table(
    data: bytes, layout: _PeLayout, directory_index: int, entry_width: int
) -> set[str]:
    if directory_index >= layout.directory_count:
        return set()
    rva, size = struct.unpack_from(
        "<II", data, layout.directories_offset + directory_index * 8
    )
    if not rva:
        return set()
    if int(size) < entry_width:
        raise ValueError("truncated import directory")
    offset = _rva_to_offset(layout.sections, int(rva))
    limit = min(len(data), offset + int(size))
    fmt = "<" + "I" * (entry_width // 4)
    imports: set[str] = set()
    while offset + entry_width <= limit:
        fields = struct.unpack_from(fmt, data, offset)
        if not any(fields):
            return imports
        name_rva = int(fields[3] if directory_index == 1 else fields[1])
        if directory_index == 13 and not (int(fields[0]) & 1):
            name_rva -= layout.image_base
        name_off = _rva_to_offset(layout.sections, name_rva)
        end = data.index(b"\0", name_off)
        imports.add(data[name_off:end].decode("ascii").lower())
        offset += entry_width
    raise ValueError("unterminated import directory")


def pe_imports(path: Path) -> set[str]:
    """Return lowercase imported DLL names from both normal and delay-load PE tables."""
    data = path.read_bytes()
    try:
        layout = _parse_pe_layout(data)
        found = _read_import_table(data, layout, 1, 20)
        found |= _read_import_table(data, layout, 13, 32)
        return found
    except (IndexError, struct.error, UnicodeError, ValueError) as exc:
        raise ValueError(f"Cannot inspect PE imports for {path}: {exc}") from exc


def _find_unresolved_crt(binary: Path, available: set[str]) -> set[str]:
    needed = {name for name in pe_imports(binary) if CRT_PATTERN.fullmatch(name)}
    return needed - available


def verify_launcher_crt(launcher: Path) -> None:
    """Confirm the standalone Rust launcher EXE has zero unresolved MSVC CRT imports."""
    unresolved = _find_unresolved_crt(launcher, set())
    if unresolved:
        raise ValueError(
            f"Unresolved MSVC startup imports in {launcher}: {', '.join(sorted(unresolved))}"
        )
    emit(f"Launcher PE import table verified: {launcher.name}")


def verify_bundled_crt(payload: Path) -> None:
    """Confirm every `.exe`/`.dll`/`.pyd` inside `payload` has its MSVC CRT imports satisfied."""
    python_root = payload / "python"
    available = {p.name.lower() for p in python_root.iterdir() if p.is_file()}
    missing = CRT_REQUIRED - available
    if missing:
        raise ValueError(
            "Missing bundled MSVC runtime DLLs: " + ", ".join(sorted(missing))
        )
    site = python_root / "Lib" / "site-packages"
    available |= {p.name.lower() for p in site.glob("*.libs/*.dll")}
    binaries = [
        p
        for p in payload.rglob("*")
        if p.is_file() and p.suffix.lower() in {".exe", ".dll", ".pyd"}
    ]
    for binary in binaries:
        unresolved = _find_unresolved_crt(binary, available)
        if unresolved:
            raise ValueError(
                f"Unresolved MSVC imports in {binary}: {', '.join(sorted(unresolved))}"
            )
    emit(f"PE import tables verified: {len(binaries)} binaries.")


def _ver_block(
    key: str,
    value: bytes = b"",
    children: tuple[bytes, ...] = (),
    *,
    is_text: bool = False,
) -> bytes:
    val_len = len(value) // 2 if is_text else len(value)
    buf = bytearray(struct.pack("<HHH", 0, val_len, int(is_text)))
    buf.extend((key + "\0").encode("utf-16le"))
    buf.extend(b"\0" * (-len(buf) % 4))
    buf.extend(value)
    for child in children:
        buf.extend(b"\0" * (-len(buf) % 4))
        buf.extend(child)
    struct.pack_into("<H", buf, 0, len(buf))
    return bytes(buf)


def _string_table_block(lang_id: int, desc: str, meta: BuildMetadata) -> bytes:
    numeric = ".".join(str(part) for part in meta.version_quad)
    entries = {
        "ProductName": APP_DISPLAY_NAME,
        "FileDescription": desc,
        "FileVersion": numeric,
        "ProductVersion": meta.version,
        "OriginalFilename": f"{meta.stem}.exe",
        "CompanyName": "",
    }
    rows = tuple(
        _ver_block(k, (v + "\0").encode("utf-16le"), is_text=True)
        for k, v in entries.items()
    )
    return _ver_block(f"{lang_id:04x}04b0", children=rows, is_text=True)


def build_version_info_blob(meta: BuildMetadata) -> bytes:
    """Build a bilingual `VS_VERSION_INFO` binary blob using `meta.version_quad`."""
    quad = meta.version_quad
    tables = (
        _string_table_block(0x0409, "Report to WeChat (--help for CLI options)", meta),
        _string_table_block(0x0804, f"{APP_DISPLAY_NAME}（命令行请运行 --help）", meta),
    )
    high = (quad[0] << 16) | quad[1]
    low = (quad[2] << 16) | quad[3]
    flags = 0x2 if "beta" in meta.version.lower() else 0
    fixed = struct.pack(
        "<13I",
        0xFEEF04BD,
        0x10000,
        high,
        low,
        high,
        low,
        0x3F,
        flags,
        0x40004,
        1,
        0,
        0,
        0,
    )
    translation = _ver_block(
        "Translation", struct.pack("<4H", 0x0409, 1200, 0x0804, 1200), is_text=False
    )
    return _ver_block(
        "VS_VERSION_INFO",
        fixed,
        (
            _ver_block("StringFileInfo", children=tables, is_text=True),
            _ver_block("VarFileInfo", children=(translation,), is_text=True),
        ),
    )


def _ctypes_attr(name: str) -> object:
    return getattr(ctypes, name, None)


def _load_kernel32() -> ctypes.CDLL:
    if os.name != "nt":
        raise RuntimeError("Win32 RT_VERSION editing requires Windows.")
    windll_ctor = _ctypes_attr("WinDLL")
    if not callable(windll_ctor):
        raise RuntimeError("ctypes.WinDLL is unavailable on this platform.")
    loaded = windll_ctor("kernel32", use_last_error=True)
    if not isinstance(loaded, ctypes.CDLL):
        raise RuntimeError("Unexpected kernel32 handle type.")
    return loaded


def _raise_last_win_error() -> None:
    get_last = _ctypes_attr("get_last_error")
    err_code = int(get_last()) if callable(get_last) else 0
    err_ctor = _ctypes_attr("WinError")
    if callable(err_ctor):
        exc = err_ctor(err_code)
        if isinstance(exc, BaseException):
            raise exc
    raise OSError(f"Win32 resource update error: {err_code}")


def _enumerate_version_resources(
    kernel: ctypes.CDLL, target: Path
) -> list[tuple[int, int]]:
    winfunc = _ctypes_attr("WINFUNCTYPE")
    if not callable(winfunc):
        raise RuntimeError("ctypes.WINFUNCTYPE is unavailable on this platform.")
    c_void_p, c_uint16, c_int = ctypes.c_void_p, ctypes.c_ushort, ctypes.c_int
    load_lib = kernel["LoadLibraryExW"]
    load_lib.argtypes = [ctypes.c_wchar_p, c_void_p, ctypes.c_uint32]
    load_lib.restype = c_void_p
    free_lib = kernel["FreeLibrary"]
    free_lib.argtypes = [c_void_p]
    name_cb_t = winfunc(c_int, c_void_p, c_void_p, c_void_p, c_void_p)
    lang_cb_t = winfunc(c_int, c_void_p, c_void_p, c_void_p, c_uint16, c_void_p)
    enum_names = kernel["EnumResourceNamesW"]
    enum_names.argtypes = [c_void_p, c_void_p, name_cb_t, c_void_p]
    enum_langs = kernel["EnumResourceLanguagesW"]
    enum_langs.argtypes = [c_void_p, c_void_p, c_void_p, lang_cb_t, c_void_p]

    module = load_lib(str(target), None, 0x2)
    if not module:
        _raise_last_win_error()
    found: list[tuple[int, int]] = []
    names: list[int] = []

    def _on_name(_m: object, _t: object, n: int, _p: object) -> int:
        names.append(int(n))
        return 1

    def _on_lang(_m: object, _t: object, n: int, lang: int, _p: object) -> int:
        found.append((int(n), int(lang)))
        return 1

    try:
        enum_names(module, 16, name_cb_t(_on_name), None)
        for res_id in names:
            if res_id >> 16:
                raise RuntimeError("Unexpected string-named RT_VERSION resource.")
            enum_langs(module, 16, res_id, lang_cb_t(_on_lang), None)
    finally:
        free_lib(module)
    return found


def replace_version_resource(target: Path, meta: BuildMetadata) -> None:
    """Strip all default `tauri-build` `RT_VERSION` entries and write unified `VS_VERSION_INFO`."""
    kernel = _load_kernel32()
    existing = _enumerate_version_resources(kernel, target)
    begin = kernel["BeginUpdateResourceW"]
    begin.argtypes = [ctypes.c_wchar_p, ctypes.c_int]
    begin.restype = ctypes.c_void_p
    update = kernel["UpdateResourceW"]
    update.argtypes = [
        ctypes.c_void_p,
        ctypes.c_void_p,
        ctypes.c_void_p,
        ctypes.c_ushort,
        ctypes.c_void_p,
        ctypes.c_ulong,
    ]
    update.restype = ctypes.c_int
    end = kernel["EndUpdateResourceW"]
    end.argtypes = [ctypes.c_void_p, ctypes.c_int]
    end.restype = ctypes.c_int

    blob = build_version_info_blob(meta)
    handle = begin(str(target), 0)
    if not handle:
        _raise_last_win_error()
    try:
        for res_id, lang in existing:
            if not update(handle, 16, res_id, lang, None, 0):
                _raise_last_win_error()
        buf = ctypes.create_string_buffer(blob)
        if not update(handle, 16, 1, 0, buf, len(blob)):
            _raise_last_win_error()
    except BaseException:
        end(handle, 1)
        raise
    if not end(handle, 0):
        _raise_last_win_error()


def scan_personal_paths(root: Path, project_root: Path) -> None:
    """Fail build if build-host paths or usernames leak into payload files or archives."""
    home = str(Path.home().resolve())
    user = Path.home().name
    terms = {home, str(project_root.resolve())}
    if len(user) >= 4:
        terms.add(f"\\Users\\{user}\\")
        terms.add(f"/Users/{user}/")
    needles = [
        (f"{term} ({enc})", term.encode(enc))
        for term in sorted(terms)
        for enc in ("utf-8", "utf-16-le", "utf-16-be")
    ]
    leaks: list[str] = []
    if root.is_file():
        _check_file_for_leaks(root, root.parent, needles, leaks)
    else:
        for path in sorted(root.rglob("*")):
            if not path.is_file():
                continue
            _check_file_for_leaks(path, root, needles, leaks)
            if len(leaks) >= 10:
                break
    if leaks:
        raise RuntimeError("Personal path leak detected:\n" + "\n".join(leaks))
    emit(f"Personal path scan passed: {root}")


def _first_needle_match(data: bytes, needles: list[tuple[str, bytes]]) -> str | None:
    for label, needle in needles:
        if needle in data:
            return label
    return None


def _check_archive_for_leaks(
    path: Path, rel: str, needles: list[tuple[str, bytes]], leaks: list[str]
) -> None:
    with zipfile.ZipFile(path) as archive:
        for member in archive.namelist():
            hit = _first_needle_match(archive.read(member), needles)
            if hit is not None:
                leaks.append(f"  {rel}!{member}: matched {hit}")
                return


def _check_file_for_leaks(
    path: Path,
    root: Path,
    needles: list[tuple[str, bytes]],
    leaks: list[str],
) -> None:
    rel = path.relative_to(root).as_posix()
    hit = _first_needle_match(path.read_bytes(), needles)
    if hit is not None:
        leaks.append(f"  {rel}: matched {hit}")
        return
    if path.suffix.lower() in {".zip", ".whl"} and zipfile.is_zipfile(path):
        _check_archive_for_leaks(path, rel, needles, leaks)
