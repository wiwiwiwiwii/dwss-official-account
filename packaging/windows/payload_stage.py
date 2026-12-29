"""Windows Python 3.12 embeddable payload staging, manifest hashing, and R2WX0001 single-EXE assembly."""

from __future__ import annotations

import hashlib
import json
import os
import re
import shutil
import struct
import subprocess
import sys
import tempfile
import urllib.request
import zipfile
from dataclasses import dataclass
from pathlib import Path
from typing import Callable

from packaging.build_meta import (
    PAYLOAD_FOOTER_FORMAT,
    PAYLOAD_FOOTER_MAGIC,
    PAYLOAD_FOOTER_SIZE,
    BuildMetadata,
    collect_maintenance_files,
)
from packaging.windows.pe_tools import (
    emit,
    replace_version_resource,
    scan_personal_paths,
    verify_bundled_crt,
    verify_launcher_crt,
)

PYTHON_EMBED_VERSION = "3.12.10"
PAYLOAD_FOOTER = struct.Struct(PAYLOAD_FOOTER_FORMAT)
COMMAND_TIMEOUT_S = 3600
SELF_CHECK_TIMEOUT_S = 120

FORBIDDEN_WIN_PACKAGES: frozenset[str] = frozenset(
    {
        "pyinstaller",
        "pywebview",
        "pythonnet",
        "clr-loader",
        "proxy-tools",
        "bottle",
    }
)
APP_RESOURCE_TREES: tuple[str, ...] = ("src/report_to_wechat",)
APP_RESOURCE_FILES: tuple[str, ...] = (
    "src/app.py",
    "src/convert_worker.py",
    "src/requirements.txt",
)
_REQ_NAME_RE = re.compile(r"^\s*([A-Za-z0-9_.-]+)")


@dataclass(frozen=True, slots=True)
class WindowsInputs:
    """Resolved local inputs for offline Windows payload assembly."""

    python_zip: Path
    wheelhouse: Path
    crt_dir: Path | None


def load_windows_requirements(requirements_path: Path) -> list[str]:
    """Read runtime dependencies from `src/requirements.txt`, excluding legacy GUI/PyInstaller packages."""
    specs: list[str] = []
    for raw_line in requirements_path.read_text(encoding="utf-8").splitlines():
        line = raw_line.split("#", 1)[0].strip()
        if not line or line.startswith("-"):
            continue
        match = _REQ_NAME_RE.match(line)
        if match is None:
            continue
        normalized = match.group(1).lower().replace("_", "-")
        if normalized in FORBIDDEN_WIN_PACKAGES:
            continue
        specs.append(line)
    if not specs:
        raise RuntimeError(
            f"No Windows runtime requirements found in {requirements_path}"
        )
    return specs


def execute_cmd(
    command: list[str],
    *,
    timeout_s: int = COMMAND_TIMEOUT_S,
    env: dict[str, str] | None = None,
    cwd: Path | None = None,
) -> subprocess.CompletedProcess[str]:
    """Run a build command with explicit timeout and raise on non-zero exit."""
    emit("Running: " + " ".join(command))
    completed = subprocess.run(
        command,
        check=False,
        timeout=timeout_s,
        env=env,
        cwd=cwd,
        text=True,
        encoding="utf-8",
    )
    if completed.returncode != 0:
        raise RuntimeError(f"Command exited with {completed.returncode}: {command[0]}")
    return completed


def prepare_inputs(inputs: WindowsInputs, requirements: list[str]) -> None:
    """Download Python 3.12 embeddable amd64 ZIP and binary wheels into the local staging cache."""
    if not inputs.python_zip.is_file():
        url = (
            f"https://www.python.org/ftp/python/{PYTHON_EMBED_VERSION}/"
            f"python-{PYTHON_EMBED_VERSION}-embed-amd64.zip"
        )
        inputs.python_zip.parent.mkdir(parents=True, exist_ok=True)
        partial = inputs.python_zip.with_suffix(".zip.partial")
        emit(f"Downloading Python {PYTHON_EMBED_VERSION} embeddable amd64 ZIP...")
        with urllib.request.urlopen(url, timeout=60) as src, partial.open("wb") as dst:
            shutil.copyfileobj(src, dst)
        partial.replace(inputs.python_zip)
    inputs.wheelhouse.mkdir(parents=True, exist_ok=True)
    execute_cmd(
        [
            sys.executable,
            "-m",
            "pip",
            "--isolated",
            "download",
            "--disable-pip-version-check",
            "--only-binary=:all:",
            "--find-links",
            str(inputs.wheelhouse),
            "--dest",
            str(inputs.wheelhouse),
            *requirements,
        ]
    )


def _is_safe_zip_member(member: str) -> bool:
    if ":" in member or "\\" in member:
        return False
    path = Path(member)
    return not path.is_absolute() and ".." not in path.parts


def validate_inputs(inputs: WindowsInputs) -> None:
    """Validate that local embeddable Python ZIP and offline wheelhouse are complete and safe."""
    if not inputs.python_zip.is_file():
        raise ValueError(f"Missing Python embeddable ZIP: {inputs.python_zip}")
    if not inputs.wheelhouse.is_dir() or not any(inputs.wheelhouse.glob("*.whl")):
        raise ValueError(f"Missing local wheelhouse directory: {inputs.wheelhouse}")
    required = {
        "python.exe",
        "pythonw.exe",
        "python312.dll",
        "python312.zip",
        "python312._pth",
    }
    with zipfile.ZipFile(inputs.python_zip) as archive:
        names = set(archive.namelist())
        if not required.issubset(names):
            raise ValueError(
                "Use an official Python 3.12 Windows amd64 embeddable ZIP."
            )
        for member in names:
            if not _is_safe_zip_member(member):
                raise ValueError(f"Unsafe entry in Python embeddable ZIP: {member}")


def copy_application_and_maintenance(project_root: Path, resources_dir: Path) -> None:
    """Copy V4 application code, web/configs/assets, and maintenance archive into `resources/`."""
    app_dir = resources_dir / "app"
    app_dir.mkdir(parents=True, exist_ok=True)
    for rel_tree in APP_RESOURCE_TREES:
        src = project_root / rel_tree
        if not src.is_dir():
            continue
        dest = app_dir / Path(rel_tree).relative_to("src")
        shutil.copytree(
            src,
            dest,
            ignore=shutil.ignore_patterns(
                "__pycache__", "*.pyc", ".ruff_cache", ".DS_Store"
            ),
        )
    for rel_file in APP_RESOURCE_FILES:
        src_file = project_root / rel_file
        if src_file.is_file():
            shutil.copy2(src_file, app_dir / src_file.name)
    maint_dir = resources_dir / "maintenance"
    maint_dir.mkdir(parents=True, exist_ok=True)
    for rel in collect_maintenance_files(project_root):
        src = project_root / rel
        if not src.is_file():
            continue
        dest = maint_dir / rel
        dest.parent.mkdir(parents=True, exist_ok=True)
        shutil.copy2(src, dest)
    (resources_dir / "bundled.json").write_text(
        '{"bundled": true, "platform": "windows-x64"}\n', encoding="utf-8"
    )


def prepare_python_runtime(
    inputs: WindowsInputs, payload_dir: Path, requirements: list[str]
) -> Path:
    """Extract embeddable Python 3.12, install offline wheels, and write `python312._pth`."""
    python_root = payload_dir / "python"
    python_root.mkdir(parents=True, exist_ok=True)
    with zipfile.ZipFile(inputs.python_zip) as archive:
        archive.extractall(python_root)
    python_exe = python_root / "python.exe"
    execute_cmd(
        [
            str(python_exe),
            "-I",
            "-c",
            (
                "import platform, sys; "
                "assert sys.version_info[:2] == (3, 12), sys.version; "
                "assert platform.machine().lower() in ('amd64', 'x86_64')"
            ),
        ],
        timeout_s=SELF_CHECK_TIMEOUT_S,
    )
    site = python_root / "Lib" / "site-packages"
    execute_cmd(
        [
            sys.executable,
            "-m",
            "pip",
            "--isolated",
            "install",
            "--no-index",
            "--disable-pip-version-check",
            "--no-compile",
            "--only-binary=:all:",
            "--find-links",
            str(inputs.wheelhouse),
            "--target",
            str(site),
            *requirements,
        ]
    )
    shutil.rmtree(site / "bin", ignore_errors=True)
    for stray in site.glob("*.whl"):
        stray.unlink()
    (python_root / "python312._pth").write_text(
        "python312.zip\n.\nLib/site-packages\n../resources/app\nimport site\n",
        encoding="utf-8",
    )
    return python_exe


def precompile_and_verify_payload(python_exe: Path, payload_dir: Path) -> None:
    """Precompile `.pyc` with `UNCHECKED_HASH`, verify CRT imports, and run isolated import check."""
    execute_cmd(
        [
            str(python_exe),
            "-B",
            "-E",
            "-s",
            "-m",
            "compileall",
            "--invalidation-mode",
            "unchecked-hash",
            "-q",
            "-s",
            str(payload_dir),
            str(payload_dir / "python" / "Lib" / "site-packages"),
            str(payload_dir / "resources" / "app"),
        ],
        timeout_s=600,
    )
    verify_bundled_crt(payload_dir)
    with tempfile.TemporaryDirectory(
        prefix="r2wx-verify-", dir=payload_dir.parent
    ) as tmp:
        root = Path(tmp)
        env = {
            **os.environ,
            "USERPROFILE": str(root),
            "HOME": str(root),
            "LOCALAPPDATA": str(root / "Local"),
            "APPDATA": str(root / "Roaming"),
            "PYTHONDONTWRITEBYTECODE": "1",
            "PYTHONUTF8": "1",
        }
        code = (
            "import importlib.util, bs4, docx, PIL.Image, pypdfium2, win32com.client, report_to_wechat\n"
            "forbidden = ('PyInstaller', 'webview', 'pythonnet', 'clr')\n"
            "bad = [m for m in forbidden if importlib.util.find_spec(m) is not None]\n"
            "if bad:\n"
            "    raise SystemExit(f'Forbidden packages bundled: {bad}')\n"
        )
        execute_cmd(
            [str(python_exe), "-B", "-E", "-s", "-c", code],
            timeout_s=SELF_CHECK_TIMEOUT_S,
            env=env,
            cwd=root,
        )


def write_bundle_manifest(
    payload_dir: Path, meta: BuildMetadata, requirements: list[str]
) -> Path:
    """Write `resources/bundle-manifest.json` matching `shell/src/payload_io.rs` contract."""
    files: dict[str, dict[str, int | str]] = {}
    for path in sorted(payload_dir.rglob("*")):
        if not path.is_file():
            continue
        rel = path.relative_to(payload_dir).as_posix()
        if rel == "resources/bundle-manifest.json":
            continue
        with path.open("rb") as stream:
            digest = hashlib.file_digest(stream, "sha256").hexdigest()
        files[rel] = {"bytes": path.stat().st_size, "sha256": digest}
    manifest = {
        "name": "ReportToWeChat",
        "version": meta.tag,
        "display_version": meta.version,
        "platform": "windows-x64",
        "python": "3.12",
        "packages": requirements,
        "files": files,
    }
    manifest_path = payload_dir / "resources" / "bundle-manifest.json"
    manifest_path.write_text(
        json.dumps(manifest, ensure_ascii=False, indent=2) + "\n", encoding="utf-8"
    )
    return manifest_path


def _pack_payload_zip(payload_dir: Path, archive_path: Path) -> bytes:
    with zipfile.ZipFile(
        archive_path,
        "w",
        compression=zipfile.ZIP_DEFLATED,
        compresslevel=6,
        allowZip64=True,
    ) as bundle:
        for path in sorted(payload_dir.rglob("*")):
            if path.is_file():
                bundle.write(path, path.relative_to(payload_dir).as_posix())
    with archive_path.open("rb") as stream:
        return hashlib.file_digest(stream, "sha256").digest()


def build_single_file(
    shell_binary: Path,
    payload_dir: Path,
    output_dir: Path,
    meta: BuildMetadata,
    *,
    version_writer: Callable[[Path, BuildMetadata], None] = replace_version_resource,
) -> Path:
    """Combine verified Rust shell + `payload.zip` + 88-byte `R2WX0001` footer into one EXE."""
    target = output_dir / f"{meta.stem}.exe"
    project_root = Path(__file__).resolve().parents[2]
    with tempfile.TemporaryDirectory(prefix="r2wx-exe-", dir=payload_dir.parent) as tmp:
        root = Path(tmp)
        launcher = root / "ReportToWeChat.exe"
        shutil.copyfile(shell_binary, launcher)
        version_writer(launcher, meta)
        verify_launcher_crt(launcher)
        scan_personal_paths(launcher, project_root)
        archive_path = root / "payload.zip"
        archive_digest = _pack_payload_zip(payload_dir, archive_path)
        manifest_bytes = (
            payload_dir / "resources" / "bundle-manifest.json"
        ).read_bytes()
        manifest_digest = hashlib.sha256(manifest_bytes).digest()
        candidate = root / target.name
        shutil.copyfile(launcher, candidate)
        offset = candidate.stat().st_size
        with candidate.open("ab") as dst, archive_path.open("rb") as src:
            shutil.copyfileobj(src, dst)
            dst.write(
                PAYLOAD_FOOTER.pack(
                    PAYLOAD_FOOTER_MAGIC,
                    offset,
                    archive_path.stat().st_size,
                    archive_digest,
                    manifest_digest,
                )
            )
        inspect_single_file(candidate)
        output_dir.mkdir(parents=True, exist_ok=True)
        shutil.copyfile(candidate, target)
        candidate.unlink(missing_ok=True)
    return target


def inspect_single_file(path: Path) -> dict[str, object]:
    """Verify the 88-byte `R2WX0001` footer, archive SHA-256, and every file entry."""
    size = path.stat().st_size
    with path.open("rb") as stream:
        stream.seek(-PAYLOAD_FOOTER_SIZE, os.SEEK_END)
        magic, offset, length, exp_archive, exp_manifest = PAYLOAD_FOOTER.unpack(
            stream.read(PAYLOAD_FOOTER_SIZE)
        )
        if (
            magic != PAYLOAD_FOOTER_MAGIC
            or offset < 2
            or offset + length + PAYLOAD_FOOTER_SIZE != size
        ):
            raise ValueError("Invalid R2WX0001 footer layout.")
        actual_archive = _hash_slice(stream, int(offset), int(length))
        if actual_archive != exp_archive:
            raise ValueError("Single-file payload archive SHA-256 mismatch.")
    return _inspect_zip_manifest(path, exp_manifest)


def _hash_slice(stream: object, offset: int, length: int) -> bytes:
    if not hasattr(stream, "seek") or not hasattr(stream, "read"):
        raise TypeError("Expected binary stream")
    stream.seek(offset)
    digest = hashlib.sha256()
    remaining = length
    while remaining > 0:
        chunk = stream.read(min(1024 * 1024, remaining))
        if not chunk:
            raise ValueError("Truncated single-file payload archive.")
        digest.update(chunk)
        remaining -= len(chunk)
    return digest.digest()


def _sha256_zip_member(archive: zipfile.ZipFile, name: str) -> str:
    digest = hashlib.sha256()
    with archive.open(name) as member:
        while True:
            chunk = member.read(1024 * 1024)
            if not chunk:
                break
            digest.update(chunk)
    return digest.hexdigest()


def _verify_manifest_entries(
    archive: zipfile.ZipFile, files: dict[str, dict[str, object]]
) -> None:
    names = archive.namelist()
    expected_names = set(files) | {"resources/bundle-manifest.json"}
    if len(names) != len({n.casefold() for n in names}) or set(names) != expected_names:
        raise ValueError("Single-file ZIP entries do not match bundle-manifest.json.")
    for name, spec in files.items():
        if archive.getinfo(name).file_size != spec["bytes"]:
            raise ValueError(f"Single-file size mismatch for {name}")
        if _sha256_zip_member(archive, name) != spec["sha256"]:
            raise ValueError(f"Single-file hash mismatch for {name}")


def _inspect_zip_manifest(
    path: Path, expected_manifest_sha: bytes
) -> dict[str, object]:
    with zipfile.ZipFile(path) as archive:
        raw = archive.read("resources/bundle-manifest.json")
        if hashlib.sha256(raw).digest() != expected_manifest_sha:
            raise ValueError("Single-file bundle-manifest.json SHA-256 mismatch.")
        manifest = json.loads(raw)
        if not isinstance(manifest, dict):
            raise ValueError("bundle-manifest.json must be a JSON object.")
        files = manifest.get("files")
        if not isinstance(files, dict):
            raise ValueError("bundle-manifest.json missing files map.")
        _verify_manifest_entries(archive, files)
        return manifest
