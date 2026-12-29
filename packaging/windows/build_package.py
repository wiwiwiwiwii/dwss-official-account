#!/usr/bin/env python3
"""Build a self-extracting Windows x64 single EXE using native MSVC and Rust (Tauri 2)."""

from __future__ import annotations

import argparse
import contextlib
import hashlib
import importlib.util
import json
import os
import platform
import shutil
import subprocess
import sys
import tempfile
import zipfile
from pathlib import Path
from types import ModuleType

PROJECT = Path(__file__).resolve().parents[2]
if str(PROJECT) not in sys.path:
    sys.path.insert(0, str(PROJECT))

from packaging.build_meta import BuildMetadata, load_build_metadata  # noqa: E402
from packaging.windows.payload_stage import (  # noqa: E402
    PYTHON_EMBED_VERSION,
    WindowsInputs,
    build_single_file,
    copy_application_and_maintenance,
    load_windows_requirements,
    precompile_and_verify_payload,
    prepare_inputs,
    prepare_python_runtime,
    validate_inputs,
    write_bundle_manifest,
)
from packaging.windows.pe_tools import (  # noqa: E402
    copy_crt_dlls,
    emit,
    find_crt_directory,
    scan_personal_paths,
)


def default_build_root() -> Path:
    """Return a build staging root strictly outside Syncthing folders."""
    local_app = os.environ.get("LOCALAPPDATA")
    if local_app:
        return Path(local_app) / "r2wx-v4-build"
    return Path.home() / ".local" / "state" / "r2wx-v4-build" / "windows"


def load_shell_release_module() -> ModuleType:
    """Load `shell/release.py` so Windows builds share Cargo flag scrubbing and marker checks."""
    spec = importlib.util.spec_from_file_location(
        "r2wx_shell_release", PROJECT / "shell" / "release.py"
    )
    if spec is None or spec.loader is None:
        raise RuntimeError("Cannot load shell/release.py")
    module = importlib.util.module_from_spec(spec)
    spec.loader.exec_module(module)
    return module


def require_windows_x64_host() -> None:
    """Guard against cross-building Windows binaries on unsupported hosts."""
    arch = platform.machine().lower()
    if (
        os.name != "nt"
        or sys.version_info[:2] != (3, 12)
        or arch not in {"amd64", "x86_64"}
    ):
        raise ValueError(
            "Windows native packaging requires Windows x64 with Python 3.12 x64 and MSVC."
        )


def resolve_inputs(args: argparse.Namespace, build_root: Path) -> WindowsInputs:
    """Resolve offline input paths under `build_root/inputs` unless explicitly overridden."""
    inputs_root = build_root / "inputs"
    python_zip = (
        (
            args.python_zip
            or inputs_root / f"python-{PYTHON_EMBED_VERSION}-embed-amd64.zip"
        )
        .expanduser()
        .resolve()
    )
    wheelhouse = (args.wheelhouse or inputs_root / "wheels").expanduser().resolve()
    crt_dir: Path | None = args.crt_dir
    if crt_dir is None and (inputs_root / "crt").is_dir():
        crt_dir = inputs_root / "crt"
    return WindowsInputs(python_zip=python_zip, wheelhouse=wheelhouse, crt_dir=crt_dir)


def obtain_shell_binary(
    shell_override: Path | None, meta: BuildMetadata, work_dir: Path
) -> Path:
    """Build or verify the production Rust shell binary outside Syncthing."""
    shell_release = load_shell_release_module()
    if shell_override is not None:
        resolved = shell_override.expanduser().resolve()
        return Path(shell_release.check_binary(resolved, meta.version, "win32"))
    dest = work_dir / "shell" / "ReportToWeChat.exe"
    cargo_target = work_dir / "cargo-target"
    return Path(shell_release.build_to(dest, meta.version, cargo_target))


def write_release_outputs(
    exe_path: Path, output_dir: Path, meta: BuildMetadata
) -> None:
    """Copy ASCII release asset `dwss-official-account.exe` and emit manifest fragment JSON."""
    ascii_exe = output_dir / meta.windows_asset
    shutil.copy2(exe_path, ascii_exe)
    with ascii_exe.open("rb") as stream:
        digest = hashlib.file_digest(stream, "sha256").hexdigest()
    fragment = {
        "version": meta.version,
        "tag": meta.tag,
        "asset_key": "windows-x64",
        "asset": {
            "filename": meta.windows_asset,
            "url": (
                f"https://github.com/{meta.github_repo}/releases/download/"
                f"{meta.tag}/{meta.windows_asset}"
            ),
            "sha256": digest,
            "size_bytes": ascii_exe.stat().st_size,
        },
        "named_exe": exe_path.name,
    }
    manifest_out = output_dir / "update-manifest-windows-x64.json"
    manifest_out.write_text(
        json.dumps(fragment, ensure_ascii=False, indent=2) + "\n", encoding="utf-8"
    )
    emit(f"Named EXE: {exe_path} ({exe_path.stat().st_size:,} bytes)")
    emit(f"Release asset: {ascii_exe} (SHA-256: {digest})")
    emit(f"Manifest fragment: {manifest_out}")


def stage_payload_tree(
    base_dir: Path,
    inputs: WindowsInputs,
    crt_dir: Path,
    requirements: list[str],
    meta: BuildMetadata,
) -> Path:
    """Assemble, precompile, CRT-verify, leak-scan, and manifest the Windows runtime tree."""
    payload = base_dir / f"ReportToWeChat-{meta.tag}-windows-x64"
    if payload.exists():
        shutil.rmtree(payload)
    with tempfile.TemporaryDirectory(prefix="payload-", dir=base_dir) as tmp:
        candidate = Path(tmp) / "ReportToWeChat"
        candidate.mkdir()
        copy_application_and_maintenance(PROJECT, candidate / "resources")
        python_exe = prepare_python_runtime(inputs, candidate, requirements)
        copy_crt_dlls(crt_dir, python_exe.parent)
        precompile_and_verify_payload(python_exe, candidate)
        scan_personal_paths(candidate, PROJECT)
        write_bundle_manifest(candidate, meta, requirements)
        candidate.rename(payload)
    return payload


def _parse_args(argv: list[str]) -> argparse.Namespace:
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument(
        "--python-zip", type=Path, help="Local Python 3.12 amd64 embeddable ZIP."
    )
    parser.add_argument(
        "--wheelhouse", type=Path, help="Local Windows x64 wheelhouse directory."
    )
    parser.add_argument(
        "--crt-dir", type=Path, help="x64 Microsoft.VC143.CRT redistributable dir."
    )
    parser.add_argument(
        "--output-dir", type=Path, help="Output directory outside Syncthing."
    )
    parser.add_argument(
        "--work-dir", type=Path, help="Build staging directory outside Syncthing."
    )
    parser.add_argument(
        "--shell-binary", type=Path, help="Optional prebuilt Rust shell EXE."
    )
    parser.add_argument(
        "--prepare", action="store_true", help="Download missing Python ZIP/wheels."
    )
    parser.add_argument(
        "--check-inputs", action="store_true", help="Validate offline inputs only."
    )
    parser.add_argument(
        "--stage-only", action="store_true", help="Build payload tree without EXE."
    )
    parser.add_argument(
        "--print-requirements", action="store_true", help="Print runtime deps."
    )
    return parser.parse_args(argv)


def _execute_build_pipeline(
    args: argparse.Namespace,
    build_root: Path,
    inputs: WindowsInputs,
    requirements: list[str],
) -> int:
    meta = load_build_metadata(PROJECT)
    output_dir = (args.output_dir or build_root / "dist").expanduser().resolve()
    output_dir.mkdir(parents=True, exist_ok=True)
    build_root.mkdir(parents=True, exist_ok=True)
    with contextlib.ExitStack() as stack:
        work = Path(
            stack.enter_context(
                tempfile.TemporaryDirectory(
                    prefix="r2wx-win-build-", dir=build_root, ignore_cleanup_errors=True
                )
            )
        )
        launcher = (
            None
            if args.stage_only
            else obtain_shell_binary(args.shell_binary, meta, work)
        )
        if args.prepare:
            prepare_inputs(inputs, requirements)
        validate_inputs(inputs)
        crt_dir = find_crt_directory(inputs.crt_dir)
        stage_base = output_dir if args.stage_only else work
        payload = stage_payload_tree(stage_base, inputs, crt_dir, requirements, meta)
        if launcher is None:
            emit(f"Offline payload staged: {payload}")
            return 0
        exe_path = build_single_file(launcher, payload, output_dir, meta)
        write_release_outputs(exe_path, output_dir, meta)
    return 0


def _run_package(args: argparse.Namespace) -> int:
    requirements = load_windows_requirements(PROJECT / "src" / "requirements.txt")
    if args.print_requirements:
        emit("\n".join(requirements))
        return 0
    if args.prepare and args.check_inputs:
        raise ValueError("--prepare and --check-inputs cannot be combined.")
    build_root = (args.work_dir or default_build_root()).expanduser().resolve()
    inputs = resolve_inputs(args, build_root)
    if args.check_inputs:
        validate_inputs(inputs)
        crt_dir = find_crt_directory(inputs.crt_dir)
        emit(
            json.dumps(
                {"ok": True, "crt_dir": str(crt_dir), "requirements": requirements}
            )
        )
        return 0
    require_windows_x64_host()
    return _execute_build_pipeline(args, build_root, inputs, requirements)


def main(argv: list[str] | None = None) -> int:
    """CLI entry point for native Windows x64 single-EXE packaging."""
    args = _parse_args(sys.argv[1:] if argv is None else argv)
    try:
        return _run_package(args)
    except (
        OSError,
        ValueError,
        RuntimeError,
        subprocess.SubprocessError,
        zipfile.BadZipFile,
    ) as exc:
        sys.stderr.write(f"Windows package build failed: {exc}\n")
        return 1


if __name__ == "__main__":
    raise SystemExit(main())
