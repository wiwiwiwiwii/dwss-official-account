#!/usr/bin/env python3
"""Build a self-contained macOS arm64 .app, auto-updater .zip, drag-install .dmg, and manifest fragment."""

from __future__ import annotations

import argparse
import hashlib
import importlib.util
import json
import os
import platform
import plistlib
import re
import shutil
import subprocess
import sys
import tempfile
from collections.abc import Mapping
from pathlib import Path
from types import ModuleType

PROJECT = Path(__file__).resolve().parents[2]
if str(PROJECT) not in sys.path:
    sys.path.insert(0, str(PROJECT))

from packaging.build_meta import (  # noqa: E402
    APP_DISPLAY_NAME,
    BuildMetadata,
    collect_maintenance_files,
    load_build_metadata,
)
from packaging.macos.runtime_bundle import (  # noqa: E402
    copy_standalone_runtime,
    emit,
    find_uv,
    install_mac_dependencies,
    load_mac_requirements,
    locate_standalone_python,
    precompile_resources,
    prune_runtime,
    run_cmd,
    sanitize_runtime,
    scan_personal_paths,
    verify_mac_runtime_imports,
)

DEFAULT_SIGN_IDENTITY = "ReportToWeChat Local Signing"
DEFAULT_BUILD_ROOT = Path.home() / ".local" / "state" / "r2wx-v4-build"
MAC_MIN_SYSTEM_VERSION = "12.0"
APPLE_EVENTS_USAGE = (
    "报告转公众号需要通过 Microsoft Word 和 Microsoft PowerPoint 将 Word 研报与 "
    "PPT / PPTX 演示文稿导出为本地网页或 PDF，以便生成公众号文章。"
)
MACHO_MAGICS: frozenset[bytes] = frozenset(
    {
        b"\xfe\xed\xfa\xce",
        b"\xce\xfa\xed\xfe",
        b"\xfe\xed\xfa\xcf",
        b"\xcf\xfa\xed\xfe",
        b"\xca\xfe\xba\xbe",
        b"\xbe\xba\xfe\xca",
        b"\xca\xfe\xba\xbf",
        b"\xbf\xba\xfe\xca",
    }
)
APP_RESOURCE_TREES: tuple[str, ...] = ("src/report_to_wechat",)
APP_RESOURCE_FILES: tuple[str, ...] = (
    "src/app.py",
    "src/convert_worker.py",
    "src/requirements.txt",
)


def load_shell_release_module() -> ModuleType:
    """Dynamically load `shell/release.py` so macOS packaging shares Rust build checks."""
    spec = importlib.util.spec_from_file_location(
        "r2wx_shell_release", PROJECT / "shell" / "release.py"
    )
    if spec is None or spec.loader is None:
        raise RuntimeError("Cannot load shell/release.py")
    module = importlib.util.module_from_spec(spec)
    spec.loader.exec_module(module)
    return module


def resolve_signing_identity(requested: str | None, env: Mapping[str, str]) -> str:
    """Resolve fixed codesigning SHA-1 identity, or explicit ad-hoc `-` when requested."""
    if requested == "-":
        emit("Development verification uses explicit ad-hoc signing (-).")
        return "-"
    target = requested or env.get("R2WX_SIGN_ID") or DEFAULT_SIGN_IDENTITY
    available = run_cmd(
        ["/usr/bin/security", "find-identity", "-v", "-p", "codesigning"],
        env,
        capture=True,
        timeout_s=30,
    )
    for fingerprint, name in re.findall(r'\b([0-9A-Fa-f]{40})\s+"([^"]+)"', available):
        fp = str(fingerprint).upper()
        if target == str(name) or target.upper() == fp:
            emit(f"Signing certificate: {name}; SHA-1: {fp}")
            return fp
    raise RuntimeError(
        f"找不到固定签名证书 {target!r}。请先运行 bash packaging/macos/make_signing_cert.sh，"
        "或开发验证时显式传 --sign-identity -。"
    )


def build_clean_env(stage: Path) -> dict[str, str]:
    """Create isolated packaging environment with all caches outside Syncthing."""
    tmp = stage / "tmp"
    tmp.mkdir(parents=True, exist_ok=True)
    env = {
        **os.environ,
        "PYTHONDONTWRITEBYTECODE": "1",
        "PYTHONNOUSERSITE": "1",
        "UV_CACHE_DIR": str(stage / "uv-cache"),
        "UV_LINK_MODE": "copy",
        "UV_NO_CONFIG": "1",
        "TMPDIR": str(tmp) + "/",
        "MACOSX_DEPLOYMENT_TARGET": MAC_MIN_SYSTEM_VERSION,
        "PATH": f"{Path.home() / '.cargo' / 'bin'}:{Path.home() / '.local' / 'bin'}:{os.environ.get('PATH', '')}",
    }
    for var in ("PYTHONHOME", "PYTHONPATH", "VIRTUAL_ENV"):
        env.pop(var, None)
    return env


def copy_application_payload(app_dir: Path) -> None:
    """Copy `src/report_to_wechat/`, web/configs/assets, and thin entry into `Resources/app`."""
    app_dir.mkdir(parents=True, exist_ok=True)
    for rel_tree in APP_RESOURCE_TREES:
        src = PROJECT / rel_tree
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
        src_file = PROJECT / rel_file
        if src_file.is_file():
            shutil.copy2(src_file, app_dir / src_file.name)


def copy_maintenance_payload(maint_dir: Path) -> None:
    """Bundle clean maintenance inventory (`src/`, `shell/`, `packaging/`, docs) into `.app`."""
    maint_dir.mkdir(parents=True, exist_ok=True)
    for rel in collect_maintenance_files(PROJECT):
        src = PROJECT / rel
        if not src.is_file():
            continue
        dest = maint_dir / rel
        dest.parent.mkdir(parents=True, exist_ok=True)
        shutil.copy2(src, dest)


def write_info_plist(
    app_bundle: Path, meta: BuildMetadata, *, development_signing: bool
) -> None:
    """Write `Info.plist` and localized display names with Word/PowerPoint AppleEvents permission."""
    major, minor, patch, fourth = meta.version_quad
    info: dict[str, object] = {
        "CFBundleDevelopmentRegion": "zh_CN",
        "CFBundleExecutable": "ReportToWeChat",
        "CFBundleIconFile": "ReportToWeChat.icns",
        "CFBundleIdentifier": meta.app_identifier,
        "CFBundleInfoDictionaryVersion": "6.0",
        "CFBundleName": APP_DISPLAY_NAME,
        "CFBundleDisplayName": APP_DISPLAY_NAME,
        "CFBundlePackageType": "APPL",
        "CFBundleShortVersionString": f"{major}.{minor}.{patch}",
        "CFBundleVersion": f"{major}.{minor}.{patch}.{fourth}",
        "LSHasLocalizedDisplayName": True,
        "LSMinimumSystemVersion": MAC_MIN_SYSTEM_VERSION,
        "NSHighResolutionCapable": True,
        "NSAppleEventsUsageDescription": APPLE_EVENTS_USAGE,
        "NSAppTransportSecurity": {"NSAllowsLocalNetworking": True},
        "R2WXVersion": meta.version,
        "R2WXBundled": True,
        "R2WXDevelopmentSigning": development_signing,
    }
    plist_path = app_bundle / "Contents" / "Info.plist"
    with plist_path.open("wb") as stream:
        plistlib.dump(info, stream)
    resources = app_bundle / "Contents" / "Resources"
    for lang, label in (("zh-Hans", APP_DISPLAY_NAME), ("en", "Report to WeChat")):
        strings_file = resources / f"{lang}.lproj" / "InfoPlist.strings"
        strings_file.parent.mkdir(parents=True, exist_ok=True)
        strings_file.write_text(
            f'CFBundleName = "{label}";\nCFBundleDisplayName = "{label}";\n',
            encoding="utf-8",
        )


def sign_app_bundle(app_bundle: Path, identity: str, env: Mapping[str, str]) -> None:
    """Code-sign every nested Mach-O file deepest-first, then sign and verify `.app`."""
    macho_files: list[Path] = []
    for path in app_bundle.rglob("*"):
        if not path.is_file() or path.is_symlink():
            continue
        with path.open("rb") as stream:
            if stream.read(4) in MACHO_MAGICS:
                macho_files.append(path)
    for binary in sorted(macho_files, key=lambda item: len(item.parts), reverse=True):
        run_cmd(["/usr/bin/codesign", "--force", "--sign", identity, str(binary)], env)
    run_cmd(["/usr/bin/codesign", "--force", "--sign", identity, str(app_bundle)], env)
    run_cmd(
        ["/usr/bin/codesign", "--verify", "--deep", "--strict", str(app_bundle)], env
    )
    emit(f"Signed and verified {len(macho_files)} Mach-O files plus {app_bundle.name}.")


def sha256_file(path: Path) -> str:
    """Compute lowercase hexadecimal SHA-256 digest for `path`."""
    with path.open("rb") as stream:
        return hashlib.file_digest(stream, "sha256").hexdigest()


def _build_dmg(
    app_bundle: Path, meta: BuildMetadata, output_dir: Path, env: Mapping[str, str]
) -> Path:
    dmg_stage = app_bundle.parent / "dmg-root"
    dmg_stage.mkdir(parents=True, exist_ok=True)
    shutil.copytree(app_bundle, dmg_stage / app_bundle.name, symlinks=True)
    (dmg_stage / "应用程序").symlink_to("/Applications", target_is_directory=True)
    dmg_path = output_dir / f"{meta.stem}.dmg"
    run_cmd(
        [
            "/usr/bin/hdiutil",
            "create",
            "-volname",
            APP_DISPLAY_NAME,
            "-fs",
            "HFS+",
            "-srcfolder",
            str(dmg_stage),
            "-format",
            "UDZO",
            str(dmg_path),
        ],
        env,
    )
    run_cmd(["/usr/bin/hdiutil", "verify", str(dmg_path)], env)
    return dmg_path


def _write_manifest_fragment(
    ascii_zip: Path, dmg_path: Path, meta: BuildMetadata, output_dir: Path
) -> Path:
    fragment = {
        "version": meta.version,
        "tag": meta.tag,
        "asset_key": "macos-arm64",
        "asset": {
            "filename": meta.macos_asset,
            "url": (
                f"https://github.com/{meta.github_repo}/releases/download/"
                f"{meta.tag}/{meta.macos_asset}"
            ),
            "sha256": sha256_file(ascii_zip),
            "size_bytes": ascii_zip.stat().st_size,
        },
        "dmg_sha256": sha256_file(dmg_path),
        "dmg_size_bytes": dmg_path.stat().st_size,
    }
    manifest_out = output_dir / "update-manifest-macos-arm64.json"
    manifest_out.write_text(
        json.dumps(fragment, ensure_ascii=False, indent=2) + "\n", encoding="utf-8"
    )
    return manifest_out


def create_archives_and_manifest(
    app_bundle: Path,
    meta: BuildMetadata,
    output_dir: Path,
    env: Mapping[str, str],
) -> None:
    """Produce updater `.zip`, ASCII release `.zip`, drag-install `.dmg`, and manifest fragment."""
    zip_path = output_dir / f"{meta.stem}.zip"
    run_cmd(
        [
            "/usr/bin/ditto",
            "-c",
            "-k",
            "--norsrc",
            "--keepParent",
            str(app_bundle),
            str(zip_path),
        ],
        env,
    )
    ascii_zip = output_dir / meta.macos_asset
    shutil.copy2(zip_path, ascii_zip)
    dmg_path = _build_dmg(app_bundle, meta, output_dir, env)
    manifest_out = _write_manifest_fragment(ascii_zip, dmg_path, meta, output_dir)
    emit(f"Updater ZIP: {ascii_zip} ({ascii_zip.stat().st_size:,} bytes)")
    emit(f"DMG: {dmg_path} ({dmg_path.stat().st_size:,} bytes)")
    emit(f"Manifest fragment: {manifest_out}")


def _populate_bundle_resources(
    app_bundle: Path,
    meta: BuildMetadata,
    identity: str,
    source_py: Path,
    env: Mapping[str, str],
) -> Path:
    resources = app_bundle / "Contents" / "Resources"
    icns = PROJECT / "shell" / "icons" / "icon.icns"
    if icns.is_file():
        shutil.copy2(icns, resources / "ReportToWeChat.icns")
    python_root = resources / "python"
    copy_standalone_runtime(source_py, python_root)
    reqs = load_mac_requirements(PROJECT / "src" / "requirements.txt")
    install_mac_dependencies(find_uv(), python_root, reqs, env)
    copy_application_payload(resources / "app")
    copy_maintenance_payload(resources / "maintenance")
    bundled = {
        "bundled": True,
        "platform": "macos-arm64",
        "version": meta.version,
        "development_signing": identity == "-",
    }
    (resources / "bundled.json").write_text(
        json.dumps(bundled, ensure_ascii=False, indent=2) + "\n", encoding="utf-8"
    )
    write_info_plist(app_bundle, meta, development_signing=identity == "-")
    sanitize_runtime(python_root, source_py, env)
    prune_runtime(python_root)
    return resources


def assemble_app_bundle(
    stage: Path,
    meta: BuildMetadata,
    identity: str,
    python_override: str | None,
) -> Path:
    """Build Rust shell + Python 3.12 runtime into a signed, verified `.app` bundle."""
    env = build_clean_env(stage)
    shell_release = load_shell_release_module()
    app_bundle = stage / f"{meta.stem}.app"
    macos_dir = app_bundle / "Contents" / "MacOS"
    (app_bundle / "Contents" / "Resources").mkdir(parents=True, exist_ok=True)
    macos_dir.mkdir(parents=True, exist_ok=True)

    shell_bin = macos_dir / "ReportToWeChat"
    shell_release.build_to(shell_bin, meta.version, stage / "cargo-target", env)
    shell_release.check_binary(shell_bin, meta.version, "darwin", env=env)

    source_py = locate_standalone_python(
        python_override, find_uv(), env, stage / "python-downloads"
    )
    resources = _populate_bundle_resources(app_bundle, meta, identity, source_py, env)
    precompile_resources(resources, env)
    verify_mac_runtime_imports(resources, env)
    scan_personal_paths(app_bundle, PROJECT)
    sign_app_bundle(app_bundle, identity, env)
    verify_mac_runtime_imports(resources, env)
    scan_personal_paths(app_bundle, PROJECT)
    return app_bundle


def _parse_args(argv: list[str]) -> argparse.Namespace:
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument(
        "--output-dir",
        type=Path,
        default=DEFAULT_BUILD_ROOT / "macos-dist",
        help="Output directory outside Syncthing for .app, .zip, .dmg, and manifest fragment.",
    )
    parser.add_argument(
        "--build-root",
        type=Path,
        default=DEFAULT_BUILD_ROOT,
        help="Staging root outside Syncthing for Cargo target and temporary artifacts.",
    )
    parser.add_argument(
        "--python",
        help="Optional path to an arm64 Python 3.12 python-build-standalone executable.",
    )
    parser.add_argument(
        "--sign-identity",
        help="Fixed codesigning certificate name/SHA-1, or '-' for explicit ad-hoc dev signing.",
    )
    return parser.parse_args(argv)


def main(argv: list[str] | None = None) -> int:
    """Package macOS arm64 release artifacts and verify signatures and leak guards."""
    args = _parse_args(sys.argv[1:] if argv is None else argv)
    if sys.platform != "darwin" or platform.machine() != "arm64":
        sys.stderr.write(
            "macOS packaging requires an arm64 Mac with Command Line Tools.\n"
        )
        return 2
    output_dir = args.output_dir.expanduser().resolve()
    if output_dir == PROJECT or output_dir.is_relative_to(PROJECT):
        sys.stderr.write("--output-dir must lie outside the Syncthing workspace.\n")
        return 2
    meta = load_build_metadata(PROJECT)
    identity = resolve_signing_identity(args.sign_identity, os.environ)
    build_root = args.build_root.expanduser().resolve()
    build_root.mkdir(parents=True, exist_ok=True)
    output_dir.mkdir(parents=True, exist_ok=True)

    with tempfile.TemporaryDirectory(prefix="mac-stage-", dir=build_root) as tmp_dir:
        stage = Path(tmp_dir)
        app_bundle = assemble_app_bundle(stage, meta, identity, args.python)
        final_app = output_dir / app_bundle.name
        if final_app.exists():
            shutil.rmtree(final_app)
        shutil.copytree(app_bundle, final_app, symlinks=True)
        create_archives_and_manifest(
            app_bundle, meta, output_dir, build_clean_env(stage)
        )
        emit(f"Application bundle: {final_app}")
    return 0


if __name__ == "__main__":
    try:
        raise SystemExit(main())
    except (OSError, ValueError, RuntimeError, subprocess.CalledProcessError) as exc:
        sys.stderr.write(f"macOS packaging failed: {exc}\n")
        raise SystemExit(1) from exc
