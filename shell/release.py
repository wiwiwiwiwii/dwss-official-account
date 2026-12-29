#!/usr/bin/env python3
"""报告转公众号 Rust 外壳生产构建脚本。

- 使用 `cargo build --release --features custom-protocol`（生产模式开关）。
- 通过 `CARGO_ENCODED_RUSTFLAGS` 映射路径前缀，避免把构建机用户名与源码路径编进二进制。
- 通过 `R2WX_BUILD_VERSION` 注入最终版本并校验二进制内的 `R2WX_SHELL_VERSION=` 标记。
- 默认把 Cargo target 目录放在系统临时目录（同步目录之外），并在复制产物后清理。
"""
from __future__ import annotations

import argparse
import hashlib
import json
import os
import re
import shutil
import subprocess
import sys
import tempfile
from pathlib import Path

PROJECT = Path(__file__).resolve().parents[1]
SHELL = PROJECT / "shell"
MARKER = b"R2WX_SHELL_VERSION="
PUBKEY_MARKER = b"R2WX_UPDATER_PUBKEY="
DEV_UPDATER_PUBKEY = "RWRSMldYAAAAAWVwXYUMb3v6ByCic04JH+NBKRHeTEcGmHWzpwF3RXBW"
SOURCE_FILES = (
    "shell/Cargo.toml",
    "shell/Cargo.lock",
    "shell/build.rs",
    "shell/tauri.conf.json",
    "shell/windows/ReportToWeChat.manifest",
)
SOURCE_DIRECTORIES = (
    "shell/src",
    "shell/ui",
    "shell/capabilities",
    "shell/icons",
    "shell/vendor",
)
MAC_MAGICS = (b"\xcf\xfa\xed\xfe", b"\xca\xfe\xba\xbe")
VERSION_PATTERN = re.compile(r'^\s*APP_VERSION\s*=\s*["\']([^"\']+)["\']', re.MULTILINE)


def repository_version() -> str:
    for rel in ("src/report_to_wechat/__init__.py", "src/app.py"):
        path = PROJECT / rel
        if path.is_file():
            match = VERSION_PATTERN.search(path.read_text(encoding="utf-8"))
            if match:
                return match.group(1).strip()
    raise RuntimeError("找不到 APP_VERSION（src/report_to_wechat/__init__.py 或 src/app.py）")


def binary_marker(path: Path, prefix: bytes, label: str) -> str:
    data = Path(path).read_bytes()
    found: set[str] = set()
    start = data.find(prefix)
    while start >= 0:
        end = data.find(b"\0", start)
        if end < 0:
            break
        found.add(data[start + len(prefix) : end].decode("ascii", "replace"))
        start = data.find(prefix, end)
    if len(found) != 1:
        raise RuntimeError(f"外壳二进制中的{label}标记无效：{sorted(found)}")
    return found.pop()


def binary_version(path: Path) -> str:
    return binary_marker(path, MARKER, "版本")


def expected_updater_pubkey(env: dict[str, str] | None = None) -> str:
    source = os.environ if env is None else env
    key = source.get("R2WX_UPDATER_PUBKEY", "").strip()
    allow_dev = source.get("R2WX_ALLOW_DEV_PUBKEY", "").strip() == "1"
    if key:
        if key == DEV_UPDATER_PUBKEY and not allow_dev:
            raise RuntimeError(
                "发行构建禁止使用开发测试公钥（本地验证请显式设置 R2WX_ALLOW_DEV_PUBKEY=1）。"
            )
        return key
    if allow_dev:
        return DEV_UPDATER_PUBKEY
    raise RuntimeError(
        "生产构建必须通过 R2WX_UPDATER_PUBKEY 指定发行更新公钥"
        "（本地测试构建可显式设置 R2WX_ALLOW_DEV_PUBKEY=1）。"
    )


def release_rust_flags(env: dict[str, str]) -> str:
    if env.get("CARGO_ENCODED_RUSTFLAGS"):
        flags = [flag for flag in env["CARGO_ENCODED_RUSTFLAGS"].split("\x1f") if flag]
    else:
        flags = env.get("RUSTFLAGS", "").split()
    cargo_home = Path(env.get("CARGO_HOME") or Path.home() / ".cargo")
    for source, target in ((Path.home(), "~"), (cargo_home, "/cargo"), (PROJECT, "/r2wx-src")):
        flags.append(f"--remap-path-prefix={source}={target}")
    if sys.platform == "win32":
        flags.extend(["-C", "target-feature=+crt-static"])
    return "\x1f".join(flags)


def source_files() -> list[Path]:
    files = [PROJECT / name for name in SOURCE_FILES if (PROJECT / name).is_file()]
    for rel in ("src/report_to_wechat/__init__.py", "src/app.py"):
        candidate = PROJECT / rel
        if candidate.is_file():
            files.append(candidate)
    for directory in SOURCE_DIRECTORIES:
        root = PROJECT / directory
        if root.is_dir():
            files.extend(path for path in root.rglob("*") if path.is_file())
    return sorted(set(files))


def source_fingerprint(version: str | None = None) -> str:
    digest = hashlib.sha256()
    digest.update(f"version={version or repository_version()}\n".encode("utf-8"))
    for path in source_files():
        digest.update(path.relative_to(PROJECT).as_posix().encode("utf-8") + b"\0")
        digest.update(hashlib.sha256(path.read_bytes()).digest())
    return digest.hexdigest()


def executable_name(system: str | None = None) -> str:
    return "ReportToWeChat.exe" if (system or sys.platform) == "win32" else "ReportToWeChat"


def find_cargo(env: dict[str, str] | None = None) -> str:
    env = os.environ if env is None else env
    found = shutil.which("cargo", path=env.get("PATH"))
    if found:
        return found
    cargo_bin = "cargo.exe" if os.name == "nt" else "cargo"
    candidate = Path(env.get("CARGO_HOME") or Path.home() / ".cargo") / "bin" / cargo_bin
    if candidate.is_file():
        return str(candidate)
    raise RuntimeError("缺少 Rust 工具链（cargo）。请安装 rustup 后重新构建。")


def build_command(cargo: str = "cargo", target_dir: Path | None = None, locked: bool = True) -> list[str]:
    command = [
        cargo,
        "build",
        "--message-format=json-render-diagnostics",
        "--release",
        "--features",
        "custom-protocol",
        "--manifest-path",
        str(SHELL / "Cargo.toml"),
    ]
    if locked and (SHELL / "Cargo.lock").is_file():
        command.append("--locked")
    if target_dir is not None:
        command += ["--target-dir", str(target_dir)]
    return command


def build_environment(version: str, env: dict[str, str] | None = None) -> dict[str, str]:
    merged = dict(os.environ if env is None else env)
    merged["R2WX_UPDATER_PUBKEY"] = expected_updater_pubkey(merged)
    merged["R2WX_BUILD_VERSION"] = version
    merged["CARGO_ENCODED_RUSTFLAGS"] = release_rust_flags(merged)
    merged.pop("RUSTFLAGS", None)
    if sys.platform == "darwin":
        merged.setdefault("MACOSX_DEPLOYMENT_TARGET", "12.0")
    return merged


def built_executable(messages: str) -> Path:
    found: Path | None = None
    for line in messages.splitlines():
        try:
            message = json.loads(line)
        except ValueError:
            continue
        target = message.get("target") or {}
        if (
            message.get("reason") == "compiler-artifact"
            and target.get("name") == "ReportToWeChat"
            and "bin" in target.get("kind", [])
            and message.get("executable")
        ):
            found = Path(message["executable"])
    if found is None:
        raise RuntimeError("cargo 没有报告 ReportToWeChat 可执行文件的产物路径")
    return found


def check_binary(
    binary: Path,
    version: str,
    system: str | None = None,
    *,
    env: dict[str, str] | None = None,
) -> Path:
    system = system or sys.platform
    binary = Path(binary)
    if not binary.is_file():
        raise RuntimeError(f"找不到 Rust 外壳：{binary}")
    with binary.open("rb") as stream:
        head = stream.read(4)
    if system == "win32" and head[:2] != b"MZ":
        raise RuntimeError(f"不是 Windows 可执行文件：{binary}")
    if system == "darwin" and head not in MAC_MAGICS:
        raise RuntimeError(f"不是 macOS 可执行文件：{binary}")
    compiled = binary_version(binary)
    if compiled != version:
        raise RuntimeError(f"外壳编译版本 {compiled} 与打包版本 {version} 不一致。")
    expected_key = expected_updater_pubkey(env)
    embedded_key = binary_marker(binary, PUBKEY_MARKER, "更新公钥")
    if embedded_key != expected_key:
        raise RuntimeError("外壳内嵌更新公钥与预期发行公钥不一致。")
    return binary


def build(version: str | None = None, env: dict[str, str] | None = None, target_dir: Path | None = None) -> Path:
    version = version or repository_version()
    build_env = build_environment(version, env)
    result = subprocess.run(
        build_command(find_cargo(build_env), target_dir),
        check=True,
        env=build_env,
        stdout=subprocess.PIPE,
        text=True,
        encoding="utf-8",
        errors="replace",
    )
    binary = built_executable(result.stdout)
    return check_binary(binary, version, env=build_env)


def build_to(
    destination: Path,
    version: str | None = None,
    target_dir: Path | None = None,
    env: dict[str, str] | None = None,
) -> Path:
    destination = Path(destination)
    version = version or repository_version()
    owned_temp = target_dir is None
    if owned_temp:
        target_dir = Path(tempfile.mkdtemp(prefix="r2wx-cargo-target-")) / "target"
    else:
        target_dir = Path(target_dir)
        if target_dir.exists() or target_dir.is_symlink():
            raise RuntimeError(f"临时构建目录已存在，拒绝使用：{target_dir}")
    try:
        binary = build(version, env, target_dir)
        destination.parent.mkdir(parents=True, exist_ok=True)
        temporary = destination.with_name(destination.name + ".partial")
        shutil.copyfile(binary, temporary)
        temporary.chmod(0o755)
        temporary.replace(destination)
    finally:
        cleanup_root = target_dir.parent if owned_temp else target_dir
        shutil.rmtree(cleanup_root, ignore_errors=True)
    return check_binary(destination, version, env=env)


def main(argv: list[str] | None = None) -> int:
    parser = argparse.ArgumentParser(description=__doc__, formatter_class=argparse.RawDescriptionHelpFormatter)
    sub = parser.add_subparsers(dest="command", required=True)
    fp = sub.add_parser("fingerprint", help="打印外壳源码指纹")
    fp.add_argument("--version")
    bp = sub.add_parser("build", help="生产模式构建外壳并复制到目标路径")
    bp.add_argument("--destination", type=Path, required=True)
    bp.add_argument("--version")
    bp.add_argument("--target-dir", type=Path, default=os.environ.get("R2WX_CARGO_TARGET_DIR") or None)
    args = parser.parse_args(argv)
    if args.command == "fingerprint":
        print(source_fingerprint(args.version))
        return 0
    build_to(args.destination, args.version, args.target_dir)
    print(f"Rust shell: {args.destination}", flush=True)
    return 0


if __name__ == "__main__":
    try:
        sys.exit(main())
    except (OSError, RuntimeError, subprocess.CalledProcessError) as error:
        print(f"Rust 外壳构建失败：{error}", file=sys.stderr)
        sys.exit(1)
