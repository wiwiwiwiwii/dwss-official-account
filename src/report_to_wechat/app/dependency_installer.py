"""Source-mode Python dependency installer (PyPI primary + Tsinghua mirror fallback)."""

from __future__ import annotations

import importlib
import os
import site
import subprocess
import sys
import tempfile
import threading
from collections.abc import Callable, Sequence
from dataclasses import dataclass
from pathlib import Path

NO_WINDOW = getattr(subprocess, "CREATE_NO_WINDOW", 0)
PIP_PROBE_TIMEOUT_S = 30.0
ENSUREPIP_TIMEOUT_S = 120.0
PIP_STEP_TIMEOUT_S = 300.0
PACKAGE_SOURCES: tuple[tuple[str, str], ...] = (
    ("PyPI 官方源", "https://pypi.org/simple"),
    ("清华大学国内镜像", "https://pypi.tuna.tsinghua.edu.cn/simple"),
)

PhaseCallback = Callable[[str, str], None]
LogCallback = Callable[[str], None]


@dataclass(frozen=True, slots=True)
class InstallCallbacks:
    """Progress and logging hooks passed into `DependencyInstaller`."""

    on_phase: PhaseCallback
    on_log: LogCallback


def resolve_python_executable() -> str:
    """Return console `python` executable (mapping `pythonw.exe` -> `python.exe`)."""
    exe = Path(sys.executable)
    if exe.name.lower() == "pythonw.exe":
        return str(exe.with_name("python.exe"))
    return str(exe)


def _is_virtualenv(python: str) -> bool:
    """Return True when `python` belongs to an isolated virtual environment."""
    try:
        same_interp = (
            Path(python).resolve() == Path(resolve_python_executable()).resolve()
        )
    except OSError:
        same_interp = False
    if same_interp and sys.prefix != getattr(sys, "base_prefix", sys.prefix):
        return True
    py_dir = Path(python).parent
    return (py_dir / "pyvenv.cfg").is_file() or (py_dir.parent / "pyvenv.cfg").is_file()


def _drain_stream(stream: object, on_log: LogCallback) -> None:
    if not hasattr(stream, "__iter__"):
        return
    try:
        for line in stream:
            if isinstance(line, str):
                on_log(line.rstrip())
    except (OSError, ValueError):
        return


def _run_streaming_command(
    args: Sequence[str],
    *,
    on_log: LogCallback,
    timeout_s: float,
) -> int:
    env = dict(os.environ, PYTHONIOENCODING="utf-8", PYTHONUNBUFFERED="1")
    process = subprocess.Popen(
        list(args),
        stdout=subprocess.PIPE,
        stderr=subprocess.STDOUT,
        text=True,
        encoding="utf-8",
        errors="replace",
        creationflags=NO_WINDOW,
        env=env,
    )
    reader = threading.Thread(
        target=_drain_stream, args=(process.stdout, on_log), daemon=True
    )
    reader.start()
    try:
        code = process.wait(timeout=timeout_s)
    except subprocess.TimeoutExpired:
        process.kill()
        try:
            process.wait(timeout=10)
        except subprocess.TimeoutExpired:
            pass_reaped = False
            _ = pass_reaped
        if process.stdout is not None:
            process.stdout.close()
        reader.join(timeout=2.0)
        on_log("安装命令超时，已停止。")
        return 1
    reader.join(timeout=5.0)
    return code


def _ensure_pip_available(python: str, *, use_user: bool) -> None:
    probe = subprocess.run(
        [python, "-m", "pip", "--version"],
        capture_output=True,
        creationflags=NO_WINDOW,
        check=False,
        timeout=PIP_PROBE_TIMEOUT_S,
    )
    if probe.returncode != 0:
        cmd = [python, "-m", "ensurepip"]
        if use_user:
            cmd.append("--user")
        subprocess.run(
            cmd,
            check=True,
            capture_output=True,
            creationflags=NO_WINDOW,
            timeout=ENSUREPIP_TIMEOUT_S,
        )


def _build_download_args(
    python: str, directory: str, index_url: str, missing: Sequence[str]
) -> list[str]:
    return [
        python,
        "-m",
        "pip",
        "download",
        "--dest",
        directory,
        "--disable-pip-version-check",
        "--progress-bar",
        "off",
        "--timeout",
        "15",
        "--retries",
        "1",
        "--index-url",
        index_url,
        *missing,
    ]


def _build_install_args(
    python: str, directory: str, missing: Sequence[str], *, use_user: bool
) -> list[str]:
    args = [python, "-m", "pip", "install"]
    if use_user:
        args.append("--user")
    args.extend(
        [
            "--no-index",
            "--find-links",
            directory,
            "--disable-pip-version-check",
            "--no-warn-script-location",
            *missing,
        ]
    )
    return args


def _try_install_from_source(
    python: str,
    missing: Sequence[str],
    source_pair: tuple[str, str],
    callbacks: InstallCallbacks,
    *,
    use_user: bool,
) -> bool:
    source_name, index_url = source_pair
    with tempfile.TemporaryDirectory(prefix="wechat-dependencies-") as directory:
        callbacks.on_log(f"正在使用 {source_name} 下载：{'、'.join(missing)}")
        callbacks.on_phase("downloading", source_name)
        dl_args = _build_download_args(python, directory, index_url, missing)
        if (
            _run_streaming_command(
                dl_args, on_log=callbacks.on_log, timeout_s=PIP_STEP_TIMEOUT_S
            )
            != 0
        ):
            return False
        callbacks.on_log(f"下载完成，正在安装：{'、'.join(missing)}")
        callbacks.on_phase("installing", source_name)
        inst_args = _build_install_args(python, directory, missing, use_user=use_user)
        return (
            _run_streaming_command(
                inst_args, on_log=callbacks.on_log, timeout_s=PIP_STEP_TIMEOUT_S
            )
            == 0
        )


def install_packages(
    missing: Sequence[str],
    callbacks: InstallCallbacks,
    *,
    python_path: str | None = None,
) -> None:
    """Download and install `missing` packages from PyPI or Tsinghua mirror.

    Raises `RuntimeError` if both mirrors fail or `subprocess.SubprocessError` on ensurepip failure.
    """
    callbacks.on_phase("preparing", "")
    if not missing:
        callbacks.on_log("所有 Python 依赖已就绪，无需安装。")
        return
    python = resolve_python_executable() if python_path is None else python_path
    use_user = not _is_virtualenv(python)
    _ensure_pip_available(python, use_user=use_user)
    for source_pair in PACKAGE_SOURCES:
        if _try_install_from_source(
            python, missing, source_pair, callbacks, use_user=use_user
        ):
            importlib.invalidate_caches()
            if use_user:
                site.addsitedir(site.getusersitepackages())
            return
    raise RuntimeError("官方源和国内镜像均安装失败，请查看上方日志后重试。")
