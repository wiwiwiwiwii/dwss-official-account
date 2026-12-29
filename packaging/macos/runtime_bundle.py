"""Standalone Python 3.12 runtime bundling, pruning, precompilation, and leak scanning for macOS."""

from __future__ import annotations

import ast
import json
import os
import re
import shutil
import subprocess
import sys
import tempfile
import zipfile
from collections.abc import Mapping
from pathlib import Path

FORBIDDEN_MAC_PACKAGES: frozenset[str] = frozenset(
    {
        "pyinstaller",
        "pywebview",
        "pywin32",
        "pythonnet",
        "clr-loader",
        "proxy-tools",
        "bottle",
    }
)

BYTECODE_SCRIPT = """
import json
import py_compile
import sys
from pathlib import Path

resources = Path(sys.argv[1]).resolve()
sources = [
    path
    for root_name in ("python", "app")
    for path in (resources / root_name).rglob("*.py")
    if path.is_file() and not path.is_symlink()
]
for path in sorted(sources):
    dfile = "/ReportToWeChat/Contents/Resources/" + path.relative_to(resources).as_posix()
    py_compile.compile(
        str(path),
        dfile=dfile,
        doraise=True,
        invalidation_mode=py_compile.PycInvalidationMode.UNCHECKED_HASH,
    )
sys.stdout.write(json.dumps({"compiled": len(sources)}) + "\\n")
"""

_REQ_NAME_RE = re.compile(r"^\s*([A-Za-z0-9_.-]+)")


def emit(message: str) -> None:
    """Write a progress line to stdout without using banned `print` calls."""
    sys.stdout.write(f"{message}\n")
    sys.stdout.flush()


def run_cmd(
    command: list[str],
    env: Mapping[str, str],
    *,
    capture: bool = False,
    timeout_s: int = 1800,
) -> str:
    """Execute a subprocess with finite timeout and UTF-8 output handling."""
    result = subprocess.run(
        command,
        check=True,
        env=dict(env),
        text=True,
        encoding="utf-8",
        capture_output=capture,
        timeout=timeout_s,
    )
    return result.stdout.strip() if capture else ""


def find_uv() -> str:
    """Locate the `uv` executable on PATH or under `~/.local/bin`."""
    executable = shutil.which("uv")
    if executable is None:
        candidate = Path.home() / ".local" / "bin" / "uv"
        executable = str(candidate) if candidate.is_file() else None
    if executable is None:
        raise RuntimeError("Install uv or put it on PATH before packaging.")
    return executable


def load_mac_requirements(requirements_path: Path) -> list[str]:
    """Parse runtime requirements excluding Windows-only and legacy GUI packages."""
    specs: list[str] = []
    for raw_line in requirements_path.read_text(encoding="utf-8").splitlines():
        line = raw_line.split("#", 1)[0].strip()
        if not line or line.startswith("-"):
            continue
        match = _REQ_NAME_RE.match(line)
        if match is None:
            continue
        normalized = match.group(1).lower().replace("_", "-")
        if normalized in FORBIDDEN_MAC_PACKAGES:
            continue
        specs.append(line)
    if not specs:
        raise RuntimeError(f"No runtime requirements found in {requirements_path}")
    return specs


def locate_standalone_python(
    explicit_python: str | None,
    uv: str,
    env: Mapping[str, str],
    download_dir: Path,
) -> Path:
    """Find or download an arm64 Python 3.12 python-build-standalone root."""
    if explicit_python:
        python = Path(explicit_python).expanduser().resolve()
    else:
        python = _find_or_install_uv_python(uv, env, download_dir)
    raw = run_cmd(
        [
            str(python),
            "-I",
            "-B",
            "-c",
            (
                "import json,platform,sys; print(json.dumps({"
                "'version':list(sys.version_info[:2]),'prefix':sys.prefix,"
                "'base_prefix':sys.base_prefix,'machine':platform.machine()}))"
            ),
        ],
        env,
        capture=True,
        timeout_s=60,
    )
    details = json.loads(raw)
    root = Path(str(details["prefix"])).resolve()
    valid = (
        details.get("version") == [3, 12]
        and details.get("machine") == "arm64"
        and details.get("prefix") == details.get("base_prefix")
        and (root / "lib" / "python3.12").is_dir()
    )
    if not valid or not python.is_relative_to(root):
        raise RuntimeError(
            "Standalone Python must be an arm64 Python 3.12 python-build-standalone tree."
        )
    return root


def _find_or_install_uv_python(
    uv: str, env: Mapping[str, str], download_dir: Path
) -> Path:
    probe = subprocess.run(
        [uv, "python", "find", "--managed-python", "--no-python-downloads", "3.12"],
        env=dict(env),
        capture_output=True,
        text=True,
        encoding="utf-8",
        check=False,
        timeout=60,
    )
    if probe.returncode == 0 and probe.stdout.strip():
        return Path(probe.stdout.strip()).resolve()
    install_env = {**env, "UV_PYTHON_INSTALL_DIR": str(download_dir)}
    run_cmd([uv, "python", "install", "--no-bin", "3.12"], install_env, timeout_s=600)
    found = run_cmd(
        [uv, "python", "find", "--managed-python", "3.12"],
        install_env,
        capture=True,
        timeout_s=60,
    )
    return Path(found).resolve()


def copy_standalone_runtime(source: Path, destination: Path) -> None:
    """Copy standalone Python runtime and convert absolute internal symlinks to relative."""
    shutil.copytree(
        source,
        destination,
        symlinks=True,
        ignore=shutil.ignore_patterns("__pycache__", "*.pyc"),
    )
    for path in destination.rglob("*"):
        if not path.is_symlink():
            continue
        link_target = os.readlink(path)
        if os.path.isabs(link_target):
            target = Path(link_target)
            if not target.is_relative_to(source):
                raise RuntimeError(f"Standalone Python has an external symlink: {path}")
            rewritten = destination / target.relative_to(source)
            path.unlink()
            path.symlink_to(os.path.relpath(rewritten, path.parent))
    enforce_relative_symlinks(destination)


def enforce_relative_symlinks(root: Path) -> None:
    """Ensure every symlink inside `root` stays inside `root` and uses a relative target."""
    resolved_root = root.resolve()
    for path in root.rglob("*"):
        if not path.is_symlink():
            continue
        target = path.resolve()
        if not target.is_relative_to(resolved_root) or not target.exists():
            raise RuntimeError(f"Broken or escaping bundle symlink: {path}")
        if os.path.isabs(os.readlink(path)):
            path.unlink()
            path.symlink_to(os.path.relpath(target, path.parent))


def install_mac_dependencies(
    uv: str, python_root: Path, requirements: list[str], env: Mapping[str, str]
) -> None:
    """Install runtime Python wheels into the bundled site-packages via `uv pip`."""
    python_exe = python_root / "bin" / "python3.12"
    site = python_root / "lib" / "python3.12" / "site-packages"
    run_cmd(
        [
            uv,
            "pip",
            "install",
            "--python",
            str(python_exe),
            "--target",
            str(site),
            "--reinstall",
            *requirements,
        ],
        env,
        timeout_s=900,
    )
    clean_runtime_caches(python_root)
    enforce_relative_symlinks(python_root)


def clean_runtime_caches(root: Path) -> None:
    """Remove `__pycache__`, `.pyc`, extra scripts, and pip-generated bin entrypoints."""
    caches = sorted(
        root.rglob("__pycache__"), key=lambda item: len(item.parts), reverse=True
    )
    for cache_dir in caches:
        shutil.rmtree(cache_dir)
    for pyc in root.rglob("*.pyc"):
        pyc.unlink()
    bin_dir = root / "bin"
    if bin_dir.is_dir():
        for entry in bin_dir.iterdir():
            if entry.name in {"python", "python3", "python3.12"}:
                continue
            _remove_entry(entry)
    entrypoints = root / "lib" / "python3.12" / "site-packages" / "bin"
    if entrypoints.is_dir():
        shutil.rmtree(entrypoints)


def _remove_entry(path: Path) -> None:
    if path.is_dir() and not path.is_symlink():
        shutil.rmtree(path)
    else:
        path.unlink(missing_ok=True)


def prune_runtime(root: Path) -> None:
    """Strip stdlib tests, tkinter/tcl/tk, ensurepip, pip, and headers from bundled Python."""
    library = root / "lib" / "python3.12"
    site = library / "site-packages"
    targets: list[Path] = [
        root / "include",
        root / "share" / "man",
        root / "lib" / "pkgconfig",
        library / "test",
        library / "ensurepip",
        library / "config-3.12-darwin",
        library / "tkinter",
        library / "idlelib",
        library / "turtledemo",
        library / "turtle.py",
        site / "pip",
        *site.glob("pip-*.dist-info"),
        *(library / "lib-dynload").glob("_tkinter.*.so"),
    ]
    for pattern in (
        "tcl[0-9]*",
        "tk[0-9]*",
        "itcl[0-9]*",
        "libtcl*.dylib",
        "libtk*.dylib",
    ):
        targets.extend((root / "lib").glob(pattern))
    for path in sorted(set(targets), key=lambda item: len(item.parts), reverse=True):
        _remove_entry(path)


def sanitize_runtime(root: Path, source: Path, env: Mapping[str, str]) -> None:
    """Scrub build-host paths from `_sysconfigdata` and fix `libpython3.12.dylib` install ID."""
    config = root / "lib" / "python3.12" / "_sysconfigdata__darwin_darwin.py"
    if config.is_file():
        tree = ast.parse(config.read_text(encoding="utf-8"))
        values = _extract_build_time_vars(tree)
        marker = "@R2WX_PYTHON@"
        scrubbed = {
            key: value.replace(str(source), marker) if isinstance(value, str) else value
            for key, value in values.items()
        }
        config.write_text(
            "import sys\n\nbuild_time_vars = "
            + repr(scrubbed)
            + "\nbuild_time_vars = {key: value.replace("
            + repr(marker)
            + ", sys.base_prefix) if isinstance(value, str) else value "
            "for key, value in build_time_vars.items()}\n",
            encoding="utf-8",
        )
    dylib = root / "lib" / "libpython3.12.dylib"
    if dylib.is_file():
        run_cmd(
            [
                "/usr/bin/install_name_tool",
                "-id",
                "@rpath/libpython3.12.dylib",
                str(dylib),
            ],
            env,
            timeout_s=60,
        )


def _extract_build_time_vars(tree: ast.Module) -> dict[str, object]:
    for node in tree.body:
        if not isinstance(node, ast.Assign):
            continue
        is_target = any(
            isinstance(target, ast.Name) and target.id == "build_time_vars"
            for target in node.targets
        )
        if is_target:
            evaluated = ast.literal_eval(node.value)
            if isinstance(evaluated, dict):
                return evaluated
    raise RuntimeError("build_time_vars not found in _sysconfigdata__darwin_darwin.py")


def precompile_resources(resources: Path, env: Mapping[str, str]) -> None:
    """Precompile bundled Python sources with `UNCHECKED_HASH` and scrubbed `dfile`."""
    python_exe = resources / "python" / "bin" / "python3.12"
    with tempfile.TemporaryDirectory(prefix="r2wx-pyc-", dir=env.get("TMPDIR")) as tmp:
        script = Path(tmp) / "compile_resources.py"
        script.write_text(BYTECODE_SCRIPT, encoding="utf-8")
        output = run_cmd(
            [str(python_exe), "-B", "-E", "-s", str(script), str(resources)],
            env,
            capture=True,
            timeout_s=600,
        )
        emit(f"Bytecode precompile: {output}")


def verify_mac_runtime_imports(resources: Path, env: Mapping[str, str]) -> None:
    """Confirm required libraries load and forbidden legacy/Windows packages are absent."""
    python_exe = resources / "python" / "bin" / "python3.12"
    code = (
        "import importlib.util, json, sys\n"
        f"sys.path.insert(0, {str(resources / 'app')!r})\n"
        "import bs4, docx, PIL.Image, pypdfium2, report_to_wechat\n"
        "forbidden = ('PyInstaller', 'webview', 'win32com', 'pythonnet')\n"
        "found = [m for m in forbidden if importlib.util.find_spec(m) is not None]\n"
        "if found:\n"
        "    raise SystemExit(f'Forbidden packages bundled: {found}')\n"
        "sys.stdout.write(json.dumps({'version': report_to_wechat.APP_VERSION}) + '\\n')\n"
    )
    output = run_cmd(
        [str(python_exe), "-I", "-B", "-c", code], env, capture=True, timeout_s=120
    )
    emit(f"Runtime import self-check OK: {output}")


def build_leak_needles(project_root: Path) -> list[tuple[str, bytes]]:
    """Build UTF-8 and UTF-16 byte needles that must never appear in shipped artifacts."""
    home = str(Path.home().resolve())
    user = Path.home().name
    raw_terms = {home, str(project_root.resolve())}
    if len(user) >= 4:
        raw_terms.add(f"/Users/{user}/")
        raw_terms.add(f"\\Users\\{user}\\")
    needles: list[tuple[str, bytes]] = []
    for term in sorted(raw_terms):
        for encoding in ("utf-8", "utf-16-le", "utf-16-be"):
            needles.append((f"{term} ({encoding})", term.encode(encoding)))
    return needles


def scan_personal_paths(root: Path, project_root: Path) -> None:
    """Scan all files (and nested ZIP/WHL archives) under `root` for build-host path leaks."""
    needles = build_leak_needles(project_root)
    leaks: list[str] = []
    for path in sorted(root.rglob("*")):
        if not path.is_file() or path.is_symlink():
            continue
        _scan_single_file(path, root, needles, leaks)
        if len(leaks) >= 10:
            break
    if leaks:
        raise RuntimeError("Personal path leak detected:\n" + "\n".join(leaks))
    emit(f"Personal path scan passed: {root}")


def _scan_single_file(
    path: Path,
    root: Path,
    needles: list[tuple[str, bytes]],
    leaks: list[str],
) -> None:
    rel = path.relative_to(root).as_posix()
    data = path.read_bytes()
    for label, needle in needles:
        if needle in data:
            leaks.append(f"  {rel}: matched {label}")
            return
    if path.suffix.lower() not in {".zip", ".whl"}:
        return
    if not zipfile.is_zipfile(path):
        return
    with zipfile.ZipFile(path) as archive:
        for member in archive.namelist():
            member_bytes = archive.read(member)
            for label, needle in needles:
                if needle in member_bytes:
                    leaks.append(f"  {rel}!{member}: matched {label}")
                    return
