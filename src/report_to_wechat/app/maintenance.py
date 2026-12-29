"""Maintenance bundle export and console-aware CLI argument parser.

Reuses `packaging/build_meta.py::collect_maintenance_files` (loaded by file path
so PyPI's `packaging` package never shadows the repo's `packaging/` directory)
so exported source bundles include `src/`, `shell/`, `packaging/`, and public
docs without any PyInstaller `_MEIPASS` dependency.
"""

from __future__ import annotations

import argparse
import importlib.util
import shutil
import sys
from collections.abc import Callable, Sequence
from pathlib import Path
from typing import NoReturn, Protocol, override, runtime_checkable

from report_to_wechat.app.workbench.environment import resolve_packaged_resources_dir

CONSOLE_FLAGS: frozenset[str] = frozenset(
    {"-h", "--help", "/?", "-V", "--version", "--export-maintenance"}
)


@runtime_checkable
class _CollectMaintenanceFn(Protocol):
    def __call__(self, workspace: Path) -> list[str]: ...


def wants_console(argv: Sequence[str]) -> bool:
    """Return True when CLI args request terminal output (`--help`, `--version`, etc.)."""
    return any(
        arg in CONSOLE_FLAGS or arg.startswith("--export-maintenance=")
        for arg in argv[1:]
    )


class ConsoleArgumentParser(argparse.ArgumentParser):
    """`ArgumentParser` that attaches a parent console before printing usage errors."""

    def __init__(
        self,
        *,
        prog: str | None = None,
        description: str | None = None,
        epilog: str | None = None,
        on_error_attach: Callable[[], object] | None = None,
    ) -> None:
        self._on_error_attach = on_error_attach
        super().__init__(prog=prog, description=description, epilog=epilog)

    @override
    def error(self, message: str) -> NoReturn:
        if self._on_error_attach is not None:
            self._on_error_attach()
        super().error(message)


def resolve_workspace_root() -> Path:
    """Resolve repository workspace root from the installed package location."""
    return Path(__file__).resolve().parents[3]


def resolve_bundle_root(engine_root: Path | None = None) -> Path | None:
    """Return pre-packaged `maintenance/` directory when running from a bundle, else None."""
    resources = resolve_packaged_resources_dir(engine_root)
    if resources is not None:
        candidate = resources / "maintenance"
        if candidate.is_dir():
            return candidate
    return None


def _load_maintenance_collector(workspace: Path) -> _CollectMaintenanceFn:
    meta_path = workspace / "packaging" / "build_meta.py"
    spec = importlib.util.spec_from_file_location("_r2wx_build_meta", meta_path)
    if spec is None or spec.loader is None:
        raise RuntimeError(f"Cannot load maintenance inventory from {meta_path}")
    module = importlib.util.module_from_spec(spec)
    sys.modules[spec.name] = module
    spec.loader.exec_module(module)
    fn: object = module.__dict__.get("collect_maintenance_files")
    if not isinstance(fn, _CollectMaintenanceFn):
        raise RuntimeError(
            "collect_maintenance_files missing in packaging/build_meta.py"
        )
    return fn


def _collect_export_pairs(
    workspace: Path, bundle_root: Path | None
) -> list[tuple[Path, str]]:
    if bundle_root is not None and bundle_root.is_dir():
        return [
            (path, path.relative_to(bundle_root).as_posix())
            for path in sorted(bundle_root.rglob("*"))
            if path.is_file()
        ]
    rel_paths = _load_maintenance_collector(workspace)(workspace)
    return [(workspace / rel, rel) for rel in rel_paths if (workspace / rel).is_file()]


def export_maintenance(
    target: Path,
    *,
    workspace: Path | None = None,
    bundle_root: Path | None = None,
) -> list[str]:
    """Export the clean maintenance source bundle into an empty or non-existent `target` dir."""
    resolved_target = target.resolve()
    if resolved_target.exists() and (
        not resolved_target.is_dir() or any(resolved_target.iterdir())
    ):
        raise SystemExit(f"Target directory exists and is not empty: {resolved_target}")
    root = resolve_workspace_root() if workspace is None else workspace.resolve()
    pairs = _collect_export_pairs(root, bundle_root)
    for source, rel in pairs:
        dest = resolved_target / rel
        dest.parent.mkdir(parents=True, exist_ok=True)
        shutil.copyfile(source, dest)
    return [rel for _, rel in pairs]
