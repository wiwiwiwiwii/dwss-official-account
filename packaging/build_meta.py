"""Single owner of V4.0 version naming, release asset names, and maintenance inventory."""

from __future__ import annotations

import ast
import re
from dataclasses import dataclass
from pathlib import Path

APP_DISPLAY_NAME = "报告转公众号"
APP_IDENTIFIER = "local.dwss.report-to-wechat"
GITHUB_REPO = "wiwiwiwiwii/dwss-official-account"
WINDOWS_RELEASE_ASSET = "dwss-official-account.exe"
SHELL_VERSION_MARKER_PREFIX = "R2WX_SHELL_VERSION="
PAYLOAD_FOOTER_MAGIC = b"R2WX0001"
PAYLOAD_FOOTER_FORMAT = "<8sQQ32s32s"
PAYLOAD_FOOTER_SIZE = 88

VERSION_SOURCE_REL = Path("src/report_to_wechat/__init__.py")
VERSION_PATTERN = re.compile(r"^v(\d+)\.(\d+)\.(\d+)(?: beta (\d+))?$")
STABLE_VERSION_QUAD_FOURTH = 1000

MAINTENANCE_STATIC_FILES: tuple[str, ...] = (
    "MAINTAINING.md",
    "LICENSE",
    "pyproject.toml",
    ".gitleaks.toml",
    "docs/architecture.md",
    "docs/contracts-v4.md",
    "docs/wechat-mp-official/checklist.md",
    "docs/wechat-mp-official/verify_article_structure.md",
    "docs/wechat-mp-official/LICENSE-verify-article-structure-spec.txt",
    "tests/wechat_compliance_check.py",
)

MAINTENANCE_SOURCE_TREES: tuple[str, ...] = ("src", "shell", "packaging")

SKIPPED_DIR_NAMES: frozenset[str] = frozenset(
    {
        "__pycache__",
        "target",
        "node_modules",
        ".mypy_cache",
        ".pytest_cache",
        ".ruff_cache",
        ".venv",
    }
)
SKIPPED_FILE_NAMES: frozenset[str] = frozenset({".DS_Store", "Thumbs.db"})
SKIPPED_SUFFIXES: frozenset[str] = frozenset(
    {".pyc", ".pyo", ".pyd", ".key", ".sec", ".minisign"}
)


@dataclass(frozen=True, slots=True)
class BuildMetadata:
    """Resolved release metadata derived from `APP_VERSION`."""

    version: str
    tag: str
    stem: str
    version_quad: tuple[int, int, int, int]
    app_identifier: str
    github_repo: str
    windows_asset: str
    macos_asset: str


def _parse_version_parts(version: str) -> tuple[int, int, int, int | None]:
    match = VERSION_PATTERN.fullmatch(version.strip())
    if match is None:
        raise ValueError(f"Unsupported APP_VERSION format: {version!r}")
    major, minor, patch, beta = match.groups()
    beta_num = int(beta) if beta is not None else None
    if beta_num is not None and beta_num <= 0:
        raise ValueError(f"Beta number must be positive: {version!r}")
    return int(major), int(minor), int(patch), beta_num


def read_app_version(source_path: Path) -> str:
    """Read `APP_VERSION` string literal via AST without importing the package."""
    tree = ast.parse(source_path.read_text(encoding="utf-8"), filename=str(source_path))
    for node in tree.body:
        if not isinstance(node, ast.Assign):
            continue
        has_target = any(
            isinstance(target, ast.Name) and target.id == "APP_VERSION"
            for target in node.targets
        )
        if has_target:
            value = ast.literal_eval(node.value)
            if not isinstance(value, str):
                raise ValueError("APP_VERSION must be a string literal")
            _parse_version_parts(value)
            return value
    raise ValueError(f"APP_VERSION not found in {source_path}")


def version_stem(version: str) -> str:
    """Return user-facing binary filename stem such as `报告转公众号v4_0_beta1`."""
    major, minor, patch, beta_num = _parse_version_parts(version)
    tag = f"v{major}_{minor}"
    if patch != 0:
        tag += f"_{patch}"
    if beta_num is not None:
        tag += f"_beta{beta_num}"
    return f"{APP_DISPLAY_NAME}{tag}"


def release_tag(version: str) -> str:
    """Return ASCII GitHub release tag such as `v4.0.0` or `v4.0.0-beta1`."""
    major, minor, patch, beta_num = _parse_version_parts(version)
    base = f"v{major}.{minor}.{patch}"
    return f"{base}-beta{beta_num}" if beta_num is not None else base


def version_quad(version: str) -> tuple[int, int, int, int]:
    """Return 4-part Windows `VS_VERSION_INFO` numeric tuple (stable > beta)."""
    major, minor, patch, beta_num = _parse_version_parts(version)
    if beta_num is not None:
        if beta_num >= STABLE_VERSION_QUAD_FOURTH:
            raise ValueError(
                f"Beta number must be < {STABLE_VERSION_QUAD_FOURTH} for version_quad: {version!r}"
            )
        fourth = beta_num
    else:
        fourth = STABLE_VERSION_QUAD_FOURTH
    return (major, minor, patch, fourth)


def windows_asset_filename() -> str:
    """Return the ASCII Windows release attachment filename."""
    return WINDOWS_RELEASE_ASSET


def macos_asset_filename(version: str) -> str:
    """Return the ASCII macOS arm64 release archive filename."""
    return f"dwss-official-account-{release_tag(version)}-macos-arm64.zip"


def _should_skip_tree_entry(
    rel_parts: tuple[str, ...], file_name: str, suffix: str
) -> bool:
    if SKIPPED_DIR_NAMES.intersection(rel_parts[:-1]):
        return True
    if any(part.endswith(".egg-info") for part in rel_parts[:-1]):
        return True
    if file_name in SKIPPED_FILE_NAMES:
        return True
    return suffix.lower() in SKIPPED_SUFFIXES


def _collect_tree_files(root: Path, tree_name: str) -> list[str]:
    tree_root = root / tree_name
    if not tree_root.is_dir():
        return []
    found: list[str] = []
    for candidate in sorted(tree_root.rglob("*")):
        if not candidate.is_file():
            continue
        rel_path = candidate.relative_to(root)
        if _should_skip_tree_entry(rel_path.parts, candidate.name, candidate.suffix):
            continue
        found.append(rel_path.as_posix())
    return found


def collect_maintenance_files(workspace: Path) -> list[str]:
    """Collect sorted relative POSIX paths for `--export-maintenance` including `src/`, `shell/`, `packaging/`.

    Raises ``FileNotFoundError`` when any mandatory static file or source tree is missing or empty.
    """
    root = workspace.resolve()
    missing: list[str] = []
    collected: set[str] = set()
    for rel in MAINTENANCE_STATIC_FILES:
        if (root / rel).is_file():
            collected.add(rel)
        else:
            missing.append(rel)
    for tree_name in MAINTENANCE_SOURCE_TREES:
        tree_files = _collect_tree_files(root, tree_name)
        if not tree_files:
            missing.append(f"{tree_name}/")
        else:
            collected.update(tree_files)
    if missing:
        raise FileNotFoundError(
            "Missing mandatory maintenance entries: " + ", ".join(missing)
        )
    return sorted(collected)


def load_build_metadata(workspace: Path) -> BuildMetadata:
    """Load complete `BuildMetadata` from `src/report_to_wechat/__init__.py`."""
    version = read_app_version(workspace.resolve() / VERSION_SOURCE_REL)
    return BuildMetadata(
        version=version,
        tag=release_tag(version),
        stem=version_stem(version),
        version_quad=version_quad(version),
        app_identifier=APP_IDENTIFIER,
        github_repo=GITHUB_REPO,
        windows_asset=windows_asset_filename(),
        macos_asset=macos_asset_filename(version),
    )
