"""Runtime detection, resource discovery, W1 dependency checks, and W11 orphan cleanup."""

from __future__ import annotations

import importlib.util
import json
import os
import shutil
import subprocess
import sys
import tempfile
import threading
from collections.abc import Callable, Mapping, Sequence
from dataclasses import dataclass, replace
from pathlib import Path

from report_to_wechat.app.ports import DependencyRow, PlatformHost
from report_to_wechat.app.workbench.state import (
    JobItemState,
    LivenessCheck,
    extract_required_packages,
)
from report_to_wechat.app.workbench.upload_store import StagedUpload, UploadStore
from report_to_wechat.domain.job_policy import (
    MAX_FILE_BYTES,
    SLIDES_MODE,
    InputFileSpec,
    PlatformCapabilities,
    UserSettings,
    ValidatedModes,
    is_supported_source,
    parse_user_settings,
    validate_batch_inputs,
    validate_bool_field,
    validate_job_settings_input,
    validate_modes,
)
from report_to_wechat.domain.titles import TitleFormatOptions
from report_to_wechat.domain.wechat_style import (
    JsonValue,
    StyleConfigError,
    load_merged_config_data,
    validate_image_ppi,
)

OFFICE_ROW_NAMES: frozenset[str] = frozenset(
    {"Microsoft Word 桌面版", "Microsoft PowerPoint 桌面版"}
)
CORE_MODES: tuple[str, ...] = ("summary", "body", "weekly")
ORPHAN_DIR_PATTERNS: tuple[str, ...] = (
    "wechat-workbench-*",
    "r2wx-uploads-*",
    "r2wx-results-*",
)


def load_user_settings(settings_file: Path) -> UserSettings:
    """Read persisted user preferences from `settings_file`."""
    try:
        raw: object = json.loads(settings_file.read_text(encoding="utf-8"))
    except (OSError, ValueError):
        return UserSettings()
    if not isinstance(raw, dict):
        return UserSettings()
    return parse_user_settings({str(k): v for k, v in raw.items()})


def save_user_settings(settings_file: Path, settings: UserSettings) -> None:
    """Atomically persist user preferences to `settings_file`."""
    try:
        settings_file.parent.mkdir(parents=True, exist_ok=True)
        temp = settings_file.with_suffix(".json.tmp")
        temp.write_text(
            json.dumps(settings.to_dict(), ensure_ascii=False), encoding="utf-8"
        )
        os.replace(temp, settings_file)
    except OSError:
        return


def persist_job_settings(
    settings_file: Path, modes: tuple[str, ...], settings: UserSettings
) -> None:
    """Persist settings for a job, preserving `forecast_tables` on slides-only runs."""
    keep_forecast = (
        load_user_settings(settings_file).forecast_tables
        if modes == (SLIDES_MODE,)
        else settings.forecast_tables
    )
    save_user_settings(settings_file, replace(settings, forecast_tables=keep_forecast))


def parse_job_request_options(
    request: dict[str, object] | object,
) -> tuple[ValidatedModes, UserSettings, bool]:
    """Validate top-level mode, settings, and TOC fields of a job creation payload."""
    if not isinstance(request, dict):
        raise ValueError("请求格式不正确。")
    raw_modes = request.get("modes")
    if not isinstance(raw_modes, list) or not all(
        isinstance(m, str) for m in raw_modes
    ):
        raise ValueError("请选择有效转换模式。")
    raw_report = request.get("report_type")
    raw_title = request.get("title_type")
    if raw_report is not None and not isinstance(raw_report, str):
        raise ValueError("请选择自动、点评、深度或周报标题样式。")
    if raw_title is not None and not isinstance(raw_title, str):
        raise ValueError("请选择自动、点评、深度或周报标题样式。")
    validated = validate_modes(raw_modes, report_type=raw_report, title_type=raw_title)
    settings = validate_job_settings_input(request)
    toc = validate_bool_field(
        request, "toc", default=False, error_message="内容目录开关必须是布尔值。"
    )
    return validated, settings, toc


def build_title_options(settings: UserSettings) -> TitleFormatOptions:
    """Convert `UserSettings` into `TitleFormatOptions`."""
    return TitleFormatOptions(
        prefix=settings.title_prefix,
        include_subtitle=settings.title_include_subtitle,
        subtitle_sep=settings.title_subtitle_sep,
        include_type=settings.title_include_type,
        type_sep=settings.title_type_sep,
    )


def resolve_path_input(
    host: PlatformHost, raw_path: object
) -> tuple[JobItemState, InputFileSpec]:
    """Validate and resolve a local filesystem path submitted in a job request."""
    if not isinstance(raw_path, str):
        raise ValueError("路径必须是文字。")
    candidate = Path(raw_path.strip().strip('"'))
    if not candidate.is_absolute() or not is_supported_source(candidate.name):
        raise ValueError(f"找不到 Word、PDF 或 PPT 文件，请检查完整路径：{candidate}")
    accessible = host.accessible_path(candidate)
    if not accessible.is_file():
        raise ValueError(f"找不到 Word、PDF 或 PPT 文件，请检查完整路径：{candidate}")
    size = accessible.stat().st_size
    if size > MAX_FILE_BYTES:
        raise ValueError(f"单个文件不能超过 100 MB：{accessible.name}")
    return (
        JobItemState(name=accessible.name, source_path=accessible),
        InputFileSpec(name=accessible.name, size_bytes=size),
    )


def _build_items_and_specs(
    host: PlatformHost,
    entries: list[Mapping[str, object]],
    claimed: Mapping[str, StagedUpload],
) -> tuple[list[JobItemState], list[InputFileSpec]]:
    items: list[JobItemState] = []
    specs: list[InputFileSpec] = []
    for entry in entries:
        if "upload" in entry:
            staged = claimed[str(entry["upload"])]
            items.append(
                JobItemState(
                    name=staged.name,
                    upload_id=staged.upload_id,
                    staged_upload_path=staged.path,
                )
            )
            specs.append(InputFileSpec(name=staged.name, size_bytes=staged.size_bytes))
        else:
            item, spec = resolve_path_input(host, entry.get("path", ""))
            items.append(item)
            specs.append(spec)
    return items, specs


@dataclass(frozen=True, slots=True)
class JobBatchPolicy:
    """Validation policy for a submitted conversion batch."""

    modes: tuple[str, ...]
    capabilities: PlatformCapabilities
    forecast_tables: bool = False
    include_toc: bool = False


def claim_and_validate_job_inputs(
    raw_inputs: object,
    policy: JobBatchPolicy,
    *,
    host: PlatformHost,
    upload_store: UploadStore,
) -> tuple[list[JobItemState], list[str]]:
    """Atomically claim unique staged uploads, resolve local paths, and validate the batch."""
    if not isinstance(raw_inputs, list) or not raw_inputs:
        raise ValueError("每批请选择 1 至 30 个 Word、PDF 或 PPT 文件。")
    entries: list[Mapping[str, object]] = []
    upload_ids: list[str] = []
    for entry in raw_inputs:
        if not isinstance(entry, dict):
            raise ValueError("文件输入格式不正确。")
        entries.append(entry)
        if "upload" in entry:
            uid = entry.get("upload")
            if not isinstance(uid, str) or not uid:
                raise ValueError("上传已过期，请重新添加文件。")
            upload_ids.append(uid)
    claimed = upload_store.claim_many(upload_ids) if upload_ids else {}
    try:
        items, specs = _build_items_and_specs(host, entries, claimed)
        validate_batch_inputs(
            specs,
            policy.modes,
            capabilities=policy.capabilities,
            forecast_tables=policy.forecast_tables,
            include_toc=policy.include_toc,
        )
        return items, upload_ids
    except Exception:
        upload_store.unclaim_many(upload_ids)
        raise


def missing_installable_packages(rows: list[dict[str, str | bool]]) -> list[str]:
    """Extract package names that are installable and currently missing."""
    return [
        str(row["name"]) for row in rows if row.get("installable") and not row.get("ok")
    ]


def capabilities_from_dependency_rows(
    rows: Sequence[dict[str, str | bool]],
    *,
    default_word_installed: bool | Callable[[], bool],
) -> PlatformCapabilities:
    """Derive effective Office availability from cached dependency inspection rows."""
    word_ok: bool | None = None
    ppt_ok: bool | None = None
    for row in rows:
        needed = row.get("needed_for")
        if needed == "word":
            word_ok = bool(row.get("ok"))
        elif needed == "ppt":
            ppt_ok = bool(row.get("ok"))
    resolved_word = (
        (
            default_word_installed()
            if callable(default_word_installed)
            else default_word_installed
        )
        if word_ok is None
        else word_ok
    )
    return PlatformCapabilities(
        word_installed=resolved_word,
        powerpoint_supported=True if ppt_ok is None else ppt_ok,
    )


def _packaged_resource_candidates(engine_root: Path | None) -> list[Path]:
    bases: list[Path] = []
    if engine_root is not None:
        resolved = engine_root.resolve()
        bases.extend([resolved, resolved.parent, resolved.parent.parent])
    pkg_root = Path(__file__).resolve().parents[2]
    bases.extend([pkg_root, pkg_root.parent, pkg_root.parent.parent])
    seen: set[Path] = set()
    ordered: list[Path] = []
    for cand in bases:
        if cand not in seen:
            seen.add(cand)
            ordered.append(cand)
    return ordered


def resolve_packaged_resources_dir(engine_root: Path | None = None) -> Path | None:
    """Locate packaged resources directory holding `bundled.json` or `maintenance/`."""
    raw_env = os.environ.get("R2WX_RESOURCES_DIR", "").strip()
    if raw_env:
        env_dir = Path(raw_env).expanduser().resolve()
        if env_dir.is_dir():
            return env_dir
    for candidate in _packaged_resource_candidates(engine_root):
        if (candidate / "bundled.json").is_file() or (
            candidate / "maintenance"
        ).is_dir():
            return candidate
    return None


def is_bundled_runtime(engine_root: Path) -> bool:
    """Detect packaged runtime via `R2WX_BUNDLED=1` or sibling `bundled.json` (no `sys.frozen`)."""
    if os.environ.get("R2WX_BUNDLED") == "1":
        return True
    resources = resolve_packaged_resources_dir(engine_root)
    return resources is not None and (resources / "bundled.json").is_file()


def resolve_engine_root(explicit: Path | None = None) -> Path:
    """Resolve directory holding `configs/` and `assets/`."""
    if explicit is not None:
        return explicit.resolve()
    pkg_root = Path(__file__).resolve().parents[2]
    if (pkg_root / "configs").is_dir():
        return pkg_root
    src_root = Path(__file__).resolve().parents[3]
    if (src_root / "configs").is_dir():
        return src_root
    return pkg_root


def resolve_resource_file(engine_root: Path, relative: str) -> Path:
    """Resolve a static web or asset file under `engine_root`, package root, or legacy `src/`."""
    candidates = (
        engine_root / relative,
        Path(__file__).resolve().parents[2] / relative,
        Path(__file__).resolve().parents[3] / relative,
    )
    for candidate in candidates:
        if candidate.is_file():
            return candidate
    return candidates[0]


def clean_orphans(
    is_process_alive: LivenessCheck,
    *,
    temp_root: Path | None = None,
) -> int:
    """Remove stale workbench temp/upload/result directories owned by dead PIDs."""
    root = (Path(tempfile.gettempdir()) if temp_root is None else temp_root).resolve()
    removed = 0
    for pattern in ORPHAN_DIR_PATTERNS:
        for candidate in root.glob(pattern):
            if (
                candidate.is_symlink()
                or not candidate.is_dir()
                or candidate.resolve().parent != root
            ):
                continue
            if _try_remove_orphan_dir(candidate, is_process_alive):
                removed += 1
    return removed


def spawn_orphan_cleanup_thread(
    is_process_alive: LivenessCheck | None,
    extra_cleanup: Callable[[], None] | None,
    *,
    temp_root: Path | None = None,
) -> threading.Thread | None:
    """W11: spawn daemon thread removing orphaned temp dirs and platform Office orphans."""
    if is_process_alive is None and extra_cleanup is None:
        return None

    def _run() -> None:
        if is_process_alive is not None:
            clean_orphans(is_process_alive, temp_root=temp_root)
        if extra_cleanup is not None:
            try:
                extra_cleanup()
            except (OSError, RuntimeError, subprocess.SubprocessError):
                return

    thread = threading.Thread(target=_run, daemon=True)
    thread.start()
    return thread


def _try_remove_orphan_dir(candidate: Path, is_process_alive: LivenessCheck) -> bool:
    try:
        owner: object = json.loads(
            (candidate / "owner.json").read_text(encoding="utf-8")
        )
        if not isinstance(owner, dict) or owner.get("app") != "wechat-workbench":
            return False
        pid_obj = owner.get("pid")
        if not isinstance(pid_obj, int) or isinstance(pid_obj, bool):
            return False
        if not is_process_alive(pid_obj):
            shutil.rmtree(candidate)
            return True
    except (OSError, ValueError):
        return False
    return False


def _coerce_json_value(value: object) -> JsonValue:
    if value is None or isinstance(value, (bool, int, float, str)):
        return value
    if isinstance(value, list):
        return [_coerce_json_value(item) for item in value]
    if isinstance(value, dict):
        return {str(k): _coerce_json_value(v) for k, v in value.items()}
    raise ValueError(f"配置文件包含非 JSON 值：{type(value).__name__}")


def _load_json_mapping(path: Path) -> dict[str, JsonValue]:
    raw: object = json.loads(path.read_text(encoding="utf-8"))
    if not isinstance(raw, dict):
        raise ValueError(f"配置文件不是 JSON 对象：{path.name}")
    return {str(k): _coerce_json_value(v) for k, v in raw.items()}


def validate_core_configs(engine_root: Path) -> DependencyRow:
    """Validate `base.json` + 3 mode configs via pure JSON parsing (W1: zero `converter` import)."""
    try:
        configs_dir = engine_root / "configs"
        base_file = configs_dir / "base.json"
        base_raw = _load_json_mapping(base_file) if base_file.is_file() else None
        for mode in CORE_MODES:
            mode_raw = _load_json_mapping(configs_dir / f"{mode}.json")
            merged = load_merged_config_data(
                mode, base_data=base_raw, mode_data=mode_raw
            )
            validate_image_ppi(merged)
        bg = resolve_resource_file(engine_root, "assets/weekly-heading.png")
        if not bg.is_file():
            raise RuntimeError("缺少内置周报标题背景，请恢复完整程序文件。")
        return DependencyRow(
            name="转换核心与版式",
            ok=True,
            detail="摘要、深度、周报共用核心，保留三套版式",
        )
    except (OSError, ValueError, RuntimeError, StyleConfigError) as exc:
        return DependencyRow(name="转换核心与版式", ok=False, detail=str(exc))


def _check_package_spec(name: str, module: str) -> DependencyRow:
    try:
        spec = importlib.util.find_spec(module)
    except (ImportError, ValueError, ModuleNotFoundError) as exc:
        return DependencyRow(name=name, ok=False, detail=str(exc), installable=True)
    if spec is None:
        return DependencyRow(
            name=name, ok=False, detail=f"未安装模块：{module}", installable=True
        )
    return DependencyRow(name=name, ok=True, detail="已安装", installable=True)


def inspect_dependencies(
    engine_root: Path,
    host: PlatformHost,
    *,
    bundled: bool,
) -> list[dict[str, str | bool]]:
    """W1: inspect runtime dependencies without heavy `import_module` calls."""
    rows: list[DependencyRow] = []
    if not bundled:
        rows.append(
            DependencyRow("Python", True, sys.version.split()[0], installable=False)
        )
        for pkg, mod in extract_required_packages(
            platform_kind=host.platform_kind
        ).items():
            rows.append(_check_package_spec(pkg, mod))
    rows.extend(host.office_dependency_rows())
    rows.append(validate_core_configs(engine_root))
    if bundled:
        rows = [row for row in rows if row.name in OFFICE_ROW_NAMES or not row.ok]
    return [row.to_dict() for row in rows]
