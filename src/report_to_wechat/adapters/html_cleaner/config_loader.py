"""Config and asset directory resolution and mode-config loading for Word reports."""

from __future__ import annotations

import base64
import hashlib
import json
import re
from collections.abc import Mapping, Sequence
from pathlib import Path

from report_to_wechat.app.ports import ConversionError
from report_to_wechat.domain.wechat_style import (
    ConfigMapping,
    load_merged_config_data,
)

WORD_MODES: tuple[str, ...] = ("summary", "body", "weekly")
_PKG_ROOT = Path(__file__).resolve().parents[2]
_SRC_ROOT = Path(__file__).resolve().parents[3]


def resolve_configs_dir(engine_root: Path | None = None) -> Path:
    """Resolve the directory holding `base.json`, `summary.json`, `body.json`, `weekly.json`."""
    candidates = [
        *([] if engine_root is None else [engine_root / "configs"]),
        _PKG_ROOT / "configs",
        _SRC_ROOT / "configs",
    ]
    return next(
        (path for path in candidates if (path / "body.json").is_file()),
        _PKG_ROOT / "configs",
    )


def resolve_assets_dir(engine_root: Path | None = None) -> Path:
    """Resolve the directory holding `weekly-heading.png`."""
    candidates = [
        *([] if engine_root is None else [engine_root / "assets"]),
        _PKG_ROOT / "assets",
        _SRC_ROOT / "assets",
    ]
    return next(
        (path for path in candidates if (path / "weekly-heading.png").is_file()),
        _PKG_ROOT / "assets",
    )


def load_mode_config(mode: str, config_dir: Path) -> ConfigMapping:
    """Load and merge `base.json` + `<mode>.json` via `domain.wechat_style`."""
    base_path = config_dir / "base.json"
    base_data = (
        json.loads(base_path.read_text(encoding="utf-8"))
        if base_path.is_file()
        else None
    )
    mode_data = json.loads((config_dir / f"{mode}.json").read_text(encoding="utf-8"))
    return load_merged_config_data(mode, base_data=base_data, mode_data=mode_data)


def body_matching_config(config_dir: Path) -> Mapping[str, object]:
    """Return the `matching` section of `body.json`."""
    raw = load_mode_config("body", config_dir).get("matching")
    return raw if isinstance(raw, Mapping) else {}


def body_heading_style_names(matching: Mapping[str, object]) -> list[str]:
    """Collect configured level 1..3 Word heading style names."""
    names: list[str] = []
    for level in (1, 2, 3):
        raw = matching.get(f"heading_level_{level}_style_names")
        if isinstance(raw, (list, tuple)):
            names.extend(str(item).strip() for item in raw if str(item).strip())
    return names


def validate_word_modes(modes: Sequence[str], *, allow_auto: bool = False) -> list[str]:
    """Validate requested Word conversion modes; raise `ConversionError` on invalid combinations."""
    cleaned = [text for raw in modes if (text := str(raw).strip())]
    if allow_auto and cleaned == ["auto"]:
        return cleaned
    allowed = set(WORD_MODES)
    invalid = not cleaned or not set(cleaned).issubset(allowed)
    has_dups = len(set(cleaned)) != len(cleaned)
    if invalid or has_dups:
        suffix = "或 auto" if allow_auto else ""
        raise ConversionError(
            f"Word 转换模式必须是 summary、body、weekly 的非重复组合{suffix}"
        )
    if {"body", "weekly"}.issubset(cleaned):
        raise ConversionError("body 与 weekly 不能同时选择")
    return cleaned


def prepare_mode_configs(
    modes: Sequence[str],
    config_dir: Path,
    assets_dir: Path,
) -> dict[str, ConfigMapping]:
    """Load configs for validated requested modes and inline weekly heading background image."""
    validated = validate_word_modes(modes, allow_auto=False)
    configs = {
        mode: load_mode_config(mode, config_dir)
        for mode in WORD_MODES
        if mode in validated
    }
    if "weekly" in configs:
        encoded = base64.b64encode(
            (assets_dir / "weekly-heading.png").read_bytes()
        ).decode("ascii")
        weekly_out = configs["weekly"]["output"]
        if isinstance(weekly_out, dict):
            weekly_out["weekly_heading_level_1_background_image"] = (
                f"data:image/png;base64,{encoded}"
            )
    return configs


def safe_stem_ascii(path: Path) -> str:
    """Build an ASCII-safe temp filename stem for Word HTML export."""
    stem = re.sub(r"_+", "_", re.sub(r"[^A-Za-z0-9._-]+", "_", path.stem)).strip("._-")
    if stem:
        return stem[:80]
    digest = hashlib.sha1(
        str(path).encode("utf-8", errors="ignore"), usedforsecurity=False
    ).hexdigest()[:10]
    return f"doc_{digest}"
