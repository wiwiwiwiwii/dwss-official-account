"""Pure config deep-merge, WeChat font-stack enforcement, and image PPI validation."""

from __future__ import annotations

from collections.abc import Mapping
import re

from report_to_wechat.domain.wechat_style.defaults import (
    DEFAULT_IMAGE_PPI,
    FONT_FAMILY_CONFIG_KEYS,
    MAX_IMAGE_PPI,
    MIN_IMAGE_PPI,
    VALID_CONVERSION_MODES,
    WECHAT_FONT_FAMILY,
    WECHAT_FONT_FAMILY_PREFIX,
    ConfigMapping,
    JsonValue,
    build_default_body_config,
    build_default_summary_config,
    copy_json_value,
)


class StyleConfigError(ValueError):
    """Raised when conversion style configuration or image PPI is invalid."""


def deep_merge_config(
    base: Mapping[str, JsonValue],
    override: Mapping[str, JsonValue],
) -> ConfigMapping:
    """Recursively deep-copy and merge two JSON config mappings without mutating either input."""
    merged: ConfigMapping = {k: copy_json_value(v) for k, v in base.items()}
    for key, value in override.items():
        existing = merged.get(key)
        if isinstance(value, dict) and isinstance(existing, dict):
            merged[key] = deep_merge_config(existing, value)
        else:
            merged[key] = copy_json_value(value)
    return merged


def normalize_font_family(value: str) -> str:
    """Strip quotes and collapse whitespace to match WeChat layout checker normalization."""
    return re.sub(r"\s+", " ", re.sub(r"[\"']", "", value)).strip()


def enforce_wechat_font_family(cfg: Mapping[str, JsonValue]) -> ConfigMapping:
    """Return a copy of ``cfg`` with non-compliant font stacks reset to ``WECHAT_FONT_FAMILY``."""
    result: ConfigMapping = {k: copy_json_value(v) for k, v in cfg.items()}
    for section, key in FONT_FAMILY_CONFIG_KEYS:
        block = result.get(section)
        if not isinstance(block, dict) or key not in block:
            continue
        current = str(block[key])
        if not normalize_font_family(current).startswith(WECHAT_FONT_FAMILY_PREFIX):
            block[key] = WECHAT_FONT_FAMILY
    return result


def load_merged_config_data(
    mode: str,
    *,
    base_data: Mapping[str, JsonValue] | None = None,
    mode_data: Mapping[str, JsonValue] | None = None,
) -> ConfigMapping:
    """Build a fresh merged config dict for ``summary`` / ``body`` / ``weekly`` from raw dicts.

    Applies mode defaults -> optional ``base_data`` -> optional ``mode_data``, stamps ``_mode``,
    and enforces ``WECHAT_FONT_FAMILY``. Raises ``StyleConfigError`` for unknown modes.
    """
    if mode not in VALID_CONVERSION_MODES:
        raise StyleConfigError(f"Unknown conversion mode: {mode}")
    cfg = (
        build_default_summary_config()
        if mode == "summary"
        else build_default_body_config()
    )
    if base_data is not None:
        cfg = deep_merge_config(cfg, base_data)
    if mode_data is not None:
        cfg = deep_merge_config(cfg, mode_data)
    cfg["_mode"] = mode
    return enforce_wechat_font_family(cfg)


def validate_image_ppi(cfg: Mapping[str, JsonValue]) -> int:
    """Validate ``output.image_pixels_per_inch`` (0 to disable, or integer in 19..480).

    Raises ``StyleConfigError`` on missing ``output`` section or out-of-range/non-integer values.
    """
    out = cfg.get("output")
    if not isinstance(out, dict):
        raise StyleConfigError(
            "config 'output' section is missing or not a JSON object."
        )
    raw = out.get("image_pixels_per_inch", DEFAULT_IMAGE_PPI)
    if isinstance(raw, bool) or not isinstance(raw, (int, float)):
        raise StyleConfigError(
            f"output.image_pixels_per_inch must be an integer, got {raw!r}."
        )
    if isinstance(raw, float) and not raw.is_integer():
        raise StyleConfigError(
            f"output.image_pixels_per_inch must be a whole number, got {raw!r}."
        )
    val = int(raw)
    if val == 0:
        return 0
    if val < MIN_IMAGE_PPI or val > MAX_IMAGE_PPI:
        raise StyleConfigError(
            f"output.image_pixels_per_inch must be 0 (disable) or 19..480, got {val}."
        )
    return val
