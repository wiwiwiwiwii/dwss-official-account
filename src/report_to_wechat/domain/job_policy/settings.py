"""Persisted user settings schema, defaults, and strict job-input validation."""

from __future__ import annotations

from collections.abc import Mapping
from dataclasses import dataclass

DEFAULT_TITLE_PREFIX = "【东吴商社】"
DEFAULT_SUBTITLE_SEP = " | "
DEFAULT_TYPE_SEP = "："

MAX_PREFIX_LEN = 100
MAX_SEP_LEN = 10

LINE_BREAK_CHARS = "\r\n\v\f\x1c\x1d\x1e\x85\u2028\u2029"

SETTINGS_KEYS: tuple[str, ...] = (
    "title_prefix",
    "forecast_tables",
    "title_include_subtitle",
    "title_subtitle_sep",
    "title_include_type",
    "title_type_sep",
)


@dataclass(frozen=True, slots=True)
class UserSettings:
    """The 6 persisted workbench preferences."""

    title_prefix: str = DEFAULT_TITLE_PREFIX
    forecast_tables: bool = False
    title_include_subtitle: bool = True
    title_subtitle_sep: str = DEFAULT_SUBTITLE_SEP
    title_include_type: bool = True
    title_type_sep: str = DEFAULT_TYPE_SEP

    def to_dict(self) -> dict[str, str | bool]:
        """Serialize all 6 persisted settings keys to a JSON-compatible dictionary."""
        return {
            "title_prefix": self.title_prefix,
            "forecast_tables": self.forecast_tables,
            "title_include_subtitle": self.title_include_subtitle,
            "title_subtitle_sep": self.title_subtitle_sep,
            "title_include_type": self.title_include_type,
            "title_type_sep": self.title_type_sep,
        }


def is_valid_single_line(value: object) -> bool:
    """Return True iff ``value`` is a UTF-8 encodable string with no line-break characters."""
    if not isinstance(value, str) or any(ch in LINE_BREAK_CHARS for ch in value):
        return False
    try:
        value.encode("utf-8")
    except UnicodeEncodeError:
        return False
    return True


def validate_separator(value: object, default: str) -> str:
    """Return ``value`` if it is a valid single-line separator (<= 10 chars), else ``default``."""
    if (
        not isinstance(value, str)
        or not is_valid_single_line(value)
        or len(value) > MAX_SEP_LEN
    ):
        return default
    return value


def parse_user_settings(raw: Mapping[str, object] | None) -> UserSettings:
    """Parse a raw persisted settings mapping into ``UserSettings``, defaulting invalid fields."""
    data: Mapping[str, object] = raw if raw is not None else {}
    raw_prefix = data.get("title_prefix")
    prefix = (
        raw_prefix
        if isinstance(raw_prefix, str)
        and is_valid_single_line(raw_prefix)
        and len(raw_prefix) <= MAX_PREFIX_LEN
        else DEFAULT_TITLE_PREFIX
    )
    return UserSettings(
        title_prefix=prefix,
        forecast_tables=data.get("forecast_tables") is True,
        title_include_subtitle=data.get("title_include_subtitle") is not False,
        title_subtitle_sep=validate_separator(
            data.get("title_subtitle_sep"), DEFAULT_SUBTITLE_SEP
        ),
        title_include_type=data.get("title_include_type") is not False,
        title_type_sep=validate_separator(data.get("title_type_sep"), DEFAULT_TYPE_SEP),
    )


def validate_bool_field(
    raw: Mapping[str, object],
    key: str,
    *,
    default: bool,
    error_message: str,
) -> bool:
    """Validate an optional boolean field in a job request payload."""
    if key not in raw:
        return default
    value = raw[key]
    if not isinstance(value, bool):
        raise ValueError(error_message)
    return value


def _validate_sep_field(raw: Mapping[str, object], key: str, *, default: str) -> str:
    if key not in raw:
        return default
    value = raw[key]
    if (
        not isinstance(value, str)
        or not is_valid_single_line(value)
        or len(value) > MAX_SEP_LEN
    ):
        raise ValueError("标题分隔符须为10字以内的单行文字。")
    return value


def validate_job_settings_input(raw: Mapping[str, object]) -> UserSettings:
    """Strictly validate settings fields supplied in a job creation request.

    Raises ``ValueError`` with user-facing messages on invalid types or lengths.
    """
    raw_prefix = raw.get("title_prefix", DEFAULT_TITLE_PREFIX)
    if (
        not isinstance(raw_prefix, str)
        or not is_valid_single_line(raw_prefix)
        or len(raw_prefix) > MAX_PREFIX_LEN
    ):
        raise ValueError("标题前缀须为100字以内的单行文字。")
    forecast_tables = validate_bool_field(
        raw,
        "forecast_tables",
        default=False,
        error_message="盈利预测三表开关必须是布尔值。",
    )
    include_subtitle = validate_bool_field(
        raw,
        "title_include_subtitle",
        default=True,
        error_message="标题开关必须是布尔值。",
    )
    include_type = validate_bool_field(
        raw,
        "title_include_type",
        default=True,
        error_message="标题开关必须是布尔值。",
    )
    subtitle_sep = _validate_sep_field(
        raw, "title_subtitle_sep", default=DEFAULT_SUBTITLE_SEP
    )
    type_sep = _validate_sep_field(raw, "title_type_sep", default=DEFAULT_TYPE_SEP)
    return UserSettings(
        title_prefix=raw_prefix.strip(),
        forecast_tables=forecast_tables,
        title_include_subtitle=include_subtitle,
        title_subtitle_sep=subtitle_sep,
        title_include_type=include_type,
        title_type_sep=type_sep,
    )
