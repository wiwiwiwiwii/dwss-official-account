"""Pure domain package for trailing 3-table (三大财务预测表) rules and metadata."""

from __future__ import annotations

from report_to_wechat.domain.forecast.locator import (
    FORECAST_BOLD_STYLE_RE,
    FORECAST_KEYWORD,
    FORECAST_NAME_ALLOWED_RE,
    FORECAST_NAME_MAX,
    FORECAST_NOTE_RE,
    FORECAST_SOURCE_RE,
    ForecastBlock,
    is_all_text_bold,
    is_bold_element,
    is_forecast_heading,
    is_forecast_name_like,
    is_forecast_note_like,
    locate_forecast_start,
    validate_forecast_images,
)
from report_to_wechat.domain.forecast.policy import (
    RenderedBlockText,
    RenderProblem,
    filter_forecast_tail_problems,
    find_forecast_problem_start,
    format_modes_line,
    plan_word_steps,
    validate_forecast_pass,
    wants_forecast_append,
    wants_forecast_strip,
    word_self_check_hint,
)

__all__ = [
    "FORECAST_BOLD_STYLE_RE",
    "FORECAST_KEYWORD",
    "FORECAST_NAME_ALLOWED_RE",
    "FORECAST_NAME_MAX",
    "FORECAST_NOTE_RE",
    "FORECAST_SOURCE_RE",
    "ForecastBlock",
    "RenderProblem",
    "RenderedBlockText",
    "filter_forecast_tail_problems",
    "find_forecast_problem_start",
    "format_modes_line",
    "is_all_text_bold",
    "is_bold_element",
    "is_forecast_heading",
    "is_forecast_name_like",
    "is_forecast_note_like",
    "locate_forecast_start",
    "plan_word_steps",
    "validate_forecast_images",
    "validate_forecast_pass",
    "wants_forecast_append",
    "wants_forecast_strip",
    "word_self_check_hint",
]
