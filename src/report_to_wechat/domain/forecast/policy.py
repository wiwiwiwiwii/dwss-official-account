"""Pure forecast problem-block filtering and summary+forecast metadata policies."""

from __future__ import annotations

import re
from collections.abc import Sequence
from dataclasses import dataclass

from report_to_wechat.domain.forecast.locator import (
    FORECAST_KEYWORD,
    ForecastBlock,
    is_forecast_name_like,
    is_forecast_note_like,
    validate_forecast_images,
)


@dataclass(frozen=True)
class RenderProblem:
    """A lost-image or block-render issue recorded by the cleaner with its block index."""

    block_index: int
    message: str


@dataclass(frozen=True)
class RenderedBlockText:
    """Plain text of a rendered block paired with its original source block index."""

    block_index: int
    text: str


def find_forecast_problem_start(
    block_texts: Sequence[RenderedBlockText],
) -> int | None:
    """Locate the earliest text-only heading candidate index for conservative problem filtering."""
    for entry in block_texts:
        compact = re.sub(r"\s+", "", entry.text)
        if not compact.endswith(FORECAST_KEYWORD) or is_forecast_note_like(compact):
            continue
        if is_forecast_name_like(compact[: -len(FORECAST_KEYWORD)]):
            return entry.block_index
    return None


def filter_forecast_tail_problems(
    problems: Sequence[RenderProblem],
    block_texts: Sequence[RenderedBlockText],
) -> tuple[str, ...]:
    """Filter render problems falling at or after the forecast heading; fail closed if unlocated."""
    if not problems:
        return ()
    start = find_forecast_problem_start(block_texts)
    if start is None:
        return tuple(problem.message for problem in problems)
    return tuple(
        problem.message for problem in problems if problem.block_index >= start
    )


def validate_forecast_pass(
    problems: Sequence[RenderProblem],
    block_texts: Sequence[RenderedBlockText],
    extracted_blocks: Sequence[ForecastBlock],
) -> str | None:
    """Validate a comment+forecast pass; return an abort message if incomplete, else None."""
    tail_problems = filter_forecast_tail_problems(problems, block_texts)
    if tail_problems:
        return f"三表区块的转换有内容丢失，为免附上残缺的三表而放弃：{tail_problems[0]}"
    return validate_forecast_images(extracted_blocks)


def wants_forecast_append(modes: Sequence[str], *, forecast_tables: bool) -> bool:
    """Return True when comment-only mode requests appending trailing 3-tables."""
    return forecast_tables and list(modes) == ["summary"]


def wants_forecast_strip(modes: Sequence[str], *, forecast_tables: bool) -> bool:
    """Return True when body mode omits trailing 3-tables by default."""
    return "body" in modes and not forecast_tables


def plan_word_steps(
    modes: Sequence[str],
    *,
    forecast_append: bool,
    needs_word: bool = True,
) -> int:
    """Return total planned [STEP] count for a Word conversion job."""
    base = 3 if needs_word else 2
    return base + len(modes) + (1 if forecast_append else 0)


def format_modes_line(
    modes: Sequence[str],
    *,
    forecast_append: bool,
    summary_xml: bool = False,
    toc_word: bool = False,
) -> str:
    """Format the worker `[modes]` control line, mapping XML summary, TOC Word, and forecast."""
    mapped = [
        "summary_xml" if (summary_xml and mode == "summary") else mode for mode in modes
    ]
    if forecast_append:
        mapped.append("forecast")
    elif toc_word:
        mapped.append("toc_word")
    return "[modes] " + ",".join(mapped)


def word_self_check_hint(
    modes: Sequence[str],
    *,
    checks_ran: bool,
    forecast_appended: bool = False,
) -> str:
    """Return the grey info-bar hint when no automated self-check summary is available."""
    if not any(mode in modes for mode in ("body", "weekly")):
        if forecast_appended:
            return "确认摘要文字与三表后复制到公众号编辑器"
        return "点评摘要不含图表，确认文字内容后复制到公众号编辑器"
    if not checks_ran:
        return "未能自动对账图表与文字，请人工核对后复制到公众号编辑器"
    return ""
