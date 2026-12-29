"""Pure domain package for output self-check reconciliation and size-budget tier decisions."""

from __future__ import annotations

from report_to_wechat.domain.self_check.budget_tier import (
    LIMIT_BYTES,
    PNG_INFLATION_DIVISOR,
    SLIDE_WIDTH_TIERS,
    TARGET_BYTES,
    BudgetTierAction,
    BudgetTierDecision,
    SizeBudgetSnapshot,
    can_early_abort_tier,
    decide_tier_action,
    format_size_mb,
    optimized_lower_bound_bytes,
    oversize_warning,
)
from report_to_wechat.domain.self_check.reconcile import (
    CAPTION_RE,
    MIN_ENVELOPE_KEY_LEN,
    SOURCE_LINE_RE,
    CaptionNumbers,
    PptxSlideCounts,
    SelfCheckOutcome,
    TextEnvelopeInput,
    compare_caption_numbers,
    compare_text_envelope,
    extract_caption_numbers,
    loose_key,
    reconcile_slide_pages,
)

__all__ = [
    "CAPTION_RE",
    "LIMIT_BYTES",
    "MIN_ENVELOPE_KEY_LEN",
    "PNG_INFLATION_DIVISOR",
    "SLIDE_WIDTH_TIERS",
    "SOURCE_LINE_RE",
    "TARGET_BYTES",
    "BudgetTierAction",
    "BudgetTierDecision",
    "CaptionNumbers",
    "PptxSlideCounts",
    "SelfCheckOutcome",
    "SizeBudgetSnapshot",
    "TextEnvelopeInput",
    "can_early_abort_tier",
    "compare_caption_numbers",
    "compare_text_envelope",
    "decide_tier_action",
    "extract_caption_numbers",
    "format_size_mb",
    "loose_key",
    "optimized_lower_bound_bytes",
    "oversize_warning",
    "reconcile_slide_pages",
]
