"""Pure size-budget tier decision helpers (Opus 5.6 Decision 5 A-2)."""

from __future__ import annotations

import math
from dataclasses import dataclass
from enum import Enum

TARGET_BYTES = 9 * 1024 * 1024
LIMIT_BYTES = 10 * 1024 * 1024
PNG_INFLATION_DIVISOR = 1.15
SLIDE_WIDTH_TIERS: tuple[int, ...] = (1600, 1280, 1080)


class BudgetTierAction(Enum):
    """Next action for a slide rendering width tier under the 9 MB target budget."""

    ACCEPT = "accept"
    REOPTIMIZE_PNG = "reoptimize_png"
    DOWNGRADE_TIER = "downgrade_tier"
    KEEP_FINAL_TIER = "keep_final_tier"


@dataclass(frozen=True)
class SizeBudgetSnapshot:
    """Byte breakdown of a rendered slide width tier for budget decisioning."""

    jpeg_bytes: int
    png_bytes: int
    total_bytes: int
    target_bytes: int = TARGET_BYTES
    png_inflation_divisor: float = PNG_INFLATION_DIVISOR
    is_final_tier: bool = False

    def __post_init__(self) -> None:
        _validate_non_negative(self.jpeg_bytes, "jpeg_bytes")
        _validate_non_negative(self.png_bytes, "png_bytes")
        _validate_non_negative(self.total_bytes, "total_bytes")
        _validate_positive_int(self.target_bytes, "target_bytes")
        _validate_positive_divisor(self.png_inflation_divisor)


@dataclass(frozen=True)
class BudgetTierDecision:
    """Pure decision telling the slide pipeline whether to accept, re-optimize PNG, or downgrade."""

    action: BudgetTierAction
    lower_bound_bytes: float
    skip_png_reoptimize: bool
    early_abort: bool


def _validate_non_negative(value: int, name: str) -> None:
    if value < 0:
        raise ValueError(f"{name} must be non-negative")


def _validate_positive_int(value: int, name: str) -> None:
    if value <= 0:
        raise ValueError(f"{name} must be positive")


def _validate_positive_divisor(divisor: float) -> None:
    if not math.isfinite(divisor) or divisor <= 0.0:
        raise ValueError("png_inflation_divisor must be a positive finite number")


def format_size_mb(size_bytes: int) -> str:
    """Format byte count in binary megabytes (MiB) to one decimal place."""
    return f"{size_bytes / (1024 * 1024):.1f} MB"


def oversize_warning(
    html_bytes: int,
    *,
    limit_bytes: int = LIMIT_BYTES,
) -> str | None:
    """Return the WeChat 10 MB oversize warning line when html_bytes exceeds limit_bytes."""
    if html_bytes <= limit_bytes:
        return None
    return (
        f"[warn] 成品 {format_size_mb(html_bytes)}，超过公众号编辑器 10 MB 上限，"
        "粘贴可能被拒；建议拆成两篇或删减图片"
    )


def optimized_lower_bound_bytes(
    jpeg_bytes: int,
    png_bytes: int,
    *,
    png_inflation_divisor: float = PNG_INFLATION_DIVISOR,
) -> float:
    """Compute optimistic post-`optimize=True` lower bound: jpeg_bytes + png_bytes / divisor."""
    _validate_non_negative(jpeg_bytes, "jpeg_bytes")
    _validate_non_negative(png_bytes, "png_bytes")
    _validate_positive_divisor(png_inflation_divisor)
    return jpeg_bytes + png_bytes / png_inflation_divisor


def can_early_abort_tier(
    jpeg_bytes: int,
    png_bytes: int,
    *,
    target_bytes: int = TARGET_BYTES,
    png_inflation_divisor: float = PNG_INFLATION_DIVISOR,
) -> bool:
    """Return True when accumulated bytes already prove an intermediate tier cannot fit target."""
    _validate_positive_int(target_bytes, "target_bytes")
    lower_bound = optimized_lower_bound_bytes(
        jpeg_bytes,
        png_bytes,
        png_inflation_divisor=png_inflation_divisor,
    )
    return lower_bound > target_bytes


def decide_tier_action(snapshot: SizeBudgetSnapshot) -> BudgetTierDecision:
    """Decide whether to accept a tier, re-optimize PNGs with optimize=True, or skip to next tier."""
    lower_bound = optimized_lower_bound_bytes(
        snapshot.jpeg_bytes,
        snapshot.png_bytes,
        png_inflation_divisor=snapshot.png_inflation_divisor,
    )
    if snapshot.total_bytes <= snapshot.target_bytes:
        return BudgetTierDecision(
            action=BudgetTierAction.ACCEPT,
            lower_bound_bytes=lower_bound,
            skip_png_reoptimize=True,
            early_abort=False,
        )
    exceeds_lower_bound = lower_bound > snapshot.target_bytes
    if snapshot.png_bytes > 0 and (snapshot.is_final_tier or not exceeds_lower_bound):
        return BudgetTierDecision(
            action=BudgetTierAction.REOPTIMIZE_PNG,
            lower_bound_bytes=lower_bound,
            skip_png_reoptimize=False,
            early_abort=False,
        )
    if not snapshot.is_final_tier:
        return BudgetTierDecision(
            action=BudgetTierAction.DOWNGRADE_TIER,
            lower_bound_bytes=lower_bound,
            skip_png_reoptimize=True,
            early_abort=exceeds_lower_bound,
        )
    return BudgetTierDecision(
        action=BudgetTierAction.KEEP_FINAL_TIER,
        lower_bound_bytes=lower_bound,
        skip_png_reoptimize=True,
        early_abort=False,
    )
