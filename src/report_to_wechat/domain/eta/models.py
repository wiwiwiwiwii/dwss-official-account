"""Pure data models and per-platform calibrated workload constants for ETA estimation."""

from __future__ import annotations

import re
from collections.abc import Mapping
from dataclasses import dataclass
from types import MappingProxyType
from typing import Literal

ETA_MODEL_VERSION = 3
ETA_STORE_LIMIT_BYTES = 4096
ETA_HISTORY = 10
ETA_K_MIN = 0.2
ETA_K_MAX = 20.0
ETA_K_BOUNDS: tuple[float, float] = (ETA_K_MIN, ETA_K_MAX)
ETA_RECENCY = 0.7
ETA_COLD_K = 1.0
ETA_SHRINK = 12.0
ETA_OUTLIER = 3.0
ETA_TIER_GROWTH = 1.3
ETA_TIER_MARGIN_S = 0.5
ETA_SUMMARY_CONTROLS: tuple[str, ...] = ("报告摘要", "AUTO_SAVE_Summary")
ETA_SUB_LINE_RE = re.compile(r"^\[SUB\] (summary) (\d{1,9})/(\d{1,9})\s*$")
ETA_SUB_ROLES: frozenset[str] = frozenset(("summary", "summary_only"))
ETA_SUB_TRUST = 0.2
ETA_SUB_ENABLED = False
ETA_LEVELS: tuple[float, ...] = (0.5, 0.65, 0.8, 0.9, 0.95, 0.99)
ETA_TIER_LEVELS: tuple[float, ...] = (0.5, 0.65, 0.8, 0.9, 0.95, 0.99)
ETA_HIGH_LEVEL = 0.95
ETA_FUTURE_HIGH_LEVEL = 0.8
ETA_ROLE_TYPE: Mapping[str, str] = MappingProxyType({"forecast": "body"})
ETA_CONVERT_ROLES: frozenset[str] = frozenset(
    (
        "summary",
        "summary_only",
        "body",
        "weekly",
        "merge",
        "slides_export",
        "slides_render",
        "slides_merge",
    )
)
ETA_BUDGET_ROLES: Mapping[str, str] = MappingProxyType(
    {
        "slides_budget": "slides_render",
        "word_budget": "merge",
        "word_generic": "body",
    }
)
ETA_BAR_KNEE = 0.85
ETA_BAR_SOFT = 0.12
ETA_BAR_MID = 0.86
ETA_BAR_CAP = 0.97
ETA_BAR_TAIL = 5.0
SLIDE_SUFFIXES: frozenset[str] = frozenset((".pdf", ".ppt", ".pptx"))
AUTO_MODE = "auto"
WORD_BUDGET_CANDIDATE_WORK_S = 0.03

EtaBucket = Literal["word", "slides"]


@dataclass(frozen=True)
class WorkloadSpec:
    """Log-linear workload model specification: log(W) = intercept + sum(b * log1p(x))."""

    intercept: float
    coefficients: tuple[tuple[str, float], ...]


@dataclass(frozen=True)
class EtaProfile:
    """Immutable per-platform workload and residual calibration tables."""

    workloads: Mapping[str, WorkloadSpec]
    residuals: Mapping[str, tuple[float, ...]]

    def __post_init__(self) -> None:
        object.__setattr__(self, "workloads", MappingProxyType(dict(self.workloads)))
        object.__setattr__(self, "residuals", MappingProxyType(dict(self.residuals)))


WINDOWS_ETA_PROFILE = EtaProfile(
    workloads={
        "pre": WorkloadSpec(-0.9187, ()),
        "word": WorkloadSpec(0.382, ()),
        "load": WorkloadSpec(-6.9078, ()),
        "summary_xml": WorkloadSpec(-6.3231, ()),
        "summary": WorkloadSpec(0.0096, ()),
        "summary_only": WorkloadSpec(-1.0005, ()),
        "body": WorkloadSpec(0.3402, (("pages", 0.221), ("charts", 0.3109))),
        "weekly": WorkloadSpec(0.996, ()),
        "merge": WorkloadSpec(-3.622, (("pages", 0.1704), ("charts", 0.2825))),
        "slides_export": WorkloadSpec(0.85, (("pages", 0.416),)),
        "slides_open": WorkloadSpec(-6.3481, ()),
        "slides_render": WorkloadSpec(-1.1637, (("pages", 0.5642),)),
        "slides_merge": WorkloadSpec(-3.0306, (("size_mb", 0.0575),)),
    },
    residuals={
        "pre": (1.0, 1.009, 1.073, 1.15, 1.259, 2.457),
        "word": (1.4, 1.418, 1.44, 1.456, 1.49, 1.786),
        "load": (1.0, 1.0, 1.0, 1.0, 1.0, 1.0),
        "summary_xml": (1.0, 1.003, 1.103, 1.276, 1.393, 9.12),
        "summary": (1.0, 1.185, 1.37, 1.493, 1.554, 1.604),
        "summary_only": (1.03, 1.134, 1.227, 1.591, 1.959, 2.254),
        "body": (1.0, 1.177, 1.416, 1.608, 1.684, 2.883),
        "weekly": (1.0, 1.055, 1.15, 1.189, 1.202, 1.258),
        "merge": (1.0, 1.111, 1.394, 1.558, 1.829, 2.586),
        "slides_export": (1.074, 1.086, 1.097, 1.489, 1.941, 2.303),
        "slides_open": (1.0, 1.077, 1.154, 1.206, 1.231, 1.252),
        "slides_render": (1.0, 1.01, 1.561, 2.219, 2.254, 2.282),
        "slides_merge": (1.0, 1.027, 1.124, 1.264, 1.492, 1.673),
    },
)

MACOS_ETA_PROFILE = EtaProfile(
    workloads={
        "pre": WorkloadSpec(-1.9532, ()),
        "word": WorkloadSpec(-5.2661, ()),
        "load": WorkloadSpec(-6.9078, ()),
        "summary_xml": WorkloadSpec(-4.5735, ()),
        "summary": WorkloadSpec(0.6631, ()),
        "summary_only": WorkloadSpec(-0.7306, ()),
        "body": WorkloadSpec(1.0705, (("pages", 0.2354), ("charts", 0.2877))),
        "weekly": WorkloadSpec(1.4268, ()),
        "merge": WorkloadSpec(-4.5583, (("pages", 0.1823), ("charts", 0.405))),
        "slides_export": WorkloadSpec(-0.5313, (("pages", 0.188),)),
        "slides_open": WorkloadSpec(-6.9078, ()),
        "slides_render": WorkloadSpec(-2.9605, (("pages", 0.7203),)),
        "slides_merge": WorkloadSpec(-3.9814, ()),
    },
    residuals={
        "pre": (1.0, 1.035, 1.147, 1.321, 1.446, 1.827),
        "word": (1.0, 1.0, 1.104, 1.239, 1.443, 10.0),
        "load": (1.0, 1.0, 1.0, 1.0, 1.0, 1.0),
        "summary_xml": (2.795, 2.937, 3.149, 3.438, 3.69, 3.963),
        "summary": (1.0, 1.074, 1.148, 1.198, 1.222, 1.242),
        "summary_only": (2.417, 2.791, 3.059, 3.535, 3.888, 4.171),
        "body": (1.0, 1.135, 1.415, 1.701, 2.315, 6.482),
        "weekly": (1.0, 1.089, 1.14, 1.352, 1.556, 1.658),
        "merge": (1.0, 1.184, 1.473, 1.802, 2.252, 3.131),
        "slides_export": (1.051, 1.082, 1.242, 1.384, 1.432, 1.471),
        "slides_open": (1.0, 1.0, 1.0, 1.0, 1.0, 1.0),
        "slides_render": (1.0, 1.095, 1.397, 2.067, 2.128, 2.178),
        "slides_merge": (1.0, 1.0, 1.403, 2.343, 2.348, 2.352),
    },
)

DEFAULT_ETA_PROFILE: EtaProfile = WINDOWS_ETA_PROFILE
DEFAULT_WORKLOADS: Mapping[str, WorkloadSpec] = DEFAULT_ETA_PROFILE.workloads
DEFAULT_RESIDUALS: Mapping[str, tuple[float, ...]] = DEFAULT_ETA_PROFILE.residuals


@dataclass(frozen=True)
class EtaHistory:
    """Two-bucket machine speed-factor history separating Word and Slides runs."""

    word: tuple[float, ...] = ()
    slides: tuple[float, ...] = ()


@dataclass(frozen=True)
class SlidesBudgetStep:
    """Dynamic slide re-render step inserted when output exceeds the size target."""

    step: int
    ratio: float


@dataclass(frozen=True)
class WordBudgetStep:
    """Dynamic Word image re-compression step inserted when output exceeds the size target."""

    step: int
    candidates: int


@dataclass(frozen=True)
class WordGenericStep:
    """Dynamic generic Word fallback step inserted when primary Word conversion fails."""

    step: int


BudgetStep = SlidesBudgetStep | WordBudgetStep | WordGenericStep


@dataclass(frozen=True)
class StepArrival:
    """Server-clock timestamp recorded when a [STEP step/total] line arrives."""

    step: int
    total: int
    timestamp_s: float


@dataclass(frozen=True)
class SubProgressState:
    """Immutable state tracking [SUB] summary character progress within one step."""

    step: int
    total: int
    zero_at_s: float | None
    done: int
    updated_at_s: float | None


@dataclass(frozen=True)
class SubProgressPoint:
    """Elapsed-time sub-step progress sample used for duration extrapolation."""

    step: int
    zero_elapsed_s: float | None
    share: float
    moment_elapsed_s: float


@dataclass(frozen=True)
class EtaPlan:
    """Ordered conversion step roles and reference workloads (in seconds)."""

    roles: tuple[str, ...]
    workloads: tuple[float, ...]


@dataclass(frozen=True)
class EtaEstimate:
    """Continuous ETA estimate, upper-bound estimate, and progress ratio in [0, 0.999]."""

    total_s: float
    high_s: float
    progress: float


@dataclass(frozen=True)
class ItemEtaDisplay:
    """Display-ready ETA values (rounded up seconds and 4-decimal progress)."""

    eta_s: int
    progress: float
    high_s: int


@dataclass(frozen=True)
class EstimateOptions:
    """Optional knobs for ETA estimation."""

    sub: SubProgressPoint | None = None
    rebase: bool = True
    sub_enabled: bool = ETA_SUB_ENABLED
    profile: EtaProfile | None = None


@dataclass(frozen=True)
class EtaItemSnapshot:
    """Pure snapshot of a running or finished job item used by ETA planning and learning."""

    name: str = ""
    started_at_s: float | None = None
    stats: Mapping[str, object] | None = None
    detected_modes: tuple[str, ...] = ()
    toc: bool = True
    step_times: tuple[StepArrival, ...] = ()
    budget_steps: tuple[BudgetStep, ...] = ()
    sub_progress: SubProgressState | None = None

    def __post_init__(self) -> None:
        if self.stats is not None:
            object.__setattr__(self, "stats", MappingProxyType(dict(self.stats)))
