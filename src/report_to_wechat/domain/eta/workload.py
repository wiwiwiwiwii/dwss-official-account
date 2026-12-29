"""Pure workload feature extraction, step role mapping, and job ETA planning."""

from __future__ import annotations

import json
import math
from collections.abc import Mapping, Sequence
from typing import assert_never

from report_to_wechat.domain.eta.models import (
    AUTO_MODE,
    DEFAULT_ETA_PROFILE,
    ETA_BUDGET_ROLES,
    ETA_LEVELS,
    ETA_ROLE_TYPE,
    SLIDE_SUFFIXES,
    WORD_BUDGET_CANDIDATE_WORK_S,
    BudgetStep,
    EtaBucket,
    EtaItemSnapshot,
    EtaPlan,
    EtaProfile,
    SlidesBudgetStep,
    WordBudgetStep,
    WordGenericStep,
    WorkloadSpec,
)


def _file_suffix(name: str) -> str:
    leaf = name.rsplit("/", 1)[-1].rsplit("\\", 1)[-1]
    dot = leaf.rfind(".")
    if dot <= 0 or dot == len(leaf) - 1:
        return ""
    return leaf[dot:].lower()


def _non_negative_float(
    stats: Mapping[str, object],
    key: str,
    *,
    required: bool = False,
) -> float:
    value = stats.get(key)
    if value is None and not required:
        return 0.0
    if isinstance(value, bool) or not isinstance(value, (int, float)):
        raise ValueError(key)
    number = float(value)
    if not math.isfinite(number) or number < 0.0:
        raise ValueError(key)
    return number


def _extract_slide_features(stats: Mapping[str, object]) -> dict[str, float] | None:
    pages = stats.get("pages")
    size = stats.get("size")
    if type(pages) is not int or pages < 1:
        return None
    if type(size) is not int or size < 0:
        return None
    try:
        return {"pages": float(pages), "size_mb": float(size) / 1e6, "toc": 0.0}
    except OverflowError:
        return None


def extract_features_from_mapping(
    stats: Mapping[str, object] | None,
    *,
    toc: bool = True,
) -> dict[str, float] | None:
    """Convert raw document/slide stats dict into workload model features."""
    if stats is None:
        return None
    if stats.get("kind") in ("ppt", "pdf"):
        return _extract_slide_features(stats)
    try:
        size = _non_negative_float(stats, "size", required=True)
        media_bytes = _non_negative_float(stats, "media_bytes", required=True)
        chars = _non_negative_float(stats, "chars", required=True)
        return {
            "text_mb": max(0.0, size - media_bytes) / 1e6,
            "media": _non_negative_float(stats, "media_count"),
            "media_mb": media_bytes / 1e6,
            "paragraphs": _non_negative_float(stats, "paragraphs"),
            "tables": _non_negative_float(stats, "tables"),
            "chars": chars / 1e4,
            "pages": _non_negative_float(stats, "pages"),
            "charts": _non_negative_float(stats, "charts"),
            "charts_local": _non_negative_float(stats, "charts_local"),
            "embeddings": _non_negative_float(stats, "embeddings"),
            "summary_chars": _non_negative_float(stats, "summary_chars") / 100.0,
            "summary_control": _non_negative_float(stats, "summary_control"),
            "toc": 1.0 if toc else 0.0,
            "toc_chars": chars / 1e4 if toc else 0.0,
        }
    except (ValueError, OverflowError):
        return None


def _xml_summary_roles(mode_list: Sequence[str]) -> tuple[str, ...]:
    middle = [mode for mode in ("summary_xml", "body", "weekly") if mode in mode_list]
    trailing = ["forecast"] if "forecast" in mode_list else []
    if middle == ["summary_xml"] and not trailing and "toc_word" not in mode_list:
        return ("pre", "load", "summary_xml", "merge")
    return tuple(["pre", "word", "load", *middle, *trailing, "merge"])


def roles_for_modes(modes: Sequence[str]) -> tuple[str, ...]:
    """Map conversion mode list to ordered ETA step roles."""
    mode_list = list(modes)
    if mode_list == ["slides-ppt"]:
        return ("pre", "slides_export", "slides_render", "slides_merge")
    if mode_list == ["slides-pdf"]:
        return ("pre", "slides_open", "slides_render", "slides_merge")
    if "summary_xml" in mode_list:
        return _xml_summary_roles(mode_list)
    summary_role = "summary" if "body" in mode_list else "summary_only"
    middle = [
        summary_role if mode == "summary" else mode
        for mode in ("summary", "body", "weekly")
        if mode in mode_list
    ]
    trailing = ["forecast"] if "forecast" in mode_list else []
    return tuple(["pre", "word", "load", *middle, *trailing, "merge"])


def plan_bucket(plan: EtaPlan) -> EtaBucket:
    """Classify an ETA plan into the `'slides'` or `'word'` speed-factor bucket."""
    if any(role.startswith("slides_") for role in plan.roles):
        return "slides"
    return "word"


def _resolve_workloads(
    workloads: Mapping[str, WorkloadSpec] | None,
    profile: EtaProfile | None,
) -> Mapping[str, WorkloadSpec]:
    if workloads is not None:
        return workloads
    resolved = profile if profile is not None else DEFAULT_ETA_PROFILE
    return resolved.workloads


def step_workload(
    role: str,
    features: Mapping[str, float],
    *,
    workloads: Mapping[str, WorkloadSpec] | None = None,
    profile: EtaProfile | None = None,
) -> float:
    """Compute reference-machine workload W_s(x) in seconds for one step role."""
    effective = (
        {**features, "toc": 0.0, "toc_chars": 0.0} if role == "forecast" else features
    )
    table = _resolve_workloads(workloads, profile)
    mapped = ETA_BUDGET_ROLES.get(role, role)
    spec = table[ETA_ROLE_TYPE.get(mapped, mapped)]
    log_work = spec.intercept + sum(
        coef * math.log1p(effective[name]) for name, coef in spec.coefficients
    )
    return min(3600.0, max(0.01, math.exp(log_work)))


def residual_quantile(
    role: str,
    level: float,
    *,
    residuals: Mapping[str, tuple[float, ...]] | None = None,
    profile: EtaProfile | None = None,
) -> float:
    """Look up residual ratio quantile (actual / model) for a role at a given level."""
    table = (
        residuals
        if residuals is not None
        else (profile if profile is not None else DEFAULT_ETA_PROFILE).residuals
    )
    mapped = ETA_BUDGET_ROLES.get(role, role)
    canonical = ETA_ROLE_TYPE.get(mapped, mapped)
    return table[canonical][ETA_LEVELS.index(level)]


def _parse_slides_budget(step: int, payload: dict[str, object]) -> BudgetStep | None:
    ratio = payload.get("ratio")
    if isinstance(ratio, bool) or not isinstance(ratio, (int, float)):
        return None
    if isinstance(ratio, int):
        if not 0 < ratio <= 1:
            return None
        return SlidesBudgetStep(step=step, ratio=float(ratio))
    if not math.isfinite(ratio) or not 0.0 < ratio <= 1.0:
        return None
    return SlidesBudgetStep(step=step, ratio=ratio)


def _parse_word_budget(step: int, payload: dict[str, object]) -> BudgetStep | None:
    candidates = payload.get("candidates")
    if type(candidates) is not int or candidates < 0:
        return None
    return WordBudgetStep(step=step, candidates=candidates)


def parse_budget_line(raw_json: str) -> BudgetStep | None:
    """Parse a worker `[budget] <json>` payload into a typed budget step, or None."""
    try:
        payload: object = json.loads(raw_json)
    except (ValueError, RecursionError):
        return None
    if not isinstance(payload, dict):
        return None
    step = payload.get("step")
    if type(step) is not int or step < 1:
        return None
    kind = payload.get("kind")
    if kind == "slides":
        return _parse_slides_budget(step, payload)
    if kind == "word":
        return _parse_word_budget(step, payload)
    if kind == "word_generic":
        return WordGenericStep(step=step)
    return None


def _budget_role_and_work(
    step_spec: BudgetStep,
    features: Mapping[str, float],
    workloads: Mapping[str, WorkloadSpec],
) -> tuple[str, float]:
    if isinstance(step_spec, SlidesBudgetStep):
        work = (
            step_workload("slides_render", features, workloads=workloads)
            * step_spec.ratio
        )
        return "slides_budget", max(0.01, work)
    if isinstance(step_spec, WordBudgetStep):
        work = WORD_BUDGET_CANDIDATE_WORK_S * step_spec.candidates
        return "word_budget", max(0.01, work)
    if isinstance(step_spec, WordGenericStep):
        return "word_generic", step_workload(
            "word_generic", features, workloads=workloads
        )
    assert_never(step_spec)


def _slide_mode_for_item(item: EtaItemSnapshot) -> tuple[str, ...] | None:
    suffix = _file_suffix(item.name)
    if suffix in SLIDE_SUFFIXES:
        return ("slides-pdf",) if suffix == ".pdf" else ("slides-ppt",)
    kind = item.stats.get("kind") if item.stats is not None else None
    if kind == "pdf":
        return ("slides-pdf",)
    if kind == "ppt":
        return ("slides-ppt",)
    return None


def _resolve_plan_modes(
    item: EtaItemSnapshot,
    job_modes: Sequence[str],
) -> tuple[str, ...]:
    if item.detected_modes:
        if "slides" in item.detected_modes:
            return _slide_mode_for_item(item) or ()
        return item.detected_modes
    slide_mode = _slide_mode_for_item(item)
    if slide_mode is not None:
        return slide_mode
    return tuple(mode for mode in job_modes if mode not in (AUTO_MODE, "slides"))


def _apply_budget_step(
    roles: list[str],
    works: list[float],
    step_spec: BudgetStep,
    role: str,
    work: float,
) -> None:
    if isinstance(step_spec, WordGenericStep):
        if "forecast" in roles:
            forecast_idx = roles.index("forecast")
            roles.pop(forecast_idx)
            works.pop(forecast_idx)
        if "word_generic" in roles:
            return
        if "body" in roles:
            body_idx = roles.index("body")
            roles[body_idx] = role
            works[body_idx] = work
            return
    roles.insert(step_spec.step, role)
    works.insert(step_spec.step, work)


def build_job_plan(
    item: EtaItemSnapshot,
    *,
    job_modes: Sequence[str] = (),
    workloads: Mapping[str, WorkloadSpec] | None = None,
    profile: EtaProfile | None = None,
) -> EtaPlan | None:
    """Build ordered step roles and workloads for an item, including dynamic budget steps."""
    modes = _resolve_plan_modes(item, job_modes)
    features = extract_features_from_mapping(item.stats, toc=item.toc)
    if not modes or features is None:
        return None
    table = _resolve_workloads(workloads, profile)
    roles = list(roles_for_modes(modes))
    no_toc = {**features, "toc_chars": 0.0}
    is_auto = AUTO_MODE in job_modes
    works = [
        step_workload(
            role,
            no_toc if is_auto and role == "summary_only" else features,
            workloads=table,
        )
        for role in roles
    ]
    deduped = {spec.step: spec for spec in item.budget_steps}
    for step_idx in sorted(deduped):
        step_spec = deduped[step_idx]
        role, work = _budget_role_and_work(step_spec, features, table)
        _apply_budget_step(roles, works, step_spec, role, work)
    return EtaPlan(roles=tuple(roles), workloads=tuple(works))
