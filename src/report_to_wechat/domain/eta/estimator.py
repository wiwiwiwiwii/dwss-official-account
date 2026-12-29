"""Pure ETA shrinkage estimation, residual tiering, progress curve, and k learning."""

from __future__ import annotations

import math
from collections.abc import Sequence
from dataclasses import dataclass
from typing import overload

from report_to_wechat.domain.eta.models import (
    ETA_BAR_CAP,
    ETA_BAR_KNEE,
    ETA_BAR_MID,
    ETA_BAR_SOFT,
    ETA_BAR_TAIL,
    ETA_BUDGET_ROLES,
    ETA_CONVERT_ROLES,
    ETA_FUTURE_HIGH_LEVEL,
    ETA_HIGH_LEVEL,
    ETA_HISTORY,
    ETA_K_MAX,
    ETA_K_MIN,
    ETA_OUTLIER,
    ETA_ROLE_TYPE,
    ETA_SHRINK,
    ETA_SUB_LINE_RE,
    ETA_SUB_ROLES,
    ETA_SUB_TRUST,
    ETA_TIER_GROWTH,
    ETA_TIER_LEVELS,
    ETA_TIER_MARGIN_S,
    EstimateOptions,
    EtaEstimate,
    EtaHistory,
    EtaItemSnapshot,
    EtaPlan,
    EtaProfile,
    ItemEtaDisplay,
    StepArrival,
    SubProgressPoint,
    SubProgressState,
)
from report_to_wechat.domain.eta.store import append_k_history, prior_k
from report_to_wechat.domain.eta.workload import (
    build_job_plan,
    plan_bucket,
    residual_quantile,
)


@dataclass(frozen=True)
class _StepWindow:
    arrivals: tuple[float, ...]
    bounds: tuple[float, ...]
    current: int
    start_s: float
    spent_s: float


def parse_sub_line(line: str) -> tuple[int, int] | None:
    """Parse `[SUB] summary <done>/<total>` into `(done, total)` if valid, else None."""
    match = ETA_SUB_LINE_RE.match(line)
    if match is None:
        return None
    done, total = int(match.group(2)), int(match.group(3))
    if total <= 0 or done > total:
        return None
    return done, total


def record_sub_progress(
    current: SubProgressState | None,
    *,
    step: int,
    done: int,
    total: int,
    moment_s: float,
) -> SubProgressState | None:
    """Advance immutable sub-step character progress state (monotonic within a step)."""
    if total <= 0 or done < 0 or done > total:
        return current
    if current is None or current.step != step or current.total != total:
        state = SubProgressState(
            step=step, total=total, zero_at_s=None, done=0, updated_at_s=None
        )
    else:
        state = current
    if done == 0:
        zero = state.zero_at_s if state.zero_at_s is not None else moment_s
        return SubProgressState(
            step=state.step,
            total=state.total,
            zero_at_s=zero,
            done=state.done,
            updated_at_s=state.updated_at_s,
        )
    if done >= state.done:
        return SubProgressState(
            step=state.step,
            total=state.total,
            zero_at_s=state.zero_at_s,
            done=done,
            updated_at_s=moment_s,
        )
    return state


def sub_progress_point(
    state: SubProgressState | None,
    started_at_s: float,
) -> SubProgressPoint | None:
    """Project sub-step progress state into elapsed seconds from job start."""
    if state is None or state.updated_at_s is None or state.total <= 0:
        return None
    zero_elapsed = None if state.zero_at_s is None else state.zero_at_s - started_at_s
    return SubProgressPoint(
        step=state.step,
        zero_elapsed_s=zero_elapsed,
        share=min(1.0, state.done / state.total),
        moment_elapsed_s=state.updated_at_s - started_at_s,
    )


def extrapolate_sub_duration(
    sub: SubProgressPoint | None,
    *,
    current_step: int,
    role: str,
    step_start_s: float,
) -> tuple[float, float] | None:
    """Extrapolate current step duration `(duration_s, share)` from sub-step progress."""
    if sub is None or sub.step != current_step:
        return None
    if ETA_ROLE_TYPE.get(role, role) not in ETA_SUB_ROLES:
        return None
    origin = (
        sub.zero_elapsed_s
        if sub.zero_elapsed_s is not None
        and step_start_s <= sub.zero_elapsed_s <= sub.moment_elapsed_s
        else step_start_s
    )
    if sub.share <= 0.0 or sub.moment_elapsed_s <= origin:
        return None
    duration_s = (origin - step_start_s) + (sub.moment_elapsed_s - origin) / sub.share
    return duration_s, sub.share


def compute_arrivals(
    step_times: Sequence[StepArrival],
    started_at_s: float,
) -> tuple[float, ...]:
    """Compute monotonic arrival times (elapsed seconds) for contiguous steps 1..k."""
    marks: dict[int, float] = {}
    for arrival in step_times:
        marks.setdefault(arrival.step, arrival.timestamp_s - started_at_s)
    arrivals: list[float] = []
    while len(arrivals) + 1 in marks:
        previous = arrivals[-1] if arrivals else 0.0
        arrivals.append(max(marks[len(arrivals) + 1], previous))
    return tuple(arrivals)


def current_k(
    k0: float,
    plan: EtaPlan,
    bounds: Sequence[float],
    *,
    partial: tuple[int, float, float] | None = None,
) -> float:
    """Update machine speed factor k via workload-weighted log-space shrinkage toward k0."""
    numerator = ETA_SHRINK * math.log(k0)
    denominator = ETA_SHRINK
    observed: list[tuple[int, float, float]] = [
        (idx, 1.0, max(bounds[idx + 1] - bounds[idx], 0.01))
        for idx in range(len(bounds) - 1)
    ]
    if partial is not None:
        observed.append(partial)
    for idx, share, spent_s in observed:
        canonical = ETA_ROLE_TYPE.get(plan.roles[idx], plan.roles[idx])
        if canonical in ETA_CONVERT_ROLES:
            work = plan.workloads[idx]
            numerator += share * work * math.log(spent_s / work)
            denominator += share * work
    return min(ETA_K_MAX, max(ETA_K_MIN, math.exp(numerator / denominator)))


def step_tiers(
    base_s: float,
    role: str,
    spent_s: float,
    *,
    profile: EtaProfile | None = None,
) -> tuple[float, float]:
    """Select active residual tier and upper-range tier for the current step."""
    tiers = [
        base_s * residual_quantile(role, level, profile=profile)
        for level in ETA_TIER_LEVELS
    ]
    threshold = spent_s + ETA_TIER_MARGIN_S
    while tiers[-1] <= threshold:
        tiers.append(tiers[-1] * ETA_TIER_GROWTH)
    index = next(i for i, value in enumerate(tiers) if value > threshold)
    upper = (
        tiers[index + 1] if index + 1 < len(tiers) else tiers[index] * ETA_TIER_GROWTH
    )
    high = base_s * residual_quantile(role, ETA_HIGH_LEVEL, profile=profile)
    return tiers[index], (high if high > tiers[index] else upper)


def bar_curve(ratio: float) -> float:
    """Monotonic C1 in-step progress curve mapping elapsed/expected into [0, ETA_BAR_CAP)."""
    if ratio <= ETA_BAR_KNEE:
        return max(0.0, ratio)
    turn = ETA_BAR_KNEE - ETA_BAR_SOFT * math.log(
        1.0 - (ETA_BAR_MID - ETA_BAR_KNEE) / ETA_BAR_SOFT
    )
    if ratio <= turn:
        return ETA_BAR_KNEE + ETA_BAR_SOFT * (
            1.0 - math.exp(-(ratio - ETA_BAR_KNEE) / ETA_BAR_SOFT)
        )
    return ETA_BAR_MID + (ETA_BAR_CAP - ETA_BAR_MID) * (
        1.0 - math.exp(-(ratio - turn) / ETA_BAR_TAIL)
    )


def _resolve_window(
    plan: EtaPlan,
    arrivals: Sequence[float],
    elapsed_s: float,
) -> _StepWindow:
    last = len(plan.workloads) - 1
    clipped = tuple(a for a in arrivals if a <= elapsed_s)[:last]
    bounds = (0.0, *clipped)
    start_s = bounds[-1]
    return _StepWindow(
        arrivals=clipped,
        bounds=bounds,
        current=len(clipped),
        start_s=start_s,
        spent_s=max(0.0, elapsed_s - start_s),
    )


def _resolve_extrapolated(
    options: EstimateOptions,
    window: _StepWindow,
    role: str,
    elapsed_s: float,
) -> tuple[float, float] | None:
    if not options.sub_enabled:
        return None
    sub = options.sub
    if sub is not None and sub.moment_elapsed_s > elapsed_s:
        sub = None
    return extrapolate_sub_duration(
        sub,
        current_step=window.current,
        role=role,
        step_start_s=window.start_s,
    )


def _resolve_step_tiers(
    base_s: float,
    role: str,
    spent_s: float,
    extrapolated: tuple[float, float] | None,
    *,
    profile: EtaProfile | None = None,
) -> tuple[float, float]:
    median_q = residual_quantile(role, 0.5, profile=profile)
    if extrapolated is None:
        return step_tiers(base_s, role, spent_s, profile=profile)
    span_s, share = extrapolated
    weight = min(1.0, share / ETA_SUB_TRUST)
    median_s = math.exp(
        (1.0 - weight) * math.log(base_s * median_q) + weight * math.log(span_s)
    )
    return step_tiers(median_s / median_q, role, spent_s, profile=profile)


def _compute_progress(
    k0: float,
    plan: EtaPlan,
    window: _StepWindow,
    expected_s: float,
    options: EstimateOptions,
) -> float:
    planned = [
        k0 * work * residual_quantile(role, 0.5, profile=options.profile)
        for role, work in zip(plan.roles, plan.workloads, strict=True)
    ]
    origin = next(
        (
            idx
            for idx in range(window.current, 0, -1)
            if options.rebase and plan.roles[idx] in ETA_BUDGET_ROLES
        ),
        0,
    )
    if origin:
        baseline = estimate_eta(
            k0,
            plan,
            window.arrivals[:origin],
            window.bounds[origin],
            options=EstimateOptions(rebase=False, profile=options.profile),
        )
        floor = window.bounds[origin] / baseline.total_s
    else:
        floor = 0.0
    rest = sum(planned[origin:])
    level = sum(planned[origin : window.current]) / rest
    climb = planned[window.current] / rest * bar_curve(window.spent_s / expected_s)
    return min(floor + (1.0 - floor) * (level + climb), 0.999)


DEFAULT_ESTIMATE_OPTIONS = EstimateOptions()


def estimate_eta(
    k0: float,
    plan: EtaPlan,
    arrivals: Sequence[float],
    elapsed_s: float,
    *,
    options: EstimateOptions = DEFAULT_ESTIMATE_OPTIONS,
) -> EtaEstimate:
    """Estimate total runtime, upper bound, and progress bar value from elapsed time."""
    window = _resolve_window(plan, arrivals, elapsed_s)
    role = plan.roles[window.current]
    extrapolated = _resolve_extrapolated(options, window, role, elapsed_s)
    partial = (
        (window.current, extrapolated[1], extrapolated[0])
        if extrapolated is not None
        else None
    )
    step_k = current_k(k0, plan, window.bounds)
    k = (
        current_k(k0, plan, window.bounds, partial=partial)
        if partial is not None
        else step_k
    )
    base_s = k * plan.workloads[window.current]
    tier, high_tier = _resolve_step_tiers(
        base_s, role, window.spent_s, extrapolated, profile=options.profile
    )
    progress_expected_s = (
        step_k
        * plan.workloads[window.current]
        * residual_quantile(role, 0.5, profile=options.profile)
    )
    last = len(plan.workloads) - 1
    future = sum(
        k
        * plan.workloads[j]
        * residual_quantile(plan.roles[j], 0.5, profile=options.profile)
        for j in range(window.current + 1, last + 1)
    )
    future_high = sum(
        k
        * plan.workloads[j]
        * residual_quantile(
            plan.roles[j], ETA_FUTURE_HIGH_LEVEL, profile=options.profile
        )
        for j in range(window.current + 1, last + 1)
    )
    total_s = max(window.start_s + tier + future, elapsed_s + ETA_TIER_MARGIN_S)
    high_s = max(window.start_s + high_tier + future_high, total_s)
    progress = _compute_progress(k0, plan, window, progress_expected_s, options)
    return EtaEstimate(total_s=total_s, high_s=high_s, progress=progress)


def compute_item_eta(
    item: EtaItemSnapshot,
    now_s: float,
    store: EtaHistory | Sequence[float],
    *,
    job_modes: Sequence[str] = (),
    profile: EtaProfile | None = None,
) -> ItemEtaDisplay | None:
    """Compute display ETA `(eta_s, progress, high_s)` for an active job item, or None."""
    plan = build_job_plan(item, job_modes=job_modes, profile=profile)
    if plan is None or item.started_at_s is None:
        return None
    arrivals = compute_arrivals(item.step_times, item.started_at_s)
    sub = sub_progress_point(item.sub_progress, item.started_at_s)
    k0 = prior_k(store, bucket=plan_bucket(plan))
    estimate = estimate_eta(
        k0,
        plan,
        arrivals,
        max(0.0, now_s - item.started_at_s),
        options=EstimateOptions(sub=sub, profile=profile),
    )
    return ItemEtaDisplay(
        eta_s=math.ceil(estimate.total_s),
        progress=round(estimate.progress, 4),
        high_s=math.ceil(estimate.high_s),
    )


def _filter_observed_ratios(
    observed: list[tuple[float, float]],
    k0: float,
) -> list[tuple[float, float]]:
    log_limit = math.log(ETA_OUTLIER)
    kept = [
        (work, ratio)
        for work, ratio in observed
        if abs(math.log(ratio / k0)) <= log_limit
    ]
    total_work = sum(work for work, _ in observed)
    kept_work = sum(work for work, _ in kept)
    if kept_work >= total_work * 0.5:
        return kept
    low_clamp = k0 / ETA_OUTLIER
    high_clamp = k0 * ETA_OUTLIER
    return [(work, min(high_clamp, max(low_clamp, ratio))) for work, ratio in observed]


def _collect_convert_ratios(
    plan: EtaPlan,
    bounds: Sequence[float],
) -> list[tuple[float, float]]:
    observed: list[tuple[float, float]] = []
    for idx, role in enumerate(plan.roles):
        if ETA_ROLE_TYPE.get(role, role) not in ETA_CONVERT_ROLES:
            continue
        work = plan.workloads[idx]
        elapsed = max(bounds[idx + 1] - bounds[idx], 0.01)
        observed.append((work, elapsed / work))
    return observed


_SLIDES_MIN_LEARN_ELAPSED_S = 0.25


def _is_xml_only_plan(plan: EtaPlan) -> bool:
    return "summary_xml" in plan.roles and "word" not in plan.roles


def _has_resolvable_slides_timing(
    plan: EtaPlan,
    bounds: Sequence[float],
) -> bool:
    if plan_bucket(plan) != "slides":
        return True
    convert_elapsed = 0.0
    total_work = 0.0
    resolved_work = 0.0
    for idx, role in enumerate(plan.roles):
        if ETA_ROLE_TYPE.get(role, role) not in ETA_CONVERT_ROLES:
            continue
        delta = bounds[idx + 1] - bounds[idx]
        work = plan.workloads[idx]
        convert_elapsed += delta
        total_work += work
        if delta > 0.0:
            resolved_work += work
    return (
        convert_elapsed >= _SLIDES_MIN_LEARN_ELAPSED_S
        and resolved_work >= total_work * 0.5
    )


def _measure_run_k(
    item: EtaItemSnapshot,
    finished_at_s: float,
    k0: float,
    plan: EtaPlan,
) -> float | None:
    if _is_xml_only_plan(plan) or "word_generic" in plan.roles:
        return None
    if item.started_at_s is None or not math.isfinite(finished_at_s):
        return None
    arrivals = compute_arrivals(item.step_times, item.started_at_s)
    if len(arrivals) != len(plan.roles) - 1:
        return None
    final_elapsed = max(finished_at_s - item.started_at_s, arrivals[-1])
    bounds = (0.0, *arrivals, final_elapsed)
    if not _has_resolvable_slides_timing(plan, bounds):
        return None
    kept = _filter_observed_ratios(_collect_convert_ratios(plan, bounds), k0)
    weighted_log = sum(work * math.log(ratio) for work, ratio in kept)
    total_work = sum(work for work, _ in kept)
    learned = math.exp(weighted_log / total_work)
    return round(min(ETA_K_MAX, max(ETA_K_MIN, learned)), 4)


@overload
def learn_k(
    store: EtaHistory,
    item: EtaItemSnapshot,
    finished_at_s: float,
    *,
    job_modes: Sequence[str] = (),
    profile: EtaProfile | None = None,
) -> EtaHistory: ...


@overload
def learn_k(
    store: Sequence[float],
    item: EtaItemSnapshot,
    finished_at_s: float,
    *,
    job_modes: Sequence[str] = (),
    profile: EtaProfile | None = None,
) -> tuple[float, ...]: ...


def learn_k(
    store: EtaHistory | Sequence[float],
    item: EtaItemSnapshot,
    finished_at_s: float,
    *,
    job_modes: Sequence[str] = (),
    profile: EtaProfile | None = None,
) -> EtaHistory | tuple[float, ...]:
    """Learn updated machine speed-factor history from a completed conversion run."""
    plan = build_job_plan(item, job_modes=job_modes, profile=profile)
    if plan is None:
        return store if isinstance(store, EtaHistory) else tuple(store)
    bucket = plan_bucket(plan)
    k0 = prior_k(store, bucket=bucket)
    clamped = _measure_run_k(item, finished_at_s, k0, plan)
    if clamped is None:
        return store if isinstance(store, EtaHistory) else tuple(store)
    if isinstance(store, EtaHistory):
        return append_k_history(store, bucket, clamped)
    return (*store, clamped)[-ETA_HISTORY:]
