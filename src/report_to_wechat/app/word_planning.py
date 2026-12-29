"""Pre-execution planning for Word reports: OOXML detection, summary pre-extraction, and `needs_word`."""

from __future__ import annotations

from collections.abc import Mapping, Sequence
from dataclasses import dataclass
from pathlib import Path

from report_to_wechat.adapters import html_cleaner as hc
from report_to_wechat.adapters import ooxml
from report_to_wechat.app.ports import ConversionRequest, LogCallback
from report_to_wechat.domain import forecast as fc
from report_to_wechat.domain.wechat_style import ConfigMapping, OutlineHeading, TocEntry

AUTO_MODE = "auto"
GENERIC_FALLBACK_WARN = (
    "[warn] 未识别到东吴研报模板，已按普通 Word 文档全文转换（不生成目录，请检查排版）"
)
FRAMEWORK_MODES: dict[str, tuple[str, ...]] = {
    "weekly": ("weekly",),
    "comment": ("summary",),
    "depth": ("summary", "body"),
}
KIND_LABELS: dict[str, str] = {"weekly": "周报", "comment": "点评", "depth": "深度"}
MODE_LABELS: dict[str, str] = {"summary": "摘要", "body": "正文", "weekly": "周报"}


@dataclass(frozen=True, slots=True)
class WordPrePlan:
    """Resolved mode plan and pre-extracted OOXML artifacts computed before launching Word."""

    modes: list[str]
    toc: bool
    title_kind: str
    forecast_append: bool
    auto: bool
    detected: tuple[str, str] | None
    needs_word: bool
    word_reasons: tuple[str, ...]
    summary_result: ooxml.SummaryExtractResult | None
    ooxml_titles: tuple[str, str]
    generic_fallback: bool = False
    docx_package: ooxml.DocxPackage | None = None


def apply_detection(
    detected: tuple[str, str],
    *,
    toc: bool,
    progress: hc.ProgressReporter,
) -> tuple[list[str], bool, str]:
    """Translate detected `(framework, title_kind)` into modes, TOC flag, and log line."""
    framework, title_kind = detected
    modes = list(FRAMEWORK_MODES[framework])
    suffix = (
        "" if title_kind == framework else f"（正文按{KIND_LABELS[framework]}框架提取）"
    )
    progress.note(f"[AUTO] 报告类型：{KIND_LABELS[title_kind]}{suffix}")
    return modes, toc and "body" in modes, title_kind


def compute_word_reasons(
    staged_source: Path,
    modes: Sequence[str],
    *,
    toc: bool,
    forecast_append: bool,
    summary_status: ooxml.SummaryExtractStatus | None,
) -> tuple[str, ...]:
    """Return user-facing reasons explaining why native desktop Word is required."""
    reasons: list[str] = []
    if staged_source.suffix.lower() != ".docx":
        reasons.append(".doc 旧格式")
    if "body" in modes:
        reasons.append("正文")
    if "weekly" in modes:
        reasons.append("周报")
    if forecast_append:
        reasons.append("文末三表")
    if toc and list(modes) == ["summary"]:
        reasons.append("内容目录")
    if summary_status is ooxml.SummaryExtractStatus.NEEDS_NATIVE:
        reasons.append("非标准摘要")
    return tuple(reasons)


def _resolve_initial_modes(
    request: ConversionRequest,
    staged_source: Path,
    config_dir: Path,
    progress: hc.ProgressReporter,
    *,
    package: ooxml.DocxPackage | None = None,
) -> tuple[list[str], bool, str, bool, tuple[str, str] | None]:
    modes = hc.validate_word_modes(request.modes, allow_auto=True)
    auto = modes == [AUTO_MODE]
    is_docx = staged_source.suffix.lower() == ".docx"
    detected = (
        ooxml.detect_kind_from_docx(
            staged_source, hc.body_matching_config(config_dir), package=package
        )
        if auto and is_docx
        else None
    )
    toc, title_kind = request.include_toc, ""
    if auto:
        progress.note("正在识别报告类型…")
        if detected is not None:
            modes, toc, title_kind = apply_detection(
                detected, toc=toc, progress=progress
            )
    return modes, toc, title_kind, auto, detected


def _pre_extract_ooxml_summary(
    staged_source: Path,
    modes: Sequence[str],
    config_dir: Path,
    assets_dir: Path,
    *,
    package: ooxml.DocxPackage | None = None,
) -> ooxml.SummaryExtractResult | None:
    if staged_source.suffix.lower() != ".docx" or "summary" not in modes:
        return None
    sum_cfg = hc.prepare_mode_configs(["summary"], config_dir, assets_dir)["summary"]
    return ooxml.extract_docx_summary(staged_source, sum_cfg, package=package)


def _emit_plan_progress(
    progress: hc.ProgressReporter,
    plan: WordPrePlan,
    *,
    resolved: bool,
) -> None:
    is_combined = len(plan.modes) > 1
    summary_xml = plan.summary_result is not None and (
        plan.summary_result.status is ooxml.SummaryExtractStatus.EXTRACTED
        or (
            is_combined
            and plan.summary_result.status is ooxml.SummaryExtractStatus.ABSENT
        )
    )
    toc_word = (
        plan.needs_word
        and plan.toc
        and plan.modes == ["summary"]
        and not plan.forecast_append
    )
    if resolved:
        progress.note(
            fc.format_modes_line(
                plan.modes,
                forecast_append=plan.forecast_append,
                summary_xml=summary_xml,
                toc_word=toc_word,
            )
        )
        if plan.generic_fallback:
            progress.note("[budget] word_generic 3")
    progress.plan(
        fc.plan_word_steps(
            plan.modes,
            forecast_append=plan.forecast_append,
            needs_word=plan.needs_word,
        )
        if resolved
        else 5
    )


@dataclass(frozen=True, slots=True)
class TocBuildSpec:
    """Inputs required to render a TOC PNG from cached anchors and live Word page numbers."""

    anchors: Sequence[ooxml.TocAnchorEntry]
    live_pages: Mapping[str, int]
    outline: Sequence[OutlineHeading]
    fm_cfg: Mapping[str, object]


def wants_toc_image(cfg: Mapping[str, object]) -> tuple[bool, Mapping[str, object]]:
    """Return `(enabled, front_matter_cfg)` for TOC image rendering."""
    fm_raw = cfg.get("front_matter")
    fm_cfg = fm_raw if isinstance(fm_raw, Mapping) else {}
    return bool(fm_cfg.get("enable") and fm_cfg.get("include_toc_image", True)), fm_cfg


def valid_live_toc_pages(live_pages: Mapping[str, int]) -> dict[str, int]:
    """Filter live bookmark page map to positive integers only (rejecting `<= 0`)."""
    return {
        anchor: page
        for anchor, page in live_pages.items()
        if not isinstance(page, bool) and page > 0
    }


def build_toc_png_from_anchors(
    spec: TocBuildSpec,
    out_png: Path,
    *,
    on_log: LogCallback,
) -> Path | None:
    """Overlay valid live Word pages onto TOC anchors, warning once if any requested anchor missed."""
    valid_live = valid_live_toc_pages(spec.live_pages)
    requested = {item.anchor for item in spec.anchors if item.anchor}
    if requested and any(anchor not in valid_live for anchor in requested):
        on_log("  [warn] 未能获取 Word 实时目录页码，已使用文档缓存页码")
    entries = [
        TocEntry(
            level=item.level,
            title=item.text,
            page=valid_live.get(item.anchor, item.page) if item.anchor else item.page,
        )
        for item in spec.anchors
    ]
    return hc.render_toc_png_from_entries(
        [entries] if entries else [], spec.outline, spec.fm_cfg, out_png, on_log=on_log
    )


def configure_body_cfg(cfg: ConfigMapping, *, enable_toc: bool) -> ConfigMapping:
    """Normalize body/weekly cleaner config for HTML output and TOC toggle."""
    out_cfg = cfg["output"]
    assert isinstance(out_cfg, dict)  # noqa: S101 - guaranteed by config schema
    out_cfg["generate_html"] = True
    out_cfg["generate_docx"] = False
    raw_fm = cfg.get("front_matter")
    toc_image_cfg = raw_fm.get("toc_image", {}) if isinstance(raw_fm, dict) else {}
    cfg["front_matter"] = {
        "enable": enable_toc,
        "include_summary": False,
        "include_toc_image": enable_toc,
        "toc_image": toc_image_cfg,
    }
    return cfg


def configure_generic_fallback_cfg(cfg: ConfigMapping) -> ConfigMapping:
    """Override body cleaner config in place for non-template generic Word documents."""
    configure_body_cfg(cfg, enable_toc=False)
    doc_cfg = cfg["document"]
    assert isinstance(doc_cfg, dict)  # noqa: S101 - guaranteed by config schema
    doc_cfg["start_mode"] = "all"
    doc_cfg["stop_at_patterns"] = []
    doc_cfg["drop_title_patterns"] = []
    doc_cfg["drop_exact_or_contains_patterns"] = []
    doc_cfg["remove_toc"] = False
    doc_cfg["remove_tables"] = False
    doc_cfg["table_to_text"] = True
    doc_cfg["use_custom_heading_blocks"] = False
    doc_cfg["include_html_headings"] = True
    return cfg


@dataclass(frozen=True, slots=True)
class WordConversionResult:
    """Metadata and byte count produced by a completed Word report conversion."""

    title: str
    main_title: str
    subtitle: str
    report_kind: str
    self_check: str
    html_bytes: int
    forecast_stripped: bool
    forecast_appended: bool
    self_check_hint: str

    def to_metadata_dict(self) -> dict[str, str | int | bool]:
        """Serialize to the frozen worker metadata JSON shape."""
        return {
            "title": self.title,
            "main_title": self.main_title,
            "subtitle": self.subtitle,
            "report_kind": self.report_kind,
            "self_check": self.self_check,
            "html_bytes": self.html_bytes,
            "forecast_stripped": self.forecast_stripped,
            "forecast_appended": self.forecast_appended,
            "self_check_hint": self.self_check_hint,
        }


@dataclass(frozen=True, slots=True)
class StandaloneTocContext:
    """Precomputed OOXML TOC anchors and outline ready for rendering once live pages arrive."""

    cfg: ConfigMapping
    anchors: Sequence[ooxml.TocAnchorEntry]
    outline: Sequence[OutlineHeading]
    fm_cfg: Mapping[str, object]

    @property
    def bookmarks(self) -> tuple[str, ...]:
        """Non-empty `_Toc*` bookmark names that need live pagination."""
        return tuple(item.anchor for item in self.anchors if item.anchor)


def prepare_standalone_toc_context(
    probe: Path,
    config_dir: Path,
    *,
    package: ooxml.DocxPackage | None = None,
) -> StandaloneTocContext:
    """Inspect `probe` and return `StandaloneTocContext` for standalone TOC rendering."""
    cfg = configure_body_cfg(hc.load_mode_config("body", config_dir), enable_toc=True)
    outline = ooxml.extract_docx_heading_outline(
        probe, hc.body_matching_config(config_dir), package=package
    )
    _, fm_cfg = wants_toc_image(cfg)
    anchors = ooxml.select_docx_toc_anchors(probe, outline, package=package)
    return StandaloneTocContext(cfg, anchors, outline, fm_cfg)


def render_standalone_toc_fragment(
    source: Path,
    part_dir: Path,
    toc_ctx: StandaloneTocContext,
    live_pages: Mapping[str, int],
    *,
    on_log: LogCallback,
) -> str:
    """Render a standalone TOC PNG and return its HTML fragment (or empty string)."""
    cleaner = hc.HtmlCleaner(toc_ctx.cfg, on_log=on_log)
    out_png = part_dir / f"{hc.safe_stem_ascii(source)}_toc.png"
    spec = TocBuildSpec(toc_ctx.anchors, live_pages, toc_ctx.outline, toc_ctx.fm_cfg)
    toc_png = build_toc_png_from_anchors(spec, out_png, on_log=on_log)
    return cleaner.render_toc_image(toc_png) if toc_png else ""


def _is_preplan_generic_fallback(
    *,
    auto: bool,
    modes: Sequence[str],
    summary_result: ooxml.SummaryExtractResult | None,
) -> bool:
    return (
        auto
        and list(modes) == ["summary"]
        and summary_result is not None
        and summary_result.status is ooxml.SummaryExtractStatus.ABSENT
    )


def _finalize_pre_plan(
    staged_source: Path,
    base: WordPrePlan,
    progress: hc.ProgressReporter,
    *,
    resolved: bool,
) -> WordPrePlan:
    if _is_preplan_generic_fallback(
        auto=base.auto, modes=base.modes, summary_result=base.summary_result
    ):
        progress.note(GENERIC_FALLBACK_WARN)
        plan = WordPrePlan(
            ["body"],
            False,
            "",
            False,
            base.auto,
            base.detected,
            True,
            ("普通文档",),
            base.summary_result,
            base.ooxml_titles,
            generic_fallback=True,
            docx_package=base.docx_package,
        )
    else:
        reasons = compute_word_reasons(
            staged_source,
            base.modes,
            toc=base.toc,
            forecast_append=base.forecast_append,
            summary_status=base.summary_result.status if base.summary_result else None,
        )
        plan = WordPrePlan(
            base.modes,
            base.toc,
            base.title_kind,
            base.forecast_append,
            base.auto,
            base.detected,
            (not resolved) or bool(reasons),
            reasons,
            base.summary_result,
            base.ooxml_titles,
            generic_fallback=False,
            docx_package=base.docx_package,
        )
    _emit_plan_progress(progress, plan, resolved=resolved)
    return plan


def build_word_pre_plan(
    request: ConversionRequest,
    staged_source: Path,
    config_dir: Path,
    assets_dir: Path,
    progress: hc.ProgressReporter,
) -> WordPrePlan:
    """Run OOXML detection, title/summary pre-extraction, and decide `needs_word`."""
    is_docx = staged_source.suffix.lower() == ".docx"
    docx_package = ooxml.open_docx_package(staged_source) if is_docx else None
    modes, toc, title_kind, auto, detected = _resolve_initial_modes(
        request, staged_source, config_dir, progress, package=docx_package
    )
    resolved = not auto or detected is not None
    forecast_append = resolved and fc.wants_forecast_append(
        modes, forecast_tables=request.forecast_tables
    )
    ooxml_titles = (
        ooxml.read_docx_title_fields(staged_source, package=docx_package)
        if is_docx
        else ("", "")
    )
    summary_result = (
        _pre_extract_ooxml_summary(
            staged_source, modes, config_dir, assets_dir, package=docx_package
        )
        if resolved
        else None
    )
    base = WordPrePlan(
        modes,
        toc,
        title_kind,
        forecast_append,
        auto,
        detected,
        False,
        (),
        summary_result,
        ooxml_titles,
        docx_package=docx_package,
    )
    return _finalize_pre_plan(staged_source, base, progress, resolved=resolved)
