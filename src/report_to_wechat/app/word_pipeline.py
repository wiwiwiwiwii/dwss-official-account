"""Word report conversion pipeline (summary, body, weekly, auto, forecast, budget).

Orchestrates Word conversion strictly through the narrow 3-method `WordDocumentHost`
protocol (`create_docx_probe`, `export_html`, `locate_failed_blocks`). Standard `.docx`
summaries extract via OOXML without launching Word; TOC live pagination merges into
the single `export_html` Word open.
"""

from __future__ import annotations

import shutil
import tempfile
from collections.abc import Mapping, Sequence
from dataclasses import dataclass
from pathlib import Path

from report_to_wechat.adapters import html_cleaner as hc
from report_to_wechat.adapters import ooxml
from report_to_wechat.app.metadata_io import write_metadata_fail_soft
from report_to_wechat.app.ports import (
    CommentVerificationError,
    ConversionError,
    ConversionOutcome,
    ConversionRequest,
    FailedBlockLocator,
    LogCallback,
    WordDocumentHost,
    WordHostFactory,
)
from report_to_wechat.app.word_planning import (
    KIND_LABELS,
    MODE_LABELS,
    StandaloneTocContext,
    TocBuildSpec,
    WordConversionResult,
    WordPrePlan,
    apply_detection,
    build_toc_png_from_anchors,
    build_word_pre_plan,
    configure_body_cfg,
    configure_generic_fallback_cfg,
    prepare_standalone_toc_context,
    render_standalone_toc_fragment,
    wants_toc_image,
)
from report_to_wechat.app.word_run import (
    PAGE1_BOOKMARK,
    SummaryNotFoundError,
    WordRunState,
)
from report_to_wechat.domain import forecast as fc
from report_to_wechat.domain.wechat_style import (
    ConfigMapping,
    OutlineHeading,
)

__all__ = [
    "PAGE1_BOOKMARK",
    "WordConversionResult",
    "convert_word_report",
    "run_word_conversion",
]


def _noop_log(_message: str) -> None:
    return None


def _cleanup_temp_dir(path: Path, on_log: LogCallback) -> None:
    try:
        shutil.rmtree(path)
    except FileNotFoundError:
        return
    except OSError as exc:
        on_log(f"  [warn] 临时目录未能完全清理（不影响已生成成品）：{exc}")


def _stage_private_source(source: Path, temporary: Path) -> Path:
    staged_dir = temporary / "source"
    staged_dir.mkdir(exist_ok=True)
    staged = staged_dir / f"input{source.suffix.lower()}"
    shutil.copyfile(source, staged)
    return staged


@dataclass(frozen=True, slots=True)
class _BodyExportSpec:
    cfg: ConfigMapping
    on_log: LogCallback
    extra_toc_bookmarks: Sequence[str] = ()


@dataclass(frozen=True, slots=True)
class _ExportBodyOutcome:
    cleaner: hc.HtmlCleaner
    html_text: str
    toc_pages: Mapping[str, int]


def _build_body_cleaner(
    state: WordRunState,
    host: WordDocumentHost,
    spec: _BodyExportSpec,
    temp_dir: Path,
) -> tuple[hc.HtmlCleaner, list[ooxml.TocAnchorEntry], list[OutlineHeading]]:
    cleaner = hc.HtmlCleaner(spec.cfg, on_log=spec.on_log)
    cleaner.weekly_heading_asset_path = state.assets_dir / "weekly-heading.png"
    raw_matching = spec.cfg.get("matching")
    matching = raw_matching if isinstance(raw_matching, Mapping) else {}
    probe = state.ensure_style_probe(host)
    pkg = state.get_docx_package(probe)
    outline = ooxml.extract_docx_heading_outline(probe, matching, package=pkg)
    if state.heading_outline is None:
        state.heading_outline = outline
    cleaner.set_heading_outline(outline)
    cleaner.set_heading_text_occurrences(
        ooxml.extract_docx_heading_text_occurrences(probe, matching, package=pkg)
    )
    cleaner.generated_dir, cleaner.source_docx_path = temp_dir, probe
    cleaner.reset_valuation_cache()
    wants_toc, _ = wants_toc_image(spec.cfg)
    anchors = (
        list(ooxml.select_docx_toc_anchors(probe, outline, package=pkg))
        if wants_toc
        else []
    )
    return cleaner, anchors, outline


def _prepare_cleaner_and_export(
    state: WordRunState,
    host: WordDocumentHost,
    spec: _BodyExportSpec,
    temp_dir: Path,
) -> tuple[hc.HtmlCleaner, Path, Path | None, Mapping[str, int]]:
    stem = hc.safe_stem_ascii(state.source)
    filtered_html = temp_dir / f"{stem}.html"
    cleaner, anchors, outline = _build_body_cleaner(state, host, spec, temp_dir)
    wants_toc, fm_cfg = wants_toc_image(spec.cfg)
    bookmarks = (
        tuple(item.anchor for item in anchors if item.anchor)
        if wants_toc
        else tuple(spec.extra_toc_bookmarks)
    )
    relinked = hc.relinked_export_source(
        state.source, temp_dir, spec.cfg, on_log=spec.on_log
    )
    export_result = host.export_html(
        state.source,
        filtered_html,
        image_ppi=state.image_ppi,
        toc_bookmarks=bookmarks,
        relinked=relinked,
    )
    toc_png = (
        build_toc_png_from_anchors(
            TocBuildSpec(anchors, export_result.toc_pages, outline, fm_cfg),
            temp_dir / f"{stem}_toc.png",
            on_log=state.progress.note,
        )
        if wants_toc
        else None
    )
    return cleaner, export_result.html_path, toc_png, export_result.toc_pages


def _export_and_clean_body(
    state: WordRunState,
    host: WordDocumentHost,
    spec: _BodyExportSpec,
) -> _ExportBodyOutcome:
    stem = hc.safe_stem_ascii(state.source)
    temp_dir = Path(tempfile.mkdtemp(prefix="wechat_docx_clean_"))
    try:
        cleaner, filtered_html, toc_png, toc_pages = _prepare_cleaner_and_export(
            state, host, spec, temp_dir
        )
        clean_result = cleaner.clean_html_file(
            filtered_html, f"{stem}_wechat_clean_files", toc_png_path=toc_png
        )
        if cleaner.failed_blocks:
            locs = [FailedBlockLocator(i.idx, i.opening) for i in cleaner.failed_blocks]
            cleaner.report_failed_blocks(host.locate_failed_blocks(state.source, locs))
        return _ExportBodyOutcome(cleaner, clean_result.html_text, toc_pages)
    finally:
        _cleanup_temp_dir(temp_dir, spec.on_log)


def _apply_extracted_summary(
    state: WordRunState,
    rendered: str,
    host: WordDocumentHost | None,
    *,
    is_combined: bool,
) -> None:
    part_dir = state.temporary / "summary"
    part_dir.mkdir(exist_ok=True)
    state.fragments.append(
        hc.build_summary_fragment(rendered, depth_style="body" in state.modes)
    )
    if state.toc and not is_combined and not state.forecast_append and host is not None:
        toc_frag = _build_standalone_toc_fragment(state, host, part_dir)
        if toc_frag:
            state.fragments.append(toc_frag)
    state.final_html = rendered
    state.progress.note("  -> 摘要完成")


def _handle_summary_failure(
    state: WordRunState,
    host: WordDocumentHost,
    exc: Exception,
    *,
    is_combined: bool,
) -> None:
    if state.auto and not is_combined:
        state.activate_generic_fallback()
        body_cfg = hc.load_mode_config("body", state.config_dir)
        _run_body_or_weekly_step(state, host, "body", body_cfg)
        return
    if is_combined:
        state.progress.note(
            f"[warn] 摘要未能提取，已只输出正文，请对照原文人工补充摘要："
            f"{type(exc).__name__}: {exc}"
        )
        return
    raise exc


def _run_summary_step(
    state: WordRunState,
    host: WordDocumentHost,
    cfg: ConfigMapping,
    *,
    is_combined: bool,
) -> None:
    pre = state.summary_result
    if pre is not None and pre.status is ooxml.SummaryExtractStatus.EXTRACTED:
        _apply_extracted_summary(state, pre.html, host, is_combined=is_combined)
        return
    if pre is not None and pre.status is ooxml.SummaryExtractStatus.ABSENT:
        missing = SummaryNotFoundError("Could not locate summary content on page 1.")
        _handle_summary_failure(state, host, missing, is_combined=is_combined)
        return
    try:
        rendered = state.extract_summary_via_probe(host, cfg)
    except CommentVerificationError:
        raise
    except SummaryNotFoundError as exc:
        _handle_summary_failure(state, host, exc, is_combined=is_combined)
        return
    except Exception as exc:  # noqa: BLE001 - fail-soft only in combined mode
        if is_combined:
            _handle_summary_failure(state, host, exc, is_combined=True)
            return
        raise
    _apply_extracted_summary(state, rendered, host, is_combined=is_combined)


def _build_standalone_toc_fragment(
    state: WordRunState, host: WordDocumentHost, part_dir: Path
) -> str:
    try:
        probe = state.ensure_style_probe(host)
        toc_ctx = prepare_standalone_toc_context(
            probe, state.config_dir, package=state.get_docx_package(probe)
        )
        live_pages: Mapping[str, int] = {}
        if toc_ctx.bookmarks:
            _, live_pages = state.ensure_native_probe(
                host, toc_bookmarks=toc_ctx.bookmarks
            )
        return render_standalone_toc_fragment(
            state.source, part_dir, toc_ctx, live_pages, on_log=state.progress.note
        )
    except CommentVerificationError:
        raise
    except Exception as exc:  # noqa: BLE001 - standalone TOC fail-soft
        state.progress.note(f"  -> TOC image skipped: {exc}")
        return ""


def _run_body_or_weekly_step(
    state: WordRunState, host: WordDocumentHost, mode: str, cfg: ConfigMapping
) -> None:
    if state.generic_fallback:
        configure_generic_fallback_cfg(cfg)
    else:
        configure_body_cfg(cfg, enable_toc=state.toc)
    outcome = _export_and_clean_body(
        state, host, _BodyExportSpec(cfg, state.progress.note)
    )
    state.final_html = outcome.html_text
    state.progress.note(f"  -> {MODE_LABELS[mode]}完成")


def _append_deferred_toc(
    state: WordRunState,
    toc_ctx: StandaloneTocContext | None,
    live_pages: Mapping[str, int],
) -> None:
    if toc_ctx is None:
        return
    part_dir = state.temporary / "summary"
    part_dir.mkdir(exist_ok=True)
    try:
        frag = render_standalone_toc_fragment(
            state.source, part_dir, toc_ctx, live_pages, on_log=state.progress.note
        )
        if frag:
            state.fragments.append(frag)
    except Exception as exc:  # noqa: BLE001 - standalone TOC fail-soft
        state.progress.note(f"  -> TOC image skipped: {exc}")


def _prepare_forecast_toc_context(
    state: WordRunState, host: WordDocumentHost
) -> StandaloneTocContext | None:
    if not state.toc:
        return None
    try:
        probe = state.ensure_style_probe(host)
        return prepare_standalone_toc_context(
            probe, state.config_dir, package=state.get_docx_package(probe)
        )
    except CommentVerificationError:
        raise
    except Exception as exc:  # noqa: BLE001 - standalone TOC fail-soft
        state.progress.note(f"  -> TOC image skipped: {exc}")
        return None


def _run_forecast_append_step(state: WordRunState, host: WordDocumentHost) -> None:
    state.progress.step("提取文末三大财务预测表（按正文管线转换全文）")
    toc_ctx = _prepare_forecast_toc_context(state, host)
    extra_bookmarks = toc_ctx.bookmarks if toc_ctx is not None else ()
    try:
        cfg = configure_body_cfg(
            hc.load_mode_config("body", state.config_dir), enable_toc=False
        )
        outcome = _export_and_clean_body(
            state,
            host,
            _BodyExportSpec(cfg, _noop_log, extra_bookmarks),
        )
        blocks = hc.extract_validated_forecast_blocks(
            outcome.html_text,
            outcome.cleaner.render_problems,
            outcome.cleaner.rendered_block_texts,
        )
    except CommentVerificationError:
        raise
    except Exception as exc:  # noqa: BLE001 - summary already extracted, fail-soft
        state.progress.note(f"[warn] 未能提取文末三大财务预测表：{exc}")
        _append_deferred_toc(state, toc_ctx, {})
        return
    _append_deferred_toc(state, toc_ctx, outcome.toc_pages)
    if blocks:
        state.forecast_blocks.extend(blocks)
        state.progress.note("  -> 三表完成")
    else:
        state.progress.note("[warn] 未找到文末三大财务预测表，仅输出摘要")


def _apply_doc_detection(state: WordRunState, host: WordDocumentHost) -> None:
    matching = hc.body_matching_config(state.config_dir)
    probe, _ = state.ensure_native_probe(host)
    detected = ooxml.detect_kind_from_docx(
        probe, matching, package=state.get_docx_package(probe)
    )
    if detected is None:
        raise ConversionError("自动识别 .doc 报告类型失败，请手动选择报告类型后重试。")
    state.modes, state.toc, state.title_kind = apply_detection(
        detected, toc=state.toc, progress=state.progress
    )
    state.forecast_append = fc.wants_forecast_append(
        state.modes, forecast_tables=state.forecast_tables
    )
    state.progress.note(
        fc.format_modes_line(state.modes, forecast_append=state.forecast_append)
    )
    state.progress.plan(
        fc.plan_word_steps(state.modes, forecast_append=state.forecast_append)
    )


def _step_label_for_mode(state: WordRunState, mode: str) -> str:
    if (
        mode == "summary"
        and state.summary_result is not None
        and state.summary_result.status is ooxml.SummaryExtractStatus.EXTRACTED
    ):
        return "转换摘要（XML 直接提取）"
    return f"转换{MODE_LABELS[mode]}（Word 处理中，长报告需要数分钟）"


def _run_word_phase(
    state: WordRunState,
    host: WordDocumentHost,
    *,
    auto: bool,
    detected: tuple[str, str] | None,
) -> None:
    if auto and detected is None:
        _apply_doc_detection(state, host)
    configs = hc.prepare_mode_configs(state.modes, state.config_dir, state.assets_dir)
    state.progress.step("载入报告版式")
    for mode, cfg in configs.items():
        state.progress.step(_step_label_for_mode(state, mode))
        if mode == "summary":
            _run_summary_step(state, host, cfg, is_combined=len(configs) > 1)
        else:
            _run_body_or_weekly_step(state, host, mode, cfg)
    if state.forecast_append:
        _run_forecast_append_step(state, host)
    state.fill_missing_titles_from_probe()


def _run_xml_only_phase(state: WordRunState) -> None:
    hc.prepare_mode_configs(state.modes, state.config_dir, state.assets_dir)
    state.progress.step("载入报告版式")
    state.progress.step("转换摘要（XML 直接提取）")
    pre = state.summary_result
    if pre is None or pre.status is not ooxml.SummaryExtractStatus.EXTRACTED:
        raise SummaryNotFoundError("Could not locate summary content on page 1.")
    _apply_extracted_summary(state, pre.html, None, is_combined=False)


def _run_native_word_phase(
    state: WordRunState,
    plan: WordPrePlan,
    host_factory: WordHostFactory,
    marker_token: str,
) -> None:
    state.progress.step("启动 Word 引擎")
    detail = "、".join(plan.word_reasons) if plan.word_reasons else "Word 转换"
    try:
        host = host_factory(state.image_ppi, marker_token, state.progress.note)
        entered = host.__enter__()
    except CommentVerificationError:
        raise
    except ConversionError as exc:
        raise ConversionError(
            f"当前转换需要 Microsoft Word 桌面版（{detail}）：{exc}"
        ) from exc
    try:
        _run_word_phase(state, entered, auto=plan.auto, detected=plan.detected)
    except BaseException as exc:
        entered.__exit__(type(exc), exc, exc.__traceback__)
        raise
    else:
        entered.__exit__(None, None, None)


def convert_word_report(
    request: ConversionRequest,
    *,
    host_factory: WordHostFactory,
    marker_token: str = "",
    on_log: LogCallback = _noop_log,
) -> WordConversionResult:
    """Convert a `.doc`/`.docx` report according to `request` and write HTML to `request.output_path`."""
    hc.validate_word_modes(request.modes, allow_auto=True)
    request.output_path.parent.mkdir(parents=True, exist_ok=True)
    config_dir = hc.resolve_configs_dir(request.engine_root)
    assets_dir = hc.resolve_assets_dir(request.engine_root)
    progress = hc.ProgressReporter(on_log)
    old_temp = tempfile.tempdir
    temporary = Path(
        tempfile.mkdtemp(prefix="conversion_", dir=request.output_path.parent)
    )
    try:
        tempfile.tempdir = str(temporary)
        staged_source = _stage_private_source(request.source_path, temporary)
        plan = build_word_pre_plan(
            request, staged_source, config_dir, assets_dir, progress
        )
        state = WordRunState.from_pre_plan(
            request, staged_source, temporary, plan, progress
        )
        if not plan.needs_word:
            _run_xml_only_phase(state)
        else:
            _run_native_word_phase(state, plan, host_factory, marker_token)
        return _finish_conversion(state, request.output_path)
    finally:
        tempfile.tempdir = old_temp
        _cleanup_temp_dir(temporary, progress.note)


def _finish_conversion(state: WordRunState, output: Path) -> WordConversionResult:
    state.progress.step("合并内容并写出 HTML")
    title_source = state.probe_docx or state.source
    title_pkg = state.get_docx_package(title_source)
    req = hc.FinalizeHtmlRequest(
        state.final_html,
        state.fragments,
        state.forecast_blocks,
        state.modes,
        state.forecast_tables or state.generic_fallback,
        title_source,
        hc.body_matching_config(state.config_dir),
        output,
        docx_package=title_pkg,
        heading_outline=state.heading_outline,
    )
    outcome = hc.finalize_word_html(req, state.progress)
    main_title = state.main_title or (
        ooxml.header_company(title_source, package=title_pkg) if state.subtitle else ""
    )
    appended = bool(state.forecast_blocks)
    hint = fc.word_self_check_hint(
        state.modes, checks_ran=outcome.checks_ran, forecast_appended=appended
    )
    return WordConversionResult(
        state.subtitle,
        main_title,
        state.subtitle,
        KIND_LABELS.get(state.title_kind, ""),
        outcome.self_check,
        outcome.html_bytes,
        outcome.forecast_stripped,
        appended,
        hint,
    )


def run_word_conversion(
    request: ConversionRequest,
    marker_token: str,
    on_log: LogCallback,
    *,
    host_factory: WordHostFactory,
) -> ConversionOutcome:
    """Convert a Word report and persist optional metadata fail-softly."""
    result = convert_word_report(
        request,
        host_factory=host_factory,
        marker_token=marker_token,
        on_log=on_log,
    )
    warning = write_metadata_fail_soft(
        request.metadata_path, result.to_metadata_dict(), on_log
    )
    return ConversionOutcome(
        request.output_path,
        request.metadata_path,
        result.html_bytes,
        warnings=(warning,) if warning is not None else (),
    )
