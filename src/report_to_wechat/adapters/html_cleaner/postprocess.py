"""Post-cleaning Word HTML size-budget compression and caption/text self-checks."""

from __future__ import annotations

import json
from collections.abc import Callable, Mapping, Sequence
from dataclasses import dataclass
from pathlib import Path
from typing import Protocol

from bs4 import BeautifulSoup, Tag

from report_to_wechat.adapters.html_cleaner.block_tree import (
    assemble_merged_body_soup,
    extract_forecast_tables,
    forecast_blocks_to_views,
    strip_forecast_tables,
)
from report_to_wechat.adapters.image_render import (
    TARGET_BYTES,
    compress_word_html,
    scan_word_images,
    warn_if_oversize,
)
from report_to_wechat.adapters.ooxml import (
    DocxPackage,
    docx_body_paragraphs,
    docx_caption_numbers,
    extract_docx_heading_outline,
    relink_local_charts,
)
from report_to_wechat.app.ports import ConversionError, LogCallback
from report_to_wechat.domain.forecast import (
    RenderedBlockText,
    RenderProblem,
    validate_forecast_pass,
    wants_forecast_strip,
)
from report_to_wechat.domain.self_check import (
    TextEnvelopeInput,
    compare_caption_numbers,
    compare_text_envelope,
)
from report_to_wechat.domain.wechat_style import OutlineHeading


def _noop_log(_message: str) -> None:
    return None


class ProgressReporter:
    """Emits `[STEP i/n]` and `[budget]` control lines consumed by the workbench UI."""

    def __init__(self, on_log: LogCallback = _noop_log) -> None:
        self._on_log = on_log
        self.total = 0
        self.done = 0

    def plan(self, total: int) -> None:
        """Set the expected total step count for this conversion."""
        self.total = total

    def step(self, text: str) -> None:
        """Advance one step and emit the `[STEP i/n]` progress line."""
        self.done += 1
        self._on_log(f"[STEP {self.done}/{max(self.total, self.done)}] {text}")

    def add_step(self, text: str, kind: str, **work: float | int | str) -> None:
        """Append a dynamic step (e.g. size-budget pass) and log its ETA workload."""
        self.total += 1
        payload = json.dumps(
            dict(work, step=self.done + 1, kind=kind), ensure_ascii=False
        )
        self.note(f"[budget] {payload}")
        self.step(text)

    def note(self, text: str) -> None:
        """Emit a raw log line."""
        self._on_log(text)


def relinked_export_source(
    src: Path,
    temp_dir: Path,
    cfg: Mapping[str, object],
    *,
    on_log: LogCallback = _noop_log,
) -> Path | None:
    """Create a relinked `.docx` copy for Word HTML export when enabled and safe."""
    doc_cfg = cfg.get("document")
    if src.suffix.lower() != ".docx" or not (
        isinstance(doc_cfg, Mapping) and bool(doc_cfg.get("relink_local_charts", False))
    ):
        return None
    target = temp_dir / "relink" / src.name
    try:
        result = relink_local_charts(
            src, target, temp_dir / "relink-missing" / "chart-data.xlsx"
        )
    except Exception as exc:  # noqa: BLE001 - relink fallback to original
        on_log(f"  [relink] failed: {type(exc).__name__}: {exc}")
        return None
    if result.document_skip:
        on_log(f"  [relink] skipped document: {result.document_skip}")
        return None
    summary = " ".join(f"{k}={v}" for k, v in sorted(result.counts.items()))
    on_log(f"  [relink] {summary}")
    return target if result.changed else None


def extract_validated_forecast_blocks(
    html_text: str,
    render_problems: Sequence[RenderProblem],
    rendered_block_texts: Sequence[RenderedBlockText],
) -> list[Tag]:
    """Extract trailing 3-table forecast blocks and fail closed on any lost image."""
    blocks = extract_forecast_tables(BeautifulSoup(html_text, "html.parser"))
    error_msg = validate_forecast_pass(
        render_problems,
        rendered_block_texts,
        forecast_blocks_to_views(blocks),
    )
    if error_msg is not None:
        raise ConversionError(error_msg)
    return blocks


class BudgetProgress(Protocol):
    """Minimal progress interface required by Word post-processing."""

    def add_step(self, text: str, kind: str, **work: float | int | str) -> None: ...
    def note(self, text: str) -> None: ...


@dataclass(frozen=True, slots=True)
class FinalizeHtmlRequest:
    """Inputs for merging final Word HTML, enforcing size budget, and running self-checks."""

    final_html: str
    fragments: Sequence[str]
    forecast_blocks: Sequence[Tag]
    modes: Sequence[str]
    forecast_tables: bool
    source: Path
    matching: Mapping[str, object]
    output: Path
    docx_package: DocxPackage | None = None
    heading_outline: Sequence[OutlineHeading] | None = None


@dataclass(frozen=True, slots=True)
class FinalizeHtmlOutcome:
    """Results from final HTML merge, disk write, and automated self-checks."""

    html_bytes: int
    forecast_stripped: bool
    self_check: str
    checks_ran: bool


def _compress_oversize_word_html(html: str, progress: BudgetProgress) -> str:
    try:
        scan = scan_word_images(html)
        progress.add_step(
            f"体积控制：从大到小重压图片（共 {scan.candidate_count} 张候选）",
            "word",
            candidates=scan.candidate_count,
        )
        return compress_word_html(html, scan_result=scan, on_progress=progress.note)
    except Exception as exc:  # noqa: BLE001 - deliver pre-compression HTML on error
        progress.note(
            f"体积控制未能完成，按压缩前的成品交付：{type(exc).__name__}: {exc}"
        )
        return html


def apply_word_size_budget(html: str, progress: BudgetProgress) -> str:
    """Compress embedded Word images in a single scan pass when HTML exceeds 9 MiB."""
    if len(html) <= TARGET_BYTES and len(html.encode("utf-8")) <= TARGET_BYTES:
        return html
    return _compress_oversize_word_html(html, progress)


def _canonicalize_newlines(raw_html: str) -> str:
    if "\r" in raw_html:
        return raw_html.replace("\r\n", "\n").replace("\r", "\n").replace("\n", "\r\n")
    return raw_html.replace("\n", "\r\n")


@dataclass(frozen=True, slots=True)
class _BodySelfCheckContext:
    source: Path
    matching: Mapping[str, object]
    plain_text: str
    paragraph_texts: Sequence[str]
    docx_package: DocxPackage | None = None
    heading_outline: Sequence[OutlineHeading] | None = None


def _check_captions(
    check: _BodySelfCheckContext,
    progress: BudgetProgress,
) -> str | None:
    outcome = compare_caption_numbers(
        docx_caption_numbers(check.source, package=check.docx_package),
        check.paragraph_texts,
    )
    if outcome is None:
        return None
    progress.note(outcome.note)
    return outcome.summary


def _check_text_envelope(
    check: _BodySelfCheckContext,
    progress: BudgetProgress,
) -> str | None:
    parsed = docx_body_paragraphs(check.source, package=check.docx_package)
    if parsed is None or not parsed[0]:
        return None
    paragraphs, toc_ends = parsed
    try:
        outline = (
            check.heading_outline
            if check.heading_outline is not None
            else extract_docx_heading_outline(
                check.source, check.matching, package=check.docx_package
            )
        )
        heading_texts = tuple(item.text for item in outline if item.text)
    except Exception:  # noqa: BLE001 - outline optional for text self-check
        heading_texts = ()
    outcome = compare_text_envelope(
        TextEnvelopeInput(
            paragraphs=paragraphs, toc_ends=toc_ends, heading_texts=heading_texts
        ),
        check.plain_text,
    )
    if outcome is None:
        return None
    progress.note(outcome.note)
    return outcome.summary


def _run_body_self_checks_ctx(
    check: _BodySelfCheckContext,
    progress: BudgetProgress,
) -> tuple[str, bool]:
    checks: list[tuple[str, Callable[[], str | None]]] = [
        ("图表自检", lambda: _check_captions(check, progress)),
        ("文字自检", lambda: _check_text_envelope(check, progress)),
    ]
    results: list[str | None] = []
    for label, fn in checks:
        try:
            results.append(fn())
        except Exception as exc:  # noqa: BLE001 - self-check fail-soft
            progress.note(f"  [warn] {label}未能完成：{type(exc).__name__}: {exc}")
            results.append(None)
    ran = [res for res in results if res is not None]
    return ("；".join(ran) if ran and all(ran) else ""), bool(ran)


def run_body_self_checks(
    source: Path,
    matching: Mapping[str, object],
    plain_text: str,
    paragraph_texts: Sequence[str],
    progress: BudgetProgress,
) -> tuple[str, bool]:
    """Run caption and text-envelope self-checks fail-softly on rendered body content."""
    return _run_body_self_checks_ctx(
        _BodySelfCheckContext(source, matching, plain_text, paragraph_texts),
        progress,
    )


def _require_substantive_body(body: Tag | None) -> Tag:
    if body is None or (not body.get_text(strip=True) and body.find("img") is None):
        raise ConversionError("转换结果为空，未生成 HTML。")
    return body


def _serialize_and_budget_html(soup: BeautifulSoup, progress: BudgetProgress) -> bytes:
    raw_html = str(soup)
    canonical_html = _canonicalize_newlines(raw_html)
    del raw_html
    if len(canonical_html) <= TARGET_BYTES:
        content = canonical_html.encode("utf-8")
        if len(content) <= TARGET_BYTES:
            return content
        del content
    compressed = _compress_oversize_word_html(canonical_html, progress)
    del canonical_html
    return compressed.encode("utf-8")


def _run_finalize_self_checks(
    req: FinalizeHtmlRequest,
    body_plain: str,
    body_paragraphs: Sequence[str],
    progress: BudgetProgress,
) -> tuple[str, bool]:
    ctx = _BodySelfCheckContext(
        req.source,
        req.matching,
        body_plain,
        body_paragraphs,
        docx_package=req.docx_package,
        heading_outline=req.heading_outline,
    )
    return _run_body_self_checks_ctx(ctx, progress)


def finalize_word_html(
    req: FinalizeHtmlRequest,
    progress: BudgetProgress,
) -> FinalizeHtmlOutcome:
    """Merge fragments/forecast tables, enforce budget, write output, and run self-checks."""
    soup = BeautifulSoup(req.final_html, "html.parser")
    if soup.body is None:
        raise ConversionError("转换结果为空，未生成 HTML。")
    stripped = wants_forecast_strip(
        req.modes, forecast_tables=req.forecast_tables
    ) and strip_forecast_tables(soup)
    if stripped:
        progress.note("已按设置省略文末三大财务预测表")
    has_body = bool({"body", "weekly"} & set(req.modes))
    if has_body:
        _require_substantive_body(soup.body)
    body_plain = soup.get_text(" ")
    body_paragraphs = [p.get_text() for p in soup.find_all("p")]
    assemble_merged_body_soup(
        soup,
        req.fragments,
        req.forecast_blocks,
        summary_only=list(req.modes) == ["summary"],
    )
    if req.forecast_blocks:
        progress.note("已按设置在摘要后附上文末三大财务预测表")
    _require_substantive_body(soup.body)
    content = _serialize_and_budget_html(soup, progress)
    del soup
    req.output.write_bytes(content)
    warn_if_oversize(len(content), on_note=progress.note)
    self_check, checks_ran = (
        _run_finalize_self_checks(req, body_plain, body_paragraphs, progress)
        if has_body
        else ("", False)
    )
    return FinalizeHtmlOutcome(
        html_bytes=len(content),
        forecast_stripped=bool(stripped),
        self_check=self_check,
        checks_ran=checks_ran,
    )
