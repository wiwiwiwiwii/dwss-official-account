"""PDF / PPT / PPTX conversion pipeline with A-1 parallel encoding and A-2 size budget.

Keeps all `pypdfium2` calls on the caller thread while fanning out Pillow PNG/JPEG
encoding across a bounded `ThreadPoolExecutor` (`ENCODE_WORKERS = 4`,
`MAX_IN_FLIGHT = 8`). Uses `domain.self_check` lower-bound decisions to early-abort
doomed intermediate tiers and re-optimize PNG pages (`optimize=True`, largest first)
before stepping down resolution.
"""

from __future__ import annotations

import base64
import functools
import json
import tempfile
from collections import deque
from collections.abc import Callable, Sequence
from concurrent.futures import Future, ThreadPoolExecutor
from dataclasses import asdict, dataclass, field, replace
from pathlib import Path
from typing import TYPE_CHECKING, Protocol, cast

from report_to_wechat.adapters import ooxml as _ooxml
from report_to_wechat.app.ports import SlideError, SlideExporter
from report_to_wechat.domain import self_check as _sc
from report_to_wechat.domain.titles import StyledLine, extract_slide_title
from report_to_wechat.domain.wechat_style import WECHAT_FONT_FAMILY

if TYPE_CHECKING:
    from PIL import Image

    from report_to_wechat.adapters.pdf_pdfium import PdfiumDocument

SLIDE_SUFFIXES: tuple[str, ...] = (".pdf", ".ppt", ".pptx")
MAX_PAGES = 200
EXPORT_TIMEOUT_S = 300.0
ENCODE_WORKERS = 4
MAX_IN_FLIGHT = 8
SLIDE_PNG_COMPRESS_LEVEL = 6

BODY_STYLE = (
    "margin:24px auto; padding:0 20px; max-width:860px; background:#ffffff; "
    f"color:#000000; font-family:{WECHAT_FONT_FAMILY}; font-size:14px; "
    "line-height:2; text-align:left; word-break:break-word;"
)
PAGE_STYLE = "margin:0 0 0.8em 0; text-indent:0; text-align:center; line-height:1;"
LAST_PAGE_STYLE = "margin:0; text-indent:0; text-align:center; line-height:1;"
IMAGE_STYLE = "display:block; max-width:100%; height:auto; margin:0 auto; border:0;"
_HTML_HEAD = (
    '<!DOCTYPE html>\n<html lang="zh-CN">\n<head>\n<meta charset="utf-8"/>\n'
    '<meta content="width=device-width, initial-scale=1" name="viewport"/>\n'
    f'<title>slides_output</title>\n</head>\n<body style="{BODY_STYLE}">'
)
_HTML_TAIL = "</body>\n</html>\n"
_HTML_ENVELOPE_BYTES = len(_HTML_HEAD.encode("utf-8")) + len(_HTML_TAIL.encode("utf-8"))
_RECOVERABLE_ERRORS = (SlideError, OSError, RuntimeError, ValueError, TypeError)
_WARN_NO_TITLE = "[warn] 首页没有可读的文字（可能是扫描件或文字已转曲），标题请手动填写"
_WARN_SKIP_FMT = "[warn] 第 {} 页未能转成图片，已跳过，请对照原文人工补充：{}"

PageEncoder = Callable[["Image.Image"], tuple[str, bytes]]
PngReoptimizer = Callable[[bytes], bytes]
PageProgressCallback = Callable[[int, int], None]


class SlideProgress(Protocol):
    """Progress reporter interface compatible with the conversion worker CLI."""

    def plan(self, total: int) -> None: ...
    def step(self, text: str) -> None: ...
    def add_step(self, text: str, kind: str, **work: float | int | str) -> None: ...
    def note(self, text: str) -> None: ...


@dataclass(frozen=True, slots=True)
class EncodedPage:
    """Single encoded slide page ready to be embedded as a data URI."""

    page_number: int
    data: bytes
    width: int
    height: int
    mime: str
    png_optimized: bool = False


def _clamp(value: int, hi: int) -> int:
    return max(1, min(hi, value))


@dataclass(frozen=True, slots=True)
class SlidePipelineOptions:
    """Optional overrides for `convert_slides` (budget thresholds, workers, encoders)."""

    target_bytes: int = _sc.TARGET_BYTES
    max_pages: int = MAX_PAGES
    export_timeout_s: float = EXPORT_TIMEOUT_S
    encode_workers: int = ENCODE_WORKERS
    max_in_flight: int = MAX_IN_FLIGHT
    encoder: PageEncoder | None = None
    png_reoptimizer: PngReoptimizer | None = None

    def __post_init__(self) -> None:
        set_attr = object.__setattr__
        set_attr(self, "encode_workers", _clamp(self.encode_workers, ENCODE_WORKERS))
        set_attr(self, "max_in_flight", _clamp(self.max_in_flight, MAX_IN_FLIGHT))


@dataclass(frozen=True, slots=True)
class RenderOptions:
    """Configuration for a single `render_pages` pass over a PDF."""

    width_cap: int | None = None
    previous: dict[int, EncodedPage] | None = None
    fail_soft: bool = False
    allow_early_abort: bool = False
    pipeline: SlidePipelineOptions = field(default_factory=SlidePipelineOptions)
    on_page: PageProgressCallback | None = None


@dataclass(frozen=True, slots=True)
class RenderPassResult:
    """Outcome of rendering and encoding one resolution pass of a PDF."""

    pages: tuple[EncodedPage, ...]
    failures: tuple[tuple[int, str], ...]
    default_widths: dict[int, float]
    aborted: bool = False


@dataclass(frozen=True, slots=True)
class SlideConversionResult:
    """Final conversion metadata and output byte size returned by `convert_slides`."""

    title: str
    main_title: str
    subtitle: str
    report_kind: str
    self_check: str
    self_check_hint: str
    pages: int
    html_bytes: int

    def to_metadata_dict(self) -> dict[str, str | int]:
        """Serialize to the legacy-compatible worker metadata JSON dictionary."""
        return cast(dict[str, str | int], asdict(self))


def _encode_slide_page(
    num: int, im: Image.Image, enc: PageEncoder | None
) -> EncodedPage:
    if enc is not None:
        mime, data = enc(im)
        return EncodedPage(num, data, im.width, im.height, mime)
    from report_to_wechat.adapters.image_render import image_codec as _c

    lvl = SLIDE_PNG_COMPRESS_LEVEL
    r = _c.encode_near_lossless_result(im, png_compress_level=lvl, png_optimize=False)
    return EncodedPage(num, r.data, im.width, im.height, r.mime, r.png_optimized)


def default_slide_encoder(image: Image.Image) -> tuple[str, bytes]:
    """Encode a slide page with fast PNG level 6 (`optimize=False`) or JPEG q90."""
    res = _encode_slide_page(0, image, None)
    return res.mime, res.data


def is_slide_source(path: Path | str) -> bool:
    """Return True when `path` has a `.pdf`, `.ppt`, or `.pptx` suffix."""
    return Path(path).suffix.lower() in SLIDE_SUFFIXES


def _page_byte_parts(page: EncodedPage, *, is_last: bool) -> tuple[int, int]:
    style = LAST_PAGE_STYLE if is_last else PAGE_STYLE
    tag = f'<p style="{style}"><img alt="" src="data:{page.mime};base64," style="{IMAGE_STYLE}"/></p>'
    fixed = len(tag.encode("utf-8")) + (0 if is_last else 1)
    b64 = 4 * ((len(page.data) + 2) // 3)
    can_opt = page.mime == "image/png" and not page.png_optimized
    return (fixed, b64) if can_opt else (fixed + b64, 0)


def _measure_pages_breakdown(pages: Sequence[EncodedPage]) -> tuple[int, int]:
    fixed_bytes, png_b64_bytes, last = _HTML_ENVELOPE_BYTES, 0, len(pages) - 1
    for idx, page in enumerate(pages):
        fixed, png = _page_byte_parts(page, is_last=idx == last)
        fixed_bytes += fixed
        png_b64_bytes += png
    return fixed_bytes, png_b64_bytes


def build_html(pages: Sequence[EncodedPage]) -> str:
    """Assemble WeChat-compliant single-column slide HTML from encoded pages."""
    last_index = len(pages) - 1
    return (
        _HTML_HEAD
        + "\n".join(
            f'<p style="{LAST_PAGE_STYLE if idx == last_index else PAGE_STYLE}">'
            f'<img alt="" src="data:{page.mime};base64,'
            f'{base64.b64encode(page.data).decode("ascii")}" style="{IMAGE_STYLE}"/></p>'
            for idx, page in enumerate(pages)
        )
        + _HTML_TAIL
    )


def source_stats(
    source: Path, *, pptx_counts: _sc.PptxSlideCounts | None = None
) -> dict[str, str | int]:
    """Collect cheap ETA stats (`kind`, `size`, and optional `pages`) for a slide file."""
    kind = "pdf" if source.suffix.lower() == ".pdf" else "ppt"
    stats: dict[str, str | int] = {"kind": kind, "size": source.stat().st_size}
    if kind == "pdf":
        from report_to_wechat.adapters import pdf_pdfium as _pdf

        stats["pages"] = _pdf.pdf_page_count(source)
    else:
        counts = (
            pptx_counts if pptx_counts is not None else _ooxml.pptx_slide_counts(source)
        )
        if counts is not None:
            stats["pages"] = counts.visible
    return stats


def validate_ppt_source(
    source: Path,
    *,
    max_pages: int = MAX_PAGES,
    pptx_counts: _sc.PptxSlideCounts | None = None,
) -> _sc.PptxSlideCounts | None:
    """Refuse encrypted `.ppt`/`.pptx` and >`max_pages` decks before launching PowerPoint."""
    if source.suffix.lower() == ".pptx":
        if not _ooxml.is_pptx_zip_package(source):
            raise SlideError(
                "这份 .pptx 不是有效的 PowerPoint 文件（加了打开密码或已损坏），无法转换。"
            )
        counts = (
            pptx_counts if pptx_counts is not None else _ooxml.pptx_slide_counts(source)
        )
        if counts is not None and counts.visible > max_pages:
            raise SlideError(
                f"页数超过 {max_pages} 页（共 {counts.visible} 页），不像 PPT 报告，已停止。"
            )
        return counts
    if _ooxml.is_ppt_encrypted(source):
        raise SlideError("PPT 有打开密码，无法转换：请先另存一份不加密的文件。")
    return None


_PendingPayload = Future[EncodedPage] | Exception | None


@dataclass(slots=True)
class _PassAccumulator:
    last_page: int = 0
    pages: list[EncodedPage] = field(default_factory=list)
    failures: list[tuple[int, str]] = field(default_factory=list)
    default_widths: dict[int, float] = field(default_factory=dict)
    fixed_bytes: int = _HTML_ENVELOPE_BYTES
    png_b64_bytes: int = 0
    aborted: bool = False

    def append_page(self, page: EncodedPage) -> None:
        self.pages.append(page)
        fixed, png = _page_byte_parts(page, is_last=page.page_number == self.last_page)
        self.fixed_bytes += fixed
        self.png_b64_bytes += png


def _handle_page_error(
    acc: _PassAccumulator, num: int, exc: Exception, opts: RenderOptions
) -> None:
    if opts.previous is not None and num in opts.previous:
        acc.append_page(opts.previous[num])
    elif not opts.fail_soft:
        raise exc
    else:
        acc.failures.append((num, f"{type(exc).__name__}: {exc}"))


def _drain_window(
    pending: deque[tuple[int, _PendingPayload]],
    acc: _PassAccumulator,
    total_pages: int,
    opts: RenderOptions,
    *,
    limit: int,
) -> None:
    while len(pending) > limit and not acc.aborted:
        page_number, payload = pending.popleft()
        if isinstance(payload, Exception):
            _handle_page_error(acc, page_number, payload, opts)
        elif isinstance(payload, Future):
            try:
                acc.append_page(payload.result())
            except Exception as exc:  # noqa: BLE001 — fail-soft page error isolation
                _handle_page_error(acc, page_number, exc, opts)
        if opts.on_page is not None:
            opts.on_page(page_number, total_pages)
        if opts.allow_early_abort and page_number < acc.last_page:
            acc.aborted = _sc.can_early_abort_tier(
                acc.fixed_bytes,
                acc.png_b64_bytes,
                target_bytes=opts.pipeline.target_bytes,
            )


def _submit_page_work(
    doc: PdfiumDocument,
    pool: ThreadPoolExecutor,
    index: int,
    acc: _PassAccumulator,
    opts: RenderOptions,
) -> _PendingPayload:
    page_number = index + 1
    if opts.previous is not None and page_number not in opts.previous:
        return None
    try:
        rendered = doc.render_page(index, width_cap=opts.width_cap)
    except Exception as exc:  # noqa: BLE001 — single-page render isolation
        return exc
    acc.default_widths[page_number] = rendered.default_width
    return pool.submit(
        _encode_slide_page, page_number, rendered.image, opts.pipeline.encoder
    )


def _check_pdf_page_count(count: int, max_pages: int) -> None:
    if count == 0:
        raise SlideError("PDF 没有页面。")
    if count > max_pages:
        msg = f"页数超过 {max_pages} 页（共 {count} 页），不像 PPT 报告，已停止。"
        raise SlideError(msg)


def _render_open_document(doc: PdfiumDocument, opts: RenderOptions) -> RenderPassResult:
    count = len(doc)
    _check_pdf_page_count(count, opts.pipeline.max_pages)
    last_page = max(opts.previous) if opts.previous else count
    acc = _PassAccumulator(last_page=last_page)
    pending: deque[tuple[int, _PendingPayload]] = deque()
    limit = _clamp(opts.pipeline.max_in_flight, MAX_IN_FLIGHT) - 1
    workers = _clamp(opts.pipeline.encode_workers, ENCODE_WORKERS)
    with ThreadPoolExecutor(max_workers=workers) as pool:
        try:
            for idx in range(count):
                _drain_window(pending, acc, count, opts, limit=limit)
                if acc.aborted:
                    break
                pending.append((idx + 1, _submit_page_work(doc, pool, idx, acc, opts)))
            _drain_window(pending, acc, count, opts, limit=0)
        finally:
            for _, payload in pending:
                if isinstance(payload, Future):
                    payload.cancel()
    if not acc.aborted and not acc.pages:
        err = acc.failures[0][1] if acc.failures else ""
        raise SlideError(f"全部 {count} 页都未能转成图片：{err}")
    return RenderPassResult(
        tuple(acc.pages), tuple(acc.failures), acc.default_widths, acc.aborted
    )


def render_pages(
    pdf_path: Path, *, options: RenderOptions | None = None
) -> RenderPassResult:
    """Render and encode a PDF using main-thread pdfium and bounded thread encoding."""
    from report_to_wechat.adapters import pdf_pdfium as _pdf

    opts = RenderOptions() if options is None else options
    try:
        with _pdf.open_pdf(pdf_path) as doc:
            return _render_open_document(doc, opts)
    except _RECOVERABLE_ERRORS:
        if opts.previous is not None:
            return RenderPassResult(tuple(opts.previous.values()), (), {}, False)
        raise


def _apply_reopt_wave(
    pool: ThreadPoolExecutor,
    updated: list[EncodedPage],
    wave: Sequence[int],
    reopt: PngReoptimizer,
) -> int:
    def _safe(raw: bytes) -> bytes:
        try:
            return reopt(raw)
        except _RECOVERABLE_ERRORS:
            return raw

    saved = 0
    for idx, fut in [(i, pool.submit(_safe, updated[i].data)) for i in wave]:
        nd, old = fut.result(), updated[idx]
        if len(nd) < len(old.data):
            saved += 4 * ((len(old.data) + 2) // 3 - (len(nd) + 2) // 3)
            nd_best = nd
        else:
            nd_best = old.data
        updated[idx] = replace(old, data=nd_best, png_optimized=True)
    return saved


def _should_reopt(fixed: int, png: int, *, is_final: bool, target: int) -> bool:
    cur = fixed + png
    if cur <= target or png == 0:
        return False
    if is_final:
        return True
    snap = _sc.SizeBudgetSnapshot(fixed, png, cur, target, is_final_tier=False)
    return _sc.decide_tier_action(snap).action is _sc.BudgetTierAction.REOPTIMIZE_PNG


def _maybe_reoptimize_tier(
    pages: list[EncodedPage], *, is_final: bool, opts: SlidePipelineOptions
) -> list[EncodedPage]:
    fixed, png = _measure_pages_breakdown(pages)
    if not _should_reopt(fixed, png, is_final=is_final, target=opts.target_bytes):
        return pages
    cur = fixed + png
    ids = [
        i for i, p in enumerate(pages) if p.mime == "image/png" and not p.png_optimized
    ]
    ids.sort(key=lambda i: len(pages[i].data), reverse=True)
    reopt = opts.png_reoptimizer
    if reopt is None:
        from report_to_wechat.adapters.image_render import image_codec as _c

        reopt = _c.reoptimize_png_bytes
    updated, w = list(pages), _clamp(opts.encode_workers, ENCODE_WORKERS)
    with ThreadPoolExecutor(max_workers=w) as pool:
        for s in range(0, len(ids), w):
            if cur <= opts.target_bytes:
                break
            cur -= _apply_reopt_wave(pool, updated, ids[s : s + w], reopt)
    return updated


@dataclass(slots=True)
class _BudgetState:
    pages: list[EncodedPage]
    current_bytes: int
    default_widths: dict[int, float]
    progress: SlideProgress
    opts: SlidePipelineOptions
    last_cap: int


def _log_page(progress: SlideProgress, done: int, total: int) -> None:
    if done == total or done % 10 == 0:
        progress.note(f"  -> 第 {done}/{total} 页")


def _run_budget_tier(
    doc: PdfiumDocument, st: _BudgetState, cap: int, *, is_final: bool
) -> None:
    w, nums, prog = st.default_widths, [p.page_number for p in st.pages], st.progress
    if not nums or all(min(w[n], cap) == min(w[n], st.last_cap) for n in nums):
        return
    sz = _sc.format_size_mb(st.current_bytes)
    prog.note(f"体积控制：成品 {sz} 超过 9 MB，按 {cap} 宽重新渲染")
    ratio = sum(min(w[n], cap) ** 2 for n in nums) / sum(w[n] ** 2 for n in nums)
    step = f"体积控制：按 {cap} 宽重新渲染（共 {len(doc)} 页）"
    prog.add_step(step, "slides", ratio=ratio)
    prev, cb = {p.page_number: p for p in st.pages}, functools.partial(_log_page, prog)
    ro = RenderOptions(cap, prev, False, not is_final, st.opts, cb)
    retried = _render_open_document(doc, ro)
    del prev
    if retried.aborted:
        prog.note(f"体积控制：按 {cap} 宽，下界仍超 9 MB，提前进入下一档")
        return
    st.last_cap, rp = cap, list(retried.pages)
    st.pages = _maybe_reoptimize_tier(rp, is_final=is_final, opts=st.opts)
    st.current_bytes = sum(_measure_pages_breakdown(st.pages))
    prog.note(f"体积控制：按 {cap} 宽，成品 {_sc.format_size_mb(st.current_bytes)}")


def _apply_size_budget(
    doc: PdfiumDocument,
    first_pages: list[EncodedPage],
    widths: dict[int, float],
    prog: SlideProgress,
    opts: SlidePipelineOptions,
) -> tuple[int, str]:
    from report_to_wechat.adapters import pdf_pdfium as _pdf

    pages = _maybe_reoptimize_tier(first_pages, is_final=False, opts=opts)
    cur = sum(_measure_pages_breakdown(pages))
    st = _BudgetState(pages, cur, widths, prog, opts, _pdf.RENDER_WIDTH)
    last_idx = len(_sc.SLIDE_WIDTH_TIERS) - 1
    try:
        for idx, cap in enumerate(_sc.SLIDE_WIDTH_TIERS):
            if st.current_bytes <= opts.target_bytes:
                break
            _run_budget_tier(doc, st, cap, is_final=idx == last_idx)
    except _RECOVERABLE_ERRORS as exc:
        err = f"{type(exc).__name__}: {exc}"
        prog.note(f"体积控制未能完成，按 {st.last_cap} 宽交付：{err}")
    return len(st.pages), build_html(st.pages)


def _render_pdf_with_budget(
    pdf_path: Path,
    stats: dict[str, str | int],
    prog: SlideProgress,
    opts: SlidePipelineOptions,
) -> tuple[int, list[StyledLine], tuple[tuple[int, str], ...], int, str]:
    from report_to_wechat.adapters import pdf_pdfium as _pdf

    with _pdf.open_pdf(pdf_path) as doc:
        n = len(doc)
        if "pages" not in stats:
            stats["pages"] = n
            prog.note("[stats] " + json.dumps(stats, ensure_ascii=False))
        prog.step(f"逐页渲染图片（共 {n} 页）")
        try:
            lines = doc.extract_first_page_lines()
        except _RECOVERABLE_ERRORS as exc:
            lines, err = [], f"{type(exc).__name__}: {exc}"
            prog.note(f"[warn] 未能读取首页文字，标题请手动填写：{err}")
        ro = RenderOptions(
            fail_soft=True, pipeline=opts, on_page=functools.partial(_log_page, prog)
        )
        first = _render_open_document(doc, ro)
        fails, widths, pages = first.failures, first.default_widths, list(first.pages)
        del first
        delivered, html = _apply_size_budget(doc, pages, widths, prog, opts)
    return n, lines, fails, delivered, html


def _prepare_pdf_source(
    src: Path,
    tmp: Path,
    prog: SlideProgress,
    exp: SlideExporter | None,
    opts: SlidePipelineOptions,
) -> Path:
    if src.suffix.lower() == ".pdf":
        prog.step("读取 PDF")
        return src
    if exp is None:
        raise SlideError("缺少 PowerPoint 导出器，无法转换 .ppt/.pptx 文件。")
    prog.step("用 PowerPoint 导出 PDF")
    pdf_path = tmp / "slides.pdf"
    exp.export_to_pdf(src, pdf_path, on_log=prog.note, timeout_s=opts.export_timeout_s)
    return pdf_path


def _write_slide_output(
    out: Path,
    html: str,
    lines: Sequence[StyledLine],
    prog: SlideProgress,
    chk: _sc.SelfCheckOutcome,
) -> tuple[str, str, str, int]:
    prog.step("写出 HTML")
    content = html.encode("utf-8")
    out.write_bytes(content)
    if (warn := _sc.oversize_warning(len(content))) is not None:
        prog.note(warn)
    try:
        info = extract_slide_title(lines)
        main, sub, rkind = info.main_title, info.subtitle, info.report_kind
        if not info.raw_title:
            prog.note(_WARN_NO_TITLE)
    except _RECOVERABLE_ERRORS as exc:
        main, sub, rkind, err = "", "", "深度", f"{type(exc).__name__}: {exc}"
        prog.note(f"[warn] 首页标题未能整理，标题请手动填写：{err}")
    if chk.note:
        prog.note(chk.note)
    return main, sub, rkind, len(content)


def convert_slides(
    source: Path,
    output: Path,
    progress: SlideProgress,
    *,
    exporter: SlideExporter | None = None,
    options: SlidePipelineOptions | None = None,
) -> SlideConversionResult:
    """Convert a `.pdf`/`.ppt`/`.pptx` file to WeChat-compliant HTML with metadata."""
    opts = SlidePipelineOptions() if options is None else options
    kind, p = "pdf" if source.suffix.lower() == ".pdf" else "ppt", progress
    pptx_cnt = _ooxml.pptx_slide_counts(source) if kind == "ppt" else None
    try:
        stats = source_stats(source, pptx_counts=pptx_cnt)
    except _RECOVERABLE_ERRORS:
        stats = {"kind": kind}
    p.note("[stats] " + json.dumps(stats, ensure_ascii=False))
    p.note(f"[modes] slides-{kind}")
    p.plan(3)
    if kind == "ppt":
        validate_ppt_source(source, max_pages=opts.max_pages, pptx_counts=pptx_cnt)
    with tempfile.TemporaryDirectory(
        prefix="slides_", dir=output.parent, ignore_cleanup_errors=True
    ) as tmp:
        pdf_p = _prepare_pdf_source(source, Path(tmp), p, exporter, opts)
        n, lines, fails, done, html = _render_pdf_with_budget(pdf_p, stats, p, opts)
    for num, err in fails:
        p.note(_WARN_SKIP_FMT.format(num, err))
    chk = _sc.reconcile_slide_pages(
        done, n, expected_pptx=pptx_cnt, failed_page_count=len(fails)
    )
    main, sub, rkind, sz = _write_slide_output(output, html, lines, p, chk)
    return SlideConversionResult(sub, main, sub, rkind, chk.summary, chk.hint, done, sz)
