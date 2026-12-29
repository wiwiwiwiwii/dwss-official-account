"""Typed single-threaded adapter around `pypdfium2` for PDF inspection and rasterization.

PDFium's C library is not thread-safe. `PdfiumDocument` binds every opened handle
to the thread that created it and raises `RuntimeError` if accessed from any
other thread, while callers may hand off returned Pillow `RGB` images to worker
threads for parallel encoding.
"""

from __future__ import annotations

import ctypes
import math
import threading
from dataclasses import dataclass
from fractions import Fraction
from pathlib import Path
from types import TracebackType
from typing import Protocol, cast

import pypdfium2 as _pdfium  # type: ignore[import-untyped]
import pypdfium2.raw as _pdfium_raw  # type: ignore[import-untyped]
from PIL import Image

from report_to_wechat.adapters.image_render import flatten_pil_image
from report_to_wechat.app.ports import SlideError
from report_to_wechat.domain.titles import StyledLine

RENDER_WIDTH = 1920
MIN_DEFAULT_WIDTH = 1600
TARGET_SCREEN_HEIGHT = 1080
MAX_RENDER_HEIGHT = 6000

_CLOSE_ERRORS = (
    _pdfium.PdfiumError,
    OSError,
    RuntimeError,
    ValueError,
    TypeError,
    AttributeError,
)


class _Closable(Protocol):
    def close(self) -> object: ...


class _RawPdfBitmap(Protocol):
    def to_pil(self) -> Image.Image: ...

    def close(self) -> object: ...


class _RawPdfTextPage(Protocol):
    raw: object

    def count_chars(self) -> int: ...

    def close(self) -> object: ...


class _RawPdfPage(Protocol):
    def get_size(self) -> tuple[float, float]: ...

    def render(
        self,
        *,
        scale: float,
        may_draw_forms: bool,
        fill_color: tuple[int, int, int, int],
    ) -> _RawPdfBitmap: ...

    def get_textpage(self) -> _RawPdfTextPage: ...

    def close(self) -> object: ...


class _RawPdfDocument(Protocol):
    def __len__(self) -> int: ...

    def __getitem__(self, index: int) -> _RawPdfPage: ...

    def close(self) -> object: ...


class _FsMatrix(Protocol):
    a: float
    b: float
    c: float
    d: float


@dataclass(frozen=True, slots=True)
class PageRenderPlan:
    """Computed default pixel width and pdfium raster scale for a single page."""

    default_width: float
    scale: float


@dataclass(frozen=True, slots=True)
class RenderedPage:
    """Single rasterized PDF page as a white-flattened RGB Pillow image."""

    page_number: int
    image: Image.Image
    default_width: float


def close_quietly(handle: _Closable | None) -> None:
    """Close a pdfium resource without masking earlier results or errors."""
    if handle is None:
        return
    try:
        handle.close()
    except _CLOSE_ERRORS:
        return


def compute_page_render_plan(
    page_width: float,
    page_height: float,
    *,
    width_cap: int | None = None,
) -> PageRenderPlan:
    """Compute exact target width and pdfium scale factor for a page in points.

    Uses `math.nextafter(..., 0.0)` because pdfium rounds pixel dimensions up.
    """
    if page_width <= 0 or page_height <= 0:
        raise SlideError(
            f"PDF 页面尺寸无效（{page_width} x {page_height}），无法渲染。"
        )
    width_frac = Fraction(page_width)
    height_frac = Fraction(page_height)
    default_width = max(
        Fraction(MIN_DEFAULT_WIDTH),
        min(
            Fraction(RENDER_WIDTH),
            Fraction(TARGET_SCREEN_HEIGHT) * width_frac / height_frac,
        ),
    )
    scale = min(default_width / width_frac, Fraction(MAX_RENDER_HEIGHT) / height_frac)
    if width_cap is not None:
        scale *= min(default_width, Fraction(width_cap)) / default_width
    return PageRenderPlan(
        default_width=float(default_width),
        scale=math.nextafter(float(scale), 0.0),
    )


def flatten_to_rgb(image: Image.Image) -> Image.Image:
    """Ensure a rendered bitmap is white-backed RGB with no alpha or transparency metadata."""
    return flatten_pil_image(image)


def _require_main_thread(action: str) -> None:
    if threading.current_thread() is not threading.main_thread():
        raise RuntimeError(f"PdfiumDocument must only be {action} from the main thread")


def _flush_styled_line(
    chars: list[str],
    sizes: list[float],
    lines: list[StyledLine],
) -> None:
    raw_text = "".join(chars)
    decoded = (
        raw_text.encode("utf-16", "surrogatepass").decode("utf-16", "replace").strip()
    )
    if decoded and sizes:
        ordered = sorted(sizes)
        median_size = ordered[len(ordered) // 2]
        lines.append(StyledLine(text=decoded, font_size=median_size))
    chars.clear()
    sizes.clear()


def _scaled_char_font_size(
    textpage_raw: object,
    index: int,
    matrix: object,
) -> float:
    size = float(_pdfium_raw.FPDFText_GetFontSize(textpage_raw, index))
    matrix_ref = ctypes.byref(cast(ctypes.Structure, matrix))
    if _pdfium_raw.FPDFText_GetMatrix(textpage_raw, index, matrix_ref):
        typed = cast(_FsMatrix, matrix)
        determinant = abs(typed.a * typed.d - typed.b * typed.c)
        size *= determinant**0.5
    return size


def _read_textpage_lines(textpage: _RawPdfTextPage) -> list[StyledLine]:
    lines: list[StyledLine] = []
    chars: list[str] = []
    sizes: list[float] = []
    matrix = _pdfium_raw.FS_MATRIX()
    char_count = int(textpage.count_chars())
    for index in range(char_count):
        code = int(_pdfium_raw.FPDFText_GetUnicode(textpage.raw, index))
        char = chr(code) if 0 < code < 0x110000 else ""
        if char in ("\r", "\n"):
            _flush_styled_line(chars, sizes, lines)
            continue
        chars.append(char)
        if not char.strip():
            continue
        size = _scaled_char_font_size(textpage.raw, index, matrix)
        if size > 0:
            sizes.append(round(size, 2))
    _flush_styled_line(chars, sizes, lines)
    return lines


class PdfiumDocument:
    """Thread-affine wrapper around an open `pypdfium2.PdfDocument` handle."""

    def __init__(self, raw_doc: _RawPdfDocument, source_path: Path) -> None:
        _require_main_thread("opened")
        self._doc: _RawPdfDocument | None = raw_doc
        self._source_path = source_path
        self._owner_thread_id = threading.get_ident()

    def _require_open_on_owner_thread(self) -> _RawPdfDocument:
        _require_main_thread("accessed")
        if threading.get_ident() != self._owner_thread_id:
            raise RuntimeError(
                "PdfiumDocument must only be accessed from the thread that opened it"
            )
        if self._doc is None:
            raise SlideError(f"PDF 句柄已关闭：{self._source_path.name}")
        return self._doc

    def __len__(self) -> int:
        return len(self._require_open_on_owner_thread())

    def __enter__(self) -> PdfiumDocument:
        self._require_open_on_owner_thread()
        return self

    def __exit__(
        self,
        _exc_type: type[BaseException] | None,
        _exc_value: BaseException | None,
        _traceback: TracebackType | None,
    ) -> None:
        self.close()

    def close(self) -> None:
        """Close the underlying pdfium document quietly on its owning main thread."""
        _require_main_thread("closed")
        if threading.get_ident() != self._owner_thread_id:
            raise RuntimeError(
                "PdfiumDocument must only be closed from the thread that opened it"
            )
        doc = self._doc
        self._doc = None
        close_quietly(doc)

    def extract_first_page_lines(self) -> list[StyledLine]:
        """Extract reading-order text lines and median font sizes from page 1."""
        doc = self._require_open_on_owner_thread()
        if len(doc) == 0:
            return []
        page: _RawPdfPage | None = None
        textpage: _RawPdfTextPage | None = None
        try:
            page = doc[0]
            textpage = page.get_textpage()
            return _read_textpage_lines(textpage)
        finally:
            close_quietly(textpage)
            close_quietly(page)

    def render_page(
        self,
        page_index: int,
        *,
        width_cap: int | None = None,
    ) -> RenderedPage:
        """Rasterize a single 0-based page index on the owner thread to RGB."""
        doc = self._require_open_on_owner_thread()
        page: _RawPdfPage | None = None
        bitmap: _RawPdfBitmap | None = None
        try:
            page = doc[page_index]
            width, height = page.get_size()
            plan = compute_page_render_plan(width, height, width_cap=width_cap)
            bitmap = page.render(
                scale=plan.scale,
                may_draw_forms=True,
                fill_color=(255, 255, 255, 255),
            )
            image = flatten_to_rgb(bitmap.to_pil())
            return RenderedPage(
                page_number=page_index + 1,
                image=image,
                default_width=plan.default_width,
            )
        finally:
            close_quietly(bitmap)
            close_quietly(page)


def open_pdf(pdf_path: Path) -> PdfiumDocument:
    """Open a PDF via pdfium on the main thread, translating password/corrupt errors."""
    _require_main_thread("opened")
    try:
        raw_doc = cast(_RawPdfDocument, _pdfium.PdfDocument(str(pdf_path)))
    except _pdfium.PdfiumError as exc:
        if "password" in str(exc).lower():
            raise SlideError(
                "PDF 有打开密码，无法转换：请先另存一份不加密的 PDF。"
            ) from exc
        raise SlideError(f"PDF 无法打开（文件损坏或不是 PDF）：{exc}") from exc
    return PdfiumDocument(raw_doc, pdf_path)


def pdf_page_count(pdf_path: Path) -> int:
    """Return the page count of a PDF, raising `SlideError` if unreadable."""
    with open_pdf(pdf_path) as document:
        return len(document)


def is_usable_pdf(pdf_path: Path) -> bool:
    """Return True when `pdf_path` exists, is non-empty, and opens with >= 1 page."""
    _require_main_thread("inspected")
    try:
        if not pdf_path.is_file() or pdf_path.stat().st_size == 0:
            return False
        with open_pdf(pdf_path) as document:
            return len(document) > 0
    except (SlideError, OSError, RuntimeError):
        return False


def extract_first_page_lines(pdf_path: Path) -> list[StyledLine]:
    """Open `pdf_path` and extract styled reading-order lines from page 1."""
    with open_pdf(pdf_path) as document:
        return document.extract_first_page_lines()
