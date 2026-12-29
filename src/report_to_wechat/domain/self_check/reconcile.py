"""Pure reconciliation checks for captions, body text envelopes, and slide counts."""

from __future__ import annotations

import re
from collections.abc import Sequence
from dataclasses import dataclass

CAPTION_RE = re.compile(r"^\s*(图|表)\s*(\d+)\s*[：:]")
SOURCE_LINE_RE = re.compile(
    r"^\s*(?:数据来源|资料来源|资料及数据来源|[Ss]ources?|注\s*\d*|单位)\s*[：:]"
)
MIN_ENVELOPE_KEY_LEN = 12


@dataclass(frozen=True)
class CaptionNumbers:
    """Figure and table caption numbers extracted from a source or output document."""

    figures: frozenset[int] = frozenset()
    tables: frozenset[int] = frozenset()


@dataclass(frozen=True)
class TextEnvelopeInput:
    """Source body paragraphs, TOC end indices, and heading texts for envelope checking."""

    paragraphs: tuple[str, ...]
    toc_ends: tuple[int, ...] = ()
    heading_texts: tuple[str, ...] = ()


@dataclass(frozen=True)
class PptxSlideCounts:
    """Total and hidden slide counts extracted from a .pptx package."""

    total: int
    hidden: int

    @property
    def visible(self) -> int:
        """Return count of non-hidden slides expected to be exported."""
        return self.total - self.hidden


@dataclass(frozen=True)
class SelfCheckOutcome:
    """Pure result of a reconciliation check (summary badge, log note, pass flag, UI hint)."""

    summary: str
    note: str
    passed: bool
    hint: str = ""


def loose_key(text: str) -> str:
    """Normalize text to lowercase ASCII alphanumerics and CJK characters for matching."""
    return re.sub(r"[^0-9A-Za-z一-鿿]+", "", text).lower()


def extract_caption_numbers(paragraph_texts: Sequence[str]) -> CaptionNumbers:
    """Extract leading `图N:` and `表N:` numbers from paragraph texts."""
    figures: set[int] = set()
    tables: set[int] = set()
    for text in paragraph_texts:
        match = CAPTION_RE.match(text)
        if match is None:
            continue
        number = int(match.group(2))
        if match.group(1) == "图":
            figures.add(number)
        else:
            tables.add(number)
    return CaptionNumbers(figures=frozenset(figures), tables=frozenset(tables))


def compare_caption_numbers(
    expected: CaptionNumbers | None,
    paragraph_texts: Sequence[str],
) -> SelfCheckOutcome | None:
    """Reconcile expected figure/table caption numbers against rendered paragraph texts."""
    if expected is None or (not expected.figures and not expected.tables):
        return None
    kept = extract_caption_numbers(paragraph_texts)
    parts: list[str] = []
    missing: list[str] = []
    for kind, expected_set, kept_set in (
        ("图", expected.figures, kept.figures),
        ("表", expected.tables, kept.tables),
    ):
        if not expected_set:
            continue
        missed = sorted(expected_set - kept_set)
        if missed:
            missing.append("、".join(f"{kind}{number}" for number in missed))
        else:
            parts.append(f"{len(expected_set)} 张{kind}")
    if missing:
        note = f"[warn] 图表自检：{'，'.join(missing)}被跳过，请人工检查并补充"
        return SelfCheckOutcome(summary="", note=note, passed=False)
    summary = "、".join(parts)
    return SelfCheckOutcome(
        summary=summary,
        note=f"图表自检：{summary}全部保留",
        passed=True,
    )


def _is_envelope_body_paragraph(text: str, key: str) -> bool:
    if len(key) < MIN_ENVELOPE_KEY_LEN:
        return False
    return not (CAPTION_RE.match(text) or SOURCE_LINE_RE.match(text))


def _format_missed_paragraph(text: str, last_heading: str) -> str:
    snippet = text[:15] + ("…" if len(text) > 15 else "")
    location = f"（{last_heading} 节下）" if last_heading else ""
    return f"「{snippet}」{location}"


def _scan_text_envelope(
    source: TextEnvelopeInput,
    keys: Sequence[str],
    out_key: str,
    anchors: Sequence[int],
) -> tuple[int, list[str]]:
    outline_keys = {loose_key(heading): heading for heading in source.heading_texts}
    begin = max(
        (end for end in source.toc_ends if end <= anchors[0]),
        default=anchors[0],
    )
    remaining = out_key
    total = 0
    misses: list[str] = []
    last_heading = ""
    for index in range(begin, anchors[-1] + 1):
        text = source.paragraphs[index]
        key = keys[index]
        if key in outline_keys:
            last_heading = outline_keys[key]
        if not _is_envelope_body_paragraph(text, key):
            continue
        total += 1
        if key in remaining:
            remaining = remaining.replace(key, " ", 1)
        else:
            misses.append(_format_missed_paragraph(text, last_heading))
    return total, misses


def _build_text_outcome(total: int, misses: Sequence[str]) -> SelfCheckOutcome:
    if misses:
        extra = f" 等{len(misses)}段" if len(misses) > 3 else ""
        shown = "、".join(misses[:3]) + extra
        note = f"[warn] 文字自检：正文 {total} 段中疑似跳过 {len(misses)} 段：{shown}，请人工检查并补充"
        return SelfCheckOutcome(summary="", note=note, passed=False)
    return SelfCheckOutcome(
        summary=f"正文 {total} 段",
        note=f"文字自检：正文 {total} 段全部保留",
        passed=True,
    )


def compare_text_envelope(
    source: TextEnvelopeInput,
    plain_text: str,
) -> SelfCheckOutcome | None:
    """Reconcile source body paragraphs within the matched envelope against rendered plain text."""
    if not source.paragraphs:
        return None
    out_key = loose_key(plain_text)
    keys = [loose_key(paragraph) for paragraph in source.paragraphs]
    matched = [bool(key) and key in out_key for key in keys]
    anchors = [
        idx
        for idx, ok in enumerate(matched)
        if ok and len(keys[idx]) >= MIN_ENVELOPE_KEY_LEN
    ]
    if not anchors:
        return None
    total, misses = _scan_text_envelope(source, keys, out_key, anchors)
    return _build_text_outcome(total, misses)


_CHECK_PAGES_HINT = "核对页数后复制到公众号编辑器"


def _slide_check_warning(note: str) -> SelfCheckOutcome:
    return SelfCheckOutcome(
        summary="",
        note=note,
        passed=False,
        hint=_CHECK_PAGES_HINT,
    )


def reconcile_slide_pages(
    rendered_pages: int,
    exported_pages: int,
    *,
    expected_pptx: PptxSlideCounts | None = None,
    failed_page_count: int = 0,
) -> SelfCheckOutcome:
    """Reconcile rendered slide page count against exported PDF pages and .pptx slide counts."""
    if expected_pptx is not None and expected_pptx.visible != exported_pages:
        return _slide_check_warning(
            f"[warn] 页数自检：源文件有 {expected_pptx.visible} 张未隐藏的幻灯片，"
            f"导出了 {exported_pages} 页，请人工核对"
        )
    if failed_page_count > 0:
        return _slide_check_warning("")
    if rendered_pages != exported_pages:
        return _slide_check_warning(
            f"[warn] 页数自检：共 {exported_pages} 页，"
            f"仅成功渲染 {rendered_pages} 页，请人工核对"
        )
    if expected_pptx is not None:
        hidden_note = (
            f"（{expected_pptx.hidden} 张隐藏的幻灯片未导出）"
            if expected_pptx.hidden
            else ""
        )
        return SelfCheckOutcome(
            summary=f"{rendered_pages} 页",
            note=f"页数自检：{rendered_pages} 页全部转为图片{hidden_note}",
            passed=True,
            hint="",
        )
    return SelfCheckOutcome(
        summary="",
        note=f"已逐页转为图片：共 {rendered_pages} 页",
        passed=False,
        hint=f"共 {rendered_pages} 页，已逐页转为图片，核对后复制到公众号编辑器",
    )
