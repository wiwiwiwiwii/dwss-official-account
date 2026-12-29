"""Shared models, typed config accessors, and file-reading helpers for HTML cleaning."""

from __future__ import annotations

import re
import time
from collections import Counter
from collections.abc import Mapping
from dataclasses import dataclass, field
from pathlib import Path

from bs4 import BeautifulSoup, Tag
from bs4.element import (
    Comment,
    Declaration,
    Doctype,
    NavigableString,
    ProcessingInstruction,
)

from report_to_wechat.adapters.image_render import TableSpec
from report_to_wechat.app.ports import LogCallback
from report_to_wechat.domain.forecast import RenderProblem, RenderedBlockText
from report_to_wechat.domain.wechat_style import (
    OutlineHeading,
    normalize_text,
)

LOSS_PROBLEM_PREFIXES: tuple[str, ...] = (
    "图片地址为空或无法解析",
    "图片未能内嵌",
    "源块中的图片没有进入成品",
    "源块中的图片没有被成品用掉",
    "表格单元格里的图片无法读取",
    "表图渲染失败",
    "图框内贴入的表格",
)

LOCAL_IMG_RE = re.compile(
    r'<img\b[^>]*?\bsrc="(?!data:|https?:)[^"]*"[^>]*>',
    re.IGNORECASE,
)

_PKG_ASSETS_DIR = Path(__file__).resolve().parents[2] / "assets"
_SRC_ASSETS_DIR = Path(__file__).resolve().parents[3] / "assets"
_DEFAULT_ASSETS_DIR = (
    _PKG_ASSETS_DIR
    if (_PKG_ASSETS_DIR / "weekly-heading.png").is_file()
    else _SRC_ASSETS_DIR
)


def noop_log(_message: str) -> None:
    """Default no-op log sink."""
    return None


def cfg_section(
    cfg: Mapping[str, object],
    key: str,
) -> Mapping[str, object]:
    """Return a nested config mapping or an empty mapping."""
    raw = cfg.get(key)
    return raw if isinstance(raw, Mapping) else {}


def cfg_str(cfg: Mapping[str, object], key: str, default: str = "") -> str:
    """Read a string option from a config mapping."""
    raw = cfg.get(key)
    return default if raw is None else str(raw)


def cfg_int(cfg: Mapping[str, object], key: str, default: int = 0) -> int:
    """Read an integer option from a config mapping."""
    raw = cfg.get(key)
    if isinstance(raw, bool) or raw is None:
        return default
    if isinstance(raw, (int, float)):
        return int(raw)
    try:
        return int(str(raw).strip())
    except ValueError:
        return default


def cfg_num_css(cfg: Mapping[str, object], key: str, default: object) -> str:
    """Format a CSS numeric value matching legacy Python `str(val)` output."""
    raw = cfg.get(key, default)
    return str(default if raw is None else raw)


def cfg_bool(cfg: Mapping[str, object], key: str, *, default: bool = False) -> bool:
    """Read a boolean option from a config mapping."""
    raw = cfg.get(key)
    return default if raw is None else bool(raw)


def cfg_str_list(cfg: Mapping[str, object], key: str) -> list[str]:
    """Read a list of strings from a config mapping."""
    raw = cfg.get(key)
    if isinstance(raw, (list, tuple)):
        return [str(item) for item in raw]
    return []


_IMAGE_TAG_NAMES: tuple[str, ...] = ("img", "v:imagedata")
_IGNORED_TEXT_NODES = (Comment, Declaration, Doctype, ProcessingInstruction)


def tag_own_text_excluding(tag: Tag, *, skip_tag: str = "table") -> str:
    """Extract stripped descendant text of `tag`, skipping subtrees rooted at `skip_tag`."""
    if tag.find(skip_tag) is None:
        return tag.get_text(" ", strip=True)
    parts: list[str] = []
    stack: list[object] = list(reversed(list(tag.children)))
    while stack:
        child = stack.pop()
        if isinstance(child, _IGNORED_TEXT_NODES):
            continue
        if isinstance(child, NavigableString):
            if text := str(child).strip():
                parts.append(text)
        elif isinstance(child, Tag) and (child.name or "").lower() != skip_tag:
            stack.extend(reversed(list(child.children)))
    return " ".join(parts)


def _decode_text_auto(raw: bytes) -> tuple[str, str]:
    head = raw[:2000].decode("ascii", errors="ignore")
    match = re.search(r"charset=([A-Za-z0-9_\-]+)", head, re.IGNORECASE)
    candidates: list[str] = []
    if match:
        candidates.append(match.group(1))
    candidates.extend(["utf-8", "gbk", "cp936", "gb18030"])
    for enc in candidates:
        try:
            return enc, raw.decode(enc)
        except (LookupError, UnicodeDecodeError):
            continue
    return "utf-8", raw.decode("utf-8", errors="replace")


def detect_encoding(raw: bytes) -> str:
    """Detect encoding of Word filtered HTML bytes from meta charset or CJK fallbacks."""
    return _decode_text_auto(raw)[0]


def read_text_auto(path: Path) -> str:
    """Read a Word filtered HTML file using auto-detected encoding in a single decode pass."""
    return _decode_text_auto(path.read_bytes())[1]


def read_bytes_retrying(
    path: Path,
    *,
    attempts: int = 6,
    delay: float = 0.5,
) -> bytes:
    """Read file bytes with short retry on transient PermissionError (AV scan lock)."""
    for attempt in range(attempts):
        try:
            return path.read_bytes()
        except PermissionError:
            if attempt == attempts - 1:
                raise
            time.sleep(delay)
    raise PermissionError(str(path))


def tag_has_image(tag: Tag) -> bool:
    """Return True if `tag` contains any `<img>` or `<v:imagedata>` descendant."""
    return tag.find(_IMAGE_TAG_NAMES) is not None


def image_srcs(tag: Tag) -> list[str]:
    """Extract all `src`/`o:href`/`href` values from image descendants of `tag`."""
    srcs: list[str] = []
    for node in tag.find_all(_IMAGE_TAG_NAMES):
        raw = node.get("src") or node.get("o:href") or node.get("href") or ""
        srcs.append(str(raw).strip())
    return srcs


def tag_attr_str(tag: Tag, name: str) -> str:
    """Read an HTML attribute as a normalized string."""
    raw = tag.get(name)
    if raw is None:
        return ""
    if isinstance(raw, list):
        return " ".join(str(item) for item in raw)
    return str(raw)


@dataclass(slots=True)
class FigureSegment:
    """One extracted figure (caption + image HTML + source/note) from a figure table."""

    caption_html: str
    images_html: list[str]
    source_html: str


@dataclass(slots=True)
class TableBuild:
    """Parsed data-table structure ready for Pillow rendering and HTML assembly."""

    spec: TableSpec | None
    caption_html: str
    source_html: str


@dataclass(frozen=True, slots=True)
class FailedBlock:
    """Structured record for a block that failed completely or partially during cleaning."""

    idx: int
    kind: str
    opening: str
    caption: str
    detail: str
    error: str


@dataclass(frozen=True, slots=True)
class CleanResult:
    """Cleaned HTML output for WeChat web paste and asset map."""

    html_text: str
    asset_map: dict[Path, str]


@dataclass(slots=True)
class Block:
    """Mutable wrapper around one top-level HTML block during cleaning passes."""

    tag: Tag
    idx: int
    text: str = ""
    has_image: bool = False
    class_text: str = ""
    style_text: str = ""
    is_toc: bool = False
    drop: bool = False
    render_failure: Exception | None = None
    role: str = "normal"
    figure_segments: list[FigureSegment] = field(default_factory=list)
    heading_level: int = 0
    table_build: TableBuild | None = None
    table_png_path: str | None = None

    def __post_init__(self) -> None:
        self.text = normalize_text(self.tag.get_text(" ", strip=True))
        self.has_image = tag_has_image(self.tag)
        self.class_text = tag_attr_str(self.tag, "class")
        self.style_text = tag_attr_str(self.tag, "style")


@dataclass(slots=True)
class CleanerRegexes:
    """Compiled regex patterns derived from the active conversion config."""

    main_heading: re.Pattern[str]
    heading_like: re.Pattern[str]
    heading_level_1: re.Pattern[str]
    heading_level_2: re.Pattern[str]
    heading_level_3: re.Pattern[str]
    caption: re.Pattern[str]
    source: re.Pattern[str]
    toc_entry: re.Pattern[str]


def compile_cleaner_regexes(matching: Mapping[str, object]) -> CleanerRegexes:
    """Compile all configured matching regexes once per cleaner instance."""
    return CleanerRegexes(
        main_heading=re.compile(cfg_str(matching, "main_heading_regex")),
        heading_like=re.compile(cfg_str(matching, "heading_like_regex")),
        heading_level_1=re.compile(cfg_str(matching, "heading_level_1_regex")),
        heading_level_2=re.compile(cfg_str(matching, "heading_level_2_regex")),
        heading_level_3=re.compile(cfg_str(matching, "heading_level_3_regex")),
        caption=re.compile(cfg_str(matching, "caption_regex")),
        source=re.compile(cfg_str(matching, "source_regex")),
        toc_entry=re.compile(cfg_str(matching, "toc_entry_regex")),
    )


@dataclass(slots=True)
class CleanerContext:
    """Per-file mutable state shared cleanly across html_cleaner submodules."""

    config: Mapping[str, object]
    matching: Mapping[str, object]
    doc_cfg: Mapping[str, object]
    out_cfg: Mapping[str, object]
    regexes: CleanerRegexes
    on_log: LogCallback = noop_log
    current_html_path: Path | None = None
    asset_subdir_name: str = "wechat_clean_files"
    asset_map: dict[Path, str] = field(default_factory=dict)
    used_asset_names: dict[str, int] = field(default_factory=dict)
    inline_asset_cache: dict[Path, str] = field(default_factory=dict)
    opaque_generated_paths: set[Path] = field(default_factory=set)
    heading_outline: list[OutlineHeading] = field(default_factory=list)
    heading_text_occurrences: dict[str, list[int]] = field(default_factory=dict)
    generated_dir: Path | None = None
    source_docx_path: Path | None = None
    valuation_cache: dict[str, object] | None = None
    weekly_bg_cache: dict[int, str] = field(default_factory=dict)
    weekly_heading_asset_path: Path = field(
        default_factory=lambda: _DEFAULT_ASSETS_DIR / "weekly-heading.png"
    )
    img_data_cache: dict[str, str] = field(default_factory=dict)
    img_tmp_counter: int = 0
    pasted_table_pngs: dict[int, str] = field(default_factory=dict)
    render_problems: list[RenderProblem] = field(default_factory=list)
    failed_blocks: list[FailedBlock] = field(default_factory=list)
    rendered_block_texts: list[RenderedBlockText] = field(default_factory=list)
    visited_image_counts: Counter[tuple[int, str]] = field(default_factory=Counter)
    current_block_idx: int = -1
    current_block: Block | None = None
    current_heading: str = ""
    previous_caption: str = ""
    heading_at: dict[int, str] = field(default_factory=dict)
    previous_caption_at: dict[int, str] = field(default_factory=dict)
    heading_style_names: tuple[tuple[int, tuple[str, ...]], ...] = ()

    def __post_init__(self) -> None:
        if not self.heading_style_names:
            self.heading_style_names = tuple(
                (
                    level,
                    tuple(
                        norm.lower()
                        for name in cfg_str_list(
                            self.matching, f"heading_level_{level}_style_names"
                        )
                        if (norm := normalize_text(name))
                    ),
                )
                for level in (3, 2, 1)
            )

    def reset_for_file(self, html_path: Path, asset_subdir_name: str) -> None:
        """Reset all per-file transient buffers before cleaning a new HTML file."""
        self.current_html_path = html_path
        self.asset_subdir_name = asset_subdir_name
        self.asset_map = {}
        self.used_asset_names = {}
        self.inline_asset_cache = {}
        self.opaque_generated_paths = set()
        self.img_data_cache = {}
        self.img_tmp_counter = 0
        self.pasted_table_pngs = {}
        self.render_problems = []
        self.failed_blocks = []
        self.rendered_block_texts = []
        self.visited_image_counts = Counter()
        self.current_block_idx = -1
        self.current_block = None
        self.current_heading = ""
        self.previous_caption = ""
        self.heading_at = {}
        self.previous_caption_at = {}

    def caption_label(self, text: str) -> str:
        """Extract short `图N` / `表N` label when `text` matches caption_regex."""
        match = re.match(r"\s*([图表])\s*(\d+)", text or "")
        if match and self.regexes.caption.search(text):
            return f"{match.group(1)}{match.group(2)}"
        return ""

    def note_render_problem(
        self,
        message: str,
        *,
        block_index: int | None = None,
    ) -> None:
        """Append a lost-image / render problem tagged with `block_index` or active block."""
        idx = self.current_block_idx if block_index is None else block_index
        self.render_problems.append(RenderProblem(block_index=idx, message=message))

    def note_visited_image(self, src: str) -> None:
        """Record one usage of image `src` in the active block."""
        self.visited_image_counts[(self.current_block_idx, (src or "").strip())] += 1

    def _resolve_failed_caption(
        self,
        block: Block,
        kind: str,
        caption_override: str = "",
    ) -> str:
        if caption_override:
            return caption_override
        if kind == "段落":
            return ""
        cap_raw = (
            block.table_build.caption_html if block.table_build is not None else ""
        )
        cap_text = BeautifulSoup(cap_raw, "html.parser").get_text(" ", strip=True)
        prev_cap = self.previous_caption_at.get(block.idx, self.previous_caption)
        return (
            self.caption_label(cap_text) or self.caption_label(block.text) or prev_cap
        )

    def note_failed(
        self,
        block: Block,
        detail: str,
        error: str,
        *,
        caption_override: str = "",
        record_problem: bool = True,
    ) -> None:
        """Record a deduplicated failed/partial-failed block with caption attribution."""
        tag_name = (block.tag.name or "").lower()
        kind = (
            "表格" if tag_name == "table" else ("图片" if block.has_image else "段落")
        )
        caption = self._resolve_failed_caption(block, kind, caption_override)
        if any(
            item.idx == block.idx and item.detail == detail and item.caption == caption
            for item in self.failed_blocks
        ):
            return
        self.failed_blocks.append(
            FailedBlock(
                idx=block.idx,
                kind=kind,
                opening=block.text[:24],
                caption=caption,
                detail=detail,
                error=error,
            )
        )
        if record_problem:
            self.note_render_problem(f"{detail}：{error}", block_index=block.idx)
