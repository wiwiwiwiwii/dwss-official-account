"""Heading level annotation, weekly heading number stripping, and custom heading blocks."""

from __future__ import annotations

import base64
import html
import re
from collections.abc import Mapping, Sequence

from bs4 import BeautifulSoup, Tag

from report_to_wechat.adapters.html_cleaner.models import (
    Block,
    CleanerContext,
    cfg_bool,
    cfg_int,
    cfg_num_css,
    cfg_str,
    tag_attr_str,
)
from report_to_wechat.adapters.image_render import (
    SRC_H,
    TEXT_BOTTOM_GAP_PX,
    box_min_height_px,
    compose_weekly_heading_bg,
    estimate_lines,
    is_builtin,
    repeats_for,
)
from report_to_wechat.domain.wechat_style import (
    WECHAT_FONT_FAMILY,
    WEEKLY_HEADING_BG_URL,
    loose_text_key,
    normalize_text,
)

_OCCURRENCE_NUM_PREFIX_RE = re.compile(r"^[①-⒛㉑-㉟㊱-㊿❶-➓㈠-㈩㊀-㊉]+[\s.、．]*")
_WEEKLY_NUM_PREFIX_RE = re.compile(
    r"^\s*(?:第\s*)?\d+(?:[.．]\d+)*"
    r"(?:[.．、]\s*|\s*[章节篇部]\s*|\s+(?![年月日季度QqHh号]))"
)
_MSO_STYLE_NAME_RE = re.compile(r'mso-style-name\s*:\s*"?([^;"\']+)"?', re.IGNORECASE)


def heading_occurrence_key(text: str) -> str:
    """Build occurrence-alignment key after stripping leading circled-number auto-prefixes."""
    normalized = normalize_text(text)
    stripped = _OCCURRENCE_NUM_PREFIX_RE.sub("", normalized)
    return loose_text_key(stripped)


def _append_attr_style_candidates(candidates: list[str], raw_text: str) -> None:
    if not raw_text:
        return
    candidates.append(raw_text)
    for match in _MSO_STYLE_NAME_RE.finditer(raw_text):
        style_name = normalize_text(match.group(1))
        if style_name:
            candidates.append(style_name)


def _extract_style_name_candidates(tag: Tag) -> list[str]:
    candidates: list[str] = []
    for value in tag.attrs.values():
        values = value if isinstance(value, list) else [value]
        for raw_value in values:
            _append_attr_style_candidates(candidates, str(raw_value))
    for class_name in tag.get("class") or ():
        candidates.append(str(class_name))
    return [normalize_text(item).lower() for item in candidates if normalize_text(item)]


def _matches_any_style(candidates: Sequence[str], style_names: Sequence[str]) -> bool:
    return any(
        candidate == style_name or style_name in candidate
        for candidate in candidates
        for style_name in style_names
    )


def _match_heading_level_from_styles(ctx: CleanerContext, tag: Tag) -> int:
    if not any(names for _, names in ctx.heading_style_names):
        return 0
    candidates = _extract_style_name_candidates(tag)
    if not candidates:
        return 0
    for level, style_names in ctx.heading_style_names:
        if style_names and _matches_any_style(candidates, style_names):
            return level
    return 0


def detect_heading_level(ctx: CleanerContext, tag: Tag, text: str) -> int:
    """Detect heading level (1..3, or 0) from style names and optional regexes."""
    matched = _match_heading_level_from_styles(ctx, tag)
    if matched:
        return matched
    if not cfg_bool(ctx.doc_cfg, "use_heading_style_names_only", default=True):
        if ctx.regexes.heading_level_3.search(text):
            return 3
        if ctx.regexes.heading_level_2.search(text):
            return 2
        if ctx.regexes.heading_level_1.search(text):
            return 1
    return 0


def is_heading_like(ctx: CleanerContext, tag: Tag, text: str) -> bool:
    """Return True if a non-custom heading paragraph should be bolded."""
    if cfg_bool(ctx.doc_cfg, "use_heading_style_names_only", default=True):
        return _match_heading_level_from_styles(ctx, tag) > 0
    attr_text = " ".join(
        " ".join(str(x) for x in v) if isinstance(v, list) else str(v)
        for v in tag.attrs.values()
    )
    class_text = f"{tag_attr_str(tag, 'class')} {attr_text}".lower()
    if "heading" in class_text:
        return True
    return ctx.regexes.heading_like.search(text) is not None and len(text) <= 120


_PreparedOutlineEntry = tuple[int, str, str]


def _either_startswith(left: str, right: str) -> bool:
    return left.startswith(right) or right.startswith(left)


def _either_contains(left: str, right: str) -> bool:
    return left in right or right in left


def _score_prepared_heading(bt: str, bkey: str, ot: str, okey: str) -> int:
    if not bt or not ot:
        return 0
    if bt == ot:
        return 100
    if not bkey or not okey:
        return 0
    tiers = (
        (bkey == okey, 95),
        (_either_startswith(bt, ot), 85),
        (_either_startswith(bkey, okey), 80),
        (_either_contains(bt, ot), 70),
        (_either_contains(bkey, okey), 65),
    )
    return next((score for matched, score in tiers if matched), 0)


def _best_outline_match(
    block_text: str,
    prepared_outline: Sequence[_PreparedOutlineEntry],
    start_pos: int,
    *,
    required_level: int | None = None,
) -> tuple[int, int]:
    bt = normalize_text(block_text)
    if not bt:
        return -1, 0
    bkey = loose_text_key(bt)
    best_idx = -1
    best_score = 0
    for idx in range(start_pos, len(prepared_outline)):
        level, ot, okey = prepared_outline[idx]
        if required_level is not None and level != required_level:
            continue
        score = _score_prepared_heading(bt, bkey, ot, okey)
        if score > best_score:
            best_score = score
            best_idx = idx
        if score >= 95:
            break
    return best_idx, best_score


def _consume_occurrence_level(
    text: str,
    occurrences: Mapping[str, Sequence[int]],
    seen: dict[str, int],
) -> int | None:
    key = heading_occurrence_key(text)
    levels = occurrences.get(key)
    if not levels:
        return None
    idx = seen.get(key, 0)
    seen[key] = idx + 1
    return levels[idx] if idx < len(levels) else levels[-1]


def _prepare_outline(
    outline: Sequence[object],
) -> tuple[_PreparedOutlineEntry, ...]:
    prepared: list[_PreparedOutlineEntry] = []
    for item in outline:
        level = int(getattr(item, "level", 0))
        ot = normalize_text(str(getattr(item, "text", "")))
        prepared.append((level, ot, loose_text_key(ot) if ot else ""))
    return tuple(prepared)


def annotate_heading_levels(ctx: CleanerContext, blocks: Sequence[Block]) -> None:
    """Assign `heading_level` (0..3) onto active blocks using outline + occurrence rules."""
    if not ctx.heading_outline:
        for block in blocks:
            if not block.drop and block.text:
                block.heading_level = detect_heading_level(ctx, block.tag, block.text)
        return
    prepared = _prepare_outline(ctx.heading_outline)
    occ_seen: dict[str, int] = {}
    pos = 0
    for block in blocks:
        if block.drop or not block.text:
            continue
        occ = _consume_occurrence_level(
            block.text, ctx.heading_text_occurrences, occ_seen
        )
        pos = _annotate_one_block_with_outline(ctx, block, prepared, pos, occ)


def _annotate_one_block_with_outline(
    ctx: CleanerContext,
    block: Block,
    prepared: Sequence[_PreparedOutlineEntry],
    pos: int,
    occ: int | None,
) -> int:
    detected = detect_heading_level(ctx, block.tag, block.text)
    if detected in {1, 2, 3}:
        block.heading_level = detected
        best_idx, best_score = _best_outline_match(
            block.text, prepared, pos, required_level=detected
        )
        return best_idx + 1 if best_idx >= 0 and best_score >= 65 else pos
    if pos >= len(prepared) or occ == 0:
        return pos
    best_idx, best_score = _best_outline_match(block.text, prepared, pos)
    if best_idx >= 0 and best_score >= 65:
        block.heading_level = prepared[best_idx][0]
        return best_idx + 1
    return pos


def _strip_weekly_heading_plain(text: str) -> str:
    decoded = (
        BeautifulSoup(text, "html.parser").get_text(" ", strip=True)
        if "<" in text
        else html.unescape(text)
    )
    plain = normalize_text(decoded)
    return _WEEKLY_NUM_PREFIX_RE.sub("", plain)


def strip_weekly_heading_number(text: str) -> str:
    """Strip leading numeric chapter prefix from weekly level-1 headings and escape once."""
    return html.escape(_strip_weekly_heading_plain(text))


def render_heading_spacer(out_cfg: Mapping[str, object]) -> str:
    """Render the blank spacer `<p><br/></p>` preceding custom headings."""
    margin = cfg_str(out_cfg, "heading_spacer_margin_css", "0")
    indent = cfg_str(out_cfg, "heading_spacer_text_indent_css", "0")
    align = cfg_str(out_cfg, "heading_spacer_text_align", "left")
    return (
        f'<p style="margin:{margin}; text-indent:{indent}; text-align:{align};">'
        "<br/></p>"
    )


def _resolve_weekly_heading_box(
    ctx: CleanerContext,
    lines: int,
    bg_url: str,
    height_px: int,
    line_height_px: int,
) -> tuple[str, int, int] | None:
    if lines <= 1:
        return None
    try:
        asset = ctx.weekly_heading_asset_path.read_bytes()
        if not is_builtin(bg_url, WEEKLY_HEADING_BG_URL, asset):
            return None
        repeats = repeats_for(lines, line_px=line_height_px, scale_v=height_px / SRC_H)
        if repeats not in ctx.weekly_bg_cache:
            png = compose_weekly_heading_bg(asset, repeats)
            encoded = base64.b64encode(png).decode("ascii")
            ctx.weekly_bg_cache[repeats] = f"data:image/png;base64,{encoded}"
    except (OSError, ValueError) as error:
        ctx.on_log(
            "  [warn] 周报长标题背景图未能拼接，已按原背景图拉伸显示："
            f"{type(error).__name__}: {error}"
        )
        return None
    box_h = box_min_height_px(repeats, base_height_px=height_px)
    return ctx.weekly_bg_cache[repeats], box_h, lines * line_height_px


def _weekly_banner_dims(
    out: Mapping[str, object],
) -> tuple[int, int, int, int, int, int, int, int]:
    return (
        cfg_int(out, "weekly_heading_level_1_width_px", 270),
        cfg_int(out, "weekly_heading_level_1_height_px", 60),
        cfg_int(out, "weekly_heading_level_1_text_width_px", 200),
        cfg_int(out, "weekly_heading_level_1_text_height_px", 30),
        cfg_int(out, "weekly_heading_level_1_offset_left_px", 30),
        cfg_int(out, "weekly_heading_level_1_offset_top_px", 20),
        cfg_int(out, "weekly_heading_level_1_font_size_px", 18),
        cfg_int(out, "weekly_heading_level_1_line_height_px", 30),
    )


def _render_weekly_heading_l1(
    ctx: CleanerContext,
    plain_heading: str,
    margin_top: str,
    margin_bottom_l1: str,
) -> str:
    out = ctx.out_cfg
    font_family = cfg_str(
        out, "heading_font_family", cfg_str(out, "font_family", WECHAT_FONT_FAMILY)
    )
    text_indent = cfg_str(out, "heading_text_indent_css", "0")
    bg_url = cfg_str(
        out, "weekly_heading_level_1_background_image", WEEKLY_HEADING_BG_URL
    )
    text_margin_bottom = cfg_str(
        out, "weekly_heading_level_1_text_margin_bottom_css", "0"
    )
    width_px, height_px, txt_w, txt_h, off_l, off_t, fs, lh_px = _weekly_banner_dims(
        out
    )
    lines = estimate_lines(plain_heading, txt_w, fs)
    tall_box = _resolve_weekly_heading_box(ctx, lines, bg_url, height_px, lh_px)
    if tall_box is not None:
        bg_url, height_px, txt_h = tall_box
        text_margin_bottom = f"{TEXT_BOTTOM_GAP_PX}px"
    text_args = (
        html.escape(plain_heading),
        margin_top,
        margin_bottom_l1,
        font_family,
        text_indent,
        bg_url,
        text_margin_bottom,
    )
    dims = (width_px, height_px, txt_w, txt_h, off_l, off_t, fs, lh_px)
    return _format_weekly_banner_html(out, text_args, dims)


def _format_weekly_banner_html(
    out: Mapping[str, object],
    text_args: tuple[str, str, str, str, str, str, str],
    dims: tuple[int, int, int, int, int, int, int, int],
) -> str:
    heading_text, m_top, m_bot, font_family, indent, bg_url, txt_mb = text_args
    width_px, height_px, txt_w, txt_h, off_l, off_t, fs, lh_px = dims
    text_color = cfg_str(out, "weekly_heading_level_1_text_color", "rgb(77, 12, 12)")
    font_weight = cfg_num_css(out, "weekly_heading_level_1_font_weight", 400)
    text_align = cfg_str(out, "weekly_heading_level_1_text_align", "center")
    outer_mh = cfg_str(
        out, "weekly_heading_level_1_outer_margin_horizontal_css", "auto"
    )
    padding = cfg_str(out, "weekly_heading_level_1_padding_css", "0")
    bg_margin = cfg_str(out, "weekly_heading_level_1_background_margin_css", "0 auto")
    bg_size = cfg_str(out, "weekly_heading_level_1_background_size", "100% 100%")
    bg_repeat = cfg_str(out, "weekly_heading_level_1_background_repeat", "no-repeat")
    bg_pos = cfg_str(out, "weekly_heading_level_1_background_position", "center")
    txt_mr = cfg_str(out, "weekly_heading_level_1_text_margin_right_css", "0")
    return (
        f'<section style="margin:{m_top}em {outer_mh} {m_bot}em {outer_mh}; '
        f"padding:{padding}; text-indent:{indent}; text-align:{text_align}; "
        'max-width:100%; box-sizing:border-box;">'
        f'<section style="display:inline-block; width:{width_px}px; max-width:100%; '
        f"min-height:{height_px}px; margin:{bg_margin}; padding:{padding}; "
        f"overflow:hidden; background-image:url({bg_url}); background-size:{bg_size}; "
        f'background-repeat:{bg_repeat}; background-position:{bg_pos}; box-sizing:border-box;">'
        f'<section style="margin:{off_t}px {txt_mr} {txt_mb} {off_l}px; padding:{padding}; '
        f"width:{txt_w}px; max-width:calc(100% - {off_l}px); min-height:{txt_h}px; "
        f"color:{text_color}; font-size:{fs}px; font-family:{font_family}; "
        f"font-weight:{font_weight}; text-align:{text_align}; line-height:{lh_px}px; "
        "box-sizing:border-box; overflow-wrap:break-word; word-break:break-word; "
        f'white-space:normal;">{heading_text}</section></section></section>'
    )


def _render_depth_heading_l1(
    out: Mapping[str, object],
    inner: str,
    margin_top: str,
    margin_bottom_l1: str,
) -> str:
    font_family = cfg_str(
        out, "heading_font_family", cfg_str(out, "font_family", WECHAT_FONT_FAMILY)
    )
    margin_h = cfg_str(out, "heading_margin_horizontal_css", "0")
    indent = cfg_str(out, "heading_text_indent_css", "0")
    pv = cfg_num_css(out, "heading_inline_padding_vertical_em", 0.22)
    ph = cfg_num_css(out, "heading_inline_padding_horizontal_em", 0.55)
    radius = cfg_num_css(out, "heading_border_radius_px", 8)
    fs = cfg_num_css(out, "heading_level_1_font_size_px", 17)
    color = cfg_str(out, "heading_level_1_text_color", "#D97A45")
    bracket = cfg_str(out, "heading_level_1_bracket_color", "#5F8FE8")
    border_px = cfg_int(out, "heading_level_1_border_px", 6)
    align = cfg_str(out, "heading_level_1_text_align", "center")
    border_style = cfg_str(out, "heading_level_1_border_style", "solid")
    bg = cfg_str(out, "heading_level_1_background_color", "#ffffff")
    gap_h = cfg_num_css(out, "heading_level_1_gap_horizontal_px", 8)
    gap_extra = cfg_int(out, "heading_level_1_gap_border_extra_px", 2)
    lh = cfg_num_css(out, "heading_level_1_line_height", 1.6)
    fw = cfg_num_css(out, "heading_level_1_font_weight", 700)
    gap_border = border_px + gap_extra
    return (
        f'<section style="margin:{margin_top}em {margin_h} {margin_bottom_l1}em '
        f'{margin_h}; text-indent:{indent}; text-align:{align};">'
        f'<section style="display:inline-block; max-width:100%; box-sizing:border-box; '
        f"overflow-wrap:break-word; word-break:break-word; border-radius:{radius}px; "
        f"border-width:{border_px}px; border-style:{border_style}; border-color:{bracket}; "
        f'background:{bg};">'
        f'<section style="margin:-{border_px}px {gap_h}px; '
        f"border-top:{gap_border}px {border_style} {bg}; "
        f'border-bottom:{gap_border}px {border_style} {bg}; box-sizing:border-box;">'
        f'<section style="display:block; padding:{pv}em {ph}em; color:{color}; '
        f"font-size:{fs}px; font-family:{font_family}; font-weight:{fw}; "
        f"line-height:{lh}; text-align:{align}; white-space:normal; "
        f'overflow-wrap:break-word; word-break:break-word; box-sizing:border-box;">'
        f"{inner}</section></section></section></section>"
    )


def _render_heading_l23(
    out: Mapping[str, object],
    level: int,
    inner: str,
    margin_top: str,
    margin_bottom: str,
) -> str:
    font_family = cfg_str(
        out, "heading_font_family", cfg_str(out, "font_family", WECHAT_FONT_FAMILY)
    )
    margin_h = cfg_str(out, "heading_margin_horizontal_css", "0")
    indent = cfg_str(out, "heading_text_indent_css", "0")
    pv = cfg_num_css(out, "heading_inline_padding_vertical_em", 0.22)
    ph = cfg_num_css(out, "heading_inline_padding_horizontal_em", 0.55)
    radius = cfg_num_css(out, "heading_border_radius_px", 8)
    fs = cfg_num_css(
        out,
        f"heading_level_{level}_font_size_px",
        cfg_num_css(out, "heading_level_2_font_size_px", 14),
    )
    color = cfg_str(out, "heading_level_23_text_color", "#FFFFFF")
    bg = cfg_str(out, "heading_level_23_background_color", "#76A2E9")
    lh = cfg_num_css(out, "heading_level_23_line_height", 1.5)
    align = cfg_str(out, "heading_level_23_text_align", "left")
    fw = cfg_num_css(out, "heading_level_23_font_weight", 700)
    return (
        f'<p style="margin:{margin_top}em {margin_h} {margin_bottom}em {margin_h}; '
        f'text-indent:{indent}; text-align:{align}; line-height:{lh};">'
        f'<span style="display:inline-block; max-width:100%; vertical-align:top; '
        f"padding:{pv}em {ph}em; font-family:{font_family}; font-size:{fs}px; "
        f"font-weight:{fw}; line-height:{lh}; color:{color}; background:{bg}; "
        f"border-radius:{radius}px; white-space:normal; text-align:{align}; "
        f'word-break:break-word; overflow-wrap:break-word; box-sizing:border-box;">'
        f"{inner}</span></p>"
    )


def render_custom_heading(ctx: CleanerContext, level: int, inner: str) -> str:
    """Render a custom styled WeChat heading block (level 1 bracket/weekly or level 2/3 pill)."""
    out = ctx.out_cfg
    margin_top = cfg_num_css(out, "heading_margin_top_em", 1.15)
    margin_bottom = cfg_num_css(out, "heading_margin_bottom_em", 0.55)
    margin_bottom_l1 = cfg_num_css(
        out, "heading_level_1_margin_bottom_em", margin_bottom
    )
    spacer = render_heading_spacer(out)
    if level == 1 and ctx.config.get("_mode") == "weekly":
        plain_heading = _strip_weekly_heading_plain(inner)
        return spacer + _render_weekly_heading_l1(
            ctx, plain_heading, margin_top, margin_bottom_l1
        )
    if level == 1:
        return spacer + _render_depth_heading_l1(
            out, inner, margin_top, margin_bottom_l1
        )
    return spacer + _render_heading_l23(out, level, inner, margin_top, margin_bottom)
