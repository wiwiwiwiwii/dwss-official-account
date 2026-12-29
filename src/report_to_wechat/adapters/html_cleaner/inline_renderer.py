"""Inline HTML rendering, figure chrome, list rendering, and summary CSS inlining."""

from __future__ import annotations

import html
import re
from collections.abc import Mapping, Sequence

from bs4 import BeautifulSoup
from bs4.element import (
    Comment,
    Declaration,
    Doctype,
    NavigableString,
    ProcessingInstruction,
    Tag,
)

from report_to_wechat.adapters.html_cleaner.asset_inliner import register_asset
from report_to_wechat.adapters.html_cleaner.models import (
    CleanerContext,
    cfg_num_css,
    cfg_str,
    tag_attr_str,
)
from report_to_wechat.domain.wechat_style import WECHAT_FONT_FAMILY

_BOLD_WEIGHT_RE = re.compile(r"font-weight:(700|800|900)\b")
_EMPTY_INLINE_RE = re.compile(
    r"(?:<strong>\s*</strong>|<u>\s*</u>|<span[^>]*>\s*</span>)"
)
_NESTED_STRONG_RE = re.compile(r"<strong><strong>(.*?)</strong></strong>")
_NESTED_UNDERLINE_RE = re.compile(r"<u><u>(.*?)</u></u>")
_LEADING_BR_RE = re.compile(r"^(?:<span[^>]*>)*\s*<br/>\s*(?:</span>)*\s*")
_CSS_RULE_RE = re.compile(r"([^{}]+)\{([^{}]+)\}")
_BODY_BOX_STRIP_RE = re.compile(r"(?:^|;)\s*(?:margin|padding|max-width)\s*:[^;]*")
_IGNORED_INLINE_TAGS: frozenset[str] = frozenset(
    {"script", "style", "img", "object", "svg", "v:shape", "v:imagedata"}
)


def extract_color_style(style: str) -> str:
    """Extract the last `color:` declaration from an inline CSS style string."""
    if not style:
        return ""
    color_value = ""
    for item in style.split(";"):
        pair = item.strip().split(":", 1)
        if len(pair) == 2 and pair[0].strip().lower() == "color" and pair[1].strip():
            color_value = pair[1].strip()
    return f"color: {color_value};" if color_value else ""


def tag_is_bold(tag: Tag) -> bool:
    """Return True if an HTML tag declares bold styling via tag name or font-weight."""
    if (tag.name or "").lower() in {"b", "strong"}:
        return True
    style = tag_attr_str(tag, "style").lower().replace(" ", "")
    return "font-weight:bold" in style or _BOLD_WEIGHT_RE.search(style) is not None


def tag_is_underline(tag: Tag) -> bool:
    """Return True if an HTML tag declares underline styling."""
    if (tag.name or "").lower() == "u":
        return True
    style = tag_attr_str(tag, "style").lower().replace(" ", "")
    return (
        "text-decoration:underline" in style
        or "text-decoration-line:underline" in style
    )


def cleanup_inline_html(html_text: str) -> str:
    """Normalize whitespace, collapse duplicate tags, and deduplicate `<br/>` runs."""
    cleaned = re.sub(r"\s+", " ", html_text)
    cleaned = _EMPTY_INLINE_RE.sub("", cleaned)
    cleaned = _NESTED_STRONG_RE.sub(r"<strong>\1</strong>", cleaned)
    cleaned = _NESTED_UNDERLINE_RE.sub(r"<u>\1</u>", cleaned)
    cleaned = re.sub(r"\s*(<br/>\s*)+\s*", "<br/>", cleaned)
    return cleaned.strip()


def strip_leading_inline_breaks(inline_html: str) -> str:
    """Strip leading `<br/>` tags (even inside spans) from table/figure captions."""
    current = inline_html
    while True:
        stripped = _LEADING_BR_RE.sub("", current).strip()
        if stripped == current:
            return current
        current = stripped


def _render_inline_img(
    ctx: CleanerContext,
    node: Tag,
) -> str:
    src = (
        tag_attr_str(node, "src")
        or tag_attr_str(node, "o:href")
        or tag_attr_str(node, "href")
    )
    resolved = register_asset(ctx, src, inline=True)
    if not resolved:
        return ""
    alt = html.escape(tag_attr_str(node, "alt"))
    image_margin = cfg_str(ctx.out_cfg, "image_margin_css", "0 auto")
    image_border = cfg_str(ctx.out_cfg, "image_border_css", "0")
    return (
        f'<img src="{html.escape(resolved)}" alt="{alt}" '
        f'style="display:inline-block; max-width:100%; height:auto; '
        f'vertical-align:middle; margin:{image_margin}; border:{image_border};" />'
    )


def _inline_style_parts(
    ctx: CleanerContext,
    node: Tag,
    *,
    preserve_color: bool,
) -> list[str]:
    parts: list[str] = []
    if preserve_color:
        extracted = extract_color_style(tag_attr_str(node, "style"))
        if extracted:
            parts.append(extracted.strip().rstrip(";"))
    if tag_is_bold(node):
        weight = cfg_num_css(ctx.out_cfg, "inline_bold_font_weight", 700)
        parts.append(f"font-weight:{weight}")
    if tag_is_underline(node):
        decoration = cfg_str(
            ctx.out_cfg, "inline_underline_text_decoration", "underline"
        )
        offset = cfg_num_css(ctx.out_cfg, "inline_underline_offset_em", 0.08)
        parts.append(f"text-decoration:{decoration}")
        parts.append(f"text-underline-offset:{offset}em")
    return parts


def _render_inline_tag(
    ctx: CleanerContext,
    node: Tag,
    *,
    preserve_color: bool,
    include_images: bool,
) -> str:
    name = (node.name or "").lower()
    if include_images and name in {"img", "v:imagedata"}:
        return _render_inline_img(ctx, node)
    if include_images and name == "v:shape":
        return render_inline_children(
            ctx,
            node,
            preserve_color=preserve_color,
            include_images=True,
        )
    if name in _IGNORED_INLINE_TAGS:
        return ""
    if name == "br":
        return "<br/>"
    child_html = render_inline_children(
        ctx,
        node,
        preserve_color=preserve_color,
        include_images=include_images,
    )
    style_parts = _inline_style_parts(ctx, node, preserve_color=preserve_color)
    if style_parts:
        merged = "; ".join(style_parts)
        return f'<span style="{html.escape(merged, quote=True)}">{child_html}</span>'
    return child_html


_IGNORED_TEXT_NODES = (Comment, Declaration, Doctype, ProcessingInstruction)


def render_inline_node(
    ctx: CleanerContext,
    node: object,
    *,
    preserve_color: bool = False,
    include_images: bool = False,
) -> str:
    """Recursively render a BeautifulSoup inline node into sanitized WeChat HTML."""
    if isinstance(node, _IGNORED_TEXT_NODES):
        return ""
    if isinstance(node, NavigableString):
        return html.escape(str(node).replace("\xa0", " "))
    if not isinstance(node, Tag):
        return ""
    return _render_inline_tag(
        ctx,
        node,
        preserve_color=preserve_color,
        include_images=include_images,
    )


def render_inline_children(
    ctx: CleanerContext,
    node: Tag,
    *,
    preserve_color: bool = False,
    include_images: bool = False,
) -> str:
    """Render all inline children of `node`."""
    return "".join(
        render_inline_node(
            ctx,
            child,
            preserve_color=preserve_color,
            include_images=include_images,
        )
        for child in node.children
    )


def render_body_paragraph_html(
    out_cfg: Mapping[str, object],
    inner_html: str,
) -> str:
    """Wrap inline HTML in a standard body `<p>` element."""
    font_family = cfg_str(out_cfg, "font_family", WECHAT_FONT_FAMILY)
    font_size = cfg_num_css(out_cfg, "font_size_px", 14)
    line_height = cfg_num_css(out_cfg, "line_height", 1.75)
    indent = cfg_num_css(out_cfg, "first_line_indent_em", 2)
    margin_bottom = cfg_num_css(out_cfg, "paragraph_margin_bottom_em", 0.85)
    margin_top = cfg_str(out_cfg, "paragraph_margin_top_css", "0")
    margin_right = cfg_str(out_cfg, "paragraph_margin_right_css", "0")
    margin_left = cfg_str(out_cfg, "paragraph_margin_left_css", "0")
    text_align = cfg_str(out_cfg, "paragraph_text_align", "left")
    return (
        f'<p style="margin:{margin_top} {margin_right} {margin_bottom}em {margin_left}; '
        f"text-indent:{indent}em; text-align:{text_align}; "
        f'font-family:{font_family}; font-size:{font_size}px; line-height:{line_height};">'
        f"{inner_html}</p>"
    )


def render_figure_caption_html(
    out_cfg: Mapping[str, object],
    caption_html: str,
) -> str:
    """Render a bold blue figure/table caption `<p>`."""
    cleaned = caption_html.strip()
    if not cleaned:
        return ""
    default_fs = max(12, int(float(cfg_num_css(out_cfg, "font_size_px", 14))) - 1)
    font_size = cfg_num_css(out_cfg, "figure_caption_font_size_px", default_fs)
    margin_top = cfg_num_css(out_cfg, "figure_caption_margin_top_em", 0.55)
    margin_bottom = cfg_num_css(out_cfg, "figure_caption_margin_bottom_em", 0.22)
    font_family = cfg_str(out_cfg, "font_family", WECHAT_FONT_FAMILY)
    default_color = cfg_str(out_cfg, "figure_caption_text_color", "#17365d")
    margin_right = cfg_str(out_cfg, "figure_caption_margin_right_css", "0")
    margin_left = cfg_str(out_cfg, "figure_caption_margin_left_css", "0")
    text_indent = cfg_str(out_cfg, "figure_caption_text_indent_css", "0")
    text_align = cfg_str(out_cfg, "figure_caption_text_align", "left")
    line_height = cfg_num_css(out_cfg, "figure_caption_line_height", 1.6)
    return (
        f'<p style="margin:{margin_top}em {margin_right} {margin_bottom}em {margin_left}; '
        f"text-indent:{text_indent}; text-align:{text_align}; "
        f"font-family:{font_family}; font-size:{font_size}px; "
        f'line-height:{line_height}; color:{default_color};">'
        f"<strong>{cleaned}</strong></p>"
    )


def render_figure_source_html(
    out_cfg: Mapping[str, object],
    source_html: str,
) -> str:
    """Render a grey figure/table data-source `<p>`."""
    cleaned = source_html.strip()
    if not cleaned:
        return ""
    default_fs = max(12, int(float(cfg_num_css(out_cfg, "font_size_px", 14))) - 1)
    font_size = cfg_num_css(out_cfg, "figure_source_font_size_px", default_fs)
    margin_top = cfg_num_css(out_cfg, "figure_source_margin_top_em", 0.18)
    margin_bottom = cfg_num_css(out_cfg, "figure_source_margin_bottom_em", 1.2)
    font_family = cfg_str(out_cfg, "font_family", WECHAT_FONT_FAMILY)
    color = cfg_str(out_cfg, "figure_source_text_color", "#888888")
    margin_right = cfg_str(out_cfg, "figure_source_margin_right_css", "0")
    margin_left = cfg_str(out_cfg, "figure_source_margin_left_css", "0")
    text_indent = cfg_str(out_cfg, "figure_source_text_indent_css", "0")
    text_align = cfg_str(out_cfg, "figure_source_text_align", "left")
    line_height = cfg_num_css(out_cfg, "figure_source_line_height", 1.6)
    return (
        f'<p style="margin:{margin_top}em {margin_right} {margin_bottom}em {margin_left}; '
        f"text-indent:{text_indent}; text-align:{text_align}; color:{color}; "
        f'font-family:{font_family}; font-size:{font_size}px; line-height:{line_height};">'
        f"{cleaned}</p>"
    )


def render_figure_images_html(
    out_cfg: Mapping[str, object],
    images: Sequence[str],
) -> str:
    """Wrap each `<img>` tag in a centered zero-indent `<p>` container."""
    margin = cfg_str(out_cfg, "figure_image_container_margin_css", "0")
    text_indent = cfg_str(out_cfg, "figure_image_container_text_indent_css", "0")
    text_align = cfg_str(out_cfg, "figure_image_container_text_align", "center")
    line_height = cfg_num_css(out_cfg, "figure_image_container_line_height", 1)
    return "\n".join(
        f'<p style="margin:{margin}; text-indent:{text_indent}; '
        f'text-align:{text_align}; line-height:{line_height};">{img}</p>'
        for img in images
    )


def build_block_img_tag(
    out_cfg: Mapping[str, object],
    resolved_src: str,
    *,
    alt: str = "",
) -> str:
    """Build a block-level responsive `<img>` tag."""
    image_margin = cfg_str(out_cfg, "image_margin_css", "0 auto")
    image_border = cfg_str(out_cfg, "image_border_css", "0")
    return (
        f'<img src="{html.escape(resolved_src)}" alt="{html.escape(alt)}" '
        f'style="display:block; max-width:100%; height:auto; '
        f'margin:{image_margin}; border:{image_border};" />'
    )


def collect_block_images_html(
    ctx: CleanerContext,
    tag: Tag,
) -> list[str]:
    """Extract and register all `<img>`/`<v:imagedata>` descendants as block `<img>` tags."""
    images: list[str] = []
    for node in tag.find_all(["img", "v:imagedata"]):
        src = (
            tag_attr_str(node, "src")
            or tag_attr_str(node, "o:href")
            or tag_attr_str(node, "href")
        )
        resolved = register_asset(ctx, src, inline=True)
        if not resolved:
            continue
        images.append(
            build_block_img_tag(ctx.out_cfg, resolved, alt=tag_attr_str(node, "alt"))
        )
    return images


def render_inline_image_container(
    ctx: CleanerContext,
    tag: Tag,
) -> str:
    """Render an image-only paragraph block into centered figure image `<p>` tags."""
    images = collect_block_images_html(ctx, tag)
    return render_figure_images_html(ctx.out_cfg, images) if images else ""


def render_list(
    ctx: CleanerContext,
    list_tag: Tag,
    *,
    include_images: bool = False,
) -> str:
    """Render an HTML `<ul>`/`<ol>` block with WeChat inline styles."""
    out = ctx.out_cfg
    font_family = cfg_str(out, "font_family", WECHAT_FONT_FAMILY)
    font_size = cfg_num_css(out, "font_size_px", 14)
    line_height = cfg_num_css(out, "line_height", 1.75)
    margin_bottom = cfg_num_css(out, "paragraph_margin_bottom_em", 0.85)
    item_v = cfg_num_css(out, "list_item_margin_vertical_em", 0.2)
    item_h = cfg_str(out, "list_item_margin_horizontal_css", "0")
    text_align = cfg_str(out, "list_text_align", "left")
    items: list[str] = []
    for li in list_tag.find_all("li", recursive=False):
        inner = cleanup_inline_html(
            render_inline_children(ctx, li, include_images=include_images)
        )
        if inner:
            items.append(
                f'<li style="margin:{item_v}em {item_h}; '
                f"font-family:{font_family}; font-size:{font_size}px; "
                f'line-height:{line_height}; text-align:{text_align};">{inner}</li>'
            )
    if not items:
        return ""
    tag_name = "ol" if list_tag.name == "ol" else "ul"
    margin_top = cfg_str(out, "list_margin_top_css", "0")
    margin_right = cfg_str(out, "list_margin_right_css", "0")
    margin_left = cfg_num_css(out, "list_margin_left_em", 1.4)
    padding_left = cfg_num_css(out, "list_padding_left_em", 1.2)
    return (
        f'<{tag_name} style="margin:{margin_top} {margin_right} {margin_bottom}em '
        f"{margin_left}em; padding-left:{padding_left}em; font-family:{font_family}; "
        f'font-size:{font_size}px; line-height:{line_height};">'
        f"{''.join(items)}</{tag_name}>"
    )


def build_summary_fragment(html_text: str, *, depth_style: bool = False) -> str:
    """Inline the fixed summary HTML `<style>` rules into a standalone `<section>`."""
    soup = BeautifulSoup(html_text, "html.parser")
    body = soup.body
    if body is None:
        return ""
    section = soup.new_tag("section")
    if depth_style:
        section["style"] = "margin:0 0 0.6em 0;"
        for child in list(body.contents):
            section.append(child.extract())
        return str(section)
    _apply_summary_style_rules(soup, body, section)
    for child in list(body.contents):
        section.append(child.extract())
    return str(section)


def _apply_summary_style_rules(
    soup: BeautifulSoup,
    body: Tag,
    section: Tag,
) -> None:
    for style in soup.find_all("style"):
        for selector, declarations in _CSS_RULE_RE.findall(style.get_text()):
            sel = selector.strip()
            if sel == "body":
                cleaned = _BODY_BOX_STRIP_RE.sub("", declarations)
                section["style"] = cleaned.strip().strip(";")
            else:
                for node in body.select(sel):
                    existing = tag_attr_str(node, "style")
                    node["style"] = declarations.strip() + ";" + existing
