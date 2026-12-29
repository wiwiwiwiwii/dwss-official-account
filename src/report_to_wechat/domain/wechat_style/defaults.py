"""Authoritative WeChat typography constants and default conversion style configurations."""

from __future__ import annotations

type JsonScalar = str | int | float | bool | None
type JsonValue = JsonScalar | list[JsonValue] | dict[str, JsonValue]
type ConfigMapping = dict[str, JsonValue]

WECHAT_FONT_FAMILY = (
    "mp-quote, PingFang SC, system-ui, -apple-system, BlinkMacSystemFont, "
    "Helvetica Neue, Hiragino Sans GB, Microsoft YaHei UI, Microsoft YaHei, Arial, sans-serif"
)
WECHAT_FONT_FAMILY_PREFIX = "mp-quote, PingFang SC, system-ui, -apple-system"
FONT_FAMILY_CONFIG_KEYS: tuple[tuple[str, str], ...] = (
    ("output", "font_family"),
    ("output", "heading_font_family"),
    ("styles", "subheading_font_family"),
)
WEEKLY_HEADING_BG_URL = (
    "https://mmbiz.qpic.cn/mmbiz_png/fgnkxfGnnkRntkTEhlnCAXsPQXKEx3C0usHib3AgibeKROMf1Pos"
    "ItCxXbbJoAYibulRGR6JfbyE3fonvhN4pGtibw/640?wx_fmt=png"
)

VALID_CONVERSION_MODES: tuple[str, ...] = ("summary", "body", "weekly")
DEFAULT_IMAGE_PPI = 220
MIN_IMAGE_PPI = 19
MAX_IMAGE_PPI = 480

_DEFAULT_BODY_CONFIG: ConfigMapping = {
    "output": {
        "font_family": WECHAT_FONT_FAMILY,
        "font_size_px": 14,
        "line_height": 1.75,
        "page_margin_css": "24px auto",
        "page_padding_css": "0 20px",
        "page_max_width_px": 860,
        "page_background_color": "#ffffff",
        "page_text_color": "#000000",
        "first_line_indent_em": 2,
        "paragraph_margin_bottom_em": 0.85,
        "paragraph_margin_top_css": "0",
        "paragraph_margin_right_css": "0",
        "paragraph_margin_left_css": "0",
        "paragraph_text_align": "left",
        "inline_bold_font_weight": 700,
        "inline_underline_text_decoration": "underline",
        "inline_underline_offset_em": 0.08,
        "generate_docx": False,
        "generate_html": True,
        "generate_images": True,
        "image_pixels_per_inch": DEFAULT_IMAGE_PPI,
        "figure_caption_font_size_px": 14,
        "figure_source_font_size_px": 13,
        "figure_caption_text_color": "#17365d",
        "figure_caption_margin_top_em": 0.55,
        "figure_caption_margin_bottom_em": 0.22,
        "figure_caption_margin_right_css": "0",
        "figure_caption_margin_left_css": "0",
        "figure_caption_text_indent_css": "0",
        "figure_caption_text_align": "left",
        "figure_caption_line_height": 1.6,
        "figure_source_margin_top_em": 0.18,
        "figure_source_margin_bottom_em": 1.2,
        "figure_source_margin_right_css": "0",
        "figure_source_margin_left_css": "0",
        "figure_source_text_indent_css": "0",
        "figure_source_text_align": "left",
        "figure_source_line_height": 1.6,
        "figure_source_text_color": "#888888",
        "image_margin_css": "0 auto",
        "image_border_css": "0",
        "figure_image_container_margin_css": "0",
        "figure_image_container_text_indent_css": "0",
        "figure_image_container_text_align": "center",
        "figure_image_container_line_height": 1,
        "summary_section_margin_css": "0 0 0.6em 0",
        "toc_image_margin_css": "0.6em 0 1.0em 0",
        "toc_image_text_indent_css": "0",
        "toc_image_text_align": "center",
        "toc_image_line_height": 1,
        "heading_font_family": WECHAT_FONT_FAMILY,
        "heading_level_1_font_size_px": 17,
        "heading_level_2_font_size_px": 14,
        "heading_level_3_font_size_px": 14,
        "heading_level_1_text_color": "#D97A45",
        "heading_level_1_bracket_color": "#5F8FE8",
        "heading_level_23_background_color": "#76A2E9",
        "heading_level_23_text_color": "#FFFFFF",
        "heading_level_23_line_height": 1.5,
        "heading_margin_top_em": 1.15,
        "heading_margin_bottom_em": 0.55,
        "heading_margin_horizontal_css": "0",
        "heading_level_1_margin_bottom_em": 0.0,
        "heading_inline_padding_vertical_em": 0.22,
        "heading_inline_padding_horizontal_em": 0.55,
        "heading_border_radius_px": 8,
        "heading_level_1_border_px": 6,
        "heading_text_indent_css": "0",
        "heading_level_1_text_align": "center",
        "heading_level_23_text_align": "left",
        "heading_level_1_font_weight": 700,
        "heading_level_23_font_weight": 700,
        "heading_level_1_border_style": "solid",
        "heading_level_1_background_color": "#ffffff",
        "heading_level_1_gap_horizontal_px": 8,
        "heading_level_1_gap_border_extra_px": 2,
        "heading_level_1_line_height": 1.6,
        "heading_spacer_margin_css": "0",
        "heading_spacer_text_indent_css": "0",
        "heading_spacer_text_align": "left",
        "list_item_margin_vertical_em": 0.2,
        "list_item_margin_horizontal_css": "0",
        "list_text_align": "left",
        "list_margin_top_css": "0",
        "list_margin_right_css": "0",
        "list_margin_left_em": 1.4,
        "list_padding_left_em": 1.2,
        "table_fallback_text_indent_css": "0",
        "weekly_heading_level_1_outer_margin_horizontal_css": "auto",
        "weekly_heading_level_1_padding_css": "0",
        "weekly_heading_level_1_text_align": "center",
        "weekly_heading_level_1_background_margin_css": "0 auto",
        "weekly_heading_level_1_background_size": "100% 100%",
        "weekly_heading_level_1_background_repeat": "no-repeat",
        "weekly_heading_level_1_background_position": "center",
        "weekly_heading_level_1_text_margin_right_css": "0",
        "weekly_heading_level_1_text_margin_bottom_css": "0",
    },
    "document": {
        "start_mode": "first_main_heading",
        "use_custom_heading_blocks": True,
        "use_heading_style_names_only": True,
        "stop_at_patterns": ["免责声明", "免责及评级说明", "评级说明", "投资评级标准"],
        "drop_title_patterns": ["内容目录", "图表目录"],
        "drop_exact_or_contains_patterns": ["请务必阅读正文之后的免责声明部分"],
        "remove_toc": True,
        "remove_images": False,
        "remove_tables": True,
        "table_to_text": False,
        "render_tables": True,
        "render_valuation_table": False,
        "valuation_table_keyword": "估值表",
        "heading_as_bold_paragraph": True,
        "relink_local_charts": True,
    },
    "matching": {
        "main_heading_regex": r"^\s*\d+\.\s*\S+",
        "heading_like_regex": r"^\s*(?:\d+(?:\.\d+)*[\.,]?|[ivxlcdmIVXLCDM]+\.)\s*\S+",
        "heading_level_1_regex": r"^\s*\d+\.\s+\S+",
        "heading_level_2_regex": r"^\s*\d+\.\d+\.\s+\S+",
        "heading_level_3_regex": r"^\s*\d+\.\d+\.\d+\.\s+\S+",
        "heading_level_1_style_names": ["【正文】一级标题"],
        "heading_level_2_style_names": ["【正文】二级标题"],
        "heading_level_3_style_names": ["【正文】三级标题"],
        "caption_regex": r"^\s*(?:图|表)\s*\d+\s*[：:]",
        "source_regex": r"^\s*(?:数据来源|资料来源|资料及数据来源|[Ss]ources?)\s*[：:]",
        "toc_entry_regex": r"\.{3,}\s*\d+\s*$",
    },
    "front_matter": {
        "enable": False,
        "include_summary": True,
        "include_toc_image": True,
        "toc_image": {
            "title": "目录",
            "show_title_bar": True,
            "show_page_numbers": True,
            "max_levels": 3,
        },
    },
}

_DEFAULT_SUMMARY_CONFIG: ConfigMapping = {
    "output": {
        "font_family": WECHAT_FONT_FAMILY,
        "font_size_px": 14,
        "line_height": 2.0,
        "page_margin_css": "24px auto",
        "page_padding_css": "0 20px",
        "page_max_width_px": 860,
        "page_background_color": "#ffffff",
        "page_text_color": "#000000",
        "first_line_indent_em": 2,
        "paragraph_margin_bottom_em": 0.85,
        "paragraph_margin_top_css": "0",
        "paragraph_margin_right_css": "0",
        "paragraph_margin_left_css": "0",
        "inline_bold_font_weight": 700,
        "inline_underline_text_decoration": "underline",
        "inline_underline_offset_em": 0.08,
        "generate_html": True,
        "output_suffix": "_summary_extract.html",
    },
    "summary": {
        "control_name_keywords": ["报告摘要", "AUTO_SAVE_Summary"],
        "start_heading_keywords": ["投资要点", "核心观点", "摘要", "主要观点"],
        "require_left_align_for_heading": True,
        "fallback_to_first_page": True,
        "strip_leading_markers": True,
        "detect_heading_by_neighbors": True,
        "fast_format_runs": True,
    },
    "styles": {
        "subheading_bg_color": "#76A2E9",
        "subheading_text_color": "#FFFFFF",
        "subheading_font_family": WECHAT_FONT_FAMILY,
        "subheading_font_size_px": 14,
        "subheading_line_height": 1.5,
        "subheading_border_radius_px": 8,
        "subheading_padding_vertical_em": 0.22,
        "subheading_padding_horizontal_em": 0.55,
        "subheading_margin_top_em": 1.15,
        "subheading_margin_right_css": "0",
        "subheading_margin_bottom_em": 0.55,
        "subheading_margin_left_css": "0",
        "subheading_text_indent_css": "0",
        "subheading_text_align": "left",
        "subheading_font_weight": 700,
        "bullet_line_height": 2.0,
        "bullet_paragraph_margin_css": "0",
        "bullet_paragraph_text_indent_css": "0",
        "bullet_paragraph_text_align": "left",
        "bullet_list_style_type": "square",
        "bullet_list_margin_top_css": "0",
        "bullet_list_margin_right_css": "0",
        "bullet_list_margin_left_css": "0",
        "bullet_list_padding_left_em": 1.55,
        "bullet_list_margin_bottom_em": 0.85,
        "bullet_item_margin_top_px": 8,
        "heading_blank_line_before": True,
        "heading_spacer_margin_css": "0",
        "heading_spacer_text_indent_css": "0",
        "heading_spacer_text_align": "left",
    },
    "matching": {
        "leading_marker_regex": r"^\[[A-Za-z0-9_]+\]",
        "bullet_chars_regex": r"^[\u25A0\u25AA\u25CF\u2022\u2027\u00B7\-\*]+",
        "space_regex": r"\s+",
    },
}


def copy_json_value(value: JsonValue) -> JsonValue:
    """Recursively copy a JSON value so callers cannot mutate shared defaults."""
    if isinstance(value, dict):
        return {k: copy_json_value(v) for k, v in value.items()}
    if isinstance(value, list):
        return [copy_json_value(item) for item in value]
    return value


def build_default_body_config() -> ConfigMapping:
    """Return a fresh deep copy of the default body/weekly style configuration."""
    return {k: copy_json_value(v) for k, v in _DEFAULT_BODY_CONFIG.items()}


def build_default_summary_config() -> ConfigMapping:
    """Return a fresh deep copy of the default summary style configuration."""
    return {k: copy_json_value(v) for k, v in _DEFAULT_SUMMARY_CONFIG.items()}
