"""Public interface for Word filtered HTML cleaning and WeChat HTML assembly."""

from __future__ import annotations

from report_to_wechat.adapters.html_cleaner.asset_inliner import copy_used_assets
from report_to_wechat.adapters.html_cleaner.block_tree import (
    assemble_merged_body_soup,
    extract_forecast_tables,
    forecast_blocks_to_views,
    locate_forecast_tables,
    strip_forecast_tables,
)
from report_to_wechat.adapters.html_cleaner.cleaner import (
    HtmlCleaner,
    render_toc_png_from_entries,
)
from report_to_wechat.adapters.html_cleaner.config_loader import (
    WORD_MODES,
    body_heading_style_names,
    body_matching_config,
    load_mode_config,
    prepare_mode_configs,
    resolve_assets_dir,
    resolve_configs_dir,
    safe_stem_ascii,
    validate_word_modes,
)
from report_to_wechat.adapters.html_cleaner.heading_renderer import (
    heading_occurrence_key,
    strip_weekly_heading_number,
)
from report_to_wechat.adapters.html_cleaner.inline_renderer import (
    build_summary_fragment,
)
from report_to_wechat.adapters.html_cleaner.models import (
    LOCAL_IMG_RE,
    LOSS_PROBLEM_PREFIXES,
    Block,
    CleanResult,
    FailedBlock,
    detect_encoding,
    read_bytes_retrying,
    read_text_auto,
)

from report_to_wechat.adapters.html_cleaner.postprocess import (
    FinalizeHtmlOutcome,
    FinalizeHtmlRequest,
    ProgressReporter,
    apply_word_size_budget,
    extract_validated_forecast_blocks,
    finalize_word_html,
    relinked_export_source,
    run_body_self_checks,
)

__all__ = [
    "LOCAL_IMG_RE",
    "LOSS_PROBLEM_PREFIXES",
    "WORD_MODES",
    "Block",
    "CleanResult",
    "FailedBlock",
    "FinalizeHtmlOutcome",
    "FinalizeHtmlRequest",
    "HtmlCleaner",
    "ProgressReporter",
    "apply_word_size_budget",
    "assemble_merged_body_soup",
    "body_heading_style_names",
    "body_matching_config",
    "build_summary_fragment",
    "copy_used_assets",
    "detect_encoding",
    "extract_forecast_tables",
    "extract_validated_forecast_blocks",
    "finalize_word_html",
    "forecast_blocks_to_views",
    "heading_occurrence_key",
    "load_mode_config",
    "locate_forecast_tables",
    "prepare_mode_configs",
    "read_bytes_retrying",
    "read_text_auto",
    "relinked_export_source",
    "render_toc_png_from_entries",
    "resolve_assets_dir",
    "resolve_configs_dir",
    "run_body_self_checks",
    "safe_stem_ascii",
    "strip_forecast_tables",
    "strip_weekly_heading_number",
    "validate_word_modes",
]
