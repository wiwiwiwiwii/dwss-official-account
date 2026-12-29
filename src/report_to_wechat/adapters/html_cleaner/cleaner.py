"""Orchestrator for cleaning Word filtered HTML into WeChat-compliant HTML."""

from __future__ import annotations

import re
from collections import Counter
from collections.abc import Mapping, Sequence
from pathlib import Path

from bs4 import BeautifulSoup

from report_to_wechat.adapters.html_cleaner.asset_inliner import register_asset
from report_to_wechat.adapters.html_cleaner.block_tree import (
    HTML_HEADING_TAGS,
    find_start_index,
    find_stop_index,
    iter_blocks,
    mark_drop_patterns,
    mark_media_related_blocks,
    mark_out_of_range,
    mark_toc_blocks,
    render_uncaptioned_nested_table,
)
from report_to_wechat.adapters.html_cleaner.figure_extractor import (
    render_figure_segment,
)
from report_to_wechat.adapters.html_cleaner.heading_renderer import (
    annotate_heading_levels,
    is_heading_like,
    render_custom_heading,
)
from report_to_wechat.adapters.html_cleaner.inline_renderer import (
    build_block_img_tag,
    cleanup_inline_html,
    render_body_paragraph_html,
    render_inline_children,
    render_inline_image_container,
    render_list,
)
from report_to_wechat.adapters.html_cleaner.models import (
    LOCAL_IMG_RE,
    LOSS_PROBLEM_PREFIXES,
    Block,
    CleanerContext,
    CleanResult,
    FailedBlock,
    cfg_bool,
    cfg_num_css,
    cfg_section,
    cfg_str,
    compile_cleaner_regexes,
    image_srcs,
    noop_log,
    read_text_auto,
)
from report_to_wechat.adapters.html_cleaner.table_renderer_bridge import (
    prerender_data_tables_parallel,
    render_data_table_block,
    render_leftover_table_text,
    render_valuation_block,
    table_to_text,
)
from report_to_wechat.adapters.image_render import TocRenderOptions, render_toc
from report_to_wechat.app.ports import ConversionError, LogCallback
from report_to_wechat.domain.forecast import RenderedBlockText, RenderProblem
from report_to_wechat.domain.wechat_style import (
    WECHAT_FONT_FAMILY,
    OutlineHeading,
    TocEntry,
    filter_toc_entries,
)


class HtmlCleaner:
    """Clean Word filtered HTML into WeChat-compliant HTML with per-block fail-soft isolation."""

    def __init__(
        self,
        config: Mapping[str, object],
        *,
        on_log: LogCallback = noop_log,
    ) -> None:
        matching = cfg_section(config, "matching")
        doc_cfg = cfg_section(config, "document")
        out_cfg = cfg_section(config, "output")
        self.ctx = CleanerContext(
            config=config,
            matching=matching,
            doc_cfg=doc_cfg,
            out_cfg=out_cfg,
            regexes=compile_cleaner_regexes(matching),
            on_log=on_log,
        )

    @property
    def generated_dir(self) -> Path | None:
        """Temporary directory where table/valuation/TOC PNGs are rendered."""
        return self.ctx.generated_dir

    @generated_dir.setter
    def generated_dir(self, value: Path | None) -> None:
        self.ctx.generated_dir = value

    @property
    def source_docx_path(self) -> Path | None:
        """Source `.docx` (or `.doc` probe `.docx`) used for valuation table extraction."""
        return self.ctx.source_docx_path

    @source_docx_path.setter
    def source_docx_path(self, value: Path | None) -> None:
        self.ctx.source_docx_path = value

    @property
    def weekly_heading_asset_path(self) -> Path:
        """Path to the built-in `weekly-heading.png` asset."""
        return self.ctx.weekly_heading_asset_path

    @weekly_heading_asset_path.setter
    def weekly_heading_asset_path(self, value: Path) -> None:
        self.ctx.weekly_heading_asset_path = value

    @property
    def render_problems(self) -> list[RenderProblem]:
        """Structured lost-image / render problems recorded during cleaning."""
        return self.ctx.render_problems

    @property
    def failed_blocks(self) -> list[FailedBlock]:
        """Deduplicated failed or partially-failed blocks for user reporting."""
        return self.ctx.failed_blocks

    @property
    def rendered_block_texts(self) -> list[RenderedBlockText]:
        """Rendered block indices paired with their normalized plain text."""
        return self.ctx.rendered_block_texts

    @property
    def heading_outline(self) -> list[OutlineHeading]:
        """Document heading outline used for level matching and TOC alignment."""
        return self.ctx.heading_outline

    def set_heading_outline(self, outline: Sequence[OutlineHeading]) -> None:
        """Configure the document heading outline extracted from `.docx` styles."""
        self.ctx.heading_outline = list(outline)

    def set_heading_text_occurrences(
        self,
        occurrences: Mapping[str, Sequence[int]],
    ) -> None:
        """Configure per-text heading/body occurrence sequences from `.docx`."""
        self.ctx.heading_text_occurrences = {
            key: list(levels) for key, levels in occurrences.items()
        }

    def reset_valuation_cache(self) -> None:
        """Clear cached valuation PNG before processing a new document."""
        self.ctx.valuation_cache = None

    def clean_html_file(
        self,
        html_path: Path,
        asset_subdir_name: str,
        *,
        summary_html: str = "",
        toc_png_path: Path | str | None = None,
    ) -> CleanResult:
        """Clean `html_path` into final WeChat HTML."""
        self.ctx.reset_for_file(html_path, asset_subdir_name)
        blocks = self._parse_and_classify_blocks(html_path)
        prerender_data_tables_parallel(self.ctx, blocks)
        rendered_blocks = self._render_all_blocks(blocks)
        if not self._has_substantive_output(rendered_blocks):
            raise ConversionError(
                "Nothing left after cleaning. Check config or document structure."
            )
        self._escalate_unreported_loss_problems(blocks)
        front_html = self._build_front_matter(summary_html, toc_png_path)
        web_blocks = [
            LOCAL_IMG_RE.sub("", part) for part in [*front_html, *rendered_blocks]
        ]
        return CleanResult(
            html_text=self._wrap_full_html("\n".join(web_blocks)),
            asset_map=dict(self.ctx.asset_map),
        )

    def _parse_and_classify_blocks(self, html_path: Path) -> list[Block]:
        soup = BeautifulSoup(read_text_auto(html_path), "html.parser")
        body = soup.body or soup
        include_headings = cfg_bool(
            self.ctx.doc_cfg, "include_html_headings", default=False
        )
        blocks = [
            Block(tag, idx)
            for idx, tag in enumerate(
                iter_blocks(body, include_html_headings=include_headings)
            )
        ]
        if not blocks:
            raise ConversionError(f"No usable content found in HTML: {html_path}")
        mark_toc_blocks(self.ctx, blocks)
        start_idx = find_start_index(self.ctx, blocks)
        stop_idx = find_stop_index(self.ctx, blocks, start_idx)
        mark_out_of_range(blocks, start_idx, stop_idx)
        mark_drop_patterns(self.ctx, blocks)
        mark_media_related_blocks(self.ctx, blocks)
        annotate_heading_levels(self.ctx, blocks)
        return blocks

    def _render_all_blocks(
        self,
        blocks: Sequence[Block],
    ) -> list[str]:
        heading_map = {
            re.sub(r"\s+", "", item.text): item.text.strip()
            for item in self.ctx.heading_outline
            if item.text.strip()
        }
        max_key_len = max((len(k) for k in heading_map), default=0)
        rendered_blocks: list[str] = []
        for block in blocks:
            if block.drop:
                continue
            rendered = self._render_one_block_isolated(block, heading_map, max_key_len)
            self._audit_block_images(block, rendered)
            if rendered:
                rendered_blocks.append(rendered)
                self.ctx.rendered_block_texts.append(
                    RenderedBlockText(block_index=block.idx, text=block.text)
                )
        return rendered_blocks

    @staticmethod
    def _has_substantive_output(rendered_blocks: Sequence[str]) -> bool:
        for part in rendered_blocks:
            if "<img" in part.lower():
                return True
            if BeautifulSoup(part, "html.parser").get_text(strip=True):
                return True
        return False

    def _render_one_block_isolated(
        self,
        block: Block,
        heading_map: Mapping[str, str],
        max_key_len: int,
    ) -> str:
        self.ctx.current_block_idx = block.idx
        self.ctx.current_block = block
        self._update_current_heading(block, heading_map, max_key_len)
        self.ctx.heading_at[block.idx] = self.ctx.current_heading
        self.ctx.previous_caption_at[block.idx] = self.ctx.previous_caption
        try:
            if block.render_failure is not None:
                raise block.render_failure
            rendered = self.render_block(block)
        except Exception as exc:  # noqa: BLE001 - per-block fail-soft isolation
            self.ctx.note_failed(
                block, "未能转换，原位置只留一个空行", f"{type(exc).__name__}: {exc}"
            )
            rendered = render_body_paragraph_html(self.ctx.out_cfg, "<br/>")
        self.ctx.previous_caption = self.ctx.caption_label(block.text)
        return rendered.strip()

    def _update_current_heading(
        self,
        block: Block,
        heading_map: Mapping[str, str],
        max_key_len: int,
    ) -> None:
        if not heading_map or block.tag.name == "table" or not block.text:
            return
        compact = re.sub(r"\s+", "", block.text)
        if len(compact) > max_key_len + 6:
            return
        exact = heading_map.get(compact)
        if exact is not None:
            self.ctx.current_heading = exact
            return
        for key, heading in heading_map.items():
            if compact.endswith(key) and len(compact) - len(key) <= 6:
                self.ctx.current_heading = heading
                return

    def _images_enabled(self) -> bool:
        return not cfg_bool(
            self.ctx.doc_cfg, "remove_images", default=True
        ) and cfg_bool(self.ctx.out_cfg, "generate_images", default=True)

    def _audit_block_images(self, block: Block, rendered: str) -> None:
        if not self._images_enabled():
            return
        source_srcs = image_srcs(block.tag)
        if source_srcs and "<img" not in rendered:
            self.ctx.note_render_problem("源块中的图片没有进入成品")
        for src, needed in Counter(source_srcs).items():
            used = self.ctx.visited_image_counts.get((block.idx, src), 0)
            if used < needed:
                self.ctx.note_render_problem(
                    f"源块中的图片没有被成品用掉（{needed} 张里只用了 {used} 张）：{src[:120]!r}"
                )

    def _escalate_unreported_loss_problems(self, blocks: Sequence[Block]) -> None:
        by_idx = {block.idx: block for block in blocks}
        reported = {item.idx for item in self.ctx.failed_blocks}
        for problem in list(self.ctx.render_problems):
            if not problem.message.startswith(LOSS_PROBLEM_PREFIXES):
                continue
            block = by_idx.get(problem.block_index)
            if block is not None and block.idx not in reported:
                reported.add(block.idx)
                self.ctx.note_failed(
                    block,
                    "中有图片或表格未能完整进入成品（缺失处留空）",
                    problem.message,
                    record_problem=False,
                )

    def render_block(self, block: Block) -> str:
        """Render a single classified `Block` into HTML."""
        if block.role == "valuation_table":
            return render_valuation_block(self.ctx, block)
        if block.role == "data_table":
            table_html = render_data_table_block(self.ctx, block)
            if block.table_build is not None and not block.table_build.caption_html:
                return render_uncaptioned_nested_table(
                    self.ctx, block, table_html, images_enabled=self._images_enabled()
                )
            return table_html
        if block.role == "figure_table":
            return self._render_figure_table_block(block)
        if block.tag.name == "table":
            return self._render_unclassified_table(block)
        if block.role == "figure_image":
            return self._render_figure_image_block(block)
        if block.tag.name in {"ul", "ol"}:
            return render_list(
                self.ctx,
                block.tag,
                include_images=block.has_image and self._images_enabled(),
            )
        return self._render_text_block(block)

    def _render_figure_table_block(self, block: Block) -> str:
        if not cfg_bool(self.ctx.out_cfg, "generate_images", default=True):
            return ""
        return "\n".join(
            render_figure_segment(self.ctx, seg) for seg in block.figure_segments
        )

    def _render_figure_image_block(self, block: Block) -> str:
        if not cfg_bool(self.ctx.out_cfg, "generate_images", default=True):
            return ""
        return render_inline_image_container(self.ctx, block.tag)

    def _render_unclassified_table(self, block: Block) -> str:
        text_part = ""
        if cfg_bool(self.ctx.doc_cfg, "render_tables", default=True):
            text_part = render_leftover_table_text(self.ctx, block.tag)
        remove_tables = cfg_bool(self.ctx.doc_cfg, "remove_tables", default=False)
        if not text_part:
            if remove_tables:
                return ""
            if cfg_bool(self.ctx.doc_cfg, "table_to_text", default=True):
                text_part = table_to_text(self.ctx, block.tag)
        if not remove_tables and block.has_image and self._images_enabled():
            img_part = render_inline_image_container(self.ctx, block.tag)
            if img_part:
                return f"{text_part}\n{img_part}" if text_part else img_part
        return text_part

    def _render_text_block(self, block: Block) -> str:
        text = block.text
        if not text:
            return ""
        include_images = block.has_image and self._images_enabled()
        inner = cleanup_inline_html(
            render_inline_children(self.ctx, block.tag, include_images=include_images)
        )
        if not inner:
            return ""
        if block.heading_level in {1, 2, 3} and cfg_bool(
            self.ctx.doc_cfg, "use_custom_heading_blocks", default=True
        ):
            return render_custom_heading(self.ctx, block.heading_level, inner)
        is_html_heading = (block.tag.name or "").lower() in HTML_HEADING_TAGS
        if cfg_bool(self.ctx.doc_cfg, "heading_as_bold_paragraph", default=True) and (
            is_html_heading or is_heading_like(self.ctx, block.tag, text)
        ):
            inner = f"<strong>{inner}</strong>"
        return render_body_paragraph_html(self.ctx.out_cfg, inner)

    def _build_front_matter(
        self,
        summary_html: str,
        toc_png_path: Path | str | None,
    ) -> list[str]:
        parts: list[str] = []
        cleaned_summary = (summary_html or "").strip()
        if cleaned_summary:
            margin = cfg_str(
                self.ctx.out_cfg, "summary_section_margin_css", "0 0 0.6em 0"
            )
            parts.append(
                f'<section style="margin:{margin};">{cleaned_summary}</section>'
            )
        if toc_png_path:
            toc_html = self.render_toc_image(toc_png_path)
            if toc_html:
                parts.append(toc_html)
        return parts

    def render_toc_image(
        self,
        toc_png_path: Path | str,
    ) -> str:
        """Embed a rendered TOC PNG as a centered `<p><img></p>` block."""
        try:
            path = Path(toc_png_path)
            if not path.exists():
                return ""
            self.ctx.opaque_generated_paths.add(path.resolve())
            resolved = register_asset(self.ctx, path.as_uri(), inline=True)
            if not resolved:
                return ""
            img_html = build_block_img_tag(self.ctx.out_cfg, resolved)
            out = self.ctx.out_cfg
            return (
                f'<p style="margin:{cfg_str(out, "toc_image_margin_css", "0.6em 0 1.0em 0")}; '
                f"text-indent:{cfg_str(out, 'toc_image_text_indent_css', '0')}; "
                f"text-align:{cfg_str(out, 'toc_image_text_align', 'center')}; "
                f'line-height:{cfg_num_css(out, "toc_image_line_height", 1)};">'
                f"{img_html}</p>"
            )
        except OSError:
            return ""

    def report_failed_blocks(
        self,
        pages: Mapping[int, Sequence[int]] | None = None,
    ) -> None:
        """Emit `[warn]` location lines for each failed/partially failed block."""
        for item in self.ctx.failed_blocks:
            where: list[str] = []
            hits = (pages or {}).get(item.idx) or ()
            if hits:
                where.append("Word 第 " + "、".join(str(p) for p in hits) + " 页")
            chapter = self.ctx.heading_at.get(item.idx, "")
            if chapter:
                where.append(f"「{chapter[:30]}」一节")
            if item.caption:
                where.append(item.caption)
            where.append(f"正文第 {item.idx} 块（{item.kind}，开头「{item.opening}」）")
            self.ctx.on_log(
                f"  [warn] {'、'.join(where)}{item.detail}，请对照原文人工补充：{item.error}"
            )

    def _wrap_full_html(self, body_html: str) -> str:
        out = self.ctx.out_cfg
        return (
            '<!DOCTYPE html>\n<html lang="zh-CN">\n<head>\n'
            '<meta charset="utf-8" />\n'
            '<meta name="viewport" content="width=device-width, initial-scale=1" />\n'
            "<title>cleaned_wechat_output</title>\n</head>\n"
            f'<body style="margin:{cfg_str(out, "page_margin_css", "24px auto")}; '
            f"padding:{cfg_str(out, 'page_padding_css', '0 20px')}; "
            f"max-width:{cfg_num_css(out, 'page_max_width_px', 860)}px; "
            f"background:{cfg_str(out, 'page_background_color', '#ffffff')}; "
            f"color:{cfg_str(out, 'page_text_color', '#000000')}; "
            f"font-family:{cfg_str(out, 'font_family', WECHAT_FONT_FAMILY)}; "
            f"font-size:{cfg_num_css(out, 'font_size_px', 14)}px; "
            f"line-height:{cfg_num_css(out, 'line_height', 1.75)}; "
            'text-align:left; word-break:break-word;">\n'
            f"{body_html}\n</body>\n</html>\n"
        )


def render_toc_png_from_entries(
    toc_list: Sequence[Sequence[TocEntry]],
    outline: Sequence[OutlineHeading],
    fm_cfg: Mapping[str, object],
    out_png: Path,
    *,
    on_log: LogCallback = noop_log,
) -> Path | None:
    """Filter content TOC entries and render them to `out_png`, returning None on skip/error."""
    raw_opts = fm_cfg.get("toc_image")
    toc_opts_map = raw_opts if isinstance(raw_opts, Mapping) else {}
    max_levels = int(str(toc_opts_map.get("max_levels", 3) or 3))
    try:
        entries = filter_toc_entries(toc_list, outline, max_levels=max_levels)
    except Exception as exc:  # noqa: BLE001 - TOC filtering fail-soft
        on_log(f"  -> TOC image skipped: {exc}")
        return None
    if not entries:
        on_log("  -> TOC image skipped: no content TOC entries found")
        return None
    opts = TocRenderOptions(
        title=str(toc_opts_map.get("title", "目录") or ""),
        show_title_bar=bool(toc_opts_map.get("show_title_bar", True)),
        show_page_numbers=bool(toc_opts_map.get("show_page_numbers", True)),
    )
    try:
        render_toc(entries, out_png, opts=opts)
        on_log(f"  -> TOC image: {len(entries)} entries")
        return out_png
    except Exception as exc:  # noqa: BLE001 - TOC render fail-soft
        on_log(f"  -> TOC image skipped: {exc}")
        return None
