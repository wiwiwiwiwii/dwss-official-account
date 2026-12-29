"""Per-conversion Word state and reuse of the native DOCX probe."""

from __future__ import annotations

from collections.abc import Mapping, Sequence
from dataclasses import dataclass, field
from pathlib import Path

from bs4 import Tag

from report_to_wechat.adapters import html_cleaner as hc
from report_to_wechat.adapters import ooxml
from report_to_wechat.app.ports import (
    ConversionError,
    ConversionRequest,
    WordDocumentHost,
)
from report_to_wechat.app.word_planning import GENERIC_FALLBACK_WARN, WordPrePlan
from report_to_wechat.domain.wechat_style import (
    ConfigMapping,
    OutlineHeading,
    validate_image_ppi,
)

PAGE1_BOOKMARK = "_r2wx_page1"
_REPORT_HEADER_MARKERS: tuple[str, ...] = (
    "证券研究报告",
    "东吴",
)


class SummaryNotFoundError(ConversionError):
    """Error raised when page-1 summary content cannot be located in a Word document."""


def _has_report_template_markers(
    probe: Path, package: ooxml.DocxPackage | None
) -> bool:
    parts = ooxml.docx_parts(probe, package=package)
    if parts is None:
        return False
    headers, titles = parts
    if titles:
        return True
    header_joined = "".join("".join(text.split()) for text in headers)
    return any(marker in header_joined for marker in _REPORT_HEADER_MARKERS)


def _summary_cfg_with_marker_guard(cfg: ConfigMapping) -> ConfigMapping:
    raw_summary = cfg.get("summary")
    summary_section = dict(raw_summary) if isinstance(raw_summary, Mapping) else {}
    summary_section["require_report_markers"] = True
    return {**cfg, "summary": summary_section}


@dataclass(slots=True)
class WordRunState:
    """Hold the staged document, detected modes and output for one conversion."""

    config_dir: Path
    assets_dir: Path
    source: Path
    temporary: Path
    progress: hc.ProgressReporter
    modes: list[str]
    toc: bool
    forecast_tables: bool
    title_kind: str = ""
    forecast_append: bool = False
    auto: bool = False
    generic_fallback: bool = False
    image_ppi: int = 220
    probe_docx: Path | None = None
    probe_page1_para_count: int | None = None
    summary_result: ooxml.SummaryExtractResult | None = None
    main_title: str = ""
    subtitle: str = ""
    fragments: list[str] = field(default_factory=list)
    forecast_blocks: list[Tag] = field(default_factory=list)
    final_html: str = ""
    docx_packages: dict[Path, ooxml.DocxPackage] = field(default_factory=dict)
    heading_outline: list[OutlineHeading] | None = None

    @classmethod
    def from_pre_plan(
        cls,
        request: ConversionRequest,
        staged_source: Path,
        temporary: Path,
        plan: WordPrePlan,
        progress: hc.ProgressReporter,
    ) -> WordRunState:
        """Build a `WordRunState` seeded with resolved pre-plan decisions and OOXML cache."""
        config_dir = hc.resolve_configs_dir(request.engine_root)
        assets_dir = hc.resolve_assets_dir(request.engine_root)
        image_ppi = validate_image_ppi(hc.load_mode_config("body", config_dir))
        packages = (
            {staged_source: plan.docx_package} if plan.docx_package is not None else {}
        )
        return cls(
            config_dir=config_dir,
            assets_dir=assets_dir,
            source=staged_source,
            temporary=temporary,
            progress=progress,
            modes=plan.modes,
            toc=plan.toc,
            forecast_tables=request.forecast_tables,
            title_kind=plan.title_kind,
            forecast_append=plan.forecast_append,
            auto=plan.auto,
            generic_fallback=plan.generic_fallback,
            image_ppi=image_ppi,
            summary_result=plan.summary_result,
            main_title=plan.ooxml_titles[0],
            subtitle=plan.ooxml_titles[1],
            docx_packages=packages,
        )

    def activate_generic_fallback(self) -> None:
        """Switch state into generic non-template Word mode and emit warning + ETA budget step."""
        self.progress.note(GENERIC_FALLBACK_WARN)
        self.generic_fallback = True
        self.modes = ["body"]
        self.toc = False
        self.forecast_append = False
        self.title_kind = ""
        self.progress.add_step("转换正文（按普通 Word 文档全文转换）", "word_generic")

    def get_docx_package(self, path: Path) -> ooxml.DocxPackage | None:
        """Return a cached read-only `DocxPackage` for `path`, opening once on miss."""
        cached = self.docx_packages.get(path)
        if cached is not None:
            return cached
        pkg = ooxml.open_docx_package(path)
        if pkg is not None:
            self.docx_packages[path] = pkg
        return pkg

    def ensure_native_probe(
        self,
        host: WordDocumentHost,
        *,
        toc_bookmarks: Sequence[str] = (),
    ) -> tuple[Path, Mapping[str, int]]:
        """Reuse a saved probe unless live TOC page numbers require a fresh export."""
        if (
            self.probe_docx is not None
            and self.probe_docx.is_file()
            and not toc_bookmarks
        ):
            return self.probe_docx, {}
        stem = hc.safe_stem_ascii(self.source)
        probe = self.temporary / f"{stem}_native_probe.docx"
        result = host.create_docx_probe(self.source, probe, toc_bookmarks=toc_bookmarks)
        self.docx_packages.pop(result.docx_path, None)
        self.probe_docx = result.docx_path
        self.probe_page1_para_count = result.page1_para_count
        return result.docx_path, result.toc_pages

    def ensure_style_probe(self, host: WordDocumentHost) -> Path:
        """Read styles from the staged DOCX or export a probe for a legacy document."""
        if self.source.suffix.lower() == ".docx":
            return self.source
        probe, _ = self.ensure_native_probe(host)
        return probe

    def extract_summary_via_probe(
        self, host: WordDocumentHost, cfg: ConfigMapping
    ) -> str:
        """Extract page-1 summary HTML from a native `.docx` probe, reusing its cached XML."""
        probe, _ = self.ensure_native_probe(host)
        pkg = self.get_docx_package(probe)
        effective_cfg = (
            _summary_cfg_with_marker_guard(cfg)
            if self.auto
            and list(self.modes) == ["summary"]
            and not _has_report_template_markers(probe, pkg)
            else cfg
        )
        direct = ooxml.extract_docx_summary(probe, effective_cfg, package=pkg)
        if direct.status is ooxml.SummaryExtractStatus.EXTRACTED:
            return direct.html
        if direct.reason == "unreadable_docx":
            raise ConversionError("Could not read native probe .docx.")
        if direct.status is ooxml.SummaryExtractStatus.NEEDS_NATIVE:
            by_bookmark = ooxml.extract_docx_summary(
                probe, effective_cfg, page1_bookmark=PAGE1_BOOKMARK, package=pkg
            )
            if by_bookmark.status is ooxml.SummaryExtractStatus.EXTRACTED:
                return by_bookmark.html
            if self.probe_page1_para_count:
                by_count = ooxml.extract_docx_summary(
                    probe,
                    effective_cfg,
                    page1_para_count=self.probe_page1_para_count,
                    package=pkg,
                )
                if by_count.status is ooxml.SummaryExtractStatus.EXTRACTED:
                    return by_count.html
        raise SummaryNotFoundError("Could not locate summary content on page 1.")

    def fill_missing_titles_from_probe(self) -> None:
        """Fill only missing title fields from an existing probe."""
        if (not self.main_title or not self.subtitle) and self.probe_docx is not None:
            probe_main, probe_sub = ooxml.read_docx_title_fields(
                self.probe_docx,
                page1_bookmark=PAGE1_BOOKMARK,
                package=self.get_docx_package(self.probe_docx),
            )
            if not self.main_title:
                self.main_title = probe_main
            if not self.subtitle:
                self.subtitle = probe_sub
