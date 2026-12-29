"""Pure conversion mode, batch limit, and platform capability validation rules."""

from __future__ import annotations

from collections.abc import Sequence
from dataclasses import dataclass

WORD_SUFFIXES: tuple[str, ...] = (".doc", ".docx")
PPT_SUFFIXES: tuple[str, ...] = (".ppt", ".pptx")
SLIDE_SUFFIXES: tuple[str, ...] = (".pdf", ".ppt", ".pptx")
SOURCE_SUFFIXES: tuple[str, ...] = WORD_SUFFIXES + SLIDE_SUFFIXES

MAX_BATCH_FILES = 30
MAX_FILE_BYTES = 100 * 1024 * 1024

AUTO_MODE = "auto"
SLIDES_MODE = "slides"
WORD_MODES: tuple[str, ...] = ("summary", "body", "weekly")

REPORT_TYPES: tuple[str, ...] = ("点评", "深度", "周报")
AUTO_TYPE = "自动"
TITLE_TYPES: tuple[str, ...] = REPORT_TYPES + (AUTO_TYPE,)


@dataclass(frozen=True, slots=True)
class PlatformCapabilities:
    """Platform-injected office engine capabilities (no sys.platform in domain)."""

    word_installed: bool = True
    powerpoint_supported: bool = True


@dataclass(frozen=True, slots=True)
class InputFileSpec:
    """Metadata for one input file submitted to a conversion batch."""

    name: str
    size_bytes: int


@dataclass(frozen=True, slots=True)
class ValidatedModes:
    """Normalized conversion modes paired with resolved report and title types."""

    modes: tuple[str, ...]
    report_type: str
    title_type: str


def file_basename(raw_path: str) -> str:
    """Extract the final path component across both Windows and POSIX separators."""
    trimmed = raw_path.rstrip("/\\")
    if not trimmed:
        return ""
    sep_pos = max(trimmed.rfind("/"), trimmed.rfind("\\"))
    return trimmed[sep_pos + 1 :] if sep_pos >= 0 else trimmed


def file_suffix_lower(name_or_path: str) -> str:
    """Return the lowercase file extension (matching pathlib.Path.suffix semantics)."""
    base = file_basename(name_or_path)
    dot = base.rfind(".")
    if dot <= 0:
        return ""
    return base[dot:].lower()


def is_office_lock_file(name_or_path: str) -> bool:
    """Return True for Office temporary lock files starting with ``~$``."""
    return file_basename(name_or_path).startswith("~$")


def is_word_source(name_or_path: str) -> bool:
    """Return True if the filename has a Word extension (``.doc`` or ``.docx``)."""
    return file_suffix_lower(name_or_path) in WORD_SUFFIXES


def is_legacy_doc_source(name_or_path: str) -> bool:
    """Return True if the filename has a legacy binary ``.doc`` extension."""
    return file_suffix_lower(name_or_path) == ".doc"


def is_ppt_source(name_or_path: str) -> bool:
    """Return True if the filename has a PowerPoint extension (``.ppt`` or ``.pptx``)."""
    return file_suffix_lower(name_or_path) in PPT_SUFFIXES


def is_slide_source(name_or_path: str) -> bool:
    """Return True if the filename routes to the slides pipeline (PDF/PPT/PPTX)."""
    return file_suffix_lower(name_or_path) in SLIDE_SUFFIXES


def is_supported_source(name_or_path: str) -> bool:
    """Return True if the filename is a supported non-lock report file."""
    return (
        not is_office_lock_file(name_or_path)
        and file_suffix_lower(name_or_path) in SOURCE_SUFFIXES
    )


def _infer_word_report_type(modes: Sequence[str]) -> str:
    if "weekly" in modes:
        return "周报"
    if "body" in modes:
        return "深度"
    return "点评"


def _validate_mode_combination(deduped: tuple[str, ...]) -> bool:
    if not deduped:
        raise ValueError("请选择有效转换模式。")
    if deduped in ((AUTO_MODE,), (SLIDES_MODE,)):
        return True
    if any(mode not in WORD_MODES for mode in deduped):
        raise ValueError("请选择有效转换模式。")
    if "body" in deduped and "weekly" in deduped:
        raise ValueError("深度正文与周报不能同时选择。")
    return False


def _resolve_title_types(
    deduped: tuple[str, ...],
    *,
    flexible: bool,
    report_type: str | None,
    title_type: str | None,
) -> tuple[str, str]:
    default_type = AUTO_TYPE if flexible else _infer_word_report_type(deduped)
    resolved_report = default_type if report_type is None else report_type
    resolved_title = resolved_report if title_type is None else title_type
    if resolved_report not in TITLE_TYPES or resolved_title not in TITLE_TYPES:
        raise ValueError("请选择自动、点评、深度或周报标题样式。")
    if resolved_title == AUTO_TYPE and not flexible:
        resolved_title = _infer_word_report_type(deduped)
    return (resolved_report, resolved_title)


def validate_modes(
    modes: Sequence[str],
    *,
    report_type: str | None = None,
    title_type: str | None = None,
) -> ValidatedModes:
    """Validate conversion modes, enforce body/weekly mutual exclusion, and resolve title type.

    Raises ``ValueError`` with user-facing messages on invalid combinations.
    """
    deduped = tuple(dict.fromkeys(modes))
    flexible = _validate_mode_combination(deduped)
    resolved_report, resolved_title = _resolve_title_types(
        deduped,
        flexible=flexible,
        report_type=report_type,
        title_type=title_type,
    )
    return ValidatedModes(
        modes=deduped,
        report_type=resolved_report,
        title_type=resolved_title,
    )


def _validate_word_without_office(
    basename: str,
    modes: tuple[str, ...],
    *,
    forecast_tables: bool,
    include_toc: bool,
) -> None:
    if is_legacy_doc_source(basename):
        raise ValueError(
            f"未检测到 Microsoft Word 桌面版，无法转换 .doc 文件：{basename}"
        )
    if any(mode in ("body", "weekly") for mode in modes):
        raise ValueError(
            f"未检测到 Microsoft Word 桌面版，无法转换正文或周报：{basename}"
        )
    if forecast_tables:
        raise ValueError(
            f"未检测到 Microsoft Word 桌面版，无法输出文末盈利预测三表：{basename}"
        )
    if include_toc and modes == ("summary",):
        raise ValueError(
            f"未检测到 Microsoft Word 桌面版，无法生成内容目录：{basename}"
        )


def _validate_single_input(
    item: InputFileSpec,
    modes: tuple[str, ...],
    *,
    caps: PlatformCapabilities,
    forecast_tables: bool,
    include_toc: bool,
) -> None:
    basename = file_basename(item.name)
    if not is_supported_source(basename):
        raise ValueError("仅支持 .doc / .docx / .pdf / .ppt / .pptx 文件。")
    if item.size_bytes < 0:
        raise ValueError(f"文件大小无效：{basename}")
    if item.size_bytes > MAX_FILE_BYTES:
        raise ValueError(f"单个文件不能超过 100 MB：{basename}")
    if modes == (SLIDES_MODE,) and not is_slide_source(basename):
        raise ValueError(f"PPT 模式只处理 PDF / PPT 文件：{basename}")
    if is_word_source(basename) and not caps.word_installed:
        _validate_word_without_office(
            basename,
            modes,
            forecast_tables=forecast_tables,
            include_toc=include_toc,
        )
    if is_ppt_source(basename) and not caps.powerpoint_supported:
        raise ValueError(f"当前环境未检测到 Microsoft PowerPoint，无法转换：{basename}")


def validate_batch_inputs(
    inputs: Sequence[InputFileSpec],
    modes: Sequence[str],
    *,
    capabilities: PlatformCapabilities | None = None,
    forecast_tables: bool = False,
    include_toc: bool = False,
) -> None:
    """Validate batch count (1..30), file sizes (<= 100 MB), mode compatibility, and capabilities.

    Raises ``ValueError`` on the first failing constraint.
    """
    caps = capabilities or PlatformCapabilities()
    deduped = tuple(dict.fromkeys(modes))
    if not 1 <= len(inputs) <= MAX_BATCH_FILES:
        raise ValueError("每批请选择 1 至 30 个 Word、PDF 或 PPT 文件。")
    for item in inputs:
        _validate_single_input(
            item,
            deduped,
            caps=caps,
            forecast_tables=forecast_tables,
            include_toc=include_toc,
        )


def resolve_item_worker_modes(
    file_name: str,
    job_modes: Sequence[str],
) -> tuple[str, ...]:
    """Route PDF/PPT/PPTX items to ``('slides',)`` and Word items to the job's modes."""
    if is_slide_source(file_name):
        return (SLIDES_MODE,)
    return tuple(job_modes)
