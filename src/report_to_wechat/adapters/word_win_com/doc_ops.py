"""High-level Word COM document operations backing `WinComWordHost`."""

from __future__ import annotations

import contextlib
import re
import shutil
import zipfile
from collections.abc import Callable, Iterable, Sequence
from dataclasses import dataclass
from pathlib import Path
from xml.etree import ElementTree as ET

from report_to_wechat.adapters.word_win_com.protocols import (
    TITLE_TAGS,
    WD_ACTIVE_END_ADJUSTED_PAGE,
    WD_ACTIVE_END_PAGE_NUMBER,
    WD_COLLAPSE_END,
    WD_DO_NOT_SAVE_CHANGES,
    WD_FORMAT_XML_DOCUMENT,
    WD_GO_TO_ABSOLUTE,
    WD_GO_TO_PAGE,
    ComDocument,
)
from report_to_wechat.adapters.word_win_com.session import (
    WordSession,
    close_document,
)
from report_to_wechat.app.ports import (
    CommentVerificationError,
    ConversionError,
    DocKindClassifier,
    FailedBlockLocator,
    LogCallback,
)

_PAGE1_BOOKMARK = "_r2wx_page1"
_WORD_NAMESPACES = frozenset(
    (
        "http://schemas.openxmlformats.org/wordprocessingml/2006/main",
        "http://purl.oclc.org/ooxml/wordprocessingml/main",
    )
)


def _noop_log(_message: str) -> None:
    return None


def detect_doc_kind_with_probe(
    session: WordSession,
    source: Path,
    probe: Path,
    helpers: tuple[
        Sequence[str],
        Callable[[Path], tuple[str, str] | None],
        DocKindClassifier,
    ],
    *,
    on_log: LogCallback = _noop_log,
) -> tuple[tuple[str, str], Path | None]:
    """Detect `.doc` kind via temp `.docx` export (kept for A-5 reuse), with COM fallback."""
    style_names, probe_detector, classify_fn = helpers
    try:
        session.export_docx(source, probe)
        detected = probe_detector(probe)
    except CommentVerificationError:
        raise
    except Exception as exc:  # noqa: BLE001 - fallback to direct COM detection
        on_log(
            f"  [detect] .doc 另存为 .docx 失败，改用 Word 直接读取："
            f"{type(exc).__name__}: {exc}"
        )
        return (
            detect_doc_kind_via_com(
                session, source, style_names, classify_fn, on_log=on_log
            ),
            None,
        )
    if detected is None:
        return (
            detect_doc_kind_via_com(
                session, source, style_names, classify_fn, on_log=on_log
            ),
            None,
        )
    if detected[0] == "comment":
        detected = recheck_doc_table_headings(
            session, source, style_names, detected, on_log=on_log
        )
    return detected, probe


def detect_doc_kind_via_com(
    session: WordSession,
    source: Path,
    style_names: Sequence[str],
    classify_fn: DocKindClassifier,
    *,
    on_log: LogCallback = _noop_log,
) -> tuple[str, str]:
    """Fallback `.doc` classification via Word COM headers, title controls, and Find."""
    doc = session.open_document(source)
    try:
        headers, headers_failed = com_header_texts(doc)
        titles = com_title_texts(doc)
        found = com_has_body_headings(doc, style_names)
        if headers_failed and not "".join(titles).strip() and not found:
            raise ConversionError(
                "自动识别 .doc 报告类型失败，请手动选择报告类型后重试。"
            )
        return classify_fn(headers, titles, has_body_headings=found)
    finally:
        close_document(doc, on_log=on_log)


def recheck_doc_table_headings(
    session: WordSession,
    source: Path,
    style_names: Sequence[str],
    current: tuple[str, str],
    *,
    on_log: LogCallback = _noop_log,
) -> tuple[str, str]:
    """Check legacy `.doc` tables for body heading styles via COM Find."""
    try:
        doc = session.open_document(source)
    except CommentVerificationError:
        raise
    except Exception as exc:  # noqa: BLE001 - keep existing .docx probe detection
        on_log(
            f"  [detect] Word 打开 .doc 复核正文标题失败，沿用 .docx 判定："
            f"{type(exc).__name__}: {exc}"
        )
        return current
    try:
        return (
            ("depth", current[1])
            if com_has_body_headings(doc, style_names)
            else current
        )
    finally:
        close_document(doc, on_log=on_log)


def _remove_export_leftovers(folder: Path, before: set[str]) -> bool:
    clean = True
    for path in folder.iterdir():
        if path.name in before:
            continue
        try:
            if path.is_dir():
                shutil.rmtree(path)
            else:
                path.unlink()
        except OSError:
            clean = False
    return clean


def _close_matching_documents(session: WordSession, paths: Iterable[Path]) -> bool:
    targets = {Path(path).resolve() for path in paths}
    if session.word is None:
        return False

    def still_open() -> list[ComDocument]:
        assert session.word is not None  # noqa: S101 - guarded above
        documents = session.word.Documents
        matched: list[ComDocument] = []
        for index in range(int(documents.Count), 0, -1):
            doc = documents(index)
            if Path(str(doc.FullName)).resolve() in targets:
                matched.append(doc)
        return matched

    try:
        for document in still_open():
            document.Close(SaveChanges=WD_DO_NOT_SAVE_CHANGES)
        return not still_open()
    except Exception:  # noqa: BLE001 - unhealthy Word triggers restart
        return False


@dataclass(frozen=True, slots=True)
class BodyExportOptions:
    """Optional relink source, reusable open handle, TOC bookmarks, and logger."""

    relinked: Path | None = None
    open_doc: ComDocument | None = None
    toc_bookmarks: Sequence[str] = ()
    on_log: LogCallback = _noop_log


def resolve_bookmark_pages(
    doc: ComDocument, toc_bookmarks: Sequence[str]
) -> dict[str, int]:
    """Repaginate `doc` once and resolve positive live adjusted page numbers for `toc_bookmarks`."""
    with contextlib.suppress(Exception):
        doc.Repaginate()
    pages: dict[str, int] = {}
    for name in toc_bookmarks:
        if not name or name in pages:
            continue
        with contextlib.suppress(Exception):
            page = int(
                doc.Bookmarks(name).Range.Information(WD_ACTIVE_END_ADJUSTED_PAGE)
            )
            if page > 0:
                pages[name] = page
    return pages


def _validate_probe_docx(dst: Path) -> None:
    if not dst.is_file():
        raise ConversionError(f"Word 未生成预期的临时 .docx 探测文件：{dst.name}")
    try:
        with zipfile.ZipFile(dst, "r") as archive:
            doc_xml = archive.read("word/document.xml")
        root = ET.fromstring(doc_xml)
    except (OSError, zipfile.BadZipFile, KeyError, ET.ParseError) as exc:
        raise ConversionError(
            f"Word 导出的临时 .docx 探测文件损坏或缺少 word/document.xml：{exc}"
        ) from exc
    if not root.tag.startswith("{") or "}" not in root.tag:
        raise ConversionError("Word 导出的临时 .docx 探测文件缺少合法命名空间。")
    ns = root.tag[1:].split("}", 1)[0]
    if ns not in _WORD_NAMESPACES:
        raise ConversionError("Word 导出的临时 .docx 探测文件命名空间不受支持。")
    start_tag = f"{{{ns}}}bookmarkStart"
    name_attr = f"{{{ns}}}name"
    has_bookmark = any(
        node.get(name_attr) == _PAGE1_BOOKMARK for node in root.iter(start_tag)
    )
    if not has_bookmark:
        raise ConversionError(
            f"Word 导出的临时 .docx 探测文件缺少首页书签 {_PAGE1_BOOKMARK}。"
        )


def _add_page1_bookmark(doc: ComDocument) -> int:
    try:
        first = doc.GoTo(What=WD_GO_TO_PAGE, Which=WD_GO_TO_ABSOLUTE, Count=1)
        page1_range = first.Bookmarks(r"\Page").Range
        page1_count = int(page1_range.Paragraphs.Count)
        add_fn = getattr(doc.Bookmarks, "Add", None)
        if not callable(add_fn):
            raise ConversionError("Word Bookmarks.Add 不可用，无法标记首页书签。")
        add_fn(_PAGE1_BOOKMARK, page1_range)
    except ConversionError:
        raise
    except Exception as exc:  # noqa: BLE001 - COM bookmark creation boundary
        raise ConversionError(
            f"无法在 Word 临时探测文档中创建首页书签 {_PAGE1_BOOKMARK}：{exc}"
        ) from exc
    return page1_count


def export_docx_probe(
    session: WordSession,
    src: Path,
    dst: Path,
    *,
    toc_bookmarks: Sequence[str] = (),
    on_log: LogCallback = _noop_log,
) -> tuple[int, dict[str, int]]:
    """Save `src` as a validated `.docx` probe with `_r2wx_page1` bookmark and live TOC pages."""
    doc: ComDocument | None = None
    try:
        doc = session.open_document(src)
        toc_pages = resolve_bookmark_pages(doc, toc_bookmarks)
        page1_count = _add_page1_bookmark(doc)
        doc.SaveAs(str(dst), FileFormat=WD_FORMAT_XML_DOCUMENT)
    finally:
        close_document(doc, on_log=on_log)
    _validate_probe_docx(dst)
    return page1_count, toc_pages


def _recover_failed_export(
    session: WordSession,
    folder: Path,
    before: set[str],
    open_paths: Iterable[Path],
    *,
    error_message: str,
) -> None:
    healthy = _close_matching_documents(session, open_paths)
    clean = _remove_export_leftovers(folder, before)
    if not (healthy and clean):
        session.restart()
        if not _remove_export_leftovers(folder, before):
            raise ConversionError(error_message)


def _export_fresh_with_toc(
    session: WordSession,
    src: Path,
    filtered_html: Path,
    toc_bookmarks: Sequence[str],
    *,
    on_log: LogCallback,
) -> dict[str, int]:
    if not toc_bookmarks:
        session.export_filtered_html(src, filtered_html)
        return {}
    doc: ComDocument | None = None
    try:
        doc = session.open_document(src)
        toc_pages = resolve_bookmark_pages(doc, toc_bookmarks)
        session.export_filtered_html_from_doc(doc, filtered_html)
        return toc_pages
    finally:
        close_document(doc, on_log=on_log)


def export_body_html(
    session: WordSession,
    src: Path,
    filtered_html: Path,
    options: BodyExportOptions | None = None,
) -> dict[str, int]:
    """Export filtered HTML with A-5 handle reuse, single-open TOC pages, and recovery."""
    opts = options or BodyExportOptions()
    if opts.relinked is None:
        return _export_original_html(
            session,
            src,
            filtered_html,
            opts,
        )
    folder = filtered_html.parent
    before = {path.name for path in folder.iterdir()}
    try:
        return _export_fresh_with_toc(
            session,
            opts.relinked,
            filtered_html,
            opts.toc_bookmarks,
            on_log=opts.on_log,
        )
    except CommentVerificationError:
        raise
    except Exception as exc:  # noqa: BLE001 - relinked export falls back to original
        opts.on_log(
            f"  [relink] export failed, re-exporting original: "
            f"{type(exc).__name__}: {exc}"
        )
    _recover_failed_export(
        session,
        folder,
        before,
        (opts.relinked, filtered_html),
        error_message="改写副本导出失败后，残留的导出文件无法删除",
    )
    return _export_fresh_with_toc(
        session, src, filtered_html, opts.toc_bookmarks, on_log=opts.on_log
    )


def _export_reused_open_doc(
    session: WordSession,
    src: Path,
    filtered_html: Path,
    opts: BodyExportOptions,
) -> dict[str, int] | None:
    open_doc = opts.open_doc
    if open_doc is None:
        return None
    folder = filtered_html.parent
    before = {path.name for path in folder.iterdir()}
    try:
        toc_pages = (
            resolve_bookmark_pages(open_doc, opts.toc_bookmarks)
            if opts.toc_bookmarks
            else {}
        )
        session.export_filtered_html_from_doc(open_doc, filtered_html)
    except CommentVerificationError:
        close_document(open_doc, on_log=opts.on_log)
        raise
    except Exception as exc:  # noqa: BLE001 - clean up failed handle and retry fresh
        opts.on_log(
            f"  [warn] 复用句柄导出失败，改用重新打开导出：{type(exc).__name__}: {exc}"
        )
        close_document(open_doc, on_log=opts.on_log)
        _recover_failed_export(
            session,
            folder,
            before,
            (src, filtered_html),
            error_message="复用句柄导出失败后，残留的导出文件无法删除",
        )
        return None
    close_document(open_doc, on_log=opts.on_log)
    return toc_pages


def _export_original_html(
    session: WordSession,
    src: Path,
    filtered_html: Path,
    opts: BodyExportOptions,
) -> dict[str, int]:
    if opts.open_doc is not None:
        reused = _export_reused_open_doc(session, src, filtered_html, opts)
        if reused is not None:
            return reused
        return _export_fresh_with_toc(
            session, src, filtered_html, opts.toc_bookmarks, on_log=opts.on_log
        )
    folder = filtered_html.parent
    before = {path.name for path in folder.iterdir()}
    try:
        return _export_fresh_with_toc(
            session, src, filtered_html, opts.toc_bookmarks, on_log=opts.on_log
        )
    except CommentVerificationError:
        raise
    except Exception as exc:  # noqa: BLE001 - recover once on transient export failure
        opts.on_log(
            f"  [warn] Word 导出 HTML 失败，清理残留后重试一次：{type(exc).__name__}: {exc}"
        )
    _recover_failed_export(
        session,
        folder,
        before,
        (src, filtered_html),
        error_message="导出失败后，残留的导出文件无法删除",
    )
    return _export_fresh_with_toc(
        session, src, filtered_html, opts.toc_bookmarks, on_log=opts.on_log
    )


def _find_needle_pages(doc: ComDocument, needle: str) -> list[int]:
    found = doc.Content
    finder = found.Find
    finder.ClearFormatting()
    hits: list[int] = []
    while len(hits) < 3 and finder.Execute(
        FindText=needle,
        MatchCase=False,
        MatchWildcards=False,
        Forward=True,
        Wrap=0,
    ):
        page = int(found.Information(WD_ACTIVE_END_PAGE_NUMBER))
        if page not in hits:
            hits.append(page)
        found.Collapse(WD_COLLAPSE_END)
    return hits


def locate_pages(
    session: WordSession,
    src: Path,
    failed_blocks: Sequence[FailedBlockLocator],
    *,
    open_doc: ComDocument | None = None,
    on_log: LogCallback = _noop_log,
) -> dict[int, list[int]]:
    """Locate Word physical page numbers (up to 3 hits) for failed blocks."""
    pages: dict[int, list[int]] = {}
    owns_doc = open_doc is None
    doc: ComDocument | None = open_doc
    try:
        if doc is None:
            doc = session.open_document(src)
        with contextlib.suppress(Exception):
            doc.Repaginate()
        for item in failed_blocks:
            pieces = re.split(r"\s+", item.opening.replace("^", " "))
            needle = max(pieces, key=len, default="")[:20]
            if len(needle) < 4:
                continue
            hits = _find_needle_pages(doc, needle)
            if hits:
                pages[item.idx] = hits
    except Exception as exc:  # noqa: BLE001 - page lookup fail-soft
        on_log(f"  [warn] could not locate Word page numbers: {exc}")
    finally:
        if owns_doc:
            close_document(doc, on_log=on_log)
    return pages


def com_has_body_headings(doc: ComDocument, style_names: Sequence[str]) -> bool:
    """Return True if `doc` contains any paragraph styled with `style_names` (including tables)."""
    for name in style_names:
        try:
            finder = doc.Content.Find
            finder.ClearFormatting()
            finder.Text = ""
            finder.Format = True
            finder.Style = name
            if finder.Execute():
                return True
        except Exception:  # noqa: BLE001 - missing style name in doc
            continue
    return False


def com_header_texts(doc: ComDocument) -> tuple[list[str], bool]:
    """Read header texts from up to the first 3 sections; returns `(texts, sections_failed)`."""
    texts: list[str] = []
    try:
        sections = doc.Sections
        count = min(int(sections.Count), 3)
    except Exception:  # noqa: BLE001 - COM Sections unreadable
        return texts, True
    for index in range(1, count + 1):
        for which in (1, 2, 3):
            try:
                texts.append(str(sections(index).Headers(which).Range.Text))
            except Exception:  # noqa: BLE001 - skip missing header slot
                continue
    return texts, False


def com_title_texts(doc: ComDocument) -> list[str]:
    """Read title ContentControls (`Indicator_SecondTitle`, `Indicator_ReportTitle`)."""
    titles: list[str] = []
    try:
        controls = doc.ContentControls
        count = int(controls.Count)
    except Exception:  # noqa: BLE001 - COM ContentControls unreadable
        return titles
    for index in range(1, count + 1):
        try:
            control = controls(index)
            if str(control.Tag) in TITLE_TAGS:
                titles.append(str(control.Range.Text))
        except Exception:  # noqa: BLE001 - skip unreadable control
            continue
    return titles
