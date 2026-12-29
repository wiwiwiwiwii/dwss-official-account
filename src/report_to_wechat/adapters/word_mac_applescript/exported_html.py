"""Word for Mac filtered HTML encoding and omitted floating text boxes."""

from __future__ import annotations

import codecs
import contextlib
import re
import shutil
import urllib.parse
import zipfile
from dataclasses import dataclass
from html.parser import HTMLParser
from pathlib import Path
from xml.etree import ElementTree as ET

from report_to_wechat.adapters import ooxml
from report_to_wechat.app.ports import ConversionError, LogCallback

_COMPANION_SUFFIXES = (".fld", "_files", ".files")

_CHARSET_RE = re.compile(rb"charset\s*=\s*['\"]?([a-zA-Z0-9._-]+)", re.IGNORECASE)
_Z_INDEX = re.compile(r"(?:^|;)\s*z-index\s*:\s*(\d+)\s*(?:;|$)", re.IGNORECASE)
_POSITION = re.compile(
    r"(?:^|;)\s*position\s*:\s*(absolute|relative)\s*(?:;|$)", re.IGNORECASE
)
_ANCHOR = (
    "{http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing}anchor"
)


def decode_exported_html(raw: bytes) -> tuple[str, str]:
    """Return Word HTML text and the encoding for writing a cleaned copy."""
    for bom, enc in (
        (codecs.BOM_UTF8, "utf-8-sig"),
        (codecs.BOM_UTF16_LE, "utf-16-le"),
        (codecs.BOM_UTF16_BE, "utf-16-be"),
    ):
        if raw.startswith(bom):
            return raw.decode(enc, errors="replace"), enc
    match = _CHARSET_RE.search(raw[:4096])
    detected = (match.group(1).decode("ascii", errors="ignore"),) if match else ()
    for enc in (*detected, "utf-8", "gb18030"):
        with contextlib.suppress(LookupError, UnicodeDecodeError):
            return raw.decode(enc), enc
    return raw.decode("latin-1"), "latin-1"


@dataclass(frozen=True, slots=True)
class _Span:
    start: int
    content: int
    height: str | None
    floating: bool


class _PlaceholderParser(HTMLParser):
    def __init__(self, html: str, missing: set[str]) -> None:
        super().__init__()
        self._html = html
        self._missing = missing
        self._lines = [0] + [m.end() for m in re.finditer("\n", html)]
        self._spans: list[_Span] = []
        self.cuts: list[tuple[int, int]] = []
        self.heights: list[str | None] = []

    def _offset(self) -> int:
        line, column = self.getpos()
        return self._lines[line - 1] + column

    def _height(self, style: str) -> str | None:
        match = _Z_INDEX.search(style)
        if match:
            return match[1]
        return self._spans[-1].height if self._spans else None

    def _is_floating(self, style: str, height: str | None) -> bool:
        if self._spans and self._spans[-1].floating:
            return True
        position = _POSITION.search(style)
        return position is not None and (
            position[1].lower() == "absolute" or height is not None
        )

    def handle_starttag(self, tag: str, attrs: list[tuple[str, str | None]]) -> None:
        if tag not in ("span", "img", "v:imagedata"):
            return
        start = self._offset()
        end = start + len(self.get_starttag_text() or "")
        style = dict(attrs).get("style") or ""
        height = self._height(style)
        floating = self._is_floating(style, height)
        if tag == "span":
            self._spans.append(_Span(start, end, height, floating))
        elif floating and any(k == "src" and v in self._missing for k, v in attrs):
            self.cuts.append((start, end))
            self.heights.append(height)

    def handle_endtag(self, tag: str) -> None:
        if tag != "span" or not self._spans:
            super().handle_endtag(tag)
            return
        span = self._spans.pop()
        if not self.cuts:
            return
        start, end = self.cuts[-1]
        if start < span.content or self._html[span.content : start].strip():
            return
        close = self._offset()
        if not self._html[end:close].strip():
            self.cuts[-1] = (span.start, self._html.index(">", close) + 1)


def remove_placeholder_images(
    html: str, missing: set[str]
) -> tuple[str, tuple[str | None, ...]]:
    """Remove floating placeholders only, recording one optional z-index per image."""
    parser = _PlaceholderParser(html, missing)
    parser.feed(html)
    pieces: list[str] = []
    previous = 0
    for start, end in parser.cuts:
        pieces.append(html[previous:start])
        previous = end
    pieces.append(html[previous:])
    return "".join(pieces), tuple(parser.heights)


def _anchor_labels(source: Path, heights: tuple[str | None, ...]) -> dict[str, str]:
    with ooxml.open_bounded_zip(source) as archive:
        data = ooxml.read_bounded_member(archive, "word/document.xml")
    if data is None:
        return {}
    labels: dict[str, str] = {}
    w = f"{{{ooxml.WORD_NS}}}"
    for anchor in ET.fromstring(data).iter(_ANCHOR):
        height = anchor.get("relativeHeight", "")
        if height not in heights:
            continue
        if height in labels:
            labels[height] = ""
            continue
        runs = anchor.iterfind(f".//{w}txbxContent//{w}t")
        labels[height] = "".join(run.text or "" for run in runs).strip()
    return labels


def warn_skipped_labels(
    source: Path, heights: tuple[str | None, ...], log: LogCallback
) -> None:
    """Report unique labels and count all removed images without a usable label."""
    labels: dict[str, str] = {}
    if any(heights) and source.suffix.lower() == ".docx":
        try:
            labels = _anchor_labels(source, heights)
        except (ooxml.ZipGuardError, zipfile.BadZipFile, ET.ParseError, OSError) as exc:
            log(f"[warn] 无法读取 Word 浮动标注：{exc}")
    matched = [labels[h] for h in heights if h is not None and labels.get(h)]
    if matched:
        text = "、".join(dict.fromkeys(matched))
        log(f"[warn] Word for Mac 未将以下浮动标注转为图片：{text}")
    unmatched = len(heights) - len(matched)
    if unmatched:
        log(
            f"[warn] Word for Mac 导出时有 {unmatched} 个浮动图形未能转图"
            "（已跳过 missing.gif 占位），请对照原文检查图表"
        )


class _HtmlLocalRefParser(HTMLParser):
    def __init__(self) -> None:
        super().__init__(convert_charrefs=True)
        self.raw_srcs: list[str] = []

    def handle_starttag(self, tag: str, attrs: list[tuple[str, str | None]]) -> None:
        if tag.lower() in ("img", "v:imagedata"):
            self.raw_srcs.extend(v for k, v in attrs if k.lower() == "src" and v)


def _reject_unsafe_rel(raw: str, unquoted: str) -> Path:
    if unquoted.startswith("/") or re.match(r"^[A-Za-z]:", unquoted):
        raise ConversionError(f"导出的网页包含越界本地资源路径：{raw}")
    parts = [p for p in unquoted.split("/") if p not in ("", ".")]
    if not parts or ".." in parts:
        raise ConversionError(f"导出的网页包含不安全相对路径：{raw}")
    return Path(*parts)


def _normalize_local_rel(raw: str) -> Path | None:
    cleaned = raw.strip()
    parsed = urllib.parse.urlsplit(cleaned)
    if not cleaned or parsed.scheme or parsed.netloc:
        return None
    unquoted = urllib.parse.unquote(parsed.path).replace("\\", "/")
    return _reject_unsafe_rel(cleaned, unquoted)


def _assert_safe_sandbox_file(
    root: Path, resolved_root: Path, rel: Path
) -> Path | None:
    cur = root
    for part in rel.parts:
        cur = cur / part
        if cur.is_symlink():
            raise ConversionError(f"导出目录包含不安全符号链接：{part}")
    resolved = cur.resolve()
    if not resolved.is_relative_to(resolved_root) or resolved == resolved_root:
        raise ConversionError(f"导出资源路径超出沙盒目录：{rel.as_posix()}")
    if rel.as_posix().lower() == "missing.gif" and not cur.exists():
        return None
    if not cur.is_file():
        raise ConversionError(f"导出网页引用的本地图片缺失：{rel.as_posix()}")
    return cur


def _verified_local_assets(
    html: str, src_dir: Path, resolved_src: Path
) -> tuple[dict[Path, Path], set[str]]:
    parser = _HtmlLocalRefParser()
    parser.feed(html)
    assets: dict[Path, Path] = {}
    missing: set[str] = set()
    for raw in parser.raw_srcs:
        rel = _normalize_local_rel(raw)
        if rel is None or rel in assets:
            continue
        path = _assert_safe_sandbox_file(src_dir, resolved_src, rel)
        if path is None:
            missing.add(raw)
        else:
            assets[rel] = path
    return assets, missing


def _collect_companion_rels(
    src_dir: Path, resolved_root: Path, stem: str
) -> list[Path]:
    found: list[Path] = []
    for suffix in _COMPANION_SUFFIXES:
        comp = src_dir / f"{stem}{suffix}"
        if comp.is_symlink():
            raise ConversionError(f"导出附件目录是不安全符号链接：{comp.name}")
        if not comp.is_dir():
            continue
        stack = [comp]
        while stack:
            for entry in stack.pop().iterdir():
                if entry.is_symlink() or not entry.resolve().is_relative_to(
                    resolved_root
                ):
                    raise ConversionError(f"导出附件包含不安全路径：{entry.name}")
                if entry.is_dir():
                    stack.append(entry)
                elif entry.is_file():
                    found.append(entry.relative_to(src_dir))
    return found


def _validate_html_src(src_html: Path) -> tuple[Path, Path]:
    src_dir = src_html.parent
    if (
        src_dir.is_symlink()
        or src_html.is_symlink()
        or not src_html.is_file()
        or src_html.stat().st_size == 0
    ):
        raise ConversionError("Word 未能导出有效的筛选网页文件。")
    return src_dir, src_dir.resolve()


def _prepare_html_dst(dst_html: Path) -> tuple[Path, Path]:
    dst_dir = dst_html.parent
    dst_dir.mkdir(parents=True, exist_ok=True)
    if dst_dir.is_symlink() or dst_html.is_symlink():
        raise ConversionError("目标输出路径包含不安全符号链接。")
    for suffix in _COMPANION_SUFFIXES:
        old_comp = dst_dir / f"{dst_html.stem}{suffix}"
        if old_comp.is_symlink():
            raise ConversionError(f"目标附件目录是不安全符号链接：{old_comp.name}")
        if old_comp.exists():
            shutil.rmtree(old_comp)
    return dst_dir, dst_dir.resolve()


def _copy_verified_asset(
    src_file: Path, dst_dir: Path, resolved_dst: Path, rel: Path
) -> None:
    cur_dst = dst_dir
    for part in rel.parts[:-1]:
        cur_dst = cur_dst / part
        if cur_dst.is_symlink():
            raise ConversionError(f"目标路径包含不安全符号链接：{part}")
        cur_dst.mkdir(exist_ok=True)
    dst_file = cur_dst / rel.parts[-1]
    if dst_file.is_symlink() or not dst_file.resolve().is_relative_to(resolved_dst):
        raise ConversionError(f"目标资源路径不安全：{rel.as_posix()}")
    shutil.copyfile(src_file, dst_file)


def copy_html_and_companions(src_html: Path, dst_html: Path) -> tuple[str | None, ...]:
    """Copy verified assets and return one optional z-index per removed floating image."""
    src_dir, resolved_src = _validate_html_src(src_html)
    html, encoding = decode_exported_html(src_html.read_bytes())
    referenced, missing = _verified_local_assets(html, src_dir, resolved_src)
    to_copy = referenced.copy()
    for rel in _collect_companion_rels(src_dir, resolved_src, src_html.stem):
        to_copy.setdefault(rel, src_dir / rel)
    dst_dir, resolved_dst = _prepare_html_dst(dst_html)
    shutil.copyfile(src_html, dst_html)
    heights: tuple[str | None, ...] = ()
    if missing:
        cleaned, heights = remove_placeholder_images(html, missing)
        dst_html.write_bytes(cleaned.encode(encoding))
    for rel, src_file in to_copy.items():
        _copy_verified_asset(src_file, dst_dir, resolved_dst, rel)
    for rel in referenced:
        dst_file = dst_dir / rel
        if dst_file.is_symlink() or not dst_file.is_file():
            raise ConversionError(f"导出图片复制校验失败：{rel.as_posix()}")
    return heights
