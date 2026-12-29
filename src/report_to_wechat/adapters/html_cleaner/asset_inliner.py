"""Image asset path resolution, data-URI inlining, caching, and file copy helpers."""

from __future__ import annotations

import base64
import binascii
import hashlib
import io
import re
import shutil
from pathlib import Path
from urllib.parse import unquote, urlparse

from PIL import Image

from report_to_wechat.adapters.html_cleaner.models import (
    CleanerContext,
    read_bytes_retrying,
)
from report_to_wechat.adapters.image_render import flatten_transparent_png

_DRIVE_PREFIX_RE = re.compile(r"^/[A-Za-z]:")
_WIN_DRIVE_ABS_RE = re.compile(r"^[A-Za-z]:[\\/]")
_UNSAFE_NAME_RE = re.compile(r"[^A-Za-z0-9._-]+")
_PILLOW_FORMAT_MIME: dict[str, str] = {
    "PNG": "image/png",
    "JPEG": "image/jpeg",
    "GIF": "image/gif",
    "WEBP": "image/webp",
    "BMP": "image/bmp",
    "TIFF": "image/tiff",
}
_PILLOW_FORMAT_EXT: dict[str, str] = {
    "PNG": ".png",
    "JPEG": ".jpg",
    "GIF": ".gif",
    "WEBP": ".webp",
    "BMP": ".bmp",
    "TIFF": ".tiff",
}


def _is_network_or_unsafe_ref(raw: str) -> bool:
    for candidate in (raw, unquote(raw)):
        if candidate.startswith(("\\\\", "//")):
            return True
    parsed = urlparse(raw)
    scheme = parsed.scheme.lower()
    if scheme == "file":
        if parsed.netloc and parsed.netloc.lower() != "localhost":
            return True
        unquoted_path = unquote(parsed.path)
        return unquoted_path.startswith(("//", "\\\\", "/\\"))
    if scheme in {"", "http", "https"}:
        return False
    return _WIN_DRIVE_ABS_RE.match(raw) is None


def _parse_file_uri(src: str) -> Path | None:
    if _is_network_or_unsafe_ref(src):
        return None
    parsed = urlparse(src)
    raw_path = unquote(parsed.path)
    if raw_path.startswith("/") and _DRIVE_PREFIX_RE.match(raw_path):
        raw_path = raw_path[1:]
    if not raw_path or raw_path.startswith(("\\\\", "//")):
        return None
    return Path(raw_path)


def _allowed_roots(ctx: CleanerContext) -> tuple[Path, ...]:
    roots: list[Path] = []
    if ctx.current_html_path is not None:
        roots.append(ctx.current_html_path.parent.resolve())
    if ctx.generated_dir is not None:
        roots.append(ctx.generated_dir.resolve())
    return tuple(roots)


def _is_allowed_local_path(ctx: CleanerContext, canonical: Path) -> bool:
    if canonical in ctx.opaque_generated_paths:
        return True
    return any(canonical.is_relative_to(root) for root in _allowed_roots(ctx))


def _resolve_relative_candidate(ctx: CleanerContext, cleaned: str) -> Path | None:
    if _WIN_DRIVE_ABS_RE.match(cleaned) or Path(cleaned).is_absolute():
        return Path(cleaned)
    if ctx.current_html_path is None:
        return None
    base = ctx.current_html_path.parent
    direct = base / cleaned
    if direct.exists():
        return direct
    if "%" in cleaned:
        unquoted = unquote(cleaned)
        if not unquoted.startswith(("\\\\", "//")):
            return base / unquoted
    return direct


def _resolve_disk_path(ctx: CleanerContext, src: str) -> Path | None:
    cleaned = src.split("#", 1)[0].split("?", 1)[0].strip()
    if not cleaned or _is_network_or_unsafe_ref(cleaned):
        return None
    parsed = urlparse(cleaned)
    scheme = parsed.scheme.lower()
    if scheme in {"http", "https"}:
        return None
    candidate = (
        _parse_file_uri(cleaned)
        if scheme == "file"
        else _resolve_relative_candidate(ctx, cleaned)
    )
    if candidate is None:
        return None
    try:
        canonical = candidate.resolve()
    except OSError:
        return None
    return canonical if _is_allowed_local_path(ctx, canonical) else None


def _verify_image_bytes(data: bytes) -> tuple[str, str] | None:
    if not data:
        return None
    try:
        with Image.open(io.BytesIO(data)) as img:
            fmt = (img.format or "").upper()
            img.verify()
    except (OSError, ValueError, SyntaxError, Image.DecompressionBombError):
        return None
    mime = _PILLOW_FORMAT_MIME.get(fmt)
    ext = _PILLOW_FORMAT_EXT.get(fmt)
    if mime is None or ext is None:
        return None
    return mime, ext


def _materialize_data_uri(ctx: CleanerContext, src: str) -> str | None:
    if not ctx.generated_dir:
        return None
    try:
        _header, b64 = src.split(",", 1)
        data = base64.b64decode(b64)
    except (ValueError, binascii.Error):
        return None
    verified = _verify_image_bytes(data)
    if verified is None:
        return None
    _mime, ext = verified
    key = hashlib.md5(data, usedforsecurity=False).hexdigest()
    cached = ctx.img_data_cache.get(key)
    if cached is not None:
        return cached
    ctx.img_tmp_counter += 1
    out_path = ctx.generated_dir / f"cellimg_{ctx.img_tmp_counter}{ext}"
    out_path.write_bytes(data)
    ctx.img_data_cache[key] = str(out_path)
    return str(out_path)


def resolve_local_image(ctx: CleanerContext, src: str) -> str | None:
    """Resolve a table-cell image `src` to a validated local image path for Pillow."""
    cleaned = (src or "").strip()
    if not cleaned:
        return None
    if cleaned.startswith("data:"):
        return _materialize_data_uri(ctx, cleaned)
    abs_path = _resolve_disk_path(ctx, cleaned)
    if abs_path is None or not abs_path.is_file():
        return None
    try:
        data = read_bytes_retrying(abs_path)
    except OSError:
        return None
    return str(abs_path) if _verify_image_bytes(data) is not None else None


def _inline_file_to_data_uri(ctx: CleanerContext, abs_path: Path) -> str | None:
    cached = ctx.inline_asset_cache.get(abs_path)
    if cached is not None:
        return cached
    data = read_bytes_retrying(abs_path)
    verified = _verify_image_bytes(data)
    if verified is None:
        return None
    mime_type, _ = verified
    if mime_type == "image/png" and abs_path not in ctx.opaque_generated_paths:
        data = flatten_transparent_png(data)
    encoded = base64.b64encode(data).decode("ascii")
    uri = f"data:{mime_type};base64,{encoded}"
    ctx.inline_asset_cache[abs_path] = uri
    return uri


def _allocate_relative_asset_path(ctx: CleanerContext, abs_path: Path) -> str | None:
    existing = ctx.asset_map.get(abs_path)
    if existing is not None:
        return existing
    if _verify_image_bytes(read_bytes_retrying(abs_path)) is None:
        return None
    suffix = abs_path.suffix.lower() or ".bin"
    base_name = _UNSAFE_NAME_RE.sub("_", abs_path.stem).strip("._-") or "asset"
    candidate = base_name + suffix
    if candidate in ctx.used_asset_names:
        ctx.used_asset_names[candidate] += 1
        candidate = f"{base_name}_{ctx.used_asset_names[candidate]}{suffix}"
    else:
        ctx.used_asset_names[candidate] = 1
    rel_path = f"{ctx.asset_subdir_name}/{candidate}"
    ctx.asset_map[abs_path] = rel_path
    return rel_path


def resolve_asset(
    ctx: CleanerContext,
    src: str,
    *,
    inline: bool = False,
) -> str:
    """Resolve an HTML image `src` to either a `data:` URI or an output asset path."""
    cleaned = (src or "").strip()
    if not cleaned:
        return ""
    if cleaned.startswith("data:"):
        return cleaned
    parsed = urlparse(cleaned)
    if parsed.scheme.lower() in {"http", "https"}:
        return cleaned
    abs_path = _resolve_disk_path(ctx, cleaned)
    if abs_path is None or not abs_path.is_file():
        return ""
    resolved = (
        _inline_file_to_data_uri(ctx, abs_path)
        if inline
        else _allocate_relative_asset_path(ctx, abs_path)
    )
    return resolved or ""


def register_asset(
    ctx: CleanerContext,
    src: str,
    *,
    inline: bool = False,
) -> str:
    """Record resolved images as used and report unresolved references."""
    cleaned = (src or "").strip()
    resolved = resolve_asset(ctx, cleaned, inline=inline)
    if not cleaned:
        ctx.note_render_problem(f"图片地址为空或无法解析：{cleaned[:120]!r}")
    elif not resolved:
        ctx.note_render_problem(f"图片未能内嵌，源文件不可读：{cleaned[:120]!r}")
    elif inline and not resolved.startswith(("data:", "http://", "https://")):
        ctx.note_render_problem(f"图片未能内嵌，源文件不可读：{resolved[:120]!r}")
    else:
        ctx.note_visited_image(cleaned)
    return resolved


def copy_used_assets(asset_map: dict[Path, str], out_dir: Path) -> None:
    """Copy external relative image assets into `out_dir` (for optional docx output)."""
    for src_path, rel_path in asset_map.items():
        dst_path = out_dir / Path(rel_path)
        dst_path.parent.mkdir(parents=True, exist_ok=True)
        shutil.copy2(src_path, dst_path)
