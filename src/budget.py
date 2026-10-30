"""按成品 HTML 的 UTF-8 字节数控制内嵌图片体积。"""
from __future__ import annotations

import base64
import io
import math
import re
from html.parser import HTMLParser

from PIL import Image, ImageChops, ImageFile


TARGET_BYTES = 9 * 2**20
LIMIT_BYTES = 10 * 2**20
PSNR_MIN = 38.0
MIN_IMAGE_BYTES = 20 * 1024
_ATTR_RE = re.compile(r'''([^\s=/<>]+)(?:\s*=\s*(?:"([^"]*)"|'([^']*)'|([^\s>]+)))?''')
_DATA_RE = re.compile(r"data:image/[^;,]+;base64,", re.IGNORECASE)


def format_size(size: int) -> str:
    return f"{size / 2**20:.1f} MB"


def psnr(a: Image.Image, b: Image.Image) -> float:
    difference = ImageChops.difference(a.convert("RGB"), b.convert("RGB"))
    squared_error = sum((index % 256) ** 2 * count
                        for index, count in enumerate(difference.histogram()))
    if not squared_error:
        return float("inf")
    mse = squared_error / (a.width * a.height * 3)
    return 10 * math.log10(255**2 / mse)


def encode_jpeg(rgb: Image.Image, quality: int) -> bytes:
    buffer = io.BytesIO()
    try:
        rgb.save(buffer, format="JPEG", quality=quality, subsampling=0, optimize=True)
    except OSError:
        # Pillow 的优化编码缓冲按像素数估计，4:4:4 高熵图可能超过这一大小。
        buffer.seek(0)
        buffer.truncate()
        ImageFile._save(rgb, buffer, [ImageFile._Tile("jpeg", (0, 0) + rgb.size, 0, "RGB")],
                        bufsize=rgb.width * rgb.height * 4 + 65536)
    return buffer.getvalue()


def encode_near_lossless(rgb_image: Image.Image, jpeg_quality: int = 90) -> tuple[bytes, str]:
    rgb = rgb_image.convert("RGB")
    rgb.info.clear()
    quantized = rgb.quantize(colors=256, method=Image.Quantize.FASTOCTREE)
    red, green, blue = rgb.split()
    white = ImageChops.darker(ImageChops.darker(red, green), blue).point([0] * 255 + [255])
    if white.getbbox():
        palette = quantized.getpalette()
        index = min(range(len(palette) // 3),
                    key=lambda i: sum((255 - value)**2 for value in palette[i * 3:i * 3 + 3]))
        palette[index * 3:index * 3 + 3] = [255, 255, 255]
        quantized.putpalette(palette)
        quantized.paste(index, mask=white)
    buffer = io.BytesIO()
    if psnr(rgb, quantized) >= PSNR_MIN:
        quantized.save(buffer, format="PNG", optimize=True)
        return buffer.getvalue(), "image/png"
    return encode_jpeg(rgb, jpeg_quality), "image/jpeg"


class _ImageSources(HTMLParser):
    def __init__(self, html: str):
        super().__init__(convert_charrefs=False)
        self.line_starts = [0] + [match.end() for match in re.finditer("\n", html)]
        self.sources: dict[str, list[tuple[int, int]]] = {}
        self.feed(html)

    def handle_starttag(self, tag, attrs):
        raw = self.get_starttag_text()
        line, column = self.getpos()
        offset = self.line_starts[line - 1] + column
        for match in _ATTR_RE.finditer(raw):
            if match.group(1).lower() != "src":
                continue
            group = next((number for number in (2, 3, 4)
                          if match.group(number) is not None), None)
            if group is None:
                continue
            uri = match.group(group)
            if _DATA_RE.match(uri):
                start, end = match.span(group)
                self.sources.setdefault(uri, []).append((offset + start, offset + end))

    handle_startendtag = handle_starttag


def _flatten(image: Image.Image) -> Image.Image:
    rgba = image.convert("RGBA")
    background = Image.new("RGB", rgba.size, "white")
    background.paste(rgba, mask=rgba.getchannel("A"))
    return background


def count_word_candidates(html: str) -> int:
    try:
        sources = _ImageSources(html).sources
    except Exception:
        return 0
    count = 0
    for uri in sources:
        try:
            data = base64.b64decode(re.sub(r"\s+", "", uri.split(",", 1)[1]), validate=True)
            count += len(data) >= MIN_IMAGE_BYTES
        except Exception:
            continue
    return count


def compress_word_html(html: str, note=print) -> str:
    original_size = len(html.encode("utf-8"))
    if original_size <= TARGET_BYTES:
        return html
    try:
        sources = _ImageSources(html).sources
    except Exception:
        return html
    replacements = {}
    total_size = original_size
    for uri in sorted(sources, key=lambda value: len(value.split(",", 1)[1]), reverse=True):
        if total_size <= TARGET_BYTES:
            break
        try:
            encoded = uri.split(",", 1)[1]
            original = base64.b64decode(re.sub(r"\s+", "", encoded), validate=True)
            if len(original) < MIN_IMAGE_BYTES:
                continue
            with Image.open(io.BytesIO(original)) as image:
                is_jpeg = image.format == "JPEG"
                rgb = _flatten(image)
            if rgb.width > 1600:
                rgb = rgb.resize((1600, max(1, round(rgb.height * 1600 / rgb.width))),
                                 Image.Resampling.LANCZOS)
            if is_jpeg:
                data, mime = encode_jpeg(rgb, 82), "image/jpeg"
            else:
                data, mime = encode_near_lossless(rgb, jpeg_quality=85)
            if len(data) >= len(original):
                continue
            replacement = f"data:{mime};base64,{base64.b64encode(data).decode('ascii')}"
            saved_bytes = len(uri.encode("utf-8")) - len(replacement.encode("utf-8"))
            if saved_bytes <= 0:
                continue
            replacements[uri] = replacement
            total_size -= saved_bytes * len(sources[uri])
        except Exception:
            continue
    if replacements:
        edits = sorted((start, end, replacements[uri])
                       for uri in replacements for start, end in sources[uri])
        chunks = []
        position = 0
        for start, end, replacement in edits:
            chunks.extend((html[position:start], replacement))
            position = end
        chunks.append(html[position:])
        html = "".join(chunks)
        note(f"体积控制：成品 {format_size(original_size)} 超过 9 MB，"
             f"已重压 {len(replacements)} 张图片，成品 {format_size(len(html.encode('utf-8')))}")
    return html


def warn_if_oversize(html_bytes: int, note=print) -> None:
    if html_bytes > LIMIT_BYTES:
        note(f"[warn] 成品 {format_size(html_bytes)}，超过公众号编辑器 10 MB 上限，"
             "粘贴可能被拒；建议拆成两篇或删减图片")
