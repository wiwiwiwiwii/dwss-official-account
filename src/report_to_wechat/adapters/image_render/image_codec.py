"""Pure-Pillow perceptual multi-tier PNG/JPEG encoding (`cascade_v2`).

Implements ADR-007 (`cascade_v2`) alongside Opus 5.6 A-1/A-2/A-8 primitives:
- `psnr` computes RGB PSNR over flattened inputs without redundant conversions.
- `encode_jpeg` encodes optimized 4:4:4 JPEG in one pass without mutating `ImageFile.MAXBLOCK`.
- `encode_near_lossless` routes each image through Tier 0 exact palette (<= 256 colors),
  Tier 1 `FASTOCTREE` with 2x2 RGB false-contour detection, Tier 2 targeted rescue
  (`MEDIANCUT` with local accent-color protection for banding, `MAXCOVERAGE` for low PSNR),
  and Tier 3 true-color fallback (`min(PNG-24, JPEG 4:4:4)` with 1.4x PNG-24 re-optimization).
- `reoptimize_png_bytes` re-encodes PNG bytes with `optimize=True` for slides A-2.
"""

from __future__ import annotations

import functools
import io
import math
from dataclasses import dataclass
from enum import Enum
from typing import assert_never

from PIL import Image, ImageChops, ImageFile

from report_to_wechat.adapters.image_render.png_flatten import flatten_pil_image

PSNR_MIN = 38.0
BAND4_PPM_MAX = 1800.0
_ACCENT_ERR_MIN = 20
_ACCENT_SEV32_TILE = 32
_ACCENT_SEV32_RATIO_DENOM = 20
_ACCENT_PSNR_TILE = 64
_ACCENT_TILE_PSNR_MIN = 32.0
_ACCENT_TILE_MSE_LIMIT = (255.0**2) / (10.0 ** (_ACCENT_TILE_PSNR_MIN / 10.0))
_PNG24_REOPT_RATIO = 1.4

_SMOOTH_LUT = ([255, 255, 255] + [0] * 253) * 3


@dataclass(frozen=True, slots=True)
class EncodedImage:
    """Encoded image payload paired with MIME type and PNG `optimize=True` state."""

    mime: str
    data: bytes
    png_optimized: bool = False


class _Tier1Outcome(Enum):
    PASS = "pass"
    LOW_PSNR = "low_psnr"
    BANDING = "banding"


def _diff_metrics(
    left: Image.Image, right: Image.Image
) -> tuple[float, int, Image.Image]:
    diff = ImageChops.difference(left, right)
    squared_error = 0
    max_error = 0
    for index, count in enumerate(diff.histogram()):
        if count:
            value = index % 256
            squared_error += value * value * count
            if value > max_error:
                max_error = value
    if not squared_error:
        return float("inf"), 0, diff
    mse = squared_error / (left.width * left.height * 3)
    return 10.0 * math.log10(255.0**2 / mse), max_error, diff


def psnr(a: Image.Image, b: Image.Image) -> float:
    """Compute RGB peak signal-to-noise ratio in dB, flattening transparent inputs."""
    left = flatten_pil_image(a)
    right = flatten_pil_image(b)
    value, _, diff = _diff_metrics(left, right)
    diff.close()
    return value


@functools.lru_cache(maxsize=16)
def _jpeg_encoder_config(quality: int) -> tuple[object, ...]:
    probe = Image.new("RGB", (1, 1))
    probe.save(
        io.BytesIO(),
        format="JPEG",
        quality=quality,
        subsampling=0,
        optimize=True,
    )
    config = getattr(probe, "encoderconfig", ())
    return tuple(config)


def encode_jpeg(rgb: Image.Image, quality: int = 90) -> bytes:
    """Encode an RGB image as optimized 4:4:4 JPEG in a single pass.

    Computes a sufficiently large per-call buffer for `ImageFile._save` so high-entropy
    4:4:4 images never trigger libjpeg `Suspension not allowed here` retries or mutate
    `ImageFile.MAXBLOCK`.
    """
    source = flatten_pil_image(rgb)
    target = source.copy()
    target.info.clear()
    encoder_cfg = _jpeg_encoder_config(quality)
    buffer = io.BytesIO()
    if encoder_cfg:
        bufsize = max(ImageFile.MAXBLOCK, target.width * target.height * 4 + 65536)
        target.encoderconfig = encoder_cfg
        tile = ImageFile._Tile("jpeg", (0, 0, target.width, target.height), 0, "RGB")
        ImageFile._save(target, buffer, [tile], bufsize=bufsize)
        return buffer.getvalue()
    target.save(buffer, format="JPEG", quality=quality, subsampling=0, optimize=True)
    return buffer.getvalue()


def _save_png(
    image: Image.Image,
    *,
    png_optimize: bool,
    png_compress_level: int | None,
) -> bytes:
    buffer = io.BytesIO()
    if png_optimize:
        image.save(buffer, format="PNG", optimize=True)
    else:
        level = 6 if png_compress_level is None else png_compress_level
        image.save(buffer, format="PNG", optimize=False, compress_level=level)
    return buffer.getvalue()


def _normalize_rgb(rgb_image: Image.Image) -> Image.Image:
    flat = flatten_pil_image(rgb_image)
    rgb = flat.copy() if (flat is rgb_image and flat.info) else flat
    if rgb.info:
        rgb.info.clear()
    return rgb


def _snap_pure_white(rgb: Image.Image, quantized: Image.Image) -> None:
    red, green, blue = rgb.split()
    white = ImageChops.darker(ImageChops.darker(red, green), blue).point(
        [0] * 255 + [255]
    )
    if not white.getbbox():
        return
    palette = quantized.getpalette()
    if palette is None:
        return
    index = min(
        range(len(palette) // 3),
        key=lambda i: sum((255 - value) ** 2 for value in palette[i * 3 : i * 3 + 3]),
    )
    palette[index * 3 : index * 3 + 3] = [255, 255, 255]
    quantized.putpalette(palette)
    quantized.paste(index, mask=white)


def _gray_max(gray: Image.Image) -> int:
    hi = gray.getextrema()[1]
    return int(hi[1] if isinstance(hi, tuple) else hi)


def _max_channel_diff(diff: Image.Image) -> Image.Image:
    red_d, green_d, blue_d = diff.split()
    return ImageChops.lighter(ImageChops.lighter(red_d, green_d), blue_d)


def _passes_severe_32_guard(max_diff: Image.Image) -> bool:
    width, height = max_diff.size
    for y0 in range(0, height, _ACCENT_SEV32_TILE):
        y1 = min(y0 + _ACCENT_SEV32_TILE, height)
        for x0 in range(0, width, _ACCENT_SEV32_TILE):
            x1 = min(x0 + _ACCENT_SEV32_TILE, width)
            tile = max_diff.crop((x0, y0, x1, y1))
            if _gray_max(tile) < _ACCENT_ERR_MIN:
                continue
            severe_count = sum(tile.histogram()[_ACCENT_ERR_MIN:])
            if severe_count * _ACCENT_SEV32_RATIO_DENOM > (x1 - x0) * (y1 - y0):
                return False
    return True


def _tile_max_channel_sq_err(tile_diff: Image.Image) -> int:
    hist = tile_diff.histogram()
    return max(
        sum(val * val * count for val, count in enumerate(hist[offset : offset + 256]))
        for offset in (0, 256, 512)
    )


def _passes_tile_psnr_64_guard(diff: Image.Image, max_diff: Image.Image) -> bool:
    width, height = diff.size
    for y0 in range(0, height, _ACCENT_PSNR_TILE):
        y1 = min(y0 + _ACCENT_PSNR_TILE, height)
        for x0 in range(0, width, _ACCENT_PSNR_TILE):
            x1 = min(x0 + _ACCENT_PSNR_TILE, width)
            box = (x0, y0, x1, y1)
            max_e = _gray_max(max_diff.crop(box))
            if max_e * max_e <= _ACCENT_TILE_MSE_LIMIT:
                continue
            tile_area = (x1 - x0) * (y1 - y0)
            if (
                _tile_max_channel_sq_err(diff.crop(box))
                > _ACCENT_TILE_MSE_LIMIT * tile_area
            ):
                return False
    return True


def _passes_accent_guard(diff: Image.Image, max_error: int) -> bool:
    if max_error * max_error <= _ACCENT_TILE_MSE_LIMIT:
        return True
    max_diff = _max_channel_diff(diff)
    try:
        if max_error >= _ACCENT_ERR_MIN and not _passes_severe_32_guard(max_diff):
            return False
        return _passes_tile_psnr_64_guard(diff, max_diff)
    finally:
        max_diff.close()


def _axis_band4_hist(
    orig: Image.Image,
    quant: Image.Image,
    lead_box: tuple[int, int, int, int],
    lag_box: tuple[int, int, int, int],
) -> list[int]:
    og = ImageChops.difference(orig.crop(lead_box), orig.crop(lag_box))
    qg = ImageChops.difference(quant.crop(lead_box), quant.crop(lag_box))
    smooth = og.point(_SMOOTH_LUT)
    excess = ImageChops.subtract(qg, og)
    og.close()
    qg.close()
    masked = ImageChops.darker(excess, smooth)
    smooth.close()
    excess.close()
    hist = masked.histogram()
    masked.close()
    return hist


def _band4_ppm_2x2(rgb: Image.Image, q_rgb: Image.Image) -> float:
    width, height = rgb.size
    if width < 2 or height < 2:
        return 0.0
    sw = max(2, width // 2)
    sh = max(2, height // 2)
    orig = rgb.resize((sw, sh), Image.Resampling.NEAREST)
    quant = q_rgb.resize((sw, sh), Image.Resampling.NEAREST)
    try:
        hx = _axis_band4_hist(orig, quant, (1, 0, sw, sh), (0, 0, sw - 1, sh))
        hy = _axis_band4_hist(orig, quant, (0, 1, sw, sh), (0, 0, sw, sh - 1))
    finally:
        orig.close()
        quant.close()
    band4 = sum(
        sum(hx[ch * 256 + 4 : ch * 256 + 256]) + sum(hy[ch * 256 + 4 : ch * 256 + 256])
        for ch in range(3)
    )
    return band4 / (sw * sh * 6) * 1e6


def _evaluate_tier1(rgb: Image.Image, quantized: Image.Image) -> _Tier1Outcome:
    q_rgb = quantized.convert("RGB")
    try:
        psnr_val, _, diff = _diff_metrics(rgb, q_rgb)
        diff.close()
        del diff
        if psnr_val < PSNR_MIN:
            return _Tier1Outcome.LOW_PSNR
        if _band4_ppm_2x2(rgb, q_rgb) >= BAND4_PPM_MAX:
            return _Tier1Outcome.BANDING
        return _Tier1Outcome.PASS
    finally:
        q_rgb.close()


def _passes_mediancut_rescue(rgb: Image.Image, quantized: Image.Image) -> bool:
    q_rgb = quantized.convert("RGB")
    try:
        psnr_val, max_error, diff = _diff_metrics(rgb, q_rgb)
        try:
            if psnr_val < PSNR_MIN:
                return False
            if not _passes_accent_guard(diff, max_error):
                return False
        finally:
            diff.close()
        del diff
        return _band4_ppm_2x2(rgb, q_rgb) < BAND4_PPM_MAX
    finally:
        q_rgb.close()


def _try_exact_palette(rgb: Image.Image) -> Image.Image | None:
    colors = rgb.getcolors(maxcolors=256)
    if colors is None:
        return None
    exact = rgb.quantize(
        colors=max(1, len(colors)),
        method=Image.Quantize.MEDIANCUT,
        dither=Image.Dither.NONE,
    )
    return exact if math.isinf(psnr(rgb, exact)) else None


def _quantize_and_snap(rgb: Image.Image, method: Image.Quantize) -> Image.Image:
    quantized = rgb.quantize(colors=256, method=method, dither=Image.Dither.NONE)
    _snap_pure_white(rgb, quantized)
    return quantized


def _select_palette_candidate(rgb: Image.Image) -> Image.Image | None:
    exact = _try_exact_palette(rgb)
    if exact is not None:
        return exact
    fast = _quantize_and_snap(rgb, Image.Quantize.FASTOCTREE)
    outcome = _evaluate_tier1(rgb, fast)
    if outcome is _Tier1Outcome.PASS:
        return fast
    if outcome is _Tier1Outcome.BANDING:
        rescue = _quantize_and_snap(rgb, Image.Quantize.MEDIANCUT)
        return rescue if _passes_mediancut_rescue(rgb, rescue) else None
    if outcome is _Tier1Outcome.LOW_PSNR:
        rescue = _quantize_and_snap(rgb, Image.Quantize.MAXCOVERAGE)
        return rescue if _evaluate_tier1(rgb, rescue) is _Tier1Outcome.PASS else None
    assert_never(outcome)


def _encode_true_color(
    rgb: Image.Image,
    *,
    jpeg_quality: int,
    png_compress_level: int | None,
    png_optimize: bool,
) -> EncodedImage:
    jpeg_bytes = encode_jpeg(rgb, jpeg_quality)
    png_source = rgb.copy()
    png24_bytes = _save_png(
        png_source, png_optimize=png_optimize, png_compress_level=png_compress_level
    )
    already_optimized = png_optimize
    if not png_optimize and len(png24_bytes) <= int(
        len(jpeg_bytes) * _PNG24_REOPT_RATIO
    ):
        optimized = _save_png(png_source, png_optimize=True, png_compress_level=None)
        already_optimized = True
        if len(optimized) < len(png24_bytes):
            png24_bytes = optimized
    if len(png24_bytes) < len(jpeg_bytes):
        return EncodedImage("image/png", png24_bytes, png_optimized=already_optimized)
    return EncodedImage("image/jpeg", jpeg_bytes, png_optimized=False)


def encode_near_lossless_result(
    rgb_image: Image.Image,
    *,
    jpeg_quality: int = 90,
    png_compress_level: int | None = None,
    png_optimize: bool = True,
) -> EncodedImage:
    """Encode an image via `cascade_v2` and report whether PNG `optimize=True` already ran."""
    rgb = _normalize_rgb(rgb_image)
    palette_image = _select_palette_candidate(rgb)
    if palette_image is not None:
        return EncodedImage(
            "image/png",
            _save_png(
                palette_image,
                png_optimize=png_optimize,
                png_compress_level=png_compress_level,
            ),
            png_optimized=png_optimize,
        )
    return _encode_true_color(
        rgb,
        jpeg_quality=jpeg_quality,
        png_compress_level=png_compress_level,
        png_optimize=png_optimize,
    )


def encode_near_lossless(
    rgb_image: Image.Image,
    *,
    jpeg_quality: int = 90,
    png_compress_level: int | None = None,
    png_optimize: bool = True,
) -> tuple[str, bytes]:
    """Encode an image via the 4-tier `cascade_v2` perceptual PNG/JPEG cascade.

    Returns `(mime, encoded_bytes)`. Defaults to `png_optimize=True` for Word
    parity; slide pipelines pass explicit `png_compress_level=6, png_optimize=False`.
    """
    result = encode_near_lossless_result(
        rgb_image,
        jpeg_quality=jpeg_quality,
        png_compress_level=png_compress_level,
        png_optimize=png_optimize,
    )
    return result.mime, result.data


def reoptimize_png_bytes(png_bytes: bytes) -> bytes:
    """Re-encode PNG bytes with Pillow `optimize=True`; return original if not smaller."""
    with Image.open(io.BytesIO(png_bytes)) as image:
        image.load()
        buffer = io.BytesIO()
        image.save(buffer, format="PNG", optimize=True)
        optimized = buffer.getvalue()
    return optimized if len(optimized) < len(png_bytes) else png_bytes
