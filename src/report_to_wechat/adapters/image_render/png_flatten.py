"""Single authoritative transparent-image flattening for WeChat dark-mode safety."""

from __future__ import annotations

from io import BytesIO

from PIL import Image

WHITE_RGB: tuple[int, int, int] = (255, 255, 255)
_ALPHA_MODES = frozenset(("RGBA", "LA", "PA"))
_INFO_TRANSPARENCY_MODES = frozenset(("P", "RGB", "L"))


def has_transparency(image: Image.Image) -> bool:
    """Return True when `image` has an alpha channel or transparency metadata."""
    if image.mode in _ALPHA_MODES:
        return True
    return image.mode in _INFO_TRANSPARENCY_MODES and "transparency" in image.info


def flatten_pil_image(
    image: Image.Image,
    *,
    background: tuple[int, int, int] = WHITE_RGB,
) -> Image.Image:
    """Flatten a Pillow image onto an opaque RGB background.

    Opus 5.6 A-8 rule: RGB images pass through without conversion ONLY when
    `"transparency" not in image.info`.
    """
    if image.mode == "RGB" and "transparency" not in image.info:
        image.load()
        return image
    if not has_transparency(image):
        return image.convert("RGB")
    rgba = image.convert("RGBA")
    canvas = Image.new("RGB", rgba.size, background)
    canvas.paste(rgba, mask=rgba.getchannel("A"))
    return canvas


def flatten_transparent_png(
    data: bytes,
    *,
    background: tuple[int, int, int] = WHITE_RGB,
) -> bytes:
    """Composite transparent PNG bytes onto `background`; return opaque/unreadable bytes unchanged.

    Preserves `icc_profile` when re-encoding. Opaque alpha channels (min alpha == 255)
    return the original bytes without re-compression.
    """
    try:
        with Image.open(BytesIO(data)) as image:
            if not has_transparency(image):
                return data
            rgba = image.convert("RGBA")
            icc_profile = image.info.get("icc_profile")
        extrema = rgba.getchannel("A").getextrema()
        if extrema[0] == 255:
            return data
        flat = Image.new("RGB", rgba.size, background)
        flat.paste(rgba, mask=rgba.getchannel("A"))
        out = BytesIO()
        if isinstance(icc_profile, bytes) and icc_profile:
            flat.save(out, "PNG", icc_profile=icc_profile)
        else:
            flat.save(out, "PNG")
        return out.getvalue()
    except (OSError, ValueError, SyntaxError):
        return data
