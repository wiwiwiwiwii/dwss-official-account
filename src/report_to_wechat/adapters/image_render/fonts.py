"""Cross-platform CJK font resolution and thread-local Pillow font cache."""

from __future__ import annotations

import functools
import threading
from collections.abc import Sequence
from dataclasses import dataclass
from pathlib import Path

from PIL import ImageFont

from report_to_wechat.app.ports import FontResolver, FontSpec, PlatformKind

FontObject = ImageFont.FreeTypeFont | ImageFont.ImageFont


@dataclass(frozen=True, slots=True)
class FontFace:
    """Resolved font file path paired with its TrueType Collection face index."""

    path: Path
    index: int = 0


WINDOWS_FONT_CANDIDATES: tuple[FontSpec, ...] = (
    FontSpec(
        regular=Path(r"C:\Windows\Fonts\msyh.ttc"),
        bold=Path(r"C:\Windows\Fonts\msyhbd.ttc"),
        family_name="Microsoft YaHei",
    ),
    FontSpec(
        regular=Path(r"C:\Windows\Fonts\simhei.ttf"),
        bold=Path(r"C:\Windows\Fonts\simhei.ttf"),
        family_name="SimHei",
    ),
    FontSpec(
        regular=Path(r"C:\Windows\Fonts\simsun.ttc"),
        bold=Path(r"C:\Windows\Fonts\simsun.ttc"),
        family_name="SimSun",
    ),
    FontSpec(
        regular=Path(r"C:\Windows\Fonts\Deng.ttf"),
        bold=Path(r"C:\Windows\Fonts\Dengb.ttf"),
        family_name="DengXian",
    ),
    FontSpec(
        regular=Path(r"C:\Windows\Fonts\arial.ttf"),
        bold=Path(r"C:\Windows\Fonts\arialbd.ttf"),
        family_name="Arial",
    ),
)

MACOS_FONT_CANDIDATES: tuple[FontSpec, ...] = (
    FontSpec(
        regular=Path("/System/Library/Fonts/PingFang.ttc"),
        bold=Path("/System/Library/Fonts/PingFang.ttc"),
        family_name="PingFang SC",
    ),
    FontSpec(
        regular=Path("/System/Library/Fonts/Hiragino Sans GB.ttc"),
        bold=Path("/System/Library/Fonts/Hiragino Sans GB.ttc"),
        family_name="Hiragino Sans GB",
    ),
    FontSpec(
        regular=Path("/System/Library/Fonts/STHeiti Medium.ttc"),
        bold=Path("/System/Library/Fonts/STHeiti Medium.ttc"),
        family_name="STHeiti",
    ),
    FontSpec(
        regular=Path("/System/Library/Fonts/STHeiti Light.ttc"),
        bold=Path("/System/Library/Fonts/STHeiti Medium.ttc"),
        family_name="STHeiti",
    ),
    FontSpec(
        regular=Path("/System/Library/Fonts/Supplemental/Songti.ttc"),
        bold=Path("/System/Library/Fonts/Supplemental/Songti.ttc"),
        family_name="Songti SC",
    ),
    FontSpec(
        regular=Path("/System/Library/Fonts/Supplemental/Arial Unicode.ttf"),
        bold=Path("/System/Library/Fonts/Supplemental/Arial Unicode.ttf"),
        family_name="Arial Unicode MS",
    ),
    FontSpec(
        regular=Path("/Library/Fonts/Arial Unicode.ttf"),
        bold=Path("/Library/Fonts/Arial Unicode.ttf"),
        family_name="Arial Unicode MS",
    ),
)

_KNOWN_TTC_INDICES: dict[str, tuple[int, int]] = {
    "hiragino sans gb.ttc": (0, 2),
    "songti.ttc": (6, 1),
    "stheiti medium.ttc": (1, 1),
    "stheiti light.ttc": (1, 1),
}
_FONT_TLS = threading.local()


def _pingfang_face_role(family: str | None, style: str | None) -> str | None:
    if "pingfang sc" not in (family or "").lower():
        return None
    sty = (style or "").lower()
    if "regular" in sty:
        return "regular"
    if any(word in sty for word in ("semibold", "bold", "medium")):
        return "bold"
    return None


@functools.lru_cache(maxsize=16)
def _probe_pingfang_indices(path_str: str) -> tuple[int, int]:
    regular_idx: int | None = None
    bold_idx: int | None = None
    for idx in range(16):
        try:
            family, style = ImageFont.truetype(path_str, 12, index=idx).getname()
        except OSError:
            break
        role = _pingfang_face_role(family, style)
        if role == "regular" and regular_idx is None:
            regular_idx = idx
        elif role == "bold" and bold_idx is None:
            bold_idx = idx
    reg = 0 if regular_idx is None else regular_idx
    return reg, reg if bold_idx is None else bold_idx


def _ttc_face_indices(path: Path) -> tuple[int, int]:
    name = path.name.lower()
    if name in _KNOWN_TTC_INDICES:
        return _KNOWN_TTC_INDICES[name]
    if name == "pingfang.ttc" and path.is_file():
        return _probe_pingfang_indices(str(path))
    return 0, 0


def _faces_for_spec(spec: FontSpec) -> tuple[FontFace, FontFace]:
    if spec.regular == spec.bold:
        reg_idx, bold_idx = _ttc_face_indices(spec.regular)
    else:
        reg_idx = _ttc_face_indices(spec.regular)[0]
        bold_idx = _ttc_face_indices(spec.bold)[1]
    return FontFace(spec.regular, reg_idx), FontFace(spec.bold, bold_idx)


class PlatformFontResolver:
    """Resolve platform CJK fonts without inspecting `sys.platform`.

    Selects Microsoft YaHei on Windows and PingFang / Hiragino Sans GB / STHeiti
    on macOS. Explicit `platform_kind` restricts candidates to that OS; omitting it
    probes Windows paths followed by macOS paths via filesystem existence.
    """

    def __init__(
        self,
        platform_kind: PlatformKind | None = None,
        *,
        extra_candidates: Sequence[FontSpec] = (),
    ) -> None:
        self._platform_kind = platform_kind
        self._extra_candidates = tuple(extra_candidates)

    def candidate_specs(self) -> tuple[FontSpec, ...]:
        """Return ordered candidate `FontSpec` entries for this resolver."""
        if self._platform_kind is PlatformKind.WINDOWS:
            return (*self._extra_candidates, *WINDOWS_FONT_CANDIDATES)
        if self._platform_kind is PlatformKind.MACOS:
            return (*self._extra_candidates, *MACOS_FONT_CANDIDATES)
        return (
            *self._extra_candidates,
            *WINDOWS_FONT_CANDIDATES,
            *MACOS_FONT_CANDIDATES,
        )

    def resolve_cjk_fonts(self) -> FontSpec:
        """Locate the first existing regular/bold CJK font pair on disk.

        Raises `FileNotFoundError` when no candidate font file exists.
        """
        for spec in self.candidate_specs():
            if spec.regular.is_file():
                bold = spec.bold if spec.bold.is_file() else spec.regular
                return FontSpec(
                    regular=spec.regular,
                    bold=bold,
                    family_name=spec.family_name,
                )
        raise FileNotFoundError("No usable CJK TrueType font found on this system.")


def _thread_cache() -> dict[tuple[str, int, int], FontObject]:
    cache = getattr(_FONT_TLS, "fonts", None)
    if not isinstance(cache, dict):
        cache = {}
        _FONT_TLS.fonts = cache
    return cache


def clear_font_cache() -> None:
    """Clear the calling thread's cached FreeType font objects."""
    cache = getattr(_FONT_TLS, "fonts", None)
    if isinstance(cache, dict):
        cache.clear()


def resolve_font_spec(resolver: FontResolver | None = None) -> FontSpec | None:
    """Resolve regular/bold font paths via `resolver`, returning None if unavailable."""
    active = PlatformFontResolver() if resolver is None else resolver
    try:
        return active.resolve_cjk_fonts()
    except FileNotFoundError:
        return None


def resolve_font_faces(
    resolver: FontResolver | None = None,
) -> tuple[FontFace, FontFace] | None:
    """Resolve regular and bold `FontFace` entries (including TTC face indices)."""
    spec = resolve_font_spec(resolver)
    if spec is None:
        return None
    return _faces_for_spec(spec)


def _try_truetype(
    path_str: str,
    size: int,
    index: int = 0,
) -> ImageFont.FreeTypeFont | None:
    try:
        return ImageFont.truetype(path_str, size, index=index)
    except OSError:
        if index != 0:
            try:
                return ImageFont.truetype(path_str, size, index=0)
            except OSError:
                return None
        return None


def _fallback_faces(resolver: FontResolver | None) -> list[FontFace]:
    faces: list[FontFace] = []
    resolved = resolve_font_faces(resolver)
    if resolved is not None:
        faces.extend(resolved)
    if isinstance(resolver, PlatformFontResolver):
        specs = resolver.candidate_specs()
    else:
        specs = (*WINDOWS_FONT_CANDIDATES, *MACOS_FONT_CANDIDATES)
    for item in specs:
        faces.extend(_faces_for_spec(item))
    return faces


def _load_cached_face(
    cache: dict[tuple[str, int, int], FontObject],
    path_str: str,
    index: int,
    size: int,
) -> FontObject | None:
    key = (path_str, index, size)
    cached = cache.get(key)
    if cached is not None:
        return cached
    loaded = _try_truetype(path_str, size, index)
    if loaded is not None:
        cache[key] = loaded
    return loaded


def load_font(
    path: Path | str | None,
    size: int,
    *,
    index: int = 0,
    resolver: FontResolver | None = None,
) -> FontObject:
    """Load a Pillow font at `size` px and TTC `index` using a thread-local cache.

    FreeTypeFont instances are never shared across threads. Falls back through
    resolved platform CJK fonts and finally Pillow's built-in bitmap font.
    """
    cache = _thread_cache()
    if path is not None:
        loaded = _load_cached_face(cache, str(path), index, size)
        if loaded is not None:
            return loaded
    seen: set[tuple[str, int]] = {(str(path), index)} if path is not None else set()
    for face in _fallback_faces(resolver):
        face_key = (str(face.path), face.index)
        if face_key in seen:
            continue
        seen.add(face_key)
        loaded = _load_cached_face(cache, face_key[0], face_key[1], size)
        if loaded is not None:
            return loaded
    return ImageFont.load_default()
