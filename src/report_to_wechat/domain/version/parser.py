"""Pure version parsing, ordering, and release filename stem formatting."""

from __future__ import annotations

from dataclasses import dataclass
import re

DEFAULT_APP_PREFIX = "报告转公众号"

_VERSION_RE = re.compile(
    r"^[vV]?(\d+)(?:\.(\d+))?(?:\.(\d+))?"
    r"(?:[\s._-]*(beta)(?:[\s._-]*(\d+))?)?$",
    re.IGNORECASE,
)
_RELEASE_VERSION_RE = re.compile(
    r"^[vV]?(\d+)\.(\d+)\.(\d+)(?:(?:\s+beta\s+|-beta)(\d+))?$",
    re.IGNORECASE,
)
_RELEASE_TAG_RE = re.compile(r"^v(\d+)\.(\d+)\.(\d+)(?:-beta(\d+))?$")

type VersionSortKey = tuple[int, int, int, int, int]


@dataclass(frozen=True, slots=True)
class ParsedVersion:
    """Structured semantic version with optional prerelease tag and number."""

    major: int
    minor: int
    patch: int
    prerelease_kind: str | None = None
    prerelease_number: int | None = None

    @property
    def is_stable(self) -> bool:
        """Return True when the version has no prerelease suffix."""
        return self.prerelease_kind is None

    def sort_key(self) -> VersionSortKey:
        """Return comparable key ``(major, minor, patch, is_stable, beta_num)``."""
        stable_flag = 1 if self.is_stable else 0
        beta_num = 0 if self.is_stable else (self.prerelease_number or 0)
        return (self.major, self.minor, self.patch, stable_flag, beta_num)


def parse_version(text: str | None) -> ParsedVersion | None:
    """Parse ``vX.Y.Z``, ``X.Y.Z``, ``vX.Y.Z beta N``, or ``vX.Y.Z-betaN``.

    Returns ``None`` when the input cannot be parsed as a version string.
    """
    if not text:
        return None
    cleaned = text.strip()
    match = _VERSION_RE.fullmatch(cleaned)
    if match is None:
        return None
    major_s, minor_s, patch_s, kind_s, num_s = match.groups()
    kind = kind_s.lower() if kind_s is not None else None
    number = int(num_s) if num_s is not None else None
    return ParsedVersion(
        major=int(major_s),
        minor=int(minor_s or 0),
        patch=int(patch_s or 0),
        prerelease_kind=kind,
        prerelease_number=number,
    )


def parse_release_tag(text: str | None) -> ParsedVersion | None:
    """Parse a strict release tag ``vX.Y.Z`` or ``vX.Y.Z-betaN`` (``N >= 1``), else ``None``."""
    if not text:
        return None
    match = _RELEASE_TAG_RE.fullmatch(text)
    if match is None:
        return None
    major_s, minor_s, patch_s, beta_s = match.groups()
    if beta_s is not None:
        beta_num = int(beta_s)
        if beta_num <= 0:
            return None
        return ParsedVersion(
            major=int(major_s),
            minor=int(minor_s),
            patch=int(patch_s),
            prerelease_kind="beta",
            prerelease_number=beta_num,
        )
    return ParsedVersion(
        major=int(major_s),
        minor=int(minor_s),
        patch=int(patch_s),
    )


def version_sort_key(text: str | None) -> VersionSortKey | None:
    """Return ``(major, minor, patch, is_stable, beta_num)`` or ``None`` if invalid."""
    parsed = parse_version(text)
    if parsed is None:
        return None
    return parsed.sort_key()


def is_newer_version(candidate: str | None, current: str | None) -> bool:
    """Return True iff both strings parse and ``candidate`` strictly outranks ``current``."""
    candidate_key = version_sort_key(candidate)
    current_key = version_sort_key(current)
    if candidate_key is None or current_key is None:
        return False
    return candidate_key > current_key


def release_filename_stem(version: str, *, app_prefix: str = DEFAULT_APP_PREFIX) -> str:
    """Build release artifact stem such as ``报告转公众号v4_0`` or ``报告转公众号v4_0_beta1``.

    Raises ``ValueError`` if ``version`` is not a supported ``vX.Y.Z`` or beta release string.
    """
    match = _RELEASE_VERSION_RE.fullmatch(version.strip())
    if match is None:
        raise ValueError(f"Unsupported APP_VERSION: {version!r}")
    major, minor, patch, beta = match.groups()
    if beta is not None and int(beta) <= 0:
        raise ValueError(f"Beta number must be positive: {version!r}")
    tag = f"v{int(major)}_{int(minor)}"
    if int(patch) != 0:
        tag += f"_{int(patch)}"
    if beta is not None:
        tag += f"_beta{int(beta)}"
    return f"{app_prefix}{tag}"
