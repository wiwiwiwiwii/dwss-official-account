"""Pure auto-update manifest validation and URL/redirect allowlist rules."""

from __future__ import annotations

from collections.abc import Mapping
from dataclasses import dataclass
import re
from types import MappingProxyType

from report_to_wechat.domain.version import is_newer_version, parse_release_tag

UPDATE_REPO = "wiwiwiwiwii/dwss-official-account"
UPDATE_RELEASE_DOWNLOAD_PREFIX = f"https://github.com/{UPDATE_REPO}/releases/download/"
UPDATE_RELEASE_TAG_PREFIX = f"https://github.com/{UPDATE_REPO}/releases/tag/"
UPDATE_LATEST_PAGE = f"https://github.com/{UPDATE_REPO}/releases/latest"

_SHA256_RE = re.compile(r"^[0-9a-fA-F]{64}$")
_ASCII_FILENAME_RE = re.compile(r"^[A-Za-z0-9._-]+$")
_GITHUB_USERCONTENT_HOST_RE = re.compile(
    r"^[a-z0-9](?:[a-z0-9-]*[a-z0-9])?"
    r"(?:\.[a-z0-9](?:[a-z0-9-]*[a-z0-9])?)*"
    r"\.githubusercontent\.com$"
)
_AUTHORITY_SPLIT_RE = re.compile(r"[/?#]")


class ManifestValidationError(ValueError):
    """Raised when an update manifest or asset violates security or version invariants."""


@dataclass(frozen=True, slots=True)
class PlatformAsset:
    """Validated platform release artifact metadata."""

    filename: str
    url: str
    sha256: str
    size_bytes: int


@dataclass(frozen=True, slots=True)
class UpdateManifest:
    """Validated release manifest ready for download and verification."""

    version: str
    tag: str
    notes: str
    published_at: str
    assets: Mapping[str, PlatformAsset]


def _has_safe_url_chars(url: str) -> bool:
    return bool(url) and "\\" not in url and all(0x20 < ord(ch) < 0x7F for ch in url)


def _has_no_query_or_fragment(url: str) -> bool:
    return "?" not in url and "#" not in url


def is_allowed_release_download_url(url: str) -> bool:
    """Allow strictly ``https://github.com/<repo>/releases/download/<tag>/<filename>``."""
    if not _has_safe_url_chars(url) or not _has_no_query_or_fragment(url):
        return False
    if not url.startswith(UPDATE_RELEASE_DOWNLOAD_PREFIX):
        return False
    segments = url[len(UPDATE_RELEASE_DOWNLOAD_PREFIX) :].split("/")
    if len(segments) != 2:
        return False
    return all(seg and seg not in {".", ".."} for seg in segments)


def is_allowed_release_tag_url(url: str) -> bool:
    """Allow strictly ``https://github.com/<repo>/releases/tag/<tag>``."""
    if not _has_safe_url_chars(url) or not _has_no_query_or_fragment(url):
        return False
    if not url.startswith(UPDATE_RELEASE_TAG_PREFIX):
        return False
    tag_seg = url[len(UPDATE_RELEASE_TAG_PREFIX) :]
    return bool(tag_seg) and "/" not in tag_seg and tag_seg not in {".", ".."}


def sanitize_release_page_url(url: str) -> str:
    """Return ``url`` if it matches the repository tag URL allowlist, else ``UPDATE_LATEST_PAGE``."""
    if is_allowed_release_tag_url(url):
        return url
    return UPDATE_LATEST_PAGE


def is_allowed_redirect_url(url: str) -> bool:
    """Allow strictly HTTPS redirects targeting ``*.githubusercontent.com`` without userinfo/port."""
    if not _has_safe_url_chars(url) or not url.startswith("https://"):
        return False
    authority = _AUTHORITY_SPLIT_RE.split(url[len("https://") :], maxsplit=1)[0]
    return _GITHUB_USERCONTENT_HOST_RE.fullmatch(authority.lower()) is not None


def _require_nonempty_str(raw: Mapping[str, object], key: str) -> str:
    value = raw.get(key)
    if not isinstance(value, str) or not value or value != value.strip():
        raise ManifestValidationError(
            f"Manifest field '{key}' must be a non-empty string without surrounding whitespace."
        )
    return value


def _optional_str(raw: Mapping[str, object], key: str) -> str:
    value = raw.get(key, "")
    if not isinstance(value, str):
        raise ManifestValidationError(f"Manifest field '{key}' must be a string.")
    return value


def _require_positive_int(
    raw: Mapping[str, object], key: str, *, platform_key: str
) -> int:
    value = raw.get(key)
    if isinstance(value, bool) or not isinstance(value, int) or value <= 0:
        raise ManifestValidationError(
            f"Asset '{platform_key}' {key} must be a positive integer."
        )
    return value


def _validate_asset(raw_asset: object, *, tag: str, platform_key: str) -> PlatformAsset:
    if not isinstance(raw_asset, Mapping):
        raise ManifestValidationError(f"Asset '{platform_key}' must be an object.")
    filename = _require_nonempty_str(raw_asset, "filename")
    if filename in {".", ".."} or _ASCII_FILENAME_RE.fullmatch(filename) is None:
        raise ManifestValidationError(
            f"Asset '{platform_key}' filename must be ASCII: {filename!r}"
        )
    url = _require_nonempty_str(raw_asset, "url")
    expected_url = f"{UPDATE_RELEASE_DOWNLOAD_PREFIX}{tag}/{filename}"
    if not is_allowed_release_download_url(url) or url != expected_url:
        raise ManifestValidationError(
            f"Asset '{platform_key}' URL is not allowed: {url!r}"
        )
    sha256 = _require_nonempty_str(raw_asset, "sha256")
    if _SHA256_RE.fullmatch(sha256) is None:
        raise ManifestValidationError(
            f"Asset '{platform_key}' sha256 must be 64 hex chars."
        )
    size_bytes = _require_positive_int(
        raw_asset, "size_bytes", platform_key=platform_key
    )
    return PlatformAsset(
        filename=filename,
        url=url,
        sha256=sha256.lower(),
        size_bytes=size_bytes,
    )


def _validate_manifest_version(
    raw: Mapping[str, object],
    *,
    current_version: str,
    expected_tag: str | None,
) -> tuple[str, str]:
    version = _require_nonempty_str(raw, "version")
    tag = _require_nonempty_str(raw, "tag")
    if version != tag:
        raise ManifestValidationError(
            f"Manifest version {version!r} does not match tag {tag!r}."
        )
    if expected_tag is not None and tag != expected_tag:
        raise ManifestValidationError(
            f"Manifest tag {tag!r} does not match expected tag {expected_tag!r}."
        )
    if parse_release_tag(version) is None:
        raise ManifestValidationError(f"Manifest version is invalid: {version!r}")
    if not is_newer_version(version, current_version):
        raise ManifestValidationError(
            f"Manifest version {version!r} is not newer than current {current_version!r}."
        )
    return (version, tag)


def _validate_assets_map(
    raw: Mapping[str, object],
    *,
    tag: str,
    platform: str | None,
) -> Mapping[str, PlatformAsset]:
    raw_assets = raw.get("assets")
    if not isinstance(raw_assets, Mapping) or not raw_assets:
        raise ManifestValidationError("Manifest 'assets' must be a non-empty object.")
    validated: dict[str, PlatformAsset] = {}
    for key, asset_obj in raw_assets.items():
        if not isinstance(key, str) or not key or key != key.strip():
            raise ManifestValidationError(
                "Manifest asset platform key must be a non-empty string."
            )
        validated[key] = _validate_asset(asset_obj, tag=tag, platform_key=key)
    if platform is not None and platform not in validated:
        raise ManifestValidationError(
            f"Manifest does not contain asset for platform {platform!r}."
        )
    return MappingProxyType(validated)


def validate_update_manifest(
    raw: Mapping[str, object],
    *,
    current_version: str,
    expected_tag: str | None = None,
    platform: str | None = None,
) -> UpdateManifest:
    """Validate an update manifest against version, tag, allowlist, and platform asset rules.

    Raises ``ManifestValidationError`` if any check fails.
    """
    version, tag = _validate_manifest_version(
        raw,
        current_version=current_version,
        expected_tag=expected_tag,
    )
    notes = _optional_str(raw, "notes")
    published_at = _optional_str(raw, "published_at")
    assets = _validate_assets_map(raw, tag=tag, platform=platform)
    return UpdateManifest(
        version=version,
        tag=tag,
        notes=notes,
        published_at=published_at,
        assets=assets,
    )
