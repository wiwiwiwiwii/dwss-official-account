"""Pure cross-platform drop-path validation and batch pre-filtering."""

from __future__ import annotations

from collections.abc import Sequence
from dataclasses import dataclass
import re

from report_to_wechat.domain.job_policy.modes import (
    MAX_BATCH_FILES,
    MAX_FILE_BYTES,
    PlatformCapabilities,
    file_basename,
    is_legacy_doc_source,
    is_ppt_source,
    is_supported_source,
)

_WINDOWS_DRIVE_RE = re.compile(r"^[A-Za-z]:[\\/]")
_WINDOWS_UNC_RE = re.compile(r"^\\\\(?:[^\\/\s]+[\\/][^\\/\s]+|\?[\\/])")


@dataclass(frozen=True, slots=True)
class DropCandidate:
    """Pre-probed dropped file candidate supplied by the filesystem adapter."""

    raw_path: str
    exists_as_file: bool
    size_bytes: int | None = None


@dataclass(frozen=True, slots=True)
class DropFilterResult:
    """Result of filtering dropped file paths into accepted paths and user notice."""

    accepted: tuple[str, ...]
    rejected: tuple[str, ...]
    truncated_count: int
    notice: str


def normalize_drop_path(raw: str) -> str:
    """Strip surrounding whitespace and one matching pair of single or double quotes."""
    cleaned = raw.strip()
    if len(cleaned) >= 2 and cleaned[0] == cleaned[-1] and cleaned[0] in ("'", '"'):
        return cleaned[1:-1]
    return cleaned


def is_absolute_drop_path(path: str) -> bool:
    """Return True for Windows drive/UNC paths or POSIX absolute paths."""
    if not path:
        return False
    if _WINDOWS_DRIVE_RE.match(path) is not None:
        return True
    if _WINDOWS_UNC_RE.match(path) is not None:
        return True
    return path.startswith("/") and not path.startswith("//") and len(path) > 1


def _is_candidate_accepted(
    cleaned: str,
    candidate: DropCandidate,
    caps: PlatformCapabilities,
) -> bool:
    if not is_absolute_drop_path(cleaned) or not candidate.exists_as_file:
        return False
    if candidate.size_bytes is None or not 0 <= candidate.size_bytes <= MAX_FILE_BYTES:
        return False
    name = file_basename(cleaned)
    if not is_supported_source(name):
        return False
    if is_legacy_doc_source(name) and not caps.word_installed:
        return False
    return not (is_ppt_source(name) and not caps.powerpoint_supported)


def filter_dropped_paths(
    candidates: Sequence[DropCandidate],
    *,
    capabilities: PlatformCapabilities | None = None,
) -> DropFilterResult:
    """Filter dropped files by absolute path, format, 100 MB limit, capabilities, and 30-file cap."""
    caps = capabilities or PlatformCapabilities()
    accepted: list[str] = []
    rejected: list[str] = []
    for candidate in candidates:
        cleaned = normalize_drop_path(candidate.raw_path)
        if _is_candidate_accepted(cleaned, candidate, caps):
            accepted.append(cleaned)
        else:
            rejected.append(file_basename(cleaned) or cleaned)
    notice_parts: list[str] = []
    if rejected:
        notice_parts.append(
            "以下文件未加入转换（仅支持现存的 .doc/.docx/.pdf/.ppt/.pptx，单份不超过 100 MB）：\n"
            + "\n".join(rejected[:10])
        )
    truncated_count = max(0, len(accepted) - MAX_BATCH_FILES)
    if truncated_count > 0:
        accepted = accepted[:MAX_BATCH_FILES]
        notice_parts.append("一次最多转换 30 份，超出部分已忽略。")
    return DropFilterResult(
        accepted=tuple(accepted),
        rejected=tuple(rejected),
        truncated_count=truncated_count,
        notice="\n\n".join(notice_parts),
    )
