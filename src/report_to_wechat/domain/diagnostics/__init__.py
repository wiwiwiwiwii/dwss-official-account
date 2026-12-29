"""Pure domain package for cross-platform failure hints, warnings, and path redaction."""

from __future__ import annotations

from report_to_wechat.domain.diagnostics.hints import (
    EARLY_QUIT_NOTE,
    FAILURE_HINTS,
    RESIDENT_TOOLS_RE,
    WARNING_PREFIX_RE,
    WARNING_WORDS,
    WORD_UNSUPPORTED_MAC,
    FailureHintRule,
    collect_raw_warnings,
    collect_warnings,
    match_failure_hint,
    strip_warning_prefix,
)
from report_to_wechat.domain.diagnostics.redaction import (
    PATH_RE,
    QUOTED_PATH_RE,
    REDACTED_FILE,
    REDACTED_PATH,
    ErrorReportContext,
    ErrorReportItem,
    ErrorReportJob,
    build_error_report,
    redact_log_lines,
    redact_paths,
)

__all__ = [
    "EARLY_QUIT_NOTE",
    "FAILURE_HINTS",
    "PATH_RE",
    "QUOTED_PATH_RE",
    "REDACTED_FILE",
    "REDACTED_PATH",
    "RESIDENT_TOOLS_RE",
    "WARNING_PREFIX_RE",
    "WARNING_WORDS",
    "WORD_UNSUPPORTED_MAC",
    "ErrorReportContext",
    "ErrorReportItem",
    "ErrorReportJob",
    "FailureHintRule",
    "build_error_report",
    "collect_raw_warnings",
    "collect_warnings",
    "match_failure_hint",
    "redact_log_lines",
    "redact_paths",
    "strip_warning_prefix",
]
