"""Unified cross-platform path redaction and redacted error report formatting."""

from __future__ import annotations

import re
from dataclasses import dataclass

REDACTED_FILE = "<文件>"
REDACTED_PATH = "<本机路径>"

_PATH_INNER_PUNCT = (
    r"['，。;；](?=[^\s<>:\"|?*\r\n]*[\\/])"
    r"|['，。;；](?=[^\s<>:\"|?*\r\n'，。;；]*\.[A-Za-z0-9]{1,8}(?:[\s,，。;；:：!?)）\]】'\"]|$))"
    r"|'(?=[A-Za-z0-9一-鿿])"
)
_PATH_CHARS = (
    r"(?:[^\s<>:\"|?*\r\n'，。;；]|"
    + _PATH_INNER_PUNCT
    + r"|[ ](?![一-鿿])|[ ](?=[^\s\\/]*[\\/]))"
)
_POSIX_ROOTS = r"/(?:Users|Volumes|private|var|tmp)/"
PATH_RE = re.compile(
    r"(?:\\\\\?\\)?[A-Za-z]:[\\/]"
    + _PATH_CHARS
    + r"*|\\\\"
    + _PATH_CHARS
    + r"+|"
    + _POSIX_ROOTS
    + _PATH_CHARS
    + r"*"
)
QUOTED_PATH_RE = re.compile(
    r"(?P<q>[\"'])(?:(?:\\\\\?\\)?(?:[A-Za-z]:[\\/]|\\\\)|"
    + _POSIX_ROOTS
    + r")(?:(?!(?P=q))[^\r\n])*(?P=q)"
)


@dataclass(frozen=True)
class ErrorReportContext:
    """Pre-collected runtime environment metadata injected into error report formatting."""

    app_version: str
    packaged: bool
    os_info: str
    python_version: str
    timestamp: str
    environment_lines: tuple[str, ...] = ()


@dataclass(frozen=True)
class ErrorReportJob:
    """Job configuration fields included in a redacted error report."""

    modes: tuple[str, ...] = ()
    toc: bool = False
    forecast_tables: bool = False
    title_type: str = ""


@dataclass(frozen=True)
class ErrorReportItem:
    """Failed job item details to redact and format into an error report."""

    name: str = ""
    state: str = ""
    exit_code: int | None = None
    hint: str = ""
    log: tuple[str, ...] = ()
    error: str = ""


def _file_stem(name: str) -> str:
    leaf = name.rsplit("/", 1)[-1].rsplit("\\", 1)[-1]
    dot = leaf.rfind(".")
    if dot <= 0:
        return leaf
    return leaf[:dot]


def redact_paths(text: str) -> str:
    """Redact Windows drive/UNC/quoted paths and POSIX user/temp/volume paths uniformly."""
    redacted = QUOTED_PATH_RE.sub(
        lambda match: match.group("q") + REDACTED_PATH + match.group("q"),
        text,
    )
    return PATH_RE.sub(REDACTED_PATH, redacted)


def _advance_quote_depth(line: str, depth: int) -> int:
    for ch in line:
        if ch == "「":
            depth += 1
        elif ch == "」":
            depth = max(0, depth - 1)
    return depth


def redact_log_lines(text: str, *, item_name: str = "") -> list[str]:
    """Redact file names, paths, and quoted body excerpts (`「...」`) from log lines."""
    stem = _file_stem(item_name) if item_name else ""
    lines: list[str] = []
    quote_depth = 0
    for line in text.splitlines():
        in_quote = quote_depth > 0
        has_delimiter = "「" in line or "」" in line
        quote_depth = _advance_quote_depth(line, quote_depth)
        if in_quote or has_delimiter:
            continue
        cleaned = redact_paths(line)
        if item_name:
            cleaned = cleaned.replace(item_name, REDACTED_FILE).replace(
                stem, REDACTED_FILE
            )
        lines.append(cleaned)
    return lines


def build_error_report(
    context: ErrorReportContext,
    job: ErrorReportJob,
    item: ErrorReportItem,
) -> str:
    """Format a fully redacted plain-text diagnostic report ready to share with developers."""
    head = [
        "# 报告转公众号 错误报告（已脱敏，可直接转发开发者）",
        f"版本：{context.app_version}　打包：{context.packaged}",
        f"系统：{context.os_info}　Python：{context.python_version}",
        f"时间：{context.timestamp}",
        (
            f"模式：{','.join(job.modes)}　目录：{job.toc}　"
            f"渲染文末三表：{job.forecast_tables}　标题类型：{job.title_type}"
        ),
        f"任务项状态：{item.state}　退出码：{item.exit_code}",
        *context.environment_lines,
    ]
    if item.hint:
        head.append(f"可能原因：{item.hint}")
    head.extend(["", "## 进度与日志（脱敏后）"])
    body = redact_log_lines("\n".join(item.log), item_name=item.name)
    error_section = (
        [
            "",
            "## 错误信息（脱敏后）",
            *redact_log_lines(item.error, item_name=item.name),
        ]
        if item.error
        else []
    )
    return "\n".join([*head, *body, *error_section]) + "\n"
