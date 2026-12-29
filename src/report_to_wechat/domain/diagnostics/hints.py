"""Unified cross-platform failure hints and warning extraction rules."""

from __future__ import annotations

import re
from dataclasses import dataclass

WORD_UNSUPPORTED_MAC = "Mac 版暂不支持 Word 报告（依赖 Windows 版 Word 的自动化接口）"
EARLY_QUIT_NOTE = "Word 已提前退出"
WARNING_WORDS: tuple[str, ...] = ("warn", "skipped", "fallback", "跳过")
WARNING_PREFIX_RE = re.compile(r"^\s*\[warn\]\s*", re.IGNORECASE)
RESIDENT_TOOLS_RE = re.compile(
    r"^(?:HipsTray|HipsDaemon|360Tray|360sd|ZhuDongFangYu|QQPCTray|QQPCRTP|"
    r"kxetray|kxescore|LenovoPcManager\w*|LenovoVantage\w*|LeAppManager|"
    r"SLBrowser)\.exe$",
    re.IGNORECASE,
)


_COM_DISCONNECT_PATTERN = (
    r"0x800706BA|0x800706BE|0x80010108|"
    r"-2147023174|-2147023170|-2147417848|"
    r"RPC 服务器不可用|远程过程调用失败|已与其客户端断开"
)
_COM_NOT_REGISTERED_PATTERN = (
    r"Invalid class string|无效的类字符串|-2147221005|-2147221164|没有注册类"
)
_PPT_COM_DISCONNECT_RE = re.compile(
    rf"PowerPoint\.Application\.\w+|PowerPoint[\s\S]*(?:{_COM_DISCONNECT_PATTERN})"
    rf"|(?:{_COM_DISCONNECT_PATTERN})[\s\S]*PowerPoint",
    re.IGNORECASE,
)
_PPT_COM_NOT_REGISTERED_RE = re.compile(
    rf"PowerPoint[\s\S]*(?:{_COM_NOT_REGISTERED_PATTERN})"
    rf"|(?:{_COM_NOT_REGISTERED_PATTERN})[\s\S]*PowerPoint",
    re.IGNORECASE,
)


@dataclass(frozen=True)
class FailureHintRule:
    """Pattern-to-actionable-hint rule for classifying conversion failures."""

    pattern: re.Pattern[str]
    hint: str


FAILURE_HINTS: tuple[FailureHintRule, ...] = (
    FailureHintRule(
        re.compile(r"macOS 未允许本程序控制 Microsoft PowerPoint"),
        "macOS 未允许本程序控制 PowerPoint：请在「系统设置 → 隐私与安全性 → 自动化」"
        "里打开本程序下的 Microsoft PowerPoint 开关后重试。",
    ),
    FailureHintRule(
        re.compile(r"缺少依赖包：pywin32"),
        f"{WORD_UNSUPPORTED_MAC}，请用 Windows 版转换 Word 报告。",
    ),
    FailureHintRule(
        re.compile(r"没有找到可用的 Microsoft PowerPoint"),
        "没有找到可用的 Microsoft PowerPoint 桌面版。.ppt/.pptx 需要本机 PowerPoint；PDF 不需要。",
    ),
    FailureHintRule(
        re.compile(r"PowerPoint 打不开这份文件"),
        "PowerPoint 打不开这份文件：文件可能损坏、加了密码或格式不受支持。"
        "请在 PowerPoint 里打开确认后另存一份再转换。",
    ),
    FailureHintRule(
        re.compile(
            r"PowerPoint 未能把这份文件另存为 PDF|PowerPoint 没有导出 PDF|PowerPoint 导出超过"
        ),
        "PowerPoint 没能导出 PDF：可能弹出了看不见的对话框，或被安全、清理类软件结束。"
        "请在 PowerPoint 里打开这份文件确认后重试。",
    ),
    FailureHintRule(
        re.compile(r"不是有效的 PowerPoint 文件"),
        "这份 .pptx 不是有效的 PowerPoint 文件：可能加了打开密码，也可能已损坏。"
        "请在 PowerPoint 里打开确认后另存一份不加密的文件再转换。",
    ),
    FailureHintRule(
        re.compile(r"PPT 有打开密码"),
        "PPT 设有打开密码，请先另存一份不加密的文件再转换。",
    ),
    FailureHintRule(
        re.compile(r"PDF 有打开密码"),
        "PDF 设有打开密码，请先另存一份不加密的 PDF 再转换。",
    ),
    FailureHintRule(
        re.compile(r"PDF 无法打开"),
        "PDF 文件损坏或不是有效的 PDF，请重新导出后再转换。",
    ),
    FailureHintRule(
        re.compile(r"页数超过"),
        "文件页数过多，不像 PPT 报告；请确认选对了文件。",
    ),
    FailureHintRule(
        _PPT_COM_DISCONNECT_RE,
        "PowerPoint 在转换途中退出或断开了连接。常见原因是内存加速、清理或安全类软件结束了后台的 PowerPoint；"
        "请暂停这类软件的加速或清理功能后重试。",
    ),
    FailureHintRule(
        _PPT_COM_NOT_REGISTERED_RE,
        "没有找到可用的 Microsoft PowerPoint 桌面版。.ppt/.pptx 需要本机 PowerPoint；PDF 不需要。",
    ),
    FailureHintRule(
        re.compile(rf"Word\.Application\.\w+|{_COM_DISCONNECT_PATTERN}"),
        "Word 在转换途中退出或断开了连接。常见原因是内存加速、清理或安全类软件结束了后台的 Word；"
        "请暂停这类软件的加速或清理功能后重试。",
    ),
    FailureHintRule(
        re.compile(r"Could not locate summary content on page 1"),
        "第 1 页没有找到摘要（投资要点）。请确认报告使用东吴研报模板，且首页的投资要点不是空的。",
    ),
    FailureHintRule(
        re.compile(_COM_NOT_REGISTERED_PATTERN),
        "没有找到可用的 Microsoft Word 桌面版，请确认已安装并激活（WPS 不能替代）。",
    ),
    FailureHintRule(
        re.compile(
            r"PermissionError|Permission denied|拒绝访问|被另一个程序使用|being used by another process"
        ),
        "报告文件或临时目录被占用、无权访问。请关闭正在占用它的程序后重试。",
    ),
)


def _filter_log_for_hints(log: str) -> str:
    kept = [
        line
        for line in log.splitlines()
        if EARLY_QUIT_NOTE not in line
        and WARNING_PREFIX_RE.match(line) is None
        and not line.lstrip().lower().startswith("[relink]")
        and not line.lstrip().startswith("->")
    ]
    return "\n".join(kept)


def match_failure_hint(error: str, log: str = "") -> str:
    """Classify a failure by checking the final error first, then non-tolerated log lines."""
    filtered_log = _filter_log_for_hints(log)
    for text in (error, filtered_log):
        for rule in FAILURE_HINTS:
            if rule.pattern.search(text):
                return rule.hint
    return ""


def collect_raw_warnings(log_text: str) -> list[str]:
    """Extract raw warning lines matching `WARNING_WORDS`, skipping `[relink]` internal lines."""
    return [
        line
        for line in log_text.splitlines()
        if not line.lstrip().startswith("[relink]")
        and any(word in line.lower() for word in WARNING_WORDS)
    ]


def strip_warning_prefix(line: str) -> str:
    """Strip a leading `[warn]` marker and surrounding whitespace from a warning line."""
    return WARNING_PREFIX_RE.sub("", line)


def collect_warnings(log_text: str) -> list[str]:
    """Extract display-ready warning lines with `[warn]` prefixes stripped and `[relink]` skipped."""
    return [strip_warning_prefix(line) for line in collect_raw_warnings(log_text)]
