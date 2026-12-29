"""Atomic AppleScript templates and error translation for macOS Microsoft Word automation.

Every operation opens a private sandbox copy, immediately restores `automation security`
right after `open`, verifies `posix full name` by exact canonical path equality,
strips comments, closes only verified owned paths, and verifies restored settings
before emitting `CLOSED|`. Normal quitting runs separately after fresh PID+lstart checks.
"""

from __future__ import annotations

import re
import shutil
import subprocess
from collections.abc import Sequence

from report_to_wechat.app.ports import CommentVerificationError, ConversionError

WORD_BUNDLE_ID = "com.microsoft.Word"
WORK_PREFIX = "wechat-workbench-"
COMMENT_VERIFY_SENTINEL = "COMMENT_VERIFY_ERR:"
SECURITY_SET_SENTINEL = "SECURITY_SET_ERR:"
VERIFY_OWNER_SENTINEL = "VERIFY_OWNER_ERR:"
OPEN_DOC_SENTINEL = "OPEN_DOC_ERR:"
CLEAN_CLOSE_MARKER = "CLOSED|"
UNCLEAN_CLOSE_MARKER = "UNCLEAN|"

PREFLIGHT_TIMEOUT_S = 45.0
PROBE_TIMEOUT_S = 180.0
EXPORT_TIMEOUT_S = 240.0
LOCATE_TIMEOUT_S = 90.0
CLEANUP_TIMEOUT_S = 30.0

_APP = 'application id "com.microsoft.Word"'
_ERROR_CODE_RE = re.compile(r"\((-?\d+)\)\s*$")
_VALID_SECURITIES = frozenset(("low", "ui", "off"))
_VALID_ALERTS = frozenset(("none", "msgbox", "all"))
_NO_WORD = "没有找到可用的 Microsoft Word 桌面版："
_SENTINEL_TEMPLATES: tuple[tuple[str, str], ...] = (
    (SECURITY_SET_SENTINEL, "无法禁用或恢复 Microsoft Word 宏安全设置，已停止操作：{}"),
    (
        VERIFY_OWNER_SENTINEL,
        "无法核验 Microsoft Word 打开的私有副本路径，已中止操作：{}",
    ),
    (
        OPEN_DOC_SENTINEL,
        "Microsoft Word 打不开这份文件（可能损坏、受密码保护或格式异常）：{}",
    ),
)

_READ_SETTINGS_AS = """
        set savedSec to "unknown"
        try
            set curSec to automation security
            if curSec is msoAutomationSecurityLow then set savedSec to "low"
            if curSec is msoAutomationSecurityByUI then set savedSec to "ui"
            if curSec is msoAutomationSecurityForceDisable then set savedSec to "off"
        end try
        set savedAlerts to "unknown"
        try
            set curAlerts to display alerts
            if curAlerts is alerts none then set savedAlerts to "none"
            if curAlerts is alerts message box then set savedAlerts to "msgbox"
            if curAlerts is alerts all then set savedAlerts to "all"
        end try
""".strip("\n")

_RESTORE_SEC_VERIFIED_AS = """
        set secRestored to false
        try
            if savedSec is "low" then
                set automation security to msoAutomationSecurityLow
                if automation security is msoAutomationSecurityLow then set secRestored to true
            else if savedSec is "ui" then
                set automation security to msoAutomationSecurityByUI
                if automation security is msoAutomationSecurityByUI then set secRestored to true
            else if savedSec is "off" then
                set automation security to msoAutomationSecurityForceDisable
                if automation security is msoAutomationSecurityForceDisable then set secRestored to true
            end if
        end try
""".strip("\n")

_RESTORE_ALERTS_VERIFIED_AS = """
        set alertsRestored to false
        try
            if savedAlerts is "none" then
                set display alerts to alerts none
                if display alerts is alerts none then set alertsRestored to true
            else if savedAlerts is "msgbox" then
                set display alerts to alerts message box
                if display alerts is alerts message box then set alertsRestored to true
            else if savedAlerts is "all" then
                set display alerts to alerts all
                if display alerts is alerts all then set alertsRestored to true
            end if
        end try
""".strip("\n")

_FORCE_MACRO_DISABLE_AS = f"""
        try
            set automation security to msoAutomationSecurityForceDisable
            set secCheck to (automation security as text)
            if (secCheck does not contain "ForceDisable") and (automation security is not msoAutomationSecurityForceDisable) then
                error "automation security remained " & secCheck
            end if
        on error secMsg number secCode
            if secCode is 0 then set secCode to -2700
            error "{SECURITY_SET_SENTINEL}" & secMsg number secCode
        end try
        try
            set display alerts to alerts none
        end try
""".strip("\n")

_READ_CANDIDATE_AS = """
            repeat with i from (count of documents) to 1 by -1
                try
                    set candDoc to document i
                    set candPosix to posix full name of candDoc
                    if candPosix is not missing value then set candPosix to candPosix as text
                    if candPosix is "" then set candPosix to missing value
                on error
                    set candPosix to missing value
                end try
""".strip("\n")

_OPEN_AND_VERIFY_AS = f"""
        try
            open file name srcPath read only false add to recent files false confirm conversions false showing repairs false password document "" write password ""
        on error openMsg number openCode
            if openCode is 0 then set openCode to -2700
            error "{OPEN_DOC_SENTINEL}" & openMsg number openCode
        end try
{_RESTORE_SEC_VERIFIED_AS}
        if not secRestored then
            error "{SECURITY_SET_SENTINEL}could not restore automation security after open"
        end if
        set myDoc to missing value
{_READ_CANDIDATE_AS}
                if candPosix is srcPath then
                    set myDoc to candDoc
                    exit repeat
                end if
            end repeat
        if myDoc is missing value then
            error "{VERIFY_OWNER_SENTINEL}opened document posix full name did not match srcPath"
        end if
""".strip("\n")

_STRIP_COMMENTS_AS = f"""
        try
            set commentCount to count of Word comments of myDoc
            if commentCount > 0 then delete all comments myDoc
            set remainingComments to count of Word comments of myDoc
            if remainingComments is not 0 then
                error "remaining=" & (remainingComments as text)
            end if
        on error cMsg number cCode
            if cCode is 0 then set cCode to -2700
            error "{COMMENT_VERIFY_SENTINEL}" & cMsg number cCode
        end try
""".strip("\n")

_CLOSE_OWNED_AND_RESTORE_AS = f"""
        set closeVerified to true
        set unreadableAfter to 0
        try
            if (count of ownedPaths) > 0 then
{_READ_CANDIDATE_AS}
                if ownedPaths contains candPosix then close candDoc saving no
            end repeat
{_READ_CANDIDATE_AS}
                if candPosix is missing value then
                    set unreadableAfter to unreadableAfter + 1
                else if ownedPaths contains candPosix then
                    set closeVerified to false
                end if
            end repeat
            end if
        on error
            set closeVerified to false
        end try
{_RESTORE_SEC_VERIFIED_AS}
{_RESTORE_ALERTS_VERIFIED_AS}
""".strip("\n")

_BEGIN_ATOMIC_OP_AS = f"""
        set ownedPaths to {{srcPath}}
        if dstPath is not "" then set end of ownedPaths to dstPath
        set unreadableBefore to 0
        set opResult to ""
        set opFailed to false
        set failMsg to ""
        set failCode to -2700
        try
{_READ_CANDIDATE_AS}
                if candPosix is missing value then set unreadableBefore to unreadableBefore + 1
            end repeat
""".strip("\n")

_CATCH_AND_FINISH_AS = f"""
        on error errMsg number errCode
            set opFailed to true
            set failMsg to errMsg
            set failCode to errCode
        end try
        set cleanDone to false
        if (not opFailed) or (failCode is not -1712) then
            try
{_CLOSE_OWNED_AND_RESTORE_AS}
                set cleanDone to (closeVerified and secRestored and alertsRestored)
                if unreadableAfter > unreadableBefore then set cleanDone to false
            on error
                set cleanDone to false
            end try
        end if
        if opFailed then
            if failCode is 0 then set failCode to -2700
            if cleanDone and (failCode is not -1712) then
                error "{CLEAN_CLOSE_MARKER}" & failMsg number failCode
            else
                error "{UNCLEAN_CLOSE_MARKER}" & failMsg number failCode
            end if
        end if
        if not cleanDone then
            error "{UNCLEAN_CLOSE_MARKER}cleanup verification failed"
        end if
        return opResult
""".strip("\n")

_TOC_QUERY_AS = """
        set tocPairs to ""
        if tocJoined is not "" then
            set oldDelims to AppleScript's text item delimiters
            set AppleScript's text item delimiters to "|"
            set bmList to text items of tocJoined
            set AppleScript's text item delimiters to oldDelims
            repeat with bName in bmList
                set bStr to bName as text
                if bStr is not "" then
                    try
                        set pgTxt to (get range information (text object of (bookmark bStr of myDoc)) information type active end adjusted page number) as text
                        if tocPairs is not "" then set tocPairs to tocPairs & ","
                        set tocPairs to tocPairs & bStr & "=" & pgTxt
                    end try
                end if
            end repeat
        end if
""".strip("\n")

READ_STATE_SCRIPT = f"""
set startedFlag to "0"
if {_APP} is not running then
    tell {_APP} to launch
    set startedFlag to "1"
end if
tell {_APP}
{_READ_SETTINGS_AS}
end tell
return startedFlag & "|" & savedSec & "|" & savedAlerts
""".strip()

PROBE_SCRIPT = f"""
on run argv
    set srcPath to item 1 of argv
    set dstPath to item 2 of argv
    set savedSec to item 3 of argv
    set savedAlerts to item 4 of argv
    set tocJoined to item 5 of argv
    with timeout of 170 seconds
    tell {_APP}
{_BEGIN_ATOMIC_OP_AS}
{_FORCE_MACRO_DISABLE_AS}
{_OPEN_AND_VERIFY_AS}
{_STRIP_COMMENTS_AS}
            try
                repaginate myDoc
            end try
            set p1Count to 0
            set bmCreated to "0"
            try
                set totalPages to (get range information (text object of myDoc) information type number of pages in document) as integer
                set docEnd to end of content of text object of myDoc
                if totalPages > 1 then
                    set p2Range to navigate (create range myDoc start 0 end 0) to goto a page item position absolute count 2
                    set page1End to start of content of p2Range
                else
                    set page1End to docEnd
                end if
                if page1End < 0 then set page1End to docEnd
                set p1Range to create range myDoc start 0 end page1End
                set p1Count to count of paragraphs of p1Range
                try
                    make new bookmark at myDoc with properties {{name:"_r2wx_page1", text object:p1Range}}
                    set bmCreated to "1"
                end try
            end try
{_TOC_QUERY_AS}
            save as myDoc file name dstPath file format format document add to recent files false
            set opResult to "P1=" & (p1Count as text) & "|BM=" & bmCreated & "|TOC=" & tocPairs
{_CATCH_AND_FINISH_AS}
    end tell
    end timeout
end run
""".strip()

EXPORT_HTML_SCRIPT = f"""
on run argv
    set srcPath to item 1 of argv
    set dstPath to item 2 of argv
    set imagePpi to (item 3 of argv) as integer
    set savedSec to item 4 of argv
    set savedAlerts to item 5 of argv
    set tocJoined to item 6 of argv
    with timeout of 230 seconds
    tell {_APP}
{_BEGIN_ATOMIC_OP_AS}
{_FORCE_MACRO_DISABLE_AS}
{_OPEN_AND_VERIFY_AS}
{_STRIP_COMMENTS_AS}
            if tocJoined is not "" then
                try
                    repaginate myDoc
                end try
            end if
{_TOC_QUERY_AS}
            try
                if imagePpi > 0 then set pixels per inch of web options of myDoc to imagePpi
            end try
            save as myDoc file name dstPath file format format filtered HTML add to recent files false
            set opResult to "TOC=" & tocPairs
{_CATCH_AND_FINISH_AS}
    end tell
    end timeout
end run
""".strip()

LOCATE_BLOCKS_SCRIPT = f"""
on run argv
    set srcPath to item 1 of argv
    set dstPath to ""
    set savedSec to item 2 of argv
    set savedAlerts to item 3 of argv
    set needlesJoined to item 4 of argv
    with timeout of 80 seconds
    tell {_APP}
{_BEGIN_ATOMIC_OP_AS}
{_FORCE_MACRO_DISABLE_AS}
{_OPEN_AND_VERIFY_AS}
{_STRIP_COMMENTS_AS}
            try
                repaginate myDoc
            end try
            set resultLines to ""
            if needlesJoined is not "" then
                set oldDelims to AppleScript's text item delimiters
                set AppleScript's text item delimiters to linefeed
                set rowList to text items of needlesJoined
                set AppleScript's text item delimiters to oldDelims
                set docEnd to end of content of text object of myDoc
                repeat with rowItem in rowList
                    set rowStr to rowItem as text
                    if rowStr contains tab then
                        set AppleScript's text item delimiters to tab
                        set idxPart to text item 1 of rowStr
                        set needlePart to text item 2 of rowStr
                        set AppleScript's text item delimiters to oldDelims
                        set hitPages to {{}}
                        try
                            set rng to create range myDoc start 0 end docEnd
                            set fObj to find object of rng
                            clear formatting fObj
                            repeat while (count of hitPages) < 3
                                set foundIt to execute find fObj find text needlePart match case false match wildcards false match forward true wrap find find stop
                                if foundIt is false then exit repeat
                                set pgTxt to (get range information rng information type active end page number) as text
                                if hitPages does not contain pgTxt then set end of hitPages to pgTxt
                                set rng to collapse range rng direction collapse end
                            end repeat
                        end try
                        if (count of hitPages) > 0 then
                            set AppleScript's text item delimiters to ","
                            set hitJoined to hitPages as text
                            set AppleScript's text item delimiters to oldDelims
                            if resultLines is not "" then set resultLines to resultLines & linefeed
                            set resultLines to resultLines & idxPart & "=" & hitJoined
                        end if
                    end if
                end repeat
            end if
            set opResult to resultLines
{_CATCH_AND_FINISH_AS}
    end tell
    end timeout
end run
""".strip()

ORPHAN_CLEANUP_SCRIPT = f"""
on run argv
    if {_APP} is not running then return "not_running"
    set pathsJoined to item 1 of argv
    set savedSec to item 2 of argv
    set savedAlerts to item 3 of argv
    set ownedPaths to {{}}
    if pathsJoined is not "" then
        set oldDelims to AppleScript's text item delimiters
        set AppleScript's text item delimiters to linefeed
        set rawPaths to text items of pathsJoined
        set AppleScript's text item delimiters to oldDelims
        repeat with pItem in rawPaths
            set pStr to pItem as text
            if pStr is not "" then set end of ownedPaths to pStr
        end repeat
    end if
    with timeout of 25 seconds
    tell {_APP}
{_CLOSE_OWNED_AND_RESTORE_AS}
        if not (secRestored and alertsRestored) then
            error "{UNCLEAN_CLOSE_MARKER}could not verify restored Word settings"
        end if
        if not closeVerified then error "{UNCLEAN_CLOSE_MARKER}could not verify owned document closure"
    end tell
    end timeout
    if unreadableAfter is 0 then return "cleaned"
    return "cleaned|unreadable=" & (unreadableAfter as text)
end run
""".strip()

QUIT_IF_EMPTY_SCRIPT = f"""
if {_APP} is not running then return "not_running"
with timeout of 25 seconds
tell {_APP}
    if (count of documents) = 0 then
        quit
        return "quit"
    end if
end tell
end timeout
return "kept"
""".strip()


class WordOsascriptError(RuntimeError):
    """Raised when an `osascript` invocation for Word exits non-zero or times out."""


def run_cmd(cmd: Sequence[str], timeout_s: float) -> subprocess.CompletedProcess[str]:
    """Run a local subprocess command with captured UTF-8 text output and finite timeout."""
    return subprocess.run(
        cmd, capture_output=True, text=True, timeout=timeout_s, check=False
    )


def default_osascript_finder() -> str | None:
    """Locate the macOS `osascript` executable on PATH."""
    return shutil.which("osascript")


def default_osascript_runner(script: str, args: Sequence[str], timeout_s: float) -> str:
    """Execute an AppleScript via `osascript -e` with a finite timeout."""
    cmd = ["osascript", "-e", script, *(str(item) for item in args)]
    try:
        res = run_cmd(cmd, timeout_s)
    except subprocess.TimeoutExpired as exc:
        raise WordOsascriptError(f"osascript 超过 {int(timeout_s)} 秒未返回") from exc
    except OSError as exc:
        raise WordOsascriptError(str(exc)) from exc
    if res.returncode != 0:
        raise WordOsascriptError(
            (res.stderr or res.stdout or f"osascript 退出码 {res.returncode}").strip()
        )
    return res.stdout.strip()


def normalize_security(value: str) -> str:
    """Normalize an AppleScript automation-security token; unreadable maps to `'unknown'`."""
    cleaned = value.strip().lower()
    return cleaned if cleaned in _VALID_SECURITIES else "unknown"


def normalize_alerts(value: str) -> str:
    """Normalize an AppleScript display-alerts token; unreadable maps to `'unknown'`."""
    cleaned = value.strip().lower()
    return cleaned if cleaned in _VALID_ALERTS else "unknown"


def _extract_error_code(text: str) -> int | None:
    match = _ERROR_CODE_RE.search(text)
    return int(match.group(1)) if match is not None else None


def strip_clean_close_marker(text: str) -> tuple[str, bool]:
    """Strip `CLOSED|`/`UNCLEAN|` markers and confirm clean close (always False on `-1712`)."""
    has_unclean = UNCLEAN_CLOSE_MARKER in text
    has_clean = CLEAN_CLOSE_MARKER in text
    cleaned = text.replace(UNCLEAN_CLOSE_MARKER, "", 1).replace(
        CLEAN_CLOSE_MARKER, "", 1
    )
    return cleaned.strip(), (
        has_clean and not has_unclean and _extract_error_code(cleaned) != -1712
    )


def describe_word_error(stage: str, text: str) -> ConversionError:
    """Translate raw AppleScript / Word error text into an actionable `ConversionError`."""
    cleaned, _ = strip_clean_close_marker(text)
    code = _extract_error_code(cleaned)
    if COMMENT_VERIFY_SENTINEL in cleaned:
        detail = cleaned.split(COMMENT_VERIFY_SENTINEL, 1)[1].strip()
        if code in (-1743, -1744):
            return CommentVerificationError(
                "macOS 未允许本程序控制 Microsoft Word，无法清除或确认文档批注："
                "请在「系统设置 → 隐私与安全性 → 自动化」里允许本程序控制 Microsoft Word 后重试"
                f"（{detail}）"
            )
        return CommentVerificationError(
            f"无法清除或确认文档批注，为避免批注进入成品已中止转换：{detail}"
        )
    if code in (-1743, -1744):
        return ConversionError(
            "macOS 未允许本程序控制 Microsoft Word：请在「系统设置 → 隐私与安全性 → 自动化」"
            f"里允许本程序控制 Microsoft Word 后重试（{cleaned}）"
        )
    for sentinel, template in _SENTINEL_TEMPLATES:
        if sentinel in cleaned:
            return ConversionError(template.format(cleaned))
    if code in (-600, -609, -10810, -10814) and stage == "start":
        return ConversionError(f"{_NO_WORD}{cleaned}")
    if "超过" in cleaned or code == -1712:
        return ConversionError(
            "Microsoft Word 操作超时：可能弹出了看不见的对话框（如打开密码、修复提示），"
            f"请检查 Word 后重试（{cleaned}）"
        )
    return ConversionError(f"Microsoft Word {stage} 失败：{cleaned}")
