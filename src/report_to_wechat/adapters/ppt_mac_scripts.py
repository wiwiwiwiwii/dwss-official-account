"""AppleScript templates, OS probes, and sandbox owner records for macOS PowerPoint."""

from __future__ import annotations

import contextlib
import json
import os
import re
import shutil
import subprocess
from collections.abc import Callable, Sequence
from dataclasses import dataclass
from enum import Enum
from pathlib import Path

from report_to_wechat.app.ports import LogCallback, SlideError

POWERPOINT_BUNDLE_ID = "com.microsoft.Powerpoint"
DEFAULT_CONTAINER_DIR = Path.home() / "Library/Containers/com.microsoft.Powerpoint/Data"
WORK_PREFIX = "wechat-workbench-"
LAUNCH_TIMEOUT_S, EXPORT_TIMEOUT_S = 120.0, 220.0
CLOSE_TIMEOUT_S, CONTAINER_WAIT_S = 10.0, 30.0
RECOVERY_HANDOFF_TIMEOUT_S = 30.0
IDENTITY_PROBE_TIMEOUT_S = 5.0
ORPHAN_CLEANUP_BUDGET_S = 8.0
DIALOG_ERROR_CODES = frozenset((-128, -1712))
_VALID_SECURITIES = frozenset(("low", "ui", "off", "none"))
_APP_DIRS = (Path("/Applications"), Path.home() / "Applications")
_ERROR_CODE_RE = re.compile(r"\((-?\d+)\)\s*$")
_SEC_PREFIX_RE = re.compile(r"^sec=(low|ui|off|none)\|")
_APP_SPEC = 'application id "com.microsoft.Powerpoint"'
NO_PPT_PREFIX = (
    "没有找到可用的 Microsoft PowerPoint 桌面版（.ppt/.pptx 需要；PDF 不需要）："
)


def _restore_sec_as(var: str) -> str:
    return (
        "try\n"
        f'    if {var} is "low" then set automation security to msoAutomationSecurityLow\n'
        f'    if {var} is "ui" then set automation security to msoAutomationSecurityByUI\n'
        f'    if {var} is "off" then set automation security to msoAutomationSecurityForceDisable\n'
        "end try"
    )


def _read_sec_as(var: str) -> str:
    return (
        "try\n"
        "    set curSec to automation security\n"
        f'    if curSec is msoAutomationSecurityLow then set {var} to "low"\n'
        f'    if curSec is msoAutomationSecurityByUI then set {var} to "ui"\n'
        f'    if curSec is msoAutomationSecurityForceDisable then set {var} to "off"\n'
        "end try"
    )


_RESTORE_SEC_AS = _restore_sec_as("savedSecurity")
_READ_SEC_AS = _read_sec_as("savedSecurity")
_RESTORE_LOCAL_SEC_AS = _restore_sec_as("localSecurity")
_READ_LOCAL_SEC_AS = _read_sec_as("localSecurity")
ENSURE_RUNNING_SCRIPT = (
    'set appState to "running"\n'
    'set savedSecurity to "none"\n'
    f"if {_APP_SPEC} is not running then\n"
    f"    tell {_APP_SPEC} to launch\n"
    '    set appState to "started"\n'
    "end if\n"
    f"tell {_APP_SPEC}\n"
    f"{_READ_SEC_AS}\n"
    "end tell\n"
    'return appState & "|" & savedSecurity'
)
EXPORT_SCRIPT = (
    "on run argv\n"
    "    set sourcePath to item 1 of argv\n"
    "    set pdfPath to item 2 of argv\n"
    "    set presentationName to item 3 of argv\n"
    '    set localSecurity to "none"\n'
    "    with timeout of 200 seconds\n"
    f"    tell {_APP_SPEC}\n"
    f"{_READ_LOCAL_SEC_AS}\n"
    "        try\n"
    "            set automation security to msoAutomationSecurityForceDisable\n"
    "        on error message number code\n"
    f"{_RESTORE_LOCAL_SEC_AS}\n"
    '            error "sec=" & localSecurity & "|security: " & message number code\n'
    "        end try\n"
    "        try\n"
    "            open POSIX file sourcePath\n"
    "            set thePresentation to presentation presentationName\n"
    "        on error message number code\n"
    f"{_RESTORE_LOCAL_SEC_AS}\n"
    '            error "sec=" & localSecurity & "|open: " & message number code\n'
    "        end try\n"
    "        try\n"
    "            save thePresentation in POSIX file pdfPath as save as PDF\n"
    "        on error message number code\n"
    f"{_RESTORE_LOCAL_SEC_AS}\n"
    '            error "sec=" & localSecurity & "|save: " & message number code\n'
    "        end try\n"
    f"{_RESTORE_LOCAL_SEC_AS}\n"
    "    end tell\n"
    "    end timeout\n"
    "    return localSecurity\n"
    "end run"
)
# Avoid `every presentation` enumeration (observed 30s hang in PowerPoint 16.x);
# look up by `presentation expectedName` first and fall back to reverse indexing,
# comparing POSIX/HFS strings before calling `POSIX path of` outside `tell`.
CLOSE_SCRIPT = (
    "on toPosix(hfsText)\n"
    "    try\n"
    "        return POSIX path of hfsText\n"
    "    on error\n"
    '        return ""\n'
    "    end try\n"
    "end toPosix\n"
    "on matchesPath(pFull, expectedPath, expectedHfs)\n"
    "    if (pFull is expectedPath) or (pFull is expectedHfs) then return true\n"
    "    if (my toPosix(pFull)) is expectedPath then return true\n"
    "    return false\n"
    "end matchesPath\n"
    "on run argv\n"
    f'    if {_APP_SPEC} is not running then return "absent|not_running|"\n'
    "    set expectedPath to item 1 of argv\n"
    '    set startedByUs to (item 2 of argv) is "1"\n'
    "    set savedSecurity to item 3 of argv\n"
    '    set expectedName to ""\n'
    "    if (count of argv) >= 4 then set expectedName to item 4 of argv\n"
    '    set expectedHfs to ""\n'
    '    if expectedPath is not "" then set expectedHfs to (POSIX file expectedPath) as text\n'
    '    set closeStatus to "none"\n'
    '    set closeError to ""\n'
    "    set sawMismatch to false\n"
    '    set stage to "close"\n'
    "    try\n"
    "        with timeout of 8 seconds\n"
    f"            tell {_APP_SPEC}\n"
    '                if expectedPath is not "" then\n'
    '                    set closeStatus to "absent"\n'
    '                    if expectedName is not "" then\n'
    '                        set stage to "lookup"\n'
    "                        try\n"
    "                            set p to presentation expectedName\n"
    "                            set pFull to (full name of p) as text\n"
    "                            if my matchesPath(pFull, expectedPath, expectedHfs) then\n"
    '                                set stage to "close"\n'
    "                                close p saving no\n"
    '                                set closeStatus to "closed"\n'
    "                            else\n"
    "                                set sawMismatch to true\n"
    "                            end if\n"
    "                        on error message number code\n"
    "                            if code is -1712 or code is -128 then error message number code\n"
    '                            if code is not -1728 then set closeError to "lookup: " & message & " (" & code & ")"\n'
    "                        end try\n"
    "                    end if\n"
    '                    if closeStatus is not "closed" and closeError is "" then\n'
    '                        set stage to "scan"\n'
    "                        set presCount to count of presentations\n"
    "                        repeat with i from presCount to 1 by -1\n"
    "                            try\n"
    "                                set p to presentation i\n"
    "                                set pFull to (full name of p) as text\n"
    "                                if my matchesPath(pFull, expectedPath, expectedHfs) then\n"
    '                                    set stage to "close"\n'
    "                                    close p saving no\n"
    '                                    set closeStatus to "closed"\n'
    "                                    exit repeat\n"
    "                                end if\n"
    "                            on error message number code\n"
    "                                if code is -1712 or code is -128 then error message number code\n"
    '                                if code is not -1728 then set closeError to "scan: " & message & " (" & code & ")"\n'
    "                            end try\n"
    "                        end repeat\n"
    "                    end if\n"
    '                    if closeStatus is not "closed" then\n'
    '                        if closeError is not "" then\n'
    '                            set closeStatus to "error"\n'
    "                        else if sawMismatch then\n"
    '                            set closeStatus to "mismatch"\n'
    "                        end if\n"
    "                    end if\n"
    "                end if\n"
    '                if closeStatus is not "error" and closeStatus is not "mismatch" then\n'
    '                    set stage to "quit"\n'
    "                    if startedByUs and (count of presentations) = 0 then\n"
    "                        quit\n"
    '                        return closeStatus & "|quit|"\n'
    "                    end if\n"
    "                end if\n"
    '                set stage to "restore"\n'
    f"{_RESTORE_SEC_AS}\n"
    "            end tell\n"
    "        end timeout\n"
    "    on error message number code\n"
    '        if code is -1712 then return "timeout|kept|" & stage & ": " & message & " (" & code & ")"\n'
    '        return "error|kept|" & stage & ": " & message & " (" & code & ")"\n'
    "    end try\n"
    '    return closeStatus & "|kept|" & closeError\n'
    "end run"
)


class OsascriptError(RuntimeError):
    """Raised when an `osascript` invocation exits non-zero or times out."""


@dataclass(frozen=True, slots=True)
class ProcessIdentity:
    """Running PowerPoint process identity combining PID and OS start timestamp."""

    pid: int
    lstart: str


class IdentityProbeStatus(Enum):
    """Distinguishes running, confirmed-absent, and unprobed PowerPoint states."""

    RUNNING = "running"
    NOT_RUNNING = "not_running"
    UNKNOWN = "unknown"


@dataclass(frozen=True, slots=True)
class IdentityProbeResult:
    """Typed result of probing the running macOS Microsoft PowerPoint process."""

    status: IdentityProbeStatus
    identity: ProcessIdentity | None = None


class CloseOutcome(Enum):
    """Outcome of attempting to close/restore macOS PowerPoint."""

    OK = "ok"
    FAILED = "failed"
    UNRESPONSIVE = "unresponsive"


@dataclass(frozen=True, slots=True)
class CloseReq:
    """Verified close/restore request targeting a sandbox copy and PowerPoint instance."""

    target_path: Path | None
    started: bool
    security: str
    identity: ProcessIdentity | None


@dataclass(frozen=True, slots=True)
class CloseScriptResult:
    """Parsed structured output from `CLOSE_SCRIPT` (`status|app_state|detail`)."""

    status: str
    app_state: str
    detail: str


_WARN_DIALOG = "[warn] PowerPoint 停在一个对话框上（如「修复演示文稿」提示），请切换到 PowerPoint 点「取消」后关闭这份文稿"


def is_noop_close_req(req: CloseReq) -> bool:
    """Return True when `req` requires neither closing a doc, quitting, nor restoring security."""
    return req.target_path is None and not req.started and req.security == "none"


def orphan_close_req(
    workdir: Path, owner: dict[str, object], log: LogCallback
) -> tuple[bool, CloseReq | None]:
    """Validate a dead-worker `owner.json` into `(may_remove_dir, close_req)`."""
    opened, started = bool(owner.get("opened")), bool(owner.get("started"))
    sec, ident = (
        norm_security(str(owner.get("security") or "none")),
        owner_identity(owner),
    )
    target = sandbox_copy_path(workdir, owner.get("path")) if opened else None
    if opened and target is None:
        log("[warn] 孤儿记录缺少有效沙盒路径，已跳过关闭演示文稿")
        if not started and sec == "none":
            return False, None
    if target is None and not started and sec == "none":
        return True, None
    return True, CloseReq(target, started, sec, ident)


def interpret_close_reply(req: CloseReq, reply: str, log: LogCallback) -> CloseOutcome:
    """Classify a `CLOSE_SCRIPT` reply and emit user-facing warnings when needed."""
    parsed = parse_close_reply(reply)
    if parsed.app_state == "not_running":
        return CloseOutcome.OK
    if parsed.status == "timeout":
        log(
            f"[warn] PowerPoint 未在规定时间内关闭本程序的临时文稿，已保留清理记录：{parsed.detail}"
        )
        return CloseOutcome.UNRESPONSIVE
    if parsed.status == "mismatch":
        log(
            f"[warn] PowerPoint 文稿路径与本程序沙盒副本不匹配，已跳过关闭并保留清理记录：{parsed.detail}"
        )
        return CloseOutcome.FAILED
    if parsed.status == "error" or (
        parsed.detail and parsed.status not in ("closed", "absent", "none")
    ):
        if extract_error_code(parsed.detail) == -128:
            log(_WARN_DIALOG)
            return CloseOutcome.UNRESPONSIVE
        log(f"[warn] 关闭 PowerPoint 里本程序打开的文稿时出错：{parsed.detail}")
        return CloseOutcome.FAILED
    if req.started and parsed.app_state != "quit":
        log("[warn] PowerPoint 里还有其他演示文稿，本程序启动的 PowerPoint 未退出")
    return CloseOutcome.OK


def interpret_close_exception(exc: Exception, log: LogCallback) -> CloseOutcome:
    """Classify an `osascript` exception from `CLOSE_SCRIPT`."""
    text = str(exc)
    code = extract_error_code(text)
    if code == -128:
        log(_WARN_DIALOG)
        return CloseOutcome.UNRESPONSIVE
    if code == -1712 or "超过" in text:
        log(
            f"[warn] PowerPoint 未在规定时间内关闭本程序的临时文稿，已保留清理记录：{text}"
        )
        return CloseOutcome.UNRESPONSIVE
    log(f"[warn] 关闭 PowerPoint 文稿时出错：{text}")
    return CloseOutcome.FAILED


OsascriptRunner = Callable[[str, Sequence[str], float], str]
PowerPointFinder = Callable[[], Path | None]
PidAliveChecker = Callable[[int], bool]
PdfValidator = Callable[[Path], bool]
PowerPointIdentityProbe = Callable[[], IdentityProbeResult]


def _run_cmd(cmd: Sequence[str], timeout_s: float) -> subprocess.CompletedProcess[str]:
    return subprocess.run(
        cmd, capture_output=True, text=True, timeout=timeout_s, check=False
    )


def default_osascript_runner(script: str, args: Sequence[str], timeout_s: float) -> str:
    """Execute an AppleScript via `osascript -e` with a finite timeout."""
    cmd = ["osascript", "-e", script, *(str(a) for a in args)]
    try:
        r = _run_cmd(cmd, timeout_s)
    except subprocess.TimeoutExpired as exc:
        raise OsascriptError(f"osascript 超过 {int(timeout_s)} 秒未返回") from exc
    except OSError as exc:
        raise OsascriptError(str(exc)) from exc
    if r.returncode != 0:
        msg = (r.stderr or r.stdout or f"osascript 退出码 {r.returncode}").strip()
        raise OsascriptError(msg)
    return r.stdout.strip()


def _is_ppt_bundle(cand: Path) -> bool:
    return cand.suffix == ".app" and (cand / "Contents/Info.plist").is_file()


def find_powerpoint_app() -> Path | None:
    """Locate `Microsoft PowerPoint.app` in standard dirs or via Spotlight."""
    for folder in _APP_DIRS:
        cand = folder / "Microsoft PowerPoint.app"
        if _is_ppt_bundle(cand):
            return cand
    try:
        q = f"kMDItemCFBundleIdentifier == '{POWERPOINT_BUNDLE_ID}'"
        r = _run_cmd(["mdfind", q], 10.0)
    except (OSError, subprocess.SubprocessError):
        return None
    return next(
        (p for ln in r.stdout.splitlines() if _is_ppt_bundle(p := Path(ln.strip()))),
        None,
    )


def default_pid_alive(pid: int) -> bool:
    """Return True if `pid` appears alive or cannot be disproven."""
    try:
        os.kill(int(pid), 0)
        return True
    except ProcessLookupError:
        return False
    except (OSError, ValueError, TypeError):
        return True


_PPT_COMM_SUFFIX = "/Contents/MacOS/Microsoft PowerPoint"


def _parse_ppt_ps_line(line: str) -> ProcessIdentity | None:
    parts = line.strip().split(None, 6)
    if len(parts) != 7 or not parts[0].isdigit():
        return None
    comm = parts[6].strip()
    if comm.endswith(_PPT_COMM_SUFFIX) or comm == "Microsoft PowerPoint":
        return ProcessIdentity(int(parts[0]), " ".join(parts[1:6]))
    return None


def default_powerpoint_identity(
    timeout_s: float = IDENTITY_PROBE_TIMEOUT_S,
) -> IdentityProbeResult:
    """Probe the running PowerPoint process, distinguishing absent from probe failure."""
    if timeout_s <= 0:
        return IdentityProbeResult(IdentityProbeStatus.UNKNOWN)
    try:
        r = _run_cmd(["ps", "-axo", "pid=,lstart=,comm="], timeout_s)
    except (OSError, subprocess.SubprocessError):
        return IdentityProbeResult(IdentityProbeStatus.UNKNOWN)
    if r.returncode != 0:
        return IdentityProbeResult(IdentityProbeStatus.UNKNOWN)
    matches = [
        ident
        for line in r.stdout.splitlines()
        if (ident := _parse_ppt_ps_line(line)) is not None
    ]
    if not matches:
        return IdentityProbeResult(IdentityProbeStatus.NOT_RUNNING)
    if len(matches) == 1:
        return IdentityProbeResult(IdentityProbeStatus.RUNNING, matches[0])
    return IdentityProbeResult(IdentityProbeStatus.UNKNOWN)


def parse_close_reply(reply: str) -> CloseScriptResult:
    """Parse `CLOSE_SCRIPT` output (`status|app_state|detail`)."""
    parts = reply.split("|", 2)
    if len(parts) == 3:
        return CloseScriptResult(parts[0].strip(), parts[1].strip(), parts[2].strip())
    err, _, state = reply.rpartition("|")
    status = "error" if err.strip() else "closed"
    return CloseScriptResult(status, state.strip(), err.strip())


def extract_error_code(text: str) -> int | None:
    """Extract a trailing AppleScript numeric error code such as `(-1712)`."""
    m = _ERROR_CODE_RE.search(text)
    return int(m.group(1)) if m is not None else None


def strip_sec_prefix(text: str, cur: str) -> tuple[str, str]:
    """Strip leading `sec=<level>|` metadata from an `EXPORT_SCRIPT` error."""
    m = _SEC_PREFIX_RE.match(text)
    if m is None:
        return text, cur
    return text[m.end() :], cur if m.group(1) == "none" else m.group(1)


def norm_security(value: str) -> str:
    """Normalize an automation security token to `low`/`ui`/`off`/`none`."""
    cleaned = value.strip().lower()
    return cleaned if cleaned in _VALID_SECURITIES else "none"


def describe_mac_error(stage: str, text: str) -> SlideError:
    """Translate an `osascript` failure message into a user-facing `SlideError`."""
    code = extract_error_code(text)
    if code in (-1743, -1744):
        msg = f"macOS 未允许本程序控制 Microsoft PowerPoint：请在「系统设置 → 隐私与安全性 → 自动化」里允许本程序控制 Microsoft PowerPoint 后重试（{text}）"
        return SlideError(msg)
    if stage == "start" and "超过" in text:
        msg = f"PowerPoint 启动超时（{text}）。请检查是否弹出 macOS 自动化权限提示或 PowerPoint 启动对话框，并在「系统设置 → 隐私与安全性 → 自动化」中允许本程序控制 Microsoft PowerPoint。"
        return SlideError(msg)
    if code in (-600, -609, -10810, -10814, -1728) and stage == "start":
        return SlideError(f"{NO_PPT_PREFIX}{text}")
    if "security: " in text:
        return SlideError(f"无法禁用 PowerPoint 宏安全设置，已停止打开文件：{text}")
    if "open: " in text:
        msg = f"PowerPoint 打不开这份文件（文件损坏、加密或格式不受支持）：{text}"
        return SlideError(msg)
    return SlideError(f"PowerPoint 未能把这份文件另存为 PDF：{text}")


def timeout_slide_error(timeout_s: float) -> SlideError:
    """Build the user-facing export timeout `SlideError`."""
    mins = max(1, int(timeout_s) // 60)
    msg = f"PowerPoint 导出超过 {mins} 分钟仍未完成，已放弃：可能弹出了看不见的对话框（如打开密码、修复提示），请在 PowerPoint 里打开这份文件确认后另存一份再转换。"
    return SlideError(msg)


def read_owner_record(workdir: Path) -> dict[str, object] | None:
    """Read and validate `owner.json` from a non-symlink sandbox workdir."""
    if workdir.is_symlink() or not workdir.is_dir():
        return None
    try:
        owner: object = json.loads((workdir / "owner.json").read_text(encoding="utf-8"))
    except (OSError, json.JSONDecodeError, TypeError):
        return None
    return owner if isinstance(owner, dict) else None


def owner_identity(owner: dict[str, object]) -> ProcessIdentity | None:
    """Extract validated `(ppt_pid, ppt_lstart)` from an `owner.json` record."""
    pid, lstart = owner.get("ppt_pid"), owner.get("ppt_lstart")
    if isinstance(pid, int) and not isinstance(pid, bool) and isinstance(lstart, str):
        return ProcessIdentity(pid, lstart.strip()) if lstart.strip() else None
    return None


def sandbox_copy_path(workdir: Path, raw: object) -> Path | None:
    """Return resolved copy path only when it resides directly inside `workdir`."""
    if not isinstance(raw, str) or not raw.strip():
        return None
    cand = Path(raw)
    with contextlib.suppress(OSError):
        resolved = workdir.resolve()
        if not cand.is_symlink() and cand.parent.resolve() == resolved:
            return resolved / cand.name
    return None


def rmtree_quiet(workdir: Path | None) -> None:
    """Best-effort delete a sandbox temporary workdir."""
    if workdir is not None:
        with contextlib.suppress(OSError):
            shutil.rmtree(workdir)
