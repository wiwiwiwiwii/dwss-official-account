"""macOS：用 PowerPoint for Mac 把 .ppt/.pptx 导出成 PDF（slides._export_in_thread 的 Mac 实现）。

src/slides.py 在 sys.platform == "darwin" 时改用本模块的 export_in_thread；签名、outcome 约定与 Windows 版相同：
PDF 写好时记 outcome["pdf_at"]，出错记 outcome["error"]，最后 finished.set()。

PowerPoint for Mac 是沙盒应用：直接打开用户目录里的文件会弹出授予访问权限的对话框。所以先把源文件复制进
PowerPoint 自己的容器目录，在那里打开、导出 PDF，再把 PDF 复制到 target；源文件只读、从不交给 PowerPoint。
副本用随机文件名，按名字找回这份演示文稿，不会碰到用户打开的同名文稿。

实例归属：导出前 PowerPoint 没在运行才算本程序拉起，结束时没有别的演示文稿才退出；用户本来开着就共用，
只关闭本程序打开的这一份。保留下来的实例（共用的，或本程序拉起后用户另开了文稿的）都把宏安全设置还回去：
改之前单独读出原值并写进 owner 记录，读不到就不动。工作台不按进程号结束 PowerPoint，不上报 [pptpid] / [pptquit]。
worker 被取消或超时结束时 finally 来不及执行：每个临时目录里的 owner.json 记着 worker 进程号与归属，
cleanup_orphans 对进程已不在的目录补做同样的收尾（由工作台结束 worker 后调用，每次导出开始前也调用一次）。

宏：打开前设置 automation security 为强制禁用。PowerPoint for Mac 接受这个设置，但读回总是 missing value，
效果无法在脚本里确认；.pptx 本身不能带宏，只有 .ppt 受此影响。
隐藏的幻灯片 PowerPoint for Mac 导出 PDF 时自动排除（已实测），与 slides 的页数自检口径一致。
"""
from __future__ import annotations

import json
import os
import re
import secrets
import shutil
import subprocess
import time
from pathlib import Path

import mac_platform

CONTAINER = Path.home() / "Library" / "Containers" / mac_platform.POWERPOINT_BUNDLE_ID / "Data"
WORK_PREFIX = "wechat-workbench-"
# 打开 + 导出的 AppleEvent 时限 200 秒、收尾 30 秒，合计在 slides.EXPORT_TIMEOUT（300 秒）之内：
# 卡在对话框上时由本模块先报出具体原因并告警，而不是等 slides.export_pdf 的总期限
EXPORT_TIMEOUT = 220
CLOSE_TIMEOUT = 30
# osascript 的错误号：-128 用户取消、-1712 AppleEvent 超时——PowerPoint 停在对话框上时关闭与退出都返回这两种
DIALOG_CODES = (-128, -1712)

# 改设置之前单独读出宏安全设置（low / ui / off；读不到为 none），先写进 owner 记录，收尾时据此还原
SECURITY_SCRIPT = """
set savedSecurity to "none"
tell application id "com.microsoft.Powerpoint"
    try
        set currentSecurity to automation security
        if currentSecurity is msoAutomationSecurityLow then set savedSecurity to "low"
        if currentSecurity is msoAutomationSecurityByUI then set savedSecurity to "ui"
        if currentSecurity is msoAutomationSecurityForceDisable then set savedSecurity to "off"
    end try
end tell
return savedSecurity
"""

# 打开与导出分开报错：失败信息的开头与 Windows 版相同，工作台的失败提示（FAILURE_HINTS）照常匹配
EXPORT_SCRIPT = """
on run argv
    set sourcePath to item 1 of argv
    set pdfPath to item 2 of argv
    set presentationName to item 3 of argv
    with timeout of 200 seconds
    tell application id "com.microsoft.Powerpoint"
        try
            set automation security to msoAutomationSecurityForceDisable
        end try
        try
            open POSIX file sourcePath
            set thePresentation to presentation presentationName
        on error message number code
            error "open: " & message number code
        end try
        try
            save thePresentation in POSIX file pdfPath as save as PDF
        on error message number code
            error "save: " & message number code
        end try
    end tell
    end timeout
end run
"""

# 关闭本程序打开的那一份；本程序拉起的实例在没有别的文稿时退出，其余保留下来的实例一律还原宏安全设置（读得到才还原）。
# 返回「关闭出错文字|quit 或 kept」；那份文稿本来就没打开（-1728）不算出错
CLOSE_SCRIPT = """
on run argv
    set presentationName to item 1 of argv
    set startedByUs to (item 2 of argv) is "1"
    set savedSecurity to item 3 of argv
    set closeError to ""
    tell application id "com.microsoft.Powerpoint"
        if presentationName is not "" then
            try
                close presentation presentationName saving no
            on error message number code
                if code is not -1728 then set closeError to message & " (" & code & ")"
            end try
        end if
        if startedByUs and (count of presentations) = 0 then
            quit
            return closeError & "|quit"
        end if
        try
            if savedSecurity is "low" then set automation security to msoAutomationSecurityLow
            if savedSecurity is "ui" then set automation security to msoAutomationSecurityByUI
            if savedSecurity is "off" then set automation security to msoAutomationSecurityForceDisable
        end try
    end tell
    return closeError & "|kept"
end run
"""

RUNNING_SCRIPT = 'return application id "com.microsoft.Powerpoint" is running'


class _Failed(Exception):
    pass


def _osascript(script, args, timeout):
    """运行 AppleScript，返回标准输出；失败抛出 _Failed（带 osascript 的错误文字与错误号）。"""
    try:
        result = subprocess.run(["osascript", "-e", script, *[str(a) for a in args]],
                                capture_output=True, text=True, timeout=timeout)
    except subprocess.TimeoutExpired as exc:
        raise _Failed(f"osascript 超过 {timeout} 秒未返回") from exc
    if result.returncode:
        raise _Failed((result.stderr or result.stdout or f"osascript 退出码 {result.returncode}").strip())
    return result.stdout.strip()


def _error_code(text):
    found = re.search(r"\((-?\d+)\)\s*$", text)
    return int(found.group(1)) if found else None


def _describe(stage, text):
    """把 osascript 的报错换成与 Windows 版同措辞开头的 SlideError 文字。"""
    from slides import SlideError

    code = _error_code(text)
    if code in (-1743, -1744):
        return SlideError("macOS 未允许本程序控制 Microsoft PowerPoint：请在「系统设置 → 隐私与安全性 → 自动化」里"
                          f"允许本程序控制 Microsoft PowerPoint 后重试（{text}）")
    if code in (-600, -609, -10810, -10814, -1728) and stage == "start":
        return SlideError(f"没有找到可用的 Microsoft PowerPoint 桌面版（.ppt/.pptx 需要；PDF 不需要）：{text}")
    if "open: " in text:
        return SlideError(f"PowerPoint 打不开这份文件（文件损坏、加密或格式不受支持）：{text}")
    return SlideError(f"PowerPoint 未能把这份文件另存为 PDF：{text}")


def _usable_pdf(pdf: Path) -> bool:
    """PDF 存在、非空、pdfium 能打开且至少一页。"""
    try:
        if not pdf.is_file() or pdf.stat().st_size == 0:
            return False
        import pypdfium2

        document = pypdfium2.PdfDocument(str(pdf))
        try:
            return len(document) > 0
        finally:
            document.close()
    except Exception:
        return False


def _close(name, started, saved, note):
    """关闭本程序那份文稿、还原设置、按归属退出。收尾不改判：出错只告警。

    PowerPoint 已不在运行就什么都不做：对它发 AppleEvent 会先把它拉起来。"""
    try:
        if _osascript(RUNNING_SCRIPT, [], 30) != "true":
            return
    except _Failed:
        pass    # 查不了就照常尝试关闭
    try:
        reply = _osascript(CLOSE_SCRIPT, [name or "", "1" if started else "0", saved], CLOSE_TIMEOUT)
        close_error, _, state = reply.rpartition("|")
        if close_error:
            note(f"[warn] 关闭 PowerPoint 里本程序打开的文稿时出错：{close_error}")
        elif started and state != "quit":
            note("[warn] PowerPoint 里还有其他演示文稿，本程序启动的 PowerPoint 未退出")
    except Exception as exc:
        if _error_code(str(exc)) in DIALOG_CODES or "超过" in str(exc):
            # 实测：损坏的文稿会让 PowerPoint 停在「修复」提示上，此时关闭和退出都被拒绝。
            # 不结束 PowerPoint：提示框在屏幕上可见，由用户点「取消」，不冒丢失用户文稿的风险
            note("[warn] PowerPoint 停在一个对话框上（如「修复演示文稿」提示），请切换到 PowerPoint 点「取消」后关闭这份文稿")
        else:
            note(f"[warn] 关闭 PowerPoint 文稿时出错：{exc}")


def _pid_alive(pid) -> bool:
    try:
        os.kill(int(pid), 0)
    except ProcessLookupError:
        return False
    except (OSError, ValueError, TypeError):
        return True     # 查不了按「还在」处理：不去关别人的文稿
    return True


def cleanup_orphans(note=lambda line: None) -> None:
    """worker 被结束后留下的临时目录：关闭它打开的那份文稿、按记录的归属退出 PowerPoint、删除目录。

    只处理 owner.json 里的进程已不在的目录；正在转换的 worker 的目录不碰。收尾辅助步骤，任何出错都吞掉。"""
    try:
        candidates = sorted((CONTAINER / "tmp").glob(WORK_PREFIX + "*"))
    except OSError:
        return
    for workdir in candidates:
        try:
            if workdir.is_symlink() or not workdir.is_dir():
                continue
            owner = json.loads((workdir / "owner.json").read_text(encoding="utf-8"))
            if _pid_alive(owner.get("pid")):
                continue
            if owner.get("opened") or owner.get("started"):
                _close(owner.get("name"), bool(owner.get("started")), owner.get("security") or "none", note)
            shutil.rmtree(workdir)
        except Exception:
            pass


def _write_owner(workdir: Path, **fields) -> None:
    try:
        (workdir / "owner.json").write_text(json.dumps({"pid": os.getpid(), **fields}), encoding="utf-8")
    except OSError:
        pass


def export_in_thread(source: Path, target: Path, note, finished, outcome) -> None:
    from slides import SlideError

    workdir = None
    name = None
    started = False
    opened = False
    saved = "none"
    try:
        cleanup_orphans(note)
        if mac_platform.powerpoint_app() is None:
            raise SlideError("没有找到可用的 Microsoft PowerPoint 桌面版（.ppt/.pptx 需要；PDF 不需要）：未安装 Microsoft PowerPoint.app")
        try:
            started = _osascript(RUNNING_SCRIPT, [], 30) != "true"
        except _Failed as exc:
            raise _describe("start", str(exc)) from exc
        if started:
            # 从未运行过的 PowerPoint 还没有容器目录：先启动它，由系统建好容器
            try:
                _osascript('tell application id "com.microsoft.Powerpoint" to launch', [], 120)
            except _Failed as exc:
                raise _describe("start", str(exc)) from exc
        deadline = time.monotonic() + 30
        while not CONTAINER.is_dir() and time.monotonic() < deadline:
            time.sleep(0.5)
        if not CONTAINER.is_dir():
            raise SlideError("没有找到可用的 Microsoft PowerPoint 桌面版（.ppt/.pptx 需要；PDF 不需要）：PowerPoint 的沙盒目录不存在")
        token = secrets.token_hex(6)
        workdir = CONTAINER / "tmp" / f"{WORK_PREFIX}{token}"
        workdir.mkdir(parents=True)
        name = f"wechat-{token}{source.suffix.lower()}"
        # 建好目录立刻记下归属：之后任何一步被取消或超时，cleanup_orphans 都能认出并删掉这个目录
        _write_owner(workdir, name=name, started=started, opened=False, security="none")
        copy = workdir / name
        shutil.copyfile(source, copy)
        pdf = workdir / f"wechat-{token}.pdf"
        try:
            saved = _osascript(SECURITY_SCRIPT, [], 30) or "none"
        except _Failed:
            saved = "none"      # 读不到就不还原，不因此失败
        # 交给 PowerPoint 之前先记下归属与原设置：worker 在导出途中被结束时，cleanup_orphans 据此收尾
        _write_owner(workdir, name=name, started=started, opened=True, security=saved)
        opened = True
        try:
            _osascript(EXPORT_SCRIPT, [copy, pdf, name], EXPORT_TIMEOUT)
        except _Failed as exc:
            # PowerPoint 报错或超时，PDF 却已完整写出：带着它继续（失败不跳出），只告警
            if not _usable_pdf(pdf):
                raise _describe("export", str(exc)) from exc
            note(f"[warn] PowerPoint 导出时报错，但 PDF 已写出，已继续转换：{exc}")
        if not pdf.is_file() or pdf.stat().st_size == 0:
            raise SlideError("PowerPoint 没有导出 PDF。")
        shutil.copyfile(pdf, target)
        outcome["pdf_at"] = time.monotonic()
    except BaseException as exc:
        outcome["error"] = exc
    finally:
        if opened or started:
            _close(name, started, saved, note)
        if workdir is not None:
            try:
                shutil.rmtree(workdir)
            except OSError:
                pass
        finished.set()
