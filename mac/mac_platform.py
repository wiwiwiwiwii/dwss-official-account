"""macOS 平台适配：Office 检测、结束 worker、设置与 ETA 系数的存放位置。

只在 sys.platform == "darwin" 时由 src/app.py 调用；Windows 走原代码路径，不导入本模块。
"""
from __future__ import annotations

import os
import signal
import subprocess
import threading
import time
from pathlib import Path

POWERPOINT_BUNDLE_ID = "com.microsoft.Powerpoint"
WORD_UNSUPPORTED = "Mac 版暂不支持 Word 报告（依赖 Windows 版 Word 的自动化接口）"
DATA_DIR = Path.home() / "Library" / "Application Support" / "报告转公众号"
SETTINGS_PATH = DATA_DIR / "settings.json"
# 不能叫 eta.json：app.py 启动时会删除设置目录下的 eta.json（Windows 旧版的系数文件）
ETA_PATH = DATA_DIR / "eta-k.json"
APP_DIRS = (Path("/Applications"), Path.home() / "Applications")


def powerpoint_app():
    """本机 Microsoft PowerPoint.app 的路径；没有返回 None。先看常规安装位置，再按 bundle id 查 Spotlight。"""
    for folder in APP_DIRS:
        candidate = folder / "Microsoft PowerPoint.app"
        if (candidate / "Contents" / "Info.plist").is_file():
            return candidate
    try:
        found = subprocess.run(["mdfind", f"kMDItemCFBundleIdentifier == '{POWERPOINT_BUNDLE_ID}'"],
                               capture_output=True, text=True, timeout=10).stdout
    except Exception:
        return None
    for line in found.splitlines():
        candidate = Path(line.strip())
        if candidate.suffix == ".app" and (candidate / "Contents" / "Info.plist").is_file():
            return candidate
    return None


def office_rows():
    """依赖检查里的 Office 两行，字段与 Windows 版相同。Word 固定不可用；note 供首页替换「未检测到 Word」的提示。"""
    powerpoint_ok = powerpoint_app() is not None
    return [
        {"name": "Microsoft Word 桌面版", "ok": False, "optional": True, "needed_for": "word",
         "detail": WORD_UNSUPPORTED, "note": WORD_UNSUPPORTED, "installable": False},
        {"name": "Microsoft PowerPoint 桌面版", "ok": powerpoint_ok, "optional": True, "needed_for": "ppt",
         "detail": "已安装，转换时验证可用性" if powerpoint_ok else "仅 .ppt/.pptx 需要；PDF 不受影响",
         "installable": False},
    ]


def kill_process_tree(pid):
    """结束 worker 及其子进程（如正在等 PowerPoint 的 osascript）。PowerPoint 本身不在进程树内，不受影响；
    worker 来不及做的 PowerPoint 收尾（关闭它打开的文稿、按归属退出、删临时副本）交给后台线程补做。"""
    try:
        subprocess.run(["pkill", "-KILL", "-P", str(pid)], capture_output=True, timeout=10)
    except Exception:
        pass
    try:
        os.kill(pid, signal.SIGKILL)
    except OSError:
        pass
    threading.Thread(target=_cleanup_powerpoint, daemon=True).start()


def _cleanup_powerpoint():
    # 等被结束的 osascript 发出的最后一个 AppleEvent 落定，再关文稿
    time.sleep(2)
    try:
        import mac_slides
        mac_slides.cleanup_orphans()
    except Exception:
        pass


def eta_path():
    """打包版的 ETA 系数文件；不写进 .app 包内（会破坏签名）。"""
    try:
        DATA_DIR.mkdir(parents=True, exist_ok=True)
    except OSError:
        pass
    return str(ETA_PATH)
