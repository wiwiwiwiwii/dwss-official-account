"""工作台的 Windows WebView2 窗口；转换子进程不加载界面依赖。"""
import importlib.util
import os
from pathlib import Path
import signal
import sys
import threading
import time

SHOW_TIMEOUT = 30      # 窗口须在这么多秒内显示出来（WebView2 冷启动慢的机器）
CONNECT_TIMEOUT = 8    # 窗口显示后页面须在这么多秒内连上服务，否则改开默认浏览器
EXIT_GRACE = 10        # 用户关窗后进程须在这么多秒内退出，否则强制结束（不留无窗口的后台进程）


def webview2_available() -> bool:
    if sys.platform != "win32":
        return False
    try:
        if importlib.util.find_spec("webview") is None:
            return False
        import winreg

        with winreg.OpenKey(winreg.HKEY_LOCAL_MACHINE,
                            r"SOFTWARE\Microsoft\NET Framework Setup\NDP\v4\Full") as key:
            release, _ = winreg.QueryValueEx(key, "Release")
        if int(release) < 394802:
            return False
        runtime = r"Microsoft\EdgeUpdate\Clients\{F3017226-FE2A-4295-8BDF-00C3A9A7E4C5}"
        for hive, path in ((winreg.HKEY_LOCAL_MACHINE, "SOFTWARE\\WOW6432Node\\" + runtime),
                           (winreg.HKEY_LOCAL_MACHINE, "SOFTWARE\\" + runtime),
                           (winreg.HKEY_CURRENT_USER, "Software\\" + runtime)):
            try:
                with winreg.OpenKey(hive, path) as key:
                    version, _ = winreg.QueryValueEx(key, "pv")
            except FileNotFoundError:
                continue
            parts = tuple(int(part) for part in str(version).split("."))
            if len(parts) == 4 and parts >= (86, 0, 622, 0):
                return True
    except Exception:
        return False
    return False


def _window_size():
    import ctypes
    from ctypes import wintypes

    area = wintypes.RECT()
    if not ctypes.windll.user32.SystemParametersInfoW(0x30, 0, ctypes.byref(area), 0):
        raise OSError("无法读取主屏工作区")
    return min(1180, area.right - area.left), min(920, area.bottom - area.top)


def _on_closing(app, owner=None):
    if app.closing or not app.operation.locked():
        return True
    import ctypes

    answer = ctypes.windll.user32.MessageBoxW(
        owner, "有报告正在转换，关闭将取消转换并退出。继续？", "报告转公众号", 0x34)
    if answer != 6:
        return False
    with app.lock:
        for job in app.jobs.values():
            if job["state"] != "done":
                job["cancel"] = True
    return True


def run_window(url, app, fallback=None, remote_debugging_port=None) -> bool:
    window = None
    sigint_handler = signal.getsignal(signal.SIGINT)
    connected = threading.Event()
    stopped = threading.Event()
    abandoned = threading.Event()
    user_closed = threading.Event()
    state_lock = threading.Lock()
    started = time.monotonic()

    def destroy_window():
        try:
            if window is None:
                return
            if window.events.shown.is_set():
                window.destroy()
            elif window.gui is not None:
                # destroy 的 shown 装饰器会等 20 秒，启动失败时直接清理原生窗口。
                window.gui.destroy_window(window.uid)
        except Exception:
            pass

    def schedule_destroy():
        threading.Thread(target=destroy_window, daemon=True).start()

    def abandon(reason):
        with state_lock:
            if abandoned.is_set() or user_closed.is_set():
                return
            app.window_failure = app.window_failure or reason
            abandoned.set()
        try:
            if fallback is not None:
                fallback()
        except Exception:
            pass
        finally:
            schedule_destroy()

    def watch_connection():
        shown_at = None
        try:
            while not stopped.is_set() and not user_closed.is_set() and not abandoned.is_set():
                with app.lock:
                    alive = bool(app.clients) or any(job.get("viewers") for job in app.jobs.values())
                now = time.monotonic()
                if window is not None and window.events.shown.is_set():
                    if alive:
                        with state_lock:
                            if not abandoned.is_set() and not user_closed.is_set():
                                connected.set()
                        return
                    shown_at = now if shown_at is None else shown_at
                    if now - shown_at >= CONNECT_TIMEOUT:
                        abandon(f"窗口显示后 {CONNECT_TIMEOUT} 秒内页面没有连上服务")
                        return
                elif now - started >= SHOW_TIMEOUT:
                    abandon(f"窗口 {SHOW_TIMEOUT} 秒内没有显示")
                    return
                stopped.wait(0.1)
        except Exception as exc:
            abandon(f"{type(exc).__name__}: {exc}")

    try:
        threading.Thread(target=watch_connection, daemon=True).start()
        import webview

        webview.settings["REMOTE_DEBUGGING_PORT"] = remote_debugging_port
        width, height = _window_size()
        window = webview.create_window("报告转公众号", url=url, width=width, height=height,
                                       min_size=(760, 560), text_select=True, background_color="#f4f6f1")

        def on_closing():
            if abandoned.is_set():
                return True
            try:
                owner = int(window.native.Handle.ToInt64())   # 确认框挂在主窗口上，不落到窗口后面
            except Exception:
                owner = None
            allowed = _on_closing(app, owner)
            if allowed:
                # 用户在页面连上之前关窗也是退出，不能当成窗口失败去开浏览器
                with state_lock:
                    if not abandoned.is_set():
                        user_closed.set()
            return allowed

        def on_shown():
            if abandoned.is_set():
                schedule_destroy()

        def on_closed():
            if user_closed.is_set() and not abandoned.is_set():
                watchdog = threading.Timer(EXIT_GRACE, os._exit, (0,))
                watchdog.daemon = True
                watchdog.start()
            elif not connected.is_set():
                abandon("窗口在页面连上服务之前关闭")

        window.events.closing += on_closing
        window.events.closed += on_closed
        window.events.shown += on_shown
        app.close_window = window.destroy
        if abandoned.is_set():
            schedule_destroy()
            return connected.is_set() or user_closed.is_set()

        icon = None if getattr(sys, "frozen", False) else str(Path(__file__).resolve().parent / "assets" / "app-icon.ico")
        webview.start(gui="edgechromium", private_mode=True, debug=False, icon=icon)
        if not connected.is_set() and not abandoned.is_set() and not user_closed.is_set():
            abandon("窗口在页面连上服务之前关闭")
        return connected.is_set() or user_closed.is_set()
    except Exception as exc:
        abandon(f"{type(exc).__name__}: {exc}")
        return connected.is_set() or user_closed.is_set()
    finally:
        stopped.set()
        app.close_window = None
        signal.signal(signal.SIGINT, sigint_handler)
