import os
import re
import sys
from pathlib import Path

from PyInstaller.utils.win32.versioninfo import (FixedFileInfo, StringFileInfo, StringStruct, StringTable,
                                                 VarFileInfo, VarStruct, VSVersionInfo)

root = Path(SPECPATH)
workspace = root.parent
sys.path.insert(0, str(root))
from maintenance import BUNDLE_FILES, SOURCE_SKIP, mac_bundle_files  # noqa: E402

app_version = re.search(r'APP_VERSION = "([^"]+)"', (root / "app.py").read_text(encoding="utf-8")).group(1)
numbers = tuple(int(n) for n in re.match(r"v(\d+)\.(\d+)\.(\d+)", app_version).groups()) + (0,)
exe_name = os.environ.get("WORKBENCH_EXE_NAME", "报告转公众号")

# 维护包：与工作区同布局收进 maintenance/，供 --export-maintenance 导出
maintenance_datas = [(str(path), str(Path("maintenance/src") / path.relative_to(root).parent))
                     for path in sorted(root.rglob("*"))
                     if path.is_file() and not SOURCE_SKIP.intersection(path.relative_to(root).parts)]
maintenance_datas += [(str(workspace / rel), str(Path("maintenance") / Path(rel).parent)) for rel in BUNDLE_FILES + tuple(mac_bundle_files())]

version_info = VSVersionInfo(
    ffi=FixedFileInfo(filevers=numbers, prodvers=numbers),
    kids=[StringFileInfo([StringTable("080404b0", [
        StringStruct("ProductName", "报告转公众号"),
        StringStruct("FileDescription", "报告转公众号：Word、PDF、PPT 研报转公众号文章"),
        StringStruct("ProductVersion", app_version),
        StringStruct("FileVersion", app_version),
        StringStruct("OriginalFilename", exe_name + ".exe"),
        StringStruct("LegalCopyright", "Copyright (c) 2026 wiwiwiwiwii · MIT License"),
        StringStruct("Comments", "命令行：--help 查看用法；--export-maintenance <空目录> 导出源码与维护文档"),
    ])]), VarFileInfo([VarStruct("Translation", [0x0804, 1200])])],
)

a = Analysis(
    [str(root / "app.py")],
    pathex=[str(root)],
    binaries=[],
    datas=[(str(root / "web"), "web"), (str(root / "configs"), "configs"), (str(root / "assets"), "assets")]
          + maintenance_datas,
    hiddenimports=["convert_worker", "converter", "slides", "chart_relink", "table_image", "toc_image", "valuation_table_image", "weekly_heading_bg", "maintenance", "win32com.client", "pythoncom", "pywintypes", "docx", "PIL.Image", "bs4", "pypdfium2", "pypdfium2_raw",
                   "window", "webview", "webview.platforms.winforms", "webview.platforms.edgechromium", "clr", "clr_loader"],
    hookspath=[],
    hooksconfig={},
    runtime_hooks=[],
    excludes=["matplotlib", "numpy", "pandas", "scipy", "IPython", "pytest", "tkinter", "PIL.ImageTk", "win32ui",
              "webview.platforms.mshtml", "webview.platforms.cef", "webview.platforms.qt", "webview.platforms.gtk",
              "webview.platforms.cocoa", "webview.platforms.android",
              "cryptography",    # pywebview 只在 ssl=True 时用它生成自签证书；本程序走 http 的 127.0.0.1
              "setuptools",      # cffi 只在编译扩展时调用；clr_loader 走 ABI 模式，不编译
              "jinja2",          # bottle 只在模板渲染时调用；本程序的页面由 app.py 自己的 HTTP 服务提供
              "unittest", "doctest", "pdb", "pydoc_data"],   # 开发调试用的标准库，运行路径不调用
    noarchive=False,
)

def keep_webview_asset(entry):
    path = entry[0].replace("\\", "/").lower()
    if not path.startswith("webview/lib/"):
        return True
    # runtimes 下三种架构的目录 pywebview 启动时逐个查找（edgechromium.py），缺一个就起不来，不能删
    name = path.split("/")[-1]
    return not (name.startswith("webbrowserinterop.") or (name.endswith(".jar") and "android" in name))

a.datas = [entry for entry in a.datas if keep_webview_asset(entry)]
a.binaries = [entry for entry in a.binaries if keep_webview_asset(entry)]

pyz = PYZ(a.pure)
exe = EXE(
    pyz, a.scripts, a.binaries, a.datas,
    [], name=exe_name, debug=False, bootloader_ignore_signals=False,
    strip=False, upx=False, console=False, icon=str(root / "assets" / "app-icon.ico"),
    disable_windowed_traceback=False, version=version_info,
)
