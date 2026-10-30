import os
import re
import sys
from pathlib import Path

mac_root = Path(SPECPATH)
workspace = mac_root.parent
root = workspace / "src"
sys.dont_write_bytecode = True
sys.path.insert(0, str(root))
from maintenance import BUNDLE_FILES, SOURCE_SKIP

app_version = re.search(r'APP_VERSION = "([^"]+)"', (root / "app.py").read_text(encoding="utf-8")).group(1)
numeric_version = re.match(r"v(\d+\.\d+\.\d+)", app_version).group(1)
app_name = os.environ.get("WORKBENCH_APP_NAME", "报告转公众号")
icon_path = Path(os.environ.get("WORKBENCH_ICNS", ""))
icon_options = {"icon": str(icon_path)} if icon_path.is_file() else {"icon": None}

maintenance_datas = [(str(path), str(Path("maintenance/src") / path.relative_to(root).parent))
                     for path in sorted(root.rglob("*"))
                     if path.is_file() and not SOURCE_SKIP.intersection(path.relative_to(root).parts)]
maintenance_datas += [(str(workspace / rel), str(Path("maintenance") / Path(rel).parent)) for rel in BUNDLE_FILES]
# 维护包同时带上 Mac 专属源码与构建脚本：导出后 src/ 里的 darwin 分支能找到 mac/，也能重建 Mac 版
maintenance_datas += [(str(path), "maintenance/mac") for path in sorted(mac_root.iterdir())
                      if path.is_file() and (path.suffix in (".py", ".spec", ".sh") or path.name in ("README-mac.md", "shared-changes.md"))]
maintenance_datas += [(str(path), "maintenance/mac/tests") for path in sorted((mac_root / "tests").glob("*.py"))]

a = Analysis(
    [str(root / "app.py")],
    pathex=[str(root), str(mac_root)],
    binaries=[],
    datas=[(str(root / "web"), "web"), (str(root / "configs"), "configs"), (str(root / "assets"), "assets")]
          + maintenance_datas,
    hiddenimports=["convert_worker", "converter", "slides", "chart_relink", "table_image", "toc_image",
                   "valuation_table_image", "maintenance", "docx", "PIL.Image", "bs4", "pypdfium2",
                   "pypdfium2_raw", "window", "mac_platform", "mac_slides"],
    hookspath=[],
    hooksconfig={},
    runtime_hooks=[],
    excludes=["matplotlib", "numpy", "pandas", "scipy", "IPython", "pytest", "tkinter", "PIL.ImageTk",
              "win32ui", "win32com", "pythoncom", "pywintypes", "clr", "clr_loader", "webview", "objc"],
    noarchive=False,
)

pyz = PYZ(a.pure)
exe = EXE(
    pyz, a.scripts, [],
    exclude_binaries=True, name=app_name, debug=False, bootloader_ignore_signals=False,
    strip=False, upx=False, console=False, disable_windowed_traceback=False,
    target_arch="arm64", **icon_options,
)
coll = COLLECT(exe, a.binaries, a.datas, strip=False, upx=False, name=app_name)
app = BUNDLE(
    coll, name=app_name + ".app", bundle_identifier="local.wiwiwiwiwii.report-to-wechat",
    info_plist={
        "CFBundleIdentifier": "local.wiwiwiwiwii.report-to-wechat",
        "CFBundleShortVersionString": numeric_version,
        "CFBundleVersion": numeric_version,
        "NSAppleEventsUsageDescription": "用于调用 Microsoft PowerPoint 把 .ppt/.pptx 导出为 PDF",
        "NSHighResolutionCapable": True,
        "LSMinimumSystemVersion": "12.0",
    },
    **icon_options,
)
