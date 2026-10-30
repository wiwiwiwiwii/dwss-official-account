# 报告转公众号 · Mac 版

与 Windows 版共用 `src/` 的全部代码与版本号（`src/app.py` 的 `APP_VERSION`）。本目录只放 Mac 专属资产。

## 支持范围

| 格式 | Mac 版 | 说明 |
| --- | --- | --- |
| .pdf | 支持 | 与 Windows 版同一条 pdfium 逐页图片管线 |
| .ppt/.pptx | 支持 | 需要 Microsoft PowerPoint for Mac；隐藏的幻灯片不导出 |
| .doc/.docx | 不支持 | 转换核心依赖 Windows 版 Word 的自动化接口；首页对应入口置灰 |

## 使用

1. 解压 `release/报告转公众号v<版本>.zip`，得到 `.app`。
2. 首次打开：在访达里右键 → 打开（本程序未经 Apple 公证，只做了本机签名）。
3. 工作台在默认浏览器中打开，用法与 Windows 版相同。
4. 首次转 .ppt/.pptx 时，macOS 会询问是否允许本程序控制 Microsoft PowerPoint，点「允许」。
   点了「不允许」之后，到「系统设置 → 隐私与安全性 → 自动化」里打开本程序下的 Microsoft PowerPoint 开关。
   每次重新构建的 .app 签名不同，系统可能再问一次。

转换 PPT 时 PowerPoint 会短暂出现：本程序把报告复制进 PowerPoint 自己的沙盒目录后打开、导出 PDF，源文件不交给 PowerPoint。
PowerPoint 原本没开，转完且没有别的文稿时自动退出；原本开着，只关闭本程序打开的那一份。
文件损坏时 PowerPoint 会弹出「修复演示文稿」提示，这份报告转换失败，请在 PowerPoint 里点「取消」。

把文件拖到 .app 图标上不会自动开始转换，请在工作台页面里拖入或选择文件。

设置与预估时间的本机系数保存在 `~/Library/Application Support/报告转公众号/`。

## 文件

| 文件 | 作用 |
| --- | --- |
| `mac_platform.py` | Office 检测、结束 worker、设置与系数文件位置 |
| `mac_slides.py` | PowerPoint for Mac 经 AppleScript 导出 PDF（`slides._export_in_thread` 的 Mac 实现） |
| `shared-changes.md` | `src/` 里为 Mac 加的平台分支（由主线维护） |
| `workbench-mac.spec`、`build_mac.sh`、`build_support.py` | PyInstaller 打包为 `.app` |
| `tests/` | Mac 模块单元测试 |
| `STATUS-mac.md` | 当前状态与验证记录 |

## 构建（在工作区根目录）

```bash
./mac/build_mac.sh --install-dependencies
```

首次需带 `--install-dependencies`（在 `mac/.build-venv` 建构建环境，去掉 pywin32、pywebview、pythonnet、clr_loader 等 Windows 专属包），
之后直接运行 `./mac/build_mac.sh`。产物按 `APP_VERSION` 命名（`v3.0.0 beta 8` → `报告转公众号v3_0_beta8`），
写到 `mac/release/` 下的 `.app` 与同名 `.zip`（arm64，ad-hoc 签名），并打印 SHA256。

## 测试

```bash
python -m unittest discover -s mac/tests -p 'test_*.py'
```

单元测试模拟了 osascript，不启动 PowerPoint。实机检查：源码运行 `python src/app.py`，转一份 PDF 与一份含隐藏页的 .pptx。
