# 报告转公众号

跨平台本机工具（Windows x64 与 macOS arm64 统一代码库）：把券商研究报告（Word，或 PDF / PPT）转成可直接粘贴进微信公众号编辑器的 HTML。内置 Rust + Tauri 2 原生桌面窗口与 Python 3.12 运行时，双击即用，转换与预览全部在本机完成。

## 下载

前往 [Releases](https://github.com/wiwiwiwiwii/dwss-official-account/releases/latest) 下载对应平台的正式安装包（页面附带各产物 SHA-256 校验值与 Ed25519 签名更新清单）：

- **Windows x64**：下载 `dwss-official-account.exe`（可自行改名为「报告转公众号.exe」），单文件自解压，放在任意位置双击运行。
- **macOS arm64（Apple Silicon）**：下载 `dwss-official-account-v4.0.0-macos-arm64.dmg`，打开后将应用拖入「应用程序」即可（`dwss-official-account-v4.0.0-macos-arm64.zip` 供应用内自动更新及命令行解压使用）。

程序已内置 Python 3.12 运行时与全部第三方库，无需另装 Python。按报告格式需要：

- **标准 `.docx` 点评（含摘要控件）与 `.pdf`**：无需安装 Office。
- **Word 正文、周报、`.doc` 与文末盈利预测三表**：本机已安装并可正常打开的 Microsoft Word 桌面版（Windows 或 macOS）。
- **`.ppt` / `.pptx`**：本机 Microsoft PowerPoint 桌面版（Windows 或 macOS，先另存为 PDF 再逐页转图）。

## 用法

1. 打开程序，工作台在原生桌面窗口中启动（Windows 使用系统自带 Edge WebView2，macOS 使用 WKWebView；Windows 缺失 WebView2 或窗口超时时自动回退系统默认浏览器，也可传 `--browser` 直接用浏览器打开）。
2. 拖入或选择报告，选择报告类型（默认「自动」逐份识别），点击「生成微信文章」。
3. 转换完成后在结果页点击「复制正文」，直接粘贴进微信公众号图文编辑器；标题可在页面上直接修改，「复制标题」仅写入纯文本。

也可以把报告文件直接拖到应用图标上，按记忆中的设置直接开始转换。

### 核心约定

- **Word 报告**：提取框架按文档结构判定，标题类型按封面页眉措辞判定，两者分开识别。非标准模板的普通 Word 文档自动走普通正文兜底导出（不生成目录并在结果页提示）。
- **PDF / PPT 报告**：逐页渲染为图片，标题取自首页；PPT 隐藏幻灯片不输出。Windows 下常规打开受损 `.pptx` 失败时自动以只读修复模式重试一次。
- **输出文末盈利预测三表**：默认不勾选；深度报告默认省略文末「XX三大财务预测表」区块，勾选则保留；点评报告勾选后把该区块附在摘要之后。
- **成品体积控制**：按公众号编辑器 10 MB 正文上限控制体积（目标 9 MB）。PDF/PPT 默认采用四级自适应画质编码，超 9 MB 按分辨率阶梯重渲；Word 未超 9 MB 保持原图不变，超 9 MB 从大到小逐张重压。
- **预计完成时间（ETA）与自检**：转换中按平台校准模型与本机历史系数显示预计完成时间与进度条；含正文的 Word 转换执行图表题注与正文包络自检，`.pptx` 执行可见页数自检。
- **单块容错与脱敏错误报告**：正文单块或幻灯片单页转换失败时留空/跳过并在红条点名，其余内容照常输出；转换失败时可一键复制脱敏错误报告（不含报告正文与本机路径）。
- **批量限制**：同批最多 30 份，单份最多 100 MB。

## 隐私、网络与自动更新

- 文档全部在本机处理，绝不上传任何云端服务。
- 程序唯一的网络请求是向本项目 GitHub Release 检查更新（按 24 小时节流，仅拉取签名更新清单，不含任何文档或本机数据）。
- 检测到新版本时，支持在应用内一键下载更新：使用内置 Ed25519 公钥校验 `update-manifest.json.minisig` 签名、复验安装包 SHA-256 与二进制格式、空闲停机后原子替换并在新版启动异常时自动回滚旧版。传入 `--no-update-check` 可关闭启动更新检查。

## 命令行与维护包

可执行程序支持以下命令行参数：

- `--help` / `-h` / `/?`：打印帮助信息。
- `--version` / `-V`：打印版本号。
- `--browser` / `--no-browser`：强制使用默认浏览器或仅启动本机服务。
- `--no-update-check`：跳过启动自动更新检查。
- `--export-maintenance <空目录>`：导出本版干净源码、构建脚本、`MAINTAINING.md`、`docs/contracts-v4.md`、`docs/wechat-mp-official/` 与离线合规检查脚本 `tests/wechat_compliance_check.py`。

## 从源码运行与构建

```bash
# 运行本机工作台（需要 Python 3.12）
python3 src/app.py
```

```bash
# macOS arm64 原生打包（生成 .app / .zip / .dmg 与更新清单片段）
bash packaging/macos/build_mac.sh
```

```powershell
# Windows x64 单文件打包（首次加 -Prepare 拉取离线 Python 3.12 嵌入包与 wheel）
pwsh -NoLogo -NoProfile -File packaging/windows/build.ps1 -Prepare
```

更多架构说明、契约与校验方式见 `MAINTAINING.md`、`docs/architecture.md` 与 `docs/contracts-v4.md`。

## 已知边界

- Word 深度/周报提取依赖标准研报模板控件与【正文】标题样式，非标准模板文档按普通正文兜底导出；发布前建议在微信公众号后台核对排版。
- PDF / PPT 报告按页成图，成品内文字不可编辑；源图本身模糊无法恢复清晰度。
- 安装包未做商业代码签名与 Apple 公证：Windows 首次运行如遇 SmartScreen 提示请选择「仍要运行」；macOS 首次运行可在「系统设置 → 隐私与安全性」中允许打开，并在首次调用 Word / PowerPoint 时允许自动化控制权限。

## 许可

[MIT](LICENSE)
