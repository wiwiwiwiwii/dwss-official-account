# 报告转公众号 · 维护说明

本文件随分发包提供（执行 `--export-maintenance <空目录>` 导出），面向接手维护的开发者或
AI agent。导出目录与开发工作区同布局：`src/`、`shell/`、`packaging/` 为完整源码，
`docs/wechat-mp-official/` 为公众号排版规范清单，`docs/contracts-v4.md` 为跨层接口契约，
`tests/wechat_compliance_check.py` 为离线合规检查脚本。

## 产品

跨平台本机工具（Windows x64 与 macOS arm64 统一代码库）：把东吴证券 2026 标准研报模板的
Word 报告（`.docx`/`.doc`）及 PDF / PPT 报告（`.pdf`/`.ppt`/`.pptx`）转换为可直接粘贴进
微信公众号编辑器的 HTML。PDF / PPT 逐页渲染为图片，标题取自首页。

桌面工作台由 Rust Tauri 2 原生窗口（Windows 为 Edge WebView2、macOS 为 WKWebView，
Windows 缺 WebView2 时自动回退系统默认浏览器）托管本机 Python 后端，提供原生文件拖放、
预览与原生富文本剪贴板复制。Windows 与 macOS 均支持 Word（`.docx`/`.doc`）、PDF、PPT、
PPTX：标准 `.docx` 点评与 PDF 不依赖 Office；Word 正文、周报、`.doc` 与文末三表需本机
Microsoft Word 桌面版（Windows 经 COM、macOS 经沙盒化 AppleScript）；`.ppt`/`.pptx`
需 Microsoft PowerPoint 桌面版；其余 Python 依赖全部随包内置。

## 架构与源码结构

| 目录 / 文件 | 责任 |
| --- | --- |
| `src/report_to_wechat/domain/` | 纯业务领域层（零 I/O、零外部框架、100% 行与分支覆盖）：版本解析、标题装配、任务策略与更新清单校验、公众号样式常量、ETA 模型、文末三表判据、自检对账、错误报告脱敏 |
| `src/report_to_wechat/app/` | 应用编排与契约层：`ports.py`（跨层协议与不可变模型）、`composition.py`（组合根，唯一允许读取 `sys.platform` 的模块）、`cli.py`、`worker_cli.py`、`http_server.py`、`workbench/`、`updater_service.py`、`maintenance.py`、`word_pipeline.py`、`slide_pipeline.py` |
| `src/report_to_wechat/adapters/` | 外部交互与平台适配层：`ooxml/`（ZIP 守卫、XML 探测、共享标题/摘要/目录读取、本地图表外链改写）、`image_render/`（表格/估值表/目录/周报标题背景与 `cascade_v2` 体积控制渲染）、`html_cleaner/`、`word_win_com/`、`word_mac_applescript/`、`ppt_win_com.py`、`ppt_mac_applescript.py`、`pdf_pdfium.py`、`platform_windows.py`、`platform_macos.py`、`window_browser.py`、`github_release.py` |
| `src/report_to_wechat/{web,configs,assets}/` | 工作台首页与结果页 HTML、摘要/深度正文/周报三套版式配置、内嵌图标与周报标题背景图 |
| `src/app.py`、`src/convert_worker.py` | 薄入口转发器，支持早分派 `--worker`（延迟导入）与直接源码运行 |
| `shell/` | Rust Tauri 2 原生桌面外壳：窗口生命周期、原生拖放（`WindowEvent::DragDrop`）、原生富文本剪贴板 IPC（`copy_rich_html`）、受管 Python 后端启动与 stdin EOF 退出、Windows 单文件 `R2WX0001` 载荷自解压、Ed25519 minisign 自更新与自动回滚 |
| `packaging/` | 跨平台构建元数据（`build_meta.py`）、macOS arm64 原生打包脚本（`packaging/macos/`）与 Windows x64 单文件打包脚本（`packaging/windows/`） |
| `tools/` | 工程质量门禁（`verify.py`、`check_size_limits.py`） |

## 核心不变量

- **严格分层与平台隔离**：模块依赖方向固定为 `app -> adapters -> domain`（`adapters` 仅可引用 `app.ports`）；`domain/` 禁止 I/O、时钟、随机数与第三方框架，维持 100% 行与分支覆盖；Python 代码中仅 `src/report_to_wechat/app/composition.py` 允许检测 `sys.platform`。
- **桌面外壳与本机安全边界**：打包运行由 Rust 外壳通过 `--shell-mode --ready-file <path>` 及管道 stdin 托管后端，父进程退出触发 stdin EOF 自动停机；本机 HTTP 服务仅监听 `127.0.0.1` 随机端口，全部接口默认拒绝并校验 `Host`、`Origin` 与会话令牌，`GET /result/<job>/<idx>` 固定返回 `Cache-Control: no-store`。
- **原生拖放与原生剪贴板 IPC**：桌面外壳通过 `WindowEvent::DragDrop` 接收真实本地路径，通过 `copy_rich_html` IPC 将富文本 HTML 与纯文本直接写入系统剪贴板；浏览器模式回退异步剪贴板与 `copy` 事件。结果页控件与提示不进入复制内容，复制标题仅写纯文本。
- **Ed25519 minisign 自更新**：后台检查 GitHub Release 清单后，外壳使用内置 Ed25519 公钥校验 `.minisig` 签名，对独占快照复验字节数、SHA-256 与平台可执行头（Windows PE + `R2WX0001` 载荷 / macOS arm64 Mach-O 与 `Info.plist`），经原子空闲停机、同卷 `.old` 替换与 `--update-handoff` 双向握手完成切换；新版本启动超时或提前退出时自动回滚并重启旧版；验签失败、缺平台资产或目标目录只读时回退打开 Release 页面且不改动现有安装。
- **ETA 持久化**：本机性能系数 `k` 持久化于应用数据目录 `eta-k.json`（Windows `%LOCALAPPDATA%\报告转公众号\eta-k.json`，macOS `~/Library/Application Support/报告转公众号/eta-k.json`），文件携带工作量 `model_version`，版本不匹配自动弃用旧系数。
- **Word 与 PowerPoint 归属与只读源文件**：源报告始终只读，转换在私有临时副本上进行。Word 转换使用独立禁用宏实例，用完关闭且绝不结束用户已打开的 Word；正文导出前在副本中把本地图表改写为不自动更新的外部链接（`adapters/ooxml/chart_relink.py`），命中守卫或失败自动回退原副本。PowerPoint 按单实例归属规则处理：共用用户实例时仅关闭本程序打开的文稿并恢复宏安全与警告设置，绝不退出；仅对确认由本程序拉起且无可见主窗口的实例执行退出或清理。
- **模式组合与容错原则**：摘要在前、正文或周报在后合并输出，正文与周报互斥；PDF / PPT 固定走逐页图片管线。辅助步骤（关闭文档、清理临时目录、自检、元数据、目录图）出错仅输出 `[warn]` 并继续；正文单块或幻灯片单页渲染失败留空或跳过并报警；只转摘要时摘要缺失、正文/周报整体导出失败或成品为空时必须失败。
- 摘要优先读取内容控件。无控件时，若命中“投资要点”等配置标题，必须由 Word 用书签或段落计数确定物理首页，再从标题开始提取。首个手动分页符可能位于后续页。未命中标题时，直接提取仅接受首节内边界明确的问题列表、带证券代码和风险提示的封面或旧版投价报告公司简介。只有书签或段落计数限定了首页范围，才允许根据相邻项目符号推断起点。Windows 探测首页书签前执行分页。目录只有在全部条目均为模板示例且与正文大纲零重合时才使用正文标题替代。
- macOS 导出网页时，宿主先检查资源路径、符号链接和沙盒边界。根目录缺少 `missing.gif` 时，`exported_html.py` 只从工作副本移除带浮动定位的占位图。警告列出唯一匹配的标注文字，并报告未匹配到文字的图形数量。内联图片保留在网页中，由清洗器按失败块报告。
- 单行单格题注表只有一个非空段落或符合连续编号合并规则时，才将题注附到紧邻的无题注数据表。
- Windows PowerPoint 禁用宏后先调用 `Presentations.Open`。常规打开抛出异常时，`ppt_win_open.py` 在同一实例中调用可用的 `Open2007` 只读、隐藏窗口修复一次。导出器在确认 PDF 非空后记录修复警告。两次打开均失败时，错误报告保留两次失败原因。
- **公众号排版合规**：改动清洗器、图片渲染器、组装逻辑或复制逻辑前后，对照 `docs/wechat-mp-official/checklist.md` 并对成品运行 `python3 tests/wechat_compliance_check.py <成品.html>`（FAIL 须为 0）；字体仅声明平台默认字体栈（`WECHAT_FONT_FAMILY`）。

## 维护包内可做的检查

导出维护包不含私有报告样本、已验收快照与完整测试集。可在导出目录内执行：

- 使用 `python3 src/convert_worker.py --source <报告.docx> --modes summary,body --toc --output out.html` 转换自有样本，再运行 `python3 tests/wechat_compliance_check.py out.html`，确认 FAIL 为 0。
- 在结果页点击「复制正文」，将剪贴板 HTML 原样存为文件（不外包 `<body>`），同样运行合规检查脚本。
- 开发工作区另有完整单元测试、跨平台构建验证与样本比对门禁。

## 验证与构建命令

在项目根目录执行：

```bash
# Python 完整 Clean Code 门禁（格式化、lint、mypy、体积/复杂度、分层、vulture、gitleaks、pytest、domain 100% 覆盖）
python3 tools/verify.py

# Rust 桌面外壳测试与静态检查
cargo test --manifest-path shell/Cargo.toml
cargo clippy --manifest-path shell/Cargo.toml --all-targets -- -D warnings

# 源码运行工作台（可选 --browser 或 --no-browser）
python3 src/app.py
```

原生打包命令（构建缓存与临时产物默认落盘于工作区外部目录）：

```bash
# macOS arm64（生成 .app / .zip / .dmg 与更新清单片段）
bash packaging/macos/build_mac.sh
```

```powershell
# Windows x64（首次带 -Prepare 拉取离线 Python 3.12 嵌入包与 wheel，后续离线重建省略 -Prepare）
pwsh -NoLogo -NoProfile -File packaging/windows/build.ps1 -Prepare
```

## 版本

- 版本号唯一来源为 `src/report_to_wechat/__init__.py` 的 `APP_VERSION`（`packaging/build_meta.py` 与 `shell/build.rs` 自动读取）。
- 功能更新递增次版本，缺陷修复递增补丁版本，架构变化递增主版本；高位递增时低位归零。
- 验收轮次以 `vX.Y.Z beta N` 交付，用户验收通过后去掉 beta 后缀正式发布。
- 公开分发仓库：`wiwiwiwiwii/dwss-official-account`（MIT），签名更新清单与各平台构建产物作为 Release 附件分发。

## 公众号排版规范

- 权威来源：微信开发者文档「内容排版规范」
  https://developers.weixin.qq.com/doc/subscription/guide/product/plugin_spec.html ，
  其检测规则以官方仓库 https://github.com/wechatjs/verify-article-structure-spec 的
  `verify_article_structure.md` 为准（随包附原文与 MIT 许可）。
- 规范更新时重新抓取两处并逐节比对，同步 `docs/wechat-mp-official/checklist.md` 与 `tests/wechat_compliance_check.py`。
