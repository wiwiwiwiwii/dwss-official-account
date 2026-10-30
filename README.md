# 报告转公众号

Windows 本机小工具：把券商研究报告（Word，或 PDF / PPT）转成可直接粘贴进微信公众号编辑器的
HTML。单文件 EXE，双击即用，转换和预览都在本机完成。

## 下载

到 [Releases](https://github.com/wiwiwiwiwii/dwss-official-account/releases/latest)
下载 `dwss-official-account.exe`（GitHub 附件名只能用英文，可自行改名为「报告转公众号.exe」），放在任意位置
双击运行。页面上会列出该版本的 SHA256，可自行核对。

程序本身不需要另装 Python 或任何库。按报告格式需要：

- Word 报告：本机已安装并可正常打开的 Microsoft Word 桌面版。
- .ppt / .pptx：Microsoft PowerPoint 桌面版（先另存为 PDF 再转）。
- PDF：不需要 Office。

## 用法

1. 双击 EXE，工作台在程序自己的窗口里打开。
2. 拖入或选择报告，选报告类型（默认「自动」逐份识别），点「生成微信文章」。
3. 转换完成后在结果页点「复制正文」，到公众号编辑器里粘贴；标题可在页面上直接改，
   「复制标题」只写纯文本。

也可以把报告文件直接拖到 EXE 图标上，按记忆中的设置直接开始转换。

窗口用 Windows 10/11 自带的 Edge WebView2 内核，不依赖默认浏览器。本机缺 WebView2 Runtime 或
.NET Framework 4.6.2，或窗口没能正常打开时，程序自动改用系统默认浏览器（Chrome、Edge、Firefox 都可用；
360、QQ 等双核浏览器会自动使用极速内核）。用 `--browser` 启动可直接用默认浏览器。

几条约定：

- Word 报告：提取框架看文档结构，标题类型看封面页眉措辞，两者分开判定。
- PDF / PPT 报告：逐页转成图片，标题取自首页；PPT 的隐藏页不输出。
- 「输出文末盈利预测三表」默认不勾选：深度报告默认省略文末的「XX三大财务预测表」区块
  （标题段、表格图与数据来源），勾选则保留；点评报告勾选后把该区块附在摘要之后。
- 成品按公众号编辑器 10 MB 的正文上限控制体积：超过 9 MB 时自动压缩图片，结果页显示成品大小。
- 含正文的转换会做图表与文字自检，结果显示在正文框顶端的信息条里。
- 某一块内容（段落、表格或图片）转换出错时，该处只留一个空行、其余照常输出，信息条用红色写明 Word 页码、章节（表格或图片另报图表序号），请对照原文补上。
- 转换失败时，信息条写明可能原因；点「复制错误报告」即可把已脱敏、不含报告内容的报告粘贴给开发者。
- 同批最多 30 份，单份最多 100 MB。
- 关闭窗口即退出；转换进行中关窗会先确认，确认后取消转换再退出。用浏览器打开时，关闭标签页后
  工作台约 90 秒自动退出；「关闭工作台」按钮立即退出。

## 隐私与网络

文档只在本机处理，不上传任何云端服务。程序唯一的网络请求是启动时向 GitHub 查一次本项目
的最新 Release：只发版本号、不含任何文档内容，超时 3 秒，失败静默；有新版本时页面左上角
出现下载链接。用 `--no-update-check` 启动可关闭这次查询。程序不会自动替换自身。

## 从源码运行 / 构建

```powershell
python src/app.py
```

```powershell
pwsh -NoLogo -NoProfile -File src/build.ps1 -InstallDependencies
```

构建产物按 `src/app.py` 的 `APP_VERSION` 命名（`v3.0.0` → `release/报告转公众号v3_0.exe`），脚本会同时复制到
仓库根目录并打印两处哈希。构建依赖装在上级目录的 `.build-venv`，不改动系统 Python。
EXE 内嵌一份维护包：`<exe> --help` 查看命令行用法，`<exe> --export-maintenance <空目录>` 导出本版源码与
`MAINTAINING.md`（维护说明，从这里开始读）。仓库根目录的 `MAINTAINING.md`、`docs/wechat-mp-official/`
（公众号排版规范清单与官方检测规则）、`tests/wechat_compliance_check.py`（离线合规检查）和 `mac/`
（Mac 版专属源码与构建脚本，见 `mac/README-mac.md`）就是这份维护包的内容，构建时会被打进 EXE。
Mac 版尚在测试，Release 只附 Windows 程序。

## 已知边界

- Word 报告依赖标准研报模板的控件与正文标题样式；换模板需人工核对提取范围。
- PDF / PPT 报告按页成图，成品里的文字不可编辑。
- 源图本身模糊时转换无法恢复细节，发布前仍需核对公众号里的图表与排版。
- 没有代码签名，首次运行 Windows SmartScreen 可能提示，选择「仍要运行」即可。

## 许可

[MIT](LICENSE)
