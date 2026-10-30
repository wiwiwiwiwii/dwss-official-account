# Mac 版需要的共用代码改动

由主线会话落到 `src/`。所有分支都以 `sys.platform == "darwin"` 为条件，其余平台走原代码路径，Windows 行为不变。
Mac 实现在 `mac/mac_platform.py`、`mac/mac_slides.py`；源码运行时经 `sys.path` 从 `mac/` 导入，打包版由
`mac/workbench-mac.spec` 打进包内（`pathex` 含 `mac/`，`hiddenimports` 列出两个模块）。

## src/app.py

### 1. 导入 Mac 模块

位置：`import maintenance` 之后。

```python
if sys.platform == "darwin":
    # Mac 专属实现在工作区的 mac/；打包版由 mac/workbench-mac.spec 打进包内
    sys.path.insert(0, str(Path(__file__).resolve().parent.parent / "mac"))
    import mac_platform
```

### 2. 依赖清单不列 pywin32

位置：`PACKAGES = {...}` 定义之后。

```python
if sys.platform == "darwin":
    del PACKAGES["pywin32"]
```

### 3. 设置文件位置

位置：`SETTINGS_PATH = ...` 定义之后。Mac 没有 `APPDATA`，原路径会落进系统临时目录。

```python
if sys.platform == "darwin":
    SETTINGS_PATH = mac_platform.SETTINGS_PATH
```

`LEGACY_ETA_PATH` 由 `SETTINGS_PATH` 派生，启动时删除的 `eta.json` 在 Mac 上不存在；Mac 的系数文件叫 `eta-k.json`，不受影响。

### 4. `kill_process_tree(pid)`

函数体第一行插入（Mac 没有 `taskkill`；取消、超时时结束 worker 要用）：

```python
    if sys.platform == "darwin":
        return mac_platform.kill_process_tree(pid)
```

### 5. `reap_word_instance(marker_token)`

函数体第一行插入（Mac 不转 Word；否则取消时后台线程在 `ctypes.windll` 上抛 AttributeError）：

```python
    if sys.platform == "darwin":
        return
```

### 6. `Workbench.check_dependencies`

把检测 Word（`winreg` 读 `Word.Application\CLSID`）和 PowerPoint（`PowerPoint.Application\CLSID`）并各 `rows.append` 一行的两段，
整体放进 `else`（原代码一字不改）：

```python
        if sys.platform == "darwin":
            rows += mac_platform.office_rows()
        else:
            <原 Word 检测与 rows.append>
            <原 PowerPoint 检测与 rows.append>
```

`mac_platform.office_rows()` 返回的两行字段与 Windows 相同（`name`、`ok`、`optional`、`needed_for`、`detail`、`installable`）。
Word 行固定 `ok=False`，另带 `note`：「Mac 版暂不支持 Word 报告（依赖 Windows 版 Word 的自动化接口）」，供首页替换「未检测到 Word」的提示（见 index.html）。
PowerPoint 行按本机有没有 `Microsoft PowerPoint.app` 判定。

### 7. `eta_stream_path()`

`if not getattr(sys, "frozen", False): return None` 之后插入（`sys.executable + ":eta"` 在 Mac 上会在 .app 包内生成文件、破坏签名）：

```python
    if sys.platform == "darwin":
        return mac_platform.eta_path()
```

### 8. `FAILURE_HINTS`

位置：`FAILURE_HINTS = (...)` 定义之后。两条只在 Mac 出现：首次转 .ppt/.pptx 时用户拒绝了自动化授权；Word 文件经命令行
或 API 绕过首页的置灰进到 worker 时，原报错是「缺少依赖包：pywin32…安装缺失依赖」，会误导用户去装依赖。

```python
if sys.platform == "darwin":
    FAILURE_HINTS = (
        (re.compile(r"macOS 未允许本程序控制 Microsoft PowerPoint"),
         "macOS 未允许本程序控制 PowerPoint：请在「系统设置 → 隐私与安全性 → 自动化」里打开本程序下的 Microsoft PowerPoint 开关后重试。"),
        (re.compile(r"缺少依赖包：pywin32"), mac_platform.WORD_UNSUPPORTED + "，请用 Windows 版转换 Word 报告。"),
    ) + FAILURE_HINTS
```

## src/slides.py

### 9. PowerPoint 导出改用 Mac 实现

`import sys` 加进模块顶部的导入；在 `def _export_in_thread(...)` 整个函数定义之后插入：

```python
if sys.platform == "darwin":
    # PowerPoint for Mac 经 AppleScript 导出；签名与 outcome 约定同上
    sys.path.insert(0, str(Path(__file__).resolve().parent.parent / "mac"))
    from mac_slides import export_in_thread as _export_in_thread  # noqa: E402,F811
```

`export_pdf` 在调用时按名字取 `_export_in_thread`，原有的加密与页数预检、导出期限、关闭宽限都照常生效。
Mac 导出器不上报 `[pptpid]` / `[pptquit]`，工作台的 PowerPoint 进程收尾（`tasklist` 系列）在 Mac 上不会被走到。

## src/web/index.html

### 10. Word 行带 `note` 时用它替换固定提示

- `renderDependencies` 里：`missing.map(item => notes[item.needed_for])` 改为 `missing.map(item => item.note || notes[item.needed_for])`。
- 同函数里决定展开明细的 `missing.some(item => item.needed_for === 'word')` 改为
  `missing.some(item => item.needed_for === 'word' && !item.note)`：Mac 上 Word 不可用不是安装问题，不展开安装指引。
- 添加文件被拒时的 `'未检测到 Word，不能添加 .doc/.docx'`，以及提交前提示里的 `未检测到 ${…}，无法转换其中的…`：
  Word 行有 `note` 时改为显示 `note`。

### 11. 粘贴路径接受 Mac 绝对路径

`addPath` 里判断绝对路径的 `/^(?:[a-z]:[\\/]|\\\\)/i.test(path)`，在 Mac（与 ⌘C 同一个 `navigator.platform` 判断）上另接受以 `/` 开头的路径：

```js
const absolute = /^(?:[a-z]:[\\/]|\\\\)/i.test(path) || (isMac && path.startsWith('/'));
```

`isMac` 沿用结果页判断 ⌘C 的写法。服务端 `api/jobs` 已接受 POSIX 绝对路径（实测）。

## src/app.py（续）

### 12. 错误报告脱敏覆盖 Mac 路径

位置：`QUOTED_PATH_RE = ...` 定义之后。错误报告标着「已脱敏，可直接转发」，Mac 的堆栈与 PowerPoint 报错里是 `/Users/<账户>/…` 形式的路径。

```python
if sys.platform == "darwin":
    # Mac 路径：/Users/<账户>/…、外接盘 /Volumes/…、临时目录 /private/…、/var/…、/tmp/…
    PATH_RE = re.compile(PATH_RE.pattern + r"|/(?:Users|Volumes|private|var|tmp)/" + _PATH_CHARS + "*")
    QUOTED_PATH_RE = re.compile(r"(?P<q>[\"'])(?:(?:\\\\\?\\)?(?:[A-Za-z]:[\\/]|\\\\)|/(?:Users|Volumes|private|var|tmp)/)"
                                r"(?:(?!(?P=q))[^\r\n])*(?P=q)")
```

已用这两条正则核对：带引号的堆栈路径、PowerPoint 报错里的沙盒容器路径、`/Volumes` 下含空格与中文的路径、`/var/folders` 临时路径都替换成 `<本机路径>`，Windows 路径照旧替换。

## 不改的部分（已核对）

- `environment_lines`、启动失败与拖入提示的 `MessageBoxW` 已有 `os.name == "nt"` 判断。
- `process_alive`、`accessible_path` 已兼容非 Windows。
- `window.py` 的 `webview2_available()` 在非 Windows 返回 False，Mac 版用默认浏览器打开工作台。
- 表格转图的 Windows 字体路径只在 Word 管线用到，Mac 不走。

## 窗口

本轮 Mac 版沿用默认浏览器，`window.py` 不加 darwin 分支：浏览器里的文件拖放、异步剪贴板与 `ClipboardItem` 已有验收；
换成 WKWebView 需要另验这三项。

## 验证

第 1–12 条落到 `src/` 后的源码运行与打包运行结果见 `STATUS-mac.md`「验证记录」。
