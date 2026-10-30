"""PDF / PPT 报告转公众号：逐页渲染成图片，标题取自首页。

.ppt/.pptx 先由本机 PowerPoint 导出 PDF，再与 .pdf 走同一条管线：pdfium 逐页渲染成图片，
按页内嵌进 HTML。正文不做文字提取；只从首页取标题——首页字号最大、在阅读顺序上相连的几行。
"""
from __future__ import annotations

import base64
import ctypes
import json
import math
import os
import re
import subprocess
import sys
import time
import zipfile
from pathlib import Path
from fractions import Fraction

from converter import WECHAT_FONT_FAMILY
import budget


SLIDE_SUFFIXES = (".pdf", ".ppt", ".pptx")
POWERPOINT_SUFFIXES = (".ppt", ".pptx")
RENDER_WIDTH = 1920
MAX_RENDER_HEIGHT = 6000     # 竖长页的像素高上限，超出时整页等比缩小
MAX_PAGES = 200              # 超过即判定不是 PPT 报告（一份年报 PDF 误拖进来会生成几百张图）
EXPORT_TIMEOUT = 300         # PowerPoint 导出一份的秒数上限
CLOSE_GRACE = 30             # PDF 已写好后等 PowerPoint 关闭文稿、退出的秒数
TITLE_LINE_RATIO = 0.9       # 与首页最大字号之比不低于这个数的相邻行算标题
TITLE_SPLIT_MAX = 24         # 首个冒号之前不超过这么多字才当作「公司名：报告标题」拆开
NO_WINDOW = getattr(subprocess, "CREATE_NO_WINDOW", 0)
PRESENTATION_NS = "{http://schemas.openxmlformats.org/presentationml/2006/main}"
BODY_STYLE = ("margin:24px auto; padding:0 20px; max-width:860px; background:#ffffff; color:#000000; "
              f"font-family:{WECHAT_FONT_FAMILY}; font-size:14px; line-height:2; text-align:left; word-break:break-word;")
PAGE_STYLE = "margin:0 0 0.8em 0; text-indent:0; text-align:center; line-height:1;"
LAST_PAGE_STYLE = "margin:0; text-indent:0; text-align:center; line-height:1;"
IMAGE_STYLE = "display:block; max-width:100%; height:auto; margin:0 auto; border:0;"


class SlideError(RuntimeError):
    pass


def is_slide_source(path) -> bool:
    return Path(path).suffix.lower() in SLIDE_SUFFIXES


def pptx_slide_counts(source: Path):
    """.pptx 的（幻灯片总数, 隐藏的张数）；读不出（加密、损坏、.ppt）返回 None。只读包内 XML。

    只数 sldIdLst 列出的幻灯片：包里残留的孤儿幻灯片部件（删页后没清掉的）不导出，也不算隐藏。"""
    if source.suffix.lower() != ".pptx":
        return None
    try:
        from xml.etree import ElementTree
        relationship = "{http://schemas.openxmlformats.org/officeDocument/2006/relationships}id"
        with zipfile.ZipFile(str(source)) as archive:
            names = set(archive.namelist())
            root = ElementTree.fromstring(archive.read("ppt/presentation.xml"))
            ids = root.find(PRESENTATION_NS + "sldIdLst")
            listed = [entry.get(relationship) for entry in (ids if ids is not None else [])]
            rels = ElementTree.fromstring(archive.read("ppt/_rels/presentation.xml.rels"))
            targets = {rel.get("Id"): rel.get("Target") or "" for rel in rels}
            hidden = 0
            for rel_id in listed:
                target = targets.get(rel_id, "")
                name = target.lstrip("/") if target.startswith("/") else "ppt/" + target
                if name in names and re.search(rb'<p:sld\b[^>]*\bshow="(?:0|false)"', archive.read(name)[:2048]):
                    hidden += 1
        return len(listed), hidden
    except Exception:
        return None


def pdf_page_count(pdf: Path) -> int:
    document = open_pdf(pdf)
    try:
        return len(document)
    finally:
        _close_quietly(document)


def open_pdf(pdf: Path):
    import pypdfium2 as pdfium

    try:
        return pdfium.PdfDocument(str(pdf))
    except pdfium.PdfiumError as exc:
        if "password" in str(exc).lower():
            raise SlideError("PDF 有打开密码，无法转换：请先另存一份不加密的 PDF。") from exc
        raise SlideError(f"PDF 无法打开（文件损坏或不是 PDF）：{exc}") from exc


def source_stats(source: Path) -> dict:
    """预计完成时间用的特征：页数（.ppt 取不到时不给）与文件字节数。"""
    stats = {"kind": "pdf" if source.suffix.lower() == ".pdf" else "ppt", "size": source.stat().st_size}
    if stats["kind"] == "pdf":
        stats["pages"] = pdf_page_count(source)
    else:
        counts = pptx_slide_counts(source)
        if counts:
            stats["pages"] = counts[0] - counts[1]
    return stats


def powerpoint_pids():
    """本登录会话里所有 POWERPNT.EXE 的进程号；查询失败返回 None（调用方据此不认领任何实例）。

    只看本会话：COM 只会在本会话里起实例，别的用户或远程桌面会话里的 PowerPoint 不该妨碍认领。"""
    try:
        session = ctypes.c_ulong()
        if not ctypes.windll.kernel32.ProcessIdToSessionId(os.getpid(), ctypes.byref(session)):
            return None
        listing = subprocess.run(["tasklist", "/FI", "IMAGENAME eq POWERPNT.EXE", "/FI", f"SESSION eq {session.value}",
                                  "/FO", "CSV", "/NH"], capture_output=True, timeout=15, creationflags=NO_WINDOW)
    except Exception:
        return None
    if listing.returncode:
        return None
    return {int(row.split('","')[1]) for row in listing.stdout.decode("mbcs", "replace").splitlines()
            if row.upper().startswith('"POWERPNT.EXE"') and row.count('","') >= 1 and row.split('","')[1].isdigit()}


def _ppt_encrypted(source: Path) -> bool:
    """97-2003 格式 .ppt 加了打开密码时，OLE 目录里有 EncryptedSummary 流（目录项名为 UTF-16LE）。"""
    marker = "EncryptedSummary".encode("utf-16-le")
    try:
        with open(source, "rb") as handle:
            return marker in handle.read()
    except OSError:
        return False


def export_pdf(source: Path, target: Path, note=print) -> None:
    """用本机 PowerPoint 把 .ppt/.pptx 导出成 PDF（隐藏的幻灯片不导出）。

    PowerPoint 是单实例 COM 服务器：用户已开着 PowerPoint 时只能共用那个实例，这时只关闭本程序打开的
    这一份演示文稿、恢复改过的应用设置，绝不退出。只有确认由本程序拉起的实例（启动前查到没有任何 POWERPNT，
    启动后恰好多出一个）才以 `[pptpid]` 行告知工作台，结束时没有别的文稿才退出，并以 `[pptquit]` 行告知已发出退出。
    工作台结束进程前另查该进程有没有可见窗口：用户在这个实例里打开了自己的文稿，它就会出现主窗口，此时一律不结束。

    COM 调用放在独立线程：Quit 之后释放最后一个引用会阻塞到 PowerPoint 进程真正退出（实测约 11 秒）。
    PDF 写好、文稿关闭、Quit 发出后本函数即返回，渲染与这段等待并行；该线程是守护线程，worker 结束时不等它。
    导出超过 EXPORT_TIMEOUT 秒仍未完成即放弃（多半是 PowerPoint 弹出了看不见的对话框）。"""
    if source.suffix.lower() == ".pptx":
        with open(source, "rb") as handle:
            if handle.read(4) != b"PK\x03\x04":
                # 加了打开密码的 .pptx 是 OLE 复合文档而不是 zip；交给 PowerPoint 会弹出看不见的密码框卡住
                raise SlideError("这份 .pptx 不是有效的 PowerPoint 文件（加了打开密码或已损坏），无法转换。")
        counts = pptx_slide_counts(source)
        if counts and counts[0] - counts[1] > MAX_PAGES:
            raise SlideError(f"页数超过 {MAX_PAGES} 页（共 {counts[0] - counts[1]} 页），不像 PPT 报告，已停止。")
    elif _ppt_encrypted(source):
        raise SlideError("PPT 有打开密码，无法转换：请先另存一份不加密的文件。")
    import threading

    finished = threading.Event()
    outcome = {}
    worker = threading.Thread(target=_export_in_thread, args=(source, target, note, finished, outcome), daemon=True)
    worker.start()
    deadline = time.monotonic() + EXPORT_TIMEOUT
    while not finished.wait(0.5):
        # PDF 已经写好、卡在关闭文稿或退出上（如弹出了对话框）：再给 CLOSE_GRACE 秒，仍未收尾就带着已有的 PDF 继续；
        # 这段宽限不受导出期限约束，接近期限才写好的 PDF 也不丢
        if outcome.get("pdf_at"):
            if time.monotonic() - outcome["pdf_at"] > CLOSE_GRACE:
                note("[warn] PowerPoint 已导出 PDF，但没能正常关闭文稿，已继续转换")
                return
        elif time.monotonic() > deadline:
            raise SlideError(f"PowerPoint 导出超过 {EXPORT_TIMEOUT // 60} 分钟仍未完成，已放弃：可能弹出了看不见的对话框"
                             "（如打开密码、修复提示），请在 PowerPoint 里打开这份文件确认后另存一份再转换。")
    if "error" in outcome:
        raise outcome["error"]


def _export_in_thread(source: Path, target: Path, note, finished, outcome) -> None:
    application = presentation = None
    try:
        try:
            import pythoncom
            import win32com.client
        except Exception as exc:
            raise SlideError(f"缺少 pywin32，无法调用 PowerPoint：{exc}") from exc
        pythoncom.CoInitialize()
        before = powerpoint_pids()
        started = False
        saved = {}
        try:
            try:
                application = win32com.client.DispatchEx("PowerPoint.Application")
            except Exception as exc:
                raise SlideError(f"没有找到可用的 Microsoft PowerPoint 桌面版（.ppt/.pptx 需要；PDF 不需要）：{exc}") from exc
            if before == set():
                fresh = powerpoint_pids()
                if fresh is not None and len(fresh) == 1:
                    started = True
                    note(f"[pptpid] {next(iter(fresh))}")
            for name, value in (("AutomationSecurity", 3),     # msoAutomationSecurityForceDisable：不运行宏
                                ("DisplayAlerts", 1)):         # ppAlertsNone
                try:
                    saved[name] = getattr(application, name)
                    setattr(application, name, value)
                except Exception:
                    pass
            try:
                # ReadOnly、不作为无标题副本、不开窗口
                presentation = application.Presentations.Open(str(source), -1, 0, 0)
            except Exception as exc:
                raise SlideError(f"PowerPoint 打不开这份文件（文件损坏、加密或格式不受支持）：{exc}") from exc
            # ppSaveAsPDF。不用 ExportAsFixedFormat：经 pywin32 晚绑定调用时可选参数 PrintRange 封送失败。
            # 实测导出的 PDF 内嵌全部字体，pdfium 渲染与 PowerPoint 自己导出的幻灯片图片一致
            try:
                presentation.SaveAs(str(target), 32)
            except Exception as exc:
                raise SlideError(f"PowerPoint 未能把这份文件另存为 PDF：{exc}") from exc
            if not target.is_file() or target.stat().st_size == 0:
                raise SlideError("PowerPoint 没有导出 PDF。")
            outcome["pdf_at"] = time.monotonic()
        finally:
            if presentation is not None:
                try:
                    presentation.Close()
                except Exception:
                    pass
            quit_sent = False
            if application is not None and started:
                try:
                    # 转换期间用户若自己打开了演示文稿，它也在这个实例里：有别的文稿就不退出
                    if int(application.Presentations.Count) == 0:
                        application.Quit()
                        quit_sent = True
                        note("[pptquit]")
                except Exception:
                    pass
            if application is not None and not quit_sent:
                # 实例留给用户（共用的，或本程序拉起后用户在里面开了文稿）：把改过的设置还回去
                for name, value in saved.items():
                    try:
                        setattr(application, name, value)
                    except Exception:
                        pass
    except BaseException as exc:
        outcome["error"] = exc
    finally:
        finished.set()
        # 释放引用在 finished 之后：会阻塞到 PowerPoint 退出，不让主线程等
        presentation = application = None


if sys.platform == "darwin":
    # PowerPoint for Mac 经 AppleScript 导出；签名与 outcome 约定同上
    sys.path.insert(0, str(Path(__file__).resolve().parent.parent / "mac"))
    from mac_slides import export_in_thread as _export_in_thread  # noqa: E402,F811


def render_pages(pdf: Path, progress=None, failures=None, width_cap=None, previous=None, default_widths=None) -> list:
    """逐页渲染成白底图片，返回 [(图片字节, 宽, 高, MIME)]。progress(i, n) 每页回调一次。

    给了 failures（列表）时，单页渲染或编码出错只把（页码, 错误）记进去、跳过这一页、其余照常（与 Word 管线
    单块失败只留空行同一原则）；一页都没渲染出来才算失败。不给 failures 时任何一页出错即抛出。"""
    from PIL import Image

    try:
        document = open_pdf(pdf)
    except Exception:
        if previous is not None:
            return list(previous.values())
        raise
    try:
        count = len(document)
        if count == 0:
            raise SlideError("PDF 没有页面。")
        if count > MAX_PAGES:
            raise SlideError(f"页数超过 {MAX_PAGES} 页（共 {count} 页），不像 PPT 报告，已停止。")
        pages = []
        for index in range(count):
            number = index + 1
            if previous is not None and number not in previous:
                if progress:
                    progress(number, count)
                continue
            page = bitmap = None
            try:
                page = document[index]
                width, height = page.get_size()
                page_width, page_height = Fraction(width), Fraction(height)
                default_width = max(Fraction(1600), min(Fraction(RENDER_WIDTH), 1080 * page_width / page_height))
                if default_widths is not None:
                    default_widths[number] = float(default_width)
                scale = min(default_width / page_width, MAX_RENDER_HEIGHT / page_height)
                if width_cap is not None:
                    scale *= min(default_width, width_cap) / default_width
                # pdfium 对像素数向上取整，缩放值须在精确比例的下侧。
                bitmap = page.render(scale=math.nextafter(float(scale), 0.0), may_draw_forms=True,
                                     fill_color=(255, 255, 255, 255))
                image = bitmap.to_pil()
                if image.mode != "RGB":
                    flat = Image.new("RGB", image.size, (255, 255, 255))
                    flat.paste(image, mask=image.getchannel("A") if "A" in image.getbands() else None)
                    image = flat
                data, mime = budget.encode_near_lossless(image)
                pages.append((data, image.width, image.height, mime))
            except Exception as exc:
                if previous is not None:
                    pages.append(previous[number])
                elif failures is None:
                    raise
                else:
                    failures.append((number, f"{type(exc).__name__}: {exc}"))
            finally:
                _close_quietly(bitmap)
                _close_quietly(page)
            if progress:
                progress(index + 1, count)
        if not pages:
            raise SlideError(f"全部 {count} 页都未能转成图片：" + (failures[0][1] if failures else ""))
        return pages
    finally:
        _close_quietly(document)


def _close_quietly(handle) -> None:
    # 只是释放句柄：出错不得丢掉已经渲染好的页
    try:
        handle.close()
    except Exception:
        pass


def _first_page_lines(pdf: Path) -> list:
    """首页文字行：[(文字, 字号)]，按 pdfium 的阅读顺序。字号取行内非空白字符的实际字号（字体字号 × 文字矩阵缩放）
    的中位数。不用字框高度：数字与括号的字框比汉字矮，「密尔克卫（603713）：」这样的行会被量小而漏出标题。"""
    import pypdfium2.raw as raw

    document = open_pdf(pdf)
    try:
        if len(document) == 0:
            return []
        page = document[0]
        textpage = page.get_textpage()
        try:
            lines, chars, sizes = [], [], []

            def flush():
                # pdfium 在 Windows 上按 UTF-16 码元给字符：BMP 之外的字（扩展 B 生僻字、emoji）是一对代理码元，
                # 拼回真字符；落单的半个换成 U+FFFD，否则写元数据时 UTF-8 编码失败，整份被判转换失败
                text = "".join(chars).encode("utf-16", "surrogatepass").decode("utf-16", "replace").strip()
                if text and sizes:
                    ordered = sorted(sizes)
                    lines.append((text, ordered[len(ordered) // 2]))
                chars.clear()
                sizes.clear()

            matrix = raw.FS_MATRIX()
            for index in range(textpage.count_chars()):
                code = raw.FPDFText_GetUnicode(textpage.raw, index)
                char = chr(code) if 0 < code < 0x110000 else ""
                if char in ("\r", "\n"):
                    flush()
                    continue
                chars.append(char)
                if not char.strip():
                    continue
                size = raw.FPDFText_GetFontSize(textpage.raw, index)
                if raw.FPDFText_GetMatrix(textpage.raw, index, ctypes.byref(matrix)):
                    size *= abs(matrix.a * matrix.d - matrix.b * matrix.c) ** 0.5
                if size > 0:
                    sizes.append(round(size, 2))
            flush()
            return lines
        finally:
            _close_quietly(textpage)
            _close_quietly(page)
    finally:
        _close_quietly(document)


def _join_lines(parts: list) -> str:
    text = ""
    for part in parts:
        part = re.sub(r"\s+", " ", part).strip()
        if text and re.match(r"[A-Za-z0-9]", part) and re.search(r"[A-Za-z0-9,.;:!?)]$", text):
            text += " "
        text += part
    return text


def cover_title(lines: list) -> str:
    """首页标题：字号最大的那一行，连同阅读顺序上与它相连、字号不低于 TITLE_LINE_RATIO 倍的行。"""
    if not lines:
        return ""
    tallest = max(height for _, height in lines)
    start = next(i for i, (_, height) in enumerate(lines) if height == tallest)
    end = start
    while start > 0 and lines[start - 1][1] >= tallest * TITLE_LINE_RATIO:
        start -= 1
    while end + 1 < len(lines) and lines[end + 1][1] >= tallest * TITLE_LINE_RATIO:
        end += 1
    return _join_lines([text for text, _ in lines[start:end + 1]])


def split_title(title: str):
    """「公司名：报告标题」拆成（公司名, 报告标题），与 Word 报告的副标题/报告标题两个字段对应；
    没有冒号或冒号前过长时返回（"", 整句）。

    PPT 首页常写「安克创新深度：…」：公司名段末尾的类型词（深度报告、深度、点评、周报）去掉，标题照 Word 报告的
    「公司 | 深度：标题」装配；类型本身由 cover_kind 按首页文字判定，不会因此丢失。去掉后不剩文字的不去。"""
    match = re.search(r"[：:]", title)
    if not match or not 0 < match.start() <= TITLE_SPLIT_MAX or not title[match.end():].strip():
        return "", title.strip()
    company = title[:match.start()].strip()
    company = re.sub(r"\s*(?:深度报告|深度|点评|周报)$", "", company) or company
    return company, title[match.end():].strip()


def cover_kind(lines: list, title: str) -> str:
    """标题类型：标题以“周报”结尾或首页含“周报”为周报，含“点评”为点评，其余（PPT 深度报告）为深度。"""
    text = re.sub(r"\s+", "", "".join(t for t, _ in lines))
    if title.rstrip().endswith("周报") or "周报" in text:
        return "周报"
    if "点评" in text:
        return "点评"
    return "深度"


def build_html(pages: list) -> str:
    blocks = []
    for index, (data, width, _height, mime) in enumerate(pages):
        style = LAST_PAGE_STYLE if index == len(pages) - 1 else PAGE_STYLE
        source = f"data:{mime};base64," + base64.b64encode(data).decode("ascii")
        blocks.append(f'<p style="{style}"><img alt="" src="{source}" style="{IMAGE_STYLE}"/></p>')
    return ('<!DOCTYPE html>\n<html lang="zh-CN">\n<head>\n<meta charset="utf-8"/>\n'
            '<meta content="width=device-width, initial-scale=1" name="viewport"/>\n<title>slides_output</title>\n'
            f'</head>\n<body style="{BODY_STYLE}">' + "\n".join(blocks) + "</body>\n</html>\n")


def convert(source: Path, output: Path, progress) -> dict:
    """一份 PDF/PPT 转成 HTML，返回元数据（与 Word 管线同名字段）。progress 为 convert_worker.Progress。"""
    import tempfile

    kind = "pdf" if source.suffix.lower() == ".pdf" else "ppt"
    try:
        stats = source_stats(source)
    except Exception:
        # 统计只供预计完成时间：读不出就不报页数（PDF 真打不开时下面的读取会给出原因）
        stats = {"kind": kind}
    progress.note("[stats] " + json.dumps(stats, ensure_ascii=False))
    progress.note(f"[modes] slides-{kind}")
    progress.plan(3)
    with tempfile.TemporaryDirectory(prefix="slides_", dir=output.parent, ignore_cleanup_errors=True) as temporary:
        if kind == "ppt":
            progress.step("用 PowerPoint 导出 PDF")
            pdf = Path(temporary) / "slides.pdf"
            export_pdf(source, pdf, progress.note)
        else:
            progress.step("读取 PDF")
            pdf = source
        count = pdf_page_count(pdf)
        if "pages" not in stats:
            # .ppt 事先读不出页数：导出后补报一次，渲染与写出两步就有预计完成时间
            stats["pages"] = count
            progress.note("[stats] " + json.dumps(stats, ensure_ascii=False))
        progress.step(f"逐页渲染图片（共 {count} 页）")
        try:
            lines = _first_page_lines(pdf)
        except Exception as exc:
            lines = []
            progress.note(f"[warn] 未能读取首页文字，标题请手动填写：{type(exc).__name__}: {exc}")
        failures = []
        default_widths = {}
        pages = render_pages(pdf, lambda done, total: progress.note(f"  -> 第 {done}/{total} 页")
                             if done == total or done % 10 == 0 else None, failures,
                             default_widths=default_widths)
        html = build_html(pages)
        failed_numbers = {number for number, _ in failures}
        numbers = [number for number in range(1, count + 1) if number not in failed_numbers]
        last_cap = RENDER_WIDTH
        try:
            for cap in (1600, 1280, 1080):
                if len(html.encode("utf-8")) <= budget.TARGET_BYTES:
                    break
                if all(min(default_widths[number], cap) == min(default_widths[number], last_cap) for number in numbers):
                    continue
                progress.note(f"体积控制：成品 {budget.format_size(len(html.encode('utf-8')))} 超过 9 MB，按 {cap} 宽重新渲染")
                ratio = (sum(min(default_widths[number], cap)**2 for number in numbers)
                         / sum(default_widths[number]**2 for number in numbers))
                progress.add_step(f"体积控制：按 {cap} 宽重新渲染（共 {count} 页）", "slides", ratio=ratio)
                retried = render_pages(pdf, lambda done, total: progress.note(f"  -> 第 {done}/{total} 页")
                                       if done == total or done % 10 == 0 else None,
                                       width_cap=cap, previous=dict(zip(numbers, pages)))
                pages, html = retried, build_html(retried)
                last_cap = cap
                progress.note(f"体积控制：按 {cap} 宽，成品 {budget.format_size(len(html.encode('utf-8')))}")
        except Exception as exc:
            # 降档只为缩小体积：任何意外都按已有的一档交付，超出上限时写出后照常提示
            progress.note(f"体积控制未能完成，按 {last_cap} 宽交付：{type(exc).__name__}: {exc}")
    for number, error in failures:
        progress.note(f"[warn] 第 {number} 页未能转成图片，已跳过，请对照原文人工补充：{error}")
    progress.step("写出 HTML")
    content = html.encode("utf-8")
    output.write_bytes(content)
    budget.warn_if_oversize(len(content), progress.note)
    try:
        title = cover_title(lines)
        main_title, subtitle = split_title(title)
        kind = cover_kind(lines, title)
    except Exception as exc:
        # 标题只是元数据：取不到时留空待填，成品照常交付
        title = main_title = subtitle = ""
        kind = "深度"
        progress.note(f"[warn] 首页标题未能整理，标题请手动填写：{type(exc).__name__}: {exc}")
    if not title:
        progress.note("[warn] 首页没有可读的文字（可能是扫描件或文字已转曲），标题请手动填写")
    # 页数自检只对 .pptx 有独立的对照（包内未隐藏的幻灯片张数）；PDF 与 .ppt 只能说明逐页都转了，不显示「自检通过」
    expected = pptx_slide_counts(source)
    self_check, hint = "", f"共 {len(pages)} 页，已逐页转为图片，核对后复制到公众号编辑器"
    if expected and expected[0] - expected[1] != count:
        progress.note(f"[warn] 页数自检：源文件有 {expected[0] - expected[1]} 张未隐藏的幻灯片，导出了 {count} 页，请人工核对")
        hint = "核对页数后复制到公众号编辑器"
    elif failures:
        hint = "核对页数后复制到公众号编辑器"      # 跳过的页已逐页告警，不显示「自检通过」
    elif expected:
        hidden = f"（{expected[1]} 张隐藏的幻灯片未导出）" if expected[1] else ""
        progress.note(f"页数自检：{len(pages)} 页全部转为图片{hidden}")
        self_check, hint = f"{len(pages)} 页", ""
    else:
        progress.note(f"已逐页转为图片：共 {len(pages)} 页")
    return {"title": subtitle, "main_title": main_title, "subtitle": subtitle,
            "report_kind": kind, "self_check": self_check,
            "self_check_hint": hint, "pages": len(pages), "html_bytes": len(content)}
