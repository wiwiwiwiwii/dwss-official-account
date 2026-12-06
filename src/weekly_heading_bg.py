# -*- coding: utf-8 -*-
"""周报一级标题背景图的纵向拼接。

背景框用 `background-size:100% 100%` 铺满：标题折成多行时框体撑高，原图会被纵向拉伸，
下框线跟着变粗变形。长标题使用拼接图：在下框线上方重复插入一段边框中段像素行，
框体按拼接后的比例增高，四角与下框线保持原图像素。

本模块只做纯计算与内存中的 PNG 编解码，不读写文件；`ASSET_PATH` 由调用方读取。
"""

import base64
import binascii
import html
import math
import re
from io import BytesIO
from pathlib import Path

from PIL import Image

ASSET_PATH = Path(__file__).resolve().parent / "assets" / "weekly-heading.png"
SRC_H = 78                                   # 内置背景图高度(像素)，宽 373
SPLIT_ROW = 65                               # 从这一行之前插入拼接段，之后是点阵末行与下框线区
BOTTOM_FRAME_TOP_ROW = 67                    # 原图下框线顶所在行
TEXT_BOTTOM_GAP_PX = 12                      # 长标题文字区与框底的间距(CSS 像素)，留出下框线

# 拼接段按原图点阵的 8 行周期(原图 57–64 行：点阵上沿、峰值、下沿 + 5 行空白)重建。
# 原图下部的点阵行(58/59、66/67)夹着蝴蝶装饰或下框线的灰暗过渡，不能直接重复；
# 点阵 3 行改取上部第 32、33、32 行的内部像素(该段只有粉色点阵)，贴在第 62 行的
# 左右框线之间，左右框线因此与中段一致。
_FRAME_ROW = 62                              # 左右框线稳定、内部纯白的中段行
_INTERIOR_COLUMNS = (15, 351)                # 左右框线之间的内部像素列 [15, 351)
_TILE_DOT_ROWS = (32, 33, 32)                # 点阵上沿、峰值、下沿的内部像素来源行
_TILE_BLANK_ROWS = (61, 62, 63, 64, 61)      # 点阵之间的空白中段行(整行取用)
TILE_H = len(_TILE_DOT_ROWS) + len(_TILE_BLANK_ROWS)

_DATA_PREFIX = "data:image/png;base64,"
_TAG_RE = re.compile(r"<[^>]*>")
_TOKEN_RE = re.compile(r"[!-~]+|\s|.", re.S)   # 连续的 ASCII 可见字符、单个空白、其余单个字符


def _build_tile(image: Image.Image) -> Image.Image:
    """由原图重建 TILE_H 行高的拼接段：点阵 3 行在前，空白中段行在后。"""
    width = image.width
    left, right = _INTERIOR_COLUMNS
    tile = Image.new("RGBA", (width, TILE_H))
    for y, row in enumerate(_TILE_DOT_ROWS):
        tile.paste(image.crop((0, _FRAME_ROW, width, _FRAME_ROW + 1)), (0, y))
        tile.paste(image.crop((left, row, right, row + 1)), (left, y))
    for y, row in enumerate(_TILE_BLANK_ROWS, start=len(_TILE_DOT_ROWS)):
        tile.paste(image.crop((0, row, width, row + 1)), (0, y))
    return tile


def compose(png_bytes: bytes, repeats: int) -> bytes:
    """在原图 SPLIT_ROW 行之前插入 repeats 段拼接段，返回新 PNG 字节。

    结果高度为 SRC_H + TILE_H * repeats，宽度与模式(RGBA)不变；repeats 为 0 时像素与原图相同。
    repeats < 0 或原图高度不是 SRC_H 时抛 ValueError；PNG 无法解码时抛 PIL 的 OSError。
    """
    if repeats < 0:
        raise ValueError(f"weekly heading background repeats must be >= 0, got {repeats}")
    with Image.open(BytesIO(png_bytes)) as source:
        image = source.convert("RGBA")
    if image.height != SRC_H:
        raise ValueError(f"weekly heading background height is {image.height}px, expected {SRC_H}px")
    width = image.width
    tile = _build_tile(image)
    out = Image.new("RGBA", (width, SRC_H + TILE_H * repeats))
    out.paste(image.crop((0, 0, width, SPLIT_ROW)), (0, 0))
    for index in range(repeats):
        out.paste(tile, (0, SPLIT_ROW + TILE_H * index))
    out.paste(image.crop((0, SPLIT_ROW, width, SRC_H)), (0, SPLIT_ROW + TILE_H * repeats))
    buffer = BytesIO()
    out.save(buffer, "PNG", optimize=True)
    return buffer.getvalue()


def is_builtin(bg_url: str, default_url: str, asset_bytes: bytes) -> bool:
    """bg_url 指向内置背景图时为 True：等于默认地址，或是内容与 asset_bytes 相同的 PNG data: URI。"""
    if bg_url == default_url:
        return True
    if not bg_url.startswith(_DATA_PREFIX):
        return False
    try:
        return base64.b64decode(bg_url[len(_DATA_PREFIX):], validate=True) == asset_bytes
    except (binascii.Error, ValueError):
        return False


def _char_width(ch: str, font_px: int) -> float:
    if ch.isspace() and ord(ch) < 128:
        return 0.3 * font_px
    if ord(ch) < 128:
        return 0.6 * font_px
    return 1.0 * font_px


def _text_width(text: str, font_px: int) -> float:
    return sum(_char_width(ch, font_px) for ch in text)


def _place_space(width: float, lines: int, used: float, line_width: float) -> tuple:
    """放一个空白：行首空白不占宽；放不下时折行，空白落在行尾不占下一行。"""
    if used == 0:
        return lines, used
    if used + width > line_width:
        return lines + 1, 0.0
    return lines, used + width


def _place_word(token: str, lines: int, used: float, line_width: float, font_px: int) -> tuple:
    """放一个英文单词或单个字符：当前行放不下时整体移到下一行；
    单词本身比一行还宽时按字符折断，与 word-break:break-word 一致。"""
    width = _text_width(token, font_px)
    if used + width <= line_width:
        return lines, used + width
    if used > 0:
        lines, used = lines + 1, 0.0
    if width <= line_width:
        return lines, width
    for ch in token:
        ch_width = _char_width(ch, font_px)
        if used > 0 and used + ch_width > line_width:
            lines, used = lines + 1, ch_width
        else:
            used += ch_width
    return lines, used


def estimate_lines(text_html: str, width_px: int, font_px: int) -> int:
    """估计标题 HTML 在 width_px 宽、font_px 字号下折成的行数(>= 1)。

    去掉标签、还原实体后按字宽计算：ASCII 空白 0.3em、其余 ASCII 0.6em、中文与全角符号 1em。
    整句宽度不超过 width_px 时为 1 行。需要折行时按词贪心分行：连续 ASCII 可见字符是一个词，
    整体换行；每行留 1em 余量，抵消避头尾规则带来的提前折行。
    """
    text = re.sub(r"\s+", " ", html.unescape(_TAG_RE.sub("", text_html))).strip()
    if _text_width(text, font_px) <= float(width_px):
        return 1
    line_width = max(float(font_px), float(width_px) - float(font_px))
    lines, used = 1, 0.0
    for token in _TOKEN_RE.findall(text):
        if token.isspace():
            lines, used = _place_space(_text_width(token, font_px), lines, used, line_width)
        else:
            lines, used = _place_word(token, lines, used, line_width, font_px)
    return lines


def repeats_for(lines: int, line_px: int = 30, scale_v: float = 60 / SRC_H) -> int:
    """容纳 lines 行文字需要插入的拼接段数。

    line_px：文字行高(CSS 像素)；scale_v：背景图每像素行对应的 CSS 像素(框高 / SRC_H)。
    单行返回 0；多出的每行文字高度按拼接段换算后向上取整。
    """
    if lines <= 1:
        return 0
    return math.ceil((lines - 1) * line_px / (TILE_H * scale_v))


def box_min_height_px(repeats: int, base_height_px: int = 60) -> int:
    """插入 repeats 段后背景框的最小高度(CSS 像素)，与拼接图保持原图的纵横比例。"""
    return round((SRC_H + TILE_H * repeats) * base_height_px / SRC_H)
