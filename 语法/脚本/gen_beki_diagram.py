# -*- coding: utf-8 -*-
"""べき三形态对比图 PNG（2x 分辨率，供 docx 嵌入），布局对齐会话内 SVG 图。"""
from PIL import Image, ImageDraw, ImageFont

S = 2  # 缩放倍率（对应 680x270 的 SVG 坐标）
W, H = 680 * S, 270 * S
img = Image.new("RGB", (W, H), "#FFFFFF")
d = ImageDraw.Draw(img)

FONT_CN = "C:/Windows/Fonts/msyh.ttc"
FONT_JP = "C:/Windows/Fonts/meiryo.ttc"

def f(size, jp=False, bold=False):
    path = FONT_JP if jp else FONT_CN
    try:
        return ImageFont.truetype(path, size * S, index=1 if bold else 0)
    except Exception:
        return ImageFont.truetype(path, size * S)

def ltext(x, y, text, size=13, fill="#333", jp=False, bold=False):
    font = f(size, jp, bold)
    box = d.textbbox((0, 0), text, font=font)
    d.text((x * S - box[0], y * S - (box[3] - box[1]) / 2 - box[1]), text, font=font, fill=fill)

def ctext(x, y, text, size=13, fill="#333", jp=False, bold=False):
    font = f(size, jp, bold)
    box = d.textbbox((0, 0), text, font=font)
    tw, th_ = box[2] - box[0], box[3] - box[1]
    d.text((x * S - tw / 2 - box[0], y * S - th_ / 2 - box[1]), text, font=font, fill=fill)

def rrect(x, y, w, h, r, fill, outline, width=1):
    d.rounded_rectangle([x * S, y * S, (x + w) * S, (y + h) * S], radius=r * S,
                        fill=fill, outline=outline, width=max(width, 1) * S)

def line(pts, stroke="#888780", width=1.5):
    d.line([(x * S, y * S) for x, y in pts], fill=stroke, width=int(width * S))

def arrow(x1, y1, x2, y2, stroke="#888780"):
    line([(x1, y1), (x2, y2)], stroke)
    line([(x2 - 5, y2 - 4), (x2, y2), (x2 - 5, y2 + 4)], stroke)

def form_box(x, y, w, h, name, desc, fill, stroke, tcol, scol):
    rrect(x, y, w, h, 10, fill, stroke)
    ctext(x + w / 2, y + 26, name, 14, tcol, jp=True, bold=True)
    ctext(x + w / 2, y + 50, desc, 12, scol)

# 顶部接续条
ltext(40, 46, "動詞辞書形 ＋ べき ＋ だ／だった／ではない", 14, "#042C53", jp=True, bold=True)
ltext(40, 70, "する 的情况标准形是「すべき」；名词用「であるべき」（× のべき）", 12, "#5F5E5A")

# 三个形态框
form_box(40, 100, 180, 76, "べきだ", "应该做（义务・忠告）", "#E1F5EE", "#0F6E56", "#04342C", "#0F6E56")
form_box(250, 100, 180, 76, "べきだった", "本该做（却没做）→后悔", "#E6F1FB", "#185FA5", "#042C53", "#185FA5")
form_box(460, 100, 180, 76, "べきではない", "不该做（否定）", "#FAECE7", "#993C1D", "#4A1B0C", "#993C1D")
arrow(226, 138, 244, 138)
arrow(436, 138, 454, 138)

# 底部注释
ltext(40, 212, "例：学生は勉強すべきだ。（应该）　あの時相談すべきだった。（后悔）　嘘をつくべきではない。（禁止）", 12, "#5F5E5A")
ltext(40, 238, "注意：否定是「行くべきではない」，不是「行かないべき」；べき＝主观义务，はず＝客观推断", 12, "#5F5E5A")

out = "C:/学习/日语/语法/图片/べき_三形态对比图.png"
img.save(out)
print("PNG saved:", out)
