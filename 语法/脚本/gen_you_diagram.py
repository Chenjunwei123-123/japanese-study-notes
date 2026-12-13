# -*- coding: utf-8 -*-
"""よう家族结构图 PNG（2x 分辨率，供 docx 嵌入），布局对齐会话内 SVG 图。"""
from PIL import Image, ImageDraw, ImageFont

S = 2  # 缩放倍率（对应 680x526 的 SVG 坐标）
W, H = 680 * S, 526 * S
img = Image.new("RGB", (W, H), "#FFFFFF")
d = ImageDraw.Draw(img)

FONT_CN = "C:/Windows/Fonts/msyh.ttc"
FONT_JP = "C:/Windows/Fonts/meiryo.ttc"

def f(size, jp=False, bold=False):
    path = FONT_JP if jp else FONT_CN
    try:
        return ImageFont.truetype(path, size * S, index=1 if bold and not jp else 0)
    except Exception:
        return ImageFont.truetype(path, size * S)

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

def box_form(x, y, w, h, name, desc, stroke, tcol, scol, note=False):
    rrect(x, y, w, h, 8, "#F1EFE8" if note else "#FFFFFF", stroke)
    if note:
        ctext(x + w / 2, y + 19, name, 12, "#444441")
        ctext(x + w / 2, y + 39, desc, 12, "#444441")
    else:
        ctext(x + w / 2, y + 19, name, 13, tcol, jp=True, bold=True)
        ctext(x + w / 2, y + 40, desc, 12, scol)

# 中心节点
rrect(296, 40, 88, 40, 8, "#185FA5", "#185FA5")
ctext(340, 60, "よう", 15, "#FFFFFF", jp=True, bold=True)
line([(340, 80), (340, 96)])
line([(182, 96), (498, 96)])
line([(182, 96), (182, 106)])
line([(498, 96), (498, 106)])

# 左组：ようだ 系
rrect(40, 112, 284, 326, 16, "#E1F5EE", "#0F6E56")
ctext(182, 134, "ようだ 系・比况・推量", 13, "#085041", bold=True)
box_form(62, 150, 240, 56, "ようだ", "像・似乎・例示（三合一）", "#0F6E56", "#04342C", "#0F6E56")
box_form(62, 218, 240, 56, "みたいだ", "ようだ的口语版", "#0F6E56", "#04342C", "#0F6E56")
box_form(62, 286, 240, 56, "ようがない", "没法……（ます形接续）", "#0F6E56", "#04342C", "#0F6E56")
box_form(62, 354, 240, 56, "接续：普通形＋ようだ", "名词＋の・な形＋な＋ようだ", "#5F5E5A", "#444441", "#444441", note=True)

# 右组：ように 系
rrect(356, 112, 284, 326, 16, "#E6F1FB", "#185FA5")
ctext(498, 134, "ように 系・目的・変化", 13, "#0C447C", bold=True)
box_form(378, 150, 240, 56, "ように", "目的：为了・以便（可能・否定形）", "#185FA5", "#042C53", "#185FA5")
box_form(378, 218, 240, 56, "ようになる", "变得……（能力・习惯变化）", "#185FA5", "#042C53", "#185FA5")
box_form(378, 286, 240, 56, "ようにする", "设法做到（人为努力）", "#185FA5", "#042C53", "#185FA5")
box_form(378, 354, 240, 56, "ようとする", "正要・试图（意向形＋と）", "#185FA5", "#042C53", "#185FA5")

# 底部考点条
rrect(40, 458, 600, 48, 8, "#FAEEDA", "#854F0B")
ctext(340, 476, "N2 高频考点", 13, "#412402", bold=True)
ctext(340, 494, "ように表目的前接可能・否定形 ／ ようになる＋可能形 ／ ようだ(观察)≠そうだ(直观)≠らしい(依据)", 12, "#854F0B")

out = r"C:\学习\日语\语法\图片\よう_家族结构图.png"
img.save(out)
print("saved:", out)
