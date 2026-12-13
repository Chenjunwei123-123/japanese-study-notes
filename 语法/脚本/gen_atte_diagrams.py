# -*- coding: utf-8 -*-
"""とあって／にあって／にあたって 概念图 PNG（2x 分辨率，供 docx 嵌入），布局对齐 gen_beki_diagram.py。"""
import math

from PIL import Image, ImageDraw, ImageFont

S = 2  # 缩放倍率（对应 680x300 的坐标）
W, H = 680 * S, 300 * S
FONT_CN = "C:/Windows/Fonts/msyh.ttc"
FONT_JP = "C:/Windows/Fonts/meiryo.ttc"

img = None
d = None


def canvas():
    global img, d
    img = Image.new("RGB", (W, H), "#FFFFFF")
    d = ImageDraw.Draw(img)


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


def circle(cx, cy, r, fill, outline, width=2):
    d.ellipse([(cx - r) * S, (cy - r) * S, (cx + r) * S, (cy + r) * S],
              fill=fill, outline=outline, width=width * S)


def arrow(x1, y1, x2, y2, stroke="#888780", width=1.5):
    line([(x1, y1), (x2, y2)], stroke, width)
    ang = math.atan2(y2 - y1, x2 - x1)
    for da in (2.6, -2.6):
        d.line([(x2 * S, y2 * S),
                ((x2 + 8 * math.cos(ang + da)) * S, (y2 + 8 * math.sin(ang + da)) * S)],
               fill=stroke, width=int(width * S))


# ================= とあって：原因→结果 =================
canvas()
ltext(40, 32, "～とあって ＝「と（特殊事態）＋あって（有）」", 15, "#042C53", jp=True, bold=True)
ltext(40, 60, "前项＝不寻常的状況　→　後项＝随之而来的特別結果・様子（書面・報道体）", 12, "#5F5E5A")

rrect(40, 95, 250, 105, 10, "#E1F5EE", "#0F6E56")
ctext(165, 130, "特別な状況", 14, "#04342C", jp=True, bold=True)
ctext(165, 158, "連休・台風接近・無料セール", 12, "#0F6E56", jp=True)
ctext(165, 180, "＝不寻常・罕见", 11, "#5F5E5A")
arrow(300, 147, 380, 147, "#993C1D", 2)
ctext(340, 128, "导致", 12, "#993C1D", bold=True)
rrect(390, 95, 250, 105, 10, "#FAECE7", "#993C1D")
ctext(515, 130, "特別な結果・様子", 14, "#4A1B0C", jp=True, bold=True)
ctext(515, 158, "大混雑・全便欠航・店が賑わう", 12, "#993C1D", jp=True)
ctext(515, 180, "＝描述性既成事実", 11, "#5F5E5A")

rrect(40, 215, 600, 32, 8, "#FFF6E5", "#B87A00")
ltext(58, 231, "後件は「描述性結果」限定：× 命令・勧誘・意志（× ～とあって、急ごう）", 12, "#8A5A00", jp=True)
ltext(40, 272, "三兄弟：とあって＝原因→結果／にあって＝身处環境／にあたって＝重要節目", 12, "#5F5E5A")
img.save("C:/学习/日语/语法/图片/とあって_原因结果图.png")
print("saved とあって")

# ================= にあって：身处环境之中 =================
canvas()
ltext(40, 32, "～にあって ＝「に＋ある」＝身处・存在于", 15, "#042C53", jp=True, bold=True)
ltext(40, 60, "名詞＋にあって；書面語。口語＝「～の中で／の下で」", 12, "#5F5E5A")

rrect(120, 85, 440, 125, 16, "#E6F1FB", "#185FA5")
ctext(340, 110, "特別な環境・時期・立場", 14, "#042C53", jp=True, bold=True)
rrect(150, 130, 170, 60, 10, "#FFFFFF", "#185FA5")
ctext(235, 160, "身を置く主体", 13, "#042C53", jp=True, bold=True)
arrow(325, 160, 355, 160, "#185FA5", 2)
rrect(360, 130, 170, 60, 10, "#FFFFFF", "#185FA5")
ctext(445, 152, "環境に応じた", 12, "#042C53", jp=True)
ctext(445, 172, "状態・行動", 13, "#042C53", jp=True, bold=True)

rrect(40, 228, 600, 32, 8, "#FFF6E5", "#B87A00")
ltext(58, 244, "vs において＝只是「在～」的坐标；にあって＝强调「身处其中、受环境影响」", 12, "#8A5A00")
ltext(40, 278, "後件積極・消極均可。例：競争社会にあって／危機にあって／戦時下にあって", 12, "#5F5E5A", jp=True)
img.save("C:/学习/日语/语法/图片/にあって_环境处境图.png")
print("saved にあって")

# ================= にあたって：重要时间节点 =================
canvas()
ltext(40, 32, "～にあたって ＝ 当たる「面对・碰上」重要節点", 15, "#042C53", jp=True, bold=True)
ltext(40, 60, "動詞辞書形／名詞＋にあたって；只用于重要・特別的時間节点（書面語）", 12, "#5F5E5A")

line([(60, 185), (620, 185)], "#888780", 2)
for tx in (120, 230, 450, 560):
    line([(tx, 178), (tx, 192)], "#888780", 1.2)
circle(340, 185, 16, "#FAECE7", "#993C1D", 2)
arrow(340, 166, 340, 126, "#0F6E56", 2)
ctext(340, 215, "重要な節目", 13, "#4A1B0C", jp=True, bold=True)
ctext(340, 236, "開業・卒業・訪日・開会", 12, "#993C1D", jp=True)

rrect(240, 70, 200, 52, 10, "#E1F5EE", "#0F6E56")
ctext(340, 88, "準備・決意・感謝・挨拶", 13, "#04342C", jp=True, bold=True)
ctext(340, 108, "など鄭重な行動", 12, "#0F6E56", jp=True)

rrect(55, 95, 150, 52, 10, "#F2F2F0", "#888780")
ctext(130, 113, "～に先立って", 12, "#333333", jp=True, bold=True)
ctext(130, 131, "节点之前的先行準備", 11, "#5F5E5A")
rrect(475, 95, 150, 52, 10, "#FAECE7", "#993C1D")
ctext(550, 113, "× 日常小事", 12, "#4A1B0C", bold=True)
ctext(550, 131, "× 食事をするにあたって", 10, "#993C1D", jp=True)

rrect(40, 258, 600, 30, 8, "#FFF6E5", "#B87A00")
ltext(58, 273, "「あたって」当たる＝面对節点　⇔　「あって」ある＝身处環境　⇔　「とあって」原因→結果", 12, "#8A5A00")
img.save("C:/学习/日语/语法/图片/にあたって_时间节点图.png")
print("saved にあたって")
