# -*- coding: utf-8 -*-
"""限り系十一形态 概念图 PNG（2x 分辨率，供 docx 嵌入），布局对齐 gen_atte_diagrams.py。"""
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


def arrow(x1, y1, x2, y2, stroke="#888780", width=1.5):
    line([(x1, y1), (x2, y2)], stroke, width)
    ang = math.atan2(y2 - y1, x2 - x1)
    for da in (2.6, -2.6):
        d.line([(x2 * S, y2 * S),
                ((x2 + 8 * math.cos(ang + da)) * S, (y2 + 8 * math.sin(ang + da)) * S)],
               fill=stroke, width=int(width * S))


C_TEAL_BG, C_TEAL_ED, C_TEAL_TX = "#E1F5EE", "#0F6E56", "#04342C"
C_BLUE_BG, C_BLUE_ED, C_BLUE_TX = "#E6F1FB", "#185FA5", "#042C53"
C_CORAL_BG, C_CORAL_ED, C_CORAL_TX = "#FAECE7", "#993C1D", "#4A1B0C"

# ================= 全景图：限り家族・十一形态五大分区 =================
canvas()
ltext(40, 28, "「～限り」家族・十一形态全景图", 16, "#042C53", bold=True)
ltext(40, 54, "「限り＝界限・范围」→ 所有句型都围绕「限定一个范围」展开", 12, "#5F5E5A")

# Row 1：三区
zones_r1 = [
    (40, 192, C_TEAL_BG, C_TEAL_ED, C_TEAL_TX, "【条件限定】范围持续成立", [
        ("限り（は）", "只要…就"),
        ("ない限り", "只要不…就（不）"),
    ]),
    (244, 192, C_BLUE_BG, C_BLUE_ED, C_BLUE_TX, "【对象限定】锁定谁・锁定何时", [
        ("に限る", "…最好"),
        ("に限り", "仅限（公告体）"),
        ("に限って", "偏偏・唯独"),
    ]),
    (448, 192, C_CORAL_BG, C_CORAL_ED, C_CORAL_TX, "【范围收放】扩出去・收进来", [
        ("に限らず", "不仅限于…"),
        ("限りでは", "据…（所知）"),
    ]),
]
for x, w, bg, ed, tx, head, items in zones_r1:
    rrect(x, 76, w, 96, 10, bg, ed)
    ltext(x + 12, 88, head, 12, tx, bold=True)
    for i, (form, zh) in enumerate(items):
        ltext(x + 12, 108 + i * 20, form, 12, tx, jp=True, bold=True)
        ltext(x + 12 + 72, 108 + i * 20, zh, 11, "#5F5E5A")

# Row 2：两区
zones_r2 = [
    (40, 288, C_TEAL_BG, C_TEAL_ED, C_TEAL_TX, "【极限・终点】顶点与截止线", [
        ("限りだ", "…极了（感情顶点）"),
        ("を限りに", "以…为最后（时间终点）"),
    ]),
    (352, 288, C_CORAL_BG, C_CORAL_ED, C_CORAL_TX, "【部分否定】不是全部如此", [
        ("とは限らない", "未必（推测层面）"),
        ("わけではない", "并非（陈述层面）"),
    ]),
]
for x, w, bg, ed, tx, head, items in zones_r2:
    rrect(x, 182, w, 74, 10, bg, ed)
    ltext(x + 12, 194, head, 12, tx, bold=True)
    for i, (form, zh) in enumerate(items):
        ltext(x + 12, 214 + i * 20, form, 12, tx, jp=True, bold=True)
        ltext(x + 12 + 100, 214 + i * 20, zh, 11, "#5F5E5A")

rrect(40, 264, 600, 24, 6, "#FFF6E5", "#B87A00")
ltext(58, 276, "记忆锚点：「に」限对象／「を」画时间终点线／「ない限り」＝不…就不…／末尾两张＝部分否定", 11, "#8A5A00")
img.save("C:/学习/日语/语法/图片/限り_十一形态家族全景图.png")
print("saved 限り 全景图")

# ================= 部分否定对比：とは限らない vs わけではない =================
canvas()
ltext(40, 28, "部分否定二兄弟：とは限らない ／ わけではない", 15, "#042C53", bold=True)
ltext(40, 54, "都不是「全盘否定」，而是否定「全部如此」——一个在推测层、一个在陈述层", 12, "#5F5E5A")

rrect(40, 78, 290, 150, 10, C_BLUE_BG, C_BLUE_ED)
ctext(185, 98, "～とは限らない「未必」", 14, C_BLUE_TX, jp=True, bold=True)
ltext(56, 122, "推测层面：不能断定一定…", 12, C_BLUE_TX)
ltext(56, 148, "有名だからといって、", 11, C_BLUE_ED, jp=True)
ltext(56, 166, "うまいとは限らない。", 11, C_BLUE_ED, jp=True)
ltext(56, 190, "呼应：からといって／必ずしも…ない", 11, "#5F5E5A")

rrect(350, 78, 290, 150, 10, C_CORAL_BG, C_CORAL_ED)
ctext(495, 98, "～わけではない「并非」", 14, C_CORAL_TX, jp=True, bold=True)
ltext(366, 122, "陈述层面：并非全盘如此", 12, C_CORAL_TX)
ltext(366, 148, "嫌いなわけではないが、", 11, C_CORAL_ED, jp=True)
ltext(366, 166, "毎日は食べない。", 11, C_CORAL_ED, jp=True)
ltext(366, 190, "呼应：必ずしも～ない", 11, "#5F5E5A")

arrow(335, 153, 345, 153, "#888780", 1.5)
rrect(170, 236, 340, 26, 6, "#F2F2F0", "#888780")
ctext(340, 249, "可互换的场合不少：区别＝「不一定」(推测) vs「并不是」(陈述)", 11, "#555555")
rrect(40, 268, 600, 24, 6, "#FFF6E5", "#B87A00")
ltext(58, 280, "× わけがない＝「绝不可能」（全盘否定）——一字之差，否定范围全盘反转", 11, "#8A5A00")
img.save("C:/学习/日语/语法/图片/とは限らない_わけではない_部分否定对比图.png")
print("saved 部分否定对比图")
