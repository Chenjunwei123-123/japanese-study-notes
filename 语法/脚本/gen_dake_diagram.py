# -*- coding: utf-8 -*-
"""だけ 五用法概念图 PNG（680x340，S=2 倍率；配色/画法对齐 gen_atte_diagrams.py）。"""
import math

from PIL import Image, ImageDraw, ImageFont

S = 2
W, H = 680 * S, 340 * S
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
                        fill=fill, outline=outline, width=int(max(width, 1) * S))


def line(pts, stroke="#888780", width=1.5):
    d.line([(x * S, y * S) for x, y in pts], fill=stroke, width=int(width * S))


def arrow(x1, y1, x2, y2, stroke="#888780", width=1.5):
    line([(x1, y1), (x2, y2)], stroke, width)
    ang = math.atan2(y2 - y1, x2 - x1)
    for da in (2.6, -2.6):
        d.line([(x2 * S, y2 * S),
                ((x2 + 7 * math.cos(ang + da)) * S, (y2 + 7 * math.sin(ang + da)) * S)],
               fill=stroke, width=int(width * S))


canvas()

# 标题区
ltext(40, 30, "～だけ ＝「限定（〜以外はない）」が核心", 15, "#042C53", jp=True, bold=True)
ltext(40, 58, "接続：形2＋な＋だけ／名・動・い形は直接＋だけ。核心に に・で・も が付いて派生する。", 11.5, "#5F5E5A", jp=True)

# 中心节点
rrect(240, 82, 200, 40, 12, "#E1F5EE", "#0F6E56", 2)
ctext(340, 102, "だけ：限定・最小限", 14, "#04342C", jp=True, bold=True)
line([(340, 122), (340, 138)], "#0F6E56", 2)
line([(96, 138), (584, 138)], "#0F6E56", 2)

cards = [
    # x, fill, outline, 标题, 中文, 例文, 訳, 接续提示
    (40,  "#E1F5EE", "#0F6E56", "① 限定",     "只・仅仅",   "君だけが好き",     "我只喜欢你",   "だけが／だけを"),
    (162, "#E6F1FB", "#185FA5", "② 最大限度", "尽可能・尽情", "好きなだけ食べる", "请尽情地吃",   "できるだけ／あるだけ"),
    (284, "#FAECE7", "#993C1D", "③ だけでなく", "不仅…而且", "英語だけでなく",   "不只是英语",   "＋も／まで／さえ"),
    (406, "#FFF6E5", "#B87A00", "④ だけでは", "光…可不够", "謝るだけでは",     "光道歉不行",   "後件＝否定・消極"),
    (528, "#E1F5EE", "#0F6E56", "⑤ だけに",   "正因为…",   "日曜日だけに",     "正因为是周日", "後件＝評価・感情"),
]

for x, fill, outline, title, cn, jp_ex, cn_ex, hint in cards:
    cx = x + 56
    arrow(cx, 138, cx, 148, outline, 1.5)
    rrect(x, 148, 112, 118, 10, fill, outline, 1.5)
    ctext(cx, 168, title, 11.5, outline, jp=True, bold=True)
    ctext(cx, 190, cn, 11, "#333333")
    ctext(cx, 212, jp_ex, 10, outline, jp=True)
    ctext(cx, 233, cn_ex, 10, "#5F5E5A")
    ctext(cx, 253, hint, 9, outline, jp=True)

# 警示条：最易混的三组
rrect(40, 278, 600, 30, 8, "#FFF6E5", "#B87A00")
ltext(56, 293, "辨析：だけ＝客观限定（中性）／ばかり＝「净是」带不满／しか＝必须否定呼应／のみ＝书面「仅」", 11, "#8A5A00")

ltext(40, 326, "「〜ただけ」＝只是做过（見ただけ）；「〜ただけに」＝正因做过而格外…（N2 高频对比）", 11, "#5F5E5A")

img.save("C:/学习/日语/语法/图片/だけ_五用法概念图.png")
print("saved だけ_五用法概念图.png")
