# -*- coding: utf-8 -*-
"""向き／向け 概念图 PNG（2x 分辨率，供 docx 嵌入），布局对齐 gen_atte_diagrams.py。"""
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


def _is_jp_char(ch):
    """假名区・长音符・々 → Meiryo；其余（汉字/中文标点/拉丁）→ 微软雅黑。
    msyh 覆盖 GB18030 全部 BMP 汉字（含 組/込/読 等日文汉字），可零缺字混排。"""
    o = ord(ch)
    return 0x3040 <= o <= 0x30FF or o == 0x3005


def _segments(text):
    segs = []
    for ch in text:
        jp = _is_jp_char(ch)
        if segs and segs[-1][2] == jp:
            segs[-1][0] += ch
        else:
            segs.append([ch, 0, jp])
    return segs


def _layout_segs(text, size, bold, force_jp=None):
    segs = _segments(text)
    total = 0
    for seg in segs:
        jp = seg[2] if force_jp is None else force_jp
        font = f(size, jp, bold)
        box = d.textbbox((0, 0), seg[0], font=font)
        seg[1] = box[2] - box[0]
        total += seg[1]
    return segs, total


def _draw_segs(x, y, segs):
    """从 x（左侧起点）开始逐段绘制，y 为垂直中线。"""
    for text, w, jp in segs:
        font = f(size_cur[0], jp, size_cur[1])
        box = d.textbbox((0, 0), text, font=font)
        d.text((x * S - box[0], y * S - (box[3] - box[1]) / 2 - box[1]), text,
               font=font, fill=fill_cur)
        x += w / S
    return x


size_cur = [13, False]
fill_cur = "#333"


def ltext(x, y, text, size=13, fill="#333", jp=False, bold=False):
    global size_cur, fill_cur
    size_cur, fill_cur = [size, bold], fill
    segs, _ = _layout_segs(text, size, bold)
    _draw_segs(x, y, segs)


def ctext(x, y, text, size=13, fill="#333", jp=False, bold=False):
    global size_cur, fill_cur
    size_cur, fill_cur = [size, bold], fill
    segs, total = _layout_segs(text, size, bold)
    _draw_segs(x - total / S / 2, y, segs)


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


# ================= 向き vs 向け：一图分清 =================
canvas()
ltext(40, 30, "向き vs 向け —— 「性质上合适」与「专门面向」", 16, "#042C53", jp=True, bold=True)
ltext(40, 56, "同源于「向く」：向き＝状态性质（自动）；向け＝人为指向（他动词向ける）", 12, "#5F5E5A", jp=True)

# 左框：向き（teal）
rrect(40, 78, 285, 130, 12, "#E1F5EE", "#0F6E56")
ctext(182, 102, "～向き ＝ 恰好适合", 15, "#04342C", jp=True, bold=True)
ctext(182, 128, "物・内容の性質が ○○に合っている", 12, "#0F6E56", jp=True)
ltext(56, 152, "・子供向きの番組＝内容碰巧适合儿童", 12, "#0F6E56", jp=True)
ltext(56, 174, "・このゲームは初心者向きだ", 12, "#0F6E56", jp=True)
ltext(56, 196, "＝客观属性，不问制作意图", 11, "#5F5E5A")

# 右框：向け（coral）
rrect(355, 78, 285, 130, 12, "#FAECE7", "#993C1D")
ctext(497, 102, "～向け ＝ 专门做给", 15, "#4A1B0C", jp=True, bold=True)
ctext(497, 128, "作り手が ○○を対象に作る・送る", 12, "#993C1D", jp=True)
ltext(371, 152, "・子供向けの番組＝专为儿童制作", 12, "#993C1D", jp=True)
ltext(371, 174, "・若者向けにアプリを開発する", 12, "#993C1D", jp=True)
ltext(371, 196, "＝制作者意图，目标对象明确", 11, "#5F5E5A")

# 中间 VS 圆
d.ellipse([(320 - 16) * S, (143 - 16) * S, (320 + 16) * S, (143 + 16) * S],
          fill="#FFFFFF", outline="#888780", width=2 * S)
ctext(320, 143, "VS", 13, "#333", bold=True)

# 判断技巧黄条
rrect(40, 222, 600, 34, 8, "#FFF6E5", "#B87A00")
ltext(56, 239, "接续口诀：谓语是「作る・書く・売る・送る」→向け（に）；谈「性質・内容」→向き", 12, "#8A5A00", jp=True)

# 底部补充
ltext(40, 278, "向き另有「朝向」義（南向きの部屋）・慣用「知らん向き」；向け另有「～に向けて」＝朝着目標", 11, "#5F5E5A", jp=True)

img.save("C:/学习/日语/语法/图片/向き向け_适合与面向对比图.png")
print("saved 向き向け_适合与面向对比图")
