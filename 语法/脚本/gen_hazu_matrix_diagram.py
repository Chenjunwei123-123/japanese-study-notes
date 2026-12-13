# -*- coding: utf-8 -*-
"""はず 推测四格矩阵 概念图 PNG（2x 分辨率，供 docx 嵌入）。
渲染用「假名→Meiryo、其余→微软雅黑」逐字符分派，零缺字混排（复用 gen_muki_diagram.py 修好的方案）。"""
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
    """假名区・长音符・々 → Meiryo；其余（汉字/中文标点/拉丁）→ 微软雅黑。"""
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


size_cur = [13, False]
fill_cur = "#333"


def _layout_segs(text, size, bold):
    segs = _segments(text)
    total = 0
    for seg in segs:
        font = f(size, seg[2], bold)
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


# ================= はず 推测四格矩阵 =================
canvas()
ltext(40, 28, "はず 推测矩阵 —— 肯定/否定 × 现在/过去", 16, "#042C53", bold=True)
ltext(40, 54, "全部出自同一个「はず」：按理推测 → 肯定・否定・落空・后悔 四种形态", 12, "#5F5E5A")

# 2×2 矩阵（每格 235x86）
GW, GH = 235, 86
X1, X2, Y1, Y2 = 40, 290, 74, 170

# 左上：はずだ（teal）
rrect(X1, Y1, GW, GH, 10, "#E1F5EE", "#0F6E56")
ltext(X1 + 14, Y1 + 20, "はずだ ＝ 应该会", 14, "#04342C", bold=True)
ltext(X1 + 14, Y1 + 44, "按理推测成立（有依据的推量）", 11, "#0F6E56")
ltext(X1 + 14, Y1 + 66, "彼は来るはずだ", 12, "#0F6E56")

# 右上：ないはずだ（blue）
rrect(X2, Y1, GW, GH, 10, "#E6F1FB", "#185FA5")
ltext(X2 + 14, Y1 + 20, "ないはずだ ＝ 按理不会", 14, "#042C53", bold=True)
ltext(X2 + 14, Y1 + 44, "普通否定推测（语气平缓）", 11, "#185FA5")
ltext(X2 + 14, Y1 + 66, "彼は来ないはずだ", 12, "#185FA5")

# 左下：はずだった（amber）
rrect(X1, Y2, GW, GH, 10, "#FFF6E5", "#B87A00")
ltext(X1 + 14, Y2 + 20, "はずだった ＝ 本应该", 14, "#6B4A00", bold=True)
ltext(X1 + 14, Y2 + 44, "预想落空・与现实相反（のに）", 11, "#8A5A00")
ltext(X1 + 14, Y2 + 66, "出すはずだったのに…", 12, "#8A5A00")

# 右下：はずではなかった（coral）
rrect(X2, Y2, GW, GH, 10, "#FAECE7", "#993C1D")
ltext(X2 + 14, Y2 + 20, "はずではなかった ＝ 本不该", 14, "#4A1B0C", bold=True)
ltext(X2 + 14, Y2 + 44, "对已发生结果的后悔・计划外", 11, "#993C1D")
ltext(X2 + 14, Y2 + 66, "こんなはずではなかった", 12, "#993C1D")

# 右侧：はずがない 强度标注（红）
rrect(545, 74, 95, 182, 10, "#FBEAEA", "#C0392B")
ctext(592, 100, "はずがない", 13, "#6B1A0E", bold=True)
ctext(592, 124, "＝绝不可能", 13, "#C0392B", bold=True)
ctext(592, 152, "强断定否定", 11, "#C0392B")
ctext(592, 176, "强度远超", 11, "#5F5E5A")
ctext(592, 196, "ないはずだ", 11, "#5F5E5A")
ctext(592, 224, "絶対・そんな", 11, "#C0392B")
ctext(592, 242, "呼应", 11, "#C0392B")

# 底部口诀黄条
rrect(40, 262, 600, 30, 8, "#FFF6E5", "#B87A00")
ltext(56, 277, "口诀：按理不会=ないはずだ／绝不可能=はずがない／落空=はずだった／后悔=はずではなかった", 11.5, "#8A5A00")

img.save("C:/学习/日语/语法/图片/はず_推测四格矩阵图.png")
print("saved はず_推测四格矩阵图")
