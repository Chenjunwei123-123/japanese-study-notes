# -*- coding: utf-8 -*-
"""ばかり家族结构图 PNG（2x 分辨率，供 docx 嵌入），布局对齐会话内 SVG 图。"""
from PIL import Image, ImageDraw, ImageFont

S = 2  # 缩放倍率（对应 680x664 的 SVG 坐标）
W, H = 680 * S, 664 * S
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

def box_form(x, y, w, h, name, desc, stroke, tcol, scol, note=False, jp=True):
    rrect(x, y, w, h, 8, "#F1EFE8" if note else "#FFFFFF", stroke)
    if note:
        ctext(x + w / 2, y + 20, name, 12, "#444441")
        ctext(x + w / 2, y + 40, desc, 12, "#444441")
    else:
        ctext(x + w / 2, y + 20, name, 13, tcol, jp=jp, bold=True)
        ctext(x + w / 2, y + 40, desc, 12, scol)

# 顶部词源条
rrect(40, 40, 600, 36, 8, "#F1EFE8", "#888780")
ctext(340, 58, "はかる（図る・測る・量る）→ 古语「谋划・测量・估量」＝ 划定范围／程度", 13, "#444441", bold=True)

# 中心节点
rrect(296, 88, 88, 36, 8, "#185FA5", "#185FA5")
ctext(340, 106, "ばかり", 15, "#FFFFFF", jp=True, bold=True)
line([(340, 124), (340, 133)])
line([(182, 133), (498, 133)])
line([(182, 133), (182, 142)])
line([(498, 133), (498, 142)])

# 左组：本家・副助詞用法
rrect(40, 142, 284, 316, 16, "#E1F5EE", "#0F6E56")
ctext(182, 158, "本家・副助詞用法", 13, "#085041", bold=True)
box_form(62, 170, 240, 56, "数量詞＋ばかり", "大约・左右（≈ぐらい）", "#0F6E56", "#04342C", "#0F6E56")
box_form(62, 236, 240, 56, "名・てばかり（いる）", "光・净・一直（责备）", "#0F6E56", "#04342C", "#0F6E56")
box_form(62, 302, 240, 56, "動詞た形＋ばかり", "刚刚（心理时间）", "#0F6E56", "#04342C", "#0F6E56")
box_form(62, 368, 240, 56, "限定・程度・时间", "全部从「划范围」引申", "#5F5E5A", "#444441", "#444441", note=True)

# 右组：句型派生
rrect(356, 142, 284, 316, 16, "#E6F1FB", "#185FA5")
ctext(498, 158, "句型派生（接续决定意思）", 13, "#0C447C", bold=True)
box_form(378, 170, 240, 56, "ばかりでなく／ばかりか", "不仅・不只（呼应 まで／さえ）", "#185FA5", "#042C53", "#185FA5")
box_form(378, 236, 240, 56, "動詞た形＋ばかりに", "正因为（后件消极・后悔）", "#185FA5", "#042C53", "#185FA5")
box_form(378, 302, 240, 56, "変化動詞＋ばかりだ", "越来越（单方向发展）", "#185FA5", "#042C53", "#185FA5")
box_form(378, 368, 240, 56, "添加・原因・变化", "ばかりか ≠ どころか", "#5F5E5A", "#444441", "#444441", note=True)

# 底部：句尾・比况系
rrect(40, 472, 600, 104, 16, "#FAEEDA", "#854F0B")
ctext(340, 490, "句尾・比况系（接在句末）", 13, "#412402", bold=True)
box_form(62, 504, 268, 56, "とばかりに", "仿佛在说～似的（态度当言语）", "#854F0B", "#412402", "#854F0B")
box_form(350, 504, 268, 56, "んばかり（に／の）", "几乎要（书面）する→せん", "#854F0B", "#412402", "#854F0B")

# 底部考点条
rrect(40, 590, 600, 54, 8, "#FCEBEB", "#A32D2D")
ctext(340, 608, "N2 高频考点", 13, "#501313", bold=True)
ctext(340, 628, "たばかり（心理）≠たところ ／ ばかりに（消极）≠だけに ／ ばかり（主观不满）≠だけ", 12, "#791F1F")

out = r"C:\学习\日语\语法\图片\ばかり_家族结构图.png"
img.save(out)
print("saved:", out)
