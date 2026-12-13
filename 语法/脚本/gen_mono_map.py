# -*- coding: utf-8 -*-
import os as _os; __file__ = _os.path.join(_os.path.dirname(_os.path.dirname(_os.path.abspath(__file__))), _os.path.basename(__file__))  # relocated: outputs go to parent dir
# もの句型功能地图（配套 B 站视频总结 BV1hpsnzsEMN）
import os
from PIL import Image, ImageDraw, ImageFont

OUT = r"F:\文档\B站视频分析总结\もの_句型功能地图.png"
MSYH  = r"C:\Windows\Fonts\msyh.ttc"
MSYHB = r"C:\Windows\Fonts\msyhbd.ttc"
MEI   = r"C:\Windows\Fonts\meiryo.ttc"
MEIB  = r"C:\Windows\Fonts\meiryob.ttc"
F = lambda p, s: ImageFont.truetype(p, s)

W, H = 1240, 930
img = Image.new("RGB", (W, H), "#FFFFFF")
d = ImageDraw.Draw(img)

def center(x, y, s, font, color):
    bb = d.textbbox((0, 0), s, font=font)
    d.text((x - (bb[2]-bb[0])//2, y), s, font=font, fill=color)

center(W//2, 28, "「もの」句型功能地图", F(MSYHB, 38), "#26215C")
center(W//2, 82, "もの＝“东西・道理”的形式名词：讲道理 / 表原因 / 强烈语气 / 转折 / 评价假设", F(MSYH, 22), "#534AB7")

d.rounded_rectangle([300, 126, 940, 178], radius=12, fill="#EEEDFE", outline="#534AB7", width=2)
center(620, 136, "動詞普通形 ＋ ものだ", F(MEIB, 26), "#26215C")
d.line([620, 182, 620, 214], fill="#534AB7", width=4)
d.polygon([(620, 224), (611, 210), (629, 210)], fill="#534AB7")

groups = [
    ("讲道理・感慨", "#EEEDFE", "#534AB7", "#26215C", [
        ("ものだ", "世之常理・感慨", "早いものだ"),
        ("ものではない", "（道理上）不该做", "言うものではない"),
        ("というものだ", "实在是…・这才叫", "惜しいというものだ"),
    ]),
    ("表原因・辩解", "#FAEEDA", "#854F0B", "#412402", [
        ("ものだから", "因为…（借口辩解）", "遅れたものだから"),
        ("だって～もの", "口语撒娇理由", "嫌いなんだもん"),
    ]),
    ("强烈语气", "#FCEBEB", "#A32D2D", "#501313", [
        ("ものか", "绝不会…（强否定）", "負けるものか"),
        ("ものを", "早…就好了（遗憾）", "言えばいいものを"),
    ]),
    ("转折", "#E6F1FB", "#185FA5", "#042C53", [
        ("ものの", "虽然…（但是）", "言ったものの"),
    ]),
    ("评价・假设", "#EAF3DE", "#3B6D11", "#173404", [
        ("ものがある", "实在令人…・有…之处", "感動させるものがある"),
        ("ものなら", "要是能…的话", "行けるものなら"),
    ]),
]
gw, gap = 232, 15
x0 = (W - 5*gw - 4*gap) // 2
for gi, (gname, fill, stroke, tcolor, cards) in enumerate(groups):
    gx = x0 + gi*(gw+gap)
    d.rounded_rectangle([gx, 240, gx+gw, 660], radius=16, fill="#FFFFFF", outline=stroke, width=2)
    d.rounded_rectangle([gx, 240, gx+gw, 284], radius=16, fill=fill, outline=stroke, width=2)
    d.rectangle([gx, 262, gx+gw, 284], fill=fill)
    center(gx+gw//2, 248, gname, F(MSYHB, 22), tcolor)
    yy = 300
    for title, mean, jp in cards:
        d.text((gx+14, yy), title, font=F(MEIB, 24), fill=tcolor)
        d.text((gx+14, yy+38), mean, font=F(MSYH, 19), fill=stroke)
        d.text((gx+14, yy+68), jp, font=F(MEI, 18), fill="#555555")
        yy += 118

d.rounded_rectangle([20, 690, 1220, 860], radius=18, fill="#E6F1FB", outline="#185FA5", width=2)
d.text((44, 708), "もの vs こと 四组判别式", font=F(MSYHB, 25), fill="#0C447C")
rows = [
    ("① ものだ vs ことだ", "ものだ＝世间常理・感慨（人人如此） vs ことだ＝对听话人的忠告（你要去做）"),
    ("② ものか vs ことか", "ものか＝强烈否定（绝不会） vs ことか＝强烈感叹（多么…啊）"),
    ("③ ものだから vs ことだから", "ものだから＝借口辩解 vs ことだから＝基于人的性格做推断"),
    ("④ ものの vs ものなら", "形近勿混：ものの＝转折（虽然…但是） vs ものなら＝假设（要是能…）"),
]
yy = 746
for a, b in rows:
    d.text((44, yy), a, font=F(MSYH, 21), fill="#0C447C")
    d.text((440, yy), b, font=F(MSYH, 21), fill="#333333")
    yy += 28
center(W//2, 872, "视频作业：彼は「お前なんかに負ける（　）！」→ 答案 B ものか（绝不会输给你）", F(MSYH, 21), "#A32D2D")

img.save(OUT)
print("PNG saved:", OUT)
