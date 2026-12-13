# -*- coding: utf-8 -*-
"""うちに／上に 两份 N2 语法笔记：概念图 PNG + docx 生成 + 图片嵌入。"""
import os
import sys

sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
from gen_grammar_two import build, BASE  # noqa: E402

# ================= 概念图助手（对齐 gen_atte_diagrams.py） =================
from PIL import Image, ImageDraw, ImageFont

S = 2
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
    import math
    ang = math.atan2(y2 - y1, x2 - x1)
    for da in (2.6, -2.6):
        d.line([(x2 * S, y2 * S),
                ((x2 + 8 * math.cos(ang + da)) * S, (y2 + 8 * math.sin(ang + da)) * S)],
               fill=stroke, width=int(width * S))


# ================= うちに：时间窗与变化 =================
canvas()
ltext(40, 30, "～うちに ＝「状態が続いている間に（変わる前に）」", 15, "#042C53", jp=True, bold=True)
ltext(40, 58, "两用法：① 趁窗口期做完某事　② 期间过程中不知不觉发生变化", 12, "#5F5E5A")

# 状态窗口
rrect(60, 92, 560, 92, 14, "#E1F5EE", "#0F6E56")
ctext(340, 112, "状態が続く期間（うちの「窓」）", 13, "#04342C", jp=True, bold=True)
ctext(340, 134, "熱い／若い／忘れない／住んでいる", 12, "#0F6E56", jp=True)

# 窗口内两个用法点
line([(200, 138), (200, 156)], "#0F6E56", 1.5)
rrect(110, 158, 180, 42, 10, "#FFFFFF", "#0F6E56")
ctext(200, 174, "① 趁势做完（動作）", 12, "#04342C", jp=True, bold=True)
ctext(200, 190, "熱いうちに食べる", 11, "#0F6E56", jp=True)

line([(480, 138), (480, 156)], "#0F6E56", 1.5)
rrect(390, 158, 180, 42, 10, "#FFFFFF", "#185FA5")
ctext(480, 174, "② 不知不觉变化", 12, "#042C53", jp=True, bold=True)
ctext(480, 190, "住んでいるうちに慣れた", 11, "#185FA5", jp=True)

rrect(40, 216, 600, 32, 8, "#FFF6E5", "#B87A00")
ltext(58, 232, "うちは＝「期间内一直如此」（对比）　vs　うちに＝期间内的某时点（做完／变化）", 12, "#8A5A00")
ltext(40, 272, "三兄弟：うちに＝趁窗口・期间内变化／うちは＝期间对比／間に＝期间内某点完成", 12, "#5F5E5A")
img.save("C:/学习/日语/语法/图片/うちに_时间窗与变化图.png")
print("saved うちに diagram")

# ================= 上に：事项叠加 =================
canvas()
ltext(40, 30, "～上に ＝「～もそうだし、さらに～も」", 15, "#042C53", jp=True, bold=True)
ltext(40, 58, "在已有事项之上再叠加；前后必须同方向（好+好／坏+坏）", 12, "#5F5E5A")

# 积极叠加
rrect(60, 86, 280, 78, 10, "#E1F5EE", "#0F6E56")
ctext(200, 106, "好いこと（基礎）", 13, "#04342C", jp=True, bold=True)
ctext(200, 128, "駅に近い・頭がいい", 12, "#0F6E56", jp=True)
ctext(200, 148, "＋　上に", 12, "#0F6E56", jp=True, bold=True)

rrect(400, 86, 280, 78, 10, "#E1F5EE", "#0F6E56")
ctext(540, 106, "さらに好いこと（追加）", 13, "#04342C", jp=True, bold=True)
ctext(540, 128, "家賃も安い・性格もやさしい", 12, "#0F6E56", jp=True)
ctext(540, 148, "＝両方よい", 11, "#5F5E5A")

arrow(345, 125, 395, 125, "#0F6E56", 2)
ctext(370, 108, "叠加", 12, "#0F6E56", bold=True)

# 消极叠加
rrect(140, 172, 400, 34, 10, "#FAECE7", "#993C1D")
ctext(340, 189, "悪いこと＋悪いこと：道に迷った上に、財布も忘れた", 12, "#4A1B0C", jp=True)

rrect(40, 216, 600, 32, 8, "#FFF6E5", "#B87A00")
ltext(58, 232, "前后同方向是硬条件：× 値段が安い上に、まずい（一好一坏 → 上に不可）", 12, "#8A5A00")
ltext(40, 272, "四兄弟：上に＝叠加追加／ばかりか＝递进升级／おまけに＝口语附赠／し＝理由列举", 12, "#5F5E5A")
img.save("C:/学习/日语/语法/图片/上に_事项叠加图.png")
print("saved 上に diagram")

# ================= うちに docx =================
build(
    os.path.join(BASE, "うちに_趁与期间变化_语法笔记.docx"),
    "～うちに（趁……的时候／在……过程中不知不觉）",
    "N2 文法札记 · 薰 ｜ 标签：形式名詞／期間の窓・変化／「趁……／在……过程中」",
    ketsuzoku=[
        ("・動詞辞書形／ている形／ない形 ＋ うちに：熱いうちに・住んでいるうちに・忘れないうちに", True),
        ("・い形容詞 ＋ うちに：若いうちに・明るいうちに", True),
        ("・な形容詞（な）／名詞（の）＋ うちに：元気なうちに・休みのうちに", True),
        ("→ 「うちは」＝期间内一直如此（对比）；「うちに」＝期间内的某时点（做完动作／发生变化）。", False),
    ],
    imi=[
        ("・用法①：状态还在持续的「窗口期」内，趁势把某事做完。中文「趁……的时候」。", True),
        ("・用法②：ているうちに／ないうちに → 在某期间的过程中，不知不觉发生了变化。中文「在……过程中（不知不觉）」。", True),
        ("・核心义＝「～という状態が続いている間に（変化する前に）」。", True),
    ],
    examples=[
        ("熱いうちにお召し上がりください。", "请趁热吃。"),
        ("若いうちに、いろいろな国を旅行したい。", "想趁年轻去各个国家旅行。"),
        ("覚えているうちに、ノートに書いておこう。", "趁还记得，先写到笔记本上吧。"),
        ("忘れないうちに、宿題をしてしまおう。", "趁还没忘，把作业做完吧。"),
        ("日本に住んでいるうちに、日本料理が好きになった。", "在日本住的过程中，不知不觉喜欢上了日本菜。"),
        ("何度も聞いているうちに、歌詞を覚えてしまった。", "反复听的过程中，不知不觉把歌词记住了。"),
    ],
    points=[
        "两用法要分清：① 趁窗口期做完（若いうちに…する）；② 期间过程中发生变化（ているうちに～になる・～てしまう）。",
        "ない形＋うちに＝「趁还没……」（忘れないうちに・冷めないうちに），N2 填空高频。",
        "うちに vs うちは：うちは 表「该期间内一直如此」，常与前后对比（子どものうちは遊ぶのが仕事だ）；うちに 是期间内某一时点的动作或变化。",
        "うちに vs 間に：間に 只要求动作落在期间内的某一点（夏休みの間にレポートを書く）；うちに 多带「趁状态未变」的紧迫感，且表「变化」时只能用うちに。",
        "表「变化」的后项多为非意志的自然变化：慣れた・好きになった・覚えてしまった。",
        "「変化する前に」的语感可用「ないうちに」替换「前に」：忘れる前に ＝ 忘れないうちに。",
        "一般・常态的事不能用うちに（× 暇なうちに遊びに来て → 暇なときに）。",
    ],
    rows=[
        ("～うちに（状態）", "趁……的时候", "窗口期，趁状态未变做完"),
        ("～ないうちに", "趁还没……", "状态变坏之前完成"),
        ("～ているうちに", "在……过程中", "不知不觉发生变化"),
        ("～うちは", "在……期间（一直）", "期间对比，无变化点"),
        ("～間に", "在……期间内", "动作落在期间的某一点"),
        ("～ながら", "一边……一边", "同时进行，非窗口／变化"),
    ],
    renshuu=[
        ("・熱い（　）食べてください。→ うちに", True),
        ("・日本に住んで（　）、漢字が読めるようになった。→ いるうちに", True),
        ("・忘れ（　）メモしておこう。→ ないうちに", True),
        ("・「暇なうちに遊びに来て」は正しい？→ ×（一般常态用「とき」；うちに 需要「窗口期／变化」语感）", True),
    ],
)

# ================= 上に docx =================
build(
    os.path.join(BASE, "上に_加上况且_语法笔记.docx"),
    "～上に（加上／而且）",
    "N2 文法札记 · 薰 ｜ 标签：形式名詞／追加・累加／「加上……／而且……」",
    ketsuzoku=[
        ("・動詞普通形 ＋ 上に：趣味がある上に・道に迷った上に", True),
        ("・い形容詞 ＋ 上に：値段が安い上に・上手な上に", True),
        ("・な形容詞語幹（な）／名詞（である／の）＋ 上に：静かな上に・経験者である上に・医者の上に", True),
        ("→ 前项已有事项之上再叠加；前后必须同方向（好+好／坏+坏）。", False),
    ],
    imi=[
        ("・在某事项之上再叠加同类事项。中文「加上／而且／不仅……还……」。", True),
        ("・前后同方向：いいこと＋いいこと、悪いこと＋悪いこと。一好一坏不能用。", True),
        ("・核心义＝「～だけでなく、さらに～も」。", True),
    ],
    examples=[
        ("このマンションは駅に近い上に、家賃も安い。", "这栋公寓离车站近，房租还便宜。"),
        ("彼は頭がいい上に、性格もやさしい。", "他脑子好，人还温柔。"),
        ("この店は料理がおいしい上に、サービスも行き届いている。", "这家店菜好吃，服务还周到。"),
        ("道に迷った上に、財布も忘れてしまった。", "迷了路，还忘了带钱包。"),
        ("病気の上に、仕事でも失敗してしまった。", "生了病，工作上还出了错。"),
        ("会費が高い上に、料理もまずかった。", "会费贵，菜还难吃。"),
    ],
    points=[
        "上に＝「～もそうだし、さらに～も」，前后同方向叠加。方向不一致是 N2 陷阱（× 安い上に、まずい）。",
        "书面・正式语感，口语也常用；后项多为陈述事实，一般不接命令・劝诱。",
        "上に vs ばかりか／ばかりでなく：「不仅～还～」强调递进程度，后项可以接意志・命令；上に 后项多为客观陈述。",
        "上に vs おまけに：おまけに 更口语，带「额外还附上」的语感，多接略带消极・意外的事项。",
        "上に vs し：し 是口语列举多个理由；上に 强调在已有事项上追加一个并列事项。",
        "注意区分「た形＋うえで」（在……之后／在……方面）——形态相近但完全是另一个句型。",
    ],
    rows=[
        ("～上に", "加上、而且", "已有事项上叠加，前后同方向"),
        ("～ばかりか", "不仅……还……", "递进升级，后项可接意志"),
        ("～おまけに", "而且（还附上）", "口语，略带消极・意外"),
        ("～し", "又……又……", "口语列举理由"),
        ("～そのうえ", "而且", "同义，书面中性"),
        ("～うえで", "在……之后／方面", "た形＋うえで，另一句型勿混"),
    ],
    renshuu=[
        ("・このアパートは安い（　）、日当たりもいい。→ 上に", True),
        ("・彼は遅刻した（　）、宿題も忘れた。→ 上に", True),
        ("・「安い上に、まずい」は正しい？→ ×（前后方向不一致，上に 要求同方向叠加）", True),
        ("・「うえで」と「うえに」の違いは？→ うえで＝た形＋「在……之后／方面」；うえに＝同类事项叠加", True),
    ],
)

# ================= 概念图嵌入（已嵌入则跳过） =================
from docx import Document  # noqa: E402
from docx.enum.text import WD_ALIGN_PARAGRAPH  # noqa: E402
from docx.shared import Inches  # noqa: E402

DIAGRAMS = [
    ("うちに_趁与期间变化_语法笔记.docx", "图片/うちに_时间窗与变化图.png"),
    ("上に_加上况且_语法笔记.docx", "图片/上に_事项叠加图.png"),
]
for name, png in DIAGRAMS:
    path = os.path.join(BASE, name)
    doc = Document(path)
    if doc.inline_shapes:
        print("already embedded, skip:", name)
        continue
    idx = next(i for i, p in enumerate(doc.paragraphs) if p.text.startswith("1. 接続"))
    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p.add_run().add_picture(os.path.join(BASE, png), width=Inches(5.8))
    doc.paragraphs[idx]._p.addprevious(p._p)
    doc.save(path)
    print("diagram embedded:", name)
