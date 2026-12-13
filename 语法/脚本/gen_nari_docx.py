# -*- coding: utf-8 -*-
"""生成「なり_五形态用法_语法笔记.docx」，格式/配色对齐既有语法笔记脚本。"""
import os as _os; __file__ = _os.path.join(_os.path.dirname(_os.path.dirname(_os.path.abspath(__file__))), _os.path.basename(__file__))  # relocated: outputs go to parent dir
from docx import Document
from docx.shared import Pt, RGBColor
from docx.oxml.ns import qn

EA = "微软雅黑"
JP = "Meiryo"

doc = Document()

style = doc.styles["Normal"]
style.font.name = EA
style.font.size = Pt(11)
style.element.rPr.rFonts.set(qn("w:eastAsia"), EA)

def set_run_font(run, size=11, color=None, bold=False, jp=False):
    run.font.size = Pt(size)
    run.font.bold = bold
    f = JP if jp else EA
    run.font.name = f
    rPr = run._element.get_or_add_rPr()
    rPr.rFonts.set(qn("w:eastAsia"), f)
    rPr.rFonts.set(qn("w:ascii"), f)
    rPr.rFonts.set(qn("w:hAnsi"), f)
    if color is not None:
        run.font.color.rgb = color

def para(text="", size=11, color=None, bold=False, jp=False, align=None):
    p = doc.add_paragraph()
    if align is not None:
        p.alignment = align
    if text:
        r = p.add_run(text)
        set_run_font(r, size, color, bold, jp)
    return p

RED   = RGBColor(0xC0, 0x39, 0x2B)
BLUE  = RGBColor(0x2E, 0x5C, 0x8A)
GREEN = RGBColor(0x55, 0x6B, 0x55)
AMBER = RGBColor(0xB8, 0x7A, 0x00)
GREY  = RGBColor(0x55, 0x55, 0x55)

def add_table(rows_data, headers):
    table = doc.add_table(rows=1, cols=len(headers))
    table.style = "Light Grid Accent 1"
    for c, txt in zip(table.rows[0].cells, headers):
        r = c.paragraphs[0].add_run(txt); set_run_font(r, 11, None, True)
    for row in rows_data:
        cells = table.add_row().cells
        for i, (cell, txt) in enumerate(zip(cells, row)):
            jp = i != len(row) - 1  # 说明列用中文
            r = cell.paragraphs[0].add_run(txt); set_run_font(r, 11, None, False, jp)

def example(jp, zh):
    p1 = doc.add_paragraph()
    r = p1.add_run("例："); set_run_font(r, 11, BLUE, True)
    r2 = p1.add_run(jp); set_run_font(r2, 11, None, False, True)
    p2 = doc.add_paragraph()
    r3 = p2.add_run("訳："); set_run_font(r3, 11, GREEN, True)
    r4 = p2.add_run(zh); set_run_font(r4, 11, GREEN)

# 封面标题
para("～なり 五形态（なり・たなり・なり～なり・なりに・なりの）", size=20, color=RED, bold=True)
para("N2 文法札记 · 薰 ｜ 标签：助词・文法／「刚一…就・保持不变・也好…也好・以自己的方式」", size=10, color=GREY)
para("", size=6)

# 1. 接続
para("1. 接続（怎么接）", size=14, color=BLUE, bold=True)
add_table([
    ("① ～なり（刚一…就）", "動詞辞書形＋なり", "帰るなり寝てしまった"),
    ("② ～たなり（保持不变）", "動詞た形＋なり", "出かけたなり戻らない"),
    ("③ ～なり～なり", "動辞書形＋なり＋同動詞の辞書形／ない形＋なり", "食べるなり食べないなり"),
    ("④ ～なりに", "名詞／普通形＋なりに（名・ナ的だ省略）", "子供なりに努力する"),
    ("⑤ ～なりの＋N", "名詞／普通形＋なりの＋名詞", "彼なりのやり方"),
], ["形态", "接续", "例"])
para("", size=4)
notes = [
    "名词、ナ形词干后不加「だ」：◯ 子供なりに × 子供だなりに。",
    "「～なりに」后接动词・形容词・副词；「～なりの」后接名词。",
    "「それなりに／それなりの」是固定高频形式：それなりに楽しめた。",
    "⚠ 「N の なりに／の なりの N」不是规范接续——标准写法就是「Nなりに／なりの」，の 不加；判定题按不带の处理。",
    "「ＸはＸなりに／なりの」同词重复是加分用法：都会は都会なりの問題がある。",
]
for t in notes:
    p = doc.add_paragraph(style="List Bullet")
    r = p.add_run(t); set_run_font(r, 11, GREY)

# 2. 意味
para("2. 意味（什么意思）", size=14, color=BLUE, bold=True)
imis = [
    ("① ～なり：「刚一…就…」。同一主语前项动作刚结束，紧接着做出意外・违背期待的后项动作，后项多为消极或持续（帰るなり寝た＝招呼都不打就睡了）。", False),
    ("② ～たなり：「…之后再也没…／一直保持那个状态」。动作完成后状态长期不变，等于书面版的「たまま」（家を出たなり戻らない）。", False),
    ("③ ～なり～なり：「…也好不…也好」。列举同一件事的两个对立选项，暗示怎么做都行、请你自己决定（食べるなり食べないなり早く決めろ）。", False),
    ("④ ～なりに：「以…自己的方式／有…相应的程度」。承认前项的局限性，再在其范围内做积极评价（彼なりに努力した）。", False),
    ("⑤ ～なりの：「与…相称的／属于…那一档的」。修饰名词：彼なりの考え、田舎なりの良さ。", False),
]
for t, jp in imis:
    p = doc.add_paragraph(style="List Bullet")
    r = p.add_run(t); set_run_font(r, 11, None, False, jp)

# 3. 例文
para("3. 例文（N2 读解／听解语境）", size=14, color=BLUE, bold=True)
examples = [
    ("彼は部屋に入ってくるなり、窓を全開にして外へ出て行った。", "他一进房间就把窗户全打开了，然后走出了房间。"),
    ("兄は会社を辞めたなり、どこにも就職せずに家で遊んでいる。", "哥哥辞职之后就哪儿也没去上班，一直在家闲待着。"),
    ("食べるなり食べないなり、自分で勝手に決めてください。", "吃也好不吃也好，请你自己随便决定。"),
    ("わからないなりに、まずやってみることが大切だ。", "就算不太懂，先按自己的程度去尝试一下也很重要。"),
    ("子どもには子どもなりの悩みがあるものだ。", "孩子有孩子自己的烦恼。"),
    ("給料は安いが、安いなりに生活を楽しんでいる。", "工资虽低，但低有低的过法，日子过得也挺开心。"),
]
for jp, zh in examples:
    example(jp, zh)

# 4. 法
para("4. 法（语法要点 · N2 考点）", size=14, color=BLUE, bold=True)
points = [
    "①与②形态像但方向相反：辞書形＋なり＝瞬间衔接的下一个动作（一…就）；た形＋なり＝动作后状态长期不动（之后再也没…）。看清后项是「新动作」还是「不发生」。",
    "①～なり vs ～たとたん（に）：たとたん前后主语可以不同、后项是突发一次性事件（ドアが開いたとたん、猫が飛び出した）；～なり主语必须同一人，后项常带消极・违背常理语感。",
    "①～なり vs ～や否や：や否や是书面正式语，后项可为习惯性反复（雪が降るや否や消雪車が出動する）；～なり强调同一主体紧接着的意外举动。",
    "②～たなり vs ～たまま：意思基本相同；たまま中性常用，たなり是书面版，且常含「照理该变却没变」的负面语感（出かけたなり戻らない）。",
    "③なり～なり：两句必须是同一动词的对立形态（食べる／食べない、行く／行かない），句尾多为命令・劝诱（決めろ／しなさい／でいい）。近义「やれやらない」更口语。",
    "④⑤なりに/なりの核心语感：前项是有局限的，后项是局限之内的积极评价。常考延伸：「同词重复」（都会は都会なりの…）和「それなりに」（够不上最好，但相应还行）。",
    "なりに ↔ にしては：にしては拿别人的一般标准比较、强调落差（初心者にしてはうまい）；なりに只看自己那一档、不比较他人（初心者なりにうまい）。",
    "真题验证：2006「私なりの考えを述べたい」／2009「私なりに整理してみました」／2014「それなりに楽しめた」。",
]
for t in points:
    p = doc.add_paragraph(style="List Number")
    r = p.add_run(t); set_run_font(r, 11, AMBER)

# 5. 辨析
para("5. 近义・形近辨析（一图清）", size=14, color=BLUE, bold=True)
add_table([
    ("～なり（V辞）", "刚一…就…", "同一主体，紧接着做意外・消极的动作"),
    ("～たとたん（に）", "刚…就…", "主语可不同，突发一次性事件"),
    ("～や否や", "刚一…马上就…", "书面正式；后项可为习惯性持续"),
    ("～たなり", "…之后再也没…", "＝たまま的书面版，含「照理该变却没变」"),
    ("～たまま", "…着（保持）", "中性常用；单纯状态保持"),
    ("～なり～なり", "…也好不…也好", "同一动词对立两项；怎么做都行，请自决"),
    ("～なりに・なりの", "以…自己的方式", "承认局限＋积极评价；それなりに 高频"),
    ("～にしては", "按…来说却…", "拿一般标准比较，强调「落差」"),
], ["詞", "意思", "侧重"])

# 6. 練習
para("6. 練習（自检）", size=14, color=BLUE, bold=True)
renshuu = [
    ("彼はドアを開ける（　　）飛び出していった。 → なり（刚一开门就）", True),
    ("息子は家を出た（　　）、戻ってこない。 → なり（离家后一直没回）", True),
    ("行く（　　）行かない（　　）、早く決めてください。 → なり／なり", True),
    ("これは私が（　　）（　　）に作ったケーキです。 → 私なり（以我自己的方式）", True),
    ("都会には都会（　　）の魅力がある。 → なり", True),
    ("改错：子供だなりに考えていることがある。 → ×「だ」要省略 → 子供なりに", False),
]
for t, jp in renshuu:
    p = doc.add_paragraph(style="List Number")
    r = p.add_run(t); set_run_font(r, 11, None, False, jp)

para("", size=6)
para("整理：naginavi · 2026-11-21", size=9, color=GREY)

out = r"C:\学习\日语\语法\なり_五形态用法_语法笔记.docx"
doc.save(out)
print("saved:", out)
