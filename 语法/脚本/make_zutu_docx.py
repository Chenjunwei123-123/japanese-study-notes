# -*- coding: utf-8 -*-
import os as _os; __file__ = _os.path.join(_os.path.dirname(_os.path.dirname(_os.path.abspath(__file__))), _os.path.basename(__file__))  # relocated: outputs go to parent dir
from docx import Document
from docx.shared import Pt, RGBColor
from docx.oxml.ns import qn
import os

EA = "微软雅黑"
JP = "Meiryo"

doc = Document()

# 默认字体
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

# 封面标题
para("～ずつ（等量分配）", size=20, color=RED, bold=True)
para("N2 文法札记 · 薰 ｜ 标签：助詞／等量分配／「每～・各～・一点一点地」", size=10, color=GREY, jp=False)
para("", size=6)

para("1. 接続（怎么接）", size=14, color=BLUE, bold=True)
para("・数量詞（＋助詞）＋ ずつ：一人ずつ、三つずつ、100円ずつ、二枚ずつ", size=11, jp=True)
para("・含数量的名詞句 ＋ ずつ：少しずつ、ちょっとずつ、一組ずつ", size=11, jp=True)
para("・動詞て形（継続）＋ 数量 ＋ ずつ：毎日少しずつ覚えている", size=11, jp=True)
para("→ 数字后直接接 ずつ，中间助詞（に／を）常省略：一人（に）ずつ、一つ（を）ずつ。", size=10, color=GREY)

para("2. 意味（什么意思）", size=14, color=BLUE, bold=True)
para("・等量分配：把东西按相同份量分给每个人 / 每个对象。→ 中文「每人～、每个～」", size=11)
para("・等量反复：同一动作以固定份量、固定节奏重复。→ 中文「每～、一点一点地」", size=11)
para("・核心义＝「均匀、等额、每回一样多」。", size=11)

para("3. 例文（N2 读解／听解语境）", size=14, color=BLUE, bold=True)
examples = [
    ("子供たちに消しゴムを一つずつ配った。", "给孩子们每人发了一块橡皮。"),
    ("この薬は食後に三錠ずつ飲んでください。", "这药请每次饭后吃三片。"),
    ("毎日少しずつ日本語の単語を覚えています。", "每天一点一点地记日语单词。"),
    ("二人ずつペアになって会話の練習をしましょう。", "两人一组来做对话练习吧。"),
    ("りんごを一人に二つずつ渡した。", "给每人发了两个苹果。"),
    ("少しずつ慣れてきたので、もう怖くない。", "慢慢习惯了，所以已经不害怕了。"),
]
for jp, zh in examples:
    p = doc.add_paragraph()
    r = p.add_run("例："); set_run_font(r, 11, BLUE, True)
    r = p.add_run(jp); set_run_font(r, 11, None, False, True)
    p2 = doc.add_paragraph()
    r = p2.add_run("訳："); set_run_font(r, 11, GREEN, True)
    r = p2.add_run(zh); set_run_font(r, 11, GREEN)

para("4. 法（语法要点 · N2 考点）", size=14, color=BLUE, bold=True)
points = [
    "ずつ 表「均分 / 均量」，强调「每一份数量相同」，不表「全部」——不能说「全部ずつ」「たくさんずつ」。",
    "少しずつ / ちょっとずつ 是高頻搭配，表「逐渐、一点点」，N2 听解常出现（変化・進歩語境）。",
    "一時間ごとに＝每（整）一小时（强调时间单位）；一つずつ＝一个一个地（强调等额、逐个）；一時間おきに＝每隔一小时。",
    "与 だけ / きり 区别：ずつ 侧重「反复中的每份均等」；だけ 只表「仅～」；きり 表「只此一次后再无」。",
    "数量詞必须是可分割、可计份的；抽象不可均分之物一般不用 ずつ（× 幸せずつ）。",
]
for i, t in enumerate(points, 1):
    p = doc.add_paragraph(style="List Number")
    r = p.add_run(t); set_run_font(r, 11, AMBER)

para("5. 近义・形近辨析", size=14, color=BLUE, bold=True)
rows = [
    ("～ずつ", "每～、各～（等量）", "每份相同、均分 / 均量反复"),
    ("～ごとに", "每～（单位）", "时间・场所的每个单位，规律"),
    ("～おきに", "每隔～", "跳过一个单位"),
    ("～だけ", "只～", "限定，無「均分」义"),
    ("～きり", "只此一次", "之后再无，無「反复」义"),
]
table = doc.add_table(rows=1, cols=3)
table.style = "Light Grid Accent 1"
hdr = table.rows[0].cells
for c, txt in zip(hdr, ["詞", "意思", "侧重"]):
    r = c.paragraphs[0].add_run(txt); set_run_font(r, 11, None, True)
for a, b, c in rows:
    cells = table.add_row().cells
    r = cells[0].paragraphs[0].add_run(a); set_run_font(r, 11, None, False, True)
    r = cells[1].paragraphs[0].add_run(b); set_run_font(r, 11)
    r = cells[2].paragraphs[0].add_run(c); set_run_font(r, 11)

para("6. 練習（自检）", size=14, color=BLUE, bold=True)
para("・（  ）に正しい助詞を：りんごを一人（  ）二つ（  ）渡した。→ に・ずつ", size=11, jp=True)
para("・毎日少しずつ慣れてきた。の ずつ の働き→「逐渐、一点点」＝等量反复（変化の累積）", size=11, jp=True)

para("", size=6)
para("整理：naginavi · 2026-09-11", size=9, color=GREY)

out = os.path.join(os.path.dirname(__file__), "ずつ_等量分配_语法笔记.docx")
doc.save(out)
print("saved:", out)
