# -*- coding: utf-8 -*-
import os as _os; __file__ = _os.path.join(_os.path.dirname(_os.path.dirname(_os.path.abspath(__file__))), _os.path.basename(__file__))  # relocated: outputs go to parent dir
"""生成「明け方・夜明け・暁・払暁_天亮词汇辨析_语法笔记.docx」，格式/配色对齐 gen_sue_ni_docx.py。"""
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

# 封面标题
para("明け方・夜明け・暁・払暁（天亮系词汇辨析）", size=20, color=RED, bold=True)
para("N2 語彙札记 · 薰 ｜ 标签：名詞／時間帯／「黎明」四兄弟", size=10, color=GREY)
para("", size=6)

para("1. 読み・品詞（怎么读）", size=14, color=BLUE, bold=True)
rows = [
    ("明け方", "あけがた", "名詞", "日常最常用"),
    ("夜明け", "よあけ", "名詞", "日常～略书面"),
    ("暁", "あかつき", "名詞", "书面／文学"),
    ("払暁", "ふつぎょう", "名詞", "军事・新闻硬词"),
]
table = doc.add_table(rows=1, cols=4)
table.style = "Light Grid Accent 1"
hdr = table.rows[0].cells
for c, txt in zip(hdr, ["词", "读法", "词性", "语体"]):
    r = c.paragraphs[0].add_run(txt); set_run_font(r, 11, None, True)
for a, b, c, d in rows:
    cells = table.add_row().cells
    for cell, txt, jp in ((cells[0], a, True), (cells[1], b, True), (cells[2], c, False), (cells[3], d, False)):
        r = cell.paragraphs[0].add_run(txt); set_run_font(r, 11, None, False, jp)

para("2. 意味（各指什么）", size=14, color=BLUE, bold=True)
para("・明け方：天刚亮前后的一段时间带（清晨那会儿）。泛指时段，口语对话完全 OK。", size=11, jp=True)
para("・夜明け：夜→昼转换的节点/时刻；引申比喻事态的开端（夜明け前＝最暗时刻，惯用比喻）。", size=11, jp=True)
para("・暁：拂晓，天将亮未亮之际；文学腔。另有 N1 文法「動詞た形＋暁には」＝「……实现之时」。", size=11, jp=True)
para("・払暁：天刚破晓的瞬间，几乎只出现在新闻、战史、军事语境（払暁攻撃），日常对话不用。", size=11, jp=True)
para("时间感排序（由暗到亮）：払暁／暁（将亮未亮）→ 明け方・夜明け（刚亮）。", size=10, color=GREY)

para("3. 例文（N2 读解／听解语境）", size=14, color=BLUE, bold=True)
examples = [
    ("明け方の気温はぐっと下がる。", "清晨的气温会骤降。（泛指时段）"),
    ("事件は夜明け前に発生した。", "事件发生在天亮之前。（强调节点）"),
    ("夜明け前が一番暗い。", "黎明前最黑暗。（惯用比喻：困境将过）"),
    ("暁の空が美しい。", "拂晓的天空很美。（文学描写）"),
    ("研究が成功した暁には、世界中に貢献できる。", "研究一旦成功，就能为世界做贡献。（N1 文法）"),
    ("部隊は払暁に攻撃を開始した。", "部队于拂晓发起攻击。（新闻/战史腔）"),
]
for jp, zh in examples:
    p = doc.add_paragraph()
    r = p.add_run("例："); set_run_font(r, 11, BLUE, True)
    r = p.add_run(jp); set_run_font(r, 11, None, False, True)
    p2 = doc.add_paragraph()
    r = p2.add_run("訳："); set_run_font(r, 11, GREEN, True)
    r = p2.add_run(zh); set_run_font(r, 11, GREEN)

para("4. 法（词汇要点 · N2 考点）", size=14, color=BLUE, bold=True)
points = [
    "明け方 vs 夜明け：问「时间带」选明け方；强调「夜终天亮」节点或比喻义选夜明け。",
    "暁是假借字陷阱：读音あかつき，与字形无关的音读（×ぎょう・こう）。N2 爱考「暁＝あかつき」读音搭配。",
    "払暁认得即可：看到基本是新闻、历史、军事语境，日常对话选词题不会让它当正确答案。",
    "「～た暁には」是 N1 文法（＝実現した場合には），郑重书面，注意与 N2「～た末に」区分（末に＝经历过程后的结果）。",
    "惯用搭配：夜明け前／明け方まで／暁に至る（文学）／払暁に開始する。",
]
for i, t in enumerate(points, 1):
    p = doc.add_paragraph(style="List Number")
    r = p.add_run(t); set_run_font(r, 11, AMBER)

para("5. 近义辨析", size=14, color=BLUE, bold=True)
rows2 = [
    ("明け方", "清晨（时段）", "日常、口语，泛指时间带"),
    ("夜明け", "天亮（节点）", "夜→昼转换＋比喻开端"),
    ("暁（あかつき）", "拂晓", "书面/文学；另有「～た暁には」文法"),
    ("払暁（ふつぎょう）", "破晓瞬间", "军事/新闻专用，日常不用"),
    ("夜が明ける", "天亮了（句）", "动词句表达，两者的动词源"),
    ("朝まえ／早朝", "早晨前后", "更口语化的时段说法"),
]
table2 = doc.add_table(rows=1, cols=3)
table2.style = "Light Grid Accent 1"
hdr = table2.rows[0].cells
for c, txt in zip(hdr, ["词", "意思", "侧重"]):
    r = c.paragraphs[0].add_run(txt); set_run_font(r, 11, None, True)
for a, b, c in rows2:
    cells = table2.add_row().cells
    r = cells[0].paragraphs[0].add_run(a); set_run_font(r, 11, None, False, True)
    r = cells[1].paragraphs[0].add_run(b); set_run_font(r, 11)
    r = cells[2].paragraphs[0].add_run(c); set_run_font(r, 11)

para("6. 練習（自检）", size=14, color=BLUE, bold=True)
para("・（　　）の気温は一日で一番低い。→ 明け方（时段）", size=11, jp=True)
para("・苦労の（　　）、ついに店を開けた。→ 末に（干扰项：暁——「た暁には」前接动词た形且表假定，不接の）", size=11, jp=True)
para("・研究が成功した（　　）には、ノーベル賞も夢ではない。→ 暁", size=11, jp=True)
para("・夜が（　　）ころ、出発しよう。→ 明ける（動詞）", size=11, jp=True)
para("・「暁」の読み方を書け。→ あかつき", size=11, jp=True)

para("", size=6)
para("整理：naginavi · 2026-10-28", size=9, color=GREY)

out = r"C:\学习\日语\语法\明け方・夜明け・暁・払暁_天亮词汇辨析_语法笔记.docx"
doc.save(out)
print("saved:", out)
