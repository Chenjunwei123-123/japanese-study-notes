# -*- coding: utf-8 -*-
import os as _os; __file__ = _os.path.join(_os.path.dirname(_os.path.dirname(_os.path.abspath(__file__))), _os.path.basename(__file__))  # relocated: outputs go to parent dir
"""生成「末に_历经之后最终_语法笔记.docx」，格式/配色对齐 make_zutu_docx.py。"""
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
para("～末に（历经之后最终）", size=20, color=RED, bold=True)
para("N2 文法札记 · 薰 ｜ 标签：名詞／時間・過程の結果／「经过……之后，最终……」", size=10, color=GREY, jp=False)
para("", size=6)

para("1. 接続（怎么接）", size=14, color=BLUE, bold=True)
para("・動詞た形 ＋ 末に：考えた末に、悩んだ末に、話し合った末に", size=11, jp=True)
para("・名詞 ＋ の ＋ 末に：長い検討の末に、苦労の末に、議論の末に", size=11, jp=True)
para("→ 前面的名詞多为「時間・努力・討論・悩み」等抽象過程詞，不能直接接具体物品。", size=10, color=GREY, jp=True)

para("2. 意味（什么意思）", size=14, color=BLUE, bold=True)
para("・過程を経た結果：经过一番过程 / 一段时间之后，得出的结果。→ 中文「经过……之后，最终……」", size=11, jp=True)
para("・结果中性，可积极可消极，但都带有「几经周折 / 来之不易」的语感。", size=11)
para("・核心义＝「（長い過程・苦労を）経て、ついに～」。", size=11, jp=True)

para("3. 例文（N2 读解／听解语境）", size=14, color=BLUE, bold=True)
examples = [
    ("いろいろ考えた末に、会社を辞めることにした。", "经过各种考虑之后，最终决定辞职。"),
    ("長い話し合いの末に、やっと合意に達した。", "经过长时间的协商，最终达成了一致。"),
    ("何度も失敗した末に、やっと成功した。", "经历了多次失败之后，终于成功了。"),
    ("苦労の末に、自分の店を持つことができた。", "历经辛苦之后，终于拥有了自己的店。"),
    ("悩んだ末に、留学をあきらめた。", "烦恼再三之后，放弃了留学。"),
    ("慎重に調査した末に、この結論に至った。", "经过慎重调查之后，得出了这个结论。"),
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
    "末に 表「经历过程后的结果」，强调「不是一时决定，而是经历 X 之后」才得到的结果。",
    "前后主语一致：过程与结果通常同一主体。",
    "末に vs あげく（に）：あげく 专用于消极结果且带无奈感；末に 中性，积极消极皆可，语感更郑重。",
    "末に vs 結果（けっか）：結果 平淡中性；末に 强调「过程之长 / 之难」。",
    "末は（すえは）：另有「末は～」表「到头来、最终（多用于不好结局）」，如「争いの末は疲弊する」。",
    "名詞＋の末に 的名词须是过程性名词（× 本の末に）。",
]
for i, t in enumerate(points, 1):
    p = doc.add_paragraph(style="List Number")
    r = p.add_run(t); set_run_font(r, 11, AMBER)

para("5. 近义・形近辨析", size=14, color=BLUE, bold=True)
rows = [
    ("～末に", "经过……之后最终", "经历过程/时间，中性，郑重"),
    ("～あげく（に）", "折腾半天最后（糟了）", "专用于消极结果，无奈感"),
    ("～結果（けっか）", "结果", "单纯结果，平淡中性"),
    ("～あとで", "……之后", "单纯时间先后，无「过程」义"),
    ("～てから", "……之后（再做）", "动作先后，强调顺序"),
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
para("・何度も失敗した（  ）やっと成功した。→ 末に", size=11, jp=True)
para("・長い議論の（  ）結論が出た。→ 末に", size=11, jp=True)
para("・悩んだ（  ）彼は留学をあきらめた。→ 末に", size=11, jp=True)
para("・「末に」と「あげく」の違いを一言で：末には中性で積極・消極両方可；あげくは消極結果に限る。", size=11, jp=True)

para("", size=6)
para("整理：naginavi · 2026-10-16", size=9, color=GREY)

out = r"C:\学习\日语\语法\末に_历经之后最终_语法笔记.docx"
doc.save(out)
print("saved:", out)
