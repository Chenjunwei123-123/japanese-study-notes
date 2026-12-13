# -*- coding: utf-8 -*-
import os as _os; __file__ = _os.path.join(_os.path.dirname(_os.path.dirname(_os.path.abspath(__file__))), _os.path.basename(__file__))  # relocated: outputs go to parent dir
"""生成 N2 辨析组笔记：関わる／に関わる／にかかわらず／にもかかわらず（格式对齐 gen_grammar_two.py）。"""
from docx import Document
from docx.shared import Pt, RGBColor
from docx.oxml.ns import qn
import datetime
import os

EA = "微软雅黑"
JP = "Meiryo"

RED   = RGBColor(0xC0, 0x39, 0x2B)
BLUE  = RGBColor(0x2E, 0x5C, 0x8A)
GREEN = RGBColor(0x55, 0x6B, 0x55)
AMBER = RGBColor(0xB8, 0x7A, 0x00)
GREY  = RGBColor(0x55, 0x55, 0x55)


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


def build_kakawaru(out, title, subtitle, ketsuzoku, imi, examples, points, rows, renshuu):
    doc = Document()
    style = doc.styles["Normal"]
    style.font.name = EA
    style.font.size = Pt(11)
    style.element.rPr.rFonts.set(qn("w:eastAsia"), EA)

    def para(text="", size=11, color=None, bold=False, jp=False):
        p = doc.add_paragraph()
        if text:
            r = p.add_run(text)
            set_run_font(r, size, color, bold, jp)
        return p

    para(title, size=20, color=RED, bold=True)
    para(subtitle, size=10, color=GREY)
    para("", size=6)

    # 1 接続（本次用表格呈现四形接续）
    para("1. 接続（怎么接）", size=14, color=BLUE, bold=True)
    t = doc.add_table(rows=1, cols=3)
    t.style = "Light Grid Accent 1"
    for c, txt in zip(t.rows[0].cells, ["形", "接続", "示例"]):
        r = c.paragraphs[0].add_run(txt); set_run_font(r, 11, None, True)
    for a, b, cc in ketsuzoku:
        cells = t.add_row().cells
        r = cells[0].paragraphs[0].add_run(a); set_run_font(r, 11, None, False, True)
        r = cells[1].paragraphs[0].add_run(b); set_run_font(r, 11)
        r = cells[2].paragraphs[0].add_run(cc); set_run_font(r, 11, None, False, True)
    for line, jp in [
        ("・関わる は「係わる／拘わる」とも書く。読みは全て かかわる。", True),
        ("・「かかわらず」は動詞「関わる」の否定形（〜ず＝〜ないの文言形）。四つの語は実は同源。", True),
        ("・「かかわらず」の前は裸では不可。「に」か「にも」が必要。", False),
        ("・〜にかかわらず の前は成対語が多い：賛成・反対、出席・欠席、晴雨、有無、如何。", True),
    ]:
        para(line, size=11, jp=jp)

    # 2 意味
    para("2. 意味（什么意思）", size=14, color=BLUE, bold=True)
    for line, jp in imi:
        para(line, size=11, jp=jp)

    # 3 例文
    para("3. 例文（N2 读解／听解语境）", size=14, color=BLUE, bold=True)
    for jp, zh in examples:
        p = doc.add_paragraph()
        r = p.add_run("例："); set_run_font(r, 11, BLUE, True)
        r = p.add_run(jp); set_run_font(r, 11, None, False, True)
        p2 = doc.add_paragraph()
        r = p2.add_run("訳："); set_run_font(r, 11, GREEN, True)
        r = p2.add_run(zh); set_run_font(r, 11, GREEN)

    # 4 法
    para("4. 法（语法要点 · N2 考点）", size=14, color=BLUE, bold=True)
    for txt in points:
        p = doc.add_paragraph(style="List Number")
        r = p.add_run(txt); set_run_font(r, 11, AMBER)

    # 5 辨析表
    para("5. 近义・形近辨析", size=14, color=BLUE, bold=True)
    table = doc.add_table(rows=1, cols=3)
    table.style = "Light Grid Accent 1"
    for c, txt in zip(table.rows[0].cells, ["詞", "意思", "侧重"]):
        r = c.paragraphs[0].add_run(txt); set_run_font(r, 11, None, True)
    for a, b, c in rows:
        cells = table.add_row().cells
        r = cells[0].paragraphs[0].add_run(a); set_run_font(r, 11, None, False, True)
        r = cells[1].paragraphs[0].add_run(b); set_run_font(r, 11)
        r = cells[2].paragraphs[0].add_run(c); set_run_font(r, 11)

    # 6 練習
    para("6. 練習（自检）", size=14, color=BLUE, bold=True)
    for line, jp in renshuu:
        para(line, size=11, jp=jp)

    para("", size=6)
    para("整理：naginavi · " + datetime.date.today().isoformat(), size=9, color=GREY)

    try:
        doc.save(out)
        print("saved:", out)
    except PermissionError:
        print("SKIPPED (file open in editor, regenerate after closing):", out)


BASE = r"C:\学习\日语\语法"

build_kakawaru(
    os.path.join(BASE, "関わる_涉及无关尽管辨析_语法笔记.docx"),
    "関わる／～に関わる／～にかかわらず／～にもかかわらず（涉及・无关・尽管：4 形辨析）",
    "N2 文法札记 · 薰 ｜ 标签：動詞／複合文法／「涉及～・与～无关・尽管～却」",
    ketsuzoku=[
        ("関わる（動詞）", "主語＋が／に＋関わる", "そんなことに関わるな"),
        ("～に関わる", "名詞＋に関わる", "命に関わる／社の信用に関わる"),
        ("～にかかわらず", "名詞（成対語）＋にかかわらず", "晴雨にかかわらず／経験の有無にかかわらず"),
        ("～にもかかわらず", "名詞／普通形＋にもかかわらず", "熱があるにもかかわらず／努力したにもかかわらず"),
    ],
    imi=[
        ("・関わる（動詞）：与～有关系、卷入、涉及。「この件に関わっている」＝和这件事有牵连。", True),
        ("・～に関わる：关系到～、对～有（重大）影响。「命に関わる」＝人命关天。", True),
        ("・～にかかわらず：无论～、不管～（＝～に関係なく）。前项如何都不影响后项。", True),
        ("・～にもかかわらず：尽管～却～（＝～のに）。前后逆接，后项违背前项预期。", True),
        ("・核心对照：に関わる＝有关联；にかかわらず＝无关联（无も）；にもかかわらず＝逆接（有も）。", True),
    ],
    examples=[
        ("これは人命に関わる問題だから、慎重に対応しなければならない。", "这是人命关天的问题，必须慎重处理。"),
        ("彼はこの事件に深く関わっているらしい。", "听说他和这件事有很深的牵连。"),
        ("経験の有無にかかわらず、意欲のある人なら応募できる。", "无论有无经验，只要有热情都可以报名。"),
        ("晴雨にかかわらず、式典は予定通り行われます。", "无论晴雨，典礼都将按计划举行。"),
        ("熱があるにもかかわらず、彼は休まず出勤してきた。", "尽管发着烧，他还是照常来上班了。"),
        ("何度も注意したにもかかわらず、彼は同じミスを繰り返した。", "尽管提醒了他好多次，他还是重复犯同样的错误。"),
    ],
    points=[
        "も 的有无决定意思反转——N2 选择题最经典陷阱：「晴雨にかかわらず」＝无论晴雨（无关）；「晴雨にもかかわらず」＝尽管下雨（逆接，暗示确实下了雨）。",
        "に関わる ≠ にかかわらず：「に関わる」是\"关系到、影响到\"（正面关联，宾语多为命・信用・存続等重大事物）；「にかかわらず」是\"与～无关\"（不管前项怎样）。",
        "「～にもかかわらず」可接名词或普通形（動詞・い形容詞・な形容詞＋である）；「～にかかわらず」基本只接名词（多为成对词或「有無・如何」）。",
        "「～にもかかわらず」是书面语版的「のに」；比「くせに」客观中性（くせに 带责难、鄙视）。",
        "動詞「関わる」常用否定「関わりがない」（与我无关）和「関わらないほうがいい」（别掺和）。",
        "「～に関わる」近义是「～に関係する／～を左右する」；「～にかかわらず」近义是「～を問わず／～に関係なく」——「を問わず」前常接「昼夜・男女・有無」等天然成对词。",
    ],
    rows=[
        ("関わる（動詞）", "涉及、卷入、有关系", "单独动词，関わりがある/ない"),
        ("～に関わる", "关系到～、对～有重大影响", "正面关联，宾语多重大（命・信用）"),
        ("～にかかわらず", "无论～、不管～", "前项不影响后项，无\"も\""),
        ("～にもかかわらず", "尽管～却～", "逆接＝书面语的\"のに\"，有\"も\""),
        ("～を問わず", "不论～", "接成对词（昼夜・男女），更固定"),
        ("～くせに", "明明～却", "带责难鄙视，比にもかかわらず主观"),
        ("～に関係なく", "与～无关", "口语版の「にかかわらず」"),
    ],
    renshuu=[
        ("・人命（　）関わる事故だ。→ に", True),
        ("・賛成・反対（　）、意見を聞かせてください。→ にかかわらず", True),
        ("・高い給料をもらっている（　）、毎月お金が足りない。→ にもかかわらず", True),
        ("・「晴雨にかかわらず中止しない」と「晴雨にもかかわらず中止した」の違いは？→ 前者＝无论晴雨都举行（无关）；后者＝尽管下雨还是举行了（逆接）", True),
    ],
)
