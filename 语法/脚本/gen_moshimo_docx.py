# -*- coding: utf-8 -*-
"""もしも～かもしれない：N2 单点语法笔记 docx，格式对齐 gen_grammar_two.py 的 build()。"""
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


def build(out, title, subtitle, ketsuzoku, imi, examples, points, rows, renshuu):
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

    para("1. 接続（怎么接）", size=14, color=BLUE, bold=True)
    for t, jp in ketsuzoku:
        para(t, size=11, jp=jp)

    para("2. 意味（什么意思）", size=14, color=BLUE, bold=True)
    for t, jp in imi:
        para(t, size=11, jp=jp)

    para("3. 例文（N2 读解／听解语境）", size=14, color=BLUE, bold=True)
    for jp, zh in examples:
        p = doc.add_paragraph()
        r = p.add_run("例："); set_run_font(r, 11, BLUE, True)
        r = p.add_run(jp); set_run_font(r, 11, None, False, True)
        p2 = doc.add_paragraph()
        r = p2.add_run("訳："); set_run_font(r, 11, GREEN, True)
        r = p2.add_run(zh); set_run_font(r, 11, GREEN)

    para("4. 法（语法要点 · N2 考点）", size=14, color=BLUE, bold=True)
    for t in points:
        p = doc.add_paragraph(style="List Number")
        r = p.add_run(t); set_run_font(r, 11, AMBER)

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

    para("6. 練習（自检）", size=14, color=BLUE, bold=True)
    for t, jp in renshuu:
        para(t, size=11, jp=jp)

    para("", size=6)
    para("整理：naginavi · " + datetime.date.today().isoformat(), size=9, color=GREY)

    try:
        doc.save(out)
        print("saved:", out)
    except PermissionError:
        print("SKIPPED (file open in editor, regenerate after closing):", out)


BASE = r"C:\学习\日语\语法"

# ---------- もしも～かもしれない ----------
build(
    os.path.join(BASE, "もしも・かもしれない_万一也说不定_语法笔记.docx"),
    "もしも～かもしれない（万一……也说不定）",
    "N2 文法札记 · 薰 ｜ 标签：副詞＋助動詞／低确信推断・不测假定／「万一……也说不定」",
    ketsuzoku=[
        ("・もしも ＋ 普通形 ＋ かもしれない：もしも雨が降ったら、中止かもしれない", True),
        ("・動詞・い形：普通形＋かもしれない（行くかもしれない／安いかもしれない）", True),
        ("・な形・名詞：「だ」可省（静かかもしれない／雨かもしれない）", True),
        ("・もしも 单独接假定形：もしも～たら／ば／なかったら", True),
        ("→ 口语常缩成「かも」；书面语写作「かも知れない」。もしも 是句首呼应副词，后面走假定句。", False),
    ],
    imi=[
        ("・「もしも」＝万一、假如：提示可能性低、但不希望发生的事态。", True),
        ("・「かもしれない」＝也说不定：确信度不到五成的推测，中性（好坏皆可）。", True),
        ("・两者呼应使用 → 「万一……也说不定」，强调「概率小但并非不可能」。", True),
        ("・固定用法「もしもの時」＝万一出事的时候（灾害、事故等不测），防灾・保险语境高频。", True),
    ],
    examples=[
        ("もしも明日雨が降ったら、試合は中止かもしれない。", "万一明天下雨，比赛说不定会取消。"),
        ("もしも彼に本当のことを言ったら、怒るかもしれないよ。", "要是告诉他实话，他说不定会发火哦。"),
        ("この道は渋滞するから、もしかしたら間に合わないかもしれない。", "这条路会堵车，说不定赶不上。"),
        ("もしもの時に備えて、保険に入っておいたほうがいい。", "为了以防万一，最好先上个保险。"),
        ("万一火事が起きた場合は、この非常口から避難してください。", "万一发生火灾，请从这个紧急出口避难。"),
        ("もしも宝くじが当たったら、世界一周するかもしれない。", "万一中了彩票，说不定就环球旅行了。"),
    ],
    points=[
        "もし vs もしも：もし＝普通「如果」；もしも＝加强语气「万一」，暗示极端・不测情况。固定搭配「もしもの時」必背。",
        "かもしれない vs だろう／でしょう：两者都是推断。だろう 确信度较高（五成以上），かもしれない 低于五成，「也说不定」。",
        "かもしれない vs かねない：かねない 只接负面结果（弄不好会……）；かもしれない 中性，好坏都能接。N2 选项高频对比。",
        "呼应副词：もしかしたら／もしかすると ＋ かもしれない 是固定呼应，句子里经常成对出现。",
        "万一（まんいち）＝もしも 的书面郑重版，防灾标语・说明文高频：「万一の場合は～」。",
        "「もしも～たら」后件可以接意志・请求（もしも行ったら教えて），但「～ば」后件不能接意志表达——注意与ば的接续限制搭配。",
    ],
    rows=[
        ("もし／もしも", "如果／万一", "假定副词；もしも 更强调不测"),
        ("もしかしたら", "说不定", "与かもしれない固定呼应"),
        ("万一（まんいち）", "万一", "书面郑重，防灾用语"),
        ("～かもしれない", "也说不定", "低确信推测，中性"),
        ("～だろう／でしょう", "大概……吧", "中高确信推测"),
        ("～かねない", "弄不好会……", "仅限负面结果，带警告"),
    ],
    renshuu=[
        ("・もしも明日暇（　　）、一緒に出かけない？→ だったら", True),
        ("・彼は今日は来ない（　　）言っていた。→ かもしれないと", True),
        ("・「もしもの時」の意味は？→ 万一发生不测（灾害、事故等）的时候", True),
        ("・かもしれない 和 でしょう，哪个确信度更高？→ でしょう（かもしれない＜五成）", True),
    ],
)
