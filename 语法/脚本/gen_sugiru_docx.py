# -*- coding: utf-8 -*-
import os as _os; __file__ = _os.path.join(_os.path.dirname(_os.path.dirname(_os.path.abspath(__file__))), _os.path.basename(__file__))  # relocated: outputs go to parent dir
"""生成「すぎる_过于太过_语法笔记.docx」，格式/配色对齐 gen_sue_ni_docx.py。"""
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

def add_table(rows_data, headers):
    table = doc.add_table(rows=1, cols=len(headers))
    table.style = "Light Grid Accent 1"
    for c, txt in zip(table.rows[0].cells, headers):
        r = c.paragraphs[0].add_run(txt); set_run_font(r, 11, None, True)
    for row in rows_data:
        cells = table.add_row().cells
        for i, (cell, txt) in enumerate(zip(cells, row)):
            jp = i != len(row) - 1
            r = cell.paragraphs[0].add_run(txt); set_run_font(r, 11, None, False, jp)

RED   = RGBColor(0xC0, 0x39, 0x2B)
BLUE  = RGBColor(0x2E, 0x5C, 0x8A)
GREEN = RGBColor(0x55, 0x6B, 0x55)
AMBER = RGBColor(0xB8, 0x7A, 0x00)
GREY  = RGBColor(0x55, 0x55, 0x55)

# 封面标题
para("～すぎる（過ぎる）", size=20, color=RED, bold=True)
para("N2 文法札记 · 薰 ｜ 标签：過剰・程度／「太……、过于……」", size=10, color=GREY)
para("", size=6)

para("1. 接続（怎么接）", size=14, color=BLUE, bold=True)
para("・動詞ます形（去ます）＋すぎる：食べすぎる、頑張りすぎる、言いすぎる", size=11, jp=True)
para("・い形容词（去い）＋すぎる：寒すぎる、高すぎる、難しすぎる", size=11, jp=True)
para("・な形容词词干＋すぎる：静かすぎる、簡単すぎる", size=11, jp=True)
para("・名词＋すぎる（若者語・ネット，考试不考但听力可能出）：スパイスすぎる、あざとすぎる", size=11, jp=True)

para("2. 意味（什么意思）", size=14, color=BLUE, bold=True)
para("・超过适当程度／过量 → 中文「太……、过于……」。", size=11)
para("・带负面倾向：本质是「越界了」，多用于批评或自嘲（偶尔褒义如「可愛すぎる」，仍是夸张的过头）。", size=11)

para("3. 活用", size=14, color=BLUE, bold=True)
para("・すぎる 按二类动词（一段）变形：食べすぎる → 食べすぎて → 食べすぎた → 食べすぎない", size=11, jp=True)
para("・可作连体修饰：食べすぎた分は明日に回す。", size=11, jp=True)
para("・可名词化：食べすぎ、飲みすぎ、言いすぎ", size=11, jp=True)

para("4. 例文（N2 读解／听解语境）", size=14, color=BLUE, bold=True)
examples = [
    ("夕べアイスを食べすぎて、おなかを壊した。", "昨晚冰淇淋吃太多，把肚子吃坏了。"),
    ("この問題は難しすぎて、誰も解けなかった。", "这道题太难了，谁也解不出来。"),
    ("部屋が静かすぎて、かえって落ち着かない。", "房间太安静，反而静不下心。"),
    ("言いすぎたかもしれない。ごめん。", "可能说过了头，抱歉。"),
    ("いくら注意しても、注意しすぎることはない。", "再怎么提醒也不为过。（双重否定＝肯定）"),
]
for jp, zh in examples:
    p = doc.add_paragraph()
    r = p.add_run("例："); set_run_font(r, 11, BLUE, True)
    r = p.add_run(jp); set_run_font(r, 11, None, False, True)
    p2 = doc.add_paragraph()
    r = p2.add_run("訳："); set_run_font(r, 11, GREEN, True)
    r = p2.add_run(zh); set_run_font(r, 11, GREEN)

para("5. 法（语法要点 · N2 考点）", size=14, color=BLUE, bold=True)
points = [
    "すぎる vs 過ぎる（时间经过）：「8時を過ぎた」＝过了8点；過ぎる 表经过。汉字同、义不同，看语境辨。",
    "～すぎることはない ≠ 「不要过度」，而是「并不算过分」。",
    "いくら～ても～すぎることはない：无论怎么…也不为过（双重否定→肯定强调）。",
    "～すぎて～ない：太…以至于不能…（疲れすぎて動けない）。",
    "すぎる vs すぎだ：すぎだ 是名词化＋断定，语气更简短（言いすぎだ）。",
    "すぎる vs あまり～：すぎる 强调「越过基准」；あまり～ 单纯表程度（あまり食べない＝不大吃）。",
    "名词＋すぎる 是年轻人/网络用法（スパイスすぎる），正式写作仍应避免。",
]
for i, t in enumerate(points, 1):
    p = doc.add_paragraph(style="List Number")
    r = p.add_run(t); set_run_font(r, 11, AMBER)

para("6. 近义辨析", size=14, color=BLUE, bold=True)
add_table([
    ("～すぎる", "太…、过于…", "越过基准，含负面倾向"),
    ("～あまり（あまりの～に）", "过度…的结果", "后接结果，书面（あまりの寒さに）"),
    ("～過ぎる（時間）", "过（时间）、经过", "时间/空间经过，与すぎる同名异义"),
    ("～きれない", "做不完", "能力不足，非程度过头"),
    ("あまり～ない", "不太…", "程度低，别与すぎる混淆"),
], ["表現", "意思", "侧重"])

para("7. 練習（自检）", size=14, color=BLUE, bold=True)
para("・夕べ飲み（　　）て、今日は頭が痛い。→ すぎ", size=11, jp=True)
para("・この部屋は静か（　　）ぎて、かえって落ち着かない。→ す", size=11, jp=True)
para("・いくら勉強しても、勉強し（　　）ことはない。→ すぎる（再怎么也不为过）", size=11, jp=True)
para("・疲れ（　　）て、もう歩けない。→ すぎ", size=11, jp=True)
para("・「8時を過ぎた」の「過ぎる」と「食べすぎる」の「すぎる」の違い：前者＝时间经过，后者＝程度过头。", size=11, jp=True)

para("", size=6)
para("整理：naginavi · 2026-10-28", size=9, color=GREY)

out = r"C:\学习\日语\语法\すぎる_过于太过_语法笔记.docx"
doc.save(out)
print("saved:", out)
