# -*- coding: utf-8 -*-
import os as _os; __file__ = _os.path.join(_os.path.dirname(_os.path.dirname(_os.path.abspath(__file__))), _os.path.basename(__file__))  # relocated: outputs go to parent dir
"""生成「生_汉字读音辨析_语法笔记.docx」，开头嵌入生读音分布图。"""
from docx import Document
from docx.shared import Pt, RGBColor, Inches
from docx.oxml.ns import qn
from docx.enum.text import WD_ALIGN_PARAGRAPH
import datetime
import os

EA = "微软雅黑"
JP = "Meiryo"
BASE = r"C:\学习\日语\语法"
IMG = os.path.join(BASE, "生_读音分布图.png")
OUT = os.path.join(BASE, "生_汉字读音辨析_语法笔记.docx")

RED   = RGBColor(0xC0, 0x39, 0x2B)
BLUE  = RGBColor(0x2E, 0x5C, 0x8A)
GREEN = RGBColor(0x55, 0x6B, 0x55)
AMBER = RGBColor(0xB8, 0x7A, 0x00)
GREY  = RGBColor(0x55, 0x55, 0x55)
DARKBLUE  = RGBColor(0x0C, 0x44, 0x7C)
DARKTEAL  = RGBColor(0x08, 0x50, 0x41)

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

def para(text="", size=11, color=None, bold=False, jp=False):
    p = doc.add_paragraph()
    if text:
        r = p.add_run(text)
        set_run_font(r, size, color, bold, jp)
    return p

# ---------- 封面 ----------
para("「生」的读音（セイ・ショウ ＋ 五个训读）", size=20, color=RED, bold=True)
para("N2 文法札记 · 薰 ｜ 标签：漢字音／音読み二读・訓読み五读", size=10, color=GREY)
para("", size=4)

# ---------- 读音分布图 ----------
p = doc.add_paragraph()
p.alignment = WD_ALIGN_PARAGRAPH.CENTER
if os.path.exists(IMG):
    run = p.add_run()
    run.add_picture(IMG, width=Inches(5.6))
para("▲「生」读音分布图：音読み二读 + 訓読み五读", size=9, color=GREY)
para("", size=6)

# ---------- 1 音読み ----------
para("1. 音読み：セイ vs ショウ（二选一）", size=14, color=BLUE, bold=True)
para("セイ（默认读法）——大多数汉语词：", size=11, color=DARKBLUE, bold=True)
para("・先生（せんせい）・学生（がくせい）・生活（せいかつ）・生徒（せいと）・生物（せいぶつ）・人生（じんせい）", size=11, jp=True)
para("ショウ（少数派）：", size=11, color=DARKBLUE, bold=True)
para("・誕生（たんじょう）・誕生日（たんじょうび）・一生（いっしょう）・生涯（しょうがい）・後生（ごしょう）", size=11, jp=True)
para("", size=4)
para("好用的规则：", size=11, bold=True)
para("・「っ＋生」促音便后必读ショウ：一生懸命（いっしょうけんめい）、誕生日（たんじょうび）。", size=11, jp=True)
para("・没有「っ」就先想セイ。", size=11, jp=True)
para("・高频对比：先生（せんせい） vs 誕生日（たんじょうび）。", size=11, jp=True)

# ---------- 2 訓読み ----------
para("2. 訓読み：五读", size=14, color=BLUE, bold=True)
table = doc.add_table(rows=1, cols=3)
table.style = "Light Grid Accent 1"
for c, txt in zip(table.rows[0].cells, ["音", "例词", "意义方向"]):
    r = c.paragraphs[0].add_run(txt); set_run_font(r, 11, None, True)
rows = [
    ("い（きる／かす）", "生きる・生かす・生きがい", "「活着」→活用、发挥"),
    ("う（まれる／む）", "生まれる・生む・生まれつき", "「出生、产出」"),
    ("は（える／やす）", "生える・生やす", "草木「长出来／培育」"),
    ("なま", "生ビール・生野菜・生水・生放送", "「生的、没加工的」"),
    ("き", "生糸（きいと）・生地（きじ）", "「原样、直接」（少数派，N1 偶考）"),
]
for a, b, c in rows:
    cells = table.add_row().cells
    r = cells[0].paragraphs[0].add_run(a); set_run_font(r, 11, None, False, True)
    r = cells[1].paragraphs[0].add_run(b); set_run_font(r, 11, None, False, True)
    r = cells[2].paragraphs[0].add_run(c); set_run_font(r, 11)

# ---------- 3 陷阱 ----------
para("3. 陷阱（考试最爱）", size=14, color=BLUE, bold=True)
points = [
    "生物 两种读法：せいぶつ（生物学意义的生物）⇔ なまもの（生的食物、生鲜）。",
    "一生 ＝ いっしょう（促音便→ショウ），别读成 いっせい（那是「一斉」）。",
    "生け花 ＝ いけばな（い 段，不是 は）。",
    "生前（せいぜん） vs 一生（いっしょう）：一个セイ一个ショウ，纯靠记。",
]
for t in points:
    p = doc.add_paragraph(style="List Number")
    r = p.add_run(t); set_run_font(r, 11, AMBER)

# ---------- 4 練習 ----------
para("4. 練習（自检）", size=14, color=BLUE, bold=True)
renshuu = [
    "・彼は日本で（　）まれた。→ 生（う）",
    "・誕（　）日にお祝いをもらった。→ 生（じょう・たんじょうび）",
    "・これは（　）の野菜なので、加熱しないで食べる。→ 生（なま）",
    "・岩の隙間から草が（　）えている。→ 生（は）",
    "・大事な話だから、聞いた（　）かす。→ 生（い）",
    "・「生物」の二つの読みと意味は？→ せいぶつ＝生物学意义的生物；なまもの＝生的食物",
]
for t in renshuu:
    para(t, size=11, jp=True)

para("", size=6)
para("整理：naginavi · " + datetime.date.today().isoformat(), size=9, color=GREY)

try:
    doc.save(OUT)
    print("saved:", OUT)
except PermissionError:
    print("SKIPPED (file open in editor, regenerate after closing):", OUT)
