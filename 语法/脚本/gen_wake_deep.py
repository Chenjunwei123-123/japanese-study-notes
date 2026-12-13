# -*- coding: utf-8 -*-
import os as _os; __file__ = _os.path.join(_os.path.dirname(_os.path.dirname(_os.path.abspath(__file__))), _os.path.basename(__file__))  # relocated: outputs go to parent dir
"""生成「わけ_难怪_语法笔记.docx」四句型深度版，并在开头嵌入わけ家族四分图。"""
from docx import Document
from docx.shared import Pt, RGBColor, Inches
from docx.oxml.ns import qn
from docx.enum.text import WD_ALIGN_PARAGRAPH
import datetime
import os

EA = "微软雅黑"
JP = "Meiryo"
BASE = r"C:\学习\日语\语法"
IMG = os.path.join(BASE, "わけ_四分图.png")
OUT = os.path.join(BASE, "わけ_难怪_语法笔记.docx")

RED   = RGBColor(0xC0, 0x39, 0x2B)
BLUE  = RGBColor(0x2E, 0x5C, 0x8A)
GREEN = RGBColor(0x55, 0x6B, 0x55)
AMBER = RGBColor(0xB8, 0x7A, 0x00)
GREY  = RGBColor(0x55, 0x55, 0x55)
# 四分图卡片同款色
C_DARKBLUE  = RGBColor(0x0C, 0x44, 0x7C)
C_DARKTEAL  = RGBColor(0x08, 0x50, 0x41)
C_DARKCORAL = RGBColor(0x71, 0x2B, 0x13)
C_DARKAMBER = RGBColor(0x63, 0x38, 0x06)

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

def bullet(text, size=11, color=None, bold=False, jp=False):
    p = doc.add_paragraph(style="List Bullet")
    r = p.add_run(text)
    set_run_font(r, size, color, bold, jp)
    return p

# ---------- 封面 ----------
para("～わけ（难怪・并不是・不可能・不可以）", size=20, color=RED, bold=True)
para("N2 文法札记 · 薰 ｜ 标签：形式名詞／理由・結論・部分否定・不可能・禁止", size=10, color=GREY)
para("", size=4)

# ---------- 四分图 ----------
p = doc.add_paragraph()
p.alignment = WD_ALIGN_PARAGRAPH.CENTER
if os.path.exists(IMG):
    run = p.add_run()
    run.add_picture(IMG, width=Inches(5.8))
para("▲「わけ」家族：一个词根，四种结论姿态", size=9, color=GREY)
para("", size=6)

# ---------- 1 接続 ----------
para("1. 接続（怎么接）", size=14, color=BLUE, bold=True)
para("四个句型共用同一个词根「わけ」，接法完全一致：", size=11)
for t in [
    "・動詞普通形 ＋ わけ：行くわけ／行ったわけ／行かないわけ",
    "・い形容詞 ＋ わけ：寒いわけ／寒くないわけ",
    "・な形容詞 ＋ な ＋ わけ：元気なわけ／静かなわけだ",
    "・名詞 ＋ な／の ＋ わけ：学生なわけ／学生のわけ",
]:
    para(t, size=11, jp=True)
para("・わけにはいかない：動詞辞書形 ＋ わけにはいかない（行くわけにはいかない）", size=11, jp=True)
para("・～ないわけにはいかない：動詞ない形 ＋ わけにはいかない（しないわけにはいかない）", size=11, jp=True)

# ---------- 2 意味 ----------
para("2. 意味（什么意思）", size=14, color=BLUE, bold=True)
para("わけだ　＝ 理由在前，结论自然成立。→ 难怪…／怪不得…／也就是说…", size=11, color=C_DARKBLUE, bold=True)
para("わけではない ＝ 否定「～这件事」，但不全盘否定（部分否定）。→ 并不是…／并非…", size=11, color=C_DARKTEAL, bold=True)
para("わけがない ＝ 道理上根本不成立（全盘否定）。→ 不可能…／绝没有…", size=11, color=C_DARKCORAL, bold=True)
para("わけにはいかない ＝ 客观上做得到，但情理・义务・立场上不允许。→ 不可以…／不能…", size=11, color=C_DARKAMBER, bold=True)
para("　　～ないわけにはいかない ＝ 双重否定 → 不得不…／不做不行。", size=11, color=C_DARKAMBER)

# ---------- 3 例文 ----------
para("3. 例文（N2 读解／听解语境）", size=14, color=BLUE, bold=True)
examples = [
    ("日本に10年住んでいたから、日本語が話せるわけだ。", "在日本住了10年，难怪日语说得溜。"),
    ("「彼、今度結婚するんですって」「そういうわけだったんですか」", "“听说他要结婚了。”“原来是这么回事啊。”"),
    ("嫌いなわけではないが、今は時間がない。", "并不是讨厌，只是现在没时间。"),
    ("値段が高いが、品質が悪いわけではない。", "价钱是贵，但质量并不差。"),
    ("会ったこともないのに、知っているわけがない。", "连面都没见过，怎么可能认识。"),
    ("車を運転するから、飲むわけにはいかない。", "要开车，不能喝。"),
    ("先生に頼まれた以上、やらないわけにはいかない。", "既然老师拜托了，就不能不做。"),
]
for jp, zh in examples:
    p = doc.add_paragraph()
    r = p.add_run("例："); set_run_font(r, 11, BLUE, True)
    r = p.add_run(jp); set_run_font(r, 11, None, False, True)
    p2 = doc.add_paragraph()
    r = p2.add_run("訳："); set_run_font(r, 11, GREEN, True)
    r = p2.add_run(zh); set_run_font(r, 11, GREEN)

# ---------- 4 法 ----------
para("4. 法（语法要点 · N2 考点）", size=14, color=BLUE, bold=True)
points = [
    "わけだ ＝ 事理からの自然な結論・納得（なるほど、そういうことか）。会話で「そういうわけだ／というわけだ」常表示“原来如此、恍然大悟”。",
    "わけではない ＝ 部分否定：否定焦点在「～这件事本身」，常与「ただ／ほんとうは／が」搭配，后句留有余地。全盘否定不能用这个形。",
    "わけがない ＝ 强断定的不可能：「道理上根本不可能」≈ はずがない。口语还有「わけあるもんか」这种反问形式。",
    "わけにはいかない ＝ 社会常识・义务・良心「不允许」：不是能力上做不到，而是立场使然。能力不行 → できない；立场不行 → わけにはいかない。这个区分是 N2 听解最爱考的点。",
    "～ないわけにはいかない ＝ 双重否定「不做不行」→ 不得不。近义：～ざるを得ない（书面、客观所迫）。口语里「～ないわけにはいかない」更常见，带“情理上过不去”的语感。",
    "わけ vs はず（N2 最频考点之一）：わけ＝理由から「当然そうなる」（解释性，回看已发生的事）；はず＝証拠から「推測してそうなるはず」（预测性，推断未确认的事）。",
    "形近防坑：わけがない（不可能）vs わけではない（并不是）——一个全盘否定，一个部分否定；填空题二选一时看后句有没有「ただ／が」留余地。",
]
for t in points:
    p = doc.add_paragraph(style="List Number")
    r = p.add_run(t); set_run_font(r, 11, AMBER)

# ---------- 5 辨析表 ----------
para("5. 近义・形近辨析", size=14, color=BLUE, bold=True)
table = doc.add_table(rows=1, cols=3)
table.style = "Light Grid Accent 1"
for c, txt in zip(table.rows[0].cells, ["詞", "意思", "侧重"]):
    r = c.paragraphs[0].add_run(txt); set_run_font(r, 11, None, True)
rows = [
    ("～わけだ", "难怪／当然／说得通", "理由 → 结论自然成立"),
    ("～わけではない", "并不是", "部分否定，留余地"),
    ("～わけがない", "不可能", "道理上全盘否定"),
    ("～はずがない", "不可能", "证据上的推断否定"),
    ("～わけにはいかない", "不可以", "立场・情理不允许"),
    ("～ないわけにはいかない", "不得不", "情理・义务所迫（双重否定）"),
    ("～ざるを得ない", "不得不", "客观情况所迫，书面语"),
    ("～てはいけない", "不许", "明令禁止，态度直接"),
    ("～はずだ", "应该（是那样）", "证据推断，预测性"),
]
for a, b, c in rows:
    cells = table.add_row().cells
    r = cells[0].paragraphs[0].add_run(a); set_run_font(r, 11, None, False, True)
    r = cells[1].paragraphs[0].add_run(b); set_run_font(r, 11)
    r = cells[2].paragraphs[0].add_run(c); set_run_font(r, 11)

# ---------- 6 練習 ----------
para("6. 練習（自检）", size=14, color=BLUE, bold=True)
renshuu = [
    "・朝から何も食べていないから、お腹が空く（　）だ。→ わけ",
    "・彼が知らない（　）がない。一緒にいたのだから。→ わけ",
    "・嫌いな（　）ではないが、今は時間がない。→ わけ",
    "・今日は試験があるから、遊ぶ（　）にはいかない。→ わけ",
    "・大事な会議があるから、休み（　）にはいかない。→ ないわけ（＝やらないわけにはいかない）",
    "・「わけだ」と「はずだ」の違いは？→ わけだ＝理由からの必然・納得；はずだ＝証拠からの推測",
]
for t in renshuu:
    para(t, size=11, jp=True)

para("", size=6)
para("整理：naginavi · " + datetime.date.today().isoformat() + "（四句型深度版）", size=9, color=GREY)

try:
    doc.save(OUT)
    print("saved:", OUT)
except PermissionError:
    print("SKIPPED (file open in editor, regenerate after closing):", OUT)
