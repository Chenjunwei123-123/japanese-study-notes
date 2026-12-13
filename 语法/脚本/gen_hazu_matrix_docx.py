# -*- coding: utf-8 -*-
import os as _os; __file__ = _os.path.join(_os.path.dirname(_os.path.dirname(_os.path.abspath(__file__))), _os.path.basename(__file__))  # relocated: outputs go to parent dir
"""生成「はず_推测四格矩阵_语法笔记.docx」，格式/配色对齐 gen_sue_ni_docx.py。"""
from docx import Document
from docx.shared import Pt, RGBColor, Inches
from docx.oxml.ns import qn
from docx.enum.text import WD_ALIGN_PARAGRAPH
import os

EA = "微软雅黑"
JP = "Meiryo"

BASE = r"C:\学习\日语\语法"
PIC = os.path.join(BASE, "图片", "はず_推测四格矩阵图.png")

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
para("はず（推测矩阵：应该・不可能・本应该・本不该）", size=20, color=RED, bold=True)
para("N2 文法札记 · 薰 ｜ 标签：推定／はずだ・ないはずだ・はずがない・はずだった・はずではなかった", size=10, color=GREY)
para("", size=6)

# 概念图（嵌于「1. 接続」之前）
if os.path.exists(PIC):
    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p.add_run().add_picture(PIC, width=Inches(5.8))

para("1. 接続（怎么接）", size=14, color=BLUE, bold=True)
para("・動詞／い形容詞／な形容詞＋な／名詞＋の ＋ はず：行くはず・寒いはず・元気なはず・学生のはず", size=11, jp=True)
para("・はずだ／はずです：肯定推测（现在）", size=11, jp=True)
para("・ない形＋はずだ：行かないはずだ・開いていないはずだ（否定推测・现在）", size=11, jp=True)
para("・はず＋だった：出すはずだった（过去・预想落空）", size=11, jp=True)
para("・はず＋ではなかった：来るはずではなかった（过去・否定）", size=11, jp=True)
para("・はず＋がない：あるはずがない（强断定否定；はずはない 同义稍缓）", size=11, jp=True)
para("→ 同一个「はず」，后接だ／ない／だった／ではなかった／がない 变出全矩阵。", size=10, color=GREY, jp=True)

para("2. 意味（什么意思）", size=14, color=BLUE, bold=True)
para("【はずだ】应该・想必（推测成立）：有依据的推量 →「按理说会……」。", size=11)
para("【ないはずだ】按理不会：普通否定推测，语气平缓 →「照理推测应该不……」。", size=11)
para("【はずがない】绝不可能：说话人强烈断定的否定 →「绝不可能……」，常与 絶対（に）・そんな 呼应。", size=11)
para("【はずだった】本应该（没实现）：预想与现实相反，落空・后悔・责备 →「本该……（却没……）」。", size=11)
para("【はずではなかった】本来不应该：对已发生结果的否定评价・后悔；另有「计划外」义（本不在安排中）。", size=11)

para("3. 例文（N2 读解／听解语境）", size=14, color=BLUE, bold=True)
para("■ はずだ", size=12, color=AMBER, bold=True)
examples1 = [
    ("彼は毎日練習しているから、今日の試合は勝てるはずだ。", "他每天都练习，今天的比赛应该能赢。"),
    ("会議は3時からのはずだから、まだ時間がある。", "会议应该3点开始，所以还有时间。"),
]
for jp, zh in examples1:
    p = doc.add_paragraph()
    r = p.add_run("例："); set_run_font(r, 11, BLUE, True)
    r = p.add_run(jp); set_run_font(r, 11, None, False, True)
    p2 = doc.add_paragraph()
    r = p2.add_run("訳："); set_run_font(r, 11, GREEN, True)
    r = p2.add_run(zh); set_run_font(r, 11, GREEN)

para("■ ないはずだ（按理不会）", size=12, color=AMBER, bold=True)
examples2 = [
    ("今日は日曜日だから、銀行は開いていないはずだ。", "今天是周日，银行应该没开门。"),
    ("彼は今週出張中だから、来ないはずだ。", "他这周出差，应该不会来。"),
]
for jp, zh in examples2:
    p = doc.add_paragraph()
    r = p.add_run("例："); set_run_font(r, 11, BLUE, True)
    r = p.add_run(jp); set_run_font(r, 11, None, False, True)
    p2 = doc.add_paragraph()
    r = p2.add_run("訳："); set_run_font(r, 11, GREEN, True)
    r = p2.add_run(zh); set_run_font(r, 11, GREEN)

para("■ はずがない（绝不可能）", size=12, color=AMBER, bold=True)
examples3 = [
    ("昨日彼に直接話したんだから、知らないはずがない。", "昨天直接跟他说了，他不可能不知道。"),
    ("そんなことが起こるはずがない。", "那种事绝不可能发生。"),
]
for jp, zh in examples3:
    p = doc.add_paragraph()
    r = p.add_run("例："); set_run_font(r, 11, BLUE, True)
    r = p.add_run(jp); set_run_font(r, 11, None, False, True)
    p2 = doc.add_paragraph()
    r = p2.add_run("訳："); set_run_font(r, 11, GREEN, True)
    r = p2.add_run(zh); set_run_font(r, 11, GREEN)

para("■ はずだった（本应该・落空）", size=12, color=AMBER, bold=True)
examples4 = [
    ("レポートは昨日出すはずだったのに、忘れてしまった。", "报告本该昨天交，却忘了。"),
    ("天気予報では雨が降るはずだったが、一日中晴れた。", "预报说会下雨，结果全天放晴。"),
]
for jp, zh in examples4:
    p = doc.add_paragraph()
    r = p.add_run("例："); set_run_font(r, 11, BLUE, True)
    r = p.add_run(jp); set_run_font(r, 11, None, False, True)
    p2 = doc.add_paragraph()
    r = p2.add_run("訳："); set_run_font(r, 11, GREEN, True)
    r = p2.add_run(zh); set_run_font(r, 11, GREEN)

para("■ はずではなかった（本不该・计划外）", size=12, color=AMBER, bold=True)
examples5 = [
    ("こんな結果になるはずではなかった。計画のどこかが狂ってしまった。", "本不该变成这样的结果，计划某处出了岔子。"),
    ("ここで負けるはずではなかったのに……。", "本不该在这里输掉的……。"),
]
for jp, zh in examples5:
    p = doc.add_paragraph()
    r = p.add_run("例："); set_run_font(r, 11, BLUE, True)
    r = p.add_run(jp); set_run_font(r, 11, None, False, True)
    p2 = doc.add_paragraph()
    r = p2.add_run("訳："); set_run_font(r, 11, GREEN, True)
    r = p2.add_run(zh); set_run_font(r, 11, GREEN)

para("4. 法（语法要点 · N2 考点）", size=14, color=BLUE, bold=True)
points = [
    "矩阵总览：はず（推测）× 肯定/否定 × 现在/过去 → はずだ／ないはずだ／はずだった／はずではなかった。",
    "最大考点 ないはずだ vs はずがない：前者＝普通否定推量「按理不会」（语气平缓）；后者＝强断定「绝不可能」（说话人主观确信）。选择题常设这对陷阱。",
    "はずがない 常与 絶対（に）・そんな 呼应；看到这些副词优先选 はずがない。",
    "はずだった 必含「预想落空」语感，常与 のに／が／けれど 呼应；落空之后多接后悔・责备。",
    "はずではなかった 两义：①本不该发生（こんなはずではなかった＝哀叹）；②计划外（出張のはずではなかった＝本来不是安排出差的，计划变了）。读解里多为①。",
    "な形容詞／名詞 的否定推测用 ではない：元気ではないはずだ／学生ではないはずだ。",
    "はずはない 与 はずがない 同义，语气稍缓和；对比 わけがない＝道理上讲不通的不可能。",
]
for i, t in enumerate(points, 1):
    p = doc.add_paragraph(style="List Number")
    r = p.add_run(t); set_run_font(r, 11, AMBER)

para("5. 近义・形近辨析", size=14, color=BLUE, bold=True)
rows = [
    ("～はずだ", "应该・想必（推测）", "有依据的肯定推量"),
    ("～ないはずだ", "按理不会", "普通否定推量，语气平缓"),
    ("～はずがない", "绝不可能", "强断定否定；絶対・そんな呼应"),
    ("～はずだった", "本应该（没实现）", "与现实相反，のに呼应"),
    ("～はずではなかった", "本不该／计划外", "后悔・哀叹；予定变更"),
    ("～わけがない", "不可能（道理上）", "从道理上讲不通"),
    ("～にちがいない", "一定是", "主观确信的强肯定推测"),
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
para("・今日は祭日だから、銀行は開いて（　　　　）だ。→ いないはず（ないはずだ）", size=11, jp=True)
para("・昨日直接話したんだから、知らない（　　）がない。→ はず", size=11, jp=True)
para("・レポートは昨日出す（　　）だったのに、忘れた。→ はず", size=11, jp=True)
para("・こんな（　　）ではなかった。計画が狂ってしまった。→ はず", size=11, jp=True)
para("・「ないはずだ」と「はずがない」の違いを一言で：ないはずだ＝按理不会（平缓）；はずがない＝绝不可能（强断定）。", size=11, jp=True)

para("", size=6)
para("整理：naginavi · 2026-11-30", size=9, color=GREY)

out = r"C:\学习\日语\语法\はず_推测四格矩阵_语法笔记.docx"
doc.save(out)
print("saved:", out)
