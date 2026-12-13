# -*- coding: utf-8 -*-
import os as _os; __file__ = _os.path.join(_os.path.dirname(_os.path.dirname(_os.path.abspath(__file__))), _os.path.basename(__file__))  # relocated: outputs go to parent dir
"""生成「向き・向け_适合与面向_语法笔记.docx」，格式/配色对齐 gen_sue_ni_docx.py。"""
from docx import Document
from docx.shared import Pt, RGBColor, Inches
from docx.oxml.ns import qn
from docx.enum.text import WD_ALIGN_PARAGRAPH
import os

EA = "微软雅黑"
JP = "Meiryo"

BASE = r"C:\学习\日语\语法"
PIC = os.path.join(BASE, "图片", "向き向け_适合与面向对比图.png")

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
para("向き・向け（适合与面向）", size=20, color=RED, bold=True)
para("N2 文法札记 · 薰 ｜ 标签：名詞＋向き／向け／対象限定／「恰好适合」vs「专门做给」", size=10, color=GREY)
para("", size=6)

# 概念图（嵌于「1. 接続」之前）
if os.path.exists(PIC):
    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p.add_run().add_picture(PIC, width=Inches(5.8))

para("1. 接続（怎么接）", size=14, color=BLUE, bold=True)
para("・名詞＋向き：子供向き、初心者向き、上級者向き、女性向き、家族向き", size=11, jp=True)
para("・名詞＋向け：若者向け、初心者向け、海外向け、ビジネス向け", size=11, jp=True)
para("・名詞＋向けに＋動詞：初心者向けに書く／作る／販売する", size=11, jp=True)
para("・名詞＋に向けて：目標に向けて、優勝に向けて（朝向目标而行动）", size=11, jp=True)
para("・方位詞＋向き（朝向義）：南向きの部屋、東向きの窓", size=11, jp=True)
para("→ 两者都接名词后构成复合词，词形只有一字之差（き／け），读作都为「むき」。", size=10, color=GREY, jp=True)

para("2. 意味（什么意思）", size=14, color=BLUE, bold=True)
para("【向き】", size=12, color=AMBER, bold=True)
para("① 适合：事物・内容的性质「恰好适合」某类对象（客观属性，不问制作意图）。", size=11)
para("② 朝向：部屋・窓など面朝的方向（南向き＝朝南）。", size=11)
para("③ 惯用「知らん向きをする」：装作没看见／不理睬。", size=11)
para("【向け】", size=12, color=AMBER, bold=True)
para("① 面向：制作者「专门以……为对象」而制作・发送（人为意图，目标明确）。", size=11)
para("② 派生「～に向けて」：把方向/目标对准……（カメラを観客に向ける／目標に向けて進む）。", size=11)

para("3. 例文（N2 读解／听解语境）", size=14, color=BLUE, bold=True)
examples = [
    ("このゲームは初心者向きで、ルールも操作も簡単だ。", "这个游戏适合新手，规则和操作都简单。"),
    ("この温泉は家族向きで、設備も料金も安心できる。", "这个温泉适合家庭，设施和价格都让人放心。"),
    ("南向きの部屋は冬でも日当たりがいい。", "朝南的房间冬天采光也好。"),
    ("彼は知らん向きをして通り過ぎた。", "他装作没看见就走了过去。"),
    ("この雑誌は20代の女性向けに編集されている。", "这本杂志是面向二十多岁女性编辑的。"),
    ("うちの会社は海外向けの商品を開発している。", "我们公司在开发面向海外的商品。"),
    ("初心者向けに、専門用語を避けて説明した。", "为初学者避开了专业术语进行说明。"),
    ("優勝という目標に向けて、毎日練習を重ねている。", "朝着夺冠的目标每天反复练习。"),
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
    "向き＝客观性质「恰好适合」；向け＝制作意图「专门做给」。这是 N2 最经典的形近选择考点。",
    "判断技巧看谓语：谓语是「作る・書く・編集する・販売する・輸出する」等意图动作 → 用向け；句子在谈事物性质・内容・难度 → 用向き。",
    "只有 向け 能后续「に＋動詞」表目的（○ 初心者向けに書く；× 初心者向きに書く）。",
    "只有 向き 有「朝向」义（南向き・東向き・北向き）与惯用「知らん向き」。",
    "「～に向けて」＝朝着目标/方向（动作指向），别与「～向け（面向对象）」混淆：目標に向けて努力する／海外向けに輸出する。",
    "「子供向きの番組 vs 子供向けの番組」可并存：前者＝内容恰好适合儿童（大人也能看），后者＝专为儿童制作（对象被限定）。",
    "向き还有谚语用法「〜向きもしない」（连头都不回/根本不理），N2 读解偶尔出现，认识即可。",
]
for i, t in enumerate(points, 1):
    p = doc.add_paragraph(style="List Number")
    r = p.add_run(t); set_run_font(r, 11, AMBER)

para("5. 近义・形近辨析", size=14, color=BLUE, bold=True)
rows = [
    ("～向き", "性质上适合", "客观属性，碰巧合适，不问意图"),
    ("～向け", "专门面向", "制作者意图，目标对象明确限定"),
    ("～に向けて", "朝着（方向/目标）", "动作的方向、瞄准的目标"),
    ("～に対して", "对……（对象）", "动作・态度所指向的对象"),
    ("～に向く（動詞）", "朝向；适合", "「南に向く」朝南；「仕事に向く性格」适合"),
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
para("・この説明書は初心者（　　）に書かれている。→ 向け", size=11, jp=True)
para("・この番組は内容がやさしくて子供（　　）だ。→ 向き", size=11, jp=True)
para("・新商品を若者（　　）に販売する戦略だ。→ 向け", size=11, jp=True)
para("・（　　）の部屋は冬も暖かい。→ 南向き（朝向義）", size=11, jp=True)
para("・「向き」と「向け」の違いを一言で：向き＝「谁用着恰好合适」；向け＝「做给谁用」。", size=11, jp=True)

para("", size=6)
para("整理：naginavi · 2026-11-30", size=9, color=GREY)

out = r"C:\学习\日语\语法\向き・向け_适合与面向_语法笔记.docx"
doc.save(out)
print("saved:", out)
