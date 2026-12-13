# -*- coding: utf-8 -*-
import os as _os; __file__ = _os.path.join(_os.path.dirname(_os.path.dirname(_os.path.abspath(__file__))), _os.path.basename(__file__))  # relocated: outputs go to parent dir
"""生成「複合動詞词尾_抜く・直す・出す・かける等_语法笔记.docx」，格式/配色对齐 gen_sue_ni_docx.py。"""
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

def add_table(rows_data, headers):
    table = doc.add_table(rows=1, cols=len(headers))
    table.style = "Light Grid Accent 1"
    for c, txt in zip(table.rows[0].cells, headers):
        r = c.paragraphs[0].add_run(txt); set_run_font(r, 11, None, True)
    for row in rows_data:
        cells = table.add_row().cells
        for i, (cell, txt) in enumerate(zip(cells, row)):
            jp = i != len(row) - 1  # 说明列用中文
            r = cell.paragraphs[0].add_run(txt); set_run_font(r, 11, None, False, jp)

# 封面标题
para("複合動詞词尾大全（抜く・直す・出す・かける 们）", size=20, color=RED, bold=True)
para("N2 語彙・文法札记 · 薰 ｜ 标签：動詞ます形＋後缀／複合動詞", size=10, color=GREY)
para("", size=6)

para("1. 接続（怎么接）", size=14, color=BLUE, bold=True)
para("・動詞ます形（去ます）＋ 抜く／直す／出す／かける／始める／続ける／込む／切る／合う …", size=11, jp=True)
para("・例：読む → 読み＋終わる＝読み終わる；食べる → 食べ＋すぎる＝食べすぎる", size=11, jp=True)
para("→ 前项动词给「动作」，后缀词尾给「方向・程度・完成度」等信息。", size=10, color=GREY)

para("2. 分组清单", size=14, color=BLUE, bold=True)

para("① 开始・进行系", size=12, color=AMBER, bold=True)
add_table([
    ("～始める", "开始做（有意识）", "読み始める"),
    ("～出す", "突然开始・…起来（突发、控制不住）", "泣き出す、降り出す"),
    ("～かける", "刚开始做・做到一半・差点…", "書きかけの手紙、死にかけた"),
    ("～かかる", "就要…了（自发趋势）", "落ちかかる、壊れかかる"),
    ("～続ける", "持续", "走り続ける"),
    ("～っぱなし", "…着不管（N2 文法）", "つけっぱなし"),
], ["词尾", "意思", "例"])

para("② 完成・彻底系", size=12, color=AMBER, bold=True)
add_table([
    ("～終わる／終える", "做完", "読み終わる"),
    ("～上げる", "做完（成品感）", "書き上げる、作り上げる"),
    ("～抜く", "坚持到底・彻底", "頑張り抜く、考え抜く"),
    ("～通す", "从头到尾・贯彻", "走り通す、やり通す"),
    ("～切る／きれる", "完全…／能做完・卖光", "食べ切る、使いきれる、売り切れる"),
    ("～込む", "深深入…", "覚え込む、考え込む、入り込む"),
], ["词尾", "意思", "例"])

para("③ 重做・互相系", size=12, color=AMBER, bold=True)
add_table([
    ("～直す", "重做（修正）", "書き直す、やり直す"),
    ("～返す", "再做一次", "言い返す、読み返す"),
    ("～合う", "互相做", "助け合う、話し合う"),
    ("～替える／換える", "…换成", "取り替える、乗り換える"),
], ["词尾", "意思", "例"])

para("④ 程度・失误系", size=12, color=AMBER, bold=True)
add_table([
    ("～すぎる", "过度", "食べすぎる"),
    ("～損ねる", "没能…（委婉失败）", "聞き損ねる"),
    ("～忘れる", "忘了做", "言い忘れる"),
    ("～残す", "留下没做", "言い残す、食べ残す"),
    ("～逃す", "错过", "見逃す、聞き逃す"),
    ("～得る（うる）", "有可能", "起こり得る"),
], ["词尾", "意思", "例"])

para("3. 法（N2 考点）", size=14, color=BLUE, bold=True)
points = [
    "出す vs 始める：出す＝突发・自然发生（雨が降り出す）；始める＝主观开始（勉強し始める）。",
    "かける vs かかる：他动词・主动做到一半（言いかける）vs 自动词・自然趋势（倒れかかる）。",
    "抜く vs 通す：抜く重「彻底・竭尽全力」；通す重「从头到尾不间断・贯彻」。",
    "きれる vs 終わる：きれる带「用完・断绝」语感（売り切れる＝卖光 ≠ 売り終わる＝卖完收摊）。",
    "直す vs 返す：直す＝修正重做；返す＝单纯再来一次（言い返す＝回嘴/重复说）。",
    "～っぱなし（N2 文法）：该关的该收的放着不管，多含负面评价。",
    "～得る：读音两分——连用修饰读「うる」，句尾「うる／える」均可（あり得る＝ありうる／ありえる）。",
]
for i, t in enumerate(points, 1):
    p = doc.add_paragraph(style="List Number")
    r = p.add_run(t); set_run_font(r, 11, AMBER)

para("4. 練習（自检）", size=14, color=BLUE, bold=True)
para("・急に雨が降り（　　）。→ 出した（突发）", size=11, jp=True)
para("・この手紙は書き（　　）だ。まだ本文が終わっていない。→ かけ", size=11, jp=True)
para("・最後まで走り（　　）人が勝つ。→ 通す（从头到尾）", size=11, jp=True)
para("・期限までに原稿を書き（　　）した。→ 上げ（完成成品）", size=11, jp=True)
para("・コンサートのチケットは売り（　　）になった。→ 切れ（卖光）", size=11, jp=True)
para("・そういう事故は起こり（　　）。→ うる／える（有可能）", size=11, jp=True)

para("", size=6)
para("整理：naginavi · 2026-10-28", size=9, color=GREY)

out = r"C:\学习\日语\语法\複合動詞词尾_抜く・直す・出す・かける等_语法笔记.docx"
doc.save(out)
print("saved:", out)
