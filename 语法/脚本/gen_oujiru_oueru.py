# -*- coding: utf-8 -*-
"""に応じる・に応える 辨析笔记 docx，格式/配色对齐 gen_grammar_two.py 的 build()。"""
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

# ---------- に応じる・に応える ----------
build(
    os.path.join(BASE, "に応じる・に応える_顺应与回应_语法笔记.docx"),
    "～に応じる／～に応える（顺应～／回应～）",
    "N2 文法札记 · 薰 ｜ 标签：動詞（サ変）／対応・応答／「根据～相应处理／不辜负～的期待」",
    ketsuzoku=[
        ("・名詞 ＋ に ＋ 応じる／応じて／応じた：状況に応じる・年収に応じて・能力に応じた課題", True),
        ("・名詞 ＋ に ＋ 応える／応えて／応えた：期待に応える・要望に応えて・信頼に応えた行動", True),
        ("→ 两者都接「名詞＋に」，且都常以「～て／～た」形式做状语或连体修饰。区别在搭配对象与语感。", False),
    ],
    imi=[
        ("・～に応じる（応じて）：「～に合わせて（対応・処理する）」。中文「根据～／顺应～／接受（要求）」。", True),
        ("→ 対象：状況・変化・年齢・収入・要望・注文・質問など。客観的・機械的に合わせる。", False),
        ("・～に応える：「（相手の切なる期待・要求）を満たすように行動する」。中文「回应～／不辜负～」。", True),
        ("→ 対象：期待・信頼・要望など。相手の気持ちを受け止めて、努力してこたえる感情込み。", False),
        ("・核心対比＝応じる「按条件机械对应」 vs 応える「带着感情回应期待」。", True),
    ],
    examples=[
        ("経済状況の変化に応じて、計画を修正する必要がある。", "需要根据经济状况的变化，相应地修正计划。"),
        ("この店では季節に応じてメニューを変えている。", "这家店会根据季节更换菜单。"),
        ("参加者のレベルに応じたクラス分けがされている。", "按参加者的水平进行分班。"),
        ("窓口ではお客様のご質問に応じる係員を配置している。", "窗口配备了应对顾客咨询的工作人员。"),
        ("ファンの期待に応えることができて、本当に嬉しい。", "能够不辜负粉丝的期待，真的很高兴。"),
        ("消費者の要望に応えた新しい携帯電話がよく売れている。", "回应消费者需求的新款手机卖得很好。"),
        ("彼は親の期待に応えて、立派な医者になった。", "他没有辜负父母的期望，成了一名出色的医生。"),
        ("長年の信頼に応えるため、全力で対応いたします。", "为了回报多年的信任，我们将全力应对。"),
    ],
    points=[
        "に応じて（応じる）：客观、机械地「按～相应处理」。常用于随条件变化而调整（年収に応じて税額が変わる）。",
        "に応えて（応える）：带感情地「回应、不辜负」。固定搭配＝期待に応える／信頼に応える／要望に応える。",
        "N2 高频坑：「期待」基本只能搭配応える（× 期待に応じて）。因 期待 是对方的感情，需要感情回应而非机械对应。",
        "「要望・要求」两者皆可：要望に応じる 偏「受理・按其办理」；要望に応える 偏「努力满足、不辜负」。",
        "応える 还有另一义：「～が身に応える」＝寒冷/劳累等强烈作用于身体（寒さが身に応える）。N1 级别，注意区分。",
        "応じる・応える 都是サ変動詞，自他属性相同（自动词用法为主：「注文に応じる」）。「に」表示对象，不表示原因。",
        "混同注意：～に応じて ≠ ～につれて。応じて 是「主观上按条件调整」，つれて 是「自然连带变化」（身長が伸びるにつれて）。",
    ],
    rows=[
        ("～に応じる／応じて", "根据～／顺应～", "客观机械地按条件对应"),
        ("～に応える／応えて", "回应～／不辜负～", "带感情回应期待・信頼"),
        ("～によって", "根据／由于／靠", "原因・手段・依据，范围最广"),
        ("～に基づいて", "基于～", "以～为依据基础（法规・数据）"),
        ("～に沿って", "沿着～／遵循～", "不偏离方针・计划・说明"),
        ("～につれて", "随着～", "自然连带变化，非主观调整"),
    ],
    renshuu=[
        ("・収入（　）税額が決まる。→ に応じて（机械对应）", True),
        ("・ファンの期待（　）優勝を果たした。→ に応えて（期待＝感情回应）", True),
        ("・「（×）期待に応じて」が不自然な理由は？→ 期待は相手の感情なので「応えて」で感情込みでこたえる", True),
        ("・寒さが身（　）。→ に応える（別義：强烈作用于身体）", True),
    ],
)
