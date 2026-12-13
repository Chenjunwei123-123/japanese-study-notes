# -*- coding: utf-8 -*-
"""よう（ようだ・ように 系列）单点语法笔记 docx，格式对齐 gen_grammar_two.py 的 build()。"""
import os
import datetime
from docx import Document
from docx.shared import Pt, RGBColor
from docx.oxml.ns import qn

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

    # 封面标题
    para(title, size=20, color=RED, bold=True)
    para(subtitle, size=10, color=GREY)
    para("", size=6)

    # 家族结构图（封面下方）
    pic = r"C:\学习\日语\语法\图片\よう_家族结构图.png"
    if os.path.exists(pic):
        from docx.shared import Inches
        from docx.enum.text import WD_ALIGN_PARAGRAPH
        p = doc.add_paragraph()
        p.alignment = WD_ALIGN_PARAGRAPH.CENTER
        p.add_run().add_picture(pic, width=Inches(6.2))
        para("", size=6)

    # 1 接続
    para("1. 接続（怎么接）", size=14, color=BLUE, bold=True)
    for t, jp in ketsuzoku:
        para(t, size=11, jp=jp)

    # 2 意味
    para("2. 意味（什么意思）", size=14, color=BLUE, bold=True)
    for t, jp in imi:
        para(t, size=11, jp=jp)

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
    for t in points:
        p = doc.add_paragraph(style="List Number")
        r = p.add_run(t); set_run_font(r, 11, AMBER)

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
    for t, jp in renshuu:
        para(t, size=11, jp=jp)

    para("", size=6)
    para("整理：naginavi · " + datetime.date.today().isoformat(), size=9, color=GREY)

    doc.save(out)
    print("saved:", out)


BASE = r"C:\学习\日语\语法"

build(
    os.path.join(BASE, "よう_比况推测与目的系列_语法笔记.docx"),
    "～よう（ようだ・ように 系列：像・似乎・为了・变得）",
    "N2 文法札记 · 薰 ｜ 标签：助動詞／比况・推量・目的・变化／「像……／似乎……／为了……／变得……」",
    ketsuzoku=[
        ("・ようだ：動詞・い形容詞普通形＋ようだ／な形容詞＋な・の＋ようだ／名詞＋の＋ようだ → 雨が降るようだ・夢のようだ", True),
        ("・みたいだ（口語）：接続同ようだ、名詞に直接＋みたい → 夢みたいだ", True),
        ("・～ように（目的）：動詞辞書形／ない形／可能形＋ように → 忘れないように・合格できるように", True),
        ("・～ようになる：動詞辞書形／ない形／可能形＋ようになる → 話せるようになる・走るようになった", True),
        ("・～ようにする：動詞辞書形／ない形＋ようにする → 毎日運動するようにする", True),
        ("・～ようとする：動詞意向形（よう・う）＋とする → 乗ろうとする・起きようとした", True),
        ("・～ようがない：動詞連用形（ます形去ます）＋ようがない → 連絡の取りようがない", True),
        ("→ 比況は「まるで・まさに」とよく共起する。否定は「～ないようだ／ようではない」。", False),
    ],
    imi=[
        ("・ようだ① 比況：「～のようだ」＝像……／宛如……（まるで夢のようだ）。", True),
        ("・ようだ② 推量：「似乎／好像……」——基づく自身の観察・感覚による推測（どうやら遅れるようだ）。", True),
        ("・ようだ③ 例示：「像……这样的」——挙例で同類を暗示（～ような人・～ように、丁寧に）。", True),
        ("・ように（目的）：「为了／以便……」——状态实现或避免（忘れないように）。", True),
        ("・ようになる：「变得……」——能力・習慣の変化（話せるようになった）。", True),
        ("・ようにする：「设法做到／注意做到」——人為的努力・維持。", True),
        ("・ようとする：「正要……／试图……」——動作の直前・努力するが未遂。", True),
        ("・ようがない：「没法……／无从……」——方法が存在しない。", True),
    ],
    examples=[
        ("まるで夢のような景色だった。", "宛如梦一般的景色。"),
        ("どうやら電車が遅れるようだ。", "看起来电车好像要晚点。"),
        ("田中さんのような親切な人はめったにいない。", "像田中这样热心的人很少见。"),
        ("風邪をひかないように、気をつけてください。", "请多加注意，以免感冒。"),
        ("練習のおかげで、一年で日本語が話せるようになった。", "多亏练习，一年内变得会说日语了。"),
        ("健康のために、毎朝走るようにしている。", "为了健康，坚持每天早上跑步。"),
        ("電車に乗ろうとした瞬間、ドアが閉まった。", "正要上电车的那一瞬间，门关上了。"),
        ("彼の住所が分からず、連絡の取りようがない。", "不知道他的住址，根本没法联系上他。"),
    ],
    points=[
        "ようだ vs そうだ（様態）vs らしい：ようだ＝亲身观察的直接推测；そうだ（様態）＝眼看要 / 显得（今にも落ちそうだ）；らしい＝有客观依据 / 传闻的推测。N2 选择题第一高频对比。",
        "ようだ vs みたいだ：みたいだ 是ようだ的口语版，书面 / 试题正解多用ようだ。",
        "ように（目的）vs ために：ように 前接非意志・可能・否定形（できる・忘れない），主语常不同、带愿望语气；ために 前接意志性动词 / 名词＋の。×「話せるために」○「話せるように」。",
        "ようになる 接可能动词是经典考点：○「話せるようになる」×「話せるになる」——能力变化必须经「ようになる」中转。",
        "ようにする vs ようになる：する＝人为努力（我控制）；なる＝自然变化（环境 / 结果）。",
        "ようとする 两种用法：①「～ようとした瞬間 / とき」正要做某事时发生突发状况；②「～ようとしたが、～なかった」努力尝试但未实现。",
        "ようがない 接ます形（連用形），固定表「没有……的办法」：「答えようがない」。",
        "比况固定搭配：まるで～のようだ・夢のようだ・水のように流れる。接续规则：ような＋名词、ように＋动词・形容词。",
    ],
    rows=[
        ("～ようだ", "像／似乎", "观察推测＋比喻＋例示，三合一"),
        ("～みたいだ", "像（口语）", "ようだ的口语版"),
        ("～そうだ（様態）", "眼看要／显得", "直觉视觉印象，不表传闻"),
        ("～らしい", "看来／听说像", "有客观依据 / 传闻的推测"),
        ("～ように（目的）", "为了／以便", "前接非意志・可能・否定形"),
        ("～ために", "为了", "前接意志性动词・名词の"),
        ("～ようになる", "变得……", "能力・习惯的变化"),
        ("～ようにする", "设法做到", "人为努力、自我约束"),
        ("～ようとする", "正要／试图", "意向形＋とする，常接突发或未实现"),
        ("～ようがない", "没法……", "ます形接续，表示无从下手"),
    ],
    renshuu=[
        ("・日本語が話せる（　）になった。→ よう（可能動詞の能力変化は「ようになる」）", True),
        ("・忘れない（　）メモしておく。→ ように（否定形＋目的）", True),
        ("・まるで夢の（　）だ。→ よう（比況）", True),
        ("・電車に乗ろう（　）したとき、ドアが閉まった。→ と（ようとする＝正要）", True),
        ("・「そうだ」と「ようだ」の違いは？→ そうだ＝直感印象「眼看要／显得」；ようだ＝観察に基づく推理「似乎」", True),
        ("・×「話せるために」→ ○「話せるように」（可能形を目的の接続に使う場合はように）", True),
    ],
)
