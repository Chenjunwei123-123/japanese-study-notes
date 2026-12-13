# -*- coding: utf-8 -*-
"""出る・出かける・出す 近义辨析笔记 docx 生成（复用 gen_grammar_two.py 的 build 格式）。"""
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

# ---------- 出る・出かける・出す ----------
build(
    os.path.join(BASE, "出る・出かける・出す_离开外出与拿出_语法笔记.docx"),
    "出る・出かける・出す（出来／出去／拿出来）",
    "N2 文法札记 · 薰 ｜ 标签：動詞／自他動詞・移動・使い分け／「出来、出去、拿出」",
    ketsuzoku=[
        ("・出る（でる）＝二類動詞：出ない・出ます・出る・出れば・出ろ・出られる・出よう", True),
        ("・出かける（でかける）＝二類動詞：出かけない・出かけます・出かける・出かければ・出かけよう", True),
        ("・出す（だす）＝五類動詞：出さない・出します・出す・出せば・出せ・出される・出そう", True),
        ("・助詞：出る＝「～が/は＋場所・機関 を/に 出る」；出かける＝「～は＋目的地 に/へ 出かける」；出す＝「～を 出す」", False),
    ],
    imi=[
        ("・出る＝自動詞：①空間から外へ出る・離れる（家を出る／電車が出る）②参加・出席（会議に出る）③現れる（音が出る／汗が出る）④卒業・掲載（大学を出る／雑誌に出る）", True),
        ("・出かける＝「外出・出门」專用：家（会社）を離れて用事・買物・約束などで出て行く。目的地ははっきりしなくてもいい。→ 中文「出门、外出」", True),
        ("・出す＝他動詞：①内から外へ取り出す・送り出す（ごみを出す／手紙を出す）②発する（声を出す）③提出する（レポートを出す）④突然始める（泣き出す）", True),
    ],
    examples=[
        ("朝 7 時に家を出て、会社に向かった。", "早上七点离开家，往公司去了。"),
        ("明日は朝から買い物に出かけなければならない。", "明天一大早就得出门买东西。"),
        ("ごみを出すのを忘れてしまった。", "忘了把垃圾拿出去扔了。"),
        ("会議に出る前に、資料をコピーしておこう。", "参加会议之前，先把资料复印好吧。"),
        ("今から友達と出かけるので、あとでまた連絡します。", "我现在要和朋友出门，稍后再联系你。"),
        ("彼は大学を出た後、銀行に就職した。", "他大学毕业后，进了银行工作。"),
        ("声を出して読んでください。", "请出声朗读。"),
        ("空が急に暗くなり、雨が降り出した。", "天忽然暗了下来，下起雨来了。"),
    ],
    points=[
        "自他動詞のペア：出る（自動）↔ 出す（他動）。自動詞は主語が自分で出る「汗が出る」；他動詞は目的語を外へ出す「声を出す」。N2 最頻出の対比。",
        "出かける vs 出る：「家を出る」は単なる「家を離れる」（永久的にも使える）；「出かける」は「用事で一時的に出る・すぐ戻る」のニュアンス。",
        "「参加」の義の 出る：会議に出る／試験に出る＝出席・参加。ここは 出かける に置き換えられない（出かける は方向だけ）。選択問題の定番ひっかけ。",
        "出かける vs 行く：行く は「移動」だけ；出かける ＝ 出発地を離れる ＋ 外出の目的。「東京へ出かける」は「出かけて行く」の語感。",
        "複合動詞 ～出す：突然〜し始める（泣き出す・降り出す・走り出す）。～始める（普通の開始）との対比が N2 定番。詳しくは《複合動詞词尾》ノート参照。",
        "出す の高频搭配：手紙／荷物を出す（寄）・レポートを出す（交）・店を出す（开店）・質問を出す（提出）。他動詞なので「を」が必要。",
    ],
    rows=[
        ("出る", "出来、离开；参加、出现", "自动词，主语自己出来／离开／参加"),
        ("出す", "拿出、寄出；发出；提交", "他动词，把宾语从内向外移"),
        ("出かける", "外出、出门", "专指离开家去办事，暂时性"),
        ("行く", "去", "只表移动方向，无「离开出发地」义"),
        ("～出す（複合）", "突然开始～", "表突发性开始，对比 ～始める"),
    ],
    renshuu=[
        ("・明日は朝から（　）ので、早く起きなければ。→ 出かける", True),
        ("・会議に（　）前に、資料をコピーしておこう。→ 出る（「参加」は 出る のみ）", True),
        ("・ごみは毎週火曜日に（　）。→ 出す", True),
        ("・彼は急に泣き（　）。→ 出した（突然開始 → 複合動詞 ～出す）", True),
        ("・「家を出る」と「出かける」の違いは？→ 家を出る＝家を離れる（長期的にも）；出かける＝用事で出る・すぐ戻る", True),
    ],
)
