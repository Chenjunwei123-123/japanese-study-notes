# -*- coding: utf-8 -*-
"""ばかり 句型大全 docx 生成，格式对齐 gen_grammar_two.py 的 build()。"""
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

    # 家族结构图（封面下方）
    pic = r"C:\学习\日语\语法\图片\ばかり_家族结构图.png"
    if os.path.exists(pic):
        from docx.shared import Inches
        from docx.enum.text import WD_ALIGN_PARAGRAPH
        p = doc.add_paragraph()
        p.alignment = WD_ALIGN_PARAGRAPH.CENTER
        p.add_run().add_picture(pic, width=Inches(6.2))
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

build(
    os.path.join(BASE, "ばかり_句型大全_语法笔记.docx"),
    "～ばかり（句型大全：净是／刚刚／正因为／仿佛）",
    "N2 文法札记 · 薰 ｜ 标签：副助詞・助動詞／限定・程度・原因・比况／「大约·光·净·刚刚·正因为·仿佛」",
    ketsuzoku=[
        ("・数量詞 ＋ ばかり：三日ばかり、十分ばかり（≈ぐらい，大约）", True),
        ("・名詞 ＋ ばかり（を）／動詞て形 ＋（い）る：ゲームばかりする、遊んでばかりいる", True),
        ("・動詞た形 ＋ ばかり：食べたばかり、着いたばかり（刚刚）", True),
        ("・名詞／普通形 ＋ ばかりでなく／ばかりか：日本語ばかりでなく（不仅）", True),
        ("・動詞た形 ＋ ばかりに：飲んだばかりに（正因为，消极）", True),
        ("・（変化動詞辞書形）＋ ばかりだ／ばかりで：悪くなるばかりだ（越来越）", True),
        ("・文末：普通形 ＋ とばかりに：来いとばかりに（仿佛在说）", True),
        ("・動詞ない形 ＋ んばかり（する→せんばかり）：泣かんばかり（几乎要，书面）", True),
        ("→ 词源：ばかり ← はかる（図る・測る・量る），古语「谋划、测量、估量」→ 所有用法都从「划定范围 / 程度」引申。", False),
    ],
    imi=[
        ("・数量詞＋ばかり：大概、大约、大致、左右（≈ぐらい，稍带「量不多」的轻视感）。", True),
        ("・名＋ばかり（を）／てばかり（いる）：光～、净～、一直～（含不满・责备）。", True),
        ("・たばかり：刚刚～（心理上的「刚发生」，与客观时间无关）。", True),
        ("・ばかりでなく／ばかりか～も／まで：不仅～、不只～。", True),
        ("・ばかりに：就因为～（消极结果：后悔・遗憾・责备）。", True),
        ("・（变化动词）ばかりだ／ばかりで：越来越～（朝一个方向不断发展）。", True),
        ("・とばかりに：仿佛在说～似的（把态度・表情・动作当作语言）。", True),
        ("・んばかり：几乎要～、差点就要～（书面语，快要溢出来的样子）。", True),
    ],
    examples=[
        ("三日ばかり実家に帰っていた。", "回老家待了大约三天。"),
        ("弟はいつもゲームばかりしている。", "弟弟整天光打游戏。"),
        ("彼女は授業中、笑ってばかりいた。", "她上课的时候一直笑个不停。"),
        ("授業が終わったばかりだ。", "刚下课。"),
        ("彼は日本語ばかりでなく、中国語も話せる。", "他不仅会日语，还会中文。"),
        ("安い酒を飲んだばかりに、頭が痛い。", "就因为喝了便宜的酒，头现在很疼。"),
        ("祖母の病気は悪くなるばかりだ。", "奶奶的病越来越重了。"),
        ("「早く来い」とばかりに、彼は手で合図をした。", "他打手势，仿佛在说「快点过来」。"),
        ("彼女は泣かんばかりの顔で謝った。", "她带着几乎要哭出来的表情道歉。"),
    ],
    points=[
        "词源记忆：ばかり＝はかる（测量）→「划个范围」。数量＋ばかり＝范围约略；名词＋ばかり＝只圈这一类；たばかり＝时间刚被划进范围。",
        "ばかり vs だけ：だけ＝客观限定（只有这些，无感情）；ばかり＝主观评价「多得过分／净是」，含不满・责备。",
        "たばかり vs たところ：たばかり是心理时间——自己觉得刚发生，隔很久也能用（先月結婚したばかりなのに）；たところ是客观上刚做完并引出下文结果。",
        "ばかりに vs だけに：ばかりに＝正因为（后件消极：后悔・遗憾・责备，不能接好事）；だけに＝正因为（后件理所当然／更甚，可积极）。",
        "（変化動詞）ばかりだ：只接变化动词（なる・増える・悪くなる），且多为负面单方向发展；近义「～一方だ」（单方向，中性书面）。",
        "ばかりでなく vs ばかりか：ばかりでなく中性常用；ばかりか语气更强，常与まで／さえ呼应。どころか＝「哪里是～根本不」，强烈否定后递进，别混。",
        "とばかりに：前面是引语（～というように），把眼神・表情・动作当作言语；后接动作，书面语。",
        "んばかり＝ないばかりに／の：泣かんばかりの顔、溢れんばかりの涙。する→せんばかり（× しんばかり）。书面夸张，N2 常考接续。",
    ],
    rows=[
        ("～ばかり（数量）", "大约・左右", "≈ぐらい，略带量少语感"),
        ("～てばかりいる", "光・净・一直", "主观不满・责备"),
        ("～だけ", "只有・仅仅", "客观限定，无感情色彩"),
        ("～たばかり", "刚刚", "心理时间，隔很久也能用"),
        ("～たところ", "刚…就（发现）", "客观先后，引出结果"),
        ("～ばかりに", "正因为", "后件消极：后悔・责备"),
        ("～だけに", "正因为", "后件理所当然，可积极"),
        ("～どころか", "哪里是…根本不", "强烈否定后递进"),
        ("～一方だ", "越来越", "单方向变化，中性书面"),
        ("～とばかりに", "仿佛在说…似的", "态度当言语，书面"),
        ("～んばかりに／の", "几乎要…", "书面夸张，する→せん"),
    ],
    renshuu=[
        ("・弟はいつもゲーム（　）している。→ ばかり", True),
        ("・授業が終わっ（　）だのに、もう忘れてしまった。→ たばかり", True),
        ("・安い酒を飲んだ（　）、頭が痛い。→ ばかりに", True),
        ("・祖母の病気は悪くなる（　）だ。→ ばかり", True),
        ("・「する」接 んばかり 的正确形？→ せんばかり（× しんばかり）", True),
        ("・「泣かんばかりの顔」是什么意思？→ 几乎要哭出来的表情", True),
    ],
)
