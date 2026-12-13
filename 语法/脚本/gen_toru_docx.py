# -*- coding: utf-8 -*-
"""取る（多义动词）语法笔记：概念图 PNG + docx 生成 + 图片嵌入。
standalone 脚本（自带 build，避免 import gen_grammar_two 重建旧 docx 冲掉已嵌图片）。"""
import datetime
import math
import os

from docx import Document
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml.ns import qn
from docx.shared import Inches, Pt, RGBColor
from PIL import Image, ImageDraw, ImageFont

BASE = r"C:\学习\日语\语法"

# ================= 概念图 PNG =================
S = 2  # 缩放倍率（680x300 坐标）
W, H = 680 * S, 300 * S
FONT_CN = "C:/Windows/Fonts/msyh.ttc"
FONT_JP = "C:/Windows/Fonts/meiryo.ttc"

img = Image.new("RGB", (W, H), "#FFFFFF")
d = ImageDraw.Draw(img)


def f(size, jp=False, bold=False):
    path = FONT_JP if jp else FONT_CN
    try:
        return ImageFont.truetype(path, int(size * S), index=1 if bold else 0)
    except Exception:
        return ImageFont.truetype(path, int(size * S))


def ltext(x, y, text, size=13, fill="#333", jp=False, bold=False):
    font = f(size, jp, bold)
    box = d.textbbox((0, 0), text, font=font)
    d.text((x * S - box[0], y * S - (box[3] - box[1]) / 2 - box[1]), text, font=font, fill=fill)


def ctext(x, y, text, size=13, fill="#333", jp=False, bold=False):
    font = f(size, jp, bold)
    box = d.textbbox((0, 0), text, font=font)
    tw, th = box[2] - box[0], box[3] - box[1]
    d.text((x * S - tw / 2 - box[0], y * S - th / 2 - box[1]), text, font=font, fill=fill)


def rrect(x, y, w, h, r, fill, outline, width=1):
    d.rounded_rectangle([x * S, y * S, (x + w) * S, (y + h) * S], radius=r * S,
                        fill=fill, outline=outline, width=max(width, 1) * S)


def line(pts, stroke="#888780", width=1.5):
    d.line([(x * S, y * S) for x, y in pts], fill=stroke, width=int(width * S))


def arrow(x1, y1, x2, y2, stroke="#888780", width=1.5):
    line([(x1, y1), (x2, y2)], stroke, width)
    ang = math.atan2(y2 - y1, x2 - x1)
    for da in (2.6, -2.6):
        d.line([(x2 * S, y2 * S),
                ((x2 + 8 * math.cos(ang + da)) * S, (y2 + 8 * math.sin(ang + da)) * S)],
               fill=stroke, width=int(width * S))


# 标题
ltext(40, 28, "「取る」多義のイメージ ＝「手もとに引き寄せる」", 15, "#042C53", jp=True, bold=True)
ltext(40, 54, "十六义全部由「拿到手 / 拉到手边」这一个意象引申而来", 12, "#5F5E5A")

# 中央核
rrect(250, 120, 180, 84, 12, "#E6F1FB", "#185FA5")
ctext(340, 145, "手もとに引き寄せる", 14, "#042C53", jp=True, bold=True)
ctext(340, 168, "＝拿到手・握る・手に入れる", 11, "#185FA5", jp=True)
ctext(340, 190, "多義の源", 12, "#042C53", jp=True, bold=True)

# 左列（具体动作側・teal）
rrect(35, 68, 180, 54, 10, "#E1F5EE", "#0F6E56")
ctext(125, 85, "① 執る・握る（执・握）", 12, "#04342C", bold=True)
ctext(125, 106, "筆を取る・ハンドルを取る", 11, "#0F6E56", jp=True)
rrect(35, 136, 180, 54, 10, "#E1F5EE", "#0F6E56")
ctext(125, 153, "② 処理する（办理・承担）", 12, "#04342C", bold=True)
ctext(125, 174, "事務を取る・責任を取る", 11, "#0F6E56", jp=True)
rrect(35, 204, 180, 54, 10, "#E1F5EE", "#0F6E56")
ctext(125, 221, "③ 取り除く（清除）", 12, "#04342C", bold=True)
ctext(125, 242, "雑草を取る", 11, "#0F6E56", jp=True)

# 右列（获得・记录・惯用側・coral）
rrect(465, 68, 180, 54, 10, "#FAECE7", "#993C1D")
ctext(555, 85, "④ 手に入れる（收・得・娶）", 12, "#4A1B0C", bold=True)
ctext(555, 106, "税金・新社員・嫁・雑誌を取る", 11, "#993C1D", jp=True)
rrect(465, 136, 180, 54, 10, "#FAECE7", "#993C1D")
ctext(555, 153, "⑤ 記録する（记・抄・摄）", 12, "#4A1B0C", bold=True)
ctext(555, 174, "ノートに取る・写真を撮る", 11, "#993C1D", jp=True)
rrect(465, 204, 180, 54, 10, "#FAECE7", "#993C1D")
ctext(555, 221, "⑥ 慣用（量・占・玩・解）", 12, "#4A1B0C", bold=True)
ctext(555, 242, "年を取る・すもう・脈・席・変に", 11, "#993C1D", jp=True)

# 中央→各群箭头
for (sx, sy, ex, ey, col) in [
    (250, 140, 215, 95, "#0F6E56"), (250, 162, 215, 163, "#0F6E56"), (250, 184, 215, 231, "#0F6E56"),
    (430, 140, 465, 95, "#993C1D"), (430, 162, 465, 163, "#993C1D"), (430, 184, 465, 231, "#993C1D"),
]:
    arrow(sx, sy, ex, ey, col, 1.6)

# 底部警示条（同音异字）
rrect(35, 268, 610, 27, 8, "#FFF6E5", "#B87A00")
ltext(53, 281, "同音異字（N2 最频出）：写真を「撮る」／意見を「採る」／魚を「捕る」——全部读「とる」", 11, "#8A5A00")

PNG = os.path.join(BASE, "图片", "取る_多义意象图.png")
img.save(PNG)
print("saved PNG:", PNG)

# ================= docx =================
EA = "微软雅黑"
JP = "Meiryo"

RED = RGBColor(0xC0, 0x39, 0x2B)
BLUE = RGBColor(0x2E, 0x5C, 0x8A)
GREEN = RGBColor(0x55, 0x6B, 0x55)
AMBER = RGBColor(0xB8, 0x7A, 0x00)
GREY = RGBColor(0x55, 0x55, 0x55)


def set_run_font(run, size=11, color=None, bold=False, jp=False):
    run.font.size = Pt(size)
    run.font.bold = bold
    font = JP if jp else EA
    run.font.name = font
    rPr = run._element.get_or_add_rPr()
    rPr.rFonts.set(qn("w:eastAsia"), font)
    rPr.rFonts.set(qn("w:ascii"), font)
    rPr.rFonts.set(qn("w:hAnsi"), font)
    if color is not None:
        run.font.color.rgb = color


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
para("取る（拿取·处理·获得——一词多义）", size=20, color=RED, bold=True)
para("N2 文法札记 · 薰 ｜ 标签：動詞／多義語・慣用搭配・同音異字／「取る」一詞十六义", size=10, color=GREY)
para("", size=6)

# 1 接続
para("1. 接続（怎么接）", size=14, color=BLUE, bold=True)
for t, jp in [
    ("・他動詞「～を取る」：対象名詞 ＋ を ＋ 取る（筆を取る・責任を取る）", True),
    ("・主体側の変化（自動詞的用法）：年を取る（上年纪）", True),
    ("・派生複合動詞：取り上げる・取り消す・取り組む・取り出す／手間取る", True),
    ("・慣用受身：「～に気を取られる」（注意力被夺走）", True),
    ("→ 难点不在接续，而在「名词 × 取る」的固定搭配 ＋ 同音异字（撮る・採る・捕る・獲る）。", False),
]:
    para(t, size=11, jp=jp)

# 2 意味
para("2. 意味（什么意思）", size=14, color=BLUE, bold=True)
for t, jp in [
    ("・【①手に握る】執・握・拿：筆を取る（执笔）／ハンドルを取る（握方向盘）", True),
    ("・【②処理する】办理・处理・承担：事務を取る（办公）／責任を取る（承担责任）", True),
    ("・【③取り除く】清除・除掉：雑草を取る（除草）", True),
    ("・【④手に入れる】收・得・录用・娶・订阅：税金を取る（收税）／新社員を取る（招收新职员）／嫁を取る（娶妻）／雑誌を取る（订杂志）", True),
    ("・【⑤記録する】记・抄・摄影：ノートに取る（记在笔记本上）／写真を取る（照相；现代惯写「撮る」）", True),
    ("・【⑥慣用搭配】量・数・占・费・理解・玩：脈を取る（诊脉）／数を取る（数数）／席を取る（占座位）／変に取る（认为奇怪）／すもうを取る（相扑）", True),
    ("・【主体の変化】年を取る（上年纪）＝ 自身随岁月积累", True),
    ("・核心义＝「手もとに引き寄せる」——十六义全部由「拿到手」这一个意象引申。", True),
]:
    para(t, size=11, jp=jp)

# 3 例文
para("3. 例文（N2 读解／听解语境）", size=14, color=BLUE, bold=True)
examples = [
    ("創作意欲が湧いて、久しぶりに筆を取った。", "涌起创作欲，久违地拿起了笔。"),
    ("免許を取ったばかりで、ハンドルを取るのもまだ緊張する。", "刚拿到驾照，握方向盘还很紧张。"),
    ("母に代わって、窓口で年金の事務を取った。", "替母亲在窗口办了养老金的手续。"),
    ("雑草を取らないと、せっかくの花が育たない。", "不除杂草，好不容易栽的花就长不好。"),
    ("給料からは、税金や社会保険料が取られる。", "工资里会被扣掉税金和社保费。"),
    ("うちの会社は今年、新卒を二十人取るそうだ。", "听说我们公司今年要招二十个应届生。"),
    ("講義の要点は、しっかりノートに取っておいた。", "把课上的要点好好记在了笔记本上。"),
    ("記念にみんなで写真を撮ろう。", "大家拍张照留念吧。〔现代惯用「撮る」〕"),
    ("祖父は年を取っても、毎朝の散歩を欠かさない。", "祖父上了年纪，也从不间断每天早上的散步。"),
    ("子どもの頃は、近所の友達とよくすもうを取った。", "小时候常和邻居的小伙伴玩相扑。"),
    ("彼は冗談のつもりだったろうが、私は変に取ってしまった。", "他大概是开玩笑，可我理解歪了。"),
    ("先に着いた人が、席を取っておいてくれた。", "先到的人帮忙把座位占好了。"),
    ("診察のとき、まず脈を取られた。", "就诊时先被诊了脉。"),
    ("携帯に気を取られていて、駅を乗り過ごしてしまった。", "光顾着看手机，坐过了站。"),
    ("責任を取って、部長が辞任することになった。", "部长将承担责任并辞职。"),
    ("この時期はなかなか休みが取れない。", "这个时期怎么也请不了假。"),
    ("お時間を取らせてしまって、申し訳ありません。", "占用了您的时间，非常抱歉。〔敬语高频〕"),
]
for jp_t, zh in examples:
    p = doc.add_paragraph()
    r = p.add_run("例："); set_run_font(r, 11, BLUE, True)
    r = p.add_run(jp_t); set_run_font(r, 11, None, False, True)
    p2 = doc.add_paragraph()
    r = p2.add_run("訳："); set_run_font(r, 11, GREEN, True)
    r = p2.add_run(zh); set_run_font(r, 11, GREEN)

# 4 法
para("4. 法（语法要点 · N2 考点）", size=14, color=BLUE, bold=True)
for t in [
    "多义主线＝「手もとに引き寄せる」（拿到手）：具体动作（握る・捕る・取り除く）→ 抽象化（処理する・手に入れる・記録する・理解する）。记意象，不死记十六义。",
    "同音異字（N2 汉字题最频出的「とる」家族）：撮る＝拍摄（写真・動画を撮る）；採る＝采集・录用・采纳（アンケート・意見・人材を採る）；捕る＝捕捉（魚・虫を捕る）；獲る＝猎获（鳥・獲物を獲る）；其余写「取る」。",
    "「写真を取る」词典也收，但现代日语惯用「写真を撮る／動画を撮る」——考试选「撮る」。",
    "年を取る＝上年纪：动作落在主体自身的「自动词式」搭配；书面语＝老いる（おいる）。",
    "「気を取られる」＝注意力被夺走：「～に気を取られて」N2 听解高频。对比：気になる（在意）／夢中になる（沉迷）。",
    "职场高频搭配：休みを取る（请假）／お時間を取らせます（占用时间，敬语）／手間取る（费工夫）／時間を取る（花时间）。",
    "取っておく＝预先留下・确保（食料を取っておく）；受身也高频（税金を取られる・席を取られる）。",
    "取る vs 得る（える）：得る 偏书面，侧重「得到许可・支持・结果」（許可を得る・支持を得る）；取る 日常，覆盖最广。",
    "派生复合动词（N2 词汇高频）：取り上げる（拿起・采纳・报道）／取り消す（取消）／取り組む（致力于）／取り出す（取出）／取り入れる（采纳・收进）。",
]:
    p = doc.add_paragraph(style="List Number")
    r = p.add_run(t); set_run_font(r, 11, AMBER)

# 5 辨析表
para("5. 近义・形近辨析（同音「とる」家族）", size=14, color=BLUE, bold=True)
table = doc.add_table(rows=1, cols=3)
table.style = "Light Grid Accent 1"
for c, txt in zip(table.rows[0].cells, ["詞", "意思", "侧重"]):
    r = c.paragraphs[0].add_run(txt); set_run_font(r, 11, None, True)
for a, b, c in [
    ("取る", "拿·处理·获得·记", "通用基本字，覆盖最广"),
    ("撮る", "拍摄", "写真・動画を撮る"),
    ("採る", "采集·录用·采纳", "アンケート・意見・人材を採る"),
    ("捕る", "捕捉", "魚・虫を捕る"),
    ("獲る", "猎获", "鳥・獲物を獲る"),
    ("得る（える）", "得到·获得", "书面；許可・支持・結果を得る"),
]:
    cells = table.add_row().cells
    r = cells[0].paragraphs[0].add_run(a); set_run_font(r, 11, None, False, True)
    r = cells[1].paragraphs[0].add_run(b); set_run_font(r, 11)
    r = cells[2].paragraphs[0].add_run(c); set_run_font(r, 11)

# 6 練習
para("6. 練習（自检）", size=14, color=BLUE, bold=True)
for t, jp in [
    ("・記念に写真を（　）りましょう。→ 撮", True),
    ("・学生のアンケートを（　）って、授業を改善した。→ 採", True),
    ("・子どもの頃、川で魚を（　）った。→ 捕", True),
    ("・運転中、スマホに気を（　）られて危ない。→ 取", True),
    ("・責任を（　）って、部長が辞任した。→ 取", True),
    ("・「取る」十六义的共同意象は？→「手もとに引き寄せる」（拿到手）", True),
]:
    para(t, size=11, jp=jp)

para("", size=6)
para("整理：naginavi · " + datetime.date.today().isoformat(), size=9, color=GREY)

OUT = os.path.join(BASE, "取る_拿取办理等多义_语法笔记.docx")
doc.save(OUT)
print("saved docx:", OUT)

# ================= 概念图嵌入（已嵌入则跳过） =================
doc = Document(OUT)
if doc.inline_shapes:
    print("already embedded, skip")
else:
    idx = next(i for i, p in enumerate(doc.paragraphs) if p.text.startswith("1. 接続"))
    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p.add_run().add_picture(PNG, width=Inches(5.8))
    doc.paragraphs[idx]._p.addprevious(p._p)
    doc.save(OUT)
    print("diagram embedded")
