# -*- coding: utf-8 -*-
import os as _os; __file__ = _os.path.join(_os.path.dirname(_os.path.dirname(_os.path.abspath(__file__))), _os.path.basename(__file__))  # relocated: outputs go to parent dir
# 语法点笔记生成器：ところ（形式名词）Markdown + DOCX + PIL 功能图
import os
from docx import Document
from docx.shared import Pt, RGBColor, Inches
from docx.oxml.ns import qn

HERE = os.path.dirname(os.path.abspath(__file__))
MD_DIR = os.path.join(HERE, "笔记源稿"); os.makedirs(MD_DIR, exist_ok=True)
PNG_DIR = os.path.join(HERE, "图片"); os.makedirs(PNG_DIR, exist_ok=True)
DATE = "2026-11-06"

EA = "微软雅黑"; JP = "Meiryo"
RED    = RGBColor(0xC0, 0x39, 0x2B)
BLUE   = RGBColor(0x2E, 0x5C, 0x8A)
GREEN  = RGBColor(0x55, 0x6B, 0x55)
AMBER  = RGBColor(0xB8, 0x7A, 0x00)
GREY   = RGBColor(0x55, 0x55, 0x55)
PURPLE = RGBColor(0x6A, 0x3D, 0x9A)

FIG = "ところ_时间轴三态图.png"
FIG_PATH = os.path.join(PNG_DIR, FIG)

N = {
 "file": "ところ_形式名词_语法笔记",
 "title": "ところ（形式名词「ところ」／把动作定格成时间点）",
 "tag": "形式名詞／場面・時間点／「正要・正在・刚～」",
 "hook": (
   "ところ 是一个「快照键」：动作是一条流动的时间线，ところ 负责把它**定格在某个瞬间**——"
   "按快门的时机不同，就有三种基本态：する＋ところ（正要按下去）、している＋ところ（正进行中）、"
   "した＋ところ（刚拍完）。后面的句型（ところに／ところだった／たところ…）全都是在这条时间轴上"
   "选某个点再叠加语气。记不住句型时先记住：**ところ＝给动作拍快照，定格在哪个瞬间**。"
 ),
 "connect": [
    ("動詞辞書形 ＋ ところ", "行くところ（正要去）"),
    ("動詞て形 ＋ いる ＋ ところ", "行っているところ（正在去）"),
    ("動詞た形 ＋ ところ", "行ったところ（刚去/一去就）"),
    ("名詞 ＋ の ＋ ところ", "お休みのところ（休息的时候）"),
    ("い形容詞・な形容詞 ＋ ところ", "忙しいところ／静かなところ"),
 ],
 "connect_note": "⚠️ 实义「场所」也在用：いいところ（好地方）、私の知っているところでは（据我所知）。形式名词用法是从「场所」虚化来的。",
 "imi": [
    "**实义「场所」**：彼は今どこにいるところか分からない。/ いいところに住んでいる。",
    "**形式名词＝时间点・场面**：把动作定格成「正要／正在／刚」的快照。",
    "**引申＝方面・部分**：いいところを取る（取其精华）、この文章のいいところ（这篇文章的优点）。",
 ],
 "rei": [
    ("これから出かけるところです。", "我正要出门。", "正要"),
    ("今ご飯を食べているところです。", "现在正在吃饭。", "正在"),
    ("たった今、彼が帰ってきたところです。", "他刚刚回来。", "刚完成"),
    ("風呂に入っているところに、電話がかかってきた。", "正在洗澡时，偏偏来了电话。", "被打断"),
    ("危ない！もう少しで車に轢かれるところだったよ。", "危险！差一点就被车撞了。", "险些"),
    ("医者に診てもらったところ、すぐ治った。", "找医生一看（一治），马上就好了。", "一…就"),
    ("お忙しいところをわざわざありがとうございます。", "百忙之中劳您大驾，非常感谢。", "寒暄"),
 ],
 "keishiki": [
    ("～ところだ（する）", "正要～", "これから行くところだ＝还没出发"),
    ("～ところだ（ている）", "正在～", "今話しているところだ＝话说一半"),
    ("～ところだ（した）", "刚～完", "今帰ってきたところだ＝刚到家"),
    ("～ところに／ところへ", "正…的时候（偏偏赶巧）", "出かけようとしたところに、客が来た"),
    ("～ところだった", "差一点就…（险些）", "忘れるところだった（差点忘了）"),
    ("～たところ", "一…就…（结果发现）", "聞いたところ、本当だった（一问果然）"),
    ("～ところを", "正当…之际（寒暄/被打断）", "お忙しいところをすみません"),
    ("～ところが", "然而（意外转折连词）", "呼んでみたところが、誰も出なかった"),
 ],
 "ho": [
    "**三态选型题**：N2 最爱考「する／している／した＋ところ」的区分——动词形态就是时间轴位置，先看动作完成没有。",
    "**たところ vs たばかり**：たところ＝刚…的瞬间（客观时间点，前后动作紧接着）；たばかり＝刚做完不久（主观新鲜感，一周后也能说たばかり）。ところ 是“快照”，ばかり 是“量少新”。",
    "**ところに／へ 的意外性**：不同于普通 とき，「風呂に入っているところに電話」＝偏偏赶巧撞上，句子后半常是意外・麻烦事。",
    "**ところだった＝险些**：前面常搭 もう少しで／危なくて，事情没发生（「言うところだった」＝差点说漏嘴）。",
    "**たところ＝结果**：做完某动作后发现的结果，书面语，后句多是意外发现（「調べたところ、間違いが見つかった」）。⇔ たら 假定色彩更浓。",
    "**ところが 是连词**：单独接在句首表“然而”，意外转折比 しかし 强；别和 たところ（接续助词）搞混。",
    "**ところを 两大用法**：①寒暄（お忙しいところを…）②「逃げようとしたところを捕まった」（正要逃跑时被抓住，N1 边缘考点）。",
 ],
 "koto_vs_no": [],
 "ben": [
    ("ところ", "时间点・场面的快照", "定格瞬间：する／している／した 三态"),
    ("ばかり", "做完不久（主观）", "量少新鲜感：1 周前的事也能说 たばかり"),
    ("とき", "普通的时间", "不带意外性；ところに／へ 才有“偏偏”"),
 ],
 "ben_note": "记忆法：ところ＝给动作拍快照；ばかり＝贴个“崭新”标签；とき＝只是普通时间。要“偏偏赶巧”就找ところに。",
 "ren": [
    "ちょうどお風呂に入る＿＿＿に、電話がかかってきた。→ ところ（正要洗澡时偏偏来电话）",
    "危ない！落ちる＿＿＿だった。→ ところ（险些掉下去）",
    "先生に相談した＿＿＿、すぐ解決策を教えてくれた。→ ところ（一商量，就…）",
    "たった今、戻ってきた＿＿＿だ。→ ところ（刚回来）",
    "お忙しい＿＿＿をお邪魔してすみません。→ ところ（寒暄固定）",
    "日本に来た＿＿＿の頃は、言葉も分からなくて大変だった。→ ばかり（刚来不久，主观新鲜感）",
 ],
}

# ---------------- Markdown ----------------
def render_md(n):
    L = []
    L.append(f"# {n['title']}")
    L.append("")
    L.append("> N2 文法札记 · 薰")
    L.append(f"> 标签：{n['tag']}")
    L.append("")
    L.append("---")
    L.append("")
    L.append("## 0. 一句话抓住 ところ")
    L.append("")
    L.append(n["hook"])
    L.append("")
    L.append(f"![ところ 时间轴三态图](../图片/{FIG})")
    L.append("")
    L.append("---")
    L.append("")
    L.append("## 1. 接続（怎么接）")
    L.append("")
    L.append("| 形态 | 示例 |")
    L.append("|------|------|")
    for a, b in n["connect"]:
        L.append(f"| {a} | {b} |")
    L.append("")
    L.append(n["connect_note"])
    L.append("")
    L.append("---")
    L.append("")
    L.append("## 2. 意味（ところ 本身是什么意思）")
    L.append("")
    for s in n["imi"]:
        L.append(f"- {s}")
    L.append("")
    L.append("---")
    L.append("")
    L.append("## 3. 例文（N2 读解／听解语境）")
    L.append("")
    for i, (jp, zh, tp) in enumerate(n["rei"], 1):
        L.append(f"**例{i}（{tp}）：**")
        L.append(jp)
        L.append(f"（{zh}）")
        L.append("")
    L.append("---")
    L.append("")
    L.append("## 4. 法（语法要点 · N2 考点）")
    L.append("")
    L.append("### 4.1 必考句型清单")
    L.append("")
    L.append("| 句型 | 意思 | 考点提示 |")
    L.append("|------|------|----------|")
    for a, b, c in n["keishiki"]:
        L.append(f"| {a} | {b} | {c} |")
    L.append("")
    L.append("### 4.2 高频易错点")
    L.append("")
    for i, s in enumerate(n["ho"], 1):
        L.append(f"{i}. {s}")
    L.append("")
    L.append("---")
    L.append("")
    L.append("## 5. 近义・形近辨析（一图清）")
    L.append("")
    L.append("| 词 | 侧重 | 与 ところ 的区别 |")
    L.append("|----|------|----------------|")
    for a, b, c in n["ben"]:
        L.append(f"| {a} | {b} | {c} |")
    L.append("")
    L.append(n["ben_note"])
    L.append("")
    L.append("---")
    L.append("")
    L.append("## 6. 練習（自检）")
    L.append("")
    for s in n["ren"]:
        L.append(f"- {s}")
    L.append("")
    L.append("---")
    L.append("")
    L.append(f"_整理：naginavi · {DATE}_")
    return "\n".join(L)

# ---------------- DOCX ----------------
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

def add_para(doc, text="", size=11, color=None, bold=False, jp=False):
    p = doc.add_paragraph()
    if text:
        r = p.add_run(text)
        set_run_font(r, size, color, bold, jp)
    return p

def render_docx(n):
    doc = Document()
    st = doc.styles["Normal"]
    st.font.name = EA
    st.font.size = Pt(11)
    st.element.rPr.rFonts.set(qn("w:eastAsia"), EA)

    p = doc.add_paragraph()
    r = p.add_run(n["title"]); set_run_font(r, 18, RED, True, jp=True)
    add_para(doc, "N2 文法札记 · 薰", size=10, color=GREY)
    add_para(doc, f"标签：{n['tag']}", size=10, color=GREY)
    add_para(doc, "", size=6)

    add_para(doc, "0. 一句话抓住 ところ", size=13, color=PURPLE, bold=True)
    add_para(doc, n["hook"], size=11, color=GREY)
    if os.path.exists(FIG_PATH):
        doc.add_picture(FIG_PATH, width=Inches(6.3))
        doc.paragraphs[-1].alignment = 1
    add_para(doc, "", size=4)

    add_para(doc, "1. 接続（怎么接）", size=13, color=BLUE, bold=True)
    tbl = doc.add_table(rows=1, cols=2); tbl.style = "Light Grid Accent 1"
    hc = tbl.rows[0].cells
    for i, t in enumerate(["形态", "示例"]):
        set_run_font(hc[i].paragraphs[0].add_run(t), 11, BLUE, True)
    for a, b in n["connect"]:
        row = tbl.add_row().cells
        set_run_font(row[0].paragraphs[0].add_run(a), 11, None, False, True)
        set_run_font(row[1].paragraphs[0].add_run(b), 11, None)
    add_para(doc, n["connect_note"], size=10, color=AMBER)
    add_para(doc, "", size=4)

    add_para(doc, "2. 意味（ところ 本身是什么意思）", size=13, color=BLUE, bold=True)
    for s in n["imi"]:
        p = doc.add_paragraph(style="List Bullet")
        set_run_font(p.add_run(s), 11, None)
    add_para(doc, "", size=4)

    add_para(doc, "3. 例文（N2 读解／听解语境）", size=13, color=BLUE, bold=True)
    for i, (jp, zh, tp) in enumerate(n["rei"], 1):
        p = doc.add_paragraph()
        r = p.add_run(f"例{i}（{tp}）："); set_run_font(r, 11, BLUE, True)
        r = p.add_run(jp); set_run_font(r, 11, None, False, True)
        p = doc.add_paragraph()
        r = p.add_run("訳："); set_run_font(r, 11, GREEN, True)
        r = p.add_run(zh); set_run_font(r, 11, GREEN)
    add_para(doc, "", size=4)

    add_para(doc, "4. 法（语法要点 · N2 考点）", size=13, color=BLUE, bold=True)
    add_para(doc, "4.1 必考句型清单", size=11, color=PURPLE, bold=True)
    tbl = doc.add_table(rows=1, cols=3); tbl.style = "Light Grid Accent 1"
    hc = tbl.rows[0].cells
    for i, t in enumerate(["句型", "意思", "考点提示"]):
        set_run_font(hc[i].paragraphs[0].add_run(t), 11, BLUE, True)
    for a, b, c in n["keishiki"]:
        row = tbl.add_row().cells
        set_run_font(row[0].paragraphs[0].add_run(a), 11, None, False, True)
        set_run_font(row[1].paragraphs[0].add_run(b), 11, None)
        set_run_font(row[2].paragraphs[0].add_run(c), 11, None)
    add_para(doc, "", size=4)
    add_para(doc, "4.2 高频易错点", size=11, color=PURPLE, bold=True)
    for s in n["ho"]:
        p = doc.add_paragraph(style="List Number")
        set_run_font(p.add_run(s), 11, AMBER)
    add_para(doc, "", size=4)

    add_para(doc, "5. 近义・形近辨析（一图清）", size=13, color=BLUE, bold=True)
    tbl = doc.add_table(rows=1, cols=3); tbl.style = "Light Grid Accent 1"
    hc = tbl.rows[0].cells
    for i, t in enumerate(["词", "侧重", "与 ところ 的区别"]):
        set_run_font(hc[i].paragraphs[0].add_run(t), 11, BLUE, True)
    for a, b, c in n["ben"]:
        row = tbl.add_row().cells
        set_run_font(row[0].paragraphs[0].add_run(a), 11, None, False, True)
        set_run_font(row[1].paragraphs[0].add_run(b), 11, None)
        set_run_font(row[2].paragraphs[0].add_run(c), 11, None)
    add_para(doc, n["ben_note"], size=10, color=GREY)
    add_para(doc, "", size=4)

    add_para(doc, "6. 練習（自检）", size=13, color=BLUE, bold=True)
    for s in n["ren"]:
        p = doc.add_paragraph(style="List Bullet")
        set_run_font(p.add_run(s), 11, None, False, True)
    add_para(doc, "", size=6)
    add_para(doc, f"整理：naginavi · {DATE}", size=9, color=GREY)
    return doc

# ---------------- PIL 时间轴三态图 ----------------
def draw_figure():
    from PIL import Image, ImageDraw, ImageFont
    W, H = 1500, 950
    img = Image.new("RGB", (W, H), "#FFFFFF")
    d = ImageDraw.Draw(img)
    F = lambda p, s: ImageFont.truetype(p, s)
    MSYH  = r"C:\Windows\Fonts\msyh.ttc"
    MSYHB = r"C:\Windows\Fonts\msyhbd.ttc"
    MEI   = r"C:\Windows\Fonts\meiryo.ttc"
    MEIB  = r"C:\Windows\Fonts\meiryob.ttc"

    def center(x, y, s, font, color):
        bb = d.textbbox((0, 0), s, font=font)
        d.text((x - (bb[2]-bb[0])//2, y), s, font=font, fill=color)

    center(W//2, 30, "「ところ」＝ 给动作拍快照，定格在哪个瞬间", F(MSYHB, 36), "#26215C")
    center(W//2, 82, "动词形态就是快门时机：する＝正要｜している＝正在｜した＝刚拍完", F(MSYH, 22), "#534AB7")

    def card(x0, y0, x1, y1, title, feel, jp, zh, tone):
        d.rounded_rectangle([x0, y0, x1, y1], radius=14, fill="#FFFFFF", outline=tone, width=2)
        d.text((x0+20, y0+12), title, font=F(MEIB, 28), fill="#26215C")
        tw = d.textlength(title, font=F(MEIB, 28))
        d.text((x0+20+tw+14, y0+20), feel, font=F(MSYH, 20), fill=tone)
        d.text((x0+20, y0+56), jp, font=F(MEI, 21), fill="#333333")
        d.text((x0+20, y0+92), zh, font=F(MSYH, 20), fill="#555555")

    PUR = "#534AB7"; GRN = "#0F6E56"; COR = "#D85A30"
    card(60, 130, 460, 300, "するところだ", "正要～", "これから出かけるところです。", "我正要出门。", PUR)
    card(540, 130, 940, 300, "しているところだ", "正在～", "今ご飯を食べているところです。", "现在正在吃饭。", GRN)
    card(1020, 130, 1420, 300, "したところだ", "刚～完", "たった今帰ってきたところです。", "他刚刚回来。", COR)

    d.line([60, 360, 1400, 360], fill="#888780", width=3)
    d.polygon([(1414, 360), (1392, 350), (1392, 370)], fill="#888780")
    for cx, col, lab in [(260, PUR, "快门1：还没发生"), (740, GRN, "快门2：进行中"), (1220, COR, "快门3：刚发生")]:
        d.ellipse([cx-10, 350, cx+10, 370], fill=col)
        center(cx, 380, lab, F(MSYH, 20), "#5F5E5A")

    def small(x0, y0, x1, y1, title, feel, jp1, jp2, zh, tone):
        d.rounded_rectangle([x0, y0, x1, y1], radius=12, fill="#F6F5FD", outline=tone, width=2)
        d.text((x0+16, y0+10), title, font=F(MEIB, 24), fill="#26215C")
        d.text((x0+16, y0+44), feel, font=F(MSYH, 19), fill=tone)
        d.text((x0+16, y0+74), jp1, font=F(MEI, 19), fill="#333333")
        d.text((x0+16, y0+100), jp2, font=F(MEI, 19), fill="#333333")
        d.text((x0+16, y0+132), zh, font=F(MSYH, 18), fill="#555555")

    small(60, 440, 400, 620, "ところに／へ", "正…时（偏偏赶巧）",
          "風呂に入っているところに", "電話がかかってきた。", "洗澡时偏偏来了电话。", PUR)
    small(430, 440, 770, 620, "ところだった", "差一点就…（险些）",
          "もう少しで車に轢かれる", "ところだった。", "差一点被车撞了。", "#A32D2D")
    small(800, 440, 1140, 620, "たところ", "一…就…（结果发现）",
          "診てもらったところ、", "すぐ治った。", "一治，马上就好了。", COR)
    small(1170, 440, 1460, 620, "ところを", "正当…之际（寒暄）",
          "お忙しいところを", "すみません。", "百忙打扰，抱歉。", GRN)

    d.rounded_rectangle([60, 650, 1460, 840], radius=18, fill="#E6F1FB", outline="#185FA5", width=2)
    d.text((84, 668), "N2 考试怎么选？三组判别式", font=F(MSYHB, 25), fill="#0C447C")
    rows = [
        ("① たところ vs たばかり", "刚…的瞬间（客观快照） vs 做完不久（主观新鲜感，一周后也能说）"),
        ("② ところに vs とき", "ところに 带“意外・偏偏”（后半常是麻烦事） vs とき 只是普通时间"),
        ("③ たところ vs たら vs ところが", "たところ＝做完发现结果（书面）｜たら＝假定｜ところが＝连词“然而”"),
    ]
    yy = 708
    for a, b in rows:
        d.text((84, yy), a, font=F(MSYH, 21), fill="#0C447C")
        d.text((470, yy), b, font=F(MSYH, 21), fill="#333333")
        yy += 30
    center(W//2, 858, "记忆钩子：ところ＝快照键，ばかり＝“崭新”标签，とき＝普通时间", F(MSYH, 22), "#A32D2D")
    img.save(FIG_PATH)
    print("PNG saved:", FIG_PATH)

# ---------------- 输出 ----------------
draw_figure()

md_path = os.path.join(MD_DIR, N["file"] + ".md")
with open(md_path, "w", encoding="utf-8") as f:
    f.write(render_md(N))
print("MD saved:", md_path)

docx_path = os.path.join(HERE, N["file"] + ".docx")
tmp_path = docx_path + ".tmp"
render_docx(N).save(tmp_path)
try:
    os.replace(tmp_path, docx_path)
    print("DOCX saved:", docx_path)
except PermissionError:
    alt_path = os.path.join(HERE, N["file"] + "_新.docx")
    os.replace(tmp_path, alt_path)
    print("DOCX target locked, saved as:", alt_path)
print("ALL DONE")
