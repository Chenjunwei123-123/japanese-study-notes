# -*- coding: utf-8 -*-
# 语法点笔记生成器：敬語（尊敬語・謙譲語・丁寧語）Markdown + DOCX + PIL 体系图
import os
from docx import Document
from docx.shared import Pt, RGBColor, Inches
from docx.oxml.ns import qn

HERE = os.path.dirname(os.path.abspath(__file__))
ROOT = os.path.dirname(HERE)
MD_DIR = os.path.join(ROOT, "笔记源稿"); os.makedirs(MD_DIR, exist_ok=True)
PNG_DIR = os.path.join(ROOT, "图片"); os.makedirs(PNG_DIR, exist_ok=True)
DATE = "2026-11-09"

EA = "微软雅黑"; JP = "Meiryo"
RED    = RGBColor(0xC0, 0x39, 0x2B)
BLUE   = RGBColor(0x2E, 0x5C, 0x8A)
GREEN  = RGBColor(0x55, 0x6B, 0x55)
AMBER  = RGBColor(0xB8, 0x7A, 0x00)
GREY   = RGBColor(0x55, 0x55, 0x55)
PURPLE = RGBColor(0x6A, 0x3D, 0x9A)

FIG = "敬語_体系三分图.png"
FIG_PATH = os.path.join(PNG_DIR, FIG)

N = {
 "file": "敬語_三类体系_语法笔记",
 "title": "敬語（尊敬語・謙譲語・丁寧語／抬高对方・压低自己・说客套）",
 "tag": "敬語体系／N2 必背对照表・れる四义・授受方向／「谁的动作给谁看」",
 "hook": (
   "敬語不是一堆零散单词，是一台「立场机器」：开口前先问一句——**这个动作是谁做的、做给谁看？**"
   "对方的动作 → 抬他（尊敬語）；自己的动作 → 压我（謙譲語）；不管谁做、只为场面客气 → 丁寧語（です・ます）。"
   "判断题九成考这一问。再背熟一张「普通動詞 ↔ 尊敬 ↔ 謙譲」对照表（本篇第 2 节），"
   "加上 れる 四义、いただく/くださる 方向、二重敬語三个陷阱，N2 敬语题基本通杀。"
 ),
 "taikei": [
    ("尊敬語", "お／ご～になる", "動詞ます形＋になる", "お書きになる・ご出席になる"),
    ("尊敬語", "～れる／～られる", "与受身形同形（⚠四义，见考点2）", "先生は起きられる・行かれる"),
    ("尊敬語", "～ていらっしゃる", "て形＋いらっしゃる", "待っていらっしゃる"),
    ("尊敬語", "お／ご～ください", "動詞ます形＋ください", "お入りください・ご検討ください"),
    ("謙譲語", "お／ご～する", "動詞ます形＋する", "お持ちする・ご連絡する"),
    ("謙譲語", "お／ご～いただく", "動詞ます形＋いただく", "お読みいただく"),
    ("謙譲語", "～ていただく／～てくださる", "て形＋授受动词敬语", "手伝っていただく／書いてくださる"),
    ("丁寧語", "です・ます", "——", "行きます・学生です"),
    ("丁寧語", "ございます／でございます", "あります・です的郑重版", "担当でございます"),
 ],
 "imi": [
    "**尊敬語＝抬高对方**：给「他做的动作」镀金。手段①套句型（お／ご～になる）、②直接换专用动词（行く→いらっしゃる）。",
    "**謙譲語＝压低自己**：给「我做的动作」降档，对方就显得高了。手段①お／ご～する、②换专用动词（行く→参る・伺う）。",
    "**丁寧語＝对场面客气**：不抬高也不压低，只是让语言整体文雅（です・ます・ございます）。对谁都用，最基础的一层。",
    "**必背动词对照表（N2 直接考原形变换）**：見下表——普通形、尊敬語、謙譲語 三列成对记，考试只考「这一格填什么」。",
 ],
 "taio": [
    ("行く・来る・いる", "いらっしゃる・おいでになる", "参る・おる"),
    ("する", "なさる", "いたす"),
    ("言う", "おっしゃる", "申し上げる・申す"),
    ("見る", "ご覧になる", "拝見する"),
    ("食べる・飲む", "召し上がる", "いただく・頂戴する"),
    ("会う", "お会いになる", "お目にかかる"),
    ("知っている", "ご存じだ", "存じる・存じております"),
    ("聞く・訪ねる", "——", "伺う・承る"),
    ("あげる", "——", "差し上げる"),
    ("くれる", "下さる", "——"),
    ("もらう", "——", "いただく"),
 ],
 "rei": [
    ("社長はもう帰宅なさいました。", "总经理已经回家了。", "尊敬・お～になる"),
    ("田中先生は毎朝六時に起きられます。", "田中老师每天六点起床。", "尊敬・られる"),
    ("先生は先ほどお戻りになりました。", "老师刚回来。", "尊敬・お～になる"),
    ("お荷物は私がお持ちします。", "行李由我来拿。", "謙譲・お～する"),
    ("ただいま、部長に確認してまいります。", "我现在去和部长确认一下。", "謙譲・まいる"),
    ("先日の件につきまして、ご報告申し上げます。", "关于前几天的事，谨此汇报。", "謙譲・申し上げる"),
    ("昨日、先生の論文を拝見しました。", "昨天拜读了老师的论文。", "謙譲・拝見する"),
    ("先生が「お入りください」とおっしゃいました。", "老师说「请进」。", "尊敬・おっしゃる"),
    ("何か召し上がりますか。", "您要点什么（吃点什么）吗？", "尊敬・召し上がる"),
    ("この資料、もうご覧になりましたか。", "这份资料您已经看过了吗？", "尊敬・ご覧になる"),
    ("先生のご指導をいただき、ありがとうございました。", "承蒙老师指导，非常感谢。", "謙譲・いただく"),
    ("わたくしが明日お伺いします。", "明天我登门拜访。", "謙譲・伺う"),
    ("担当は私でございます。", "负责人是我。", "丁寧・でございます"),
    ("お世話になっております。", "一直承蒙关照。", "商务寒暄固定"),
 ],
 "ho": [
    "**判断题核心一问：动作主体是谁？**对方・长辈做 → 尊敬語；我・己方做 → 謙譲語。「先生がお持ちする」✗（老师的动作不能用謙譲）→「先生がお持ちになる」✓。反过来对自己的动作用尊敬語也错。",
    "**～れる／～られる 四义判别**（N2 高频）：①尊敬「先生は行かれる」②受身「犬に噛まれる」③可能「彼は3か国語が話される」→ 更常见 考えられる・読める类 ④自発「故郷が思い出される」。判别靠语境：前面有に＋施动者→受身；主语是尊长→尊敬。",
    "**お＋和語・ご＋漢語**：お読みになる／ご出席になる。例外允许お＋漢語：お電話する・お許しください。固定搭配当单词背。",
    "**お／ご～になる（尊敬）⇔ お／ご～する（謙譲）成对记**：書く→お書きになる／お書きします；連絡→ご連絡になる／ご連絡します。一对是对称的镜子。",
    "**授受三兄弟的方向（超高频错题）**：もらう→いただく（我方受恩：先生に教えていただく）；くれる→くださる（对方施恩：先生が教えてくださる）；あげる→差し上げる（我方施恩：お手伝い差し上げましょうか）。看恩从谁流向谁，别搞反主宾。",
    "**特殊五音便（ます形不规则）**：いらっしゃる→いらっしゃいます／いらっしゃいませ；なさる→なさいます／なさいませ；下さる→くださいます／くださいませ；おっしゃる→おっしゃいます。✗いらっしゃりませ。",
    "**二重敬語禁用**：おっしゃられた（×）→おっしゃった／言われた；お読みになられた（×）→お読みになった。一个动作只镀一次金。",
    "**丁寧語も考える**：ございます・でございます・～ません・～ませんでした。店头用语「いらっしゃいませ・～でございます」属于丁寧語＋美語，别和尊敬語混为一谈。",
 ],
 "ben": [
    ("いらっしゃる", "「いる・行く・来る」的尊敬", "三义靠语境：どこにいらっしゃいますか／どうぞいらっしゃって"),
    ("おいでになる", "同上，更郑重", "おいでください＝请来"),
    ("いただく", "もらう的謙譲", "～ていただく＝请您为我做（我方受益）"),
    ("くださる", "くれる的尊敬", "～てくださる＝对方为我做（对方施恩）"),
    ("差し上げる", "あげる的謙譲", "我方向对方施恩；太郑重有时反显生硬"),
    ("伺う", "「聞く・行く・訪ねる」的謙譲", "お伺いします＝我去拜访/请教"),
    ("ご存じだ／存じる", "知っている的尊敬／謙譲", "ご存じですか／存じません（×知りません对长者）"),
    ("拝見する／拝聴する", "見る／聞く的謙譲", "拝＝谦卑前缀，只用于自己动作"),
 ],
 "ben_note": (
   "记忆法：**尊敬語是给动词戴皇冠，謙譲語是给自己鞠躬，丁寧語只是穿上正装**。"
   "同一动作三个档位成对记（行く：いらっしゃる／参る／行きます）；"
   "授受方向题先画箭头——恩从谁流向谁，动词就跟谁走。"
 ),
 "ren": [
    "社長は今、会議室に＿＿＿います。→ いらっしゃ（いる的尊敬）",
    "先生にもう一度ご説明＿＿＿ました。→ いただき（请老师为我讲解，我方受益）",
    "先生が参考書を貸して＿＿＿ました。→ くださ（对方为我施恩，くれる的尊敬）",
    "私が駅までお＿＿＿します。→ 送り（我的动作→謙譲お～する）",
    "部長はその件について＿＿＿いました。→ おっしゃ（言う的尊敬）",
    "先生はもうお帰りに＿＿＿ました。→ なり（お～になる尊敬句型）",
    "ご検討＿＿ますよう、お願い申し上げます。→ いただき／ください（郑重请求）",
    "昨日は犬に手を＿＿れました。→ 噛ま（に＋施动者→受身，不是尊敬）",
    "先生の講演を昨日＿＿しました。→ 拝聴（聞く的謙譲）",
    "「どうぞ、お＿＿＿りください。」→ 上が（お上がりください＝请进/请上坐，固定寒暄）",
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
    L.append("## 0. 一句话抓住 敬語")
    L.append("")
    L.append(n["hook"])
    L.append("")
    L.append(f"![敬語 体系三分图](../图片/{FIG})")
    L.append("")
    L.append("---")
    L.append("")
    L.append("## 1. 体系总表（三大类・九形式）")
    L.append("")
    L.append("| 类别 | 形式 | 接续・说明 | 例 |")
    L.append("|------|------|------------|----|")
    for a, b, c, d in n["taikei"]:
        L.append(f"| {a} | {b} | {c} | {d} |")
    L.append("")
    L.append("---")
    L.append("")
    L.append("## 2. 意味（三类怎么分工）")
    L.append("")
    for s in n["imi"][:-1]:
        L.append(f"- {s}")
    L.append("")
    L.append("### 2.1 必背动词对照表（N2 直接考原形变换）")
    L.append("")
    L.append("| 普通形 | 尊敬語 | 謙譲語 |")
    L.append("|--------|--------|--------|")
    for a, b, c in n["taio"]:
        L.append(f"| {a} | {b} | {c} |")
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
    for i, s in enumerate(n["ho"], 1):
        L.append(f"{i}. {s}")
    L.append("")
    L.append("---")
    L.append("")
    L.append("## 5. 近义・易混辨析（一表清）")
    L.append("")
    L.append("| 词 | 侧重 | 备注 |")
    L.append("|----|------|------|")
    for a, b, c in n["ben"]:
        L.append(f"| {a} | {b} | {c} |")
    L.append("")
    L.append(n["ben_note"])
    L.append("")
    L.append("---")
    L.append("")
    L.append("## 6. 練習（自检）")
    L.append("")
    for s in n["ren"][:9]:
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

    add_para(doc, "0. 一句话抓住 敬語", size=13, color=PURPLE, bold=True)
    add_para(doc, n["hook"], size=11, color=GREY)
    if os.path.exists(FIG_PATH):
        doc.add_picture(FIG_PATH, width=Inches(6.3))
        doc.paragraphs[-1].alignment = 1
    add_para(doc, "", size=4)

    add_para(doc, "1. 体系总表（三大类・九形式）", size=13, color=BLUE, bold=True)
    tbl = doc.add_table(rows=1, cols=4); tbl.style = "Light Grid Accent 1"
    hc = tbl.rows[0].cells
    for i, t in enumerate(["类别", "形式", "接续・说明", "例"]):
        set_run_font(hc[i].paragraphs[0].add_run(t), 11, BLUE, True)
    for a, b, c, d in n["taikei"]:
        row = tbl.add_row().cells
        set_run_font(row[0].paragraphs[0].add_run(a), 11, None, True)
        set_run_font(row[1].paragraphs[0].add_run(b), 11, None, False, True)
        set_run_font(row[2].paragraphs[0].add_run(c), 10, GREY)
        set_run_font(row[3].paragraphs[0].add_run(d), 11, None, False, True)
    add_para(doc, "", size=4)

    add_para(doc, "2. 意味（三类怎么分工）", size=13, color=BLUE, bold=True)
    for s in n["imi"][:-1]:
        p = doc.add_paragraph(style="List Bullet")
        set_run_font(p.add_run(s), 11, None)
    add_para(doc, "", size=4)
    add_para(doc, "2.1 必背动词对照表（N2 直接考原形变换）", size=11, color=PURPLE, bold=True)
    tbl = doc.add_table(rows=1, cols=3); tbl.style = "Light Grid Accent 1"
    hc = tbl.rows[0].cells
    for i, t in enumerate(["普通形", "尊敬語", "謙譲語"]):
        set_run_font(hc[i].paragraphs[0].add_run(t), 11, BLUE, True)
    for a, b, c in n["taio"]:
        row = tbl.add_row().cells
        set_run_font(row[0].paragraphs[0].add_run(a), 11, None, False, True)
        set_run_font(row[1].paragraphs[0].add_run(b), 11, None, False, True)
        set_run_font(row[2].paragraphs[0].add_run(c), 11, None, False, True)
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
    for s in n["ho"]:
        p = doc.add_paragraph(style="List Number")
        set_run_font(p.add_run(s), 11, AMBER)
    add_para(doc, "", size=4)

    add_para(doc, "5. 近义・易混辨析（一表清）", size=13, color=BLUE, bold=True)
    tbl = doc.add_table(rows=1, cols=3); tbl.style = "Light Grid Accent 1"
    hc = tbl.rows[0].cells
    for i, t in enumerate(["词", "侧重", "备注"]):
        set_run_font(hc[i].paragraphs[0].add_run(t), 11, BLUE, True)
    for a, b, c in n["ben"]:
        row = tbl.add_row().cells
        set_run_font(row[0].paragraphs[0].add_run(a), 11, None, False, True)
        set_run_font(row[1].paragraphs[0].add_run(b), 11, None)
        set_run_font(row[2].paragraphs[0].add_run(c), 10, GREY)
    add_para(doc, n["ben_note"], size=10, color=GREY)
    add_para(doc, "", size=4)

    add_para(doc, "6. 練習（自检）", size=13, color=BLUE, bold=True)
    for s in n["ren"][:9]:
        p = doc.add_paragraph(style="List Bullet")
        set_run_font(p.add_run(s), 11, None, False, True)
    add_para(doc, "", size=6)
    add_para(doc, f"整理：naginavi · {DATE}", size=9, color=GREY)
    return doc

# ---------------- PIL 体系三分图 ----------------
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

    center(W//2, 26, "敬語体系一覧 —— 抬对方・压自己・说客套", F(MSYHB, 36), "#26215C")
    center(W//2, 80, "判断核心一问：动作主体是谁？对方→尊敬語｜自己→謙譲語｜场面→丁寧語", F(MSYH, 22), "#534AB7")

    def card(x0, y0, x1, y1, title, tone, sub, lines):
        d.rounded_rectangle([x0, y0, x1, y1], radius=14, fill="#FFFFFF", outline=tone, width=2)
        d.rounded_rectangle([x0, y0, x1, y0+46], radius=14, fill=tone)
        d.rectangle([x0, y0+23, x1, y0+46], fill=tone)
        d.text((x0+16, y0+9), title, font=F(MSYHB, 24), fill="#FFFFFF")
        d.text((x0+16, y0+54), sub, font=F(MSYH, 19), fill=tone)
        yy = y0 + 90
        for jp in lines:
            d.text((x0+18, yy), jp, font=F(MEI, 19), fill="#333333")
            yy += 31

    PUR = "#534AB7"; GRN = "#0F6E56"; COR = "#D85A30"
    cw = 433
    xs = [60, 533, 1006]
    card(xs[0], 122, xs[0]+cw, 448, "尊敬語＝抬对方", PUR,
         "给他做的动作「镀金」",
         ["お／ご～になる　お書きになる",
          "～れる／られる　起きられる",
          "～ていらっしゃる",
          "お／ご～ください　お入りください",
          "特殊：いらっしゃる・おっしゃる",
          "　　　　ご覧になる・なさる",
          "　　　　下さる・召し上がる"])
    card(xs[1], 122, xs[1]+cw, 448, "謙譲語＝压自己", GRN,
         "给自己的动作「降档」",
         ["お／ご～する　お持ちする",
          "～ていただく／～てくださる",
          "特殊：参る・伺う・おる",
          "　　　　申し上げる・いたす",
          "　　　　いただく・拝見する",
          "　　　　差し上げる・存じる",
          "　　　　お目にかかる・承る"])
    card(xs[2], 122, xs[2]+cw, 354, "丁寧語＝对场面客气", COR,
         "不抬不压，穿上正装",
         ["です・ます　行きます",
          "ございます／でございます",
          "～ません／～ませんでした",
          "店头：いらっしゃいませ"])

    # 底部必背对照表
    tx0, ty0 = 60, 478
    tx1 = 1460
    cols = [(tx0, 380), (tx0+380, 520), (tx0+900, tx1-tx0-900)]
    d.rounded_rectangle([tx0, ty0, tx1, ty0+34], radius=8, fill="#26215C")
    d.rectangle([tx0, ty0+17, tx1, ty0+34], fill="#26215C")
    for (cx, cwid), t in zip([(tx0,380),(tx0+380,520),(tx0+900,560)], ["普通形", "尊敬語", "謙譲語"]):
        d.text((cx+16, ty0+4), t, font=F(MSYHB, 22), fill="#FFFFFF")
    rows = [
        ("行く・来る・いる", "いらっしゃる・おいでになる", "参る・おる"),
        ("する", "なさる", "いたす"),
        ("言う", "おっしゃる", "申し上げる・申す"),
        ("見る", "ご覧になる", "拝見する"),
        ("食べる・飲む", "召し上がる", "いただく・頂戴する"),
        ("聞く・訪ねる", "——", "伺う・承る"),
        ("あげる／くれる／もらう", "下さる", "差し上げる／いただく"),
        ("知っている", "ご存じだ", "存じる"),
    ]
    yy = ty0 + 34
    rh = 33
    for i, (a, b, c) in enumerate(rows):
        d.rectangle([tx0, yy, tx1, yy+rh], fill="#F6F5FD" if i % 2 == 0 else "#FFFFFF")
        d.text((tx0+16, yy+5), a, font=F(MEI, 20), fill="#26215C")
        d.text((tx0+396, yy+5), b, font=F(MEI, 20), fill=PUR)
        d.text((tx0+916, yy+5), c, font=F(MEI, 20), fill=GRN)
        yy += rh
    d.rectangle([tx0, ty0+34, tx1, yy], outline="#C9C7E0", width=2)

    yb = yy + 26
    center(W//2, yb, "三大陷阱：① れる四义（尊敬/受身/可能/自発）② 授受方向（いただく←恩惠流向自己・くださる←对方给我）③ 二重敬語×", F(MSYH, 21), "#A32D2D")
    center(W//2, yb+44, "记忆钩子：尊敬語=戴皇冠｜謙譲語=鞠躬｜丁寧語=穿正装", F(MSYH, 22), "#534AB7")
    img.save(FIG_PATH)
    print("PNG saved:", FIG_PATH)

# ---------------- 输出 ----------------
draw_figure()

md_path = os.path.join(MD_DIR, N["file"] + ".md")
with open(md_path, "w", encoding="utf-8") as f:
    f.write(render_md(N))
print("MD saved:", md_path)

docx_path = os.path.join(ROOT, N["file"] + ".docx")
tmp_path = docx_path + ".tmp"
render_docx(N).save(tmp_path)
try:
    os.replace(tmp_path, docx_path)
    print("DOCX saved:", docx_path)
except PermissionError:
    alt_path = os.path.join(ROOT, N["file"] + "_新.docx")
    os.replace(tmp_path, alt_path)
    print("DOCX target locked, saved as:", alt_path)
print("ALL DONE")
