# -*- coding: utf-8 -*-
# 语法点笔记生成器：ところ（句型大全・进阶篇）Markdown + DOCX + PIL 全景图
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

FIG = "ところ_句型家族全景图.png"
FIG_PATH = os.path.join(PNG_DIR, FIG)

N = {
 "file": "ところ_句型大全_语法笔记",
 "title": "ところ（句型大全・进阶篇／快照键 × 后接助词＝语气）",
 "tag": "形式名詞／句型家族・总表／「结果・逆接・让步・范围・恩惠」",
 "hook": (
   "前一篇把 ところ 讲成「快照键」（する＝正要／している＝正在／した＝刚拍完，见「ところ_形式名词」篇）。"
   "这一篇把整个家族摊开：**ところ 定格出一张快照之后，后面接哪个助词・词形，就决定这张快照被怎么用**——"
   "接 に/へ 是事件撞上快照（赶巧），接 を 是场面被抓住（制止・寒暄），接 が 是逆着预想走（然而），"
   "接 で 是连假设的余地都否定（即使…也），变成 だった 是定格在「差点发生」，接 見る 是把快照当证据。"
   "剩下的成员（というところだ／としたところで／に負うところ…）则已经超出时间点，走上「范围・让步・恩惠」的惯用路线。"
 ),
 "keishiki": [
    ("ところだ", "動辞形／ている／た", "正要／正在／刚刚", "三态快照，前篇已详"),
    ("たところ", "動た形", "做了前项后发现结果（…的话）", "顺接・书面，后项多是意外发现"),
    ("たところが", "動た形", "逆接：然而／与预想相反", "后项和预想拧着来"),
    ("たところで", "動た形", "即使…也（后项多为否定）", "逆接仮定，≈たとえ～ても＋否定"),
    ("ところだった", "動辞／た／ていた", "差一点…险些…", "常搭 もう少しで／危なくて"),
    ("ところに／ところへ", "動辞／た／ている", "正当…的时候（偏偏赶巧）", "后项常是意外・麻烦事"),
    ("ところを", "動辞／た／ている・名の・な形", "正…的时候（场面被抓住）", "寒暄 お忙しいところを…／被抓 逃げようとしたところを"),
    ("ところを見ると", "動た／ている", "从…来看（后项是判断）", "把快照当证据"),
    ("という／といったところだ", "動辞形・名詞", "大概是…最多不过是…", "表范围・界限的上限"),
    ("としたって／としたところで", "動辞形・名詞", "就算是…（立场）也…", "≈としても 的强调版"),
    ("にしたって／にしたところで", "名詞に", "就算是…（身份立场）也…", "≈にしても 的强调版"),
    ("ところではない", "動辞形", "不是…的时候；哪有…的（时间）", "常写作 どころではない"),
    ("に負うところが多い／大きい", "名詞＋に", "多亏了…得益于…", "只表积极恩惠"),
    ("によるところが大きい", "名詞＋に", "得益于…原因在于…", "积极・消极都可以"),
    ("といったところ", "名詞", "换言举例：简直就像…", "≈いわば～のようなものだ"),
 ],
 "imi": [
    "**A 时间三态（基础，前篇已详）**：するところだ＝正要／しているところだ＝正在／したところだ＝刚刚。全家族的地基。",
    "**B 场面接续系**：ところ 后面接助词，决定快照怎么被用——に/へ（事件撞上）、を（场面被抓・寒暄）、が（逆着预想）、で（连假设都否定）、だった（定格在「差点发生」）、見ると（快照当证据）。",
    "**C 范围程度系**：という／といったところだ 把程度压到「顶多如此」——不是精确数字，是给上限划条线。",
    "**D 让步立场系**：としたって／としたところで／にしたって／にしたところで 先把话抬到对方立场（就算他是…），再打下来（也一样…），后项常是否定或部分否定。",
    "**E 惯用系**：ところが 摇身一变，不再指时间——に負うところ／によるところ 的 ところ＝「仰赖的份量」，といったところ＝打个比方，ところではない＝哪有那个闲工夫。",
 ],
 "rei": [
    ("これから出かけるところです。", "我正要出门。", "正要"),
    ("今、会議の資料を作っているところです。", "正在做会议资料。", "正在"),
    ("たった今、帰ってきたところです。", "他刚刚回来。", "刚完"),
    ("医者に診てもらったところ、すぐ治った。", "一治，马上就好了（做完发现结果）。", "たところ"),
    ("何度も頼んだところが、聞いてもらえなかった。", "求了好多次，可是人家没答应（与预想相反）。", "たところが"),
    ("今から急いだところで、終電には間に合わない。", "现在就算赶，也赶不上末班车。", "たところで"),
    ("もう少しで大事な書類を忘れるところだった。", "差点就忘了那份重要文件。", "ところだった"),
    ("出かけようとしたところに、客が来た。", "正要出门时，偏偏来了客人。", "ところに"),
    ("逃げようとしたところを、警官に捕まった。", "正要逃跑时，被警察一把抓住。", "ところを・被抓"),
    ("お忙しいところをわざわざありがとうございます。", "百忙之中劳您大驾，非常感谢。", "ところを・寒暄"),
    ("遅くまで残業しているところを見ると、かなり忙しいのだろう。", "从加班到深夜来看，想必相当忙吧。", "ところを見ると"),
    ("私の給料は、月に25万円といったところだ。", "我的工资嘛，顶多每月25万日元左右。", "という/といったところだ"),
    ("大富豪としたところで、悩みがないわけではない。", "就算是大富豪，也并非没有烦恼。", "としたところで"),
    ("有名大学にしたところで、就職が楽なわけではない。", "就算是名牌大学，找工作也不轻松。", "にしたところで"),
    ("今日は疲れすぎて、映画どころでは（ところでは）なかった。", "今天累坏了，根本不是看电影的时候。", "ところではない"),
    ("今度の成功は、先生のご指導に負うところが大きい。", "这次的成功，多亏了老师的悉心指导。", "に負うところが大きい"),
    ("この店の人気は、立地の良さによるところが大きい。", "这家店的人气，很大程度上得益于地段好。", "によるところが大きい"),
    ("彼は、我々全員の兄貴分といったところだ。", "他嘛，简直就是我们所有人的老大哥。", "といったところ・换言"),
 ],
 "ho": [
    "**たところ・ところが・ところで 三兄弟（本篇最大考点）**：①たところ＝顺接结果，「行ったところ、人がいなかった」（一去发现没人）；②（た）ところが＝逆接，「呼んだ。ところが、誰も来なかった」（然而谁也没来）；③たところで＝让步＋否定，「行ったところで無駄だ」（即使去也白去）。一个接词，三种走向。",
    "**「ところで」单独放句首＝转换话题**：「ところで、最近どう？」＝对了，最近怎么样？——和让步的 たところで 完全是两回事。听力・读解题眼：有没有 た。",
    "**ところだった＝没发生**：事情最终没发生，常与 もう少しで／危なくて／あわや 共现。「言うところだった」＝差点说漏嘴。",
    "**ところを 两大用法**：①寒暄套话 お忙しいところを（すみません／ありがとうございます）；②场面被抓 逃げようとしたところを捕まった（正要逃跑时被抓住，N1 边缘考点）。",
    "**としたところで／にしたところで／としたって／にしたって**＝「としても／にしても」的书面强调版：接名词（人・物的立场），后项常用 わけではない／無理だ 等否定・部分否定。例：大富豪としたところで、悩みがないわけではない。",
    "**という／といったところだ＝划上限**：表「顶多…大概…」的程度范围，近义 せいぜい～程度だ。别和换言举例的「～といったところだ」（简直就像…）混看——看前文是不是在打比方。",
    "**ところではない**：常用平假名写法是「どころではない」（N2 高频）。与「どころか」区分：どころか＝否定前项、提出更进一层的后项（雨どころか台風だ）；どころではない＝根本没心思・没条件做（忙しくて食事どころではない）。",
    "**に負うところが大きい（只积极） vs によるところが大きい（积极消极皆可）**：前者承蒙恩惠，只能用于好事；后者＝「原因在于」，坏事也行——失敗は準備不足によるところが大きい（失败很大程度归因于准备不足）。",
 ],
 "ben": [
    ("たところ", "一做就（意外）发现（顺接）", "客观结果，后项常是新发现"),
    ("ところが", "然而（逆接连词）", "后项与预想相反"),
    ("たところで", "即使…也（让步）", "后项必是否定・无效"),
    ("としたところで／にしたところで", "就算是…（立场）也", "接名词立场，≈としても／にしても"),
    ("という／といったところだ", "顶多不过…大概…", "表范围上限，≈せいぜい～程度だ"),
    ("ところではない（どころではない）", "哪有…的时候", "≠どころか（否定前项、更进一层）"),
    ("に負うところが大きい", "多亏…（承蒙恩惠）", "只用于积极场合"),
    ("によるところが大きい", "原因在于…得益于…", "积极・消极皆可"),
 ],
 "ben_note": (
   "记忆法：ところ＝快照键；**接 が 逆着走（然而）、接 で 否定假设（即使也）**；というところだ＝给程度划上限；"
   "とした/にしたところで＝抬立场再打下来；負う＝受人之恩（只积极）、よる＝归因（好坏都行）。"
 ),
 "ren": [
    "今から走った＿＿＿で、始発の会議には間に合わない。→ ところで（即使跑也来不及）",
    "先生のご指導に＿＿＿ところが大きい。→ 負う（多亏老师指导）",
    "準備はほぼ完了、あとは発表を待つ＿＿＿だ。→ という／といった（顶多就是等发表而已）",
    "もう少しで電車に乗り遅れる＿＿＿だった。→ ところ（险些没赶上）",
    "犯人は逃げようとした＿＿＿を取り押さえられた。→ ところ（正要逃时被按住）",
    "何度頼んだ＿＿＿が、聞いてもらえなかった。→ ところ（可是没被理会，逆接）",
    "疲れすぎて、宿題＿＿＿ではなかった。→ どころ（根本不是做作业的时候）",
    "元気に通勤している＿＿＿を見ると、もう完全に良くなったのだろう。→ ところ（从…来看）",
    "プロの選手に＿＿＿ところで、ミスがゼロというわけではない。→ した（就算是职业选手）",
    "私の貯金は、100万円＿＿＿ところだ。→ とい／といった（顶多100万上下）",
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
    L.append("## 0. 一句话抓住 ところ 家族")
    L.append("")
    L.append(n["hook"])
    L.append("")
    L.append(f"![ところ 句型家族全景图](../图片/{FIG})")
    L.append("")
    L.append("---")
    L.append("")
    L.append("## 1. 全家福总表（15 句型一表清）")
    L.append("")
    L.append("| 句型 | 接续 | 意思 | 备注 |")
    L.append("|------|------|------|------|")
    for a, b, c, d in n["keishiki"]:
        L.append(f"| {a} | {b} | {c} | {d} |")
    L.append("")
    L.append("---")
    L.append("")
    L.append("## 2. 意味（五大类归纳）")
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
    for i, s in enumerate(n["ho"], 1):
        L.append(f"{i}. {s}")
    L.append("")
    L.append("---")
    L.append("")
    L.append("## 5. 近义・形近辨析（一表清）")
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

    add_para(doc, "0. 一句话抓住 ところ 家族", size=13, color=PURPLE, bold=True)
    add_para(doc, n["hook"], size=11, color=GREY)
    if os.path.exists(FIG_PATH):
        doc.add_picture(FIG_PATH, width=Inches(6.3))
        doc.paragraphs[-1].alignment = 1
    add_para(doc, "", size=4)

    add_para(doc, "1. 全家福总表（15 句型一表清）", size=13, color=BLUE, bold=True)
    tbl = doc.add_table(rows=1, cols=4); tbl.style = "Light Grid Accent 1"
    hc = tbl.rows[0].cells
    for i, t in enumerate(["句型", "接续", "意思", "备注"]):
        set_run_font(hc[i].paragraphs[0].add_run(t), 11, BLUE, True)
    for a, b, c, d in n["keishiki"]:
        row = tbl.add_row().cells
        set_run_font(row[0].paragraphs[0].add_run(a), 11, None, False, True)
        set_run_font(row[1].paragraphs[0].add_run(b), 11, None, False, True)
        set_run_font(row[2].paragraphs[0].add_run(c), 11, None)
        set_run_font(row[3].paragraphs[0].add_run(d), 10, GREY)
    add_para(doc, "", size=4)

    add_para(doc, "2. 意味（五大类归纳）", size=13, color=BLUE, bold=True)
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
    for s in n["ho"]:
        p = doc.add_paragraph(style="List Number")
        set_run_font(p.add_run(s), 11, AMBER)
    add_para(doc, "", size=4)

    add_para(doc, "5. 近义・形近辨析（一表清）", size=13, color=BLUE, bold=True)
    tbl = doc.add_table(rows=1, cols=3); tbl.style = "Light Grid Accent 1"
    hc = tbl.rows[0].cells
    for i, t in enumerate(["词", "侧重", "备注"]):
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

# ---------------- PIL 句型家族全景图 ----------------
def draw_figure():
    from PIL import Image, ImageDraw, ImageFont
    W, H = 1500, 1000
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

    center(W//2, 26, "「ところ」句型家族全景 —— 快照键 × 后接助词＝语气", F(MSYHB, 36), "#26215C")
    center(W//2, 80, "ところ 定格出快照，后面接哪个助词・词形，就决定这张快照被怎么用", F(MSYH, 22), "#534AB7")

    def card(x0, y0, x1, y1, title, tone, lines):
        d.rounded_rectangle([x0, y0, x1, y1], radius=14, fill="#FFFFFF", outline=tone, width=2)
        d.rounded_rectangle([x0, y0, x1, y0+44], radius=14, fill=tone)
        d.rectangle([x0, y0+22, x1, y0+44], fill=tone)
        d.text((x0+16, y0+8), title, font=F(MSYHB, 22), fill="#FFFFFF")
        yy = y0 + 58
        for jp, zh in lines:
            d.text((x0+16, yy), jp, font=F(MEI, 19), fill="#26215C")
            wj = d.textlength(jp, font=F(MEI, 19))
            d.text((x0+16+wj+10, yy+1), zh, font=F(MSYH, 18), fill="#555555")
            yy += 33

    PUR = "#534AB7"; GRN = "#0F6E56"; COR = "#D85A30"; BLU = "#185FA5"; MAR = "#A32D2D"
    cw = 433
    xs = [60, 533, 1006]

    card(xs[0], 122, xs[0]+cw, 286, "A 基础三态（前篇已详）", PUR, [
        ("するところだ", "正要～"),
        ("しているところだ", "正在～"),
        ("したところだ", "刚～完"),
    ])
    card(xs[1], 122, xs[1]+cw, 352, "B 场面接续 ①", GRN, [
        ("たところ", "做完发现结果"),
        ("たところが", "逆接：然而"),
        ("たところで", "即使…也（否定）"),
        ("ところだった", "差一点…险些"),
    ])
    card(xs[2], 122, xs[2]+cw, 352, "C 场面接续 ②", COR, [
        ("ところに／へ", "正当…时（赶巧）"),
        ("ところを", "场面被抓／寒暄"),
        ("ところを見ると", "从…来看（判断）"),
    ])
    card(xs[0], 382, xs[0]+cw, 494, "D 范围程度", BLU, [
        ("という／といったところだ", "大概…顶多不过…"),
    ])
    card(xs[1], 382, xs[1]+cw, 528, "E 让步立场", MAR, [
        ("としたって／としたところで", "就算是…也"),
        ("にしたって／にしたところで", "（身份立场）也"),
    ])
    card(xs[2], 382, xs[2]+cw, 592, "F 惯用", "#7A5C00", [
        ("ところではない", "不是…的时候"),
        ("に負うところが大きい", "多亏（只积极）"),
        ("によるところが大きい", "得益于（好坏皆可）"),
        ("といったところ", "打比方：简直就像"),
    ])

    d.rounded_rectangle([60, 622, 1460, 862], radius=18, fill="#FDF3E7", outline=COR, width=2)
    d.text((84, 640), "三兄弟判别式（本篇最大考点）", font=F(MSYHB, 25), fill="#8A3D10")
    rows = [
        ("① たところ＝顺接", "医者に診てもらったところ、すぐ治った。（一治，马上就好了）"),
        ("② ところが＝逆接", "何度も頼んだ。ところが、聞いてもらえなかった。（然而没被理会）"),
        ("③ たところで＝让步＋否定", "今から急いだところで、間に合わない。（即使赶也来不及）"),
        ("注意・陷阱", "句首的「ところで」＝「对了／话说」（转换话题），和让步的 たところで 是两回事！"),
    ]
    yy = 692
    for a, b in rows:
        d.text((84, yy), a, font=F(MSYHB, 21), fill="#8A3D10")
        d.text((420, yy), b, font=F(MEI, 20), fill="#333333")
        yy += 40
    center(W//2, 890, "记忆钩子：接が逆着走（然而）｜接で否定假设（即使也）｜負う＝受人之恩（只积极）｜よる＝归因（好坏都行）", F(MSYH, 22), MAR)
    center(W//2, 942, "配套前篇：「ところ_形式名词_语法笔记」（三态快照详解）", F(MSYH, 19), "#888888")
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
