# -*- coding: utf-8 -*-
import os as _os; __file__ = _os.path.join(_os.path.dirname(_os.path.dirname(_os.path.abspath(__file__))), _os.path.basename(__file__))  # relocated: outputs go to parent dir
# 语法点笔记生成器：こと（形式名词）Markdown + DOCX（格式对齐既有系列）
# v2：新增 ということだ / ことか 加强 / ことにしている・ことになっている vs ようにする・ようになる 四件套对比
#     并用 PIL 绘制六件套对比图，插入 md 与 docx
import os
from docx import Document
from docx.shared import Pt, RGBColor, Inches
from docx.oxml.ns import qn

HERE = os.path.dirname(os.path.abspath(__file__))
MD_DIR = os.path.join(HERE, "笔记源稿"); os.makedirs(MD_DIR, exist_ok=True)
PNG_DIR = os.path.join(HERE, "图片"); os.makedirs(PNG_DIR, exist_ok=True)
DATE = "2026-11-05"

EA = "微软雅黑"; JP = "Meiryo"
RED    = RGBColor(0xC0, 0x39, 0x2B)
BLUE   = RGBColor(0x2E, 0x5C, 0x8A)
GREEN  = RGBColor(0x55, 0x6B, 0x55)
AMBER  = RGBColor(0xB8, 0x7A, 0x00)
GREY   = RGBColor(0x55, 0x55, 0x55)
PURPLE = RGBColor(0x6A, 0x3D, 0x9A)

FIG_MAP = "こと_形式名词功能地图.png"
FIG_EIGHT = "こと_ことよう八件套对比图.png"
FIG = FIG_EIGHT

N = {
 "file": "こと_形式名词_语法笔记",
 "title": "こと（形式名词「事」／把句子打包成名词）",
 "tag": "形式名詞／指代・事柄化／「事情・行为・事实」",
 "hook": (
   "こと 是一个「打包器」：它把一整句话（动作、决定、经历、情感……）打包成一个“东西”，"
   "让它能像名词一样被放进句子的任何位置。"
   "猫がいる → 猫がいること（“有猫”这件事）；早く寝る → 早く寝ることにした（把“早点睡”打包，再决定它）。"
   "记不住句型时先记住：こと 前面永远是一个句子，こと 负责把这个句子变成名词。"
 ),
 "connect": [
    ("動詞普通形 ＋ こと", "行くこと／行ったこと／行かないこと"),
    ("い形容詞 ＋ こと", "寒いこと／寒かったこと"),
    ("な形容詞 ＋ な ＋ こと", "静かなこと"),
    ("名詞 ＋ の ＋ こと", "日本のこと／彼のこと（＝关于…、…的事）"),
 ],
 "connect_note": "⚠️ 名词后接 こと 要用 の：日本のこと（关于日本的事）、私のこと（我的事／关于我）。",
 "imi": [
    "**实义「事」**：大事なこと（重要的事）、楽しいこと（开心的事）。",
    "**形式名词**：本身没实际意思，只是把前面的句子“名词化”，指代**事情・行为・抽象内容**。",
    "**对比记忆**：こと＝事（抽象、固定） vs もの＝物/人（具体、感知）。",
 ],
 "rei": [
    ("日本語を話すことができますか。", "会说日语吗？", "能力"),
    ("来年は毎朝6時に起きることにしました。", "我决定明年每天早上6点起床。", "自己决定"),
    ("会議は来週に延期することになりました。", "会议决定延期到下周。", "外部决定"),
    ("富士山に登ったことがありますか。", "你登过富士山吗？", "经历"),
    ("最近、朝ごはんを食べないことがあります。", "最近有时不吃早饭。", "有时"),
    ("心配することはありませんよ。", "不必担心哦。", "不必"),
    ("どんなに悔しかったことか。", "当时是多么不甘心啊。", "感叹"),
 ],
 "keishiki": [
    ("～ことができる", "能～", "＝动词可能形，书面语"),
    ("～たことがある", "（曾经）～过", "经历；✗行かないことがある 不表经历"),
    ("～ことにする", "自己决定～", "主语自己做的决定"),
    ("～ことになる", "（外部）决定～", "别人/组织定的；⇔ことにする 是 N2 最爱考的对比"),
    ("～ことにしている", "（个人）一直坚持～", "把…当习惯：毎朝走ることにしている"),
    ("～ことになっている", "（规则）规定如此", "规则・惯例：教室では静かにすることになっている"),
    ("～ことがある", "有时～", "频率低、偶发；注意时态在“非过去”"),
    ("～ことはない", "不必～", "＝没必要：「謝ることはない」"),
    ("～ことだ", "（忠告）还是…好", "对听话人的建议：「早く寝ることだ」"),
    ("～ということだ", "据说～／也就是说", "①传闻（＝だそうだ，书面）②解释（つまり…）"),
    ("～ことに", "令人…的是", "前接情感词：驚いたことに、うれしいことに"),
    ("～ことから", "从～来看／因此", "表由来、根据；地名・称号题常考"),
    ("～ことだから", "因为是～（这个人）", "前接人物：「彼のことだから、遅れるよ」"),
    ("～ことなく", "不～而～", "＝ないで，书面：「諦めることなく挑戦した」"),
    ("～ことか", "多么…啊", "与 どんなに/なんと 呼应感叹"),
 ],
 "ho": [
    "**ことにする vs ことになる**：私が留学することにした（自己拍板）；会社の命令で転勤することになった（别人拍板，我不情愿也得接受）。",
    "**ことがある vs たことがある**：食べないことがある＝有时不吃（习惯性偶发）；食べたことがある＝吃过（曾经经历）——注意た形限定。",
    "**ことだ vs ことはない**：前者正向忠告（该去做），后者否定忠告（不必做）。",
    "**ことだから vs ものだから**：ことだから 基于对人的了解做推断；ものだから 表客观理由辩解。",
    "**ということだ 两张脸**：①传闻（によると/の話では…ということだ＝据说，书面，≈だそうだ）；②解释（つまり、…ということだ＝也就是说/等于是说）。题干里出现 によると 就选传闻义。",
    "**ことか vs ものか**：どんなに/なんと＋ことか＝多么…啊（感叹，常配过去形：どれだけ辛かったことか）；～ものか＝绝不会…（强烈否定：あいつに負けるものか）。一个叹气一个倔强，别混。",
 ],
 "four_title": "4.4 こと系列×よう系列 八件套对比（N2 高频辨析）",
 "four_intro": "这一组是 N2 语法选择题的常驻嘉宾。一句话抓主线：**こと 系列＝拍板下来的“事实”**（决定→固化成习惯/规则），**よう 系列＝朝着目标的“努力与变化”**（发起→坚持→达成→构造如此）。",
 "four": [
    ("ことにする", "自己拍板（一次性）", "留学することにした。", "我决定留学。", "决定做/不做，主体是自己"),
    ("ことにしている", "定成习惯（一直坚持）", "毎朝6時に起きることにしている。", "我（一直）坚持每天6点起床。", "决定固化成个人习惯、惯例"),
    ("ことになる", "外部拍板（被动接受）", "会社の命令で転勤することになった。", "因公司决定，（我）要调岗了。", "别人/组织替我定，自己没拍板权"),
    ("ことになっている", "规则惯例（规定如此）", "授業中はスマホを使わないことになっている。", "按规定，上课不能用手机。", "社会规则、制度、惯例、机器构造"),
    ("ようにする", "努力做到（发起）", "毎日運動するようにします。", "我要做到每天运动。", "朝着目标努力，尚未成为铁律"),
    ("ようにしている", "努力坚持（进行中）", "塩分を控えるようにしている。", "我（平时）尽量少盐。", "正在努力保持，可有例外；⇔ことにしている＝已成铁律"),
    ("ようになる", "能力・状态的变化", "日本語が話せるようになった。", "变得会说日语了。", "从不会到会、从不是到是的转变"),
    ("ようになっている", "构造・程序设计如此", "このボタンを押すとドアが開くようになっている。", "这个按钮一按门就会开（设计如此）。", "事物构造/自然结果；⇔ことになっている＝人为规定"),
 ],
 "four_note": [
    "**最易混：ことにしている vs ようにしている**——前者“已固化为习惯”（说到做到的惯例）；后者“仍在努力中”（尽量做，暗示可能有例外）。「甘いものを食べないことにしている」＝我戒甜食了（已成规矩）；「…ようにしている」＝我尽量不吃（还在忍）。",
    "**ことになっている vs ようになっている**——前者是人为规则/惯例（写进制度的那种）；后者是事物构造/程序设计如此（「このボタンを押すとドアが開くようになっている」＝构造如此，不是谁规定的）。互为镜像：一个“人定的”，一个“东西长这样的”。",
    "**ことになる vs ようになる**——一个是“被决定”（外部意志），一个是“起变化”（自发演变）。考试里看到「決める・手続き」→こと系列；看到「変わる・上達」→よう系列。",
    "**ようにする vs ようにしている**——同一个“努力”，時制不同：ようにする＝下决心/正在发起；ようにしている＝一直在坚持的状态。N2 里两者都译“尽量”，靠语境和选项搭配判断。",
 ],
 "koto_vs_no": [
    "固定只能用 こと：ことができる、ことにする、ことになる、ことにしている、ことになっている、ことがある（有时/经历）、ことはない、ことだ、ということだ、ことに、ことか。",
    "固定只能用 の：～のを手伝う/待つ/見る（直接感知动词前）、～のは難しい、～のだ（解释）；～とおり（の）、～おかげ（の）、～せい（の）、～つもり（の）等惯用形前。",
    "两边都能用：～前に、～まで 等。",
    "谓语是现在时感情词（うれしい・悲しい・うらやましい）后面 → 用 の；过去时（～なかった）后面 → こと 也可以。",
 ],
 "ben": [
    ("こと", "抽象的“事”", "事情、行为、事实；可搭配 わたし のこと"),
    ("もの", "具体的“物/人”", "眼睛看得到、手摸得到的；不能替换成こと"),
    ("の", "万能的打包", "中性；こと 特指“事情”类内容"),
 ],
 "ben_note": (
   "记忆法：眼里能看见的是 もの，要用脑想才存在的是 こと；"
   "の 只负责“名词化”不挑内容，一旦句型里写死了こと/の，就跟着句型走。"
 ),
 "ren": [
    "来年から、毎日運動する＿＿＿＿にしました。→ こと（自己决定）",
    "会社の方針で、来月大阪へ転勤する＿＿＿＿になりました。→ こと（外部决定）",
    "納豆は一度も食べた＿＿＿＿がありません。→ こと（经历，た形）",
    "昨日、雨に降られる＿＿＿＿がありました。→ こと（有时）",
    "彼＿＿＿＿だから、きっと忘れずに来ますよ。→ の（名词+の+こと）",
    "親に＿＿＿＿（心配）することはありません。→ 心配する（不必担心）",
    "驚いた＿＿＿＿に、彼は自分で卒論を出版してしまった。→ こと（令人…的是）",
    "どんなに苦しくても、諦めない＿＿＿＿だ。→ こと（忠告：就是别放弃！）",
    "天気予報によると、明日は雪が降る＿＿＿＿だ。→ ということ（传闻：据说）",
    "毎朝ランニングする＿＿＿＿にしているが、雨の日は休む。→ よう（仍在努力中，有例外；已成铁律则用こと）",
    "この教室では携帯を使ってはいけない＿＿＿＿になっている。→ こと（规则惯例）",
    "半年練習して、自転車に乗れる＿＿＿＿になりました。→ よう（能力变化）",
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
    L.append("## 0. 一句话抓住 こと")
    L.append("")
    L.append(n["hook"])
    L.append("")
    L.append(f"![こと 形式名词功能地图](./{FIG_MAP})")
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
    L.append("## 2. 意味（こと 本身是什么意思）")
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
    L.append(f"### {n['four_title']}")
    L.append("")
    L.append(n["four_intro"])
    L.append("")
    L.append("| 句型 | 语感 | 例句 | 中文 | 要点 |")
    L.append("|------|------|------|------|------|")
    for a, b, c, d, e in n["four"]:
        L.append(f"| {a} | {b} | {c} | {d} | {e} |")
    L.append("")
    for s in n["four_note"]:
        L.append(f"- {s}")
    L.append("")
    L.append(f"![こと系列×よう系列 八件套对比](./{FIG_EIGHT})")
    L.append("")
    L.append("### 4.3 こと vs の（形式名词化，N2 大考点）")
    L.append("")
    for s in n["koto_vs_no"]:
        L.append(f"- {s}")
    L.append("")
    L.append("---")
    L.append("")
    L.append("## 5. 近义・形近辨析（一图清）")
    L.append("")
    L.append("| 词 | 侧重 | 与 こと 的区别 |")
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

    # 标题 + 标签
    p = doc.add_paragraph()
    r = p.add_run(n["title"]); set_run_font(r, 18, RED, True, jp=True)
    add_para(doc, "N2 文法札记 · 薰", size=10, color=GREY)
    add_para(doc, f"标签：{n['tag']}", size=10, color=GREY)
    add_para(doc, "", size=6)

    # 0 一句话
    add_para(doc, "0. 一句话抓住 こと", size=13, color=PURPLE, bold=True)
    add_para(doc, n["hook"], size=11, color=GREY)
    map_png = os.path.join(PNG_DIR, FIG_MAP)
    if os.path.exists(map_png):
        doc.add_picture(map_png, width=Inches(5.6))
        doc.paragraphs[-1].alignment = 1
    add_para(doc, "", size=4)

    # 1 接続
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

    # 2 意味
    add_para(doc, "2. 意味（こと 本身是什么意思）", size=13, color=BLUE, bold=True)
    for s in n["imi"]:
        p = doc.add_paragraph(style="List Bullet")
        set_run_font(p.add_run(s), 11, None)
    add_para(doc, "", size=4)

    # 3 例文
    add_para(doc, "3. 例文（N2 读解／听解语境）", size=13, color=BLUE, bold=True)
    for i, (jp, zh, tp) in enumerate(n["rei"], 1):
        p = doc.add_paragraph()
        r = p.add_run(f"例{i}（{tp}）："); set_run_font(r, 11, BLUE, True)
        r = p.add_run(jp); set_run_font(r, 11, None, False, True)
        p = doc.add_paragraph()
        r = p.add_run("訳："); set_run_font(r, 11, GREEN, True)
        r = p.add_run(zh); set_run_font(r, 11, GREEN)
    add_para(doc, "", size=4)

    # 4 法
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

    # 4.4 四件套对比
    add_para(doc, n["four_title"], size=11, color=PURPLE, bold=True)
    add_para(doc, n["four_intro"], size=11, color=GREY)
    tbl = doc.add_table(rows=1, cols=5); tbl.style = "Light Grid Accent 1"
    hc = tbl.rows[0].cells
    for i, t in enumerate(["句型", "语感", "例句", "中文", "要点"]):
        set_run_font(hc[i].paragraphs[0].add_run(t), 11, BLUE, True)
    for a, b, c, d, e in n["four"]:
        row = tbl.add_row().cells
        set_run_font(row[0].paragraphs[0].add_run(a), 11, None, False, True)
        set_run_font(row[1].paragraphs[0].add_run(b), 11, None)
        set_run_font(row[2].paragraphs[0].add_run(c), 11, None, False, True)
        set_run_font(row[3].paragraphs[0].add_run(d), 11, None)
        set_run_font(row[4].paragraphs[0].add_run(e), 11, None)
    add_para(doc, "", size=4)
    for s in n["four_note"]:
        p = doc.add_paragraph(style="List Bullet")
        set_run_font(p.add_run(s), 11, AMBER)
    add_para(doc, "", size=4)
    png = os.path.join(PNG_DIR, FIG_EIGHT)
    if os.path.exists(png):
        doc.add_picture(png, width=Inches(6.3))
        doc.paragraphs[-1].alignment = 1
    add_para(doc, "", size=4)

    # 4.3 こと vs の
    add_para(doc, "4.3 こと vs の（形式名词化，N2 大考点）", size=11, color=PURPLE, bold=True)
    for s in n["koto_vs_no"]:
        p = doc.add_paragraph(style="List Bullet")
        set_run_font(p.add_run(s), 11, AMBER)
    add_para(doc, "", size=4)

    # 5 辨析
    add_para(doc, "5. 近义・形近辨析（一图清）", size=13, color=BLUE, bold=True)
    tbl = doc.add_table(rows=1, cols=3); tbl.style = "Light Grid Accent 1"
    hc = tbl.rows[0].cells
    for i, t in enumerate(["词", "侧重", "与 こと 的区别"]):
        set_run_font(hc[i].paragraphs[0].add_run(t), 11, BLUE, True)
    for a, b, c in n["ben"]:
        row = tbl.add_row().cells
        set_run_font(row[0].paragraphs[0].add_run(a), 11, None, False, True)
        set_run_font(row[1].paragraphs[0].add_run(b), 11, None)
        set_run_font(row[2].paragraphs[0].add_run(c), 11, None)
    add_para(doc, n["ben_note"], size=10, color=GREY)
    add_para(doc, "", size=4)

    # 6 練習
    add_para(doc, "6. 練習（自检）", size=13, color=BLUE, bold=True)
    for s in n["ren"]:
        p = doc.add_paragraph(style="List Bullet")
        set_run_font(p.add_run(s), 11, None, False, True)
    add_para(doc, "", size=6)
    add_para(doc, f"整理：naginavi · {DATE}", size=9, color=GREY)
    return doc

# ---------------- PIL 图1：功能地图 ----------------
def draw_map_figure():
    from PIL import Image, ImageDraw, ImageFont
    W, H = 1240, 900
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

    center(W//2, 30, "「こと」＝ 句子打包器", F(MSYHB, 38), "#26215C")
    center(W//2, 84, "こと 前面永远是一个句子，こと 把它变成名词，再套句型长出各种意思", F(MSYH, 22), "#534AB7")

    def varrow(x, y0, y1):
        d.line([x, y0, x, y1-12], fill="#534AB7", width=4)
        d.polygon([(x, y1), (x-9, y1-14), (x+9, y1-14)], fill="#534AB7")

    # 句子框 → 打包框
    d.rounded_rectangle([300, 130, 940, 184], radius=12, fill="#EEEDFE", outline="#534AB7", width=2)
    center(620, 140, "来年、日本へ留学する ＋ こと", F(MEIB, 28), "#26215C")
    varrow(620, 188, 226)
    d.rounded_rectangle([300, 230, 940, 282], radius=12, fill="#CECBF6", outline="#534AB7", width=2)
    center(620, 240, "打包成名词：“留学这件事”", F(MSYHB, 26), "#26215C")
    varrow(620, 286, 324)

    cards = [
        ("ことができる", "能力：能～", ""),
        ("ことにする / している", "自己决定 → 定成习惯", ""),
        ("ことになる / なっている", "外部决定 → 规则如此", ""),
        ("たことがある", "经历：（曾经）～过", ""),
        ("ことがある", "频率：有时～", ""),
        ("ことだ / ことはない", "忠告：还是…好／不必…", ""),
        ("ということだ", "传闻：据说／解释：也就是说", ""),
        ("ことに / ことから", "令人…的是／由来／感叹(ことか)"),
    ]
    tones = [("#E1F5EE", "#0F6E56", "#04342C"), ("#FAEEDA", "#854F0B", "#412402"),
             ("#FAEEDA", "#854F0B", "#412402"), ("#FCEBEB", "#A32D2D", "#501313"),
             ("#E6F1FB", "#185FA5", "#042C53"), ("#EAF3DE", "#3B6D11", "#173404"),
             ("#FAECE7", "#993C1D", "#4A1B0C"), ("#FBEAF0", "#993556", "#4B1528")]
    cw, ch, gap = 292, 108, 14
    x0 = (W - 4*cw - 3*gap) // 2
    for i, ((title, sub, *_), (fill, stroke, tcolor)) in enumerate(zip(cards, tones)):
        r, c = divmod(i, 4)
        x = x0 + c*(cw+gap); y = 330 + r*(ch+18)
        d.rounded_rectangle([x, y, x+cw, y+ch], radius=12, fill=fill, outline=stroke, width=2)
        f_title = F(MEIB, 24)
        if d.textlength(title, font=f_title) > cw - 30:
            f_title = F(MEIB, 20)
        d.text((x+16, y+16), title, font=f_title, fill=tcolor)
        d.text((x+16, y+58), sub, font=F(MSYH, 19), fill=stroke)
    center(W//2, 580, "N2 最大的坑：こと vs の 谁说了算", F(MSYHB, 26), "#0C447C")
    notes = [
        "句型里写死了就照抄：ことができる・ことにする・ことになる… → 只能用 こと",
        "感知动词・とおり・おかげ・せい 前 → 只能用 の；感情词现在时后 → の，过去时 → こと 也行",
    ]
    yy = 622
    for s in notes:
        center(W//2, yy, s, F(MSYH, 21), "#0C447C")
        yy += 36
    center(W//2, 710, "记忆法：眼里能看见的是 もの，要用脑想才存在的是 こと；の 只负责名词化不挑内容", F(MSYH, 21), "#A32D2D")
    img.save(os.path.join(PNG_DIR, FIG_MAP))
    print("PNG saved:", os.path.join(PNG_DIR, FIG_MAP))

# ---------------- PIL 图2：八件套对比 ----------------
def draw_eight_figure():
    from PIL import Image, ImageDraw, ImageFont
    W, H = 1500, 1330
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

    center(W//2, 30, "「こと」×「よう」八件套对比图", F(MSYHB, 38), "#26215C")
    center(W//2, 84, "こと系列＝拍板下来的事实　|　よう系列＝朝着目标的努力与变化", F(MSYH, 23), "#534AB7")

    def card(x0, y0, x1, y1, title, feel, jp, zh, note, tone):
        d.rounded_rectangle([x0, y0, x1, y1], radius=14, fill="#FFFFFF", outline=tone, width=2)
        d.text((x0+22, y0+12), title, font=F(MEIB, 28), fill="#26215C")
        tw = d.textlength(title, font=F(MEIB, 28))
        d.text((x0+22+tw+16, y0+20), feel, font=F(MSYH, 20), fill=tone)
        d.text((x0+22, y0+56), jp, font=F(MEI, 21), fill="#333333")
        d.text((x0+22, y0+92), zh, font=F(MSYH, 20), fill="#555555")
        d.text((x0+22, y0+126), note, font=F(MSYH, 19), fill="#854F0B")

    def varrow(x, y0, y1, label, tone):
        d.line([x, y0, x, y1-12], fill=tone, width=4)
        d.polygon([(x, y1), (x-9, y1-14), (x+9, y1-14)], fill=tone)
        if label:
            d.text((x+16, (y0+y1)//2 - 13), label, font=F(MSYH, 20), fill="#854F0B")

    # 左区：こと 系列（紫）
    d.rounded_rectangle([40, 140, 740, 1070], radius=20, fill="#F6F5FD", outline="#534AB7", width=2)
    center(390, 156, "こと 系列 —— 决定・规定（事实句）", F(MSYHB, 27), "#3C3489")
    card(80, 210, 700, 375, "ことにする", "自己拍板・一次性",
         "留学することにした。", "我决定留学。", "主体是自己：决定做/不做", "#534AB7")
    varrow(390, 380, 440, "坚持下来", "#534AB7")
    card(80, 445, 700, 610, "ことにしている", "定成习惯・一直坚持",
         "毎朝6時に起きることにしている。", "我（一直）坚持每天6点起床。", "决定固化成个人习惯", "#534AB7")
    d.line([70, 632, 710, 632], fill="#B4B2A9", width=1)
    card(80, 650, 700, 815, "ことになる", "外部拍板・被动接受",
         "会社の命令で転勤することになった。", "因公司决定，要调岗了。", "别人替我定，没拍板权", "#534AB7")
    varrow(390, 820, 878, "写成制度", "#534AB7")
    card(80, 885, 700, 1050, "ことになっている", "规则惯例・规定如此",
         "授業中はスマホを使わないことになっている。", "按规定上课不能用手机。", "制度・惯例・机器构造", "#534AB7")

    # 右区：よう 系列（绿）
    d.rounded_rectangle([760, 140, 1460, 1070], radius=20, fill="#EEF8F3", outline="#0F6E56", width=2)
    center(1110, 156, "よう 系列 —— 努力・变化", F(MSYHB, 27), "#085041")
    card(800, 210, 1420, 375, "ようにする", "努力做到・发起",
         "毎日運動するようにします。", "我要做到每天运动。", "朝着目标努力，尚未成铁律", "#0F6E56")
    varrow(1110, 380, 440, "一直保持", "#0F6E56")
    card(800, 445, 1420, 610, "ようにしている", "努力坚持・进行中",
         "塩分を控えるようにしている。", "我（平时）尽量少盐。", "还在努力，可有例外", "#0F6E56")
    d.line([790, 632, 1430, 632], fill="#B4B2A9", width=1)
    card(800, 650, 1420, 815, "ようになる", "能力・状态的变化",
         "日本語が話せるようになった。", "变得会说日语了。", "从不会到会、从不是到是", "#0F6E56")
    varrow(1110, 820, 878, "", "#0F6E56")
    card(800, 885, 1420, 1050, "ようになっている", "构造・程序设计如此",
         "このボタンを押すとドアが開くようになっている。", "一按按钮门就会开（设计如此）。", "事物构造；⇔ことになっている＝人为规定", "#0F6E56")

    # 底条：判别式
    d.rounded_rectangle([40, 1100, 1460, 1290], radius=20, fill="#E6F1FB", outline="#185FA5", width=2)
    d.text((70, 1116), "N2 考试怎么选？四组判别式", font=F(MSYHB, 26), fill="#0C447C")
    lines = [
        ("① ことにしている vs ようにしている", "已固化为习惯（铁律） vs 仍在努力中（可有例外）"),
        ("② ことになっている vs ようになっている", "人为规则・惯例（人定的） vs 事物构造・设计如此（长这样的）"),
        ("③ ことになる vs ようになる", "被决定（外部意志：決める・手続き） vs 起变化（自发：変わる・上達）"),
        ("④ ようにする vs ようにしている", "下决心・发起 vs 一直保持在做的状态"),
    ]
    y = 1156
    for a, b in lines:
        d.text((70, y), a, font=F(MSYH, 22), fill="#0C447C")
        d.text((580, y), b, font=F(MSYH, 22), fill="#333333")
        y += 33
    center(W//2, 1300, "记忆钩子：こと＝钉下来的板子；よう＝还在路上追", F(MSYH, 22), "#A32D2D")
    img.save(os.path.join(PNG_DIR, FIG_EIGHT))
    print("PNG saved:", os.path.join(PNG_DIR, FIG_EIGHT))

# ---------------- 输出 ----------------
draw_map_figure()
draw_eight_figure()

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
