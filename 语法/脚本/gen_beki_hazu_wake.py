# -*- coding: utf-8 -*-
import os as _os; __file__ = _os.path.join(_os.path.dirname(_os.path.dirname(_os.path.abspath(__file__))), _os.path.basename(__file__))  # relocated: outputs go to parent dir
# 单体语法点笔记生成器：渲染 Markdown + DOCX（格式对齐 ずつ_等量分配_语法笔记）
import os
from docx import Document
from docx.shared import Pt, RGBColor, Inches
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml.ns import qn

HERE = os.path.dirname(os.path.abspath(__file__))
DATE = "2026-09-29"

EA = "微软雅黑"; JP = "Meiryo"
RED    = RGBColor(0xC0, 0x39, 0x2B)
BLUE   = RGBColor(0x2E, 0x5C, 0x8A)
GREEN  = RGBColor(0x55, 0x6B, 0x55)
AMBER  = RGBColor(0xB8, 0x7A, 0x00)
GREY   = RGBColor(0x55, 0x55, 0x55)
PURPLE = RGBColor(0x6A, 0x3D, 0x9A)

# ---------------- 数据 ----------------
NOTES = [
{
 "file": "べき_应该_语法笔记",
 "title": "～べき（应该／应当）",
 "tag": "助動詞／義務・当然・忠告／「应该・应当・本应该」",
 "diagram": "图片/べき_三形态对比图.png",
 "connect": [
    ("動詞辞書形 ＋ べき（だ／ではない）", "行くべき、する→すべき"),
    ("する の場合", "**すべき**（だ）（口語で するべき も可、N2 は すべき が標準）"),
    ("否定形", "動詞辞書形 ＋ **べきではない**（✗ 行かないべき）"),
 ],
 "imi": [
    "**義務・当然**：社会・道義的に「～するのが正しい」。→ 应该、应当",
    "**忠告・提案**：〜ほうがいい より強く、〜なければならない よりやや弱い（主観的判断）。→ 应该",
    "**後悔・批判**：〜べきだった（本该做却没做）。→ 本应该…",
    "**否定**：〜べきではない＝不应该",
 ],
 "rei": [
    ("学生は勉強すべきだ。", "学生应当学习。"),
    ("約束の時間に遅れないよう、もっと早く出かけるべきだ。", "为了不迟到，应该更早出门。"),
    ("あの時、もっと真面目に勉強すべきだった。", "那时本应该更认真学习。"),
    ("他人のプライバシーを勝手に話すべきではない。", "不该随便谈论他人隐私。"),
    ("社会人として、誠実であるべきだ。", "作为社会人，应当诚实。"),
 ],
 "ho": [
    "**すべき が正解**：するべき は口語・カジュアル。試験・標準文は **すべき**（だ）を選ぶ。",
    "**否定は べきではない**：動詞ない形 ＋ べき（✗行かないべき）は誤り。必ず「辞書形＋べきではない」。",
    "**べきだった**：過去形で「本当は～すべきだった（のにしなかった）」＝後悔・批判。N2 頻出。",
    "**名詞 ＋ である ＋ べき**：社会人として誠実**であるべき**だ。（「のべき」✗）",
    "**客観的事実には不適**：自分の意志・判断に関係ない事象には使えない（✗ 雨が降るべきだ）。",
 ],
 "ben": [
    ("～べき", "应该（去做）", "道義・規則上の主観的義務"),
    ("～はず", "应该（是那样）", "事実・論理からの客観的推定"),
    ("～なければならない", "必須", "外的な強制・必要（べき より強い）"),
    ("～ほうがいい", "最好", "軽い忠告（べき より弱い）"),
 ],
 "ren": [
    "約束したんだから、＿＿＿＿（行く）べきだ。→ 行く",
    "そんな嘘を＿＿＿＿（つく）べきではない。→ つく",
    "もっと早く先生に相談する＿＿＿＿だった。→ べき",
    "社会人として、責任を持って行動する＿＿＿＿だ。→ べき",
 ],
},
{
 "file": "はず_应该_语法笔记",
 "title": "～はず（应该／想必是）",
 "tag": "名詞性助動詞／推定・確信／「应该・想必是・不可能」",
 "connect": [
    ("動詞普通形 ＋ はず", "行くはず／行ったはず／行かないはず"),
    ("い形容詞 ＋ はず", "寒いはず"),
    ("な形容詞 ＋ な ＋ はず", "元気なはず"),
    ("名詞 ＋ の ＋ はず", "学生のはず"),
 ],
 "imi": [
    "**根拠のある推定**：論理・証拠から「～に違いない」。→ 按理说应该…",
    "**記憶・確信**：自分が「そうだ」と思っている。→ 我记得应该是…",
    "**予定**：本来あるはずのこと。→ 预定／应该",
 ],
 "rei": [
    ("彼は日本に10年住んでいたから、日本語が上手なはずだ。", "他在日本住了10年，日语应该很好。"),
    ("鍵はここに置いたはずだ。", "钥匙我应该是放在这儿了。"),
    ("会議は3時にはじまるはずです。", "会议应该3点开始。"),
    ("そんな難しい問題、彼に解けるはずがない。", "那么难的题，他不可能做出来。"),
    ("昨日、彼に会ったはずなのに、覚えていない。", "昨天我应该见过他，他却不记得了。"),
 ],
 "ho": [
    "**はずがない**＝「絶対～ない」強い否定推定（不可能）。N2 高頻。",
    "**はず（だ）が／はずなのに**：予期と反対の結果（のに と呼応）。",
    "**はず vs わけ**：はず＝話し手が状況から「推測してそうなるはず」；わけ＝事理から「自然に結論が出る／原因」。",
    "**はずだった**（予定崩れ）：昨日出すはずだったのに、忘れた。（原本该…却…）",
    "**はず vs ようだ**：はず は論理的確信；ようだ は観察・様子からの推定。",
 ],
 "ben": [
    ("～はず", "应该（是那样）", "証拠・論理からの客観的推定"),
    ("～わけ", "难怪／当然", "事理・原因からの自然な結論"),
    ("～べき", "应该（去做）", "道義上の主観的義務"),
    ("～ようだ", "好像", "様子・観察からの推定"),
 ],
 "ren": [
    "彼は毎日練習しているから、勝てる＿＿＿＿だ。→ はず",
    "こんな簡単な問題、君に解けない＿＿＿＿がない。→ はず",
    "昨日、彼に会った＿＿＿＿なのに、覚えていない。→ はず",
    "この手紙は昨日出す＿＿＿＿だった。→ はず",
 ],
},
{
 "file": "わけ_难怪_语法笔记",
 "title": "～わけ（难怪／自然结论／原因）",
 "tag": "名詞性助動詞／理由・結論・強調否定／「难怪・当然・并非」",
 "connect": [
    ("動詞普通形 ＋ わけ", "行くわけ／行ったわけ／行かないわけ"),
    ("い形容詞 ＋ わけ", "寒いわけ"),
    ("な形容詞 ＋ な ＋ わけ", "元気なわけ"),
    ("名詞 ＋ の ＋ わけ", "学生のわけ"),
 ],
 "imi": [
    "**理由・原因**：当たり前の理由から「なるほど」。→ 难怪…／怪不得…",
    "**当然の結論**：事理から自然に導かれる。→ 自然就…／当然",
    "**強調の否定**：〜わけがない／〜わけではない。→ 不可能／并非",
 ],
 "rei": [
    ("日本に10年住んでいたから、日本語が話せるわけだ。", "在日本住了10年，难怪日语说得溜。"),
    ("毎日甘いものを食べているから、太るわけだ。", "每天都吃甜食，当然会胖。"),
    ("彼が怒るのもわけだ。", "他也难怪会生气。"),
    ("私が知っているわけがない。", "我怎么可能知道。"),
    ("嫌いなわけではないが、今は時間がない。", "并不是讨厌，只是现在没时间。"),
 ],
 "ho": [
    "**わけだ**＝事理からの自然な結論・納得（「なるほど、そういうことか」）。",
    "**わけがない**＝「絶対～ない」（不可能）；**わけではない**＝「完全に～というわけではない」（并非／不一定）。",
    "**わけ vs はず**：わけ＝原因・理由から「当然そうなる」；はず＝証拠から「推測してそうなるはず」。",
    "**〜ないわけにはいかない**＝「しなければならない」（不能不／不得不）。",
    "**わけにはいかない**＝「してはいけない」（不可以）。",
 ],
 "ben": [
    ("～わけ", "难怪／当然", "事理・原因からの自然な結論"),
    ("～はず", "应该（是那样）", "証拠からの客観的推定"),
    ("～べき", "应该（去做）", "道義上の主観的義務"),
    ("～わけがない", "不可能", "道理としてありえない"),
    ("～はずがない", "不可能", "証拠から考えてありえない"),
 ],
 "ren": [
    "朝から何も食べていないから、お腹が空く＿＿＿＿だ。→ わけ",
    "彼が知らない＿＿＿＿がない。一緒にいたのだから。→ わけ",
    "嫌いな＿＿＿＿ではないが、今は時間がない。→ わけ",
    "今日は試験があるから、遊ぶ＿＿＿＿にはいかない。→ わけ",
 ],
},
]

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
    L.append("## 1. 接続（怎么接）")
    L.append("")
    L.append("| 形态 | 示例 |")
    L.append("|------|------|")
    for a, b in n["connect"]:
        L.append(f"| {a} | {b} |")
    L.append("")
    if n.get("diagram"):
        L.append(f"![{n['file']}配图](../{n['diagram']})")
        L.append("")
    L.append("---")
    L.append("")
    L.append("## 2. 意味（什么意思）")
    L.append("")
    for s in n["imi"]:
        L.append(f"- {s}")
    L.append("")
    L.append("---")
    L.append("")
    L.append("## 3. 例文（N2 读解／听解语境）")
    L.append("")
    for i, (jp, zh) in enumerate(n["rei"], 1):
        L.append(f"**例{i}：**")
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
    L.append("## 5. 近义・形近辨析（一图清）")
    L.append("")
    L.append("| 詞 | 意思 | 侧重 |")
    L.append("|----|------|------|")
    for a, b, c in n["ben"]:
        L.append(f"| {a} | {b} | {c} |")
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
    add_para(doc, "", size=4)
    if n.get("diagram"):
        img = os.path.join(HERE, n["diagram"])
        p = doc.add_paragraph()
        p.alignment = WD_ALIGN_PARAGRAPH.CENTER
        p.add_run().add_picture(img, width=Inches(5.8))
    add_para(doc, "", size=4)

    # 2 意味
    add_para(doc, "2. 意味（什么意思）", size=13, color=BLUE, bold=True)
    for s in n["imi"]:
        p = doc.add_paragraph(style="List Bullet")
        set_run_font(p.add_run(s), 11, None)
    add_para(doc, "", size=4)

    # 3 例文
    add_para(doc, "3. 例文（N2 读解／听解语境）", size=13, color=BLUE, bold=True)
    for i, (jp, zh) in enumerate(n["rei"], 1):
        p = doc.add_paragraph()
        r = p.add_run(f"例{i}："); set_run_font(r, 11, BLUE, True)
        r = p.add_run(jp); set_run_font(r, 11, None, False, True)
        p = doc.add_paragraph()
        r = p.add_run("訳："); set_run_font(r, 11, GREEN, True)
        r = p.add_run(zh); set_run_font(r, 11, GREEN)
    add_para(doc, "", size=4)

    # 4 法
    add_para(doc, "4. 法（语法要点 · N2 考点）", size=13, color=BLUE, bold=True)
    for s in n["ho"]:
        p = doc.add_paragraph(style="List Number")
        set_run_font(p.add_run(s), 11, AMBER)
    add_para(doc, "", size=4)

    # 5 辨析
    add_para(doc, "5. 近义・形近辨析（一图清）", size=13, color=BLUE, bold=True)
    tbl = doc.add_table(rows=1, cols=3); tbl.style = "Light Grid Accent 1"
    hc = tbl.rows[0].cells
    for i, t in enumerate(["詞", "意思", "侧重"]):
        set_run_font(hc[i].paragraphs[0].add_run(t), 11, BLUE, True)
    for a, b, c in n["ben"]:
        row = tbl.add_row().cells
        set_run_font(row[0].paragraphs[0].add_run(a), 11, None, False, True)
        set_run_font(row[1].paragraphs[0].add_run(b), 11, None)
        set_run_font(row[2].paragraphs[0].add_run(c), 11, None)
    add_para(doc, "", size=4)

    # 6 練習
    add_para(doc, "6. 練習（自检）", size=13, color=BLUE, bold=True)
    for s in n["ren"]:
        p = doc.add_paragraph(style="List Bullet")
        set_run_font(p.add_run(s), 11, None, False, True)
    add_para(doc, "", size=6)
    add_para(doc, f"整理：naginavi · {DATE}", size=9, color=GREY)
    return doc

# ---------------- 输出 ----------------
for n in NOTES:
    md = render_md(n)
    md_path = os.path.join(HERE, "笔记源稿", n["file"] + ".md")
    with open(md_path, "w", encoding="utf-8") as f:
        f.write(md)
    print("MD saved:", md_path)

    doc = render_docx(n)
    docx_path = os.path.join(HERE, n["file"] + ".docx")
    doc.save(docx_path)
    print("DOCX saved:", docx_path)
print("ALL DONE")
