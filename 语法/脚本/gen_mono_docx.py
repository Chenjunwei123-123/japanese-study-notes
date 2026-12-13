# -*- coding: utf-8 -*-
import os as _os; __file__ = _os.path.join(_os.path.dirname(_os.path.dirname(_os.path.abspath(__file__))), _os.path.basename(__file__))  # relocated: outputs go to parent dir
# B站视频总结 docx：もの所有句型（BV1hpsnzsEMN）
import os
from docx import Document
from docx.shared import Pt, RGBColor, Inches
from docx.oxml.ns import qn

HERE = os.path.dirname(os.path.abspath(__file__))
OUT_DIR = r"F:\文档\B站视频分析总结"
FIG = os.path.join(OUT_DIR, "もの_句型功能地图.png")
DATE = "2026-11-06"

EA = "微软雅黑"; JP = "Meiryo"
RED    = RGBColor(0xC0, 0x39, 0x2B)
BLUE   = RGBColor(0x2E, 0x5C, 0x8A)
GREEN  = RGBColor(0x55, 0x6B, 0x55)
AMBER  = RGBColor(0xB8, 0x7A, 0x00)
GREY   = RGBColor(0x55, 0x55, 0x55)
PURPLE = RGBColor(0x6A, 0x3D, 0x9A)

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

def add_table(doc, headers, rows, jp_cols=()):
    tbl = doc.add_table(rows=1, cols=len(headers)); tbl.style = "Light Grid Accent 1"
    for i, t in enumerate(headers):
        set_run_font(tbl.rows[0].cells[i].paragraphs[0].add_run(t), 11, BLUE, True)
    for row in rows:
        cells = tbl.add_row().cells
        for i, v in enumerate(row):
            set_run_font(cells[i].paragraphs[0].add_run(v), 11, None, False, jp=i in jp_cols)
    add_para(doc, "", size=4)
    return tbl

doc = Document()
st = doc.styles["Normal"]
st.font.name = EA
st.font.size = Pt(11)
st.element.rPr.rFonts.set(qn("w:eastAsia"), EA)

# 标题 + 视频信息
p = doc.add_paragraph()
r = p.add_run("【一个视频搞定もの所有句型！】总结"); set_run_font(r, 18, RED, True, jp=True)
add_para(doc, "视频：BV1hpsnzsEMN · UP主：日语老师kaka · 时长 7'21\"", size=10, color=GREY)
add_para(doc, "数据（2026-11-06）：播放 8241 · 点赞 456 · 收藏 799 · 弹幕 100 · 评论 22", size=10, color=GREY)
add_para(doc, "整理：naginavi · 2026-11-06（基于视频大纲展开，句型框架取自 UP 主简介）", size=10, color=GREY)
add_para(doc, "", size=6)

# 0 一图总览
add_para(doc, "0. 一图总览", size=13, color=PURPLE, bold=True)
add_para(doc, "视频核心框架一句话：もの＝“东西・道理”的形式名词，按语气分成五大功能——讲道理、表原因、强烈语气、转折、评价假设。", size=11, color=GREY)
if os.path.exists(FIG):
    doc.add_picture(FIG, width=Inches(6.3))
    doc.paragraphs[-1].alignment = 1
add_para(doc, "", size=4)

# 1 五大功能
add_para(doc, "1. 五大功能 × 句型详解", size=13, color=BLUE, bold=True)

add_para(doc, "① 讲道理・感慨", size=11, color=PURPLE, bold=True)
add_table(doc, ["句型", "意思", "例句"], [
    ("ものだ", "世之常理、感慨（人人都如此）", "時が経つのは本当に早いものだ。（时间过得真快啊）"),
    ("ものではない", "道理上不该做", "人の悪口を言うものではない。（不该说人坏话）"),
    ("というものだ", "实在是…、这才叫（强烈主张）", "夢を簡単に諦めるのは惜しいというものだ。"),
], jp_cols=(0, 2))
add_para(doc, "考点：ものだ 有两张脸——①常理（年を取ると、涙もろくなるものだ）②感慨（よく頑張ったものだ）。ものではない 是“道理上不该”，比 ～てはいけない（规则禁止）更委婉。", size=10, color=AMBER)

add_para(doc, "② 表原因・辩解", size=11, color=PURPLE, bold=True)
add_table(doc, ["句型", "意思", "例句"], [
    ("ものだから", "因为…（借口、辩解语气）", "電車が遅れたものだから、遅刻しました。"),
    ("だって～もの", "口语撒娇理由（んだ＋もん）", "だって、怖いんだもん。（人家害怕嘛）"),
], jp_cols=(0, 2))
add_para(doc, "考点：ものだから 带“辩解”色彩，不能接意志・命令・劝诱结尾（✗行くものだから、行こう）。口语缩成「もんで」「もん」。", size=10, color=AMBER)

add_para(doc, "③ 强烈语气", size=11, color=PURPLE, bold=True)
add_table(doc, ["句型", "意思", "例句"], [
    ("ものか", "绝不会…（强烈否定）", "あいつに負けるものか！（绝不会输给他）"),
    ("ものを", "早…就好了（遗憾・责怪）", "早く言えばいいものを。（早点说就好了，却…）"),
], jp_cols=(0, 2))
add_para(doc, "考点：ものか 口语＝もんか，句尾常带感叹号；ものを 句子往往说到一半就停住，“言外之意”是责怪，N2 读解常考这种“话没说完”的语气。", size=10, color=AMBER)

add_para(doc, "④ 转折", size=11, color=PURPLE, bold=True)
add_table(doc, ["句型", "意思", "例句"], [
    ("ものの", "虽然…（但是）", "やると言ったものの、どうすればいいか分からない。"),
], jp_cols=(0, 2))
add_para(doc, "考点：ものの ＝「けれど」的书面版，后句常接消极・没进展的内容；与「とはいうものの」（虽说如此）一起记。", size=10, color=AMBER)

add_para(doc, "⑤ 评价・假设", size=11, color=PURPLE, bold=True)
add_table(doc, ["句型", "意思", "例句"], [
    ("ものがある", "实在令人…、有…之处", "彼の演奏には何か人を感動させるものがある。"),
    ("ものなら", "要是能…的话（实现不了的条件）", "行けるものなら、もう一度若さを取り戻したい。"),
], jp_cols=(0, 2))
add_para(doc, "考点：ものがある 前多接感情・评价词（感動させる・立派だ）；ものなら 前常是可能形・意志形，暗示“实际上办不到”。", size=10, color=AMBER)
add_para(doc, "", size=4)

# 2 もの vs こと
add_para(doc, "2. もの vs こと 判别表（和「こと」笔记连着看）", size=13, color=BLUE, bold=True)
add_table(doc, ["对比", "もの 侧", "こと 侧"], [
    ("①", "ものだ＝世间常理・感慨（人人如此）", "ことだ＝对听话人的忠告（你要去做：早く寝ることだ）"),
    ("②", "ものか＝强烈否定（绝不会）", "ことか＝强烈感叹（多么…啊）"),
    ("③", "ものだから＝借口辩解（电车晚了嘛）", "ことだから＝基于人的性格推断（他肯定会来的）"),
    ("④", "ものの＝转折", "ものなら＝假设（形近勿混！）"),
], jp_cols=(1,))
add_para(doc, "", size=4)

# 3 作业题
add_para(doc, "3. 视频作业题（UP 主留的）", size=13, color=BLUE, bold=True)
p = doc.add_paragraph()
r = p.add_run("彼は「お前なんかに負ける（　）！」と叫んで、必死に戦った。"); set_run_font(r, 11, None, False, True)
add_para(doc, "A. ものだ　B. ものか　C. ものの　D. ものを")
p = doc.add_paragraph()
r = p.add_run("答案：B ものか"); set_run_font(r, 11, GREEN, True)
r = p.add_run("——引号里是喊出来的狠话，“绝不会输给你！”＝强烈否定。"); set_run_font(r, 11, GREEN)
add_para(doc, "", size=4)

# 4 自测
add_para(doc, "4. 自测三连", size=13, color=BLUE, bold=True)
for s in [
    "年を取ると、涙もろくなる＿＿＿＿だ。→ もの（常理）",
    "ちゃんと謝ればいい＿＿＿＿、何も言わないんだから。→ ものを（遗憾责怪）",
    "できる＿＿＿＿なら、もう一度やり直したい。→ もの（办不到的假设）",
    "私が遅刻したのは、電車が来なかった＿＿＿＿だ。→ もの（辩解）",
]:
    p = doc.add_paragraph(style="List Bullet")
    set_run_font(p.add_run(s), 11, None, False, True)
add_para(doc, "", size=6)
add_para(doc, f"整理：naginavi · {DATE}", size=9, color=GREY)

out = os.path.join(OUT_DIR, "2026-11-06_一个视频搞定もの所有句型_BV1hpsnzsEMN.docx")
tmp = out + ".tmp"
doc.save(tmp)
try:
    os.replace(tmp, out)
    print("DOCX saved:", out)
except PermissionError:
    alt = out.replace(".docx", "_新.docx")
    os.replace(tmp, alt)
    print("DOCX target locked, saved as:", alt)
