# -*- coding: utf-8 -*-
import os as _os; __file__ = _os.path.join(_os.path.dirname(_os.path.dirname(_os.path.abspath(__file__))), _os.path.basename(__file__))  # relocated: outputs go to parent dir
"""N2语法词本详细笔记生成器：渲染 Markdown + DOCX"""
import os, sys
sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))

from gdata1 import E as E1
from gdata2 import E as E2
from gdata3 import E as E3

ALL = E1 + E2 + E3

# ---------- 校验 ----------
missing = [n for n in range(1, 184) if n not in {e[0] for e in ALL} ]
print("总数:", len(ALL), "| 缺失编号:", missing)

# ---------- Markdown ----------
lines = []
lines.append("# N2 语法词本 · 详细笔记（全 183 条）")
lines.append("")
lines.append("> N2 文法札记 · 薰")
lines.append("> 来源：`PDF文件.pdf`（识日学习日语APP「在学词本」P1–P10，编号 1–183）")
lines.append("> 原词本每条仅一行中文释义，本笔记逐条扩充为：**接続 → 意味 → 例文 → 法（N2考点）→ 辨析**。")
lines.append("> 原词本编号 156–158 所在页为空白页，现已据用户补充完整，共 183 条。")
lines.append("")
lines.append("## 目录（按语义分组）")
lines.append("")

groups = [
    ("时间・先后・时机", [1,2,3,4,5,6,7,8,9,10,11,14,15,16,17,18,19,20,21,22,48,109,179]),
    ("原因・理由・契机", [23,24,25,26,27,28,29,30,34,35,116,117,148,149]),
    ("条件・假设・前提", [31,32,33,36,37,38,39,40,41,42,43,45,46,105]),
    ("转折・对比・让步", [49,50,51,52,53,54,55,56,57,58,59,60,61,62,63,64,65,66,144,165,166]),
    ("限定・范围・程度", [67,68,69,70,71,72,73,74,75,76,89,90,91,92,93,94,98,99,182]),
    ("基准・依据・关联", [77,78,79,80,81,82,83,84,85,95,96,97,100,101,102,103,104,145,120,118,119]),
    ("可能・推量・断定", [106,107,108,110,111,112,113,114,115,160,170,171,172,173,174]),
    ("状态・样态・倾向", [12,13,47,86,87,88,121,122,123,124,125,126,127,128,129,130,131,132,133,134,167,168,169,183]),
    ("并列・添加・程度递进", [135,136,137,138,139,140,141,142,143,151,152]),
    ("评价・感情・其他", [44,66,147,150,153,154,155,156,157,158,159,161,162,163,164,175,176,177,178,180,181]),
]
seen = set()
for gname, nums in groups:
    lines.append(f"- **{gname}**：" + "、".join(str(n) for n in nums))
    seen.update(nums)
un = [e[0] for e in ALL if e[0] not in seen]
if un:
    lines.append("- **其他**：" + "、".join(map(str, un)))
lines.append("")
lines.append("---")
lines.append("")

D = {e[0]: e for e in ALL}
for n in range(1, 184):
    if n not in D:
        continue
    num, jp, cn, st, imi, rei, ho, ben = D[n]
    lines.append(f"## {num}. {jp} —— {cn}")
    lines.append("")
    lines.append(f"**接続**：{st}")
    lines.append("")
    lines.append(f"**意味**：{imi}")
    lines.append("")
    lines.append("**例文**")
    lines.append("")
    for jp_s, zh_s in rei:
        lines.append(f"- {jp_s}")
        lines.append(f"  （{zh_s}）")
    lines.append("")
    lines.append("**法（N2考点）**")
    lines.append("")
    for h in ho:
        lines.append(f"- {h}")
    lines.append("")
    if ben:
        lines.append(f"**辨析**：{ben}")
        lines.append("")
    lines.append("---")
    lines.append("")

lines.append("_整理：naginavi · 2026-09-17_")
md = "\n".join(lines)

md_path = os.path.join(os.path.dirname(os.path.abspath(__file__)), "N2语法词本183条_例句与语法笔记.md")
with open(md_path, "w", encoding="utf-8") as f:
    f.write(md)
print("MD saved:", md_path, len(md), "chars")

# ---------- DOCX ----------
from docx import Document
from docx.shared import Pt, RGBColor
from docx.oxml.ns import qn

EA = "微软雅黑"; JP = "Meiryo"
doc = Document()
style = doc.styles["Normal"]
style.font.name = EA
style.font.size = Pt(11)
style.element.rPr.rFonts.set(qn("w:eastAsia"), EA)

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

def para(text="", size=11, color=None, bold=False, jp=False):
    p = doc.add_paragraph()
    if text:
        r = p.add_run(text)
        set_run_font(r, size, color, bold, jp)
    return p

RED   = RGBColor(0xC0, 0x39, 0x2B)
BLUE  = RGBColor(0x2E, 0x5C, 0x8A)
GREEN = RGBColor(0x55, 0x6B, 0x55)
AMBER = RGBColor(0xB8, 0x7A, 0x00)
GREY  = RGBColor(0x55, 0x55, 0x55)
PURPLE= RGBColor(0x6A, 0x3D, 0x9A)

para("N2 语法词本 · 详细笔记（全 183 条）", size=20, color=RED, bold=True)
para("N2 文法札记 · 薰 ｜ 来源：识日APP「在学词本」P1–P10（编号1–183，156–158已补全）", size=10, color=GREY)
para("每条结构：接続 → 意味 → 例文 → 法（N2考点）→ 辨析", size=10, color=GREY)
para("", size=6)

for n in range(1, 184):
    if n not in D:
        continue
    num, jp, cn, st, imi, rei, ho, ben = D[n]
    # 标题
    p = doc.add_paragraph()
    r = p.add_run(f"{num}. {jp}"); set_run_font(r, 14, RED, True, jp=True)
    r = p.add_run(f" —— {cn}"); set_run_font(r, 12, GREY, True)
    # 接続
    p = doc.add_paragraph()
    r = p.add_run("接続："); set_run_font(r, 11, BLUE, True)
    r = p.add_run(st); set_run_font(r, 11, None, False, jp=True)
    # 意味
    p = doc.add_paragraph()
    r = p.add_run("意味："); set_run_font(r, 11, BLUE, True)
    r = p.add_run(imi); set_run_font(r, 11)
    # 例文
    p = doc.add_paragraph()
    r = p.add_run("例文"); set_run_font(r, 11, BLUE, True)
    for jp_s, zh_s in rei:
        p = doc.add_paragraph()
        r = p.add_run("例："); set_run_font(r, 11, BLUE, True)
        r = p.add_run(jp_s); set_run_font(r, 11, None, False, True)
        p = doc.add_paragraph()
        r = p.add_run("訳："); set_run_font(r, 11, GREEN, True)
        r = p.add_run(zh_s); set_run_font(r, 11, GREEN)
    # 法
    p = doc.add_paragraph()
    r = p.add_run("法（N2考点）"); set_run_font(r, 11, BLUE, True)
    for h in ho:
        p = doc.add_paragraph(style="List Bullet")
        r = p.add_run(h); set_run_font(r, 11, AMBER)
    # 辨析
    if ben:
        p = doc.add_paragraph()
        r = p.add_run("辨析："); set_run_font(r, 11, PURPLE, True)
        r = p.add_run(ben); set_run_font(r, 11, None, False, True)
    doc.add_paragraph()

para("整理：naginavi · 2026-09-17", size=9, color=GREY)

docx_path = os.path.join(os.path.dirname(os.path.abspath(__file__)), "N2语法词本183条_例句与语法笔记.docx")
doc.save(docx_path)
print("DOCX saved:", docx_path)
