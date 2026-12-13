# -*- coding: utf-8 -*-
"""把 15 张新概念图嵌入对应 docx（「1. 接続」前，宽 5.8in，已嵌则跳过）＋ md 源稿补插图链接。"""
import os
import re

from docx import Document
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.shared import Inches

BASE = "C:/学习/日语/语法"
SRC = os.path.join(BASE, "笔记源稿")

ITEMS = [
    ("かねる・かねない_做不到与弄不好会_语法笔记", "かねるかねない_拒绝与警告对比图.png"),
    ("からには_既然就_语法笔记", "からには_既定事实义务图.png"),
    ("ざるを得ない_不得不_语法笔记", "ざるを得ない_双重否定结构图.png"),
    ("すぎる_过于太过_语法笔记", "すぎる_程度越界图.png"),
    ("ずつ_等量分配_语法笔记", "ずつ_等量分配图.png"),
    ("なり_五形态用法_语法笔记", "なり_五形态地图.png"),
    ("に応じる・に応える_顺应与回应_语法笔记", "に応じるに応える_机械感情对比图.png"),
    ("まま_保持原样_语法笔记", "まま_状态固定图.png"),
    ("もしも・かもしれない_万一也说不定_语法笔记", "もしもかもしれない_确信度阶梯图.png"),
    ("ものなら_如果的话_语法笔记", "ものなら_愿望警告双通道.png"),
    ("出る・出かける・出す_离开外出与拿出_语法笔记", "出る出かける出す_自他分工图.png"),
    ("明け方・夜明け・暁・払暁_天亮词汇辨析_语法笔记", "明け方系_黎明时间轴图.png"),
    ("末に_历经之后最终_语法笔记", "末に_过程结果图.png"),
    ("複合動詞词尾_抜く・直す・出す・かける等_语法笔记", "複合動詞词尾_四大功能分区图.png"),
    ("関わる_涉及无关尽管辨析_语法笔记", "関わる_四形一张图.png"),
]

for stem, png in ITEMS:
    # ---------- docx ----------
    docx_path = os.path.join(BASE, stem + ".docx")
    doc = Document(docx_path)
    if doc.inline_shapes:
        print("docx already has image, skip:", stem)
    else:
        m = re.search(r"^1[.．]\s", "", re.IGNORECASE)  # placeholder, real match below
        idx = None
        for i, p in enumerate(doc.paragraphs):
            if re.match(r"^1[.．]", p.text.strip()):
                idx = i
                break
        if idx is None:
            print("!! no '1.' heading found in", stem)
        else:
            p = doc.add_paragraph()
            p.alignment = WD_ALIGN_PARAGRAPH.CENTER
            p.add_run().add_picture(os.path.join(BASE, "图片", png), width=Inches(5.8))
            doc.paragraphs[idx]._p.addprevious(p._p)
            doc.save(docx_path)
            print("docx embedded:", stem)

    # ---------- md ----------
    md_path = os.path.join(SRC, stem + ".md")
    with open(md_path, encoding="utf-8") as fh:
        md = fh.read()
    if "![概念图]" in md or png in md:
        print("md already has image link, skip:", stem)
        continue
    ins = "\n![概念图](../图片/" + png + ")\n"
    pos_h2 = md.find("\n## ")
    pos_hr = md.find("\n---")
    if pos_hr != -1 and (pos_h2 == -1 or pos_hr < pos_h2):
        md = md[:pos_hr] + ins + md[pos_hr:]
    elif pos_h2 != -1:
        md = md[:pos_h2] + ins + "\n" + md[pos_h2:]
    else:
        md += ins
    with open(md_path, "w", encoding="utf-8") as fh:
        fh.write(md)
    print("md updated:", stem)

print("ALL DONE")
