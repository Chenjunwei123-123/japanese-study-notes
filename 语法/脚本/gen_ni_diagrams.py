# -*- coding: utf-8 -*-
"""に开头 12 语法点概念图 PNG（2x 分辨率，供 docx 嵌入），布局对齐 gen_atte_diagrams.py。"""
import math

from PIL import Image, ImageDraw, ImageFont

S = 2  # 缩放倍率（对应 680x300 的坐标）
W, H = 680 * S, 300 * S
FONT_CN = "C:/Windows/Fonts/msyh.ttc"
FONT_JP = "C:/Windows/Fonts/meiryo.ttc"

img = None
d = None


def canvas():
    global img, d
    img = Image.new("RGB", (W, H), "#FFFFFF")
    d = ImageDraw.Draw(img)


def f(size, jp=False, bold=False):
    path = FONT_JP if jp else FONT_CN
    try:
        return ImageFont.truetype(path, size * S, index=1 if bold else 0)
    except Exception:
        return ImageFont.truetype(path, size * S)


def ltext(x, y, text, size=13, fill="#333", jp=False, bold=False):
    font = f(size, jp, bold)
    box = d.textbbox((0, 0), text, font=font)
    d.text((x * S - box[0], y * S - (box[3] - box[1]) / 2 - box[1]), text, font=font, fill=fill)


def ctext(x, y, text, size=13, fill="#333", jp=False, bold=False):
    font = f(size, jp, bold)
    box = d.textbbox((0, 0), text, font=font)
    tw, th_ = box[2] - box[0], box[3] - box[1]
    d.text((x * S - tw / 2 - box[0], y * S - th_ / 2 - box[1]), text, font=font, fill=fill)


def rrect(x, y, w, h, r, fill, outline, width=1):
    d.rounded_rectangle([x * S, y * S, (x + w) * S, (y + h) * S], radius=r * S,
                        fill=fill, outline=outline, width=max(width, 1) * S)


def line(pts, stroke="#888780", width=1.5):
    d.line([(x * S, y * S) for x, y in pts], fill=stroke, width=int(width * S))


def circle(cx, cy, r, fill, outline, width=2):
    d.ellipse([(cx - r) * S, (cy - r) * S, (cx + r) * S, (cy + r) * S],
              fill=fill, outline=outline, width=width * S)


def arrow(x1, y1, x2, y2, stroke="#888780", width=1.5):
    line([(x1, y1), (x2, y2)], stroke, width)
    ang = math.atan2(y2 - y1, x2 - x1)
    for da in (2.6, -2.6):
        d.line([(x2 * S, y2 * S),
                ((x2 + 8 * math.cos(ang + da)) * S, (y2 + 8 * math.sin(ang + da)) * S)],
               fill=stroke, width=int(width * S))


TEAL, TEAL_T = "#E1F5EE", "#0F6E56"
CORAL, CORAL_T = "#FAECE7", "#993C1D"
BLUE, BLUE_T = "#E6F1FB", "#185FA5"
AMBER, AMBER_T = "#FFF6E5", "#B87A00"

# ================= 1. によって：四大用法地图 =================
canvas()
ltext(40, 28, "～によって／により ＝ 名詞＋によって（＝书面版「で」的强化版）", 15, "#042C53", bold=True)
ltext(40, 54, "一形多义，靠「前后搭配」区分——N2 选项最爱", 12, "#5F5E5A")

rrect(40, 78, 295, 88, 10, TEAL, TEAL_T)
ctext(187, 100, "① 表根据", 13, "#04342C", bold=True)
ctext(187, 122, "後＋違う／異なる／変わる", 12, TEAL_T, jp=True)
ctext(187, 144, "人によって違う（因人而异）", 11, "#5F5E5A")

rrect(345, 78, 295, 88, 10, CORAL, CORAL_T)
ctext(492, 100, "② 表原因 ＝で", 13, "#4A1B0C", bold=True)
ctext(492, 122, "重大な結果を導く", 12, CORAL_T, jp=True)
ctext(492, 144, "地震によって倒れた", 11, "#5F5E5A", jp=True)

rrect(40, 176, 295, 88, 10, BLUE, BLUE_T)
ctext(187, 198, "③ 表方式手段 ＝で", 13, "#042C53", bold=True)
ctext(187, 220, "メールによって連絡する", 12, BLUE_T, jp=True)
ctext(187, 242, "「で」の書面語", 11, "#5F5E5A")

rrect(345, 176, 295, 88, 10, AMBER, AMBER_T)
ctext(492, 198, "④ 表创造者（被动句）", 13, "#4A1B0C", bold=True)
ctext(492, 220, "後＋Ｖ被動態（創造性動作限定）", 11, AMBER_T, jp=True)
ctext(492, 242, "設計された・書かれた", 11, "#5F5E5A", jp=True)

rrect(40, 272, 600, 24, 8, "#FFF6E5", "#B87A00")
ltext(58, 284, "※ によると＝消息来源（传闻）｜によっては＝部分「有的情况会～」", 12, "#8A5A00")
img.save("C:/学习/日语/语法/图片/によって_四大用法地图.png")
print("saved によって")

# ================= 2. にとって：立场评价 =================
canvas()
ltext(40, 28, "～にとって ＝ 站在～的立场上（评价视角）", 15, "#042C53", bold=True)
ltext(40, 54, "前＋人・組織　→　後＋評価・判断の語（書面語も口語も可）", 12, "#5F5E5A")

rrect(55, 100, 240, 110, 14, TEAL, TEAL_T)
ctext(175, 132, "立場の主体", 14, "#04342C", jp=True, bold=True)
ctext(175, 158, "私・彼・学生", 12, TEAL_T, jp=True)
ctext(175, 180, "日本人・会社", 12, TEAL_T, jp=True)
ctext(175, 200, "＝有立场的人/组织", 11, "#5F5E5A")

arrow(305, 155, 385, 155, CORAL_T, 2)
ctext(345, 136, "在~看来", 12, CORAL_T, bold=True)

rrect(390, 100, 250, 110, 14, CORAL, CORAL_T)
ctext(515, 130, "評価・判断の語", 14, "#4A1B0C", jp=True, bold=True)
ctext(515, 154, "大切・大事・難しい", 12, CORAL_T, jp=True)
ctext(515, 176, "無理・うれしい・意味がある", 11, CORAL_T, jp=True)
ctext(515, 198, "＝评价性词语限定", 11, "#5F5E5A")

rrect(40, 228, 600, 32, 8, AMBER, AMBER_T)
ltext(58, 244, "後件＝評価限定：× 具体动作（× 私にとって行きます）", 12, "#8A5A00")
ltext(40, 276, "vs として＝资格身份「作为医生」／vs に対して＝态度指向「对客人礼貌」", 12, "#5F5E5A")
img.save("C:/学习/日语/语法/图片/にとって_立场评价图.png")
print("saved にとって")

# ================= 3. について：话题内容＋高级动词 =================
canvas()
ltext(40, 28, "～について ＝ に関して ＝「关于～」（就话题展开思维活动）", 15, "#042C53", bold=True)
ltext(40, 54, "後＋精神层面的高级动词——N2 听解读解高频", 12, "#5F5E5A")

rrect(45, 100, 230, 110, 14, TEAL, TEAL_T)
ctext(160, 132, "話題の内容", 14, "#04342C", jp=True, bold=True)
ctext(160, 158, "環境問題・進路", 12, TEAL_T, jp=True)
ctext(160, 180, "事故の原因・日本文化", 12, TEAL_T, jp=True)
ctext(160, 200, "＝内容性话题", 11, "#5F5E5A")

arrow(285, 155, 365, 155, BLUE_T, 2)
ctext(325, 136, "について", 12, BLUE_T, jp=True, bold=True)

rrect(370, 92, 270, 126, 14, BLUE, BLUE_T)
ctext(505, 118, "精神层面の動詞", 14, "#042C53", bold=True)
ctext(505, 142, "発表する・討論する・検討する", 12, BLUE_T, jp=True)
ctext(505, 164, "研究する・調べる・考える", 12, BLUE_T, jp=True)
ctext(505, 186, "意見を述べる・相談する", 11, "#5F5E5A", jp=True)

rrect(40, 228, 600, 32, 8, AMBER, AMBER_T)
ltext(58, 244, "に関して＝更书面正式；修饰形「についての／に関する＋名詞」高频", 12, "#8A5A00")
ltext(40, 276, "× 具体动作（× スーパーについて買い物をする）｜vs にとって＝评价立场", 12, "#5F5E5A")
img.save("C:/学习/日语/语法/图片/について_高级动词搭配图.png")
print("saved について")

# ================= 4. に対して：态度与对比 =================
canvas()
ltext(40, 26, "～に対して ＝ ①对～的态度・行为　②与～相对（对比）", 15, "#042C53", bold=True)

ctext(100, 62, "① 态度用法", 12, TEAL_T, bold=True)
rrect(40, 76, 200, 44, 10, TEAL, TEAL_T)
ctext(140, 98, "対象（人・物）", 13, "#04342C", jp=True, bold=True)
arrow(248, 98, 288, 98, TEAL_T, 2)
rrect(292, 76, 300, 44, 10, CORAL, CORAL_T)
ctext(442, 90, "態度の語", 12, "#4A1B0C", jp=True, bold=True)
ctext(442, 108, "優しい・厳しい・感謝する・反対する", 11, CORAL_T, jp=True)

ctext(100, 148, "② 对比用法", 12, BLUE_T, bold=True)
rrect(40, 162, 250, 60, 10, BLUE, BLUE_T)
ctext(165, 184, "前項：兄はおとなしい", 12, "#042C53", jp=True)
ctext(165, 206, "（前项性质 A）", 11, "#5F5E5A")
ctext(320, 192, "↔ 対", 13, CORAL_T, bold=True)
rrect(355, 162, 250, 60, 10, CORAL, CORAL_T)
ctext(480, 184, "後項：弟は活発だ", 12, "#4A1B0C", jp=True)
ctext(480, 206, "（后项性质 B，与 A 相对）", 11, "#5F5E5A")

rrect(40, 240, 600, 26, 8, AMBER, AMBER_T)
ltext(58, 253, "修饰形「～に対する＋名詞」（お客様に対する態度）高频", 12, "#8A5A00")
ltext(40, 280, "vs について＝话题内容｜vs にとって＝评价立场——三个「に」系必分清", 12, "#5F5E5A")
img.save("C:/学习/日语/语法/图片/に対して_态度对比图.png")
print("saved に対して")

# ================= 5. によると：传闻来源 =================
canvas()
ltext(40, 28, "～によると ＝ によれば ＝「据～（报道/显示/说）」", 15, "#042C53", bold=True)
ltext(40, 54, "前＋消息来源　→　後＋传闻句尾（后件必须接传闻！）", 12, "#5F5E5A")

rrect(45, 92, 240, 120, 14, TEAL, TEAL_T)
ctext(165, 118, "消息来源", 14, "#04342C", bold=True)
ctext(165, 142, "天気予報・新聞", 12, TEAL_T, jp=True)
ctext(165, 164, "ニュース・うわさ", 12, TEAL_T, jp=True)
ctext(165, 186, "アンケート調査・本人", 11, "#5F5E5A", jp=True)

arrow(293, 152, 373, 152, BLUE_T, 2)
ctext(333, 133, "によると", 12, BLUE_T, jp=True, bold=True)

rrect(378, 92, 262, 120, 14, CORAL, CORAL_T)
ctext(509, 118, "传闻句尾", 14, "#4A1B0C", bold=True)
ctext(509, 142, "～そうだ", 12, CORAL_T, jp=True)
ctext(509, 164, "～ということだ・～らしい", 11, CORAL_T, jp=True)
ctext(509, 186, "～とのことだ・～だろう", 11, "#5F5E5A", jp=True)

rrect(40, 226, 600, 34, 8, AMBER, AMBER_T)
ltext(58, 243, "※ 後件必須＝伝聞表現！これが送分題の判定点", 12, "#8A5A00", jp=True)
ltext(40, 276, "一字之差：によると＝来源传闻 ｜ によって＝根据·原因·手段·创造者", 12, "#5F5E5A")
img.save("C:/学习/日语/语法/图片/によると_传闻来源图.png")
print("saved によると")

# ================= 6. につれて：渐变同步 =================
canvas()
ltext(40, 26, "～につれて ＝ に従って ＝ に伴って ＝ とともに ＝「随着～」", 14, "#042C53", bold=True)
ltext(40, 52, "前項渐变 → 後項跟着渐变（前后都必须是「渐变词」！）", 12, "#5F5E5A")

rrect(40, 84, 260, 108, 14, TEAL, TEAL_T)
ctext(170, 108, "前項＝漸変", 14, "#04342C", jp=True, bold=True)
ctext(170, 132, "年を取る・時間が経つ", 12, TEAL_T, jp=True)
ctext(170, 154, "経済の発展・技術の進歩", 11, TEAL_T, jp=True)
ctext(170, 176, "（数量・程度・时间在变）", 11, "#5F5E5A")

arrow(310, 138, 380, 138, CORAL_T, 2)
ctext(345, 119, "随之同步", 12, CORAL_T, bold=True)

rrect(385, 84, 255, 108, 14, CORAL, CORAL_T)
ctext(512, 108, "後項＝漸変", 14, "#4A1B0C", jp=True, bold=True)
ctext(512, 132, "体力が落ちる・値段が上がる", 11, CORAL_T, jp=True)
ctext(512, 154, "便利になる・自然が減る", 11, CORAL_T, jp=True)
ctext(512, 176, "（跟着变的程度词）", 11, "#5F5E5A")

rrect(40, 210, 600, 34, 8, AMBER, AMBER_T)
ltext(58, 227, "※ 前後両方「漸変」必須：× 学校に行くにつれて友達が増えた", 12, "#8A5A00", jp=True)
ltext(40, 272, "に伴って最书面／に従って另有「遵从」义（先生の指示に従って）", 12, "#5F5E5A")
img.save("C:/学习/日语/语法/图片/につれて_渐变同步图.png")
print("saved につれて")

# ================= 7. に加えて：递进叠加 =================
canvas()
ltext(40, 28, "～に加えて ＝「在～之上再加上」＝ 不仅…而且…", 15, "#042C53", bold=True)
ltext(40, 54, "前后同类并列叠加（同好同坏），书面感强", 12, "#5F5E5A")

rrect(45, 92, 220, 58, 10, TEAL, TEAL_T)
ctext(155, 116, "項Ａ：大雨", 13, "#04342C", jp=True, bold=True)
ctext(155, 136, "（叠加的底）", 11, "#5F5E5A")

ctext(290, 121, "＋", 20, CORAL_T, bold=True)

rrect(315, 92, 220, 58, 10, CORAL, CORAL_T)
ctext(425, 116, "項Ｂ：強風", 13, "#4A1B0C", jp=True, bold=True)
ctext(425, 136, "（に加えて 再加上）", 11, "#5F5E5A")

arrow(545, 121, 575, 121, BLUE_T, 2)
rrect(580, 92, 60, 58, 10, BLUE, BLUE_T)
ctext(610, 121, "外出", 12, "#042C53", jp=True, bold=True)
ctext(610, 136, "不能", 11, "#042C53")

rrect(40, 176, 600, 44, 10, BLUE, BLUE_T)
ctext(340, 192, "彼は英語に加えて、フランス語も話せる。", 13, "#042C53", jp=True)
ctext(340, 210, "同义替换：～上に／～ばかりでなく～も／それに（口语）", 11, "#5F5E5A")

rrect(40, 236, 600, 26, 8, AMBER, AMBER_T)
ltext(58, 249, "※ 音近形近：に加えて（追加）≠ に換えて（替换）——N2 选项陷阱", 12, "#8A5A00")
ltext(40, 278, "前后项性质同类：好事叠好事、坏事叠坏事", 12, "#5F5E5A")
img.save("C:/学习/日语/语法/图片/に加えて_递进叠加图.png")
print("saved に加えて")

# ================= 8. にもかかわらず：预期反转 =================
canvas()
ltext(40, 26, "～にもかかわらず ＝「尽管～却～」（＝のに 的书面硬版）", 15, "#042C53", bold=True)
ltext(40, 52, "前項本该导致某种结果 → 後項偏偏相反", 12, "#5F5E5A")

rrect(40, 84, 230, 110, 14, TEAL, TEAL_T)
ctext(155, 110, "前項＝预期因素", 13, "#04342C", bold=True)
ctext(155, 134, "値段が高い", 12, TEAL_T, jp=True)
ctext(155, 156, "薬を飲んだ", 12, TEAL_T, jp=True)
ctext(155, 178, "（按常理应有结果 X）", 11, "#5F5E5A")

arrow(278, 118, 348, 118, "#888780", 1.5)
ctext(313, 100, "预期", 11, "#5F5E5A")
rrect(352, 96, 240, 44, 10, "#F2F2F0", "#888780")
ctext(472, 112, "应有结果：売れない", 12, "#777777")
ctext(472, 128, "（被推翻 ✗）", 11, "#888780")

arrow(278, 160, 348, 160, CORAL_T, 2)
ctext(313, 142, "实际", 11, CORAL_T, bold=True)
rrect(352, 138, 240, 56, 10, CORAL, CORAL_T)
ctext(472, 158, "実際：よく売れている", 12, "#4A1B0C", jp=True, bold=True)
ctext(472, 178, "（与预期相反的後項）", 11, "#5F5E5A")

rrect(40, 210, 600, 32, 8, AMBER, AMBER_T)
ltext(58, 226, "※ にもかかわらず（转折）≠ にかかわらず（无条件）——一字之差必考", 12, "#8A5A00")
ltext(40, 272, "也可作接续词单独开头：政府は宣言した。にもかかわらず、消費は伸びない。", 12, "#5F5E5A")
img.save("C:/学习/日语/语法/图片/にもかかわらず_预期反转图.png")
print("saved にもかかわらず")

# ================= 9. にかかわらず：无条件排除 =================
canvas()
ltext(40, 26, "～にかかわらず ＝「无论～都～」（前項如何都不影响後項）", 15, "#042C53", bold=True)
ltext(40, 52, "前項＝对立成对的词（有無・賛否・昼夜…）", 12, "#5F5E5A")

rrect(40, 84, 260, 120, 14, TEAL, TEAL_T)
ctext(170, 108, "対立語のペア", 13, "#04342C", jp=True, bold=True)
ctext(170, 132, "晴雨・昼夜・有無", 12, TEAL_T, jp=True)
ctext(170, 154, "男女・賛成／反対", 12, TEAL_T, jp=True)
ctext(170, 176, "経験の有無・国籍", 11, "#5F5E5A", jp=True)
ctext(170, 196, "（两两对立，任选其一）", 10, "#5F5E5A")

arrow(308, 108, 378, 108, BLUE_T, 1.5)
arrow(308, 144, 378, 144, BLUE_T, 1.5)
arrow(308, 180, 378, 180, BLUE_T, 1.5)
ctext(343, 96, "都一样", 11, BLUE_T, bold=True)

rrect(383, 108, 257, 76, 14, CORAL, CORAL_T)
ctext(512, 134, "後項＝不変", 14, "#4A1B0C", jp=True, bold=True)
ctext(512, 158, "試合は行われる・応募できる", 11, CORAL_T, jp=True)
ctext(512, 176, "（结果完全不受影响）", 10, "#5F5E5A")

rrect(40, 220, 600, 32, 8, AMBER, AMBER_T)
ltext(58, 236, "＝ を問わず（更硬书面）／は関係なく（口语）", 12, "#8A5A00")
ltext(40, 272, "× 单方向词不能用（× 雨天にかかわらず → 用「でも」）", 12, "#5F5E5A")
img.save("C:/学习/日语/语法/图片/にかかわらず_无条件排除图.png")
print("saved にかかわらず")

# ================= 10. に決まっている：必定断定 =================
canvas()
ltext(40, 28, "～に決まっている ＝「一定是～」（说话人的强断定）", 15, "#042C53", bold=True)
ltext(40, 54, "有把握的主观断言，语气冲、口语高频", 12, "#5F5E5A")

rrect(40, 92, 240, 110, 14, TEAL, TEAL_T)
ctext(160, 118, "判断的材料", 13, "#04342C", bold=True)
ctext(160, 142, "そんなうまい話", 12, TEAL_T, jp=True)
ctext(160, 164, "こんな夜遅く", 12, TEAL_T, jp=True)
ctext(160, 186, "（眼前的明显事实）", 11, "#5F5E5A")

arrow(288, 147, 368, 147, CORAL_T, 2.5)
ctext(328, 128, "断定", 12, CORAL_T, bold=True)

rrect(373, 92, 267, 110, 14, CORAL, CORAL_T)
ctext(507, 118, "必ず～だ", 14, "#4A1B0C", bold=True)
ctext(507, 142, "うそに決まっている", 12, CORAL_T, jp=True)
ctext(507, 164, "帰っているに決まっている", 11, CORAL_T, jp=True)
ctext(507, 186, "（100% 断言）", 11, "#5F5E5A")

rrect(40, 216, 600, 30, 8, BLUE, BLUE_T)
ltext(58, 231, "vs はずだ＝有依据的合理推断（冷静）｜に決まっている＝主观强断（冲）", 12, "#042C53")
rrect(40, 254, 600, 30, 8, AMBER, AMBER_T)
ltext(58, 269, "口語「～に決まっているじゃないか」＝责备语气：働けばいいに決まっているじゃないか", 11, "#8A5A00")
img.save("C:/学习/日语/语法/图片/に決まっている_必定断定图.png")
print("saved に決まっている")

# ================= 11. において：场所与领域 =================
canvas()
ltext(40, 26, "～において ＝「で」的书面版 ＝ ①场所+大事件　②领域限定", 14, "#042C53", bold=True)

ctext(100, 62, "① 场所・动态大事件", 12, TEAL_T, bold=True)
rrect(40, 76, 270, 76, 12, TEAL, TEAL_T)
ctext(175, 98, "式典は市民会館において", 12, "#04342C", jp=True)
ctext(175, 120, "行われた", 12, TEAL_T, jp=True)
ctext(175, 140, "（正式活动・大事件）", 10, "#5F5E5A")

ctext(460, 62, "② 领域・范围限定", 12, BLUE_T, bold=True)
rrect(370, 76, 270, 76, 12, BLUE, BLUE_T)
ctext(505, 98, "現代社会において", 12, "#042C53", jp=True)
ctext(505, 120, "コンピューターは不可欠だ", 11, BLUE_T, jp=True)
ctext(505, 140, "（某领域之内）", 10, "#5F5E5A")

rrect(40, 168, 600, 42, 10, BLUE, BLUE_T)
ctext(340, 183, "修饰形「～における＋名詞」：会議における彼の発言", 13, "#042C53")
ctext(340, 200, "演讲・报告・作文高频", 11, "#5F5E5A")

rrect(40, 224, 600, 30, 8, AMBER, AMBER_T)
ltext(58, 239, "vs にあって：において＝只是坐标「在～」；にあって＝强调身处其中受环境影响", 12, "#8A5A00")
ltext(40, 272, "口语直接换「で」；「にて」＝通知・告知用语（募集は下記にて）", 12, "#5F5E5A")
img.save("C:/学习/日语/语法/图片/において_场所领域坐标图.png")
print("saved において")

# ================= 12. にかけて：能力与范围 =================
canvas()
ltext(40, 24, "～（から～）にかけて ＝ ①某方面（能力自慢）　②从～到～（有中断）", 13, "#042C53", bold=True)

ctext(110, 58, "① 能力评价", 12, TEAL_T, bold=True)
rrect(40, 70, 280, 64, 12, TEAL, TEAL_T)
ctext(180, 90, "（Ｎ）にかけては＋褒め言葉", 12, "#04342C", jp=True)
ctext(180, 112, "彼は数学にかけては一番だ", 11, TEAL_T, jp=True)

ctext(110, 154, "② 时间/空间范围", 12, BLUE_T, bold=True)
line([(60, 190), (250, 190)], BLUE_T, 2)
circle(60, 190, 5, BLUE_T, BLUE_T, 2)
circle(250, 190, 5, BLUE_T, BLUE_T, 2)
line([(155, 182), (163, 198)], BLUE_T, 1.5)
line([(165, 182), (173, 198)], BLUE_T, 1.5)
ctext(100, 210, "夏", 12, BLUE_T, jp=True)
ctext(210, 210, "秋", 12, BLUE_T, jp=True)
ctext(155, 172, "から～にかけて", 11, BLUE_T, jp=True, bold=True)
ctext(155, 228, "（有中断：不连续）", 10, "#5F5E5A")

line([(370, 190), (620, 190)], CORAL_T, 2)
circle(370, 190, 5, CORAL_T, CORAL_T, 2)
circle(620, 190, 5, CORAL_T, CORAL_T, 2)
ctext(410, 210, "9時", 12, CORAL_T, jp=True)
ctext(580, 210, "17時", 12, CORAL_T, jp=True)
ctext(495, 172, "から～まで", 11, CORAL_T, jp=True, bold=True)
ctext(495, 228, "（无中断：全程连续）", 10, "#5F5E5A")

rrect(40, 254, 600, 28, 8, AMBER, AMBER_T)
ltext(58, 268, "※ から～にかけて＝有中断 ｜ から～まで＝无中断——N2 必考对比", 12, "#8A5A00")
img.save("C:/学习/日语/语法/图片/にかけて_范围能力图.png")
print("saved にかけて")
