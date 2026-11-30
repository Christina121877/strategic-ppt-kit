# -*- coding: utf-8 -*-
"""战略叙事型 PPT · 模版生成器
生成一份 22 页的空白模版（含全部页面骨架 + 占位文字），
打开后直接替换【】内的内容即可使用。

用法：
    python3 build_template.py          # 生成 ../templates/strategic-ppt-template.pptx
"""
import sys, os
sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
from deck_kit_generic import DeckKit, Theme as T, RGBColor, Inches, Pt, MSO_SHAPE, PP_ALIGN, MSO_ANCHOR

HERE = os.path.dirname(os.path.abspath(__file__))
PHOTO_DIR = os.path.join(HERE, "..", "photos")
OUT = os.path.join(HERE, "..", "templates", "strategic-ppt-template.pptx")
os.makedirs(os.path.dirname(OUT), exist_ok=True)
os.makedirs(PHOTO_DIR, exist_ok=True)

k = DeckKit(OUT, asset_dir=PHOTO_DIR)
W, H, I = k.W, k.H, Inches
# 占位图池：12 张中性抽象图，循环使用，保证每页视觉不同
# 换成自己的照片：把 photos/ph01.jpg ... ph12.jpg 替换即可（文件名保持）
_IMG_POOL = [f"ph{i:02d}.jpg" for i in range(1, 13)]
_img_i = 0


def next_img():
    """按页轮换占位图"""
    global _img_i
    p = _IMG_POOL[_img_i % len(_IMG_POOL)]
    _img_i += 1
    return p


def P(s, x, y, w, h, text, size=12, color=None, bold=False, align=PP_ALIGN.LEFT, spacing=1.0):
    """占位文字：统一用【】包裹待替换内容"""
    k.txt(s, x, y, w, h, text, size, color or T.INK, bold, align=align, spacing=spacing)


# =====================================================================
# 01 封面
# =====================================================================
s = k.slide()
k.page_cover(s, next_img(), "【KICKER · 一句话定位】",
             "【主标题 · 8 字以内】",
             "【副标题 · 两行以内，说清做什么、给谁做】",
             "【ENGLISH FOOTER】", "【日期 · 地点】")

# =====================================================================
# 02 执行摘要
# =====================================================================
s = k.slide()
k.pic_fill(s, next_img(), 0, 0, I(7.55), H)
k.rect(s, I(7.55), 0, I(5.78), H, T.NAVY)
k.nav(s, "总览", tag="【品牌名】")
k.txt(s, I(8.05), I(1.10), I(4.8), I(0.4), "执行摘要", 13, T.TEAL, True)
P(s, I(8.05), I(1.58), I(4.9), I(1.5), "【一句话结论\n分两行写】", 26, T.WHITE, True, spacing=1.2)
k.rect(s, I(8.05), I(3.00), I(0.55), I(0.03), T.GOLD)
P(s, I(8.05), I(3.22), I(4.85), I(1.55),
  "【市场判断：一句话】\n【我们凭什么：一句话】\n【怎么做：一句话】\n【结论：一句话】", 10, T.MIST, spacing=1.45)
for i, (v, u, l) in enumerate([("00", "单位", "指标一"), ("0.0", "单位", "指标二"),
                                ("00", "%", "指标三"), ("0", "单位", "指标四")]):
    k.stat(s, I(8.05) + I(1.24) * i, I(4.88), I(1.2), v, u, l, True, T.TEAL, 21)
k.rect(s, I(8.05), I(6.00), I(4.85), I(0.78), T.CARD_DK)
k.rect(s, I(8.05), I(6.00), I(0.035), I(0.78), T.GOLD)
k.txt(s, I(8.28), I(6.12), I(4.5), I(0.58), "【风险提示：首年不盈利等】\n【盈亏平衡时点】", 8.8, T.MIST, spacing=1.3)
k.page_no(s)
k.source(s, "数据来源：【来源一】【来源二】；财务为本方案测算模型")

# =====================================================================
# 03 目录
# =====================================================================
s = k.slide()
k.rect(s, 0, 0, W, H, T.PAPER)
k.pic_fill(s, next_img(), I(7.42), 0, I(5.91), H)
k.nav(s, "", dark=False, bg=T.PAPER)
k.txt(s, I(0.62), I(1.30), I(5.0), I(0.4), "CONTENTS", 10, T.BLUE, True, k.T.EN)
k.txt(s, I(0.62), I(1.72), I(6.4), I(0.6), "汇报结构", 28, T.INK, True)
items = [("01", "【章节一】", "【说明】", "P05-P10"),
         ("02", "【章节二】", "【说明】", "P11-P16"),
         ("03", "【章节三】", "【说明】", "P17-P24"),
         ("04", "【章节四】", "【说明】", "P25-P32"),
         ("05", "【章节五】", "【说明】", "P33-P40"),
         ("06", "【章节六】", "【说明】", "P41-P48")]
for i, (n, t, d, pg) in enumerate(items):
    y = I(2.55) + I(0.62) * i
    k.txt(s, I(0.62), y, I(0.6), I(0.30), n, 12, T.BLUE, True, k.T.EN)
    P(s, I(1.30), y - I(0.02), I(2.3), I(0.30), t, 12.5, T.INK, True)
    P(s, I(3.70), y + I(0.02), I(3.3), I(0.28), d, 8.8, T.SLATE)
    k.txt(s, I(6.30), y + I(0.02), I(1.0), I(0.28), pg, 8.5, T.SLATE, False, k.T.EN, PP_ALIGN.RIGHT)
    k.rect(s, I(0.62), y + I(0.44), I(6.7), I(0.008), T.LINE)
k.page_no(s, dark=False)

# =====================================================================
# 04 关键数字速览
# =====================================================================
s = k.slide()
k.rect(s, 0, 0, W, H, T.PAPER)
k.nav(s, "总览", dark=False, bg=T.PAPER)
k.section(s, "00", "KEY FIGURES", dark=False)
k.txt(s, I(1.85), I(1.02), I(9.0), I(0.85), "10 个数字看懂这件事", 24, T.INK, True)
k.txt(s, I(0.62), I(2.10), I(12.1), I(0.4), "前 5 个是外部环境，后 5 个是自身结果。", 10.5, T.SLATE)
for i in range(10):
    col, row = i % 5, i // 5
    x = I(0.62) + I(2.48) * col
    y = I(2.62) + I(2.10) * row
    k.rect(s, x, y, I(2.28), I(1.86), T.CARD)
    k.rect(s, x, y, I(2.28), I(0.04), T.BLUE if i < 5 else T.GOLD)
    k.txt(s, x + I(0.22), y + I(0.24), I(1.95), I(0.52), "【数值】", 20,
          T.BLUE if i < 5 else T.GOLD, True, k.T.EN)
    k.txt(s, x + I(0.22), y + I(0.78), I(1.95), I(0.24), "【单位】", 9, T.SLATE)
    P(s, x + I(0.22), y + I(1.10), I(1.95), I(0.44), "【说明文字】", 9, T.INK, True, spacing=1.25)
    k.txt(s, x + I(0.22), y + I(1.56), I(1.95), I(0.22), "【来源】", 7.5, T.SLATE)
k.page_no(s, dark=False)

# =====================================================================
# 05 市场：hero + 时间轴 + 指标条
# =====================================================================
s = k.slide()
k.pic_fill(s, next_img(), 0, 0, W, I(4.35))
k.mask(s, 0, I(0.85), W, I(3.0), a1=55, a2=96)
k.nav(s, "市场", tag="【品牌名】")
k.section(s, "01", "MARKET")
P(s, I(0.62), I(1.78), I(7.5), I(1.0), "【市场判断 · 标题】", 26, T.WHITE, True)
P(s, I(0.62), I(3.10), I(6.6), I(0.85), "【两句话说明规模与增速】\n【数据要标来源】", 10.5, T.MIST, spacing=1.4)
k.rect(s, I(7.90), I(1.85), I(4.85), I(2.10), T.CARD_DK)
k.txt(s, I(8.20), I(2.05), I(4.3), I(0.3), "规模与增速", 10, T.TEAL, True)
for i, (v, u, l) in enumerate([("0000", "单位", "指标一"), ("+00", "%", "指标二"), ("+00", "%", "指标三")]):
    k.stat(s, I(8.20) + I(1.58) * i, I(2.45), I(1.5), v, u, l, True, T.TEAL, 21)
k.timeline(s, I(1.1), I(5.28), I(11.1),
           [("20XX", "【值】", "【说明】"), ("20XX", "【值】", "【说明】"),
            ("20XX", "【值】", "【说明】"), ("20XX", "【值】", "【说明】"), ("20XX", "【值】", "【说明】")])
k.metric_bar(s, I(0.55), I(6.34), I(12.23),
             [("▲", "【值】", "【说明】"), ("▲", "【值】", "【说明】"),
              ("◆", "【值】", "【说明】"), ("◆", "【值】", "【说明】"), ("◆", "【值】", "【说明】")])
k.page_no(s)
k.source(s, "数据来源：【来源】")

# =====================================================================
# 06 痛点四卡
# =====================================================================
s = k.slide()
k.rect(s, 0, 0, W, H, T.PAPER)
k.nav(s, "市场", dark=False, bg=T.PAPER)
k.section(s, "01", "PAIN POINTS", dark=False)
P(s, I(1.85), I(1.02), I(7.4), I(0.85), "【核心矛盾 / 分两行】", 24, T.INK, True, spacing=1.2)
P(s, I(0.62), I(2.20), I(7.6), I(0.80), "【一段引用或数据支撑】\n【第二行】", 10.5, T.SLATE, spacing=1.4)
for i in range(4):
    x = I(0.62) + I(3.11) * i
    k.card(s, x, I(3.06), I(2.92), I(1.90), "【痛点标题】", "【两行说明\n第二行】", f"0{i+1}", False, T.BLUE)
k.rect(s, I(0.62), I(5.24), I(12.1), I(1.02), T.CARD)
k.rect(s, I(0.62), I(5.24), I(0.035), I(1.02), T.GOLD)
k.txt(s, I(0.92), I(5.36), I(3.2), I(0.30), "结构性空白", 11.5, T.INK, True)
P(s, I(0.92), I(5.68), I(11.4), I(0.46), "【我们的机会：一句话说清竞争空位在哪】", 9.5, T.SLATE)
k.page_no(s, dark=False)

# =====================================================================
# 07 PEST 四列
# =====================================================================
s = k.slide()
k.rect(s, 0, 0, W, H, T.PAPER)
k.nav(s, "市场", dark=False, bg=T.PAPER)
k.section(s, "01", "PEST", dark=False)
k.txt(s, I(1.85), I(1.02), I(9.0), I(0.85), "PEST：外部环境", 24, T.INK, True)
k.txt(s, I(0.62), I(2.10), I(12.1), I(0.42), "【一句话说清哪两项最关键】", 10.5, T.SLATE)
for i, (t, c) in enumerate([("P 政策", T.GOLD), ("E 经济", T.BLUE), ("S 社会", T.TEAL), ("T 技术", T.TEAL)]):
    x = I(0.62) + I(3.11) * i
    k.rect(s, x, I(2.62), I(2.92), I(2.60), T.CARD)
    k.rect(s, x, I(2.62), I(2.92), I(0.045), c)
    k.txt(s, x + I(0.26), I(2.84), I(2.4), I(0.30), t, 12, T.INK, True)
    P(s, x + I(0.26), I(3.22), I(2.44), I(0.72), "【关键事实 1】\n【关键事实 2】", 8.8, T.SLATE, spacing=1.32)
    k.rect(s, x + I(0.26), I(4.02), I(2.40), I(0.008), T.LINE)
    k.txt(s, x + I(0.26), I(4.12), I(2.44), I(0.24), "对本项目的含义", 7.8, T.SLATE)
    P(s, x + I(0.26), I(4.36), I(2.44), I(0.62), "【一句话】", 8.8, T.INK, True, spacing=1.28)
k.rect(s, I(0.62), I(5.46), I(12.1), I(1.10), T.CARD)
k.rect(s, I(0.62), I(5.46), I(0.035), I(1.10), T.GOLD)
k.txt(s, I(0.92), I(5.58), I(3.0), I(0.28), "综合判断", 10, T.INK, True)
P(s, I(0.92), I(5.90), I(11.4), I(0.56), "【两行结论】\n【第二行】", 9.5, T.SLATE, spacing=1.35)
k.page_no(s, dark=False)

# =====================================================================
# 08 SWOT 四象限
# =====================================================================
s = k.slide()
k.rect(s, 0, 0, W, H, T.PAPER)
k.nav(s, "市场", dark=False, bg=T.PAPER)
k.section(s, "01", "SWOT", dark=False)
k.txt(s, I(1.85), I(1.02), I(9.0), I(0.85), "SWOT：优势与风险", 24, T.INK, True)
k.txt(s, I(0.62), I(2.10), I(12.1), I(0.40), "【一句话点出最该盯的两条】", 10.5, T.SLATE)
quads = [("S 优势", T.TEAL, 0, 0), ("W 劣势", RGBColor(0xD9, 0x53, 0x4F), 1, 0),
         ("O 机会", T.BLUE, 0, 1), ("T 威胁", T.GOLD, 1, 1)]
for title, col, rx, ry in quads:
    x = I(0.62) + I(6.16) * rx
    y = I(2.58) + I(2.02) * ry
    k.rect(s, x, y, I(5.94), I(1.88), T.CARD)
    k.rect(s, x, y, I(5.94), I(0.05), col)
    k.txt(s, x + I(0.26), y + I(0.20), I(2.4), I(0.30), title, 12, col, True)
    for j in range(5):
        P(s, x + I(0.26), y + I(0.56) + I(0.26) * j, I(5.4), I(0.24), "· 【要点】", 8.2, T.SLATE)
k.rect(s, I(0.62), I(6.74), I(12.1), I(0.40), T.SOFT)
k.rect(s, I(0.62), I(6.74), I(0.035), I(0.40), T.BLUE)
P(s, I(0.92), I(6.80), I(11.6), I(0.28), "策略取向：【一句话】", 8.8, T.BLUE, True)
k.page_no(s, dark=False)

# =====================================================================
# 09 五力
# =====================================================================
s = k.slide()
k.pic_fill(s, next_img(), 0, 0, W, H)
k.mask(s, 0, I(0.85), W, I(6.6), a1=45, a2=94)
k.nav(s, "市场", tag="【品牌名】")
k.section(s, "01", "FIVE FORCES")
P(s, I(0.62), I(1.72), I(8.0), I(0.9), "波特五力：【结论】", 24, T.WHITE, True)
P(s, I(0.62), I(2.44), I(7.8), I(0.5), "【一句话说明行业整体与结构性机会】", 10.5, T.MIST)
forces = ["现有竞争", "新进入者", "替代品", "买方议价力", "供方议价力"]
for i, name in enumerate(forces):
    y = I(3.02) + I(0.68) * i
    k.rect(s, I(0.62), y, I(12.1), I(0.60), T.NAVY)
    k.rect(s, I(0.62), y, I(0.035), I(0.60), T.TEAL)
    k.txt(s, I(0.86), y + I(0.06), I(1.6), I(0.26), name, 9.5, T.TEAL, True)
    P(s, I(2.50), y + I(0.06), I(4.6), I(0.26), "【处境一句话】", 8.5, T.WHITE)
    P(s, I(7.20), y + I(0.06), I(5.3), I(0.26), "→ 【对策】", 8.5, T.WHITE, True)
k.rect(s, I(0.62), I(6.58), I(12.1), I(0.44), T.CARD_DK2)
k.rect(s, I(0.62), I(6.58), I(0.035), I(0.44), T.GOLD)
P(s, I(0.92), I(6.68), I(11.6), I(0.30), "结论：【一句话】", 8.8, T.WHITE)
k.page_no(s)

# =====================================================================
# 10 竞争格局 2×2
# =====================================================================
s = k.slide()
k.rect(s, 0, 0, W, H, T.PAPER)
k.nav(s, "市场", dark=False, bg=T.PAPER)
k.section(s, "01", "LANDSCAPE", dark=False)
k.txt(s, I(1.85), I(1.02), I(9.2), I(0.85), "竞争格局：【一句话】", 24, T.INK, True)
k.txt(s, I(0.62), I(2.10), I(12.1), I(0.42), "横轴【变量】，纵轴【变量】。", 10.5, T.SLATE)
ox, oy, mw, mh = I(1.05), I(2.72), I(6.6), I(3.85)
k.rect(s, ox, oy, mw, mh, T.CARD)
k.rect(s, ox + mw/2, oy, I(0.012), mh, T.LINE)
k.rect(s, ox, oy + mh/2, mw, I(0.012), T.LINE)
quad = [("【左上】", "【判断】", "【代表玩家】", T.SLATE, 0.06, 0.10),
        ("【右上】", "【判断】", "【代表玩家】", T.GOLD, 0.56, 0.10),
        ("【左下】", "【判断】", "【代表玩家】", T.SLATE, 0.06, 0.62),
        ("【右下】", "【判断】", "【代表玩家】", RGBColor(0xD9, 0x53, 0x4F), 0.56, 0.62)]
for t, s1, s2, c, rx, ry in quad:
    x = ox + mw * rx; y = oy + mh * ry
    k.txt(s, x, y, I(1.7), I(0.24), t, 8.5, c, True)
    k.txt(s, x, y + I(0.22), I(1.7), I(0.22), s1, 8, c, True)
    k.txt(s, x, y + I(0.42), I(2.0), I(0.40), s2, 7, T.SLATE)
k.rect(s, ox + mw * 0.575, oy + mh * 0.31, I(0.15), I(0.15), T.TEAL, shape=MSO_SHAPE.OVAL)
k.txt(s, ox + mw * 0.575 + I(0.20), oy + mh * 0.30, I(1.5), I(0.22), "我们", 8.5, T.TEAL, True)
k.txt(s, I(8.10), I(2.72), I(4.6), I(0.3), "为什么这块是空的", 11.5, T.INK, True)
for i in range(3):
    y = I(3.14) + I(1.06) * i
    k.rect(s, I(8.10), y, I(4.6), I(0.94), T.CARD)
    k.rect(s, I(8.10), y, I(0.035), I(0.94), T.BLUE)
    k.txt(s, I(8.34), y + I(0.10), I(4.2), I(0.26), f"〇{i+1} 【原因】", 9.5, T.INK, True)
    P(s, I(8.34), y + I(0.38), I(4.2), I(0.50), "【两行说明】", 8, T.SLATE, spacing=1.25)
k.rect(s, I(8.10), I(6.34), I(4.6), I(0.56), T.SOFT)
k.rect(s, I(8.10), I(6.34), I(0.035), I(0.56), T.BLUE)
P(s, I(8.34), I(6.44), I(4.2), I(0.38), "我们的答案：【一句话】", 8.5, T.BLUE, True, spacing=1.2)
k.page_no(s, dark=False)

# =====================================================================
# 11 STP 四卡
# =====================================================================
s = k.slide()
k.pic_fill(s, next_img(), 0, 0, W, I(3.0))
k.mask(s, 0, I(0.85), W, I(2.2), a1=60, a2=96)
k.nav(s, "市场", tag="【品牌名】")
k.section(s, "02", "STP")
P(s, I(0.62), I(1.70), I(9.0), I(0.9), "STP：按【维度】切四层", 23, T.WHITE, True)
P(s, I(0.62), I(2.44), I(8.4), I(0.5), "【为什么这样切】", 10.5, T.MIST)
for i in range(4):
    x = I(0.62) + I(3.11) * i
    c = [T.GOLD, T.TEAL, T.SLATE, T.TEAL][i]
    k.rect(s, x, I(3.16), I(2.92), I(3.10), T.CARD_DK)
    k.rect(s, x, I(3.16), I(2.92), I(0.045), c)
    k.txt(s, x + I(0.26), I(3.38), I(0.5), I(0.36), ["A", "B", "C", "D"][i], 20, c, True, k.T.EN)
    k.txt(s, x + I(0.82), I(3.44), I(2.0), I(0.28), "【客群名】", 11, T.WHITE, True)
    P(s, x + I(0.26), I(3.88), I(2.44), I(0.62), "【画像两行】", 8.2, T.WHITE, spacing=1.3)
    k.rect(s, x + I(0.26), I(4.56), I(2.40), I(0.008), T.DIVIDE)
    k.txt(s, x + I(0.26), I(4.62), I(2.44), I(0.22), "价格锚点", 7.5, T.MIST)
    k.txt(s, x + I(0.26), I(4.84), I(2.44), I(0.24), "【价格】", 9.5, c, True)
    k.txt(s, x + I(0.26), I(5.18), I(2.44), I(0.22), "需求本质", 7.5, T.MIST)
    k.txt(s, x + I(0.26), I(5.40), I(2.44), I(0.26), "【需求】", 9, T.WHITE, True)
k.rect(s, I(0.62), I(6.42), I(12.1), I(0.50), T.CARD_DK2)
k.rect(s, I(0.62), I(6.42), I(0.035), I(0.50), T.GOLD)
P(s, I(0.92), I(6.50), I(11.6), I(0.34), "四层不是并列关系：【一句话】", 9, T.MIST)
k.page_no(s)

# =====================================================================
# 12 三层产品矩阵
# =====================================================================
s = k.slide()
k.pic_fill(s, next_img(), 0, 0, W, I(3.35))
k.mask(s, 0, I(0.85), W, I(2.6), a1=78, a2=97)
k.nav(s, "方案", tag="产品矩阵")
k.section(s, "03", "PRODUCT MATRIX")
P(s, I(0.62), I(1.72), I(9.4), I(0.9), "【几】层【几】线：【一句话】", 25, T.WHITE, True)
P(s, I(0.62), I(2.46), I(8.4), I(0.5), "【一句话说明结构逻辑】", 10.5, T.MIST)
tiers = [("【层一】", "【作用】", "【包含产品】", "占营收 00%", T.GOLD),
         ("【层二】", "【作用】", "【包含产品】", "占营收 00%", T.TEAL),
         ("【层三】", "【作用】", "【包含产品】", "占营收 00%", T.SLATE)]
for i, (t, sub, items, share, c) in enumerate(tiers):
    x = I(0.62) + I(4.11) * i
    k.rect(s, x, I(3.48), I(3.92), I(1.62), T.NAVY if i == 0 else T.CARD_DK)
    k.rect(s, x, I(3.48), I(3.92), I(0.05), c)
    k.txt(s, x + I(0.26), I(3.66), I(2.0), I(0.32), t, 14, c, True)
    k.txt(s, x + I(0.26), I(3.98), I(3.4), I(0.24), sub, 8.5, T.MIST)
    k.txt(s, x + I(0.26), I(4.26), I(3.4), I(0.46), items, 9, T.WHITE, True, spacing=1.3)
    k.txt(s, x + I(0.26), I(4.80), I(3.4), I(0.24), share, 8.5, c, True)
k.txt(s, I(0.62), I(5.24), I(4.2), I(0.24), "收入线明细 · 首年", 9, T.TEAL, True)
k.txt(s, I(2.90), I(5.24), I(6.0), I(0.24), "合计【00.0】万元 · 毛利率【00%】", 8, T.GOLD, True)
for i in range(8):
    col = i // 4; row = i % 4
    x = I(0.62) + I(6.20) * col
    y = I(5.58) + I(0.32) * row
    k.rect(s, x, y, I(5.95), I(0.28), T.CARD_DK2 if i % 2 else T.CARD_DK)
    k.txt(s, x + I(0.14), y + I(0.05), I(2.2), I(0.24), "【收入线】", 8.2, T.WHITE, True)
    k.txt(s, x + I(2.50), y + I(0.05), I(0.8), I(0.24), "【层】", 7.5, T.TEAL)
    k.txt(s, x + I(3.40), y + I(0.05), I(1.1), I(0.24), "0.0", 8.2, T.WHITE, True, k.T.EN, PP_ALIGN.RIGHT)
    k.txt(s, x + I(4.70), y + I(0.05), I(1.0), I(0.24), "00%", 8.2, T.MIST, False, k.T.EN, PP_ALIGN.RIGHT)
k.page_no(s)
k.source(s, "【数据说明】")

# =====================================================================
# 13 方法论四步
# =====================================================================
s = k.slide()
k.pic_fill(s, next_img(), 0, 0, W, I(3.0))
k.mask(s, 0, I(0.85), W, I(2.2), a1=60, a2=96)
k.nav(s, "方案", tag="产品矩阵")
k.section(s, "03", "METHOD")
P(s, I(0.62), I(1.70), I(9.4), I(0.9), "方法论：【名称】", 24, T.WHITE, True)
P(s, I(0.62), I(2.44), I(8.6), I(0.5), "【一句话说清这条方法贯穿哪里】", 10.5, T.MIST)
steps = ["① 【步骤一】", "② 【步骤二】", "③ 【步骤三】", "④ 【步骤四】"]
for i, t in enumerate(steps):
    x = I(0.62) + I(3.11) * i
    k.rect(s, x, I(3.06), I(2.92), I(1.42), T.CARD_DK)
    k.rect(s, x, I(3.06), I(2.92), I(0.05), T.GOLD if i == 1 else T.TEAL)
    k.txt(s, x + I(0.24), I(3.24), I(2.4), I(0.30), t, 11, T.WHITE, True)
    P(s, x + I(0.24), I(3.60), I(2.44), I(0.72), "【步骤说明】", 8.2, T.MIST, spacing=1.3)
    if i < 3:
        k.txt(s, x + I(2.92), I(3.62), I(0.16), I(0.26), "›", 13, T.DIVIDE, False, k.T.EN, PP_ALIGN.CENTER)
k.rect(s, I(0.62), I(4.68), I(6.10), I(2.02), T.CARD)
k.rect(s, I(0.62), I(4.68), I(0.035), I(2.02), T.BLUE)
k.txt(s, I(0.90), I(4.82), I(5.6), I(0.26), "在产品里怎么落地", 9.5, T.BLUE, True)
for i in range(4):
    k.txt(s, I(0.90), I(5.14) + I(0.38) * i, I(1.7), I(0.24), "【环节】", 8.2, T.INK, True)
    k.txt(s, I(2.70), I(5.14) + I(0.38) * i, I(3.9), I(0.24), "【具体动作】", 8, T.SLATE)
k.rect(s, I(6.98), I(4.68), I(5.59), I(2.02), T.NAVY)
k.rect(s, I(6.98), I(4.68), I(5.59), I(0.05), T.GOLD)
k.txt(s, I(7.24), I(4.86), I(5.1), I(0.26), "它解决什么疑虑", 9.5, T.GOLD, True)
P(s, I(7.24), I(5.16), I(5.1), I(0.86), "【一句话】\n【一句话】\n【一句话】", 8.5, T.WHITE, spacing=1.35)
k.rect(s, I(7.24), I(6.10), I(5.06), I(0.006), T.DIVIDE)
P(s, I(7.24), I(6.18), I(5.1), I(0.44), "【收口一句】", 8.2, T.TEAL, True, spacing=1.25)
k.page_no(s)
k.source(s, "【方法出处】")

# =====================================================================
# 14 单产品详情（左卡 + 右流程）
# =====================================================================
s = k.slide()
k.rect(s, 0, 0, W, H, T.PAPER)
k.nav(s, "方案", dark=False, bg=T.PAPER)
k.section(s, "03", "PRODUCT DETAIL", dark=False)
k.txt(s, I(1.85), I(1.02), I(9.4), I(0.85), "【产品名】：【一句话】", 24, T.INK, True)
k.txt(s, I(0.62), I(2.10), I(12.1), I(0.42), "【一句说明它的定位与客户】", 10.5, T.SLATE)
k.txt(s, I(0.62), I(2.72), I(5.8), I(0.30), "为什么它是【层】", 11.5, T.INK, True)
for i in range(4):
    y = I(3.06) + I(0.82) * i
    k.rect(s, I(0.62), y, I(5.80), I(0.70), T.CARD)
    k.rect(s, I(0.62), y, I(0.035), I(0.70), [T.GOLD, T.TEAL, T.TEAL, T.BLUE][i])
    k.txt(s, I(0.88), y + I(0.08), I(1.7), I(0.24), "【理由】", 9, T.INK, True)
    P(s, I(0.88), y + I(0.34), I(5.3), I(0.30), "【说明】", 7.8, T.SLATE, spacing=1.15)
k.rect(s, I(6.72), I(2.72), I(5.85), I(2.26), T.CARD_DK)
k.rect(s, I(6.72), I(2.72), I(5.85), I(0.05), T.GOLD)
k.txt(s, I(7.00), I(2.92), I(5.3), I(0.28), "服务形态（三段式）", 9.5, T.GOLD, True)
for i, t in enumerate(["阶段一", "阶段二", "阶段三"]):
    k.txt(s, I(7.00), I(3.28) + I(0.56) * i, I(0.9), I(0.24), t, 8.5, T.TEAL, True)
    k.txt(s, I(7.90), I(3.28) + I(0.56) * i, I(4.5), I(0.24), "【动作】", 8.2, T.WHITE)
k.rect(s, I(7.00), I(4.98), I(5.3), I(0.006), T.DIVIDE)
k.txt(s, I(7.00), I(5.06), I(5.3), I(0.40), "定价：0000 元\n【规模】", 8.5, T.WHITE, True, spacing=1.3)
k.rect(s, I(6.72), I(5.16), I(5.85), I(1.16), T.CARD)
k.rect(s, I(6.72), I(5.16), I(0.035), I(1.16), RGBColor(0xD9, 0x53, 0x4F))
k.txt(s, I(6.98), I(5.28), I(5.4), I(0.24), "两个必须说清的限制", 9, RGBColor(0xC0, 0x39, 0x2B), True)
P(s, I(6.98), I(5.56), I(5.4), I(0.68), "① 【限制一】\n② 【限制二】", 8.2, T.SLATE, spacing=1.3)
k.rect(s, I(0.62), I(6.52), I(5.80), I(0.44), T.SOFT)
k.txt(s, I(0.88), I(6.60), I(5.4), I(0.28), "首年测算：000 万", 9, T.BLUE, True)
k.page_no(s, dark=False)

# =====================================================================
# 15 漏斗
# =====================================================================
s = k.slide()
k.rect(s, 0, 0, W, H, T.PAPER)
k.nav(s, "商业", dark=False, bg=T.PAPER)
k.section(s, "04", "FUNNEL", dark=False)
k.txt(s, I(1.85), I(1.02), I(9.6), I(0.85), "获客漏斗：【一句话】", 23, T.INK, True)
k.txt(s, I(0.62), I(2.10), I(12.1), I(0.42), "【说明漏斗来源与转化假设】", 10.5, T.SLATE)
funnel = [("【层级一】", "【量】", 1.00, T.BLUE), ("【层级二】", "【量】", 0.52, T.TEAL),
          ("【层级三】", "【量】", 0.36, T.TEAL), ("【层级四】", "【量】", 0.20, T.GOLD)]
for i, (t, v, ratio, c) in enumerate(funnel):
    y = I(2.66) + I(0.58) * i
    w = I(7.4) * ratio
    k.rect(s, I(0.62), y, w, I(0.46), c)
    k.txt(s, I(0.80), y + I(0.04), I(2.6), I(0.22), t, 8.5, T.WHITE, True)
    k.txt(s, I(0.80), y + I(0.24), I(2.6), I(0.18), v, 7.5, T.WHITE)
    k.txt(s, I(0.62) + w + I(0.10), y + I(0.12), I(2.4), I(0.22), "【转化说明】", 7.5, T.SLATE)
k.rect(s, I(8.40), I(2.66), I(4.33), I(2.32), T.CARD_DK)
k.rect(s, I(8.40), I(2.66), I(4.33), I(0.05), T.GOLD)
k.txt(s, I(8.66), I(2.86), I(3.8), I(0.26), "为什么这条路径成立", 9, T.GOLD, True)
for i in range(4):
    k.txt(s, I(8.66), I(3.20) + I(0.36) * i, I(3.9), I(0.26), "· 【要点】", 8, T.WHITE)
k.rect(s, I(0.62), I(5.16), I(12.1), I(1.42), T.NAVY)
k.rect(s, I(0.62), I(5.16), I(0.045), I(1.42), T.GOLD)
k.txt(s, I(0.96), I(5.30), I(3.6), I(0.26), "但要看清它的边界", 9.5, T.GOLD, True)
P(s, I(0.96), I(5.60), I(11.4), I(0.86), "① 【边界一】\n② 【边界二】\n③ 【边界三】", 8.4, T.WHITE, spacing=1.35)
k.page_no(s, dark=False)

# =====================================================================
# 16 单位经济学（双栏）
# =====================================================================
s = k.slide()
k.rect(s, 0, 0, W, H, T.PAPER)
k.nav(s, "商业", dark=False, bg=T.PAPER)
k.section(s, "05", "UNIT ECONOMICS", dark=False)
k.txt(s, I(1.85), I(1.02), I(9.6), I(0.85), "单位经济学：【一句话】", 23, T.INK, True)
k.txt(s, I(0.62), I(2.10), I(12.1), I(0.42), "【说明两个产品为何成本结构不同】", 10.5, T.SLATE)
for side, (title, accent) in enumerate([("【产品 A】", T.GOLD), ("【产品 B】", T.TEAL)]):
    x = I(0.62) + I(6.10) * side
    k.rect(s, x, I(2.66), I(5.85), I(3.30), T.CARD)
    k.rect(s, x, I(2.66), I(5.85), I(0.05), accent)
    k.txt(s, x + I(0.26), I(2.84), I(5.3), I(0.30), title, 11.5, T.INK, True)
    for i in range(6):
        y = I(3.24) + I(0.42) * i
        bold = i >= 4
        k.txt(s, x + I(0.26), y, I(3.2), I(0.26), "【项目】", 8.5 if not bold else 9,
              T.INK if bold else T.SLATE, bold)
        k.txt(s, x + I(3.38), y, I(1.8), I(0.26), "【值】", 9 if not bold else 10,
              accent if bold else T.SLATE, True, align=PP_ALIGN.RIGHT)
        if i in (3,):
            k.rect(s, x + I(0.26), y + I(0.33), I(4.86), I(0.006), T.LINE)
    k.txt(s, x + I(0.26), I(5.56), I(5.3), I(0.26), "【关键结论】", 7.5, T.BLUE, True)
k.rect(s, I(0.62), I(6.12), I(12.1), I(0.56), T.CARD_DK)
k.rect(s, I(0.62), I(6.12), I(0.035), I(0.56), T.GOLD)
P(s, I(0.92), I(6.22), I(11.6), I(0.38), "策略含义：【一句话】", 9, T.MIST)
k.page_no(s, dark=False)
k.source(s, "【成本假设说明】", dark=False)

# =====================================================================
# 17 三情景表
# =====================================================================
s = k.slide()
k.rect(s, 0, 0, W, H, T.PAPER)
k.nav(s, "商业", dark=False, bg=T.PAPER)
k.section(s, "05", "SCENARIOS", dark=False)
k.txt(s, I(1.85), I(1.02), I(9.6), I(0.85), "静态测算：三情景", 24, T.INK, True)
k.txt(s, I(0.62), I(2.10), I(12.1), I(0.42), "【说明情景假设的差异】", 10.5, T.SLATE)
hdrs = ["项目", "保守", "基准", "乐观"]
rows = [[f"【收入线 {i+1}】", "0.0", "0.0", "0.0"] for i in range(6)]
rows += [[("营业收入",), ("0.0",), ("0.0",), ("0.0",)],
         [("毛利率",), ("0%",), ("0%",), ("0%",)],
         ["固定成本", "0.0", "0.0", "0.0"],
         [("经营利润",), ("0.0",), ("0.0",), ("0.0",)],
         [("利润率",), ("0%",), ("0%",), ("0%",)]]
k.table(s, I(0.62), I(2.56), I(12.1), hdrs, rows,
        [I(4.30), I(2.60), I(2.60), I(2.60)], dark=False, rh=I(0.245), hh=I(0.32))
k.rect(s, I(0.62), I(6.30), I(12.1), I(0.52), T.NAVY)
k.rect(s, I(0.62), I(6.30), I(0.035), I(0.52), T.GOLD)
P(s, I(0.92), I(6.40), I(11.6), I(0.36), "结论：【一句话】", 9, T.MIST)
k.page_no(s, dark=False)
k.source(s, "单位：万元。【假设说明】", dark=False)

# =====================================================================
# 18 三年路径
# =====================================================================
s = k.slide()
k.pic_fill(s, next_img(), 0, 0, W, I(3.05))
k.mask(s, 0, I(0.85), W, I(2.25), a1=75, a2=96)
k.nav(s, "商业", tag="【品牌名】")
k.section(s, "06", "DYNAMIC")
P(s, I(1.92), I(1.72), I(9.0), I(0.9), "动态测算：三年路径", 24, T.WHITE, True)
P(s, I(1.92), I(2.44), I(8.2), I(0.5), "每一列由「量 × 价 × 人」推导，不是增长率外推。", 10.5, T.MIST)
yrs = [("20XX 阶段一", "【假设】", "000.0", "+0.0", "+0%", T.TEAL),
       ("20XX 阶段二", "【假设】", "000.0", "+0.0", "+0%", T.TEAL),
       ("20XX 阶段三", "【假设】", "000.0", "+0.0", "+0%", T.GOLD)]
for i, (t, d, r, op, m, a) in enumerate(yrs):
    x = I(0.62) + I(4.11) * i
    k.rect(s, x, I(3.36), I(3.92), I(2.38), T.CARD_DK)
    k.rect(s, x, I(3.36), I(3.92), I(0.045), a)
    k.txt(s, x + I(0.28), I(3.58), I(3.4), I(0.30), t, 12, T.WHITE, True)
    k.txt(s, x + I(0.28), I(3.94), I(3.4), I(0.26), d, 8.5, T.MIST)
    k.rect(s, x + I(0.28), I(4.28), I(3.36), I(0.008), T.DIVIDE)
    for j, (lab, val) in enumerate([("营业收入", r), ("经营利润", op), ("利润率", m)]):
        yy = I(4.42) + I(0.42) * j
        k.txt(s, x + I(0.28), yy + I(0.06), I(1.5), I(0.26), lab, 8.5, T.MIST)
        k.txt(s, x + I(1.95), yy, I(1.70), I(0.34), val, 14 if j == 0 else 15,
              a if j > 0 else T.WHITE, True, k.T.EN, PP_ALIGN.RIGHT)
k.rect(s, I(0.62), I(5.98), I(12.1), I(0.86), T.CARD_DK2)
k.rect(s, I(0.62), I(5.98), I(0.035), I(0.86), T.GOLD)
k.txt(s, I(0.92), I(6.10), I(3.6), I(0.26), "驱动变量", 9.5, T.TEAL, True)
for i in range(6):
    x = I(0.92) + I(1.96) * i
    k.txt(s, x, I(6.42), I(1.8), I(0.22), "【变量】", 8, T.MIST)
    k.txt(s, x, I(6.64), I(1.8), I(0.24), "0→0→0", 9.5, T.WHITE, True)
k.page_no(s)
k.source(s, "【假设说明】")

# =====================================================================
# 19 成本结构 + 敏感性
# =====================================================================
s = k.slide()
k.rect(s, 0, 0, W, H, T.PAPER)
k.nav(s, "商业", dark=False, bg=T.PAPER)
k.section(s, "06", "COST & SENSITIVITY", dark=False)
k.txt(s, I(1.85), I(1.02), I(9.6), I(0.85), "成本结构与敏感性", 24, T.INK, True)
k.txt(s, I(0.62), I(2.10), I(12.1), I(0.42), "左：成本构成。右：关键变量对利润的影响。", 10.5, T.SLATE)
k.txt(s, I(0.62), I(2.64), I(5.4), I(0.28), "成本构成", 11, T.INK, True)
for i, (pct, c) in enumerate([(73, T.BLUE), (18, T.GOLD), (8, T.GOLD)]):
    y = I(3.04) + I(0.44) * i
    k.txt(s, I(0.62), y, I(3.0), I(0.24), "【成本项】", 8.5, T.SLATE)
    k.rect(s, I(3.72), y + I(0.04), I(2.0), I(0.16), T.LINE)
    k.rect(s, I(3.72), y + I(0.04), I(2.0) * pct / 73, I(0.16), c)
    k.txt(s, I(5.84), y, I(0.6), I(0.24), "0.0", 9, T.INK, True, k.T.EN, PP_ALIGN.RIGHT)
    k.txt(s, I(6.46), y, I(0.4), I(0.24), "万", 7.5, T.SLATE)
k.rect(s, I(0.62), I(4.42), I(6.35), I(0.008), T.LINE)
k.txt(s, I(0.62), I(4.54), I(3.0), I(0.26), "合计", 9.5, T.INK, True)
k.txt(s, I(5.18), I(4.50), I(0.62), I(0.30), "000", 12, T.BLUE, True, k.T.EN, PP_ALIGN.RIGHT)
k.rect(s, I(0.62), I(4.94), I(6.35), I(1.44), T.SOFT)
k.rect(s, I(0.62), I(4.94), I(0.035), I(1.44), T.BLUE)
k.txt(s, I(0.90), I(5.06), I(6.0), I(0.24), "一个反直觉的结论", 9, T.BLUE, True)
P(s, I(0.90), I(5.34), I(5.9), I(0.92), "【结论一】\n【结论二】\n【结论三】", 8.2, T.SLATE, spacing=1.32)
k.txt(s, I(7.62), I(2.64), I(5.1), I(0.28), "关键变量敏感性", 11, T.INK, True)
h2 = ["变量", "基准", "悲观", "对利润影响"]
r2 = [[f"【变量 {i+1}】", "—", "—", "−0.0 万"] for i in range(5)]
k.table(s, I(7.62), I(3.04), I(5.11), h2, r2,
        [I(1.50), I(1.05), I(1.05), I(1.45)], dark=False, rh=I(0.34), hh=I(0.36), fs=8.5)
k.rect(s, I(7.62), I(5.18), I(5.11), I(1.44), T.CARD)
k.rect(s, I(7.62), I(5.18), I(0.035), I(1.44), T.GOLD)
k.txt(s, I(7.90), I(5.30), I(4.6), I(0.24), "最敏感的三个变量", 9, T.GOLD, True)
P(s, I(7.90), I(5.58), I(4.62), I(0.96), "① 【变量】\n② 【变量】\n③ 【变量】", 8.5, T.SLATE, spacing=1.35)
k.page_no(s, dark=False)

# =====================================================================
# 20 风险页
# =====================================================================
s = k.slide()
k.rect(s, 0, 0, W, H, T.PAPER)
k.nav(s, "路径", dark=False, bg=T.PAPER)
k.section(s, "07", "RISK", dark=False)
k.txt(s, I(1.85), I(1.02), I(9.6), I(0.85), "【头号风险】：【一句话】", 24, T.INK, True)
k.txt(s, I(0.62), I(2.10), I(12.1), I(0.42), "【为什么这是头号风险】", 10.5, RGBColor(0xC0, 0x39, 0x2B), True)
k.rect(s, I(0.62), I(2.62), I(5.85), I(2.06), T.CARD)
k.rect(s, I(0.62), I(2.62), I(0.045), I(2.06), RGBColor(0xD9, 0x53, 0x4F))
k.txt(s, I(0.92), I(2.78), I(5.2), I(0.26), "当前状态", 9.5, RGBColor(0xC0, 0x39, 0x2B), True)
for i in range(4):
    y = I(3.12) + I(0.38) * i
    k.txt(s, I(0.92), y, I(1.6), I(0.24), "【项】", 8.2, T.SLATE)
    k.txt(s, I(2.60), y, I(3.6), I(0.24), "【现状】", 8.5, T.INK, True)
k.rect(s, I(6.72), I(2.62), I(5.85), I(2.06), T.CARD_DK)
k.rect(s, I(6.72), I(2.62), I(5.85), I(0.05), RGBColor(0xD9, 0x53, 0x4F))
k.txt(s, I(7.00), I(2.80), I(5.3), I(0.26), "三个具体后果", 9.5, RGBColor(0xFF, 0x9F, 0x9A), True)
for i in range(3):
    k.txt(s, I(7.00), I(3.12) + I(0.46) * i, I(5.4), I(0.40), "· 【后果】", 7.8, T.MIST, spacing=1.2)
k.rect(s, I(0.62), I(4.84), I(12.1), I(0.66), T.NAVY)
P(s, I(0.92), I(4.96), I(11.6), I(0.44), "【一句话判断】", 10, T.WHITE, True)
k.txt(s, I(0.62), I(5.64), I(6.0), I(0.26), "建议动作", 9.5, T.INK, True)
for i in range(3):
    x = I(0.62) + I(4.11) * i
    k.rect(s, x, I(5.94), I(3.92), I(0.86), T.CARD)
    k.rect(s, x, I(5.94), I(0.035), I(0.86), [T.GOLD, T.TEAL, T.GOLD][i])
    k.txt(s, x + I(0.22), I(6.02), I(3.5), I(0.24), "【动作】", 9, T.INK, True)
    P(s, x + I(0.22), I(6.28), I(3.5), I(0.44), "【说明】", 7.5, T.SLATE, spacing=1.2)
k.txt(s, I(0.62), I(6.92), I(12.1), I(0.24), "【收口一句】", 8.5, RGBColor(0xC0, 0x39, 0x2B), True)
k.page_no(s, dark=False)

# =====================================================================
# 21 里程碑
# =====================================================================
s = k.slide()
k.pic_fill(s, next_img(), 0, 0, W, I(2.85))
k.mask(s, 0, I(0.85), W, I(2.05), a1=70, a2=96)
k.nav(s, "路径", tag="【品牌名】")
k.section(s, "07", "ROADMAP")
P(s, I(0.62), I(1.68), I(9.6), I(0.9), "里程碑与决策关卡", 23, T.WHITE, True)
P(s, I(0.62), I(2.40), I(8.6), I(0.5), "分段投入，未达关卡即停。", 10.5, T.MIST)
ms = [("S0", "【阶段】", "第 0-0 周", "【动作】", "G0 【标准】"),
      ("S1", "【阶段】", "第 0-0 周", "【动作】", "G1 【标准】"),
      ("S2", "【阶段】", "第 0-0 月", "【动作】", "【标准】"),
      ("S3", "【阶段】", "第 0-0 月", "【动作】", "G3 【标准】")]
for i, (n, t, d, k2, g) in enumerate(ms):
    x = I(0.62) + I(3.11) * i
    k.rect(s, x, I(2.58), I(2.92), I(2.36), T.CARD)
    k.rect(s, x, I(2.58), I(2.92), I(0.045), T.BLUE if i < 2 else T.GOLD)
    k.txt(s, x + I(0.26), I(2.80), I(1.0), I(0.34), n, 18, T.BLUE if i < 2 else T.GOLD, True, k.T.EN)
    k.txt(s, x + I(1.06), I(2.84), I(1.7), I(0.28), t, 11, T.INK, True)
    k.txt(s, x + I(0.26), I(3.22), I(2.4), I(0.24), d, 8.5, T.SLATE)
    k.rect(s, x + I(0.26), I(3.52), I(2.40), I(0.008), T.LINE)
    P(s, x + I(0.26), I(3.64), I(2.44), I(0.56), k2, 8.2, T.SLATE, spacing=1.3)
    k.rect(s, x + I(0.26), I(4.32), I(2.40), I(0.42), T.SOFT)
    k.txt(s, x + I(0.34), I(4.40), I(2.24), I(0.28), g, 7.5, T.BLUE, True)
k.txt(s, I(0.62), I(5.10), I(12.1), I(0.30), "北极星指标：【一句话】", 11.5, T.BLUE, True)
k.txt(s, I(0.62), I(5.42), I(12.1), I(0.26), "【为什么是它】", 8.8, T.SLATE)
k.metric_bar(s, I(0.55), I(5.86), I(12.23),
             [("▲", "≥00", "【指标】"), ("◈", "≥00%", "【指标】"), ("★", "≥00", "【指标】"),
              ("◎", "≥00%", "【指标】"), ("✦", "0", "【指标】")])
k.page_no(s)
k.source(s, "【关卡说明】")

# =====================================================================
# 22 结尾
# =====================================================================
s = k.slide()
k.pic_fill(s, next_img(), 0, 0, W, H)
k.mask(s, 0, I(2.0), W, I(5.5), a1=0, a2=95)
k.nav(s, "", tag="")
P(s, I(0.62), I(3.10), I(11.0), I(1.0), "【收尾金句】", 40, T.WHITE, True)
k.rect(s, I(0.62), I(4.28), I(0.6), I(0.035), T.GOLD)
P(s, I(0.62), I(4.52), I(8.6), I(0.85), "【两行寄语】\n【第二行】", 12.5, T.MIST, spacing=1.4)
k.txt(s, I(0.62), I(6.05), I(9.0), I(0.30), "【ENGLISH FOOTER】", 9, RGBColor(0x9F, 0xB8, 0xBC), False, k.T.EN)
k.txt(s, I(8.4), I(6.02), I(4.3), I(0.40), "【ENGLISH SLOGAN】", 14, T.TEAL_LT, False, k.T.EN, PP_ALIGN.RIGHT)
k.page_no(s)

k.save(OUT)
print("模版已生成：", OUT)
print("共", len(k.prs.slides), "页")
print()
print("使用步骤：")
print("  1. 把任意一张 16:9 照片放到 photos/placeholder.jpg")
print("  2. 打开 PPT，替换所有【】内的占位文字")
print("  3. 按 references/page-patterns.md 调整排版参数")
