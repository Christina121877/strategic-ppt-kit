# -*- coding: utf-8 -*-
"""战略叙事型 PPT 设计系统 · 通用版（脱敏）
================================================

零业务内容：只有版式、配色、组件与照片处理规则，可对外分发。

依赖：python-pptx, Pillow
用法：
    from deck_kit_generic import DeckKit, Theme
    k = DeckKit("out.pptx", asset_dir="photos")
    s = k.slide()
    k.page_cover(s, "hero.jpg", "KICKER", "标题", "副标题", "左页脚", "右页脚")

字体说明（重要）：
    中文默认 "Hiragino Sans GB" —— macOS 自带且被 LibreOffice 正确渲染。
    不要用 "PingFang SC"：在无该字体的渲染器（如 LibreOffice）中会被替换为
    楷体/书法体，导致正文不可读。Windows 环境可改为 "Microsoft YaHei"。
"""
import os
from pptx import Presentation
from pptx.util import Inches, Pt
from pptx.dml.color import RGBColor
from pptx.enum.text import PP_ALIGN, MSO_ANCHOR
from pptx.enum.shapes import MSO_SHAPE
from pptx.oxml.ns import qn
from PIL import Image


class Theme:
    """配色主题。默认「深蓝海风」。"""
    NAVY      = RGBColor(0x0B, 0x3A, 0x4A)
    NAVY_DEEP = RGBColor(0x06, 0x27, 0x34)
    TEAL      = RGBColor(0x3F, 0xBF, 0xB0)
    TEAL_LT   = RGBColor(0x7F, 0xE3, 0xD8)
    GOLD      = RGBColor(0xE8, 0xB9, 0x23)
    WHITE     = RGBColor(0xFF, 0xFF, 0xFF)
    MIST      = RGBColor(0xBF, 0xE3, 0xE6)
    PAPER     = RGBColor(0xF5, 0xF8, 0xFC)
    INK       = RGBColor(0x12, 0x23, 0x3A)
    SLATE     = RGBColor(0x5A, 0x6B, 0x7F)
    SLATE_DK  = RGBColor(0x3E, 0x4E, 0x60)
    CARD      = RGBColor(0xFF, 0xFF, 0xFF)
    LINE      = RGBColor(0xE3, 0xEC, 0xF6)
    BLUE      = RGBColor(0x0B, 0x6F, 0xD4)
    CARD_DK   = RGBColor(0x0F, 0x33, 0x40)
    CARD_DK2  = RGBColor(0x14, 0x3F, 0x4C)
    DIVIDE    = RGBColor(0x2A, 0x55, 0x63)
    SOFT      = RGBColor(0xEC, 0xF3, 0xFA)
    RED       = RGBColor(0xD9, 0x53, 0x4F)

    CN = "Hiragino Sans GB"
    EN = "Helvetica Neue"


class ThemeWarm(Theme):
    """暖金变体：消费 / 餐饮 / 生活方式。"""
    NAVY      = RGBColor(0x1E, 0x1A, 0x16)
    NAVY_DEEP = RGBColor(0x12, 0x10, 0x0E)
    TEAL      = RGBColor(0xE8, 0xB9, 0x23)
    TEAL_LT   = RGBColor(0xF5, 0xC8, 0x42)
    GOLD      = RGBColor(0xF5, 0xC8, 0x42)
    MIST      = RGBColor(0xB8, 0xB0, 0xA5)
    CARD_DK   = RGBColor(0x26, 0x21, 0x1C)
    CARD_DK2  = RGBColor(0x2E, 0x28, 0x22)
    DIVIDE    = RGBColor(0x4A, 0x40, 0x36)


def _set_ea(run, font):
    """设置东亚字体（a:ea / a:cs），必须成对设置否则中文回退。"""
    rPr = run._r.get_or_add_rPr()
    for tag in ("a:ea", "a:cs"):
        el = rPr.find(qn(tag))
        if el is None:
            el = rPr.makeelement(qn(tag), {})
            rPr.append(el)
        el.set("typeface", font)


class DeckKit:
    """PPT 生成工具箱：所有组件方法接收 slide 作为第一个参数。"""

    def __init__(self, out_path="out.pptx", width_in=13.333, height_in=7.5,
                 asset_dir=".", theme=Theme):
        self.prs = Presentation()
        self.prs.slide_width = Inches(width_in)
        self.prs.slide_height = Inches(height_in)
        self.W = Inches(width_in)
        self.H = Inches(height_in)
        self.blank = self.prs.slide_layouts[6]
        self.asset_dir = asset_dir
        self.out = out_path
        self.T = theme
        self.CN = theme.CN
        self.page = 0

    # ---------------- 基础 ----------------
    def slide(self):
        self.page += 1
        return self.prs.slides.add_slide(self.blank)

    def save(self, path=None):
        self.prs.save(path or self.out)

    def rect(self, s, x, y, w, h, fill=None, line=None, lw=1.0,
             shape=MSO_SHAPE.RECTANGLE):
        sp = s.shapes.add_shape(shape, x, y, w, h)
        if fill is None:
            sp.fill.background()
        else:
            sp.fill.solid(); sp.fill.fore_color.rgb = fill
        if line is None:
            sp.line.fill.background()
        else:
            sp.line.color.rgb = line; sp.line.width = Pt(lw)
        sp.shadow.inherit = False
        return sp

    def txt(self, s, x, y, w, h, text, size=14, color=None, bold=False,
            font=None, align=PP_ALIGN.LEFT, anchor=MSO_ANCHOR.TOP,
            spacing=1.0, space_after=0):
        T = self.T
        color = color if color is not None else T.WHITE
        font = font or self.CN
        tb = s.shapes.add_textbox(x, y, w, h)
        tb.shadow.inherit = False
        tf = tb.text_frame
        tf.word_wrap = True
        tf.vertical_anchor = anchor
        tf.margin_left = tf.margin_right = tf.margin_top = tf.margin_bottom = 0
        for i, ln in enumerate(text.split("\n")):
            p = tf.paragraphs[0] if i == 0 else tf.add_paragraph()
            p.alignment = align
            p.line_spacing = spacing
            if space_after:
                p.space_after = Pt(space_after)
            r = p.add_run(); r.text = ln
            r.font.size = Pt(size); r.font.bold = bold
            r.font.color.rgb = color; r.font.name = font
            _set_ea(r, font)
        return tb

    def pic(self, s, name, x, y, w, h, crop=None):
        path = name if os.path.isabs(name) else os.path.join(self.asset_dir, name)
        if not os.path.exists(path):
            return None
        p = s.shapes.add_picture(path, x, y, w, h)
        if crop:
            l, t2, r, b = crop
            p.crop_left, p.crop_top, p.crop_right, p.crop_bottom = l, t2, r, b
        return p

    def pic_fill(self, s, name, x, y, w, h):
        """等比裁切填满目标框（不拉伸）。"""
        path = name if os.path.isabs(name) else os.path.join(self.asset_dir, name)
        if not os.path.exists(path):
            return None
        iw, ih = Image.open(path).size
        box_ar, img_ar = w / h, iw / ih
        p = s.shapes.add_picture(path, x, y, w, h)
        if img_ar > box_ar:
            keep = box_ar / img_ar; c = (1 - keep) / 2
            p.crop_left = p.crop_right = c
        else:
            keep = img_ar / box_ar; c = (1 - keep) / 2
            p.crop_top = p.crop_bottom = c
        return p

    def mask(self, s, x, y, w, h, color=None, a1=0, a2=88):
        """渐变遮罩：压暗照片，保证文字对比度。a1/a2 为两端不透明度百分比。"""
        T = self.T
        color = color or T.NAVY_DEEP
        sp = s.shapes.add_shape(MSO_SHAPE.RECTANGLE, x, y, w, h)
        sp.line.fill.background(); sp.shadow.inherit = False
        sp.fill.gradient()
        stops = sp.fill.gradient_stops
        stops[0].color.rgb = color; stops[0].position = 0.0
        stops[1].color.rgb = color; stops[1].position = 1.0
        sp.fill.gradient_angle = 90
        for st, a in zip(stops, (a1, a2)):
            srgb = st._element.find(qn("a:srgbClr"))
            if srgb is not None:
                srgb.append(srgb.makeelement(qn("a:alpha"), {"val": str(int(a * 1000))}))
        return sp

    # ---------------- 组件 ----------------
    def nav(self, s, current="", dark=True, tag="", bg=None,
            tabs=("总览", "市场", "方案", "资源", "商业", "路径")):
        T = self.T
        y = Inches(0.30)
        if bg is not None:
            self.rect(s, 0, 0, self.W, Inches(0.92), bg)
        elif dark:
            self.mask(s, 0, 0, self.W, Inches(1.05), T.NAVY_DEEP, 62, 0)
        self.rect(s, Inches(0.55), y, Inches(0.34), Inches(0.34),
                  T.TEAL if dark else T.BLUE, shape=MSO_SHAPE.OVAL)
        if tag:
            self.txt(s, Inches(0.98), y + Inches(0.02), Inches(3.2), Inches(0.30),
                     tag, 11, T.WHITE if dark else T.INK, True)
        x = Inches(4.55)
        for lb in tabs:
            if lb == current:
                self.rect(s, x, y - Inches(0.03), Inches(0.80), Inches(0.40),
                          T.WHITE if dark else T.INK,
                          shape=MSO_SHAPE.ROUNDED_RECTANGLE)
                self.txt(s, x, y + Inches(0.04), Inches(0.80), Inches(0.26), lb, 10,
                         T.NAVY if dark else T.WHITE, True, align=PP_ALIGN.CENTER)
            else:
                self.txt(s, x, y + Inches(0.04), Inches(0.80), Inches(0.26), lb, 10,
                         T.MIST if dark else T.SLATE, False, align=PP_ALIGN.CENTER)
            x += Inches(0.88)
        self.txt(s, Inches(10.0), y + Inches(0.06), Inches(2.8), Inches(0.24),
                 "DESIGN SYSTEM", 8, T.MIST if dark else T.SLATE,
                 False, self.T.EN, PP_ALIGN.RIGHT)

    def page_no(self, s, n=None, dark=True):
        T = self.T
        self.txt(s, Inches(0.55), Inches(7.02), Inches(1.0), Inches(0.24),
                 f"{(n or self.page):02d}", 9, T.MIST if dark else T.SLATE,
                 False, self.T.EN)

    def source(self, s, text, dark=True, y=None):
        T = self.T
        self.txt(s, Inches(1.1), y or Inches(7.02), Inches(11.5), Inches(0.24),
                 text, 7,
                 RGBColor(0x7F, 0xA0, 0xA6) if dark else RGBColor(0x93, 0xA3, 0xB5))

    def section(self, s, num, word, x=None, y=None, dark=True):
        T = self.T
        x = x or Inches(0.55); y = y or Inches(0.95)
        self.txt(s, x, y, Inches(1.2), Inches(0.56), num, 32,
                 T.TEAL if dark else T.BLUE, True, self.T.EN)
        self.txt(s, x, y + Inches(0.45), Inches(2.0), Inches(0.22), word, 7.5,
                 T.MIST if dark else T.SLATE, False, self.T.EN)

    def stat(self, s, x, y, w, value, unit="", label="", dark=True,
             accent=None, vsize=32):
        T = self.T
        accent = accent or (T.TEAL if dark else T.BLUE)
        tb = s.shapes.add_textbox(x, y, w, Inches(0.56))
        tb.shadow.inherit = False
        tf = tb.text_frame; tf.word_wrap = False
        tf.margin_left = tf.margin_right = tf.margin_top = tf.margin_bottom = 0
        p = tf.paragraphs[0]
        r = p.add_run(); r.text = value
        r.font.size = Pt(vsize); r.font.bold = True
        r.font.color.rgb = accent; r.font.name = self.T.EN
        if unit:
            r2 = p.add_run(); r2.text = unit
            r2.font.size = Pt(vsize * 0.42); r2.font.bold = True
            r2.font.color.rgb = accent; r2.font.name = self.T.EN
        if label:
            self.txt(s, x, y + Inches(0.58), w, Inches(0.46), label, 9,
                     T.MIST if dark else T.SLATE, spacing=1.2)

    def metric_bar(self, s, x, y, w, items, dark=True):
        """items = [(符号, 数值, 说明), ...]"""
        T = self.T
        h = Inches(0.92)
        self.rect(s, x, y, w, h, T.CARD if not dark else T.CARD_DK)
        cw = w / len(items)
        for i, (ic, val, lab) in enumerate(items):
            cx = x + cw * i
            if i > 0:
                self.rect(s, cx, y + Inches(0.16), Inches(0.008), h - Inches(0.32),
                          T.DIVIDE if dark else T.LINE)
            self.txt(s, cx + Inches(0.28), y + Inches(0.20), Inches(0.4), Inches(0.3),
                     ic, 15, T.TEAL if dark else T.BLUE, False, self.T.EN)
            self.txt(s, cx + Inches(0.70), y + Inches(0.15), cw - Inches(0.9),
                     Inches(0.36), val, 17, T.TEAL if dark else T.BLUE, True, self.T.EN)
            self.txt(s, cx + Inches(0.70), y + Inches(0.52), cw - Inches(0.9),
                     Inches(0.28), lab, 8.5, T.MIST if dark else T.SLATE)

    def card(self, s, x, y, w, h, title, body, num=None, dark=True, accent=None):
        T = self.T
        accent = accent or (T.TEAL if dark else T.BLUE)
        self.rect(s, x, y, w, h, None, T.DIVIDE if dark else T.LINE, 1.0)
        self.rect(s, x, y, Inches(0.035), h, accent)
        px = x + Inches(0.26)
        if num:
            self.txt(s, px, y + Inches(0.22), Inches(1.0), Inches(0.30), num, 13,
                     accent, True, self.T.EN)
            self.txt(s, px, y + Inches(0.58), w - Inches(0.5), Inches(0.32), title,
                     12.5, T.WHITE if dark else T.INK, True)
            self.txt(s, px, y + Inches(0.94), w - Inches(0.5), h - Inches(1.1),
                     body, 9, T.MIST if dark else T.SLATE, spacing=1.28)
        else:
            self.txt(s, px, y + Inches(0.24), w - Inches(0.5), Inches(0.32), title,
                     12.5, T.WHITE if dark else T.INK, True)
            self.txt(s, px, y + Inches(0.60), w - Inches(0.5), h - Inches(0.78),
                     body, 9, T.MIST if dark else T.SLATE, spacing=1.28)

    def timeline(self, s, x, y, w, items, dark=True, accent=None):
        """items = [(年份, 主标签, 说明), ...]"""
        T = self.T
        accent = accent or (T.TEAL if dark else T.BLUE)
        n = len(items)
        step = w / max(n - 1, 1)
        self.rect(s, x, y, w, Inches(0.014), accent)
        for i, (yr, lab, sub) in enumerate(items):
            cx = x + step * i
            self.rect(s, cx - Inches(0.055), y - Inches(0.048), Inches(0.11),
                      Inches(0.11), accent, shape=MSO_SHAPE.OVAL)
            self.txt(s, cx - Inches(0.75), y - Inches(0.52), Inches(1.5),
                     Inches(0.32), yr, 15, accent, True, self.T.EN, PP_ALIGN.CENTER)
            self.txt(s, cx - Inches(0.85), y + Inches(0.22), Inches(1.7),
                     Inches(0.32), lab, 10, T.WHITE if dark else T.INK, True,
                     align=PP_ALIGN.CENTER)
            self.txt(s, cx - Inches(0.90), y + Inches(0.54), Inches(1.8),
                     Inches(0.46), sub, 8, T.MIST if dark else T.SLATE,
                     align=PP_ALIGN.CENTER, spacing=1.2)

    def table(self, s, x, y, w, headers, rows, col_w, dark=True,
              rh=Inches(0.40), hh=Inches(0.42), fs=9):
        """极简表：只有表头线，无竖线、无边框。"""
        T = self.T
        accent = T.TEAL if dark else T.BLUE
        cx = x
        for j, hd in enumerate(headers):
            self.txt(s, cx, y, col_w[j], Inches(0.3), hd, 9.5, accent, True)
            cx += col_w[j]
        self.rect(s, x, y + hh - Inches(0.02), w, Inches(0.012), accent)
        ry = y + hh + Inches(0.06)
        for i, row in enumerate(rows):
            if i % 2 == 1:
                self.rect(s, x - Inches(0.08), ry - Inches(0.05), w + Inches(0.16),
                          rh, T.CARD_DK if dark else T.CARD)
            cx = x
            head = row[0][0] if isinstance(row[0], tuple) else row[0]
            hl = str(head).startswith(("合计", "经营", "毛利", "总计"))
            for j, cell in enumerate(row):
                bold = (j == 0 and dark) or hl
                col = T.WHITE if dark else T.INK
                if j > 0:
                    col = T.MIST if dark else T.SLATE
                if isinstance(cell, tuple):
                    cell = cell[0]; bold = True
                self.txt(s, cx, ry, col_w[j], rh, str(cell), fs, col, bold,
                         anchor=MSO_ANCHOR.MIDDLE)
                cx += col_w[j]
            ry += rh
        return ry

    # ---------------- 页面骨架 ----------------
    def page_cover(self, s, img, kicker, title, sub, foot_left, foot_right):
        self.pic_fill(s, img, 0, 0, self.W, self.H)
        self.mask(s, 0, Inches(2.3), self.W, Inches(5.2), a1=0, a2=94)
        self.nav(s, "", tag="")
        self.txt(s, Inches(0.62), Inches(3.35), Inches(4.0), Inches(0.5),
                 kicker, 11, self.T.TEAL, True)
        self.txt(s, Inches(0.62), Inches(3.85), Inches(11.4), Inches(1.1),
                 title, 44, self.T.WHITE, True)
        self.txt(s, Inches(0.62), Inches(4.75), Inches(11.0), Inches(0.95),
                 sub, 15, self.T.MIST, spacing=1.35)
        self.rect(s, Inches(0.62), Inches(5.92), Inches(0.6), Inches(0.035),
                  self.T.GOLD)
        self.txt(s, Inches(0.62), Inches(6.12), Inches(8.0), Inches(0.3),
                 foot_left, 10, RGBColor(0x9F, 0xB8, 0xBC), False, self.T.EN)
        self.txt(s, Inches(9.6), Inches(6.12), Inches(3.2), Inches(0.3),
                 foot_right, 10, RGBColor(0x9F, 0xB8, 0xBC), False,
                 align=PP_ALIGN.RIGHT)

    def page_hero(self, s, img, tab, num, word, title, sub, body_fn):
        """全幅照片 + 底部渐变 + 标题区，body_fn 负责下半页内容。"""
        self.pic_fill(s, img, 0, 0, self.W, self.H)
        self.mask(s, 0, Inches(0.9), self.W, Inches(6.6), a1=10, a2=92)
        self.nav(s, tab)
        self.section(s, num, word)
        self.txt(s, Inches(0.62), Inches(1.80), Inches(9.4), Inches(0.95),
                 title, 24, self.T.WHITE, True, spacing=1.2)
        if sub:
            self.txt(s, Inches(0.62), Inches(2.50), Inches(8.4), Inches(0.55),
                     sub, 10.5, self.T.MIST, spacing=1.4)
        body_fn(s)

    def page_light(self, s, tab, num, word, title, sub, body_fn, n=None):
        self.rect(s, 0, 0, self.W, self.H, self.T.PAPER)
        self.nav(s, tab, dark=False, bg=self.T.PAPER)
        self.section(s, num, word, dark=False)
        self.txt(s, Inches(1.85), Inches(1.02), Inches(9.4), Inches(0.85),
                 title, 24, self.T.INK, True)
        if sub:
            self.txt(s, Inches(0.62), Inches(2.10), Inches(12.1), Inches(0.45),
                     sub, 10.5, self.T.SLATE)
        body_fn(s)
        self.page_no(s, n, dark=False)
