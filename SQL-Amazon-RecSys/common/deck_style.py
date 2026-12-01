"""두 발표 자료(개인 과제 · C3 팀)가 함께 쓰는 디자인 모듈: 쿨톤 그린 팔레트, 슬라이드 도우미 함수.
from deck_style import * 로 불러오면 prs(16:9 프레젠테이션)와 도우미 함수가 준비된다.
"""
import sys
from lxml import etree
from pptx import Presentation
from pptx.util import Inches, Pt, Emu
from pptx.dml.color import RGBColor
from pptx.enum.shapes import MSO_SHAPE
from pptx.enum.text import PP_ALIGN, MSO_ANCHOR
from pptx.chart.data import CategoryChartData, XyChartData
from pptx.enum.chart import XL_CHART_TYPE, XL_LABEL_POSITION, XL_MARKER_STYLE, XL_LEGEND_POSITION
from pptx.oxml.ns import qn

# ---------------- 색 (쿨톤 그린) ----------------
DEEP = "0B3B36"; DEEP2 = "0E5A52"; TEAL = "138A7E"; EMER = "23B39A"; MINT = "7FDCC6"
MINT_L = "D5F3EB"; MINT_XL = "EEF9F6"; INK = "16302C"; GRAY = "5C716D"; WHITE = "FFFFFF"; LINE = "CFE6E0"
FONT = "맑은 고딕"; MONO = "Consolas"

# ---------------- 헬퍼 ----------------
prs = Presentation()
prs.slide_width, prs.slide_height = Inches(13.333), Inches(7.5)
BL = prs.slide_layouts[6]
W, H = 13.333, 7.5


def rgb(h):
    return RGBColor.from_string(h)


def set_alpha(fill, pct):
    """pct: 불투명도 0~100"""
    srgb = fill._xPr.find(qn("a:solidFill")).find(qn("a:srgbClr"))
    a = etree.SubElement(srgb, qn("a:alpha")); a.set("val", str(int(pct * 1000)))


def font(run, size, color=INK, bold=False, name=FONT, italic=False):
    f = run.font
    f.size = Pt(size); f.bold = bold; f.italic = italic
    f.color.rgb = rgb(color)
    f.name = name
    rPr = run._r.get_or_add_rPr()
    latin = rPr.find(qn("a:latin"))
    ea = rPr.find(qn("a:ea"))
    if ea is None:
        ea = etree.Element(qn("a:ea")); latin.addnext(ea)
    ea.set("typeface", FONT if name != MONO else MONO)


def text(slide, x, y, w, h, paras, size=15, color=INK, bold=False, align=PP_ALIGN.LEFT, anchor=MSO_ANCHOR.TOP,
         name=FONT, space=6, line=None, margin=0.0):
    """paras: str | list[str | list[(text, opts)]]"""
    tb = slide.shapes.add_textbox(Inches(x), Inches(y), Inches(w), Inches(h))
    tf = tb.text_frame; tf.word_wrap = True; tf.vertical_anchor = anchor
    for side in ("margin_left", "margin_right", "margin_top", "margin_bottom"):
        setattr(tf, side, Inches(margin))
    if isinstance(paras, str):
        paras = [paras]
    for i, para in enumerate(paras):
        pg = tf.paragraphs[0] if i == 0 else tf.add_paragraph()
        pg.alignment = align; pg.space_after = Pt(space)
        if line: pg.line_spacing = line
        runs = para if isinstance(para, list) else [(para, {})]
        for t, o in runs:
            r = pg.add_run(); r.text = t
            font(r, o.get("size", size), o.get("color", color), o.get("bold", bold), o.get("name", name), o.get("italic", False))
    return tb


def box(slide, x, y, w, h, fill=MINT_XL, shape=MSO_SHAPE.ROUNDED_RECTANGLE, line=None, radius=0.08, alpha=None):
    s = slide.shapes.add_shape(shape, Inches(x), Inches(y), Inches(w), Inches(h))
    s.fill.solid(); s.fill.fore_color.rgb = rgb(fill)
    if alpha is not None: set_alpha(s.fill, alpha)
    if line: s.line.color.rgb = rgb(line); s.line.width = Pt(1)
    else: s.line.fill.background()
    if shape == MSO_SHAPE.ROUNDED_RECTANGLE:
        s.adjustments[0] = radius
    s.shadow.inherit = False
    return s


def grad_bg(slide, c1, c2, angle=35):
    s = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, 0, 0, prs.slide_width, prs.slide_height)
    s.line.fill.background(); s.shadow.inherit = False
    s.fill.gradient(); s.fill.gradient_angle = angle
    st = s.fill.gradient_stops
    st[0].color.rgb = rgb(c1); st[0].position = 0
    st[1].color.rgb = rgb(c2); st[1].position = 1.0
    return s


def light(slide):
    grad_bg(slide, WHITE, MINT_XL, angle=60)


def dark(slide):
    grad_bg(slide, DEEP, TEAL, angle=40)
    for (x, y, d_, a) in [(9.6, -1.6, 5.2, 10), (11.2, 4.4, 3.6, 12), (-1.2, 5.6, 3.0, 8)]:
        box(slide, x, y, d_, d_, fill=MINT, shape=MSO_SHAPE.OVAL, alpha=a)


def title(slide, t, sub=None, on_dark=False):
    text(slide, 0.6, 0.42, 12.1, 0.7, [[(t, {"bold": True})]], size=28, color=WHITE if on_dark else DEEP)
    if sub:
        text(slide, 0.6, 1.08, 12.1, 0.45, sub, size=14, color=MINT if on_dark else GRAY)


def badge(slide, x, y, label, d_=0.46, fill=TEAL, size=14):
    s = box(slide, x, y, d_, d_, fill=fill, shape=MSO_SHAPE.OVAL)
    tf = s.text_frame; tf.margin_left = tf.margin_right = tf.margin_top = tf.margin_bottom = 0
    pg = tf.paragraphs[0]; pg.alignment = PP_ALIGN.CENTER; tf.vertical_anchor = MSO_ANCHOR.MIDDLE
    r = pg.add_run(); r.text = label; font(r, size, WHITE, True)
    return s


def caption(slide, x, y, w, t):
    text(slide, x, y, w, 0.3, t, size=11, color=GRAY)


def notes(slide, t):
    import re as _r
    slide.notes_slide.notes_text_frame.text = _r.sub(r"(?m)^> ", "", t)


def style_chart(ch, size=11):
    ch.font.size = Pt(size); ch.font.name = FONT; ch.font.color.rgb = rgb(GRAY)
    ch.has_legend = False
    ch.has_title = False


def page_no(slide, n=None):
    n = n or len(prs.slides)
    text(slide, 12.35, 7.0, 0.5, 0.3, str(n), size=10, color=GRAY, align=PP_ALIGN.RIGHT)


def tip(slide, x, y, w, h, t):
    b = box(slide, x, y, w, h, fill=MINT_L)
    text(slide, x + 0.25, y + 0.12, w - 0.5, h - 0.2, [[("쉽게 말하면  ", {"bold": True, "color": DEEP2}), (t, {})]], size=14, color=INK, anchor=MSO_ANCHOR.MIDDLE)



def code_slide(ttl, sub, code, size, cols=1, side=None, cap=None):
    s = prs.slides.add_slide(BL); light(s)
    title(s, ttl, sub)
    lines = code.split("\n")
    if cols == 2:
        half = (len(lines) + 1) // 2
        parts = [lines[:half], lines[half:]]
        for i, part in enumerate(parts):
            x = 0.6 + i * 6.12
            box(s, x, 1.7, 5.98, 5.0, fill=DEEP)
            text(s, x + 0.2, 1.82, 5.65, 4.8, part, size=size, color=MINT_L, name=MONO, space=0, line=1.0)
    else:
        cw = 7.6 if side else 12.1
        box(s, 0.6, 1.7, cw, 5.0, fill=DEEP)
        text(s, 0.82, 1.85, cw - 0.4, 4.75, lines, size=size, color=MINT_L, name=MONO, space=0, line=1.0)
        if side:
            for i, (h, d_) in enumerate(side):
                y = 1.75 + i * 1.25
                badge(s, 8.55, y, str(i + 1))
                text(s, 9.2, y - 0.05, 3.55, 0.45, h, size=15, color=DEEP, bold=True)
                text(s, 9.2, y + 0.4, 3.55, 0.8, d_, size=13, color=INK, line=1.0)
    if cap:
        caption(s, 0.6, 6.78, 12.1, cap)
    page_no(s)
    return s

fig = [0]


def fignum():
    fig[0] += 1
    return fig[0]


