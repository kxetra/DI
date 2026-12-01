"""팀 발표 자료(PPTX) 생성: 공통 전처리 + 추천 ① 예산별 가성비 + 추천 ② 숨은 강자 찾기
사용: python build_deck.py <amazon.csv> <team 폴더> <출력 pptx>
"""
import sys, copy
import numpy as np, pandas as pd
from lxml import etree
from pptx import Presentation
from pptx.util import Inches, Pt, Emu
from pptx.dml.color import RGBColor
from pptx.enum.shapes import MSO_SHAPE
from pptx.enum.text import PP_ALIGN, MSO_ANCHOR
from pptx.chart.data import CategoryChartData, XyChartData
from pptx.enum.chart import XL_CHART_TYPE, XL_LABEL_POSITION, XL_MARKER_STYLE
from pptx.oxml.ns import qn
sys.path.insert(0, sys.argv[2])
from code_snippets import PREP_SQL, C5_SQL, GEM_SQL
from code_snippets_alt import ALT_SQL
import json, re as _re

CSV, TEAM, OUT = sys.argv[1], sys.argv[2], sys.argv[3]

# ---------------- 색 (쿨톤 그린) ----------------
DEEP = "0B3B36"; DEEP2 = "0E5A52"; TEAL = "138A7E"; EMER = "23B39A"; MINT = "7FDCC6"
MINT_L = "D5F3EB"; MINT_XL = "EEF9F6"; INK = "16302C"; GRAY = "5C716D"; WHITE = "FFFFFF"; LINE = "CFE6E0"
FONT = "맑은 고딕"; MONO = "Consolas"

# ---------------- 데이터 ----------------
raw = pd.read_csv(CSV, dtype=str)
num = lambda x: pd.to_numeric(x.str.replace("₹", "", regex=False).str.replace(",", "", regex=False).str.replace("%", "", regex=False), errors="coerce")
d = pd.DataFrame({"id": raw.product_id, "name": raw.product_name, "top": raw.category.str.split("|").str[0],
                  "leaf": raw.category.str.split("|").str[-1], "p": num(raw.discounted_price),
                  "r": pd.to_numeric(raw.rating, errors="coerce"), "n": num(raw.rating_count)})
p = d.dropna(subset=["r", "n"]).sort_values(["id", "n", "p"], ascending=[True, False, True]).drop_duplicates("id").reset_index(drop=True)
N = len(p)
rating_bins = [("3.5 이하", (p.r <= 3.5).sum()), ("3.5~3.8", ((p.r > 3.5) & (p.r <= 3.8)).sum()),
               ("3.8~4.0", ((p.r > 3.8) & (p.r <= 4.0)).sum()), ("4.0~4.2", ((p.r > 4.0) & (p.r <= 4.2)).sum()),
               ("4.2~4.4", ((p.r > 4.2) & (p.r <= 4.4)).sum()), ("4.4~4.6", ((p.r > 4.4) & (p.r <= 4.6)).sum()),
               ("4.6 초과", (p.r > 4.6).sum())]
top_share = p.top.value_counts()
cat_rows = [("Electronics", top_share.get("Electronics", 0)), ("Home&Kitchen", top_share.get("Home&Kitchen", 0)),
            ("Computers&Accessories", top_share.get("Computers&Accessories", 0)),
            ("기타 6개", N - top_share.get("Electronics", 0) - top_share.get("Home&Kitchen", 0) - top_share.get("Computers&Accessories", 0))]


def prank(s):
    n = len(s)
    return (s.rank(method="min") - 1) / (n - 1) if n > 1 else s * 0


p["rpr"] = p.groupby("leaf").r.transform(prank)
p["ppr"] = p.groupby("leaf").n.transform(prank)
p["cn"] = p.groupby("leaf").id.transform("count")
ie = p[p.leaf == "In-Ear"].copy()
cand = p[(p.cn >= 10) & (p.rpr >= 0.8) & (p.ppr <= 0.5) & (p.n >= 100)].copy()
cand["gap"] = cand.rpr - cand.ppr
gems = cand.sort_values(["leaf", "gap", "r", "id"], ascending=[True, False, False, True]).drop_duplicates("leaf")
gems["gap2"] = gems.gap.round(2)
gems = gems.sort_values(["gap2", "r", "leaf"], ascending=[False, False, True]).head(10)
best = p.sort_values(["leaf", "n", "id"], ascending=[True, False, True]).drop_duplicates("leaf").set_index("leaf").name
gem_ie = gems[gems.leaf == "In-Ear"].iloc[0]
best_ie_id = p[p.leaf == "In-Ear"].sort_values(["n", "id"], ascending=[False, True]).iloc[0].id

c5 = pd.read_csv(f"{TEAM}/c5_result.csv")
c5["grp"] = c5.category.str.split(" > ").str[1]
heat = c5.groupby(["grp", "price_tier"]).size().unstack(fill_value=0).reindex(columns=[1, 2, 3, 4], fill_value=0)
heat = heat.loc[heat.sum(axis=1).sort_values(ascending=False).index].head(10)
tiers = c5.groupby("price_tier")[["tier_min", "tier_max"]].first()
cells_per_tier = c5.groupby("price_tier").category.nunique()
pick = c5.groupby(["price_tier", "category"]).size().sort_values(ascending=False).index[0]
pick_rows = c5[(c5.price_tier == pick[0]) & (c5.category == pick[1])].sort_values("rn")

alt = pd.read_csv(f"{TEAM}/alt_result_all.csv")
alt_sum = json.load(open(f"{TEAM}/alt_summary.json", encoding="utf-8"))
STOP = {'with','for','and','the','compatible','pack','black','white','blue','grey','red','inch','set'}
toks = lambda n: {w for w in _re.findall(r"[a-z0-9]+", n.lower()) if len(w) >= 3 and w not in STOP}
ex = alt[alt.original_product.str.startswith("Wayona Nylon Braided 3A Lightning")].iloc[0]
ta, tb = toks(ex.original_product), toks(ex.alternative_product)
alt_cat = alt.leaf_category.value_counts().head(6)
good = [alt[alt.original_product.str.startswith(p)].iloc[0] for p in ["Wayona Nylon Braided Usb Syncing", "TP-Link Nano USB WiFi", "Samsung Galaxy Buds Live"]]
short = lambda s, k=34: (s[:k].rstrip() + "…") if len(s) > k else s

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


# =========================================================
# 1. 표지
s = prs.slides.add_slide(BL); dark(s)
text(s, 0.8, 1.45, 11.8, 0.4, "AI 데이터 인텔리전스 2기 · M07 SQL 프로젝트 · Amazon 판매 데이터로 추천 시스템 설계하기", size=15, color=MINT, bold=True)
text(s, 0.8, 2.15, 11.5, 1.9, [[("같은 데이터,", {})], [("세 가지 구매 순간", {})]], size=46, color=WHITE, bold=True, space=0, line=1.05)
text(s, 0.8, 4.2, 12.0, 0.5, "예산 안의 최선 · 1위 옆의 강자 · 더 싼 대체품, 데이터 특성에서 출발한 SQL 추천", size=19, color=MINT_L)
box(s, 0.8, 5.35, 7.7, 0.9, fill=WHITE, alpha=12)
text(s, 1.05, 5.47, 8.8, 0.7, [[("C3팀  ", {"bold": True, "color": MINT, "size": 18}), ("장채은 · 현지훈 · 박근아", {"bold": True, "color": WHITE, "size": 20}), ("     2026. 12. 1. (화)", {"bold": True, "color": MINT_L, "size": 18})]], size=18, anchor=MSO_ANCHOR.MIDDLE)
text(s, 0.8, 6.5, 8, 0.4, "빅쿼리 / SQLite / 덕디비", size=12, color=MINT)
notes(s, "표지. 같은 데이터에서 고객의 서로 다른 구매 순간 세 가지를 골라 추천을 설계했다는 점을 한 줄로 소개한다.")

# 2. 여는 질문 + 결론 먼저
s = prs.slides.add_slide(BL); light(s)
text(s, 0.6, 0.55, 12, 0.5, "여는 질문", size=14, color=TEAL, bold=True)
text(s, 0.6, 0.95, 12.1, 1.0, "인기 순위 1위가, 정말 나에게 맞는 상품일까?", size=34, color=DEEP, bold=True)
text(s, 0.6, 1.95, 12.1, 0.9, [[("결론 먼저  ", {"bold": True, "color": TEAL}),
                               ("고객마다 예산과 비교 기준이 다릅니다. 그래서 데이터 특성에서 출발해, 서로 다른 세 '구매 순간'에 맞춘 추천을 설계했습니다.", {})]],
     size=17, color=INK)
text(s, 0.6, 1.95, 12.1, 0.9, [[("", {})]], size=4)
for i, (num_, ttl, who, how) in enumerate([
        ("①", "가격대 × 항목별 추천", "예산이 정해진 고객", "가격 4분위 × 제품군 칸마다 싸고 많이 검증된 것"),
        ("②", "숨은 강자 찾기", "1위와 비교하는 고객", "같은 세부 카테고리에서 평점은 높고 덜 알려진 것"),
        ("③", "더 저렴한 제품 추천", "보던 상품이 비싼 고객", "이름이 비슷한 다른 브랜드 중 더 싸고 평점은 비슷한 것")]):
    x = 0.6 + i * 4.1
    box(s, x, 3.0, 3.85, 2.3, fill=WHITE, line=LINE)
    badge(s, x + 0.25, 3.2, num_, d_=0.55, size=17)
    text(s, x + 0.95, 3.22, 2.8, 0.5, ttl, size=17, color=DEEP, bold=True)
    text(s, x + 0.25, 3.9, 3.4, 0.4, who, size=14, color=TEAL, bold=True)
    text(s, x + 0.25, 4.35, 3.4, 0.9, how, size=13, color=INK, line=1.05)
for i, (big, lab) in enumerate([("1,351", "정제 후 제품 수"), ("89", "① 추천 (37개 칸)"), ("23", "② 숨은 강자 카테고리"), (f"{alt_sum['originals_with_alt']}", "③ 대체품을 찾은 상품")]):
    x = 0.6 + i * 3.1
    text(s, x, 5.55, 2.9, 0.8, big, size=36, color=TEAL, bold=True)
    text(s, x, 6.3, 2.9, 0.4, lab, size=13, color=GRAY)
page_no(s)
notes(s, "결론부터 말한다. 인기 순위 하나로는 예산이 정해진 고객, 비교하며 고르는 고객, 더 싸게 사고 싶은 고객을 모두 도울 수 없다. 그래서 세 순간에 맞춘 추천을 만들었다.")

# 3. 데이터 한눈에
s = prs.slides.add_slide(BL); light(s)
title(s, "데이터 한눈에 · 평점은 몰려 있고, 평점 수는 1만 배 차이 난다", "평점만으로 줄 세우면 0.1점 차이로 순위가 갈리고, 리뷰 몇 건짜리 고평점이 앞에 선다")
stats = [("1,465 → 1,351", "중복 product_id 114행(92개 제품) 정리"), ("76%", "평점이 3.8~4.4 구간에 몰림"),
         ("4,740 / 426,973", "평점 수 중앙값 / 최대"), ("97%", "대분류 3개가 차지하는 비중")]
for i, (big, lab) in enumerate(stats):
    y = 1.75 + i * 1.28
    box(s, 0.6, y, 4.3, 1.1, fill=WHITE, line=LINE)
    text(s, 0.85, y + 0.1, 3.9, 0.55, big, size=26, color=TEAL, bold=True)
    text(s, 0.85, y + 0.65, 3.9, 0.4, lab, size=13, color=GRAY)
cd = CategoryChartData(); cd.categories = [a for a, _ in rating_bins]; cd.add_series("제품 수", [int(b) for _, b in rating_bins])
ch = s.shapes.add_chart(XL_CHART_TYPE.COLUMN_CLUSTERED, Inches(5.3), Inches(1.75), Inches(7.4), Inches(4.75), cd).chart
style_chart(ch)
pl = ch.plots[0]; pl.gap_width = 45; pl.has_data_labels = True
pl.data_labels.font.size = Pt(12); pl.data_labels.font.color.rgb = rgb(INK); pl.data_labels.position = XL_LABEL_POSITION.OUTSIDE_END
ser = pl.series[0]
for i in range(len(rating_bins)):
    pt = ser.points[i]; pt.format.fill.solid()
    pt.format.fill.fore_color.rgb = rgb(TEAL if 2 <= i <= 4 else MINT)
ch.value_axis.visible = False; ch.value_axis.has_major_gridlines = False
ch.category_axis.tick_labels.font.size = Pt(12); ch.category_axis.format.line.color.rgb = rgb(LINE)
caption(s, 5.3, 6.55, 7.4, f"그림 {fignum()} · 평점 분포 막대그래프 (Bar Chart). 정제 후 평점이 있는 {N:,}개 기준, 진한 막대가 3.8~4.4 구간")
page_no(s)
notes(s, "평점은 76%가 3.8~4.4에 몰려 있어 변별력이 약하다. 평점 수는 중앙값 4,740건, 최대 42만 건으로 차이가 크다. 그래서 추천들은 평점 하나가 아니라 평점 수와 상대 위치를 함께 본다.")

# 4. 데이터 특성 → 설계 원칙
s = prs.slides.add_slide(BL); light(s)
title(s, "데이터 특성이 설계 원칙이 되다", "확인한 사실 네 가지를 그대로 쿼리의 규칙으로 옮겼다")
cd = CategoryChartData(); cd.categories = [a for a, _ in cat_rows][::-1]; cd.add_series("비중", [round(b / N * 100, 1) for _, b in cat_rows][::-1])
ch = s.shapes.add_chart(XL_CHART_TYPE.BAR_CLUSTERED, Inches(0.6), Inches(1.75), Inches(5.6), Inches(4.4), cd).chart
style_chart(ch)
pl = ch.plots[0]; pl.gap_width = 40; pl.has_data_labels = True
pl.data_labels.number_format = '0.0"%"'; pl.data_labels.number_format_is_linked = False
pl.data_labels.font.size = Pt(13); pl.data_labels.font.bold = True; pl.data_labels.font.color.rgb = rgb(INK)
pl.data_labels.position = XL_LABEL_POSITION.OUTSIDE_END
ser = pl.series[0]
for i in range(4):
    pt = ser.points[i]; pt.format.fill.solid(); pt.format.fill.fore_color.rgb = rgb(MINT if i == 0 else [EMER, TEAL, DEEP2][i - 1])
ch.value_axis.visible = False; ch.value_axis.has_major_gridlines = False; ch.value_axis.maximum_scale = 48
ch.category_axis.tick_labels.font.size = Pt(12); ch.category_axis.format.line.color.rgb = rgb(LINE)
caption(s, 0.6, 6.2, 5.6, f"그림 {fignum()} · 대분류 비중 가로 막대그래프 (Bar Chart). 3개가 97%")
rules = [("쏠림이 크다", "대분류 3개가 97%", "같은 종류 안에서 비교한다 (제품군 · 세부 카테고리)"),
         ("규모가 다르다", "평점 수 중앙값 4,740 · 최대 42만", "원래 숫자 대신 중앙값 · 백분위로 비교한다"),
         ("표본이 적으면 우연이다", "평점 수 100건 이하 5%", "칸당 5개 이상, 평점 수 100건 이상만 인정한다"),
         ("구매·클릭 기록이 없다", "날짜 열도 없음", "평점 수를 인기의 대리 지표로, 효과는 A/B로 확인")]
for i, (h, fact, rule) in enumerate(rules):
    y = 1.75 + i * 1.18
    badge(s, 6.7, y + 0.12, str(i + 1))
    text(s, 7.35, y, 5.4, 0.42, [[(h, {"bold": True, "color": DEEP}), ("   " + fact, {"color": GRAY, "size": 13})]], size=17)
    text(s, 7.35, y + 0.45, 5.4, 0.5, rule, size=15, color=INK)
page_no(s)
notes(s, "왼쪽은 쏠림, 오른쪽은 사실을 규칙으로 바꾼 네 가지다. 세 추천 모두 같은 종류 안에서, 중앙값과 백분위로, 최소 표본을 두고 비교한다.")

# 5. 전처리 파이프라인
s = prs.slides.add_slide(BL); light(s)
title(s, "공통 전처리 · 세 추천이 함께 쓰는 정제 테이블", "원본을 문자 그대로 읽어 SQL 안에서 정제했다 (₹ · 쉼표 · % · | 를 직접 다루기 위해)")
steps = [("중복 제거", "1,465행 → 1,351개", "같은 product_id 114행(92개 제품). 행마다 평점 수·리뷰어 등이 조금씩 달라, 평점 수가 가장 큰 행을 남김"),
         ("값 정제", "문자 → 숫자", "₹ · 쉼표 · % 제거 후 숫자로. 평점 칸의 '|' 1건, 빈 평점 수 2건은 NULL로 두고 계산에서 제외"),
         ("카테고리 분류", "제품군 29 · 세부 207", "1단계+2단계 = 제품군(cat_lv12), 마지막 단계 = 세부 카테고리. 추천 목적에 맞는 단위를 골라 씀"),
         ("리뷰 칸 처리", "상품 단위 집계", "리뷰 수는 review_id의 쉼표 개수로, 리뷰 본문은 나누지 않고 상품 단위로 집계")]
cw = 2.85
for i, (h, big, desc) in enumerate(steps):
    x = 0.6 + i * (cw + 0.25)
    box(s, x, 1.85, cw, 3.65, fill=WHITE, line=LINE)
    badge(s, x + 0.25, 2.05, str(i + 1), d_=0.55, size=16)
    text(s, x + 0.25, 2.75, cw - 0.45, 0.45, h, size=19, color=DEEP, bold=True)
    text(s, x + 0.25, 3.25, cw - 0.45, 0.5, big, size=15, color=TEAL, bold=True)
    text(s, x + 0.25, 3.8, cw - 0.45, 1.6, desc, size=13, color=INK, line=1.1)
    if i < 3:
        a = s.shapes.add_shape(MSO_SHAPE.RIGHT_ARROW, Inches(x + cw + 0.03), Inches(3.5), Inches(0.2), Inches(0.3))
        a.fill.solid(); a.fill.fore_color.rgb = rgb(MINT); a.line.fill.background()
tip(s, 0.6, 5.8, 12.1, 0.9, "같은 상품이 여러 줄로 들어 있어서 한 줄로 정리하고, 글자로 된 가격을 숫자로 바꾼 뒤, 카테고리를 '비교할 단위'로 잘라 둔 거예요.")
page_no(s)
notes(s, "중복 92개 제품은 완전히 같은 행이 없다. 평점 수가 31개 제품에서, 리뷰어가 10개 제품에서 다르다. 평점 수가 가장 큰 행을 가장 최신 스냅샷으로 보고 남겼다. 제품군 29개 중 5개 이상인 18개를 통계형 추천에, 세부 카테고리 207개 중 10개 이상인 38개를 숨은 강자 찾기에 쓴다.")

# 6. 전처리 SQL
s = prs.slides.add_slide(BL); light(s)
title(s, "부록 D · 전처리 SQL 핵심 · 한 번 정제해 여러 추천이 재사용", "정제 뷰(amazon_clean) 하나에 중복 제거 · 형변환 · 카테고리 분해를 모았다")
code = """WITH dedup AS (
  SELECT *, ROW_NUMBER() OVER (
           PARTITION BY product_id
           ORDER BY CAST(REPLACE(rating_count, ',', '')
                         AS INTEGER) DESC, rowid) AS dup_rn
  FROM amazon
)
SELECT product_id, product_name,
  lv1 || ' > ' || lv2                    AS cat_lv12,
  CAST(REPLACE(REPLACE(discounted_price,
       '₹', ''), ',', '') AS REAL)       AS price,
  CAST(REPLACE(discount_percentage, '%', '')
       AS REAL)                          AS disc_pct,
  CASE WHEN rt GLOB '[0-9]*'
       THEN CAST(rt AS REAL) END         AS r,
  CAST(REPLACE(rating_count, ',', '') AS INTEGER) AS v
FROM dedup WHERE dup_rn = 1;"""
box(s, 0.6, 1.75, 7.3, 4.95, fill=DEEP)
text(s, 0.85, 1.95, 6.9, 4.6, code.split("\n"), size=12, color=MINT_L, name=MONO, space=0, line=1.05)
caption(s, 0.6, 6.75, 7.3, "핵심만 줄인 SQL (SQLite). 실제 코드는 lv1·lv2 분해와 리뷰 수 계산 단계를 CTE로 더 나눈다")
pts = [("평점 수가 가장 큰 행을 남긴다", "중복 행 중 가장 많이 쌓인 기록을 최신으로 보고, 빈 값은 맨 뒤로"),
       ("숫자인지 먼저 확인하고 바꾼다", "GLOB '[0-9]*' 검사로 '|' 같은 이상값은 오류 대신 NULL"),
       ("정제를 한 곳에 모은다", "추천 쿼리는 정제 뷰만 읽는다. 문자 처리를 쿼리마다 반복하지 않는다")]
for i, (h, d_) in enumerate(pts):
    y = 1.85 + i * 1.6
    badge(s, 8.3, y, str(i + 1))
    text(s, 8.95, y - 0.05, 3.8, 0.5, h, size=16, color=DEEP, bold=True)
    text(s, 8.95, y + 0.45, 3.8, 0.9, d_, size=14, color=INK)
page_no(s)
notes(s, "전처리의 핵심은 한 번 정제해 여러 추천이 재사용한다는 것. 숫자 검사 뒤 형변환으로 이상값을 안전하게 NULL로 만든다.")

# 7. 두 추천 한눈에
s = prs.slides.add_slide(BL); light(s)
title(s, "세 추천 한눈에 · 서로 다른 구매 순간, 서로 다른 SQL", "WHERE 조건만 바꾼 변형이 아니라, 비교 단위와 계산 구조부터 다르다")
rows = [("", "① 가격대 × 항목별", "② 숨은 강자 찾기", "③ 더 저렴한 제품 추천"),
        ("고객의 순간", "예산을 정하고 고를 때", "1위와 비교하며 고를 때", "보던 상품이 비싸다고 느낄 때"),
        ("답하는 질문", "이 예산에서 가장 믿을 만하고 싼 것은?", "1위 말고 만족이 더 높은 것은?", "비슷한데 더 싼 것은?"),
        ("활용한 데이터", "가격 · 평점 수 · 제품군 29개", "평점 · 평점 수 · 세부 카테고리", "상품명 텍스트 · 브랜드 · 가격"),
        ("비교 단위", "가격 4분위 × 제품군 칸", "세부 카테고리 안 백분위", "같은 세부 카테고리의 상품 쌍"),
        ("핵심 SQL", "NTILE · 칸별 중앙값 · ROW_NUMBER", "PERCENT_RANK · FIRST_VALUE · QUALIFY", "단어 배열 · 자기 조인 · 자카드"),
        ("보여 줄 화면", "검색 결과의 예산 필터", "카테고리, 1위 바로 옆 칸", "상품 상세, 가격 아래")]
tbl = s.shapes.add_table(len(rows), 4, Inches(0.6), Inches(1.75), Inches(12.1), Inches(4.9)).table
tbl.columns[0].width = Inches(2.0)
for ci in (1, 2, 3): tbl.columns[ci].width = Inches(3.366)
for ri, row in enumerate(rows):
    for ci, val in enumerate(row):
        c = tbl.cell(ri, ci); c.fill.solid()
        c.fill.fore_color.rgb = rgb(DEEP if ri == 0 else (MINT_XL if ci == 0 else WHITE))
        c.margin_left = c.margin_right = Inches(0.12); c.vertical_anchor = MSO_ANCHOR.MIDDLE
        tf = c.text_frame; tf.word_wrap = True; pg = tf.paragraphs[0]
        r = pg.add_run(); r.text = val
        font(r, 14 if ri == 0 else 13, WHITE if ri == 0 else (DEEP if ci == 0 else INK), bold=(ri == 0 or ci == 0))
page_no(s)
notes(s, "세 추천은 고객의 순간, 비교 단위, SQL 구조가 모두 다르다. ①은 칸 안의 중앙값, ②는 카테고리 안의 상대 위치, ③은 상품명 유사도를 잰다.")

# 8. 추천 ① 로직
s = prs.slides.add_slide(BL); light(s)
text(s, 10.2, 0.85, 2.5, 0.3, "SQL 전문 · 부록 A", size=11, color=GRAY, align=PP_ALIGN.RIGHT)
title(s, "① 가격대 × 항목별 추천 상품", "예산 안에서 가장 믿을 만하고 싼 것 · 가격 구간은 전체 기준(예산은 절대 금액), 비교는 제품군 안에서")
lg = [("가격 4분위", "NTILE(4) OVER (ORDER BY price) · 전체 제품 기준 4구간"),
      ("칸 만들기", "가격 구간 × 제품군(cat_lv12) = 하나의 칸"),
      ("칸 안에서 거르기", "가격 ≤ 칸 중앙값, 평점 수 ≥ 칸 중앙값, 평점 ≥ 4.0"),
      ("불안정한 칸 제외", "칸 안 제품이 5개 미만이면 중앙값이 흔들려 제외"),
      ("칸마다 상위 3개", "평점 → 평점 수 순으로 ROW_NUMBER")]
text(s, 10.7, 0.5, 2.0, 0.35, "작성 · 현지훈", size=12, color=TEAL, bold=True, align=PP_ALIGN.RIGHT)
for i, (h, d_) in enumerate(lg):
    y = 1.8 + i * 0.95
    badge(s, 0.6, y + 0.05, str(i + 1))
    text(s, 1.25, y, 4.9, 0.42, h, size=16, color=DEEP, bold=True)
    text(s, 1.25, y + 0.4, 4.9, 0.45, d_, size=13, color=INK)
labels = [f"구간 {t}\n₹{int(tiers.loc[t].tier_min):,}~{int(tiers.loc[t].tier_max):,}" for t in [1, 2, 3, 4]]
cd = CategoryChartData(); cd.categories = labels; cd.add_series("추천이 나온 칸 수", [int(cells_per_tier.get(t, 0)) for t in [1, 2, 3, 4]])
ch = s.shapes.add_chart(XL_CHART_TYPE.COLUMN_CLUSTERED, Inches(6.6), Inches(1.8), Inches(6.1), Inches(4.3), cd).chart
style_chart(ch)
pl = ch.plots[0]; pl.gap_width = 55; pl.has_data_labels = True
pl.data_labels.font.size = Pt(14); pl.data_labels.font.bold = True; pl.data_labels.font.color.rgb = rgb(INK)
pl.data_labels.position = XL_LABEL_POSITION.OUTSIDE_END
for i, c_ in enumerate([MINT, EMER, TEAL, DEEP2]):
    pt = pl.series[0].points[i]; pt.format.fill.solid(); pt.format.fill.fore_color.rgb = rgb(c_)
ch.value_axis.visible = False; ch.value_axis.has_major_gridlines = False
ch.category_axis.tick_labels.font.size = Pt(12); ch.category_axis.format.line.color.rgb = rgb(LINE)
caption(s, 6.6, 6.15, 6.1, f"그림 {fignum()} · 가격 구간별 추천 칸 수 막대그래프 (Bar Chart). 모두 37칸, 89개")
tip(s, 0.6, 6.55, 5.6, 0.75, "예산 칸을 먼저 나누고, 그 칸 안에서 '싼 편인데 많이 검증된' 제품만 남겨요.")
page_no(s)
notes(s, "예산은 제품 종류와 상관없는 절대 금액이라 가격 구간은 전체 기준으로 나누고, 비교는 제품군 안에서 한다. 실행 조건: 최소 평점 4.0, 칸당 상위 3개 (현지훈 님 설정값, 4.5로 하면 결과가 15행뿐이라 4.0으로 낮춤).")


_c5 = C5_SQL.split("\n"); _k = next(i for i, l in enumerate(_c5) if l.startswith("v_ord AS ("))
s = code_slide("부록 A · ① SQL (1/2) · 가격대 × 항목별 추천 상품", "유효 제품 → 가격 4분위(전체 기준) → 구간 범위 → 칸별 가격 중앙값",
               "\n".join(_c5[:_k]), 11, cols=2, cap="SQLite에는 중앙값 함수가 없어 ROW_NUMBER와 COUNT로 가운데 한두 값을 골라 평균을 낸다")
notes(s, "가격 구간은 전체 기준, 중앙값은 칸 안에서 계산한다.")
s = code_slide("부록 A · ① SQL (2/2) · 가격대 × 항목별 추천 상품", "칸별 평점 수 중앙값 → 칸 안에서 거르기 → 칸마다 상위 3개",
               "\n".join(_c5[_k:]), 11, cols=2, cap="실행 조건: :min_rating = 4.0, :min_products = 5, :top_n = 3 (현지훈 님 노트북 설정값과 같음)")
notes(s, "칸 안의 제품이 5개 미만이면 중앙값이 불안정해 제외한다.")

# 9. 추천 ① 결과
s = prs.slides.add_slide(BL); light(s)
text(s, 0.6, 6.98, 10.5, 0.3, "실행 결과 · SQLite에서 팀원 쿼리 그대로 실행 · 판다스로 독립 대조", size=11, color=TEAL, bold=True)
title(s, "① 결과 · 예산 구간마다 제품군별 추천이 채워진다", "칸마다 추천 수를 색 농도로 보여 주고, 한 칸을 실제 화면처럼 꺼내 보았다")
cols = ["제품군", "구간 1", "구간 2", "구간 3", "구간 4"]
tbl = s.shapes.add_table(len(heat) + 1, 5, Inches(0.6), Inches(1.75), Inches(6.9), Inches(4.6)).table
tbl.columns[0].width = Inches(3.3)
for ci in range(1, 5): tbl.columns[ci].width = Inches(0.9)
shade = {0: WHITE, 1: MINT_L, 2: MINT, 3: EMER}
for ci, v in enumerate(cols):
    c = tbl.cell(0, ci); c.fill.solid(); c.fill.fore_color.rgb = rgb(DEEP)
    pg = c.text_frame.paragraphs[0]; pg.alignment = PP_ALIGN.CENTER if ci else PP_ALIGN.LEFT
    r = pg.add_run(); r.text = v; font(r, 13, WHITE, True)
for ri, (g, row) in enumerate(heat.iterrows(), start=1):
    c = tbl.cell(ri, 0); c.fill.solid(); c.fill.fore_color.rgb = rgb(WHITE)
    pg = c.text_frame.paragraphs[0]; r = pg.add_run(); r.text = short(g, 30); font(r, 12, INK)
    for ci, t in enumerate([1, 2, 3, 4], start=1):
        v = int(row[t]); c = tbl.cell(ri, ci); c.fill.solid(); c.fill.fore_color.rgb = rgb(shade[min(v, 3)])
        c.vertical_anchor = MSO_ANCHOR.MIDDLE
        pg = c.text_frame.paragraphs[0]; pg.alignment = PP_ALIGN.CENTER
        r = pg.add_run(); r.text = str(v) if v else "–"; font(r, 13, WHITE if v == 3 else INK, bold=v > 0)
caption(s, 0.6, 6.45, 6.9, f"그림 {fignum()} · 가격 구간 × 제품군 히트맵 (Heatmap). 추천 수 상위 10개 제품군, 칸당 최대 3개")
tmin, tmax = int(pick_rows.tier_min.iloc[0]), int(pick_rows.tier_max.iloc[0])
box(s, 7.9, 1.75, 4.8, 4.95, fill=WHITE, line=LINE)
text(s, 8.15, 1.95, 4.4, 0.35, "서비스 화면 예시", size=13, color=TEAL, bold=True)
text(s, 8.15, 2.3, 4.4, 0.75, [[(f"예산 ₹{tmin:,}~₹{tmax:,}", {"bold": True, "color": DEEP, "size": 17})],
                               [(pick_rows.category.iloc[0].split(' > ')[1], {"color": GRAY, "size": 13})]], size=15, space=2)
for i, (_, rw) in enumerate(pick_rows.iterrows()):
    y = 3.25 + i * 1.12
    box(s, 8.15, y, 4.3, 0.98, fill=MINT_XL)
    badge(s, 8.3, y + 0.24, str(int(rw.rn)), d_=0.48, fill=TEAL if i == 0 else EMER)
    text(s, 8.95, y + 0.08, 3.4, 0.5, short(rw.product_name, 40), size=13, color=INK, bold=True, line=1.0)
    text(s, 8.95, y + 0.55, 3.4, 0.35, f"₹{int(rw.price):,}  ·  평점 {rw.r}  ·  평점 수 {int(rw.v):,}", size=12, color=GRAY)
page_no(s)
notes(s, "히트맵은 제품군별로 어느 예산 구간에서 추천이 나오는지 보여 준다. 오른쪽은 추천이 가장 많이 나온 칸을 실제 화면처럼 꺼낸 예시다. 실행 조건: 최소 평점 4.0, 칸당 상위 3개 (현지훈 님 설정값, 4.5로 하면 결과가 15행뿐이라 4.0으로 낮춤).")

# 10. 추천 ② 로직 + 산점도
s = prs.slides.add_slide(BL); light(s)
text(s, 10.2, 0.85, 2.5, 0.3, "SQL 전문 · 부록 B", size=11, color=GRAY, align=PP_ALIGN.RIGHT)
title(s, "② 숨은 강자 찾기 · 1위 옆, 아직 덜 알려진 진짜 강자", "같은 세부 카테고리 안에서 평점은 상위 20%, 인기(평점 수)는 하위 50%인 제품")
lg = [("카테고리 안 상대 위치", "PERCENT_RANK로 평점 위치 · 인기 위치(0~1)"),
      ("숨은 강자 조건", "평점 위치 ≥ 0.8 · 인기 위치 ≤ 0.5"),
      ("우연 막기", "평점 수 100건 이상 · 카테고리 제품 10개 이상"),
      ("카테고리마다 1개", "틈(평점 위치 − 인기 위치)이 가장 큰 제품"),
      ("1위를 옆에", "FIRST_VALUE로 인기 1위를 나란히")]
text(s, 10.7, 0.5, 2.0, 0.35, "작성 · 박근아", size=12, color=TEAL, bold=True, align=PP_ALIGN.RIGHT)
for i, (h, d_) in enumerate(lg):
    y = 1.8 + i * 0.95
    badge(s, 0.6, y + 0.05, str(i + 1))
    text(s, 1.25, y, 4.6, 0.42, h, size=16, color=DEEP, bold=True)
    text(s, 1.25, y + 0.4, 4.6, 0.45, d_, size=13, color=INK)
xy = XyChartData()
others = ie[(ie.id != gem_ie.id) & (ie.id != best_ie_id)]
s1 = xy.add_series("다른 이어폰"); [s1.add_data_point(round(a, 3), round(b, 3)) for a, b in zip(others.ppr, others.rpr)]
s2 = xy.add_series("인기 1위"); b_ = ie[ie.id == best_ie_id].iloc[0]; s2.add_data_point(round(b_.ppr, 3), round(b_.rpr, 3))
s3 = xy.add_series("숨은 강자"); s3.add_data_point(round(gem_ie.ppr, 3), round(gem_ie.rpr, 3))
gf = s.shapes.add_chart(XL_CHART_TYPE.XY_SCATTER, Inches(6.2), Inches(1.75), Inches(6.5), Inches(4.6), xy)
ch = gf.chart; style_chart(ch)
ch.has_legend = True; ch.legend.include_in_layout = False; ch.legend.font.size = Pt(12)
from pptx.enum.chart import XL_LEGEND_POSITION
ch.legend.position = XL_LEGEND_POSITION.TOP
for ser, col, size in zip(ch.plots[0].series, [MINT, DEEP2, EMER], [8, 13, 15]):
    ser.marker.style = XL_MARKER_STYLE.CIRCLE; ser.marker.size = size
    ser.marker.format.fill.solid(); ser.marker.format.fill.fore_color.rgb = rgb(col)
    ser.marker.format.line.color.rgb = rgb(WHITE)
    ser.format.line.fill.background()
for ax, t in [(ch.value_axis, "평점 위치 (카테고리 안 백분위)"), (ch.category_axis, "인기 위치 (평점 수 백분위)")]:
    ax.minimum_scale = 0; ax.maximum_scale = 1; ax.major_unit = 0.25
    ax.has_major_gridlines = True; ax.major_gridlines.format.line.color.rgb = rgb("E3F1ED")
    ax.tick_labels.font.size = Pt(11); ax.format.line.color.rgb = rgb(LINE)
    ax.has_title = True; ax.axis_title.text_frame.text = t
    rr = ax.axis_title.text_frame.paragraphs[0].runs[0]; font(rr, 12, GRAY)
caption(s, 6.2, 6.4, 6.5, f"그림 {fignum()} · 이어폰 {len(ie)}개의 평점-인기 산점도 (Scatter Plot). 왼쪽 위가 '만족은 높은데 덜 알려진' 자리")
tip(s, 0.6, 6.55, 5.3, 0.75, "1위는 오른쪽 끝(가장 유명), 숨은 강자는 왼쪽 위(만족 높고 덜 알려짐)에 있어요.")
page_no(s)
notes(s, '[용어] 평점·평점 위치 = 만족도(별점) / 평점 수·인기·노출 = 알려진 정도(별점 남긴 사람 수) / 위치(0~1) = 같은 종류 안에서 몇 등쯤인지 / 숨은 강자 = 같은 종류 안에서 만족도 상위 20%, 알려진 정도 하위 50%\n\n[질문으로 시작]\n> "쇼핑몰 1위 상품, 정말 제일 좋아서 1위일까요? 아니면 많이 보여서 1위일까요?"\n\n[문제]\n> "많이 팔린 상품은 위에 보이고, 위에 보이니까 또 팔립니다. 그러면 산 사람은 더 만족했는데 덜 알려진 상품은 계속 묻힙니다. 그런 상품을 찾아 주는 게 숨은 강자 찾기입니다."\n\n[오른쪽 그림을 가리키며]\n> "이어폰 51개를 찍은 그림입니다. 오른쪽으로 갈수록 많이 알려진 상품, 위로 갈수록 만족도가 높은 상품입니다."\n\n> (오른쪽 끝 진한 점) "여기가 1위입니다. 별점 4.1점, 36만 명이 별점을 남겼습니다."\n\n> (왼쪽 맨 위 큰 점) "여기가 숨은 강자입니다. 별점은 4.2점으로 1위보다 높은데, 별점 남긴 사람은 206명뿐입니다. 같은 브랜드의 다른 모델이에요."\n\n[기준 — 왼쪽 1~5번을 손으로 훑으며]\n> "기준은 간단합니다. 같은 종류끼리 비교해서, 만족도는 상위 20%, 알려진 정도는 하위 50%인 상품입니다. 별점 남긴 사람이 100명은 넘어야 우연이 아니라고 봤습니다."\n\n> "그리고 이 상품을 1위 상품 바로 옆 칸에 보여 줍니다. 1위를 밀어내는 게 아니라, 선택지를 하나 더 주는 거예요."')


s = code_slide("부록 B · ② SQL · 숨은 강자 찾기 (빅쿼리)", "윈도우 함수만으로 한 번에: 두 백분위 · 카테고리 크기 · 인기 1위 → 거르고 카테고리당 1개",
               GEM_SQL, 10.5, side=[("자기 조인 없음", "두 백분위·크기·1위를 한 번의 스캔으로"),
                                    ("상대 위치로 비교", "카테고리마다 다른 리뷰 규모를 0~1로 맞춤"),
                                    ("QUALIFY 한 줄", "카테고리당 1개를 바깥 쿼리 없이"),
                                    ("같은 결과 보장", "동점은 product_id로 순서 고정")],
               cap="products 테이블: ₹·쉼표·% 정리, 중복 제거, 평점 정보가 없는 3개를 뺀 1,348개 제품. cat_leaf = 카테고리 경로의 마지막 단계")
notes(s, '- "인기를 왜 평점 수로 봤나요?" → "이 데이터에는 판매량이나 클릭 기록이 없어서, 별점을 남긴 사람 수를 \'얼마나 알려졌나\'로 대신 썼습니다."\n- "왜 20%, 50%인가요?" → "\'확실히 만족\', \'아직 덜 알려짐\'을 숫자로 옮긴 출발점이고, 실제 서비스에서는 실험으로 조정합니다."\n- "왜 같은 종류끼리만 비교하나요?" → "이어폰은 별점 남긴 사람이 수십만 명, 정수기는 수백 명이면 많은 편이라서, 숫자 그대로 비교하면 이어폰만 이깁니다. 그래서 같은 종류 안에서 몇 등인지로 비교했습니다."\n- "SQL은 어떻게 짰나요?" → 21번 슬라이드를 열고: "같은 종류 안 순위를 구하는 `PERCENT_RANK`를 두 번 써서 만족도 순위와 알려진 정도 순위를 한 번에 구했고, 1위 상품은 `FIRST_VALUE`로 옆에 붙였습니다."')

# ---------- ② 지표로 보면 ----------
gm = json.load(open(f"{TEAM}/gem_metrics.json", encoding="utf-8"))
s = prs.slides.add_slide(BL); light(s)
text(s, 10.7, 0.5, 2.0, 0.35, "작성 · 박근아", size=12, color=TEAL, bold=True, align=PP_ALIGN.RIGHT)
title(s, f"② 지표로 보면 · 만족은 더 높은데, 노출은 {gm['exposure_gap_median_x']:.0f}분의 1", "쏠림을 숫자로 확인하고, 숨은 강자가 실제로 '더 만족스럽고 덜 알려진' 상품인지 검증했다")
kpis = [(f"{gm['top10pct_share']:.0f}%", "쏠림", "상위 10% 상품이 전체 평점 수의 61%를 가져간다. 인기 하위 50%는 10%뿐"),
        (f"{gm['gem_ge_best_pct']:.0f}%", "만족 우위", f"숨은 강자 23개 중 21개가 1위보다 평점이 같거나 높다 (중앙값 +{gm['rating_gain_median']})"),
        (f"{gm['exposure_gap_median_x']:.0f}배", "노출 격차", f"1위의 평점 수가 숨은 강자의 중앙값 49배, 이어폰은 {gm['exposure_gap_max_x']:,.0f}배"),
        (f"{gm['gem_cats']} / {gm['eligible_cats']}", "커버리지", f"비교 가능한 카테고리 {gm['eligible_cats']}개 중 {gm['gem_cats']}개(60.5%)에서 숨은 강자를 찾음")]
for i, (big, lab, desc) in enumerate(kpis):
    x = 0.6 + i * 3.06
    box(s, x, 1.75, 2.86, 2.35, fill=WHITE, line=LINE)
    text(s, x + 0.22, 1.85, 2.5, 0.75, big, size=34, color=TEAL, bold=True)
    text(s, x + 0.22, 2.62, 2.5, 0.38, lab, size=15, color=DEEP, bold=True)
    text(s, x + 0.22, 3.0, 2.45, 1.05, desc, size=11, color=INK, line=1.05)
caption(s, 0.6, 4.15, 12.1, f"오프라인 지표 · 정제 후 1,348개 상품 기준, 판다스로 계산 · 1위 = 같은 세부 카테고리에서 평점 수가 가장 많은 상품")
rows = [("지표 구분", "지표", "지금 기준선 (오프라인)", "실험에서 볼 것"),
        ("성공 지표", "추천 상품 구매자의 구매 후 평점 · 30일 재구매율", f"숨은 강자 평점이 1위보다 +{gm['rating_gain_median']} (중앙값)", "1위 구매자보다 같거나 높은가"),
        ("보조 지표", "인기 하위 50% 상품의 판매 비중 (롱테일)", f"리뷰 비중 {gm['bottom50_review_share']:.0f}%", "비중이 늘어나는가"),
        ("가드레일", "카테고리 전체 매출 · 반품률", "—", "줄거나 늘지 않는가 (비열등)"),
        ("운영 지표", "졸업률: 숨은 강자가 인기 위치 0.5를 넘어 목록에서 빠지는 비율", "커버리지 60.5% (23/38)", "순환이 돌아가는가")]
tbl = s.shapes.add_table(len(rows), 4, Inches(0.6), Inches(4.55), Inches(12.1), Inches(2.35)).table
for ci, w_ in enumerate([1.5, 4.6, 3.2, 2.8]): tbl.columns[ci].width = Inches(w_)
for ri, row in enumerate(rows):
    for ci, val in enumerate(row):
        c = tbl.cell(ri, ci); c.fill.solid()
        c.fill.fore_color.rgb = rgb(DEEP if ri == 0 else (MINT_XL if ci == 0 else WHITE))
        c.margin_left = c.margin_right = Inches(0.1); c.margin_top = c.margin_bottom = Inches(0.03); c.vertical_anchor = MSO_ANCHOR.MIDDLE
        pg = c.text_frame.paragraphs[0]; r = pg.add_run(); r.text = val
        font(r, 12, WHITE if ri == 0 else (DEEP if ci == 0 else INK), bold=(ri == 0 or ci == 0))
page_no(s)
notes(s, '[10쪽 · 약 50초 · 위에서 아래로 하나씩 짚기]\n\n(제목) "이 장의 결론은 제목 한 줄입니다. 만족은 1위보다 높은데, 아는 사람은 49분의 1입니다. 숫자 네 개로 보여 드리겠습니다."\n\n(첫째 카드 61% 쏠림) "쏠림은 관심이 몇몇 상품에만 몰려 있다는 뜻입니다. 상품이 100개라면 위쪽 10개가 전체 별점의 61%를 가져가고, 아래쪽 절반 50개는 다 합쳐도 10%뿐입니다. 그래서 대부분 상품은 눈에 띌 기회가 없습니다."\n\n(둘째 카드 91% 만족 우위) "우리가 찾은 숨은 강자 23개를 각 종류의 1위와 비교했더니, 21개가 별점이 같거나 더 높았습니다. 덜 알려졌을 뿐, 품질은 1위만큼 좋다는 뜻입니다."\n\n(셋째 카드 49배 노출 격차) "그런데 별점을 남긴 사람 수는 1위가 49배 많습니다. 1위를 100명이 알 때 숨은 강자는 2명만 아는 셈입니다. 이어폰은 차이가 1,766배나 됩니다."\n\n(넷째 카드 23/38 커버리지) "비교할 만큼 상품이 있는 38개 종류 중 23개에서 숨은 강자를 찾았습니다. 10개 중 6개꼴로 쓸 수 있는 방법입니다."\n\n(카드 아래 작은 글씨) "모두 오늘 데이터 1,348개 상품으로 직접 계산한 숫자입니다."\n\n(아래 표) "아래 표는 실제 서비스에 넣으면 무엇으로 성공을 판단할지입니다.\n- 성공 지표: 클릭이 아니라, 산 사람이 만족했는지와 다시 샀는지를 봅니다.\n- 보조 지표: 덜 알려진 상품의 판매 비중이 지금 10%에서 늘어나는지 봅니다.\n- 가드레일: 안전장치입니다. 카테고리 전체 매출이 줄지 않는지, 반품이 늘지 않는지 봅니다.\n- 운영 지표, 졸업률: 숨은 강자가 유명해져서 목록에서 빠지는 비율입니다. 졸업이 많을수록 잘 작동하는 겁니다."\n\n(정리 한 줄) "정리하면, 품질은 1위만큼 좋은데 49분의 1만 아는 상품이 23개 종류에 있고, 그 상품을 1위 옆에 보여 주자는 것이 이 추천입니다."\n\n(질문 대비) 여기서 \'노출\'은 별점을 남긴 사람 수로 잰 값입니다. 실제 노출 기록은 데이터에 없습니다.')

# 11. 추천 ② 결과
s = prs.slides.add_slide(BL); light(s)
text(s, 0.6, 6.98, 10.5, 0.3, "실행 결과 · 덕디비에서 실행 · 판다스로 독립 계산해 10개 순서까지 일치", size=11, color=TEAL, bold=True)
title(s, "② 결과 · 23개 카테고리에서 숨은 강자를 찾았다", "틈이 클수록 '만족은 높은데 덜 알려진' 정도가 크다 (상위 10개)")
g = gems.iloc[::-1]
cd = CategoryChartData(); cd.categories = list(g.leaf); cd.add_series("틈", [float(v) for v in g.gap2])
ch = s.shapes.add_chart(XL_CHART_TYPE.BAR_CLUSTERED, Inches(0.6), Inches(1.75), Inches(6.2), Inches(4.65), cd).chart
style_chart(ch)
pl = ch.plots[0]; pl.gap_width = 35; pl.has_data_labels = True
pl.data_labels.number_format = '0.00'; pl.data_labels.number_format_is_linked = False
pl.data_labels.font.size = Pt(12); pl.data_labels.font.color.rgb = rgb(INK); pl.data_labels.position = XL_LABEL_POSITION.OUTSIDE_END
for i in range(len(g)):
    pt = pl.series[0].points[i]; pt.format.fill.solid(); pt.format.fill.fore_color.rgb = rgb(TEAL if i >= len(g) - 3 else MINT)
ch.value_axis.visible = False; ch.value_axis.has_major_gridlines = False; ch.value_axis.minimum_scale = 0; ch.value_axis.maximum_scale = 1.05
ch.category_axis.tick_labels.font.size = Pt(11); ch.category_axis.format.line.color.rgb = rgb(LINE)
caption(s, 0.6, 6.45, 6.2, f"그림 {fignum()} · 카테고리별 숨은 강자의 틈 가로 막대그래프 (Bar Chart)")
for i, (_, rw) in enumerate(gems.head(3).iterrows()):
    y = 1.75 + i * 1.6
    box(s, 7.2, y, 5.5, 1.42, fill=WHITE, line=LINE)
    text(s, 7.45, y + 0.1, 5.0, 0.35, f"{rw.leaf} · {int(rw.cn)}개 중", size=12, color=TEAL, bold=True)
    text(s, 7.45, y + 0.42, 5.0, 0.45, short(rw["name"], 44), size=14, color=DEEP, bold=True)
    text(s, 7.45, y + 0.88, 5.0, 0.45, [[(f"평점 {rw.r} · 평점 수 {int(rw.n):,}   ", {"color": INK}), (f"옆 칸: {short(best[rw.leaf], 26)}", {"color": GRAY})]], size=12)
page_no(s)
notes(s, '"23개 종류에서 찾았고, 그중 차이가 큰 10개입니다. 막대가 길수록 \'만족은 높은데 덜 알려진\' 정도가 큽니다."\n\n> (USBCables를 가리키며) "상품이 159개로 경쟁이 가장 치열한 USB 케이블에서도 숨은 강자가 나왔습니다."\n\n> "이 결과는 다른 도구(판다스)로 처음부터 다시 계산해서 10개 모두 순서까지 똑같이 나오는 것을 확인했습니다."\n\n[마무리]\n> "추천은 정답을 하나 골라 주는 게 아니라, 고객이 못 본 좋은 선택지를 보여 주는 일이라고 생각했습니다. 감사합니다."')



# ---------- ③ 로직 + 자카드 그림 ----------
s = prs.slides.add_slide(BL); light(s)
text(s, 10.7, 0.5, 2.0, 0.35, "작성 · 장채은", size=12, color=TEAL, bold=True, align=PP_ALIGN.RIGHT)
text(s, 10.2, 0.85, 2.5, 0.3, "SQL 전문 · 부록 C", size=11, color=GRAY, align=PP_ALIGN.RIGHT)
title(s, "③ 더 저렴한 제품 추천 · 비슷한데 더 싼 다른 브랜드", "상품명을 단어 집합으로 바꿔 자카드 유사도로 '비슷함'을 재고, 더 싸고 평점이 비슷한 것만 남긴다")
lg = [("상품명 → 단어 집합", "소문자 · 3글자 이상 · 불용어(색상, with 등) 제외"),
      ("짝 짓기", "같은 세부 카테고리 · 다른 브랜드 · 더 싼 상품끼리"),
      ("자카드 유사도", "공통 단어 ÷ (A 단어 + B 단어 − 공통 단어)"),
      ("거르기", "유사도 ≥ 0.3 · 평점 ≥ 원본 − 0.1 · 평점 수 ≥ 100"),
      ("원본마다 1개", "유사도 → 평점 순으로 ROW_NUMBER")]
for i, (h, d_) in enumerate(lg):
    y = 1.8 + i * 0.95
    badge(s, 0.6, y + 0.05, str(i + 1))
    text(s, 1.25, y, 4.6, 0.42, h, size=16, color=DEEP, bold=True)
    text(s, 1.25, y + 0.4, 4.6, 0.45, d_, size=13, color=INK)
common = sorted(ta & tb); only_a = sorted(ta - tb); only_b = sorted(tb - ta)
cx, cy, r_ = 9.45, 3.95, 1.75
box(s, cx - 2.75, cy - r_, 2 * r_, 2 * r_, fill=MINT, shape=MSO_SHAPE.OVAL, alpha=45)
box(s, cx - 0.75, cy - r_, 2 * r_, 2 * r_, fill=EMER, shape=MSO_SHAPE.OVAL, alpha=40)
text(s, cx - 2.6, cy - 1.0, 1.75, 2.0, [" ".join(only_a[i:i + 2]) for i in range(0, len(only_a), 2)], size=11, color=INK, align=PP_ALIGN.CENTER, anchor=MSO_ANCHOR.MIDDLE, space=1)
text(s, cx - 0.85, cy - 1.1, 1.7, 2.2, common, size=12, color=DEEP, bold=True, align=PP_ALIGN.CENTER, anchor=MSO_ANCHOR.MIDDLE, space=1)
text(s, cx + 0.95, cy - 1.0, 1.75, 2.0, [" ".join(only_b[i:i + 2]) for i in range(0, len(only_b), 2)], size=11, color=INK, align=PP_ALIGN.CENTER, anchor=MSO_ANCHOR.MIDDLE, space=1)
text(s, cx - 2.75, 1.75, 2.6, 0.5, [[(f"원본 ₹{int(ex.original_price):,}", {"bold": True, "color": DEEP})], [(short(ex.original_product, 30), {"size": 11, "color": GRAY})]], size=13, space=0)
text(s, cx + 0.3, 1.75, 2.6, 0.5, [[(f"대체품 ₹{int(ex.alternative_price):,}", {"bold": True, "color": DEEP})], [(short(ex.alternative_product, 30), {"size": 11, "color": GRAY})]], size=13, space=0)
text(s, 6.6, 5.85, 6.1, 0.5, [[(f"유사도 = {len(common)} ÷ ({len(ta)} + {len(tb)} − {len(common)}) = {len(common)/(len(ta)+len(tb)-len(common)):.2f}", {"bold": True, "color": DEEP}),
                               (f"  ·  {ex.saving_pct:.0f}% 절약 · 평점 {ex.original_rating}→{ex.alternative_rating}", {"color": TEAL, "bold": True})]], size=13)
caption(s, 6.6, 6.35, 6.1, f"그림 {fignum()} · 상품명 단어 집합의 벤 다이어그램 (Venn Diagram). 가운데가 공통 단어, 실제 데이터의 한 쌍")
tip(s, 0.6, 6.55, 5.3, 0.75, "두 상품 이름에 같은 단어가 많을수록 비슷한 물건으로 봐요.")
page_no(s)
notes(s, "상품명을 단어 집합으로 바꿔 두 상품이 얼마나 겹치는지 잰다. 같은 세부 카테고리, 다른 브랜드, 더 싼 상품끼리만 짝지어 자기 조인의 크기를 줄인다.")

# ---------- ③ SQL (2장) ----------
_al = ALT_SQL.split("\n"); _m = next(i for i, l in enumerate(_al) if l.startswith("scored AS ("))
s = code_slide("부록 C · ③ SQL (1/2) · 더 저렴한 제품 추천 (빅쿼리)", "상품명 → 단어 배열 → 같은 카테고리 · 다른 브랜드 · 더 싼 상품끼리 짝 짓고 공통 단어 세기",
               "\n".join(_al[:_m]), 11, cols=2, cap="정제 뷰 sales_clean: ₹ · % · 쉼표를 정규식으로 지우고 숫자로, 중복 product_id 제거, 평점 정보가 없는 상품 제외")
notes(s, "단어 배열은 ARRAY(SELECT DISTINCT ...)로 만들고, 교집합 크기는 UNNEST 두 개로 센다.")
s = code_slide("부록 C · ③ SQL (2/2) · 더 저렴한 제품 추천 (빅쿼리)", "자카드 유사도 계산 → 비슷함 · 품질 · 검증 조건으로 거르기 → 원본마다 1개",
               "\n".join(_al[_m:]), 11, cols=2, cap="자카드 = 공통 단어 수 ÷ (A 단어 수 + B 단어 수 − 공통 단어 수). 0은 전혀 다름, 1은 단어가 모두 같음")
notes(s, "유사도 0.3 이상, 평점이 원본보다 0.1 넘게 낮지 않고, 평점 수 100건 이상인 대체품만 남긴다.")

# ---------- ③ 결과 ----------
s = prs.slides.add_slide(BL); light(s)
text(s, 0.6, 6.98, 10.5, 0.3, "실행 결과 · 빅쿼리 쿼리를 덕디비로 옮겨 실행 · 판다스로 독립 대조", size=11, color=TEAL, bold=True)
title(s, f"③ 결과 · {alt_sum['originals_with_alt']}개 상품에 더 싼 대체품을 찾았다", f"절약률 중앙값 약 19%(동점 선택에 따라 ±1%p) · 유사도 중앙값 {alt_sum['median_similarity']:.2f} · 세부 카테고리 {alt_sum['leaf_cats']}개")
ac = alt_cat.iloc[::-1]
cd = CategoryChartData(); cd.categories = list(ac.index); cd.add_series("상품 수", [int(v) for v in ac.values])
ch = s.shapes.add_chart(XL_CHART_TYPE.BAR_CLUSTERED, Inches(0.6), Inches(1.75), Inches(5.6), Inches(4.55), cd).chart
style_chart(ch)
pl = ch.plots[0]; pl.gap_width = 40; pl.has_data_labels = True
pl.data_labels.font.size = Pt(13); pl.data_labels.font.bold = True; pl.data_labels.font.color.rgb = rgb(INK)
pl.data_labels.position = XL_LABEL_POSITION.OUTSIDE_END
for i in range(len(ac)):
    pt = pl.series[0].points[i]; pt.format.fill.solid(); pt.format.fill.fore_color.rgb = rgb(TEAL if i >= len(ac) - 2 else MINT)
ch.value_axis.visible = False; ch.value_axis.has_major_gridlines = False
ch.category_axis.tick_labels.font.size = Pt(12); ch.category_axis.format.line.color.rgb = rgb(LINE)
caption(s, 0.6, 6.35, 5.6, f"그림 {fignum()} · 대체품을 찾은 상품의 세부 카테고리 가로 막대그래프 (Bar Chart). 상위 6개")
for i, rw in enumerate(good):
    y = 1.75 + i * 1.6
    box(s, 6.6, y, 6.1, 1.42, fill=WHITE, line=LINE)
    text(s, 6.85, y + 0.1, 5.6, 0.35, f"{rw.leaf_category} · 유사도 {rw.similarity:.2f}", size=12, color=TEAL, bold=True)
    text(s, 6.85, y + 0.42, 5.6, 0.45, [[(f"₹{int(rw.original_price):,} → ₹{int(rw.alternative_price):,}", {"bold": True, "color": DEEP, "size": 18}),
                                         (f"   {rw.saving_pct:.0f}% 절약 · 평점 {rw.original_rating} → {rw.alternative_rating}", {"color": INK, "size": 13})]], size=14)
    text(s, 6.85, y + 0.92, 5.6, 0.4, f"{short(rw.original_product, 26)}  →  {short(rw.alternative_product, 26)}", size=11, color=GRAY)
page_no(s)
notes(s, "케이블, TV, 리모컨처럼 이름이 정형화된 카테고리에서 대체품이 많이 나온다. 덕디비로 옮겨 실행한 결과다. 원 쿼리의 중복 제거가 category 정렬이라 남는 행이 실행마다 달라질 수 있어 행 순서로 고정했다.")

# 12. 쿼리 최적화와 검증
s = prs.slides.add_slide(BL); light(s)
title(s, "쿼리 최적화와 검증 · 빠르게, 그리고 같은 답이 나오게", "정제는 한 번, 조인은 줄이고, 결과는 다른 도구로 다시 계산해 맞춰 봤다")
cards = [("공통", ["정제 뷰 하나를 재사용", "문자 처리는 한 번만", "CTE로 단계 나누기"]),
         ("① 가격대 × 항목별", ["구간 범위는 GROUP BY 한 번", "칸별 중앙값을 직접 계산", "작은 칸은 미리 제외"]),
         ("② 숨은 강자 찾기", ["한 번의 스캔으로 계산", "자기 조인 없이 윈도우 함수", "QUALIFY 한 줄로 1개"]),
         ("③ 더 저렴한 제품 추천", ["조인 조건으로 짝을 미리 줄임", "단어 배열을 한 번만 만듦", "공통 2개 미만은 먼저 제외"])]
for i, (h, items) in enumerate(cards):
    x = 0.6 + i * 3.06
    box(s, x, 1.75, 2.86, 3.2, fill=WHITE, line=LINE)
    text(s, x + 0.2, 1.95, 2.5, 0.45, h, size=15, color=DEEP, bold=True)
    for j, it in enumerate(items):
        badge(s, x + 0.2, 2.6 + j * 0.75, str(j + 1), d_=0.34, fill=EMER, size=11)
        text(s, x + 0.65, 2.57 + j * 0.75, 2.1, 0.7, it, size=12, color=INK, line=1.0)
box(s, 0.6, 5.2, 12.1, 1.5, fill=DEEP)
for i, (big, lab) in enumerate([("10 / 10", "② 판다스 독립 계산과 순서까지 일치"),
                                ("1,351", "전처리 재실행으로 제품 수 재현"),
                                ("89~90", "① 가격 동점 40개가 구간에 임의로 나뉨 → 정렬 기준 보강 필요"),
                                (f"{alt_sum['originals_with_alt']}", "③ 판다스와 원본 284개 일치 · 동점 대체품은 실행마다 임의 선택")]):
    x = 0.9 + i * 3.0
    text(s, x, 5.32, 2.8, 0.65, big, size=28, color=MINT, bold=True)
    text(s, x, 5.98, 2.8, 0.6, lab, size=12, color=MINT_L, line=1.0)
page_no(s)
notes(s, "숨은 강자 찾기는 덕디비로 실행한 결과를 판다스로 처음부터 따로 계산해 10개 상품과 순서가 모두 같음을 확인했다. 예산별 가성비는 SQLite로 다시 실행해 결과를 재현했다.")

# 13. 실제 서비스 설계
s = prs.slides.add_slide(BL); light(s)
title(s, "실제 서비스로 · 어디에, 누구에게, 무엇으로 성공을 재나", "성공 지표는 클릭률이 아니라 구매 이후의 만족과 재방문이다")
rows = [("", "① 가격대 × 항목별", "② 숨은 강자 찾기", "③ 더 저렴한 제품 추천"),
        ("보여 줄 위치", "검색 결과의 예산 필터 상단", "카테고리, 인기 1위 옆 칸", "상품 상세, 가격 바로 아래"),
        ("대상 고객", "예산을 정한 고객 (신규 포함)", "같은 종류를 비교하는 고객", "가격 때문에 망설이는 고객"),
        ("갱신 주기", "매일 (가격 변동)", "매주 (평점 누적 속도)", "매일 (가격) · 새 상품 등록 시"),
        ("새 상품 문제", "평점 수가 칸 중앙값을 넘으면 진입", "평점 수 100건을 넘으면 진입", "평점 수 100건을 넘으면 대체품 후보"),
        ("성공 지표", "예산 필터 이용 고객의 30일 재구매율", "구매자의 구매 후 평점 · 재구매율", "이탈하려던 고객의 구매 전환 · 재방문"),
        ("가드레일", "반품률 · 객단가", "카테고리 매출 · 반품률", "객단가 하락 · 원본 판매자 매출"),
        ("A/B 실험", "가격순 정렬 vs 가성비 추천", "1위만 vs 1위 + 숨은 강자", "대체품 미노출 vs 노출")]
tbl = s.shapes.add_table(len(rows), 4, Inches(0.6), Inches(1.75), Inches(12.1), Inches(5.0)).table
tbl.columns[0].width = Inches(1.8)
for ci in (1, 2, 3): tbl.columns[ci].width = Inches(3.433)
for ri, row in enumerate(rows):
    for ci, val in enumerate(row):
        c = tbl.cell(ri, ci); c.fill.solid()
        c.fill.fore_color.rgb = rgb(DEEP if ri == 0 else (MINT_XL if ci == 0 else WHITE))
        c.margin_left = c.margin_right = Inches(0.12); c.vertical_anchor = MSO_ANCHOR.MIDDLE
        pg = c.text_frame.paragraphs[0]; r = pg.add_run(); r.text = val
        font(r, 13 if ri == 0 else 12, WHITE if ri == 0 else (DEEP if ci == 0 else INK), bold=(ri == 0 or ci == 0))
page_no(s)
notes(s, "세 추천은 화면도 대상도 다르다. 효과는 클릭률이 아니라 재구매와 구매 후 만족으로 재고, A/B 실험으로 확인한다. 데이터에 구매 기록이 없으므로 이 지표는 실제 서비스에서 측정할 설계다.")

# 14. 비즈니스 관점 + 한계
s = prs.slides.add_slide(BL); light(s)
title(s, "비즈니스 관점에서 보면 · 그리고 남은 과제", "세 추천은 '예산 안에서 고르기', '더 나은 선택 발견', '더 싸게 사기'를 나눠 맡는다")
biz = [("고객", "예산 안의 실패 없는 선택, 1위 말고도 좋은 대안, 같은 품질에 더 싼 값"),
       ("플랫폼", "인기 쏠림을 줄여 상품 다양성을 지키고, 만족한 고객의 재방문을 늘림"),
       ("판매자", "작은 판매자와 새 상품에게 노출 기회")]
box(s, 0.6, 1.75, 5.9, 4.95, fill=DEEP)
text(s, 0.9, 1.95, 5.4, 0.45, "누구에게 어떤 가치인가", size=17, color=MINT, bold=True)
for i, (h, d_) in enumerate(biz):
    y = 2.6 + i * 1.3
    text(s, 0.9, y, 5.4, 0.42, h, size=18, color=WHITE, bold=True)
    text(s, 0.9, y + 0.45, 5.4, 0.75, d_, size=14, color=MINT_L, line=1.05)
lim = [("구매·클릭·날짜 기록이 없다", "평점 수를 인기의 대리 지표로 썼다. 실제 서비스에서는 판매량·조회 수로 바꾼다"),
       ("③ 이름만으로는 크기·모델을 못 가린다", "65인치 TV에 32인치 TV, 아이폰14 프로맥스 케이스에 아이폰13 케이스가 나옴. 숫자 규격을 함께 맞춘다"),
       ("같은 상품의 변형이 겹친다", "boAt Bassheads 100 빨강·검정이 함께 추천됨. 리뷰어 목록이 같은 변형 94묶음을 하나로 합친다"),
       ("기준값은 출발점이다", "평점 4.0, 상위 20% · 하위 50%, 유사도 0.3은 A/B 실험으로 조정한다")]
for i, (h, d_) in enumerate(lim):
    y = 1.75 + i * 1.25
    badge(s, 6.9, y + 0.05, str(i + 1), fill=EMER)
    text(s, 7.55, y, 5.2, 0.42, h, size=16, color=DEEP, bold=True)
    text(s, 7.55, y + 0.42, 5.2, 0.8, d_, size=13, color=INK, line=1.05)
page_no(s)
notes(s, "가치는 고객·플랫폼·판매자 세 쪽에서 본다. 한계는 숨기지 않는다. 특히 변형 상품 중복은 리뷰어 목록이 똑같은 상품을 묶으면 바로 고칠 수 있다(94묶음, 259개 제품).")

# 15. 다시 결론 + 닫는 질문
s = prs.slides.add_slide(BL); dark(s)
text(s, 0.8, 0.9, 11, 0.4, "다시, 결론", size=14, color=MINT, bold=True)
text(s, 0.8, 1.35, 11.6, 1.3, "같은 데이터에서도, 고객의 순간이 다르면 추천의 비교 단위와 SQL이 달라야 한다", size=26, color=WHITE, bold=True, line=1.1)
for i, t in enumerate(["데이터 특성(쏠림 · 규모 차이 · 표본 부족)을 그대로 쿼리의 규칙으로 옮겼다",
                       "① 예산 칸 안의 중앙값, ② 카테고리 안 백분위, ③ 상품명 자카드 유사도로 서로 다른 구조를 썼다",
                       "효과는 클릭이 아니라 재구매와 구매 후 만족으로, A/B 실험으로 확인한다"]):
    badge(s, 0.8, 2.95 + i * 0.75, str(i + 1), d_=0.42, fill=EMER, size=13)
    text(s, 1.4, 2.93 + i * 0.75, 10.8, 0.5, t, size=16, color=MINT_L)
box(s, 0.8, 5.25, 11.7, 1.35, fill=WHITE, alpha=12)
text(s, 1.1, 5.4, 11.2, 0.4, "닫는 질문", size=13, color=MINT, bold=True)
text(s, 1.1, 5.78, 11.2, 0.7, "우리 서비스의 추천은, 고객이 지금 어떤 순간에 있는지 알고 있나요?", size=24, color=WHITE, bold=True)
notes(s, "다시 결론과 핵심 정리 세 가지, 그리고 청중이 자기 조직에 되물을 질문으로 닫는다.")

s = code_slide("부록 D · 공통 전처리 SQL 전체 (SQLite)", "정제 뷰 amazon_clean: 중복 제거 → 문자 정리 → 카테고리 1·2단계 분해 → 숫자 변환 → 리뷰 수",
               PREP_SQL, 10.0, cols=2, cap="원본은 모든 열을 문자 그대로 읽어 적재(dtype=str). 숫자인지 GLOB으로 먼저 확인한 뒤 변환해, '|' 같은 이상값은 NULL이 된다")
notes(s, "부록. 질문이 나오면 보여 줄 전처리 원문.")

s = prs.slides.add_slide(BL); dark(s)
text(s, 0.8, 1.7, 11, 0.5, "부록", size=16, color=MINT, bold=True)
text(s, 0.8, 2.2, 11.5, 1.0, "SQL 코드 전문", size=40, color=WHITE, bold=True)
for i, t in enumerate(["A · ① 가격대 × 항목별 추천 상품 (SQLite) · 현지훈",
                       "B · ② 숨은 강자 찾기 (빅쿼리) · 박근아",
                       "C · ③ 더 저렴한 제품 추천 (빅쿼리) · 장채은",
                       "D · 공통 전처리 (SQLite)"]):
    text(s, 0.8, 3.5 + i * 0.6, 11, 0.5, t, size=18, color=MINT_L)
notes(s, "부록. 본문에서는 로직과 결과만 설명하고, 질문이 나오면 해당 코드 슬라이드를 연다.")

def _title(sl):
    for sh in sl.shapes:
        if sh.has_text_frame and sh.text_frame.text.strip():
            return sh.text_frame.text.strip()
    return ""

lst = prs.slides._sldIdLst
ids = list(lst)
sl_by_id = {el: prs.slides[i] for i, el in enumerate(ids)}
main, code, divider = [], [], None
for el in ids:
    t = _title(sl_by_id[el])
    if t.startswith("부록") and "SQL 코드 전문" not in t and t != "부록":
        code.append(el)
    elif t == "부록":
        divider = el
    else:
        main.append(el)
order_key = lambda el: _title(sl_by_id[el])
code.sort(key=lambda el: ("D" in order_key(el)[:4], "전체" in order_key(el), order_key(el)))
for el in ids: lst.remove(el)
for el in main + [divider] + code: lst.append(el)
for i, sl in enumerate(prs.slides, start=1):
    for sh in sl.shapes:
        if sh.has_text_frame and abs(sh.left - Inches(12.35)) < 5000 and abs(sh.top - Inches(7.0)) < 5000:
            sh.text_frame.paragraphs[0].runs[0].text = str(i)

prs.save(OUT)
print("saved", OUT, "slides:", len(prs.slides), "figs:", fig[0])
