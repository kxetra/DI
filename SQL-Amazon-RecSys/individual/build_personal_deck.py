"""개인 과제 발표 자료(PPTX) 생성: 추천 시스템 5개 + 근거 쿼리, 결과, 시각화, SQL 부록.
사용: python build_personal_deck.py <amazon.csv> <출력 pptx>
"""
import sys, pathlib, re, json
HERE = pathlib.Path(__file__).parent
sys.path.insert(0, str(HERE.parent / "common")); sys.path.insert(0, str(HERE))
import pandas as pd, numpy as np
from deck_style import *
import deck_style as DS
from runner import run, bigquery_sql, blocks, query_text

CSV, OUT = sys.argv[1], sys.argv[2]
res, con = run(CSV)
P = con.sql("SELECT * FROM products").df()
N = len(P)
q0 = res["Q0c"].iloc[0]


def tbl(slide, rows, x, y, w, h, colw, size=12, head_size=13, first_col=True):
    t = slide.shapes.add_table(len(rows), len(rows[0]), Inches(x), Inches(y), Inches(w), Inches(h)).table
    for ci, cw in enumerate(colw): t.columns[ci].width = Inches(cw)
    for ri, row in enumerate(rows):
        for ci, val in enumerate(row):
            c = t.cell(ri, ci); c.fill.solid()
            c.fill.fore_color.rgb = rgb(DEEP if ri == 0 else (MINT_XL if (ci == 0 and first_col) else WHITE))
            c.margin_left = c.margin_right = Inches(0.08); c.margin_top = c.margin_bottom = Inches(0.03)
            c.vertical_anchor = MSO_ANCHOR.MIDDLE
            pg = c.text_frame.paragraphs[0]; r = pg.add_run(); r.text = str(val)
            font(r, head_size if ri == 0 else size, WHITE if ri == 0 else (DEEP if (ci == 0 and first_col) else INK), bold=(ri == 0 or (ci == 0 and first_col)))
    return t


def bar(slide, cats, vals, x, y, w, h, horizontal=True, fmt=None, colors=None, maxv=None, reverse=False):
    if reverse: cats, vals, colors = cats[::-1], vals[::-1], (colors[::-1] if colors else None)
    cd = CategoryChartData(); cd.categories = cats; cd.add_series("값", vals)
    ch = slide.shapes.add_chart(XL_CHART_TYPE.BAR_CLUSTERED if horizontal else XL_CHART_TYPE.COLUMN_CLUSTERED,
                                Inches(x), Inches(y), Inches(w), Inches(h), cd).chart
    style_chart(ch)
    pl = ch.plots[0]; pl.gap_width = 40; pl.has_data_labels = True
    if fmt: pl.data_labels.number_format = fmt; pl.data_labels.number_format_is_linked = False
    pl.data_labels.font.size = Pt(12); pl.data_labels.font.bold = True; pl.data_labels.font.color.rgb = rgb(INK)
    pl.data_labels.position = XL_LABEL_POSITION.OUTSIDE_END
    for i in range(len(vals)):
        pt = pl.series[0].points[i]; pt.format.fill.solid()
        pt.format.fill.fore_color.rgb = rgb(colors[i] if colors else TEAL)
    ch.value_axis.visible = False; ch.value_axis.has_major_gridlines = False
    if maxv: ch.value_axis.maximum_scale = maxv
    ch.value_axis.minimum_scale = 0
    ch.category_axis.tick_labels.font.size = Pt(11); ch.category_axis.format.line.color.rgb = rgb(LINE)
    return ch


def doughnut(slide, labels, vals, x, y, w, h, cols):
    cd = CategoryChartData(); cd.categories = labels; cd.add_series("값", vals)
    ch = slide.shapes.add_chart(XL_CHART_TYPE.DOUGHNUT, Inches(x), Inches(y), Inches(w), Inches(h), cd).chart
    style_chart(ch); ch.has_legend = True; ch.legend.position = XL_LEGEND_POSITION.BOTTOM; ch.legend.include_in_layout = False
    ch.legend.font.size = Pt(12)
    pl = ch.plots[0]; pl.has_data_labels = True
    dl = pl.data_labels; dl.show_value = True; dl.show_percentage = True; dl.show_category_name = False
    dl.font.size = Pt(15); dl.font.bold = True
    for i, c in enumerate(cols):
        pt = pl.series[0].points[i]; pt.format.fill.solid(); pt.format.fill.fore_color.rgb = rgb(c)
        pt.data_label.font.size = Pt(15); pt.data_label.font.bold = True
        pt.data_label.font.color.rgb = rgb(WHITE if c in (DEEP, DEEP2, TEAL) else DEEP)
    return ch


def steps(slide, items, x=0.6, y=1.8, w=4.9, gap=0.95):
    for i, (h, d_) in enumerate(items):
        yy = y + i * gap
        badge(slide, x, yy + 0.05, str(i + 1))
        text(slide, x + 0.65, yy, w, 0.42, h, size=16, color=DEEP, bold=True)
        text(slide, x + 0.65, yy + 0.4, w, 0.5, d_, size=13, color=INK, line=1.0)


def label_right(slide, t):
    text(slide, 9.7, 0.5, 3.0, 0.35, t, size=12, color=TEAL, bold=True, align=PP_ALIGN.RIGHT)


def source(slide, t="실행 결과 · 빅쿼리 문법 쿼리를 덕디비로 실행 · 판다스로 독립 계산해 대조"):
    text(slide, 0.6, 6.98, 10.5, 0.3, t, size=11, color=TEAL, bold=True)


short = lambda s, k=34: (str(s)[:k].rstrip() + "…") if len(str(s)) > k else str(s)

# ---------- 추가 계산 (시각화용) ----------
rating_bins = [("3.5 이하", (P.rating <= 3.5).sum()), ("3.5~3.8", ((P.rating > 3.5) & (P.rating <= 3.8)).sum()),
               ("3.8~4.0", ((P.rating > 3.8) & (P.rating <= 4.0)).sum()), ("4.0~4.2", ((P.rating > 4.0) & (P.rating <= 4.2)).sum()),
               ("4.2~4.4", ((P.rating > 4.2) & (P.rating <= 4.4)).sum()), ("4.4~4.6", ((P.rating > 4.4) & (P.rating <= 4.6)).sum()),
               ("4.6 초과", (P.rating > 4.6).sum())]
top = P.cat_top.value_counts()
mid76 = ((P.rating > 3.8) & (P.rating <= 4.4)).mean()
top3 = top.head(3).sum() / N
rc_med = int(con.sql("SELECT quantile_disc(rating_count, 0.5) FROM products").fetchall()[0][0])
rc_max = int(P.rating_count.max())
disc_corr = P[["discount_pct", "rating"]].corr(method="spearman").iloc[0, 1]
q1b = res["Q1b"].iloc[0]
d_funnel = con.sql(r"""
WITH base AS (
  SELECT product_id, cat_leaf, price, rating, rating_count,
         len(regexp_extract_all(review_text, 'stopped working|not working|defective|damaged|broke|waste of money|worst|poor quality|not good|disappoint|refund')) AS risk,
         NTILE(4) OVER (PARTITION BY cat_leaf ORDER BY price, product_id) AS pq
  FROM products)
SELECT COUNT(*) AS all_, COUNT(*) FILTER (WHERE pq <= 2) AS f1,
       COUNT(*) FILTER (WHERE pq <= 2 AND rating >= 4.2) AS f2,
       COUNT(*) FILTER (WHERE pq <= 2 AND rating >= 4.2 AND rating_count >= 1000) AS f3,
       COUNT(*) FILTER (WHERE pq <= 2 AND rating >= 4.2 AND rating_count >= 1000 AND risk = 0) AS f4,
       COUNT(DISTINCT cat_leaf) FILTER (WHERE pq <= 2 AND rating >= 4.2 AND rating_count >= 1000 AND risk = 0) AS f5,
       COUNT(*) FILTER (WHERE risk > 0) AS risky
FROM base""").df().iloc[0]
cov_txt = res["Q5"].coverage.iloc[0]; cov_a, cov_b = [int(x) for x in cov_txt.split(" / ")]
P["rpr"] = P.groupby("cat_leaf").rating.transform(lambda s: (s.rank(method="min") - 1) / (len(s) - 1) if len(s) > 1 else s * 0)
P["ppr"] = P.groupby("cat_leaf").rating_count.transform(lambda s: (s.rank(method="min") - 1) / (len(s) - 1) if len(s) > 1 else s * 0)
ie = P[P.cat_leaf == "In-Ear"]
gem_row = ie.sort_values(["rpr", "ppr"], ascending=[False, True])
g2 = res["Q2"]; gem_name = g2[g2.cat_leaf == "In-Ear"].hidden_gem.iloc[0]
gem_ie = ie[ie.product_name == gem_name].iloc[0]
best_ie = ie.sort_values(["rating_count", "product_id"], ascending=[False, True]).iloc[0]
metrics = {"N": N, "mid76": mid76, "top3": top3, "rc_med": rc_med, "rc_max": rc_max, "disc_corr": disc_corr,
           "illusion": [int(q1b.big_discount_but_pricier), int(q1b.big_discount_products), float(q1b.illusion_pct)],
           "funnel": {k: int(v) for k, v in d_funnel.items()}, "coverage": [cov_a, cov_b]}
json.dump(metrics, open(HERE / "results" / "deck_numbers.json", "w", encoding="utf-8"), ensure_ascii=False, indent=1, default=float)

# =========================================================
# 1. 표지
s = prs.slides.add_slide(BL); dark(s)
text(s, 0.8, 1.45, 11.8, 0.4, "AI 데이터 인텔리전스 2기 · M07 SQL 프로젝트 · Amazon 판매 데이터로 추천 시스템 설계하기 · 개인 과제", size=14, color=MINT, bold=True)
text(s, 0.8, 2.15, 11.5, 1.9, [[("같은 데이터,", {})], [("다섯 개의 구매 순간", {})]], size=46, color=WHITE, bold=True, space=0, line=1.05)
text(s, 0.8, 4.2, 12.0, 0.5, "믿고 · 발견하고 · 함께 사고 · 처음 성공하고 · 다시 돌아오게, 고객 여정으로 설계한 SQL 추천 시스템", size=19, color=MINT_L)
box(s, 0.8, 5.35, 5.6, 0.9, fill=WHITE, alpha=12)
text(s, 1.05, 5.47, 5.3, 0.7, [[("박근아", {"bold": True, "color": WHITE, "size": 20}), ("     2026. 12. 1. (화)", {"bold": True, "color": MINT_L, "size": 18})]], size=18, anchor=MSO_ANCHOR.MIDDLE)
text(s, 0.8, 6.5, 9, 0.4, "빅쿼리 문법 · 덕디비 실행 · 판다스 독립 검증 · C3팀", size=12, color=MINT)
notes(s, "개인 과제 표지. 같은 데이터에서 고객 여정의 다섯 순간을 돕는 추천 다섯 개를 설계했다.")

# 2. 여는 질문 + 결론
s = prs.slides.add_slide(BL); light(s)
text(s, 0.6, 0.55, 12, 0.5, "여는 질문", size=14, color=TEAL, bold=True)
text(s, 0.6, 0.95, 12.1, 1.0, "같은 데이터로, 고객의 어떤 순간을 도울 수 있을까?", size=32, color=DEEP, bold=True)
text(s, 0.6, 1.9, 12.1, 0.9, [[("결론 먼저  ", {"bold": True, "color": TEAL}),
                               ("평점을 그대로 줄 세우지 않고, 데이터에서 찾은 다섯 가지 사실에서 출발해 고객 여정의 다섯 순간을 하나씩 돕는 추천을 만들었다. 다섯 개는 SQL 구조부터 서로 다르다.", {})]], size=16)
cards = [("A", "믿고", "진짜 할인", "할인율 착시 35%"), ("B", "발견하고", "숨은 강자 찾기", "대분류 3개에 97% 쏠림"),
         ("C", "함께 사고", "함께 챙기는 짝꿍", "상품 단위 신호 없음"), ("D", "처음 성공하고", "첫 번째 행복한 경험", "리뷰 41%에 불만 단어"),
         ("E", "다시 돌아오게", "같은 값, 더 큰 만족", "낮은 평점 62%는 대안 없음")]
for i, (k, moment, name, fact) in enumerate(cards):
    x = 0.6 + i * 2.46
    box(s, x, 3.0, 2.3, 3.0, fill=WHITE, line=LINE)
    badge(s, x + 0.2, 3.2, k, d_=0.55, size=17)
    text(s, x + 0.2, 3.9, 2.0, 0.4, moment, size=13, color=TEAL, bold=True)
    text(s, x + 0.2, 4.3, 2.0, 0.8, name, size=15, color=DEEP, bold=True, line=1.0)
    text(s, x + 0.2, 5.15, 2.0, 0.75, "출발점 · " + fact, size=11, color=GRAY, line=1.05)
text(s, 0.6, 6.3, 12.1, 0.5, [[("고객 여정  ", {"bold": True, "color": TEAL}), ("믿고(A) → 발견하고(B) → 함께 사고(C) → 처음 성공하고(D) → 다시 돌아오게(E)", {})]], size=15)
page_no(s)
notes(s, "다섯 개 모두 데이터에서 직접 찾은 사실에서 출발한다. 할인율 착시, 대분류 쏠림, 상품 단위 신호 부족, 리뷰 속 불만, 대안이 없는 낮은 평점 상품.")

# 3. 데이터 한눈에
s = prs.slides.add_slide(BL); light(s)
title(s, "데이터 한눈에 · 평점은 몰려 있고, 평점 수는 1만 배 차이 난다", "평점만으로 줄 세우면 0.1점 차이로 순위가 갈리고, 리뷰 몇 건짜리 고평점이 앞에 선다")
stats = [(f"{int(q0.raw_rows):,} → {int(q0.clean_products):,}", "원본 행 → 정제 후 상품 (중복·이상값 정리)"),
         (f"{mid76:.0%}", "평점이 3.8~4.4 구간에 몰림"),
         (f"{rc_med:,} / {rc_max:,}", "평점 수 중앙값 / 최대"), (f"{top3:.0%}", "대분류 3개가 차지하는 비중")]
for i, (big, lab) in enumerate(stats):
    y = 1.75 + i * 1.28
    box(s, 0.6, y, 4.3, 1.1, fill=WHITE, line=LINE)
    text(s, 0.85, y + 0.1, 3.9, 0.55, big, size=24, color=TEAL, bold=True)
    text(s, 0.85, y + 0.65, 3.9, 0.4, lab, size=13, color=GRAY)
ch = bar(s, [a for a, _ in rating_bins], [int(b) for _, b in rating_bins], 5.3, 1.75, 7.4, 4.7, horizontal=False,
         colors=[MINT, MINT, TEAL, TEAL, TEAL, MINT, MINT])
caption(s, 5.3, 6.5, 7.4, f"그림 {fignum()} · 평점 분포 막대그래프 (Bar Chart). 정제 후 {N:,}개 상품, 진한 막대가 3.8~4.4 구간")
page_no(s)
notes(s, "평점은 76%가 3.8~4.4에 몰려 변별력이 약하다. 평점 수는 중앙값 4,740건, 최대 42만 건으로 차이가 크다.")

# 4. 데이터 특성 → 우리가 한 일
s = prs.slides.add_slide(BL); light(s)
title(s, "데이터 특성이 설계가 되다 · 사실 다섯 개, 결정 다섯 개", "확인한 사실을 그대로 쿼리의 규칙으로 옮겼다. 하지 않은 것(할인율 순위)도 데이터를 보고 정했다")
rows = [("데이터에서 확인한 사실", "그래서 우리가 한 일", "추천"),
        (f"할인율 60% 이상 {metrics['illusion'][1]}개 중 {metrics['illusion'][0]}개({metrics['illusion'][2]:.0f}%)는 할인 뒤에도 카테고리 중앙값보다 비쌈", "정가가 아니라 같은 카테고리 시장 가격과 비교", "A"),
        (f"할인율과 평점의 상관 {disc_corr:.2f} · 할인이 커도 만족은 높지 않음", "'최대 할인율 추천'은 넣지 않음", "A"),
        (f"대분류 3개가 {top3:.0%} · 세부 카테고리 {int(q0.leaf_categories)}개", "같은 세부 카테고리 안에서만 비교 (백분위 · 4분위 · 가격 ±30%)", "B·D·E"),
        (f"상품당 리뷰어 최대 8명 · 리뷰어 목록이 같은 변형 묶음 {int(q0.variant_families)}개({int(q0.products_in_families)}개 상품)", "상품 단위가 아니라 카테고리 단위로 연관, 변형 묶음은 하나로", "A·C"),
        (f"리뷰 문장에 불만 단어가 나온 상품 {int(d_funnel.risky)}개({d_funnel.risky / N:.0%})", "평점이 숨기는 불만을 리뷰 문장으로 읽어 위험 점수로", "D"),
        ("날짜 · 구매 · 클릭 기록 없음", "리뷰를 구매의 대리 신호로, 효과는 A/B 실험의 재방문 · 재구매로", "전체")]
tbl(s, rows, 0.6, 1.75, 12.1, 4.9, [5.4, 5.4, 1.3], size=12)
page_no(s)
notes(s, "사실과 결정을 짝지었다. 할인율 착시와 상관 -0.15는 A를, 쏠림은 B·D·E를, 변형 묶음과 리뷰어 수 한계는 C를, 리뷰 속 불만은 D를 만들었다.")

# 5. 정제
s = prs.slides.add_slide(BL); light(s)
title(s, "정제 · 한 번 만들어 다섯 추천이 재사용", "정제 마트 2개(CTAS)와 품질 점검 쿼리 1개 · 문자 정리와 펼치기는 여기서 한 번만")
steps_ = [("중복 제거", f"{int(q0.raw_rows):,}행 → {int(q0.raw_unique_products):,}개", "평점 수가 가장 많은 행을 남기고, 동점은 가격 · 리뷰어 순으로 고정"),
          ("값 정제", f"→ {int(q0.clean_products):,}개", "₹ · 쉼표 · % 를 지우고 SAFE_CAST로 숫자로. 평점 이상값 1건, 평점 수 빈칸 2건 제외"),
          ("관계 펼치기", f"{int(q0.product_user_links):,}건", f"쉼표로 묶인 user_id를 UNNEST(SPLIT)로 한 번만 펼침 · 리뷰어 {int(q0.unique_reviewers):,}명"),
          ("변형 묶음", f"{int(q0.variant_families)}묶음 · {int(q0.products_in_families)}개", "리뷰어 목록이 같은 상품을 같은 상품의 색상 · 용량 변형으로 표시")]
for i, (h, big, d_) in enumerate(steps_):
    x = 0.6 + i * 3.1
    box(s, x, 1.85, 2.85, 3.7, fill=WHITE, line=LINE)
    badge(s, x + 0.25, 2.05, str(i + 1), d_=0.55, size=16)
    text(s, x + 0.25, 2.75, 2.4, 0.45, h, size=18, color=DEEP, bold=True)
    text(s, x + 0.25, 3.25, 2.4, 0.5, big, size=16, color=TEAL, bold=True)
    text(s, x + 0.25, 3.8, 2.4, 1.6, d_, size=12, color=INK, line=1.1)
tip(s, 0.6, 5.85, 12.1, 0.9, "같은 상품이 여러 줄로 들어 있어 한 줄로 정리하고, 글자로 된 가격을 숫자로 바꾸고, 한 칸에 묶인 리뷰어를 펼쳐 둔 거예요.")
page_no(s)
notes(s, "Q0a·Q0b·Q0c. 정제 결과는 판다스로 따로 계산해 모두 일치했다.")

# 6. 다섯 개 한눈에
s = prs.slides.add_slide(BL); light(s)
title(s, "다섯 추천 한눈에 · WHERE만 바꾼 변형은 하나도 없다", "데이터 특성 · 계산 구조 · 보여 줄 화면이 모두 다르다")
rows = [("", "이름 (화면 문구)", "데이터 특성", "SQL 구조", "보여 줄 화면"),
        ("A 믿고", "진짜 할인 · \"할인율이 아니라, 실제로 싼 상품\"", "가격 · 카테고리 · 평점", "카테고리 중앙값(PERCENTILE_CONT) · 베이지안 신뢰", "홈 '오늘의 진짜 할인'"),
        ("B 발견하고", "숨은 강자 찾기 · \"1위 옆, 덜 알려진 진짜 강자\"", "카테고리 계층 · 평점 · 평점 수", "PERCENT_RANK 교차 · FIRST_VALUE · QUALIFY", "카테고리, 1위 옆 칸"),
        ("C 함께 사고", "함께 챙기는 짝꿍 · \"함께 챙긴 종류\"", "사용자-상품 관계", "UNNEST · 카테고리 단위 자기 조인 · HAVING", "상품 상세 · 장바구니"),
        ("D 처음 성공", "첫 번째 행복한 경험 · \"처음이라면 이것부터\"", "리뷰 텍스트 · 가격", "정규식 위험 점수 · NTILE · CASE WHEN", "신규 고객 홈"),
        ("E 다시 오게", "같은 값, 더 큰 만족 · \"가격은 그대로\"", "가격 · 평점 · 카테고리", "조건부 LEFT JOIN · 로그 가격비 · 커버리지", "낮은 평점 상품 상세")]
tbl(s, rows, 0.6, 1.75, 12.1, 4.9, [1.5, 3.6, 2.2, 3.0, 1.8], size=12)
page_no(s)
notes(s, "다섯 개는 데이터 특성과 SQL 구조가 모두 다르다. 화면 위치도 겹치지 않는다.")

# ---------- A ----------
a = res["Q1"]
s = prs.slides.add_slide(BL); light(s); label_right(s, "A · 믿고")
title(s, "A 진짜 할인 · 할인율이 아니라, 실제로 싼 상품", "같은 세부 카테고리 상품들의 가격 중앙값과 비교한 '실제 절약률'로 고르고, 만족도로 거른다")
steps(s, [("시장 가격 구하기", "세부 카테고리 가격 중앙값 (PERCENTILE_CONT)"),
          ("실제 절약률", "1 − (할인가 ÷ 카테고리 중앙값)"),
          ("만족도로 거르기", "평점 수로 보정한 신뢰 점수 ≥ 전체 평균"),
          ("다른 종류 빼기", "절약률 30~75% (4분의 1보다 싸면 부품·소모품)"),
          ("변형은 하나만", "변형 묶음마다 가장 싼 옵션 1개")])
cd = CategoryChartData(); cd.categories = [short(n, 18) for n in a.product_name][:8][::-1]
cd.add_series("표시 할인율", [float(v) for v in a.shown_discount_pct][:8][::-1]); cd.add_series("실제 절약률", [float(v) for v in a.real_saving_pct][:8][::-1])
ch = s.shapes.add_chart(XL_CHART_TYPE.BAR_CLUSTERED, Inches(6.3), Inches(1.7), Inches(6.4), Inches(4.75), cd).chart
style_chart(ch); ch.has_legend = True; ch.legend.position = XL_LEGEND_POSITION.TOP; ch.legend.include_in_layout = False; ch.legend.font.size = Pt(12)
pl = ch.plots[0]; pl.gap_width = 45; pl.overlap = -10; pl.has_data_labels = True; pl.data_labels.font.size = Pt(10)
pl.data_labels.number_format = '0"%"'; pl.data_labels.number_format_is_linked = False
for ser, c in zip(pl.series, [MINT, DEEP2]): ser.format.fill.solid(); ser.format.fill.fore_color.rgb = rgb(c)
ch.value_axis.visible = False; ch.value_axis.has_major_gridlines = False; ch.category_axis.tick_labels.font.size = Pt(10)
caption(s, 6.3, 6.5, 6.4, f"그림 {fignum()} · 표시 할인율과 실제 절약률 묶은 막대그래프 (Clustered Bar Chart). 상위 8개")
page_no(s)
notes(s, "표시 할인율은 판매자가 정한 정가 기준, 실제 절약률은 같은 종류 시장 가격 기준이다. 레드미 9A는 표시 24%인데 실제 54% 싸다.")

s = prs.slides.add_slide(BL); light(s); label_right(s, "A · 믿고")
title(s, f"A 결과와 근거 · 할인율 60% 이상의 {metrics['illusion'][2]:.0f}%는 실제로 비싸다", "Q1b 근거 쿼리와 Q1 추천 결과")
doughnut(s, ["할인 뒤에도 카테고리 중앙값보다 비쌈", "중앙값 이하"], [metrics['illusion'][0], metrics['illusion'][1] - metrics['illusion'][0]], 0.6, 1.7, 4.6, 4.6, [DEEP2, MINT])
caption(s, 0.6, 6.35, 4.6, f"그림 {fignum()} · 할인율 60% 이상 {metrics['illusion'][1]}개의 도넛 차트 (Doughnut Chart)")
rows = [("상품", "표시 할인율", "실제 절약률", "평점")] + [(short(r.product_name, 30), f"{r.shown_discount_pct:.0f}%", f"{r.real_saving_pct:.1f}%", f"{r.rating}") for r in a.head(6).itertuples()]
tbl(s, rows, 5.6, 1.75, 7.1, 4.3, [3.5, 1.35, 1.35, 0.9], size=12, first_col=False)
source(s); page_no(s)
notes(s, "근거: 할인율 60% 이상 상품 3개 중 1개는 할인 뒤에도 비싸다. 그래서 정가가 아닌 시장 가격으로 비교했다.")

# ---------- B ----------
s = prs.slides.add_slide(BL); light(s); label_right(s, "B · 발견하고")
title(s, "B 숨은 강자 찾기 · 1위 옆, 아직 덜 알려진 진짜 강자", "같은 세부 카테고리 안에서 만족도(평점)는 상위 20%, 알려진 정도(평점 수)는 하위 50%")
steps(s, [("같은 종류 안 순위", "PERCENT_RANK로 만족도 · 알려진 정도를 0~1로"),
          ("숨은 강자 조건", "만족도 ≥ 0.8 · 알려진 정도 ≤ 0.5"),
          ("우연 막기", "평점 수 100건 이상 · 카테고리 상품 10개 이상"),
          ("카테고리마다 1개", "틈(만족도 순위 − 알려진 정도 순위) 최대"),
          ("1위를 옆에", "FIRST_VALUE로 인기 1위를 나란히")])
xy = XyChartData()
oth = ie[(ie.product_id != gem_ie.product_id) & (ie.product_id != best_ie.product_id)]
s1 = xy.add_series("다른 이어폰"); [s1.add_data_point(round(a_, 3), round(b_, 3)) for a_, b_ in zip(oth.ppr, oth.rpr)]
s2 = xy.add_series("인기 1위"); s2.add_data_point(round(best_ie.ppr, 3), round(best_ie.rpr, 3))
s3 = xy.add_series("숨은 강자"); s3.add_data_point(round(gem_ie.ppr, 3), round(gem_ie.rpr, 3))
ch = s.shapes.add_chart(XL_CHART_TYPE.XY_SCATTER, Inches(6.2), Inches(1.75), Inches(6.5), Inches(4.6), xy).chart
style_chart(ch); ch.has_legend = True; ch.legend.include_in_layout = False; ch.legend.font.size = Pt(12); ch.legend.position = XL_LEGEND_POSITION.TOP
for ser, col, size in zip(ch.plots[0].series, [MINT, DEEP2, EMER], [8, 13, 15]):
    ser.marker.style = XL_MARKER_STYLE.CIRCLE; ser.marker.size = size
    ser.marker.format.fill.solid(); ser.marker.format.fill.fore_color.rgb = rgb(col); ser.marker.format.line.color.rgb = rgb(WHITE)
    ser.format.line.fill.background()
for ax, t in [(ch.value_axis, "만족도 순위 (같은 종류 안, 0~1)"), (ch.category_axis, "알려진 정도 순위 (평점 수, 0~1)")]:
    ax.minimum_scale = 0; ax.maximum_scale = 1; ax.major_unit = 0.25
    ax.has_major_gridlines = True; ax.major_gridlines.format.line.color.rgb = rgb("E3F1ED")
    ax.tick_labels.font.size = Pt(11); ax.has_title = True; ax.axis_title.text_frame.text = t
    font(ax.axis_title.text_frame.paragraphs[0].runs[0], 12, GRAY)
caption(s, 6.2, 6.4, 6.5, f"그림 {fignum()} · 이어폰 {len(ie)}개의 산점도 (Scatter Plot). 왼쪽 위가 '만족은 높은데 덜 알려진' 자리")
page_no(s)
notes(s, f"이어폰 1위는 평점 {best_ie.rating}, 평점 수 {int(best_ie.rating_count):,}. 숨은 강자는 평점 {gem_ie.rating}, 평점 수 {int(gem_ie.rating_count):,}.")

s = prs.slides.add_slide(BL); light(s); label_right(s, "B · 발견하고")
title(s, "B 결과 · 틈이 큰 카테고리 10개", "틈이 클수록 '만족은 높은데 덜 알려진' 정도가 크다 · 옆 칸에는 그 카테고리 인기 1위")
g = g2.iloc[::-1]
bar(s, list(g.cat_leaf), [float(v) for v in g.gem_gap], 0.6, 1.7, 5.6, 4.7, fmt="0.00", colors=[TEAL if i >= len(g) - 3 else MINT for i in range(len(g))], maxv=1.05)
caption(s, 0.6, 6.45, 5.6, f"그림 {fignum()} · 카테고리별 틈 가로 막대그래프 (Bar Chart)")
rows = [("카테고리", "숨은 강자", "평점·평점 수", "옆 칸 인기 1위")] + [(r.cat_leaf, short(r.hidden_gem, 24), f"{r.rating} · {int(r.rating_count):,}", short(r.cat_bestseller, 22)) for r in g2.head(6).itertuples()]
tbl(s, rows, 6.4, 1.75, 6.3, 4.3, [2.1, 1.75, 1.15, 1.3], size=11, head_size=11)
source(s); page_no(s)
notes(s, "조건을 통과한 카테고리는 23개. 판다스로 독립 계산해 10개 상품과 순서까지 일치.")

# ---------- C ----------
c3 = res["Q3"]
s = prs.slides.add_slide(BL); light(s); label_right(s, "C · 함께 사고")
title(s, "C 함께 챙기는 짝꿍 · 이 상품을 고른 분들은 이것도 챙겼어요", "상품 단위로는 신호가 없어서, 세부 카테고리 단위로 올려 함께 리뷰한 사람을 셌다")
steps(s, [("처음 설계와 검증", "상품끼리 짝 → 겹친 사람이 모두 1명 (동전 전지 → 65인치 TV)"),
          ("원인", "상품당 리뷰어 최대 8명 · 여러 상품 리뷰어 대부분이 변형 상품"),
          ("한 단계 위로", "사용자 × 세부 카테고리로 묶어 자기 조인"),
          ("우연 빼기", "겹친 사람 2명 이상만 (HAVING)"),
          ("추천 상품", "연관 카테고리의 가장 검증된 상품 + 옵션 수")])
lab = [f"{r.base_cat} → {r.rec_cat}" for r in c3.itertuples()][:8][::-1]
bar(s, lab, [int(v) for v in c3.co_users][:8][::-1], 6.3, 1.7, 6.4, 4.75, colors=[TEAL] * 8)
caption(s, 6.3, 6.5, 6.4, f"그림 {fignum()} · 카테고리 연관 쌍의 겹친 사용자 수 가로 막대그래프 (Bar Chart)")
page_no(s)
notes(s, "데이터를 보고 설계를 바꾼 쿼리. 희소한 데이터는 한 단계 위로 묶는다.")

s = prs.slides.add_slide(BL); light(s); label_right(s, "C · 함께 사고")
title(s, "C 결과 · 함께 써야 하는 짝이 나온다", "OTG 어댑터 → USB 케이블, 순간 온수기 ↔ 저장식 온수기")
rows = [("본 상품 종류", "함께 챙긴 종류", "겹친 사람", "추천 상품", "옵션 수")] + [(r.base_cat, r.rec_cat, int(r.co_users), short(r.recommended, 34), int(r.same_product_options)) for r in c3.head(8).itertuples()]
tbl(s, rows, 0.6, 1.75, 12.1, 4.6, [2.4, 2.4, 1.3, 4.8, 1.2], size=12)
source(s); page_no(s)
notes(s, "옵션 수는 같은 상품의 색상·용량 변형 수. 카드에 '옵션 N개'로 표시한다.")

# ---------- D ----------
d4 = res["Q4"]; fn = metrics["funnel"]
s = prs.slides.add_slide(BL); light(s); label_right(s, "D · 처음 성공하고")
title(s, "D 첫 번째 행복한 경험 · 처음이라면 이것부터", "신규 고객의 첫 구매가 실망이 되지 않게: 가장 좋은 것이 아니라 실망할 위험이 가장 낮은 것")
steps(s, [("부담 낮은 가격", "같은 카테고리 안 가격 4분위(NTILE) 아래 절반"),
          ("만족과 검증", "평점 4.2 이상 · 평점 수 1,000건 이상"),
          ("위험 점수", "리뷰 문장의 불만 단어 수 = 0 (정규식)"),
          ("안전 등급", "CASE WHEN으로 '매우 안전 / 안전' 꼬리표"),
          ("다양하게", "세부 카테고리마다 1개")])
bar(s, ["전체 상품", "가격 아래 절반", "+ 평점 4.2 이상", "+ 평점 수 1,000건", "+ 불만 단어 0", "남은 카테고리 수"],
    [fn["all_"], fn["f1"], fn["f2"], fn["f3"], fn["f4"], fn["f5"]], 6.3, 1.7, 6.4, 4.75,
    colors=[MINT, MINT, EMER, EMER, TEAL, DEEP2], reverse=True)
caption(s, 6.3, 6.5, 6.4, f"그림 {fignum()} · 조건별로 줄어드는 후보 수 막대그래프 (Funnel Bar). 마지막 막대는 후보가 남은 카테고리 수")
page_no(s)
notes(s, f"전체 {fn['all_']:,}개에서 조건을 하나씩 걸면 {fn['f4']}개가 남고, {fn['f5']}개 카테고리에 퍼져 있다. 리뷰에 불만 단어가 나온 상품은 {int(d_funnel.risky)}개.")

s = prs.slides.add_slide(BL); light(s); label_right(s, "D · 처음 성공하고")
title(s, "D 결과 · 첫 화면에 놓을 10개", "카테고리마다 하나씩, 가격 부담은 낮고 불만 단어가 없는 상품")
rows = [("상품", "카테고리", "가격", "평점 · 평점 수", "꼬리표")] + [(short(r.product_name, 32), r.cat_leaf, f"₹{int(r.price):,}", f"{r.rating} · {int(r.rating_count):,}", r.first_buy_label) for r in d4.itertuples()]
tbl(s, rows, 0.6, 1.75, 12.1, 4.9, [4.4, 2.6, 1.3, 2.3, 1.5], size=11, head_size=12, first_col=False)
source(s); page_no(s)
notes(s, "성공 지표는 첫 구매 후 30일 안 두 번째 구매율. 아하 모먼트 후보가 된다.")

# ---------- E ----------
e5 = res["Q5"]
s = prs.slides.add_slide(BL); light(s); label_right(s, "E · 다시 돌아오게")
title(s, "E 같은 값, 더 큰 만족 · 가격은 그대로, 더 큰 만족", "평점 하위 10% 상품을 본 고객에게 같은 카테고리 · 가격 ±30% 안의 고평점 대안 1개")
steps(s, [("이탈 신호", "평점 하위 10% (PERCENT_RANK ≤ 0.1, 평점 3.7 이하)"),
          ("대안 후보", "평점 4.2 이상 · 평점 수 100건 이상"),
          ("같은 예산", "같은 세부 카테고리 · 가격 ±30%"),
          ("가장 가까운 가격", "ABS(LN(가격비))로 위아래 대칭 비교"),
          ("커버리지 공개", "LEFT JOIN으로 대안이 없는 상품도 셈")])
doughnut(s, ["대안 있음", "대안 없음"], [cov_a, cov_b - cov_a], 6.6, 1.7, 5.8, 4.6, [TEAL, MINT])
caption(s, 6.6, 6.35, 6.1, f"그림 {fignum()} · 낮은 평점 상품 {cov_b}개의 대안 커버리지 도넛 차트 (Doughnut Chart)")
page_no(s)
notes(s, f"낮은 평점 상품 {cov_b}개 중 {cov_a}개만 대안이 있다. 대안이 없는 상품은 상품 기획(소싱)의 기회 목록이 된다.")

s = prs.slides.add_slide(BL); light(s); label_right(s, "E · 다시 돌아오게")
title(s, f"E 결과 · 대안을 찾은 {cov_a}개 중 평점이 가장 많이 오르는 6개", "가격은 비슷하게, 평점은 1점 이상 높게")
rows = [("아쉬운 상품", "평점 · 가격", "대안", "평점 · 가격", "평점 상승")] + [(short(r.low_product, 24), f"{r.low_rating} · ₹{int(r.low_price):,}", short(r.alternative, 24), f"{r.alt_rating} · ₹{int(r.alt_price):,}", f"+{r.rating_gain}") for r in e5.head(6).itertuples()]
tbl(s, rows, 0.6, 1.75, 12.1, 4.3, [3.4, 1.8, 3.4, 1.8, 1.7], size=12, first_col=False)
source(s); page_no(s)
notes(s, "같은 분류 안에 다른 종류(리모컨과 리모컨 케이스)가 섞이는 한계가 있다. 상품명 키워드로 같은 종류만 남기는 것이 다음 개선점.")

# ---------- 검증과 최적화 ----------
s = prs.slides.add_slide(BL); light(s)
title(s, "검증과 최적화 · 같은 답이 나오고, 한 번만 읽는다", "덕디비 실행 결과를 판다스로 처음부터 따로 계산해 23개 항목을 대조했다")
rows = [("검증 항목", "결과"), ("정제 건수 · 카테고리 · 관계 · 변형 묶음 (8개)", "모두 일치"), ("A 진짜 할인 10개 · 절약률 · 신뢰 점수", "순서까지 일치"),
        ("A 근거 · 할인율 착시 115/325", "일치"), ("B 숨은 강자 10개", "순서까지 일치"), ("C 연관 쌍과 겹친 사람 수", "일치"),
        ("D 첫 구매 10개", "순서까지 일치 (NTILE 규칙까지)"), ("E 커버리지 54/141 · 평점 상승폭", "일치")]
tbl(s, rows, 0.6, 1.75, 6.2, 4.6, [4.2, 2.0], size=12)
opt = [("정제 마트 재사용", "문자 정리 · 중복 제거 · 펼치기를 CTAS에서 한 번만"),
       ("큰 조인 전에 줄이기", "C는 2개 이상 카테고리 사용자만, E는 후보를 먼저 거름"),
       ("자기 조인 대신 윈도우 함수", "B는 두 백분위 · 크기 · 1위를 한 번의 스캔으로"),
       ("늘 같은 결과", "모든 순위 함수 끝에 product_id · 정확한 중앙값 PERCENTILE_DISC")]
for i, (h, d_) in enumerate(opt):
    y = 1.8 + i * 1.15
    badge(s, 7.2, y + 0.05, str(i + 1), fill=EMER)
    text(s, 7.85, y, 4.9, 0.42, h, size=16, color=DEEP, bold=True)
    text(s, 7.85, y + 0.42, 4.9, 0.6, d_, size=13, color=INK, line=1.0)
page_no(s)
notes(s, "verify_pandas.py로 23개 항목을 대조했다. 처음에는 중복 제거 기준과 동점 순서가 불안정해 고쳤다.")

# ---------- 실제 서비스 ----------
s = prs.slides.add_slide(BL); light(s)
title(s, "실제 서비스로 · 어디에, 누구에게, 무엇으로 성공을 재나", "성공 지표는 클릭률이 아니라 구매 이후의 만족과 재방문이다")
rows = [("", "A 진짜 할인", "B 숨은 강자", "C 짝꿍", "D 첫 경험", "E 같은 값"),
        ("위치", "홈 '오늘의 진짜 할인'", "카테고리 1위 옆 칸", "상품 상세 · 장바구니", "신규 고객 홈", "낮은 평점 상품 상세"),
        ("대상", "가격 비교 고객", "비교하는 재방문 고객", "구매 직전 고객", "첫 주문 전 고객", "비교 중인 고객"),
        ("갱신", "매일", "매주", "매주", "매일", "매일"),
        ("성공 지표", "30일 재방문율", "구매 후 평점 · 재구매", "60일 재구매율", "30일 안 두 번째 구매율", "60일 재방문율"),
        ("가드레일", "반품률", "카테고리 매출", "반품 · 장바구니 이탈", "첫 구매 반품률", "원래 판매자 매출"),
        ("A/B", "할인율순 vs 진짜 할인", "1위만 vs 1위 + 숨은 강자", "노출 vs 미노출", "인기순 vs 첫 경험", "노출 vs 미노출")]
tbl(s, rows, 0.6, 1.75, 12.1, 4.9, [1.3, 2.16, 2.16, 2.16, 2.16, 2.16], size=11, head_size=12)
page_no(s)
notes(s, "다섯 추천은 화면이 겹치지 않는다. 효과는 A/B 실험의 재방문과 재구매로 확인한다.")

# ---------- 비즈니스 관점 · 한계 ----------
s = prs.slides.add_slide(BL); light(s)
title(s, "비즈니스 관점에서 보면 · 성장 공식으로 본 역할", "서비스 규모는 유입과 이탈의 균형점에서 정해진다 (토스 이승건 성장 공식 강연)")
box(s, 0.6, 1.75, 5.9, 4.95, fill=DEEP)
text(s, 0.9, 1.95, 5.4, 0.45, "다섯 추천이 맡는 역할", size=17, color=MINT, bold=True)
for i, (h, d_) in enumerate([("첫 경험 (액티베이션)", "D 첫 번째 행복한 경험"), ("재방문 이유", "C 함께 챙기는 짝꿍 · B 숨은 강자"),
                             ("이탈 방지", "E 같은 값, 더 큰 만족"), ("신뢰", "A 진짜 할인")]):
    y = 2.6 + i * 0.98
    text(s, 0.9, y, 5.4, 0.42, h, size=17, color=WHITE, bold=True)
    text(s, 0.9, y + 0.42, 5.4, 0.45, d_, size=14, color=MINT_L)
lim = [("날짜 · 구매 · 클릭 기록이 없다", "리뷰를 구매 대리 신호로 썼다. 효과는 A/B 실험으로 확인해야 한다"),
       ("기준값은 출발점이다", "30% · 20% · 4.2점 · 100건은 실험으로 조정한다"),
       ("같은 분류 안의 다른 종류", "A의 부품 · E의 리모컨 케이스. 상품명 키워드로 더 거른다"),
       ("대안이 없는 상품 62%", "E가 닿지 못하는 곳은 상품 기획의 기회 목록")]
for i, (h, d_) in enumerate(lim):
    y = 1.75 + i * 1.25
    badge(s, 6.9, y + 0.05, str(i + 1), fill=EMER)
    text(s, 7.55, y, 5.2, 0.42, h, size=16, color=DEEP, bold=True)
    text(s, 7.55, y + 0.42, 5.2, 0.8, d_, size=13, color=INK, line=1.05)
page_no(s)
notes(s, "성장 공식에서 리텐션 → 아하 모먼트 → 액티베이션 순서로 고친다. 다섯 추천을 이 구조에 배치했다.")

# ---------- 결론 ----------
s = prs.slides.add_slide(BL); dark(s)
text(s, 0.8, 0.9, 11, 0.4, "다시, 결론", size=14, color=MINT, bold=True)
text(s, 0.8, 1.35, 11.6, 1.3, "같은 데이터에서 다섯 개의 사실을 찾았고, 그 사실이 다섯 개의 서로 다른 추천이 되었다", size=26, color=WHITE, bold=True, line=1.1)
for i, t in enumerate(["다섯 개 모두 데이터에서 직접 확인한 사실에서 출발했다 (할인율 착시 · 쏠림 · 희소성 · 불만 · 커버리지)",
                       "SQL 구조가 모두 다르고, 정제는 한 번, 순서는 늘 같게, 판다스로 23개 항목을 대조했다",
                       "효과는 클릭이 아니라 재방문 · 재구매로, A/B 실험으로 확인한다"]):
    badge(s, 0.8, 2.95 + i * 0.75, str(i + 1), d_=0.42, fill=EMER, size=13)
    text(s, 1.4, 2.93 + i * 0.75, 10.8, 0.5, t, size=16, color=MINT_L)
box(s, 0.8, 5.25, 11.7, 1.35, fill=WHITE, alpha=12)
text(s, 1.1, 5.4, 11.2, 0.4, "닫는 질문", size=13, color=MINT, bold=True)
text(s, 1.1, 5.78, 11.2, 0.7, "우리 서비스의 추천은, 고객이 지금 여정의 어느 순간에 있는지 알고 있나요?", size=22, color=WHITE, bold=True)
notes(s, "다시 결론, 핵심 정리 세 가지, 닫는 질문.")

# ---------- 부록 ----------
s = prs.slides.add_slide(BL); dark(s)
text(s, 0.8, 1.7, 11, 0.5, "부록", size=16, color=MINT, bold=True)
text(s, 0.8, 2.2, 11.5, 1.0, "SQL 코드 전문 (빅쿼리 문법)", size=38, color=WHITE, bold=True)
text(s, 0.8, 3.5, 11.5, 2.5, ["Q0 정제 마트 · 품질 점검", "Q1 A 진짜 할인 · Q1b 근거", "Q2 B 숨은 강자 · Q3 C 짝꿍", "Q4 D 첫 경험 · Q5 E 같은 값"], size=18, color=MINT_L, space=10)
notes(s, "부록. 같은 SQL이 recsys-bigquery.sql에 있다.")


import unicodedata as _ud
_dw = lambda t: sum(2 if _ud.east_asian_width(ch) in "WF" else 1 for ch in t)


def _cut(l, width):
    w = 0
    for i, ch in enumerate(l):
        w += 2 if _ud.east_asian_width(ch) in "WF" else 1
        if w > width:
            return i
    return len(l)


def wrap(code, width=66):
    out = []
    for l in code.split("\n"):
        lead = len(l) - len(l.lstrip())
        body = re.sub(r"(?<=\S) {3,}", "  ", l[lead:])
        l = " " * lead + body
        while _dw(l) > width:
            k = _cut(l, width)
            cut = l.rfind(" ", 0, k)
            if cut <= lead + 4: cut = k
            head, l = l[:cut], l[cut:].lstrip()
            ind = " " * (len(head) - len(head.lstrip()) + 4)
            out.append(head)
            l = ind + ("-- " if "--" in head else "") + l
        out.append(l)
    return "\n".join(out)


TITLES = {"Q0a": "Q0a 정제 마트 1 · 상품 하나당 한 줄 + 변형 묶음", "Q0b": "Q0b 정제 마트 2 · 상품-리뷰어 관계",
          "Q0c": "Q0c 데이터 품질 점검", "Q1": "Q1 A 진짜 할인", "Q1b": "Q1b A 근거 · 할인율 착시",
          "Q2": "Q2 B 숨은 강자 찾기", "Q3": "Q3 C 함께 챙기는 짝꿍", "Q4": "Q4 D 첫 번째 행복한 경험", "Q5": "Q5 E 같은 값, 더 큰 만족"}
raw_blocks = {k: b for k, t, b in blocks(bigquery_sql())}
merged = [("Q0a",), ("Q0b", "Q0c"), ("Q1",), ("Q1b", "Q2"), ("Q3",), ("Q4",), ("Q5",)]
for grp in merged:
    code = "\n\n".join(f"-- {TITLES[k]}\n" + wrap(query_text(raw_blocks[k])) for k in grp)
    lines = code.split("\n")
    per = 54
    pages = [lines[i:i + per] for i in range(0, len(lines), per)]
    for pi, pl_ in enumerate(pages):
        ttl = "부록 · " + " · ".join(TITLES[k].split(" ", 1)[0] for k in grp) + (f" ({pi + 1}/{len(pages)})" if len(pages) > 1 else "")
        sub = " / ".join(TITLES[k] for k in grp)
        code_slide(ttl, sub, "\n".join(pl_), 10, cols=2 if len(pl_) > 26 else 1,
                   cap="빅쿼리에 그대로 붙여 넣어 실행 · 덕디비 실행은 runner.py가 문법만 바꿔 처리")

prs.save(OUT)
print("saved", OUT, "slides:", len(prs.slides), "figs:", DS.fig[0])
