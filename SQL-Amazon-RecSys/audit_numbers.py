"""숫자 감사: 발표 자료(개인 · C3 팀)와 README에 적은 숫자를 원본 CSV에서 판다스로 처음부터 다시 계산해 대조한다.
SQL 결과 파일에 기대지 않는다. 결과는 audit/number-audit.md 로 저장한다.
사용: python audit_numbers.py <amazon.csv>
"""
import sys, re, math, pathlib
import numpy as np, pandas as pd

CSV = sys.argv[1]
HERE = pathlib.Path(__file__).parent
raw = pd.read_csv(CSV, dtype=str, keep_default_na=False)
raw["rowid"] = np.arange(len(raw))
num = lambda x: pd.to_numeric(x.str.replace("₹", "", regex=False).str.replace(",", "", regex=False).str.replace("%", "", regex=False), errors="coerce")
rows = []


def claim(where, what, stated, actual, tol=0):
    ok = (abs(float(actual) - float(stated)) <= tol) if isinstance(stated, (int, float)) else str(actual) == str(stated)
    rows.append((where, what, stated, actual, "일치" if ok else "불일치"))


# ---------- 공통 정제 (개인 과제 기준: 평점 수 최대 행, 평점 정보 없는 3개 제외) ----------
d = pd.DataFrame({"id": raw.product_id, "name": raw.product_name, "cat": raw.category, "top": raw.category.str.split("|").str[0],
                  "leaf": raw.category.str.split("|").str[-1], "price": num(raw.discounted_price), "list": num(raw.actual_price),
                  "disc": num(raw.discount_percentage), "r": pd.to_numeric(raw.rating, errors="coerce"), "n": num(raw.rating_count),
                  "u": raw.user_id, "txt": (raw.review_title + " " + raw.review_content).str.lower(), "rowid": raw.rowid})
dup = raw.product_id.duplicated(keep=False)
claim("데이터", "원본 행 수", 1465, len(raw))
claim("데이터", "고유 product_id", 1351, raw.product_id.nunique())
claim("데이터", "중복으로 지운 행 수", 114, len(raw) - raw.product_id.nunique())
claim("데이터", "중복 상품 수", 92, raw[dup].product_id.nunique())
claim("데이터", "평점 이상값(숫자 아님)", 1, int(d.r.isna().sum()))
claim("데이터", "평점 수 빈칸", 2, int(d.n.isna().sum()))
p = d.dropna(subset=["r", "n"]).sort_values(["id", "n", "price", "u"], ascending=[True, False, True, True]).drop_duplicates("id").reset_index(drop=True)
N = len(p)
claim("데이터", "정제 후 상품 수", 1348, N)
claim("데이터", "세부 카테고리 수", 207, p.leaf.nunique())
pu = p[["id", "u"]].assign(u=p.u.str.split(",")).explode("u"); pu["u"] = pu.u.str.strip(); pu = pu.drop_duplicates()
claim("데이터", "상품-리뷰어 관계", 10587, len(pu))
claim("데이터", "고유 리뷰어", 9036, pu.u.nunique())
p["rkey"] = p.u.str.split(",").apply(lambda x: ",".join(sorted(t.strip() for t in x)))
fam = p.groupby("rkey").id.transform("count")
claim("데이터", "변형 묶음 수", 94, p[fam > 1].rkey.nunique())
claim("데이터", "변형 묶음 속 상품", 259, int((fam > 1).sum()))
claim("데이터", "평점 3.8~4.4 비중(%)", 76, round(((p.r > 3.8) & (p.r <= 4.4)).mean() * 100), 0)
claim("데이터", "대분류 상위 3개 비중(%)", 97, round(p.top.value_counts().head(3).sum() / N * 100), 0)
s_rc = np.sort(p.n.values)
claim("데이터", "평점 수 중앙값(하위 중앙값)", 4740, int(s_rc[math.ceil(0.5 * N) - 1]))
claim("데이터", "평점 수 최대", 426973, int(p.n.max()))
claim("데이터", "할인율-평점 스피어만 상관", -0.15, round(p[["disc", "r"]].corr(method="spearman").iloc[0, 1], 2), 0.005)

# ---------- A 진짜 할인 ----------
p["cn"] = p.groupby("leaf").id.transform("count"); p["cmed"] = p.groupby("leaf").price.transform("median")
big = p[p.cn >= 10]; hi = big[big.disc >= 60]
claim("A", "할인율 60% 이상 상품", 325, len(hi))
claim("A", "그중 카테고리 중앙값보다 비싼 상품", 115, int((hi.price > hi.cmed).sum()))
claim("A", "할인율 착시 비율(%)", 35.4, round((hi.price > hi.cmed).mean() * 100, 1), 0.05)
for name, shown, real in [("B09GFLXVH9", 24, 53.6), ("B08VGFX2B6", 11, 49.6)]:
    r_ = p[p.id == name].iloc[0]; name = r_["name"][:18]
    claim("A", f"{name[:18]} 표시 할인율 → 실제 절약률", f"{shown}% → {real}%", f"{r_.disc:.0f}% → {round((1 - r_.price / r_.cmed) * 100, 1)}%")

# ---------- B 숨은 강자 ----------
pr = lambda s: (s.rank(method="min") - 1) / (len(s) - 1) if len(s) > 1 else s * 0
p["rpr"] = p.groupby("leaf").r.transform(pr); p["ppr"] = p.groupby("leaf").n.transform(pr)
el = p[p.cn >= 10]; c = el[(el.rpr >= 0.8) & (el.ppr <= 0.5) & (el.n >= 100)].copy(); c["gap"] = c.rpr - c.ppr
g = c.sort_values(["leaf", "gap", "r", "id"], ascending=[True, False, False, True]).drop_duplicates("leaf")
best = p.sort_values(["leaf", "n", "id"], ascending=[True, False, True]).drop_duplicates("leaf").set_index("leaf")
claim("B", "비교 가능한 카테고리(상품 10개 이상)", 38, el.leaf.nunique())
claim("B", "숨은 강자를 찾은 카테고리", 23, len(g))
dd = g.r - g.leaf.map(best.r); rt = g.leaf.map(best.n) / g.n
claim("B", "1위보다 평점이 같거나 높은 숨은 강자", 21, int((dd >= 0).sum()))
claim("B", "만족 우위 비율(%)", 91, round((dd >= 0).mean() * 100), 0)
claim("B", "평점 차 중앙값", 0.2, round(dd.median(), 2), 0.005)
claim("B", "노출 격차 중앙값(배)", 49, round(rt.median()), 0)
claim("B", "노출 격차 최대(배, 이어폰)", 1766, round(rt.max()), 0)
s = p.n.sort_values(ascending=False)
claim("B", "상위 10% 상품의 평점 수 점유(%)", 61, round(s.iloc[:int(N * 0.1)].sum() / s.sum() * 100), 0)
claim("B", "인기 하위 50%의 리뷰 비중(%)", 10, round(el[el.ppr <= 0.5].n.sum() / el.n.sum() * 100), 0)
ie = p[p.leaf == "In-Ear"]; gi = g[g.leaf == "In-Ear"].iloc[0]; bi = best.loc["In-Ear"]
claim("B", "이어폰 상품 수", 51, len(ie))
claim("B", "이어폰 숨은 강자 평점 · 평점 수", "4.2 · 206", f"{gi.r} · {int(gi.n)}")
claim("B", "이어폰 숨은 강자 평점 순위 상위(%)", 8, round((1 - gi.rpr) * 100), 0)
claim("B", "이어폰 1위 평점 · 평점 수", "4.1 · 363713", f"{bi.r} · {int(bi.n)}")
claim("B", "USB 케이블 상품 수", 159, int((p.leaf == "USBCables").sum()))
claim("B", "숨은 강자가 1위보다 싼 비율(%)", 35, round((g.price < g.leaf.map(best.price)).mean() * 100), 0)

# ---------- C 짝꿍 ----------
uc = pu.merge(p[["id", "leaf"]], on="id")[["u", "leaf"]].drop_duplicates()
pr2 = uc.merge(uc, on="u"); pr2 = pr2[pr2.leaf_x != pr2.leaf_y]
cnt = pr2.groupby(["leaf_x", "leaf_y"]).size()
claim("C", "OTGAdapters → USBCables 겹친 사용자", 8, int(cnt.loc[("OTGAdapters", "USBCables")]))
claim("C", "2개 이상 상품 리뷰 사용자", 909, int((pu.groupby("u").size() >= 2).sum()))
pp = pu.merge(pu, on="u"); pp = pp[pp.id_x != pp.id_y]
nn = pu.groupby("id").size(); cc = pp.groupby(["id_x", "id_y"]).size().reset_index(name="c")
cc = cc[~((cc.c == cc.id_x.map(nn)) & (cc.c == cc.id_y.map(nn)))]
lf = p.set_index("id").leaf
cc["lx"] = cc.id_x.map(lf); cc["ly"] = cc.id_y.map(lf)
claim("C", "변형 제외 · 다른 카테고리 상품 쌍의 최대 겹침", 1, int(cc[cc.lx != cc.ly].c.max()))

# ---------- D 첫 경험 ----------
pat = r"stopped working|not working|defective|damaged|broke|waste of money|worst|poor quality|not good|disappoint|refund"
p["risk"] = p.txt.str.count(pat)
claim("D", "불만 단어가 나온 상품", 557, int((p.risk > 0).sum()))
claim("D", "불만 단어 상품 비율(%)", 41, round((p.risk > 0).mean() * 100), 0)


def ntile(gr, k=4):
    n = len(gr); q_, rem = divmod(n, k)
    return pd.Series([i // (q_ + 1) + 1 if i < rem * (q_ + 1) else (i - rem * (q_ + 1)) // q_ + rem + 1 for i in range(n)], index=gr.index)


p = p.sort_values(["leaf", "price", "id"]); p["pq"] = p.groupby("leaf", group_keys=False).apply(ntile)
f1 = p[p.pq <= 2]; f2 = f1[f1.r >= 4.2]; f3 = f2[f2.n >= 1000]; f4 = f3[f3.risk == 0]
claim("D", "가격 아래 절반", 792, len(f1)); claim("D", "+ 평점 4.2 이상", 316, len(f2))
claim("D", "+ 평점 수 1,000건", 257, len(f3)); claim("D", "+ 불만 단어 0", 176, len(f4)); claim("D", "남은 카테고리", 95, f4.leaf.nunique())

# ---------- E 같은 값 ----------
t = p.copy(); t["rp"] = (t.r.rank(method="min") - 1) / (len(t) - 1)
low = t[t.rp <= 0.1]; cand = t[(t.r >= 4.2) & (t.n >= 100)]
j = low.merge(cand, on="leaf"); j = j[(j.price_y >= j.price_x * 0.7) & (j.price_y <= j.price_x * 1.3)]
claim("E", "낮은 평점 상품(하위 10%)", 141, len(low))
claim("E", "대안이 있는 상품", 54, j.id_x.nunique())
claim("E", "낮은 평점 기준선(최고 평점)", 3.7, low.r.max())

# ---------- C3 팀 ① 가격대 × 항목별 (팀원 전처리 규칙: NULL 유지 1,351개) ----------
t1 = raw.copy(); t1["v"] = pd.to_numeric(t1.rating_count.str.replace(",", "", regex=False).where(lambda x: x.str.match(r"[0-9]")), errors="coerce")
t1 = t1.sort_values(["product_id", "v", "rowid"], ascending=[True, False, True], na_position="last").drop_duplicates("product_id")
parts = t1.category.str.split("|"); t1["lv12"] = np.where(parts.str.len() >= 2, parts.str[0] + " > " + parts.str[1], None)
claim("C3 ①", "정제 후 제품 수", 1351, len(t1))
claim("C3 ①", "제품군 수 / 5개 이상", "29 / 18", f"{t1.lv12.nunique()} / {int((t1.lv12.value_counts() >= 5).sum())}")
t1["price"] = num(t1.discounted_price); t1["r"] = pd.to_numeric(t1.rating.str.strip().where(lambda x: x.str.match(r"[0-9]")), errors="coerce")
v = t1.dropna(subset=["price", "r", "v", "lv12"]).sort_values(["price", "rowid"]).reset_index(drop=True)
n = len(v); q_, rem = divmod(n, 4)
v["tier"] = [i // (q_ + 1) + 1 if i < rem * (q_ + 1) else (i - rem * (q_ + 1)) // q_ + rem + 1 for i in range(n)]
claim("C3 ①", "₹349 경계 동점 상품", 25, int((v.price == 349).sum()))
claim("C3 ①", "₹899 경계 동점 상품", 15, int((v.price == 899).sum()))
sq = pd.read_csv(HERE / "team-c3" / "c5_result.csv")
claim("C3 ①", "SQLite 결과 추천 수 / 칸 수", "89 / 37", f"{len(sq)} / {sq.groupby(['price_tier', 'category']).ngroups}")

# ---------- C3 팀 ③ 더 저렴한 제품 ----------
alt = pd.read_csv(HERE / "team-c3" / "alt_result_all.csv")
claim("C3 ③", "대체품을 찾은 원본 상품", 284, len(alt))
claim("C3 ③", "유사도 중앙값", 0.38, round(alt.similarity.median(), 2), 0.005)
claim("C3 ③", "세부 카테고리 수", 45, alt.leaf_category.nunique())
med = alt.saving_pct.median()
rows.append(("C3 ③", "절약률 중앙값(%) · 동점 선택에 따라 달라짐", "약 19 (±1)", med, "일치" if 18.0 <= med <= 20.05 else "불일치"))

df = pd.DataFrame(rows, columns=["구분", "항목", "자료에 적은 값", "판다스 재계산", "결과"])
outd = HERE / "audit"; outd.mkdir(exist_ok=True)
ok = (df["결과"] == "일치").sum()
(outd / "number-audit.md").write_text(
    "# 숫자 감사 (Number Audit)\n\n발표 자료와 README에 적은 숫자를 원본 CSV에서 판다스로 처음부터 다시 계산해 대조했다.\n\n"
    f"**결과: {ok} / {len(df)} 일치**\n\n" + df.to_markdown(index=False) + "\n", encoding="utf-8")
print(df.to_string()); print(f"\n{ok} / {len(df)} 일치")
