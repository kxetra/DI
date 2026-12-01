"""② 숨은 강자 찾기의 오프라인 지표(쏠림 · 만족 우위 · 노출 격차 · 커버리지)를 판다스로 계산한다.
사용: python compute_gem_metrics.py <amazon.csv> <출력 폴더>  → gem_metrics.json
"""
import sys, json
import pandas as pd

CSV, OUT = sys.argv[1], sys.argv[2]
raw = pd.read_csv(CSV, dtype=str)
num = lambda x: pd.to_numeric(x.str.replace("₹", "", regex=False).str.replace(",", "", regex=False), errors="coerce")
p = pd.DataFrame({"id": raw.product_id, "leaf": raw.category.str.split("|").str[-1], "price": num(raw.discounted_price),
                  "r": pd.to_numeric(raw.rating, errors="coerce"), "n": num(raw.rating_count), "u": raw.user_id})
p = p.dropna(subset=["r", "n"]).sort_values(["id", "n", "price", "u"], ascending=[True, False, True, True]).drop_duplicates("id")
pr = lambda s: (s.rank(method="min") - 1) / (len(s) - 1) if len(s) > 1 else s * 0
p["rpr"] = p.groupby("leaf").r.transform(pr); p["ppr"] = p.groupby("leaf").n.transform(pr)
p["cn"] = p.groupby("leaf").id.transform("count")
elig = p[p.cn >= 10]
c = elig[(elig.rpr >= 0.8) & (elig.ppr <= 0.5) & (elig.n >= 100)].copy(); c["gap"] = c.rpr - c.ppr
g = c.sort_values(["leaf", "gap", "r", "id"], ascending=[True, False, False, True]).drop_duplicates("leaf")
best = p.sort_values(["leaf", "n", "id"], ascending=[True, False, True]).drop_duplicates("leaf").set_index("leaf")
g["b_r"] = g.leaf.map(best.r); g["b_n"] = g.leaf.map(best.n); g["b_p"] = g.leaf.map(best.price)
d = g.r - g.b_r; ratio = g.b_n / g.n
s = p.n.sort_values(ascending=False); k = int(len(s) * 0.1)
out = {"eligible_cats": int(elig.leaf.nunique()), "gem_cats": int(len(g)),
       "cat_coverage": round(len(g) / elig.leaf.nunique() * 100, 1),
       "rating_gain_median": round(float(d.median()), 2), "gem_ge_best_pct": round(float((d >= 0).mean() * 100), 1),
       "gem_ge_best_n": int((d >= 0).sum()),
       "exposure_gap_median_x": round(float(ratio.median()), 1), "exposure_gap_max_x": round(float(ratio.max()), 0),
       "top10pct_share": round(float(s.iloc[:k].sum() / s.sum() * 100), 1),
       "bottom50_review_share": round(float(elig[elig.ppr <= 0.5].n.sum() / elig.n.sum() * 100), 1),
       "gem_cheaper_pct": round(float((g.price < g.b_p).mean() * 100), 1),
       "price_ratio_median": round(float((g.price / g.b_p).median()), 2)}
json.dump(out, open(f"{OUT}/gem_metrics.json", "w", encoding="utf-8"), ensure_ascii=False, indent=1)
print(out)
