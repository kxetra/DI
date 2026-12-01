"""팀원 쿼리 ①(가격대 × 항목별)과 ③(대체품)을 판다스로 처음부터 따로 계산해 SQL 결과와 대조한다.
사용: python verify_team_pandas.py <amazon.csv> <team 폴더>
"""
import sys, re, math
import numpy as np, pandas as pd

CSV, T = sys.argv[1], sys.argv[2]
raw = pd.read_csv(CSV, dtype=str, keep_default_na=False, encoding="utf-8-sig")
raw["rowid"] = np.arange(1, len(raw) + 1)
checks = []
ok = lambda n, c, d="": checks.append((n, bool(c), d))

# ---------- ① 가격대 × 항목별 ----------
def num(s, pat=r"[0-9]"):
    return pd.to_numeric(s.where(s.str.match(pat)), errors="coerce")

d = raw.copy()
d["rc_s"] = d.rating_count.str.replace(",", "", regex=False)
d["v"] = num(d.rc_s)
d = d.sort_values(["product_id", "v", "rowid"], ascending=[True, False, True], na_position="last").drop_duplicates("product_id")
d["price"] = num(d.discounted_price.str.replace("₹", "", regex=False).str.replace(",", "", regex=False))
d["r"] = num(d.rating.str.strip())
parts = d.category.str.split("|")
d["cat"] = np.where(parts.str.len() >= 2, parts.str[0] + " > " + parts.str[1], None)
ok("① 정제 후 제품 수", len(d) == 1351, f"{len(d)}")
ok("① 제품군 수 / 5개 이상", (d.cat.nunique(), int((d.cat.value_counts() >= 5).sum())) == (29, 18), f"{d.cat.nunique()} / {int((d.cat.value_counts() >= 5).sum())}")

v = d.dropna(subset=["price", "r", "v", "cat"]).copy()
v = v.sort_values(["price", "rowid"]).reset_index(drop=True)
n = len(v); q_, rem = divmod(n, 4)
v["tier"] = [i // (q_ + 1) + 1 if i < rem * (q_ + 1) else (i - rem * (q_ + 1)) // q_ + rem + 1 for i in range(n)]
med = v.groupby(["tier", "cat"]).agg(med_p=("price", "median"), med_v=("v", "median"), n_cell=("price", "size")).reset_index()
m = v.merge(med, on=["tier", "cat"])
f = m[(m.price <= m.med_p) & (m.v >= m.med_v) & (m.r >= 4.0) & (m.n_cell >= 5)].copy()
f = f.sort_values(["tier", "cat", "r", "v"], ascending=[True, True, False, False])
f["rn"] = f.groupby(["tier", "cat"]).cumcount() + 1
f = f[f.rn <= 3]
c5 = pd.read_csv(f"{T}/c5_result.csv")
ok("① 추천 수", len(f) == len(c5), f"SQL {len(c5)} / 판다스 {len(f)}")
ok("① 칸 수", f.groupby(['tier', 'cat']).ngroups == c5.groupby(['price_tier', 'category']).ngroups, f"{f.groupby(['tier','cat']).ngroups}")
ok("① 추천 상품 집합 일치", set(zip(f.tier, f.cat, f.product_id)) == set(zip(c5.price_tier, c5.category, c5.product_id)))
tr = v.groupby("tier").price.agg(["min", "max"])
ok("① 가격 구간 범위", [tuple(x) for x in tr.values] == [tuple(x) for x in c5.groupby("price_tier")[["tier_min", "tier_max"]].first().values], str([tuple(map(int, x)) for x in tr.values]))
ties = v.groupby("price").size(); boundary = [v[v.tier == t].price.max() for t in (1, 2, 3)]
ok("① 참고: 구간 경계 가격에 동점", True, f"경계 {[int(b) for b in boundary]} 중 같은 가격이 두 구간에 걸친 경우 있음 → NTILE이 동점을 임의로 나눔")

# ---------- ③ 대체품 ----------
d3 = raw.copy()
d3["rating_f"] = pd.to_numeric(d3.rating, errors="coerce")
d3["rc"] = pd.to_numeric(d3.rating_count.str.replace(r"[^0-9]", "", regex=True).replace("", np.nan), errors="coerce")
d3 = d3.sort_values(["product_id", "category", "rowid"]).drop_duplicates("product_id")
d3 = d3.dropna(subset=["rating_f", "rc"])
d3["price"] = pd.to_numeric(d3.discounted_price.str.replace(r"[^0-9.]", "", regex=True), errors="coerce")
d3["leaf"] = d3.category.str.split("|").str[-1]
d3["brand"] = d3.product_name.str.split(" ").str[0].str.lower()
STOP = {'with','for','and','the','compatible','pack','black','white','blue','grey','red','inch','set'}
d3["words"] = d3.product_name.str.lower().apply(lambda s: {w for w in re.findall(r"[a-z0-9]+", s) if len(w) >= 3 and w not in STOP})
ok("③ 정제 후 제품 수", len(d3) == 1348, f"{len(d3)}")
rows = []
for leaf, g in d3.groupby("leaf"):
    recs = g[["product_id", "product_name", "brand", "price", "rating_f", "rc", "words"]].to_dict("records")
    for a in recs:
        best = None
        for b in recs:
            if a["brand"] == b["brand"] or not (b["price"] < a["price"]):
                continue
            c = len(a["words"] & b["words"])
            if c < 2: continue
            j = c / (len(a["words"]) + len(b["words"]) - c)
            if j >= 0.3 and b["rating_f"] >= a["rating_f"] - 0.1 and b["rc"] >= 100:
                key = (j, b["rating_f"])
                if best is None or key > best[0]:
                    best = (key, b, j)
        if best:
            rows.append((a["product_name"], best[1]["product_name"], round(best[2], 2), round((1 - best[1]["price"] / a["price"]) * 100, 1)))
p3 = pd.DataFrame(rows, columns=["orig", "alt", "sim", "save"])
alt = pd.read_csv(f"{T}/alt_result_all.csv")
ok("③ 대체품을 찾은 원본 수", len(p3) == len(alt), f"SQL {len(alt)} / 판다스 {len(p3)}")
ok("③ 원본 상품 집합 일치", set(p3.orig) == set(alt.original_product))
mm = p3.merge(alt, left_on="orig", right_on="original_product")
ok("③ 유사도 · 절약률 일치", bool(((mm.sim - mm.similarity).abs() < 0.006).all() and ((mm.save - mm.saving_pct).abs() < 0.06).all()))
ok("③ 대체품 선택 일치 (동점 제외)", int((mm.alt != mm.alternative_product).sum()) == 0, f"다른 대체품 {int((mm.alt != mm.alternative_product).sum())}건 (유사도·평점 동점이면 SQL이 임의로 고름)")
ok("③ 절약률 중앙값", abs(p3.save.median() - alt.saving_pct.median()) < 0.06, f"{p3.save.median():.1f}%")

for nme, c, det in checks:
    print(("통과 " if c else "불일치 ") + nme + (f"  · {det}" if det else ""))
print(f"\n{sum(c for _, c, _ in checks)} / {len(checks)} 통과")

# ---------- 차이 진단 ----------
print("\n[① 차이 진단]")
sq = set(zip(c5.price_tier, c5.category, c5.product_id)); pdx = set(zip(f.tier, f.cat, f.product_id))
print("SQL에만:", sorted(sq - pdx)); print("판다스에만:", sorted(pdx - sq))
for t in (1, 2, 3):
    b = v[v.tier == t].price.max(); print(f"구간 {t}/{t+1} 경계 ₹{int(b)}: 같은 가격 제품 {int((v.price == b).sum())}개가 두 구간에 나뉨" if (v[v.tier == t + 1].price.min() == b) else f"구간 {t}/{t+1} 경계 동점 없음")
print("\n[③ 차이 진단]")
diff = mm[mm.alt != mm.alternative_product]
tie = 0
for _, r_ in diff.iterrows():
    a = d3[d3.product_name == r_.orig].iloc[0]
    def jj(name):
        b = d3[d3.product_name == name].iloc[0]; c = len(a.words & b.words); return round(c / (len(a.words) + len(b.words) - c), 6), b.rating_f
    if jj(r_.alt) == jj(r_.alternative_product): tie += 1
print(f"다른 대체품 {len(diff)}건 중 유사도와 평점이 완전히 같은 동점: {tie}건")
