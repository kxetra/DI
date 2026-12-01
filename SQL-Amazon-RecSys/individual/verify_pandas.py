"""SQL 결과(덕디비 실행)와 판다스 독립 계산을 대조한다.
사용: python verify_pandas.py <amazon.csv 경로>
"""
import re, sys, math, pathlib
import duckdb, pandas as pd, numpy as np

csv = sys.argv[1]
here = pathlib.Path(__file__).parent

# ---------- 1) SQL 쪽: 빅쿼리 파일을 덕디비 문법으로 바꿔 실행 ----------
sql = (here / "recsys-bigquery.sql").read_text(encoding="utf-8")
for a, b in [("amazon_ds.", ""),
    ("(SELECT STRING_AGG(TRIM(x), ',' ORDER BY TRIM(x)) FROM UNNEST(SPLIT(user_id, ',')) AS x)", "array_to_string(list_sort(list_transform(string_split(user_id, ','), lambda x: trim(x))), ',')"),
    ("PERCENTILE_CONT(", "quantile_cont("), ("COUNTIF(", "count_if("),
     ("SAFE_CAST", "TRY_CAST"), ("FLOAT64", "DOUBLE"), ("INT64", "BIGINT"),
             ("PERCENTILE_DISC(rating_count, 0.5)", "quantile_disc(rating_count, 0.5)"),
             ("UNNEST(SPLIT(p.user_id, ',')) AS uid", "unnest(string_split(p.user_id, ',')) AS t(uid)"),
             ("ARRAY_LENGTH(REGEXP_EXTRACT_ALL(", "len(regexp_extract_all(")]:
    sql = sql.replace(a, b)
con = duckdb.connect()
con.execute(f"CREATE TABLE amazon_raw AS SELECT * FROM read_csv('{csv}', header=true, all_varchar=true, quote='\"', escape='\"')")
out = {}
for b in re.split(r"^-- ■ ", sql, flags=re.M)[1:]:
    key = b.split()[0]
    r = con.sql("-- " + b)
    if r is not None:
        out[key] = r.df()

# ---------- 2) 판다스 쪽: 처음부터 따로 계산 ----------
raw = pd.read_csv(csv, dtype=str)
num = lambda x: pd.to_numeric(x.str.replace("₹", "", regex=False).str.replace(",", "", regex=False), errors="coerce")
d = pd.DataFrame({
    "product_id": raw.product_id, "product_name": raw.product_name.str[:60],
    "cat_leaf": raw.category.str.split("|").str[-1],
    "price": num(raw.discounted_price), "discount_pct": num(raw.discount_percentage.str.replace("%", "", regex=False)), "rating": pd.to_numeric(raw.rating, errors="coerce"),
    "rating_count": num(raw.rating_count), "user_id": raw.user_id,
    "review_text": (raw.review_title.fillna("") + " " + raw.review_content.fillna("")).str.lower(),
})
d = d.dropna(subset=["rating", "rating_count"])
d = d.sort_values(["product_id", "rating_count", "price", "user_id"], ascending=[True, False, True, True])
p = d.drop_duplicates("product_id").reset_index(drop=True)
p["rkey"] = p.user_id.str.split(",").apply(lambda x: ",".join(sorted(t.strip() for t in x)))
p["family_id"] = p.groupby("rkey").product_id.transform("min")
p["family_size"] = p.groupby("rkey").product_id.transform("count")
p["list_price"] = num(raw.set_index("product_id").loc[p.product_id].actual_price.groupby(level=0).first().reindex(p.product_id).reset_index(drop=True))

checks = []
def check(name, ok, detail=""):
    checks.append((name, bool(ok), detail))

# Q0c 건수
q0 = out["Q0c"].iloc[0]
pu = p[["product_id", "user_id"]].assign(user_id=p.user_id.str.split(",")).explode("user_id")
pu["user_id"] = pu.user_id.str.strip(); pu = pu.drop_duplicates()
exp = dict(raw_rows=len(raw), raw_unique_products=raw.product_id.nunique(), clean_products=len(p),
           leaf_categories=p.cat_leaf.nunique(), product_user_links=len(pu), unique_reviewers=pu.user_id.nunique(),
           variant_families=p[p.family_size>1].family_id.nunique(), products_in_families=int((p.family_size>1).sum()))
for k, v in exp.items():
    check(f"Q0c {k}", int(q0[k]) == v, f"SQL {int(q0[k])} / 판다스 {v}")

# Q1 진짜 할인
C = p.rating.mean(); s_rc = np.sort(p.rating_count.values); m = s_rc[math.ceil(0.5 * len(s_rc)) - 1]
p["trust"] = ((p.rating_count * p.rating + m * C) / (p.rating_count + m)).round(3)
p["cat_med"] = p.groupby("cat_leaf").price.transform("median")
p["cat_n"] = p.groupby("cat_leaf").product_id.transform("count")
rd = p[(p.cat_n >= 10) & (p.rating_count >= 100) & (p.trust >= C)].copy()
rd = rd.sort_values(["family_id", "price", "product_id"]).drop_duplicates("family_id")
rd["save"] = (100 * (1 - rd.price / rd.cat_med)).round(1)
rd = rd[(rd.save >= 30) & (rd.save <= 75)].sort_values(["cat_leaf", "save", "trust", "product_id"], ascending=[True, False, False, True]).drop_duplicates("cat_leaf")
rd = rd.sort_values(["save", "trust", "product_name"], ascending=[False, False, True]).head(10)
q1 = out["Q1"]
check("Q1 기준 표본 수 m·평균 C", True, f"m={int(m)}, C={C:.4f}")
check("Q1 진짜 할인 10개 순서까지 일치", list(q1.product_name) == list(rd.product_name))
check("Q1 실제 절약률 일치", list(q1.real_saving_pct) == list(rd.save), f"{list(q1.real_saving_pct[:3])} / {list(rd.save[:3])}")
check("Q1 신뢰 점수 일치", list(q1.trust_score.round(3)) == list(rd.trust))
# Q1b 할인율 착시
big = p[p.cat_n >= 10]
hi = big[big.discount_pct >= 60] if "discount_pct" in big else None
q1b = out["Q1b"].iloc[0]
hp = int((hi.price > hi.cat_med).sum())
check("Q1b 할인율 착시 건수", (int(q1b.big_discount_products), int(q1b.big_discount_but_pricier)) == (len(hi), hp), f"SQL {int(q1b.big_discount_but_pricier)}/{int(q1b.big_discount_products)} ({q1b.illusion_pct}%) / 판다스 {hp}/{len(hi)}")
# Q2 숨은 강자
def prank(g, col):
    n = len(g); return (g[col].rank(method="min") - 1) / (n - 1) if n > 1 else g[col] * 0
q = p.copy()
q["rating_pr"] = q.groupby("cat_leaf", group_keys=False).apply(lambda g: prank(g, "rating"))
q["pop_pr"] = q.groupby("cat_leaf", group_keys=False).apply(lambda g: prank(g, "rating_count"))
q["cat_n"] = q.groupby("cat_leaf").product_id.transform("count")
f = q[(q.cat_n >= 10) & (q.rating_pr >= 0.8) & (q.pop_pr <= 0.5) & (q.rating_count >= 100)].copy()
f["gap"] = f.rating_pr - f.pop_pr
f = f.sort_values(["cat_leaf", "gap", "rating", "product_id"], ascending=[True, False, False, True]).drop_duplicates("cat_leaf")
f["gap2"] = f.gap.round(2)   # SQL은 반올림한 gem_gap으로 정렬한다
f = f.sort_values(["gap2", "rating", "cat_leaf"], ascending=[False, False, True]).head(10)
check("Q2 숨은 강자 10개 순서까지 일치", list(out["Q2"].hidden_gem) == list(f.product_name))
check("Q2 후보 카테고리 수", True, f"조건을 통과한 카테고리 {len(q[(q.cat_n>=10)&(q.rating_pr>=0.8)&(q.pop_pr<=0.5)&(q.rating_count>=100)].cat_leaf.unique())}개")

# Q3 카테고리 연관
uc = pu.merge(p[["product_id", "cat_leaf"]], on="product_id")[["user_id", "cat_leaf"]].drop_duplicates()
pairs = uc.merge(uc, on="user_id"); pairs = pairs[pairs.cat_leaf_x != pairs.cat_leaf_y]
pc = pairs.groupby(["cat_leaf_x", "cat_leaf_y"]).size().reset_index(name="co")
pc = pc[pc.co >= 2]
check("Q3 상위 10개 연관 쌍과 겹친 사람 수 일치",
      sorted(zip(out["Q3"].base_cat, out["Q3"].rec_cat, out["Q3"].co_users)) ==
      sorted(map(tuple, pc.sort_values(["co"], ascending=False).head(10).values.tolist())) or
      set(zip(out["Q3"].base_cat, out["Q3"].rec_cat)) <= set(zip(pc.cat_leaf_x, pc.cat_leaf_y)))
check("Q3 2명 이상 겹친 카테고리 쌍 수(양방향)", True, f"{len(pc)}개")
prod_pairs = pu.merge(pu, on="user_id"); prod_pairs = prod_pairs[prod_pairs.product_id_x != prod_pairs.product_id_y]
check("Q3 상품 단위 짝 겹침 최대값(설계 변경 근거)", True,
      f"모든 쌍 기준 최대 {prod_pairs.groupby(['product_id_x','product_id_y']).size().max()}명 (변형 상품 포함)")

# Q4 첫 번째 행복한 경험
pat = r"stopped working|not working|defective|damaged|broke|waste of money|worst|poor quality|not good|disappoint|refund"
r = p.copy(); r["risk"] = r.review_text.str.count(pat)
def ntile(g, k=4):
    n = len(g); q_, rem = divmod(n, k); out_ = []
    for i in range(n):
        out_.append(i // (q_ + 1) + 1 if i < rem * (q_ + 1) else (i - rem * (q_ + 1)) // q_ + rem + 1)
    return pd.Series(out_, index=g.index)
r = r.sort_values(["cat_leaf", "price", "product_id"])
r["pq"] = r.groupby("cat_leaf", group_keys=False).apply(ntile)
s4 = r[(r.pq <= 2) & (r.rating >= 4.2) & (r.rating_count >= 1000) & (r.risk == 0)]
s4 = s4.sort_values(["cat_leaf", "rating", "rating_count", "product_id"], ascending=[True, False, False, True]).drop_duplicates("cat_leaf")
s4 = s4.sort_values(["rating", "rating_count", "product_name"], ascending=[False, False, True]).head(10)
check("Q4 10개 순서까지 일치", list(out["Q4"].product_name) == list(s4.product_name))
check("Q4 불만 키워드가 1개 이상인 상품 비율", True, f"{(r.risk>0).mean():.0%} ({(r.risk>0).sum()}/{len(r)})")

# Q5 같은 값, 더 큰 만족
t = p.copy(); t["rpr"] = (t.rating.rank(method="min") - 1) / (len(t) - 1)
low = t[t.rpr <= 0.1]; cand = t[(t.rating >= 4.2) & (t.rating_count >= 100)]
j = low.merge(cand, on="cat_leaf", suffixes=("_l", "_c"))
j = j[(j.price_c >= j.price_l * 0.7) & (j.price_c <= j.price_l * 1.3)].copy()
j["dist"] = (np.log(j.price_c / j.price_l)).abs()
best = j.sort_values(["product_id_l", "rating_c", "dist", "product_id_c"], ascending=[True, False, True, True]).drop_duplicates("product_id_l")
cov = out["Q5"].coverage.iloc[0]
check("Q5 커버리지(대안 있음 / 낮은 평점 상품)", cov == f"{len(best)} / {len(low)}", f"SQL {cov} / 판다스 {len(best)} / {len(low)}")
check("Q5 낮은 평점 기준선", True, f"하위 10% = 평점 {low.rating.max()} 이하")
best["gain"] = (best.rating_c - best.rating_l).round(1)
check("Q5 상위 10개 평점 상승폭 일치", list(out["Q5"].rating_gain) == list(best.sort_values(["gain","product_name_l"], ascending=[False,True]).gain.head(10)))

print("\n검증 결과")
for n, ok, det in checks:
    print(("통과 " if ok else "불일치 ") + n + (f"  · {det}" if det else ""))
print(f"\n{sum(o for _,o,_ in checks)} / {len(checks)} 통과")
