"""팀원 코드(예산별 가성비 추천)를 내려받기 부분만 빼고 그대로 실행해 숫자를 확인한다.
사용: python run_teammate_c5.py <amazon.csv> <출력 폴더>
MIN_RATING_C5 = 4.0, TOP_N = 3 (현지훈 님 노트북 설정값으로 확인).
"""
import sqlite3, sys, json
import pandas as pd

CSV_PATH, OUT = sys.argv[1], sys.argv[2]
MIN_RATING_C5, MIN_PRODUCTS_PER_CAT, TOP_N = 4.0, 5, 3

raw = pd.read_csv(CSV_PATH, dtype=str, keep_default_na=False, encoding="utf-8-sig")
conn = sqlite3.connect(":memory:")
raw.to_sql("amazon", conn, if_exists="replace", index=False)
q = lambda sql, **p: pd.read_sql_query(sql, conn, params=p)

conn.executescript("""
CREATE VIEW amazon_clean AS
WITH dedup AS (
    SELECT *, ROW_NUMBER() OVER (PARTITION BY product_id
        ORDER BY CASE WHEN REPLACE(rating_count, ',', '') GLOB '[0-9]*'
                      THEN CAST(REPLACE(rating_count, ',', '') AS INTEGER) END DESC, rowid) AS dup_rn
    FROM amazon
),
t AS (
    SELECT product_id, product_name, category,
           REPLACE(REPLACE(discounted_price, '₹', ''), ',', '') AS dp,
           REPLACE(REPLACE(actual_price, '₹', ''), ',', '') AS ap,
           REPLACE(discount_percentage, '%', '') AS dpct,
           TRIM(rating) AS rt, REPLACE(rating_count, ',', '') AS rc,
           user_id, review_id, review_content,
           CASE WHEN instr(category, '|') > 0 THEN substr(category, 1, instr(category, '|') - 1) ELSE category END AS lv1,
           CASE WHEN instr(category, '|') > 0 THEN substr(category, instr(category, '|') + 1) ELSE '' END AS rest
    FROM dedup WHERE dup_rn = 1
),
t2 AS (
    SELECT *, CASE WHEN rest = '' THEN NULL WHEN instr(rest, '|') > 0 THEN substr(rest, 1, instr(rest, '|') - 1) ELSE rest END AS lv2
    FROM t
)
SELECT product_id, product_name, lv1 AS cat_lv1, lv2 AS cat_lv2,
       CASE WHEN lv2 IS NULL THEN NULL ELSE lv1 || ' > ' || lv2 END AS cat_lv12,
       CASE WHEN dp GLOB '[0-9]*' THEN CAST(dp AS REAL) END AS price,
       CASE WHEN ap GLOB '[0-9]*' THEN CAST(ap AS REAL) END AS act_price,
       CASE WHEN dpct GLOB '[0-9]*' THEN CAST(dpct AS REAL) END AS disc_pct,
       CASE WHEN rt GLOB '[0-9]*' THEN CAST(rt AS REAL) END AS r,
       CASE WHEN rc GLOB '[0-9]*' THEN CAST(rc AS INTEGER) END AS v,
       CASE WHEN review_id IS NULL OR review_id = '' THEN 0
            ELSE LENGTH(review_id) - LENGTH(REPLACE(review_id, ',', '')) + 1 END AS n_reviews,
       user_id, LOWER(review_content) AS txt
FROM t2;
""")

res = {}
res["counts"] = q("SELECT (SELECT COUNT(*) FROM amazon) AS raw_rows, (SELECT COUNT(DISTINCT product_id) FROM amazon) AS raw_products, COUNT(*) AS clean_rows FROM amazon_clean").iloc[0].to_dict()
res["nulls"] = q("SELECT SUM(r IS NULL) AS r_null, SUM(v IS NULL) AS v_null, SUM(price IS NULL) AS p_null FROM amazon_clean").iloc[0].to_dict()
grp = q("SELECT cat_lv12, COUNT(*) AS n FROM amazon_clean WHERE cat_lv12 IS NOT NULL GROUP BY cat_lv12 ORDER BY n DESC")
res["lv12_groups"] = len(grp); res["lv12_ge5"] = int((grp.n >= 5).sum())
grp.to_csv(f"{OUT}/lv12_groups.csv", index=False)

c5 = q("""
WITH valid AS (
    SELECT product_id, product_name, cat_lv12 AS category, price, r, v
    FROM amazon_clean
    WHERE price IS NOT NULL AND r IS NOT NULL AND v IS NOT NULL AND cat_lv12 IS NOT NULL
),
bucketed AS (SELECT *, NTILE(4) OVER (ORDER BY price) AS price_tier FROM valid),
tier_range AS (SELECT price_tier, MIN(price) AS tier_min, MAX(price) AS tier_max FROM bucketed GROUP BY price_tier),
p_ord AS (
    SELECT price_tier, category, price,
           ROW_NUMBER() OVER (PARTITION BY price_tier, category ORDER BY price) AS rn,
           COUNT(*) OVER (PARTITION BY price_tier, category) AS cnt
    FROM bucketed
),
p_med AS (SELECT price_tier, category, AVG(price) AS med_price, MAX(cnt) AS n_cell FROM p_ord WHERE rn IN ((cnt + 1) / 2, (cnt + 2) / 2) GROUP BY price_tier, category),
v_ord AS (
    SELECT price_tier, category, v,
           ROW_NUMBER() OVER (PARTITION BY price_tier, category ORDER BY v) AS rn,
           COUNT(*) OVER (PARTITION BY price_tier, category) AS cnt
    FROM bucketed
),
v_med AS (SELECT price_tier, category, AVG(v) AS med_v FROM v_ord WHERE rn IN ((cnt + 1) / 2, (cnt + 2) / 2) GROUP BY price_tier, category),
ranked AS (
    SELECT b.*, tr.tier_min, tr.tier_max, pm.med_price, vm.med_v, pm.n_cell,
           ROW_NUMBER() OVER (PARTITION BY b.price_tier, b.category ORDER BY b.r DESC, b.v DESC) AS rn
    FROM bucketed b
    JOIN tier_range tr ON tr.price_tier = b.price_tier
    JOIN p_med pm ON pm.price_tier = b.price_tier AND pm.category = b.category
    JOIN v_med vm ON vm.price_tier = b.price_tier AND vm.category = b.category
    WHERE b.price <= pm.med_price AND b.v >= vm.med_v AND b.r >= :min_rating AND pm.n_cell >= :min_products
)
SELECT price_tier, tier_min, tier_max, category, product_id, product_name, price, r, v, rn, med_price, med_v, n_cell
FROM ranked WHERE rn <= :top_n ORDER BY price_tier, category, rn
""", min_rating=MIN_RATING_C5, min_products=MIN_PRODUCTS_PER_CAT, top_n=TOP_N)
c5.to_csv(f"{OUT}/c5_result.csv", index=False)
res["c5_rows"] = len(c5)
res["c5_cells"] = int(c5.groupby(["price_tier", "category"]).ngroups)
res["tiers"] = c5.groupby("price_tier")[["tier_min", "tier_max"]].first().reset_index().to_dict("records")
res["cells_per_tier"] = c5.groupby("price_tier").category.nunique().to_dict()

# 칸(가격 구간 x 제품군) 전체 크기: 5개 이상인 칸 수
cells = q("""
WITH valid AS (SELECT price, cat_lv12 AS category FROM amazon_clean WHERE price IS NOT NULL AND r IS NOT NULL AND v IS NOT NULL AND cat_lv12 IS NOT NULL),
b AS (SELECT *, NTILE(4) OVER (ORDER BY price) AS price_tier FROM valid)
SELECT price_tier, category, COUNT(*) AS n FROM b GROUP BY 1, 2
""")
cells.to_csv(f"{OUT}/c5_cells.csv", index=False)
res["cells_total"] = len(cells); res["cells_ge5"] = int((cells.n >= 5).sum())
json.dump(res, open(f"{OUT}/teammate_summary.json", "w", encoding="utf-8"), ensure_ascii=False, indent=1, default=str)
print(json.dumps(res, ensure_ascii=False, indent=1, default=str))
pd.set_option("display.width", 250); pd.set_option("display.max_colwidth", 45)
print(c5[["price_tier", "category", "product_name", "price", "r", "v", "rn"]].to_string())
