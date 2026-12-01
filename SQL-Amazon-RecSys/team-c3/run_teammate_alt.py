"""팀원 쿼리 '비슷한데 더 저렴한 대체품'(빅쿼리)을 덕디비 문법으로 옮겨 실행한다.
사용: python run_teammate_alt.py <amazon.csv> <출력 폴더>
원 쿼리의 중복 제거는 ORDER BY category라서 같은 상품의 어느 행이 남을지 정해지지 않는다.
여기서는 원 쿼리와 같게 category로 정렬하고, 동점이면 파일의 행 순서로 고정했다.
"""
import sys, json
import duckdb, pandas as pd

CSV, OUT = sys.argv[1], sys.argv[2]
con = duckdb.connect()
con.execute(f"""CREATE TABLE sales AS SELECT row_number() OVER () AS rid, * FROM read_csv('{CSV}', header=true, all_varchar=true, quote='"', escape='"')""")
con.execute(r"""
CREATE VIEW sales_clean AS
WITH parsed AS (
  SELECT product_id, product_name, category,
         split_part(category, '|', 1)                       AS main_category,
         regexp_extract(category, '[^|]+$')                 AS leaf_category,
         TRY_CAST(regexp_replace(discounted_price, '[^0-9.]', '', 'g') AS DOUBLE)    AS discounted_price,
         TRY_CAST(regexp_replace(actual_price, '[^0-9.]', '', 'g') AS DOUBLE)        AS actual_price,
         TRY_CAST(regexp_replace(discount_percentage, '[^0-9.]', '', 'g') AS DOUBLE) AS discount_pct,
         TRY_CAST(rating AS DOUBLE)                                                  AS rating,
         TRY_CAST(regexp_replace(rating_count, '[^0-9]', '', 'g') AS BIGINT)         AS rating_count,
         ROW_NUMBER() OVER (PARTITION BY product_id ORDER BY category, rid) AS rn
  FROM sales
)
SELECT * EXCLUDE (rn) FROM parsed
WHERE rn = 1 AND rating IS NOT NULL AND rating_count IS NOT NULL
""")
SQL = r"""
WITH tokens AS (
  SELECT product_id, product_name, leaf_category, discounted_price, rating, rating_count,
         lower(split_part(product_name, ' ', 1)) AS brand,
         list_distinct(list_filter(regexp_extract_all(lower(product_name), '[a-z0-9]+'),
              lambda w: length(w) >= 3 AND w NOT IN ('with','for','and','the','compatible','pack',
                                                    'black','white','blue','grey','red','inch','set'))) AS words
  FROM sales_clean
),
pairs AS (
  SELECT a.product_id AS a_id, a.product_name AS a_name, a.discounted_price AS a_price, a.rating AS a_rating,
         b.product_name AS b_name, b.discounted_price AS b_price, b.rating AS b_rating, b.rating_count AS b_rating_count,
         a.leaf_category,
         len(list_intersect(a.words, b.words)) AS common_words,
         len(a.words) AS a_len, len(b.words) AS b_len
  FROM tokens a JOIN tokens b
    ON a.leaf_category = b.leaf_category AND a.brand != b.brand AND b.discounted_price < a.discounted_price
),
scored AS (
  SELECT *, common_words / (a_len + b_len - common_words) AS jaccard FROM pairs WHERE common_words >= 2
),
best AS (
  SELECT *, ROW_NUMBER() OVER (PARTITION BY a_id ORDER BY jaccard DESC, b_rating DESC) AS rk
  FROM scored
  WHERE jaccard >= 0.3 AND b_rating >= a_rating - 0.1 AND b_rating_count >= 100
)
SELECT leaf_category, a_name AS original_product, a_price AS original_price, a_rating AS original_rating,
       b_name AS alternative_product, b_price AS alternative_price, b_rating AS alternative_rating,
       ROUND(jaccard, 2) AS similarity, ROUND((1 - b_price / a_price) * 100, 1) AS saving_pct
FROM best WHERE rk = 1
ORDER BY saving_pct DESC
"""
allres = con.sql(SQL).df()
allres.to_csv(f"{OUT}/alt_result_all.csv", index=False)
n_clean = con.sql("SELECT COUNT(*) FROM sales_clean").fetchall()[0][0]

summ = {"clean_products": int(n_clean), "originals_with_alt": len(allres),
        "median_saving": float(allres.saving_pct.median()), "median_similarity": float(allres.similarity.median()),
        "leaf_cats": int(allres.leaf_category.nunique())}
json.dump(summ, open(f"{OUT}/alt_summary.json", "w", encoding="utf-8"), ensure_ascii=False, indent=1)
print(summ)
pd.set_option("display.width", 260); pd.set_option("display.max_colwidth", 42)
print(allres.head(20).to_string())
print(allres.leaf_category.value_counts().head(8))
