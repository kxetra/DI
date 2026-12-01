PREP_SQL = """CREATE VIEW amazon_clean AS
WITH dedup AS (   -- 평점 수가 가장 큰 행 (빈 값은 맨 뒤)
  SELECT *, ROW_NUMBER() OVER (
    PARTITION BY product_id
    ORDER BY CASE WHEN REPLACE(rating_count, ',', '')
                       GLOB '[0-9]*'
                  THEN CAST(REPLACE(rating_count, ',', '')
                            AS INTEGER) END DESC,
             rowid) AS dup_rn
  FROM amazon
),
t AS (
  SELECT product_id, product_name, category,
    REPLACE(REPLACE(discounted_price, '₹', ''), ',', '') AS dp,
    REPLACE(REPLACE(actual_price, '₹', ''), ',', '')     AS ap,
    REPLACE(discount_percentage, '%', '')                AS dpct,
    TRIM(rating)                                         AS rt,
    REPLACE(rating_count, ',', '')                       AS rc,
    user_id, review_id, review_content,
    CASE WHEN instr(category, '|') > 0
         THEN substr(category, 1, instr(category, '|') - 1)
         ELSE category END                               AS lv1,
    CASE WHEN instr(category, '|') > 0
         THEN substr(category, instr(category, '|') + 1)
         ELSE '' END                                     AS rest
  FROM dedup WHERE dup_rn = 1
),
t2 AS (
  SELECT *, CASE WHEN rest = '' THEN NULL
                 WHEN instr(rest, '|') > 0
                 THEN substr(rest, 1, instr(rest, '|') - 1)
                 ELSE rest END AS lv2
  FROM t
)
SELECT product_id, product_name,
  lv1 AS cat_lv1, lv2 AS cat_lv2,
  CASE WHEN lv2 IS NULL THEN NULL
       ELSE lv1 || ' > ' || lv2 END             AS cat_lv12,
  CASE WHEN dp GLOB '[0-9]*'
       THEN CAST(dp AS REAL) END                AS price,
  CASE WHEN ap GLOB '[0-9]*'
       THEN CAST(ap AS REAL) END                AS act_price,
  CASE WHEN dpct GLOB '[0-9]*'
       THEN CAST(dpct AS REAL) END              AS disc_pct,
  CASE WHEN rt GLOB '[0-9]*'
       THEN CAST(rt AS REAL) END                AS r,
  CASE WHEN rc GLOB '[0-9]*'
       THEN CAST(rc AS INTEGER) END             AS v,
  CASE WHEN review_id IS NULL OR review_id = '' THEN 0
       ELSE LENGTH(review_id)
            - LENGTH(REPLACE(review_id, ',', '')) + 1
  END                                           AS n_reviews,
  user_id, LOWER(review_content)                AS txt
FROM t2;"""

C5_SQL = """WITH valid AS (
  SELECT product_id, product_name, cat_lv12 AS category, price, r, v
  FROM amazon_clean
  WHERE price IS NOT NULL AND r IS NOT NULL
    AND v IS NOT NULL AND cat_lv12 IS NOT NULL
),
bucketed AS (   -- 가격 구간은 전체 기준 (예산은 절대 금액)
  SELECT *, NTILE(4) OVER (ORDER BY price) AS price_tier
  FROM valid
),
tier_range AS (
  SELECT price_tier, MIN(price) AS tier_min, MAX(price) AS tier_max
  FROM bucketed GROUP BY price_tier
),
p_ord AS (      -- 중앙값은 (가격 구간, 제품군) 칸 안에서
  SELECT price_tier, category, price,
    ROW_NUMBER() OVER (PARTITION BY price_tier, category
                       ORDER BY price) AS rn,
    COUNT(*) OVER (PARTITION BY price_tier, category) AS cnt
  FROM bucketed
),
p_med AS (
  SELECT price_tier, category, AVG(price) AS med_price,
         MAX(cnt) AS n_cell
  FROM p_ord WHERE rn IN ((cnt + 1) / 2, (cnt + 2) / 2)
  GROUP BY price_tier, category
),
v_ord AS (
  SELECT price_tier, category, v,
    ROW_NUMBER() OVER (PARTITION BY price_tier, category
                       ORDER BY v) AS rn,
    COUNT(*) OVER (PARTITION BY price_tier, category) AS cnt
  FROM bucketed
),
v_med AS (
  SELECT price_tier, category, AVG(v) AS med_v
  FROM v_ord WHERE rn IN ((cnt + 1) / 2, (cnt + 2) / 2)
  GROUP BY price_tier, category
),
ranked AS (
  SELECT b.*, tr.tier_min, tr.tier_max, pm.med_price, vm.med_v,
    ROW_NUMBER() OVER (PARTITION BY b.price_tier, b.category
                       ORDER BY b.r DESC, b.v DESC) AS rn
  FROM bucketed b
  JOIN tier_range tr ON tr.price_tier = b.price_tier
  JOIN p_med pm ON pm.price_tier = b.price_tier
               AND pm.category = b.category
  JOIN v_med vm ON vm.price_tier = b.price_tier
               AND vm.category = b.category
  WHERE b.price <= pm.med_price
    AND b.v >= vm.med_v
    AND b.r >= :min_rating
    AND pm.n_cell >= :min_products
)
SELECT price_tier AS 가격구간,
       printf('₹%.0f ~ ₹%.0f', tier_min, tier_max) AS 구간범위,
       category AS 제품군, product_id, product_name,
       price AS 가격, r AS 평점, v AS 평점수, rn AS 순위
FROM ranked
WHERE rn <= :top_n
ORDER BY price_tier, category, rn;"""

GEM_SQL = """WITH ranked AS (
  SELECT product_id, product_name, cat_leaf, rating, rating_count,
    PERCENT_RANK() OVER (PARTITION BY cat_leaf
                         ORDER BY rating)       AS rating_pr,  -- 평점 위치
    PERCENT_RANK() OVER (PARTITION BY cat_leaf
                         ORDER BY rating_count) AS pop_pr,     -- 인기 위치
    COUNT(*) OVER (PARTITION BY cat_leaf)        AS cat_n,
    FIRST_VALUE(product_name) OVER (PARTITION BY cat_leaf
         ORDER BY rating_count DESC, product_id) AS cat_bestseller
  FROM amazon_ds.products
)
SELECT cat_leaf, cat_n, product_name AS hidden_gem,
       rating, rating_count,
       ROUND(rating_pr, 2) AS rating_pr,
       ROUND(pop_pr, 2)    AS pop_pr,
       ROUND(rating_pr - pop_pr, 2) AS gem_gap,  -- 만족은 높은데 덜 알려진 정도
       cat_bestseller
FROM ranked
WHERE cat_n >= 10           -- 비교 상대가 충분한 카테고리
  AND rating_pr >= 0.8      -- 카테고리 안 평점 상위 20%
  AND pop_pr <= 0.5         -- 카테고리 안 인기 하위 50%
  AND rating_count >= 100   -- 우연한 고평점 제외
QUALIFY ROW_NUMBER() OVER (PARTITION BY cat_leaf
          ORDER BY rating_pr - pop_pr DESC, rating DESC, product_id) = 1
ORDER BY gem_gap DESC, rating DESC, cat_leaf
LIMIT 10;"""
