ALT_SQL = """WITH tokens AS (
  SELECT product_id, product_name, leaf_category,
         discounted_price, rating, rating_count,
         LOWER(SPLIT(product_name, ' ')[SAFE_OFFSET(0)]) AS brand,
         -- 상품명을 소문자 단어 배열로 (중복 제거, 3글자 미만·불용어 제외)
         ARRAY(
           SELECT DISTINCT w
           FROM UNNEST(REGEXP_EXTRACT_ALL(LOWER(product_name),
                                          r'[a-z0-9]+')) AS w
           WHERE LENGTH(w) >= 3
             AND w NOT IN ('with', 'for', 'and', 'the', 'compatible',
                           'pack', 'black', 'white', 'blue', 'grey',
                           'red', 'inch', 'set')
         ) AS words
  FROM `amazon.sales_clean`
),
pairs AS (
  SELECT a.product_id AS a_id, a.product_name AS a_name,
         a.discounted_price AS a_price, a.rating AS a_rating,
         b.product_name AS b_name, b.discounted_price AS b_price,
         b.rating AS b_rating, b.rating_count AS b_rating_count,
         a.leaf_category,
         (SELECT COUNT(*) FROM UNNEST(a.words) AS w
          WHERE w IN UNNEST(b.words))  AS common_words,  -- 교집합
         ARRAY_LENGTH(a.words) AS a_len,
         ARRAY_LENGTH(b.words) AS b_len
  FROM tokens a
  JOIN tokens b
    ON  a.leaf_category = b.leaf_category       -- 같은 세부 카테고리
    AND a.brand != b.brand                      -- 다른 브랜드
    AND b.discounted_price < a.discounted_price -- 더 저렴
),
scored AS (
  SELECT *,
    SAFE_DIVIDE(common_words,
                a_len + b_len - common_words) AS jaccard
  FROM pairs
  WHERE common_words >= 2
),
best AS (
  SELECT *,
    ROW_NUMBER() OVER (PARTITION BY a_id
                       ORDER BY jaccard DESC, b_rating DESC) AS rk
  FROM scored
  WHERE jaccard >= 0.3               -- 충분히 비슷한 상품만
    AND b_rating >= a_rating - 0.1   -- 품질이 크게 떨어지지 않게
    AND b_rating_count >= 100        -- 검증된 대체품만
)
SELECT leaf_category,
       a_name  AS original_product,    a_price AS original_price,
       a_rating AS original_rating,
       b_name  AS alternative_product, b_price AS alternative_price,
       b_rating AS alternative_rating,
       ROUND(jaccard, 2)                       AS similarity,
       ROUND((1 - b_price / a_price) * 100, 1) AS saving_pct
FROM best
WHERE rk = 1                     -- 원본마다 가장 비슷한 대체품 1개
ORDER BY saving_pct DESC
LIMIT 20;"""
