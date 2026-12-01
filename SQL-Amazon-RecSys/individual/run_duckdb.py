"""빅쿼리용 SQL(recsys-bigquery.sql)을 덕디비 문법으로 바꿔 실제로 실행하고 결과를 보여 준다."""
import re, sys, duckdb, pathlib
here = pathlib.Path(__file__).parent
csv = sys.argv[1]
sql = (here / "recsys-bigquery.sql").read_text(encoding="utf-8")

subs = [
    ("amazon_ds.", ""),
    ("(SELECT STRING_AGG(TRIM(x), ',' ORDER BY TRIM(x)) FROM UNNEST(SPLIT(user_id, ',')) AS x)", "array_to_string(list_sort(list_transform(string_split(user_id, ','), lambda x: trim(x))), ',')"),
    ("PERCENTILE_CONT(", "quantile_cont("), ("COUNTIF(", "count_if("),
    
    ("SAFE_CAST", "TRY_CAST"), ("FLOAT64", "DOUBLE"), ("INT64", "BIGINT"),
    ("PERCENTILE_DISC(rating_count, 0.5)", "quantile_disc(rating_count, 0.5)"),
    ("UNNEST(SPLIT(p.user_id, ',')) AS uid", "unnest(string_split(p.user_id, ',')) AS t(uid)"),
    ("ARRAY_LENGTH(REGEXP_EXTRACT_ALL(", "len(regexp_extract_all("),
]
for a, b in subs:
    sql = sql.replace(a, b)

con = duckdb.connect()
con.execute(f"CREATE TABLE amazon_raw AS SELECT * FROM read_csv('{csv}', header=true, all_varchar=true, quote='\"', escape='\"')")
blocks = re.split(r"^-- ■ ", sql, flags=re.M)[1:]
import pandas as pd
pd.set_option("display.width", 250); pd.set_option("display.max_columns", 20); pd.set_option("display.max_colwidth", 40)
for b in blocks:
    title = b.splitlines()[0]
    print("\n=====", title)
    res = con.sql("-- " + b)
    if res is not None:
        print(res.df().to_string())
print("\nproducts:", con.sql("select count(*) from products").fetchall(),
      "product_users:", con.sql("select count(*) from product_users").fetchall())
