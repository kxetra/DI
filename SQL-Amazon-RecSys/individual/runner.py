"""개인 과제 실행기: recsys-bigquery.sql(빅쿼리 문법)을 덕디비 문법으로 바꿔 블록별로 실행한다.

    from runner import run
    res, con = run("data/amazon.csv")   # res["Q1"] 같은 판다스 표, con은 products 테이블이 있는 덕디비 연결

빅쿼리에서는 recsys-bigquery.sql을 그대로 붙여 넣어 실행하면 된다.
"""
import re, pathlib
import duckdb

HERE = pathlib.Path(__file__).parent
SUBS = [
    ("amazon_ds.", ""),
    ("(SELECT STRING_AGG(TRIM(x), ',' ORDER BY TRIM(x)) FROM UNNEST(SPLIT(user_id, ',')) AS x)",
     "array_to_string(list_sort(list_transform(string_split(user_id, ','), lambda x: trim(x))), ',')"),
    ("PERCENTILE_CONT(", "quantile_cont("), ("COUNTIF(", "count_if("),
    ("SAFE_CAST", "TRY_CAST"), ("FLOAT64", "DOUBLE"), ("INT64", "BIGINT"),
    ("PERCENTILE_DISC(rating_count, 0.5)", "quantile_disc(rating_count, 0.5)"),
    ("UNNEST(SPLIT(p.user_id, ',')) AS uid", "unnest(string_split(p.user_id, ',')) AS t(uid)"),
    ("ARRAY_LENGTH(REGEXP_EXTRACT_ALL(", "len(regexp_extract_all("),
]


def bigquery_sql():
    return (HERE / "recsys-bigquery.sql").read_text(encoding="utf-8")


def blocks(sql):
    """'-- ■ Qx' 제목으로 나눈 (키, 제목, 본문) 목록"""
    out = []
    for b in re.split(r"^-- ■ ", sql, flags=re.M)[1:]:
        title = b.splitlines()[0]
        out.append((title.split()[0], title, b))
    return out


def query_text(block):
    """블록에서 '▼ 쿼리' 아래 실제 SQL만 꺼낸다 (설명 주석 제외)"""
    lines = block.splitlines()
    try:
        i = next(k for k, l in enumerate(lines) if l.startswith("-- ▼ 쿼리"))
    except StopIteration:
        i = 0
    body = []
    for l in lines[i + 1:]:
        if l.startswith("-- ─────") or l.startswith("-- █"):
            break
        body.append(l)
    txt = "\n".join(body).strip("\n")
    return re.sub(r"\n{3,}", "\n\n", txt)


def run(csv):
    sql = bigquery_sql()
    for a, b in SUBS:
        sql = sql.replace(a, b)
    con = duckdb.connect()
    con.execute(f"""CREATE TABLE amazon_raw AS SELECT * FROM read_csv('{pathlib.Path(csv).as_posix()}', header=true, all_varchar=true, quote='"', escape='"')""")
    res = {}
    for key, title, b in blocks(sql):
        r = con.sql("-- " + b)
        if r is not None:
            res[key] = r.df()
    return res, con
