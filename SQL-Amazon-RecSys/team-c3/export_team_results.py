"""C3 팀 쿼리 결과를 results/ 폴더에 마크다운 표로 저장한다.
사용: python export_team_results.py <team-c3 폴더>
"""
import sys, json, pathlib
import pandas as pd

T = pathlib.Path(sys.argv[1]); out = T / "results"; out.mkdir(exist_ok=True)


def save(name, df, note):
    df = df.copy()
    for c in df.columns:
        if df[c].dtype == object:
            df[c] = df[c].astype(str).str.slice(0, 55)
    (out / f"{name}.md").write_text(f"# {name}\n\n{note}\n\n" + df.to_markdown(index=False) + "\n", encoding="utf-8")


c5 = pd.read_csv(T / "c5_result.csv")
save("1-price-tier-by-category", c5[["price_tier", "tier_min", "tier_max", "category", "product_name", "price", "r", "v", "rn"]],
     "① 가격대 × 항목별 추천 상품 (현지훈) · SQLite 실행 · MIN_RATING_C5 = 4.0, MIN_PRODUCTS_PER_CAT = 5, TOP_N = 3")
alt = pd.read_csv(T / "alt_result_all.csv")
save("3-cheaper-alternative-top20", alt.head(20), "③ 더 저렴한 제품 추천 (장채은) · 빅쿼리 쿼리를 덕디비로 옮겨 실행 · 절약률 상위 20개")
gm = json.load(open(T / "gem_metrics.json", encoding="utf-8"))
(out / "2-hidden-gem-metrics.md").write_text("# 2-hidden-gem-metrics\n\n② 숨은 강자 찾기 (박근아) · 오프라인 지표 (판다스 계산)\n\n" +
                                             pd.DataFrame([gm]).T.rename(columns={0: "값"}).to_markdown() + "\n", encoding="utf-8")
print("team results exported")
