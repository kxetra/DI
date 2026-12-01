"""개인 과제 쿼리 결과를 results/ 폴더에 마크다운 표로 저장한다 (깃허브에서 바로 읽히게).
사용: python export_results.py <amazon.csv>
"""
import sys, pathlib
from runner import run

HERE = pathlib.Path(__file__).parent
NAMES = {"Q0c": "00-data-quality", "Q1": "A-real-discount", "Q1b": "A-evidence-discount-illusion",
         "Q2": "B-hidden-gem", "Q3": "C-co-category-partner", "Q4": "D-first-happy-experience",
         "Q5": "E-same-price-more-satisfaction"}

res, _ = run(sys.argv[1])
out = HERE / "results"; out.mkdir(exist_ok=True)
for k, name in NAMES.items():
    df = res[k].copy()
    for c in df.columns:
        if df[c].dtype == object:
            df[c] = df[c].astype(str).str.slice(0, 60)
    (out / f"{name}.md").write_text(f"# {name}\n\n덕디비 실행 결과 (빅쿼리 문법 쿼리를 덕디비로 옮겨 실행)\n\n" + df.to_markdown(index=False) + "\n", encoding="utf-8")
    print("saved", name, len(df))
