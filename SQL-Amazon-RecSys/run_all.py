"""한 번에 다시 실행: 쿼리 실행 → 결과 표 → 판다스 검증 → 숫자 감사 → 발표 자료(PPTX) 생성.

사용:
    pip install -r requirements.txt
    python run_all.py                 # data/amazon.csv 사용 (없으면 kagglehub로 내려받기 시도)
    python run_all.py path/to/amazon.csv
"""
import sys, subprocess, pathlib, shutil

ROOT = pathlib.Path(__file__).parent.resolve()
IND, TEAM = ROOT / "individual", ROOT / "team-c3"
PY = sys.executable


def get_csv():
    if len(sys.argv) > 1:
        return pathlib.Path(sys.argv[1]).resolve()
    csv = ROOT / "data" / "amazon.csv"
    if csv.exists():
        return csv
    try:
        import kagglehub
        path = pathlib.Path(kagglehub.dataset_download("karkavelrajaj/amazon-sales-dataset"))
        src = sorted(path.glob("*.csv"))[0]
        csv.parent.mkdir(exist_ok=True); shutil.copy(src, csv)
        return csv
    except Exception as e:
        sys.exit(f"data/amazon.csv가 없습니다. data/README.md를 보고 내려받아 주세요. ({e})")


def step(title, args, cwd, save_to=None):
    print(f"\n=== {title}")
    r = subprocess.run([PY, "-W", "ignore", *map(str, args)], cwd=cwd, capture_output=True, text=True, encoding="utf-8")
    if r.returncode != 0:
        print(r.stdout[-2000:], r.stderr[-3000:]); sys.exit(f"실패: {title}")
    tail = "\n".join(r.stdout.strip().splitlines()[-3:]); print(tail)
    if save_to:
        pathlib.Path(save_to).write_text(f"# {title}\n\n```\n{r.stdout.strip()}\n```\n", encoding="utf-8")


csv = get_csv()
(IND / "results").mkdir(exist_ok=True); (TEAM / "results").mkdir(exist_ok=True)
(IND / "slides").mkdir(exist_ok=True); (TEAM / "slides").mkdir(exist_ok=True)

# 개인 과제 (추천 5개)
step("개인 · 쿼리 실행과 결과 표", ["export_results.py", csv], IND)
step("개인 · 판다스 독립 검증", ["verify_pandas.py", csv], IND, IND / "results" / "verification.md")

# C3 팀 (추천 3개)
step("팀 ① 가격대 × 항목별 (SQLite)", ["run_teammate_c5.py", csv, TEAM], TEAM)
step("팀 ③ 더 저렴한 제품 (덕디비)", ["run_teammate_alt.py", csv, TEAM], TEAM)
step("팀 ② 숨은 강자 지표", ["compute_gem_metrics.py", csv, TEAM], TEAM)
step("팀 · 결과 표", ["export_team_results.py", TEAM], TEAM)
step("팀 · 판다스 독립 검증", ["verify_team_pandas.py", csv, TEAM], TEAM, TEAM / "results" / "verification.md")

# 숫자 감사 (발표 자료 · README의 숫자를 원본에서 다시 계산)
step("숫자 감사", ["audit_numbers.py", csv], ROOT)

# 발표 자료
step("개인 발표 자료", ["build_personal_deck.py", csv, IND / "slides" / "individual-recsys-5.pptx"], IND)
step("C3 팀 발표 자료", ["build_deck.py", csv, TEAM, TEAM / "slides" / "C3-team-recsys.pptx"], TEAM)
print("\n완료. PDF가 필요하면 Windows + PowerPoint에서 export_pdf.ps1 을 실행하세요.")
