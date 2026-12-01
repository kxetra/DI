# SQL 프로젝트 · Amazon 판매 데이터로 추천 시스템 설계하기

> **전체 지도:** AI 데이터 인텔리전스 2기 › M07 · SQL 데이터 분석 › 모듈 프로젝트 (개인 과제 + C3팀 발표) · 2026. 12. 1.

**같은 데이터로, 고객의 어떤 순간을 도울 수 있을까?**
평점을 그대로 줄 세우지 않고, 데이터에서 직접 찾은 사실에서 출발해 고객 여정의 순간마다 다른 추천을 SQL로 만들었다.

## 결론 먼저

- **개인 과제 (박근아):** 추천 5개. 믿고(A) → 발견하고(B) → 함께 사고(C) → 처음 성공하고(D) → 다시 돌아오게(E). 다섯 개 모두 SQL 구조가 다르고, 덕디비로 실행한 결과를 판다스로 독립 계산해 **23개 항목이 모두 일치**했다.
- **C3팀 발표 (장채은 · 현지훈 · 박근아):** 팀이 고른 추천 3개. 예산 안의 최선(①), 1위 옆의 강자(②), 더 싼 대체품(③).
- **숫자 감사:** 두 발표 자료와 이 문서에 적은 숫자 59개를 원본 CSV에서 판다스로 다시 계산해 **59개 모두 일치**했다 ([audit/number-audit.md](audit/number-audit.md)).
- **다시 실행:** `python run_all.py` 한 번이면 쿼리 실행 → 결과 표 → 검증 → 숫자 감사 → 발표 자료(PPTX)까지 다시 만든다.

## 바로 보기

GitHub는 PPTX 미리 보기를 지원하지 않습니다. 웹에서는 PDF로 보고, 원본은 PPTX를 내려받아(Download) 보세요.

| 자료 | 웹에서 보기 | 원본 (편집 가능) |
| --- | --- | --- |
| 개인 과제 · 추천 시스템 5개 (28장) | [PDF](individual/slides/individual-recsys-5.pdf) | [PPTX](individual/slides/individual-recsys-5.pptx) |
| C3팀 발표 · 추천 시스템 3개 (25장) | [PDF](team-c3/slides/C3-team-recsys.pdf) | [PPTX](team-c3/slides/C3-team-recsys.pptx) |

## 개인 과제 · 추천 시스템 5개

| | 이름 (화면 문구) | 출발한 데이터 사실 | SQL 구조 | 결과 |
| --- | --- | --- | --- | --- |
| A 믿고 | **진짜 할인** · "할인율이 아니라, 실제로 싼 상품" | 할인율 60% 이상 325개 중 115개(35.4%)는 할인 뒤에도 카테고리 중앙값보다 비쌈 | 카테고리 중앙값(PERCENTILE_CONT) 대비 실제 절약률 · 베이지안 신뢰 점수 · 변형 묶음 정리 | [표](individual/results/A-real-discount.md) · [근거](individual/results/A-evidence-discount-illusion.md) |
| B 발견하고 | **숨은 강자 찾기** · "1위 옆, 덜 알려진 진짜 강자" | 대분류 3개가 97% · 상위 10% 상품이 평점 수의 61% | 카테고리 안 PERCENT_RANK 교차 · FIRST_VALUE · QUALIFY | [표](individual/results/B-hidden-gem.md) |
| C 함께 사고 | **함께 챙기는 짝꿍** · "함께 챙긴 종류" | 상품 단위로 짝지으면 겹친 사람이 최대 1명 (리뷰어가 상품당 최대 8명) | UNNEST로 펼친 관계 · 카테고리 단위 자기 조인 · HAVING | [표](individual/results/C-co-category-partner.md) |
| D 처음 성공하고 | **첫 번째 행복한 경험** · "처음이라면 이것부터" | 상품 557개(41%)의 리뷰에 불만 단어 | 정규식 위험 점수 · NTILE 가격대 · CASE WHEN 꼬리표 | [표](individual/results/D-first-happy-experience.md) |
| E 다시 돌아오게 | **같은 값, 더 큰 만족** · "가격은 그대로" | 평점 하위 10% 상품 141개 중 대안이 있는 것은 54개 | 조건부 LEFT JOIN · 로그 가격비 · 커버리지(COUNT OVER) | [표](individual/results/E-same-price-more-satisfaction.md) |

- SQL 전문 (빅쿼리 문법, 추천마다 데이터 특성 · 최적화 · 서비스 설계 · 브레인스토밍 질문 주석 포함): [individual/recsys-bigquery.sql](individual/recsys-bigquery.sql)
- 정제 결과: 1,465행 → 중복 114행 정리 → 1,351개 → 평점 정보 없는 3개 제외 → **1,348개 상품** ([표](individual/results/00-data-quality.md))
- 검증: [individual/results/verification.md](individual/results/verification.md) (23 / 23 통과)

## C3팀 발표 · 추천 시스템 3개

| | 이름 | 작성 | 고객의 순간 | 핵심 SQL | 결과 |
| --- | --- | --- | --- | --- | --- |
| ① | 가격대 × 항목별 추천 상품 | 현지훈 | 예산을 정하고 고를 때 | NTILE(4) 가격 구간 × 제품군 칸 · 칸별 중앙값 (SQLite) | [표](team-c3/results/1-price-tier-by-category.md) |
| ② | 숨은 강자 찾기 | 박근아 | 1위와 비교하며 고를 때 | PERCENT_RANK · FIRST_VALUE · QUALIFY (빅쿼리) | [지표](team-c3/results/2-hidden-gem-metrics.md) |
| ③ | 더 저렴한 제품 추천 | 장채은 | 보던 상품이 비싸다고 느낄 때 | 상품명 단어 배열 · 자카드 유사도 · 자기 조인 (빅쿼리) | [표](team-c3/results/3-cheaper-alternative-top20.md) |

- 팀 SQL 원문은 발표 자료 부록과 [team-c3/code_snippets.py](team-c3/code_snippets.py) · [team-c3/code_snippets_alt.py](team-c3/code_snippets_alt.py)에 있다.
- 검증: [team-c3/results/verification.md](team-c3/results/verification.md). ①과 ③은 동점을 정렬 기준 없이 고르는 부분이 있어, 실행마다 결과가 조금 달라진다 (① 가격 경계 ₹349 · ₹899의 같은 가격 상품 40개, ③ 유사도 · 평점이 같은 대체품). 계산 오류가 아니라 정렬 기준을 보강할 곳이다.
- 발표 대본: [team-c3/presenter-script-hidden-gem-easy.md](team-c3/presenter-script-hidden-gem-easy.md)

## 다시 실행하기

```bash
pip install -r requirements.txt
python run_all.py                      # data/amazon.csv가 없으면 kagglehub로 내려받기 시도
python run_all.py path/to/amazon.csv   # 파일 경로를 직접 줄 때
powershell -File export_pdf.ps1        # (선택) Windows + PowerPoint에서 PDF 만들기
```

| 단계 | 스크립트 | 만드는 것 |
| --- | --- | --- |
| 개인 쿼리 실행 | `individual/runner.py` · `export_results.py` | 빅쿼리 SQL을 덕디비 문법으로 바꿔 실행 → `individual/results/*.md` |
| 개인 검증 | `individual/verify_pandas.py` | 판다스 독립 계산과 23개 항목 대조 |
| 팀 쿼리 실행 | `team-c3/run_teammate_c5.py` (SQLite) · `run_teammate_alt.py` (덕디비) · `compute_gem_metrics.py` | `team-c3/results/*.md` |
| 팀 검증 | `team-c3/verify_team_pandas.py` | 판다스 독립 계산과 대조, 동점 원인 진단 |
| 숫자 감사 | `audit_numbers.py` | 발표 자료 · README의 숫자 59개를 원본에서 재계산 → `audit/number-audit.md` |
| 발표 자료 | `individual/build_personal_deck.py` · `team-c3/build_deck.py` · `common/deck_style.py` | 두 PPTX (파워포인트 기본 차트라 데이터 편집 가능) |

빅쿼리에서는 [data/README.md](data/README.md)대로 `amazon_ds.amazon_raw`를 만든 뒤 `individual/recsys-bigquery.sql`의 블록을 Q0a → Q0b → Q0c → Q1 … 순서로 실행한다.

## 폴더 구조

```text
SQL-Amazon-RecSys/
├── README.md · run_all.py · audit_numbers.py · export_pdf.ps1 · requirements.txt
├── data/                 ← amazon.csv를 두는 곳 (저장소에는 올리지 않음)
├── common/deck_style.py  ← 두 발표 자료가 함께 쓰는 디자인
├── individual/           ← 개인 과제: SQL · 실행 · 검증 · 결과 · 발표 자료
├── team-c3/              ← C3팀: 팀원 쿼리 재실행 · 검증 · 지표 · 발표 자료 · 대본
└── audit/number-audit.md ← 숫자 감사 결과
```

## 한계

- 데이터에 날짜 · 구매 · 클릭 기록이 없어, 리뷰를 구매의 대리 신호로, 평점 수를 '알려진 정도'의 대리 지표로 썼다. 효과는 A/B 실험의 재방문 · 재구매로 확인해야 한다.
- 기준값(절약률 30%, 상위 20% · 하위 50%, 평점 4.2, 평점 수 100건 등)은 출발점이며 실험으로 조정한다.
- 같은 세부 카테고리 안에 다른 종류(부품 · 케이스)가 섞여 있어, 상품명 키워드로 더 거를 여지가 있다.

## 다시, 결론

같은 1,348개 상품에서 다섯 개의 사실(할인율 착시 · 쏠림 · 희소성 · 리뷰 속 불만 · 대안 부족)을 찾았고, 그 사실이 서로 다른 SQL 구조의 추천이 되었다. 결과는 판다스로 독립 검증했고, 숫자는 원본에서 다시 계산해 맞췄다.

**우리 서비스의 추천은, 고객이 지금 여정의 어느 순간에 있는지 알고 있나요?**

---

데이터: [Kaggle · Amazon Sales Dataset](https://www.kaggle.com/datasets/karkavelrajaj/amazon-sales-dataset) · 과정 가이드 원문과 원본 데이터는 올리지 않았습니다.
