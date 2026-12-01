# 데이터

원본 데이터는 저장소에 올리지 않습니다. 아래 둘 중 하나로 준비하세요.

1. **자동:** `python run_all.py` 를 실행하면 `kagglehub`로 내려받아 이 폴더에 `amazon.csv`로 저장합니다 (캐글 로그인 필요할 수 있음).
2. **직접:** [Kaggle · Amazon Sales Dataset](https://www.kaggle.com/datasets/karkavelrajaj/amazon-sales-dataset)에서 `amazon.csv`를 받아 이 폴더에 둡니다.

- 1,465행 × 16열 (상품 · 가격 · 할인율 · 평점 · 평점 수 · 쉼표로 묶인 리뷰어와 리뷰)
- 빅쿼리에서는 데이터 세트 `amazon_ds`에 테이블 `amazon_raw`로 올립니다 (헤더 1행 건너뛰기, 고급 옵션 "따옴표 안의 줄바꿈 허용").
