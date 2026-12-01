# 팀 · 판다스 독립 검증

```
통과 ① 정제 후 제품 수  · 1351
통과 ① 제품군 수 / 5개 이상  · 29 / 18
불일치 ① 추천 수  · SQL 89 / 판다스 90
불일치 ① 칸 수  · 38
불일치 ① 추천 상품 집합 일치
통과 ① 가격 구간 범위  · [(39, 349), (349, 899), (899, 2179), (2199, 77990)]
통과 ① 참고: 구간 경계 가격에 동점  · 경계 [349, 899, 2179] 중 같은 가격이 두 구간에 걸친 경우 있음 → NTILE이 동점을 임의로 나눔
통과 ③ 정제 후 제품 수  · 1348
통과 ③ 대체품을 찾은 원본 수  · SQL 284 / 판다스 284
통과 ③ 원본 상품 집합 일치
불일치 ③ 유사도 · 절약률 일치
불일치 ③ 대체품 선택 일치 (동점 제외)  · 다른 대체품 17건 (유사도·평점 동점이면 SQL이 임의로 고름)
불일치 ③ 절약률 중앙값  · 20.0%

7 / 13 통과

[① 차이 진단]
SQL에만: [(1, 'Electronics > HomeTheater,TV&Video', 'B08PPHFXG3'), (2, 'Computers&Accessories > Accessories&Peripherals', 'B083342NKJ'), (2, 'Electronics > Headphones,Earbuds&Accessories', 'B08MTLLSL8'), (2, 'Electronics > HomeTheater,TV&Video', 'B09BW334ML'), (2, 'Home&Kitchen > Kitchen&HomeAppliances', 'B076VQS87V'), (3, 'Computers&Accessories > Accessories&Peripherals', 'B07XLCFSSN')]
판다스에만: [(1, 'Electronics > Headphones,Earbuds&Accessories', 'B07DKZCZ89'), (1, 'Electronics > HomeTheater,TV&Video', 'B07ZR4S1G4'), (2, 'Computers&Accessories > Accessories&Peripherals', 'B07Z1X6VFC'), (2, 'Electronics > Headphones,Earbuds&Accessories', 'B07GPXXNNG'), (2, 'Electronics > HomeTheater,TV&Video', 'B005LJQMCK'), (2, 'Home&Kitchen > Kitchen&HomeAppliances', 'B01MY839VW'), (3, 'Computers&Accessories > Accessories&Peripherals', 'B0B8SRZ5SV')]
구간 1/2 경계 ₹349: 같은 가격 제품 25개가 두 구간에 나뉨
구간 2/3 경계 ₹899: 같은 가격 제품 15개가 두 구간에 나뉨
구간 3/4 경계 동점 없음

[③ 차이 진단]
다른 대체품 17건 중 유사도와 평점이 완전히 같은 동점: 17건
```
