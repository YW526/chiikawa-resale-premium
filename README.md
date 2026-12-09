# chiikawa-resale-premium

번개장터 치이카와 굿즈 매물로 캐릭터, 품목, 한정·콜라보 여부에 따른 정가 대비 중고 프리미엄율을 예측한다.

## 실행

```bash
pip install -r requirements.txt
python analysis.py
```

`analysis.py`는 `data/listings.csv`를 읽어 프리미엄율을 계산하고, `figures/`와 `outputs/`에 그래프와 지표를 만든다.

매물을 다시 모을 때는 `python collect_bunjang.py`를 실행한다. `collect_cafe.py`는 네이버카페 판매글을 같은 형식으로 모은다.
