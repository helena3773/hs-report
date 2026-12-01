# HS Report Daily 작성 절차 (예약 실행용)

매 평일 오후 4시대(KST)에 예약 작업으로 Claude가 이 문서를 그대로 따라 리포트를 만들고 `main`에 push합니다.
사람이 수동으로 돌릴 때도 같은 절차를 씁니다.

## 0. 기본 원칙

- **정보 마감은 실행을 시작한 시각(KST).** `cutoff_kst`에 그 시각을 적고, 그 이후에 나온 기사·공시·지표는 넣지 않습니다.
- **숫자는 찾은 출처에 있는 그대로.** 계산한 값(예: bp 변화)은 원값이 출처에 있을 때만 씁니다. 확인하지 못한 값은 지어내지 말고 항목을 빼거나 "원문 확인 필요"로 적습니다.
- 출처끼리 값이 다르면 공식·1차 출처(거래소, 재무부, 서울외환시장 종가, DART)를 우선하고 `source` 문구에 기준을 적습니다.
- 디자인은 템플릿(`templates/hs_template.pptx`)이 정합니다. 기본 테마 색은 **남색(#002060)**, 폰트는 **Pretendard**입니다. 색·폰트를 데이터나 코드에서 따로 지정하지 않습니다.
- 휴장일(한국 거래소 휴장)에는 리포트를 만들지 않고 종료합니다.

## 1. 수집 (웹 검색·웹 페이지 읽기)

| 항목 | 찾을 것 | 우선 출처 |
|---|---|---|
| 전날 미국장 | S&P500·나스닥·다우·필라델피아 반도체 종가·등락률, 주도 종목 | AP "How major US stock indexes fared", Reuters, Investing.com |
| 금리·달러·원자재 | 美 10년물(재무부 par yield), 달러인덱스, WTI·브렌트, 금 | 美 재무부, Kitco, 은행 환율 리포트 |
| 국내 증시 | 코스피·코스닥 종가·등락률, 장중 고점, 업종 등락 | 한국거래소 인용 마감 시황 기사 |
| 수급 | 코스피·코스닥 개인·외국인·기관 순매수(억원, KRX 기준) | 마감 시황 기사 |
| 원/달러 | 서울외환시장 15:30 주간 종가 | 연합·뉴스1 환율 마감 기사 |
| 뉴스 | 당일 시장에 영향을 준 기사 4~7건 | 국내 경제지, Reuters |
| DART | `https://dart.fss.or.kr/dsac001/mainAll.do?selectDate=YYYY.MM.DD` 목록(여러 페이지, `&currentPage=N`)에서 공급계약·주요사항·자사주·유상증자·합병·조회공시 등 3~10건 | DART 목록 + 공시 원문을 인용한 기사로 금액 확인 (DART 본문 뷰어는 직접 읽을 수 없음) |
| 일정 | 향후 1~2주 美·韓 주요 발표(KST) | BLS·연준·통계청 일정, 정리 기사 |

## 2. 데이터 작성

`data/YYYY-MM-DD.json`을 만듭니다. 형식은 `data/2026-12-01.json`과 똑같이 맞춥니다.
`**강조**` 표기는 본문에서 굵게+밑줄로 표시됩니다. 한 문단에 1개 이하로 씁니다.

## 3. 생성·검사

```bash
pip install -r requirements.txt
python -m hsreport.build data/YYYY-MM-DD.json
```

- 데이터 검사(`hsreport/schema.py`)에 걸리면 파일을 만들지 않고 이유를 출력합니다. 지적된 항목을 줄이거나 채운 뒤 다시 실행합니다.
- 결과: `reports/YYYY/MM/YYYY-MM-DD_HS_Daily.html`(기본 결과물), 같은 이름의 `.pptx`, `.md`(GitHub에서 바로 읽는 요약 + 원문 링크).
- HTML은 headless Chrome 등으로 열어 각 `.page` 안의 내용이 하단 `HS Report` 구분선 위에서 끝나는지 확인합니다. 넘치면 데이터 문구를 줄여 다시 생성합니다.

## 4. 목록·미리보기 갱신과 push

```bash
python -m hsreport.index          # README '최근 리포트', index.html, latest.html 갱신
python -m hsreport.preview        # 최신호 표지·요약을 캡처해 docs/preview.png 갱신 (README·프로필 미리보기)
git add data reports README.md index.html latest.html docs/preview.png
git commit -m "Daily report YYYY-MM-DD"
git push origin main
```

`hsreport.preview`는 Playwright로 HTML을 열어 캡처합니다. Chrome이 없으면 `python -m playwright install chromium`을 먼저 실행합니다. Pretendard가 없으면 npm으로 자동 설치하고, 그래도 폰트가 적용되지 않으면 기존 이미지를 그대로 두고 오류로 끝납니다. 이때는 리포트만 push하고 미리보기 실패를 알립니다.
