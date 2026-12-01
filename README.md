# HS Report Daily

국내외 경제 일정·뉴스·시장 지표·DART 공시를 모아 매 평일 장 마감 후 오후 4시대(KST)에 만드는 일간 시장 리포트입니다.
Claude가 예약 작업으로 자료를 조사해 데이터를 만들고, 이 저장소의 생성기가 HS Report 양식(A4 세로, 남색 테마, Pretendard)의 PPTX 7쪽으로 렌더링합니다.

## 최근 리포트

<!-- reports:start -->

| 날짜 | 파일 | 한 줄 요약 |
|---|---|---|
| 2026-12-01 | [요약](reports/2026/12/2026-12-01_HS_Daily.md) · [PPTX](reports/2026/12/2026-12-01_HS_Daily.pptx) | 12월 첫 거래일 코스피는 11월 반도체 수출이 629.8억달러로 사상 최대를 기록하고 간밤 美 AI·반도체주가 반등하자 4거래일 연속 올라 5,284.58로 … |

<!-- reports:end -->

## 구성 (7쪽)

1. 표지: 한 줄 요약, 3대 메시지, 전달 경로, 자산별 등락
2. 오늘의 요약: 핵심 지표 6개, 3대 메시지, 키워드 표
3. 해외 시장: 美 지수 차트, 금리·환율·원자재 표, 주요 종목
4. 국내 시장·수급: 지수 마감, 투자자별 순매수 차트, 등락 종목
5. 주요 뉴스: 뉴스 표와 시장 함의
6. DART 공시: 주요 공시 표와 해석
7. 일정·전망: 타임라인, 경제 일정 표, 체크포인트, Bottom Line

## 구조

```
data/YYYY-MM-DD.json          그날의 조사 결과 (리포트의 원본)
hsreport/build.py             JSON → PPTX + Markdown 요약
hsreport/components.py        HS Report 디자인 요소 (모든 색은 테마 accent1=남색 참조)
hsreport/schema.py            항목 수·글자 수 검사 (레이아웃 넘침 방지)
hsreport/index.py             README '최근 리포트' 갱신
templates/hs_template.pptx    테마·레이아웃 (남색 #002060, Pretendard)
reports/YYYY/MM/              생성된 PPTX와 Markdown 요약
RUNBOOK.md                    매일 실행 절차와 데이터 원칙
```

## 직접 실행

```bash
pip install -r requirements.txt
python -m hsreport.build data/2026-12-01.json
python -m hsreport.index
```

리포트는 공개 보도와 공시를 정리한 참고 자료이며 투자 권유가 아닙니다. 수치는 각 출처 기준이고, 출처 링크는 날짜별 Markdown 요약에 있습니다.
