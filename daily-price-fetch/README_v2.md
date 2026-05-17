# fetch_v2 — Price Tracker on-demand fetcher

## 사용법
1. `run_v2.bat` 더블 클릭 → 콘솔 열림
2. 프롬프트에 대상 월 입력 (예: `2026-05`)
3. 스크립트가 `C:\Users\USER\claude\price-tracker-{YYYY-MM}\Price Tracker {YYYY-MM}.xlsx` 를 열어 빠진 영업일 종가만 채움. 이미 값 있는 셀·미래·휴장일은 건드리지 않음. 작업 전 같은 폴더에 `*_pre_fetch_*.xlsx` 백업 자동 생성.

## 의존성
Python 3.10+ / `pip install yfinance requests openpyxl`

## 데이터 소스
yfinance 우선, 실패 시 Stooq (`.KS→.kr` / `.T→.jp` / `.TW→.tw` / `.HK→.hk` / 그 외 → `.us`) 자동 fallback.
