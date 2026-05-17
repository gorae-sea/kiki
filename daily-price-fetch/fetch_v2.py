"""Price Tracker on-demand fetcher (v2).

대상 월의 xlsx 를 열고, 빠진 영업일 종가만 yfinance/Stooq 로 채운다.
이미 채워진 셀, 미래 날짜, 휴장일은 건드리지 않는다.
"""

from __future__ import annotations

import csv
import datetime
import logging
import re
import shutil
import sys
import time
from io import StringIO
from pathlib import Path

BASE = Path(r"C:\Users\USER\claude")
MONTH_RE = re.compile(r"^\d{4}-(0[1-9]|1[0-2])$")
TICKER_LABELS = {"ticker", "티커", "종목코드", "code", "심볼", "symbol"}
SUFFIX_MAP = {".KS": ".kr", ".KQ": ".kr", ".T": ".jp", ".TW": ".tw", ".HK": ".hk"}
NUM_FMT = "#,##0.00"


# ───────────────────────── env ─────────────────────────
def check_env() -> None:
    missing: list[str] = []
    for mod in ("yfinance", "requests", "openpyxl"):
        try:
            __import__(mod)
        except ImportError:
            missing.append(mod)
    if missing:
        print(f"[ERROR] 의존성 미설치: {', '.join(missing)}")
        print(f"        해결: pip install {' '.join(missing)}")
        sys.exit(1)
    logging.getLogger("yfinance").setLevel(logging.CRITICAL)
    print(f"[환경] Python {sys.version.split()[0]} / yfinance / requests / openpyxl OK")


# ───────────────────────── input ───────────────────────
def prompt_month() -> str:
    for _ in range(3):
        s = input("대상 월을 YYYY-MM 형식으로 입력해주세요 (예: 2026-05): ").strip()
        if MONTH_RE.match(s):
            return s
        print(f"  → 형식 오류: '{s}'")
    print("[ERROR] 3회 잘못된 입력. 종료.")
    sys.exit(1)


# ───────────────────────── file ────────────────────────
def find_xlsx(yyyymm: str) -> Path:
    folder = BASE / f"price-tracker-{yyyymm}"
    xlsx = folder / f"Price Tracker {yyyymm}.xlsx"
    if not xlsx.exists():
        print(f"[ERROR] 파일 없음: {xlsx}")
        print(f"        폴더 존재? {folder.exists()}")
        if folder.exists():
            print(f"        폴더 내용: {[p.name for p in folder.iterdir()]}")
        sys.exit(1)
    return xlsx


# ───────────────────────── sheet ───────────────────────
def detect_sheet(wb) -> str:
    if len(wb.sheetnames) == 1:
        return wb.sheetnames[0]
    candidates = []
    for name in wb.sheetnames:
        first = wb[name].cell(row=1, column=1).value
        if first and str(first).strip().lower() in TICKER_LABELS:
            candidates.append(name)
    if len(candidates) == 1:
        return candidates[0]
    print("[시트] 자동 인식 실패. 시트 목록:")
    for i, n in enumerate(wb.sheetnames, 1):
        print(f"  {i}. {n}")
    while True:
        s = input("번호 선택: ").strip()
        try:
            idx = int(s) - 1
            if 0 <= idx < len(wb.sheetnames):
                return wb.sheetnames[idx]
        except ValueError:
            pass
        print("  → 잘못된 번호.")


# ───────────────────────── analyze ─────────────────────
def _to_date(v):
    if isinstance(v, datetime.datetime):
        return v.date()
    if isinstance(v, datetime.date):
        return v
    try:
        return datetime.datetime.strptime(str(v), "%Y-%m-%d").date()
    except (ValueError, TypeError):
        return None


def analyze_cells(ws, today: datetime.date):
    """Return date_cols, rows, missing, filled_count, missing_count, future_count."""
    date_cols: dict[int, datetime.date] = {}
    col = 5
    while True:
        v = ws.cell(row=1, column=col).value
        if v is None or (isinstance(v, str) and not v.strip()):
            break
        d = _to_date(v)
        if d is None:
            break
        date_cols[col] = d
        col += 1

    if not date_cols:
        print("[ERROR] 날짜 컬럼을 찾지 못함 (E1 부터 datetime 헤더 필요).")
        sys.exit(1)

    rows: dict[int, str] = {}
    r = 2
    while True:
        t = ws.cell(row=r, column=1).value
        if t is None or str(t).strip() == "":
            break
        rows[r] = str(t).strip()
        r += 1

    missing: dict[str, list[tuple[int, int, datetime.date]]] = {}
    filled = miss_n = future_n = 0
    for row, ticker in rows.items():
        for c, d in date_cols.items():
            if d >= today:
                future_n += 1
                continue
            v = ws.cell(row=row, column=c).value
            if isinstance(v, bool):
                v = None
            if isinstance(v, (int, float)):
                filled += 1
            else:
                missing.setdefault(ticker, []).append((row, c, d))
                miss_n += 1
    return date_cols, rows, missing, filled, miss_n, future_n


# ───────────────────────── fetch ───────────────────────
def _isnan(x) -> bool:
    try:
        return x != x
    except Exception:
        return False


def fetch_yfinance(ticker: str, dates: list[datetime.date]) -> dict[datetime.date, float]:
    if not dates:
        return {}
    import yfinance as yf

    start = min(dates)
    end = max(dates) + datetime.timedelta(days=1)
    try:
        df = yf.Ticker(ticker).history(start=start, end=end, auto_adjust=False)
    except Exception as e:
        print(f"    yf exception: {e}")
        return {}
    if df is None or df.empty:
        return {}
    out: dict[datetime.date, float] = {}
    for ts, row in df.iterrows():
        d = ts.date() if hasattr(ts, "date") else ts
        v = row.get("Close")
        if v is None or _isnan(v):
            continue
        out[d] = float(v)
    return out


def yahoo_to_stooq(y: str) -> str:
    y = y.strip()
    for k, v in SUFFIX_MAP.items():
        if y.endswith(k):
            return y[: -len(k)].lower() + v
    return y.lower() + ".us"


def fetch_stooq(ticker: str, dates: list[datetime.date]) -> dict[datetime.date, float]:
    if not dates:
        return {}
    import requests

    sym = yahoo_to_stooq(ticker)
    url = f"https://stooq.com/q/d/l/?s={sym}&i=d"
    try:
        r = requests.get(url, timeout=20)
    except Exception as e:
        print(f"    stooq exception: {e}")
        return {}
    if r.status_code != 200 or "Date" not in r.text:
        return {}
    wanted = set(dates)
    out: dict[datetime.date, float] = {}
    for row in csv.DictReader(StringIO(r.text)):
        try:
            d = datetime.datetime.strptime(row["Date"], "%Y-%m-%d").date()
        except (ValueError, KeyError):
            continue
        if d not in wanted:
            continue
        try:
            out[d] = float(row["Close"])
        except (KeyError, ValueError):
            pass
    return out


# ───────────────────────── write ───────────────────────
def write_cells(ws, plan: list[tuple[int, int, float]]) -> int:
    for row, col, val in plan:
        c = ws.cell(row=row, column=col)
        c.value = val
        c.number_format = NUM_FMT
    return len(plan)


# ───────────────────────── main ────────────────────────
def main() -> int:
    check_env()
    today = datetime.date.today()

    yyyymm = prompt_month()
    print(f"[입력] 대상 월: {yyyymm}")

    xlsx = find_xlsx(yyyymm)
    print(f"[파일] {xlsx}")

    from openpyxl import load_workbook

    wb = load_workbook(xlsx)
    sheet = detect_sheet(wb)
    ws = wb[sheet]

    date_cols, rows, missing, filled, miss_n, future_n = analyze_cells(ws, today)
    print(f'[시트] "{sheet}" ({len(rows)} ticker, {len(date_cols)} 일)')

    ts = datetime.datetime.now().strftime("%Y%m%d_%H%M%S")
    backup = xlsx.with_name(f"{xlsx.name}_pre_fetch_{ts}.xlsx")
    shutil.copy2(xlsx, backup)
    print(f"[백업] {backup.name}")

    print(f"[분석] 빈 셀 {miss_n} / 채워진 셀 {filled} / 미래(skip) {future_n}")

    if not missing:
        print("[완료] 빠진 셀 없음.")
        wb.close()
        return 0

    plan: list[tuple[int, int, float]] = []
    yf_ok = stooq_ok = fail = 0
    tickers = list(missing.keys())
    n = len(tickers)
    failed_tickers: list[str] = []

    for i, ticker in enumerate(tickers, 1):
        cells = missing[ticker]
        dates = sorted({d for _, _, d in cells})
        label = f"[fetch] ticker {i}/{n}: {ticker:<12s}"

        prices = fetch_yfinance(ticker, dates)
        source = "yf"
        if not prices:
            prices = fetch_stooq(ticker, dates)
            source = "stooq" if prices else "fail"

        if source == "yf":
            yf_ok += 1
        elif source == "stooq":
            stooq_ok += 1
        else:
            fail += 1
            failed_tickers.append(ticker)
            print(f"{label} → fail (no data)")
            continue

        hits = 0
        for row, col, d in cells:
            if d in prices:
                plan.append((row, col, prices[d]))
                hits += 1
        print(f"{label} → {source} success ({hits} 일)")
        time.sleep(0.3)

    written = write_cells(ws, plan)
    wb.save(xlsx)
    wb.close()

    print(f"[요약] yf={yf_ok} / stooq={stooq_ok} / fail={fail}")
    if failed_tickers:
        print(f"[실패] {', '.join(failed_tickers)}")
    print(f"[완료] 박은 셀 {written} / 실패 ticker {fail} / 종료 코드 0")
    return 0


if __name__ == "__main__":
    code = 0
    try:
        code = main()
    except KeyboardInterrupt:
        print("\n[중단] 사용자 취소.")
        code = 130
    except SystemExit as e:
        code = e.code if isinstance(e.code, int) else 1
    except Exception as e:
        import traceback

        traceback.print_exc()
        print(f"\n[ERROR] {type(e).__name__}: {e}")
        code = 1
    try:
        input("\nEnter 키를 누르면 종료...")
    except EOFError:
        pass
    sys.exit(code)
