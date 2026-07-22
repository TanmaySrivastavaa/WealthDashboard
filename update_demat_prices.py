import json
import os
import time
from http.cookiejar import CookieJar
from urllib.error import HTTPError
from urllib.parse import urlencode
from urllib.request import HTTPCookieProcessor, Request, build_opener

from openpyxl import load_workbook

from config import DEMAT_FILE

SYMBOL_BY_ISIN = {
    "INE017D01010": "ANGIND",
    "INE208A01029": "ASHOKLEY",
    "INE263A01024": "BEL",
    "INE092T01019": "IDFCFIRSTB",
    "INE758E01017": "JIOFIN",
    "INE121E01018": "JSWENERGY",
    "INE498L01015": "LTF",
    "INE002A01018": "RELIANCE",
    "INE171A01029": "FEDERALBNK",
}


HEADERS = {
    "User-Agent": "Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 "
    "(KHTML, like Gecko) Chrome/126.0 Safari/537.36",
    "Accept": "application/json,text/plain,*/*",
    "Accept-Language": "en-US,en;q=0.9",
    "Referer": "https://www.nseindia.com/",
}


def nse_session():
    opener = build_opener(HTTPCookieProcessor(CookieJar()))
    request = Request("https://www.nseindia.com/", headers={**HEADERS, "Accept": "text/html,*/*"})
    try:
        with opener.open(request, timeout=20) as response:
            response.read()
        return opener
    except Exception:
        return None


def fetch_last_price(opener, symbol):
    url = f"https://www.nseindia.com/api/quote-equity?{urlencode({'symbol': symbol})}"
    request = Request(url, headers=HEADERS)
    with opener.open(request, timeout=20) as response:
        payload = json.loads(response.read().decode("utf-8"))
    return float(payload["priceInfo"]["lastPrice"])


def fetch_yahoo_nse_price(symbol):
    url = f"https://query1.finance.yahoo.com/v8/finance/chart/{symbol}.NS"
    request = Request(url, headers={"User-Agent": HEADERS["User-Agent"]})
    with build_opener().open(request, timeout=20) as response:
        payload = json.loads(response.read().decode("utf-8"))
    result = payload["chart"]["result"][0]
    price = result["meta"].get("regularMarketPrice") or result["meta"].get("previousClose")
    if price is None:
        raise ValueError("No market price in fallback response")
    return float(price)


def main():
    demat_wb = load_workbook(DEMAT_FILE)
    demat_ws = demat_wb.active
    session = nse_session()
    total_market_value = 0.0
    updates = []
    failures = []

    for row in range(4, demat_ws.max_row + 1):
        isin = str(demat_ws.cell(row, 2).value or "").strip()
        scrip_name = str(demat_ws.cell(row, 3).value or "").strip()
        quantity = float(demat_ws.cell(row, 5).value or 0)
        if not isin or not scrip_name or not quantity:
            continue

        symbol = SYMBOL_BY_ISIN.get(isin)
        if not symbol:
            failures.append((scrip_name, "No NSE symbol mapping"))
            continue

        try:
            try:
                if session is None:
                    raise RuntimeError("NSE blocked session initialization")
                price = fetch_last_price(session, symbol)
                source = "NSE"
            except Exception:
                price = fetch_yahoo_nse_price(symbol)
                source = "Yahoo NSE"
        except Exception as exc:
            failures.append((scrip_name, f"{symbol}: {exc}"))
            continue

        market_value = quantity * price
        demat_ws.cell(row, 6).value = price
        demat_ws.cell(row, 7).value = market_value
        total_market_value += market_value
        updates.append((scrip_name, symbol, quantity, price, market_value, source))
        time.sleep(0.4)

    for row in range(4, demat_ws.max_row + 1):
        demat_ws.cell(row, 6).number_format = "#,##0.00"
        demat_ws.cell(row, 7).number_format = "#,##0.00"

    # Save to a temp file in the same directory, then atomically replace the
    # live file rather than overwriting it directly - see the matching note
    # in update_gold_price.py. Prevents a truncated/corrupted Demat Holding
    # List.xlsx if the write gets interrupted partway, which otherwise makes
    # the entire Equity investment row silently disappear from the Wealth
    # dashboard.
    tmp_path = DEMAT_FILE.with_suffix(".tmp.xlsx")
    demat_wb.save(tmp_path)
    os.replace(tmp_path, DEMAT_FILE)

    # Note: this no longer writes a total to the Wealth Dashboard Data
    # workbook. app.py now computes the Equity investment row directly from
    # this file's price/market value columns each time it runs, so the
    # demat total below only needs to live here.

    print(f"Updated rows: {len(updates)}")
    for item in updates:
        print(f"{item[0]} | {item[1]} | qty={item[2]} | price={item[3]} | value={item[4]} | source={item[5]}")
    print(f"Total market value written to {DEMAT_FILE.name}: {total_market_value}")
    if failures:
        print("Failures:")
        for name, reason in failures:
            print(f"{name} | {reason}")


if __name__ == "__main__":
    main()
