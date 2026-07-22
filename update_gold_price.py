"""
Fetch a live international gold/silver spot price and write it to
Mutual Fund Central/Live Gold Price.xlsx, which app.py reads to compute the Current Value of
the "Gold" row in the Person C Invstmt sheet (Weight x Price Per Gram x
Purity/24), the same way update_demat_prices.py feeds the Equity row and
update_mf_navs.py feeds the Mutual Fund rows.

Methodology: raw international spot price (XAU/USD, XAG/USD) converted to INR
per gram at the current USD/INR rate, then scaled up by GOLD_PREMIUM_PCT to
approximate India's domestic retail price (import duty + GST + dealer/
exchange margin over spot). Raw spot alone undershoots the real India price -
verified against Google's displayed Mumbai 24K price of Rs 14,818/gram
(Rs 1,48,180 for 10g) on 2026-07-12, which implied a ~17% premium over that
day's spot-equivalent (Rs 12,660.72/gram). GOLD_PREMIUM_PCT is calibrated to
that data point; since the local premium can drift over time, spot-check it
against Google's gold price search result occasionally and adjust if it
drifts noticeably.

Data sources (both free, no API key required):
- https://api.gold-api.com/price/XAU  and  .../XAG  -> USD per troy ounce
- https://open.er-api.com/v6/latest/USD             -> USD -> INR rate
"""

from datetime import datetime
import json
import os
from urllib.request import Request, urlopen

from openpyxl import Workbook

from config import MFC_DIR, MFC_LIVE_GOLD_PRICE_FILE

GOLD_PRICE_FILE = MFC_LIVE_GOLD_PRICE_FILE

GRAMS_PER_TROY_OUNCE = 31.1034768

# Approximates India's import duty + GST + dealer/exchange margin over raw
# international spot. Calibrated 2026-07-12 against Google's Mumbai 24K gold
# price (see module docstring). Applied to both gold and silver.
GOLD_PREMIUM_PCT = 0.17

HEADERS = {
    "User-Agent": "Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 "
    "(KHTML, like Gecko) Chrome/126.0 Safari/537.36",
    "Accept": "application/json,text/plain,*/*",
}


def _fetch_json(url):
    request = Request(url, headers=HEADERS)
    with urlopen(request, timeout=20) as response:
        return json.loads(response.read().decode("utf-8"))


def fetch_spot_usd_per_ounce(symbol):
    payload = _fetch_json(f"https://api.gold-api.com/price/{symbol}")
    return float(payload["price"])


def fetch_usd_inr_rate():
    payload = _fetch_json("https://open.er-api.com/v6/latest/USD")
    return float(payload["rates"]["INR"])


def main():
    xau_usd_per_oz = fetch_spot_usd_per_ounce("XAU")
    xag_usd_per_oz = fetch_spot_usd_per_ounce("XAG")
    usd_inr = fetch_usd_inr_rate()

    gold_spot_per_gram_inr = (xau_usd_per_oz * usd_inr) / GRAMS_PER_TROY_OUNCE
    silver_spot_per_gram_inr = (xag_usd_per_oz * usd_inr) / GRAMS_PER_TROY_OUNCE
    gold_per_gram_inr = gold_spot_per_gram_inr * (1 + GOLD_PREMIUM_PCT)
    silver_per_gram_inr = silver_spot_per_gram_inr * (1 + GOLD_PREMIUM_PCT)

    fetched_at = datetime.now().strftime("%Y-%m-%d %H:%M:%S")

    MFC_DIR.mkdir(parents=True, exist_ok=True)

    wb = Workbook()
    ws = wb.active
    ws.title = "Live Gold Price"
    ws.append(["Metal", "Purity Basis", "Price Per Gram (INR)", "Spot Per Gram (INR)", "Premium %",
               "USD/INR Rate", "Fetched At", "Source"])
    ws.append(["Gold", "24 Karat (999 fine)", round(gold_per_gram_inr, 2), round(gold_spot_per_gram_inr, 2),
               GOLD_PREMIUM_PCT, round(usd_inr, 4), fetched_at,
               "api.gold-api.com (XAU) + open.er-api.com"])
    ws.append(["Silver", "999 Fine", round(silver_per_gram_inr, 2), round(silver_spot_per_gram_inr, 2),
               GOLD_PREMIUM_PCT, round(usd_inr, 4), fetched_at,
               "api.gold-api.com (XAG) + open.er-api.com"])
    for row in ws.iter_rows(min_row=2, max_row=3, min_col=3, max_col=4):
        for cell in row:
            cell.number_format = "#,##0.00"
    for row in ws.iter_rows(min_row=2, max_row=3, min_col=5, max_col=5):
        for cell in row:
            cell.number_format = "0.0%"

    # Save to a temp file in the same directory, then atomically replace the
    # live file rather than overwriting it directly. wb.save() writing
    # straight to GOLD_PRICE_FILE left a truncated/corrupted .xlsx behind
    # whenever the write got interrupted partway (antivirus scan, cloud
    # sync grabbing the file mid-write, a killed process, etc.) - app.py
    # would then silently fall back to a stale/zero Gold value with no
    # obvious cause. os.replace() on the same volume is atomic, so a reader
    # only ever sees the complete old file or the complete new one.
    tmp_path = GOLD_PRICE_FILE.with_suffix(".tmp.xlsx")
    wb.save(tmp_path)
    os.replace(tmp_path, GOLD_PRICE_FILE)

    print(f"Gold spot: {xau_usd_per_oz} USD/oz | Silver spot: {xag_usd_per_oz} USD/oz | USD/INR: {usd_inr}")
    print(f"Gold spot per gram (24K): Rs {gold_spot_per_gram_inr:,.2f} -> with {GOLD_PREMIUM_PCT:.0%} premium: "
          f"Rs {gold_per_gram_inr:,.2f}")
    print(f"Silver spot per gram (999 fine): Rs {silver_spot_per_gram_inr:,.2f} -> with {GOLD_PREMIUM_PCT:.0%} "
          f"premium: Rs {silver_per_gram_inr:,.2f}")
    print(f"Written to {GOLD_PRICE_FILE}")


if __name__ == "__main__":
    main()
