"""
Build a self-contained browser dashboard from Wealth Dashboard Data.xlsx.

Run:
    python app.py
    python app.py --open
"""

import argparse
import datetime
import json
import re
import warnings
import webbrowser
from urllib.parse import quote

import pandas as pd

# Excel source files that lack a default style trigger a harmless but noisy
# UserWarning from openpyxl on every sheet read via pandas.read_excel.
# Suppressed narrowly (by message) so other, more meaningful warnings still
# surface normally.
warnings.filterwarnings(
    "ignore",
    message="Workbook contains no default style, apply openpyxl's default",
    category=UserWarning,
)

from config import (
    APP_TITLE,
    ARCHITECTURE_OUTPUT_FILE,
    BASE_DIR,
    BANK_OUTPUT_FILE,
    BANK_STATEMENTS_DIR,
    CAS_DIR,
    CHART_COLOURS,
    CREDIT_CARD_STATEMENTS_DIR,
    DEMAT_DIR,
    DEMAT_FILE,
    EXCEL_FILE,
    INCOME_TAX_DIR,
    JEWELLERY_DETAILS_SHEET,
    MFC_DIR,
    ULIP_DIR,
    ULIP_OUTPUT_FILE,
    ULIP_PREMIUM_FILE,
    MFC_LIVE_GOLD_PRICE_FILE,
    MFC_NAV_HISTORY_FILE,
    MFC_OUTPUT_FILE,
    HOME_OUTPUT_FILE,
    INSURANCE_OUTPUT_FILE,
    INSURANCE_POLICIES_DIR,
    INSURANCE_SURRENDER_VALUE_SHEET,
    NETWORTH_HISTORY_FILE,
    OUTPUT_FILE,
    TAX_CALC_TEMPLATE_FILE,
    TAX_OUTPUT_FILE,
)
from utils.calculations import WealthCalculator
from utils.loader import WealthLoader
from classify import (
    classify_transaction,
    classify_bank_transaction,
    classify_credit_card_transaction,
)
# Only the ISIN->NSE-symbol map is needed here (for the data validation
# report's "unmapped ISIN" check) - importing it doesn't run any of that
# script's network calls, which only happen inside its main().
from update_demat_prices import SYMBOL_BY_ISIN


# Standard convention for cumulative (non-payout) Indian bank FDs - interest
# is compounded quarterly and added to principal, paid out only at maturity.
# If you have an FD with a different compounding frequency, this is the one
# assumption in the FD accrual computation (build_payload) worth checking.
FD_COMPOUNDING_PERIODS_PER_YEAR = 4

# Government-declared PPF rate (Ministry of Finance, revised quarterly -
# announcements at https://www.nsiindia.gov.in or any major financial news
# site each quarter). Held at 7.1% continuously since April 2020, still
# 7.1% as of the Jul-Sep 2026 quarter - spot-check occasionally and update
# here if it changes, same maintenance pattern as GOLD_PREMIUM_PCT in
# update_gold_price.py.
PPF_RATE = 0.071

MFC_BENCHMARK_FILE = MFC_DIR / "Mutual Fund Benchmarking Index.xlsx"
MFC_SCHEME_MAP_FILE = MFC_DIR / "Scheme Code Map.xlsx"
MFC_LIVE_NAV_FILE = MFC_DIR / "Live NAV Data.xlsx"


# --- Parse cache -------------------------------------------------------
# Historical statement files (ULIP PDFs, credit card exports, bank
# statements, CAS/tax workbooks) are only ever added to - never edited once
# downloaded - so re-parsing every one of them on every dashboard build is
# wasted work that only grows over time. Each source below is cached to a
# small JSON file keyed by (file size, mtime): a file whose size+mtime match
# what's on record is served straight from the cache; only new or changed
# files go through the real PDF/Excel parser. Delete a file under
# PARSE_CACHE_DIR (or the whole folder) to force a full re-parse, e.g. after
# changing a parser's logic.
PARSE_CACHE_DIR = BASE_DIR / ".parse_cache"
PARSE_CACHE_VERSION = 1
ULIP_PDF_CACHE_FILE = PARSE_CACHE_DIR / "ulip_pdf_pages.json"
ICICI_CARD_PDF_CACHE_FILE = PARSE_CACHE_DIR / "icici_card_pdf.json"
ICICI_CARD_CSV_CACHE_FILE = PARSE_CACHE_DIR / "icici_card_csv.json"
KOTAK_CARD_CACHE_FILE = PARSE_CACHE_DIR / "kotak_card.json"
BANK_STATEMENT_CACHE_FILE = PARSE_CACHE_DIR / "bank_statements.json"
CAMS_PDF_CACHE_FILE = PARSE_CACHE_DIR / "cams_pdf.json"

# Password protecting the CAMS PDF Consolidated Account Statements (one-time
# historical backfill, 01-Jan-2020 to 31-Dec-2022, dropped in MFC/CAS/). Same
# pattern as ICICI_PDF_PASSWORD below.
CAMS_PDF_PASSWORD = "123456"


def _cache_key(file_path):
    stat = file_path.stat()
    return f"{stat.st_size}:{int(stat.st_mtime)}"


def _load_parse_cache(cache_file):
    if not cache_file.exists():
        return {}
    try:
        with open(cache_file, "r", encoding="utf-8") as fh:
            payload = json.load(fh)
    except Exception:
        return {}
    if payload.get("version") != PARSE_CACHE_VERSION:
        return {}
    return payload.get("files", {})


def _save_parse_cache(cache_file, entries):
    try:
        PARSE_CACHE_DIR.mkdir(parents=True, exist_ok=True)
        with open(cache_file, "w", encoding="utf-8") as fh:
            json.dump({"version": PARSE_CACHE_VERSION, "files": entries}, fh)
    except Exception as exc:
        print(f"[cache] Could not write {cache_file.name}: {exc}")


def cached_parse(entries, file_path, parse_fn):
    """Return parse_fn(file_path)'s JSON-serializable result, reusing
    `entries` (a cache file's contents, loaded via _load_parse_cache() and
    mutated in place) whenever file_path's size+mtime match what's on
    record. parse_fn may raise - callers that need per-file error handling
    (e.g. printing a warning and skipping) should catch around this call,
    same as they would around the raw parse call.

    The caller loads `entries` once before its file loop and persists it
    once via _save_parse_cache() after, so this stays a single read/write
    per dashboard build per source, not per file.
    """
    key = _cache_key(file_path)
    name = file_path.name
    cached = entries.get(name)
    if cached and cached.get("key") == key:
        return cached["data"]
    data = parse_fn(file_path)
    entries[name] = {"key": key, "data": data}
    return data


def _read_pdf_pages(file_path, password=None):
    """The expensive step shared by every PDF-based reader: open the file
    and extract each page's text. Cached at this level (rather than caching
    each reader's fully-parsed result) so sources that make more than one
    parsing pass over the same PDFs (the ULIP statements) still only pay the
    real pdfplumber cost once per file, no matter how many passes read from
    the cache."""
    import pdfplumber
    with pdfplumber.open(file_path, password=password) as pdf:
        return [page.extract_text() or "" for page in pdf.pages]


# CAMS/KFintech Consolidated Account Statement (CAS) PDF - one-time historical
# backfill (01-Jan-2020 to 31-Dec-2022) supplementing the rolling MF Central
# Excel export used for everything from 2023 onward. Feeds Transaction
# Details only - never Portfolio Details/current holdings, since a CAS PDF's
# "Portfolio Details"-equivalent summary reflects current-day holdings
# regardless of the requested date range and would double-count value
# alongside the Excel file.
_CAMS_TXN_RE = re.compile(
    r"^(\d{2}-[A-Za-z]{3}-\d{4})\s+(.+?)\s+"
    r"(\(?-?[\d,]+\.\d{2}\)?)\s+"
    r"(\(?-?[\d,]+\.\d{3}\)?)\s+"
    r"([\d,]+\.\d{2,4})\s+"
    r"([\d,]+\.\d{3})\s*$"
)
_CAMS_FOLIO_RE = re.compile(r"^Folio No[:.]?\s*(\S+)")
_CAMS_SCHEME_CODE_PREFIX_RE = re.compile(r"^[A-Z0-9]{2,10}-")
# CAMS PDF scheme headers append a demat-status annotation - "(Non-Demat)"
# or "(Non Demat)" - that never appears in the Excel CAS's Scheme Name, nor
# in Scheme Code Map.xlsx. Left unstripped, every fund's 2020-2022 PDF
# backfill transactions get treated as a different, unrecognized fund from
# its 2023-onward Excel transactions and current holding - silently
# excluded from the Portfolio Value Over Time reconstruction (no AMFI code
# match) and from XIRR-since-inception's opening-position calculation
# (units_now/opening-value lookups keyed by the clean name never find it).
_CAMS_DEMAT_SUFFIX_RE = re.compile(r"\s*\(Non[- ]?Demat\)\s*$", re.IGNORECASE)


def _parse_cams_num(text):
    text = text.strip()
    negative = text.startswith("(") and text.endswith(")")
    text = text.strip("()").replace(",", "")
    value = float(text)
    return -value if negative else value


def _parse_cams_pdf_lines(lines):
    """Walk a CAMS CAS PDF's page-text lines and return a list of plain-dict
    transactions: Scheme Name, Date (dd-Mon-YYYY string), Transaction
    Description, Amount, Units, NAV. Folio/scheme header lines set the
    current scheme context; only lines between "Opening Unit Balance" and
    "Closing Unit Balance" are scanned for transactions, and only lines
    matching the full dated-transaction shape are kept - annotation lines
    like "*** STT Paid ***" or "***STP Registered***" are naturally excluded
    since they don't match _CAMS_TXN_RE.

    Scheme header lines usually fit on one line ("<code>-<name> - ISIN:
    ..."), but occasionally wrap across two physical lines with a
    "Registrar : CAMS" footer stamp injected mid-wrap (seen in Person B's PDF,
    where the header broke as "...Bluechip Equity Registrar : CAMS" /
    "Fund) (Non-Demat) - ISIN: ..."). Left unhandled, only the fragment
    after the break was picked up as the scheme name ("Fund)"), which never
    matches any real fund - silently dropping that fund's entire pre-2023
    backfill. Header lines are now buffered from the scheme-code-prefixed
    line onward until " - ISIN:" appears, joining the pieces back into one
    name; filler lines before the header starts (e.g. the account holder's
    printed name) are skipped."""
    rows = []
    current_scheme = None
    in_txn_block = False
    scheme_buffer = None
    for line in lines:
        stripped = line.strip()
        if _CAMS_FOLIO_RE.match(stripped):
            in_txn_block = False
            current_scheme = None
            scheme_buffer = None
            continue
        if current_scheme is None and not in_txn_block:
            cleaned = stripped.replace("Registrar : CAMS", " ")
            if scheme_buffer is None:
                if _CAMS_SCHEME_CODE_PREFIX_RE.match(stripped) or " - ISIN:" in cleaned:
                    scheme_buffer = []
                else:
                    continue
            if " - ISIN:" in cleaned:
                scheme_buffer.append(cleaned.split(" - ISIN:")[0])
                scheme_name = re.sub(r"\s+", " ", " ".join(scheme_buffer)).strip()
                scheme_name = _CAMS_SCHEME_CODE_PREFIX_RE.sub("", scheme_name)
                scheme_name = _CAMS_DEMAT_SUFFIX_RE.sub("", scheme_name).strip()
                current_scheme = scheme_name
                scheme_buffer = None
                continue
            scheme_buffer.append(cleaned)
            continue
        if stripped.startswith("Opening Unit Balance"):
            in_txn_block = True
            continue
        if stripped.startswith("Closing Unit Balance"):
            in_txn_block = False
            continue
        if not in_txn_block or current_scheme is None:
            continue
        match = _CAMS_TXN_RE.match(stripped)
        if not match:
            continue
        date_str, description, amount, units, price, _balance = match.groups()
        rows.append({
            "Scheme Name": current_scheme,
            "Date": date_str,
            "Transaction Description": description.strip(" -"),
            "Amount": _parse_cams_num(amount),
            "Units": _parse_cams_num(units),
            "NAV": _parse_cams_num(price),
        })
    return rows


def read_cams_pdf_transactions(file_path, password=CAMS_PDF_PASSWORD, pdf_cache=None):
    """Parse one CAMS CAS PDF into a list of transaction dicts (see
    _parse_cams_pdf_lines). Page-text extraction is cached the same way as
    the ULIP statements since this is a fixed, never-refreshed historical
    file - reused across builds at zero pdfplumber cost after the first."""
    if pdf_cache is not None:
        pages = cached_parse(pdf_cache, file_path, lambda path: _read_pdf_pages(path, password=password))
    else:
        pages = _read_pdf_pages(file_path, password=password)
    lines = []
    for page_text in pages:
        lines.extend(page_text.splitlines())
    return _parse_cams_pdf_lines(lines)


def frame_to_records(frame):
    clean = frame.copy()

    for column in clean.columns:
        if pd.api.types.is_datetime64_any_dtype(clean[column]):
            clean[column] = clean[column].dt.strftime("%Y-%m-%d")

    clean = clean.replace({pd.NaT: None})
    clean = clean.where(pd.notna(clean), None)
    return clean.to_dict(orient="records")


POLISH_PRELUDE_JS = r"""
// Runs before the dashboard script: wraps Intl money formatters so the
// Lakh/Crore display toggle (bottom-right) applies everywhere.
window.__wdMoney = function (base) {
  return { format: function (value) {
    if (localStorage.getItem("wd-numfmt") !== "lakhcr") return base.format(value);
    var n = Number(value) || 0;
    var a = Math.abs(n);
    var s = n < 0 ? "-" : "";
    if (a >= 1e7) return s + "\u20B9" + (a / 1e7).toFixed(2) + " Cr";
    if (a >= 1e5) return s + "\u20B9" + (a / 1e5).toFixed(2) + " L";
    return base.format(n);
  } };
};
"""

# Shared app icon: a rupee-badge (blue circle + white "Rs" glyph), reused as
# both the browser-tab favicon and the inline icon next to each dashboard's
# <h1> title. Defined once here and injected in apply_polish() so every
# dashboard (Home, Wealth, MFC, ULIP, Insurance, Tax, Spend Analytics) stays
# in sync automatically on the next `python app.py` run.
APP_ICON_SVG_INNER = (
    '<circle cx="16" cy="16" r="15" fill="#246BFE"/>'
    '<text x="16" y="21.5" text-anchor="middle" font-family="Arial, Helvetica, sans-serif" '
    'font-size="15" font-weight="700" fill="#ffffff">₹</text>'
)
# Inline version, sized in em units off the surrounding heading's font-size
# via the .app-icon CSS class below, so it scales naturally with each page's
# <h1>.
APP_ICON_SVG = (
    '<svg class="app-icon" viewBox="0 0 32 32" xmlns="http://www.w3.org/2000/svg" '
    'role="img" aria-hidden="true">' + APP_ICON_SVG_INNER + "</svg>"
)
# Favicon version: same shape, encoded as a data: URI so no separate .ico/.png
# asset file has to ship alongside the dashboards.
_FAVICON_SVG = '<svg xmlns="http://www.w3.org/2000/svg" viewBox="0 0 32 32">' + APP_ICON_SVG_INNER + "</svg>"
FAVICON_LINK_TAG = '<link rel="icon" type="image/svg+xml" href="data:image/svg+xml,' + quote(_FAVICON_SVG) + '">'

POLISH_CSS = r"""
    /* Shared app icon (see APP_ICON_SVG in app.py) shown inline before each
       dashboard's <h1> title. Sized off the heading's own font-size so it
       scales consistently across the different h1 sizes used per template. */
    .app-icon {
      display: inline-block;
      width: 1.15em;
      height: 1.15em;
      min-height: 0;
      vertical-align: -0.2em;
      margin-right: 0.35em;
      flex-shrink: 0;
    }
    /* --- Shared header: same blue-gradient hero look as the Home
       dashboard on every other dashboard (overrides each template's own
       older photo-background header, which sat earlier in this same
       <style> block and loses the cascade tie here by source order). */
    header:not(.hero) {
      position: relative;
      background: linear-gradient(120deg, #1d2c5e, #246bfe);
      border-bottom: none;
      border-radius: 12px;
      box-shadow: var(--shadow);
      max-width: min(1480px, calc(100vw - 32px));
      margin: 20px auto 0;
      padding: 20px 26px;
    }
    header:not(.hero) h1 { margin: 0 0 6px; font-size: 26px; }
    header:not(.hero) p { margin: 0; color: rgba(255, 255, 255, 0.85); font-size: 13px; }
    /* --- Shared polish: mobile layout, dark mode, privacy mode --- */
    .polish-toggles { position: fixed; right: 14px; bottom: 14px; z-index: 999; display: flex; gap: 8px; }
    .polish-toggles button { border: 1px solid var(--line); background: var(--panel); color: var(--ink); border-radius: 999px; padding: 8px 14px; font: inherit; font-size: 12px; font-weight: 700; cursor: pointer; box-shadow: var(--shadow); }
    [data-theme="dark"] { --bg: #0f1522; --panel: #1a2233; --ink: #e6ecf7; --muted: #93a1b8; --line: #2c3850; --shadow: 0 8px 24px rgba(0, 0, 0, 0.45); }
    [data-theme="dark"] body { background: var(--bg); color: var(--ink); }
    [data-theme="dark"] select, [data-theme="dark"] input { background: #131b2b; color: var(--ink); border-color: var(--line); }
    [data-theme="dark"] th { background: #131b2b !important; color: #93a1b8 !important; }
    [data-theme="dark"] tr:hover td, [data-theme="dark"] tbody tr:hover, [data-theme="dark"] tbody tr:hover td { background: #222e47 !important; }
    [data-theme="dark"] .total-row td { background: #222e47 !important; }
    [data-theme="dark"] #taxCalculationTable tr.row-blue td { background: #172c47 !important; }
    [data-theme="dark"] #taxCalculationTable tr.row-amber td { background: #3a2b10 !important; }
    [data-theme="dark"] #taxCalculationTable tr.row-green td { background: #123626 !important; }
    [data-theme="dark"] #taxCalculationTable tr.row-purple td { background: #2b2247 !important; }
    [data-theme="dark"] #taxCalculationTable tr.row-payable td { background: #401b1b !important; color: #ff9e93 !important; }
    /* Concentration-warning rows (demat single-stock, MFC fund/AMC) use a
       light amber background hard-coded for light mode; in dark mode that
       leaves light-on-light text, so give them a dark amber background with
       explicit light text instead. */
    [data-theme="dark"] tr.risk-flag td { background: #3a2b10 !important; color: #fbbf24 !important; }
    [data-theme="dark"] tr.risk-flag td:first-child { border-left-color: #d97706 !important; }
    /* Chart value labels (e.g. ULIP Fund Value Trend) paint a white 3px
       halo behind the text so it stays readable over gridlines/other
       series on a light chart background - in dark mode that halo is
       still pure white against the dark panel, making every label look
       like a blurry white blob. Switch the halo to match the dark chart
       background instead so it recedes rather than glows. */
    [data-theme="dark"] text.value-label-halo { stroke: #131b2b; }
    /* Wealth dashboard's sticky toolbar/KPI bar (.sticky-summary) is the
       only one of these dashboards that pins itself while scrolling, and
       its translucent background is hardcoded to light-mode's --bg
       (rgba(246,247,249,0.96)) so it never adapted for dark mode - leaving
       a washed-out light sheen over the cards underneath. Same alpha, dark
       --bg equivalent instead. */
    [data-theme="dark"] .sticky-summary { background: rgba(15, 21, 34, 0.96); }
    [data-theme="dark"] svg rect[fill="#f8fafc"] { fill: #131b2b; }
    [data-theme="dark"] svg line[stroke="#e2e8f0"] { stroke: #2c3850; }
    [data-theme="dark"] svg text[fill="#64748b"] { fill: #93a1b8; }
    [data-theme="dark"] svg text[fill="#334155"] { fill: #c3cede; }
    [data-theme="dark"] svg text[fill="#0f172a"] { fill: #e6ecf7; }
    [data-theme="dark"] svg text[fill="#172033"] { fill: #e6ecf7; }
    [data-theme="dark"] svg text[fill="#b45309"] { fill: #fbbf24; }
    [data-theme="dark"] svg line[stroke="#d97706"] { stroke: #fbbf24; }
    [data-theme="dark"] svg rect[fill="#ffffff"] { fill: #1a2233; }
    body.privacy .kpi strong, body.privacy .kpi small, body.privacy svg text, body.privacy tbody td { filter: blur(7px); }
    .pager { display: flex; gap: 12px; align-items: center; justify-content: center; margin-top: 10px; }
    .pager button { border: 1px solid var(--line); background: var(--panel); color: var(--ink); border-radius: 6px; padding: 6px 14px; font: inherit; font-size: 12px; font-weight: 700; cursor: pointer; }
    .pager button:disabled { opacity: 0.4; cursor: default; }
    .pager span { color: var(--muted); font-size: 12px; font-weight: 700; }
    .generated-note { position: fixed; left: 14px; bottom: 14px; z-index: 998; font-size: 11px; font-weight: 700; color: var(--muted); background: var(--panel); border: 1px solid var(--line); border-radius: 999px; padding: 6px 12px; box-shadow: var(--shadow); }
    .generated-note.stale { color: #b7791f; border-color: #b7791f; }
    .export-btn { border: 1px solid var(--line); background: var(--panel); color: var(--ink); border-radius: 6px; padding: 6px 12px; font: inherit; font-size: 12px; font-weight: 700; cursor: pointer; white-space: nowrap; }
    .export-btn:hover { border-color: var(--accent, #246bfe); color: var(--accent, #246bfe); }
    @media print {
      .polish-toggles, .generated-note, .nav-links, .filters, .toolbar select, .toolbar input, .table-tools input, .pager, .export-btn { display: none !important; }
      html, [data-theme="dark"] { --bg: #ffffff; --panel: #ffffff; --ink: #172033; --muted: #64748b; --line: #d9dee8; --shadow: none; }
      body { background: white !important; color: #172033 !important; }
      .panel, .kpi, .section { box-shadow: none !important; border: 1px solid #ccc !important; break-inside: avoid; }
      .table-wrap { overflow: visible !important; max-height: none !important; }
    }
    @media (max-width: 860px) {
      main, .wrap, .page { padding-left: 10px; padding-right: 10px; }
      .kpis { grid-template-columns: repeat(2, minmax(0, 1fr)) !important; }
      .grid { grid-template-columns: 1fr !important; }
      .grid .panel { grid-column: auto !important; }
      .toolbar, .filters { grid-template-columns: repeat(2, minmax(0, 1fr)) !important; flex-wrap: wrap; }
      header h1, .header h1 { font-size: 20px; }
      .nav-links { flex-wrap: wrap; }
      .table-wrap { overflow-x: auto; }
    }
"""

POLISH_JS = r"""
(function () {
  // Shared CSV export, available to every dashboard as window.wdExportCsv.
  // columns may be plain strings (row[column] is used verbatim) or
  // {key, label} objects (row[key] is exported under the header label) -
  // both patterns are already used across the dashboards' own "columns"
  // arrays, so callers can just pass whichever they already have.
  window.wdExportCsv = function (filename, columns, rows) {
    function escapeCsv(value) {
      var text = value === null || value === undefined ? "" : String(value);
      if (/[",\n]/.test(text)) {
        text = '"' + text.replace(/"/g, '""') + '"';
      }
      return text;
    }
    var header = columns.map(function (c) { return escapeCsv(c && c.label !== undefined ? c.label : c); }).join(",");
    var lines = rows.map(function (row) {
      return columns.map(function (c) {
        var key = c && c.key !== undefined ? c.key : c;
        return escapeCsv(row[key]);
      }).join(",");
    });
    var csv = [header].concat(lines).join("\r\n");
    var blob = new Blob([csv], { type: "text/csv;charset=utf-8;" });
    var url = URL.createObjectURL(blob);
    var link = document.createElement("a");
    link.href = url;
    link.download = filename;
    document.body.appendChild(link);
    link.click();
    document.body.removeChild(link);
    URL.revokeObjectURL(url);
  };

  var root = document.documentElement;
  if (localStorage.getItem("wd-theme") === "dark") root.setAttribute("data-theme", "dark");
  if (localStorage.getItem("wd-privacy") === "1") document.body.classList.add("privacy");
  var wrap = document.createElement("div");
  wrap.className = "polish-toggles";
  var themeButton = document.createElement("button");
  var privacyButton = document.createElement("button");
  function sync() {
    themeButton.textContent = root.getAttribute("data-theme") === "dark" ? "Light mode" : "Dark mode";
    privacyButton.textContent = document.body.classList.contains("privacy") ? "Show values" : "Privacy";
  }
  themeButton.addEventListener("click", function () {
    var dark = root.getAttribute("data-theme") === "dark";
    if (dark) root.removeAttribute("data-theme"); else root.setAttribute("data-theme", "dark");
    localStorage.setItem("wd-theme", dark ? "light" : "dark");
    sync();
  });
  privacyButton.addEventListener("click", function () {
    document.body.classList.toggle("privacy");
    localStorage.setItem("wd-privacy", document.body.classList.contains("privacy") ? "1" : "0");
    sync();
  });
  var formatButton = document.createElement("button");
  formatButton.textContent = localStorage.getItem("wd-numfmt") === "lakhcr" ? "\u20B9 Standard" : "\u20B9 Lakh/Cr";
  formatButton.addEventListener("click", function () {
    localStorage.setItem("wd-numfmt", localStorage.getItem("wd-numfmt") === "lakhcr" ? "standard" : "lakhcr");
    location.reload();
  });
  wrap.appendChild(themeButton);
  wrap.appendChild(privacyButton);
  wrap.appendChild(formatButton);
  document.body.appendChild(wrap);
  sync();

  // Generation timestamp + stale-data hint (bottom-left).
  var generatedRaw = document.body.getAttribute("data-generated");
  if (generatedRaw) {
    var generatedAt = new Date(generatedRaw);
    if (!isNaN(generatedAt.getTime())) {
      var note = document.createElement("div");
      note.className = "generated-note";
      var ageDays = (Date.now() - generatedAt.getTime()) / 86400000;
      note.textContent = "Data generated " + generatedAt.toLocaleString("en-GB", { day: "2-digit", month: "short", year: "numeric", hour: "2-digit", minute: "2-digit" });
      if (ageDays > 7) {
        note.textContent += " - may be stale, rerun Update Dashboard";
        note.className += " stale";
      }
      document.body.appendChild(note);
    }
  }

  // Person/account filter carries across dashboards via localStorage.
  var personSelect = document.getElementById("accountFilter") || document.getElementById("personFilter");
  if (personSelect) {
    var savedPerson = localStorage.getItem("wd-person");
    if (savedPerson && savedPerson !== personSelect.value) {
      var exists = Array.prototype.some.call(personSelect.options, function (option) { return option.value === savedPerson; });
      if (exists) {
        personSelect.value = savedPerson;
        personSelect.dispatchEvent(new Event("change"));
      }
    }
    personSelect.addEventListener("change", function () {
      localStorage.setItem("wd-person", personSelect.value);
    });
  }
})();
"""


def apply_polish(html):
    """Inject shared mobile/dark/privacy/print CSS, the number-format prelude,
    the generation timestamp, the toggle script, and the shared app icon
    (favicon + inline header icon)."""
    html = html.replace("<head>", "<head>\n  " + FAVICON_LINK_TAG, 1)
    html = html.replace("<h1>", "<h1>" + APP_ICON_SVG, 1)
    html = html.replace("</style>", POLISH_CSS + "  </style>", 1)
    generated = pd.Timestamp.now().strftime("%Y-%m-%dT%H:%M:%S")
    html = html.replace("<body>", '<body data-generated="' + generated + '">\n<script>' + POLISH_PRELUDE_JS + "</script>", 1)
    return html.replace("</body>", "<script>" + POLISH_JS + "</script>\n</body>", 1)


def build_networth_snapshot(investments, jewellery_total):
    """One snapshot row per account (plus Family) for today.

    Mirrors the dashboard's Net Worth rule: jewellery is included only for
    Family (all accounts combined) and Person A.
    """
    today = pd.Timestamp.today().strftime("%Y-%m-%d")
    rows = []

    total_investment = float(investments["Current Value"].sum())
    rows.append({
        "Date": today,
        "Account": "Family",
        "Investments": round(total_investment, 2),
        "Jewellery": round(jewellery_total, 2),
        "NetWorth": round(total_investment + jewellery_total, 2),
    })

    accounts = sorted(
        {
            str(value).strip()
            for value in investments.get("Account of", pd.Series(dtype=object)).dropna()
            if str(value).strip() and str(value).strip() != "All"
        }
    )
    for account in accounts:
        investment_value = float(
            investments.loc[investments["Account of"].astype(str).str.strip() == account, "Current Value"].sum()
        )
        jewellery_value = jewellery_total if account == "Person A" else 0.0
        rows.append({
            "Date": today,
            "Account": account,
            "Investments": round(investment_value, 2),
            "Jewellery": round(jewellery_value, 2),
            "NetWorth": round(investment_value + jewellery_value, 2),
        })
    return rows


def update_networth_history(snapshot_rows):
    """Merge today's snapshot into networth_history.csv and return full history.

    Re-running on the same day overwrites that day's rows, so at most one
    snapshot per account per day is kept. The CSV can be edited manually to
    backfill older dates.
    """
    columns = ["Date", "Account", "Investments", "Jewellery", "NetWorth"]
    if NETWORTH_HISTORY_FILE.exists():
        try:
            history = pd.read_csv(NETWORTH_HISTORY_FILE)
        except Exception:
            history = pd.DataFrame(columns=columns)
    else:
        history = pd.DataFrame(columns=columns)

    for column in columns:
        if column not in history:
            history[column] = None

    today = snapshot_rows[0]["Date"]
    history = history[history["Date"].astype(str) != today]
    snapshot_frame = pd.DataFrame(snapshot_rows)
    if history.empty:
        history = snapshot_frame
    else:
        history = pd.concat([history[columns], snapshot_frame], ignore_index=True)
    history["Date"] = history["Date"].astype(str)
    for column in ["Investments", "Jewellery", "NetWorth"]:
        history[column] = pd.to_numeric(history[column], errors="coerce").fillna(0)
    history = history.sort_values(["Date", "Account"]).reset_index(drop=True)
    history.to_csv(NETWORTH_HISTORY_FILE, index=False)
    return history.to_dict(orient="records")


def build_mutual_fund_investment_rows(mfc_payload):
    """Synthesize one 'Mutual Fund' investment row per person from the Mutual
    Fund Analytical Dashboard's portfolio (parsed from CAS files, live-NAV
    revalued when update_mf_navs.py has been run), replacing the
    manually-maintained CAMS/Karvy rows that used to live in EXCEL_FILE's
    investment sheet. Platform is labelled 'Mutual Fund Central' since CAMS
    and Karvy statements are now consolidated and downloaded through that
    portal. Columns match the investment sheet's schema exactly so the
    synthesized rows behave identically to manually-entered ones everywhere
    downstream (KPIs, donuts, tables, filters)."""
    portfolio = pd.DataFrame(mfc_payload.get("portfolio") or [])
    if portfolio.empty or "Person" not in portfolio or "Current Value" not in portfolio:
        return pd.DataFrame()

    totals = portfolio.groupby("Person", as_index=False)["Current Value"].sum()
    return pd.DataFrame({
        "SN": None,
        "Type": "Mutual Fund",
        "Platform": "Mutual Fund Central",
        "Account of": totals["Person"],
        "Date of Investment": pd.NaT,
        "Yearly Premium": 0,
        "Maturity Date": pd.NaT,
        "Sum Assured": 0,
        "Current Value": totals["Current Value"],
    })


# Platform and Account of for the synthesized Equity row, matching exactly
# what the manually-entered "Equity" row in the investment sheet used to
# have (single ICICI Direct demat account, held by Person C). Update these if
# the demat account's broker or owner ever changes.
EQUITY_PLATFORM = "ICICI Direct"
EQUITY_ACCOUNT_OF = "Person C"


def build_equity_investment_row(demat_holdings):
    """Synthesize the 'Equity' investment row from MFC/Demat Holding List.xlsx
    (kept current by update_demat_prices.py), replacing the manually-entered
    row that used to have its Current Value copy-pasted in from the same
    file's total. Returns an empty DataFrame if there are no demat holdings."""
    total_value = sum(float(row.get("Value") or 0) for row in demat_holdings)
    if total_value <= 0:
        return pd.DataFrame()
    return pd.DataFrame({
        "SN": [None],
        "Type": ["Equity"],
        "Platform": [EQUITY_PLATFORM],
        "Account of": [EQUITY_ACCOUNT_OF],
        "Date of Investment": [pd.NaT],
        "Yearly Premium": [0],
        "Maturity Date": [pd.NaT],
        "Sum Assured": [0],
        "Current Value": [total_value],
    })


def build_payload(mfc_payload, investment_trend):
    loader = WealthLoader(EXCEL_FILE)
    data = loader.load()
    investment = data["investment"]

    # Mutual fund holdings now come from the Mutual Fund Analytics dashboard
    # instead of being manually entered in the investment sheet. Drop any
    # leftover "Mutual Fund" rows there (in case they haven't been deleted
    # yet) so they aren't double-counted alongside the synthesized rows.
    stale_mf_rows = investment[investment["Type"].astype(str).str.lower() == "mutual fund"]
    if not stale_mf_rows.empty:
        print(
            f"[wealth] Ignoring {len(stale_mf_rows)} manually-entered 'Mutual Fund' row(s) in "
            f"{EXCEL_FILE.name} - mutual fund values now come from the Mutual Fund Analytical "
            f"Dashboard. You can delete these rows from the sheet."
        )
        investment = investment[investment["Type"].astype(str).str.lower() != "mutual fund"]

    # Equity holdings now come from MFC/Demat Holding List.xlsx instead of
    # being manually entered in the investment sheet. Same pattern as above.
    stale_equity_rows = investment[investment["Type"].astype(str).str.lower() == "equity"]
    if not stale_equity_rows.empty:
        print(
            f"[wealth] Ignoring {len(stale_equity_rows)} manually-entered 'Equity' row(s) in "
            f"{EXCEL_FILE.name} - equity values now come from MFC/Demat Holding List.xlsx. "
            f"You can delete these rows from the sheet."
        )
        investment = investment[investment["Type"].astype(str).str.lower() != "equity"]

    # Health Insurance and Car Insurance are protection products with no
    # realizable current/surrender value (Current Value is always 0/blank
    # in the sheet) - they don't belong in a net-worth "Investment Type"
    # filter. They're now tracked in their own dedicated Insurance
    # dashboard (alongside ULIP and Insurance) instead.
    investment = investment[~investment["Type"].astype(str).str.lower().isin(["health insurance", "car insurance"])]

    mf_rows = build_mutual_fund_investment_rows(mfc_payload)
    if not mf_rows.empty:
        investment = pd.concat([investment, mf_rows], ignore_index=True)

    demat_holdings = read_demat_holdings()
    equity_row = build_equity_investment_row(demat_holdings)
    if not equity_row.empty:
        investment = pd.concat([investment, equity_row], ignore_index=True)

    # Gold/Locker Current Value is computed from Weight x Purity x the live
    # gold price (MFC/Live Gold Price.xlsx, written by update_gold_price.py)
    # instead of being manually typed in - Weight and Purity stay as the
    # manually-maintained facts. Unlike Mutual Fund/Equity, the row itself
    # isn't dropped and re-synthesized since Platform/Account of/Date of
    # Investment are still genuine manually-tracked details worth keeping.
    gold_prices = read_live_gold_price()
    if gold_prices and "Gold" in gold_prices and "Weight" in investment and "Purity" in investment:
        # "Current Value" may have been read in as int64 if every existing
        # entry happened to be a whole number - force float so writing a
        # computed (near-certainly non-integer) value below doesn't raise
        # "Invalid value ... for dtype 'int64'".
        investment["Current Value"] = investment["Current Value"].astype(float)
        price_per_gram_24k = gold_prices["Gold"]["pricePerGram"]
        gold_mask = investment["Type"].astype(str).str.lower() == "gold"
        for idx in investment[gold_mask].index:
            weight_grams = parse_weight_grams(investment.at[idx, "Weight"])
            karat = parse_karat(investment.at[idx, "Purity"])
            if weight_grams and karat:
                investment.at[idx, "Current Value"] = weight_grams * price_per_gram_24k * (karat / 24.0)
            else:
                print(
                    f"[wealth] Gold row at index {idx} has an unparseable Weight/Purity "
                    f"({investment.at[idx, 'Weight']!r} / {investment.at[idx, 'Purity']!r}) - "
                    f"Current Value left as-is."
                )
    elif (investment["Type"].astype(str).str.lower() == "gold").any():
        print(
            "[wealth] Gold row(s) found but MFC/Live Gold Price.xlsx is missing or unreadable - "
            "run 'Update Gold Price.bat' to (re)compute Current Value live. Using the manually "
            "entered value for now (often 0, since this row is normally computed rather than "
            "typed in)."
        )

    # FD Current Value is computed from Principal x Rate of Interest,
    # compounded quarterly (the standard convention for cumulative Indian
    # bank FDs) from Date of Investment to today - or to Maturity Date if
    # that's already passed, so a matured-but-not-yet-renewed FD doesn't
    # keep accruing past its actual term. Principal/Rate of
    # Interest/Date of Investment/Maturity Date stay as manually-maintained
    # facts (same pattern as Gold's Weight/Purity above); only Current Value
    # is overwritten.
    # Matches this sheet's actual Type value ("Fix Deposit") plus a couple of
    # obvious spelling variants, in case a future row is typed differently.
    FD_TYPE_ALIASES = {"fix deposit", "fixed deposit", "fd"}
    if "Rate of Interest" in investment and "Date of Investment" in investment and "Principal" in investment:
        investment["Current Value"] = investment["Current Value"].astype(float)
        fd_mask = investment["Type"].astype(str).str.lower().isin(FD_TYPE_ALIASES)
        today = pd.Timestamp.now().normalize()
        for idx in investment[fd_mask].index:
            principal = pd.to_numeric(investment.at[idx, "Principal"], errors="coerce")
            rate = pd.to_numeric(investment.at[idx, "Rate of Interest"], errors="coerce")
            start_date = investment.at[idx, "Date of Investment"]
            maturity_date = investment.at[idx, "Maturity Date"] if "Maturity Date" in investment else pd.NaT
            if pd.isna(principal) or not principal or pd.isna(rate) or not rate or pd.isna(start_date):
                print(
                    f"[wealth] FD row at index {idx} is missing Principal/Rate of Interest/Date of "
                    f"Investment - Current Value left as-is."
                )
                continue
            as_of = today
            if pd.notna(maturity_date) and maturity_date < today:
                as_of = maturity_date
            years_elapsed = (as_of - start_date).days / 365.25
            if years_elapsed <= 0:
                continue
            # "Rate of Interest" follows the same convention already used
            # for this column elsewhere in the sheet (displayed via a
            # percent formatter that multiplies by 100) - store it as a
            # fraction, e.g. 0.071 for 7.1%. Guard against someone typing
            # the whole percentage (7.1) by mistake: any value > 1 can't be
            # a plausible fractional interest rate, so treat it as a
            # percentage and divide by 100.
            annual_rate = rate / 100 if rate > 1 else rate
            periods_per_year = FD_COMPOUNDING_PERIODS_PER_YEAR
            accrued_value = principal * (1 + annual_rate / periods_per_year) ** (periods_per_year * years_elapsed)
            investment.at[idx, "Current Value"] = round(accrued_value, 2)
    elif investment["Type"].astype(str).str.lower().isin(FD_TYPE_ALIASES).any():
        print(
            "[wealth] Fix Deposit row(s) found but Principal/Rate of Interest/Date of Investment "
            "columns aren't all present - add all three to compute Current Value automatically. "
            "Using the manually entered value for now."
        )

    # PPF Current Value is rolled forward from a manually-typed anchor
    # balance (Principal) as of a known date (Date of Investment, repurposed
    # here as "balance as of" rather than "first deposit date", since PPF
    # accounts accumulate via many small deposits with no transaction log
    # kept in this sheet) using the government-declared PPF rate, compounded
    # annually - an approximation: real PPF interest is credited once a year
    # on 31 March based on the lowest monthly balance, not smoothly day by
    # day, so this is a reasonable estimate rather than an exact figure.
    # Update PPF_RATE if the Finance Ministry revises the small-savings
    # rate (announced quarterly, but has held at 7.1% since Apr 2020).
    PPF_TYPE_ALIASES = {"provident fund", "ppf", "public provident fund"}
    if "Date of Investment" in investment and "Principal" in investment:
        investment["Current Value"] = investment["Current Value"].astype(float)
        ppf_mask = investment["Type"].astype(str).str.lower().isin(PPF_TYPE_ALIASES)
        today = pd.Timestamp.now().normalize()
        for idx in investment[ppf_mask].index:
            anchor_balance = pd.to_numeric(investment.at[idx, "Principal"], errors="coerce")
            anchor_date = investment.at[idx, "Date of Investment"]
            if pd.isna(anchor_balance) or not anchor_balance or pd.isna(anchor_date):
                print(
                    f"[wealth] PPF row at index {idx} is missing Principal (the known balance) or "
                    f"Date of Investment (the date that balance is accurate as of) - Current Value "
                    f"left as-is."
                )
                continue
            years_elapsed = (today - anchor_date).days / 365.25
            if years_elapsed <= 0:
                continue
            accrued_value = anchor_balance * (1 + PPF_RATE) ** years_elapsed
            investment.at[idx, "Current Value"] = round(accrued_value, 2)
    elif investment["Type"].astype(str).str.lower().isin(PPF_TYPE_ALIASES).any():
        print(
            "[wealth] Provident Fund row(s) found but Principal (the known balance) or Date of "
            "Investment (the date that balance is accurate as of) is missing - add both to roll "
            "the balance forward automatically. Using the manually entered value for now."
        )

    # ULIP Current Value is computed from the latest ICICI Pru ULIP statement
    # PDF per policy (ICICI Pru ULIP/*.pdf, dropped in periodically - e.g.
    # once per financial year). Rows are matched to a policy by Date of
    # Investment == the statement's Policy Start Date, since the sheet
    # doesn't carry a policy number column. Platform/Account of/Sum Assured
    # stay as manually-maintained facts, same as the Gold row above.
    ulip_statements = read_ulip_statements()
    if ulip_statements:
        investment["Current Value"] = investment["Current Value"].astype(float)
        ulip_mask = investment["Type"].astype(str).str.lower() == "ulip"
        matched_start_dates = set()
        for idx in investment[ulip_mask].index:
            row_start_date = investment.at[idx, "Date of Investment"]
            match = next(
                (
                    info for info in ulip_statements.values()
                    if info["startDate"] is not None and pd.notna(row_start_date)
                    and info["startDate"].date() == pd.Timestamp(row_start_date).date()
                ),
                None,
            )
            if match:
                investment.at[idx, "Current Value"] = match["fundValue"]
                matched_start_dates.add(match["startDate"].date())
            else:
                print(
                    f"[wealth] ULIP row at index {idx} (Date of Investment={row_start_date}) didn't match "
                    f"any statement's Policy Start Date - Current Value left as-is."
                )
        unmatched_policies = [
            policy for policy, info in ulip_statements.items()
            if info["startDate"] is not None and info["startDate"].date() not in matched_start_dates
        ]
        if unmatched_policies:
            print(
                f"[wealth] ULIP statement(s) for polic{'y' if len(unmatched_policies) == 1 else 'ies'} "
                f"{', '.join(unmatched_policies)} didn't match any row's Date of Investment - not applied."
            )

        # XIRR from exact premium payment dates/amounts (ICICI Pru
        # ULIP/ULIP Premium paid dates.xlsx) plus any partial-surrender
        # withdrawals found in the statements, with the latest fund value as
        # a terminal inflow. Printed for now - not yet wired into the
        # dashboard UI (that's part of the fuller ULIP dashboard, still
        # pending).
        ulip_premiums = read_ulip_premium_payments(ulip_statements)
        if ulip_premiums:
            ulip_xirr = compute_ulip_xirr(ulip_statements, ulip_premiums)
            print("[wealth] ULIP XIRR (money-weighted, using exact premium dates):")
            for policy_number, rate in ulip_xirr.items():
                label = "Combined (all policies)" if policy_number == "combined" else f"Policy {policy_number}"
                print(f"  {label}: {f'{rate:.2%}' if rate is not None else 'n/a (insufficient cash flow history)'}")

    # Traditional "Life Insurance" (non-ULIP) Current Value is looked up from a
    # Policy Year -> GSV/SSV schedule transcribed from each policy's benefit
    # illustration document (INSURANCE_SURRENDER_VALUE_SHEET) - there's no
    # formula or live feed for this, unlike Gold/FD/PPF/ULIP above. Only
    # policies with a matching schedule are touched; any "Life Insurance" row
    # without one keeps its manually-typed value.
    surrender_schedules = read_insurance_surrender_values()
    if surrender_schedules and "Person Insured" in investment and "Platform" in investment:
        investment["Current Value"] = investment["Current Value"].astype(float)
        insurance_mask = investment["Type"].astype(str).str.lower() == "life insurance"
        today = pd.Timestamp.now().normalize()
        for idx in investment[insurance_mask].index:
            person = str(investment.at[idx, "Person Insured"] or "").strip()
            platform = str(investment.at[idx, "Platform"] or "").strip()
            start_date = investment.at[idx, "Date of Investment"]
            if pd.isna(start_date):
                continue
            key = (person, platform)
            schedule = surrender_schedules.get(key)
            if not schedule:
                continue
            years_elapsed = (today - start_date).days / 365.25
            ssv = lookup_surrender_value(schedule, years_elapsed)
            if ssv is not None:
                investment.at[idx, "Current Value"] = round(ssv, 2)
                if int(years_elapsed) + 1 > max(schedule):
                    print(
                        f"[wealth] Insurance row at index {idx} ({person}, {platform}) is in policy "
                        f"year {int(years_elapsed) + 1}, past the last year ({max(schedule)}) in "
                        f"{INSURANCE_SURRENDER_VALUE_SHEET} - using that last year's SSV as an "
                        f"estimate. Add later policy years to the sheet for an exact figure."
                    )

    data["investment"] = investment

    # Jewellery Gold Set / Silver Set values are computed from the
    # "Jewellery Details" line-item sheet (SN, Item, Qty, Type, Name,
    # Weight (gm), Karat, ...) - one row per physical piece, e.g. 23 Gold
    # rows and 10 Silver rows. Each row's Weight (gm) is already the total
    # weight for that line (not per-unit - confirmed against this sheet's
    # own historical Value 2017/Oct 2025 figures, which equal Weight x Rate
    # with no Qty multiplication). Diamond rows have no Weight entered, so
    # they're skipped automatically and stay manually maintained - no
    # special-casing needed. Rows are summed per Type, not overwritten, so
    # every piece contributes to the total.
    # "Value Jun 2026" stays exactly what's in the Excel sheet - a fixed
    # historical snapshot, never overwritten here. "Value Current" is a
    # separate column, recomputed from the live gold/silver price on every
    # dashboard build, so the figure stays accurate as time passes beyond
    # June 2026 without relabeling a column that says "Jun 2026".
    jewellery = data["jewellery"]
    jewellery["Value Current"] = jewellery["Value Jun 2026"].astype(float)
    data["jewellery"] = jewellery

    jewellery_details = read_jewellery_details()
    if not jewellery_details.empty and gold_prices:
        totals_by_type = {}
        no_price_types = set()
        for _, detail_row in jewellery_details.iterrows():
            metal_type = str(detail_row.get("Type") or "").strip()
            if not metal_type:
                continue
            weight_grams = parse_weight_grams(detail_row.get("Weight (gm)"))
            if not weight_grams:
                # No weight entered for this row (e.g. Diamond) - not a
                # live-priced metal, nothing to compute.
                continue
            price_info = gold_prices.get(metal_type.capitalize())
            if not price_info:
                no_price_types.add(metal_type)
                continue
            purity_fraction = parse_purity_fraction(detail_row.get("Karat"))
            if purity_fraction is None:
                # No Karat entered for this row (e.g. every Silver row here) -
                # this sheet's own historical Rate columns were applied with
                # no fineness discount either, so use the live price as-is.
                purity_fraction = 1.0
            value = weight_grams * price_info["pricePerGram"] * purity_fraction
            totals_by_type[metal_type] = totals_by_type.get(metal_type, 0.0) + value

        for metal_type, total_value in totals_by_type.items():
            mask = jewellery["Type"].astype(str).str.strip().str.lower() == metal_type.lower()
            if mask.any():
                jewellery.loc[mask, "Value Current"] = total_value
            else:
                print(f"[wealth] No Jewellery sheet row with Type == '{metal_type}' found to update.")
        if no_price_types:
            print(f"[wealth] Jewellery Details row(s) skipped (no live price for this metal): {', '.join(sorted(no_price_types))}")
        data["jewellery"] = jewellery
    elif not jewellery_details.empty:
        print(
            "[wealth] Jewellery Details sheet found but MFC/Live Gold Price.xlsx is missing - run "
            "'Update Gold Price.bat' to compute Gold Set/Silver Set values live."
        )

    # "trend" no longer comes from the Excel "Trend" sheet (which required
    # KARVY/CAMS/ICICIPRU to be typed in by hand every month) - it's computed
    # from real MF/ULIP data by build_investment_trend() and passed in here.
    # Overwriting data["trend"] before constructing WealthCalculator means
    # the "Portfolio Trend" KPI (trend_growth(), first-vs-last "Total") also
    # reflects the computed series, not stale manual figures.
    data["trend"] = pd.DataFrame(investment_trend)
    calculator = WealthCalculator(data)

    snapshot = build_networth_snapshot(data["investment"], calculator.total_jewellery())
    networth_history = update_networth_history(snapshot)

    return {
        "summary": calculator.summary(),
        "investments": frame_to_records(data["investment"]),
        "trend": investment_trend,
        "jewellery": frame_to_records(data["jewellery"]),
        "dematHoldings": demat_holdings,
        "networthHistory": networth_history,
        "colours": CHART_COLOURS,
        "sourceFile": EXCEL_FILE.name,
    }


def build_html(payload):
    payload_json = json.dumps(payload, ensure_ascii=True)

    return apply_polish(HTML_TEMPLATE.replace("__APP_TITLE__", APP_TITLE).replace(
        "__DASHBOARD_DATA__", payload_json
    ))


def read_demat_holdings():
    if not DEMAT_FILE.exists():
        return []
    try:
        raw = pd.read_excel(DEMAT_FILE, sheet_name=0, header=None)
    except Exception as exc:
        # File exists but can't be parsed as Excel - most likely
        # update_demat_prices.py's save() was interrupted mid-write (e.g.
        # the file was open elsewhere, or the run was killed/lost network
        # partway). Flag this distinctly from "no holdings" - otherwise the
        # entire Equity investment row silently disappears with no
        # indication why.
        print(
            f"[wealth] {DEMAT_FILE.name} exists but could not be read ({exc}) - it may be "
            f"corrupted from an interrupted 'Update Equity.bat' run. Close the file if it's open "
            f"in Excel, then re-run 'Update Equity.bat' to regenerate it. The Equity investment "
            f"row will be skipped entirely until then."
        )
        return []

    rows = []
    for _, row in raw.iloc[3:].iterrows():
        scrip_name = row.iloc[2] if len(row) > 2 else None
        quantity = row.iloc[4] if len(row) > 4 else None
        value = row.iloc[6] if len(row) > 6 else None
        if pd.isna(scrip_name) or pd.isna(quantity):
            continue
        quantity = pd.to_numeric(quantity, errors="coerce")
        value = pd.to_numeric(value, errors="coerce")
        clean_name = re.sub(r"\bLIMITED\b", "", str(scrip_name).strip()).strip()
        clean_name = re.sub(r"\s+", " ", clean_name)
        rows.append(
            {
                "Scrip Name": clean_name,
                "Quantity": float(0 if pd.isna(quantity) else quantity),
                "Value": float(0 if pd.isna(value) else value),
            }
        )
    return rows


def read_demat_isins():
    """(ISIN, Scrip Name) pairs for every currently-held row in the Demat
    Holding List - used only by the data validation report to flag ISINs
    with no entry in update_demat_prices.py's SYMBOL_BY_ISIN map (those
    holdings silently never get a live price update). Kept separate from
    read_demat_holdings() since the dashboard itself has no use for the ISIN
    column."""
    if not DEMAT_FILE.exists():
        return []
    try:
        raw = pd.read_excel(DEMAT_FILE, sheet_name=0, header=None)
    except Exception:
        return []

    pairs = []
    for _, row in raw.iloc[3:].iterrows():
        isin = row.iloc[1] if len(row) > 1 else None
        scrip_name = row.iloc[2] if len(row) > 2 else None
        quantity = row.iloc[4] if len(row) > 4 else None
        if pd.isna(isin) or pd.isna(scrip_name) or pd.isna(quantity):
            continue
        quantity = pd.to_numeric(quantity, errors="coerce")
        if not quantity or quantity <= 0:
            continue
        pairs.append((str(isin).strip(), str(scrip_name).strip()))
    return pairs


def read_named_report_table(file_path, sheet_name, header_label):
    raw = pd.read_excel(file_path, sheet_name=sheet_name, header=None)
    matches = raw.index[raw.iloc[:, 0].astype(str).str.strip().eq(header_label)].tolist()
    if not matches:
        return pd.DataFrame()

    header_row = matches[0]
    table = pd.read_excel(file_path, sheet_name=sheet_name, header=header_row)
    table = table.dropna(how="all")
    table.columns = table.columns.astype(str).str.strip()
    # MF Central's export inconsistently trails some Scheme Name values with
    # whitespace, and a few (mostly older Kotak funds) have doubled internal
    # spaces (e.g. "Kotak Large Cap Fund -  Direct Plan -  Growth") that
    # pdfplumber's PDF text extraction collapses to single spaces when the
    # same fund name is read from the CAMS PDF backfill. Left unnormalized,
    # those funds fail every exact-string match keyed on Scheme Name
    # elsewhere (live NAV lookup, the CAMS PDF backfill merge, XIRR
    # grouping, the Portfolio Value Over Time reconstruction) - normalized
    # once here so every downstream consumer of this table sees the same
    # value the CAMS PDF parser would produce for the same fund.
    if "Scheme Name" in table:
        table["Scheme Name"] = table["Scheme Name"].astype(str).str.replace(r"\s+", " ", regex=True).str.strip()
    return table


def read_report_name(file_path):
    raw = pd.read_excel(file_path, sheet_name="Portfolio Details", header=None, nrows=2)
    full_name = str(raw.iloc[0, 1]).strip()
    return full_name.split()[0] if full_name else file_path.stem.rsplit("_", 1)[-1]


def xirr(cash_flows):
    """Annualised money-weighted return for (date, amount) cash flows.

    Investor convention: outflows (money invested) are negative, inflows
    (redemptions and the terminal current value) are positive. Solved by
    bisection on the NPV curve. Returns None when the series is degenerate
    (single sign, span under 30 days, or no sign change in NPV).
    """
    flows = [(pd.Timestamp(when), float(amount)) for when, amount in cash_flows if float(amount) != 0]
    if len(flows) < 2:
        return None
    if all(amount > 0 for _, amount in flows) or all(amount < 0 for _, amount in flows):
        return None

    start = min(when for when, _ in flows)
    span_days = (max(when for when, _ in flows) - start).days
    if span_days < 30:
        return None

    times = [((when - start).days / 365.25, amount) for when, amount in flows]

    def npv(rate):
        return sum(amount / (1.0 + rate) ** years for years, amount in times)

    low, high = -0.9999, 10.0
    npv_low, npv_high = npv(low), npv(high)
    if npv_low * npv_high > 0:
        return None

    for _ in range(200):
        mid = (low + high) / 2
        value = npv(mid)
        if abs(value) < 1e-9:
            break
        if npv_low * value < 0:
            high = mid
            npv_high = value
        else:
            low = mid
            npv_low = value
    rate = (low + high) / 2
    # Discard clearly nonsensical solutions.
    if rate <= -0.99 or rate >= 9.9:
        return None
    return round(rate, 6)


def shorten_scheme_name(value):
    """Match the JS shortenSchemeName: drop bracketed text, collapse spaces."""
    text = re.sub(r"\s*\([^)]*\)", "", str(value or ""))
    return re.sub(r"\s+", " ", text).strip()


def is_xirr_cash_flow(description):
    """Dividend/IDCW reinvestments are internal, not investor cash flows."""
    text = str(description or "").lower()
    return "dividend" not in text and "idcw" not in text


def compute_xirr_maps(portfolio, transactions):
    """XIRR per person, per fund (cleaned scheme name), and portfolio-wide.

    The CAS transaction history covers a limited window (it can start well
    after the original investments were made), so a naive cash-flow XIRR
    would be wrong. Standard practice for a partial window: treat the
    opening position as a synthetic outflow at the window start.

    Opening units per holding = units held today - net units traded in the
    window (including dividend/IDCW reinvestments, which add units without
    investor cash); opening value = opening units x the scheme's earliest
    observed NAV. Holdings whose scheme has no NAV observation at all are
    excluded from both sides of the calculation.

    Cash flows are then: -(opening value) at window start, -Amount per
    transaction (CAS purchases are positive, so they become outflows;
    dividend/IDCW reinvestments are skipped), and the current value today as
    the terminal inflow. The result is the money-weighted annual return
    since the window start.
    """
    empty = {"portfolioXirr": None, "personXirr": {}, "fundXirr": {}, "fundXirrByPerson": {}, "xirrSince": None}
    if portfolio.empty or transactions.empty:
        return empty
    if "Date" not in transactions or "Amount" not in transactions:
        return empty

    today = pd.Timestamp.today().normalize()
    txns = transactions.dropna(subset=["Date"]).copy()
    if txns.empty:
        return empty
    window_start = txns["Date"].min().normalize()

    # Earliest observed NAV per scheme (NAVs are shared across persons).
    nav_rows = txns[pd.to_numeric(txns.get("NAV"), errors="coerce").fillna(0) > 0]
    first_nav = {
        scheme: float(group.sort_values("Date").iloc[0]["NAV"])
        for scheme, group in nav_rows.groupby("Scheme Name")
    }

    pf = portfolio.copy()
    pf["_Key"] = list(zip(pf["Person"].astype(str), pf["Scheme Name"].astype(str)))
    units_now = pf.groupby("_Key")["Units"].sum() if "Units" in pf else pd.Series(dtype=float)
    value_now = pf.groupby("_Key")["Current Value"].sum()
    txns["_Key"] = list(zip(txns["Person"].astype(str), txns["Scheme Name"].astype(str)))
    traded_units = txns.groupby("_Key")["Units"].sum() if "Units" in txns else pd.Series(dtype=float)

    holdings = {}
    for key in set(units_now.index) | set(traded_units.index):
        _, scheme = key
        opening_units = float(units_now.get(key, 0.0)) - float(traded_units.get(key, 0.0))
        current_value = float(value_now.get(key, 0.0))
        if opening_units > 0.01 and scheme not in first_nav:
            # Pre-window holding we cannot price at the window start: skip it
            # entirely so it distorts neither side.
            continue
        opening_value = opening_units * first_nav.get(scheme, 0.0) if opening_units > 0.01 else 0.0
        holdings[key] = {"openingValue": opening_value, "currentValue": current_value}

    # Investor cash flows exclude dividend/IDCW reinvestments.
    cash = txns[txns["Transaction Description"].apply(is_xirr_cash_flow)]
    cash = cash[cash["_Key"].isin(holdings.keys())]

    def scope_xirr(keys):
        keys = [key for key in keys if key in holdings]
        if not keys:
            return None
        opening = sum(holdings[key]["openingValue"] for key in keys)
        terminal = sum(holdings[key]["currentValue"] for key in keys)
        rows = cash[cash["_Key"].isin(set(keys))]
        flows = [(row_date, -float(amount)) for row_date, amount in zip(rows["Date"], rows["Amount"])]
        if opening > 0:
            flows.append((window_start, -opening))
        if terminal > 0:
            flows.append((today, terminal))
        return xirr(flows)

    all_keys = list(holdings.keys())
    portfolio_xirr = scope_xirr(all_keys)

    person_xirr = {}
    for person in sorted({key[0] for key in all_keys}):
        person_xirr[person] = scope_xirr([key for key in all_keys if key[0] == person])

    fund_keys = {}
    for key in all_keys:
        fund_keys.setdefault(shorten_scheme_name(key[1]), []).append(key)
    fund_xirr = {fund: scope_xirr(keys) for fund, keys in fund_keys.items()}

    # Same fund-level XIRR, but scoped to each person individually, so the
    # Fund Performance Analysis table can show a number that matches
    # whichever person is selected in the dashboard's Person filter (the
    # "Own Performance" column already respects that filter; XIRR previously
    # always showed the whole family's combined history regardless).
    fund_keys_by_person = {}
    for key in all_keys:
        person, scheme = key
        fund_keys_by_person.setdefault(person, {}).setdefault(shorten_scheme_name(scheme), []).append(key)
    fund_xirr_by_person = {
        person: {fund: scope_xirr(keys) for fund, keys in funds.items()}
        for person, funds in fund_keys_by_person.items()
    }

    return {
        "portfolioXirr": portfolio_xirr,
        "personXirr": person_xirr,
        "fundXirrByPerson": fund_xirr_by_person,
        "fundXirr": fund_xirr,
        "xirrSince": window_start.strftime("%d-%b-%Y"),
    }


def read_live_nav_data():
    """Read MFC/Live NAV Data.xlsx (written by update_mf_navs.py).

    Returns {"schemes": {cas scheme name: {nav, navDate, cagr1, cagr3, cagr5}},
    "asOf": str} or None when the file is absent/unreadable.
    """
    if not MFC_LIVE_NAV_FILE.exists():
        return None
    try:
        frame = pd.read_excel(MFC_LIVE_NAV_FILE)
    except Exception:
        return None
    frame.columns = frame.columns.astype(str).str.strip()
    if "Scheme Name" not in frame or "NAV" not in frame:
        return None

    schemes = {}
    for _, row in frame.iterrows():
        name = str(row.get("Scheme Name") or "").strip()
        nav = pd.to_numeric(row.get("NAV"), errors="coerce")
        if not name or pd.isna(nav) or float(nav) <= 0:
            continue

        def _num(key):
            value = pd.to_numeric(row.get(key), errors="coerce")
            return None if pd.isna(value) else float(value)

        schemes[name] = {
            "nav": float(nav),
            "navDate": str(row.get("NAV Date") or ""),
            "cagr1": _num("CAGR 1Y"),
            "cagr3": _num("CAGR 3Y"),
            "cagr5": _num("CAGR 5Y"),
        }
    if not schemes:
        return None
    as_of = str(frame["NAV Date"].iloc[0]) if "NAV Date" in frame and len(frame) else ""
    return {"schemes": schemes, "asOf": as_of}


def read_scheme_code_map():
    """Read MFC/Scheme Code Map.xlsx (maintained by update_mf_navs.py).

    Returns {cas scheme name: amfi code string}, skipping rows with no
    usable code. Used by build_mf_value_history() to look up each fund's
    cached NAV history.
    """
    if not MFC_SCHEME_MAP_FILE.exists():
        return {}
    try:
        frame = pd.read_excel(MFC_SCHEME_MAP_FILE)
    except Exception:
        return {}
    frame.columns = frame.columns.astype(str).str.strip()
    if "Scheme Name" not in frame or "AMFI Code" not in frame:
        return {}
    mapping = {}
    for _, row in frame.iterrows():
        # Whitespace-normalized (not just stripped) to match how
        # read_named_report_table now normalizes Portfolio/Transaction
        # Details Scheme Name values - a few funds have doubled internal
        # spaces in this file, which would otherwise silently fail to match.
        name = re.sub(r"\s+", " ", str(row.get("Scheme Name") or "")).strip()
        code = row.get("AMFI Code")
        if not name or pd.isna(code) or str(code).strip() in ("", "nan"):
            continue
        mapping[name] = str(int(code))
    return mapping


def read_nav_history():
    """Read MFC/NAV History.json (written by update_mf_navs.py).

    Returns {amfi code: [(pd.Timestamp, nav), ...]} sorted ascending by
    date, or {} if the file is absent/unreadable/stale-format. This cache is
    only as fresh as the last "Update MF NAVs.bat" run.
    """
    if not MFC_NAV_HISTORY_FILE.exists():
        return {}
    try:
        with open(MFC_NAV_HISTORY_FILE, "r", encoding="utf-8") as handle:
            raw = json.load(handle)
    except Exception:
        return {}
    history = {}
    for code, pairs in (raw or {}).items():
        series = []
        for pair in pairs or []:
            try:
                when = pd.Timestamp(pair[0])
                nav = float(pair[1])
            except (TypeError, ValueError, IndexError):
                continue
            series.append((when, nav))
        if series:
            series.sort(key=lambda item: item[0])
            history[str(code)] = series
    return history


def value_on_or_before(series, target_date):
    """Nearest (date, nav) at or before target_date from an ascending-sorted
    [(pd.Timestamp, nav), ...] series; falls back to the earliest point if
    target_date is before the series starts. Returns None for an empty
    series."""
    if not series:
        return None
    result = series[0]
    for when, nav in series:
        if when > target_date:
            break
        result = (when, nav)
    return result


def build_mf_value_history(portfolio, transactions):
    """Reconstruct monthly portfolio value over time (per person, per fund,
    per category) from the MF transaction log (units bought/sold, signed)
    and the cached historical NAV series in NAV History.json.

    The transaction log alone routinely undercounts units currently held -
    CAS "Transaction Details" doesn't always reach back to a fund's original
    purchase date (and the one-off CAMS PDF backfill only covers Jan-2020 to
    Dec-2022), so a fund bought earlier can show far fewer logged units than
    it actually holds today, or even zero logged transactions. Every
    (person, scheme) pair is therefore reconciled against the CAS Portfolio
    Details table's actual current Units (the ground truth) rather than
    trusting the transaction log's running total in isolation:
      - If a fund has some logged transactions, any gap between units_now
        and the log's net total is treated as a position that already
        existed at the time of the *first* logged transaction (an "opening
        balance" the log doesn't go back far enough to show) - applied from
        that first transaction date onward, not fabricated further back.
      - If a fund has zero logged transactions at all, it's anchored only at
        the most recent checkpoint with its current value, so it still
        counts toward today's total without inventing a history we have no
        evidence for.

    Funds with no AMFI code match or no cached NAV history are skipped from
    this chart entirely (they still surface as "No Benchmark Data"/unmapped
    in the data validation report, so they're not silently lost) - there's
    simply no NAV series to reconstruct a value from.

    Returns {"checkpoints": [...], "byPerson": {...}, "byFund": {...},
    "byCategory": {...}, "unmatchedFunds": [...]} where each series dict
    maps a label to a list of values aligned with "checkpoints" (None where
    a series hasn't started/isn't known yet).
    """
    empty = {"checkpoints": [], "byPerson": {}, "byFund": {}, "byCategory": {}, "unmatchedFunds": []}
    if transactions.empty or "Date" not in transactions or "Units" not in transactions or "Scheme Name" not in transactions:
        return empty
    if portfolio.empty or "Units" not in portfolio or "Scheme Name" not in portfolio or "Person" not in portfolio:
        return empty

    txns = transactions.copy()
    txns["Date"] = pd.to_datetime(txns["Date"], errors="coerce")
    txns = txns.dropna(subset=["Date"])
    txns["Units"] = pd.to_numeric(txns["Units"], errors="coerce").fillna(0)
    if txns.empty:
        return empty

    port = portfolio.copy()
    port["Units"] = pd.to_numeric(port["Units"], errors="coerce").fillna(0)

    # Ground truth for "how many units are actually held today" - see the
    # reconciliation note above.
    units_now_map = (
        port[port["Units"] > 0].groupby(["Person", "Scheme Name"])["Units"].sum().to_dict()
    )
    category_map = (
        port.dropna(subset=["Scheme Name"])
        .drop_duplicates(subset=["Person", "Scheme Name"])
        .set_index(["Person", "Scheme Name"])["Category"]
        .to_dict()
        if "Category" in port
        else {}
    )

    scheme_codes = read_scheme_code_map()
    nav_history = read_nav_history()

    start_month = txns["Date"].min().to_period("M")
    end_month = pd.Timestamp.now().to_period("M")
    if start_month > end_month:
        return empty
    checkpoints = pd.period_range(start_month, end_month, freq="M")
    checkpoint_dates = [period.end_time.normalize() for period in checkpoints]
    checkpoint_labels = [period.strftime("%b-%Y") for period in checkpoints]

    by_person = {}
    by_fund = {}
    by_category = {}
    unmatched = set()

    # Every currently-held (person, scheme) pair, plus any pair that shows
    # up in the transaction log even if fully redeemed since (so a
    # redemption still shows a taper down to zero rather than vanishing).
    all_pairs = set(units_now_map) | set(txns.groupby(["Person", "Scheme Name"]).groups.keys())

    for person, scheme in all_pairs:
        code = scheme_codes.get(str(scheme).strip())
        series = nav_history.get(code) if code else None
        if not series:
            unmatched.add(str(scheme).strip())
            continue

        units_now = float(units_now_map.get((person, scheme), 0.0))
        group = txns[(txns["Person"] == person) & (txns["Scheme Name"] == scheme)]
        # MF Central's own export is inconsistent about Category casing -
        # even within the same person's CAS file, some rows say "EQUITY"
        # and others "Equity" for the same category. Uppercased so both
        # collapse into one series instead of splitting the legend/chart in
        # two ("EQUITY" and "Equity" as separate lines).
        category = str(category_map.get((person, scheme)) or "Other").strip().upper() or "OTHER"
        fund_key = shorten_scheme_name(str(scheme))

        if not group.empty:
            ordered = group.sort_values("Date")
            cumulative_units = ordered["Units"].cumsum()
            traded_total = float(cumulative_units.iloc[-1])
            offset = units_now - traded_total
            dated_units = list(zip(ordered["Date"], cumulative_units + offset))
        elif units_now > 0:
            dated_units = [(checkpoint_dates[-1], units_now)]
        else:
            continue

        values = []
        for checkpoint in checkpoint_dates:
            units_held = None
            for when, units in dated_units:
                if when > checkpoint:
                    break
                units_held = float(units)
            if units_held is None or units_held <= 0:
                values.append(None)
                continue
            nav_point = value_on_or_before(series, checkpoint)
            values.append(round(units_held * nav_point[1], 2) if nav_point else None)

        def _accumulate(store, key):
            existing = store.setdefault(key, [0.0] * len(checkpoint_dates))
            for index, value in enumerate(values):
                if value is not None:
                    existing[index] += value

        _accumulate(by_person, str(person))
        _accumulate(by_fund, fund_key)
        _accumulate(by_category, category)

    if not by_person:
        return empty

    def _round_series(store):
        return {key: [round(v, 2) for v in series] for key, series in store.items()}

    return {
        "checkpoints": checkpoint_labels,
        "byPerson": _round_series(by_person),
        "byFund": _round_series(by_fund),
        "byCategory": _round_series(by_category),
        "unmatchedFunds": sorted(unmatched),
    }


def read_live_gold_price():
    """Read MFC/Live Gold Price.xlsx (written by update_gold_price.py).

    Returns {"Gold": {"pricePerGram": float, "asOf": str}, "Silver": {...}} or
    None when the file is absent/unreadable.
    """
    if not MFC_LIVE_GOLD_PRICE_FILE.exists():
        return None
    try:
        frame = pd.read_excel(MFC_LIVE_GOLD_PRICE_FILE)
    except Exception as exc:
        # File exists but can't be parsed as Excel - most likely
        # update_gold_price.py's save() was interrupted mid-write (e.g. the
        # file was open elsewhere, or the run was killed/lost network
        # partway). Flag this distinctly from "file missing" so it isn't
        # mistaken for a first-run/no-data situation - the Gold row will
        # silently fall back to its sheet value (often 0) otherwise.
        print(
            f"[wealth] {MFC_LIVE_GOLD_PRICE_FILE.name} exists but could not be read ({exc}) - "
            f"it may be corrupted from an interrupted 'Update Gold Price.bat' run. Close the file "
            f"if it's open in Excel, then re-run 'Update Gold Price.bat' to regenerate it."
        )
        return None
    frame.columns = frame.columns.astype(str).str.strip()
    if "Metal" not in frame or "Price Per Gram (INR)" not in frame:
        return None

    prices = {}
    for _, row in frame.iterrows():
        metal = str(row.get("Metal") or "").strip()
        price = pd.to_numeric(row.get("Price Per Gram (INR)"), errors="coerce")
        if not metal or pd.isna(price) or float(price) <= 0:
            continue
        prices[metal] = {
            "pricePerGram": float(price),
            "asOf": str(row.get("Fetched At") or ""),
        }
    return prices or None


_WEIGHT_GRAMS_RE = re.compile(r"([\d.]+)\s*(gram|grams|gm|g)\b", re.IGNORECASE)
_KARAT_RE = re.compile(r"([\d.]+)\s*(karat|kt|k)\b", re.IGNORECASE)


def parse_weight_grams(value):
    """Parse a weight cell like '200 gram' / '200g' / 200 into grams (float),
    or None if it can't be interpreted."""
    if value is None or (isinstance(value, float) and pd.isna(value)):
        return None
    text = str(value).strip()
    if not text:
        return None
    match = _WEIGHT_GRAMS_RE.search(text)
    if match:
        return float(match.group(1))
    # Bare number, assume grams.
    numeric = pd.to_numeric(text, errors="coerce")
    return None if pd.isna(numeric) else float(numeric)


def parse_karat(value):
    """Parse a purity cell like '24 Karat' / '22K' / 24 into a karat number
    (float), or None if it can't be interpreted."""
    if value is None or (isinstance(value, float) and pd.isna(value)):
        return None
    text = str(value).strip()
    if not text:
        return None
    match = _KARAT_RE.search(text)
    if match:
        return float(match.group(1))
    numeric = pd.to_numeric(text, errors="coerce")
    return None if pd.isna(numeric) else float(numeric)


def parse_purity_fraction(value):
    """Parse a purity cell into a 0-1 fraction, accepting either gold's karat
    convention ('24 Karat', '22K', or a bare number <= 24, out of 24) or
    silver/general fineness convention (a bare number > 24, e.g. 925 or 999,
    parts per 1000). Live Gold Price.xlsx's per-gram prices are already on a
    24K/999-fine basis, so multiplying by this fraction converts to the
    item's actual purity. Returns None if unparseable."""
    if value is None or (isinstance(value, float) and pd.isna(value)):
        return None
    text = str(value).strip()
    if not text:
        return None
    match = _KARAT_RE.search(text)
    if match:
        return float(match.group(1)) / 24.0
    numeric = pd.to_numeric(text, errors="coerce")
    if pd.isna(numeric):
        return None
    numeric = float(numeric)
    return numeric / 1000.0 if numeric > 24 else numeric / 24.0


def read_jewellery_details():
    """Read the 'Jewellery Details' sheet (Type, Weight (gm), Karat) from
    EXCEL_FILE, used to auto-compute Gold Set/Silver Set values in the
    Jewellery sheet. Returns an empty DataFrame if the sheet doesn't exist
    yet or can't be read."""
    try:
        frame = pd.read_excel(EXCEL_FILE, sheet_name=JEWELLERY_DETAILS_SHEET)
    except (ValueError, KeyError, FileNotFoundError):
        return pd.DataFrame()
    except Exception:
        return pd.DataFrame()
    frame.columns = frame.columns.astype(str).str.strip()
    return frame


_ULIP_FILENAME_RE = re.compile(r"^(\d+)_\d{2}-\d{2}-\d{4}-(\d{2}-\d{2}-\d{4})\.pdf$", re.IGNORECASE)
_ULIP_START_DATE_RE = re.compile(r"Policy Start Date\s+(\d{2}-\w{3}-\d{4})")
_ULIP_TXN_DATE_RE = re.compile(r"^(\d{2}-\w{3}-\d{4})\b")


def read_ulip_statements():
    """Parse every ICICI Prudential ULIP consolidated statement PDF in
    ULIP_DIR (filename pattern '<policyNumber>_<fromDDMMYYYY>-<toDDMMYYYY>.pdf'
    - dropped in periodically, e.g. once per financial year).

    For each policy number, keeps the fund value/start date from only the
    statement with the latest 'to' date (the statement's 'as on' date, which
    the filename's end date always matches) - but scans EVERY statement's
    fund-wise transaction tables for "Surrender" (partial/full withdrawal)
    lines, since each yearly statement only covers its own period and
    withdrawals need to be captured wherever they fall, not just in the
    latest file. Multiple transaction lines on the same date (a surrender
    can draw from more than one fund) are summed together.

    Returns {policy_number: {"fundValue": float, "asOf": "DD-MM-YYYY",
    "startDate": pd.Timestamp, "withdrawals": [(pd.Timestamp, float), ...]}},
    or {} if the folder/files aren't present or unreadable. Requires the
    `pdfplumber` package (same as the credit card PDF reader).
    """
    if not ULIP_DIR.exists():
        return {}
    try:
        import pdfplumber
    except ImportError:
        print("[wealth] pdfplumber not installed, cannot read ICICI Pru ULIP statements")
        return {}

    latest_by_policy = {}
    withdrawals_by_policy = {}  # policy_number -> {date: total_amount}
    # Real premium payment dates, derived from each statement's "Allocated
    # Premium" transactions (netted against same-date "Reversal" lines for
    # bounced/cancelled payment attempts, which otherwise look identical and
    # would double-count). Used only to correct the *dates* in the user's
    # "ULIP Premium paid dates.xlsx" ledger - not the amounts, since
    # "Allocated Premium" is net of a premium allocation charge (per ICICI's
    # own statement glossary) and understates the actual gross premium paid
    # for at least one product (10000001).
    premium_net_by_policy = {}  # policy_number -> {date: net_amount}

    pdf_cache = _load_parse_cache(ULIP_PDF_CACHE_FILE)

    # Recursive glob so statements can live either directly in ULIP_DIR or in
    # per-policy subfolders (e.g. "ICICI Pru ULIP/10000001/..."); the policy
    # number is parsed from the filename itself either way, so the folder
    # layout is just for the user's own organisation, not load-bearing here.
    for file_path in sorted(ULIP_DIR.glob("**/*.pdf")):
        match = _ULIP_FILENAME_RE.match(file_path.name)
        if not match:
            print(f"[wealth] Skipping ULIP file with unrecognised name: {file_path.name}")
            continue
        policy_number, as_of_str = match.group(1), match.group(2)
        as_of_date = pd.to_datetime(as_of_str, format="%d-%m-%Y", errors="coerce")
        if pd.isna(as_of_date):
            continue

        try:
            page_texts = cached_parse(pdf_cache, file_path, _read_pdf_pages)
        except Exception as exc:
            print(f"[wealth] Could not read ULIP statement {file_path.name}: {exc}")
            continue

        # Withdrawals: scan every page of every statement (not just the
        # latest per policy) - each yearly file only covers its own period.
        policy_withdrawals = withdrawals_by_policy.setdefault(policy_number, {})
        for page_text in page_texts:
            for line in page_text.splitlines():
                if "Surrender" not in line:
                    continue
                date_match = _ULIP_TXN_DATE_RE.match(line.strip())
                if not date_match:
                    continue
                txn_date = pd.to_datetime(date_match.group(1), format="%d-%b-%Y", errors="coerce")
                amounts = re.findall(r"-?[\d,]+\.\d{2}", line)
                if pd.isna(txn_date) or not amounts:
                    continue
                amount = abs(pd.to_numeric(amounts[-1].replace(",", ""), errors="coerce"))
                if pd.isna(amount):
                    continue
                policy_withdrawals[txn_date] = policy_withdrawals.get(txn_date, 0.0) + float(amount)

        # Real premium payment dates: "Allocated Premium" lines, netted
        # against same-date "Reversal" lines (a reversal exactly cancels a
        # bounced/cancelled allocation attempt with an equal-and-opposite
        # amount on the same date, so summing both leaves 0 for cancelled
        # attempts and the true amount for real ones).
        policy_premium_net = premium_net_by_policy.setdefault(policy_number, {})
        for page_text in page_texts:
            for line in page_text.splitlines():
                if "Allocated Premium" not in line and "Reversal" not in line:
                    continue
                date_match = _ULIP_TXN_DATE_RE.match(line.strip())
                if not date_match:
                    continue
                txn_date = pd.to_datetime(date_match.group(1), format="%d-%b-%Y", errors="coerce")
                amounts = re.findall(r"-?[\d,]+\.\d{2}", line)
                if pd.isna(txn_date) or not amounts:
                    continue
                amount = pd.to_numeric(amounts[-1].replace(",", ""), errors="coerce")
                if pd.isna(amount):
                    continue
                policy_premium_net[txn_date] = policy_premium_net.get(txn_date, 0.0) + float(amount)

        # Fund value / start date: only need these from the latest statement.
        existing = latest_by_policy.get(policy_number)
        if existing and existing["asOfDate"] >= as_of_date:
            continue

        text = page_texts[0] if page_texts else ""
        lines = text.splitlines()
        summary_idx = next((i for i, l in enumerate(lines) if "Your Investment Summary" in l), None)
        fund_value = None
        if summary_idx is not None:
            for line in lines[summary_idx:summary_idx + 8]:
                tokens = re.findall(r"[\d,]+\.\d{2}|\b0\b|[\d,]{4,}", line)
                if len(tokens) >= 5:
                    fund_value = pd.to_numeric(tokens[-1].replace(",", ""), errors="coerce")
        if fund_value is None or pd.isna(fund_value):
            print(f"[wealth] Could not locate fund value in ULIP statement {file_path.name} - skipped.")
            continue

        start_match = _ULIP_START_DATE_RE.search(text)
        start_date = pd.to_datetime(start_match.group(1), format="%d-%b-%Y", errors="coerce") if start_match else None

        latest_by_policy[policy_number] = {
            "fundValue": float(fund_value),
            "asOf": as_of_str,
            "asOfDate": as_of_date,
            "startDate": start_date,
        }

    # Threshold filters out near-zero noise (rounding) without filtering out
    # any real premium, which are always large (tens of thousands+).
    PREMIUM_NET_THRESHOLD = 1000.0
    for policy_number, info in latest_by_policy.items():
        withdrawals = sorted(withdrawals_by_policy.get(policy_number, {}).items())
        info["withdrawals"] = withdrawals
        premium_events = sorted(
            (date, net) for date, net in premium_net_by_policy.get(policy_number, {}).items()
            if net > PREMIUM_NET_THRESHOLD
        )
        info["premiumEvents"] = premium_events

    _save_parse_cache(ULIP_PDF_CACHE_FILE, pdf_cache)
    return latest_by_policy


def read_ulip_premium_payments(ulip_statements=None):
    """Read ICICI Pru ULIP/ULIP Premium paid dates.xlsx (ULIP Policy No.,
    Premium amount, Date). Returns {policy_number: [(pd.Timestamp, float), ...]}
    or {} if the file is absent/unreadable.

    Corrected against each policy's real "Allocated Premium" transactions
    from the statements (`info["premiumEvents"]`, from read_ulip_statements(),
    already netted against same-date "Reversal" lines for bounced/cancelled
    payment attempts). Three cases, per policy:

    1. Real total matches the Excel total (within 1%): use the statements'
       own dates AND amounts directly - fully statement-sourced, no manual
       data needed at all. This is safe here because "Allocated Premium" is
       net of a premium allocation charge (per ICICI's own statement
       glossary) that happens to be ~0% for this product/policy.
    2. Totals don't match (a real allocation charge exists, as verified for
       policy 10000001 - a real ~4% gap) but the *count* of real payment
       dates matches the Excel row count: keep the Excel amounts (the true
       gross premium paid) but correct the dates to the real ones.
    3. Neither matches: keep the Excel row as-is and print a note, since
       there's no reliable way to line up which real event corresponds to
       which Excel row (e.g. a policy paid half-yearly for some years but
       the Excel only has one annual total row per year).
    """
    if not ULIP_PREMIUM_FILE.exists():
        return {}
    try:
        frame = pd.read_excel(ULIP_PREMIUM_FILE)
    except Exception:
        return {}
    frame.columns = frame.columns.astype(str).str.strip()
    if "ULIP Policy No." not in frame or "Premium amount" not in frame or "Date" not in frame:
        return {}

    payments = {}
    for _, row in frame.iterrows():
        # Excel numeric columns come back as float64 (e.g. 10000002.0) - cast
        # through int first so this matches the plain-digit-string policy
        # numbers parsed from statement filenames (e.g. "10000002").
        policy_raw = pd.to_numeric(row.get("ULIP Policy No."), errors="coerce")
        policy_number = str(int(policy_raw)) if pd.notna(policy_raw) else ""
        amount = pd.to_numeric(row.get("Premium amount"), errors="coerce")
        date = pd.to_datetime(row.get("Date"), errors="coerce")
        if not policy_number or pd.isna(amount) or pd.isna(date):
            continue
        payments.setdefault(policy_number, []).append((date, float(amount)))

    PREMIUM_TOTAL_TOLERANCE = 0.01  # 1%
    for policy_number, rows in payments.items():
        rows.sort(key=lambda pair: pair[0])
        real_events = (ulip_statements or {}).get(policy_number, {}).get("premiumEvents") or []
        if not real_events:
            continue

        excel_total = sum(amount for _, amount in rows)
        real_total = sum(amount for _, amount in real_events)
        if excel_total > 0 and abs(real_total - excel_total) / excel_total <= PREMIUM_TOTAL_TOLERANCE:
            # Routine case - the statements agree with the Excel file within
            # tolerance, so the real dates/amounts are used silently. Only
            # the two branches below (a real mismatch) are worth a console
            # line; printing this expected case on every single run was
            # just noise.
            payments[policy_number] = list(real_events)
        elif len(real_events) == len(rows):
            payments[policy_number] = [
                (real_date, amount) for (real_date, _), (_, amount) in zip(real_events, rows)
            ]
            print(
                f"[wealth] ULIP policy {policy_number}: real premium total (Rs {real_total:,.0f}) differs "
                f"from ULIP Premium paid dates.xlsx (Rs {excel_total:,.0f}) by more than "
                f"{PREMIUM_TOTAL_TOLERANCE:.0%} (likely a premium allocation charge), so the Excel "
                f"amounts were kept - only the {len(real_events)} date(s) were corrected to match the "
                "statements."
            )
        else:
            print(
                f"[wealth] ULIP policy {policy_number}: found {len(real_events)} real premium payment "
                f"date(s) in the statements (total Rs {real_total:,.0f}) but {len(rows)} row(s) in "
                f"ULIP Premium paid dates.xlsx (total Rs {excel_total:,.0f}) - neither the totals nor "
                "the counts line up cleanly, so the Excel file was kept as-is for this policy. Review "
                "both sources if this is unexpected."
            )
    return payments


def compute_ulip_xirr(ulip_statements, premium_payments):
    """Compute money-weighted XIRR per ULIP policy (and combined across all
    policies) from premium payment dates/amounts (outflows), any partial
    surrender withdrawals found in the statements (inflows), and the latest
    statement's fund value as a terminal inflow (as if redeemed today).
    Returns {policy_number: xirr_or_None}, with an extra "combined" key.
    Uses the existing xirr() helper (bisection on NPV, investor sign
    convention: outflows negative, inflows positive)."""
    results = {}
    combined_flows = []
    for policy_number, info in ulip_statements.items():
        flows = []
        for date, amount in premium_payments.get(policy_number, []):
            flows.append((date, -amount))
        for date, amount in info.get("withdrawals", []):
            flows.append((date, amount))
        if info.get("asOfDate") is not None and info.get("fundValue") is not None:
            flows.append((info["asOfDate"], info["fundValue"]))
        results[policy_number] = xirr(flows)
        combined_flows.extend(flows)
    results["combined"] = xirr(combined_flows)
    return results


# Underlying ULIP fund names are consistent, short strings (confirmed across
# all three policies' statements) - categorised for the allocation view.
# Unrecognised fund names fall back to "Other" rather than raising, so a new
# fund appearing in a future statement doesn't break the dashboard build.
_ULIP_FUND_CATEGORY = {
    "MONEY MARKET FUND": "Debt",
    "INCOME FUND": "Debt",
    "MULTI CAP BAL FUND": "Balanced",
    "MULTI CAP GWTH FUND": "Equity",
    "OPPORTUNITIES FUND": "Equity",
    "MAXIMISER FUND": "Equity",
    "FOCUS 50 FUND": "Equity",
    "MAXIMISE INDIA FUND": "Equity",
}

_ULIP_FUND_HEADER_RE = re.compile(r"TRANSACTION SUMMARY FOR (.+?) FUND")
_ULIP_TXN_LINE_RE = re.compile(
    r"^(\d{2}-\w{3}-\d{4})\s+(.+?)\s+(-?[\d,]+\.\d{2})\s+(-?[\d,]+\.\d{2})\s+(-?[\d,]+\.\d{2})\s*$"
)
# GST/Mortality/other charge line items are deducted without their own date
# in the statement (they sit right before the period's Closing Balance line)
# - matched separately and attributed to the statement's own 'as on' date.
# Matched structurally (any undated "Description Units NAV Amount" line
# inside a fund's transaction block) rather than by keyword - older
# pre-GST-era statements (before Jul-2017) use charge names like "Service
# Tax" and "Swachh Bharat Cess" instead of GST, which a GST/Charge-only
# keyword match would silently drop.
_ULIP_CHARGE_LINE_RE = re.compile(
    r"^([A-Za-z][\w\s\-/]*?)\s+(-?[\d,]+\.\d{2})\s+(-?[\d,]+\.\d{2})\s+(-?[\d,]+\.\d{2})\s*$"
)


def _ulip_find(text, pattern):
    match = re.search(pattern, text, re.MULTILINE)
    return match.group(1).strip() if match else None


def _ulip_iso_date(value, fmt="%d-%b-%Y"):
    parsed = pd.to_datetime(value, format=fmt, errors="coerce") if value else pd.NaT
    return parsed.strftime("%Y-%m-%d") if pd.notna(parsed) else None


def _ulip_sum_assured(lines):
    """Sum Assured / Insurance Cover sits a couple of lines after the
    'Policy Insurance Cover:' label, but the two-column header layout means
    pdfplumber interleaves the address block in between - so instead of a
    fixed offset, scan a few lines after the label for the first one that's
    purely a comma-formatted number."""
    for i, line in enumerate(lines):
        if "Insurance Cover" not in line:
            continue
        for candidate in lines[i + 1:i + 7]:
            stripped = candidate.strip()
            if re.match(r"^[\d,]+$", stripped):
                value = pd.to_numeric(stripped.replace(",", ""), errors="coerce")
                if pd.notna(value):
                    return float(value)
    return None


def build_ulip_payload():
    """Build the fuller ULIP Details dashboard: policy summaries, fund-wise
    current allocation (from each policy's latest statement), a fund-value
    trend across every statement on file, a full transaction log, and a
    charges breakdown - all parsed from ICICI Pru ULIP/*.pdf.

    Reuses read_ulip_statements() / read_ulip_premium_payments() /
    compute_ulip_xirr() for the fund value and XIRR figures already used by
    the Current Value automation, and does a second parsing pass over the
    same files for the richer per-fund and transaction-level detail this
    dashboard needs. Returns None if the folder/files aren't present.
    """
    if not ULIP_DIR.exists():
        return None
    try:
        import pdfplumber
    except ImportError:
        print("[ulip] pdfplumber not installed, cannot build the ULIP dashboard")
        return None

    ulip_statements = read_ulip_statements()
    if not ulip_statements:
        return None
    premium_payments = read_ulip_premium_payments(ulip_statements)
    xirr_by_policy = compute_ulip_xirr(ulip_statements, premium_payments)

    policy_meta = {}
    trend_by_policy_date = {}  # policy_number -> {as_of_date: fund_value}
    holdings = []
    transactions = []
    # NAV observed for each fund on every dated line across every statement
    # on file (transactions, charges, and Opening/Closing Balance rows),
    # pooled across policies since the same insurer fund (e.g. "MONEY MARKET
    # FUND") is shared across policies. Used to derive an "own CAGR" per fund
    # purely from statement data already on hand - no external NAV source
    # exists for these insurer-internal funds (they aren't AMFI-registered
    # mutual fund schemes, so update_mf_navs.py's AMFI/mfapi.in fetch can't
    # reach them). The span covered is only as long as the statements on
    # file, so this isn't a guaranteed trailing-5-year figure until earlier
    # years' statements are added.
    fund_nav_history = {}  # fund name -> [(date, nav), ...]

    all_files = [
        (file_path, match.group(1), match.group(2))
        for file_path in sorted(ULIP_DIR.glob("**/*.pdf"))
        for match in [_ULIP_FILENAME_RE.match(file_path.name)]
        if match
    ]
    # Determine each policy's single latest statement file up front (by
    # filename date) so holdings are only pulled from the true latest file,
    # not every file that looked "latest so far" during a chronological
    # scan - every file in a monotonically dated sequence looks latest at
    # the moment it's reached, which silently 4x-counted holdings before
    # this was split into its own pass.
    latest_file_by_policy = {}
    for file_path, policy_number, as_of_str in all_files:
        as_of_date = pd.to_datetime(as_of_str, format="%d-%m-%Y", errors="coerce")
        if pd.isna(as_of_date):
            continue
        current = latest_file_by_policy.get(policy_number)
        if current is None or as_of_date > current[1]:
            latest_file_by_policy[policy_number] = (file_path, as_of_date)

    # Shares its cache file with read_ulip_statements() - by the time this
    # runs (later in the same build), that earlier pass has already primed
    # the cache with every file's page text, so this loop hits the cache for
    # every file except ones added since the process started.
    pdf_cache = _load_parse_cache(ULIP_PDF_CACHE_FILE)

    for file_path, policy_number, as_of_str in all_files:
        as_of_date = pd.to_datetime(as_of_str, format="%d-%m-%Y", errors="coerce")
        if pd.isna(as_of_date):
            continue

        try:
            page_texts = cached_parse(pdf_cache, file_path, _read_pdf_pages)
        except Exception as exc:
            print(f"[ulip] Could not read {file_path.name}: {exc}")
            continue
        full_text = "\n".join(page_texts)
        first_page_lines = page_texts[0].splitlines() if page_texts else []

        # This statement's own fund value (every file contributes one trend
        # point - not just the latest, since each yearly file has a distinct
        # 'as on' date).
        summary_idx = next((i for i, l in enumerate(first_page_lines) if "Your Investment Summary" in l), None)
        this_fund_value = None
        if summary_idx is not None:
            for line in first_page_lines[summary_idx:summary_idx + 8]:
                tokens = re.findall(r"[\d,]+\.\d{2}|\b0\b|[\d,]{4,}", line)
                if len(tokens) >= 5:
                    this_fund_value = pd.to_numeric(tokens[-1].replace(",", ""), errors="coerce")
        if this_fund_value is not None and pd.notna(this_fund_value):
            trend_by_policy_date.setdefault(policy_number, {})[as_of_date] = float(this_fund_value)

        is_latest = latest_file_by_policy.get(policy_number, (None,))[0] == file_path
        if is_latest:
            info = ulip_statements.get(policy_number, {})
            policy_meta[policy_number] = {
                "policyNumber": policy_number,
                "policyName": _ulip_find(full_text, r"^Policy Name\s+(.+)$"),
                "insured": _ulip_find(full_text, r"^Name of Person Insured\s+(.+)$"),
                "status": _ulip_find(full_text, r"^Policy Status\s+(.+)$"),
                "paymentFrequency": _ulip_find(full_text, r"^Payment Frequency\s+(.+)$"),
                "premiumTerm": _ulip_find(full_text, r"^Premium Payment Term\s+(.+)$"),
                "startDate": _ulip_iso_date(_ulip_find(full_text, r"^Policy Start Date\s+(\d{2}-\w{3}-\d{4})$")),
                "endDate": _ulip_iso_date(_ulip_find(full_text, r"^Policy End Date\s+(\d{2}-\w{3}-\d{4})$")),
                "nextPremiumDue": _ulip_iso_date(_ulip_find(full_text, r"^Next Premium Due On\s+(\d{2}-\w{3}-\d{4})$")),
                "sumAssured": _ulip_sum_assured(full_text.splitlines()),
                "fundValue": info.get("fundValue"),
                "asOf": _ulip_iso_date(as_of_str, fmt="%d-%m-%Y"),
                "xirr": xirr_by_policy.get(policy_number),
            }

        # Transaction log + fund-wise current holdings: scan every fund's
        # "TRANSACTION SUMMARY FOR ... FUND" block on every page of every
        # statement (each yearly file covers a distinct, non-overlapping
        # period, so there's no double-counting across files).
        current_fund = None
        for page_text in page_texts:
            for line in page_text.splitlines():
                header_match = _ULIP_FUND_HEADER_RE.search(line)
                if header_match:
                    current_fund = header_match.group(1).strip() + " FUND"
                    continue
                if current_fund is None:
                    continue

                stripped_line = line.strip()
                txn_match = _ULIP_TXN_LINE_RE.match(stripped_line)
                if not txn_match:
                    # GST/Mortality/other charge lines have no date of their
                    # own (they sit right before the period's Closing
                    # Balance) - attribute them to the statement's 'as on'
                    # date instead.
                    charge_match = _ULIP_CHARGE_LINE_RE.match(stripped_line)
                    if charge_match:
                        description, units_str, nav_str, amount_str = charge_match.groups()
                        description = description.strip()
                        units = pd.to_numeric(units_str.replace(",", ""), errors="coerce")
                        nav = pd.to_numeric(nav_str.replace(",", ""), errors="coerce")
                        amount = pd.to_numeric(amount_str.replace(",", ""), errors="coerce")
                        if pd.notna(nav) and float(nav) > 0:
                            fund_nav_history.setdefault(current_fund, []).append((as_of_date, float(nav)))
                        transactions.append({
                            "Date": as_of_date.strftime("%Y-%m-%d"),
                            "Policy": policy_number,
                            "Fund": current_fund,
                            "Description": description,
                            "Units": float(units) if pd.notna(units) else 0.0,
                            "NAV": float(nav) if pd.notna(nav) else 0.0,
                            "Amount": float(amount) if pd.notna(amount) else 0.0,
                            "Category": "Charge",
                        })
                    continue
                date_str, description, units_str, nav_str, amount_str = txn_match.groups()
                description = description.strip()
                txn_date = pd.to_datetime(date_str, format="%d-%b-%Y", errors="coerce")
                if pd.isna(txn_date):
                    continue
                units = pd.to_numeric(units_str.replace(",", ""), errors="coerce")
                nav = pd.to_numeric(nav_str.replace(",", ""), errors="coerce")
                amount = pd.to_numeric(amount_str.replace(",", ""), errors="coerce")
                if pd.notna(nav) and float(nav) > 0:
                    fund_nav_history.setdefault(current_fund, []).append((txn_date, float(nav)))

                if description in ("Opening Balance", "Closing Balance"):
                    if description == "Closing Balance" and is_latest:
                        holdings.append({
                            "Policy": policy_number,
                            "Fund": current_fund,
                            "Category": _ULIP_FUND_CATEGORY.get(current_fund, "Other"),
                            "Units": float(units) if pd.notna(units) else 0.0,
                            "NAV": float(nav) if pd.notna(nav) else 0.0,
                            "Value": float(amount) if pd.notna(amount) else 0.0,
                        })
                    continue

                is_charge = any(kw in description for kw in ("GST", "Charge", "Tax", "Cess"))
                transactions.append({
                    "Date": txn_date.strftime("%Y-%m-%d"),
                    "Policy": policy_number,
                    "Fund": current_fund,
                    "Description": description,
                    "Units": float(units) if pd.notna(units) else 0.0,
                    "NAV": float(nav) if pd.notna(nav) else 0.0,
                    "Amount": float(amount) if pd.notna(amount) else 0.0,
                    "Category": "Charge" if is_charge else "Activity",
                })

    if not policy_meta:
        return None

    # Per-policy premium/withdrawal/charge totals, so the dashboard can show
    # correct KPI figures when filtered down to a single policy without
    # needing to re-derive them from raw premium/withdrawal data in JS.
    for pn, meta in policy_meta.items():
        meta["premiumsPaid"] = sum(amount for _, amount in premium_payments.get(pn, []))
        meta["withdrawn"] = sum(
            amount for _, amount in ulip_statements.get(pn, {}).get("withdrawals", [])
        )
        meta["charges"] = sum(
            abs(t["Amount"]) for t in transactions if t["Category"] == "Charge" and t["Policy"] == pn
        )

    _save_parse_cache(ULIP_PDF_CACHE_FILE, pdf_cache)

    # "Own CAGR" per fund, computed purely from the NAV values already
    # embedded in the statements on file (earliest vs. latest observed NAV
    # for that fund, across every policy that holds it). This is NOT
    # necessarily a trailing-5-year figure - it's bounded by whatever
    # statement history is on file, which is currently ~FY23-24 onward for
    # all three policies even though the oldest started in 2015. Uploading
    # earlier years' statements (if available) would extend the span and
    # make this a more meaningful long-run CAGR.
    MIN_CAGR_SPAN_YEARS = 0.4
    fund_own_cagr = {}
    for fund_name, points in fund_nav_history.items():
        points = sorted(points)
        earliest_date, earliest_nav = points[0]
        latest_date, latest_nav = points[-1]
        span_years = (latest_date - earliest_date).days / 365.25
        if span_years < MIN_CAGR_SPAN_YEARS or earliest_nav <= 0:
            continue
        cagr = (latest_nav / earliest_nav) ** (1 / span_years) - 1
        fund_own_cagr[fund_name] = {
            "cagr": round(cagr, 6),
            "since": earliest_date.strftime("%Y-%m-%d"),
            "asOf": latest_date.strftime("%Y-%m-%d"),
            "years": round(span_years, 2),
        }

    all_dates = sorted({d for dates in trend_by_policy_date.values() for d in dates})
    policy_numbers = sorted(policy_meta.keys())
    trend_rows = []
    # Policies' statement "as of" dates rarely line up exactly (each policy's
    # own yearly statement has its own period-end date), so summing only the
    # policies with a data point on that *exact* date understates Total on
    # every date except the few where all policies happen to coincide -
    # producing an artificial dip/spike in the combined line. Forward-fill
    # each policy's last known value across the shared date axis instead, so
    # Total always reflects each policy's latest reported value as of that
    # date.
    last_known = {}
    for d in all_dates:
        row = {"Date": d.strftime("%Y-%m-%d")}
        total = 0.0
        for pn in policy_numbers:
            value = trend_by_policy_date.get(pn, {}).get(d)
            if value is not None:
                last_known[pn] = value
            carried = last_known.get(pn)
            if carried is not None:
                row[pn] = carried
                total += carried
        row["Total"] = total
        trend_rows.append(row)

    # Withdrawal events for the Fund Value Trend chart - already parsed once
    # per policy by read_ulip_statements() (policy_number -> "withdrawals":
    # [(date, amount), ...]), just reshaped here for the front end.
    withdrawal_events = []
    for policy_number, info in ulip_statements.items():
        for date, amount in info.get("withdrawals", []):
            withdrawal_events.append({
                "policyNumber": policy_number,
                "date": date.strftime("%Y-%m-%d"),
                "amount": float(amount),
            })
    withdrawal_events.sort(key=lambda event: event["date"])

    total_fund_value = sum(m["fundValue"] or 0 for m in policy_meta.values())
    total_premiums_paid = sum(m["premiumsPaid"] for m in policy_meta.values())
    total_withdrawn = sum(m["withdrawn"] for m in policy_meta.values())
    total_charges = sum(m["charges"] for m in policy_meta.values())
    total_sum_assured = sum(m["sumAssured"] or 0 for m in policy_meta.values())

    summary = {
        "totalFundValue": total_fund_value,
        "totalPremiumsPaid": total_premiums_paid,
        "totalWithdrawn": total_withdrawn,
        "totalCharges": total_charges,
        "totalSumAssured": total_sum_assured,
        "combinedXirr": xirr_by_policy.get("combined"),
        "policyCount": len(policy_meta),
    }

    return {
        "summary": summary,
        "policies": list(policy_meta.values()),
        "holdings": holdings,
        "trend": trend_rows,
        "transactions": transactions,
        "fundOwnCagr": fund_own_cagr,
        "withdrawals": withdrawal_events,
        "colours": CHART_COLOURS,
        "sourceFolder": ULIP_DIR.name,
    }


INVESTMENT_TREND_START = pd.Timestamp("2020-01-01")


def build_investment_trend(mfc_payload, ulip_payload):
    """Real, computed replacement for the Wealth dashboard's "Investment
    Trend of Mutual Funds & ULIP" chart, which used to read hand-typed
    KARVY/CAMS/ICICIPRU columns from the Excel Trend sheet. Combines two
    already-computed series instead of asking the user to keep either
    updated by hand:

      - Mutual Funds: genuinely monthly, reconstructed from the CAMS
        transaction log x historical NAV (mfc_payload["valueHistory"], see
        build_mf_value_history) - the same data behind the MFC dashboard's
        own "Portfolio Value Over Time" chart.
      - ULIP: only as fine-grained as the statements on file
        (ulip_payload["trend"], see build_ulip_payload) - ICICI issues one
        consolidated statement per policy per year, so this figure is held
        flat (forward-filled) between statement dates rather than
        interpolated, exactly like the ULIP dashboard's own "Fund Value
        Trend" chart already does. Expect a "staircase" shape here, not a
        smooth monthly line.

    Total is simply Mutual Funds + ULIP at each month-end. Starts at
    INVESTMENT_TREND_START (Jan-2020) - the earliest month the Mutual Fund
    reconstruction can support (see build_mf_value_history's docstring).
    Returns [] if there's no Mutual Fund value history to anchor the chart
    to (ULIP-only isn't a useful "Investment Trend of Mutual Funds & ULIP").
    """
    value_history = (mfc_payload or {}).get("valueHistory") or {}
    checkpoints = value_history.get("checkpoints") or []
    by_person = value_history.get("byPerson") or {}
    if not checkpoints:
        return []

    checkpoint_dates = [
        pd.to_datetime(label, format="%b-%Y") + pd.offsets.MonthEnd(0) for label in checkpoints
    ]

    ulip_points = sorted(
        (pd.to_datetime(row["Date"]), float(row.get("Total") or 0))
        for row in ((ulip_payload or {}).get("trend") or [])
    )

    def ulip_value_as_of(as_of_date):
        value = 0.0
        for point_date, point_value in ulip_points:
            if point_date > as_of_date:
                break
            value = point_value
        return value

    rows = []
    for checkpoint_index, date in enumerate(checkpoint_dates):
        if date < INVESTMENT_TREND_START:
            continue
        mf_value = sum(
            float(series[checkpoint_index])
            for series in by_person.values()
            if series[checkpoint_index] is not None
        )
        ulip_value = ulip_value_as_of(date)
        rows.append(
            {
                "Date": date.strftime("%Y-%m-%d"),
                "Mutual Funds": round(mf_value, 2),
                "ULIP": round(ulip_value, 2),
                "Total": round(mf_value + ulip_value, 2),
            }
        )
    return rows


def build_mfc_payload():
    portfolio_frames = []
    transaction_frames = []
    benchmark = pd.DataFrame()

    if MFC_BENCHMARK_FILE.exists():
        benchmark = pd.read_excel(MFC_BENCHMARK_FILE)
        benchmark.columns = benchmark.columns.astype(str).str.strip()
        for column in ["Benchmark 5Y Return %"]:
            if column in benchmark:
                benchmark[column] = pd.to_numeric(benchmark[column], errors="coerce").fillna(0)

    # CAS statements now live in MFC/CAS/ (moved 13-Jul-2026); fall back to
    # scanning MFC_DIR directly (minus the known non-CAS files) in case older
    # files are ever dropped at the top level again.
    cas_files = sorted(CAS_DIR.glob("*.xlsx")) if CAS_DIR.exists() else []
    if not cas_files:
        cas_files = [
            file_path
            for file_path in sorted(MFC_DIR.glob("*.xlsx"))
            if file_path.name.lower()
            not in {
                DEMAT_FILE.name.lower(),
                MFC_BENCHMARK_FILE.name.lower(),
                MFC_SCHEME_MAP_FILE.name.lower(),
                MFC_LIVE_NAV_FILE.name.lower(),
                MFC_LIVE_GOLD_PRICE_FILE.name.lower(),
            }
        ]

    for file_path in cas_files:
        # Excel lock files ("~$...") appear while a workbook is open - skip them.
        if file_path.name.startswith("~$"):
            continue
        person = read_report_name(file_path)

        portfolio = read_named_report_table(file_path, "Portfolio Details", "Scheme Name")
        if not portfolio.empty:
            portfolio["Person"] = person
            for column in ["Invested Value", "Current Value", "Returns", "Units"]:
                if column in portfolio:
                    portfolio[column] = pd.to_numeric(portfolio[column], errors="coerce").fillna(0)
            portfolio_frames.append(portfolio)

        transactions = read_named_report_table(file_path, "Transaction Details", "Scheme Name")
        if not transactions.empty:
            transactions["Person"] = person
            transactions["Date"] = pd.to_datetime(transactions["Date"], format="%d-%b-%Y", errors="coerce")
            for column in ["NAV", "Units", "Amount"]:
                if column in transactions:
                    transactions[column] = pd.to_numeric(transactions[column], errors="coerce").fillna(0)
            transactions = transactions[transactions["Amount"].abs() > 0].copy()
            transactions["Transaction Type"] = transactions.apply(
                lambda row: classify_transaction(row["Transaction Description"], row["Amount"]),
                axis=1,
            )
            transaction_frames.append(transactions)

    # One-time historical backfill: CAMS CAS PDFs covering 01-Jan-2020 to
    # 31-Dec-2022, supplementing (never replacing) the Excel-sourced
    # transactions above. Feeds Transaction Details only - portfolio_frames
    # is never touched here, since a CAS PDF's summary reflects current-day
    # holdings regardless of the requested date range and would double-count
    # value alongside the Excel CAS file. A light dedup check guards the
    # 31-Dec-2022/01-Jan-2023 boundary in case of any accidental overlap.
    cams_pdf_files = sorted(CAS_DIR.glob("*CAMS*.pdf")) if CAS_DIR.exists() else []
    if cams_pdf_files:
        pdf_cache = _load_parse_cache(CAMS_PDF_CACHE_FILE)

        def _txn_key(person, scheme_name, date_value, amount):
            date_key = date_value.strftime("%Y-%m-%d") if pd.notna(date_value) else ""
            return (
                str(person).strip().lower(),
                str(scheme_name).strip().lower(),
                date_key,
                round(float(amount or 0), 2),
            )

        existing_keys = set()
        for frame in transaction_frames:
            for _, row in frame.iterrows():
                existing_keys.add(_txn_key(row.get("Person", ""), row.get("Scheme Name", ""), row.get("Date"), row.get("Amount", 0)))

        for file_path in cams_pdf_files:
            name_match = re.match(r"CAS[_ ](.+?)[_ ]CAMS", file_path.stem, re.IGNORECASE)
            person = name_match.group(1).strip().title() if name_match else file_path.stem.split("_")[1].title()
            try:
                rows = read_cams_pdf_transactions(file_path, password=CAMS_PDF_PASSWORD, pdf_cache=pdf_cache)
            except Exception as exc:
                print(f"[cams-pdf] Could not parse {file_path.name}: {exc}")
                continue
            if not rows:
                continue
            cams = pd.DataFrame(rows)
            cams["Person"] = person
            cams["Date"] = pd.to_datetime(cams["Date"], format="%d-%b-%Y", errors="coerce")
            for column in ["NAV", "Units", "Amount"]:
                if column in cams:
                    cams[column] = pd.to_numeric(cams[column], errors="coerce").fillna(0)
            cams = cams[cams["Amount"].abs() > 0].copy()
            is_dup = cams.apply(
                lambda row: _txn_key(row["Person"], row["Scheme Name"], row["Date"], row["Amount"]) in existing_keys,
                axis=1,
            )
            dup_count = int(is_dup.sum())
            if dup_count:
                print(f"[cams-pdf] Skipped {dup_count} duplicate transaction(s) already present from {file_path.name}'s Excel counterpart.")
            cams = cams[~is_dup].copy()
            if cams.empty:
                continue
            cams["Transaction Type"] = cams.apply(
                lambda row: classify_transaction(row["Transaction Description"], row["Amount"]),
                axis=1,
            )
            transaction_frames.append(cams)

        _save_parse_cache(CAMS_PDF_CACHE_FILE, pdf_cache)

    portfolio = pd.concat(portfolio_frames, ignore_index=True) if portfolio_frames else pd.DataFrame()
    transactions = pd.concat(transaction_frames, ignore_index=True) if transaction_frames else pd.DataFrame()

    if not portfolio.empty and not transactions.empty:
        scheme_amc = (
            portfolio[["Person", "Scheme Name", "AMC Name"]]
            .dropna()
            .drop_duplicates(subset=["Person", "Scheme Name"])
        )
        transactions = transactions.merge(scheme_amc, on=["Person", "Scheme Name"], how="left")
        transactions["AMC Name"] = transactions["AMC Name"].fillna(transactions["Scheme Name"].astype(str).str.split(" - ").str[0])

    # Revalue holdings with live NAVs when update_mf_navs.py has been run.
    live_nav = read_live_nav_data()
    live_meta = {"available": False}
    fund_cagr5 = {}
    if live_nav and not portfolio.empty and "Units" in portfolio and "Current Value" in portfolio:
        revalued = 0
        skipped_mismatch = []
        for index, row in portfolio.iterrows():
            info = live_nav["schemes"].get(str(row["Scheme Name"]).strip())
            units = float(pd.to_numeric(row.get("Units"), errors="coerce") or 0)
            if not info or units <= 0:
                continue
            # Safety net: if the live NAV differs from the NAV implied by the
            # CAS itself (Current Value / Units) by more than 25%, the scheme
            # is almost certainly mapped to the wrong AMFI code - keep the
            # CAS value rather than distorting the dashboard.
            cas_value = float(pd.to_numeric(row.get("Current Value"), errors="coerce") or 0)
            implied_nav = cas_value / units if cas_value > 0 else None
            if implied_nav and abs(info["nav"] / implied_nav - 1) > 0.25:
                skipped_mismatch.append(str(row["Scheme Name"]).strip())
                continue
            new_value = round(units * info["nav"], 2)
            portfolio.at[index, "Current Value"] = new_value
            if "Invested Value" in portfolio and "Returns" in portfolio:
                invested = float(pd.to_numeric(row.get("Invested Value"), errors="coerce") or 0)
                portfolio.at[index, "Returns"] = round(new_value - invested, 2)
            revalued += 1
        skipped_names = sorted(set(skipped_mismatch))
        if skipped_names:
            print(f"[live-nav] Skipped {len(skipped_names)} scheme(s) whose live NAV deviates >25% from the CAS-implied NAV (wrong AMFI code?):")
            for name in skipped_names:
                print(f"  - {name}")
        live_meta = {"available": True, "asOf": live_nav["asOf"], "revalued": int(revalued), "skipped": len(skipped_names)}
    if live_nav:
        for name, info in live_nav["schemes"].items():
            if info.get("cagr5") is not None:
                fund_cagr5.setdefault(shorten_scheme_name(name), info["cagr5"])

    summary = {
        "portfolioValue": float(portfolio["Current Value"].sum()) if "Current Value" in portfolio else 0,
        "investedValue": float(portfolio["Invested Value"].sum()) if "Invested Value" in portfolio else 0,
        "profitLoss": float(portfolio["Returns"].sum()) if "Returns" in portfolio else 0,
        "transactionValue": float(transactions["Amount"].abs().sum()) if "Amount" in transactions else 0,
        "people": int(portfolio["Person"].nunique()) if "Person" in portfolio else 0,
        "schemes": int(portfolio["Scheme Name"].nunique()) if "Scheme Name" in portfolio else 0,
    }

    xirr_maps = compute_xirr_maps(portfolio, transactions)
    summary["portfolioXirr"] = xirr_maps["portfolioXirr"]
    summary["xirrSince"] = xirr_maps["xirrSince"]

    value_history = build_mf_value_history(portfolio, transactions)

    return {
        "summary": summary,
        "portfolio": frame_to_records(portfolio),
        "transactions": frame_to_records(transactions),
        "benchmarks": frame_to_records(benchmark),
        "personXirr": xirr_maps["personXirr"],
        "fundXirr": xirr_maps["fundXirr"],
        "fundXirrByPerson": xirr_maps["fundXirrByPerson"],
        "liveNav": live_meta,
        "fundCagr5": fund_cagr5,
        "valueHistory": value_history,
        "colours": CHART_COLOURS,
        "sourceFolder": MFC_DIR.name,
    }


def build_mfc_html(payload):
    payload_json = json.dumps(payload, ensure_ascii=True)
    return apply_polish(MFC_TEMPLATE.replace("__MFC_DATA__", payload_json))


def build_ulip_html(payload):
    payload_json = json.dumps(payload, ensure_ascii=True)
    return apply_polish(ULIP_TEMPLATE.replace("__ULIP_DATA__", payload_json))


def read_insurance_surrender_values():
    """Read the INSURANCE_SURRENDER_VALUE_SHEET (Policy Year -> GSV/SSV
    schedule per traditional "Life Insurance" policy, transcribed once from each
    policy's benefit illustration document - there's no live feed or formula
    for this the way there is for FD/PPF/ULIP/Gold).

    Returns {(person_insured, platform, date_of_investment_iso): {policy_year:
    {"gsv": float, "ssv": float}}}, or {} if the sheet/file isn't present.
    A row's Person Insured + Platform + Date of Investment together identify
    which Investment Sheet policy a schedule belongs to, since (like ULIP)
    there's no policy number column to match on directly.
    """
    if not EXCEL_FILE.exists():
        return {}
    try:
        frame = pd.read_excel(EXCEL_FILE, sheet_name=INSURANCE_SURRENDER_VALUE_SHEET)
    except ValueError:
        # Sheet doesn't exist yet - no surrender-value schedules have been
        # added for any policy. Not an error; every "Life Insurance" row just
        # keeps its manually-typed Current Value.
        return {}
    except Exception as exc:
        print(f"[wealth] {INSURANCE_SURRENDER_VALUE_SHEET} sheet exists but could not be read ({exc})")
        return {}

    frame.columns = frame.columns.astype(str).str.strip()
    # Matched to an Investment Sheet row by Person Insured + Platform alone -
    # the elapsed-years calculation in build_payload()/build_insurance_payload()
    # already uses that sheet's own (always-present) Date of Investment
    # column, so this sheet doesn't need a date column of its own to key on.
    # It may still carry a "Premium Payment date" column (useful context from
    # the benefit illustration document), but that's not required or read
    # here.
    required = {"Person Insured", "Platform", "Policy Year", "GSV", "SSV"}
    missing = required - set(frame.columns)
    if missing:
        print(f"[wealth] {INSURANCE_SURRENDER_VALUE_SHEET} sheet is missing column(s): {sorted(missing)}")
        return {}

    schedules = {}
    for _, row in frame.iterrows():
        person = str(row.get("Person Insured") or "").strip()
        platform = str(row.get("Platform") or "").strip()
        policy_year = pd.to_numeric(row.get("Policy Year"), errors="coerce")
        gsv = pd.to_numeric(row.get("GSV"), errors="coerce")
        ssv = pd.to_numeric(row.get("SSV"), errors="coerce")
        if not person or not platform or pd.isna(policy_year):
            continue
        key = (person, platform)
        schedules.setdefault(key, {})[int(policy_year)] = {
            "gsv": float(gsv) if pd.notna(gsv) else 0.0,
            "ssv": float(ssv) if pd.notna(ssv) else 0.0,
        }
    return schedules


def lookup_surrender_value(schedule, years_elapsed):
    """Given one policy's {policy_year: {"gsv", "ssv"}} schedule and how many
    full years have elapsed since Date of Investment, return the matching
    Special Surrender Value (SSV) - the realistic current surrender value,
    always >= GSV. Policy Year 1 covers 0-1 years elapsed, Year 2 covers 1-2,
    and so on. If more years have elapsed than the schedule covers (the
    document's benefit illustration hasn't been extended with later years
    yet), the last available year's SSV is used as a floor estimate rather
    than leaving Current Value blank.
    """
    if not schedule:
        return None
    policy_year = max(1, int(years_elapsed) + 1)
    max_year = max(schedule)
    policy_year = min(policy_year, max_year)
    return schedule[policy_year]["ssv"]


def read_insurance_policy_documents():
    """Match scanned/e-policy PDFs in INSURANCE_POLICIES_DIR to Investment
    Sheet rows by filename "<Person Insured> - <Platform> - <Date of
    Investment YYYY-MM-DD>.pdf" (case-insensitive). The date is required
    because Person Insured + Platform alone can collide - e.g. Person B has two
    separate ICICI Prudential ULIP policies, so "Person B - ICICI
    Prudential.pdf" wouldn't know which row to attach to.

    Returns {(person_insured, platform, date_iso): relative_href}, where
    relative_href is a browser-safe, URL-encoded path like "Insurance
    Policies/Person B%20-%20Bajaj%20Finance%20-%202022-10-16.pdf" - relative to
    the dashboard HTML files themselves (both live in BASE_DIR), so the link
    works when the file is opened locally with no server involved. Returns {}
    if the folder doesn't exist or has no matching files yet - this is
    optional, not required, data.
    """
    if not INSURANCE_POLICIES_DIR.exists():
        return {}
    documents = {}
    for path in INSURANCE_POLICIES_DIR.iterdir():
        if not path.is_file() or path.suffix.lower() != ".pdf":
            continue
        name = path.stem
        # rsplit (not split) with maxsplit=2: Person Insured can itself
        # contain " - " (e.g. "Car - AB1234"), but Platform and the date
        # never do, so splitting from the right correctly separates the
        # trailing "<Platform> - <Date>" from whatever the person name is.
        parts = [part.strip() for part in name.rsplit(" - ", 2)]
        if len(parts) != 3:
            print(
                f"[wealth] {path.name} in {INSURANCE_POLICIES_DIR.name}/ doesn't match the "
                f"expected '<Person Insured> - <Platform> - <Date of Investment "
                f"YYYY-MM-DD>.pdf' naming - skipped."
            )
            continue
        person, platform, date_text = parts
        date_value = pd.to_datetime(date_text, errors="coerce")
        if pd.isna(date_value):
            print(
                f"[wealth] {path.name} in {INSURANCE_POLICIES_DIR.name}/ has an unrecognised "
                f"date '{date_text}' (expected YYYY-MM-DD) - skipped."
            )
            continue
        key = (person.lower(), platform.lower(), date_value.strftime("%Y-%m-%d"))
        href = f"{INSURANCE_POLICIES_DIR.name}/{quote(path.name)}"
        documents[key] = href
    return documents


def build_insurance_payload():
    """Combined Insurance dashboard: ULIP, (life) Insurance, Health Insurance,
    and Car Insurance policies from the Investment Sheet, in one place so
    "what's covered and when does it renew" doesn't require checking several
    different rows/dashboards.

    ULIP rows get their Current Value refreshed from the live ICICI Pru
    statements, the same Date of Investment == Policy Start Date match
    build_payload() uses for the Wealth Analytics dashboard - duplicated
    here rather than shared, so this payload doesn't depend on
    build_payload()'s own filtering/mutation order (which, as of this
    dashboard's introduction, drops Health Insurance rows entirely before
    ULIP matching happens).

    "Expiring In" is intentionally NOT computed here - only the raw ISO
    maturityDate is sent to the client, which computes the "x months y days"
    countdown against the viewer's current date. That way the countdown
    stays accurate between dashboard regenerations instead of freezing at
    build time.
    """
    if not EXCEL_FILE.exists():
        return None

    loader = WealthLoader(EXCEL_FILE)
    investment = loader.load()["investment"]

    insurance_types = ["ulip", "life insurance", "health insurance", "car insurance"]
    rows = investment[investment["Type"].astype(str).str.lower().isin(insurance_types)].copy()
    if rows.empty:
        return None

    rows["Current Value"] = pd.to_numeric(rows.get("Current Value"), errors="coerce").fillna(0).astype(float)

    ulip_statements = read_ulip_statements()
    if ulip_statements:
        ulip_mask = rows["Type"].astype(str).str.lower() == "ulip"
        for idx in rows[ulip_mask].index:
            row_start_date = rows.at[idx, "Date of Investment"]
            match = next(
                (
                    info for info in ulip_statements.values()
                    if info["startDate"] is not None and pd.notna(row_start_date)
                    and info["startDate"].date() == pd.Timestamp(row_start_date).date()
                ),
                None,
            )
            if match:
                rows.at[idx, "Current Value"] = match["fundValue"]

    # Traditional "Life Insurance" Current Value from the GSV/SSV schedule, same
    # as build_payload() - duplicated here for the same reason the ULIP
    # override above is (this payload doesn't depend on build_payload()'s
    # own filtering/mutation order).
    surrender_schedules = read_insurance_surrender_values()
    if surrender_schedules and "Person Insured" in rows and "Platform" in rows:
        insurance_mask = rows["Type"].astype(str).str.lower() == "life insurance"
        today = pd.Timestamp.now().normalize()
        for idx in rows[insurance_mask].index:
            person = str(rows.at[idx, "Person Insured"] or "").strip()
            platform = str(rows.at[idx, "Platform"] or "").strip()
            start_date = rows.at[idx, "Date of Investment"]
            if pd.isna(start_date):
                continue
            key = (person, platform)
            schedule = surrender_schedules.get(key)
            if not schedule:
                continue
            years_elapsed = (today - start_date).days / 365.25
            ssv = lookup_surrender_value(schedule, years_elapsed)
            if ssv is not None:
                rows.at[idx, "Current Value"] = round(ssv, 2)

    def _iso(value):
        ts = pd.Timestamp(value) if value is not None else pd.NaT
        return ts.strftime("%Y-%m-%d") if pd.notna(ts) else None

    def _text(value):
        text = str(value).strip() if value is not None else ""
        return text if text and text.lower() not in ("nan", "na", "none") else "NA"

    def _number(value):
        parsed = pd.to_numeric(value, errors="coerce")
        return float(parsed) if pd.notna(parsed) else 0.0

    policy_documents = read_insurance_policy_documents()

    policies = []
    for _, row in rows.iterrows():
        maturity_date = _iso(row.get("Maturity Date"))
        # The Investment Sheet stores ULIP Maturity Date as an Excel formula
        # (Date of Investment + 5*365 days) rather than a typed value.
        # openpyxl doesn't evaluate formulas, so any load-modify-save
        # round-trip through openpyxl (e.g. a sheet rename) drops Excel's
        # cached result and pandas reads the cell back as blank. Recompute
        # the same 5-year rule here so "Expiring In" never silently goes
        # blank for ULIP rows just because the workbook was touched by a
        # script rather than opened and recalculated in Excel.
        if not maturity_date and _text(row.get("Type")).lower() == "ulip":
            start = row.get("Date of Investment")
            if pd.notna(start):
                maturity_date = _iso(pd.Timestamp(start) + pd.Timedelta(days=5 * 365))
        person_insured = _text(row.get("Person Insured"))
        platform = _text(row.get("Platform"))
        date_of_investment = _iso(row.get("Date of Investment"))
        document_file = None
        if date_of_investment:
            document_file = policy_documents.get(
                (person_insured.lower(), platform.lower(), date_of_investment)
            )
        policies.append({
            "type": _text(row.get("Type")),
            "platform": platform,
            "accountOf": _text(row.get("Account of")),
            "personInsured": person_insured,
            "dateOfInvestment": date_of_investment,
            "maturityDate": maturity_date,
            "yearlyPremium": round(_number(row.get("Yearly Premium")), 2),
            "totalPremiumPaid": round(_number(row.get("Total Premium paid")), 2),
            "sumAssured": round(_number(row.get("Sum Assured")), 2),
            "currentValue": round(_number(row.get("Current Value")), 2),
            "remarks": _text(row.get("Remarks")),
            "documentFile": document_file,
        })

    people = sorted({p["personInsured"] for p in policies if p["personInsured"] != "NA"})
    platforms = sorted({p["platform"] for p in policies if p["platform"] != "NA"})
    types_present = sorted({p["type"] for p in policies})

    # Total Yearly Premium should only reflect premiums still actually being
    # paid - a matured/expired policy (maturityDate in the past) no longer
    # has a premium going out, so it's excluded from this total even though
    # it still counts toward policyCount/totalSumAssured/totalCurrentValue.
    today_iso = pd.Timestamp.now().strftime("%Y-%m-%d")
    active_premium_policies = [p for p in policies if not p["maturityDate"] or p["maturityDate"] >= today_iso]

    # Total Sum Assured excludes Health Insurance, same as the "Life
    # Insurance" bar chart below - Health Insurance is protection-only cover
    # with no sum-assured figure comparable to ULIP/Insurance/Car Insurance.
    summary = {
        "policyCount": len(policies),
        "totalSumAssured": round(
            sum(p["sumAssured"] for p in policies if p["type"] != "Health Insurance"), 2
        ),
        "totalYearlyPremium": round(sum(p["yearlyPremium"] for p in active_premium_policies), 2),
        "totalCurrentValue": round(sum(p["currentValue"] for p in policies), 2),
    }

    return {
        "policies": policies,
        "summary": summary,
        "people": people,
        "platforms": platforms,
        "types": types_present,
        "colours": CHART_COLOURS,
        "sourceFile": EXCEL_FILE.name,
    }


def build_insurance_html(payload):
    payload_json = json.dumps(payload, ensure_ascii=True)
    return apply_polish(INSURANCE_TEMPLATE.replace("__INSURANCE_DATA__", payload_json))


DEBT_KEYWORDS = [
    "liquid",
    "ultra liquid",
    "cash",
    "short duration",
    "short term",
    "low duration",
    "stp",
    "ultra short",
    "money market",
    "debt",
]
EQUITY_KEYWORDS = [
    "equity",
    "midcap",
    "mid cap",
    "large cap",
    "flexi cap",
    "flexicap",
    "multi cap",
    "small cap",
    "bluechip",
    "top 100",
    "dividend yield",
]


def classify_gain_category(scheme_name):
    text = str(scheme_name or "").lower()
    if any(keyword in text for keyword in DEBT_KEYWORDS):
        return "Debt"
    if any(keyword in text for keyword in EQUITY_KEYWORDS):
        return "Equity"
    return "Unclassified"


def to_number(value):
    if value is None or value == "":
        return 0.0
    if isinstance(value, str):
        try:
            return float(value)
        except ValueError:
            return 0.0
    try:
        if pd.isna(value):
            return 0.0
    except (TypeError, ValueError):
        pass
    return float(value)


def read_cgs_person_name(file_path, workbook=None):
    """Prefer the 'Name : <Person>' label on the TransactionDetails sheet, since
    filenames are not reliably named after the person (e.g. app-generated exports
    use a timestamp instead). Falls back to the old filename-based guess."""
    try:
        sheet = workbook["TransactionDetails"] if workbook is not None else None
        if sheet is not None:
            label = sheet.cell(2, 1).value
            if label and "name" in str(label).lower():
                name = str(label).split(":", 1)[-1].strip()
                if name:
                    return name.split()[0]
    except Exception:
        pass
    stem = file_path.stem
    return stem.rsplit("_", 1)[-1].strip().title()


def read_cgs_financial_year(workbook):
    """Derive the FY from the latest outflow/redemption date in Section B of
    TransactionDetails (column K), since the report itself doesn't label the FY
    anywhere else and filenames aren't reliable (see read_cgs_person_name)."""
    import datetime

    if "TransactionDetails" not in workbook.sheetnames:
        return None
    sheet = workbook["TransactionDetails"]
    latest = None
    for row in sheet.iter_rows(min_row=6, max_row=sheet.max_row, values_only=True):
        if len(row) <= 10:
            continue
        value = row[10]
        date = None
        if isinstance(value, (datetime.datetime, datetime.date)):
            date = value
        elif value:
            try:
                date = datetime.datetime.strptime(str(value).strip(), "%d-%b-%Y")
            except ValueError:
                date = None
        if date and (latest is None or date > latest):
            latest = date

    if latest is None:
        return None
    year = latest.year
    start_year = year if latest.month >= 4 else year - 1
    return f"FY {start_year}-{str(start_year + 1)[-2:]}"


LTCG_EXEMPTION_LIMIT = 125000.0


def current_financial_year(today=None):
    """Indian financial year label for today, e.g. 'FY 2026-27'."""
    today = today or pd.Timestamp.today()
    start_year = today.year if today.month >= 4 else today.year - 1
    return f"FY {start_year}-{str(start_year + 1)[-2:]}"


def compute_harvest_analysis(mfc_payload, capital_gains_people):
    """LTCG exemption headroom and tax-loss harvesting candidates.

    Uses the live CAS portfolio for unrealized gains/losses per person+fund.
    The long-term share of each holding is estimated FIFO-style: opening
    (pre-window) units plus units purchased more than 12 months ago, minus
    all disposals, capped at units held today. Realized equity LTCG for the
    current FY comes from that FY's CGS file if present, else 0.

    This is an estimate to guide decisions, not tax advice: it assumes the
    unrealized gain is spread evenly across units and uses scheme-name
    keywords to classify equity vs debt.
    """
    result = {
        "currentFy": current_financial_year(),
        "headroom": [],
        "lossCandidates": [],
        "available": False,
    }
    if not mfc_payload:
        return result
    portfolio = pd.DataFrame(mfc_payload.get("portfolio") or [])
    transactions = pd.DataFrame(mfc_payload.get("transactions") or [])
    if portfolio.empty:
        return result
    result["available"] = True

    today = pd.Timestamp.today().normalize()
    cutoff = today - pd.Timedelta(days=365)

    if not transactions.empty and "Date" in transactions:
        transactions = transactions.copy()
        transactions["Date"] = pd.to_datetime(transactions["Date"], errors="coerce")
        transactions = transactions.dropna(subset=["Date"])

    holdings = []
    grouped = portfolio.groupby(
        [portfolio["Person"].astype(str), portfolio["Scheme Name"].astype(str)]
    ).agg(
        invested=("Invested Value", "sum"),
        current=("Current Value", "sum"),
        units=("Units", "sum"),
    )
    for (person, scheme), row in grouped.iterrows():
        invested = float(row["invested"])
        current = float(row["current"])
        units_now = float(row["units"])
        if invested <= 0 or current <= 0:
            continue
        gain = current - invested

        lt_fraction = 1.0
        if not transactions.empty:
            scheme_txns = transactions[
                (transactions["Person"].astype(str) == person)
                & (transactions["Scheme Name"].astype(str) == scheme)
            ]
            if len(scheme_txns) and units_now > 0:
                traded_units = float(scheme_txns["Units"].sum())
                opening_units = max(units_now - traded_units, 0.0)
                bought_lt = float(
                    scheme_txns.loc[(scheme_txns["Units"] > 0) & (scheme_txns["Date"] <= cutoff), "Units"].sum()
                )
                disposed = float(-scheme_txns.loc[scheme_txns["Units"] < 0, "Units"].sum())
                lt_remaining = min(max(opening_units + bought_lt - disposed, 0.0), units_now)
                lt_fraction = lt_remaining / units_now

        holdings.append({
            "person": person,
            "fund": shorten_scheme_name(scheme),
            "category": classify_gain_category(scheme),
            "invested": round(invested, 2),
            "current": round(current, 2),
            "gain": round(gain, 2),
            "ltFraction": round(lt_fraction, 4),
        })

    result["lossCandidates"] = sorted(
        [holding for holding in holdings if holding["gain"] < -1000],
        key=lambda holding: holding["gain"],
    )

    current_fy = result["currentFy"]
    realized_by_person = {}
    for entry in capital_gains_people or []:
        if entry.get("financialYear") != current_fy:
            continue
        realized = entry.get("ltcgWithoutIndexSummaryTotal")
        if realized is None:
            realized = entry.get("ltcgWithoutIndex", 0.0)
        realized_by_person[entry["person"]] = realized_by_person.get(entry["person"], 0.0) + float(realized or 0.0)

    for person in sorted({holding["person"] for holding in holdings}):
        realized = max(0.0, realized_by_person.get(person, 0.0))
        headroom = max(0.0, LTCG_EXEMPTION_LIMIT - realized)
        harvestable = sum(
            max(holding["gain"], 0.0) * holding["ltFraction"]
            for holding in holdings
            if holding["person"] == person and holding["category"] == "Equity"
        )
        result["headroom"].append({
            "person": person,
            "realizedLtcg": round(realized, 2),
            "limit": LTCG_EXEMPTION_LIMIT,
            "headroom": round(headroom, 2),
            "harvestable": round(harvestable, 2),
            "suggested": round(min(headroom, harvestable), 2),
        })

    return result


def build_tax_payload(mfc_payload=None):
    from openpyxl import load_workbook

    people = []
    unclassified_notes = []

    if INCOME_TAX_DIR.exists():
        # Recursive glob so capital gains reports can live either directly in
        # INCOME_TAX_DIR or in per-financial-year subfolders (e.g.
        # "Income Tax/FY25-26/..."); the FY is derived from each workbook's
        # own transaction data (read_cgs_financial_year), not the filename or
        # folder, so the folder layout is just for the user's own
        # organisation, not load-bearing here.
        for file_path in sorted(INCOME_TAX_DIR.glob("**/*.xlsx")):
            if file_path.name.lower() == TAX_CALC_TEMPLATE_FILE.name.lower():
                continue
            try:
                workbook = load_workbook(file_path, data_only=True)
            except Exception:
                continue
            if "Scheme_Level_Summary" not in workbook.sheetnames:
                continue

            person = read_cgs_person_name(file_path, workbook)
            financial_year = read_cgs_financial_year(workbook) or "Unknown"

            sheet = workbook["Scheme_Level_Summary"]
            debt_gain = 0.0
            equity_gain = 0.0
            unclassified_gain = 0.0
            ltcg_with_index = 0.0
            ltcg_without_index = 0.0

            for row in sheet.iter_rows(min_row=5, max_row=sheet.max_row, values_only=True):
                name = row[0]
                short_gain = to_number(row[6]) if len(row) > 6 else 0.0
                long_with_index = to_number(row[7]) if len(row) > 7 else 0.0
                long_without_index = to_number(row[8]) if len(row) > 8 else 0.0
                if not name or str(name).strip().lower() == "total":
                    continue
                category = classify_gain_category(name)
                if category == "Debt":
                    debt_gain += short_gain
                elif category == "Equity":
                    equity_gain += short_gain
                else:
                    unclassified_gain += short_gain
                    unclassified_notes.append({"person": person, "scheme": str(name), "shortGain": short_gain})
                ltcg_with_index += long_with_index
                ltcg_without_index += long_without_index

            summary_total = None
            ltcg_with_index_summary = None
            ltcg_without_index_summary = None
            if "Summary" in workbook.sheetnames:
                summary_sheet = workbook["Summary"]
                summary_total = to_number(summary_sheet.cell(7, 7).value)
                ltcg_with_index_summary = to_number(summary_sheet.cell(12, 7).value)
                ltcg_without_index_summary = to_number(summary_sheet.cell(17, 7).value)

            total_ltcg = ltcg_with_index + ltcg_without_index

            people.append(
                {
                    "person": person,
                    "debtStcg": round(debt_gain, 2),
                    "equityStcg": round(equity_gain, 2),
                    "unclassifiedStcg": round(unclassified_gain, 2),
                    "totalStcg": round(debt_gain + equity_gain + unclassified_gain, 2),
                    "summarySheetTotal": None if summary_total is None else round(summary_total, 2),
                    "ltcgWithIndex": round(ltcg_with_index, 2),
                    "ltcgWithoutIndex": round(ltcg_without_index, 2),
                    "totalLtcg": round(total_ltcg, 2),
                    "ltcgWithIndexSummaryTotal": None if ltcg_with_index_summary is None else round(ltcg_with_index_summary, 2),
                    "ltcgWithoutIndexSummaryTotal": None if ltcg_without_index_summary is None else round(ltcg_without_index_summary, 2),
                    "sourceFile": file_path.name,
                    "financialYear": financial_year,
                }
            )

    summary = {
        "people": len(people),
        "totalDebtStcg": round(sum(p["debtStcg"] for p in people), 2),
        "totalEquityStcg": round(sum(p["equityStcg"] for p in people), 2),
        "totalStcg": round(sum(p["totalStcg"] for p in people), 2),
        "totalLtcgWithIndex": round(sum(p["ltcgWithIndex"] for p in people), 2),
        "totalLtcgWithoutIndex": round(sum(p["ltcgWithoutIndex"] for p in people), 2),
        "totalLtcg": round(sum(p["totalLtcg"] for p in people), 2),
    }

    financial_years = sorted({p["financialYear"] for p in people})

    tax_calculations = build_tax_calculations(people)

    return {
        "summary": summary,
        "capitalGains": people,
        "taxCalculations": tax_calculations,
        "harvest": compute_harvest_analysis(mfc_payload, people),
        "unclassified": unclassified_notes,
        "colours": CHART_COLOURS,
        "sourceFolder": INCOME_TAX_DIR.name,
        "financialYear": ", ".join(financial_years) if financial_years else "Unknown",
    }


def read_tax_calc_inputs():
    """Read per-person earnings inputs (salary, deductions, interest, dividends,
    tax collected) from the manually maintained 'Template for Tax calculation.xlsx'.
    Returns {} if the file is missing, since this table is optional until the
    user adds it."""
    from openpyxl import load_workbook

    if not TAX_CALC_TEMPLATE_FILE.exists():
        return {}
    try:
        workbook = load_workbook(TAX_CALC_TEMPLATE_FILE, data_only=True)
    except Exception:
        return {}
    if "Tax Calculation" not in workbook.sheetnames:
        return {}

    sheet = workbook["Tax Calculation"]
    people_names = [sheet.cell(1, c).value for c in range(2, 7)]
    inputs = {}
    for col, name in zip(range(2, 7), people_names):
        if not name:
            continue
        person = str(name).strip().split()[0]
        status = str(sheet.cell(3, col).value or "").strip().upper()
        inputs[person] = {
            "financialYear": sheet.cell(2, col).value,
            "status": status,  # "S" = salaried, "P" = pensioner, else no standard deduction
            "salaryPension": to_number(sheet.cell(5, col).value),
            "interestFd": to_number(sheet.cell(8, col).value),
            "interestSavings": to_number(sheet.cell(9, col).value),
            "dividends": to_number(sheet.cell(10, col).value),
            "taxCollected": to_number(sheet.cell(20, col).value),
        }

    return {"people": inputs}


# New-regime FY2025-26 slab tax on income taxed at slab rates (Salary/Pension +
# interest + dividends + net STCG). Section 87A gives a full rebate on this
# component when TOTAL income (slab income + STCG-equity + taxable LTCG) is
# within the rebate threshold; the rebate never applies to STCG-equity or LTCG
# tax, which are always charged at their flat rates.
TAX_SLABS = [
    (400000.0, 0.0),
    (800000.0, 0.05),
    (1200000.0, 0.10),
    (1600000.0, 0.15),
    (2000000.0, 0.20),
    (2400000.0, 0.25),
    (float("inf"), 0.30),
]
STANDARD_DEDUCTION = 75000.0
STCG_EQUITY_RATE = 0.20
LTCG_RATE = 0.125
LTCG_EXEMPTION = 125000.0
CESS_RATE = 0.04
REBATE_TOTAL_INCOME_LIMIT = 1200000.0


def slab_tax(taxable_amount):
    """New-regime FY2025-26 slab tax, computed slab by slab."""
    if taxable_amount <= 0:
        return 0.0
    tax = 0.0
    lower = 0.0
    for upper, rate in TAX_SLABS:
        if taxable_amount <= lower:
            break
        band = min(taxable_amount, upper) - lower
        tax += band * rate
        lower = upper
    return tax


def compute_person_tax(earnings_at_slab, stcg_equity, ltcg, tax_collected):
    """Own from-scratch calculation (per Tanmay's instruction to discard the
    template's own formula):
      - Slab income (A) = other income + net STCG (debt+equity netted, see
        build_tax_calculations), taxed via actual new-regime slabs.
      - STCG Equity (B) taxed flat at 20%, independent of LTCG.
      - LTCG (C), after Rs 1,25,000 exemption, taxed flat at 12.5%,
        independent of STCG (no cross set-off between STCG and LTCG).
      - Section 87A: if total income (A + B + taxable C) is within
        Rs 12,00,000, Tax on A is fully rebated to 0. The rebate does not
        reduce Tax on B or Tax on C.
      - 4% Health & Education Cess applied on the net tax after rebate,
        then TDS/TCS already collected is subtracted."""
    earnings_at_slab = max(0.0, earnings_at_slab)
    taxable_ltcg = max(0.0, ltcg - LTCG_EXEMPTION)
    stcg_equity_taxable = max(0.0, stcg_equity)

    tax_on_a = slab_tax(earnings_at_slab)
    tax_on_stcg = stcg_equity_taxable * STCG_EQUITY_RATE
    tax_on_ltcg = taxable_ltcg * LTCG_RATE

    total_income_for_rebate = earnings_at_slab + stcg_equity_taxable + taxable_ltcg
    rebate_applied = total_income_for_rebate <= REBATE_TOTAL_INCOME_LIMIT
    if rebate_applied:
        tax_on_a = 0.0

    total_before_cess = tax_on_a + tax_on_stcg + tax_on_ltcg
    cess = total_before_cess * CESS_RATE
    payable = total_before_cess + cess - tax_collected

    return {
        "taxOnA": round(tax_on_a, 2),
        "taxOnStcg": round(tax_on_stcg, 2),
        "taxOnLtcg": round(tax_on_ltcg, 2),
        "rebateApplied": rebate_applied,
        "totalBeforeCess": round(total_before_cess, 2),
        "cess": round(cess, 2),
        "taxPayable": round(payable, 2),
    }


def apportion_summary_stcg(cg_row):
    """The tax calculation uses the CGS 'Summary' sheet's STCG total (which
    already reflects any grandfathering/55(2)(ac) adjustments) rather than the
    scheme-level sum. Since Summary doesn't split STCG into debt/equity, that
    split is taken from the scheme-level figures (debtStcg/equityStcg) and
    applied proportionally onto the Summary total. If Summary total isn't
    available, or the scheme-level split already reconciles closely with it,
    fall back to the scheme-level debt/equity figures directly."""
    summary_total = cg_row.get("summarySheetTotal")
    scheme_debt = cg_row["debtStcg"]
    scheme_equity = cg_row["equityStcg"]
    scheme_total = scheme_debt + scheme_equity

    if summary_total is None or abs(summary_total - scheme_total) < 0.01:
        return scheme_debt, scheme_equity

    if scheme_total == 0:
        # No basis to split; assign the whole Summary total to debt STCG.
        return round(summary_total, 2), 0.0

    ratio_debt = scheme_debt / scheme_total
    ratio_equity = scheme_equity / scheme_total
    return round(summary_total * ratio_debt, 2), round(summary_total * ratio_equity, 2)


def ltcg_from_summary(cg_row):
    """Prefer the CGS 'Summary' sheet's LTCG totals (with + without
    indexation) over the scheme-level sum, since Summary already reflects
    grandfathering adjustments. Falls back to the scheme-level total if the
    Summary fields aren't available."""
    with_index = cg_row.get("ltcgWithIndexSummaryTotal")
    without_index = cg_row.get("ltcgWithoutIndexSummaryTotal")
    if with_index is None or without_index is None:
        return cg_row["totalLtcg"]
    return round(with_index + without_index, 2)


def build_tax_calculations(capital_gains_people):
    """Combines the manually maintained earnings inputs with the live capital
    gains figures already computed from the CGS files, matched by person and
    financial year, and runs the from-scratch tax calculation for each
    combination.

    STCG set-off rule (per Tanmay): debt and equity STCG net against each
    other only (both are short-term; a net equity loss offsets debt STCG,
    which is what's left taxed at slab rate, and vice versa), floored at
    zero if the combined total is still negative. LTCG is always kept
    completely independent of STCG - no cross set-off in either direction."""
    template_data = read_tax_calc_inputs()
    if not template_data:
        return []

    results = []
    for cg_row in capital_gains_people:
        person = cg_row["person"]
        inputs = template_data["people"].get(person)
        if inputs is None:
            continue
        template_fy = inputs.get("financialYear")
        if template_fy and cg_row["financialYear"] != template_fy:
            continue

        status = inputs["status"]
        standard_deduction = STANDARD_DEDUCTION if status in ("S", "P") else 0.0

        other_income = (
            inputs["salaryPension"]
            - standard_deduction
            + inputs["interestFd"]
            + inputs["interestSavings"]
            + inputs["dividends"]
        )

        stcg_debt, stcg_equity = apportion_summary_stcg(cg_row)
        ltcg = ltcg_from_summary(cg_row)

        # Net STCG debt and equity against each other; a shortfall in one is
        # absorbed by the other, remainder floored at zero if still negative.
        net_stcg = stcg_debt + stcg_equity
        if stcg_equity < 0:
            # Equity loss first offsets debt STCG; debt carries whatever is
            # taxed at slab rate, equity contributes nothing further.
            stcg_debt_for_tax = max(0.0, net_stcg)
            stcg_equity_for_tax = 0.0
        elif stcg_debt < 0:
            # Debt loss offsets equity STCG; equity carries the remainder,
            # still taxed at the flat STCG-equity rate.
            stcg_debt_for_tax = 0.0
            stcg_equity_for_tax = max(0.0, net_stcg)
        else:
            stcg_debt_for_tax = stcg_debt
            stcg_equity_for_tax = stcg_equity

        earnings_at_slab = other_income + stcg_debt_for_tax
        earnings_total = other_income + stcg_debt + stcg_equity + ltcg
        capital_gains_total = stcg_debt + stcg_equity + ltcg

        tax = compute_person_tax(earnings_at_slab, stcg_equity_for_tax, ltcg, inputs["taxCollected"])
        taxable_ltcg = max(0.0, ltcg - LTCG_EXEMPTION)

        # Section 74: a net capital loss this year (STCG or LTCG) is not used
        # currently but is eligible to carry forward up to 8 assessment years
        # against future STCG/LTCG. This is informational only for now - it
        # is not stored or auto-applied against any other year.
        stcg_loss_carried_forward = round(max(0.0, -net_stcg), 2)
        ltcg_loss_carried_forward = round(max(0.0, -ltcg), 2)
        net_loss_carried_forward = round(stcg_loss_carried_forward + ltcg_loss_carried_forward, 2)

        results.append(
            {
                "person": person,
                "financialYear": cg_row["financialYear"],
                "status": status,
                "salaryPension": round(inputs["salaryPension"], 2),
                "standardDeduction": round(standard_deduction, 2),
                "interestFd": round(inputs["interestFd"], 2),
                "interestSavings": round(inputs["interestSavings"], 2),
                "dividends": round(inputs["dividends"], 2),
                "otherIncome": round(other_income, 2),
                "stcgDebt": round(stcg_debt, 2),
                "stcgEquity": round(stcg_equity, 2),
                "stcgEquityTaxable": round(stcg_equity_for_tax, 2),
                "ltcg": round(ltcg, 2),
                "taxableLtcg": round(taxable_ltcg, 2),
                "earningsTotal": round(earnings_total, 2),
                "capitalGainsTotal": round(capital_gains_total, 2),
                "earningsAtSlab": round(earnings_at_slab, 2),
                "taxCollected": round(inputs["taxCollected"], 2),
                "stcgLossCarriedForward": stcg_loss_carried_forward,
                "ltcgLossCarriedForward": ltcg_loss_carried_forward,
                "netLossCarriedForward": net_loss_carried_forward,
                **tax,
            }
        )

    return results


def build_tax_html(payload):
    payload_json = json.dumps(payload, ensure_ascii=True)
    return apply_polish(TAX_TEMPLATE.replace("__TAX_DATA__", payload_json))


# Remarks containing any of these (case-insensitive) are internal sweep-FD
# noise, not real transactions, and are dropped entirely before analysis.
BANK_EXCLUDE_KEYWORDS = ["rev sweep", "closure proceeds", "autosweep", "sweep"]


def is_excluded_bank_transaction(remarks):
    text = str(remarks or "").lower()
    return any(keyword in text for keyword in BANK_EXCLUDE_KEYWORDS)


def read_bank_statement(file_path):
    """Parse an ICICI 'Transactions List' export (.xls/.xlsx, JasperReports
    CFBF format). Layout: row with 'S No.' in column B is the header; data
    rows follow with S No. as an increasing integer in column B, until the
    literal footer row 'Legends Used in Account Statement' is hit.

    Long remarks sometimes wrap onto an extra physical row in the source
    report - that continuation row has a blank (NaN) S No. rather than an
    integer, but it is NOT the end of the table, just a row to skip over.
    Returns a list of transaction dicts, or [] if the file can't be read
    (e.g. corrupted)."""
    try:
        raw = pd.read_excel(file_path, sheet_name=0, header=None)
    except Exception as exc:
        print(f"[bank-statement] Could not read {file_path.name}: {exc}")
        return []

    header_rows = raw.index[raw.iloc[:, 1].astype(str).str.strip().eq("S No.")].tolist()
    if not header_rows:
        print(f"[bank-statement] {file_path.name}: could not find 'S No.' header row, skipping")
        return []
    start_row = header_rows[0] + 1

    last_row = None
    for i in range(start_row, len(raw)):
        value = raw.iloc[i, 1]
        if pd.isna(value):
            # Blank S No.: a wrapped-text continuation row from the previous
            # transaction's remarks. Skip it, don't stop the scan.
            continue
        try:
            int(value)
            last_row = i
        except (ValueError, TypeError):
            # A genuine non-numeric label in the S No. column marks the
            # start of the legend/footer section - stop here.
            break

    if last_row is None:
        print(f"[bank-statement] {file_path.name}: no transaction rows found after header, skipping")
        return []

    rows = []
    for i in range(start_row, last_row + 1):
        sno = raw.iloc[i, 1]
        if pd.isna(sno):
            # Wrapped-text continuation row, not a real transaction row.
            continue
        remarks = raw.iloc[i, 5]
        txn_date = raw.iloc[i, 3]
        # Normalised to an ISO string here (rather than left as a pandas
        # Timestamp) so this function's return value is plain
        # JSON-serializable data, cacheable as-is - bank_financial_year()
        # and build_bank_payload() already handle a "%Y-%m-%d" string via
        # their existing string-date fallback, so this is a no-op for them.
        if pd.notna(txn_date) and hasattr(txn_date, "strftime"):
            date_value = txn_date.strftime("%Y-%m-%d")
        else:
            date_value = str(txn_date) if pd.notna(txn_date) else ""
        withdrawal = to_number(raw.iloc[i, 6])
        deposit = to_number(raw.iloc[i, 7])
        balance = to_number(raw.iloc[i, 8])
        if not remarks and withdrawal == 0 and deposit == 0:
            continue
        rows.append(
            {
                "date": date_value,
                "remarks": str(remarks or "").strip(),
                "withdrawal": withdrawal,
                "deposit": deposit,
                "balance": balance,
            }
        )
    return rows


def bank_financial_year(date_value):
    """Derive FY from a transaction date, formatted like the CGS FY labels."""
    import datetime

    date = None
    if isinstance(date_value, (datetime.datetime, datetime.date)):
        date = date_value
    elif date_value:
        for fmt in ("%d/%m/%Y", "%d-%b-%Y", "%Y-%m-%d"):
            try:
                date = datetime.datetime.strptime(str(date_value).strip(), fmt)
                break
            except ValueError:
                continue
    if date is None:
        return None
    year = date.year
    start_year = year if date.month >= 4 else year - 1
    return f"FY {start_year}-{str(start_year + 1)[-2:]}"


def build_bank_payload():
    transactions = []
    unclassified_notes = []
    skipped_files = []
    bank_cache = _load_parse_cache(BANK_STATEMENT_CACHE_FILE)

    if BANK_STATEMENTS_DIR.exists():
        for file_path in sorted(BANK_STATEMENTS_DIR.glob("*.xls*")):
            rows = cached_parse(bank_cache, file_path, read_bank_statement)
            if not rows:
                skipped_files.append(file_path.name)
                continue

            for row in rows:
                if is_excluded_bank_transaction(row["remarks"]):
                    continue

                financial_year = bank_financial_year(row["date"]) or "Unknown"
                direction = "Credit" if row["deposit"] > 0 else "Debit"
                amount = row["deposit"] if direction == "Credit" else row["withdrawal"]
                category = classify_bank_transaction(row["remarks"], direction, amount)

                import datetime as _datetime

                date_value = row["date"]
                if isinstance(date_value, (_datetime.datetime, _datetime.date)):
                    date_str = date_value.strftime("%Y-%m-%d")
                else:
                    # row["date"] can arrive as a raw string (e.g. "01/04/2026")
                    # rather than an already-parsed date - normalize it to ISO
                    # the same way bank_financial_year() does, so downstream
                    # month-bucketing (Combined Spend tab, etc.) that slices
                    # the first 7 characters of "date" gets a real "YYYY-MM"
                    # instead of a near-unique fragment of "DD/MM/Y".
                    date_str = str(date_value or "")
                    for fmt in ("%d/%m/%Y", "%d-%b-%Y", "%Y-%m-%d"):
                        try:
                            date_str = _datetime.datetime.strptime(date_str.strip(), fmt).strftime("%Y-%m-%d")
                            break
                        except ValueError:
                            continue

                record = {
                    "date": date_str,
                    "remarks": row["remarks"],
                    "direction": direction,
                    "amount": round(amount, 2),
                    "balance": round(row["balance"], 2),
                    "category": category,
                    "financialYear": financial_year,
                    "sourceFile": file_path.name,
                }
                transactions.append(record)

                if category == "Other/Unclassified":
                    unclassified_notes.append(record)

    _save_parse_cache(BANK_STATEMENT_CACHE_FILE, bank_cache)

    total_credits = round(sum(t["amount"] for t in transactions if t["direction"] == "Credit"), 2)
    total_debits = round(sum(t["amount"] for t in transactions if t["direction"] == "Debit"), 2)

    summary = {
        "transactionCount": len(transactions),
        "totalCredits": total_credits,
        "totalDebits": total_debits,
        "netCashFlow": round(total_credits - total_debits, 2),
    }

    financial_years = sorted({t["financialYear"] for t in transactions})

    return {
        "summary": summary,
        "transactions": transactions,
        "unclassified": unclassified_notes,
        "skippedFiles": skipped_files,
        "colours": CHART_COLOURS,
        "sourceFolder": BANK_STATEMENTS_DIR.name,
        "financialYear": ", ".join(financial_years) if financial_years else "Unknown",
    }


# Remarks (merchant text) containing any of these keywords are the credit
# card issuer crediting the bill payment received from the bank account.
# This is the exact same money already recorded as a "Credit Card" category
# debit in the bank statement, so these rows are dropped entirely from card
# spend to avoid double-counting.
CREDIT_CARD_EXCLUDE_KEYWORDS = ["bbps payment received", "payment received", "auto debit"]


def is_excluded_credit_card_transaction(remarks):
    text = str(remarks or "").lower()
    return any(keyword in text for keyword in CREDIT_CARD_EXCLUDE_KEYWORDS)


def credit_card_number(file_path):
    """Extract the last-4-digit card identifier from the filename, e.g.
    'ICIC CreditCardStatement_4011_FY 25-26.CSV' -> '4011'."""
    parts = file_path.stem.split("_")
    for part in parts:
        if part.strip().isdigit() and len(part.strip()) == 4:
            return part.strip()
    return file_path.stem


def parse_credit_card_amount(value):
    """Parse a comma-formatted amount string like '1,299.69' or '-427.77'."""
    if value is None:
        return 0.0
    text = str(value).strip().replace(",", "")
    if not text:
        return 0.0
    try:
        return float(text)
    except ValueError:
        return 0.0


def credit_card_financial_year(date_value):
    """Parse a 'DD-MMM-YY' date (e.g. '05-APR-25') and derive FY, matching
    the same FY label format used elsewhere (FY 2025-26 style)."""
    import datetime

    try:
        date = datetime.datetime.strptime(str(date_value).strip(), "%d-%b-%y")
    except (ValueError, TypeError):
        return None, None
    year = date.year
    start_year = year if date.month >= 4 else year - 1
    fy_label = f"FY {start_year}-{str(start_year + 1)[-2:]}"
    return date, fy_label


def read_credit_card_statement(file_path):
    """Parse an ICICI credit card CSV export. Layout: metadata rows
    (Accountno/Customer Name/Address), then 'Transaction Details:', then the
    column header row, then a masked-card-number row, then data rows, until
    a blank line followed by 'MESSAGE Details:' marks the end of the table.

    Returns a list of transaction dicts, or [] if the file can't be read."""
    import csv

    try:
        with open(file_path, newline="", encoding="utf-8-sig") as fh:
            raw = list(csv.reader(fh))
    except Exception as exc:
        print(f"[credit-card] Could not read {file_path.name}: {exc}")
        return []

    header_rows = [i for i, r in enumerate(raw) if len(r) > 0 and r[0].strip() == "Date"]
    if not header_rows:
        print(f"[credit-card] {file_path.name}: could not find 'Date' header row, skipping")
        return []
    # Row immediately after the header is the masked-card-number row; data
    # rows start the row after that.
    start_row = header_rows[0] + 2

    last_row = None
    for i in range(start_row, len(raw)):
        row = raw[i]
        date_value = row[0].strip() if row else ""
        if not date_value:
            break
        if date_value == "MESSAGE Details:":
            break
        last_row = i

    if last_row is None:
        print(f"[credit-card] {file_path.name}: no transaction rows found after header, skipping")
        return []

    rows = []
    for i in range(start_row, last_row + 1):
        row = raw[i]
        date_value = row[0].strip() if len(row) > 0 else ""
        if not date_value:
            continue
        remarks = row[2].strip() if len(row) > 2 else ""
        amount = parse_credit_card_amount(row[5]) if len(row) > 5 else 0.0
        if not remarks and amount == 0:
            continue
        rows.append({"date": date_value, "remarks": remarks, "amount": amount})
    return rows


# "Details" text starting with this pattern (e.g. "DP1152131001458HXHOY") is
# a bill-payment-received posting with no merchant name - the Kotak
# equivalent of ICICI's "BBPS Payment received" / "Payment Received" rows.
# This is the same money already recorded as a "Credit Card" category debit
# in the bank statement, so it is excluded entirely to avoid double-counting.
KOTAK_BILL_PAYMENT_PATTERN = re.compile(r"^DP[0-9A-Z]+$")


def parse_kotak_amount(value):
    """Parse a Kotak-style amount string like '3,148.20 (Dr)' or
    '1,799.10 (Cr)' into a signed float: Dr (debit/spend) is positive,
    Cr (credit/refund) is negative - matching the sign convention already
    used for ICICI card amounts."""
    text = str(value or "").strip()
    match = re.match(r"^([\d,]+\.?\d*)\s*\((Dr|Cr)\)$", text)
    if not match:
        return 0.0
    number = float(match.group(1).replace(",", ""))
    return number if match.group(2) == "Dr" else -number


def read_kotak_credit_card_statement(file_path):
    """Parse a Kotak credit card .xlsx export. Layout: metadata rows (Name,
    Bank, Card no., Transaction Period), then a 'Date, Transaction Number,
    Details, Amount' header row, then data rows through the end of the
    sheet (no footer/legend section).

    EMI installments are split across three consecutive rows sharing the
    same Transaction Number - "EMI PRIN FOR <merchant>", "EMI INT FOR
    <merchant>", and "GST" - these are summed into a single transaction
    under the original merchant name so they classify and display as one
    purchase, matching how ICICI's amortization lines are handled.

    Returns a tuple (rows, card_number). rows is a list of transaction
    dicts (date as 'DD-MMM-YY' string, to match the format
    credit_card_financial_year() expects), or [] if the file can't be
    read. card_number is read from the 'Card no.' metadata row, prefixed
    with the bank name so it can't collide with an ICICI card number."""
    import datetime

    try:
        raw = pd.read_excel(file_path, sheet_name=0, header=None)
    except Exception as exc:
        print(f"[credit-card] Could not read {file_path.name}: {exc}")
        return [], None

    card_number = "Kotak"
    card_no_rows = raw.index[raw.iloc[:, 0].astype(str).str.strip().eq("Card no.")].tolist()
    if card_no_rows:
        raw_card_no = str(raw.iloc[card_no_rows[0], 1] or "").strip()
        if raw_card_no:
            card_number = f"Kotak {raw_card_no}"

    header_rows = raw.index[raw.iloc[:, 0].astype(str).str.strip().eq("Date")].tolist()
    if not header_rows:
        print(f"[credit-card] {file_path.name}: could not find 'Date' header row, skipping")
        return [], card_number
    start_row = header_rows[0] + 1

    # Group rows by Transaction Number so EMI PRIN / EMI INT / GST triplets
    # (and any other same-reference splits) can be merged into one entry.
    groups = []
    group_by_ref = {}
    for i in range(start_row, len(raw)):
        date_value = raw.iloc[i, 0]
        if pd.isna(date_value):
            continue
        txn_ref = str(raw.iloc[i, 1] or "").strip()
        details = str(raw.iloc[i, 2] or "").strip()
        amount = parse_kotak_amount(raw.iloc[i, 3])
        if not details and amount == 0:
            continue
        if KOTAK_BILL_PAYMENT_PATTERN.match(details):
            continue

        if isinstance(date_value, (datetime.datetime, datetime.date)):
            date_str = date_value.strftime("%d-%b-%y").upper()
        else:
            try:
                parsed = datetime.datetime.strptime(str(date_value).strip(), "%Y-%m-%d")
                date_str = parsed.strftime("%d-%b-%y").upper()
            except ValueError:
                continue

        entry = {"date": date_str, "details": details, "amount": amount}
        if txn_ref and txn_ref in group_by_ref:
            group_by_ref[txn_ref]["parts"].append(entry)
        else:
            group = {"ref": txn_ref, "parts": [entry]}
            groups.append(group)
            if txn_ref:
                group_by_ref[txn_ref] = group

    rows = []
    for group in groups:
        parts = group["parts"]
        total_amount = round(sum(p["amount"] for p in parts), 2)
        # "EMI PRIN FOR <merchant>" / "EMI INT <merchant>" lines already
        # contain the merchant name, so they classify correctly as-is.
        # Only the generic "GST" line carries no merchant info - skip it
        # when choosing which part's text to use as the transaction label,
        # unless it's genuinely the only part in the group.
        named_parts = [p for p in parts if p["details"].strip().upper() != "GST"]
        remarks = named_parts[0]["details"] if named_parts else parts[0]["details"]
        rows.append({"date": parts[0]["date"], "remarks": remarks, "amount": total_amount})

    return rows, card_number


# --- ICICI credit card PDF statement parser -------------------------------
# Wired into build_credit_card_payload(): any .pdf file found in the bank
# statements folder is auto-detected and parsed as an ICICI statement (no
# filename convention required). Since the user provides monthly PDFs going
# forward while historical data already lives in CSV/XLSX files, PDF
# transactions are deduplicated per card against the date range already
# covered by that card's CSV/XLSX data (see covered_date_ranges in
# build_credit_card_payload) rather than a fixed cutover date, so new months
# are picked up automatically as they're added.
#
# Password for ICICI credit card statement PDFs, as provided by the user.
# Assumed constant across all ICICI cards per user confirmation.
ICICI_PDF_PASSWORD = "tumu1211"

# Matches a transaction line such as:
#   31/05/2026 13518745321 INNOVATIVE RETAIL CONCE BANGALORE IN 2 240.20
#   04/06/2026 13543652294 MYNTRA DESIGNS PRIVATE L Bangalore IN -5 571.04 CR
# Trailing " CR" marks a refund/reversal; its absence marks a purchase/spend.
_ICICI_PDF_TXN_LINE_RE = re.compile(
    r"^(?P<date>\d{2}/\d{2}/\d{4})\s+"
    r"(?P<serno>\d+)\s+"
    r"(?P<merchant>.+?)\s+"
    r"(?P<rewards>-?\d+)\s+"
    r"(?P<amount>[\d,]+\.\d{2})"
    r"(?P<cr>\s+CR)?$"
)

# Locates where the real "DD/MM/YYYY SerNo." pattern begins within a line,
# so stray prefix text glued on by PDF text-extraction artifacts (e.g. a
# rewards-summary sidebar overlapping the transaction table, producing
# leading noise like "100% " or "Apparel/Grocery-100% ") can be stripped.
_ICICI_PDF_TXN_START_RE = re.compile(r"\d{2}/\d{2}/\d{4}\s+\d+\s+")

# A transaction table on a page ends at one of these lines. Scanning stops
# immediately so the boilerplate T&C/MITC pages (which contain fake
# illustrative example transactions) are never treated as real data.
_ICICI_PDF_STOP_MARKERS = ("EARNINGS", "# International Spends", "International Spends")


def read_icici_credit_card_pdf_statement(file_path, password=ICICI_PDF_PASSWORD):
    """Parse an ICICI credit card PDF statement, extracting only the real
    transaction rows under the 'SPENDS OVERVIEW' table (and any continuation
    of that table on subsequent pages). Requires the `pdfplumber` package.

    Only pages whose text contains a 'Date SerNo. Transaction Details'
    column-header line are scanned, and scanning of that page's table stops
    at the first _ICICI_PDF_STOP_MARKERS line - the boilerplate T&C/MITC
    pages that follow (which contain fake sample transactions used purely as
    illustrative examples) are never scanned as real data.

    Returns a tuple (rows, card_number) where rows is a list of
    {date, remarks, amount} dicts in the same shape produced by
    read_credit_card_statement() / read_kotak_credit_card_statement(), ready
    to be passed into _credit_card_rows_to_records(). Positive amount =
    purchase/spend; negative amount = refund/reversal (mirrors the sign
    convention used by the other two readers).
    """
    import datetime

    try:
        import pdfplumber
    except ImportError:
        print(f"[credit-card] pdfplumber not installed, cannot read {file_path.name}")
        return [], None

    rows = []
    card_number = None

    try:
        with pdfplumber.open(file_path, password=password) as pdf:
            for page in pdf.pages:
                text = page.extract_text() or ""
                lines = text.split("\n")

                # The column-header text can appear either on its own line
                # ("Date SerNo. Transaction Details ...") or glued onto the
                # end of the "SPENDS OVERVIEW" section-heading line on the
                # same row (seen on some card statement layouts) - match by
                # substring, not just line-start, to catch both.
                if not any("Date SerNo." in line for line in lines):
                    continue  # not a transaction-table page - skip (e.g. T&C pages)

                in_table = False
                for line in lines:
                    stripped = line.strip()

                    if "Date SerNo." in stripped:
                        in_table = True
                        continue
                    if not in_table:
                        continue
                    if re.match(r"^\d{4}X+\d{4}$", stripped):
                        card_number = stripped[-4:]
                        continue
                    if any(marker in stripped for marker in _ICICI_PDF_STOP_MARKERS):
                        in_table = False
                        break
                    if stripped == "Points amount" or not stripped:
                        continue

                    match = _ICICI_PDF_TXN_START_RE.search(stripped)
                    if not match:
                        continue
                    clean_line = stripped[match.start():]

                    m = _ICICI_PDF_TXN_LINE_RE.match(clean_line)
                    if not m:
                        print(f"[icici-pdf] Could not parse line in {file_path.name}: {stripped!r}")
                        continue

                    date_str = m.group("date")
                    merchant = m.group("merchant").strip()
                    is_cr = bool(m.group("cr"))
                    amount = float(m.group("amount").replace(",", ""))
                    if is_cr:
                        amount = -amount

                    date_obj = datetime.datetime.strptime(date_str, "%d/%m/%Y")
                    rows.append({
                        "date": date_obj.strftime("%d-%b-%y").upper(),
                        "remarks": merchant,
                        "amount": round(amount, 2),
                    })
    except Exception as exc:
        print(f"[credit-card] Could not read {file_path.name}: {exc}")
        return [], None

    return rows, card_number


def _credit_card_rows_to_records(rows, card_number, source_file):
    """Shared conversion from raw {date, remarks, amount} rows (any card
    source) into fully classified transaction record dicts. Positive amount
    = purchase (spend); negative amount = refund/reversal. Bill-payment
    rows must already be excluded by the caller's reader function."""
    records = []
    for row in rows:
        if is_excluded_credit_card_transaction(row["remarks"]):
            continue

        date_obj, financial_year = credit_card_financial_year(row["date"])
        financial_year = financial_year or "Unknown"
        amount = row["amount"]
        is_refund = amount < 0
        category = classify_credit_card_transaction(row["remarks"])
        date_str = date_obj.strftime("%Y-%m-%d") if date_obj else row["date"]

        records.append({
            "date": date_str,
            "remarks": row["remarks"],
            "amount": round(amount, 2),
            "isRefund": is_refund,
            "category": category,
            "financialYear": financial_year,
            "cardNumber": card_number,
            "sourceFile": source_file,
        })
    return records


def build_credit_card_payload():
    transactions = []
    unclassified_notes = []
    skipped_files = []
    card_numbers = set()
    # Tracks (date, amount) occurrence counts already recorded per card from
    # CSV/XLSX sources, so PDF statements - added later, monthly, per card -
    # can be deduplicated against them precisely: a PDF transaction is only
    # dropped when an exact (date, amount) match exists, not merely because
    # its date falls before the CSV's last transaction date. This matters
    # because a CSV export's last date isn't a guarantee every transaction up
    # to that date was captured - matching on date range alone could silently
    # drop genuine PDF-only transactions. A Counter (not a set) is used so
    # two distinct same-day, same-amount transactions match one-for-one
    # rather than one CSV row silently absorbing multiple PDF rows.
    from collections import Counter
    covered_transaction_keys = {}  # card_number -> Counter[(date, amount)]

    csv_cache = _load_parse_cache(ICICI_CARD_CSV_CACHE_FILE)
    kotak_cache = _load_parse_cache(KOTAK_CARD_CACHE_FILE)
    icici_pdf_cache = _load_parse_cache(ICICI_CARD_PDF_CACHE_FILE)

    def _track_coverage(card_number, records):
        counter = covered_transaction_keys.setdefault(card_number, Counter())
        for r in records:
            counter[(r["date"], r["amount"])] += 1

    # Credit card statement files live in their own subfolder
    # (Bank Statements/Credit Card Statements) so they can be managed
    # separately from the bank statement .xlsx files. For backward
    # compatibility with files not yet moved into the subfolder, also scan
    # BANK_STATEMENTS_DIR itself; if the same file exists in both places the
    # subfolder copy wins (seen first, since it's listed first below).
    credit_card_source_dirs = [
        d for d in (CREDIT_CARD_STATEMENTS_DIR, BANK_STATEMENTS_DIR) if d.exists()
    ]

    def _glob_credit_card_files(*patterns):
        seen_names = set()
        files = []
        for source_dir in credit_card_source_dirs:
            for pattern in patterns:
                for file_path in sorted(source_dir.glob(pattern)):
                    if file_path.name in seen_names:
                        continue
                    seen_names.add(file_path.name)
                    files.append(file_path)
        return files

    if credit_card_source_dirs:
        csv_files = _glob_credit_card_files("*.csv", "*.CSV")
        for file_path in csv_files:
            rows = cached_parse(csv_cache, file_path, read_credit_card_statement)
            if not rows:
                skipped_files.append(file_path.name)
                continue

            card_number = credit_card_number(file_path)
            card_numbers.add(card_number)
            records = _credit_card_rows_to_records(rows, card_number, file_path.name)
            transactions.extend(records)
            unclassified_notes.extend(r for r in records if r["category"] == "Other/Unclassified")
            _track_coverage(card_number, records)

        xlsx_files = _glob_credit_card_files("*[Kk]otak*.xlsx")
        for file_path in xlsx_files:
            rows, card_number = cached_parse(kotak_cache, file_path, read_kotak_credit_card_statement)
            if not rows:
                skipped_files.append(file_path.name)
                continue

            card_number = card_number or "Kotak"
            card_numbers.add(card_number)
            records = _credit_card_rows_to_records(rows, card_number, file_path.name)
            transactions.extend(records)
            unclassified_notes.extend(r for r in records if r["category"] == "Other/Unclassified")
            _track_coverage(card_number, records)

        # Monthly ICICI PDF statements. Auto-detected by content (any .pdf
        # file that parses as an ICICI statement), not by filename
        # convention. A PDF transaction is dropped only when an exact
        # (date, amount) match already exists for that card from a
        # CSV/XLSX source, to avoid double-counting when historical and PDF
        # sources overlap - without risking silent loss of genuine
        # PDF-only transactions that merely share a date range with
        # existing data.
        pdf_files = _glob_credit_card_files("*.pdf", "*.PDF")
        for file_path in pdf_files:
            rows, card_number = cached_parse(icici_pdf_cache, file_path, read_icici_credit_card_pdf_statement)
            if not rows:
                skipped_files.append(file_path.name)
                continue

            card_number = card_number or "Unknown"
            card_numbers.add(card_number)
            records = _credit_card_rows_to_records(rows, card_number, file_path.name)

            counter = covered_transaction_keys.get(card_number)
            if counter:
                deduped = []
                dropped_count = 0
                for r in records:
                    key = (r["date"], r["amount"])
                    if counter.get(key, 0) > 0:
                        counter[key] -= 1
                        dropped_count += 1
                    else:
                        deduped.append(r)
                if dropped_count:
                    print(f"[credit-card] {file_path.name}: dropped {dropped_count} transaction(s) "
                          f"with an exact date+amount match already present in existing statement data")
                records = deduped

            transactions.extend(records)
            unclassified_notes.extend(r for r in records if r["category"] == "Other/Unclassified")
            _track_coverage(card_number, records)

    _save_parse_cache(ICICI_CARD_CSV_CACHE_FILE, csv_cache)
    _save_parse_cache(KOTAK_CARD_CACHE_FILE, kotak_cache)
    _save_parse_cache(ICICI_CARD_PDF_CACHE_FILE, icici_pdf_cache)

    total_spend = round(sum(t["amount"] for t in transactions), 2)
    total_purchases = round(sum(t["amount"] for t in transactions if not t["isRefund"]), 2)
    total_refunds = round(-sum(t["amount"] for t in transactions if t["isRefund"]), 2)

    summary = {
        "transactionCount": len(transactions),
        "totalSpend": total_spend,
        "totalPurchases": total_purchases,
        "totalRefunds": total_refunds,
    }

    financial_years = sorted({t["financialYear"] for t in transactions})

    return {
        "summary": summary,
        "transactions": transactions,
        "unclassified": unclassified_notes,
        "skippedFiles": skipped_files,
        "cardNumbers": sorted(card_numbers),
        "financialYear": ", ".join(financial_years) if financial_years else "Unknown",
    }


def build_combined_spend_history(bank_payload, credit_card_payload):
    """Combine bank and credit card spend into one monthly view, sitting
    alongside the existing separate Bank and Credit Card tabs (not
    replacing them).

    The obvious "bank Debits + card Purchases" sum would double-count: bank
    Debits already include a "Credit Card" category row for each bill
    payment made to the card, which is the exact same money as the card's
    own itemized purchases, just seen from the paying account. So this
    combines bank Debits *excluding* the "Credit Card" category with card
    Purchases *excluding* "Fees, Refunds & Rewards" (annual fee/interest/
    GST/etc. - not discretionary spend) and refunds (already excluded via
    isRefund). See the "No separate bank Utility rule" comment in
    classify.py for why bank and card transactions now share one category
    taxonomy (MERCHANT_SPEND_CATEGORY_RULES) - that's what makes the
    category breakdown below a true merge rather than two label sets side
    by side."""
    monthly = {}  # "YYYY-MM" -> {"bank": float, "card": float}
    category_totals = {}

    for t in bank_payload.get("transactions") or []:
        if t.get("direction") != "Debit" or t.get("category") == "Credit Card":
            continue
        month = str(t.get("date") or "")[:7]
        if len(month) != 7:
            continue
        amount = float(t.get("amount") or 0)
        bucket = monthly.setdefault(month, {"bank": 0.0, "card": 0.0})
        bucket["bank"] += amount
        category = t.get("category") or "Other/Unclassified"
        category_totals[category] = category_totals.get(category, 0.0) + amount

    for t in credit_card_payload.get("transactions") or []:
        if t.get("isRefund") or t.get("category") == "Fees, Refunds & Rewards":
            continue
        month = str(t.get("date") or "")[:7]
        if len(month) != 7:
            continue
        amount = float(t.get("amount") or 0)
        bucket = monthly.setdefault(month, {"bank": 0.0, "card": 0.0})
        bucket["card"] += amount
        category = t.get("category") or "Other/Unclassified"
        category_totals[category] = category_totals.get(category, 0.0) + amount

    months = sorted(monthly)
    series = [
        {
            "month": month,
            "bank": round(monthly[month]["bank"], 2),
            "card": round(monthly[month]["card"], 2),
            "total": round(monthly[month]["bank"] + monthly[month]["card"], 2),
        }
        for month in months
    ]

    total_combined = round(sum(row["total"] for row in series), 2)
    average_monthly = round(total_combined / len(series), 2) if series else 0

    categories = sorted(
        ({"category": name, "amount": round(amount, 2)} for name, amount in category_totals.items()),
        key=lambda row: -row["amount"],
    )

    return {
        "months": series,
        "categories": categories,
        "totalCombined": total_combined,
        "averageMonthly": average_monthly,
    }


def build_bank_html(payload):
    payload_json = json.dumps(payload, ensure_ascii=True)
    return apply_polish(BANK_TEMPLATE.replace("__BANK_DATA__", payload_json))


HTML_TEMPLATE = r"""<!doctype html>
<html lang="en">
<head>
  <meta charset="utf-8">
  <meta name="viewport" content="width=device-width, initial-scale=1">
  <title>__APP_TITLE__</title>
  <style>
    :root {
      --bg: #f6f7f9;
      --panel: #ffffff;
      --ink: #172033;
      --muted: #64748b;
      --line: #d9dee8;
      --accent: #246bfe;
      --green: #16865f;
      --amber: #b7791f;
      --red: #b42318;
      --shadow: 0 8px 24px rgba(15, 23, 42, 0.08);
    }

    * { box-sizing: border-box; }
    body {
      margin: 0;
      background: var(--bg);
      color: var(--ink);
      font-family: Inter, Segoe UI, Roboto, Arial, sans-serif;
      line-height: 1.4;
    }

    header {
      position: relative;
      background:
        linear-gradient(90deg, rgba(18, 32, 51, 0.78), rgba(18, 32, 51, 0.34)),
        url("Rainbow Background.jpg") center / cover no-repeat;
      color: white;
      padding: 14px 28px;
      border-bottom: 4px solid #19a974;
    }

    header h1 {
      margin: 0 0 6px;
      font-size: 24px;
      font-weight: 750;
      letter-spacing: 0;
    }

    header p {
      margin: 0;
      color: #d5deea;
      font-size: 14px;
    }

    header .nav-links {
      position: absolute;
      top: 16px;
      right: 28px;
      display: flex;
      gap: 8px;
    }

    header .nav-links a {
      display: inline-block;
      color: white;
      font-size: 13px;
      font-weight: 700;
      text-decoration: none;
      border: 1px solid rgba(255, 255, 255, 0.55);
      border-radius: 6px;
      padding: 5px 9px;
      background: rgba(255, 255, 255, 0.14);
    }

    main {
      width: min(1480px, calc(100vw - 32px));
      margin: 20px auto 40px;
    }

    .sticky-summary {
      position: sticky;
      top: 0;
      z-index: 20;
      background: rgba(246, 247, 249, 0.96);
      border-bottom: 1px solid var(--line);
      padding: 10px 0 12px;
      margin-bottom: 16px;
      backdrop-filter: blur(8px);
    }

    .toolbar {
      display: grid;
      grid-template-columns: repeat(4, minmax(180px, 1fr));
      gap: 10px;
      align-items: end;
      margin-bottom: 10px;
    }

    .filter {
      background: var(--panel);
      border: 1px solid var(--line);
      border-radius: 8px;
      padding: 8px 10px;
      box-shadow: var(--shadow);
    }

    label {
      display: block;
      color: var(--muted);
      font-size: 11px;
      font-weight: 700;
      margin-bottom: 5px;
      text-transform: uppercase;
    }

    select,
    input {
      width: 100%;
      border: 1px solid var(--line);
      border-radius: 6px;
      padding: 7px 9px;
      color: var(--ink);
      background: white;
      font: inherit;
      font-size: 13px;
    }

    .kpis {
      display: grid;
      grid-template-columns: repeat(5, minmax(160px, 1fr));
      gap: 10px;
      margin-bottom: 0;
    }

    .kpi {
      background: var(--panel);
      border: 1px solid var(--line);
      border-radius: 8px;
      padding: 11px 12px;
      box-shadow: var(--shadow);
      min-height: 78px;
    }

    .kpi span {
      display: block;
      color: var(--muted);
      font-size: 11px;
      font-weight: 700;
      text-transform: uppercase;
    }

    .kpi strong {
      display: block;
      margin-top: 7px;
      font-size: clamp(17px, 1.6vw, 24px);
      line-height: 1.1;
      overflow-wrap: anywhere;
    }

    .kpi small {
      display: block;
      margin-top: 4px;
      color: var(--muted);
      font-size: 11px;
    }

    .person-panel {
      display: grid;
      grid-template-columns: 64px 1fr;
      gap: 10px;
      align-items: center;
      background: var(--panel);
      border: 1px solid var(--line);
      border-radius: 8px;
      box-shadow: var(--shadow);
      padding: 8px 10px;
      margin-bottom: 18px;
    }

    .toolbar .person-panel {
      margin-bottom: 0;
      min-height: 72px;
    }

    .person-panel img {
      width: 58px;
      height: 58px;
      object-fit: cover;
      border-radius: 8px;
      border: 1px solid var(--line);
      background: #eef2f7;
    }

    .person-panel span {
      display: block;
      color: var(--muted);
      font-size: 11px;
      font-weight: 700;
      text-transform: uppercase;
    }

    .person-panel strong {
      display: block;
      margin-top: 4px;
      font-size: 18px;
    }

    .grid {
      display: grid;
      grid-template-columns: repeat(12, 1fr);
      gap: 14px;
    }

    .panel {
      background: var(--panel);
      border: 1px solid var(--line);
      border-radius: 8px;
      box-shadow: var(--shadow);
      padding: 16px;
      min-height: 320px;
    }

    .span-4 { grid-column: span 4; }
    .span-5 { grid-column: span 5; }
    .span-6 { grid-column: span 6; }
    .span-7 { grid-column: span 7; }
    .span-12 { grid-column: span 12; }

    /* Section nav: shows one cluster of panels at a time instead of all N
       stacked in one long scroll. Panels carry a data-section attribute;
       JS toggles which cluster is visible and remembers the choice in
       localStorage. Same pattern as the Mutual Fund Analytics dashboard. */
    .dashboard-body { display: flex; align-items: flex-start; gap: 16px; }
    .side-nav {
      display: flex;
      flex-direction: column;
      gap: 6px;
      width: 190px;
      flex-shrink: 0;
      position: sticky;
      top: 0;
      max-height: calc(100vh - 24px);
      overflow-y: auto;
    }
    .side-nav button {
      text-align: left;
      padding: 10px 12px;
      border: 1px solid var(--line);
      border-radius: 8px;
      background: var(--panel);
      color: var(--ink);
      font: inherit;
      font-size: 13px;
      font-weight: 700;
      cursor: pointer;
      box-shadow: var(--shadow);
    }
    .side-nav button:hover:not(.active) { border-color: #19a974; }
    .side-nav button.active { background: #19a974; color: white; border-color: #19a974; }
    #panelGrid { flex: 1; min-width: 0; }

    /* Sub-nav: nested click-to-filter row for sections with several panels
       covering related-but-distinct views - lets one panel show at a time. */
    .sub-nav { grid-column: span 12; display: flex; flex-wrap: wrap; gap: 8px; margin: -4px 0 -6px; }
    .sub-nav button {
      padding: 8px 14px;
      border: 1px solid var(--line);
      border-radius: 999px;
      background: var(--panel);
      color: var(--ink);
      font: inherit;
      font-size: 13px;
      font-weight: 700;
      cursor: pointer;
    }
    .sub-nav button:hover:not(.active) { border-color: #19a974; }
    .sub-nav button.active { background: #19a974; color: white; border-color: #19a974; }

    @media (max-width: 900px) {
      .dashboard-body { flex-direction: column; }
      .side-nav { flex-direction: row; width: 100%; overflow-x: auto; position: static; max-height: none; }
    }

    .panel h2 {
      margin: 0 0 12px;
      font-size: 17px;
      font-weight: 750;
    }

    svg {
      display: block;
      width: 100%;
      min-height: 260px;
    }

    .trend-panel {
      display: flex;
      flex-direction: column;
    }

    #trendChart {
      flex: 1;
      min-height: 360px;
    }

    .legend {
      display: flex;
      flex-wrap: wrap;
      gap: 8px 14px;
      margin-top: 12px;
      color: var(--muted);
      font-size: 12px;
    }

    .legend i {
      display: inline-block;
      width: 10px;
      height: 10px;
      border-radius: 2px;
      margin-right: 6px;
      vertical-align: -1px;
    }

    .table-tools {
      display: grid;
      grid-template-columns: 1fr auto;
      gap: 10px;
      margin-bottom: 10px;
    }

    .table-wrap {
      overflow: auto;
      border: 1px solid var(--line);
      border-radius: 8px;
      max-height: 420px;
    }

    table {
      width: 100%;
      border-collapse: collapse;
      min-width: 860px;
      font-size: 13px;
    }

    th,
    td {
      padding: 10px 12px;
      border-bottom: 1px solid var(--line);
      text-align: left;
      white-space: nowrap;
    }

    th {
      position: sticky;
      top: 0;
      z-index: 1;
      background: #eef2f7;
      color: var(--muted);
      cursor: pointer;
      user-select: none;
    }

    tr:hover td { background: #f8fafc; }
    .num { text-align: right; font-variant-numeric: tabular-nums; }
    tr.risk-flag td { background: #fff7ed; }
    tr.risk-flag td:first-child { border-left: 3px solid #d97706; font-weight: 700; }
	#jewelleryTable th,
	#jewelleryTable td {
  	text-align: center;
	}
    #jewelleryTable {
      min-width: 0;
      table-layout: fixed;
    }
    #jewelleryTable th,
    #jewelleryTable td {
      white-space: normal;
      overflow-wrap: anywhere;
      padding: 8px 6px;
    }
    #dematTable th,
    #dematTable td {
      text-align: center;
    }
    #dematTable {
      min-width: 0;
      table-layout: fixed;
    }
    #dematTable th,
    #dematTable td {
      white-space: normal;
      overflow-wrap: anywhere;
      padding: 8px 6px;
    }
    .empty { fill: #94a3b8; font-size: 14px; }

    .footnote {
      color: var(--muted);
      font-size: 12px;
      margin: 16px 0 0;
    }

    @media (max-width: 1100px) {
      .toolbar { grid-template-columns: repeat(2, minmax(180px, 1fr)); }
      .kpis { grid-template-columns: repeat(2, minmax(160px, 1fr)); }
      .span-4, .span-5, .span-6, .span-7 { grid-column: span 12; }
    }

    @media (max-width: 640px) {
      header { padding: 14px 28px; }
      main { width: min(100vw - 20px, 1480px); }
      .toolbar, .kpis { grid-template-columns: 1fr; }
      .person-panel { grid-template-columns: 72px 1fr; }
      .person-panel img { width: 64px; height: 64px; }
    }
  </style>
</head>
<body>
  <header>
    <h1>Wealth Analytics</h1>
    <p id="sourceLabel"></p>
    <div class="nav-links">
      <a href="home_dashboard.html">Home</a>
      <a href="mfc_dashboard.html">Mutual Fund</a>
      <a href="ulip_dashboard.html">ULIP</a>
      <a href="insurance_dashboard.html">Insurance</a>
      <a href="tax_dashboard.html">Income Tax</a>
      <a href="bank_dashboard.html">Spend Analytics</a>
    </div>
  </header>

  <main>
    <div class="sticky-summary">
      <section class="toolbar" aria-label="Dashboard filters">
        <div class="filter">
          <label for="typeFilter">Investment Type</label>
          <select id="typeFilter"></select>
        </div>
        <div class="filter">
          <label for="bankFilter">Platform</label>
          <select id="bankFilter"></select>
        </div>
        <div class="filter">
          <label for="accountFilter">Account Of</label>
          <select id="accountFilter"></select>
        </div>
        <div class="person-panel" aria-label="Selected account photo">
          <img id="personPhoto" src="All.JPG" alt="Selected account photo">
          <div>
            <span>Selected Account</span>
            <strong id="personName">Family</strong>
          </div>
        </div>
      </section>

      <section class="kpis">
        <article class="kpi"><span>Net Worth</span><strong id="kpiNetWorth"></strong><small id="kpiNetWorthDelta">Investments plus jewellery</small></article>
        <article class="kpi"><span>Investments</span><strong id="kpiInvestment"></strong><small id="kpiInvestmentCount"></small></article>
        <article class="kpi"><span>Jewellery</span><strong id="kpiJewellery"></strong><small id="kpiJewelleryCount"></small></article>
        <article class="kpi"><span>Portfolio Trend</span><strong id="kpiTrend"></strong><small>First to latest trend point</small></article>
        <article class="kpi"><span>Largest Holding</span><strong id="kpiLargest"></strong><small id="kpiLargestLabel"></small></article>
      </section>
    </div>

    <div class="dashboard-body">
      <nav class="side-nav" id="sectionNav">
        <button type="button" data-section="overview">Overview</button>
        <button type="button" data-section="breakdown">Breakdown</button>
        <button type="button" data-section="holdings">Holdings</button>
      </nav>
      <section class="grid" id="panelGrid">
      <article class="panel span-6" data-section="overview">
        <h2>Investment Mix</h2>
        <svg id="typeChart" viewBox="0 0 520 300" role="img"></svg>
        <div class="legend" id="typeLegend"></div>
      </article>
      <article class="panel span-6" data-section="overview">
        <h2>Family Allocation</h2>
        <svg id="familyChart" viewBox="0 0 520 300" role="img"></svg>
        <div class="legend" id="familyLegend"></div>
      </article>
      <article class="panel span-12 trend-panel" data-section="overview">
        <h2>Investment Trend of Mutual Funds &amp; ULIP</h2>
        <svg id="trendChart" viewBox="0 0 1400 460" role="img"></svg>
        <p class="footnote">Mutual Funds is monthly (reconstructed from transaction history + historical NAV). ULIP only updates when a new ICICI Pru statement is on file (about once a year), so it - and Total - step rather than move smoothly between statement dates.</p>
      </article>
      <article class="panel span-12 trend-panel" data-section="overview">
        <h2>Net Worth Trend</h2>
        <svg id="networthChart" viewBox="0 0 1400 460" role="img"></svg>
        <p class="footnote">One snapshot per day is recorded in networth_history.csv each time the dashboard is refreshed. This chart responds to the Account filter only.</p>
      </article>
      <article class="panel span-4" data-section="breakdown">
        <h2>Platform Exposure</h2>
        <svg id="bankChart" viewBox="0 0 420 300" role="img"></svg>
      </article>
      <article class="panel span-4" data-section="breakdown">
        <h2>Jewellery by Type</h2>
        <svg id="jewelleryChart" viewBox="0 0 420 300" role="img"></svg>
      </article>
      <article class="panel span-4" data-section="breakdown">
        <h2>Upcoming Maturities</h2>
        <svg id="maturityChart" viewBox="0 0 420 300" role="img"></svg>
      </article>
      <div class="sub-nav" data-parent-section="holdings">
        <button type="button" data-subsection="investmentDetails">Investment Details</button>
        <button type="button" data-subsection="dematHoldings">Demat Holdings</button>
        <button type="button" data-subsection="jewelleryDetails">Jewellery Details</button>
      </div>
      <article class="panel span-12" data-section="holdings" data-subsection="investmentDetails">
        <h2>Investment Details</h2>
        <div class="table-tools">
          <input id="searchInvestments" placeholder="Search investments">
          <button type="button" class="export-btn" data-table="investmentTable" data-filename="investments.csv">Export CSV</button>
          <span id="rowCount" class="footnote"></span>
        </div>
        <div class="table-wrap">
          <table id="investmentTable"></table>
        </div>
      </article>
      <article class="panel span-12" data-section="holdings" data-subsection="dematHoldings">
        <h2>Demat Holdings</h2>
        <div class="table-tools">
          <button type="button" class="export-btn" data-table="dematTable" data-filename="demat_holdings.csv">Export CSV</button>
        </div>
        <div class="table-wrap">
          <table id="dematTable"></table>
        </div>
        <p class="footnote">Rows highlighted amber hold more than 15% of the demat portfolio's value in a single stock.</p>
      </article>
      <article class="panel span-12" data-section="holdings" data-subsection="jewelleryDetails">
        <h2>Jewellery Details</h2>
        <div class="table-tools">
          <input id="searchJewellery" placeholder="Search jewellery">
          <span id="jewelRowCount" class="footnote"></span>
        </div>
        <div class="table-wrap">
          <table id="jewelleryTable"></table>
        </div>
      </article>
      </section>
    </div>

    <p class="footnote">Dashboard generated from the local Excel workbook. Refresh the page after rerunning the script to see workbook changes.</p>
  </main>

  <script>
    const DATA = __DASHBOARD_DATA__;
    const colours = DATA.colours;
    const state = {
      sortInvestment: { key: "Current Value", direction: -1 },
      sortJewellery: { key: "Value Current", direction: -1 },
    };
    const photoFiles = {
      All: "All.JPG",
      Person D: "Person D.JPG",
      Person A: "Person A.JPG",
      Person B: "Person B.JPG",
      Tanmay: "Tanmay.JPG",
      Person C: "Person C.jpg",
    };

    const money = window.__wdMoney(new Intl.NumberFormat("en-IN", {
      style: "currency",
      currency: "INR",
      maximumFractionDigits: 0,
    }));
    const number = new Intl.NumberFormat("en-IN", { maximumFractionDigits: 2 });
    const wholeNumber = new Intl.NumberFormat("en-IN", { maximumFractionDigits: 0 });
    const monthYear = new Intl.DateTimeFormat("en-US", {
      month: "short",
      year: "numeric",
    });
    const pct = new Intl.NumberFormat("en-IN", {
      style: "percent",
      maximumFractionDigits: 1,
    });

    const byId = (id) => document.getElementById(id);
    const valueOf = (row, key) => Number(row[key] || 0);
    const labelOf = (value) => value === null || value === undefined || value === "" ? "Unspecified" : String(value);

    // CSV export: each table's render function calls registerCsvExport()
    // with the exact columns/rows it just drew, so the Export CSV button
    // always downloads what's currently on screen (filtered/sorted).
    function registerCsvExport(tableId, columns, rows) {
      window.__csvExports = window.__csvExports || {};
      window.__csvExports[tableId] = { columns, rows };
    }
    function wireExportButtons() {
      document.querySelectorAll(".export-btn[data-table]").forEach((btn) => {
        btn.addEventListener("click", () => {
          const info = (window.__csvExports || {})[btn.dataset.table];
          if (!info) return;
          window.wdExportCsv(btn.dataset.filename || (btn.dataset.table + ".csv"), info.columns, info.rows);
        });
      });
    }

    function init() {
      byId("sourceLabel").textContent = `Source: ${DATA.sourceFile} | ${new Date().toLocaleString()}`;
      syncFilters();

      ["typeFilter", "bankFilter", "accountFilter"].forEach((id) => {
        byId(id).addEventListener("change", () => {
          syncFilters(id);
          render();
        });
      });

      ["searchInvestments", "searchJewellery"].forEach((id) => {
        byId(id).addEventListener("input", render);
        byId(id).addEventListener("change", render);
      });

      byId("personPhoto").addEventListener("error", () => {
        byId("personPhoto").src = photoFiles.All;
      });

      render();
    }

    function populateFilter(id, values) {
      const select = byId(id);
      const unique = [...new Set(values.filter(Boolean))].sort((a, b) => a.localeCompare(b));
      const allLabel = id === "accountFilter" ? "Family" : "All";
      select.innerHTML = `<option value="All">${allLabel}</option>` + unique.map((value) => `<option>${escapeHtml(value)}</option>`).join("");
    }

    function syncFilters(changedId = null) {
      const current = {
        typeFilter: byId("typeFilter").value || "All",
        bankFilter: byId("bankFilter").value || "All",
        accountFilter: byId("accountFilter").value || "All",
      };

      updateFilterOptions("typeFilter", "Type", current, changedId);
      updateFilterOptions("accountFilter", "Account of", current, changedId);
      updateFilterOptions("bankFilter", "Platform", current, changedId);
    }

    function updateFilterOptions(id, key, current, changedId) {
      if (id === changedId) return;

      const rows = DATA.investments.filter((row) => {
        return (id === "typeFilter" || current.typeFilter === "All" || labelOf(row.Type) === current.typeFilter)
          && (id === "bankFilter" || current.bankFilter === "All" || labelOf(row.Platform) === current.bankFilter)
          && (id === "accountFilter" || current.accountFilter === "All" || labelOf(row["Account of"]) === current.accountFilter);
      });

      populateFilter(id, rows.map((row) => labelOf(row[key])));
      const select = byId(id);
      const previous = current[id];
      const stillAvailable = [...select.options].some((option) => option.value === previous);
      select.value = stillAvailable ? previous : "All";
    }

    function updatePersonPhoto() {
      const account = byId("accountFilter").value || "All";
      const fileKey = account === "All" ? "All" : account;
      const displayName = account === "All" ? "Family" : account;
      byId("personName").textContent = displayName;
      byId("personPhoto").src = photoFiles[fileKey] || photoFiles.All;
      byId("personPhoto").alt = `${displayName} photo`;
    }

    function filteredInvestments() {
      const type = byId("typeFilter").value;
      const bank = byId("bankFilter").value;
      const account = byId("accountFilter").value;

      return DATA.investments.filter((row) => {
        return (type === "All" || labelOf(row.Type) === type)
          && (bank === "All" || labelOf(row.Platform) === bank)
          && (account === "All" || labelOf(row["Account of"]) === account);
      });
    }

    function render() {
      const investments = filteredInvestments();
      const selectedAccount = byId("accountFilter").value || "All";
      const unfilteredView = byId("typeFilter").value === "All" && byId("bankFilter").value === "All";
      // Home reads its Net Worth/Investments KPIs straight from DATA.summary
      // (computed once, server-side, by WealthCalculator.summary() over the
      // full unfiltered dataset). When every filter here is at its default
      // "All", this dashboard's totals describe the exact same rows, so we
      // read the same DATA.summary figures instead of re-summing client-side
      // - that makes "matches Home" a guarantee rather than a coincidence of
      // both sides happening to filter to nothing. Any filter actually
      // narrowing the view (Type/Platform/Account) is a genuinely different,
      // smaller number that Home doesn't show, so it still needs the
      // client-side sum over the filtered rows.
      const fullyUnfiltered = unfilteredView && selectedAccount === "All";
      const totalInvestment = fullyUnfiltered ? (DATA.summary.investments || 0) : sum(investments, "Current Value");
      const totalJewellery = sum(DATA.jewellery, "Value Current");
      const includeJewellery = selectedAccount === "All" || selectedAccount === "Person A";
      const netWorth = fullyUnfiltered
        ? (DATA.summary.netWorth || 0)
        : totalInvestment + (includeJewellery ? totalJewellery : 0);
      const largest = [...investments].sort((a, b) => valueOf(b, "Current Value") - valueOf(a, "Current Value"))[0];

      byId("kpiNetWorth").textContent = money.format(netWorth);
      byId("kpiInvestment").textContent = money.format(totalInvestment);
      byId("kpiInvestmentCount").textContent = `${investments.length} filtered holdings`;
      byId("kpiJewellery").textContent = money.format(totalJewellery);
      byId("kpiJewelleryCount").textContent = `${DATA.jewellery.length} jewellery records`;
      byId("kpiTrend").textContent = pct.format(DATA.summary.trendGrowth || 0);
      byId("kpiLargest").textContent = money.format(largest ? valueOf(largest, "Current Value") : 0);
      byId("kpiLargestLabel").textContent = largest ? `${labelOf(largest.Type)} | ${labelOf(largest.Platform)}` : "No matching holding";
      updatePersonPhoto();

      const accountKey = selectedAccount === "All" ? "Family" : selectedAccount;
      const historyRows = (DATA.networthHistory || [])
        .filter((row) => labelOf(row.Account) === accountKey)
        .sort((a, b) => String(a.Date).localeCompare(String(b.Date)));
      updateNetWorthDelta(historyRows, unfilteredView);
      drawNetWorthChart("networthChart", historyRows);

      drawMultiLineChart("trendChart", DATA.trend, "Date", ["Mutual Funds", "ULIP", "Total"]);
      drawDonutChart("typeChart", "typeLegend", groupSum(investments, "Type", "Current Value"));
      drawDonutChart("familyChart", "familyLegend", groupSum(DATA.investments, "Account of", "Current Value"));
      drawBarChart("bankChart", groupSum(investments, "Platform", "Current Value").slice(0, 8), "Current Value");
      drawBarChart("jewelleryChart", groupSum(DATA.jewellery, "Type", "Value Current"), "Value Current");
      drawMaturityChart("maturityChart", investments);
      renderDematTable(DATA.dematHoldings || []);
      renderInvestmentTable(investments);
      renderJewelleryTable(DATA.jewellery);
    }

    function formatShortDate(value) {
      const date = new Date(value);
      if (Number.isNaN(date.getTime())) return String(value || "");
      return date.toLocaleDateString("en-GB", { day: "2-digit", month: "short", year: "2-digit" });
    }

    function updateNetWorthDelta(rows, unfilteredView) {
      const element = byId("kpiNetWorthDelta");
      if (!unfilteredView || rows.length < 2) {
        element.textContent = "Investments plus jewellery";
        element.style.color = "";
        return;
      }
      const latest = rows[rows.length - 1];
      const previous = rows[rows.length - 2];
      const change = valueOf(latest, "NetWorth") - valueOf(previous, "NetWorth");
      const base = valueOf(previous, "NetWorth");
      const pctText = base ? ` (${change >= 0 ? "+" : "-"}${Math.abs((change / base) * 100).toFixed(1)}%)` : "";
      element.textContent = `${change >= 0 ? "▲" : "▼"} ${compactMoney(Math.abs(change))}${pctText} since ${formatShortDate(previous.Date)}`;
      element.style.color = change >= 0 ? "#15803d" : "#b91c1c";
    }

    function drawNetWorthChart(id, rows) {
      const svg = byId(id);
      const points = rows
        .map((row) => ({ label: formatShortDate(row.Date), y: valueOf(row, "NetWorth") }))
        .filter((point) => point.y > 0);

      if (points.length < 2) {
        return drawEmpty(svg, "Snapshot history has started. Refresh the dashboard over the coming weeks to build this trend.");
      }

      const width = 1400;
      const height = 460;
      const pad = { left: 96, right: 48, top: 42, bottom: 74 };
      const plotWidth = width - pad.left - pad.right;
      const plotHeight = height - pad.top - pad.bottom;
      const values = points.map((point) => point.y);
      const rawMax = Math.max(...values);
      const rawMin = Math.min(...values);
      const headroom = (rawMax - rawMin) * 0.15 || rawMax * 0.05 || 1;
      const maxY = rawMax + headroom;
      const minY = Math.max(0, rawMin - headroom);
      const spanY = maxY - minY || 1;
      const xScale = (index) => pad.left + (index / Math.max(points.length - 1, 1)) * plotWidth;
      const yScale = (value) => height - pad.bottom - ((value - minY) / spanY) * plotHeight;
      const tickCount = 5;
      const yTicks = Array.from({ length: tickCount }, (_, i) => minY + (spanY * i) / (tickCount - 1));

      const coords = points.map((point, index) => [xScale(index), yScale(point.y)]);
      let path = `M ${coords[0][0].toFixed(2)} ${coords[0][1].toFixed(2)}`;
      for (let i = 0; i < coords.length - 1; i += 1) {
        const [x0, y0] = coords[i];
        const [x1, y1] = coords[i + 1];
        const mx = (x0 + x1) / 2;
        path += ` C ${mx.toFixed(2)} ${y0.toFixed(2)}, ${mx.toFixed(2)} ${y1.toFixed(2)}, ${x1.toFixed(2)} ${y1.toFixed(2)}`;
      }
      const areaPath = `${path} L ${coords[coords.length - 1][0].toFixed(2)} ${height - pad.bottom} L ${coords[0][0].toFixed(2)} ${height - pad.bottom} Z`;

      const maxLabels = 7;
      const labelStep = Math.max(1, Math.ceil((points.length - 1) / (maxLabels - 1)));
      const xAxisLabels = points
        .map((point, index) => ({ point, index }))
        .filter(({ index }) => index % labelStep === 0 || index === points.length - 1);

      const valueLabelStep = points.length > 14 ? 2 : 1;
      const lineColour = colours[0];

      svg.innerHTML = `
        <rect x="${pad.left}" y="${pad.top}" width="${plotWidth}" height="${plotHeight}" fill="#f8fafc" rx="6"/>
        ${yTicks.map((tick) => `
          <line x1="${pad.left}" x2="${width - pad.right}" y1="${yScale(tick).toFixed(2)}" y2="${yScale(tick).toFixed(2)}" stroke="#e2e8f0" stroke-dasharray="${tick === minY ? "0" : "3,3"}"/>
          <text x="${pad.left - 10}" y="${(yScale(tick) + 4).toFixed(2)}" text-anchor="end" font-size="13" fill="#64748b">${escapeHtml(compactMoney(tick))}</text>
        `).join("")}
        <path d="${areaPath}" fill="${lineColour}" opacity="0.08"/>
        <path d="${path}" fill="none" stroke="${lineColour}" stroke-width="3"/>
        ${coords.map(([x, y], index) => `
          <circle cx="${x.toFixed(2)}" cy="${y.toFixed(2)}" r="4.5" fill="${lineColour}">
            <title>${escapeHtml(points[index].label)}: ${escapeHtml(compactMoney(points[index].y))}</title>
          </circle>
          ${index % valueLabelStep === 0 || index === points.length - 1
            ? `<text x="${x.toFixed(2)}" y="${(y - 12).toFixed(2)}" text-anchor="middle" font-size="12.5" font-weight="700" fill="#334155">${escapeHtml(compactMoney(points[index].y))}</text>`
            : ""}
        `).join("")}
        ${xAxisLabels.map(({ point, index }) => `
          <text x="${xScale(index).toFixed(2)}" y="${height - pad.bottom + 26}" text-anchor="middle" font-size="13" fill="#64748b">${escapeHtml(point.label)}</text>
        `).join("")}
      `;
    }

    function sum(rows, key) {
      return rows.reduce((total, row) => total + valueOf(row, key), 0);
    }

    function groupSum(rows, groupKey, valueKey) {
      const grouped = new Map();
      rows.forEach((row) => {
        const key = labelOf(row[groupKey]);
        grouped.set(key, (grouped.get(key) || 0) + valueOf(row, valueKey));
      });
      return [...grouped.entries()]
        .map(([label, value]) => ({ label, value }))
        .sort((a, b) => b.value - a.value);
    }

    function drawEmpty(svg, text) {
      svg.innerHTML = `<text class="empty" x="50%" y="50%" dominant-baseline="middle" text-anchor="middle">${escapeHtml(text)}</text>`;
    }

    // Investment Trend-specific: always Lakhs (never Cr), unlike the shared
    // compactMoney() used elsewhere on this dashboard - values here span a
    // wide enough range that switching units at 1Cr made the axis/labels
    // harder to compare at a glance.
    function compactLakh(value) {
      return `${Math.round(value / 100000)}L`;
    }

    function drawMultiLineChart(id, rows, xKey, seriesKeys) {
      const svg = byId(id);
      const width = 1400;
      const height = 460;
      const pad = { left: 64, right: 48, top: 60, bottom: 74 };
      const series = seriesKeys.map((key, seriesIndex) => ({
        key,
        colour: colours[seriesIndex % colours.length],
        points: rows.map((row, index) => ({
          index,
          x: row[xKey],
          label: formatMonthYear(row[xKey]),
          y: valueOf(row, key),
        })).filter((point) => point.y > 0),
      })).filter((item) => item.points.length > 1);

      if (!series.length) return drawEmpty(svg, "Not enough trend data");

      const allValues = series.flatMap((item) => item.points.map((point) => point.y));
      const yAxisCeiling = 500;
      const maxY = Math.max(yAxisCeiling, Math.max(...allValues));
      const yAxisFloor = 40;
      const minY = Math.min(yAxisFloor, Math.min(...allValues));
      const spanY = maxY - minY || 1;
      const pointCount = Math.max(...series.map((item) => item.points.length));
      const plotWidth = width - pad.left - pad.right;
      const plotHeight = height - pad.top - pad.bottom;
      const xScale = (index) => pad.left + (index / Math.max(pointCount - 1, 1)) * plotWidth;
      const yScale = (value) => height - pad.bottom - ((value - minY) / spanY) * plotHeight;
      const tickCount = 5;
      const yTicks = Array.from({ length: tickCount }, (_, i) => minY + (spanY * i) / (tickCount - 1));

      // Smoothed path using simple cubic bezier through points for a cleaner line.
      const smoothPath = (points) => {
        if (points.length < 2) return "";
        const coords = points.map((point, index) => [xScale(index), yScale(point.y)]);
        let d = `M ${coords[0][0].toFixed(2)} ${coords[0][1].toFixed(2)}`;
        for (let i = 0; i < coords.length - 1; i += 1) {
          const [x0, y0] = coords[i];
          const [x1, y1] = coords[i + 1];
          const mx = (x0 + x1) / 2;
          d += ` C ${mx.toFixed(2)} ${y0.toFixed(2)}, ${mx.toFixed(2)} ${y1.toFixed(2)}, ${x1.toFixed(2)} ${y1.toFixed(2)}`;
        }
        return d;
      };

      // Thin x-axis labels so they never overlap: show at most ~7 evenly spaced ticks.
      const labelPoints = series[0].points;
      const maxLabels = 7;
      const labelStep = Math.max(1, Math.ceil((labelPoints.length - 1) / (maxLabels - 1)));
      const lastLabelIndex = labelPoints.length - 1;
      const xAxisLabels = labelPoints
        .map((point, index) => ({ point, index }))
        .filter(({ index }) => index % labelStep === 0 || index === lastLabelIndex)
        // Drop any tick that sits too close to the final tick so the last label never overlaps its neighbour.
        .filter(({ index }, arrayIndex, array) => {
          if (index === lastLabelIndex) return true;
          const isSecondToLast = arrayIndex === array.length - 2 && array[array.length - 1].index === lastLabelIndex;
          return !isSecondToLast || lastLabelIndex - index >= Math.max(2, Math.round(labelStep * 0.6));
        });

      // Only label points 6 months apart (data is monthly, so every 6th
      // point), anchored to the most recent point so "now" is always
      // labelled - instead of every other point, which produced well over
      // 100 overlapping value labels across 3 series. Hover still shows the
      // exact value for every point via the <title> on each circle marker.
      const totalKey = "Total";
      const emphasisSeries = series.find((item) => item.key === totalKey) || series[series.length - 1];
      const valueLabelStepMonths = 6;
      const labelIndexSet = new Set();
      for (let i = pointCount - 1; i >= 0; i -= valueLabelStepMonths) {
        labelIndexSet.add(i);
      }

      svg.innerHTML = `
        <rect x="${pad.left}" y="${pad.top}" width="${plotWidth}" height="${plotHeight}" fill="#f8fafc" rx="6"/>
        ${yTicks.map((tick) => `
          <line x1="${pad.left}" x2="${width - pad.right}" y1="${yScale(tick).toFixed(2)}" y2="${yScale(tick).toFixed(2)}" stroke="#e2e8f0" stroke-dasharray="${tick === minY ? '0' : '3,3'}"/>
          <text x="${pad.left - 10}" y="${yScale(tick).toFixed(2)}" dy="3" text-anchor="end" fill="#64748b" font-size="10">${compactLakh(tick)}</text>
        `).join("")}
        ${series.map((item) => {
          if (item.key !== totalKey) return "";
          const coords = item.points.map((point, index) => [xScale(index), yScale(point.y)]);
          const top = smoothPath(item.points);
          const base = `L ${coords[coords.length - 1][0].toFixed(2)} ${yScale(minY).toFixed(2)} L ${coords[0][0].toFixed(2)} ${yScale(minY).toFixed(2)} Z`;
          return `<path d="${top} ${base}" fill="${item.colour}" fill-opacity="0.08" stroke="none"/>`;
        }).join("")}
        ${series.map((item) => `<path d="${smoothPath(item.points)}" fill="none" stroke="${item.colour}" stroke-width="${item.key === totalKey ? 3 : 2}" stroke-linecap="round" stroke-linejoin="round"/>`).join("")}
        ${series.map((item) => item.points.map((point, index) => {
          const cx = xScale(index);
          const cy = yScale(point.y);
          const isLast = index === item.points.length - 1;
          return `<circle cx="${cx.toFixed(2)}" cy="${cy.toFixed(2)}" r="${isLast ? 4 : 2.5}" fill="white" stroke="${item.colour}" stroke-width="${isLast ? 2.5 : 1.5}"><title>${escapeHtml(item.key)} | ${escapeHtml(point.label)}: ${money.format(point.y)}</title></circle>`;
        }).join("")).join("")}
        ${series.map((item, seriesIndex) => item.points.map((point, index) => {
          const isLast = index === item.points.length - 1;
          if (!isLast && !labelIndexSet.has(index)) return "";
          const cx = xScale(index);
          const cy = yScale(point.y);
          // Stagger each series' labels vertically so they don't collide when values are close together.
          const rowOffset = seriesIndex * 10;
          const isNearRightEdge = index >= pointCount - 2;
          const isNearLeftEdge = index === 0;
          const anchor = isNearRightEdge ? "end" : isNearLeftEdge ? "start" : "middle";
          const labelX = isNearRightEdge ? Math.min(cx, width - pad.right) : isNearLeftEdge ? Math.max(cx, pad.left) : cx;
          const fontWeight = item.key === totalKey ? "700" : "600";
          const fontSize = item.key === totalKey ? 11 : 9.5;
          // Clamp so a label stacked above a point near the very top of the
          // chart (highest value + largest rowOffset) never gets pushed
          // above y=0, where the SVG's default overflow:hidden would clip
          // off the top of the digits.
          const labelY = Math.max(cy - 7 - rowOffset, 12);
          return `<text class="value-label-halo" x="${labelX.toFixed(2)}" y="${labelY.toFixed(2)}" text-anchor="${anchor}" fill="${item.colour}" font-size="${fontSize}" font-weight="${fontWeight}" stroke="white" stroke-width="3" paint-order="stroke" stroke-linejoin="round">${compactLakh(point.y)}</text>`;
        }).join("")).join("")}
        <line x1="${pad.left}" x2="${width - pad.right}" y1="${(height - pad.bottom).toFixed(2)}" y2="${(height - pad.bottom).toFixed(2)}" stroke="#cbd5e1"/>
        ${xAxisLabels.map(({ point, index }) => {
          const isFirst = index === 0;
          const isLast = index === labelPoints.length - 1;
          const anchor = isFirst ? "start" : isLast ? "end" : "middle";
          const labelX = isLast ? width - pad.right : xScale(index);
          return `<text x="${labelX.toFixed(2)}" y="${height - pad.bottom + 18}" fill="#64748b" font-size="10" text-anchor="${anchor}">${escapeHtml(point.label)}</text>`;
        }).join("")}
        ${(() => {
          const legendItemWidth = 150;
          const legendTotalWidth = series.length * legendItemWidth;
          const legendStartX = pad.left + (plotWidth - legendTotalWidth) / 2;
          return series.map((item, index) => {
            const x = legendStartX + index * legendItemWidth;
            const y = height - 22;
            return `<line x1="${x}" x2="${x + 18}" y1="${y}" y2="${y}" stroke="${item.colour}" stroke-width="3" stroke-linecap="round"/><text x="${x + 25}" y="${y + 4}" fill="#334155" font-size="11" font-weight="600">${escapeHtml(item.key)}</text>`;
          }).join("");
        })()}
      `;
    }

    function formatMonthYear(value) {
      const date = new Date(value);
      if (Number.isNaN(date.getTime())) return labelOf(value);
      return monthYear.format(date);
    }

    function drawDonutChart(chartId, legendId, rows) {
      const svg = byId(chartId);
      const legend = byId(legendId);
      const total = rows.reduce((acc, row) => acc + row.value, 0);
      if (!total) {
        legend.innerHTML = "";
        return drawEmpty(svg, "No matching investments");
      }

      let angle = -90;
      const cx = 260;
      const cy = 145;
      const outer = 105;
      const inner = 58;
      const slices = rows.map((row, index) => {
        const portion = row.value / total;
        const start = angle;
        const end = angle + portion * 360;
        const middle = start + (end - start) / 2;
        const labelPoint = polar(cx, cy, (outer + inner) / 2, middle);
        const percentLabel = pct.format(portion);
        angle = end;
        return `<path d="${donutPath(cx, cy, outer, inner, start, end)}" fill="${colours[index % colours.length]}"><title>${escapeHtml(row.label)}: ${money.format(row.value)} | ${percentLabel}</title></path><text x="${labelPoint.x}" y="${labelPoint.y}" text-anchor="middle" dominant-baseline="middle" fill="white" font-size="10" font-weight="700">${percentLabel}</text>`;
      });

      svg.innerHTML = `
        ${slices.join("")}
        <circle cx="${cx}" cy="${cy}" r="${inner - 2}" fill="white"/>
        <text x="${cx}" y="${cy - 4}" text-anchor="middle" font-size="13" fill="#64748b">Total</text>
        <text x="${cx}" y="${cy + 18}" text-anchor="middle" font-size="18" font-weight="700" fill="#172033">${compactMoney(total)}</text>
      `;
      legend.innerHTML = rows.map((row, index) => `<span><i style="background:${colours[index % colours.length]}"></i>${escapeHtml(row.label)}</span>`).join("");
    }

    function donutPath(cx, cy, outer, inner, startAngle, endAngle) {
      const startOuter = polar(cx, cy, outer, endAngle);
      const endOuter = polar(cx, cy, outer, startAngle);
      const startInner = polar(cx, cy, inner, startAngle);
      const endInner = polar(cx, cy, inner, endAngle);
      const largeArc = endAngle - startAngle <= 180 ? "0" : "1";

      return [
        "M", startOuter.x, startOuter.y,
        "A", outer, outer, 0, largeArc, 0, endOuter.x, endOuter.y,
        "L", startInner.x, startInner.y,
        "A", inner, inner, 0, largeArc, 1, endInner.x, endInner.y,
        "Z"
      ].join(" ");
    }

    function polar(cx, cy, radius, angle) {
      const radians = (angle - 90) * Math.PI / 180;
      return {
        x: (cx + radius * Math.cos(radians)).toFixed(2),
        y: (cy + radius * Math.sin(radians)).toFixed(2),
      };
    }

    function drawBarChart(id, rows) {
      const svg = byId(id);
      const width = 420;
      const height = 300;
      const pad = { left: 118, right: 82, top: 14, bottom: 20 };
      const data = rows.filter((row) => row.value > 0).slice(0, 8);
      if (!data.length) return drawEmpty(svg, "No data available");

      const maxValue = Math.max(...data.map((row) => row.value));
      const rowHeight = Math.min(30, (height - pad.top - pad.bottom) / data.length);
      const barWidth = width - pad.left - pad.right;

      svg.innerHTML = data.map((row, index) => {
        const y = pad.top + index * rowHeight;
        const w = Math.max(2, (row.value / maxValue) * barWidth);
        const label = compactMoney(row.value);
        const labelX = pad.left + w + 6;
        const fitsRight = labelX < width - 46;
        return `
          <text x="${pad.left - 8}" y="${y + 18}" fill="#334155" font-size="11" text-anchor="end">${escapeHtml(truncate(row.label, 17))}</text>
          <rect x="${pad.left}" y="${y + 5}" width="${w}" height="16" rx="3" fill="${colours[index % colours.length]}"><title>${escapeHtml(row.label)}: ${money.format(row.value)}</title></rect>
          <text x="${fitsRight ? labelX : width - 8}" y="${y + 18}" fill="#64748b" font-size="11" text-anchor="${fitsRight ? "start" : "end"}">${label}</text>
        `;
      }).join("");
    }

    function drawMaturityChart(id, investments) {
      const today = new Date();
      const buckets = [
        { label: "Overdue", value: 0 },
        { label: "0-6M", value: 0 },
        { label: "6-12M", value: 0 },
        { label: "1-3Y", value: 0 },
        { label: "3Y+", value: 0 },
      ];

      investments.forEach((row) => {
        if (!row["Maturity Date"]) return;
        const maturity = new Date(row["Maturity Date"]);
        const months = (maturity - today) / (1000 * 60 * 60 * 24 * 30.44);
        const value = valueOf(row, "Current Value");
        if (months < 0) buckets[0].value += value;
        else if (months <= 6) buckets[1].value += value;
        else if (months <= 12) buckets[2].value += value;
        else if (months <= 36) buckets[3].value += value;
        else buckets[4].value += value;
      });

      drawBarChart(id, buckets);
    }

    function renderInvestmentTable(rows) {
      const search = byId("searchInvestments").value.toLowerCase();
      const columns = ["Type", "Platform", "Account of", "Date of Investment", "Maturity Date", "Sum Assured", "Current Value"];
      const filtered = searchRows(rows, search);
      const sorted = sortRows(filtered, state.sortInvestment);
      byId("rowCount").textContent = `${sorted.length} rows`;
      renderTable("investmentTable", sorted, columns, state.sortInvestment, (sort) => {
        state.sortInvestment = sort;
        renderInvestmentTable(rows);
      });
      registerCsvExport("investmentTable", columns, sorted);
    }

    function renderJewelleryTable(rows) {
      const search = byId("searchJewellery").value.toLowerCase();
      const columns = ["Type", "Value 2017", "Value Oct 2025", "Value Jun 2026", "Value Current"];
      const labels = { "Value 2017": "2017", "Value Oct 2025": "2025", "Value Jun 2026": "Jun 2026", "Value Current": "Current" };
      const filtered = searchRows(rows, search);
      const sorted = sortRows(filtered, state.sortJewellery);
      byId("jewelRowCount").textContent = `${sorted.length} rows`;
      renderTable("jewelleryTable", sorted, columns, state.sortJewellery, (sort) => {
        state.sortJewellery = sort;
        renderJewelleryTable(rows);
      }, labels);
    }

    // Single-stock concentration flag: a row is highlighted when one scrip
    // alone accounts for more than this share of the demat portfolio's
    // total value - a concentration worth reviewing, not a sell signal.
    const DEMAT_CONCENTRATION_THRESHOLD = 0.15;

    function renderDematTable(rows) {
      const total = rows.reduce((acc, row) => acc + valueOf(row, "Value"), 0);
      const sorted = [...rows].sort((a, b) => valueOf(b, "Value") - valueOf(a, "Value"));
      const columns = ["Scrip Name", "Quantity", "Value", "% of Demat"];
      const exportRows = [];
      const body = sorted.map((row) => {
        const share = total ? valueOf(row, "Value") / total : 0;
        const flagged = share > DEMAT_CONCENTRATION_THRESHOLD;
        const cells = columns.map((column) => column === "% of Demat"
          ? `<td class="num">${pct.format(share)}</td>`
          : tableCell(row, column)).join("");
        exportRows.push({ "Scrip Name": row["Scrip Name"], Quantity: valueOf(row, "Quantity"), Value: valueOf(row, "Value"), "% of Demat": pct.format(share) });
        return `<tr class="${flagged ? "risk-flag" : ""}">${cells}</tr>`;
      }).join("");
      const headers = columns.map((column) => `<th>${escapeHtml(column)}</th>`).join("");
      byId("dematTable").innerHTML = `<thead><tr>${headers}</tr></thead><tbody>${body}</tbody>`;
      registerCsvExport("dematTable", columns, exportRows);
    }

    function renderTable(id, rows, columns, sort, onSort, labels) {
      const table = byId(id);
      const headers = columns.map((column) => {
        const marker = sort.key === column ? (sort.direction === 1 ? " ▲" : " ▼") : "";
        const label = (labels && labels[column]) || column;
        return `<th data-key="${escapeHtml(column)}">${escapeHtml(label)}${marker}</th>`;
      }).join("");

      const body = rows.map((row) => `<tr>${columns.map((column) => tableCell(row, column)).join("")}</tr>`).join("");
      table.innerHTML = `<thead><tr>${headers}</tr></thead><tbody>${body}</tbody>`;

      table.querySelectorAll("th").forEach((header) => {
        header.addEventListener("click", () => {
          const key = header.dataset.key;
          const direction = sort.key === key ? sort.direction * -1 : -1;
          onSort({ key, direction });
        });
      });
    }

    function tableCell(row, column) {
      const value = row[column];
      const numeric = typeof value === "number" || ["Current Value", "Value", "Quantity", "Rate of Interest", "Yearly Premium", "Sum Assured", "# of units", "NAV", "Qty", "Weight", "Rate 2017", "Value 2017", "Rate Oct 2025", "Value Oct 2025", "Value Jun 2026", "Value Current", "Principal"].includes(column);
      let display = value === null || value === undefined ? "" : String(value);

      if (column === "Scrip Name") {
        display = display.replace(/\bLimited\b/gi, "").replace(/\s+/g, " ").trim();
      } else if (column.includes("Date")) {
        display = formatDate(value);
      } else if (["Current Value", "Value", "Yearly Premium", "Sum Assured", "Value 2017", "Value Oct 2025", "Value Jun 2026", "Value Current", "Principal"].includes(column)) {
        display = money.format(Number(value || 0));
      } else if (column === "Rate of Interest") {
        display = Number(value || 0) ? pct.format(Number(value || 0)) : "";
      } else if (numeric && value !== null && value !== undefined && value !== "") {
        display = number.format(Number(value || 0));
      }

      return `<td class="${numeric ? "num" : ""}">${escapeHtml(display)}</td>`;
    }

    function formatDate(value) {
      if (!value) return "";
      const date = new Date(value);
      if (Number.isNaN(date.getTime())) return labelOf(value);
      const day = String(date.getDate()).padStart(2, "0");
      const month = String(date.getMonth() + 1).padStart(2, "0");
      const year = date.getFullYear();
      return `${day}-${month}-${year}`;
    }

    function searchRows(rows, search) {
      if (!search) return rows;
      return rows.filter((row) => Object.values(row).some((value) => String(value ?? "").toLowerCase().includes(search)));
    }

    function sortRows(rows, sort) {
      return [...rows].sort((a, b) => {
        const av = a[sort.key];
        const bv = b[sort.key];
        const an = Number(av);
        const bn = Number(bv);
        if (!Number.isNaN(an) && !Number.isNaN(bn)) return (an - bn) * sort.direction;
        return String(av ?? "").localeCompare(String(bv ?? "")) * sort.direction;
      });
    }

    function compactMoney(value) {
      const abs = Math.abs(value);
      if (abs >= 10000000) return `${(value / 10000000).toFixed(1)}Cr`;
      if (abs >= 100000) return `${(value / 100000).toFixed(1)}L`;
      if (abs >= 1000) return `${(value / 1000).toFixed(1)}K`;
      return money.format(value);
    }

    function truncate(value, length) {
      return value.length > length ? `${value.slice(0, length - 1)}...` : value;
    }

    function escapeHtml(value) {
      return String(value ?? "")
        .replaceAll("&", "&amp;")
        .replaceAll("<", "&lt;")
        .replaceAll(">", "&gt;")
        .replaceAll('"', "&quot;")
        .replaceAll("'", "&#039;");
    }

    // Section nav: same pattern as the Mutual Fund Analytics dashboard -
    // shows one cluster of panels at a time and remembers the choice.
    const SECTION_STORAGE_KEY = "wd-wealth-section";
    const SUBSECTION_DEFAULTS = { holdings: "investmentDetails" };
    const subsectionKey = (section) => `wd-wealth-sub-${section}`;

    function applyNavVisibility() {
      const activeSection = localStorage.getItem(SECTION_STORAGE_KEY) || "overview";
      document.querySelectorAll("#panelGrid .panel[data-section]").forEach((panel) => {
        const section = panel.dataset.section;
        if (section !== activeSection) {
          panel.style.display = "none";
          return;
        }
        const sub = panel.dataset.subsection;
        if (!sub) {
          panel.style.display = "";
          return;
        }
        const activeSub = localStorage.getItem(subsectionKey(section)) || SUBSECTION_DEFAULTS[section];
        panel.style.display = sub === activeSub ? "" : "none";
      });
      document.querySelectorAll(".sub-nav[data-parent-section]").forEach((nav) => {
        const section = nav.dataset.parentSection;
        nav.style.display = section === activeSection ? "" : "none";
        const activeSub = localStorage.getItem(subsectionKey(section)) || SUBSECTION_DEFAULTS[section];
        nav.querySelectorAll("button").forEach((btn) => {
          btn.classList.toggle("active", btn.dataset.subsection === activeSub);
        });
      });
      document.querySelectorAll("#sectionNav button").forEach((btn) => {
        btn.classList.toggle("active", btn.dataset.section === activeSection);
      });
    }
    function setSection(name) {
      localStorage.setItem(SECTION_STORAGE_KEY, name);
      applyNavVisibility();
    }
    function setSubsection(section, sub) {
      localStorage.setItem(subsectionKey(section), sub);
      applyNavVisibility();
    }

    // Keeps the sticky side-nav pinned just below the sticky filter bar
    // (here, the combined toolbar + KPI strip) instead of overlapping it.
    function syncSideNavOffset() {
      const anchor = document.querySelector(".sticky-summary") || document.querySelector(".toolbar");
      const nav = document.getElementById("sectionNav");
      if (!anchor || !nav || window.innerWidth <= 900) return;
      nav.style.top = `${anchor.getBoundingClientRect().height + 14}px`;
    }

    function initSectionNav() {
      document.querySelectorAll("#sectionNav button").forEach((btn) => {
        btn.addEventListener("click", () => setSection(btn.dataset.section));
      });
      document.querySelectorAll(".sub-nav[data-parent-section] button").forEach((btn) => {
        const nav = btn.closest(".sub-nav");
        btn.addEventListener("click", () => setSubsection(nav.dataset.parentSection, btn.dataset.subsection));
      });
      const saved = localStorage.getItem(SECTION_STORAGE_KEY);
      const valid = saved && document.querySelector(`#sectionNav button[data-section="${saved}"]`);
      setSection(valid ? saved : "overview");
      syncSideNavOffset();
      window.addEventListener("resize", syncSideNavOffset);
    }

    init();
    wireExportButtons();
    initSectionNav();
  </script>
</body>
</html>
"""


MFC_TEMPLATE = r"""<!doctype html>
<html lang="en">
<head>
  <meta charset="utf-8">
  <meta name="viewport" content="width=device-width, initial-scale=1">
  <title>Mutual Fund Analytics</title>
  <style>
    :root {
      --bg: #f6f7f9;
      --panel: #ffffff;
      --ink: #172033;
      --muted: #64748b;
      --line: #d9dee8;
      --shadow: 0 8px 24px rgba(15, 23, 42, 0.08);
    }

    * { box-sizing: border-box; }
    body {
      margin: 0;
      background: var(--bg);
      color: var(--ink);
      font-family: Inter, Segoe UI, Roboto, Arial, sans-serif;
      line-height: 1.4;
    }

    header {
      position: relative;
      background:
        linear-gradient(90deg, rgba(18, 32, 51, 0.78), rgba(18, 32, 51, 0.34)),
        url("Rainbow Background.jpg") center / cover no-repeat;
      color: white;
      padding: 14px 28px;
      border-bottom: 4px solid #19a974;
    }

    header h1 {
      margin: 0 0 6px;
      font-size: 24px;
      letter-spacing: 0;
    }

    header p {
      margin: 0;
      color: #d5deea;
      font-size: 13px;
    }

    header .nav-links {
      position: absolute;
      top: 16px;
      right: 28px;
      display: flex;
      gap: 8px;
    }

    header .nav-links a {
      display: inline-block;
      color: white;
      font-size: 13px;
      font-weight: 700;
      text-decoration: none;
      border: 1px solid rgba(255, 255, 255, 0.55);
      border-radius: 6px;
      padding: 5px 9px;
      background: rgba(255, 255, 255, 0.14);
    }

    main {
      width: min(1480px, calc(100vw - 32px));
      margin: 18px auto 40px;
    }

    .toolbar {
      position: sticky;
      top: 0;
      z-index: 20;
      display: grid;
      grid-template-columns: repeat(4, minmax(180px, 1fr));
      gap: 10px;
      padding: 10px 0;
      margin-bottom: 14px;
      background: var(--bg);
    }

    .filter,
    .kpi,
    .panel {
      background: var(--panel);
      border: 1px solid var(--line);
      border-radius: 8px;
      box-shadow: var(--shadow);
    }

    .filter {
      padding: 8px 10px;
    }

    label {
      display: block;
      color: var(--muted);
      font-size: 11px;
      font-weight: 700;
      margin-bottom: 5px;
      text-transform: uppercase;
    }

    select,
    input {
      width: 100%;
      border: 1px solid var(--line);
      border-radius: 6px;
      padding: 7px 9px;
      color: var(--ink);
      background: white;
      font: inherit;
      font-size: 13px;
    }

    .kpis {
      display: grid;
      grid-template-columns: repeat(5, minmax(130px, 1fr));
      gap: 10px;
      margin-bottom: 14px;
    }

    .kpi small {
      display: block;
      margin-top: 4px;
      color: var(--muted);
      font-size: 11px;
      font-weight: 700;
    }

    .kpi {
      padding: 11px 12px;
      min-height: 78px;
    }

    .kpi span {
      display: block;
      color: var(--muted);
      font-size: 11px;
      font-weight: 700;
      text-transform: uppercase;
    }

    .kpi strong {
      display: block;
      margin-top: 7px;
      font-size: clamp(17px, 1.5vw, 24px);
      line-height: 1.1;
      overflow-wrap: anywhere;
    }

    .grid {
      display: grid;
      grid-template-columns: repeat(12, 1fr);
      gap: 14px;
    }

    .panel {
      padding: 16px;
      min-height: 320px;
    }

    .span-4 { grid-column: span 4; }
    .span-6 { grid-column: span 6; }
    .span-12 { grid-column: span 12; }

    /* Section nav: shows one cluster of panels at a time instead of all N
       stacked in one long scroll, same pattern as the Mutual Fund Analytics
       dashboard. Nested one level inside the existing Bank/Credit Card tab
       switcher below (Combined is short enough to skip). */
    .dashboard-body { display: flex; align-items: flex-start; gap: 16px; }
    .side-nav {
      display: flex;
      flex-direction: column;
      gap: 6px;
      width: 190px;
      flex-shrink: 0;
      position: sticky;
      top: 0;
      max-height: calc(100vh - 24px);
      overflow-y: auto;
    }
    .side-nav button {
      text-align: left;
      padding: 10px 12px;
      border: 1px solid var(--line);
      border-radius: 8px;
      background: var(--panel);
      color: var(--ink);
      font: inherit;
      font-size: 13px;
      font-weight: 700;
      cursor: pointer;
      box-shadow: var(--shadow);
    }
    .side-nav button:hover:not(.active) { border-color: #19a974; }
    .side-nav button.active { background: #19a974; color: white; border-color: #19a974; }

    .sub-nav { grid-column: span 12; display: flex; flex-wrap: wrap; gap: 8px; margin: -4px 0 -6px; }
    .sub-nav button {
      padding: 8px 14px;
      border: 1px solid var(--line);
      border-radius: 999px;
      background: var(--panel);
      color: var(--ink);
      font: inherit;
      font-size: 13px;
      font-weight: 700;
      cursor: pointer;
    }
    .sub-nav button:hover:not(.active) { border-color: #19a974; }
    .sub-nav button.active { background: #19a974; color: white; border-color: #19a974; }

    @media (max-width: 900px) {
      .dashboard-body { flex-direction: column; }
      .side-nav { flex-direction: row; width: 100%; overflow-x: auto; position: static; max-height: none; }
    }

    /* Prototype: left-hand section nav, so the page shows one cluster of
       panels at a time instead of all 17 stacked in one long scroll. Panels
       carry a data-section attribute; JS toggles which cluster is visible
       and remembers the choice in localStorage. */
    .dashboard-body { display: flex; align-items: flex-start; gap: 16px; }
    .side-nav {
      display: flex;
      flex-direction: column;
      gap: 6px;
      width: 190px;
      flex-shrink: 0;
      position: sticky;
      /* top is set from JS (syncSideNavOffset) to sit just below the sticky
         .toolbar, whose height can change (e.g. wrapping to two rows on
         narrower screens) - top: 0 here is just a safe fallback. */
      top: 0;
      max-height: calc(100vh - 24px);
      overflow-y: auto;
    }
    .side-nav button {
      text-align: left;
      padding: 10px 12px;
      border: 1px solid var(--line);
      border-radius: 8px;
      background: var(--panel);
      color: var(--ink);
      font: inherit;
      font-size: 13px;
      font-weight: 700;
      cursor: pointer;
      box-shadow: var(--shadow);
    }
    .side-nav button:hover:not(.active) { border-color: #19a974; }
    .side-nav button.active { background: #19a974; color: white; border-color: #19a974; }
    #panelGrid { flex: 1; min-width: 0; }

    /* Sub-nav: a second, nested click-to-filter row for sections with
       several panels covering related-but-distinct views (By Person,
       Holdings, Performance) - lets one panel show at a time instead of all
       of that section's panels stacking together. */
    .sub-nav { grid-column: span 12; display: flex; flex-wrap: wrap; gap: 8px; margin: -4px 0 -6px; }
    .sub-nav button {
      padding: 8px 14px;
      border: 1px solid var(--line);
      border-radius: 999px;
      background: var(--panel);
      color: var(--ink);
      font: inherit;
      font-size: 13px;
      font-weight: 700;
      cursor: pointer;
    }
    .sub-nav button:hover:not(.active) { border-color: #19a974; }
    .sub-nav button.active { background: #19a974; color: white; border-color: #19a974; }

    @media (max-width: 900px) {
      .dashboard-body { flex-direction: column; }
      .side-nav { flex-direction: row; width: 100%; overflow-x: auto; position: static; max-height: none; }
    }

    .panel h2 {
      margin: 0 0 12px;
      font-size: 17px;
    }

    svg {
      width: 100%;
      min-height: 260px;
      display: block;
    }

    /* Smaller boxes for the Overview section's donut charts (Portfolio by
       Person / Debt-Equity / Current Value by AMC) - these don't need the
       320px-min panel height every table panel gets. */
    .panel.chart-panel {
      min-height: 0;
      padding: 14px;
    }
    .panel.chart-panel svg {
      min-height: 0;
      height: 190px;
    }

    .legend {
      display: flex;
      flex-wrap: wrap;
      gap: 8px 14px;
      margin-top: 10px;
      color: var(--muted);
      font-size: 12px;
    }

    .legend i {
      display: inline-block;
      width: 10px;
      height: 10px;
      border-radius: 2px;
      margin-right: 6px;
      vertical-align: -1px;
    }

    .table-tools {
      display: grid;
      grid-template-columns: 1fr auto;
      gap: 10px;
      margin-bottom: 10px;
    }

    .table-wrap {
      max-height: 430px;
      overflow: auto;
      border: 1px solid var(--line);
      border-radius: 8px;
    }

    table {
      width: 100%;
      min-width: 980px;
      border-collapse: collapse;
      font-size: 13px;
    }

    th,
    td {
      padding: 9px 11px;
      border-bottom: 1px solid var(--line);
      text-align: left;
      white-space: nowrap;
    }

    th {
      position: sticky;
      top: 0;
      background: #eef2f7;
      color: #334155;
      z-index: 1;
    }

    .num { text-align: right; font-variant-numeric: tabular-nums; }
    .total-row td {
      background: #f8fafc;
      font-weight: 800;
      border-top: 2px solid var(--line);
    }
    tr.risk-flag td { background: #fff7ed; }
    tr.risk-flag td:first-child { border-left: 3px solid #d97706; font-weight: 700; }
    #amcExposureTable,
    #categoryOverlapTable {
      min-width: 0;
      table-layout: fixed;
    }
    #amcExposureTable th,
    #amcExposureTable td,
    #categoryOverlapTable th,
    #categoryOverlapTable td {
      white-space: normal;
      overflow-wrap: break-word;
    }
    #amcExposureTable td:first-child,
    #amcExposureTable th:first-child {
      width: 46%;
    }
    #categoryOverlapTable td:first-child,
    #categoryOverlapTable th:first-child {
      width: 34%;
    }
    #allocationTable th,
    #allocationTable td {
      text-align: center;
    }
    #fundCategoryTable th,
    #fundCategoryTable td {
      text-align: center;
    }
    #monthlyAvgTable th,
    #monthlyAvgTable td {
      text-align: center;
    }
    #fundCategoryTable .cell-pct {
      color: var(--muted);
      font-size: 11px;
      font-weight: 400;
    }
    #performanceTable th,
    #performanceTable td,
    #fiveYearTable th,
    #fiveYearTable td {
      text-align: center;
    }
    #performanceTable td:first-child,
    #fiveYearTable td:first-child {
      text-align: left;
      white-space: normal;
      min-width: 260px;
    }
    #transactionTable {
      min-width: 0;
      table-layout: fixed;
    }
    #transactionTable th,
    #transactionTable td {
      white-space: normal;
      overflow-wrap: anywhere;
      padding: 8px 6px;
    }
    #transactionTable th:nth-child(1), #transactionTable td:nth-child(1) { width: 10%; }
    #transactionTable th:nth-child(2), #transactionTable td:nth-child(2) { width: 26%; }
    #transactionTable th:nth-child(3), #transactionTable td:nth-child(3) { width: 14%; }
    #transactionTable th:nth-child(4), #transactionTable td:nth-child(4) { width: 26%; }
    #transactionTable th:nth-child(5), #transactionTable td:nth-child(5) { width: 12%; }
    #transactionTable th:nth-child(6), #transactionTable td:nth-child(6) { width: 12%; }
    .status-pill {
      display: inline-flex;
      align-items: center;
      justify-content: center;
      min-width: 74px;
      padding: 4px 8px;
      border-radius: 999px;
      font-size: 12px;
      font-weight: 800;
    }
    .status-good {
      background: #dcfce7;
      color: #166534;
    }
    .status-watch {
      background: #fee2e2;
      color: #991b1b;
    }
    .empty { fill: #94a3b8; font-size: 14px; }
    .footnote { color: var(--muted); font-size: 12px; margin: 0; }

    @media (max-width: 1100px) {
      .toolbar, .kpis { grid-template-columns: repeat(2, minmax(160px, 1fr)); }
      .span-4, .span-6 { grid-column: span 12; }
    }

    @media (max-width: 640px) {
      main { width: min(100vw - 20px, 1480px); }
      .toolbar, .kpis { grid-template-columns: 1fr; }
    }
  </style>
</head>
<body>
  <header>
    <h1>Mutual Fund Analytics</h1>
    <p id="sourceLabel"></p>
    <div class="nav-links">
      <a href="home_dashboard.html">Home</a>
      <a href="wealth_dashboard.html">Wealth</a>
      <a href="ulip_dashboard.html">ULIP</a>
      <a href="insurance_dashboard.html">Insurance</a>
      <a href="tax_dashboard.html">Income Tax</a>
      <a href="bank_dashboard.html">Spend Analytics</a>
    </div>
  </header>

  <main>
    <section class="toolbar">
      <div class="filter">
        <label for="personFilter">Person</label>
        <select id="personFilter"></select>
      </div>
      <div class="filter">
        <label for="amcFilter">AMC</label>
        <select id="amcFilter"></select>
      </div>
      <div class="filter">
        <label for="typeFilter">Transaction Type</label>
        <select id="typeFilter"></select>
      </div>
      <div class="filter">
        <label for="fyFilter">Financial Year</label>
        <select id="fyFilter"></select>
      </div>
    </section>

    <section class="kpis">
      <article class="kpi"><span>Portfolio Value</span><strong id="kpiPortfolio"></strong></article>
      <article class="kpi"><span>Invested Value</span><strong id="kpiInvested"></strong></article>
      <article class="kpi"><span>Profit / Loss</span><strong id="kpiProfit"></strong><small id="kpiXirr"></small></article>
      <article class="kpi"><span>Purchases</span><strong id="kpiPurchase"></strong></article>
      <article class="kpi"><span>Redemptions</span><strong id="kpiRedemption"></strong></article>
      <article class="kpi"><span>STP In</span><strong id="kpiStpIn"></strong></article>
      <article class="kpi"><span>STP Out</span><strong id="kpiStpOut"></strong></article>
      <article class="kpi"><span>SIP</span><strong id="kpiSip"></strong></article>
      <article class="kpi"><span>One Time Switch In</span><strong id="kpiSwitchIn"></strong></article>
      <article class="kpi"><span>One Time Switch Out</span><strong id="kpiSwitchOut"></strong></article>
    </section>

    <div class="dashboard-body">
      <nav class="side-nav" id="sectionNav">
        <button type="button" data-section="overview">Overview</button>
        <button type="button" data-section="byPerson">By Person</button>
        <button type="button" data-section="holdings">Holdings</button>
        <button type="button" data-section="performance">Performance</button>
        <button type="button" data-section="transactions">Transactions</button>
      </nav>
      <section class="grid" id="panelGrid">
      <article class="panel span-4 chart-panel" data-section="overview">
        <h2>Portfolio by Person</h2>
        <svg id="personChart" viewBox="0 0 520 300" role="img"></svg>
        <div class="legend" id="personLegend"></div>
      </article>
      <article class="panel span-4 chart-panel" data-section="overview">
        <h2>Debt / Equity</h2>
        <svg id="debtEquityChart" viewBox="0 0 520 300" role="img"></svg>
        <div class="legend" id="debtEquityLegend"></div>
      </article>
      <article class="panel span-4 chart-panel" data-section="overview">
        <h2>Current Value by AMC</h2>
        <svg id="amcChart" viewBox="0 0 520 300" role="img"></svg>
        <div class="legend" id="amcLegend"></div>
      </article>
      <article class="panel span-12 trend-panel" data-section="overview">
        <h2>Portfolio Value Over Time</h2>
        <div class="table-tools">
          <label for="valueHistoryGroupBy">Group by</label>
          <select id="valueHistoryGroupBy">
            <option value="byPerson">Person</option>
            <option value="byCategory">Category</option>
            <option value="byFund">Fund</option>
          </select>
        </div>
        <svg id="valueHistoryChart" viewBox="0 0 1400 460" role="img"></svg>
        <div class="legend" id="valueHistoryLegend"></div>
        <p class="footnote">Reconstructed from the transaction log (units held each month) &times; historical NAV data cached by "Update MF NAVs.bat" - monthly checkpoints. Funds with no AMFI code match or no cached NAV history are excluded (see the Data Validation panel on Home for anything currently unmapped); their value is not reflected in this chart's totals.</p>
      </article>
      <div class="sub-nav" data-parent-section="byPerson">
        <button type="button" data-subsection="personSummary">Dashboard Summary</button>
        <button type="button" data-subsection="sipStp">SIP &amp; STP</button>
        <button type="button" data-subsection="debtEquity">Debt / Equity Allocation</button>
        <button type="button" data-subsection="fundCategory">Fund Category View</button>
      </div>
      <article class="panel span-12" data-section="byPerson" data-subsection="personSummary">
        <h2>Person-wise Dashboard Summary</h2>
        <div class="table-wrap">
          <table id="personSummaryTable"></table>
        </div>
        <p class="footnote" id="personXirrNote"></p>
      </article>
      <article class="panel span-12" data-section="byPerson" data-subsection="sipStp">
        <h2>Monthly Average SIP &amp; STP by Person</h2>
        <div class="table-wrap">
          <table id="monthlyAvgTable"></table>
        </div>
        <p class="footnote">Total SIP / STP In amount for each person divided by the number of distinct calendar months they had at least one such transaction in, within the current filter selection (including the Financial Year filter). Click a column header to sort.</p>
      </article>
      <article class="panel span-12" data-section="byPerson" data-subsection="debtEquity">
        <h2>Person wise Debt / Equity Allocation</h2>
        <div class="table-wrap">
          <table id="allocationTable"></table>
        </div>
      </article>
      <article class="panel span-12" data-section="byPerson" data-subsection="fundCategory">
        <h2>Person-wise Fund Category View</h2>
        <div class="table-wrap">
          <table id="fundCategoryTable"></table>
        </div>
      </article>
      <div class="sub-nav" data-parent-section="holdings">
        <button type="button" data-subsection="allHoldings">All Holdings</button>
        <button type="button" data-subsection="amcExposure">AMC Exposure</button>
        <button type="button" data-subsection="categoryOverlap">Category Overlap</button>
      </div>
      <article class="panel span-12" data-section="holdings" data-subsection="allHoldings">
        <h2>All Holdings</h2>
        <div class="table-tools">
          <button type="button" class="export-btn" data-table="topHoldingsTable" data-filename="mfc_all_holdings.csv">Export CSV</button>
        </div>
        <div class="table-wrap">
          <table id="topHoldingsTable"></table>
        </div>
        <p class="footnote">Every fund by current value, within the current filter selection. Click a column header to sort. Rows highlighted amber hold more than 15% of the selection's value in one fund.</p>
      </article>
      <article class="panel span-12" data-section="holdings" data-subsection="amcExposure">
        <h2>AMC Exposure</h2>
        <div class="table-wrap">
          <table id="amcExposureTable"></table>
        </div>
        <p class="footnote">Rows highlighted amber account for more than 25% of the selection's value with one AMC.</p>
      </article>
      <article class="panel span-12" data-section="holdings" data-subsection="categoryOverlap">
        <h2>Category Overlap</h2>
        <div class="table-wrap">
          <table id="categoryOverlapTable"></table>
        </div>
        <p class="footnote">Categories held via 2 or more distinct funds - hover a row to see which funds. Not necessarily a problem, but worth checking for redundant exposure.</p>
      </article>
      <div class="sub-nav" data-parent-section="performance">
        <button type="button" data-subsection="fundPerformance">Fund Performance</button>
        <button type="button" data-subsection="fiveYearReturn">5-Year Return</button>
      </div>
      <article class="panel span-12" data-section="performance" data-subsection="fundPerformance">
        <h2>Fund Performance Analysis</h2>
        <div class="table-wrap">
          <table id="performanceTable"></table>
        </div>
        <p class="footnote">Own return is compared with the 5-year benchmark return uploaded in the MFC folder. <span id="fundXirrNote"></span></p>
        <p class="footnote">"Own Performance" is a snapshot: (current value - cost) on only the units you hold today. XIRR is money-weighted across every transaction in that fund since the earliest recorded date, including switches/STP legs into and out of it. For funds used heavily as an STP source or destination, large sums can move in and out over time - a small remaining holding can show a great "Own Performance" even if XIRR is poor (or vice versa), because XIRR also reflects money that was withdrawn earlier at a worse price. XIRR is scoped to the selected Person filter (or the whole family under "All"), matching Own Performance.</p>
      </article>
      <article class="panel span-12" data-section="performance" data-subsection="fiveYearReturn">
        <h2>5-Year Market Return Comparison</h2>
        <div class="table-wrap">
          <table id="fiveYearTable"></table>
        </div>
        <p class="footnote">Each fund's actual 5-year CAGR compared against its category benchmark - computed live from NAV history when update_mf_navs.py has been run, else manually sourced. Only funds with a known 5Y CAGR are shown.</p>
      </article>
      <article class="panel span-12" data-section="transactions">
        <h2>Transaction Details</h2>
        <div class="table-tools">
          <input id="searchTransactions" placeholder="Search transactions">
          <button type="button" class="export-btn" data-table="transactionTable" data-filename="mfc_transactions.csv">Export CSV</button>
          <p id="rowCount" class="footnote"></p>
        </div>
        <div class="table-wrap">
          <table id="transactionTable"></table>
        </div>
        <div class="pager" id="transactionPager" style="display: none;">
          <button id="txPrev" type="button">&larr; Prev</button>
          <span id="txPageInfo"></span>
          <button id="txNext" type="button">Next &rarr;</button>
        </div>
      </article>
      </section>
    </div>
  </main>

  <script>
    const DATA = __MFC_DATA__;
    const colours = DATA.colours;
    const money = window.__wdMoney(new Intl.NumberFormat("en-IN", { style: "currency", currency: "INR", maximumFractionDigits: 0 }));
    const pct = new Intl.NumberFormat("en-IN", { style: "percent", maximumFractionDigits: 1 });
    const number = new Intl.NumberFormat("en-IN", { maximumFractionDigits: 2 });
    const state = {
      personSummarySort: { key: "Portfolio Value", direction: -1 },
      txPage: 0,
      allocationSort: { key: "Total Value", direction: -1 },
      performanceSort: { key: "Variance", direction: -1 },
      fiveYearSort: { key: "Variance vs Benchmark", direction: -1 },
      allHoldingsSort: { key: "Value", direction: -1 },
      monthlyAvgSort: { key: "SIP Monthly Avg", direction: -1 },
    };

    const byId = (id) => document.getElementById(id);
    const valueOf = (row, key) => Number(row[key] || 0);
    const labelOf = (value) => value === null || value === undefined || value === "" ? "Unspecified" : String(value);

    function init() {
      byId("sourceLabel").textContent = `Source folder: ${DATA.sourceFolder} | ${new Date().toLocaleString()} | Transaction figures are from ${transactionDateRange()}` + (DATA.liveNav && DATA.liveNav.available ? ` | Live NAVs as of ${DATA.liveNav.asOf} (${DATA.liveNav.revalued} holdings revalued${DATA.liveNav.skipped ? `, ${DATA.liveNav.skipped} skipped on NAV mismatch - rerun Update MF NAVs` : ""})` : " | Valuations as per CAS files (run Update MF NAVs for live prices)");
      syncFilters();
      populateFilter("fyFilter", DATA.transactions.map((row) => financialYear(row.Date)));

      ["personFilter", "typeFilter", "amcFilter"].forEach((id) => {
        byId(id).addEventListener("change", () => {
          syncFilters(id);
          state.txPage = 0;
          render();
        });
      });

      const resetPageAndRender = () => { state.txPage = 0; render(); };
      byId("fyFilter").addEventListener("change", resetPageAndRender);
      byId("searchTransactions").addEventListener("input", resetPageAndRender);
      byId("searchTransactions").addEventListener("change", resetPageAndRender);
      byId("txPrev").addEventListener("click", () => { state.txPage = Math.max(0, state.txPage - 1); render(); });
      byId("txNext").addEventListener("click", () => { state.txPage += 1; render(); });

      byId("valueHistoryGroupBy").addEventListener("change", (event) => {
        drawValueHistoryChart("valueHistoryChart", "valueHistoryLegend", event.target.value);
      });
      drawValueHistoryChart("valueHistoryChart", "valueHistoryLegend", byId("valueHistoryGroupBy").value);

      render();
    }

    function syncFilters(changedId = "") {
      const selected = {
        personFilter: byId("personFilter").value || "All",
        amcFilter: byId("amcFilter").value || "All",
        typeFilter: byId("typeFilter").value || "All",
      };
      const rows = DATA.transactions.filter((row) => {
        return (changedId === "personFilter" || selected.personFilter === "All" || labelOf(row.Person) === selected.personFilter)
          && (changedId === "amcFilter" || selected.amcFilter === "All" || labelOf(row["AMC Name"]) === selected.amcFilter)
          && (changedId === "typeFilter" || selected.typeFilter === "All" || labelOf(row["Transaction Type"]) === selected.typeFilter);
      });

      setFilterOptions("personFilter", rows.map((row) => labelOf(row.Person)), selected.personFilter);
      setFilterOptions("amcFilter", rows.map((row) => labelOf(row["AMC Name"])), selected.amcFilter);
      setFilterOptions("typeFilter", rows.map((row) => labelOf(row["Transaction Type"])), selected.typeFilter);
    }

    function transactionDateRange() {
      const dates = DATA.transactions
        .map((row) => new Date(row.Date))
        .filter((date) => !Number.isNaN(date.getTime()))
        .sort((a, b) => a - b);
      if (!dates.length) return "date 1 to date 2";
      return `${formatDate(dates[0])} to ${formatDate(dates[dates.length - 1])}`;
    }

    function financialYear(value) {
      if (!value) return "";
      const date = new Date(value);
      if (Number.isNaN(date.getTime())) return "";
      const year = date.getFullYear();
      const start = date.getMonth() >= 3 ? year : year - 1;
      return `FY ${start}-${String(start + 1).slice(-2)}`;
    }

    function populateFilter(id, values) {
      const select = byId(id);
      const unique = [...new Set(values.filter(Boolean))].sort((a, b) => a.localeCompare(b));
      select.innerHTML = `<option value="All">All</option>` + unique.map((value) => `<option>${escapeHtml(value)}</option>`).join("");
    }

    function setFilterOptions(id, values, currentValue) {
      populateFilter(id, values);
      const select = byId(id);
      const available = [...select.options].some((option) => option.value === currentValue);
      select.value = available ? currentValue : "All";
    }

    function filteredPortfolio() {
      const person = byId("personFilter").value;
      const amc = byId("amcFilter").value;
      return DATA.portfolio.filter((row) => {
        return (person === "All" || labelOf(row.Person) === person)
          && (amc === "All" || labelOf(row["AMC Name"]) === amc);
      });
    }

    function filteredTransactions() {
      const person = byId("personFilter").value;
      const type = byId("typeFilter").value;
      const amc = byId("amcFilter").value;
      const search = byId("searchTransactions").value.toLowerCase();
      return DATA.transactions.filter((row) => {
        const matchesSearch = !search || Object.values(row).some((value) => String(value ?? "").toLowerCase().includes(search));
        return matchesSearch
          && (person === "All" || labelOf(row.Person) === person)
          && (type === "All" || labelOf(row["Transaction Type"]) === type)
          && (amc === "All" || labelOf(row["AMC Name"]) === amc);
      });
    }

    function render() {
      const portfolio = filteredPortfolio();
      const transactions = filteredTransactions();
      const transactionsForYear = filterTransactionsByFinancialYear(transactions);
      const purchaseRows = transactionsForYear.filter((row) => row["Transaction Type"] === "Purchase");
      const redemptionRows = transactionsForYear.filter((row) => row["Transaction Type"] === "Redemption");
      const oneTimeSwitchInRows = transactionsForYear.filter((row) => row["Transaction Type"] === "One Time Switch In");
      const oneTimeSwitchOutRows = transactionsForYear.filter((row) => row["Transaction Type"] === "One Time Switch Out");
      const stpInRows = transactionsForYear.filter((row) => row["Transaction Type"] === "STP In");
      const stpOutRows = transactionsForYear.filter((row) => row["Transaction Type"] === "STP Out");
      const sipRows = transactionsForYear.filter((row) => row["Transaction Type"] === "SIP");

      // Home reads Portfolio/Invested Value straight from DATA.summary
      // (computed once, server-side, over the full unfiltered portfolio).
      // When Person/AMC filters are both "All" this dashboard is showing
      // that same full set, so read the same summary figures instead of
      // re-summing - guarantees the match instead of relying on both sides
      // coincidentally filtering to nothing. A genuine filter still needs
      // the client-side sum, since Home has no per-person/per-AMC total.
      const mfcUnfiltered = byId("personFilter").value === "All" && byId("amcFilter").value === "All";
      byId("kpiPortfolio").textContent = money.format(mfcUnfiltered ? (DATA.summary.portfolioValue || 0) : sum(portfolio, "Current Value"));
      byId("kpiInvested").textContent = money.format(mfcUnfiltered ? (DATA.summary.investedValue || 0) : sum(portfolio, "Invested Value"));
      byId("kpiProfit").textContent = money.format(sum(portfolio, "Returns"));
      byId("kpiXirr").textContent = formatXirr(portfolioViewXirr());
      byId("personXirrNote").textContent = DATA.summary.xirrSince
        ? `XIRR is the money-weighted annual return since ${DATA.summary.xirrSince}, computed from CAS transactions plus the opening portfolio value.`
        : "";
      byId("fundXirrNote").textContent = DATA.summary.xirrSince
        ? `XIRR is the fund's annualised money-weighted return since ${DATA.summary.xirrSince}.`
        : "";
      byId("kpiPurchase").textContent = money.format(sum(purchaseRows, "Amount"));
      byId("kpiStpIn").textContent = money.format(sumAbs(stpInRows, "Amount"));
      byId("kpiStpOut").textContent = money.format(sumAbs(stpOutRows, "Amount"));
      byId("kpiSip").textContent = money.format(sumAbs(sipRows, "Amount"));
      byId("kpiSwitchIn").textContent = money.format(sumAbs(oneTimeSwitchInRows, "Amount"));
      byId("kpiSwitchOut").textContent = money.format(sumAbs(oneTimeSwitchOutRows, "Amount"));
      byId("kpiRedemption").textContent = money.format(sumAbs(redemptionRows, "Amount"));

      drawDonutChart("personChart", "personLegend", groupSum(portfolio, "Person", "Current Value"));
      drawDonutChart("debtEquityChart", "debtEquityLegend", debtEquityRows(portfolio));
      drawDonutChart("amcChart", "amcLegend", groupSum(portfolio, "AMC Name", "Current Value").slice(0, 8).map((row) => ({ ...row, label: shortAmcName(row.label) })));
      renderPersonSummaryTable(portfolio, transactionsForYear);
      renderMonthlyAverageTable(transactionsForYear);
      renderAllocationTable(portfolio);
      renderFundCategoryTable(portfolio);
      renderTopHoldingsTable(portfolio);
      renderAmcExposureTable(portfolio);
      renderCategoryOverlapTable(portfolio);
      renderTransactionTable(transactionsForYear);
      renderPerformanceAnalysis(portfolio);
      renderFiveYearComparison(portfolio);
    }

    function filterTransactionsByFinancialYear(rows) {
      const selectedYear = byId("fyFilter").value || "All";
      if (selectedYear === "All") return rows;
      return rows.filter((row) => financialYear(row.Date) === selectedYear);
    }

    function sum(rows, key) {
      return rows.reduce((total, row) => total + valueOf(row, key), 0);
    }

    function sumAbs(rows, key) {
      return rows.reduce((total, row) => total + Math.abs(valueOf(row, key)), 0);
    }

    function groupSum(rows, groupKey, valueKey) {
      const grouped = new Map();
      rows.forEach((row) => {
        const key = labelOf(row[groupKey]);
        grouped.set(key, (grouped.get(key) || 0) + valueOf(row, valueKey));
      });
      return [...grouped.entries()].map(([label, value]) => ({ label, value })).sort((a, b) => b.value - a.value);
    }

    function groupAbs(rows, groupKey, valueKey) {
      const grouped = new Map();
      rows.forEach((row) => {
        const key = labelOf(row[groupKey]);
        grouped.set(key, (grouped.get(key) || 0) + Math.abs(valueOf(row, valueKey)));
      });
      return [...grouped.entries()].map(([label, value]) => ({ label, value })).sort((a, b) => b.value - a.value);
    }

    function debtEquityRows(rows) {
      const grouped = { Equity: 0, Debt: 0 };
      rows.forEach((row) => {
        const category = labelOf(row.Category).toLowerCase();
        const current = valueOf(row, "Current Value");
        if (category.includes("equity")) {
          grouped.Equity += current;
        } else if (category.includes("debt") || category.includes("cash") || category.includes("liquid")) {
          grouped.Debt += current;
        }
      });
      return Object.entries(grouped)
        .map(([label, value]) => ({ label, value }))
        .filter((row) => row.value > 0)
        .sort((a, b) => b.value - a.value);
    }

    function drawEmpty(svg, text) {
      svg.innerHTML = `<text class="empty" x="50%" y="50%" dominant-baseline="middle" text-anchor="middle">${escapeHtml(text)}</text>`;
    }

    function smoothPath(coords) {
      let path = `M ${coords[0][0].toFixed(2)} ${coords[0][1].toFixed(2)}`;
      for (let i = 0; i < coords.length - 1; i += 1) {
        const [x0, y0] = coords[i];
        const [x1, y1] = coords[i + 1];
        const mx = (x0 + x1) / 2;
        path += ` C ${mx.toFixed(2)} ${y0.toFixed(2)}, ${mx.toFixed(2)} ${y1.toFixed(2)}, ${x1.toFixed(2)} ${y1.toFixed(2)}`;
      }
      return path;
    }

    function drawValueHistoryChart(chartId, legendId, groupKey) {
      const svg = byId(chartId);
      const legend = byId(legendId);
      const history = DATA.valueHistory || {};
      const checkpoints = history.checkpoints || [];
      const seriesMap = history[groupKey] || {};
      const labels = Object.keys(seriesMap);

      if (!checkpoints.length || !labels.length) {
        legend.innerHTML = "";
        return drawEmpty(svg, "No reconstructed value history yet - run \"Update MF NAVs.bat\" to cache NAV history, then Update Dashboard.");
      }

      // Cap the number of drawn lines to the colour palette; fold the
      // smallest remaining series into "Other" so the chart stays readable
      // (mainly matters for the Fund grouping, which can have 20+ funds).
      const maxSeries = colours.length;
      const ranked = labels
        .map((label) => ({ label, values: seriesMap[label], last: seriesMap[label][seriesMap[label].length - 1] || 0 }))
        .sort((a, b) => b.last - a.last);
      const shown = ranked.slice(0, maxSeries);
      const rest = ranked.slice(maxSeries);
      if (rest.length) {
        const otherValues = checkpoints.map((_, index) => rest.reduce((sum, series) => sum + (series.values[index] || 0), 0));
        shown.push({ label: `Other (${rest.length})`, values: otherValues, last: otherValues[otherValues.length - 1] });
      }

      const width = 1400;
      const height = 460;
      const pad = { left: 96, right: 48, top: 42, bottom: 74 };
      const plotWidth = width - pad.left - pad.right;
      const plotHeight = height - pad.top - pad.bottom;

      const allValues = shown.flatMap((series) => series.values).filter((value) => value !== null && value !== undefined);
      const rawMax = Math.max(...allValues, 0);
      const headroom = rawMax * 0.15 || 1;
      const maxY = rawMax + headroom;
      const minY = 0;
      const spanY = maxY - minY || 1;
      const xScale = (index) => pad.left + (index / Math.max(checkpoints.length - 1, 1)) * plotWidth;
      const yScale = (value) => height - pad.bottom - ((value - minY) / spanY) * plotHeight;
      const tickCount = 5;
      const yTicks = Array.from({ length: tickCount }, (_, i) => minY + (spanY * i) / (tickCount - 1));

      const maxLabels = 8;
      const labelStep = Math.max(1, Math.ceil((checkpoints.length - 1) / (maxLabels - 1)));
      const xAxisLabels = checkpoints
        .map((label, index) => ({ label, index }))
        .filter(({ index }) => index % labelStep === 0 || index === checkpoints.length - 1);

      // Yearly value labels: every 12th checkpoint, counted backward from
      // the most recent one so "today" is always labelled. Monthly labels
      // for every one of ~79 checkpoints would be unreadable; hover
      // tooltips (via <title>) still cover every point in between.
      const isYearLabel = (index) => (checkpoints.length - 1 - index) % 12 === 0;

      const seriesPaths = shown.map((series, seriesIndex) => {
        // Skip null gaps (fund not yet held) rather than plotting them at 0.
        const points = series.values
          .map((value, index) => (value === null || value === undefined ? null : [xScale(index), yScale(value), index]))
          .filter((point) => point !== null);
        if (points.length < 2) return "";
        const coords = points.map(([x, y]) => [x, y]);
        const colour = colours[seriesIndex % colours.length];
        const lastPoint = points[points.length - 1];
        const labelOffset = seriesIndex % 2 === 0 ? -10 : -22;
        const valueLabels = points
          .filter(([, , index]) => isYearLabel(index))
          .map(([x, y, index]) => `
            <text class="value-label-halo" x="${x.toFixed(2)}" y="${(y + labelOffset).toFixed(2)}" text-anchor="middle" font-size="10.5" font-weight="700" fill="${colour}" stroke="white" stroke-width="3" paint-order="stroke" stroke-linejoin="round">${escapeHtml(compactMoney(series.values[index]))}</text>
          `).join("");
        return `
          <path d="${smoothPath(coords)}" fill="none" stroke="${colour}" stroke-width="2.5"/>
          ${points.filter(([, , index]) => isYearLabel(index)).map(([x, y, index]) => `
            <circle cx="${x.toFixed(2)}" cy="${y.toFixed(2)}" r="3.5" fill="white" stroke="${colour}" stroke-width="1.5">
              <title>${escapeHtml(series.label)} - ${escapeHtml(checkpoints[index])}: ${money.format(series.values[index])}</title>
            </circle>
          `).join("")}
          ${valueLabels}
          <circle cx="${lastPoint[0].toFixed(2)}" cy="${lastPoint[1].toFixed(2)}" r="4.5" fill="white" stroke="${colour}" stroke-width="2.5">
            <title>${escapeHtml(series.label)}: ${money.format(series.values[lastPoint[2]])}</title>
          </circle>
        `;
      }).join("");

      svg.innerHTML = `
        <rect x="${pad.left}" y="${pad.top}" width="${plotWidth}" height="${plotHeight}" fill="#f8fafc" rx="6"/>
        ${yTicks.map((tick) => `
          <line x1="${pad.left}" x2="${width - pad.right}" y1="${yScale(tick).toFixed(2)}" y2="${yScale(tick).toFixed(2)}" stroke="#e2e8f0" stroke-dasharray="${tick === minY ? "0" : "3,3"}"/>
          <text x="${pad.left - 10}" y="${(yScale(tick) + 4).toFixed(2)}" text-anchor="end" font-size="13" fill="#64748b">${escapeHtml(compactMoney(tick))}</text>
        `).join("")}
        ${seriesPaths}
        ${xAxisLabels.map(({ label, index }) => `
          <text x="${xScale(index).toFixed(2)}" y="${height - pad.bottom + 26}" text-anchor="middle" font-size="13" fill="#64748b">${escapeHtml(label)}</text>
        `).join("")}
      `;

      legend.innerHTML = shown.map((series, index) => `
        <span><i style="background:${colours[index % colours.length]}"></i>${escapeHtml(series.label)} - ${escapeHtml(compactMoney(series.last))}</span>
      `).join("");
    }

    function drawDonutChart(chartId, legendId, rows) {
      const svg = byId(chartId);
      const legend = byId(legendId);
      const total = rows.reduce((acc, row) => acc + row.value, 0);
      if (!total) {
        legend.innerHTML = "";
        return drawEmpty(svg, "No data available");
      }

      let angle = -90;
      const cx = 260;
      const cy = 145;
      const outer = 105;
      const inner = 58;
      const slices = rows.map((row, index) => {
        const portion = row.value / total;
        const start = angle;
        const end = angle + portion * 360;
        const middle = start + (end - start) / 2;
        const labelPoint = polar(cx, cy, (outer + inner) / 2, middle);
        const percentLabel = pct.format(portion);
        angle = end;
        return `<path d="${donutPath(cx, cy, outer, inner, start, end)}" fill="${colours[index % colours.length]}"><title>${escapeHtml(row.label)}: ${money.format(row.value)} | ${percentLabel}</title></path><text x="${labelPoint.x}" y="${labelPoint.y}" text-anchor="middle" dominant-baseline="middle" fill="white" font-size="10" font-weight="700">${percentLabel}</text>`;
      });

      svg.innerHTML = `
        ${slices.join("")}
        <circle cx="${cx}" cy="${cy}" r="${inner - 2}" fill="white"/>
        <text x="${cx}" y="${cy - 4}" text-anchor="middle" font-size="13" fill="#64748b">Total</text>
        <text x="${cx}" y="${cy + 18}" text-anchor="middle" font-size="18" font-weight="700" fill="#172033">${compactMoney(total)}</text>
      `;
      legend.innerHTML = rows.map((row, index) => `<span><i style="background:${colours[index % colours.length]}"></i>${escapeHtml(row.label)}</span>`).join("");
    }

    function donutPath(cx, cy, outer, inner, startAngle, endAngle) {
      const startOuter = polar(cx, cy, outer, endAngle);
      const endOuter = polar(cx, cy, outer, startAngle);
      const startInner = polar(cx, cy, inner, startAngle);
      const endInner = polar(cx, cy, inner, endAngle);
      const largeArc = endAngle - startAngle <= 180 ? "0" : "1";
      return ["M", startOuter.x, startOuter.y, "A", outer, outer, 0, largeArc, 0, endOuter.x, endOuter.y, "L", startInner.x, startInner.y, "A", inner, inner, 0, largeArc, 1, endInner.x, endInner.y, "Z"].join(" ");
    }

    function polar(cx, cy, radius, angle) {
      const radians = (angle - 90) * Math.PI / 180;
      return { x: (cx + radius * Math.cos(radians)).toFixed(2), y: (cy + radius * Math.sin(radians)).toFixed(2) };
    }

    function drawBarChart(id, rows) {
      const svg = byId(id);
      const width = 420;
      const height = 300;
      const pad = { left: 138, right: 82, top: 14, bottom: 20 };
      const data = rows.filter((row) => row.value > 0).slice(0, 8);
      if (!data.length) return drawEmpty(svg, "No data available");

      const maxValue = Math.max(...data.map((row) => row.value));
      const rowHeight = Math.min(30, (height - pad.top - pad.bottom) / data.length);
      const barWidth = width - pad.left - pad.right;
      svg.innerHTML = data.map((row, index) => {
        const y = pad.top + index * rowHeight;
        const w = Math.max(2, (row.value / maxValue) * barWidth);
        const label = compactMoney(row.value);
        const labelX = pad.left + w + 6;
        const fitsRight = labelX < width - 46;
        return `
          <text x="${pad.left - 8}" y="${y + 18}" fill="#334155" font-size="11" text-anchor="end">${escapeHtml(truncate(row.label, 20))}</text>
          <rect x="${pad.left}" y="${y + 5}" width="${w}" height="16" rx="3" fill="${colours[index % colours.length]}"><title>${escapeHtml(row.label)}: ${money.format(row.value)}</title></rect>
          <text x="${fitsRight ? labelX : width - 8}" y="${y + 18}" fill="#64748b" font-size="11" text-anchor="${fitsRight ? "start" : "end"}">${label}</text>
        `;
      }).join("");
    }

    function formatXirr(value) {
      if (value === null || value === undefined) return "";
      return `XIRR ${pct.format(Number(value))} p.a.`;
    }

    function portfolioViewXirr() {
      const person = byId("personFilter").value || "All";
      const amc = byId("amcFilter").value || "All";
      if (amc !== "All") return null;
      if (person === "All") return DATA.summary.portfolioXirr ?? null;
      return (DATA.personXirr || {})[person] ?? null;
    }

    function renderPersonSummaryTable(portfolioRows, transactionRows) {
      const people = [...new Set([
        ...portfolioRows.map((row) => labelOf(row.Person)),
        ...transactionRows.map((row) => labelOf(row.Person)),
      ])].filter((person) => person !== "Unspecified").sort();

      const rows = people.map((person) => {
        const personPortfolio = portfolioRows.filter((row) => labelOf(row.Person) === person);
        const personTransactions = transactionRows.filter((row) => labelOf(row.Person) === person);
        return {
          Person: person,
          "Portfolio Value": sum(personPortfolio, "Current Value"),
          "Invested Value": sum(personPortfolio, "Invested Value"),
          "Profit / Loss": sum(personPortfolio, "Returns"),
          XIRR: (DATA.personXirr || {})[person] ?? null,
          Purchases: sum(personTransactions.filter((row) => row["Transaction Type"] === "Purchase"), "Amount"),
          Redemptions: sumAbs(personTransactions.filter((row) => row["Transaction Type"] === "Redemption"), "Amount"),
          STP: sumAbs(personTransactions.filter((row) => row["Transaction Type"] === "STP In"), "Amount"),
          SIP: sumAbs(personTransactions.filter((row) => row["Transaction Type"] === "SIP"), "Amount"),
          "One Time Switch": sumAbs(personTransactions.filter((row) => row["Transaction Type"] === "One Time Switch In"), "Amount"),
        };
      });

      const columns = ["Person", "Portfolio Value", "Invested Value", "Profit / Loss", "XIRR", "Purchases", "Redemptions", "STP", "SIP", "One Time Switch"];
      const totalRow = columns.reduce((total, column) => {
        if (column === "Person") total[column] = "Total";
        else if (column === "XIRR") total[column] = DATA.summary.portfolioXirr ?? null;
        else total[column] = sum(rows, column);
        return total;
      }, {});
      rows.sort((a, b) => compareRows(a, b, state.personSummarySort));
      const body = rows.map((row) => `<tr>${columns.map((column) => tableCell(row, column)).join("")}</tr>`).join("");
      const total = `<tr class="total-row">${columns.map((column) => tableCell(totalRow, column)).join("")}</tr>`;
      const headers = columns.map((column) => {
        const marker = state.personSummarySort.key === column ? (state.personSummarySort.direction === 1 ? " ▲" : " ▼") : "";
        return `<th data-key="${escapeHtml(column)}">${escapeHtml(column)}${marker}</th>`;
      }).join("");
      byId("personSummaryTable").innerHTML = `<thead><tr>${headers}</tr></thead><tbody>${body}${total}</tbody>`;
      byId("personSummaryTable").querySelectorAll("th").forEach((header) => {
        header.addEventListener("click", () => {
          const key = header.dataset.key;
          const direction = state.personSummarySort.key === key ? state.personSummarySort.direction * -1 : -1;
          state.personSummarySort = { key, direction };
          render();
        });
      });
    }

    function compareRows(a, b, sort) {
      const left = a[sort.key];
      const right = b[sort.key];
      if (typeof left === "number" || typeof right === "number") {
        return (Number(left || 0) - Number(right || 0)) * sort.direction;
      }
      return String(left ?? "").localeCompare(String(right ?? "")) * sort.direction;
    }

    function monthKey(value) {
      const date = new Date(value);
      if (Number.isNaN(date.getTime())) return null;
      return `${date.getFullYear()}-${String(date.getMonth() + 1).padStart(2, "0")}`;
    }

    function renderMonthlyAverageTable(transactionsForYear) {
      const relevant = transactionsForYear.filter((row) => row["Transaction Type"] === "SIP" || row["Transaction Type"] === "STP In");
      const persons = [...new Set(relevant.map((row) => labelOf(row.Person)))].sort((a, b) => a.localeCompare(b));
      const rows = persons.map((person) => {
        const sipRows = relevant.filter((row) => labelOf(row.Person) === person && row["Transaction Type"] === "SIP");
        const stpRows = relevant.filter((row) => labelOf(row.Person) === person && row["Transaction Type"] === "STP In");
        const sipMonths = new Set(sipRows.map((row) => monthKey(row.Date)).filter(Boolean));
        const stpMonths = new Set(stpRows.map((row) => monthKey(row.Date)).filter(Boolean));
        return {
          Person: person,
          "SIP Monthly Avg": sipMonths.size ? sumAbs(sipRows, "Amount") / sipMonths.size : 0,
          "SIP Active Months": sipMonths.size,
          "STP Monthly Avg": stpMonths.size ? sumAbs(stpRows, "Amount") / stpMonths.size : 0,
          "STP Active Months": stpMonths.size,
        };
      });
      rows.sort((a, b) => compareRows(a, b, state.monthlyAvgSort));
      const columns = ["Person", "SIP Monthly Avg", "SIP Active Months", "STP Monthly Avg", "STP Active Months"];
      const moneyColumns = ["SIP Monthly Avg", "STP Monthly Avg"];
      const monthlyAvgCell = (row, column) => {
        if (column === "Person") return `<td>${escapeHtml(row.Person)}</td>`;
        if (moneyColumns.includes(column)) return `<td class="num">${money.format(row[column])}</td>`;
        return `<td class="num">${number.format(row[column])}</td>`;
      };
      const body = rows.length
        ? rows.map((row) => `<tr>${columns.map((column) => monthlyAvgCell(row, column)).join("")}</tr>`).join("")
        : `<tr><td colspan="${columns.length}" class="footnote">No SIP or STP transactions in the current selection.</td></tr>`;
      const headers = columns.map((column) => {
        const marker = state.monthlyAvgSort.key === column ? (state.monthlyAvgSort.direction === 1 ? " ▲" : " ▼") : "";
        return `<th data-key="${escapeHtml(column)}">${escapeHtml(column)}${marker}</th>`;
      }).join("");
      byId("monthlyAvgTable").innerHTML = `<thead><tr>${headers}</tr></thead><tbody>${body}</tbody>`;
      byId("monthlyAvgTable").querySelectorAll("th").forEach((header) => {
        header.addEventListener("click", () => {
          const key = header.dataset.key;
          const direction = state.monthlyAvgSort.key === key ? state.monthlyAvgSort.direction * -1 : -1;
          state.monthlyAvgSort = { key, direction };
          render();
        });
      });
    }

    function fundCategory(row) {
      const scheme = labelOf(row["Scheme Name"]).toLowerCase();
      const category = labelOf(row.Category).toLowerCase();
      if (category.includes("debt") || category.includes("cash") || category.includes("liquid")) return "Debt";
      if (scheme.includes("hybrid") || scheme.includes("balanced advantage") || scheme.includes("equity & debt") || scheme.includes("aggressive hybrid")) return "Hybrid";
      if (scheme.includes("flexi cap") || scheme.includes("flexicap") || scheme.includes("multi cap") || scheme.includes("multicap")) return "Flexi Cap";
      if (scheme.includes("large & mid") || scheme.includes("large and mid")) return "Large & Mid Cap";
      if (scheme.includes("large cap") || scheme.includes("bluechip") || scheme.includes("frontline equity") || scheme.includes("top 100")) return "Large Cap";
      if (scheme.includes("midcap") || scheme.includes("mid cap")) return "Mid Cap";
      if (scheme.includes("small cap") || scheme.includes("small & mid")) return "Small Cap";
      if (scheme.includes("value") || scheme.includes("focused") || scheme.includes("dividend yield") || scheme.includes("digital india") || scheme.includes("children")) return "Thematic / Other Equity";
      if (category.includes("equity")) return "Other Equity";
      return "Other";
    }

    function renderFundCategoryTable(portfolioRows) {
      const categoryOrder = ["Large Cap", "Large & Mid Cap", "Mid Cap", "Small Cap", "Flexi Cap", "Hybrid", "Thematic / Other Equity", "Other Equity", "Debt", "Other"];
      const activeRows = portfolioRows.filter((row) => valueOf(row, "Current Value") > 0);
      const categories = categoryOrder.filter((category) => activeRows.some((row) => fundCategory(row) === category));
      const grouped = new Map();
      activeRows.forEach((row) => {
        const person = labelOf(row.Person);
        const category = fundCategory(row);
        if (!grouped.has(person)) {
          grouped.set(person, { Person: person });
        }
        const bucket = grouped.get(person);
        bucket[category] = (bucket[category] || 0) + valueOf(row, "Current Value");
      });
      const columns = ["Person", ...categories, "Total Value"];
      const rows = [...grouped.values()].sort((a, b) => a.Person.localeCompare(b.Person)).map((row) => {
        const total = categories.reduce((amount, category) => amount + valueOf(row, category), 0);
        return { ...row, "Total Value": total };
      });
      const totalRow = columns.reduce((total, column) => {
        total[column] = column === "Person" ? "Total" : sum(rows, column);
        return total;
      }, {});
      // Each category cell shows its share of that row's own Total Value -
      // for a person row that's the person's category mix, for the bottom
      // Total row it's each category's share of the grand total.
      const fundCategoryCell = (row, column) => {
        if (column === "Person") return `<td>${escapeHtml(String(row.Person))}</td>`;
        const value = valueOf(row, column);
        if (column === "Total Value") return `<td class="num">${money.format(value)}</td>`;
        const rowTotal = valueOf(row, "Total Value");
        const share = rowTotal ? value / rowTotal : 0;
        const suffix = value ? ` <span class="cell-pct">(${pct.format(share)})</span>` : "";
        return `<td class="num">${money.format(value)}${suffix}</td>`;
      };
      const body = rows.map((row) => `<tr>${columns.map((column) => fundCategoryCell(row, column)).join("")}</tr>`).join("");
      const total = `<tr class="total-row">${columns.map((column) => fundCategoryCell(totalRow, column)).join("")}</tr>`;
      const headers = columns.map((column) => `<th>${escapeHtml(column)}</th>`).join("");
      byId("fundCategoryTable").innerHTML = `<thead><tr>${headers}</tr></thead><tbody>${body}${total}</tbody>`;
    }

    // Concentration & Risk Flags: thresholds are a starting point for what's
    // worth reviewing, not a hard rule - a young, aggressive portfolio might
    // deliberately run higher fund/AMC concentration than this.
    const CONCENTRATION_THRESHOLDS = { fund: 0.15, amc: 0.25, categoryFundCount: 2 };

    function concentrationCell(row, column) {
      const value = row[column];
      if (column === "% of Portfolio") return `<td class="num">${pct.format(Number(value || 0))}</td>`;
      if (column === "Value") return `<td class="num">${money.format(Number(value || 0))}</td>`;
      if (column === "Fund Count") return `<td class="num">${Number(value || 0)}</td>`;
      return `<td>${escapeHtml(String(value ?? ""))}</td>`;
    }

    function renderTopHoldingsTable(portfolioRows) {
      const activeRows = portfolioRows.filter((row) => valueOf(row, "Current Value") > 0);
      const total = activeRows.reduce((acc, row) => acc + valueOf(row, "Current Value"), 0);
      const grouped = new Map();
      activeRows.forEach((row) => {
        const key = shortenSchemeName(labelOf(row["Scheme Name"]));
        const existing = grouped.get(key);
        if (existing) {
          existing.Value += valueOf(row, "Current Value");
        } else {
          grouped.set(key, {
            "Fund Name": key,
            Category: fundCategory(row),
            "AMC Name": labelOf(row["AMC Name"]),
            Value: valueOf(row, "Current Value"),
          });
        }
      });
      const rows = [...grouped.values()]
        .map((row) => ({ ...row, "% of Portfolio": total ? row.Value / total : 0 }));
      rows.sort((a, b) => compareRows(a, b, state.allHoldingsSort));
      const columns = ["Fund Name", "Category", "AMC Name", "Value", "% of Portfolio"];
      const body = rows.length
        ? rows.map((row) => {
            const flagged = row["% of Portfolio"] > CONCENTRATION_THRESHOLDS.fund;
            return `<tr class="${flagged ? "risk-flag" : ""}">${columns.map((column) => concentrationCell(row, column)).join("")}</tr>`;
          }).join("")
        : `<tr><td colspan="${columns.length}" class="footnote">No holdings in the current selection.</td></tr>`;
      const headers = columns.map((column) => {
        const marker = state.allHoldingsSort.key === column ? (state.allHoldingsSort.direction === 1 ? " ▲" : " ▼") : "";
        return `<th class="${["Value", "% of Portfolio"].includes(column) ? "num" : ""}" data-key="${escapeHtml(column)}">${escapeHtml(column)}${marker}</th>`;
      }).join("");
      byId("topHoldingsTable").innerHTML = `<thead><tr>${headers}</tr></thead><tbody>${body}</tbody>`;
      byId("topHoldingsTable").querySelectorAll("th").forEach((header) => {
        header.addEventListener("click", () => {
          const key = header.dataset.key;
          const direction = state.allHoldingsSort.key === key ? state.allHoldingsSort.direction * -1 : -1;
          state.allHoldingsSort = { key, direction };
          render();
        });
      });
      registerCsvExport("topHoldingsTable", columns, rows.map((row) => ({ ...row, "% of Portfolio": pct.format(row["% of Portfolio"]) })));
    }

    function renderAmcExposureTable(portfolioRows) {
      const activeRows = portfolioRows.filter((row) => valueOf(row, "Current Value") > 0);
      const total = activeRows.reduce((acc, row) => acc + valueOf(row, "Current Value"), 0);
      const rows = groupSum(activeRows, "AMC Name", "Current Value").map((row) => ({
        "AMC Name": row.label,
        Value: row.value,
        "% of Portfolio": total ? row.value / total : 0,
      }));
      const columns = ["AMC Name", "Value", "% of Portfolio"];
      const body = rows.length
        ? rows.map((row) => {
            const flagged = row["% of Portfolio"] > CONCENTRATION_THRESHOLDS.amc;
            return `<tr class="${flagged ? "risk-flag" : ""}">${columns.map((column) => concentrationCell(row, column)).join("")}</tr>`;
          }).join("")
        : `<tr><td colspan="${columns.length}" class="footnote">No holdings in the current selection.</td></tr>`;
      const headers = columns.map((column) => `<th class="${column !== "AMC Name" ? "num" : ""}">${escapeHtml(column)}</th>`).join("");
      byId("amcExposureTable").innerHTML = `<thead><tr>${headers}</tr></thead><tbody>${body}</tbody>`;
    }

    function renderCategoryOverlapTable(portfolioRows) {
      const activeRows = portfolioRows.filter((row) => valueOf(row, "Current Value") > 0);
      const total = activeRows.reduce((acc, row) => acc + valueOf(row, "Current Value"), 0);
      const grouped = new Map();
      activeRows.forEach((row) => {
        const category = fundCategory(row);
        const fundName = shortenSchemeName(labelOf(row["Scheme Name"]));
        if (!grouped.has(category)) {
          grouped.set(category, { Category: category, Value: 0, funds: new Set() });
        }
        const bucket = grouped.get(category);
        bucket.Value += valueOf(row, "Current Value");
        bucket.funds.add(fundName);
      });
      const rows = [...grouped.values()]
        .filter((row) => row.funds.size >= CONCENTRATION_THRESHOLDS.categoryFundCount)
        .map((row) => ({
          Category: row.Category,
          "Fund Count": row.funds.size,
          Value: row.Value,
          "% of Portfolio": total ? row.Value / total : 0,
          Funds: [...row.funds].sort().join(", "),
        }))
        .sort((a, b) => b.Value - a.Value);
      const columns = ["Category", "Fund Count", "Value", "% of Portfolio"];
      const body = rows.length
        ? rows.map((row) => `<tr title="${escapeHtml(row.Funds)}">${columns.map((column) => concentrationCell(row, column)).join("")}</tr>`).join("")
        : `<tr><td colspan="${columns.length}" class="footnote">No category is held via more than one fund in the current selection.</td></tr>`;
      const headers = columns.map((column) => `<th class="${column !== "Category" ? "num" : ""}">${escapeHtml(column)}</th>`).join("");
      byId("categoryOverlapTable").innerHTML = `<thead><tr>${headers}</tr></thead><tbody>${body}</tbody>`;
    }

    function renderAllocationTable(portfolioRows) {
      const grouped = new Map();
      portfolioRows.forEach((row) => {
        const person = labelOf(row.Person);
        const current = valueOf(row, "Current Value");
        const category = labelOf(row.Category).toLowerCase();
        if (!grouped.has(person)) {
          grouped.set(person, { Person: person, "Equity Value": 0, "Debt Value": 0, "Total Value": 0 });
        }
        const bucket = grouped.get(person);
        if (category.includes("equity")) {
          bucket["Equity Value"] += current;
        } else if (category.includes("debt") || category.includes("cash") || category.includes("liquid")) {
          bucket["Debt Value"] += current;
        }
        bucket["Total Value"] += current;
      });

      const rows = [...grouped.values()].filter((row) => row["Total Value"] > 0).map((row) => ({
        ...row,
        "Equity %": row["Total Value"] ? row["Equity Value"] / row["Total Value"] : 0,
        "Debt %": row["Total Value"] ? row["Debt Value"] / row["Total Value"] : 0,
      }));
      const columns = ["Person", "Total Value", "Equity Value", "Debt Value", "Equity %", "Debt %"];
      const totalRow = {
        Person: "Total",
        "Total Value": sum(rows, "Total Value"),
        "Equity Value": sum(rows, "Equity Value"),
        "Debt Value": sum(rows, "Debt Value"),
      };
      totalRow["Equity %"] = totalRow["Total Value"] ? totalRow["Equity Value"] / totalRow["Total Value"] : 0;
      totalRow["Debt %"] = totalRow["Total Value"] ? totalRow["Debt Value"] / totalRow["Total Value"] : 0;
      rows.sort((a, b) => compareRows(a, b, state.allocationSort));
      const body = rows.map((row) => `<tr>${columns.map((column) => tableCell(row, column)).join("")}</tr>`).join("");
      const total = `<tr class="total-row">${columns.map((column) => tableCell(totalRow, column)).join("")}</tr>`;
      const headers = columns.map((column) => {
        const marker = state.allocationSort.key === column ? (state.allocationSort.direction === 1 ? " ▲" : " ▼") : "";
        return `<th data-key="${escapeHtml(column)}">${escapeHtml(column)}${marker}</th>`;
      }).join("");
      byId("allocationTable").innerHTML = `<thead><tr>${headers}</tr></thead><tbody>${body}${total}</tbody>`;
      byId("allocationTable").querySelectorAll("th").forEach((header) => {
        header.addEventListener("click", () => {
          const key = header.dataset.key;
          const direction = state.allocationSort.key === key ? state.allocationSort.direction * -1 : -1;
          state.allocationSort = { key, direction };
          render();
        });
      });
    }

    function fundXirrLookup() {
      // "Own Performance" below is computed from whatever the Person filter
      // lets through, so XIRR needs to match that scope: a specific
      // person's own fund-level XIRR when one is selected, or the combined
      // family XIRR when viewing "All". Without this, XIRR always showed
      // the whole family's history even while looking at one person's row.
      const person = byId("personFilter").value;
      if (person !== "All" && DATA.fundXirrByPerson && DATA.fundXirrByPerson[person]) {
        return DATA.fundXirrByPerson[person];
      }
      return DATA.fundXirr || {};
    }

    function performanceRows(portfolioRows) {
      const activeRows = portfolioRows.filter((row) => valueOf(row, "Current Value") > 0);
      const fundXirr = fundXirrLookup();
      const fundTotals = new Map();
      activeRows.forEach((row) => {
        const fundName = shortenSchemeName(labelOf(row["Scheme Name"]));
        const category = fundCategory(row);
        if (!fundTotals.has(fundName)) {
          fundTotals.set(fundName, {
            "Fund Name": fundName,
            Category: category,
            "Current Value": 0,
            "Invested Value": 0,
            Returns: 0,
          });
        }
        const total = fundTotals.get(fundName);
        total["Current Value"] += valueOf(row, "Current Value");
        total["Invested Value"] += valueOf(row, "Invested Value");
        total.Returns += valueOf(row, "Returns");
      });

      return [...fundTotals.values()].filter((row) => valueOf(row, "Invested Value") > 0).map((row) => {
        const benchmark = benchmarkForCategory(row.Category);
        const ownReturn = valueOf(row, "Invested Value") ? valueOf(row, "Returns") / valueOf(row, "Invested Value") : 0;
        const benchmarkReturn = benchmark.return;
        const variance = ownReturn - benchmarkReturn;
        return {
          "Fund Name": row["Fund Name"],
          Category: row.Category,
          "Current Value": valueOf(row, "Current Value"),
          "Own Performance": ownReturn,
          XIRR: fundXirr[row["Fund Name"]] ?? null,
          "Benchmark Name": benchmark.name,
          "Benchmark Performance": benchmarkReturn,
          Variance: variance,
          Signal: variance >= 0 ? "Green" : "Red",
        };
      });
    }

    function benchmarkForCategory(category) {
      const benchmarkRows = DATA.benchmarks || [];
      const normalizedCategory = labelOf(category).toLowerCase();
      let match = benchmarkRows.find((row) => labelOf(row.Category).toLowerCase() === normalizedCategory);
      if (!match && normalizedCategory === "other equity") {
        match = benchmarkRows.find((row) => labelOf(row.Category).toLowerCase() === "thematic / other equity");
      }
      if (!match) return { name: "Not mapped", return: 0 };
      const rawReturn = Number(match["Benchmark 5Y Return %"] || 0);
      return {
        name: labelOf(match["Benchmark Name"]),
        return: rawReturn > 1 ? rawReturn / 100 : rawReturn,
      };
    }

    function renderPerformanceAnalysis(portfolioRows) {
      const columns = ["Fund Name", "Category", "Own Performance", "XIRR", "Benchmark Name", "Benchmark Performance", "Variance", "Signal"];
      const rows = performanceRows(portfolioRows).sort((a, b) => compareRows(a, b, state.performanceSort));
      const body = rows.map((row) => `<tr>${columns.map((column) => performanceCell(row, column)).join("")}</tr>`).join("");
      const headers = columns.map((column) => {
        const marker = state.performanceSort.key === column ? (state.performanceSort.direction === 1 ? " ▲" : " ▼") : "";
        return `<th data-key="${escapeHtml(column)}">${escapeHtml(column)}${marker}</th>`;
      }).join("");
      byId("performanceTable").innerHTML = `<thead><tr>${headers}</tr></thead><tbody>${body}</tbody>`;
      byId("performanceTable").querySelectorAll("th").forEach((header) => {
        header.addEventListener("click", () => {
          const key = header.dataset.key;
          const direction = state.performanceSort.key === key ? state.performanceSort.direction * -1 : -1;
          state.performanceSort = { key, direction };
          render();
        });
      });
    }

    function performanceCell(row, column) {
      if (column === "Signal") {
        const isGood = row.Signal === "Green";
        return `<td><span class="status-pill ${isGood ? "status-good" : "status-watch"}">${isGood ? "Green" : "Red"}</span></td>`;
      }
      return tableCell(row, column);
    }

    // Actual 5-year CAGR per fund, manually sourced (not derivable from CAS data, which only has
    // lifetime invested/current/returns figures). Keyed by the same cleaned fund name used elsewhere.
    const FUND_5Y_CAGR = {
      "Aditya Birla Sun Life Flexi Cap Fund - Growth-Direct Plan": 0.1329,
      "Aditya Birla Sun Life Large Cap Fund -Growth-Direct Plan": 0.1103,
      "Aditya Birla Sun Life Low Duration Fund - Growth-Direct Plan": 0.0678,
      "Axis Large Cap Fund - Direct Growth": 0.083,
      "Axis Mid Cap Fund - Direct Growth": 0.155,
      "Axis Short Duration Fund - Direct Growth": 0.069,
      "Axis Small Cap Fund Direct Growth": 0.177,
      "DSP Small Cap Fund - Direct Plan - Growth": 0.192,
      "HDFC Silver ETF Fund of Fund Direct Growth": 0.46,
      "HSBC Liquid Fund - Direct Growth": 0.0625,
      "HSBC Midcap Fund - Direct Growth": 0.2,
      "HSBC Small Cap Fund - Direct Growth": 0.195,
      "ICICI Prudential Dividend Yield Equity Fund Direct Plan Growth": 0.202,
      "ICICI Prudential Large & Mid Cap Fund - Direct Plan - Growth": 0.185,
      "ICICI Prudential Large Cap Fund - Direct Plan - Growth": 0.141,
      "ICICI Prudential Liquid Fund - Direct Plan - Growth": 0.062,
      "ICICI Prudential Short Term Fund - Direct Plan - Growth Option": 0.0734,
      "Kotak Flexicap Fund - Direct Growth": 0.13,
      "Kotak Large Cap Fund - Direct Plan - Growth": 0.1203,
      "Kotak Liquid Fund Direct Plan Growth": 0.0622,
      "Kotak Low Duration Fund Direct Growth": 0.066,
      "Kotak Midcap Fund- Direct Plan - Growth": 0.186,
      "Kotak Small Cap Fund - Direct Plan - Growth": 0.15,
      "Motilal Oswal Flexi Cap Fund - Direct Plan Growth": 0.1302,
      "Motilal Oswal Focused Fund - Direct Plan Growth": 0.095,
      "Motilal Oswal Liquid fund - Direct Plan Growth": 0.0585,
      "Motilal Oswal Midcap Fund - Direct Plan Growth": 0.23,
      "SBI Large Cap Fund - Direct Plan - Growth": 0.1215,
      "SBI Low Duration Fund Direct Growth": 0.0645,
      "SBI Midcap Fund - Direct Plan - Growth": 0.1578,
      "SBI Small Cap Fund Direct Growth": 0.154,
      "Tata Digital India Fund Direct Plan Growth": 0.085,
    };

    // Live 5Y CAGR computed from NAV history (update_mf_navs.py) takes
    // precedence; the manually sourced FUND_5Y_CAGR values are the fallback.
    const FIVE_YEAR_CAGR_MAP = Object.assign({}, FUND_5Y_CAGR, DATA.fundCagr5 || {});

    function fiveYearComparisonRows(portfolioRows) {
      return performanceRows(portfolioRows)
        .filter((row) => Object.prototype.hasOwnProperty.call(FIVE_YEAR_CAGR_MAP, row["Fund Name"]))
        .map((row) => {
          const realFiveYear = FIVE_YEAR_CAGR_MAP[row["Fund Name"]];
          const varianceVsBenchmark = realFiveYear - row["Benchmark Performance"];
          return {
            "Fund Name": row["Fund Name"],
            Category: row.Category,
            "5Y CAGR": realFiveYear,
            "Benchmark Performance": row["Benchmark Performance"],
            "Variance vs Benchmark": varianceVsBenchmark,
            Signal: varianceVsBenchmark >= 0 ? "Green" : "Red",
          };
        });
    }

    function renderFiveYearComparison(portfolioRows) {
      const columns = ["Fund Name", "Category", "5Y CAGR", "Benchmark Performance", "Variance vs Benchmark", "Signal"];
      const rows = fiveYearComparisonRows(portfolioRows).sort((a, b) => compareRows(a, b, state.fiveYearSort));
      const body = rows.map((row) => `<tr>${columns.map((column) => performanceCell(row, column)).join("")}</tr>`).join("");
      const headers = columns.map((column) => {
        const marker = state.fiveYearSort.key === column ? (state.fiveYearSort.direction === 1 ? " ▲" : " ▼") : "";
        return `<th data-key="${escapeHtml(column)}">${escapeHtml(column)}${marker}</th>`;
      }).join("");
      byId("fiveYearTable").innerHTML = `<thead><tr>${headers}</tr></thead><tbody>${body}</tbody>`;
      byId("fiveYearTable").querySelectorAll("th").forEach((header) => {
        header.addEventListener("click", () => {
          const key = header.dataset.key;
          const direction = state.fiveYearSort.key === key ? state.fiveYearSort.direction * -1 : -1;
          state.fiveYearSort = { key, direction };
          render();
        });
      });
    }

    const TX_PAGE_SIZE = 100;

    function renderTransactionTable(rows) {
      const columns = ["Person", "Scheme Name", "Transaction Type", "Transaction Description", "Date", "Amount"];
      const totalPages = Math.max(1, Math.ceil(rows.length / TX_PAGE_SIZE));
      if (state.txPage >= totalPages) state.txPage = totalPages - 1;
      if (state.txPage < 0) state.txPage = 0;
      const start = state.txPage * TX_PAGE_SIZE;
      const pageRows = rows.slice(start, start + TX_PAGE_SIZE);
      byId("rowCount").textContent = rows.length
        ? `Showing ${start + 1}-${Math.min(start + TX_PAGE_SIZE, rows.length)} of ${rows.length} rows`
        : "0 rows";
      const body = pageRows.map((row) => `<tr>${columns.map((column) => tableCell(row, column)).join("")}</tr>`).join("");
      const headers = columns.map((column) => `<th>${escapeHtml(column)}</th>`).join("");
      byId("transactionTable").innerHTML = `<thead><tr>${headers}</tr></thead><tbody>${body}</tbody>`;
      const pager = byId("transactionPager");
      pager.style.display = totalPages > 1 ? "" : "none";
      byId("txPageInfo").textContent = `Page ${state.txPage + 1} of ${totalPages}`;
      byId("txPrev").disabled = state.txPage === 0;
      byId("txNext").disabled = state.txPage >= totalPages - 1;
      registerCsvExport("transactionTable", columns, rows);
    }

    function tableCell(row, column) {
      const value = row[column];
      const moneyColumns = ["Amount", "Current Value", "Portfolio Value", "Invested Value", "Profit / Loss", "Purchases", "Redemptions", "STP In", "STP Out", "SIP", "One Time Switch In", "One Time Switch Out", "STP", "One Time Switch", "Total Value", "Equity Value", "Debt Value"];
      const percentColumns = ["Equity %", "Debt %", "Own Performance", "XIRR", "Benchmark Performance", "Variance", "5Y CAGR", "Variance vs Benchmark"];
      const numeric = typeof value === "number" || ["Units", ...moneyColumns, ...percentColumns].includes(column);
      let display = value === null || value === undefined ? "" : String(value);
      if (column === "Date") display = formatDate(value);
      if (column === "Scheme Name") display = shortenSchemeName(display);
      if (moneyColumns.includes(column) || (typeof value === "number" && column !== "Units" && !percentColumns.includes(column))) display = money.format(Number(value || 0));
      if (percentColumns.includes(column)) display = value === null || value === undefined ? "—" : pct.format(Number(value || 0));
      if (column === "Units") display = number.format(Number(value || 0));
      return `<td class="${numeric ? "num" : ""}">${escapeHtml(display)}</td>`;
    }

    function shortenSchemeName(value) {
      return String(value || "").replace(/\s*\([^)]*\)/g, "").replace(/\s+/g, " ").trim();
    }

    function formatDate(value) {
      if (!value) return "";
      const date = new Date(value);
      if (Number.isNaN(date.getTime())) return labelOf(value);
      const day = String(date.getDate()).padStart(2, "0");
      const month = String(date.getMonth() + 1).padStart(2, "0");
      const year = date.getFullYear();
      return `${day}-${month}-${year}`;
    }

    function compactMoney(value) {
      const abs = Math.abs(value);
      if (abs >= 10000000) return `${(value / 10000000).toFixed(1)}Cr`;
      if (abs >= 100000) return `${(value / 100000).toFixed(1)}L`;
      if (abs >= 1000) return `${(value / 1000).toFixed(1)}K`;
      return money.format(value);
    }

    function truncate(value, length) {
      value = String(value || "");
      return value.length > length ? `${value.slice(0, length - 1)}...` : value;
    }

    // AMC Name values are full legal names ("ICICI Prudential Mutual Fund")
    // and inconsistently cased in the source data (one AMC is stored in all
    // caps) - the donut legend only has room for a short label, so this
    // takes just the first word and normalizes its casing. Used only for
    // the Current Value by AMC chart; the AMC filter dropdown and the
    // AMC Exposure / Fund Performance tables keep the full name.
    function shortAmcName(value) {
      const first = String(value || "").trim().split(/\s+/)[0] || "";
      return first ? first.charAt(0).toUpperCase() + first.slice(1).toLowerCase() : first;
    }

    function escapeHtml(value) {
      return String(value ?? "")
        .replaceAll("&", "&amp;")
        .replaceAll("<", "&lt;")
        .replaceAll(">", "&gt;")
        .replaceAll('"', "&quot;")
        .replaceAll("'", "&#039;");
    }

    function registerCsvExport(tableId, columns, rows) {
      window.__csvExports = window.__csvExports || {};
      window.__csvExports[tableId] = { columns, rows };
    }
    function wireExportButtons() {
      document.querySelectorAll(".export-btn[data-table]").forEach((btn) => {
        btn.addEventListener("click", () => {
          const info = (window.__csvExports || {})[btn.dataset.table];
          if (!info) return;
          window.wdExportCsv(btn.dataset.filename || (btn.dataset.table + ".csv"), info.columns, info.rows);
        });
      });
    }

    // Prototype: left-hand section nav, plus a nested sub-nav for sections
    // with several related-but-distinct panels (By Person, Holdings,
    // Performance) so one panel shows at a time instead of stacking. Panels
    // are already rendered by render() above regardless of which
    // section/subsection is showing (every chart here draws into a fixed
    // viewBox SVG, not sized off the container, so drawing into a hidden
    // panel is harmless) - this just toggles visibility and remembers the
    // choice per browser.
    const SECTION_STORAGE_KEY = "wd-mfc-section";
    const SUBSECTION_DEFAULTS = {
      byPerson: "personSummary",
      holdings: "allHoldings",
      performance: "fundPerformance",
    };
    const subsectionKey = (section) => `wd-mfc-sub-${section}`;

    function applyNavVisibility() {
      const activeSection = localStorage.getItem(SECTION_STORAGE_KEY) || "overview";
      document.querySelectorAll("#panelGrid .panel[data-section]").forEach((panel) => {
        const section = panel.dataset.section;
        if (section !== activeSection) {
          panel.style.display = "none";
          return;
        }
        const sub = panel.dataset.subsection;
        if (!sub) {
          panel.style.display = "";
          return;
        }
        const activeSub = localStorage.getItem(subsectionKey(section)) || SUBSECTION_DEFAULTS[section];
        panel.style.display = sub === activeSub ? "" : "none";
      });
      document.querySelectorAll(".sub-nav[data-parent-section]").forEach((nav) => {
        const section = nav.dataset.parentSection;
        nav.style.display = section === activeSection ? "" : "none";
        const activeSub = localStorage.getItem(subsectionKey(section)) || SUBSECTION_DEFAULTS[section];
        nav.querySelectorAll("button").forEach((btn) => {
          btn.classList.toggle("active", btn.dataset.subsection === activeSub);
        });
      });
      document.querySelectorAll("#sectionNav button").forEach((btn) => {
        btn.classList.toggle("active", btn.dataset.section === activeSection);
      });
    }
    function setSection(name) {
      localStorage.setItem(SECTION_STORAGE_KEY, name);
      applyNavVisibility();
    }
    function setSubsection(section, sub) {
      localStorage.setItem(subsectionKey(section), sub);
      applyNavVisibility();
    }
    // Keeps the sticky side-nav pinned just below the sticky filter toolbar
    // instead of overlapping it. The toolbar's height isn't fixed (its grid
    // can wrap to more rows on narrower screens), so this is read live
    // rather than hardcoded, and re-run on resize.
    function syncSideNavOffset() {
      const toolbar = document.querySelector(".toolbar");
      const nav = document.getElementById("sectionNav");
      if (!toolbar || !nav || window.innerWidth <= 900) return;
      nav.style.top = `${toolbar.getBoundingClientRect().height + 14}px`;
    }

    function initSectionNav() {
      document.querySelectorAll("#sectionNav button").forEach((btn) => {
        btn.addEventListener("click", () => setSection(btn.dataset.section));
      });
      document.querySelectorAll(".sub-nav[data-parent-section] button").forEach((btn) => {
        const nav = btn.closest(".sub-nav");
        btn.addEventListener("click", () => setSubsection(nav.dataset.parentSection, btn.dataset.subsection));
      });
      const saved = localStorage.getItem(SECTION_STORAGE_KEY);
      const valid = saved && document.querySelector(`#sectionNav button[data-section="${saved}"]`);
      setSection(valid ? saved : "overview");
      syncSideNavOffset();
      window.addEventListener("resize", syncSideNavOffset);
    }

    init();
    wireExportButtons();
    initSectionNav();
  </script>
</body>
</html>
"""


ULIP_TEMPLATE = r"""<!doctype html>
<html lang="en">
<head>
  <meta charset="utf-8">
  <meta name="viewport" content="width=device-width, initial-scale=1">
  <title>ULIP Analytics</title>
  <style>
    :root {
      --bg: #f6f7f9;
      --panel: #ffffff;
      --ink: #172033;
      --muted: #64748b;
      --line: #d9dee8;
      --shadow: 0 8px 24px rgba(15, 23, 42, 0.08);
    }

    * { box-sizing: border-box; }
    body {
      margin: 0;
      background: var(--bg);
      color: var(--ink);
      font-family: Inter, Segoe UI, Roboto, Arial, sans-serif;
      line-height: 1.4;
    }

    header {
      position: relative;
      background:
        linear-gradient(90deg, rgba(18, 32, 51, 0.78), rgba(18, 32, 51, 0.34)),
        url("Rainbow Background.jpg") center / cover no-repeat;
      color: white;
      padding: 14px 28px;
      border-bottom: 4px solid #19a974;
    }

    header h1 {
      margin: 0 0 6px;
      font-size: 24px;
      letter-spacing: 0;
    }

    header p {
      margin: 0;
      color: #d5deea;
      font-size: 13px;
    }

    header .nav-links {
      position: absolute;
      top: 16px;
      right: 28px;
      display: flex;
      gap: 8px;
    }

    header .nav-links a {
      display: inline-block;
      color: white;
      font-size: 13px;
      font-weight: 700;
      text-decoration: none;
      border: 1px solid rgba(255, 255, 255, 0.55);
      border-radius: 6px;
      padding: 5px 9px;
      background: rgba(255, 255, 255, 0.14);
    }

    main {
      width: min(1480px, calc(100vw - 32px));
      margin: 18px auto 40px;
    }

    .toolbar {
      position: sticky;
      top: 0;
      z-index: 20;
      display: grid;
      grid-template-columns: repeat(4, minmax(180px, 1fr));
      gap: 10px;
      padding: 10px 0;
      margin-bottom: 14px;
      background: var(--bg);
    }

    .filter,
    .kpi,
    .panel {
      background: var(--panel);
      border: 1px solid var(--line);
      border-radius: 8px;
      box-shadow: var(--shadow);
    }

    .filter {
      padding: 8px 10px;
    }

    label {
      display: block;
      color: var(--muted);
      font-size: 11px;
      font-weight: 700;
      margin-bottom: 5px;
      text-transform: uppercase;
    }

    select,
    input {
      width: 100%;
      border: 1px solid var(--line);
      border-radius: 6px;
      padding: 7px 9px;
      color: var(--ink);
      background: white;
      font: inherit;
      font-size: 13px;
    }

    .kpis {
      display: grid;
      grid-template-columns: repeat(6, minmax(130px, 1fr));
      gap: 10px;
      margin-bottom: 14px;
    }

    .kpi small {
      display: block;
      margin-top: 4px;
      color: var(--muted);
      font-size: 11px;
      font-weight: 700;
    }

    .kpi {
      padding: 11px 12px;
      min-height: 78px;
    }

    .kpi span {
      display: block;
      color: var(--muted);
      font-size: 11px;
      font-weight: 700;
      text-transform: uppercase;
    }

    .kpi strong {
      display: block;
      margin-top: 7px;
      font-size: clamp(17px, 1.5vw, 24px);
      line-height: 1.1;
      overflow-wrap: anywhere;
    }

    .grid {
      display: grid;
      grid-template-columns: repeat(12, 1fr);
      gap: 14px;
    }

    .panel {
      padding: 16px;
      min-height: 320px;
    }

    .span-4 { grid-column: span 4; }
    .span-6 { grid-column: span 6; }
    .span-8 { grid-column: span 8; }
    .span-12 { grid-column: span 12; }

    /* Section nav: shows one cluster of panels at a time instead of all N
       stacked in one long scroll. Same pattern as the Mutual Fund Analytics
       dashboard. */
    .dashboard-body { display: flex; align-items: flex-start; gap: 16px; }
    .side-nav {
      display: flex;
      flex-direction: column;
      gap: 6px;
      width: 190px;
      flex-shrink: 0;
      position: sticky;
      top: 0;
      max-height: calc(100vh - 24px);
      overflow-y: auto;
    }
    .side-nav button {
      text-align: left;
      padding: 10px 12px;
      border: 1px solid var(--line);
      border-radius: 8px;
      background: var(--panel);
      color: var(--ink);
      font: inherit;
      font-size: 13px;
      font-weight: 700;
      cursor: pointer;
      box-shadow: var(--shadow);
    }
    .side-nav button:hover:not(.active) { border-color: #19a974; }
    .side-nav button.active { background: #19a974; color: white; border-color: #19a974; }
    #panelGrid { flex: 1; min-width: 0; }

    .sub-nav { grid-column: span 12; display: flex; flex-wrap: wrap; gap: 8px; margin: -4px 0 -6px; }
    .sub-nav button {
      padding: 8px 14px;
      border: 1px solid var(--line);
      border-radius: 999px;
      background: var(--panel);
      color: var(--ink);
      font: inherit;
      font-size: 13px;
      font-weight: 700;
      cursor: pointer;
    }
    .sub-nav button:hover:not(.active) { border-color: #19a974; }
    .sub-nav button.active { background: #19a974; color: white; border-color: #19a974; }

    @media (max-width: 900px) {
      .dashboard-body { flex-direction: column; }
      .side-nav { flex-direction: row; width: 100%; overflow-x: auto; position: static; max-height: none; }
    }

    .panel h2 {
      margin: 0 0 12px;
      font-size: 17px;
    }

    svg {
      width: 100%;
      min-height: 260px;
      display: block;
    }

    .legend {
      display: flex;
      flex-wrap: wrap;
      gap: 8px 14px;
      margin-top: 10px;
      color: var(--muted);
      font-size: 12px;
    }

    .legend i {
      display: inline-block;
      width: 10px;
      height: 10px;
      border-radius: 2px;
      margin-right: 6px;
      vertical-align: -1px;
    }

    .table-tools {
      display: grid;
      grid-template-columns: 1fr auto auto;
      gap: 10px;
      margin-bottom: 10px;
    }

    .table-wrap {
      max-height: 430px;
      overflow: auto;
      border: 1px solid var(--line);
      border-radius: 8px;
    }

    table {
      width: 100%;
      min-width: 980px;
      border-collapse: collapse;
      font-size: 13px;
    }

    th,
    td {
      padding: 9px 11px;
      border-bottom: 1px solid var(--line);
      text-align: left;
      white-space: nowrap;
    }

    th {
      position: sticky;
      top: 0;
      background: #eef2f7;
      color: #334155;
      z-index: 1;
      cursor: pointer;
    }

    .num { text-align: right; font-variant-numeric: tabular-nums; }
    .total-row td {
      background: #f8fafc;
      font-weight: 800;
      border-top: 2px solid var(--line);
    }

    #chargesByPolicyTable,
    #chargesByTypeTable,
    #holdingsTable,
    #fundHoldingsTable {
      min-width: 0;
      table-layout: fixed;
    }

    #chargesByPolicyTable th,
    #chargesByPolicyTable td,
    #chargesByTypeTable th,
    #chargesByTypeTable td,
    #holdingsTable th,
    #holdingsTable td,
    #fundHoldingsTable th,
    #fundHoldingsTable td {
      white-space: normal;
      overflow-wrap: break-word;
    }

    #holdingsTable td:nth-child(2),
    #holdingsTable th:nth-child(2) {
      width: 32%;
    }

    #fundHoldingsTable td:nth-child(1),
    #fundHoldingsTable th:nth-child(1) {
      width: 32%;
    }

    #chargesByPolicyTable td:last-child,
    #chargesByPolicyTable th:last-child,
    #chargesByTypeTable td:last-child,
    #chargesByTypeTable th:last-child {
      width: 42%;
    }

    .status-pill {
      display: inline-flex;
      align-items: center;
      justify-content: center;
      min-width: 74px;
      padding: 4px 8px;
      border-radius: 999px;
      font-size: 12px;
      font-weight: 800;
    }
    .status-good {
      background: #dcfce7;
      color: #166534;
    }
    .status-watch {
      background: #fee2e2;
      color: #991b1b;
    }
    .empty { fill: #94a3b8; font-size: 14px; }
    .footnote { color: var(--muted); font-size: 12px; margin: 0 0 10px; }

    @media (max-width: 1100px) {
      .toolbar, .kpis { grid-template-columns: repeat(2, minmax(160px, 1fr)); }
      .span-4, .span-6, .span-8 { grid-column: span 12; }
    }

    @media (max-width: 640px) {
      main { width: min(100vw - 20px, 1480px); }
      .toolbar, .kpis { grid-template-columns: 1fr; }
    }
  </style>
</head>
<body>
  <header>
    <h1>ULIP Analytics</h1>
    <p id="sourceLabel"></p>
    <div class="nav-links">
      <a href="home_dashboard.html">Home</a>
      <a href="wealth_dashboard.html">Wealth</a>
      <a href="mfc_dashboard.html">Mutual Fund</a>
      <a href="insurance_dashboard.html">Insurance</a>
      <a href="tax_dashboard.html">Income Tax</a>
      <a href="bank_dashboard.html">Spend Analytics</a>
    </div>
  </header>

  <main>
    <section class="toolbar">
      <div class="filter">
        <label for="policyFilter">Policy</label>
        <select id="policyFilter"></select>
      </div>
    </section>

    <section class="kpis">
      <article class="kpi"><span>Total Fund Value</span><strong id="kpiFundValue"></strong><small id="kpiAsOf"></small></article>
      <article class="kpi"><span>Premiums Paid</span><strong id="kpiPremiums"></strong></article>
      <article class="kpi"><span>Withdrawn</span><strong id="kpiWithdrawn"></strong></article>
      <article class="kpi"><span>Charges (GST + Mortality)</span><strong id="kpiCharges"></strong></article>
      <article class="kpi"><span>Total Life Cover</span><strong id="kpiSumAssured"></strong></article>
      <article class="kpi"><span>XIRR</span><strong id="kpiXirr"></strong></article>
    </section>

    <div class="dashboard-body">
      <nav class="side-nav" id="sectionNav">
        <button type="button" data-section="overview">Overview</button>
        <button type="button" data-section="breakdown">Breakdown</button>
        <button type="button" data-section="transactions">Transactions</button>
      </nav>
      <section class="grid" id="panelGrid">
      <article class="panel span-12" data-section="overview">
        <h2>Policy Summary</h2>
        <div class="table-wrap">
          <table id="policyTable"></table>
        </div>
      </article>

      <article class="panel span-4" data-section="overview">
        <h2>Fund Allocation</h2>
        <svg id="allocationChart" viewBox="0 0 520 300" role="img"></svg>
        <div class="legend" id="allocationLegend"></div>
      </article>

      <article class="panel span-8" data-section="overview">
        <h2>Current Holdings</h2>
        <div class="table-wrap">
          <table id="holdingsTable"></table>
        </div>
      </article>

      <article class="panel span-12" data-section="overview">
        <h2>Fund Value Trend</h2>
        <svg id="trendChart" viewBox="0 0 1400 460" role="img"></svg>
        <p class="footnote">One point per statement on file - dates come from each yearly consolidated statement's period end.</p>
      </article>

      <div class="sub-nav" data-parent-section="breakdown">
        <button type="button" data-subsection="holdingsByFund">Holdings by Fund</button>
        <button type="button" data-subsection="chargesByPolicy">Charges by Policy</button>
        <button type="button" data-subsection="chargesByType">Charges by Type</button>
      </div>
      <article class="panel span-12" data-section="breakdown" data-subsection="holdingsByFund">
        <h2>Holdings by Fund</h2>
        <div class="table-wrap">
          <table id="fundHoldingsTable"></table>
        </div>
        <p class="footnote">Current holdings consolidated across policies - one row per fund. CAGR is computed from each fund's NAV history embedded in the statements on file (hover a value for the exact date span) - not a guaranteed trailing 5Y figure until earlier years' statements are added.</p>
      </article>

      <article class="panel span-12" data-section="breakdown" data-subsection="chargesByPolicy">
        <h2>Charges by Policy</h2>
        <div class="table-wrap">
          <table id="chargesByPolicyTable"></table>
        </div>
      </article>

      <article class="panel span-12" data-section="breakdown" data-subsection="chargesByType">
        <h2>Charges by Type</h2>
        <div class="table-wrap">
          <table id="chargesByTypeTable"></table>
        </div>
      </article>

      <article class="panel span-12" data-section="transactions">
        <h2>Transaction Log</h2>
        <div class="table-tools">
          <input id="searchTransactions" placeholder="Search transactions">
          <select id="categoryFilter"></select>
          <select id="fyFilter"></select>
          <button type="button" class="export-btn" data-table="transactionTable" data-filename="ulip_transactions.csv">Export CSV</button>
          <p id="rowCount" class="footnote"></p>
        </div>
        <div class="table-wrap">
          <table id="transactionTable"></table>
        </div>
      </article>
      </section>
    </div>
  </main>

  <script>
    const DATA = __ULIP_DATA__;
    const colours = DATA.colours;
    const money = window.__wdMoney(new Intl.NumberFormat("en-IN", { style: "currency", currency: "INR", maximumFractionDigits: 0 }));
    const pct = new Intl.NumberFormat("en-IN", { style: "percent", maximumFractionDigits: 1 });
    const number = new Intl.NumberFormat("en-IN", { maximumFractionDigits: 2 });
    const wholeNumber = new Intl.NumberFormat("en-IN", { maximumFractionDigits: 0 });
    const monthYear = new Intl.DateTimeFormat("en-US", { month: "short", year: "numeric" });
    const state = {
      policySummarySort: { key: "Fund Value", direction: -1 },
      holdingsSort: { key: "Value", direction: -1 },
      fundHoldingsSort: { key: "Value", direction: -1 },
      transactionSort: { key: "Date", direction: -1 },
    };

    const byId = (id) => document.getElementById(id);
    const valueOf = (row, key) => Number(row[key] || 0);
    const labelOf = (value) => value === null || value === undefined || value === "" ? "Unspecified" : String(value);

    function init() {
      const asOfDates = DATA.policies.map((p) => p.asOf).filter(Boolean).sort();
      byId("sourceLabel").textContent = `Source folder: ${DATA.sourceFolder} | ${new Date().toLocaleString()} | ${DATA.summary.policyCount} polic${DATA.summary.policyCount === 1 ? "y" : "ies"}, latest statement as of ${asOfDates[asOfDates.length - 1] ? formatDate(asOfDates[asOfDates.length - 1]) : "n/a"}`;

      const options = DATA.policies.map((p) => ({ value: p.policyNumber, label: `${p.policyNumber} - ${labelOf(p.policyName)} (${labelOf(p.insured)})` }));
      byId("policyFilter").innerHTML = `<option value="All">All Policies</option>` + options.map((o) => `<option value="${escapeHtml(o.value)}">${escapeHtml(o.label)}</option>`).join("");
      byId("policyFilter").addEventListener("change", render);

      const categories = [...new Set(DATA.transactions.map((row) => row.Category))];
      byId("categoryFilter").innerHTML = `<option value="All">All Types</option>` + categories.map((c) => `<option>${escapeHtml(c)}</option>`).join("");
      byId("categoryFilter").addEventListener("change", render);

      const financialYears = [...new Set(DATA.transactions.map((row) => financialYear(row.Date)).filter(Boolean))].sort();
      byId("fyFilter").innerHTML = `<option value="All">All Years</option>` + financialYears.map((fy) => `<option>${escapeHtml(fy)}</option>`).join("");
      byId("fyFilter").addEventListener("change", render);
      byId("searchTransactions").addEventListener("input", render);

      render();
    }

    function financialYear(value) {
      if (!value) return "";
      const date = new Date(value);
      if (Number.isNaN(date.getTime())) return "";
      const year = date.getFullYear();
      const start = date.getMonth() >= 3 ? year : year - 1;
      return `FY ${start}-${String(start + 1).slice(-2)}`;
    }

    function selectedPolicy() {
      return byId("policyFilter").value || "All";
    }

    function filteredPolicies() {
      const selected = selectedPolicy();
      return selected === "All" ? DATA.policies : DATA.policies.filter((p) => p.policyNumber === selected);
    }

    function filteredHoldings() {
      const selected = selectedPolicy();
      const holdings = selected === "All" ? DATA.holdings : DATA.holdings.filter((row) => row.Policy === selected);
      return holdings.filter((row) => valueOf(row, "Units") > 0);
    }

    function filteredTransactions() {
      const selected = selectedPolicy();
      const category = byId("categoryFilter").value || "All";
      const fy = byId("fyFilter").value || "All";
      const search = byId("searchTransactions").value.toLowerCase();
      return DATA.transactions.filter((row) => {
        const matchesSearch = !search || Object.values(row).some((value) => String(value ?? "").toLowerCase().includes(search));
        return matchesSearch
          && (selected === "All" || row.Policy === selected)
          && (category === "All" || row.Category === category)
          && (fy === "All" || financialYear(row.Date) === fy);
      });
    }

    function render() {
      const policies = filteredPolicies();
      const holdings = filteredHoldings();
      const transactions = filteredTransactions();

      const selected = selectedPolicy();
      // Home reads these ULIP totals straight from DATA.summary (computed
      // once, server-side, over every policy). When the Policy filter is
      // "All" this dashboard is already showing that same full set, so read
      // the same summary figures instead of re-summing - guarantees the
      // match instead of relying on both sides coincidentally including
      // everything. A single-policy filter still needs the client-side sum
      // (really just that one policy's own values), since Home has no
      // per-policy breakdown.
      const ulipUnfiltered = selected === "All";
      const fundValue = ulipUnfiltered ? (DATA.summary.totalFundValue || 0) : sum(policies, "fundValue");
      const premiums = ulipUnfiltered ? (DATA.summary.totalPremiumsPaid || 0) : sum(policies, "premiumsPaid");
      const withdrawn = ulipUnfiltered ? (DATA.summary.totalWithdrawn || 0) : sum(policies, "withdrawn");
      const charges = ulipUnfiltered ? (DATA.summary.totalCharges || 0) : sum(policies, "charges");
      const sumAssured = ulipUnfiltered ? (DATA.summary.totalSumAssured || 0) : sum(policies, "sumAssured");
      const xirrValue = selected === "All" ? DATA.summary.combinedXirr : (policies[0] ? policies[0].xirr : null);

      byId("kpiFundValue").textContent = money.format(fundValue);
      const latestAsOf = policies.map((p) => p.asOf).filter(Boolean).sort().slice(-1)[0];
      byId("kpiAsOf").textContent = latestAsOf ? `as of ${formatDate(latestAsOf)}` : "";
      byId("kpiPremiums").textContent = money.format(premiums);
      byId("kpiWithdrawn").textContent = money.format(withdrawn);
      byId("kpiCharges").textContent = money.format(charges);
      byId("kpiSumAssured").textContent = money.format(sumAssured);
      byId("kpiXirr").textContent = xirrValue === null || xirrValue === undefined ? "n/a" : `${pct.format(Number(xirrValue))} p.a.`;

      renderPolicyTable(policies);
      drawDonutChart("allocationChart", "allocationLegend", groupSum(holdings, "Category", "Value"));
      renderHoldingsTable(holdings);
      renderFundHoldingsTable(holdings);
      drawMultiLineChart("trendChart", DATA.trend, "Date", [...DATA.policies.map((p) => p.policyNumber), "Total"], DATA.withdrawals);
      renderTransactionTable(transactions);
      renderChargesByPolicy(selected === "All" ? DATA.transactions : DATA.transactions.filter((row) => row.Policy === selected));
      renderChargesByType(selected === "All" ? DATA.transactions : DATA.transactions.filter((row) => row.Policy === selected));
    }

    function sum(rows, key) {
      return rows.reduce((total, row) => total + valueOf(row, key), 0);
    }

    function groupSum(rows, groupKey, valueKey) {
      const grouped = new Map();
      rows.forEach((row) => {
        const key = labelOf(row[groupKey]);
        grouped.set(key, (grouped.get(key) || 0) + valueOf(row, valueKey));
      });
      return [...grouped.entries()].map(([label, value]) => ({ label, value })).filter((row) => row.value > 0).sort((a, b) => b.value - a.value);
    }

    function statusPill(status) {
      const clean = labelOf(status);
      const good = clean.toLowerCase().includes("force");
      return `<span class="status-pill ${good ? "status-good" : "status-watch"}">${escapeHtml(clean)}</span>`;
    }

    function renderPolicyTable(policies) {
      const columns = ["Policy Number", "Policy Name", "Start Date", "Sum Assured", "Fund Value", "Premiums Paid", "Withdrawn", "Charges", "XIRR"];
      const rows = policies.map((p) => ({
        "Policy Number": p.policyNumber,
        "Policy Name": p.policyName,
        Insured: p.insured,
        Status: p.status,
        "Start Date": p.startDate,
        "End Date": p.endDate,
        "Payment Frequency": p.paymentFrequency,
        "Premium Term": p.premiumTerm,
        "Sum Assured": p.sumAssured,
        "Fund Value": p.fundValue,
        "Premiums Paid": p.premiumsPaid,
        Withdrawn: p.withdrawn,
        Charges: p.charges,
        XIRR: p.xirr,
      }));
      rows.sort((a, b) => compareRows(a, b, state.policySummarySort));
      const totalRow = { "Policy Number": "Total", "Sum Assured": sum(rows, "Sum Assured"), "Fund Value": sum(rows, "Fund Value"), "Premiums Paid": sum(rows, "Premiums Paid"), Withdrawn: sum(rows, "Withdrawn"), Charges: sum(rows, "Charges"), XIRR: policies.length === 1 ? rows[0].XIRR : DATA.summary.combinedXirr };
      const body = rows.map((row) => `<tr>${columns.map((column) => ulipCell(row, column)).join("")}</tr>`).join("");
      const total = `<tr class="total-row">${columns.map((column) => ulipCell(totalRow, column)).join("")}</tr>`;
      const headers = columns.map((column) => {
        const marker = state.policySummarySort.key === column ? (state.policySummarySort.direction === 1 ? " ▲" : " ▼") : "";
        return `<th data-key="${escapeHtml(column)}" data-table="policy">${escapeHtml(column)}${marker}</th>`;
      }).join("");
      byId("policyTable").innerHTML = `<thead><tr>${headers}</tr></thead><tbody>${body}${rows.length > 1 ? total : ""}</tbody>`;
      attachSort("policyTable", "policy", state.policySummarySort);
    }

    function renderHoldingsTable(rows) {
      const columns = ["Policy", "Fund", "Category", "Value", "% of Selection"];
      const total = sum(rows, "Value");
      const withPct = rows.map((row) => ({ ...row, "% of Selection": total ? valueOf(row, "Value") / total : 0 }));
      withPct.sort((a, b) => compareRows(a, b, state.holdingsSort));
      const totalRow = { Policy: "Total", Value: total, "% of Selection": total ? 1 : 0 };
      const body = withPct.map((row) => `<tr>${columns.map((column) => ulipCell(row, column)).join("")}</tr>`).join("");
      const totalHtml = `<tr class="total-row">${columns.map((column) => ulipCell(totalRow, column)).join("")}</tr>`;
      const headers = columns.map((column) => {
        const marker = state.holdingsSort.key === column ? (state.holdingsSort.direction === 1 ? " ▲" : " ▼") : "";
        return `<th data-key="${escapeHtml(column)}" data-table="holdings">${escapeHtml(column)}${marker}</th>`;
      }).join("");
      byId("holdingsTable").innerHTML = `<thead><tr>${headers}</tr></thead><tbody>${body}${withPct.length ? totalHtml : ""}</tbody>`;
      attachSort("holdingsTable", "holdings", state.holdingsSort);
    }

    function renderFundHoldingsTable(rows) {
      const columns = ["Fund", "Category", "CAGR", "Value", "% of Selection"];
      const grouped = new Map();
      rows.forEach((row) => {
        const key = labelOf(row.Fund);
        const existing = grouped.get(key);
        if (existing) {
          existing.Value += valueOf(row, "Value");
        } else {
          grouped.set(key, { Fund: key, Category: row.Category, Value: valueOf(row, "Value") });
        }
      });
      const total = [...grouped.values()].reduce((acc, row) => acc + row.Value, 0);
      const consolidated = [...grouped.values()].map((row) => {
        const cagrInfo = (DATA.fundOwnCagr || {})[row.Fund];
        return {
          ...row,
          "% of Selection": total ? row.Value / total : 0,
          CAGR: cagrInfo ? cagrInfo.cagr : null,
          CAGRTitle: cagrInfo
            ? `Own CAGR from statement NAV history: ${formatDate(cagrInfo.since)} to ${formatDate(cagrInfo.asOf)} (${cagrInfo.years}y span) - not a guaranteed trailing 5Y figure, bounded by statements on file.`
            : "Not enough NAV history on file to compute a CAGR for this fund.",
        };
      });
      consolidated.sort((a, b) => compareRows(a, b, state.fundHoldingsSort));
      const totalRow = { Fund: "Total", Value: total, "% of Selection": total ? 1 : 0, CAGR: null, CAGRTitle: "" };
      const body = consolidated.map((row) => `<tr>${columns.map((column) => column === "CAGR" ? fundCagrCell(row) : ulipCell(row, column)).join("")}</tr>`).join("");
      const totalHtml = `<tr class="total-row">${columns.map((column) => column === "CAGR" ? fundCagrCell(totalRow) : ulipCell(totalRow, column)).join("")}</tr>`;
      const numericFundColumns = ["CAGR", "Value", "% of Selection"];
      const headers = columns.map((column) => {
        const marker = state.fundHoldingsSort.key === column ? (state.fundHoldingsSort.direction === 1 ? " ▲" : " ▼") : "";
        const cls = numericFundColumns.includes(column) ? ` class="num"` : "";
        return `<th data-key="${escapeHtml(column)}" data-table="fundHoldings"${cls}>${escapeHtml(column)}${marker}</th>`;
      }).join("");
      byId("fundHoldingsTable").innerHTML = `<thead><tr>${headers}</tr></thead><tbody>${body}${consolidated.length ? totalHtml : ""}</tbody>`;
      attachSort("fundHoldingsTable", "fundHoldings", state.fundHoldingsSort);
    }

    function fundCagrCell(row) {
      const value = row.CAGR;
      const display = value === null || value === undefined ? "—" : pct.format(value);
      const title = row.CAGRTitle ? ` title="${escapeHtml(row.CAGRTitle)}"` : "";
      return `<td class="num"${title}>${escapeHtml(display)}</td>`;
    }

    function renderTransactionTable(rows) {
      const columns = ["Date", "Policy", "Fund", "Description", "Units", "NAV", "Amount", "Category"];
      const sorted = [...rows].sort((a, b) => compareRows(a, b, state.transactionSort));
      byId("rowCount").textContent = `${rows.length} transaction${rows.length === 1 ? "" : "s"}`;
      const body = sorted.map((row) => `<tr>${columns.map((column) => ulipCell(row, column)).join("")}</tr>`).join("");
      const headers = columns.map((column) => {
        const marker = state.transactionSort.key === column ? (state.transactionSort.direction === 1 ? " ▲" : " ▼") : "";
        return `<th data-key="${escapeHtml(column)}" data-table="transaction">${escapeHtml(column)}${marker}</th>`;
      }).join("");
      byId("transactionTable").innerHTML = `<thead><tr>${headers}</tr></thead><tbody>${body}</tbody>`;
      attachSort("transactionTable", "transaction", state.transactionSort);
      registerCsvExport("transactionTable", columns, sorted);
    }

    function renderChargesByPolicy(rows) {
      const charges = rows.filter((row) => row.Category === "Charge").map((row) => ({ ...row, Amount: Math.abs(row.Amount) }));
      const grouped = groupSum(charges, "Policy", "Amount");
      const columns = ["Policy", "Total Charges"];
      const body = grouped.map((row) => `<tr><td>${escapeHtml(row.label)}</td><td class="num">${money.format(row.value)}</td></tr>`).join("");
      const total = grouped.reduce((acc, row) => acc + row.value, 0);
      const totalRow = `<tr class="total-row"><td>Total</td><td class="num">${money.format(total)}</td></tr>`;
      byId("chargesByPolicyTable").innerHTML = `<thead><tr>${columns.map((c) => `<th>${escapeHtml(c)}</th>`).join("")}</tr></thead><tbody>${body}${grouped.length ? totalRow : ""}</tbody>`;
    }

    function renderChargesByType(rows) {
      const charges = rows.filter((row) => row.Category === "Charge").map((row) => ({
        ...row,
        Amount: Math.abs(row.Amount),
        Description: /gst/i.test(row.Description || "") ? "GST" : row.Description,
      }));
      const grouped = groupSum(charges, "Description", "Amount");
      const columns = ["Charge Type", "Total"];
      const body = grouped.map((row) => `<tr><td>${escapeHtml(row.label)}</td><td class="num">${money.format(row.value)}</td></tr>`).join("");
      const total = grouped.reduce((acc, row) => acc + row.value, 0);
      const totalRow = `<tr class="total-row"><td>Total</td><td class="num">${money.format(total)}</td></tr>`;
      byId("chargesByTypeTable").innerHTML = `<thead><tr>${columns.map((c) => `<th>${escapeHtml(c)}</th>`).join("")}</tr></thead><tbody>${body}${grouped.length ? totalRow : ""}</tbody>`;
    }

    function attachSort(tableId, table, sortState) {
      byId(tableId).querySelectorAll("th").forEach((header) => {
        header.addEventListener("click", () => {
          const key = header.dataset.key;
          const direction = sortState.key === key ? sortState.direction * -1 : -1;
          if (table === "policy") state.policySummarySort = { key, direction };
          else if (table === "holdings") state.holdingsSort = { key, direction };
          else if (table === "fundHoldings") state.fundHoldingsSort = { key, direction };
          else if (table === "transaction") state.transactionSort = { key, direction };
          render();
        });
      });
    }

    function compareRows(a, b, sort) {
      const left = a[sort.key];
      const right = b[sort.key];
      if (typeof left === "number" || typeof right === "number") {
        return (Number(left || 0) - Number(right || 0)) * sort.direction;
      }
      return String(left ?? "").localeCompare(String(right ?? "")) * sort.direction;
    }

    function ulipCell(row, column) {
      const value = row[column];
      const numericColumns = ["Sum Assured", "Fund Value", "Premiums Paid", "Withdrawn", "Charges", "Units", "NAV", "Value", "Amount"];
      let display = value === null || value === undefined ? "" : String(value);
      let classes = "";
      if (column === "Status") {
        return `<td>${value ? statusPill(value) : ""}</td>`;
      }
      if (column === "XIRR") {
        display = value === null || value === undefined ? "n/a" : pct.format(Number(value));
        classes = "num";
      } else if (column === "% of Selection") {
        display = pct.format(Number(value || 0));
        classes = "num";
      } else if (column.includes("Date") || column === "Next Premium Due") {
        display = formatDate(value);
      } else if (numericColumns.includes(column)) {
        display = money.format(Number(value || 0));
        classes = "num";
      } else if (column === "Units" || column === "NAV") {
        display = number.format(Number(value || 0));
        classes = "num";
      }
      return `<td class="${classes}">${escapeHtml(display)}</td>`;
    }

    function formatDate(value) {
      if (!value) return "";
      const date = new Date(value);
      if (Number.isNaN(date.getTime())) return labelOf(value);
      const day = String(date.getDate()).padStart(2, "0");
      const month = String(date.getMonth() + 1).padStart(2, "0");
      const year = date.getFullYear();
      return `${day}-${month}-${year}`;
    }

    function formatMonthYear(value) {
      const date = new Date(value);
      if (Number.isNaN(date.getTime())) return labelOf(value);
      return monthYear.format(date);
    }

    function compactMoney(value) {
      const abs = Math.abs(value);
      if (abs >= 10000000) return `${(value / 10000000).toFixed(1)}Cr`;
      if (abs >= 100000) return `${(value / 100000).toFixed(1)}L`;
      if (abs >= 1000) return `${(value / 1000).toFixed(1)}K`;
      return money.format(value);
    }

    function drawEmpty(svg, text) {
      svg.innerHTML = `<text class="empty" x="50%" y="50%" dominant-baseline="middle" text-anchor="middle">${escapeHtml(text)}</text>`;
    }

    function drawDonutChart(chartId, legendId, rows) {
      const svg = byId(chartId);
      const legend = byId(legendId);
      const total = rows.reduce((acc, row) => acc + row.value, 0);
      if (!total) {
        legend.innerHTML = "";
        return drawEmpty(svg, "No data available");
      }

      let angle = -90;
      const cx = 260;
      const cy = 145;
      const outer = 105;
      const inner = 58;
      const slices = rows.map((row, index) => {
        const portion = row.value / total;
        const start = angle;
        const end = angle + portion * 360;
        const middle = start + (end - start) / 2;
        const labelPoint = polar(cx, cy, (outer + inner) / 2, middle);
        const percentLabel = pct.format(portion);
        angle = end;
        return `<path d="${donutPath(cx, cy, outer, inner, start, end)}" fill="${colours[index % colours.length]}"><title>${escapeHtml(row.label)}: ${money.format(row.value)} | ${percentLabel}</title></path><text x="${labelPoint.x}" y="${labelPoint.y}" text-anchor="middle" dominant-baseline="middle" fill="white" font-size="10" font-weight="700">${percentLabel}</text>`;
      });

      svg.innerHTML = `
        ${slices.join("")}
        <circle cx="${cx}" cy="${cy}" r="${inner - 2}" fill="white"/>
        <text x="${cx}" y="${cy - 4}" text-anchor="middle" font-size="13" fill="#64748b">Total</text>
        <text x="${cx}" y="${cy + 18}" text-anchor="middle" font-size="18" font-weight="700" fill="#172033">${compactMoney(total)}</text>
      `;
      legend.innerHTML = rows.map((row, index) => `<span><i style="background:${colours[index % colours.length]}"></i>${escapeHtml(row.label)}</span>`).join("");
    }

    function donutPath(cx, cy, outer, inner, startAngle, endAngle) {
      const startOuter = polar(cx, cy, outer, endAngle);
      const endOuter = polar(cx, cy, outer, startAngle);
      const startInner = polar(cx, cy, inner, startAngle);
      const endInner = polar(cx, cy, inner, endAngle);
      const largeArc = endAngle - startAngle <= 180 ? "0" : "1";
      return ["M", startOuter.x, startOuter.y, "A", outer, outer, 0, largeArc, 0, endOuter.x, endOuter.y, "L", startInner.x, startInner.y, "A", inner, inner, 0, largeArc, 1, endInner.x, endInner.y, "Z"].join(" ");
    }

    function polar(cx, cy, radius, angle) {
      const radians = (angle - 90) * Math.PI / 180;
      return { x: (cx + radius * Math.cos(radians)).toFixed(2), y: (cy + radius * Math.sin(radians)).toFixed(2) };
    }

    function drawMultiLineChart(id, rows, xKey, seriesKeys, withdrawals) {
      const svg = byId(id);
      const width = 1400;
      const height = 460;
      const pad = { left: 64, right: 48, top: 42, bottom: 74 };
      // `index` here is each point's true position on the full shared date
      // axis (rows), preserved through filtering as point.index - do not
      // confuse this with a series' own filtered-array position, which
      // differs whenever a series has fewer points than the full axis (e.g.
      // a policy that started later, or has gaps). Using the filtered
      // array's local index for x-positioning would make every series
      // appear to start at the left edge and compress/stop early instead of
      // lining up on their real dates.
      const series = seriesKeys.map((key, seriesIndex) => ({
        key,
        colour: colours[seriesIndex % colours.length],
        points: rows.map((row, index) => ({
          index,
          x: row[xKey],
          label: formatMonthYear(row[xKey]),
          y: valueOf(row, key),
        })).filter((point) => point.y > 0),
      })).filter((item) => item.points.length > 1);

      if (!series.length) return drawEmpty(svg, "Not enough trend data");

      const allValues = series.flatMap((item) => item.points.map((point) => point.y));
      const maxY = Math.max(...allValues);
      const minY = 0;
      const spanY = maxY - minY || 1;
      const pointCount = rows.length;
      const plotWidth = width - pad.left - pad.right;
      const plotHeight = height - pad.top - pad.bottom;
      const xScale = (index) => pad.left + (index / Math.max(pointCount - 1, 1)) * plotWidth;
      const yScale = (value) => height - pad.bottom - ((value - minY) / spanY) * plotHeight;
      const tickCount = 5;
      const yTicks = Array.from({ length: tickCount }, (_, i) => minY + (spanY * i) / (tickCount - 1));

      const smoothPath = (points) => {
        if (points.length < 2) return "";
        const coords = points.map((point) => [xScale(point.index), yScale(point.y)]);
        let d = `M ${coords[0][0].toFixed(2)} ${coords[0][1].toFixed(2)}`;
        for (let i = 0; i < coords.length - 1; i += 1) {
          const [x0, y0] = coords[i];
          const [x1, y1] = coords[i + 1];
          const mx = (x0 + x1) / 2;
          d += ` C ${mx.toFixed(2)} ${y0.toFixed(2)}, ${mx.toFixed(2)} ${y1.toFixed(2)}, ${x1.toFixed(2)} ${y1.toFixed(2)}`;
        }
        return d;
      };

      // X-axis date labels come from the full shared date axis (rows), not
      // any one series - a series may not cover every date on the axis.
      const labelPoints = rows.map((row, index) => ({ index, label: formatMonthYear(row[xKey]) }));
      const maxLabels = 7;
      const labelStep = Math.max(1, Math.ceil((labelPoints.length - 1) / (maxLabels - 1)));
      const lastLabelIndex = labelPoints.length - 1;
      const xAxisLabels = labelPoints.filter(({ index }) => index % labelStep === 0 || index === lastLabelIndex);

      const totalKey = "Total";

      // Withdrawal markers: a withdrawal's date rarely lands exactly on a
      // statement 'as of' date (the chart's data points), so its x-position
      // is interpolated between the two surrounding axis dates rather than
      // snapped to the line itself - this keeps the marker's date accurate
      // even though it isn't tied to a specific y-value on any series.
      const dateToIndex = (dateStr) => {
        if (!rows.length) return 0;
        if (dateStr <= rows[0][xKey]) return 0;
        if (dateStr >= rows[rows.length - 1][xKey]) return rows.length - 1;
        for (let i = 0; i < rows.length - 1; i += 1) {
          const d0 = rows[i][xKey];
          const d1 = rows[i + 1][xKey];
          if (dateStr >= d0 && dateStr <= d1) {
            const t0 = Date.parse(d0);
            const t1 = Date.parse(d1);
            const t = Date.parse(dateStr);
            const frac = t1 === t0 ? 0 : (t - t0) / (t1 - t0);
            return i + frac;
          }
        }
        return rows.length - 1;
      };
      // Interpolates a series' y-value at a fractional axis position (the
      // same fractional index dateToIndex() produces), so the dashed
      // withdrawal line can reach up to that policy's curve even when the
      // withdrawal date falls between two statement dates rather than on
      // one.
      const interpolateY = (points, indexFrac) => {
        if (!points.length) return minY;
        if (indexFrac <= points[0].index) return points[0].y;
        if (indexFrac >= points[points.length - 1].index) return points[points.length - 1].y;
        for (let i = 0; i < points.length - 1; i += 1) {
          const p0 = points[i];
          const p1 = points[i + 1];
          if (indexFrac >= p0.index && indexFrac <= p1.index) {
            const span = p1.index - p0.index;
            const frac = span === 0 ? 0 : (indexFrac - p0.index) / span;
            return p0.y + (p1.y - p0.y) * frac;
          }
        }
        return points[points.length - 1].y;
      };
      const withdrawalMarkers = (withdrawals || []).map((event) => {
        const match = series.find((item) => item.key === event.policyNumber);
        const indexFrac = dateToIndex(event.date);
        return {
          cx: xScale(indexFrac),
          topY: yScale(match ? interpolateY(match.points, indexFrac) : minY),
          colour: match ? match.colour : "#dc2626",
          label: `${escapeHtml(event.policyNumber)} withdrawal: ${money.format(event.amount)} on ${escapeHtml(formatDate(event.date))}`,
        };
      });

      svg.innerHTML = `
        <rect x="${pad.left}" y="${pad.top}" width="${plotWidth}" height="${plotHeight}" fill="#f8fafc" rx="6"/>
        ${yTicks.map((tick) => `
          <line x1="${pad.left}" x2="${width - pad.right}" y1="${yScale(tick).toFixed(2)}" y2="${yScale(tick).toFixed(2)}" stroke="#e2e8f0" stroke-dasharray="${tick === minY ? '0' : '3,3'}"/>
          <text x="${pad.left - 10}" y="${yScale(tick).toFixed(2)}" dy="3" text-anchor="end" fill="#64748b" font-size="10">${compactMoney(tick)}</text>
        `).join("")}
        ${series.map((item) => {
          if (item.key !== totalKey) return "";
          const coords = item.points.map((point) => [xScale(point.index), yScale(point.y)]);
          const top = smoothPath(item.points);
          const base = `L ${coords[coords.length - 1][0].toFixed(2)} ${yScale(minY).toFixed(2)} L ${coords[0][0].toFixed(2)} ${yScale(minY).toFixed(2)} Z`;
          return `<path d="${top} ${base}" fill="${item.colour}" fill-opacity="0.08" stroke="none"/>`;
        }).join("")}
        ${series.map((item) => `<path d="${smoothPath(item.points)}" fill="none" stroke="${item.colour}" stroke-width="${item.key === totalKey ? 3 : 2}" stroke-linecap="round" stroke-linejoin="round"/>`).join("")}
        ${series.map((item) => item.points.map((point, localIndex) => {
          const cx = xScale(point.index);
          const cy = yScale(point.y);
          const isLast = localIndex === item.points.length - 1;
          return `<circle cx="${cx.toFixed(2)}" cy="${cy.toFixed(2)}" r="${isLast ? 4 : 2.5}" fill="white" stroke="${item.colour}" stroke-width="${isLast ? 2.5 : 1.5}"><title>${escapeHtml(item.key)} | ${escapeHtml(point.label)}: ${wholeNumber.format(Math.round(point.y))}</title></circle>`;
        }).join("")).join("")}
        ${series.map((item) => item.points.map((point, localIndex) => {
          const cx = xScale(point.index);
          const cy = yScale(point.y);
          const isTotal = item.key === totalKey;
          const dy = isTotal ? -10 : 14;
          return `<text class="value-label-halo" x="${cx.toFixed(2)}" y="${(cy + dy).toFixed(2)}" text-anchor="middle" font-size="${isTotal ? 11 : 9}" font-weight="${isTotal ? 700 : 500}" fill="${isTotal ? "#172033" : item.colour}" stroke="white" stroke-width="3" paint-order="stroke" stroke-linejoin="round">${escapeHtml(compactMoney(point.y))}</text>`;
        }).join("")).join("")}
        <line x1="${pad.left}" x2="${width - pad.right}" y1="${(height - pad.bottom).toFixed(2)}" y2="${(height - pad.bottom).toFixed(2)}" stroke="#cbd5e1"/>
        ${withdrawalMarkers.map(({ cx, topY, colour, label }) => {
          const baseY = height - pad.bottom;
          return `<line x1="${cx.toFixed(2)}" x2="${cx.toFixed(2)}" y1="${baseY.toFixed(2)}" y2="${topY.toFixed(2)}" stroke="${colour}" stroke-width="1.75" stroke-dasharray="5,3" stroke-linecap="round"><title>${label}</title></line>`;
        }).join("")}
        ${xAxisLabels.map(({ index, label }) => {
          const isFirst = index === 0;
          const isLast = index === lastLabelIndex;
          const anchor = isFirst ? "start" : isLast ? "end" : "middle";
          const labelX = isLast ? width - pad.right : xScale(index);
          return `<text x="${labelX.toFixed(2)}" y="${height - pad.bottom + 18}" fill="#64748b" font-size="10" text-anchor="${anchor}">${escapeHtml(label)}</text>`;
        }).join("")}
        ${(() => {
          const legendItemWidth = 150;
          const legendItems = withdrawalMarkers.length ? [...series, { key: "Withdrawal", colour: "#dc2626", isWithdrawalLegend: true }] : series;
          const legendTotalWidth = legendItems.length * legendItemWidth;
          const legendStartX = pad.left + (plotWidth - legendTotalWidth) / 2;
          return legendItems.map((item, index) => {
            const x = legendStartX + index * legendItemWidth;
            const y = height - 22;
            const marker = item.isWithdrawalLegend
              ? `<line x1="${x}" x2="${x}" y1="${y - 8}" y2="${y + 6}" stroke="${item.colour}" stroke-width="1.75" stroke-dasharray="5,3" stroke-linecap="round"/>`
              : `<line x1="${x}" x2="${x + 18}" y1="${y}" y2="${y}" stroke="${item.colour}" stroke-width="3" stroke-linecap="round"/>`;
            const labelX = item.isWithdrawalLegend ? x + 12 : x + 25;
            return `${marker}<text x="${labelX}" y="${y + 4}" fill="#334155" font-size="11" font-weight="600">${escapeHtml(item.key)}</text>`;
          }).join("");
        })()}
      `;
    }

    function truncate(value, length) {
      return String(value ?? "").length > length ? `${String(value).slice(0, length - 1)}...` : String(value ?? "");
    }

    function escapeHtml(value) {
      return String(value ?? "")
        .replaceAll("&", "&amp;")
        .replaceAll("<", "&lt;")
        .replaceAll(">", "&gt;")
        .replaceAll('"', "&quot;")
        .replaceAll("'", "&#039;");
    }

    function registerCsvExport(tableId, columns, rows) {
      window.__csvExports = window.__csvExports || {};
      window.__csvExports[tableId] = { columns, rows };
    }
    function wireExportButtons() {
      document.querySelectorAll(".export-btn[data-table]").forEach((btn) => {
        btn.addEventListener("click", () => {
          const info = (window.__csvExports || {})[btn.dataset.table];
          if (!info) return;
          window.wdExportCsv(btn.dataset.filename || (btn.dataset.table + ".csv"), info.columns, info.rows);
        });
      });
    }

    // Section nav: same pattern as the Mutual Fund Analytics dashboard -
    // shows one cluster of panels at a time and remembers the choice.
    const SECTION_STORAGE_KEY = "wd-ulip-section";
    const SUBSECTION_DEFAULTS = { breakdown: "holdingsByFund" };
    const subsectionKey = (section) => `wd-ulip-sub-${section}`;

    function applyNavVisibility() {
      const activeSection = localStorage.getItem(SECTION_STORAGE_KEY) || "overview";
      document.querySelectorAll("#panelGrid .panel[data-section]").forEach((panel) => {
        const section = panel.dataset.section;
        if (section !== activeSection) {
          panel.style.display = "none";
          return;
        }
        const sub = panel.dataset.subsection;
        if (!sub) {
          panel.style.display = "";
          return;
        }
        const activeSub = localStorage.getItem(subsectionKey(section)) || SUBSECTION_DEFAULTS[section];
        panel.style.display = sub === activeSub ? "" : "none";
      });
      document.querySelectorAll(".sub-nav[data-parent-section]").forEach((nav) => {
        const section = nav.dataset.parentSection;
        nav.style.display = section === activeSection ? "" : "none";
        const activeSub = localStorage.getItem(subsectionKey(section)) || SUBSECTION_DEFAULTS[section];
        nav.querySelectorAll("button").forEach((btn) => {
          btn.classList.toggle("active", btn.dataset.subsection === activeSub);
        });
      });
      document.querySelectorAll("#sectionNav button").forEach((btn) => {
        btn.classList.toggle("active", btn.dataset.section === activeSection);
      });
    }
    function setSection(name) {
      localStorage.setItem(SECTION_STORAGE_KEY, name);
      applyNavVisibility();
    }
    function setSubsection(section, sub) {
      localStorage.setItem(subsectionKey(section), sub);
      applyNavVisibility();
    }

    // Keeps the sticky side-nav pinned just below the sticky filter toolbar.
    function syncSideNavOffset() {
      const anchor = document.querySelector(".sticky-summary") || document.querySelector(".toolbar");
      const nav = document.getElementById("sectionNav");
      if (!anchor || !nav || window.innerWidth <= 900) return;
      nav.style.top = `${anchor.getBoundingClientRect().height + 14}px`;
    }

    function initSectionNav() {
      document.querySelectorAll("#sectionNav button").forEach((btn) => {
        btn.addEventListener("click", () => setSection(btn.dataset.section));
      });
      document.querySelectorAll(".sub-nav[data-parent-section] button").forEach((btn) => {
        const nav = btn.closest(".sub-nav");
        btn.addEventListener("click", () => setSubsection(nav.dataset.parentSection, btn.dataset.subsection));
      });
      const saved = localStorage.getItem(SECTION_STORAGE_KEY);
      const valid = saved && document.querySelector(`#sectionNav button[data-section="${saved}"]`);
      setSection(valid ? saved : "overview");
      syncSideNavOffset();
      window.addEventListener("resize", syncSideNavOffset);
    }

    init();
    wireExportButtons();
    initSectionNav();
  </script>
</body>
</html>
"""


INSURANCE_TEMPLATE = r"""<!doctype html>
<html lang="en">
<head>
  <meta charset="utf-8">
  <meta name="viewport" content="width=device-width, initial-scale=1">
  <title>Insurance Analytics</title>
  <style>
    :root {
      --bg: #f6f7f9;
      --panel: #ffffff;
      --ink: #172033;
      --muted: #64748b;
      --line: #d9dee8;
      --shadow: 0 8px 24px rgba(15, 23, 42, 0.08);
    }

    * { box-sizing: border-box; }
    body {
      margin: 0;
      background: var(--bg);
      color: var(--ink);
      font-family: Inter, Segoe UI, Roboto, Arial, sans-serif;
      line-height: 1.4;
    }

    header {
      position: relative;
      background:
        linear-gradient(90deg, rgba(18, 32, 51, 0.78), rgba(18, 32, 51, 0.34)),
        url("Rainbow Background.jpg") center / cover no-repeat;
      color: white;
      padding: 14px 28px;
      border-bottom: 4px solid #7c3aed;
    }

    header h1 {
      margin: 0 0 6px;
      font-size: 24px;
      letter-spacing: 0;
    }

    header p {
      margin: 0;
      color: #d5deea;
      font-size: 13px;
    }

    header .nav-links {
      position: absolute;
      top: 16px;
      right: 28px;
      display: flex;
      gap: 8px;
      flex-wrap: wrap;
    }

    header .nav-links a {
      display: inline-block;
      color: white;
      font-size: 13px;
      font-weight: 700;
      text-decoration: none;
      border: 1px solid rgba(255, 255, 255, 0.55);
      border-radius: 6px;
      padding: 5px 9px;
      background: rgba(255, 255, 255, 0.14);
    }

    main {
      width: min(1480px, calc(100vw - 32px));
      margin: 18px auto 40px;
    }

    .toolbar {
      position: sticky;
      top: 0;
      z-index: 20;
      display: grid;
      grid-template-columns: repeat(3, minmax(180px, 1fr));
      gap: 10px;
      padding: 10px 0;
      margin-bottom: 14px;
      background: var(--bg);
    }

    .filter,
    .kpi,
    .panel {
      background: var(--panel);
      border: 1px solid var(--line);
      border-radius: 8px;
      box-shadow: var(--shadow);
    }

    .filter {
      padding: 8px 10px;
    }

    label {
      display: block;
      color: var(--muted);
      font-size: 11px;
      font-weight: 700;
      margin-bottom: 5px;
      text-transform: uppercase;
    }

    select,
    input {
      width: 100%;
      border: 1px solid var(--line);
      border-radius: 6px;
      padding: 7px 9px;
      color: var(--ink);
      background: white;
      font: inherit;
      font-size: 13px;
    }

    .kpis {
      display: grid;
      grid-template-columns: repeat(4, minmax(160px, 1fr));
      gap: 10px;
      margin-bottom: 14px;
    }

    .kpi {
      padding: 11px 12px;
      min-height: 78px;
    }

    .kpi span {
      display: block;
      color: var(--muted);
      font-size: 11px;
      font-weight: 700;
      text-transform: uppercase;
    }

    .kpi strong {
      display: block;
      margin-top: 7px;
      font-size: clamp(17px, 1.5vw, 24px);
      line-height: 1.1;
      overflow-wrap: anywhere;
    }

    .panel {
      padding: 16px;
    }

    .panel h2 {
      margin: 0 0 12px;
      font-size: 17px;
    }

    .footnote { color: var(--muted); font-size: 12px; margin: 0 0 10px; }

    .table-tools {
      display: grid;
      grid-template-columns: 1fr auto;
      gap: 10px;
      margin-bottom: 10px;
    }

    .table-wrap {
      max-height: 560px;
      overflow: auto;
      border: 1px solid var(--line);
      border-radius: 8px;
    }

    table {
      width: 100%;
      table-layout: fixed;
      border-collapse: collapse;
      font-size: 12.5px;
    }

    th,
    td {
      padding: 8px 8px;
      border-bottom: 1px solid var(--line);
      text-align: center;
      white-space: normal;
      overflow-wrap: break-word;
    }

    th {
      position: sticky;
      top: 0;
      background: #eef2f7;
      color: #334155;
      z-index: 1;
      cursor: pointer;
      user-select: none;
    }

    .num { text-align: center; font-variant-numeric: tabular-nums; }

    .export-btn {
      border: 1px solid var(--line);
      border-radius: 6px;
      background: white;
      padding: 7px 12px;
      font-size: 12px;
      font-weight: 700;
      cursor: pointer;
    }

    .expiring-expired { color: #b42318; font-weight: 800; }
    .expiring-urgent { color: #b42318; font-weight: 700; }
    .expiring-watch { color: #b45309; font-weight: 700; }

    .doc-link {
      display: inline-flex;
      align-items: center;
      justify-content: center;
      width: 28px;
      height: 28px;
      text-decoration: none;
      font-size: 17px;
      line-height: 1;
      background: #eaf1ff;
      border: 1px solid #b9d1ff;
      border-radius: 7px;
      box-shadow: 0 1px 2px rgba(36, 107, 254, 0.15);
      transition: transform 0.1s ease, box-shadow 0.1s ease, background 0.1s ease;
    }
    .doc-link:hover {
      background: #d9e6ff;
      box-shadow: 0 2px 5px rgba(36, 107, 254, 0.3);
      transform: translateY(-1px);
    }
    th.doc-col, td.doc-col { width: 48px; text-align: center; padding-left: 4px; padding-right: 4px; }

    .chart-row {
      display: grid;
      grid-template-columns: 1fr 1fr;
      gap: 14px;
      margin-bottom: 14px;
    }

    .chart-row .panel {
      margin-bottom: 0;
    }

    @media (max-width: 1100px) {
      .toolbar, .kpis { grid-template-columns: repeat(2, minmax(160px, 1fr)); }
      .chart-row { grid-template-columns: 1fr; }
    }

    @media (max-width: 640px) {
      main { width: min(100vw - 20px, 1480px); }
      .toolbar, .kpis { grid-template-columns: 1fr; }
    }
  </style>
</head>
<body>
  <header>
    <h1>Insurance Analytics</h1>
    <p id="sourceLabel"></p>
    <div class="nav-links">
      <a href="home_dashboard.html">Home</a>
      <a href="wealth_dashboard.html">Wealth</a>
      <a href="mfc_dashboard.html">Mutual Fund</a>
      <a href="ulip_dashboard.html">ULIP</a>
      <a href="tax_dashboard.html">Income Tax</a>
      <a href="bank_dashboard.html">Spend Analytics</a>
    </div>
  </header>

  <main>
    <section class="toolbar">
      <div class="filter">
        <label for="personFilter">Person Insured</label>
        <select id="personFilter"></select>
      </div>
      <div class="filter">
        <label for="platformFilter">Platform</label>
        <select id="platformFilter"></select>
      </div>
      <div class="filter">
        <label for="typeFilter">Type</label>
        <select id="typeFilter"></select>
      </div>
    </section>

    <section class="kpis">
      <article class="kpi"><span>Policies</span><strong id="kpiCount"></strong></article>
      <article class="kpi"><span>Total Sum Assured</span><strong id="kpiSumAssured"></strong></article>
      <article class="kpi"><span>Total Yearly Premium</span><strong id="kpiPremium"></strong></article>
      <article class="kpi"><span>Total Current Value</span><strong id="kpiCurrentValue"></strong></article>
    </section>

    <div class="chart-row">
      <section class="panel">
        <h2>Total Sum Assured by Person &mdash; Life Insurance</h2>
        <svg id="sumAssuredByPersonChart" viewBox="0 0 900 260" role="img"></svg>
      </section>
      <section class="panel">
        <h2>Total Sum Assured by Person &mdash; Health Insurance</h2>
        <svg id="sumAssuredByPersonHealthChart" viewBox="0 0 900 260" role="img"></svg>
      </section>
    </div>

    <section class="panel">
      <h2>Policies</h2>
      <div class="table-tools">
        <span></span>
        <button type="button" class="export-btn" data-table="policyTable" data-filename="insurance_policies.csv">Export CSV</button>
      </div>
      <div class="table-wrap">
        <table id="policyTable"></table>
      </div>
    </section>

    <p class="footnote">ULIP, (life) Insurance, Health Insurance, and Car Insurance policies from the Investment Sheet, in one filterable view. ULIP Current Value is refreshed from the latest ICICI Pru statement, same as the Wealth Analytics dashboard. "Expiring In" is computed against today's date each time this page is opened, so it stays accurate between dashboard regenerations - it isn't frozen at build time.</p>
  </main>

  <script>
    const DATA = __INSURANCE_DATA__;
    const money = window.__wdMoney(new Intl.NumberFormat("en-IN", { style: "currency", currency: "INR", maximumFractionDigits: 0 }));
    const colours = DATA.colours;

    const state = {
      sort: { key: "_expiringDays", direction: 1 },
    };

    const byId = (id) => document.getElementById(id);
    const labelOf = (value) => value === null || value === undefined || value === "" ? "Unspecified" : String(value);

    function escapeHtml(value) {
      return String(value ?? "")
        .replaceAll("&", "&amp;")
        .replaceAll("<", "&lt;")
        .replaceAll(">", "&gt;")
        .replaceAll('"', "&quot;")
        .replaceAll("'", "&#039;");
    }

    function formatDate(value) {
      if (!value) return "";
      const date = new Date(value + "T00:00:00");
      if (Number.isNaN(date.getTime())) return labelOf(value);
      const day = String(date.getDate()).padStart(2, "0");
      const month = String(date.getMonth() + 1).padStart(2, "0");
      const year = date.getFullYear();
      return `${day}-${month}-${year}`;
    }

    // Calendar-aware "x year(s), y month(s), z day(s)" difference between
    // today and a maturity date, computed here (client side) rather than at
    // dashboard build time, so it stays accurate no matter how long it's
    // been since the last "Update Dashboard" run. isPast is true once the
    // policy has gone past its Maturity Date.
    function expiringInfo(maturityDateStr) {
      if (!maturityDateStr) return null;
      const target = new Date(maturityDateStr + "T00:00:00");
      if (Number.isNaN(target.getTime())) return null;
      const today = new Date();
      today.setHours(0, 0, 0, 0);
      const isPast = target < today;
      const from = isPast ? target : today;
      const to = isPast ? today : target;
      let totalMonths = (to.getFullYear() - from.getFullYear()) * 12 + (to.getMonth() - from.getMonth());
      let anchor = new Date(from.getFullYear(), from.getMonth() + totalMonths, from.getDate());
      if (anchor > to) {
        totalMonths -= 1;
        anchor = new Date(from.getFullYear(), from.getMonth() + totalMonths, from.getDate());
      }
      const days = Math.round((to - anchor) / 86400000);
      const years = Math.floor(totalMonths / 12);
      const months = totalMonths % 12;
      const totalDays = Math.round((to - from) / 86400000);
      return { years, months, days, isPast, totalDays, signedDays: isPast ? -totalDays : totalDays };
    }

    // Policies with an investment/cash component (ULIP, Insurance) "mature"
    // at their end date; pure protection cover (Health Insurance, Car
    // Insurance) "expires" instead - matches how each is actually referred
    // to once the date has passed.
    function maturedOrExpiredWord(type) {
      return type === "Health Insurance" || type === "Car Insurance" ? "Expired" : "Matured";
    }

    function expiringLabel(info, type) {
      if (!info) return "—";
      if (info.isPast) return maturedOrExpiredWord(type);
      const parts = [];
      if (info.years) parts.push(`${info.years}Y`);
      if (info.months) parts.push(`${info.months}M`);
      parts.push(`${info.days}D`);
      return parts.join(", ");
    }

    function expiringClass(info) {
      if (!info) return "";
      if (info.isPast) return "expiring-expired";
      if (info.totalDays <= 30) return "expiring-urgent";
      if (info.totalDays <= 90) return "expiring-watch";
      return "";
    }

    function insuranceRows() {
      return (DATA.policies || []).map((p) => {
        const info = expiringInfo(p.maturityDate);
        return {
          "Type": p.type,
          "Person Insured": p.personInsured,
          "Platform": p.platform,
          "Start Date": p.dateOfInvestment,
          "Maturity Date": p.maturityDate,
          "Yearly Premium": p.yearlyPremium,
          "Total Premium Paid": p.totalPremiumPaid,
          "Sum Assured": p.sumAssured,
          "Current Value": p.currentValue,
          "Expiring In": expiringLabel(info, p.type),
          "_expiringDays": info ? info.signedDays : Number.POSITIVE_INFINITY,
          "_expiringClass": expiringClass(info),
          "_currentValue": p.currentValue,
          "_isPast": info ? info.isPast : false,
          "_documentFile": p.documentFile || null,
        };
      });
    }

    function filteredRows() {
      const person = byId("personFilter").value || "All";
      const platform = byId("platformFilter").value || "All";
      const type = byId("typeFilter").value || "All";
      return insuranceRows().filter((row) => {
        return (person === "All" || row["Person Insured"] === person)
          && (platform === "All" || row["Platform"] === platform)
          && (type === "All" || row["Type"] === type);
      });
    }

    function sortRows(rows, sort) {
      return [...rows].sort((a, b) => {
        const av = a[sort.key];
        const bv = b[sort.key];
        const an = Number(av);
        const bn = Number(bv);
        if (!Number.isNaN(an) && !Number.isNaN(bn) && av !== "" && bv !== "") return (an - bn) * sort.direction;
        return String(av ?? "").localeCompare(String(bv ?? "")) * sort.direction;
      });
    }

    const MONEY_COLUMNS = ["Yearly Premium", "Total Premium Paid", "Sum Assured", "Current Value"];
    const DATE_COLUMNS = ["Start Date", "Maturity Date"];
    const SORT_KEY_BY_COLUMN = { "Expiring In": "_expiringDays" };

    function tableCell(row, column) {
      if (column === "Document") {
        if (row["_documentFile"]) {
          return `<td class="doc-col"><a class="doc-link" href="${escapeHtml(row["_documentFile"])}" target="_blank" rel="noopener" title="Open policy document">📄</a></td>`;
        }
        return `<td class="doc-col"></td>`;
      }
      if (column === "Expiring In") {
        return `<td class="${escapeHtml(row["_expiringClass"] || "")}">${escapeHtml(row["Expiring In"])}</td>`;
      }
      if (MONEY_COLUMNS.includes(column)) {
        return `<td class="num">${escapeHtml(money.format(Number(row[column] || 0)))}</td>`;
      }
      if (DATE_COLUMNS.includes(column)) {
        return `<td>${escapeHtml(formatDate(row[column]))}</td>`;
      }
      return `<td>${escapeHtml(labelOf(row[column]))}</td>`;
    }

    function renderTable() {
      const columns = ["Type", "Person Insured", "Platform", "Start Date", "Maturity Date", "Yearly Premium", "Total Premium Paid", "Sum Assured", "Current Value", "Expiring In", "Document"];
      const rows = sortRows(filteredRows(), state.sort);
      const body = rows.map((row) => `<tr>${columns.map((column) => tableCell(row, column)).join("")}</tr>`).join("");
      const headers = columns.map((column) => {
        if (column === "Document") {
          return `<th class="doc-col"></th>`;
        }
        const key = SORT_KEY_BY_COLUMN[column] || column;
        const marker = state.sort.key === key ? (state.sort.direction === 1 ? " ▲" : " ▼") : "";
        return `<th data-key="${escapeHtml(key)}">${escapeHtml(column)}${marker}</th>`;
      }).join("");
      byId("policyTable").innerHTML = `<thead><tr>${headers}</tr></thead><tbody>${body}</tbody>`;
      byId("policyTable").querySelectorAll("th[data-key]").forEach((header) => {
        header.addEventListener("click", () => {
          const key = header.dataset.key;
          const direction = state.sort.key === key ? state.sort.direction * -1 : (key === "_expiringDays" ? 1 : -1);
          state.sort = { key, direction };
          renderTable();
        });
      });
      const exportColumns = columns.filter((column) => column !== "Document");
      const exportRows = rows.map((row) => ({ ...row, "Expiring In": row["Expiring In"] }));
      registerCsvExport("policyTable", exportColumns, exportRows);
    }

    function renderKpis() {
      const rows = filteredRows();
      // Excludes Health Insurance, same as the "Life Insurance" bar chart -
      // Health Insurance is protection-only cover with no sum-assured figure
      // comparable to ULIP/Insurance/Car Insurance.
      const sumAssured = rows
        .filter((row) => row["Type"] !== "Health Insurance")
        .reduce((total, row) => total + Number(row["Sum Assured"] || 0), 0);
      // Matured/expired policies no longer have a premium being paid, so
      // they're excluded from this total (they still count toward Policies,
      // Total Sum Assured, and Total Current Value above).
      const premium = rows.reduce((total, row) => total + (row["_isPast"] ? 0 : Number(row["Yearly Premium"] || 0)), 0);
      const currentValue = rows.reduce((total, row) => total + Number(row["_currentValue"] || 0), 0);
      byId("kpiCount").textContent = rows.length;
      byId("kpiSumAssured").textContent = money.format(sumAssured);
      byId("kpiPremium").textContent = money.format(premium);
      byId("kpiCurrentValue").textContent = money.format(currentValue);
    }

    function drawEmpty(svg, text) {
      svg.innerHTML = `<text class="empty" x="50%" y="50%" dominant-baseline="middle" text-anchor="middle">${escapeHtml(text)}</text>`;
    }

    function compactMoney(value) {
      const abs = Math.abs(value);
      if (abs >= 10000000) return `${(value / 10000000).toFixed(1)}Cr`;
      if (abs >= 100000) return `${(value / 100000).toFixed(1)}L`;
      if (abs >= 1000) return `${(value / 1000).toFixed(1)}K`;
      return money.format(value);
    }

    function truncate(value, length) {
      return value.length > length ? `${value.slice(0, length - 1)}...` : value;
    }

    // Groups the currently filtered policies by Person Insured, summing Sum
    // Assured. isHealth selects which side of the split this is: Life
    // Insurance (ULIP/Insurance/Car Insurance) always excludes Health
    // Insurance regardless of the Type filter, since it's protection-only
    // cover with no sum-assured figure comparable to those; the Health
    // Insurance view is the mirror image, Health Insurance policies only.
    function sumAssuredByPersonRows(isHealth) {
      const grouped = new Map();
      filteredRows()
        .filter((row) => (row["Type"] === "Health Insurance") === isHealth)
        .forEach((row) => {
          const person = labelOf(row["Person Insured"]);
          grouped.set(person, (grouped.get(person) || 0) + Number(row["Sum Assured"] || 0));
        });
      return [...grouped.entries()]
        .map(([label, value]) => ({ label, value }))
        .sort((a, b) => b.value - a.value);
    }

    function drawSumAssuredChart(svgId, allRows) {
      const svg = byId(svgId);
      const rows = allRows.filter((row) => row.value > 0);
      if (!rows.length) return drawEmpty(svg, "No data available");

      const width = 900;
      const pad = { left: 180, right: 110, top: 16, bottom: 16 };
      const rowHeight = 52;
      const height = pad.top + pad.bottom + rows.length * rowHeight;
      svg.setAttribute("viewBox", `0 0 ${width} ${height}`);
      const maxValue = Math.max(...rows.map((row) => row.value));
      const barWidth = width - pad.left - pad.right;
      svg.innerHTML = rows.map((row, index) => {
        const y = pad.top + index * rowHeight;
        const w = Math.max(2, (row.value / maxValue) * barWidth);
        const label = compactMoney(row.value);
        const labelX = pad.left + w + 10;
        const fitsRight = labelX < width - 70;
        return `
          <text x="${pad.left - 12}" y="${y + 29}" fill="#334155" font-size="16" text-anchor="end">${escapeHtml(truncate(row.label, 22))}</text>
          <rect x="${pad.left}" y="${y + 10}" width="${w}" height="32" rx="5" fill="${colours[index % colours.length]}"><title>${escapeHtml(row.label)}: ${money.format(row.value)}</title></rect>
          <text x="${fitsRight ? labelX : width - 10}" y="${y + 29}" fill="#64748b" font-size="16" font-weight="700" text-anchor="${fitsRight ? "start" : "end"}">${label}</text>
        `;
      }).join("");
    }

    function render() {
      renderKpis();
      renderTable();
      drawSumAssuredChart("sumAssuredByPersonChart", sumAssuredByPersonRows(false));
      drawSumAssuredChart("sumAssuredByPersonHealthChart", sumAssuredByPersonRows(true));
    }

    function populateFilter(id, values, allLabel) {
      const unique = [...new Set(values.filter(Boolean))].sort();
      byId(id).innerHTML = `<option value="All">${escapeHtml(allLabel)}</option>` + unique.map((v) => `<option>${escapeHtml(v)}</option>`).join("");
    }

    function setFilterOptions(id, values, currentValue, allLabel) {
      populateFilter(id, values, allLabel);
      const select = byId(id);
      const available = [...select.options].some((option) => option.value === currentValue);
      select.value = available ? currentValue : "All";
    }

    // Each filter's option list is narrowed to only the values that
    // actually co-occur with the other filters' current selections - same
    // cross-narrowing pattern used by every other filter set in this
    // project (e.g. the Combined Spend tab on Spend Analytics). The filter
    // that was just changed keeps its own full option list.
    function syncFilters(changedId = "") {
      const all = DATA.policies || [];
      const selected = {
        personFilter: byId("personFilter").value || "All",
        platformFilter: byId("platformFilter").value || "All",
        typeFilter: byId("typeFilter").value || "All",
      };
      const rows = all.filter((p) => {
        return (changedId === "personFilter" || selected.personFilter === "All" || p.personInsured === selected.personFilter)
          && (changedId === "platformFilter" || selected.platformFilter === "All" || p.platform === selected.platformFilter)
          && (changedId === "typeFilter" || selected.typeFilter === "All" || p.type === selected.typeFilter);
      });
      setFilterOptions("personFilter", rows.map((p) => p.personInsured), selected.personFilter, "All");
      setFilterOptions("platformFilter", rows.map((p) => p.platform), selected.platformFilter, "All");
      setFilterOptions("typeFilter", rows.map((p) => p.type), selected.typeFilter, "All Types");
    }

    function registerCsvExport(tableId, columns, rows) {
      window.__csvExports = window.__csvExports || {};
      window.__csvExports[tableId] = { columns, rows };
    }
    function wireExportButtons() {
      document.querySelectorAll(".export-btn[data-table]").forEach((btn) => {
        btn.addEventListener("click", () => {
          const info = (window.__csvExports || {})[btn.dataset.table];
          if (!info) return;
          window.wdExportCsv(btn.dataset.filename || (btn.dataset.table + ".csv"), info.columns, info.rows);
        });
      });
    }

    function init() {
      byId("sourceLabel").textContent = `Source: ${DATA.sourceFile} · ${DATA.summary.policyCount} polic${DATA.summary.policyCount === 1 ? "y" : "ies"}`;
      syncFilters();
      ["personFilter", "platformFilter", "typeFilter"].forEach((id) => {
        byId(id).addEventListener("change", () => {
          syncFilters(id);
          render();
        });
      });
      render();
    }

    init();
    wireExportButtons();
  </script>
</body>
</html>
"""


TAX_TEMPLATE = r"""<!doctype html>
<html lang="en">
<head>
  <meta charset="utf-8">
  <meta name="viewport" content="width=device-width, initial-scale=1">
  <title>Income Tax Analytics</title>
  <style>
    :root {
      --bg: #f6f7f9;
      --panel: #ffffff;
      --ink: #172033;
      --muted: #64748b;
      --line: #d9dee8;
      --shadow: 0 8px 24px rgba(15, 23, 42, 0.08);
    }

    * { box-sizing: border-box; }
    body {
      margin: 0;
      background: var(--bg);
      color: var(--ink);
      font-family: Inter, Segoe UI, Roboto, Arial, sans-serif;
      line-height: 1.4;
    }

    header {
      position: relative;
      background:
        linear-gradient(90deg, rgba(18, 32, 51, 0.78), rgba(18, 32, 51, 0.34)),
        url("Rainbow Background.jpg") center / cover no-repeat;
      color: white;
      padding: 14px 28px;
      border-bottom: 4px solid #19a974;
    }

    header h1 {
      margin: 0 0 6px;
      font-size: 24px;
      letter-spacing: 0;
    }

    header p {
      margin: 0;
      color: #d5deea;
      font-size: 13px;
    }

    header .nav-links {
      position: absolute;
      top: 16px;
      right: 28px;
      display: flex;
      gap: 8px;
    }

    header .nav-links a {
      display: inline-block;
      color: white;
      font-size: 13px;
      font-weight: 700;
      text-decoration: none;
      border: 1px solid rgba(255, 255, 255, 0.55);
      border-radius: 6px;
      padding: 5px 9px;
      background: rgba(255, 255, 255, 0.14);
    }

    main {
      width: min(1480px, calc(100vw - 32px));
      margin: 18px auto 40px;
    }

    .toolbar {
      position: sticky;
      top: 0;
      z-index: 20;
      display: grid;
      grid-template-columns: repeat(4, minmax(180px, 1fr));
      gap: 10px;
      padding: 10px 0;
      margin-bottom: 14px;
      background: var(--bg);
    }

    .kpis {
      display: grid;
      grid-template-columns: repeat(5, minmax(160px, 1fr));
      gap: 10px;
      margin-bottom: 14px;
    }

    .filter,
    .kpi,
    .panel {
      background: var(--panel);
      border: 1px solid var(--line);
      border-radius: 8px;
      box-shadow: var(--shadow);
    }

    .filter {
      padding: 8px 10px;
    }

    label {
      display: block;
      color: var(--muted);
      font-size: 11px;
      font-weight: 700;
      margin-bottom: 5px;
      text-transform: uppercase;
    }

    select {
      width: 100%;
      border: 1px solid var(--line);
      border-radius: 6px;
      padding: 7px 9px;
      color: var(--ink);
      background: white;
      font: inherit;
      font-size: 13px;
    }

    .kpi {
      padding: 11px 12px;
      min-height: 78px;
    }

    .kpi span {
      display: block;
      color: var(--muted);
      font-size: 11px;
      font-weight: 700;
      text-transform: uppercase;
    }

    .kpi strong {
      display: block;
      margin-top: 7px;
      font-size: clamp(17px, 1.5vw, 24px);
      line-height: 1.1;
      overflow-wrap: anywhere;
    }

    .grid {
      display: grid;
      grid-template-columns: repeat(12, 1fr);
      gap: 14px;
    }

    .panel {
      padding: 16px;
      min-height: 200px;
    }

    .span-12 { grid-column: span 12; }

    /* Section nav: shows one cluster of panels at a time instead of all N
       stacked in one long scroll. Same pattern as the Mutual Fund Analytics
       dashboard. */
    .dashboard-body { display: flex; align-items: flex-start; gap: 16px; }
    .side-nav {
      display: flex;
      flex-direction: column;
      gap: 6px;
      width: 190px;
      flex-shrink: 0;
      position: sticky;
      top: 0;
      max-height: calc(100vh - 24px);
      overflow-y: auto;
    }
    .side-nav button {
      text-align: left;
      padding: 10px 12px;
      border: 1px solid var(--line);
      border-radius: 8px;
      background: var(--panel);
      color: var(--ink);
      font: inherit;
      font-size: 13px;
      font-weight: 700;
      cursor: pointer;
      box-shadow: var(--shadow);
    }
    .side-nav button:hover:not(.active) { border-color: #19a974; }
    .side-nav button.active { background: #19a974; color: white; border-color: #19a974; }
    #panelGrid { flex: 1; min-width: 0; }

    .sub-nav { grid-column: span 12; display: flex; flex-wrap: wrap; gap: 8px; margin: -4px 0 -6px; }
    .sub-nav button {
      padding: 8px 14px;
      border: 1px solid var(--line);
      border-radius: 999px;
      background: var(--panel);
      color: var(--ink);
      font: inherit;
      font-size: 13px;
      font-weight: 700;
      cursor: pointer;
    }
    .sub-nav button:hover:not(.active) { border-color: #19a974; }
    .sub-nav button.active { background: #19a974; color: white; border-color: #19a974; }

    @media (max-width: 900px) {
      .dashboard-body { flex-direction: column; }
      .side-nav { flex-direction: row; width: 100%; overflow-x: auto; position: static; max-height: none; }
    }

    .panel h2 {
      margin: 0 0 12px;
      font-size: 17px;
    }

    .footnote { color: var(--muted); font-size: 12px; margin: 0 0 12px; }

    .table-wrap {
      overflow: visible;
    }

    table {
      width: 100%;
      table-layout: fixed;
      border-collapse: collapse;
      font-size: 13px;
    }

    th, td {
      padding: 9px 8px;
      border-bottom: 1px solid var(--line);
      text-align: right;
      white-space: normal;
      overflow-wrap: anywhere;
    }

    th:first-child, td:first-child {
      text-align: left;
    }

    th {
      cursor: pointer;
      color: var(--muted);
      font-size: 11px;
      font-weight: 800;
      text-transform: uppercase;
      user-select: none;
    }

    tbody tr:hover {
      background: #f8fafc;
    }

    td.num {
      font-variant-numeric: tabular-nums;
    }

    #taxCalculationTable {
      width: auto;
      table-layout: auto;
      min-width: 0;
    }

    #taxCalculationTable th,
    #taxCalculationTable td {
      white-space: nowrap;
      min-width: 130px;
    }

    #taxCalculationTable th:first-child,
    #taxCalculationTable td:first-child {
      min-width: 210px;
      white-space: normal;
    }

    #taxCalculationTable tr.row-blue td {
      background: #e6f2fd;
    }

    #taxCalculationTable tr.row-amber td {
      background: #fef3e2;
    }

    #taxCalculationTable tr.row-green td {
      background: #e5f6ee;
    }

    #taxCalculationTable tr.row-purple td {
      background: #f1eafb;
    }

    #taxCalculationTable tr.row-payable td {
      background: #fdeaea;
      color: #b42318;
      font-weight: 800;
    }

    .status-pill {
      display: inline-flex;
      align-items: center;
      justify-content: center;
      min-width: 74px;
      padding: 4px 8px;
      border-radius: 999px;
      font-size: 12px;
      font-weight: 800;
    }
    .status-good {
      background: #dcfce7;
      color: #166534;
    }
    .status-watch {
      background: #fee2e2;
      color: #991b1b;
    }

    @media (max-width: 640px) {
      main { width: min(100vw - 20px, 1480px); }
      .kpis { grid-template-columns: 1fr; }
    }
  </style>
</head>
<body>
  <header>
    <h1>Income Tax Analytics</h1>
    <p id="sourceLabel"></p>
    <div class="nav-links">
      <a href="home_dashboard.html">Home</a>
      <a href="wealth_dashboard.html">Wealth</a>
      <a href="mfc_dashboard.html">Mutual Fund</a>
      <a href="ulip_dashboard.html">ULIP</a>
      <a href="insurance_dashboard.html">Insurance</a>
      <a href="bank_dashboard.html">Spend Analytics</a>
    </div>
  </header>

  <main>
    <section class="toolbar">
      <div class="filter">
        <label for="personFilter">Person</label>
        <select id="personFilter"></select>
      </div>
      <div class="filter">
        <label for="fyFilter">Financial Year</label>
        <select id="fyFilter"></select>
      </div>
    </section>

    <section class="kpis">
      <article class="kpi" id="kpiEarningsCard" style="display: none;"><span>Total Earnings</span><strong id="kpiTotalEarnings"></strong></article>
      <article class="kpi"><span>Total STCG</span><strong id="kpiTotalStcg"></strong></article>
      <article class="kpi"><span>Total LTCG</span><strong id="kpiTotalLtcg"></strong></article>
      <article class="kpi"><span>Total Capital Gains</span><strong id="kpiGrandTotal"></strong></article>
      <article class="kpi" id="kpiTaxPayableCard" style="display: none;"><span>Total Tax Payable</span><strong id="kpiTaxPayable"></strong></article>
    </section>

    <div class="dashboard-body">
      <nav class="side-nav" id="sectionNav">
        <button type="button" data-section="taxCalculation" data-requires="taxCalculations">Tax Calculation</button>
        <button type="button" data-section="capitalGains">Capital Gains</button>
        <button type="button" data-section="harvesting" data-requires="harvest">Harvesting</button>
      </nav>
      <section class="grid" id="panelGrid">
      <article class="panel span-12" id="taxCalculationPanel" data-section="taxCalculation">
        <h2>Tax Calculation</h2>
        <p class="footnote">Earnings, deductions, interest and dividends are read from "Template for Tax calculation.xlsx"; STCG/LTCG figures come from each person's Capital Gains Statement Summary sheet. Tax is computed using actual new-regime FY2025-26 slabs, with STCG debt/equity netted against each other (LTCG kept independent), flat 20% on STCG-equity, flat 12.5% on LTCG above Rs 1,25,000 exemption, Section 87A rebate on slab tax only, and 4% cess. "Net Capital Loss Carried Forward" shows this year's unused STCG/LTCG loss eligible under Section 74 to carry forward up to 8 assessment years; it is informational only and is not yet applied against any other year's figures.</p>
        <div class="table-tools">
          <button type="button" class="export-btn" data-table="taxCalculationTable" data-filename="tax_calculation.csv">Export CSV</button>
        </div>
        <div class="table-wrap">
          <table id="taxCalculationTable"></table>
        </div>
      </article>
      <article class="panel span-12" data-section="capitalGains">
        <h2>Capital Gains Summary</h2>
        <p class="footnote" id="sourceFootnote"></p>
        <div class="table-tools">
          <button type="button" class="export-btn" data-table="capitalGainsTable" data-filename="capital_gains.csv">Export CSV</button>
        </div>
        <div class="table-wrap">
          <table id="capitalGainsTable"></table>
        </div>
      </article>
      <div class="sub-nav" data-parent-section="harvesting">
        <button type="button" data-subsection="headroom">LTCG Exemption Headroom</button>
        <button type="button" data-subsection="lossHarvesting">Tax-Loss Harvesting</button>
      </div>
      <article class="panel span-12" id="headroomPanel" data-section="harvesting" data-subsection="headroom">
        <h2>LTCG Exemption Headroom &mdash; <span id="headroomFy"></span></h2>
        <p class="footnote">Equity LTCG up to Rs 1,25,000 per person per financial year is tax-free (Section 112A). "Harvestable LT Gains" estimates unrealized gains on equity fund units held over 12 months (FIFO estimate from CAS data, gain assumed even across units). "Suggested Harvest" is the amount that could be realized this FY without LTCG tax. Realized LTCG is read from the current FY's Capital Gains Statement if present in the Income Tax folder, else assumed zero. Estimates only &mdash; verify with your tax advisor before acting.</p>
        <div class="table-wrap">
          <table id="headroomTable"></table>
        </div>
      </article>
      <article class="panel span-12" id="lossPanel" data-section="harvesting" data-subsection="lossHarvesting">
        <h2>Tax-Loss Harvesting Candidates</h2>
        <p class="footnote">Funds currently valued below their invested amount. Realizing these losses can offset capital gains: short-term losses set off against both STCG and LTCG, long-term losses against LTCG only; unused losses carry forward up to 8 years. "Long-Term Share" is the estimated portion of units held over 12 months.</p>
        <div class="table-wrap">
          <table id="lossTable"></table>
        </div>
      </article>
      </section>
    </div>
  </main>

  <script>
    const DATA = __TAX_DATA__;
    const money = window.__wdMoney(new Intl.NumberFormat("en-IN", { style: "currency", currency: "INR", maximumFractionDigits: 0 }));
    const number = new Intl.NumberFormat("en-IN");

    const state = {
      sort: { key: "Total Capital Gains", direction: -1 },
    };

    function byId(id) {
      return document.getElementById(id);
    }

    function labelOf(value) {
      return value === null || value === undefined || value === "" ? "Unspecified" : String(value);
    }

    function escapeHtml(value) {
      return String(value ?? "")
        .replaceAll("&", "&amp;")
        .replaceAll("<", "&lt;")
        .replaceAll(">", "&gt;")
        .replaceAll('"', "&quot;")
        .replaceAll("'", "&#039;");
    }

    function capitalGainsRows() {
      return DATA.capitalGains.map((row) => ({
        Person: row.person,
        "Debt STCG": row.debtStcg,
        "Equity STCG": row.equityStcg,
        "Total STCG": row.totalStcg,
        "LTCG With Indexation": row.ltcgWithIndex,
        "LTCG Without Indexation": row.ltcgWithoutIndex,
        "Total LTCG": row.totalLtcg,
        "Total Capital Gains": row.totalStcg + row.totalLtcg,
        "Financial Year": row.financialYear || DATA.financialYear,
      }));
    }

    function populateFilters() {
      const rows = capitalGainsRows();
      const people = [...new Set(rows.map((row) => labelOf(row.Person)))].sort();
      const years = [...new Set(rows.map((row) => labelOf(row["Financial Year"])))].sort();

      byId("personFilter").innerHTML = `<option value="All">All</option>` + people.map((person) => `<option>${escapeHtml(person)}</option>`).join("");
      byId("fyFilter").innerHTML = `<option value="All">All</option>` + years.map((year) => `<option>${escapeHtml(year)}</option>`).join("");
    }

    function filteredRows() {
      const person = byId("personFilter").value || "All";
      const year = byId("fyFilter").value || "All";
      return capitalGainsRows().filter((row) => {
        return (person === "All" || labelOf(row.Person) === person)
          && (year === "All" || labelOf(row["Financial Year"]) === year);
      });
    }

    function sortRows(rows, sort) {
      return [...rows].sort((a, b) => {
        const av = a[sort.key];
        const bv = b[sort.key];
        const an = Number(av);
        const bn = Number(bv);
        if (!Number.isNaN(an) && !Number.isNaN(bn)) return (an - bn) * sort.direction;
        return String(av ?? "").localeCompare(String(bv ?? "")) * sort.direction;
      });
    }

    function tableCell(row, column) {
      const value = row[column];
      const textColumns = ["Person", "Financial Year"];
      const numeric = !textColumns.includes(column);
      let display = value === null || value === undefined ? "" : String(value);
      if (numeric && value !== null && value !== undefined) {
        display = money.format(Number(value || 0));
      }
      return `<td class="${numeric ? "num" : ""}">${escapeHtml(display)}</td>`;
    }

    function renderCapitalGainsTable() {
      const columns = ["Person", "Financial Year", "Debt STCG", "Equity STCG", "Total STCG", "LTCG With Indexation", "LTCG Without Indexation", "Total LTCG", "Total Capital Gains"];
      const rows = sortRows(filteredRows(), state.sort);
      const body = rows.map((row) => `<tr>${columns.map((column) => tableCell(row, column)).join("")}</tr>`).join("");
      const headers = columns.map((column) => {
        const marker = state.sort.key === column ? (state.sort.direction === 1 ? " ▲" : " ▼") : "";
        return `<th data-key="${escapeHtml(column)}">${escapeHtml(column)}${marker}</th>`;
      }).join("");
      byId("capitalGainsTable").innerHTML = `<thead><tr>${headers}</tr></thead><tbody>${body}</tbody>`;
      byId("capitalGainsTable").querySelectorAll("th").forEach((header) => {
        header.addEventListener("click", () => {
          const key = header.dataset.key;
          const direction = state.sort.key === key ? state.sort.direction * -1 : -1;
          state.sort = { key, direction };
          render();
        });
      });
      registerCsvExport("capitalGainsTable", columns, rows);
    }

    function taxCalculationRows() {
      return (DATA.taxCalculations || []).map((row) => ({
        Person: row.person,
        "Financial Year": row.financialYear,
        "Salary/Pension": row.salaryPension,
        "Standard Deduction": row.standardDeduction,
        "Interest on FDs": row.interestFd,
        "Interest on Savings": row.interestSavings,
        Dividends: row.dividends,
        "Other Income": row.otherIncome,
        "STCG Debt": row.stcgDebt,
        "STCG Equity": row.stcgEquity,
        LTCG: row.ltcg,
        "Earnings Total": row.earningsTotal,
        "Capital Gains Total": row.capitalGainsTotal,
        "Slab Income (A)": row.earningsAtSlab,
        "Taxable STCG Equity @20% (B)": row.stcgEquityTaxable,
        "Taxable LTCG @12.5% (C)": row.taxableLtcg,
        "Tax Collected": row.taxCollected,
        "Tax on Slab Income (A)": row.taxOnA,
        "Tax on STCG (B)": row.taxOnStcg,
        "Tax on LTCG (C)": row.taxOnLtcg,
        "Cess @ 4%": row.cess,
        "Tax Payable": row.taxPayable,
        "Net Capital Loss Carried Forward": -Math.abs(row.netLossCarriedForward || 0) || 0,
      }));
    }

    function filteredTaxRows() {
      const person = byId("personFilter").value || "All";
      const year = byId("fyFilter").value || "All";
      return taxCalculationRows().filter((row) => {
        return (person === "All" || labelOf(row.Person) === person)
          && (year === "All" || labelOf(row["Financial Year"]) === year);
      });
    }

    const TAX_ROW_LABELS = [
      "Salary/Pension",
      "Standard Deduction",
      "Interest on FDs",
      "Interest on Savings",
      "Dividends",
      "Other Income",
      "STCG Debt",
      "STCG Equity",
      "LTCG",
      "Net Capital Loss Carried Forward",
      "Earnings Total",
      "Capital Gains Total",
      "Slab Income (A)",
      "Taxable STCG Equity @20% (B)",
      "Taxable LTCG @12.5% (C)",
      "Tax Collected",
      "Tax on Slab Income (A)",
      "Tax on STCG (B)",
      "Tax on LTCG (C)",
      "Cess @ 4%",
      "Tax Payable",
    ];

    function columnLabelFor(row) {
      const year = byId("fyFilter").value || "All";
      return year === "All" ? `${row.Person} (${row["Financial Year"]})` : row.Person;
    }

    // Row-level shading for readability: Standard Deduction/Tax Collected
    // get a light-blue tint, the three subtotal rows each get their own
    // colour, and Tax Payable is called out in bold red.
    const TAX_ROW_STYLES = {
      "Standard Deduction": "row-blue",
      "Tax Collected": "row-blue",
      "Earnings Total": "row-amber",
      "Capital Gains Total": "row-green",
      "Slab Income (A)": "row-purple",
      "Tax Payable": "row-payable",
    };

    function renderTaxCalculationTable() {
      const rows = filteredTaxRows();
      const columnLabels = rows.map((row) => columnLabelFor(row));
      const headers = ["Item Details", ...columnLabels].map((label) => `<th>${escapeHtml(label)}</th>`).join("");
      const body = TAX_ROW_LABELS.map((label) => {
        const cells = rows.map((row) => tableCell(row, label)).join("");
        const rowClass = TAX_ROW_STYLES[label] || "";
        return `<tr class="${rowClass}"><td>${escapeHtml(label)}</td>${cells}</tr>`;
      }).join("");
      byId("taxCalculationTable").innerHTML = `<thead><tr>${headers}</tr></thead><tbody>${body}</tbody>`;
      const exportColumns = ["Item Details", ...columnLabels];
      const exportRows = TAX_ROW_LABELS.map((label) => {
        const record = { "Item Details": label };
        rows.forEach((row, index) => {
          const value = row[label];
          record[columnLabels[index]] = value === null || value === undefined ? "" : money.format(Number(value || 0));
        });
        return record;
      });
      registerCsvExport("taxCalculationTable", exportColumns, exportRows);
    }

    function render() {
      const rows = filteredRows();
      const totalStcg = rows.reduce((total, row) => total + row["Total STCG"], 0);
      const totalLtcg = rows.reduce((total, row) => total + row["Total LTCG"], 0);
      const totalCapitalGains = rows.reduce((total, row) => total + row["Total Capital Gains"], 0);

      byId("kpiTotalStcg").textContent = money.format(totalStcg);
      byId("kpiTotalLtcg").textContent = money.format(totalLtcg);
      byId("kpiGrandTotal").textContent = money.format(totalCapitalGains);
      renderCapitalGainsTable();
      renderHarvestPanels();

      if (DATA.taxCalculations && DATA.taxCalculations.length) {
        const taxRows = filteredTaxRows();
        const totalEarnings = taxRows.reduce((total, row) => total + row["Earnings Total"], 0);
        const totalTaxPayable = taxRows.reduce((total, row) => total + row["Tax Payable"], 0);
        byId("kpiEarningsCard").style.display = "";
        byId("kpiTotalEarnings").textContent = money.format(totalEarnings);
        byId("kpiTaxPayableCard").style.display = "";
        byId("kpiTaxPayable").textContent = money.format(totalTaxPayable);
        renderTaxCalculationTable();
      }
    }

    function renderHarvestPanels() {
      const harvest = DATA.harvest || {};
      if (!harvest.available) {
        return;
      }
      const person = byId("personFilter").value || "All";
      byId("headroomFy").textContent = harvest.currentFy || "";

      const headroomRows = (harvest.headroom || []).filter((row) => person === "All" || row.person === person);
      const headroomColumns = ["Person", "Realized Equity LTCG", "Exemption Limit", "Headroom Left", "Harvestable LT Gains (est.)", "Suggested Harvest"];
      const headroomBody = headroomRows.map((row) => `<tr>
        <td>${escapeHtml(row.person)}</td>
        <td class="num">${money.format(row.realizedLtcg)}</td>
        <td class="num">${money.format(row.limit)}</td>
        <td class="num">${money.format(row.headroom)}</td>
        <td class="num">${money.format(row.harvestable)}</td>
        <td class="num"><strong>${money.format(row.suggested)}</strong></td>
      </tr>`).join("");
      byId("headroomTable").innerHTML = headroomRows.length
        ? `<thead><tr>${headroomColumns.map((column) => `<th>${escapeHtml(column)}</th>`).join("")}</tr></thead><tbody>${headroomBody}</tbody>`
        : `<tbody><tr><td>No portfolio data available.</td></tr></tbody>`;

      const lossRows = (harvest.lossCandidates || []).filter((row) => person === "All" || row.person === person);
      const lossColumns = ["Person", "Fund", "Category", "Invested Value", "Current Value", "Unrealized Loss", "Long-Term Share"];
      const lossBody = lossRows.map((row) => `<tr>
        <td>${escapeHtml(row.person)}</td>
        <td>${escapeHtml(row.fund)}</td>
        <td>${escapeHtml(row.category)}</td>
        <td class="num">${money.format(row.invested)}</td>
        <td class="num">${money.format(row.current)}</td>
        <td class="num">${money.format(row.gain)}</td>
        <td class="num">${Math.round((row.ltFraction || 0) * 100)}%</td>
      </tr>`).join("");
      byId("lossTable").innerHTML = lossRows.length
        ? `<thead><tr>${lossColumns.map((column) => `<th>${escapeHtml(column)}</th>`).join("")}</tr></thead><tbody>${lossBody}</tbody>`
        : `<tbody><tr><td>No funds are currently at a meaningful loss.</td></tr></tbody>`;
    }

    function init() {
      byId("sourceLabel").textContent = `Source: ${DATA.sourceFolder} · ${DATA.financialYear}`;
      byId("sourceFootnote").textContent = "Short Term Capital Gain split into Debt and Equity fund categories, classified from scheme names in each family member's Capital Gains Statement. Long Term Capital Gain shown with and without indexation, as reported.";
      populateFilters();
      byId("personFilter").addEventListener("change", render);
      byId("fyFilter").addEventListener("change", render);
      render();
    }

    function registerCsvExport(tableId, columns, rows) {
      window.__csvExports = window.__csvExports || {};
      window.__csvExports[tableId] = { columns, rows };
    }
    function wireExportButtons() {
      document.querySelectorAll(".export-btn[data-table]").forEach((btn) => {
        btn.addEventListener("click", () => {
          const info = (window.__csvExports || {})[btn.dataset.table];
          if (!info) return;
          window.wdExportCsv(btn.dataset.filename || (btn.dataset.table + ".csv"), info.columns, info.rows);
        });
      });
    }

    // Section nav: same pattern as the Mutual Fund Analytics dashboard -
    // shows one cluster of panels at a time and remembers the choice.
    // Two of the three sections only make sense when their underlying data
    // is present (Tax Calculation needs the Tax Calculation workbook;
    // Harvesting needs a current-FY Capital Gains Statement) - their nav
    // entries are hidden rather than shown empty. Capital Gains is always
    // available, so it's the fallback default instead of "first button".
    const SECTION_STORAGE_KEY = "wd-tax-section";
    const SUBSECTION_DEFAULTS = { harvesting: "headroom" };
    const subsectionKey = (section) => `wd-tax-sub-${section}`;

    function applyDataAvailability() {
      const hasTaxCalc = !!(DATA.taxCalculations && DATA.taxCalculations.length);
      const hasHarvest = !!(DATA.harvest && DATA.harvest.available);
      document.querySelectorAll('[data-requires="taxCalculations"]').forEach((el) => {
        el.style.display = hasTaxCalc ? "" : "none";
      });
      document.querySelectorAll('[data-requires="harvest"]').forEach((el) => {
        el.style.display = hasHarvest ? "" : "none";
      });
    }

    function applyNavVisibility() {
      const activeSection = localStorage.getItem(SECTION_STORAGE_KEY) || "capitalGains";
      document.querySelectorAll("#panelGrid .panel[data-section]").forEach((panel) => {
        const section = panel.dataset.section;
        if (section !== activeSection) {
          panel.style.display = "none";
          return;
        }
        const sub = panel.dataset.subsection;
        if (!sub) {
          panel.style.display = "";
          return;
        }
        const activeSub = localStorage.getItem(subsectionKey(section)) || SUBSECTION_DEFAULTS[section];
        panel.style.display = sub === activeSub ? "" : "none";
      });
      document.querySelectorAll(".sub-nav[data-parent-section]").forEach((nav) => {
        const section = nav.dataset.parentSection;
        nav.style.display = section === activeSection ? "" : "none";
        const activeSub = localStorage.getItem(subsectionKey(section)) || SUBSECTION_DEFAULTS[section];
        nav.querySelectorAll("button").forEach((btn) => {
          btn.classList.toggle("active", btn.dataset.subsection === activeSub);
        });
      });
      document.querySelectorAll("#sectionNav button").forEach((btn) => {
        btn.classList.toggle("active", btn.dataset.section === activeSection);
      });
    }
    function setSection(name) {
      localStorage.setItem(SECTION_STORAGE_KEY, name);
      applyNavVisibility();
    }
    function setSubsection(section, sub) {
      localStorage.setItem(subsectionKey(section), sub);
      applyNavVisibility();
    }

    function syncSideNavOffset() {
      const anchor = document.querySelector(".sticky-summary") || document.querySelector(".toolbar");
      const nav = document.getElementById("sectionNav");
      if (!anchor || !nav || window.innerWidth <= 900) return;
      nav.style.top = `${anchor.getBoundingClientRect().height + 14}px`;
    }

    function initSectionNav() {
      applyDataAvailability();
      document.querySelectorAll("#sectionNav button").forEach((btn) => {
        btn.addEventListener("click", () => setSection(btn.dataset.section));
      });
      document.querySelectorAll(".sub-nav[data-parent-section] button").forEach((btn) => {
        const nav = btn.closest(".sub-nav");
        btn.addEventListener("click", () => setSubsection(nav.dataset.parentSection, btn.dataset.subsection));
      });
      const saved = localStorage.getItem(SECTION_STORAGE_KEY);
      const savedBtn = saved && document.querySelector(`#sectionNav button[data-section="${saved}"]`);
      const valid = savedBtn && savedBtn.style.display !== "none";
      setSection(valid ? saved : "capitalGains");
      syncSideNavOffset();
      window.addEventListener("resize", syncSideNavOffset);
    }

    init();
    wireExportButtons();
    initSectionNav();
  </script>
</body>
</html>
"""


BANK_TEMPLATE = r"""<!doctype html>
<html lang="en">
<head>
  <meta charset="utf-8">
  <meta name="viewport" content="width=device-width, initial-scale=1">
  <title>Spend Analytics</title>
  <style>
    :root {
      --bg: #f6f7f9;
      --panel: #ffffff;
      --ink: #172033;
      --muted: #64748b;
      --line: #d9dee8;
      --shadow: 0 8px 24px rgba(15, 23, 42, 0.08);
    }

    * { box-sizing: border-box; }
    body {
      margin: 0;
      background: var(--bg);
      color: var(--ink);
      font-family: Inter, Segoe UI, Roboto, Arial, sans-serif;
      line-height: 1.4;
    }

    header {
      position: relative;
      background:
        linear-gradient(90deg, rgba(18, 32, 51, 0.78), rgba(18, 32, 51, 0.34)),
        url("Rainbow Background.jpg") center / cover no-repeat;
      color: white;
      padding: 14px 28px;
      border-bottom: 4px solid #19a974;
    }

    header h1 {
      margin: 0 0 6px;
      font-size: 24px;
      letter-spacing: 0;
    }

    header p {
      margin: 0;
      color: #d5deea;
      font-size: 13px;
    }

    header .nav-links {
      position: absolute;
      top: 16px;
      right: 28px;
      display: flex;
      gap: 8px;
    }

    header .nav-links a {
      display: inline-block;
      color: white;
      font-size: 13px;
      font-weight: 700;
      text-decoration: none;
      border: 1px solid rgba(255, 255, 255, 0.55);
      border-radius: 6px;
      padding: 5px 9px;
      background: rgba(255, 255, 255, 0.14);
    }

    main {
      width: min(1480px, calc(100vw - 32px));
      margin: 18px auto 40px;
    }

    .view-switcher {
      display: flex;
      gap: 8px;
      margin-bottom: 16px;
    }

    .view-tab {
      font: inherit;
      font-size: 14px;
      font-weight: 700;
      color: var(--muted);
      background: var(--panel);
      border: 1px solid var(--line);
      border-radius: 10px;
      padding: 10px 18px;
      cursor: pointer;
      box-shadow: var(--shadow);
    }

    .view-tab.active {
      color: white;
      background: #246bfe;
      border-color: #246bfe;
    }

    .toolbar {
      position: sticky;
      top: 0;
      z-index: 20;
      display: grid;
      grid-template-columns: repeat(4, minmax(180px, 1fr));
      gap: 10px;
      padding: 10px 0;
      margin-bottom: 14px;
      background: var(--bg);
    }

    .kpis {
      display: grid;
      grid-template-columns: repeat(4, minmax(160px, 1fr));
      gap: 10px;
      margin-bottom: 14px;
    }

    .filter,
    .kpi,
    .panel {
      background: var(--panel);
      border: 1px solid var(--line);
      border-radius: 8px;
      box-shadow: var(--shadow);
    }

    .filter {
      padding: 8px 10px;
    }

    label {
      display: block;
      color: var(--muted);
      font-size: 11px;
      font-weight: 700;
      margin-bottom: 5px;
      text-transform: uppercase;
    }

    select,
    input {
      width: 100%;
      border: 1px solid var(--line);
      border-radius: 6px;
      padding: 7px 9px;
      color: var(--ink);
      background: white;
      font: inherit;
      font-size: 13px;
    }

    .kpi {
      padding: 11px 12px;
      min-height: 78px;
    }

    .kpi span {
      display: block;
      color: var(--muted);
      font-size: 11px;
      font-weight: 700;
      text-transform: uppercase;
    }

    .kpi strong {
      display: block;
      margin-top: 7px;
      font-size: clamp(17px, 1.5vw, 24px);
      line-height: 1.1;
      overflow-wrap: anywhere;
    }

    .grid {
      display: grid;
      grid-template-columns: repeat(12, 1fr);
      gap: 14px;
    }

    .panel {
      padding: 16px;
      min-height: 200px;
    }

    .span-4 { grid-column: span 4; }
    .span-6 { grid-column: span 6; }
    .span-8 { grid-column: span 8; }
    .span-12 { grid-column: span 12; }

    .panel h2 {
      margin: 0 0 12px;
      font-size: 17px;
    }

    svg {
      display: block;
      width: 100%;
      min-height: 260px;
    }

    .legend {
      display: flex;
      flex-wrap: wrap;
      gap: 6px 14px;
      margin-top: 10px;
      color: var(--muted);
      font-size: 12px;
    }

    .legend i {
      display: inline-block;
      width: 10px;
      height: 10px;
      border-radius: 2px;
      margin-right: 6px;
      vertical-align: -1px;
    }

    .footnote { color: var(--muted); font-size: 12px; margin: 0 0 12px; }

    .table-tools {
      display: grid;
      grid-template-columns: 1fr auto;
      gap: 10px;
      margin-bottom: 10px;
    }

    .table-wrap {
      overflow-y: auto;
      overflow-x: hidden;
      max-height: 480px;
    }

    table {
      width: 100%;
      table-layout: fixed;
      border-collapse: collapse;
      font-size: 13px;
    }

    th, td {
      padding: 9px 8px;
      border-bottom: 1px solid var(--line);
      text-align: right;
      white-space: normal;
      overflow-wrap: anywhere;
    }

    th:first-child, td:first-child,
    th:nth-child(2), td:nth-child(2) {
      text-align: left;
    }

    th {
      position: sticky;
      top: 0;
      cursor: pointer;
      background: #eef2f7;
      color: var(--muted);
      font-size: 11px;
      font-weight: 800;
      text-transform: uppercase;
      user-select: none;
    }

    tbody tr:hover {
      background: #f8fafc;
    }

    .credit { color: #16865f; }
    .debit { color: #b42318; }

    .empty { fill: #94a3b8; font-size: 14px; }

    #pivotTable {
      width: auto;
      table-layout: auto;
      min-width: 0;
    }

    #pivotTable th,
    #pivotTable td {
      min-width: 130px;
    }

    #pivotTable th:first-child,
    #pivotTable td:first-child {
      min-width: 210px;
    }

    #transactionTable th:nth-child(1), #transactionTable td:nth-child(1) { width: 9%; }
    #transactionTable th:nth-child(2), #transactionTable td:nth-child(2) { width: 46%; }
    #transactionTable th:nth-child(3), #transactionTable td:nth-child(3) { width: 15%; }
    #transactionTable th:nth-child(4), #transactionTable td:nth-child(4) { width: 9%; }
    #transactionTable th:nth-child(5), #transactionTable td:nth-child(5) { width: 13%; }
    #transactionTable th:nth-child(6), #transactionTable td:nth-child(6) { width: 8%; }

    #ccPivotTable {
      width: auto;
      table-layout: auto;
      min-width: 0;
    }

    #ccPivotTable th,
    #ccPivotTable td {
      min-width: 130px;
    }

    #ccPivotTable th:first-child,
    #ccPivotTable td:first-child {
      min-width: 210px;
    }

    #ccTransactionTable th:nth-child(1), #ccTransactionTable td:nth-child(1) { width: 9%; }
    #ccTransactionTable th:nth-child(2), #ccTransactionTable td:nth-child(2) { width: 46%; }
    #ccTransactionTable th:nth-child(3), #ccTransactionTable td:nth-child(3) { width: 15%; }
    #ccTransactionTable th:nth-child(4), #ccTransactionTable td:nth-child(4) { width: 10%; }
    #ccTransactionTable th:nth-child(5), #ccTransactionTable td:nth-child(5) { width: 12%; }
    #ccTransactionTable th:nth-child(6), #ccTransactionTable td:nth-child(6) { width: 8%; }

    @media (max-width: 1100px) {
      .toolbar { grid-template-columns: repeat(2, minmax(180px, 1fr)); }
      .kpis { grid-template-columns: repeat(2, minmax(160px, 1fr)); }
      .span-4, .span-6, .span-8 { grid-column: span 12; }
    }
  </style>
</head>
<body>
  <header>
    <h1>Spend Analytics</h1>
    <p id="sourceLabel"></p>
    <div class="nav-links">
      <a href="home_dashboard.html">Home</a>
      <a href="wealth_dashboard.html">Wealth</a>
      <a href="mfc_dashboard.html">Mutual Fund</a>
      <a href="ulip_dashboard.html">ULIP</a>
      <a href="insurance_dashboard.html">Insurance</a>
      <a href="tax_dashboard.html">Income Tax</a>
    </div>
  </header>

  <main>
    <section class="view-switcher" aria-label="Choose data source">
      <button type="button" class="view-tab active" id="tabBank" data-view="bankView">Bank Transactions</button>
      <button type="button" class="view-tab" id="tabCreditCard" data-view="creditCardView">Credit Card Spend</button>
      <button type="button" class="view-tab" id="tabCombined" data-view="combinedView">Combined Spend</button>
    </section>

    <div id="bankView">
    <section class="toolbar" aria-label="Bank statement filters">
      <div class="filter">
        <label for="fyFilter">Financial Year</label>
        <select id="fyFilter"></select>
      </div>
      <div class="filter">
        <label for="categoryFilter">Category</label>
        <select id="categoryFilter"></select>
      </div>
      <div class="filter">
        <label for="directionFilter">Direction</label>
        <select id="directionFilter">
          <option value="All">All</option>
          <option value="Debit">Debit</option>
          <option value="Credit">Credit</option>
        </select>
      </div>
    </section>

    <section class="kpis">
      <article class="kpi"><span>Total Credits</span><strong id="kpiCredits"></strong></article>
      <article class="kpi"><span>Total Debits</span><strong id="kpiDebits"></strong></article>
      <article class="kpi"><span>Net Cash Flow</span><strong id="kpiNet"></strong></article>
      <article class="kpi"><span>Transactions</span><strong id="kpiCount"></strong></article>
    </section>

    <div class="dashboard-body">
      <nav class="side-nav" id="bankSectionNav">
        <button type="button" data-section="overview">Overview</button>
        <button type="button" data-section="transactions">Transactions</button>
      </nav>
      <section class="grid" id="bankPanelGrid">
      <article class="panel span-6" data-section="overview">
        <h2>Debits by Category</h2>
        <svg id="debitChart" viewBox="0 0 520 300" role="img"></svg>
        <div class="legend" id="debitLegend"></div>
      </article>
      <article class="panel span-6" data-section="overview">
        <h2>Credits by Category</h2>
        <svg id="creditChart" viewBox="0 0 520 300" role="img"></svg>
        <div class="legend" id="creditLegend"></div>
      </article>
      <article class="panel span-12" data-section="overview">
        <h2>Category Summary</h2>
        <div class="table-wrap">
          <table id="pivotTable"></table>
        </div>
      </article>
      <article class="panel span-12 trend-panel" data-section="overview">
        <h2>Yearly Cash Flow</h2>
        <svg id="trendChart" viewBox="0 0 1400 380" role="img"></svg>
      </article>
      <article class="panel span-12 trend-panel" data-section="overview">
        <h2>Savings Rate Trend</h2>
        <p class="footnote">Monthly (Credits &minus; Debits) / Credits, within the current filter selection. The dashed line marks the average across the shown months.</p>
        <svg id="savingsRateChart" viewBox="0 0 1400 380" role="img"></svg>
      </article>
      <div class="sub-nav" data-parent-section="transactions">
        <button type="button" data-subsection="allTransactions">All Transactions</button>
        <button type="button" data-subsection="unclassified" data-requires="unclassified">Unclassified</button>
      </div>
      <article class="panel span-12" data-section="transactions" data-subsection="allTransactions">
        <h2>Transactions</h2>
        <div class="table-tools">
          <input id="searchTransactions" placeholder="Search remarks">
          <button type="button" class="export-btn" data-table="transactionTable" data-filename="bank_transactions.csv">Export CSV</button>
          <span id="rowCount" class="footnote"></span>
        </div>
        <div class="table-wrap">
          <table id="transactionTable"></table>
        </div>
      </article>
      <article class="panel span-12" id="unclassifiedPanel" data-section="transactions" data-subsection="unclassified">
        <h2>Unclassified Transactions</h2>
        <p class="footnote">These transactions did not match any known category pattern and are worth reviewing to refine the categorization rules.</p>
        <div class="table-wrap">
          <table id="unclassifiedTable"></table>
        </div>
      </article>
      </section>
    </div>

    <p class="footnote" id="sourceFootnote"></p>
    </div>

    <div id="creditCardView" style="display: none;">
    <p class="footnote" id="ccFootnote"></p>

    <section class="toolbar" aria-label="Credit card filters">
      <div class="filter">
        <label for="ccFyFilter">Financial Year</label>
        <select id="ccFyFilter"></select>
      </div>
      <div class="filter">
        <label for="ccCategoryFilter">Category</label>
        <select id="ccCategoryFilter"></select>
      </div>
      <div class="filter">
        <label for="ccCardFilter">Card</label>
        <select id="ccCardFilter"></select>
      </div>
    </section>

    <section class="kpis">
      <article class="kpi"><span>Total Purchases</span><strong id="ccKpiPurchases"></strong></article>
      <article class="kpi"><span>Total Refunds</span><strong id="ccKpiRefunds"></strong></article>
      <article class="kpi"><span>Net Spend</span><strong id="ccKpiNet"></strong></article>
      <article class="kpi"><span>Transactions</span><strong id="ccKpiCount"></strong></article>
    </section>

    <div class="dashboard-body">
      <nav class="side-nav" id="ccSectionNav">
        <button type="button" data-section="overview">Overview</button>
        <button type="button" data-section="transactions">Transactions</button>
      </nav>
      <section class="grid" id="ccPanelGrid">
      <article class="panel span-6" data-section="overview">
        <h2>Spend by Category</h2>
        <svg id="ccCategoryChart" viewBox="0 0 520 300" role="img"></svg>
        <div class="legend" id="ccCategoryLegend"></div>
      </article>
      <article class="panel span-6" data-section="overview">
        <h2>Spend by Card</h2>
        <svg id="ccCardChart" viewBox="0 0 520 300" role="img"></svg>
        <div class="legend" id="ccCardLegend"></div>
      </article>
      <article class="panel span-12" data-section="overview">
        <h2>Category Summary</h2>
        <div class="table-wrap">
          <table id="ccPivotTable"></table>
        </div>
      </article>
      <article class="panel span-12 trend-panel" data-section="overview">
        <h2>Monthly Spend Trend</h2>
        <svg id="ccMonthlyTrendChart" viewBox="0 0 1400 380" role="img"></svg>
      </article>
      <div class="sub-nav" data-parent-section="transactions">
        <button type="button" data-subsection="cardTransactions">Card Transactions</button>
        <button type="button" data-subsection="unclassified" data-requires="ccUnclassified">Unclassified</button>
      </div>
      <article class="panel span-12" data-section="transactions" data-subsection="cardTransactions">
        <h2>Card Transactions</h2>
        <div class="table-tools">
          <input id="ccSearchTransactions" placeholder="Search remarks">
          <button type="button" class="export-btn" data-table="ccTransactionTable" data-filename="credit_card_transactions.csv">Export CSV</button>
          <span id="ccRowCount" class="footnote"></span>
        </div>
        <div class="table-wrap">
          <table id="ccTransactionTable"></table>
        </div>
      </article>
      <article class="panel span-12" id="ccUnclassifiedPanel" data-section="transactions" data-subsection="unclassified">
        <h2>Unclassified Card Transactions</h2>
        <p class="footnote">These card transactions did not match any known merchant pattern and are worth reviewing to refine the categorization rules.</p>
        <div class="table-wrap">
          <table id="ccUnclassifiedTable"></table>
        </div>
      </article>
      </section>
    </div>
    </div>

    <div id="combinedView" style="display: none;">
    <p class="footnote">A reconciled combined view - not a simple sum of the Bank and Credit Card tabs above. Bank Debits exclude the "Credit Card" category (the bill payment to the card, which is the same money as the card's own itemized purchases below) and Credit Card Purchases exclude "Fees, Refunds & Rewards" (annual fee/interest/GST/etc., not discretionary spend) and refunds. Categories are shared across both sources, so the same real-world spend - Groceries, Dining, Utility, whatever - lands in one bucket regardless of which account paid for it.</p>

    <section class="toolbar" aria-label="Combined spend filters">
      <div class="filter">
        <label for="combinedFyFilter">Financial Year</label>
        <select id="combinedFyFilter"></select>
      </div>
      <div class="filter">
        <label for="combinedCategoryFilter">Category</label>
        <select id="combinedCategoryFilter"></select>
      </div>
    </section>

    <section class="kpis">
      <article class="kpi"><span>Total Combined Spend</span><strong id="combinedKpiTotal"></strong></article>
      <article class="kpi"><span>Average Monthly Spend</span><strong id="combinedKpiAverage"></strong></article>
      <article class="kpi"><span>From Bank Account</span><strong id="combinedKpiBank"></strong></article>
      <article class="kpi"><span>From Credit Card</span><strong id="combinedKpiCard"></strong></article>
    </section>

    <section class="grid">
      <article class="panel span-12 trend-panel">
        <h2>Combined Monthly Spend</h2>
        <p class="footnote"><span style="color:#246bfe;font-weight:700;">&#9632;</span> Bank &nbsp; <span style="color:#19a974;font-weight:700;">&#9632;</span> Credit Card &nbsp; · &nbsp; the dashed line marks the average combined total across the shown months.</p>
        <svg id="combinedMonthlyChart" viewBox="0 0 1400 380" role="img"></svg>
      </article>
      <article class="panel span-6">
        <h2>Combined Spend by Category</h2>
        <svg id="combinedCategoryChart" viewBox="0 0 520 300" role="img"></svg>
        <div class="legend" id="combinedCategoryLegend"></div>
      </article>
      <article class="panel span-6">
        <h2>Combined Category Summary</h2>
        <div class="table-wrap">
          <table id="combinedCategoryTable"></table>
        </div>
      </article>
    </section>
    </div>
  </main>

  <script>
    const DATA = __BANK_DATA__;
    const colours = DATA.colours;
    const state = {
      sort: { key: "date", direction: -1 },
      pivotSort: { key: "category", direction: 1 },
      ccPivotSort: { key: "category", direction: 1 },
    };

    const money = window.__wdMoney(new Intl.NumberFormat("en-IN", {
      style: "currency",
      currency: "INR",
      maximumFractionDigits: 0,
    }));
    const pct = new Intl.NumberFormat("en-IN", { style: "percent", maximumFractionDigits: 1 });

    const byId = (id) => document.getElementById(id);
    const labelOf = (value) => value === null || value === undefined || value === "" ? "Unspecified" : String(value);

    let bankSectionNav = null;
    let ccSectionNav = null;

    // Section nav: same pattern as the Mutual Fund Analytics dashboard -
    // shows one cluster of panels at a time and remembers the choice.
    // Spend Analytics already has a top-level Bank/Credit Card/Combined tab
    // switcher, so this is a second, nested layer used inside the Bank and
    // Credit Card tabs (each has enough panels to benefit from it);
    // Combined is short enough as-is and is left alone.
    function createSectionNav({ navId, gridId, scopeEl, storageKey, subsectionDefaults = {}, defaultSection }) {
      const nav = byId(navId);
      const grid = byId(gridId);
      if (!nav || !grid) return { init() {}, syncOffset() {} };
      const subsectionKey = (section) => `${storageKey}-sub-${section}`;

      function applyVisibility() {
        const activeSection = localStorage.getItem(storageKey) || defaultSection;
        grid.querySelectorAll(".panel[data-section]").forEach((panel) => {
          const section = panel.dataset.section;
          if (section !== activeSection) {
            panel.style.display = "none";
            return;
          }
          const sub = panel.dataset.subsection;
          if (!sub) {
            panel.style.display = "";
            return;
          }
          const activeSub = localStorage.getItem(subsectionKey(section)) || subsectionDefaults[section];
          panel.style.display = sub === activeSub ? "" : "none";
        });
        grid.querySelectorAll(".sub-nav[data-parent-section]").forEach((subnav) => {
          const section = subnav.dataset.parentSection;
          subnav.style.display = section === activeSection ? "" : "none";
          const activeSub = localStorage.getItem(subsectionKey(section)) || subsectionDefaults[section];
          subnav.querySelectorAll("button").forEach((btn) => {
            btn.classList.toggle("active", btn.dataset.subsection === activeSub);
          });
        });
        nav.querySelectorAll("button").forEach((btn) => {
          btn.classList.toggle("active", btn.dataset.section === activeSection);
        });
      }

      function setSection(name) {
        localStorage.setItem(storageKey, name);
        applyVisibility();
      }
      function setSubsection(section, sub) {
        localStorage.setItem(subsectionKey(section), sub);
        applyVisibility();
      }

      function applyDataAvailability(flags) {
        Object.entries(flags || {}).forEach(([key, available]) => {
          grid.querySelectorAll(`[data-requires="${key}"]`).forEach((el) => {
            el.style.display = available ? "" : "none";
          });
        });
      }

      // Keeps the side-nav pinned just below this tab's own sticky toolbar.
      // Only meaningful once the tab is visible - re-run from the
      // view-switcher's click handler when this tab is activated, since a
      // hidden element's height reads as 0.
      function syncOffset() {
        const anchor = scopeEl && scopeEl.querySelector(".toolbar");
        if (!anchor || window.innerWidth <= 900) return;
        nav.style.top = `${anchor.getBoundingClientRect().height + 14}px`;
      }

      function init(flags) {
        applyDataAvailability(flags);
        nav.querySelectorAll("button").forEach((btn) => {
          btn.addEventListener("click", () => setSection(btn.dataset.section));
        });
        grid.querySelectorAll(".sub-nav[data-parent-section] button").forEach((btn) => {
          const subnav = btn.closest(".sub-nav");
          btn.addEventListener("click", () => setSubsection(subnav.dataset.parentSection, btn.dataset.subsection));
        });
        const saved = localStorage.getItem(storageKey);
        const savedBtn = saved && nav.querySelector(`button[data-section="${saved}"]`);
        const valid = savedBtn && savedBtn.style.display !== "none";
        setSection(valid ? saved : defaultSection);
        syncOffset();
        window.addEventListener("resize", syncOffset);
      }

      return { init, syncOffset };
    }

    function init() {
      byId("sourceLabel").textContent = `Source: ${DATA.sourceFolder} · ${DATA.financialYear}`;
      byId("sourceFootnote").textContent = "Debit and credit transactions are read from each ICICI bank statement export in the Bank Statements folder, categorized by transaction remarks. Internal sweep-FD transfers (Rev Sweep, Closure Proceeds, Autosweep) are excluded from all figures.";
      syncFilters();

      ["fyFilter", "categoryFilter", "directionFilter"].forEach((id) => {
        byId(id).addEventListener("change", () => {
          syncFilters(id);
          render();
        });
      });
      byId("searchTransactions").addEventListener("input", render);

      renderUnclassified();
      render();
      bankSectionNav = createSectionNav({
        navId: "bankSectionNav",
        gridId: "bankPanelGrid",
        scopeEl: byId("bankView"),
        storageKey: "wd-bank-section",
        subsectionDefaults: { transactions: "allTransactions" },
        defaultSection: "overview",
      });
      bankSectionNav.init({ unclassified: (DATA.unclassified || []).length > 0 });

      initCreditCards();
      initCombined();
      initViewSwitcher();
    }

    function initViewSwitcher() {
      const tabs = [
        { button: byId("tabBank"), view: byId("bankView"), nav: () => bankSectionNav },
        { button: byId("tabCreditCard"), view: byId("creditCardView"), nav: () => ccSectionNav },
        { button: byId("tabCombined"), view: byId("combinedView"), nav: () => null },
      ];
      tabs.forEach(({ button, view, nav }) => {
        button.addEventListener("click", () => {
          tabs.forEach((tab) => {
            const active = tab.button === button;
            tab.button.classList.toggle("active", active);
            tab.view.style.display = active ? "" : "none";
          });
          // A hidden tab's toolbar reads 0 height, so the side-nav's sticky
          // offset (computed at page load while this tab was hidden) can be
          // wrong until we recompute it now that the tab is actually shown.
          const activeNav = nav();
          if (activeNav) activeNav.syncOffset();
        });
      });
    }

    function initCreditCards() {
      const cc = DATA.creditCards || { transactions: [], unclassified: [], cardNumbers: [], financialYear: "Unknown" };
      byId("ccFootnote").textContent = "Purchases and refunds are read from each ICICI credit card statement export in the Bank Statements folder, categorized by merchant. Bill payments received from the bank account (BBPS Payment received) are excluded to avoid double-counting the same money already shown as a 'Credit Card' payment in the Bank Transactions tab.";
      syncCcFilters();

      ["ccFyFilter", "ccCategoryFilter", "ccCardFilter"].forEach((id) => {
        byId(id).addEventListener("change", () => {
          syncCcFilters(id);
          renderCc();
        });
      });
      byId("ccSearchTransactions").addEventListener("input", renderCc);

      renderCcUnclassified();
      renderCc();
      ccSectionNav = createSectionNav({
        navId: "ccSectionNav",
        gridId: "ccPanelGrid",
        scopeEl: byId("creditCardView"),
        storageKey: "wd-bank-cc-section",
        subsectionDefaults: { transactions: "cardTransactions" },
        defaultSection: "overview",
      });
      ccSectionNav.init({ ccUnclassified: (cc.unclassified || []).length > 0 });
    }

    const CARD_DISPLAY_LABELS = { "4011": "ICICI Amazon 4011", "6011": "ICICI Coral 6011" };
    function cardDisplayLabel(cardNumber) {
      return CARD_DISPLAY_LABELS[cardNumber] || cardNumber;
    }

    function setCardFilterOptions(id, values, currentValue) {
      const select = byId(id);
      const unique = [...new Set(values.filter(Boolean))].sort((a, b) => a.localeCompare(b));
      select.innerHTML = `<option value="All">All</option>` + unique.map((value) => `<option value="${escapeHtml(value)}">${escapeHtml(cardDisplayLabel(value))}</option>`).join("");
      const available = [...select.options].some((option) => option.value === currentValue);
      select.value = available ? currentValue : "All";
    }

    function syncCcFilters(changedId = "") {
      const cc = DATA.creditCards || { transactions: [] };
      const selected = {
        ccFyFilter: byId("ccFyFilter").value || "All",
        ccCategoryFilter: byId("ccCategoryFilter").value || "All",
        ccCardFilter: byId("ccCardFilter").value || "All",
      };

      const rows = cc.transactions.filter((t) => {
        return (changedId === "ccFyFilter" || selected.ccFyFilter === "All" || t.financialYear === selected.ccFyFilter)
          && (changedId === "ccCategoryFilter" || selected.ccCategoryFilter === "All" || t.category === selected.ccCategoryFilter)
          && (changedId === "ccCardFilter" || selected.ccCardFilter === "All" || t.cardNumber === selected.ccCardFilter);
      });

      setFilterOptions("ccFyFilter", rows.map((t) => t.financialYear), selected.ccFyFilter);
      setFilterOptions("ccCategoryFilter", rows.map((t) => t.category), selected.ccCategoryFilter);
      setCardFilterOptions("ccCardFilter", rows.map((t) => t.cardNumber), selected.ccCardFilter);
    }

    function filteredCcTransactions() {
      const cc = DATA.creditCards || { transactions: [] };
      const fy = byId("ccFyFilter").value || "All";
      const category = byId("ccCategoryFilter").value || "All";
      const card = byId("ccCardFilter").value || "All";
      const search = (byId("ccSearchTransactions").value || "").toLowerCase();

      return cc.transactions.filter((t) => {
        return (fy === "All" || t.financialYear === fy)
          && (category === "All" || t.category === category)
          && (card === "All" || t.cardNumber === card)
          && (!search || t.remarks.toLowerCase().includes(search));
      });
    }

    function groupCcByCategory(rows) {
      const grouped = new Map();
      rows.forEach((row) => {
        grouped.set(row.category, (grouped.get(row.category) || 0) + row.amount);
      });
      return [...grouped.entries()]
        .map(([label, value]) => ({ label, value }))
        .filter((entry) => entry.value > 0)
        .sort((a, b) => b.value - a.value);
    }

    function groupCcByCard(rows) {
      const grouped = new Map();
      rows.forEach((row) => {
        const label = cardDisplayLabel(row.cardNumber);
        grouped.set(label, (grouped.get(label) || 0) + row.amount);
      });
      return [...grouped.entries()]
        .map(([label, value]) => ({ label, value }))
        .filter((entry) => entry.value > 0)
        .sort((a, b) => b.value - a.value);
    }

    function renderCc() {
      const rows = filteredCcTransactions();
      const totalPurchases = rows.filter((r) => !r.isRefund).reduce((total, r) => total + r.amount, 0);
      const totalRefunds = -rows.filter((r) => r.isRefund).reduce((total, r) => total + r.amount, 0);
      const netSpend = rows.reduce((total, r) => total + r.amount, 0);

      byId("ccKpiPurchases").textContent = money.format(totalPurchases);
      byId("ccKpiRefunds").textContent = money.format(totalRefunds);
      byId("ccKpiNet").textContent = money.format(netSpend);
      byId("ccKpiCount").textContent = rows.length.toLocaleString("en-IN");

      drawDonutChart("ccCategoryChart", "ccCategoryLegend", groupCcByCategory(rows));
      drawDonutChart("ccCardChart", "ccCardLegend", groupCcByCard(rows));
      renderCcPivotTable(rows);
      drawMonthlySpendTrend("ccMonthlyTrendChart", rows);
      renderCcTransactionTable(rows);
    }

    function renderCcPivotTable(rows) {
      const categories = [...new Set(rows.map((row) => row.category))];
      const netTotals = new Map();
      categories.forEach((category) => netTotals.set(category, 0));
      rows.forEach((row) => {
        netTotals.set(row.category, (netTotals.get(row.category) || 0) + row.amount);
      });

      const grandTotal = [...netTotals.values()].reduce((a, b) => a + b, 0);

      const sortKey = state.ccPivotSort.key;
      const sortDir = state.ccPivotSort.direction;
      const sorted = [...categories].sort((a, b) => {
        const av = sortKey === "category" ? a : netTotals.get(a);
        const bv = sortKey === "category" ? b : netTotals.get(b);
        if (av < bv) return -1 * sortDir;
        if (av > bv) return 1 * sortDir;
        return 0;
      });

      const columns = [
        { key: "category", label: "Category" },
        { key: "net", label: "Net Spend" },
      ];
      const headers = columns.map((col) => {
        const marker = state.ccPivotSort.key === col.key ? (state.ccPivotSort.direction === 1 ? " ▲" : " ▼") : "";
        return `<th data-key="${escapeHtml(col.key)}">${escapeHtml(col.label)}${marker}</th>`;
      }).join("");

      const bodyRows = sorted.map((category) => {
        return `<tr>
          <td>${escapeHtml(category)}</td>
          <td class="num debit">${money.format(netTotals.get(category))}</td>
        </tr>`;
      }).join("");

      const totalRow = `<tr>
        <td><strong>Total</strong></td>
        <td class="num debit"><strong>${money.format(grandTotal)}</strong></td>
      </tr>`;

      byId("ccPivotTable").innerHTML = `<thead><tr>${headers}</tr></thead><tbody>${bodyRows}${totalRow}</tbody>`;
      byId("ccPivotTable").querySelectorAll("th").forEach((header) => {
        header.addEventListener("click", () => {
          const key = header.dataset.key;
          const direction = state.ccPivotSort.key === key ? state.ccPivotSort.direction * -1 : 1;
          state.ccPivotSort = { key, direction };
          renderCc();
        });
      });
    }

    function renderCcTransactionTable(rows) {
      const cc = DATA.creditCards || { transactions: [] };
      byId("ccRowCount").textContent = `${rows.length} of ${cc.transactions.length} transactions`;
      const sorted = [...rows].sort((a, b) => (a.date < b.date ? 1 : a.date > b.date ? -1 : 0));

      const columns = [
        { key: "date", label: "Date" },
        { key: "remarks", label: "Remarks" },
        { key: "category", label: "Category" },
        { key: "cardNumber", label: "Card" },
        { key: "amount", label: "Amount" },
        { key: "financialYear", label: "FY" },
      ];

      const headers = columns.map((col) => `<th>${escapeHtml(col.label)}</th>`).join("");

      const body = sorted.map((row) => {
        const amountClass = row.isRefund ? "credit" : "debit";
        return `<tr>
          <td>${escapeHtml(row.date)}</td>
          <td>${escapeHtml(row.remarks)}</td>
          <td>${escapeHtml(row.category)}</td>
          <td>•${escapeHtml(row.cardNumber)}</td>
          <td class="num ${amountClass}">${money.format(row.amount)}</td>
          <td>${escapeHtml(row.financialYear)}</td>
        </tr>`;
      }).join("");

      byId("ccTransactionTable").innerHTML = `<thead><tr>${headers}</tr></thead><tbody>${body}</tbody>`;
      registerCsvExport("ccTransactionTable", columns, sorted.map((row) => ({ ...row, cardNumber: cardDisplayLabel(row.cardNumber) })));
    }

    function renderCcUnclassified() {
      const cc = DATA.creditCards || { unclassified: [] };
      const rows = cc.unclassified || [];
      if (!rows.length) return;
      const body = rows.map((row) => `<tr>
        <td>${escapeHtml(row.date)}</td>
        <td>${escapeHtml(row.remarks)}</td>
        <td>•${escapeHtml(row.cardNumber)}</td>
        <td class="num">${money.format(row.amount)}</td>
        <td>${escapeHtml(row.financialYear)}</td>
      </tr>`).join("");
      byId("ccUnclassifiedTable").innerHTML = `<thead><tr><th>Date</th><th>Remarks</th><th>Card</th><th>Amount</th><th>FY</th></tr></thead><tbody>${body}</tbody>`;
    }

    function populateFilter(id, values) {
      const select = byId(id);
      const unique = [...new Set(values.filter(Boolean))].sort((a, b) => a.localeCompare(b));
      select.innerHTML = `<option value="All">All</option>` + unique.map((value) => `<option>${escapeHtml(value)}</option>`).join("");
    }

    function setFilterOptions(id, values, currentValue) {
      populateFilter(id, values);
      const select = byId(id);
      const available = [...select.options].some((option) => option.value === currentValue);
      select.value = available ? currentValue : "All";
    }

    // Each filter's option list is narrowed to only the values that actually
    // co-occur with the other filters' current selections - e.g. picking a
    // Financial Year will shrink the Category and Direction dropdowns to
    // only what appears in that year, and vice versa. The filter that was
    // just changed keeps its own full option list (skipped via changedId).
    function syncFilters(changedId = "") {
      const selected = {
        fyFilter: byId("fyFilter").value || "All",
        categoryFilter: byId("categoryFilter").value || "All",
        directionFilter: byId("directionFilter").value || "All",
      };

      const rows = DATA.transactions.filter((t) => {
        return (changedId === "fyFilter" || selected.fyFilter === "All" || t.financialYear === selected.fyFilter)
          && (changedId === "categoryFilter" || selected.categoryFilter === "All" || t.category === selected.categoryFilter)
          && (changedId === "directionFilter" || selected.directionFilter === "All" || t.direction === selected.directionFilter);
      });

      setFilterOptions("fyFilter", rows.map((t) => t.financialYear), selected.fyFilter);
      setFilterOptions("categoryFilter", rows.map((t) => t.category), selected.categoryFilter);
      setFilterOptions("directionFilter", rows.map((t) => t.direction), selected.directionFilter);
    }

    function filteredTransactions() {
      const fy = byId("fyFilter").value || "All";
      const category = byId("categoryFilter").value || "All";
      const direction = byId("directionFilter").value || "All";
      const search = (byId("searchTransactions").value || "").toLowerCase();

      return DATA.transactions.filter((t) => {
        return (fy === "All" || t.financialYear === fy)
          && (category === "All" || t.category === category)
          && (direction === "All" || t.direction === direction)
          && (!search || t.remarks.toLowerCase().includes(search));
      });
    }

    function groupByCategory(rows, direction) {
      const grouped = new Map();
      rows.filter((row) => row.direction === direction).forEach((row) => {
        grouped.set(row.category, (grouped.get(row.category) || 0) + row.amount);
      });
      return [...grouped.entries()]
        .map(([label, value]) => ({ label, value }))
        .sort((a, b) => b.value - a.value);
    }

    function render() {
      const rows = filteredTransactions();
      const totalCredits = rows.filter((r) => r.direction === "Credit").reduce((total, r) => total + r.amount, 0);
      const totalDebits = rows.filter((r) => r.direction === "Debit").reduce((total, r) => total + r.amount, 0);

      byId("kpiCredits").textContent = money.format(totalCredits);
      byId("kpiDebits").textContent = money.format(totalDebits);
      byId("kpiNet").textContent = money.format(totalCredits - totalDebits);
      byId("kpiCount").textContent = rows.length.toLocaleString("en-IN");

      drawDonutChart("debitChart", "debitLegend", groupByCategory(rows, "Debit"));
      drawDonutChart("creditChart", "creditLegend", groupByCategory(rows, "Credit"));
      renderPivotTable(rows);
      drawYearlyTrend("trendChart", rows);
      drawSavingsRateTrend("savingsRateChart", rows);
      renderTransactionTable(rows);
    }

    function pctFormat(value) {
      return `${(value * 100).toLocaleString("en-IN", { maximumFractionDigits: 1, minimumFractionDigits: 1 })}%`;
    }

    function renderPivotTable(rows) {
      const categories = [...new Set(rows.map((row) => row.category))];
      const creditTotals = new Map();
      const debitTotals = new Map();
      categories.forEach((category) => {
        creditTotals.set(category, 0);
        debitTotals.set(category, 0);
      });
      rows.forEach((row) => {
        const bucket = row.direction === "Credit" ? creditTotals : debitTotals;
        bucket.set(row.category, (bucket.get(row.category) || 0) + row.amount);
      });

      const totalCredit = [...creditTotals.values()].reduce((a, b) => a + b, 0);
      const totalDebit = [...debitTotals.values()].reduce((a, b) => a + b, 0);

      const sortKey = state.pivotSort.key;
      const sortDir = state.pivotSort.direction;
      const sorted = [...categories].sort((a, b) => {
        const av = sortKey === "category" ? a : (sortKey === "credit" ? creditTotals.get(a) : debitTotals.get(a));
        const bv = sortKey === "category" ? b : (sortKey === "credit" ? creditTotals.get(b) : debitTotals.get(b));
        if (av < bv) return -1 * sortDir;
        if (av > bv) return 1 * sortDir;
        return 0;
      });

      const columns = [
        { key: "category", label: "Category" },
        { key: "credit", label: "Credit" },
        { key: "debit", label: "Debit" },
      ];
      const headers = columns.map((col) => {
        const marker = state.pivotSort.key === col.key ? (state.pivotSort.direction === 1 ? " ▲" : " ▼") : "";
        return `<th data-key="${escapeHtml(col.key)}">${escapeHtml(col.label)}${marker}</th>`;
      }).join("");

      const bodyRows = sorted.map((category) => {
        return `<tr>
          <td>${escapeHtml(category)}</td>
          <td class="num credit">${money.format(creditTotals.get(category))}</td>
          <td class="num debit">${money.format(debitTotals.get(category))}</td>
        </tr>`;
      }).join("");

      const totalRow = `<tr>
        <td><strong>Total</strong></td>
        <td class="num credit"><strong>${money.format(totalCredit)}</strong></td>
        <td class="num debit"><strong>${money.format(totalDebit)}</strong></td>
      </tr>`;

      byId("pivotTable").innerHTML = `<thead><tr>${headers}</tr></thead><tbody>${bodyRows}${totalRow}</tbody>`;
      byId("pivotTable").querySelectorAll("th").forEach((header) => {
        header.addEventListener("click", () => {
          const key = header.dataset.key;
          const direction = state.pivotSort.key === key ? state.pivotSort.direction * -1 : 1;
          state.pivotSort = { key, direction };
          render();
        });
      });
    }

    function yearKey(dateStr) {
      const value = String(dateStr || "");
      // Dates come through as DD/MM/YYYY (as printed in the source bank
      // statement) or, less commonly, ISO YYYY-MM-DD - handle both.
      const slashMatch = value.match(/^\d{2}\/\d{2}\/(\d{4})$/);
      if (slashMatch) return slashMatch[1];
      const isoMatch = value.match(/^(\d{4})-\d{2}-\d{2}$/);
      if (isoMatch) return isoMatch[1];
      return value.slice(0, 4);
    }

    function bankMonthKey(dateStr) {
      // Same dual-format handling as yearKey (bank statement dates aren't
      // always normalised to ISO), but returns a "YYYY-MM" key so rows can
      // be grouped by month rather than just by year.
      const value = String(dateStr || "");
      const slashMatch = value.match(/^(\d{2})\/(\d{2})\/(\d{4})$/);
      if (slashMatch) return `${slashMatch[3]}-${slashMatch[2]}`;
      const isoMatch = value.match(/^(\d{4})-(\d{2})-\d{2}$/);
      if (isoMatch) return `${isoMatch[1]}-${isoMatch[2]}`;
      return null;
    }

    function drawYearlyTrend(id, rows) {
      const svg = byId(id);
      const width = 1400;
      const height = 380;
      const pad = { left: 70, right: 40, top: 30, bottom: 60 };

      const years = [...new Set(rows.map((row) => yearKey(row.date)))].filter(Boolean).sort();
      if (!years.length) return drawEmpty(svg, "No transactions in range");

      const credits = years.map((year) => rows.filter((r) => yearKey(r.date) === year && r.direction === "Credit").reduce((total, r) => total + r.amount, 0));
      const debits = years.map((year) => rows.filter((r) => yearKey(r.date) === year && r.direction === "Debit").reduce((total, r) => total + r.amount, 0));

      const maxValue = Math.max(1, ...credits, ...debits);
      const plotWidth = width - pad.left - pad.right;
      const plotHeight = height - pad.top - pad.bottom;
      const groupWidth = plotWidth / years.length;
      const barWidth = Math.min(80, groupWidth / 3);

      const yScale = (value) => plotHeight - (value / maxValue) * plotHeight;

      const bars = years.map((year, index) => {
        const groupX = pad.left + index * groupWidth + groupWidth / 2;
        const creditHeight = plotHeight - yScale(credits[index]);
        const debitHeight = plotHeight - yScale(debits[index]);
        const creditX = groupX - barWidth - 4;
        const debitX = groupX + 4;
        const creditLabelY = pad.top + yScale(credits[index]) - 6;
        const debitLabelY = pad.top + yScale(debits[index]) - 6;
        return `
          <rect x="${creditX.toFixed(2)}" y="${(pad.top + yScale(credits[index])).toFixed(2)}" width="${barWidth}" height="${creditHeight.toFixed(2)}" fill="#19a974"><title>${escapeHtml(year)} Credits: ${lakhs(credits[index])}</title></rect>
          <rect x="${debitX.toFixed(2)}" y="${(pad.top + yScale(debits[index])).toFixed(2)}" width="${barWidth}" height="${debitHeight.toFixed(2)}" fill="#d14343"><title>${escapeHtml(year)} Debits: ${lakhs(debits[index])}</title></rect>
          <text x="${(creditX + barWidth / 2).toFixed(2)}" y="${creditLabelY.toFixed(2)}" text-anchor="middle" fill="#16865f" font-size="10" font-weight="700">${lakhs(credits[index])}</text>
          <text x="${(debitX + barWidth / 2).toFixed(2)}" y="${debitLabelY.toFixed(2)}" text-anchor="middle" fill="#b42318" font-size="10" font-weight="700">${lakhs(debits[index])}</text>
          <text x="${groupX.toFixed(2)}" y="${height - pad.bottom + 18}" text-anchor="middle" fill="#64748b" font-size="10">${escapeHtml(year)}</text>
        `;
      }).join("");

      svg.innerHTML = `
        <line x1="${pad.left}" x2="${width - pad.right}" y1="${pad.top + plotHeight}" y2="${pad.top + plotHeight}" stroke="#cbd5e1"/>
        ${bars}
        <rect x="${width - pad.right - 170}" y="4" width="12" height="12" fill="#19a974"/>
        <text x="${width - pad.right - 154}" y="14" font-size="11" fill="#334155">Credits</text>
        <rect x="${width - pad.right - 90}" y="4" width="12" height="12" fill="#d14343"/>
        <text x="${width - pad.right - 74}" y="14" font-size="11" fill="#334155">Debits</text>
      `;
    }

    function lakhs(value) {
      return `₹${(value / 100000).toLocaleString("en-IN", { maximumFractionDigits: 2, minimumFractionDigits: 2 })} L`;
    }

    const MONTH_LABELS = ["Jan", "Feb", "Mar", "Apr", "May", "Jun", "Jul", "Aug", "Sep", "Oct", "Nov", "Dec"];

    function monthKey(dateStr) {
      // Credit card transaction dates are stored as ISO YYYY-MM-DD.
      const value = String(dateStr || "");
      const isoMatch = value.match(/^(\d{4})-(\d{2})-\d{2}$/);
      if (isoMatch) return `${isoMatch[1]}-${isoMatch[2]}`;
      return null;
    }

    function monthLabel(key) {
      const [year, month] = key.split("-");
      return `${MONTH_LABELS[Number(month) - 1]} ${year.slice(2)}`;
    }

    function drawSavingsRateTrend(id, rows) {
      const svg = byId(id);
      const width = 1400;
      const height = 380;
      // Same headroom rule as the credit card monthly spend chart: enough
      // top padding that per-point labels never collide with the average
      // badge pinned in the corner.
      const pad = { left: 70, right: 40, top: 48, bottom: 60 };

      const months = [...new Set(rows.map((row) => bankMonthKey(row.date)))].filter(Boolean).sort();
      if (!months.length) return drawEmpty(svg, "No transactions in range");

      const rates = months.map((month) => {
        const monthRows = rows.filter((r) => bankMonthKey(r.date) === month);
        const credit = monthRows.filter((r) => r.direction === "Credit").reduce((total, r) => total + r.amount, 0);
        const debit = monthRows.filter((r) => r.direction === "Debit").reduce((total, r) => total + r.amount, 0);
        return credit ? (credit - debit) / credit : 0;
      });

      const average = rates.reduce((total, value) => total + value, 0) / rates.length;
      const maxValue = Math.max(0.01, average, ...rates);
      const minValue = Math.min(0, average, ...rates);
      const spanValue = maxValue - minValue || 1;
      const plotWidth = width - pad.left - pad.right;
      const plotHeight = height - pad.top - pad.bottom;
      const xScale = (index) => months.length > 1 ? pad.left + (index / (months.length - 1)) * plotWidth : pad.left + plotWidth / 2;
      const yScale = (value) => pad.top + plotHeight - ((value - minValue) / spanValue) * plotHeight;

      const coords = rates.map((value, index) => [xScale(index), yScale(value)]);
      const averageY = yScale(average).toFixed(2);

      const smoothPath = () => {
        if (coords.length < 2) return "";
        let d = `M ${coords[0][0].toFixed(2)} ${coords[0][1].toFixed(2)}`;
        for (let i = 0; i < coords.length - 1; i += 1) {
          const [x0, y0] = coords[i];
          const [x1, y1] = coords[i + 1];
          const mx = (x0 + x1) / 2;
          d += ` C ${mx.toFixed(2)} ${y0.toFixed(2)}, ${mx.toFixed(2)} ${y1.toFixed(2)}, ${x1.toFixed(2)} ${y1.toFixed(2)}`;
        }
        return d;
      };

      const zeroY = yScale(0).toFixed(2);
      const areaPath = coords.length > 1
        ? `${smoothPath()} L ${coords[coords.length - 1][0].toFixed(2)} ${zeroY} L ${coords[0][0].toFixed(2)} ${zeroY} Z`
        : "";

      const points = months.map((month, index) => {
        const [cx, cy] = coords[index];
        const labelY = rates[index] >= 0 ? cy - 12 : cy + 20;
        return `
          <circle cx="${cx.toFixed(2)}" cy="${cy.toFixed(2)}" r="4" fill="white" stroke="#246bfe" stroke-width="2.5"><title>${escapeHtml(monthLabel(month))}: ${pctFormat(rates[index])}</title></circle>
          <text x="${cx.toFixed(2)}" y="${labelY.toFixed(2)}" text-anchor="middle" fill="#172033" font-size="10" font-weight="700">${pctFormat(rates[index])}</text>
          <text x="${cx.toFixed(2)}" y="${height - pad.bottom + 18}" text-anchor="middle" fill="#64748b" font-size="10">${escapeHtml(monthLabel(month))}</text>
        `;
      }).join("");

      const avgBadgeWidth = 118;
      const avgBadgeX = width - pad.right - avgBadgeWidth;
      const avgBadgeY = 12;

      svg.innerHTML = `
        <line x1="${pad.left}" x2="${width - pad.right}" y1="${zeroY}" y2="${zeroY}" stroke="#cbd5e1"/>
        ${areaPath ? `<path d="${areaPath}" fill="#246bfe" fill-opacity="0.08" stroke="none"/>` : ""}
        <line x1="${pad.left}" x2="${width - pad.right}" y1="${averageY}" y2="${averageY}" stroke="#d97706" stroke-width="1.75" stroke-dasharray="6,4"><title>Average savings rate: ${pctFormat(average)}</title></line>
        ${coords.length > 1 ? `<path d="${smoothPath()}" fill="none" stroke="#246bfe" stroke-width="2.5" stroke-linecap="round" stroke-linejoin="round"/>` : ""}
        ${points}
        <rect x="${avgBadgeX}" y="${avgBadgeY}" width="${avgBadgeWidth}" height="22" rx="11" fill="#ffffff" stroke="#d97706" stroke-width="1.25"/>
        <text x="${avgBadgeX + avgBadgeWidth / 2}" y="${avgBadgeY + 15}" text-anchor="middle" fill="#b45309" font-size="11" font-weight="700">Avg ${pctFormat(average)}</text>
      `;
    }

    function drawMonthlySpendTrend(id, rows) {
      const svg = byId(id);
      const width = 1400;
      const height = 380;
      // top padding leaves enough headroom that even the highest point's
      // value label (drawn 12px above its point) never reaches the average
      // badge pinned in the top-right corner (see below).
      const pad = { left: 70, right: 40, top: 48, bottom: 60 };

      const months = [...new Set(rows.map((row) => monthKey(row.date)))].filter(Boolean).sort();
      if (!months.length) return drawEmpty(svg, "No card transactions in range");

      const spend = months.map((month) => rows.filter((r) => monthKey(r.date) === month).reduce((total, r) => total + r.amount, 0));

      const average = spend.reduce((total, value) => total + value, 0) / spend.length;
      const maxValue = Math.max(1, average, ...spend);
      const minValue = Math.min(0, average, ...spend);
      const spanValue = maxValue - minValue || 1;
      const plotWidth = width - pad.left - pad.right;
      const plotHeight = height - pad.top - pad.bottom;
      const xScale = (index) => months.length > 1 ? pad.left + (index / (months.length - 1)) * plotWidth : pad.left + plotWidth / 2;
      const yScale = (value) => pad.top + plotHeight - ((value - minValue) / spanValue) * plotHeight;

      const coords = spend.map((value, index) => [xScale(index), yScale(value)]);
      const averageY = yScale(average).toFixed(2);

      const smoothPath = () => {
        if (coords.length < 2) return "";
        let d = `M ${coords[0][0].toFixed(2)} ${coords[0][1].toFixed(2)}`;
        for (let i = 0; i < coords.length - 1; i += 1) {
          const [x0, y0] = coords[i];
          const [x1, y1] = coords[i + 1];
          const mx = (x0 + x1) / 2;
          d += ` C ${mx.toFixed(2)} ${y0.toFixed(2)}, ${mx.toFixed(2)} ${y1.toFixed(2)}, ${x1.toFixed(2)} ${y1.toFixed(2)}`;
        }
        return d;
      };

      const zeroY = yScale(0).toFixed(2);
      const areaPath = coords.length > 1
        ? `${smoothPath()} L ${coords[coords.length - 1][0].toFixed(2)} ${zeroY} L ${coords[0][0].toFixed(2)} ${zeroY} Z`
        : "";

      const points = months.map((month, index) => {
        const [cx, cy] = coords[index];
        const labelY = spend[index] >= 0 ? cy - 12 : cy + 20;
        return `
          <circle cx="${cx.toFixed(2)}" cy="${cy.toFixed(2)}" r="4" fill="white" stroke="#246bfe" stroke-width="2.5"><title>${escapeHtml(monthLabel(month))}: ${money.format(spend[index])}</title></circle>
          <text x="${cx.toFixed(2)}" y="${labelY.toFixed(2)}" text-anchor="middle" fill="#172033" font-size="10" font-weight="700">${lakhs(spend[index])}</text>
          <text x="${cx.toFixed(2)}" y="${height - pad.bottom + 18}" text-anchor="middle" fill="#64748b" font-size="10">${escapeHtml(monthLabel(month))}</text>
        `;
      }).join("");

      // The average label is pinned in the top-right corner (with its own
      // background pill) rather than sitting on the average line itself,
      // so it never collides with a per-point value label that happens to
      // land near the same height.
      const avgBadgeWidth = 118;
      const avgBadgeX = width - pad.right - avgBadgeWidth;
      const avgBadgeY = 12;

      svg.innerHTML = `
        <line x1="${pad.left}" x2="${width - pad.right}" y1="${zeroY}" y2="${zeroY}" stroke="#cbd5e1"/>
        ${areaPath ? `<path d="${areaPath}" fill="#246bfe" fill-opacity="0.08" stroke="none"/>` : ""}
        <line x1="${pad.left}" x2="${width - pad.right}" y1="${averageY}" y2="${averageY}" stroke="#d97706" stroke-width="1.75" stroke-dasharray="6,4"><title>Average monthly spend: ${money.format(average)}</title></line>
        ${coords.length > 1 ? `<path d="${smoothPath()}" fill="none" stroke="#246bfe" stroke-width="2.5" stroke-linecap="round" stroke-linejoin="round"/>` : ""}
        ${points}
        <rect x="${avgBadgeX}" y="${avgBadgeY}" width="${avgBadgeWidth}" height="22" rx="11" fill="#ffffff" stroke="#d97706" stroke-width="1.25"/>
        <text x="${avgBadgeX + avgBadgeWidth / 2}" y="${avgBadgeY + 15}" text-anchor="middle" fill="#b45309" font-size="11" font-weight="700">Avg ${lakhs(average)}</text>
      `;
    }

    // Combined view is filtered client-side (Financial Year / Category),
    // mirroring the existing Bank/Credit Card tab filter pattern, rather
    // than reading the pre-aggregated DATA.combinedSpend from Python -
    // that payload is still computed and sent (harmless, and useful if a
    // future feature needs an unfiltered total quickly), but the actual
    // rendering here always recomputes from the same row-level bank/card
    // transactions the other two tabs already have, filtered first, then
    // reduced to monthly + category totals. Same exclusion rules as
    // build_combined_spend_history in app.py: bank Debits excluding the
    // "Credit Card" category, card Purchases excluding "Fees, Refunds &
    // Rewards" and refunds.
    function combinedEligibleRows() {
      const bankRows = (DATA.transactions || [])
        .filter((t) => t.direction === "Debit" && t.category !== "Credit Card")
        .map((t) => ({
          month: String(t.date || "").slice(0, 7),
          amount: t.amount,
          category: t.category || "Other/Unclassified",
          financialYear: t.financialYear,
          source: "bank",
        }));
      const cc = DATA.creditCards || { transactions: [] };
      const cardRows = (cc.transactions || [])
        .filter((t) => !t.isRefund && t.category !== "Fees, Refunds & Rewards")
        .map((t) => ({
          month: String(t.date || "").slice(0, 7),
          amount: t.amount,
          category: t.category || "Other/Unclassified",
          financialYear: t.financialYear,
          source: "card",
        }));
      return [...bankRows, ...cardRows].filter((row) => row.month.length === 7);
    }

    function syncCombinedFilters(changedId = "") {
      const all = combinedEligibleRows();
      const selected = {
        combinedFyFilter: byId("combinedFyFilter").value || "All",
        combinedCategoryFilter: byId("combinedCategoryFilter").value || "All",
      };
      const rows = all.filter((row) => {
        return (changedId === "combinedFyFilter" || selected.combinedFyFilter === "All" || row.financialYear === selected.combinedFyFilter)
          && (changedId === "combinedCategoryFilter" || selected.combinedCategoryFilter === "All" || row.category === selected.combinedCategoryFilter);
      });
      setFilterOptions("combinedFyFilter", rows.map((row) => row.financialYear), selected.combinedFyFilter);
      setFilterOptions("combinedCategoryFilter", rows.map((row) => row.category), selected.combinedCategoryFilter);
    }

    function filteredCombinedRows() {
      const fy = byId("combinedFyFilter").value || "All";
      const category = byId("combinedCategoryFilter").value || "All";
      return combinedEligibleRows().filter((row) => {
        return (fy === "All" || row.financialYear === fy)
          && (category === "All" || row.category === category);
      });
    }

    function initCombined() {
      syncCombinedFilters();
      ["combinedFyFilter", "combinedCategoryFilter"].forEach((id) => {
        byId(id).addEventListener("change", () => {
          syncCombinedFilters(id);
          renderCombined();
        });
      });
      renderCombined();
    }

    function renderCombined() {
      const rows = filteredCombinedRows();

      const monthlyMap = new Map();
      const categoryMap = new Map();
      rows.forEach((row) => {
        const bucket = monthlyMap.get(row.month) || { month: row.month, bank: 0, card: 0 };
        bucket[row.source] += row.amount;
        monthlyMap.set(row.month, bucket);
        categoryMap.set(row.category, (categoryMap.get(row.category) || 0) + row.amount);
      });

      const months = [...monthlyMap.values()]
        .map((row) => ({ ...row, total: row.bank + row.card }))
        .sort((a, b) => a.month.localeCompare(b.month));
      const categories = [...categoryMap.entries()]
        .map(([category, amount]) => ({ category, amount }))
        .sort((a, b) => b.amount - a.amount);

      const totalCombined = months.reduce((total, row) => total + row.total, 0);
      const averageMonthly = months.length ? totalCombined / months.length : 0;
      const totalBank = months.reduce((total, row) => total + row.bank, 0);
      const totalCard = months.reduce((total, row) => total + row.card, 0);

      byId("combinedKpiTotal").textContent = money.format(totalCombined);
      byId("combinedKpiAverage").textContent = money.format(averageMonthly);
      byId("combinedKpiBank").textContent = money.format(totalBank);
      byId("combinedKpiCard").textContent = money.format(totalCard);

      drawCombinedMonthlyChart("combinedMonthlyChart", months);
      drawDonutChart(
        "combinedCategoryChart",
        "combinedCategoryLegend",
        categories.map((row) => ({ label: row.category, value: row.amount })),
      );
      renderCombinedCategoryTable(categories, totalCombined);
    }

    function renderCombinedCategoryTable(categories, total) {
      const table = byId("combinedCategoryTable");
      if (!categories.length) {
        table.innerHTML = "<tr><td>No combined spend data yet</td></tr>";
        return;
      }
      const rows = categories.map((row) => `
        <tr>
          <td>${escapeHtml(row.category)}</td>
          <td class="num">${money.format(row.amount)}</td>
          <td class="num">${total ? pct.format(row.amount / total) : "—"}</td>
        </tr>
      `).join("");
      table.innerHTML = `
        <thead><tr><th>Category</th><th class="num">Amount</th><th class="num">Share</th></tr></thead>
        <tbody>${rows}</tbody>
      `;
    }

    function drawCombinedMonthlyChart(id, months) {
      const svg = byId(id);
      const width = 1400;
      const height = 380;
      const pad = { left: 70, right: 40, top: 48, bottom: 60 };

      if (!months.length) {
        return drawEmpty(svg, "No combined spend data yet - needs both a Bank Statements export and a Credit Card Statements export covering the same months.");
      }

      const totals = months.map((row) => row.bank + row.card);
      const average = totals.reduce((total, value) => total + value, 0) / totals.length;
      const maxValue = Math.max(1, average, ...totals);
      const plotWidth = width - pad.left - pad.right;
      const plotHeight = height - pad.top - pad.bottom;
      const slotWidth = plotWidth / months.length;
      const barWidth = Math.min(46, slotWidth * 0.55);
      const yScale = (value) => pad.top + plotHeight - (value / maxValue) * plotHeight;
      const zeroY = yScale(0).toFixed(2);
      const averageY = yScale(average).toFixed(2);

      const bars = months.map((row, index) => {
        const cx = pad.left + slotWidth * index + slotWidth / 2;
        const x = cx - barWidth / 2;
        const bankTopY = yScale(row.bank);
        const totalTopY = yScale(row.bank + row.card);
        const bankHeight = Math.max(Number(zeroY) - bankTopY, 0);
        const cardHeight = Math.max(bankTopY - totalTopY, 0);
        const total = row.bank + row.card;
        return `
          <rect x="${x.toFixed(2)}" y="${bankTopY.toFixed(2)}" width="${barWidth.toFixed(2)}" height="${bankHeight.toFixed(2)}" fill="#246bfe"><title>${escapeHtml(monthLabel(row.month))} - Bank: ${money.format(row.bank)}</title></rect>
          <rect x="${x.toFixed(2)}" y="${totalTopY.toFixed(2)}" width="${barWidth.toFixed(2)}" height="${cardHeight.toFixed(2)}" fill="#19a974"><title>${escapeHtml(monthLabel(row.month))} - Card: ${money.format(row.card)}</title></rect>
          <text x="${cx.toFixed(2)}" y="${(totalTopY - 10).toFixed(2)}" text-anchor="middle" fill="#172033" font-size="10" font-weight="700">${lakhs(total)}</text>
          <text x="${cx.toFixed(2)}" y="${height - pad.bottom + 18}" text-anchor="middle" fill="#64748b" font-size="10">${escapeHtml(monthLabel(row.month))}</text>
        `;
      }).join("");

      const avgBadgeWidth = 118;
      const avgBadgeX = width - pad.right - avgBadgeWidth;
      const avgBadgeY = 12;

      svg.innerHTML = `
        <line x1="${pad.left}" x2="${width - pad.right}" y1="${zeroY}" y2="${zeroY}" stroke="#cbd5e1"/>
        <line x1="${pad.left}" x2="${width - pad.right}" y1="${averageY}" y2="${averageY}" stroke="#d97706" stroke-width="1.75" stroke-dasharray="6,4"><title>Average combined monthly spend: ${money.format(average)}</title></line>
        ${bars}
        <rect x="${avgBadgeX}" y="${avgBadgeY}" width="${avgBadgeWidth}" height="22" rx="11" fill="#ffffff" stroke="#d97706" stroke-width="1.25"/>
        <text x="${avgBadgeX + avgBadgeWidth / 2}" y="${avgBadgeY + 15}" text-anchor="middle" fill="#b45309" font-size="11" font-weight="700">Avg ${lakhs(average)}</text>
      `;
    }

    function renderTransactionTable(rows) {
      byId("rowCount").textContent = `${rows.length} of ${DATA.transactions.length} transactions`;
      const sorted = [...rows].sort((a, b) => {
        const key = state.sort.key;
        const dir = state.sort.direction;
        const av = key === "amount" ? a.amount : a[key];
        const bv = key === "amount" ? b.amount : b[key];
        if (av < bv) return -1 * dir;
        if (av > bv) return 1 * dir;
        return 0;
      });

      const columns = [
        { key: "date", label: "Date" },
        { key: "remarks", label: "Remarks" },
        { key: "category", label: "Category" },
        { key: "direction", label: "Direction" },
        { key: "amount", label: "Amount" },
        { key: "financialYear", label: "FY" },
      ];

      const headers = columns.map((col) => {
        const marker = state.sort.key === col.key ? (state.sort.direction === 1 ? " ▲" : " ▼") : "";
        return `<th data-key="${escapeHtml(col.key)}">${escapeHtml(col.label)}${marker}</th>`;
      }).join("");

      const body = sorted.map((row) => {
        const amountClass = row.direction === "Credit" ? "credit" : "debit";
        return `<tr>
          <td>${escapeHtml(row.date)}</td>
          <td>${escapeHtml(row.remarks)}</td>
          <td>${escapeHtml(row.category)}</td>
          <td>${escapeHtml(row.direction)}</td>
          <td class="num ${amountClass}">${money.format(row.amount)}</td>
          <td>${escapeHtml(row.financialYear)}</td>
        </tr>`;
      }).join("");

      byId("transactionTable").innerHTML = `<thead><tr>${headers}</tr></thead><tbody>${body}</tbody>`;
      byId("transactionTable").querySelectorAll("th").forEach((header) => {
        header.addEventListener("click", () => {
          const key = header.dataset.key;
          const direction = state.sort.key === key ? state.sort.direction * -1 : -1;
          state.sort = { key, direction };
          render();
        });
      });
      registerCsvExport("transactionTable", columns, sorted);
    }

    function renderUnclassified() {
      const rows = DATA.unclassified || [];
      if (!rows.length) return;
      const body = rows.map((row) => `<tr>
        <td>${escapeHtml(row.date)}</td>
        <td>${escapeHtml(row.remarks)}</td>
        <td>${escapeHtml(row.direction)}</td>
        <td class="num">${money.format(row.amount)}</td>
        <td>${escapeHtml(row.financialYear)}</td>
      </tr>`).join("");
      byId("unclassifiedTable").innerHTML = `<thead><tr><th>Date</th><th>Remarks</th><th>Direction</th><th>Amount</th><th>FY</th></tr></thead><tbody>${body}</tbody>`;
    }

    function drawEmpty(svg, text) {
      svg.innerHTML = `<text class="empty" x="50%" y="50%" dominant-baseline="middle" text-anchor="middle">${escapeHtml(text)}</text>`;
    }

    function drawDonutChart(chartId, legendId, rows) {
      const svg = byId(chartId);
      const legend = byId(legendId);
      const total = rows.reduce((acc, row) => acc + row.value, 0);
      if (!total) {
        legend.innerHTML = "";
        return drawEmpty(svg, "No data available");
      }

      let angle = -90;
      const cx = 260;
      const cy = 145;
      const outer = 105;
      const inner = 58;
      const slices = rows.map((row, index) => {
        const portion = row.value / total;
        const start = angle;
        const end = angle + portion * 360;
        const middle = start + (end - start) / 2;
        const labelPoint = polar(cx, cy, (outer + inner) / 2, middle);
        const percentLabel = pct.format(portion);
        angle = end;
        return `<path d="${donutPath(cx, cy, outer, inner, start, end)}" fill="${colours[index % colours.length]}"><title>${escapeHtml(row.label)}: ${money.format(row.value)} | ${percentLabel}</title></path><text x="${labelPoint.x}" y="${labelPoint.y}" text-anchor="middle" dominant-baseline="middle" fill="white" font-size="10" font-weight="700">${percentLabel}</text>`;
      });

      svg.innerHTML = `
        ${slices.join("")}
        <circle cx="${cx}" cy="${cy}" r="${inner - 2}" fill="white"/>
        <text x="${cx}" y="${cy - 4}" text-anchor="middle" font-size="13" fill="#64748b">Total</text>
        <text x="${cx}" y="${cy + 18}" text-anchor="middle" font-size="18" font-weight="700" fill="#172033">${compactMoney(total)}</text>
      `;
      legend.innerHTML = rows.map((row, index) => `<span><i style="background:${colours[index % colours.length]}"></i>${escapeHtml(row.label)}</span>`).join("");
    }

    function donutPath(cx, cy, outer, inner, startAngle, endAngle) {
      const startOuter = polar(cx, cy, outer, endAngle);
      const endOuter = polar(cx, cy, outer, startAngle);
      const startInner = polar(cx, cy, inner, startAngle);
      const endInner = polar(cx, cy, inner, endAngle);
      const largeArc = endAngle - startAngle <= 180 ? "0" : "1";
      return ["M", startOuter.x, startOuter.y, "A", outer, outer, 0, largeArc, 0, endOuter.x, endOuter.y, "L", startInner.x, startInner.y, "A", inner, inner, 0, largeArc, 1, endInner.x, endInner.y, "Z"].join(" ");
    }

    function polar(cx, cy, radius, angle) {
      const radians = (angle - 90) * Math.PI / 180;
      return { x: (cx + radius * Math.cos(radians)).toFixed(2), y: (cy + radius * Math.sin(radians)).toFixed(2) };
    }

    function compactMoney(value) {
      const abs = Math.abs(value);
      if (abs >= 10000000) return `INR ${(value / 10000000).toFixed(1)}Cr`;
      if (abs >= 100000) return `INR ${(value / 100000).toFixed(1)}L`;
      if (abs >= 1000) return `INR ${(value / 1000).toFixed(1)}K`;
      return money.format(value);
    }

    function escapeHtml(value) {
      return String(value ?? "")
        .replaceAll("&", "&amp;")
        .replaceAll("<", "&lt;")
        .replaceAll(">", "&gt;")
        .replaceAll('"', "&quot;")
        .replaceAll("'", "&#039;");
    }

    function registerCsvExport(tableId, columns, rows) {
      window.__csvExports = window.__csvExports || {};
      window.__csvExports[tableId] = { columns, rows };
    }
    function wireExportButtons() {
      document.querySelectorAll(".export-btn[data-table]").forEach((btn) => {
        btn.addEventListener("click", () => {
          const info = (window.__csvExports || {})[btn.dataset.table];
          if (!info) return;
          window.wdExportCsv(btn.dataset.filename || (btn.dataset.table + ".csv"), info.columns, info.rows);
        });
      });
    }

    init();
    wireExportButtons();
  </script>
</body>
</html>
"""


# A CAS export is normally dropped in every few months; flag one that's
# gone well past that so stale scheme data doesn't quietly linger.
CAS_STALE_DAYS = 200

# Mirrors the FUND_5Y_CAGR constant inside MFC_TEMPLATE's <script> block
# (search for "const FUND_5Y_CAGR" below). That JS copy is the one that
# actually drives the "5-Year Market Return Comparison" table; this Python
# copy exists only so build_validation_report() can tell a fund that's
# genuinely missing benchmark data apart from one that's just missing a
# *live* (NAV-history-computed) CAGR but already has a manually curated
# figure here. If you add/update an entry in one, update the other -
# there's no shared source, so they can drift silently otherwise.
FUND_5Y_CAGR_MANUAL = {
    "Aditya Birla Sun Life Flexi Cap Fund - Growth-Direct Plan": 0.1329,
    "Aditya Birla Sun Life Large Cap Fund -Growth-Direct Plan": 0.1103,
    "Aditya Birla Sun Life Low Duration Fund - Growth-Direct Plan": 0.0678,
    "Axis Large Cap Fund - Direct Growth": 0.083,
    "Axis Mid Cap Fund - Direct Growth": 0.155,
    "Axis Short Duration Fund - Direct Growth": 0.069,
    "Axis Small Cap Fund Direct Growth": 0.177,
    "DSP Small Cap Fund - Direct Plan - Growth": 0.192,
    "HDFC Silver ETF Fund of Fund Direct Growth": 0.46,
    "HSBC Liquid Fund - Direct Growth": 0.0625,
    "HSBC Midcap Fund - Direct Growth": 0.2,
    "HSBC Small Cap Fund - Direct Growth": 0.195,
    "ICICI Prudential Dividend Yield Equity Fund Direct Plan Growth": 0.202,
    "ICICI Prudential Large & Mid Cap Fund - Direct Plan - Growth": 0.185,
    "ICICI Prudential Large Cap Fund - Direct Plan - Growth": 0.141,
    "ICICI Prudential Liquid Fund - Direct Plan - Growth": 0.062,
    "ICICI Prudential Short Term Fund - Direct Plan - Growth Option": 0.0734,
    "Kotak Flexicap Fund - Direct Growth": 0.13,
    "Kotak Large Cap Fund - Direct Plan - Growth": 0.1203,
    "Kotak Liquid Fund Direct Plan Growth": 0.0622,
    "Kotak Low Duration Fund Direct Growth": 0.066,
    "Kotak Midcap Fund- Direct Plan - Growth": 0.186,
    "Kotak Small Cap Fund - Direct Plan - Growth": 0.15,
    "Motilal Oswal Flexi Cap Fund - Direct Plan Growth": 0.1302,
    "Motilal Oswal Focused Fund - Direct Plan Growth": 0.095,
    "Motilal Oswal Liquid fund - Direct Plan Growth": 0.0585,
    "Motilal Oswal Midcap Fund - Direct Plan Growth": 0.23,
    "SBI Large Cap Fund - Direct Plan - Growth": 0.1215,
    "SBI Low Duration Fund Direct Growth": 0.0645,
    "SBI Midcap Fund - Direct Plan - Growth": 0.1578,
    "SBI Small Cap Fund Direct Growth": 0.154,
    "Tata Digital India Fund Direct Plan Growth": 0.085,
}


def build_validation_report(mfc_payload, bank_payload):
    """Collects non-fatal data-quality warnings surfaced once per build run:
    CAS files that haven't been refreshed in a while, funds with no live
    5-year CAGR/benchmark comparison available, demat ISINs with no NSE
    symbol mapping (so update_demat_prices.py silently skips them), and
    transactions that fell through every classifier rule into an "Other" /
    "Other/Unclassified" bucket. None of these stop the build - they exist
    so incomplete or stale source data gets noticed rather than silently
    producing a slightly-wrong dashboard."""
    issues = []
    now = datetime.datetime.now()

    def add(kind, detail):
        issues.append({"type": kind, "detail": detail})

    # 1) CAS files older than CAS_STALE_DAYS.
    cas_files = sorted(CAS_DIR.glob("*.xlsx")) if CAS_DIR.exists() else []
    for file_path in cas_files:
        if file_path.name.startswith("~$"):
            continue
        age_days = (now - datetime.datetime.fromtimestamp(file_path.stat().st_mtime)).days
        if age_days > CAS_STALE_DAYS:
            add(
                "Stale CAS File",
                f"{file_path.name} is {age_days} days old - consider dropping in a fresh CAS export.",
            )

    # 2) Currently-held funds with no 5-year CAGR/benchmark comparison at
    # all - neither a live one (computed from NAV history) nor a manually
    # curated fallback (FUND_5Y_CAGR_MANUAL, mirroring the MFC dashboard's
    # own fallback table).
    fund_cagr5 = mfc_payload.get("fundCagr5") or {}
    seen_funds = set()
    for row in mfc_payload.get("portfolio", []):
        value = row.get("Current Value") or 0
        name = row.get("Scheme Name")
        if value > 0 and name:
            key = shorten_scheme_name(name)
            if key not in fund_cagr5 and key not in FUND_5Y_CAGR_MANUAL and key not in seen_funds:
                seen_funds.add(key)
                add("No Benchmark Data", f"{key} has no 5-year CAGR/benchmark comparison available (live or manually curated).")

    # 3) Demat ISINs with no NSE symbol mapping.
    seen_isins = set()
    for isin, scrip_name in read_demat_isins():
        if isin not in SYMBOL_BY_ISIN and isin not in seen_isins:
            seen_isins.add(isin)
            add(
                "Unmapped ISIN",
                f"{scrip_name} ({isin}) has no NSE symbol mapping in update_demat_prices.py - its price won't auto-update.",
            )

    # 4) Transactions that fell through to "Other"/"Other/Unclassified".
    mf_other = sum(1 for row in mfc_payload.get("transactions", []) if row.get("Transaction Type") == "Other")
    if mf_other:
        add(
            "Unclassified Transactions",
            f"{mf_other} mutual fund transaction(s) classified as \"Other\" - see classify_transaction() in classify.py.",
        )
    bank_other = len(bank_payload.get("unclassified") or [])
    if bank_other:
        add(
            "Unclassified Transactions",
            f"{bank_other} bank transaction(s) classified as \"Other/Unclassified\" - see the Unclassified Transactions panel in Spend Analytics.",
        )
    cc_other = len(((bank_payload.get("creditCards") or {}).get("unclassified")) or [])
    if cc_other:
        add(
            "Unclassified Transactions",
            f"{cc_other} credit card transaction(s) classified as \"Other/Unclassified\" - see the Unclassified Card Transactions panel in Spend Analytics.",
        )

    return {
        "generatedAt": now.strftime("%Y-%m-%d %H:%M:%S"),
        "warnings": issues,
        "count": len(issues),
    }


def build_home_payload(wealth_payload, mfc_payload, tax_payload, bank_payload, ulip_payload=None, insurance_payload=None):
    """Cross-dashboard KPIs for the home/overview page."""
    fy = current_financial_year()

    history = wealth_payload.get("networthHistory") or []
    family_rows = sorted(
        [row for row in history if str(row.get("Account")) == "Family"],
        key=lambda row: str(row.get("Date")),
    )
    networth_change = None
    if len(family_rows) >= 2:
        networth_change = {
            "amount": round(float(family_rows[-1]["NetWorth"]) - float(family_rows[-2]["NetWorth"]), 2),
            "since": str(family_rows[-2]["Date"]),
        }

    bank_rows = [t for t in (bank_payload.get("transactions") or []) if t.get("financialYear") == fy]
    bank_credits = sum(float(t.get("amount") or 0) for t in bank_rows if t.get("direction") == "Credit")
    bank_debits = sum(float(t.get("amount") or 0) for t in bank_rows if t.get("direction") == "Debit")

    cc_rows = [
        t for t in ((bank_payload.get("creditCards") or {}).get("transactions") or [])
        if t.get("financialYear") == fy
    ]
    cc_spend = sum(float(t.get("amount") or 0) for t in cc_rows if float(t.get("amount") or 0) > 0 and not t.get("isRefund"))

    tax_rows = tax_payload.get("taxCalculations") or []
    tax_fys = sorted({row.get("financialYear") for row in tax_rows if row.get("financialYear")})
    latest_tax_fy = tax_fys[-1] if tax_fys else None
    latest_tax_rows = [row for row in tax_rows if row.get("financialYear") == latest_tax_fy]

    mfc_summary = mfc_payload.get("summary") or {}
    tax_summary = tax_payload.get("summary") or {}
    wealth_summary = wealth_payload.get("summary") or {}
    ulip_summary = (ulip_payload or {}).get("summary") or {}
    insurance_summary = (insurance_payload or {}).get("summary") or {}
    insurance_policies = (insurance_payload or {}).get("policies") or []
    upcoming_maturities = sorted(
        (p.get("maturityDate") for p in insurance_policies if p.get("maturityDate") and p["maturityDate"] >= pd.Timestamp.now().strftime("%Y-%m-%d")),
    )
    next_expiry = upcoming_maturities[0] if upcoming_maturities else None

    validation = build_validation_report(mfc_payload, bank_payload)

    return {
        "generatedAt": pd.Timestamp.now().strftime("%d-%b-%Y %H:%M"),
        "currentFy": fy,
        "validation": validation,
        "wealth": {
            "netWorth": wealth_summary.get("netWorth", 0),
            "investments": wealth_summary.get("investments", 0),
            "jewellery": wealth_summary.get("jewellery", 0),
            "snapshotCount": len(family_rows),
            "series": [float(row["NetWorth"]) for row in family_rows],
            "change": networth_change,
        },
        "mf": {
            "portfolioValue": mfc_summary.get("portfolioValue", 0),
            "investedValue": mfc_summary.get("investedValue", 0),
            "profitLoss": mfc_summary.get("profitLoss", 0),
            "xirr": mfc_summary.get("portfolioXirr"),
            "xirrSince": mfc_summary.get("xirrSince"),
        },
        "spend": {
            "bankCredits": round(bank_credits, 2),
            "bankDebits": round(bank_debits, 2),
            "netCashFlow": round(bank_credits - bank_debits, 2),
            "creditCardSpend": round(cc_spend, 2),
        },
        "tax": {
            "financialYear": latest_tax_fy,
            # Total Income = other income (salary/pension + interest +
            # dividends, after standard deduction) plus capital gains, summed
            # per person for the latest FY - same scope as Total Tax Payable
            # below (earningsTotal already includes STCG+LTCG).
            "totalIncome": round(sum(float(row.get("earningsTotal") or 0) for row in latest_tax_rows), 2),
            # STCG/LTCG here are summed from the same latest-FY tax_calculations
            # rows as totalIncome/taxPayable above (not tax_summary, which
            # aggregates across every CGS file/FY ever loaded) so all four
            # Home dashboard tax KPIs share one consistent scope.
            "totalStcg": round(sum(float(row.get("stcgDebt") or 0) + float(row.get("stcgEquity") or 0) for row in latest_tax_rows), 2),
            "totalLtcg": round(sum(float(row.get("ltcg") or 0) for row in latest_tax_rows), 2),
            "taxPayable": round(sum(float(row.get("taxPayable") or 0) for row in latest_tax_rows), 2),
        },
        "ulip": {
            "fundValue": ulip_summary.get("totalFundValue", 0),
            "premiumsPaid": ulip_summary.get("totalPremiumsPaid", 0),
            # Profit/Loss mirrors the Mutual Fund card: current value plus
            # anything already withdrawn, less premiums actually paid in.
            "profitLoss": round(
                ulip_summary.get("totalFundValue", 0)
                + ulip_summary.get("totalWithdrawn", 0)
                - ulip_summary.get("totalPremiumsPaid", 0),
                2,
            ),
            "xirr": ulip_summary.get("combinedXirr"),
            "policyCount": ulip_summary.get("policyCount", 0),
        },
        "insurance": {
            "policyCount": insurance_summary.get("policyCount", 0),
            "totalSumAssured": insurance_summary.get("totalSumAssured", 0),
            "totalYearlyPremium": insurance_summary.get("totalYearlyPremium", 0),
            "nextExpiry": next_expiry,
        },
    }


def build_home_html(payload):
    payload_json = json.dumps(payload, ensure_ascii=True)
    return apply_polish(HOME_TEMPLATE.replace("__HOME_DATA__", payload_json))


HOME_TEMPLATE = r"""<!doctype html>
<html lang="en">
<head>
  <meta charset="utf-8">
  <meta name="viewport" content="width=device-width, initial-scale=1">
  <title>Family Wealth Overview</title>
  <style>
    :root {
      --bg: #f6f7f9;
      --panel: #ffffff;
      --ink: #172033;
      --muted: #64748b;
      --line: #d9dee8;
      --accent: #246bfe;
      --green: #16865f;
      --red: #b42318;
      --shadow: 0 8px 24px rgba(15, 23, 42, 0.08);
    }
    * { box-sizing: border-box; }
    /* overflow: hidden (not just overflow-x) on html/body is the hard
       guarantee that this page never grows a scrollbar in either direction -
       every vertical measurement below (main padding, header padding,
       section padding/gaps, KPI sizing) uses vh-relative clamp() so it
       shrinks on shorter screens instead of pushing content past 100vh. */
    html, body { max-width: 100%; overflow: hidden; height: 100%; }
    body { margin: 0; background: var(--bg); color: var(--ink); font: 15px/1.5 "Segoe UI", system-ui, sans-serif; height: 100vh; display: flex; flex-direction: column; }
    /* Width scales with the viewport instead of capping at a fixed desktop
       width, so the page fills wide/large monitors edge-to-edge (with a
       small margin) rather than leaving empty grey gutters on the sides.
       Height-consuming properties (padding) use vh clamps, not fixed px, so
       enlarging the page for wide screens doesn't also blow out the height
       budget on shorter/laptop screens. */
    main { width: min(96vw, 1900px); margin: 0 auto; padding: clamp(10px, 1.6vh, 20px) clamp(16px, 2vw, 28px) clamp(12px, 2vh, 28px); flex: 1; min-height: 0; display: flex; flex-direction: column; }
    header.hero { background: linear-gradient(120deg, #1d2c5e, #246bfe); color: white; border-radius: 14px; padding: clamp(12px, 1.8vh, 20px) 28px; margin-bottom: clamp(8px, 1.2vh, 16px); box-shadow: var(--shadow); display: flex; align-items: center; justify-content: space-between; gap: 24px; flex-wrap: wrap; flex-shrink: 0; }
    header.hero > div { min-width: 0; }
    header.hero h1 { overflow-wrap: break-word; margin: 0 0 6px; font-size: clamp(20px, 2.6vh, 28px); }
    header.hero p { margin: 0; opacity: 0.85; font-size: 14px; }
    .family-strip { display: flex; gap: 16px; flex-wrap: wrap; }
    .family-member { text-align: center; }
    .family-member img { width: clamp(40px, 6vh, 56px); height: clamp(40px, 6vh, 56px); border-radius: 50%; object-fit: cover; border: 2px solid rgba(255, 255, 255, 0.85); box-shadow: 0 4px 12px rgba(0, 0, 0, 0.25); display: block; margin: 0 auto; }
    .family-member span { display: block; margin-top: 4px; font-size: 12px; font-weight: 700; opacity: 0.9; }
    @media (max-width: 860px) { .family-member img { width: 40px; height: 40px; } }
    /* Six KPI sections laid out three-per-row (two rows total) instead of
       stacked full-width, so the whole page fits in one screen without
       vertical scrolling on typical laptop/desktop viewports. Falls back to
       2-then-1 columns as the window narrows, same breakpoints as the KPI
       grid inside each section below. The grid (not just main) grows to
       fill remaining vertical space so there's no empty band under the
       Validation/footer area on tall or ultra-wide viewports. */
    .section-grid { display: grid; grid-template-columns: repeat(3, 1fr); grid-template-rows: repeat(2, 1fr); gap: clamp(10px, 1.6vh, 16px); flex: 1; min-height: 0; }
    @media (max-width: 980px) { .section-grid { grid-template-columns: repeat(2, 1fr); grid-template-rows: none; } }
    @media (max-width: 600px) { .section-grid { grid-template-columns: 1fr; grid-template-rows: none; } }
    .section { background: var(--panel); border: 1px solid var(--line); border-radius: 12px; box-shadow: var(--shadow); padding: clamp(10px, 1.6vh, 18px) 20px; margin-bottom: clamp(8px, 1.2vh, 16px); display: flex; flex-direction: column; min-height: 0; overflow: hidden; }
    .section-grid .section { margin-bottom: 0; }
    .section-head { display: flex; align-items: baseline; justify-content: space-between; gap: 10px; margin-bottom: clamp(6px, 1vh, 12px); flex-wrap: wrap; flex-shrink: 0; }
    .section-head h2 { margin: 0; font-size: clamp(14px, 1.9vh, 18px); }
    .section-head a { color: var(--accent); font-weight: 700; text-decoration: none; font-size: 13px; }
    .section-head a:hover { text-decoration: underline; }
    .section-head .fy { color: var(--muted); font-size: 12px; font-weight: 700; }
    .kpis { display: grid; grid-template-columns: repeat(2, minmax(0, 1fr)); grid-template-rows: repeat(2, 1fr); gap: clamp(8px, 1.2vh, 12px); flex: 1; min-height: 0; }
    .kpi { border: 1px solid var(--line); border-radius: 10px; padding: clamp(8px, 1.2vh, 12px) 14px; min-height: 0; background: var(--panel); display: flex; flex-direction: column; justify-content: center; overflow: hidden; }
    .kpi span { display: block; color: var(--muted); font-size: 11px; font-weight: 700; text-transform: uppercase; }
    .kpi strong { display: block; margin-top: 6px; font-size: clamp(14px, 1.7vh, 22px); line-height: 1.15; overflow-wrap: anywhere; }
    .kpi small { display: block; margin-top: 3px; color: var(--muted); font-size: 11px; font-weight: 700; }
    .footnote { color: var(--muted); font-size: 12px; }
    .pos { color: var(--green); }
    .neg { color: var(--red); }
    .validation-section { border-color: #f2c94c; }
    .validation-count { color: #9a6700; font-weight: 700; font-size: 12px; background: #fff6da; border: 1px solid #f2c94c; border-radius: 999px; padding: 2px 10px; }
    .validation-list { list-style: none; margin: 0; padding: 0; display: flex; flex-direction: column; gap: 8px; }
    .validation-list li { border: 1px solid var(--line); border-left: 3px solid #f2c94c; border-radius: 6px; padding: 8px 10px; font-size: 13px; }
    .validation-type { display: inline-block; font-size: 10.5px; font-weight: 700; text-transform: uppercase; letter-spacing: 0.02em; color: #9a6700; margin-right: 6px; }
    .validation-detail { color: var(--ink); overflow-wrap: break-word; word-break: break-word; }
  </style>
</head>
<body>
  <main>
    <header class="hero">
      <div>
        <h1>Family Wealth Overview</h1>
        <p id="generatedAt"></p>
      </div>
      <div class="family-strip">
        <figure class="family-member" style="margin:0"><img src="Person D.JPG" alt="Person D"><span>Person D</span></figure>
        <figure class="family-member" style="margin:0"><img src="Person A.JPG" alt="Person A"><span>Person A</span></figure>
        <figure class="family-member" style="margin:0"><img src="Person C.jpg" alt="Person C"><span>Person C</span></figure>
        <figure class="family-member" style="margin:0"><img src="Tanmay.JPG" alt="Tanmay"><span>Tanmay</span></figure>
        <figure class="family-member" style="margin:0"><img src="Person B.jpg" alt="Person B"><span>Person B</span></figure>
      </div>
    </header>

    <section class="section validation-section" id="validationSection" style="display: none;">
      <div class="section-head"><h2>Data Validation</h2><span class="validation-count" id="validationCount"></span></div>
      <ul class="validation-list" id="validationList"></ul>
    </section>

    <div class="section-grid">
      <section class="section">
        <div class="section-head"><h2>Wealth</h2><a href="wealth_dashboard.html">Open Wealth Dashboard &rarr;</a></div>
        <div class="kpis">
          <article class="kpi"><span>Net Worth (Family)</span><strong id="hNetWorth"></strong><small id="hNetWorthDelta"></small></article>
          <article class="kpi"><span>Investments</span><strong id="hInvestments"></strong></article>
          <article class="kpi"><span>Jewellery</span><strong id="hJewellery"></strong></article>
          <article class="kpi"><span>Net Worth Snapshots</span><strong id="hSnapshots"></strong><small>recorded in history</small></article>
        </div>
      </section>

      <section class="section">
        <div class="section-head"><h2>Mutual Funds</h2><a href="mfc_dashboard.html">Open Mutual Fund Dashboard &rarr;</a></div>
        <div class="kpis">
          <article class="kpi"><span>Portfolio Value</span><strong id="hMfValue"></strong></article>
          <article class="kpi"><span>Invested Value</span><strong id="hMfInvested"></strong></article>
          <article class="kpi"><span>Profit / Loss</span><strong id="hMfPl"></strong></article>
          <article class="kpi"><span>Portfolio XIRR</span><strong id="hMfXirr"></strong><small id="hMfXirrSince"></small></article>
        </div>
      </section>

      <section class="section" id="ulipSection" style="display: none;">
        <div class="section-head"><h2>ULIP</h2><a href="ulip_dashboard.html">Open ULIP Dashboard &rarr;</a></div>
        <div class="kpis">
          <article class="kpi"><span>Total Fund Value</span><strong id="hUlipFundValue"></strong><small id="hUlipPolicies"></small></article>
          <article class="kpi"><span>Premiums Paid</span><strong id="hUlipPremiums"></strong></article>
          <article class="kpi"><span>Profit / Loss</span><strong id="hUlipPl"></strong></article>
          <article class="kpi"><span>Combined XIRR</span><strong id="hUlipXirr"></strong></article>
        </div>
      </section>

      <section class="section" id="insuranceSection" style="display: none;">
        <div class="section-head"><h2>Insurance</h2><a href="insurance_dashboard.html">Open Insurance Dashboard &rarr;</a></div>
        <div class="kpis">
          <article class="kpi"><span>Policies</span><strong id="hInsurancePolicies"></strong></article>
          <article class="kpi"><span>Total Sum Assured</span><strong id="hInsuranceSumAssured"></strong></article>
          <article class="kpi"><span>Total Yearly Premium</span><strong id="hInsurancePremium"></strong></article>
          <article class="kpi"><span>Next Expiry</span><strong id="hInsuranceNextExpiry"></strong></article>
        </div>
      </section>

      <section class="section">
        <div class="section-head"><h2>Spending</h2><span class="fy" id="spendFy"></span><a href="bank_dashboard.html">Open Spend Analytics &rarr;</a></div>
        <div class="kpis">
          <article class="kpi"><span>Bank Credits</span><strong id="hBankCredits"></strong></article>
          <article class="kpi"><span>Bank Debits</span><strong id="hBankDebits"></strong></article>
          <article class="kpi"><span>Net Cash Flow</span><strong id="hNetCashFlow"></strong></article>
          <article class="kpi"><span>Credit Card Spend</span><strong id="hCcSpend"></strong></article>
        </div>
      </section>

      <section class="section">
        <div class="section-head"><h2>Income Tax</h2><span class="fy" id="taxFy"></span><a href="tax_dashboard.html">Open ITAX Dashboard &rarr;</a></div>
        <div class="kpis">
          <article class="kpi"><span>Total Income</span><strong id="hTotalIncome"></strong></article>
          <article class="kpi"><span>Total Tax Payable</span><strong id="hTaxPayable"></strong></article>
          <article class="kpi"><span>Total STCG</span><strong id="hTotalStcg"></strong></article>
          <article class="kpi"><span>Total LTCG</span><strong id="hTotalLtcg"></strong></article>
        </div>
      </section>
    </div>

    <p class="footnote">Figures are as of the last dashboard refresh. Run Update Dashboard to regenerate all pages. <a href="architecture.html">How this dashboard works &rarr;</a></p>
  </main>

  <script>
    const DATA = __HOME_DATA__;
    const money = window.__wdMoney(new Intl.NumberFormat("en-IN", { style: "currency", currency: "INR", maximumFractionDigits: 0 }));
    const pct = new Intl.NumberFormat("en-IN", { style: "percent", maximumFractionDigits: 1 });
    const byId = (id) => document.getElementById(id);
    const escapeHtml = (value) => String(value ?? "")
      .replaceAll("&", "&amp;")
      .replaceAll("<", "&lt;")
      .replaceAll(">", "&gt;")
      .replaceAll('"', "&quot;")
      .replaceAll("'", "&#039;");

    byId("generatedAt").textContent = `Generated ${DATA.generatedAt} | Current financial year: ${DATA.currentFy}`;

    const validation = DATA.validation || { count: 0, warnings: [] };
    if (validation.count) {
      byId("validationSection").style.display = "";
      byId("validationCount").textContent = `${validation.count} warning${validation.count === 1 ? "" : "s"}`;
      byId("validationList").innerHTML = validation.warnings.map((item) => `
        <li><span class="validation-type">${escapeHtml(item.type)}</span><span class="validation-detail">${escapeHtml(item.detail)}</span></li>
      `).join("");
    }

    byId("hNetWorth").textContent = money.format(DATA.wealth.netWorth || 0);
    byId("hInvestments").textContent = money.format(DATA.wealth.investments || 0);
    byId("hJewellery").textContent = money.format(DATA.wealth.jewellery || 0);
    const change = DATA.wealth.change;
    if (change) {
      const up = change.amount >= 0;
      const el = byId("hNetWorthDelta");
      el.textContent = `${up ? "\u25b2" : "\u25bc"} ${money.format(Math.abs(change.amount))} since ${change.since}`;
      el.className = up ? "pos" : "neg";
    } else {
      byId("hNetWorthDelta").textContent = "History capture started";
    }
    byId("hSnapshots").textContent = DATA.wealth.snapshotCount || "1+";

    byId("hMfValue").textContent = money.format(DATA.mf.portfolioValue || 0);
    byId("hMfInvested").textContent = money.format(DATA.mf.investedValue || 0);
    const pl = DATA.mf.profitLoss || 0;
    byId("hMfPl").textContent = money.format(pl);
    byId("hMfPl").className = pl >= 0 ? "pos" : "neg";
    byId("hMfXirr").textContent = DATA.mf.xirr === null || DATA.mf.xirr === undefined ? "\u2014" : `${pct.format(DATA.mf.xirr)} p.a.`;
    byId("hMfXirrSince").textContent = DATA.mf.xirrSince ? `since ${DATA.mf.xirrSince}` : "";

    byId("spendFy").textContent = DATA.currentFy;
    byId("hBankCredits").textContent = money.format(DATA.spend.bankCredits || 0);
    byId("hBankDebits").textContent = money.format(DATA.spend.bankDebits || 0);
    const ncf = DATA.spend.netCashFlow || 0;
    byId("hNetCashFlow").textContent = money.format(ncf);
    byId("hNetCashFlow").className = ncf >= 0 ? "pos" : "neg";
    byId("hCcSpend").textContent = money.format(DATA.spend.creditCardSpend || 0);

    byId("taxFy").textContent = DATA.tax.financialYear || "";
    byId("hTotalIncome").textContent = money.format(DATA.tax.totalIncome || 0);
    byId("hTaxPayable").textContent = money.format(DATA.tax.taxPayable || 0);
    byId("hTotalStcg").textContent = money.format(DATA.tax.totalStcg || 0);
    byId("hTotalLtcg").textContent = money.format(DATA.tax.totalLtcg || 0);

    if (DATA.ulip && DATA.ulip.policyCount) {
      byId("ulipSection").style.display = "";
      byId("hUlipFundValue").textContent = money.format(DATA.ulip.fundValue || 0);
      byId("hUlipPolicies").textContent = `${DATA.ulip.policyCount} polic${DATA.ulip.policyCount === 1 ? "y" : "ies"}`;
      byId("hUlipPremiums").textContent = money.format(DATA.ulip.premiumsPaid || 0);
      const ulipPl = DATA.ulip.profitLoss || 0;
      byId("hUlipPl").textContent = money.format(ulipPl);
      byId("hUlipPl").className = ulipPl >= 0 ? "pos" : "neg";
      byId("hUlipXirr").textContent = DATA.ulip.xirr === null || DATA.ulip.xirr === undefined ? "—" : `${pct.format(DATA.ulip.xirr)} p.a.`;
    }

    if (DATA.insurance && DATA.insurance.policyCount) {
      byId("insuranceSection").style.display = "";
      byId("hInsurancePolicies").textContent = `${DATA.insurance.policyCount} polic${DATA.insurance.policyCount === 1 ? "y" : "ies"}`;
      byId("hInsuranceSumAssured").textContent = money.format(DATA.insurance.totalSumAssured || 0);
      byId("hInsurancePremium").textContent = money.format(DATA.insurance.totalYearlyPremium || 0);
      if (DATA.insurance.nextExpiry) {
        const d = new Date(DATA.insurance.nextExpiry + "T00:00:00");
        byId("hInsuranceNextExpiry").textContent = Number.isNaN(d.getTime())
          ? DATA.insurance.nextExpiry
          : d.toLocaleDateString("en-GB", { day: "2-digit", month: "short", year: "numeric" });
      } else {
        byId("hInsuranceNextExpiry").textContent = "—";
      }
    }
  </script>
</body>
</html>
"""


# Static overview page - no Excel/JSON payload, just documents how the
# project fits together for anyone new to it. Update the flow-grid and
# reference table below whenever a dashboard's data sources change (same
# discipline as keeping config.py's path comments accurate).
ARCHITECTURE_TEMPLATE = r"""<!doctype html>
<html lang="en">
<head>
  <meta charset="utf-8">
  <meta name="viewport" content="width=device-width, initial-scale=1">
  <title>Architecture &amp; Data Flow</title>
  <style>
    :root {
      --bg: #f6f7f9;
      --panel: #ffffff;
      --ink: #172033;
      --muted: #64748b;
      --line: #d9dee8;
      --shadow: 0 8px 24px rgba(15, 23, 42, 0.08);
    }
    * { box-sizing: border-box; }
    body { margin: 0; background: var(--bg); color: var(--ink); font-family: Inter, "Segoe UI", Roboto, Arial, sans-serif; line-height: 1.5; }
    header { position: relative; padding: 20px 28px; color: white; }
    header h1 { margin: 0 0 6px; font-size: 26px; }
    header p { margin: 0; font-size: 13px; }
    header .nav-links { position: absolute; top: 16px; right: 28px; display: flex; gap: 8px; flex-wrap: wrap; max-width: 58%; justify-content: flex-end; }
    header .nav-links a { display: inline-block; color: white; font-size: 13px; font-weight: 700; text-decoration: none; border: 1px solid rgba(255, 255, 255, 0.55); border-radius: 6px; padding: 5px 9px; background: rgba(255, 255, 255, 0.14); }
    main { width: min(1480px, calc(100vw - 32px)); margin: 18px auto 60px; }
    .panel { background: var(--panel); border: 1px solid var(--line); border-radius: 10px; box-shadow: var(--shadow); padding: 22px 26px; margin-bottom: 20px; }
    .panel h2 { margin: 0 0 14px; font-size: 19px; }
    .panel p { margin: 0 0 10px; font-size: 14px; }
    .panel p:last-child { margin-bottom: 0; }
    .panel .footnote { color: var(--muted); font-size: 12px; margin-top: 16px; }
    code { background: #eef2f7; border-radius: 4px; padding: 1px 6px; font-size: 12px; }
    [data-theme="dark"] code { background: #131b2b; }

    .flow-grid { display: grid; grid-template-columns: 1fr auto 1fr auto 1fr auto 1fr; gap: 4px; align-items: start; }
    .flow-col h3 { margin: 0 0 10px; font-size: 12px; text-transform: uppercase; letter-spacing: 0.04em; color: var(--muted); }
    .flow-arrow { display: flex; align-items: center; justify-content: center; color: var(--line); font-size: 24px; padding-top: 40px; }
    .flow-item { border: 1px solid var(--line); border-left: 4px solid var(--flow-colour, #64748b); border-radius: 8px; padding: 8px 10px; margin-bottom: 8px; font-size: 12.5px; background: var(--panel); }
    .flow-item strong { display: block; font-size: 12.5px; }
    .flow-item span { display: block; color: var(--muted); font-size: 11px; margin-top: 2px; }
    .flow-col.dashboards .flow-item { font-weight: 700; }

    .legend { display: flex; flex-wrap: wrap; gap: 14px 20px; margin-top: 18px; padding-top: 16px; border-top: 1px dashed var(--line); }
    .legend-item { display: flex; align-items: center; gap: 6px; font-size: 12px; color: var(--muted); font-weight: 700; }
    .legend-dot { width: 10px; height: 10px; border-radius: 50%; background: var(--dot-colour, #64748b); flex-shrink: 0; }

    .table-wrap { overflow-x: auto; }
    table { width: 100%; border-collapse: collapse; font-size: 13px; }
    th, td { padding: 10px 12px; border-bottom: 1px solid var(--line); text-align: left; vertical-align: top; }
    th { background: #eef2f7; color: var(--muted); font-size: 11px; text-transform: uppercase; font-weight: 700; }
    [data-theme="dark"] th { background: #131b2b !important; }
    td.dashboard-cell { border-left: 4px solid var(--flow-colour, #64748b); font-weight: 700; }
    td.mono { font-family: "SFMono-Regular", Consolas, monospace; font-size: 12px; }

    @media (max-width: 980px) {
      .flow-grid { grid-template-columns: 1fr; }
      .flow-arrow { display: none; }
      header .nav-links { position: static; margin-top: 10px; max-width: 100%; justify-content: flex-start; }
    }
  </style>
</head>
<body>
  <header>
    <h1>Architecture &amp; Data Flow</h1>
    <p>Where each dashboard's numbers come from, and how to refresh them.</p>
    <div class="nav-links">
      <a href="home_dashboard.html">Home</a>
      <a href="wealth_dashboard.html">Wealth</a>
      <a href="mfc_dashboard.html">Mutual Fund</a>
      <a href="ulip_dashboard.html">ULIP</a>
      <a href="insurance_dashboard.html">Insurance</a>
      <a href="tax_dashboard.html">Income Tax</a>
      <a href="bank_dashboard.html">Spend Analytics</a>
    </div>
  </header>

  <main>
    <section class="panel">
      <h2>Overview</h2>
      <p>This project turns a handful of Excel workbooks, PDFs, and statement files into seven self-contained HTML dashboards. Every dashboard is generated - none of the .html files are hand-edited; they're always a fresh snapshot of whatever's currently in the source files below.</p>
      <p>To refresh everything after editing <code>Wealth Dashboard Data.xlsx</code> or dropping in new statements, run <code>Update Dashboard.bat</code> (or <code>python app.py</code>). A few sources are cached from the web or a separate export step and need their own refresh first - see "Keeping data fresh" below.</p>
    </section>

    <section class="panel">
      <h2>Data Flow</h2>
      <div class="flow-grid">
        <div class="flow-col">
          <h3>Refresh scripts<br>(run as needed, before Update Dashboard)</h3>
          <div class="flow-item" style="--flow-colour:#19A974"><strong>update_mf_navs.py</strong><span>Update MF NAVs.bat</span></div>
          <div class="flow-item" style="--flow-colour:#246BFE"><strong>update_gold_price.py</strong><span>Update Gold Price.bat</span></div>
          <div class="flow-item" style="--flow-colour:#19A974"><strong>update_demat_prices.py</strong><span>Update Equity.bat</span></div>
          <div class="flow-item" style="--flow-colour:#19A974"><strong>import_cas_downloads.py</strong><span>Import CAS.bat</span></div>
        </div>
        <div class="flow-arrow">&rarr;</div>
        <div class="flow-col">
          <h3>Source files</h3>
          <div class="flow-item" style="--flow-colour:#246BFE"><strong>Wealth Dashboard Data.xlsx</strong><span>Investment, Jewellery, Jewellery Details, Insurance Surrender Values</span></div>
          <div class="flow-item" style="--flow-colour:#246BFE"><strong>Live Gold Price.xlsx</strong><span>Mutual Fund Central/</span></div>
          <div class="flow-item" style="--flow-colour:#246BFE"><strong>networth_history.csv</strong><span>project root</span></div>
          <div class="flow-item" style="--flow-colour:#19A974"><strong>MFC/CAS/*.pdf, *.xlsx</strong><span>transaction history per person</span></div>
          <div class="flow-item" style="--flow-colour:#19A974"><strong>MFC/DEMAT/Demat Holding List.xlsx</strong><span>equity holdings</span></div>
          <div class="flow-item" style="--flow-colour:#19A974"><strong>NAV History.json, Live NAV Data.xlsx, Scheme Code Map.xlsx</strong><span>Mutual Fund Central/</span></div>
          <div class="flow-item" style="--flow-colour:#19A974"><strong>Mutual Fund Benchmarking Index.xlsx</strong><span>Mutual Fund Central/</span></div>
          <div class="flow-item" style="--flow-colour:#FFB020"><strong>ICICI Pru ULIP/*.pdf</strong><span>yearly consolidated statements</span></div>
          <div class="flow-item" style="--flow-colour:#FFB020"><strong>ULIP Premium paid dates.xlsx</strong><span>ICICI Pru ULIP/</span></div>
          <div class="flow-item" style="--flow-colour:#D14343"><strong>Insurance Policies/*.pdf</strong><span>scanned policy documents</span></div>
          <div class="flow-item" style="--flow-colour:#7C3AED"><strong>Income Tax/**/*.xlsx</strong><span>Capital Gains Statements, per FY</span></div>
          <div class="flow-item" style="--flow-colour:#7C3AED"><strong>Template for Tax calculation.xlsx</strong><span>Income Tax/</span></div>
          <div class="flow-item" style="--flow-colour:#0891B2"><strong>Bank Statements/*.xlsx</strong><span>bank account statements</span></div>
          <div class="flow-item" style="--flow-colour:#0891B2"><strong>Credit Card Statements/*</strong><span>CSV / PDF / XLSX per card</span></div>
        </div>
        <div class="flow-arrow">&rarr;</div>
        <div class="flow-col">
          <h3>app.py builders</h3>
          <div class="flow-item" style="--flow-colour:#246BFE"><strong>build_payload()</strong><span>+ build_investment_trend()</span></div>
          <div class="flow-item" style="--flow-colour:#19A974"><strong>build_mfc_payload()</strong></div>
          <div class="flow-item" style="--flow-colour:#FFB020"><strong>build_ulip_payload()</strong></div>
          <div class="flow-item" style="--flow-colour:#D14343"><strong>build_insurance_payload()</strong></div>
          <div class="flow-item" style="--flow-colour:#7C3AED"><strong>build_tax_payload()</strong></div>
          <div class="flow-item" style="--flow-colour:#0891B2"><strong>build_bank_payload()</strong><span>+ build_credit_card_payload()</span></div>
          <div class="flow-item" style="--flow-colour:#64748B"><strong>build_home_payload()</strong><span>combines all six above</span></div>
        </div>
        <div class="flow-arrow">&rarr;</div>
        <div class="flow-col dashboards">
          <h3>Dashboards</h3>
          <div class="flow-item" style="--flow-colour:#246BFE"><strong>wealth_dashboard.html</strong><span>Wealth Analytics</span></div>
          <div class="flow-item" style="--flow-colour:#19A974"><strong>mfc_dashboard.html</strong><span>Mutual Fund Analytics</span></div>
          <div class="flow-item" style="--flow-colour:#FFB020"><strong>ulip_dashboard.html</strong><span>ULIP Details</span></div>
          <div class="flow-item" style="--flow-colour:#D14343"><strong>insurance_dashboard.html</strong><span>Insurance</span></div>
          <div class="flow-item" style="--flow-colour:#7C3AED"><strong>tax_dashboard.html</strong><span>Income Tax</span></div>
          <div class="flow-item" style="--flow-colour:#0891B2"><strong>bank_dashboard.html</strong><span>Spend Analytics</span></div>
          <div class="flow-item" style="--flow-colour:#64748B"><strong>home_dashboard.html</strong><span>Family Wealth Overview</span></div>
        </div>
      </div>
      <div class="legend">
        <div class="legend-item"><span class="legend-dot" style="--dot-colour:#246BFE"></span>Wealth</div>
        <div class="legend-item"><span class="legend-dot" style="--dot-colour:#19A974"></span>Mutual Fund</div>
        <div class="legend-item"><span class="legend-dot" style="--dot-colour:#FFB020"></span>ULIP</div>
        <div class="legend-item"><span class="legend-dot" style="--dot-colour:#D14343"></span>Insurance</div>
        <div class="legend-item"><span class="legend-dot" style="--dot-colour:#7C3AED"></span>Income Tax</div>
        <div class="legend-item"><span class="legend-dot" style="--dot-colour:#0891B2"></span>Spend Analytics</div>
        <div class="legend-item"><span class="legend-dot" style="--dot-colour:#64748B"></span>Home (combines all)</div>
      </div>
      <p class="footnote">Two cross-links this simplified view doesn't draw: Wealth's Investment Trend chart reuses Mutual Fund's and ULIP's already-computed figures (build_investment_trend()), and Insurance reuses ULIP's statement data for its ULIP rows. Colour marks which dashboard a box primarily belongs to, not every place it's read.</p>
    </section>

    <section class="panel">
      <h2>Dashboard Reference</h2>
      <div class="table-wrap">
        <table>
          <thead><tr><th>Dashboard</th><th>Output file</th><th>Built by</th><th>Reads from</th></tr></thead>
          <tbody>
            <tr><td class="dashboard-cell" style="--flow-colour:#246BFE">Wealth Analytics</td><td class="mono">wealth_dashboard.html</td><td class="mono">build_payload()</td><td>Wealth Dashboard Data.xlsx (Investment Sheet, Jewellery, Jewellery Details, Insurance Surrender Values); Mutual Fund Central/Live Gold Price.xlsx; ICICI Pru ULIP/*.pdf; networth_history.csv; plus Mutual Fund and ULIP computed data for the Investment Trend chart</td></tr>
            <tr><td class="dashboard-cell" style="--flow-colour:#19A974">Mutual Fund Analytics</td><td class="mono">mfc_dashboard.html</td><td class="mono">build_mfc_payload()</td><td>Mutual Fund Central/CAS/*.pdf, *.xlsx; DEMAT/Demat Holding List.xlsx; NAV History.json; Live NAV Data.xlsx; Scheme Code Map.xlsx; Mutual Fund Benchmarking Index.xlsx</td></tr>
            <tr><td class="dashboard-cell" style="--flow-colour:#FFB020">ULIP Details</td><td class="mono">ulip_dashboard.html</td><td class="mono">build_ulip_payload()</td><td>ICICI Pru ULIP/*.pdf; ICICI Pru ULIP/ULIP Premium paid dates.xlsx</td></tr>
            <tr><td class="dashboard-cell" style="--flow-colour:#D14343">Insurance</td><td class="mono">insurance_dashboard.html</td><td class="mono">build_insurance_payload()</td><td>Wealth Dashboard Data.xlsx (Investment Sheet rows of Type ULIP / Life Insurance / Health Insurance / Car Insurance; Insurance Surrender Values); Insurance Policies/*.pdf; ICICI Pru ULIP/*.pdf (reused for ULIP rows)</td></tr>
            <tr><td class="dashboard-cell" style="--flow-colour:#7C3AED">Income Tax</td><td class="mono">tax_dashboard.html</td><td class="mono">build_tax_payload()</td><td>Income Tax/**/*.xlsx (Capital Gains Statements, one per financial year, in per-FY subfolders); Income Tax/Template for Tax calculation.xlsx</td></tr>
            <tr><td class="dashboard-cell" style="--flow-colour:#0891B2">Spend Analytics</td><td class="mono">bank_dashboard.html</td><td class="mono">build_bank_payload()<br>build_credit_card_payload()</td><td>Bank Statements/*.xlsx; Bank Statements/Credit Card Statements/*.csv, *.pdf, *.xlsx</td></tr>
            <tr><td class="dashboard-cell" style="--flow-colour:#64748B">Home / Family Wealth Overview</td><td class="mono">home_dashboard.html</td><td class="mono">build_home_payload()</td><td>No files of its own - combines the six payloads above</td></tr>
          </tbody>
        </table>
      </div>
    </section>

    <section class="panel">
      <h2>Keeping Data Fresh</h2>
      <p>These run independently of <code>Update Dashboard.bat</code> - they refresh cached data that app.py then reads, so run them first if you want the freshest live prices before rebuilding.</p>
      <div class="table-wrap">
        <table>
          <thead><tr><th>Script</th><th>Batch file</th><th>What it does</th><th>Writes to</th></tr></thead>
          <tbody>
            <tr><td class="mono">update_mf_navs.py</td><td class="mono">Update MF NAVs.bat</td><td>Fetches the latest NAV plus historical daily series from mfapi.in for every fund in Scheme Code Map.xlsx</td><td>Mutual Fund Central/Live NAV Data.xlsx, NAV History.json, Scheme Code Map.xlsx</td></tr>
            <tr><td class="mono">update_gold_price.py</td><td class="mono">Update Gold Price.bat</td><td>Fetches the live gold/silver spot price</td><td>Mutual Fund Central/Live Gold Price.xlsx</td></tr>
            <tr><td class="mono">update_demat_prices.py</td><td class="mono">Update Equity.bat</td><td>Fetches live prices for demat equity holdings</td><td>Mutual Fund Central/DEMAT/Demat Holding List.xlsx</td></tr>
            <tr><td class="mono">import_cas_downloads.py</td><td class="mono">Import CAS.bat</td><td>Copies freshly downloaded MF Central Consolidated Account Statements (from your Downloads folder) into the project, one file per family member</td><td>Mutual Fund Central/CAS/*.xlsx</td></tr>
            <tr><td class="mono">app.py</td><td class="mono">Update Dashboard.bat</td><td>Reads everything above and regenerates all seven dashboards</td><td>All *_dashboard.html files</td></tr>
          </tbody>
        </table>
      </div>
      <p class="footnote">Tip: <code>Update All Prices.bat</code> runs update_mf_navs.py, update_demat_prices.py, and update_gold_price.py in sequence, so you don't have to run each one separately.</p>
    </section>
  </main>
</body>
</html>
"""


def build_architecture_html():
    """Static overview page - no payload/JSON, just apply_polish() for the
    shared favicon/dark-mode/nav chrome so it matches the other dashboards."""
    return apply_polish(ARCHITECTURE_TEMPLATE)


def main():
    parser = argparse.ArgumentParser(description="Create the wealth dashboard HTML file.")
    parser.add_argument("--open", action="store_true", help="Open the generated dashboard in the default browser.")
    args = parser.parse_args()

    mfc_payload = build_mfc_payload()
    # Computed ahead of build_payload()/build_html() (not just before the
    # ULIP dashboard write further down) so its output can be passed into
    # build_payload() and drive both the Investment Trend chart and the
    # "Portfolio Trend" KPI - replacing the old hand-typed Excel Trend sheet
    # columns entirely. See build_investment_trend().
    ulip_payload = build_ulip_payload()
    investment_trend = build_investment_trend(mfc_payload, ulip_payload)
    payload = build_payload(mfc_payload, investment_trend)
    OUTPUT_FILE.write_text(build_html(payload), encoding="utf-8")
    MFC_OUTPUT_FILE.write_text(build_mfc_html(mfc_payload), encoding="utf-8")
    tax_payload = build_tax_payload(mfc_payload)
    TAX_OUTPUT_FILE.write_text(build_tax_html(tax_payload), encoding="utf-8")
    bank_payload = build_bank_payload()
    bank_payload["creditCards"] = build_credit_card_payload()
    bank_payload["combinedSpend"] = build_combined_spend_history(bank_payload, bank_payload["creditCards"])
    BANK_OUTPUT_FILE.write_text(build_bank_html(bank_payload), encoding="utf-8")
    if ulip_payload:
        ULIP_OUTPUT_FILE.write_text(build_ulip_html(ulip_payload), encoding="utf-8")
        print(f"ULIP dashboard created: {ULIP_OUTPUT_FILE}")
    else:
        print(f"ULIP dashboard skipped (no readable statements found in {ULIP_DIR})")
    insurance_payload = build_insurance_payload()
    if insurance_payload:
        INSURANCE_OUTPUT_FILE.write_text(build_insurance_html(insurance_payload), encoding="utf-8")
        print(f"Insurance dashboard created: {INSURANCE_OUTPUT_FILE}")
    else:
        print(f"Insurance dashboard skipped (no ULIP/Insurance/Health Insurance/Car Insurance rows found in {EXCEL_FILE.name})")
    home_payload = build_home_payload(payload, mfc_payload, tax_payload, bank_payload, ulip_payload, insurance_payload)
    HOME_OUTPUT_FILE.write_text(build_home_html(home_payload), encoding="utf-8")
    print(f"Home dashboard created: {HOME_OUTPUT_FILE}")
    ARCHITECTURE_OUTPUT_FILE.write_text(build_architecture_html(), encoding="utf-8")
    print(f"Architecture page created: {ARCHITECTURE_OUTPUT_FILE}")
    print(f"Dashboard created: {OUTPUT_FILE}")
    print(f"MFC dashboard created: {MFC_OUTPUT_FILE}")
    print(f"Tax dashboard created: {TAX_OUTPUT_FILE}")
    print(f"Bank dashboard created: {BANK_OUTPUT_FILE}")
    if bank_payload["skippedFiles"]:
        print(f"  Skipped unreadable bank statement files: {', '.join(bank_payload['skippedFiles'])}")
    if bank_payload["creditCards"]["skippedFiles"]:
        print(f"  Skipped unreadable credit card statement files: {', '.join(bank_payload['creditCards']['skippedFiles'])}")
    validation = home_payload["validation"]
    if validation["count"]:
        print(f"[validation] {validation['count']} data validation warning(s) - see the Data Validation panel on the Home dashboard:")
        for item in validation["warnings"]:
            print(f"  - [{item['type']}] {item['detail']}")
    else:
        print("[validation] No data validation warnings.")
    print(f"Source workbook: {EXCEL_FILE}")

    if args.open:
        webbrowser.open(OUTPUT_FILE.as_uri())


if __name__ == "__main__":
    main()
