"""
Fetch live mutual fund NAVs and NAV history, and compute 1Y/3Y/5Y CAGR.

Data sources (free, no API key):
- Current NAVs:  AMFI daily NAV file  https://www.amfiindia.com/spages/NAVAll.txt
- NAV history:   mfapi.in             https://api.mfapi.in/mf/<scheme code>

Files maintained in the MFC folder:
- "Scheme Code Map.xlsx"  Maps each CAS scheme name to an AMFI scheme code.
                          Auto-created on first run by fuzzy-matching names;
                          review it once and correct any wrong codes. Rows
                          you fix keep working on later runs. Set Status to
                          "Confirmed" to lock a row against re-matching.
- "Live NAV Data.xlsx"    Output: latest NAV plus 1Y/3Y/5Y CAGR per scheme.
                          Read automatically by app.py when building the
                          Mutual Fund dashboard.
- "NAV History.json"      Output: full daily NAV series per AMFI scheme code
                          (the same data fetched to compute CAGR above, kept
                          around instead of discarded). Read by app.py to
                          reconstruct portfolio value over time from the
                          transaction log. Merged, not overwritten, on each
                          run - a scheme's history survives even if it's
                          later fully redeemed and drops out of the CAS.

Run:
    python update_mf_navs.py          (needs internet)
Then:
    python app.py
"""

import difflib
import json
import re
import sys
import time
import urllib.request
from datetime import datetime, timedelta

import pandas as pd

from config import CAS_DIR, MFC_DIR, MFC_NAV_HISTORY_FILE

AMFI_URL = "https://www.amfiindia.com/spages/NAVAll.txt"
MFAPI_URL = "https://api.mfapi.in/mf/{code}"

MAP_FILE = MFC_DIR / "Scheme Code Map.xlsx"
LIVE_NAV_FILE = MFC_DIR / "Live NAV Data.xlsx"
SUPPORT_FILES = {
    "demat holding list.xlsx",
    "mutual fund benchmarking index.xlsx",
    "scheme code map.xlsx",
    "live nav data.xlsx",
}

MAP_COLUMNS = ["Scheme Name", "AMFI Code", "AMFI Scheme Name", "Match Confidence %", "Status"]
MIN_AUTO_CONFIDENCE = 55.0


def fetch(url, timeout=40):
    request = urllib.request.Request(url, headers={"User-Agent": "Mozilla/5.0 (WealthDashboard)"})
    with urllib.request.urlopen(request, timeout=timeout) as response:
        return response.read().decode("utf-8", errors="replace")


def load_cas_schemes():
    """Distinct scheme names from every CAS file, with the NAV implied by the
    CAS itself (Current Value / Units). The implied NAV is the ground truth
    used to validate AMFI matches - a wrongly matched fund shows up as a
    large implied-vs-live NAV gap.

    Schemes whose Current Value is zero in every CAS file (fully redeemed)
    are skipped entirely - no NAV or CAGR is fetched for them."""
    # CAS statements now live in MFC/CAS/ (moved 13-Jul-2026); fall back to
    # scanning MFC_DIR directly (minus the known non-CAS files) in case older
    # files are ever dropped at the top level again - same fallback app.py
    # uses for the same folder.
    cas_files = sorted(CAS_DIR.glob("*.xlsx")) if CAS_DIR.exists() else []
    if not cas_files:
        cas_files = [
            file_path
            for file_path in sorted(MFC_DIR.glob("*.xlsx"))
            if not file_path.name.startswith("~$") and file_path.name.lower() not in SUPPORT_FILES
        ]

    implied = {}
    for file_path in cas_files:
        if file_path.name.startswith("~$"):
            continue
        try:
            raw = pd.read_excel(file_path, sheet_name="Portfolio Details", header=None)
        except Exception:
            continue
        matches = raw.index[raw.iloc[:, 0].astype(str).str.strip().eq("Scheme Name")].tolist()
        if not matches:
            continue
        table = pd.read_excel(file_path, sheet_name="Portfolio Details", header=matches[0])
        table.columns = table.columns.astype(str).str.strip()
        if "Scheme Name" not in table:
            continue
        for _, row in table.iterrows():
            text = str(row.get("Scheme Name") or "").strip()
            if not text or text.lower() in ("total", "nan"):
                continue
            units = pd.to_numeric(row.get("Units"), errors="coerce")
            value = pd.to_numeric(row.get("Current Value"), errors="coerce")
            if pd.isna(value) or float(value) <= 0:
                continue  # fully redeemed holding - no live NAV needed
            nav = float(value) / float(units) if pd.notna(units) and float(units) > 0 else None
            if text not in implied or (implied[text] is None and nav is not None):
                implied[text] = nav
    return implied


def parse_navall(text):
    """Parse AMFI NAVAll.txt: Code;ISIN1;ISIN2;Scheme Name;NAV;Date."""
    schemes = []
    for line in text.splitlines():
        parts = line.split(";")
        if len(parts) < 6 or not parts[0].strip().isdigit():
            continue
        try:
            nav = float(parts[4])
        except ValueError:
            continue
        schemes.append({
            "code": parts[0].strip(),
            "name": parts[3].strip(),
            "nav": nav,
            "date": parts[5].strip(),
        })
    return schemes


def normalise(name):
    # Bracketed suffixes like "(Formerly known as ...)" describe an old name
    # and badly mislead fuzzy matching - drop them on both sides.
    text = re.sub(r"\([^)]*\)", " ", str(name or "")).lower().replace("&", " and ")
    text = re.sub(r"[^a-z0-9 ]", " ", text)
    return re.sub(r"\s+", " ", text).strip()


def token_key(name):
    return " ".join(sorted(normalise(name).split()))


def name_flags(name):
    text = normalise(name)
    is_direct = "direct" in text
    is_idcw = "idcw" in text or "dividend payout" in text or "dividend reinvest" in text or re.search(r"\bdividend\b", text) is not None
    # "Dividend Yield" is a fund type, not an IDCW option.
    if "dividend yield" in text:
        is_idcw = "idcw" in text
    return is_direct, is_idcw


NAV_TOLERANCE = 0.25  # live NAV must be within 25% of the CAS-implied NAV


def nav_ok(scheme_nav, implied_nav):
    if implied_nav is None or not implied_nav:
        return True  # nothing to validate against
    return abs(scheme_nav / implied_nav - 1) <= NAV_TOLERANCE


def best_match(cas_name, amfi_schemes, implied_nav=None):
    """Best AMFI candidate by name similarity, validated by implied NAV.

    Candidates must share the Direct/Regular and Growth/IDCW flags. When the
    CAS provides an implied NAV, only candidates whose live NAV is within
    NAV_TOLERANCE qualify; among them the closest NAV wins ties between
    similar names. Returns (scheme or None, ratio, validated flag).
    """
    cas_key = token_key(cas_name)
    cas_direct, cas_idcw = name_flags(cas_name)
    candidates = []
    for scheme in amfi_schemes:
        direct, idcw = name_flags(scheme["name"])
        if direct != cas_direct or idcw != cas_idcw:
            continue
        ratio = difflib.SequenceMatcher(None, cas_key, token_key(scheme["name"])).ratio()
        if ratio >= 0.5:
            candidates.append((scheme, ratio))
    if not candidates:
        return None, 0.0, False

    validated = [c for c in candidates if nav_ok(c[0]["nav"], implied_nav)]
    if validated:
        # Highest name similarity first; NAV closeness breaks near-ties.
        top_ratio = max(r for _, r in validated)
        near_top = [c for c in validated if c[1] >= top_ratio - 0.05]
        if implied_nav:
            near_top.sort(key=lambda c: abs(c[0]["nav"] / implied_nav - 1))
        scheme, ratio = near_top[0]
        return scheme, ratio, True
    # Name matched but no candidate passes the NAV check: report the best
    # name match for reference, flagged as not validated.
    scheme, ratio = max(candidates, key=lambda c: c[1])
    return scheme, ratio, False


def load_or_build_map(cas_schemes, amfi_schemes):
    """Create or refresh the scheme-code map.

    cas_schemes: {cas scheme name: implied NAV or None}.
    Rows with Status "Confirmed" are never touched. All other rows are
    re-validated on every run: if the mapped code's live NAV is not within
    NAV_TOLERANCE of the CAS-implied NAV, the row is re-matched (or marked
    Unmapped when no candidate passes), so bad auto-matches self-heal.
    """
    if MAP_FILE.exists():
        mapping = pd.read_excel(MAP_FILE)
        mapping.columns = mapping.columns.astype(str).str.strip()
        for column in MAP_COLUMNS:
            if column not in mapping:
                mapping[column] = None
        mapping = mapping[MAP_COLUMNS]
    else:
        mapping = pd.DataFrame(columns=MAP_COLUMNS)

    by_code = {scheme["code"]: scheme for scheme in amfi_schemes}
    rows = {str(row["Scheme Name"]).strip(): dict(row) for _, row in mapping.iterrows() if pd.notna(row["Scheme Name"])}
    changed = 0

    def matched_row(cas_name, implied_nav):
        scheme, ratio, validated = best_match(cas_name, amfi_schemes, implied_nav)
        confidence = round(ratio * 100, 1)
        if scheme and validated and confidence >= MIN_AUTO_CONFIDENCE:
            return {
                "Scheme Name": cas_name,
                "AMFI Code": scheme["code"],
                "AMFI Scheme Name": scheme["name"],
                "Match Confidence %": confidence,
                "Status": "Auto",
            }
        return {
            "Scheme Name": cas_name,
            "AMFI Code": None,
            "AMFI Scheme Name": scheme["name"] if scheme else None,
            "Match Confidence %": confidence if scheme else 0.0,
            "Status": "Unmapped (NAV check failed)" if scheme and not validated else "Unmapped",
        }

    for cas_name, implied_nav in cas_schemes.items():
        existing = rows.get(cas_name)
        if existing is not None:
            status = str(existing.get("Status") or "").strip().lower()
            if status.startswith("confirmed"):
                continue
            code = existing.get("AMFI Code")
            code = str(int(code)) if pd.notna(code) and str(code).strip() not in ("", "nan") else None
            if code and code in by_code and nav_ok(by_code[code]["nav"], implied_nav):
                continue  # existing mapping passes the NAV check
            replacement = matched_row(cas_name, implied_nav)
            if replacement["AMFI Code"] != code or replacement["Status"] != existing.get("Status"):
                if code and not replacement["AMFI Code"]:
                    print(f"  NAV check FAILED for existing mapping of '{cas_name}' -> now Unmapped, please review.")
                elif code:
                    print(f"  Re-matched '{cas_name}' (old code {code} failed the NAV check).")
                rows[cas_name] = replacement
                changed += 1
        else:
            rows[cas_name] = matched_row(cas_name, implied_nav)
            changed += 1

    mapping = pd.DataFrame(list(rows.values()), columns=MAP_COLUMNS)
    mapping = mapping.sort_values("Scheme Name").reset_index(drop=True)
    mapping.to_excel(MAP_FILE, index=False)
    return mapping, changed


def parse_history(payload_text):
    """mfapi.in history -> list of (date, nav), newest first."""
    data = json.loads(payload_text).get("data") or []
    history = []
    for row in data:
        try:
            history.append((datetime.strptime(row["date"], "%d-%m-%Y"), float(row["nav"])))
        except (KeyError, ValueError):
            continue
    return history


def load_nav_history_cache():
    """Existing NAV History.json, keyed by AMFI code -> [[date_iso, nav], ...]
    ascending by date. Missing/corrupt file just starts empty - it's a cache,
    not a source of truth."""
    if not MFC_NAV_HISTORY_FILE.exists():
        return {}
    try:
        with open(MFC_NAV_HISTORY_FILE, "r", encoding="utf-8") as handle:
            return json.load(handle)
    except Exception:
        return {}


def save_nav_history_cache(cache):
    MFC_NAV_HISTORY_FILE.parent.mkdir(parents=True, exist_ok=True)
    with open(MFC_NAV_HISTORY_FILE, "w", encoding="utf-8") as handle:
        json.dump(cache, handle)


def cagr_from_history(history, years, tolerance_days=25):
    """CAGR over `years` from newest NAV back; None if history is too short."""
    if len(history) < 2:
        return None
    latest_date, latest_nav = history[0]
    if latest_nav <= 0:
        return None
    target = latest_date - timedelta(days=round(years * 365.25))
    past = next(((d, n) for d, n in history if d <= target), None)
    if past is None:
        # History starts after the target date; not enough span.
        oldest_date, oldest_nav = history[-1]
        if (latest_date - oldest_date).days < years * 365.25 - tolerance_days:
            return None
        past = (oldest_date, oldest_nav)
    past_date, past_nav = past
    if past_nav <= 0:
        return None
    span_years = (latest_date - past_date).days / 365.25
    if span_years <= 0:
        return None
    return round((latest_nav / past_nav) ** (1 / span_years) - 1, 6)


def main():
    print("Reading scheme names from CAS files...")
    cas_schemes = load_cas_schemes()
    cas_names = set(cas_schemes)
    if not cas_names:
        print("No CAS scheme names found in the MFC folder. Nothing to do.")
        return 1
    print(f"  {len(cas_names)} distinct schemes with holdings (fully redeemed schemes skipped).")

    print("Downloading AMFI NAV list...")
    try:
        amfi_schemes = parse_navall(fetch(AMFI_URL))
    except Exception as error:
        print(f"  FAILED to download AMFI NAV list: {error}")
        print("  Check the internet connection and rerun. Existing Live NAV data is unchanged.")
        return 1
    print(f"  {len(amfi_schemes)} schemes in AMFI list.")

    mapping, changed_count = load_or_build_map(cas_schemes, amfi_schemes)
    if changed_count:
        print(f"  {changed_count} row(s) added/updated in {MAP_FILE.name} - review Auto/Unmapped rows; set Status to Confirmed for rows you have checked.")

    by_code = {scheme["code"]: scheme for scheme in amfi_schemes}
    results = []
    unmapped = []
    fetched_at = datetime.now().strftime("%d-%b-%Y %H:%M")
    nav_history_cache = load_nav_history_cache()
    history_updated = 0

    for _, row in mapping.iterrows():
        cas_name = str(row["Scheme Name"]).strip()
        if cas_name not in cas_names:
            continue
        code = row["AMFI Code"]
        code = str(int(code)) if pd.notna(code) and str(code).strip() not in ("", "nan") else None
        if not code or code not in by_code:
            unmapped.append(cas_name)
            continue
        amfi = by_code[code]
        implied_nav = cas_schemes.get(cas_name)
        if not nav_ok(amfi["nav"], implied_nav):
            print(f"  SKIPPED {cas_name}: live NAV {amfi['nav']:.2f} vs CAS-implied {implied_nav:.2f} differs > {NAV_TOLERANCE:.0%} - check the AMFI code.")
            unmapped.append(cas_name)
            continue

        cagr1 = cagr3 = cagr5 = None
        try:
            history = parse_history(fetch(MFAPI_URL.format(code=code), timeout=30))
            cagr1 = cagr_from_history(history, 1)
            cagr3 = cagr_from_history(history, 3)
            cagr5 = cagr_from_history(history, 5)
            if history:
                # Stored ascending (oldest first) - parse_history returns
                # newest-first, which is what cagr_from_history wants.
                nav_history_cache[code] = [
                    [when.strftime("%Y-%m-%d"), nav] for when, nav in reversed(history)
                ]
                history_updated += 1
            time.sleep(0.25)  # be polite to the free API
        except Exception as error:
            print(f"  History fetch failed for {cas_name}: {error}")

        results.append({
            "Scheme Name": cas_name,
            "AMFI Code": code,
            "AMFI Scheme Name": amfi["name"],
            "NAV": amfi["nav"],
            "NAV Date": amfi["date"],
            "CAGR 1Y": cagr1,
            "CAGR 3Y": cagr3,
            "CAGR 5Y": cagr5,
            "Fetched At": fetched_at,
        })
        print(f"  {cas_name[:60]:60s} NAV {amfi['nav']:>10.4f} ({amfi['date']})"
              + (f"  5Y {cagr5 * 100:.1f}%" if cagr5 is not None else ""))

    # Second pass: schemes with zero current holdings (fully redeemed) are
    # skipped above by design - no live NAV/CAGR is meaningful for them, and
    # nav_ok() has nothing to validate against. But the Portfolio Value Over
    # Time chart in app.py still needs their historical NAV series to price
    # the units that were held during the transaction log's window before
    # redemption (e.g. a liquid fund used as an STP source). Fetch history
    # only - skipping the live-NAV/CAGR/nav_ok work - for any scheme that's
    # already mapped to an AMFI code but not yet cached.
    redeemed_fetched = 0
    for _, row in mapping.iterrows():
        code = row["AMFI Code"]
        code = str(int(code)) if pd.notna(code) and str(code).strip() not in ("", "nan") else None
        if not code or code not in by_code or code in nav_history_cache:
            continue
        cas_name = str(row["Scheme Name"]).strip()
        if cas_name in cas_names:
            continue  # already handled in the main loop above
        try:
            history = parse_history(fetch(MFAPI_URL.format(code=code), timeout=30))
            if history:
                nav_history_cache[code] = [
                    [when.strftime("%Y-%m-%d"), nav] for when, nav in reversed(history)
                ]
                history_updated += 1
                redeemed_fetched += 1
                print(f"  {cas_name[:60]:60s} history cached (fully redeemed - no live NAV/CAGR needed)")
            time.sleep(0.25)
        except Exception as error:
            print(f"  History fetch failed for {cas_name}: {error}")
    if redeemed_fetched:
        print(f"  {redeemed_fetched} fully-redeemed scheme(s) also had NAV history cached, for Portfolio Value Over Time.")

    if not results:
        print("No schemes could be priced. Review the AMFI codes in the map file.")
        return 1

    pd.DataFrame(results).to_excel(LIVE_NAV_FILE, index=False)
    print(f"\nWrote {LIVE_NAV_FILE.name}: {len(results)} schemes priced, {len(unmapped)} unmapped.")
    if history_updated:
        save_nav_history_cache(nav_history_cache)
        print(f"Wrote {MFC_NAV_HISTORY_FILE.name}: NAV history cached for {len(nav_history_cache)} scheme(s) ({history_updated} refreshed this run).")
    if unmapped:
        print("Unmapped schemes (fill AMFI Code in the map file to include them):")
        for name in unmapped:
            print(f"  - {name}")
    print("Now run: python app.py  (or Update Dashboard.bat) to refresh the dashboards.")
    return 0


if __name__ == "__main__":
    sys.exit(main())
