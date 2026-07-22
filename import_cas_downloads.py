"""
Import freshly downloaded MF Central CAS files into the MFC folder.

You (or Claude driving Chrome) download each family member's Consolidated
Account Statement from https://app.mfcentral.com as Excel (Statement ->
Consolidated Account Statement -> Detailed -> Specific period 01/01/2023 to
today -> Download as Excel -> My Downloads -> Download). The files land in
your Downloads folder. This script then:

  1. Scans the source folder (default: your Windows Downloads) for CAS Excel
     files (identified by their内容 - a "Portfolio Details" sheet with a Name
     and PAN header - not by filename).
  2. For each person (matched by PAN), keeps the newest file.
  3. Copies it into the MFC folder as  cas_<FirstName>.xlsx.
  4. Deletes that person's previous CAS file(s) in MFC (matched by PAN), so
     every person always has exactly one full-history file - no double
     counting of holdings.

Only files whose PAN belongs to a known family member (i.e. already present in
the MFC folder, or listed in MF Central Accounts.json) are imported; unrelated
spreadsheets in Downloads are ignored.

Run:
    python import_cas_downloads.py                 # scan Downloads, import
    python import_cas_downloads.py --source "C:/path/to/folder"
    python import_cas_downloads.py --run           # then rebuild dashboards
    python import_cas_downloads.py --since-minutes 0   # ignore file age
"""

import argparse
import json
import os
import shutil
import subprocess
import sys
import time
import warnings
from pathlib import Path

import pandas as pd

from config import MFC_DIR, BASE_DIR

warnings.filterwarnings("ignore", message="Workbook contains no default style, apply openpyxl's default")

SUPPORT_FILES = {
    "demat holding list.xlsx",
    "mutual fund benchmarking index.xlsx",
    "scheme code map.xlsx",
    "live nav data.xlsx",
}
ACCOUNTS_FILE = BASE_DIR / "MF Central Accounts.json"


def default_downloads_dir():
    """Best guess at the user's Downloads folder, cross-platform."""
    candidates = [
        Path.home() / "Downloads",
        Path(os.environ.get("USERPROFILE", "")) / "Downloads" if os.environ.get("USERPROFILE") else None,
    ]
    for candidate in candidates:
        if candidate and candidate.exists():
            return candidate
    return Path.home()


def read_cas_identity(path):
    """Return {name, first, pan, to_date, to_ts} for a CAS Excel file, else None."""
    try:
        book = pd.ExcelFile(path)
    except Exception:
        return None
    if "Portfolio Details" not in book.sheet_names or "Transaction Details" not in book.sheet_names:
        return None
    try:
        head = pd.read_excel(path, sheet_name="Portfolio Details", header=None, nrows=10)
    except Exception:
        return None

    fields = {}
    for _, row in head.iterrows():
        key = str(row.iloc[0]).strip().lower() if len(row) else ""
        value = str(row.iloc[1]).strip() if len(row) > 1 else ""
        if key and value and value.lower() != "nan":
            fields[key] = value

    name = fields.get("name")
    pan = fields.get("pan")
    if not name or not pan:
        return None

    to_date = fields.get("to date", "")
    to_ts = pd.to_datetime(to_date, errors="coerce", dayfirst=True)
    return {
        "name": name,
        "first": name.split()[0],
        "pan": pan.upper(),
        "to_date": to_date,
        "to_ts": to_ts if pd.notna(to_ts) else pd.Timestamp.min,
    }


def index_existing_by_pan():
    """Map PAN -> list of existing CAS file paths already in the MFC folder."""
    index = {}
    for path in MFC_DIR.glob("*.xlsx"):
        if path.name.startswith("~$") or path.name.lower() in SUPPORT_FILES:
            continue
        identity = read_cas_identity(path)
        if identity:
            index.setdefault(identity["pan"], []).append(path)
    return index


def known_pans(existing_index):
    """PANs we recognise: those already in MFC plus any in the accounts file."""
    pans = set(existing_index)
    if ACCOUNTS_FILE.exists():
        try:
            data = json.loads(ACCOUNTS_FILE.read_text(encoding="utf-8"))
            for account in data.get("accounts", []):
                pan = str(account.get("pan", "")).strip().upper()
                if pan and pan != "FILL-ME":
                    pans.add(pan)
        except Exception:
            pass
    return pans


def main():
    parser = argparse.ArgumentParser(description="Import downloaded MF Central CAS files into the MFC folder.")
    parser.add_argument("--source", default=str(default_downloads_dir()), help="Folder to scan for downloaded CAS files.")
    parser.add_argument("--since-minutes", type=int, default=180, help="Only consider files modified within this many minutes (0 = any age).")
    parser.add_argument("--run", action="store_true", help="After importing, run update_mf_navs.py then app.py.")
    parser.add_argument("--allow-new", action="store_true", help="Import CAS files even if the PAN is not already known.")
    args = parser.parse_args()

    source = Path(args.source)
    if not source.exists():
        print(f"Source folder not found: {source}")
        return 1

    existing = index_existing_by_pan()
    recognised = known_pans(existing)
    print(f"Known family PANs: {len(recognised)}; scanning {source} ...")

    cutoff = time.time() - args.since_minutes * 60 if args.since_minutes else 0
    candidates = {}
    for path in source.glob("*.xls*"):
        if path.name.startswith("~$"):
            continue
        if cutoff and path.stat().st_mtime < cutoff:
            continue
        identity = read_cas_identity(path)
        if not identity:
            continue
        if not args.allow_new and identity["pan"] not in recognised:
            print(f"  Skipping {path.name}: PAN {identity['pan']} not a known family member (use --allow-new to force).")
            continue
        # Keep the newest file per PAN (by statement To Date, then file mtime).
        key = identity["pan"]
        prev = candidates.get(key)
        if prev is None or (identity["to_ts"], path.stat().st_mtime) > (prev[1]["to_ts"], prev[0].stat().st_mtime):
            candidates[key] = (path, identity)

    if not candidates:
        print("No new CAS files found to import.")
        print("Tip: download each member's CAS (Detailed, Specific period 01/01/2023 to today, as Excel) first.")
        return 0

    imported = []
    for pan, (path, identity) in candidates.items():
        target = MFC_DIR / f"cas_{identity['first']}.xlsx"
        # Copy the new file in first (validate by re-reading), then remove old ones.
        try:
            shutil.copy2(path, target)
        except Exception as error:
            print(f"  FAILED to copy {path.name} -> {target.name}: {error}")
            continue
        if read_cas_identity(target) is None:
            print(f"  Copied file did not validate as a CAS, skipping cleanup for {identity['first']}.")
            continue

        removed = []
        for old in existing.get(pan, []):
            if old.resolve() != target.resolve() and old.exists():
                try:
                    old.unlink()
                    removed.append(old.name)
                except Exception as error:
                    print(f"  Could not delete old file {old.name}: {error}")
        imported.append((identity, target.name, removed))
        span = f"{identity['to_date']}" if identity['to_date'] else ""
        print(f"  {identity['first']:8s} <- {path.name}  (as {target.name}, to {span})"
              + (f"; replaced {', '.join(removed)}" if removed else ""))

    print(f"\nImported {len(imported)} CAS file(s) into {MFC_DIR.name}.")

    if args.run:
        print("\nRefreshing NAVs and dashboards ...")
        subprocess.run([sys.executable, str(BASE_DIR / "update_mf_navs.py")])
        subprocess.run([sys.executable, str(BASE_DIR / "app.py")])
    else:
        print("Run 'python app.py' (or Update Dashboard.bat) to rebuild the dashboards.")
    return 0


if __name__ == "__main__":
    sys.exit(main())
