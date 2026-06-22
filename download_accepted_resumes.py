"""
Downloads all 'Accepted' resumes listed in the placement dashboard Excel file
and zips them into a single archive.

Usage:
    pip install pandas openpyxl requests
    python download_accepted_resumes.py "Resume_Dashboard_-_Intern_2025-26_Phase_1.xlsx"
"""

import sys
import re
import time
import zipfile
from pathlib import Path
from concurrent.futures import ThreadPoolExecutor, as_completed

import pandas as pd
import requests

EXCEL_PATH = sys.argv[1] if len(sys.argv) > 1 else "Resumes Y21.xlsx"
STATUS_COLUMN = "Verification Status"
STATUS_VALUE = "Accepted"
LINK_COLUMN = "Resume Link"
NAME_COLUMN = "Student Name"
ID_COLUMN = "Resume ID"

OUTPUT_DIR = Path("accepted_resumes_Y21")
ZIP_PATH = Path("accepted_resumes_Y21.zip")
MAX_WORKERS = 6          # concurrent downloads - keep modest, be polite to the server
TIMEOUT = 30             # seconds per request
RETRIES = 3
RETRY_DELAY = 2          # seconds


def safe_filename(name: str, resume_id, url: str) -> str:
    base = re.sub(r"[^A-Za-z0-9_-]+", "_", str(name)).strip("_")
    ext = Path(url).suffix or ".pdf"
    return f"{resume_id}_{base}{ext}"


def download_one(row) -> tuple[bool, str]:
    url = row[LINK_COLUMN]
    fname = safe_filename(row[NAME_COLUMN], row[ID_COLUMN], url)
    out_path = OUTPUT_DIR / fname

    if out_path.exists() and out_path.stat().st_size > 0:
        return True, fname  # already downloaded, skip

    for attempt in range(1, RETRIES + 1):
        try:
            resp = requests.get(url, timeout=TIMEOUT)
            resp.raise_for_status()
            out_path.write_bytes(resp.content)
            return True, fname
        except Exception as e:
            if attempt == RETRIES:
                return False, f"{fname} -> FAILED: {e}"
            time.sleep(RETRY_DELAY)


def main():
    df = pd.read_excel(EXCEL_PATH)
    accepted = df[df[STATUS_COLUMN] == STATUS_VALUE].dropna(subset=[LINK_COLUMN])
    rows = accepted.to_dict("records")
    print(f"Found {len(rows)} accepted resumes. Starting download...")

    OUTPUT_DIR.mkdir(exist_ok=True)

    successes, failures = 0, []
    with ThreadPoolExecutor(max_workers=MAX_WORKERS) as pool:
        futures = {pool.submit(download_one, row): row for row in rows}
        for i, future in enumerate(as_completed(futures), 1):
            ok, info = future.result()
            if ok:
                successes += 1
            else:
                failures.append(info)
            if i % 100 == 0 or i == len(rows):
                print(f"  {i}/{len(rows)} processed...")

    print(f"\nDone. {successes} downloaded successfully, {len(failures)} failed.")
    if failures:
        Path("failed_downloads.txt").write_text("\n".join(failures), encoding="utf-8")
        print("See failed_downloads.txt for details.")

    print(f"Zipping into {ZIP_PATH} ...")
    with zipfile.ZipFile(ZIP_PATH, "w", zipfile.ZIP_DEFLATED) as zf:
        for f in OUTPUT_DIR.iterdir():
            zf.write(f, arcname=f.name)
    print(f"All set: {ZIP_PATH.resolve()}")


if __name__ == "__main__":
    main()
