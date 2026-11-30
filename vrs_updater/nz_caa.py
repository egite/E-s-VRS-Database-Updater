"""
NZ CAA (New Zealand Civil Aviation Authority) aircraft register parser.

Downloads and parses the NZ CAA aircraft register CSV into a local SQLite database.
The CSV is a direct download (~945KB), no ZIP extraction needed.  It is kept in
the working folder as Aircraft-Register-for-website.csv (see NZ_CAA_CSV) and
used whenever the download is blocked.

CSV columns (mapped by header name):
  Model Category, Registration Mark, Registered on, Manufacturer, Model,
  Serial No., MCTOW (Kg), Owner Name, Owner Address, Mode S Code HEX,
  Mode S Code Binary, Flight manual no.
"""

import csv
import os
import sqlite3
from datetime import datetime
from .utils import title_case, download_file, safe_delete, ProgressReporter
from .config import Settings


BATCH_SIZE = 10000


NZ_CAA_REGISTER_PAGE = (
    "https://www.aviation.govt.nz/aircraft/aircraft-registration/"
    "aircraft-register-search/")

# Kept under the site's own file name, so a copy saved from a browser into
# the working folder is picked up as-is.  This file is never deleted: it is
# only ever replaced by a newer CSV, and it is what gets parsed whenever a
# new one can't be downloaded.
NZ_CAA_CSV = "Aircraft-Register-for-website.csv"
_LEGACY_CSV = "nz_caa_register.csv"


def _is_html(path: str) -> bool:
    with open(path, 'r', encoding='utf-8-sig', errors='replace') as f:
        return '<html' in f.read(512).lower()


def nz_caa_csv_path(settings: Settings) -> str:
    """Path of the kept register CSV, adopting a pre-rename copy if needed."""
    path = os.path.join(settings.work_dir, NZ_CAA_CSV)
    legacy = os.path.join(settings.work_dir, _LEGACY_CSV)
    if not os.path.exists(path) and os.path.exists(legacy):
        try:
            os.replace(legacy, path)
        except OSError:
            return legacy
    return path


def download_nz_caa(settings: Settings) -> bool:
    """Download the NZ CAA aircraft register CSV.

    aviation.govt.nz sits behind Imperva bot protection, which answers
    scripted requests with an HTML challenge page instead of the CSV.  The
    download therefore goes to a ``.part`` file and only replaces the kept
    CSV once a real CSV arrives; otherwise the CSV already in the folder
    (from an earlier download, or saved there by hand) is used.
    """
    dest = nz_caa_csv_path(settings)
    part = os.path.join(settings.work_dir, NZ_CAA_CSV + ".part")
    ok = download_file(settings.nz_caa_url, part, "Downloading NZ CAA register")
    blocked = False
    if ok:
        try:
            blocked = _is_html(part)
        except OSError as e:
            print(f"  ERROR: Could not read downloaded NZ CAA file: {e}")
            ok = False
    if ok and not blocked:
        os.replace(part, dest)
        size_kb = os.path.getsize(dest) / 1024
        print(f"  NZ CAA download complete ({size_kb:.0f} KB).")
        return True

    safe_delete(part)
    if blocked:
        print("  ERROR: NZ CAA download returned an HTML page (bot protection).")

    # Fall back to the CSV already in the folder, if there is one.
    try:
        have_kept = os.path.exists(dest) and not _is_html(dest)
    except OSError:
        have_kept = False
    if have_kept:
        size_kb = os.path.getsize(dest) / 1024
        saved = datetime.fromtimestamp(os.path.getmtime(dest)).strftime("%Y-%m-%d")
        print(f"  Using the NZ CAA CSV already in the folder "
              f"(saved {saved}, {size_kb:.0f} KB).")
        return True

    print("  Download the CSV from the NZ CAA aircraft register page in a")
    print(f"  browser ({NZ_CAA_REGISTER_PAGE}),")
    print(f"  save it as: {dest}")
    print("  and run the update again.")
    return False


def parse_nz_caa(settings: Settings) -> bool:
    """Parse NZ CAA aircraft register CSV into NZCAADatabase.sqb.

    Returns True on success.
    """
    csv_path = nz_caa_csv_path(settings)
    if not os.path.exists(csv_path):
        print("  NZ CAA CSV not found. Skipping.")
        return False

    # Count lines for progress
    with open(csv_path, 'r', encoding='utf-8-sig', errors='replace') as f:
        total_lines = sum(1 for _ in f)

    db_path = settings.nz_caa_db_path
    safe_delete(db_path)

    conn = sqlite3.connect(db_path)
    conn.execute("PRAGMA journal_mode=WAL")
    conn.execute("PRAGMA synchronous=OFF")
    conn.execute("""
        CREATE TABLE Aircraft (
            ICAO TEXT,
            Registration TEXT,
            Manufacturer TEXT,
            Model TEXT,
            Owner TEXT,
            Serial TEXT,
            YearBuilt TEXT
        )
    """)

    print("  Creating NZ CAA SQL database...")
    prog = ProgressReporter("NZ CAA")

    batch = []
    with open(csv_path, 'r', encoding='utf-8-sig', errors='replace') as f:
        reader = csv.reader(f)
        header = None
        line_num = 0
        for row in reader:
            line_num += 1
            if header is None:
                # Map column names to indices
                header = {col.strip(): i for i, col in enumerate(row)}
                continue

            prog.update(line_num, total_lines)

            if len(row) < 5:
                continue

            # Extract fields by column name, falling back gracefully
            icao = _col(row, header, "Mode S Code HEX", "").strip().upper()
            if not icao:
                continue

            reg_mark = _col(row, header, "Registration Mark", "").strip()
            if reg_mark and not reg_mark.upper().startswith("ZK-"):
                registration = "ZK-" + reg_mark
            else:
                registration = reg_mark

            manufacturer = _col(row, header, "Manufacturer", "").strip()
            manufacturer = title_case(manufacturer) if manufacturer else ""

            model = _col(row, header, "Model", "").strip()

            owner = _col(row, header, "Owner Name", "").strip()
            owner = title_case(owner) if owner else ""

            serial = _col(row, header, "Serial No.", "").strip()

            # NZ CAA CSV has "Registered on" date but no year-built field;
            # leave YearBuilt empty so it can be filled from other sources
            year_built = ""

            def _or_none(s):
                return s if s else None

            batch.append((
                icao,
                _or_none(registration),
                _or_none(manufacturer),
                _or_none(model),
                _or_none(owner),
                _or_none(serial),
                _or_none(year_built),
            ))

            if len(batch) >= BATCH_SIZE:
                conn.executemany(
                    "INSERT INTO Aircraft (ICAO, Registration, Manufacturer, Model, Owner, Serial, YearBuilt) VALUES (?,?,?,?,?,?,?)",
                    batch
                )
                conn.commit()
                batch.clear()

    if batch:
        conn.executemany(
            "INSERT INTO Aircraft (ICAO, Registration, Manufacturer, Model, Owner, Serial, YearBuilt) VALUES (?,?,?,?,?,?,?)",
            batch
        )
        conn.commit()

    conn.execute("CREATE INDEX IF NOT EXISTS idx_nzcaa_icao ON Aircraft(ICAO)")
    conn.commit()
    conn.close()
    prog.done()

    # The CSV is kept (see NZ_CAA_CSV).  Date the database by its data, not
    # by this rebuild: when the build fell back to an old CSV, a "now"
    # timestamp would make the database look fresh and stop the next builds
    # retrying the download.
    csv_mtime = os.path.getmtime(csv_path)
    os.utime(db_path, (csv_mtime, csv_mtime))

    print("  NZ CAA database creation complete.")
    return True


def _col(row, header, col_name, default=""):
    """Get a column value by name, with fallback."""
    idx = header.get(col_name)
    if idx is not None and idx < len(row):
        return row[idx]
    return default
