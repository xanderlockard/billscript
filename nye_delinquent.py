#!/usr/bin/env python3
"""
Build a spreadsheet of Nye County, NV delinquent-tax parcels.

Source 1 - Nye County Treasurer's 2026 Delinquent Tax List
    https://www.nyecountynv.gov/DocumentCenter/View/51024/2026-Delinquent-Tax-List-Nye-County-
    Gives: APN, Assessed Owner (plus tax / P&I / fees / total, which we keep).
    NOTE: the DocumentCenter "View" endpoint serves an HTML rendition of the
    Treasurer's spreadsheet, not a PDF, so we parse the HTML tables directly.

Source 2 - the ArcGIS feature service behind the Sidwell "Portico" parcel viewer
    https://portico.sidwellco.com/portal/apps/experiencebuilder/experience/?id=97ac158a96c44fdca6e2fde93c109087
    The viewer's app config points at this public layer:
    https://services.arcgis.com/4YineAQdtmx0tv46/arcgis/rest/services/Parcel_Nye/FeatureServer/0
    Gives: phys_addr (situs address) and py_mapped_acres (acreage), keyed by
    PARCELID, which is the same dashed APN format the Treasurer's list uses.

Rather than one HTTP request per APN, APNs are batched into
`PARCELID IN (...)` queries, so ~3,500 parcels take ~25 requests.

Usage:
    python nye_delinquent.py                  # writes nye_delinquent_2026.xlsx + .csv
    python nye_delinquent.py --out report     # custom output basename
    python nye_delinquent.py --limit 50       # quick smoke test
    python nye_delinquent.py --refresh        # re-download the list (ignore cache)
"""

from __future__ import annotations

import argparse
import csv
import html
import re
import sys
import time
from concurrent.futures import ThreadPoolExecutor
from dataclasses import dataclass, field
from html.parser import HTMLParser
from pathlib import Path

import requests

# --------------------------------------------------------------------------- #
# Configuration
# --------------------------------------------------------------------------- #

LIST_URL = (
    "https://www.nyecountynv.gov/DocumentCenter/View/51024/"
    "2026-Delinquent-Tax-List-Nye-County-"
)

PARCEL_LAYER = (
    "https://services.arcgis.com/4YineAQdtmx0tv46/arcgis/rest/services/"
    "Parcel_Nye/FeatureServer/0"
)

# Fields to pull back from the parcel layer. `phys_addr` and `py_mapped_acres`
# are the two the Sidwell viewer itself displays for address and acreage.
OUT_FIELDS = (
    "PARCELID,PIN,assess_name,phys_addr,py_mapped_acres,"
    "Address,address1,mcity,mzip,py_use_code,net_assessed_value"
)

# The layer's maxRecordCount is 2000; 150 APNs per request keeps the POST body
# small and leaves plenty of headroom.
CHUNK_SIZE = 150
MAX_WORKERS = 6
REQUEST_TIMEOUT = 90
MAX_RETRIES = 4

USER_AGENT = "Mozilla/5.0 (compatible; nye-delinquent-report/1.0)"

APN_RE = re.compile(r"^\d{3}-\d{3}-\d{2}$")

# Section banners in the Treasurer's list, in the order they appear.
SECTION_RE = re.compile(
    r"(FIRST|SECOND|THIRD)\s+YEAR\s+DELINQUENCIES", re.IGNORECASE
)


# --------------------------------------------------------------------------- #
# Step 1 - fetch and parse the Treasurer's delinquent list
# --------------------------------------------------------------------------- #


@dataclass
class Delinquency:
    """One row from the Treasurer's list."""

    apn: str
    owner: str
    tax: str
    penalty_interest: str
    fees: str
    del_uns: str
    total: str
    section: str

    # Filled in from the parcel layer.
    address: str = ""
    acreage: object = ""
    gis_owner: str = ""
    mailing_address: str = ""
    match: str = "not found"


class DelinquentListParser(HTMLParser):
    """
    Walks the HTML rendition in document order, collecting table rows and
    tracking which delinquency-year section each row falls under.

    The document is uniform: every data row is a 7-cell <tr> whose first cell
    is a dashed APN. Header rows repeat on every page and are skipped.
    """

    def __init__(self) -> None:
        super().__init__(convert_charrefs=True)
        self.rows: list[Delinquency] = []
        self.section = ""
        self._cells: list[str] | None = None
        self._buf: list[str] = []
        self._in_cell = False

    # -- tag handling ------------------------------------------------------- #

    def handle_starttag(self, tag: str, attrs) -> None:
        if tag == "tr":
            self._cells = []
        elif tag in ("td", "th"):
            self._in_cell = True
            self._buf = []

    def handle_endtag(self, tag: str) -> None:
        if tag in ("td", "th"):
            if self._cells is not None:
                self._cells.append(" ".join("".join(self._buf).split()))
            self._in_cell = False
            self._buf = []
        elif tag == "tr":
            if self._cells:
                self._finish_row(self._cells)
            self._cells = None

    def handle_data(self, data: str) -> None:
        if self._in_cell:
            self._buf.append(data)
        # Section banners appear both as <h2> headings and as a full-width
        # <td> inside a table; catching them here covers both.
        found = SECTION_RE.search(data)
        if found:
            self.section = f"{found.group(1).title()} Year"

    # -- row assembly ------------------------------------------------------- #

    def _finish_row(self, cells: list[str]) -> None:
        # A section banner inside a table cell updates state, nothing more.
        for cell in cells:
            found = SECTION_RE.search(cell)
            if found:
                self.section = f"{found.group(1).title()} Year"
                return

        if len(cells) < 7:
            return

        apn = cells[0].strip()
        if not APN_RE.match(apn):
            return  # repeated column headers and stray rows

        self.rows.append(
            Delinquency(
                apn=apn,
                owner=cells[1].strip(),
                tax=cells[2].strip(),
                penalty_interest=cells[3].strip(),
                fees=cells[4].strip(),
                del_uns=cells[5].strip(),
                total=cells[6].strip(),
                section=self.section,
            )
        )


def fetch_list(cache: Path, refresh: bool = False) -> str:
    """Download the delinquent list, caching it next to the script."""
    if cache.exists() and not refresh:
        print(f"[list] using cached copy: {cache} ({cache.stat().st_size:,} bytes)")
        return cache.read_text(encoding="utf-8", errors="replace")

    print(f"[list] downloading {LIST_URL}")
    resp = requests.get(
        LIST_URL, headers={"User-Agent": USER_AGENT}, timeout=REQUEST_TIMEOUT
    )
    resp.raise_for_status()
    text = resp.text
    cache.write_text(text, encoding="utf-8")
    print(f"[list] saved {len(text):,} bytes to {cache}")
    return text


def parse_list(document: str) -> list[Delinquency]:
    parser = DelinquentListParser()
    parser.feed(document)
    parser.close()

    rows = parser.rows
    if not rows:
        raise SystemExit(
            "No delinquency rows parsed - the county may have changed the "
            "document format. Re-run with --refresh, or inspect the cached file."
        )

    # The Treasurer's list should not repeat an APN; warn rather than drop, so
    # nothing disappears silently.
    seen: dict[str, int] = {}
    for row in rows:
        seen[row.apn] = seen.get(row.apn, 0) + 1
    dupes = {a: n for a, n in seen.items() if n > 1}
    if dupes:
        print(f"[list] note: {len(dupes)} APN(s) appear more than once, e.g. "
              f"{list(dupes)[:5]}")

    by_section: dict[str, int] = {}
    for row in rows:
        by_section[row.section] = by_section.get(row.section, 0) + 1
    summary = ", ".join(f"{k or 'unlabeled'}: {v}" for k, v in by_section.items())
    print(f"[list] parsed {len(rows):,} rows ({summary})")
    return rows


# --------------------------------------------------------------------------- #
# Step 2 - look up address + acreage on the Sidwell / ArcGIS parcel layer
# --------------------------------------------------------------------------- #


def _post_query(session: requests.Session, where: str) -> list[dict]:
    """POST a query to the parcel layer, retrying on transport/server errors."""
    payload = {
        "where": where,
        "outFields": OUT_FIELDS,
        "returnGeometry": "false",
        "f": "json",
    }

    last_error = ""
    for attempt in range(1, MAX_RETRIES + 1):
        try:
            resp = session.post(
                f"{PARCEL_LAYER}/query", data=payload, timeout=REQUEST_TIMEOUT
            )
            resp.raise_for_status()
            data = resp.json()

            if "error" in data:
                last_error = str(data["error"].get("message", data["error"]))
            else:
                if data.get("exceededTransferLimit"):
                    print("[gis] warning: transfer limit hit - lower CHUNK_SIZE")
                return data.get("features", [])
        except (requests.RequestException, ValueError) as exc:
            last_error = str(exc)

        if attempt < MAX_RETRIES:
            backoff = 2 ** attempt
            print(f"[gis] retry {attempt}/{MAX_RETRIES - 1} in {backoff}s ({last_error})")
            time.sleep(backoff)

    print(f"[gis] giving up on a chunk: {last_error}")
    return []


def _chunks(items: list[str], size: int):
    for i in range(0, len(items), size):
        yield items[i : i + size]


def _in_clause(field_name: str, values: list[str]) -> str:
    # APNs are digits and dashes only, but escape quotes anyway so a malformed
    # value can never break the WHERE clause.
    quoted = ",".join("'" + v.replace("'", "''") + "'" for v in values)
    return f"{field_name} IN ({quoted})"


def fetch_parcels(apns: list[str]) -> dict[str, dict]:
    """
    Return {APN: attributes} for every APN found on the parcel layer.

    Queries by PARCELID (dashed) first, then retries any misses by PIN
    (undashed), which catches parcels whose PARCELID is formatted differently.
    """
    session = requests.Session()
    session.headers.update({"User-Agent": USER_AGENT})

    found: dict[str, dict] = {}

    def run(field_name: str, values: list[str], key_fn) -> None:
        batches = list(_chunks(values, CHUNK_SIZE))
        print(f"[gis] querying {len(values):,} APNs by {field_name} "
              f"in {len(batches)} batch(es)")
        done = 0
        with ThreadPoolExecutor(max_workers=MAX_WORKERS) as pool:
            jobs = [
                pool.submit(_post_query, session, _in_clause(field_name, b))
                for b in batches
            ]
            for job in jobs:
                for feature in job.result():
                    attrs = feature.get("attributes", {})
                    key = key_fn(attrs)
                    if key and key not in found:
                        found[key] = attrs
                done += 1
                print(f"\r[gis]   {done}/{len(batches)} batches", end="", flush=True)
        print()

    run("PARCELID", apns, lambda a: (a.get("PARCELID") or "").strip())

    missing = [a for a in apns if a not in found]
    if missing:
        # PIN is the same APN without dashes.
        pin_to_apn = {a.replace("-", ""): a for a in missing}
        run("PIN", sorted(pin_to_apn), lambda a: pin_to_apn.get((a.get("PIN") or "").strip()))

    print(f"[gis] matched {len(found):,} of {len(apns):,} APNs")
    return found


def _clean(value) -> str:
    if value is None:
        return ""
    return html.unescape(str(value)).strip()


def merge(rows: list[Delinquency], parcels: dict[str, dict]) -> None:
    """Copy address / acreage / GIS owner onto each delinquency row."""
    for row in rows:
        attrs = parcels.get(row.apn)
        if not attrs:
            continue

        row.address = _clean(attrs.get("phys_addr"))
        acres = attrs.get("py_mapped_acres")
        row.acreage = round(float(acres), 4) if acres is not None else ""
        row.gis_owner = _clean(attrs.get("assess_name"))

        mailing = " ".join(
            p for p in (
                _clean(attrs.get("address1")),
                _clean(attrs.get("mcity")),
                _clean(attrs.get("mzip")),
            ) if p
        )
        row.mailing_address = mailing or _clean(attrs.get("Address"))

        if row.address and row.acreage != "":
            row.match = "matched"
        elif row.address or row.acreage != "":
            row.match = "partial"
        else:
            row.match = "parcel found, no address/acreage"


# --------------------------------------------------------------------------- #
# Step 3 - write the spreadsheet
# --------------------------------------------------------------------------- #

COLUMNS = [
    ("APN", "apn", 14),
    ("Assessed Owner", "owner", 38),
    ("Address", "address", 32),
    ("Acreage", "acreage", 10),
    ("Delinquency", "section", 13),
    ("Tax", "tax", 11),
    ("P&I", "penalty_interest", 10),
    ("Fees", "fees", 9),
    ("Del Uns", "del_uns", 10),
    ("Total", "total", 12),
    ("Owner (GIS)", "gis_owner", 38),
    ("Mailing Address", "mailing_address", 44),
    ("Match", "match", 12),
]


def _money(text: str):
    """Turn '1,234.56' into a float so Excel can sum the column."""
    try:
        return float(str(text).replace(",", "").replace("$", ""))
    except (TypeError, ValueError):
        return text


MONEY_FIELDS = {"tax", "penalty_interest", "fees", "del_uns", "total"}


def write_csv(rows: list[Delinquency], path: Path) -> None:
    with path.open("w", newline="", encoding="utf-8-sig") as handle:
        writer = csv.writer(handle)
        writer.writerow([label for label, _, _ in COLUMNS])
        for row in rows:
            writer.writerow([getattr(row, attr) for _, attr, _ in COLUMNS])
    print(f"[out] wrote {path}")


def write_xlsx(rows: list[Delinquency], path: Path) -> None:
    try:
        from openpyxl import Workbook
        from openpyxl.styles import Alignment, Font, PatternFill
        from openpyxl.utils import get_column_letter
    except ImportError:
        print("[out] openpyxl not installed - skipping .xlsx (pip install openpyxl)")
        return

    book = Workbook()
    sheet = book.active
    sheet.title = "Delinquent 2026"

    header_font = Font(bold=True, color="FFFFFF")
    header_fill = PatternFill("solid", fgColor="1F4E78")
    for col, (label, _, width) in enumerate(COLUMNS, start=1):
        cell = sheet.cell(row=1, column=col, value=label)
        cell.font = header_font
        cell.fill = header_fill
        cell.alignment = Alignment(horizontal="center", vertical="center")
        sheet.column_dimensions[get_column_letter(col)].width = width

    for r, row in enumerate(rows, start=2):
        for c, (_, attr, _) in enumerate(COLUMNS, start=1):
            value = getattr(row, attr)
            if attr in MONEY_FIELDS:
                value = _money(value)
            cell = sheet.cell(row=r, column=c, value=value)
            if attr in MONEY_FIELDS and isinstance(value, float):
                cell.number_format = "#,##0.00"
            elif attr == "acreage" and isinstance(value, float):
                cell.number_format = "#,##0.000"

    sheet.freeze_panes = "A2"
    sheet.auto_filter.ref = f"A1:{get_column_letter(len(COLUMNS))}{len(rows) + 1}"

    book.save(path)
    print(f"[out] wrote {path}")


# --------------------------------------------------------------------------- #
# Entry point
# --------------------------------------------------------------------------- #


def main(argv: list[str] | None = None) -> int:
    ap = argparse.ArgumentParser(
        description="Nye County delinquent tax list + parcel address/acreage."
    )
    ap.add_argument("--out", default="nye_delinquent_2026",
                    help="output basename (default: nye_delinquent_2026)")
    ap.add_argument("--limit", type=int,
                    help="only process the first N delinquency rows (testing)")
    ap.add_argument("--refresh", action="store_true",
                    help="re-download the list instead of using the cached copy")
    ap.add_argument("--cache", default="delinquent_list.html",
                    help="path for the cached list (default: delinquent_list.html)")
    ap.add_argument("--csv-only", action="store_true", help="skip the .xlsx")
    args = ap.parse_args(argv)

    document = fetch_list(Path(args.cache), refresh=args.refresh)
    rows = parse_list(document)

    if args.limit:
        rows = rows[: args.limit]
        print(f"[list] limited to {len(rows)} rows")

    apns = sorted({row.apn for row in rows})
    parcels = fetch_parcels(apns)
    merge(rows, parcels)

    unmatched = [row for row in rows if row.match == "not found"]
    if unmatched:
        print(f"[gis] {len(unmatched)} row(s) had no parcel record, e.g. "
              f"{[row.apn for row in unmatched[:5]]}")

    base = Path(args.out)
    write_csv(rows, base.with_suffix(".csv"))
    if not args.csv_only:
        write_xlsx(rows, base.with_suffix(".xlsx"))

    matched = sum(1 for row in rows if row.match == "matched")
    print(f"[done] {len(rows):,} rows | {matched:,} with address + acreage "
          f"| {len(rows) - matched:,} incomplete")
    return 0


if __name__ == "__main__":
    sys.exit(main())
