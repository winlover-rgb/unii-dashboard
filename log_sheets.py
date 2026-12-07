#!/usr/bin/env python3
"""Read the material (MAR) and work inspection (WIR) log workbooks into log_rows.json.

Run with:  python3 -I log_sheets.py PATH [PATH ...]

Each PATH is one log workbook (.xlsx or .xlsm). The workbook is opened read only (no macros
run). Every sheet is read by its header names, not by position: the header row is the first
row that has the "Reference" heading (row 3 in the MAR log, row 2 or 7 in the others). Rows whose
reference is a card reference of a logged type (LOG_TYPES) are kept; blank rows and other rows
are skipped. The logs are: MAR (material approvals), WIR (work inspection requests), MIR (material
inspection requests), RFA, RFI, SHD (shop drawings), ASB (as built) and DOC (documents, including
the JLL sheet).

The document register (sources/register-04.xlsx, sheet "Download (3)") is read as well, on
every run, from the file in the sources folder next to this script. It has no header on top:
its header row is found by name anywhere on the sheet, and only rows whose record number is a
CS-xxxxx number are kept. Register rows are marked "source": "register" in log_rows.json and
refresh.py uses them only for the record number and for references that have no other log row.

Writes log_rows.json next to this file: one entry per log row with the record number, the
reference (cleaned, revision kept when the log has one), revision, title, manufacture,
discipline, received and sent dates (YYYY-MM-DD or ""), duration, code, status and the
sheet it came from. The discipline and manufacture are kept here; refresh.py only shows
them on the material table.
"""
import datetime
import json
import os
import re
import sys

import openpyxl

HERE = os.path.dirname(os.path.abspath(__file__))
OUT = os.path.join(HERE, "log_rows.json")
# The document register copy (read only), read on every run in addition to the PATH arguments.
REGISTER_SOURCES = [os.path.join(HERE, "sources", "register-04.xlsx")]
REGISTER_SHEET = "Download (3)"
REGISTER_RECORD = re.compile(r"CS-\d{5}")

# Reference on a log row: the revision is optional (WIR logs leave it out).
REF = re.compile(r"CG-PK31A-INN-[A-Z0-9-]*?\d{5}(?:-\d{2})?(?!\d)")
LOG_TYPES = {"MAR", "WIR", "MIR", "RFA", "RFI", "SHD", "ASB", "DOC"}

# Header names (upper case, spaces collapsed) for each field, in the order tried.
HEADERS = {
    # "0" is the first heading of the DOC Uni sheet, where the numbers 1, 2, ... sit.
    "record": ["RECORD NUMBER", "NO.", "0"],
    "reference": ["REFERENCE NUMBER", "REF.", "REF"],
    "revision": ["REVISION NO.", "REV."],
    "title": ["TITLE", "SUBJECT"],
    "manufacture": ["MANUFACTURE"],
    "discipline": ["DISCIPLINE"],
    "trade": ["TRADE"],
    # "RECIVED DATE" (ASB), "CREATION DA" (RFI) are the headings as written in those logs.
    "received": ["RECEIVED DATE", "RECEIVE DATE", "RECIVED DATE", "CREATION DA", "CREATION DATE"],
    "sent": ["SENT DATE", "SENT DAT", "SEND DATE", "DATE SENT", "REPLY DATE"],
    "duration": ["DURATION"],
    "code": ["CODE", "C0DE"],
    "status": ["STATUS"],
}


def norm(text):
    return " ".join(str(text or "").replace("\xa0", " ").split()).upper()


def clean_ref(raw):
    m = REF.search(str(raw or "").strip())
    return m.group(0) if m else ""


def iso_date(value):
    """A cell as YYYY-MM-DD. Real dates and dd/mm/yyyy text are both read; anything else is ''."""
    if isinstance(value, datetime.datetime):
        return value.date().isoformat()
    if isinstance(value, datetime.date):
        return value.isoformat()
    text = str(value or "").strip()
    m = re.fullmatch(r"(\d{1,2})[/-](\d{1,2})[/-](\d{4})", text)
    if m:
        try:
            return datetime.date(int(m.group(3)), int(m.group(2)), int(m.group(1))).isoformat()
        except ValueError:
            return ""
    return ""


def text_of(value):
    if value is None:
        return ""
    if isinstance(value, float) and value.is_integer():
        value = int(value)
    return " ".join(str(value).replace("\xa0", " ").split())


def find_header(rows):
    """(row index, {field: column index}) for the header row of one sheet, or None.

    The header row has the reference heading and either a status or a title heading (the
    ASB log has no status column).
    """
    for i, row in enumerate(rows[:20]):
        names = [norm(c) for c in row]
        if not any(opt in names for opt in HEADERS["reference"]):
            continue
        if "STATUS" not in names and not any(opt in names for opt in HEADERS["title"]):
            continue
        cols = {}
        for field, options in HEADERS.items():
            for opt in options:
                if opt in names:
                    cols[field] = names.index(opt)
                    break
        return i, cols
    return None


def read_book(path):
    wb = openpyxl.load_workbook(path, read_only=True, data_only=True)
    out, notes = [], []
    for ws in wb.worksheets:
        rows = [list(r) for r in ws.iter_rows(values_only=True)]
        found = find_header(rows)
        if not found:
            notes.append(f"{ws.title}: no reference header, skipped")
            continue
        hi, cols = found
        if "title" not in cols and "trade" in cols:
            # The DOC Uni sheet has the subject itself as the heading of the column after Trade.
            cols["title"] = cols["trade"] + 1
            notes.append(f"{ws.title}: title is the column after Trade")
        elif "title" not in cols and "revision" in cols:
            # The Mech sheet has the subject itself as the heading of the column after Rev.
            cols["title"] = cols["revision"] + 1
            notes.append(f"{ws.title}: title is the column after Rev.")
        if "reference" not in cols or "title" not in cols:
            notes.append(f"{ws.title}: reference or title column missing, skipped")
            continue
        kept = 0
        for row in rows[hi + 1:]:
            def cell(field):
                c = cols.get(field)
                if c is None or c >= len(row):
                    return None
                return row[c]
            raw_ref = cell("reference")
            ref = clean_ref(raw_ref)
            if not ref or ref.split("-")[4] not in LOG_TYPES:
                continue
            kept += 1
            out.append({
                "ref": ref,
                "type": ref.split("-")[4],
                "sheet": ws.title,
                "record": text_of(cell("record")),
                "revision": text_of(cell("revision")),
                "title": text_of(cell("title")),
                "manufacture": text_of(cell("manufacture")),
                "discipline": text_of(cell("discipline")),
                "received": iso_date(cell("received")),
                "sent": iso_date(cell("sent")),
                "duration": text_of(cell("duration")),
                "code": text_of(cell("code")),
                "status": text_of(cell("status")),
                "has": sorted(cols),
            })
        notes.append(f"{ws.title}: {kept} rows")
    wb.close()
    return out, notes


def register_date(value):
    """A register creation date as YYYY-MM-DD: a real date, or the date part of 'dd/mm/yyyy hh:mm PM'."""
    if isinstance(value, (datetime.datetime, datetime.date)):
        return iso_date(value)
    m = re.match(r"\s*(\d{1,2})/(\d{1,2})/(\d{4})", str(value or ""))
    if not m:
        return ""
    return iso_date(f"{m.group(1)}/{m.group(2)}/{m.group(3)}")


def read_register(path):
    """Rows of the document register sheet, one per CS record number. Read only, no macros.

    The header row is found by its names ("Record Number", "Reference Number", ...) anywhere on
    the sheet. Rows without a CS record number, or whose reference is not a logged type, are
    skipped and counted in the notes.
    """
    wb = openpyxl.load_workbook(path, read_only=True, data_only=True)
    if REGISTER_SHEET not in wb.sheetnames:
        wb.close()
        return [], [f"{REGISTER_SHEET}: sheet not found"]
    rows = [list(r) for r in wb[REGISTER_SHEET].iter_rows(values_only=True)]
    wb.close()
    cols = None
    for row in rows:
        names = [norm(c) for c in row]
        if "RECORD NUMBER" in names and any(opt in names for opt in HEADERS["reference"]):
            cols = {}
            for field, options in HEADERS.items():
                for opt in options:
                    if opt in names:
                        cols[field] = names.index(opt)
                        break
            break
    if cols is None or "record" not in cols or "reference" not in cols:
        return [], [f"{REGISTER_SHEET}: no header row found, skipped"]
    if "title" not in cols:
        return [], [f"{REGISTER_SHEET}: no title column, skipped"]

    def cell(row, field):
        c = cols.get(field)
        if c is None or c >= len(row):
            return None
        return row[c]

    out, unusable = [], 0
    for row in rows:
        record = text_of(cell(row, "record"))
        if not REGISTER_RECORD.fullmatch(record):
            continue
        ref = clean_ref(cell(row, "reference"))
        if not ref:
            unusable += 1
            continue
        if ref.split("-")[4] not in LOG_TYPES:
            continue
        out.append({
            "ref": ref,
            "type": ref.split("-")[4],
            "sheet": REGISTER_SHEET,
            "source": "register",
            "record": record,
            "revision": "",
            "title": text_of(cell(row, "title")),
            "manufacture": "",
            "discipline": text_of(cell(row, "discipline")),
            "received": register_date(cell(row, "received")),
            "sent": "",
            "duration": "",
            "code": "",
            "status": text_of(cell(row, "status")),
            "has": sorted(cols),
        })
    notes = [f"{REGISTER_SHEET}: {len(out)} rows"]
    if unusable:
        notes.append(f"{unusable} CS rows with no readable reference, skipped")
    return out, notes


def main(paths):
    if not paths:
        raise SystemExit("Give at least one log workbook path.")
    entries, sources = [], []
    for path in paths:
        if not os.path.isfile(path):
            raise SystemExit(f"Not a file: {os.path.basename(path)}")
        rows, notes = read_book(path)
        entries.extend(rows)
        sources.append({"book": os.path.basename(path), "sheets": notes})
    for path in REGISTER_SOURCES:
        if not os.path.isfile(path):
            raise SystemExit("The document register copy is missing from the sources folder.")
        rows, notes = read_register(path)
        entries.extend(rows)
        sources.append({"book": os.path.basename(path), "sheets": notes})
    data = {"sources": sources, "rows": entries}
    tmp = OUT + ".tmp"
    with open(tmp, "w", encoding="utf-8") as fh:
        json.dump(data, fh, ensure_ascii=False, separators=(",", ":"))
        fh.write("\n")
    os.replace(tmp, OUT)
    by_type = {}
    for e in entries:
        by_type[e["type"]] = by_type.get(e["type"], 0) + 1
    print(f"Log rows written: {len(entries)} ({', '.join(f'{k} {v}' for k, v in sorted(by_type.items()))})")
    for s in sources:
        print(f"{s['book']}: " + "; ".join(s["sheets"]))
    return 0


if __name__ == "__main__":
    sys.exit(main(sys.argv[1:]))
