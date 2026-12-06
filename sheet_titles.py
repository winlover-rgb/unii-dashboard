#!/usr/bin/env python3
"""Build sheet_titles.json from the document register sheets (CSV exports).

Run with:  python3 -I sheet_titles.py PATH:REF_COL:TITLE_COL [PATH:REF_COL:TITLE_COL ...]

Each argument is one sheet export and the 0-based column positions of its
reference and title columns. The header row is checked first: the column at
each position must have the expected header name, and the creation date column
is found by its header name. Reads the sheets only.

Keeps rows whose reference is a CAIRO GATE document number (the reference is
cleaned to CG-PK31A-INN-...-NNNNN-RR; any junk after the number is dropped) of
the types in TYPES, and writes {reference: {title, type, created, sheet}} next to
this file. When one reference appears on more than one row, the row with the
latest creation date wins; rows that give different titles are listed as
conflicting duplicates.
refresh.py reads sheet_titles.json. A card takes the exact reference when the
sheet has it; otherwise it takes the row with the same number and any revision.
"""
import csv
import datetime
import json
import os
import re
import sys

HERE = os.path.dirname(os.path.abspath(__file__))
OUT = os.path.join(HERE, "sheet_titles.json")
TYPES = {"DOC", "MAR", "SHD", "RFA", "ASB", "MIR", "WIR", "RFI", "CPR", "SNA", "RFC"}
REF = re.compile(r"CG-PK31A-INN-[A-Z0-9-]*?\d{5}-\d{2}(?!\d)")
REF_HEADERS = {"Reference Number", "Reference No."}
TITLE_HEADER = "Title"
DATE_HEADER = "Creation Date"
DATE_FORMATS = ("%d/%m/%Y %I:%M %p", "%d/%m/%Y %H:%M", "%d/%m/%Y")

csv.field_size_limit(10 ** 9)


def clean_ref(raw):
    """The reference part of a cell, or '' when the cell has no reference pattern."""
    m = REF.search((raw or "").strip())
    return m.group(0) if m else ""


def number_of(ref):
    """The document number: the reference without its revision suffix."""
    return ref.rsplit("-", 1)[0]


def ref_type(ref):
    parts = ref.split("-")
    return parts[4] if len(parts) > 4 else ""


def parse_date(text):
    """Creation date as a sortable 'YYYY-MM-DD HH:MM:SS' text, or '' when unreadable."""
    text = (text or "").strip()
    for fmt in DATE_FORMATS:
        try:
            return datetime.datetime.strptime(text, fmt).strftime("%Y-%m-%d %H:%M:%S")
        except ValueError:
            continue
    return ""


def parse_spec(arg):
    try:
        path, rc, tc = arg.rsplit(":", 2)
        return path, int(rc), int(tc)
    except ValueError:
        raise SystemExit(f"Bad argument (want PATH:REF_COL:TITLE_COL): {arg}")


def read_sheet(path, ref_col, title_col):
    """Rows of one sheet, with the columns checked against the header row."""
    with open(path, encoding="utf-8-sig", newline="") as fh:
        rows = list(csv.reader(fh))
    header = rows[0]
    if len(header) <= max(ref_col, title_col):
        raise SystemExit(f"{path}: header has too few columns")
    if header[ref_col].strip() not in REF_HEADERS:
        raise SystemExit(f"{path}: column {ref_col} is {header[ref_col]!r}, not a reference column")
    if header[title_col].strip() != TITLE_HEADER:
        raise SystemExit(f"{path}: column {title_col} is {header[title_col]!r}, not the title column")
    if DATE_HEADER not in header:
        raise SystemExit(f"{path}: no {DATE_HEADER!r} column")
    return rows, header.index(DATE_HEADER)


def main(specs):
    kept = {}          # ref -> (created, title, sheet label)
    titles_by_ref = {} # ref -> set of titles seen on any row
    rows_per_ref = {}  # ref -> number of rows
    sheet_summary = []
    all_unclean = 0

    for arg in specs:
        path, ref_col, title_col = parse_spec(arg)
        rows, date_col = read_sheet(path, ref_col, title_col)
        label = os.path.join(os.path.basename(os.path.dirname(os.path.abspath(path))),
                             os.path.basename(path))
        rows_in_types = 0
        no_title = 0
        unclean = 0
        bad_dates = 0
        by_type = {}
        for r in rows[1:]:
            if len(r) <= max(ref_col, title_col):
                continue
            raw_ref = r[ref_col]
            ref = clean_ref(raw_ref)
            if not ref:
                if raw_ref.strip():
                    unclean += 1
                continue
            kind = ref_type(ref)
            if kind not in TYPES:
                continue
            rows_in_types += 1
            by_type[kind] = by_type.get(kind, 0) + 1
            rows_per_ref[ref] = rows_per_ref.get(ref, 0) + 1
            title = " ".join(r[title_col].split())
            created = parse_date(r[date_col]) if len(r) > date_col else ""
            if not created and len(r) > date_col and r[date_col].strip():
                bad_dates += 1
            if not title:
                no_title += 1
                continue
            titles_by_ref.setdefault(ref, set()).add(title)
            best = kept.get(ref)
            if best is None or created > best[0]:
                kept[ref] = (created, title, label)
        all_unclean += unclean
        sheet_summary.append({
            "sheet": label,
            "reference_column": ref_col,
            "title_column": title_col,
            "rows": sum(1 for r in rows[1:] if any(c.strip() for c in r)),
            "rows_in_types": rows_in_types,
            "rows_by_type": dict(sorted(by_type.items())),
            "rows_without_title": no_title,
            "unusable_reference_cells": unclean,
            "unreadable_dates": bad_dates,
        })

    duplicates = sorted(ref for ref, k in rows_per_ref.items() if k > 1)
    conflicts = sorted(ref for ref in duplicates if len(titles_by_ref.get(ref, ())) > 1)

    # same document number under different revisions, with different titles
    numbers = {}
    for ref, (_c, title, _s) in kept.items():
        numbers.setdefault(number_of(ref), set()).add(title)
    number_conflicts = sorted(n for n, t in numbers.items() if len(t) > 1)

    titles = {ref: {"title": t, "type": ref_type(ref), "created": c, "sheet": s}
              for ref, (c, t, s) in sorted(kept.items())}
    counts_by_type = {}
    for v in titles.values():
        counts_by_type[v["type"]] = counts_by_type.get(v["type"], 0) + 1
    out = {
        "sources": [s["sheet"] for s in sheet_summary],
        "types": sorted(TYPES),
        "titles": titles,
        "summary": {
            "sheets": sheet_summary,
            "rows_in_types": sum(s["rows_in_types"] for s in sheet_summary),
            "references_with_title": len(titles),
            "references_by_type": dict(sorted(counts_by_type.items())),
            "duplicated_references": len(duplicates),
            "conflicting_duplicates": conflicts,
            "numbers_with_different_titles": number_conflicts,
            "unusable_reference_cells": all_unclean,
        },
    }
    tmp = OUT + ".tmp"
    with open(tmp, "w", encoding="utf-8") as fh:
        fh.write(json.dumps(out, ensure_ascii=False, indent=1) + "\n")
    os.replace(tmp, OUT)
    print(f"Sheet titles: {len(titles)} references with a title; "
          f"{sum(s['rows_in_types'] for s in sheet_summary)} rows of the wanted types; "
          f"{len(duplicates)} duplicated references, {len(conflicts)} with conflicting titles; "
          f"{len(number_conflicts)} numbers with different titles across revisions; "
          f"{all_unclean} unusable reference cells.")
    return 0


if __name__ == "__main__":
    if len(sys.argv) < 2:
        print("Usage: python3 -I sheet_titles.py PATH:REF_COL:TITLE_COL [...]", file=sys.stderr)
        sys.exit(2)
    sys.exit(main(sys.argv[1:]))
