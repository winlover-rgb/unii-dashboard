#!/usr/bin/env python3
"""Build sheet_titles.json from the document register sheet (CSV export).

Run with:  python3 -I sheet_titles.py /path/to/names.csv

Reads the sheet only. Keeps rows of types DOC, MAR, SHD, RFA and ASB, cleans
each reference number to the CAIRO GATE pattern (leading spaces and any text
after the revision number are dropped), and writes {reference: title} next to
this file. When one reference appears more than once, the row with the latest
creation date wins; conflicting titles are listed in the summary.
refresh.py reads sheet_titles.json to show titles on the cards.
"""
import csv
import datetime
import json
import os
import re
import sys

HERE = os.path.dirname(os.path.abspath(__file__))
OUT = os.path.join(HERE, "sheet_titles.json")
TYPES = {"DOC", "MAR", "SHD", "RFA", "ASB"}
REF = re.compile(r"CG-PK31A-INN-[A-Z0-9-]*?\d{5}-\d{2}(?!\d)")
DATE_FORMATS = ("%d/%m/%Y %I:%M %p", "%d/%m/%Y %H:%M", "%d/%m/%Y")

csv.field_size_limit(10 ** 9)


def clean_ref(raw):
    """The reference part of a cell, or '' when the cell has no reference pattern."""
    m = REF.search((raw or "").strip())
    return m.group(0) if m else ""


def parse_date(text):
    text = (text or "").strip()
    for fmt in DATE_FORMATS:
        try:
            return datetime.datetime.strptime(text, fmt)
        except ValueError:
            continue
    return datetime.datetime.min


def ref_type(ref):
    parts = ref.split("-")
    return parts[4] if len(parts) > 4 else ""


def main(path):
    with open(path, encoding="utf-8-sig", newline="") as fh:
        rows = list(csv.reader(fh))
    header = rows[0]
    col = {name: header.index(name) for name in ("Reference Number", "Title", "Creation Date")}

    kept = {}     # ref -> (date, title, row number)
    seen = {}     # ref -> set of titles
    rows_used = 0
    no_title = 0
    unclean = []
    for n, r in enumerate(rows[1:], start=2):
        if len(r) <= col["Reference Number"]:
            continue
        raw_ref = r[col["Reference Number"]]
        ref = clean_ref(raw_ref)
        if not ref:
            if raw_ref.strip():
                unclean.append(n)
            continue
        if ref_type(ref) not in TYPES:
            continue
        rows_used += 1
        title = " ".join(r[col["Title"]].split())
        if not title:
            no_title += 1
            continue
        seen.setdefault(ref, set()).add(title)
        date = parse_date(r[col["Creation Date"]])
        best = kept.get(ref)
        if best is None or date > best[0]:
            kept[ref] = (date, title, n)

    # duplicates: wanted references that appear on more than one row
    row_count = {}
    for r in rows[1:]:
        if len(r) <= col["Reference Number"]:
            continue
        ref = clean_ref(r[col["Reference Number"]])
        if ref and ref_type(ref) in TYPES:
            row_count[ref] = row_count.get(ref, 0) + 1
    duplicates = sorted(ref for ref, k in row_count.items() if k > 1)
    conflicts = sorted(ref for ref in duplicates if len(seen.get(ref, ())) > 1)

    titles = {ref: {"title": t, "type": ref_type(ref)} for ref, (_d, t, _n) in sorted(kept.items())}
    out = {
        "source": os.path.basename(path),
        "types": sorted(TYPES),
        "titles": titles,
        "summary": {
            "rows_in_types": rows_used,
            "references_with_title": len(titles),
            "rows_without_title": no_title,
            "duplicated_references": duplicates,
            "conflicting_duplicates": conflicts,
            "unclean_reference_cells": unclean,
        },
    }
    tmp = OUT + ".tmp"
    with open(tmp, "w", encoding="utf-8") as fh:
        fh.write(json.dumps(out, ensure_ascii=False, indent=1) + "\n")
    os.replace(tmp, OUT)
    print(f"Sheet titles: {len(titles)} references with a title from {rows_used} rows of the wanted types; "
          f"{no_title} rows without a title; {len(duplicates)} duplicated references, "
          f"{len(conflicts)} with conflicting titles: {', '.join(conflicts) or 'none'}.")
    return 0


if __name__ == "__main__":
    if len(sys.argv) != 2:
        print("Usage: python3 -I sheet_titles.py /path/to/names.csv", file=sys.stderr)
        sys.exit(2)
    sys.exit(main(sys.argv[1]))
