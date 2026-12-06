#!/usr/bin/env python3
"""Refresh the CAIRO GATE board from the full archive folder on Drive.

Run with:  python3 -I refresh.py
Or, with no Drive calls, from a saved archive list (same format as scan() returns):
           python3 -I refresh.py --saved-scan PATH

Scans the whole archive folder tree (read only, parallel list calls), leaves out
spreadsheet files, files with "index" in the name (HIDDEN_NAME_PATTERNS) and trashed items, and writes index.html (the page shell) and
data.json (one row per file, or per reply and title pair) next to this file. The page
loads data.json and shows the rows in one table, in batches. If the scan fails, the
existing files are kept as they are.
"""
import argparse
import base64
import collections
import concurrent.futures
import datetime
import html
import json
import os
import re
import subprocess
import sys
import threading
import time
import urllib.parse

HERE = os.path.dirname(os.path.abspath(__file__))
# The full archive folder (read only).
ROOT_ID = "18sRVeJJfPewsvZ52ZANHBDlxp4SMZG5M"
ARCHIVE_URL = "https://drive.google.com/drive/folders/" + ROOT_ID
FILE_URL = "https://drive.google.com/file/d/"
API = "https://www.googleapis.com/drive/v3/files"
SCAN_WORKERS = 6
LOGO = os.path.join(HERE, "assets", "logo.jpg")
INDEX_OUT = os.path.join(HERE, "index.html")
DATA_OUT = os.path.join(HERE, "data.json")
# Titles from the document register sheets, made by sheet_titles.py (not in git).
SHEET_TITLES = os.path.join(HERE, "sheet_titles.json")
TITLE_TYPES = {"DOC", "MAR", "SHD", "RFA", "ASB", "MIR", "WIR", "RFI", "CPR", "SNA", "RFC"}
SHEET_REF = re.compile(r"CG-PK31A-INN-[A-Z0-9-]*?\d{5}-\d{2}(?!\d)")

# Files left off the board when their name matches one of these patterns (case-insensitive,
# searched anywhere in the name). Folders are never left out by this list. To hide another
# kind of file later, add a pattern here.
HIDDEN_NAME_PATTERNS = [
    r"index",  # _index.html, _ARCHIVE_INDEX.html, INDEX.doc, division index.doc, ...
]
HIDDEN_NAME_RE = re.compile("|".join(f"(?:{p})" for p in HIDDEN_NAME_PATTERNS), re.IGNORECASE)

FOLDER_MIME = "application/vnd.google-apps.folder"
SHORTCUT_MIME = "application/vnd.google-apps.shortcut"
SHEET_MIMES = {
    "application/vnd.google-apps.spreadsheet",
    "application/vnd.ms-excel",
    "application/vnd.ms-excel.sheet.macroEnabled.12",
    "application/vnd.ms-excel.sheet.binary.macroEnabled.12",
    "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
    "application/vnd.oasis.opendocument.spreadsheet",
    "text/csv",
}
SHEET_EXT = (".xls", ".xlsx", ".xlsm", ".xlsb", ".ods", ".csv")
FIELDS = ("nextPageToken,files(id,name,mimeType,parents,createdTime,"
          "shortcutDetails,trashed)")

# Type buttons, in the order they show on the page. A row's type is the type code in its
# reference number when it has one, else the type of its top folder, else "Other".
TYPE_ORDER = ["DOC", "MAR", "WIR", "MIR", "SHD", "RFI", "RFA", "ASB", "LTR", "TRN", "NCR", "JSI",
              "CPR", "SNA", "RFC"]
OTHER = "Other"
TYPE_BY_FOLDER = {
    "Document Transmittals -DOC": "DOC",
    "Material Approval -MAR": "MAR",
    "Inspection Requests-WIR": "WIR",
    "Material Inspection Requests-MIR": "MIR",
    "Shop Drawings": "SHD",
    "Request for Information- RFI": "RFI",
    "Consultant RFI": "RFI",
    "Request for Alternative RFA": "RFA",
    "As Built": "ASB",
    "Letters-PK31A": "LTR",
    "JLL Transmittals": "TRN",
    "Non Conformance Report NCR": "NCR",
    "Job Site Instructions": "JSI",
    "Change Requests": "CPR",
    "START NEW ACTIVITY- SNA": "SNA",
}
TYPE_LABELS = {
    "DOC": "Documents",
    "MAR": "Material approvals",
    "MIR": "Material inspection requests",
    "RFA": "Requests for approval",
    "RFI": "Requests for information",
    "SHD": "Shop drawings",
    "WIR": "Work inspection requests",
    "ASB": "As built",
    "LTR": "Letters",
    "TRN": "Transmittals",
    "NCR": "Non conformance reports",
    "JSI": "Job site instructions",
    "CPR": "Change requests",
    "SNA": "Start new activity",
    "RFC": "Requests for change",
    OTHER: "Other",
}
# Discipline buttons, in the order they show on the page.
DISC_ORDER = ["MEC", "ELEC", "SUR", "STR", "ARC"]
DISC = {"STR": "Structural", "ARC": "Architectural", "ELEC": "Electrical", "MEC": "Mechanical",
        "SUR": "Survey"}
# Discipline codes as written in the reference numbers.
DISC_BY_CODE = {"ARC": "ARC", "ELE": "ELEC", "ELEC": "ELEC", "MEC": "MEC", "ME": "MEC",
                "SU": "SUR", "SUR": "SUR", "ST": "STR", "STR": "STR"}

# Field order of one row in data.json "rows" (kept short to keep the file small).
ROW_FIELDS = ["code", "title", "type", "disc", "received", "sent", "folder", "name", "file_id",
              "kind", "others"]


class ScanError(Exception):
    pass


def gapi(params):
    """One Drive list call through curl. Retries on temporary errors only."""
    url = API + "?" + urllib.parse.urlencode(params)
    for attempt in range(5):
        try:
            r = subprocess.run(["curl", "-s", "-m", "90", "-w", "\n%{http_code}", url],
                               capture_output=True, timeout=120)
        except (OSError, subprocess.TimeoutExpired):
            time.sleep(2 ** attempt)
            continue
        out = r.stdout.decode("utf-8", errors="replace")
        body, _, code = out.rpartition("\n")
        if code == "200":
            try:
                return json.loads(body)
            except ValueError:
                raise ScanError("Drive sent a reply that could not be read")
        if code in ("401", "429", "500", "502", "503", "504", "000"):
            time.sleep(2 ** attempt)
            continue
        # Only the status code is reported, never the reply body.
        raise ScanError(f"Drive request failed with status {code}")
    raise ScanError("Drive request kept failing after retries")


def list_children(folder_id):
    items, token = [], None
    while True:
        params = {
            "q": f"'{folder_id}' in parents and trashed=false",
            "fields": FIELDS,
            "pageSize": "1000",
            "supportsAllDrives": "true",
            "includeItemsFromAllDrives": "true",
        }
        if token:
            params["pageToken"] = token
        data = gapi(params)
        items.extend(data.get("files", []))
        token = data.get("nextPageToken")
        if not token:
            return items


def effective_mime(item):
    sd = item.get("shortcutDetails") or {}
    if item.get("mimeType") == SHORTCUT_MIME and sd.get("targetMimeType"):
        return sd["targetMimeType"]
    return item.get("mimeType", "")


def is_spreadsheet(item):
    return item["name"].lower().endswith(SHEET_EXT) or effective_mime(item) in SHEET_MIMES


def scan():
    """Walk every folder under the archive folder, several folders at a time.

    Returns (files, folder_paths). Any failed list call stops the whole scan.
    """
    files, folder_paths = [], []
    seen = {ROOT_ID}
    lock = threading.Lock()

    def work(folder_id, path):
        children = []
        for it in list_children(folder_id):
            if it.get("trashed"):
                continue
            if it.get("mimeType") == FOLDER_MIME:
                child = path + (it["name"],)
                with lock:
                    if it["id"] in seen:
                        continue
                    seen.add(it["id"])
                    folder_paths.append(child)
                children.append((it["id"], child))
            else:
                rec = {
                    "id": it["id"],
                    "name": it["name"],
                    "mime": effective_mime(it),
                    "path": path,
                    "created": it.get("createdTime"),
                    "spreadsheet": is_spreadsheet(it),
                }
                with lock:
                    files.append(rec)
        return children

    frontier = [(ROOT_ID, ())]
    with concurrent.futures.ThreadPoolExecutor(max_workers=SCAN_WORKERS) as ex:
        while frontier:
            nxt = []
            for res in ex.map(lambda x: work(*x), frontier):
                nxt.extend(res)
            frontier = nxt
    return files, folder_paths


def load_saved_scan(path):
    """(files, folder_paths, read_time) from a saved archive list. No Drive calls.

    The file has the same records scan() returns: "files" and "folders" lists. read_time is
    the time the list was saved, in seconds since 1970 (used as the board's last-updated time).
    """
    try:
        with open(path, encoding="utf-8") as fh:
            data = json.load(fh)
        files = data["files"]
        for f in files:
            f["path"] = tuple(f["path"])
        folder_paths = [tuple(p) for p in data["folders"]]
    except (OSError, ValueError, KeyError, TypeError):
        raise ScanError("the saved archive list is missing or unreadable")
    if not files:
        raise ScanError("the saved archive list has no files")
    return files, folder_paths, os.path.getmtime(path)


UNII_PREFIX = re.compile(r"^unii-", re.IGNORECASE)
REPLY_SUFFIX = re.compile(r"-reply$", re.IGNORECASE)


def is_unii(name):
    return bool(UNII_PREFIX.match(name))


def base_name(name):
    """File name without the extension, the leading Unii- and the trailing -Reply."""
    stem = name.rsplit(".", 1)[0]
    stem = UNII_PREFIX.sub("", stem, count=1)
    return REPLY_SUFFIX.sub("", stem, count=1)


def fmt_date(iso):
    if not iso:
        return ""
    try:
        d = datetime.date.fromisoformat(iso[:10])
    except ValueError:
        return ""
    return f"{d.day} {d.strftime('%b %Y')}"


def load_sheet_titles():
    """(exact, by_number, summary) from sheet_titles.json. Raises ScanError if missing or unreadable.

    exact: {reference with revision: entry} for the wanted types.
    by_number: {document number: entry}, the row with the newest creation date among
    all revisions of that number.
    summary: the sheet counts written by sheet_titles.py.
    """
    try:
        with open(SHEET_TITLES, encoding="utf-8") as fh:
            data = json.load(fh)
        raw = data["titles"]
    except (OSError, ValueError, KeyError):
        raise ScanError("the sheet titles file is missing or unreadable (run sheet_titles.py first)")
    exact = {}
    for ref, v in raw.items():
        if v.get("type") in TITLE_TYPES and v.get("title"):
            exact[ref] = {"ref": ref, "title": v["title"], "created": v.get("created", "")}
    by_number = {}
    for ref, e in exact.items():
        num = number_of(ref)
        best = by_number.get(num)
        if best is None or (e["created"], e["ref"]) > (best["created"], best["ref"]):
            by_number[num] = e
    return exact, by_number, data.get("summary", {})


def number_of(ref):
    """The document number: the reference without its revision suffix."""
    return ref.rsplit("-", 1)[0]


def card_ref(name):
    """The reference on a file's name, or '' when there is none."""
    m = SHEET_REF.search(base_name(name))
    return m.group(0) if m else ""


def find_title(ref, exact, by_number):
    """(entry, how) for a row's reference. how is 'exact', 'revision' or ''.

    An exact reference match comes first. Otherwise the same document number
    under any revision is used, with the newest creation date.
    """
    if not ref:
        return None, ""
    if ref in exact:
        return exact[ref], "exact"
    hit = by_number.get(number_of(ref))
    if hit:
        return hit, "revision"
    return None, ""


def type_of(ref, folder):
    """Type code of a row: from its reference number, else its top folder, else Other."""
    parts = ref.split("-") if ref else []
    if len(parts) > 4 and parts[4] in TYPE_ORDER:
        return parts[4]
    if folder and folder[0] in TYPE_BY_FOLDER:
        return TYPE_BY_FOLDER[folder[0]]
    return OTHER


def disc_of(ref, folder):
    """Discipline code of a row: from its reference number, else from its folder names, else ''."""
    parts = ref.split("-") if ref else []
    for seg in (parts[5:6] + parts[3:4]):
        if seg in DISC_BY_CODE:
            return DISC_BY_CODE[seg]
    for seg in folder:
        if seg in DISC_ORDER:
            return seg
    return ""


class FolderTable:
    """Folder paths as [parent index, name] rows, parents always before children."""

    def __init__(self):
        self.index = {(): -1}
        self.rows = []

    def get(self, path):
        if path in self.index:
            return self.index[path]
        parent = self.get(path[:-1])
        self.rows.append([parent, path[-1]])
        self.index[path] = len(self.rows) - 1
        return self.index[path]


def build_model(files, folder_paths, sheet_titles):
    """Pairs the files into rows and matches each row to the sheet titles.

    One row is one plain file, one reply with its title file(s), or one same-name group
    (for example a PDF and a ZIP) in the same folder.
    """
    exact, by_number, sheet_summary = sheet_titles
    excluded = sum(1 for f in files if f["spreadsheet"])
    not_sheets = [f for f in files if not f["spreadsheet"]]
    hidden = sum(1 for f in not_sheets if HIDDEN_NAME_RE.search(f["name"]))
    kept = [f for f in not_sheets if not HIDDEN_NAME_RE.search(f["name"])]

    # group files by folder and base name, then apply the UNII pair rule
    groups = {}
    for f in kept:
        groups.setdefault((tuple(f["path"]), base_name(f["name"])), []).append(f)

    # (link file, title, is a reply, other files, received file)
    picked = []
    for (_path, base), items in groups.items():
        reply_files = [i for i in items if is_unii(i["name"])]
        if len(items) >= 2 and len(reply_files) == 1:
            # The UNII-prefixed file is the reply and holds the first link. The other
            # file(s) with the same base name are the title file(s), plain text only at the
            # top; Received is the oldest title file, Sent is the reply.
            reply = reply_files[0]
            title_items = sorted((i for i in items if i is not reply), key=lambda i: i["name"])
            received = min(title_items, key=lambda i: (i["created"], i["name"]))
            picked.append((reply, base, True, title_items, received))
        elif len(items) >= 2:
            # same base name in the same folder (e.g. a PDF and a ZIP): one row.
            # Link the PDF if there is one, otherwise the first file; the rest follow.
            link_item = min(items, key=lambda i: (not i["name"].lower().endswith(".pdf"), i["name"]))
            others = sorted((i for i in items if i is not link_item), key=lambda i: i["name"])
            picked.append((link_item, base, False, others, link_item))
        else:
            # a file with no partner keeps its own row, with its own name as the title
            only = items[0]
            picked.append((only, only["name"], False, [], only))

    rows = []
    for link, title, is_reply, others, received in picked:
        path = tuple(link["path"])
        ref_in_name = card_ref(link["name"])
        # A row whose reference is on the sheet shows the sheet's title and the sheet's
        # reference. The revision is ignored when the exact reference is not on the sheet.
        hit, how = find_title(ref_in_name, exact, by_number)
        code = hit["ref"] if hit else ref_in_name
        rows.append({
            "path": path,
            "name": link["name"],
            "file_id": link["id"],
            "title": hit["title"] if hit else title,
            "sheet_title": hit["title"] if hit else "",
            "code": code,
            "match": how,
            "reply": is_reply,
            "received": fmt_date(received["created"]),
            "sent": fmt_date(link["created"]) if is_reply else "",
            "type": type_of(code, path),
            "disc": disc_of(code, path[1:2]),
            "others": [(o["name"], o["id"]) for o in others],
        })
    rows.sort(key=lambda r: (r["path"], r["name"]))

    by_type = {}
    for r in rows:
        by_type.setdefault(r["type"], []).append(r)

    code_counts = collections.Counter(r["code"] for r in rows if r["code"])
    shared_codes = sum(1 for n in code_counts.values() if n > 1)
    shared_rows = sum(n for n in code_counts.values() if n > 1)

    types = []
    for code in TYPE_ORDER + [OTHER]:
        items = by_type.get(code, [])
        titled = sum(1 for r in items if r["sheet_title"])
        types.append({
            "code": code,
            "label": TYPE_LABELS.get(code, code),
            "files": sum(1 + len(r["others"]) for r in items),
            "rows": len(items),
            "titled": titled,
            "untitled": len(items) - titled,
        })
    titled_total = sum(1 for r in rows if r["sheet_title"])
    titled_exact = sum(1 for r in rows if r["match"] == "exact")
    totals = {
        "files": len(kept),
        "spreadsheets_excluded": excluded,
        "hidden_by_name": hidden,
        "folders": len(folder_paths),
        "rows": len(rows),
        "reply_rows": sum(1 for r in rows if r["reply"]),
        "files_on_rows": sum(1 + len(r["others"]) for r in rows),
        "titled_rows": titled_total,
        "titled_exact": titled_exact,
        "titled_by_revision": titled_total - titled_exact,
        "untitled_rows": len(rows) - titled_total,
        "rows_with_code": sum(1 for r in rows if r["code"]),
        "codes_on_more_than_one_row": shared_codes,
        "rows_sharing_a_code": shared_rows,
        "sheet_duplicated_references": sheet_summary.get("duplicated_references", 0),
        "sheet_conflicting_duplicates": len(sheet_summary.get("conflicting_duplicates", [])),
        "sheet_numbers_with_different_titles": len(sheet_summary.get("numbers_with_different_titles", [])),
        "sheet_unusable_reference_cells": sheet_summary.get("unusable_reference_cells", 0),
    }
    return {"types": types, "by_type": by_type, "rows": rows, "totals": totals}


def row_list(r, folder_index):
    """One row as a short list, in ROW_FIELDS order."""
    return [
        r["code"],
        r["title"],
        r["type"],
        r["disc"],
        r["received"],
        r["sent"],
        folder_index,
        r["name"],
        r["file_id"],
        "R" if r["reply"] else "O",
        [[n, i] for n, i in r["others"]],
    ]


def build_json(model, generated_at):
    folder_index = FolderTable()
    rows = [row_list(r, folder_index.get(r["path"])) for r in model["rows"]]
    return {
        "title": "CAIRO GATE DASHBOARD",
        "archive_url": ARCHIVE_URL,
        "generated_at": generated_at,
        "totals": model["totals"],
        "row_fields": ROW_FIELDS,
        "types": model["types"],
        "folders": folder_index.rows,
        "rows": rows,
    }


def esc(s):
    return html.escape(str(s), quote=True)


CSS = """
:root {
  --bg: #f4f4f2; --surface: #ffffff; --surface-2: #e9ebe6; --ink: #1f2221; --muted: #5d625f; --line: #d5d7d3;
  --accent: #c1202b; --on-accent: #ffffff; --link: #a51b25;
  --font-text: "Barlow", system-ui, -apple-system, "Segoe UI", Arial, sans-serif;
}
* { box-sizing: border-box; }
[hidden] { display: none !important; }
html { -webkit-text-size-adjust: 100%; }
body { margin: 0; background: var(--bg); color: var(--ink); font-family: var(--font-text); font-size: 16px; line-height: 1.45; color-scheme: light; }
.sr { position: absolute; width: 1px; height: 1px; overflow: hidden; clip: rect(0 0 0 0); white-space: nowrap; }
.top { padding: 20px 16px 16px; background: var(--surface); border-bottom: 1px solid var(--line); }
.logo { display: block; width: min(100%, 220px); height: auto; }
h1 { margin: 14px 0 0; font-size: 2rem; line-height: 1.05; font-weight: 700; letter-spacing: .02em; text-transform: uppercase; overflow-wrap: anywhere; }
.updated { margin: 8px 0 0; color: var(--muted); font-size: .9rem; }
.totals { margin: 4px 0 0; color: var(--muted); font-size: .9rem; overflow-wrap: anywhere; }
.archive { display: inline-flex; align-items: center; justify-content: center; min-height: 44px; margin: 14px 0 0; padding: 10px 16px; max-width: 100%; background: var(--accent); color: var(--on-accent); border: 1px solid var(--accent); border-radius: 8px; font-weight: 700; letter-spacing: .03em; text-decoration: none; }
.archive:focus-visible { outline: 3px solid var(--ink); outline-offset: 2px; }
.filters { padding: 12px 16px 14px; background: var(--surface); border-bottom: 1px solid var(--line); position: sticky; top: 0; z-index: 2; }
.filter-label { margin: 0 0 6px; color: var(--muted); font-size: .8rem; text-transform: uppercase; letter-spacing: .05em; }
.chips { display: flex; flex-wrap: wrap; gap: 8px; margin: 0 0 12px; }
.chip { min-height: 44px; min-width: 52px; padding: 8px 12px; border: 1px solid var(--line); border-radius: 8px; background: var(--surface); color: var(--ink); font: inherit; font-weight: 700; letter-spacing: .03em; cursor: pointer; user-select: none; }
.chip[aria-pressed="true"] { background: var(--accent); color: var(--on-accent); border-color: var(--accent); }
.chip:focus-visible, .search input:focus-visible, .more:focus-visible, .board a:focus-visible { outline: 3px solid var(--ink); outline-offset: 2px; }
.search input { display: block; width: 100%; min-height: 44px; margin: 0; padding: 10px 12px; font: inherit; font-size: 16px; color: var(--ink); background: var(--bg); border: 1px solid var(--line); border-radius: 8px; }
.search input::placeholder { color: var(--muted); }
.count { margin: 10px 0 0; color: var(--muted); font-size: .9rem; min-height: 1.2em; }
main { padding: 16px; }
.nomatch { margin: 0 0 16px; padding: 14px; background: var(--surface); border: 1px dashed var(--line); border-radius: 10px; color: var(--muted); }
.status { margin: 0; padding: 16px; color: var(--muted); }
.tablewrap { background: var(--surface); border: 1px solid var(--line); border-radius: 10px; overflow-x: auto; }
.board { width: 100%; border-collapse: collapse; font-size: .9rem; }
.board th { position: sticky; top: 0; z-index: 1; padding: 10px; background: var(--surface-2); color: var(--ink); text-align: left; font-size: .78rem; text-transform: uppercase; letter-spacing: .05em; white-space: nowrap; border-bottom: 2px solid var(--ink); }
.board td { padding: 9px 10px; border-bottom: 1px solid var(--line); vertical-align: top; text-align: left; overflow-wrap: anywhere; }
.board .v { display: block; min-width: 0; }
.board .c-code { min-width: 9rem; font-weight: 700; font-variant-numeric: tabular-nums; }
.board .c-type { font-weight: 700; white-space: nowrap; }
.board .c-date { white-space: nowrap; font-variant-numeric: tabular-nums; color: var(--muted); }
.board .c-link { white-space: nowrap; }
.t-title { display: block; font-weight: 600; }
.t-where { display: block; margin-top: 2px; color: var(--muted); font-size: .8rem; }
.links { display: flex; flex-direction: column; align-items: flex-start; }
.board a { display: inline-flex; align-items: center; min-height: 28px; color: var(--link); font-weight: 600; text-decoration: underline; text-underline-offset: 3px; }
.more { display: block; width: 100%; min-height: 44px; margin: 12px 0 0; padding: 10px 16px; background: var(--surface); color: var(--ink); border: 1px solid var(--ink); border-radius: 8px; font: inherit; font-weight: 700; cursor: pointer; }
.legend { margin: 8px 16px 32px; padding-top: 16px; border-top: 1px solid var(--line); color: var(--muted); font-size: .9rem; }
.legend p { margin: 0 0 8px; }
@media (max-width: 639px) {
  main { padding: 12px; }
  .tablewrap { background: transparent; border: 0; overflow: visible; }
  .board, .board tbody { display: block; width: 100%; }
  .board thead { display: none; }
  .board tr { display: block; margin: 0 0 10px; padding: 10px 12px; background: var(--surface); border: 1px solid var(--line); border-radius: 10px; }
  .board td { display: flex; gap: 8px; align-items: flex-start; padding: 5px 0; border: 0; min-width: 0; }
  .board td::before { content: attr(data-label); flex: 0 0 6.5rem; color: var(--muted); font-size: .78rem; text-transform: uppercase; letter-spacing: .04em; padding-top: 2px; }
  .board .c-type, .board .c-link, .board .c-date { white-space: normal; }
  .board a { min-height: 44px; }
  .links { align-items: stretch; }
  .more { min-height: 48px; }
}
"""

# Shows the rows from data.json in batches of BATCH, after filtering the whole list. Row text
# is set with textContent, never as HTML, because file and folder names are data.
SCRIPT = """
(function () {
  "use strict";
  var BATCH = 200;
  var FILE_URL = "https://drive.google.com/file/d/";
  var EMPTY = "\\u2014";
  var typeBtns = document.querySelectorAll("[data-type-btn]");
  var discBtns = document.querySelectorAll("[data-disc-btn]");
  var box = document.getElementById("q");
  var none = document.getElementById("nomatch");
  var board = document.getElementById("board");
  var body = document.getElementById("rows");
  var more = document.getElementById("more");
  var status = document.getElementById("status");
  var countLine = document.getElementById("count");
  var shownType = "All", shownDisc = "All";
  var folders = [], rows = [], hay = [], matches = [];
  var shown = 0, filtering = false;

  function el(tag, cls, s) {
    var e = document.createElement(tag);
    if (cls) { e.className = cls; }
    if (s !== undefined) { e.textContent = s; }
    return e;
  }

  function fmt(n) { return String(n).replace(/\\B(?=(\\d{3})+(?!\\d))/g, ","); }

  function pick(btns, attr, value) {
    for (var i = 0; i < btns.length; i++) {
      btns[i].setAttribute("aria-pressed", String(btns[i].getAttribute(attr) === value));
    }
  }

  function cell(cls, label, child) {
    var td = el("td", cls);
    td.setAttribute("data-label", label);
    var v = el("span", "v");
    if (typeof child === "string") { v.textContent = child; } else { v.appendChild(child); }
    td.appendChild(v);
    return td;
  }

  function fileLink(id, label, name) {
    var a = el("a", "", label);
    a.href = FILE_URL + encodeURIComponent(id) + "/view";
    a.target = "_blank";
    a.rel = "noopener";
    a.title = name;
    return a;
  }

  function folderPaths(list) {
    var out = new Array(list.length);
    for (var f = 0; f < list.length; f++) {
      out[f] = (list[f][0] >= 0 ? out[list[f][0]] + " / " : "") + list[f][1];
    }
    return out;
  }

  function haystack(r) {
    var s = r[0] + " " + r[1] + " " + r[7] + " " + (r[6] >= 0 ? folders[r[6]] : "");
    for (var k = 0; k < r[10].length; k++) { s += " " + r[10][k][0]; }
    return s.toLowerCase();
  }

  function rowNode(r) {
    var tr = el("tr");
    tr.appendChild(cell("c-code", "Code", r[0] || EMPTY));
    var title = el("span");
    title.appendChild(el("span", "t-title", r[1]));
    if (r[6] >= 0) { title.appendChild(el("span", "t-where", folders[r[6]])); }
    tr.appendChild(cell("c-title", "Title", title));
    tr.appendChild(cell("c-type", "Type", r[2]));
    tr.appendChild(cell("c-disc", "Discipline", r[3] || EMPTY));
    tr.appendChild(cell("c-date", "Received", r[4]));
    tr.appendChild(cell("c-date", "Sent", r[5]));
    var isReply = r[9] === "R";
    var links = el("span", "links");
    links.appendChild(fileLink(r[8], isReply ? "Reply" : "Open file", r[7]));
    for (var k = 0; k < r[10].length; k++) {
      links.appendChild(fileLink(r[10][k][1], isReply ? "Title file" : "Other file", r[10][k][0]));
    }
    tr.appendChild(cell("c-link", "Link", links));
    return tr;
  }

  function passes(r, h, q) {
    if (shownType !== "All" && r[2] !== shownType) { return false; }
    if (shownDisc !== "All" && r[3] !== shownDisc) { return false; }
    return q === "" || h.indexOf(q) !== -1;
  }

  function renderMore() {
    var end = Math.min(shown + BATCH, matches.length);
    var frag = document.createDocumentFragment();
    for (var i = shown; i < end; i++) { frag.appendChild(rowNode(rows[matches[i]])); }
    body.appendChild(frag);
    shown = end;
    var left = matches.length - shown;
    more.hidden = left <= 0;
    more.textContent = "Show " + fmt(Math.min(BATCH, left)) + " more (" + fmt(left) + " left)";
    countLine.textContent = filtering
      ? fmt(matches.length) + " rows match \\u00b7 showing " + fmt(shown)
      : "Showing " + fmt(shown) + " of " + fmt(rows.length) + " rows";
  }

  function apply() {
    var q = box.value.trim().toLowerCase();
    filtering = q !== "" || shownType !== "All" || shownDisc !== "All";
    matches = [];
    for (var i = 0; i < rows.length; i++) {
      if (passes(rows[i], hay[i], q)) { matches.push(i); }
    }
    body.textContent = "";
    shown = 0;
    none.hidden = !(filtering && matches.length === 0);
    renderMore();
  }

  for (var i = 0; i < typeBtns.length; i++) {
    typeBtns[i].addEventListener("click", function () {
      shownType = this.getAttribute("data-type-btn");
      pick(typeBtns, "data-type-btn", shownType);
      apply();
    });
  }
  for (var j = 0; j < discBtns.length; j++) {
    discBtns[j].addEventListener("click", function () {
      shownDisc = this.getAttribute("data-disc-btn");
      pick(discBtns, "data-disc-btn", shownDisc);
      apply();
    });
  }
  box.addEventListener("input", apply);
  more.addEventListener("click", renderMore);

  fetch("data.json")
    .then(function (r) { if (!r.ok) { throw new Error("load"); } return r.json(); })
    .then(function (d) {
      folders = folderPaths(d.folders);
      rows = d.rows;
      hay = new Array(rows.length);
      for (var n = 0; n < rows.length; n++) { hay[n] = haystack(rows[n]); }
      status.hidden = true;
      board.hidden = false;
      apply();
    })
    .catch(function () {
      status.textContent = "The table could not be loaded. Please try again later.";
      status.hidden = false;
    });
})();
"""


def render_page(totals, generated_text, logo_b64):
    display = TYPE_ORDER + [OTHER]
    type_chips = '<button type="button" class="chip" data-type-btn="All" aria-pressed="true">All</button>' + "".join(
        f'<button type="button" class="chip" data-type-btn="{esc(code)}" aria-pressed="false"'
        f' title="{esc(TYPE_LABELS.get(code, code))}">{esc(code)}</button>'
        for code in display)
    disc_chips = '<button type="button" class="chip" data-disc-btn="All" aria-pressed="true">All</button>' + "".join(
        f'<button type="button" class="chip" data-disc-btn="{esc(d)}" aria-pressed="false"'
        f' title="{esc(DISC.get(d, d))}">{esc(d)}</button>'
        for d in DISC_ORDER)
    t = totals
    totals_text = (f"{t['rows']:,} rows · {t['files']:,} files · {t['folders']:,} folders · "
                   f"{t['titled_rows']:,} with a sheet title · {t['untitled_rows']:,} without")
    logo = (f'<img class="logo" src="data:image/jpeg;base64,{logo_b64}" width="757" height="132" alt="UNII DESIGN logo">'
            if logo_b64 else "")
    return f'''<!doctype html>
<html lang="en">
<head>
<meta charset="utf-8">
<meta name="viewport" content="width=device-width, initial-scale=1">
<meta name="color-scheme" content="light">
<title>CAIRO GATE DASHBOARD</title>
<link rel="preconnect" href="https://fonts.googleapis.com">
<link rel="preconnect" href="https://fonts.gstatic.com" crossorigin>
<link href="https://fonts.googleapis.com/css2?family=Barlow:wght@400;500;600;700&display=swap" rel="stylesheet">
<style>{CSS}</style>
</head>
<body>
<header class="top">
  {logo}
  <h1>CAIRO GATE DASHBOARD</h1>
  <p class="updated">Last updated: {esc(generated_text)}</p>
  <p class="totals">{esc(totals_text)}</p>
  <a class="archive" href="{esc(ARCHIVE_URL)}" target="_blank" rel="noopener">Full archive</a>
</header>
<section class="filters" aria-label="Filters">
  <div class="search" role="search">
    <label class="sr" for="q">Search code, title, file name or folder name</label>
    <input id="q" type="search" placeholder="Search code, title, file or folder" autocomplete="off" autocapitalize="none" spellcheck="false">
  </div>
  <p class="filter-label">Type</p>
  <div class="chips" role="group" aria-label="File type">{type_chips}</div>
  <p class="filter-label">Discipline</p>
  <div class="chips" role="group" aria-label="Discipline">{disc_chips}</div>
  <p id="count" class="count" aria-live="polite"></p>
</section>
<main>
<p id="nomatch" class="nomatch" hidden>No rows match. Try another word, or set the buttons back to All.</p>
<p id="status" class="status">Loading the table...</p>
<div id="board" class="tablewrap" hidden>
<table class="board">
<caption class="sr">Every file in the archive, one row per file or per reply and title pair</caption>
<thead><tr><th scope="col">Code</th><th scope="col">Title</th><th scope="col">Type</th><th scope="col">Discipline</th><th scope="col">Received</th><th scope="col">Sent</th><th scope="col">Link</th></tr></thead>
<tbody id="rows"></tbody>
</table>
</div>
<button type="button" id="more" class="more" hidden>Show more</button>
</main>
<noscript><p class="status">The table needs JavaScript to show.</p></noscript>
<footer class="legend">
  <p>Code: the document reference from the sheets, or from the file name when the sheets do not have it. Received: the date the file was created. Sent: the date the reply was created, blank when there is no reply.</p>
  <p>DOC documents, MAR material approvals, MIR material inspection requests, RFA requests for approval, RFI requests for information, SHD shop drawings, WIR work inspection requests, ASB as built, LTR letters, TRN transmittals, NCR non conformance reports, JSI job site instructions, CPR change requests, SNA start new activity, RFC requests for change.</p>
  <p>STR structural, ARC architectural, ELEC electrical, MEC mechanical, SUR survey.</p>
</footer>
<script>{SCRIPT}</script>
</body>
</html>
'''


def write_atomic(path, text):
    tmp = path + ".tmp"
    with open(tmp, "w", encoding="utf-8") as fh:
        fh.write(text)
    os.replace(tmp, path)


def main(argv=None):
    parser = argparse.ArgumentParser(description="Build the CAIRO GATE board from the archive folder.")
    parser.add_argument("--saved-scan", metavar="PATH",
                        help="build from a saved archive list instead of listing Drive again")
    args = parser.parse_args(argv)
    now = datetime.datetime.now(datetime.timezone.utc).replace(microsecond=0)
    try:
        sheet_titles = load_sheet_titles()
        if args.saved_scan:
            files, folder_paths, read_at = load_saved_scan(args.saved_scan)
            # The board is as new as the saved list, not the time of this build.
            now = datetime.datetime.fromtimestamp(read_at, datetime.timezone.utc).replace(microsecond=0)
            source = "the saved archive list"
        else:
            files, folder_paths = scan()
            source = "Drive"
    except ScanError as e:
        print(f"Refresh stopped, existing board kept: {e}", file=sys.stderr)
        return 1
    model = build_model(files, folder_paths, sheet_titles)
    generated_text = now.strftime("%Y-%m-%d %H:%M UTC")
    generated_at = now.isoformat().replace("+00:00", "Z")

    logo_b64 = ""
    if os.path.exists(LOGO):
        with open(LOGO, "rb") as fh:
            logo_b64 = base64.b64encode(fh.read()).decode("ascii")

    data = build_json(model, generated_at)
    write_atomic(DATA_OUT, json.dumps(data, ensure_ascii=False, separators=(",", ":")) + "\n")
    write_atomic(INDEX_OUT, render_page(model["totals"], generated_text, logo_b64))

    tot = model["totals"]
    per_type = ", ".join(f'{t["code"]} {t["rows"]} rows' for t in model["types"] if t["rows"])
    print(f"Board built at {generated_text} from {source}: {tot['rows']} rows "
          f"({tot['reply_rows']} reply pairs), {tot['files']} files "
          f"({tot['spreadsheets_excluded']} spreadsheet files left out, "
          f"{tot['hidden_by_name']} files with index in the name hidden), "
          f"{tot['files_on_rows']} files on rows, {tot['folders']} folders. "
          f"Titled rows: {tot['titled_rows']} ({tot['titled_exact']} exact, "
          f"{tot['titled_by_revision']} ignoring revision), untitled: {tot['untitled_rows']}, "
          f"rows with a code: {tot['rows_with_code']}, "
          f"codes on more than one row: {tot['codes_on_more_than_one_row']}. "
          f"Sheet duplicates: {tot['sheet_duplicated_references']} "
          f"({tot['sheet_conflicting_duplicates']} conflicting), unusable reference cells: "
          f"{tot['sheet_unusable_reference_cells']}. "
          f"Per type: {per_type or 'none'}.")
    return 0


if __name__ == "__main__":
    sys.exit(main())
