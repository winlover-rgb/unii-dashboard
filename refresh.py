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
  --accent: #c1202b; --on-accent: #ffffff; --link: #a51b25; --info: #1f5fbf; --sent: #1e7a3c; --recv: #b07d00;
  --font-text: system-ui, -apple-system, "Segoe UI", Arial, sans-serif;
}
* { box-sizing: border-box; }
[hidden] { display: none !important; }
html { -webkit-text-size-adjust: 100%; }
body { margin: 0; background: var(--bg); color: var(--ink); font-family: var(--font-text); font-size: 16px; line-height: 1.45; color-scheme: light; }
.sr { position: absolute; width: 1px; height: 1px; overflow: hidden; clip: rect(0 0 0 0); white-space: nowrap; }
.top { display: flex; flex-wrap: wrap; gap: 16px 24px; align-items: flex-end; justify-content: space-between; padding: 16px 20px; background: var(--surface); border-bottom: 1px solid var(--line); }
.brand { flex: 1 1 280px; min-width: 0; }
.logo { display: block; width: min(100%, 200px); height: auto; }
.title-link { display: block; color: inherit; text-decoration: none; }
.title-link:focus-visible { outline: 3px solid var(--ink); outline-offset: 2px; }
h1 { margin: 10px 0 0; font-size: 1.8rem; line-height: 1.05; font-weight: 700; letter-spacing: .02em; text-transform: uppercase; overflow-wrap: anywhere; }
.updated { margin: 8px 0 0; color: var(--muted); font-size: .9rem; }
.totals { margin: 4px 0 0; color: var(--muted); font-size: .9rem; overflow-wrap: anywhere; }
.tools { flex: 1 1 320px; min-width: 0; display: flex; flex-wrap: wrap; gap: 10px; align-items: center; justify-content: flex-end; }
.search { flex: 1 1 220px; min-width: 0; max-width: 380px; }
.search input { display: block; width: 100%; min-height: 44px; margin: 0; padding: 10px 12px; font: inherit; font-size: 16px; color: var(--ink); background: var(--bg); border: 1px solid var(--line); border-radius: 8px; }
.search input::placeholder { color: var(--muted); }
.search input:focus-visible { outline: 3px solid var(--ink); outline-offset: 2px; }
.archive { display: inline-flex; align-items: center; justify-content: center; min-height: 44px; padding: 10px 16px; background: var(--accent); color: var(--on-accent); border: 1px solid var(--accent); border-radius: 8px; font-weight: 700; letter-spacing: .03em; text-decoration: none; white-space: nowrap; }
.archive:focus-visible { outline: 3px solid var(--ink); outline-offset: 2px; }
main { padding: 0 0 16px; }
.bar-sec, .stats, .filters, .listing { margin: 16px 16px 0; }
.bar-sec { padding: 12px 14px; background: var(--surface); border: 1px solid var(--line); border-radius: 10px; }
.bar-head { display: flex; flex-wrap: wrap; justify-content: space-between; gap: 6px 12px; color: var(--muted); font-size: .8rem; text-transform: uppercase; letter-spacing: .06em; }
.bar-track { display: flex; height: 12px; margin-top: 10px; border-radius: 6px; overflow: hidden; background: var(--surface-2); }
.bar-seg { display: block; height: 100%; min-width: 2px; }
.bar-legend { display: flex; flex-wrap: wrap; gap: 6px 16px; margin: 10px 0 0; padding: 0; list-style: none; font-size: .85rem; font-variant-numeric: tabular-nums; }
.bar-legend li { display: inline-flex; align-items: center; gap: 6px; }
.swatch { display: inline-block; width: 10px; height: 10px; border-radius: 2px; }
.stats { display: grid; grid-template-columns: repeat(4, minmax(0, 1fr)); gap: 12px; }
.stat { min-width: 0; padding: 12px 14px; background: var(--surface); border: 1px solid var(--line); border-top: 4px solid var(--ink); border-radius: 10px; }
.stat-label { margin: 0; color: var(--muted); font-size: .75rem; letter-spacing: .06em; text-transform: uppercase; }
.stat-num { margin: 4px 0 0; font-size: 1.9rem; font-weight: 700; line-height: 1.1; font-variant-numeric: tabular-nums; overflow-wrap: anywhere; }
.stat-sub { margin: 2px 0 0; color: var(--muted); font-size: .8rem; }
.s-titled { border-top-color: var(--info); }
.s-titled .stat-num { color: var(--info); }
.s-sent { border-top-color: var(--sent); }
.s-sent .stat-num { color: var(--sent); }
.s-recv { border-top-color: var(--recv); }
.s-recv .stat-num { color: var(--recv); }
.filters { padding: 12px 14px; background: var(--surface); border: 1px solid var(--line); border-radius: 10px; }
.filter-label { margin: 0 0 6px; color: var(--muted); font-size: .8rem; text-transform: uppercase; letter-spacing: .05em; }
.chips { display: flex; flex-wrap: wrap; gap: 8px; margin: 0 0 12px; }
.chip { display: inline-flex; align-items: center; gap: 8px; min-height: 40px; min-width: 44px; padding: 6px 12px; border: 1px solid var(--line); border-radius: 8px; background: var(--surface); color: var(--ink); font: inherit; font-weight: 700; letter-spacing: .03em; cursor: pointer; user-select: none; }
.chip .n { min-width: 1.6em; padding: 1px 7px; border-radius: 999px; background: var(--surface-2); color: var(--ink); font-size: .78rem; text-align: center; font-variant-numeric: tabular-nums; }
.chip[aria-pressed="true"] { background: var(--ink); color: var(--on-accent); border-color: var(--ink); }
.chip[aria-pressed="true"] .n { background: var(--accent); color: var(--on-accent); }
.chip:focus-visible, .tab:focus-visible, .search input:focus-visible, .more:focus-visible, .board a:focus-visible, .archive:focus-visible { outline: 3px solid var(--ink); outline-offset: 2px; }
.listing { background: var(--surface); border: 1px solid var(--line); border-radius: 10px; overflow: hidden; }
.tabs { display: flex; overflow-x: auto; padding: 0 6px; border-bottom: 1px solid var(--line); }
.tab { flex: 0 0 auto; min-height: 44px; padding: 10px 14px; background: none; border: 0; border-bottom: 3px solid transparent; color: var(--muted); font: inherit; font-weight: 700; letter-spacing: .04em; cursor: pointer; white-space: nowrap; }
.tab[aria-pressed="true"] { color: var(--ink); border-bottom-color: var(--accent); }
.count { margin: 10px 14px 0; color: var(--muted); font-size: .9rem; min-height: 1.2em; }
.nomatch { margin: 12px 14px; padding: 14px; background: var(--bg); border: 1px dashed var(--line); border-radius: 10px; color: var(--muted); }
.status { margin: 0; padding: 16px; color: var(--muted); }
.tablewrap { margin-top: 10px; overflow-x: auto; -webkit-overflow-scrolling: touch; border-top: 1px solid var(--line); }
.board { width: 100%; min-width: 980px; border-collapse: collapse; font-size: .9rem; }
.board th { position: sticky; top: 0; z-index: 1; padding: 10px; background: var(--surface-2); color: var(--muted); text-align: left; font-size: .75rem; text-transform: uppercase; letter-spacing: .05em; white-space: nowrap; border-bottom: 1px solid var(--line); }
.board td { padding: 10px; border-bottom: 1px solid var(--line); vertical-align: top; text-align: left; overflow-wrap: anywhere; }
.board .c-num { width: 3.5rem; color: var(--muted); font-weight: 600; font-variant-numeric: tabular-nums; }
.board .c-disc, .board .c-type, .board .c-status { white-space: nowrap; }
.board .c-rec { color: var(--muted); font-weight: 700; white-space: nowrap; font-variant-numeric: tabular-nums; }
.board .c-ref { min-width: 15rem; }
.board .c-desc { min-width: 16rem; }
.board .c-desc, .board .c-ref { overflow-wrap: anywhere; }
.pill { display: inline-block; padding: 2px 8px; border: 1px solid; border-radius: 6px; font-size: .8rem; font-weight: 700; letter-spacing: .03em; white-space: nowrap; }
.p-disc { color: var(--ink); border-color: #9aa09c; background: var(--surface); }
.p-type { color: var(--accent); border-color: #e7a3a8; background: #fdf1f2; }
.s-sent-pill { color: #1e6b35; border-color: #9fd3ad; background: #e6f5ea; }
.s-recv-pill { color: #7a5a00; border-color: #e8cf6a; background: #fff6d6; }
.t-title { display: block; font-weight: 600; }
.t-date { display: block; margin-top: 3px; color: var(--muted); font-size: .8rem; white-space: nowrap; font-variant-numeric: tabular-nums; }
.ref-title { display: block; margin-top: 2px; color: var(--muted); font-size: .85rem; }
.links { display: flex; flex-wrap: wrap; gap: 2px 12px; margin-top: 2px; }
.board a { display: inline-flex; align-items: center; min-height: 28px; color: var(--link); font-weight: 600; text-decoration: underline; text-underline-offset: 3px; }
.ref-main { font-weight: 700; white-space: nowrap; }
.more { display: block; width: calc(100% - 28px); min-height: 44px; margin: 12px 14px 14px; padding: 10px 16px; background: var(--surface); color: var(--ink); border: 1px solid var(--ink); border-radius: 8px; font: inherit; font-weight: 700; cursor: pointer; }
.legend { margin: 16px 16px 32px; padding-top: 16px; border-top: 1px solid var(--line); color: var(--muted); font-size: .9rem; }
.legend p { margin: 0 0 8px; }
@media (max-width: 899px) {
  .stats { grid-template-columns: repeat(2, minmax(0, 1fr)); }
}
@media (max-width: 639px) {
  .top { padding: 14px 12px; }
  h1 { font-size: 1.5rem; }
  .tools { justify-content: stretch; }
  .search { max-width: none; flex-basis: 100%; }
  .archive { flex: 1 1 100%; }
  .bar-sec, .stats, .filters, .listing { margin: 12px 12px 0; }
  .stats { gap: 8px; }
  .stat { padding: 10px 12px; }
  .stat-num { font-size: 1.5rem; }
  .filters { padding: 10px; }
  .chip { padding: 6px 10px; }
  .board { min-width: 900px; }
  .more { width: calc(100% - 24px); margin: 12px 12px 12px; }
  .legend { margin: 12px 12px 24px; }
}
"""

# Fills the summary, the type bar and the table from data.json. Row text is set with
# textContent, never as HTML, because file and folder names are data.
SCRIPT = r"""
(function () {
  "use strict";
  var BATCH = 200;
  var FILE_URL = "https://drive.google.com/file/d/";
  var EMPTY = "—";
  var SHEET_REF = /CG-PK31A-INN-[A-Z0-9-]*?\d{5}-\d{2}(?!\d)/;
  var COLORS = {DOC: "#c1202b", MAR: "#e07b1a", WIR: "#1b8a4b", MIR: "#c4a000", SHD: "#2a6fd6",
    RFI: "#14919b", RFA: "#7a3fd1", ASB: "#8d6e63", LTR: "#5c6bc0", TRN: "#9e9d24", NCR: "#d84315",
    JSI: "#00897b", CPR: "#c2185b", SNA: "#3949ab", RFC: "#6d4c41", Other: "#9aa09c"};
  var typeBtns = document.querySelectorAll("[data-type-btn]");
  var discBtns = document.querySelectorAll("[data-disc-btn]");
  var numbers = document.querySelectorAll("[data-n]");
  var box = document.getElementById("q");
  var none = document.getElementById("nomatch");
  var board = document.getElementById("board");
  var body = document.getElementById("rows");
  var more = document.getElementById("more");
  var status = document.getElementById("status");
  var countLine = document.getElementById("count");
  var barEl = document.getElementById("bar");
  var legendEl = document.getElementById("bar-legend");
  var barTotal = document.getElementById("bar-total");
  var shownType = "All", shownDisc = "All";
  var folders = [], rows = [], hay = [], matches = [];
  var shown = 0, filtering = false;

  function el(tag, cls, s) {
    var e = document.createElement(tag);
    if (cls) { e.className = cls; }
    if (s !== undefined) { e.textContent = s; }
    return e;
  }

  function fmt(n) { return String(n).replace(/\B(?=(\d{3})+(?!\d))/g, ","); }

  function pct(a, b) { return b ? Math.round(a * 100 / b) + "% of cards" : ""; }

  function pick(btns, attr, value) {
    for (var i = 0; i < btns.length; i++) {
      btns[i].setAttribute("aria-pressed", String(btns[i].getAttribute(attr) === value));
    }
  }

  function td(cls, content) {
    var c = el("td", cls);
    if (typeof content === "string") { c.textContent = content; } else { c.appendChild(content); }
    return c;
  }

  function pill(text, cls) { return el("span", "pill " + cls, text); }

  function fileRef(name) {
    var base = name.replace(/\.[^.]*$/, "").replace(/^unii-/i, "").replace(/-reply$/i, "");
    var m = SHEET_REF.exec(base);
    return m ? m[0] : "";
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

  function rowNode(r, n) {
    var isReply = r[9] === "R";
    var tr = el("tr");
    tr.title = r[6] >= 0 ? folders[r[6]] : "";
    tr.appendChild(td("c-num", String(n)));
    tr.appendChild(td("c-disc", r[3] ? pill(r[3], "p-disc") : EMPTY));
    tr.appendChild(td("c-type", pill(r[2], "p-type")));
    tr.appendChild(td("c-rec", fileRef(r[7]) || r[0] || EMPTY));

    var ref = el("div");
    var main = fileLink(r[8], r[0] || (isReply ? "Reply" : "Open file"), r[7]);
    main.className = "ref-main";
    ref.appendChild(main);
    ref.appendChild(el("span", "ref-title", r[1]));
    if (r[10].length) {
      var links = el("span", "links");
      for (var k = 0; k < r[10].length; k++) {
        links.appendChild(fileLink(r[10][k][1], isReply ? "Title file" : "Other file", r[10][k][0]));
      }
      ref.appendChild(links);
    }
    tr.appendChild(td("c-ref", ref));

    var desc = el("div");
    desc.appendChild(el("span", "t-title", r[1]));
    desc.appendChild(el("span", "t-date", (isReply && r[5]) ? r[5] : (r[4] || EMPTY)));
    tr.appendChild(td("c-desc", desc));

    tr.appendChild(td("c-status", isReply
      ? pill("Sent", "s-sent-pill")
      : pill("Received", "s-recv-pill")));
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
    for (var i = shown; i < end; i++) { frag.appendChild(rowNode(rows[matches[i]], i + 1)); }
    body.appendChild(frag);
    shown = end;
    var left = matches.length - shown;
    more.hidden = left <= 0;
    more.textContent = "Show " + fmt(Math.min(BATCH, left)) + " more (" + fmt(left) + " left)";
    countLine.textContent = filtering
      ? fmt(matches.length) + " rows match · showing " + fmt(shown)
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

  function tally(d) {
    var total = rows.length, sent = 0;
    var count = {"T:All": total, "D:All": total};
    for (var i = 0; i < total; i++) {
      var r = rows[i];
      var tk = "T:" + r[2];
      count[tk] = (count[tk] || 0) + 1;
      if (r[3]) { count["D:" + r[3]] = (count["D:" + r[3]] || 0) + 1; }
      if (r[9] === "R") { sent++; }
    }
    for (var n = 0; n < numbers.length; n++) {
      numbers[n].textContent = fmt(count[numbers[n].getAttribute("data-n")] || 0);
    }
    var titled = d.totals.titled_rows, received = total - sent;
    var stats = {
      "total": [fmt(total), fmt(d.totals.files_on_rows) + " files on these cards"],
      "titled": [fmt(titled), pct(titled, total)],
      "sent": [fmt(sent), pct(sent, total)],
      "received": [fmt(received), pct(received, total)]
    };
    for (var key in stats) {
      document.getElementById("st-" + key).textContent = stats[key][0];
      document.getElementById("st-" + key + "-sub").textContent = stats[key][1];
    }
    drawBar(count, total);
  }

  function drawBar(count, total) {
    var codes = [];
    for (var b = 0; b < typeBtns.length; b++) {
      var code = typeBtns[b].getAttribute("data-type-btn");
      if (code !== "All") { codes.push(code); }
    }
    barEl.textContent = "";
    legendEl.textContent = "";
    for (var c = 0; c < codes.length; c++) {
      var n = count["T:" + codes[c]] || 0;
      if (!n || !total) { continue; }
      var color = COLORS[codes[c]] || "#777777";
      var seg = el("span", "bar-seg");
      seg.style.width = (n * 100 / total).toFixed(3) + "%";
      seg.style.background = color;
      seg.title = codes[c] + ": " + fmt(n);
      barEl.appendChild(seg);
      var li = el("li");
      var sw = el("span", "swatch");
      sw.style.background = color;
      li.appendChild(sw);
      li.appendChild(document.createTextNode(codes[c] + " (" + fmt(n) + ")"));
      legendEl.appendChild(li);
    }
    barTotal.textContent = "Total cards: " + fmt(total);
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
      tally(d);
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


def chip(attr, value, label, key, title="", pressed=False):
    """A filter button; key names the count it shows (data-n), '' for none."""
    count = f'<span class="n" data-n="{esc(key)}">0</span>' if key else ""
    ttl = f' title="{esc(title)}"' if title else ""
    return (f'<button type="button" class="chip" {attr}="{esc(value)}" '
            f'aria-pressed="{"true" if pressed else "false"}"{ttl}>{esc(label)}{count}</button>')


def tab(value, pressed=False):
    return (f'<button type="button" class="tab" data-disc-btn="{esc(value)}" '
            f'aria-pressed="{"true" if pressed else "false"}">{esc(value)}</button>')


def render_page(totals, generated_text, logo_b64):
    display = TYPE_ORDER + [OTHER]
    type_chips = chip("data-type-btn", "All", "All Types", "T:All", pressed=True) + "".join(
        chip("data-type-btn", code, code, f"T:{code}", TYPE_LABELS.get(code, code))
        for code in display)
    disc_chips = chip("data-disc-btn", "All", "All", "D:All", pressed=True) + "".join(
        chip("data-disc-btn", d, d, f"D:{d}", DISC.get(d, d)) for d in DISC_ORDER)
    disc_tabs = tab("All", pressed=True) + "".join(tab(d) for d in DISC_ORDER)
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
<style>{CSS}</style>
</head>
<body>
<header class="top">
  <div class="brand">
    {logo}
    <a class="title-link" href="{esc(ARCHIVE_URL)}" target="_blank" rel="noopener"><h1>CAIRO GATE DASHBOARD</h1></a>
    <p class="updated">Last updated: {esc(generated_text)}</p>
    <p class="totals">{esc(totals_text)}</p>
  </div>
  <div class="tools">
    <div class="search" role="search">
      <label class="sr" for="q">Search code, title, file name or folder name</label>
      <input id="q" type="search" placeholder="Search code, title, file or folder" autocomplete="off" autocapitalize="none" spellcheck="false">
    </div>
    <a class="archive" href="{esc(ARCHIVE_URL)}" target="_blank" rel="noopener">Full archive</a>
  </div>
</header>
<main>
<section class="bar-sec" aria-label="Cards by type">
  <div class="bar-head"><span>Cards by type</span><span id="bar-total"></span></div>
  <div id="bar" class="bar-track" role="img" aria-label="Cards by type"></div>
  <ul id="bar-legend" class="bar-legend"></ul>
</section>
<section class="stats" aria-label="Summary">
  <div class="stat s-total"><p class="stat-label">Total cards</p><p id="st-total" class="stat-num">0</p><p id="st-total-sub" class="stat-sub"></p></div>
  <div class="stat s-titled"><p class="stat-label">With a sheet title</p><p id="st-titled" class="stat-num">0</p><p id="st-titled-sub" class="stat-sub"></p></div>
  <div class="stat s-sent"><p class="stat-label">Sent</p><p id="st-sent" class="stat-num">0</p><p id="st-sent-sub" class="stat-sub"></p></div>
  <div class="stat s-recv"><p class="stat-label">Received</p><p id="st-received" class="stat-num">0</p><p id="st-received-sub" class="stat-sub"></p></div>
</section>
<section class="filters" aria-label="Filters">
  <p class="filter-label">Type</p>
  <div class="chips" role="group" aria-label="File type">{type_chips}</div>
  <p class="filter-label">Discipline</p>
  <div class="chips" role="group" aria-label="Discipline">{disc_chips}</div>
</section>
<section class="listing" aria-label="Archive table">
  <div class="tabs" role="group" aria-label="Discipline tabs">{disc_tabs}</div>
  <p id="count" class="count" aria-live="polite"></p>
  <p id="nomatch" class="nomatch" hidden>No rows match. Try another word, or set the buttons back to All.</p>
  <p id="status" class="status">Loading the table...</p>
  <div id="board" class="tablewrap" hidden>
  <table class="board">
  <caption class="sr">Every file in the archive, one row per card: a file, or a reply with its title file</caption>
  <thead><tr><th scope="col">#</th><th scope="col">Disc.</th><th scope="col">Type</th><th scope="col">Record</th><th scope="col">Reference no. &amp; title</th><th scope="col">Description &amp; date</th><th scope="col">Status</th></tr></thead>
  <tbody id="rows"></tbody>
  </table>
  </div>
  <button type="button" id="more" class="more" hidden>Show more</button>
</section>
</main>
<noscript><p class="status">The table needs JavaScript to show.</p></noscript>
<footer class="legend">
  <p>Record: the code in the file name, or the reference when the file name has none. Reference no.: the reference from the sheets, or from the file name when the sheets do not have it. Description &amp; date: the sheet title, or the file name; the date is the reply's creation date when there is a reply, otherwise the file's creation date. Status: Sent when a reply file exists, Received when only the file exists.</p>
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
