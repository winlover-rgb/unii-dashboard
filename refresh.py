#!/usr/bin/env python3
"""Refresh the CAIRO GATE dashboard from the full archive folder on Drive.

Run with:  python3 -I refresh.py

Scans the whole archive folder tree (read only, parallel list calls), leaves out
spreadsheet files and trashed items, and writes index.html (the page shell) and
data.json (the cards) next to this file. The page loads data.json and shows the
cards in batches. If the scan fails, the existing files are kept as they are.
"""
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

# Type buttons, in the order they show on the page. A card's type is the type code in its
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

# Field order of one card in data.json "cards" (kept short to keep the file small).
CARD_FIELDS = ["title", "code", "match", "name", "folder", "file_id", "label", "date", "disc",
               "title_files", "others"]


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
        return "—"
    try:
        d = datetime.date.fromisoformat(iso[:10])
    except ValueError:
        return "—"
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
    """The reference on a card's file name, or '' when there is none."""
    m = SHEET_REF.search(base_name(name))
    return m.group(0) if m else ""


def find_title(ref, exact, by_number):
    """(entry, how) for a card reference. how is 'exact', 'revision' or ''.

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
    """Type code of a card: from its reference number, else its top folder, else Other."""
    parts = ref.split("-") if ref else []
    if len(parts) > 4 and parts[4] in TYPE_ORDER:
        return parts[4]
    if folder and folder[0] in TYPE_BY_FOLDER:
        return TYPE_BY_FOLDER[folder[0]]
    return OTHER


def disc_of(ref, folder):
    """Discipline code of a card: from its reference number, else from its folder names, else ''."""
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
    exact, by_number, sheet_summary = sheet_titles
    excluded = sum(1 for f in files if f["spreadsheet"])
    kept = [f for f in files if not f["spreadsheet"]]

    # group files by folder and base name, then apply the UNII pair rule
    groups = {}
    for f in kept:
        groups.setdefault((tuple(f["path"]), base_name(f["name"])), []).append(f)

    picked = []  # (item, title, label, title_files, others)
    for (_path, base), items in groups.items():
        reply_files = [i for i in items if is_unii(i["name"])]
        if len(items) >= 2 and len(reply_files) == 1:
            # The UNII-prefixed file is the reply and holds the one link. The other
            # file(s) with the same base name are the title file(s): plain text only.
            reply = reply_files[0]
            title_items = [i for i in items if i is not reply]
            picked.append((reply, base, "Reply", sorted(i["name"] for i in title_items), []))
        elif len(items) >= 2:
            # same base name in the same folder (e.g. a PDF and a ZIP): one card.
            # Link the PDF if there is one, otherwise the first file; the rest are plain text.
            link_item = min(items, key=lambda i: (not i["name"].lower().endswith(".pdf"), i["name"]))
            others = sorted(i["name"] for i in items if i is not link_item)
            picked.append((link_item, base, "Open file", [], others))
        else:
            # a file with no partner keeps its own card, with its own name as the title
            only = items[0]
            picked.append((only, only["name"], "Open file", [], []))

    cards = []
    for item, title, label, title_files, others in picked:
        path = tuple(item["path"])
        ref_in_name = card_ref(item["name"])
        # A card whose reference is on the sheet shows the sheet's title and the sheet's
        # reference. The revision is ignored when the exact reference is not on the sheet.
        hit, how = find_title(ref_in_name, exact, by_number)
        code = hit["ref"] if hit else ref_in_name
        cards.append({
            "path": path,
            "name": item["name"],
            "file_id": item["id"],
            "title": hit["title"] if hit else title,
            "sheet_title": hit["title"] if hit else "",
            "code": code,
            "match": how,
            "label": label,
            "date": fmt_date(item["created"]),
            "type": type_of(code, path),
            "disc": disc_of(code, path[1:2]),
            "title_files": title_files,
            "others": others,
        })

    by_type = {}
    for c in cards:
        by_type.setdefault(c["type"], []).append(c)
    for code in by_type:
        by_type[code].sort(key=lambda c: (c["path"], c["name"]))

    code_counts = collections.Counter(c["code"] for c in cards if c["code"])
    shared_codes = sum(1 for n in code_counts.values() if n > 1)
    shared_cards = sum(n for n in code_counts.values() if n > 1)

    types = []
    for code in TYPE_ORDER + [OTHER]:
        items = by_type.get(code, [])
        titled = sum(1 for c in items if c["sheet_title"])
        types.append({
            "code": code,
            "label": TYPE_LABELS.get(code, code),
            "files": sum(1 + len(c["title_files"]) + len(c["others"]) for c in items),
            "cards": len(items),
            "titled": titled,
            "untitled": len(items) - titled,
        })
    all_cards = cards
    titled_total = sum(1 for c in all_cards if c["sheet_title"])
    titled_exact = sum(1 for c in all_cards if c["match"] == "exact")
    totals = {
        "files": len(kept),
        "spreadsheets_excluded": excluded,
        "folders": len(folder_paths),
        "cards": len(all_cards),
        "links": len(all_cards),
        "titled_cards": titled_total,
        "titled_exact": titled_exact,
        "titled_by_revision": titled_total - titled_exact,
        "untitled_cards": len(all_cards) - titled_total,
        "cards_with_code": sum(1 for c in all_cards if c["code"]),
        "files_on_cards": sum(1 + len(c["title_files"]) + len(c["others"]) for c in all_cards),
        "codes_on_more_than_one_card": shared_codes,
        "cards_sharing_a_code": shared_cards,
        "sheet_duplicated_references": sheet_summary.get("duplicated_references", 0),
        "sheet_conflicting_duplicates": len(sheet_summary.get("conflicting_duplicates", [])),
        "sheet_numbers_with_different_titles": len(sheet_summary.get("numbers_with_different_titles", [])),
        "sheet_unusable_reference_cells": sheet_summary.get("unusable_reference_cells", 0),
    }
    return {"types": types, "by_type": by_type, "totals": totals}


def card_row(c, folder_index):
    """One card as a short list, in CARD_FIELDS order."""
    return [
        c["title"],
        c["code"],
        {"exact": "e", "revision": "r"}.get(c["match"], ""),
        c["name"],
        folder_index,
        c["file_id"],
        "R" if c["label"] == "Reply" else "O",
        c["date"],
        c["disc"],
        " | ".join(c["title_files"]),
        " | ".join(c["others"]),
    ]


def build_json(model, generated_at):
    folder_index = FolderTable()
    cards = {}
    for code, items in model["by_type"].items():
        cards[code] = [card_row(c, folder_index.get(c["path"])) for c in items]
    return {
        "title": "CAIRO GATE DASHBOARD",
        "archive_url": ARCHIVE_URL,
        "generated_at": generated_at,
        "totals": model["totals"],
        "card_fields": CARD_FIELDS,
        "types": model["types"],
        "folders": folder_index.rows,
        "cards": cards,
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
.filters { padding: 12px 16px 14px; background: var(--surface); border-bottom: 1px solid var(--line); }
.filter-label { margin: 0 0 6px; color: var(--muted); font-size: .8rem; text-transform: uppercase; letter-spacing: .05em; }
.chips { display: flex; flex-wrap: wrap; gap: 8px; margin: 0 0 12px; }
.chip { min-height: 44px; min-width: 52px; padding: 8px 12px; border: 1px solid var(--line); border-radius: 8px; background: var(--surface); color: var(--ink); font: inherit; font-weight: 700; letter-spacing: .03em; cursor: pointer; user-select: none; }
.chip[aria-pressed="true"] { background: var(--accent); color: var(--on-accent); border-color: var(--accent); }
.chip:focus-visible, .search input:focus-visible, .more:focus-visible { outline: 3px solid var(--ink); outline-offset: 2px; }
.search input { display: block; width: 100%; min-height: 44px; margin: 0; padding: 10px 12px; font: inherit; font-size: 16px; color: var(--ink); background: var(--bg); border: 1px solid var(--line); border-radius: 8px; }
.search input::placeholder { color: var(--muted); }
.count { margin: 10px 0 0; color: var(--muted); font-size: .9rem; min-height: 1.2em; }
.panel { padding: 16px 16px 4px; }
.sec { margin: 0 0 24px; }
.sec h2 { margin: 0 0 4px; padding-bottom: 6px; border-bottom: 2px solid var(--ink); font-size: 1.25rem; line-height: 1.2; font-weight: 700; overflow-wrap: anywhere; }
.panel-head { margin: 6px 0 10px; color: var(--muted); font-size: .92rem; }
.files { list-style: none; margin: 0; padding: 0; display: grid; grid-template-columns: 1fr; gap: 10px; }
.file { background: var(--surface); border: 1px solid var(--line); border-radius: 10px; padding: 12px 14px; min-width: 0; }
.file a { display: inline-block; margin-top: 6px; min-height: 44px; line-height: 44px; color: var(--link); font-weight: 600; font-size: .95rem; overflow-wrap: anywhere; text-decoration: underline; text-underline-offset: 3px; }
.file a:focus-visible { outline: 3px solid var(--ink); outline-offset: 3px; border-radius: 4px; }
.card-title { margin: 0 0 4px; font-size: 1rem; line-height: 1.35; font-weight: 700; overflow-wrap: anywhere; }
.code { margin: 0; font-size: .88rem; font-weight: 600; font-variant-numeric: tabular-nums; overflow-wrap: anywhere; }
.where { margin: 4px 0 0; color: var(--muted); font-size: .82rem; overflow-wrap: anywhere; }
.dates { margin: 6px 0 0; font-size: .85rem; color: var(--muted); font-variant-numeric: tabular-nums; }
.more { display: block; width: 100%; min-height: 44px; margin: 12px 0 0; padding: 10px 16px; background: var(--surface); color: var(--ink); border: 1px solid var(--ink); border-radius: 8px; font: inherit; font-weight: 700; cursor: pointer; }
.empty { margin: 0; color: var(--muted); }
.status { margin: 0; padding: 16px; color: var(--muted); }
.nomatch { margin: 0 0 16px; padding: 14px; background: var(--surface); border: 1px dashed var(--line); border-radius: 10px; color: var(--muted); }
.legend { margin: 8px 16px 32px; padding-top: 16px; border-top: 1px solid var(--line); color: var(--muted); font-size: .9rem; }
.legend p { margin: 0 0 8px; }
@media (min-width: 640px) {
  .files { grid-template-columns: repeat(2, minmax(0, 1fr)); }
}
@media (min-width: 900px) {
  .files { grid-template-columns: repeat(3, minmax(0, 1fr)); }
}
"""

# Shows the cards from data.json in batches of BATCH per type. Card text is set with
# textContent, never as HTML, because file and folder names are data.
SCRIPT = """
(function () {
  "use strict";
  var BATCH = 30;
  var FILE_URL = "https://drive.google.com/file/d/";
  var typeBtns = document.querySelectorAll("[data-type-btn]");
  var discBtns = document.querySelectorAll("[data-disc-btn]");
  var box = document.getElementById("q");
  var none = document.getElementById("nomatch");
  var holder = document.getElementById("sections");
  var status = document.getElementById("status");
  var countLine = document.getElementById("count");
  var shownType = "All", shownDisc = "All";
  var paths = [], sections = [];

  function el(tag, cls, s) {
    var e = document.createElement(tag);
    if (cls) { e.className = cls; }
    if (s !== undefined) { e.textContent = s; }
    return e;
  }

  function pick(btns, attr, value) {
    for (var i = 0; i < btns.length; i++) {
      btns[i].setAttribute("aria-pressed", String(btns[i].getAttribute(attr) === value));
    }
  }

  function cardNode(c) {
    var li = el("li", "file");
    li.appendChild(el("h3", "card-title", c[0]));
    li.appendChild(el("p", "code", "Code: " + (c[1] || "\\u2014")));
    if (c[2] === "" && c[3] && c[3] !== c[0]) { li.appendChild(el("p", "where", c[3])); }
    if (c[4] >= 0) { li.appendChild(el("p", "where", paths[c[4]])); }
    if (c[9]) { li.appendChild(el("p", "where", "Title file: " + c[9])); }
    if (c[10]) { li.appendChild(el("p", "where", "Other files: " + c[10])); }
    var a = el("a", "", c[6] === "R" ? "Reply" : "Open file");
    a.href = FILE_URL + c[5] + "/view";
    a.target = "_blank";
    a.rel = "noopener";
    li.appendChild(a);
    li.appendChild(el("p", "dates", "Date: " + c[7]));
    return li;
  }

  function renderMore(s) {
    var total = s.matches.length;
    var end = Math.min(s.limit, total);
    var frag = document.createDocumentFragment();
    for (var i = s.rendered; i < end; i++) { frag.appendChild(cardNode(s.matches[i])); }
    s.ul.appendChild(frag);
    s.rendered = end;
    var left = total - end;
    var line = s.files + " files \\u00b7 " + s.cards + " cards";
    if (s.filtering) { line += " \\u00b7 " + total + " match"; }
    if (end < total) { line += " \\u00b7 showing " + end; }
    s.meta.textContent = line;
    s.more.hidden = left <= 0;
    s.more.textContent = "Show " + Math.min(BATCH, left) + " more (" + left + " left)";
  }

  function buildSections(d) {
    holder.textContent = "";
    sections = [];
    for (var t = 0; t < d.types.length; t++) {
      var info = d.types[t];
      var sec = el("section", "sec");
      sec.appendChild(el("h2", "", info.code + " \\u00b7 " + info.label));
      var meta = el("p", "panel-head", "");
      var ul = el("ul", "files");
      var empty = el("p", "empty", "No files yet");
      var more = el("button", "more", "");
      more.type = "button";
      sec.appendChild(meta);
      sec.appendChild(ul);
      sec.appendChild(empty);
      sec.appendChild(more);
      holder.appendChild(sec);
      var cards = (d.cards && d.cards[info.code]) || [];
      var s = {
        code: info.code, cards: cards.length, files: info.files, sec: sec, meta: meta, ul: ul,
        empty: empty, more: more, list: cards, search: [], matches: [], rendered: 0,
        limit: BATCH, filtering: false
      };
      for (var i = 0; i < cards.length; i++) {
        var c = cards[i];
        s.search.push((c[0] + " " + c[1] + " " + c[3] + " " + (c[4] >= 0 ? paths[c[4]] : "") + " " +
                       c[9] + " " + c[10]).toLowerCase());
      }
      more.addEventListener("click", (function (sv) {
        return function () { sv.limit += BATCH; renderMore(sv); };
      })(s));
      sections.push(s);
    }
  }

  function apply() {
    var q = box.value.trim().toLowerCase();
    var filtering = q !== "" || shownDisc !== "All";
    var matched = 0;
    for (var k = 0; k < sections.length; k++) {
      var s = sections[k];
      var show = shownType === "All" || shownType === s.code;
      s.sec.hidden = !show;
      if (!show) { continue; }
      var m = [];
      for (var i = 0; i < s.list.length; i++) {
        var c = s.list[i];
        if (shownDisc !== "All" && c[8] !== shownDisc) { continue; }
        if (q !== "" && s.search[i].indexOf(q) === -1) { continue; }
        m.push(c);
      }
      s.matches = m;
      s.filtering = filtering;
      s.limit = BATCH;
      s.rendered = 0;
      s.ul.textContent = "";
      s.empty.hidden = s.list.length !== 0 || filtering;
      s.sec.hidden = filtering && m.length === 0;
      matched += m.length;
      renderMore(s);
    }
    none.hidden = !(filtering && matched === 0);
    countLine.textContent = filtering ? matched + " cards match" : "";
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

  fetch("data.json")
    .then(function (r) { if (!r.ok) { throw new Error("load"); } return r.json(); })
    .then(function (d) {
      paths = new Array(d.folders.length);
      for (var f = 0; f < d.folders.length; f++) {
        var row = d.folders[f];
        paths[f] = (row[0] >= 0 ? paths[row[0]] + " / " : "") + row[1];
      }
      buildSections(d);
      status.hidden = true;
      apply();
    })
    .catch(function () {
      status.textContent = "The card list could not be loaded. Please try again later.";
      status.hidden = false;
    });
})();
"""


def render_page(model_totals, types, generated_text, logo_b64):
    display = TYPE_ORDER + [OTHER]
    type_chips = '<button type="button" class="chip" data-type-btn="All" aria-pressed="true">All</button>' + "".join(
        f'<button type="button" class="chip" data-type-btn="{esc(code)}" aria-pressed="false"'
        f' title="{esc(TYPE_LABELS.get(code, code))}">{esc(code)}</button>'
        for code in display)
    disc_chips = '<button type="button" class="chip" data-disc-btn="All" aria-pressed="true">All</button>' + "".join(
        f'<button type="button" class="chip" data-disc-btn="{esc(d)}" aria-pressed="false"'
        f' title="{esc(DISC.get(d, d))}">{esc(d)}</button>'
        for d in DISC_ORDER)
    t = model_totals
    totals_text = (f"{t['files']:,} files · {t['folders']:,} folders · {t['cards']:,} cards · "
                   f"{t['titled_cards']:,} with a sheet title · {t['untitled_cards']:,} without")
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
  <p class="filter-label">Type</p>
  <div class="chips" role="group" aria-label="File type">{type_chips}</div>
  <p class="filter-label">Discipline</p>
  <div class="chips" role="group" aria-label="Discipline">{disc_chips}</div>
  <div class="search" role="search">
    <label class="sr" for="q">Search titles, codes, file names and folder names</label>
    <input id="q" type="search" placeholder="Search title, code, file or folder" autocomplete="off" autocapitalize="none" spellcheck="false">
  </div>
  <p id="count" class="count" aria-live="polite"></p>
</section>
<main>
<p id="nomatch" class="nomatch" hidden>No files match. Try another word, or set the buttons back to All.</p>
<div id="sections" class="panel"><p id="status" class="status">Loading the cards...</p></div>
</main>
<noscript><p class="status">The card list needs JavaScript to show.</p></noscript>
<footer class="legend">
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


def main():
    now = datetime.datetime.now(datetime.timezone.utc).replace(microsecond=0)
    try:
        sheet_titles = load_sheet_titles()
        files, folder_paths = scan()
    except ScanError as e:
        print(f"Refresh stopped, existing dashboard kept: {e}", file=sys.stderr)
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
    write_atomic(INDEX_OUT, render_page(model["totals"], model["types"], generated_text, logo_b64))

    tot = model["totals"]
    per_type = ", ".join(f'{t["code"]} {t["cards"]} cards, {t["titled"]} titled' for t in model["types"] if t["cards"])
    print(f"Scan done at {generated_text}: {tot['files']} files, "
          f"{tot['spreadsheets_excluded']} spreadsheet files left out, "
          f"{tot['cards']} cards, {tot['links']} links, "
          f"{tot['files_on_cards']} files on cards, {tot['folders']} folders. "
          f"Titled cards: {tot['titled_cards']} ({tot['titled_exact']} exact, "
          f"{tot['titled_by_revision']} ignoring revision), untitled: {tot['untitled_cards']}, "
          f"cards with a code: {tot['cards_with_code']}, "
          f"codes on more than one card: {tot['codes_on_more_than_one_card']}. "
          f"Sheet duplicates: {tot['sheet_duplicated_references']} "
          f"({tot['sheet_conflicting_duplicates']} conflicting), unusable reference cells: "
          f"{tot['sheet_unusable_reference_cells']}. "
          f"Per type: {per_type or 'none'}.")
    return 0


if __name__ == "__main__":
    sys.exit(main())
