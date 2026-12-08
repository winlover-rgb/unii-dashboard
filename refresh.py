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
FOLDER_URL = "https://drive.google.com/drive/folders/"
ARCHIVE_URL = FOLDER_URL + ROOT_ID
FILE_URL = "https://drive.google.com/file/d/"
ID_OK = re.compile(r"^[A-Za-z0-9_-]+$")
API = "https://www.googleapis.com/drive/v3/files"
SCAN_WORKERS = 6
LOGO = os.path.join(HERE, "assets", "logo.jpg")
INDEX_OUT = os.path.join(HERE, "index.html")
DATA_OUT = os.path.join(HERE, "data.json")
# Titles from the document register sheets, made by sheet_titles.py (not in git).
SHEET_TITLES = os.path.join(HERE, "sheet_titles.json")
# Material and work inspection log rows, made by log_sheets.py (not in git).
LOG_ROWS = os.path.join(HERE, "log_rows.json")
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
# One colour per type code and per discipline code, used on the type and discipline buttons,
# the type bar, the type code inside the reference number and the discipline pill. Text colours
# are dark enough to read on white. None is red, green, grey or yellow, so the CODE and STATUS
# colours stay distinct from them.
TYPE_COLORS = {"DOC": "#af5109", "MAR": "#0f766e", "WIR": "#2563eb", "SHD": "#7c3aed",
               "RFI": "#cc226d", "MIR": "#7c2d12", "ASB": "#4c1d95", "RFA": "#a21caf",
               "LTR": "#c2410c", "TRN": "#9a3412", "NCR": "#5b21b6", "JSI": "#134e4a",
               "CPR": "#1e40af", "SNA": "#86198f", "RFC": "#0e7490", OTHER: "#4f46e5"}
DISC_COLORS = {"MEC": "#1e3a8a", "ELEC": "#701a75", "SUR": "#831843", "STR": "#0369a1",
               "ARC": "#164e63"}
# Discipline codes as written in the reference numbers.
DISC_BY_CODE = {"ARC": "ARC", "ELE": "ELEC", "ELEC": "ELEC", "MEC": "MEC", "ME": "MEC",
                "SU": "SUR", "SUR": "SUR", "ST": "STR", "STR": "STR"}
# A row stays on the table only when it is in a log workbook and its type and discipline are
# known. Rows left out are only hidden from the board; nothing is moved or deleted in Drive.
KNOWN_TYPES = set(TYPE_ORDER) | {"CRFI"}
KNOWN_DISC = set(DISC_ORDER)
# The board is not published when fewer rows than this would be left.
MIN_ROWS_LEFT = 1000

# Field order of one row in data.json "rows" (kept short to keep the file small).
ROW_FIELDS = ["code", "title", "type", "disc", "received", "sent", "folder", "name", "file_id",
              "kind", "others", "record", "status", "revision", "manufacture", "duration",
              "approval_code"]
# Log columns that a non-material table shows only when the log has them.
LOG_OPTIONAL = {"revision": "revision", "duration": "duration", "code": "approval_code"}
# Status labels from the logs that are kept as the log has them (not CLOSED or WAITING).
LOG_STATUS_CLOSED = {"CLOSE", "CLOSED", "RFI_CLOSE"}
LOG_STATUS_WAITING = {"W", "WAITING", "OPEN"}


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

    Returns (files, folders). Each file record has "folder_id", the id of the folder that
    directly holds it. folders is a list of (path, folder id, parent folder id) triples, one
    per folder under the archive folder. Any failed list call stops the whole scan.
    """
    files, folders = [], []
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
                    folders.append((child, it["id"], folder_id))
                children.append((it["id"], child))
            else:
                rec = {
                    "id": it["id"],
                    "name": it["name"],
                    "mime": effective_mime(it),
                    "path": path,
                    "folder_id": folder_id,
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
    return files, folders


def load_saved_scan(path):
    """(files, folders, read_time) from a saved archive list. No Drive calls.

    The file has the records scan() returns: "files" and "folders" lists. Each file has
    "path" (names) and "folder_id"; each folders entry is {"path": [names], "id": folder id,
    "parent": parent folder id}. read_time is the time the list was saved, in seconds since
    1970 (used as the board's last-updated time).
    """
    try:
        with open(path, encoding="utf-8") as fh:
            data = json.load(fh)
        files = data["files"]
        for f in files:
            f["path"] = tuple(f["path"])
            f["folder_id"] = str(f["folder_id"])
        folders = [(tuple(e["path"]), str(e["id"]), str(e["parent"])) for e in data["folders"]]
    except (OSError, ValueError, KeyError, TypeError):
        raise ScanError("the saved archive list is missing or unreadable")
    if not files:
        raise ScanError("the saved archive list has no files")
    return files, folders, os.path.getmtime(path)


UNII_PREFIX = re.compile(r"^unii-", re.IGNORECASE)
REPLY_SUFFIX = re.compile(r"-reply$", re.IGNORECASE)


def is_unii(name):
    return bool(UNII_PREFIX.match(name))


def base_name(name):
    """File name without the extension, the leading Unii- and the trailing -Reply."""
    stem = name.rsplit(".", 1)[0]
    stem = UNII_PREFIX.sub("", stem, count=1)
    return REPLY_SUFFIX.sub("", stem, count=1)


COPY_NUMBER = re.compile(r"\s*\(\d+\)$")


def group_base(name):
    """The base name a file is paired on. A reply saved as a copy, e.g. "Unii-X (1)-Reply", pairs
    with its title file "X": the copy number after the reference is left out for reply files."""
    base = base_name(name)
    if is_unii(name):
        base = COPY_NUMBER.sub("", base, count=1)
    return base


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


def load_log_rows():
    """The log rows from log_rows.json. Raises ScanError if missing or unreadable."""
    try:
        with open(LOG_ROWS, encoding="utf-8") as fh:
            rows = json.load(fh)["rows"]
    except (OSError, ValueError, KeyError, TypeError):
        raise ScanError("the log rows file is missing or unreadable (run log_sheets.py first)")
    return rows


LOG_REF = re.compile(r"-((?:MAR|WIR|MIR|RFA|RFI|SHD|ASB|DOC)-[A-Z0-9-]*?\d{5})(-\d{2})?$")


def log_keys(ref):
    """(full key, number key) of a reference, without the company prefix.

    full key keeps the revision: MAR-MEC-00016-01. number key drops it: MAR-MEC-00016.
    Both are '' when the reference is not a reference of a logged type.
    """
    m = LOG_REF.search(ref or "")
    if not m:
        return "", ""
    return m.group(1) + (m.group(2) or ""), m.group(1)


def index_log(log_rows):
    """Lookups for matching log rows to cards: exact reference, full key, and number key.

    The full key keeps the revision, so a card takes the log row of its own revision when
    the log has it. The number key (any revision) is the fallback, for the WIR logs that
    have no revision and for cards whose revision is not in the log.
    """
    exact, full, number = {}, {}, {}
    for e in log_rows:
        ref = e.get("ref", "")
        exact.setdefault(ref, []).append(e)
        fk, nk = log_keys(ref)
        if fk:
            # The log keeps the revision in its own column, not in the reference, so the
            # full key is built from that column (a blank revision gives no full key).
            if not LOG_REF.search(ref).group(2) and str(e.get("revision") or "").strip():
                fk = nk + "-%02d" % log_rev(e)
            full.setdefault(fk, []).append(e)
            number.setdefault(nk, []).append(e)
    # A reference can be logged more than once (a first submission, then a later revision
    # with a new CODE). The newest entry comes first, so the card shows the current CODE.
    for lookup in (exact, full, number):
        for hits in lookup.values():
            hits.sort(key=log_recency, reverse=True)
    return exact, full, number


def log_recency(e):
    """Sort key for a log row: higher revision, then later sent, then later received."""
    return (log_rev(e), e.get("sent") or "", e.get("received") or "")


def log_rev(e):
    """The revision of a log row as a number (blank is 0)."""
    try:
        return int(str(e.get("revision") or "0").strip() or 0)
    except ValueError:
        return 0


# Reference parts on a file name or a log reference, read loosely: the type, the discipline
# (ELE and ELEC are the same, ST and STR, ME and MEC, SU and SUR), the number without leading
# zeros and the revision when there is one. The last reference on the name is used.
TOL_REF = re.compile(r"-(MAR|WIR|MIR|RFA|RFI|SHD|ASB|DOC)-(?:(SU|SUR|ST|STR|ARC|ELE|ELEC|ME|MEC)-)?"
                     r"0*(\d{4,6})(?!\d)(?:[ _-]*\(?reply\)?)?(?:[ _-]+(\d{2,3})(?!\d))?", re.IGNORECASE)


def tolerant_key(text):
    """(type, discipline, number, revision) of the last reference in text, or None."""
    stem = re.sub(r"\.[A-Za-z0-9]{2,4}$", "", text or "")
    hits = list(TOL_REF.finditer(stem))
    if not hits:
        return None
    m = hits[-1]
    disc = DISC_BY_CODE.get((m.group(2) or "").upper()) or None
    rev = int(m.group(4)) if m.group(4) else None
    return (m.group(1).upper(), disc, int(m.group(3)), rev)


def tolerant_index(log_rows):
    """Lookups by (type, discipline, number) and by (type, number), for tolerant_match."""
    by_disc, by_num = {}, {}
    for e in log_rows:
        k = tolerant_key(e.get("ref", ""))
        if not k:
            continue
        t, d, n, _r = k
        by_disc.setdefault((t, d, n), []).append(e)
        by_num.setdefault((t, n), []).append(e)
    for lookup in (by_disc, by_num):
        for hits in lookup.values():
            hits.sort(key=log_recency, reverse=True)
    return by_disc, by_num


def tolerant_match(name, index):
    """The log row for a file name when the strict reference does not match, or None."""
    k = tolerant_key(name)
    if not k:
        return None
    t, d, n, r = k
    by_disc, by_num = index
    # The discipline must agree. A log row with no discipline (RFI) matches any name's
    # discipline; a name with no discipline matches the log's rows of that number.
    if d:
        cands = by_disc.get((t, d, n), []) + by_disc.get((t, None, n), [])
    else:
        cands = by_num.get((t, n), [])
    cands.sort(key=log_recency, reverse=True)
    if not cands:
        return None
    if r is not None:
        same = [e for e in cands if log_rev(e) == r]
        if same:
            return same[0]
        earlier = [e for e in cands if log_rev(e) <= r]
        if earlier:
            return earlier[0]
    return cands[0]


def match_log(code, index):
    """The log row for a card's reference, or None: exact, then same revision, then any revision."""
    exact, full, number = index
    if not code:
        return None
    hits = exact.get(code)
    if not hits:
        fk, nk = log_keys(code)
        if full.get(fk):
            return full[fk][0]
        # No row of this revision: take the nearest earlier revision of the document.
        want = int(revision_of(code) or 0)
        earlier = [e for e in number.get(nk, []) if log_rev(e) <= want]
        pool = earlier or number.get(nk, [])
        if pool:
            return max(pool, key=log_rev)
        return None
    return hits[0]


def log_status(raw):
    """CLOSED or WAITING for a log status; other log labels are kept as they are; '' if blank."""
    s = (raw or "").strip()
    if not s:
        return ""
    if s.upper() in LOG_STATUS_CLOSED:
        return "CLOSED"
    if s.upper() in LOG_STATUS_WAITING:
        return "WAITING"
    return s


def revision_of(code):
    """The revision number on a reference (-01 gives '1'), or '' when there is none."""
    m = re.search(r"-(\d{2})$", code or "")
    return str(int(m.group(1))) if m else ""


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
    """Folders as [parent index, name, folder id] rows, parents always before children.

    info maps a Drive folder id to (name, parent folder id). Rows are keyed by folder id, so
    two folders with the same name in the same place each keep their own row and id. The
    archive folder itself is index -1 and has no row.
    """

    def __init__(self, info):
        self.info = info
        self.index = {ROOT_ID: -1}
        self.rows = []

    def get(self, fid):
        if fid in self.index:
            return self.index[fid]
        name, parent = self.info[fid]
        pidx = self.get(parent)
        self.rows.append([pidx, name, fid if ID_OK.match(fid) else None])
        self.index[fid] = len(self.rows) - 1
        return self.index[fid]


def build_model(files, folder_paths, sheet_titles, log_rows):
    """Pairs the files into rows and matches each row to the sheet titles.

    One row is one plain file, one reply with its title file(s), or one same-name group
    (for example a PDF and a ZIP) in the same folder.
    """
    exact, by_number, sheet_summary = sheet_titles
    excluded = sum(1 for f in files if f["spreadsheet"])
    not_sheets = [f for f in files if not f["spreadsheet"]]
    hidden = sum(1 for f in not_sheets if HIDDEN_NAME_RE.search(f["name"]))
    kept = [f for f in not_sheets if not HIDDEN_NAME_RE.search(f["name"])]

    # group files by folder (by folder id) and base name, then apply the UNII pair rule
    groups = {}
    for f in kept:
        groups.setdefault((f["folder_id"], group_base(f["name"])), []).append(f)

    # (link file, title, is a reply, other files, received file, UNII file's creation date)
    # The Modified date is the creation date of the UNII-prefixed file in the same group
    # (the newest one when there are several); '' when the group has no UNII-prefixed file.
    picked = []
    for (_folder, base), items in groups.items():
        reply_files = [i for i in items if is_unii(i["name"])]
        unii_created = max((i["created"] or "" for i in reply_files), default="")
        if len(items) >= 2 and len(reply_files) == 1:
            # The UNII-prefixed file is the reply and holds the first link. The other
            # file(s) with the same base name are the title file(s), plain text only at the
            # top; Received is the oldest title file, Sent is the reply.
            reply = reply_files[0]
            title_items = sorted((i for i in items if i is not reply), key=lambda i: i["name"])
            received = min(title_items, key=lambda i: (i["created"], i["name"]))
            picked.append((reply, base, True, title_items, received, unii_created))
        elif len(items) >= 2:
            # same base name in the same folder (e.g. a PDF and a ZIP): one row.
            # Link the PDF if there is one, otherwise the first file; the rest follow.
            link_item = min(items, key=lambda i: (not i["name"].lower().endswith(".pdf"), i["name"]))
            others = sorted((i for i in items if i is not link_item), key=lambda i: i["name"])
            picked.append((link_item, base, False, others, link_item, unii_created))
        else:
            # a file with no partner keeps its own row, with its own name as the title
            only = items[0]
            picked.append((only, only["name"], False, [], only, unii_created))

    # The document register rows (source "register") give the CS record number of a reference.
    # They fill in the log only where no other log row has the reference (match_log first).
    reg_exact = {}
    for e in log_rows:
        if e.get("source") == "register":
            reg_exact.setdefault(e.get("ref", ""), []).append(e)
    for ref, entries in reg_exact.items():
        entries.sort(key=lambda e: e["record"])
        unique = {}
        for e in entries:
            unique.setdefault(e["record"], e)
        reg_exact[ref] = list(unique.values())
    logged = [e for e in log_rows if e.get("source") != "register"]
    log_index = index_log(logged)
    tol_index = tolerant_index(logged)
    used_logs = set()
    cards_seen = set()
    rows = []
    for link, file_title, is_reply, others, received, unii_created in picked:
        path = tuple(link["path"])
        ref_in_name = card_ref(link["name"])
        # A row whose reference is on the sheet shows the sheet's title and the sheet's
        # reference. The revision is ignored when the exact reference is not on the sheet.
        hit, how = find_title(ref_in_name, exact, by_number)
        # The material and work inspection logs give the record, reference, dates, status
        # and the other columns. Where the log has no value, the file's own date is used.
        cards_seen.add(ref_in_name)
        log = match_log(ref_in_name, log_index) or tolerant_match(link["name"], tol_index)
        from_reg = False
        if not log and reg_exact.get(ref_in_name):
            log = reg_exact[ref_in_name][0]
            from_reg = True
        if log:
            used_logs.add(id(log))
        log = log or {}
        code = log.get("ref") or (hit["ref"] if hit else ref_in_name)
        # Dates come from the archive first (the title file's creation date for Received,
        # the UNII reply file's creation date for Modified). The log's date is used only
        # where the group has no UNII file.
        recv_card = fmt_date(received["created"])
        sent_card = fmt_date(unii_created)
        # A reply exists when the group has a UNII-prefixed file (its Modified date is shown).
        # CLOSED when a reply exists, WAITING otherwise. A log status that says waiting (W,
        # Waiting, Open) gives way to a reply; a CODE of W stays WAITING; other log labels
        # (Contractor_Revision, Pending..., Terminated) are kept as the log has them, except
        # that any row with a CODE of W is WAITING whatever the status says.
        reply_exists = is_reply or bool(unii_created) or bool(log.get("sent"))
        log_code = (log.get("code") or "").strip().upper()
        status = log_status(log.get("status"))
        if reply_exists and log_code != "W" and status in ("", "WAITING"):
            status = "CLOSED"
        status = status or ("CLOSED" if reply_exists else "WAITING")
        if log_code == "W":
            status = "WAITING"
        rows.append({
            "path": path,
            "folder_id": link["folder_id"],
            "name": link["name"],
            "file_id": link["id"],
            "title": hit["title"] if hit else (log.get("title") or file_title),
            "sheet_title": hit["title"] if hit else "",
            "code": code,
            "match": how,
            "log": bool(log),
            "reply": is_reply,
            # Only the matched log row's Record Number; empty when the card has no log row.
            "record": log.get("record", ""),
            "received": recv_card or fmt_date(log.get("received")),
            "sent": sent_card or fmt_date(log.get("sent")),
            "status": status,
            "revision": log.get("revision") or revision_of(code),
            "manufacture": log.get("manufacture", ""),
            "duration": log.get("duration", ""),
            "approval_code": log.get("code", ""),
            "type": type_of(code, path),
            "disc": disc_of(code, path[1:2]),
            "others": [(o["name"], o["id"]) for o in others],
            "card_ref": ref_in_name,
            "from_reg": from_reg,
            "log_dates": (fmt_date(log.get("received")), fmt_date(log.get("sent"))),
        })
    rows, reg_added = apply_register(rows, reg_exact)
    rows.sort(key=lambda r: (r["path"], r["name"]))

    # Only rows in a log workbook with a known type and discipline stay on the table.
    rows_before = len(rows)
    removed_not_logged = sum(1 for r in rows if not r["log"])
    removed_unknown = sum(1 for r in rows if r["log"] and
                          (r["type"] not in KNOWN_TYPES or (r["disc"] and r["disc"] not in KNOWN_DISC)))
    rows = [r for r in rows if r["log"] and r["type"] in KNOWN_TYPES
            and (not r["disc"] or r["disc"] in KNOWN_DISC)]
    rows, duplicates_removed, duplicate_groups = drop_duplicate_rows(rows)
    reg_showing = sum(1 for r in rows if r["card_ref"] in reg_exact
                      and r["record"] in {e["record"] for e in reg_exact[r["card_ref"]]})
    for r in rows:
        r.pop("card_ref", None)
        r.pop("from_reg", None)
        r.pop("log_dates", None)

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
    # Which optional columns (revision, duration, CODE) each log type has, for the tables.
    have = {}
    for e in log_rows:
        if e.get("source") == "register":
            # The register's own columns do not add columns to the log tables.
            continue
        cols = have.setdefault(e.get("type", ""), set())
        cols.update(LOG_OPTIONAL[k] for k in e.get("has", []) if k in LOG_OPTIONAL)
    optional = {t: [f for f in LOG_OPTIONAL.values() if f in cols] for t, cols in have.items()}
    totals.update({
        "log_rows": len(log_rows),
        "log_matched_rows": sum(1 for r in rows if r["log"]),
        "log_unused_rows": len(log_rows) - len(used_logs),
        "rows_closed": sum(1 for r in rows if r["status"] == "CLOSED"),
        "rows_before_removal": rows_before,
        "rows_removed_not_in_log": removed_not_logged,
        "rows_removed_unknown_type": removed_unknown,
        "duplicate_rows_removed": duplicates_removed,
        "duplicate_groups": duplicate_groups,
        "register_rows": sum(len(v) for v in reg_exact.values()),
        "register_refs": len(reg_exact),
        "register_refs_with_file": sum(1 for k in reg_exact if k in cards_seen),
        "register_refs_without_file": sum(1 for k in reg_exact if k not in cards_seen),
        "register_rows_showing_cs": reg_showing,
        "register_rows_added": reg_added,
    })
    return {"types": types, "by_type": by_type, "rows": rows, "totals": totals,
            "optional": optional}


# The fields a duplicate row may fill in on the kept row (only where the rows agree).
MERGE_FIELDS = ("title", "received", "sent", "revision", "manufacture", "duration", "approval_code")


def _fold_copies(rows, idxs, keep):
    """Fold the copies in idxs into rows[keep] and return the indexes of the copies to remove.

    Blank fields on the kept row are filled from the other copies only where those copies agree.
    The other copies' own files, and the files attached to them, are added to the kept row's files
    (no file is lost).
    """
    kept = rows[keep]
    members = [rows[i] for i in idxs]
    for field in MERGE_FIELDS:
        if not kept[field]:
            values = {m[field] for m in members if m[field]}
            if len(values) == 1:
                kept[field] = values.pop()
    seen = {kept["file_id"]} | {fid for _name, fid in kept["others"]}
    for i in idxs:
        if i == keep:
            continue
        m = rows[i]
        for name, fid in [(m["name"], m["file_id"])] + m["others"]:
            if fid not in seen:
                kept["others"].append((name, fid))
                seen.add(fid)
    return [i for i in idxs if i != keep]


def drop_duplicate_rows(rows):
    """Keep one row for each copy of a record. Two kinds of copy are removed.

    1. Same reference, record number and file name. The same file can sit in two archive folders
       (for example an outgoing folder and a revision folder). Each copy got its own row and both
       were matched to the same log row, so the same record showed twice. In this group the kept
       row is the one with a reply file, then CLOSED, then the more complete one, then the one whose
       dates match the log, then the first in path and name order.
    2. A WAITING copy. Rows with the same reference and record number where exactly one row is
       CLOSED with a sent date (a reply exists) and every other row is WAITING with no sent date
       and no reply. The record already has its reply, so the WAITING row is the same record shown
       again under its own file name. The CLOSED row is kept.

    Rows with a different record number are never grouped. Groups where every row has a reply, or
    where the rows do not fit one of the two kinds above, are kept as they are.
    Returns (rows, rows removed, groups with a removal).
    """
    def completeness(r):
        return sum(1 for f in MERGE_FIELDS if r[f])

    def date_matches(r):
        return sum(1 for mine, log in zip((r["received"], r["sent"]), r["log_dates"]) if log and mine == log)

    drop = set()
    removed_groups = 0

    file_groups = {}
    for i, r in enumerate(rows):
        if r["name"]:
            file_groups.setdefault((r["code"], r["record"], r["name"]), []).append(i)
    for idxs in file_groups.values():
        if len(idxs) < 2:
            continue
        keep = max(range(len(idxs)), key=lambda p: (
            rows[idxs[p]]["reply"], rows[idxs[p]]["status"] == "CLOSED", completeness(rows[idxs[p]]),
            date_matches(rows[idxs[p]]), -p))
        drop.update(_fold_copies(rows, idxs, idxs[keep]))
        removed_groups += 1

    record_groups = {}
    for i, r in enumerate(rows):
        if i not in drop and r["record"]:
            record_groups.setdefault((r["code"], r["record"]), []).append(i)
    for idxs in record_groups.values():
        if len(idxs) < 2:
            continue
        closed = [i for i in idxs if rows[i]["status"] == "CLOSED" and rows[i]["sent"]]
        if len(closed) != 1:
            continue
        others = [i for i in idxs if i != closed[0]]
        if any(rows[i]["status"] != "WAITING" or rows[i]["sent"] or rows[i]["reply"] for i in others):
            continue
        drop.update(_fold_copies(rows, idxs, closed[0]))
        removed_groups += 1

    return [r for i, r in enumerate(rows) if i not in drop], len(drop), removed_groups


def apply_register(rows, reg_exact):
    """Give each record number its own row on the references that have register records.

    A reference's rows are its archive file rows, in path and name order. Its record numbers
    are the record of its other log row first (when it has one and it is not from the
    register), then the register's CS numbers. Row i takes record i. A record with no row of
    its own gets a copy of the reference's last row, so every record shows. Rows beyond the
    record numbers keep the record they had. Returns (rows, number of rows added).
    """
    groups = {}
    for r in rows:
        if r["card_ref"] in reg_exact:
            groups.setdefault(r["card_ref"], []).append(r)
    extra = []
    for ref, group in groups.items():
        group.sort(key=lambda r: (r["path"], r["name"]))
        own = []
        for r in group:
            if not r["from_reg"] and r["record"] and r["record"] not in own:
                own.append(r["record"])
        cs = [e["record"] for e in reg_exact[ref]]
        targets = list(dict.fromkeys(own + cs))
        for r, rec in zip(group, targets):
            r["record"] = rec
        for rec in targets[len(group):]:
            copy = dict(group[-1])
            copy["others"] = list(group[-1]["others"])
            copy["record"] = rec
            copy["from_reg"] = True
            extra.append(copy)
    return rows + extra, len(extra)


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
        r["record"],
        r["status"],
        r["revision"],
        r["manufacture"],
        r["duration"],
        r["approval_code"],
    ]


def build_json(model, generated_at, folder_info):
    folder_index = FolderTable(folder_info)
    rows = [row_list(r, folder_index.get(r["folder_id"])) for r in model["rows"]]
    return {
        "title": "CAIRO GATE ALL Discipline LOGS",
        "archive_url": ARCHIVE_URL,
        "folder_url": FOLDER_URL,
        "generated_at": generated_at,
        "totals": model["totals"],
        "row_fields": ROW_FIELDS,
        "optional": model["optional"],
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
h1 { margin: 10px 0 0; font-size: 1.8rem; line-height: 1.05; font-weight: 700; letter-spacing: .02em; text-transform: uppercase; overflow-wrap: anywhere; text-align: center; }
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
.chip:focus-visible, .search input:focus-visible, .more:focus-visible, .board a:focus-visible, .archive:focus-visible { outline: 3px solid var(--ink); outline-offset: 2px; }
.listing { background: var(--surface); border: 1px solid var(--line); border-radius: 10px; overflow: hidden; }
.nomatch { margin: 12px 14px; padding: 14px; background: var(--bg); border: 1px dashed var(--line); border-radius: 10px; color: var(--muted); }
.status { margin: 0; padding: 16px; color: var(--muted); }
.tablewrap { margin-top: 10px; overflow-x: auto; -webkit-overflow-scrolling: touch; border-top: 1px solid var(--line); }
.board { width: 100%; min-width: 980px; border-collapse: collapse; font-size: .9rem; }
.board th { position: sticky; top: 0; z-index: 1; padding: 10px; background: var(--surface-2); color: var(--muted); text-align: left; font-size: .75rem; text-transform: uppercase; letter-spacing: .05em; white-space: nowrap; border-bottom: 1px solid var(--line); }
.board td { padding: 10px; border-bottom: 1px solid var(--line); vertical-align: top; text-align: left; overflow-wrap: anywhere; }
.board .c-num { width: 3.5rem; color: var(--muted); font-weight: 600; font-variant-numeric: tabular-nums; }
.board .c-disc, .board .c-status, .board .c-date, .board .c-rev, .board .c-code, .board .c-man { white-space: nowrap; }
.board .c-rec { width: 1%; color: var(--muted); font-weight: 700; white-space: nowrap; font-variant-numeric: tabular-nums; }
.board th.c-rec, .board th.c-rev { white-space: normal; }
.board .c-rev { width: 1%; }
.board .c-ref { min-width: 15rem; }
.board .c-desc { min-width: 10rem; }
.board .c-desc, .board .c-ref { overflow-wrap: anywhere; }
.pill { display: inline-block; padding: 2px 8px; border: 1px solid; border-radius: 6px; font-size: .8rem; font-weight: 700; letter-spacing: .03em; white-space: nowrap; }
.p-disc { color: var(--ink); border-color: #9aa09c; background: var(--surface); }
.p-type { color: var(--accent); border-color: #e7a3a8; background: #fdf1f2; }
.s-closed-pill { color: #a51b25; border-color: #e7a3a8; background: #fdf1f2; }
.k-c { color: #a51b25; border-color: #e7a3a8; background: #fdf1f2; }
.k-b { color: #1e6b35; border-color: #9fd3ad; background: #e6f5ea; }
.k-d { color: #4a4f4c; border-color: #9aa09c; background: #eef0ed; }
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


def _mix(hex_color, share):
    """The colour mixed with white: share of the colour, the rest white."""
    h = hex_color.lstrip("#")
    parts = [round(int(h[i:i + 2], 16) * share + 255 * (1 - share)) for i in (0, 2, 4)]
    return "#%02x%02x%02x" % tuple(parts)


def colour_css():
    """Colour rules for the type and discipline codes, added after CSS. Text and border use the
    code colour; the tint is a soft background. Pressed filter buttons fill with the colour."""
    rules = [".tk { padding: 0 3px; border-radius: 4px; }"]
    for code, c in TYPE_COLORS.items():
        rules.append(f".tk-{code} {{ color: {c}; background: {_mix(c, 0.08)}; }}")
        rules.append(f".ct-{code} {{ color: {c}; border-color: {c}; }}")
        rules.append(f'.ct-{code}[aria-pressed="true"] {{ background: {c}; border-color: {c}; color: #ffffff; }}')
        rules.append(f'.ct-{code}[aria-pressed="true"] .n {{ background: #ffffff; color: {c}; }}')
    for code, c in DISC_COLORS.items():
        rules.append(f".d-{code} {{ color: {c}; border-color: {_mix(c, 0.45)}; background: {_mix(c, 0.08)}; }}")
        rules.append(f".cd-{code} {{ color: {c}; border-color: {c}; }}")
        rules.append(f'.cd-{code}[aria-pressed="true"] {{ background: {c}; border-color: {c}; color: #ffffff; }}')
        rules.append(f'.cd-{code}[aria-pressed="true"] .n {{ background: #ffffff; color: {c}; }}')
    return "\n".join(rules) + "\n"


# Fills the summary, the type bar and the table from data.json. Row text is set with
# textContent, never as HTML, because file and folder names are data.
SCRIPT = r"""
(function () {
  "use strict";
  var BATCH = 200;
  var archiveUrl = "";
  var folderUrl = "";
  var folderIds = [];
  var EMPTY = "—";
  var COLORS = __TYPE_COLORS__;
  var DISC_COLORS = __DISC_COLORS__;
  var typeBtns = document.querySelectorAll("[data-type-btn]");
  var discBtns = document.querySelectorAll("[data-disc-btn]");
  var numbers = document.querySelectorAll("[data-n]");
  var box = document.getElementById("q");
  var none = document.getElementById("nomatch");
  var board = document.getElementById("board");
  var head = document.getElementById("head");
  var body = document.getElementById("rows");
  var more = document.getElementById("more");
  var status = document.getElementById("status");
  var barEl = document.getElementById("bar");
  var legendEl = document.getElementById("bar-legend");
  var barTotal = document.getElementById("bar-total");
  var shownType = "All", shownDisc = "All";
  var folders = [], rows = [], hay = [], matches = [];
  var shown = 0, filtering = false;
  var optional = {}, curKey = null, curCols = [];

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

  // Opens the folder that holds the row's files. Rows whose folder has no id (or sit in the
  // archive folder itself) open the archive folder.
  function folderLink(label, name, href) {
    var a = el("a", "", label);
    a.href = href;
    a.target = "_blank";
    a.rel = "noopener";
    a.title = name;
    return a;
  }

  function rowFolderUrl(r) {
    var id = r[6] >= 0 ? folderIds[r[6]] : "";
    return id ? folderUrl + id : archiveUrl;
  }

  function folderPaths(list) {
    var out = new Array(list.length);
    for (var f = 0; f < list.length; f++) {
      out[f] = (list[f][0] >= 0 ? out[list[f][0]] + " / " : "") + list[f][1];
    }
    return out;
  }

  function haystack(r) {
    var s = r[0] + " " + r[1] + " " + r[7] + " " + r[11] + " " + r[14] + " " + (r[6] >= 0 ? folders[r[6]] : "");
    for (var k = 0; k < r[10].length; k++) { s += " " + r[10][k][0]; }
    return s.toLowerCase();
  }

  // Table columns. Each entry: header text, cell class, and the function that fills the cell.
  // The one link in the table: the reference opens the folder that holds the row's files.
  // The type code inside the reference (its own dash-separated part) takes the type colour.
  // The text stays the same; only that part is wrapped in a coloured span.
  function refCell(r) {
    var cell = el("div");
    var main = folderLink(r[0] || "Open folder", r[7], rowFolderUrl(r));
    main.className = "ref-main";
    if (r[0]) {
      main.textContent = "";
      var parts = r[0].split("-");
      for (var p = 0; p < parts.length; p++) {
        if (p > 0) { main.appendChild(document.createTextNode("-")); }
        var isType = parts[p] === r[2] && COLORS.hasOwnProperty(r[2]);
        main.appendChild(isType ? el("span", "tk tk-" + r[2], parts[p]) : document.createTextNode(parts[p]));
      }
    }
    cell.appendChild(main);
    return cell;
  }

  // Discipline pill: the discipline colour when the code is one of the known five.
  function discPill(code) {
    var known = DISC_COLORS.hasOwnProperty(code);
    return pill(code, known ? "p-disc d-" + code : "p-disc");
  }

  // Status: CLOSED takes the row's CODE colour (C red, B green, D grey); a blank or other code
  // keeps the CLOSED red. WAITING shows a yellow W; the full word is the tooltip. The row data
  // keeps the word WAITING, so search and counts are unchanged.
  function statusCell(r) {
    var code = (r[16] || "").trim().toUpperCase();
    if (r[12] === "CLOSED") {
      var closedCls = code === "B" ? "k-b" : (code === "D" ? "k-d" : (code === "C" ? "k-c" : "s-closed-pill"));
      return pill(r[12], closedCls);
    }
    if (r[12] === "WAITING") {
      var w = pill("W", "s-recv-pill");
      w.title = "WAITING";
      return w;
    }
    return pill(r[12] || EMPTY, "p-disc");
  }

  // CODE: C in red, B in green, D in grey (any case, spaces ignored). W, and a WAITING row with no
  // code, shows a yellow W. Other codes and blanks stay plain.
  function codeCell(r) {
    var raw = r[16] || "";
    var code = raw.trim().toUpperCase();
    if (code === "C") { return pill(raw.trim(), "k-c"); }
    if (code === "B") { return pill(raw.trim(), "k-b"); }
    if (code === "D") { return pill(raw.trim(), "k-d"); }
    if (code === "W" || (code === "" && r[12] === "WAITING")) { return pill("W", "s-recv-pill"); }
    return raw || EMPTY;
  }

  var COL = {
    record: ["Record Number", "c-rec", function (r) { return r[11] || EMPTY; }],
    reference: ["Reference Number", "c-ref", refCell],
    revision: ["Revision No.", "c-rev", function (r) { return r[13] || EMPTY; }],
    title: ["Title", "c-desc", function (r) { return r[1] || EMPTY; }],
    manufacture: ["Manufacture", "c-man", function (r) { return r[14] || EMPTY; }],
    discipline: ["Discipline", "c-disc", function (r) { return r[3] ? discPill(r[3]) : EMPTY; }],
    received: ["Received Date", "c-date", function (r) { return r[4] || EMPTY; }],
    sent: ["MODIFIED DATE", "c-date", function (r) { return r[5] || EMPTY; }],
    duration: ["Duration", "c-date", function (r) { return r[15] || EMPTY; }],
    approval_code: ["CODE", "c-code", codeCell],
    status: ["Status", "c-status", statusCell]
  };

  var MAR_COLS = ["record", "reference", "revision", "title", "manufacture", "discipline",
    "received", "sent", "duration", "approval_code", "status"];
  var BASE_COLS = ["record", "reference", "title", "received", "sent", "approval_code", "status"];

  // The material table has its own columns. Other types add revision and duration only
  // where the log has them. CODE is on every table, just before Status.
  function columnsFor(type) {
    if (type === "All") { return BASE_COLS; }
    if (type === "MAR") { return MAR_COLS; }
    var have = optional[type] || [];
    var cols = ["record", "reference"];
    if (have.indexOf("revision") !== -1) { cols.push("revision"); }
    cols.push("title", "received", "sent");
    if (have.indexOf("duration") !== -1) { cols.push("duration"); }
    cols.push("approval_code", "status");
    return cols;
  }

  function showHead(cols) {
    var tr = el("tr");
    for (var c = 0; c < cols.length; c++) {
      var th = el("th", COL[cols[c]][1], COL[cols[c]][0]);
      th.setAttribute("scope", "col");
      tr.appendChild(th);
    }
    head.textContent = "";
    head.appendChild(tr);
  }

  function rowNode(r, cols) {
    var tr = el("tr");
    tr.title = r[6] >= 0 ? folders[r[6]] : "";
    for (var c = 0; c < cols.length; c++) {
      var col = COL[cols[c]];
      tr.appendChild(td(col[1], col[2](r)));
    }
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
    for (var i = shown; i < end; i++) { frag.appendChild(rowNode(rows[matches[i]], curCols)); }
    body.appendChild(frag);
    shown = end;
    var left = matches.length - shown;
    more.hidden = left <= 0;
    more.textContent = "Show " + fmt(Math.min(BATCH, left)) + " more (" + fmt(left) + " left)";
  }

  function apply() {
    var q = box.value.trim().toLowerCase();
    filtering = q !== "" || shownType !== "All" || shownDisc !== "All";
    var cols = columnsFor(shownType), key = cols.join(",");
    if (key !== curKey) { curKey = key; curCols = cols; showHead(cols); }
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
      folderIds = d.folders.map(function (f) { return f[2] || ""; });
      folderUrl = d.folder_url;
      archiveUrl = d.archive_url;
      optional = d.optional || {};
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


def chip(attr, value, label, key, title="", pressed=False, extra=""):
    """A filter button; key names the count it shows (data-n), '' for none. extra adds classes."""
    count = f'<span class="n" data-n="{esc(key)}">0</span>' if key else ""
    ttl = f' title="{esc(title)}"' if title else ""
    cls = "chip" + (f" {extra}" if extra else "")
    return (f'<button type="button" class="{cls}" {attr}="{esc(value)}" '
            f'aria-pressed="{"true" if pressed else "false"}"{ttl}>{esc(label)}{count}</button>')


def render_page(totals, generated_text, logo_b64):
    display = TYPE_ORDER + [OTHER]
    type_chips = chip("data-type-btn", "All", "All Types", "T:All", pressed=True) + "".join(
        chip("data-type-btn", code, code, f"T:{code}", TYPE_LABELS.get(code, code),
             extra=f"ct-{code}")
        for code in display)
    disc_chips = chip("data-disc-btn", "All", "All", "D:All", pressed=True) + "".join(
        chip("data-disc-btn", d, d, f"D:{d}", DISC.get(d, d), extra=f"cd-{d}") for d in DISC_ORDER)
    script_text = SCRIPT.replace("__TYPE_COLORS__", json.dumps(TYPE_COLORS)).replace(
        "__DISC_COLORS__", json.dumps(DISC_COLORS))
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
<title>CAIRO GATE ALL Discipline LOGS</title>
<style>{CSS}{colour_css()}</style>
</head>
<body>
<header class="top">
  <div class="brand">
    {logo}
    <a class="title-link" href="{esc(ARCHIVE_URL)}" target="_blank" rel="noopener"><h1>CAIRO GATE ALL Discipline LOGS</h1></a>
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
  <p id="nomatch" class="nomatch" hidden>No rows match. Try another word, or set the buttons back to All.</p>
  <p id="status" class="status">Loading the table...</p>
  <div id="board" class="tablewrap" hidden>
  <table class="board">
  <caption class="sr">Archive files, one row per card. The columns change with the type filter.</caption>
  <thead id="head"></thead>
  <tbody id="rows"></tbody>
  </table>
  </div>
  <button type="button" id="more" class="more" hidden>Show more</button>
</section>
</main>
<noscript><p class="status">The table needs JavaScript to show.</p></noscript>
<footer class="legend">
  <p>Only cards with a row in the material or work inspection logs are shown. Record Number: the record number of the log row with the same reference; empty when the card has no log row. Reference Number: the reference from the log, or from the file name when the log does not have it. Click it to open the folder with the files. Title: the sheet title, or the file name. Received Date: the creation date of the title file, or the log's date when there is no file date. MODIFIED DATE: the creation date of the UNII-named reply file in the same folder, or the log's date when there is no UNII file.</p>
  <p>Status: CLOSED when there is a reply, WAITING when there is none. When the log has a status it is used: Close, CLOSE and Closed show as CLOSED, W and Open as WAITING unless the row has a reply (then CLOSED), and Contractor_Revision and Terminated are shown as the log has them. A row with CODE W is WAITING. CLOSED takes the colour of the row's CODE (red for C, green for B, grey for D; red when the code is blank). WAITING shows as a yellow W (the word WAITING on hover).</p>
  <p>MAR material approvals show the material columns (manufacture, discipline, duration, CODE). WIR work inspection requests and the other types show revision and duration only where the log has them. CODE is on every table: C in red, B in green, D in grey, W in yellow (a WAITING row with no code also shows a yellow W), other codes as the log has them.</p>
  <p>DOC documents, MAR material approvals, MIR material inspection requests, RFA requests for approval, RFI requests for information, SHD shop drawings, WIR work inspection requests, ASB as built, LTR letters, TRN transmittals, NCR non conformance reports, JSI job site instructions, CPR change requests, SNA start new activity, RFC requests for change.</p>
  <p>STR structural, ARC architectural, ELEC electrical, MEC mechanical, SUR survey.</p>
</footer>
<script>{script_text}</script>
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
        log_rows = load_log_rows()
        if args.saved_scan:
            files, folders, read_at = load_saved_scan(args.saved_scan)
            # The board is as new as the saved list, not the time of this build.
            now = datetime.datetime.fromtimestamp(read_at, datetime.timezone.utc).replace(microsecond=0)
            source = "the saved archive list"
        else:
            files, folders = scan()
            source = "Drive"
    except ScanError as e:
        print(f"Refresh stopped, existing board kept: {e}", file=sys.stderr)
        return 1
    folder_paths = [p for p, _, _ in folders]
    folder_info = {fid: (path[-1], parent) for path, fid, parent in folders}
    model = build_model(files, folder_paths, sheet_titles, log_rows)
    if model["totals"]["rows"] < MIN_ROWS_LEFT:
        print(f"Refresh stopped, existing board kept: only {model['totals']['rows']} rows would be "
              f"left on the table (the minimum is {MIN_ROWS_LEFT}).", file=sys.stderr)
        return 1
    generated_text = now.strftime("%Y-%m-%d %H:%M UTC")
    generated_at = now.isoformat().replace("+00:00", "Z")

    logo_b64 = ""
    if os.path.exists(LOGO):
        with open(LOGO, "rb") as fh:
            logo_b64 = base64.b64encode(fh.read()).decode("ascii")

    data = build_json(model, generated_at, folder_info)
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
    print(f"Log rows: {tot['log_rows']}, cards with a log row: {tot['log_matched_rows']}, "
          f"log rows without a card: {tot['log_unused_rows']}, closed rows: {tot['rows_closed']}.")
    print(f"Table: {tot['rows_before_removal']} rows before removal, "
          f"{tot['rows_removed_not_in_log']} removed (not in a log workbook), "
          f"{tot['rows_removed_unknown_type']} removed (unknown type or discipline), "
          f"{tot['duplicate_rows_removed']} duplicate rows removed in {tot['duplicate_groups']} groups, "
          f"{tot['rows']} rows left.")
    return 0


if __name__ == "__main__":
    sys.exit(main())
