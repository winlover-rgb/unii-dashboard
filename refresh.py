#!/usr/bin/env python3
"""Refresh the CAIRO GATE dashboard from the Drive folder tree.

Run with:  python3 -I refresh.py

Scans the whole Drive tree under the root folder (read only), leaves out
spreadsheet files, and writes index.html and data.json next to this file.
If the scan fails, the existing files are kept as they are.
"""
import base64
import datetime
import html
import json
import os
import collections
import re
import subprocess
import sys
import time
import urllib.parse

HERE = os.path.dirname(os.path.abspath(__file__))
ROOT_ID = "1Tv7227C3cHea3Wdk3QYO5z69QcwQ-8iU"
# The whole archive folder, shown as a plain link at the top of the page.
ARCHIVE_URL = "https://drive.google.com/drive/folders/18sRVeJJfPewsvZ52ZANHBDlxp4SMZG5M"
API = "https://www.googleapis.com/drive/v3/files"
LOGO = os.path.join(HERE, "assets", "logo.jpg")
INDEX_OUT = os.path.join(HERE, "index.html")
DATA_OUT = os.path.join(HERE, "data.json")
# Titles from the document register sheet, made by sheet_titles.py (not in git).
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
FIELDS = ("nextPageToken,files(id,name,mimeType,parents,createdTime,webViewLink,"
          "shortcutDetails,trashed)")

# Type buttons, in the order they show on the page. Any other type code found in
# Drive goes under one "Other" button.
TYPE_ORDER = ["DOC", "MAR", "WIR", "MIR", "SHD", "RFI", "RFA", "ASB", "LTR", "TRN", "NCR", "JSI",
              "CPR", "SNA", "RFC"]
OTHER = "Other"
TYPE_LABELS = {
    "DOC": "Documents",
    "MIR": "Material inspection requests",
    "RFA": "Requests for approval",
    "RFI": "Requests for information",
    "SHD": "Shop drawings",
    "WIR": "Work inspection requests",
}
# Discipline buttons, in the order they show on the page.
DISC_ORDER = ["MEC", "ELEC", "SUR", "STR", "ARC"]
DISC = {"STR": "Structural", "ARC": "Architectural", "ELEC": "Electrical", "MEC": "Mechanical"}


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
        if code in ("429", "500", "502", "503", "504", "000"):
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
    """Walk every folder under the root. Returns (files, folder_paths)."""
    files, folder_paths = [], []
    seen = set()
    stack = [(ROOT_ID, ())]
    while stack:
        folder_id, path = stack.pop()
        if folder_id in seen:
            continue
        seen.add(folder_id)
        for it in list_children(folder_id):
            if it.get("trashed"):
                continue
            if it.get("mimeType") == FOLDER_MIME:
                child = path + (it["name"],)
                folder_paths.append(child)
                stack.append((it["id"], child))
            else:
                files.append({
                    "id": it["id"],
                    "name": it["name"],
                    "mime": effective_mime(it),
                    "path": path,
                    "created": it.get("createdTime"),
                    "link": it.get("webViewLink") or f"https://drive.google.com/file/d/{it['id']}/view",
                    "spreadsheet": is_spreadsheet(it),
                })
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


def section_label(parts):
    if not parts:
        return "Top level"
    return " / ".join(f"{DISC[p]} ({p})" if p in DISC else p for p in parts)


def disc_of(key):
    """Discipline code of a card: the discipline folder it sits in, else empty."""
    return key[0] if key and key[0] in DISC_ORDER else ""


def number_of(ref):
    """The document number: the reference without its revision suffix."""
    return ref.rsplit("-", 1)[0]


def load_sheet_titles():
    """(exact, by_number) from sheet_titles.json. Raises ScanError if missing or unreadable.

    exact: {reference with revision: entry} for the wanted types.
    by_number: {document number: entry}, the row with the newest creation date among
    all revisions of that number.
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
    return exact, by_number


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


def build_model(files, folder_paths, sheet_titles):
    excluded = sum(1 for f in files if f["spreadsheet"])
    kept = [f for f in files if not f["spreadsheet"]]

    def code_of(path):
        # the top folder is the type code; files at the very top have none
        return path[0] if path else "Other files"

    def display_of(code):
        return code if code in TYPE_ORDER else OTHER

    sec_keys = {}  # type code -> set of section keys (tuples)
    for p in folder_paths:
        if not p:
            continue
        sec_keys.setdefault(p[0], set())
        if len(p) == 2:
            sec_keys[p[0]].add((p[1],))
    for f in kept:
        sec_keys.setdefault(code_of(f["path"]), set()).add(tuple(f["path"][1:2]))

    # group files by type code, section and base name, then apply the UNII pair rule
    groups = {}
    for f in kept:
        key = tuple(f["path"][1:2])
        groups.setdefault((code_of(f["path"]), key, tuple(f["path"]), base_name(f["name"])), []).append(f)

    shown = {}  # (type code, section key) -> list of card dicts
    for (code, key, _full, base), items in groups.items():
        reply_files = [i for i in items if is_unii(i["name"])]
        if len(items) >= 2 and len(reply_files) == 1:
            # The UNII-prefixed file is the reply and holds the one link. The other
            # file(s) with the same base name are the title file(s): plain text only.
            reply = reply_files[0]
            title_items = [i for i in items if i is not reply]
            cards = [(reply, base, "Reply", sorted(i["name"] for i in title_items), [])]
        elif len(items) >= 2:
            # same base name in the same folder (e.g. a PDF and a ZIP): one card.
            # Link the PDF if there is one, otherwise the first file; the rest are plain text.
            link_item = min(items, key=lambda i: (not i["name"].lower().endswith(".pdf"), i["name"]))
            others = sorted(i["name"] for i in items if i is not link_item)
            cards = [(link_item, base, "Open file", [], others)]
        else:
            # a file with no partner keeps its own card, with its own name as the title
            only = items[0]
            cards = [(only, only["name"], "Open file", [], [])]
        for item, title, label, title_files, others in cards:
            # The date is the card file's own creation date: the UNII reply for a
            # reply pair, the PDF for a PDF+ZIP card, or the file itself.
            # A card whose reference is on the sheet shows the sheet's title, and the
            # sheet's reference number is shown under it. The revision is ignored when
            # the exact reference is not on the sheet.
            hit, how = find_title(card_ref(item["name"]), *sheet_titles)
            sheet_title = hit["title"] if hit else ""
            shown.setdefault((code, key), []).append({
                "name": item["name"],
                "title": sheet_title or title,
                "sheet_title": sheet_title,
                "ref": hit["ref"] if hit else "",
                "match": how,
                "link_label": label,
                "folder": "/".join(item["path"][2:]),
                "link": item["link"],
                "date": fmt_date(item["created"]),
                "discipline": disc_of(key),
                "title_files": title_files,
                "others": others,
            })

    file_counts = collections.Counter((code_of(f["path"]), tuple(f["path"][1:2])) for f in kept)
    other_codes = sorted(c for c in sec_keys if display_of(c) == OTHER)
    display = list(TYPE_ORDER) + ([OTHER] if other_codes else [])

    tabs = []
    total_links = 0
    for i, disp in enumerate(display):
        codes = other_codes if disp == OTHER else [disp]
        sections = []
        tab_files = 0
        for code in codes:
            for key in sorted(sec_keys.get(code, set()), key=lambda k: (len(k) > 0, k)):
                items = sorted(shown.get((code, key), []), key=lambda x: (x["folder"], x["name"]))
                n_files = file_counts[(code, key)]
                tab_files += n_files
                label = section_label(key)
                if disp == OTHER:
                    label = f"{code} / {label}"
                sections.append({"key": list(key), "label": label, "discipline": disc_of(key),
                                 "files": n_files, "items": items})
        links = sum(len(s["items"]) for s in sections)
        total_links += links
        tab_items = [it for s in sections for it in s["items"]]
        titled = sum(1 for it in tab_items if it["sheet_title"])
        tabs.append({
            "id": f"t{i}",
            "code": disp,
            "label": TYPE_LABELS.get(disp, disp),
            "files": tab_files,
            "links": links,
            "titled": titled,
            "untitled": len(tab_items) - titled,
            "sections": sections,
        })
    all_items = [it for t in tabs for s in t["sections"] for it in s["items"]]
    titled_total = sum(1 for it in all_items if it["sheet_title"])
    titled_exact = sum(1 for it in all_items if it["match"] == "exact")
    return {
        "tabs": tabs,
        "totals": {
            "files": len(kept),
            "spreadsheets_excluded": excluded,
            "links_shown": total_links,
            "cards": len(all_items),
            "titled_cards": titled_total,
            "titled_exact": titled_exact,
            "titled_by_revision": titled_total - titled_exact,
            "untitled_cards": len(all_items) - titled_total,
            "files_on_cards": sum(1 + len(it["title_files"]) + len(it["others"]) for it in all_items),
            "folders": len(folder_paths),
            "other_codes": other_codes,
        },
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
.archive { display: inline-flex; align-items: center; justify-content: center; min-height: 44px; margin: 14px 0 0; padding: 10px 16px; max-width: 100%; background: var(--accent); color: var(--on-accent); border: 1px solid var(--accent); border-radius: 8px; font-weight: 700; letter-spacing: .03em; text-decoration: none; }
.archive:focus-visible { outline: 3px solid var(--ink); outline-offset: 2px; }
.filters { padding: 12px 16px 14px; background: var(--surface); border-bottom: 1px solid var(--line); }
.filter-label { margin: 0 0 6px; color: var(--muted); font-size: .8rem; text-transform: uppercase; letter-spacing: .05em; }
.chips { display: flex; flex-wrap: wrap; gap: 8px; margin: 0 0 12px; }
.chip { min-height: 44px; min-width: 52px; padding: 8px 12px; border: 1px solid var(--line); border-radius: 8px; background: var(--surface); color: var(--ink); font: inherit; font-weight: 700; letter-spacing: .03em; cursor: pointer; user-select: none; }
.chip[aria-pressed="true"] { background: var(--accent); color: var(--on-accent); border-color: var(--accent); }
.chip:focus-visible, .search input:focus-visible { outline: 3px solid var(--ink); outline-offset: 2px; }
.search input { display: block; width: 100%; min-height: 44px; margin: 0; padding: 10px 12px; font: inherit; font-size: 16px; color: var(--ink); background: var(--bg); border: 1px solid var(--line); border-radius: 8px; }
.search input::placeholder { color: var(--muted); }
.panel { padding: 16px 16px 4px; }
.panel-head { margin: 0 0 16px; color: var(--muted); font-size: .95rem; }
.sec { margin: 0 0 24px; }
.sec h2 { margin: 0 0 10px; padding-bottom: 6px; border-bottom: 2px solid var(--ink); font-size: 1.25rem; line-height: 1.2; font-weight: 700; overflow-wrap: anywhere; }
.files { list-style: none; margin: 0; padding: 0; display: grid; grid-template-columns: 1fr; gap: 10px; }
.file { background: var(--surface); border: 1px solid var(--line); border-radius: 10px; padding: 12px 14px; min-width: 0; }
.file a { display: block; color: var(--link); font-weight: 600; font-size: .95rem; line-height: 1.4; overflow-wrap: anywhere; text-decoration: underline; text-underline-offset: 3px; }
.card-title { margin: 0 0 6px; font-size: 1rem; line-height: 1.35; font-weight: 700; overflow-wrap: anywhere; }
.file a:focus-visible { outline: 3px solid var(--ink); outline-offset: 3px; border-radius: 4px; }
.dates { margin: 10px 0 0; }
.dates div { min-width: 0; }
.dates dt { font-size: .8rem; color: var(--muted); text-transform: uppercase; letter-spacing: .05em; }
.dates dd { margin: 0; font-weight: 600; font-variant-numeric: tabular-nums; }
.where { margin: 6px 0 0; color: var(--muted); font-size: .82rem; overflow-wrap: anywhere; }
.empty { margin: 0; color: var(--muted); }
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

SCRIPT = """
(function () {
  var typeBtns = document.querySelectorAll("[data-type-btn]");
  var discBtns = document.querySelectorAll("[data-disc-btn]");
  var box = document.getElementById("q");
  var none = document.getElementById("nomatch");
  var panels = document.querySelectorAll("[data-panel]");
  var type = "All", disc = "All";

  function pick(btns, attr, value) {
    for (var i = 0; i < btns.length; i++) {
      btns[i].setAttribute("aria-pressed", String(btns[i].getAttribute(attr) === value));
    }
  }

  function apply() {
    var text = box.value.trim().toLowerCase();
    var filtering = text !== "" || disc !== "All";
    var visible = 0;
    for (var p = 0; p < panels.length; p++) {
      var panel = panels[p];
      var show = type === "All" ? panel.getAttribute("data-links") !== "0"
                                : panel.getAttribute("data-panel") === type;
      panel.hidden = !show;
      if (!show) { continue; }
      var empty = panel.querySelector("[data-empty]");
      if (empty) { empty.hidden = filtering; }
      var secs = panel.querySelectorAll("[data-sec]");
      for (var s = 0; s < secs.length; s++) {
        var n = 0;
        var cards = secs[s].querySelectorAll("[data-card]");
        for (var c = 0; c < cards.length; c++) {
          var card = cards[c];
          var ok = (disc === "All" || card.getAttribute("data-disc") === disc) &&
                   (text === "" || card.getAttribute("data-search").indexOf(text) !== -1);
          card.hidden = !ok;
          if (ok) { n++; }
        }
        secs[s].hidden = filtering && n === 0;
        visible += n;
      }
    }
    none.hidden = !(filtering && visible === 0);
  }

  for (var i = 0; i < typeBtns.length; i++) {
    typeBtns[i].addEventListener("click", function () {
      type = this.getAttribute("data-type-btn");
      pick(typeBtns, "data-type-btn", type);
      apply();
    });
  }
  for (var j = 0; j < discBtns.length; j++) {
    discBtns[j].addEventListener("click", function () {
      disc = this.getAttribute("data-disc-btn");
      pick(discBtns, "data-disc-btn", disc);
      apply();
    });
  }
  box.addEventListener("input", apply);
  apply();
})();
"""


def render_page(model, generated_text, logo_b64):
    tabs = model["tabs"]
    type_chips = '<button type="button" class="chip" data-type-btn="All" aria-pressed="true">All</button>' + "".join(
        f'<button type="button" class="chip" data-type-btn="{esc(t["code"])}" aria-pressed="false"'
        f' title="{esc(t["label"])}">{esc(t["code"])}</button>'
        for t in tabs)
    disc_chips = '<button type="button" class="chip" data-disc-btn="All" aria-pressed="true">All</button>' + "".join(
        f'<button type="button" class="chip" data-disc-btn="{esc(d)}" aria-pressed="false"'
        f' title="{esc(DISC.get(d, d))}">{esc(d)}</button>'
        for d in DISC_ORDER)

    panels = []
    for t in tabs:
        secs = []
        for s in t["sections"]:
            if s["items"]:
                cards = "".join(
                    f'<li class="file" data-card data-disc="{esc(it["discipline"])}" '
                    f'data-search="{esc(" ".join([it["title"], it["ref"], it["name"], it["folder"], s["label"], *it["title_files"], *it["others"]]).lower())}">'
                    f'<h3 class="card-title">{esc(it["title"])}</h3>'
                    + (f'<p class="where">{esc(it["ref"])}</p>' if it["ref"] else '') +
                    f'<a href="{esc(it["link"])}" target="_blank" rel="noopener">{esc(it["link_label"])}</a>'
                    + (f'<p class="where">{esc(it["name"])}</p>' if it["name"] != it["title"] and not it["ref"] else '') +
                    (f'<p class="where">{esc(it["folder"])}</p>' if it["folder"] else '') +
                    (f'<p class="where">Title file: {esc(", ".join(it["title_files"]))}</p>' if it["title_files"] else '') +
                    (f'<p class="where">Other files: {esc(", ".join(it["others"]))}</p>' if it["others"] else '') +
                    f'<dl class="dates"><div><dt>Date</dt><dd>{esc(it["date"])}</dd></div></dl></li>'
                    for it in s["items"])
                body = f'<ul class="files">{cards}</ul>'
            else:
                body = '<p class="empty">No files yet</p>'
            secs.append(f'<section class="sec" data-sec><h2>{esc(s["label"])}</h2>{body}</section>')
        if not secs:
            secs.append('<p class="empty" data-empty>No files yet</p>')
        nf = t["files"]
        head = (f'<p class="panel-head">{nf} file{"s" if nf != 1 else ""} &middot; '
                f'{t["links"]} link{"s" if t["links"] != 1 else ""}</p>')
        panels.append(
            f'<section class="panel" data-panel="{esc(t["code"])}" data-links="{t["links"]}" '
            f'aria-label="{esc(t["label"])}">{head}{"".join(secs)}</section>')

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
  <a class="archive" href="{esc(ARCHIVE_URL)}" target="_blank" rel="noopener">Full archive</a>
</header>
<section class="filters" aria-label="Filters">
  <p class="filter-label">Type</p>
  <div class="chips" role="group" aria-label="File type">{type_chips}</div>
  <p class="filter-label">Discipline</p>
  <div class="chips" role="group" aria-label="Discipline">{disc_chips}</div>
  <div class="search" role="search">
    <label class="sr" for="q">Search titles, file names and folder names</label>
    <input id="q" type="search" placeholder="Search title, file or folder" autocomplete="off" autocapitalize="none" spellcheck="false">
  </div>
</section>
<main>
<p id="nomatch" class="nomatch" hidden>No files match. Try another word, or set the buttons back to All.</p>
{"".join(panels)}
</main>
<footer class="legend">
  <p>DOC documents, MIR material inspection requests, RFA requests for approval, RFI requests for information, SHD shop drawings, WIR work inspection requests.</p>
  <p>STR structural, ARC architectural, ELEC electrical, MEC mechanical.</p>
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

    logo_b64 = ""
    if os.path.exists(LOGO):
        with open(LOGO, "rb") as fh:
            logo_b64 = base64.b64encode(fh.read()).decode("ascii")

    data = {
        "title": "CAIRO GATE DASHBOARD",
        "archive_url": ARCHIVE_URL,
        "generated_at": now.isoformat().replace("+00:00", "Z"),
        **model,
    }
    write_atomic(DATA_OUT, json.dumps(data, ensure_ascii=False, indent=1) + "\n")
    write_atomic(INDEX_OUT, render_page(model, generated_text, logo_b64))

    tot = model["totals"]
    per_tab = ", ".join(f'{t["code"]} {t["files"]}' for t in model["tabs"])
    per_type = ", ".join(f'{t["code"]} {t["links"]} cards, {t["titled"]} titled' for t in model["tabs"] if t["links"])
    print(f"Scan done at {generated_text}: {tot['files']} files, "
          f"{tot['spreadsheets_excluded']} spreadsheet files left out, "
          f"{tot['cards']} cards, {tot['links_shown']} links shown, "
          f"{tot['files_on_cards']} files on cards, {tot['folders']} folders. "
          f"Titled cards: {tot['titled_cards']} ({tot['titled_exact']} exact, "
          f"{tot['titled_by_revision']} ignoring revision), untitled: {tot['untitled_cards']}. "
          f"Per type with cards: {per_type or 'none'}. "
          f"Other codes: {', '.join(tot['other_codes']) or 'none'}. Per tab: {per_tab}.")
    return 0


if __name__ == "__main__":
    sys.exit(main())
