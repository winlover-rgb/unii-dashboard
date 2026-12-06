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
API = "https://www.googleapis.com/drive/v3/files"
LOGO = os.path.join(HERE, "assets", "logo.jpg")
INDEX_OUT = os.path.join(HERE, "index.html")
DATA_OUT = os.path.join(HERE, "data.json")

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

TYPE_LABELS = {
    "DOC": "Documents",
    "MIR": "Material inspection requests",
    "RFA": "Requests for approval",
    "RFI": "Requests for information",
    "SHD": "Shop drawings",
    "WIR": "Work inspection requests",
}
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


def build_model(files, folder_paths):
    excluded = sum(1 for f in files if f["spreadsheet"])
    kept = [f for f in files if not f["spreadsheet"]]

    tab_names = {}          # tab code -> set of section keys (tuples)
    for p in folder_paths:
        if not p:
            continue
        tab_names.setdefault(p[0], set())
        if len(p) == 2:
            tab_names[p[0]].add((p[1],))
    for f in kept:
        tab = f["path"][0] if f["path"] else "Other files"
        tab_names.setdefault(tab, set()).add(tuple(f["path"][1:2]))

    # group files by tab, section and base name, then apply the UNII pair rule
    groups = {}
    for f in kept:
        tab = f["path"][0] if f["path"] else "Other files"
        key = tuple(f["path"][1:2])
        groups.setdefault((tab, key, tuple(f["path"]), base_name(f["name"])), []).append(f)

    shown = {}  # (tab, key) -> list of item dicts
    for (tab, key, _full, base), items in groups.items():
        reply_files = [i for i in items if is_unii(i["name"])]
        if len(items) >= 2 and len(reply_files) == 1:
            # The UNII-prefixed file is the reply and holds the one link. The other
            # file(s) with the same base name are the title file(s): plain text only.
            reply = reply_files[0]
            title_items = [i for i in items if i is not reply]
            title_files = sorted(i["name"] for i in title_items)
            # RECEIVED is the creation date of the plain title file (the earliest one if
            # there are several), SENT is the creation date of the UNII reply file.
            received_src = min(title_items, key=lambda i: i["created"] or "9999")
            cards = [(reply, base, "Reply", received_src, reply, title_files, [])]
        elif len(items) >= 2:
            # same base name in the same folder (e.g. a PDF and a ZIP): one card.
            # Link the PDF if there is one, otherwise the first file; the rest are plain text.
            link_item = min(items, key=lambda i: (not i["name"].lower().endswith(".pdf"), i["name"]))
            others = sorted(i["name"] for i in items if i is not link_item)
            cards = [(link_item, base, "Open file", link_item, None, [], others)]
        else:
            # a file with no partner keeps its own card, with its own name as the title
            only = items[0]
            cards = [(only, only["name"], "Open file", only, None, [], [])]
        for item, title, label, received_src, sent_src, title_files, others in cards:
            shown.setdefault((tab, key), []).append({
                "name": item["name"],
                "title": title,
                "link_label": label,
                "folder": "/".join(item["path"][2:]),
                "link": item["link"],
                "received": fmt_date(received_src["created"]) if received_src else "—",
                "sent": fmt_date(sent_src["created"]) if sent_src else "—",
                "title_files": title_files,
                "others": others,
            })

    file_counts = collections.Counter(
        ((f["path"][0] if f["path"] else "Other files"), tuple(f["path"][1:2])) for f in kept)
    ordered = [c for c in TYPE_LABELS if c in tab_names]
    ordered += sorted(c for c in tab_names if c not in TYPE_LABELS)

    tabs = []
    total_links = 0
    for i, code in enumerate(ordered):
        keys = sorted(tab_names[code], key=lambda k: (len(k) > 0, k))
        sections = []
        tab_files = 0
        for key in keys:
            items = sorted(shown.get((code, key), []), key=lambda x: (x["folder"], x["name"]))
            n_files = file_counts[(code, key)]
            tab_files += n_files
            total_links += len(items)
            sections.append({"key": list(key), "label": section_label(key), "files": n_files,
                             "items": [{k: v for k, v in it.items() if not k.startswith("_")} for it in items]})
        tabs.append({
            "id": f"t{i}",
            "code": code,
            "label": TYPE_LABELS.get(code, code),
            "files": tab_files,
            "links": sum(len(s["items"]) for s in sections),
            "sections": sections,
        })
    return {
        "tabs": tabs,
        "totals": {
            "files": len(kept),
            "spreadsheets_excluded": excluded,
            "links_shown": total_links,
            "folders": len(folder_paths),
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
html { -webkit-text-size-adjust: 100%; }
body { margin: 0; background: var(--bg); color: var(--ink); font-family: var(--font-text); font-size: 16px; line-height: 1.45; color-scheme: light; }
.sr { position: absolute; width: 1px; height: 1px; opacity: 0; pointer-events: none; }
.top { padding: 20px 16px 16px; background: var(--surface); border-bottom: 1px solid var(--line); }
.logo { display: block; width: min(100%, 220px); height: auto; }
h1 { margin: 14px 0 0; font-size: 2rem; line-height: 1.05; font-weight: 700; letter-spacing: .02em; text-transform: uppercase; overflow-wrap: anywhere; }
.updated { margin: 8px 0 0; color: var(--muted); font-size: .9rem; }
.tabs { display: grid; grid-template-columns: repeat(2, minmax(0, 1fr)); gap: 8px; padding: 12px 16px; border-bottom: 1px solid var(--line); }
.tab { display: flex; flex-direction: column; justify-content: center; min-height: 56px; padding: 8px 10px; border: 1px solid var(--line); border-radius: 8px; background: var(--surface); color: var(--ink); cursor: pointer; min-width: 0; user-select: none; }
.tab b { font-size: 1.3rem; line-height: 1; font-weight: 700; letter-spacing: .03em; }
.tab small { font-size: .85rem; line-height: 1.2; margin-top: 3px; }
.panel { display: none; padding: 16px 16px 4px; }
.panel-head { margin: 0 0 16px; color: var(--muted); font-size: .95rem; }
.sec { margin: 0 0 24px; }
.sec h2 { margin: 0 0 10px; padding-bottom: 6px; border-bottom: 2px solid var(--ink); font-size: 1.25rem; line-height: 1.2; font-weight: 700; overflow-wrap: anywhere; }
.files { list-style: none; margin: 0; padding: 0; display: grid; grid-template-columns: 1fr; gap: 10px; }
.file { background: var(--surface); border: 1px solid var(--line); border-radius: 10px; padding: 12px 14px; min-width: 0; }
.file a { display: block; color: var(--link); font-weight: 600; font-size: .95rem; line-height: 1.4; overflow-wrap: anywhere; text-decoration: underline; text-underline-offset: 3px; }
.card-title { margin: 0 0 6px; font-size: 1rem; line-height: 1.35; font-weight: 700; overflow-wrap: anywhere; }
.file a:focus-visible { outline: 3px solid var(--ink); outline-offset: 3px; border-radius: 4px; }
.dates { display: grid; grid-template-columns: 1fr 1fr; gap: 8px; margin: 10px 0 0; }
.dates div { min-width: 0; }
.dates dt { font-size: .8rem; color: var(--muted); text-transform: uppercase; letter-spacing: .05em; }
.dates dd { margin: 0; font-weight: 600; font-variant-numeric: tabular-nums; }
.where { margin: 6px 0 0; color: var(--muted); font-size: .82rem; overflow-wrap: anywhere; }
.empty { margin: 0; color: var(--muted); }
.legend { margin: 8px 16px 32px; padding-top: 16px; border-top: 1px solid var(--line); color: var(--muted); font-size: .9rem; }
.legend p { margin: 0 0 8px; }
@media (min-width: 640px) {
  .tabs { grid-template-columns: repeat(3, minmax(0, 1fr)); }
  .files { grid-template-columns: repeat(2, minmax(0, 1fr)); }
}
@media (min-width: 900px) {
  .tabs { grid-template-columns: repeat(6, minmax(0, 1fr)); }
  .files { grid-template-columns: repeat(3, minmax(0, 1fr)); }
}
"""


def render_page(model, generated_text, logo_b64):
    tabs = model["tabs"]
    radios = "".join(
        f'<input type="radio" name="tab" id="{t["id"]}"{" checked" if i == 0 else ""} class="sr">'
        for i, t in enumerate(tabs))
    active_css = "\n".join(
        f'#{t["id"]}:checked ~ .tabs label[for="{t["id"]}"] {{ background: var(--accent); color: var(--on-accent); border-color: var(--accent); }}\n'
        f'#{t["id"]}:checked ~ main #p-{t["id"]} {{ display: block; }}\n'
        f'#{t["id"]}:focus-visible ~ .tabs label[for="{t["id"]}"] {{ outline: 3px solid var(--ink); outline-offset: 2px; }}'
        for t in tabs)
    navs = "".join(
        f'<label for="{t["id"]}" class="tab"><b>{esc(t["code"])}</b><small>{esc(t["label"])}</small></label>'
        for t in tabs)

    panels = []
    for t in tabs:
        secs = []
        for s in t["sections"]:
            if s["items"]:
                cards = "".join(
                    f'<li class="file"><h3 class="card-title">{esc(it["title"])}</h3>'
                    f'<a href="{esc(it["link"])}" target="_blank" rel="noopener">{esc(it["link_label"])}</a>'
                    + (f'<p class="where">{esc(it["name"])}</p>' if it["name"] != it["title"] else '') +
                    (f'<p class="where">{esc(it["folder"])}</p>' if it["folder"] else '') +
                    (f'<p class="where">Title file: {esc(", ".join(it["title_files"]))}</p>' if it.get("title_files") else '') +
                    (f'<p class="where">Other files: {esc(", ".join(it["others"]))}</p>' if it.get("others") else '') +
                    f'<dl class="dates"><div><dt>Received</dt><dd>{esc(it["received"])}</dd></div>'
                    f'<div><dt>Sent</dt><dd>{esc(it["sent"])}</dd></div></dl></li>'
                    for it in s["items"])
                body = f'<ul class="files">{cards}</ul>'
            else:
                body = '<p class="empty">No files yet</p>'
            secs.append(f'<section class="sec"><h2>{esc(s["label"])}</h2>{body}</section>')
        if not secs:
            secs.append('<p class="empty">No files yet</p>')
        nf = t["files"]
        head = (f'<p class="panel-head">{nf} file{"s" if nf != 1 else ""} &middot; '
                f'{t["links"]} link{"s" if t["links"] != 1 else ""}</p>')
        panels.append(f'<section class="panel" id="p-{t["id"]}" aria-label="{esc(t["label"])}">{head}{"".join(secs)}</section>')

    logo = (f'<img class="logo" src="data:image/jpeg;base64,{logo_b64}" width="757" height="132" alt="UNII DESIGN logo">'
            if logo_b64 else "")
    tot = model["totals"]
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
<style>{CSS}
{active_css}
</style>
</head>
<body>
{radios}
<header class="top">
  {logo}
  <h1>CAIRO GATE DASHBOARD</h1>
  <p class="updated">Last updated: {esc(generated_text)}</p>
</header>
<nav class="tabs" aria-label="File types">{navs}</nav>
<main>
{"".join(panels)}
</main>
<footer class="legend">
  <p>DOC documents, MIR material inspection requests, RFA requests for approval, RFI requests for information, SHD shop drawings, WIR work inspection requests.</p>
  <p>STR structural, ARC architectural, ELEC electrical, MEC mechanical.</p>
</footer>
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
        files, folder_paths = scan()
    except ScanError as e:
        print(f"Refresh stopped, existing dashboard kept: {e}", file=sys.stderr)
        return 1
    model = build_model(files, folder_paths)
    generated_text = now.strftime("%Y-%m-%d %H:%M UTC")

    logo_b64 = ""
    if os.path.exists(LOGO):
        with open(LOGO, "rb") as fh:
            logo_b64 = base64.b64encode(fh.read()).decode("ascii")

    data = {
        "title": "CAIRO GATE DASHBOARD",
        "generated_at": now.isoformat().replace("+00:00", "Z"),
        **model,
    }
    write_atomic(DATA_OUT, json.dumps(data, ensure_ascii=False, indent=1) + "\n")
    write_atomic(INDEX_OUT, render_page(model, generated_text, logo_b64))

    tot = model["totals"]
    per_tab = ", ".join(f'{t["code"]} {t["files"]}' for t in model["tabs"])
    print(f"Scan done at {generated_text}: {tot['files']} files, "
          f"{tot['spreadsheets_excluded']} spreadsheet files left out, "
          f"{tot['links_shown']} links shown, {tot['folders']} folders. Per tab: {per_tab}.")
    return 0


if __name__ == "__main__":
    sys.exit(main())
