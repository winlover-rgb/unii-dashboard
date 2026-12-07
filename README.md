# UNII Dashboard
refresh.py reads the CAIRO GATE Drive folder tree (read only, spreadsheets and files with "index" in the name left out; the list is HIDDEN_NAME_PATTERNS in refresh.py) and rebuilds index.html and data.json. Refresh with one command: python3 -I refresh.py
To rebuild from a saved archive list without calling Drive: python3 -I refresh.py --saved-scan PATH
log_sheets.py reads the material and work inspection log workbooks (read only) into log_rows.json, which refresh.py uses for the record, reference, dates, status and the extra columns. Run it first: python3 -I log_sheets.py PATH [PATH ...]
