# UNII Dashboard
refresh.py reads the CAIRO GATE Drive folder tree (read only, spreadsheets and files with "index" in the name left out; the list is HIDDEN_NAME_PATTERNS in refresh.py) and rebuilds index.html and data.json. Refresh with one command: python3 -I refresh.py
To rebuild from a saved archive list without calling Drive: python3 -I refresh.py --saved-scan PATH
