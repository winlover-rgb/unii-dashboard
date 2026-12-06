# UNII Dashboard
refresh.py reads the CAIRO GATE Drive folder tree (read only, spreadsheets left out) and rebuilds index.html and data.json. Refresh with one command: python3 -I refresh.py
To rebuild from a saved archive list without calling Drive: python3 -I refresh.py --saved-scan PATH
