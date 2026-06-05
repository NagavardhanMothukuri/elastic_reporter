# Elastic Reporter — JSON to Excel

Simple Flask app that accepts pasted JSON (report updates), extracts report names and timestamps, converts times to a target timezone, computes frequency, and returns an Excel file with summarized sheets.

Usage:

1. Create a virtual environment and install requirements:

```bash
python -m venv .venv
source .venv/bin/activate
pip install -r requirements.txt
```

2. Run the app:

```bash
python app.py
```

3. Open http://127.0.0.1:5000 in your browser, paste JSON, choose timezone, and download the generated Excel file.

Notes:
- The app attempts to autodiscover name/title and time/updated keys.
- If your JSON has a different structure, paste the array of entries directly.
# elastic_reporter