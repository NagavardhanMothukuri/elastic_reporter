import re
import json
from datetime import datetime, timezone
from dateutil import parser as dateparser
import pandas as pd
import io

INPUT = 'sample_pasted.txt'
OUTPUT = 'reports_parsed.xlsx'


def parse_sections(text):
    # Split on lines starting with '# ' to get blocks
    parts = re.split(r"(?m)^# ", text)
    sections = []
    for p in parts:
        p = p.strip()
        if not p:
            continue
        # first token until newline is header
        lines = p.splitlines()
        header = lines[0].strip()
        body = "\n".join(lines[1:]).strip()
        sections.append((header, body))
    return sections


def extract_header_info(header):
    # header format: "3: POST sf_acceptedleadsreport/_search [200 OK]"
    m = re.search(r"POST\s+(.+?)/_search", header)
    report = m.group(1) if m else header
    status_m = re.search(r"\[(\d{3})", header)
    status = status_m.group(1) if status_m else ''
    return report, status


def extract_json_from_body(body):
    if not body:
        return None
    # find first '{' and last '}'
    start = body.find('{')
    end = body.rfind('}')
    if start == -1 or end == -1:
        return None
    js = body[start:end+1]
    try:
        return json.loads(js)
    except Exception:
        # fallback: try to remove trailing commas or weirdness
        try:
            return json.loads(js)
        except Exception:
            return None


def get_latest_from_json(js):
    if not js or not isinstance(js, dict):
        return None
    aggs = js.get('aggregations') or {}
    latest = aggs.get('latest_update') or {}
    if latest is None:
        return None
    # prefer value_as_string
    vas = latest.get('value_as_string')
    val = latest.get('value')
    if vas:
        try:
            dt = dateparser.parse(vas)
            if dt.tzinfo is None:
                dt = dt.replace(tzinfo=timezone.utc)
            return dt.astimezone(timezone.utc)
        except Exception:
            pass
    if val is not None:
        try:
            # value appears to be milliseconds
            ts = float(val) / 1000.0
            return datetime.fromtimestamp(ts, tz=timezone.utc)
        except Exception:
            pass
    return None


def main():
    with open(INPUT, 'r', encoding='utf-8') as f:
        txt = f.read()

    sections = parse_sections(txt)
    rows = []
    for header, body in sections:
        report, status = extract_header_info(header)
        js = extract_json_from_body(body)
        latest_dt = get_latest_from_json(js)
        rows.append({'report': report, 'status': status, 'latest_utc': latest_dt, 'raw_json': js})

    df = pd.DataFrame(rows)

    # normalize
    df['latest_utc'] = pd.to_datetime(df['latest_utc'])
    # converted to local timezone
    df['latest_local'] = df['latest_utc'].apply(lambda x: x.tz_convert(None) if pd.notna(x) else x)

    # group and build summary
    grouped = df.groupby('report').agg(
        Frequency=('report', 'count'),
        First_Updated_UTC=('latest_utc', 'min'),
        Last_Updated_UTC=('latest_utc', 'max'),
        All_Updates_UTC=('latest_utc', lambda x: '\n'.join([v.isoformat() for v in x.dropna().astype(str).tolist()])),
        All_Updates_Local=('latest_local', lambda x: '\n'.join([v.isoformat() for v in x.dropna().astype(str).tolist()]))
    ).reset_index()

    # write excel
    with pd.ExcelWriter(OUTPUT, engine='openpyxl') as writer:
        grouped.to_excel(writer, sheet_name='summary', index=False)
        df.to_excel(writer, sheet_name='entries', index=False)

    print(f'Wrote {OUTPUT}')


if __name__ == '__main__':
    main()
