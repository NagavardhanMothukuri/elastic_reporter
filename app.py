from flask import Flask, request, render_template_string, send_file
import json
import io
import pandas as pd
from datetime import datetime, timezone
from dateutil import parser as dateparser
from zoneinfo import ZoneInfo

app = Flask(__name__)

INDEX_HTML = """
<!doctype html>
<title>Report JSON to Excel</title>
<h2>Paste JSON report text</h2>
<form id="reportForm" method=post>
	<label>Target Timezone (e.g. UTC, Europe/London, America/New_York):</label>
	<input name=tz value="UTC" required>
	<br/><br/>
	<textarea id="jsontext" name=jsontext rows=20 cols=100 placeholder='Paste JSON here'></textarea>
	<br/>
	<button type=submit>Convert to Excel</button>
</form>
<div id="formError" style="color:darkred;margin-top:8px"></div>
<script>
document.getElementById('reportForm').addEventListener('submit', function (e) {
	var errDiv = document.getElementById('formError');
	errDiv.textContent = '';
	var txt = document.getElementById('jsontext').value.trim();
	if (!txt) {
		errDiv.textContent = 'JSON is required.';
		e.preventDefault();
		return false;
	}
	try {
		JSON.parse(txt);
	} catch (err) {
		// allow top-level non-array objects (server accepts object too), so we only reject unparsable JSON
		errDiv.textContent = 'Invalid JSON: ' + err.message;
		e.preventDefault();
		return false;
	}
});
</script>
<p>Accepted input: JSON array of objects or an object with a list under keys like `reports`/`data`.
The app will try to find name/title and time/updated keys automatically.</p>
"""


def find_list_root(obj, _seen=None):
	# recursively search for a list of entries in the object
	if _seen is None:
		_seen = set()
	try:
		obj_id = id(obj)
	except Exception:
		obj_id = None
	if obj_id is not None and obj_id in _seen:
		return None
	if obj_id is not None:
		_seen.add(obj_id)

	if isinstance(obj, list):
		return obj
	if isinstance(obj, dict):
		# common keys
		for k in ("reports", "data", "items", "updates"):
			v = obj.get(k)
			if isinstance(v, list):
				return v
		# fallback: first list value at this level
		for v in obj.values():
			if isinstance(v, list):
				return v
		# recursive: search nested dicts
		for v in obj.values():
			if isinstance(v, dict):
				found = find_list_root(v, _seen)
				if found:
					return found
	return None


def extract_name_time(entry):
	name = None
	timeval = None
	if not isinstance(entry, dict):
		return None, None
	for k, v in entry.items():
		lk = k.lower()
		if name is None and ("name" in lk or "report" in lk or "title" in lk):
			name = str(v)
		if timeval is None and ("time" in lk or "updated" in lk or "timestamp" in lk or "date" in lk):
			timeval = v
	return name, timeval


def parse_time(val):
	if val is None:
		return None
	# numeric epoch
	try:
		if isinstance(val, (int, float)):
			# treat as seconds if > 1e10 then milliseconds
			ts = float(val)
			if ts > 1e12:
				ts = ts / 1000.0
			return datetime.fromtimestamp(ts, tz=timezone.utc)
	except Exception:
		pass
	try:
		dt = dateparser.parse(str(val))
		if dt.tzinfo is None:
			dt = dt.replace(tzinfo=timezone.utc)
		return dt.astimezone(timezone.utc)
	except Exception:
		return None


@app.route('/', methods=['GET', 'POST'])
def index():
	if request.method == 'GET':
		return render_template_string(INDEX_HTML)

	tz_name = request.form.get('tz', 'UTC')
	jsontext = request.form.get('jsontext', '').strip()
	if not jsontext:
		return 'No JSON provided', 400

	try:
		data = json.loads(jsontext)
	except Exception as e:
		return f'Invalid JSON: {e}', 400

	lst = find_list_root(data) or ([] if isinstance(data, list) else None)
	if lst is None and isinstance(data, dict):
		# maybe top-level dicts are the entries
		lst = [data]
	if lst is None:
		return 'Could not find list of entries in JSON', 400

	rows = []
	for item in lst:
		name, timeval = extract_name_time(item)
		parsed = parse_time(timeval)
		rows.append({
			'raw_name': name or '<unknown>',
			'raw_time': timeval,
			'parsed_utc': parsed,
			'original_entry': json.dumps(item)
		})

	df = pd.DataFrame(rows)
	if df.empty:
		return 'No entries extracted from JSON', 400

	# normalize times and group by name
	df['parsed_utc'] = pd.to_datetime(df['parsed_utc'])
	tz = None
	try:
		tz = ZoneInfo(tz_name)
	except Exception:
		tz = ZoneInfo('UTC')

	df['converted'] = df['parsed_utc'].dt.tz_convert(tz)

	# group
	grouped = df.groupby('raw_name').agg(
		Frequency=('raw_name', 'count'),
		First_Updated_UTC=('parsed_utc', 'min'),
		Last_Updated_UTC=('parsed_utc', 'max'),
		All_Updates_UTC=('parsed_utc', lambda x: '\n'.join(sorted(x.dropna().astype('datetime64[ns, UTC]').astype(str).tolist()))),
		All_Updates_Converted=('converted', lambda x: '\n'.join(sorted(x.dropna().astype(str).tolist())))
	).reset_index().rename(columns={'raw_name': 'Report Name'})

	# convert first/last to target tz
	grouped['First_Updated_Target'] = grouped['First_Updated_UTC'].dt.tz_convert(tz)
	grouped['Last_Updated_Target'] = grouped['Last_Updated_UTC'].dt.tz_convert(tz)

	# reorder columns
	out = grouped[['Report Name', 'Frequency', 'First_Updated_UTC', 'Last_Updated_UTC', 'First_Updated_Target', 'Last_Updated_Target', 'All_Updates_UTC', 'All_Updates_Converted']]

	# create excel in memory
	bio = io.BytesIO()
	with pd.ExcelWriter(bio, engine='openpyxl') as writer:
		out.to_excel(writer, index=False, sheet_name='reports')
		# also add raw entries sheet
		df.to_excel(writer, index=False, sheet_name='raw_entries')
	bio.seek(0)

	filename = f'reports_{datetime.utcnow().strftime("%Y%m%dT%H%M%SZ")}.xlsx'
	return send_file(bio, download_name=filename, as_attachment=True, mimetype='application/vnd.openxmlformats-officedocument.spreadsheetml.sheet')


if __name__ == '__main__':
	app.run(host='0.0.0.0', port=5000, debug=True)

