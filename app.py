from flask import Flask, request, jsonify, send_file, render_template_string
import requests
from bs4 import BeautifulSoup
import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter
import io
import json
from datetime import datetime

app = Flask(__name__)

HTML = """
<!DOCTYPE html>
<html>
<head>
<meta name="viewport" content="width=device-width, initial-scale=1">
<title>Lattoo → Excel</title>
<style>
* { box-sizing: border-box; margin: 0; padding: 0; }
body { font-family: Arial, sans-serif; background: #0f1923; color: #e0e0e0; min-height: 100vh; padding: 20px; }
.container { max-width: 600px; margin: 0 auto; }
h1 { color: #2196F3; font-size: 22px; margin-bottom: 4px; }
p.sub { color: #888; font-size: 13px; margin-bottom: 24px; }
.card { background: #1a2535; border-radius: 12px; padding: 20px; margin-bottom: 16px; border: 1px solid #2a3a50; }
.card h3 { color: #64B5F6; font-size: 14px; margin-bottom: 12px; text-transform: uppercase; letter-spacing: 1px; }
label { font-size: 13px; color: #aaa; display: block; margin-bottom: 6px; }
input, textarea, select { width: 100%; background: #0f1923; border: 1px solid #2a3a50; border-radius: 8px; padding: 10px 12px; color: #fff; font-size: 13px; margin-bottom: 14px; }
textarea { height: 80px; resize: vertical; font-family: monospace; font-size: 11px; }
select option { background: #1a2535; }
.btn { width: 100%; padding: 14px; background: #2196F3; color: #fff; border: none; border-radius: 8px; font-size: 16px; font-weight: bold; cursor: pointer; transition: background 0.2s; }
.btn:hover { background: #1565C0; }
.btn:disabled { background: #444; cursor: not-allowed; }
.status { margin-top: 16px; padding: 14px; border-radius: 8px; font-size: 14px; display: none; }
.status.success { background: #1B5E20; border: 1px solid #4CAF50; color: #A5D6A7; }
.status.error { background: #4E342E; border: 1px solid #EF5350; color: #FFCDD2; }
.status.loading { background: #0D47A1; border: 1px solid #2196F3; color: #BBDEFB; }
.tip { font-size: 11px; color: #666; margin-top: -10px; margin-bottom: 14px; }
</style>
</head>
<body>
<div class="container">
  <h1>💧 Lattoo → Excel</h1>
  <p class="sub">Automatic data fetch & Excel generation</p>

  <div class="card">
    <h3>🔑 Session Cookie</h3>
    <label>Apna cookie paste karo</label>
    <textarea id="cookie" placeholder="PHPSESSID=abc123...; XSRF-TOKEN=eyJ..."></textarea>
    <p class="tip">⚠️ Cookie 8-10 ghante baad expire ho jaata hai — phir se login karke copy karna hoga</p>
  </div>

  <div class="card">
    <h3>📊 Report Settings</h3>
    <label>Report Type</label>
    <select id="report_type">
      <option value="consumption">Per Meter Consumption</option>
    </select>
    <label>Start Date</label>
    <input type="date" id="from_date">
    <label>End Date</label>
    <input type="date" id="to_date">
  </div>

  <button class="btn" onclick="fetchData()" id="fetchBtn">⬇️ Fetch & Download Excel</button>
  <div class="status" id="status"></div>
</div>

<script>
// Set default dates (current month)
const today = new Date();
const firstDay = new Date(today.getFullYear(), today.getMonth(), 1);
document.getElementById('to_date').value = today.toISOString().split('T')[0];
document.getElementById('from_date').value = firstDay.toISOString().split('T')[0];

async function fetchData() {
  const cookie = document.getElementById('cookie').value.trim();
  const from_date = document.getElementById('from_date').value;
  const to_date = document.getElementById('to_date').value;

  if (!cookie) { showStatus('Cookie paste karo pehle!', 'error'); return; }
  if (!from_date || !to_date) { showStatus('Date select karo!', 'error'); return; }

  showStatus('⏳ Lattoo se data fetch ho raha hai...', 'loading');
  document.getElementById('fetchBtn').disabled = true;

  try {
    const res = await fetch('/fetch-excel', {
      method: 'POST',
      headers: { 'Content-Type': 'application/json' },
      body: JSON.stringify({ cookie, from_date, to_date })
    });

    if (!res.ok) {
      const err = await res.json();
      showStatus('❌ Error: ' + err.error, 'error');
      return;
    }

    const blob = await res.blob();
    const url = URL.createObjectURL(blob);
    const a = document.createElement('a');
    a.href = url;
    a.download = 'Lattoo_Consumption_' + from_date + '_to_' + to_date + '.xlsx';
    a.click();
    showStatus('✅ Excel download ho gaya!', 'success');
  } catch(e) {
    showStatus('❌ Server error: ' + e.message, 'error');
  } finally {
    document.getElementById('fetchBtn').disabled = false;
  }
}

function showStatus(msg, type) {
  const s = document.getElementById('status');
  s.textContent = msg;
  s.className = 'status ' + type;
  s.style.display = 'block';
}
</script>
</body>
</html>
"""

@app.route('/')
def index():
    return render_template_string(HTML)

@app.route('/fetch-excel', methods=['POST'])
def fetch_excel():
    data = request.json
    cookie_str = data.get('cookie', '')
    from_date = data.get('from_date', '')
    to_date = data.get('to_date', '')

    if not cookie_str:
        return jsonify({'error': 'Cookie nahi mila'}), 400

    # Parse cookies
    cookies = {}
    for part in cookie_str.split(';'):
        part = part.strip()
        if '=' in part:
            k, v = part.split('=', 1)
            cookies[k.strip()] = v.strip()

    headers = {
        'User-Agent': 'Mozilla/5.0 (Linux; Android 10) AppleWebKit/537.36 Chrome/120 Mobile Safari/537.36',
        'Accept': 'text/html,application/xhtml+xml,application/xml;q=0.9,*/*;q=0.8',
        'Referer': 'https://lattoo.wateron.in/',
        'X-XSRF-TOKEN': cookies.get('XSRF-TOKEN', '')
    }

    try:
        # Try fetching the consumption table
        url = 'https://lattoo.wateron.in/noc/perMeterConsumptionTable.php'
        params = {
            'from': from_date,
            'to': to_date
        }
        resp = requests.get(url, cookies=cookies, headers=headers, params=params, timeout=30)

        if 'Sign in' in resp.text or resp.url != url:
            return jsonify({'error': 'Cookie expire ho gaya — dobara login karke copy karo'}), 401

        soup = BeautifulSoup(resp.text, 'html.parser')
        table = soup.find('table')

        if not table:
            # Try to find any data
            return jsonify({'error': 'Page mein table nahi mila — URL ya parameters check karo. Raw: ' + resp.text[:200]}), 404

        # Extract table data
        rows = []
        for tr in table.find_all('tr'):
            row = [td.get_text(strip=True) for td in tr.find_all(['th', 'td'])]
            if row:
                rows.append(row)

        if not rows:
            return jsonify({'error': 'Table mein data nahi mila'}), 404

        # Build Excel
        wb = openpyxl.Workbook()
        ws = wb.active
        ws.title = "Consumption Data"

        # Title
        ws.merge_cells('A1:' + get_column_letter(len(rows[0])) + '1')
        ws['A1'] = f'Lattoo Consumption Report | {from_date} to {to_date}'
        ws['A1'].font = Font(name='Arial', bold=True, size=12, color='FFFFFF')
        ws['A1'].fill = PatternFill('solid', fgColor='1F4E79')
        ws['A1'].alignment = Alignment(horizontal='center', vertical='center')
        ws.row_dimensions[1].height = 28

        thin = Side(style='thin', color='B0B0B0')
        border = Border(left=thin, right=thin, top=thin, bottom=thin)

        # Header row
        for ci, val in enumerate(rows[0], 1):
            c = ws.cell(row=2, column=ci, value=val)
            c.font = Font(name='Arial', bold=True, color='FFFFFF', size=10)
            c.fill = PatternFill('solid', fgColor='2E75B6')
            c.alignment = Alignment(horizontal='center', vertical='center', wrap_text=True)
            c.border = border
        ws.row_dimensions[2].height = 32

        # Data rows
        for ri, row in enumerate(rows[1:], 3):
            fill = PatternFill('solid', fgColor='D6E4F0') if ri % 2 == 0 else PatternFill('solid', fgColor='FFFFFF')
            for ci, val in enumerate(row, 1):
                c = ws.cell(row=ri, column=ci, value=val)
                c.font = Font(name='Arial', size=9)
                c.fill = fill
                c.alignment = Alignment(vertical='center', wrap_text=True)
                c.border = border
            ws.row_dimensions[ri].height = 22

        # Column widths
        for ci in range(1, len(rows[0]) + 1):
            ws.column_dimensions[get_column_letter(ci)].width = 18

        ws.freeze_panes = 'A3'
        ws.auto_filter.ref = f'A2:{get_column_letter(len(rows[0]))}{len(rows)+1}'

        # Save to buffer
        buf = io.BytesIO()
        wb.save(buf)
        buf.seek(0)

        return send_file(
            buf,
            mimetype='application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
            as_attachment=True,
            download_name=f'Lattoo_{from_date}_to_{to_date}.xlsx'
        )

    except requests.exceptions.Timeout:
        return jsonify({'error': 'Lattoo server timeout — thoda baad try karo'}), 504
    except Exception as e:
        return jsonify({'error': str(e)}), 500

if __name__ == '__main__':
    app.run(debug=False, host='0.0.0.0', port=5000)
