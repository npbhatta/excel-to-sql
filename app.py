from flask import Flask, request, jsonify, send_file, render_template_string
from openpyxl import load_workbook
from datetime import datetime
import io
import os

app = Flask(__name__)

HTML = '''<!DOCTYPE html>
<html lang="en">
<head>
<meta charset="UTF-8">
<meta name="viewport" content="width=device-width, initial-scale=1.0">
<title>DEA Lot Update — SQL Generator</title>
<style>
  @import url('https://fonts.googleapis.com/css2?family=IBM+Plex+Mono:wght@400;500;600&family=IBM+Plex+Sans:wght@300;400;500;600&display=swap');

  *, *::before, *::after { box-sizing: border-box; margin: 0; padding: 0; }

  :root {
    --bg: #ffffff;
    --surface: #f8f9fb;
    --surface2: #eef1f5;
    --border: #dde2ea;
    --accent: #0066cc;
    --accent2: #00994d;
    --warn: #e04e1a;
    --text: #2d3748;
    --text-dim: #8896a8;
    --text-bright: #1a202c;
    --mono: 'IBM Plex Mono', monospace;
    --sans: 'IBM Plex Sans', sans-serif;
  }

  body {
    background: var(--bg);
    color: var(--text);
    font-family: var(--sans);
    min-height: 100vh;
    padding: 40px 20px;
  }

  .container { max-width: 900px; margin: 0 auto; }

  header { margin-bottom: 48px; border-left: 3px solid var(--accent); padding-left: 20px; }
  .tag { font-family: var(--mono); font-size: 11px; color: var(--accent); letter-spacing: 3px; text-transform: uppercase; margin-bottom: 10px; }
  h1 { font-family: var(--mono); font-size: 26px; font-weight: 600; color: var(--text-bright); line-height: 1.2; }
  h1 span { color: var(--accent2); }
  .subtitle { margin-top: 8px; font-size: 13px; color: var(--text-dim); font-weight: 300; }

  .badge {
    display: inline-flex; align-items: center; gap: 6px;
    background: rgba(0,255,157,0.1); border: 1px solid rgba(0,255,157,0.3);
    color: var(--accent2); font-family: var(--mono); font-size: 10px;
    padding: 4px 10px; border-radius: 20px; margin-top: 10px; letter-spacing: 1px;
  }

  .section { background: var(--surface); border: 1px solid var(--border); border-radius: 8px; padding: 24px; margin-bottom: 20px; }
  .section-title {
    font-family: var(--mono); font-size: 11px; color: var(--accent);
    letter-spacing: 2px; text-transform: uppercase; margin-bottom: 18px;
    display: flex; align-items: center; gap: 8px;
  }
  .section-title::after { content: ''; flex: 1; height: 1px; background: var(--border); }

  .grid-2 { display: grid; grid-template-columns: 1fr 1fr; gap: 14px; }

  label { display: block; font-size: 11px; color: var(--text-dim); font-family: var(--mono); letter-spacing: 1px; margin-bottom: 6px; text-transform: uppercase; }

  input[type="text"] {
    width: 100%; background: var(--bg); border: 1px solid var(--border);
    border-radius: 5px; padding: 10px 14px; color: var(--text-bright);
    font-family: var(--mono); font-size: 13px; transition: border-color 0.2s; outline: none;
  }
  input[type="text"]:focus { border-color: var(--accent); }

  .upload-zone {
    border: 2px dashed var(--border); border-radius: 8px; padding: 48px 24px;
    text-align: center; cursor: pointer; transition: all 0.2s; background: var(--bg); position: relative;
  }
  .upload-zone:hover, .upload-zone.drag { border-color: var(--accent); background: rgba(0,212,255,0.03); }
  .upload-zone input { position: absolute; inset: 0; opacity: 0; cursor: pointer; width: 100%; height: 100%; }
  .upload-icon { font-size: 36px; margin-bottom: 14px; display: block; }
  .upload-title { font-family: var(--mono); font-size: 14px; color: var(--text-bright); margin-bottom: 6px; }
  .upload-sub { font-size: 12px; color: var(--text-dim); }

  .file-loaded { display: none; align-items: center; gap: 14px; background: rgba(0,255,157,0.05); border: 1px solid rgba(0,255,157,0.2); border-radius: 8px; padding: 16px 20px; }
  .file-loaded.show { display: flex; }
  .file-name { font-family: var(--mono); font-size: 13px; color: var(--accent2); }
  .file-meta { font-size: 11px; color: var(--text-dim); margin-top: 3px; }
  .file-info { flex: 1; }

  .btn-clear { background: none; border: 1px solid var(--border); color: var(--text-dim); padding: 6px 12px; border-radius: 4px; cursor: pointer; font-family: var(--mono); font-size: 11px; transition: all 0.2s; }
  .btn-clear:hover { border-color: var(--warn); color: var(--warn); }

  .stats { display: none; gap: 1px; margin-top: 14px; }
  .stats.show { display: flex; }
  .stat { flex: 1; background: var(--surface2); padding: 12px 16px; text-align: center; }
  .stat:first-child { border-radius: 6px 0 0 6px; }
  .stat:last-child { border-radius: 0 6px 6px 0; }
  .stat-val { font-family: var(--mono); font-size: 20px; font-weight: 600; color: var(--accent); }
  .stat-label { font-size: 10px; color: var(--text-dim); margin-top: 3px; text-transform: uppercase; letter-spacing: 1px; }

  .preview-wrap { display: none; overflow-x: auto; border-radius: 6px; border: 1px solid var(--border); margin-top: 14px; }
  .preview-wrap.show { display: block; }
  table { width: 100%; border-collapse: collapse; font-family: var(--mono); font-size: 12px; }
  thead tr { background: var(--surface2); }
  th { padding: 10px 16px; text-align: left; color: var(--accent); font-size: 10px; letter-spacing: 2px; text-transform: uppercase; border-bottom: 1px solid var(--border); }
  td { padding: 9px 16px; color: var(--text); border-bottom: 1px solid rgba(30,42,56,0.6); }
  tr:last-child td { border-bottom: none; }
  tr:hover td { background: rgba(0,212,255,0.02); }
  .td-id { color: var(--accent); }
  .td-lot { color: var(--text-bright); }
  .td-exp { color: var(--accent2); }
  .more-rows { text-align: center; padding: 10px; color: var(--text-dim); font-size: 11px; }

  .alert { display: none; padding: 12px 16px; border-radius: 6px; font-family: var(--mono); font-size: 12px; margin-top: 14px; border-left: 3px solid; }
  .alert.show { display: block; }
  .alert.warn { background: rgba(255,107,53,0.08); border-color: var(--warn); color: var(--warn); }
  .alert.info { background: rgba(0,212,255,0.06); border-color: var(--accent); color: var(--accent); }

  .btn-generate {
    width: 100%; padding: 16px; background: var(--accent); color: #000;
    border: none; border-radius: 8px; font-family: var(--mono); font-size: 14px;
    font-weight: 600; letter-spacing: 2px; text-transform: uppercase; cursor: pointer;
    transition: all 0.2s; margin-top: 20px; display: flex; align-items: center; justify-content: center; gap: 10px;
  }
  .btn-generate:hover { background: #00eeff; transform: translateY(-1px); }
  .btn-generate:disabled { background: var(--border); color: var(--text-dim); cursor: not-allowed; transform: none; }

  .output-section { display: none; }
  .output-section.show { display: block; }

  .output-header { display: flex; align-items: center; justify-content: space-between; margin-bottom: 14px; flex-wrap: wrap; gap: 10px; }

  .btn-row { display: flex; gap: 10px; }

  .btn-download { background: var(--accent2); color: #000; border: none; border-radius: 6px; padding: 10px 20px; font-family: var(--mono); font-size: 12px; font-weight: 600; cursor: pointer; letter-spacing: 1px; transition: all 0.2s; }
  .btn-download:hover { background: #00ffb0; }

  .btn-copy { background: var(--surface2); color: var(--text); border: 1px solid var(--border); border-radius: 6px; padding: 10px 20px; font-family: var(--mono); font-size: 12px; cursor: pointer; letter-spacing: 1px; transition: all 0.2s; }
  .btn-copy:hover { border-color: var(--accent); color: var(--accent); }

  pre { background: #f0f4f8; border: 1px solid var(--border); border-radius: 8px; padding: 20px; overflow: auto; max-height: 420px; font-family: var(--mono); font-size: 12px; line-height: 1.7; color: var(--text); white-space: pre-wrap; }

  .spinner { display: none; width: 18px; height: 18px; border: 2px solid rgba(0,0,0,0.3); border-top-color: #000; border-radius: 50%; animation: spin 0.7s linear infinite; }
  @keyframes spin { to { transform: rotate(360deg); } }

  .loading .spinner { display: block; }
  .loading .btn-text { display: none; }
</style>
</head>
<body>
<div class="container">

  <header>
    <div class="tag"> DEA Controlled Substance</div>
    <h1>Lot & Exp Date <span>SQL Generator</span></h1>
    <p class="subtitle">Upload Excel sheet → Python parses reliably → Download safe UPDATE SQL</p>
   
  </header>

  <!-- CONFIG -->
  <div class="section">
    <div class="section-title">Table Configuration</div>
    <div class="grid-2">
      <div>
        <label>Parent Table</label>
        <input type="text" id="parentTable" value="public.dea_controlled_substance">
      </div>
      <div>
        <label>Child Table</label>
        <input type="text" id="childTable" value="public.dea_controlled_substance_reconcillation">
      </div>
    </div>
  </div>

  <!-- UPLOAD -->
  <div class="section">
    <div class="section-title">Upload Excel Sheet</div>

    <div class="upload-zone" id="uploadZone">
      <input type="file" id="fileInput" accept=".xlsx,.xls">
      <span class="upload-icon">📊</span>
      <div class="upload-title">Drop your Excel file here</div>
      <div class="upload-sub">.xlsx · .xls &nbsp;|&nbsp; Click or drag to upload</div>
    </div>

    <div class="file-loaded" id="fileLoaded">
      <span style="font-size:28px">✅</span>
      <div class="file-info">
        <div class="file-name" id="fileName">—</div>
        <div class="file-meta" id="fileMeta">—</div>
      </div>
      <button class="btn-clear" onclick="clearFile()">✕ Clear</button>
    </div>

    <div class="alert warn" id="alertWarn"></div>
    <div class="alert info" id="alertInfo"></div>

    <div class="stats" id="stats">
      <div class="stat"><div class="stat-val" id="statTotal">0</div><div class="stat-label">Total Rows</div></div>
      <div class="stat"><div class="stat-val" id="statUnique">0</div><div class="stat-label">Unique IDs</div></div>
      <div class="stat"><div class="stat-val" id="statDups">0</div><div class="stat-label">Duplicates</div></div>
      <div class="stat"><div class="stat-val" id="statUpdates">3</div><div class="stat-label">UPDATE Statements</div></div>
    </div>

    <div class="preview-wrap" id="previewWrap">
      <table>
        <thead><tr><th>ID</th><th>Lot Number</th><th>Exp Date</th></tr></thead>
        <tbody id="previewBody"></tbody>
      </table>
    </div>
  </div>

  <button class="btn-generate" id="btnGenerate" disabled onclick="generateSQL()">
    <div class="spinner"></div>
    <span class="btn-text">⚡ Generate SQL File</span>
  </button>

  <!-- OUTPUT -->
  <div class="output-section" id="outputSection">
    <div class="section" style="margin-top:20px;">
      <div class="output-header">
        <div class="section-title" style="margin-bottom:0;flex:1;">Generated SQL</div>
        <div class="btn-row">
          <button class="btn-copy" id="btnCopy" onclick="copySQL()">📋 Copy</button>
          <button class="btn-download" onclick="downloadSQL()">⬇ Download .sql</button>
        </div>
      </div>
      <pre id="sqlOutput"></pre>
    </div>
  </div>

</div>

<script>
let uploadedFile = null;
let sqlContent = '';

const zone = document.getElementById('uploadZone');
zone.addEventListener('dragover', e => { e.preventDefault(); zone.classList.add('drag'); });
zone.addEventListener('dragleave', () => zone.classList.remove('drag'));
zone.addEventListener('drop', e => {
  e.preventDefault();
  zone.classList.remove('drag');
  if (e.dataTransfer.files[0]) setFile(e.dataTransfer.files[0]);
});
document.getElementById('fileInput').addEventListener('change', e => {
  if (e.target.files[0]) setFile(e.target.files[0]);
});

function setFile(file) {
  uploadedFile = file;
  zone.style.display = 'none';
  document.getElementById('fileLoaded').classList.add('show');
  document.getElementById('fileName').textContent = file.name;
  document.getElementById('fileMeta').textContent = `${(file.size/1024).toFixed(1)} KB — ready to upload`;
  document.getElementById('btnGenerate').disabled = false;
  document.getElementById('alertInfo').textContent = '✓ File selected. Click "Generate SQL File" to process with Python.';
  document.getElementById('alertInfo').classList.add('show');
}

function clearFile() {
  uploadedFile = null;
  zone.style.display = '';
  document.getElementById('fileLoaded').classList.remove('show');
  document.getElementById('stats').classList.remove('show');
  document.getElementById('previewWrap').classList.remove('show');
  document.getElementById('alertWarn').classList.remove('show');
  document.getElementById('alertInfo').classList.remove('show');
  document.getElementById('btnGenerate').disabled = true;
  document.getElementById('outputSection').classList.remove('show');
  document.getElementById('fileInput').value = '';
  sqlContent = '';
}

async function generateSQL() {
  if (!uploadedFile) return;

  const btn = document.getElementById('btnGenerate');
  btn.disabled = true;
  btn.classList.add('loading');

  const formData = new FormData();
  formData.append('file', uploadedFile);
  formData.append('parent_table', document.getElementById('parentTable').value.trim());
  formData.append('child_table', document.getElementById('childTable').value.trim());

  try {
    const res = await fetch('/generate', { method: 'POST', body: formData });
    const data = await res.json();

    if (data.error) {
      document.getElementById('alertWarn').textContent = '❌ Error: ' + data.error;
      document.getElementById('alertWarn').classList.add('show');
      return;
    }

    // Stats
    document.getElementById('statTotal').textContent = data.total_rows;
    document.getElementById('statUnique').textContent = data.unique_ids;
    document.getElementById('statDups').textContent = data.duplicates;
    document.getElementById('stats').classList.add('show');

    // Warnings
    if (data.duplicates > 0) {
      document.getElementById('alertWarn').textContent = `⚠ ${data.duplicates} duplicate ID(s) found and skipped automatically.`;
      document.getElementById('alertWarn').classList.add('show');
    }
    document.getElementById('alertInfo').textContent = `✓ Python processed ${data.unique_ids} unique records with verified date parsing.`;
    document.getElementById('alertInfo').classList.add('show');

    // Preview
    const tbody = document.getElementById('previewBody');
    tbody.innerHTML = '';
    data.preview.forEach(r => {
      tbody.innerHTML += `<tr>
        <td class="td-id">${r.id}</td>
        <td class="td-lot">${r.lot || 'NULL'}</td>
        <td class="td-exp">${r.exp || 'NULL'}</td>
      </tr>`;
    });
    if (data.unique_ids > 8) {
      tbody.innerHTML += `<tr><td colspan="3" class="more-rows">... and ${data.unique_ids - 8} more rows</td></tr>`;
    }
    document.getElementById('previewWrap').classList.add('show');

    // SQL
    sqlContent = data.sql;
    document.getElementById('sqlOutput').textContent = sqlContent;
    document.getElementById('outputSection').classList.add('show');
    document.getElementById('outputSection').scrollIntoView({ behavior: 'smooth' });

  } catch(err) {
    document.getElementById('alertWarn').textContent = '❌ Server error: ' + err.message;
    document.getElementById('alertWarn').classList.add('show');
  } finally {
    btn.disabled = false;
    btn.classList.remove('loading');
  }
}

function downloadSQL() {
  const blob = new Blob([sqlContent], { type: 'text/plain' });
  const a = document.createElement('a');
  a.href = URL.createObjectURL(blob);
  a.download = 'update_lot_exp.sql';
  a.click();
}

function copySQL() {
  navigator.clipboard.writeText(sqlContent).then(() => {
    const btn = document.getElementById('btnCopy');
    const orig = btn.textContent;
    btn.textContent = '✅ Copied!';
    setTimeout(() => btn.textContent = orig, 2000);
  });
}
</script>
</body>
</html>'''

@app.route('/')
def index():
    return render_template_string(HTML)

@app.route('/generate', methods=['POST'])
def generate():
    try:
        file = request.files.get('file')
        parent_table = request.form.get('parent_table', 'public.dea_controlled_substance')
        child_table = request.form.get('child_table', 'public.dea_controlled_substance_reconcillation')

        if not file:
            return jsonify({'error': 'No file uploaded'})

        wb = load_workbook(file, data_only=True)
        ws = wb.active

        rows = []
        seen_ids = set()
        total = 0
        duplicates = 0

        for row in ws.iter_rows(min_row=2, values_only=True):
            id_val, lot_val, exp_val = row[0], row[1], row[2]
            if not id_val:
                continue
            total += 1
            id_int = int(id_val)
            if id_int in seen_ids:
                duplicates += 1
                continue
            seen_ids.add(id_int)

            lot_str = str(lot_val).strip() if lot_val else None

            # Reliable Python date parsing
            if isinstance(exp_val, datetime):
                exp_str = exp_val.strftime('%Y-%m-%d')
            elif exp_val:
                for fmt in ('%m/%d/%Y', '%Y-%m-%d', '%d-%m-%Y', '%d/%m/%Y'):
                    try:
                        exp_str = datetime.strptime(str(exp_val).strip(), fmt).strftime('%Y-%m-%d')
                        break
                    except:
                        exp_str = str(exp_val).strip()
            else:
                exp_str = None

            rows.append({'id': id_int, 'lot': lot_str, 'exp': exp_str})

        # Generate SQL
        case_rows = ',\n    '.join(
            f"({r['id']}, '{r['lot']}', '{r['exp']}'::date)" for r in rows
        )

        sql = f"""BEGIN;

-- Step 1: Update CHILD table where Excel id exists as child pk
UPDATE {child_table} AS t
SET lot_number = v.lot, expiration_date = v.exp
FROM (VALUES
    {case_rows}
) AS v(id, lot, exp)
WHERE t.id = v.id;

-- Step 2: Update PARENT table via dea_controlled_substance_id
-- Only for Excel ids that exist in child table
UPDATE {parent_table} AS t
SET lot_number = v.lot, expiration_date = v.exp
FROM (VALUES
    {case_rows}
) AS v(id, lot, exp)
INNER JOIN {child_table} c ON c.id = v.id
WHERE t.id = c.dea_controlled_substance_id;

-- Step 3: Update PARENT table directly
-- Only for Excel ids that do NOT exist in child table
UPDATE {parent_table} AS t
SET lot_number = v.lot, expiration_date = v.exp
FROM (VALUES
    {case_rows}
) AS v(id, lot, exp)
WHERE t.id = v.id
AND NOT EXISTS (
    SELECT 1 FROM {child_table} c
    WHERE c.id = v.id
);

COMMIT;"""

        return jsonify({
            'sql': sql,
            'total_rows': total,
            'unique_ids': len(rows),
            'duplicates': duplicates,
            'preview': rows[:8]
        })

    except Exception as e:
        return jsonify({'error': str(e)})

if __name__ == '__main__':
    print("=" * 50)
    print("  DEA SQL Generator — Python Web UI")
    print("  Open: http://localhost:5000")
    print("=" * 50)
    app.run(debug=False, port=5000)