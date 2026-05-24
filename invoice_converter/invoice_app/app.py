import re
import io
import os
import pdfplumber
import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter
from flask import Flask, request, send_file, render_template_string, jsonify
from flask_cors import CORS

app = Flask(__name__)
CORS(app)

# ─────────────────────────────────────────────────────────────
# HTML — Single page app
# ─────────────────────────────────────────────────────────────
HTML = """<!DOCTYPE html>
<html lang="en">
<head>
<meta charset="UTF-8">
<meta name="viewport" content="width=device-width, initial-scale=1.0">
<title>Honeywell Invoice → Excel</title>
<link href="https://fonts.googleapis.com/css2?family=DM+Sans:wght@300;400;500;600&family=DM+Mono:wght@400;500&display=swap" rel="stylesheet">
<style>
:root {
  --navy: #0f2744;
  --blue: #1a56db;
  --blue-light: #e8f0fe;
  --green: #057a55;
  --green-light: #def7ec;
  --red: #c81e1e;
  --red-light: #fde8e8;
  --amber: #92400e;
  --amber-light: #fef3c7;
  --gray-50: #f9fafb;
  --gray-100: #f3f4f6;
  --gray-200: #e5e7eb;
  --gray-400: #9ca3af;
  --gray-600: #4b5563;
  --gray-800: #1f2937;
  --shadow: 0 4px 24px rgba(15,39,68,0.10);
  --radius: 12px;
}
* { box-sizing: border-box; margin: 0; padding: 0; }
body {
  font-family: 'DM Sans', sans-serif;
  background: #f0f4fa;
  min-height: 100vh;
  color: var(--gray-800);
}
header {
  background: var(--navy);
  padding: 0 2rem;
  height: 60px;
  display: flex;
  align-items: center;
  justify-content: space-between;
}
header .brand { display: flex; align-items: center; gap: 10px; }
header .brand-icon {
  width: 32px; height: 32px; background: var(--blue);
  border-radius: 8px; display: flex; align-items: center; justify-content: center;
  font-size: 16px;
}
header .brand-name { color: #fff; font-weight: 600; font-size: 16px; letter-spacing: -0.3px; }
header .brand-sub  { color: rgba(255,255,255,0.45); font-size: 12px; }
header .badge {
  background: rgba(255,255,255,0.10); color: rgba(255,255,255,0.7);
  border-radius: 20px; padding: 4px 12px; font-size: 11px; font-family: 'DM Mono', monospace;
}

main { max-width: 860px; margin: 2.5rem auto; padding: 0 1.5rem 4rem; }

.upload-card {
  background: #fff;
  border-radius: var(--radius);
  box-shadow: var(--shadow);
  padding: 2rem;
  margin-bottom: 1.5rem;
}
.section-label {
  font-size: 11px; font-weight: 600; letter-spacing: 1px;
  color: var(--gray-400); text-transform: uppercase; margin-bottom: 1rem;
}

.drop-zone {
  border: 2px dashed var(--gray-200);
  border-radius: 10px;
  background: var(--gray-50);
  padding: 2.5rem 1rem;
  text-align: center;
  cursor: pointer;
  transition: all 0.2s;
  position: relative;
  user-select: none;
}
.drop-zone:hover, .drop-zone.active {
  border-color: var(--blue);
  background: var(--blue-light);
}
.drop-zone input {
  position: absolute; inset: 0; opacity: 0;
  cursor: pointer; width: 100%; height: 100%;
}
.drop-icon { font-size: 2.5rem; margin-bottom: 0.75rem; }
.drop-title { font-size: 15px; font-weight: 500; color: var(--gray-800); }
.drop-sub   { font-size: 13px; color: var(--gray-400); margin-top: 4px; }

.file-list { margin-top: 1rem; display: flex; flex-direction: column; gap: 6px; }
.file-row {
  display: flex; align-items: center; gap: 10px;
  background: var(--gray-50); border: 1px solid var(--gray-200);
  border-radius: 8px; padding: 9px 14px;
  animation: fadeIn 0.2s ease;
}
@keyframes fadeIn { from { opacity:0; transform:translateY(-4px); } to { opacity:1; transform:none; } }
.file-row .ico   { font-size: 18px; }
.file-row .name  { flex: 1; font-size: 13px; font-weight: 500; overflow: hidden; text-overflow: ellipsis; white-space: nowrap; }
.file-row .size  { font-size: 11px; color: var(--gray-400); font-family: 'DM Mono', monospace; }
.file-row .del   { background: none; border: none; color: var(--gray-400); cursor: pointer; font-size: 16px; padding: 2px 4px; border-radius: 4px; transition: all 0.15s; }
.file-row .del:hover { background: var(--red-light); color: var(--red); }

.toast {
  padding: 10px 14px; border-radius: 8px;
  font-size: 13px; margin-top: 1rem;
  display: none; align-items: center; gap: 8px;
}
.toast.info    { background: var(--blue-light);  color: var(--blue);  display: flex; }
.toast.success { background: var(--green-light); color: var(--green); display: flex; }
.toast.error   { background: var(--red-light);   color: var(--red);   display: flex; }

.summary-grid {
  display: grid;
  grid-template-columns: repeat(auto-fit, minmax(140px, 1fr));
  gap: 10px; margin-top: 1.25rem; display: none;
}
.sum-card { background: var(--gray-50); border-radius: 10px; padding: 14px 16px; border: 1px solid var(--gray-200); }
.sum-label { font-size: 11px; color: var(--gray-400); margin-bottom: 6px; font-weight: 500; }
.sum-val   { font-size: 16px; font-weight: 600; color: var(--gray-800); font-family: 'DM Mono', monospace; }
.sum-val.tds { color: var(--red); }

.btn-row { display: flex; gap: 10px; margin-top: 1.25rem; }
.btn-primary {
  flex: 1; padding: 13px; background: var(--navy); color: #fff;
  border: none; border-radius: 10px; font-size: 14px; font-weight: 600;
  cursor: pointer; font-family: 'DM Sans', sans-serif;
  display: flex; align-items: center; justify-content: center; gap: 8px;
  transition: background 0.15s, transform 0.1s;
}
.btn-primary:hover   { background: var(--blue); }
.btn-primary:active  { transform: scale(0.98); }
.btn-primary:disabled { background: var(--gray-200); color: var(--gray-400); cursor: not-allowed; transform: none; }
.btn-ghost {
  padding: 13px 20px; background: none;
  border: 1.5px solid var(--gray-200); border-radius: 10px;
  font-size: 14px; color: var(--gray-600); cursor: pointer; font-family: 'DM Sans', sans-serif;
  transition: background 0.15s;
}
.btn-ghost:hover { background: var(--gray-100); }

.spinner {
  width: 18px; height: 18px; border: 3px solid rgba(255,255,255,0.3);
  border-top-color: #fff; border-radius: 50%;
  animation: spin 0.65s linear infinite;
}
@keyframes spin { to { transform: rotate(360deg); } }

.preview-card {
  background: #fff; border-radius: var(--radius);
  box-shadow: var(--shadow); overflow: hidden; display: none;
}
.preview-head {
  padding: 1rem 1.5rem; border-bottom: 1px solid var(--gray-200);
  display: flex; align-items: center; justify-content: space-between;
}
.preview-head span { font-size: 13px; font-weight: 600; color: var(--gray-800); }
.preview-head small { font-size: 12px; color: var(--gray-400); }
.table-wrap { overflow-x: auto; max-height: 380px; overflow-y: auto; }
table { width: 100%; border-collapse: collapse; font-size: 12px; }
thead th {
  position: sticky; top: 0;
  background: var(--navy); color: #fff;
  padding: 9px 12px; text-align: left;
  white-space: nowrap; font-weight: 500;
  font-size: 11px; letter-spacing: 0.3px;
}
tbody td {
  padding: 7px 12px; border-bottom: 1px solid var(--gray-100);
  white-space: nowrap; color: var(--gray-800);
  font-family: 'DM Mono', monospace; font-size: 11px;
}
tbody tr:last-child td { border-bottom: none; }
tbody tr:nth-child(even) td { background: var(--gray-50); }
.tds-col { color: var(--red) !important; font-weight: 500; }

footer {
  text-align: center; font-size: 12px; color: var(--gray-400);
  margin-top: 2.5rem;
}
</style>
</head>
<body>

<header>
  <div class="brand">
    <div class="brand-icon">📊</div>
    <div>
      <div class="brand-name">Invoice Converter</div>
      <div class="brand-sub">Honeywell PDF → Excel</div>
    </div>
  </div>
  <div class="badge">v1.0 · Free</div>
</header>

<main>
  <!-- Upload Section -->
  <div class="upload-card">
    <div class="section-label">PDF Upload</div>

    <div class="drop-zone" id="dropZone">
      <input type="file" id="fileInput" accept=".pdf" multiple>
      <div class="drop-icon">☁️</div>
      <div class="drop-title">PDFs yahan drop karein ya click karein</div>
      <div class="drop-sub">Multiple files ek saath select kar sakte hain</div>
    </div>

    <div class="file-list" id="fileList"></div>
    <div class="toast" id="toast"></div>

    <div class="summary-grid" id="summaryGrid">
      <div class="sum-card"><div class="sum-label">Sub Total Taxable</div><div class="sum-val" id="s-sub">—</div></div>
      <div class="sum-card"><div class="sum-label">IGST Total</div><div class="sum-val" id="s-igst">—</div></div>
      <div class="sum-card"><div class="sum-label">Invoice Total</div><div class="sum-val" id="s-inv">—</div></div>
      <div class="sum-card"><div class="sum-label">Net Payable</div><div class="sum-val" id="s-net">—</div></div>
      <div class="sum-card"><div class="sum-label">TDS @1%</div><div class="sum-val tds" id="s-tds">—</div></div>
    </div>

    <div class="btn-row">
      <button class="btn-primary" id="btnDownload" disabled onclick="download()">
        <span id="btnIcon">📥</span>
        <span id="btnText">Excel banao &amp; Download karo</span>
      </button>
      <button class="btn-ghost" onclick="clearAll()">Clear</button>
    </div>
  </div>

  <!-- Preview Table -->
  <div class="preview-card" id="previewCard">
    <div class="preview-head">
      <span>Data Preview</span>
      <small id="previewCount"></small>
    </div>
    <div class="table-wrap">
      <table>
        <thead id="thead"></thead>
        <tbody id="tbody"></tbody>
      </table>
    </div>
  </div>

  <footer>Aapka data sirf aapke browser mein process hota hai &bull; Koi data store nahi hota</footer>
</main>

<script>
let files = [];

const dropZone = document.getElementById('dropZone');
const fileInput = document.getElementById('fileInput');

dropZone.addEventListener('dragover', e => { e.preventDefault(); dropZone.classList.add('active'); });
dropZone.addEventListener('dragleave', () => dropZone.classList.remove('active'));
dropZone.addEventListener('drop', e => {
  e.preventDefault(); dropZone.classList.remove('active');
  addFiles([...e.dataTransfer.files].filter(f => f.name.toLowerCase().endsWith('.pdf')));
});
fileInput.addEventListener('change', () => { addFiles([...fileInput.files]); fileInput.value=''; });

function addFiles(newFiles) {
  newFiles.forEach(f => { if (!files.find(x => x.name === f.name)) files.push(f); });
  renderList();
  if (files.length) uploadPreview();
}

function renderList() {
  const el = document.getElementById('fileList');
  el.innerHTML = '';
  files.forEach((f, i) => {
    const d = document.createElement('div');
    d.className = 'file-row';
    d.innerHTML = `<span class="ico">📄</span><span class="name">${f.name}</span><span class="size">${(f.size/1024).toFixed(0)} KB</span><button class="del" onclick="removeFile(${i})" title="Remove">✕</button>`;
    el.appendChild(d);
  });
}

function removeFile(i) {
  files.splice(i, 1); renderList();
  if (!files.length) clearAll(); else uploadPreview();
}

function showToast(msg, type) {
  const icons = { info:'⏳', success:'✅', error:'❌' };
  const el = document.getElementById('toast');
  el.className = 'toast ' + type;
  el.innerHTML = `<span>${icons[type]}</span>${msg}`;
}

async function uploadPreview() {
  showToast('PDF process ho rahi hai...', 'info');
  document.getElementById('btnDownload').disabled = true;
  document.getElementById('previewCard').style.display = 'none';
  document.getElementById('summaryGrid').style.display = 'none';

  const fd = new FormData();
  files.forEach(f => fd.append('pdfs', f));

  try {
    const res = await fetch('/preview', { method: 'POST', body: fd });
    const data = await res.json();
    if (data.error) { showToast(data.error, 'error'); return; }

    const inr = n => '₹' + Number(n).toLocaleString('en-IN', {minimumFractionDigits:2, maximumFractionDigits:2});
    document.getElementById('s-sub').textContent  = inr(data.summary.sub_total);
    document.getElementById('s-igst').textContent = inr(data.summary.igst_total);
    document.getElementById('s-inv').textContent  = inr(data.summary.inv_total);
    document.getElementById('s-net').textContent  = inr(data.summary.net_payable);
    document.getElementById('s-tds').textContent  = inr(data.summary.tds);
    document.getElementById('summaryGrid').style.display = 'grid';

    const HDRS = ['Invoice No','Invoice Date','Item No','MaterialNr','Qty','UOM','Unit Price','Ext Price','Inflation Surcharge','Manual Order Charge','Item Taxable Amount','IGST(18%)','Sub Total-Taxable Amt','IGST Total','Invoice Total','Net Payable','TDS @1%'];
    document.getElementById('thead').innerHTML = '<tr>' + HDRS.map(h=>`<th>${h}</th>`).join('') + '</tr>';
    document.getElementById('tbody').innerHTML = data.rows.map(r =>
      '<tr>' + r.map((v,ci) => `<td${ci===16&&v?` class="tds-col"`:''}>${v??''}</td>`).join('') + '</tr>'
    ).join('');

    document.getElementById('previewCount').textContent = `${data.rows.length} items · ${files.length} PDF`;
    document.getElementById('previewCard').style.display = 'block';
    document.getElementById('btnDownload').disabled = false;
    showToast(`${data.rows.length} line items extract ho gayi!`, 'success');
  } catch(e) {
    showToast('Server error: ' + e.message, 'error');
  }
}

async function download() {
  document.getElementById('btnIcon').innerHTML = '<div class="spinner"></div>';
  document.getElementById('btnText').textContent = 'Bana raha hai...';
  document.getElementById('btnDownload').disabled = true;

  const fd = new FormData();
  files.forEach(f => fd.append('pdfs', f));

  try {
    const res = await fetch('/download', { method: 'POST', body: fd });
    if (!res.ok) { const d = await res.json(); showToast(d.error, 'error'); return; }
    const blob = await res.blob();
    const a = document.createElement('a');
    a.href = URL.createObjectURL(blob);
    a.download = res.headers.get('X-Filename') || 'Invoice_Output.xlsx';
    a.click();
    showToast('Excel download ho gayi! 🎉', 'success');
  } catch(e) {
    showToast('Download failed: ' + e.message, 'error');
  } finally {
    document.getElementById('btnIcon').textContent = '📥';
    document.getElementById('btnText').textContent = 'Excel banao & Download karo';
    document.getElementById('btnDownload').disabled = false;
  }
}

function clearAll() {
  files = [];
  document.getElementById('fileList').innerHTML = '';
  document.getElementById('toast').className = 'toast';
  document.getElementById('summaryGrid').style.display = 'none';
  document.getElementById('previewCard').style.display = 'none';
  document.getElementById('btnDownload').disabled = true;
}
</script>
</body>
</html>"""

# ─────────────────────────────────────────────────────────────
# HELPERS
# ─────────────────────────────────────────────────────────────

def to_float(s):
    try:
        return float(str(s).replace(",", "").strip())
    except:
        return 0.0

def extract_text(file_storage):
    with pdfplumber.open(file_storage) as pdf:
        return "\n".join(p.extract_text() or "" for p in pdf.pages)

def parse_invoice(text, fname=""):
    inv_no   = (re.search(r"TAX INVOICE No\.\s+([\w]+)", text) or re.search(r"Invoice No[.:\s]+([\w]+)", text))
    inv_date = re.search(r"Invoice Date[:\s]+([\d.]+)", text)
    invoice_no   = inv_no.group(1)   if inv_no   else fname.replace(".pdf","")
    invoice_date = inv_date.group(1) if inv_date else ""

    def grab(pat): m = re.search(pat, text); return to_float(m.group(1)) if m else 0.0
    sub_total   = grab(r"Sub Total[- ]Taxable Amount\s+([\d,]+\.?\d*)")
    igst_total  = grab(r"IGST Total\s+([\d,]+\.?\d*)")
    inv_total   = grab(r"Invoice Total\s+([\d,]+\.?\d*)")
    net_payable = grab(r"Net Payable Amount\s+([\d,]+\.?\d*)")

    inflations = [to_float(m) for m in re.findall(r"Inflation Surcharge\s+([\d,]+\.?\d*)", text)]
    taxables   = [to_float(m) for m in re.findall(r"Item Taxable Amount\s+([\d,]+\.?\d*)", text)]
    igst_items = [to_float(m) for m in re.findall(r"IGST\(18\.00%\)\s+([\d,]+\.?\d*)", text)]

    items = []
    for idx, m in enumerate(re.finditer(r"(\d{6})\s+([\w\-]+)\s+(\d+)\s+EA\s+([\d,]+\.?\d*)\s+([\d,]+\.?\d*)", text)):
        items.append({
            "invoice_no": invoice_no, "invoice_date": invoice_date,
            "item_no": m.group(1), "material_nr": m.group(2),
            "qty": int(m.group(3)), "uom": "EA",
            "unit_price": to_float(m.group(4)), "ext_price": to_float(m.group(5)),
            "inflation_surcharge": inflations[idx] if idx < len(inflations) else 0.0,
            "manual_order_charge": 0.0,
            "item_taxable_amount": taxables[idx]   if idx < len(taxables)   else 0.0,
            "igst_amount":         igst_items[idx] if idx < len(igst_items) else 0.0,
        })
    return items, sub_total, igst_total, inv_total, net_payable

def process_pdfs(files):
    all_items = []; ts = ti = tv = tn = 0.0
    for f in files:
        items, st, it, ivt, np_ = parse_invoice(extract_text(f), f.filename)
        all_items.extend(items); ts += st; ti += it; tv += ivt; tn += np_
    return all_items, ts, ti, tv, tn

def build_excel(all_items, sub, igst, inv, net):
    wb = openpyxl.Workbook(); ws = wb.active; ws.title = "Invoice Data"
    hf = Font(name="Calibri", bold=True, color="FFFFFF", size=10)
    hfill = PatternFill("solid", start_color="0F2744")
    df = Font(name="Calibri", size=10)
    tf = Font(name="Calibri", bold=True, size=10)
    tfill = PatternFill("solid", start_color="E8F0FE")
    tds_f = Font(name="Calibri", bold=True, size=10, color="C81E1E")
    tds_fill = PatternFill("solid", start_color="FEF3C7")
    c = Alignment(horizontal="center", vertical="center")
    r = Alignment(horizontal="right",  vertical="center")
    thin = Side(style="thin", color="E5E7EB")
    bdr  = Border(left=thin, right=thin, top=thin, bottom=thin)

    HEADERS = ["Invoice No","Invoice Date","Item No","MaterialNr","Qty","UOM",
               "Unit Price","Ext Price","Inflation Surcharge","Manual Order Charge",
               "Item Taxable Amount","IGST(18%)","Sub Total-Taxable Amount",
               "IGST Total","Invoice Total","Net Payable Amount","TDS @1%"]
    WIDTHS  = [18,14,10,22,6,6,13,13,20,20,22,12,25,13,15,20,12]

    for ci,(h,w) in enumerate(zip(HEADERS,WIDTHS),1):
        cell = ws.cell(row=1,column=ci,value=h)
        cell.font=hf; cell.fill=hfill; cell.alignment=c; cell.border=bdr
        ws.column_dimensions[get_column_letter(ci)].width=w
    ws.row_dimensions[1].height=28

    for ri,it in enumerate(all_items,2):
        vals=[it["invoice_no"],it["invoice_date"],it["item_no"],it["material_nr"],
              it["qty"],it["uom"],it["unit_price"],it["ext_price"],
              it["inflation_surcharge"],it["manual_order_charge"],
              it["item_taxable_amount"],it["igst_amount"],"","","","",""]
        for ci,val in enumerate(vals,1):
            cell=ws.cell(row=ri,column=ci,value=val)
            cell.font=df; cell.border=bdr
            cell.alignment=c if ci<=6 else r
        ws.row_dimensions[ri].height=18

    last=len(all_items)+1
    for ci,val in [(13,sub),(14,igst),(15,inv),(16,net)]:
        cell=ws.cell(row=last,column=ci,value=val)
        cell.font=tf; cell.fill=tfill; cell.border=bdr
        cell.alignment=r; cell.number_format="#,##0.00"

    tds=ws.cell(row=last,column=17,value=f"=M{last}*0.001")
    tds.font=tds_f; tds.fill=tds_fill; tds.border=bdr
    tds.alignment=r; tds.number_format="#,##0.00"

    for ri in range(2,last):
        for ci in [7,8,9,10,11,12]:
            ws.cell(row=ri,column=ci).number_format="#,##0.00"

    ws.freeze_panes="A2"
    buf=io.BytesIO(); wb.save(buf); buf.seek(0)
    return buf

# ─────────────────────────────────────────────────────────────
# ROUTES
# ─────────────────────────────────────────────────────────────

@app.route("/")
def index(): return render_template_string(HTML)

@app.route("/preview", methods=["POST"])
def preview():
    files = request.files.getlist("pdfs")
    if not files or not files[0].filename:
        return jsonify({"error":"Koi PDF nahi mili."}), 400
    try:
        all_items,sub,igst,inv,net = process_pdfs(files)
    except Exception as e:
        return jsonify({"error":str(e)}), 500
    if not all_items:
        return jsonify({"error":"Data extract nahi hua. PDF format check karein."}), 400

    tds = round(sub*0.001,2)
    rows=[]
    for i,it in enumerate(all_items):
        rows.append([
            it["invoice_no"],it["invoice_date"],it["item_no"],it["material_nr"],
            it["qty"],it["uom"],
            f"{it['unit_price']:,.2f}",f"{it['ext_price']:,.2f}",
            f"{it['inflation_surcharge']:,.2f}",f"{it['manual_order_charge']:,.2f}",
            f"{it['item_taxable_amount']:,.2f}",f"{it['igst_amount']:,.2f}",
            f"{sub:,.2f}" if i==0 else "",
            f"{igst:,.2f}" if i==0 else "",
            f"{inv:,.2f}"  if i==0 else "",
            f"{net:,.2f}"  if i==0 else "",
            f"{tds:,.2f}"  if i==0 else "",
        ])
    return jsonify({"rows":rows,"summary":{"sub_total":round(sub,2),"igst_total":round(igst,2),"inv_total":round(inv,2),"net_payable":round(net,2),"tds":tds}})

@app.route("/download", methods=["POST"])
def download():
    files = request.files.getlist("pdfs")
    if not files or not files[0].filename:
        return jsonify({"error":"Koi PDF nahi mili."}), 400
    try:
        all_items,sub,igst,inv,net = process_pdfs(files)
    except Exception as e:
        return jsonify({"error":str(e)}), 500
    if not all_items:
        return jsonify({"error":"Data extract nahi hua."}), 400

    buf = build_excel(all_items,sub,igst,inv,net)
    fname = f"{all_items[0]['invoice_no']}_Output.xlsx"
    return send_file(buf, as_attachment=True, download_name=fname,
        mimetype="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        headers={"X-Filename":fname})

if __name__ == "__main__":
    port = int(os.environ.get("PORT", 5000))
    app.run(host="0.0.0.0", port=port, debug=False)
