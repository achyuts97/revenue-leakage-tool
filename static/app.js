/* ============================================================
   Profit Intelligence Platform — Gated / Lead-capture build
   Flow:
     upload → teaser (₹ total only) → lead modal → full results
   ============================================================ */
'use strict';

// ── Global state ──────────────────────────────────────────────
let currentFindings = [];
let currentSummary  = {};
let currentRawData  = [];
let currentScanId   = null;   // server-side scan key, released after lead
let sortState       = { col: -1, asc: true };

// ── Indian number formatting ──────────────────────────────────
function formatINR(num, short = false) {
  if (num === null || num === undefined || isNaN(num)) return '₹0';
  const n = Math.abs(parseFloat(num));
  if (short) {
    if (n >= 1e7) return `₹${(n / 1e7).toFixed(2)} Cr`;
    if (n >= 1e5) return `₹${(n / 1e5).toFixed(2)} L`;
  }
  const parts   = n.toFixed(2).split('.');
  let integer   = parts[0];
  const decimal = parts[1];
  if (integer.length > 3) {
    const last3 = integer.slice(-3);
    const rest  = integer.slice(0, -3);
    integer = rest.replace(/\B(?=(\d{2})+(?!\d))/g, ',') + ',' + last3;
  }
  return `₹${integer}.${decimal}`;
}

// ── DOM helpers ───────────────────────────────────────────────
const $ = id => document.getElementById(id);
function show(id) { const el = $(id); if (el) el.classList.remove('hidden'); }
function hide(id) { const el = $(id); if (el) el.classList.add('hidden');    }
function showError(msg) { $('error-text').textContent = msg; show('error-msg'); }
function clearError()   { hide('error-msg'); }

// ── File handling ─────────────────────────────────────────────
const dropZone  = $('drop-zone');
const fileInput = $('file-input');
let selectedFile = null;

dropZone.addEventListener('dragover',  e => { e.preventDefault(); dropZone.classList.add('drag-over'); });
dropZone.addEventListener('dragleave', () => dropZone.classList.remove('drag-over'));
dropZone.addEventListener('drop', e => {
  e.preventDefault();
  dropZone.classList.remove('drag-over');
  if (e.dataTransfer.files.length > 0) setFile(e.dataTransfer.files[0]);
});
fileInput.addEventListener('change', () => {
  if (fileInput.files.length > 0) setFile(fileInput.files[0]);
});

function setFile(file) {
  const ext = '.' + file.name.split('.').pop().toLowerCase();
  if (!['.xlsx', '.xls', '.csv'].includes(ext)) {
    showError('Please upload an Excel (.xlsx, .xls) or CSV (.csv) file');
    return;
  }
  clearError();
  selectedFile = file;
  $('file-name').textContent = file.name;
  $('file-size').textContent = formatFileSize(file.size);
  show('file-info');
  $('drop-text').textContent = 'File ready to analyze';
  $('analyze-btn').disabled  = false;
}

function clearFile() {
  selectedFile = null;
  fileInput.value = '';
  $('file-name').textContent = '';
  hide('file-info');
  $('drop-text').textContent = 'Drag & drop your invoice file here';
  $('analyze-btn').disabled  = true;
  clearError();
  hide('teaser-section');
  hide('results-section');
}

function formatFileSize(bytes) {
  if (bytes < 1024)        return `${bytes} B`;
  if (bytes < 1048576)     return `${(bytes / 1024).toFixed(1)} KB`;
  return `${(bytes / 1048576).toFixed(2)} MB`;
}

// ── Load sample → auto-analyze ────────────────────────────────
async function loadSample(source) {
  clearError();
  hide('teaser-section');
  hide('results-section');
  document.querySelectorAll('.sample-btn').forEach(b => b.classList.remove('ring-2','ring-white'));
  event.currentTarget.classList.add('ring-2', 'ring-white');

  show('loading');
  hide('upload-section');

  try {
    const res      = await fetch(`/sample/${source}`);
    if (!res.ok) throw new Error(res.statusText);
    const blob     = await res.blob();
    const filename = source === 'crm' ? 'crm_orders.csv' : `${source}_export.xlsx`;
    const file     = new File([blob], filename, { type: blob.type });

    const fd = new FormData();
    fd.append('file', file);
    const up   = await fetch('/upload', { method: 'POST', body: fd });
    const data = await up.json();

    hide('loading');
    show('upload-section');
    if (data.error) { showError(data.error); return; }
    renderTeaser(data);
  } catch (err) {
    hide('loading');
    show('upload-section');
    showError(`Failed to load sample: ${err.message}`);
  }
}

// ── Analyze uploaded file ─────────────────────────────────────
async function analyzeFile() {
  if (!selectedFile) return;
  clearError();
  hide('teaser-section');
  hide('results-section');
  show('loading');
  $('analyze-btn').disabled = true;
  $('btn-icon').textContent = '⏳';
  $('btn-text').textContent = 'Analyzing…';

  const fd = new FormData();
  fd.append('file', selectedFile);

  try {
    const resp = await fetch('/upload', { method: 'POST', body: fd });
    const data = await resp.json();
    if (!resp.ok || data.error) throw new Error(data.error || `Server error ${resp.status}`);
    renderTeaser(data);
  } catch (err) {
    showError(err.message || 'An unexpected error occurred.');
  } finally {
    hide('loading');
    $('analyze-btn').disabled = false;
    $('btn-icon').textContent = '🔍';
    $('btn-text').textContent = 'Analyze for Revenue Leakage';
  }
}

// ── Source badge helper ───────────────────────────────────────
const SOURCE_ICONS = { Tally:'🧾', 'Zoho Books':'📒', Busy:'🗂️', Excel:'📊', CRM:'🔗', Unknown:'❓' };
const SOURCE_COLOURS = {
  Tally:       'text-yellow-300 border-yellow-700 bg-yellow-900/30',
  'Zoho Books':'text-green-300  border-green-700  bg-green-900/30',
  Busy:        'text-purple-300 border-purple-700 bg-purple-900/30',
  Excel:       'text-blue-300   border-blue-700   bg-blue-900/30',
  CRM:         'text-orange-300 border-orange-700 bg-orange-900/30',
  Unknown:     'text-navy-300   border-navy-500   bg-navy-700',
};

function applySourceBadge(elId, src) {
  const el = $(elId);
  if (!el) return;
  el.textContent = `${SOURCE_ICONS[src] || '📄'} ${src} Export`;
  el.className   = 'inline-flex items-center gap-1.5 px-3 py-1 rounded-full text-xs font-bold tracking-wide border ' +
                   (SOURCE_COLOURS[src] || SOURCE_COLOURS.Unknown);
}

// ── TEASER RENDER — shows only the ₹ total + severity counts ──
function renderTeaser(data) {
  const { summary, scan_id, source_detected, rows_analyzed } = data;
  currentScanId = scan_id;

  applySourceBadge('source-badge', source_detected || 'Unknown');

  $('teaser-total').textContent   = formatINR(summary.total_leakage, true);
  $('teaser-findings').textContent = summary.total_findings || 0;
  $('teaser-rows').textContent    = rows_analyzed || 0;

  const sc = summary.severity_counts || {};
  $('teaser-high').textContent   = sc.high   || 0;
  $('teaser-medium').textContent = sc.medium || 0;
  $('teaser-low').textContent    = sc.low    || 0;

  // Rules triggered pills
  const rulesEl = $('teaser-rules');
  rulesEl.innerHTML = '';
  const ruleIcons = { 'Price Deviation':'📉', 'Discount Abuse':'🎁',
                      'Margin Drop':'📊', 'Duplicate Transaction':'🔁' };
  (summary.rules_hit || []).forEach(name => {
    const span = document.createElement('span');
    span.className   = 'rule-tag';
    span.textContent = `${ruleIcons[name] || '⚡'} ${name}`;
    rulesEl.appendChild(span);
  });

  hide('results-section');
  show('teaser-section');
  $('teaser-section').classList.add('fade-in');
  setTimeout(() => $('teaser-section').scrollIntoView({ behavior: 'smooth', block: 'start' }), 100);
}

// ── LEAD MODAL ────────────────────────────────────────────────
function openLeadModal()  { show('lead-modal'); $('lead-name').focus(); }
function closeLeadModal() { hide('lead-modal'); hide('modal-error'); }

// Close modal on backdrop click
$('lead-modal').addEventListener('click', e => {
  if (e.target === $('lead-modal')) closeLeadModal();
});

async function submitLead() {
  const name        = $('lead-name').value.trim();
  const email       = $('lead-email').value.trim();
  const phone       = $('lead-phone').value.trim();
  const company     = $('lead-company').value.trim();
  const designation = $('lead-designation').value.trim();

  // Client-side validation
  if (!name || !email || !phone || !company) {
    $('modal-error-text').textContent = 'Please fill in all required fields.';
    show('modal-error');
    return;
  }
  if (!email.includes('@') || !email.includes('.')) {
    $('modal-error-text').textContent = 'Please enter a valid email address.';
    show('modal-error');
    return;
  }

  const btn = $('lead-submit-btn');
  btn.disabled = true;
  $('lead-btn-text').textContent = '⏳ Unlocking…';
  hide('modal-error');

  try {
    const resp = await fetch('/capture-lead', {
      method:  'POST',
      headers: { 'Content-Type': 'application/json' },
      body:    JSON.stringify({ name, email, phone, company, designation, scan_id: currentScanId }),
    });
    const data = await resp.json();

    if (!resp.ok || data.error) throw new Error(data.error || 'Something went wrong');

    // Store full data
    currentFindings = data.findings  || [];
    currentSummary  = data.summary   || {};
    currentRawData  = data.raw_data  || [];

    closeLeadModal();
    hide('teaser-section');
    renderFullResults(data, name);

  } catch (err) {
    $('modal-error-text').textContent = err.message;
    show('modal-error');
  } finally {
    btn.disabled = false;
    $('lead-btn-text').textContent = 'Unlock My Full Report →';
  }
}

// ── FULL RESULTS RENDER — shown after lead form ───────────────
function renderFullResults(data, userName) {
  const { findings, summary, source_detected } = data;

  // Unlocked banner
  $('unlocked-name').textContent = `Welcome ${userName} — your full report is ready below.`;

  applySourceBadge('source-badge-full', source_detected || 'Unknown');

  $('card-total-leakage').textContent = formatINR(summary.total_leakage, true);
  $('card-high').textContent          = summary.high_count   || 0;
  $('card-medium').textContent        = summary.medium_count || 0;
  $('card-rules').textContent         = summary.rules_triggered || 0;

  const tagsEl = $('rules-tags');
  tagsEl.innerHTML = '';
  const ruleIcons = { 'Price Deviation':'📉','Discount Abuse':'🎁','Margin Drop':'📊','Duplicate Transaction':'🔁' };
  (summary.rules_triggered_names || []).forEach(name => {
    const span = document.createElement('span');
    span.className   = 'rule-tag';
    span.textContent = `${ruleIcons[name] || '⚡'} ${name}`;
    tagsEl.appendChild(span);
  });

  renderTopIssues(findings.slice(0, 5));
  renderTable(findings);
  $('findings-count').textContent = `${findings.length} issues found`;

  show('results-section');
  $('results-section').classList.add('fade-in');
  setTimeout(() => $('results-section').scrollIntoView({ behavior: 'smooth', block: 'start' }), 100);
}

// ── Top 5 issues ──────────────────────────────────────────────
function renderTopIssues(issues) {
  const container = $('top-issues');
  container.innerHTML = '';
  if (!issues.length) {
    container.innerHTML = '<p class="text-navy-400 text-sm text-center py-4">No significant leakage detected 🎉</p>';
    return;
  }
  issues.forEach(issue => {
    const card = document.createElement('div');
    card.className = `issue-card severity-${issue.severity}`;
    card.innerHTML = `
      <div class="flex items-start justify-between gap-3 flex-wrap">
        <div class="flex-1 min-w-0">
          <div class="flex items-center gap-2 mb-1 flex-wrap">
            <span class="badge badge-${issue.severity}">${issue.severity}</span>
            <span class="text-xs font-bold text-navy-300 uppercase tracking-wider">${escHtml(issue.rule)}</span>
          </div>
          <p class="text-white text-sm font-medium leading-snug">${escHtml(issue.description)}</p>
          <div class="flex gap-4 mt-1.5 text-xs text-navy-400 flex-wrap">
            ${issue.customer  ? `<span>👤 ${escHtml(issue.customer)}</span>`  : ''}
            ${issue.product   ? `<span>📦 ${escHtml(issue.product)}</span>`   : ''}
            ${issue.invoice_no && issue.invoice_no !== 'N/A'
              ? `<span>🧾 ${escHtml(issue.invoice_no)}</span>` : ''}
          </div>
        </div>
        <div class="text-right shrink-0">
          <p class="leakage-amount text-base">${formatINR(issue.leakage_inr)}</p>
          <p class="text-navy-500 text-xs">leakage</p>
        </div>
      </div>`;
    container.appendChild(card);
  });
}

// ── Table rendering ───────────────────────────────────────────
function renderTable(findings) {
  const tbody = $('findings-tbody');
  tbody.innerHTML = '';
  if (!findings.length) {
    tbody.innerHTML = `<tr><td colspan="9" class="text-center text-navy-500 py-10 text-sm">No leakage findings detected.</td></tr>`;
    return;
  }
  findings.forEach(f => {
    const tr = document.createElement('tr');
    tr.dataset.search = [f.rule, f.description, f.customer, f.product, f.invoice_no, f.severity, f.salesperson].join(' ').toLowerCase();
    tr.innerHTML = `
      <td class="px-4 py-3 text-xs font-semibold text-navy-300 whitespace-nowrap">${escHtml(f.rule)}</td>
      <td class="px-4 py-3 text-xs text-navy-200 max-w-xs" title="${escHtml(f.description)}">${truncate(escHtml(f.description), 70)}</td>
      <td class="px-4 py-3 text-xs text-white">${escHtml(f.customer || '')}</td>
      <td class="px-4 py-3 text-xs text-navy-200 whitespace-nowrap">${escHtml(f.product || '')}</td>
      <td class="px-4 py-3 text-xs text-navy-400 whitespace-nowrap font-mono">${escHtml(f.invoice_no || '')}</td>
      <td class="px-4 py-3 text-xs text-right text-navy-300 font-mono">${formatINR(f.amount)}</td>
      <td class="px-4 py-3 text-xs text-right text-navy-300 font-mono">${formatINR(f.expected_amount)}</td>
      <td class="px-4 py-3 text-xs text-right font-mono leakage-amount">${formatINR(f.leakage_inr)}</td>
      <td class="px-4 py-3 text-center"><span class="badge badge-${f.severity}">${f.severity}</span></td>`;
    tbody.appendChild(tr);
  });
}

// ── Table search / sort ───────────────────────────────────────
function filterTable() {
  const query = $('table-search').value.toLowerCase().trim();
  let visible = 0;
  $('findings-tbody').querySelectorAll('tr').forEach(tr => {
    const match = !query || (tr.dataset.search || '').includes(query);
    tr.style.display = match ? '' : 'none';
    if (match) visible++;
  });
  visible === 0 && query ? show('no-results') : hide('no-results');
}

function sortTable(colIdx) {
  sortState.asc = sortState.col === colIdx ? !sortState.asc : true;
  sortState.col = colIdx;
  const keyMap  = { 0:'rule', 2:'customer', 3:'product', 5:'amount', 6:'expected_amount', 7:'leakage_inr', 8:'severity' };
  const key     = keyMap[colIdx];
  if (!key) return;
  const sorted  = [...currentFindings].sort((a, b) => {
    const av = a[key] ?? '', bv = b[key] ?? '';
    if (typeof av === 'number') return sortState.asc ? av - bv : bv - av;
    return sortState.asc ? String(av).localeCompare(String(bv)) : String(bv).localeCompare(String(av));
  });
  renderTable(sorted);
}

// ── Download report ───────────────────────────────────────────
async function downloadReport() {
  const btn = $('download-btn');
  btn.disabled = true;
  btn.textContent = '⏳ Generating…';
  try {
    const resp = await fetch('/download-report', {
      method:  'POST',
      headers: { 'Content-Type': 'application/json' },
      body:    JSON.stringify({ findings: currentFindings, summary: currentSummary, raw_data: currentRawData }),
    });
    if (!resp.ok) throw new Error((await resp.json().catch(()=>({}))).error || `HTTP ${resp.status}`);
    const blob   = await resp.blob();
    const url    = URL.createObjectURL(blob);
    const a      = document.createElement('a');
    a.href       = url;
    a.download   = `revenue_leakage_report_${datestamp()}.xlsx`;
    document.body.appendChild(a); a.click(); document.body.removeChild(a);
    URL.revokeObjectURL(url);
  } catch (err) {
    alert('Report generation failed: ' + err.message);
  } finally {
    btn.disabled = false;
    btn.textContent = '⬇ Download Excel Report';
  }
}

// ── Utilities ─────────────────────────────────────────────────
function escHtml(str) {
  return String(str ?? '').replace(/&/g,'&amp;').replace(/</g,'&lt;').replace(/>/g,'&gt;').replace(/"/g,'&quot;').replace(/'/g,'&#039;');
}
function truncate(str, n) { return str.length <= n ? str : str.slice(0, n) + '…'; }
function datestamp() {
  const d = new Date();
  return `${d.getFullYear()}${String(d.getMonth()+1).padStart(2,'0')}${String(d.getDate()).padStart(2,'0')}`;
}
