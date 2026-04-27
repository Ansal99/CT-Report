/* ══════════════════════════════════════════════════════
   DASHBOARD.JS — Full interactive dashboard logic
   ══════════════════════════════════════════════════════ */

let currentFile = null;
let currentStats = null;
let reportHistory = [];
let selectedReportType = 'monthly';

// ── Clock ──────────────────────────────────────────────
function updateClock() {
  const el = document.getElementById('dbClock');
  if (!el) return;
  const now = new Date();
  el.textContent = now.toLocaleTimeString('en-IN', { hour12: false });
}
setInterval(updateClock, 1000);
updateClock();

// ── Sidebar navigation ────────────────────────────────
document.querySelectorAll('.sb-link').forEach(link => {
  link.addEventListener('click', e => {
    const section = link.dataset.section;
    if (!section) return;
    e.preventDefault();
    activateSection(section);
    document.querySelectorAll('.sb-link').forEach(l => l.classList.remove('active'));
    link.classList.add('active');
  });
});

function activateSection(name) {
  document.querySelectorAll('.db-section').forEach(s => s.classList.remove('active'));
  const target = document.getElementById(name + '-section');
  if (target) target.classList.add('active');
}

// ── Load training stats on init ───────────────────────
window.addEventListener('DOMContentLoaded', async () => {
  try {
    const res = await fetch('/training_stats');
    const stats = await res.json();
    currentStats = stats;
    updateKPIs(stats);
  } catch (e) {
    console.warn('Could not load training stats', e);
  }
});

function updateKPIs(stats) {
  animKPI('kpi-total', stats.total);
  animKPI('kpi-nsn',   stats.nsn_allotted);
  animKPI('kpi-fwd',   stats.forwarded);
  animKPI('kpi-ret',   stats.returned);
  animKPI('kpi-pend',  stats.pending);
  const accEl = document.getElementById('kpi-acc');
  if (accEl) {
    animKPI('kpi-acc', stats.accuracy, '%', 1200);
  }
}

function animKPI(id, target, suffix, dur) {
  const el = document.getElementById(id);
  if (!el) return;
  let start = null;
  const d = dur || 1000;
  const s = suffix || '';
  function step(ts) {
    if (!start) start = ts;
    const p = Math.min((ts - start) / d, 1);
    const e = 1 - Math.pow(1 - p, 3);
    el.textContent = (typeof target === 'float' ? (e * target).toFixed(1) : Math.floor(e * target)) + (p >= 1 ? s : '');
    if (p < 1) requestAnimationFrame(step);
  }
  requestAnimationFrame(step);
}

// ── File Upload ───────────────────────────────────────
const uploadZone = document.getElementById('uploadZone');
const fileInput  = document.getElementById('fileInput');

uploadZone.addEventListener('dragover',  e => { e.preventDefault(); uploadZone.classList.add('drag-over'); });
uploadZone.addEventListener('dragleave', () => uploadZone.classList.remove('drag-over'));
uploadZone.addEventListener('drop', e => {
  e.preventDefault();
  uploadZone.classList.remove('drag-over');
  const f = e.dataTransfer.files[0];
  if (f) handleFileUpload(f);
});
fileInput.addEventListener('change', () => {
  if (fileInput.files[0]) handleFileUpload(fileInput.files[0]);
});

async function handleFileUpload(file) {
  if (!file.name.match(/\.(xlsx|xls)$/i)) {
    alert('Please upload an Excel file (.xlsx or .xls)');
    return;
  }

  const progress  = document.getElementById('uzProgress');
  const progFill  = document.getElementById('progressFill');
  const progLabel = document.getElementById('progressLabel');
  progress.style.display = 'block';

  // Animate progress
  let pct = 0;
  const iv = setInterval(() => {
    pct = Math.min(pct + Math.random() * 15, 85);
    progFill.style.width = pct + '%';
  }, 150);

  const fd = new FormData();
  fd.append('file', file);

  try {
    const res  = await fetch('/upload', { method: 'POST', body: fd });
    const data = await res.json();
    clearInterval(iv);
    if (data.error) { progLabel.textContent = 'Error: ' + data.error; return; }
    progFill.style.width = '100%';
    progLabel.textContent = 'Upload complete!';
    currentFile = data.filename;
    setTimeout(() => { progress.style.display = 'none'; }, 1000);
    showPreview(data);
    analyzeData(data.filename);
  } catch (err) {
    clearInterval(iv);
    progLabel.textContent = 'Upload failed. Please try again.';
  }
}

// ── Use Training Data ─────────────────────────────────
document.getElementById('useTrainingBtn').addEventListener('click', () => {
  currentFile = 'final_dataset_.xlsx';
  showPreviewMock();
  analyzeData(null);
});

function showPreviewMock() {
  document.getElementById('previewInfo').textContent = '500 records · 17 columns · Training Dataset';
  // Show some mock headers
  const table = document.getElementById('previewTable');
  const headers = ['S_No','DPSU','DCN_Number','Equipment_Name','Item_Name','NSC','NCB','Received_Date','NSN'];
  table.innerHTML = '<tr>' + headers.map(h => `<th>${h}</th>`).join('') + '</tr>' +
    '<tr><td colspan="9" style="text-align:center;color:var(--gray);padding:1rem">Pre-loaded dataset — 500 codification records</td></tr>';
  document.getElementById('previewBox').style.display = 'block';
}

function showPreview(data) {
  const box   = document.getElementById('previewBox');
  const info  = document.getElementById('previewInfo');
  const table = document.getElementById('previewTable');

  info.textContent = `${data.rows} records · ${data.columns.length} columns`;

  let html = '<tr>' + data.columns.slice(0, 10).map(c => `<th>${c}</th>`).join('') + '</tr>';
  data.preview.forEach(row => {
    html += '<tr>' + data.columns.slice(0, 10).map(c => `<td>${row[c] ?? ''}</td>`).join('') + '</tr>';
  });
  table.innerHTML = html;
  box.style.display = 'block';
}

// ── Go to Analyze ─────────────────────────────────────
document.getElementById('goAnalyze').addEventListener('click', () => {
  activateSection('analyze');
  document.querySelectorAll('.sb-link').forEach(l => {
    l.classList.toggle('active', l.dataset.section === 'analyze');
  });
});

// ── Analyze data ──────────────────────────────────────
async function analyzeData(filename) {
  try {
    const res = await fetch('/analyze', {
      method: 'POST',
      headers: { 'Content-Type': 'application/json' },
      body: JSON.stringify({ filename: filename })
    });
    const stats = await res.json();
    currentStats = stats;
    updateKPIs(stats);
    renderCharts(stats);
  } catch (e) {
    console.error('Analysis failed', e);
  }
}

// ── Go to Report ──────────────────────────────────────
document.getElementById('goReport').addEventListener('click', () => {
  activateSection('report');
  document.querySelectorAll('.sb-link').forEach(l => {
    l.classList.toggle('active', l.dataset.section === 'report');
  });
});

// ── Charts ────────────────────────────────────────────
function renderCharts(stats) {
  renderBars('dpsuBars', stats.by_dpsu, 'dpsu-fill', stats.total);
  renderBars('ncbBars',  stats.by_ncb,  'ncb-fill',  stats.total);
  renderBars('equipBars', stats.by_equipment, 'eq-fill', stats.total);
  renderStatusDonut(stats);
  renderGauge(stats.accuracy);
}

function renderBars(containerId, dataObj, fillClass, total) {
  const container = document.getElementById(containerId);
  if (!container) return;
  const max = Math.max(...Object.values(dataObj), 1);

  container.innerHTML = '<div class="chart-bars">' +
    Object.entries(dataObj).map(([label, val]) => {
      const pct = (val / max * 100).toFixed(1);
      return `<div class="cb-row">
        <div class="cb-label" title="${label}">${label}</div>
        <div class="cb-track">
          <div class="cb-fill ${fillClass}" data-w="${pct}" style="width:0%"></div>
        </div>
        <div class="cb-val">${val}</div>
      </div>`;
    }).join('') + '</div>';

  setTimeout(() => {
    container.querySelectorAll('.cb-fill').forEach(el => {
      el.style.width = el.dataset.w + '%';
    });
  }, 100);
}

function renderStatusDonut(stats) {
  const container = document.getElementById('statusChart');
  if (!container) return;

  const total    = stats.total || 1;
  const nsn      = stats.nsn_allotted;
  const returned = stats.returned;
  const pending  = stats.pending;
  const fwd      = stats.forwarded;

  // SVG donut
  const segments = [
    { val: returned, color: '#27AE60', label: 'Returned' },
    { val: nsn - returned, color: '#2E6DA4', label: 'NSN Allotted' },
    { val: fwd - nsn, color: '#FFD700', label: 'Forwarded' },
    { val: pending, color: '#C0392B', label: 'Pending' },
  ].filter(s => s.val > 0);

  const cx = 70, cy = 70, r = 55, ri = 35;
  let angle = -Math.PI / 2;
  let paths = '';

  segments.forEach(seg => {
    const ratio = seg.val / total;
    const sweep = ratio * Math.PI * 2;
    const x1 = cx + r * Math.cos(angle);
    const y1 = cy + r * Math.sin(angle);
    const x2 = cx + r * Math.cos(angle + sweep);
    const y2 = cy + r * Math.sin(angle + sweep);
    const ix1 = cx + ri * Math.cos(angle);
    const iy1 = cy + ri * Math.sin(angle);
    const ix2 = cx + ri * Math.cos(angle + sweep);
    const iy2 = cy + ri * Math.sin(angle + sweep);
    const large = sweep > Math.PI ? 1 : 0;
    paths += `<path d="M${x1},${y1} A${r},${r} 0 ${large},1 ${x2},${y2} L${ix2},${iy2} A${ri},${ri} 0 ${large},0 ${ix1},${iy1} Z" fill="${seg.color}" opacity="0.85"/>`;
    angle += sweep;
  });

  const legend = segments.map(s =>
    `<div class="dl-item"><div class="dl-dot" style="background:${s.color}"></div>${s.label}: <strong>${s.val}</strong></div>`
  ).join('');

  container.innerHTML = `<div class="status-donut-wrap">
    <svg viewBox="0 0 140 140" class="donut-svg" xmlns="http://www.w3.org/2000/svg">
      ${paths}
      <circle cx="${cx}" cy="${cy}" r="${ri}" fill="var(--bg-card2)"/>
      <text x="${cx}" y="${cy+5}" text-anchor="middle" font-family="Orbitron" font-size="11" fill="#FFD700" font-weight="700">${total}</text>
      <text x="${cx}" y="${cy+18}" text-anchor="middle" font-family="Inter" font-size="7" fill="#8899B0">TOTAL</text>
    </svg>
    <div class="donut-legend">${legend}</div>
  </div>`;
}

function renderGauge(accuracy) {
  const container = document.getElementById('accuracyGauge');
  if (!container) return;

  const pct = Math.min(accuracy, 100) / 100;
  const startAngle = Math.PI;
  const endAngle   = Math.PI + pct * Math.PI;
  const cx = 90, cy = 90, r = 70;

  const x1 = cx + r * Math.cos(startAngle), y1 = cy + r * Math.sin(startAngle);
  const x2 = cx + r * Math.cos(endAngle),   y2 = cy + r * Math.sin(endAngle);
  const large = pct > 0.5 ? 1 : 0;

  const color = accuracy >= 80 ? '#27AE60' : accuracy >= 50 ? '#FFD700' : '#C0392B';

  container.innerHTML = `<div class="gauge-wrap">
    <svg viewBox="0 0 180 100" class="gauge-svg" xmlns="http://www.w3.org/2000/svg">
      <path d="M${cx - r},${cy} A${r},${r} 0 0,1 ${cx + r},${cy}" fill="none" stroke="rgba(46,109,164,0.2)" stroke-width="14" stroke-linecap="round"/>
      <path d="M${x1},${y1} A${r},${r} 0 ${large},1 ${x2},${y2}" fill="none" stroke="${color}" stroke-width="14" stroke-linecap="round"/>
      <text x="${cx}" y="${cy - 5}" text-anchor="middle" font-family="Orbitron" font-size="18" fill="${color}" font-weight="700">${accuracy}%</text>
      <text x="${cx}" y="${cy + 12}" text-anchor="middle" font-family="Inter" font-size="8" fill="#8899B0">ACCURACY</text>
    </svg>
  </div>`;
}

// ── Report Type Selection ─────────────────────────────
document.querySelectorAll('.rt-card').forEach(card => {
  card.addEventListener('click', () => {
    document.querySelectorAll('.rt-card').forEach(c => c.classList.remove('active'));
    card.classList.add('active');
    selectedReportType = card.dataset.type;
    updateParamVisibility();
  });
});

function updateParamVisibility() {
  const monthRow   = document.getElementById('paramMonthRow');
  const quarterRow = document.getElementById('paramQuarterRow');
  const halfRow    = document.getElementById('paramHalfRow');

  monthRow.style.display   = selectedReportType === 'monthly'    ? 'flex' : 'none';
  quarterRow.style.display = selectedReportType === 'quarterly'  ? 'flex' : 'none';
  halfRow.style.display    = selectedReportType === 'halfyearly' ? 'flex' : 'none';
}

// ── Generate Report ───────────────────────────────────
document.getElementById('generateBtn').addEventListener('click', async () => {
  const btn      = document.getElementById('generateBtn');
  const btnTxt   = document.getElementById('genBtnTxt');
  const loader   = document.getElementById('genLoader');
  const resultCard = document.getElementById('resultCard');

  btnTxt.style.display = 'none';
  loader.style.display = 'block';
  btn.disabled = true;
  resultCard.style.display = 'none';

  const payload = {
    report_type: selectedReportType,
    year:   document.getElementById('paramYear').value,
    month:  document.getElementById('paramMonth').value,
    quarter: document.getElementById('paramQuarter').value,
    half:   document.getElementById('paramHalf').value,
    filename: currentFile
  };

  try {
    const res  = await fetch('/generate', {
      method: 'POST',
      headers: { 'Content-Type': 'application/json' },
      body: JSON.stringify(payload)
    });
    const data = await res.json();

    loader.style.display = 'none';
    btnTxt.style.display = 'block';
    btn.disabled = false;

    if (data.error) {
      alert('Error generating report: ' + data.error);
      return;
    }

    showResult(data, payload);
    addToHistory(data, payload);

  } catch (err) {
    loader.style.display = 'none';
    btnTxt.style.display = 'block';
    btn.disabled = false;
    alert('Failed to generate report. Please try again.');
  }
});

function showResult(data, payload) {
  const card   = document.getElementById('resultCard');
  const stats  = data.stats;
  const rcStats = document.getElementById('rcStats');
  const rcAcc   = document.getElementById('rcAccuracy');
  const dlBtn   = document.getElementById('downloadBtn');

  const statItems = [
    { val: stats.total,        lbl: 'Total Items' },
    { val: stats.forwarded,    lbl: 'Forwarded' },
    { val: stats.nsn_allotted, lbl: 'NSN Allotted' },
    { val: stats.returned,     lbl: 'Returned' },
    { val: stats.pending,      lbl: 'Pending' },
  ];

  rcStats.innerHTML = statItems.map(s =>
    `<div class="rc-stat"><div class="rc-stat-val">${s.val}</div><div class="rc-stat-lbl">${s.lbl}</div></div>`
  ).join('');

  const accColor = stats.accuracy >= 80 ? '#27AE60' : stats.accuracy >= 50 ? '#FFD700' : '#C0392B';
  rcAcc.innerHTML = `Report Accuracy: <span style="color:${accColor}">${stats.accuracy}%</span>`;

  dlBtn.href = '/download/' + data.filename;
  dlBtn.textContent = '⬇ Download Excel Report — ' + data.filename;

  card.style.display = 'block';
  card.scrollIntoView({ behavior: 'smooth', block: 'nearest' });
}

function addToHistory(data, payload) {
  const stats = data.stats;
  const typeLabel = {
    monthly: `Monthly — ${getMonthName(payload.month)} ${payload.year}`,
    quarterly: `Quarterly — Q${payload.quarter} ${payload.year}`,
    halfyearly: `Half-Yearly — H${payload.half} ${payload.year}`,
    annual: `Annual — ${payload.year}`,
  }[payload.report_type];

  const item = {
    label: typeLabel,
    filename: data.filename,
    accuracy: stats.accuracy,
    total: stats.total,
    ts: new Date().toLocaleTimeString('en-IN', { hour12: false })
  };
  reportHistory.unshift(item);
  renderHistory();

  document.querySelectorAll('.sb-link').forEach(l => {
    // show badge
  });
}

function renderHistory() {
  const list = document.getElementById('historyList');
  if (!reportHistory.length) {
    list.innerHTML = '<div class="history-empty">No reports generated yet.</div>';
    return;
  }
  list.innerHTML = reportHistory.map(item => `
    <div class="history-item">
      <div class="hi-info">
        <div class="hi-type">${item.label}</div>
        <div class="hi-meta">${item.total} items · Generated at ${item.ts}</div>
      </div>
      <div class="hi-acc">Accuracy: ${item.accuracy}%</div>
      <div class="hi-dl"><a href="/download/${item.filename}" target="_blank">⬇ Download</a></div>
    </div>
  `).join('');
}

document.getElementById('newReportBtn').addEventListener('click', () => {
  document.getElementById('resultCard').style.display = 'none';
});

function getMonthName(m) {
  const names = ['','January','February','March','April','May','June','July','August','September','October','November','December'];
  return names[parseInt(m)] || m;
}