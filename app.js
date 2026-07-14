const sampleRows = [
  { Month: 'Jan 2026', Region: 'North', Product: 'Analytics', Revenue: 18400, Orders: 112, Profit: 5100 },
  { Month: 'Feb 2026', Region: 'North', Product: 'Analytics', Revenue: 20800, Orders: 130, Profit: 6320 },
  { Month: 'Mar 2026', Region: 'North', Product: 'Automation', Revenue: 23200, Orders: 141, Profit: 6740 },
  { Month: 'Apr 2026', Region: 'South', Product: 'Automation', Revenue: 19100, Orders: 118, Profit: 4930 },
  { Month: 'May 2026', Region: 'South', Product: 'Dashboards', Revenue: 26700, Orders: 166, Profit: 7890 },
  { Month: 'Jun 2026', Region: 'West', Product: 'Dashboards', Revenue: 30200, Orders: 185, Profit: 9310 },
  { Month: 'Jul 2026', Region: 'West', Product: 'Analytics', Revenue: 28600, Orders: 171, Profit: 8260 },
  { Month: 'Aug 2026', Region: 'East', Product: 'Dashboards', Revenue: 33600, Orders: 205, Profit: 10420 },
  { Month: 'Sep 2026', Region: 'East', Product: 'Automation', Revenue: 31900, Orders: 194, Profit: 9820 },
  { Month: 'Oct 2026', Region: 'Central', Product: 'Analytics', Revenue: 35400, Orders: 214, Profit: 10920 },
  { Month: 'Nov 2026', Region: 'Central', Product: 'Automation', Revenue: 37800, Orders: 228, Profit: 11860 },
  { Month: 'Dec 2026', Region: 'Central', Product: 'Dashboards', Revenue: 42100, Orders: 252, Profit: 13630 }
];

const SESSION = typeof getSession === 'function' ? getSession() : null;
const ROLE = document.body.dataset.role || SESSION?.role || 'admin';

/** Saves the current workbook to Realtime Database so any device can pick it up. */
async function persistDashboardData() {
  try {
    await dashboardRef.set({
      data: JSON.stringify({
        workbook: state.workbook,
        activeSheet: state.activeSheet,
        sourceName: state.sourceName
      }),
      savedAt: new Date().toISOString()
    });
  } catch (err) {
    console.error(err);
    showToast('Could not publish dashboard — check your Firebase connection.');
  }
}

/** Reads whatever the admin last published, from Realtime Database. Null if nothing yet. */
async function loadPersistedDashboardData() {
  try {
    const snap = await dashboardRef.once('value');
    if (!snap.exists()) return null;
    const raw = snap.val().data;
    return raw ? JSON.parse(raw) : null;
  } catch (err) {
    console.error(err);
    showToast('Could not reach the shared dashboard — check your Firebase connection.');
    return null;
  }
}

/** Shown on the user page before any admin has published a dashboard. */
function showEmptyState() {
  els.sourceLabel.textContent = 'No dashboard published yet';
  els.dashboardTitle.textContent = 'Waiting for the admin to upload a sheet';
  els.qualityStrip.innerHTML = '';
  els.kpiGrid.innerHTML = '';
  els.insights.innerHTML = '<div class="insight">Ask your admin to upload an Excel sheet — your dashboard will appear here automatically once they do.</div>';
  els.dataTable.innerHTML = '';
}

const state = {
  workbook: { 'Sample Data': sampleRows },
  activeSheet: 'Sample Data',
  sourceName: 'Sample workbook',
  metric: 'Revenue',
  category: 'Region',
  date: 'Month',
  trendAsBars: false,
  charts: {}
};

const els = {
  fileInput: document.getElementById('fileInput'),
  uploadZone: document.querySelector('.upload-zone'),
  sheetSelect: document.getElementById('sheetSelect'),
  metricSelect: document.getElementById('metricSelect'),
  categorySelect: document.getElementById('categorySelect'),
  dateSelect: document.getElementById('dateSelect'),
  kpiGrid: document.getElementById('kpiGrid'),
  qualityStrip: document.getElementById('qualityStrip'),
  sourceLabel: document.getElementById('sourceLabel'),
  dashboardTitle: document.getElementById('dashboardTitle'),
  insights: document.getElementById('insights'),
  dataTable: document.getElementById('dataTable'),
  toast: document.getElementById('toast')
};

const palette = ['#2f7d63', '#ca5b43', '#4867a9', '#d09c2f', '#7d5fb3', '#348aa7', '#a45c40'];

function showToast(message) {
  els.toast.textContent = message;
  els.toast.classList.add('show');
  window.clearTimeout(showToast.timer);
  showToast.timer = window.setTimeout(() => els.toast.classList.remove('show'), 2800);
}

function toNumber(value) {
  if (typeof value === 'number' && Number.isFinite(value)) return value;
  if (typeof value !== 'string') return null;
  const cleaned = value.replace(/[$,%\s,]/g, '');
  if (!cleaned) return null;
  const number = Number(cleaned);
  return Number.isFinite(number) ? number : null;
}

function parseDate(value) {
  if (value instanceof Date && !Number.isNaN(value)) return value;
  if (typeof value === 'number' && window.XLSX?.SSF) {
    const parsed = XLSX.SSF.parse_date_code(value);
    if (parsed) return new Date(parsed.y, parsed.m - 1, parsed.d);
  }
  const date = new Date(value);
  return Number.isNaN(date.getTime()) ? null : date;
}

function inferColumns(rows) {
  const headers = Object.keys(rows[0] || {});
  const profile = headers.map((name) => {
    const values = rows.map((row) => row[name]).filter((value) => value !== null && value !== undefined && value !== '');
    const numeric = values.filter((value) => toNumber(value) !== null).length;
    const dates = values.filter((value) => parseDate(value)).length;
    const unique = new Set(values.map(String)).size;
    return { name, numeric, dates, unique, count: values.length };
  });
  const numericCols = profile.filter((col) => col.count && col.numeric / col.count > 0.72).map((col) => col.name);
  const dateCols = profile.filter((col) => col.count && col.dates / col.count > 0.6).map((col) => col.name);
  const categoryCols = profile
    .filter((col) => !numericCols.includes(col.name) && col.unique > 1 && col.unique <= Math.max(18, rows.length * 0.7))
    .map((col) => col.name);
  return { headers, numericCols, dateCols, categoryCols };
}

function fillSelect(select, options, fallbackLabel) {
  select.innerHTML = '';
  const usableOptions = options.length ? options : [fallbackLabel];
  usableOptions.forEach((option) => {
    const item = document.createElement('option');
    item.value = option;
    item.textContent = option;
    select.appendChild(item);
  });
}

function formatNumber(number) {
  const abs = Math.abs(number);
  const options = abs >= 1000 ? { notation: 'compact', maximumFractionDigits: 1 } : { maximumFractionDigits: 2 };
  return new Intl.NumberFormat(undefined, options).format(number);
}

function sumBy(rows, groupKey, metricKey) {
  const totals = new Map();
  rows.forEach((row, index) => {
    const key = row[groupKey] === undefined || row[groupKey] === '' ? `Row ${index + 1}` : String(row[groupKey]);
    const value = toNumber(row[metricKey]) ?? 0;
    totals.set(key, (totals.get(key) || 0) + value);
  });
  return [...totals.entries()].map(([label, value]) => ({ label, value }));
}

function sortedByDate(rows, dateKey, metricKey) {
  return rows
    .map((row, index) => {
      const date = parseDate(row[dateKey]);
      return {
        label: date ? date.toLocaleDateString(undefined, { month: 'short', year: 'numeric' }) : String(row[dateKey] || `Row ${index + 1}`),
        sort: date ? date.getTime() : index,
        value: toNumber(row[metricKey]) ?? 0
      };
    })
    .sort((a, b) => a.sort - b.sort);
}

function chartDefaults() {
  if (!window.Chart) return;
  Chart.defaults.color = getComputedStyle(document.body).getPropertyValue('--muted').trim();
  Chart.defaults.borderColor = getComputedStyle(document.body).getPropertyValue('--line').trim();
  Chart.defaults.font.family = getComputedStyle(document.body).fontFamily;
}

function destroyChart(key) {
  if (state.charts[key]) state.charts[key].destroy();
}

function renderChart(key, canvasId, config) {
  if (!window.Chart) return;
  destroyChart(key);
  state.charts[key] = new Chart(document.getElementById(canvasId), config);
}

function renderDashboard() {
  const rows = state.workbook[state.activeSheet] || [];
  if (!rows.length) return;
  const inferred = inferColumns(rows);
  state.metric = inferred.numericCols.includes(state.metric) ? state.metric : inferred.numericCols[0] || inferred.headers[0];
  state.category = inferred.categoryCols.includes(state.category) ? state.category : inferred.categoryCols[0] || inferred.headers[0];
  state.date = inferred.dateCols.includes(state.date) ? state.date : inferred.dateCols[0] || state.category;

  fillSelect(els.sheetSelect, Object.keys(state.workbook), 'Sheet 1');
  fillSelect(els.metricSelect, inferred.numericCols, inferred.headers[0]);
  fillSelect(els.categorySelect, inferred.categoryCols, inferred.headers[0]);
  fillSelect(els.dateSelect, inferred.dateCols.length ? inferred.dateCols : inferred.categoryCols, state.category);
  els.sheetSelect.value = state.activeSheet;
  els.metricSelect.value = state.metric;
  els.categorySelect.value = state.category;
  els.dateSelect.value = state.date;

  els.sourceLabel.textContent = state.sourceName;
  els.dashboardTitle.textContent = `${state.metric} by ${state.category}`;
  renderQuality(rows, inferred);
  renderKpis(rows, inferred);
  if (window.Chart) {
    renderVisuals(rows);
  } else {
    showToast('Chart library did not load. Connect to the internet and refresh.');
  }
  renderInsights(rows);
  renderTable(rows, inferred.headers);
  if (window.lucide) lucide.createIcons();
}

function renderQuality(rows, inferred) {
  const blankCells = rows.reduce((count, row) => count + inferred.headers.filter((key) => row[key] === null || row[key] === undefined || row[key] === '').length, 0);
  const cells = Math.max(1, rows.length * inferred.headers.length);
  const quality = Math.round((1 - blankCells / cells) * 100);
  els.qualityStrip.innerHTML = [
    `${rows.length} rows`,
    `${inferred.headers.length} columns`,
    `${inferred.numericCols.length} metrics`,
    `${quality}% complete`
  ].map((label) => `<span class="quality-pill">${label}</span>`).join('');
}

function renderKpis(rows, inferred) {
  const values = rows.map((row) => toNumber(row[state.metric])).filter((value) => value !== null);
  const total = values.reduce((sum, value) => sum + value, 0);
  const avg = values.length ? total / values.length : 0;
  const categoryTotals = sumBy(rows, state.category, state.metric).sort((a, b) => b.value - a.value);
  const top = categoryTotals[0] || { label: 'None', value: 0 };
  const missing = rows.filter((row) => toNumber(row[state.metric]) === null).length;
  const cards = [
    ['Total', formatNumber(total), state.metric],
    ['Average', formatNumber(avg), `per row across ${values.length} values`],
    ['Top Segment', top.label, formatNumber(top.value)],
    ['Data Health', `${Math.round(((rows.length - missing) / Math.max(1, rows.length)) * 100)}%`, `${inferred.numericCols.length} numeric fields found`]
  ];
  els.kpiGrid.innerHTML = cards.map(([label, value, note]) => `
    <article class="kpi-card">
      <div class="kpi-label">${escapeHtml(label)}</div>
      <div class="kpi-value">${escapeHtml(value)}</div>
      <div class="kpi-note">${escapeHtml(note)}</div>
    </article>
  `).join('');
}

function renderVisuals(rows) {
  chartDefaults();
  const trend = sortedByDate(rows, state.date, state.metric);
  const categories = sumBy(rows, state.category, state.metric).sort((a, b) => b.value - a.value);
  const topCategories = categories.slice(0, 8);

  renderChart('trend', 'trendChart', {
    type: state.trendAsBars ? 'bar' : 'line',
    data: {
      labels: trend.map((item) => item.label),
      datasets: [{
        label: state.metric,
        data: trend.map((item) => item.value),
        borderColor: palette[0],
        backgroundColor: 'rgba(47, 125, 99, .18)',
        tension: .35,
        fill: !state.trendAsBars
      }]
    },
    options: chartOptions()
  });

  renderChart('mix', 'mixChart', {
    type: 'doughnut',
    data: {
      labels: topCategories.map((item) => item.label),
      datasets: [{ data: topCategories.map((item) => item.value), backgroundColor: palette }]
    },
    options: { responsive: true, maintainAspectRatio: false, plugins: { legend: { position: 'bottom' } } }
  });

  renderChart('bar', 'barChart', {
    type: 'bar',
    data: {
      labels: topCategories.map((item) => item.label),
      datasets: [{ label: state.metric, data: topCategories.map((item) => item.value), backgroundColor: palette[2] }]
    },
    options: chartOptions(true)
  });
}

function chartOptions(horizontal = false) {
  return {
    indexAxis: horizontal ? 'y' : 'x',
    responsive: true,
    maintainAspectRatio: false,
    plugins: { legend: { display: false } },
    scales: {
      x: { grid: { display: false } },
      y: { beginAtZero: true, ticks: { callback: (value) => formatNumber(value) } }
    }
  };
}

function renderInsights(rows) {
  const categories = sumBy(rows, state.category, state.metric).sort((a, b) => b.value - a.value);
  const trend = sortedByDate(rows, state.date, state.metric);
  const total = categories.reduce((sum, item) => sum + item.value, 0);
  const top = categories[0] || { label: 'No segment', value: 0 };
  const bottom = categories[categories.length - 1] || top;
  const first = trend[0]?.value || 0;
  const last = trend[trend.length - 1]?.value || 0;
  const change = first ? ((last - first) / Math.abs(first)) * 100 : 0;
  const concentration = total ? (top.value / total) * 100 : 0;
  const copy = [
    `${top.label} leads ${state.category} with ${formatNumber(top.value)}, representing ${formatNumber(concentration)}% of total ${state.metric}.`,
    `${state.metric} ${change >= 0 ? 'increased' : 'decreased'} ${formatNumber(Math.abs(change))}% from the first to last ${state.date} point.`,
    `${bottom.label} is the smallest ${state.category} segment at ${formatNumber(bottom.value)}, a useful place to inspect pricing, volume, or coverage.`
  ];
  els.insights.innerHTML = copy.map((line) => `<div class="insight">${escapeHtml(line)}</div>`).join('');
}

function renderTable(rows, headers) {
  const preview = rows.slice(0, 60);
  els.dataTable.innerHTML = `
    <thead><tr>${headers.map((header) => `<th>${escapeHtml(header)}</th>`).join('')}</tr></thead>
    <tbody>
      ${preview.map((row) => `<tr>${headers.map((header) => `<td>${escapeHtml(row[header] ?? '')}</td>`).join('')}</tr>`).join('')}
    </tbody>
  `;
}

function escapeHtml(value) {
  return String(value)
    .replaceAll('&', '&amp;')
    .replaceAll('<', '&lt;')
    .replaceAll('>', '&gt;')
    .replaceAll('"', '&quot;')
    .replaceAll("'", '&#039;');
}

async function handleFile(file) {
  if (!file) return;
  if (!window.XLSX) {
    showToast('Excel parser did not load. Check your internet connection.');
    return;
  }
  const buffer = await file.arrayBuffer();
  const workbook = XLSX.read(buffer, { type: 'array', cellDates: true });
  const sheets = {};
  workbook.SheetNames.forEach((name) => {
    const rows = XLSX.utils.sheet_to_json(workbook.Sheets[name], { defval: '' });
    if (rows.length) sheets[name] = rows;
  });
  if (!Object.keys(sheets).length) {
    showToast('No rows found in that workbook.');
    return;
  }
  state.workbook = sheets;
  state.activeSheet = Object.keys(sheets)[0];
  state.sourceName = file.name;
  state.metric = '';
  state.category = '';
  state.date = '';
  renderDashboard();
  if (ROLE === 'admin') {
    showToast('Publishing dashboard…');
    await persistDashboardData();
    showToast('Dashboard generated and published to users.');
  } else {
    showToast('Dashboard generated.');
  }
}

if (els.fileInput && els.uploadZone) {
  els.fileInput.addEventListener('change', (event) => handleFile(event.target.files[0]));
  els.uploadZone.addEventListener('dragover', (event) => {
    event.preventDefault();
    els.uploadZone.classList.add('dragging');
  });
  els.uploadZone.addEventListener('dragleave', () => {
    els.uploadZone.classList.remove('dragging');
  });
  els.uploadZone.addEventListener('drop', (event) => {
    event.preventDefault();
    els.uploadZone.classList.remove('dragging');
    handleFile(event.dataTransfer.files[0]);
  });
}
els.sheetSelect.addEventListener('change', (event) => {
  state.activeSheet = event.target.value;
  state.metric = '';
  state.category = '';
  state.date = '';
  renderDashboard();
});
els.metricSelect.addEventListener('change', (event) => { state.metric = event.target.value; renderDashboard(); });
els.categorySelect.addEventListener('change', (event) => { state.category = event.target.value; renderDashboard(); });
els.dateSelect.addEventListener('change', (event) => { state.date = event.target.value; renderDashboard(); });
document.getElementById('trendMode').addEventListener('click', () => {
  state.trendAsBars = !state.trendAsBars;
  renderDashboard();
});
document.getElementById('themeToggle').addEventListener('click', () => {
  document.body.classList.toggle('dark');
  renderDashboard();
});
document.getElementById('resetSample')?.addEventListener('click', async () => {
  state.workbook = { 'Sample Data': sampleRows };
  state.activeSheet = 'Sample Data';
  state.sourceName = 'Sample workbook';
  state.metric = 'Revenue';
  state.category = 'Region';
  state.date = 'Month';
  renderDashboard();
  if (ROLE === 'admin') await persistDashboardData();
});

document.getElementById('logoutBtn')?.addEventListener('click', () => {
  if (typeof logout === 'function') logout();
});

const userBadgeEl = document.getElementById('userBadge');
if (userBadgeEl && SESSION) {
  userBadgeEl.textContent = `${SESSION.displayName} · ${SESSION.role}`;
}
document.getElementById('exportPng').addEventListener('click', async () => {
  if (!window.html2canvas) {
    showToast('Image export library did not load.');
    return;
  }
  const canvas = await html2canvas(document.getElementById('dashboard'), { backgroundColor: null, scale: 2 });
  const link = document.createElement('a');
  link.download = 'sheetsight-dashboard.png';
  link.href = canvas.toDataURL('image/png');
  link.click();
});

window.addEventListener('load', async () => {
  if (window.lucide) lucide.createIcons();

  if (ROLE === 'user') {
    const persisted = await loadPersistedDashboardData();
    if (!persisted) {
      showEmptyState();
      return;
    }
    state.workbook = persisted.workbook;
    state.activeSheet = persisted.activeSheet && persisted.workbook[persisted.activeSheet]
      ? persisted.activeSheet
      : Object.keys(persisted.workbook)[0];
    state.sourceName = persisted.sourceName || 'Admin workbook';
    state.metric = '';
    state.category = '';
    state.date = '';
    renderDashboard();
    return;
  }

  // Admin: restore their last published workbook if there is one, else sample.
  const persisted = await loadPersistedDashboardData();
  if (persisted) {
    state.workbook = persisted.workbook;
    state.activeSheet = persisted.activeSheet && persisted.workbook[persisted.activeSheet]
      ? persisted.activeSheet
      : Object.keys(persisted.workbook)[0];
    state.sourceName = persisted.sourceName || 'Restored workbook';
  }
  renderDashboard();
});