/* ========= Global Setup ========= */
if (window.ChartDataLabels) { Chart.register(window.ChartDataLabels); }

let rawRows = [];
let charts  = {};

function css(v){ return getComputedStyle(document.documentElement).getPropertyValue(v).trim(); }

const COLORS = {
  leakage:  '#d97706',
  recovery: '#059669',
  grey:     '#9ca3af'
};

/* =========================================================
   EXCEL UPLOAD & PARSE
   Columns confirmed from your file:
     A  Analyst (initials)
     B  Analyst Name
     C  Division
     D  Category          → "Leakage" | "Recovery"
     E  Type
     F  Reason            (header has leading space: ' Reason ')
     G  Month             → "JAN", "Jan", etc.
     H  Customer Name
     I  Account/Vista #
     J  Claim ID
     K  Lines
     L  Product Line
     M  Notes
     N  10K $'s Approved Credit
     O  10k $'s Rejected Credit (Leakage)
     P  Recovery $'s
     Q  Audit Invoice #
   ========================================================= */
document.getElementById('fileInput').addEventListener('change', async (e) => {
  const file = e.target.files[0];
  if (!file) return;

  const buffer = await file.arrayBuffer();
  const data   = new Uint8Array(buffer);                          // ← fix: wrap in Uint8Array
  const wb     = XLSX.read(data, { type: 'array', cellDates: true });
  const sheet  = wb.Sheets[wb.SheetNames[0]];
  rawRows      = XLSX.utils.sheet_to_json(sheet, { defval: null, raw: true });

  normalizeAndRender();
});

/* =========================================================
   MONTH HELPERS
   Your file stores month as "JAN", "Jan", etc.
   We map to "YYYY-MM" using current year (2025).
   ========================================================= */
const MONTH_MAP = {
  JAN:'01', FEB:'02', MAR:'03', APR:'04', MAY:'05', JUN:'06',
  JUL:'07', AUG:'08', SEP:'09', OCT:'10', NOV:'11', DEC:'12'
};
const MONTH_LABEL = {
  '01':'Jan','02':'Feb','03':'Mar','04':'Apr','05':'May','06':'Jun',
  '07':'Jul','08':'Aug','09':'Sep','10':'Oct','11':'Nov','12':'Dec'
};

function toMonthKey(v) {
  if (!v) return null;

  // Date object (cellDates:true)
  if (Object.prototype.toString.call(v) === '[object Date]' && !isNaN(v)) {
    return `${v.getFullYear()}-${String(v.getMonth()+1).padStart(2,'0')}`;
  }

  // Excel serial number
  if (typeof v === 'number') {
    try {
      const d = XLSX.SSF.parse_date_code(v);
      if (d && d.y && d.m) return `${d.y}-${String(d.m).padStart(2,'0')}`;
    } catch(e) {}
  }

  const s = String(v).trim();

  // Already YYYY-MM
  if (/^\d{4}-\d{2}$/.test(s)) return s;

  // Three-letter month name (JAN / Jan / jan)
  const abbr = s.toUpperCase().slice(0, 3);
  if (MONTH_MAP[abbr]) return `2025-${MONTH_MAP[abbr]}`;

  // ISO or other date string
  const d2 = new Date(s);
  if (!isNaN(d2)) return `${d2.getFullYear()}-${String(d2.getMonth()+1).padStart(2,'0')}`;

  return null;
}

/* =========================================================
   NORMALIZE ROWS
   ========================================================= */
let rows = [];

function normalizeAndRender() {
  rows = rawRows.map(r => {
    const analyst    = (r['Analyst Name'] || r['Analyst'] || '').toString().trim() || null;
    const category   = (r['Category'] || '').toString().trim();          // "Leakage" | "Recovery"
    const type       = (r['Type'] || '').toString().trim();
    const reason     = (r[' Reason '] || r['Reason'] || '').toString().trim() || null;
    const customer   = (r['Customer Name'] || r['Customer'] || '').toString().trim() || null;
    const product    = (r['Product Line'] || r['Product'] || '').toString().trim() || null;
    const lines      = toNumber(r['Lines']) || 1;

    // ← Correct column names from your file
    const leakageAmt  = toNumber(r["10k $'s Rejected Credit (Leakage)"]);
    const recoveryAmt = toNumber(r["Recovery $'s"]);
    const approvedAmt = toNumber(r["10K $'s Approved Credit"]);

    const month = toMonthKey(r['Month']);

    return { analyst, category, type, reason, customer, product, lines, leakageAmt, recoveryAmt, approvedAmt, month };
  }).filter(r => r.analyst || r.customer || r.leakageAmt || r.recoveryAmt);

  // Populate filter dropdowns
  fillSelect('filterAnalyst',  unique(rows.map(r => r.analyst)));
  fillSelect('filterReason',   unique(rows.map(r => r.reason)));
  fillSelect('filterCustomer', unique(rows.map(r => r.customer)));
  fillSelect('filterProduct',  unique(rows.map(r => r.product)));

  renderAll();
}

/* =========================================================
   UTILITY
   ========================================================= */
function toNumber(v) {
  if (v === null || v === undefined) return 0;
  const n = Number(String(v).replace(/[$,]/g, ''));
  return Number.isFinite(n) ? n : 0;
}

function unique(arr) {
  return [...new Set(arr.filter(Boolean))].sort((a,b) => String(a).localeCompare(String(b)));
}

function fillSelect(id, values) {
  const sel = document.getElementById(id); if (!sel) return;
  const keep = sel.value;
  sel.innerHTML = '<option value="">All</option>' +
    values.map(v => `<option value="${escapeHtml(v)}">${escapeHtml(v)}</option>`).join('');
  if (values.includes(keep)) sel.value = keep;
}

function escapeHtml(s) {
  return String(s||'').replace(/[&<>"']/g, m =>
    ({'&':'&amp;','<':'&lt;','>':'&gt;','"':'&quot;',"'":'&#39;'}[m]));
}

function setText(id, txt) { const el = document.getElementById(id); if(el) el.textContent = txt; }

function money(v) {
  return Number(v||0).toLocaleString(undefined, { style:'currency', currency:'USD', maximumFractionDigits:0 });
}

/* =========================================================
   FILTERS
   ========================================================= */
document.getElementById('applyFilters').addEventListener('click', renderAll);

document.getElementById('clearFilters').addEventListener('click', () => {
  ['filterAnalyst','filterReason','filterCustomer','filterProduct'].forEach(id => {
    document.getElementById(id).value = '';
  });
  document.getElementById('filterStart').value = '';
  document.getElementById('filterEnd').value   = '';
  const t1 = document.getElementById('toggleBIDTSP'); if(t1) t1.checked = true;
  const t2 = document.getElementById('toggleISP');    if(t2) t2.checked = true;
  renderAll();
});

['toggleBIDTSP','toggleISP'].forEach(id => {
  const el = document.getElementById(id);
  if (el) el.addEventListener('change', renderAll);
});

function getFiltered() {
  const a     = document.getElementById('filterAnalyst').value;
  const rsn   = document.getElementById('filterReason').value;
  const cust  = document.getElementById('filterCustomer').value;
  const prod  = document.getElementById('filterProduct').value;
  const start = document.getElementById('filterStart').value;
  const end   = document.getElementById('filterEnd').value;
  const allowBID = document.getElementById('toggleBIDTSP')?.checked ?? true;
  const allowISP = document.getElementById('toggleISP')?.checked ?? true;

  return rows.filter(r => {
    if (a    && r.analyst  !== a)    return false;
    if (rsn  && r.reason   !== rsn)  return false;
    if (cust && r.customer !== cust) return false;
    if (prod && r.product  !== prod) return false;
    if (start && r.month && r.month < start) return false;
    if (end   && r.month && r.month > end)   return false;
    // BID/TSP toggle — your reasons include 'BID/TSP' and 'TSP'
    if (!allowBID && (r.reason === 'BID/TSP' || r.reason === 'TSP')) return false;
    // ISP toggle — your reasons include 'ISP ADJ'
    if (!allowISP && (r.reason === 'ISP ADJ' || r.reason === 'ISP')) return false;
    return true;
  });
}

/* =========================================================
   KPIs
   ========================================================= */
function computeKPIs(data) {
  const leakage  = data.reduce((s,r) => s + (r.leakageAmt  || 0), 0);
  const recovery = data.reduce((s,r) => s + (r.recoveryAmt || 0), 0);
  const lines    = data.reduce((s,r) => s + (r.lines       || 0), 0);

  return {
    leakage,
    recovery,
    combined: leakage + recovery,
    linesReviewed: lines,
    corrSub: 0,   // map to your column if available
    corrApp: 0
  };
}

/* =========================================================
   RENDER ORCHESTRATION
   ========================================================= */
function renderAll() {
  const data = getFiltered();
  const k    = computeKPIs(data);

  setText('kpiLeakage',  money(k.leakage));
  setText('kpiRecovery', money(k.recovery));
  setText('kpiCombined', money(k.combined));
  setText('kpiLines',    k.linesReviewed.toLocaleString());
  setText('kpiCorrSub',  k.corrSub.toLocaleString());
  setText('kpiCorrApp',  k.corrApp.toLocaleString());

  renderByAuditor(data);
  renderLeakageVsRecovery(data);
  renderTopCustomers(data);
  renderByProductLine(data);
  renderMonthlyTrend(data);
}

/* =========================================================
   CHART HELPERS
   ========================================================= */
function ensureChart(id, cfg) {
  if (charts[id]) { charts[id].destroy(); }
  const ctx = document.getElementById(id);
  if (!ctx) return null;
  charts[id] = new Chart(ctx, cfg);
  return charts[id];
}

function groupSum(data, keyFn, valFn) {
  const map = {};
  data.forEach(r => {
    const k = keyFn(r);
    if (!k) return;
    map[k] = (map[k] || 0) + (valFn(r) || 0);
  });
  return map;
}

function topN(obj, n = 10) {
  return Object.entries(obj)
    .sort((a,b) => b[1] - a[1])
    .slice(0, n);
}

const CHART_DEFAULTS = {
  plugins: {
    legend: { display: false },
    datalabels: { display: false }
  },
  scales: {
    x: { grid: { display: false } },
    y: { grid: { color: '#f3f4f6' }, ticks: { callback: v => '$'+Math.round(v/1000)+'k' } }
  }
};

/* =========================================================
   CHART 1 — By Auditor (Leakage + Recovery stacked)
   ========================================================= */
function renderByAuditor(data) {
  const leakMap = groupSum(data, r => r.analyst, r => r.leakageAmt);
  const recMap  = groupSum(data, r => r.analyst, r => r.recoveryAmt);
  const analysts = unique([...Object.keys(leakMap), ...Object.keys(recMap)]);

  ensureChart('byAuditor', {
    type: 'bar',
    data: {
      labels: analysts,
      datasets: [
        {
          label: 'Leakage',
          data: analysts.map(a => leakMap[a] || 0),
          backgroundColor: COLORS.leakage
        },
        {
          label: 'Recovery',
          data: analysts.map(a => recMap[a] || 0),
          backgroundColor: COLORS.recovery
        }
      ]
    },
    options: {
      responsive: true,
      plugins: {
        legend: { display: true, position: 'top' },
        datalabels: { display: false }
      },
      scales: {
        x: { stacked: true, grid: { display: false } },
        y: { stacked: true, grid: { color: '#f3f4f6' },
             ticks: { callback: v => '$'+Math.round(v/1000)+'k' } }
      }
    }
  });
}

/* =========================================================
   CHART 2 — Leakage vs Recovery (donut)
   ========================================================= */
function renderLeakageVsRecovery(data) {
  const leakage  = data.reduce((s,r) => s + (r.leakageAmt  || 0), 0);
  const recovery = data.reduce((s,r) => s + (r.recoveryAmt || 0), 0);

  ensureChart('leakageVsRecovery', {
    type: 'doughnut',
    data: {
      labels: ['Leakage', 'Recovery'],
      datasets: [{
        data: [leakage, recovery],
        backgroundColor: [COLORS.leakage, COLORS.recovery],
        borderWidth: 2
      }]
    },
    options: {
      responsive: true,
      plugins: {
        legend: { display: true, position: 'bottom' },
        datalabels: {
          display: true,
          formatter: (v, ctx) => {
            const total = ctx.dataset.data.reduce((a,b) => a+b, 0);
            return total ? Math.round(v/total*100)+'%' : '';
          },
          color: '#fff',
          font: { weight: 'bold', size: 13 }
        }
      }
    }
  });
}

/* =========================================================
   CHART 3 — Top Customers
   ========================================================= */
function renderTopCustomers(data) {
  const combined = groupSum(data, r => r.customer, r => (r.leakageAmt||0) + (r.recoveryAmt||0));
  const top      = topN(combined, 10);
  const labels   = top.map(([k]) => k);
  const values   = top.map(([,v]) => v);

  ensureChart('topCustomers', {
    type: 'bar',
    data: {
      labels,
      datasets: [{
        label: 'Combined Impact',
        data: values,
        backgroundColor: labels.map((_,i) => i % 2 === 0 ? COLORS.leakage : COLORS.recovery)
      }]
    },
    options: {
      indexAxis: 'y',
      responsive: true,
      plugins: {
        legend: { display: false },
        datalabels: { display: false }
      },
      scales: {
        x: { grid: { color: '#f3f4f6' },
             ticks: { callback: v => '$'+Math.round(v/1000)+'k' } },
        y: { grid: { display: false } }
      }
    }
  });
}

/* =========================================================
   CHART 4 — Product Line Impact
   ========================================================= */
function renderByProductLine(data) {
  const map  = groupSum(data, r => r.product, r => (r.leakageAmt||0) + (r.recoveryAmt||0));
  const top  = topN(map, 10);

  ensureChart('byProductLine', {
    type: 'bar',
    data: {
      labels: top.map(([k]) => k),
      datasets: [{
        label: 'Impact',
        data: top.map(([,v]) => v),
        backgroundColor: COLORS.leakage
      }]
    },
    options: {
      responsive: true,
      plugins: {
        legend: { display: false },
        datalabels: { display: false }
      },
      scales: {
        x: { grid: { display: false } },
        y: { grid: { color: '#f3f4f6' },
             ticks: { callback: v => '$'+Math.round(v/1000)+'k' } }
      }
    }
  });
}

/* =========================================================
   CHART 5 — Monthly Trend (line)
   ========================================================= */
function renderMonthlyTrend(data) {
  // Build sorted list of all months present
  const allMonths = unique(data.map(r => r.month).filter(Boolean)).sort();

  const leakByMonth = groupSum(data, r => r.month, r => r.leakageAmt  || 0);
  const recByMonth  = groupSum(data, r => r.month, r => r.recoveryAmt || 0);

  // Nice labels: "Jan", "Feb", etc.
  const labels = allMonths.map(m => {
    const parts = m.split('-');
    return (MONTH_LABEL[parts[1]] || parts[1]) + ' ' + (parts[0] || '');
  });

  ensureChart('monthlyTrend', {
    type: 'line',
    data: {
      labels,
      datasets: [
        {
          label: 'Leakage',
          data: allMonths.map(m => leakByMonth[m] || 0),
          borderColor: COLORS.leakage,
          backgroundColor: COLORS.leakage + '22',
          fill: true,
          tension: 0.3,
          pointRadius: 4
        },
        {
          label: 'Recovery',
          data: allMonths.map(m => recByMonth[m] || 0),
          borderColor: COLORS.recovery,
          backgroundColor: COLORS.recovery + '22',
          fill: true,
          tension: 0.3,
          pointRadius: 4
        }
      ]
    },
    options: {
      responsive: true,
      plugins: {
        legend: { display: true, position: 'top' },
        datalabels: { display: false }
      },
      scales: {
        x: { grid: { display: false } },
        y: { grid: { color: '#f3f4f6' },
             ticks: { callback: v => '$'+Math.round(v/1000)+'k' } }
      }
    }
  });
}