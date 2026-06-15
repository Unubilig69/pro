#!/usr/bin/env node
/**
 * Production Analysis Infographic Generator
 * Usage: node generate.js <path-to-csv-or-xlsx>  [output.html]
 */

const fs   = require('fs');
const path = require('path');

// ── 1. Parse input ──────────────────────────────────────────────────────────
const inputFile  = process.argv[2];
const outputFile = process.argv[3] || 'infographic.html';

if (!inputFile) {
  console.error('Usage: node generate.js <data.csv|data.xlsx> [output.html]');
  process.exit(1);
}

function loadData(filePath) {
  const ext = path.extname(filePath).toLowerCase();
  if (ext === '.csv') {
    const raw = fs.readFileSync(filePath, 'utf-8').replace(/^\uFEFF/, ''); // strip BOM
    const lines = raw.split(/\r?\n/).filter(Boolean);
    const headers = lines[0].split(',').map(h => h.replace(/"/g, '').trim());
    return lines.slice(1).map(line => {
      const vals = line.match(/(".*?"|[^,]+|(?<=,)(?=,)|(?<=,)$|^(?=,))/g) || line.split(',');
      const row = {};
      headers.forEach((h, i) => {
        const v = (vals[i] || '').replace(/"/g, '').trim();
        row[h] = v;
      });
      return row;
    }).filter(r => r.production_unit);
  }
  if (ext === '.xlsx' || ext === '.xls') {
    const XLSX = require('xlsx');
    const wb = XLSX.readFile(filePath);
    const ws = wb.Sheets[wb.SheetNames[0]];
    return XLSX.utils.sheet_to_json(ws, { defval: '' });
  }
  throw new Error('Unsupported file type: ' + ext);
}

const rawData = loadData(inputFile);

// ── 2. Numeric helpers ───────────────────────────────────────────────────────
const num = v => { const n = parseFloat(v); return isNaN(n) ? 0 : n; };
const fmt = (n, dec=0) => n.toLocaleString('mn-MN', { maximumFractionDigits: dec });
const fmtM = n => { // millions
  if (Math.abs(n) >= 1e9) return (n/1e9).toFixed(1) + 'B';
  if (Math.abs(n) >= 1e6) return (n/1e6).toFixed(1) + 'M';
  return fmt(n);
};

const MONTHS = ['1-р сар','2-р сар','3-р сар','4-р сар','5-р сар','6-р сар',
                 '7-р сар','8-р сар','9-р сар','10-р сар','11-р сар','12-р сар'];

// ── 3. Aggregate data ────────────────────────────────────────────────────────
const data = rawData.map(r => ({
  year:       +r.year,
  month:      +r.month,
  unit:       r.production_unit,
  hour:       num(r.hour),
  wage:       num(r.wage),
  production: num(r.production),
  B1:         num(r.B1),
  B2:         num(r.B2),
  pyHour:     num(r.prev_year_hour),
  pyProd:     num(r.prev_year_production),
  pyB1:       num(r.prev_year_B1),
  pyB2:       num(r.prev_year_B2),
  avgHour:    num(r.avg_hour),
  avgProd:    num(r.avg_production),
  avgB1:      num(r.avg_B1),
  avgB2:      num(r.avg_B2),
  pyWage:     num(r.prev_year_wage),
  avgWage:    num(r.avg_wage),
}));

const years = [...new Set(data.map(d => d.year))].sort();
const units = [...new Set(data.map(d => d.unit))].sort();

// Total KPIs per year
function yearTotals(yr) {
  const rows = data.filter(d => d.year === yr);
  return {
    wage:       rows.reduce((s,r) => s + r.wage, 0),
    production: rows.reduce((s,r) => s + r.production, 0),
    hour:       rows.reduce((s,r) => s + r.hour, 0),
    B1:         rows.reduce((s,r) => s + r.B1, 0) / (rows.length || 1),
    B2:         rows.reduce((s,r) => s + r.B2, 0) / (rows.length || 1),
  };
}

const totals = {};
years.forEach(y => totals[y] = yearTotals(y));

// Monthly trend (all units combined) for a given year
function monthlyTrend(yr) {
  const out = [];
  for (let m = 1; m <= 12; m++) {
    const rows = data.filter(d => d.year === yr && d.month === m);
    if (!rows.length) continue;
    out.push({
      month: m,
      label: MONTHS[m-1],
      wage:       rows.reduce((s,r) => s + r.wage, 0),
      production: rows.reduce((s,r) => s + r.production, 0),
      hour:       rows.reduce((s,r) => s + r.hour, 0),
      B1:         rows.reduce((s,r) => s + r.B1, 0) / rows.length,
      B2:         rows.reduce((s,r) => s + r.B2, 0) / rows.length,
    });
  }
  return out;
}

// Per-unit totals for latest year
const latestYear = Math.max(...years);
function unitTotals(yr) {
  return units.map(u => {
    const rows = data.filter(d => d.year === yr && d.unit === u);
    return {
      unit: u,
      wage:       rows.reduce((s,r) => s + r.wage, 0),
      production: rows.reduce((s,r) => s + r.production, 0),
      hour:       rows.reduce((s,r) => s + r.hour, 0),
      B1:         rows.reduce((s,r) => s + r.B1, 0) / (rows.length || 1),
      B2:         rows.reduce((s,r) => s + r.B2, 0) / (rows.length || 1),
    };
  }).filter(u => u.production > 0).sort((a,b) => b.production - a.production);
}

const unitData = unitTotals(latestYear);
const trend2025 = monthlyTrend(2025);
const trend2026 = monthlyTrend(2026);

// ── 4. Build chart data as JSON strings ─────────────────────────────────────
const chartData = JSON.stringify({
  years,
  totals,
  unitData,
  trend2025,
  trend2026,
  units,
  latestYear,
  MONTHS,
});

// ── 5. HTML template ─────────────────────────────────────────────────────────
const html = `<!DOCTYPE html>
<html lang="mn">
<head>
<meta charset="UTF-8"/>
<meta name="viewport" content="width=device-width,initial-scale=1"/>
<title>Үйлдвэрлэлийн шинжилгээ — ${latestYear}</title>
<style>
  :root {
    --bg:       #0D1117;
    --surface:  #161B22;
    --card:     #1C2330;
    --border:   #30363D;
    --accent:   #F5A623;
    --accent2:  #4FC3F7;
    --accent3:  #81C784;
    --accent4:  #EF5350;
    --text:     #E6EDF3;
    --muted:    #8B949E;
    --font:     'Segoe UI', system-ui, sans-serif;
  }
  *, *::before, *::after { box-sizing: border-box; margin: 0; padding: 0; }
  body {
    font-family: var(--font);
    background: var(--bg);
    color: var(--text);
    min-height: 100vh;
    padding: 24px;
  }

  /* ── Header ── */
  .header {
    display: flex; align-items: flex-start; justify-content: space-between;
    border-bottom: 1px solid var(--border);
    padding-bottom: 20px; margin-bottom: 32px;
  }
  .header-left h1 {
    font-size: 28px; font-weight: 700; letter-spacing: -0.5px;
    color: var(--accent);
  }
  .header-left p { color: var(--muted); font-size: 13px; margin-top: 4px; }
  .year-badge {
    background: var(--accent); color: #000;
    font-weight: 800; font-size: 22px;
    border-radius: 8px; padding: 6px 18px;
  }

  /* ── KPI row ── */
  .kpi-row {
    display: grid;
    grid-template-columns: repeat(auto-fit, minmax(180px, 1fr));
    gap: 14px; margin-bottom: 32px;
  }
  .kpi-card {
    background: var(--card); border: 1px solid var(--border);
    border-radius: 12px; padding: 18px 20px;
    position: relative; overflow: hidden;
  }
  .kpi-card::before {
    content: ''; position: absolute; top: 0; left: 0;
    width: 4px; height: 100%; background: var(--accent-color, var(--accent));
    border-radius: 12px 0 0 12px;
  }
  .kpi-label { font-size: 11px; text-transform: uppercase;
                letter-spacing: 1px; color: var(--muted); }
  .kpi-value { font-size: 26px; font-weight: 700;
                color: var(--accent-color, var(--text)); margin: 6px 0 2px; }
  .kpi-sub   { font-size: 11px; color: var(--muted); }
  .kpi-delta { font-size: 12px; font-weight: 600; margin-top: 6px; }
  .up   { color: var(--accent3); }
  .down { color: var(--accent4); }

  /* ── Section headers ── */
  .section { margin-bottom: 32px; }
  .section-title {
    font-size: 14px; font-weight: 700; letter-spacing: 1px;
    text-transform: uppercase; color: var(--muted);
    border-left: 3px solid var(--accent); padding-left: 10px;
    margin-bottom: 16px;
  }

  /* ── 2-col grid ── */
  .two-col { display: grid; grid-template-columns: 1fr 1fr; gap: 16px; }
  @media(max-width:800px){ .two-col { grid-template-columns: 1fr; } }

  /* ── Chart containers ── */
  .chart-card {
    background: var(--card); border: 1px solid var(--border);
    border-radius: 12px; padding: 20px; position: relative;
  }
  .chart-title {
    font-size: 12px; font-weight: 700; text-transform: uppercase;
    letter-spacing: 0.8px; color: var(--muted); margin-bottom: 14px;
  }
  canvas { display: block; width: 100% !important; }

  /* ── Unit table ── */
  .unit-table { width: 100%; border-collapse: collapse; font-size: 13px; }
  .unit-table th {
    text-align: left; font-size: 10px; text-transform: uppercase;
    letter-spacing: 0.8px; color: var(--muted);
    padding: 8px 10px; border-bottom: 1px solid var(--border);
  }
  .unit-table td { padding: 8px 10px; border-bottom: 1px solid #1e2530; }
  .unit-table tr:last-child td { border-bottom: none; }
  .unit-table tr:hover td { background: #1e2530; }
  .unit-name  { font-weight: 600; max-width: 180px; }
  .bar-cell   { width: 120px; }
  .bar-wrap   { background: var(--border); border-radius: 4px; height: 6px; overflow: hidden; }
  .bar-fill   { height: 100%; border-radius: 4px; background: var(--accent); }
  .num-right  { text-align: right; }

  /* ── Comparison table (2025 vs 2026) ── */
  .compare-grid {
    display: grid;
    grid-template-columns: repeat(auto-fit, minmax(140px, 1fr));
    gap: 10px;
  }
  .cmp-card {
    background: var(--surface); border: 1px solid var(--border);
    border-radius: 10px; padding: 14px 16px; text-align: center;
  }
  .cmp-metric { font-size: 11px; color: var(--muted); margin-bottom: 8px;
                text-transform: uppercase; letter-spacing: 0.7px; }
  .cmp-vals   { display: flex; justify-content: center; gap: 12px; }
  .cmp-val    { }
  .cmp-year   { font-size: 9px; color: var(--muted); }
  .cmp-num    { font-size: 18px; font-weight: 700; }
  .y2025 { color: var(--accent2); }
  .y2026 { color: var(--accent); }

  /* ── B1 / B2 gauge row ── */
  .gauge-row { display: flex; gap: 12px; flex-wrap: wrap; }
  .gauge-item {
    flex: 1; min-width: 120px;
    background: var(--card); border: 1px solid var(--border);
    border-radius: 10px; padding: 14px; text-align: center;
  }
  .gauge-label { font-size: 10px; color: var(--muted); text-transform: uppercase;
                  letter-spacing: 0.7px; margin-bottom: 6px; }
  .gauge-num   { font-size: 22px; font-weight: 800; }
  .gauge-unit  { font-size: 11px; color: var(--muted); }

  /* ── Footer ── */
  .footer {
    margin-top: 40px; padding-top: 16px;
    border-top: 1px solid var(--border);
    color: var(--muted); font-size: 11px; text-align: center;
  }
</style>
</head>
<body>

<!-- ── HEADER ────────────────────────────────────────────────────────── -->
<div class="header">
  <div class="header-left">
    <h1>🏭 Үйлдвэрлэлийн шинжилгээ</h1>
    <p>Production Performance Analysis · Дэлгэрэнгүй тайлан</p>
  </div>
  <div class="year-badge" id="yearBadge">${latestYear}</div>
</div>

<!-- ── KPI CARDS ──────────────────────────────────────────────────────── -->
<div class="kpi-row" id="kpiRow"></div>

<!-- ── YEAR COMPARISON ───────────────────────────────────────────────── -->
<div class="section">
  <div class="section-title">Жилийн харьцуулалт (2025 vs 2026)</div>
  <div class="compare-grid" id="compareGrid"></div>
</div>

<!-- ── B1 / B2 EFFICIENCY ────────────────────────────────────────────── -->
<div class="section">
  <div class="section-title">Үр ашгийн үзүүлэлт — ${latestYear}</div>
  <div class="gauge-row" id="gaugeRow"></div>
</div>

<!-- ── CHARTS ROW ─────────────────────────────────────────────────────── -->
<div class="two-col section">
  <div class="chart-card">
    <div class="chart-title">Сарын үйлдвэрлэл (ш)</div>
    <canvas id="prodChart" height="220"></canvas>
  </div>
  <div class="chart-card">
    <div class="chart-title">Сарын цалин (₮)</div>
    <canvas id="wageChart" height="220"></canvas>
  </div>
</div>

<div class="two-col section">
  <div class="chart-card">
    <div class="chart-title">Ажлын цаг (цаг)</div>
    <canvas id="hourChart" height="220"></canvas>
  </div>
  <div class="chart-card">
    <div class="chart-title">B1 / B2 сарын дундаж</div>
    <canvas id="b1b2Chart" height="220"></canvas>
  </div>
</div>

<!-- ── UNIT TABLE ────────────────────────────────────────────────────── -->
<div class="section">
  <div class="section-title">Цехийн үзүүлэлт — ${latestYear}</div>
  <div class="chart-card">
    <table class="unit-table" id="unitTable">
      <thead>
        <tr>
          <th>Цех</th>
          <th class="num-right">Үйлдвэрлэл (ш)</th>
          <th class="bar-cell"></th>
          <th class="num-right">Цалин (₮)</th>
          <th class="num-right">Цаг</th>
          <th class="num-right">B1</th>
          <th class="num-right">B2</th>
        </tr>
      </thead>
      <tbody id="unitTableBody"></tbody>
    </table>
  </div>
</div>

<!-- ── PRODUCTION MIX PIE ─────────────────────────────────────────────── -->
<div class="section">
  <div class="section-title">Цехийн үйлдвэрлэлийн эзлэх хувь — ${latestYear}</div>
  <div class="chart-card" style="max-width:520px;margin:auto;">
    <canvas id="pieChart" height="300"></canvas>
  </div>
</div>

<div class="footer">
  Үүсгэсэн огноо: ${new Date().toLocaleDateString('mn-MN')} &nbsp;·&nbsp;
  Эх өгөгдөл: production_analysis_${latestYear}.csv
</div>

<!-- ── DATA + SCRIPTS ─────────────────────────────────────────────────── -->
<script>
const DATA = ${chartData};
</script>
<script>
// ── Inline micro chart library (no CDN needed) ──────────────────────────────
// Draws line/bar/pie onto a <canvas> using the 2D API directly.

const C = {
  bg:      '#1C2330',
  border:  '#30363D',
  accent:  '#F5A623',
  accent2: '#4FC3F7',
  accent3: '#81C784',
  accent4: '#EF5350',
  muted:   '#8B949E',
  text:    '#E6EDF3',
};

const UNIT_COLORS = [
  '#F5A623','#4FC3F7','#81C784','#EF5350',
  '#BA68C8','#FFB74D','#4DD0E1','#AED581',
  '#F06292','#FFD54F','#7986CB','#4DB6AC',
  '#FF8A65','#A1887F','#90A4AE','#CE93D8'
];

function px(canvas) {
  const dpr = window.devicePixelRatio || 1;
  const rect = canvas.getBoundingClientRect();
  const w = rect.width  || canvas.offsetWidth  || 400;
  const h = canvas.height || 220;
  canvas.width  = w * dpr;
  canvas.height = h * dpr;
  const ctx = canvas.getContext('2d');
  ctx.scale(dpr, dpr);
  return { ctx, w, h };
}

/* ── Line chart ── */
function lineChart(canvasId, datasets, labels, {yFmt = v => v, title=''} = {}) {
  const canvas = document.getElementById(canvasId);
  if (!canvas) return;
  const { ctx, w, h } = px(canvas);

  const pad = { top: 20, right: 20, bottom: 40, left: 72 };
  const cw = w - pad.left - pad.right;
  const ch = h - pad.top  - pad.bottom;

  // find global min/max
  const allVals = datasets.flatMap(d => d.values);
  const minVal = 0;
  const maxVal = Math.max(...allVals) * 1.1 || 1;

  const xStep = cw / (labels.length - 1 || 1);
  const yScale = v => ch - ((v - minVal) / (maxVal - minVal)) * ch;

  ctx.fillStyle = C.bg;
  ctx.fillRect(0, 0, w, h);

  // grid lines
  ctx.strokeStyle = C.border;
  ctx.lineWidth = 0.5;
  for (let i = 0; i <= 4; i++) {
    const y = pad.top + (ch / 4) * i;
    ctx.beginPath();
    ctx.moveTo(pad.left, y); ctx.lineTo(pad.left + cw, y);
    ctx.stroke();
    const val = maxVal - (maxVal / 4) * i;
    ctx.fillStyle = C.muted; ctx.font = '10px Segoe UI';
    ctx.textAlign = 'right';
    ctx.fillText(yFmt(val), pad.left - 6, y + 3);
  }

  // x labels
  ctx.textAlign = 'center'; ctx.fillStyle = C.muted; ctx.font = '10px Segoe UI';
  labels.forEach((l, i) => {
    const x = pad.left + i * xStep;
    ctx.fillText(l.substring(0, 4), x, h - pad.bottom + 16);
  });

  // datasets
  datasets.forEach(ds => {
    const pts = ds.values.map((v, i) => ({
      x: pad.left + i * xStep,
      y: pad.top + yScale(v),
    }));

    // fill
    ctx.beginPath();
    ctx.moveTo(pts[0].x, pad.top + ch);
    pts.forEach(p => ctx.lineTo(p.x, p.y));
    ctx.lineTo(pts[pts.length-1].x, pad.top + ch);
    ctx.closePath();
    ctx.fillStyle = ds.color + '22';
    ctx.fill();

    // line
    ctx.beginPath();
    pts.forEach((p, i) => i === 0 ? ctx.moveTo(p.x, p.y) : ctx.lineTo(p.x, p.y));
    ctx.strokeStyle = ds.color;
    ctx.lineWidth = 2.5;
    ctx.lineJoin = 'round';
    ctx.stroke();

    // dots
    pts.forEach(p => {
      ctx.beginPath();
      ctx.arc(p.x, p.y, 3.5, 0, Math.PI*2);
      ctx.fillStyle = ds.color;
      ctx.fill();
    });
  });

  // legend
  if (datasets.length > 1) {
    let lx = pad.left;
    datasets.forEach(ds => {
      ctx.fillStyle = ds.color;
      ctx.fillRect(lx, 4, 14, 5);
      ctx.fillStyle = C.muted; ctx.font = '10px Segoe UI'; ctx.textAlign = 'left';
      ctx.fillText(ds.label, lx + 17, 10);
      lx += 80;
    });
  }
}

/* ── Bar chart ── */
function barChart(canvasId, datasets, labels, {yFmt = v => v} = {}) {
  const canvas = document.getElementById(canvasId);
  if (!canvas) return;
  const { ctx, w, h } = px(canvas);

  const pad = { top: 20, right: 20, bottom: 40, left: 72 };
  const cw = w - pad.left - pad.right;
  const ch = h - pad.top  - pad.bottom;
  const nGroups = labels.length;
  const nSeries = datasets.length;
  const groupW  = cw / nGroups;
  const barW    = Math.min(groupW * 0.7 / nSeries, 24);

  const maxVal = Math.max(...datasets.flatMap(d => d.values)) * 1.1 || 1;
  const yScale = v => ch - (v / maxVal) * ch;

  ctx.fillStyle = C.bg;
  ctx.fillRect(0, 0, w, h);

  // grid
  ctx.strokeStyle = C.border; ctx.lineWidth = 0.5;
  for (let i = 0; i <= 4; i++) {
    const y = pad.top + (ch / 4) * i;
    ctx.beginPath();
    ctx.moveTo(pad.left, y); ctx.lineTo(pad.left + cw, y);
    ctx.stroke();
    const val = maxVal - (maxVal / 4) * i;
    ctx.fillStyle = C.muted; ctx.font = '10px Segoe UI'; ctx.textAlign = 'right';
    ctx.fillText(yFmt(val), pad.left - 6, y + 3);
  }

  // bars
  datasets.forEach((ds, si) => {
    ds.values.forEach((v, gi) => {
      const groupX = pad.left + gi * groupW + groupW * 0.15;
      const x = groupX + si * (barW + 2);
      const bh = (v / maxVal) * ch;
      const y  = pad.top + yScale(v);

      ctx.fillStyle = ds.color + 'CC';
      ctx.beginPath();
      const r = 3;
      ctx.roundRect(x, y, barW, bh, [r, r, 0, 0]);
      ctx.fill();
    });
  });

  // x labels
  ctx.textAlign = 'center'; ctx.fillStyle = C.muted; ctx.font = '10px Segoe UI';
  labels.forEach((l, i) => {
    const x = pad.left + i * groupW + groupW / 2;
    ctx.fillText(l.substring(0, 4), x, h - pad.bottom + 16);
  });

  // legend
  if (datasets.length > 1) {
    let lx = pad.left;
    datasets.forEach(ds => {
      ctx.fillStyle = ds.color;
      ctx.fillRect(lx, 4, 14, 8);
      ctx.fillStyle = C.muted; ctx.font = '10px Segoe UI'; ctx.textAlign = 'left';
      ctx.fillText(ds.label, lx + 17, 11);
      lx += 80;
    });
  }
}

/* ── Pie chart ── */
function pieChart(canvasId, values, labels, colors) {
  const canvas = document.getElementById(canvasId);
  if (!canvas) return;
  const { ctx, w, h } = px(canvas);

  const total = values.reduce((s,v) => s+v, 0) || 1;
  const cx = w * 0.38, cy = h / 2, r = Math.min(cx, cy) * 0.82;

  ctx.fillStyle = C.bg;
  ctx.fillRect(0, 0, w, h);

  let startAngle = -Math.PI / 2;
  values.forEach((v, i) => {
    const sweep = (v / total) * Math.PI * 2;
    ctx.beginPath();
    ctx.moveTo(cx, cy);
    ctx.arc(cx, cy, r, startAngle, startAngle + sweep);
    ctx.closePath();
    ctx.fillStyle = colors[i % colors.length];
    ctx.fill();
    ctx.strokeStyle = C.bg;
    ctx.lineWidth = 1.5;
    ctx.stroke();
    startAngle += sweep;
  });

  // donut hole
  ctx.beginPath();
  ctx.arc(cx, cy, r * 0.48, 0, Math.PI*2);
  ctx.fillStyle = C.bg;
  ctx.fill();

  // legend
  const lx = w * 0.72, ly0 = 20;
  ctx.font = '11px Segoe UI';
  labels.forEach((l, i) => {
    const pct = ((values[i] / total) * 100).toFixed(1);
    const ly  = ly0 + i * 18;
    if (ly + 16 > h) return;
    ctx.fillStyle = colors[i % colors.length];
    ctx.beginPath();
    ctx.arc(lx, ly + 5, 5, 0, Math.PI*2);
    ctx.fill();
    ctx.fillStyle = C.text; ctx.textAlign = 'left';
    const short = l.length > 14 ? l.substring(0,13)+'…' : l;
    ctx.fillText(short, lx + 10, ly + 9);
    ctx.fillStyle = C.muted;
    ctx.fillText(pct + '%', lx + 10, ly + 20);
  });
}

// ── Render KPI cards ─────────────────────────────────────────────────────────
function renderKPIs() {
  const yr = DATA.latestYear;
  const t  = DATA.totals[yr];
  const py = DATA.totals[yr - 1] || {};
  const delta = (cur, prev) => {
    if (!prev) return '';
    const pct = ((cur - prev) / prev * 100).toFixed(1);
    return pct >= 0
      ? \`<div class="kpi-delta up">▲ \${pct}% өмнөх жилээс</div>\`
      : \`<div class="kpi-delta down">▼ \${Math.abs(pct)}% өмнөх жилээс</div>\`;
  };
  const kpis = [
    { label:'Нийт үйлдвэрлэл', value: fmtBig(t.production), sub:'ширхэг', color:'#F5A623', prev: py.production, cur: t.production },
    { label:'Нийт цалин',       value: fmtBig(t.wage),       sub:'төгрөг',  color:'#4FC3F7', prev: py.wage,       cur: t.wage },
    { label:'Нийт ажлын цаг',   value: fmtBig(t.hour),       sub:'цаг',     color:'#81C784', prev: py.hour,       cur: t.hour },
    { label:'Дундаж B1',        value: t.B1.toFixed(2),      sub:'нэгж/цаг',color:'#EF5350', prev: py.B1,         cur: t.B1 },
    { label:'Дундаж B2',        value: t.B2.toFixed(2),      sub:'нэгж/цалин',color:'#BA68C8',prev: py.B2,       cur: t.B2 },
  ];
  document.getElementById('kpiRow').innerHTML = kpis.map(k => \`
    <div class="kpi-card" style="--accent-color:\${k.color}">
      <div class="kpi-label">\${k.label}</div>
      <div class="kpi-value">\${k.value}</div>
      <div class="kpi-sub">\${k.sub}</div>
      \${delta(k.cur, k.prev)}
    </div>
  \`).join('');
}

function fmtBig(n) {
  if (n >= 1e9) return (n/1e9).toFixed(2) + 'B';
  if (n >= 1e6) return (n/1e6).toFixed(2) + 'M';
  return Math.round(n).toLocaleString();
}
function shortNum(n) {
  if (n >= 1e9) return (n/1e9).toFixed(1) + 'B';
  if (n >= 1e6) return (n/1e6).toFixed(1) + 'M';
  if (n >= 1e3) return (n/1e3).toFixed(0) + 'K';
  return n.toFixed(1);
}

// ── Year comparison grid ─────────────────────────────────────────────────────
function renderCompare() {
  const t25 = DATA.totals[2025] || {};
  const t26 = DATA.totals[2026] || {};
  const metrics = [
    { label:'Үйлдвэрлэл (ш)', v25: t25.production, v26: t26.production },
    { label:'Цалин (₮)',       v25: t25.wage,       v26: t26.wage },
    { label:'Ажлын цаг',       v25: t25.hour,       v26: t26.hour },
    { label:'Дундаж B1',       v25: t25.B1,         v26: t26.B1, dec:2 },
    { label:'Дундаж B2',       v25: t25.B2,         v26: t26.B2, dec:2 },
  ];
  document.getElementById('compareGrid').innerHTML = metrics.map(m => {
    const f = v => m.dec ? (v||0).toFixed(m.dec) : shortNum(v||0);
    return \`<div class="cmp-card">
      <div class="cmp-metric">\${m.label}</div>
      <div class="cmp-vals">
        <div class="cmp-val y2025"><div class="cmp-year">2025</div><div class="cmp-num">\${f(m.v25)}</div></div>
        <div class="cmp-val y2026"><div class="cmp-year">2026</div><div class="cmp-num">\${f(m.v26)}</div></div>
      </div>
    </div>\`;
  }).join('');
}

// ── Gauge row (B1 & B2 per unit) ─────────────────────────────────────────────
function renderGauges() {
  const top5 = DATA.unitData.slice(0,8);
  document.getElementById('gaugeRow').innerHTML = top5.map((u,i) => \`
    <div class="gauge-item">
      <div class="gauge-label">\${u.unit.length>12 ? u.unit.substring(0,11)+'…' : u.unit}</div>
      <div class="gauge-num" style="color:\${UNIT_COLORS[i]}">\${u.B1.toFixed(1)}</div>
      <div class="gauge-unit">B1 / <span style="color:\${UNIT_COLORS[i]};opacity:.7">\${u.B2.toFixed(0)}</span> B2</div>
    </div>
  \`).join('');
}

// ── Unit table ────────────────────────────────────────────────────────────────
function renderUnitTable() {
  const maxProd = Math.max(...DATA.unitData.map(u => u.production)) || 1;
  document.getElementById('unitTableBody').innerHTML = DATA.unitData.map((u,i) => {
    const pct = (u.production / maxProd * 100).toFixed(1);
    return \`<tr>
      <td class="unit-name" style="color:\${UNIT_COLORS[i]}">\${u.unit}</td>
      <td class="num-right">\${Math.round(u.production).toLocaleString()}</td>
      <td class="bar-cell">
        <div class="bar-wrap"><div class="bar-fill" style="width:\${pct}%;background:\${UNIT_COLORS[i]}"></div></div>
      </td>
      <td class="num-right">\${shortNum(u.wage)}</td>
      <td class="num-right">\${Math.round(u.hour).toLocaleString()}</td>
      <td class="num-right">\${u.B1.toFixed(2)}</td>
      <td class="num-right">\${u.B2.toFixed(1)}</td>
    </tr>\`;
  }).join('');
}

// ── Draw all charts ───────────────────────────────────────────────────────────
function drawCharts() {
  const months25 = DATA.trend2025.map(d => DATA.MONTHS[d.month-1]);
  const months26 = DATA.trend2026.map(d => DATA.MONTHS[d.month-1]);
  // use shared month labels (2025 usually fuller)
  const allMonths = DATA.MONTHS.filter((_,i) => {
    const m = i+1;
    return DATA.trend2025.some(d=>d.month===m) || DATA.trend2026.some(d=>d.month===m);
  });
  const get25 = key => allMonths.map((_,i) => {
    const m = i+1; const row = DATA.trend2025.find(d=>d.month===m); return row ? row[key] : 0;
  });
  const get26 = key => allMonths.map((_,i) => {
    const m = i+1; const row = DATA.trend2026.find(d=>d.month===m); return row ? row[key] : 0;
  });

  lineChart('prodChart',
    [{ label:'2025', color: C.accent2, values: get25('production') },
     { label:'2026', color: C.accent,  values: get26('production') }],
    allMonths, { yFmt: v => shortNum(v) });

  barChart('wageChart',
    [{ label:'2025', color: C.accent2, values: get25('wage') },
     { label:'2026', color: C.accent,  values: get26('wage') }],
    allMonths, { yFmt: v => shortNum(v) });

  lineChart('hourChart',
    [{ label:'2025', color: C.accent3, values: get25('hour') },
     { label:'2026', color: C.accent4, values: get26('hour') }],
    allMonths, { yFmt: v => shortNum(v) });

  lineChart('b1b2Chart',
    [{ label:'B1 avg', color: C.accent,  values: get26('B1') },
     { label:'B2 avg', color: C.accent2, values: get26('B2') }],
    allMonths, { yFmt: v => v.toFixed(0) });

  pieChart('pieChart',
    DATA.unitData.map(u => u.production),
    DATA.unitData.map(u => u.unit),
    UNIT_COLORS);
}

// ── Boot ──────────────────────────────────────────────────────────────────────
renderKPIs();
renderCompare();
renderGauges();
renderUnitTable();
drawCharts();
</script>
</body>
</html>`;

// ── 6. Write output ──────────────────────────────────────────────────────────
fs.writeFileSync(outputFile, html, 'utf-8');
console.log(`✅  Infographic written → ${outputFile}`);
console.log(`   Units: ${units.length}  |  Years: ${years.join(', ')}  |  Rows: ${data.length}`);