// =====================
// STATE
// =====================
let rawData = [];
let columns = [];
let colMeta = {};
let chartInstances = [];

const COLORS = [
  '#7f6aff','#00e5a0','#ff6b6b','#ffb347',
  '#60c4f5','#f06bbd','#a8d8b9','#ffd6d6'
];

// =====================
// UTILITIES
// =====================
function detectType(values) {
  const nonNull = values.filter(v => v !== null && v !== undefined && v !== '');
  if (nonNull.length === 0) return 'null';

  const numCount = nonNull.filter(v =>
    !isNaN(Number(v)) && v !== true && v !== false && String(v).trim() !== ''
  ).length;
  if (numCount === nonNull.length) return 'number';

  const boolCount = nonNull.filter(v =>
    v === true || v === false ||
    String(v).toLowerCase() === 'true' ||
    String(v).toLowerCase() === 'false'
  ).length;
  if (boolCount === nonNull.length) return 'boolean';

  const dateCount = nonNull.filter(v => {
    const d = new Date(v);
    return !isNaN(d.getTime()) && String(v).length > 4;
  }).length;
  if (dateCount / nonNull.length > 0.8) return 'date';

  if (numCount / nonNull.length > 0.5) return 'mixed';
  return 'string';
}

function getNumericStats(values) {
  const nums = values
    .filter(v => v !== null && v !== undefined && v !== '' && !isNaN(Number(v)))
    .map(Number);
  if (!nums.length) return null;

  const sorted  = [...nums].sort((a, b) => a - b);
  const sum     = nums.reduce((a, b) => a + b, 0);
  const mean    = sum / nums.length;
  const median  = sorted.length % 2 === 0
    ? (sorted[sorted.length / 2 - 1] + sorted[sorted.length / 2]) / 2
    : sorted[Math.floor(sorted.length / 2)];
  const variance = nums.reduce((a, b) => a + (b - mean) ** 2, 0) / nums.length;

  return {
    min: sorted[0],
    max: sorted[sorted.length - 1],
    mean,
    median,
    std: Math.sqrt(variance),
    count: nums.length
  };
}

function formatNum(n, dec = 2) {
  if (n === undefined || n === null) return '—';
  if (Math.abs(n) >= 1e6) return (n / 1e6).toFixed(1) + 'M';
  if (Math.abs(n) >= 1e3) return (n / 1e3).toFixed(1) + 'k';
  return Number(n.toFixed(dec)).toString();
}

function getCardinality(values) {
  return new Set(
    values.filter(v => v !== null && v !== undefined && v !== '')
  ).size;
}

// =====================
// PARSERS
// =====================
function parseCSV(text) {
  const lines = text.trim().split(/\r?\n/);
  if (!lines.length) return [];
  const sep = lines[0].includes('\t') ? '\t' : ',';
  const headers = splitCSVLine(lines[0], sep);
  const rows = [];
  for (let i = 1; i < lines.length; i++) {
    if (!lines[i].trim()) continue;
    const vals = splitCSVLine(lines[i], sep);
    const row = {};
    headers.forEach((h, idx) => {
      row[h] = vals[idx] !== undefined ? vals[idx] : null;
    });
    rows.push(row);
  }
  return rows;
}

function splitCSVLine(line, sep) {
  const result = [];
  let cur = '', inQ = false;
  for (let i = 0; i < line.length; i++) {
    const c = line[i];
    if (c === '"') { inQ = !inQ; continue; }
    if (c === sep && !inQ) { result.push(cur.trim()); cur = ''; continue; }
    cur += c;
  }
  result.push(cur.trim());
  return result;
}

function parseJSON(text) {
  const parsed = JSON.parse(text);
  if (Array.isArray(parsed)) return parsed;
  for (const k of Object.keys(parsed)) {
    if (Array.isArray(parsed[k])) return parsed[k];
  }
  return [parsed];
}

function parseXML(text) {
  const parser = new DOMParser();
  const doc    = parser.parseFromString(text, 'text/xml');
  const root   = doc.documentElement;
  const children = Array.from(root.children);
  if (!children.length) return [];

  const rows = [];
  const extractObj = (el) => {
    const obj = {};
    for (const child of el.children) {
      if (!child.children.length) {
        obj[child.tagName] = child.textContent.trim();
      } else {
        Object.assign(obj, extractObj(child));
      }
    }
    return obj;
  };

  if (children[0].children.length > 0 && children.length > 1) {
    children.forEach(c => rows.push(extractObj(c)));
  } else {
    const attrs = {};
    for (const attr of root.attributes) attrs['@' + attr.name] = attr.value;
    children.forEach(c => {
      const obj = { ...attrs };
      for (const child of c.children) {
        obj[child.tagName] = child.textContent.trim();
      }
      if (!Object.keys(obj).length) obj['value'] = c.textContent.trim();
      rows.push(obj);
    });
  }
  return rows;
}

function parseXLSX(buffer) {
  const wb = XLSX.read(buffer, { type: 'array' });
  const ws = wb.Sheets[wb.SheetNames[0]];
  return XLSX.utils.sheet_to_json(ws, { defval: null });
}

// =====================
// FILE HANDLER
// =====================
async function handleFile(file) {
  document.getElementById('loader').style.display = 'flex';
  try {
    const ext = file.name.split('.').pop().toLowerCase();
    let data = [];

    if (ext === 'csv') {
      data = parseCSV(await file.text());
    } else if (ext === 'json') {
      data = parseJSON(await file.text());
    } else if (ext === 'xml') {
      data = parseXML(await file.text());
    } else if (ext === 'xlsx' || ext === 'xls') {
      data = parseXLSX(new Uint8Array(await file.arrayBuffer()));
    } else {
      alert('Unsupported format. Please use JSON, CSV, XML, or XLSX.');
      document.getElementById('loader').style.display = 'none';
      return;
    }

    if (!data || !data.length) {
      alert('No data rows found in this file.');
      document.getElementById('loader').style.display = 'none';
      return;
    }

    rawData  = data;
    columns  = Array.from(new Set(data.flatMap(r => Object.keys(r))));
    buildMeta();
    renderAll(file, ext);
                                    
    document.getElementById('upload-section').style.display = 'none';
    const content = document.getElementById('content');
    content.style.display       = 'flex';
    content.style.flexDirection = 'column';
    document.getElementById('reset-btn').style.display = 'block';
  } catch (e) {
    alert('Error parsing file: ' + e.message);
    console.error(e);
  }
  document.getElementById('loader').style.display = 'none';
}

function buildMeta() {
  colMeta = {};
  columns.forEach(col => {
    const values = rawData.map(r => (r[col] !== undefined ? r[col] : null));
    const nulls  = values.filter(v => v === null || v === undefined || v === '').length;
    const type   = detectType(values);
    const stats  = (type === 'number' || type === 'mixed') ? getNumericStats(values) : null;
    const cardinality = getCardinality(values);
    const sample = values.filter(v => v !== null && v !== undefined && v !== '').slice(0, 3);
    colMeta[col] = { type, nulls, nullPct: nulls / values.length, stats, cardinality, sample, total: values.length };
  });
}

// =====================
// RENDER
// =====================
function renderAll(file, ext) {
  renderFileInfo(file, ext);
  renderSummary();
  renderSchema();
  renderPreview();
  renderVizControls();
}

function renderFileInfo(file, ext) {
  const bar  = document.getElementById('file-info-bar');
  const size = file.size > 1e6
    ? (file.size / 1e6).toFixed(1) + ' MB'
    : (file.size / 1e3).toFixed(0) + ' KB';

  bar.innerHTML = `
    <div class="info-chip"><span class="dot"></span><strong>${file.name}</strong></div>
    <div class="info-chip"><span class="stat-label">Format</span>&nbsp;<strong>${ext.toUpperCase()}</strong></div>
    <div class="info-chip"><span class="stat-label">Rows</span>&nbsp;<strong>${rawData.length.toLocaleString()}</strong></div>
    <div class="info-chip"><span class="stat-label">Columns</span>&nbsp;<strong>${columns.length}</strong></div>
    <div class="info-chip"><span class="stat-label">Size</span>&nbsp;<strong>${size}</strong></div>
  `;
}

function renderSummary() {
  const numCols     = columns.filter(c => colMeta[c].type === 'number').length;
  const totalNulls  = columns.reduce((a, c) => a + colMeta[c].nulls, 0);
  const completeness = (1 - totalNulls / (rawData.length * columns.length)) * 100;

  document.getElementById('summary-row').innerHTML = `
    <div class="sum-card"><div class="sum-label">Total rows</div><div class="sum-val accent">${rawData.length.toLocaleString()}</div></div>
    <div class="sum-card"><div class="sum-label">Columns</div><div class="sum-val">${columns.length}</div></div>
    <div class="sum-card"><div class="sum-label">Numeric cols</div><div class="sum-val green">${numCols}</div></div>
    <div class="sum-card"><div class="sum-label">Completeness</div><div class="sum-val">${completeness.toFixed(1)}%</div></div>
    <div class="sum-card"><div class="sum-label">Missing values</div><div class="sum-val">${totalNulls.toLocaleString()}</div></div>
  `;
}

function renderSchema() {
  const grid = document.getElementById('schema-grid');
  grid.innerHTML = columns.map(col => {
    const m = colMeta[col];
    const typeCls = 'type-' + (
      m.type === 'mixed'   ? 'mixed'   :
      m.type === 'null'    ? 'null'    :
      m.type === 'number'  ? 'number'  :
      m.type === 'boolean' ? 'boolean' :
      m.type === 'date'    ? 'date'    : 'string'
    );
    const fillPct = (1 - m.nullPct) * 100;

    let statsHTML = '';
    if (m.stats) {
      statsHTML = `
        <div class="stat-row"><span class="stat-label">min</span><span class="stat-val">${formatNum(m.stats.min)}</span></div>
        <div class="stat-row"><span class="stat-label">max</span><span class="stat-val">${formatNum(m.stats.max)}</span></div>
        <div class="stat-row"><span class="stat-label">mean</span><span class="stat-val">${formatNum(m.stats.mean)}</span></div>
        <div class="stat-row"><span class="stat-label">median</span><span class="stat-val">${formatNum(m.stats.median)}</span></div>
        <div class="stat-row"><span class="stat-label">std dev</span><span class="stat-val">${formatNum(m.stats.std)}</span></div>
      `;
    } else {
      statsHTML = `
        <div class="stat-row"><span class="stat-label">unique values</span><span class="stat-val">${m.cardinality.toLocaleString()}</span></div>
        <div class="stat-row"><span class="stat-label">sample</span>
          <span class="stat-val" style="max-width:160px;overflow:hidden;text-overflow:ellipsis;white-space:nowrap">
            ${m.sample.slice(0, 2).join(', ') || '—'}
          </span>
        </div>
      `;
    }

    return `
      <div class="col-card">
        <div class="col-card-header">
          <span class="col-name">${col}</span>
          <span class="type-badge ${typeCls}">${m.type}</span>
        </div>
        <div class="col-stats">
          ${statsHTML}
          <div class="stat-row">
            <span class="stat-label">non-null</span>
            <span class="stat-val">${(m.total - m.nulls).toLocaleString()} / ${m.total.toLocaleString()}</span>
          </div>
        </div>
        <div class="null-bar-wrap">
          <div class="null-bar-label"><span>Completeness</span><span>${fillPct.toFixed(0)}%</span></div>
          <div class="null-bar-track"><div class="null-bar-fill" style="width:${fillPct}%"></div></div>
        </div>
      </div>
    `;
  }).join('');
}

function renderPreview() {
  const LIMIT  = 100;
  const sample = rawData.slice(0, LIMIT);
  const table  = document.getElementById('preview-table');

  const thead = `<thead><tr>${columns.map(c => `<th>${c}</th>`).join('')}</tr></thead>`;
  const tbody = '<tbody>' + sample.map(row =>
    '<tr>' + columns.map(c => {
      const v = row[c];
      if (v === null || v === undefined || v === '') return '<td class="td-null">null</td>';
      if (!isNaN(Number(v)) && v !== '' && v !== true && v !== false) return `<td class="td-num">${v}</td>`;
      if (v === true || v === false || String(v).toLowerCase() === 'true' || String(v).toLowerCase() === 'false')
        return `<td class="td-bool">${v}</td>`;
      return `<td>${String(v).slice(0, 80)}</td>`;
    }).join('') + '</tr>'
  ).join('') + '</tbody>';

  table.innerHTML = thead + tbody;
}

function renderVizControls() {
  const xSel   = document.getElementById('viz-x');
  const ySel   = document.getElementById('viz-y');
  xSel.innerHTML = columns.map(c => `<option value="${c}">${c}</option>`).join('');

  const numCols = columns.filter(c => colMeta[c].type === 'number' || colMeta[c].type === 'mixed');
  const yCols   = numCols.length ? numCols : columns;
  ySel.innerHTML = yCols.map(c => `<option value="${c}">${c}</option>`).join('');

  if (numCols.length && xSel.options.length) {
    for (let i = 0; i < xSel.options.length; i++) {
      if (colMeta[xSel.options[i].value].type === 'string') {
        xSel.selectedIndex = i; break;
      }
    }
  }
  handleVizTypeChange();
}

function handleVizTypeChange() {
  const type     = document.getElementById('viz-type').value;
  const binsGroup = document.getElementById('bins-group');
  const xGroup   = document.getElementById('x-group');
  const yGroup   = document.getElementById('y-group');

  binsGroup.style.display = type === 'histogram' ? 'flex' : 'none';
  xGroup.style.display    = type === 'histogram' ? 'none' : 'flex';
  yGroup.style.display    = 'flex';

  if (type === 'histogram') {
    yGroup.querySelector('label').textContent = 'Column';
  } else if (type === 'scatter') {
    yGroup.querySelector('label').textContent  = 'Y axis';
    xGroup.querySelector('label').textContent  = 'X axis';
  } else {
    yGroup.querySelector('label').textContent  = 'Y axis / Value';
    xGroup.querySelector('label').textContent  = 'X axis / Category';
  }
}

// =====================
// CHART CREATION
// =====================
function addChart() {
  const type    = document.getElementById('viz-type').value;
  const xCol    = document.getElementById('viz-x').value;
  const yCol    = document.getElementById('viz-y').value;
  const maxRows = parseInt(document.getElementById('viz-maxrows').value) || 200;
  const bins    = parseInt(document.getElementById('viz-bins').value)    || 15;
  const subset  = rawData.slice(0, maxRows);

  const blockId = 'chart-' + Date.now();
  const block   = document.createElement('div');
  block.className = 'chart-block';
  block.id = blockId;

  let title = '', subtitle = '';
  if (type === 'histogram') {
    title    = `Distribution of ${yCol}`;
    subtitle = `Histogram · ${bins} bins · ${subset.length} rows`;
  } else if (type === 'pie') {
    title    = `${yCol} by ${xCol}`;
    subtitle = `Pie chart · ${subset.length} rows`;
  } else if (type === 'scatter') {
    title    = `${xCol} vs ${yCol}`;
    subtitle = `Scatter plot · ${subset.length} rows`;
  } else {
    title    = `${yCol} by ${xCol}`;
    subtitle = `${type.charAt(0).toUpperCase() + type.slice(1)} chart · ${subset.length} rows`;
  }

  block.innerHTML = `
    <div class="chart-block-header">
      <div>
        <div class="chart-block-title">${title}</div>
        <div class="chart-block-subtitle">${subtitle}</div>
      </div>
      <button class="remove-chart-btn" data-id="${blockId}">remove</button>
    </div>
    <div class="chart-block-body">
      <div class="chart-wrap" style="height:${type === 'pie' ? 340 : 300}px">
        <canvas id="canvas-${blockId}" role="img" aria-label="${title}"></canvas>
      </div>
    </div>
  `;
  document.getElementById('charts-container').appendChild(block);
  block.querySelector('.remove-chart-btn').addEventListener('click', () => removeChart(blockId));

  requestAnimationFrame(() => buildChart(blockId, type, xCol, yCol, subset, bins));
}

function buildChart(blockId, type, xCol, yCol, data, bins) {
  const ctx = document.getElementById('canvas-' + blockId);
  if (!ctx) return;

  let config;
  if      (type === 'bar')       config = buildBar(xCol, yCol, data);
  else if (type === 'line')      config = buildLine(xCol, yCol, data);
  else if (type === 'pie')       config = buildPie(xCol, yCol, data);
  else if (type === 'scatter')   config = buildScatter(xCol, yCol, data);
  else if (type === 'histogram') config = buildHistogram(yCol, data, bins);
  if (!config) return;

  const instance = new Chart(ctx, {
    ...config,
    options: {
      ...config.options,
      responsive: true,
      maintainAspectRatio: false,
      plugins: {
        legend: {
          display: type === 'pie',
          labels: { color: '#7b7e8c', font: { family: 'DM Mono', size: 11 }, boxWidth: 10, padding: 14 }
        },
        tooltip: {
          backgroundColor: '#1d1f26',
          borderColor: 'rgba(255,255,255,0.1)',
          borderWidth: 1,
          titleColor: '#e8e9ef',
          bodyColor: '#7b7e8c',
          titleFont: { family: 'DM Mono', size: 11 },
          bodyFont:  { family: 'DM Mono', size: 11 }
        },
        ...(config.options && config.options.plugins ? config.options.plugins : {})
      },
      scales: type === 'pie' ? undefined : {
        x: {
          ticks: { color: '#7b7e8c', font: { family: 'DM Mono', size: 10 }, maxRotation: 45 },
          grid:  { color: 'rgba(255,255,255,0.04)' },
          border:{ color: 'rgba(255,255,255,0.08)' }
        },
        y: {
          ticks: { color: '#7b7e8c', font: { family: 'DM Mono', size: 10 } },
          grid:  { color: 'rgba(255,255,255,0.04)' },
          border:{ color: 'rgba(255,255,255,0.08)' }
        },
        ...(config.options && config.options.scales ? config.options.scales : {})
      }
    }
  });
  chartInstances.push({ id: blockId, instance });
}

function buildBar(xCol, yCol, data) {
  const groups = {};
  data.forEach(r => {
    const k = String(r[xCol] ?? 'null').slice(0, 30);
    const v = Number(r[yCol]);
    if (!isNaN(v)) groups[k] = (groups[k] || 0) + v;
  });
  const sorted = Object.entries(groups).sort((a, b) => b[1] - a[1]).slice(0, 40);
  return {
    type: 'bar',
    data: {
      labels: sorted.map(e => e[0]),
      datasets: [{
        label: yCol,
        data: sorted.map(e => parseFloat(e[1].toFixed(2))),
        backgroundColor: COLORS[0] + 'cc',
        borderColor: COLORS[0],
        borderWidth: 1,
        borderRadius: 4
      }]
    }
  };
}

function buildLine(xCol, yCol, data) {
  const pts    = data.map(r => ({ x: r[xCol], y: Number(r[yCol]) })).filter(p => !isNaN(p.y)).slice(0, 300);
  const labels = pts.map(p => String(p.x ?? '').slice(0, 20));
  return {
    type: 'line',
    data: {
      labels,
      datasets: [{
        label: yCol,
        data: pts.map(p => parseFloat(p.y.toFixed(4))),
        borderColor: COLORS[0],
        backgroundColor: COLORS[0] + '22',
        borderWidth: 2,
        pointRadius: pts.length > 80 ? 0 : 3,
        tension: 0.3,
        fill: true
      }]
    }
  };
}

function buildPie(xCol, yCol, data) {
  const groups = {};
  data.forEach(r => {
    const k = String(r[xCol] ?? 'null').slice(0, 30);
    const v = Number(r[yCol]);
    if (!isNaN(v)) groups[k] = (groups[k] || 0) + v;
  });
  const sorted = Object.entries(groups).sort((a, b) => b[1] - a[1]).slice(0, 12);
  return {
    type: 'doughnut',
    data: {
      labels: sorted.map(e => e[0]),
      datasets: [{
        data: sorted.map(e => parseFloat(e[1].toFixed(2))),
        backgroundColor: COLORS.map(c => c + 'cc'),
        borderColor: '#14161b',
        borderWidth: 2
      }]
    }
  };
}

function buildScatter(xCol, yCol, data) {
  const pts = data
    .map(r => ({ x: Number(r[xCol]), y: Number(r[yCol]) }))
    .filter(p => !isNaN(p.x) && !isNaN(p.y));
  return {
    type: 'scatter',
    data: {
      datasets: [{
        label: `${xCol} vs ${yCol}`,
        data: pts,
        backgroundColor: COLORS[0] + '88',
        borderColor: COLORS[0] + 'cc',
        pointRadius: 4,
        pointHoverRadius: 6
      }]
    }
  };
}

function buildHistogram(col, data, bins) {
  const vals = data.map(r => Number(r[col])).filter(v => !isNaN(v));
  if (!vals.length) return null;

  const min    = Math.min(...vals);
  const max    = Math.max(...vals);
  const step   = (max - min) / bins;
  const counts = Array(bins).fill(0);
  const labels = [];

  for (let i = 0; i < bins; i++) {
    const from = min + i * step;
    const to   = min + (i + 1) * step;
    labels.push(formatNum(from, 1));
    vals.forEach(v => { if (v >= from && (v < to || i === bins - 1)) counts[i]++; });
  }

  return {
    type: 'bar',
    data: {
      labels,
      datasets: [{
        label: col,
        data: counts,
        backgroundColor: COLORS[1] + 'bb',
        borderColor: COLORS[1],
        borderWidth: 1,
        borderRadius: 3,
        categoryPercentage: 1,
        barPercentage: 0.98
      }]
    },
    options: { plugins: { legend: { display: false } } }
  };
}

function removeChart(blockId) {
  const inst = chartInstances.find(c => c.id === blockId);
  if (inst) {
    inst.instance.destroy();
    chartInstances = chartInstances.filter(c => c.id !== blockId);
  }
  const el = document.getElementById(blockId);
  if (el) el.remove();
}

function clearCharts() {
  chartInstances.forEach(c => c.instance.destroy());
  chartInstances = [];
  document.getElementById('charts-container').innerHTML = '';
}

// =====================
// EVENTS
// =====================
document.getElementById('file-input').addEventListener('change', e => {
  if (e.target.files[0]) handleFile(e.target.files[0]);
});

const dz = document.getElementById('drop-zone');
dz.addEventListener('dragover', e => { e.preventDefault(); dz.classList.add('drag-over'); });
dz.addEventListener('dragleave', () => dz.classList.remove('drag-over'));
dz.addEventListener('drop', e => {
  e.preventDefault();
  dz.classList.remove('drag-over');
  if (e.dataTransfer.files[0]) handleFile(e.dataTransfer.files[0]);
});

document.querySelectorAll('.tab-btn').forEach(btn => {
  btn.addEventListener('click', () => {
    document.querySelectorAll('.tab-btn').forEach(b  => b.classList.remove('active'));
    document.querySelectorAll('.tab-panel').forEach(p => p.classList.remove('active'));
    btn.classList.add('active');
    document.getElementById('tab-' + btn.dataset.tab).classList.add('active');
  });
});

document.getElementById('reset-btn').addEventListener('click', () => {
  clearCharts();
  rawData = []; columns = []; colMeta = {};
  document.getElementById('content').style.display = 'none';
  document.getElementById('upload-section').style.display = 'flex';
  document.getElementById('reset-btn').style.display = 'none';
  document.getElementById('file-input').value = '';
  document.querySelectorAll('.tab-btn')[0].click();
});

document.getElementById('viz-type').addEventListener('change', handleVizTypeChange);
document.getElementById('add-chart-btn').addEventListener('click', addChart);
document.getElementById('clear-charts-btn').addEventListener('click', clearCharts);