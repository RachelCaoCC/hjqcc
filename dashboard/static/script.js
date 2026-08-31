const sources = ['budget', 'forecast', 'si', 'so'];
let lastDetails = [];

const formatNumber = (value) => value === null || value === undefined || value === '' ? '—' : new Intl.NumberFormat('zh-CN', { maximumFractionDigits: 0 }).format(Number(value));
const formatPercent = (value) => value === null || value === undefined ? '—' : `${Number(value).toFixed(1)}%`;
const showToast = (message) => { const toast = document.getElementById('toast'); toast.textContent = message; toast.classList.add('show'); window.setTimeout(() => toast.classList.remove('show'), 2600); };

function updateUploadStatus() {
  const count = sources.filter((source) => document.getElementById(source).files.length).length;
  document.getElementById('uploadStatus').textContent = count ? `已选择 ${count}/4 份文件，可以生成分析` : '上传任意一份数据文件即可生成分析';
}

function attachFileEvents() {
  sources.forEach((source) => {
    const input = document.getElementById(source);
    const card = document.querySelector(`[data-source="${source}"]`);
    const filename = card.querySelector('.file-name');
    input.addEventListener('change', () => {
      const file = input.files[0];
      filename.textContent = file ? file.name : '尚未选择文件';
      card.classList.toggle('has-file', Boolean(file));
      updateUploadStatus();
    });
    ['dragenter', 'dragover'].forEach((eventName) => card.addEventListener(eventName, (event) => { event.preventDefault(); card.classList.add('dragging'); }));
    ['dragleave', 'drop'].forEach((eventName) => card.addEventListener(eventName, (event) => { event.preventDefault(); card.classList.remove('dragging'); }));
    card.addEventListener('drop', (event) => {
      const [file] = event.dataTransfer.files;
      if (!file) return;
      if (!/\.(xlsx|xls|csv)$/i.test(file.name)) return showToast('仅支持 Excel 或 CSV 文件');
      const transfer = new DataTransfer(); transfer.items.add(file); input.files = transfer.files; input.dispatchEvent(new Event('change'));
    });
  });
}

function addInsightCards(insights) {
  const grid = document.getElementById('insightGrid'); grid.innerHTML = '';
  insights.forEach((insight) => { const card = document.createElement('article'); card.className = 'insight-card'; card.innerHTML = `<h3>${insight.title}</h3><p>${insight.content}</p>`; grid.appendChild(card); });
}

function cell(value, className = '') { const td = document.createElement('td'); td.className = className; td.textContent = value; return td; }
function renderTable(details) {
  const body = document.getElementById('dataBody'); body.innerHTML = '';
  details.forEach((row) => {
    const tr = document.createElement('tr');
    tr.append(cell(row['渠道']), cell(row['区域']), cell(formatNumber(row['预算']), 'number'), cell(formatNumber(row['预测']), 'number'), cell(formatNumber(row.SI), 'number'), cell(formatNumber(row.SO), 'number'), cell(formatPercent(row['预测/预算']), 'number'), cell(formatPercent(row['SI达成率']), 'number'), cell(formatPercent(row['SO达成率']), 'number'));
    tr.append(cell(formatNumber(row['SO-预测']), `number ${row['SO-预测'] < 0 ? 'negative' : 'positive'}`), cell(formatNumber(row['SI-SO']), `number ${row['SI-SO'] < 0 ? 'negative' : 'positive'}`)); body.appendChild(tr);
  });
  document.getElementById('rowCount').textContent = `${details.length} 条数据`;
  document.getElementById('exportButton').disabled = !details.length;
}

function updateDashboard(data) {
  const summary = data.summary;
  [['budgetValue', summary['预算']], ['forecastValue', summary['预测']], ['siValue', summary.SI], ['soValue', summary.SO]].forEach(([id, value]) => document.getElementById(id).textContent = formatNumber(value));
  document.getElementById('forecastRate').textContent = `预测 / 预算 ${formatPercent(summary.forecastRate)}`;
  document.getElementById('siRate').textContent = `预算达成 ${formatPercent(summary.siRate)}`;
  document.getElementById('soRate').textContent = `预算达成 ${formatPercent(summary.soRate)}`;
  document.getElementById('sourceMeta').textContent = Object.values(data.sources).map((item) => `${item.sheet} · ${item.rows} 行`).join('  /  ');
  addInsightCards(data.insights); lastDetails = data.details; renderTable(lastDetails); showToast('经营分析已生成');
  if (data.forecast) renderForecast(data.forecast);
}

function renderForecast(data) {
  const sales = data.sales;
  const expenses = data.expenses;
  document.getElementById('forecastPanel').hidden = false;
  document.getElementById('salesForecastTotal').textContent = formatNumber(sales.annualTotal);
  document.getElementById('expenseForecastTotal').textContent = formatNumber(expenses.annualTotal);
  const renderMonths = (targetId, months) => {
    const target = document.getElementById(targetId); target.innerHTML = '';
    months.forEach((month) => { const item = document.createElement('div'); item.className = 'mini-month'; item.innerHTML = `<span>${month.label}</span><strong>${formatNumber(month.total)}</strong>`; target.appendChild(item); });
  };
  renderMonths('salesForecastMonths', sales.monthly);
  renderMonths('expenseForecastMonths', expenses.monthly);
}

async function analyse() {
  const selected = sources.filter((source) => document.getElementById(source).files.length);
  if (!selected.length) return showToast('请至少上传一份预算、预测、SI 或 SO 文件');
  const button = document.getElementById('analyseButton'); const formData = new FormData();
  selected.forEach((source) => formData.append(source, document.getElementById(source).files[0]));
  button.disabled = true; button.innerHTML = '<span>正在分析数据</span><span class="loading-dot">···</span>';
  try { const response = await fetch('/api/analyse', { method: 'POST', body: formData }); const data = await response.json(); if (!response.ok || data.status !== 'success') throw new Error(data.message || '分析请求失败'); updateDashboard(data); }
  catch (error) { showToast(error.message || '网络异常，请稍后重试'); }
  finally { button.disabled = false; button.innerHTML = '<span>生成经营分析</span><span aria-hidden="true">→</span>'; }
}

function exportCsv() {
  if (!lastDetails.length) return;
  const columns = ['渠道', '区域', '预算', '预测', 'SI', 'SO', '预测/预算', 'SI达成率', 'SO达成率', 'SO-预测', 'SI-SO'];
  const escape = (value) => `"${String(value ?? '').replaceAll('"', '""')}"`;
  const rows = [columns, ...lastDetails.map((row) => columns.map((column) => row[column]))].map((row) => row.map(escape).join(',')).join('\n');
  const link = document.createElement('a'); link.href = URL.createObjectURL(new Blob([`\uFEFF${rows}`], { type: 'text/csv;charset=utf-8' })); link.download = '区域经营达成分析.csv'; link.click(); URL.revokeObjectURL(link.href);
}

document.addEventListener('DOMContentLoaded', () => { attachFileEvents(); document.getElementById('analyseButton').addEventListener('click', analyse); document.getElementById('exportButton').addEventListener('click', exportCsv); });
