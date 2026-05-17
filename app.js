const HISTORY_KEY = 'web-excel-analysis-history-v1';
const SETTINGS_PREFIX = 'web-excel-analysis-file-settings:';
const MAX_FILE_SIZE = 25 * 1024 * 1024;
const PAGE_SIZE = 50;

const state = {
  workbook: null,
  workbookName: '',
  fileSignature: '',
  activeSheet: '',
  activeView: 'analysis',
  mappingMode: 'tagToRows',
  chartTypes: ['bar', 'line', 'pie', 'table'],
  crossSort: { key: '__value', direction: 'desc' },
  reportBlocks: ['summary', 'crossTable', 'chart'],
  rows: [],
  fields: [],
  filteredRows: [],
  activeField: '',
  crossDimensions: [],
  isFieldManagerCollapsed: false,
  isDimensionBuilderCollapsed: false,
  crossRows: [],
  businessTags: [],
  editingTagId: '',
  selectedRowIds: new Set(),
  previewFieldKeyword: '',
  page: 1,
  history: JSON.parse(localStorage.getItem(HISTORY_KEY) || '[]')
};

const els = {
  fileInput: document.querySelector('#fileInput'),
  dropZone: document.querySelector('#dropZone'),
  sheetSelect: document.querySelector('#sheetSelect'),
  headerRowInput: document.querySelector('#headerRowInput'),
  searchInput: document.querySelector('#searchInput'),
  filterFieldSelect: document.querySelector('#filterFieldSelect'),
  filterValueInput: document.querySelector('#filterValueInput'),
  previewFieldSearchInput: document.querySelector('#previewFieldSearchInput'),
  onlyMissingInput: document.querySelector('#onlyMissingInput'),
  onlyDuplicateInput: document.querySelector('#onlyDuplicateInput'),
  onlyOutlierInput: document.querySelector('#onlyOutlierInput'),
  clearFiltersButton: document.querySelector('#clearFiltersButton'),
  clearHistoryButton: document.querySelector('#clearHistoryButton'),
  historyList: document.querySelector('#historyList'),
  fileTitle: document.querySelector('#fileTitle'),
  fileMeta: document.querySelector('#fileMeta'),
  message: document.querySelector('#message'),
  emptyState: document.querySelector('#emptyState'),
  analysisArea: document.querySelector('#analysisArea'),
  fieldManager: document.querySelector('#fieldManager'),
  fieldList: document.querySelector('#fieldList'),
  toggleFieldManagerButton: document.querySelector('#toggleFieldManagerButton'),
  fieldManagerSummary: document.querySelector('#fieldManagerSummary'),
  chartTitle: document.querySelector('#chartTitle'),
  chartTypeControls: document.querySelector('#chartTypeControls'),
  chartArea: document.querySelector('#chartArea'),
  dimensionPool: document.querySelector('#dimensionPool'),
  selectedDimensionList: document.querySelector('#selectedDimensionList'),
  dimensionBuilder: document.querySelector('#dimensionBuilder'),
  toggleDimensionBuilderButton: document.querySelector('#toggleDimensionBuilderButton'),
  dimensionBuilderSummary: document.querySelector('#dimensionBuilderSummary'),
  metricSelect: document.querySelector('#metricSelect'),
  aggSelect: document.querySelector('#aggSelect'),
  crossTableHead: document.querySelector('#crossTableHead'),
  crossTableBody: document.querySelector('#crossTableBody'),
  tableTitle: document.querySelector('#tableTitle'),
  dataTable: document.querySelector('#dataTable'),
  tagManageArea: document.querySelector('#tagManageArea'),
  tagMappingArea: document.querySelector('#tagMappingArea'),
  reportArea: document.querySelector('#reportArea'),
  reportTitleInput: document.querySelector('#reportTitleInput'),
  reportSummaryInput: document.querySelector('#reportSummaryInput'),
  reportIncludeSummary: document.querySelector('#reportIncludeSummary'),
  reportIncludeCrossTable: document.querySelector('#reportIncludeCrossTable'),
  reportIncludeChart: document.querySelector('#reportIncludeChart'),
  previewReportButton: document.querySelector('#previewReportButton'),
  exportMdButton: document.querySelector('#exportMdButton'),
  exportPdfButton: document.querySelector('#exportPdfButton'),
  reportPreview: document.querySelector('#reportPreview'),
  tagNameInput: document.querySelector('#tagNameInput'),
  tagDescInput: document.querySelector('#tagDescInput'),
  saveTagButton: document.querySelector('#saveTagButton'),
  cancelTagEditButton: document.querySelector('#cancelTagEditButton'),
  tagTableBody: document.querySelector('#tagTableBody'),
  mappingTagSelect: document.querySelector('#mappingTagSelect'),
  tagToRowsPanel: document.querySelector('#tagToRowsPanel'),
  rowToTagPanel: document.querySelector('#rowToTagPanel'),
  applyMappingButton: document.querySelector('#applyMappingButton'),
  clearMappingButton: document.querySelector('#clearMappingButton'),
  selectAllMappingInput: document.querySelector('#selectAllMappingInput'),
  selectedMappingCount: document.querySelector('#selectedMappingCount'),
  mappingTable: document.querySelector('#mappingTable'),
  rowMappingTable: document.querySelector('#rowMappingTable'),
  prevPageButton: document.querySelector('#prevPageButton'),
  nextPageButton: document.querySelector('#nextPageButton'),
  pageInfo: document.querySelector('#pageInfo'),
  cleanupButton: document.querySelector('#cleanupButton'),
  exportDataButton: document.querySelector('#exportDataButton'),
  exportReportButton: document.querySelector('#exportReportButton'),
  exportChartButton: document.querySelector('#exportChartButton'),
  exportSettingsButton: document.querySelector('#exportSettingsButton'),
  importSettingsInput: document.querySelector('#importSettingsInput')
};

function isBlank(value) {
  return value === null || value === undefined || String(value).trim() === '';
}

function normalize(value) {
  if (value instanceof Date) return value.toISOString().slice(0, 10);
  return String(value ?? '').trim();
}

function toNumber(value) {
  const number = Number(String(value ?? '').replaceAll(',', '').replaceAll('￥', ''));
  return Number.isFinite(number) ? number : null;
}

function parseDate(value) {
  if (value instanceof Date && !Number.isNaN(value.getTime())) return value;
  if (typeof value === 'number' && value > 20000 && value < 90000) {
    return new Date(Math.round((value - 25569) * 86400 * 1000));
  }
  const text = normalize(value);
  if (!text) return null;
  const date = new Date(text.replaceAll('.', '-').replaceAll('/', '-'));
  return Number.isNaN(date.getTime()) ? null : date;
}

function formatNumber(value) {
  const number = Number(value);
  if (!Number.isFinite(number)) return '0';
  return Math.round(number).toLocaleString('zh-CN');
}

function formatMetricValue(value, agg = 'count') {
  if (agg === 'count') return formatNumber(value);
  return `${formatNumber(Number(value) / 10000)}万`;
}

function percent(value) {
  return `${Math.round((Number(value) || 0) * 1000) / 10}%`;
}

function median(values) {
  if (!values.length) return 0;
  const sorted = [...values].sort((a, b) => a - b);
  const mid = Math.floor(sorted.length / 2);
  return sorted.length % 2 ? sorted[mid] : (sorted[mid - 1] + sorted[mid]) / 2;
}

function quantile(values, q) {
  if (!values.length) return 0;
  const sorted = [...values].sort((a, b) => a - b);
  const position = (sorted.length - 1) * q;
  const base = Math.floor(position);
  const rest = position - base;
  return sorted[base + 1] !== undefined ? sorted[base] + rest * (sorted[base + 1] - sorted[base]) : sorted[base];
}

function inferType(values) {
  const filled = values.filter((value) => !isBlank(value));
  if (!filled.length) return 'text';
  const sample = filled.slice(0, 100);
  const numericCount = sample.filter((value) => toNumber(value) !== null).length;
  const dateCount = sample.filter((value) => parseDate(value)).length;
  const uniqueCount = new Set(filled.map(normalize)).size;
  const uniqueRate = uniqueCount / filled.length;
  if (numericCount / sample.length >= 0.8) return 'number';
  if (dateCount / sample.length >= 0.75) return 'date';
  if (uniqueCount <= 20 || uniqueRate <= 0.45) return 'category';
  return 'text';
}

function typeLabel(type) {
  return { number: '数值', date: '日期', category: '分类', text: '文本' }[type] || type;
}

function visibleFields() {
  return state.fields.filter((field) => field.visible);
}

function numberFields() {
  return visibleFields().filter((field) => field.type === 'number');
}

function categoryFields() {
  return visibleFields().filter((field) => field.type !== 'number');
}

function ensureBusinessTagField() {
  const tagName = '业务标识';
  if (!state.fields.some((field) => field.name === tagName)) {
    state.fields.push({ name: tagName, type: 'category', visible: true, emptyRate: 1, system: true });
  }
  state.rows.forEach((row) => {
    if (!(tagName in row)) row[tagName] = '';
  });
  updateFieldEmptyRates();
}

function ensureDefaultBusinessTags() {
  if (state.businessTags.length) return;
  state.businessTags = [
    { id: 'tag-important', name: '重点关注', description: '需要优先分析或复核的数据行' },
    { id: 'tag-review', name: '待复核', description: '需要人工确认的数据行' },
    { id: 'tag-normal', name: '常规数据', description: '默认业务分类' }
  ];
}

function visiblePreviewFields() {
  const keyword = state.previewFieldKeyword.trim().toLowerCase();
  const fields = visibleFields();
  return keyword ? fields.filter((field) => field.name.toLowerCase().includes(keyword)) : fields;
}

function businessTagCounts() {
  const counts = new Map();
  state.rows.forEach((row) => {
    const tag = normalize(row['业务标识']);
    if (tag) counts.set(tag, (counts.get(tag) || 0) + 1);
  });
  return counts;
}

function makeFileSignature(file) {
  return [file.name, file.size, file.lastModified].join('|');
}

function settingsStorageKey() {
  return state.fileSignature ? `${SETTINGS_PREFIX}${state.fileSignature}` : '';
}

function collectFileSettings() {
  return {
    version: 1,
    workbookName: state.workbookName,
    fileSignature: state.fileSignature,
    activeSheet: state.activeSheet,
    fields: state.fields.map((field) => ({
      name: field.name,
      type: field.type,
      visible: field.visible
    })),
    businessTags: state.businessTags,
    rowMappings: state.rows.map((row) => ({
      index: row.__index,
      valuesKey: row.__valuesKey,
      businessTag: normalize(row['业务标识'])
    })).filter((item) => item.businessTag),
    crossDimensions: state.crossDimensions
  };
}

function saveFileSettings() {
  const key = settingsStorageKey();
  if (!key || !state.rows.length) return;
  localStorage.setItem(key, JSON.stringify(collectFileSettings()));
}

function applyFileSettings(settings, options = {}) {
  if (!settings || typeof settings !== 'object') return false;
  if (Array.isArray(settings.businessTags) && settings.businessTags.length) {
    state.businessTags = settings.businessTags.map((tag) => ({
      id: tag.id || `tag-${Date.now()}-${Math.random()}`,
      name: tag.name,
      description: tag.description || ''
    })).filter((tag) => tag.name);
  }
  if (Array.isArray(settings.fields)) {
    settings.fields.forEach((savedField) => {
      const field = state.fields.find((item) => item.name === savedField.name);
      if (!field) return;
      if (savedField.type) field.type = savedField.type;
      if (typeof savedField.visible === 'boolean') field.visible = savedField.visible;
    });
  }
  if (Array.isArray(settings.rowMappings)) {
    const mappings = new Map(settings.rowMappings.map((item) => [item.valuesKey || String(item.index), item.businessTag]));
    state.rows.forEach((row) => {
      const tag = mappings.get(row.__valuesKey) || mappings.get(String(row.__index));
      if (tag) row['业务标识'] = tag;
    });
  }
  if (Array.isArray(settings.crossDimensions)) {
    state.crossDimensions = settings.crossDimensions.filter((name) => state.fields.some((field) => field.name === name));
  }
  updateFieldEmptyRates();
  if (options.persist) saveFileSettings();
  return true;
}

function restoreFileSettings() {
  const key = settingsStorageKey();
  if (!key) return false;
  const raw = localStorage.getItem(key);
  if (!raw) return false;
  try {
    return applyFileSettings(JSON.parse(raw));
  } catch {
    return false;
  }
}

function updateFieldEmptyRates() {
  state.fields.forEach((field) => {
    field.emptyRate = state.rows.filter((row) => isBlank(row[field.name])).length / Math.max(1, state.rows.length);
  });
}

function setMessage(text, tone = 'info') {
  els.message.hidden = !text;
  els.message.textContent = text || '';
  els.message.className = `message ${tone}`;
}

function readWorkbook(file) {
  return new Promise((resolve, reject) => {
    const reader = new FileReader();
    reader.onerror = () => reject(new Error('文件读取失败'));
    reader.onload = () => {
      try {
        resolve(XLSX.read(reader.result, { type: 'array', cellDates: true }));
      } catch (error) {
        reject(error);
      }
    };
    reader.readAsArrayBuffer(file);
  });
}

async function handleFile(file) {
  if (!file) return;
  if (!/\.(xls|xlsx)$/i.test(file.name)) {
    setMessage('请上传 .xls 或 .xlsx 标准 Excel 文件。', 'error');
    return;
  }
  if (file.size > MAX_FILE_SIZE) {
    setMessage('文件超过 25MB，请拆分后再上传。', 'error');
    return;
  }
  if (!window.XLSX) {
    setMessage('Excel 解析库加载失败，请确认网络可访问 CDN。', 'error');
    return;
  }
  setMessage('正在解析文件，请稍候...');
  try {
    state.workbook = await readWorkbook(file);
    state.workbookName = file.name;
    state.fileSignature = makeFileSignature(file);
    state.activeSheet = state.workbook.SheetNames[0] || '';
    els.headerRowInput.value = 1;
    renderSheetOptions();
    loadSheet();
    setMessage('');
  } catch (error) {
    setMessage(`解析失败：${error.message || '文件可能为空、损坏或格式不受支持。'}`, 'error');
  }
}

function renderSheetOptions() {
  els.sheetSelect.innerHTML = state.workbook.SheetNames
    .map((name) => `<option value="${escapeHtml(name)}">${escapeHtml(name)}</option>`)
    .join('');
  els.sheetSelect.value = state.activeSheet;
  els.sheetSelect.disabled = false;
}

function loadSheet() {
  const sheet = state.workbook?.Sheets[state.activeSheet];
  if (!sheet) return;
  const matrix = XLSX.utils.sheet_to_json(sheet, { header: 1, defval: '', raw: false });
  const headerIndex = Math.max(0, Number(els.headerRowInput.value || 1) - 1);
  const headers = (matrix[headerIndex] || [])
    .map((cell, index) => normalize(cell) || `字段${index + 1}`)
    .filter(Boolean);
  if (!headers.length) {
    setMessage('没有识别到表头，请调整表头行号。', 'error');
    return;
  }
  state.rows = matrix.slice(headerIndex + 1)
    .filter((line) => line.some((cell) => !isBlank(cell)))
    .map((line, index) => {
      const row = { __id: `${Date.now()}-${index}`, __index: index + 1 };
      headers.forEach((header, columnIndex) => {
        row[header] = line[columnIndex] ?? '';
      });
      row.__valuesKey = headers.map((header) => normalize(row[header])).join('||');
      return row;
    });
  state.fields = headers.map((name) => ({
    name,
    type: inferType(state.rows.map((row) => row[name])),
    visible: true,
    emptyRate: state.rows.filter((row) => isBlank(row[name])).length / Math.max(1, state.rows.length)
  }));
  ensureBusinessTagField();
  ensureDefaultBusinessTags();
  state.activeField = state.fields[0]?.name || '';
  state.crossDimensions = categoryFields().slice(0, 2).map((field) => field.name);
  state.selectedRowIds.clear();
  state.page = 1;
  saveHistory();
  const restored = restoreFileSettings();
  renderAll();
  if (restored) setMessage('已自动恢复该文件上次保存的字段、业务标识和映射设置。');
}

function duplicateIds() {
  const counts = new Map();
  state.rows.forEach((row) => {
    const key = visibleFields().map((field) => normalize(row[field.name])).join('||');
    counts.set(key, (counts.get(key) || 0) + 1);
  });
  return new Set(state.rows.filter((row) => {
    const key = visibleFields().map((field) => normalize(row[field.name])).join('||');
    return counts.get(key) > 1;
  }).map((row) => row.__id));
}

function outlierIds() {
  const ids = new Set();
  numberFields().forEach((field) => {
    const pairs = state.rows
      .map((row) => ({ id: row.__id, value: toNumber(row[field.name]) }))
      .filter((item) => item.value !== null);
    const values = pairs.map((item) => item.value);
    const q1 = quantile(values, 0.25);
    const q3 = quantile(values, 0.75);
    const iqr = q3 - q1;
    const low = q1 - 1.5 * iqr;
    const high = q3 + 1.5 * iqr;
    pairs.forEach((item) => {
      if (iqr > 0 && (item.value < low || item.value > high)) ids.add(item.id);
    });
  });
  return ids;
}

function applyFilters() {
  const keyword = els.searchInput.value.trim().toLowerCase();
  const field = els.filterFieldSelect.value;
  const value = els.filterValueInput.value.trim().toLowerCase();
  const duplicates = duplicateIds();
  const outliers = outlierIds();
  state.filteredRows = state.rows.filter((row) => {
    const rowText = visibleFields().map((item) => normalize(row[item.name])).join(' ').toLowerCase();
    const fieldText = field ? normalize(row[field]).toLowerCase() : '';
    return (!keyword || rowText.includes(keyword))
      && (!field || !value || fieldText.includes(value))
      && (!els.onlyMissingInput.checked || visibleFields().some((item) => isBlank(row[item.name])))
      && (!els.onlyDuplicateInput.checked || duplicates.has(row.__id))
      && (!els.onlyOutlierInput.checked || outliers.has(row.__id));
  });
  state.page = Math.min(state.page, totalPages());
}

function renderAll() {
  applyFilters();
  const hasRows = state.rows.length > 0;
  if (els.emptyState) els.emptyState.hidden = true;
  document.querySelectorAll('[data-view-panel]').forEach((panel) => {
    panel.hidden = !hasRows || panel.dataset.viewPanel !== state.activeView;
  });
  els.cleanupButton.disabled = !hasRows;
  els.exportDataButton.disabled = !hasRows;
  els.exportReportButton.disabled = !hasRows;
  els.exportChartButton.disabled = !hasRows;
  els.exportSettingsButton.disabled = !hasRows;
  els.fileTitle.textContent = state.workbookName || '上传 Excel 后开始分析';
  els.fileMeta.textContent = hasRows
    ? `${state.activeSheet} · ${state.rows.length} 行 · ${state.fields.length} 字段`
    : '文件不会上传服务器，所有分析在当前浏览器完成。';
  renderControls();
  renderFields();
  renderCross();
  renderChart();
  renderTable();
  renderTagManagement();
  renderMappingControls();
  renderMappingTable();
  renderRowMappingTable();
  renderReportPreview();
  renderHistory();
}

function renderControls() {
  const fieldOptions = visibleFields().map((field) => `<option value="${escapeHtml(field.name)}">${escapeHtml(field.name)}</option>`).join('');
  const currentFilter = els.filterFieldSelect.value;
  els.filterFieldSelect.innerHTML = `<option value="">筛选字段</option>${fieldOptions}`;
  els.filterFieldSelect.value = visibleFields().some((field) => field.name === currentFilter) ? currentFilter : '';

  els.metricSelect.innerHTML = numberFields().map((field) => `<option value="${escapeHtml(field.name)}">${escapeHtml(field.name)}</option>`).join('');
  if (!els.metricSelect.value && numberFields()[0]) els.metricSelect.value = numberFields()[0].name;
  state.crossDimensions = state.crossDimensions.filter((name) => categoryFields().some((field) => field.name === name));
  if (!state.crossDimensions.length && categoryFields()[0]) state.crossDimensions = [categoryFields()[0].name];
  renderDimensionPicker();
}

function renderDimensionPicker() {
  const selected = new Set(state.crossDimensions);
  const availableCount = categoryFields().filter((field) => !selected.has(field.name)).length;
  els.dimensionBuilder.classList.toggle('collapsed', state.isDimensionBuilderCollapsed);
  els.dimensionBuilderSummary.hidden = !state.isDimensionBuilderCollapsed;
  els.toggleDimensionBuilderButton.textContent = state.isDimensionBuilderCollapsed ? '展开维度' : '收起维度';
  els.toggleDimensionBuilderButton.setAttribute('aria-expanded', String(!state.isDimensionBuilderCollapsed));
  els.dimensionBuilderSummary.textContent = `可选 ${availableCount} 个 · 已选 ${state.crossDimensions.length ? state.crossDimensions.join('、') : '暂无维度'}`;
  els.dimensionPool.innerHTML = categoryFields().filter((field) => !selected.has(field.name)).map((field) => `
    <button class="dimension-chip" draggable="true" data-field="${escapeHtml(field.name)}">
      <span>${escapeHtml(field.name)}</span>
      <small>添加</small>
    </button>
  `).join('') || '<p class="muted">没有更多可选维度</p>';
  els.selectedDimensionList.innerHTML = state.crossDimensions.map((name, index) => `
    <div class="dimension-item" draggable="true" data-field="${escapeHtml(name)}">
      <span class="drag-handle">::</span>
      <strong>${escapeHtml(name)}</strong>
      <button class="text-button" data-action="remove-dimension" data-field="${escapeHtml(name)}">移除</button>
      <small>${index + 1}</small>
    </div>
  `).join('') || '<p class="muted">拖入或点击字段作为交叉分析维度</p>';
}

function renderFields() {
  const visibleCount = visibleFields().length;
  els.fieldManager.classList.toggle('collapsed', state.isFieldManagerCollapsed);
  els.fieldManagerSummary.hidden = !state.isFieldManagerCollapsed;
  els.toggleFieldManagerButton.textContent = state.isFieldManagerCollapsed ? '展开字段' : '收起字段';
  els.toggleFieldManagerButton.setAttribute('aria-expanded', String(!state.isFieldManagerCollapsed));
  els.fieldManagerSummary.textContent = `字段 ${visibleCount}/${state.fields.length} 个显示 · 当前字段：${state.activeField || '未选择'}`;
  els.fieldList.innerHTML = state.fields.map((field) => `
    <div class="field-row ${field.name === state.activeField ? 'active' : ''}" data-field="${escapeHtml(field.name)}">
      <button class="field-pick" data-action="pick">${escapeHtml(field.name)}</button>
      <select data-action="type">
        ${['number', 'date', 'category', 'text'].map((type) => `<option value="${type}" ${field.type === type ? 'selected' : ''}>${typeLabel(type)}</option>`).join('')}
      </select>
      <label><input data-action="visible" type="checkbox" ${field.visible ? 'checked' : ''} /> 显示</label>
    </div>
  `).join('');
}

function frequency(values) {
  const counts = new Map();
  values.forEach((value) => {
    const key = normalize(value) || '空值';
    counts.set(key, (counts.get(key) || 0) + 1);
  });
  const rows = [...counts.entries()].map(([label, value]) => ({ label, value })).sort((a, b) => b.value - a.value);
  const max = Math.max(...rows.map((row) => row.value), 1);
  return rows.map((row) => ({ ...row, percent: Math.round((row.value / max) * 100) }));
}

function numberDistribution(fieldName) {
  const nums = state.filteredRows.map((row) => toNumber(row[fieldName])).filter((value) => value !== null);
  if (!nums.length) return [];
  const min = Math.min(...nums);
  const max = Math.max(...nums);
  const step = (max - min) / 5 || 1;
  const buckets = Array.from({ length: 5 }, (_, index) => {
    const start = min + index * step;
    const end = index === 4 ? max : min + (index + 1) * step;
    return { label: `${formatNumber(start)} - ${formatNumber(end)}`, value: 0 };
  });
  nums.forEach((value) => {
    const index = Math.min(4, Math.floor((value - min) / step));
    buckets[index].value += 1;
  });
  const maxValue = Math.max(...buckets.map((row) => row.value), 1);
  return buckets.map((row) => ({ ...row, percent: Math.round((row.value / maxValue) * 100) }));
}

function renderChart() {
  const rows = state.crossRows.slice(0, 12).map((row) => ({
    label: row.label,
    value: row.value,
    percent: Math.round(row.percent * 100)
  }));
  els.chartTitle.textContent = '交叉分析结果 TOP12';
  if (!rows.length) {
    els.chartArea.className = 'chart-area multi-chart-area';
    els.chartArea.innerHTML = '<p class="muted">请先选择交叉分析维度生成图表。</p>';
    return;
  }
  const selectedTypes = state.chartTypes.length ? state.chartTypes : ['bar'];
  els.chartArea.className = 'chart-area multi-chart-area';
  els.chartArea.innerHTML = selectedTypes.map((type) => renderChartCard(type, rows)).join('');
}

function renderChartCard(type, rows) {
  const titles = { bar: '柱状图', line: '折线图', pie: '饼图', table: '数据条' };
  return `<section class="chart-card ${type}-chart-card"><h4>${titles[type] || '图表'}</h4>${renderChartBody(type, rows)}</section>`;
}

function renderChartBody(type, rows) {
  if (type === 'line') {
    const points = rows.map((row, index) => `${index * (100 / Math.max(1, rows.length - 1))},${100 - row.percent}`).join(' ');
    return `
      <div class="line-chart">
        <svg viewBox="0 0 100 110" preserveAspectRatio="none">
          <polyline points="${points}" fill="none" stroke="#0f766e" stroke-width="3" vector-effect="non-scaling-stroke"></polyline>
        </svg>
        <div class="chart-labels">${rows.map((row) => `<span title="${escapeHtml(row.label)}">${escapeHtml(row.label)} · ${formatMetricValue(row.value, els.aggSelect.value)}</span>`).join('')}</div>
      </div>
    `;
  }
  if (type === 'pie') {
    const total = rows.reduce((sum, row) => sum + row.value, 0) || 1;
    let offset = 0;
    const slices = rows.map((row) => {
      const size = row.value / total * 100;
      const slice = `${rowColors(row.label)} ${offset}% ${offset + size}%`;
      offset += size;
      return slice;
    }).join(', ');
    return `
      <div class="pie-chart">
        <div class="pie-graphic" style="background: conic-gradient(${slices});"></div>
        <div class="pie-legend">${rows.map((row) => `<span><i style="background:${rowColors(row.label)}"></i>${escapeHtml(row.label)} ${percent(row.value / total)}</span>`).join('')}</div>
      </div>
    `;
  }
  return rows.map((row) => `
    <div class="bar-row">
      <span title="${escapeHtml(row.label)}">${escapeHtml(row.label)}</span>
      <div><i style="width:${row.percent}%"></i></div>
      <strong>${formatMetricValue(row.value, els.aggSelect.value)}</strong>
    </div>
  `).join('');
}

function rowColors(label) {
  const palette = ['#0f766e', '#2563eb', '#b45309', '#7c3aed', '#15803d', '#be123c', '#0891b2', '#4f46e5'];
  let hash = 0;
  for (const char of String(label)) hash = (hash + char.charCodeAt(0)) % palette.length;
  return palette[hash];
}

function renderCross() {
  const dims = state.crossDimensions.filter((name) => visibleFields().some((field) => field.name === name));
  const metric = els.metricSelect.value || numberFields()[0]?.name;
  const agg = els.aggSelect.value;
  if (!dims.length) {
    state.crossRows = [];
    els.crossTableHead.innerHTML = '<tr><th>提示</th></tr>';
    els.crossTableBody.innerHTML = '<tr><td colspan="4">暂无可用维度字段</td></tr>';
    return;
  }
  const buckets = new Map();
  state.filteredRows.forEach((row) => {
    const values = dims.map((dim) => normalize(row[dim]) || '空值');
    const key = JSON.stringify(values);
    if (!buckets.has(key)) buckets.set(key, { values, count: 0, sum: 0 });
    const bucket = buckets.get(key);
    bucket.count += 1;
    const value = metric ? toNumber(row[metric]) : null;
    if (value !== null) bucket.sum += value;
  });
  const rows = [...buckets.values()].map((data) => ({
    values: data.values,
    label: data.values.join(' / '),
    value: agg === 'sum' ? data.sum : agg === 'avg' ? data.sum / Math.max(1, data.count) : data.count
  }));
  const total = rows.reduce((sum, row) => sum + row.value, 0) || 1;
  const sortKey = state.crossSort.key;
  const direction = state.crossSort.direction === 'asc' ? 1 : -1;
  rows.sort((a, b) => {
    const aValue = sortKey === '__value' ? a.value : a.values[Number(sortKey)] || '';
    const bValue = sortKey === '__value' ? b.value : b.values[Number(sortKey)] || '';
    if (typeof aValue === 'number' && typeof bValue === 'number') return (aValue - bValue) * direction;
    return String(aValue).localeCompare(String(bValue), 'zh-CN') * direction;
  });
  const displayRows = rows.slice(0, 30);
  state.crossRows = displayRows.map((row) => ({ ...row, percent: row.value / total }));
  els.crossTableHead.innerHTML = `
    <tr>
      ${dims.map((dim, index) => `<th><button class="sort-button" data-sort-key="${index}">${escapeHtml(dim)}${sortMark(String(index))}</button></th>`).join('')}
      <th><button class="sort-button" data-sort-key="__value">${agg === 'count' ? '计数' : metric}${sortMark('__value')}</button></th>
      <th>占比</th>
    </tr>
  `;
  els.crossTableBody.innerHTML = state.crossRows.map((row) => `
    <tr>
      ${row.values.map((value) => `<td>${escapeHtml(value)}</td>`).join('')}
      <td>${formatMetricValue(row.value, agg)}</td>
      <td>${percent(row.percent)}</td>
    </tr>
  `).join('');
}

function sortMark(key) {
  if (state.crossSort.key !== key) return '';
  return state.crossSort.direction === 'asc' ? ' ↑' : ' ↓';
}

function renderTable() {
  const fields = visiblePreviewFields();
  const duplicates = duplicateIds();
  const outliers = outlierIds();
  const rows = state.filteredRows;
  els.tableTitle.textContent = `筛选后 ${formatNumber(state.filteredRows.length)} 行 · 显示 ${fields.length} 列`;
  els.pageInfo.textContent = `共 ${formatNumber(state.filteredRows.length)} 行`;
  els.prevPageButton.disabled = true;
  els.nextPageButton.disabled = true;
  els.dataTable.innerHTML = `
    <thead><tr><th>#</th>${fields.map((field) => `<th>${escapeHtml(field.name)}</th>`).join('')}</tr></thead>
    <tbody>
      ${rows.map((row) => `
        <tr class="${duplicates.has(row.__id) ? 'duplicate' : ''} ${outliers.has(row.__id) ? 'outlier' : ''}">
          <td>${row.__index}</td>
          ${fields.map((field) => `<td class="${isBlank(row[field.name]) ? 'missing' : ''}">${escapeHtml(displayValue(row[field.name]))}</td>`).join('')}
        </tr>
      `).join('')}
    </tbody>
  `;
}

function displayValue(value) {
  if (value instanceof Date) return value.toISOString().slice(0, 10);
  return isBlank(value) ? '空值' : normalize(value);
}

function totalPages() {
  return Math.max(1, Math.ceil(state.filteredRows.length / PAGE_SIZE));
}

function cleanupData() {
  const seen = new Set();
  state.rows = state.rows
    .map((row) => {
      const next = { ...row };
      visibleFields().forEach((field) => {
        if (typeof next[field.name] === 'string') next[field.name] = next[field.name].trim();
      });
      return next;
    })
    .filter((row) => {
      const hasValue = visibleFields().some((field) => !isBlank(row[field.name]));
      const key = visibleFields().map((field) => normalize(row[field.name])).join('||');
      if (!hasValue || seen.has(key)) return false;
      seen.add(key);
      return true;
    })
    .map((row, index) => ({ ...row, __index: index + 1 }));
  clearFilters(false);
  renderAll();
  setMessage('清洗完成：已去除空行、首尾空格和重复行。');
}

function renderTagManagement() {
  const counts = businessTagCounts();
  els.tagTableBody.innerHTML = state.businessTags.length ? state.businessTags.map((tag) => `
    <tr>
      <td><strong>${escapeHtml(tag.name)}</strong></td>
      <td>${escapeHtml(tag.description || '')}</td>
      <td>${counts.get(tag.name) || 0}</td>
      <td class="row-actions">
        <button data-action="edit-tag" data-id="${escapeHtml(tag.id)}">编辑</button>
        <button class="danger-text" data-action="delete-tag" data-id="${escapeHtml(tag.id)}">删除</button>
      </td>
    </tr>
  `).join('') : '<tr><td colspan="4">暂无业务标识</td></tr>';
}

function renderMappingControls() {
  els.mappingTagSelect.innerHTML = state.businessTags.map((tag) => `<option value="${escapeHtml(tag.name)}">${escapeHtml(tag.name)}</option>`).join('');
  els.applyMappingButton.disabled = !state.businessTags.length || !state.selectedRowIds.size;
  els.clearMappingButton.disabled = !state.selectedRowIds.size;
  els.selectedMappingCount.textContent = `已选择 ${state.selectedRowIds.size} 行`;
  els.tagToRowsPanel.hidden = state.mappingMode !== 'tagToRows';
  els.rowToTagPanel.hidden = state.mappingMode !== 'rowToTag';
}

function renderMappingTable() {
  const fields = visiblePreviewFields();
  const rows = state.filteredRows;
  els.selectAllMappingInput.checked = rows.length > 0 && rows.every((row) => state.selectedRowIds.has(row.__id));
  els.mappingTable.innerHTML = `
    <thead>
      <tr>
        <th>选择</th>
        <th>#</th>
        <th>业务标识</th>
        ${fields.filter((field) => field.name !== '业务标识').map((field) => `<th>${escapeHtml(field.name)}</th>`).join('')}
      </tr>
    </thead>
    <tbody>
      ${rows.map((row) => `
        <tr>
          <td><input class="mapping-row-check" type="checkbox" data-row-id="${row.__id}" ${state.selectedRowIds.has(row.__id) ? 'checked' : ''} /></td>
          <td>${row.__index}</td>
          <td>${escapeHtml(displayValue(row['业务标识']))}</td>
          ${fields.filter((field) => field.name !== '业务标识').map((field) => `<td class="${isBlank(row[field.name]) ? 'missing' : ''}">${escapeHtml(displayValue(row[field.name]))}</td>`).join('')}
        </tr>
      `).join('')}
    </tbody>
  `;
}

function renderRowMappingTable() {
  const fields = visiblePreviewFields();
  const rows = state.filteredRows;
  const tagOptions = (currentTag) => [
    '<option value="">未映射</option>',
    ...state.businessTags.map((tag) => `<option value="${escapeHtml(tag.name)}" ${tag.name === currentTag ? 'selected' : ''}>${escapeHtml(tag.name)}</option>`)
  ].join('');
  els.rowMappingTable.innerHTML = `
    <thead>
      <tr>
        <th>#</th>
        <th>业务标识</th>
        ${fields.filter((field) => field.name !== '业务标识').map((field) => `<th>${escapeHtml(field.name)}</th>`).join('')}
      </tr>
    </thead>
    <tbody>
      ${rows.map((row) => `
        <tr>
          <td>${row.__index}</td>
          <td>
            <select class="row-tag-select" data-row-id="${row.__id}">
              ${tagOptions(normalize(row['业务标识']))}
            </select>
          </td>
          ${fields.filter((field) => field.name !== '业务标识').map((field) => `<td class="${isBlank(row[field.name]) ? 'missing' : ''}">${escapeHtml(displayValue(row[field.name]))}</td>`).join('')}
        </tr>
      `).join('')}
    </tbody>
  `;
}

function saveBusinessTag() {
  const name = els.tagNameInput.value.trim();
  const description = els.tagDescInput.value.trim();
  if (!name) {
    setMessage('请输入业务标识名称。', 'error');
    return;
  }
  const duplicate = state.businessTags.some((tag) => tag.name === name && tag.id !== state.editingTagId);
  if (duplicate) {
    setMessage('业务标识名称已存在。', 'error');
    return;
  }
  if (state.editingTagId) {
    const tag = state.businessTags.find((item) => item.id === state.editingTagId);
    const oldName = tag.name;
    tag.name = name;
    tag.description = description;
    state.rows.forEach((row) => {
      if (row['业务标识'] === oldName) row['业务标识'] = name;
    });
    setMessage(`已更新业务标识“${name}”。`);
  } else {
    state.businessTags.push({ id: `tag-${Date.now()}`, name, description });
    setMessage(`已新增业务标识“${name}”。`);
  }
  cancelTagEdit();
  updateFieldEmptyRates();
  renderAll();
  saveFileSettings();
}

function cancelTagEdit() {
  state.editingTagId = '';
  els.tagNameInput.value = '';
  els.tagDescInput.value = '';
  els.saveTagButton.textContent = '新增标识';
}

function editBusinessTag(tagId) {
  const tag = state.businessTags.find((item) => item.id === tagId);
  if (!tag) return;
  state.editingTagId = tag.id;
  els.tagNameInput.value = tag.name;
  els.tagDescInput.value = tag.description || '';
  els.saveTagButton.textContent = '保存修改';
}

function deleteBusinessTag(tagId) {
  const tag = state.businessTags.find((item) => item.id === tagId);
  if (!tag) return;
  if (!confirm(`确认删除业务标识“${tag.name}”？已映射到该标识的行会被清空。`)) return;
  state.businessTags = state.businessTags.filter((item) => item.id !== tagId);
  state.rows.forEach((row) => {
    if (row['业务标识'] === tag.name) row['业务标识'] = '';
  });
  if (state.editingTagId === tagId) cancelTagEdit();
  updateFieldEmptyRates();
  renderAll();
  saveFileSettings();
}

function applySelectedMapping() {
  const tag = els.mappingTagSelect.value;
  if (!tag || !state.selectedRowIds.size) return;
  state.rows.forEach((row) => {
    if (state.selectedRowIds.has(row.__id)) row['业务标识'] = tag;
  });
  updateFieldEmptyRates();
  state.activeField = '业务标识';
  if (!state.crossDimensions.includes('业务标识')) state.crossDimensions.unshift('业务标识');
  renderAll();
  saveFileSettings();
  setMessage(`已将 ${state.selectedRowIds.size} 行映射到业务标识“${tag}”。`);
}

function clearSelectedMapping() {
  if (!state.selectedRowIds.size) return;
  state.rows.forEach((row) => {
    if (state.selectedRowIds.has(row.__id)) row['业务标识'] = '';
  });
  updateFieldEmptyRates();
  renderAll();
  saveFileSettings();
  setMessage(`已清空 ${state.selectedRowIds.size} 行的业务标识。`);
}

function applyRowTagMapping(rowId, tagName) {
  const row = state.rows.find((item) => item.__id === rowId);
  if (!row) return;
  row['业务标识'] = tagName;
  updateFieldEmptyRates();
  state.activeField = '业务标识';
  if (tagName && !state.crossDimensions.includes('业务标识')) state.crossDimensions.unshift('业务标识');
  renderAll();
  saveFileSettings();
  setMessage(tagName ? `已将第 ${row.__index} 行映射到“${tagName}”。` : `已清空第 ${row.__index} 行的业务标识。`);
}

function exportRows(filename, rows, reportMode = false) {
  const data = reportMode ? rows : rows.map((row) => {
    const output = {};
    visibleFields().forEach((field) => {
      output[field.name] = row[field.name];
    });
    return output;
  });
  const worksheet = XLSX.utils.json_to_sheet(data);
  const workbook = XLSX.utils.book_new();
  XLSX.utils.book_append_sheet(workbook, worksheet, reportMode ? '统计报表' : '筛选数据');
  XLSX.writeFile(workbook, filename);
}

function exportReport() {
  const cells = Math.max(1, state.rows.length * Math.max(1, visibleFields().length));
  const missing = state.rows.reduce((sum, row) => sum + visibleFields().filter((field) => isBlank(row[field.name])).length, 0);
  const report = [
    { 模块: '数据总览', 指标: '文件名', 数值: state.workbookName },
    { 模块: '数据总览', 指标: '工作表', 数值: state.activeSheet },
    { 模块: '数据总览', 指标: '总行数', 数值: state.rows.length },
    { 模块: '数据总览', 指标: '筛选后行数', 数值: state.filteredRows.length },
    { 模块: '数据总览', 指标: '字段数', 数值: visibleFields().length },
    { 模块: '数据质量', 指标: '空值率', 数值: percent(missing / cells) },
    { 模块: '数据质量', 指标: '重复行', 数值: duplicateIds().size },
    { 模块: '数据质量', 指标: '异常行', 数值: outlierIds().size },
    ...state.fields.map((field) => ({
      模块: '字段设置',
      指标: field.name,
      数值: typeLabel(field.type),
      说明: `空值率 ${percent(field.emptyRate)}`
    }))
  ];
  exportRows(`${trimExtension(state.workbookName)}-统计报表.xlsx`, report, true);
}

function exportChartPng() {
  const rows = [...els.chartArea.querySelectorAll('.bar-row')].map((row) => ({
    label: row.children[0].textContent,
    value: row.children[2].textContent,
    width: row.children[1].firstElementChild.style.width || '0%'
  }));
  if (!rows.length) return;
  const height = 80 + rows.length * 44;
  const svg = `<svg xmlns="http://www.w3.org/2000/svg" width="920" height="${height}">
    <style>text{font-family:Arial,'Microsoft YaHei',sans-serif;font-size:14px;fill:#1f2937}.bar{fill:#0f766e}.track{fill:#e5e7eb}</style>
    <rect width="100%" height="100%" fill="#fff"/>
    <text x="24" y="34" font-size="20" font-weight="700">${escapeXml(els.chartTitle.textContent)}</text>
    ${rows.map((row, index) => {
      const y = 64 + index * 42;
      const width = parseFloat(row.width) * 5.6;
      return `<text x="24" y="${y + 16}">${escapeXml(row.label)}</text><rect class="track" x="220" y="${y}" width="560" height="18" rx="4"/><rect class="bar" x="220" y="${y}" width="${Math.max(4, width)}" height="18" rx="4"/><text x="800" y="${y + 16}">${escapeXml(row.value)}</text>`;
    }).join('')}
  </svg>`;
  const image = new Image();
  const url = URL.createObjectURL(new Blob([svg], { type: 'image/svg+xml;charset=utf-8' }));
  image.onload = () => {
    const canvas = document.createElement('canvas');
    canvas.width = 920;
    canvas.height = height;
    canvas.getContext('2d').drawImage(image, 0, 0);
    URL.revokeObjectURL(url);
    const link = document.createElement('a');
    link.download = '??????.png';
    link.href = canvas.toDataURL('image/png');
    link.click();
  };
  image.src = url;
}

function exportSettingsFile() {
  if (!state.rows.length) return;
  const content = JSON.stringify(collectFileSettings(), null, 2);
  downloadFile(`${trimExtension(state.workbookName)}-分析设置.json`, content, 'application/json;charset=utf-8');
  setMessage('已导出当前文件的分析设置。');
}

function importSettingsFile(event) {
  const file = event.target.files?.[0];
  event.target.value = '';
  if (!file) return;
  const reader = new FileReader();
  reader.onload = () => {
    try {
      const settings = JSON.parse(reader.result);
      applyFileSettings(settings, { persist: true });
      renderAll();
      setMessage('设置文件已导入并应用。');
    } catch {
      setMessage('设置文件导入失败，请确认 JSON 格式正确。', 'error');
    }
  };
  reader.readAsText(file, 'utf-8');
}

function downloadFile(name, content, type) {
  const blob = new Blob([content], { type });
  const url = URL.createObjectURL(blob);
  const link = document.createElement('a');
  link.href = url;
  link.download = name;
  link.click();
  URL.revokeObjectURL(url);
}

function buildReportMarkdown() {
  const title = els.reportTitleInput.value.trim() || 'Excel 数据分析报表';
  const summary = els.reportSummaryInput.value.trim();
  const lines = [`# ${title}`, '', summary, '', `生成时间：${new Date().toLocaleString('zh-CN', { hour12: false })}`, ''];
  if (els.reportIncludeSummary.checked) {
    lines.push('## 数据概览', '');
    lines.push(`- 文件：${state.workbookName || '-'}`);
    lines.push(`- 工作表：${state.activeSheet || '-'}`);
    lines.push(`- 原始行数：${formatNumber(state.rows.length)}`);
    lines.push(`- 当前筛选行数：${formatNumber(state.filteredRows.length)}`);
    lines.push(`- 字段数：${formatNumber(visibleFields().length)}`);
    lines.push('');
  }
  if (els.reportIncludeCrossTable.checked) {
    lines.push('## 交叉分析表格', '');
    const dims = state.crossDimensions.filter((name) => visibleFields().some((field) => field.name === name));
    const metricName = els.aggSelect.value === 'count' ? '计数' : els.metricSelect.value;
    lines.push(`| ${[...dims, metricName, '占比'].join(' | ')} |`);
    lines.push(`| ${Array.from({ length: dims.length + 2 }, () => '---').join(' | ')} |`);
    state.crossRows.forEach((row) => {
      lines.push(`| ${[...row.values, formatMetricValue(row.value, els.aggSelect.value), percent(row.percent)].join(' | ')} |`);
    });
    lines.push('');
  }
  if (els.reportIncludeChart.checked) {
    lines.push('## 可视化图表', '');
    lines.push('图表请在系统预览或 PDF 导出中查看。');
    lines.push('');
  }
  return lines.join('\n');
}

function renderReportPreview() {
  if (!els.reportPreview) return;
  const markdown = buildReportMarkdown();
  els.reportPreview.innerHTML = markdownToHtml(markdown);
  if (els.reportIncludeChart.checked && state.crossRows.length) {
    const chartBlock = document.createElement('section');
    chartBlock.className = 'report-chart-block';
    chartBlock.innerHTML = `<h2>可视化图表</h2>${els.chartArea.innerHTML}`;
    els.reportPreview.appendChild(chartBlock);
  }
}

function markdownToHtml(markdown) {
  return markdown
    .split('\n')
    .map((line) => {
      if (line.startsWith('# ')) return `<h1>${escapeHtml(line.slice(2))}</h1>`;
      if (line.startsWith('## ')) return `<h2>${escapeHtml(line.slice(3))}</h2>`;
      if (line.startsWith('- ')) return `<p>• ${escapeHtml(line.slice(2))}</p>`;
      if (/^\\d+\\. /.test(line)) return `<p>${escapeHtml(line)}</p>`;
      if (line.startsWith('|')) return `<pre>${escapeHtml(line)}</pre>`;
      return line ? `<p>${escapeHtml(line)}</p>` : '<br />';
    })
    .join('');
}

function exportReportMarkdown() {
  downloadFile(`${trimExtension(state.workbookName)}-分析报表.md`, buildReportMarkdown(), 'text/markdown;charset=utf-8');
}

function exportReportPdf() {
  renderReportPreview();
  const printWindow = window.open('', '_blank');
  if (!printWindow) {
    setMessage('浏览器阻止了 PDF 预览窗口，请允许弹窗后重试。', 'error');
    return;
  }
  printWindow.document.write(`<!doctype html><html><head><meta charset="utf-8"><title>分析报表</title><style>body{font-family:Arial,"Microsoft YaHei",sans-serif;padding:32px;line-height:1.6;color:#172033}pre{white-space:pre-wrap;background:#f8fafc;padding:8px;border:1px solid #d9e1ec}</style></head><body>${els.reportPreview.innerHTML}</body></html>`);
  printWindow.document.close();
  printWindow.focus();
  printWindow.print();
}

function moveDimension(fieldName, targetFieldName) {
  const from = state.crossDimensions.indexOf(fieldName);
  if (from === -1) {
    state.crossDimensions.push(fieldName);
  } else {
    state.crossDimensions.splice(from, 1);
  }
  const to = targetFieldName ? state.crossDimensions.indexOf(targetFieldName) : state.crossDimensions.length;
  state.crossDimensions.splice(to >= 0 ? to : state.crossDimensions.length, 0, fieldName);
  renderAll();
  saveFileSettings();
}

function addDimension(fieldName) {
  if (!fieldName || state.crossDimensions.includes(fieldName)) return;
  state.crossDimensions.push(fieldName);
  renderAll();
  saveFileSettings();
}

function removeDimension(fieldName) {
  state.crossDimensions = state.crossDimensions.filter((name) => name !== fieldName);
  renderAll();
  saveFileSettings();
}

function saveHistory() {
  const item = {
    id: `${state.workbookName}-${state.activeSheet}`,
    name: state.workbookName,
    sheet: state.activeSheet,
    rows: state.rows.length,
    fields: state.fields.length,
    time: new Date().toLocaleString('zh-CN', { hour12: false })
  };
  state.history = [item, ...state.history.filter((entry) => entry.id !== item.id)].slice(0, 10);
  localStorage.setItem(HISTORY_KEY, JSON.stringify(state.history));
}

function renderHistory() {
  els.historyList.innerHTML = state.history.length ? state.history.map((item) => `
    <button class="history-item" data-id="${escapeHtml(item.id)}">
      <strong>${escapeHtml(item.name)}</strong>
      <span>${escapeHtml(item.sheet)} · ${item.rows} 行 · ${escapeHtml(item.time)}</span>
    </button>
  `).join('') : '<p class="muted">暂无历史记录</p>';
}

function clearFilters(shouldRender = true) {
  els.searchInput.value = '';
  els.filterFieldSelect.value = '';
  els.filterValueInput.value = '';
  els.onlyMissingInput.checked = false;
  els.onlyDuplicateInput.checked = false;
  els.onlyOutlierInput.checked = false;
  state.page = 1;
  if (shouldRender) renderAll();
}

function trimExtension(name) {
  return (name || 'Excel分析结果').replace(/\.(xlsx|xls)$/i, '');
}

function escapeHtml(value) {
  return String(value ?? '').replace(/[&<>"']/g, (char) => ({
    '&': '&amp;',
    '<': '&lt;',
    '>': '&gt;',
    '"': '&quot;',
    "'": '&#039;'
  }[char]));
}

function escapeXml(value) {
  return escapeHtml(value).replaceAll('&#039;', '&apos;');
}

els.fileInput.addEventListener('change', (event) => handleFile(event.target.files[0]));
els.dropZone.addEventListener('dragover', (event) => {
  event.preventDefault();
  els.dropZone.classList.add('dragging');
});
els.dropZone.addEventListener('dragleave', () => els.dropZone.classList.remove('dragging'));
els.dropZone.addEventListener('drop', (event) => {
  event.preventDefault();
  els.dropZone.classList.remove('dragging');
  handleFile(event.dataTransfer.files[0]);
});
els.sheetSelect.addEventListener('change', () => {
  state.activeSheet = els.sheetSelect.value;
  loadSheet();
});
els.headerRowInput.addEventListener('change', loadSheet);
[
  els.searchInput,
  els.filterFieldSelect,
  els.filterValueInput,
  els.previewFieldSearchInput,
  els.onlyMissingInput,
  els.onlyDuplicateInput,
  els.onlyOutlierInput
].forEach((input) => input.addEventListener('input', () => {
  state.previewFieldKeyword = els.previewFieldSearchInput.value;
  state.page = 1;
  renderAll();
}));
els.clearFiltersButton.addEventListener('click', () => clearFilters());
els.clearHistoryButton.addEventListener('click', () => {
  state.history = [];
  localStorage.removeItem(HISTORY_KEY);
  renderHistory();
});
document.querySelectorAll('.nav-button').forEach((button) => {
  button.addEventListener('click', () => {
    state.activeView = button.dataset.view;
    document.querySelectorAll('.nav-button').forEach((item) => item.classList.toggle('active', item === button));
    renderAll();
  });
});
document.querySelectorAll('.subnav-button').forEach((button) => {
  button.addEventListener('click', () => {
    state.mappingMode = button.dataset.mappingMode;
    document.querySelectorAll('.subnav-button').forEach((item) => item.classList.toggle('active', item === button));
    renderMappingControls();
    renderMappingTable();
    renderRowMappingTable();
  });
});
els.fieldList.addEventListener('click', (event) => {
  const row = event.target.closest('.field-row');
  if (!row) return;
  const fieldName = row.dataset.field;
  if (event.target.dataset.action === 'pick') {
    state.activeField = fieldName;
    renderAll();
  }
});
els.fieldList.addEventListener('change', (event) => {
  const row = event.target.closest('.field-row');
  if (!row) return;
  const field = state.fields.find((item) => item.name === row.dataset.field);
  if (!field) return;
  if (event.target.dataset.action === 'type') field.type = event.target.value;
  if (event.target.dataset.action === 'visible') field.visible = event.target.checked;
  renderAll();
  saveFileSettings();
});
[els.metricSelect, els.aggSelect].forEach((select) => {
  select.addEventListener('change', () => {
    renderCross();
    renderChart();
    renderReportPreview();
  });
});
els.chartTypeControls.addEventListener('change', () => {
  state.chartTypes = [...document.querySelectorAll('#chartTypeControls input:checked')].map((input) => input.value);
  renderChart();
  renderReportPreview();
});
els.toggleFieldManagerButton.addEventListener('click', () => {
  state.isFieldManagerCollapsed = !state.isFieldManagerCollapsed;
  renderFields();
});
els.fieldManagerSummary.addEventListener('click', () => {
  state.isFieldManagerCollapsed = false;
  renderFields();
});
els.toggleDimensionBuilderButton.addEventListener('click', () => {
  state.isDimensionBuilderCollapsed = !state.isDimensionBuilderCollapsed;
  renderDimensionPicker();
});
els.dimensionBuilderSummary.addEventListener('click', () => {
  state.isDimensionBuilderCollapsed = false;
  renderDimensionPicker();
});
els.crossTableHead.addEventListener('click', (event) => {
  const button = event.target.closest('.sort-button');
  if (!button) return;
  const key = button.dataset.sortKey;
  if (state.crossSort.key === key) {
    state.crossSort.direction = state.crossSort.direction === 'asc' ? 'desc' : 'asc';
  } else {
    state.crossSort = { key, direction: key === '__value' ? 'desc' : 'asc' };
  }
  renderCross();
  renderChart();
  renderReportPreview();
});
els.prevPageButton.addEventListener('click', () => {
  state.page = Math.max(1, state.page - 1);
  renderTable();
  renderMappingControls();
  renderMappingTable();
  renderRowMappingTable();
});
els.nextPageButton.addEventListener('click', () => {
  state.page = Math.min(totalPages(), state.page + 1);
  renderTable();
  renderMappingControls();
  renderMappingTable();
  renderRowMappingTable();
});
els.cleanupButton.addEventListener('click', cleanupData);
els.exportDataButton.addEventListener('click', () => exportRows(`${trimExtension(state.workbookName)}-筛选数据.xlsx`, state.filteredRows));
els.exportReportButton.addEventListener('click', exportReport);
els.exportChartButton.addEventListener('click', exportChartPng);
els.exportSettingsButton.addEventListener('click', exportSettingsFile);
els.importSettingsInput.addEventListener('change', importSettingsFile);
els.previewReportButton.addEventListener('click', renderReportPreview);
els.exportMdButton.addEventListener('click', exportReportMarkdown);
els.exportPdfButton.addEventListener('click', exportReportPdf);
[els.reportTitleInput, els.reportSummaryInput, els.reportIncludeSummary, els.reportIncludeCrossTable, els.reportIncludeChart].forEach((input) => {
  input.addEventListener('input', renderReportPreview);
  input.addEventListener('change', renderReportPreview);
});
els.historyList.addEventListener('click', (event) => {
  const item = event.target.closest('.history-item');
  if (item) setMessage('历史记录保存的是摘要。请重新上传原 Excel 文件继续分析。');
});
els.saveTagButton.addEventListener('click', saveBusinessTag);
els.cancelTagEditButton.addEventListener('click', cancelTagEdit);
els.tagTableBody.addEventListener('click', (event) => {
  const action = event.target.dataset.action;
  const tagId = event.target.dataset.id;
  if (action === 'edit-tag') editBusinessTag(tagId);
  if (action === 'delete-tag') deleteBusinessTag(tagId);
});
els.mappingTable.addEventListener('change', (event) => {
  if (event.target.classList.contains('mapping-row-check')) {
    if (event.target.checked) state.selectedRowIds.add(event.target.dataset.rowId);
    else state.selectedRowIds.delete(event.target.dataset.rowId);
    renderMappingControls();
    renderMappingTable();
    return;
  }
});
els.rowMappingTable.addEventListener('change', (event) => {
  if (!event.target.classList.contains('row-tag-select')) return;
  applyRowTagMapping(event.target.dataset.rowId, event.target.value);
});
els.selectAllMappingInput.addEventListener('change', () => {
  const rows = state.filteredRows;
  rows.forEach((row) => {
    if (els.selectAllMappingInput.checked) state.selectedRowIds.add(row.__id);
    else state.selectedRowIds.delete(row.__id);
  });
  renderMappingControls();
  renderMappingTable();
  renderRowMappingTable();
});
els.applyMappingButton.addEventListener('click', applySelectedMapping);
els.clearMappingButton.addEventListener('click', clearSelectedMapping);
els.dimensionPool.addEventListener('click', (event) => {
  const chip = event.target.closest('.dimension-chip');
  if (chip) addDimension(chip.dataset.field);
});
els.selectedDimensionList.addEventListener('click', (event) => {
  if (event.target.dataset.action === 'remove-dimension') removeDimension(event.target.dataset.field);
});
[els.dimensionPool, els.selectedDimensionList].forEach((container) => {
  container.addEventListener('dragstart', (event) => {
    const item = event.target.closest('[data-field]');
    if (!item) return;
    event.dataTransfer.setData('text/plain', item.dataset.field);
    event.dataTransfer.effectAllowed = 'move';
  });
  container.addEventListener('dragover', (event) => {
    event.preventDefault();
  });
});
els.selectedDimensionList.addEventListener('drop', (event) => {
  event.preventDefault();
  const fieldName = event.dataTransfer.getData('text/plain');
  const target = event.target.closest('.dimension-item');
  moveDimension(fieldName, target?.dataset.field);
});

renderHistory();
