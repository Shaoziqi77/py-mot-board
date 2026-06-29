const STORAGE_KEY_DAILY = 'py-mot-board-daily';
const STORAGE_KEY_RECYCLE = 'py-mot-board-recycle';

const dailyFields = [
  '学部', '学部负责人', '班级ID', '课导ID', '课导花名', '组长',
  '课程解锁日', '完课人数', '触达人数', '完课触达率', '当天完课触达率',
  '二次私信触达率', '当天群消息是否推送', '二次群消息是否推送',
  '上传人数', '完课参与率', '获奖人数'
];

const rateFields = ['完课触达率', '当天完课触达率', '二次私信触达率', '完课参与率'];

const recycleCalcFields = [
  '完课率', '触达率（触达/基数）', 'CTR（活动UV/触达）',
  '访问用户参与占比', '参与率P（参与/基数）', '点赞页新用户占比',
  '分享人均辐射率（点赞新用户UV/参与）', '购课人均辐射率（购课UV/参与）'
];

const recycleFields = [
  '期次', '落地时间', '当周转介绍', '在班人数', '用户基数（作品完课）', '完课率',
  '触达数（关键词触达）', '触达率（触达/基数）', '活动页UV', 'CTR（活动UV/触达）',
  '参与人数', '访问用户参与占比', '参与率P（参与/基数）', '点赞页总UV',
  '点赞页新用户UV（无年课订单UV）', '点赞页新用户占比', '分享人均辐射率（点赞新用户UV/参与）',
  '购课落地页UV', '购课人均辐射率（购课UV/参与）', 'CVR', 'leads', 'R', 'K',
  'L1-CAC', '完成集星数', '集星成本/个', '集星成本', '集星完成率/参与活动',
  '集星完成率/用户基数', '核桃币人数', '核桃币领取率', '核桃币成本', '总成本',
  '正价课单数', '续报率', '客单价', 'GMV', 'CAC', 'ROI', '全局ROI'
];

let dailyRawData = null;
let dailyProcessedData = null;
let recycleRawData = null;
let recycleResult = null;

function init() {
  initTabSwitch();
  initDailyUpload();
  initDailyActions();
  initRecycleUpload();
  initRecycleActions();
  initModal();
  loadCachedData();
}

function initTabSwitch() {
  document.querySelectorAll('.sheet-tab').forEach(tab => {
    tab.addEventListener('click', () => {
      document.querySelectorAll('.sheet-tab').forEach(t => t.classList.remove('active'));
      document.querySelectorAll('.tab-content').forEach(t => t.classList.remove('active'));
      tab.classList.add('active');
      const targetTab = document.getElementById(tab.dataset.tab + '-tab');
      if (targetTab) targetTab.classList.add('active');
    });
  });
  document.getElementById('daily-tab').classList.add('active');
}

function initDailyUpload() {
  const card = document.getElementById('daily-upload');
  const input = document.getElementById('daily-file-input');
  const info = document.getElementById('daily-file-info');
  const name = document.getElementById('daily-file-name');

  card.addEventListener('click', () => input.click());
  input.addEventListener('change', (e) => handleDailyFile(e.target.files[0]));

  card.addEventListener('dragover', (e) => {
    e.preventDefault();
    card.classList.add('drag-over');
  });
  card.addEventListener('dragleave', () => card.classList.remove('drag-over'));
  card.addEventListener('drop', (e) => {
    e.preventDefault();
    card.classList.remove('drag-over');
    handleDailyFile(e.dataTransfer.files[0]);
  });

  document.getElementById('daily-reupload').addEventListener('click', () => {
    info.classList.add('hidden');
    input.value = '';
    dailyRawData = null;
    dailyProcessedData = null;
    document.getElementById('daily-preview-area').classList.add('hidden');
    localStorage.removeItem(STORAGE_KEY_DAILY);
    dailyHighlightedCells.clear();
    dailyHighlightedRows.clear();
    dailyCellColors.clear();
    dailyFilters = {};
  });
}

function handleDailyFile(file) {
  if (!file || !file.name.match(/\.(xlsx|xls)$/)) {
    showToast('请上传Excel文件');
    return;
  }

  const reader = new FileReader();
  reader.onload = (e) => {
    const data = new Uint8Array(e.target.result);
    const workbook = XLSX.read(data, { type: 'array' });
    const firstSheet = workbook.Sheets[workbook.SheetNames[0]];
    dailyRawData = XLSX.utils.sheet_to_json(firstSheet);

    const info = document.getElementById('daily-file-info');
    const name = document.getElementById('daily-file-name');
    const card = document.getElementById('daily-upload');

    name.textContent = file.name;
    info.classList.remove('hidden');
    card.classList.add('loaded');

    saveDailyToStorage();
  };
  reader.readAsArrayBuffer(file);
}

function initDailyActions() {
  document.getElementById('daily-process').addEventListener('click', processDailyData);
  document.getElementById('daily-download').addEventListener('click', downloadDailyExcel);
  document.getElementById('daily-highlight').addEventListener('click', highlightDailyCells);
  document.getElementById('daily-copy-image').addEventListener('click', copyDailyImage);
  document.getElementById('daily-title').addEventListener('input', () => {
    document.getElementById('daily-title-select').value = '';
  });
  document.getElementById('daily-title-select').addEventListener('change', (e) => {
    if (e.target.value) {
      document.getElementById('daily-title').value = e.target.value;
    }
  });
}

function processDailyData() {
  if (!dailyRawData) {
    showToast('请先上传文件');
    return;
  }

  dailyProcessedData = cleanDailyData(dailyRawData);
  const dates = dailyProcessedData.map(row => row['课程解锁日']);
  const uniqueDates = [...new Set(dates)].sort();

  const currentHour = new Date().getHours();
  const currentDay = new Date().getDay();
  let defaultTitle = '';

  const dayMap = { 5: '周五', 6: '周六', 0: '周日' };
  if (dayMap[currentDay]) {
    if (currentHour < 14) {
      defaultTitle = dayMap[currentDay] + '13：30数据';
    } else if (currentHour < 18) {
      defaultTitle = dayMap[currentDay] + '17：00数据';
    } else {
      defaultTitle = dayMap[currentDay] + '20：00数据';
    }
  }

  document.getElementById('daily-title').value = defaultTitle;
  document.getElementById('daily-preview-area').classList.remove('hidden');
  renderDailyTable(dailyProcessedData);
}

function cleanDailyData(data) {
  if (!data || data.length === 0) return [];

  const firstRow = data[0];
  const availableFields = Object.keys(firstRow);
  const filteredFields = dailyFields.filter(f => availableFields.includes(f));

  return data.map(row => {
    const newRow = {};
    filteredFields.forEach(field => {
      let value = row[field];
      if (rateFields.includes(field)) {
        if (typeof value === 'string') {
          value = value.replace('%', '');
        }
        const num = parseFloat(value);
        if (isNaN(num)) {
          value = '';
        } else {
          const percentValue = num * 100;
          value = percentValue.toFixed(2) + '%';
        }
      }
      newRow[field] = value;
    });
    if (newRow['课程解锁日']) {
      newRow['课程解锁日'] = convertDateToWeekday(newRow['课程解锁日']);
    }
    return newRow;
  });
}

function convertDateToWeekday(dateStr) {
  const weekdays = ['周日', '周一', '周二', '周三', '周四', '周五', '周六'];
  let date;
  if (dateStr.includes('/')) {
    const [year, month, day] = dateStr.split('/').map(Number);
    date = new Date(year, month - 1, day);
  } else if (typeof dateStr === 'number') {
    date = XLSX.SSF.parse_date_code(dateStr);
  } else {
    date = new Date(dateStr);
  }
  return weekdays[date.getDay()];
}

let dailyFilteredData = null;
let dailyHighlightedCells = new Set();
let dailyHighlightedRows = new Set();
let dailyCellColors = new Map();
let dailyFilters = {};

function renderDailyTable(data) {
  const table = document.getElementById('daily-table');
  if (!data || data.length === 0) {
    table.innerHTML = '<tr><td colspan="100">暂无数据</td></tr>';
    return;
  }

  dailyFilteredData = data;

  const headers = Object.keys(data[0]);
  const reachRateColIndex = headers.indexOf('完课触达率');
  const participationColIndex = headers.indexOf('完课参与率');

  const reachRates = data.map(row => parseRate(row['完课触达率'])).filter(v => !isNaN(v));
  const participationRates = data.map(row => parseRate(row['完课参与率'])).filter(v => !isNaN(v));

  let reachHeatConfig = null;
  let participationHeatConfig = null;

  if (reachRates.length > 0) {
    reachHeatConfig = getHeatConfig(reachRates);
  }
  if (participationRates.length > 0) {
    participationHeatConfig = getHeatConfig(participationRates);
  }

  let html = '<thead><tr>';
  html += '<th class="highlight-col-header"></th>';
  headers.forEach((h, index) => {
    html += `<th class="relative">${h}${buildColumnFilter(h, index)}</th>`;
  });
  html += '</tr></thead><tbody>';

  data.forEach((row, rowIndex) => {
    const isRowHighlighted = dailyHighlightedRows.has(rowIndex);
    html += `<tr data-row="${rowIndex}" ${isRowHighlighted ? 'class="highlight-row"' : ''}>`;
    html += `<td class="row-highlight-cell"><button class="row-highlight-btn" data-row="${rowIndex}" ${isRowHighlighted ? 'class="active"' : ''}>●</button></td>`;
    headers.forEach((header, colIndex) => {
      let cellColor = null;
      if (colIndex === reachRateColIndex && reachHeatConfig) {
        const value = parseRate(row[header]);
        cellColor = getHeatColor(value, reachHeatConfig, 'green');
      } else if (colIndex === participationColIndex && participationHeatConfig) {
        const value = parseRate(row[header]);
        cellColor = getHeatColor(value, participationHeatConfig, 'pink');
      }

      const isCellHighlighted = dailyHighlightedCells.has(`${rowIndex}-${colIndex}`);
      const isHighlighted = isCellHighlighted || isRowHighlighted;
      const displayColor = isHighlighted ? '#fcd34d' : cellColor;
      const colorStyle = displayColor ? `background-color: ${displayColor};` : '';
      const textColor = isHighlighted ? '#92400e' : (cellColor ? (colIndex === reachRateColIndex ? '#065f46' : '#9d174d') : '#374151');
      const textStyle = `color: ${textColor};`;

      dailyCellColors.set(`${rowIndex}-${colIndex}`, cellColor);

      html += `<td data-row="${rowIndex}" data-col="${colIndex}" style="${colorStyle} ${textStyle}">${row[header] ?? ''}</td>`;
    });
    html += '</tr>';
  });
  html += '</tbody>';
  table.innerHTML = html;

  initCellSelection(table);
  initFilterIcons();
}

function buildColumnFilter(field, colIndex) {
  const values = [...new Set(dailyProcessedData.map(row => {
    const v = row[field];
    return v === null || v === undefined ? '' : String(v);
  }))].filter(v => v !== '');

  const hasFilter = dailyFilters[field] && dailyFilters[field].length > 0 && dailyFilters[field].length !== values.length;
  return `
    <span class="filter-icon ${hasFilter ? 'active' : ''}" data-field="${field}" data-col="${colIndex}">▼</span>
  `;
}

let currentFilterField = null;

function applyDailyFilters() {
  if (!dailyProcessedData) return;

  let filtered = dailyProcessedData.map((row, index) => ({ ...row, __originalIndex: index }));

  Object.entries(dailyFilters).forEach(([field, values]) => {
    if (!values || values.length === 0) return;
    filtered = filtered.filter(row => values.includes(String(row[field])));
  });

  const headers = Object.keys(dailyProcessedData[0]);
  const reachRateColIndex = headers.indexOf('完课触达率');
  const participationColIndex = headers.indexOf('完课参与率');

  const reachRates = filtered.map(row => parseRate(row['完课触达率'])).filter(v => !isNaN(v));
  const participationRates = filtered.map(row => parseRate(row['完课参与率'])).filter(v => !isNaN(v));

  let reachHeatConfig = null;
  let participationHeatConfig = null;

  if (reachRates.length > 0) {
    reachHeatConfig = getHeatConfig(reachRates);
  }
  if (participationRates.length > 0) {
    participationHeatConfig = getHeatConfig(participationRates);
  }

  let html = '<thead><tr>';
  html += '<th class="highlight-col-header"></th>';
  headers.forEach((h, index) => {
    html += `<th class="relative">${h}${buildColumnFilter(h, index)}</th>`;
  });
  html += '</tr></thead><tbody>';

  filtered.forEach((row, rowIndex) => {
    const originalIndex = row.__originalIndex;
    const isRowHighlighted = dailyHighlightedRows.has(originalIndex);
    html += `<tr data-row="${originalIndex}" ${isRowHighlighted ? 'class="highlight-row"' : ''}>`;
    html += `<td class="row-highlight-cell"><button class="row-highlight-btn" data-row="${originalIndex}" ${isRowHighlighted ? 'class="active"' : ''}>●</button></td>`;
    headers.forEach((header, colIndex) => {
      let cellColor = null;
      if (colIndex === reachRateColIndex && reachHeatConfig) {
        const value = parseRate(row[header]);
        cellColor = getHeatColor(value, reachHeatConfig, 'green');
      } else if (colIndex === participationColIndex && participationHeatConfig) {
        const value = parseRate(row[header]);
        cellColor = getHeatColor(value, participationHeatConfig, 'pink');
      }

      const isCellHighlighted = dailyHighlightedCells.has(`${originalIndex}-${colIndex}`);
      const isHighlighted = isCellHighlighted || isRowHighlighted;
      const displayColor = isHighlighted ? '#fcd34d' : cellColor;
      const colorStyle = displayColor ? `background-color: ${displayColor};` : '';
      const textColor = isHighlighted ? '#92400e' : (cellColor ? (colIndex === reachRateColIndex ? '#065f46' : '#9d174d') : '#374151');
      const textStyle = `color: ${textColor};`;

      dailyCellColors.set(`${originalIndex}-${colIndex}`, cellColor);

      html += `<td data-row="${originalIndex}" data-col="${colIndex}" style="${colorStyle} ${textStyle}">${row[header] ?? ''}</td>`;
    });
    html += '</tr>';
  });
  html += '</tbody>';

  const table = document.getElementById('daily-table');
  table.innerHTML = html;

  initCellSelection(table);
  initFilterIcons();
}

function handleFilterIconClick(e) {
  e.stopPropagation();
  const field = this.dataset.field;
  openFilterDropdown(field, this.getBoundingClientRect());
}

function initFilterIcons() {
  document.querySelectorAll('.filter-icon').forEach(icon => {
    icon.removeEventListener('click', handleFilterIconClick);
    icon.addEventListener('click', handleFilterIconClick);
  });
}

function openFilterDropdown(field, rect) {
  currentFilterField = field;
  const dropdown = document.getElementById('filter-dropdown');
  const values = [...new Set(dailyProcessedData.map(row => {
    const v = row[field];
    return v === null || v === undefined ? '' : String(v);
  }))].filter(v => v !== '');
  const selectedValues = dailyFilters[field] || [...values];

  const list = document.getElementById('filter-list');
  list.innerHTML = `
    <div class="filter-item all">
      <input type="checkbox" id="filter-all" ${selectedValues.length === values.length ? 'checked' : ''}>
      <label for="filter-all">全选</label>
    </div>
    ${values.map((v, i) => `
      <div class="filter-item">
        <input type="checkbox" id="filter-${field}-${i}" ${selectedValues.includes(v) ? 'checked' : ''} value="${v}">
        <label for="filter-${field}-${i}">${v}</label>
      </div>
    `).join('')}
  `;

  dropdown.style.left = `${rect.left}px`;
  dropdown.style.top = `${rect.bottom + 2}px`;
  dropdown.classList.remove('hidden');

  document.getElementById('filter-all').addEventListener('change', (e) => {
    list.querySelectorAll('input[type="checkbox"]').forEach(cb => {
      cb.checked = e.target.checked;
    });
  });

  document.getElementById('filter-search-input').value = '';
  document.getElementById('filter-search-input').addEventListener('input', (e) => {
    const search = e.target.value.toLowerCase();
    list.querySelectorAll('.filter-item:not(.all)').forEach(item => {
      const text = item.textContent.toLowerCase();
      item.style.display = text.includes(search) ? '' : 'none';
    });
  });
}

function closeFilterDropdown() {
  document.getElementById('filter-dropdown').classList.add('hidden');
  currentFilterField = null;
}

document.getElementById('filter-close').addEventListener('click', closeFilterDropdown);

document.getElementById('filter-cancel').addEventListener('click', closeFilterDropdown);

document.addEventListener('click', (e) => {
  if (!e.target.closest('#daily-table') && !e.target.closest('#row-highlight-float')) {
    hideRowHighlightFloat();
  }
});

document.getElementById('filter-ok').addEventListener('click', () => {
  if (!currentFilterField) return;

  const list = document.getElementById('filter-list');
  const checkedValues = Array.from(list.querySelectorAll('input[type="checkbox"]:checked:not(#filter-all)'))
    .map(cb => cb.value);

  if (checkedValues.length === 0) {
    delete dailyFilters[currentFilterField];
  } else {
    dailyFilters[currentFilterField] = checkedValues;
  }

  applyDailyFilters();
  closeFilterDropdown();
});

document.addEventListener('click', (e) => {
  if (!e.target.closest('.filter-dropdown') && !e.target.closest('.filter-icon')) {
    closeFilterDropdown();
  }
});

function parseRate(value) {
  if (typeof value === 'string') {
    value = value.replace('%', '');
  }
  const num = parseFloat(value);
  return isNaN(num) ? null : num;
}

function getHeatConfig(values) {
  const min = Math.min(...values);
  const max = Math.max(...values);
  return { min, max };
}

function getHeatColor(value, config, type) {
  if (value === null || value === undefined) return null;
  
  const range = config.max - config.min;
  if (range === 0) {
    if (type === 'green') return 'hsl(142, 40%, 85%)';
    return 'hsl(330, 40%, 85%)';
  }
  
  const ratio = (value - config.min) / range;
  
  if (type === 'green') {
    const h = 142;
    const s = 30 + ratio * 40;
    const l = 88 - ratio * 18;
    return `hsl(${h}, ${s}%, ${l}%)`;
  } else {
    const h = 330;
    const s = 30 + ratio * 40;
    const l = 88 - ratio * 18;
    return `hsl(${h}, ${s}%, ${l}%)`;
  }
}

function showRowHighlightFloat(rowIndex, tdElement) {
  let floatBtn = document.getElementById('row-highlight-float');
  if (!floatBtn) {
    floatBtn = document.createElement('div');
    floatBtn.id = 'row-highlight-float';
    floatBtn.className = 'row-highlight-float';
    floatBtn.innerHTML = '● 整行高亮';
    document.body.appendChild(floatBtn);
  }
  
  floatBtn.innerHTML = '● 整行高亮';
  floatBtn.onclick = (e) => {
    e.stopPropagation();
    dailyHighlightedRows.add(parseInt(rowIndex));
    applyDailyFilters();
    hideRowHighlightFloat();
  };

  if (tdElement) {
    const rect = tdElement.getBoundingClientRect();
    floatBtn.style.left = `${rect.left + rect.width / 2 - 40}px`;
    floatBtn.style.top = `${rect.top - 40}px`;
  } else {
    const row = document.querySelector(`tr[data-row="${rowIndex}"]`);
    if (row) {
      const rect = row.getBoundingClientRect();
      floatBtn.style.left = `${rect.left + rect.width / 2 - 40}px`;
      floatBtn.style.top = `${rect.top - 40}px`;
    } else {
      floatBtn.style.left = '50%';
      floatBtn.style.top = '50%';
    }
  }

  floatBtn.style.display = 'flex';
}

function hideRowHighlightFloat() {
  const floatBtn = document.getElementById('row-highlight-float');
  if (floatBtn) {
    floatBtn.style.display = 'none';
  }
}

function handleDailyTableClick(e) {
  if (e.target.closest('#row-highlight-float')) {
    return;
  }

  hideRowHighlightFloat();

  const highlightBtn = e.target.closest('.row-highlight-btn');
  if (highlightBtn) {
    const rowIndex = parseInt(highlightBtn.dataset.row);
    dailyHighlightedRows.delete(rowIndex);
    applyDailyFilters();
    return;
  }

  const td = e.target.closest('td');
  if (!td) return;

  const rowIndex = td.dataset.row;
  const colIndex = td.dataset.col;
  const key = `${rowIndex}-${colIndex}`;

  if (dailyHighlightedCells.has(key)) {
    dailyHighlightedCells.delete(key);
    const originalColor = dailyCellColors.get(key);
    if (originalColor) {
      td.style.backgroundColor = originalColor;
      const headers = Object.keys(dailyProcessedData[0]);
      const reachRateColIndex = headers.indexOf('完课触达率');
      td.style.color = colIndex == reachRateColIndex ? '#065f46' : '#9d174d';
    } else {
      td.style.backgroundColor = '';
      td.style.color = '#374151';
    }
  } else {
    dailyHighlightedCells.add(key);
    td.style.backgroundColor = '#fcd34d';
    td.style.color = '#92400e';

    showRowHighlightFloat(rowIndex, td);
  }
}

function initCellSelection(table) {
  table.removeEventListener('click', handleDailyTableClick);
  table.addEventListener('click', handleDailyTableClick);
}

function highlightDailyCells() {
  showToast('点击单元格即可高亮，再次点击取消高亮');
}

function downloadDailyExcel() {
  if (!dailyProcessedData) {
    showToast('请先处理数据');
    return;
  }

  const wb = XLSX.utils.book_new();

  if (dailyRawData) {
    const bottomSheet = XLSX.utils.json_to_sheet(dailyRawData);
    XLSX.utils.book_append_sheet(wb, bottomSheet, '底表');
  }

  const processedSheet = XLSX.utils.json_to_sheet(dailyProcessedData);
  XLSX.utils.book_append_sheet(wb, processedSheet, '日常播报');

  const today = new Date().toISOString().slice(0, 10);
  XLSX.writeFile(wb, `日常播报_${today}.xlsx`);
}

function copyDailyImage() {
  if (!dailyProcessedData) {
    showToast('请先处理数据');
    return;
  }

  const title = document.getElementById('daily-title').value || '日常播报数据';
  const table = document.getElementById('daily-table');
  const headers = Object.keys(dailyProcessedData[0]);

  const tempContainer = document.createElement('div');
  tempContainer.style.position = 'fixed';
  tempContainer.style.left = '-9999px';
  tempContainer.style.top = '-9999px';
  tempContainer.style.background = '#ffffff';
  tempContainer.style.padding = '30px';
  tempContainer.style.border = '1px solid #dddddd';
  tempContainer.style.boxSizing = 'border-box';
  tempContainer.style.display = 'block';
  tempContainer.style.minWidth = '600px';

  const titleEl = document.createElement('h2');
  titleEl.style.textAlign = 'center';
  titleEl.style.marginBottom = '20px';
  titleEl.style.fontSize = '20px';
  titleEl.style.fontWeight = 'bold';
  titleEl.style.color = '#1f2937';
  titleEl.textContent = title;
  tempContainer.appendChild(titleEl);

  const tableEl = document.createElement('table');
  tableEl.style.borderCollapse = 'collapse';
  tableEl.style.fontSize = '12px';
  tableEl.style.width = '100%';

  const thead = document.createElement('thead');
  const headerRow = document.createElement('tr');
  headers.forEach(h => {
    const th = document.createElement('th');
    th.style.border = '1px solid #d1d5db';
    th.style.padding = '8px 12px';
    th.style.background = '#f3f4f6';
    th.style.fontWeight = '600';
    th.style.whiteSpace = 'nowrap';
    th.style.color = '#374151';
    th.textContent = h;
    headerRow.appendChild(th);
  });
  thead.appendChild(headerRow);
  tableEl.appendChild(thead);

  const tbody = document.createElement('tbody');
  const reachRateColIndex = headers.indexOf('完课触达率');
  const participationColIndex = headers.indexOf('完课参与率');

  const reachRates = dailyProcessedData.map(row => parseRate(row['完课触达率'])).filter(v => !isNaN(v));
  const participationRates = dailyProcessedData.map(row => parseRate(row['完课参与率'])).filter(v => !isNaN(v));

  let reachHeatConfig = reachRates.length > 0 ? getHeatConfig(reachRates) : null;
  let participationHeatConfig = participationRates.length > 0 ? getHeatConfig(participationRates) : null;

  dailyProcessedData.forEach((row, rowIndex) => {
    const tr = document.createElement('tr');
    headers.forEach((header, colIndex) => {
      const td = document.createElement('td');
      td.style.border = '1px solid #d1d5db';
      td.style.padding = '6px 10px';
      td.style.whiteSpace = 'nowrap';
      td.style.color = '#374151';

      let cellValue = row[header] ?? '';
      td.textContent = cellValue;

      if (colIndex === reachRateColIndex && reachHeatConfig) {
        const value = parseRate(row[header]);
        const color = getHeatColor(value, reachHeatConfig, 'green');
        if (color) {
          td.style.background = color;
          td.style.color = '#065f46';
        }
      } else if (colIndex === participationColIndex && participationHeatConfig) {
        const value = parseRate(row[header]);
        const color = getHeatColor(value, participationHeatConfig, 'pink');
        if (color) {
          td.style.background = color;
          td.style.color = '#9d174d';
        }
      }

      const isCellHighlighted = dailyHighlightedCells.has(`${rowIndex}-${colIndex}`);
      const isRowHighlighted = dailyHighlightedRows.has(rowIndex);
      const isHighlighted = isCellHighlighted || isRowHighlighted;

      if (isHighlighted) {
        td.style.background = '#fcd34d';
        td.style.color = '#92400e';
      }

      tr.appendChild(td);
    });
    tbody.appendChild(tr);
  });
  tableEl.appendChild(tbody);

  tempContainer.appendChild(tableEl);
  document.body.appendChild(tempContainer);

  html2canvas(tempContainer, { 
    scale: 2, 
    useCORS: true,
    backgroundColor: '#ffffff'
  }).then(canvas => {
    document.body.removeChild(tempContainer);
    const imgData = canvas.toDataURL('image/png');
    const modal = document.getElementById('image-modal');
    const img = document.getElementById('preview-image');
    img.src = imgData;
    modal.classList.remove('hidden');
    modal.dataset.imageData = imgData;
  }).catch(() => {
    document.body.removeChild(tempContainer);
    showToast('生成图片失败');
  });
}

function initRecycleUpload() {
  const card = document.getElementById('recycle-upload');
  const input = document.getElementById('recycle-file-input');
  const info = document.getElementById('recycle-file-info');
  const name = document.getElementById('recycle-file-name');

  card.addEventListener('click', () => input.click());
  input.addEventListener('change', (e) => handleRecycleFile(e.target.files[0]));

  card.addEventListener('dragover', (e) => {
    e.preventDefault();
    card.classList.add('drag-over');
  });
  card.addEventListener('dragleave', () => card.classList.remove('drag-over'));
  card.addEventListener('drop', (e) => {
    e.preventDefault();
    card.classList.remove('drag-over');
    handleRecycleFile(e.dataTransfer.files[0]);
  });

  document.getElementById('recycle-reupload').addEventListener('click', () => {
    info.classList.add('hidden');
    input.value = '';
    recycleRawData = null;
    recycleResult = null;
    document.getElementById('recycle-preview-area').classList.add('hidden');
    localStorage.removeItem(STORAGE_KEY_RECYCLE);
  });
}

function handleRecycleFile(file) {
  if (!file || !file.name.match(/\.(xlsx|xls)$/)) {
    showToast('请上传Excel文件');
    return;
  }

  const reader = new FileReader();
  reader.onload = (e) => {
    const data = new Uint8Array(e.target.result);
    const workbook = XLSX.read(data, { type: 'array' });
    const firstSheet = workbook.Sheets[workbook.SheetNames[0]];
    recycleRawData = XLSX.utils.sheet_to_json(firstSheet);

    const info = document.getElementById('recycle-file-info');
    const name = document.getElementById('recycle-file-name');
    const card = document.getElementById('recycle-upload');

    name.textContent = file.name;
    info.classList.remove('hidden');
    card.classList.add('loaded');

    saveRecycleToStorage();
  };
  reader.readAsArrayBuffer(file);
}

function initRecycleActions() {
  document.getElementById('recycle-process').addEventListener('click', processRecycleData);
  document.getElementById('recycle-download').addEventListener('click', downloadRecycleExcel);
  document.getElementById('recycle-copy').addEventListener('click', copyRecycleData);
}

function processRecycleData() {
  if (!recycleRawData) {
    showToast('请先上传文件');
    return;
  }

  recycleResult = aggregateRecycleData(recycleRawData);
  document.getElementById('recycle-preview-area').classList.remove('hidden');
  renderRecycleTable(recycleResult);
}

function aggregateRecycleData(data) {
  const totals = {};

  const requiredFields = {
    '在班人数': '在班人数',
    '用户基数（作品完课）': '完课人数',
    '触达数（关键词触达）': '触达人数',
    '活动页UV': '进入活动人数',
    '参与人数': '上传人数',
    '点赞页总UV': '点赞页UV',
    '点赞页新用户UV（无年课订单UV）': '点赞页新用户UV',
    '购课落地页UV': '落地页UV',
    'leads': '带新leads',
    '完成集星数': '获奖人数',
    '核桃币人数': '审核成功人数'
  };

  let hasErrors = false;
  const errors = [];

  Object.entries(requiredFields).forEach(([resultField, sourceField]) => {
    if (!data[0] || !(sourceField in data[0])) {
      errors.push(`缺少必需字段：${sourceField}`);
      hasErrors = true;
      totals[resultField] = 0;
    } else {
      const sum = sumField(data, sourceField);
      if (isNaN(sum) || sum < 0) {
        errors.push(`字段 ${sourceField} 数据异常，已重置为0`);
        hasErrors = true;
        totals[resultField] = 0;
      } else {
        totals[resultField] = sum;
      }
    }
  });

  if (totals['在班人数'] === 0 && totals['用户基数（作品完课）'] === 0) {
    errors.push('在班人数和用户基数均为0，请检查数据');
    hasErrors = true;
  }

  recycleFields.forEach(field => {
    if (!(field in totals)) {
      totals[field] = '';
    }
  });

  if (hasErrors) {
    showToast('数据校验发现问题，已自动修正');
  }

  return totals;
}

function sumField(data, fieldName) {
  return data.reduce((sum, row) => {
    const value = row[fieldName];
    if (typeof value === 'number') return sum + value;
    const num = parseFloat(value);
    return sum + (isNaN(num) ? 0 : num);
  }, 0);
}

function renderRecycleTable(data) {
  const table = document.getElementById('recycle-table');

  let html = '<thead><tr>';
  recycleFields.forEach(field => {
    html += `<th>${field}</th>`;
  });
  html += '</tr></thead><tbody><tr>';
  recycleFields.forEach(field => {
    html += `<td>${data[field] ?? ''}</td>`;
  });
  html += '</tr></tbody>';
  table.innerHTML = html;
}

function downloadRecycleExcel() {
  if (!recycleResult || !recycleRawData) {
    showToast('请先处理数据');
    return;
  }

  const wb = XLSX.utils.book_new();

  const bottomSheet = XLSX.utils.json_to_sheet(recycleRawData);
  XLSX.utils.book_append_sheet(wb, bottomSheet, '底表');

  const recycleRow = [recycleFields.map(field => recycleResult[field] ?? '')];
  const recycleSheet = XLSX.utils.aoa_to_sheet([recycleFields, ...recycleRow]);
  XLSX.utils.book_append_sheet(wb, recycleSheet, '数据回收');

  const today = new Date().toISOString().slice(0, 10);
  XLSX.writeFile(wb, `数据回收_${today}.xlsx`);
}

function copyRecycleData() {
  if (!recycleResult) {
    showToast('请先处理数据');
    return;
  }

  const values = recycleFields.map(field => recycleResult[field] ?? '');
  const text = values.join('\t');

  navigator.clipboard.writeText(text).then(() => {
    showToast('已复制数据到剪贴板');
  }).catch(() => {
    showToast('复制失败');
  });
}

function initModal() {
  document.getElementById('modal-close').addEventListener('click', () => {
    document.getElementById('image-modal').classList.add('hidden');
  });

  document.getElementById('image-modal').addEventListener('click', (e) => {
    if (e.target === document.getElementById('image-modal')) {
      document.getElementById('image-modal').classList.add('hidden');
    }
  });

  document.getElementById('copy-image-btn').addEventListener('click', () => {
    const imgData = document.getElementById('image-modal').dataset.imageData;
    if (!imgData) return;

    fetch(imgData)
      .then(res => res.blob())
      .then(blob => {
        navigator.clipboard.write([new ClipboardItem({ 'image/png': blob })]).then(() => {
          showToast('图片已复制到剪贴板');
        }).catch(() => {
          showToast('复制失败');
        });
      });
  });
}

function showToast(message) {
  const toast = document.getElementById('clip-toast');
  toast.textContent = message;
  toast.classList.add('show');
  setTimeout(() => toast.classList.remove('show'), 2000);
}

function saveDailyToStorage() {
  if (dailyRawData) {
    localStorage.setItem(STORAGE_KEY_DAILY, JSON.stringify({
      timestamp: Date.now(),
      data: dailyRawData.slice(0, 1000)
    }));
  }
}

function saveRecycleToStorage() {
  if (recycleRawData) {
    localStorage.setItem(STORAGE_KEY_RECYCLE, JSON.stringify({
      timestamp: Date.now(),
      data: recycleRawData.slice(0, 1000)
    }));
  }
}

function loadCachedData() {
  const dailyCached = localStorage.getItem(STORAGE_KEY_DAILY);
  if (dailyCached) {
    try {
      const parsed = JSON.parse(dailyCached);
      if (Date.now() - parsed.timestamp < 24 * 60 * 60 * 1000) {
        dailyRawData = parsed.data;
        const info = document.getElementById('daily-file-info');
        const name = document.getElementById('daily-file-name');
        const card = document.getElementById('daily-upload');
        name.textContent = '上次上传的数据（已缓存）';
        info.classList.remove('hidden');
        card.classList.add('loaded');
      }
    } catch (e) {
      localStorage.removeItem(STORAGE_KEY_DAILY);
    }
  }

  const recycleCached = localStorage.getItem(STORAGE_KEY_RECYCLE);
  if (recycleCached) {
    try {
      const parsed = JSON.parse(recycleCached);
      if (Date.now() - parsed.timestamp < 24 * 60 * 60 * 1000) {
        recycleRawData = parsed.data;
        const info = document.getElementById('recycle-file-info');
        const name = document.getElementById('recycle-file-name');
        const card = document.getElementById('recycle-upload');
        name.textContent = '上次上传的数据（已缓存）';
        info.classList.remove('hidden');
        card.classList.add('loaded');
      }
    } catch (e) {
      localStorage.removeItem(STORAGE_KEY_RECYCLE);
    }
  }
}

document.addEventListener('DOMContentLoaded', init);