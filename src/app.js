(function (global) {
  const state = {
    workbooks: [],
    rows: [],
    columns: [],
    selectedColumns: new Set(),
    forfaitingSummary: null,
  };

  function normalizeCell(value) {
    if (value === null || value === undefined) return '';
    return String(value).trim();
  }

  function uniqueColumns(rows, mode = 'union') {
    if (!rows.length) return [];
    const columnSets = rows.map((row) => new Set(Object.keys(row).filter(Boolean)));
    if (mode === 'intersection') {
      return [...columnSets[0]].filter((column) => columnSets.every((set) => set.has(column)));
    }
    return [...new Set(columnSets.flatMap((set) => [...set]))];
  }

  function integrateRows(workbooks, mode = 'union') {
    const rows = workbooks.flatMap((book) =>
      book.sheets.flatMap((sheet) =>
        sheet.rows.map((row) => ({
          来源文件: book.name,
          工作表: sheet.name,
          ...row,
        })),
      ),
    );
    const columns = uniqueColumns(rows, mode);
    return { rows, columns };
  }

  function filterRows(rows, query, columns) {
    const keyword = normalizeCell(query).toLowerCase();
    if (!keyword) return rows;
    return rows.filter((row) => columns.some((column) => normalizeCell(row[column]).toLowerCase().includes(keyword)));
  }

  function toCsv(rows, columns) {
    const escape = (value) => `"${normalizeCell(value).replace(/"/g, '""')}"`;
    return [columns.map(escape).join(','), ...rows.map((row) => columns.map((column) => escape(row[column])).join(','))].join('\n');
  }

  function normalizeKey(value) {
    return normalizeCell(value).toLowerCase().replace(/[^a-z0-9]/g, '');
  }

  function parseAmount(value) {
    if (typeof value === 'number') return Number.isFinite(value) ? value : 0;
    const text = normalizeCell(value);
    if (!text) return 0;
    const negative = /^\(.*\)$/.test(text) || /^-/.test(text);
    const numeric = Number(text.replace(/[(),\sA-Za-z$€£¥]/g, ''));
    if (!Number.isFinite(numeric)) return 0;
    return negative ? -Math.abs(numeric) : numeric;
  }

  function findColumn(columns, candidates) {
    const normalizedCandidates = candidates.map(normalizeKey);
    return columns.find((column) => normalizedCandidates.includes(normalizeKey(column)));
  }

  function getRowDirection(row, columns) {
    const values = columns.map((column) => normalizeCell(row[column]).toLowerCase());
    const outward = values.some((value) => /\boutward\b/.test(value));
    const inward = values.some((value) => /\binward\b/.test(value));
    if (outward) return 'outward';
    if (inward) return 'inward';
    return 'unknown';
  }

  function summarizeForfaiting(rows, columns) {
    const principalColumn = findColumn(columns, ['PRINCIPAL AMT', 'PRINCIPAL AMOUNT']);
    const outwardNetColumn = findColumn(columns, [
      'PRINCIPAL AMT-DISCOUNT INTERESTS',
      'PRINCIPAL AMT - DISCOUNT INTERESTS',
      'PRINCIPAL AMOUNT-DISCOUNT INTERESTS',
      'PRINCIPAL AMOUNT - DISCOUNT INTERESTS',
    ]);
    const summary = {
      inwardTotal: 0,
      outwardTotal: 0,
      inwardRows: 0,
      outwardRows: 0,
      principalColumn,
      outwardNetColumn,
      hasRequiredColumns: Boolean(principalColumn && outwardNetColumn),
    };

    rows.forEach((row) => {
      const direction = getRowDirection(row, columns);
      if (direction === 'inward' && principalColumn) {
        summary.inwardTotal += parseAmount(row[principalColumn]);
        summary.inwardRows += 1;
      }
      if (direction === 'outward' && outwardNetColumn) {
        summary.outwardTotal += parseAmount(row[outwardNetColumn]);
        summary.outwardRows += 1;
      }
    });

    return summary;
  }

  function escapeHtml(value) {
    return normalizeCell(value)
      .replace(/&/g, '&amp;')
      .replace(/</g, '&lt;')
      .replace(/>/g, '&gt;')
      .replace(/"/g, '&quot;')
      .replace(/'/g, '&#39;');
  }

  async function parseFile(file) {
    if (!global.XLSX) throw new Error('SheetJS 解析库未加载，请检查网络后刷新页面。');
    const buffer = await file.arrayBuffer();
    const workbook = global.XLSX.read(buffer, { type: 'array' });
    return {
      name: file.name,
      sheets: workbook.SheetNames.map((name) => ({
        name,
        rows: sheetToRows(workbook.Sheets[name]),
      })),
    };
  }

  function sheetToRows(sheet) {
    const matrix = global.XLSX.utils.sheet_to_json(sheet, { header: 1, defval: '' });
    const headerIndex = matrix.findIndex((row) => row.some((cell) => /principal\s*amt/i.test(normalizeCell(cell))));
    const start = headerIndex >= 0 ? headerIndex : 0;
    const headers = matrix[start].map((header, index) => normalizeCell(header) || `Column ${index + 1}`);
    return matrix.slice(start + 1).filter((row) => row.some((cell) => normalizeCell(cell))).map((row) =>
      headers.reduce((record, header, index) => {
        record[header] = row[index] ?? '';
        return record;
      }, {}),
    );
  }

  function getSelectedColumns() {
    return state.columns.filter((column) => state.selectedColumns.has(column));
  }

  function refreshIntegration() {
    const mode = document.getElementById('mergeMode').value;
    const result = integrateRows(state.workbooks, mode);
    state.rows = result.rows;
    state.columns = result.columns;
    state.forfaitingSummary = summarizeForfaiting(state.rows, state.columns);
    state.selectedColumns = new Set([...state.selectedColumns].filter((column) => state.columns.includes(column)));
    if (!state.selectedColumns.size) state.columns.forEach((column) => state.selectedColumns.add(column));
    renderColumnPicker();
    renderFiles();
    renderForfaitingSummary();
    renderTable();
  }

  function formatAmount(value) {
    return new Intl.NumberFormat('en-US', { maximumFractionDigits: 2 }).format(value);
  }

  function renderForfaitingSummary() {
    const summary = state.forfaitingSummary || summarizeForfaiting([], []);
    document.getElementById('inwardTotal').textContent = state.rows.length ? formatAmount(summary.inwardTotal) : '—';
    document.getElementById('outwardTotal').textContent = state.rows.length ? formatAmount(summary.outwardTotal) : '—';
    document.getElementById('exportSummary').disabled = !state.rows.length || !summary.hasRequiredColumns;

    const status = document.getElementById('summaryStatus');
    const hint = document.getElementById('summaryHint');
    if (!state.rows.length) {
      status.textContent = '等待上传';
      hint.textContent = '上传后自动识别方向和金额字段';
      return;
    }
    if (!summary.hasRequiredColumns) {
      status.textContent = '字段待确认';
      hint.textContent = '需要 PRINCIPAL AMT 和 PRINCIPAL AMT-DISCOUNT INTERESTS';
      return;
    }
    status.textContent = `${summary.inwardRows} inward / ${summary.outwardRows} outward`;
    hint.textContent = `已识别 ${summary.principalColumn} 与 ${summary.outwardNetColumn}`;
  }

  function renderColumnPicker() {
    const picker = document.getElementById('columnPicker');
    picker.innerHTML = '';
    picker.classList.toggle('empty', !state.columns.length);
    if (!state.columns.length) {
      picker.textContent = '上传文件后自动生成字段';
      return;
    }
    state.columns.forEach((column) => {
      const label = document.createElement('label');
      label.className = 'column-option';
      label.innerHTML = `<input type="checkbox" value="${escapeHtml(column)}"> <span>${escapeHtml(column)}</span>`;
      const input = label.querySelector('input');
      input.checked = state.selectedColumns.has(column);
      input.addEventListener('change', () => {
        if (input.checked) state.selectedColumns.add(column);
        else state.selectedColumns.delete(column);
        renderTable();
      });
      picker.appendChild(label);
    });
  }

  function renderFiles() {
    const fileList = document.getElementById('fileList');
    fileList.innerHTML = state.workbooks
      .map((book) => `<span>${escapeHtml(book.name)} · ${book.sheets.length} 个工作表</span>`)
      .join('');
  }

  function renderTable() {
    const query = document.getElementById('searchInput').value;
    const selected = getSelectedColumns();
    const rows = filterRows(state.rows, query, selected);
    const thead = document.querySelector('#previewTable thead');
    const tbody = document.querySelector('#previewTable tbody');
    document.getElementById('summary').textContent = state.workbooks.length
      ? `${state.workbooks.length} 个文件，${rows.length}/${state.rows.length} 行数据，${selected.length} 个显示字段`
      : '等待上传文件';
    document.getElementById('exportCsv').disabled = !rows.length || !selected.length;

    if (!rows.length || !selected.length) {
      thead.innerHTML = '';
      tbody.innerHTML = `<tr><td class="placeholder">暂无可显示数据，请调整字段或筛选条件</td></tr>`;
      return;
    }

    thead.innerHTML = `<tr>${selected.map((column) => `<th>${escapeHtml(column)}</th>`).join('')}</tr>`;
    tbody.innerHTML = rows
      .slice(0, 200)
      .map((row) => `<tr>${selected.map((column) => `<td>${escapeHtml(row[column])}</td>`).join('')}</tr>`)
      .join('');
  }

  function downloadCsv() {
    const selected = getSelectedColumns();
    const rows = filterRows(state.rows, document.getElementById('searchInput').value, selected);
    const blob = new Blob([toCsv(rows, selected)], { type: 'text/csv;charset=utf-8;' });
    const link = document.createElement('a');
    link.href = URL.createObjectURL(blob);
    link.download = `excel-fusion-${new Date().toISOString().slice(0, 10)}.csv`;
    link.click();
    URL.revokeObjectURL(link.href);
  }

  function downloadSummary() {
    const summary = state.forfaitingSummary || summarizeForfaiting([], []);
    const rows = [
      { 指标: 'Inward 总量', 计算字段: summary.principalColumn || 'PRINCIPAL AMT', 金额: summary.inwardTotal },
      {
        指标: 'Outward 总量',
        计算字段: summary.outwardNetColumn || 'PRINCIPAL AMT-DISCOUNT INTERESTS',
        金额: summary.outwardTotal,
      },
    ];
    const blob = new Blob([toCsv(rows, ['指标', '计算字段', '金额'])], { type: 'text/csv;charset=utf-8;' });
    const link = document.createElement('a');
    link.href = URL.createObjectURL(blob);
    link.download = `forfaiting-summary-${new Date().toISOString().slice(0, 10)}.csv`;
    link.click();
    URL.revokeObjectURL(link.href);
  }

  function bindUi() {
    document.getElementById('excelFiles').addEventListener('change', async (event) => {
      const files = [...event.target.files];
      document.getElementById('summary').textContent = '正在解析文件...';
      state.workbooks = await Promise.all(files.map(parseFile));
      state.selectedColumns.clear();
      refreshIntegration();
    });
    document.getElementById('mergeMode').addEventListener('change', refreshIntegration);
    document.getElementById('searchInput').addEventListener('input', renderTable);
    document.getElementById('selectAll').addEventListener('click', () => {
      state.columns.forEach((column) => state.selectedColumns.add(column));
      renderColumnPicker();
      renderTable();
    });
    document.getElementById('exportCsv').addEventListener('click', downloadCsv);
    document.getElementById('exportSummary').addEventListener('click', downloadSummary);
  }

  if (typeof document !== 'undefined') bindUi();
  global.ExcelFusion = {
    normalizeCell,
    uniqueColumns,
    integrateRows,
    filterRows,
    toCsv,
    escapeHtml,
    normalizeKey,
    parseAmount,
    summarizeForfaiting,
  };
})(typeof window !== 'undefined' ? window : globalThis);
