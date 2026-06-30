const test = require('node:test');
const assert = require('node:assert/strict');
require('../src/app.js');

const { uniqueColumns, integrateRows, filterRows, toCsv, parseAmount, summarizeForfaiting } = globalThis.ExcelFusion;

test('integrates multiple workbooks and tracks source metadata', () => {
  const result = integrateRows([
    { name: 'a.xlsx', sheets: [{ name: 'Sheet1', rows: [{ 客户: 'A', 金额: 100 }] }] },
    { name: 'b.xlsx', sheets: [{ name: 'Orders', rows: [{ 客户: 'B', 城市: '上海' }] }] },
  ]);
  assert.deepEqual(result.columns, ['来源文件', '工作表', '客户', '金额', '城市']);
  assert.equal(result.rows[1].来源文件, 'b.xlsx');
  assert.equal(result.rows[1].工作表, 'Orders');
});

test('supports intersection and keyword filtering', () => {
  assert.deepEqual(uniqueColumns([{ a: 1, b: 2 }, { a: 3, c: 4 }], 'intersection'), ['a']);
  const rows = [{ 客户: '深圳客户' }, { 客户: '北京客户' }];
  assert.deepEqual(filterRows(rows, '深圳', ['客户']), [{ 客户: '深圳客户' }]);
});

test('exports safe csv content', () => {
  const csv = toCsv([{ name: 'ACME, Inc.', note: 'He said "ok"' }], ['name', 'note']);
  assert.equal(csv, '"name","note"\n"ACME, Inc.","He said ""ok"""');
});

test('escapes html rendered from spreadsheet content', () => {
  assert.equal(globalThis.ExcelFusion.escapeHtml('<img src=x onerror=alert(1)>'), '&lt;img src=x onerror=alert(1)&gt;');
});


test('summarizes forfaiting inward principal and outward net amounts', () => {
  const rows = [
    { Direction: 'Inward', 'PRINCIPAL AMT': '1,000.50', 'PRINCIPAL AMT-DISCOUNT INTERESTS': '990' },
    { Direction: 'Outward', 'PRINCIPAL AMT': '2,000', 'PRINCIPAL AMT-DISCOUNT INTERESTS': '1,950.25' },
    { Direction: 'Outward', 'PRINCIPAL AMT': '3,000', 'PRINCIPAL AMT-DISCOUNT INTERESTS': '(50.25)' },
  ];
  const summary = summarizeForfaiting(rows, ['Direction', 'PRINCIPAL AMT', 'PRINCIPAL AMT-DISCOUNT INTERESTS']);
  assert.equal(summary.inwardTotal, 1000.5);
  assert.equal(summary.outwardTotal, 1900);
  assert.equal(summary.inwardRows, 1);
  assert.equal(summary.outwardRows, 2);
});

test('parses formatted money amounts', () => {
  assert.equal(parseAmount('USD 1,234.56'), 1234.56);
  assert.equal(parseAmount('(1,234.56)'), -1234.56);
});
