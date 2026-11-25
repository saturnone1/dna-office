const fs = require('node:fs');
const path = require('node:path');
const vm = require('node:vm');
const ts = require('typescript');
const assert = require('node:assert/strict');
const test = require('node:test');
function fixture(app, version = '1.17') {
  const state = { edits: [], syncs: 0, reads: [], failSync: false, verifyCount: 0, changed: false, sizes: [2, 2], paragraphs: ['first', 'second', 'third'], matches: 2 };
  const supported = (api, v) => api === `${app}Api` && Number(v.split('.')[1]) <= Number(version.split('.')[1]);
  const queue = [];
  function proxy(name, fields = {}) {
    const target = { load(properties) { state.reads.push([name, properties]); return target; }, ...fields };
    return new Proxy(target, { set(t, k, v) { if (typeof v !== 'function') queue.push(() => state.edits.push([`${name}.${String(k)}`, v])); t[k] = v; return true; } });
  }
  const mutate = (name, result) => (...args) => { queue.push(() => state.edits.push([name, args])); return result; };
  const range = name => proxy(name, {
    address: name, rowCount: state.sizes[0], columnCount: state.sizes[1], rowIndex: 0, columnIndex: 0, values: [['a', 1], ['b', 2]], formulas: [['a', 1], ['b', 2]], numberFormat: [['General', 'General'], ['General', 'General']], left: 48, top: 60,
    format: proxy(`${name}.format`, { font: proxy(`${name}.font`), fill: proxy(`${name}.fill`), autofitColumns: mutate('fit.columns'), autofitRows: mutate('fit.rows') }),
    getImage: () => ({ value: 'aGVsbG8=' }),
    getRow: () => proxy('headers', { values: [['category', 'amount']] }),
  });
  const table = proxy('table', { columns: proxy('columns', { items: [{ name: 'category', index: 0 }, { name: 'amount', index: 1 }] }), rows: { add: mutate('rows.add') }, sort: { apply: mutate('sort') }, getRange: () => range('tableRange') });
  const series = proxy('series', { name: 'Revenue', trendlines: { add: mutate('trend.add', { set: mutate('trend.set') }) } });
  const chart = proxy('chart', { name: 'Chart1', title: proxy('chart.title'), legend: proxy('chart.legend'), series: proxy('seriesCollection', { items: [series] }), setPosition: mutate('chart.position') });
  const layout = proxy('page', { setPrintArea: mutate('page.area'), setPrintMargins: mutate('page.margins') });
  const pivot = { hierarchies: { getItem: x => ({ name: x, fields: { load() {}, items: [{ id: "field-id-" + x }] } }) }, rowHierarchies: { add: mutate('pivot.row') }, columnHierarchies: { add: mutate('pivot.column') }, filterHierarchies: { add: mutate('pivot.filter') }, dataHierarchies: { add: mutate('pivot.value', proxy('aggregate')) } };
  function worksheet(name) { return proxy(name, { name, id: name, visibility: 'Visible', getRange: x => range(x), getUsedRange: () => range('used'), delete: mutate('sheet.delete'), tables: { getItem: () => table, add: mutate('table.add', table) }, charts: proxy('charts', { items: [chart], getItem: () => chart, add: mutate('chart.add', chart) }), protection: { protect: mutate('sheet.protect'), unprotect: mutate('sheet.unprotect') }, pageLayout: layout, pivotTables: { add: mutate('pivot.add', pivot), getItem: () => pivot }, evaluate: () => ({ value: 3 }) }); }
  const sheets = [worksheet('Sheet1'), worksheet('Sheet2')];
  const workbook = { worksheets: proxy('sheets', { items: sheets, getActiveWorksheet: () => sheets[0], getItem: name => { const found = sheets.find(s => s.name === name); if (!found) throw Error('ItemNotFound'); return found; }, add: mutate('sheet.add', sheets[1]) }), getSelectedRange: () => range('selection'), protection: { protect: mutate('book.protect'), unprotect: mutate('book.unprotect') }, application: { calculate: mutate('calculate') }, slicers: { add: mutate('slicer.add', proxy('slicer')) } };
  const wordRange = name => proxy(name, { insertText: mutate(`${name}.insertText`, proxy('inserted')), insertTable: mutate(`${name}.insertTable`, { rows: { getFirst: () => ({ font: proxy('header.font') }) } }) });
  const wordDoc = { body: { paragraphs: { load() {}, get items() { return state.paragraphs.map((text, i) => proxy(`paragraph${i}`, { text, style: 'Normal' })); } }, insertText: mutate('body.insertText', proxy('inserted')), insertTable: mutate('body.insertTable', { rows: { getFirst: () => ({ font: proxy('header.font') }) } }), search: (find, options) => { state.search = [find, options]; return { load() {}, items: Array.from({ length: state.matches }, (_, i) => wordRange(`match${i}`)) }; } }, getSelection: () => wordRange('selection') };
  const ctx = { workbook, document: wordDoc, async sync() { state.syncs++; if (state.failSync) throw Object.assign(Error('AccessDenied by document policy'), { code: 'AccessDenied' }); while (queue.length) queue.shift()(); } };
  const cache = {};
  const globals = { Office: { context: { requirements: { isSetSupported: supported } } }, Excel: { run: async fn => { try { return await fn(ctx); } finally { queue.length = 0; } } }, Word: { run: async fn => { try { return await fn(ctx); } finally { queue.length = 0; } } }, Uint8Array, btoa, setTimeout, clearTimeout };
  function load(name) {
    if (cache[name]) return cache[name];
    const code = ts.transpileModule(fs.readFileSync(path.resolve(__dirname, `../src/officejs/${name}.ts`), 'utf8'), { compilerOptions: { module: ts.ModuleKind.CommonJS, target: ts.ScriptTarget.ES2022 } }).outputText;
    const module = { exports: {} }; cache[name] = module.exports;
    vm.runInNewContext('(function(require,module,exports){' + code + '\n})', globals)(p => load(p.replace('./', '')), module, module.exports);
    return module.exports;
  }
  const api = load(app === 'Excel' ? 'excel-actions' : 'word-actions');
  return { state, sheets, api, async run(action, args = {}) { return api.execute(action, args, async () => { state.verifyCount++; if (state.changed) throw Object.assign(Error('Document changed'), { code: 'DOCUMENT_CHANGED' }); }); } };
}
const data = result => JSON.parse(result.data.text);
const plain = value => JSON.parse(JSON.stringify(value));

test('Excel 1.1 advertises supported basics but gates later APIs', () => {
  const f = fixture('Excel', '1.1'), actions = f.api.capabilities();
  for (const a of ['write_range', 'read_workbook_snapshot', 'create_chart']) assert.ok(actions.includes(a));
  for (const a of ['sort_table', 'auto_fit', 'protect_sheet', 'capture_range', 'evaluate', 'create_slicer', 'undo', 'execute_mso', 'goal_seek', 'insert_equation', 'add_power_query']) assert.ok(!actions.includes(a));
});
test('Excel 2024 API level exposes supported advanced operations', () => {
  const actions = fixture('Excel').api.capabilities();
  for (const name of ['create_pivot_table', 'configure_chart_pro', 'create_slicer', 'capture_range', 'page_setup']) assert.ok(actions.includes(name));
  assert.ok(!actions.includes('evaluate'));
});
test('Word API1.1 exposes text but not locale-independent style/table APIs', () => {
  const names = fixture('Word', '1.1').api.capabilities();
  assert.ok(names.includes('insert_text')); assert.ok(!names.includes('insert_table')); assert.ok(!names.includes('apply_style'));
});
test('Excel values remain literal; numbers and booleans retain types', async () => {
  const f = fixture('Excel'); const result = await f.run('write_range', { range: 'A1:B2', values: [['=1+1', 2], ['@SUM(A1)', true]] });
  assert.equal(result.status, 'success'); assert.deepEqual(plain(f.state.edits[0]), ['A1:B2.values', [["'=1+1", 2], ["'@SUM(A1)", true]]]);
});
test('Formula tool writes only one explicit formula cell', async () => {
  const f = fixture('Excel'); f.state.sizes = [1, 1];
  assert.equal((await f.run('write_formula', { cell: 'A1', formula: '=SUM(B1:B3)' })).status, 'success');
  assert.deepEqual(plain(f.state.edits[0]), ['A1.formulas', [['=SUM(B1:B3)']]]);
});
for (const [label, args] of [
  ['external workbook', { range: '[Other.xlsx]Sheet1!A1', values: [[1]] }],
  ['whole columns', { range: 'A:XFD', values: [[1]] }],
  ['reversed rectangle', { range: 'C2:A1', values: [[1]] }],
  ['out of grid', { range: 'XFE1', values: [[1]] }],
  ['oversized rectangle', { range: 'A1:Z1000', values: [[1]] }],
  ['ragged matrix', { range: 'A1:B2', values: [[1, 2], [3]] }],
  ['mismatched dimensions', { range: 'A1:B2', values: [[1]] }],
]) test(`Excel rejects ${label} before an edit`, async () => {
  const f = fixture('Excel'); const result = await f.run('write_range', args); assert.equal(result.data.code, 'INVALID_PARAMS'); assert.equal(f.state.edits.length, 0);
});
test('Excel read selection keeps the selected range and returns values', async () => { const f = fixture('Excel'); const result = await f.run('read_selection'); assert.equal(data(result).address, 'selection'); assert.equal(f.state.edits.length, 0); });
test('Excel large selections are rejected before loading values', async () => { const f = fixture('Excel'); f.state.sizes = [1000, 1000]; const r = await f.run('read_selection'); assert.equal(r.data.code, 'INVALID_PARAMS'); assert.ok(!f.state.reads.some(([,props]) => props.includes('values'))); });
test('Excel preview works on API1.1 without getRangeByIndexes', async () => { const f = fixture('Excel', '1.1'); const r = await f.run('read_workbook_snapshot'); assert.equal(r.status, 'success'); assert.equal(data(r).sheets.length, 2); });
test('Excel validates all formatting before syncing edits', async () => { const f = fixture('Excel'); const r = await f.run('format_range', { range: 'A1:B2', bold: true, fill: '#123456', font_size: -2 }); assert.equal(r.data.code, 'INVALID_PARAMS'); assert.equal(f.state.edits.length, 0); });
test('Excel applies requested formats in one mutation sync', async () => { const f = fixture('Excel'); const r = await f.run('format_range', { range: 'A1:B2', bold: true, fill: '#123456', number_format: '0.00' }); assert.equal(r.status, 'success'); assert.equal(f.state.edits.length, 3); });
test('Excel prevents deletion of the last visible sheet', async () => { const f = fixture('Excel'); f.sheets[1].visibility = 'Hidden'; f.state.edits.length = 0; const r = await f.run('delete_sheet', { name: 'Sheet1' }); assert.equal(r.data.code, 'INVALID_PARAMS'); assert.ok(!f.state.edits.some(([key]) => key === 'sheet.delete')); });
test('Excel can create a worksheet and chart without selection changes', async () => { const f = fixture('Excel'); assert.equal((await f.run('create_sheet', { name: 'Report' })).status, 'success'); assert.equal((await f.run('create_chart', { type: 'column', data_range: 'A1:B2', title: '매출', position: 'H1:N10' })).status, 'success'); assert.ok(f.state.edits.some(([k]) => k === 'chart.add')); });
test('Excel table append validates width and preserves literal text', async () => { const f = fixture('Excel'); assert.equal((await f.run('add_table_row', { tableName: 'Sales', values: [['=1', 3]] })).status, 'success'); assert.deepEqual(plain(f.state.edits.at(-1)), ['rows.add', [null, [["'=1", 3]]]]); });
test('Excel sorts by resolved table column index', async () => { const f = fixture('Excel'); assert.equal((await f.run('sort_table', { tableName: 'Sales', column: 'amount', ascending: false })).status, 'success'); assert.deepEqual(plain(f.state.edits.at(-1)), ['sort', [[{ key: 1, ascending: false }]]]); });
test('Excel PDF never silently ignores sheet-only export', async () => { const f = fixture('Excel'); const r = await f.run('export_pdf', { sheet: 'Sheet1' }); assert.equal(r.data.code, 'UNSUPPORTED_API'); });
test('Excel capture returns bounded cell image without clipboard', async () => { const f = fixture('Excel'); const r = await f.run('capture_range', { range: 'A1:B2' }); assert.equal(r.data.image, 'data:image/png;base64,aGVsbG8='); assert.equal(f.state.edits.length, 0); });
test('Excel cannot silently treat windows protection as structure protection', async () => { const f = fixture('Excel'); assert.equal((await f.run('protect_workbook', { windows: true })).data.code, 'INVALID_PARAMS'); assert.equal(f.state.edits.length, 0); });
test('Excel sheet protection maps allowances and password explicitly', async () => { const f = fixture('Excel'); assert.equal((await f.run('protect_sheet', { password: 'test', allow: ['sort', 'autofilter'] })).status, 'success'); assert.deepEqual(plain(f.state.edits.at(-1)), ['sheet.protect', [{ allowSort: true, allowAutoFilter: true }, 'test']]); });
test('Excel page layout validates all arguments before changes', async () => { const f = fixture('Excel'); assert.equal((await f.run('page_setup', { orientation: 'landscape', margins: { left: -1 } })).data.code, 'INVALID_PARAMS'); assert.equal(f.state.edits.length, 0); assert.equal((await f.run('page_setup', { orientation: 'landscape', paperSize: 'a4', margins: { left: 2 } })).status, 'success'); });
test('Excel pivot resolves fields before creating a destination', async () => { const f = fixture('Excel'); assert.equal((await f.run('create_pivot_table', { sourceRange: 'A1:B2', rows: ['missing'] })).data.code, 'INVALID_PARAMS'); assert.equal(f.state.edits.length, 0); const r = await f.run('create_pivot_table', { sourceRange: 'A1:B2', rows: ['category'], values: [{ field: 'amount', function: 'sum' }] }); assert.equal(r.status, 'success'); assert.ok(f.state.edits.some(([key]) => key === 'pivot.add')); });
test('Excel creates a real slicer', async () => { const f = fixture('Excel'); assert.equal((await f.run('create_slicer', { sourceName: 'Sales', field: 'category' })).status, 'success'); assert.ok(f.state.edits.some(([key]) => key === 'slicer.add')); });
test('Excel secondary axes require API1.8 even when chart types work in1.7', async () => { const f = fixture('Excel', '1.7'); const r = await f.run('configure_chart_pro', { secondaryAxis: ['Revenue'] }); assert.equal(r.data.code, 'INVALID_PARAMS'); assert.equal(f.state.edits.length, 0); });
test('Excel combo charts and trendlines use loaded series identity', async () => { const f = fixture('Excel'); const r = await f.run('configure_chart_pro', { seriesTypes: [{ series: 1, type: 'line' }], secondaryAxis: ['Revenue'], trendlines: [{ series: 1, type: 'linear', displayEquation: true }] }); assert.equal(r.status, 'success'); assert.ok(f.state.edits.some(([key]) => key === 'trend.add')); });
test('Word reads the requested one-based paragraph window', async () => { const f = fixture('Word', '1.8'); const r = await f.run('read_text', { startParagraph: 2, maxParagraphs: 1 }); assert.equal(data(r).items[0].text, 'second'); assert.equal(data(r).items[0].paragraph, 2); assert.equal(f.state.edits.length, 0); });
test('Word replaces matches in reverse order and searches literal text', async () => { const f = fixture('Word', '1.8'); const r = await f.run('replace_text', { find: 'a.*', replace: 'changed' }); assert.equal(r.data.count, 2); assert.equal(f.state.search[1].matchWildcards, false); assert.deepEqual(f.state.edits.map(([key]) => key), ['match1.insertText', 'match0.insertText']); });
test('Word all=false replaces only the first match', async () => { const f = fixture('Word', '1.8'); const r = await f.run('replace_text', { find: 'a', replace: '', all: false }); assert.equal(r.data.count, 1); assert.equal(f.state.edits.length, 1); });
for (const find of ['', '^p', 'a\nb', 'a'.repeat(256)]) test(`Word rejects unsafe search syntax ${JSON.stringify(find).slice(0,30)}`, async () => { const f = fixture('Word'); assert.equal((await f.run('replace_text', { find, replace: 'x' })).data.code, 'INVALID_PARAMS'); assert.equal(f.state.edits.length, 0); });
test('Word unknown style never inserts text first', async () => { const f = fixture('Word', '1.8'); const r = await f.run('insert_text', { text: 'test', style: 'UnknownStyle' }); assert.equal(r.data.code, 'INVALID_PARAMS'); assert.equal(f.state.edits.length, 0); });
test('Word selection text insert replaces the selection using Office API', async () => { const f = fixture('Word', '1.8'); assert.equal((await f.run('insert_text', { text: '한글', position: 'selection', style: 'Heading1' })).status, 'success'); assert.deepEqual(plain(f.state.edits[0]), ['selection.insertText', ['한글', 'Replace']]); });
test('Word table dimensions are checked before insertion', async () => { const f = fixture('Word', '1.8'); assert.equal((await f.run('insert_table', { rows: 2, cols: 2, data: [['one']] })).data.code, 'INVALID_PARAMS'); assert.equal(f.state.edits.length, 0); assert.equal((await f.run('insert_table', { rows: 2, cols: 2, headerRow: true, data: [['가', '나'], ['다', '라']] })).status, 'success'); assert.ok(f.state.edits.some(([key]) => key === 'header.font.bold')); });
test('Word selection table inserts before selection without deleting its text', async () => { const f = fixture('Word', '1.8'); assert.equal((await f.run('insert_table', { rows: 1, cols: 1, position: 'selection' })).status, 'success'); assert.equal(f.state.edits[0][1][2], 'Before'); });
test('Word style paragraph indices cannot overshoot the document', async () => { const f = fixture('Word', '1.8'); assert.equal((await f.run('apply_style', { style: 'Heading1', startParagraph: 2, endParagraph: 9 })).data.code, 'INVALID_PARAMS'); assert.equal(f.state.edits.length, 0); });
for (const app of ['Excel', 'Word']) {
  test(`${app} document change blocks execution`, async () => { const f = fixture(app); f.state.changed = true; const r = await f.run(app === 'Excel' ? 'create_sheet' : 'insert_text', { text: 'x' }); assert.equal(r.data.code, 'DOCUMENT_CHANGED'); assert.equal(f.state.edits.length, 0); });
  test(`${app} policy-denied edits are terminal and never retried`, async () => { const f = fixture(app); f.state.failSync = true; const r = await f.run(app === 'Excel' ? 'create_sheet' : 'insert_text', { text: 'x' }); assert.equal(r.data.code, 'OFFICEJS_EDIT_FAILED'); assert.equal(f.state.syncs, 1); assert.equal(f.state.edits.length, 0); });
}

test('Excel pivot slicers resolve a PivotField object instead of passing a caption as ID', async () => {
  const f = fixture('Excel'); const r = await f.run('create_slicer', { sourceType: 'pivot', sourceName: 'Pivot1', field: 'category' });
  assert.equal(r.status, 'success'); const edit = f.state.edits.find(([key]) => key === 'slicer.add');
  assert.equal(edit[1][1].id, 'field-id-category');
});
