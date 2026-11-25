const fs = require('node:fs');
const path = require('node:path');
const vm = require('node:vm');
const assert = require('node:assert/strict');
const test = require('node:test');
const ts = require('typescript');

function fixture(version, common = []) {
  const writes = [];
  const textRange = { font: {} };
  Object.defineProperty(textRange, 'text', { get: () => 'old', set: v => writes.push(['text', v]) });
  const shape = { id: 'shape-42', type: 'Placeholder', textFrame: { textRange }, load() { return this; } };
  const slide = { id: 's1', shapes: { items: [shape], load() { return this; }, getItem(id) { assert.equal(id, 'shape-42'); return shape; } } };
  const slides = { items: [slide], load() { return this; }, getItem() { return slide; } };
  const context = { presentation: { slides }, async sync() {} };
  const [major, minor] = String(version).split('.').map(Number);
  const Office = { context: { requirements: { isSetSupported: (name, v) => {
    const [requiredMajor, requiredMinor] = v.split('.').map(Number);
    return name === 'PowerPointApi' ? major > requiredMajor || major === requiredMajor && minor >= requiredMinor : common.includes(name);
  } } } };
  const PowerPoint = { run: async fn => fn(context) };
  const file = path.resolve(__dirname, '../src/officejs/actions.ts');
  const code = ts.transpileModule(fs.readFileSync(file, 'utf8'), { compilerOptions: { module: ts.ModuleKind.CommonJS, target: ts.ScriptTarget.ES2022 } }).outputText;
  const module = { exports: {} };
  vm.runInNewContext('(function(module,exports){' + code + '\n})', { Office, PowerPoint, Uint8Array, btoa: s => Buffer.from(s, 'binary').toString('base64') })(module, module.exports);
  return { api: module.exports, writes, shape, slide };
}
test('LTSC-level runtime supports ID-based text/style editing and Common API alternatives', () => {
  const { api } = fixture(1.5, ['ImageCoercion', 'CompressedFile', 'PdfFile']);
  const actions = Array.from(api.capabilities());
  for (const name of ['read_slide', 'add_slide', 'delete_slide', 'insert_textbox', 'insert_shape', 'set_shape_text', 'set_shape_style', 'insert_picture', 'duplicate_slide', 'export_pdf']) assert.ok(actions.includes(name), name);
  for (const name of ['insert_table', 'set_slide_text', 'apply_theme', 'set_speaker_notes']) assert.ok(!actions.includes(name), name);
});
test('capabilities follow actual API support rather than a 2024 product label', () => {
  assert.ok(fixture(1.8).api.capabilities().includes('insert_table'));
  assert.ok(fixture(1.8).api.capabilities().includes('set_slide_text'));
  assert.ok(!fixture(1.4).api.capabilities().includes('insert_picture'));
  assert.deepEqual(Array.from(fixture(1.3).api.capabilities()), []);
});
test('unsupported actions stop before entering PowerPoint or touching target', async () => {
  const { api, writes } = fixture(1.5);
  const result = await api.execute('insert_table', {}, () => { throw Error('must not run'); });
  assert.equal(result.data.code, 'UNSUPPORTED_API'); assert.equal(writes.length, 0);
});
test('placeholder text is editable by exact shape ID without guessing its role', async () => {
  const { api, writes } = fixture(1.5);
  const result = await api.execute('set_shape_text', { slide: 1, shapeId: 'shape-42', text: '한국어 제목' }, async () => {});
  assert.equal(result.status, 'success'); assert.deepEqual(writes, [['text', '한국어 제목']]);
});
test('changed document prevents an edit', async () => {
  const { api, writes } = fixture(1.5);
  const result = await api.execute('set_shape_text', { slide: 1, shapeId: 'shape-42', text: 'new' }, async () => { const error = Error('changed'); error.code = 'DOCUMENT_CHANGED'; throw error; });
  assert.equal(result.data.code, 'DOCUMENT_CHANGED'); assert.equal(writes.length, 0);
});
test('style validation rejects all changes before queuing a partial update', async () => {
  const { api, writes, shape } = fixture(1.5);
  Object.defineProperty(shape, 'left', { set: v => writes.push(['left', v]) });
  const result = await api.execute('set_shape_style', { slide: 1, shapeId: 'shape-42', left: 30, width: -1 }, async () => {});
  assert.equal(result.status, 'error'); assert.equal(writes.length, 0);
});
test('an Office edit failure is marked terminal so the agent cannot duplicate it', async () => {
  const { api, shape } = fixture(1.5);
  shape.load = () => { throw Error('Fasoo/Office denied'); };
  const result = await api.execute('set_shape_text', { slide: 1, shapeId: 'shape-42', text: 'new' }, async () => {});
  assert.equal(result.data.code, 'OFFICEJS_EDIT_FAILED'); assert.match(result.summary, /denied/);
});
test('table values are read from the loaded table proxy, without querying an unloaded new proxy', async () => {
  const { api, shape } = fixture(1.8);
  shape.type = 'Table';
  let calls = 0;
  shape.getTable = () => {
    calls++; let loaded = false;
    return { load() { loaded = true; return this; }, rowCount: 1, columnCount: 1, get values() { if (!loaded) throw Error('PropertyNotLoaded'); return [['한국어']]; } };
  };
  const result = await api.execute('read_slide', { slide: 1 }, async () => {});
  assert.equal(result.status, 'success'); assert.equal(calls, 1);
  assert.deepEqual(JSON.parse(result.data.text).shapes[0].table.values, [['한국어']]);
});
test('image background is gated at 1.10, without confusing it with version 1.1', async () => {
  const old = fixture(1.5, ['ImageCoercion']);
  const unsupported = await old.api.execute('insert_picture', { slide: 1, asBackground: true, imageData: 'YWJj' }, async () => {});
  assert.equal(unsupported.data.code, 'UNSUPPORTED_API');
  const current = fixture('1.10'); let fill;
  current.slide.background = { fill: { setPictureOrTextureFill(options) { fill = options.imageBase64; } } };
  const supported = await current.api.execute('insert_picture', { slide: 1, asBackground: true, imageData: 'YWJj' }, async () => {});
  assert.equal(supported.status, 'success'); assert.equal(fill, 'YWJj');
});
