const fs = require('node:fs');
const path = require('node:path');
const vm = require('node:vm');
const assert = require('node:assert/strict');
const test = require('node:test');
const ts = require('typescript');

function fixture({ failSave = false, failLoad = false } = {}) {
  const slots = [], pending = [], requests = [];
  let index = 0, saved = 'com';
  const jsx = (type, props) => ({ type, props });
  const mocks = {
    react: {
      useState(value) { const i = index++; if (!(i in slots)) slots[i] = value; return [slots[i], value => { slots[i] = value; }]; },
      useEffect(fn, deps) { const i = index++; if (!slots[i] || deps.some((v, j) => v !== slots[i][j])) { slots[i] = deps; pending.push(fn); } },
    },
    'react/jsx-runtime': { jsx, jsxs: jsx, Fragment: 'fragment' },
    '@/i18n': { useI18nStore: fn => fn({ language: 'ko' }) },
    '@/lib/api/client': { apiClient: async (url, options) => {
      requests.push({ url, options });
      if (options?.method === 'PUT') {
        if (failSave) return { ok: false };
        assert.equal(typeof options.body, 'object');
        saved = options.body.editEngine;
      } else if (failLoad) return { ok: false };
      if (url.includes('status')) return { ok: true, data: { connected: false, listening: false, error: 'Setup required' } };
      return { ok: true, data: { ui: { editEngine: saved } } };
    } },
  };
  const module = { exports: {} };
  const file = path.resolve(__dirname, '../src/components/chat/office-engine-settings.tsx');
  const code = ts.transpileModule(fs.readFileSync(file, 'utf8'), { compilerOptions: { module: ts.ModuleKind.CommonJS, target: ts.ScriptTarget.ES2022, jsx: ts.JsxEmit.ReactJSX } }).outputText;
  vm.runInNewContext('(function(require,module,exports){' + code + '\n})', { setInterval: () => 1, clearInterval() {} })(name => { if (!mocks[name]) throw Error(name); return mocks[name]; }, module, module.exports);
  const render = () => { index = 0; const tree = module.exports.OfficeEngineSettings(); for (const effect of pending.splice(0)) effect(); return tree; };
  const flush = async () => { for (let i = 0; i < 8; i++) await Promise.resolve(); return render(); };
  render();
  return { render, flush, requests, get saved() { return saved; } };
}
function find(tree, type) {
  if (!tree || typeof tree !== 'object') return null;
  if (tree.type === type) return tree;
  const children = tree.props?.children;
  for (const child of Array.isArray(children) ? children.flat(Infinity) : [children]) { const found = find(child, type); if (found) return found; }
  return null;
}
test('COM stays the default without starting the Office.js service', async () => {
  const f = fixture(); const tree = await f.flush();
  assert.equal(find(tree, 'select').props.value, 'com');
  assert.ok(!f.requests.some(r => r.url.includes('status')));
});
test('the selected engine changes only after a successful host save', async () => {
  const f = fixture(); let tree = await f.flush();
  find(tree, 'select').props.onChange({ target: { value: 'officejs' } });
  assert.equal(find(f.render(), 'select').props.value, 'com');
  tree = await f.flush(); assert.equal(find(tree, 'select').props.value, 'officejs'); assert.equal(f.saved, 'officejs');
  await f.flush(); assert.ok(f.requests.some(r => r.url.includes('status')));
});
test('a failed engine save preserves COM in both UI and storage', async () => {
  const f = fixture({ failSave: true }); let tree = await f.flush();
  find(tree, 'select').props.onChange({ target: { value: 'officejs' } });
  tree = await f.flush(); assert.equal(find(tree, 'select').props.value, 'com'); assert.equal(f.saved, 'com');
  assert.match(JSON.stringify(tree), /설정을 저장하지 못했습니다/);
});
test('failed initial settings load disables the selector and shows an error', async () => {
  const f = fixture({ failLoad: true }); const tree = await f.flush();
  assert.equal(find(tree, 'select').props.disabled, true); assert.match(JSON.stringify(tree), /설정을 저장하지 못했습니다/);
});
