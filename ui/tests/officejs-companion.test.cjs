const fs = require('node:fs');
const path = require('node:path');
const vm = require('node:vm');
const assert = require('node:assert/strict');
const test = require('node:test');
const ts = require('typescript');
function fixture({ token = 'a'.repeat(64), host = 'PowerPoint', conflict = false } = {}) {
  const requests = [], timers = [];
  const nodes = {};
  for (const id of ['connect', 'disconnect', 'status', 'document']) nodes['#' + id] = { textContent: '', disabled: true, events: {}, addEventListener(name, fn) { this.events[name] = fn; } };
  const Office = { HostType: { PowerPoint: 'PowerPoint' }, onReady: async () => ({ host }), context: { document: { url: 'C:/Work/한국어.pptx' }, requirements: { isSetSupported: () => true } } };
  const file = path.resolve(__dirname, '../src/officejs/companion.ts');
  const code = ts.transpileModule(fs.readFileSync(file, 'utf8'), { compilerOptions: { module: ts.ModuleKind.CommonJS, target: ts.ScriptTarget.ES2022 } }).outputText;
  const module = { exports: {} };
  vm.runInNewContext('(function(require,module,exports){' + code + '\n})', {
    document: { querySelector: key => key.startsWith('meta') ? { content: token } : nodes[key] }, Office,
    PowerPoint: { run: async fn => fn({ presentation: { id: 'presentation-1', load() {} }, async sync() {} }) },
    AbortController, setTimeout: fn => { timers.push(fn); return timers.length; }, clearTimeout() {},
    fetch: async (url, options) => {
      requests.push({ url, options });
      return { ok: !conflict, async json() { return conflict ? { error: 'Another window is already connected' } : url === '/api/connect' ? { client: 'client-1' } : { command: null }; } };
    },
  })(name => { assert.ok(['./actions', './excel-actions', './word-actions'].includes(name)); return { capabilities: () => [name === './actions' ? 'read_slide' : name === './excel-actions' ? 'read_workbook_snapshot' : 'read_document_snapshot'], execute: async () => { throw Error('Unexpected edit'); } }; }, module, module.exports);
  return { nodes, requests, timers, async flush() { for (let i = 0; i < 20; i++) await Promise.resolve(); } };
}
test('opening the actual PowerPoint pane connects using its local bootstrap token, without code entry', async () => {
  const f = fixture(); await f.flush();
  const connect = f.requests.find(r => r.url === '/api/connect');
  assert.ok(connect); assert.equal(connect.options.headers['X-DnA-Pairing'], 'a'.repeat(64));
  assert.equal(JSON.parse(connect.options.body).name, '한국어.pptx');
  assert.equal(f.requests.filter(r => r.url === '/api/connect').length, 1);
  assert.match(f.nodes['#status'].textContent, /Connected/);
  assert.ok(f.requests.every(r => !r.url.includes('aaaa')));
});
test('missing bootstrap never falls back to an unauthenticated connection', async () => {
  const f = fixture({ token: '' }); await f.flush();
  assert.equal(f.requests.length, 0); assert.match(f.nodes['#status'].textContent, /Reopen/);
});
test('an unsupported Office host never attempts automatic pairing', async () => {
  const f = fixture({ host: 'Outlook' }); await f.flush(); assert.equal(f.requests.length, 0);
});
test('automatic connection cannot take over another connected window or loop on failure', async () => {
  const f = fixture({ conflict: true }); await f.flush();
  assert.equal(f.requests.length, 1); assert.match(f.nodes['#status'].textContent, /already connected/);
  assert.equal(f.nodes['#connect'].disabled, false);
});

for (const host of ['Excel', 'Word']) test(`${host} pairs with its own action set and host identity`, async () => {
  const f = fixture({ host }); await f.flush();
  const body = JSON.parse(f.requests.find(r => r.url === '/api/connect').options.body);
  assert.equal(body.host, host.toLowerCase());
  assert.deepEqual(body.actions, [host === 'Excel' ? 'read_workbook_snapshot' : 'read_document_snapshot']);
});
