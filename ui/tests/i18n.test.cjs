const fs = require('node:fs');
const path = require('node:path');
const vm = require('node:vm');
const assert = require('node:assert/strict');
const test = require('node:test');
const ts = require('typescript');
const root = path.resolve(__dirname, '..');

function fixture(browserLanguage = 'ko-KR', savedLanguage = '', saveResult = true) {
  const cache = new Map();
  const document = { documentElement: { lang: '' } };
  const writes = [];
  const mocks = {
    '@/lib/api': { apiClient: async (_path, options) => {
      if (options?.method === 'PUT') {
        writes.push(options.body);
        if (saveResult instanceof Error) throw saveResult;
        if (!await saveResult) return { ok: false };
        savedLanguage = options.body.language;
      }
      return { ok: true, data: { ui: { language: savedLanguage } } };
    } },
    '@/lib/utils/logger': { logger: { warn() {} } },
  };
  function load(file) {
    if (cache.has(file)) return cache.get(file).exports;
    const module = { exports: {} };
    cache.set(file, module);
    const code = ts.transpileModule(fs.readFileSync(file, 'utf8'), {
      compilerOptions: { module: ts.ModuleKind.CommonJS, target: ts.ScriptTarget.ES2022 },
    }).outputText;
    const requireLocal = name => {
      if (Object.hasOwn(mocks, name)) return mocks[name];
      if (name.startsWith('.')) {
        const target = path.resolve(path.dirname(file), name);
        return load(fs.existsSync(target + '.ts') ? target + '.ts' : path.join(target, 'index.ts'));
      }
      return require(name);
    };
    vm.runInNewContext('(function(require,module,exports){' + code + '\n})',
      { navigator: { language: browserLanguage }, document }, { filename: file })(requireLocal, module, module.exports);
    return module.exports;
  }
  const i18n = load(path.join(root, 'src/i18n/index.ts'));
  return { i18n, load, document, writes };
}
test('Korean browser locales select Korean automatically', () => {
  for (const locale of ['ko-KR', 'ko', 'KO_kr']) {
    assert.equal(fixture(locale).i18n.useI18nStore.getState().language, 'ko');
  }
  assert.equal(fixture('ja-JP').i18n.useI18nStore.getState().language, 'en');
});
test('Korean dictionary covers every UI key and preserves placeholders', () => {
  const f = fixture();
  const source = Object.assign({}, ...['common', 'settings', 'messages', 'shell', 'system'].map(area =>
    f.load(path.join(root, 'src/i18n/messages', area + '.ts'))[area].en));
  const ko = f.load(path.join(root, 'src/i18n/messages/ko.ts')).ko;
  assert.equal(Object.keys(ko).sort().join('|'), Object.keys(source).sort().join('|'));
  for (const key of Object.keys(source)) {
    assert.ok(ko[key].trim(), key);
    const vars = text => (text.match(/\{\w+\}/g) || []).sort().join('|');
    assert.equal(vars(ko[key]), vars(source[key]), key);
  }
});
test('explicit Korean language survives loading and saving', async () => {
  const f = fixture('en-US', 'ko');
  await f.i18n.useI18nStore.getState().load();
  assert.equal(f.i18n.useI18nStore.getState().preference, 'ko');
  assert.equal(f.document.documentElement.lang, 'ko');
  await f.i18n.useI18nStore.getState().setPreference('ko');
  assert.equal(f.writes[0].language, 'ko');
  assert.equal(f.i18n.translate('messages.approval.allowAll'), '이번 작업 모두 승인');
  assert.equal(f.i18n.translate('settings.confirmChanges.always'), '항상 승인');
  assert.equal(f.i18n.translate('messages.time.minutesAgo', { count: 3 }), '3분 전');
});
test('failed save preserves the displayed and saved language', async () => {
  const f = fixture('en-US', 'en', false);
  await f.i18n.useI18nStore.getState().load();
  assert.equal(await f.i18n.useI18nStore.getState().setPreference('ko'), false);
  assert.equal(f.i18n.useI18nStore.getState().language, 'en');
  assert.equal(f.i18n.useI18nStore.getState().preference, 'en');
  assert.equal(f.document.documentElement.lang, 'en');
  await f.i18n.useI18nStore.getState().load();
  assert.equal(f.i18n.useI18nStore.getState().language, 'en');
});
test('transport exception leaves the current language unchanged', async () => {
  const f = fixture('en-US', 'en', new Error('offline'));
  await f.i18n.useI18nStore.getState().load();
  await assert.rejects(f.i18n.useI18nStore.getState().setPreference('ko'), /offline/);
  assert.equal(f.i18n.useI18nStore.getState().language, 'en');
  assert.equal(f.document.documentElement.lang, 'en');
});
test('language changes only after persistence completes', async () => {
  let complete;
  const f = fixture('en-US', 'en', new Promise(resolve => { complete = resolve; }));
  await f.i18n.useI18nStore.getState().load();
  const pending = f.i18n.useI18nStore.getState().setPreference('ko');
  assert.equal(f.i18n.useI18nStore.getState().language, 'en');
  assert.equal(f.document.documentElement.lang, 'en');
  complete(true);
  assert.equal(await pending, true);
  assert.equal(f.i18n.useI18nStore.getState().language, 'ko');
  assert.equal(f.document.documentElement.lang, 'ko');
});
