const fs = require('node:fs');
const path = require('node:path');
const vm = require('node:vm');
const assert = require('node:assert/strict');
const test = require('node:test');
const ts = require('typescript');

test('each chat request forwards the currently resolved UI language', async () => {
  let language = 'ko';
  const requests = [];
  const mocks = {
    '@/lib/api/config': { loadConnectionConfig: () => ({ baseUrl: 'https://preview.invalid' }), buildUrl: (base, suffix) => base + suffix },
    '@/lib/utils/logger': { logger: { debug() {}, warn() {}, error() {} } },
    '@/schemas/sse.schema': { sseEventSchemas: {} },
    '@/i18n': { translate: key => key, useI18nStore: { getState: () => ({ language }) } },
  };
  const file = path.resolve(__dirname, '../src/services/stream.service.ts');
  const code = ts.transpileModule(fs.readFileSync(file, 'utf8'), {
    compilerOptions: { module: ts.ModuleKind.CommonJS, target: ts.ScriptTarget.ES2022 },
  }).outputText;
  const module = { exports: {} };
  vm.runInNewContext('(function(require,module,exports){' + code + '\n})', {
    AbortController,
    fetch: async (_url, options) => {
      requests.push(JSON.parse(options.body));
      return { ok: false, status: 503, statusText: 'Test response', text: async () => '' };
    },
  }, { filename: file })(name => {
    if (!Object.hasOwn(mocks, name)) throw new Error('Unexpected dependency: ' + name);
    return mocks[name];
  }, module, module.exports);
  for (const selected of ['ko', 'en', 'es']) {
    language = selected;
    await new Promise(resolve => module.exports.streamChat('existing-session', 'Read this English slide', { onDone: resolve }));
    const request = requests[requests.length - 1];
    assert.equal(request.response_language, selected);
    assert.equal(request.message, 'Read this English slide');
  }
});
