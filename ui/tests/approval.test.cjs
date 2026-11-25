const fs = require('node:fs');
const path = require('node:path');
const vm = require('node:vm');
const assert = require('node:assert/strict');
const test = require('node:test');
const ts = require('typescript');
const root = path.resolve(__dirname, '..');
function load(relative, mocks) {
  const file = path.join(root, relative);
  const code = ts.transpileModule(fs.readFileSync(file, 'utf8'), {
    compilerOptions: { module: ts.ModuleKind.CommonJS, target: ts.ScriptTarget.ES2022, jsx: ts.JsxEmit.ReactJSX },
  }).outputText;
  const module = { exports: {} };
  vm.runInThisContext('(function(require,module,exports){' + code + '\n})', { filename: file })(
    name => Object.hasOwn(mocks, name) ? mocks[name] : require(name), module, module.exports);
  return module.exports;
}
function fixture() {
  const storeModule = load('src/store/chat.store.ts', {
    '@/lib/utils/logger': { logger: { debug() {}, warn() {}, error() {} } },
    '@/lib/attachments': { partsToDisplay: () => [] },
  });
  const store = storeModule.useChatStore;
  const hook = selector => selector(store.getState());
  hook.getState = store.getState;
  let resolveRequest, rejectRequest;
  const jsx = (type, props) => ({ type, props });
  const { ApprovalCard } = load('src/components/chat/approval-card.tsx', {
    react: { memo: x => x, useState: x => [x, () => {}] },
    'react/jsx-runtime': { jsx, jsxs: jsx },
    '@/components/ui/button': { Button: 'button' },
    '@/store/chat.store': { useChatStore: hook, selectPendingApproval: storeModule.selectPendingApproval },
    '@/services/session.service': { sendToolApproval: () => new Promise((resolve, reject) => { resolveRequest = resolve; rejectRequest = reject; }) },
    '@/i18n': { useT: () => key => key },
  });
  function button(node) {
    if (!node || typeof node !== 'object') return null;
    if (node.type === 'button') return node;
    for (const child of [].concat(node.props?.children || [])) { const found = button(child); if (found) return found; }
    return null;
  }
  const pending = { callId: 'a', toolName: 'write_range', args: {} };
  store.getState().setSession('session-a');
  store.getState().setPendingApproval(pending);
  button(ApprovalCard()).props.onClick();
  return { store, pending, resolve: value => resolveRequest(value), reject: () => rejectRequest(new Error('offline')) };
}
const tick = () => new Promise(resolve => setImmediate(resolve));
test('failed approval remains available for retry', async () => {
  const f = fixture(); f.resolve(false); await tick();
  assert.equal(f.store.getState().pendingApproval, f.pending);
});
test('transport exception preserves approval', async () => {
  const f = fixture(); f.reject(); await tick();
  assert.equal(f.store.getState().pendingApproval, f.pending);
});
test('late response cannot remove the next approval', async () => {
  const f = fixture();
  const next = { callId: 'b', toolName: 'delete_slide', args: {} };
  f.store.getState().setPendingApproval(next); f.resolve(true); await tick();
  assert.equal(f.store.getState().pendingApproval, next);
});
test('late response cannot remove another session approval', async () => {
  const f = fixture();
  f.store.getState().setSession('session-b');
  f.store.getState().setPendingApproval(f.pending); f.resolve(true); await tick();
  assert.equal(f.store.getState().pendingApproval, f.pending);
});
test('successful response removes its own approval', async () => {
  const f = fixture(); f.resolve(true); await tick();
  assert.equal(f.store.getState().pendingApproval, null);
});
