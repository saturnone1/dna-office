const fs = require('node:fs');
const path = require('node:path');
const vm = require('node:vm');
const test = require('node:test');
const assert = require('node:assert/strict');
test('legacy webview reports incompatibility without attempting an edit or connection', () => {
  const html = fs.readFileSync(path.resolve(__dirname, '../officejs.html'), 'utf8');
  const script = html.match(/<script nomodule>([\s\S]*?)<\/script>/)[1];
  const status = {};
  vm.runInNewContext(script, { document: { getElementById: id => { assert.equal(id, 'status'); return status; } } });
  assert.match(status.innerText, /legacy Office web engine/);
  assert.match(html, /id="connect" disabled/);
  assert.match(html, /id="disconnect" disabled/);
});
