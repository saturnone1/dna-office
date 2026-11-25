const assert = require('node:assert/strict');
const test = require('node:test');
const fixture = require('./helpers/officejs-model.cjs');
const verify = async () => {};

test('default current-slide picture insertion uses a loaded slide proxy', async () => {
  const f = fixture(); const result = await f.api.execute('insert_picture', { imageData: 'YWJj' }, verify);
  assert.equal(result.status, 'success', result.summary); assert.deepEqual(f.events.filter(e => e[0] === 'picture'), [['picture', 's1']]);
});
test('default current-slide duplication uses a loaded slide ID', async () => {
  const f = fixture(); const result = await f.api.execute('duplicate_slide', {}, verify);
  assert.equal(result.status, 'success', result.summary); assert.deepEqual(f.events.filter(e => e[0] === 'duplicate'), [['duplicate', 's1']]);
});
test('invalid image dimensions never alter the user selection', async () => {
  const f = fixture(); const result = await f.api.execute('insert_picture', { slide: 2, imageData: 'YWJj', width: -1 }, verify);
  assert.equal(result.status, 'error'); assert.equal(f.events.length, 0);
});
test('picture completion preserves a selection the user changed during insertion', async () => {
  const f = fixture({ userSelectDuringPicture: 's3' });
  const result = await f.api.execute('insert_picture', { slide: 2, imageData: 'YWJj' }, verify);
  assert.equal(result.status, 'success', result.summary); assert.deepEqual(f.selection, ['s3']);
});
test('successful picture insertion followed by restore failure reports that the picture already exists', async () => {
  const f = fixture({ failRestore: true }); const result = await f.api.execute('insert_picture', { slide: 2, imageData: 'YWJj' }, verify);
  assert.equal(result.status, 'error'); assert.equal(f.events.filter(e => e[0] === 'picture').length, 1); assert.match(result.summary, /Picture was inserted.*Do not insert it again/);
});
test('missing layout placeholders are rejected before adding an empty slide', async () => {
  const f = fixture({ layout: 'Title Only', placeholders: [{ id: 'title', type: 'Placeholder', placeholderType: 'Title', text: '' }] });
  const result = await f.api.execute('add_slide', { layout: 'titleOnly', body: 'No body target' }, verify);
  assert.equal(result.status, 'error'); assert.equal(f.events.length, 0);
});
test('localized blank layout can add title text on API 1.5', async () => {
  const f = fixture({ version: '1.5', layout: '빈 화면' }); const result = await f.api.execute('add_slide', { layout: '빈 화면', title: '한국어' }, verify);
  assert.equal(result.status, 'success', result.summary); assert.equal(f.events.filter(e => e[0] === 'textbox').length, 1);
});
test('concurrent slide creation cannot redirect generated text onto the last user-created slide', async () => {
  const f = fixture({ concurrentAdd: true }); const result = await f.api.execute('add_slide', { title: 'AI title' }, verify);
  assert.equal(result.status, 'error'); assert.equal(f.events.filter(e => e[0] === 'textbox').length, 0);
});
test('file slices cannot bypass the actual 8 MB transfer limit', async () => {
  const f = fixture({ fileSize: 3, fileBytes: new Uint8Array(8 * 1024 * 1024 + 1) }); const result = await f.api.execute('export_pdf', {}, verify);
  assert.equal(result.status, 'error'); assert.match(result.summary, /8 MB/); assert.equal(f.closed, true);
});
test('a failed file close is not reported as a successful export', async () => {
  const f = fixture({ closeError: true }); const result = await f.api.execute('export_pdf', {}, verify);
  assert.equal(result.status, 'error'); assert.match(result.summary, /CloseDenied/);
});
test('large slide reads stay bounded and valid JSON on the wire', async () => {
  const f = fixture({ slides: [{ id: 's1', shapes: [{ id: 'large', name: 'large', type: 'TextBox', text: '가'.repeat(17 * 1024 * 1024) }] }] });
  const result = await f.api.execute('read_slide', { slide: 1 }, verify);
  assert.equal(result.status, 'success'); assert.ok(result.data.text.length <= 50000); assert.equal(JSON.parse(result.data.text).truncated, true);
});
test('placeholder edits revalidate the document after asynchronous placeholder reads', async () => {
  const f = fixture({ slides: [{ id: 's1', shapes: [{ id: 'title', name: 'title', type: 'Placeholder', placeholderType: 'Title', text: 'old' }] }] });
  let checks = 0;
  const result = await f.api.execute('set_slide_text', { slide: 1, title: 'new' }, async () => { if (++checks === 3) { const error = Error('changed'); error.code = 'DOCUMENT_CHANGED'; throw error; } });
  assert.equal(result.data.code, 'DOCUMENT_CHANGED'); assert.equal(f.events.length, 0);
});
test('current-slide reads include the resolved slide number and ID, so edits cannot guess another slide', async () => {
  const f = fixture({ selection: ['s3'] }); const result = await f.api.execute('read_slide', {}, verify);
  const data = JSON.parse(result.data.text); assert.equal(data.slide, 3); assert.equal(data.id, 's3');
});
test('snapshot reports the actual selected slide', async () => {
  const f = fixture({ selection: ['s3'] }); const result = await f.api.execute('read_presentation_snapshot', {}, verify);
  assert.equal(JSON.parse(result.data.text).currentSlide, 3);
});
test('a non-text placeholder does not hide readable text from the rest of the slide', async () => {
  const f = fixture({ slides: [{ id: 's1', shapes: [{ id: 'photo', type: 'Placeholder', noTextFrame: true }, { id: 'title', type: 'TextBox', text: 'Read me' }] }] });
  const result = await f.api.execute('read_slide', { slide: 1 }, verify); assert.equal(result.status, 'success', result.summary);
  const shapes = JSON.parse(result.data.text).shapes; assert.equal(shapes[0].textUnavailable, true); assert.equal(shapes[1].text, 'Read me');
});
test('text frame fallback does not mask an Office or DRM access denial', async () => {
  const f = fixture({ slides: [{ id: 's1', shapes: [{ id: 'blocked', type: 'TextBox', denied: true }] }] });
  const result = await f.api.execute('read_slide', { slide: 1 }, verify); assert.equal(result.status, 'error'); assert.match(result.summary, /AccessDenied/);
});
test('empty fill is rejected before applying other style changes', async () => {
  const f = fixture(); const result = await f.api.execute('set_shape_style', { slide: 1, shapeId: 's1-text', left: 40, fill: '' }, verify);
  assert.equal(result.status, 'error'); assert.equal(f.events.length, 0);
});
test('selection-based insertion cannot silently report success on the wrong slide', async () => {
  const f = fixture({ pictureTargetOverride: 's3' }); const result = await f.api.execute('insert_picture', { slide: 2, imageData: 'YWJj' }, verify);
  assert.equal(result.status, 'error'); assert.equal(result.data.code, 'OFFICEJS_EDIT_FAILED'); assert.match(result.summary, /placement.*could not be verified.*do not repeat/);
});
test('snapshot keeps different texts when shape IDs repeat on different slides', async () => {
  const f = fixture({ slides: [{ id: 's1', shapes: [{ id: '4', type: 'TextBox', text: 'first' }] }, { id: 's2', shapes: [{ id: '4', type: 'TextBox', text: 'second' }] }] });
  const result = await f.api.execute('read_presentation_snapshot', {}, verify); const data = JSON.parse(result.data.text);
  assert.equal(data.slides[0].shapes[0].text, 'first'); assert.equal(data.slides[1].shapes[0].text, 'second');
});
test('large presentation snapshots explicitly indicate truncation and remain valid JSON', async () => {
  const slides = Array.from({ length: 50 }, (_, i) => ({ id: 's' + (i + 1), shapes: Array.from({ length: 20 }, (_, j) => ({ id: String(j), type: 'TextBox', text: 'x'.repeat(200) })) }));
  const f = fixture({ slides }); const result = await f.api.execute('read_presentation_snapshot', {}, verify);
  assert.equal(result.status, 'success'); assert.ok(result.data.text.length <= 50000); assert.equal(JSON.parse(result.data.text).truncated, true);
});
