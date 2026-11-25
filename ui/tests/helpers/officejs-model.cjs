const fs = require('node:fs');
const path = require('node:path');
const vm = require('node:vm');
const ts = require('typescript');

// Simulates Office's loaded proxies and explicit sync boundaries. getItem()
// deliberately returns a different, unloaded proxy from collection.items.
module.exports = function fixture(options = {}) {
  const version = String(options.version ?? '1.8').split('.').map(Number);
  const events = [], queued = [];
  const plainShape = (id, type = 'TextBox', text = 'text') => ({ id, type, text, name: id, left: 1, top: 1, width: 100, height: 50 });
  const models = options.slides ?? ['s1', 's2', 's3'].map(id => ({ id, shapes: [plainShape(id + '-text')] }));
  const layout = { id: 'layout', name: options.layout ?? 'Blank', shapes: options.placeholders ?? [] };
  let selection = options.selection ?? ['s1'], added = 0, closed = false;
  function shapeProxy(model) {
    const range = { load() { return this; }, font: {} };
    Object.defineProperty(range, 'text', { get: () => model.text, set: text => queued.push(() => { model.text = text; events.push(['text', model.id, text]); }) });
    const result = { ...model, textFrame: { textRange: range }, placeholderFormat: { type: model.placeholderType, load() { return this; } }, load() { return this; }, fill: { setSolidColor(color) { queued.push(() => events.push(['fill', model.id, color])); } } };
    if (model.noTextFrame || model.denied) Object.defineProperty(result, 'textFrame', { get() { const error = Error(model.denied ? 'AccessDenied' : 'No text frame'); error.code = model.denied ? 'AccessDenied' : 'InvalidArgument'; throw error; } });
    for (const key of ['left', 'top', 'width', 'height']) Object.defineProperty(result, key, { get: () => model[key], set: value => queued.push(() => { model[key] = value; events.push([key, model.id, value]); }) });
    return result;
  }
  function shapes(model) {
    let items;
    return {
      load() { queued.push(() => { items = model.shapes.map(shapeProxy); }); return this; },
      get items() { if (!items) throw Error('PropertyNotLoaded: shapes.items'); return items; },
      getItem(id) { const found = model.shapes.find(s => s.id === id); if (!found) throw Error('ShapeNotFound'); return shapeProxy(found); },
      addTextBox(text) { const item = plainShape('text-' + (++added), 'TextBox', text); queued.push(() => { model.shapes.push(item); events.push(['textbox', model.id, text]); }); return shapeProxy(item); },
      addGeometricShape(type) { const item = plainShape('shape-' + (++added), type, ''); queued.push(() => { model.shapes.push(item); events.push(['shape', model.id]); }); return shapeProxy(item); },
    };
  }
  function slideProxy(model, loaded = false) {
    const result = { shapes: shapes(model), load() { queued.push(() => { loaded = true; }); return this; }, delete() { queued.push(() => { models.splice(models.indexOf(model), 1); events.push(['delete', model.id]); }); }, moveTo(i) { queued.push(() => { models.splice(models.indexOf(model), 1); models.splice(i, 0, model); }); } };
    Object.defineProperty(result, 'id', { get() { if (!loaded) throw Error('PropertyNotLoaded: slide.id'); return model.id; } });
    return result;
  }
  function collection(getModels) {
    let items;
    return {
      load() { queued.push(() => { items = getModels().map(s => slideProxy(s, true)); }); return this; },
      get items() { if (!items) throw Error('PropertyNotLoaded: slides.items'); return items; },
      getItem(id) { const model = models.find(s => s.id === id); if (!model) throw Error('SlideNotFound'); return slideProxy(model); },
    };
  }
  const slides = collection(() => models);
  slides.add = () => queued.push(() => {
    const model = { id: 'added-' + (++added), shapes: layout.shapes.map((s, i) => ({ ...s, id: 'new-' + added + '-' + i })) };
    models.push(model); events.push(['slide', model.id]);
    if (options.concurrentAdd) models.push({ id: 'user-added', shapes: [] });
  });
  const layouts = { items: [{ id: layout.id, name: layout.name, shapes: shapes(layout) }], load() { return this; } };
  const context = {
    presentation: {
      slides,
      slideMasters: { items: [{ id: 'master', layouts }], load() { return this; } },
      getSelectedSlides: () => collection(() => selection.map(id => models.find(s => s.id === id)).filter(Boolean)),
      setSelectedSlides(ids) {
        if (options.failRestore && events.some(e => e[0] === 'picture')) throw Error('RestoreDenied');
        queued.push(() => { selection = [...ids]; events.push(['selection', ...ids]); });
      },
      insertSlidesFromBase64(_data, args) { queued.push(() => events.push(['duplicate', ...args.sourceSlideIds])); },
    },
    async sync() { while (queued.length) queued.shift()(); },
  };
  const Office = {
    AsyncResultStatus: { Succeeded: 'ok' }, FileType: { Pdf: 'pdf', Compressed: 'compressed' }, CoercionType: { Image: 'image' },
    context: {
      requirements: { isSetSupported(name, v) { if (name !== 'PowerPointApi') return true; const parts = v.split('.').map(Number); return version[0] > parts[0] || version[0] === parts[0] && version[1] >= parts[1]; } },
      document: {
        setSelectedDataAsync(_data, _args, callback) {
          const target = options.pictureTargetOverride ?? selection[0];
          events.push(['picture', target]); models.find(s => s.id === target).shapes.push(plainShape('picture-' + (++added), 'Image', ''));
          if (options.userSelectDuringPicture) selection = [options.userSelectDuringPicture];
          callback({ status: 'ok' });
        },
        getFileAsync(_type, _options, callback) {
          const bytes = options.fileBytes ?? [1, 2, 3];
          callback({ status: 'ok', value: {
            size: options.fileSize ?? bytes.length, sliceCount: 1,
            getSliceAsync(_i, done) { done({ status: 'ok', value: { data: bytes } }); },
            closeAsync(done) { closed = true; done(options.closeError ? { status: 'error', error: { message: 'CloseDenied' } } : { status: 'ok' }); },
          } });
        },
      },
    },
  };
  const PowerPoint = {
    InsertSlideFormatting: { keepSourceFormatting: 'KeepSourceFormatting' },
    GeometricShapeType: { rectangle: 'Rectangle', roundRectangle: 'RoundRectangle', ellipse: 'Ellipse', triangle: 'Triangle', rightArrow: 'RightArrow', star5: 'Star5' },
    async run(fn) { try { const result = await fn(context); await context.sync(); return result; } catch (error) { queued.length = 0; throw error; } },
  };
  const file = process.env.DNA_OFFICEJS_ACTION_SOURCE || path.resolve(__dirname, '../../src/officejs/actions.ts');
  const code = ts.transpileModule(fs.readFileSync(file, 'utf8'), { compilerOptions: { module: ts.ModuleKind.CommonJS, target: ts.ScriptTarget.ES2022 } }).outputText;
  const module = { exports: {} };
  vm.runInNewContext('(function(module,exports){' + code + '\n})', { Office, PowerPoint, Uint8Array, btoa: s => Buffer.from(s, 'binary').toString('base64') })(module, module.exports);
  return { api: module.exports, events, models, get selection() { return selection; }, get closed() { return closed; } };
};
