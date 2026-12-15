// Run with: node --test tests/frontend_async.test.cjs
// Execute the shipped UI functions with controlled network replies and debounce time.
const assert = require('node:assert/strict');
const {readFileSync} = require('node:fs');
const path = require('node:path');
const test = require('node:test');
const vm = require('node:vm');

const html = readFileSync(path.join(__dirname, '..', 'ui', 'index.html'), 'utf8');
function section(start, end) {
  const from = html.indexOf(start), to = html.indexOf(end, from);
  assert.ok(from >= 0 && to > from, 'UI function boundaries must exist');
  return html.slice(from, to);
}

class Element {
  constructor() {
    this.attributes = new Map();
    this.listeners = new Map();
    this.style = {};
    this.dataset = {};
    this.value = '';
    this.content = '';
    this.inputs = [];
  }
  set innerHTML(value) { this.content = value; }
  get innerHTML() { return this.content; }
  set textContent(value) { this.content = value; }
  get textContent() { return this.content; }
  setAttribute(name, value) { this.attributes.set(name, value); }
  removeAttribute(name) { this.attributes.delete(name); }
  getAttribute(name) { return this.attributes.get(name); }
  replaceChildren() { this.content = ''; }
  querySelector() { return null; }
  querySelectorAll() { return this.inputs; }
  addEventListener(name, callback) { this.listeners.set(name, callback); }
  input(value) {
    this.value = value;
    this.listeners.get('input')({target: this});
  }
}

function environment(extra = {}) {
  const elements = new Map(), requests = [], notices = [];
  const $ = id => {
    if (!elements.has(id)) elements.set(id, new Element());
    return elements.get(id);
  };
  const request = (url, body) => new Promise((resolve, reject) => {
    requests.push({url, body: body && JSON.parse(JSON.stringify(body)), resolve, reject});
  });
  const context = vm.createContext({$, api: request, post: request,
    toast: message => notices.push(message), ...extra});
  return {context, $, requests, notices};
}

function modules() {
  let forms = 0;
  const env = environment({ABC: {loaded: false}, TTT: {loaded: false}, ADR: {loaded: false},
    renderStats() {}, renderWatch() {}, abcHist: async () => {}, tttShowRules() {},
    adrBlank: () => ({patient: ''}), adrForm: () => forms++, adrDrafts: async () => {}});
  vm.runInContext([
    section('function initModuleOnce(', 'function pnum('),
    section('function abcInit(', 'function renderStats('),
    section('function tttInit(', 'function tttShowRules('),
    section('function adrInit(', 'async function adrDrafts('),
  ].join('\n'), env.context);
  return {...env, formCount: () => forms};
}

function tdm() {
  let nextTimer = 0;
  const timers = new Map();
  const env = environment({
    TDM: {mode: 'v-emp', vals: {}, timer: null, seq: 0},
    TM: {
      'v-emp': {url: '/api/tdm/vanco/empiric', f: [{k: 'weight', l: 'Cân nặng', d: 70}],
        render: (reply, values) => reply.marker + ': ' + values.weight},
      'a-ref': {ref: true},
    },
    escapeHtml: value => String(value), refHtml: () => 'Mục tiêu TDM',
    setTimeout(callback, delay) { const id = ++nextTimer; timers.set(id, {callback, delay}); return id; },
    clearTimeout(id) { timers.delete(id); },
  });
  const weight = new Element();
  weight.dataset.k = 'weight';
  weight.tagName = 'INPUT';
  env.$('tdmForm').inputs = [weight];
  vm.runInContext(section('function tdmForm(', '// ---------- ket qua: Vancomycin khoi dau'), env.context);
  env.context.tdmForm();
  return {...env, weight, timers, fireDebounce() {
    assert.equal(timers.size, 1);
    const [id, timer] = timers.entries().next().value;
    assert.equal(timer.delay, 320);
    timers.delete(id);
    return timer.callback();
  }};
}

test('inline scripts parse without syntax errors', () => {
  let count = 0;
  for (const match of html.matchAll(/<script>([\s\S]*?)<\/script>/g)) {
    new vm.Script(match[1]);
    count++;
  }
  assert.ok(count > 0);
});

test('rapid revisits share one initial load for ABC, TTT and ADR', async () => {
  for (const name of ['abc', 'ttt', 'adr']) {
    const {context, $, requests, notices, formCount} = modules();
    const initialize = context[name + 'Init'];
    const state = context[name.toUpperCase()];
    const first = initialize(), revisit = initialize();
    assert.equal(first, revisit);
    assert.equal($(name + 'Main').getAttribute('aria-busy'), 'true');
    await Promise.resolve();
    assert.equal(requests.length, 1);
    assert.equal(requests[0].url, '/api/' + name + '/state');
    requests[0].resolve({fields: [], watch: [], month: 12, year: 2026, template: true,
      defaults: {}, today: '08/12/2026', font: true});
    await Promise.all([first, revisit]);
    assert.equal(state.loaded, true);
    assert.equal(state.loading, null);
    assert.equal($(name + 'Main').getAttribute('aria-busy'), undefined);
    assert.equal(notices.length, 0);
    if (name === 'adr') {
      state.d.patient = 'Bản nháp đang nhập';
      await initialize();
      assert.equal(state.d.patient, 'Bản nháp đang nhập');
      assert.equal(formCount(), 1);
    }
    await initialize();
    assert.equal(requests.length, 1);
  }
});

test('a failed module load releases busy state and can be retried', async () => {
  const {context, $, requests, notices, formCount} = modules();
  const failed = context.adrInit();
  await Promise.resolve();
  requests[0].reject(new Error('Disconnected'));
  await failed;
  assert.equal(context.ADR.loaded, false);
  assert.equal(context.ADR.loading, null);
  assert.equal($('adrMain').getAttribute('aria-busy'), undefined);
  assert.equal(formCount(), 0);
  assert.equal(notices.length, 1);
  const retry = context.adrInit();
  await Promise.resolve();
  assert.equal(requests.length, 2);
  requests[1].resolve({defaults: {}, today: '08/12/2026', template: true, font: true});
  await retry;
  assert.equal(context.ADR.loaded, true);
  assert.equal(formCount(), 1);
});

test('API error JSON preserves each module state and permits a fresh load', async () => {
  for (const name of ['abc', 'ttt', 'adr']) {
    const {context, $, requests, notices, formCount} = modules();
    const initialize = context[name + 'Init'];
    const state = context[name.toUpperCase()];
    const original = {...state};
    const failed = initialize();
    await Promise.resolve();
    requests[0].resolve({ok: false, msg: 'Không đọc được cấu hình'});
    await failed;
    const {loading, ...afterFailure} = state;
    assert.deepEqual(afterFailure, original);
    assert.equal(loading, null);
    assert.equal($(name + 'Main').getAttribute('aria-busy'), undefined);
    assert.equal(formCount(), 0);
    assert.equal(notices.length, 1);

    const retry = initialize();
    await Promise.resolve();
    assert.equal(requests.length, 2);
    requests[1].resolve({fields: [], watch: [], month: 12, year: 2026, template: true,
      defaults: {}, today: '08/12/2026', font: true});
    await retry;
    assert.equal(state.loaded, true);
    assert.equal(state.loading, null);
    assert.equal(formCount(), name === 'adr' ? 1 : 0);
  }
});

test('TDM rejects an old response arriving inside the input debounce window', async () => {
  const env = tdm(), {$, requests, context, weight} = env;
  const first = context.tdmCalc();
  weight.input('71');
  requests[0].resolve({ok: true, marker: 'Kết quả cũ'});
  await first;
  assert.equal($('tdmOut').textContent, 'Đang tính theo số liệu mới…');
  assert.equal($('tdmOut').getAttribute('aria-busy'), 'true');
  assert.equal(requests.length, 1);
  const latest = env.fireDebounce();
  assert.equal(requests[1].body.weight, '71');
  requests[1].resolve({ok: true, marker: 'Kết quả mới'});
  await latest;
  assert.equal($('tdmOut').innerHTML, 'Kết quả mới: 71');
  assert.equal($('tdmOut').getAttribute('aria-busy'), undefined);
});

test('TDM clears displayed values immediately and ignores reordered responses', async () => {
  const env = tdm(), {$, requests, context, weight} = env;
  const initial = context.tdmCalc();
  requests[0].resolve({ok: true, marker: 'Ban đầu'});
  await initial;
  $('v2r1').innerHTML = 'Số liệu cũ';
  $('v2r2').innerHTML = 'Phác đồ cũ';
  weight.input('72');
  assert.equal($('tdmOut').textContent, 'Đang tính theo số liệu mới…');
  assert.equal($('v2r1').innerHTML, '');
  assert.equal($('v2r2').innerHTML, '');
  const older = env.fireDebounce();
  weight.input('73');
  const newer = env.fireDebounce();
  requests[2].resolve({ok: true, marker: 'Mới nhất'});
  await newer;
  requests[1].resolve({ok: true, marker: 'Đến muộn'});
  await older;
  assert.equal($('tdmOut').innerHTML, 'Mới nhất: 73');
  assert.equal($('tdmOut').getAttribute('aria-busy'), undefined);
});

test('typing several values within one debounce interval sends only the latest input', async () => {
  const env = tdm();
  env.weight.input('7');
  env.weight.input('70');
  env.weight.input('75');
  assert.equal(env.requests.length, 0);
  assert.equal(env.timers.size, 1);
  const latest = env.fireDebounce();
  assert.equal(env.requests.length, 1);
  assert.equal(env.requests[0].body.weight, '75');
  env.requests[0].resolve({ok: true, marker: 'Kết quả'});
  await latest;
  assert.equal(env.$('tdmOut').innerHTML, 'Kết quả: 75');
});

test('switching to TDM reference view invalidates an in-flight calculation', async () => {
  const env = tdm();
  const old = env.context.tdmCalc();
  env.context.TDM.mode = 'a-ref';
  await env.context.tdmCalc();
  env.requests[0].resolve({ok: false, msg: 'Lỗi từ số liệu cũ'});
  await old;
  assert.equal(env.$('tdmOut').innerHTML, 'Mục tiêu TDM');
  assert.equal(env.$('tdmOut').getAttribute('aria-busy'), undefined);
});

function interactions() {
  const env = environment({FormData, escapeHtml: String, f: String});
  const {context, $} = env;
  context.fetch = async (url, {body}) => {
    const result = await context.api(url, Object.fromEntries(body));
    return {json: async () => result};
  };
  vm.runInContext([
    section('function initModuleOnce(', 'function pnum('),
    section('const TTT=', '// ================= TDM'),
  ].join('\n'), context);
  $('tttFile').files = ['source.xlsx'];
  $('tttM').value = '5';
  $('tttY').value = '2026';
  return env;
}

test('interaction previews honor the latest options and manual reporting period', async () => {
  const {context, $, requests} = interactions();
  $('tttOut').innerHTML = 'old.docx';
  const first = context.tttInspect();
  assert.equal($('tttOut').innerHTML, '');
  $('tttDmy').checked = true;
  const second = context.tttInspect();
  assert.equal($('tttGo').disabled, true);
  assert.equal(requests[1].body.dmy, '1');
  assert.equal(requests[1].body.by_name, '0');
  $('tttM').value = '2';
  context.tttPeriodChanged();
  requests[1].resolve({ok: true, sheet: 'Latest', events: 3, month: 7, year: 2025});
  await second;
  requests[0].resolve({ok: false, msg: 'Stale'});
  await first;
  assert.equal($('tttM').value, '2');
  assert.equal($('tttY').value, '2026');
  assert.match($('tttInfo').innerHTML, /Latest/);
  assert.equal($('tttGo').disabled, false);
});

test('changing a reporting period discards a late Word report', async () => {
  const {context, $, requests} = interactions();
  const run = context.tttRun();
  assert.equal($('tttSql').disabled, true);
  $('tttY').value = '2027';
  context.tttPeriodChanged();
  requests[0].resolve({ok: true, name: 'old.docx', summary: {pairs: []}});
  await run;
  assert.equal($('tttOut').innerHTML, '');
  assert.equal($('tttGo').disabled, false);
  assert.equal($('tttSql').disabled, false);
});

test('replacing SQL rules refreshes the current prescription file without resetting the month', async () => {
  const {context, $, requests} = interactions();
  $('tttSql').files = ['rules.sql'];
  context.tttPeriodChanged();
  const upload = context.tttRulesUpload();
  $('tttByName').checked = true;
  await context.tttInspect();
  assert.equal($('tttGo').disabled, true);
  assert.equal(requests[0].url, '/api/ttt/rules');
  requests[0].resolve({ok: true, pairs: 4, drugs: 2});
  await new Promise(setImmediate);
  assert.equal(requests[1].url, '/api/ttt/state');
  requests[1].resolve({month: 3, year: 2026, template: true, rules: {pairs: 4, drugs: 2}});
  await new Promise(setImmediate);
  assert.equal(requests[2].url, '/api/ttt/inspect');
  assert.equal(requests[2].body.by_name, '1');
  requests[2].resolve({ok: true, sheet: 'Current', events: 2, month: 8, year: 2025});
  await upload;
  assert.equal($('tttM').value, '5');
  assert.equal($('tttY').value, '2026');
  assert.match($('tttInfo').innerHTML, /Current/);
  assert.equal($('tttGo').disabled, false);
});

function adrHarness() {
  const requests = [];
  const request = () => new Promise((resolve, reject) => requests.push({resolve, reject}));
  const help = {textContent: 'Help'};
  const out = {
    firstElementChild: help,
    set textContent(text) { this.firstElementChild = null; this.content = text; },
    set innerHTML(html) { this.firstElementChild = {}; this.content = html; },
    replaceChildren(node) { this.firstElementChild = node; this.content = node.textContent; },
    setAttribute() {}, removeAttribute() {},
    querySelectorAll: () => [], querySelector: () => ({}),
    getClientRects: () => [], // Hidden ADR tab must never scroll the current view.
  };
  const go = {textContent: 'Generate'}, select = {value: 'draft'};
  const elements = {adrOut: out, adrGo: go, adrDraftSel: select, adrForm: {querySelectorAll: () => []}};
  const ctx = vm.createContext({$: id => elements[id], escapeHtml: String, toast() {},
    api: request, post: request, confirm: () => true});
  vm.runInContext(section('const ADR=', 'let offeredVersion') + '\nADR.d=adrBlank();', ctx);
  return {ctx, requests, out, go, select};
}
const adrSuccess = {ok: true, pdf: 'original.pdf', docx: 'original.docx'};

test('editing an ADR field or changing a choice clears both downloads and preview', async () => {
  const {ctx, requests, out} = adrHarness();
  for (const [field, value] of [['ten_bn', 'test'], ['gioi', 'F'], ['muc_do', ['3']]]) {
    const pending = ctx.adrRun();
    requests.shift().resolve(adrSuccess);
    await pending;
    assert.match(out.content, /original\.pdf/);
    ctx.aset(field, value);
    assert.equal(out.content, 'Help');
  }
});

test('a delayed ADR report cannot replace a newer edit, opened draft or blank form', async () => {
  const {ctx, requests, out, go} = adrHarness();
  for (const action of ['edit', 'draft', 'new']) {
    const pending = ctx.adrRun();
    await ctx.adrRun();
    assert.equal(requests.length, 1);
    const report = requests.shift();
    if (action === 'edit') ctx.aset('thuoc.0.ten', 'changed');
    if (action === 'draft') {
      const loading = ctx.adrLoad();
      requests.shift().resolve({ok: true, data: {ten_bn: 'from draft'}});
      await loading;
      assert.equal(ctx.aget('ten_bn'), 'from draft');
    }
    if (action === 'new') ctx.adrNew();
    report.resolve(adrSuccess);
    await pending;
    assert.equal(out.content, 'Help');
    assert.equal(go.disabled, false);
    assert.equal(go.textContent, 'Generate');
  }
});

test('an ADR draft arriving late cannot overwrite a different draft or a local edit', async () => {
  const {ctx, requests, select} = adrHarness();
  const first = ctx.adrLoad();
  select.value = 'other';
  const second = ctx.adrLoad();
  requests[1].resolve({ok: true, data: {ten_bn: 'latest'}});
  await second;
  requests[0].resolve({ok: true, data: {ten_bn: 'older'}});
  await first;
  assert.equal(ctx.aget('ten_bn'), 'latest');
  const pending = ctx.adrLoad();
  ctx.aset('ten_bn', 'edited');
  requests[2].resolve({ok: true, data: {ten_bn: 'older'}});
  await pending;
  assert.equal(ctx.aget('ten_bn'), 'edited');
});
