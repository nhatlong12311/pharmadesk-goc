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
