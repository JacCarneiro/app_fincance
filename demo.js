/* Modo demonstração: executa o Code.gs REAL no navegador, com serviços do Google simulados em memória.
   Os dados são fictícios e somem ao recarregar a página. */
(function () {
'use strict';
class Range {
  constructor(sh, r, c, nr, nc) { Object.assign(this, { sh, r, c, nr, nc }); }
  setValues(v) { for (let i = 0; i < v.length; i++) { const row = (this.sh.rows[this.r - 1 + i] = this.sh.rows[this.r - 1 + i] || []); for (let j = 0; j < v[i].length; j++) row[this.c - 1 + j] = v[i][j]; } return this; }
  setNumberFormat() { return this; }
  setFontWeight() { return this; }
}
class Sheet {
  constructor(name) { this.name = name; this.rows = []; }
  getRange(r, c, nr, nc) { return new Range(this, r, c, nr, nc); }
  getDataRange() { const rows = this.rows; return { getValues: () => rows.map((r) => r.slice()) }; }
  getName() { return this.name; }
  getLastRow() { return this.rows.length; }
  getMaxRows() { return Math.max(1000, this.rows.length); }
  insertRowsAfter() {}
  setFrozenRows() {}
  deleteRow(n) { this.rows.splice(n - 1, 1); }
}
class Spreadsheet {
  constructor() { this.sheets = { Sheet1: new Sheet('Sheet1') }; }
  insertSheet(n) { return (this.sheets[n] = new Sheet(n)); }
  getSheetByName(n) { return this.sheets[n] || null; }
  getSheets() { return Object.values(this.sheets); }
  deleteSheet(s) { delete this.sheets[s.name]; }
  getId() { return 'DEMO'; }
  getUrl() { return ''; }
}
const resp = (code, json) => ({ getResponseCode: () => code, getContentText: () => JSON.stringify(json) });
function hashBytes(s) { // não criptográfico — só para o modo demo
  let h1 = 0xdeadbeef, h2 = 0x41c6ce57;
  for (let i = 0; i < s.length; i++) { const c = s.charCodeAt(i); h1 = Math.imul(h1 ^ c, 2654435761); h2 = Math.imul(h2 ^ c, 1597334677); }
  h1 = Math.imul(h1 ^ (h1 >>> 16), 2246822507) ^ Math.imul(h2 ^ (h2 >>> 13), 3266489909);
  h2 = Math.imul(h2 ^ (h2 >>> 16), 2246822507) ^ Math.imul(h1 ^ (h1 >>> 13), 3266489909);
  return [h1 >>> 24, (h1 >>> 16) & 255, (h1 >>> 8) & 255, h1 & 255, h2 >>> 24, (h2 >>> 16) & 255, (h2 >>> 8) & 255, h2 & 255];
}
const DEMO_USER = 'demo@caixa.app';
let syncN = 0;
function iso(daysAgo) { const d = new Date(Date.now() - daysAgo * 864e5); d.setUTCHours(15, 0, 0, 0); return d.toISOString(); }
function fetchMock(url, opt) {
  if (url.indexOf('https://oauth2.googleapis.com/tokeninfo') === 0) {
    return resp(200, { aud: 'demo', email: DEMO_USER, email_verified: 'true', exp: String(Math.floor(Date.now() / 1000) + 31536000), name: 'Você (demo)' });
  }
  if (url === 'https://api.pluggy.ai/auth') return resp(200, { apiKey: 'DEMO-KEY' });
  if (url.indexOf('https://api.pluggy.ai/accounts?itemId=') === 0) {
    return resp(200, { results: [
      { id: 'acc-bank', type: 'BANK', subtype: 'CHECKING_ACCOUNT', name: 'Conta Nubank', balance: 2840.37 },
      { id: 'acc-card', type: 'CREDIT', subtype: 'CREDIT_CARD', name: 'Cartão Nubank', balance: 868.3, creditData: { creditLimit: 6000 } }
    ] });
  }
  if (url.indexOf('https://api.pluggy.ai/v2/transactions') === 0) {
    const acc = new URL(url).searchParams.get('accountId');
    const list = acc === 'acc-bank'
      ? [{ id: 'p1', date: iso(2), amount: 54.9, description: 'IFOOD *RESTAURANTE', type: 'DEBIT', status: 'POSTED' }, { id: 'p2', date: iso(3), amount: 23.4, description: 'UBER *TRIP', type: 'DEBIT', status: 'POSTED' }, { id: 'p3', date: iso(5), amount: 4200, description: 'SALARIO EMPRESA LTDA', type: 'CREDIT', status: 'POSTED' }]
      : [{ id: 'p4', date: iso(1), amount: 55.9, description: 'NETFLIX.COM', type: 'DEBIT', status: 'POSTED' }, { id: 'p5', date: iso(4), amount: 312.4, description: 'SUPERMERCADO BOM PRECO', type: 'DEBIT', status: 'POSTED' }, { id: 'p6', date: iso(6), amount: -1200, description: 'PAGAMENTO DE FATURA', type: 'CREDIT', status: 'POSTED' }];
    if (acc === 'acc-bank' && syncN > 0) for (let i = 1; i <= syncN; i++) list.push({ id: 'n' + i, date: iso(0), amount: 18.5 + i, description: 'PADARIA PAO QUENTE', type: 'DEBIT', status: 'POSTED' });
    return resp(200, { results: list, next: null });
  }
  throw new Error('URL não simulada: ' + url);
}

function build(src) {
  const store = {}, cache = {}, ss = new Spreadsheet();
  const stubs = {
    ScriptApp: { getProjectTriggers: () => [], deleteTrigger() {}, newTrigger: () => ({ timeBased() { return this; }, everyDays() { return this; }, atHour() { return this; }, inTimezone() { return this; }, create() {} }) },
    PropertiesService: { getScriptProperties: () => ({ getProperty: (k) => (k in store ? store[k] : null), setProperty: (k, v) => { store[k] = v; }, deleteProperty: (k) => { delete store[k]; } }) },
    CacheService: { getScriptCache: () => ({ get: (k) => (k in cache ? cache[k] : null), put: (k, v) => { cache[k] = v; } }) },
    LockService: { getScriptLock: () => ({ waitLock() {}, releaseLock() {} }) },
    ContentService: { MimeType: { JSON: 'json' }, createTextOutput: (s) => ({ s, setMimeType() { return this; }, getContent() { return this.s; } }) },
    SpreadsheetApp: { create: () => ss, openById: () => ss },
    Utilities: {
      getUuid: () => (crypto.randomUUID ? crypto.randomUUID() : 'xxxxxxxx-xxxx-4xxx-yxxx-xxxxxxxxxxxx'.replace(/[xy]/g, (c) => ((Math.random() * 16) | 0).toString(16))),
      formatDate: (d, tz, f) => {
        const p = Object.fromEntries(new Intl.DateTimeFormat('en-CA', { timeZone: tz, hourCycle: 'h23', year: 'numeric', month: '2-digit', day: '2-digit', hour: '2-digit', minute: '2-digit', second: '2-digit' }).formatToParts(d).map((x) => [x.type, x.value]));
        return f === 'yyyy-MM-dd' ? p.year + '-' + p.month + '-' + p.day : p.year + '-' + p.month + '-' + p.day + 'T' + p.hour + ':' + p.minute + ':' + p.second;
      },
      computeDigest: (a, s) => hashBytes(String(s)),
      base64EncodeWebSafe: (b) => btoa(String.fromCharCode.apply(null, b)).replace(/\+/g, '-').replace(/\//g, '_'),
      DigestAlgorithm: { SHA_256: 'sha256' }
    },
    UrlFetchApp: { fetch: fetchMock }
  };
  const names = Object.keys(stubs);
  const fn = new Function(...names, src + '\n;return { doPost, setup, append_, TABS };');
  const api = fn(...names.map((n) => stubs[n]));
  store.GOOGLE_CLIENT_ID = 'demo';
  return Object.assign({ store, ss }, api);
}

function seed(B) {
  const call = (action, p) => { const o = JSON.parse(B.doPost({ postData: { contents: JSON.stringify({ token: 'demo', action, p }) } }).getContent()); if (!o.ok) throw new Error(action + ': ' + o.error); return o.data; };
  B.setup();
  call('me', {});
  const g = call('groupCreate', { nome: 'Casa Demo' }), gid = g.id;
  const cats = call('categoriesList', { grupo: gid }), cid = (n) => cats.filter((c) => c.nome === n)[0].id;
  const acc = (nome, tipo, saldo_inicial, limite) => call('accountSave', { grupo: gid, conta: { nome, tipo, saldo_inicial, limite } }).id;
  const cc = acc('Conta corrente', 'corrente', 1800), pp = acc('Poupança', 'poupanca', 5200), cash = acc('Dinheiro', 'dinheiro', 150), card = acc('Cartão Visa', 'cartao', 0, 5000);
  // segundo membro (fictício), para mostrar "gasto por pessoa" e a lista de pessoas
  const now = '2026-01-01T00:00:00';
  B.append_('Usuarios', { email: 'rafa@demo.app', nome: 'Rafael (demo)', foto: '', criado_em: now });
  B.append_('Membros', { grupo_id: gid, email: 'rafa@demo.app', papel: 'editor', entrou_em: now });
  const today = new Date(), ym = (k) => { const d = new Date(today.getFullYear(), today.getMonth() - k, 1); return d.getFullYear() + '-' + String(d.getMonth() + 1).padStart(2, '0'); };
  const dia = (k, d) => { if (k === 0) d = Math.min(d, today.getDate()); return ym(k) + '-' + String(d).padStart(2, '0'); };
  const T = (k, d, descricao, valor, tipo, cat, conta, extra) => call('txSave', { grupo: gid, tx: Object.assign({ data: dia(k, d), descricao, valor, tipo, categoria_id: cat ? cid(cat) : '', conta_id: conta, pago: true }, extra || {}) });
  for (let k = 5; k >= 0; k--) {
    T(k, 5, 'Salário', 6800 + (k % 3) * 150, 'receita', 'Renda', cc);
    if (k % 2 === 0) T(k, 18, 'Freelance', 900 + k * 40, 'receita', 'Renda extra', cc);
    T(k, 6, 'Aluguel', 1850, 'despesa', 'Moradia', cc);
    T(k, 8, 'Condomínio', 420, 'despesa', 'Moradia', cc);
    T(k, 9, 'Internet', 119.9, 'despesa', 'Moradia', cc);
    T(k, 4, 'Supermercado', 520 + k * 17, 'despesa', 'Alimentação', card);
    T(k, 14, 'Feira e padaria', 180 + k * 9, 'despesa', 'Alimentação', cash);
    T(k, 20, 'Restaurante', 140 + k * 12, 'despesa', 'Alimentação', card);
    T(k, 10, 'Combustível', 260 + (k % 3) * 20, 'despesa', 'Transporte', card);
    T(k, 12, 'Streaming', 55.9, 'despesa', 'Lazer', card);
    T(k, 22, 'Cinema e passeios', 120 + k * 8, 'despesa', 'Lazer', card);
    T(k, 16, 'Farmácia', 85 + k * 5, 'despesa', 'Saúde', cc);
  }
  T(0, 25, 'Seguro do carro', 380, 'despesa', 'Transporte', cc, { pago: false });
  T(0, 28, 'Escola — mensalidade', 790, 'despesa', 'Educação', cc, { pago: false });
  T(0, 3, 'Reserva do mês', 500, 'transferencia', '', cc, { conta_destino: pp });
  T(0, 2, 'Notebook novo', 3600, 'despesa', 'Outros', card, { parcelas: 6 });
  call('budgetSave', { grupo: gid, orc: { categoria_id: cid('Alimentação'), limite: 900 } });
  call('budgetSave', { grupo: gid, orc: { categoria_id: cid('Lazer'), limite: 250 } });
  call('budgetSave', { grupo: gid, orc: { categoria_id: cid('Transporte'), limite: 400 } });
  call('budgetSave', { grupo: gid, orc: { categoria_id: cid('Moradia'), limite: 2500 } });
  const m1 = call('goalSave', { grupo: gid, meta: { nome: 'Viagem de férias', alvo: 8000, prazo: dia(-8, 15) } });
  call('goalDeposit', { grupo: gid, id: m1.id, valor: 3250 });
  const m2 = call('goalSave', { grupo: gid, meta: { nome: 'Reserva de emergência', alvo: 30000 } });
  call('goalDeposit', { grupo: gid, id: m2.id, valor: 11800 });
}

let backend = null, ready = null;
function init() {
  if (!ready) ready = fetch('demo/Code.gs').then((r) => r.text()).then((src) => { backend = build(src); seed(backend); });
  return ready;
}
window.DemoServer = {
  call(token, action, p) {
    return init().then(() => new Promise((res) => setTimeout(() => {
      if (action === 'pluggySync') syncN++;
      res(JSON.parse(backend.doPost({ postData: { contents: JSON.stringify({ token, action, p }) } }).getContent()));
    }, 60)));
  }
};
})();
