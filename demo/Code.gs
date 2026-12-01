/**
 * Caixa – backend em Google Apps Script
 *
 * Implantação: Web App, "Executar como: Eu", "Quem tem acesso: Qualquer pessoa".
 * O acesso real é controlado pelo login Google: toda chamada traz um ID token,
 * que é validado em authUser_(). Veja o README para o passo a passo.
 */

const TZ = 'America/Sao_Paulo';
const PLUGGY_URL = 'https://api.pluggy.ai';
const MAX_ITEMS = 5;      // limite do MeuPluggy (uso pessoal)
const AUTH_DAYS = 365;    // validade da autorização do MeuPluggy
const ROLE = { leitor: 1, editor: 2, dono: 3 };

const TABS = {
  Usuarios: ['email', 'nome', 'foto', 'criado_em'],
  Grupos: ['id', 'nome', 'codigo', 'criado_por', 'criado_em'],
  Membros: ['grupo_id', 'email', 'papel', 'entrou_em'],
  Contas: ['id', 'grupo_id', 'nome', 'tipo', 'saldo_inicial', 'origem', 'pluggy_account_id', 'pluggy_item_id', 'dono_email', 'saldo_pluggy', 'limite'],
  Categorias: ['id', 'grupo_id', 'nome', 'tipo', 'cor'],
  Transacoes: ['id', 'grupo_id', 'conta_id', 'conta_destino', 'data', 'descricao', 'valor', 'tipo', 'categoria_id', 'pago', 'membro_email', 'origem', 'pluggy_tx_id', 'revisar', 'parcela', 'criado_em'],
  Orcamentos: ['id', 'grupo_id', 'categoria_id', 'limite'],
  Metas: ['id', 'grupo_id', 'nome', 'alvo', 'guardado', 'prazo'],
  Conexoes: ['item_id', 'email', 'grupo_id', 'apelido', 'autorizado_em', 'ultima_sync', 'status'],
  Log: ['quando', 'email', 'grupo_id', 'acao', 'detalhe']
};
const NUM = { saldo_inicial: 1, saldo_pluggy: 1, limite: 1, valor: 1, alvo: 1, guardado: 1 };
const BOOL = { pago: 1, revisar: 1 };

const DEFAULT_CATS = [
  ['Moradia', 'despesa', '#1F5F8B'], ['Alimentação', 'despesa', '#2FA37B'], ['Transporte', 'despesa', '#E9A23B'],
  ['Lazer', 'despesa', '#B23C0B'], ['Saúde', 'despesa', '#6B5BB5'], ['Educação', 'despesa', '#0F6E56'],
  ['Outros', 'despesa', '#7A8A84'], ['Renda', 'receita', '#0F6E56'], ['Renda extra', 'receita', '#2FA37B']
];

/* ====================== Instalação ====================== */

/** Execute uma vez no editor: cria a planilha de dados e as abas. */
function setup() {
  const props = PropertiesService.getScriptProperties();
  if (props.getProperty('SPREADSHEET_ID')) { console.log('Já configurado.'); return props.getProperty('SPREADSHEET_ID'); }
  const ss = SpreadsheetApp.create('Caixa – dados');
  Object.keys(TABS).forEach((name) => {
    const cols = TABS[name];
    const sh = ss.insertSheet(name);
    cols.forEach((c, i) => { if (!NUM[c]) sh.getRange(1, i + 1, sh.getMaxRows(), 1).setNumberFormat('@'); });
    sh.getRange(1, 1, 1, cols.length).setValues([cols]).setFontWeight('bold');
    sh.setFrozenRows(1);
  });
  ss.getSheets().filter((s) => !TABS[s.getName()]).forEach((s) => ss.deleteSheet(s)); // remove a aba padrão, em qualquer idioma
  props.setProperty('SPREADSHEET_ID', ss.getId());
  console.log('Planilha criada: ' + ss.getUrl());
  return ss.getId();
}

/** Opcional: cria o gatilho diário que sincroniza os bancos de todos. */
function installTrigger() {
  ScriptApp.getProjectTriggers().filter((t) => t.getHandlerFunction() === 'syncAll').forEach((t) => ScriptApp.deleteTrigger(t));
  ScriptApp.newTrigger('syncAll').timeBased().everyDays(1).atHour(7).inTimezone(TZ).create();
}

/* ====================== Infra de dados ====================== */

let SS_ = null;
function props_() { return PropertiesService.getScriptProperties(); }
function ss_() {
  if (SS_) return SS_;
  const id = props_().getProperty('SPREADSHEET_ID');
  if (!id) throw err_('SETUP', 'Backend não configurado.');
  SS_ = SpreadsheetApp.openById(id);
  return SS_;
}
function err_(code, msg) { const e = new Error(msg); e.code = code; return e; }
function uid_() { return Utilities.getUuid().replace(/-/g, '').slice(0, 12); }
function now_() { return Utilities.formatDate(new Date(), TZ, "yyyy-MM-dd'T'HH:mm:ss"); }
function today_() { return Utilities.formatDate(new Date(), TZ, 'yyyy-MM-dd'); }
function r2_(x) { return Math.round(x * 100) / 100; }
function clean_(s, max) { return String(s === undefined || s === null ? '' : s).trim().slice(0, max || 120); }

function cast_(k, v) {
  if (v instanceof Date) return Utilities.formatDate(v, TZ, 'yyyy-MM-dd');
  if (NUM[k]) return Number(v) || 0;
  if (BOOL[k]) return v === true || v === 'TRUE' || v === 'true';
  return v === null || v === undefined ? '' : String(v);
}
function read_(tab) {
  const vals = ss_().getSheetByName(tab).getDataRange().getValues();
  const h = vals[0], out = [];
  for (let i = 1; i < vals.length; i++) {
    const o = { _row: i + 1 };
    for (let j = 0; j < h.length; j++) o[h[j]] = cast_(h[j], vals[i][j]);
    out.push(o);
  }
  return out;
}
function rowArr_(tab, o) {
  return TABS[tab].map((k) => {
    const v = o[k];
    if (v === undefined || v === null) return NUM[k] ? 0 : '';
    return typeof v === 'boolean' ? (v ? 'TRUE' : 'FALSE') : v;
  });
}
function appendMany_(tab, objs) {
  if (!objs.length) return;
  const sh = ss_().getSheetByName(tab), cols = TABS[tab].length, last = sh.getLastRow(), need = last + objs.length;
  if (sh.getMaxRows() < need) sh.insertRowsAfter(sh.getMaxRows(), need - sh.getMaxRows());
  sh.getRange(last + 1, 1, objs.length, cols).setValues(objs.map((o) => rowArr_(tab, o)));
}
function append_(tab, o) { appendMany_(tab, [o]); }
function save_(tab, o) { ss_().getSheetByName(tab).getRange(o._row, 1, 1, TABS[tab].length).setValues([rowArr_(tab, o)]); }
function del_(tab, o) { ss_().getSheetByName(tab).deleteRow(o._row); }
function log_(user, gid, acao, detalhe) { append_('Log', { quando: now_(), email: user.email, grupo_id: gid || '', acao, detalhe: clean_(detalhe, 200) }); }
function withLock_(fn) {
  const lock = LockService.getScriptLock();
  lock.waitLock(25000);
  try { return fn(); } finally { lock.releaseLock(); }
}

/* ====================== Login e permissões ====================== */

function hash_(s) { return Utilities.base64EncodeWebSafe(Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, s)); }

function authUser_(token) {
  if (!token) throw err_('AUTH', 'Faça login para continuar.');
  const cache = CacheService.getScriptCache(), key = 'tk:' + hash_(token), hit = cache.get(key);
  let u;
  if (hit) u = JSON.parse(hit);
  else {
    const res = UrlFetchApp.fetch('https://oauth2.googleapis.com/tokeninfo?id_token=' + encodeURIComponent(token), { muteHttpExceptions: true });
    if (res.getResponseCode() !== 200) throw err_('AUTH', 'Sessão inválida. Entre novamente.');
    const t = JSON.parse(res.getContentText());
    const secsLeft = Number(t.exp) - Math.floor(Date.now() / 1000);
    if (t.aud !== props_().getProperty('GOOGLE_CLIENT_ID') || String(t.email_verified) !== 'true' || !(secsLeft > 0)) throw err_('AUTH', 'Sessão inválida. Entre novamente.');
    u = { email: String(t.email).toLowerCase(), nome: t.name || t.email, foto: t.picture || '' };
    cache.put(key, JSON.stringify(u), Math.min(300, secsLeft));
  }
  const allow = (props_().getProperty('ALLOWED_EMAILS') || '').toLowerCase().split(',').map((s) => s.trim()).filter(Boolean);
  if (allow.length && allow.indexOf(u.email) < 0) throw err_('FORBIDDEN', 'Este e-mail não tem acesso ao app.');
  return u;
}

function member_(user, gid, min) {
  const m = read_('Membros').filter((r) => r.grupo_id === gid && r.email === user.email)[0];
  if (!m) throw err_('FORBIDDEN', 'Sem acesso a esta carteira.');
  if (ROLE[m.papel] < ROLE[min || 'leitor']) throw err_('FORBIDDEN', 'Você não tem permissão para isso.');
  return m;
}

/* ====================== Datas ====================== */

function validDate_(d) { return /^\d{4}-\d{2}-\d{2}$/.test(d) && !isNaN(Date.parse(d + 'T12:00:00Z')); }
function addMonthsYm_(ym, n) { let y = +ym.slice(0, 4), m = +ym.slice(5, 7) - 1 + n; y += Math.floor(m / 12); m = ((m % 12) + 12) % 12; return y + '-' + ('0' + (m + 1)).slice(-2); }
function addMonths_(d, n) {
  const ym = addMonthsYm_(d.slice(0, 7), n), last = new Date(+ym.slice(0, 4), +ym.slice(5, 7), 0).getDate();
  return ym + '-' + ('0' + Math.min(+d.slice(8, 10), last)).slice(-2);
}
function addDays_(d, n) { const t = new Date(d + 'T12:00:00Z'); t.setUTCDate(t.getUTCDate() + n); return t.toISOString().slice(0, 10); }
function monthParam_(p) { const m = p.mes || today_().slice(0, 7); if (!/^\d{4}-\d{2}$/.test(m)) throw err_('BAD', 'Mês inválido.'); return m; }

/* ====================== API ====================== */

function doGet() { return ContentService.createTextOutput('Caixa API ok'); }

function doPost(e) {
  let out;
  try {
    const req = JSON.parse(e.postData.contents);
    const user = authUser_(req.token);
    const fn = ACTIONS[req.action];
    if (!fn) throw err_('BAD', 'Ação desconhecida.');
    const run = () => fn(user, req.p || {});
    out = { ok: true, data: WRITES[req.action] ? withLock_(run) : run() };
  } catch (ex) {
    if (!ex.code) console.error(ex.stack || ex);
    out = { ok: false, code: ex.code || 'ERR', error: ex.code ? ex.message : 'Erro interno. Tente de novo.' };
  }
  return ContentService.createTextOutput(JSON.stringify(out)).setMimeType(ContentService.MimeType.JSON);
}

const WRITES = {
  me: 1, groupCreate: 1, groupJoin: 1, groupRotateCode: 1, memberSetRole: 1, memberRemove: 1,
  accountSave: 1, categorySave: 1, txSave: 1, txDelete: 1, txConfirm: 1,
  budgetSave: 1, budgetDelete: 1, goalSave: 1, goalDeposit: 1, pluggySave: 1, pluggyDisconnect: 1
};

const ACTIONS = {
  me, groupCreate, groupJoin, groupRotateCode, membersList, memberSetRole, memberRemove,
  accountsList, accountSave, categoriesList, categorySave,
  txList, txSave, txDelete, txConfirm, dashboard, report,
  budgetsList, budgetSave, budgetDelete, goalsList, goalSave, goalDeposit,
  pluggySave, pluggyStatus, pluggyDisconnect, pluggySync
};

/* ---------- Usuário e carteiras ---------- */

function me(user) {
  const users = read_('Usuarios');
  if (!users.some((u) => u.email === user.email)) append_('Usuarios', { email: user.email, nome: user.nome, foto: user.foto, criado_em: now_() });
  const grupos = read_('Grupos');
  const groups = read_('Membros').filter((m) => m.email === user.email).map((m) => {
    const g = grupos.filter((x) => x.id === m.grupo_id)[0];
    return g ? { id: g.id, nome: g.nome, papel: m.papel, codigo: m.papel === 'dono' ? g.codigo : undefined } : null;
  }).filter(Boolean);
  return { user, groups };
}

function newCode_() {
  const abc = 'ABCDEFGHJKLMNPQRSTUVWXYZ23456789';
  let c = '';
  for (let i = 0; i < 6; i++) c += abc.charAt(Math.floor(Math.random() * abc.length));
  return 'CX-' + c;
}

function groupCreate(user, p) {
  const nome = clean_(p.nome, 60);
  if (!nome) throw err_('BAD', 'Dê um nome à carteira.');
  const id = uid_(), t = now_();
  append_('Grupos', { id, nome, codigo: newCode_(), criado_por: user.email, criado_em: t });
  append_('Membros', { grupo_id: id, email: user.email, papel: 'dono', entrou_em: t });
  appendMany_('Categorias', DEFAULT_CATS.map((c) => ({ id: uid_(), grupo_id: id, nome: c[0], tipo: c[1], cor: c[2] })));
  log_(user, id, 'groupCreate', nome);
  return { id, nome };
}

function groupJoin(user, p) {
  const code = clean_(p.codigo, 20).toUpperCase();
  const g = read_('Grupos').filter((x) => x.codigo === code)[0];
  if (!g) throw err_('NOT_FOUND', 'Código de convite não encontrado.');
  const already = read_('Membros').some((m) => m.grupo_id === g.id && m.email === user.email);
  if (!already) { append_('Membros', { grupo_id: g.id, email: user.email, papel: 'editor', entrou_em: now_() }); log_(user, g.id, 'groupJoin', ''); }
  return { id: g.id, nome: g.nome };
}

function groupRotateCode(user, p) {
  member_(user, p.grupo, 'dono');
  const g = read_('Grupos').filter((x) => x.id === p.grupo)[0];
  g.codigo = newCode_();
  save_('Grupos', g);
  return { codigo: g.codigo };
}

function membersList(user, p) {
  member_(user, p.grupo);
  const users = read_('Usuarios');
  return read_('Membros').filter((m) => m.grupo_id === p.grupo).map((m) => {
    const u = users.filter((x) => x.email === m.email)[0];
    return { email: m.email, nome: u ? u.nome : m.email, foto: u ? u.foto : '', papel: m.papel };
  });
}

function otherDonos_(gid, email) { return read_('Membros').filter((m) => m.grupo_id === gid && m.papel === 'dono' && m.email !== email).length; }

function memberSetRole(user, p) {
  member_(user, p.grupo, 'dono');
  if (!ROLE[p.papel]) throw err_('BAD', 'Papel inválido.');
  const m = read_('Membros').filter((r) => r.grupo_id === p.grupo && r.email === String(p.email).toLowerCase())[0];
  if (!m) throw err_('NOT_FOUND', 'Membro não encontrado.');
  if (m.papel === 'dono' && p.papel !== 'dono' && !otherDonos_(p.grupo, m.email)) throw err_('BAD', 'A carteira precisa de pelo menos um dono.');
  m.papel = p.papel;
  save_('Membros', m);
  log_(user, p.grupo, 'memberSetRole', m.email + ' → ' + p.papel);
  return { ok: true };
}

function memberRemove(user, p) {
  const email = String(p.email || user.email).toLowerCase();
  if (email !== user.email) member_(user, p.grupo, 'dono'); else member_(user, p.grupo);
  const m = read_('Membros').filter((r) => r.grupo_id === p.grupo && r.email === email)[0];
  if (!m) throw err_('NOT_FOUND', 'Membro não encontrado.');
  if (m.papel === 'dono' && !otherDonos_(p.grupo, email)) throw err_('BAD', 'A carteira precisa de pelo menos um dono.');
  del_('Membros', m);
  log_(user, p.grupo, 'memberRemove', email);
  return { ok: true };
}

/* ---------- Contas e categorias ---------- */

function balances_(gid) {
  const contas = read_('Contas').filter((c) => c.grupo_id === gid);
  const delta = {};
  read_('Transacoes').filter((t) => t.grupo_id === gid && t.pago).forEach((t) => {
    if (t.tipo === 'receita') delta[t.conta_id] = (delta[t.conta_id] || 0) + t.valor;
    else if (t.tipo === 'despesa') delta[t.conta_id] = (delta[t.conta_id] || 0) - t.valor;
    else if (t.tipo === 'transferencia' && t.conta_destino) {
      delta[t.conta_id] = (delta[t.conta_id] || 0) - t.valor;
      delta[t.conta_destino] = (delta[t.conta_destino] || 0) + t.valor;
    }
  });
  return contas.map((c) => ({
    id: c.id, nome: c.nome, tipo: c.tipo, origem: c.origem, limite: c.limite, dono_email: c.dono_email,
    saldo: r2_(c.origem === 'pluggy' ? c.saldo_pluggy : c.saldo_inicial + (delta[c.id] || 0))
  }));
}

function accountsList(user, p) { member_(user, p.grupo); return balances_(p.grupo); }

function accountSave(user, p) {
  member_(user, p.grupo, 'editor');
  const c = p.conta || {}, nome = clean_(c.nome, 60);
  if (!nome) throw err_('BAD', 'Dê um nome à conta.');
  if (['corrente', 'poupanca', 'dinheiro', 'cartao'].indexOf(c.tipo) < 0) throw err_('BAD', 'Tipo de conta inválido.');
  if (c.id) {
    const o = read_('Contas').filter((x) => x.id === c.id && x.grupo_id === p.grupo)[0];
    if (!o) throw err_('NOT_FOUND', 'Conta não encontrada.');
    o.nome = nome;
    if (o.origem !== 'pluggy') { o.tipo = c.tipo; o.saldo_inicial = r2_(Number(c.saldo_inicial) || 0); o.limite = Number(c.limite) || 0; }
    save_('Contas', o);
    return { id: o.id };
  }
  const id = uid_();
  append_('Contas', { id, grupo_id: p.grupo, nome, tipo: c.tipo, saldo_inicial: r2_(Number(c.saldo_inicial) || 0), origem: 'manual', dono_email: user.email, limite: Number(c.limite) || 0 });
  return { id };
}

function categoriesList(user, p) {
  member_(user, p.grupo);
  return read_('Categorias').filter((c) => c.grupo_id === p.grupo).map((c) => ({ id: c.id, nome: c.nome, tipo: c.tipo, cor: c.cor }));
}

function categorySave(user, p) {
  member_(user, p.grupo, 'editor');
  const c = p.categoria || {}, nome = clean_(c.nome, 40);
  if (!nome || ['receita', 'despesa'].indexOf(c.tipo) < 0) throw err_('BAD', 'Categoria inválida.');
  const cor = /^#[0-9a-fA-F]{6}$/.test(c.cor) ? c.cor : '#7A8A84';
  if (c.id) {
    const o = read_('Categorias').filter((x) => x.id === c.id && x.grupo_id === p.grupo)[0];
    if (!o) throw err_('NOT_FOUND', 'Categoria não encontrada.');
    o.nome = nome; o.cor = cor; save_('Categorias', o);
    return { id: o.id };
  }
  const id = uid_();
  append_('Categorias', { id, grupo_id: p.grupo, nome, tipo: c.tipo, cor });
  return { id };
}

/* ---------- Transações ---------- */

function txOut_(t) {
  return { id: t.id, conta_id: t.conta_id, conta_destino: t.conta_destino, data: t.data, descricao: t.descricao, valor: t.valor, tipo: t.tipo,
    categoria_id: t.categoria_id, pago: t.pago, membro_email: t.membro_email, origem: t.origem, revisar: t.revisar, parcela: t.parcela };
}

function txList(user, p) {
  member_(user, p.grupo);
  const mes = monthParam_(p), q = clean_(p.q, 60).toLowerCase();
  let list = read_('Transacoes').filter((t) => t.grupo_id === p.grupo && t.data.slice(0, 7) === mes);
  if (p.conta_id) list = list.filter((t) => t.conta_id === p.conta_id || t.conta_destino === p.conta_id);
  if (p.categoria_id) list = list.filter((t) => t.categoria_id === p.categoria_id);
  if (p.tipo) list = list.filter((t) => t.tipo === p.tipo);
  if (p.revisar) list = list.filter((t) => t.revisar);
  if (p.pago === false) list = list.filter((t) => !t.pago);
  if (q) list = list.filter((t) => t.descricao.toLowerCase().indexOf(q) >= 0);
  list.sort((a, b) => (a.data < b.data ? 1 : a.data > b.data ? -1 : a.criado_em < b.criado_em ? 1 : -1));
  let rec = 0, des = 0;
  list.forEach((t) => { if (t.tipo === 'receita') rec += t.valor; else if (t.tipo === 'despesa') des += t.valor; });
  return { mes, total: list.length, receitas: r2_(rec), despesas: r2_(des), itens: list.slice(0, 500).map(txOut_) };
}

function checkRefs_(gid, t) {
  const contas = read_('Contas').filter((c) => c.grupo_id === gid).map((c) => c.id);
  if (contas.indexOf(t.conta_id) < 0) throw err_('BAD', 'Escolha uma conta válida.');
  if (t.tipo === 'transferencia') {
    if (contas.indexOf(t.conta_destino) < 0 || t.conta_destino === t.conta_id) throw err_('BAD', 'Escolha a conta de destino.');
  }
  if (t.categoria_id && !read_('Categorias').some((c) => c.id === t.categoria_id && c.grupo_id === gid)) throw err_('BAD', 'Categoria inválida.');
}

function txSave(user, p) {
  member_(user, p.grupo, 'editor');
  const x = p.tx || {};
  if (x.id) {
    const o = read_('Transacoes').filter((t) => t.id === x.id && t.grupo_id === p.grupo)[0];
    if (!o) throw err_('NOT_FOUND', 'Lançamento não encontrado.');
    if (x.categoria_id !== undefined) {
      if (x.categoria_id && !read_('Categorias').some((c) => c.id === x.categoria_id && c.grupo_id === p.grupo)) throw err_('BAD', 'Categoria inválida.');
      o.categoria_id = x.categoria_id || '';
    }
    if (x.descricao !== undefined) o.descricao = clean_(x.descricao, 120) || o.descricao;
    if (o.origem !== 'pluggy') {
      const n = Object.assign({}, o, { conta_id: x.conta_id || o.conta_id, conta_destino: x.conta_destino === undefined ? o.conta_destino : x.conta_destino, tipo: x.tipo || o.tipo });
      validateTx_(n, x, o);
      checkRefs_(p.grupo, n);
      Object.assign(o, n, { data: x.data || o.data, valor: x.valor !== undefined ? r2_(Number(x.valor)) : o.valor, pago: x.pago === undefined ? o.pago : !!x.pago });
    }
    o.revisar = false;
    save_('Transacoes', o);
    return { ids: [o.id] };
  }
  const base = { grupo_id: p.grupo, conta_id: x.conta_id, conta_destino: x.tipo === 'transferencia' ? x.conta_destino : '', tipo: x.tipo, categoria_id: x.categoria_id || '' };
  validateTx_(base, x);
  checkRefs_(p.grupo, base);
  const n = Math.max(1, Math.min(48, Math.floor(Number(x.parcelas)) || 1));
  const total = r2_(Number(x.valor)), each = Math.floor((total / n) * 100) / 100, first = r2_(total - each * (n - 1));
  const desc = clean_(x.descricao, 110), rows = [], t = now_();
  for (let i = 0; i < n; i++) {
    rows.push(Object.assign({}, base, {
      id: uid_(), data: n > 1 ? addMonths_(x.data, i) : x.data, descricao: n > 1 ? desc + ' (' + (i + 1) + '/' + n + ')' : desc,
      valor: i === 0 ? first : each, pago: i === 0 ? !!x.pago : false, membro_email: user.email, origem: 'manual', revisar: false,
      parcela: n > 1 ? (i + 1) + '/' + n : '', criado_em: t
    }));
  }
  appendMany_('Transacoes', rows);
  log_(user, p.grupo, 'txSave', rows.length + ' lançamento(s)');
  return { ids: rows.map((r) => r.id) };
}

function validateTx_(n, x, old) {
  if (['receita', 'despesa', 'transferencia'].indexOf(n.tipo) < 0) throw err_('BAD', 'Tipo de lançamento inválido.');
  const data = x.data !== undefined ? x.data : old && old.data;
  if (!validDate_(data)) throw err_('BAD', 'Data inválida.');
  const v = x.valor !== undefined ? Number(x.valor) : old && old.valor;
  if (!(v > 0) || !isFinite(v) || v > 1e9) throw err_('BAD', 'Informe um valor maior que zero.');
  if (!clean_(x.descricao !== undefined ? x.descricao : old && old.descricao, 120)) throw err_('BAD', 'Informe uma descrição.');
}

function txDelete(user, p) {
  member_(user, p.grupo, 'editor');
  const o = read_('Transacoes').filter((t) => t.id === p.id && t.grupo_id === p.grupo)[0];
  if (!o) throw err_('NOT_FOUND', 'Lançamento não encontrado.');
  if (o.origem === 'pluggy') throw err_('BAD', 'Lançamentos importados do banco não podem ser excluídos.');
  del_('Transacoes', o);
  log_(user, p.grupo, 'txDelete', o.id);
  return { ok: true };
}

function txConfirm(user, p) {
  member_(user, p.grupo, 'editor');
  const ids = (p.ids || []).slice(0, 500);
  let n = 0;
  read_('Transacoes').filter((t) => t.grupo_id === p.grupo && t.revisar && ids.indexOf(t.id) >= 0).forEach((t) => { t.revisar = false; save_('Transacoes', t); n++; });
  return { confirmados: n };
}

/* ---------- Painel e relatórios ---------- */

function sumBy_(txs, ym) {
  let rec = 0, des = 0;
  txs.forEach((t) => { if (t.data.slice(0, 7) !== ym) return; if (t.tipo === 'receita') rec += t.valor; else if (t.tipo === 'despesa') des += t.valor; });
  return { receitas: r2_(rec), despesas: r2_(des) };
}

function spentByCat_(txs, ym) {
  const m = {};
  txs.forEach((t) => { if (t.tipo === 'despesa' && t.data.slice(0, 7) === ym) m[t.categoria_id] = (m[t.categoria_id] || 0) + t.valor; });
  return m;
}

function dashboard(user, p) {
  member_(user, p.grupo);
  const mes = monthParam_(p), txs = read_('Transacoes').filter((t) => t.grupo_id === p.grupo);
  const cats = read_('Categorias').filter((c) => c.grupo_id === p.grupo), catName = {}, catCor = {};
  cats.forEach((c) => { catName[c.id] = c.nome; catCor[c.id] = c.cor; });
  const spent = spentByCat_(txs, mes);
  const porCategoria = Object.keys(spent).map((id) => ({ categoria_id: id, nome: catName[id] || 'Sem categoria', cor: catCor[id] || '#A7B4AE', valor: r2_(spent[id]) })).sort((a, b) => b.valor - a.valor);
  const serie = [];
  for (let i = 5; i >= 0; i--) { const ym = addMonthsYm_(mes, -i); serie.push(Object.assign({ mes: ym }, sumBy_(txs, ym))); }
  const tot = sumBy_(txs, mes), hoje = today_();
  const contas = balances_(p.grupo);
  const saldoTotal = r2_(contas.filter((c) => c.tipo !== 'cartao').reduce((s, c) => s + c.saldo, 0));
  const proximos = txs.filter((t) => t.tipo === 'despesa' && !t.pago && t.data >= hoje).sort((a, b) => (a.data < b.data ? -1 : 1)).slice(0, 5).map(txOut_);
  const orcamentos = read_('Orcamentos').filter((o) => o.grupo_id === p.grupo).map((o) => {
    const gasto = r2_(spent[o.categoria_id] || 0);
    return { id: o.id, categoria_id: o.categoria_id, nome: catName[o.categoria_id] || '?', limite: o.limite, gasto, pct: o.limite > 0 ? Math.round((gasto / o.limite) * 100) : 0 };
  });
  return { mes, saldoTotal, receitas: tot.receitas, despesas: tot.despesas, resultado: r2_(tot.receitas - tot.despesas),
    porCategoria, serie, proximos, orcamentos, paraRevisar: txs.filter((t) => t.revisar).length };
}

function report(user, p) {
  member_(user, p.grupo);
  const mes = monthParam_(p), ant = addMonthsYm_(mes, -1), txs = read_('Transacoes').filter((t) => t.grupo_id === p.grupo);
  const cats = read_('Categorias').filter((c) => c.grupo_id === p.grupo), a = spentByCat_(txs, mes), b = spentByCat_(txs, ant);
  const porCategoria = cats.filter((c) => c.tipo === 'despesa' && (a[c.id] || b[c.id])).map((c) => {
    const atual = r2_(a[c.id] || 0), anterior = r2_(b[c.id] || 0);
    return { nome: c.nome, atual, anterior, variacao: anterior > 0 ? r2_(((atual - anterior) / anterior) * 100) : null };
  }).sort((x, y) => y.atual - x.atual);
  const users = read_('Usuarios'), pm = {};
  txs.forEach((t) => { if (t.tipo === 'despesa' && t.data.slice(0, 7) === mes) pm[t.membro_email] = (pm[t.membro_email] || 0) + t.valor; });
  const porMembro = Object.keys(pm).map((e) => { const u = users.filter((x) => x.email === e)[0]; return { email: e, nome: u ? u.nome : e, total: r2_(pm[e]) }; }).sort((x, y) => y.total - x.total);
  const serie = [];
  for (let i = 5; i >= 0; i--) { const ym = addMonthsYm_(mes, -i); serie.push(Object.assign({ mes: ym }, sumBy_(txs, ym))); }
  return { mes, anterior: ant, porCategoria, porMembro, serie };
}

/* ---------- Orçamentos e metas ---------- */

function budgetsList(user, p) { return dashboard(user, p).orcamentos; }

function budgetSave(user, p) {
  member_(user, p.grupo, 'editor');
  const o = p.orc || {}, limite = r2_(Number(o.limite));
  if (!(limite > 0)) throw err_('BAD', 'Informe um limite maior que zero.');
  if (!read_('Categorias').some((c) => c.id === o.categoria_id && c.grupo_id === p.grupo && c.tipo === 'despesa')) throw err_('BAD', 'Categoria inválida.');
  const all = read_('Orcamentos').filter((x) => x.grupo_id === p.grupo && (x.id === o.id || x.categoria_id === o.categoria_id));
  if (all.length) { all[0].limite = limite; all[0].categoria_id = o.categoria_id; save_('Orcamentos', all[0]); return { id: all[0].id }; }
  const id = uid_();
  append_('Orcamentos', { id, grupo_id: p.grupo, categoria_id: o.categoria_id, limite });
  return { id };
}

function budgetDelete(user, p) {
  member_(user, p.grupo, 'editor');
  const o = read_('Orcamentos').filter((x) => x.id === p.id && x.grupo_id === p.grupo)[0];
  if (!o) throw err_('NOT_FOUND', 'Orçamento não encontrado.');
  del_('Orcamentos', o);
  return { ok: true };
}

function goalsList(user, p) {
  member_(user, p.grupo);
  return read_('Metas').filter((g) => g.grupo_id === p.grupo).map((g) => ({ id: g.id, nome: g.nome, alvo: g.alvo, guardado: g.guardado, prazo: g.prazo, pct: g.alvo > 0 ? Math.min(100, Math.round((g.guardado / g.alvo) * 100)) : 0 }));
}

function goalSave(user, p) {
  member_(user, p.grupo, 'editor');
  const g = p.meta || {}, nome = clean_(g.nome, 60), alvo = r2_(Number(g.alvo));
  if (!nome || !(alvo > 0)) throw err_('BAD', 'Informe o nome e o valor da meta.');
  const prazo = g.prazo && validDate_(g.prazo) ? g.prazo : '';
  if (g.id) {
    const o = read_('Metas').filter((x) => x.id === g.id && x.grupo_id === p.grupo)[0];
    if (!o) throw err_('NOT_FOUND', 'Meta não encontrada.');
    o.nome = nome; o.alvo = alvo; o.prazo = prazo; save_('Metas', o);
    return { id: o.id };
  }
  const id = uid_();
  append_('Metas', { id, grupo_id: p.grupo, nome, alvo, guardado: 0, prazo });
  return { id };
}

function goalDeposit(user, p) {
  member_(user, p.grupo, 'editor');
  const v = r2_(Number(p.valor));
  if (!(v > 0)) throw err_('BAD', 'Informe um valor maior que zero.');
  const o = read_('Metas').filter((x) => x.id === p.id && x.grupo_id === p.grupo)[0];
  if (!o) throw err_('NOT_FOUND', 'Meta não encontrada.');
  o.guardado = r2_(o.guardado + v);
  save_('Metas', o);
  return { guardado: o.guardado };
}

/* ====================== MeuPluggy ====================== */

const UUID_RE = /^[0-9a-fA-F]{8}-[0-9a-fA-F]{4}-[0-9a-fA-F]{4}-[0-9a-fA-F]{4}-[0-9a-fA-F]{12}$/;

function getCreds_(email) { const s = props_().getProperty('pluggy:' + email); return s ? JSON.parse(s) : null; }

function pluggyFetch_(method, path, key, body) {
  const opt = { method, muteHttpExceptions: true, contentType: 'application/json', headers: key ? { 'X-API-KEY': key } : {} };
  if (body) opt.payload = JSON.stringify(body);
  const res = UrlFetchApp.fetch(PLUGGY_URL + path, opt), code = res.getResponseCode();
  let json = null;
  try { json = JSON.parse(res.getContentText()); } catch (e) { json = null; }
  return { code, json };
}

function pluggyKey_(creds) {
  const cache = CacheService.getScriptCache(), ck = 'pk:' + hash_(creds.clientId + ':' + creds.clientSecret), hit = cache.get(ck);
  if (hit) return hit;
  const r = pluggyFetch_('post', '/auth', null, { clientId: creds.clientId, clientSecret: creds.clientSecret });
  if (r.code !== 200 || !r.json || !r.json.apiKey) throw err_('PLUGGY_AUTH', 'A Pluggy recusou o Client ID ou o Client Secret.');
  cache.put(ck, r.json.apiKey, 5400); // a chave vale 2 horas; guardamos 90 minutos
  return r.json.apiKey;
}

function pluggyAccounts_(key, itemId) {
  const r = pluggyFetch_('get', '/accounts?itemId=' + encodeURIComponent(itemId), key);
  if (r.code !== 200 || !r.json) throw err_('PLUGGY_ITEM', 'Não consegui ler o Item ID ' + itemId.slice(0, 8) + '… Confira se ele está certo.');
  return r.json.results || [];
}

function pluggyTxs_(key, accountId, dateFrom) {
  const out = [];
  let path = '/v2/transactions?accountId=' + encodeURIComponent(accountId) + '&dateFrom=' + dateFrom, guard = 0;
  while (path && guard++ < 40) {
    const r = pluggyFetch_('get', path, key);
    if (r.code !== 200 || !r.json) throw err_('PLUGGY_TX', 'Falha ao ler lançamentos da Pluggy.');
    (r.json.results || []).forEach((t) => out.push(t));
    path = r.json.next ? '/v2/transactions' + r.json.next : null;
  }
  return out;
}

function pluggySave(user, p) {
  const gid = p.grupo;
  member_(user, gid, 'editor');
  let creds = getCreds_(user.email);
  const clientId = clean_(p.clientId, 60), clientSecret = clean_(p.clientSecret, 200);
  if (clientId || clientSecret) {
    if (!UUID_RE.test(clientId) || !clientSecret) throw err_('BAD', 'Client ID ou Client Secret em formato inválido.');
    creds = { clientId, clientSecret };
  }
  if (!creds) throw err_('BAD', 'Informe o Client ID e o Client Secret.');
  const ids = (p.itemIds || []).map((s) => String(s).trim()).filter(Boolean);
  ids.forEach((id) => { if (!UUID_RE.test(id)) throw err_('BAD', 'Item ID em formato inválido: ' + id.slice(0, 12)); });
  const mine = read_('Conexoes').filter((c) => c.email === user.email);
  const novos = ids.filter((id) => !mine.some((c) => c.item_id === id));
  if (mine.length + novos.length > MAX_ITEMS) throw err_('BAD', 'O MeuPluggy permite até ' + MAX_ITEMS + ' conexões.');
  const key = pluggyKey_(creds);
  novos.forEach((id) => { if (!pluggyAccounts_(key, id).length) throw err_('PLUGGY_ITEM', 'O Item ID ' + id.slice(0, 8) + '… não retornou contas. Verifique a autorização no MeuPluggy.'); });
  props_().setProperty('pluggy:' + user.email, JSON.stringify(creds));
  const t = now_();
  appendMany_('Conexoes', novos.map((id, i) => ({ item_id: id, email: user.email, grupo_id: gid, apelido: clean_((p.apelidos || [])[ids.indexOf(id)], 40) || 'Banco ' + (mine.length + i + 1), autorizado_em: t.slice(0, 10), ultima_sync: '', status: 'novo' })));
  log_(user, gid, 'pluggySave', novos.length + ' conexão(ões)');
  return pluggyStatus(user);
}

function connOut_(c) {
  const exp = addDays_(c.autorizado_em || today_(), AUTH_DAYS);
  return { item_id: c.item_id, apelido: c.apelido, grupo_id: c.grupo_id, autorizado_em: c.autorizado_em, expira_em: exp, expirada: exp < today_(), ultima_sync: c.ultima_sync, status: c.status };
}

function pluggyStatus(user) {
  return { temCredenciais: !!getCreds_(user.email), maxConexoes: MAX_ITEMS, conexoes: read_('Conexoes').filter((c) => c.email === user.email).map(connOut_) };
}

function pluggyDisconnect(user, p) {
  const c = read_('Conexoes').filter((x) => x.email === user.email && x.item_id === p.item_id)[0];
  if (!c) throw err_('NOT_FOUND', 'Conexão não encontrada.');
  del_('Conexoes', c);
  if (!read_('Conexoes').some((x) => x.email === user.email)) props_().deleteProperty('pluggy:' + user.email);
  log_(user, c.grupo_id, 'pluggyDisconnect', '');
  return pluggyStatus(user);
}

function pluggySync(user, p) { return syncUser_(user.email, p && p.item_id); }

const CAT_HINTS = [
  ['Alimentação', /ifood|rappi|mercad|supermerc|padaria|restaur|lanch|pizza|acougue|a[cç]ougue|hortifruti|atacad/i],
  ['Transporte', /uber|99 ?pop|99app|posto|combust|ipiranga|shell|estacion|ped[aá]gio|sem parar|metr[oô]|bilhete/i],
  ['Moradia', /alugu|condom|energia|enel|cpfl|sabesp|[aá]gua|internet|vivo|claro|net ?virtua/i],
  ['Saúde', /farm[aá]c|drog|hospital|cl[ií]nica|laborat|unimed|dentis/i],
  ['Lazer', /netflix|spotify|cinema|disney|prime video|steam|ingresso|youtube/i],
  ['Educação', /escola|curso|faculdade|udemy|livraria/i]
];

function guessCat_(desc, cats, tipo) {
  const pool = cats.filter((c) => c.tipo === tipo);
  const byName = (n) => pool.filter((c) => c.nome === n)[0];
  if (tipo === 'despesa') for (let i = 0; i < CAT_HINTS.length; i++) if (CAT_HINTS[i][1].test(desc)) { const c = byName(CAT_HINTS[i][0]); if (c) return c.id; }
  const fb = byName(tipo === 'despesa' ? 'Outros' : 'Renda');
  return fb ? fb.id : '';
}

/** Lê tudo da Pluggy primeiro (sem lock) e só então grava (com lock). */
function syncUser_(email, onlyItem) {
  const creds = getCreds_(email);
  if (!creds) throw err_('BAD', 'Conecte seus bancos primeiro.');
  const key = pluggyKey_(creds), hoje = today_(), fetched = [];
  const conns = read_('Conexoes').filter((c) => c.email === email && (!onlyItem || c.item_id === onlyItem));
  conns.forEach((c) => {
    const f = { conn: c, status: 'ok', accounts: [] };
    try {
      if (addDays_(c.autorizado_em || hoje, AUTH_DAYS) < hoje) { f.status = 'reautorizar'; fetched.push(f); return; }
      const accs = pluggyAccounts_(key, c.item_id);
      if (!accs.length) { f.status = 'reautorizar'; fetched.push(f); return; }
      const from = c.ultima_sync ? addDays_(c.ultima_sync.slice(0, 10), -7) : addDays_(hoje, -90);
      accs.forEach((a) => f.accounts.push({ acc: a, txs: pluggyTxs_(key, a.id, from) }));
    } catch (e) { f.status = 'erro'; if (!e.code) console.error(e.stack || e); }
    fetched.push(f);
  });
  return withLock_(() => {
    let novos = 0;
    fetched.forEach((f) => {
      const c = read_('Conexoes').filter((x) => x.email === email && x.item_id === f.conn.item_id)[0];
      if (!c) return;
      if (f.status === 'ok') novos += applySync_(email, c, f.accounts);
      c.status = f.status;
      if (f.status === 'ok') c.ultima_sync = now_();
      save_('Conexoes', c);
    });
    const s = pluggyStatus({ email });
    s.novos = novos;
    return s;
  });
}

function applySync_(email, conn, list) {
  const gid = conn.grupo_id, cats = read_('Categorias').filter((c) => c.grupo_id === gid);
  const contas = read_('Contas').filter((c) => c.grupo_id === gid);
  const seen = {};
  read_('Transacoes').filter((t) => t.grupo_id === gid && t.pluggy_tx_id).forEach((t) => { seen[t.pluggy_tx_id] = 1; });
  const rows = [];
  list.forEach((it) => {
    const a = it.acc, isCard = a.type === 'CREDIT';
    let conta = contas.filter((c) => c.pluggy_account_id === a.id)[0];
    const tipo = isCard ? 'cartao' : (/SAVINGS/i.test(a.subtype || '') ? 'poupanca' : 'corrente');
    const lim = a.creditData && Number(a.creditData.creditLimit) ? Number(a.creditData.creditLimit) : 0;
    if (!conta) {
      conta = { id: uid_(), grupo_id: gid, nome: clean_(a.marketingName || a.name || conn.apelido, 60), tipo, saldo_inicial: 0, origem: 'pluggy', pluggy_account_id: a.id, pluggy_item_id: conn.item_id, dono_email: email, saldo_pluggy: Number(a.balance) || 0, limite: lim };
      append_('Contas', conta);
      contas.push(conta);
    } else {
      conta.saldo_pluggy = Number(a.balance) || 0; conta.limite = lim || conta.limite;
      save_('Contas', conta);
    }
    it.txs.forEach((t) => {
      if (!t.id || seen[t.id] || t.status === 'PENDING') return;
      const amt = Number(t.amount) || 0, desc = clean_(t.description, 120) || 'Sem descrição';
      let tp;
      if (isCard) tp = amt > 0 ? 'despesa' : 'transferencia'; // pagamentos/estornos do cartão não entram nos totais
      else tp = t.type === 'CREDIT' ? 'receita' : 'despesa';
      const data = Utilities.formatDate(new Date(t.date), TZ, 'yyyy-MM-dd');
      seen[t.id] = 1;
      rows.push({ id: uid_(), grupo_id: gid, conta_id: conta.id, conta_destino: '', data, descricao: desc, valor: r2_(Math.abs(amt)), tipo: tp,
        categoria_id: tp === 'transferencia' ? '' : guessCat_(desc, cats, tp), pago: true, membro_email: email, origem: 'pluggy', pluggy_tx_id: t.id, revisar: true, parcela: '', criado_em: now_() });
    });
  });
  appendMany_('Transacoes', rows);
  return rows.length;
}

/** Gatilho diário: sincroniza os bancos de todas as pessoas. */
function syncAll() {
  const emails = {};
  read_('Conexoes').forEach((c) => { emails[c.email] = 1; });
  Object.keys(emails).forEach((email) => { try { syncUser_(email); } catch (e) { console.error('sync ' + email + ': ' + (e.message || e)); } });
}
