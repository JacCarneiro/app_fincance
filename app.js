/* Caixa — casca do app (PWA). Sem build: JS puro. Todos os dados vêm do Apps Script. */
(function () {
'use strict';
const CFG = window.CAIXA_CONFIG || {};
const DEMO = /[?&]demo=1/.test(location.search) || !CFG.API_URL;
const $root = document.getElementById('root');

/* ---------- utilidades ---------- */
const esc = (s) => String(s == null ? '' : s).replace(/[&<>"']/g, (c) => ({ '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;', "'": '&#39;' }[c]));
const brl = (n) => (Number(n) || 0).toLocaleString('pt-BR', { style: 'currency', currency: 'BRL' });
const num = (n) => (Number(n) || 0).toLocaleString('pt-BR', { minimumFractionDigits: 2, maximumFractionDigits: 2 });
const MESES = ['janeiro', 'fevereiro', 'março', 'abril', 'maio', 'junho', 'julho', 'agosto', 'setembro', 'outubro', 'novembro', 'dezembro'];
const ymNow = () => { const d = new Date(); return d.getFullYear() + '-' + String(d.getMonth() + 1).padStart(2, '0'); };
const ymAdd = (ym, k) => { const [y, m] = ym.split('-').map(Number); const d = new Date(y, m - 1 + k, 1); return d.getFullYear() + '-' + String(d.getMonth() + 1).padStart(2, '0'); };
const ymLabel = (ym) => { const [y, m] = ym.split('-').map(Number); const n = MESES[m - 1]; return n[0].toUpperCase() + n.slice(1) + ' de ' + y; };
const ymShort = (ym) => MESES[Number(ym.slice(5)) - 1].slice(0, 3);
const todayStr = () => { const d = new Date(); return d.getFullYear() + '-' + String(d.getMonth() + 1).padStart(2, '0') + '-' + String(d.getDate()).padStart(2, '0'); };
const dayLabel = (iso) => { const [y, m, d] = iso.split('-').map(Number); const w = ['dom', 'seg', 'ter', 'qua', 'qui', 'sex', 'sáb'][new Date(y, m - 1, d).getDay()]; return w + ', ' + String(d).padStart(2, '0') + '/' + String(m).padStart(2, '0'); };
const dateBR = (iso) => (iso ? iso.split('-').reverse().join('/') : '');
const initials = (s) => String(s || '?').trim().split(/\s+/).slice(0, 2).map((x) => x[0]).join('').toUpperCase();
const ICONS = {
  home: '<path d="M3 11l9-8 9 8M5 10v10h14V10"/>', list: '<path d="M8 6h13M8 12h13M8 18h13M3 6h.01M3 12h.01M3 18h.01"/>',
  card: '<rect x="2" y="5" width="20" height="14" rx="2"/><path d="M2 10h20"/>', target: '<circle cx="12" cy="12" r="9"/><circle cx="12" cy="12" r="4"/>',
  chart: '<path d="M4 20V10M10 20V4M16 20v-8M22 20H2"/>', bank: '<path d="M3 10l9-6 9 6M5 10v8M10 10v8M14 10v8M19 10v8M3 21h18"/>',
  gear: '<circle cx="12" cy="12" r="3"/><path d="M19 12a7 7 0 0 0-.1-1.2l2-1.6-2-3.4-2.4 1a7 7 0 0 0-2-1.2L14 3h-4l-.4 2.6a7 7 0 0 0-2 1.2l-2.4-1-2 3.4 2 1.6A7 7 0 0 0 5 12a7 7 0 0 0 .1 1.2l-2 1.6 2 3.4 2.4-1a7 7 0 0 0 2 1.2L10 21h4l.4-2.6a7 7 0 0 0 2-1.2l2.4 1 2-3.4-2-1.6c.1-.4.2-.8.2-1.2z"/>',
  plus: '<path d="M12 5v14M5 12h14"/>', more: '<path d="M5 12h.01M12 12h.01M19 12h.01"/>', search: '<circle cx="11" cy="11" r="7"/><path d="M21 21l-4-4"/>',
  left: '<path d="M15 6l-6 6 6 6"/>', right: '<path d="M9 6l6 6-6 6"/>', sync: '<path d="M21 12a9 9 0 0 1-15.5 6.2L3 16M3 12A9 9 0 0 1 18.5 5.8L21 8M21 3v5h-5M3 21v-5h5"/>'
};
const ic = (n, s = 22) => '<svg width="' + s + '" height="' + s + '" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="1.8" stroke-linecap="round" stroke-linejoin="round" aria-hidden="true">' + ICONS[n] + '</svg>';

function toast(msg, bad) {
  const t = document.createElement('div');
  t.className = 'toast' + (bad ? ' err' : ''); t.setAttribute('role', bad ? 'alert' : 'status'); t.textContent = msg;
  document.body.appendChild(t); setTimeout(() => t.remove(), bad ? 6000 : 3000);
}

/* ---------- estado ---------- */
const S = { token: null, user: null, groups: [], gid: localStorage.getItem('cx_gid') || '', mes: ymNow(), view: 'painel', cats: [], contas: [], membros: [], filtro: { q: '', tipo: '', conta: '', revisar: false }, installEvt: null };
const group = () => S.groups.filter((g) => g.id === S.gid)[0];
const canEdit = () => { const g = group(); return g && g.papel !== 'leitor'; };
const isOwner = () => { const g = group(); return g && g.papel === 'dono'; };
const catOf = (id) => S.cats.filter((c) => c.id === id)[0];
const accOf = (id) => S.contas.filter((c) => c.id === id)[0];

/* ---------- API ---------- */
async function api(action, p) {
  p = Object.assign({}, p || {});
  if (!('grupo' in p) && S.gid) p.grupo = S.gid;
  let r;
  try {
    if (DEMO) r = await window.DemoServer.call(S.token, action, p);
    else {
      const res = await fetch(CFG.API_URL, { method: 'POST', headers: { 'Content-Type': 'text/plain;charset=utf-8' }, body: JSON.stringify({ token: S.token, action, p }) });
      r = await res.json();
    }
  } catch (e) { throw { code: 'NET', message: 'Sem conexão com o servidor. Tente novamente.' }; }
  if (!r.ok) {
    if (r.code === 'AUTH') { logout(true); }
    throw { code: r.code, message: r.error || 'Erro inesperado.' };
  }
  return r.data;
}
const fail = (e) => { if (e && e.code !== 'AUTH') toast(e.message || 'Erro inesperado.', true); };

/* ---------- login ---------- */
function saveSession(tok) { S.token = tok; try { sessionStorage.setItem('cx_tok', tok); } catch (e) { /* ignore */ } }
function logout(expired) {
  S.token = null; S.user = null; try { sessionStorage.removeItem('cx_tok'); } catch (e) { /* ignore */ }
  renderLogin(expired ? 'Sua sessão expirou. Entre novamente.' : '');
}
function jwtExp(t) { try { return JSON.parse(atob(t.split('.')[1].replace(/-/g, '+').replace(/_/g, '/'))).exp * 1000; } catch (e) { return 0; } }

function renderLogin(msg) {
  $root.innerHTML = '<div class="hero"><section class="left"><div class="brand"><span class="logo">C</span>Caixa</div><h1>Finanças da casa, num só lugar.</h1><p>Lançamentos, cartões, orçamentos e bancos conectados (Open Finance) — compartilhados com quem você quiser, no seu próprio Google Sheets.</p></section>' +
    '<section class="right"><div class="box"><h2 style="font-size:24px">Entrar</h2><p class="muted small" style="margin:0">Use sua conta Google. Só ela é usada para identificar você.</p>' +
    (msg ? '<div class="card warn small" role="alert">' + esc(msg) + '</div>' : '') +
    '<div id="gbtn"></div>' + (DEMO ? '<button class="btn primary block" id="demo-in">Entrar no modo demonstração</button><p class="muted small" style="margin:0">Dados fictícios; somem ao recarregar a página.</p>' : '') +
    '</div></section></div>';
  if (DEMO) { document.getElementById('demo-in').onclick = () => { saveSession('demo'); boot(); }; return; }
  loadGIS(() => {
    google.accounts.id.initialize({ client_id: CFG.GOOGLE_CLIENT_ID, callback: (r) => { saveSession(r.credential); boot(); }, auto_select: true });
    google.accounts.id.renderButton(document.getElementById('gbtn'), { theme: 'outline', size: 'large', text: 'signin_with', locale: 'pt-BR', width: 320 });
  });
}
function loadGIS(cb) {
  if (window.google && google.accounts) return cb();
  const s = document.createElement('script'); s.src = 'https://accounts.google.com/gsi/client'; s.async = true; s.onload = cb;
  s.onerror = () => { document.getElementById('gbtn').innerHTML = '<div class="card warn small">Não foi possível carregar o login do Google.</div>'; };
  document.head.appendChild(s);
}

/* ---------- boot ---------- */
async function boot() {
  if (!S.token) { try { S.token = sessionStorage.getItem('cx_tok'); } catch (e) { /* ignore */ } }
  if (!S.token || (!DEMO && jwtExp(S.token) < Date.now() + 30000)) { S.token = null; return renderLogin(''); }
  $root.innerHTML = '<div class="spin">Carregando…</div>';
  try {
    const me = await api('me', {});
    S.user = me.user; S.groups = me.groups;
    if (!S.groups.length) return renderWalletPicker();
    if (!group()) S.gid = S.groups[0].id;
    localStorage.setItem('cx_gid', S.gid);
    await loadRefs();
    shell(); route();
  } catch (e) { if (e.code !== 'AUTH') { $root.innerHTML = '<div class="main"><div class="card warn" role="alert">' + esc(e.message) + '</div><button class="btn" onclick="location.reload()">Tentar de novo</button></div>'; } }
}
async function loadRefs() {
  const [cats, contas] = await Promise.all([api('categoriesList'), api('accountsList')]);
  S.cats = cats; S.contas = contas;
}

/* ---------- carteiras ---------- */
function renderWalletPicker() {
  $root.innerHTML = '<div class="hero"><section class="right" style="background:#fff"><div class="box"><div class="brand" style="color:var(--ink)"><span class="logo">C</span>Caixa</div>' +
    '<h2 style="font-size:24px">Olá, ' + esc((S.user.nome || '').split(' ')[0]) + '</h2><p class="muted" style="margin:0">Uma carteira reúne contas, lançamentos e pessoas. Crie a sua ou entre numa que você foi convidado.</p>' +
    '<div class="wallets">' + S.groups.map((g) => '<button class="wcard" data-g="' + esc(g.id) + '"><span class="ico">' + esc(initials(g.nome)) + '</span><span class="grow"><b>' + esc(g.nome) + '</b><br><span class="muted small">' + esc(g.papel) + '</span></span></button>').join('') + '</div>' +
    '<form id="fc" class="col"><label class="field">Nome da nova carteira<input name="nome" maxlength="60" placeholder="Ex.: Casa Silva" required></label><button class="btn primary block">Criar carteira</button></form>' +
    '<form id="fj" class="col"><label class="field">Código de convite<input name="codigo" maxlength="12" placeholder="CX-XXXXXX" autocapitalize="characters" required></label><button class="btn block">Entrar com código</button></form>' +
    '<button class="btn ghost" id="out">Sair</button></div></section></div>';
  $root.querySelectorAll('[data-g]').forEach((b) => (b.onclick = () => { S.gid = b.dataset.g; localStorage.setItem('cx_gid', S.gid); boot(); }));
  document.getElementById('fc').onsubmit = async (e) => { e.preventDefault(); try { const r = await api('groupCreate', { grupo: '', nome: e.target.nome.value }); S.gid = r.id; localStorage.setItem('cx_gid', r.id); boot(); } catch (x) { fail(x); } };
  document.getElementById('fj').onsubmit = async (e) => { e.preventDefault(); try { const r = await api('groupJoin', { grupo: '', codigo: e.target.codigo.value }); S.gid = r.id; localStorage.setItem('cx_gid', r.id); boot(); } catch (x) { fail(x); } };
  document.getElementById('out').onclick = () => logout(false);
}

/* ---------- casca / navegação ---------- */
const NAV = [['painel', 'Painel', 'home'], ['transacoes', 'Transações', 'list'], ['contas', 'Contas e cartões', 'card'], ['orcamentos', 'Orçamentos e metas', 'target'], ['relatorios', 'Relatórios', 'chart'], ['bancos', 'Bancos conectados', 'bank'], ['config', 'Configurações', 'gear']];
function shell() {
  const g = group();
  $root.innerHTML = '<div class="app"><aside class="side"><div class="brand"><span class="logo">C</span>Caixa</div>' +
    '<button class="wallet" id="wsw"><small>Carteira</small><b>' + esc(g.nome) + ' ▾</b></button>' +
    '<nav class="nav" aria-label="Principal">' + NAV.map((n) => '<a href="#/' + n[0] + '" data-v="' + n[0] + '">' + ic(n[2], 20) + n[1] + '</a>').join('') + '</nav>' +
    '<div class="me"><span class="avatar">' + (S.user.foto ? '<img alt="" referrerpolicy="no-referrer" src="' + esc(S.user.foto) + '">' : esc(initials(S.user.nome))) + '</span><span class="grow"><b>' + esc(S.user.nome) + '</b><br><span class="small" style="color:#9FB8AD">' + esc(g.papel) + '</span></span><button class="btn ghost sm" id="out" style="color:#9FB8AD">Sair</button></div></aside>' +
    '<main class="main" id="main" tabindex="-1"></main></div>' +
    '<nav class="bottom" aria-label="Principal"><a href="#/painel" data-v="painel">' + ic('home') + 'Início</a><a href="#/transacoes" data-v="transacoes">' + ic('list') + 'Lançam.</a>' +
    (canEdit() ? '<button class="fab" id="fab" aria-label="Novo lançamento">' + ic('plus', 26) + '</button>' : '') +
    '<a href="#/contas" data-v="contas">' + ic('card') + 'Cartões</a><a href="#/mais" data-v="mais">' + ic('more') + 'Mais</a></nav>';
  document.getElementById('wsw').onclick = walletSwitcher;
  document.getElementById('out').onclick = () => logout(false);
  const fab = document.getElementById('fab'); if (fab) fab.onclick = () => txModal();
}
function walletSwitcher() {
  modal('Trocar de carteira', '<div class="wallets">' + S.groups.map((g) => '<button class="wcard" data-g="' + esc(g.id) + '"><span class="ico">' + esc(initials(g.nome)) + '</span><span class="grow"><b>' + esc(g.nome) + '</b><br><span class="muted small">' + esc(g.papel) + '</span></span></button>').join('') + '</div>' +
    '<button class="btn" id="newg">Criar ou entrar em outra carteira</button>', (m) => {
      m.querySelectorAll('[data-g]').forEach((b) => (b.onclick = () => { S.gid = b.dataset.g; localStorage.setItem('cx_gid', S.gid); closeModal(); boot(); }));
      m.querySelector('#newg').onclick = () => { closeModal(); renderWalletPicker(); };
    });
}
const MAIN = () => document.getElementById('main');
function loading() { MAIN().innerHTML = '<div class="spin">Carregando…</div>'; }
function route() {
  const v = (location.hash.replace(/^#\//, '') || 'painel').split('?')[0];
  S.view = VIEWS[v] ? v : 'painel';
  document.querySelectorAll('[data-v]').forEach((a) => { if (a.dataset.v === S.view || (S.view !== 'painel' && S.view !== 'transacoes' && S.view !== 'contas' && a.dataset.v === 'mais' && a.closest('.bottom'))) a.setAttribute('aria-current', 'page'); else a.removeAttribute('aria-current'); });
  loading(); VIEWS[S.view]().catch(fail);
}
window.addEventListener('hashchange', () => { if (S.token && S.user && group()) route(); });

/* ---------- modal ---------- */
let lastFocus = null;
function modal(title, html, wire) {
  closeModal(); lastFocus = document.activeElement;
  const d = document.createElement('div'); d.className = 'scrim'; d.id = 'scrim';
  d.innerHTML = '<div class="sheet" role="dialog" aria-modal="true" aria-label="' + esc(title) + '"><div class="row"><h2 class="grow" style="font-size:18px">' + esc(title) + '</h2><button class="btn ghost sm" id="mx" aria-label="Fechar">✕</button></div>' + html + '</div>';
  document.body.appendChild(d);
  d.onclick = (e) => { if (e.target === d) closeModal(); };
  d.querySelector('#mx').onclick = closeModal;
  d.addEventListener('keydown', (e) => { if (e.key === 'Escape') closeModal(); });
  const f = d.querySelector('input:not([type=hidden]),select,button.btn.primary'); if (f) f.focus();
  if (wire) wire(d);
}
function closeModal() { const d = document.getElementById('scrim'); if (d) { d.remove(); if (lastFocus && lastFocus.focus) lastFocus.focus(); } }
const opts = (list, sel, ph) => (ph ? '<option value="">' + esc(ph) + '</option>' : '') + list.map((x) => '<option value="' + esc(x.id) + '"' + (x.id === sel ? ' selected' : '') + '>' + esc(x.nome) + '</option>').join('');
function monthBar() {
  return '<div class="row"><button class="btn sm" id="mp" aria-label="Mês anterior">' + ic('left', 18) + '</button><b style="min-width:150px;text-align:center;text-transform:none">' + esc(ymLabel(S.mes)) + '</b><button class="btn sm" id="mn" aria-label="Próximo mês">' + ic('right', 18) + '</button></div>';
}
function wireMonth(fn) { document.getElementById('mp').onclick = () => { S.mes = ymAdd(S.mes, -1); fn(); }; document.getElementById('mn').onclick = () => { S.mes = ymAdd(S.mes, 1); fn(); }; }
function txRow(t, onclickAttr) {
  const c = catOf(t.categoria_id), a = accOf(t.conta_id), sign = t.tipo === 'receita' ? '+' : t.tipo === 'despesa' ? '−' : '';
  const cls = t.tipo === 'receita' ? 'inc' : t.tipo === 'despesa' ? 'exp' : 'muted';
  return '<button class="item" ' + onclickAttr + '><span class="ico" style="background:' + esc(c ? c.cor + '22' : '#EEF2F0') + ';color:' + esc(c ? c.cor : '#33463E') + '">' + esc(initials(c ? c.nome : t.tipo === 'transferencia' ? 'TR' : '?')) + '</span>' +
    '<span class="grow"><b>' + esc(t.descricao) + '</b>' + (t.parcela ? ' <span class="badge">' + esc(t.parcela) + '</span>' : '') + (t.revisar ? ' <span class="badge warn">Revisar</span>' : '') + (t.origem === 'pluggy' ? ' <span class="badge info">Banco</span>' : '') + (t.pago ? '' : ' <span class="badge">Pendente</span>') +
    '<br><span class="muted small">' + esc(c ? c.nome : t.tipo === 'transferencia' ? 'Transferência' : 'Sem categoria') + ' · ' + esc(a ? a.nome : '') + '</span></span>' +
    '<b class="' + cls + '">' + sign + ' ' + esc(num(t.valor)) + '</b></button>';
}

/* ---------- views ---------- */
const VIEWS = {};

VIEWS.painel = async function () {
  const d = await api('dashboard', { mes: S.mes });
  const max = Math.max(1, ...d.serie.map((s) => Math.max(s.receitas, s.despesas)));
  const tot = d.porCategoria.reduce((s, c) => s + c.valor, 0), grads = []; let acc = 0;
  d.porCategoria.forEach((c) => { const a = (acc / (tot || 1)) * 360, b = ((acc + c.valor) / (tot || 1)) * 360; grads.push(c.cor + ' ' + a + 'deg ' + b + 'deg'); acc += c.valor; });
  const lista = (await api('txList', { mes: S.mes })).itens.slice(0, 6);
  MAIN().innerHTML = '<div class="head"><div><h1>Painel</h1><span class="muted">' + esc(group().nome) + '</span></div><div class="tools">' + monthBar() + (canEdit() ? '<button class="btn primary only-d" id="nt">+ Novo lançamento</button>' : '') + '</div></div>' +
    (d.paraRevisar ? '<a class="card warn" style="text-decoration:none;color:inherit;flex-direction:row;align-items:center" href="#/transacoes" id="rev"><b class="grow">' + d.paraRevisar + ' lançamento(s) do banco para revisar</b><span>Revisar →</span></a>' : '') +
    '<div class="grid g4"><div class="card dark"><span class="small" style="color:#B9CBC3">Saldo total</span><span class="kpi">' + esc(brl(d.saldoTotal)) + '</span></div>' +
    '<div class="card"><span class="muted small">Receitas</span><span class="kpi inc">' + esc(brl(d.receitas)) + '</span></div>' +
    '<div class="card"><span class="muted small">Despesas</span><span class="kpi exp">' + esc(brl(d.despesas)) + '</span></div>' +
    '<div class="card"><span class="muted small">Resultado do mês</span><span class="kpi ' + (d.resultado >= 0 ? 'inc' : 'exp') + '">' + esc(brl(d.resultado)) + '</span></div></div>' +
    '<div class="grid g2"><div class="card"><h2>Receitas × despesas</h2><div class="cols">' + d.serie.map((s) => '<div><i style="height:' + (s.receitas / max) * 100 + '%;background:#2FA37B" title="Receitas ' + esc(brl(s.receitas)) + '"></i><i style="height:' + (s.despesas / max) * 100 + '%;background:#B23C0B" title="Despesas ' + esc(brl(s.despesas)) + '"></i></div>').join('') + '</div><div class="labels">' + d.serie.map((s) => '<span>' + esc(ymShort(s.mes)) + '</span>').join('') + '</div><div class="row small muted"><span class="dot" style="background:#2FA37B"></span>Receitas <span class="dot" style="background:#B23C0B"></span>Despesas</div></div>' +
    '<div class="card"><h2>Despesas por categoria</h2>' + (tot ? '<div class="row wrap"><div class="donut" style="background:conic-gradient(' + grads.join(',') + ')" role="img" aria-label="Gráfico de despesas por categoria"><div><b>' + esc(brl(tot)) + '</b>no mês</div></div><div class="grow col" style="gap:8px;min-width:160px">' + d.porCategoria.slice(0, 6).map((c) => '<div class="row small"><span class="dot" style="background:' + esc(c.cor) + '"></span><span class="grow">' + esc(c.nome) + '</span><b>' + esc(brl(c.valor)) + '</b></div>').join('') + '</div></div>' : '<div class="empty">Sem despesas neste mês.</div>') + '</div></div>' +
    '<div class="grid g2"><div class="card"><div class="row"><h2 class="grow">Últimos lançamentos</h2><a href="#/transacoes" class="small">Ver todos</a></div>' + (lista.length ? lista.map((t) => txRow(t, 'data-tx="' + esc(t.id) + '"')).join('') : '<div class="empty">Nenhum lançamento neste mês.</div>') + '</div>' +
    '<div class="col"><div class="card"><h2>Orçamentos</h2>' + (d.orcamentos.length ? d.orcamentos.map((o) => '<div class="col" style="gap:6px"><div class="row small"><b class="grow">' + esc(o.nome) + '</b><span class="' + (o.pct >= 100 ? 'exp' : 'muted') + '">' + esc(brl(o.gasto)) + ' / ' + esc(brl(o.limite)) + '</span></div><div class="bar"><i style="width:' + Math.min(100, o.pct) + '%;' + (o.pct >= 100 ? 'background:#B23C0B' : '') + '"></i></div></div>').join('') : '<div class="empty">Defina limites por categoria em Orçamentos.</div>') + '</div>' +
    '<div class="card"><h2>Próximos vencimentos</h2>' + (d.proximos.length ? d.proximos.map((t) => '<div class="row small"><span class="grow"><b>' + esc(t.descricao) + '</b><br><span class="muted">' + esc(dateBR(t.data)) + '</span></span><b class="exp">' + esc(brl(t.valor)) + '</b></div>').join('') : '<div class="empty">Nada pendente.</div>') + '</div></div></div>';
  wireMonth(route);
  const nt = document.getElementById('nt'); if (nt) nt.onclick = () => txModal();
  MAIN().querySelectorAll('[data-tx]').forEach((b) => (b.onclick = () => openTx(b.dataset.tx, lista)));
};
function openTx(id, list) { const t = list.filter((x) => x.id === id)[0]; if (t) txModal(t); }

VIEWS.transacoes = async function () {
  const f = S.filtro;
  const r = await api('txList', { mes: S.mes, q: f.q, tipo: f.tipo, conta_id: f.conta, revisar: f.revisar });
  const byDay = {}; r.itens.forEach((t) => { (byDay[t.data] = byDay[t.data] || []).push(t); });
  const days = Object.keys(byDay).sort().reverse();
  MAIN().innerHTML = '<div class="head"><div><h1>Transações</h1><span class="muted">' + r.total + ' lançamento(s) · receitas <b class="inc">' + esc(brl(r.receitas)) + '</b> · despesas <b class="exp">' + esc(brl(r.despesas)) + '</b></span></div><div class="tools">' + monthBar() + (canEdit() ? '<button class="btn primary only-d" id="nt">+ Novo lançamento</button>' : '') + '</div></div>' +
    '<div class="card"><div class="tools"><label class="search grow"><span class="sr">Buscar</span>' + ic('search', 18) + '<input id="q" placeholder="Buscar por descrição" value="' + esc(f.q) + '"></label>' +
    '<select class="btn" id="fc" aria-label="Conta"><option value="">Todas as contas</option>' + opts(S.contas, f.conta) + '</select></div>' +
    '<div class="chips" role="group" aria-label="Filtros">' + [['', 'Todos'], ['despesa', 'Despesas'], ['receita', 'Receitas'], ['transferencia', 'Transferências']].map((x) => '<button class="chip" data-t="' + x[0] + '" aria-pressed="' + (f.tipo === x[0] && !f.revisar) + '">' + x[1] + '</button>').join('') + '<button class="chip" data-t="rev" aria-pressed="' + f.revisar + '">Para revisar</button></div>' +
    (f.revisar && r.itens.length && canEdit() ? '<button class="btn" id="confirmall">Confirmar todos os ' + r.itens.length + '</button>' : '') +
    (days.length ? days.map((d) => '<div class="day"><span>' + esc(dayLabel(d)) + '</span><span>' + esc(brl(byDay[d].reduce((s, t) => s + (t.tipo === 'receita' ? t.valor : t.tipo === 'despesa' ? -t.valor : 0), 0))) + '</span></div>' + byDay[d].map((t) => txRow(t, 'data-tx="' + esc(t.id) + '"')).join('')).join('') : '<div class="empty">Nenhum lançamento encontrado.</div>') +
    (r.total > r.itens.length ? '<div class="empty small">Mostrando os primeiros ' + r.itens.length + '. Use a busca para refinar.</div>' : '') + '</div>';
  wireMonth(route);
  let timer; document.getElementById('q').oninput = (e) => { f.q = e.target.value; clearTimeout(timer); timer = setTimeout(() => { VIEWS.transacoes().then(() => { const q = document.getElementById('q'); q.focus(); q.setSelectionRange(q.value.length, q.value.length); }); }, 350); };
  document.getElementById('fc').onchange = (e) => { f.conta = e.target.value; route(); };
  MAIN().querySelectorAll('[data-t]').forEach((b) => (b.onclick = () => { if (b.dataset.t === 'rev') { f.revisar = !f.revisar; f.tipo = ''; } else { f.tipo = b.dataset.t; f.revisar = false; } route(); }));
  const nt = document.getElementById('nt'); if (nt) nt.onclick = () => txModal();
  const ca = document.getElementById('confirmall'); if (ca) ca.onclick = async () => { try { const x = await api('txConfirm', { ids: r.itens.map((t) => t.id) }); toast(x.confirmados + ' confirmado(s)'); route(); } catch (e) { fail(e); } };
  MAIN().querySelectorAll('[data-tx]').forEach((b) => (b.onclick = () => openTx(b.dataset.tx, r.itens)));
};

function txModal(t) {
  const edit = !!t, imp = edit && t.origem === 'pluggy', ro = !canEdit();
  let tipo = edit ? t.tipo : 'despesa';
  const form = () => '<div class="tabs" role="tablist">' + [['despesa', 'Despesa'], ['receita', 'Receita'], ['transferencia', 'Transferência']].map((x) => '<button type="button" role="tab" data-tp="' + x[0] + '" aria-selected="' + (tipo === x[0]) + '"' + (imp ? ' disabled' : '') + '>' + x[1] + '</button>').join('') + '</div>' +
    '<form id="tf" class="col"><label class="field amount">Valor (R$)<input name="valor" inputmode="decimal" placeholder="0,00" value="' + (edit ? esc(num(t.valor)) : '') + '"' + (imp ? ' disabled' : '') + ' required></label>' +
    '<label class="field">Descrição<input name="descricao" maxlength="110" value="' + esc(edit ? t.descricao : '') + '" required></label>' +
    '<div class="grid" style="grid-template-columns:1fr 1fr"><label class="field">Data<input type="date" name="data" value="' + esc(edit ? t.data : todayStr()) + '"' + (imp ? ' disabled' : '') + ' required></label>' +
    '<label class="field">' + (tipo === 'transferencia' ? 'Conta de origem' : 'Conta') + '<select name="conta_id"' + (imp ? ' disabled' : '') + '>' + opts(S.contas, edit ? t.conta_id : (S.contas[0] || {}).id) + '</select></label></div>' +
    (tipo === 'transferencia' ? '<label class="field">Conta de destino<select name="conta_destino"' + (imp ? ' disabled' : '') + '>' + opts(S.contas.filter((c) => !edit || c.id !== t.conta_id), edit ? t.conta_destino : '') + '</select></label>' :
      '<label class="field">Categoria<select name="categoria_id">' + opts(S.cats.filter((c) => c.tipo === tipo), edit ? t.categoria_id : '', 'Sem categoria') + '</select></label>') +
    '<div class="row"><button type="button" class="toggle" id="pago" role="switch" aria-checked="' + (edit ? !!t.pago : true) + '" aria-label="Já foi pago/recebido"' + (imp ? ' disabled' : '') + '><i></i></button><span>Já foi pago/recebido</span></div>' +
    (!edit ? '<label class="field">Parcelas (1 = à vista)<input name="parcelas" type="number" min="1" max="48" value="1"></label>' : '') +
    (imp ? '<div class="card ok small">Lançamento importado do banco: só categoria e descrição podem ser alterados.</div>' : '') +
    (ro ? '' : '<button class="btn primary block">' + (edit ? 'Salvar' : 'Adicionar') + '</button>') + (edit && !imp && !ro ? '<button type="button" class="btn danger block" id="del">Excluir</button>' : '') + '</form>';
  const wire = (m) => {
    m.querySelectorAll('[data-tp]').forEach((b) => (b.onclick = () => { if (imp) return; const keep = Object.fromEntries(new FormData(m.querySelector('#tf'))); tipo = b.dataset.tp; render(keep); }));
    const pg = m.querySelector('#pago'); pg.onclick = () => pg.setAttribute('aria-checked', pg.getAttribute('aria-checked') !== 'true');
    const del = m.querySelector('#del');
    if (del) del.onclick = async () => { if (!confirm('Excluir este lançamento?')) return; try { await api('txDelete', { id: t.id }); toast('Excluído'); closeModal(); await loadRefs(); route(); } catch (e) { fail(e); } };
    m.querySelector('#tf').onsubmit = async (e) => {
      e.preventDefault(); if (ro) return;
      const fd = Object.fromEntries(new FormData(e.target)), valor = parseFloat(String(fd.valor || '').replace(/\./g, '').replace(',', '.'));
      const tx = { descricao: fd.descricao, categoria_id: fd.categoria_id || '' };
      if (!imp) Object.assign(tx, { tipo, valor, data: fd.data, conta_id: fd.conta_id, conta_destino: fd.conta_destino || '', pago: pg.getAttribute('aria-checked') === 'true' });
      if (edit) tx.id = t.id; else tx.parcelas = Number(fd.parcelas) || 1;
      try { await api('txSave', { tx }); toast(edit ? 'Salvo' : 'Lançamento adicionado'); closeModal(); await loadRefs(); route(); } catch (x) { fail(x); }
    };
  };
  function render(keep) {
    const m = document.getElementById('scrim'); const sheet = m.querySelector('.sheet');
    sheet.querySelectorAll(':scope > :not(:first-child)').forEach((n) => n.remove());
    sheet.insertAdjacentHTML('beforeend', form());
    if (keep) { const f = sheet.querySelector('#tf'); ['valor', 'descricao', 'data'].forEach((k) => { if (keep[k] != null && f[k]) f[k].value = keep[k]; }); }
    wire(sheet);
  }
  modal(edit ? 'Editar lançamento' : 'Novo lançamento', form(), wire);
}

VIEWS.contas = async function () {
  await loadRefs();
  const nao = S.contas.filter((c) => c.tipo !== 'cartao'), cart = S.contas.filter((c) => c.tipo === 'cartao');
  const sum = nao.reduce((s, c) => s + c.saldo, 0);
  const card = (c) => '<button class="item" data-ac="' + esc(c.id) + '"><span class="ico">' + (c.tipo === 'cartao' ? ic('card', 18) : ic('bank', 18)) + '</span><span class="grow"><b>' + esc(c.nome) + '</b>' + (c.origem === 'pluggy' ? ' <span class="badge info">Banco</span>' : '') + '<br><span class="muted small">' + esc(c.tipo) + (c.tipo === 'cartao' && c.limite ? ' · limite ' + esc(brl(c.limite)) : '') + '</span></span><b class="' + (c.saldo < 0 ? 'exp' : '') + '">' + esc(brl(c.saldo)) + '</b></button>';
  MAIN().innerHTML = '<div class="head"><div><h1>Contas e cartões</h1><span class="muted">Saldo em contas: <b>' + esc(brl(sum)) + '</b></span></div><div class="tools">' + (canEdit() ? '<button class="btn primary" id="na">+ Nova conta</button>' : '') + '<a class="btn" href="#/bancos">Conectar banco</a></div></div>' +
    '<div class="grid g2"><div class="card"><h2>Contas</h2>' + (nao.length ? nao.map(card).join('') : '<div class="empty">Nenhuma conta ainda.</div>') + '</div><div class="card"><h2>Cartões de crédito</h2>' + (cart.length ? cart.map(card).join('') : '<div class="empty">Nenhum cartão cadastrado.</div>') + '</div></div>';
  const na = document.getElementById('na'); if (na) na.onclick = () => accModal();
  MAIN().querySelectorAll('[data-ac]').forEach((b) => (b.onclick = () => accModal(accOf(b.dataset.ac))));
};
function accModal(a) {
  const edit = !!a, imp = edit && a.origem === 'pluggy';
  modal(edit ? 'Editar conta' : 'Nova conta', '<form id="af" class="col"><label class="field">Nome<input name="nome" maxlength="60" value="' + esc(edit ? a.nome : '') + '" required></label>' +
    '<label class="field">Tipo<select name="tipo"' + (imp ? ' disabled' : '') + '>' + [['corrente', 'Conta corrente'], ['poupanca', 'Poupança'], ['dinheiro', 'Dinheiro'], ['cartao', 'Cartão de crédito']].map((x) => '<option value="' + x[0] + '"' + (edit && a.tipo === x[0] ? ' selected' : '') + '>' + x[1] + '</option>').join('') + '</select></label>' +
    (imp ? '<div class="card ok small">Conta sincronizada do banco: o saldo vem da instituição.</div>' : '<label class="field">Saldo inicial (R$)<input name="saldo_inicial" inputmode="decimal" value="0"></label><label class="field">Limite do cartão (R$, opcional)<input name="limite" inputmode="decimal" value="' + (edit && a.limite ? num(a.limite) : '') + '"></label>') +
    (canEdit() ? '<button class="btn primary block">Salvar</button>' : '') + '</form>', (m) => {
      m.querySelector('#af').onsubmit = async (e) => {
        e.preventDefault(); const fd = Object.fromEntries(new FormData(e.target)), pn = (s) => parseFloat(String(s || '0').replace(/\./g, '').replace(',', '.')) || 0;
        try { await api('accountSave', { conta: { id: edit ? a.id : undefined, nome: fd.nome, tipo: imp ? a.tipo : fd.tipo, saldo_inicial: pn(fd.saldo_inicial), limite: pn(fd.limite) } }); toast('Salvo'); closeModal(); route(); } catch (x) { fail(x); }
      };
    });
}

VIEWS.orcamentos = async function () {
  const [orcs, metas] = await Promise.all([api('budgetsList', { mes: S.mes }), api('goalsList')]);
  MAIN().innerHTML = '<div class="head"><div><h1>Orçamentos e metas</h1></div><div class="tools">' + monthBar() + '</div></div>' +
    '<div class="grid g2"><div class="card"><div class="row"><h2 class="grow">Limites do mês</h2>' + (canEdit() ? '<button class="btn sm" id="nb">+ Definir limite</button>' : '') + '</div>' +
    (orcs.length ? orcs.map((o) => '<div class="col" style="gap:6px"><div class="row small"><b class="grow">' + esc(o.nome) + '</b><span class="' + (o.pct >= 100 ? 'exp' : 'muted') + '">' + esc(brl(o.gasto)) + ' de ' + esc(brl(o.limite)) + ' (' + o.pct + '%)</span>' + (canEdit() ? '<button class="btn ghost sm" data-eb="' + esc(o.id) + '">Editar</button>' : '') + '</div><div class="bar"><i style="width:' + Math.min(100, o.pct) + '%;' + (o.pct >= 100 ? 'background:#B23C0B' : o.pct >= 80 ? 'background:#E9A23B' : '') + '"></i></div></div>').join('') : '<div class="empty">Nenhum limite definido.</div>') + '</div>' +
    '<div class="card"><div class="row"><h2 class="grow">Metas</h2>' + (canEdit() ? '<button class="btn sm" id="ng">+ Nova meta</button>' : '') + '</div>' +
    (metas.length ? metas.map((g) => '<div class="col" style="gap:6px"><div class="row small"><b class="grow">' + esc(g.nome) + '</b><span class="muted">' + esc(brl(g.guardado)) + ' de ' + esc(brl(g.alvo)) + (g.prazo ? ' · até ' + esc(dateBR(g.prazo)) : '') + '</span></div><div class="bar"><i style="width:' + g.pct + '%"></i></div>' + (canEdit() ? '<div class="row"><button class="btn sm" data-dep="' + esc(g.id) + '">+ Guardar</button><button class="btn ghost sm" data-eg="' + esc(g.id) + '">Editar</button></div>' : '') + '</div>').join('') : '<div class="empty">Crie uma meta para começar a juntar dinheiro.</div>') + '</div></div>';
  wireMonth(route);
  const despCats = S.cats.filter((c) => c.tipo === 'despesa');
  const nb = document.getElementById('nb'); if (nb) nb.onclick = () => budgetModal(despCats, null);
  MAIN().querySelectorAll('[data-eb]').forEach((b) => (b.onclick = () => budgetModal(despCats, orcs.filter((o) => o.id === b.dataset.eb)[0])));
  const ng = document.getElementById('ng'); if (ng) ng.onclick = () => goalModal(null);
  MAIN().querySelectorAll('[data-eg]').forEach((b) => (b.onclick = () => goalModal(metas.filter((g) => g.id === b.dataset.eg)[0])));
  MAIN().querySelectorAll('[data-dep]').forEach((b) => (b.onclick = () => depositModal(metas.filter((g) => g.id === b.dataset.dep)[0])));
};
const pnum = (s) => parseFloat(String(s || '0').replace(/\./g, '').replace(',', '.')) || 0;
function budgetModal(cats, o) {
  modal(o ? 'Editar limite' : 'Definir limite', '<form id="bf" class="col"><label class="field">Categoria<select name="categoria_id">' + opts(cats, o && o.categoria_id) + '</select></label><label class="field">Limite mensal (R$)<input name="limite" inputmode="decimal" value="' + (o ? esc(num(o.limite)) : '') + '" required></label><button class="btn primary block">Salvar</button>' + (o ? '<button type="button" class="btn danger block" id="bd">Remover limite</button>' : '') + '</form>', (m) => {
    m.querySelector('#bf').onsubmit = async (e) => { e.preventDefault(); const fd = Object.fromEntries(new FormData(e.target)); try { await api('budgetSave', { orc: { id: o && o.id, categoria_id: fd.categoria_id, limite: pnum(fd.limite) } }); closeModal(); route(); } catch (x) { fail(x); } };
    const bd = m.querySelector('#bd'); if (bd) bd.onclick = async () => { try { await api('budgetDelete', { id: o.id }); closeModal(); route(); } catch (x) { fail(x); } };
  });
}
function goalModal(g) {
  modal(g ? 'Editar meta' : 'Nova meta', '<form id="gf" class="col"><label class="field">Nome<input name="nome" maxlength="60" value="' + esc(g ? g.nome : '') + '" required></label><label class="field">Valor da meta (R$)<input name="alvo" inputmode="decimal" value="' + (g ? esc(num(g.alvo)) : '') + '" required></label><label class="field">Prazo (opcional)<input type="date" name="prazo" value="' + esc(g ? g.prazo : '') + '"></label><button class="btn primary block">Salvar</button></form>', (m) => {
    m.querySelector('#gf').onsubmit = async (e) => { e.preventDefault(); const fd = Object.fromEntries(new FormData(e.target)); try { await api('goalSave', { meta: { id: g && g.id, nome: fd.nome, alvo: pnum(fd.alvo), prazo: fd.prazo } }); closeModal(); route(); } catch (x) { fail(x); } };
  });
}
function depositModal(g) {
  modal('Guardar em “' + g.nome + '”', '<form id="df" class="col"><label class="field amount">Valor (R$)<input name="valor" inputmode="decimal" placeholder="0,00" required></label><button class="btn primary block">Guardar</button></form>', (m) => {
    m.querySelector('#df').onsubmit = async (e) => { e.preventDefault(); try { await api('goalDeposit', { id: g.id, valor: pnum(e.target.valor.value) }); closeModal(); route(); } catch (x) { fail(x); } };
  });
}

VIEWS.relatorios = async function () {
  const r = await api('report', { mes: S.mes });
  const max = Math.max(1, ...r.porCategoria.map((c) => Math.max(c.atual, c.anterior))), tm = r.porMembro.reduce((s, m) => s + m.total, 0) || 1, ms = Math.max(1, ...r.serie.map((s) => Math.max(s.receitas, s.despesas)));
  MAIN().innerHTML = '<div class="head"><div><h1>Relatórios</h1><span class="muted">Comparativo com ' + esc(ymLabel(r.anterior)) + '</span></div><div class="tools">' + monthBar() + '</div></div>' +
    '<div class="grid g2"><div class="card"><h2>Despesas por categoria</h2>' + (r.porCategoria.length ? '<table class="table"><thead><tr><th>Categoria</th><th class="n">Mês</th><th class="n">Anterior</th><th class="n">Variação</th></tr></thead><tbody>' + r.porCategoria.map((c) => '<tr><td>' + esc(c.nome) + '<div class="bar" style="margin-top:6px"><i style="width:' + (c.atual / max) * 100 + '%"></i></div></td><td class="n">' + esc(brl(c.atual)) + '</td><td class="n muted">' + esc(brl(c.anterior)) + '</td><td class="n ' + (c.variacao > 0 ? 'exp' : c.variacao < 0 ? 'inc' : 'muted') + '">' + (c.variacao == null ? '—' : (c.variacao > 0 ? '+' : '') + String(c.variacao).replace('.', ',') + '%') + '</td></tr>').join('') + '</tbody></table>' : '<div class="empty">Sem despesas neste período.</div>') + '</div>' +
    '<div class="col"><div class="card"><h2>Gasto por pessoa</h2>' + (r.porMembro.length ? r.porMembro.map((m) => '<div class="col" style="gap:6px"><div class="row small"><b class="grow">' + esc(m.nome) + '</b><span>' + esc(brl(m.total)) + '</span></div><div class="bar"><i style="width:' + (m.total / tm) * 100 + '%"></i></div></div>').join('') : '<div class="empty">Sem dados.</div>') + '</div>' +
    '<div class="card"><h2>Últimos 6 meses</h2><div class="cols">' + r.serie.map((s) => '<div><i style="height:' + (s.receitas / ms) * 100 + '%;background:#2FA37B"></i><i style="height:' + (s.despesas / ms) * 100 + '%;background:#B23C0B"></i></div>').join('') + '</div><div class="labels">' + r.serie.map((s) => '<span>' + esc(ymShort(s.mes)) + '</span>').join('') + '</div></div></div></div>';
  wireMonth(route);
};

/* ---- Bancos (MeuPluggy) ---- */
VIEWS.bancos = async function () {
  const st = await api('pluggyStatus', {});
  const connected = st.conexoes.length;
  MAIN().innerHTML = '<div class="head"><div><h1>Bancos conectados</h1><span class="muted">Open Finance via MeuPluggy · uso pessoal · sincroniza 1× por dia</span></div><div class="tools">' + (connected ? '<button class="btn" id="sync">' + ic('sync', 18) + 'Sincronizar agora</button>' : '') + (connected < st.maxConexoes ? '<button class="btn primary" id="add">+ Conectar banco</button>' : '') + '</div></div>' +
    '<div class="card ok small"><p style="margin:0">As conexões e credenciais são <b>suas</b>: cada pessoa conecta os próprios bancos. Importamos só lançamentos já efetivados, marcados “Revisar” para você conferir a categoria.</p></div>' +
    (connected ? '<div class="card"><h2>Suas conexões (' + connected + '/' + st.maxConexoes + ')</h2>' + st.conexoes.map((c) => '<div class="item"><span class="ico">' + ic('bank', 18) + '</span><span class="grow"><b>' + esc(c.apelido) + '</b> ' + (c.expirada ? '<span class="badge bad">Autorização vencida</span>' : '<span class="badge ok">Ativa</span>') + '<br><span class="muted small">Última sincronização: ' + esc(c.ultima_sync ? c.ultima_sync.replace('T', ' ').slice(0, 16) : 'ainda não') + ' · expira em ' + esc(dateBR(c.expira_em)) + '</span></span><button class="btn sm danger" data-rm="' + esc(c.item_id) + '">Desconectar</button></div>').join('') + '</div>' : '<div class="card"><div class="empty">Nenhum banco conectado ainda.</div></div>');
  const sync = document.getElementById('sync');
  if (sync) sync.onclick = async () => { sync.disabled = true; sync.textContent = 'Sincronizando…'; try { const r = await api('pluggySync', {}); toast((r.novos || 0) + ' novo(s) lançamento(s) importado(s)'); await loadRefs(); route(); } catch (e) { fail(e); route(); } };
  const add = document.getElementById('add'); if (add) add.onclick = () => connectModal(st);
  MAIN().querySelectorAll('[data-rm]').forEach((b) => (b.onclick = async () => { if (!confirm('Desconectar este banco? Os lançamentos já importados permanecem.')) return; try { await api('pluggyDisconnect', { item_id: b.dataset.rm }); route(); } catch (e) { fail(e); } }));
};
function connectModal(st) {
  modal('Conectar banco (MeuPluggy)', '<ol class="steps"><li>Em <a href="https://meu.pluggy.ai" target="_blank" rel="noopener">meu.pluggy.ai</a>, conecte seus bancos.</li><li>No <a href="https://dashboard.pluggy.ai" target="_blank" rel="noopener">painel da Pluggy</a>: Applications → seu app → ative o conector MeuPluggy → Demo → Connect Account.</li><li>Copie Client ID, Client Secret e o(s) Item ID(s) e cole abaixo.</li></ol>' +
    '<form id="cf" class="col">' + (st.temCredenciais ? '<div class="card ok small">Suas credenciais já estão salvas. Preencha só se quiser trocá-las.</div>' : '') +
    '<label class="field">Client ID<input name="clientId" autocomplete="off" spellcheck="false"' + (st.temCredenciais ? '' : ' required') + '></label><label class="field">Client Secret<input name="clientSecret" type="password" autocomplete="off"' + (st.temCredenciais ? '' : ' required') + '></label>' +
    '<label class="field">Item ID(s) — um por linha<textarea name="items" rows="3" spellcheck="false" required></textarea></label><label class="field">Apelido (opcional)<input name="apelido" maxlength="40" placeholder="Ex.: Nubank"></label><button class="btn primary block">Conectar</button></form>', (m) => {
      m.querySelector('#cf').onsubmit = async (e) => {
        e.preventDefault(); const f = e.target, ids = f.items.value.split(/[\s,;]+/).filter(Boolean), btn = f.querySelector('button.primary'); btn.disabled = true; btn.textContent = 'Verificando…';
        try { await api('pluggySave', { clientId: f.clientId.value.trim(), clientSecret: f.clientSecret.value.trim(), itemIds: ids, apelidos: ids.map(() => f.apelido.value) }); toast('Banco conectado. Toque em Sincronizar agora.'); closeModal(); route(); } catch (x) { fail(x); btn.disabled = false; btn.textContent = 'Conectar'; }
      };
    });
}

/* ---- Configurações ---- */
VIEWS.config = async function () {
  const [membros] = await Promise.all([api('membersList', {}), loadRefs()]); S.membros = membros;
  const g = group(), me = S.user.email;
  MAIN().innerHTML = '<div class="head"><div><h1>Configurações</h1><span class="muted">' + esc(g.nome) + '</span></div></div>' +
    '<div class="grid g2"><div class="col"><div class="card"><h2>Pessoas</h2>' + membros.map((m) => '<div class="item"><span class="avatar">' + (m.foto ? '<img alt="" referrerpolicy="no-referrer" src="' + esc(m.foto) + '">' : esc(initials(m.nome))) + '</span><span class="grow"><b>' + esc(m.nome) + '</b><br><span class="muted small">' + esc(m.email) + '</span></span>' +
      (isOwner() && m.email !== me ? '<select data-role="' + esc(m.email) + '" class="btn sm" aria-label="Papel de ' + esc(m.nome) + '">' + ['editor', 'leitor', 'dono'].map((r) => '<option' + (m.papel === r ? ' selected' : '') + '>' + r + '</option>').join('') + '</select><button class="btn sm danger" data-rm="' + esc(m.email) + '">Remover</button>' : '<span class="badge">' + esc(m.papel) + '</span>') + '</div>').join('') + '</div>' +
    '<div class="card"><h2>Convidar pessoas</h2>' + (g.codigo ? '<p class="muted small" style="margin:0">Quem tiver este código entra como <b>editor</b>.</p><div class="row"><b style="font-size:24px;font-family:\'Space Grotesk\'">' + esc(g.codigo) + '</b><button class="btn sm" id="cp">Copiar</button></div>' + (isOwner() ? '<button class="btn sm" id="rot">Gerar novo código</button>' : '') : '<p class="muted small" style="margin:0">Só o dono vê o código de convite.</p>') + '</div></div>' +
    '<div class="col"><div class="card"><div class="row"><h2 class="grow">Categorias</h2>' + (canEdit() ? '<button class="btn sm" id="nc">+ Nova</button>' : '') + '</div>' + S.cats.map((c) => '<button class="item" data-cat="' + esc(c.id) + '"><span class="dot" style="background:' + esc(c.cor) + '"></span><span class="grow">' + esc(c.nome) + '</span><span class="badge">' + esc(c.tipo) + '</span></button>').join('') + '</div>' +
    '<div class="card"><h2>Instalar o app</h2><p class="muted small" style="margin:0">Android/Chrome: menu ⋮ → “Instalar app”. iPhone/Safari: Compartilhar → “Adicionar à Tela de Início”. Computador (Chrome/Edge): ícone de instalar na barra de endereço.</p>' + (S.installEvt ? '<button class="btn primary" id="inst">Instalar agora</button>' : '') + '</div></div></div>';
  const cp = document.getElementById('cp'); if (cp) cp.onclick = () => { (navigator.clipboard ? navigator.clipboard.writeText(g.codigo) : Promise.reject()).then(() => toast('Código copiado'), () => toast('Copie manualmente: ' + g.codigo)); };
  const rot = document.getElementById('rot'); if (rot) rot.onclick = async () => { if (!confirm('O código atual deixará de funcionar. Continuar?')) return; try { const r = await api('groupRotateCode', {}); g.codigo = r.codigo || g.codigo; if (!r.codigo) { await refreshGroups(); } route(); } catch (e) { fail(e); } };
  MAIN().querySelectorAll('[data-role]').forEach((s) => (s.onchange = async () => { try { await api('memberSetRole', { email: s.dataset.role, papel: s.value }); toast('Papel atualizado'); } catch (e) { fail(e); route(); } }));
  MAIN().querySelectorAll('[data-rm]').forEach((b) => (b.onclick = async () => { if (!confirm('Remover ' + b.dataset.rm + ' da carteira?')) return; try { await api('memberRemove', { email: b.dataset.rm }); route(); } catch (e) { fail(e); } }));
  const nc = document.getElementById('nc'); if (nc) nc.onclick = () => catModal(null);
  MAIN().querySelectorAll('[data-cat]').forEach((b) => (b.onclick = () => canEdit() && catModal(catOf(b.dataset.cat))));
  const inst = document.getElementById('inst'); if (inst) inst.onclick = async () => { S.installEvt.prompt(); S.installEvt = null; route(); };
};
async function refreshGroups() { const me = await api('me', {}); S.groups = me.groups; }
function catModal(c) {
  modal(c ? 'Editar categoria' : 'Nova categoria', '<form id="kf" class="col"><label class="field">Nome<input name="nome" maxlength="40" value="' + esc(c ? c.nome : '') + '" required></label>' + (c ? '' : '<label class="field">Tipo<select name="tipo"><option value="despesa">Despesa</option><option value="receita">Receita</option></select></label>') + '<label class="field">Cor<input type="color" name="cor" value="' + esc(c ? c.cor : '#2FA37B') + '"></label><button class="btn primary block">Salvar</button></form>', (m) => {
    m.querySelector('#kf').onsubmit = async (e) => { e.preventDefault(); const fd = Object.fromEntries(new FormData(e.target)); try { await api('categorySave', { categoria: { id: c && c.id, nome: fd.nome, tipo: c ? c.tipo : fd.tipo, cor: fd.cor } }); closeModal(); await loadRefs(); route(); } catch (x) { fail(x); } };
  });
}

/* "Mais" (menu do celular) */
VIEWS.mais = async function () {
  MAIN().innerHTML = '<div class="head"><h1>Mais</h1></div><div class="card">' + [['orcamentos', 'Orçamentos e metas', 'target'], ['relatorios', 'Relatórios', 'chart'], ['bancos', 'Bancos conectados', 'bank'], ['config', 'Configurações e pessoas', 'gear']].map((x) => '<a class="item" style="text-decoration:none;color:inherit" href="#/' + x[0] + '"><span class="ico">' + ic(x[2], 18) + '</span><b class="grow">' + x[1] + '</b>' + ic('right', 18) + '</a>').join('') + '<button class="item" id="sw"><span class="ico">' + ic('home', 18) + '</span><b class="grow">Trocar de carteira</b></button><button class="item" id="lo"><span class="ico">↩</span><b class="grow">Sair</b></button></div>';
  document.getElementById('sw').onclick = walletSwitcher; document.getElementById('lo').onclick = () => logout(false);
};

/* ---------- PWA ---------- */
window.addEventListener('beforeinstallprompt', (e) => { e.preventDefault(); S.installEvt = e; });
if ('serviceWorker' in navigator && location.protocol.indexOf('http') === 0) navigator.serviceWorker.register('sw.js').catch(() => {});

/* ---------- início ---------- */
function start() { boot(); }
if (DEMO) {
  const s = document.createElement('script'); s.src = 'demo.js'; s.onload = start; s.onerror = () => { $root.innerHTML = '<div class="main"><div class="card warn">Configure API_URL em config.js (ou adicione demo.js para o modo demonstração).</div></div>'; };
  document.body.appendChild(s);
} else start();
})();
