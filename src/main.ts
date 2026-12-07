import './style.css';
import { Backend } from './backend';
import { demoBackend } from './demo';
import { initAuth, login, logout, forgetAccount, searchFiles, graphBackend, FileRef } from './graph';
import { CLIENT_ID, ALLOWED_ACCOUNT_HASHES, accountHash } from './config';
import { Grid, colLetter } from './grid';
import { YearSheet, parseYear, isYearSheet, summary, money, MESES, MES_CURTO, Account } from './model';
import { Editor, Change, PAID_SHEET, PaidEntry, parsePaid, paidKey, markPaid, unmarkPaid } from './ops';

// ---------- estado ----------
const LS = { clientId: 'contas.clientId', file: 'contas.file', mode: 'contas.mode' };
const clientId = () => localStorage.getItem(LS.clientId) || CLIENT_ID;
let be: Backend | null = null;
let ed: Editor;
let sheetNames: string[] = [];
const grids = new Map<string, Grid>();
const years = new Map<string, YearSheet>();
let view: 'mes' | 'ano' | 'outras' = 'mes';
let cur = { year: new Date().getFullYear(), m: new Date().getMonth() };
let otherSel = '';
let paid = new Map<string, PaidEntry>();
const isPaid = (y: number, m: number, name: string) => paid.has(paidKey(y, m, name));

const $app = document.getElementById('app')!;
const esc = (s: unknown) => String(s ?? '').replace(/[&<>"']/g, (c) => ({ '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;', "'": '&#39;' }[c]!));

// ---------- utilidades de UI ----------
function toast(msg: string, action?: { label: string; run: () => void }, ms = 6000) {
  document.querySelector('.toast')?.remove();
  const t = document.createElement('div');
  t.className = 'toast';
  t.innerHTML = `<span>${esc(msg)}</span>${action ? `<button>${esc(action.label)}</button>` : ''}`;
  if (action) t.querySelector('button')!.onclick = () => { t.remove(); action.run(); };
  document.body.appendChild(t);
  setTimeout(() => t.remove(), ms);
}

function busy(text: string | null) {
  let b = document.querySelector<HTMLDivElement>('.busy');
  if (text === null) { b?.remove(); return; }
  if (!b) { b = document.createElement('div'); b.className = 'busy'; document.body.appendChild(b); }
  b.innerHTML = `<div class="spinner"></div><p>${esc(text)}</p>`;
}

function modal(html: string): HTMLDialogElement {
  const d = document.createElement('dialog');
  d.innerHTML = `<form method="dialog">${html}</form>`;
  document.body.appendChild(d);
  d.addEventListener('close', () => d.remove());
  d.addEventListener('click', (e) => { if (e.target === d) d.close(); });
  d.showModal();
  return d;
}

function confirmBox(text: string, okLabel = 'Confirmar', danger = false): Promise<boolean> {
  return new Promise((res) => {
    const d = modal(`<h3>Confirmar</h3><p>${text}</p><div class="actions">
      <button value="no" class="ghost">Cancelar</button>
      <button value="yes" class="${danger ? 'danger' : 'primary'}">${esc(okLabel)}</button></div>`);
    d.addEventListener('close', () => res(d.returnValue === 'yes'));
  });
}

function parseMoney(s: string): number | null {
  const t = s.replace(/[R$\s]/g, '');
  if (!t) return null;
  // aceita 1.234,56 / 1234,56 / 1234.56
  const norm = t.includes(',') ? t.replace(/\./g, '').replace(',', '.') : t;
  const n = Number(norm);
  return isNaN(n) ? null : Math.round(n * 100) / 100;
}
const moneyInput = (v: number | null) => (v === null ? '' : v.toFixed(2).replace('.', ','));

async function guard<T>(label: string, fn: () => Promise<T>): Promise<T | undefined> {
  try { busy(label); return await fn(); }
  catch (e: any) { console.error(e, e?.errorCode, e?.errorMessage, e?.subError); toast([e?.errorCode, e?.errorMessage || e?.message || String(e)].filter(Boolean).join(": "), undefined, 15000); }
  finally { busy(null); }
}

// ---------- telas iniciais ----------
function welcome(msg = '') {
  $app.innerHTML = `
  <div class="welcome">
    <div class="logo">R$</div>
    <h1>Minhas Contas</h1>
    <p>App de uso pessoal e exclusivo.</p>
    ${msg ? `<p class="note">${msg}</p>` : ''}
    <section class="card">
      <button id="go" class="primary wide">Entrar com a conta Microsoft</button>
      <p class="hint">Seus dados ficam só no seu OneDrive. Nada passa por outro servidor.</p>
    </section>
    <button id="demo" class="ghost wide">Testar com dados fictícios (demonstração)</button>
  </div>`;
  $app.querySelector<HTMLButtonElement>('#go')!.onclick = async () => {
    localStorage.removeItem(LS.mode);
    await guard('Abrindo login da Microsoft…', async () => { await initAuth(clientId()); await login(); });
  };
  $app.querySelector<HTMLButtonElement>('#demo')!.onclick = () => { localStorage.setItem(LS.mode, 'demo'); start(); };
}

async function pickFile() {
  $app.innerHTML = `
  <div class="welcome">
    <h2>Qual é a sua planilha?</h2>
    <div class="row"><input id="q" value="CONTAS"><button id="s" class="primary">Buscar</button></div>
    <div id="res" class="list"></div>
    <button id="out" class="ghost wide">Sair</button>
  </div>`;
  const run = async () => {
    const q = ($app.querySelector('#q') as HTMLInputElement).value.trim() || 'xlsx';
    const res = await guard('Procurando no OneDrive…', () => searchFiles(q));
    const box = $app.querySelector('#res')!;
    if (!res?.length) { box.innerHTML = '<p class="hint">Nenhuma planilha .xlsx encontrada.</p>'; return; }
    box.innerHTML = res.map((f, i) => `<button class="item" data-i="${i}"><b>${esc(f.name)}</b><small>${esc(f.path)}</small></button>`).join('');
    box.querySelectorAll<HTMLButtonElement>('.item').forEach((b) => b.onclick = () => {
      localStorage.setItem(LS.file, JSON.stringify(res[Number(b.dataset.i)]));
      start();
    });
  };
  $app.querySelector<HTMLButtonElement>('#s')!.onclick = run;
  $app.querySelector<HTMLButtonElement>('#out')!.onclick = () => { localStorage.removeItem(LS.file); logout(); };
  run();
}

// ---------- carga ----------
async function loadAll() {
  sheetNames = await be!.listSheets();
  grids.clear(); years.clear();
  await Promise.all(sheetNames.map(async (n) => {
    const g = await be!.loadSheet(n);
    grids.set(n, g);
    if (isYearSheet(n)) { const ys = parseYear(g); if (ys) years.set(n, ys); }
  }));
  paid = parsePaid(grids.get(PAID_SHEET));
  if (!otherSel) otherSel = sheetNames.find((n) => !years.has(n) && n !== PAID_SHEET) ?? '';
}

async function reloadSheet(name: string) {
  if (!sheetNames.includes(name)) sheetNames = await be!.listSheets();
  const g = await be!.loadSheet(name);
  grids.set(name, g);
  if (isYearSheet(name)) { const ys = parseYear(g); if (ys) years.set(name, ys); }
  if (name === PAID_SHEET) paid = parsePaid(g);
}

const ICON = {
  cal: '<svg viewBox="0 0 24 24"><rect x="3" y="5" width="18" height="16" rx="3"/><path d="M3 10h18M8 3v4M16 3v4"/></svg>',
  grid: '<svg viewBox="0 0 24 24"><rect x="3" y="3" width="18" height="18" rx="3"/><path d="M3 9h18M3 15h18M9 3v18"/></svg>',
  folder: '<svg viewBox="0 0 24 24"><path d="M3 7a2 2 0 0 1 2-2h4l2 2h8a2 2 0 0 1 2 2v8a2 2 0 0 1-2 2H5a2 2 0 0 1-2-2z"/></svg>',
  refresh: '<svg viewBox="0 0 24 24"><path d="M20 11a8 8 0 1 0-2.3 5.7M20 4v7h-7"/></svg>',
  more: '<svg viewBox="0 0 24 24"><circle cx="12" cy="5" r="1.6"/><circle cx="12" cy="12" r="1.6"/><circle cx="12" cy="19" r="1.6"/></svg>',
  check: '<svg viewBox="0 0 24 24"><path d="M5 12.5l4.5 4.5L19 7.5"/></svg>',
  edit: '<svg viewBox="0 0 24 24"><path d="M4 20h4L19 9l-4-4L4 16z"/></svg>',
  chev: '<svg viewBox="0 0 24 24"><path d="M9 6l6 6-6 6"/></svg>',
  undo: '<svg viewBox="0 0 24 24"><path d="M9 14L4 9l5-5M4 9h10a6 6 0 0 1 0 12h-3"/></svg>',
};

function pickInitialMonth() {
  const ys = [...years.keys()].map(Number).sort();
  if (!ys.length) return;
  const now = new Date();
  if (years.has(String(now.getFullYear()))) cur = { year: now.getFullYear(), m: now.getMonth() };
  else if (ys[0] > now.getFullYear()) cur = { year: ys[0], m: 0 };
  else cur = { year: ys[ys.length - 1], m: 11 };
  skipQuitado(1);
}

// ---------- meses quitados (todas as contas pagas) ----------
let showQuitado = ''; // mês quitado aberto pelo menu (fica visível até sair dele)
const mKey = (y: number, m: number) => `${y}-${m}`;
function isQuitado(y: number, m: number): boolean {
  const ys = yearSheet(y);
  if (!ys) return false;
  const c = ys.accounts.filter((a) => a.amounts[m] !== null);
  return c.length > 0 && c.every((a) => isPaid(y, m, a.name));
}
function allMonths() {
  return [...years.values()].map((y) => y.year).sort().flatMap((y) => Array.from({ length: 12 }, (_, m) => ({ year: y, m })));
}
function visibleMonths() {
  return allMonths().filter((x) => !isQuitado(x.year, x.m) || mKey(x.year, x.m) === showQuitado);
}
/** Se o mês atual estiver quitado (e não foi aberto pelo menu), anda para o próximo visível na direção dir. */
function skipQuitado(dir: 1 | -1) {
  if (!isQuitado(cur.year, cur.m) || mKey(cur.year, cur.m) === showQuitado) return;
  const all = allMonths();
  let i = all.findIndex((x) => x.year === cur.year && x.m === cur.m);
  while (i >= 0 && i < all.length && isQuitado(all[i].year, all[i].m)) i += dir;
  if (i < 0 || i >= all.length) { i = all.findIndex((x) => !isQuitado(x.year, x.m)); }
  if (i >= 0) cur = { ...all[i] };
}
function stepMonth(dir: 1 | -1) {
  const vis = visibleMonths();
  const i = vis.findIndex((x) => x.year === cur.year && x.m === cur.m);
  const n = vis[i + dir];
  if (n) { if (mKey(cur.year, cur.m) === showQuitado) showQuitado = ''; cur = { ...n }; render(); }
}

const yearSheet = (y = cur.year) => years.get(String(y)) ?? [...years.values()].find((v) => v.year === y);

// ---------- tela principal ----------
function render() {
  const ys = yearSheet();
  $app.innerHTML = `
  <header class="top">
    <b class="brand"><span class="mini">R$</span>Minhas Contas${be!.kind === 'demo' ? ' <span class="tag">demo</span>' : ''}</b>
    <div class="row">
      <button id="refresh" class="icon" title="Atualizar">${ICON.refresh}</button>
      <button id="menu" class="icon" title="Opções">${ICON.more}</button>
    </div>
  </header>
  <main id="main">${view === 'mes' ? monthView(ys) : view === 'ano' ? yearView(ys) : otherView()}</main>
  ${view !== 'outras' ? '<button id="add" class="fab" title="Nova conta">+</button>' : ''}
  <nav class="tabs">
    <button data-v="mes" class="${view === 'mes' ? 'on' : ''}">${ICON.cal}<span>Mês</span></button>
    <button data-v="ano" class="${view === 'ano' ? 'on' : ''}">${ICON.grid}<span>Ano</span></button>
    <button data-v="outras" class="${view === 'outras' ? 'on' : ''}">${ICON.folder}<span>Outras</span></button>
  </nav>`;
  $app.querySelectorAll<HTMLButtonElement>('.tabs button').forEach((b) => b.onclick = () => { view = b.dataset.v as any; render(); });
  $app.querySelector<HTMLButtonElement>('#refresh')!.onclick = async () => { await guard('Atualizando…', loadAll); render(); toast('Planilha atualizada.'); };
  $app.querySelector<HTMLButtonElement>('#menu')!.onclick = menu;
  $app.querySelector<HTMLButtonElement>('#add')?.addEventListener('click', () => addDialog());
  bindView(ys);
}

function menu() {
  const d = modal(`<h3>Opções</h3>
    <p class="hint">Arquivo: <b>${esc(be!.fileName)}</b>${ed.lastBackup ? `<br>Último backup: ${esc(ed.lastBackup)}` : ''}</p>
    <div class="stack">
      ${allMonths().filter((x) => isQuitado(x.year, x.m)).map((x) => `<button value="q:${x.year}:${x.m}" class="ghost">✓ ${MES_CURTO[x.m]}/${x.year} (quitado)</button>`).join('')}
      ${be!.kind === 'graph' ? '<button value="file" class="ghost">Trocar de planilha</button>' : ''}
      <button value="out" class="ghost">${be!.kind === 'demo' ? 'Sair da demonstração' : 'Sair da conta Microsoft'}</button>
      <button value="x" class="primary">Fechar</button>
    </div>`);
  d.addEventListener('close', () => {
    if (d.returnValue.startsWith('q:')) { const [, y, mm] = d.returnValue.split(':').map(Number); cur = { year: y, m: mm }; showQuitado = mKey(y, mm); view = 'mes'; render(); }
    if (d.returnValue === 'file') { localStorage.removeItem(LS.file); start(); }
    if (d.returnValue === 'out') {
      if (be!.kind === 'demo') { localStorage.removeItem(LS.mode); be = null; start(); }
      else { localStorage.removeItem(LS.file); logout(); }
    }
  });
}

function monthNav() {
  const vis = visibleMonths();
  const i = vis.findIndex((x) => x.year === cur.year && x.m === cur.m);
  const prevOk = i > 0;
  const nextOk = i >= 0 && i < vis.length - 1;
  return `<div class="monthnav">
    <button id="prev" class="icon" ${prevOk ? '' : 'disabled'}>‹</button>
    <h2>${MESES[cur.m]} ${cur.year}</h2>
    <button id="next" class="icon" ${nextOk ? '' : 'disabled'}>›</button></div>`;
}

function dueInfo(day: number | null): { cls: string; txt: string } {
  if (!day) return { cls: '', txt: '' };
  const today = new Date(); today.setHours(0, 0, 0, 0);
  const lastDay = new Date(cur.year, cur.m + 1, 0).getDate();
  const due = new Date(cur.year, cur.m, Math.min(day, lastDay));
  const diff = Math.round((due.getTime() - today.getTime()) / 86400000);
  if (diff < 0) return { cls: 'past', txt: '' };
  if (diff === 0) return { cls: 'today', txt: 'vence hoje' };
  if (diff === 1) return { cls: 'soon', txt: 'vence amanhã' };
  if (diff <= 7) return { cls: 'soon', txt: `em ${diff} dias` };
  return { cls: '', txt: '' };
}

function monthView(ys: YearSheet | undefined): string {
  if (!ys) return `<p class="empty">Nenhuma aba de ano encontrada nesta planilha.</p>`;
  const m = cur.m;
  const s = summary(ys, m);
  const comValor = ys.accounts.filter((a) => a.amounts[m] !== null).sort((a, b) => (a.day ?? 99) - (b.day ?? 99));
  const pagas = comValor.filter((a) => isPaid(ys.year, m, a.name));
  const abertas = comValor.filter((a) => !isPaid(ys.year, m, a.name));
  const falta = abertas.reduce((t, a) => t + (a.amounts[m] ?? 0), 0);
  const pago = pagas.reduce((t, a) => t + (a.amounts[m] ?? 0), 0);
  const pct = s.pagar > 0 ? Math.min(100, Math.round((pago / s.pagar) * 100)) : 0;
  const sem = ys.accounts.filter((a) => a.amounts[m] === null);
  const neg = (s.saldo ?? 0) < 0;
  const row = (a: Account, cls = '') => {
    const d = dueInfo(a.day);
    return `<li class="bill ${cls} ${d.cls}" data-row="${a.row}">
      <span class="day"><small>dia</small>${a.day ?? '–'}</span>
      <span class="nm">${esc(a.name)}${d.txt ? `<em>${d.txt}</em>` : ''}</span>
      <b>${money(a.amounts[m])}</b><i class="chev">${ICON.chev}</i></li>`;
  };
  return `${monthNav()}
  <section class="hero ${neg ? 'neg' : 'pos'}">
    <small>Saldo do mês</small>
    <strong>${money(s.saldo)}</strong>
    <div class="hero-row"><span>Recebe <b>${money(s.receber)}</b></span><span>Contas <b>${money(s.pagar)}</b></span></div>
    <div class="bar"><i style="width:${pct}%"></i></div>
    <div class="hero-row sm"><span>Pago ${money(pago)}</span><span>${pct}%</span></div>
  </section>
  <div class="sec-h"><h3>A pagar</h3><span>${abertas.length ? money(falta) : ''}</span></div>
  <ul class="bills">${abertas.map((a) => row(a)).join('') || `<li class="done">${ICON.check}<span>Tudo pago neste mês</span></li>`}</ul>
  ${ys.consig.length ? `<details class="fold"><summary><span>Consignados</span><b>${money(s.consignados)}</b></summary>
    <ul class="bills small">${ys.consig.filter((c) => c.amounts[m] !== null).map((c) => `<li class="bill static"><span class="nm">${esc(c.name)}</span><b>${money(c.amounts[m])}</b></li>`).join('')}</ul></details>` : ''}
  <details class="fold" open><summary><span>Resumo</span></summary>
  <ul class="bills small">${ys.footer.map((f, i) => `<li class="bill foot ${f.formulaMonths[m] ? 'static' : 'editable'}" data-foot="${i}">
      <span class="nm">${esc(f.label)}</span>
      <b class="${i === ys.footer.length - 1 && (f.amounts[m] ?? 0) < 0 ? 'negt' : ''}">${money(f.amounts[m])}</b>${f.formulaMonths[m] ? '' : `<i class="chev">${ICON.edit}</i>`}</li>`).join('')}</ul></details>
  ${pagas.length ? `<details class="fold"><summary><span>Pagas (${pagas.length})</span><b>${money(pago)}</b></summary>
    <ul class="bills small">${pagas.map((a) => row(a, 'paid')).join('')}</ul></details>` : ''}
  ${sem.length ? `<details class="fold"><summary><span>Sem parcela (${sem.length})</span></summary>
    <ul class="bills small">${sem.map((a) => `<li class="bill muted" data-row="${a.row}"><span class="nm">${esc(a.name)}</span><b>—</b></li>`).join('')}</ul></details>` : ''}`;
}

function yearView(ys: YearSheet | undefined): string {
  if (!ys) return `<p class="empty">Nenhuma aba de ano encontrada.</p>`;
  const ylist = [...years.values()].map((y) => y.year).sort();
  return `<div class="monthnav"><select id="ysel">${ylist.map((y) => `<option ${y === ys.year ? 'selected' : ''}>${y}</option>`).join('')}</select></div>
  <div class="gridwrap"><table class="grid">
    <thead><tr><th class="stick">Conta</th>${MES_CURTO.map((m, i) => `<th class="${i === cur.m ? 'cur' : ''}">${m}</th>`).join('')}</tr></thead>
    <tbody>
    ${ys.accounts.map((a) => `<tr><th class="stick"><span class="d">${a.day ?? ''}</span>${esc(a.name)}</th>${a.amounts.map((v, m) =>
      `<td data-row="${a.row}" data-m="${m}" class="${v === null ? 'off' : isPaid(ys.year, m, a.name) ? 'paid' : ''} ${m === cur.m ? 'cur' : ''}">${v === null ? '' : v.toLocaleString('pt-BR', { minimumFractionDigits: 2, maximumFractionDigits: 2 })}</td>`).join('')}</tr>`).join('')}
    <tr class="total"><th class="stick">Total</th>${ys.totals.map((v) => `<td>${money(v)}</td>`).join('')}</tr>
    ${ys.consig.map((c) => `<tr class="cons"><th class="stick">Consig. ${esc(c.name)}</th>${c.amounts.map((v) => `<td>${v === null ? '' : money(v)}</td>`).join('')}</tr>`).join('')}
    ${ys.footer.map((f, i) => `<tr class="${i === ys.footer.length - 1 ? 'saldo' : 'cons'}"><th class="stick">${esc(f.label)}</th>${f.amounts.map((v) => `<td class="${(v ?? 0) < 0 ? 'negt' : ''}">${money(v)}</td>`).join('')}</tr>`).join('')}
    </tbody></table></div>
  <p class="hint center">Verde = paga · escura = sem parcela</p>`;
}

function cellText(v: unknown, f: unknown): string {
  if (typeof v !== 'number') return esc(v);
  const fmt = String(f ?? '');
  if (fmt.includes('R$') || fmt.includes('[$R')) return money(v);
  if (/[dy]/i.test(fmt) && /m/i.test(fmt) && v > 20000) {
    const d = new Date(Math.round((v - 25569) * 86400000));
    return d.toLocaleDateString('pt-BR', { timeZone: 'UTC' });
  }
  if (Number.isInteger(v)) return String(v);
  return v.toLocaleString('pt-BR', { minimumFractionDigits: 2, maximumFractionDigits: 2 });
}

function otherView(): string {
  const others = sheetNames.filter((n) => !years.has(n));
  if (!others.length) return '<p class="empty">Não há outras abas.</p>';
  const g = grids.get(otherSel) ?? grids.get(others[0])!;
  const rows: string[] = [];
  g.values.forEach((r, i) => {
    if (!r.some((v) => v !== '' && v !== null)) return;
    rows.push(`<tr>${r.map((v, j) => `<td>${cellText(v, g.formats[i]?.[j])}</td>`).join('')}</tr>`);
  });
  return `<div class="chips">${others.map((n) => `<button class="chip ${n === g.name ? 'on' : ''}" data-o="${esc(n)}">${esc(n)}</button>`).join('')}</div>
  ${g.name.trim().toUpperCase() === 'VV' ? '<p class="note">Pagamento <b>pausado</b>. Esta aba é só leitura no app, para os valores ficarem protegidos.</p>' : ''}
  <div class="gridwrap"><table class="grid plain">${rows.join('')}</table></div>
  <p class="hint center">Somente leitura. Para mudar esta aba, use o Excel.</p>`;
}

function bindView(ys: YearSheet | undefined) {
  const q = <T extends Element>(s: string) => $app.querySelector<T>(s);
  q<HTMLButtonElement>('#prev')?.addEventListener('click', () => stepMonth(-1));
  q<HTMLButtonElement>('#next')?.addEventListener('click', () => stepMonth(1));
  q<HTMLSelectElement>('#ysel')?.addEventListener('change', (e) => { cur.year = Number((e.target as HTMLSelectElement).value); render(); });
  $app.querySelectorAll<HTMLElement>('.chip').forEach((b) => b.onclick = () => { otherSel = b.dataset.o!; render(); });
  if (!ys) return;
  $app.querySelectorAll<HTMLElement>('li.bill[data-row]').forEach((li) => li.onclick = () => {
    const acc = ys.accounts.find((a) => a.row === Number(li.dataset.row));
    if (acc) (acc.amounts[cur.m] === null ? editDialog(ys, acc, cur.m) : actionSheet(ys, acc, cur.m));
  });
  $app.querySelectorAll<HTMLElement>('td[data-row]').forEach((td) => td.onclick = () => {
    const acc = ys.accounts.find((a) => a.row === Number(td.dataset.row));
    const m = Number(td.dataset.m);
    if (acc) (acc.amounts[m] === null ? editDialog(ys, acc, m) : actionSheet(ys, acc, m));
  });
  $app.querySelectorAll<HTMLElement>('li.foot.editable').forEach((li) => li.onclick = () => footDialog(ys, Number(li.dataset.foot), cur.m));
}

// ---------- diálogos de edição ----------
async function afterWrite(sheets: string[], change?: Change, msg = 'Salvo na planilha.') {
  await Promise.all(sheets.map(reloadSheet));
  render();
  toast(msg, change ? { label: 'Desfazer', run: () => guard('Desfazendo…', async () => { await ed.undo(change); await reloadSheet(change.sheet); render(); toast('Alteração desfeita.'); }) } : undefined);
}

function actionSheet(ys: YearSheet, acc: Account, m: number) {
  const entry = paid.get(paidKey(ys.year, m, acc.name));
  const d = modal(`
    <div class="sheet-h"><h3>${esc(acc.name)}</h3><p>${MES_CURTO[m]}/${ys.year} · dia ${acc.day ?? '–'}</p><strong>${money(acc.amounts[m])}</strong></div>
    <div class="actions-big">
      ${entry
        ? `<button value="unpay" class="act">${ICON.undo}<span>Desmarcar paga</span></button>`
        : `<button value="pay" class="act pay">${ICON.check}<span>Conta paga</span></button>`}
      <button value="edit" class="act">${ICON.edit}<span>Editar</span></button>
    </div>
    <button value="x" class="ghost wide">Fechar</button>`);
  d.addEventListener('close', async () => {
    if (d.returnValue === 'pay') {
      await guard('Marcando como paga…', async () => {
        await markPaid(ed, ys, acc, m, grids.get(PAID_SHEET), sheetNames);
        await Promise.all([PAID_SHEET, ys.name].map(reloadSheet));
        if (isQuitado(ys.year, m)) {
          await ed.be.setColumnHidden(ys.name, colLetter(ys.monthCols[m]), true);
          if (showQuitado === mKey(ys.year, m)) showQuitado = '';
          skipQuitado(1);
          render();
          toast(`${MESES[m]} ${ys.year} quitado ✓ — mês ocultado.`, undefined, 7000);
        } else {
          render();
          toast(`${acc.name}: paga ✓`);
        }
      });
    } else if (d.returnValue === 'unpay' && entry) {
      await guard('Desmarcando…', async () => {
        const eraQuitado = isQuitado(ys.year, m);
        await unmarkPaid(ed, ys, acc, m, entry);
        if (eraQuitado) await ed.be.setColumnHidden(ys.name, colLetter(ys.monthCols[m]), false);
        if (showQuitado === mKey(ys.year, m)) showQuitado = '';
        await afterWrite([PAID_SHEET, ys.name], undefined, eraQuitado ? `${acc.name}: voltou para "A pagar" — mês reaberto.` : `${acc.name}: voltou para "A pagar"`);
      });
    } else if (d.returnValue === 'edit') editDialog(ys, acc, m);
  });
}

function editDialog(ys: YearSheet, acc: Account, m: number) {
  const v = acc.amounts[m];
  const locked = acc.formulaMonths[m];
  const d = modal(`
    <div class="sheet-h"><h3>Editar · ${esc(acc.name)}</h3><p>${MES_CURTO[m]}/${ys.year}</p></div>
    ${locked ? '<p class="note">Valor com fórmula — edite no Excel.</p>' : ''}
    <div class="row2">
      <label>Valor<input id="v" inputmode="decimal" placeholder="0,00" value="${moneyInput(v)}" ${locked ? 'disabled' : ''}></label>
      <label>Dia<input id="day" type="number" min="1" max="31" value="${acc.day ?? ''}" ${acc.dayIsFormula ? 'disabled' : ''}></label>
    </div>
    <div class="stack">
      <button value="save" class="primary">Salvar</button>
      <button value="x" class="ghost">Cancelar</button>
    </div>
    <div class="links">
      ${v !== null && !locked ? '<button value="clear" class="link">Remover deste mês</button>' : ''}
      <button value="end" class="link danger-t">Encerrar conta</button>
    </div>`);
  const inp = d.querySelector<HTMLInputElement>('#v')!;
  setTimeout(() => !locked && inp.select(), 50);
  d.addEventListener('close', async () => {
    const act = d.returnValue;
    if (act === 'save') {
      const nv = parseMoney(inp.value);
      const nd = Number(d.querySelector<HTMLInputElement>('#day')!.value);
      let change: Change | undefined;
      await guard('Salvando…', async () => {
        if (nv !== v) change = await ed.setAmount(ys, acc.row, m, nv, v, locked);
        if (nd && nd !== acc.day && nd >= 1 && nd <= 31) await ed.setDay(ys, acc, nd);
        await afterWrite([ys.name], change);
      });
    } else if (act === 'clear') {
      await guard('Salvando…', async () => {
        const change = await ed.setAmount(ys, acc.row, m, null, v, locked);
        await afterWrite([ys.name], change, `Removida de ${MES_CURTO[m]}/${ys.year}.`);
      });
    } else if (act === 'end') {
      const ok = await confirmBox(`Encerrar <b>${esc(acc.name)}</b> a partir de <b>${MES_CURTO[m]}/${ys.year}</b>?<br><br>Os meses seguintes ficam vazios. A linha continua na planilha.`, 'Encerrar', true);
      if (!ok) return;
      await guard('Encerrando…', async () => {
        const n = await ed.endAccount(acc.name, ys.year, m, sheetNames, (t) => busy(t));
        await Promise.all([...years.keys()].map(reloadSheet));
        render();
        toast(`Conta encerrada (${n} meses).`);
      });
    }
  });
}

function footDialog(ys: YearSheet, i: number, m: number) {
  const f = ys.footer[i];
  const v = f.amounts[m];
  const d = modal(`
    <h3>${esc(f.label)}</h3>
    <p class="hint">${MESES[m]} de ${ys.year}</p>
    <label>Valor<input id="v" inputmode="decimal" value="${moneyInput(v)}"></label>
    <div class="stack"><button value="save" class="primary">Salvar</button><button value="x" class="ghost">Cancelar</button></div>`);
  d.addEventListener('close', async () => {
    if (d.returnValue !== 'save') return;
    const nv = parseMoney(d.querySelector<HTMLInputElement>('#v')!.value);
    if (nv === null || nv === v) return;
    await guard('Salvando…', async () => { await ed.setFooter(ys, f.row, m, nv, f.formulaMonths[m]); await afterWrite([ys.name]); });
  });
}

function addDialog() {
  const names = [...new Set([...years.values()].flatMap((y) => y.accounts.map((a) => a.name)))].sort();
  const ylist = [...years.values()].map((y) => y.year).sort();
  const lastY = ylist[ylist.length - 1];
  const d = modal(`
    <div class="sheet-h"><h3>Nova conta</h3></div>
    <label>Nome<input id="n" list="names" required placeholder="ex.: Mercado Livre" autocomplete="off"></label>
    <datalist id="names">${names.map((n) => `<option value="${esc(n)}">`).join('')}</datalist>
    <div class="row2">
      <label>Valor<input id="v" inputmode="decimal" required placeholder="0,00"></label>
      <label>Dia<input id="day" type="number" min="1" max="31" required></label>
    </div>
    <div class="row2">
      <label>Início<input id="ini" type="month" value="${cur.year}-${String(cur.m + 1).padStart(2, '0')}" min="${ylist[0]}-01" max="${lastY}-12"></label>
      <label>Parcelas<input id="qt" type="number" min="1" max="600" value="1"></label>
    </div>
    <label class="check"><input id="ate" type="checkbox"> Até o fim (dez/${lastY})</label>
    <p id="prev" class="note"></p>
    <div class="stack"><button value="save" class="primary">Salvar</button><button value="x" class="ghost">Cancelar</button></div>`);
  const $ = (id: string) => d.querySelector<HTMLInputElement>('#' + id)!;
  const calc = () => {
    const [y, mo] = $('ini').value.split('-').map(Number);
    let n = Math.max(1, Number($('qt').value) || 1);
    if ($('ate').checked) { n = (lastY - y) * 12 + (12 - mo) + 1; $('qt').value = String(n); }
    $('qt').disabled = $('ate').checked;
    const endIdx = mo - 1 + n - 1;
    const ey = y + Math.floor(endIdx / 12), em = endIdx % 12;
    const v = parseMoney($('v').value);
    const nm = $('n').value.trim();
    const exists = names.some((x) => x.toLowerCase() === nm.toLowerCase());
    const beyond = ey > lastY ? `<br>⚠️ A planilha só vai até ${lastY}; parcelas depois disso <b>não</b> serão gravadas (crie a aba ${lastY + 1} no Excel primeiro).` : '';
    $('prev').innerHTML = nm && v ? `${n}× ${money(v)} de ${MES_CURTO[mo - 1]}/${y} a ${MES_CURTO[em]}/${ey}. ${exists ? 'Conta existente.' : 'Conta nova.'}${beyond}` : 'Preencha nome e valor.';
    if (exists && !$('day').value) {
      const a = [...years.values()].flatMap((y) => y.accounts).find((a) => a.name.toLowerCase() === nm.toLowerCase());
      if (a?.day) $('day').value = String(a.day);
    }
    return { y, mo, n, v, nm };
  };
  d.querySelectorAll('input').forEach((i) => i.addEventListener('input', calc));
  calc();
  d.querySelector<HTMLButtonElement>('button[value=save]')!.addEventListener('click', (e) => {
    const { v, nm } = calc();
    const day = Number($('day').value);
    if (!nm || !v || !(day >= 1 && day <= 31)) { e.preventDefault(); toast('Preencha nome, valor e dia (1 a 31).'); }
  });
  d.addEventListener('close', async () => {
    if (d.returnValue !== 'save') return;
    const { y, mo, n, v, nm } = calc();
    const day = Number($('day').value);
    await guard('Gravando…', async () => {
      const r = await ed.addInstallments({ name: nm, day, value: v!, year: y, month: mo - 1, n, sheets: sheetNames }, (t) => busy(t));
      await loadAll();
      render();
      toast(`${r.written} parcela(s) salvas.${r.missing.length ? ` Sem aba: ${r.missing.join(', ')}.` : ''}`, undefined, 8000);
    });
  });
}

// ---------- início ----------
async function start() {
  if (localStorage.getItem(LS.mode) === 'demo') {
    be = demoBackend();
  } else {
    const acc = await guard('Conectando…', () => initAuth(clientId()));
    if (!acc) return welcome();
    if (!ALLOWED_ACCOUNT_HASHES.includes(await accountHash(acc.localAccountId))) {
      await forgetAccount();
      localStorage.removeItem(LS.file);
      return welcome('Esta conta não tem permissão. Este app é de uso exclusivo do proprietário.');
    }
    const f = localStorage.getItem(LS.file);
    if (!f) return pickFile();
    be = graphBackend(JSON.parse(f) as FileRef);
  }
  ed = new Editor(be, (m) => toast(m));
  const ok = await guard('Lendo a planilha…', async () => { await loadAll(); return true; });
  if (!ok) {
    $app.innerHTML = `<div class="welcome"><p>Não consegui ler a planilha.</p><button id="r" class="primary wide">Tentar de novo</button><button id="b" class="ghost wide">Voltar</button></div>`;
    $app.querySelector<HTMLButtonElement>('#r')!.onclick = start;
    $app.querySelector<HTMLButtonElement>('#b')!.onclick = () => { localStorage.removeItem(LS.file); localStorage.removeItem(LS.mode); start(); };
    return;
  }
  pickInitialMonth();
  render();
}

if ('serviceWorker' in navigator && location.protocol === 'https:') navigator.serviceWorker.register('./sw.js');
start();
