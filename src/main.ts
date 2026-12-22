import './style.css';
import { Backend } from './backend';
import { demoBackend } from './demo';
import { initAuth, login, logout, forgetAccount, searchFiles, graphBackend, FileRef } from './graph';
import { CLIENT_ID, ALLOWED_ACCOUNT_HASHES, accountHash } from './config';
import { Grid, colLetter } from './grid';
import { YearSheet, parseYear, isYearSheet, summary, money, MESES, MES_CURTO, Account, FooterRow } from './model';
import { Editor, Change, PAID_SHEET, PaidEntry, parsePaid, paidKey, markPaid, unmarkPaid,
  REC_SHEET, Rec, parseRecs, addRecs, setRecStatus, editRec, footerBase, setFooterBase, nextRoman, addConsignado } from './ops';
import { Bank, PluggyCfg, pluggyCfg, savePluggy, forgetPluggy, pluggyAuth, loadBanks, uuid, DEMO_CFG, demoFetch } from './pluggy';
import { pack, unpack, qrImage, catchLink, pendingLink, clearLink } from './transfer';

// ---------- estado ----------
const LS = { clientId: 'contas.clientId', file: 'contas.file', mode: 'contas.mode', hint: 'contas.hint', out: 'contas.out', hideBanks: 'contas.hideBanks' };
const AUTO = 'contas.auto'; // sessionStorage: evita repetir a entrada automática se ela falhar
const clientId = () => localStorage.getItem(LS.clientId) || CLIENT_ID;
let be: Backend | null = null;
let ed: Editor;
let sheetNames: string[] = [];
const grids = new Map<string, Grid>();
const years = new Map<string, YearSheet>();
let view: 'mes' | 'ano' | 'total' = 'mes';
let cur = { year: new Date().getFullYear(), m: new Date().getMonth() };
let paid = new Map<string, PaidEntry>();
const isPaid = (y: number, m: number, name: string) => paid.has(paidKey(y, m, name));
let recs: Rec[] = [];
/** abas internas do app / do resumo: não aparecem em "Outras" */
const INTERNAL = [PAID_SHEET, REC_SHEET, 'Total'];
const isInternal = (n: string) => INTERNAL.some((x) => x.toLowerCase() === n.trim().toLowerCase());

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
  // só o "Salvar" exige os campos preenchidos; Cancelar/Fechar sempre funcionam
  d.querySelectorAll<HTMLButtonElement>('button:not([value=save])').forEach((b) => { b.formNoValidate = true; });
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
    <div class="logo">$</div>
    <h1>Minhas Contas</h1>
    <p>App de uso pessoal e exclusivo.</p>
    ${msg ? `<p class="note">${msg}</p>` : ''}
    <section class="card">
      <button id="go" class="primary wide">Entrar com a conta Microsoft</button>
      <p class="hint">Suas contas ficam só no seu OneDrive. Se você ligar os bancos, os saldos vêm direto do Pluggy para este aparelho.</p>
    </section>
    <button id="demo" class="ghost wide">Testar com dados fictícios (demonstração)</button>
  </div>`;
  $app.querySelector<HTMLButtonElement>('#go')!.onclick = async () => {
    localStorage.removeItem(LS.mode);
    localStorage.removeItem(LS.out);
    await guard('Abrindo login da Microsoft…', async () => { await initAuth(clientId()); await login(localStorage.getItem(LS.hint)); });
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
  $app.querySelector<HTMLButtonElement>('#out')!.onclick = () => { localStorage.setItem(LS.out, '1'); logout(); };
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
  recs = parseRecs(grids.get(REC_SHEET));
}

async function reloadSheet(name: string) {
  if (!sheetNames.includes(name)) sheetNames = await be!.listSheets();
  const g = await be!.loadSheet(name);
  grids.set(name, g);
  if (isYearSheet(name)) { const ys = parseYear(g); if (ys) years.set(name, ys); }
  if (name === PAID_SHEET) paid = parsePaid(g);
  if (name === REC_SHEET) recs = parseRecs(g);
}

const ICON = {
  cal: '<svg viewBox="0 0 24 24"><rect x="3" y="5" width="18" height="16" rx="3"/><path d="M3 10h18M8 3v4M16 3v4"/></svg>',
  grid: '<svg viewBox="0 0 24 24"><rect x="3" y="3" width="18" height="18" rx="3"/><path d="M3 9h18M3 15h18M9 3v18"/></svg>',
  bank: '<svg viewBox="0 0 24 24"><path d="M3 10l9-6 9 6zM5 10v8M10 10v8M14 10v8M19 10v8M3 20h18"/></svg>',
  refresh: '<svg viewBox="0 0 24 24"><path d="M20 11a8 8 0 1 0-2.3 5.7M20 4v7h-7"/></svg>',
  more: '<svg viewBox="0 0 24 24"><circle cx="12" cy="5" r="1.6"/><circle cx="12" cy="12" r="1.6"/><circle cx="12" cy="19" r="1.6"/></svg>',
  check: '<svg viewBox="0 0 24 24"><path d="M5 12.5l4.5 4.5L19 7.5"/></svg>',
  edit: '<svg viewBox="0 0 24 24"><path d="M4 20h4L19 9l-4-4L4 16z"/></svg>',
  chev: '<svg viewBox="0 0 24 24"><path d="M9 6l6 6-6 6"/></svg>',
  sum: '<svg viewBox="0 0 24 24"><path d="M18 5H6l6 7-6 7h12"/></svg>',
  in: '<svg viewBox="0 0 24 24"><path d="M12 4v12M6 10l6 6 6-6M5 20h14"/></svg>',
  out: '<svg viewBox="0 0 24 24"><path d="M12 20V8M6 14l6-6 6 6M5 4h14"/></svg>',
  x: '<svg viewBox="0 0 24 24"><path d="M6 6l12 12M18 6L6 18"/></svg>',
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
/** Mês resolvido: todas as contas pagas, salário e adiantamento recebidos e nenhum recebível pendente. */
function isQuitado(y: number, m: number): boolean {
  const ys = yearSheet(y);
  if (!ys) return false;
  const c = ys.accounts.filter((a) => a.amounts[m] !== null);
  // mês sem nenhuma conta e nada a receber (ex.: jan–nov/2026) também fica fora da navegação
  if (!c.length) return incomes(ys, m).length === 0;
  if (!c.every((a) => isPaid(y, m, a.name))) return false;
  return incomes(ys, m).every((i) => i.done);
}

// ---------- a receber ----------
interface Income { key: string; kind: 'sal' | 'adi' | 'rec'; name: string; day: number | null; value: number; done: boolean; rec?: Rec }
function incomes(ys: YearSheet, m: number): Income[] {
  const out: Income[] = [];
  const foot = (kind: 'sal' | 'adi', f: FooterRow | null, name: string, day: number | null) => {
    const v = f?.amounts[m];
    if (f && v) out.push({ key: kind, kind, name, day, value: v, done: isPaid(ys.year, m, name) });
  };
  foot('adi', ys.adi, 'Adiantamento', null);
  foot('sal', ys.sal, 'Salário', null);
  for (const r of recs) if (r.year === ys.year && r.m === m && r.status !== 'Removido')
    out.push({ key: `rec:${r.row}`, kind: 'rec', name: r.desc || 'Recebível', day: r.day, value: r.value, done: r.status === 'Recebido', rec: r });
  return out.sort((a, b) => (a.day ?? 99) - (b.day ?? 99));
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
    <b class="brand"><span class="mini">$</span>Minhas Contas${be!.kind === 'demo' ? ' <span class="tag">demo</span>' : ''}</b>
    <div class="row">
      ${localStorage.getItem(LS.hideBanks) ? '' : `<button id="banks" class="icon" title="Saldos dos bancos">${ICON.bank}</button>`}
      <button id="refresh" class="icon" title="Atualizar">${ICON.refresh}</button>
      <button id="menu" class="icon" title="Opções">${ICON.more}</button>
    </div>
  </header>
  <main id="main">${view === 'mes' ? monthView(ys) : view === 'ano' ? yearView(ys) : totalView()}</main>
  ${view === 'mes' || view === 'ano' ? '<button id="add" class="fab" title="Adicionar">+</button>' : ''}
  <nav class="tabs">
    <button data-v="mes" class="${view === 'mes' ? 'on' : ''}">${ICON.cal}<span>Mês</span></button>
    <button data-v="ano" class="${view === 'ano' ? 'on' : ''}">${ICON.grid}<span>Ano</span></button>
    <button data-v="total" class="${view === 'total' ? 'on' : ''}">${ICON.sum}<span>Total</span></button>
  </nav>`;
  $app.querySelectorAll<HTMLButtonElement>('.tabs button').forEach((b) => b.onclick = () => { view = b.dataset.v as any; render(); });
  $app.querySelector<HTMLButtonElement>('#refresh')!.onclick = async () => { await guard('Atualizando…', loadAll); render(); toast('Planilha atualizada.'); };
  $app.querySelector<HTMLButtonElement>('#menu')!.onclick = menu;
  $app.querySelector<HTMLButtonElement>('#banks')?.addEventListener('click', openBanks);
  $app.querySelector<HTMLButtonElement>('#add')?.addEventListener('click', addChoice);
  bindView(ys);
}

function menu() {
  const d = modal(`<h3>Opções</h3>
    <p class="hint">Arquivo: <b>${esc(be!.fileName)}</b>${ed.lastBackup ? `<br>Último backup: ${esc(ed.lastBackup)}` : ''}</p>
    <div class="stack">
      ${be!.kind === 'graph' ? '<button value="file" class="ghost">Trocar de planilha</button>' : ''}
      ${localStorage.getItem(LS.hideBanks) ? '<button value="showbanks" class="ghost">Mostrar saldos dos bancos</button>' : ''}
      <button value="consig" class="ghost">Adicionar consignado…</button>
      ${allMonths().some((x) => isQuitado(x.year, x.m)) ? '<button value="quit" class="ghost">Ver meses quitados…</button>' : ''}
      ${otherSheets().length ? '<button value="outras" class="ghost">Outras…</button>' : ''}
      <button value="out" class="ghost">${be!.kind === 'demo' ? 'Sair da demonstração' : 'Sair da conta Microsoft'}</button>
      <button value="x" class="primary">Fechar</button>
    </div>`);
  d.addEventListener('close', () => {
    if (d.returnValue === 'quit') quitadosDialog();
    if (d.returnValue === 'showbanks') { localStorage.removeItem(LS.hideBanks); render(); toast('O ícone dos bancos voltou para o topo.'); }
    if (d.returnValue === 'outras') outrasDialog();
    if (d.returnValue === 'file') { localStorage.removeItem(LS.file); start(); }
    if (d.returnValue === 'consig') consigDialog();
    if (d.returnValue === 'out') {
      if (be!.kind === 'demo') { localStorage.removeItem(LS.mode); be = null; start(); }
      else { localStorage.setItem(LS.out, '1'); logout(); }
    }
  });
}

// ---------- bancos (Pluggy, somente leitura) ----------
let banks: Bank[] | null = null;
let banksErr = '';
let banksRun = 0;
const bankCfg = (): PluggyCfg | null => (be?.kind === 'demo' ? DEMO_CFG : pluggyCfg());

/** Lê os bancos (só ao abrir a janela Bancos; não entra no saldo do mês nem na planilha). */
async function refreshBanks() {
  const c = bankCfg(), run = ++banksRun;
  if (!c) { banks = null; banksErr = ''; return; }
  try {
    const r = await (be!.kind === 'demo' ? loadBanks(c, demoFetch) : loadBanks(c));
    if (run !== banksRun) return;
    banks = r; banksErr = '';
  } catch (e: any) { if (run !== banksRun) return; banksErr = e?.message ?? 'Não consegui ler os bancos.'; }
}

const when = (iso: string | null) => {
  const d = iso ? new Date(iso) : null;
  return d && !isNaN(d.getTime()) ? d.toLocaleString('pt-BR', { day: '2-digit', month: '2-digit', hour: '2-digit', minute: '2-digit' }) : '';
};
async function openBanks() {
  if (!bankCfg()) return pluggyDialog();
  await guard('Lendo os bancos…', refreshBanks);
  banksDialog();
}
function banksDialog() {
  const line = (nm: string, sub: string, v: number | null) => `<li class="bill static"><span class="nm">${esc(nm)}${sub ? `<small>${esc(sub)}</small>` : ''}</span><b class="${(v ?? 0) < 0 ? 'negt' : ''}">${v === null ? '—' : money(v)}</b></li>`;
  const all = banks ?? [];
  const cc = all.flatMap((b) => b.accounts.map((a) => ({ b, a })));
  const cards = all.flatMap((b) => b.cards.map((k) => ({ b, k })));
  const total = Math.round(cc.reduce((t, x) => t + x.a.balance, 0) * 100) / 100;
  const errs = [banksErr, ...all.filter((b) => b.error).map((b) => `${b.name}: ${b.error}`)].filter(Boolean);
  const d = modal(`<h3>Saldos dos bancos</h3>
    ${errs.map((e) => `<p class="note">${esc(e)}</p>`).join('')}
    ${cc.length ? `<ul class="bills small banks">${cc.map((x) => line(x.b.name, [x.a.name, when(x.b.updated)].filter(Boolean).join(' · '), x.a.balance)).join('')}
      <li class="bill static sum"><span class="nm">Total</span><b class="${total < 0 ? 'negt' : ''}">${money(total)}</b></li></ul>` : ''}
    ${cards.length ? `<div class="sec-h"><h3>Cartões</h3><span>usado</span></div>
      <ul class="bills small banks">${cards.map((x) => line(x.b.name, [x.k.name, x.k.limit !== null ? `limite ${money(x.k.limit)}` : '', x.k.free !== null ? `livre ${money(x.k.free)}` : ''].filter(Boolean).join(' · '), x.k.used)).join('')}</ul>` : ''}
    <p class="hint">Só para conferência: não entra no saldo do mês. O Pluggy atualiza os dados cerca de uma vez por dia.</p>
    <div class="stack">
      <button value="again" class="ghost">Atualizar</button>
      ${be!.kind === 'demo' ? '' : '<button value="phone" class="ghost">Passar para o celular…</button><button value="cfg" class="ghost">Configurar conexão…</button>'}
      <button value="hide" class="ghost">Ocultar do app</button>
      <button value="x" class="primary">Fechar</button>
    </div>`);
  d.addEventListener('close', async () => {
    if (d.returnValue === 'hide') { localStorage.setItem(LS.hideBanks, '1'); render(); toast('Bancos ocultos. Para mostrar de novo: menu ⋮.'); }
    if (d.returnValue === 'cfg') pluggyDialog();
    if (d.returnValue === 'phone') sendDialog();
    if (d.returnValue === 'again') openBanks();
  });
}

/** No PC: mostra o QR Code (cifrado) e o código para abrir no celular. */
async function sendDialog() {
  const c = pluggyCfg();
  if (!c) return;
  const r = await guard('Gerando o QR Code…', async () => {
    const { code, blob } = await pack(c);
    return { code, img: qrImage(`${location.origin}${location.pathname}#bancos=${blob}`) };
  });
  if (!r) return;
  modal(`<h3>Passar para o celular</h3>
    <p class="hint">1. Aponte a câmera do celular para o QR Code e abra o link.<br>2. Digite no celular este código:</p>
    <p class="code">${r.code}</p>
    <img class="qr" src="${r.img}" alt="QR Code para conectar o celular">
    <p class="hint">Vale por 10 minutos. Não fotografe nem mande esta tela para ninguém.</p>
    <div class="stack"><button value="x" class="primary">Fechar</button></div>`);
}

/** No celular: abre o que veio no QR Code com o código mostrado no PC. */
function receiveDialog() {
  const blob = pendingLink();
  if (!blob) return;
  const d = modal(`<h3>Conectar bancos</h3>
    <p class="hint">Digite o código de 8 letras que aparece na tela do PC.</p>
    <label>Código<input id="code" required autocomplete="off" autocapitalize="characters" spellcheck="false" maxlength="9" placeholder="XXXX-XXXX"></label>
    <p class="note" id="msg" hidden></p>
    <div class="stack"><button value="save" class="primary">Conectar</button><button value="x" class="ghost">Cancelar</button></div>`);
  const btn = d.querySelector<HTMLButtonElement>('button[value=save]')!;
  d.querySelector('form')!.addEventListener('submit', async (e) => {
    if ((e as SubmitEvent).submitter !== btn) return;
    e.preventDefault();
    const m = d.querySelector<HTMLElement>('#msg')!;
    m.hidden = true; btn.disabled = true; btn.textContent = 'Conectando…';
    try {
      const c = await unpack(blob, d.querySelector<HTMLInputElement>('#code')!.value);
      await pluggyAuth(c);
      if (!d.open) return;
      savePluggy(c);
      d.close('ok');
    } catch (err: any) { m.textContent = err?.message ?? 'Não consegui conectar.'; m.hidden = false; btn.disabled = false; btn.textContent = 'Conectar'; }
  });
  d.addEventListener('close', () => {
    clearLink();
    if (d.returnValue === 'ok') { localStorage.removeItem(LS.hideBanks); render(); banks = null; openBanks(); }
  });
}

/** Dados de acesso do Pluggy: digitados pelo dono e guardados só neste aparelho. */
function pluggyDialog() {
  const c = pluggyCfg();
  const d = modal(`<h3>Conectar bancos</h3>
    <p class="hint">Os dados abaixo ficam guardados só neste aparelho. Não os digite em aparelho de outra pessoa.</p>
    <label>Client ID<input id="cid" required autocomplete="off" spellcheck="false" value="${esc(c?.clientId ?? '')}"></label>
    <label>Client Secret<input id="sec" type="password" autocomplete="new-password" ${c ? 'placeholder="guardado — preencha só para trocar"' : 'required'}></label>
    ${Array.from({ length: 5 }, (_, i) => `<div class="row2 bk">
      <label>Banco ${i + 1}<input id="bn${i}" autocomplete="off" placeholder="${i ? '' : 'ex.: Inter'}" value="${esc(c?.items[i]?.name ?? '')}"></label>
      <label>itemId<input id="bi${i}" autocomplete="off" spellcheck="false" value="${esc(c?.items[i]?.id ?? '')}"></label></div>`).join('')}
    <p class="note" id="msg" hidden></p>
    <div class="stack"><button value="save" class="primary">Testar e salvar</button>
      ${c ? '<button value="forget" class="ghost danger-t">Desconectar deste aparelho</button>' : ''}
      <button value="x" class="ghost">Cancelar</button></div>`);
  const v = (id: string) => d.querySelector<HTMLInputElement>('#' + id)!.value.trim();
  const msg = (t: string) => { const m = d.querySelector<HTMLElement>('#msg')!; m.hidden = !t; m.textContent = t; };
  const btn = d.querySelector<HTMLButtonElement>('button[value=save]')!;
  d.querySelector('form')!.addEventListener('submit', async (e) => {
    if ((e as SubmitEvent).submitter !== btn) return;
    e.preventDefault();
    const clientId = uuid(v('cid')), secret = v('sec') || c?.secret || '';
    if (!clientId) return msg('O Client ID não parece completo.');
    if (!secret) return msg('Preencha o Client Secret.');
    const items = [];
    for (let i = 0; i < 5; i++) {
      if (!v('bn' + i) && !v('bi' + i)) continue;
      const id = uuid(v('bi' + i));
      if (!id) return msg(`O itemId do banco ${i + 1} não parece completo.`);
      items.push({ id, name: v('bn' + i) || `Banco ${i + 1}` });
    }
    if (!items.length) return msg('Preencha pelo menos um banco.');
    msg(''); btn.disabled = true; btn.textContent = 'Testando…';
    try {
      await pluggyAuth({ clientId, secret });
      if (!d.open) return; // fechou enquanto testava: não guarda nada
      savePluggy({ clientId, secret, items });
      d.close('ok');
    } catch (err: any) { msg(err?.message ?? 'Não consegui conectar.'); btn.disabled = false; btn.textContent = 'Testar e salvar'; }
  });
  d.addEventListener('close', async () => {
    if (d.returnValue === 'ok') { banks = null; openBanks(); }
    if (d.returnValue === 'forget' && await confirmBox('Apagar deste aparelho os dados de acesso aos bancos? O acesso no Pluggy continua existindo até você cancelar lá.', 'Desconectar', true)) {
      forgetPluggy(); banks = null; banksErr = ''; banksRun++; toast('Bancos desconectados deste aparelho.');
    }
  });
}

/** Lista de meses quitados (fica escondida no menu ⋮ → Ver meses quitados). */
function quitadosDialog() {
  const d = modal(`<h3>Meses quitados</h3>
    <div class="stack">
      ${allMonths().filter((x) => isQuitado(x.year, x.m)).map((x) => `<button value="q:${x.year}:${x.m}" class="ghost">✓ ${MES_CURTO[x.m]}/${x.year}</button>`).join('')}
      <button value="x" class="primary">Fechar</button>
    </div>`);
  d.addEventListener('close', () => {
    if (!d.returnValue.startsWith('q:')) return;
    const [, y, mm] = d.returnValue.split(':').map(Number);
    cur = { year: y, m: mm }; showQuitado = mKey(y, mm); view = 'mes'; render();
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
  if (diff < 0) return { cls: 'past', txt: 'vencida' };
  // semana vigente: de domingo a sábado
  const week = diff <= 6 - today.getDay() ? ' week' : '';
  if (diff === 0) return { cls: 'today' + week, txt: 'vence hoje' };
  if (diff === 1) return { cls: 'soon' + week, txt: 'vence amanhã' };
  if (diff <= 7) return { cls: 'soon' + week, txt: `em ${diff} dias` };
  return { cls: week.trim(), txt: '' };
}

/** Último mês (mm/aaaa) em que cada conta/consignado tem valor, olhando todas as abas de ano. */
function endMonths(): Map<string, string> {
  const ends = new Map<string, string>();
  const sorted = [...years.values()].sort((a, b) => a.year - b.year);
  for (const y of sorted)
    for (const [kind, rows] of [['a', y.accounts], ['c', y.consig]] as const)
      for (const r of rows)
        r.amounts.forEach((v, m) => {
          if (v !== null && v !== 0) ends.set(kind + r.name.trim().toLowerCase(), `${String(m + 1).padStart(2, '0')}/${y.year}`);
        });
  // Conta que vai até o último mês da planilha é recorrente: não mostra "Finaliza em".
  const lastYear = sorted.length ? sorted[sorted.length - 1].year : 0;
  for (const [k, v] of ends) if (v === `12/${lastYear}`) ends.delete(k);
  return ends;
}
const endTag = (e?: string) => {
  if (!e) return '';
  // conta que termina no próprio mês exibido: destaque "Finaliza este mês" em verde
  if (e === `${String(cur.m + 1).padStart(2, '0')}/${cur.year}`) return '<span class="end last">Finaliza este mês</span>';
  return `<span class="end">Finaliza em ${e}</span>`;
};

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
  const inc = incomes(ys, m);
  const ends = endMonths();
  const aReceber = inc.filter((i) => !i.done), recebidos = inc.filter((i) => i.done);
  // saldo do mês = o que falta receber − o que falta pagar (muda a cada conta marcada como paga/recebida)
  const faltaReceber = aReceber.reduce((t, i) => t + i.value, 0);
  const saldo = Math.round((faltaReceber - falta) * 100) / 100 || 0;
  const neg = saldo < 0;
  const incRow = (i: Income, cls = '') => `<li class="bill in ${cls}" data-inc="${i.key}">
      <span class="day">${i.day ? `<small>dia</small>${i.day}` : ICON.in}</span>
      <span class="nm">${esc(i.name)}</span>
      <b class="pos">${money(i.value)}</b><i class="chev">${ICON.chev}</i></li>`;
  const row = (a: Account, cls = '') => {
    const d = dueInfo(a.day);
    return `<li class="bill ${cls} ${d.cls}" data-row="${a.row}">
      <span class="day"><small>dia</small>${a.day ?? '–'}</span>
      <span class="nm">${esc(a.name)}${d.txt && !cls ? `<em>${d.txt}</em>` : ''}</span>
      ${cls ? '' : endTag(ends.get('a' + a.name.trim().toLowerCase()))}<b>${money(a.amounts[m])}</b><i class="chev">${ICON.chev}</i></li>`;
  };
  return `${monthNav()}
  <section class="hero ${neg ? 'neg' : 'pos'}">
    <small>Saldo do mês</small>
    <strong>${money(saldo)}</strong>
    <div class="hero-row"><span>A receber <b>${money(faltaReceber)}</b></span><span>A pagar <b>${money(falta)}</b></span></div>
    <div class="bar"><i style="width:${pct}%"></i></div>
    <div class="hero-row sm"><span>Pago ${money(pago)}</span><span>${pct}%</span></div>
  </section>
  <div class="sec-h"><h3>A pagar</h3><span>${abertas.length ? money(falta) : ''}</span></div>
  <ul class="bills">${abertas.map((a) => row(a)).join('') || `<li class="done">${ICON.check}<span>Tudo pago neste mês</span></li>`}</ul>
  <div class="sec-h"><h3>A receber</h3><span class="pos">${aReceber.length ? money(faltaReceber) : ''}</span></div>
  <ul class="bills">${aReceber.map((i) => incRow(i)).join('') || `<li class="done">${ICON.check}<span>Tudo recebido neste mês</span></li>`}</ul>
  ${ys.consig.length ? `<details class="fold"><summary><span>Consignados</span><b>${money(s.consignados)}</b></summary>
    <ul class="bills small">${ys.consig.filter((c) => c.amounts[m] !== null).map((c) => `<li class="bill static"><span class="nm">${esc(c.name)}</span>${endTag(ends.get('c' + c.name.trim().toLowerCase()))}<b>${money(c.amounts[m])}</b></li>`).join('')}</ul></details>` : ''}
  ${recebidos.length ? `<details class="fold"><summary><span>Recebidos (${recebidos.length})</span><b>${money(recebidos.reduce((t, i) => t + i.value, 0))}</b></summary>
    <ul class="bills small">${recebidos.map((i) => incRow(i, 'paid')).join('')}</ul></details>` : ''}
  ${pagas.length ? `<details class="fold"><summary><span>Pagas (${pagas.length})</span><b>${money(pago)}</b></summary>
    <ul class="bills small">${pagas.map((a) => row(a, 'paid')).join('')}</ul></details>` : ''}
  ${sem.length ? `<details class="fold"><summary><span>Sem parcela (${sem.length})</span></summary>
    <ul class="bills small">${sem.map((a) => `<li class="bill muted" data-row="${a.row}"><span class="nm">${esc(a.name)}</span><b>—</b></li>`).join('')}</ul></details>` : ''}`;
}

function yearView(ys: YearSheet | undefined): string {
  if (!ys) return `<p class="empty">Nenhuma aba de ano encontrada.</p>`;
  const ylist = [...years.values()].map((y) => y.year).sort();
  const ms = Array.from({ length: 12 }, (_, m) => m).filter((m) => !isQuitado(ys.year, m) || mKey(ys.year, m) === showQuitado);
  const nq = 12 - ms.length;
  const sum = (a: (number | null)[]) => a.reduce<number>((t, v) => t + (v ?? 0), 0);
  const saldoAno = sum(ys.saldo?.amounts ?? []);
  const entraAno = sum(Array.from({ length: 12 }, (_, m) => summary(ys, m).receber));
  const saiAno = sum(ys.totals);
  const cells = (arr: (number | null)[], f: (v: number | null, m: number) => string) => ms.map((m) => f(arr[m], m)).join('');
  return `<div class="monthnav"><select id="ysel">${ylist.map((y) => `<option ${y === ys.year ? 'selected' : ''}>${y}</option>`).join('')}</select></div>
  <section class="hero ${saldoAno < 0 ? 'neg' : 'good'}">
    <small>Saldo do ano ${ys.year}</small>
    <strong>${money(saldoAno)}</strong>
    <div class="hero-row"><span>Entra <b>${money(entraAno)}</b></span><span>Contas <b>${money(saiAno)}</b></span></div>
  </section>
  <div class="gridwrap"><table class="grid">
    <thead><tr><th class="stick">Conta</th>${ms.map((i) => `<th class="${i === cur.m ? 'cur' : ''}">${MES_CURTO[i]}</th>`).join('')}</tr></thead>
    <tbody>
    ${ys.accounts.map((a) => `<tr><th class="stick"><span class="d">${a.day ?? ''}</span>${esc(a.name)}</th>${cells(a.amounts, (v, m) =>
      `<td data-row="${a.row}" data-m="${m}" class="${v === null ? 'off' : isPaid(ys.year, m, a.name) ? 'paid' : ''} ${m === cur.m ? 'cur' : ''}">${v === null ? '' : v.toLocaleString('pt-BR', { minimumFractionDigits: 2, maximumFractionDigits: 2 })}</td>`)}</tr>`).join('')}
    <tr class="total"><th class="stick">Total</th>${cells(ys.totals, (v) => `<td>${money(v)}</td>`)}</tr>
    ${ys.consig.map((c) => `<tr class="cons"><th class="stick">Consig. ${esc(c.name)}</th>${cells(c.amounts, (v) => `<td>${v === null ? '' : money(v)}</td>`)}</tr>`).join('')}
    ${ys.footer.map((f) => `<tr class="${f === ys.saldo ? 'saldo' : 'cons'}"><th class="stick">${esc(f.label)}</th>${cells(f.amounts, (v, m) => {
      const ok = (f === ys.sal || f === ys.adi) && isPaid(ys.year, m, f === ys.sal ? 'Salário' : 'Adiantamento');
      return `<td class="${(v ?? 0) < 0 ? 'negt' : ''} ${ok ? 'paid' : ''}">${money(v)}</td>`;
    })}</tr>`).join('')}
    </tbody></table></div>
  <p class="hint center">Verde = paga/recebido · escura = sem parcela${nq ? ` · ${nq} ${nq > 1 ? 'meses ocultos (quitados ou sem lançamentos)' : 'mês oculto (quitado ou sem lançamentos)'}` : ''}</p>`;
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

/** "Saldo restante" da aba VV (dívida pausada), se existir. */
function vvRestante(): number {
  const n = sheetNames.find((x) => isClassic(x));
  const g = n ? grids.get(n) : undefined;
  if (!g) return 0;
  for (let i = 0; i < g.values.length; i++)
    for (let j = 0; j < g.values[i].length; j++)
      if (/saldo\s*restante/i.test(String(g.values[i][j] ?? '')))
        for (let k = i + 1; k < g.values.length; k++) { const v = g.values[k]?.[j]; if (typeof v === 'number') return v; }
  return 0;
}

function totalView(): string {
  // a tela Total considera só 2027 em diante (2026 fica de fora, a pedido)
  const ylist = [...years.values()].filter((y) => y.year >= 2027).sort((a, b) => a.year - b.year);
  if (!ylist.length) return '<p class="empty">Nenhuma aba de ano encontrada.</p>';
  const sum = (a: (number | null | undefined)[]) => a.reduce<number>((t, v) => t + (v ?? 0), 0);
  const M = Array.from({ length: 12 }, (_, m) => m);
  const per = ylist.map((ys) => {
    // só o que falta: o que foi marcado como pago/recebido sai da conta (igual à tela Mês)
    const inc = M.map((m) => incomes(ys, m));
    const pend = inc.flat().filter((i) => !i.done);
    const of = (k: Income['kind']) => sum(pend.filter((i) => i.kind === k).map((i) => i.value));
    const entra = sum(pend.map((i) => i.value));
    const sai = sum(ys.accounts.flatMap((a) => M.filter((m) => !isPaid(ys.year, m, a.name)).map((m) => a.amounts[m])));
    // consignado sai descontado do salário: some junto quando o salário do mês é recebido
    const cons = sum(M.filter((m) => inc[m].some((i) => i.kind === 'sal' && !i.done)).map((m) => summary(ys, m).consignados));
    return { year: ys.year, entra, sai, saldo: entra - sai, sal: of('sal'), adi: of('adi'), ext: of('rec'), cons,
      entraTudo: sum(M.map((m) => summary(ys, m).receber)), saiTudo: sum(ys.totals) };
  });
  const T = (k: keyof typeof per[0]) => sum(per.map((p) => p[k] as number));
  const vv = vvRestante();
  const entra = T('entra'), contas = T('sai'), sai = contas + vv, saldo = entra - sai;
  const entraTudo = T('entraTudo'), saiTudo = T('saiTudo') + vv;
  const span = `${ylist[0].year} a ${ylist[ylist.length - 1].year}`;
  return `<div class="monthnav"><h2>Total · ${span}</h2></div>
  <section class="hero blue">
    <small>${ICON.in} Falta entrar</small><strong>${money(entra)}</strong>
    <div class="hero-row sm"><span>Salário líquido <b>${money(T('sal'))}</b></span><span>Adiant. <b>${money(T('adi'))}</b></span></div>
    <div class="hero-row sm"><span>Extras (recebíveis) <b>${money(T('ext'))}</b></span><span>Consignados descontados <b>${money(T('cons'))}</b></span></div>
    <div class="hero-row sm full"><span>Contando o que já recebi: ${money(entraTudo)}</span></div>
  </section>
  <section class="hero red">
    <small>${ICON.out} Falta sair</small><strong>${money(sai)}</strong>
    <div class="hero-row sm"><span>Contas <b>${money(contas)}</b></span>${vv ? `<span>Classic (pausado) <b>${money(vv)}</b></span>` : ''}</div>
    <div class="hero-row sm full"><span>Contando o que já paguei: ${money(saiTudo)}</span></div>
  </section>
  <section class="hero ${saldo < 0 ? 'neg' : 'good'}">
    <small>Saldo geral</small><strong>${money(saldo)}</strong>
    <div class="hero-row sm"><span>Falta entrar − falta sair, de ${span}</span></div>
    <div class="hero-row sm full"><span>Contando o que já paguei e recebi: ${money(entraTudo - saiTudo)}</span></div>
  </section>
  <div class="sec-h"><h3>Por ano</h3></div>
  <ul class="bills small yrs">${per.map((p) => `<li class="bill static"><span class="nm"><b>${p.year}</b><em>entra ${money(p.entra)} · sai ${money(p.sai)}</em></span>
    <b class="${p.saldo < 0 ? 'negt' : 'pos'}">${money(p.saldo)}</b></li>`).join('')}</ul>
  <p class="hint center">Só o que ainda não foi marcado como pago ou recebido${vv ? ' + saldo restante da Classic' : ''}.</p>`;
}

const otherSheets = () => sheetNames.filter((n) => !years.has(n) && !isInternal(n));
/** A aba continua se chamando "VV" na planilha; no app ela aparece como "Classic". */
const isClassic = (n: string) => n.trim().toUpperCase() === 'VV';

/** Classic: só os anos com seus valores e o total (o resto da aba fica apenas na planilha). */
function classicRows(g: Grid): string {
  const out: string[] = [];
  for (const r of g.values) {
    const j = r.findIndex((v) => /^(20\d\d|total)$/i.test(String(v ?? '').trim()));
    const v = j >= 0 ? r[j + 1] : null;
    if (typeof v !== 'number') continue;
    const label = String(r[j]).trim();
    out.push(`<li class="bill static ${/total/i.test(label) ? 'sum' : ''}"><span class="nm">${esc(label)}</span><b>${money(v)}</b></li>`);
  }
  return `<ul class="bills small">${out.join('')}</ul>`;
}

/** Abas extras da planilha (menu ⋮ → Outras), somente leitura. */
function outrasDialog() {
  const table = (g: Grid) => `<div class="gridwrap"><table class="grid plain">${g.values.map((r, i) =>
    r.some((v) => v !== '' && v !== null) ? `<tr>${r.map((v, j) => `<td>${cellText(v, g.formats[i]?.[j])}</td>`).join('')}</tr>` : '').join('')}</table></div>`;
  modal(`<h3>Outras</h3>
    ${otherSheets().map((n) => `<div class="sec-h"><h3>${esc(isClassic(n) ? 'Classic' : n)}</h3>${isClassic(n) ? '<span>pausado</span>' : ''}</div>
      ${isClassic(n) ? classicRows(grids.get(n)!) : table(grids.get(n)!)}`).join('')}
    <div class="stack"><button value="x" class="primary">Fechar</button></div>`);
}

function bindView(ys: YearSheet | undefined) {
  const q = <T extends Element>(s: string) => $app.querySelector<T>(s);
  q<HTMLButtonElement>('#prev')?.addEventListener('click', () => stepMonth(-1));
  q<HTMLButtonElement>('#next')?.addEventListener('click', () => stepMonth(1));
  q<HTMLSelectElement>('#ysel')?.addEventListener('change', (e) => { cur.year = Number((e.target as HTMLSelectElement).value); render(); });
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
  $app.querySelectorAll<HTMLElement>('li.bill[data-inc]').forEach((li) => li.onclick = () => {
    const i = incomes(ys, cur.m).find((x) => x.key === li.dataset.inc);
    if (i) incomeSheet(ys, i, cur.m);
  });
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
        await resolved(ys, m, `${acc.name}: paga ✓`);
      });
    } else if (d.returnValue === 'unpay' && entry) {
      await guard('Desmarcando…', async () => {
        const era = await reopening(ys, m);
        await unmarkPaid(ed, ys, acc, m, entry);
        await afterWrite([PAID_SHEET, ys.name], undefined, `${acc.name}: voltou para "A pagar"${era ? ' — mês reaberto' : ''}`);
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
        const antes = quitados();
        if (nv !== v) change = await ed.setAmount(ys, acc.row, m, nv, v, locked);
        if (nd && nd !== acc.day && nd >= 1 && nd <= 31) await ed.setDay(ys, acc, nd);
        await afterWrite([ys.name], change);
        await revealReopened(antes);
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

/** Depois de pagar/receber algo: se o mês ficou todo resolvido, oculta a coluna na planilha e some do app. */
async function resolved(ys: YearSheet, m: number, msg: string) {
  if (isQuitado(ys.year, m)) {
    await ed.be.setColumnHidden(ys.name, colLetter(ys.monthCols[m]), true);
    if (showQuitado === mKey(ys.year, m)) showQuitado = '';
    skipQuitado(1);
    render();
    toast(`${MESES[m]} ${ys.year} quitado ✓ — mês ocultado.`, undefined, 7000);
  } else { render(); toast(msg); }
}
/** Antes de desfazer um pagamento/recebimento: se o mês estava quitado, reexibe a coluna. */
async function reopening(ys: YearSheet, m: number) {
  const era = isQuitado(ys.year, m);
  if (era) await ed.be.setColumnHidden(ys.name, colLetter(ys.monthCols[m]), false);
  if (showQuitado === mKey(ys.year, m)) showQuitado = '';
  return era;
}

/** Meses resolvidos agora (coluna oculta na planilha). Usar antes de lançar algo novo. */
const quitados = () => allMonths().filter((x) => isQuitado(x.year, x.m));
/** Depois de lançar: reexibe a coluna dos meses que estavam resolvidos e voltaram a ter algo pendente. */
async function revealReopened(antes: { year: number; m: number }[]) {
  for (const { year, m } of antes) {
    const ys = yearSheet(year);
    if (ys && !isQuitado(year, m)) await ed.be.setColumnHidden(ys.name, colLetter(ys.monthCols[m]), false);
  }
}

function incomeSheet(ys: YearSheet, i: Income, m: number) {
  const d = modal(`
    <div class="sheet-h"><h3>${esc(i.name)}</h3><p>${MES_CURTO[m]}/${ys.year}${i.day ? ` · dia ${i.day}` : ''}</p><strong class="pos">${money(i.value)}</strong></div>
    <div class="actions-big">
      ${i.done
        ? `<button value="undo" class="act">${ICON.undo}<span>Desmarcar</span></button>`
        : `<button value="ok" class="act recv">${ICON.check}<span>Recebido</span></button>`}
      <button value="edit" class="act">${ICON.edit}<span>Editar</span></button>
    </div>
    ${i.kind === 'rec' && !i.done ? '<div class="links"><button value="del" class="link danger-t">Remover recebível</button></div>' : ''}
    <button value="x" class="ghost wide">Fechar</button>`);
  d.addEventListener('close', async () => {
    const act = d.returnValue;
    const f = i.kind === 'sal' ? ys.sal! : i.kind === 'adi' ? ys.adi! : null;
    if (act === 'ok') {
      await guard('Marcando como recebido…', async () => {
        if (f) { await markPaid(ed, ys, { ...f, name: i.name }, m, grids.get(PAID_SHEET), sheetNames); await Promise.all([PAID_SHEET, ys.name].map(reloadSheet)); }
        else { await setRecStatus(ed, i.rec!, 'Recebido'); await reloadSheet(REC_SHEET); }
        await resolved(ys, m, `${i.name}: recebido ✓`);
      });
    } else if (act === 'undo') {
      await guard('Desmarcando…', async () => {
        const era = await reopening(ys, m);
        if (f) { const e = paid.get(paidKey(ys.year, m, i.name)); if (e) await unmarkPaid(ed, ys, f, m, e); await afterWrite([PAID_SHEET, ys.name], undefined, `${i.name}: voltou para "A receber"${era ? ' — mês reaberto' : ''}`); }
        else { await setRecStatus(ed, i.rec!, ''); await afterWrite([REC_SHEET], undefined, `${i.name}: voltou para "A receber"${era ? ' — mês reaberto' : ''}`); }
      });
    } else if (act === 'edit') {
      if (f) footEditDialog(ys, f, i.name, m); else recDialog(i.rec);
    } else if (act === 'del') {
      const ok = await confirmBox(`Remover <b>${esc(i.name)}</b> (${money(i.value)}) de ${MES_CURTO[m]}/${ys.year}?<br><br>Ele sai do saldo. Na planilha a linha só fica oculta (nada é apagado).`, 'Remover', true);
      if (!ok) return;
      await guard('Removendo…', async () => { await setRecStatus(ed, i.rec!, 'Removido'); await Promise.all([REC_SHEET, ys.name].map(reloadSheet)); await resolved(ys, m, `${i.name}: removido.`); });
    }
  });
}

/** Edita salário (valor base, antes dos consignados) ou adiantamento. */
function footEditDialog(ys: YearSheet, f: FooterRow, name: string, m: number) {
  const g = grids.get(ys.name)!;
  const base = footerBase(g, ys, f, m);
  const isSal = f === ys.sal;
  const d = modal(`
    <div class="sheet-h"><h3>Editar · ${esc(name)}</h3><p>${MES_CURTO[m]}/${ys.year}</p></div>
    <label>${isSal ? 'Salário base (antes dos consignados)' : 'Valor'}<input id="v" inputmode="decimal" value="${moneyInput(base)}"></label>
    ${isSal ? '<p class="hint">Os consignados continuam sendo descontados automaticamente (e o 13º de nov/dez continua somado).</p>' : ''}
    <label class="check"><input id="next" type="checkbox"> Aplicar também aos meses seguintes</label>
    <div class="stack"><button value="save" class="primary">Salvar</button><button value="x" class="ghost">Cancelar</button></div>`);
  d.addEventListener('close', async () => {
    if (d.returnValue !== 'save') return;
    const nv = parseMoney(d.querySelector<HTMLInputElement>('#v')!.value);
    if (nv === null) return;
    const all = d.querySelector<HTMLInputElement>('#next')!.checked;
    await guard('Salvando…', async () => {
      const touched: string[] = [];
      for (const y of [...years.values()].sort((a, b) => a.year - b.year)) {
        if (y.year < ys.year || (!all && y.year !== ys.year)) continue;
        const ff = isSal ? y.sal : y.adi;
        if (!ff) continue;
        for (let mm = y.year === ys.year ? m : 0; mm < 12; mm++) {
          if (!all && mm !== m) continue;
          if (ff.amounts[mm] === null) continue;
          busy(`Salvando ${MES_CURTO[mm]}/${y.year}…`);
          await setFooterBase(ed, grids.get(y.name)!, y, ff, mm, nv);
        }
        touched.push(y.name);
      }
      await afterWrite(touched);
    });
  });
}

/** Novo recebível (rec = undefined) ou edição de um existente. */
function recDialog(rec?: Rec) {
  const ylist = [...years.values()].map((y) => y.year).sort();
  const d = modal(`
    <div class="sheet-h"><h3>${rec ? 'Editar recebível' : 'Novo recebível'}</h3></div>
    <label>Descrição<input id="n" required placeholder="ex.: Trabalho extra, Fulano me deve" value="${esc(rec?.desc ?? '')}" autocomplete="off"></label>
    <div class="row2">
      <label>Valor<input id="v" inputmode="decimal" required placeholder="0,00" value="${rec ? moneyInput(rec.value) : ''}"></label>
      <label>Dia<input id="day" type="number" min="1" max="31" value="${rec?.day ?? ''}"></label>
    </div>
    ${rec ? '' : `<div class="row2">
      <label>Mês<input id="ini" type="month" value="${cur.year}-${String(cur.m + 1).padStart(2, '0')}" min="${ylist[0]}-01" max="${ylist[ylist.length - 1]}-12"></label>
      <label>Vezes<input id="qt" type="number" min="1" max="240" value="1"></label>
    </div>`}
    <div class="stack"><button value="save" class="primary">Salvar</button><button value="x" class="ghost">Cancelar</button></div>`);
  const $ = (id: string) => d.querySelector<HTMLInputElement>('#' + id);
  d.querySelector<HTMLButtonElement>('button[value=save]')!.addEventListener('click', (e) => {
    if (!$('n')!.value.trim() || !parseMoney($('v')!.value)) { e.preventDefault(); toast('Preencha descrição e valor.'); }
  });
  d.addEventListener('close', async () => {
    if (d.returnValue !== 'save') return;
    const desc = $('n')!.value.trim(), value = parseMoney($('v')!.value)!, day = Number($('day')!.value) || 0;
    await guard('Gravando…', async () => {
      const antes = quitados();
      if (rec) {
        await editRec(ed, rec, { desc, value, day: day || (rec.day ?? 0) });
      } else {
        const [y, mo] = $('ini')!.value.split('-').map(Number);
        const n = Math.max(1, Number($('qt')!.value) || 1);
        const items = Array.from({ length: n }, (_, k) => ({ year: y + Math.floor((mo - 1 + k) / 12), m: (mo - 1 + k) % 12, day, desc, value }));
        await addRecs(ed, grids.get(REC_SHEET), sheetNames, items);
      }
      await loadAll();
      await revealReopened(antes);
      render();
      toast(rec ? 'Recebível atualizado.' : 'Recebível salvo — já entra no saldo do mês.');
    });
  });
}

function addChoice() {
  const d = modal(`<div class="sheet-h"><h3>Adicionar</h3></div>
    <div class="actions-big">
      <button value="conta" class="act pay-out">${ICON.out}<span>Conta</span></button>
      <button value="rec" class="act recv">${ICON.in}<span>Recebível</span></button>
    </div>
    <button value="x" class="ghost wide">Fechar</button>`);
  d.addEventListener('close', () => { if (d.returnValue === 'conta') addDialog(); if (d.returnValue === 'rec') recDialog(); });
}

function consigDialog() {
  const all = [...years.values()];
  const roman = nextRoman(all);
  const ylist = all.map((y) => y.year).sort();
  const d = modal(`
    <div class="sheet-h"><h3>Novo consignado (${roman})</h3><p>Desconta do salário nos meses escolhidos</p></div>
    <label>Valor da parcela<input id="v" inputmode="decimal" required placeholder="0,00"></label>
    <div class="row2">
      <label>1ª parcela<input id="ini" type="month" value="${cur.year}-${String(cur.m + 1).padStart(2, '0')}" min="${ylist[0]}-01" max="${ylist[ylist.length - 1]}-12"></label>
      <label>Parcelas<input id="qt" type="number" min="1" max="240" value="12"></label>
    </div>
    <div class="stack"><button value="save" class="primary">Salvar</button><button value="x" class="ghost">Cancelar</button></div>`);
  const $ = (id: string) => d.querySelector<HTMLInputElement>('#' + id)!;
  d.addEventListener('close', async () => {
    if (d.returnValue !== 'save') return;
    const v = parseMoney($('v').value);
    if (!v) return toast('Valor inválido.');
    const [y, mo] = $('ini').value.split('-').map(Number);
    const n = Math.max(1, Number($('qt').value) || 1);
    const ok = await confirmBox(`Lançar consignado <b>${roman}</b>: ${n}× ${money(v)} a partir de ${MES_CURTO[mo - 1]}/${y}?`, 'Lançar');
    if (!ok) return;
    await guard('Gravando…', async () => {
      const r = await addConsignado(ed, sheetNames, roman, v, y, mo - 1, n, (t) => busy(t));
      await loadAll();
      render();
      toast(`${r.written} parcela(s) do consignado ${roman} salvas.${r.missing.length ? ` Sem aba: ${r.missing.join(', ')}.` : ''}`, undefined, 8000);
    });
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
      const antes = quitados();
      const r = await ed.addInstallments({ name: nm, day, value: v!, year: y, month: mo - 1, n, sheets: sheetNames }, (t) => busy(t));
      await loadAll();
      await revealReopened(antes);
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
    if (!acc) {
      // Entrada automática: com a conta já lembrada neste aparelho, vai direto para a Microsoft
      // (sem a tela de boas-vindas nem a de escolher conta). Só tenta uma vez por abertura.
      const hint = localStorage.getItem(LS.hint);
      if (hint && !localStorage.getItem(LS.out) && !sessionStorage.getItem(AUTO)) {
        sessionStorage.setItem(AUTO, '1');
        busy('Entrando…');
        try { await login(hint); return; } catch { busy(null); }
      }
      return welcome();
    }
    sessionStorage.removeItem(AUTO);
    if (!ALLOWED_ACCOUNT_HASHES.includes(await accountHash(acc.localAccountId))) {
      await forgetAccount();
      localStorage.removeItem(LS.file);
      localStorage.removeItem(LS.hint);
      return welcome('Esta conta não tem permissão. Este app é de uso exclusivo do proprietário.');
    }
    localStorage.setItem(LS.hint, acc.username);
    localStorage.removeItem(LS.out);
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
  if (be.kind === 'graph') receiveDialog();
}

if ('serviceWorker' in navigator && location.protocol === 'https:') navigator.serviceWorker.register('./sw.js');
catchLink();
// link do QR aberto com o app já na tela: recarrega para pedir o código
window.addEventListener('hashchange', () => { catchLink(); if (pendingLink()) location.reload(); });
start();

// Somente em desenvolvimento local: permite inspecionar a planilha pelo console.
if (import.meta.env.DEV) (window as any).__app = { get be() { return be; }, grids, years, pluggyDialog, sendDialog, receiveDialog, pack, unpack, qrImage };
