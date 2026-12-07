import './style.css';
import { Backend } from './backend';
import { demoBackend } from './demo';
import { initAuth, login, logout, forgetAccount, searchFiles, graphBackend, FileRef } from './graph';
import { CLIENT_ID, ALLOWED_ACCOUNT_HASHES, accountHash } from './config';
import { Grid } from './grid';
import { YearSheet, parseYear, isYearSheet, summary, money, MESES, MES_CURTO, Account } from './model';
import { Editor, Change } from './ops';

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
  if (!otherSel) otherSel = sheetNames.find((n) => !years.has(n)) ?? '';
}

async function reloadSheet(name: string) {
  const g = await be!.loadSheet(name);
  grids.set(name, g);
  if (isYearSheet(name)) { const ys = parseYear(g); if (ys) years.set(name, ys); }
}

function pickInitialMonth() {
  const ys = [...years.keys()].map(Number).sort();
  if (!ys.length) return;
  const now = new Date();
  if (years.has(String(now.getFullYear()))) cur = { year: now.getFullYear(), m: now.getMonth() };
  else if (ys[0] > now.getFullYear()) cur = { year: ys[0], m: 0 };
  else cur = { year: ys[ys.length - 1], m: 11 };
}

const yearSheet = (y = cur.year) => years.get(String(y)) ?? [...years.values()].find((v) => v.year === y);

// ---------- tela principal ----------
function render() {
  const ys = yearSheet();
  $app.innerHTML = `
  <header class="top">
    <div><b>Minhas Contas</b><small>${esc(be!.fileName)}${be!.kind === 'demo' ? ' · <span class="tag">demo</span>' : ''}</small></div>
    <div class="row">
      <button id="refresh" class="icon" title="Atualizar">⟳</button>
      <button id="menu" class="icon" title="Opções">⋮</button>
    </div>
  </header>
  <main id="main">${view === 'mes' ? monthView(ys) : view === 'ano' ? yearView(ys) : otherView()}</main>
  ${view !== 'outras' ? '<button id="add" class="fab" title="Incluir conta">＋</button>' : ''}
  <nav class="tabs">
    <button data-v="mes" class="${view === 'mes' ? 'on' : ''}">📅<span>Mês</span></button>
    <button data-v="ano" class="${view === 'ano' ? 'on' : ''}">📊<span>Ano</span></button>
    <button data-v="outras" class="${view === 'outras' ? 'on' : ''}">📁<span>Outras abas</span></button>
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
      ${be!.kind === 'graph' ? '<button value="file" class="ghost">Trocar de planilha</button>' : ''}
      <button value="out" class="ghost">${be!.kind === 'demo' ? 'Sair da demonstração' : 'Sair da conta Microsoft'}</button>
      <button value="x" class="primary">Fechar</button>
    </div>`);
  d.addEventListener('close', () => {
    if (d.returnValue === 'file') { localStorage.removeItem(LS.file); start(); }
    if (d.returnValue === 'out') {
      if (be!.kind === 'demo') { localStorage.removeItem(LS.mode); be = null; start(); }
      else { localStorage.removeItem(LS.file); logout(); }
    }
  });
}

function monthNav() {
  const ylist = [...years.values()].map((y) => y.year).sort();
  const first = ylist[0], last = ylist[ylist.length - 1];
  const prevOk = cur.year > first || cur.m > 0;
  const nextOk = cur.year < last || cur.m < 11;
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
  const contas = ys.accounts.filter((a) => a.amounts[m] !== null).sort((a, b) => (a.day ?? 99) - (b.day ?? 99));
  const sem = ys.accounts.filter((a) => a.amounts[m] === null);
  const saldoCls = s.saldo === null ? '' : s.saldo < 0 ? 'neg' : 'pos';
  return `${monthNav()}
  <section class="cards">
    <div class="kpi out"><small>A pagar</small><b>${money(s.pagar)}</b><span>${contas.length} contas</span></div>
    <div class="kpi in"><small>A receber</small><b>${money(s.receber)}</b><span>salário + adiantamento</span></div>
    <div class="kpi saldo ${saldoCls}"><small>Saldo do mês</small><b>${money(s.saldo)}</b><span>${s.saldo !== null && s.saldo < 0 ? 'falta dinheiro' : 'sobra'}</span></div>
  </section>
  <h3 class="sec">Contas do mês</h3>
  <ul class="bills">${contas.map((a) => {
    const d = dueInfo(a.day);
    return `<li class="bill ${d.cls}" data-row="${a.row}">
      <span class="day">${a.day ?? '–'}</span>
      <span class="nm">${esc(a.name)}${d.txt ? `<em>${d.txt}</em>` : ''}</span>
      <b>${money(a.amounts[m])}</b></li>`;
  }).join('') || '<li class="empty">Nenhuma conta neste mês.</li>'}</ul>
  ${ys.consig.length ? `<h3 class="sec">Consignados (descontados do salário)</h3>
  <ul class="bills small">${ys.consig.filter((c) => c.amounts[m] !== null).map((c) => `<li class="bill"><span class="day r">${esc(c.name)}</span><span class="nm">Consignado ${esc(c.name)}</span><b>${money(c.amounts[m])}</b></li>`).join('')}
    <li class="bill tot"><span class="day"></span><span class="nm">Total descontado</span><b>${money(s.consignados)}</b></li></ul>` : ''}
  <h3 class="sec">Recebimentos e saldo</h3>
  <ul class="bills small">${ys.footer.map((f, i) => `<li class="bill foot ${f.formulaMonths[m] ? '' : 'editable'}" data-foot="${i}">
      <span class="day">${f.formulaMonths[m] ? 'ƒ' : '✎'}</span><span class="nm">${esc(f.label)}</span>
      <b class="${i === ys.footer.length - 1 && (f.amounts[m] ?? 0) < 0 ? 'negt' : ''}">${money(f.amounts[m])}</b></li>`).join('')}</ul>
  ${sem.length ? `<details class="sem"><summary>${sem.length} conta(s) sem parcela neste mês</summary>
    <ul class="bills small">${sem.map((a) => `<li class="bill muted" data-row="${a.row}"><span class="day">${a.day ?? '–'}</span><span class="nm">${esc(a.name)}</span><b>—</b></li>`).join('')}</ul></details>` : ''}
  <p class="hint center">ƒ = calculado pela fórmula da planilha · ✎ = toque para editar</p>`;
}

function yearView(ys: YearSheet | undefined): string {
  if (!ys) return `<p class="empty">Nenhuma aba de ano encontrada.</p>`;
  const ylist = [...years.values()].map((y) => y.year).sort();
  return `<div class="monthnav"><select id="ysel">${ylist.map((y) => `<option ${y === ys.year ? 'selected' : ''}>${y}</option>`).join('')}</select></div>
  <div class="gridwrap"><table class="grid">
    <thead><tr><th class="stick">Conta</th>${MES_CURTO.map((m, i) => `<th class="${i === cur.m ? 'cur' : ''}">${m}</th>`).join('')}</tr></thead>
    <tbody>
    ${ys.accounts.map((a) => `<tr><th class="stick"><span class="d">${a.day ?? ''}</span>${esc(a.name)}</th>${a.amounts.map((v, m) =>
      `<td data-row="${a.row}" data-m="${m}" class="${v === null ? 'off' : ''} ${m === cur.m ? 'cur' : ''}">${v === null ? '' : v.toLocaleString('pt-BR', { minimumFractionDigits: 2, maximumFractionDigits: 2 })}</td>`).join('')}</tr>`).join('')}
    <tr class="total"><th class="stick">Total</th>${ys.totals.map((v) => `<td>${money(v)}</td>`).join('')}</tr>
    ${ys.consig.map((c) => `<tr class="cons"><th class="stick">Consig. ${esc(c.name)}</th>${c.amounts.map((v) => `<td>${v === null ? '' : money(v)}</td>`).join('')}</tr>`).join('')}
    ${ys.footer.map((f, i) => `<tr class="${i === ys.footer.length - 1 ? 'saldo' : 'cons'}"><th class="stick">${esc(f.label)}</th>${f.amounts.map((v) => `<td class="${(v ?? 0) < 0 ? 'negt' : ''}">${money(v)}</td>`).join('')}</tr>`).join('')}
    </tbody></table></div>
  <p class="hint center">Toque numa célula para editar. Células escuras = sem parcela no mês.</p>`;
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
  q<HTMLButtonElement>('#prev')?.addEventListener('click', () => { cur.m--; if (cur.m < 0) { cur.m = 11; cur.year--; } render(); });
  q<HTMLButtonElement>('#next')?.addEventListener('click', () => { cur.m++; if (cur.m > 11) { cur.m = 0; cur.year++; } render(); });
  q<HTMLSelectElement>('#ysel')?.addEventListener('change', (e) => { cur.year = Number((e.target as HTMLSelectElement).value); render(); });
  $app.querySelectorAll<HTMLElement>('.chip').forEach((b) => b.onclick = () => { otherSel = b.dataset.o!; render(); });
  if (!ys) return;
  $app.querySelectorAll<HTMLElement>('li.bill[data-row]').forEach((li) => li.onclick = () => {
    const acc = ys.accounts.find((a) => a.row === Number(li.dataset.row));
    if (acc) editDialog(ys, acc, cur.m);
  });
  $app.querySelectorAll<HTMLElement>('td[data-row]').forEach((td) => td.onclick = () => {
    const acc = ys.accounts.find((a) => a.row === Number(td.dataset.row));
    if (acc) editDialog(ys, acc, Number(td.dataset.m));
  });
  $app.querySelectorAll<HTMLElement>('li.foot.editable').forEach((li) => li.onclick = () => footDialog(ys, Number(li.dataset.foot), cur.m));
}

// ---------- diálogos de edição ----------
async function afterWrite(sheets: string[], change?: Change, msg = 'Salvo na planilha.') {
  await Promise.all(sheets.map(reloadSheet));
  render();
  toast(msg, change ? { label: 'Desfazer', run: () => guard('Desfazendo…', async () => { await ed.undo(change); await reloadSheet(change.sheet); render(); toast('Alteração desfeita.'); }) } : undefined);
}

function editDialog(ys: YearSheet, acc: Account, m: number) {
  const v = acc.amounts[m];
  const locked = acc.formulaMonths[m];
  const d = modal(`
    <h3>${esc(acc.name)}</h3>
    <p class="hint">${MESES[m]} de ${ys.year} · aba ${esc(ys.name)}</p>
    ${locked ? '<p class="note">Este valor vem de uma fórmula na planilha. Para não quebrar nada, edite no Excel.</p>' : ''}
    <label>Valor da parcela<input id="v" inputmode="decimal" placeholder="0,00" value="${moneyInput(v)}" ${locked ? 'disabled' : ''}></label>
    <label>Dia de vencimento (vale para o ano todo nesta aba)<input id="day" type="number" min="1" max="31" value="${acc.day ?? ''}" ${acc.dayIsFormula ? 'disabled' : ''}></label>
    <div class="stack">
      <button value="save" class="primary" ${locked ? 'disabled' : ''}>Salvar</button>
      ${v !== null && !locked ? '<button value="clear" class="ghost">Tirar a parcela deste mês</button>' : ''}
      <button value="end" class="ghost danger-t">Encerrar conta a partir deste mês…</button>
      <button value="x" class="ghost">Cancelar</button>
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
        await afterWrite([ys.name], change, `Parcela de ${MESES[m].toLowerCase()} removida.`);
      });
    } else if (act === 'end') {
      const ok = await confirmBox(`Limpar <b>${esc(acc.name)}</b> de <b>${MESES[m]} ${ys.year}</b> em diante, em todas as abas de ano?<br><br>A linha da conta continua na planilha (nada é excluído), só os valores desses meses ficam vazios/pretos. Um backup é feito antes.`, 'Encerrar', true);
      if (!ok) return;
      await guard('Encerrando…', async () => {
        const n = await ed.endAccount(acc.name, ys.year, m, sheetNames, (t) => busy(t));
        await Promise.all([...years.keys()].map(reloadSheet));
        render();
        toast(`${n} parcela(s) limpas.`);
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
    <h3>Incluir conta / parcelas</h3>
    <label>Nome<input id="n" list="names" required placeholder="ex.: Mercado Livre" autocomplete="off"></label>
    <datalist id="names">${names.map((n) => `<option value="${esc(n)}">`).join('')}</datalist>
    <div class="row2">
      <label>Valor da parcela<input id="v" inputmode="decimal" required placeholder="0,00"></label>
      <label>Dia do vencimento<input id="day" type="number" min="1" max="31" required></label>
    </div>
    <div class="row2">
      <label>Primeira parcela<input id="ini" type="month" value="${cur.year}-${String(cur.m + 1).padStart(2, '0')}" min="${ylist[0]}-01" max="${lastY}-12"></label>
      <label>Nº de parcelas<input id="qt" type="number" min="1" max="600" value="1"></label>
    </div>
    <label class="check"><input id="ate" type="checkbox"> Repetir até o fim da planilha (dez/${lastY})</label>
    <p id="prev" class="note"></p>
    <div class="stack"><button value="save" class="primary">Gravar na planilha</button><button value="x" class="ghost">Cancelar</button></div>`);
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
    $('prev').innerHTML = nm && v ? `${n}× ${money(v)} de ${MES_CURTO[mo - 1]}/${y} a ${MES_CURTO[em]}/${ey}. ${exists ? 'Conta já existe: valores serão gravados na linha dela.' : 'Conta nova: será criada uma linha nova abaixo da última conta.'}${beyond}` : 'Preencha nome e valor para ver o resumo.';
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
      toast(`${r.written} parcela(s) gravadas.${r.missing.length ? ` Abas inexistentes: ${r.missing.join(', ')}.` : ''}`, undefined, 8000);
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
