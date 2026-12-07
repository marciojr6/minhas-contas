// Operações de edição com as regras de segurança:
//  - backup do arquivo antes da 1ª alteração de cada sessão
//  - nunca sobrescreve célula com fórmula
//  - nunca apaga linhas/abas; "remover" = limpar valor do mês e pintar de preto (como na planilha)
import { Backend } from './backend';
import { Grid, addr, colLetter, formula, isFormula } from './grid';
import { YearSheet, parseYear, Account, Row, FooterRow } from './model';

const BLACK = '#000000';

export interface Change { sheet: string; address: string; before: number | null; after: number | null; numberFormat: string }

export class Editor {
  private backedUp = false;
  lastBackup = '';
  constructor(public be: Backend, private onLog: (msg: string) => void) {}

  async ensureBackup() {
    if (this.backedUp || this.be.kind === 'demo') return;
    this.lastBackup = await this.be.backup();
    this.backedUp = true;
    this.onLog(`Backup criado no OneDrive: ${this.lastBackup}`);
  }

  async loadYear(name: string): Promise<{ grid: Grid; ys: YearSheet | null }> {
    const grid = await this.be.loadSheet(name);
    return { grid, ys: parseYear(grid) };
  }

  /** Grava (ou limpa, se value = null) o valor de uma conta num mês. */
  async setAmount(ys: YearSheet, row: number, m: number, value: number | null, prev: number | null, isF: boolean): Promise<Change> {
    if (isF) throw new Error('Essa célula tem fórmula — edite direto no Excel para não quebrar a conta.');
    await this.ensureBackup();
    const a = addr(row, ys.monthCols[m]);
    if (value === null) {
      await this.be.clearContents(ys.name, a);
      await this.be.setFill(ys.name, a, BLACK);
    } else {
      await this.be.setValue(ys.name, a, value, ys.numberFormat || undefined);
      if (prev === null) await this.be.setFill(ys.name, a, null);
    }
    return { sheet: ys.name, address: a, before: prev, after: value, numberFormat: ys.numberFormat };
  }

  async undo(c: Change) {
    if (c.before === null) {
      await this.be.clearContents(c.sheet, c.address);
      await this.be.setFill(c.sheet, c.address, BLACK);
    } else {
      await this.be.setValue(c.sheet, c.address, c.before, c.numberFormat || undefined);
      if (c.after === null) await this.be.setFill(c.sheet, c.address, null);
    }
  }

  async setDay(ys: YearSheet, acc: Account, day: number) {
    if (acc.dayIsFormula) throw new Error('O dia tem fórmula — edite no Excel.');
    await this.ensureBackup();
    await this.be.setValue(ys.name, addr(acc.row, ys.dayCol), day);
  }

  async setFooter(ys: YearSheet, row: number, m: number, value: number, isF: boolean) {
    if (isF) throw new Error('Essa célula é calculada por fórmula — não dá para editar aqui.');
    await this.ensureBackup();
    await this.be.setValue(ys.name, addr(row, ys.monthCols[m]), value, ys.numberFormat || undefined);
  }

  /** Cria uma nova linha de conta logo abaixo da última conta da aba e ajusta a fórmula do TOTAL. */
  async addAccountRow(sheetName: string, name: string, day: number): Promise<YearSheet> {
    await this.ensureBackup();
    const { ys } = await this.loadYear(sheetName);
    if (!ys) throw new Error(`Não reconheci o layout da aba ${sheetName}.`);
    // Ano ainda sem contas: usa a linha em branco logo abaixo do cabeçalho (já somada pelo TOTAL).
    if (!ys.accounts.length && ys.totalRow && ys.totalRow > ys.headerRow + 1) {
      const r = ys.headerRow + 1;
      await this.be.setValue(sheetName, addr(r, ys.dayCol), day);
      await this.be.setValue(sheetName, addr(r, ys.nameCol), name);
      for (const c of ys.monthCols) await this.be.setFill(sheetName, addr(r, c), BLACK);
      return (await this.loadYear(sheetName)).ys!;
    }
    const lastAcc = ys.accounts.length ? ys.accounts[ys.accounts.length - 1].row : ys.headerRow;
    const firstAcc = ys.accounts.length ? ys.accounts[0].row : ys.headerRow + 1;
    const newRow = lastAcc + 1;
    await this.be.insertRow(sheetName, newRow);

    // Recarrega e estende o TOTAL para incluir a nova linha (ex.: SUM(D3:D20) -> SUM(D3:D21))
    const after = await this.loadYear(sheetName);
    const ys2 = after.ys!;
    if (ys2.totalRow) {
      for (const c of ys2.monthCols) {
        if (!isFormula(after.grid, ys2.totalRow, c)) continue;
        const f = String(formula(after.grid, ys2.totalRow, c));
        let changed = false;
        let nf = f.replace(/(\$?[A-Z]{1,3}\$?)(\d+):(\$?[A-Z]{1,3}\$?)(\d+)/g, (all, c1, r1, c2, r2) => {
          if (Number(r2) === lastAcc && Number(r1) <= firstAcc) { changed = true; return `${c1}${r1}:${c2}${newRow}`; }
          return all;
        });
        const L = colLetter(c);
        // já coberta por um intervalo (o Excel estica SUM(D3:D10) sozinho ao inserir a linha)?
        const covered = [...f.matchAll(/\$?[A-Z]{1,3}\$?(\d+):\$?[A-Z]{1,3}\$?(\d+)/g)].some((x) => Number(x[1]) <= newRow && newRow <= Number(x[2]));
        if (!changed && !covered && new RegExp(`\\$?${L}\\$?${lastAcc}(?!\\d)`).test(f)) { nf = `${f}+${L}${newRow}`; changed = true; }
        if (changed) await this.be.setFormula(sheetName, addr(ys2.totalRow, c), nf);
      }
    }
    await this.be.setValue(sheetName, addr(newRow, ys2.dayCol), day);
    await this.be.setValue(sheetName, addr(newRow, ys2.nameCol), name);
    for (const c of ys2.monthCols) await this.be.setFill(sheetName, addr(newRow, c), BLACK);
    return (await this.loadYear(sheetName)).ys!;
  }

  /**
   * Lança parcelas: `n` meses a partir de (ano, mês), em todas as abas de ano necessárias.
   * Se a conta já existir na aba (mesmo nome), usa a linha dela; senão cria uma linha nova.
   */
  async addInstallments(opts: { name: string; day: number; value: number; year: number; month: number; n: number; sheets: string[] },
                        progress: (t: string) => void): Promise<{ written: number; missing: string[] }> {
    const byYear = new Map<number, number[]>();
    for (let i = 0; i < opts.n; i++) {
      const idx = opts.month + i;
      const y = opts.year + Math.floor(idx / 12);
      const m = idx % 12;
      if (!byYear.has(y)) byYear.set(y, []);
      byYear.get(y)!.push(m);
    }
    let written = 0;
    const missing: string[] = [];
    for (const [y, months] of byYear) {
      const sheet = opts.sheets.find((s) => s.trim() === String(y));
      if (!sheet) { missing.push(String(y)); continue; }
      progress(`Gravando ${y}…`);
      let { ys } = await this.loadYear(sheet);
      if (!ys) { missing.push(String(y)); continue; }
      let acc = ys.accounts.find((a) => a.name.toLowerCase() === opts.name.trim().toLowerCase());
      if (!acc) {
        ys = await this.addAccountRow(sheet, opts.name.trim(), opts.day);
        acc = ys.accounts.find((a) => a.name.toLowerCase() === opts.name.trim().toLowerCase())!;
      }
      for (const m of months) {
        await this.setAmount(ys, acc.row, m, opts.value, acc.amounts[m], acc.formulaMonths[m]);
        written++;
      }
    }
    return { written, missing };
  }

  /** Limpa uma conta a partir de (ano, mês) até o fim da planilha. Não apaga a linha. */
  async endAccount(name: string, year: number, month: number, sheets: string[], progress: (t: string) => void): Promise<number> {
    let cleared = 0;
    for (const s of sheets.filter((s) => /^\d{4}$/.test(s.trim()) && Number(s) >= year)) {
      progress(`Limpando ${s}…`);
      const { ys } = await this.loadYear(s);
      const acc = ys?.accounts.find((a) => a.name.toLowerCase() === name.toLowerCase());
      if (!ys || !acc) continue;
      for (let m = Number(s) === year ? month : 0; m < 12; m++) {
        if (acc.amounts[m] === null || acc.formulaMonths[m]) continue;
        await this.setAmount(ys, acc.row, m, null, acc.amounts[m], false);
        cleared++;
      }
    }
    return cleared;
  }
}

// ---------- "Conta paga" ----------
// Os pagamentos ficam numa aba própria do app ("Pagos": Ano | Mês | Conta | Valor | Pago em),
// e a célula da conta na aba do ano fica verde-clara para aparecer também no Excel.
export const PAID_SHEET = 'Pagos';
const PAID_GREEN = '#C6EFCE';

export interface PaidEntry { row: number; year: number; m: number; name: string }
export const paidKey = (year: number, m: number, name: string) => `${year}|${m}|${name.trim().toLowerCase()}`;

/** Lê a aba Pagos (colunas A..E). */
export function parsePaid(g: Grid | undefined): Map<string, PaidEntry> {
  const map = new Map<string, PaidEntry>();
  if (!g) return map;
  const at = (r: number, c: number) => g.values[r - g.r0]?.[c - g.c0] ?? '';
  for (let row = Math.max(2, g.r0); row < g.r0 + g.values.length; row++) {
    const year = Number(at(row, 1)), mes = Number(at(row, 2)), name = String(at(row, 3) ?? '').trim();
    if (!year || !mes || !name) continue;
    map.set(paidKey(year, mes - 1, name), { row, year, m: mes - 1, name });
  }
  return map;
}

function nextFreeRow(g: Grid | undefined): number {
  if (!g) return 2;
  let last = 1;
  g.values.forEach((r, i) => { if (r.some((v) => v !== '' && v !== null)) last = Math.max(last, g.r0 + i); });
  return last + 1;
}

export async function markPaid(ed: Editor, ys: YearSheet, acc: Row, m: number, paidGrid: Grid | undefined, sheetNames: string[]) {
  await ed.ensureBackup();
  if (!sheetNames.includes(PAID_SHEET)) {
    await ed.be.addSheet(PAID_SHEET);
    await ed.be.setValues(PAID_SHEET, 'A1:E1', [['Ano', 'Mês', 'Conta', 'Valor', 'Pago em']]);
  }
  const row = nextFreeRow(paidGrid);
  await ed.be.setValues(PAID_SHEET, `A${row}:E${row}`, [[ys.year, m + 1, acc.name, acc.amounts[m] ?? 0, new Date().toLocaleDateString('pt-BR')]]);
  await ed.be.setFill(ys.name, addr(acc.row, ys.monthCols[m]), PAID_GREEN);
}

export async function unmarkPaid(ed: Editor, ys: YearSheet, acc: Row, m: number, entry: PaidEntry) {
  await ed.ensureBackup();
  await ed.be.clearContents(PAID_SHEET, `A${entry.row}:E${entry.row}`);
  await ed.be.setFill(ys.name, addr(acc.row, ys.monthCols[m]), null);
}

// ---------- Salário / adiantamento ----------
/** Número "base" de uma célula do rodapé: em =3500-G24-G25 é 3500; em valor fixo, o próprio valor. */
export function footerBase(g: Grid, ys: YearSheet, f: FooterRow, m: number): number | null {
  if (!f.formulaMonths[m]) return f.amounts[m];
  const mm = /^=\s*(-?\d+(?:\.\d+)?)/.exec(String(formula(g, f.row, ys.monthCols[m])));
  return mm ? Number(mm[1]) : null;
}

export async function setFooterBase(ed: Editor, g: Grid, ys: YearSheet, f: FooterRow, m: number, value: number) {
  await ed.ensureBackup();
  const a = addr(f.row, ys.monthCols[m]);
  if (f.formulaMonths[m]) {
    const fo = String(formula(g, f.row, ys.monthCols[m]));
    const mm = /^=\s*(-?\d+(?:\.\d+)?)/.exec(fo);
    if (!mm) throw new Error('Essa fórmula não começa com um número — edite no Excel.');
    await ed.be.setFormula(ys.name, a, '=' + value + fo.slice(mm[0].length));
  } else {
    await ed.be.setValue(ys.name, a, value, ys.numberFormat || undefined);
  }
}

// ---------- Recebíveis ----------
// Aba "Recebíveis": Ano | Mês | Dia | Descrição | Valor | Situação | Data
// Situação vazia = a receber; "Recebido" = já recebido (linha ocultada); "Removido" = cancelado (linha ocultada,
// não entra mais na soma). Nada é apagado.
export const REC_SHEET = 'Recebíveis';
export const REC_HEADER = ['Ano', 'Mês', 'Dia', 'Descrição', 'Valor', 'Situação', 'Data'];
export interface Rec { row: number; year: number; m: number; day: number | null; desc: string; value: number; status: string }

export function parseRecs(g: Grid | undefined): Rec[] {
  const out: Rec[] = [];
  if (!g) return out;
  const at = (r: number, c: number) => g.values[r - g.r0]?.[c - g.c0] ?? '';
  for (let row = Math.max(2, g.r0); row < g.r0 + g.values.length; row++) {
    const year = Number(at(row, 1)), mes = Number(at(row, 2));
    if (!year || !mes) continue;
    out.push({ row, year, m: mes - 1, day: Number(at(row, 3)) || null, desc: String(at(row, 4) ?? '').trim(),
      value: Number(at(row, 5)) || 0, status: String(at(row, 6) ?? '').trim() });
  }
  return out;
}

export async function ensureRecSheet(ed: Editor, sheetNames: string[]) {
  if (sheetNames.includes(REC_SHEET)) return;
  await ed.be.addSheet(REC_SHEET);
  await ed.be.setValues(REC_SHEET, 'A1:G1', [REC_HEADER]);
}

export async function addRecs(ed: Editor, g: Grid | undefined, sheetNames: string[], items: { year: number; m: number; day: number; desc: string; value: number }[]) {
  await ed.ensureBackup();
  await ensureRecSheet(ed, sheetNames);
  const row = nextFreeRow(g);
  const last = row + items.length - 1;
  await ed.be.setValues(REC_SHEET, `A${row}:G${last}`, items.map((i) => [i.year, i.m + 1, i.day, i.desc, i.value, '', '']));
  await ed.be.setNumberFormat(REC_SHEET, `E${row}:E${last}`, MONEY_FMT);
}
/** mesmo formato contábil usado nas abas de ano da CONTAS.xlsx */
export const MONEY_FMT = '_($* #,##0.00_);_($* (#,##0.00);_($* "-"??_);_(@_)';

export async function setRecStatus(ed: Editor, r: Rec, status: '' | 'Recebido' | 'Removido') {
  await ed.ensureBackup();
  await ed.be.setValues(REC_SHEET, `F${r.row}:G${r.row}`, [[status, status ? new Date().toLocaleDateString('pt-BR') : '']]);
  await ed.be.setRowHidden(REC_SHEET, r.row, status !== '');
}

export async function editRec(ed: Editor, r: Rec, v: { desc: string; value: number; day: number }) {
  await ed.ensureBackup();
  await ed.be.setValues(REC_SHEET, `C${r.row}:E${r.row}`, [[v.day, v.desc, v.value]]);
}

// ---------- Consignado novo (botão discreto no menu) ----------
const ROMANS = ['I', 'II', 'III', 'IV', 'V', 'VI', 'VII', 'VIII', 'IX', 'X', 'XI', 'XII'];
export function nextRoman(all: YearSheet[]): string {
  let max = 0;
  for (const y of all) for (const c of y.consig) max = Math.max(max, ROMANS.indexOf(c.name.toUpperCase()) + 1);
  return ROMANS[Math.min(max, ROMANS.length - 1)];
}

/**
 * Lança um consignado novo: cria a linha (numeral romano) nas abas necessárias e desconta
 * o valor do salário (acrescenta "-D12" na fórmula do salário de cada mês com parcela).
 */
export async function addConsignado(ed: Editor, sheets: string[], roman: string, value: number, year: number, month: number, n: number,
                                    progress: (t: string) => void): Promise<{ written: number; missing: string[] }> {
  await ed.ensureBackup();
  const byYear = new Map<number, number[]>();
  for (let i = 0; i < n; i++) {
    const idx = month + i, y = year + Math.floor(idx / 12);
    if (!byYear.has(y)) byYear.set(y, []);
    byYear.get(y)!.push(idx % 12);
  }
  let written = 0;
  const missing: string[] = [];
  for (const [y, months] of byYear) {
    const sheet = sheets.find((s) => s.trim() === String(y));
    if (!sheet) { missing.push(String(y)); continue; }
    progress(`Gravando ${y}…`);
    let { ys } = await ed.loadYear(sheet);
    if (!ys?.sal) { missing.push(String(y)); continue; }
    let row = ys.consig.find((c) => c.name.toUpperCase() === roman)?.row;
    if (!row) {
      row = ys.consig.length ? ys.consig[ys.consig.length - 1].row + 1 : ys.sal.row;
      await ed.be.insertRow(sheet, row);
      await ed.be.setValue(sheet, addr(row, ys.nameCol), roman);
      const first = colLetter(ys.monthCols[0]), lastL = colLetter(ys.monthCols[11]);
      await ed.be.setFill(sheet, `${first}${row}:${lastL}${row}`, BLACK);
      const pc = ys.monthCols[11] + 1;
      await ed.be.setFormula(sheet, addr(row, pc), `=SUM(${first}${row}:${lastL}${row})`);
      ys = (await ed.loadYear(sheet)).ys!;
    }
    const after = await ed.loadYear(sheet);
    ys = after.ys!;
    for (const m of months) {
      const c = ys.monthCols[m], L = colLetter(c), a = addr(row, c);
      await ed.be.setValue(sheet, a, value, ys.numberFormat || undefined);
      await ed.be.setFill(sheet, a, null);
      const sa = addr(ys.sal!.row, c);
      const fo = String(formula(after.grid, ys.sal!.row, c));
      const ref = `${L}${row}`;
      if (isFormula(after.grid, ys.sal!.row, c)) {
        if (!new RegExp(`\\$?${L}\\$?${row}(?!\\d)`).test(fo)) await ed.be.setFormula(sheet, sa, `${fo}-${ref}`);
      } else {
        await ed.be.setFormula(sheet, sa, `=${ys.sal!.amounts[m] ?? 0}-${ref}`);
      }
      written++;
    }
  }
  return { written, missing };
}
