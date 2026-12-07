// Operações de edição com as regras de segurança:
//  - backup do arquivo antes da 1ª alteração de cada sessão
//  - nunca sobrescreve célula com fórmula
//  - nunca apaga linhas/abas; "remover" = limpar valor do mês e pintar de preto (como na planilha)
import { Backend } from './backend';
import { Grid, addr, colLetter, formula, isFormula } from './grid';
import { YearSheet, parseYear, Account } from './model';

const BLACK = '#000000';

export interface Change { sheet: string; address: string; before: number | null; after: number | null; numberFormat: string }

export class Editor {
  private backedUp = false;
  lastBackup = '';
  constructor(public be: Backend, private onLog: (msg: string) => void) {}

  private async ensureBackup() {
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
        if (!changed && new RegExp(`\\$?${L}\\$?${lastAcc}(?!\\d)`).test(f)) { nf = `${f}+${L}${newRow}`; changed = true; }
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
