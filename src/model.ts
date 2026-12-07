// Interpreta as abas de ano (2027, 2028, ...) no layout da planilha CONTAS:
//   linha de cabeçalho com 01..12, coluna do dia de vencimento, coluna do nome,
//   contas, linha de TOTAL, consignados (I, II, III...), salário, adiantamento, soma e saldo.
import { Grid, Cell, val, isFormula, num, fmt, lastRow, lastCol } from './grid';

export interface Row {
  row: number;
  name: string;
  amounts: (number | null)[]; // 12 meses
  formulaMonths: boolean[];
}
export interface Account extends Row { day: number | null; dayIsFormula: boolean; }
export interface FooterRow extends Row { label: string; }

export interface YearSheet {
  name: string;
  year: number;
  headerRow: number;
  monthCols: number[]; // 12 colunas (1-based)
  nameCol: number;
  dayCol: number;
  accounts: Account[];
  totalRow: number | null;
  totals: (number | null)[];
  consig: Row[];
  footer: FooterRow[];
  /** linhas do rodapé por papel (achadas pelo nome na coluna C ou pela posição) */
  sal: FooterRow | null;
  adi: FooterRow | null;
  ext: FooterRow | null;
  rec: FooterRow | null;
  saldo: FooterRow | null;
  numberFormat: string;
}

const ROMAN = /^(I|II|III|IV|V|VI|VII|VIII|IX|X|XI|XII)$/i;

export const isYearSheet = (name: string) => /^\d{4}$/.test(name.trim());

function monthOf(v: Cell): number | null {
  const n = num(v);
  return n !== null && Number.isInteger(n) && n >= 1 && n <= 12 ? n : null;
}

export function parseYear(g: Grid): YearSheet | null {
  const last = lastRow(g), lastC = lastCol(g);
  // 1) acha a linha de cabeçalho: 01, 02, ..., 12 em sequência
  let headerRow = -1;
  let monthCols: number[] = [];
  for (let r = g.r0; r <= last && headerRow < 0; r++) {
    for (let c = g.c0; c <= lastC; c++) {
      if (monthOf(val(g, r, c)) === 1) {
        const cols = [c];
        for (let k = 2; k <= 12; k++) if (monthOf(val(g, r, c + k - 1)) === k) cols.push(c + k - 1);
        if (cols.length === 12) { headerRow = r; monthCols = cols; break; }
      }
    }
  }
  if (headerRow < 0) return null;
  const nameCol = monthCols[0] - 1;
  const dayCol = monthCols[0] - 2;

  const rowData = (r: number): Row => ({
    row: r,
    name: String(val(g, r, nameCol) ?? '').trim(),
    amounts: monthCols.map((c) => num(val(g, r, c))),
    formulaMonths: monthCols.map((c) => isFormula(g, r, c)),
  });
  const hasNumbers = (r: number) => monthCols.some((c) => num(val(g, r, c)) !== null);

  const ys: YearSheet = {
    name: g.name, year: Number(g.name.trim()), headerRow, monthCols, nameCol, dayCol,
    accounts: [], totalRow: null, totals: Array(12).fill(null), consig: [], footer: [],
    sal: null, adi: null, ext: null, rec: null, saldo: null,
    numberFormat: '',
  };

  let phase: 'accounts' | 'after' = 'accounts';
  const footerRows: Row[] = [];
  for (let r = headerRow + 1; r <= last; r++) {
    const name = String(val(g, r, nameCol) ?? '').trim();
    if (phase === 'accounts') {
      if (name && !ROMAN.test(name)) {
        const d = num(val(g, r, dayCol));
        ys.accounts.push({ ...rowData(r), day: d, dayIsFormula: isFormula(g, r, dayCol) });
      } else if (!name && hasNumbers(r)) {
        ys.totalRow = r;
        ys.totals = rowData(r).amounts;
        phase = 'after';
      } else if (name && ROMAN.test(name)) {
        phase = 'after';
        ys.consig.push(rowData(r));
      }
    } else {
      if (name && ROMAN.test(name)) ys.consig.push(rowData(r));
      else if (hasNumbers(r)) footerRows.push(rowData(r));
    }
  }

  // Linhas com nome usam o nome; as sem nome seguem a ordem Salário, Adiantamento, Recebe, Saldo.
  const n = footerRows.length;
  const unnamed = footerRows.filter((fr) => !fr.name);
  const labels4 = ['Salário', 'Adiantamento', 'Recebe', 'Saldo'];
  ys.footer = footerRows.map((fr, i) => ({
    ...fr,
    label: fr.name || (unnamed.length === 4 ? labels4[unnamed.indexOf(fr)] : i === n - 1 ? 'Saldo' : `Linha ${fr.row}`),
  }));
  // Linha sem nome logo antes do Saldo (e sem outra "Recebe") é a soma do que entra no mês.
  if (!ys.footer.some((f) => /^recebe/i.test(f.label)) && n >= 2 && ys.footer[n - 2].label.startsWith('Linha ') && /^saldo/i.test(ys.footer[n - 1].label))
    ys.footer[n - 2].label = 'Recebe';
  const role = (re: RegExp) => ys.footer.find((f) => re.test(f.label)) ?? null;
  ys.sal = role(/^sal[aá]rio/i);
  ys.adi = role(/^adiant/i);
  ys.ext = role(/^extra/i);
  ys.rec = role(/^recebe/i);
  ys.saldo = role(/^saldo/i) ?? ys.footer[n - 1] ?? null;

  // formato de moeda usado pelas contas (para gravar novos valores com a mesma cara)
  outer: for (const a of ys.accounts)
    for (let m = 0; m < 12; m++)
      if (a.amounts[m] !== null) { ys.numberFormat = String(fmt(g, a.row, monthCols[m]) || ''); break outer; }

  return ys;
}

export interface MonthSummary {
  pagar: number;
  receber: number | null;
  saldo: number | null;
  consignados: number;
}

export function summary(ys: YearSheet, m: number): MonthSummary {
  const sumAcc = ys.accounts.reduce((s, a) => s + (a.amounts[m] ?? 0), 0);
  const pagar = ys.totals[m] ?? sumAcc;
  const f = ys.footer;
  const saldo = ys.saldo ? ys.saldo.amounts[m] : null;
  const receber = ys.rec ? ys.rec.amounts[m] : f.length >= 2 ? f[f.length - 2].amounts[m] : null;
  const consignados = ys.consig.reduce((s, c) => s + (c.amounts[m] ?? 0), 0);
  return { pagar, receber, saldo, consignados };
}

export const MESES = ['Janeiro', 'Fevereiro', 'Março', 'Abril', 'Maio', 'Junho', 'Julho', 'Agosto', 'Setembro', 'Outubro', 'Novembro', 'Dezembro'];
export const MES_CURTO = ['jan', 'fev', 'mar', 'abr', 'mai', 'jun', 'jul', 'ago', 'set', 'out', 'nov', 'dez'];

const brl = new Intl.NumberFormat('pt-BR', { style: 'currency', currency: 'BRL' });
export const money = (v: number | null | undefined) => (v === null || v === undefined ? '—' : brl.format(v));
