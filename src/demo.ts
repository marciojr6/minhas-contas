// Planilha de DEMONSTRAÇÃO em memória, com dados fictícios e o mesmo layout da CONTAS.xlsx.
// Serve para testar o app sem encostar na planilha real.
import { Backend } from './backend';
import { Grid, Cell, colLetter, colNumber, parseAddress } from './grid';

const FMT = '_-"R$"* #,##0.00_-';

interface Sheet { values: Cell[][]; formulas: Cell[][]; formats: Cell[][] } // 1-based via offset 0 = linha 1

function blank(rows: number, cols: number): Sheet {
  const mk = () => Array.from({ length: rows }, () => Array<Cell>(cols).fill(''));
  return { values: mk(), formulas: mk(), formats: mk() };
}

function yearSheet(year: number): Sheet {
  const s = blank(34, 15);
  const set = (r: number, c: number, v: Cell, f: Cell = v) => { s.values[r - 1][c - 1] = v; s.formulas[r - 1][c - 1] = f; if (typeof v === 'number') s.formats[r - 1][c - 1] = FMT; };
  for (let m = 1; m <= 12; m++) set(2, 3 + m, String(m).padStart(2, '0'));
  const off = year - 2027;
  const contas: [number, string, number, number, number][] = [
    // dia, nome, valor, mês inicial (1-12, no 1º ano), nº de meses a partir de jan/2027
    [5, 'Cartão Azul', 312.4, 1, 10],
    [8, 'Celular', 59.9, 1, 48],
    [10, 'Internet', 99.9, 1, 48],
    [15, 'Consórcio', 420.0, 1, 48],
    [20, 'Seguro', 18.5, 1, 48],
    [25, 'Financ. Moto', 610.0, 1, 20],
  ];
  contas.forEach(([dia, nome, valor, , meses], i) => {
    const r = 3 + i;
    set(r, 2, dia); set(r, 3, nome);
    for (let m = 1; m <= 12; m++) {
      const idx = off * 12 + m;
      if (idx <= meses) set(r, 3 + m, valor);
    }
  });
  // linha 9 em branco; 10 = TOTAL; 12-13 consignados; 15 salário, 16 adiant., 17 extras, 18 recebe, 20 saldo
  for (let m = 1; m <= 12; m++) {
    const c = colLetter(3 + m);
    set(10, 3 + m, 0, `=SUM(${c}3:${c}8)`);
    set(12, 3 + m, 210.35); // consignado II
    if (off === 0 && m <= 6) set(13, 3 + m, 95.2); // consignado III termina em junho
    set(15, 3 + m, 0, `=2900-${c}12-${c}13`); // salário líquido
    set(16, 3 + m, 700); // adiantamento
    set(17, 3 + m, 0, `=SUMIFS('Recebíveis'!$E:$E,'Recebíveis'!$A:$A,${year},'Recebíveis'!$B:$B,${m},'Recebíveis'!$F:$F,"<>Removido")`);
    set(18, 3 + m, 0, `=SUM(${c}15:${c}17)`);
    set(20, 3 + m, 0, `=${c}18-${c}10`);
  }
  set(15, 3, 'Salário'); set(16, 3, 'Adiantamento'); set(17, 3, 'Extras'); set(18, 3, 'Recebe'); set(20, 3, 'Saldo');
  set(12, 3, 'II'); set(13, 3, 'III');
  return s;
}

function otherSheets(): Record<string, Sheet> {
  const vv = blank(8, 8);
  const t = (s: Sheet, r: number, c: number, v: Cell) => { s.values[r - 1][c - 1] = v; s.formulas[r - 1][c - 1] = v; };
  t(vv, 2, 2, 2024); t(vv, 2, 3, 5000);
  t(vv, 3, 2, 2025); t(vv, 3, 3, 7000);
  t(vv, 4, 2, 'Total'); t(vv, 4, 3, 12000);
  t(vv, 2, 5, 'Data'); t(vv, 2, 6, 'Valor'); t(vv, 2, 8, 'Saldo Restante'); t(vv, 3, 8, 12000);
  const tot = blank(3, 6);
  t(tot, 2, 2, 'Sai'); t(tot, 2, 4, 'Entra'); t(tot, 2, 6, 'Saldo');
  t(tot, 3, 2, 45000); t(tot, 3, 4, 70000); t(tot, 3, 6, 25000);
  const rec = blank(3, 7);
  ['Ano', 'Mês', 'Dia', 'Descrição', 'Valor', 'Recebido', 'Recebido em'].forEach((h, i) => t(rec, 1, i + 1, h));
  [2027, 1, 7, 'Freela site', 350, '', ''].forEach((v, i) => t(rec, 2, i + 1, v));
  [2027, 2, 12, 'Empréstimo João', 120, '', ''].forEach((v, i) => t(rec, 3, i + 1, v));
  return { VV: vv, Total: tot, 'Recebíveis': rec };
}

// avaliador mínimo de fórmulas (SUM e + -) só para a demonstração
let ALL: Record<string, Sheet> = {};
function evaluate(s: Sheet, f: string): number {
  f = f.replace(/SUMIFS\([^)]*?,(\d{4}),[^,]+,(\d+)[^)]*\)/g, (_, y, m) => {
    const r = ALL['Recebíveis'];
    let t = 0;
    r?.values.slice(1).forEach((row) => { if (Number(row[0]) === Number(y) && Number(row[1]) === Number(m) && row[5] !== 'Removido') t += Number(row[4]) || 0; });
    return String(t);
  });
  const get = (c: string, r: string) => Number(s.values[Number(r) - 1]?.[colNumber(c) - 1]) || 0;
  let e = f.slice(1).replace(/SUM\(([A-Z]+)(\d+):([A-Z]+)(\d+)\)/g, (_, c1, r1, c2, r2) => {
    let t = 0;
    for (let r = Number(r1); r <= Number(r2); r++) for (let c = colNumber(c1); c <= colNumber(c2); c++) t += Number(s.values[r - 1]?.[c - 1]) || 0;
    return String(t);
  });
  e = e.replace(/([A-Z]+)(\d+)/g, (_, c, r) => String(get(c, r)));
  if (!/^[\d.+\-*/() ]+$/.test(e)) return 0;
  return Math.round(Function(`return (${e})`)() * 100) / 100;
}

function recalc(s: Sheet) {
  for (let pass = 0; pass < 3; pass++)
    s.formulas.forEach((row, r) => row.forEach((f, c) => {
      if (typeof f === 'string' && f.startsWith('=')) s.values[r][c] = evaluate(s, f);
    }));
}

export function demoBackend(): Backend {
  const sheets: Record<string, Sheet> = { '2027': yearSheet(2027), '2028': yearSheet(2028), ...otherSheets() };
  ALL = sheets;
  const recalcAll = () => Object.values(sheets).forEach(recalc);
  recalcAll();
  const at = (sheet: string, a: string) => {
    const { row, col } = parseAddress(a);
    const s = sheets[sheet];
    while (s.values.length < row) { s.values.push([]); s.formulas.push([]); s.formats.push([]); }
    return { s, r: row - 1, c: col - 1 };
  };
  const delay = () => new Promise((ok) => setTimeout(ok, 120));
  return {
    kind: 'demo',
    fileName: 'DEMONSTRAÇÃO (dados fictícios)',
    async listSheets() { return Object.keys(sheets); },
    async loadSheet(name) {
      await delay();
      const s = sheets[name];
      const clone = (m: Cell[][]) => m.map((r) => [...r]);
      return { name, r0: 1, c0: 1, values: clone(s.values), formulas: clone(s.formulas), formats: clone(s.formats) } as Grid;
    },
    async setValue(sheet, a, v, f) {
      const { s, r, c } = at(sheet, a);
      s.values[r][c] = v; s.formulas[r][c] = v; if (f) s.formats[r][c] = f;
      recalcAll();
    },
    async setValues(sheet, a, values) {
      const [first] = a.split(':');
      const { row, col } = parseAddress(first);
      values.forEach((r, i) => r.forEach((v, j) => {
        const p = at(sheet, `${colLetter(col + j)}${row + i}`);
        p.s.values[p.r][p.c] = v; p.s.formulas[p.r][p.c] = v;
      }));
      recalcAll();
    },
    async setFormulas(sheet, a, fs) {
      const { row, col } = parseAddress(a.split(':')[0]);
      fs.forEach((r, i) => r.forEach((v, j) => {
        const p = at(sheet, `${colLetter(col + j)}${row + i}`);
        p.s.formulas[p.r][p.c] = v; p.s.values[p.r][p.c] = typeof v === 'string' && v.startsWith('=') ? 0 : v;
      }));
      recalcAll();
    },
    async setNumberFormat(sheet, a, format) {
      const [p1, p2] = a.split(':');
      const s0 = parseAddress(p1), s1 = parseAddress(p2 ?? p1);
      for (let r = s0.row; r <= s1.row; r++) for (let c = s0.col; c <= s1.col; c++) { const p = at(sheet, `${colLetter(c)}${r}`); p.s.formats[p.r][p.c] = format; }
    },
    async setRowHidden() { /* sem efeito na demonstração */ },
    async autofit() { /* sem efeito na demonstração */ },
    async moveSheet(sheet, position) {
      const keys = Object.keys(sheets).filter((k) => k !== sheet);
      keys.splice(position, 0, sheet);
      const copy = { ...sheets };
      for (const k of Object.keys(sheets)) delete sheets[k];
      for (const k of keys) sheets[k] = copy[k];
    },
    async addSheet(name) { sheets[name] = blank(1, 1); },
    async setFormula(sheet, a, f) { const { s, r, c } = at(sheet, a); s.formulas[r][c] = f; recalcAll(); },
    async clearContents(sheet, a) {
      const [p1, p2] = a.split(':');
      const s0 = parseAddress(p1), s1 = parseAddress(p2 ?? p1);
      for (let r = s0.row; r <= s1.row; r++) for (let c = s0.col; c <= s1.col; c++) {
        const p = at(sheet, `${colLetter(c)}${r}`); p.s.values[p.r][p.c] = ''; p.s.formulas[p.r][p.c] = '';
      }
      recalcAll();
    },
    async setFill() { /* a demonstração não guarda cores */ },
    async setColumnHidden() { /* a demonstração não guarda colunas ocultas */ },
    async insertRow(sheet, row) {
      const s = sheets[sheet];
      const w = Math.max(...s.values.map((r) => r.length));
      s.values.splice(row - 1, 0, Array(w).fill(''));
      s.formulas.splice(row - 1, 0, Array(w).fill(''));
      s.formats.splice(row - 1, 0, Array(w).fill(''));
      // como o Excel: referências a linhas >= row descem uma linha
      s.formulas = s.formulas.map((r) => r.map((f) => typeof f === 'string' && f.startsWith('=')
        ? f.replace(/(?<![A-Za-z'!$])([A-Z]+)(\d+)(?![\d,])/g, (_, c, n) => `${c}${Number(n) >= row ? Number(n) + 1 : n}`) : f));
      recalcAll();
    },
    async backup() { return '(demonstração — sem backup)'; },
  };
}
