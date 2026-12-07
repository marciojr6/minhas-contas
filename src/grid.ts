// Representação de uma aba da planilha (o "usedRange" do Excel).
export type Cell = string | number | boolean | null;

export interface Grid {
  name: string;
  r0: number; // linha (1-based) de values[0]
  c0: number; // coluna (1-based) de values[0][0]
  values: Cell[][];
  formulas: Cell[][];
  formats: Cell[][];
}

export function colLetter(c: number): string {
  let s = '';
  while (c > 0) {
    const m = (c - 1) % 26;
    s = String.fromCharCode(65 + m) + s;
    c = Math.floor((c - 1) / 26);
  }
  return s;
}

export function colNumber(letters: string): number {
  let n = 0;
  for (const ch of letters) n = n * 26 + (ch.charCodeAt(0) - 64);
  return n;
}

/** "'2027'!B2:P34" -> { row: 2, col: 2 } (canto superior esquerdo) */
export function parseAddress(address: string): { row: number; col: number } {
  const ref = address.includes('!') ? address.slice(address.lastIndexOf('!') + 1) : address;
  const first = ref.split(':')[0].replace(/\$/g, '');
  const m = /^([A-Z]+)(\d+)$/.exec(first);
  if (!m) return { row: 1, col: 1 };
  return { row: Number(m[2]), col: colNumber(m[1]) };
}

export const addr = (row: number, col: number) => `${colLetter(col)}${row}`;

export function lastRow(g: Grid) { return g.r0 + g.values.length - 1; }
export function lastCol(g: Grid) { return g.c0 + Math.max(0, ...g.values.map((r) => r.length)) - 1; }

export function val(g: Grid, row: number, col: number): Cell {
  return g.values[row - g.r0]?.[col - g.c0] ?? '';
}
export function formula(g: Grid, row: number, col: number): Cell {
  return g.formulas[row - g.r0]?.[col - g.c0] ?? '';
}
export function fmt(g: Grid, row: number, col: number): Cell {
  return g.formats[row - g.r0]?.[col - g.c0] ?? '';
}
export function isFormula(g: Grid, row: number, col: number): boolean {
  const f = formula(g, row, col);
  return typeof f === 'string' && f.startsWith('=');
}
export function num(v: Cell): number | null {
  if (typeof v === 'number') return v;
  if (typeof v === 'string' && v.trim() !== '' && !isNaN(Number(v.replace(',', '.')))) return Number(v.replace(',', '.'));
  return null;
}
