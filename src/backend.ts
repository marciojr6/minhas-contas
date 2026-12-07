import { Grid } from './grid';

/** Operações mínimas que o app faz na planilha. Nenhuma delas apaga linhas ou abas. */
export interface Backend {
  kind: 'demo' | 'graph';
  fileName: string;
  listSheets(): Promise<string[]>;
  loadSheet(name: string): Promise<Grid>;
  setValue(sheet: string, address: string, value: number | string, numberFormat?: string): Promise<void>;
  /** Grava um bloco retangular de valores (ex.: A5:E5). */
  setValues(sheet: string, address: string, values: (string | number)[][]): Promise<void>;
  /** Cria uma aba nova no fim da planilha (não mexe nas outras). */
  addSheet(name: string): Promise<void>;
  setFormula(sheet: string, address: string, formula: string): Promise<void>;
  clearContents(sheet: string, address: string): Promise<void>;
  /** color null = sem preenchimento */
  setFill(sheet: string, address: string, color: string | null): Promise<void>;
  /** Oculta ou reexibe uma coluna inteira (ex.: "E"). Não apaga nada. */
  setColumnHidden(sheet: string, col: string, hidden: boolean): Promise<void>;
  /** Insere uma linha inteira (empurra as de baixo). */
  insertRow(sheet: string, row: number): Promise<void>;
  /** Grava um bloco com fórmulas e/ou valores (texto começando com "=" vira fórmula). */
  setFormulas(sheet: string, address: string, formulas: (string | number)[][]): Promise<void>;
  /** Aplica um formato de número a um intervalo inteiro (ex.: D3:P20). */
  setNumberFormat(sheet: string, address: string, format: string): Promise<void>;
  /** Oculta ou reexibe uma linha inteira. Não apaga nada. */
  setRowHidden(sheet: string, row: number, hidden: boolean): Promise<void>;
  /** Ajusta a largura das colunas ao conteúdo. */
  autofit(sheet: string, address: string): Promise<void>;
  /** Muda a posição da aba (0 = primeira). */
  moveSheet(sheet: string, position: number): Promise<void>;
  /** Cria uma cópia de segurança do arquivo inteiro. Retorna o nome da cópia. */
  backup(): Promise<string>;
}
