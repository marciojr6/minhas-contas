// Acesso à planilha no OneDrive pela API oficial da Microsoft (Microsoft Graph).
// O app só edita células específicas; nunca baixa e re-envia o arquivo inteiro,
// então formatação, cores, fórmulas e outras abas ficam preservadas.
import { PublicClientApplication, AccountInfo, InteractionRequiredAuthError } from '@azure/msal-browser';
import { Backend } from './backend';
import { Grid, parseAddress } from './grid';

const G = 'https://graph.microsoft.com/v1.0';
const SCOPES = ['Files.ReadWrite', 'User.Read'];

let pca: PublicClientApplication | null = null;
let account: AccountInfo | null = null;

export const redirectUri = () => location.origin + location.pathname.replace(/index\.html$/, '');

export async function initAuth(clientId: string): Promise<AccountInfo | null> {
  pca = new PublicClientApplication({
    auth: { clientId, authority: 'https://login.microsoftonline.com/consumers', redirectUri: redirectUri() },
    cache: { cacheLocation: 'localStorage' },
  });
  await pca.initialize();
  const res = await pca.handleRedirectPromise();
  account = res?.account ?? pca.getAllAccounts()[0] ?? null;
  return account;
}

/** Com `hint` (e-mail lembrado neste aparelho) a Microsoft entra direto, sem a tela de escolher conta. */
export async function login(hint?: string | null) {
  if (!pca) throw new Error('Login não configurado');
  await pca.loginRedirect(hint ? { scopes: SCOPES, loginHint: hint } : { scopes: SCOPES, prompt: 'select_account' });
}

export async function logout() {
  if (!pca) return;
  await pca.logoutRedirect({ account: account ?? undefined, postLogoutRedirectUri: redirectUri() });
}

async function token(): Promise<string> {
  if (!pca || !account) throw new Error('Não conectado');
  try {
    return (await pca.acquireTokenSilent({ scopes: SCOPES, account })).accessToken;
  } catch (e) {
    if (e instanceof InteractionRequiredAuthError) {
      await pca.acquireTokenRedirect({ scopes: SCOPES, account });
    }
    throw e;
  }
}

async function api(path: string, init: RequestInit = {}): Promise<any> {
  const t = await token();
  for (let attempt = 0; ; attempt++) {
    const r = await fetch(G + path, {
      ...init,
      headers: { Authorization: `Bearer ${t}`, 'Content-Type': 'application/json', ...(init.headers || {}) },
    });
    if ((r.status === 429 || r.status === 503 || r.status === 504) && attempt < 3) {
      await new Promise((ok) => setTimeout(ok, 1500 * (attempt + 1)));
      continue;
    }
    if (!r.ok) {
      let msg = `${r.status}`;
      try { msg += ' ' + ((await r.json()).error?.message ?? ''); } catch { /* */ }
      throw new Error(`Erro do OneDrive: ${msg}`);
    }
    if (r.status === 202 || r.status === 204) return null;
    const txt = await r.text();
    return txt ? JSON.parse(txt) : null;
  }
}

export interface FileRef { driveId: string; itemId: string; name: string; path?: string }

export async function searchFiles(q: string): Promise<FileRef[]> {
  const res = await api(`/me/drive/root/search(q='${encodeURIComponent(q.replace(/'/g, "''"))}')?$select=id,name,parentReference,file&$top=50`);
  return (res?.value ?? [])
    .filter((it: any) => it.file && /\.xlsx$/i.test(it.name))
    .map((it: any) => ({ driveId: it.parentReference.driveId, itemId: it.id, name: it.name, path: it.parentReference?.path?.replace(/^\/drive\/root:?/, '') || '/' }));
}

export function graphBackend(f: FileRef): Backend {
  const base = `/drives/${f.driveId}/items/${f.itemId}`;
  const ws = (s: string) => `${base}/workbook/worksheets('${encodeURIComponent(s.replace(/'/g, "''"))}')`;
  const rg = (s: string, a: string) => `${ws(s)}/range(address='${a}')`;
  /**
   * Mantém só o 1º backup e os 3 mais recentes (contando o que acabou de ser criado).
   * Os demais vão para a lixeira do OneDrive (dá para restaurar). Só mexe em arquivos
   * da mesma pasta com o nome exato "<planilha> - BACKUP app AAAA-MM-DD HHhMM.xlsx".
   */
  async function pruneBackups(justCreated: string) {
    const me = await api(`${base}?$select=parentReference`);
    const parent = `/drives/${me.parentReference.driveId}/items/${me.parentReference.id}`;
    const prefix = f.name.replace(/\.xlsx$/i, '') + ' - BACKUP app ';
    const re = new RegExp('^' + prefix.replace(/[.*+?^${}()|[\]\\]/g, '\\$&') + '\\d{4}-\\d{2}-\\d{2} \\d{2}h\\d{2}\\.xlsx$');
    const items: { id: string; name: string }[] = [];
    let url: string | null = `${parent}/children?$select=id,name,file&$top=200`;
    while (url) {
      const r: any = await api(url);
      for (const it of r?.value ?? []) if (it.file && re.test(it.name)) items.push({ id: it.id, name: it.name });
      url = r?.['@odata.nextLink'] ? r['@odata.nextLink'].replace(G, '') : null;
    }
    const names = [...new Set([...items.map((i) => i.name), justCreated])].sort();
    const keep = new Set([names[0], ...names.slice(-3)]);
    for (const it of items) if (!keep.has(it.name)) await api(`/drives/${me.parentReference.driveId}/items/${it.id}`, { method: 'DELETE' });
  }

  return {
    kind: 'graph',
    fileName: f.name,
    async listSheets() {
      const r = await api(`${base}/workbook/worksheets?$select=name,position,visibility`);
      return (r.value as any[]).sort((a, b) => a.position - b.position).map((w) => w.name);
    },
    async loadSheet(name) {
      const r = await api(`${ws(name)}/usedRange?$select=address,values,formulas,numberFormat`);
      const { row, col } = parseAddress(r.address);
      return { name, r0: row, c0: col, values: r.values, formulas: r.formulas, formats: r.numberFormat } as Grid;
    },
    async setValue(sheet, a, value, numberFormat) {
      const body: any = { values: [[value]] };
      if (numberFormat) body.numberFormat = [[numberFormat]];
      await api(rg(sheet, a), { method: 'PATCH', body: JSON.stringify(body) });
    },
    async setValues(sheet, a, values) {
      await api(rg(sheet, a), { method: 'PATCH', body: JSON.stringify({ values }) });
    },
    async addSheet(name) {
      await api(`${base}/workbook/worksheets/add`, { method: 'POST', body: JSON.stringify({ name }) });
    },
    async setFormula(sheet, a, f) {
      await api(rg(sheet, a), { method: 'PATCH', body: JSON.stringify({ formulas: [[f]] }) });
    },
    async clearContents(sheet, a) {
      await api(`${rg(sheet, a)}/clear`, { method: 'POST', body: JSON.stringify({ applyTo: 'Contents' }) });
    },
    async setFill(sheet, a, color) {
      if (color) await api(`${rg(sheet, a)}/format/fill`, { method: 'PATCH', body: JSON.stringify({ color }) });
      else await api(`${rg(sheet, a)}/format/fill/clear`, { method: 'POST', body: '{}' });
    },
    // columnHidden/rowHidden são do intervalo: em "/format" o Graph responde 200 mas ignora
    async setColumnHidden(sheet, col, hidden) {
      await api(rg(sheet, `${col}:${col}`), { method: 'PATCH', body: JSON.stringify({ columnHidden: hidden }) });
    },
    async insertRow(sheet, row) {
      await api(`${rg(sheet, `${row}:${row}`)}/insert`, { method: 'POST', body: JSON.stringify({ shift: 'Down' }) });
    },
    async setFormulas(sheet, a, formulas) {
      await api(rg(sheet, a), { method: 'PATCH', body: JSON.stringify({ formulas }) });
    },
    async setNumberFormat(sheet, a, format) {
      const { row: r1, col: c1 } = parseAddress(a);
      const { row: r2, col: c2 } = parseAddress(a.split(':')[1] ?? a);
      const numberFormat = Array.from({ length: r2 - r1 + 1 }, () => Array(c2 - c1 + 1).fill(format));
      await api(rg(sheet, a), { method: 'PATCH', body: JSON.stringify({ numberFormat }) });
    },
    async setRowHidden(sheet, row, hidden) {
      await api(rg(sheet, `${row}:${row}`), { method: 'PATCH', body: JSON.stringify({ rowHidden: hidden }) });
    },
    async autofit(sheet, a) {
      await api(`${rg(sheet, a)}/format/autofitColumns`, { method: 'POST', body: '{}' });
    },
    async moveSheet(sheet, position) {
      await api(ws(sheet), { method: 'PATCH', body: JSON.stringify({ position }) });
    },
    async backup() {
      const d = new Date();
      const p = (n: number) => String(n).padStart(2, '0');
      const stamp = `${d.getFullYear()}-${p(d.getMonth() + 1)}-${p(d.getDate())} ${p(d.getHours())}h${p(d.getMinutes())}`;
      const name = f.name.replace(/\.xlsx$/i, '') + ` - BACKUP app ${stamp}.xlsx`;
      await api(`${base}/copy`, { method: 'POST', body: JSON.stringify({ name }) });
      try { await pruneBackups(name); } catch { /* limpeza nunca impede o uso do app */ }
      return name;
    },
  };
}

/** Esquece a conta conectada só neste aparelho (sem sair das outras sessões da Microsoft). */
export async function forgetAccount() {
  if (!pca) return;
  await pca.clearCache();
  account = null;
}
