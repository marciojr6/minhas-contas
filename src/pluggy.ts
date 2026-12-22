// Leitura dos bancos pelo Pluggy (uso pessoal, via Meu Pluggy / Passport). SOMENTE LEITURA:
// este arquivo só chama POST /auth (para abrir a sessão), GET /accounts e GET /items/{id}.
// O Client ID/Secret são digitados pelo dono e ficam apenas no armazenamento local do aparelho:
// nunca vão para o código, para a planilha nem para o OneDrive. A chave temporária fica só na memória.
const API = 'https://api.pluggy.ai';
const KEY = 'contas.pluggy';

export interface BankItem { id: string; name: string }
export interface PluggyCfg { clientId: string; secret: string; items: BankItem[] }
export interface Card { name: string; limit: number | null; used: number | null; free: number | null }
export interface BankAcc { name: string; balance: number }
export interface Bank { name: string; accounts: BankAcc[]; cards: Card[]; updated: string | null; error: string | null }
type Fetch = (url: string, init?: RequestInit) => Promise<Response>;

const UUID = /[0-9a-f]{8}-[0-9a-f]{4}-[0-9a-f]{4}-[0-9a-f]{4}-[0-9a-f]{12}/i;
export const uuid = (s: string) => s.match(UUID)?.[0].toLowerCase() ?? null;

export function pluggyCfg(): PluggyCfg | null {
  try {
    const c = JSON.parse(localStorage.getItem(KEY) ?? 'null');
    return c?.clientId && c?.secret && Array.isArray(c.items) && c.items.length ? c : null;
  } catch { return null; }
}
export const savePluggy = (c: PluggyCfg) => localStorage.setItem(KEY, JSON.stringify(c));
export const forgetPluggy = () => localStorage.removeItem(KEY);

class HttpError extends Error { constructor(public status: number, msg: string) { super(msg); } }

function explain(status: number, code: string): string {
  if (code === 'CLIENT_SECRET_EXPIRED') return 'O Client Secret venceu. Gere outro no Pluggy e atualize aqui.';
  if (code === 'CLIENT_DISABLED') return 'Este acesso foi desativado no Pluggy.';
  if (status === 401) return 'O Pluggy recusou o Client ID ou o Client Secret.';
  if (status === 403) return 'O Pluggy não liberou esta conexão para o seu acesso.';
  if (status === 404) return 'Conexão não encontrada. Confira o itemId.';
  if (status === 429) return 'Muitas consultas seguidas. Tente de novo em alguns minutos.';
  return `O Pluggy respondeu com erro ${status}.`;
}

async function call(f: Fetch, path: string, init: RequestInit = {}): Promise<any> {
  let r: Response;
  try { r = await f(API + path, { ...init, cache: 'no-store', referrerPolicy: 'no-referrer', signal: AbortSignal.timeout(25000) }); }
  catch { throw new HttpError(0, 'Não consegui falar com o Pluggy. Confira a internet.'); }
  const j = await r.json().catch(() => null);
  if (!r.ok) throw new HttpError(r.status, explain(r.status, String(j?.codeDescription ?? '')));
  return j;
}

export async function pluggyAuth(c: Pick<PluggyCfg, 'clientId' | 'secret'>, f: Fetch = (u, i) => fetch(u, i)): Promise<string> {
  const j = await call(f, '/auth', { method: 'POST', headers: { 'Content-Type': 'application/json' }, body: JSON.stringify({ clientId: c.clientId, clientSecret: c.secret }) });
  if (!j?.apiKey) throw new Error('O Pluggy não devolveu a chave de acesso.');
  return j.apiKey;
}

const num = (v: unknown) => (typeof v === 'number' && isFinite(v) ? v : null);
const cents = (v: number) => Math.round(v * 100) / 100;

function toCard(a: any): Card {
  const c = a.creditData ?? {};
  const limit = num(c.creditLimit), free = num(c.availableCreditLimit);
  // usado = limite − disponível; sem esses dados, o saldo do cartão (que no Open Finance é o limite usado)
  const used = limit !== null && free !== null ? cents(limit - free) : num(a.balance);
  return { name: String(a.marketingName || a.name || 'Cartão'), limit, free, used };
}

/** Lê todos os bancos. O erro de um banco não impede os outros. */
export async function loadBanks(c: PluggyCfg, f: Fetch = (u, i) => fetch(u, i)): Promise<Bank[]> {
  const headers = { 'X-API-KEY': await pluggyAuth(c, f) };
  return Promise.all(c.items.map(async (it): Promise<Bank> => {
    const b: Bank = { name: it.name, accounts: [], cards: [], updated: null, error: null };
    const [acc, item] = await Promise.allSettled([
      call(f, `/accounts?itemId=${encodeURIComponent(it.id)}`, { headers }),
      call(f, `/items/${encodeURIComponent(it.id)}`, { headers }),
    ]);
    if (item.status === 'fulfilled') {
      b.updated = item.value?.lastUpdatedAt ?? null;
      if (item.value?.status === 'LOGIN_ERROR') b.error = 'A autorização deste banco venceu. Reconecte no Meu Pluggy.';
    }
    if (acc.status === 'rejected') { b.error = b.error ?? acc.reason?.message ?? 'Não consegui ler este banco.'; return b; }
    for (const a of acc.value?.results ?? []) {
      if (a.type === 'CREDIT') b.cards.push(toCard(a));
      else if (num(a.balance) !== null) b.accounts.push({ name: String(a.marketingName || a.name || 'Conta'), balance: a.balance });
    }
    if (!b.accounts.length && !b.cards.length && !b.error) b.error = 'O Pluggy não devolveu contas. A autorização pode ter vencido.';
    return b;
  }));
}

// ---------- demonstração: respostas fictícias no mesmo formato da API ----------
const demoId = (n: number) => `00000000-0000-4000-8000-00000000000${n}`;
export const DEMO_CFG: PluggyCfg = { clientId: demoId(0), secret: 'demo', items: [{ id: demoId(1), name: 'Banco Azul' }, { id: demoId(2), name: 'Banco Verde' }, { id: demoId(3), name: 'Banco Antigo' }] };
export const demoFetch: Fetch = async (url) => {
  const ok = (o: unknown, status = 200) => new Response(JSON.stringify(o), { status });
  const now = new Date().toISOString();
  if (url.endsWith('/auth')) return ok({ apiKey: 'demo' });
  if (url.includes('/items/')) return url.endsWith(demoId(3)) ? ok({ status: 'LOGIN_ERROR', lastUpdatedAt: null }) : ok({ status: 'UPDATED', lastUpdatedAt: now });
  if (url.endsWith(demoId(1))) return ok({ results: [
    { type: 'BANK', subtype: 'CHECKING_ACCOUNT', name: 'Conta Corrente', balance: 1234.56 },
    { type: 'BANK', subtype: 'SAVINGS_ACCOUNT', name: 'Poupança', balance: 300 },
    { type: 'CREDIT', subtype: 'CREDIT_CARD', name: 'Cartão Azul', balance: 640, creditData: { creditLimit: 2000, availableCreditLimit: 1360, balanceDueDate: '2027-01-12', holderType: 'MAIN' } },
    { type: 'CREDIT', subtype: 'CREDIT_CARD', name: 'Cartão adicional', balance: 50, creditData: { creditLimit: 2000, availableCreditLimit: 1360, holderType: 'ADDITIONAL' } }] });
  if (url.endsWith(demoId(2))) return ok({ results: [
    { type: 'BANK', subtype: 'CHECKING_ACCOUNT', name: 'Conta <b>Digital</b>', balance: -45.1 },
    { type: 'CREDIT', subtype: 'CREDIT_CARD', name: 'Cartão Verde', balance: 90, creditData: null }] });
  return ok({ results: [] });
};
