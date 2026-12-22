// Passa a conexão dos bancos do PC para o celular por QR Code, sem servidor e sem copiar/colar.
// O QR leva os dados CIFRADOS (AES-GCM) no trecho "#bancos=" do link, que o navegador não envia
// a servidor nenhum. Para abrir é preciso o código de 8 letras mostrado à parte, na tela do PC.
import qrcode from 'qrcode-generator';
import { PluggyCfg } from './pluggy';

const PEND = 'contas.pend'; // sessionStorage: só até o código ser digitado
const ABC = 'ABCDEFGHJKLMNPQRSTUVWXYZ23456789'; // 32 símbolos, sem I/O/0/1
const ITER = 600000;
const VALID_MIN = 10;

const b64 = (u: Uint8Array) => btoa(String.fromCharCode(...u)).replace(/\+/g, '-').replace(/\//g, '_').replace(/=+$/, '');
const unb64 = (s: string) => Uint8Array.from(atob(s.replace(/-/g, '+').replace(/_/g, '/')), (c) => c.charCodeAt(0));
const clean = (code: string) => code.toUpperCase().replace(/[^A-Z0-9]/g, '');

async function keyOf(code: string, salt: Uint8Array<ArrayBuffer>) {
  const k = await crypto.subtle.importKey('raw', new TextEncoder().encode(clean(code)), 'PBKDF2', false, ['deriveKey']);
  return crypto.subtle.deriveKey({ name: 'PBKDF2', hash: 'SHA-256', salt, iterations: ITER }, k, { name: 'AES-GCM', length: 256 }, false, ['encrypt', 'decrypt']);
}

export async function pack(c: PluggyCfg, now = Date.now()): Promise<{ code: string; blob: string }> {
  const code = Array.from(crypto.getRandomValues(new Uint8Array(8)), (b) => ABC[b % 32]).join('');
  const salt = crypto.getRandomValues(new Uint8Array(16)), iv = crypto.getRandomValues(new Uint8Array(12));
  const body = JSON.stringify([Math.floor(now / 60000) + VALID_MIN, c.clientId.replace(/-/g, ''), c.secret, ...c.items.flatMap((i) => [i.id.replace(/-/g, ''), i.name])]);
  const ct = new Uint8Array(await crypto.subtle.encrypt({ name: 'AES-GCM', iv }, await keyOf(code, salt), new TextEncoder().encode(body)));
  return { code: `${code.slice(0, 4)}-${code.slice(4)}`, blob: b64(new Uint8Array([...salt, ...iv, ...ct])) };
}

export async function unpack(blob: string, code: string, now = Date.now()): Promise<PluggyCfg> {
  let a: any[];
  try {
    const u = unb64(blob);
    const pt = await crypto.subtle.decrypt({ name: 'AES-GCM', iv: u.slice(16, 28) }, await keyOf(code, u.slice(0, 16)), u.slice(28));
    a = JSON.parse(new TextDecoder().decode(pt));
  } catch { throw new Error('Código incorreto. Confira as 8 letras na tela do PC.'); }
  if (now / 60000 > a[0]) throw new Error('Este QR Code venceu. Gere outro no PC.');
  const uu = (s: string) => s.replace(/^(.{8})(.{4})(.{4})(.{4})(.{12})$/, '$1-$2-$3-$4-$5');
  const items = [];
  for (let i = 3; i + 1 < a.length; i += 2) items.push({ id: uu(a[i]), name: String(a[i + 1]) });
  return { clientId: uu(a[1]), secret: a[2], items };
}

export function qrImage(text: string): string {
  const q = qrcode(0, 'L');
  q.addData(text, 'Byte');
  q.make();
  return q.createDataURL(6, 24);
}

/** Guarda o que veio no link e limpa o endereço (antes do login da Microsoft, que também usa o "#"). */
export function catchLink() {
  const m = location.hash.match(/^#bancos=([\w-]+)$/);
  if (!m) return;
  sessionStorage.setItem(PEND, m[1]);
  history.replaceState(null, '', location.pathname + location.search);
}
export const pendingLink = () => sessionStorage.getItem(PEND);
export const clearLink = () => sessionStorage.removeItem(PEND);
