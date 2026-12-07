// Configuração do app.
// CLIENT_ID: identificador público do registro "Minhas Contas" na Microsoft (não é senha).
export const CLIENT_ID = '4d1f6469-fd2d-4e2e-8012-dfa987f366e7';

// Contas Microsoft autorizadas a usar o app, guardadas só como "impressão digital" (SHA-256 do ID interno
// da conta) — o ID real não aparece no código. Qualquer outra conta que tentar entrar é desconectada na hora.
export const ALLOWED_ACCOUNT_HASHES: string[] = ['0106a8e90061f2bafd1970cb59ebe3709210fdabd0af90f258f85ab0073458c9'];

export async function accountHash(id: string): Promise<string> {
  const buf = await crypto.subtle.digest('SHA-256', new TextEncoder().encode(id));
  return [...new Uint8Array(buf)].map((b) => b.toString(16).padStart(2, '0')).join('');
}
