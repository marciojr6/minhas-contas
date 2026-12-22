# Minhas Contas

**Endereço do app:** https://marciojr6.github.io/minhas-contas/

App web instalável (PC e Android) que usa a sua planilha **CONTAS.xlsx do OneDrive como banco de dados**.
Tudo o que você muda no app vai direto para a planilha, e o que você muda no Excel aparece no app (botão ⟳).

## O que o app faz
- **Mês**: saldo do mês em destaque (verde/vermelho), quanto paga, quanto recebe, contas ordenadas por dia de vencimento
  (destaque "vence hoje" / "vence amanhã"), consignados e recebimentos.
- **Ano**: a aba do ano como na planilha, com as células escuras onde não há parcela. Toque numa célula para editar.
- **Outras abas** (VV, Total): **somente leitura** — o app não altera a VV de jeito nenhum.
- **＋ Incluir**: nome, valor, dia, primeira parcela e quantidade (ou "até o fim da planilha"). Se a conta já existe,
  grava na linha dela; se não, cria uma linha nova abaixo da última conta e estende a fórmula do TOTAL.
- **Editar / tirar parcela / encerrar conta**: tocando na conta.

## Regras de segurança (para não perder nada)
1. **Backup automático**: antes da primeira alteração de cada uso, o app cria uma cópia
   `CONTAS - BACKUP app AAAA-MM-DD HHhMM.xlsx` na mesma pasta do OneDrive.
2. **Nunca apaga linhas nem abas.** "Tirar parcela"/"Encerrar" só esvaziam a célula do mês e pintam de preto,
   como você faz à mão.
3. **Nunca sobrescreve fórmulas.** Células com fórmula aparecem com ƒ e ficam bloqueadas no app.
4. Edita **só as células alteradas** (pela API oficial da Microsoft); cores, bordas, fórmulas e as outras abas ficam intactas.
5. Botão **Desfazer** logo após cada alteração de valor.
6. O OneDrive também guarda o **histórico de versões** do arquivo (Arquivo › Informações › Histórico de versões).

## Configuração (uma vez só)

### 1) Registrar o app na Microsoft (gratuito)
Isso dá ao app permissão para abrir **seus** arquivos do OneDrive quando **você** fizer login.
1. Acesse <https://entra.microsoft.com> (ou portal.azure.com) com a mesma conta Microsoft do OneDrive.
   Se ela pedir para criar um diretório/assinatura gratuita, siga o assistente.
2. **Aplicativos › Registros de aplicativo › Novo registro**
   - Nome: `Minhas Contas`
   - Tipos de conta: **Somente contas Microsoft pessoais**
   - URI de redirecionamento: plataforma **Aplicativo de página única (SPA)** →
     `http://localhost:5173/` (e depois o endereço publicado, ex.: `https://SEU-USUARIO.github.io/minhas-contas/`)
3. Copie o **ID do aplicativo (cliente)** e cole na tela inicial do app.
   (Não é senha — não precisa de "segredo do cliente".)

### 2) Rodar no computador
```
cd financas
npm install
npm run dev
```
Abra <http://localhost:5173>.

### 3) Usar no celular Android
O celular precisa acessar o app por um endereço `https://`. A opção gratuita mais simples é o **GitHub Pages**:
`npm run build` gera a pasta `dist/`, que é publicada no GitHub Pages. Depois, no Chrome do Android:
menu ⋮ › **Instalar app** / **Adicionar à tela inicial**.
Lembre de adicionar esse endereço como URI de redirecionamento (passo 1).

## Modo demonstração
Na tela inicial, "Testar com dados fictícios" abre uma planilha **inventada, só na memória do navegador**
— serve para experimentar sem tocar na planilha real.

## Estrutura do código
- `src/model.ts` — entende o layout das abas de ano (cabeçalho 01–12, dia, nome, TOTAL, consignados, salário, adiantamento, saldo).
- `src/ops.ts` — operações de edição com as regras de segurança.
- `src/graph.ts` — login Microsoft e acesso ao OneDrive (Microsoft Graph).
- `src/demo.ts` — planilha fictícia para testes.
- `src/main.ts` / `src/style.css` — telas.

## Saldos dos bancos (opcional)

O ícone de banco no topo abre os saldos lidos pelo Pluggy (Meu Pluggy / Passport), só para conferência: não entram no saldo do mês nem na planilha. O Client ID, o Client Secret e os itemIds são digitados no app e ficam apenas no armazenamento local do aparelho. O app só consulta contas; não faz pagamentos. Dá para ocultar a janela e mostrar de novo pelo menu ⋮.

Para usar em outro aparelho: janela Bancos › Passar para o celular. O QR Code leva os dados cifrados (AES-GCM) e só abre com o código mostrado na tela do PC; vale por 10 minutos.
