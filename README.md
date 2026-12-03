# Controle de Solicitações de Saldo

Sistema para registrar e acompanhar as solicitações de saldo devedor do call center.

- Cada operador entra com **usuário e senha** e vê **só as próprias solicitações**.
- O supervisor vê **todas**, filtra por operador e por data, e atualiza status e saldo.
- O operador vê a atualização na hora, sem recarregar a página.
- Toda criação, mudança e exclusão fica registrada no **histórico**.
- Importa e exporta planilhas do Excel.

Os dados (inclusive CPFs) ficam no banco Supabase, protegidos por regras de acesso.
Este repositório tem só o código da página. **Nenhum dado de cliente fica aqui.**

## Arquivos

| Arquivo | O que é |
|---|---|
| `index.html` | A página do sistema |
| `config.js` | Endereço e chave pública do Supabase |
| `saldos-lib.js` | Leitura do retorno do banco e montagem do Excel |
| `schema.sql` | Estrutura do banco e regras de acesso (rodar uma vez no Supabase) |

## Instalação (uma vez só)

1. **Supabase:** crie um projeto (região São Paulo). Em *SQL Editor > New query*, cole o conteúdo de `schema.sql` e clique em *Run*.
2. **Login:** em *Authentication > Sign In / Providers*, desligue **Allow new users to sign up** (só o supervisor cria usuários) e, em *Email*, desligue **Confirm email**.
3. **Chaves:** em *Project Settings > API*, copie a *Project URL* e a chave *anon public* para o `config.js`. Nunca use a chave *service_role*.
4. **GitHub Pages:** neste repositório, vá em *Settings > Pages*, escolha *Deploy from a branch*, branch `main`, pasta `/ (root)` e salve. Em um ou dois minutos o link aparece ali.

## Como criar um usuário (operador ou supervisor)

**Pelo site (mais fácil):** na seção *Operadores*, clique em **+ Novo operador**, preencha usuário e nome (a senha padrão Mm@2026 já vem preenchida) e em *Criar usuário*. O usuário e a senha ficam copiados para você colar no WhatsApp. Se o operador esquecer a senha, use **Nova senha** na linha dele. Supervisor de filial só cria e redefine operadores da própria filial.

**Pelo painel do Supabase (alternativa):**

1. No Supabase, abra *Authentication > Users > Add user > Create new user*.
2. Em **Email**, escreva o usuário seguido de `@saldos.app` (ex.: `joao@saldos.app`). O operador vai entrar só com `joao`.
3. Crie uma senha provisória, marque **Auto Confirm User** e clique em *Create user*.
4. Passe o usuário e a senha para o operador. Ele pode trocar a senha no botão *Trocar senha*.
5. No sistema, em **Operadores**, ajuste o nome que aparece nos relatórios.

**Tornar alguém supervisor** (no *SQL Editor*):

```sql
update public.perfis set papel = 'supervisor' where usuario = 'nome_do_usuario';
```

**Bloquear um operador que saiu:** no sistema, em *Operadores*, clique em *Bloquear*. As solicitações dele continuam guardadas.

## Retorno de saldo (planilha que volta do banco)

No topo da página há dois campos para anexar: **1 · Planilha de PEDIDO de saldo** e **2 · Planilha de RETORNO de saldo** (a que tem a coluna **VP Hoje**, ex.: `resultado_SLMK_...xlsx`).
No retorno, o sistema mostra uma prévia antes de gravar:

- Separa os saldos por produto: **M FÁCIL** (MFACIL), **BENEFÍCIO** (CREDCESTA) e **OUTROS CARTÕES** (ex.: CD_LOGO).
- **Saldo hoje** = coluna *VP Hoje* (data em que o retorno foi gerado). **Saldo no vencimento** = coluna *VP dd/mm/aaaa* (data à frente).
- Acha a solicitação pelo **CPF** e mostra a **matrícula**. Só entra quem foi pedido: CPF que não está nas solicitações é ignorado (a lista aparece na prévia).
- Só o supervisor aplica o retorno.

**Exportar Excel** gera 4 abas: **Resumo** (saldo por produto, por dia de retorno e por filial, hoje × vencimento), **Solicitações** (uma linha por cliente, com M Fácil, Benefício e Total separados), **Por matrícula** (uma linha por matrícula do cliente) e **Contratos (completo)** (uma linha por contrato, com número do contrato, matrícula, produto, convênio, atraso, parcela, saldos, taxa, status e datas).

## Filiais

- Cada usuário tem uma **filial** (tela *Operadores*, coluna Filial). Só o **supervisor geral** (supervisor sem filial) muda filial e papel.
- **Supervisor de filial** vê, atualiza e exclui só as solicitações da filial dele. **Supervisor geral** vê todas.
- **Operador** vê só as próprias solicitações; a filial dele é gravada sozinha em tudo que ele cria.
- Exclusão: marque as solicitações e use **Excluir selecionadas**, ou **Excluir todas do filtro** (pede para digitar EXCLUIR). Tudo fica no histórico.

> Atualização de 03/12/2026 (já aplicada): rode o `schema.sql` de novo no Supabase (*SQL Editor > New query > Run*). Ele só acrescenta as colunas novas, não apaga nada.

## Bom saber

- O plano gratuito do Supabase **pausa o projeto depois de 7 dias sem nenhum acesso**. Os dados não se perdem: basta entrar no painel do Supabase e clicar em *Restore*. Com uso diário isso não acontece.
- Para ter uma cópia de segurança, use **Exportar Excel** no sistema de tempos em tempos.
- O alerta vermelho aparece quando uma solicitação está há mais de 5 dias sem retorno.
