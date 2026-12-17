# Conciliação de Produção Odontológica

Sistema web para conciliar a produção do sistema da clínica com as planilhas informadas por cada dentista e calcular as comissões. Tudo fica gravado com histórico.

- **Site:** GitHub Pages (arquivos estáticos deste repositório)
- **Banco, login e arquivos:** Supabase (Postgres + Auth + Storage)

---

## Publicação (cerca de 15 minutos, uma vez só)

### 1. Supabase: criar o projeto e o banco
1. Acesse [supabase.com](https://supabase.com), clique em **New project**, dê um nome (ex.: `conciliacao-odonto`) e escolha a região **South America (São Paulo)**.
2. No menu lateral, abra **SQL Editor** → **New query**. Cole o conteúdo de `supabase/schema.sql` e clique em **Run**. Deve aparecer *Success*.
3. Em **Authentication** → **Sign In / Providers**, desative **Allow new users to sign up**. Assim só entra quem você cadastrar.
4. Em **Authentication** → **Users** → **Add user** → **Create new user**, crie o seu usuário (e-mail + senha) marcando **Auto Confirm User**.
   - **O primeiro usuário criado vira administrador automaticamente.** Os próximos entram como operador.
5. Em **Project Settings** → **API** (ou **Data API**), copie a **Project URL** e a chave **anon public**.

### 2. Configurar o site
Abra `js/config.js` e cole os dois valores:

```js
window.APP_CONFIG = {
  supabaseUrl: 'https://xxxxxxxx.supabase.co',
  supabaseAnonKey: 'eyJhbGciOi...',
  clinica: 'Odonto Premier',
};
```

> A chave **anon public** pode ficar no site: os dados só abrem com login, e as regras do banco (RLS) protegem o resto. **Nunca** coloque a chave `service_role` aqui.

### 3. GitHub: publicar
1. Crie um repositório novo no GitHub (ex.: `conciliacao-odonto`).
2. Envie todos os arquivos desta pasta, mantendo a estrutura (`index.html`, `js/`, `supabase/`, `.nojekyll`). Pela web dá para fazer em **Add file** → **Upload files**, arrastando a pasta inteira.
3. Em **Settings** → **Pages**, configure **Source: Deploy from a branch**, **Branch: `main` / (root)** e clique em **Save**.
4. Em 1 ou 2 minutos o site fica disponível em `https://SEU-USUARIO.github.io/conciliacao-odonto/`.

> GitHub Pages em repositório **privado** exige plano pago (Pro/Team). Em repositório público o código fica visível, mas os dados não: eles ficam no Supabase, atrás do login.

### 4. (Recomendado) liberar o domínio no Supabase
Em **Authentication** → **URL Configuration**, coloque o endereço do GitHub Pages em **Site URL**.

---

## Usuários e permissões

| Papel | Pode |
|---|---|
| **admin** | tudo, inclusive **reabrir** uma competência fechada (com motivo obrigatório) |
| **operador** | cadastrar, subir planilhas, decidir divergências, salvar versões e fechar a competência |

### Solicitar acesso e Esqueci minha senha
Na tela de login há duas opções:
- **Solicitar acesso:** a pessoa informa nome, e-mail e função.
- **Esqueci minha senha:** a pessoa informa o e-mail.

Cada pedido fica gravado na tabela `solicitacoes`. O aviso por e-mail é enviado pelo próprio Supabase (Edge Function + Resend). Veja **Aviso por e-mail** abaixo. Limite: 3 pedidos por e-mail a cada 24h.

O admin vê os pedidos no botão **Solicitações** (no topo do sistema):
- **Acesso:** o painel mostra os dados e uma senha gerada. Crie o usuário no Supabase (**Authentication → Users → Add user**) e use **Copiar mensagem p/ enviar** para avisar a pessoa.
- **Senha:** o painel já traz o SQL de redefinição pronto. Rode no **SQL Editor** e envie a mensagem.
- Depois, marque o pedido como **atendido** ou **recusado**. Isso fica na auditoria.

### Aviso por e-mail (Resend + Supabase), configurar uma vez
1. Crie uma conta grátis em **resend.com** usando o e-mail que vai **receber** os avisos (ex.: maxximarj@gmail.com). No plano grátis, sem domínio próprio, o Resend só envia para o e-mail da própria conta.
2. No Resend: **API Keys → Create API Key** (permissão *Sending access*) e copie a chave `re_...`.
3. No Supabase: **Edge Functions → Deploy a new function → Via Editor**, nome `notificar-solicitacao`. Cole o conteúdo de `supabase/functions/notificar-solicitacao/index.ts` e clique em **Deploy**.
4. No Supabase: **Edge Functions → Secrets**, adicione:
   - `RESEND_API_KEY` = a chave `re_...`
   - `EMAIL_DESTINO` = maxximarj@gmail.com
   - `SITE_URL` = endereço do site no GitHub Pages (opcional)
5. No Supabase: **Database → Webhooks → Create a new hook** (se pedir, clique em *Enable webhooks* antes):
   - Name: `aviso_solicitacao`
   - Table: `solicitacoes` · Events: **Insert**
   - Type: **Supabase Edge Functions** → `notificar-solicitacao` · Method **POST**
   - Em HTTP Headers, aceite o *Authorization* que o Supabase sugere (service role)
   - **Create webhook**
6. Teste com um "Esqueci minha senha" na tela de login. Se o e-mail não chegar, veja os logs em **Edge Functions → notificar-solicitacao → Logs**.

Para tornar alguém admin, rode no SQL Editor:
```sql
update public.perfis set papel = 'admin' where email = 'pessoa@clinica.com';
```

---

## Como o histórico funciona

- **Uma conciliação por competência (mês).** Tudo é salvo automaticamente: planilhas originais (no Storage), decisões, regras e totais.
- **Salvar versão** grava uma foto do momento, com observação.
- **Fechar competência** trava tudo e grava as comissões em `comissoes_fechadas`, junto com o detalhamento das linhas.
- **Reabrir** (só admin) exige motivo. O fechamento anterior continua guardado, e o novo fechamento vira a versão vigente.
- **Nada é apagado.** Dentistas e especialidades são *inativados*. Planilhas substituídas ou removidas continuam no Storage. Versões, comissões fechadas e auditoria não aceitam alteração nem exclusão.
- **Auditoria:** toda alteração em cadastros, conciliações e arquivos fica registrada com usuário, data, valor anterior e valor novo.

### Tabelas principais (Supabase → Table Editor)
| Tabela | Conteúdo |
|---|---|
| `dentistas`, `especialidades` | cadastros |
| `conciliacoes` | uma linha por competência (status, decisões, totais) |
| `conciliacao_arquivos` | planilhas enviadas (ativas e substituídas) |
| `conciliacao_versoes` | versões imutáveis (salvamento, fechamento, reabertura) |
| `comissoes_fechadas` / `comissoes_vigentes` | comissões por dentista e mês (todas / só o último fechamento) |
| `auditoria` | log de todas as alterações |

---

## Regras da conciliação

1. Guia informada por um dentista → **ele é o executor**, mesmo que o sistema aponte outro.
2. Guia informada por mais de um dentista → **conflito**, o usuário escolhe.
3. Lançamento sem guia válida, só com o ID do atendimento → atribui se o valor bater (tolerância). Se não bater, vira **divergência**.
4. Sem planilha de dentista → usa o dentista do sistema, se estiver cadastrado.
5. Botão **⚡ Associar pelo Resp. no sistema** (detalhamento): resolve conflitos atribuindo a linha ao Resp. no sistema quando ele é um dentista cadastrado e está entre os que informaram a guia. Resp. genérico (Clínico Geral I/II, Sem Dentista…) ou sem cadastro fica pendente para avaliação. Consultas seguem a regra (CLINICA). Pode ser desfeito.
6. Divergências de valor e lançamentos não localizados são decididos pelo usuário e entram na comissão como ajustes.

Comissão: **percentual** sobre a base (situações marcadas), **diária fixa** × dias com atendimento, ou **valor fixo** mensal. O padrão vem da especialidade, e o cadastro do dentista pode sobrescrever.

---

## Conferência das guias (Resultado)
Uma linha por guia. Cada guia cai em um caso:
- **Match**: um dentista informou e o valor bate (inclui as guias definidas por regra, ex.: Consulta → CLINICA).
- **Dois dentistas informaram**: escolha o executor ou divida, linha a linha.
- **Divergência de valor**: escolha o valor a pagar (sistema ou informado), na linha ou em lote.
- **Não encontrado**: na planilha da clínica sem informe de dentista, ou informado pelo dentista e fora da planilha da clínica. O sistema procura essas guias nos **outros meses** já conciliados (tabela `guias_index`) e sugere a solução.

O quadro **"O que fazer"** muda conforme o filtro e explica cada ação em lote. Toda ação em lote pode ser desfeita (**↺ Desfazer última ação em lote**). A conciliação fica salva: depois de clicar em **Conciliar e calcular comissões**, ninguém precisa clicar de novo, a não ser que uma planilha mude.

O **filtro de dentista** e a **busca** no topo do Resultado valem para todas as tabelas: comissão, painel e guias pendentes.

## Conferência por dentista e envio para pagamento
- Em **Resultado → Comissão por dentista**, clique no nome do dentista para abrir a conferência: o que ele informou na planilha × o que foi apurado no sistema, por atendimento, com a situação de cada um (Conciliado, Diferença, Só no sistema, Outro executor, Pendente, Não localizado).
- **💸 Enviado para pagamento:** escolha a data e os dentistas. Todas as transações deles na competência ficam marcadas com a data de pagamento (coluna **Pgto**, detalhamento e Excel). O último envio pode ser desfeito. Se entrarem linhas novas depois do envio, a data aparece com * até um novo envio.

## Glosas
Aba **Glosas**: suba o arquivo de glosas (.xlsx, .xls ou .csv, uma aba por lote, com Número da Guia, Situação e Valor). O sistema identifica o executor (regra, conciliação do mês, meses anteriores ou dentista do arquivo). **Recusado** e **Não tem como recusar** são descontados da base de comissão do executor no mês (coluna **Glosas**); **Com pendência** fica aguardando recurso. Executor e ação podem ser trocados em cada linha. Exporta para Excel.

## Guias pendentes
Toda linha com status/situação **Pendente** fica **fora do movimento**: não entra em produção, detalhamento, divergências, base nem comissão. Ela aparece só na aba **Guias pendentes**, com motivo e executor. Lá o usuário escolhe o executor (mesmas regras do Resultado) e clica em **Aprovar pgto**. A guia aprovada entra na produção e na comissão. A aprovação fica registrada com data e usuário e pode ser desfeita.

**Em qual competência pagar:** ao clicar em **Aprovar pgto**, o sistema pergunta a competência do pagamento, o dentista e o valor (se o sistema mostra R$ 0,00, vem o valor que o dentista informou). Na mesma competência, a guia entra na comissão do mês. Em outra competência (ex.: pendência de Outubro paga em Novembro), a guia some das pendências em aberto da origem, aparece como "✓ Pago em Novembro/2026" e entra na comissão de Novembro, no card "Pendências de outros meses pagas nesta competência" e no extrato do dentista como "Pendência paga". Funciona mesmo com o mês de origem fechado; o destino precisa estar aberto. O ↺ desfaz.

## Apagar bases
Pelo próprio sistema (admin): **Histórico → Apagar bases**. Escolha a competência: aparecem os arquivos guardados dela (sistema, dentistas, glosas, inclusive os substituídos). Marque e apague só os arquivos que quiser, ou apague a competência inteira (pede para digitar APAGAR). As outras competências, os dentistas e os usuários não mudam. Requer rodar uma vez `supabase/atualizacao_2026_11_12b.sql` (já incluído no `schema.sql`).

## Atualização 2026.11.12
Rode uma vez `supabase/atualizacao_2026_11_12.sql` no SQL Editor (cria o índice de guias e libera arquivos de glosa). Depois abra cada mês já conciliado uma vez para ele entrar na busca do histórico.

## Atualização 2026.12.17
Rode uma vez `supabase/atualizacao_2026_12_17.sql` no SQL Editor (cria a tabela `pendencias_pagas`, usada para pagar pendências em outra competência).

## Atualizações futuras
Para publicar uma nova versão do site, basta substituir os arquivos no GitHub. O banco não muda. Se uma atualização trouxer mudanças no `schema.sql`, rode o arquivo de novo no SQL Editor: ele pode ser executado várias vezes sem perder dados.
