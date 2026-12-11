# Controle de Prazos e RH

Automação da planilha **Controle de Prazos - Licitações e Contratos** (Google Sheets + Apps Script) e o **app web** usado pela equipe, pelo coordenador e pelo RH.

Cada commit na branch `main` que mexe na pasta `apps-script/` publica o código sozinho no Apps Script da planilha (GitHub Actions + [clasp](https://github.com/google/clasp)).

## O que tem aqui

| Arquivo | O que é |
|---|---|
| `apps-script/Automacao.js` | Alertas, e-mails, prazos de pessoal, formulários, relatórios, histórico e teste de saúde |
| `apps-script/WebApp.js` | Lado do servidor do app web: quem entra, o que cada perfil vê e pode alterar, painel e calendário |
| `apps-script/Recursos.js` | Pedidos ao RH, comentários (linha do tempo) e anexos |
| `apps-script/Gestao.js` | Contratos, certidões, acessos, gráficos e férias do RH, exportação em PDF |
| `apps-script/Index.html`, `Estilo.html`, `App.html` | Telas do app web |
| `apps-script/appsscript.json` | Configuração do projeto (fuso, quem acessa o app) |
| `.github/workflows/publicar.yml` | Publicação automática a cada commit |

> Os arquivos `.js` viram `.gs` no Apps Script. **Não edite o código direto no editor do Apps Script**: a próxima publicação apaga a mudança. Sempre altere aqui e faça commit.

## Perfis do app (hierarquia)

Quem usa o app está na aba **Equipe**: coluna **Perfil no app** e coluna **Acesso ao app** (Ativo/Inativo). Só entra quem está **Ativo**; o coordenador ativa pela aba Acessos do app e a pessoa recebe o link por e-mail.

| Perfil | Vê |
|---|---|
| Coordenador | Controle geral: painel com gráficos, todas as demandas, calendário, contratos e certidões, RH e acessos. O e-mail do coordenador em Configurações já vira Coordenador |
| RH | Meu painel, minhas demandas, calendário, RH (colaboradores, férias, prazos de pessoal) e pedidos |
| Colaborador | Meu painel (gráficos das próprias demandas), Minhas demandas, Calendário e Pedidos ao RH |
| Manutenção | Tudo, e pode "ver como" outro perfil para testar. O e-mail de manutenção em Configurações já vira Manutenção |

Quem não está na aba Equipe, ou está Inativo, vê "Acesso não liberado". Todas as regras são conferidas no servidor.

O que é alterado pelo app vai para a aba **Histórico de alterações** com o e-mail da pessoa e "(app)".

Cada demanda tem uma **linha do tempo** (aba **Comentários**): comentários, alterações e anexos. Quem comenta avisa o outro lado por e-mail. Os **anexos** ficam numa pasta privada do Drive da conta dona do app ("Anexos - Controle de Prazos"); o download só passa pelo app, que confere quem pode ver.

Os **e-mails de alerta** trazem o botão "Abrir a demanda no app". Para isso, cole o link do app (terminando em `/exec`) na aba **Configurações, linha 21**.

## Configuração (uma única vez)

Faça com a **conta Google dona da planilha** (no futuro, a conta da empresa). O app roda como essa conta.

### 1. Ligar a API do Apps Script
Entre em <https://script.google.com/home/usersettings> com essa conta e ligue **API do Google Apps Script**.

### 2. Gerar a credencial do clasp (num computador com Node.js)
```bash
npx @google/clasp@2.4.2 login
```
O navegador abre; entre com a conta dona da planilha e autorize. Isso cria o arquivo `.clasprc.json` na sua pasta de usuário (`C:\Users\SEU_USUARIO\.clasprc.json` no Windows, `~/.clasprc.json` no Mac/Linux). **Não envie esse arquivo para o GitHub.**

### 3. Pegar o ID do script
Na planilha: **Extensões > Apps Script > Configurações do projeto (engrenagem) > ID do script**.

### 4. Cadastrar os segredos no GitHub
No repositório: **Settings > Secrets and variables > Actions > New repository secret**

| Nome | Valor |
|---|---|
| `CLASPRC_JSON` | todo o conteúdo do arquivo `.clasprc.json` |
| `SCRIPT_ID` | o ID do passo 3 |

### 5. Primeira publicação
Em **Actions > Publicar no Apps Script > Run workflow**. O código da planilha é substituído pelo desta pasta.

Depois, abra o Apps Script e rode uma vez a função `ativarAutomacao` (ou use o menu da planilha **Alertas de prazo > Ativar automação**) para autorizar as permissões novas do app.

### 6. Publicar o app web
No Apps Script: **Implantar > Nova implantação > tipo App da Web**.
- Executar como: **Eu**
- Quem pode acessar: o que estiver no `appsscript.json` (veja abaixo)

Copie o **ID da implantação** e cadastre o segredo `DEPLOYMENT_ID` no GitHub. A partir daí, cada commit atualiza o app e o link continua o mesmo. O link aparece na planilha em **Alertas de prazo > Abrir o app web**.

## Quem pode acessar o app

Em `apps-script/appsscript.json`, campo `webapp.access`:

- `MYSELF`: só a conta dona (fase de testes, enquanto a planilha está na conta pessoal). Use o seletor **Ver como** para testar os outros perfis.
- `DOMAIN`: todo mundo com e-mail da empresa no Google Workspace. **Use este quando a planilha passar para a conta da empresa.**

Depois de mudar, faça commit. Se o Google pedir, atualize também a implantação em **Implantar > Gerenciar implantações**.

## Fluxo do dia a dia

1. Altere os arquivos em `apps-script/`.
2. Commit e push na `main`.
3. Em 1 a 2 minutos o Actions publica. Acompanhe em **Actions**; se der erro, nada muda na planilha.

Mudanças na **estrutura da planilha** (colunas, abas, listas) não passam pelo GitHub: são feitas na própria planilha. Se o código depender de uma coluna nova, crie a coluna antes de publicar.

## Problemas comuns

| Mensagem | O que fazer |
|---|---|
| `Faltam os segredos` | Cadastre `CLASPRC_JSON` e `SCRIPT_ID` (passo 4) |
| `User has not enabled the Apps Script API` | Passo 1 com a conta do `clasp login` |
| `invalid_grant` | A credencial expirou ou a senha mudou: refaça o passo 2 e atualize `CLASPRC_JSON` |
| App diz "Acesso não liberado" | Inclua o e-mail na aba Equipe e escolha o perfil |
| App não identifica o e-mail | Com `DOMAIN`, a pessoa precisa entrar com a conta da empresa |

Se a empresa usa Google Workspace com bloqueio de apps de terceiros, o administrador precisa liberar o **clasp** e a **API do Apps Script**.
