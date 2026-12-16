# Controle de Prazos e DP

Automação da planilha **Controle de Prazos - Licitações e Contratos** (Google Sheets + Apps Script) e o **app web** usado pela equipe, pelo coordenador e pelo DP.

Cada commit na branch `main` que mexe na pasta `apps-script/` publica o código sozinho no Apps Script da planilha (GitHub Actions + [clasp](https://github.com/google/clasp)).

## O que tem aqui

| Arquivo | O que é |
|---|---|
| `apps-script/Automacao.js` | Alertas, e-mails, prazos de pessoal, formulários, relatórios, histórico e teste de saúde |
| `apps-script/WebApp.js` | Lado do servidor do app web: quem entra, o que cada perfil vê e pode alterar, painel e calendário |
| `apps-script/Recursos.js` | Pedidos ao DP, comentários (linha do tempo) e anexos |
| `apps-script/Login.js` | Login próprio (e-mail e senha), primeiro acesso, esqueci a senha e sessões |
| `apps-script/Chamados.js` | Chamados (tickets) para TI e Coordenação e a Área de TI |
| `apps-script/Arquivo.js` | Capacidade do sistema e arquivamento anual |
| `apps-script/Solicitacoes.js` | Férias (aprovação da chefia) e afastamentos (confirmação do DP) |
| `apps-script/Gestao.js` | Contratos, certidões, acessos, gráficos e férias do DP, exportação em PDF |
| `apps-script/Index.html`, `Estilo.html`, `App.html` | Telas do app web |
| `apps-script/appsscript.json` | Configuração do projeto (fuso, quem acessa o app) |
| `.github/workflows/publicar.yml` | Publicação automática a cada commit |

> Os arquivos `.js` viram `.gs` no Apps Script. **Não edite o código direto no editor do Apps Script**: a próxima publicação apaga a mudança. Sempre altere aqui e faça commit.

## Perfis do app (hierarquia)

Quem usa o app está na aba **Equipe**: coluna **Perfil no app** e coluna **Acesso ao app** (Ativo/Inativo). Só entra quem está **Ativo**; o coordenador ativa pela aba Acessos do app e a pessoa recebe o link por e-mail.

Ao cadastrar alguém em Acessos, **perfil e setor são obrigatórios** (coluna F **Setor** da Equipe); a tabela de Acessos aparece agrupada por setor. Regra da empresa: licitações, contratos e DP usam o perfil **DP**; estagiários usam **Colaborador**; coordenadores são Rafael (pelo e-mail de Configurações B2) e Rennan.

No **Ver como** (só TI), a lista de pessoas mostra apenas quem tem o perfil escolhido. Enquanto o app está salvando algo, não dá para trocar de tela, sair ou fechar a página sem aviso.

| Perfil | Vê |
|---|---|
| Coordenador | Controle geral: painel com gráficos, todas as demandas, calendário, contratos e certidões, DP e acessos. O e-mail do coordenador em Configurações já vira Coordenador |
| TI | Menu técnico: Chamados, Área de TI (Usuários e senhas, Saúde e capacidade, Ferramentas) e Acessos. No servidor tem acesso total; para ver telas do negócio (painel do coordenador, contratos, DP) usa "Ver como" |
| DP | Meu painel, minhas demandas, calendário, DP (colaboradores, férias, prazos de pessoal) e pedidos |
| Colaborador | Meu painel (gráficos das próprias demandas), Minhas demandas, Calendário e Pedidos ao DP |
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

## Login e acesso ao app

O app tem **tela de login própria** (e-mail + senha). Por isso o `appsscript.json` usa `"access": "ANYONE_ANONYMOUS"`: qualquer pessoa abre a página, mas só vê a tela de login. Todos os dados passam pela checagem de sessão no servidor.

- **Primeiro acesso:** o coordenador ativa a pessoa na aba Acessos; ela recebe um e-mail com o link para criar a senha (vale 48 h). Também dá para pedir pelo link "Primeiro acesso ou esqueci a senha".
- **Senhas:** nunca ficam na planilha. Só um resumo (hash com sal) nas Propriedades do script.
- **Sessão:** 6 horas sem uso, ou 30 dias com "Manter conectado".
- **Proteções:** 5 senhas erradas bloqueiam o e-mail por 15 min; desativar ou remover a pessoa derruba as sessões dela.
- **Funções do menu e dos gatilhos** só rodam pela planilha ou por um gatilho real do projeto (o app não consegue chamá-las).

Se a empresa usar Google Workspace e o administrador bloquear apps abertos a "qualquer pessoa", troque para `"DOMAIN"`: o login próprio continua funcionando, e só entra quem tiver conta da empresa.

## Férias e afastamentos

Em **Meus pedidos ao DP** (menu do nome), o colaborador clica em **Solicitar férias** ou **Informar afastamento**. Fica registrado na aba **Solicitações**.
- **Férias:** a chefia imediata (Pessoas, coluna *Gestor imediato*) recebe e-mail e aceita ou recusa na aba **Aprovações** (com contador). O DP recebe e-mail desde o pedido. Aceitas: entram na aba Afastamentos (calendário), o colaborador recebe "agendado" e é criado um pedido ao DP (emitir aviso, recibo e pagamento até 2 dias antes) que aparece em *Meus pedidos ao DP* e em *Pedidos ao DP*. Recusadas: o motivo vai por e-mail.
- **Afastamentos:** o DP recebe e confirma ou recusa; a chefia é avisada. Confirmados entram na aba Afastamentos.

## Chamados

Qualquer usuário abre um chamado para **TI** ou **Coordenação** (aba Meus chamados). Ele vira uma linha na aba Prazos (Tipo *Chamado*, "Chamado #0001"), sem responsável. Quem atende a área vê no **Painel de chamados** (contador vermelho na aba, aviso a cada minuto) e clica em **Assumir**. Quem abriu recebe e-mail ao ser assumido, a cada comentário e quando é resolvido. Prazo: Alta 1, Média 3, Baixa 5 dias úteis. As áreas ficam em `AREAS_CHAMADO`, no `Chamados.js`.

## Capacidade e arquivamento anual

- **Capacidade:** a Área de TI mostra o uso da planilha (limite de 10 milhões de células do Google) e do armazenamento interno do script (500 KB, onde ficam senhas e sessões). A partir de 60%, o teste de saúde manda e-mail para a TI. Em 80%, planejar banco de dados (ex.: Cloud SQL).
- **Arquivamento:** a partir de 10/jan, a rotina diária move as demandas encerradas do ano anterior para a planilha "Arquivo <ano>" (pasta *Arquivo - Controle de Prazos*), com comentários e histórico, depois de uma cópia de segurança. Abertas ficam. Manual: menu **Alertas de prazo > Arquivar o ano anterior agora** ou botão na Área de TI.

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


## Departamentos, compromissos particulares e aniversariantes

- **Departamento no login:** a tela de entrada tem a lista de departamentos (coluna Setor da Equipe e de Pessoas). O app abre filtrado pelo escolhido: painel do coordenador, calendário, Gestão de pessoas e o bloco "Meu departamento" do Meu painel. Dá para trocar no alto da tela (🏢). "Todos os departamentos" mostra tudo. As permissões de cada perfil não mudam: o filtro só escolhe *de qual setor* mostrar o que a pessoa já podia ver. Demandas entram no setor do responsável.
- **Compromisso particular (⏰, no Calendário):** a pessoa informa o dia e o horário (ou o dia inteiro), sem motivo. Todos veem "ausente" no calendário; a pessoa recebe um convite de agenda (.ics) que marca o horário como ocupado na Google Agenda (se não aparecer sozinho, é só clicar em "Sim" no convite); a chefia imediata e o DP recebem aviso. Não precisa aprovação. Cancelar (pela própria pessoa ou pelo DP) libera o horário e manda o cancelamento do convite. Os registros ficam na aba **Compromissos**, criada sozinha.
- **Aniversariantes:** vêm da coluna *Data de nascimento* da aba Pessoas (opcional). A rotina diária manda um recado para toda a equipe no dia (29/02 vira 28/02 nos anos que não são bissextos). No app aparecem em Meu painel e no Calendário, só com dia e mês. Menu da planilha: *Enviar o recado de aniversário de hoje*.


## Departamentos oficiais

O login mostra, nesta ordem: **Departamento Pessoal (DP)**, **TI**, **Coordenadores** e **Colaboradores** (coluna Setor de Equipe e Pessoas; a coluna Setor da Equipe tem a lista). Licitações e Contratos fazem parte do DP (o cargo continua dizendo "Analista de licitações" etc.). O antigo perfil "RH" agora se chama **DP**; valores antigos "RH" na planilha são lidos como DP.

## Distribuição de demandas pela hierarquia

A cadeia de comando vem da coluna **Gestor imediato** da aba Pessoas:

- **Rennan** é o chefe geral (e-mail em Configurações B2) e passa demandas para qualquer pessoa.
- **Maria Silva** coordena o DP. Ela passa demandas para a equipe do DP: quem tem ela como gestora imediata, e os subordinados dessas pessoas.
- **Rafael** é o chefe da TI. A TI pode passar demandas para qualquer pessoa, porque cuida do suporte.
- **Quem não tem subordinados** registra demandas só para si. Para pedir algo a outra pessoa, fala com a sua chefia.

O que dá para fazer:

- **Distribuir:** em "+ Nova demanda", o campo Responsável lista só você e a sua equipe. Quem recebe vê a demanda em Minhas demandas e recebe um e-mail.
- **Repassar:** abra a demanda e troque o responsável (para alguém da sua equipe). O caminho fica registrado, por exemplo "Rennan → Maria Silva → Ana Souza".
- **Dividir em partes:** abra a demanda e clique em "✂ Dividir em partes para a equipe". Cada parte vira uma demanda ligada à principal. A demanda principal mostra o progresso ("1 de 2") e, quando todas as partes ficam prontas, avisa para concluir a principal.
- **Distribuídas por mim** (no menu Demandas): mostra tudo o que você passou adiante, com quem está agora, os prazos, os atrasos e as partes, mesmo depois de repassado.
- **Avisos:** quando algo é concluído, quem distribuiu recebe um e-mail. Numa parte, a pessoa responsável pela demanda principal recebe um e-mail só, com o progresso.

Os registros ficam na aba **Distribuição**, que é criada sozinha.
