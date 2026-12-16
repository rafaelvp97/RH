/**
 * CONTROLE DE PRAZOS - AUTOMAÇÃO COMPLETA (versão 16: login, TI, chamados, capacidade e arquivamento anual)
 *
 * O que este script faz sozinho:
 *  1. ENTRADA: a cada hora lê os e-mails marcados com o marcador "Prazos" no Gmail
 *     e cria a demanda na aba Prazos, com tipo, responsável, prioridade e prazo
 *     definidos pelas regras da aba Regras.
 *  2. DISTRIBUIÇÃO: avisa o responsável por e-mail assim que a demanda entra.
 *  3. COBRANÇA: alerta o responsável quando faltam X dias (aba Configurações).
 *  4. ESCALONAMENTO: se a tarefa continuar aberta perto do vencimento, ela vai para o
 *     e-mail diário do coordenador, que só recebe o que precisa da atenção dele.
 *  5. HISTÓRICO: registra a data de entrada e a data de conclusão de cada demanda,
 *     que alimentam os gráficos do Painel.
 *  7. GESTÃO DE PESSOAS: a partir das abas Pessoas, Afastamentos e Capacitação, cria
 *     sozinho os prazos de férias (CLT), contrato de experiência, fim de contrato, exames,
 *     retornos de afastamento e capacitações que vencem.
 *  8. PEDIDOS: um Google Forms para os colaboradores pedirem coisas ao RH; cada pedido
 *     vira demanda, o colaborador recebe confirmação e é avisado quando for concluído.
 * 14. HISTÓRICO DE ALTERAÇÕES: cada mudança feita à mão nas abas principais fica registrada.
 * 15. TESTE DE SAÚDE: confere todo dia se a automação está rodando e avisa quem faz a manutenção.
 * 12. TAREFAS RECORRENTES: o que se repete todo mês, trimestre ou ano entra sozinho na aba Prazos.
 * 13. RELATÓRIO MENSAL: todo dia 1º, resumo do mês anterior por e-mail, com os painéis em PDF.
 * 11. FORMULÁRIO DA EQUIPE: registro rápido, pelo celular, das demandas que chegam de
 *     boca, por WhatsApp ou telefone.
 *  9. CHECKLISTS: tarefas automáticas de admissão e de desligamento.
 * 10. CÓPIA DE SEGURANÇA: toda segunda-feira, uma cópia .xlsx numa pasta do Drive.
 *  6. FERIADOS: em dezembro, lembra o coordenador de incluir o calendário do ano
 *     seguinte, se a aba Feriados ainda não tiver essas datas.
 *
 * 16. APP WEB: telas para a equipe, o coordenador e o RH (arquivo WebApp).
 *
 * Este código é publicado pelo GitHub (repositório rafaelvp97/RH): cada commit na branch
 * main atualiza o Apps Script da planilha sozinho. Não edite direto no editor do Apps
 * Script, senão a próxima publicação apaga a mudança. Veja o README do repositório.
 */

const ABA_PRAZOS = 'Prazos';
const ABA_CONFIG = 'Configurações';
const ABA_REGRAS = 'Regras';
const ABA_FERIADOS = 'Feriados';
const MARCADOR_IMPORTADO = 'Prazos/Importado';

// Colunas da aba Prazos (A = 1). F, H e I são calculadas por fórmula: o script nunca escreve nelas.
const COL = {
  TIPO: 1, PROCESSO: 2, ORGAO: 3, TAREFA: 4, RESPONSAVEL: 5, EMAIL: 6,
  PRAZO: 7, DIAS: 8, SITUACAO: 9, STATUS: 10, PRIORIDADE: 11, OBS: 12,
  REGISTRO: 13, ORIGEM: 14, RECEBIDO: 15, CONCLUIDO: 16, REFERENCIA: 19
};
const TOTAL_COLUNAS = 19;
const TIPO_PESSOAL = 'Gestão de pessoas';

/* ================= MENU E ATIVAÇÃO ================= */

function onOpen() {
  SpreadsheetApp.getUi()
    .createMenu('Alertas de prazo')
    .addItem('Ativar automação', 'ativarAutomacao')
    .addSeparator()
    .addItem('Importar e-mails agora', 'importarEmails')
    .addItem('Verificar prazos agora', 'verificarPrazos')
    .addItem('Enviar resumo ao coordenador agora', 'enviarResumoCoordenador')
    .addItem('Gerar prazos de pessoal agora', 'gerarPrazosPessoal')
    .addSeparator()
    .addItem('Criar ou atualizar o formulário de pedidos', 'criarFormularioPedidos')
    .addItem('Criar ou atualizar o formulário rápido da equipe', 'criarFormularioEquipe')
    .addItem('Processar respostas dos formulários agora', 'processarFormularios')
    .addItem('Fazer cópia de segurança agora', 'fazerCopiaSeguranca')
    .addItem('Gerar tarefas recorrentes agora', 'gerarTarefasRecorrentes')
    .addItem('Enviar relatório do mês passado agora', 'enviarRelatorioMensalAgora')
    .addItem('Verificar a saúde do sistema agora', 'verificarSaudeAgora')
    .addItem('Arquivar o ano anterior agora', 'arquivarAnoAnterior')
    .addItem('Enviar o recado de aniversário de hoje', 'avisarAniversariantesAgora')
    .addItem('Abrir o app web', 'abrirAppWeb')
    .addSeparator()
    .addItem('Desativar automação', 'desativarAutomacao')
    .addToUi();
}

function ativarAutomacao_() {
  const cfg = lerConfig_();
  const ui = SpreadsheetApp.getUi();
  if (!emailValido_(cfg.coordenador)) {
    ui.alert('Preencha o e-mail do coordenador na aba Configurações antes de ativar.');
    return;
  }
  removerGatilhos_();
  ScriptApp.newTrigger('rotinaHoraria').timeBased().everyHours(1).create();
  ScriptApp.newTrigger('rotinaDiaria').timeBased().everyDays(1).atHour(cfg.hora).create();
  obterMarcador_(MARCADOR_IMPORTADO);
  ui.alert('Automação ativada.\n\n' +
    '- E-mails novos são importados a cada hora.\n' +
    '- Alertas e resumo do coordenador saem todos os dias por volta das ' + cfg.hora + 'h.\n' +
    '- Pedidos do formulário entram a cada hora.\n' +
    '- Cópia de segurança toda segunda-feira.');
}

function desativarAutomacao_() {
  removerGatilhos_(true);
  SpreadsheetApp.getUi().alert('Automação desativada. Nenhum e-mail será lido ou enviado.');
}

function removerGatilhos_(incluirFormulario) {
  const nomes = incluirFormulario ? ['rotinaHoraria', 'rotinaDiaria', 'processarPedidos', 'processarFormularios'] : ['rotinaHoraria', 'rotinaDiaria'];
  ScriptApp.getProjectTriggers().forEach(function (t) {
    if (nomes.indexOf(t.getHandlerFunction()) > -1) ScriptApp.deleteTrigger(t);
  });
}

function rotinaHoraria_() {
  const cfg = lerConfig_();
  if (cfg.importarEmails_) executar_('Importar e-mails', importarEmails_);
  executar_('Processar formulários', processarFormularios_);
  executar_('Avisar pedidos concluídos', avisarPedidosConcluidos_);
  PropertiesService.getScriptProperties().setProperty('ultimaHoraria', new Date().toISOString());
  executar_('Teste de saúde', function () { verificarSaude_(true); });
}

function rotinaDiaria_() {
  const cfg = lerConfig_();
  if (cfg.importarEmails_) executar_('Importar e-mails', importarEmails_);
  executar_('Gerar prazos de pessoal', gerarPrazosPessoal_);
  executar_('Gerar tarefas recorrentes', gerarTarefasRecorrentes_);
  executar_('Gerar prazos de contratos e certidões', gerarPrazosContratosCertidoes_);
  executar_('Verificar prazos e enviar alertas', verificarPrazos_);
  if (cfg.resumoDiario) executar_('Resumo do coordenador', enviarResumoCoordenador_);
  executar_('Lembrete de feriados', verificarCalendarioFeriados_);
  executar_('Recado de aniversariantes', avisarAniversariantes_);
  executar_('Atualizar listas dos formulários', atualizarOpcoesFormularios_);
  if (new Date().getDay() === 1) executar_('Cópia de segurança', fazerCopiaSeguranca_); // segunda-feira
  executar_('Arquivamento anual', arquivamentoAnual_); // só faz algo a partir de 10/jan, uma vez por ano
  if (cfg.relatorioMensal) executar_('Relatório mensal', enviarRelatorioMensal_);
  PropertiesService.getScriptProperties().setProperty('ultimaDiaria', new Date().toISOString());
}

/** Roda uma etapa sem deixar um erro derrubar as outras; o erro fica guardado para o teste de saúde. */
function executar_(etapa, fn) {
  try {
    return fn();
  } catch (e) {
    registrarErro_(etapa, e);
    return null;
  }
}

function registrarErro_(etapa, e) {
  const props = PropertiesService.getScriptProperties();
  let erros = [];
  try { erros = JSON.parse(props.getProperty('erros') || '[]'); } catch (x) { erros = []; }
  erros.unshift({ quando: new Date().toISOString(), etapa: etapa, msg: String(e && e.message ? e.message : e).slice(0, 300) });
  props.setProperty('erros', JSON.stringify(erros.slice(0, 20)));
}

/* ================= GESTÃO DE PESSOAS: PRAZOS GERADOS SOZINHOS ================= */

/**
 * Lê as abas Pessoas, Afastamentos e Capacitação e cria na aba Prazos os prazos de
 * pessoal que estão chegando (dentro da antecedência configurada). Cada prazo recebe
 * uma referência única na coluna "Referência (sistema)", para nunca ser criado duas vezes.
 * Linhas com "(exemplo)" no nome do colaborador são ignoradas.
 */
function gerarPrazosPessoal_() {
  const cfg = lerConfig_();
  const ss = planilha_();
  const abaPessoas = ss.getSheetByName('Pessoas');
  if (!abaPessoas || abaPessoas.getLastRow() < 2) return 0;

  const hoje = new Date();
  const anoAtual = Number(Utilities.formatDate(hoje, fuso_(), 'yyyy'));
  const eventos = [];
  const pessoas = {};
  const feriados = lerFeriados_();
  const checklist = lerChecklist_();

  abaPessoas.getRange(2, 1, abaPessoas.getLastRow() - 1, 18).getValues().forEach(function (p) {
    const mat = String(p[0]).trim();
    const nome = String(p[1]).trim();
    if (!mat || ehExemplo_(nome)) return;
    pessoas[mat] = { nome: nome, lotacao: p[3] || '-' };

    // Checklists de entrada e de saída (só para entradas e saídas recentes ou próximas)
    const baseCk = { mat: mat, nome: nome, lotacao: p[3] || '-', origem: 'Checklists' };
    [['Entrada', p[7]], ['Saída', p[12]]].forEach(function (par) {
      if (!(par[1] instanceof Date)) return;
      const d = diasAte_(par[1]);
      if (d < -30 || d > cfg.antecedenciaRH) return;
      checklist.filter(function (c) { return c.momento === par[0] && checklistVale_(c.valePara, String(p[4])); }).forEach(function (c) {
        const ev = evento_(baseCk, 'CK|' + par[0] + '|' + mat + '|' + c.tarefa, somarDiasUteis_(par[1], c.dias, feriados),
          c.tarefa + ' (' + par[0].toLowerCase() + ' de ' + nome + ' em ' + formatar_(par[1]) + ')', 'Alta', cfg.antecedenciaRH);
        ev.responsavel = c.responsavel;
        eventos.push(ev);
      });
    });

    if (p[12] instanceof Date || String(p[14]) === 'Desligado') return;

    const vinculo = String(p[4]);
    const gestor = String(p[5] || 'gestor imediato');
    const admissao = p[7] instanceof Date ? p[7] : null;
    const base = { mat: mat, nome: nome, lotacao: p[3] || '-', origem: 'Pessoas' };

    // Contrato de experiência (CLT): no máximo 90 dias, com uma prorrogação dentro desse limite
    if (vinculo === 'CLT' && admissao) {
      const total = Math.min(cfg.experienciaTotal, 90);
      const primeiro = Math.min(cfg.experienciaPrimeiro, total);
      if (primeiro < total) {
        eventos.push(evento_(base, 'EXP|' + mat + '|1', somarDias_(admissao, primeiro - 1),
          'Fim do 1º período de experiência de ' + nome + ': decidir com ' + gestor + ' se prorroga, efetiva ou desliga',
          'Alta', cfg.antecedenciaRH));
      }
      eventos.push(evento_(base, 'EXP|' + mat + '|2', somarDias_(admissao, total - 1),
        'Fim do contrato de experiência de ' + nome + ': decidir com ' + gestor + ' se efetiva ou desliga',
        'Alta', cfg.antecedenciaRH));
    }

    // Fim de contratos com prazo: estágio e aprendiz (até 2 anos), temporário, PJ
    if (['Estagiário', 'Aprendiz', 'Temporário', 'PJ / Prestador'].indexOf(vinculo) > -1) {
      let fim = p[9] instanceof Date ? p[9] : null;
      if (!fim && admissao && (vinculo === 'Estagiário' || vinculo === 'Aprendiz')) fim = somarDias_(somarMeses_(admissao, 24), -1);
      if (!fim && admissao && vinculo === 'Temporário') fim = somarDias_(admissao, 179);
      const nomeContrato = { 'Estagiário': 'estágio', 'Aprendiz': 'contrato de aprendizagem', 'Temporário': 'contrato temporário', 'PJ / Prestador': 'contrato de prestação de serviço' }[vinculo];
      if (fim) eventos.push(evento_(base, 'FC|' + mat + '|' + chaveData_(fim), fim,
        'Fim do ' + nomeContrato + ' de ' + nome + ': decidir renovação ou desligamento', 'Alta', cfg.antecedenciaRH));
    }

    // Férias (CLT): cada período aquisitivo de 12 meses precisa ser concedido nos 12 meses
    // seguintes (período concessivo); depois disso, a CLT manda pagar em dobro
    if (vinculo === 'CLT' && admissao && p[10] !== '' && !isNaN(Number(p[10]))) {
      const pendente = Number(p[10]) + 1;
      const inicioAquisitivo = somarMeses_(admissao, 12 * (pendente - 1));
      const fimAquisitivo = somarDias_(somarMeses_(admissao, 12 * pendente), -1);
      const limite = somarDias_(somarMeses_(admissao, 12 * (pendente + 1)), -1);
      const vencidas = diasAte_(limite) < 0;
      const ev = evento_(base, 'FE|' + mat + '|' + pendente, limite,
        'Férias de ' + nome + ' (período aquisitivo de ' + formatar_(inicioAquisitivo) + ' a ' + formatar_(fimAquisitivo) + '): ' +
        (vencidas ? 'VENCIDAS, conceder já (a CLT manda pagar em dobro)' : 'conceder até ' + formatar_(limite) + ' para não pagar em dobro'),
        'Alta', cfg.antecedenciaFerias);
      ev.semLimiteAntigo = true;
      eventos.push(ev);
    }

    // Exame periódico (ASO)
    if (p[11] instanceof Date) eventos.push(evento_(base, 'EX|' + mat + '|' + chaveData_(p[11]), p[11],
      'Exame periódico (ASO) de ' + nome + ': agendar e registrar a próxima data', 'Média', cfg.antecedenciaRH));
  });

  // Retorno de afastamentos
  const abaAf = ss.getSheetByName('Afastamentos');
  if (abaAf && abaAf.getLastRow() >= 2) {
    abaAf.getRange(2, 1, abaAf.getLastRow() - 1, 8).getValues().forEach(function (a) {
      const mat = String(a[0]).trim();
      if (!mat || !pessoas[mat] || !(a[4] instanceof Date) || a[5] instanceof Date) return;
      if (String(a[2]).trim() === 'Férias') return; // volta de férias não precisa de prazo
      const base = { mat: mat, nome: pessoas[mat].nome, lotacao: pessoas[mat].lotacao, origem: 'Afastamentos' };
      eventos.push(evento_(base, 'AF|' + mat + '|' + chaveData_(a[4]), a[4],
        'Retorno de ' + String(a[2] || 'afastamento').toLowerCase() + ' de ' + base.nome + ': preparar a volta e registrar o retorno efetivo',
        'Média', cfg.antecedenciaRH));
    });
  }

  // Capacitações com validade
  const abaCap = ss.getSheetByName('Capacitação');
  if (abaCap && abaCap.getLastRow() >= 2) {
    abaCap.getRange(2, 1, abaCap.getLastRow() - 1, 8).getValues().forEach(function (c) {
      const mat = String(c[0]).trim();
      if (!mat || !pessoas[mat] || !(c[6] instanceof Date)) return;
      const base = { mat: mat, nome: pessoas[mat].nome, lotacao: pessoas[mat].lotacao, origem: 'Capacitação' };
      eventos.push(evento_(base, 'CA|' + mat + '|' + c[2] + '|' + chaveData_(c[6]), c[6],
        'Capacitação "' + c[2] + '" de ' + base.nome + ' vence: providenciar a renovação', 'Média', cfg.antecedenciaRH));
    });
  }

  // Grava só o que está dentro da janela e ainda não existe
  const abaPrazos = ss.getSheetByName(ABA_PRAZOS);
  const existentes = {};
  if (abaPrazos.getLastRow() >= 2) {
    abaPrazos.getRange(2, COL.REFERENCIA, abaPrazos.getLastRow() - 1, 1).getValues()
      .forEach(function (r) { if (r[0]) existentes[String(r[0])] = true; });
  }

  let criados = 0;
  eventos.forEach(function (ev) {
    if (existentes[ev.ref]) return;
    const dias = diasAte_(ev.data);
    if (dias > ev.antecedencia) return;
    if (dias < -30 && !ev.semLimiteAntigo) return;

    const linha = proximaLinhaVazia_(abaPrazos);
    const resp = ev.responsavel || cfg.responsavelRH;
    abaPrazos.getRange(linha, COL.TIPO, 1, 5).setValues([[
      TIPO_PESSOAL, 'Matrícula ' + ev.mat + ' - ' + ev.nome, ev.lotacao, ev.tarefa, resp
    ]]);
    abaPrazos.getRange(linha, COL.PRAZO).setValue(chaveData_(ev.data));
    abaPrazos.getRange(linha, COL.STATUS, 1, 5).setValues([[
      'Pendente', ev.prioridade, 'Gerado automaticamente a partir da aba ' + ev.origem + '.',
      resp ? '' : 'Novo: aguardando resumo', 'Aba ' + ev.origem
    ]]);
    abaPrazos.getRange(linha, COL.RECEBIDO).setValue(chaveData_(new Date()));
    abaPrazos.getRange(linha, COL.REFERENCIA).setValue(ev.ref);
    existentes[ev.ref] = true;

    if (resp) avisarNovaDemanda_(resp, {
      tipo: TIPO_PESSOAL, processo: 'Matrícula ' + ev.mat + ' - ' + ev.nome,
      assunto: ev.tarefa, prazo: formatar_(ev.data), ref: ev.ref
    });
    criados++;
  });
  return criados;
}

function evento_(base, ref, data, tarefa, prioridade, antecedencia) {
  return { mat: base.mat, nome: base.nome, lotacao: base.lotacao, origem: base.origem,
           ref: ref, data: data, tarefa: tarefa, prioridade: prioridade, antecedencia: antecedencia };
}

function somarDias_(data, dias) {
  const d = new Date(data);
  d.setDate(d.getDate() + dias);
  return d;
}

function somarMeses_(data, meses) {
  const d = new Date(data);
  const alvo = new Date(d.getFullYear(), d.getMonth() + meses, 1, 12);
  const ultimoDia = new Date(alvo.getFullYear(), alvo.getMonth() + 1, 0).getDate();
  alvo.setDate(Math.min(d.getDate(), ultimoDia));
  return alvo;
}

function ehExemplo_(texto) { return /\(exemplo\)/i.test(String(texto)); }

function lerChecklist_() {
  const aba = planilha_().getSheetByName('Checklists');
  if (!aba || aba.getLastRow() < 2) return [];
  return aba.getRange(2, 1, aba.getLastRow() - 1, 5).getValues()
    .filter(function (r) { return r[0] && r[1]; })
    .map(function (r) {
      return { momento: String(r[0]).trim(), tarefa: String(r[1]).trim(),
               responsavel: String(r[2] || '').trim(), dias: Number(r[3]) || 0,
               valePara: String(r[4] || 'Todos').trim() };
    });
}

// Diz se uma tarefa do checklist vale para o vínculo do colaborador
function checklistVale_(valePara, vinculo) {
  const grupos = {
    'Todos': null,
    'Com carteira (CLT, aprendiz, temporário)': ['CLT', 'Aprendiz', 'Temporário'],
    'Estagiário': ['Estagiário'],
    'PJ / Prestador': ['PJ / Prestador'],
    'Sem carteira (estagiário e PJ)': ['Estagiário', 'PJ / Prestador']
  };
  if (!valePara || !(valePara in grupos) || grupos[valePara] === null) return true;
  return grupos[valePara].indexOf(vinculo) > -1;
}

/* ================= FORMULÁRIO DE PEDIDOS DOS COLABORADORES ================= */

const PERGUNTAS = {
  nome: 'Seu nome completo', matricula: 'Sua matrícula', email: 'Seu e-mail',
  setor: 'Seu setor', tipo: 'Tipo de pedido', descricao: 'Descreva o pedido',
  ate: 'Precisa até (opcional)'
};

/**
 * Cria o Google Forms de pedidos (ou atualiza as opções, se já existir), liga as
 * respostas a esta planilha e ativa o processamento imediato de cada envio.
 */
function criarFormularioPedidos_() {
  const ss = planilha_();
  const props = PropertiesService.getScriptProperties();
  const tipos = lerTiposPedido_();
  let form = null;
  const id = props.getProperty('formPedidosId');
  if (id) { try { form = FormApp.openById(id); } catch (e) { form = null; } }

  if (!form) {
    form = FormApp.create('Pedidos ao RH');
    form.setDescription('Use este formulário para fazer pedidos ao RH. Você recebe uma confirmação por e-mail com o prazo de resposta e outro e-mail quando o pedido for concluído. Não envie diagnósticos médicos nem CPF por aqui.');
    form.setConfirmationMessage('Pedido recebido. Você vai receber uma confirmação por e-mail com o prazo de resposta.');
    form.addTextItem().setTitle(PERGUNTAS.nome).setRequired(true);
    form.addTextItem().setTitle(PERGUNTAS.matricula).setRequired(true);
    form.addTextItem().setTitle(PERGUNTAS.email).setRequired(true)
      .setValidation(FormApp.createTextValidation().requireTextIsEmail().build());
    form.addTextItem().setTitle(PERGUNTAS.setor).setRequired(true);
    form.addMultipleChoiceItem().setTitle(PERGUNTAS.tipo).setRequired(true);
    form.addParagraphTextItem().setTitle(PERGUNTAS.descricao).setRequired(true);
    form.addDateItem().setTitle(PERGUNTAS.ate).setRequired(false)
      .setHelpText('Preencha só se houver uma data limite. Se ficar em branco, vale o prazo padrão do RH.');
    ligarFormularioAPlanilha_(form, 'formPedidos', 'Pedidos (respostas)');
  }

  const item = form.getItems(FormApp.ItemType.MULTIPLE_CHOICE)
    .filter(function (i) { return i.getTitle() === PERGUNTAS.tipo; })[0].asMultipleChoiceItem();
  item.setChoiceValues(tipos.map(function (t) { return t.tipo; }));
  item.setHelpText(tipos.map(function (t) { return t.tipo + ': ' + t.explicacao; }).join('\n'));

  const link = form.getPublishedUrl();
  props.setProperty('formPedidosLink', link);
  SpreadsheetApp.getUi().alert('Formulário pronto.\n\nLink para divulgar aos colaboradores:\n' + link +
    '\n\nAs respostas aparecem na aba "Pedidos (respostas)" e viram demandas na aba Prazos.');
}

/** Transforma cada resposta nova do formulário em uma demanda na aba Prazos. */
function processarPedidos_() {
  const aba = abaDoFormulario_('formPedidos', 'Pedidos (respostas)');
  if (!aba || aba.getLastRow() < 2) return 0;
  const cfg = lerConfig_();
  const tipos = {};
  lerTiposPedido_().forEach(function (t) { tipos[t.tipo] = t; });
  const feriados = lerFeriados_();

  const dados = aba.getDataRange().getValues();
  const cab = dados[0].map(function (h) { return String(h).trim(); });
  const idx = function (titulo) { return cab.indexOf(titulo); };

  const abaPrazos = planilha_().getSheetByName(ABA_PRAZOS);
  const existentes = referenciasExistentes_(abaPrazos);
  let criados = 0;

  dados.slice(1).forEach(function (r) {
    const quando = r[0];
    const email = String(r[idx(PERGUNTAS.email)] || '').trim();
    if (!(quando instanceof Date) || !email) return;
    const ref = 'PD|' + email + '|' + quando.getTime();
    if (existentes[ref]) return;

    const nome = String(r[idx(PERGUNTAS.nome)] || '').trim();
    const mat = String(r[idx(PERGUNTAS.matricula)] || '').trim();
    const setor = String(r[idx(PERGUNTAS.setor)] || '-').trim();
    const tipoNome = String(r[idx(PERGUNTAS.tipo)] || 'Outro').trim();
    const descricao = String(r[idx(PERGUNTAS.descricao)] || '').trim().slice(0, 500);
    const ate = idx(PERGUNTAS.ate) > -1 ? r[idx(PERGUNTAS.ate)] : '';
    const tipo = tipos[tipoNome] || { tipo: tipoNome, responsavel: '', dias: 5, prioridade: 'Média' };
    const prazo = ate instanceof Date ? ate : somarDiasUteis_(quando, tipo.dias, feriados);
    const resp = tipo.responsavel || cfg.responsavelRH;

    const linha = proximaLinhaVazia_(abaPrazos);
    abaPrazos.getRange(linha, COL.TIPO, 1, 5).setValues([[
      TIPO_PESSOAL, 'Pedido de ' + nome + (mat ? ' (mat. ' + mat + ')' : ''), setor, tipoNome + ': ' + descricao, resp
    ]]);
    abaPrazos.getRange(linha, COL.PRAZO).setValue(chaveData_(prazo));
    abaPrazos.getRange(linha, COL.STATUS, 1, 5).setValues([[
      'Pendente', tipo.prioridade, 'Pedido feito pelo formulário por ' + email + '.',
      resp ? '' : 'Novo: aguardando resumo', 'Formulário de pedidos'
    ]]);
    abaPrazos.getRange(linha, COL.RECEBIDO).setValue(chaveData_(quando));
    abaPrazos.getRange(linha, COL.REFERENCIA).setValue(ref);
    existentes[ref] = true;

    if (emailValido_(email)) MailApp.sendEmail({
      to: email, name: 'RH - Controle de Prazos',
      subject: 'Recebemos seu pedido: ' + tipoNome,
      htmlBody: '<div style="font-family:Arial;font-size:14px"><p>Olá, ' + nome + '.</p>' +
        '<p>Recebemos seu pedido e ele já está com a equipe do RH.</p><table>' +
        linhaTabela_('Pedido', tipoNome) + linhaTabela_('Descrição', descricao) +
        linhaTabela_('Prazo de resposta', formatar_(prazo)) + '</table>' +
        '<p>Você vai receber outro e-mail quando o pedido for concluído.</p>' +
        botaoApp_(ref, 'Acompanhar o pedido no app') + '</div>'
    });
    if (resp) avisarNovaDemanda_(resp, { tipo: TIPO_PESSOAL, processo: 'Pedido de ' + nome,
      assunto: tipoNome + ': ' + descricao, prazo: formatar_(prazo), ref: ref });
    criados++;
  });
  return criados;
}

/** Avisa o colaborador quando o pedido dele for marcado como Concluído. */
function avisarPedidosConcluidos_() {
  const aba = planilha_().getSheetByName(ABA_PRAZOS);
  if (aba.getLastRow() < 2) return 0;
  const linhas = aba.getRange(2, 1, aba.getLastRow() - 1, TOTAL_COLUNAS).getValues();
  let avisados = 0;
  linhas.forEach(function (l, i) {
    const ref = String(l[COL.REFERENCIA - 1] || '');
    const registro = String(l[COL.REGISTRO - 1] || '');
    if (ref.indexOf('PD|') !== 0 || !/conclu/i.test(String(l[COL.STATUS - 1])) || registro.indexOf('Solicitante avisado') > -1) return;
    const email = ref.split('|')[1];
    if (emailValido_(email)) MailApp.sendEmail({
      to: email, name: 'RH - Controle de Prazos',
      subject: 'Seu pedido foi concluído',
      htmlBody: '<div style="font-family:Arial;font-size:14px"><p>Olá.</p>' +
        '<p>O pedido abaixo foi concluído pelo RH:</p><p><b>' + l[COL.TAREFA - 1] + '</b></p>' +
        (l[COL.OBS - 1] ? '<p>Observações: ' + l[COL.OBS - 1] + '</p>' : '') +
        botaoApp_(ref, 'Ver o pedido no app') +
        '<p>Se precisar de algo mais, faça um novo pedido' + (urlApp_() ? ' pelo app.' : ' pelo formulário.') + '</p></div>'
    });
    const marca = 'Solicitante avisado em ' + formatar_(new Date());
    aba.getRange(i + 2, COL.REGISTRO).setValue(registro ? registro + ' | ' + marca : marca);
    avisados++;
  });
  return avisados;
}

function lerTiposPedido_() {
  const aba = planilha_().getSheetByName('Tipos de pedido');
  if (!aba || aba.getLastRow() < 2) return [{ tipo: 'Outro', responsavel: '', dias: 5, prioridade: 'Média', explicacao: '' }];
  return aba.getRange(2, 1, aba.getLastRow() - 1, 5).getValues()
    .filter(function (r) { return String(r[0]).trim(); })
    .map(function (r) {
      return { tipo: String(r[0]).trim(), responsavel: String(r[1] || '').trim(),
               dias: r[2] === '' ? 5 : Number(r[2]), prioridade: r[3] || 'Média', explicacao: String(r[4] || '') };
    });
}

/* ================= FORMULÁRIO RÁPIDO DA EQUIPE ================= */

const PERGUNTAS_EQUIPE = {
  registrante: 'Quem está registrando', oque: 'O que precisa ser feito', quem: 'Quem pediu',
  setor: 'Setor de quem pediu', canal: 'Como o pedido chegou', tipo: 'Tipo de demanda',
  responsavel: 'Quem vai fazer', prazo: 'Para quando', prioridade: 'Prioridade'
};
const NINGUEM_AINDA = 'Ainda não sei (o coordenador decide)';
const TIPOS_DEMANDA = ['Licitação', 'Contrato', 'Documento / Certidão', 'Demanda interna', 'Gestão de pessoas', 'Chamado'];

/**
 * Cria o formulário rápido da equipe (ou atualiza as listas de nomes, se já existir).
 * Serve para registrar em 30 segundos as demandas que chegam de boca, por WhatsApp ou telefone.
 */
function criarFormularioEquipe_() {
  const props = PropertiesService.getScriptProperties();
  let form = abrirFormulario_('formEquipe');

  if (!form) {
    form = FormApp.create('Registrar demanda (equipe)');
    form.setDescription('Pediram algo de boca, por WhatsApp ou telefone? Registre aqui na hora. A demanda entra no controle de prazos e quem vai fazer recebe o aviso por e-mail.');
    form.setConfirmationMessage('Demanda registrada. Obrigado!');
    form.addListItem().setTitle(PERGUNTAS_EQUIPE.registrante).setRequired(true);
    form.addParagraphTextItem().setTitle(PERGUNTAS_EQUIPE.oque).setRequired(true);
    form.addTextItem().setTitle(PERGUNTAS_EQUIPE.quem).setRequired(true);
    form.addTextItem().setTitle(PERGUNTAS_EQUIPE.setor).setRequired(false);
    form.addMultipleChoiceItem().setTitle(PERGUNTAS_EQUIPE.canal).setRequired(true)
      .setChoiceValues(['De boca / pessoalmente', 'WhatsApp', 'Telefone', 'E-mail', 'Outro']);
    form.addMultipleChoiceItem().setTitle(PERGUNTAS_EQUIPE.tipo).setRequired(true).setChoiceValues(TIPOS_DEMANDA);
    form.addListItem().setTitle(PERGUNTAS_EQUIPE.responsavel).setRequired(true);
    form.addDateItem().setTitle(PERGUNTAS_EQUIPE.prazo).setRequired(false)
      .setHelpText('Se não houver data combinada, deixe em branco: a demanda fica como "Prazo a definir" e o coordenador decide.');
    form.addMultipleChoiceItem().setTitle(PERGUNTAS_EQUIPE.prioridade).setRequired(true)
      .setChoiceValues(['Alta', 'Média', 'Baixa']);
    ligarFormularioAPlanilha_(form, 'formEquipe', 'Registros da equipe (respostas)');
  }

  atualizarOpcoesEquipe_(form);
  const link = form.getPublishedUrl();
  props.setProperty('formEquipeLink', link);
  SpreadsheetApp.getUi().alert('Formulário da equipe pronto.\n\nLink (salve como atalho no celular de cada pessoa da equipe):\n' + link +
    '\n\nAs respostas ficam na aba "Registros da equipe (respostas)" e viram demandas na aba Prazos.');
}

/** Transforma cada registro novo do formulário da equipe em uma demanda na aba Prazos. */
function processarRegistrosEquipe_() {
  const aba = abaDoFormulario_('formEquipe', 'Registros da equipe (respostas)');
  if (!aba || aba.getLastRow() < 2) return 0;

  const dados = aba.getDataRange().getValues();
  const cab = dados[0].map(function (h) { return String(h).trim(); });
  const val = function (r, titulo) { const i = cab.indexOf(titulo); return i > -1 ? r[i] : ''; };

  const abaPrazos = planilha_().getSheetByName(ABA_PRAZOS);
  const existentes = referenciasExistentes_(abaPrazos);
  let criados = 0;

  dados.slice(1).forEach(function (r) {
    const quando = r[0];
    if (!(quando instanceof Date)) return;
    const registrante = String(val(r, PERGUNTAS_EQUIPE.registrante) || '').trim();
    const ref = 'RG|' + quando.getTime() + '|' + registrante;
    if (existentes[ref]) return;

    const oque = String(val(r, PERGUNTAS_EQUIPE.oque) || '').trim().slice(0, 500);
    const quem = String(val(r, PERGUNTAS_EQUIPE.quem) || '').trim();
    const setor = String(val(r, PERGUNTAS_EQUIPE.setor) || '-').trim() || '-';
    const canal = String(val(r, PERGUNTAS_EQUIPE.canal) || '').trim();
    const tipo = String(val(r, PERGUNTAS_EQUIPE.tipo) || 'Demanda interna').trim();
    let resp = String(val(r, PERGUNTAS_EQUIPE.responsavel) || '').trim();
    if (resp === NINGUEM_AINDA) resp = '';
    const prazo = val(r, PERGUNTAS_EQUIPE.prazo);
    const prioridade = String(val(r, PERGUNTAS_EQUIPE.prioridade) || 'Média').trim();
    const temPrazo = prazo instanceof Date;

    const linha = proximaLinhaVazia_(abaPrazos);
    abaPrazos.getRange(linha, COL.TIPO, 1, 5).setValues([[
      tipo, 'Pedido de ' + quem + (canal ? ' (' + canal + ')' : ''), setor, oque, resp
    ]]);
    if (temPrazo) abaPrazos.getRange(linha, COL.PRAZO).setValue(chaveData_(prazo));
    abaPrazos.getRange(linha, COL.STATUS, 1, 5).setValues([[
      'Pendente', prioridade,
      'Registrado por ' + (registrante || 'alguém da equipe') + ' pelo formulário da equipe.' + (temPrazo ? '' : ' Prazo a definir.'),
      (resp && temPrazo) ? '' : 'Novo: aguardando resumo',
      'Formulário da equipe' + (canal ? ' - ' + canal : '')
    ]]);
    abaPrazos.getRange(linha, COL.RECEBIDO).setValue(chaveData_(quando));
    abaPrazos.getRange(linha, COL.REFERENCIA).setValue(ref);
    existentes[ref] = true;

    if (resp) avisarNovaDemanda_(resp, { tipo: tipo, processo: 'Pedido de ' + quem,
      assunto: oque, prazo: temPrazo ? formatar_(prazo) : 'a definir', ref: ref });
    criados++;
  });
  return criados;
}

/** Processa as respostas dos dois formulários. Usa trava para nunca criar a mesma demanda duas vezes. */
function processarFormularios_() {
  const trava = LockService.getScriptLock();
  if (!trava.tryLock(30000)) return;
  try {
    processarPedidos_();
    processarRegistrosEquipe_();
  } finally {
    trava.releaseLock();
  }
}

/** Mantém as listas de nomes e tipos dos formulários iguais às abas Equipe e Tipos de pedido. */
function atualizarOpcoesFormularios_() {
  try {
    const equipe = abrirFormulario_('formEquipe');
    if (equipe) atualizarOpcoesEquipe_(equipe);
    const pedidos = abrirFormulario_('formPedidos');
    if (pedidos) {
      const tipos = lerTiposPedido_();
      const item = pedidos.getItems(FormApp.ItemType.MULTIPLE_CHOICE)
        .filter(function (i) { return i.getTitle() === PERGUNTAS.tipo; })[0];
      if (item) item.asMultipleChoiceItem().setChoiceValues(tipos.map(function (t) { return t.tipo; }));
    }
  } catch (e) { /* formulário apagado ou sem acesso: ignora */ }
}

function atualizarOpcoesEquipe_(form) {
  const aba = planilha_().getSheetByName('Equipe');
  const nomes = aba.getLastRow() < 2 ? [] : aba.getRange(2, 1, aba.getLastRow() - 1, 1).getValues()
    .map(function (r) { return String(r[0]).trim(); })
    .filter(function (n) { return n && !ehExemplo_(n); });
  const lista = nomes.length ? nomes : ['(cadastre a equipe na aba Equipe)'];
  form.getItems(FormApp.ItemType.LIST).forEach(function (i) {
    const t = i.getTitle();
    if (t === PERGUNTAS_EQUIPE.registrante) i.asListItem().setChoiceValues(lista);
    if (t === PERGUNTAS_EQUIPE.responsavel) i.asListItem().setChoiceValues(lista.concat([NINGUEM_AINDA]));
  });
}

/* ================= TAREFAS RECORRENTES ================= */

const INTERVALO_MESES = { 'Mensal': 1, 'Bimestral': 2, 'Trimestral': 3, 'Semestral': 6, 'Anual': 12 };

/**
 * Lê a aba Tarefas recorrentes e cria na aba Prazos cada ocorrência que está chegando
 * (dentro da antecedência da própria tarefa). Se o dia cair em fim de semana ou feriado,
 * o prazo vai para o dia útil anterior. Cada ocorrência é criada uma única vez.
 */
function gerarTarefasRecorrentes_() {
  const aba = planilha_().getSheetByName('Tarefas recorrentes');
  if (!aba || aba.getLastRow() < 2) return 0;
  const cfg = lerConfig_();
  const feriados = lerFeriados_();
  const abaPrazos = planilha_().getSheetByName(ABA_PRAZOS);
  const existentes = referenciasExistentes_(abaPrazos);
  const hoje = new Date();
  const anoHoje = Number(Utilities.formatDate(hoje, fuso_(), 'yyyy'));
  const mesHoje = Number(Utilities.formatDate(hoje, fuso_(), 'M')) - 1;
  let criadas = 0;

  aba.getRange(2, 1, aba.getLastRow() - 1, 9).getValues().forEach(function (t) {
    const tarefa = String(t[0]).trim();
    if (!tarefa || !/^s/i.test(String(t[8]).trim())) return;
    const intervalo = INTERVALO_MESES[String(t[3]).trim()] || 1;
    const dia = Math.min(Math.max(Number(t[4]) || 1, 1), 31);
    const mesInicio = (Number(t[5]) || 1) - 1;
    const antecedencia = t[6] === '' ? 7 : Number(t[6]);

    for (let k = 0; k <= 12; k++) {
      const mesAbs = mesHoje + k;
      const ano = anoHoje + Math.floor(mesAbs / 12);
      const mes = mesAbs % 12;
      if (((mes - mesInicio) % intervalo + intervalo) % intervalo !== 0) continue;

      const ultimoDia = new Date(ano, mes + 1, 0).getDate();
      let data = new Date(ano, mes, Math.min(dia, ultimoDia), 12);
      data = diaUtilAnterior_(data, feriados);
      const faltam = diasAte_(data);
      if (faltam < 0 || faltam > antecedencia) continue;

      const ref = 'RC|' + tarefa + '|' + ano + '-' + (mes + 1);
      if (existentes[ref]) continue;

      const resp = String(t[2] || '').trim() || cfg.responsavelPadrao;
      const periodo = Utilities.formatDate(new Date(ano, mes, 15), fuso_(), 'MM/yyyy');
      const linha = proximaLinhaVazia_(abaPrazos);
      abaPrazos.getRange(linha, COL.TIPO, 1, 5).setValues([[
        t[1] || 'Demanda interna', 'Tarefa recorrente (' + String(t[3]).toLowerCase() + ')', '-', tarefa + ' - ' + periodo, resp
      ]]);
      abaPrazos.getRange(linha, COL.PRAZO).setValue(chaveData_(data));
      abaPrazos.getRange(linha, COL.STATUS, 1, 5).setValues([[
        'Pendente', t[7] || 'Média', 'Criada automaticamente pela aba Tarefas recorrentes.',
        resp ? '' : 'Novo: aguardando resumo', 'Tarefa recorrente'
      ]]);
      abaPrazos.getRange(linha, COL.RECEBIDO).setValue(chaveData_(new Date()));
      abaPrazos.getRange(linha, COL.REFERENCIA).setValue(ref);
      existentes[ref] = true;
      if (resp) avisarNovaDemanda_(resp, { tipo: t[1] || 'Demanda interna', processo: 'Tarefa recorrente',
        assunto: tarefa + ' - ' + periodo, prazo: formatar_(data), ref: ref });
      criadas++;
    }
  });
  return criadas;
}

function diaUtilAnterior_(data, feriados) {
  const d = new Date(data);
  while (d.getDay() === 0 || d.getDay() === 6 || feriados[chaveData_(d)]) d.setDate(d.getDate() - 1);
  return d;
}

/* ================= RELATÓRIO MENSAL ================= */

/** Envia o relatório do mês anterior uma única vez, a partir do dia 1º. */
function enviarRelatorioMensal_() {
  const hoje = new Date();
  const inicioMesAtual = new Date(hoje.getFullYear(), hoje.getMonth(), 1, 12);
  const inicio = new Date(hoje.getFullYear(), hoje.getMonth() - 1, 1, 12);
  const chave = 'relatorio_' + Utilities.formatDate(inicio, fuso_(), 'yyyy-MM');
  const props = PropertiesService.getScriptProperties();
  if (props.getProperty(chave)) return false;
  montarEEnviarRelatorio_(inicio, inicioMesAtual);
  props.setProperty(chave, chaveData_(hoje));
  return true;
}

/** Pelo menu: envia o relatório do mês passado mesmo que já tenha sido enviado. */
function enviarRelatorioMensalAgora_() {
  const hoje = new Date();
  montarEEnviarRelatorio_(new Date(hoje.getFullYear(), hoje.getMonth() - 1, 1, 12), new Date(hoje.getFullYear(), hoje.getMonth(), 1, 12));
  try { SpreadsheetApp.getUi().alert('Relatório do mês passado enviado.'); } catch (e) {}
}

function montarEEnviarRelatorio_(inicio, fim) {
  const cfg = lerConfig_();
  if (!emailValido_(cfg.coordenador)) return;
  const ss = planilha_();
  const dentro = function (d) { return d instanceof Date && d >= inicio && d < fim; };
  const mesNome = Utilities.formatDate(inicio, fuso_(), 'MM/yyyy');

  // Demandas
  const aba = ss.getSheetByName(ABA_PRAZOS);
  const linhas = aba.getLastRow() < 2 ? [] : aba.getRange(2, 1, aba.getLastRow() - 1, TOTAL_COLUNAS).getValues()
    .filter(function (l) { return l[COL.TIPO - 1] !== '' && !ehExemplo_(l[COL.ORGAO - 1]); });
  const recebidas = linhas.filter(function (l) { return dentro(l[COL.RECEBIDO - 1]); });
  const concluidas = linhas.filter(function (l) { return dentro(l[COL.CONCLUIDO - 1]); });
  const noPrazo = concluidas.filter(function (l) { return l[16] === 'Sim'; }).length;
  const comAtraso = concluidas.filter(function (l) { return l[16] === 'Não'; }).length;
  const tempos = concluidas.map(function (l) { return Number(l[17]); }).filter(function (n) { return !isNaN(n) && n >= 0; });
  const tempoMedio = tempos.length ? (tempos.reduce(function (a, b) { return a + b; }, 0) / tempos.length) : null;
  const abertas = linhas.filter(function (l) { return !encerrado_(l[COL.STATUS - 1]); });
  const atrasadas = abertas.filter(function (l) { return l[COL.SITUACAO - 1] === 'Atrasado'; });

  const contar = function (lista, chaveFn) {
    const m = {};
    lista.forEach(function (l) { const k = chaveFn(l); m[k] = (m[k] || 0) + 1; });
    return Object.keys(m).map(function (k) { return [k, m[k]]; }).sort(function (a, b) { return b[1] - a[1]; });
  };
  const porTipo = contar(recebidas, function (l) { return l[COL.TIPO - 1] || 'Sem tipo'; });
  const porOrigem = contar(recebidas, function (l) { return origemDe_(String(l[COL.ORIGEM - 1] || '')); });
  const porResp = contar(abertas, function (l) { return l[COL.RESPONSAVEL - 1] || 'Sem responsável'; });

  // Pessoas
  let pessoasHtml = '';
  const abaP = ss.getSheetByName('Pessoas');
  if (abaP && abaP.getLastRow() >= 2) {
    const ps = abaP.getRange(2, 1, abaP.getLastRow() - 1, 18).getValues()
      .filter(function (p) { return p[0] !== '' && !ehExemplo_(p[1]); });
    const ativos = ps.filter(function (p) { return p[14] !== 'Desligado'; }).length;
    const afastados = ps.filter(function (p) { return p[14] === 'Afastado'; }).length;
    const entradas = ps.filter(function (p) { return dentro(p[7]); }).length;
    const saidas = ps.filter(function (p) { return dentro(p[12]); }).length;
    const pedidos = recebidas.filter(function (l) { return String(l[COL.REFERENCIA - 1]).indexOf('PD|') === 0; }).length;
    if (ps.length) pessoasHtml = '<h3 style="color:#1F3864">Gestão de pessoas</h3>' + cartoes_([
      ['Colaboradores ativos', ativos], ['Afastados agora', afastados], ['Admissões no mês', entradas],
      ['Desligamentos no mês', saidas], ['Pedidos dos colaboradores', pedidos]]);
  }

  const pct = (noPrazo + comAtraso) ? Math.round(100 * noPrazo / (noPrazo + comAtraso)) + '%' : '-';
  let html = '<div style="font-family:Arial;font-size:14px;color:#191919;max-width:720px">' +
    '<div style="background:#1F3864;color:#fff;padding:16px 20px"><div style="font-size:20px;font-weight:bold">Relatório mensal - ' + mesNome + '</div>' +
    '<div style="color:#C9D3E3;font-size:12px">Gerado automaticamente em ' + formatar_(new Date()) + '</div></div>' +
    '<h3 style="color:#1F3864">Demandas</h3>' + cartoes_([
      ['Recebidas', recebidas.length], ['Concluídas', concluidas.length], ['Entregues no prazo', pct],
      ['Tempo médio (dias)', tempoMedio === null ? '-' : tempoMedio.toFixed(1).replace('.', ',')], ['Em aberto agora', abertas.length],
      ['Atrasadas agora', atrasadas.length]]) +
    tabela_('Recebidas por tipo', porTipo) + tabela_('Por onde as demandas chegaram', porOrigem) +
    tabela_('Demandas em aberto por responsável', porResp) + pessoasHtml;

  if (atrasadas.length) {
    html += '<h3 style="color:#CC0000">Atrasadas agora</h3><ul>' + atrasadas.slice(0, 15).map(function (l) {
      return '<li>' + l[COL.TAREFA - 1] + ' - ' + (l[COL.RESPONSAVEL - 1] || 'sem responsável') +
        ' (prazo ' + (l[COL.PRAZO - 1] instanceof Date ? formatar_(l[COL.PRAZO - 1]) : '-') + ')</li>';
    }).join('') + '</ul>';
  }
  html += '<p style="color:#666;font-size:12px">Os painéis completos seguem em PDF anexo. ' +
    '<a href="' + ss.getUrl() + '">Abrir a planilha</a></p></div>';

  const anexos = [];
  ['Painel', 'Painel RH'].forEach(function (nome) {
    const a = ss.getSheetByName(nome);
    if (!a) return;
    try {
      const url = 'https://docs.google.com/spreadsheets/d/' + ss.getId() + '/export?format=pdf&gid=' + a.getSheetId() +
        '&portrait=true&fitw=true&gridlines=false&printtitle=false&sheetnames=false&pagenum=false&top_margin=0.4&bottom_margin=0.4&left_margin=0.4&right_margin=0.4';
      anexos.push(UrlFetchApp.fetch(url, { headers: { Authorization: 'Bearer ' + ScriptApp.getOAuthToken() } })
        .getBlob().setName(nome + ' - ' + mesNome.replace('/', '-') + '.pdf'));
    } catch (e) { /* sem anexo, o e-mail segue */ }
  });

  MailApp.sendEmail({
    to: cfg.coordenador, cc: cfg.emailsRelatorio.join(','), name: 'Controle de Prazos',
    subject: '[Relatório mensal] ' + mesNome + ' - ' + recebidas.length + ' recebidas, ' + concluidas.length + ' concluídas, ' + pct + ' no prazo',
    htmlBody: html, attachments: anexos
  });
}

function origemDe_(o) {
  if (o.indexOf('E-mail') === 0) return 'E-mail';
  if (o.indexOf('Formulário de pedidos') === 0) return 'Formulário de pedidos';
  if (o.indexOf('Formulário da equipe') === 0) { const c = o.split(' - ')[1]; return c ? c : 'Formulário da equipe'; }
  if (o.indexOf('Aba ') === 0) return 'Gerada pelo RH (automática)';
  if (o.indexOf('Tarefa recorrente') === 0) return 'Tarefa recorrente';
  if (o.indexOf('App web') === 0) return 'App web';
  return 'Digitada na planilha';
}

function cartoes_(itens) {
  return '<table cellspacing="6" style="border-collapse:separate"><tr>' + itens.map(function (i) {
    return '<td style="background:#F9F9F9;border-top:3px solid #257de0;padding:8px 12px;text-align:center;min-width:90px">' +
      '<div style="font-size:11px;color:#666">' + i[0] + '</div><div style="font-size:22px;font-weight:bold">' + i[1] + '</div></td>';
  }).join('') + '</tr></table>';
}

function tabela_(titulo, pares) {
  if (!pares.length) return '';
  return '<h4 style="margin-bottom:4px">' + titulo + '</h4><table cellpadding="5" style="border-collapse:collapse;font-size:13px">' +
    pares.map(function (p) { return '<tr style="border-bottom:1px solid #E7E7E7"><td style="min-width:260px">' + p[0] + '</td><td style="text-align:right;font-weight:bold">' + p[1] + '</td></tr>'; }).join('') +
    '</table>';
}

/* ================= HISTÓRICO DE ALTERAÇÕES ================= */

// Abas e colunas acompanhadas. Colunas calculadas e o registro do sistema ficam de fora.
const ABAS_AUDITADAS = {
  'Prazos': { colunas: [1, 2, 3, 4, 5, 7, 10, 11, 12], chave: function (l) { return 'Linha ' + l.linha + ' - ' + String(l.valores[3]).slice(0, 60); } },
  'Pessoas': { colunas: [1, 2, 3, 4, 5, 6, 7, 8, 9, 10, 11, 12, 13, 14], chave: function (l) { return 'Matrícula ' + l.valores[0] + ' - ' + l.valores[1]; } },
  'Afastamentos': { colunas: [1, 3, 4, 5, 6, 7], chave: function (l) { return 'Matrícula ' + l.valores[0] + ' - ' + l.valores[1]; } },
  'Capacitação': { colunas: [1, 3, 4, 5, 6, 7], chave: function (l) { return 'Matrícula ' + l.valores[0] + ' - ' + l.valores[1]; } },
  'Equipe': { colunas: [1, 2, 3, 4, 5, 6], chave: function (l) { return 'Linha ' + l.linha + ' - ' + l.valores[0]; } },
  'Configurações': { colunas: [2], chave: function (l) { return String(l.valores[0]); } },
  'Tarefas recorrentes': { colunas: [1, 2, 3, 4, 5, 6, 7, 8, 9], chave: function (l) { return String(l.valores[0]).slice(0, 60); } },
  'Tipos de pedido': { colunas: [1, 2, 3, 4, 5], chave: function (l) { return String(l.valores[0]); } },
  'Checklists': { colunas: [1, 2, 3, 4], chave: function (l) { return String(l.valores[1]).slice(0, 60); } },
  'Regras': { colunas: [1, 2, 3, 4, 5], chave: function (l) { return String(l.valores[0]); } },
  'Feriados': { colunas: [1, 2, 3], chave: function (l) { return 'Linha ' + l.linha; } }
};

/** Chamado pelo onEdit: registra quem mudou, onde, o valor anterior e o novo. */
function registrarAlteracao_(e) {
  const aba = e.range.getSheet();
  const conf = ABAS_AUDITADAS[aba.getName()];
  if (!conf || e.range.getRow() < 2) return;
  const hist = planilha_().getSheetByName('Histórico de alterações');
  if (!hist) return;

  const quem = (e.user && e.user.getEmail && e.user.getEmail()) || Session.getActiveUser().getEmail() || 'não identificado';
  const agora = Utilities.formatDate(new Date(), fuso_(), 'dd/MM/yyyy HH:mm');
  const cabecalho = aba.getRange(1, 1, 1, aba.getLastColumn()).getValues()[0];
  const linhas = [];

  const unica = e.range.getNumRows() === 1 && e.range.getNumColumns() === 1;
  for (let r = e.range.getRow(); r <= e.range.getLastRow(); r++) {
    const valores = aba.getRange(r, 1, 1, Math.max(aba.getLastColumn(), 1)).getValues()[0];
    const exibidos = aba.getRange(r, 1, 1, Math.max(aba.getLastColumn(), 1)).getDisplayValues()[0];
    const onde = conf.chave({ linha: r, valores: exibidos });
    for (let c = e.range.getColumn(); c <= e.range.getLastColumn(); c++) {
      if (conf.colunas.indexOf(c) === -1) continue;
      const antes = unica ? textoAnterior_(e.oldValue, valores[c - 1]) : '(alteração em bloco)';
      const depois = exibidos[c - 1];
      if (unica && antes === depois) continue;
      linhas.push([agora, quem, aba.getName(), onde, String(cabecalho[c - 1] || ''), antes, depois]);
    }
  }
  if (linhas.length) hist.getRange(hist.getLastRow() + 1, 1, linhas.length, 7).setValues(linhas);
}

/** O valor anterior chega como texto cru; datas chegam como número de série e viram dd/mm/aaaa. */
function textoAnterior_(antigo, atual) {
  if (antigo === undefined || antigo === null) return '';
  const n = Number(antigo);
  if (atual instanceof Date && !isNaN(n) && n > 20000 && n < 80000) {
    return Utilities.formatDate(new Date(Math.round((n - 25569) * 86400000) + 43200000), fuso_(), 'dd/MM/yyyy');
  }
  return String(antigo);
}

/* ================= TESTE DE SAÚDE ================= */

/** Pelo menu: roda o teste e mostra o resultado na tela. */
function verificarSaudeAgora_() {
  const problemas = verificarSaude_(false);
  SpreadsheetApp.getUi().alert(problemas.length
    ? 'Foram encontrados ' + problemas.length + ' ponto(s) de atenção:\n\n- ' + problemas.join('\n- ') + '\n\nO detalhe também está na aba Manutenção.'
    : 'Tudo certo. A automação está rodando e não foram encontrados problemas.');
}

/**
 * Confere se a automação está funcionando e se os dados principais estão consistentes.
 * Atualiza o quadro "Status do sistema" na aba Manutenção e, se houver problema e
 * enviarAviso for verdadeiro, manda no máximo um e-mail por dia para quem faz a manutenção.
 */
function verificarSaude_(enviarAviso) {
  const cfg = lerConfig_();
  const props = PropertiesService.getScriptProperties();
  const agora = new Date();
  const problemas = [];
  const horasDesde = function (iso) { return iso ? (agora - new Date(iso)) / 3600000 : null; };

  // 1. A automação está ligada e rodando?
  const gatilhos = ScriptApp.getProjectTriggers().map(function (t) { return t.getHandlerFunction(); });
  if (gatilhos.indexOf('rotinaHoraria') === -1 || gatilhos.indexOf('rotinaDiaria') === -1) {
    problemas.push('A automação não está ativada. Use Alertas de prazo > Ativar automação, com a conta do setor.');
  }
  const hDiaria = horasDesde(props.getProperty('ultimaDiaria'));
  if (hDiaria !== null && hDiaria > 26) problemas.push('A rotina diária não roda há ' + Math.floor(hDiaria) + ' horas.');
  const hHoraria = horasDesde(props.getProperty('ultimaHoraria'));
  if (hHoraria !== null && hHoraria > 3) problemas.push('A rotina de hora em hora não roda há ' + Math.floor(hHoraria) + ' horas.');

  // 2. Erros nas últimas 24 horas
  let erros = [];
  try { erros = JSON.parse(props.getProperty('erros') || '[]'); } catch (x) { erros = []; }
  erros.filter(function (er) { return horasDesde(er.quando) <= 24; }).slice(0, 5).forEach(function (er) {
    problemas.push('Erro em "' + er.etapa + '" às ' + Utilities.formatDate(new Date(er.quando), fuso_(), 'dd/MM HH:mm') + ': ' + er.msg);
  });

  // 3. Limite diário de e-mails
  let cota = null;
  try { cota = MailApp.getRemainingDailyQuota(); } catch (x) { cota = null; }
  if (cota !== null && cota < 20) problemas.push('Restam só ' + cota + ' e-mails que o sistema pode enviar hoje. Se acabar, os avisos param até amanhã.');

  // 4. Formulários
  [['formPedidos', 'Formulário de pedidos'], ['formEquipe', 'Formulário rápido da equipe']].forEach(function (f) {
    const temId = props.getProperty(f[0] + 'Id');
    if (!temId) return;
    const form = abrirFormulario_(f[0]);
    if (!form) problemas.push(f[1] + ': não foi encontrado (apagado ou sem acesso).');
    else if (!form.isAcceptingResponses()) problemas.push(f[1] + ': está fechado e não aceita respostas.');
  });

  // 5. Dados que fazem a automação falhar em silêncio
  if (!emailValido_(cfg.coordenador)) problemas.push('O e-mail do coordenador em Configurações está vazio ou inválido.');
  const ss = planilha_();
  const equipe = ss.getSheetByName('Equipe');
  const nomesEquipe = {};
  if (equipe && equipe.getLastRow() >= 2) {
    equipe.getRange(2, 1, equipe.getLastRow() - 1, 2).getValues().forEach(function (r) {
      const nome = String(r[0]).trim();
      if (!nome) return;
      nomesEquipe[nome.toLowerCase()] = true;
      if (!emailValido_(r[1])) problemas.push('Equipe: ' + nome + ' está sem e-mail válido e não recebe avisos.');
    });
  }
  const abaPrazos = ss.getSheetByName(ABA_PRAZOS);
  if (abaPrazos.getLastRow() >= 2) {
    const abertas = abaPrazos.getRange(2, 1, abaPrazos.getLastRow() - 1, TOTAL_COLUNAS).getValues()
      .filter(function (l) { return l[COL.TIPO - 1] !== '' && !encerrado_(l[COL.STATUS - 1]); });
    const foraDaEquipe = {};
    abertas.forEach(function (l) {
      const r = String(l[COL.RESPONSAVEL - 1]).trim();
      if (r && !nomesEquipe[r.toLowerCase()]) foraDaEquipe[r] = true;
    });
    Object.keys(foraDaEquipe).forEach(function (n) {
      problemas.push('Prazos: o responsável "' + n + '" não está na aba Equipe e não recebe os alertas.');
    });
    const semData = abertas.filter(function (l) { return l[COL.PRAZO - 1] !== '' && !(l[COL.PRAZO - 1] instanceof Date); }).length;
    if (semData) problemas.push('Prazos: ' + semData + ' linha(s) com prazo escrito de um jeito que não é data.');
  }
  const pessoas = ss.getSheetByName('Pessoas');
  if (pessoas && pessoas.getLastRow() >= 2) {
    const vistos = {}, repetidas = {};
    pessoas.getRange(2, 1, pessoas.getLastRow() - 1, 1).getValues().forEach(function (r) {
      const m = String(r[0]).trim();
      if (!m) return;
      if (vistos[m]) repetidas[m] = true;
      vistos[m] = true;
    });
    if (Object.keys(repetidas).length) problemas.push('Pessoas: matrícula repetida (' + Object.keys(repetidas).join(', ') + ').');
  }

  // 6. Capacidade (limites do Google)
  try { medirCapacidade_().avisos.forEach(function (a) { problemas.push(a); }); } catch (x) { /* não impede o resto */ }

  escreverStatus_(problemas, cota, props.getProperty('ultimaHoraria'), props.getProperty('ultimaDiaria'));

  // Quem recebe: o e-mail da TI em Configurações e todos da Equipe com perfil TI ativo
  const destinosTI = [cfg.emailManutencao].concat(lerEquipeApp_().filter(function (p) { return p.ativo && p.perfil === 'TI'; })
    .map(function (p) { return p.email; })).filter(function (e, i, arr) { return emailValido_(e) && arr.indexOf(e) === i; });
  if (enviarAviso && problemas.length && destinosTI.length) {
    const hoje = chaveData_(agora);
    if (props.getProperty('saudeAvisoEm') !== hoje) {
      MailApp.sendEmail({
        to: destinosTI.join(','), name: 'Controle de Prazos',
        subject: '[TI] ' + problemas.length + ' ponto(s) de atenção no sistema',
        htmlBody: '<div style="font-family:Arial;font-size:14px"><p>O teste de saúde encontrou:</p><ul>' +
          problemas.map(function (p) { return '<li>' + p + '</li>'; }).join('') + '</ul>' +
          '<p><a href="' + ss.getUrl() + '">Abrir a planilha</a> (aba Manutenção)</p></div>'
      });
      props.setProperty('saudeAvisoEm', hoje);
    }
  }
  return problemas;
}

/** Mantém o quadro "Status do sistema" atualizado na aba Manutenção. */
function escreverStatus_(problemas, cota, ultimaHoraria, ultimaDiaria) {
  const aba = planilha_().getSheetByName('Manutenção');
  if (!aba) return;
  const fmt = function (iso) { return iso ? Utilities.formatDate(new Date(iso), fuso_(), 'dd/MM/yyyy HH:mm') : 'ainda não rodou'; };
  const inicio = 30, tamanho = 20;
  aba.getRange(inicio, 1, tamanho, 2).clearContent();
  const linhas = [
    ['Status do sistema (atualizado sozinho)', ''],
    ['Última verificação', Utilities.formatDate(new Date(), fuso_(), 'dd/MM/yyyy HH:mm')],
    ['Rotina de hora em hora rodou em', fmt(ultimaHoraria)],
    ['Rotina diária rodou em', fmt(ultimaDiaria)],
    ['E-mails que ainda podem sair hoje', cota === null ? '-' : String(cota)],
    [problemas.length ? 'Pontos de atenção (' + problemas.length + ')' : 'Nenhum problema encontrado', problemas.length ? 'Atenção' : 'OK']
  ];
  problemas.slice(0, tamanho - linhas.length).forEach(function (p) { linhas.push(['• ' + p, '']); });
  aba.getRange(inicio, 1, linhas.length, 2).setValues(linhas);
}

/* ================= AUXILIARES DOS FORMULÁRIOS ================= */

function abrirFormulario_(chave) {
  const props = PropertiesService.getScriptProperties();
  const id = props.getProperty(chave + 'Id') || (chave === 'formPedidos' ? props.getProperty('formPedidosId') : null);
  if (!id) return null;
  try { return FormApp.openById(id); } catch (e) { return null; }
}

/**
 * Liga o formulário a esta planilha, dá um nome fixo à aba de respostas e garante
 * um único gatilho de envio que processa os dois formulários.
 */
function ligarFormularioAPlanilha_(form, chave, nomeAba) {
  const ss = planilha_();
  const props = PropertiesService.getScriptProperties();
  const antes = {};
  ss.getSheets().forEach(function (a) { antes[a.getSheetId()] = true; });

  form.setDestination(FormApp.DestinationType.SPREADSHEET, ss.getId());
  SpreadsheetApp.flush();
  const nova = ss.getSheets().filter(function (a) { return !antes[a.getSheetId()]; })[0];
  if (nova) {
    nova.setName(nomeAba);
    props.setProperty(chave + 'Aba', String(nova.getSheetId()));
  }
  props.setProperty(chave + 'Id', form.getId());

  ScriptApp.getProjectTriggers().forEach(function (t) {
    if (['processarPedidos', 'processarFormularios'].indexOf(t.getHandlerFunction()) > -1) ScriptApp.deleteTrigger(t);
  });
  ScriptApp.newTrigger('processarFormularios').forSpreadsheet(ss).onFormSubmit().create();
}

function abaDoFormulario_(chave, nomePadrao) {
  const id = PropertiesService.getScriptProperties().getProperty(chave + 'Aba');
  const abas = planilha_().getSheets();
  for (let i = 0; i < abas.length; i++) {
    if (id && String(abas[i].getSheetId()) === id) return abas[i];
  }
  return planilha_().getSheetByName(nomePadrao);
}

function referenciasExistentes_(abaPrazos) {
  const existentes = {};
  if (abaPrazos.getLastRow() >= 2) {
    abaPrazos.getRange(2, COL.REFERENCIA, abaPrazos.getLastRow() - 1, 1).getValues()
      .forEach(function (r) { if (r[0]) existentes[String(r[0])] = true; });
  }
  return existentes;
}

/* ================= CÓPIA DE SEGURANÇA ================= */

/**
 * Salva a planilha inteira como .xlsx numa pasta do Drive e apaga as cópias mais
 * antigas, mantendo o número configurado. Roda sozinha toda segunda-feira.
 */
function fazerCopiaSeguranca_() {
  const cfg = lerConfig_();
  const ss = planilha_();
  const pastas = DriveApp.getFoldersByName(cfg.pastaCopias);
  const pasta = pastas.hasNext() ? pastas.next() : DriveApp.createFolder(cfg.pastaCopias);

  const url = 'https://docs.google.com/spreadsheets/d/' + ss.getId() + '/export?format=xlsx';
  const resposta = UrlFetchApp.fetch(url, { headers: { Authorization: 'Bearer ' + ScriptApp.getOAuthToken() } });
  const nome = ss.getName() + ' - cópia de ' + Utilities.formatDate(new Date(), fuso_(), 'yyyy-MM-dd HH-mm') + '.xlsx';
  pasta.createFile(resposta.getBlob().setName(nome));

  const copias = [];
  const arquivos = pasta.getFiles();
  while (arquivos.hasNext()) {
    const f = arquivos.next();
    if (f.getName().indexOf(ss.getName() + ' - cópia de ') === 0) copias.push(f);
  }
  copias.sort(function (a, b) { return b.getDateCreated() - a.getDateCreated(); });
  copias.slice(cfg.copiasManter).forEach(function (f) { f.setTrashed(true); });
  return nome;
}


/* ================= LEMBRETE DO CALENDÁRIO DE FERIADOS ================= */

/**
 * Em dezembro, se a aba Feriados ainda não tiver nenhuma data do ano seguinte,
 * avisa o coordenador por e-mail. Repete no máximo uma vez por semana até a aba
 * ser atualizada. Fora de dezembro, não faz nada.
 */
function verificarCalendarioFeriados_() {
  const hoje = new Date();
  const mes = Number(Utilities.formatDate(hoje, fuso_(), 'M'));
  if (mes !== 12) return;

  const proximoAno = Number(Utilities.formatDate(hoje, fuso_(), 'yyyy')) + 1;
  const feriados = lerFeriados_();
  const temProximoAno = Object.keys(feriados).some(function (k) { return k.indexOf(String(proximoAno)) === 0; });
  if (temProximoAno) return;

  const cfg = lerConfig_();
  if (!emailValido_(cfg.coordenador)) return;

  const props = PropertiesService.getScriptProperties();
  const chave = 'avisoFeriados_' + proximoAno;
  const ultimo = props.getProperty(chave);
  if (ultimo && diasAte_(ultimo) > -7) return; // já avisou nos últimos 7 dias

  const linkAba = planilha_().getUrl() + '#gid=' + planilha_().getSheetByName(ABA_FERIADOS).getSheetId();
  MailApp.sendEmail({
    to: cfg.coordenador,
    subject: '[Prazos] Atualize o calendário de feriados de ' + proximoAno,
    name: 'Controle de Prazos',
    htmlBody: '<div style="font-family:Arial;font-size:14px">' +
      '<p>A aba <b>Feriados</b> ainda não tem nenhuma data de ' + proximoAno + '.</p>' +
      '<p>Sem essas datas, os prazos em dias úteis de ' + proximoAno + ' vão contar feriados como dias normais.</p>' +
      '<p>O que incluir:</p><ul>' +
      '<li>Feriados nacionais (Lei 662/1949 e Lei 9.093/1995)</li>' +
      '<li>Feriados locais que a empresa segue</li>' +
      '<li>Folgas definidas pela empresa (Carnaval, emendas, recesso de fim de ano)</li></ul>' +
      '<p><a href="' + linkAba + '">Abrir a aba Feriados</a></p>' +
      '<p style="color:#666">Este lembrete se repete uma vez por semana até a aba ser atualizada.</p></div>'
  });
  props.setProperty(chave, chaveData_(hoje));
}

/* ================= HISTÓRICO: DATAS DE ENTRADA E CONCLUSÃO ================= */

/**
 * Roda sozinho a cada edição na planilha (não precisa de ativação):
 *  - linha nova digitada à mão: preenche "Recebido em" com a data de hoje;
 *  - Status mudou para Concluído: preenche "Concluído em" com a data de hoje;
 *  - Status saiu de Concluído: limpa "Concluído em".
 */
function onEdit(e) {
  if (!e || !e.range) return;
  try { registrarAlteracao_(e); } catch (x) { /* o histórico nunca impede a edição */ }
  const aba = e.range.getSheet();
  if (aba.getName() !== ABA_PRAZOS) return;

  const linhaIni = Math.max(e.range.getRow(), 2);
  const linhaFim = e.range.getLastRow();
  const colIni = e.range.getColumn();
  const colFim = e.range.getLastColumn();
  if (linhaFim < 2) return;

  const hoje = chaveData_(new Date());
  const mexeuStatus = colIni <= COL.STATUS && colFim >= COL.STATUS;
  const mexeuDados = colIni <= COL.RESPONSAVEL;

  for (let r = linhaIni; r <= linhaFim; r++) {
    const valores = aba.getRange(r, 1, 1, TOTAL_COLUNAS).getValues()[0];
    if (mexeuDados && valores[COL.TIPO - 1] !== '' && valores[COL.RECEBIDO - 1] === '') {
      aba.getRange(r, COL.RECEBIDO).setValue(hoje);
    }
    if (mexeuStatus) {
      const concluido = /conclu/i.test(String(valores[COL.STATUS - 1]));
      if (concluido && valores[COL.CONCLUIDO - 1] === '') aba.getRange(r, COL.CONCLUIDO).setValue(hoje);
      if (!concluido && valores[COL.CONCLUIDO - 1] !== '') aba.getRange(r, COL.CONCLUIDO).clearContent();
    }
  }
}

/* ================= 1. ENTRADA AUTOMÁTICA PELOS E-MAILS ================= */

function importarEmails_() {
  const cfg = lerConfig_();
  const regras = lerRegras_();
  const feriados = lerFeriados_();
  const marcador = obterMarcador_(MARCADOR_IMPORTADO);
  const aba = planilha_().getSheetByName(ABA_PRAZOS);

  const busca = '(' + cfg.filtroEmails + ') -label:' + MARCADOR_IMPORTADO.replace('/', '-') + ' newer_than:7d';
  const conversas = GmailApp.search(busca, 0, 30);
  let criadas = 0;

  conversas.forEach(function (conversa) {
    const msg = conversa.getMessages()[0];
    const assunto = msg.getSubject() || '(sem assunto)';
    const corpo = (msg.getPlainBody() || '').slice(0, 8000);
    const texto = assunto + '\n' + corpo;
    const recebido = msg.getDate();

    const regra = encontrarRegra_(regras, texto);
    const responsavel = regra && regra.responsavel ? regra.responsavel : cfg.responsavelPadrao;
    const prazo = regra && regra.diasUteis !== '' ? somarDiasUteis_(recebido, Number(regra.diasUteis), feriados) : '';

    const obs = [];
    if (prazo) obs.push('Prazo estimado pela regra "' + regra.palavra + '". Confira a data.');
    else obs.push('Prazo a definir.');
    if (!responsavel) obs.push('Sem responsável: aguardando triagem do coordenador.');

    const linha = proximaLinhaVazia_(aba);
    // Escreve só nas colunas digitáveis para não apagar as fórmulas de F, H e I.
    aba.getRange(linha, COL.TIPO, 1, 5).setValues([[
      regra ? regra.tipo : 'Demanda interna',
      extrairProcesso_(texto),
      nomeRemetente_(msg.getFrom()),
      assunto,
      responsavel || ''
    ]]);
    if (prazo) aba.getRange(linha, COL.PRAZO).setValue(prazo);
    aba.getRange(linha, COL.RECEBIDO).setValue(chaveData_(recebido));
    aba.getRange(linha, COL.STATUS, 1, 4).setValues([[
      'Pendente',
      regra && regra.prioridade ? regra.prioridade : 'Média',
      obs.join(' '),
      'Novo: aguardando resumo'
    ]]);
    aba.getRange(linha, COL.ORIGEM).setRichTextValue(
      SpreadsheetApp.newRichTextValue()
        .setText('E-mail de ' + formatar_(recebido))
        .setLinkUrl(conversa.getPermalink())
        .build()
    );
    const refEmail = 'EM|' + Utilities.getUuid();
    aba.getRange(linha, COL.REFERENCIA).setValue(refEmail);

    if (responsavel) avisarNovaDemanda_(responsavel, {
      tipo: regra ? regra.tipo : 'Demanda interna', processo: extrairProcesso_(texto),
      assunto: assunto, prazo: prazo ? formatar_(prazo) : 'a definir', link: conversa.getPermalink(), ref: refEmail
    });

    conversa.addLabel(marcador);
    criadas++;
  });

  return criadas;
}

function encontrarRegra_(regras, texto) {
  const alvo = normalizar_(texto);
  for (let i = 0; i < regras.length; i++) {
    if (regras[i].palavra && alvo.indexOf(normalizar_(regras[i].palavra)) > -1) return regras[i];
  }
  return null;
}

function extrairProcesso_(texto) {
  const padroes = [
    /\b\d{5}\.\d{6}\/\d{4}-\d{2}\b/,            // NUP federal: 00000.000000/0000-00
    /\b\d{4}\.\d{4}\/\d{7}-\d\b/,               // Processo: 0000.0000/0000000-0
    /\bprocesso[\s:nº°]*([\d.\-\/]{8,})/i
  ];
  for (let i = 0; i < padroes.length; i++) {
    const m = texto.match(padroes[i]);
    if (m) return (m[1] || m[0]).trim();
  }
  return '-';
}

function nomeRemetente_(de) {
  const m = String(de).match(/^\s*"?([^"<]+?)"?\s*</);
  return m ? m[1].trim() : String(de).trim();
}

function avisarNovaDemanda_(responsavel, d) {
  const email = emailDoResponsavel_(responsavel);
  if (!emailValido_(email)) return;
  MailApp.sendEmail({
    to: email,
    subject: '[Nova demanda] ' + d.tipo + ' - ' + d.assunto,
    name: 'Controle de Prazos',
    htmlBody: '<div style="font-family:Arial;font-size:14px">' +
      '<p>Olá, ' + responsavel + '.</p><p>Uma nova demanda foi atribuída a você:</p>' +
      '<table>' + linhaTabela_('Tipo', d.tipo) + linhaTabela_('Processo', d.processo) +
      linhaTabela_('Assunto', d.assunto) + linhaTabela_('Prazo', d.prazo) + '</table>' +
      botaoApp_(d.ref, 'Abrir a demanda no app') +
      (d.link && /mail\.google/.test(d.link) ? '<p><a href="' + d.link + '">Abrir o e-mail original</a></p>' : '') +
      (urlApp_() ? '' : linkPlanilha_()) + '</div>'
  });
}

/* ================= 2 e 3. COBRANÇA E ESCALONAMENTO ================= */

/**
 * - Alerta o responsável quando faltar o número de dias configurado.
 * - Avisa o atraso, se a opção estiver ligada.
 * - Marca para escalonamento as tarefas abertas perto do vencimento (vão para o resumo do coordenador).
 * Cada aviso sai uma vez por data de prazo. Se o prazo mudar, os avisos recomeçam.
 */
function verificarPrazos_() {
  const cfg = lerConfig_();
  const aba = planilha_().getSheetByName(ABA_PRAZOS);
  const ultima = aba.getLastRow();
  if (ultima < 2) return 0;

  const linhas = aba.getRange(2, 1, ultima - 1, TOTAL_COLUNAS).getValues();
  let enviados = 0;

  linhas.forEach(function (l, i) {
    const prazo = l[COL.PRAZO - 1];
    if (!(prazo instanceof Date) || encerrado_(l[COL.STATUS - 1])) return;
    // Chamado ainda sem responsável: quem atende a área já vê no painel de chamados
    if (String(l[COL.REFERENCIA - 1]).indexOf('TK|') === 0 && !String(l[COL.RESPONSAVEL - 1]).trim()) return;
    garantirReferencia_(aba, i + 2, l);

    const dias = diasAte_(prazo);
    const chave = 'p/ prazo ' + formatar_(prazo);
    let registro = String(l[COL.REGISTRO - 1] || '');
    const marcas = [];
    const item = montarItem_(l, dias);

    let tipo = null;
    if (dias >= 0 && dias <= cfg.dias && registro.indexOf('Alerta ' + chave) === -1) tipo = 'Alerta';
    else if (dias < 0 && cfg.avisarAtraso && registro.indexOf('Atraso ' + chave) === -1) tipo = 'Atraso';

    if (tipo) {
      const destino = definirDestinatarios_(item.email, cfg.copiarCoordenador ? cfg.coordenador : '', cfg.coordenador);
      if (destino) {
        MailApp.sendEmail({
          to: destino.para, cc: destino.copia, subject: assunto_(item, tipo),
          htmlBody: corpoAlerta_(item, tipo), name: 'Controle de Prazos'
        });
        marcas.push(tipo + ' ' + chave + ' (enviado ' + formatar_(new Date()) + ')');
        enviados++;
      }
    }

    if (dias <= cfg.escalar && registro.indexOf('Escalar ' + chave) === -1 && registro.indexOf('Escalado ' + chave) === -1) {
      marcas.push('Escalar ' + chave);
    }

    if (marcas.length) {
      registro = registro ? registro + ' | ' + marcas.join(' | ') : marcas.join(' | ');
      aba.getRange(i + 2, COL.REGISTRO).setValue(registro);
    }
  });

  return enviados;
}

/**
 * Um único e-mail por dia ao coordenador, só com o que precisa dele:
 *  - tarefas abertas que vencem em breve ou estão atrasadas (escalonadas);
 *  - demandas novas sem responsável;
 *  - demandas novas com prazo estimado, para ele conferir.
 * Se não houver nada, nenhum e-mail é enviado.
 */
function enviarResumoCoordenador_() {
  const cfg = lerConfig_();
  if (!emailValido_(cfg.coordenador)) return;

  const aba = planilha_().getSheetByName(ABA_PRAZOS);
  const ultima = aba.getLastRow();
  if (ultima < 2) return;

  const linhas = aba.getRange(2, 1, ultima - 1, TOTAL_COLUNAS).getValues();
  const escalados = [], semResponsavel = [], novos = [];

  linhas.forEach(function (l, i) {
    const registro = String(l[COL.REGISTRO - 1] || '');
    const prazo = l[COL.PRAZO - 1];
    const dias = prazo instanceof Date ? diasAte_(prazo) : null;
    if (registro.indexOf('Escalar p/ prazo') > -1 || registro.indexOf('Novo: aguardando resumo') > -1) garantirReferencia_(aba, i + 2, l);
    const item = montarItem_(l, dias);
    item.linha = i + 2;
    let novoRegistro = registro;

    if (registro.indexOf('Escalar p/ prazo') > -1) {
      if (!encerrado_(l[COL.STATUS - 1])) escalados.push(item);
      novoRegistro = novoRegistro.replace(/Escalar p\/ prazo/g, 'Escalado p/ prazo');
    }
    if (registro.indexOf('Novo: aguardando resumo') > -1) {
      if (!l[COL.RESPONSAVEL - 1]) semResponsavel.push(item); else novos.push(item);
      novoRegistro = novoRegistro.replace('Novo: aguardando resumo', 'Novo (no resumo de ' + formatar_(new Date()) + ')');
    }
    if (novoRegistro !== registro) aba.getRange(i + 2, COL.REGISTRO).setValue(novoRegistro);
  });

  if (!escalados.length && !semResponsavel.length && !novos.length) return;

  escalados.sort(function (a, b) { return a.dias - b.dias; });
  let html = '<div style="font-family:Arial;font-size:14px">' +
    '<h2 style="margin-bottom:4px">O que precisa da sua atenção hoje</h2>' +
    '<p style="color:#666;margin-top:0">' + formatar_(new Date()) + '</p>';

  if (escalados.length) html += secao_('Vencendo ou atrasados e ainda em aberto', '#CC0000', escalados, true);
  if (semResponsavel.length) html += secao_('Demandas novas sem responsável (defina quem faz)', '#B7791F', semResponsavel, false);
  if (novos.length) html += secao_('Demandas novas já distribuídas (confira o prazo)', '#1F3864', novos, false);

  html += (urlApp_() ? '<p><a href="' + urlApp_() + '">Abrir o painel no app</a></p>' : '') + linkPlanilha_() + '</div>';

  const total = escalados.length + semResponsavel.length + novos.length;
  MailApp.sendEmail({
    to: cfg.coordenador,
    subject: '[Prazos] ' + total + (total === 1 ? ' item precisa' : ' itens precisam') + ' da sua atenção hoje',
    htmlBody: html, name: 'Controle de Prazos'
  });
}

function secao_(titulo, cor, itens, mostrarDias) {
  let h = '<h3 style="color:' + cor + ';margin-bottom:6px">' + titulo + ' (' + itens.length + ')</h3>' +
    '<table cellpadding="6" style="border-collapse:collapse;font-size:13px">' +
    '<tr style="background:#F3F3F3"><th align="left">Prazo</th>' + (mostrarDias ? '<th align="left">Situação</th>' : '') +
    '<th align="left">Processo</th><th align="left">O que fazer</th><th align="left">Responsável</th></tr>';
  itens.forEach(function (it) {
    h += '<tr style="border-bottom:1px solid #ddd"><td>' + it.prazo + '</td>' +
      (mostrarDias ? '<td>' + textoDias_(it.dias) + '</td>' : '') +
      '<td>' + it.processo + '</td><td>' + (linkDemandaApp_(it.ref) ? '<a href="' + linkDemandaApp_(it.ref) + '">' + it.tarefa + '</a>' : it.tarefa) +
      '</td><td>' + it.responsavel + '</td></tr>';
  });
  return h + '</table>';
}

/* ================= LEITURA DAS ABAS ================= */

function lerConfig_() {
  const v = planilha_().getSheetByName(ABA_CONFIG).getRange('B2:B21').getValues()
    .map(function (r) { return r[0]; });
  const sim = function (x) { return /^s/i.test(String(x).trim()); };
  const num = function (x, padrao) { return (x === '' || isNaN(Number(x))) ? padrao : Number(x); };
  const hora = num(v[4], 7);
  return {
    coordenador: String(v[0] || '').trim(),
    dias: num(v[1], 3),
    avisarAtraso: sim(v[2]),
    resumoDiario: sim(v[3]),
    hora: (hora >= 0 && hora <= 23) ? hora : 7,
    copiarCoordenador: sim(v[5]),
    escalar: num(v[6], 1),
    importarEmails_: sim(v[7]),
    filtroEmails: String(v[8] || 'label:Prazos').trim(),
    responsavelPadrao: String(v[9] || '').trim(),
    responsavelRH: String(v[10] || '').trim(),
    antecedenciaRH: num(v[11], 60),
    experienciaPrimeiro: num(v[12], 45) || 45,
    experienciaTotal: num(v[13], 90) || 90,
    antecedenciaFerias: 120,
    copiasManter: num(v[14], 8) || 8,
    pastaCopias: String(v[15] || 'Backups - Controle de Prazos').trim(),
    relatorioMensal: v[16] === '' ? true : sim(v[16]),
    emailsRelatorio: String(v[17] || '').split(/[,;\s]+/).filter(emailValido_),
    emailManutencao: String(v[18] || '').trim(),
    urlApp: String(v[19] || '').trim()
  };
}

function lerRegras_() {
  const aba = planilha_().getSheetByName(ABA_REGRAS);
  if (!aba || aba.getLastRow() < 2) return [];
  return aba.getRange(2, 1, aba.getLastRow() - 1, 5).getValues()
    .filter(function (r) { return String(r[0]).trim() !== ''; })
    .map(function (r) {
      return { palavra: String(r[0]).trim(), tipo: r[1] || 'Demanda interna', responsavel: String(r[2] || '').trim(),
               diasUteis: r[3] === '' ? '' : Number(r[3]), prioridade: r[4] || 'Média' };
    });
}

function lerFeriados_() {
  const aba = planilha_().getSheetByName(ABA_FERIADOS);
  const set = {};
  if (!aba || aba.getLastRow() < 2) return set;
  aba.getRange(2, 1, aba.getLastRow() - 1, 1).getValues().forEach(function (r) {
    if (r[0] instanceof Date) set[chaveData_(r[0])] = true;
  });
  return set;
}

function emailDoResponsavel_(nome) {
  const aba = planilha_().getSheetByName('Equipe');
  if (aba.getLastRow() < 2) return '';
  const lista = aba.getRange(2, 1, aba.getLastRow() - 1, 2).getValues();
  for (let i = 0; i < lista.length; i++) {
    if (String(lista[i][0]).trim().toLowerCase() === String(nome).trim().toLowerCase()) return String(lista[i][1]).trim();
  }
  return '';
}

/* ================= AUXILIARES ================= */

function planilha_() { return SpreadsheetApp.getActive(); }

function proximaLinhaVazia_(aba) {
  const valores = aba.getRange('A:A').getValues();
  for (let i = valores.length - 1; i >= 0; i--) {
    if (String(valores[i][0]).trim() !== '') return i + 2;
  }
  return 2;
}

function obterMarcador_(nome) {
  return GmailApp.getUserLabelByName(nome) || GmailApp.createLabel(nome);
}

function montarItem_(l, dias) {
  const prazo = l[COL.PRAZO - 1];
  return {
    tipo: l[COL.TIPO - 1] || '-', processo: l[COL.PROCESSO - 1] || '-', orgao: l[COL.ORGAO - 1] || '-',
    tarefa: l[COL.TAREFA - 1] || '-', responsavel: l[COL.RESPONSAVEL - 1] || 'Sem responsável',
    email: String(l[COL.EMAIL - 1] || '').trim(),
    prazo: prazo instanceof Date ? formatar_(prazo) : 'a definir',
    status: l[COL.STATUS - 1] || 'Pendente', prioridade: l[COL.PRIORIDADE - 1] || '-',
    obs: l[COL.OBS - 1] || '', dias: dias, ref: String(l[COL.REFERENCIA - 1] || '')
  };
}

/** Responsável recebe; coordenador em cópia (se configurado). Sem responsável, vai ao coordenador. */
function definirDestinatarios_(emailResp, emailCopia, emailCoord) {
  const resp = emailValido_(emailResp) ? emailResp : '';
  const copia = emailValido_(emailCopia) ? emailCopia : '';
  if (resp) return { para: resp, copia: (copia && copia.toLowerCase() !== resp.toLowerCase()) ? copia : '' };
  if (emailValido_(emailCoord)) return { para: emailCoord, copia: '' };
  return null;
}

function assunto_(it, tipo) {
  if (tipo === 'Atraso') return '[ATRASADO] ' + it.tipo + ' - ' + it.processo + ' (venceu em ' + it.prazo + ')';
  const quando = it.dias === 0 ? 'Vence HOJE' : 'Vence em ' + it.dias + (it.dias === 1 ? ' dia' : ' dias');
  return '[' + quando + '] ' + it.tipo + ' - ' + it.processo;
}

function corpoAlerta_(it, tipo) {
  const cor = tipo === 'Atraso' ? '#CC0000' : '#B7791F';
  const chamada = tipo === 'Atraso'
    ? 'O prazo abaixo venceu e ainda não foi marcado como concluído.'
    : 'O prazo abaixo está próximo: ' + textoDias_(it.dias).toLowerCase() + '.';
  return '<div style="font-family:Arial;font-size:14px"><p>Olá, ' + it.responsavel + '.</p>' +
    '<p style="color:' + cor + '"><b>' + chamada + '</b></p><table>' +
    linhaTabela_('Tipo', it.tipo) + linhaTabela_('Processo / Contrato', it.processo) +
    linhaTabela_('Cliente / Setor', it.orgao) + linhaTabela_('O que precisa ser feito', it.tarefa) +
    linhaTabela_('Prazo', it.prazo) + linhaTabela_('Prioridade', it.prioridade) +
    linhaTabela_('Status atual', it.status) + (it.obs ? linhaTabela_('Observações', it.obs) : '') +
    '</table>' + botaoApp_(it.ref, 'Abrir a demanda no app') +
    '<p>Quando concluir, marque como <b>Concluído</b>' + (urlApp_() ? ' no app' : ' na planilha') + ' para parar os avisos.</p>' +
    (urlApp_() ? '' : linkPlanilha_()) + '</div>';
}

function linhaTabela_(rotulo, valor) {
  return '<tr><td style="color:#555;padding:4px 12px 4px 0"><b>' + rotulo + '</b></td><td>' + valor + '</td></tr>';
}

/* ---------- links para o app web ---------- */

/** Link do app: o da aba Configurações (linha 21) ou, se vazio, o da implantação atual. */
function urlApp_() {
  if (urlApp_.cache !== undefined) return urlApp_.cache;
  let url = '';
  try { url = lerConfig_().urlApp; } catch (e) { url = ''; }
  if (!/^https:\/\/script\.google\.com\/.*\/exec$/.test(url)) {
    try { url = ScriptApp.getService().getUrl() || ''; } catch (e) { url = ''; }
    if (!/\/exec$/.test(url)) url = '';
  }
  urlApp_.cache = url;
  return url;
}

/** Código curto e estável de uma demanda (vem da coluna Referência, sem expor e-mails no link). */
function idPublico_(ref) {
  if (!ref) return '';
  const bytes = Utilities.computeDigest(Utilities.DigestAlgorithm.MD5, String(ref), Utilities.Charset.UTF_8);
  return bytes.slice(0, 6).map(function (b) { return ('0' + (b & 0xff).toString(16)).slice(-2); }).join('');
}

function linkDemandaApp_(ref) {
  const url = urlApp_();
  return url && ref ? url + '?d=' + idPublico_(ref) : '';
}

function botaoApp_(ref, texto) {
  const link = linkDemandaApp_(ref) || urlApp_();
  if (!link) return '';
  return '<p><a href="' + link + '" style="display:inline-block;background:#1F3864;color:#fff;padding:10px 18px;' +
    'border-radius:6px;text-decoration:none;font-weight:bold">' + texto + '</a></p>';
}

/** Toda demanda precisa de uma referência para ter link, comentários e anexos. */
function garantirReferencia_(aba, linha, valores) {
  const atual = String(valores[COL.REFERENCIA - 1] || '');
  if (atual) return atual;
  const ref = 'ID|' + Utilities.getUuid();
  aba.getRange(linha, COL.REFERENCIA).setValue(ref);
  valores[COL.REFERENCIA - 1] = ref;
  return ref;
}

function linkPlanilha_() {
  return '<p><a href="' + planilha_().getUrl() + '">Abrir a planilha de prazos</a></p>';
}

function textoDias_(d) {
  if (d === null || d === undefined) return 'Sem prazo';
  if (d < 0) return 'Atrasado há ' + Math.abs(d) + (d === -1 ? ' dia' : ' dias');
  if (d === 0) return 'Vence hoje';
  return 'Faltam ' + d + (d === 1 ? ' dia' : ' dias');
}

function fuso_() { return planilha_().getSpreadsheetTimeZone(); }
function chaveData_(d) { return Utilities.formatDate(new Date(d), fuso_(), 'yyyy-MM-dd'); }
function formatar_(d) { return Utilities.formatDate(new Date(d), fuso_(), 'dd/MM/yyyy'); }

function diasAte_(data) {
  return Math.round((Date.parse(chaveData_(data)) - Date.parse(chaveData_(new Date()))) / 86400000);
}

/** Soma dias úteis (pula sábado, domingo e as datas da aba Feriados). */
function somarDiasUteis_(inicio, n, feriados) {
  const p = chaveData_(inicio).split('-');
  const d = new Date(Number(p[0]), Number(p[1]) - 1, Number(p[2]), 12);
  let contados = 0;
  while (contados < n) {
    d.setDate(d.getDate() + 1);
    const dia = d.getDay();
    if (dia !== 0 && dia !== 6 && !feriados[chaveData_(d)]) contados++;
  }
  return d;
}

function normalizar_(s) {
  return String(s).normalize('NFD').replace(/[̀-ͯ]/g, '').toLowerCase();
}

function encerrado_(status) { return /conclu|cancel/i.test(String(status)); }

function emailValido_(e) { return /^[^\s@]+@[^\s@]+\.[^\s@]+$/.test(String(e || '').trim()); }

/* ================= PONTOS DE ENTRADA PROTEGIDOS ================= */
/*
 * O app web aceita qualquer visitante (a tela de login é do próprio app), e o Apps Script deixa
 * a página chamar qualquer função sem _ no fim. Por isso, as funções do menu e dos gatilhos
 * são só portas de entrada: as do menu exigem a planilha aberta, e as dos gatilhos exigem um
 * gatilho de verdade deste projeto. O trabalho fica nas funções com _ no fim.
 */

/** Só passa quando chamada pelo menu da planilha (no app web e nos gatilhos não existe getUi). */
function exigirPlanilha_() { SpreadsheetApp.getUi(); }

/** Só passa quando é um gatilho instalado deste projeto (ou, se não for, pelo menu da planilha). */
function exigirGatilhoOuPlanilha_(e) {
  const id = e && e.triggerUid ? String(e.triggerUid) : '';
  if (id && ScriptApp.getProjectTriggers().some(function (t) { return t.getUniqueId() === id; })) return;
  exigirPlanilha_();
}

function ativarAutomacao() { exigirPlanilha_(); return ativarAutomacao_(); }
function importarEmails() { exigirPlanilha_(); return importarEmails_(); }
function verificarPrazos() { exigirPlanilha_(); return verificarPrazos_(); }
function enviarResumoCoordenador() { exigirPlanilha_(); return enviarResumoCoordenador_(); }
function gerarPrazosPessoal() { exigirPlanilha_(); return gerarPrazosPessoal_(); }
function criarFormularioPedidos() { exigirPlanilha_(); return criarFormularioPedidos_(); }
function criarFormularioEquipe() { exigirPlanilha_(); return criarFormularioEquipe_(); }
function fazerCopiaSeguranca() { exigirPlanilha_(); return fazerCopiaSeguranca_(); }
function gerarTarefasRecorrentes() { exigirPlanilha_(); return gerarTarefasRecorrentes_(); }
function enviarRelatorioMensalAgora() { exigirPlanilha_(); return enviarRelatorioMensalAgora_(); }
function verificarSaudeAgora() { exigirPlanilha_(); return verificarSaudeAgora_(); }
function desativarAutomacao() { exigirPlanilha_(); return desativarAutomacao_(); }
function rotinaHoraria(e) { exigirGatilhoOuPlanilha_(e); return rotinaHoraria_(e); }
function rotinaDiaria(e) { exigirGatilhoOuPlanilha_(e); return rotinaDiaria_(e); }
function processarFormularios(e) { exigirGatilhoOuPlanilha_(e); return processarFormularios_(e); }
function processarPedidos(e) { exigirGatilhoOuPlanilha_(e); return processarPedidos_(e); }

/** Menu: arquiva agora as demandas encerradas do ano anterior. */
function arquivarAnoAnterior() {
  exigirPlanilha_();
  const ui = SpreadsheetApp.getUi();
  const ano = Number(Utilities.formatDate(new Date(), fuso_(), 'yyyy')) - 1;
  const qtd = linhasParaArquivar_(ano).linhas.length;
  if (!qtd) { ui.alert('Não há demandas encerradas de ' + ano + ' (ou antes) para arquivar.'); return; }
  if (ui.alert('Arquivar ' + qtd + ' demanda(s) encerrada(s) até ' + ano + '?\n\nElas saem da aba Prazos e vão para a planilha "Arquivo ' + ano +
    '" (pasta Arquivo - Controle de Prazos), junto com os comentários e o histórico. Antes, é feita uma cópia de segurança.', ui.ButtonSet.YES_NO) !== ui.Button.YES) return;
  const r = arquivarAte_(ano, Session.getActiveUser().getEmail() || 'menu da planilha');
  ui.alert('Pronto: ' + r.demandas + ' demanda(s), ' + r.comentarios + ' comentário(s) e ' + r.historico + ' registro(s) de histórico arquivados.\n\n' + r.link);
}
