/**
 * APP WEB - telas para a equipe, o coordenador e o RH.
 *
 * Quem entra e o que vê (o perfil vem da coluna "Perfil no app" da aba Equipe):
 *  - Equipe:      Minhas demandas (só as próprias) e registrar demanda nova.
 *  - Coordenador: Painel com tudo o que precisa dele, pode redistribuir e mudar prazos.
 *                 O e-mail do coordenador da aba Configurações também vira Coordenador.
 *  - RH:          Pessoas, afastamentos e prazos de pessoal.
 *  - Manutenção:  vê tudo e pode "ver como" outro perfil para testar.
 *
 * Toda regra de acesso é conferida aqui no servidor, nunca só na tela.
 * Edições feitas pelo app não disparam o onEdit, então este arquivo grava sozinho
 * as datas Recebido em / Concluído em e o Histórico de alterações.
 */

const PERFIS_APP = ['Equipe', 'RH', 'Coordenador', 'Manutenção'];
const STATUS_APP = ['Pendente', 'Em andamento', 'Concluído', 'Cancelado'];
const PRIORIDADES_APP = ['Alta', 'Média', 'Baixa'];
const VINCULOS_APP = ['CLT', 'Estagiário', 'Aprendiz', 'Temporário', 'PJ / Prestador', 'Terceirizado'];
const TIPOS_AFAST_APP = ['Atestado médico (até 15 dias)', 'Afastamento pelo INSS', 'Acidente de trabalho',
  'Licença-maternidade', 'Licença-paternidade', 'Licença não remunerada', 'Outro'];

/* ================= ENTRADA ================= */

function doGet() {
  return HtmlService.createTemplateFromFile('Index').evaluate()
    .setTitle('Controle de Prazos')
    .addMetaTag('viewport', 'width=device-width, initial-scale=1');
}

/** Usado pelo Index.html para juntar os arquivos de estilo e de script. */
function incluir_(nome) { return HtmlService.createHtmlOutputFromFile(nome).getContent(); }

/** Menu da planilha: mostra o link do app. */
function abrirAppWeb() {
  const url = ScriptApp.getService().getUrl();
  const html = url
    ? '<p style="font-family:Arial">Link do app:</p><p style="font-family:Arial"><a href="' + url + '" target="_blank">' + url + '</a></p>'
    : '<p style="font-family:Arial">O app ainda não foi publicado. Veja o passo "Publicar o app" no README do GitHub.</p>';
  SpreadsheetApp.getUi().showModalDialog(HtmlService.createHtmlOutput(html).setWidth(520).setHeight(140), 'App web');
}

/* ================= QUEM ESTÁ USANDO ================= */

function lerEquipeApp_() {
  const aba = planilha_().getSheetByName('Equipe');
  if (!aba || aba.getLastRow() < 2) return [];
  return aba.getRange(2, 1, aba.getLastRow() - 1, 4).getValues()
    .filter(function (r) { return String(r[0]).trim(); })
    .map(function (r) {
      const perfil = String(r[3] || '').trim();
      return { nome: String(r[0]).trim(), email: String(r[1] || '').trim().toLowerCase(),
               perfil: PERFIS_APP.indexOf(perfil) > -1 ? perfil : 'Equipe' };
    });
}

/**
 * Descobre quem está usando o app e com qual perfil.
 * `simular` ({perfil, nome}) só é aceito para quem é Manutenção.
 */
function usuarioApp_(simular) {
  const email = String(Session.getActiveUser().getEmail() || '').trim().toLowerCase();
  if (!email) throw new Error('Não consegui identificar sua conta Google. Entre com o e-mail da empresa.');
  const cfg = lerConfig_();
  const equipe = lerEquipeApp_();
  const meu = equipe.filter(function (p) { return p.email === email; })[0];

  let perfil = meu ? meu.perfil : '';
  if (email === String(cfg.coordenador).toLowerCase() && perfil !== 'Manutenção') perfil = 'Coordenador';
  if (email === String(cfg.emailManutencao).toLowerCase()) perfil = 'Manutenção';
  if (!perfil) throw new Error('Seu e-mail (' + email + ') ainda não tem acesso. Peça ao coordenador para incluí-lo na aba Equipe.');

  const u = { email: email, nome: meu ? meu.nome : '', perfil: perfil, perfilReal: perfil, simulando: false };
  if (simular && perfil === 'Manutenção' && PERFIS_APP.indexOf(simular.perfil) > -1) {
    u.perfil = simular.perfil;
    if (simular.nome) u.nome = String(simular.nome);
    u.simulando = true;
  }
  return u;
}

function pode_(u, acao) {
  const p = u.perfil;
  const regras = {
    painel: ['Coordenador', 'Manutenção'],
    rh: ['RH', 'Manutenção'],
    editarQualquerPrazo: ['Coordenador', 'Manutenção']
  };
  return (regras[acao] || []).indexOf(p) > -1;
}

function exigir_(u, acao) {
  if (!pode_(u, acao)) throw new Error('Seu perfil (' + u.perfil + ') não tem acesso a esta parte do app.');
}

/* ================= CONTEXTO INICIAL ================= */

function appContexto(simular) {
  const u = usuarioApp_(simular);
  const abas = [];
  if (u.nome) abas.push('minhas');
  if (pode_(u, 'painel')) abas.push('painel');
  if (pode_(u, 'rh')) abas.push('rh');
  return {
    usuario: u,
    abas: abas,
    equipe: u.perfilReal === 'Manutenção' ? lerEquipeApp_().map(function (p) { return p.nome; }) : [],
    listas: {
      tipos: TIPOS_DEMANDA, status: STATUS_APP, prioridades: PRIORIDADES_APP,
      responsaveis: lerEquipeApp_().map(function (p) { return p.nome; }),
      vinculos: VINCULOS_APP, tiposAfastamento: TIPOS_AFAST_APP
    },
    linkPlanilha: (u.perfilReal === 'Manutenção' || u.perfilReal === 'Coordenador') ? planilha_().getUrl() : ''
  };
}

/* ================= LEITURA DOS PRAZOS ================= */

function lerPrazosApp_() {
  const aba = planilha_().getSheetByName(ABA_PRAZOS);
  const ultima = aba.getLastRow();
  if (ultima < 2) return [];
  const v = aba.getRange(2, 1, ultima - 1, TOTAL_COLUNAS).getValues();
  const lista = [];
  v.forEach(function (l, i) {
    if (!String(l[COL.TAREFA - 1]).trim() && !String(l[COL.TIPO - 1]).trim()) return;
    lista.push(itemApp_(l, i + 2));
  });
  return lista;
}

function itemApp_(l, linha) {
  const prazo = l[COL.PRAZO - 1];
  const dias = l[COL.DIAS - 1];
  const recebido = l[COL.RECEBIDO - 1];
  const concluido = l[COL.CONCLUIDO - 1];
  return {
    linha: linha,
    tipo: String(l[COL.TIPO - 1] || ''),
    processo: String(l[COL.PROCESSO - 1] || ''),
    orgao: String(l[COL.ORGAO - 1] || ''),
    tarefa: String(l[COL.TAREFA - 1] || ''),
    responsavel: String(l[COL.RESPONSAVEL - 1] || ''),
    prazo: prazo instanceof Date ? chaveData_(prazo) : '',
    prazoTexto: prazo instanceof Date ? formatar_(prazo) : 'A definir',
    dias: (dias === '' || isNaN(Number(dias))) ? null : Number(dias),
    situacao: String(l[COL.SITUACAO - 1] || ''),
    status: String(l[COL.STATUS - 1] || 'Pendente'),
    prioridade: String(l[COL.PRIORIDADE - 1] || ''),
    obs: String(l[COL.OBS - 1] || ''),
    origem: String(l[COL.ORIGEM - 1] || ''),
    recebido: recebido instanceof Date ? chaveData_(recebido) : '',
    concluido: concluido instanceof Date ? chaveData_(concluido) : '',
    aberto: !encerrado_(l[COL.STATUS - 1])
  };
}

function porPrazo_(a, b) {
  const da = a.dias === null ? 99999 : a.dias;
  const db = b.dias === null ? 99999 : b.dias;
  return da - db;
}

/* ================= MINHAS DEMANDAS ================= */

function appMinhasDemandas(simular) {
  const u = usuarioApp_(simular);
  if (!u.nome) throw new Error('Seu e-mail não está na aba Equipe, então não há demandas no seu nome.');
  const nome = u.nome.toLowerCase();
  const hoje = chaveData_(new Date());
  const limite = chaveData_(somarDias_(new Date(), -30));
  const minhas = lerPrazosApp_().filter(function (it) { return it.responsavel.toLowerCase() === nome; });
  return {
    abertas: minhas.filter(function (it) { return it.aberto; }).sort(porPrazo_),
    concluidas: minhas.filter(function (it) { return !it.aberto && it.concluido && it.concluido >= limite && it.concluido <= hoje; })
      .sort(function (a, b) { return a.concluido < b.concluido ? 1 : -1; })
  };
}

/* ================= PAINEL DO COORDENADOR ================= */

function appPainel(simular) {
  const u = usuarioApp_(simular);
  exigir_(u, 'painel');
  const itens = lerPrazosApp_();
  const abertos = itens.filter(function (it) { return it.aberto; });
  const mes = chaveData_(new Date()).slice(0, 7);
  const concluidosMes = itens.filter(function (it) { return it.concluido && it.concluido.slice(0, 7) === mes; });
  const comPrazo = concluidosMes.filter(function (it) { return it.prazo; });
  const noPrazo = comPrazo.filter(function (it) { return it.concluido <= it.prazo; });

  const contar = function (f) { return abertos.filter(f).length; };
  const kpis = {
    abertos: abertos.length,
    atrasados: contar(function (it) { return it.situacao === 'Atrasado'; }),
    vencendo: contar(function (it) { return it.situacao === 'Vence em breve'; }),
    aDefinir: contar(function (it) { return !it.prazo; }),
    semResponsavel: contar(function (it) { return !it.responsavel; }),
    concluidosMes: concluidosMes.length,
    percentualNoPrazo: comPrazo.length ? Math.round(100 * noPrazo.length / comPrazo.length) : null
  };

  const atencao = abertos.filter(function (it) {
    return it.situacao === 'Atrasado' || it.situacao === 'Vence em breve' || !it.prazo || !it.responsavel;
  }).sort(porPrazo_);

  const carga = {};
  abertos.forEach(function (it) {
    const r = it.responsavel || 'Sem responsável';
    if (!carga[r]) carga[r] = { responsavel: r, abertos: 0, atrasados: 0 };
    carga[r].abertos++;
    if (it.situacao === 'Atrasado') carga[r].atrasados++;
  });

  return {
    kpis: kpis,
    atencao: atencao,
    todos: abertos.sort(porPrazo_),
    carga: Object.keys(carga).map(function (k) { return carga[k]; })
      .sort(function (a, b) { return b.abertos - a.abertos; })
  };
}

/* ================= ALTERAR UMA DEMANDA ================= */

/**
 * mudancas: { status, obs, prazo ('yyyy-mm-dd' ou ''), responsavel, prioridade }
 * `tarefaConferida` evita gravar na linha errada se a planilha mudou depois que a tela abriu.
 */
function appAtualizarDemanda(simular, linha, tarefaConferida, mudancas) {
  const u = usuarioApp_(simular);
  const trava = LockService.getDocumentLock();
  trava.waitLock(20000);
  try {
    const aba = planilha_().getSheetByName(ABA_PRAZOS);
    linha = Number(linha);
    if (!(linha >= 2 && linha <= aba.getLastRow())) throw new Error('Demanda não encontrada. Atualize a tela.');
    const l = aba.getRange(linha, 1, 1, TOTAL_COLUNAS).getValues()[0];
    const atual = itemApp_(l, linha);
    if (atual.tarefa !== String(tarefaConferida)) throw new Error('Esta demanda mudou na planilha. Atualize a tela e tente de novo.');

    const dono = u.nome && atual.responsavel.toLowerCase() === u.nome.toLowerCase();
    const geral = pode_(u, 'editarQualquerPrazo') || (u.perfil === 'RH' && atual.tipo === TIPO_PESSOAL);
    if (!dono && !geral) throw new Error('Você só pode alterar as demandas que estão no seu nome.');

    const onde = 'Linha ' + linha + ' - ' + atual.tarefa.slice(0, 60);
    const hoje = chaveData_(new Date());
    const m = mudancas || {};
    if (m.prioridade === '') delete m.prioridade;

    if (m.status !== undefined && m.status !== atual.status) {
      if (STATUS_APP.indexOf(m.status) === -1) throw new Error('Status inválido.');
      aba.getRange(linha, COL.STATUS).setValue(m.status);
      historicoApp_('Prazos', onde, 'Status', atual.status, m.status, u);
      const concluido = /conclu/i.test(m.status);
      if (concluido && !atual.concluido) aba.getRange(linha, COL.CONCLUIDO).setValue(hoje);
      if (!concluido && atual.concluido) aba.getRange(linha, COL.CONCLUIDO).clearContent();
    }
    if (m.obs !== undefined && String(m.obs).trim() && String(m.obs).trim() !== atual.obs) {
      const nova = String(m.obs).trim();
      aba.getRange(linha, COL.OBS).setValue(nova);
      historicoApp_('Prazos', onde, 'Observações', atual.obs, nova, u);
    }

    // Prazo, responsável e prioridade: só quem pode mexer em qualquer demanda (coordenador, RH nos prazos de pessoal)
    const querMudarGestao = (m.prazo !== undefined && m.prazo !== atual.prazo) ||
      (m.responsavel !== undefined && m.responsavel !== atual.responsavel) ||
      (m.prioridade !== undefined && m.prioridade !== atual.prioridade);
    if (querMudarGestao && !geral) throw new Error('Só o coordenador pode mudar prazo, responsável ou prioridade.');

    if (m.prazo !== undefined && m.prazo !== atual.prazo) {
      if (m.prazo && !/^\d{4}-\d{2}-\d{2}$/.test(m.prazo)) throw new Error('Data de prazo inválida.');
      if (m.prazo) aba.getRange(linha, COL.PRAZO).setValue(m.prazo); else aba.getRange(linha, COL.PRAZO).clearContent();
      historicoApp_('Prazos', onde, 'Prazo', atual.prazoTexto, m.prazo ? formatar_(dataDeTexto_(m.prazo)) : 'A definir', u);
    }
    if (m.prioridade !== undefined && m.prioridade !== atual.prioridade) {
      if (PRIORIDADES_APP.indexOf(m.prioridade) === -1) throw new Error('Prioridade inválida.');
      aba.getRange(linha, COL.PRIORIDADE).setValue(m.prioridade);
      historicoApp_('Prazos', onde, 'Prioridade', atual.prioridade, m.prioridade, u);
    }
    if (m.responsavel !== undefined && m.responsavel !== atual.responsavel) {
      const nomes = lerEquipeApp_().map(function (p) { return p.nome; });
      if (m.responsavel && nomes.indexOf(m.responsavel) === -1) throw new Error('Responsável precisa estar na aba Equipe.');
      aba.getRange(linha, COL.RESPONSAVEL).setValue(m.responsavel);
      historicoApp_('Prazos', onde, 'Responsável', atual.responsavel, m.responsavel, u);
      if (m.responsavel) avisarNovaDemanda_(m.responsavel, {
        tipo: atual.tipo || '-', processo: atual.processo || '-', assunto: atual.tarefa,
        prazo: m.prazo ? formatar_(dataDeTexto_(m.prazo)) : atual.prazoTexto, link: linkApp_() });
    }
    SpreadsheetApp.flush();
    return itemApp_(aba.getRange(linha, 1, 1, TOTAL_COLUNAS).getValues()[0], linha);
  } finally {
    trava.releaseLock();
  }
}

/* ================= NOVA DEMANDA ================= */

/** dados: { tipo, processo, orgao, tarefa, responsavel, prazo, prioridade, obs } */
function appNovaDemanda(simular, dados) {
  const u = usuarioApp_(simular);
  const d = dados || {};
  const tarefa = String(d.tarefa || '').trim();
  if (!tarefa) throw new Error('Descreva o que precisa ser feito.');
  const tipo = TIPOS_DEMANDA.indexOf(d.tipo) > -1 ? d.tipo : 'Demanda interna';
  let resp = String(d.responsavel || '').trim();
  const nomes = lerEquipeApp_().map(function (p) { return p.nome; });
  if (resp && nomes.indexOf(resp) === -1) throw new Error('Responsável precisa estar na aba Equipe.');
  const prazo = /^\d{4}-\d{2}-\d{2}$/.test(String(d.prazo || '')) ? d.prazo : '';
  const prioridade = PRIORIDADES_APP.indexOf(d.prioridade) > -1 ? d.prioridade : 'Média';

  const trava = LockService.getDocumentLock();
  trava.waitLock(20000);
  try {
    const aba = planilha_().getSheetByName(ABA_PRAZOS);
    const linha = proximaLinhaVazia_(aba);
    aba.getRange(linha, COL.TIPO, 1, 5).setValues([[tipo, String(d.processo || '-').trim() || '-',
      String(d.orgao || '-').trim() || '-', tarefa, resp]]);
    if (prazo) aba.getRange(linha, COL.PRAZO).setValue(prazo);
    const obs = ('Registrado por ' + (u.nome || u.email) + ' pelo app.' + (prazo ? '' : ' Prazo a definir.') +
      (d.obs ? ' ' + String(d.obs).trim() : '')).trim();
    aba.getRange(linha, COL.STATUS, 1, 5).setValues([[
      'Pendente', prioridade, obs, (resp && prazo) ? '' : 'Novo: aguardando resumo', 'App web'
    ]]);
    aba.getRange(linha, COL.RECEBIDO).setValue(chaveData_(new Date()));
    historicoApp_('Prazos', 'Linha ' + linha + ' - ' + tarefa.slice(0, 60), 'Nova demanda', '', tarefa, u);
    SpreadsheetApp.flush();
    if (resp && resp.toLowerCase() !== String(u.nome).toLowerCase()) {
      avisarNovaDemanda_(resp, { tipo: tipo, processo: String(d.processo || '-'), assunto: tarefa,
        prazo: prazo ? formatar_(dataDeTexto_(prazo)) : 'a definir', link: linkApp_() });
    }
    return { linha: linha };
  } finally {
    trava.releaseLock();
  }
}

/* ================= RH ================= */

const COLS_PESSOAS_APP = ['matricula', 'nome', 'cargo', 'setor', 'vinculo', 'gestor', 'email', 'admissao',
  'nascimento', 'fimContrato', 'feriasGozadas', 'proximoExame', 'desligamento', 'obs'];
const DATAS_PESSOAS_APP = ['admissao', 'nascimento', 'fimContrato', 'proximoExame', 'desligamento'];

function appRH(simular) {
  const u = usuarioApp_(simular);
  exigir_(u, 'rh');
  const aba = planilha_().getSheetByName('Pessoas');
  const pessoas = [];
  if (aba.getLastRow() >= 2) {
    const n = aba.getLastRow() - 1;
    const v = aba.getRange(2, 1, n, 18).getValues();
    const t = aba.getRange(2, 1, n, 18).getDisplayValues();
    v.forEach(function (l, i) {
      if (!String(l[0]).trim()) return;
      const p = { linha: i + 2 };
      COLS_PESSOAS_APP.forEach(function (c, j) {
        p[c] = DATAS_PESSOAS_APP.indexOf(c) > -1 ? (l[j] instanceof Date ? chaveData_(l[j]) : '') : String(l[j] === null ? '' : l[j]);
      });
      p.situacao = t[i][14];
      p.fimExperiencia = t[i][16];
      p.tempoCasa = t[i][17];
      p.admissaoTexto = t[i][7];
      pessoas.push(p);
    });
  }
  const prazos = lerPrazosApp_().filter(function (it) { return it.aberto && it.tipo === TIPO_PESSOAL; }).sort(porPrazo_);
  const contar = function (s) { return pessoas.filter(function (p) { return p.situacao === s; }).length; };
  return {
    pessoas: pessoas,
    prazos: prazos,
    kpis: { ativos: pessoas.length - contar('Desligado'), afastados: contar('Afastado'),
            experiencia: contar('Em experiência'), prazosAbertos: prazos.length,
            prazosAtrasados: prazos.filter(function (it) { return it.situacao === 'Atrasado'; }).length }
  };
}

/** Cria ou atualiza um colaborador. `linha` vazio = novo. Grava só as colunas A a N (O a R são fórmulas). */
function appSalvarPessoa(simular, linha, dados) {
  const u = usuarioApp_(simular);
  exigir_(u, 'rh');
  const d = dados || {};
  const matricula = String(d.matricula || '').trim();
  const nome = String(d.nome || '').trim();
  if (!matricula || !nome) throw new Error('Matrícula e nome são obrigatórios.');
  if (d.vinculo && VINCULOS_APP.indexOf(d.vinculo) === -1) throw new Error('Vínculo inválido.');
  DATAS_PESSOAS_APP.forEach(function (c) {
    if (d[c] && !/^\d{4}-\d{2}-\d{2}$/.test(d[c])) throw new Error('Data inválida em ' + c + '.');
  });
  if (d.email && !emailValido_(d.email)) throw new Error('E-mail inválido.');
  const ferias = String(d.feriasGozadas === undefined ? '' : d.feriasGozadas).trim();
  if (ferias !== '' && !(Number(ferias) >= 0 && Number(ferias) <= 60)) throw new Error('Períodos de férias: use um número de 0 a 60.');

  const trava = LockService.getDocumentLock();
  trava.waitLock(20000);
  try {
    const aba = planilha_().getSheetByName('Pessoas');
    const ultima = aba.getLastRow();
    const mats = ultima >= 2 ? aba.getRange(2, 1, ultima - 1, 1).getValues().map(function (r) { return String(r[0]).trim(); }) : [];
    linha = linha ? Number(linha) : 0;
    const repetida = mats.indexOf(matricula);
    if (repetida > -1 && repetida + 2 !== linha) throw new Error('Já existe um colaborador com a matrícula ' + matricula + '.');

    let antes = null;
    if (linha) {
      if (!(linha >= 2 && linha <= ultima)) throw new Error('Colaborador não encontrado. Atualize a tela.');
      antes = aba.getRange(linha, 1, 1, 14).getDisplayValues()[0];
      if (String(d.matriculaOriginal || '') !== antes[0]) throw new Error('Este cadastro mudou na planilha. Atualize a tela.');
    } else {
      linha = proximaLinhaVazia_(aba);
    }

    const valores = COLS_PESSOAS_APP.map(function (c) {
      if (c === 'feriasGozadas') return ferias === '' ? '' : Number(ferias);
      if (c === 'matricula') return matricula;
      if (c === 'nome') return nome;
      return String(d[c] === undefined || d[c] === null ? '' : d[c]).trim();
    });
    aba.getRange(linha, 1).setNumberFormat('@'); // matrícula fica como texto (não perde zeros à esquerda)
    aba.getRange(linha, 1, 1, 14).setValues([valores]);
    SpreadsheetApp.flush();

    const depois = aba.getRange(linha, 1, 1, 14).getDisplayValues()[0];
    const cab = aba.getRange(1, 1, 1, 14).getValues()[0];
    const onde = 'Matrícula ' + matricula + ' - ' + nome;
    if (!antes) historicoApp_('Pessoas', onde, 'Novo colaborador', '', nome, u);
    else depois.forEach(function (val, j) { if (val !== antes[j]) historicoApp_('Pessoas', onde, String(cab[j]), antes[j], val, u); });
    return { linha: linha };
  } finally {
    trava.releaseLock();
  }
}

/** dados: { matricula, tipo, inicio, previsao, obs } */
function appNovoAfastamento(simular, dados) {
  const u = usuarioApp_(simular);
  exigir_(u, 'rh');
  const d = dados || {};
  const matricula = String(d.matricula || '').trim();
  if (!matricula) throw new Error('Escolha o colaborador.');
  if (TIPOS_AFAST_APP.indexOf(d.tipo) === -1) throw new Error('Escolha o tipo de afastamento.');
  if (!/^\d{4}-\d{2}-\d{2}$/.test(String(d.inicio || ''))) throw new Error('Informe a data de início.');
  if (d.previsao && !/^\d{4}-\d{2}-\d{2}$/.test(d.previsao)) throw new Error('Data de retorno inválida.');

  const trava = LockService.getDocumentLock();
  trava.waitLock(20000);
  try {
    const aba = planilha_().getSheetByName('Afastamentos');
    const linha = proximaLinhaVazia_(aba);
    aba.getRange(linha, 1).setNumberFormat('@').setValue(matricula);
    aba.getRange(linha, 3, 1, 5).setValues([[d.tipo, d.inicio, d.previsao || '', '', String(d.obs || '').trim()]]);
    historicoApp_('Afastamentos', 'Matrícula ' + matricula, 'Novo afastamento', '', d.tipo + ' a partir de ' + formatar_(dataDeTexto_(d.inicio)), u);
    return { linha: linha };
  } finally {
    trava.releaseLock();
  }
}

/* ================= AUXILIARES DO APP ================= */

function historicoApp_(abaNome, onde, campo, antes, depois, u) {
  const hist = planilha_().getSheetByName('Histórico de alterações');
  if (!hist) return;
  const quem = u.email + ' (app' + (u.simulando ? ', como ' + u.perfil : '') + ')';
  hist.getRange(hist.getLastRow() + 1, 1, 1, 7).setValues([[
    Utilities.formatDate(new Date(), fuso_(), 'dd/MM/yyyy HH:mm'), quem, abaNome, onde, campo,
    String(antes === undefined ? '' : antes), String(depois === undefined ? '' : depois)
  ]]);
}

function dataDeTexto_(iso) {
  const p = String(iso).split('-');
  return new Date(Number(p[0]), Number(p[1]) - 1, Number(p[2]), 12);
}

function linkApp_() {
  return ScriptApp.getService().getUrl() || planilha_().getUrl();
}
