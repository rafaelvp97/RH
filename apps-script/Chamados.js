/**
 * CHAMADOS (tickets) e ÁREA DE TI.
 *
 * Chamado: qualquer pessoa com acesso abre um pedido para uma área (TI ou Coordenação).
 * Ele vira uma linha na aba Prazos (Tipo "Chamado", Processo "Chamado #0001") sem responsável.
 * Quem atende a área vê no Painel de chamados, com contador de novos, e clica em "Assumir".
 * Quem abriu acompanha em "Meus chamados" e recebe e-mail quando é assumido e quando é resolvido.
 * Referência: TK|área|número|e-mail de quem abriu
 */

/** Área -> perfis que atendem. A TI atende todas; o Coordenador vê todas (controle geral). */
const AREAS_CHAMADO = {
  'TI': ['TI'],
  'Coordenação': ['Coordenador']
};
const TIPO_CHAMADO = 'Chamado';
const PRAZO_CHAMADO_DIAS = { 'Alta': 1, 'Média': 3, 'Baixa': 5 };

function ehChamado_(it) { return String(it.ref || '').indexOf('TK|') === 0; }
function areaDoChamado_(it) { return String(it.ref || '').split('|')[1] || ''; }
function autorDoChamado_(it) { return String(it.ref || '').split('|')[3] || ''; }
function ehMeuChamado_(u, it) {
  return ehChamado_(it) && !!u.emailPedidos && autorDoChamado_(it).toLowerCase() === String(u.emailPedidos).toLowerCase();
}
function areasQueAtende_(u) {
  if (ehSuporte_(u.perfil) || u.perfil === 'Coordenador') return Object.keys(AREAS_CHAMADO);
  return Object.keys(AREAS_CHAMADO).filter(function (a) { return AREAS_CHAMADO[a].indexOf(u.perfil) > -1; });
}
function atendeArea_(u, area) { return areasQueAtende_(u).indexOf(area) > -1; }

function contarChamadosNovos_(u) {
  return lerPrazosApp_().filter(function (it) {
    return ehChamado_(it) && it.aberto && !it.responsavel && atendeArea_(u, areaDoChamado_(it));
  }).length;
}

/** Atualiza só os contadores (a tela pergunta a cada minuto). */
function appContadores(ctx) {
  const u = usuarioApp_(ctx);
  const novos = lerPrazosApp_().filter(function (it) {
    return ehChamado_(it) && it.aberto && !it.responsavel && atendeArea_(u, areaDoChamado_(it));
  });
  return { chamadosNovos: novos.length, ultimo: novos.length ? novos[novos.length - 1].processo + ' - ' + novos[novos.length - 1].tarefa.slice(0, 60) : '',
           aprovacoes: temAprovacoes_(u) ? contarAprovacoes_(u) : 0 };
}

/* ================= ABRIR E ACOMPANHAR ================= */

/** dados: { area, titulo, descricao, prioridade } */
function appAbrirChamado(ctx, dados) {
  const u = usuarioApp_(ctx);
  if (!u.equipe && !emailValido_(u.emailPedidos)) throw new Error('Seu acesso não pode abrir chamados.');
  const d = dados || {};
  const area = AREAS_CHAMADO[d.area] ? d.area : '';
  if (!area) throw new Error('Escolha para qual área é o chamado.');
  const titulo = String(d.titulo || '').trim().slice(0, 120);
  const descricao = String(d.descricao || '').trim().slice(0, 2000);
  if (!titulo) throw new Error('Dê um título ao chamado.');
  const prioridade = PRIORIDADES_APP.indexOf(d.prioridade) > -1 ? d.prioridade : 'Média';

  const trava = LockService.getDocumentLock();
  trava.waitLock(20000);
  let numero, ref, linha, prazo;
  try {
    const props = PropertiesService.getScriptProperties();
    numero = Number(props.getProperty('chamadoSeq') || 0) + 1;
    props.setProperty('chamadoSeq', String(numero));
    const codigo = 'Chamado #' + ('000' + numero).slice(-4);
    ref = 'TK|' + area + '|' + numero + '|' + u.emailPedidos;
    prazo = somarDiasUteis_(new Date(), PRAZO_CHAMADO_DIAS[prioridade], lerFeriados_());
    const aba = planilha_().getSheetByName(ABA_PRAZOS);
    linha = proximaLinhaVazia_(aba);
    aba.getRange(linha, COL.TIPO, 1, 5).setValues([[TIPO_CHAMADO, codigo, area, titulo, '']]);
    aba.getRange(linha, COL.PRAZO).setValue(chaveData_(prazo));
    aba.getRange(linha, COL.STATUS, 1, 5).setValues([[
      'Pendente', prioridade, 'Aberto por ' + (u.nome || u.email) + ' pelo app.', 'Chamado: aguardando atendimento', 'App web - chamado'
    ]]);
    aba.getRange(linha, COL.RECEBIDO).setValue(chaveData_(new Date()));
    aba.getRange(linha, COL.REFERENCIA).setValue(ref);
    registrarLinhaTempo_({ ref: ref, tarefa: titulo }, u, 'Comentário', descricao || titulo);
  } finally {
    trava.releaseLock();
  }

  const it = { ref: ref, tarefa: titulo };
  const destinos = lerEquipeApp_().filter(function (p) {
    return p.ativo && emailValido_(p.email) && AREAS_CHAMADO[area].indexOf(p.perfil) > -1 && p.email !== u.email;
  }).map(function (p) { return p.email; });
  if (destinos.length) {
    try {
      MailApp.sendEmail({
        to: destinos.join(','), name: 'Controle de Prazos',
        subject: '[Novo chamado ' + area + '] ' + titulo,
        htmlBody: '<div style="font-family:Arial;font-size:14px"><p>Chegou um chamado para <b>' + area + '</b>.</p><table>' +
          linhaTabela_('Aberto por', u.nome || u.email) + linhaTabela_('Título', titulo) + linhaTabela_('Prioridade', prioridade) +
          linhaTabela_('Prazo', formatar_(prazo)) + '</table>' +
          (descricao ? '<p style="white-space:pre-wrap;background:#f4f6fa;padding:8px 12px">' + descricao.replace(/</g, '&lt;') + '</p>' : '') +
          botaoApp_(it.ref, 'Ver e assumir no app') + '</div>'
      });
    } catch (e) { registrarErro_('aviso de chamado', e); }
  }
  return { numero: numero, prazo: formatar_(prazo) };
}

function appMeusChamados(ctx) {
  const u = usuarioApp_(ctx);
  const meus = lerPrazosApp_().filter(function (it) { return ehMeuChamado_(u, it); })
    .sort(function (a, b) { return a.linha < b.linha ? 1 : -1; })
    .map(function (it) { const p = publico_(it, u); p.area = areaDoChamado_(it); return p; });
  return { abertos: meus.filter(function (it) { return it.aberto; }), encerrados: meus.filter(function (it) { return !it.aberto; }).slice(0, 30) };
}

/* ================= ATENDER ================= */

function appPainelChamados(ctx, ano) {
  const u = usuarioApp_(ctx);
  const areas = areasQueAtende_(u);
  if (!areas.length) throw new Error('Seu perfil não atende chamados.');
  const limite = chaveData_(somarDias_(new Date(), -30));
  const todos = lerPrazosApp_().filter(function (it) { return ehChamado_(it) && atendeArea_(u, areaDoChamado_(it)); })
    .map(function (it) { const p = publico_(it, u); p.area = areaDoChamado_(it); return p; });
  return {
    areas: areas,
    meuNome: u.equipe ? u.nome : '',
    novos: todos.filter(function (it) { return it.aberto && !it.responsavel; }).sort(porPrazo_),
    atendimento: todos.filter(function (it) { return it.aberto && it.responsavel; }).sort(porPrazo_),
    resolvidos: todos.filter(function (it) { return !it.aberto && (it.concluido || it.recebido) >= limite; })
      .sort(function (a, b) { return (a.concluido || '') < (b.concluido || '') ? 1 : -1; }),
    graficos: graficosChamados_(todos, ano)
  };
}

/** Números para os gráficos do painel de chamados, no ano escolhido. */
function graficosChamados_(todos, ano) {
  const anoAtual = Number(chaveData_(new Date()).slice(0, 4));
  const anos = {}; anos[anoAtual] = true;
  todos.forEach(function (it) { if (it.recebido) anos[Number(it.recebido.slice(0, 4))] = true; });
  ano = Number(ano) || anoAtual;
  const meses = [];
  for (let m = 0; m < 12; m++) meses.push({ abertos: 0, resolvidos: 0, noPrazo: 0, atraso: 0 });
  const porArea = {}, porPrioridade = { 'Alta': 0, 'Média': 0, 'Baixa': 0 }, porResponsavel = {};
  let somaDias = 0, nDias = 0, noPrazo = 0, comPrazo = 0;
  const dias = function (a, b) { return Math.max(0, Math.round((dataDeTexto_(b) - dataDeTexto_(a)) / 86400000)); };
  todos.forEach(function (it) {
    if (it.recebido && Number(it.recebido.slice(0, 4)) === ano) {
      meses[Number(it.recebido.slice(5, 7)) - 1].abertos++;
      porArea[it.area] = (porArea[it.area] || 0) + 1;
      if (it.prioridade in porPrioridade) porPrioridade[it.prioridade]++;
    }
    if (!it.aberto && /conclu/i.test(it.status) && it.concluido && Number(it.concluido.slice(0, 4)) === ano) {
      const m = meses[Number(it.concluido.slice(5, 7)) - 1];
      m.resolvidos++;
      if (it.prazo) { comPrazo++; if (it.concluido <= it.prazo) { m.noPrazo++; noPrazo++; } else m.atraso++; }
      if (it.recebido) { somaDias += dias(it.recebido, it.concluido); nDias++; }
      const r = it.responsavel || 'Sem responsável';
      porResponsavel[r] = (porResponsavel[r] || 0) + 1;
    }
  });
  const lista = function (o) { return Object.keys(o).map(function (k) { return { nome: k, total: o[k] }; }).sort(function (a, b) { return b.total - a.total; }); };
  return {
    ano: ano, anos: Object.keys(anos).map(Number).sort(), meses: meses,
    porArea: lista(porArea), porPrioridade: porPrioridade, porResponsavel: lista(porResponsavel),
    abertosAno: meses.reduce(function (t, m) { return t + m.abertos; }, 0),
    resolvidosAno: meses.reduce(function (t, m) { return t + m.resolvidos; }, 0),
    tempoMedio: nDias ? Math.round(10 * somaDias / nDias) / 10 : null,
    pctNoPrazo: comPrazo ? Math.round(100 * noPrazo / comPrazo) : null
  };
}

/** Quem atende a área "pega" o chamado: vira responsável e o status passa a Em andamento. */
function appAssumirChamado(ctx, linha, tarefaConferida) {
  const u = usuarioApp_(ctx);
  if (!u.equipe || !u.nome) throw new Error('Para assumir chamados, seu acesso precisa estar ligado a um nome da Equipe.');
  const trava = LockService.getDocumentLock();
  trava.waitLock(20000);
  let it;
  try {
    const aba = planilha_().getSheetByName(ABA_PRAZOS);
    it = carregarDemanda_(aba, linha, tarefaConferida);
    if (!ehChamado_(it) || !atendeArea_(u, areaDoChamado_(it))) throw new Error('Este chamado não é da sua área.');
    if (!it.aberto) throw new Error('Este chamado já foi encerrado.');
    if (it.responsavel && it.responsavel !== u.nome) throw new Error('Este chamado já foi assumido por ' + it.responsavel + '.');
    aba.getRange(it.linha, COL.RESPONSAVEL).setValue(u.nome);
    aba.getRange(it.linha, COL.STATUS).setValue('Em andamento');
    aba.getRange(it.linha, COL.REGISTRO).setValue('');
    historicoApp_('Prazos', 'Linha ' + it.linha + ' - ' + it.tarefa.slice(0, 60), 'Chamado assumido', '', u.nome, u);
    registrarLinhaTempo_(it, u, 'Alteração', 'Chamado assumido por ' + u.nome);
  } finally {
    trava.releaseLock();
  }
  avisarAutorChamado_(it, 'Seu chamado foi assumido por ' + u.nome + ' e já está em atendimento.');
  return true;
}

/** E-mail para quem abriu o chamado. */
function avisarAutorChamado_(it, texto) {
  const autor = autorDoChamado_(it);
  if (!emailValido_(autor)) return;
  try {
    MailApp.sendEmail({
      to: autor, name: 'Controle de Prazos', subject: '[' + it.processo + '] ' + String(it.tarefa).slice(0, 80),
      htmlBody: '<div style="font-family:Arial;font-size:14px"><p>' + texto + '</p><p style="color:#555">' + it.processo + ': ' + it.tarefa + '</p>' +
        botaoApp_(it.ref, 'Ver o chamado') + '</div>'
    });
  } catch (e) { registrarErro_('aviso ao autor do chamado', e); }
}

/* ================= ÁREA DE TI ================= */

function appAreaTI(ctx) {
  const u = usuarioApp_(ctx);
  exigir_(u, 'areaTI');
  const props = PropertiesService.getScriptProperties();
  const usuarios = lerEquipeApp_().map(function (p) {
    const s = props.getProperty('senha:' + p.email);
    let info = null; try { info = s ? JSON.parse(s) : null; } catch (e) { info = null; }
    const ultimo = props.getProperty('ultimo:' + p.email);
    return {
      nome: p.nome, email: p.email, perfil: p.perfil, ativo: p.ativo,
      temSenha: !!info, temporaria: !!(info && info.temporaria),
      senhaDesde: info && info.quando ? Utilities.formatDate(new Date(info.quando), fuso_(), 'dd/MM/yyyy HH:mm') : '',
      ultimoAcesso: ultimo ? Utilities.formatDate(new Date(ultimo), fuso_(), 'dd/MM/yyyy HH:mm') : 'nunca'
    };
  });
  let erros = [];
  try { erros = JSON.parse(props.getProperty('erros') || '[]'); } catch (e) { erros = []; }
  let cota = null; try { cota = MailApp.getRemainingDailyQuota(); } catch (e) { cota = null; }
  const fmt = function (iso) { return iso ? Utilities.formatDate(new Date(iso), fuso_(), 'dd/MM/yyyy HH:mm') : 'ainda não rodou'; };
  let problemas = [];
  try { problemas = verificarSaude_(false) || []; } catch (e) { problemas = ['Não consegui rodar o teste de saúde: ' + e.message]; }
  return {
    usuarios: usuarios,
    sistema: {
      ultimaHoraria: fmt(props.getProperty('ultimaHoraria')), ultimaDiaria: fmt(props.getProperty('ultimaDiaria')),
      gatilhos: ScriptApp.getProjectTriggers().map(function (t) { return t.getHandlerFunction(); }),
      cotaEmails: cota, problemas: problemas,
      erros: erros.slice(0, 10).map(function (e) { return { quando: fmt(e.quando), etapa: e.etapa, msg: e.msg }; }),
      linkPlanilha: planilha_().getUrl(), linkApp: urlApp_()
    }
  };
}

function usuarioParaTI_(ctx, email) {
  const u = usuarioApp_(ctx);
  exigir_(u, 'areaTI');
  email = String(email || '').trim().toLowerCase();
  const p = lerEquipeApp_().filter(function (x) { return x.email === email; })[0];
  if (!p) throw new Error('Usuário não encontrado na Equipe.');
  return { u: u, p: p };
}

/**
 * Cria uma senha temporária e devolve para a TI passar à pessoa.
 * Ela aparece só desta vez; no próximo login a pessoa é obrigada a trocar.
 */
function appSenhaTemporaria(ctx, email) {
  const x = usuarioParaTI_(ctx, email);
  if (!x.p.ativo) throw new Error('Ative o acesso de ' + x.p.nome + ' antes.');
  const letras = 'abcdefghjkmnpqrstuvwxyz', numeros = '23456789';
  let senha = '';
  const bytes = Utilities.getUuid().replace(/-/g, '');
  for (let i = 0; i < 6; i++) senha += letras[parseInt(bytes.substr(i * 2, 2), 16) % letras.length];
  for (let i = 6; i < 9; i++) senha += numeros[parseInt(bytes.substr(i * 2, 2), 16) % numeros.length];
  senha = senha.charAt(0).toUpperCase() + senha.slice(1);
  encerrarSessoesDe_(x.p.email);
  guardarSenha_(x.p.email, senha, true);
  CacheService.getScriptCache().remove('falhas:' + x.p.email);
  historicoApp_('Equipe', x.p.nome, 'Senha temporária criada pela TI', '', x.p.email, x.u);
  return { senha: senha };
}

function appEnviarLinkSenhaTI(ctx, email) {
  const x = usuarioParaTI_(ctx, email);
  if (!x.p.ativo) throw new Error('Ative o acesso de ' + x.p.nome + ' antes.');
  enviarLinkSenha_(x.p.email, x.p.nome, !temSenha_(x.p.email));
  historicoApp_('Equipe', x.p.nome, 'Link de senha enviado pela TI', '', x.p.email, x.u);
  return true;
}

function appDesconectarTI(ctx, email) {
  const x = usuarioParaTI_(ctx, email);
  encerrarSessoesDe_(x.p.email);
  historicoApp_('Equipe', x.p.nome, 'Desconectado pela TI', '', x.p.email, x.u);
  return true;
}

function appDesbloquearTI(ctx, email) {
  const x = usuarioParaTI_(ctx, email);
  CacheService.getScriptCache().remove('falhas:' + x.p.email);
  return true;
}

/* ================= FERRAMENTAS DA TI ================= */

/** Histórico de alterações (os 500 mais recentes, do mais novo para o mais antigo). */
function appHistoricoTI(ctx) {
  const u = usuarioApp_(ctx);
  exigir_(u, 'areaTI');
  const aba = planilha_().getSheetByName('Histórico de alterações');
  if (!aba || aba.getLastRow() < 2) return { historico: [] };
  const n = Math.min(500, aba.getLastRow() - 1);
  return { historico: aba.getRange(aba.getLastRow() - n + 1, 1, n, 7).getDisplayValues().reverse() };
}

/** Roda na hora uma rotina do sistema. */
function appFerramentaTI(ctx, acao) {
  const u = usuarioApp_(ctx);
  exigir_(u, 'areaTI');
  const rotinas = {
    prazos: ['Verificar prazos e enviar alertas', function () { return verificarPrazos_(); }],
    resumo: ['Enviar resumo ao coordenador', function () { return enviarResumoCoordenador_(); }],
    formularios: ['Processar respostas dos formulários', function () { return processarFormularios_(); }],
    emails: ['Importar e-mails marcados', function () { return importarEmails_(); }],
    pessoal: ['Gerar prazos de pessoal', function () { return gerarPrazosPessoal_(); }],
    contratos: ['Gerar prazos de contratos e certidões', function () { return gerarPrazosContratosCertidoes_(); }],
    recorrentes: ['Gerar tarefas recorrentes', function () { return gerarTarefasRecorrentes_(); }],
    backup: ['Cópia de segurança', function () { return fazerCopiaSeguranca_(); }],
    emailTeste: ['E-mail de teste', function () {
      MailApp.sendEmail({ to: u.email, name: 'Controle de Prazos', subject: 'Teste de e-mail do Controle de Prazos',
        htmlBody: '<p style="font-family:Arial">Se você recebeu esta mensagem, o envio de e-mails do sistema está funcionando.</p>' });
      return u.email;
    }]
  };
  const r = rotinas[acao];
  if (!r) throw new Error('Ferramenta desconhecida.');
  let resultado;
  try { resultado = r[1](); } catch (e) { registrarErro_(r[0] + ' (pela TI)', e); throw new Error(r[0] + ' falhou: ' + e.message); }
  historicoApp_('Sistema', 'Área de TI', 'Rodou: ' + r[0], '', resultado === undefined || resultado === null ? 'ok' : String(resultado).slice(0, 200), u);
  const detalhe = typeof resultado === 'number' ? ' (' + resultado + ' item(ns))' : (acao === 'emailTeste' ? ' Confira a caixa de ' + resultado + '.' : '');
  return r[0] + ': concluído.' + detalhe;
}
