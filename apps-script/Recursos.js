/**
 * APP WEB - pedidos ao DP, linha do tempo (comentários e alterações) e anexos.
 *
 * Linha do tempo: aba "Comentários", uma linha por evento, ligada à demanda pela
 * coluna Referência (sistema) da aba Prazos.
 * Anexos: ficam numa pasta privada do Drive da conta dona do app ("Anexos - Controle de Prazos").
 * Ninguém recebe acesso direto ao arquivo: o download passa pelo app, que confere
 * se a pessoa pode ver a demanda.
 */

const ABA_COMENTARIOS = 'Comentários';
const LIMITE_ANEXO_MB = 10;

/* ================= LINHA DO TEMPO ================= */

function abaComentarios_() {
  const ss = planilha_();
  let aba = ss.getSheetByName(ABA_COMENTARIOS);
  if (!aba) {
    aba = ss.insertSheet(ABA_COMENTARIOS);
    aba.getRange(1, 1, 1, 8).setValues([['Data e hora', 'Referência (sistema)', 'Demanda', 'Quem', 'Tipo', 'Texto', 'ID do arquivo', 'Nome do arquivo']])
      .setFontWeight('bold').setBackground('#1F3864').setFontColor('#ffffff');
    aba.setFrozenRows(1);
  }
  return aba;
}

/** tipo: Comentário, Alteração ou Anexo */
function registrarLinhaTempo_(it, u, tipo, texto, arquivo) {
  if (!it.ref) return;
  const aba = abaComentarios_();
  const quem = (u.nome || u.email) + (u.simulando ? ' (teste como ' + u.perfil + ')' : '');
  aba.getRange(aba.getLastRow() + 1, 1, 1, 8).setValues([[
    Utilities.formatDate(new Date(), fuso_(), 'dd/MM/yyyy HH:mm'), it.ref, String(it.tarefa || '').slice(0, 120),
    quem, tipo, String(texto || '').slice(0, 2000), arquivo ? arquivo.id : '', arquivo ? arquivo.nome : ''
  ]]);
}

function lerLinhaTempo_(ref) {
  const aba = planilha_().getSheetByName(ABA_COMENTARIOS);
  if (!aba || aba.getLastRow() < 2 || !ref) return [];
  return aba.getRange(2, 1, aba.getLastRow() - 1, 8).getDisplayValues()
    .filter(function (r) { return r[1] === ref; })
    .map(function (r) { return { quando: r[0], quem: r[3], tipo: r[4], texto: r[5], arquivoId: r[6], arquivoNome: r[7] }; })
    .reverse();
}

/** Abre a demanda com a linha do tempo (comentários, alterações e anexos). */
function appDetalhes(simular, linha, tarefaConferida) {
  const u = usuarioApp_(simular);
  const aba = planilha_().getSheetByName(ABA_PRAZOS);
  const it = carregarDemanda_(aba, linha, tarefaConferida);
  if (!podeVer_(u, it)) throw new Error('Esta demanda não está no seu nome.');
  return { item: publico_(it, u), linhaTempo: lerLinhaTempo_(it.ref), distribuicao: infoDistribuicao_(u, it) };
}

function appComentar(simular, linha, tarefaConferida, texto) {
  const u = usuarioApp_(simular);
  texto = String(texto || '').trim();
  if (!texto) throw new Error('Escreva o comentário.');
  const trava = LockService.getDocumentLock();
  trava.waitLock(20000);
  let it;
  try {
    it = carregarDemanda_(planilha_().getSheetByName(ABA_PRAZOS), linha, tarefaConferida);
    if (!podeVer_(u, it)) throw new Error('Esta demanda não está no seu nome.');
    registrarLinhaTempo_(it, u, 'Comentário', texto);
  } finally {
    trava.releaseLock();
  }
  avisarComentario_(it, u, 'comentou', texto);
  return lerLinhaTempo_(it.ref);
}

/**
 * Avisa "o outro lado": se quem escreveu foi o responsável (ou o DP), avisa o solicitante do pedido;
 * se foi outra pessoa, avisa o responsável.
 */
function avisarComentario_(it, u, acao, texto) {
  const destinos = [];
  const ehPedido = it.ref.indexOf('PD|') === 0;
  const solicitante = ehPedido ? it.ref.split('|')[1] : (ehChamado_(it) ? autorDoChamado_(it) : '');
  const emailResp = it.responsavel ? emailDoResponsavel_(it.responsavel) : '';
  const quemEscreveu = String(u.email).toLowerCase();
  if (emailValido_(emailResp) && emailResp.toLowerCase() !== quemEscreveu && !(u.equipe && ehDono_(u, it))) destinos.push(emailResp);
  if (emailValido_(solicitante) && solicitante.toLowerCase() !== String(u.emailPedidos).toLowerCase()) destinos.push(solicitante);
  if (!destinos.length) return;
  try {
    MailApp.sendEmail({
      to: destinos.join(','), name: 'Controle de Prazos',
      subject: '[Comentário] ' + String(it.tarefa).slice(0, 80),
      htmlBody: '<div style="font-family:Arial;font-size:14px"><p><b>' + (u.nome || u.email) + '</b> ' + acao + ' na demanda:</p>' +
        '<p style="color:#555">' + it.tarefa + '</p>' +
        '<blockquote style="border-left:3px solid #1F3864;margin:0;padding:6px 12px;background:#f4f6fa">' +
        String(texto).replace(/</g, '&lt;').replace(/\n/g, '<br>') + '</blockquote>' +
        botaoApp_(it.ref, 'Abrir no app') + '</div>'
    });
  } catch (e) { registrarErro_('aviso de comentário', e); }
}

/* ================= ANEXOS ================= */

function pastaAnexos_() {
  const props = PropertiesService.getScriptProperties();
  const id = props.getProperty('pastaAnexosId');
  if (id) { try { return DriveApp.getFolderById(id); } catch (e) { /* pasta apagada: cria outra */ } }
  const pasta = DriveApp.createFolder('Anexos - Controle de Prazos');
  props.setProperty('pastaAnexosId', pasta.getId());
  return pasta;
}

/** arquivo: { nome, tipo (mime), base64 } */
function appAnexar(simular, linha, tarefaConferida, arquivo) {
  const u = usuarioApp_(simular);
  const a = arquivo || {};
  const nome = String(a.nome || 'arquivo').replace(/[\\\/:*?"<>|]/g, '_').slice(0, 120);
  if (!a.base64) throw new Error('Escolha um arquivo.');
  const bytes = Utilities.base64Decode(String(a.base64));
  if (bytes.length > LIMITE_ANEXO_MB * 1024 * 1024) throw new Error('O arquivo passa de ' + LIMITE_ANEXO_MB + ' MB.');

  const it = carregarDemanda_(planilha_().getSheetByName(ABA_PRAZOS), linha, tarefaConferida);
  if (!podeVer_(u, it)) throw new Error('Esta demanda não está no seu nome.');
  const blob = Utilities.newBlob(bytes, String(a.tipo || 'application/octet-stream'), nome);
  const arq = pastaAnexos_().createFile(blob);
  arq.setDescription('Anexo da demanda: ' + String(it.tarefa).slice(0, 200) + ' | enviado por ' + u.email);

  const trava = LockService.getDocumentLock();
  trava.waitLock(20000);
  try {
    registrarLinhaTempo_(it, u, 'Anexo', String(a.comentario || '').trim(), { id: arq.getId(), nome: nome });
  } finally {
    trava.releaseLock();
  }
  avisarComentario_(it, u, 'anexou o arquivo "' + nome + '"', String(a.comentario || '').trim() || nome);
  return lerLinhaTempo_(it.ref);
}

/** Download passando pelo app: confere se a pessoa pode ver a demanda do anexo. */
function appBaixarAnexo(simular, arquivoId) {
  const u = usuarioApp_(simular);
  const aba = planilha_().getSheetByName(ABA_COMENTARIOS);
  if (!aba || aba.getLastRow() < 2) throw new Error('Anexo não encontrado.');
  const reg = aba.getRange(2, 1, aba.getLastRow() - 1, 8).getValues()
    .filter(function (r) { return String(r[6]) === String(arquivoId) && r[4] === 'Anexo'; })[0];
  if (!reg) throw new Error('Anexo não encontrado.');
  const it = lerPrazosApp_().filter(function (x) { return x.ref === String(reg[1]); })[0];
  if (!it || !podeVer_(u, it)) throw new Error('Você não tem acesso a este anexo.');
  const blob = DriveApp.getFileById(String(arquivoId)).getBlob();
  return { nome: String(reg[7] || blob.getName()), tipo: blob.getContentType(), base64: Utilities.base64Encode(blob.getBytes()) };
}

/* ================= PEDIDOS AO DP ================= */

function appMeusPedidos(simular) {
  const u = usuarioApp_(simular);
  if (!emailValido_(u.emailPedidos)) throw new Error('Seu e-mail não está cadastrado na aba Pessoas.');
  const meus = lerPrazosApp_().filter(function (it) { return ehMeuPedido_(u, it); })
    .sort(function (a, b) { return a.recebido < b.recebido ? 1 : -1; })
    .map(function (it) { return publico_(it, u); });
  return {
    abertos: meus.filter(function (it) { return it.aberto; }),
    encerrados: meus.filter(function (it) { return !it.aberto; }).slice(0, 30)
  };
}

/** dados: { tipo, descricao, ate ('yyyy-mm-dd' opcional) } */
function appNovoPedido(simular, dados) {
  const u = usuarioApp_(simular);
  if (!emailValido_(u.emailPedidos)) throw new Error('Seu e-mail não está cadastrado na aba Pessoas.');
  const d = dados || {};
  const descricao = String(d.descricao || '').trim().slice(0, 500);
  if (!descricao) throw new Error('Descreva o pedido.');
  const tipos = {};
  lerTiposPedido_().forEach(function (t) { tipos[t.tipo] = t; });
  const tipo = tipos[d.tipo];
  if (!tipo) throw new Error('Escolha o tipo de pedido.');
  const ate = /^\d{4}-\d{2}-\d{2}$/.test(String(d.ate || '')) ? dataDeTexto_(d.ate) : null;

  const cfg = lerConfig_();
  const agora = new Date();
  const prazo = ate || somarDiasUteis_(agora, tipo.dias, lerFeriados_());
  const resp = tipo.responsavel || cfg.responsavelRH;
  const p = u.pessoa || {};
  const nome = p.nome || u.nome || u.emailPedidos;
  const ref = 'PD|' + u.emailPedidos + '|' + agora.getTime();

  const trava = LockService.getDocumentLock();
  trava.waitLock(20000);
  let linha;
  try {
    const aba = planilha_().getSheetByName(ABA_PRAZOS);
    linha = proximaLinhaVazia_(aba);
    aba.getRange(linha, COL.TIPO, 1, 5).setValues([[
      TIPO_PESSOAL, 'Pedido de ' + nome + (p.matricula ? ' (mat. ' + p.matricula + ')' : ''), p.setor || '-',
      tipo.tipo + ': ' + descricao, resp
    ]]);
    aba.getRange(linha, COL.PRAZO).setValue(chaveData_(prazo));
    aba.getRange(linha, COL.STATUS, 1, 5).setValues([[
      'Pendente', tipo.prioridade, 'Pedido feito pelo app por ' + u.emailPedidos + '.',
      resp ? '' : 'Novo: aguardando resumo', 'App web - pedido ao DP'
    ]]);
    aba.getRange(linha, COL.RECEBIDO).setValue(chaveData_(agora));
    aba.getRange(linha, COL.REFERENCIA).setValue(ref);
    registrarLinhaTempo_({ ref: ref, tarefa: tipo.tipo + ': ' + descricao }, u, 'Alteração', 'Pedido enviado pelo app');
  } finally {
    trava.releaseLock();
  }

  try {
    MailApp.sendEmail({
      to: u.emailPedidos, name: 'DP - Controle de Prazos',
      subject: 'Recebemos seu pedido: ' + tipo.tipo,
      htmlBody: '<div style="font-family:Arial;font-size:14px"><p>Olá, ' + nome + '.</p>' +
        '<p>Recebemos seu pedido e ele já está com a equipe do DP.</p><table>' +
        linhaTabela_('Pedido', tipo.tipo) + linhaTabela_('Descrição', descricao) +
        linhaTabela_('Prazo de resposta', formatar_(prazo)) + '</table>' +
        botaoApp_(ref, 'Acompanhar o pedido no app') + '</div>'
    });
  } catch (e) { registrarErro_('confirmação de pedido', e); }
  if (resp) avisarNovaDemanda_(resp, { tipo: TIPO_PESSOAL, processo: 'Pedido de ' + nome,
    assunto: tipo.tipo + ': ' + descricao, prazo: formatar_(prazo), ref: ref });
  return { linha: linha, prazo: formatar_(prazo) };
}

/* ================= PEDIDOS AO DP (visão de quem atende) ================= */

/** Todos os pedidos feitos ao DP: novos (pendentes), em atendimento e resolvidos nos últimos 30 dias. */
function appPedidosRH(ctx) {
  const u = usuarioApp_(ctx);
  exigir_(u, 'rh');
  const limite = chaveData_(somarDias_(new Date(), -30));
  const todos = lerPrazosApp_().filter(function (it) { return it.ref.indexOf('PD|') === 0; })
    .map(function (it) { const p = publico_(it, u); p.solicitante = it.processo.replace(/^Pedido de /, ''); return p; });
  const novos = todos.filter(function (it) { return it.aberto && it.status !== 'Em andamento'; }).sort(porPrazo_);
  const atendimento = todos.filter(function (it) { return it.aberto && it.status === 'Em andamento'; }).sort(porPrazo_);
  const resolvidos = todos.filter(function (it) { return !it.aberto && (it.concluido || it.recebido) >= limite; })
    .sort(function (a, b) { return (a.concluido || '') < (b.concluido || '') ? 1 : -1; });
  return {
    novos: novos, atendimento: atendimento, resolvidos: resolvidos,
    atrasados: todos.filter(function (it) { return it.aberto && it.situacao === 'Atrasado'; }).length
  };
}

/** Quem é do DP pega o pedido: vira responsável, status Em andamento, e o colaborador é avisado. */
function appAssumirPedido(ctx, linha, tarefaConferida) {
  const u = usuarioApp_(ctx);
  exigir_(u, 'rh');
  if (!u.equipe || !u.nome) throw new Error('Para assumir pedidos, seu acesso precisa estar ligado a um nome da Equipe.');
  const trava = LockService.getDocumentLock();
  trava.waitLock(20000);
  let it;
  try {
    const aba = planilha_().getSheetByName(ABA_PRAZOS);
    it = carregarDemanda_(aba, linha, tarefaConferida);
    if (it.ref.indexOf('PD|') !== 0) throw new Error('Isto não é um pedido ao DP.');
    if (!it.aberto) throw new Error('Este pedido já foi encerrado.');
    if (it.status === 'Em andamento' && it.responsavel && it.responsavel !== u.nome) throw new Error('Este pedido já está com ' + it.responsavel + '.');
    aba.getRange(it.linha, COL.RESPONSAVEL).setValue(u.nome);
    aba.getRange(it.linha, COL.STATUS).setValue('Em andamento');
    historicoApp_('Prazos', 'Linha ' + it.linha + ' - ' + it.tarefa.slice(0, 60), 'Pedido assumido', it.responsavel, u.nome, u);
    registrarLinhaTempo_(it, u, 'Alteração', 'Pedido em atendimento com ' + u.nome);
  } finally {
    trava.releaseLock();
  }
  const solicitante = it.ref.split('|')[1];
  if (emailValido_(solicitante)) {
    try {
      MailApp.sendEmail({ to: solicitante, name: 'DP - Controle de Prazos', subject: 'Seu pedido está em atendimento: ' + String(it.tarefa).slice(0, 80),
        htmlBody: '<div style="font-family:Arial;font-size:14px"><p>Seu pedido ao DP está agora com <b>' + u.nome + '</b>.</p><p style="color:#555">' + it.tarefa +
          '</p>' + botaoApp_(it.ref, 'Ver o pedido') + '</div>' });
    } catch (e) { registrarErro_('aviso de pedido assumido', e); }
  }
  return true;
}
