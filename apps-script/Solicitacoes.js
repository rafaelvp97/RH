/**
 * SOLICITAÇÕES DE FÉRIAS E AFASTAMENTOS (fluxo com aprovação).
 *
 * Férias:      colaborador pede -> chefia imediata (Pessoas, coluna Gestor imediato) aceita ou recusa
 *              -> aceito: entra na aba Afastamentos (calendário), e-mail "agendado" e um pedido
 *                 automático ao DP (aparece em "Meus pedidos ao DP" do colaborador e em "Pedidos ao DP").
 * Afastamento: colaborador informa (atestado, licença...) -> o DP confirma ou recusa
 *              -> confirmado: entra na aba Afastamentos e o colaborador e a chefia são avisados.
 * Em todos os casos o DP recebe e-mail desde o pedido.
 *
 * Aba "Solicitações": A ID | B Tipo | C Tipo de afastamento | D Matrícula | E Nome | F E-mail | G Chefia |
 *   H Início | I Volta | J Dias | K Observação | L Situação | M Pedida em | N Decidida por | O Decidida em |
 *   P Motivo da recusa | Q Pedido ao DP (referência)
 */

const ABA_SOLICITACOES = 'Solicitações';
const COLS_SOL = 17;
const SIT_SOL = { chefia: 'Aguardando a chefia', rh: 'Aguardando o DP', aprovada: 'Aprovada', recusada: 'Recusada', cancelada: 'Cancelada' };

/* ================= LEITURA ================= */

function abaSolicitacoes_() {
  const ss = planilha_();
  let aba = ss.getSheetByName(ABA_SOLICITACOES);
  if (!aba) {
    aba = ss.insertSheet(ABA_SOLICITACOES);
    aba.getRange(1, 1, 1, COLS_SOL).setValues([['ID', 'Tipo', 'Tipo de afastamento', 'Matrícula', 'Nome', 'E-mail', 'Chefia imediata', 'Início',
      'Volta ao trabalho', 'Dias', 'Observação', 'Situação', 'Pedida em', 'Decidida por', 'Decidida em', 'Motivo da recusa', 'Pedido ao DP (sistema)']])
      .setFontWeight('bold').setBackground('#1F3864').setFontColor('#ffffff');
    aba.setFrozenRows(1);
  }
  return aba;
}

function lerSolicitacoes_() {
  const aba = abaSolicitacoes_();
  if (aba.getLastRow() < 2) return [];
  const v = aba.getRange(2, 1, aba.getLastRow() - 1, COLS_SOL).getValues();
  const iso = function (d) { return d instanceof Date ? chaveData_(d) : ''; };
  return v.map(function (r, i) {
    return {
      linha: i + 2, id: String(r[0]), tipo: String(r[1]), subtipo: String(r[2]), matricula: String(r[3]), nome: String(r[4]),
      email: String(r[5]).toLowerCase(), chefia: String(r[6]), inicio: iso(r[7]), volta: iso(r[8]), dias: Number(r[9]) || 0,
      obs: String(r[10]), situacao: String(r[11]) === 'Aguardando o RH' ? SIT_SOL.rh : String(r[11]), pedidaEm: iso(r[12]), decididaPor: String(r[13]), decididaEm: iso(r[14]),
      motivo: String(r[15]), refPedido: String(r[16])
    };
  }).filter(function (s) { return s.id; });
}

/** Ex.: "04/01/2027 a 24/01/2027 (21 dias)" — o último dia de férias é o dia antes da volta. */
function periodoTexto_(s) {
  const fim = somarDias_(dataDeTexto_(s.volta), -1);
  return formatar_(dataDeTexto_(s.inicio)) + ' a ' + formatar_(fim) + ' (' + s.dias + (s.dias === 1 ? ' dia' : ' dias') + ')';
}

/* ================= QUEM APROVA ================= */

function ehChefiaDe_(u, s) { return u.equipe && u.nome && s.chefia.toLowerCase() === u.nome.toLowerCase(); }

function podeDecidir_(u, s) {
  if (s.situacao === SIT_SOL.chefia) return ehChefiaDe_(u, s) || u.perfil === 'Coordenador' || ehSuporte_(u.perfil);
  if (s.situacao === SIT_SOL.rh) return pode_(u, 'rh');
  return false;
}

/** Tem a aba Aprovações: quem é chefia de alguém, o DP e o coordenador (a TI vê pelo "Ver como"). */
function temAprovacoes_(u) {
  if (u.perfil === 'TI') return false;
  if (pode_(u, 'rh')) return true;
  if (!u.equipe || !u.nome) return false;
  const aba = planilha_().getSheetByName('Pessoas');
  if (!aba || aba.getLastRow() < 2) return false;
  const nome = u.nome.toLowerCase();
  return aba.getRange(2, 6, aba.getLastRow() - 1, 1).getValues().some(function (r) { return String(r[0]).trim().toLowerCase() === nome; });
}

function contarAprovacoes_(u) {
  return lerSolicitacoes_().filter(function (s) { return podeDecidir_(u, s); }).length;
}

/* ================= E-MAILS ================= */

function emailsDoRH_() {
  const cfg = lerConfig_();
  const lista = lerEquipeApp_().filter(function (p) { return p.ativo && p.perfil === 'DP'; }).map(function (p) { return p.email; });
  const resp = cfg.responsavelRH ? emailDoResponsavel_(cfg.responsavelRH) : '';
  if (resp) lista.push(resp.toLowerCase());
  return lista.filter(function (e, i, a) { return emailValido_(e) && a.indexOf(e) === i; });
}

function enviarSol_(para, assunto, corpo, botao) {
  const lista = [].concat(para).filter(function (e, i, a) { return emailValido_(e) && a.indexOf(e) === i; });
  if (!lista.length) return;
  const url = urlApp_();
  try {
    MailApp.sendEmail({
      to: lista.join(','), name: 'DP - Controle de Prazos', subject: assunto,
      htmlBody: '<div style="font-family:Arial;font-size:14px">' + corpo +
        (url && botao ? '<p><a href="' + url + '?aba=' + botao.aba + '" style="display:inline-block;background:#1F3864;color:#fff;padding:10px 18px;' +
          'border-radius:6px;text-decoration:none;font-weight:bold">' + botao.texto + '</a></p>' : '') + '</div>'
    });
  } catch (e) { registrarErro_('e-mail de solicitação', e); }
}

/* ================= PEDIR ================= */

function validarPeriodo_(inicio, volta, minimoDias) {
  if (!/^\d{4}-\d{2}-\d{2}$/.test(String(inicio || '')) || !/^\d{4}-\d{2}-\d{2}$/.test(String(volta || ''))) throw new Error('Informe o início e a data de volta.');
  if (volta <= inicio) throw new Error('A data de volta precisa ser depois do início.');
  const dias = Math.round((dataDeTexto_(volta) - dataDeTexto_(inicio)) / 86400000);
  if (minimoDias && dias < minimoDias) throw new Error('O período precisa ter pelo menos ' + minimoDias + ' dias.');
  return dias;
}

function dadosDoSolicitante_(u) {
  if (!u.equipe) throw new Error('Seu acesso não está ligado a um nome da Equipe.');
  const aba = planilha_().getSheetByName('Pessoas');
  const email = String(u.emailPedidos).toLowerCase();
  const r = aba.getLastRow() >= 2 ? aba.getRange(2, 1, aba.getLastRow() - 1, 13).getValues()
    .filter(function (x) { return String(x[6]).trim().toLowerCase() === email && String(x[0]).trim(); })[0] : null;
  if (!r) throw new Error('Seu cadastro na aba Pessoas não foi encontrado pelo e-mail ' + email + '. Fale com o DP.');
  if (r[12] instanceof Date) throw new Error('Seu cadastro está como desligado. Fale com o DP.');
  return { matricula: String(r[0]).trim(), nome: String(r[1]).trim(), setor: String(r[3] || ''), vinculo: String(r[4] || ''),
           chefia: String(r[5] || '').trim(), email: email };
}

function conflitoDePeriodo_(matricula, inicio, volta) {
  return lerSolicitacoes_().filter(function (s) {
    return s.matricula === matricula && [SIT_SOL.chefia, SIT_SOL.rh, SIT_SOL.aprovada].indexOf(s.situacao) > -1 &&
      s.inicio < volta && inicio < s.volta;
  })[0];
}

function gravarSolicitacao_(s) {
  const aba = abaSolicitacoes_();
  const props = PropertiesService.getScriptProperties();
  const n = Number(props.getProperty('solicitacaoSeq') || 0) + 1;
  props.setProperty('solicitacaoSeq', String(n));
  s.id = (s.tipo === 'Férias' ? 'FER-' : 'AFA-') + ('000' + n).slice(-4);
  aba.getRange(aba.getLastRow() + 1, 1, 1, COLS_SOL).setValues([[
    s.id, s.tipo, s.subtipo || '', s.matricula, s.nome, s.email, s.chefia, s.inicio, s.volta, s.dias, s.obs || '', s.situacao,
    chaveData_(new Date()), '', '', '', ''
  ]]);
  return s;
}

/** dados: { inicio, volta, obs } */
function appSolicitarFerias(ctx, dados) {
  const u = usuarioApp_(ctx);
  const p = dadosDoSolicitante_(u);
  const d = dados || {};
  const dias = validarPeriodo_(d.inicio, d.volta, 5);
  if (d.inicio <= chaveData_(new Date())) throw new Error('As férias precisam começar numa data futura.');
  if (!p.chefia) throw new Error('Seu cadastro não tem chefia imediata (aba Pessoas). Fale com o DP.');
  const choque = conflitoDePeriodo_(p.matricula, d.inicio, d.volta);
  if (choque) throw new Error('Você já tem a solicitação ' + choque.id + ' (' + choque.situacao.toLowerCase() + ') nesse período.');

  const trava = LockService.getDocumentLock();
  trava.waitLock(20000);
  let s;
  try {
    s = gravarSolicitacao_({ tipo: 'Férias', matricula: p.matricula, nome: p.nome, email: p.email, chefia: p.chefia,
      inicio: d.inicio, volta: d.volta, dias: dias, obs: String(d.obs || '').trim().slice(0, 500), situacao: SIT_SOL.chefia });
  } finally {
    trava.releaseLock();
  }
  const antecedencia = Math.round((dataDeTexto_(d.inicio) - new Date()) / 86400000);
  const alerta = antecedencia < 30 ? '<p style="color:#a62022">Atenção: faltam menos de 30 dias para o início.</p>' : '';
  const periodo = periodoTexto_(s);
  enviarSol_(emailDoResponsavel_(p.chefia), '[Aprovar férias] ' + p.nome + ' · ' + periodo,
    '<p><b>' + p.nome + '</b> (' + p.setor + ') pediu férias de <b>' + periodo + '</b>.</p>' + (s.obs ? '<p>Observação: ' + s.obs + '</p>' : '') + alerta +
    '<p>Como chefia imediata, você precisa <b>aceitar ou recusar</b> no app.</p>', { aba: 'aprovacoes', texto: 'Aceitar ou recusar' });
  enviarSol_(emailsDoRH_(), '[DP · férias solicitadas] ' + p.nome + ' · ' + periodo,
    '<p><b>' + p.nome + '</b> pediu férias de <b>' + periodo + '</b>. Aguardando a aprovação de <b>' + p.chefia + '</b>.</p>' + alerta, null);
  enviarSol_(p.email, 'Recebemos seu pedido de férias · ' + periodo,
    '<p>Seu pedido de férias de <b>' + periodo + '</b> foi enviado para <b>' + p.chefia + '</b> aprovar. Você recebe outro e-mail com a resposta.</p>',
    { aba: 'pedidos', texto: 'Acompanhar' });
  return { id: s.id, periodo: periodo, chefia: p.chefia };
}

/** dados: { tipo, inicio, volta, obs } */
function appInformarAfastamento(ctx, dados) {
  const u = usuarioApp_(ctx);
  const p = dadosDoSolicitante_(u);
  const d = dados || {};
  const tipo = TIPOS_AFAST_APP.indexOf(d.tipo) > -1 && d.tipo !== 'Férias' ? d.tipo : '';
  if (!tipo) throw new Error('Escolha o tipo de afastamento.');
  const dias = validarPeriodo_(d.inicio, d.volta, 1);
  const trava = LockService.getDocumentLock();
  trava.waitLock(20000);
  let s;
  try {
    s = gravarSolicitacao_({ tipo: 'Afastamento', subtipo: tipo, matricula: p.matricula, nome: p.nome, email: p.email, chefia: p.chefia,
      inicio: d.inicio, volta: d.volta, dias: dias, obs: String(d.obs || '').trim().slice(0, 500), situacao: SIT_SOL.rh });
  } finally {
    trava.releaseLock();
  }
  const periodo = periodoTexto_(s);
  enviarSol_(emailsDoRH_(), '[DP · confirmar afastamento] ' + p.nome + ' · ' + tipo,
    '<p><b>' + p.nome + '</b> informou <b>' + tipo.toLowerCase() + '</b> de <b>' + periodo + '</b>.</p>' + (s.obs ? '<p>Observação: ' + s.obs + '</p>' : '') +
    '<p>Confira o documento e <b>confirme ou recuse</b> no app.</p>', { aba: 'aprovacoes', texto: 'Confirmar ou recusar' });
  if (p.chefia) enviarSol_(emailDoResponsavel_(p.chefia), '[Aviso] ' + p.nome + ' informou afastamento',
    '<p><b>' + p.nome + '</b> informou <b>' + tipo.toLowerCase() + '</b> de <b>' + periodo + '</b>. O DP vai conferir.</p>', null);
  enviarSol_(p.email, 'Recebemos o aviso de afastamento · ' + periodo,
    '<p>O DP recebeu o seu aviso de <b>' + tipo.toLowerCase() + '</b> (' + periodo + '). Se tiver atestado ou documento, anexe no pedido pelo app.</p>',
    { aba: 'pedidos', texto: 'Acompanhar' });
  return { id: s.id, periodo: periodo };
}

function appMinhasSolicitacoes(ctx) {
  const u = usuarioApp_(ctx);
  const email = String(u.emailPedidos).toLowerCase();
  return lerSolicitacoes_().filter(function (s) { return s.email === email; }).reverse().slice(0, 40)
    .map(function (s) { s.periodo = periodoTexto_(s); return s; });
}

/** O próprio colaborador desiste de uma solicitação que ainda não foi decidida. */
function appCancelarSolicitacao(ctx, id) {
  const u = usuarioApp_(ctx);
  const s = lerSolicitacoes_().filter(function (x) { return x.id === String(id); })[0];
  if (!s || s.email !== String(u.emailPedidos).toLowerCase()) throw new Error('Solicitação não encontrada.');
  if ([SIT_SOL.chefia, SIT_SOL.rh].indexOf(s.situacao) === -1) throw new Error('Esta solicitação já foi decidida. Fale com o DP.');
  const aba = abaSolicitacoes_();
  aba.getRange(s.linha, 12).setValue(SIT_SOL.cancelada);
  aba.getRange(s.linha, 14, 1, 2).setValues([[u.nome || u.email, chaveData_(new Date())]]);
  enviarSol_(emailsDoRH_().concat(s.tipo === 'Férias' ? [emailDoResponsavel_(s.chefia)] : []), '[Cancelada] ' + s.tipo + ' de ' + s.nome,
    '<p><b>' + s.nome + '</b> cancelou a solicitação ' + s.id + ' (' + periodoTexto_(s) + ').</p>', null);
  return true;
}

/* ================= APROVAR ================= */

function appAprovacoes(ctx) {
  const u = usuarioApp_(ctx);
  if (!temAprovacoes_(u) && !ehSuporte_(u.perfil)) throw new Error('Você não tem aprovações.');
  const todas = lerSolicitacoes_();
  const limite = chaveData_(somarDias_(new Date(), -60));
  const minhaVisao = function (s) {
    return pode_(u, 'rh') || ehChefiaDe_(u, s) || u.perfil === 'Coordenador' || ehSuporte_(u.perfil);
  };
  const add = function (s) { s.periodo = periodoTexto_(s); s.podeDecidir = podeDecidir_(u, s); return s; };
  return {
    pendentes: todas.filter(function (s) { return podeDecidir_(u, s); }).map(add),
    aguardandoOutros: todas.filter(function (s) { return minhaVisao(s) && !podeDecidir_(u, s) && [SIT_SOL.chefia, SIT_SOL.rh].indexOf(s.situacao) > -1; }).map(add),
    decididas: todas.filter(function (s) { return minhaVisao(s) && [SIT_SOL.aprovada, SIT_SOL.recusada, SIT_SOL.cancelada].indexOf(s.situacao) > -1 && s.decididaEm >= limite; })
      .reverse().slice(0, 50).map(add)
  };
}

function appDecidirSolicitacao(ctx, id, aceitar, motivo) {
  const u = usuarioApp_(ctx);
  motivo = String(motivo || '').trim().slice(0, 500);
  if (!aceitar && !motivo) throw new Error('Escreva o motivo da recusa: ele vai para o colaborador.');
  const trava = LockService.getDocumentLock();
  trava.waitLock(20000);
  let s, refPedido = '';
  try {
    s = lerSolicitacoes_().filter(function (x) { return x.id === String(id); })[0];
    if (!s) throw new Error('Solicitação não encontrada.');
    if (!podeDecidir_(u, s)) throw new Error(s.situacao === SIT_SOL.chefia ? 'Só a chefia imediata (' + s.chefia + ') decide estas férias.' : 'Esta solicitação já foi decidida ou não é sua.');
    const aba = abaSolicitacoes_();
    const quem = (u.nome || u.email) + (u.simulando ? ' (teste)' : '');
    aba.getRange(s.linha, 12).setValue(aceitar ? SIT_SOL.aprovada : SIT_SOL.recusada);
    aba.getRange(s.linha, 14, 1, 3).setValues([[quem, chaveData_(new Date()), aceitar ? '' : motivo]]);

    if (aceitar) {
      // Entra no calendário (aba Afastamentos)
      const af = planilha_().getSheetByName('Afastamentos');
      const linhaAf = proximaLinhaVazia_(af);
      af.getRange(linhaAf, 1).setNumberFormat('@').setValue(s.matricula);
      af.getRange(linhaAf, 3, 1, 5).setValues([[s.tipo === 'Férias' ? 'Férias' : s.subtipo, s.inicio, s.volta, '',
        (s.tipo === 'Férias' ? 'Aprovadas por ' : 'Confirmado pelo DP: ') + quem + ' (' + s.id + ')' + (s.obs ? ' · ' + s.obs : '')]]);

      // Férias aprovadas: pedido automático ao DP (aparece em "Meus pedidos ao DP" do colaborador)
      if (s.tipo === 'Férias') {
        const cfg = lerConfig_();
        const abaP = planilha_().getSheetByName(ABA_PRAZOS);
        const linha = proximaLinhaVazia_(abaP);
        refPedido = 'PD|' + s.email + '|' + Date.now();
        const inicio = dataDeTexto_(s.inicio);
        const prazo = diaUtilAnterior_(somarDias_(inicio, -2), lerFeriados_());
        abaP.getRange(linha, COL.TIPO, 1, 5).setValues([[TIPO_PESSOAL, 'Pedido de ' + s.nome + ' (mat. ' + s.matricula + ')', 'Férias',
          'Férias aprovadas: ' + periodoTexto_(s) + '. Emitir aviso e recibo de férias e programar o pagamento', cfg.responsavelRH || '']]);
        abaP.getRange(linha, COL.PRAZO).setValue(chaveData_(prazo < new Date() ? new Date() : prazo));
        abaP.getRange(linha, COL.STATUS, 1, 5).setValues([['Pendente', 'Alta',
          'Gerado pela aprovação ' + s.id + ' (' + quem + '). O pagamento das férias deve ser feito até 2 dias antes do início.', '', 'App web - pedido ao DP']]);
        abaP.getRange(linha, COL.RECEBIDO).setValue(chaveData_(new Date()));
        abaP.getRange(linha, COL.REFERENCIA).setValue(refPedido);
        aba.getRange(s.linha, 17).setValue(refPedido);
        registrarLinhaTempo_({ ref: refPedido, tarefa: 'Férias aprovadas' }, u, 'Alteração', 'Férias aprovadas por ' + quem + ' (' + s.id + ')');
      }
    }
    historicoApp_('Solicitações', s.id + ' - ' + s.nome, aceitar ? 'Aprovada' : 'Recusada', s.situacao, aceitar ? 'Aprovada' : 'Recusada: ' + motivo, u);
  } finally {
    trava.releaseLock();
  }

  const periodo = periodoTexto_(s);
  if (s.tipo === 'Férias') {
    if (aceitar) {
      enviarSol_(s.email, '✅ Férias aprovadas e agendadas · ' + periodo,
        '<p>Suas férias de <b>' + periodo + '</b> foram <b>aprovadas</b> por ' + (u.nome || u.email) + ' e já estão no calendário.</p>' +
        '<p>O DP recebeu um pedido para emitir o aviso e o recibo e programar o pagamento. Você acompanha em <b>Meus pedidos ao DP</b>.</p>',
        { aba: 'pedidos', texto: 'Ver meus pedidos' });
      enviarSol_(emailsDoRH_(), '[DP · férias aprovadas] ' + s.nome + ' · ' + periodo,
        '<p>As férias de <b>' + s.nome + '</b> (' + periodo + ') foram aprovadas por ' + (u.nome || u.email) + ' e já estão no calendário.</p>' +
        '<p>Foi criado um pedido em <b>Pedidos ao DP</b> para emitir aviso, recibo e pagamento.</p>', { aba: 'pedidosrh', texto: 'Abrir Pedidos ao DP' });
    } else {
      enviarSol_(s.email, '❌ Férias não aprovadas · ' + periodo,
        '<p>Seu pedido de férias de <b>' + periodo + '</b> foi <b>recusado</b> por ' + (u.nome || u.email) + '.</p><p>Motivo: ' + motivo + '</p>' +
        '<p>Converse com sua chefia e, se for o caso, faça um novo pedido com outras datas.</p>', { aba: 'pedidos', texto: 'Fazer novo pedido' });
      enviarSol_(emailsDoRH_(), '[DP · férias recusadas] ' + s.nome, '<p>As férias de ' + s.nome + ' (' + periodo + ') foram recusadas. Motivo: ' + motivo + '</p>', null);
    }
  } else {
    enviarSol_([s.email].concat(s.chefia ? [emailDoResponsavel_(s.chefia)] : []),
      (aceitar ? '✅ Afastamento registrado · ' : '❌ Afastamento não confirmado · ') + s.nome,
      aceitar ? '<p>O afastamento (' + s.subtipo.toLowerCase() + ') de <b>' + s.nome + '</b> de <b>' + periodo + '</b> foi confirmado pelo DP e está no calendário.</p>'
              : '<p>O DP não confirmou o afastamento de ' + s.nome + ' (' + periodo + '). Motivo: ' + motivo + '</p>', { aba: 'pedidos', texto: 'Abrir o app' });
  }
  return { id: s.id, aprovada: !!aceitar };
}

/* ================= CALENDÁRIO: férias e afastamentos que a pessoa pode ver ================= */

function ausenciasVisiveis_(u, ano, mes) {
  const ver = pode_(u, 'rh') || pode_(u, 'painel');
  const minhaMat = u.pessoa ? u.pessoa.matricula : '';
  const nome = String(u.nome || '').toLowerCase();
  const pessoas = {};
  const abaP = planilha_().getSheetByName('Pessoas');
  if (abaP.getLastRow() >= 2) abaP.getRange(2, 1, abaP.getLastRow() - 1, 6).getValues().forEach(function (r) {
    if (String(r[0]).trim()) pessoas[String(r[0]).trim()] = { nome: String(r[1]), setor: String(r[3] || '').trim(), chefia: String(r[5] || '').toLowerCase() };
  });
  const ini = ano + '-' + ('0' + mes).slice(-2) + '-01';
  const fim = ano + '-' + ('0' + mes).slice(-2) + '-' + ('0' + new Date(ano, mes, 0).getDate()).slice(-2);
  const af = planilha_().getSheetByName('Afastamentos');
  const lista = [];
  if (af && af.getLastRow() >= 2) af.getRange(2, 1, af.getLastRow() - 1, 6).getValues().forEach(function (r) {
    const mat = String(r[0]).trim();
    if (!mat || !(r[3] instanceof Date)) return;
    const p = pessoas[mat] || { nome: 'Matrícula ' + mat, chefia: '' };
    if (!(ver || mat === minhaMat || (nome && p.chefia === nome))) return;
    const de = chaveData_(r[3]);
    const volta = r[5] instanceof Date ? r[5] : (r[4] instanceof Date ? r[4] : null);
    const ate = volta ? chaveData_(somarDias_(volta, -1)) : '9999-12-31';
    if (de > fim || ate < ini) return;
    lista.push({ nome: p.nome, setor: p.setor || '', tipo: String(r[2] || 'Afastamento'), de: de, ate: ate === '9999-12-31' ? '' : ate, minha: mat === minhaMat });
  });
  return lista;
}
