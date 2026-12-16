/**
 * DEPARTAMENTOS, COMPROMISSOS PARTICULARES E ANIVERSARIANTES
 *
 * Departamento: escolhido no login (e trocado no cabeçalho). Vai em toda chamada como ctx.dep.
 *   Vazio = todos os departamentos. Filtra painel, calendário, DP e o bloco "Meu departamento".
 *   As permissões de cada perfil continuam valendo: o departamento só filtra o que a pessoa já podia ver.
 *
 * Compromisso particular: a pessoa registra dia e horário (sem motivo, é particular).
 *   - aparece para todos no calendário do app como "Ausente";
 *   - a pessoa recebe um convite de agenda (.ics) que bloqueia o horário na Google Agenda dela,
 *     para ninguém marcar reunião (cancelar no app manda o cancelamento do convite);
 *   - a chefia imediata e o DP recebem um aviso por e-mail (não precisa aprovação).
 *   Aba "Compromissos": A ID | B Nome | C E-mail | D Setor | E Data | F Início | G Fim | H Dia inteiro |
 *     I Situação | J Registrado em | K Versão do convite
 *
 * Aniversariantes: vem da aba Pessoas (Data de nascimento, opcional). Todo dia a rotina diária manda
 *   um recado para toda a equipe. No app aparecem só dia e mês (nunca o ano nem a idade).
 */

const ABA_COMPROMISSOS = 'Compromissos';
const COLS_COMP = 11;
/** Ordem em que os departamentos aparecem no login (outros nomes vêm depois, em ordem alfabética). */
const ORDEM_DEPARTAMENTOS = ['Departamento Pessoal (DP)', 'TI', 'Coordenadores', 'Colaboradores'];
const SIT_COMP = { agendado: 'Agendado', cancelado: 'Cancelado' };

/* ================= DEPARTAMENTOS ================= */

/** Todos os setores conhecidos: coluna Setor da Equipe e da aba Pessoas. */
function setoresConhecidos_() {
  const s = {};
  lerEquipeApp_().forEach(function (p) { if (p.setor) s[p.setor] = true; });
  const aba = planilha_().getSheetByName('Pessoas');
  if (aba && aba.getLastRow() >= 2) aba.getRange(2, 4, aba.getLastRow() - 1, 1).getValues()
    .forEach(function (r) { const v = String(r[0] || '').trim(); if (v) s[v] = true; });
  return Object.keys(s).sort(function (a, b) {
    const ia = ORDEM_DEPARTAMENTOS.indexOf(a), ib = ORDEM_DEPARTAMENTOS.indexOf(b);
    return (ia === -1 ? 99 : ia) - (ib === -1 ? 99 : ib) || a.localeCompare(b);
  });
}

/** "Todos os departamentos" desligado por enquanto: cada pessoa escolhe um departamento. Para religar, troque para true. */
const PERMITIR_TODOS_DEPARTAMENTOS = false;

/** Lista para a tela de login (sem login: só os nomes dos setores). */
function appDepartamentos() { return { lista: setoresConhecidos_(), todos: PERMITIR_TODOS_DEPARTAMENTOS }; }

/** Departamento escolhido nesta sessão ('' = todos). Valor desconhecido vira "todos". */
function depDoCtx_(ctx) {
  const d = String(ctx && ctx.dep || '').trim();
  return d && setoresConhecidos_().indexOf(d) > -1 ? d : '';
}

/** nome (minúsculo) -> setor, pela Equipe e pela aba Pessoas. */
function mapaSetorPorNome_() {
  const m = {};
  const aba = planilha_().getSheetByName('Pessoas');
  if (aba && aba.getLastRow() >= 2) aba.getRange(2, 1, aba.getLastRow() - 1, 7).getValues().forEach(function (r) {
    const nome = String(r[1] || '').trim().toLowerCase();
    if (nome && String(r[3] || '').trim()) m[nome] = String(r[3]).trim();
  });
  lerEquipeApp_().forEach(function (p) { if (p.setor) m[p.nome.toLowerCase()] = p.setor; });
  return m;
}

/** Filtra demandas pelo setor do responsável (sem responsável só aparece em "todos"). */
function filtrarPorDep_(itens, dep) {
  if (!dep) return itens;
  const m = mapaSetorPorNome_();
  return itens.filter(function (it) { return it.responsavel && m[it.responsavel.toLowerCase()] === dep; });
}

/** Números do departamento (sem nomes), para o "Meu painel" de qualquer pessoa. */
function resumoDepartamento_(dep) {
  const itens = filtrarPorDep_(lerPrazosApp_(), dep).filter(function (it) { return it.status !== 'Cancelado'; });
  const abertos = itens.filter(function (it) { return it.aberto; });
  const mes = chaveData_(new Date()).slice(0, 7);
  const entregues = itens.filter(function (it) { return it.concluido && /conclu/i.test(it.status) && it.concluido.slice(0, 7) === mes; });
  const comPrazo = entregues.filter(function (it) { return it.prazo; });
  const noPrazo = comPrazo.filter(function (it) { return it.concluido <= it.prazo; });
  return {
    departamento: dep || 'Todos os departamentos',
    abertas: abertos.length,
    atrasadas: abertos.filter(function (it) { return it.situacao === 'Atrasado'; }).length,
    vencendo: abertos.filter(function (it) { return it.situacao === 'Vence em breve'; }).length,
    entreguesMes: entregues.length,
    percentualNoPrazo: comPrazo.length ? Math.round(100 * noPrazo.length / comPrazo.length) : null
  };
}

/* ================= ANIVERSARIANTES ================= */

/** Pessoas ativas com data de nascimento: [{nome, setor, mes, dia, email}] (sem o ano). */
function lerAniversarios_() {
  const aba = planilha_().getSheetByName('Pessoas');
  if (!aba || aba.getLastRow() < 2) return [];
  return aba.getRange(2, 1, aba.getLastRow() - 1, 13).getValues().filter(function (r) {
    return String(r[1]).trim() && r[8] instanceof Date && !(r[12] instanceof Date);
  }).map(function (r) {
    const iso = chaveData_(r[8]);
    return { nome: String(r[1]).trim(), setor: String(r[3] || '').trim(), mes: Number(iso.slice(5, 7)), dia: Number(iso.slice(8, 10)),
             email: String(r[6] || '').trim().toLowerCase() };
  });
}

/** Dia em que o aniversário é comemorado no ano (29/02 vira 28/02 fora do ano bissexto). */
function diaDoAniversario_(a, ano) {
  if (a.mes === 2 && a.dia === 29 && new Date(ano, 1, 29).getMonth() !== 1) return 28;
  return a.dia;
}

function aniversariantesDoMes_(ano, mes, dep) {
  return lerAniversarios_().filter(function (a) { return a.mes === mes && (!dep || a.setor === dep); })
    .map(function (a) { return { nome: a.nome, setor: a.setor, dia: diaDoAniversario_(a, ano),
      data: ano + '-' + ('0' + mes).slice(-2) + '-' + ('0' + diaDoAniversario_(a, ano)).slice(-2) }; })
    .sort(function (x, y) { return x.dia - y.dia || x.nome.localeCompare(y.nome); });
}

/** Rotina diária: um recado para toda a equipe no dia do aniversário (uma vez por dia). */
function avisarAniversariantes_() {
  const hoje = chaveData_(new Date());
  const props = PropertiesService.getScriptProperties();
  if (props.getProperty('aniv:' + hoje)) return 0;
  const ano = Number(hoje.slice(0, 4)), mes = Number(hoje.slice(5, 7)), dia = Number(hoje.slice(8, 10));
  const hojeAniv = lerAniversarios_().filter(function (a) { return a.mes === mes && diaDoAniversario_(a, ano) === dia; });
  if (!hojeAniv.length) { props.setProperty('aniv:' + hoje, '0'); return 0; }
  const todos = lerEquipeApp_().filter(function (p) { return p.ativo && emailValido_(p.email); }).map(function (p) { return p.email; });
  hojeAniv.forEach(function (a) { if (emailValido_(a.email) && todos.indexOf(a.email) === -1) todos.push(a.email); });
  if (!todos.length) return 0;
  const nomes = hojeAniv.map(function (a) { return a.nome + (a.setor ? ' (' + a.setor + ')' : ''); });
  const lista = nomes.length === 1 ? nomes[0] : nomes.slice(0, -1).join(', ') + ' e ' + nomes[nomes.length - 1];
  const url = urlApp_();
  MailApp.sendEmail({
    to: todos[0], bcc: todos.slice(1).join(','), name: 'DP - Controle de Prazos',
    subject: '🎂 Hoje é aniversário de ' + hojeAniv.map(function (a) { return a.nome; }).join(', ') + '!',
    htmlBody: '<div style="font-family:Arial;font-size:15px;text-align:center;padding:18px">' +
      '<div style="font-size:46px">🎂🎉</div><h2 style="color:#1F3864;margin:8px 0">Feliz aniversário!</h2>' +
      '<p>Hoje é dia de comemorar ' + (hojeAniv.length > 1 ? 'os aniversários de ' : 'o aniversário de ') + '<b>' + lista + '</b>.</p>' +
      '<p>Deixe o seu recado de parabéns! 🥳</p>' +
      (url ? '<p style="font-size:12px;color:#777"><a href="' + url + '?aba=calendario">Ver os aniversariantes do mês no app</a></p>' : '') + '</div>'
  });
  props.setProperty('aniv:' + hoje, String(hojeAniv.length));
  return hojeAniv.length;
}

/* ================= COMPROMISSOS PARTICULARES ================= */

function abaCompromissos_() {
  const ss = planilha_();
  let aba = ss.getSheetByName(ABA_COMPROMISSOS);
  if (!aba) {
    aba = ss.insertSheet(ABA_COMPROMISSOS);
    aba.getRange(1, 1, 1, COLS_COMP).setValues([['ID', 'Nome', 'E-mail', 'Setor', 'Data', 'Início', 'Fim', 'Dia inteiro', 'Situação', 'Registrado em', 'Versão do convite']])
      .setFontWeight('bold').setBackground('#1F3864').setFontColor('#ffffff');
    aba.setFrozenRows(1);
    aba.getRange('F:G').setNumberFormat('@'); // horários como texto (evita a conversão para hora do Sheets)
  }
  return aba;
}

function horaTexto_(v) {
  if (v instanceof Date) return Utilities.formatDate(v, fuso_(), 'HH:mm');
  return String(v || '').trim();
}

function lerCompromissos_() {
  const aba = abaCompromissos_();
  if (aba.getLastRow() < 2) return [];
  return aba.getRange(2, 1, aba.getLastRow() - 1, COLS_COMP).getValues().map(function (r, i) {
    return { linha: i + 2, id: String(r[0]), nome: String(r[1]), email: String(r[2]).toLowerCase(), setor: String(r[3] || ''),
             data: r[4] instanceof Date ? chaveData_(r[4]) : String(r[4] || ''), inicio: horaTexto_(r[5]), fim: horaTexto_(r[6]),
             diaInteiro: r[7] === true || String(r[7]).toLowerCase() === 'sim', situacao: String(r[8] || ''), versao: Number(r[10]) || 0 };
  }).filter(function (c) { return c.id; });
}

function horarioCompromisso_(c) {
  return formatar_(dataDeTexto_(c.data)) + (c.diaInteiro ? ' (dia inteiro)' : ', das ' + c.inicio + ' às ' + c.fim);
}

/** Convite de agenda (iCalendar). A Google Agenda mostra o horário como ocupado. */
function conviteIcs_(c, cancelar) {
  const organizador = (function () {
    try { return Session.getEffectiveUser().getEmail(); } catch (e) { return ''; }
  })() || lerConfig_().emailManutencao || c.email;
  const utc = function (dataIso, hora) {
    const p = dataIso.split('-').map(Number), h = hora.split(':').map(Number);
    // Horário de Brasília (UTC-3, sem horário de verão desde 2019)
    return Utilities.formatDate(new Date(Date.UTC(p[0], p[1] - 1, p[2], h[0] + 3, h[1])), 'UTC', "yyyyMMdd'T'HHmmss'Z'");
  };
  const dia = function (iso) { return iso.replace(/-/g, ''); };
  const seguinte = chaveData_(somarDias_(dataDeTexto_(c.data), 1));
  const linhas = [
    'BEGIN:VCALENDAR', 'PRODID:-//DP Controle de Prazos//PT-BR', 'VERSION:2.0', 'CALSCALE:GREGORIAN', 'METHOD:' + (cancelar ? 'CANCEL' : 'REQUEST'),
    'BEGIN:VEVENT', 'UID:' + c.id + '@controle-de-prazos', 'DTSTAMP:' + Utilities.formatDate(new Date(), 'UTC', "yyyyMMdd'T'HHmmss'Z'"),
    c.diaInteiro ? 'DTSTART;VALUE=DATE:' + dia(c.data) : 'DTSTART:' + utc(c.data, c.inicio),
    c.diaInteiro ? 'DTEND;VALUE=DATE:' + dia(seguinte) : 'DTEND:' + utc(c.data, c.fim),
    'SUMMARY:Ausente - compromisso particular', 'DESCRIPTION:Registrado no app Controle de Prazos. Horário bloqueado para reuniões.',
    'TRANSP:OPAQUE', 'CLASS:PRIVATE', 'SEQUENCE:' + c.versao, 'STATUS:' + (cancelar ? 'CANCELLED' : 'CONFIRMED'),
    'ORGANIZER;CN=DP - Controle de Prazos:mailto:' + organizador,
    'ATTENDEE;CN=' + c.nome.replace(/[;:,]/g, ' ') + ';ROLE=REQ-PARTICIPANT;PARTSTAT=ACCEPTED;RSVP=FALSE:mailto:' + c.email,
    'END:VEVENT', 'END:VCALENDAR'
  ];
  return Utilities.newBlob(linhas.join('\r\n') + '\r\n', 'text/calendar; method=' + (cancelar ? 'CANCEL' : 'REQUEST') + '; charset=UTF-8', 'convite.ics');
}

function enviarConviteCompromisso_(c, cancelar) {
  if (!emailValido_(c.email)) return false;
  try {
    MailApp.sendEmail({
      to: c.email, name: 'DP - Controle de Prazos',
      subject: (cancelar ? 'Cancelado: ' : '') + 'Ausente - compromisso particular · ' + horarioCompromisso_(c),
      htmlBody: '<div style="font-family:Arial;font-size:14px">' + (cancelar
        ? '<p>O seu compromisso particular de <b>' + horarioCompromisso_(c) + '</b> foi cancelado e o horário foi liberado na agenda.</p>'
        : '<p>Seu compromisso particular de <b>' + horarioCompromisso_(c) + '</b> foi registrado.</p>' +
          '<p>O horário aparece como <b>ocupado</b> na sua Google Agenda, para ninguém marcar reunião, e como <b>ausente</b> no calendário do app. ' +
          'Se o evento não aparecer sozinho na agenda, abra o convite anexo e clique em <b>Sim</b>.</p>') + '</div>',
      attachments: [conviteIcs_(c, cancelar)]
    });
    return true;
  } catch (e) { registrarErro_('convite de agenda', e); return false; }
}

function chefiaDoEmail_(email) {
  const aba = planilha_().getSheetByName('Pessoas');
  if (!aba || aba.getLastRow() < 2) return '';
  const r = aba.getRange(2, 1, aba.getLastRow() - 1, 7).getValues()
    .filter(function (x) { return String(x[6]).trim().toLowerCase() === email; })[0];
  return r ? String(r[5] || '').trim() : '';
}

/** dados: { data: 'yyyy-mm-dd', diaInteiro: bool, inicio: 'HH:MM', fim: 'HH:MM' } */
function appNovoCompromisso(ctx, dados) {
  const u = usuarioApp_(ctx);
  if (!u.equipe || !emailValido_(u.emailPedidos)) throw new Error('Seu acesso não está ligado a um nome da Equipe.');
  const d = dados || {};
  const data = String(d.data || '');
  if (!/^\d{4}-\d{2}-\d{2}$/.test(data)) throw new Error('Informe o dia do compromisso.');
  if (data < chaveData_(new Date())) throw new Error('O dia do compromisso já passou.');
  const diaInteiro = d.diaInteiro === true;
  const hora = /^([01]\d|2[0-3]):[0-5]\d$/;
  const inicio = diaInteiro ? '' : String(d.inicio || ''), fim = diaInteiro ? '' : String(d.fim || '');
  if (!diaInteiro) {
    if (!hora.test(inicio) || !hora.test(fim)) throw new Error('Informe o horário de início e de fim (ex.: 14:00).');
    if (fim <= inicio) throw new Error('O horário de fim precisa ser depois do início.');
    if (data === chaveData_(new Date()) && fim <= Utilities.formatDate(new Date(), fuso_(), 'HH:mm')) throw new Error('Esse horário de hoje já passou.');
  }
  const email = String(u.emailPedidos).toLowerCase();
  const conflito = lerCompromissos_().filter(function (c) {
    return c.email === email && c.situacao === SIT_COMP.agendado && c.data === data &&
      (c.diaInteiro || diaInteiro || (c.inicio < fim && inicio < c.fim));
  })[0];
  if (conflito) throw new Error('Você já tem um compromisso nesse horário (' + horarioCompromisso_(conflito) + ').');
  const setor = (lerEquipeApp_().filter(function (p) { return p.email === email; })[0] || {}).setor || '';

  const trava = LockService.getDocumentLock();
  trava.waitLock(20000);
  let c;
  try {
    const aba = abaCompromissos_();
    const props = PropertiesService.getScriptProperties();
    const n = Number(props.getProperty('compromissoSeq') || 0) + 1;
    props.setProperty('compromissoSeq', String(n));
    c = { id: 'CMP-' + ('000' + n).slice(-4), nome: u.nome, email: email, setor: setor, data: data, inicio: inicio, fim: fim,
          diaInteiro: diaInteiro, situacao: SIT_COMP.agendado, versao: 0 };
    const linha = aba.getLastRow() + 1;
    aba.getRange(linha, 6, 1, 2).setNumberFormat('@');
    aba.getRange(linha, 1, 1, COLS_COMP).setValues([[c.id, c.nome, c.email, c.setor, dataDeTexto_(data), inicio, fim,
      diaInteiro ? 'Sim' : 'Não', c.situacao, new Date(), 0]]);
  } finally {
    trava.releaseLock();
  }
  const convite = enviarConviteCompromisso_(c, false);
  const chefia = chefiaDoEmail_(email);
  const avisar = emailsDoRH_().concat(chefia ? [emailDoResponsavel_(chefia)] : []).filter(function (e) { return e && e !== email; });
  enviarSol_(avisar, '[Aviso] ' + c.nome + ' estará ausente · ' + horarioCompromisso_(c),
    '<p><b>' + c.nome + '</b>' + (setor ? ' (' + setor + ')' : '') + ' registrou um <b>compromisso particular</b> e estará ausente em <b>' +
    horarioCompromisso_(c) + '</b>.</p><p>O horário está bloqueado para reuniões. Não é preciso aprovar.</p>', { aba: 'calendario', texto: 'Ver no calendário' });
  return { id: c.id, horario: horarioCompromisso_(c), convite: convite };
}

function appCancelarCompromisso(ctx, id) {
  const u = usuarioApp_(ctx);
  const c = lerCompromissos_().filter(function (x) { return x.id === String(id); })[0];
  const email = String(u.emailPedidos).toLowerCase();
  if (!c || (c.email !== email && !pode_(u, 'rh'))) throw new Error('Compromisso não encontrado.');
  if (c.situacao !== SIT_COMP.agendado) throw new Error('Este compromisso já foi cancelado.');
  const aba = abaCompromissos_();
  c.versao++;
  aba.getRange(c.linha, 9).setValue(SIT_COMP.cancelado);
  aba.getRange(c.linha, 11).setValue(c.versao);
  enviarConviteCompromisso_(c, true);
  const chefia = chefiaDoEmail_(c.email);
  enviarSol_(emailsDoRH_().concat(chefia ? [emailDoResponsavel_(chefia)] : []).filter(function (e) { return e && e !== email; }),
    '[Cancelado] Ausência de ' + c.nome + ' · ' + horarioCompromisso_(c),
    '<p>A ausência de <b>' + c.nome + '</b> em <b>' + horarioCompromisso_(c) + '</b> foi cancelada. O horário está livre de novo.</p>', null);
  return true;
}

/** Compromissos agendados do mês, para todos (sem motivo: só quem, quando e o setor). */
function compromissosDoMes_(u, ano, mes, dep) {
  const chave = ano + '-' + ('0' + mes).slice(-2);
  const email = String(u.emailPedidos || '').toLowerCase();
  return lerCompromissos_().filter(function (c) {
    return c.situacao === SIT_COMP.agendado && c.data.slice(0, 7) === chave && (!dep || c.setor === dep);
  }).map(function (c) {
    return { id: c.id, nome: c.nome, setor: c.setor, data: c.data, inicio: c.inicio, fim: c.fim, diaInteiro: c.diaInteiro,
             meu: !!email && c.email === email, podeCancelar: (!!email && c.email === email) || pode_(u, 'rh') };
  }).sort(function (a, b) { return (a.data + a.inicio).localeCompare(b.data + b.inicio); });
}

/** Menu da planilha: manda hoje o recado de aniversário (se ainda não foi). */
function avisarAniversariantesAgora() {
  exigirPlanilha_();
  const n = avisarAniversariantes_();
  SpreadsheetApp.getUi().alert(n ? 'Recado de aniversário enviado (' + n + ' aniversariante(s) hoje).' : 'Nenhum recado enviado: não há aniversariante hoje ou o recado de hoje já foi.');
}
