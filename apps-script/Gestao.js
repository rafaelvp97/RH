/**
 * Contratos, certidões, acessos, gráficos e calendário de ausências do DP, e exportação.
 *
 * Abas da planilha usadas aqui:
 *  - Contratos: A Nº | B Cliente/Órgão | C Objeto | D Início | E Fim da vigência | F Valor | G Gestor |
 *               H Pode prorrogar? | I Avisar com antecedência (dias) | J Encerrado? | K Observações | L Situação* | M Dias*
 *  - Certidões: A Certidão | B Órgão emissor | C Número | D Emissão | E Validade | F Responsável | G Site |
 *               H Avisar com antecedência (dias) | I Observações | J Situação* | K Dias*
 *  (* fórmulas: o código nunca escreve nelas)
 */

const ABA_CONTRATOS = 'Contratos';
const ABA_CERTIDOES = 'Certidões';
const ANTECEDENCIA_CONTRATO = 90;
const ANTECEDENCIA_CERTIDAO = 10;

/* ================= AUTOMAÇÃO DIÁRIA ================= */

/** Cria na aba Prazos a renovação de contratos e certidões que estão perto de vencer. */
function gerarPrazosContratosCertidoes_() {
  const ss = planilha_();
  const abaPrazos = ss.getSheetByName(ABA_PRAZOS);
  const existentes = referenciasExistentes_(abaPrazos);
  const hoje = new Date(); hoje.setHours(0, 0, 0, 0);
  const eventos = [];

  lerContratos_().forEach(function (c) {
    if (c.encerrado || !c.fimData || /\(exemplo\)/i.test(c.numero + c.cliente)) return;
    const ant = c.antecedencia || ANTECEDENCIA_CONTRATO;
    if ((c.fimData - hoje) / 86400000 > ant) return;
    eventos.push({
      ref: 'CT|' + c.numero + '|' + chaveData_(c.fimData), tipo: 'Contrato', processo: 'Contrato ' + c.numero,
      orgao: c.cliente || '-', resp: c.gestor, prazo: c.fimData, prioridade: 'Alta',
      tarefa: (c.prorrogavel === 'Não' ? 'Contrato ' + c.numero + ' termina em ' + formatar_(c.fimData) + ': preparar o encerramento ou nova contratação'
        : 'Contrato ' + c.numero + ' vence em ' + formatar_(c.fimData) + ': decidir e formalizar a prorrogação ou aditivo') +
        (c.objeto ? ' (' + c.objeto.slice(0, 80) + ')' : ''),
      obs: 'Criado automaticamente pela aba Contratos.', origem: 'Aba Contratos'
    });
  });

  lerCertidoes_().forEach(function (c) {
    if (!c.validadeData || /\(exemplo\)/i.test(c.nome)) return;
    const ant = c.antecedencia || ANTECEDENCIA_CERTIDAO;
    if ((c.validadeData - hoje) / 86400000 > ant) return;
    eventos.push({
      ref: 'CE|' + c.nome + '|' + chaveData_(c.validadeData), tipo: 'Documento / Certidão', processo: c.nome,
      orgao: c.orgao || '-', resp: c.responsavel, prazo: c.validadeData, prioridade: 'Alta',
      tarefa: 'Renovar a certidão "' + c.nome + '" (vence em ' + formatar_(c.validadeData) + ') e atualizar a aba Certidões',
      obs: 'Criado automaticamente pela aba Certidões.' + (c.site ? ' Site: ' + c.site : ''), origem: 'Aba Certidões'
    });
  });

  let criados = 0;
  const cfg = lerConfig_();
  eventos.forEach(function (ev) {
    if (existentes[ev.ref]) return;
    const resp = ev.resp || cfg.responsavelPadrao || '';
    const linha = proximaLinhaVazia_(abaPrazos);
    abaPrazos.getRange(linha, COL.TIPO, 1, 5).setValues([[ev.tipo, ev.processo, ev.orgao, ev.tarefa, resp]]);
    abaPrazos.getRange(linha, COL.PRAZO).setValue(chaveData_(ev.prazo));
    abaPrazos.getRange(linha, COL.STATUS, 1, 5).setValues([[
      'Pendente', ev.prioridade, ev.obs, resp ? '' : 'Novo: aguardando resumo', ev.origem
    ]]);
    abaPrazos.getRange(linha, COL.RECEBIDO).setValue(chaveData_(new Date()));
    abaPrazos.getRange(linha, COL.REFERENCIA).setValue(ev.ref);
    existentes[ev.ref] = true;
    if (resp) avisarNovaDemanda_(resp, { tipo: ev.tipo, processo: ev.processo, assunto: ev.tarefa, prazo: formatar_(ev.prazo), ref: ev.ref });
    criados++;
  });
  return criados;
}

/* ================= LEITURA ================= */

function lerContratos_() {
  const aba = planilha_().getSheetByName(ABA_CONTRATOS);
  if (!aba || aba.getLastRow() < 2) return [];
  const n = aba.getLastRow() - 1;
  const v = aba.getRange(2, 1, n, 13).getValues();
  const t = aba.getRange(2, 1, n, 13).getDisplayValues();
  const lista = [];
  v.forEach(function (r, i) {
    if (!String(r[0]).trim()) return;
    lista.push({
      linha: i + 2, numero: String(r[0]).trim(), cliente: String(r[1] || ''), objeto: String(r[2] || ''),
      inicio: r[3] instanceof Date ? chaveData_(r[3]) : '', fim: r[4] instanceof Date ? chaveData_(r[4]) : '',
      fimData: r[4] instanceof Date ? r[4] : null, fimTexto: t[i][4], inicioTexto: t[i][3],
      valor: r[5] === '' ? '' : Number(r[5]), valorTexto: t[i][5], gestor: String(r[6] || ''),
      prorrogavel: String(r[7] || ''), antecedencia: Number(r[8]) || '', encerrado: r[9] === true,
      obs: String(r[10] || ''), situacao: t[i][11], dias: t[i][12] === '' ? null : Number(r[12])
    });
  });
  return lista;
}

function lerCertidoes_() {
  const aba = planilha_().getSheetByName(ABA_CERTIDOES);
  if (!aba || aba.getLastRow() < 2) return [];
  const n = aba.getLastRow() - 1;
  const v = aba.getRange(2, 1, n, 11).getValues();
  const t = aba.getRange(2, 1, n, 11).getDisplayValues();
  const lista = [];
  v.forEach(function (r, i) {
    if (!String(r[0]).trim()) return;
    lista.push({
      linha: i + 2, nome: String(r[0]).trim(), orgao: String(r[1] || ''), numero: String(r[2] || ''),
      emissao: r[3] instanceof Date ? chaveData_(r[3]) : '', validade: r[4] instanceof Date ? chaveData_(r[4]) : '',
      validadeData: r[4] instanceof Date ? r[4] : null, emissaoTexto: t[i][3], validadeTexto: t[i][4],
      responsavel: String(r[5] || ''), site: String(r[6] || ''), antecedencia: Number(r[7]) || '',
      obs: String(r[8] || ''), situacao: t[i][9], dias: t[i][10] === '' ? null : Number(r[10])
    });
  });
  return lista;
}

function semDatas_(o) {
  const c = {};
  Object.keys(o).forEach(function (k) { if (!(o[k] instanceof Date)) c[k] = o[k]; });
  return c;
}

/* ================= APP: CONTRATOS E CERTIDÕES ================= */

function podeVerContratos_(u) { return pode_(u, 'contratos'); }

function appContratosCertidoes(simular) {
  const u = usuarioApp_(simular);
  if (!podeVerContratos_(u)) throw new Error('Seu perfil não tem acesso a contratos e certidões.');
  const contratos = lerContratos_().map(semDatas_);
  const certidoes = lerCertidoes_().map(semDatas_);
  const contar = function (lista, s) { return lista.filter(function (x) { return x.situacao === s; }).length; };
  return {
    contratos: contratos, certidoes: certidoes,
    podeEditarContratos: pode_(u, 'editarQualquerPrazo'),
    kpis: {
      vigentes: contar(contratos, 'Vigente') + contar(contratos, 'Vence em breve'),
      contratosVencendo: contar(contratos, 'Vence em breve'), contratosVencidos: contar(contratos, 'Vencido'),
      certValidas: contar(certidoes, 'Válida') + contar(certidoes, 'Vence em breve'),
      certVencendo: contar(certidoes, 'Vence em breve'), certVencidas: contar(certidoes, 'Vencida') + contar(certidoes, 'Sem data')
    }
  };
}

function validarIso_(v, rotulo) {
  if (v && !/^\d{4}-\d{2}-\d{2}$/.test(String(v))) throw new Error('Data inválida em ' + rotulo + '.');
  return v || '';
}

/** dados: { numero, cliente, objeto, inicio, fim, valor, gestor, prorrogavel, antecedencia, encerrado, obs, numeroOriginal } */
function appSalvarContrato(simular, linha, dados) {
  const u = usuarioApp_(simular);
  exigir_(u, 'editarQualquerPrazo');
  const d = dados || {};
  const numero = String(d.numero || '').trim();
  if (!numero) throw new Error('Informe o número do contrato.');
  const gestor = String(d.gestor || '').trim();
  if (gestor && lerEquipeApp_().map(function (p) { return p.nome; }).indexOf(gestor) === -1) throw new Error('O gestor precisa estar na aba Equipe.');
  // Aceita "R$ 1.234,56", "1234,56" ou "1234.56"
  const valor = String(d.valor === undefined ? '' : d.valor).replace(/[^\d,]/g, '').replace(',', '.');
  if (valor !== '' && isNaN(Number(valor))) throw new Error('Valor inválido.');
  const ant = String(d.antecedencia || '').trim();
  if (ant !== '' && !(Number(ant) >= 1 && Number(ant) <= 365)) throw new Error('Antecedência: use de 1 a 365 dias.');

  const trava = LockService.getDocumentLock();
  trava.waitLock(20000);
  try {
    const aba = planilha_().getSheetByName(ABA_CONTRATOS);
    const existentes = lerContratos_();
    const repetido = existentes.filter(function (c) { return c.numero === numero; })[0];
    linha = linha ? Number(linha) : 0;
    if (repetido && repetido.linha !== linha) throw new Error('Já existe o contrato ' + numero + '.');
    let antes = null;
    if (linha) {
      antes = existentes.filter(function (c) { return c.linha === linha; })[0];
      if (!antes || antes.numero !== String(d.numeroOriginal || '')) throw new Error('Este contrato mudou na planilha. Atualize a tela.');
    } else {
      linha = proximaLinhaVazia_(aba);
    }
    aba.getRange(linha, 1).setNumberFormat('@');
    aba.getRange(linha, 1, 1, 11).setValues([[
      numero, String(d.cliente || '').trim(), String(d.objeto || '').trim(), validarIso_(d.inicio, 'início'), validarIso_(d.fim, 'fim'),
      valor === '' ? '' : Number(valor), gestor, d.prorrogavel === 'Não' ? 'Não' : (d.prorrogavel === 'Sim' ? 'Sim' : ''),
      ant === '' ? '' : Number(ant), d.encerrado === true, String(d.obs || '').trim()
    ]]);
    historicoApp_('Contratos', 'Contrato ' + numero, antes ? 'Contrato alterado' : 'Novo contrato', antes ? (antes.fimTexto || '') : '',
      'Fim: ' + (d.fim ? formatar_(dataDeTexto_(d.fim)) : '-') + (d.encerrado ? ' (encerrado)' : ''), u);
    return { linha: linha };
  } finally {
    trava.releaseLock();
  }
}

/** dados: { nome, orgao, numero, emissao, validade, responsavel, site, antecedencia, obs, nomeOriginal } */
function appSalvarCertidao(simular, linha, dados) {
  const u = usuarioApp_(simular);
  if (!podeVerContratos_(u)) throw new Error('Seu perfil não tem acesso às certidões.');
  const d = dados || {};
  const nome = String(d.nome || '').trim();
  if (!nome) throw new Error('Informe o nome da certidão.');
  const resp = String(d.responsavel || '').trim();
  if (resp && lerEquipeApp_().map(function (p) { return p.nome; }).indexOf(resp) === -1) throw new Error('O responsável precisa estar na aba Equipe.');
  const site = String(d.site || '').trim();
  if (site && !/^https?:\/\//i.test(site)) throw new Error('O site precisa começar com http:// ou https://');
  const ant = String(d.antecedencia || '').trim();
  if (ant !== '' && !(Number(ant) >= 1 && Number(ant) <= 120)) throw new Error('Antecedência: use de 1 a 120 dias.');

  const trava = LockService.getDocumentLock();
  trava.waitLock(20000);
  try {
    const aba = planilha_().getSheetByName(ABA_CERTIDOES);
    const existentes = lerCertidoes_();
    const repetida = existentes.filter(function (c) { return c.nome === nome; })[0];
    linha = linha ? Number(linha) : 0;
    if (repetida && repetida.linha !== linha) throw new Error('Já existe a certidão "' + nome + '".');
    let antes = null;
    if (linha) {
      antes = existentes.filter(function (c) { return c.linha === linha; })[0];
      if (!antes || antes.nome !== String(d.nomeOriginal || '')) throw new Error('Esta certidão mudou na planilha. Atualize a tela.');
    } else {
      linha = proximaLinhaVazia_(aba);
    }
    aba.getRange(linha, 3).setNumberFormat('@');
    aba.getRange(linha, 1, 1, 9).setValues([[
      nome, String(d.orgao || '').trim(), String(d.numero || '').trim(), validarIso_(d.emissao, 'emissão'),
      validarIso_(d.validade, 'validade'), resp, site, ant === '' ? '' : Number(ant), String(d.obs || '').trim()
    ]]);
    historicoApp_('Certidões', nome, antes ? 'Validade' : 'Nova certidão', antes ? (antes.validadeTexto || '') : '',
      d.validade ? formatar_(dataDeTexto_(d.validade)) : '-', u);
    return { linha: linha };
  } finally {
    trava.releaseLock();
  }
}

/* ================= APP: ACESSOS (aba Equipe) ================= */

function appAcessos(simular) {
  const u = usuarioApp_(simular);
  exigir_(u, 'acessos');
  const aba = planilha_().getSheetByName('Equipe');
  const abertas = {};
  lerPrazosApp_().forEach(function (it) { if (it.aberto && it.responsavel) abertas[it.responsavel] = (abertas[it.responsavel] || 0) + 1; });
  const lista = [];
  if (aba.getLastRow() >= 2) {
    aba.getRange(2, 1, aba.getLastRow() - 1, 6).getValues().forEach(function (r, i) {
      if (!String(r[0]).trim()) return;
      lista.push({ linha: i + 2, nome: String(r[0]).trim(), email: String(r[1] || ''), funcao: String(r[2] || ''),
                   perfil: perfilNormal_(r[3]), ativo: String(r[4] || '').trim() === 'Ativo', abertas: abertas[String(r[0]).trim()] || 0,
                   setor: String(r[5] || '').trim(),
                   temSenha: temSenha_(String(r[1] || '').trim()) });
    });
  }
  const cfg = lerConfig_();
  const setores = {};
  lista.forEach(function (p) { if (p.setor) setores[p.setor] = true; });
  const abaP = planilha_().getSheetByName('Pessoas');
  if (abaP && abaP.getLastRow() >= 2) abaP.getRange(2, 4, abaP.getLastRow() - 1, 1).getValues().forEach(function (r) { if (String(r[0]).trim()) setores[String(r[0]).trim()] = true; });
  lista.sort(function (a, b) { return (a.setor || 'zzz').localeCompare(b.setor || 'zzz') || a.nome.localeCompare(b.nome); });
  return {
    equipe: lista,
    setores: Object.keys(setores).sort(),
    perfisPermitidos: ehSuporte_(u.perfil) ? PERFIS_APP : PERFIS_APP.filter(function (p) { return !ehSuporte_(p); }),
    coordenador: cfg.coordenador, manutencao: cfg.emailManutencao
  };
}

/** dados: { nome, email, funcao, perfil, ativo (true/false), nomeOriginal } */
function appSalvarAcesso(simular, linha, dados) {
  const u = usuarioApp_(simular);
  exigir_(u, 'acessos');
  const d = dados || {};
  const nome = String(d.nome || '').trim();
  const email = String(d.email || '').trim().toLowerCase();
  if (d.perfil === 'RH') d.perfil = 'DP'; // nome antigo
  if (PERFIS_APP.indexOf(d.perfil) === -1) throw new Error('Escolha o perfil da pessoa (Colaborador, DP, Coordenador ou TI).');
  const perfil = d.perfil;
  const setor = String(d.setor || '').trim().slice(0, 60);
  if (!nome) throw new Error('Informe o nome.');
  if (!emailValido_(email)) throw new Error('Informe um e-mail válido.');
  if (!setor) throw new Error('Informe o setor da pessoa.');
  if (ehSuporte_(perfil) && !ehSuporte_(u.perfil)) throw new Error('Só a TI pode dar o perfil TI.');

  const trava = LockService.getDocumentLock();
  trava.waitLock(20000);
  try {
    const aba = planilha_().getSheetByName('Equipe');
    const atual = appAcessos(simular).equipe;
    linha = linha ? Number(linha) : 0;
    atual.forEach(function (p) {
      if (p.linha === linha) return;
      if (p.nome.toLowerCase() === nome.toLowerCase()) throw new Error('Já existe alguém com o nome ' + nome + '.');
      if (p.email.toLowerCase() === email) throw new Error('Este e-mail já está na Equipe (' + p.nome + ').');
    });
    let antes = null;
    if (linha) {
      antes = atual.filter(function (p) { return p.linha === linha; })[0];
      if (!antes || antes.nome !== String(d.nomeOriginal || '')) throw new Error('Esta pessoa mudou na planilha. Atualize a tela.');
      if (ehSuporte_(antes.perfil) && !ehSuporte_(u.perfil)) throw new Error('Só a TI altera esse acesso.');
      if (antes.nome !== nome && antes.abertas) throw new Error(antes.nome + ' tem ' + antes.abertas + ' demanda(s) em aberto. Redistribua antes de mudar o nome.');
    } else {
      linha = proximaLinhaVazia_(aba);
    }
    const ativo = d.ativo === true;
    if (antes && antes.email.toLowerCase() === u.email.toLowerCase() && !ativo && !u.simulando) throw new Error('Você não pode desativar o seu próprio acesso.');
    aba.getRange(linha, 1, 1, 6).setValues([[nome, email, String(d.funcao || '').trim(), perfil, ativo ? 'Ativo' : 'Inativo', setor]]);
    historicoApp_('Equipe', nome, antes ? 'Acesso alterado' : 'Novo acesso',
      antes ? antes.email + ' / ' + antes.perfil + ' / ' + (antes.ativo ? 'Ativo' : 'Inativo') : '', email + ' / ' + perfil + ' / ' + (ativo ? 'Ativo' : 'Inativo'), u);
    if (antes && antes.email.toLowerCase() !== email) apagarSenha_(antes.email); // e-mail trocado: a senha antiga deixa de valer
    if (ativo && (!antes || !antes.ativo || antes.email.toLowerCase() !== email)) avisarAcessoAtivado_(nome, email, perfil);
    return { linha: linha };
  } finally {
    trava.releaseLock();
  }
}

/** Liga ou desliga o acesso de uma pessoa sem abrir o formulário. */
function appAtivarAcesso(simular, linha, nomeConferido, ativo) {
  const u = usuarioApp_(simular);
  exigir_(u, 'acessos');
  const p = appAcessos(simular).equipe.filter(function (x) { return x.linha === Number(linha); })[0];
  if (!p || p.nome !== String(nomeConferido)) throw new Error('Esta pessoa mudou na planilha. Atualize a tela.');
  return appSalvarAcesso(simular, p.linha, { nome: p.nome, email: p.email, funcao: p.funcao, perfil: p.perfil, setor: p.setor || 'Sem setor', ativo: ativo === true, nomeOriginal: p.nome });
}

/** Avisa a pessoa que a conta dela foi ativada: link para criar a senha ou, se já tem, link do app. */
function avisarAcessoAtivado_(nome, email, perfil) {
  const url = urlApp_();
  if (!emailValido_(email) || !url) return;
  if (!temSenha_(email)) {
    try { enviarLinkSenha_(email, nome, true); } catch (e) { registrarErro_('link de senha', e); }
    return;
  }
  try {
    MailApp.sendEmail({
      to: email, name: 'Controle de Prazos', subject: 'Seu acesso ao Controle de Prazos foi ativado',
      htmlBody: '<div style="font-family:Arial;font-size:14px"><p>Olá, ' + nome + '.</p>' +
        '<p>Seu acesso ao app <b>Controle de Prazos</b> foi ativado com o perfil <b>' + perfil + '</b>.</p>' +
        '<p>Entre com este e-mail (' + email + ') e a sua senha. Salve o link nos favoritos ou na tela inicial do celular.</p>' +
        botaoApp_('', 'Abrir o app') + '</div>'
    });
  } catch (e) { registrarErro_('aviso de acesso ativado', e); }
}

function appRemoverAcesso(simular, linha, nomeConferido) {
  const u = usuarioApp_(simular);
  exigir_(u, 'acessos');
  const trava = LockService.getDocumentLock();
  trava.waitLock(20000);
  try {
    const p = appAcessos(simular).equipe.filter(function (x) { return x.linha === Number(linha); })[0];
    if (!p || p.nome !== String(nomeConferido)) throw new Error('Esta pessoa mudou na planilha. Atualize a tela.');
    if (ehSuporte_(p.perfil) && !ehSuporte_(u.perfil)) throw new Error('Só a TI remove esse acesso.');
    if (p.email.toLowerCase() === u.email.toLowerCase() && !u.simulando) throw new Error('Você não pode remover o seu próprio acesso.');
    if (p.abertas) throw new Error(p.nome + ' tem ' + p.abertas + ' demanda(s) em aberto. Redistribua antes de remover.');
    planilha_().getSheetByName('Equipe').deleteRow(p.linha);
    apagarSenha_(p.email);
    historicoApp_('Equipe', p.nome, 'Acesso removido', p.email + ' / ' + p.perfil, '', u);
    return true;
  } finally {
    trava.releaseLock();
  }
}

/* ================= APP: GRÁFICOS E AUSÊNCIAS DO DP ================= */

function graficosRH_(ano) {
  const aba = planilha_().getSheetByName('Pessoas');
  const anoAtual = Number(chaveData_(new Date()).slice(0, 4));
  ano = Number(ano) || anoAtual;
  const meses = [];
  for (let m = 0; m < 12; m++) meses.push({ admissoes: 0, desligamentos: 0 });
  const anos = {}; anos[anoAtual] = true;
  const vinculos = {}, setores = {};
  if (aba && aba.getLastRow() >= 2) {
    aba.getRange(2, 1, aba.getLastRow() - 1, 13).getValues().forEach(function (r) {
      if (!String(r[0]).trim() || /\(exemplo\)/i.test(String(r[1]))) return;
      const adm = r[7] instanceof Date ? chaveData_(r[7]) : '';
      const desl = r[12] instanceof Date ? chaveData_(r[12]) : '';
      if (adm) { anos[Number(adm.slice(0, 4))] = true; if (Number(adm.slice(0, 4)) === ano) meses[Number(adm.slice(5, 7)) - 1].admissoes++; }
      if (desl) { anos[Number(desl.slice(0, 4))] = true; if (Number(desl.slice(0, 4)) === ano) meses[Number(desl.slice(5, 7)) - 1].desligamentos++; }
      if (!desl) {
        const v = String(r[4] || 'Sem vínculo'); vinculos[v] = (vinculos[v] || 0) + 1;
        const s = String(r[3] || 'Sem setor'); setores[s] = (setores[s] || 0) + 1;
      }
    });
  }
  const ordenar = function (o) { return Object.keys(o).map(function (k) { return { nome: k, total: o[k] }; }).sort(function (a, b) { return b.total - a.total; }); };
  return { ano: ano, anos: Object.keys(anos).map(Number).sort(), meses: meses, vinculos: ordenar(vinculos), setores: ordenar(setores) };
}

/** Quem está fora (férias e afastamentos) em cada dia do mês, com aviso de choque no mesmo setor. */
function appAusencias(simular, ano, mes) {
  const u = usuarioApp_(simular);
  exigir_(u, 'rh');
  ano = Number(ano); mes = Number(mes);
  const inicioMes = ano + '-' + ('0' + mes).slice(-2) + '-01';
  const fimMes = ano + '-' + ('0' + mes).slice(-2) + '-' + ('0' + new Date(ano, mes, 0).getDate()).slice(-2);
  const pessoas = {};
  const abaP = planilha_().getSheetByName('Pessoas');
  if (abaP.getLastRow() >= 2) abaP.getRange(2, 1, abaP.getLastRow() - 1, 4).getValues().forEach(function (r) {
    if (String(r[0]).trim()) pessoas[String(r[0]).trim()] = { nome: String(r[1]), setor: String(r[3] || 'Sem setor') };
  });
  const aba = planilha_().getSheetByName('Afastamentos');
  const lista = [];
  if (aba && aba.getLastRow() >= 2) {
    aba.getRange(2, 1, aba.getLastRow() - 1, 7).getValues().forEach(function (r) {
      const mat = String(r[0]).trim();
      if (!mat || !(r[3] instanceof Date)) return;
      const ini = chaveData_(r[3]);
      const fimData = r[5] instanceof Date ? r[5] : (r[4] instanceof Date ? r[4] : null);
      const fim = fimData ? chaveData_(somarDias_(fimData, r[5] instanceof Date || r[4] instanceof Date ? -1 : 0)) : '9999-12-31';
      if (ini > fimMes || fim < inicioMes) return;
      const p = pessoas[mat] || { nome: 'Matrícula ' + mat, setor: 'Sem setor' };
      lista.push({ nome: p.nome, setor: p.setor, tipo: String(r[2] || 'Afastamento'), inicio: ini, fim: fim === '9999-12-31' ? '' : fim,
                   inicioTexto: formatar_(r[3]), fimTexto: fimData ? formatar_(somarDias_(fimData, -1)) : 'sem data de retorno' });
    });
  }
  return { ano: ano, mes: mes, ausencias: lista };
}

/* ================= EXPORTAÇÃO EM PDF ================= */

/** Monta um PDF simples (título + tabela) com os dados que a pessoa já está vendo na tela. */
function appExportarPdf(simular, titulo, cabecalho, linhas) {
  const u = usuarioApp_(simular);
  if (u.perfil === 'Colaborador') throw new Error('Seu perfil não exporta relatórios.');
  if (!Array.isArray(cabecalho) || !Array.isArray(linhas) || linhas.length > 2000) throw new Error('Nada para exportar.');
  const e = function (s) { return String(s === null || s === undefined ? '' : s).replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;'); };
  const html = '<html><head><meta charset="utf-8"><style>' +
    'body{font-family:Arial,sans-serif;font-size:10px;color:#191919}h1{font-size:16px;color:#1F3864;margin:0 0 2px}' +
    'p{color:#666;margin:0 0 10px}table{width:100%;border-collapse:collapse}th{background:#1F3864;color:#fff;text-align:left;padding:5px}' +
    'td{padding:5px;border-bottom:1px solid #ddd;vertical-align:top}tr:nth-child(even) td{background:#f4f6fa}</style></head><body>' +
    '<h1>' + e(titulo) + '</h1><p>Gerado em ' + Utilities.formatDate(new Date(), fuso_(), 'dd/MM/yyyy HH:mm') + ' por ' + e(u.nome || u.email) +
    ' · ' + linhas.length + ' linha(s)</p><table><tr>' + cabecalho.map(function (c) { return '<th>' + e(c) + '</th>'; }).join('') + '</tr>' +
    linhas.map(function (l) { return '<tr>' + l.map(function (c) { return '<td>' + e(c) + '</td>'; }).join('') + '</tr>'; }).join('') +
    '</table></body></html>';
  const pdf = Utilities.newBlob(html, 'text/html', 'relatorio.html').getAs('application/pdf');
  return Utilities.base64Encode(pdf.getBytes());
}
