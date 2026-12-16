/**
 * DISTRIBUIÇÃO DE DEMANDAS PELA HIERARQUIA
 *
 * Cadeia de comando: coluna "Gestor imediato" da aba Pessoas (por nome da Equipe).
 *   - Chefe geral (e-mail de Configurações B2) e TI: passam demandas para qualquer pessoa.
 *   - Quem tem subordinados (ex.: coordenadora do DP): passa para si e para a sua equipe (e a equipe da equipe).
 *   - Quem não tem subordinados: registra demandas só para si (ou deixa sem responsável).
 * Cada passagem fica na aba "Distribuição", para quem distribuiu acompanhar em "Distribuídas por mim",
 * mesmo depois que a demanda foi repassada mais para baixo. Uma demanda pode ser dividida em partes
 * (cada parte é uma demanda ligada à principal). Quando algo é concluído, quem distribuiu é avisado.
 *
 * Aba "Distribuição": A Quando | B Demanda (referência) | C De | D Para | E Como (Distribuída/Repassada/Parte) |
 *   F Demanda principal (referência, nas partes) | G Tarefa
 */

const ABA_DISTRIBUICAO = 'Distribuição';
const COLS_DIST = 7;
let cacheDistribuicao_ = null;
const cacheAtribuiveis_ = {};

function abaDistribuicao_() {
  const ss = planilha_();
  let aba = ss.getSheetByName(ABA_DISTRIBUICAO);
  if (!aba) {
    aba = ss.insertSheet(ABA_DISTRIBUICAO);
    aba.getRange(1, 1, 1, COLS_DIST).setValues([['Quando', 'Demanda (sistema)', 'De', 'Para', 'Como', 'Demanda principal (sistema)', 'Tarefa']])
      .setFontWeight('bold').setBackground('#1F3864').setFontColor('#ffffff');
    aba.setFrozenRows(1);
  }
  return aba;
}

function lerDistribuicao_() {
  if (cacheDistribuicao_) return cacheDistribuicao_;
  const aba = planilha_().getSheetByName(ABA_DISTRIBUICAO);
  if (!aba || aba.getLastRow() < 2) { cacheDistribuicao_ = []; return cacheDistribuicao_; }
  cacheDistribuicao_ = aba.getRange(2, 1, aba.getLastRow() - 1, COLS_DIST).getValues().map(function (r) {
    return { quando: r[0] instanceof Date ? r[0] : new Date(r[0]), ref: String(r[1]), de: String(r[2]), para: String(r[3]),
             como: String(r[4]), mae: String(r[5] || ''), tarefa: String(r[6] || '') };
  }).filter(function (e) { return e.ref; });
  return cacheDistribuicao_;
}

function registrarDistribuicao_(ref, de, para, como, mae, tarefa) {
  if (!ref) return;
  const aba = abaDistribuicao_();
  aba.getRange(aba.getLastRow() + 1, 1, 1, COLS_DIST).setValues([[new Date(), ref, de, para, como, mae || '', String(tarefa || '').slice(0, 200)]]);
  cacheDistribuicao_ = null;
}

/* ================= HIERARQUIA ================= */

/** nome da Equipe (minúsculo) -> nome do gestor imediato (aba Pessoas, por e-mail ou nome). */
function mapaGestores_() {
  const equipe = lerEquipeApp_();
  const porEmail = {};
  equipe.forEach(function (p) { porEmail[p.email] = p.nome; });
  const m = {};
  const aba = planilha_().getSheetByName('Pessoas');
  if (aba && aba.getLastRow() >= 2) aba.getRange(2, 1, aba.getLastRow() - 1, 13).getValues().forEach(function (r) {
    if (!String(r[1]).trim() || r[12] instanceof Date) return;
    const nome = porEmail[String(r[6] || '').trim().toLowerCase()] || String(r[1]).trim();
    const gestor = String(r[5] || '').trim();
    if (gestor && gestor.toLowerCase() !== nome.toLowerCase()) m[nome.toLowerCase()] = gestor;
  });
  return m;
}

/** Todos abaixo de `nome` na cadeia (subordinados diretos e os deles), só quem está ativo na Equipe. */
function subordinadosDe_(nome) {
  if (!nome) return [];
  const gestores = mapaGestores_();
  const ativos = {};
  lerEquipeApp_().forEach(function (p) { if (p.ativo) ativos[p.nome.toLowerCase()] = p.nome; });
  const vistos = {}; vistos[nome.toLowerCase()] = true;
  const fila = [nome.toLowerCase()], lista = [];
  while (fila.length) {
    const chefe = fila.shift();
    Object.keys(gestores).forEach(function (k) {
      if (!vistos[k] && gestores[k].toLowerCase() === chefe) {
        vistos[k] = true; fila.push(k);
        if (ativos[k]) lista.push(ativos[k]);
      }
    });
  }
  return lista;
}

function ehChefeGeral_(u) {
  const coord = String(lerConfig_().coordenador || '').trim().toLowerCase();
  return !!coord && String(u.emailPedidos || u.email || '').toLowerCase() === coord;
}

/** Para quem esta pessoa pode passar demandas (o primeiro é ela mesma, quando está na Equipe). */
function atribuiveis_(u) {
  const chave = u.email + '|' + u.perfil + '|' + u.nome;
  if (cacheAtribuiveis_[chave]) return cacheAtribuiveis_[chave];
  const ativos = lerEquipeApp_().filter(function (p) { return p.ativo; }).map(function (p) { return p.nome; });
  let lista;
  if (u.perfil === 'TI' || ehChefeGeral_(u)) {
    lista = (u.nome ? [u.nome] : []).concat(ativos.filter(function (n) { return n !== u.nome; }));
  } else {
    lista = u.nome ? [u.nome].concat(subordinadosDe_(u.nome)) : [];
  }
  lista = lista.filter(function (n, i, a) { return a.indexOf(n) === i; });
  cacheAtribuiveis_[chave] = lista;
  return lista;
}

function podeAtribuirPara_(u, nome, it) {
  nome = String(nome || '').trim();
  if (!nome) return it ? podeGerir_(u, it) : true; // "sem responsável": o coordenador decide depois
  if (it && ehChamado_(it) && podeGerir_(u, it)) return true;
  if (it && it.tipo === TIPO_PESSOAL && u.perfil === 'DP') {
    const p = lerEquipeApp_().filter(function (x) { return x.nome.toLowerCase() === nome.toLowerCase(); })[0];
    if (p && p.perfil === 'DP') return true;
  }
  return atribuiveis_(u).some(function (n) { return n.toLowerCase() === nome.toLowerCase(); });
}

/** Pode passar esta demanda adiante: quem gere (coordenação, TI) ou o responsável que tem equipe. */
function podeRepassar_(u, it) {
  if (!it.aberto) return false;
  return podeGerir_(u, it) || (ehDono_(u, it) && atribuiveis_(u).length > 1);
}

/** Quem distribuiu continua vendo a demanda, mesmo depois de repassada. */
function estaNaCadeia_(u, it) {
  if (!u.nome || !it.ref) return false;
  const eu = u.nome.toLowerCase();
  return lerDistribuicao_().some(function (e) { return e.ref === it.ref && e.de.toLowerCase() === eu; }) ||
    lerDistribuicao_().some(function (e) {
      return e.como === 'Parte' && e.ref === it.ref && e.mae &&
        lerDistribuicao_().some(function (x) { return x.ref === e.mae && x.de.toLowerCase() === eu; });
    });
}

/* ================= INFORMAÇÕES NA JANELA DA DEMANDA ================= */

function resumoItem_(it, u) {
  return { linha: it.linha, id: it.id, tarefa: it.tarefa, responsavel: it.responsavel, status: it.status, prazoTexto: it.prazoTexto,
           situacao: it.situacao, aberto: it.aberto, concluido: !!(it.concluido && /conclu/i.test(it.status)), podeAbrir: podeVer_(u, it) };
}

function infoDistribuicao_(u, it) {
  const eventos = lerDistribuicao_();
  const cadeia = eventos.filter(function (e) { return e.ref === it.ref; }).map(function (e) {
    return { de: e.de, para: e.para, como: e.como, quando: Utilities.formatDate(e.quando, fuso_(), 'dd/MM/yyyy HH:mm') };
  });
  const porRef = {};
  const itens = lerPrazosApp_();
  itens.forEach(function (x) { if (x.ref) porRef[x.ref] = x; });
  const refsPartes = eventos.filter(function (e) { return e.mae && e.mae === it.ref && e.como === 'Parte'; }).map(function (e) { return e.ref; })
    .filter(function (r, i, a) { return a.indexOf(r) === i; });
  const partes = refsPartes.map(function (r) { return porRef[r]; }).filter(Boolean).filter(function (x) { return x.status !== 'Cancelado'; })
    .map(function (x) { return resumoItem_(x, u); });
  const evMae = eventos.filter(function (e) { return e.ref === it.ref && e.como === 'Parte' && e.mae; })[0];
  const mae = evMae && porRef[evMae.mae] ? resumoItem_(porRef[evMae.mae], u) : null;
  const ehPedidoOuChamado = it.ref.indexOf('PD|') === 0 || ehChamado_(it);
  return {
    cadeia: cadeia, partes: partes, mae: mae,
    partesConcluidas: partes.filter(function (p) { return p.concluido; }).length,
    podeDividir: it.aberto && !ehPedidoOuChamado && !mae && (podeGerir_(u, it) || ehDono_(u, it)) && atribuiveis_(u).length > 1,
    atribuiveis: atribuiveis_(u)
  };
}

/* ================= DIVIDIR EM PARTES ================= */

/** partes: [{ tarefa, responsavel, prazo }] — cada uma vira uma demanda ligada à principal. */
function appDividirDemanda(ctx, linha, tarefaConferida, partes) {
  const u = usuarioApp_(ctx);
  const lista = (partes || []).filter(function (p) { return p && String(p.tarefa || '').trim(); });
  if (!lista.length) throw new Error('Descreva pelo menos uma parte.');
  if (lista.length > 10) throw new Error('No máximo 10 partes de uma vez.');
  const trava = LockService.getDocumentLock();
  trava.waitLock(20000);
  try {
    const aba = planilha_().getSheetByName(ABA_PRAZOS);
    const mae = carregarDemanda_(aba, linha, tarefaConferida);
    const info = infoDistribuicao_(u, mae);
    if (!info.podeDividir) throw new Error('Você não pode dividir esta demanda.');
    lista.forEach(function (p) {
      if (!String(p.responsavel || '').trim()) throw new Error('Escolha o responsável de cada parte.');
      if (!podeAtribuirPara_(u, p.responsavel)) throw new Error(p.responsavel + ' não está na sua equipe.');
    });
    if (!mae.ref) { mae.ref = 'ID|' + Utilities.getUuid(); aba.getRange(mae.linha, COL.REFERENCIA).setValue(mae.ref); }
    lista.forEach(function (p) {
      criarDemanda_(u, { tarefa: p.tarefa, responsavel: p.responsavel, prazo: p.prazo || mae.prazo, tipo: mae.tipo,
        processo: mae.processo, orgao: mae.orgao, prioridade: mae.prioridade || 'Média' }, mae);
    });
    if (mae.status === 'Pendente') aba.getRange(mae.linha, COL.STATUS).setValue('Em andamento');
    registrarLinhaTempo_(mae, u, 'Alteração', 'Dividida em ' + lista.length + (lista.length === 1 ? ' parte: ' : ' partes: ') +
      lista.map(function (p) { return String(p.tarefa).trim().slice(0, 60) + ' (' + p.responsavel + ')'; }).join('; '));
    SpreadsheetApp.flush();
    return { criadas: lista.length };
  } finally {
    trava.releaseLock();
  }
}

/* ================= AVISOS PELA CADEIA ================= */

function avisarConclusaoNaCadeia_(it, u) {
  if (!it.ref) return;
  cacheDistribuicao_ = null;
  const eventos = lerDistribuicao_();
  const quem = u.nome || u.email;
  const avisados = {}; avisados[String(u.nome || '').toLowerCase()] = true;
  // Numa parte, o responsável da demanda principal recebe um e-mail só, com o progresso (mais abaixo)
  const evMae = eventos.filter(function (e) { return e.ref === it.ref && e.como === 'Parte' && e.mae; })[0];
  const mae = evMae ? lerPrazosApp_().filter(function (x) { return x.ref === evMae.mae; })[0] : null;
  const pulaNaCadeia = mae && mae.responsavel ? mae.responsavel.toLowerCase() : '';
  eventos.filter(function (e) { return e.ref === it.ref; }).forEach(function (e) {
    const k = e.de.toLowerCase();
    if (avisados[k] || k === pulaNaCadeia) return;
    avisados[k] = true;
    enviarSol_(emailDoResponsavel_(e.de), '[Concluída] ' + String(it.tarefa).slice(0, 80),
      '<p><b>' + quem + '</b> concluiu a demanda que você distribuiu:</p><p style="background:#f4f6fa;padding:10px;border-radius:6px">' + it.tarefa + '</p>',
      { aba: 'distribuidas', texto: 'Ver demandas distribuídas' });
  });
  // Uma parte: avisa o responsável da demanda principal com o progresso
  if (!mae) return;
  const refs = eventos.filter(function (e) { return e.mae === mae.ref && e.como === 'Parte'; }).map(function (e) { return e.ref; })
    .filter(function (r, i, a) { return a.indexOf(r) === i; });
  const partes = lerPrazosApp_().filter(function (x) { return refs.indexOf(x.ref) > -1 && x.status !== 'Cancelado'; });
  const feitas = partes.filter(function (x) { return /conclu/i.test(x.status); }).length;
  const todas = feitas === partes.length;
  registrarLinhaTempo_(mae, u, 'Alteração', 'Parte concluída por ' + quem + ' (' + feitas + ' de ' + partes.length + ')' + (todas ? '. Todas as partes estão prontas.' : ''));
  if (mae.responsavel && !avisados[mae.responsavel.toLowerCase()]) {
    enviarSol_(emailDoResponsavel_(mae.responsavel), (todas ? '[Partes prontas] ' : '[Parte concluída] ') + String(mae.tarefa).slice(0, 80),
      '<p><b>' + quem + '</b> concluiu a parte "' + it.tarefa + '".</p><p>Progresso da demanda <b>' + mae.tarefa + '</b>: ' + feitas + ' de ' + partes.length + ' partes.</p>' +
      (todas ? '<p><b>Todas as partes estão prontas.</b> Confira e conclua a demanda principal.</p>' : ''),
      { aba: 'minhas', texto: 'Abrir minhas demandas' });
  }
}

/* ================= DISTRIBUÍDAS POR MIM ================= */

function appDistribuidas(ctx) {
  const u = usuarioApp_(ctx);
  if (!u.nome) throw new Error('Seu acesso não está ligado a um nome da Equipe.');
  const eu = u.nome.toLowerCase();
  const eventos = lerDistribuicao_();
  const minhas = [];
  eventos.forEach(function (e) { if (e.de.toLowerCase() === eu && minhas.indexOf(e.ref) === -1) minhas.push(e.ref); });
  const porRef = {};
  lerPrazosApp_().forEach(function (x) { if (x.ref) porRef[x.ref] = x; });
  const limite = chaveData_(somarDias_(new Date(), -30));
  const lista = [];
  minhas.forEach(function (ref) {
    const it = porRef[ref];
    if (!it || it.status === 'Cancelado') return;
    if (!it.aberto && it.concluido && it.concluido < limite) return;
    const doRef = eventos.filter(function (e) { return e.ref === ref; });
    let i = -1;
    doRef.forEach(function (e, k) { if (e.de.toLowerCase() === eu) i = k; });
    const caminho = doRef.slice(i).map(function (e) { return e.para; }).filter(Boolean);
    const p = publico_(it, u);
    p.caminho = caminho;
    const evParte = doRef.filter(function (e) { return e.como === 'Parte' && e.mae; })[0];
    p.parteDe = evParte && porRef[evParte.mae] ? porRef[evParte.mae].tarefa : '';
    const refsPartes = eventos.filter(function (e) { return e.mae === ref && e.como === 'Parte'; }).map(function (e) { return e.ref; })
      .filter(function (r, k, a) { return a.indexOf(r) === k; });
    const partes = refsPartes.map(function (r) { return porRef[r]; }).filter(function (x) { return x && x.status !== 'Cancelado'; });
    p.partes = partes.length ? { total: partes.length, feitas: partes.filter(function (x) { return /conclu/i.test(x.status); }).length } : null;
    lista.push(p);
  });
  const abertas = lista.filter(function (p) { return p.aberto; }).sort(porPrazo_);
  const concluidas = lista.filter(function (p) { return !p.aberto; }).sort(function (a, b) { return a.concluido < b.concluido ? 1 : -1; });
  return {
    abertas: abertas, concluidas: concluidas,
    kpis: { abertas: abertas.length, atrasadas: abertas.filter(function (p) { return p.situacao === 'Atrasado'; }).length,
            vencendo: abertas.filter(function (p) { return p.situacao === 'Vence em breve'; }).length, concluidas: concluidas.length },
    equipe: atribuiveis_(u).slice(1)
  };
}
