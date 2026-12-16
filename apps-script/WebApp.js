/**
 * APP WEB - telas para a equipe, o coordenador, o DP e os colaboradores.
 *
 * Quem entra e o que vê:
 *  - Colaborador: qualquer pessoa ativa da aba Pessoas (pelo e-mail). Vê "Meus pedidos ao DP".
 *  - Equipe:      quem está na aba Equipe. Minhas demandas, calendário e registrar demanda.
 *  - Coordenador: Painel com gráficos, calendário de todos; muda prazo, responsável e prioridade.
 *                 O e-mail do coordenador da aba Configurações também vira Coordenador.
 *  - DP:          Pessoas, afastamentos e prazos de pessoal.
 *  - TI:          vê tudo, Área de TI, atende chamados e pode "ver como" outro perfil para testar.
 * O perfil de quem está na Equipe vem da coluna "Perfil no app".
 *
 * Toda regra de acesso é conferida aqui no servidor, nunca só na tela.
 * Edições feitas pelo app não disparam o onEdit, então este arquivo grava sozinho
 * as datas Recebido em / Concluído em, o Histórico de alterações e a linha do tempo.
 */

const PERFIS_APP = ['Colaborador', 'TI', 'DP', 'Coordenador'];
const STATUS_APP = ['Pendente', 'Em andamento', 'Concluído', 'Cancelado'];
const PRIORIDADES_APP = ['Alta', 'Média', 'Baixa'];
const VINCULOS_APP = ['CLT', 'Estagiário', 'Aprendiz', 'Temporário', 'PJ / Prestador', 'Terceirizado'];
const TIPOS_AFAST_APP = ['Férias', 'Atestado médico (até 15 dias)', 'Afastamento pelo INSS', 'Acidente de trabalho',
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
  const url = urlApp_();
  const html = url
    ? '<p style="font-family:Arial">Link do app:</p><p style="font-family:Arial"><a href="' + url + '" target="_blank">' + url + '</a></p>'
    : '<p style="font-family:Arial">Cole o link do app (termina em /exec) na aba Configurações, linha 21.</p>';
  SpreadsheetApp.getUi().showModalDialog(HtmlService.createHtmlOutput(html).setWidth(560).setHeight(150), 'App web');
}

/* ================= QUEM ESTÁ USANDO ================= */

/**
 * Aba Equipe = lista de quem usa o app: A Nome | B E-mail | C Função | D Perfil no app | E Acesso ao app (Ativo/Inativo).
 * Só entra quem o coordenador ativou. O perfil antigo "Equipe" vale como "Colaborador".
 */
function lerEquipeApp_() {
  const aba = planilha_().getSheetByName('Equipe');
  if (!aba || aba.getLastRow() < 2) return [];
  return aba.getRange(2, 1, aba.getLastRow() - 1, 6).getValues()
    .filter(function (r) { return String(r[0]).trim(); })
    .map(function (r) {
      return { nome: String(r[0]).trim(), email: String(r[1] || '').trim().toLowerCase(),
               perfil: perfilNormal_(r[3]), ativo: String(r[4] || '').trim() === 'Ativo', setor: String(r[5] || '').trim() };
    });
}

function perfilNormal_(v) {
  let p = String(v || '').trim();
  if (p === 'Manutenção') p = 'TI'; // o antigo perfil Manutenção virou TI
  if (p === 'RH') p = 'DP';         // RH passou a se chamar Departamento Pessoal (DP)
  return PERFIS_APP.indexOf(p) > -1 ? p : 'Colaborador';
}

/** Dados da aba Pessoas de quem tem este e-mail (matrícula e setor, usados nos pedidos ao DP). */
function pessoaPorEmail_(email) {
  const aba = planilha_().getSheetByName('Pessoas');
  if (!aba || aba.getLastRow() < 2 || !email) return null;
  const r = aba.getRange(2, 1, aba.getLastRow() - 1, 7).getValues()
    .filter(function (x) { return String(x[6] || '').trim().toLowerCase() === email && String(x[0]).trim(); })[0];
  return r ? { matricula: String(r[0]).trim(), nome: String(r[1]).trim(), setor: String(r[3] || '').trim(), email: email } : null;
}

/**
 * Descobre quem está usando o app (pela sessão do login) e com qual perfil.
 * Hierarquia: TI (acesso total) · Coordenador (controle geral) > DP > Colaborador. A TI pode "ver como".
 * `ctx` = { t: código da sessão, sim: {perfil, nome} }. A simulação só vale para a TI.
 * Erros que começam com "LOGIN:" fazem a tela voltar para o login.
 */
function usuarioApp_(ctx) {
  const email = emailDaSessao_(ctx && ctx.t);
  if (!email) throw new Error('LOGIN: Entre com seu e-mail e senha.');
  const simular = ctx && ctx.sim;
  const cfg = lerConfig_();
  const equipe = lerEquipeApp_();
  const meu = equipe.filter(function (p) { return p.email === email; })[0];
  const ehCoord = email === String(cfg.coordenador).toLowerCase();
  // O e-mail "de quem faz a manutenção" da aba Configurações também é TI
  const ehTI = email === String(cfg.emailManutencao).toLowerCase() || (meu && meu.ativo && meu.perfil === 'TI');

  let perfil = '';
  if (ehTI) perfil = 'TI';
  else if (ehCoord) perfil = 'Coordenador';
  else if (meu && meu.ativo) perfil = meu.perfil;
  else throw new Error('LOGIN: O acesso de ' + email + ' não está ativo. Fale com o coordenador.');

  const u = {
    email: email, nome: meu ? meu.nome : '', equipe: !!meu,
    perfil: perfil, perfilReal: perfil, simulando: false,
    emailPedidos: email, pessoa: pessoaPorEmail_(email)
  };
  if (simular && ehSuporte_(perfil) && PERFIS_APP.indexOf(simular.perfil) > -1 && !ehSuporte_(simular.perfil)) {
    u.perfil = simular.perfil;
    u.simulando = true;
    const p = equipe.filter(function (x) { return x.nome === simular.nome; })[0];
    if (p) {
      u.nome = p.nome; u.equipe = true; u.emailPedidos = p.email; u.pessoa = pessoaPorEmail_(p.email);
    } else {
      u.nome = ''; u.equipe = false; u.emailPedidos = ''; u.pessoa = null;
    }
  }
  return u;
}

/** TI: acesso total, para arrumar e ajustar o sistema. */
function ehSuporte_(perfil) { return perfil === 'TI'; }

function pode_(u, acao) {
  if (ehSuporte_(u.perfil)) return true;
  const regras = {
    painel: ['Coordenador'],
    rh: ['DP', 'Coordenador'],
    contratos: ['Coordenador'],
    acessos: ['Coordenador'],
    editarQualquerPrazo: ['Coordenador'],
    areaTI: []
  };
  return (regras[acao] || []).indexOf(u.perfil) > -1;
}

function exigir_(u, acao) {
  if (!pode_(u, acao)) throw new Error('Seu perfil (' + u.perfil + ') não tem acesso a esta parte do app.');
}

function ehDono_(u, it) { return u.equipe && u.nome && it.responsavel.toLowerCase() === u.nome.toLowerCase(); }
function ehMeuPedido_(u, it) {
  return !!u.emailPedidos && it.ref.toLowerCase().indexOf('pd|' + u.emailPedidos.toLowerCase() + '|') === 0;
}
/** Pode mudar prazo, responsável e prioridade. */
function podeGerir_(u, it) {
  return pode_(u, 'editarQualquerPrazo') || (u.perfil === 'DP' && it.tipo === TIPO_PESSOAL) || (ehChamado_(it) && atendeArea_(u, areaDoChamado_(it)));
}
/** Pode ver a demanda, comentar e anexar. */
function podeVer_(u, it) { return podeGerir_(u, it) || ehDono_(u, it) || ehMeuPedido_(u, it) || ehMeuChamado_(u, it) || estaNaCadeia_(u, it); }
/** Pode mudar status e observações. */
function podeEditar_(u, it) { return podeGerir_(u, it) || ehDono_(u, it); }

/* ================= CONTEXTO INICIAL ================= */

function appContexto(simular) {
  const u = usuarioApp_(simular);
  const novos = areasQueAtende_(u).length ? contarChamadosNovos_(u) : 0;
  const aprova = temAprovacoes_(u);
  // A TI tem acesso a tudo no servidor, mas o menu dela mostra só a parte técnica.
  // Para ver as telas do negócio (painel do coordenador, contratos, DP), use "Ver como".
  const tecnico = u.perfil === 'TI';
  const tem = {
    chamados: areasQueAtende_(u).length > 0,
    meuschamados: u.equipe,
    ti: pode_(u, 'areaTI'),
    tisaude: pode_(u, 'areaTI'),
    tiferr: pode_(u, 'areaTI'),
    // Mapa do sistema: por enquanto só o coordenador da TI (e-mail da TI em Configurações B20)
    timapa: ehSuporte_(u.perfilReal) && !u.simulando && u.email === String(lerConfig_().emailManutencao || '').trim().toLowerCase(),
    painel: pode_(u, 'painel') && !tecnico,
    meupainel: u.equipe,
    minhas: u.equipe,
    distribuidas: u.equipe && atribuiveis_(u).length > 1,
    calendario: u.equipe || pode_(u, 'painel') || pode_(u, 'rh'),
    contratos: pode_(u, 'contratos') && !tecnico,
    rh: pode_(u, 'rh') && !tecnico,
    pedidosrh: pode_(u, 'rh') && !tecnico,
    aprovacoes: aprova,
    pedidos: u.equipe && emailValido_(u.emailPedidos) && !tecnico,
    acessos: pode_(u, 'acessos')
  };
  const ordem = ['painel', 'chamados', 'meupainel', 'minhas', 'distribuidas', 'calendario', 'aprovacoes', 'contratos', 'rh', 'pedidosrh', 'meuschamados', 'pedidos', 'ti', 'tisaude', 'tiferr', 'timapa', 'acessos'];
  const abas = ordem.filter(function (a) { return tem[a]; });
  const ehManut = ehSuporte_(u.perfilReal);
  return {
    usuario: u,
    abas: abas,
    simulacao: ehManut ? { equipe: (function () {
      // No "Ver como", cada perfil mostra só as pessoas daquele perfil (coordenador inclui o e-mail de Configurações)
      const coord = String(lerConfig_().coordenador).toLowerCase();
      return lerEquipeApp_().filter(function (p) { return p.ativo; }).map(function (p) {
        return { nome: p.nome, setor: p.setor, perfis: [p.perfil].concat(p.email === coord && p.perfil !== 'Coordenador' ? ['Coordenador'] : []) };
      });
    })() } : null,
    contadores: { chamadosNovos: novos, aprovacoes: aprova ? contarAprovacoes_(u) : 0 },
    areasChamado: Object.keys(AREAS_CHAMADO),
    trocarSenha: senhaTemporaria_(u.email),
    departamentos: setoresConhecidos_(),
    todosDepartamentos: PERMITIR_TODOS_DEPARTAMENTOS,
    departamento: depDoCtx_(simular),
    meuSetor: (lerEquipeApp_().filter(function (p) { return p.email === String(u.emailPedidos || '').toLowerCase(); })[0] || {}).setor || '',
    listas: {
      tipos: TIPOS_DEMANDA, status: STATUS_APP, prioridades: PRIORIDADES_APP,
      responsaveis: lerEquipeApp_().map(function (p) { return p.nome; }),
      atribuiveis: atribuiveis_(u),
      vinculos: VINCULOS_APP, tiposAfastamento: TIPOS_AFAST_APP,
      tiposPedido: lerTiposPedido_().map(function (t) { return { tipo: t.tipo, explicacao: t.explicacao, dias: t.dias }; })
    },
    linkPlanilha: (ehSuporte_(u.perfilReal) || u.perfilReal === 'Coordenador') ? planilha_().getUrl() : '',
    limiteAnexoMB: LIMITE_ANEXO_MB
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
  const ref = String(l[COL.REFERENCIA - 1] || '');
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
    aberto: !encerrado_(l[COL.STATUS - 1]),
    ref: ref,
    id: idPublico_(ref)
  };
}

/** Versão do item enviada para a tela: sem a referência interna (que pode ter e-mail). */
function publico_(it, u) {
  const c = {};
  Object.keys(it).forEach(function (k) { if (k !== 'ref') c[k] = it[k]; });
  c.podeEditar = podeEditar_(u, it);
  c.podeGerir = podeGerir_(u, it);
  c.podeRepassar = podeRepassar_(u, it);
  c.ehPedido = it.ref.indexOf('PD|') === 0;
  c.ehChamado = ehChamado_(it);
  if (c.ehChamado) c.area = areaDoChamado_(it);
  return c;
}

function porPrazo_(a, b) {
  const da = a.dias === null ? 99999 : a.dias;
  const db = b.dias === null ? 99999 : b.dias;
  return da - db;
}

/** Lê a linha, confere se ainda é a mesma demanda e garante que ela tenha referência. */
function carregarDemanda_(aba, linha, tarefaConferida) {
  linha = Number(linha);
  if (!(linha >= 2 && linha <= aba.getLastRow())) throw new Error('Demanda não encontrada. Atualize a tela.');
  const l = aba.getRange(linha, 1, 1, TOTAL_COLUNAS).getValues()[0];
  if (String(l[COL.TAREFA - 1] || '') !== String(tarefaConferida)) throw new Error('Esta demanda mudou na planilha. Atualize a tela e tente de novo.');
  garantirReferencia_(aba, linha, l);
  return itemApp_(l, linha);
}

/* ================= MINHAS DEMANDAS ================= */

function appMinhasDemandas(simular) {
  const u = usuarioApp_(simular);
  if (!u.equipe) throw new Error('Seu acesso não está ligado a um nome da Equipe, então não há demandas no seu nome.');
  const hoje = chaveData_(new Date());
  const limite = chaveData_(somarDias_(new Date(), -30));
  const minhas = lerPrazosApp_().filter(function (it) { return ehDono_(u, it); });
  return {
    abertas: minhas.filter(function (it) { return it.aberto; }).sort(porPrazo_).map(function (it) { return publico_(it, u); }),
    concluidas: minhas.filter(function (it) { return !it.aberto && it.concluido && it.concluido >= limite && it.concluido <= hoje; })
      .sort(function (a, b) { return a.concluido < b.concluido ? 1 : -1; }).map(function (it) { return publico_(it, u); })
  };
}

/* ================= MEU PAINEL (de cada colaborador) ================= */

/** Números e gráficos só das demandas atribuídas à própria pessoa. */
function appMeuPainel(simular, ano) {
  const u = usuarioApp_(simular);
  if (!u.equipe) throw new Error('Seu acesso não está ligado a um nome da Equipe.');
  const minhas = lerPrazosApp_().filter(function (it) { return ehDono_(u, it) && it.status !== 'Cancelado'; });
  const dep = depDoCtx_(simular);
  const hojeD = new Date();
  const anoAtual = Number(chaveData_(new Date()).slice(0, 4));
  const anos = {}; anos[anoAtual] = true;
  minhas.forEach(function (it) {
    if (it.recebido) anos[Number(it.recebido.slice(0, 4))] = true;
    if (it.concluido) anos[Number(it.concluido.slice(0, 4))] = true;
  });
  ano = Number(ano) || anoAtual;
  const meses = [];
  for (let m = 0; m < 12; m++) meses.push({ atribuidas: 0, noPrazo: 0, atraso: 0, semPrazo: 0 });
  let atribuidasAno = 0, entreguesAno = 0, noPrazoAno = 0, comPrazoAno = 0;
  minhas.forEach(function (it) {
    if (it.recebido && Number(it.recebido.slice(0, 4)) === ano) { meses[Number(it.recebido.slice(5, 7)) - 1].atribuidas++; atribuidasAno++; }
    if (it.concluido && /conclu/i.test(it.status) && Number(it.concluido.slice(0, 4)) === ano) {
      const m = meses[Number(it.concluido.slice(5, 7)) - 1];
      entreguesAno++;
      if (!it.prazo) m.semPrazo++;
      else { comPrazoAno++; if (it.concluido <= it.prazo) { m.noPrazo++; noPrazoAno++; } else m.atraso++; }
    }
  });
  const abertas = minhas.filter(function (it) { return it.aberto; }).sort(porPrazo_);
  const situacoes = { 'Atrasado': 0, 'Vence em breve': 0, 'No prazo': 0, 'Prazo a definir': 0 };
  abertas.forEach(function (it) { const s = !it.prazo ? 'Prazo a definir' : it.situacao; if (s in situacoes) situacoes[s]++; });
  return {
    ano: ano, anos: Object.keys(anos).map(Number).sort(), meses: meses, situacoes: situacoes,
    kpis: {
      atribuidasAno: atribuidasAno, abertas: abertas.length, atrasadas: situacoes['Atrasado'],
      entreguesAno: entreguesAno, percentualNoPrazo: comPrazoAno ? Math.round(100 * noPrazoAno / comPrazoAno) : null
    },
    departamento: resumoDepartamento_(dep),
    aniversariantes: aniversariantesDoMes_(hojeD.getFullYear(), hojeD.getMonth() + 1, dep),
    atrasadas: abertas.filter(function (it) { return it.situacao === 'Atrasado'; }).map(function (it) { return publico_(it, u); }),
    proximas: abertas.filter(function (it) { return it.situacao === 'Vence em breve'; }).map(function (it) { return publico_(it, u); })
  };
}

/** Abre uma demanda pelo código do link do e-mail (?d=...). */
function appAbrirDemanda(simular, id) {
  const u = usuarioApp_(simular);
  const it = lerPrazosApp_().filter(function (x) { return x.id && x.id === String(id); })[0];
  if (!it) throw new Error('Não encontrei essa demanda. Ela pode ter sido apagada da planilha.');
  if (!podeVer_(u, it)) throw new Error('Esta demanda não está no seu nome.');
  return publico_(it, u);
}

/* ================= PAINEL DO COORDENADOR ================= */

function appPainel(simular, ano) {
  const u = usuarioApp_(simular);
  exigir_(u, 'painel');
  const dep = depDoCtx_(simular);
  const itens = filtrarPorDep_(lerPrazosApp_(), dep);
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

  const pub = function (it) { return publico_(it, u); };
  return {
    departamento: dep,
    kpis: kpis,
    atencao: atencao.map(pub),
    todos: abertos.sort(porPrazo_).map(pub),
    carga: Object.keys(carga).map(function (k) { return carga[k]; })
      .sort(function (a, b) { return b.abertos - a.abertos; }),
    graficos: graficosPainel_(itens, abertos, ano)
  };
}

/** Os mesmos números dos gráficos da aba Painel da planilha, para o ano escolhido. */
function graficosPainel_(itens, abertos, ano) {
  const anoAtual = Number(chaveData_(new Date()).slice(0, 4));
  const anos = {};
  anos[anoAtual] = true;
  itens.forEach(function (it) {
    if (it.recebido) anos[Number(it.recebido.slice(0, 4))] = true;
    if (it.concluido) anos[Number(it.concluido.slice(0, 4))] = true;
  });
  ano = Number(ano) || anoAtual;
  const meses = [];
  for (let m = 1; m <= 12; m++) meses.push({ recebidas: 0, noPrazo: 0, atraso: 0, semPrazo: 0 });
  const origens = {};
  itens.forEach(function (it) {
    if (it.recebido && Number(it.recebido.slice(0, 4)) === ano) {
      meses[Number(it.recebido.slice(5, 7)) - 1].recebidas++;
      const o = origemDe_(it.origem);
      origens[o] = (origens[o] || 0) + 1;
    }
    if (it.concluido && /conclu/i.test(it.status) && Number(it.concluido.slice(0, 4)) === ano) {
      const m = meses[Number(it.concluido.slice(5, 7)) - 1];
      if (!it.prazo) m.semPrazo++;
      else if (it.concluido <= it.prazo) m.noPrazo++;
      else m.atraso++;
    }
  });
  const situacoes = { 'Atrasado': 0, 'Vence em breve': 0, 'No prazo': 0, 'Prazo a definir': 0 };
  abertos.forEach(function (it) {
    const s = !it.prazo ? 'Prazo a definir' : it.situacao;
    if (s in situacoes) situacoes[s]++;
  });
  return {
    ano: ano,
    anos: Object.keys(anos).map(Number).sort(),
    meses: meses,
    origens: Object.keys(origens).map(function (k) { return { origem: k, total: origens[k] }; })
      .sort(function (a, b) { return b.total - a.total; }),
    situacoes: situacoes
  };
}

/* ================= CALENDÁRIO ================= */

/** Demandas com prazo no mês (abertas e concluídas), só as que a pessoa pode ver. */
function appCalendario(simular, ano, mes) {
  const u = usuarioApp_(simular);
  if (!(u.equipe || pode_(u, 'painel') || pode_(u, 'rh'))) throw new Error('Seu perfil não tem calendário.');
  const chave = ano + '-' + ('0' + mes).slice(-2);
  const dep = depDoCtx_(simular);
  const itens = filtrarPorDep_(lerPrazosApp_(), dep).filter(function (it) {
    return it.prazo && it.prazo.slice(0, 7) === chave && it.status !== 'Cancelado' && podeVer_(u, it);
  }).map(function (it) { return publico_(it, u); });
  return { ano: Number(ano), mes: Number(mes), itens: itens, todos: pode_(u, 'painel'), departamento: dep,
    ausencias: ausenciasVisiveis_(u, Number(ano), Number(mes)).filter(function (a) { return !dep || a.setor === dep; }),
    compromissos: compromissosDoMes_(u, Number(ano), Number(mes), dep),
    aniversarios: aniversariantesDoMes_(Number(ano), Number(mes), dep),
    podeCompromisso: u.equipe && emailValido_(u.emailPedidos) };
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
    const atual = carregarDemanda_(aba, linha, tarefaConferida);
    linha = atual.linha;
    if (!podeEditar_(u, atual)) throw new Error('Você só pode alterar as demandas que estão no seu nome.');
    const geral = podeGerir_(u, atual);

    const onde = 'Linha ' + linha + ' - ' + atual.tarefa.slice(0, 60);
    const hoje = chaveData_(new Date());
    const m = mudancas || {};
    if (m.prioridade === '') delete m.prioridade;
    const mudou = [];
    let concluiuAgora = false;

    const querMudarGestao = (m.prazo !== undefined && m.prazo !== atual.prazo) ||
      (m.prioridade !== undefined && m.prioridade !== atual.prioridade);
    if (querMudarGestao && !geral) throw new Error('Só o coordenador pode mudar prazo ou prioridade.');
    const trocaResp = m.responsavel !== undefined && m.responsavel !== atual.responsavel;
    if (trocaResp && !podeRepassar_(u, atual)) throw new Error('Só quem coordena pode passar esta demanda para outra pessoa.');
    if (trocaResp && !podeAtribuirPara_(u, m.responsavel, atual)) throw new Error('Você só pode passar demandas para a sua equipe.');

    if (m.status !== undefined && m.status !== atual.status) {
      if (STATUS_APP.indexOf(m.status) === -1) throw new Error('Status inválido.');
      aba.getRange(linha, COL.STATUS).setValue(m.status);
      historicoApp_('Prazos', onde, 'Status', atual.status, m.status, u);
      mudou.push('Status: ' + atual.status + ' → ' + m.status);
      const concluido = /conclu/i.test(m.status);
      if (concluido && !atual.concluido) aba.getRange(linha, COL.CONCLUIDO).setValue(hoje);
      if (ehChamado_(atual) && (concluido || m.status === 'Cancelado')) {
        avisarAutorChamado_(atual, concluido ? 'Seu chamado foi resolvido por ' + (u.nome || u.email) + '. Se ainda tiver algum problema, comente no próprio chamado.'
          : 'Seu chamado foi cancelado por ' + (u.nome || u.email) + '. Veja o motivo nos comentários.');
      }
      if (!concluido && atual.concluido) aba.getRange(linha, COL.CONCLUIDO).clearContent();
      if (concluido) concluiuAgora = true;
    }
    if (m.obs !== undefined && String(m.obs).trim() !== atual.obs && (String(m.obs).trim() || atual.obs)) {
      const nova = String(m.obs).trim();
      aba.getRange(linha, COL.OBS).setValue(nova);
      historicoApp_('Prazos', onde, 'Observações', atual.obs, nova, u);
      mudou.push('Observações atualizadas');
    }
    if (m.prazo !== undefined && m.prazo !== atual.prazo) {
      if (m.prazo && !/^\d{4}-\d{2}-\d{2}$/.test(m.prazo)) throw new Error('Data de prazo inválida.');
      if (m.prazo) aba.getRange(linha, COL.PRAZO).setValue(m.prazo); else aba.getRange(linha, COL.PRAZO).clearContent();
      const novo = m.prazo ? formatar_(dataDeTexto_(m.prazo)) : 'A definir';
      historicoApp_('Prazos', onde, 'Prazo', atual.prazoTexto, novo, u);
      mudou.push('Prazo: ' + atual.prazoTexto + ' → ' + novo);
    }
    if (m.prioridade !== undefined && m.prioridade !== atual.prioridade) {
      if (PRIORIDADES_APP.indexOf(m.prioridade) === -1) throw new Error('Prioridade inválida.');
      aba.getRange(linha, COL.PRIORIDADE).setValue(m.prioridade);
      historicoApp_('Prazos', onde, 'Prioridade', atual.prioridade, m.prioridade, u);
      mudou.push('Prioridade: ' + (atual.prioridade || '-') + ' → ' + m.prioridade);
    }
    if (m.responsavel !== undefined && m.responsavel !== atual.responsavel) {
      const nomes = lerEquipeApp_().map(function (p) { return p.nome; });
      if (m.responsavel && nomes.indexOf(m.responsavel) === -1) throw new Error('Responsável precisa estar na aba Equipe.');
      aba.getRange(linha, COL.RESPONSAVEL).setValue(m.responsavel);
      historicoApp_('Prazos', onde, 'Responsável', atual.responsavel, m.responsavel, u);
      if (!atual.ref) { atual.ref = 'ID|' + Utilities.getUuid(); aba.getRange(linha, COL.REFERENCIA).setValue(atual.ref); }
      if (m.responsavel) registrarDistribuicao_(atual.ref, u.nome || u.email, m.responsavel, 'Repassada', '', atual.tarefa);
      mudou.push('Responsável: ' + (atual.responsavel || 'ninguém') + ' → ' + (m.responsavel || 'ninguém'));
      if (m.responsavel) avisarNovaDemanda_(m.responsavel, {
        tipo: atual.tipo || '-', processo: atual.processo || '-', assunto: atual.tarefa,
        prazo: m.prazo ? formatar_(dataDeTexto_(m.prazo)) : atual.prazoTexto, ref: atual.ref });
    }
    if (mudou.length) registrarLinhaTempo_(atual, u, 'Alteração', mudou.join(' · '));
    SpreadsheetApp.flush();
    if (concluiuAgora) executar_('Avisar quem distribuiu', function () { avisarConclusaoNaCadeia_(atual, u); });
    return publico_(itemApp_(aba.getRange(linha, 1, 1, TOTAL_COLUNAS).getValues()[0], linha), u);
  } finally {
    trava.releaseLock();
  }
}

/* ================= NOVA DEMANDA ================= */

/** dados: { tipo, processo, orgao, tarefa, responsavel, prazo, prioridade, obs } */
function appNovaDemanda(simular, dados) {
  const u = usuarioApp_(simular);
  if (!(u.equipe || pode_(u, 'painel') || pode_(u, 'rh'))) throw new Error('Seu perfil não registra demandas.');
  const d = dados || {};
  const resp = String(d.responsavel || '').trim();
  if (resp && !podeAtribuirPara_(u, resp)) throw new Error('Você só pode passar demandas para você mesmo ou para a sua equipe.');
  const trava = LockService.getDocumentLock();
  trava.waitLock(20000);
  try {
    return criarDemanda_(u, d, null);
  } finally {
    trava.releaseLock();
  }
}

/**
 * Grava uma demanda nova (quem chama segura a trava). `mae`: a demanda da qual esta é uma parte.
 * Se o responsável for outra pessoa, fica registrado quem distribuiu (aba Distribuição) e ela recebe e-mail.
 */
function criarDemanda_(u, d, mae) {
  const tarefa = String(d.tarefa || '').trim();
  if (!tarefa) throw new Error('Descreva o que precisa ser feito.');
  const tipo = TIPOS_DEMANDA.indexOf(d.tipo) > -1 ? d.tipo : 'Demanda interna';
  const resp = String(d.responsavel || '').trim();
  const nomes = lerEquipeApp_().map(function (p) { return p.nome; });
  if (resp && nomes.indexOf(resp) === -1) throw new Error('Responsável precisa estar na aba Equipe.');
  const prazo = /^\d{4}-\d{2}-\d{2}$/.test(String(d.prazo || '')) ? d.prazo : '';
  const prioridade = PRIORIDADES_APP.indexOf(d.prioridade) > -1 ? d.prioridade : 'Média';

  const aba = planilha_().getSheetByName(ABA_PRAZOS);
  const linha = proximaLinhaVazia_(aba);
  const ref = 'AP|' + Utilities.getUuid();
  aba.getRange(linha, COL.TIPO, 1, 5).setValues([[tipo, String(d.processo || '-').trim() || '-',
    String(d.orgao || '-').trim() || '-', tarefa, resp]]);
  if (prazo) aba.getRange(linha, COL.PRAZO).setValue(prazo);
  const obs = ((mae ? 'Parte de: ' + String(mae.tarefa).slice(0, 120) + '. ' : '') +
    'Registrado por ' + (u.nome || u.email) + ' pelo app.' + (prazo ? '' : ' Prazo a definir.') +
    (d.obs ? ' ' + String(d.obs).trim() : '')).trim();
  aba.getRange(linha, COL.STATUS, 1, 5).setValues([[
    'Pendente', prioridade, obs, (resp && prazo) ? '' : 'Novo: aguardando resumo', 'App web'
  ]]);
  aba.getRange(linha, COL.RECEBIDO).setValue(chaveData_(new Date()));
  aba.getRange(linha, COL.REFERENCIA).setValue(ref);
  historicoApp_('Prazos', 'Linha ' + linha + ' - ' + tarefa.slice(0, 60), 'Nova demanda', '', tarefa, u);
  registrarLinhaTempo_({ ref: ref, tarefa: tarefa }, u, 'Alteração', mae ? 'Parte criada a partir de: ' + mae.tarefa : 'Demanda registrada pelo app');
  const outro = resp && resp.toLowerCase() !== String(u.nome).toLowerCase();
  if (outro || mae) registrarDistribuicao_(ref, u.nome || u.email, resp, mae ? 'Parte' : 'Distribuída', mae ? mae.ref : '', tarefa);
  SpreadsheetApp.flush();
  if (outro) {
    avisarNovaDemanda_(resp, { tipo: tipo, processo: String(d.processo || '-'), assunto: tarefa,
      prazo: prazo ? formatar_(dataDeTexto_(prazo)) : 'a definir', ref: ref });
  }
  return { linha: linha, ref: ref };
}

/* ================= DP ================= */

const COLS_PESSOAS_APP = ['matricula', 'nome', 'cargo', 'setor', 'vinculo', 'gestor', 'email', 'admissao',
  'nascimento', 'fimContrato', 'feriasGozadas', 'proximoExame', 'desligamento', 'obs'];
const DATAS_PESSOAS_APP = ['admissao', 'nascimento', 'fimContrato', 'proximoExame', 'desligamento'];

function appRH(simular, ano) {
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
  const prazos = lerPrazosApp_().filter(function (it) { return it.aberto && it.tipo === TIPO_PESSOAL; }).sort(porPrazo_)
    .map(function (it) { return publico_(it, u); });
  const dep = depDoCtx_(simular);
  if (dep) for (let i = pessoas.length - 1; i >= 0; i--) if (pessoas[i].setor !== dep) pessoas.splice(i, 1);
  const contar = function (s) { return pessoas.filter(function (p) { return p.situacao === s; }).length; };
  return {
    departamento: dep,
    pessoas: pessoas,
    prazos: prazos,
    graficos: graficosRH_(ano),
    kpis: { ativos: pessoas.length - contar('Desligado'), afastados: contar('Afastado'), ferias: contar('De férias'),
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
