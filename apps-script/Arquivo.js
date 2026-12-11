/**
 * CAPACIDADE DO SISTEMA e ARQUIVAMENTO ANUAL.
 *
 * Capacidade: mede o quanto a planilha e o armazenamento interno do script já usaram dos
 * limites do Google e avisa (teste de saúde + Área de TI) quando passar de 60%.
 *
 * Arquivamento: todo ano, a partir de 10 de janeiro, as demandas ENCERRADAS (Concluído ou
 * Cancelado) do ano anterior saem da aba Prazos e vão para uma planilha de arquivo
 * "Arquivo <ano> - Controle de Prazos", com os comentários e o histórico delas.
 * Demandas ainda abertas ficam na planilha principal. Antes de arquivar, o sistema
 * faz uma cópia de segurança completa.
 */

const LIMITE_CELULAS = 10000000;       // limite do Google Planilhas por arquivo
const LIMITE_PROPRIEDADES = 500 * 1024; // limite do armazenamento interno do script (bytes)
const ALERTA_CAPACIDADE = 0.6;
const DIA_ARQUIVAMENTO = 10;           // arquiva o ano anterior a partir de 10/jan

/* ================= CAPACIDADE ================= */

function medirCapacidade_() {
  const ss = planilha_();
  let celulas = 0;
  const abas = ss.getSheets().map(function (a) {
    const cel = a.getMaxRows() * a.getMaxColumns();
    celulas += cel;
    return { nome: a.getName(), linhas: Math.max(a.getLastRow() - 1, 0), celulas: cel };
  }).sort(function (a, b) { return b.celulas - a.celulas; });

  const props = PropertiesService.getScriptProperties().getProperties();
  let bytes = 0, sessoes = 0, senhas = 0;
  const agora = Date.now();
  let acessos30 = 0;
  Object.keys(props).forEach(function (k) {
    bytes += k.length + String(props[k]).length;
    if (k.indexOf('sessl:') === 0) sessoes++;
    if (k.indexOf('senha:') === 0) senhas++;
    if (k.indexOf('ultimo:') === 0 && agora - new Date(props[k]).getTime() <= 30 * 86400000) acessos30++;
  });
  const prazos = ss.getSheetByName(ABA_PRAZOS);
  const linhasPrazos = prazos ? Math.max(prazos.getLastRow() - 1, 0) : 0;
  const pctCelulas = celulas / LIMITE_CELULAS;
  const pctProps = bytes / LIMITE_PROPRIEDADES;

  const avisos = [];
  if (pctCelulas >= ALERTA_CAPACIDADE) avisos.push('A planilha já usa ' + Math.round(pctCelulas * 100) + '% do limite de células do Google. Faça o arquivamento e apague linhas/colunas vazias; se continuar alto, é hora de pensar em banco de dados (SQL).');
  if (pctProps >= ALERTA_CAPACIDADE) avisos.push('O armazenamento interno (senhas e sessões) está em ' + Math.round(pctProps * 100) + '%. Com muitos usuários, vale migrar o login para um banco de dados.');
  if (linhasPrazos >= 20000) avisos.push('A aba Prazos tem ' + linhasPrazos + ' linhas e o app pode ficar lento. Rode o arquivamento.');

  return {
    celulas: celulas, pctCelulas: Math.round(pctCelulas * 1000) / 10,
    bytesProps: bytes, pctProps: Math.round(pctProps * 1000) / 10,
    linhasPrazos: linhasPrazos, sessoesLongas: sessoes, senhas: senhas,
    usuariosAtivos: lerEquipeApp_().filter(function (p) { return p.ativo; }).length, acessos30: acessos30,
    abas: abas.slice(0, 8), avisos: avisos
  };
}

/* ================= ARQUIVAMENTO ================= */

/** Data que define o ano da demanda encerrada: Concluído em, senão Recebido em, senão Prazo. */
function anoDaLinha_(l) {
  const d = [l[COL.CONCLUIDO - 1], l[COL.RECEBIDO - 1], l[COL.PRAZO - 1]].filter(function (x) { return x instanceof Date; })[0];
  return d ? Number(Utilities.formatDate(d, fuso_(), 'yyyy')) : null;
}

/** Quais linhas sairiam se arquivasse até `ano` (inclusive). */
function linhasParaArquivar_(ano) {
  const aba = planilha_().getSheetByName(ABA_PRAZOS);
  if (aba.getLastRow() < 2) return { aba: aba, linhas: [], valores: [] };
  const valores = aba.getRange(2, 1, aba.getLastRow() - 1, TOTAL_COLUNAS).getValues();
  const linhas = [];
  valores.forEach(function (l, i) {
    if (!String(l[COL.TAREFA - 1]).trim() && !String(l[COL.TIPO - 1]).trim()) return;
    if (!encerrado_(l[COL.STATUS - 1])) return;
    const a = anoDaLinha_(l);
    if (a !== null && a <= ano) linhas.push(i + 2);
  });
  return { aba: aba, linhas: linhas, valores: valores };
}

function arquivoDoAno_(ano) {
  const props = PropertiesService.getScriptProperties();
  const id = props.getProperty('arquivoId:' + ano);
  if (id) { try { return SpreadsheetApp.openById(id); } catch (e) { /* apagado: cria outro */ } }
  const nomePasta = 'Arquivo - Controle de Prazos';
  const it = DriveApp.getFoldersByName(nomePasta);
  const pasta = it.hasNext() ? it.next() : DriveApp.createFolder(nomePasta);
  const arq = SpreadsheetApp.create('Arquivo ' + ano + ' - ' + planilha_().getName());
  DriveApp.getFileById(arq.getId()).moveTo(pasta);
  props.setProperty('arquivoId:' + ano, arq.getId());
  return arq;
}

function abaDoArquivo_(arq, nome, cabecalho) {
  let aba = arq.getSheetByName(nome);
  if (!aba) {
    const primeira = arq.getSheets()[0];
    aba = (arq.getSheets().length === 1 && primeira.getLastRow() === 0 && primeira.getName() !== nome) ? primeira.setName(nome) : arq.insertSheet(nome);
  }
  if (aba.getLastRow() === 0) {
    aba.getRange(1, 1, 1, cabecalho.length).setValues([cabecalho]).setFontWeight('bold').setBackground('#1F3864').setFontColor('#ffffff');
    aba.setFrozenRows(1);
  }
  return aba;
}

/** Copia as linhas para o arquivo do ano e só depois apaga da planilha principal. */
function arquivarAte_(ano, quem) {
  const trava = LockService.getScriptLock();
  trava.waitLock(30000);
  try {
    const sel = linhasParaArquivar_(ano);
    if (!sel.linhas.length) return { ano: ano, demandas: 0, comentarios: 0, historico: 0, link: '' };

    try { fazerCopiaSeguranca_(); } catch (e) { throw new Error('A cópia de segurança antes de arquivar falhou, por isso nada foi arquivado: ' + e.message); }

    const ss = planilha_();
    const arq = arquivoDoAno_(ano);
    const cabPrazos = sel.aba.getRange(1, 1, 1, TOTAL_COLUNAS).getDisplayValues()[0];
    const destino = abaDoArquivo_(arq, 'Prazos', cabPrazos);
    const dados = sel.linhas.map(function (n) { return sel.valores[n - 2]; });
    destino.getRange(destino.getLastRow() + 1, 1, dados.length, TOTAL_COLUNAS).setValues(dados);

    // Comentários e anexos (os arquivos continuam na pasta de anexos; só o registro muda de lugar)
    const refs = {};
    dados.forEach(function (l) { const r = String(l[COL.REFERENCIA - 1] || ''); if (r) refs[r] = true; });
    let nCom = 0;
    const abaCom = ss.getSheetByName(ABA_COMENTARIOS);
    if (abaCom && abaCom.getLastRow() >= 2) {
      const vc = abaCom.getRange(2, 1, abaCom.getLastRow() - 1, 8).getValues();
      const mover = [], manter = [];
      vc.forEach(function (r) { (refs[String(r[1])] ? mover : manter).push(r); });
      if (mover.length) {
        const dc = abaDoArquivo_(arq, 'Comentários', abaCom.getRange(1, 1, 1, 8).getValues()[0]);
        dc.getRange(dc.getLastRow() + 1, 1, mover.length, 8).setValues(mover);
        reescreverAba_(abaCom, manter, 8);
        nCom = mover.length;
      }
    }

    // Histórico de alterações do ano arquivado (e anteriores)
    let nHist = 0;
    const abaHist = ss.getSheetByName('Histórico de alterações');
    if (abaHist && abaHist.getLastRow() >= 2) {
      const vh = abaHist.getRange(2, 1, abaHist.getLastRow() - 1, 7).getValues();
      const mover = [], manter = [];
      vh.forEach(function (r) {
        const m = String(r[0] instanceof Date ? Utilities.formatDate(r[0], fuso_(), 'dd/MM/yyyy') : r[0]).match(/\d{2}\/\d{2}\/(\d{4})/);
        (m && Number(m[1]) <= ano ? mover : manter).push(r);
      });
      if (mover.length) {
        const dh = abaDoArquivo_(arq, 'Histórico de alterações', abaHist.getRange(1, 1, 1, 7).getValues()[0]);
        dh.getRange(dh.getLastRow() + 1, 1, mover.length, 7).setValues(mover);
        reescreverAba_(abaHist, manter, 7);
        nHist = mover.length;
      }
    }

    // Confere antes de apagar
    SpreadsheetApp.flush();
    if (destino.getLastRow() - 1 < dados.length) throw new Error('A cópia para o arquivo não conferiu. Nada foi apagado da aba Prazos.');
    apagarLinhas_(sel.aba, sel.linhas);

    const props = PropertiesService.getScriptProperties();
    props.setProperty('arquivado:' + ano, new Date().toISOString());
    const reg = JSON.parse(props.getProperty('arquivamentos') || '[]');
    reg.unshift({ ano: ano, quando: new Date().toISOString(), demandas: dados.length, comentarios: nCom, historico: nHist, quem: quem || 'automático', id: arq.getId() });
    props.setProperty('arquivamentos', JSON.stringify(reg.slice(0, 20)));
    return { ano: ano, demandas: dados.length, comentarios: nCom, historico: nHist, link: arq.getUrl() };
  } finally {
    trava.releaseLock();
  }
}

/** Apaga linhas de baixo para cima, juntando as que estão em sequência. */
function apagarLinhas_(aba, linhas) {
  const ordenadas = linhas.slice().sort(function (a, b) { return b - a; });
  let i = 0;
  while (i < ordenadas.length) {
    let fim = ordenadas[i], ini = fim;
    while (i + 1 < ordenadas.length && ordenadas[i + 1] === ini - 1) { i++; ini = ordenadas[i]; }
    aba.deleteRows(ini, fim - ini + 1);
    i++;
  }
}

/** Reescreve o corpo de uma aba (abaixo do cabeçalho) só com as linhas que ficam. */
function reescreverAba_(aba, linhas, colunas) {
  const ultima = aba.getLastRow();
  if (ultima >= 2) aba.getRange(2, 1, ultima - 1, colunas).clearContent();
  if (linhas.length) aba.getRange(2, 1, linhas.length, colunas).setValues(linhas);
}

/** Rotina diária: a partir de 10/jan, arquiva uma vez o ano anterior. */
function arquivamentoAnual_() {
  const hoje = new Date();
  const ano = Number(Utilities.formatDate(hoje, fuso_(), 'yyyy')) - 1;
  if (Number(Utilities.formatDate(hoje, fuso_(), 'M')) === 1 && Number(Utilities.formatDate(hoje, fuso_(), 'd')) < DIA_ARQUIVAMENTO) return null;
  if (PropertiesService.getScriptProperties().getProperty('arquivado:' + ano)) return null;
  return arquivarAte_(ano, 'automático');
}

/* ================= TELA (Área de TI) ================= */

function appCapacidade(ctx) {
  const u = usuarioApp_(ctx);
  exigir_(u, 'areaTI');
  const anoAtual = Number(Utilities.formatDate(new Date(), fuso_(), 'yyyy'));
  const props = PropertiesService.getScriptProperties();
  const previa = linhasParaArquivar_(anoAtual - 1).linhas.length;
  let hist = [];
  try { hist = JSON.parse(props.getProperty('arquivamentos') || '[]'); } catch (e) { hist = []; }
  return {
    capacidade: medirCapacidade_(),
    arquivo: {
      anoSugerido: anoAtual - 1, prontasParaArquivar: previa,
      proximoAutomatico: (function () {
        const jaFeito = !!props.getProperty('arquivado:' + (anoAtual - 1));
        const antesDoDia = Number(Utilities.formatDate(new Date(), fuso_(), 'M')) === 1 && Number(Utilities.formatDate(new Date(), fuso_(), 'd')) < DIA_ARQUIVAMENTO;
        if (jaFeito) return '10/01/' + (anoAtual + 1) + ' (ano ' + anoAtual + ')';
        if (antesDoDia) return '10/01/' + anoAtual + ' (ano ' + (anoAtual - 1) + ')';
        return 'na próxima rotina diária (ano ' + (anoAtual - 1) + ')';
      })(),
      historico: hist.map(function (h) {
        return { ano: h.ano, quando: Utilities.formatDate(new Date(h.quando), fuso_(), 'dd/MM/yyyy HH:mm'), demandas: h.demandas,
                 comentarios: h.comentarios, historico: h.historico, quem: h.quem,
                 link: h.id ? 'https://docs.google.com/spreadsheets/d/' + h.id + '/edit' : '' };
      })
    }
  };
}

/** TI: arquiva agora as demandas encerradas até o ano escolhido (nunca o ano atual). */
function appArquivarAgora(ctx, ano) {
  const u = usuarioApp_(ctx);
  exigir_(u, 'areaTI');
  const anoAtual = Number(Utilities.formatDate(new Date(), fuso_(), 'yyyy'));
  ano = Number(ano);
  if (!(ano >= 2000 && ano < anoAtual)) throw new Error('Só dá para arquivar anos que já terminaram.');
  const r = arquivarAte_(ano, u.email);
  historicoApp_('Prazos', 'Arquivamento', 'Arquivo de ' + ano, '', r.demandas + ' demanda(s) arquivada(s)', u);
  return r;
}
