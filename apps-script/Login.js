/**
 * LOGIN PRÓPRIO DO APP: e-mail e senha.
 *
 * - Quem pode ter senha: quem está Ativo na aba Equipe, o coordenador e a manutenção (aba Configurações).
 * - A senha nunca é guardada: só um resumo (hash) com sal, nas Propriedades do script
 *   (não aparece na planilha).
 * - Primeiro acesso e "esqueci a senha": o sistema manda por e-mail um link com código de uso único.
 * - Sessão: um código aleatório guardado no navegador. Vale 6 horas sem uso,
 *   ou 30 dias se a pessoa marcar "Manter conectado".
 * - 5 senhas erradas seguidas bloqueiam o e-mail por 15 minutos.
 */

const SESSAO_SEGUNDOS = 6 * 60 * 60;
const SESSAO_LONGA_DIAS = 30;
const ITERACOES_SENHA = 1000;

/* ================= SESSÃO ================= */

function emailDaSessao_(token) {
  token = String(token || '');
  if (!/^[a-f0-9]{32,64}$/.test(token)) return '';
  const cache = CacheService.getScriptCache();
  const props = PropertiesService.getScriptProperties();
  let s = null;
  try { s = JSON.parse(cache.get('sess:' + token) || 'null'); } catch (e) { s = null; }
  if (!s) {
    const longa = props.getProperty('sessl:' + token);
    if (longa) {
      const d = JSON.parse(longa);
      if (d.exp > Date.now()) s = { e: d.email, c: d.criada || 0 };
      else props.deleteProperty('sessl:' + token);
    }
  }
  if (!s) return '';
  // Sessões criadas antes de um "desconectar" (troca de senha, TI, acesso desativado) não valem mais
  const corte = Number(props.getProperty('corte:' + s.e) || 0);
  if (s.c <= corte) { cache.remove('sess:' + token); props.deleteProperty('sessl:' + token); return ''; }
  cache.put('sess:' + token, JSON.stringify(s), SESSAO_SEGUNDOS); // renova a cada uso
  return s.e;
}

function criarSessao_(email, lembrar) {
  const token = (Utilities.getUuid() + Utilities.getUuid()).replace(/-/g, '');
  const criada = Date.now() + 1; // sempre depois de um "desconectar" feito no mesmo instante
  CacheService.getScriptCache().put('sess:' + token, JSON.stringify({ e: email, c: criada }), SESSAO_SEGUNDOS);
  if (lembrar) {
    PropertiesService.getScriptProperties().setProperty('sessl:' + token,
      JSON.stringify({ email: email, criada: criada, exp: criada + SESSAO_LONGA_DIAS * 86400000 }));
  }
  limparSessoesVencidas_();
  return token;
}

function limparSessoesVencidas_() {
  const props = PropertiesService.getScriptProperties();
  const todas = props.getProperties();
  Object.keys(todas).forEach(function (k) {
    if (k.indexOf('sessl:') !== 0 && k.indexOf('codigo:') !== 0) return;
    try { if (JSON.parse(todas[k]).exp < Date.now()) props.deleteProperty(k); } catch (e) { props.deleteProperty(k); }
  });
}

/** Desconecta a pessoa de todos os aparelhos (troca de senha, TI, acesso removido). */
function encerrarSessoesDe_(email) {
  const props = PropertiesService.getScriptProperties();
  props.setProperty('corte:' + email, String(Date.now()));
  const todas = props.getProperties();
  Object.keys(todas).forEach(function (k) {
    if (k.indexOf('sessl:') !== 0) return;
    try { if (JSON.parse(todas[k]).email === email) props.deleteProperty(k); } catch (e) { /* ignora */ }
  });
}

/* ================= SENHAS ================= */

function resumoSenha_(senha, sal) {
  let h = sal + '|' + senha;
  for (let i = 0; i < ITERACOES_SENHA; i++) {
    h = Utilities.base64Encode(Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, h + sal, Utilities.Charset.UTF_8));
  }
  return h;
}

function guardarSenha_(email, senha, temporaria) {
  const sal = Utilities.getUuid();
  PropertiesService.getScriptProperties().setProperty('senha:' + email,
    JSON.stringify({ sal: sal, hash: resumoSenha_(senha, sal), quando: new Date().toISOString(), temporaria: temporaria === true }));
}

function temSenha_(email) { return !!PropertiesService.getScriptProperties().getProperty('senha:' + String(email).toLowerCase()); }

function apagarSenha_(email) {
  email = String(email).toLowerCase();
  PropertiesService.getScriptProperties().deleteProperty('senha:' + email);
  encerrarSessoesDe_(email);
}

function validarRegrasSenha_(senha) {
  senha = String(senha || '');
  if (senha.length < 8) throw new Error('A senha precisa ter pelo menos 8 caracteres.');
  if (!/[A-Za-zÀ-ú]/.test(senha) || !/\d/.test(senha)) throw new Error('A senha precisa ter letras e números.');
  return senha;
}

/** Perfil que este e-mail teria (sem sessão). Vazio = não pode entrar. */
function perfilDoEmail_(email) {
  email = String(email || '').trim().toLowerCase();
  if (!emailValido_(email)) return '';
  const cfg = lerConfig_();
  if (email === String(cfg.emailManutencao).toLowerCase()) return 'TI';
  const p = lerEquipeApp_().filter(function (x) { return x.email === email; })[0];
  if (p && p.ativo && p.perfil === 'TI') return 'TI';
  if (email === String(cfg.coordenador).toLowerCase()) return 'Coordenador';
  return p && p.ativo ? p.perfil : '';
}

/** Senha temporária (criada pela TI): a pessoa precisa trocar no próximo login. */
function senhaTemporaria_(email) {
  const v = PropertiesService.getScriptProperties().getProperty('senha:' + String(email).toLowerCase());
  try { return !!(v && JSON.parse(v).temporaria); } catch (e) { return false; }
}

/* ================= CÓDIGOS DE USO ÚNICO (primeiro acesso e esqueci a senha) ================= */

function criarCodigo_(email, horas) {
  const codigo = Utilities.getUuid().replace(/-/g, '');
  PropertiesService.getScriptProperties().setProperty('codigo:' + codigo,
    JSON.stringify({ email: email, exp: Date.now() + horas * 3600000 }));
  return codigo;
}

function lerCodigo_(codigo) {
  codigo = String(codigo || '');
  if (!/^[a-f0-9]{32}$/.test(codigo)) return null;
  const v = PropertiesService.getScriptProperties().getProperty('codigo:' + codigo);
  if (!v) return null;
  const d = JSON.parse(v);
  if (d.exp < Date.now()) { PropertiesService.getScriptProperties().deleteProperty('codigo:' + codigo); return null; }
  return d;
}

/** Manda o link para criar (ou trocar) a senha. */
function enviarLinkSenha_(email, nome, primeiraVez) {
  const url = urlApp_();
  if (!url) throw new Error('O link do app não está na aba Configurações (linha 21).');
  const horas = primeiraVez ? 48 : 1;
  const link = url + '?senha=' + criarCodigo_(email, horas);
  MailApp.sendEmail({
    to: email, name: 'Controle de Prazos',
    subject: primeiraVez ? 'Crie sua senha do Controle de Prazos' : 'Redefinir sua senha do Controle de Prazos',
    htmlBody: '<div style="font-family:Arial;font-size:14px"><p>Olá' + (nome ? ', ' + nome : '') + '.</p>' +
      (primeiraVez ? '<p>Seu acesso ao app <b>Controle de Prazos</b> foi liberado. Para entrar, crie sua senha:</p>'
                   : '<p>Recebemos um pedido para redefinir sua senha do <b>Controle de Prazos</b>.</p>') +
      '<p><a href="' + link + '" style="display:inline-block;background:#1F3864;color:#fff;padding:10px 18px;border-radius:6px;' +
      'text-decoration:none;font-weight:bold">' + (primeiraVez ? 'Criar minha senha' : 'Criar nova senha') + '</a></p>' +
      '<p style="color:#666">O link vale por ' + (primeiraVez ? '48 horas' : '1 hora') + ' e só pode ser usado uma vez. ' +
      'Depois, entre sempre pelo endereço do app com seu e-mail e a senha.</p>' +
      (primeiraVez ? '' : '<p style="color:#666">Se não foi você, ignore este e-mail: sua senha atual continua valendo.</p>') + '</div>'
  });
}

/* ================= FUNÇÕES CHAMADAS PELA TELA DE LOGIN ================= */

function appLogin(email, senha, lembrar, dep) {
  email = String(email || '').trim().toLowerCase();
  const generico = 'E-mail ou senha incorretos.';
  const cache = CacheService.getScriptCache();
  const chaveFalhas = 'falhas:' + email;
  const falhas = Number(cache.get(chaveFalhas) || 0);
  if (falhas >= 5) throw new Error('Muitas tentativas erradas. Espere 15 minutos ou use "Esqueci a senha".');

  const perfil = perfilDoEmail_(email);
  const guardada = perfil ? PropertiesService.getScriptProperties().getProperty('senha:' + email) : null;
  if (perfil && !guardada) throw new Error('Você ainda não criou sua senha. Clique em "Primeiro acesso ou esqueci a senha".');
  const d = guardada ? JSON.parse(guardada) : null;
  if (!d || resumoSenha_(String(senha || ''), d.sal) !== d.hash) {
    cache.put(chaveFalhas, String(falhas + 1), 15 * 60);
    Utilities.sleep(600);
    throw new Error(generico);
  }
  cache.remove(chaveFalhas);
  PropertiesService.getScriptProperties().setProperty('ultimo:' + email, new Date().toISOString());
  // Departamento escolhido na tela de login ('' = todos)
  const depOk = depDoCtx_({ dep: dep });
  if (String(dep || '').trim() && !depOk) throw new Error('Departamento não encontrado. Escolha outro na lista.');
  if (!depOk && !PERMITIR_TODOS_DEPARTAMENTOS && setoresConhecidos_().length) throw new Error('Escolha o departamento.');
  return { token: criarSessao_(email, lembrar === true), trocarSenha: d.temporaria === true, dep: depOk };
}

/** Troca de senha de quem já está logado (obrigatória depois de uma senha temporária). */
function appTrocarSenha(ctx, atual, nova) {
  const u = usuarioApp_(ctx);
  const email = u.email;
  const v = PropertiesService.getScriptProperties().getProperty('senha:' + email);
  const d = v ? JSON.parse(v) : null;
  if (!d || resumoSenha_(String(atual || ''), d.sal) !== d.hash) throw new Error('A senha atual não confere.');
  validarRegrasSenha_(nova);
  if (String(nova) === String(atual)) throw new Error('A nova senha precisa ser diferente da atual.');
  guardarSenha_(email, String(nova), false);
  encerrarSessoesDe_(email);
  return { token: criarSessao_(email, false) };
}

function appSair(ctx) {
  const token = String(ctx && ctx.t || '');
  if (!token) return true;
  CacheService.getScriptCache().remove('sess:' + token);
  PropertiesService.getScriptProperties().deleteProperty('sessl:' + token);
  return true;
}

/** Primeiro acesso ou esqueci a senha. A resposta é sempre a mesma, para não revelar quem tem acesso. */
function appPedirSenha(email) {
  email = String(email || '').trim().toLowerCase();
  const resposta = 'Se este e-mail tiver acesso liberado, você vai receber em instantes um link para criar a senha. Confira também a caixa de spam.';
  if (!emailValido_(email)) throw new Error('Digite um e-mail válido.');
  const cache = CacheService.getScriptCache();
  const chave = 'pedidosenha:' + email;
  const vezes = Number(cache.get(chave) || 0);
  if (vezes >= 3) return resposta;
  cache.put(chave, String(vezes + 1), 3600);
  if (!perfilDoEmail_(email)) return resposta;
  const p = lerEquipeApp_().filter(function (x) { return x.email === email; })[0];
  try { enviarLinkSenha_(email, p ? p.nome : '', !temSenha_(email)); } catch (e) { registrarErro_('link de senha', e); }
  return resposta;
}

function appValidarCodigo(codigo) {
  const d = lerCodigo_(codigo);
  if (!d || !perfilDoEmail_(d.email)) throw new Error('Este link venceu ou já foi usado. Peça um novo em "Primeiro acesso ou esqueci a senha".');
  return { email: d.email };
}

function appDefinirSenha(codigo, senha, lembrar) {
  const d = lerCodigo_(codigo);
  if (!d || !perfilDoEmail_(d.email)) throw new Error('Este link venceu ou já foi usado. Peça um novo em "Primeiro acesso ou esqueci a senha".');
  validarRegrasSenha_(senha);
  const trava = LockService.getScriptLock();
  trava.waitLock(20000);
  try {
    PropertiesService.getScriptProperties().deleteProperty('codigo:' + String(codigo));
    encerrarSessoesDe_(d.email);
    guardarSenha_(d.email, String(senha));
    CacheService.getScriptCache().remove('falhas:' + d.email);
    PropertiesService.getScriptProperties().setProperty('ultimo:' + d.email, new Date().toISOString());
  } finally {
    trava.releaseLock();
  }
  return { token: criarSessao_(d.email, lembrar === true) };
}

/** Coordenador: (re)envia o link para a pessoa criar ou redefinir a senha. */
function appEnviarConvite(ctx, linha, nomeConferido) {
  const u = usuarioApp_(ctx);
  exigir_(u, 'acessos');
  const p = appAcessos(ctx).equipe.filter(function (x) { return x.linha === Number(linha); })[0];
  if (!p || p.nome !== String(nomeConferido)) throw new Error('Esta pessoa mudou na planilha. Atualize a tela.');
  if (!p.ativo) throw new Error('Ative o acesso de ' + p.nome + ' antes de enviar o link.');
  enviarLinkSenha_(p.email.toLowerCase(), p.nome, !temSenha_(p.email));
  historicoApp_('Equipe', p.nome, 'Link de senha enviado', '', p.email, u);
  return true;
}
