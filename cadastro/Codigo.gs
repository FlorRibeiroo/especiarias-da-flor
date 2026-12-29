/* =====================================================================
   ESPECIARIAS DA FLOR: cadastro e área das assinantes
   Este código roda no Google Apps Script, na conta Google da administradora.
   Os cadastros ficam numa planilha PRIVADA criada pela função instalar().
   Nunca coloque dados de assinantes neste repositório: ele é público.
   Passo a passo da instalação: cadastro/README.md
   ===================================================================== */

const SITE = 'https://florribeiroo.github.io/especiarias-da-flor/#assinantes';
const WHATS = 'https://wa.me/5581998197366';
const FUSO = 'America/Recife';
const COLUNAS = ['Cadastro em', 'Status', 'Válida até', 'Nome', 'Nascimento', 'WhatsApp', 'E-mail', 'Plano', 'Endereço', 'Responsável (menor de 18)', 'WhatsApp do responsável', 'Aceites', 'Código', 'Código enviado em'];
const C = {status: 2, validade: 3, nome: 4, email: 7, plano: 8, codigo: 13, enviado: 14};
const PLANOS = {bimestre: 'Assinatura do bimestre', anual: 'Assinatura anual'};
const MESES = {'Assinatura do bimestre': 2, 'Assinatura anual': 12};

/* ---------- rode uma vez ---------- */
function instalar() {
  const props = PropertiesService.getScriptProperties();
  if (props.getProperty('PLANILHA')) { Logger.log('Já instalado: ' + planilha().getUrl()); return; }
  const ss = SpreadsheetApp.create('PRIVADO - Assinantes do clube Especiarias da Flor');
  ss.setSpreadsheetTimeZone(FUSO);

  const a = ss.getSheets()[0].setName('Assinantes');
  a.getRange(1, 1, 1, COLUNAS.length).setValues([COLUNAS]).setFontWeight('bold');
  a.setFrozenRows(1);
  a.getRange('D2:M').setNumberFormat('@');
  a.getRange('C2:C').setNumberFormat('dd/mm/yyyy');
  a.getRange('B2:B').setDataValidation(SpreadsheetApp.newDataValidation().requireValueInList(['Aguardando pagamento', 'Ativa', 'Encerrada'], true).build());

  const m = ss.insertSheet('Mural');
  m.getRange(1, 1, 1, 5).setValues([['Mostrar', 'Tipo', 'Título', 'Texto', 'Link']]).setFontWeight('bold');
  m.getRange(2, 1, 3, 5).setValues([
    ['Não', 'Leitura do bimestre', 'Nome do livro', 'Escreva aqui o recado sobre a leitura.', ''],
    ['Não', 'Encontro', 'Data e horário', 'Escreva aqui o recado sobre o encontro.', 'https://'],
    ['Não', 'Convite de escrita', 'Tema do mês', 'Escreva aqui os temas de cada semana.', '']]);
  m.setFrozenRows(1);
  m.getRange('A2:A').setDataValidation(SpreadsheetApp.newDataValidation().requireValueInList(['Sim', 'Não'], true).build());
  m.getRange('B2:B').setDataValidation(SpreadsheetApp.newDataValidation().requireValueInList(['Leitura do bimestre', 'Encontro', 'Convite de escrita', 'Aviso'], true).build());

  ScriptApp.newTrigger('aoEditar').forSpreadsheet(ss).onEdit().create();
  props.setProperty('PLANILHA', ss.getId());
  props.setProperty('ADMIN', Session.getEffectiveUser().getEmail());   // quem recebe o aviso de cadastro novo
  Logger.log('Pronto! Sua planilha: ' + ss.getUrl());
}

/* ---------- pedidos que chegam do site ---------- */
function doPost(e) {
  let r;
  try {
    const d = JSON.parse(e.postData.contents);
    const acoes = {cadastrar: cadastrar, entrar: entrar, reenviar: reenviar};
    r = Object.prototype.hasOwnProperty.call(acoes, d.acao) ? acoes[d.acao](d) : {ok: false, erro: 'Pedido inválido.'};
  } catch (x) {
    console.error(x);
    r = {ok: false, erro: 'Não deu certo agora. Tente de novo daqui a pouco.'};
  }
  return ContentService.createTextOutput(JSON.stringify(r)).setMimeType(ContentService.MimeType.JSON);
}

function cadastrar(d) {
  if (d.site) return {ok: true};                       // campo escondido: só robô preenche
  const t = (v, n) => String(v == null ? '' : v).trim().slice(0, n);
  const nome = t(d.nome, 120), email = t(d.email, 160).toLowerCase(), endereco = t(d.endereco, 400);
  const fone = t(d.whatsapp, 30).replace(/\D/g, ''), respNome = t(d.respNome, 120), respFone = t(d.respWhatsapp, 30).replace(/\D/g, '');
  const anos = idade(t(d.nascimento, 10));
  const plano = Object.prototype.hasOwnProperty.call(PLANOS, d.plano) ? PLANOS[d.plano] : '';
  if (nome.length < 3) return erro('Escreva seu nome completo.');
  if (anos === null) return erro('Confira a data de nascimento.');
  if (fone.length < 10 || fone.length > 13) return erro('Confira o WhatsApp, com DDD.');
  if (!emailValido(email)) return erro('Confira o e-mail.');
  if (!plano) return erro('Escolha o plano.');
  if (endereco.length < 10) return erro('Escreva o endereço completo para o kit.');
  if (anos < 18 && (respNome.length < 3 || respFone.length < 10)) return erro('Para menores de 18 anos, preencha os dados da pessoa responsável.');
  if (d.aceite !== true) return erro('Para se cadastrar, é preciso aceitar as regrinhas e o uso dos dados.');
  if (passouDoLimite('geral-cad', 20, 3600)) return erro('Muitos cadastros agora. Tente de novo daqui a pouco.');

  const trava = LockService.getScriptLock();
  trava.waitLock(15000);
  try {
    if (achar(email)) {
      // a tela responde igual, para não revelar quem já é do clube
      if (!passouDoLimite('dup-' + email, 1, 3600)) enviarEmail(email, 'Você já tem cadastro no clube', 'Oi! Este e-mail já tem cadastro no clube Especiarias da Flor.\n\nPara entrar ou receber seu código de novo: ' + SITE + '\nSe quiser corrigir algum dado, fale com a gente no WhatsApp: ' + WHATS + '\n\nCom carinho, Flor Ribeiro');
      return {ok: true};
    }
    const n = t(d.nascimento, 10).split('-');
    const linha = [new Date(), 'Aguardando pagamento', '', nome, n[2] + '/' + n[1] + '/' + n[0], fone, email, plano, endereco,
      anos < 18 ? respNome : '', anos < 18 ? respFone : '', 'Regrinhas e uso dos dados: aceito', '', ''];
    aba('Assinantes').appendRow(linha.map(semFormula));
    SpreadsheetApp.flush();
  } finally { trava.releaseLock(); }
  avisarCadastro(email, plano);
  return {ok: true};
}

/* e-mails que saem na hora do cadastro: um para a pessoa, outro para a administradora.
   Se o envio falhar (o Gmail tem limite por dia), o cadastro continua salvo. */
function avisarCadastro(email, plano) {
  try {
    enviarEmail(email, 'Recebemos seu cadastro no clube 🌸',
      'Oi! Recebemos seu cadastro no clube Especiarias da Flor (' + plano + ').\n\nO pagamento é combinado pela loja, no WhatsApp: ' + WHATS + '\n\nAssim que ele for confirmado, você recebe outro e-mail com o seu código para entrar na área das assinantes.\n\nSe não foi você que se cadastrou, é só avisar pelo WhatsApp e a gente apaga.\n\nCom carinho, Flor Ribeiro');
  } catch (x) { console.error(x); }
  try {
    const adm = PropertiesService.getScriptProperties().getProperty('ADMIN');
    if (adm) enviarEmail(adm, 'Cadastro novo no clube', 'Chegou um cadastro novo (' + plano + ').\n\nConfira o pagamento e mude o Status para "Ativa" na planilha: ' + planilha().getUrl());
  } catch (x) { console.error(x); }
}

function entrar(d) {
  const email = String(d.email || '').trim().toLowerCase(), codigo = String(d.codigo || '').toUpperCase().replace(/[^A-Z0-9]/g, '');
  if (!emailValido(email) || !codigo) return erro('Preencha o e-mail e o código.');
  if (passouDoLimite('login-' + email, 8, 900)) return erro('Muitas tentativas. Espere 15 minutos e tente de novo.');
  const p = achar(email);
  if (!p || !p.codigo || p.codigo !== codigo) return erro('E-mail ou código não conferem.');
  if (!ativa(p)) return erro('Sua assinatura não está ativa. Fale com a gente pelo WhatsApp.');
  const itens = aba('Mural').getDataRange().getValues().slice(1)
    .filter(l => l[0] === 'Sim' && (l[2] || l[3]))
    .map(l => ({tipo: texto(l[1]), titulo: texto(l[2]), texto: texto(l[3]), link: /^https?:\/\/[^\s]+\.[^\s]+/i.test(String(l[4])) ? String(l[4]) : ''}));
  return {ok: true, nome: p.nome.split(/\s+/)[0], plano: p.plano, validade: p.validade ? Utilities.formatDate(p.validade, FUSO, 'dd/MM/yyyy') : '', itens: itens};
}

function reenviar(d) {
  const email = String(d.email || '').trim().toLowerCase();
  if (!emailValido(email)) return erro('Confira o e-mail.');
  if (!passouDoLimite('reenvio-' + email, 2, 3600) && !passouDoLimite('geral-reenvio', 30, 3600)) {
    const p = achar(email);
    if (p && p.codigo && ativa(p)) enviarCodigo(p);
  }
  return {ok: true};
}

/* ---------- quando você muda o Status para "Ativa", o código sai por e-mail ---------- */
function aoEditar(e) {
  const r = e.range, f = r.getSheet();
  if (f.getName() !== 'Assinantes' || r.getColumn() > C.status || r.getLastColumn() < C.status) return;
  for (let l = Math.max(2, r.getRow()); l <= r.getLastRow(); l++) {
    const v = f.getRange(l, 1, 1, COLUNAS.length).getValues()[0], p = pessoa(v);
    if (p.status !== 'Ativa' || !emailValido(p.email)) continue;
    if (!p.codigo) { p.codigo = novoCodigo(); f.getRange(l, C.codigo).setValue(p.codigo); }
    if (!p.validade && MESES[p.plano]) {
      const ate = new Date(); ate.setMonth(ate.getMonth() + MESES[p.plano]);
      f.getRange(l, C.validade).setValue(ate); p.validade = ate;
    }
    if (!v[C.enviado - 1]) { enviarCodigo(p); f.getRange(l, C.enviado).setValue(new Date()); }
  }
}

function enviarCodigo(p) {
  enviarEmail(p.email, 'Seu acesso à área das assinantes 🌸',
    'Oi, ' + p.nome.split(/\s+/)[0] + '!\n\nSua assinatura do clube Especiarias da Flor está ativa. Que bom ter você com a gente!\n\nSeu código de acesso: ' + p.codigo +
    '\nEntre com este e-mail e o código em: ' + SITE + '\n\nO código é só seu, não compartilhe.\n\nCom carinho, Flor Ribeiro');
}

/* ---------- ajudantes ---------- */
/* manda o texto simples e também uma versão em que os endereços viram links com nome */
function enviarEmail(para, assunto, corpo) {
  const html = corpo.replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;').replace(/"/g, '&quot;')
    .replace(/(?:WhatsApp: )?https:\/\/[^\s<]+/g, u => {
      const url = u.replace('WhatsApp: ', '');
      return '<a href="' + url + '">' + (url === WHATS ? 'WhatsApp' : url === SITE ? 'Área das assinantes' : 'Abrir a planilha') + '</a>';
    }).replace(/\n/g, '<br>');
  MailApp.sendEmail(para, assunto, corpo, {name: 'Especiarias da Flor', htmlBody: html});
}
function planilha() { return SpreadsheetApp.openById(PropertiesService.getScriptProperties().getProperty('PLANILHA')); }
function aba(n) { return planilha().getSheetByName(n); }
function erro(m) { return {ok: false, erro: m}; }
function texto(v) { return v instanceof Date ? Utilities.formatDate(v, FUSO, 'dd/MM/yyyy') : String(v == null ? '' : v); }
function semFormula(v) { return typeof v === 'string' && /^[=+\-@]/.test(v) ? "'" + v : v; }
function emailValido(s) { return /^[^\s@,;<>]+@[^\s@,;<>]+\.[^\s@,;<>]{2,}$/.test(s); }
function pessoa(v) {
  return {status: v[C.status - 1], validade: v[C.validade - 1] instanceof Date ? v[C.validade - 1] : null, nome: String(v[C.nome - 1]),
    email: String(v[C.email - 1]).trim().toLowerCase(), plano: String(v[C.plano - 1]), codigo: String(v[C.codigo - 1]).trim().toUpperCase()};
}
function achar(email) {
  return aba('Assinantes').getDataRange().getValues().slice(1).map(pessoa).filter(p => p.email === email)[0] || null;
}
function ativa(p) {
  const dia = d => Utilities.formatDate(d, FUSO, 'yyyy-MM-dd');
  return p.status === 'Ativa' && (!p.validade || dia(p.validade) >= dia(new Date()));
}
function idade(s) {
  const m = /^(\d{4})-(\d{2})-(\d{2})$/.exec(s); if (!m) return null;
  const n = new Date(+m[1], +m[2] - 1, +m[3]), h = new Date();
  if (n.getMonth() !== +m[2] - 1 || n > h) return null;
  let a = h.getFullYear() - n.getFullYear();
  if (h.getMonth() < n.getMonth() || (h.getMonth() === n.getMonth() && h.getDate() < n.getDate())) a--;
  return a > 110 ? null : a;
}
function novoCodigo() {
  const letras = 'ABCDEFGHJKMNPQRSTUVWXYZ23456789';
  const b = Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, Utilities.getUuid() + Utilities.getUuid());
  return b.slice(0, 8).map(x => letras[(x + 256) % 256 % letras.length]).join('');
}
function passouDoLimite(chave, max, segundos) {
  const c = CacheService.getScriptCache(), k = 'lim-' + chave.slice(0, 200), n = +(c.get(k) || 0);
  if (n >= max) return true;
  c.put(k, String(n + 1), segundos);
  return false;
}
