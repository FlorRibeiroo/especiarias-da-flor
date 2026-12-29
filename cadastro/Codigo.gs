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
  props.setProperty('ADMIN', Session.getEffectiveUser().getEmail());   // quem recebe os avisos e entra na área da administradora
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
    if (adm) enviarEmail(adm, 'Cadastro novo no clube', 'Chegou um cadastro novo (' + plano + ').\n\nConfira o pagamento e confirme na área da administradora. Se preferir, mude o Status para "Ativa" na planilha: ' + planilha().getUrl());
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
    prepararAcesso(f, l, p);
    if (!v[C.enviado - 1]) { enviarCodigo(p); f.getRange(l, C.enviado).setValue(new Date()); }
  }
}

/* cria o código e a validade, se ainda não existirem */
function prepararAcesso(f, l, p) {
  if (!p.codigo) { p.codigo = novoCodigo(); f.getRange(l, C.codigo).setValue(p.codigo); }
  if (!p.validade && MESES[p.plano]) { p.validade = somarMeses(new Date(), MESES[p.plano]); f.getRange(l, C.validade).setValue(p.validade); }
}
function somarMeses(d, n) { const r = new Date(d); r.setMonth(r.getMonth() + n); return r; }

function enviarCodigo(p) {
  enviarEmail(p.email, 'Seu acesso à área das assinantes 🌸',
    'Oi, ' + p.nome.split(/\s+/)[0] + '!\n\nSua assinatura do clube Especiarias da Flor está ativa. Que bom ter você com a gente!\n\nSeu código de acesso: ' + p.codigo +
    '\nEntre com este e-mail e o código em: ' + SITE + '\n\nO código é só seu, não compartilhe.\n\nCom carinho, Flor Ribeiro');
}

/* =====================================================================
   ÁREA DA ADMINISTRADORA: conferir o pedido e confirmar o pagamento.
   Só abre para a dona da planilha, logada no Google.
   ===================================================================== */
function souAdmin() {
  const adm = PropertiesService.getScriptProperties().getProperty('ADMIN'), eu = Session.getActiveUser().getEmail();
  return !!adm && !!eu && adm.toLowerCase() === eu.toLowerCase();
}
function exigirAdmin() { if (!souAdmin()) throw new Error('Página restrita.'); }

function doGet() {
  // para os outros vai só um texto, sem página: assim ninguém de fora alcança as funções abaixo
  if (!souAdmin()) return ContentService.createTextOutput('Página restrita.');
  return HtmlService.createHtmlOutput(PAGINA_ADM).setTitle('Administração do clube').addMetaTag('viewport', 'width=device-width, initial-scale=1');
}

function abaPagamentos() {
  const ss = planilha();
  let p = ss.getSheetByName('Pagamentos');
  if (!p) {
    p = ss.insertSheet('Pagamentos');
    p.appendRow(['Confirmado em', 'Pedido', 'Nome', 'E-mail', 'Plano', 'Forma de pagamento', 'Valor (R$)', 'Válida até', 'Comprovante']);
    p.setFrozenRows(1);
  }
  return p;
}
function pedidoUsado(pedido) { return !!pedido && abaPagamentos().getDataRange().getValues().slice(1).some(l => String(l[1]) === pedido); }

function admLista() {
  exigirAdmin();
  const data = d => d ? Utilities.formatDate(d, FUSO, 'dd/MM/yyyy') : '';
  return {planilha: planilha().getUrl(), pessoas: aba('Assinantes').getDataRange().getValues().slice(1).map(pessoa).filter(p => p.email)
    .map(p => ({nome: p.nome, email: p.email, plano: p.plano, status: p.status, validade: data(p.validade)}))};
}

/* lê a mensagem do pedido que chegou no WhatsApp */
function admConferir(msg) {
  exigirAdmin();
  msg = String(msg || '').slice(0, 5000);
  const campo = re => { const m = re.exec(msg); return m ? m[1].trim() : ''; };
  const limpo = s => String(s).normalize('NFD').replace(/[\u0300-\u036f]/g, '').toLowerCase().replace(/\s+/g, ' ').trim();
  const pedido = campo(/Pedido:\s*(ED-[A-Z0-9-]+)/i).toUpperCase(), nome = campo(/^\s*Nome:\s*(.+)$/m), email = campo(/E-mail do cadastro:\s*(\S+)/i).toLowerCase();
  const pag = campo(/Pagamento:\s*(.+)/), total = campo(/^\s*Total:\s*R\$\s*([\d.,]+)/m);
  const todas = aba('Assinantes').getDataRange().getValues().slice(1).map(pessoa);
  let achadas = email ? todas.filter(p => p.email === email) : [];
  if (!achadas.length && nome) achadas = todas.filter(p => limpo(p.nome) === limpo(nome));
  return {pedido: pedido, nome: nome, email: achadas.length === 1 ? achadas[0].email : '', repetidas: achadas.length > 1,
    plano: /Assinatura anual/i.test(msg) ? 'anual' : /Assinatura do bimestre/i.test(msg) ? 'bimestre' : '',
    forma: /^pix/i.test(pag) ? 'Pix' : /^cart/i.test(pag) ? 'Cartão' : '', valor: total, usado: pedidoUsado(pedido)};
}

function admConfirmar(d) {
  exigirAdmin();
  const plano = Object.prototype.hasOwnProperty.call(PLANOS, d.plano) ? PLANOS[d.plano] : '';
  const forma = ['Pix', 'Cartão', 'Dinheiro'].indexOf(d.forma) >= 0 ? d.forma : '';
  const v = String(d.valor || '').replace(/[^\d.,]/g, ''), valor = Number(v.indexOf(',') >= 0 ? v.replace(/\./g, '').replace(',', '.') : v);
  const pedido = String(d.pedido || '').trim().toUpperCase().slice(0, 40), arq = d.comprovante;
  if (!plano) return erro('Escolha o plano.');
  if (!forma) return erro('Escolha a forma de pagamento.');
  if (!(valor > 0)) return erro('Confira o valor recebido.');
  if (arq && !/^(image\/(jpeg|png|webp|heic|heif)|application\/pdf)$/.test(arq.tipo)) return erro('O comprovante precisa ser foto ou PDF.');
  if (arq && String(arq.dados).length > 11500000) return erro('O comprovante passa de 8 MB. Mande um arquivo menor.');

  const trava = LockService.getScriptLock(); trava.waitLock(15000);
  let p;
  try {
    if (pedidoUsado(pedido)) return erro('Este pedido já foi confirmado antes.');
    const f = aba('Assinantes'), linhas = f.getDataRange().getValues();
    const k = linhas.findIndex((l, i) => i > 0 && pessoa(l).email === String(d.email || '').toLowerCase());
    if (k < 0) return erro('Escolha o cadastro da assinante.');
    p = pessoa(linhas[k]);
    const l = k + 1, link = arq ? guardarComprovante(arq, pedido || p.nome) : '';
    // renovação: os meses novos contam a partir do fim da validade atual
    const base = p.validade && ativa(p) ? p.validade : new Date();
    p.plano = plano; p.validade = somarMeses(base, MESES[plano]); p.status = 'Ativa';
    f.getRange(l, C.plano).setValue(plano); f.getRange(l, C.validade).setValue(p.validade); f.getRange(l, C.status).setValue('Ativa');
    prepararAcesso(f, l, p);
    abaPagamentos().appendRow([new Date(), pedido, p.nome, p.email, plano, forma, valor, p.validade, link].map(semFormula));
    try { enviarCodigo(p); f.getRange(l, C.enviado).setValue(new Date()); } catch (x) { console.error(x); p.semEmail = true; }
    SpreadsheetApp.flush();
  } finally { trava.releaseLock(); }
  return {ok: true, nome: p.nome, validade: Utilities.formatDate(p.validade, FUSO, 'dd/MM/yyyy'), semEmail: !!p.semEmail};
}

function guardarComprovante(arq, nome) {
  const props = PropertiesService.getScriptProperties();
  let id = props.getProperty('COMPROVANTES');
  if (!id) { id = DriveApp.createFolder('PRIVADO - Comprovantes do clube').getId(); props.setProperty('COMPROVANTES', id); }
  const fim = arq.tipo === 'application/pdf' ? '.pdf' : '.' + arq.tipo.split('/')[1].replace('jpeg', 'jpg');
  return DriveApp.getFolderById(id).createFile(Utilities.newBlob(Utilities.base64Decode(arq.dados), arq.tipo, 'Comprovante ' + nome + fim)).getUrl();
}

const PAGINA_ADM = String.raw`<!DOCTYPE html><html lang="pt-BR"><head><base target="_blank"><style>
*{box-sizing:border-box}body{margin:0;background:#F2F5FF;color:#141B45;font:16px/1.5 system-ui,sans-serif}[hidden]{display:none!important}
header{background:linear-gradient(120deg,#0B1233,#2E3F9E);color:#fff;padding:20px}header h1{margin:0;font:600 24px Georgia,serif}
main{max-width:720px;margin:0 auto;padding:20px;display:grid;gap:18px}.c{background:#fff;border:1px solid #DCE3F7;border-radius:18px;padding:20px;display:grid;gap:12px}
h2{margin:0;font:600 20px Georgia,serif}p{margin:0;color:#4A5280}label{display:grid;gap:4px;font-weight:500;font-size:15px}
input,select,textarea{font:inherit;width:100%;min-height:44px;border:2px solid #DCE3F7;border-radius:12px;padding:8px 12px;background:#fff;color:inherit}
.d{display:grid;grid-template-columns:repeat(auto-fit,minmax(200px,1fr));gap:12px}button{font:inherit;font-weight:700;min-height:48px;border:0;border-radius:99px;background:#D91E63;color:#fff;cursor:pointer;padding:10px 22px}
button.v{background:#157A41}button:disabled{opacity:.5}:focus-visible{outline:3px solid #FFC233;outline-offset:2px}.m{font-weight:600;color:#B01450}.m.ok{color:#157A41}.m:empty{display:none}
ul{margin:0;padding:0;list-style:none;display:grid;gap:8px}li{border:1px solid #E3E8FA;border-radius:12px;padding:10px 12px;overflow-wrap:anywhere}li small{display:block;color:#4A5280}a{color:#B01450;font-weight:700}
</style></head><body><header><h1>Administração do clube</h1></header><main>
<section class="c"><h2>1. Cole a mensagem do pedido</h2><p>Copie do WhatsApp a mensagem inteira que a pessoa mandou.</p>
<label>Mensagem do pedido<textarea id="msg" rows="6"></textarea></label><button id="conferir">Conferir pedido</button><p class="m" id="m1" role="status"></p></section>
<section class="c"><h2>2. Confirme o pagamento</h2>
<label>Cadastro da assinante<select id="email"></select></label>
<div class="d"><label>Plano<select id="plano"><option value="">Escolha</option><option value="bimestre">Assinatura do bimestre</option><option value="anual">Assinatura anual</option></select></label>
<label>Forma de pagamento<select id="forma"><option value="">Escolha</option><option>Pix</option><option>Cartão</option><option>Dinheiro</option></select></label></div>
<div class="d"><label>Valor recebido (R$)<input id="valor" inputmode="decimal"></label><label>Número do pedido<input id="pedido"></label></div>
<label>Comprovante, foto ou PDF (opcional)<input id="arq" type="file" accept="image/*,application/pdf"></label>
<button class="v" id="confirmar">Confirmar pagamento e enviar o código</button><p class="m" id="m2" role="status"></p></section>
<section class="c"><h2>Aguardando pagamento</h2><ul id="fila"></ul><p><a id="plan" href="#">Abrir a planilha</a> · <a href="https://claude.ai/artifact/Cwh6wgPbAjHhq9mNX485Aw">Produtos da loja</a></p></section>
</main><script>
var $ = function (i) { return document.getElementById(i); };
function rodar(fn, arg) { return new Promise(function (ok, no) { var r = google.script.run.withSuccessHandler(ok).withFailureHandler(no); arg === undefined ? r[fn]() : r[fn](arg); }); }
function dizer(i, t, ok) { $(i).textContent = t; $(i).className = 'm' + (ok ? ' ok' : ''); }
function falha(i) { return function () { dizer(i, 'Não deu certo agora. Atualize a página e veja na planilha antes de tentar de novo.'); }; }
function opcao(v, t) { var o = document.createElement('option'); o.value = v; o.textContent = t; return o; }
function listar() {
  return rodar('admLista').then(function (r) {
    var s = $('email'), antes = s.value; s.replaceChildren(opcao('', 'Escolha'));
    var peso = function (p) { return p.status === 'Aguardando pagamento' ? 0 : 1; };
    r.pessoas.sort(function (a, b) { return peso(a) - peso(b) || a.nome.localeCompare(b.nome); }).forEach(function (p) { s.append(opcao(p.email, p.nome + ' (' + p.email + ') · ' + p.status + (p.validade ? ' até ' + p.validade : ''))); });
    s.value = antes; $('plan').href = r.planilha;
    var fila = r.pessoas.filter(function (p) { return !peso(p); });
    $('fila').replaceChildren.apply($('fila'), fila.length ? fila.map(function (p) { var l = document.createElement('li'), q = document.createElement('small'); l.textContent = p.nome; q.textContent = p.plano + ' · ' + p.email; l.append(q); return l; }) : ['Ninguém na fila agora.']);
  });
}
$('conferir').onclick = function () {
  var b = this; if (!$('msg').value.trim()) return dizer('m1', 'Cole a mensagem primeiro.');
  b.disabled = true; dizer('m1', '');
  rodar('admConferir', $('msg').value).then(function (r) {
    $('email').value = r.email; $('plano').value = r.plano; $('forma').value = r.forma; $('valor').value = r.valor; $('pedido').value = r.pedido; dizer('m2', '');
    if (r.usado) dizer('m1', 'Atenção: o pedido ' + r.pedido + ' já foi confirmado antes.');
    else if (!r.plano) dizer('m1', 'Não achei uma assinatura do clube nesta mensagem.');
    else if (!r.email) dizer('m1', r.repetidas ? 'Há mais de um cadastro com esse nome. Escolha o certo abaixo.' : 'Não achei o cadastro de ' + (r.nome || 'quem pediu') + '. Escolha na lista ou peça para a pessoa se cadastrar.');
    else dizer('m1', 'Pedido encontrado! Veja se o dinheiro caiu e confirme abaixo.', true);
  }).catch(falha('m1')).then(function () { b.disabled = false; });
};
function ler(f) { return new Promise(function (ok, no) { if (!f) return ok(null); var r = new FileReader(); r.onload = function () { ok({tipo: f.type, dados: r.result.split(',')[1]}); }; r.onerror = no; r.readAsDataURL(f); }); }
$('confirmar').onclick = function () {
  var b = this, f = $('arq').files[0];
  if (!$('email').value) return dizer('m2', 'Escolha o cadastro da assinante.');
  if (f && f.size > 8e6) return dizer('m2', 'O comprovante passa de 8 MB. Mande um arquivo menor.');
  b.disabled = true; dizer('m2', 'Confirmando...', true);
  ler(f).then(function (c) { return rodar('admConfirmar', {email: $('email').value, plano: $('plano').value, forma: $('forma').value, valor: $('valor').value, pedido: $('pedido').value, comprovante: c}); }).then(function (r) {
    if (!r.ok) return dizer('m2', r.erro);
    dizer('m2', 'Pagamento de ' + r.nome + ' confirmado! Assinatura válida até ' + r.validade + '. ' + (r.semEmail ? 'Mas o e-mail não saiu: copie o código da planilha e mande pelo WhatsApp.' : 'O código foi por e-mail.'), !r.semEmail);
    ['msg', 'plano', 'forma', 'valor', 'pedido', 'arq', 'email'].forEach(function (i) { $(i).value = ''; }); dizer('m1', '');
    return listar().catch(function () {});
  }).catch(falha('m2')).then(function () { b.disabled = false; });
};
listar().catch(falha('m1'));
</script></body></html>`;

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
