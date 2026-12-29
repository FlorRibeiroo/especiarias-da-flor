/* Gera regrinhas-do-clube.pdf a partir da lista de regras do index.html */
const {chromium} = require('playwright'), path = require('path'), {execFileSync} = require('child_process');
const raiz = path.join(__dirname, '..');
const curl = u => execFileSync('curl', ['-sSfL', '-A', 'Mozilla/5.0 (X11; Linux x86_64) AppleWebKit/537.36 Chrome/130 Safari/537.36', u], {maxBuffer: 1e8});
(async () => {
  let css = curl('https://fonts.googleapis.com/css2?family=Fraunces:ital,opsz,wght@0,9..144,600;1,9..144,400&family=DM+Sans:wght@400;700&display=swap').toString();
  for (const u of new Set(css.match(/https:\/\/[^)]+\.woff2/g))) css = css.replaceAll(u, 'data:font/woff2;base64,' + curl(u).toString('base64'));
  const b = await chromium.launch(), p = await b.newPage();
  await p.goto('file://' + path.join(raiz, 'index.html') + '#regrinhas', {waitUntil: 'domcontentloaded'});
  const {regras, flor} = await p.evaluate(() => ({regras: document.getElementById('lista-regras').innerHTML, flor: document.getElementById('logo-grande').innerHTML}));
  await p.setContent(`<!DOCTYPE html><html lang="pt-BR"><title>Regrinhas do clube | Especiarias da Flor</title><style>${css}
  @page{size:A4;margin:0}*{box-sizing:border-box;-webkit-print-color-adjust:exact}body{margin:0;width:210mm;height:295mm;overflow:hidden;display:flex;flex-direction:column;font:10.2pt/1.4 "DM Sans";color:#141B45;background:#F2F5FF}
  header{background:linear-gradient(120deg,#0B1233,#1D2B6B 65%,#2E3F9E);color:#fff;padding:8mm 16mm;display:flex;align-items:center;gap:8mm}
  header svg{width:24mm;flex:none}h1{font:600 28pt/1.1 Fraunces;margin:0}h1 em{font-weight:400;color:#FFB3CF}header p{margin:2mm 0 0;color:#D5DCFF;font-size:11.5pt}
  ol{list-style:none;counter-reset:r;margin:0;padding:6mm 14mm 0;display:grid;grid-template-columns:1fr 1fr;gap:3.5mm 4.5mm;flex:1;align-content:space-between}
  li{counter-increment:r;background:#fff;border:.3mm solid #DCE3F7;border-radius:4mm;padding:3.8mm 5mm 3.8mm 17mm;position:relative}
  li::before{content:counter(r);position:absolute;left:4.5mm;top:4.5mm;width:9mm;height:9mm;border-radius:50%;background:#FF3D7F;color:#fff;display:grid;place-items:center;font:600 13pt Fraunces}
  h3{font:600 13pt/1.2 Fraunces;margin:0 0 1.5mm}li p{margin:0;text-align:justify;hyphens:auto}
  footer{padding:5mm 16mm 7mm;display:flex;justify-content:space-between;align-items:end;font-size:9.5pt;color:#4A5280}a{color:#C2185B;font-weight:700}footer i{font:italic 400 14pt Fraunces;color:#C2185B}</style>
  <header><svg viewBox="-105 -105 210 210">${flor}</svg><div><h1>Regrinhas <em>do clube</em></h1><p>Especiarias da Flor · clube de leitura, escrita e papelaria</p></div></header>
  <ol>${regras}</ol><footer><i>Com carinho, Flor Ribeiro</i><span>@clubeespeciariasdaflor · <a href="https://wa.me/5581998197366">Falar no WhatsApp</a></span></footer></html>`);
  await p.evaluate(() => document.fonts.ready);
  await p.pdf({path: path.join(raiz, 'regrinhas-do-clube.pdf'), preferCSSPageSize: true, printBackground: true, tagged: true});
  await b.close();
})();
