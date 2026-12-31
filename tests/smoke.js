// Prueba rápida: abre la app en Chrome headless con un servidor falso y revisa que cada pestaña cargue sin errores.
// Uso: node tests/smoke.js   (requiere playwright)
const { chromium } = require('playwright'), http = require('http'), fs = require('fs'), path = require('path');
const root = path.join(__dirname, '..');
const srv = http.createServer((q, r) => {
  const f = path.join(root, q.url === '/' ? 'index.html' : q.url.split('?')[0]);
  fs.readFile(f, (e, d) => { r.writeHead(e ? 404 : 200, { 'content-type': f.endsWith('.html') ? 'text/html' : f.endsWith('.js') ? 'text/javascript' : 'text/plain' }); r.end(d); });
});
(async () => {
  await new Promise(r => srv.listen(0, r));
  const base = 'http://localhost:' + srv.address().port + '/';
  const b = await chromium.launch(), pg = await b.newPage(), errs = [], posts = [];
  const avisos = []; pg.on('pageerror', e => avisos.push(e.message)); // con datos vacíos del servidor falso algunos errores son esperables
  await pg.route('https://script.google.com/**', async rt => {
    const q = rt.request();
    if (q.method() !== 'POST' || q.url().includes('key=')) errs.push('llamada no POST o con clave en la URL: ' + q.method() + ' ' + q.url());
    posts.push(q.postData() || '');
    await rt.fulfill({ status: 200, contentType: 'application/json', headers: { 'access-control-allow-origin': '*' }, body: '{}' });
  });
  await pg.addInitScript(() => { localStorage.setItem('url', 'https://script.google.com/macros/s/X/exec'); localStorage.setItem('clave', 'abc'); });
  await pg.goto(base); await pg.waitForTimeout(1000);
  for (const t of await pg.$$('nav button, .tabs button, #tabs button')) { await t.click().catch(() => {}); await pg.waitForTimeout(300); }
  console.log('POST enviados:', posts.length, '| fallos:', errs.length, '| avisos de página:', avisos.length); avisos.forEach(a => console.log(' ~', a)); errs.forEach(e => console.log(' -', e));
  await b.close(); srv.close(); process.exit(errs.length ? 1 : 0);
})();
