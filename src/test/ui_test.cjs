// Interface test with a fake PowerPoint (mock.js): steps lock, dark conversion, title slide insert.
// Run after building: python3 src/build.py && node src/test/ui_test.cjs   → screenshots in build/test/
const path = require('path'), fs = require('fs');
const { chromium } = require(process.env.PW || '/opt/npm-tools/node_modules/playwright');
const ROOT = path.resolve(__dirname, '..', '..'), OUT = path.join(ROOT, 'build', 'test');
fs.mkdirSync(OUT, { recursive: true });
(async () => {
  const b = await chromium.launch({ executablePath: process.env.CHROME || '/usr/bin/google-chrome', args: ['--no-sandbox'] });
  const pg = await b.newPage({ viewport: { width: 340, height: 900 } });
  pg.on('pageerror', e => console.log('ERR:', e.message));
  const html = fs.readFileSync(path.join(ROOT, 'build', 'app.html'), 'utf8')
    .replace('<script src="https://appsforoffice.microsoft.com/lib/1/hosted/office.js"></script>', '<script>' + fs.readFileSync(path.join(__dirname, 'mock.js'), 'utf8') + '</script>');
  await pg.route('http://t.test/app.html*', r => r.fulfill({ body: html, contentType: 'text/html', headers: { etag: 'x1' } }));
  await pg.route('http://t.test/templates/**', r => r.fulfill({ body: fs.readFileSync(path.join(ROOT, 'templates', r.request().url().split('/templates/')[1].split('?')[0])) }));
  await pg.goto('http://t.test/app.html');
  await pg.evaluate(b64 => __init(b64), fs.readFileSync(path.join(__dirname, 'sample.pptx')).toString('base64'));
  console.log('convert locked before steps:', await pg.evaluate(() => document.getElementById('darkBtn').disabled));
  await pg.click('#s1Done'); await pg.click('#s2Done');
  console.log('convert locked after steps:', await pg.evaluate(() => document.getElementById('darkBtn').disabled));
  await pg.click('#darkBtn'); await pg.waitForFunction(() => !document.getElementById('darkBtn').disabled, null, { timeout: 60000 });
  console.log('dark:', await pg.textContent('#res'));
  await pg.screenshot({ path: path.join(OUT, 'ui-dark.png') });
  await pg.click('#tabs button[data-t=title]'); await pg.click('#tType button[data-v=explain]');
  await pg.fill('#tTitle', 'التكامل'); await pg.fill('#tSub', 'التكامل بالتعويض');
  await pg.click('#tPos button[data-v=start]');
  await pg.waitForFunction(() => /✓|تعذّر|Could/.test(document.getElementById('tStatus').textContent), null, { timeout: 30000 });
  console.log('title:', await pg.textContent('#tStatus'), '| tags:', await pg.evaluate(() => __slides.map(s => Object.keys(s.tags).join('+')).join(' | ')));
  await pg.screenshot({ path: path.join(OUT, 'ui-title.png') });
  await pg.click('#langBtn'); await pg.screenshot({ path: path.join(OUT, 'ui-title-en.png') });
  await b.close();
})();
