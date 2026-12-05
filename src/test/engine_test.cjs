// Engine test: splits each sample slide and converts every part to dark.
// Output: build/test/<sample>-<n>.pptx (open them, or render: soffice --headless --convert-to pdf)
// Run: node src/test/engine_test.cjs   (needs Playwright + Chrome; PW and CHROME env vars override the paths)
const path = require('path'), fs = require('fs');
const { chromium } = require(process.env.PW || '/opt/npm-tools/node_modules/playwright');
const SRC = path.resolve(__dirname, '..'), OUT = path.resolve(SRC, '..', 'build', 'test');
fs.mkdirSync(OUT, { recursive: true });
(async () => {
  const b = await chromium.launch({ executablePath: process.env.CHROME || '/usr/bin/google-chrome', args: ['--no-sandbox'] });
  const pg = await b.newPage(); await pg.setContent('<html></html>');
  pg.on('pageerror', e => console.log('ERR:', e.message));
  await pg.addScriptTag({ path: path.join(SRC, 'jszip.min.js') });
  await pg.addScriptTag({ path: path.join(SRC, 'engine.js') });
  for (const f of fs.readdirSync(__dirname).filter(n => n.endsWith('.pptx'))) {
    const res = await pg.evaluate(async b64 => {
      const pkg = await UD.openPackage(b64);
      const ctx0 = { scheme: UD.readTheme(pkg.files) };
      const items = UD.analyze(UD.parseXml(pkg.files.slide), pkg, ctx0);
      const sec = UD.sections(items);
      const parts = sec.count ? sec.parts.map(p => UD.sectionXml(pkg.files.slide, pkg, ctx0, p)) : [pkg.files.slide];
      const out = [];
      for (const x of parts) {
        const d = UD.darkXml(x, pkg, { bg: '101217', text: 'FFFFFF', accent: 'FFFF00', body: '3600', title: '4800', font: 'UULA Sans Medium', images: true });
        out.push({ b64: await UD.buildPackage(pkg, d.xml), report: d.report });
      }
      return { cuts: UD.suggestCuts(items.filter(t => t.kind !== 'sep'), pkg).map(c => Math.round(c.y / 12700)), out };
    }, fs.readFileSync(path.join(__dirname, f)).toString('base64'));
    res.out.forEach((o, k) => fs.writeFileSync(path.join(OUT, f.replace('.pptx', '') + '-' + (k + 1) + '.pptx'), Buffer.from(o.b64, 'base64')));
    console.log(f, '→', res.out.length, 'slide(s); suggested separators at (pt):', res.cuts.join(', ') || '—', JSON.stringify(res.out.map(o => o.report)));
  }
  await b.close();
})();
