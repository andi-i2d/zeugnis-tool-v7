const { chromium } = require('/opt/node-tools/node_modules/playwright');
(async () => {
  const b = await chromium.launch();
  const p = await (await b.newContext({ viewport: { width: 1440, height: 900 } })).newPage();
  const out = {};
  for (const n of ['e1','e2','e3','e4','e5','e6']) {
    await p.goto('file://' + process.cwd() + '/x/' + n + '.html'); await p.waitForTimeout(300);
    const r = await p.evaluate(() => { const e = document.querySelector('td.sel'); const b = e.getBoundingClientRect(); return { x: Math.round(b.x), y: Math.round(b.y), w: Math.round(b.width), h: Math.round(b.height) }; });
    out[n] = r; await p.screenshot({ path: 'x/' + n + '.png' });
  }
  console.log(JSON.stringify(out)); require('fs').writeFileSync('x/meta.json', JSON.stringify(out));
  await b.close();
})();
