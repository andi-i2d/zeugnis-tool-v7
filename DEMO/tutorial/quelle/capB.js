const { chromium } = require('/opt/node-tools/node_modules/playwright');
const fs = require('fs');
const OUT = process.cwd() + '/b/'; const meta = {};
(async () => {
  const b = await chromium.launch();
  const ctx = await b.newContext({ viewport: { width: 1440, height: 900 } });
  const p = await ctx.newPage();
  p.on('dialog', d => { console.log('DIALOG', d.message().slice(0, 120)); d.accept(); }); p.on('pageerror', e => console.log('ERR', e.message));
  const W = ms => p.waitForTimeout(ms);
  async function box(t) { if (!t) return null; const l = typeof t === 'string' ? p.locator(t).first() : t; const r = await l.boundingBox(); return r && { x: Math.round(r.x), y: Math.round(r.y), w: Math.round(r.width), h: Math.round(r.height) }; }
  async function shot(name, target, extra) { await W(300); const bb = await box(target); await p.screenshot({ path: OUT + name + '.png' }); meta[name] = { box: bb, ...(extra || {}) }; console.log(name, JSON.stringify(bb)); }
  const setOpen = async (t, o) => { await p.evaluate(([t, o]) => { const s = [...document.querySelectorAll('summary')].find(x => x.innerText.includes(t)); s.parentElement.open = o; }, [t, o]); await W(400); };
  const tab = async t => { await p.click(`[data-tab="${t}"]`); await W(900); };
  await p.goto('file://' + process.cwd() + '/Zeugnis-Tool_V7_Browser_DEMO.html'); await W(1200);

  await shot('01_start', '#demo5d');
  await setOpen('Neue Klasse anlegen', true);
  await p.fill('#nKlasse', '5d'); await p.selectOption('#nArt', { index: 1 });
  await shot('04_neu', '#nLos');
  await setOpen('Neue Klasse anlegen', false);
  await p.click('#demo5d'); await W(2500);
  await tab('einst'); await shot('02_einst', '#eOut');
  await p.click('#adLock'); await W(500);
  await p.evaluate(() => window.scrollTo(0, document.querySelector('#adCard').getBoundingClientRect().top + scrollY - 115));
  await shot('03_admin', '#adLock');
  await p.click('#adLock').catch(()=>{});
  // Layout-Editor
  await p.evaluate(() => window.scrollTo(0, 0)); await p.click('#eLayout'); await W(700);
  await p.click('#layCanvas .logo'); await W(300);
  await shot('03b_layout', '#layCanvas .logo');
  await p.click('#layZu'); await W(300);
  await tab('schueler'); await shot('05_schueler', '#sCsvIn >> xpath=..');
  await tab('start'); await p.evaluate(() => window.scrollTo(0, 0));
  await setOpen('Neue Klasse anlegen', false); await setOpen('Gemeinsam arbeiten', true);
  await p.locator('summary', { hasText: 'Gemeinsam arbeiten' }).scrollIntoViewIfNeeded();
  await shot('06_db', '#dbNeu');
  await shot('07_dbverk', '#dbVerk');
  await setOpen('Gemeinsam arbeiten', false);
  await tab('assist');
  await p.locator('#aList').getByText('Becker, Lena').click(); await W(500);
  await p.locator('#bTabs, #aMain, #app').getByText('Deutsch', { exact: true }).first().click(); await W(700);
  await shot('08_assist', p.locator('#aMain button:text-is("6")').nth(1));
  await p.locator('#aList').getByText('Haddad, Rania').click(); await W(600);
  await p.locator('#bTabs, #aMain, #app, button, span').getByText('Deutsch', { exact: true }).first().click(); await W(700);
  await p.evaluate(() => window.scrollTo(0, 99999)); await W(400);
  await shot('09_nf', '#aMain textarea, #aMain input[type=text]');
  await p.evaluate(() => window.scrollTo(0, 0));
  await p.locator('#bTabs, #aMain, #app, button, span').getByText('Englisch', { exact: true }).first().click(); await W(700);
  await p.evaluate(() => window.scrollTo(0, 99999)); await W(400);
  await shot('10_gesperrt', p.getByText('Zu Deutsch wechseln').first());
  await p.evaluate(() => window.scrollTo(0, 0));
  await tab('tabelle'); await p.selectOption('#gFach', { label: 'Mathematik' }).catch(e=>console.log('gFach', e.message));
  await W(700); await shot('11_tabelle', '#gFach', { box2: { x: 768, y: 688, w: 40, h: 152 } });
  await tab('bem'); await shot('12_bem', '#bAlle');
  await tab('zeug'); await p.locator('#slist').getByText('Osei, Ama').click(); await W(1000);
  await p.locator('summary', { hasText: 'Prüfliste' }).click(); await W(500);
  await shot('13_pruef', p.locator('summary', { hasText: 'Prüfliste' }));
  await p.locator('summary', { hasText: 'Prüfliste' }).click(); await W(300);
  await p.locator('#slist').getByText('Kovač, Luka').click(); await W(1000);
  await shot('14_zeug', '#btnPrintSel');
  await shot('15_excel', '#bSaveX');
  // Notenklasse
  await tab('start'); await p.click('#demo6c'); await W(3000);
  await tab('noten').catch(e => console.log('noten tab', e.message));
  await p.selectOption('#nbFach', { label: 'Mathematik' }).catch(e=>console.log('nbFach', e.message)); await W(700);
  console.log(await p.evaluate(()=>[...document.querySelectorAll('#nbFach option')].map(o=>o.text).join('|')));
  await shot('16_noten', '#nbFach');
  // Plausibilitätsprüfung: unmögliche Note eintragen, Bild machen, wieder zurücksetzen
  { const inp = p.locator('#nbTab input[data-n]').first(); const alt = await inp.inputValue(); await inp.click(); await inp.fill(''); await inp.type('7'); await W(400);
    await shot('16b_notenwarn', inp); await inp.fill(alt); await inp.dispatchEvent('input'); await p.locator('#nbFach').focus(); await W(300); }
  await tab('assist'); await p.locator('#bTabs, #aMain, #app, button, span').getByText('Noten', { exact: true }).first().click().catch(e=>console.log('assist noten', e.message)); await W(700);
  await shot('17_assist_noten', '#aMain');
  await tab('zeug'); await W(1000); await shot('18_notenzeugnis', '#preview');
  fs.writeFileSync(OUT + 'meta.json', JSON.stringify(meta, null, 1));
  await b.close();
})();
