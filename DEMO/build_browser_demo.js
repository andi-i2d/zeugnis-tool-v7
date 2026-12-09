// Baut die Vorführversion der Browser-Version: im Ordner V7 `node DEMO/build_browser_demo.js`
// Erfundene Schule (Sonnenberg-Realschule plus, Musterstadt), Demo-Wappen/-Logo/-Mustervorlage,
// eigener Browser-Speicher und zwei Knöpfe zum Laden der Demo-Klassen 5d (Kompetenzen) und 6c (Noten).
const fs = require('fs');
const R = (f) => fs.readFileSync(f, 'utf8');
const js = (s) => s.replace(/<\/script/gi, '<\\/script');
const b64 = (f) => fs.readFileSync(f).toString('base64');
const must = (s, a, b) => { if (!s.includes(a)) throw new Error('nicht gefunden: ' + a.slice(0, 70)); return s.split(a).join(b); };

let ui = R('src2/ui.html');
let zeugnis = R('src2/zeugnis.js');
let appHtml = R('browser/src/app.html');
let appJs = R('browser/src/app.js');

// 1) Erfundene Schule
zeugnis = zeugnis.replace(/schule: "[^"]*Realschule plus\\n[^"]*"/, 'schule: "Sonnenberg-Realschule plus\\nMusterstadt"').replace(/\bort: "[^"]*"/, 'ort: "Musterstadt"');
// 2) Eigener Browser-Speicher (nichts mit der echten Version teilen)
ui = must(ui, '"zv6:', '"zv7bdemo-g:');
ui = must(ui, '"zv7:img:"', '"zv7bdemo:img:"');
appJs = must(appJs, '"zv7b:', '"zv7bdemo:');
appJs = must(appJs, 'indexedDB.open("zv7b"', 'indexedDB.open("zv7bdemo"');
// 3) Kennzeichnung
ui = must(ui, '<title>Zeugnis-Generator V7 · Innovation2Didactics</title>', '<title>Zeugnis-Tool V7 (Browser) · DEMO · Innovation2Didactics</title>');
ui = must(ui, 'Zeugnis-Generator V7<small>', 'Zeugnis-Tool V7 <span style="font-weight:400;color:var(--teal)">Browser</span> <span class="demobadge">DEMO</span><small>');
ui = must(ui, '  .credit { text-align:center;',
  '  .demobadge { font-size:11px; font-weight:700; color:#fff; background:var(--teal); border-radius:4px; padding:1px 6px; vertical-align:2px; letter-spacing:.5px; }\n' +
  '  .demokarte { max-width:920px; margin:16px auto 0; background:#fff; border:1px solid #b9d3d0; border-left:4px solid var(--teal); border-radius:10px; padding:12px 16px; display:flex; gap:10px; align-items:center; flex-wrap:wrap; }\n' +
  '  .demokarte p { margin:0; font-size:13px; color:var(--muted); flex:1 1 300px; }\n  .credit { text-align:center;');
// 4) Demo-Karte auf der Startseite mit eingebauten Demo-Klassen
appHtml = must(appHtml, '  <div class="sacc">',
  '  <div class="demokarte"><p><b>Vorführversion:</b> Schule, Logo, Wappen, Namen, Bewertungen und Noten sind frei erfunden. Die Daten bleiben in diesem Browser, getrennt von der echten Version.</p>' +
  '<button class="btn primary" id="demo5d">Demo-Klasse 5d laden (Kompetenzen)</button><button class="btn primary" id="demo6c">Demo-Klasse 6c laden (Noten)</button></div>\n  <div class="sacc">');
const demoJs = `
;(function () {
  const lade = (inputId, text, name) => {
    const inp = document.getElementById(inputId), dt = new DataTransfer();
    dt.items.add(new File([text], name, { type: name.endsWith(".json") ? "application/json" : "text/csv" }));
    inp.files = dt.files; inp.dispatchEvent(new Event("change", { bubbles: true }));
  };
  const txt = (b) => new TextDecoder().decode(Uint8Array.from(atob(b), (c) => c.charCodeAt(0)));
  document.getElementById("demo5d").addEventListener("click", () => lade("oCsv", txt(window.DEMO_5D_CSV), "Demo_Klassendaten_5d.csv"));
  document.getElementById("demo6c").addEventListener("click", () => lade("dbIn", txt(window.DEMO_6C_JSON), "Demo_Klasse_6c_Noten.json"));
})();
window.DEMO_5D_CSV = "${b64('DEMO/browser/Demo_Klassendaten_5d.csv')}";
window.DEMO_6C_JSON = "${b64('DEMO/browser/Demo_Klasse_6c_Noten.json')}";
`;

let h = ui;
h = must(h, '<!--__EXTRA_HTML__-->', appHtml);
h = must(h, '<script>/*__EXTRA_JS__*/</script>', '<script>' + js(appJs) + '</script><script>' + js(demoJs) + '</script>');
const rep = { '/*__XLSX__*/': 'node_modules/xlsx/dist/xlsx.core.min.js', '/*__JSZIP__*/': 'node_modules/jszip/dist/jszip.min.js', '/*__CORE__*/': 'src/core.js', '/*__MASTER__*/': 'src2/master.js', '/*__PATCH__*/': 'eingabe/src/xlsxpatch.js' };
for (const [k, f] of Object.entries(rep)) h = h.replace(k, () => js(R(f)));
h = h.replace('/*__V6__*/', () => js(zeugnis));
h = h.replace('__WAPPEN__', () => 'data:image/png;base64,' + b64('DEMO/assets/wappen_demo.png'));
h = h.replace('__LINA__', () => 'data:image/jpeg;base64,' + b64('DEMO/assets/logo_demo.jpg'));
h = h.replace('__MUSTER__', () => 'data:application/octet-stream;base64,' + b64('DEMO/assets/muster_demo.docx'));
h = h.replace('/*__VORLAGEN__*/[]', () => R('src2/vorlagen.json').replace(/<\//g, '<\\/'));
h = h.split('__I2DLOGO__').join('data:image/png;base64,' + b64('src2/i2d_logo.png'));
h = h.split('__I2DBANNER__').join('data:image/jpeg;base64,' + b64('src2/i2d_banner.jpg'));
fs.writeFileSync('DEMO/Zeugnis-Tool_V7_Browser_DEMO.html', h);
console.log('size', h.length);
