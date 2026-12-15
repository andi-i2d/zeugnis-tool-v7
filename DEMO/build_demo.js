// Baut die Vorführversion aus den V7-Quellen: node DEMO/build_demo.js (im Ordner V7 aufrufen)
const fs = require('fs');
const R = (f) => fs.readFileSync(f, 'utf8');
const js = (s) => s.replace(/<\/script/gi, '<\\/script');
const b64 = (f) => fs.readFileSync(f).toString('base64');
const M = require('./modus.js');
const must = (s, a, b) => { if (!s.includes(a)) throw new Error('nicht gefunden: ' + a.slice(0, 60)); return s.split(a).join(b); };

let ui = R('src2/ui.html');
let zeugnis = R('src2/zeugnis.js');
// 1) Erfundene Schule
// (weich: in der GitHub-Fassung steht dort schon die Demo-Schule)
zeugnis = zeugnis.replace(/schule: "[^"]*Realschule plus\\n[^"]*"/, 'schule: "Sonnenberg-Realschule plus\\nMusterstadt"').replace(/\bort: "[^"]*"/, 'ort: "Musterstadt"');
// 2) Browser-Speicher je Modus: Demo getrennt von der echten Version, Produktiv wie die normale Fassung
ui = must(ui, '"zv6:', 'ZV.g + "');
ui = must(ui, '"zv7:img:"', 'ZV.img');
ui = must(ui, '<meta charset="utf-8">', '<meta charset="utf-8">\n' + M.headScript('zv7g-modus', {
  demo: { g: 'zv7demo:', img: 'zv7demo:img:' }, prod: { g: 'zv6:', img: 'zv7:img:' } }));
// 3) Kennzeichnung und Demo-Knopf
ui = must(ui, '<title>Zeugnis-Generator V7 · Innovation2Didactics</title>', '<title>Zeugnis-Generator V7 · DEMO · Innovation2Didactics</title>');
ui = must(ui, 'Zeugnis-Generator V7<small>', 'Zeugnis-Generator V7 <span class="demobadge nurdemo">DEMO</span><small>');
ui = must(ui, '  .credit { text-align:center;',
  '  .demobadge { font-size:11px; font-weight:700; color:#fff; background:var(--teal); border-radius:4px; padding:1px 6px; vertical-align:2px; letter-spacing:.5px; }\n' +
  '  .demo { max-width:720px; flex-wrap:wrap; margin:16px auto 0; background:#fff; border:1px solid #b9d3d0; border-left:4px solid var(--teal); border-radius:10px; padding:12px 14px; display:flex; gap:12px; align-items:center; }\n' +
  '  .demo p { margin:0; font-size:13px; color:var(--muted); flex:1; }\n' +
  '  .hero + .demo + .drop { margin-top:16px; }\n' + M.css + '  .credit { text-align:center;');
ui = must(ui, '<div class="hero" role="img" aria-label="Innovation2Didactics"></div>',
  '<div class="hero" role="img" aria-label="Innovation2Didactics"></div>\n<div class="demo">' + M.schalter + '<p class="nurdemo"><b>Vorführversion:</b> Schule, Logo, Wappen, Namen und Bewertungen sind frei erfunden.</p><button class="btn primary nurdemo" id="btnDemo">Demo-Klasse 5d laden</button>' +
  '<p class="nurprod"><b>Produktiv-Modus:</b> eigene Lehrer-Excel laden. Schulname, Ort, Wappen und Logo rechts unter „Einstellungen“ und „Logo &amp; Wappen“ festlegen.</p></div>');
ui = must(ui, '  $("inExcel").addEventListener("change",',
  M.schalterJs.replace(/\n/g, ' ') + '\n  $("btnDemo").addEventListener("click", (e) => { e.stopPropagation(); const b = atob(window.ZEUGNIS_DEMO_XLSX); const u = new Uint8Array(b.length); for (let i = 0; i < b.length; i++) u[i] = b.charCodeAt(i); loadExcel(new File([u], "5d_JZ_Demo_26_27.xlsx")); });\n  $("inExcel").addEventListener("change",');
ui = must(ui, 'window.ZEUGNIS_VORLAGEN = /*__VORLAGEN__*/[];', 'window.ZEUGNIS_VORLAGEN = /*__VORLAGEN__*/[];\nwindow.ZEUGNIS_DEMO_XLSX = "__DEMOXLSX__";');

let h = ui;
const rep = { '/*__XLSX__*/': 'node_modules/xlsx/dist/xlsx.core.min.js', '/*__JSZIP__*/': 'node_modules/jszip/dist/jszip.min.js', '/*__CORE__*/': 'src/core.js', '/*__MASTER__*/': 'src2/master.js', '/*__PATCH__*/': 'eingabe/src/xlsxpatch.js', '/*__XML__*/': 'src2/xmlexport.js' };
for (const [k, f] of Object.entries(rep)) h = h.replace(k, () => js(R(f)));
h = h.replace('/*__V6__*/', () => js(zeugnis));
h = h.replace('__WAPPEN__', () => 'data:image/png;base64,' + b64('DEMO/assets/wappen_demo.png'));
h = h.replace('__LOGO__', () => 'data:image/jpeg;base64,' + b64('DEMO/assets/logo_demo.jpg'));
h = h.replace('__MUSTER__', () => 'data:application/octet-stream;base64,' + b64('DEMO/assets/muster_demo.docx'));
h = h.replace('/*__VORLAGEN__*/[]', () => R('src2/vorlagen.json').replace(/<\//g, '<\\/'));
h = h.replace('<!--__EXTRA_HTML__-->', '').replace('<script>/*__EXTRA_JS__*/</script>', '');
h = h.split('__I2DLOGO__').join('data:image/png;base64,' + b64('src2/i2d_logo.png'));
h = h.replace('__I2DBANNER__', () => 'data:image/jpeg;base64,' + b64('src2/i2d_banner.jpg'));
h = h.replace('__DEMOXLSX__', () => b64('DEMO/5d_JZ_Demo_26_27.xlsx'));
h = require('./zaehler.js').einbauen(h); // unsichtbarer Besucherzähler, nur auf GitHub Pages aktiv
fs.writeFileSync('DEMO/Zeugnis-Generator_V7_DEMO.html', h);
console.log('size', h.length);
