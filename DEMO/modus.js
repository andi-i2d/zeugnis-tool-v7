// Umschalter Demo / Produktiv für die DEMO-Fassungen (von build_demo.js und build_browser_demo.js benutzt).
// Der Modus steht im Browser-Speicher (je Werkzeug ein eigener Schlüssel). Demo und Produktiv haben getrennte
// Speicherbereiche; der Produktiv-Modus nutzt dieselben wie die normale (nicht-Demo-)Fassung.
//   pfx: { demo: {...}, prod: {...} } – Präfixe je Modus, z. B. { g: "zv7demo:", img: "zv7demo:img:" }
exports.headScript = (key, pfx) => `<script>
window.ZV = (function () {
  let m = "demo"; try { m = localStorage.getItem(${JSON.stringify(key)}) || "demo"; } catch (e) {}
  const demo = m !== "produktiv";
  if (!demo) document.documentElement.classList.add("zv-prod");
  return Object.assign({ demo: demo, setze: function (neu) { try { localStorage.setItem(${JSON.stringify(key)}, neu); } catch (e) {} location.reload(); } },
    demo ? ${JSON.stringify(pfx.demo)} : ${JSON.stringify(pfx.prod)});
})();
if (!ZV.demo) document.addEventListener("DOMContentLoaded", function () { document.title = document.title.replace(" · DEMO", ""); });
</script>`;

exports.css =
  '  .zv-prod .nurdemo, html:not(.zv-prod) .nurprod { display:none !important; }\n' +
  '  .zvmodus { display:inline-flex; align-items:center; gap:0; border:1px solid #b9d3d0; border-radius:8px; overflow:hidden; font-size:13px; flex:0 0 auto; }\n' +
  '  .zvmodus span { padding:5px 9px; color:var(--muted); background:#f3f8f7; border-right:1px solid #b9d3d0; }\n' +
  '  .zvmodus button { border:0; background:#fff; padding:5px 12px; font:inherit; cursor:pointer; color:var(--ink, #1f2937); }\n' +
  '  .zvmodus button + button { border-left:1px solid #b9d3d0; }\n' +
  '  html:not(.zv-prod) .zvmodus button[data-modus=demo], .zv-prod .zvmodus button[data-modus=produktiv] { background:var(--teal); color:#fff; font-weight:600; cursor:default; }\n';

exports.schalter = '<div class="zvmodus" title="Demo: erfundene Schule und Demo-Klassen. Produktiv: eigene Klassen, getrennt von den Demo-Daten."><span>Modus</span>' +
  '<button type="button" data-modus="demo">Demo</button><button type="button" data-modus="produktiv">Produktiv</button></div>';

exports.schalterJs = `
;(function () {
  document.querySelectorAll(".zvmodus button").forEach((b) => b.addEventListener("click", (e) => {
    e.stopPropagation(); const m = b.dataset.modus;
    if ((m === "demo") === window.ZV.demo) return;
    window.ZV.setze(m);
  }));
})();
`;
