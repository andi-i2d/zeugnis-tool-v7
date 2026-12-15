// Unsichtbarer Besucherzähler (GoatCounter, ohne Cookies) für die Seiten auf GitHub Pages.
// Wird von build_demo.js, build_browser_demo.js und tutorial/quelle/build_tutorial.js in die DEMO- und
// Tutorial-Dateien eingebaut, nie in die normalen Fassungen für Schulen.
// - Gezählt werden nur Seitenaufrufe (Adresse der Seite, Herkunftsseite, Browser, Bildschirmgröße, Land).
//   Eingaben, geladene Dateien und Zeugnisse verlassen den Browser nie.
// - Das Skript lädt nur, wenn die Seite unter andi-i2d.github.io läuft. Heruntergeladene, lokal geöffnete
//   Dateien und Kopien auf anderen Servern zählen nicht und schicken nichts weg.
// - Eigene Fassung: GOATCOUNTER_CODE und HOST ändern (oder SITE leer lassen, dann wird nichts eingebaut).
const SITE = 'https://zeugnis-tool.goatcounter.com/count';
const HOST = 'andi-i2d.github.io';
exports.snippet = !SITE ? '' : `<script>/* Besucherzähler (GoatCounter, ohne Cookies), nur auf ${HOST} */
(function () { if (location.hostname !== ${JSON.stringify(HOST)}) return;
  var s = document.createElement("script"); s.async = true; s.src = "https://gc.zgo.at/count.js";
  s.setAttribute("data-goatcounter", ${JSON.stringify(SITE)}); document.head.appendChild(s); })();
</script>`;
// Fügt den Zähler direkt nach dem ersten <meta charset="utf-8"> ein
exports.einbauen = (html) => {
  if (!exports.snippet) return html;
  const a = '<meta charset="utf-8">', i = html.indexOf(a);
  if (i < 0) throw new Error('Zähler: <meta charset="utf-8"> nicht gefunden');
  return html.slice(0, i + a.length) + '\n' + exports.snippet + html.slice(i + a.length);
};
