# Weiterentwickeln

Diese Anleitung ist für alle, die den Code ändern oder eine eigene Fassung bauen wollen. Zum reinen **Benutzen** reicht die [README](README.md).

## Grundidee
Beide Werkzeuge sind **eine einzige HTML-Datei**, in die alles eingebaut ist: Programmcode, Bibliotheken, Wappen, Logo und Word-Mustervorlage. Diese Datei wird aus den Quellen in den Unterordnern „zusammengebaut“. Wer nur den Code ändert, muss danach neu bauen.

## Was ist npm (und Node.js)?
- **Node.js** ist ein Programm, mit dem man JavaScript auf dem eigenen Rechner ausführen kann, außerhalb des Browsers. Unsere Bau-Skripte (`build.js` usw.) sind solche JavaScript-Programme.
- **npm** gehört zu Node.js und lädt fremde Bausteine („Pakete“) herunter. Wir brauchen zwei: **SheetJS** (liest und schreibt Excel) und **JSZip** (packt Word- und Excel-Dateien). Welche, steht in `package.json`.
- Installieren: Node.js von https://nodejs.org (LTS-Version) herunterladen und installieren, npm ist dann dabei.

## Bauen
Im Hauptordner des Repositorys (Eingabeaufforderung oder Terminal):
```bash
npm install          # einmalig: lädt SheetJS und JSZip in den Ordner node_modules
npm run build:demo   # baut DEMO/Zeugnis-Generator_V7_DEMO.html und DEMO/Zeugnis-Tool_V7_Browser_DEMO.html
npm run build        # baut Zeugnis-Generator_V7.html und browser/Zeugnis-Tool_V7_Browser.html
```
Die DEMO-Fassungen nutzen die erfundene Schule aus `DEMO/assets/`. Die Fassungen ohne „DEMO“ nutzen Wappen, Logo und Mustervorlage aus `src2/` (im Repository ebenfalls die Demo-Dateien).

## Aufbau
| Ordner / Datei | Inhalt |
|---|---|
| `src/core.js` | Excel einlesen (Schülerliste, Fachblätter, Bewertungen, nf-Begründungen, Noten) |
| `src2/zeugnis.js` | Zeugnis-Modell, Vorschau, Excel-Vorlage erzeugen |
| `src2/master.js` | Word-Export (baut die .docx aus der Mustervorlage) |
| `src2/xmlexport.js` | XML-Export (XSchule 1.2 und Zeugnis-Tool-XML, siehe [docs/xml](docs/xml/LIESMICH.md)) |
| `src2/ui.html` | Oberfläche des Generators (Grundgerüst, auch für die Browser-Version) |
| `src2/vorlagen.json` | Fächer, Bereiche und Kompetenztexte für Klasse 5 und 6 |
| `src2/wappen.png`, `logo.jpg`, `muster.docx` | Wappen, Logo, Word-Mustervorlage (hier: Demo-Schule) |
| `browser/src/app.html`, `app.js` | Zusatz der Browser-Version: Eingabe, Assistent, Notenbuch, Admin-Bereich, Datenbank-Datei |
| `eingabe/src/xlsxpatch.js` | Änderungen in eine vorhandene Excel schreiben, ohne Formate zu verlieren |
| `build.js`, `browser/build_browser.js` | bauen die normalen Fassungen |
| `DEMO/build_demo.js`, `DEMO/build_browser_demo.js` | bauen die Vorführversionen (Demo-Schule, eingebaute Demo-Klassen, eigener Browser-Speicher) |
| `DEMO/browser/` | Demo-Daten als Dateien (CSV, JSON, Excel) |
| `werkzeug/` | Beschreibung der Excel-Struktur, Hilfsskripte für nf-Begründungen |

## Eigene Schule einsetzen
In einer **eigenen, lokalen** Kopie `src2/wappen.png`, `src2/logo.jpg` (Logo) und `src2/muster.docx` (Word-Vorlage mit Schulname) ersetzen, in `src2/zeugnis.js` Schulname und Ort bei den Standardeinstellungen anpassen und `npm run build` ausführen. Diese Änderungen **nicht** zurück ins öffentliche Repository hochladen.

## Besucherzähler (nur Online-Seiten)
Startseite, DEMO-Dateien und Klick-Tutorials enthalten einen unsichtbaren Zähler (GoatCounter, ohne Cookies), eingestellt in `DEMO/zaehler.js` und beim Bauen eingefügt. Er lädt nur, wenn die Seite unter `andi-i2d.github.io` läuft; heruntergeladene Dateien zählen nicht und senden nichts. Die normalen Fassungen für Schulen enthalten ihn nie. Eigene Fassung: in `DEMO/zaehler.js` Adresse und Host anpassen oder `SITE` leer lassen. Hinweise für Besucher: [`DATENSCHUTZ.md`](DATENSCHUTZ.md).

## Wichtig: keine echten Daten
- Ins Repository kommen nur erfundene Demo-Daten. Keine echten Klassenlisten, Bewertungen, Excel-Dateien von Klassen, Bildschirmfotos mit echten Namen oder Vorlagen einer echten Schule.
- `.gitignore` sperrt vorsorglich Excel-, CSV- und JSON-Dateien außerhalb von `DEMO/` sowie die selbst gebauten Fassungen ohne „DEMO“.
- Vor jedem Hochladen kurz prüfen, ob Namen echter Personen in Code, Kommentaren, Anleitungen oder Datei-Eigenschaften (Autor in Word/Excel) stehen.

## Arbeiten mit Branches
`main` enthält immer eine funktionierende Fassung beider Werkzeuge. Neue Funktionen in einem eigenen Branch entwickeln (z. B. `feature/notenbuch-export`), testen, dann per Pull Request nach `main` zusammenführen und die DEMO-Dateien neu bauen.

## Lizenz
AGPL-3.0-or-later mit Pflicht zur Namensnennung, siehe [`NOTICE.md`](NOTICE.md). Weiterentwicklungen bleiben freie Software und zeigen sichtbar „Ein Werkzeug von Innovation2Didactics · www.i2d.info“.
