# zeugnis-tool-v7
Zeugnisse mit Kompetenzbewertung für deutsche Schulen. Micro-Tool für den Offline-Einsatz.

## Zeugnis-Tool V7 · Innovation2Didactics

Werkzeuge für **kompetenzorientierte Zeugnisse und Notenzeugnisse**, die komplett offline im Browser laufen (eine HTML-Datei, keine Installation, keine Plattform, keine Daten im Netz).

> **Nur Demo-Daten:** Dieses Repository enthält ausschließlich erfundene Daten. Schule (Sonnenberg-Realschule plus, Musterstadt), Wappen, Logo, Word-Mustervorlage, alle Namen, Bewertungen und Noten sind frei erfunden. Echte Klassendaten, echte Schulvorlagen und Testdateien mit echten Namen gehören **nicht** in dieses Repository (siehe `.gitignore`).

## Gleich ausprobieren
| Datei | Was es ist |
|---|---|
| [`DEMO/Zeugnis-Generator_V7_DEMO.html`](DEMO/Zeugnis-Generator_V7_DEMO.html) | **Zeugnis-Generator V7** (die ursprüngliche V7): Lehrer-Excel einlesen → Zeugnisse als Vorschau, PDF und Word. Knopf „Demo-Klasse 5d laden“. |
| [`DEMO/Zeugnis-Tool_V7_Browser_DEMO.html`](DEMO/Zeugnis-Tool_V7_Browser_DEMO.html) | **Zeugnis-Tool V7 (Browser)**: Eingabe im Browser mit Assistent, Notenbuch, Admin-Bereich, gemeinsamer Datenbank-Datei und eingebautem Generator. Knöpfe „Demo-Klasse 5d (Kompetenzen)“ und „Demo-Klasse 6c (Noten)“. |

Herunterladen und per Doppelklick in Edge oder Chrome öffnen.

## Aufbau
- `src/`, `src2/`, `build.js` – Zeugnis-Generator V7 (Excel → Zeugnis). `src2/wappen.png`, `lina.jpg` und `muster.docx` sind hier die **Demo**-Fassungen; für die eigene Schule lokal durch die eigenen Dateien ersetzen.
- `browser/` – Browser-Version (Eingabe + Zeugnisse), Anleitung in [`browser/LIESMICH.md`](browser/LIESMICH.md).
- `DEMO/` – Vorführversionen, Demo-Daten (Klasse 5d mit Kompetenzen, Klasse 6c mit Noten), Demo-Schule; Anleitung in [`DEMO/LIESMICH.md`](DEMO/LIESMICH.md).
- `werkzeug/` – Beschreibung der Excel-Struktur und Hilfsskripte für nf-Begründungen.
- `Kompetenzen_Vorlage_Klasse5/6.xlsx` – leere Kompetenz-Excel-Vorlagen.
- Anleitung zum Generator: [`LIESMICH.md`](LIESMICH.md).

## Selbst bauen
```bash
npm install
npm run build:demo   # DEMO/Zeugnis-Generator_V7_DEMO.html und DEMO/Zeugnis-Tool_V7_Browser_DEMO.html
npm run build        # Zeugnis-Generator_V7.html und browser/Zeugnis-Tool_V7_Browser.html (mit den Dateien in src2/)
```
Die selbst gebauten Fassungen ohne „DEMO“ enthalten Schule, Wappen und Vorlage aus `src2/` und sind deshalb in `.gitignore` ausgeschlossen.

## Branches
`main` enthält beide Werkzeuge, denn die Browser-Version baut auf dem Code des Generators auf (gemeinsame Dateien in `src/` und `src2/`). Weiterentwicklungen kommen in eigene Branches und werden nach `main` zusammengeführt.

## Lizenz
Copyright (C) 2026 Innovation2Didactics. Freie Software unter der **GNU Affero General Public License v3.0 oder später** (`AGPL-3.0-or-later`), siehe [`LICENSE`](LICENSE), mit **zusätzlicher Bedingung zur Namensnennung** nach §7(b), siehe [`NOTICE.md`](NOTICE.md):
- Wer das Tool weitergibt, verändert oder online anbietet, muss den Quellcode unter derselben Lizenz offenlegen.
- Der Hinweis „Ein Werkzeug von Innovation2Didactics · www.i2d.info“ muss in der Oberfläche sichtbar bleiben, veränderte Fassungen werden als verändert gekennzeichnet.
- Name, Logo und Banner von Innovation2Didactics sind keine freigegebenen Marken (§7(e)).

---
Ein Werkzeug von [Innovation2Didactics](https://www.i2d.info).
