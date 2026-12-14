# Klick-Tutorials zu den Demos (V7)

Zwei Schritt-für-Schritt-Anleitungen, je etwa 4–5 Minuten, offline nutzbar (eine HTML-Datei, Bilder eingebaut). Per Doppelklick in Edge oder Chrome öffnen.

| Datei | Zeigt | Schritte | Dauer (Abspielen) |
|---|---|---|---|
| `Tutorial_Zeugnis-Generator_V7.html` | Excel-Weg: Kompetenz-Excel anlegen → Fachlehrkräfte tragen ein → Kontrolle/Bemerkungen → Generator prüfen (Prüfliste mit Sprung zur Zeile) → Zeugnis-Layout → PDF/Word → Durchsicht | 19 | 4:44 |
| `Tutorial_Zeugnis-Tool_V7_Browser.html` | Browser-Weg: einrichten (Admin, Zeugnis-Layout) → Klasse anlegen → Datenbank-Datei teilen → Assistent/Tabelle/Notenbuch mit Notenprüfung → Bemerkungen/Prüfliste → PDF → Sichern | 19 | 4:38 |

**Rollen** (farbig, oben filterbar, z. B. nur „Fachlehrkräfte“):
- Generator: Klassenleitung, Fachlehrkräfte, Schulleitung / Admin
- Browser: Admin, Klassenleitung, Fachlehrkräfte, Schulleitung

**Bedienung:** auf die orange markierte Stelle klicken oder „Weiter“, Pfeiltasten ← →, P = automatisch abspielen/Pause. Links die Kapitel zum Springen.

Alle Bilder stammen aus den DEMO-Versionen (erfundene Sonnenberg-Realschule plus, Klassen 5d und 6c). Die Excel-Ansichten im Generator-Tutorial sind nachgestellte Bilder der Demo-Excel `5d_JZ_Demo_26_27.xlsx` (Werte aus der Datei, Excel-Rahmen nachgebaut).

## Neu bauen (Ordner `quelle/`)
- Texte und Reihenfolge: `steps_generator.js`, `steps_browser.js` (Felder: Phase, Rolle, Bild, Markierung `box`, Klick-Hinweis, Text, Dauer in s).
- Aussehen und Bedienung: `template.html`.
- Bauen: `node build_tutorial.js ..` (schreibt die beiden HTML-Dateien in den Ordner `tutorial`; braucht Python mit Pillow).
- Neue Bildschirmfotos (Playwright, Chrome): Demo-HTML, `5d_JZ_Demo_26_27.xlsx` und die Dateien aus `DEMO/browser` in den Arbeitsordner legen, dann `node capG.js` (Generator, 1920×1080), `node capB.js` (Browser, 1440×900), `python3 xl.py && node capX.js` (Excel-Ansichten). Die Skripte schreiben PNG + `meta.json` (Position des markierten Knopfs) nach `g/`, `b/`, `x/`; `build_tutorial.js` wandelt sie in WebP.
