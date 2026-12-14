# Zeugnis-Generator V7 – Vorführversion (DEMO)

**Starten:** `Zeugnis-Generator_V7_DEMO.html` per Doppelklick öffnen (Edge oder Chrome) und auf **„Demo-Klasse 5d laden“** klicken. Die Demo-Excel ist eingebaut. Man kann sie aber auch ganz normal über „Lehrer-Excel wählen“ laden: `5d_JZ_Demo_26_27.xlsx`.

Alles ist frei erfunden: die Sonnenberg-Realschule plus in Musterstadt mit eigenem Wappen und Logo, 16 Schüler:innen der Klasse 5d, alle Bewertungen und Bemerkungen. Auch der Word-Export nutzt eine Demo-Mustervorlage mit Wappen, Logo, Schulnamen und Ort der erfundenen Schule. Die Demo speichert ihre Einstellungen und Bilder im Browser getrennt von der echten Version.

## Fälle in der Demo-Klasse
| Person | Was sie zeigt |
|---|---|
| Lena Becker | starke Leistungen (7–8), Bemerkung Klassensprecherin, ng im Sozialverhalten |
| Emre Yılmaz | mittleres Niveau, ev. Religion, Ganztagsschule, Verspätungen |
| Zofia Nowak | schwache Leistungen (1–4), unentschuldigte Fehltage, „-keine-“ |
| Maximilian Alexander Schmidt-Hohenberg | langer Doppelname, stark in Mathe/NaWi/Sport, schwächer sonst |
| Rania Haddad | DaZ: nf mit Begründung 1 in Deutsch, Englisch, Gesellschaftslehre, Ethik |
| Luka Kovač | zwei Begründungen: nf (Fehlzeiten) in Mathe/Englisch, nf 2 (Sportbefreiung) |
| Jonas Müller | durchgehend 8 |
| Anastasia Petrova | sehr schwach, mehrere Werte 0, viele Fehltage |
| Finn Weber | **unvollständig:** in Mathe und Musik fehlen Bewertungen (Prüfliste, rote Markierung) |
| Ama Osei | **Fehlerfall:** nf in Naturwissenschaften ohne Begründung (Prüfliste) |
| Mia Fischer | alle Werte 0–8 kommen der Reihe nach vor (Balken-Spektrum) |
| Giulia Rossi | viele „ng“ (nicht gefordert), kath. Religion |
| Paul Hoffmann | viele Fehltage, unentschuldigt und verspätet |
| Omar Al-Sayed | drei Begründungen: nf (Eintritt im Schuljahr), nf 2 (LRS, Rechtschreibung), nf 3 (Sport) |
| Sophie Wagner | LRS: nf in den Rechtschreib-Zeilen + weitere Bemerkung |
| Elin Lindqvist | gute Leistungen, unauffällig |

## Demo- und Produktiv-Modus
Beide DEMO-Dateien haben auf der Startseite einen Schalter **Modus: Demo | Produktiv**.
- **Demo:** erfundene Schule, Demo-Klassen per Knopf, Kennzeichnung „DEMO“ im Kopf, eigener Browser-Speicher.
- **Produktiv:** ohne Demo-Knöpfe und ohne „DEMO“ im Kopf, für echte Klassen. Er nutzt denselben Browser-Speicher wie die normale (selbst gebaute) Fassung; Demo-Daten und echte Daten bleiben getrennt. Schulname, Wappen und Logo unter „Einstellungen“ festlegen oder eine Einstellungen-JSON importieren.
Der Modus bleibt im Browser gespeichert (je Werkzeug eigener Schlüssel `zv7b-modus` bzw. `zv7g-modus`). Umsetzung: `DEMO/modus.js`, eingebunden von beiden Build-Skripten.

## Demo für die Browser-Version
**Starten:** `Zeugnis-Tool_V7_Browser_DEMO.html` per Doppelklick öffnen und auf der Startseite **„Demo-Klasse 5d laden (Kompetenzen)“** oder **„Demo-Klasse 6c laden (Noten)“** klicken. Beide Klassen sind eingebaut; Schule, Wappen, Logo und Word-Vorlage sind die der erfundenen Sonnenberg-Realschule plus. Die Demo speichert getrennt von der echten Browser-Version.

Ordner `browser/` (dieselben Daten als Dateien): `Demo_Klassendaten_5d.csv` (Kompetenzklasse 5d), `Demo_Klasse_6c_Noten.json` (Notenklasse 6c als Datenbank-Datei, auch als CSV und `6c_JZ_Noten_Demo.xlsx`), `Demo_Schuelerliste_5d.csv` und `Demo_Einstellungen_Sonnenberg.json` (Schule, Bilder, Vorlagen Kl. 5/6, Textbausteine).

## Klick-Tutorials
Im Ordner `tutorial/` zeigen zwei Schritt-für-Schritt-Anleitungen den ganzen Ablauf einer Zeugniserstellung mit beiden Demos, mit den Rollen der Lehrkräfte: `Tutorial_Zeugnis-Tool_V7_Browser.html` und `Tutorial_Zeugnis-Generator_V7.html` (je etwa 4–5 Minuten, offline, Bilder eingebaut). Siehe `tutorial/LIESMICH.md`.

## Neu bauen
Im Ordner V7: `node DEMO/build_demo.js` (Generator-Demo) und `node DEMO/build_browser_demo.js` (Browser-Demo); beide brauchen wie `build.js` die node_modules xlsx und jszip. Das Skript nimmt die aktuellen V7-Quellen und tauscht nur Schule, Bilder, Mustervorlage und Browser-Speicher aus.
- Die Demo-Excel `5d_JZ_Demo_26_27.xlsx` und die Demo-Mustervorlage liegen fertig bei (die Erzeugungsskripte brauchen echte Ausgangsdateien und sind deshalb nicht im Repository).
- Wappen und Logo liegen als SVG und als Bild in `assets/`.
