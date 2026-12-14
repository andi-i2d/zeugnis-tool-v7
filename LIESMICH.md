# Zeugnis-Generator V7

V7 baut auf V6 (ohne Word-Vorlagen) auf. Neu sind die Kompetenz-Excel als Vorlage und eigene Bilder für Logo und Wappen. Alte Lehrer-Excel-Dateien funktionieren weiterhin.

**Benutzung:** `Zeugnis-Generator_V7.html` per Doppelklick öffnen (Edge oder Chrome, offline, keine Installation).
1. „Lehrer-Excel wählen“: Die Zeugnisse erscheinen sofort als Vorschau.
2. Links eine Schülerin oder einen Schüler wählen. Rechts lassen sich Fächer ein- und ausblenden und die Bemerkung eintragen.
3. Ausgabe: **Drucken / PDF (Auswahl)** ist der Standardweg. Dazu gibt es „diese Person“ und **Word-Dateien (ZIP)**.

## Neu (14.12.2026): XML-Export
- Rechts unter **XML-Export** Formate anhaken: **XSchule 1.2** (Standard der Länder für digitale Zeugnisse, eine Datei je Schüler:in) und/oder **Zeugnis-Tool-XML** (alle Daten der Klasse in einer Datei). Dazu Schulnummer, Bundesland und Schulart.
- Erst dann erscheint oben der Knopf **XML-Export**. Er exportiert die links ausgewählten Schüler:innen. Mehr in [docs/xml](docs/xml/LIESMICH.md).

## Neu (14.12.2026): Zeugnis-Layout (Kopf, Schlussteil, Schriften)
Unter **Einstellungen** (Generator: Seitenleiste „Einstellungen“ → „Kopf, Schlussteil und Schriften …“; Browser-Version: Reiter Einstellungen, Karte „Schule“) öffnet sich der Layout-Editor:
- **Wappen, Logo und Schul-Textfeld** anklicken und ziehen, mit dem orangen Quadrat die Größe ändern (Bilder behalten ihr Seitenverhältnis). Pfeiltasten verschieben um 0,5 mm, mit Umschalt um 5 mm. Genaue Werte (mm) rechts.
- **Eigene Textfelder** im Kopf und im Schlussteil (z. B. Schulstempel, Konferenzbeschluss), mit Größe, fett/kursiv und Ausrichtung. Platzhalter: `{Vorname} {Name} {Klasse} {Schuljahr} {Datum} {Ort} {Zeugnisart} {Schule}`.
- **Schriften:** Schriftart für das ganze Zeugnis sowie Größen für Schulname, Untertitel, Zeugnisart, Abschnitts- und Fachüberschrift, Bereichszeile, Kompetenztext und Schlussteil; Abstand über dem Schlussteil. Leer = wie in der Mustervorlage.
- Gilt für Vorschau, PDF und Word. Das Layout wird mit den Einstellungen gespeichert und mit „Einstellungen exportieren (JSON)“ weitergegeben. „Alles zurücksetzen“ stellt die Mustervorlage wieder her.
- Eine eigene **Mustervorlage** (z. B. in LibreOffice angepasst) bestimmt die Ausgangslage; die Vorschau übernimmt Lage und Größe von Wappen, Logo, Textfeld und Kopftabelle daraus. Ist das Logo in der Vorlage mit dem Textfeld gruppiert, trennt das Tool beide automatisch.

## Neu (10.12.2026): Zeugnisdatum festhalten
- Rechts unter **Einstellungen** steht unter „Datum“ das Kästchen **„Datum festhalten“**. Ist es angehakt, bleibt das eingetragene Datum (z. B. „03.07.2027“) erhalten: beim Laden weiterer Excel-Dateien, nach dem Schließen des Browsers und für Vorschau, PDF und Word.
- Ohne Haken gilt wie bisher das heutige Datum. Haken entfernen = zurück zum heutigen Datum.
- Browser-Version: Das festgehaltene Datum wird in der Datenbank-JSON und in „Einstellungen exportieren“ mitgespeichert.

## Neu (08.12.2026)
- **Browser-Version** im Ordner `browser/`: Dateneingabe mit Assistent, Schülerliste per CSV und Zeugnisse in einer Datei (siehe `browser/LIESMICH.md`).
- **Excel mit Änderungen** (Knopf oben): schreibt die im Generator geänderten Werte und Bemerkungen in eine **Kopie** der Ursprungs-Excel (`…_geändert_Datum_Uhrzeit.xlsx`). Nur diese Zellen werden ersetzt. Formate, Formeln, Auswahllisten und Farbregeln bleiben erhalten, und die Ursprungs-Excel bleibt unverändert.
- **Text statt Tabelle:** Jedes Fachblatt kann unter „nf-Begründung 10“ eine Zeile „Text statt Tabelle (z. B. Fördergutachten)“ haben. Steht dort für ein Kind ein Text, ersetzt er im Zeugnis (Vorschau, PDF, Word) die Kompetenztabelle dieses Fachs. Die Excel-Vorlage aus dem Generator („Excel-Vorlage …“) enthält diese Zeile schon. Bei älteren Excel-Dateien kann man sie von Hand ergänzen: In Spalte C muss „Text statt Tabelle“ stehen. Die beiliegenden `Kompetenzen_Vorlage_Klasse5/6.xlsx` haben sie noch nicht.
- **Notenklassen:** Hat die Excel ein Blatt „Noten“ mit „Zeugnis = Noten“, zeigt der Generator ein Notenzeugnis: Kopfnoten (Spalten „Kopfnote Mitarbeit“, „Kopfnote Benehmen“) anstelle des Sozial- und Arbeitsverhaltens und „Leistungen in den Fächern“ (Note als Wort), keine Kompetenztabellen. Eingegeben werden die Noten in der Browser-Version (Notenbuch mit Teilbereichen und Gewichten), siehe `browser/LIESMICH.md`.
- Vorheriger Stand der Quellen: `_vor_browser/`.

## Neu: Kompetenz-Excel als Vorlage

Button **„Excel-Vorlage …“** oben (oder auf der Startseite „Excel-Vorlage herunterladen“):
- **Fächer und Kompetenztexte:** Klassenstufe 5 oder 6 (eingebaut). Ist schon eine Excel geladen, auch „Aufbau der geladenen Excel“.
- **Klasse** wird in der Schülerliste vorbelegt. Optional lässt sich die Schülerliste aus der geladenen Excel übernehmen (nur Namen, Klasse, Rel/Ethik und Wahlfach, keine Bewertungen).

Aufbau der Vorlage (Stand 07.12.2026):
- **Schülerliste** (füllt die Verwaltung): Nr, Kl., Name, Vorname, Rel/Ethik, Wahlfach, Fehltage je Halbjahr (e/ue/versp.). Die Namen erscheinen automatisch in allen anderen Blättern.
- **Kontrolle:** Stand je Person und Fach (✓, „x offen“, ⚠ Begründung fehlt) und ob die Zeugnisbemerkung passt.
- **Ein Blatt pro Fach:** In **Zelle B1** steht der Fachname, **Spalte B** die Bereichsüberschrift (gilt bis zum nächsten Eintrag), Spalte C die Kompetenztexte, ab Spalte D die Bewertungen (Auswahl 0–8, ng, nf, nf 2 … nf 10). Unter „Bemerkungen (intern)“ stehen zehn gelbe Zeilen **„nf-Begründung 1 … 10“**.
- **Bemerkungen:** „Begründungen (automatisch)“ listet je Kind „1) …“, „2) …“. Die Klassenleitung stellt daraus die Spalte **„Zeugnisbemerkung“** zusammen. **Nur diese Spalte kommt ins Zeugnis.** Dazu „Notizen (intern)“, „weitere Bemerkung fürs Zeugnis“, „Notenkonferenz“ und „Prüfung“.
- **Textbausteine nf:** Sätze zur Auswahl in den gelben Zeilen.
- Die Formeln brauchen Excel 2019/365 oder Excel online (TEXTJOIN).

### So arbeitet die Lehrkraft im Fachblatt
1. **Bewertungsfeld:** nur Auswahl `0–8, ng, nf, nf 2 … nf 10`. Alles andere lehnt Excel ab, auch Sternchen und Hochzahlen. `nf` heißt Begründung 1.
2. **Die Nummer gilt für das Kind in allen Fächern.** `nf 2` in Deutsch und `nf 2` in Mathe ist dieselbe Begründung 2 und bekommt im Zeugnis dieselbe Hochzahl 2.
3. **Zehn gelbe Zeilen „nf-Begründung 1 … 10“** unter „Bemerkungen (intern)“: Ist das Feld eines Kindes **grau**, steht diese Begründung schon in einem anderen Fach. Dann genügt das passende nf, hier wird nichts eingetragen. Kommt der Text aus einem Fach, das in der Excel **weiter vorne** steht, ist er im grauen Feld zu lesen. Stammt er aus einem späteren Fach, bleibt das Feld grau und leer, weil Excel sonst einen Zirkelbezug meldet. Der Wortlaut steht dann im Blatt „Bemerkungen“. Gelbe Felder nur ausfüllen, wenn die Nummer für das Kind noch frei ist. Satz aus „Textbausteine nf“ wählen oder eigenen schreiben. Für einen neuen, anderen Grund die nächste freie Nummer nehmen.
4. **Farben:** Ein nf, dessen Begründung in keinem Fach steht, ist **rot**, ebenso das leere gelbe Feld darunter. Steht in einem Fach ein anderer Text für dieselbe Nummer als im ersten Fach, ist das Feld **orange** (es gilt der Text aus dem ersten Fach in Blattreihenfolge).

### Kontrollen ohne Makros (funktionieren auch in Excel online)
- **Eingabemeldung:** Wer ein Bewertungsfeld anklickt, sieht einen kurzen Hinweis zu nf und den Nummern. (Excel kann eine Meldung nicht erst nach der Auswahl von nf zeigen, nur beim Anklicken des Feldes.)
- **Strenge Auswahlliste** im Bewertungsfeld (Stopp-Meldung bei allem anderen) und Textbausteine im Begründungsfeld.
- **Statuszeile 3** über den Namen (bleibt beim Scrollen sichtbar): ✓ / „x offen“ / – (nicht bewertet) / **⚠ Begründung fehlt** (in keinem Fach) / „Begründung abweichend“.
- **Zusammenfassung in D1** je Fachblatt: „⚠ 2× nf ohne Begründung“, „Noch offen: 14 Felder“ oder „Alles eingetragen ✓“.
- **Blatt „Kontrolle“** (für die Klassenleitung): Personen × Fächer mit demselben Stand, farbig.
- Nicht möglich ohne Makros: Pflichtfeld erzwingen, Speichern verhindern oder ein Fenster öffnen, sobald nf gewählt wird.

### Nummer im Zeugnis
- Hochzahl = Nummer aus der Bewertung (nf = 1, nf 2 = 2 …). Es wird nicht neu nummeriert.
- Begründung N eines Kindes = der erste Text in Zeile „nf-Begründung N“ über die Fachblätter in Blattreihenfolge.
- **Blatt „Bemerkungen“** (am Ende, vor „Textbausteine nf“): Nr, Kl., Nachname, Vornamen (automatisch aus der Schülerliste), **Begründungen (automatisch)**, Notizen (intern), weitere Bemerkung fürs Zeugnis, Notenkonferenz, **Zeugnisbemerkung**, Prüfung.
  - „Begründungen“ = `1) …`, `2) …` für jede benutzte Nummer, je eine Zeile in der Zelle (berechnet im versteckten Hilfsblatt „nf-Liste“).
  - **„Zeugnisbemerkung“ ist leer** und wird von der Klassenleitung bewusst zusammengestellt (Begründungen + weitere Bemerkung kopieren, prüfen, Abschluss `-/-`, ohne Text `-keine-`). **Nur diese Spalte kommt ins Zeugnis** (human in the loop).
  - „Prüfung“: ⚠ bei nf ohne Begründung, bei unterschiedlichen Texten für dieselbe Nummer, wenn die Zeugnisbemerkung fehlt oder eine Begründung darin nicht vorkommt; Hinweis bei Begründung ohne nf und bei Lücken in den Nummern. Auch im Blatt „Kontrolle“ als eigene Spalte.
- Die Schülerliste hat nur noch die Spalten A–L (Stammdaten und Fehltage).
- Formeln brauchen TEXTJOIN, also Excel 2019/365 oder Excel online.
- Test mit den 5a-Daten (`nf_begruendungen.js`): drei Kinder bekommen „1) Aufgrund der Teilnahme am Eingliederungslehrgang …“, ein weiteres Kind „1) Aufgrund entschuldigter Fehlzeiten …“.
  Warnung bei einem Kind: „Nf*2“ im Sozialverhalten hat keine zweite Begründung.

Technik: `werkzeug/v7_nf.py` erzeugt die Vorlagen, `werkzeug/STRUKTUR_Excel.md` beschreibt den Aufbau für den Generator, `werkzeug/nf_begruendungen.js` ist der Referenzcode zur Gegenprobe. `eingabe/Kompetenz-Eingabe.html` ist ein älterer Eingabe-Assistent im Browser (nicht weiterentwickelt, kennt nur nf bis nf 3).

Der Generator zeigt rechts unter der Bemerkung die Begründungen aus den Fachblättern mit einem Link „in die Bemerkung übernehmen“. Fehlende Begründungen stehen in der Prüfliste. Alte Excel-Dateien ohne Begründungszeilen funktionieren weiter wie bisher.

Fertige leere Vorlagen liegen bei: `Kompetenzen_Vorlage_Klasse5.xlsx` und `Kompetenzen_Vorlage_Klasse6.xlsx`.

## Neu: Logo und Wappen per Drag & Drop

Rechts unter **„Logo & Wappen“** ein Bild auf „Wappen (links)“ oder „Logo (rechts)“ ziehen oder anklicken. Das Bild lässt sich auch direkt auf das Wappen oder Logo in der Vorschau ziehen.
- Das Bild wird unverzerrt in den vorhandenen Platz eingepasst. Es gilt für Vorschau, PDF und Word.
- Es bleibt im Browser gespeichert. „Standard“ stellt das eingebaute Bild wieder her.

## Neu (06.12.2026)
- **Word (diese Person):** exportiert die angezeigte Person direkt als .docx.
- **nf mit Fußnote:** Jedes nf bekommt im Zeugnis eine hochgestellte Zahl direkt am Kreuz, ohne *. Die Nummer kommt aus dem Excel („nf 2“ oder „nf 2)“ = Begründung Nr. 2). Ein schlichtes „nf“ wird zu 1.
- **Zeugnisbemerkung:** Sie wird aus der Spalte „Zeugnisbemerkungen“ im Blatt „Hinweise, Fehlz. u. Bemerk.“ übernommen; „-keine-“ zählt als leer. Rechts lässt sie sich ändern („Excel-Text wiederherstellen“ setzt sie zurück). Fehlt zu einer nf-Nummer die Begründung „1)“, „2)“ …, steht unter dem Feld ein roter Hinweis. Die Spalte „Bemerkungen“ (interne Notizen) kommt weiterhin nicht ins Zeugnis.
- **Kopfschrift kleiner:** Der Schulname hat jetzt 16 pt, die Zeugnisart 18 pt.
- **Wert 0:** Die Leiste ist nur am Anfang leicht gefüllt (etwa 20 % eines Abschnitts). Bei nf oder ng bleibt sie ganz leer.
- **Leiste und Kästchen** stehen bei zweizeiligem Text oben auf Höhe der ersten Zeile.
- **Word:** Die Leiste ist jetzt ein schwebendes Bild in der Zelle. Ihr Rahmen wird dadurch nicht mehr oben abgeschnitten.
- **Bereichsüberschriften Klasse 5** wie in der Zeugnisvorlage Kl. 5: z. B. „Verantwortungsbereitschaft“, „Kommunikations- und Konfliktfähigkeit“, „Wortschatz“, „Daten und Zufall“, „Rechnen mit natürlichen Zahlen“. Bildende Kunst hat keine Bereichsüberschriften. Gilt für alte Excel-Dateien und die eingebaute Excel-Vorlage Kl. 5.
- **Namen mit Trennstrich** im Spaltenkopf (z. B. „Muster-mann“) werden jetzt erkannt. Vorher blieb so ein Zeugnis leer.
- **Testdatei** `5a_JZ_nf_Test.xlsx`: die neue Vorlage Kl. 5, gefüllt mit den 5a-Testdaten samt nf-Begründungen und Zeugnisbemerkungen.
- **Jahreszeugnis:** Die Fehlzeiten kommen automatisch aus dem zweiten Block (Spalten „Fehlzeiten JZ“). Das Schuljahr wird nur noch aus „25_26“ im Dateinamen gelesen, nicht mehr aus einem Datum wie „2026_11_15“.

## Weiterhin wie in V6
- Werte lassen sich neben der Vorschau bearbeiten (gelb = geändert). Das gilt für PDF und Word, das Excel bleibt unverändert.
- Fächer erscheinen automatisch, sobald eine Bewertung vorhanden ist. Fehlende Bewertungen sind rot markiert und stehen in der Prüfliste. Ein Klick auf einen Eintrag der Prüfliste wählt das Kind und springt zur betroffenen Zeile.
- Für ein PDF, das exakt Word entspricht, die .docx in Word öffnen und als PDF speichern.

## Kleine Verbesserungen gegenüber V6
- Klasse 5: Die Bereichskürzel aus der alten Excel erscheinen jetzt ausgeschrieben, z. B. „Kommunikations- und Konfliktfähigkeit“ statt „Kom.u.Konfl.“ und „Geometrie“ statt „Geo- metrie“.
- „Wahlpflichtbereich“ bleibt in Word nicht mehr allein am Seitenende stehen.
- Seitenumbrüche in Vorschau und Word stimmen in weiteren Fällen überein.

**Entwicklung:** `src/core.js` (Excel einlesen, Fach aus „Fach:“-Zelle), `src2/zeugnis.js` (Modell, Vorschau, Seitenumbruch, Excel-Vorlage), `src2/master.js` (Word aus Mustervorlage, eigene Bilder), `src2/ui.html` (Oberfläche), `src2/vorlagen.json` (eingebaute Vorlagen Kl. 5/6). Bauen mit `node build.js`.
