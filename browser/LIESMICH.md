# Zeugnis-Tool V7 – Browser-Version

**Starten:** `Zeugnis-Tool_V7_Browser.html` per Doppelklick öffnen (Edge oder Chrome). Es läuft offline und braucht weder Excel noch eine Installation.

Die ganze Arbeit passiert im Browser: Schülerliste, Bewertungen, nf-Begründungen, Bemerkungen und die fertigen Zeugnisse.

## Ablauf
1. **Start:** „Neue Klasse anlegen“ (Klasse, Vorlage der Klassenstufe, Zeugnisart, Schuljahr) **oder** eine vorhandene Kompetenz-Excel öffnen **oder** eine Klassendaten-CSV öffnen. Das geht mit V7-Excel und mit älteren Lehrer-Excel.
2. **Schüler:innen:** Name, Klasse, Rel/Ethik, Wahlfach, Fehltage (Halbjahr und Jahr), interne Notiz und **Zeugnis** (Kompetenzen, Noten oder beides; „Zeugnis für alle“ setzt es für die ganze Klasse). **Klassenliste importieren und exportieren (CSV)** (Semikolon, UTF-8, öffnet direkt in Excel). Beim Import werden Personen mit gleichem Namen aktualisiert und neue ergänzt.
3. **Assistent** (geführte Eingabe, Kind für Kind): Daten → jedes Fach → nf-Begründungen → Zeugnisbemerkung. Religion/Ethik und Wahlfach bestimmen, welche Fächer abgefragt werden.
   - Bewertung per Klick oder Taste: **0–8**, **N** = nf, **Umschalt+N** = nf mit der nächsten freien Nummer, **G** = ng, **Entf** = leer, **↑ ↓** Zeile, **Bild ↓ / Bild ↑** nächstes oder voriges Fach.
   - Bei nf erscheint das Feld für die Begründung, mit Textbausteinen. Die Nummer gilt für das Kind in allen Fächern.
   - **Textfeld statt Tabelle:** Je Kind und Fach lässt sich die Kompetenztabelle durch einen freien Text ersetzen, z. B. ein Fördergutachten. Eine Leerzeile beginnt einen neuen Absatz. Im Zeugnis steht dann der Fachname und darunter der Text. Bereits eingetragene Bewertungen bleiben gespeichert, erscheinen aber nicht. Medienkompetenz bleibt eine Tabelle.
4. **Tabelle:** Alle Kinder × Kompetenzen eines Fachs auf einen Blick, wie in Excel (Pfeiltasten und Enter). Die Kompetenzen-CSV zum Anpassen von Fächern und Texten liegt im Admin-Bereich (Reiter Einstellungen).
5. **Noten:** Notenbuch je Fach (siehe unten).
6. **Bemerkungen:** Begründungen (automatisch), Zeugnisbemerkung und Prüfung. Ein Knopf übernimmt die Begründungen in alle leeren Bemerkungen.
7. **Zeugnisse:** Vorschau, Drucken / PDF und Word wie im Zeugnis-Generator. Werte und Bemerkungen, die hier geändert werden, gehen in die Daten zurück. Rechts stehen nur Fächer, Bemerkung und Prüfliste; Schule, Logo und Wappen, Zeugnisdatum, Fehlzeiten und Bereichsüberschriften stehen unter **Einstellungen**, dort auch die Word-Mustervorlage (Zeugnisart und Schuljahr unter „Schüler:innen“). Ein Klick auf einen Eintrag der Prüfliste springt in den Assistenten an die Stelle, an der man ihn behebt (Kind, Fach und Zeile, nf-Begründung oder Zeugnisbemerkung).

## Kompetenzen oder Noten (gilt für die ganze Klasse)
Beim Anlegen der Klasse (Start) oder unter „Schüler:innen“ wählt man die **Bewertung**:
- **Kompetenzen:** Kompetenzzeugnis wie bisher (Reiter „Tabelle“, nf-Begründungen).
- **Noten:** Notenzeugnis ohne Kompetenztabellen. Statt der Tabelle zum Sozial- und Arbeitsverhalten gibt es **Kopfnoten** (Standard: Mitarbeit und Benehmen, Namen unter „Einstellungen“ änderbar), darunter „Leistungen in den Fächern“. Noten stehen im Zeugnis als Wort (sehr gut … ungenügend). Der Reiter „Tabelle“ wird durch **„Noten“** ersetzt. Eingetragene Kompetenzen bleiben beim Umstellen gespeichert.

**Reiter „Noten“:**
- Auswahl „Kopfnoten“: je Kind eine Note pro Kopfnote.
- Je Fach ein Notenbuch: Spalten sind Leistungen (z. B. KA 1, KA 2, mündlich), gruppiert in **Teilbereiche** (z. B. schriftlich, mündlich) mit eigenem Durchschnitt (Unterschnitt).
- **Gewichte** („×“) für jede Leistung im Teilbereich und für jeden Teilbereich im Gesamtdurchschnitt. Leere Teilbereiche zählen nicht.
- Noten: 1–6, mit Tendenz (2+, 3-) oder als Dezimalzahl (2,5). Der Durchschnitt erscheint beim Tippen.
- **Zeugnisnote** = gerundeter Durchschnitt, überschreibbar (pädagogische Note, „befreit“; gelb markiert).
- „Fach erscheint im Zeugnis“ und „Aufbau auf alle Fächer übertragen“ (Teilbereiche, Leistungen, Gewichte).
- **Einstellungen → Notenberechnung:** Kopfnoten, Wert von + und − (Standard 0,25) und ab welchem Nachkomma die schlechtere Note vorgeschlagen wird (Standard ,50).
- Im Assistenten gibt es den Schritt **Noten** (Kopfnoten und alle Fächer eines Kindes auf einen Blick).

In der Excel stehen die Noten in den Blättern **„Noten“** (Zeugnis = Noten, Kopfnoten, je Fach Ø und Zeugnisnote) und **„Notenbuch“** (alle Einzelnoten mit Teilbereichen und Gewichten). Der Zeugnis-Generator liest das Blatt „Noten“ ebenfalls.

## Tastenkürzel im Assistenten
Rechts neben der Eingabe steht die Karte **„⌨ Tastenkürzel“** (0–8, N = nf, Umschalt+N = nf mit nächster freier Nummer, G = ng, Entf = löschen, ↑ ↓ Zeile, Enter = nächstes Fach, Bild↓ / Bild↑ = nächster / voriger Schritt). Mit „–“ einklappen, dann bleibt ein schmaler Streifen, ein Klick darauf klappt sie wieder auf. Der Zustand bleibt gespeichert. Auf schmalen Bildschirmen steht die Karte unter der Eingabe. Bild: `screenshot_tastenkuerzel.png`.

## nf-Begründungen: nur dort änderbar, wo sie angelegt wurden
Eine Begründung (z. B. Begründung 1 für „nf“) gilt für das Kind in allen Fächern. Ändern lässt sie sich aber **nur in dem Fach, in dem sie angelegt wurde**. In den anderen Fächern und in der Übersicht „Begründungen“ des Assistenten steht sie grau mit dem Hinweis „🔒 … wurde in *Fach* angelegt und kann nur dort geändert werden“ und einem Knopf **„Zu *Fach* wechseln“**. Fehlt eine Begründung noch, führt die Übersicht ebenfalls dorthin. Wird das nf im Ursprungsfach entfernt, ist das nächste Fach mit diesem nf zuständig. Das Ursprungsfach wandert mit: in der Datenbank-JSON, in der Klassendaten-CSV (Spalte Bereich der Zeile „nf-Begründung“) und in der Excel (die Begründung steht im Blatt dieses Fachs). Bild: `screenshot_begruendung_gesperrt.png`.

## Stand und Datenbank (JSON)
Auf der Startseite in den ausklappbaren Bereichen **„Klasse öffnen“** (JSON öffnen), **„Gemeinsam arbeiten (Datenbank-Datei)“** und **„Sichern und weitergeben“** (Stand als JSON):
- **Stand als JSON speichern:** lädt den kompletten Stand herunter (Klasse, Kompetenzen, Noten, Bemerkungen und alle Einstellungen mit Logo und Wappen), mit Datum und Uhrzeit im Dateinamen. **JSON öffnen** lädt so einen Stand wieder.
- **Neue Datenbank-Datei anlegen** bzw. **Datenbank-Datei verknüpfen:** Das Tool arbeitet dann mit dieser JSON-Datei als Datenbank und speichert jede Änderung nach etwa einer Sekunde automatisch hinein. Oben rechts steht „Datenbank: Datei ✓ Uhrzeit“.
- Nach dem Neuladen der Seite fragt der Browser einmal nach der Erlaubnis (Knopf „Datenbank … verbinden“ oben rechts). Danach werden Browser-Stand und Datei zusammengeführt.
- **Mehrere Personen gleichzeitig:** Alle verknüpfen dieselbe Datei (z. B. auf dem Netzlaufwerk). Das Tool schaut alle 10 Sekunden (und beim Zurückkehren ins Fenster) nach Änderungen anderer und **führt sie zusammen**, statt zu überschreiben: Trägt die eine Person Mathe ein und die andere Deutsch, bleiben beide Eingaben erhalten. Die Ansicht frischt sich auf, sobald man kein Feld mehr bearbeitet. Hat jemand im selben Moment gespeichert, arbeitet das Tool die eigenen Änderungen beim nächsten Abgleich erneut ein.
- **Dieselbe Angabe von zwei Personen geändert** (z. B. beide tragen bei demselben Kind dieselbe Note ein): Es gilt der Stand aus dem Fenster, das zuletzt abgleicht. Oben erscheint ein Hinweis „⚠ … gleichzeitig geändert“, dann bitte kurz absprechen.
- Bei Ordnern, die über Google Drive oder OneDrive synchronisiert werden, kann der Sync-Dienst bei gleichzeitigen Änderungen Kopien anlegen („Datei (1).json“). Am sichersten ist ein echtes Netzlaufwerk der Schule.
- Das Verknüpfen funktioniert in Edge und Chrome. In anderen Browsern gehen nur Speichern und Öffnen.

## Startseite
Oben steht die **aktuelle Klasse** mit Stand und dem Knopf „Weiter im Assistenten“. Darunter fünf ausklappbare Bereiche: **Neue Klasse anlegen**, **Klasse öffnen** (Excel, Klassendaten-CSV, JSON), **Gemeinsam arbeiten (Datenbank-Datei)**, **Sichern und weitergeben** (JSON, CSV) und **Daten löschen**. Welche Bereiche offen sind, merkt sich das Tool; ohne Klasse sind „Neue Klasse“ und „Klasse öffnen“ offen, bei verknüpfter Datenbank-Datei deren Bereich. Bild: `screenshot_start.png`.

## Admin: Fächer und Kompetenzen bearbeiten
Im Reiter **Einstellungen**, Karte **„Admin: Fächer und Kompetenzen bearbeiten“** (Bild: `screenshot_admin.png`):
- **Kompetenzen der Klasse als CSV** exportieren bzw. **aus CSV** übernehmen (Fach; Bereich; Kompetenz; Bewertungen gleicher Texte bleiben erhalten).
- Oben wählen, was bearbeitet wird: die **aktuelle Klasse** oder eine **Vorlage einer Klassenstufe**. Dann **„Bearbeiten freischalten“**. Die Sperre schützt nur vor versehentlichen Änderungen, sie ist kein Passwortschutz.
- **Fächer:** links umbenennen (Fachname), mit ▲▼ sortieren (Reihenfolge im Zeugnis), mit „+ Fach“ ergänzen, mit „Fach löschen“ entfernen.
- **Kompetenzen:** rechts Text ändern, mit ▲▼ verschieben, mit ＋ darunter einfügen, mit 🗑 löschen. Die Bereichsüberschrift steht nur in der ersten Zeile eines Bereichs, die folgenden Zeilen zeigen grau „wie oben“. Eine Überschrift in eine Zeile schreiben beginnt dort einen neuen Bereich.
- **Noten je Fach (für Notenklassen):** Hier legt der Admin-Bereich fest, welche **Leistungsarten** es gibt (z. B. Klassenarbeiten, Tests, mündlich, Referat), **wie viele** Einzelnoten jede hat und wie sie **gewichtet** werden (Gewicht der Leistungsart im Fach, Prozentanteil daneben; Gewicht jeder Einzelnote). „Standard einsetzen“ = Klassenarbeiten 2 × Gewicht 2, Tests 2 × Gewicht 1, mündlich 2 × Gewicht 1. „Auf alle Fächer übertragen“ kopiert den Aufbau. Ebenso „Fach erscheint im Notenzeugnis“. Im Reiter **Noten** tragen Lehrkräfte dann nur noch die Einzelnoten ein; den Aufbau ändern geht dort nicht mehr (Knopf „Aufbau im Admin-Bereich ändern …“ führt hierher). Bild: `screenshot_admin_noten.png`.
- **Auswahllisten:** Links unter den Fächern stehen die Auswahllisten (Start: „Rel/Ethik“ und „Wahlfach“). Mit „+ Auswahlliste“ eine neue anlegen und benennen (z. B. „2. Fremdsprache“, „Künstlerisches Fach“), umbenennen im Namensfeld, löschen mit 🗑. Je Fach oben rechts „Auswahlliste“ wählen (oder „keine (Pflichtfach)“). Jede Person wählt dann unter **Schüler:innen** (und im Assistenten) je Liste eines der Fächer; nur das gewählte Fach erscheint im Zeugnis und wird im Assistenten abgefragt. Leer = noch nicht gewählt, dann gelten alle Fächer der Liste. Ältere Einträge wie „ev. Religion“ werden weiter richtig zugeordnet. Eigene Listen stehen in der Datenbank-JSON und der Klassendaten-CSV (Stammdaten „Auswahl: Name“), in der Excel nur Rel/Ethik und Wahlfach. Bild: `screenshot_admin_auswahllisten.png`.
- Vorlagen speichern den Notenaufbau mit: Eine Klasse, die aus einer Vorlage entsteht, bekommt ihn gleich.
- In der aktuellen Klasse wandern die Bewertungen mit, wenn Zeilen verschoben oder Texte korrigiert werden. Beim Löschen sagt das Tool vorher, wie viele Bewertungen verloren gehen.
- Änderungen an einer Vorlage wirken auf Klassen, die danach aus ihr angelegt werden. Vorlagen stehen in der Einstellungen-JSON und in der Datenbank-Datei, wandern also mit.

## Einstellungen (JSON)
Im Reiter **Einstellungen** stehen alle Einstellungen des Tools. Mit **„Einstellungen exportieren (JSON)“** werden sie in eine Datei gespeichert, mit **„Einstellungen importieren“** auf einem anderen Rechner wieder geladen. Die JSON enthält:
- Schulname (zweizeilig), Untertitel und Ort, die auch im Word-Export erscheinen,
- Wappen und Logo,
- die **Vorlagen der Klassenstufen** (Fächer, Bereichsüberschriften, Kompetenzen). Neue Vorlagen entstehen über „Fächer der aktuellen Klasse als Vorlage speichern“ oder aus einer Kompetenzen-CSV. Jede Vorlage lässt sich umbenennen, als CSV exportieren oder löschen,
- die Textbausteine für nf-Begründungen,
- die Auswahllisten (Namen; welche Fächer dazugehören, steht bei den Fächern bzw. Vorlagen) sowie die Bereichsüberschriften,
- die Notenberechnung (Kopfnoten, Wert von + und −, Rundung),
- die Einstellungen zum XML-Export.
Klassendaten (Namen, Bewertungen) stehen **nicht** in der JSON.

## XML-Export
Im Reiter **Einstellungen** unter **XML-Export** Formate anhaken: **XSchule 1.2** (offener Standard der Länder für digitale Zeugnisse, eine Datei je Schüler:in) und/oder **Zeugnis-Tool-XML** (alle Daten der Klasse in einer Datei). Dazu Schulnummer, Bundesland und Schulart. Erst dann erscheint im Reiter „5 Zeugnisse“ der Knopf **XML-Export** für die ausgewählten Schüler:innen. Mehr in [docs/xml](../docs/xml/LIESMICH.md).

## Zeugnis-Layout (Kopf, Schlussteil, Schriften)
Unter **Einstellungen** (Generator: Seitenleiste „Einstellungen“ → „Kopf, Schlussteil und Schriften …“; Browser-Version: Reiter Einstellungen, Karte „Schule“) öffnet sich der Layout-Editor:
- **Wappen, Logo und Schul-Textfeld** anklicken und ziehen, mit dem orangen Quadrat die Größe ändern (Bilder behalten ihr Seitenverhältnis). Pfeiltasten verschieben um 0,5 mm, mit Umschalt um 5 mm. Genaue Werte (mm) rechts.
- **Eigene Textfelder** im Kopf und im Schlussteil (z. B. Schulstempel, Konferenzbeschluss), mit Größe, fett/kursiv und Ausrichtung. Platzhalter: `{Vorname} {Name} {Klasse} {Schuljahr} {Datum} {Ort} {Zeugnisart} {Schule}`.
- **Schriften:** Schriftart für das ganze Zeugnis sowie Größen für Schulname, Untertitel, Zeugnisart, Abschnitts- und Fachüberschrift, Bereichszeile, Kompetenztext und Schlussteil; Abstand über dem Schlussteil. Leer = wie in der Mustervorlage.
- Gilt für Vorschau, PDF und Word. Das Layout wird mit den Einstellungen gespeichert und mit „Einstellungen exportieren (JSON)“ weitergegeben. „Alles zurücksetzen“ stellt die Mustervorlage wieder her.
- Eine eigene **Mustervorlage** (z. B. in LibreOffice angepasst) bestimmt die Ausgangslage; die Vorschau übernimmt Lage und Größe von Wappen, Logo, Textfeld und Kopftabelle daraus. Ist das Logo in der Vorlage mit dem Textfeld gruppiert, trennt das Tool beide automatisch.

## Noten prüfen
Einzelnoten müssen 1 bis 6 sein (auch 2+, 3-, 2,5), Zeugnis- und Kopfnoten dürfen zusätzlich ein Wort wie „befreit“ sein. Ungültige Eingaben werden rot markiert und mit einem Hinweis unter dem Feld gemeldet; im Assistenten wird der Schritt „Noten“ rot, das Kind bekommt „⚠ Note“, und die Prüfliste (Reiter Zeugnisse) führt per Klick zum Feld.

## Klassendaten-CSV
Auf der **Startseite** („Sichern und weitergeben“ bzw. „Klasse öffnen“) lässt sich die ganze Klasse als eine CSV speichern und laden (Semikolon, UTF-8). Spalten: `Name;Vorname;Fach;Nr;Bereich;Kompetenz;Wert`. Zeilen ohne Namen beschreiben den Aufbau (Fächer, Kompetenzen), Zeilen mit Namen die Bewertungen. Besondere Einträge in der Spalte Fach: `Klasse` (Klasse, Zeugnisart, Schuljahr), `Stammdaten` (Rel/Ethik, Wahlfach, Fehltage …), `nf-Begründung` (Nummer in Nr), `Zeugnisbemerkung`. Nr = `Text` heißt „Text statt Tabelle“. Noten: Nr = `Note` (Bereich = Teilbereich, Kompetenz = Leistung, Wert = Note), `Zeugnisnote` (nur wenn überschrieben); Aufbau ohne Namen: `Teilbereich` bzw. `Leistung` mit dem Gewicht als Wert, `Benotet` (ja/nein). Klasse: `Bewertung` (Kompetenzen/Noten) und `Kopfnoten`; Fach `Kopfnote` (Kompetenz = Name der Kopfnote, Wert = Note). Aus einer solchen CSV entsteht auf der Startseite eine vollständige Klasse.

## Demo-Daten
Im Ordner `DEMO/browser` (alle Personen erfunden):
1. Optional `Demo_Einstellungen_Sonnenberg.json` unter Einstellungen importieren (Sonnenberg-Realschule plus, Wappen, Logo, Vorlagen Kl. 5 und 6, Textbausteine, Kopfnoten).
2. **Kompetenzklasse 5d:** Startseite → „Klasse öffnen“ → „Klassendaten-CSV öffnen“ → `Demo_Klassendaten_5d.csv` (16 Kinder, nf mit Begründungen, ng, Fördergutachten als Text statt Tabelle, Ethik/Religion, Fehltage).
3. **Notenklasse 6c:** Startseite → „Klasse öffnen“ → „JSON öffnen“ (oder „Gemeinsam arbeiten“ → „Datenbank-Datei verknüpfen“) → `Demo_Klasse_6c_Noten.json`. 18 Kinder mit Kopfnoten Mitarbeit/Benehmen und vollständigem Notenbuch (schriftlich ×2, mündlich ×1, Vokabeltest ×0,5 …). Sonderfälle: Ben Lehmann Sport „befreit“, Emir Ozturk pädagogische Note in Mathematik (4 statt berechnet 5), Yara Mansour Neuzugang (erste Leistungen fehlen), Tim Engel versäumte KA 3 in Englisch. Dieselbe Klasse liegt auch als `Demo_Klassendaten_6c_Noten.csv` und als Excel `6c_JZ_Noten_Demo.xlsx` bei.
4. `Demo_Schuelerliste_5d.csv` ist nur die Schülerliste, als Beispiel für den Import unter „Schüler:innen“.

## Speichern
- Alles wird **automatisch im Browser** gespeichert (nur auf diesem Rechner und in diesem Browser).
- **„Als Excel speichern“** erzeugt eine vollständige Kompetenz-Excel im V7-Aufbau mit Schülerliste, Fachblättern, nf-Begründungen, „Text statt Tabelle“, Bemerkungen, Kontrollblatt, Auswahllisten und Farbregeln. Sie lässt sich hier, im Zeugnis-Generator und in Excel weiterbearbeiten. Das ist auch die Sicherung.

## Technik
Bauen im Ordner V7: `node browser/build_browser.js`. Die Datei nutzt die Quellen des Generators (`src/`, `src2/`), dazu `browser/src/app.html` und `browser/src/app.js`.
