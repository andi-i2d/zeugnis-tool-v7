# Struktur der Kompetenz-Excel mit nf-Begründungen (Stand 07.12.2026, 0:05 – 10 Begründungszeilen, Nummer gilt fächerübergreifend, keine graue Zeile), für den Generator V7

Erzeugt mit `V7/werkzeug/v7_nf.py` aus den V7-Vorlagen.
Blattreihenfolge: Schülerliste, Kontrolle, Fachblätter (wie in V7), Bemerkungen, Textbausteine nf, nf-Liste (versteckt).

## 1. Schülerliste
Kopfzeile 4, Daten in den Zeilen 5–36 (32 Plätze).
A Nr | B Kl. | C Name | D Vorname | E Rel/Ethik | F Wahlfach | G e | H ue | I versp. (G3:I3 „Fehltage Halbjahr“) | J e | K ue | L versp. (J3:L3 „Fehltage Jahr (JZ)“).
Es gibt dort keine Bemerkungsspalten mehr.

## Bemerkungen
Kopfzeile 4, Daten in den Zeilen 5–36. Zeile i gehört zu Zeile i der Schülerliste.
A Nr | B Kl. | C Nachname | D Vornamen (B–D sind Formeln auf die Schülerliste)
| E „Begründungen (automatisch)“ (TEXTJOIN mit CHAR(10) aus der nf-Liste, je Zeile „N) …“ für jedes benutzte N mit Text, aufsteigend, ohne „-/-“)
| F „Notizen (intern)“ | G „weitere Bemerkung fürs Zeugnis“ | H „Notenkonferenz“
| I **„Zeugnisbemerkung“**: trägt die Klassenleitung ein. **Nur diese Spalte kommt ins Zeugnis.** „-keine-“ zählt als leer, Zeilenumbrüche bleiben erhalten.
| J „Prüfung“ (Formel).
Die Spalten heißen absichtlich „Nachname“ und „Vornamen“, damit der Parser das Blatt nicht für die Schülerliste hält.

## 2. Fachblätter
- Zeile 1: A1 „Fach:“, B1 Fachname, D1 Zusammenfassung (Formel).
- Zeile 3: A3:C3 „Stand je Person …“, D3:AI3 Statusformeln (Text, keine Links).
- Zeilen 4/5: Namen (Formeln). Kompetenzen ab Zeile 6.
- Dann die Zeile mit C = „Bemerkungen (intern, kommen nicht ins Zeugnis)“, darunter:
  - direkt zehn gelbe Zeilen (keine Zwischenzeile). **Ab dem 2. Fachblatt enthält jedes Feld eine Anzeigeformel**: erster nicht leerer Text derselben Spalte und Begründungsnummer aus den FRÜHEREN Fachblättern, z. B. in Zeile k von Blatt 3: `=IF(TRIM('Blatt1'!G{r1}&"")<>"",TRIM('Blatt1'!G{r1}&""),IF(TRIM('Blatt2'!G{r2}&"")<>"",TRIM('Blatt2'!G{r2}&""),""))`. Nur rückwärts, sonst Zirkelbezug. Die Lehrkraft überschreibt die Formel, wenn sie eigenen Text braucht. Für den Generator ändert sich nichts: Zellwert lesen, der erste Text in Blattreihenfolge gilt (Anzeigeformeln liefern immer genau diesen Text).
  - Graue Farbregel (nach Rot und Orange): `OR(AND(D{r}="",INDEX('nf-Liste'!<Text N>,COLUMN(D{r})-3)<>""),AND(_xlfn.ISFORMULA(D{r}),D{r}<>""))`, Farbe BFBFBF., C = „nf-Begründung 1 (für „nf“) – kommt ins Zeugnis“, „nf-Begründung 2 (für „nf 2“)“ … „nf-Begründung 10 (für „nf 10“)“.
  Erkennen mit `/^nf-Begr(ü|ue)ndung\s*(\d+)/i` (wichtig: `\d+`, sonst wird 10 als 1 gelesen).
- Erlaubte Bewertungen: 0–8, ng, nf, nf 2 … nf 10 (Auswahlliste mit Stopp-Meldung). „nf“ = nf 1. Die Spalten D..AI gehören zu den Zeilen 5..36 der Schülerliste.

## Nummerierung (in der Excel-nf-Liste und in nfAuswertung gleich)
- Die Nummer N gilt **pro Person in allen Fächern**: „nf 2“ in Deutsch und „nf 2“ in Mathe = dieselbe Begründung 2.
- Begründung N = erster nicht leerer Text (TRIM) in Zeile „nf-Begründung N“ über die Fachblätter in Blattreihenfolge. Normalerweise steht er nur in einem Blatt; in den anderen Blättern ist das Feld grau.
- Hochzahl im Zeugnis = N, **keine Neunummerierung**.
- Fehler: „nf N“ irgendwo, aber Begründung N in keinem Fach (Excel: rotes nf, rote gelbe Zelle, Status „⚠ Begründung fehlt“, Bemerkungen!J „⚠ nf N ohne Begründung“).
- Warnung: anderer Text für dasselbe N in einem weiteren Fach (der erste gilt; Excel: orange, Status „Begründung abweichend“, J „⚠ Begründung N in Fächern unterschiedlich“); Begründung N ohne nf N (J „Begründung N ohne nf“); benutzte Nummern nicht fortlaufend (J „Nummern nicht fortlaufend“).

## nf-Liste (versteckt), Zeile 3+i = Person i
Spalten je N=1..10: C–L Text, M–V benutzt, W–AF abweichend, AG–AP Zeugniszeile, AQ–AZ vergeben; BA alle vergebenen (derzeit ungenutzt), BB fehlt, BC abweichend, BD ohne nf, BE–BN fehlt-Nr, BO–BX abw.-Nr, BY–CH ohne-nf-Nr, CI Lücke, CJ–CS benutzte Nr.

## Excel-Vorlage-Export
Er braucht zusätzlich: das Blatt „Kontrolle“, die nf-Liste, die Statuszeile 3, die Zusammenfassung in D1, die Farbregeln, die Auswahllisten und das Blatt „Textbausteine nf“.
Die Logik steht in `v7_nf.py`, in den Blöcken „Fachblätter“, „Kontrollblatt“, „Blatt Bemerkungen“ und „Hilfsblatt nf-Liste“.

## 3. Testdateien
- `V7/5a_JZ_nf_Test.xlsx`: 21 Kinder, von LibreOffice berechnet. Ein Kind hat absichtlich keine Zeugnisbemerkung und ein „nf 2“ (Sozialverhalten) ohne Begründung 2.
- Leere Vorlagen: `V7/Kompetenzen_Vorlage_Klasse5.xlsx` und `V7/Kompetenzen_Vorlage_Klasse6.xlsx`.
- Gegenprobe: `V7_CORE=…/V7/src/core.js node V7/werkzeug/nf_begruendungen.js <xlsx>`.
