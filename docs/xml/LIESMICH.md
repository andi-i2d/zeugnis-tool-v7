# XML-Export

Beide Werkzeuge können die Zeugnisdaten zusätzlich als XML ausgeben. Der Export ist ausgeschaltet, bis unter **Einstellungen → XML-Export** mindestens ein Format angehakt ist. Dann erscheint oben (Browser-Version: im Reiter „5 Zeugnisse“) der Knopf **XML-Export**. Exportiert werden die links ausgewählten Schüler:innen mit genau den Inhalten, die im Zeugnis stehen (ausgeblendete Fächer fehlen, geänderte Werte und Bemerkungen sind dabei).

In den Einstellungen stehen außerdem **Schulnummer**, **Bundesland** (Standard: Rheinland-Pfalz) und **Schulart** nach KMK. Sie stehen nur im XML, nicht im Zeugnis.

## Formate

| Format | Datei | Wofür |
|---|---|---|
| **XSchule 1.2 – Zeugnis** | je Schüler:in eine XML-Datei, mehrere als ZIP | Offener XÖV-Standard der Länder für digitale Bildungsnachweise ([xschule.digital](https://xschule.digital), XRepository `urn:xoev-de:xschule-digital:def:standard:xschule`). Nachricht `schueler.zeugnis.0003` („generisches Zeugnis“). |
| **Zeugnis-Tool-XML** | eine Datei je Klasse | Vollständige Daten des Werkzeugs: alle Fächer, Bereiche, Kompetenztexte, Werte 0–8/nf/ng, nf-Nummern und -Begründungen, Text statt Tabelle, Noten, Kopfnoten, Fehlzeiten, Bemerkung. Schema: [`zeugnis-tool-v7.xsd`](zeugnis-tool-v7.xsd). |

### XSchule: Was wo steht
XSchule kennt keine Kompetenzraster. Das Zeugnis-Tool bildet sie so ab (eigene Festlegung, schema-konform):

| Zeugnis | XSchule |
|---|---|
| Zeugnisart, Klasse, Jahrgangsstufe, Schuljahr | `allgemeineAngaben` (Halbjahreszeugnis/Jahreszeugnis, Nachweisperiode Halbjahr/Jahr) |
| Datum, Ort | `xbd:ausstellung` |
| Name, Vorname | `schueler/nameNatuerlichePerson` |
| Schulname, Schulnummer, Ort, Schulart, Untertitel | `schule` |
| Fehlzeiten (Tage) | `fehlzeiten/tageGesamt`, `tageEntschuldigt` |
| Fach | `leistungen/kurs` (`bezeichnung` = Fach, `fach` = Code aus der Liste `urn:i2d:zeugnis-tool-v7:codeliste:fach`) |
| Kompetenz mit Wert 0–8, nf, ng | `kurs/note`: `xbd:note` = Wert, `xbd:beschreibung` = Bereich und Kompetenztext, `xbd:bewertungsschemaNote` beschreibt die Skala (0 bis 8) |
| Text statt Tabelle | `kurs/beschreibung` |
| Zeugnisnote 1–6 (Notenklasse) | `kurs/note` mit Bewertungsschema `de_kmk_schulnote_6_4_1` |
| Kopfnoten (z. B. Mitarbeit, Benehmen) | `kombinierteBewertung` |
| Bemerkung | `bemerkung` (Art „freie Formulierung“) |

Nicht enthalten, weil das Werkzeug sie nicht kennt: Geburtsdatum, Anschriften, Signatur. Eine Schulverwaltung kann sie beim Einlesen ergänzen.

**Geprüft** (14.12.2026) mit den offiziellen Schemata und Schematron-Regeln von XSchule 1.2 aus dem [XBildung-Validator](https://github.com/ThemenfeldBildung/XBildungValidator): alle Zeugnisse der Demo-Klassen 5d (Kompetenzen) und 6c (Noten) gültig. Selbst prüfen: Datei unter https://www.itb.ec.europa.eu/xbildung/upload hochladen.

**XSchule 1.3** ist eine Vorab-Fassung (verbindliche Nutzung ab 2029 geplant). Sie verlangt Versionsangaben zu Codelisten, die noch nicht veröffentlicht sind, und ist deshalb noch nicht eingebaut.

## Andere Formate (recherchiert, nicht eingebaut)
- **edoo.sys RLP** (Schulverwaltung in Rheinland-Pfalz): Noten werden über das Noteneingabemodul NEO eingetragen. Ein öffentlich beschriebenes XML-Format zum Einlesen von Zeugnisdaten gibt es nicht; Schnittstellen nennt der Anbieter für Untis/DaVinci und Office. Sobald ein Importformat vorliegt, kann es als weiteres Format ergänzt werden.
- **SchILD-NRW/SVWS** (Nordrhein-Westfalen) und **ASV** (Bayern) nutzen eigene Formate ihres Landes.
