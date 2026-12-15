/* Zeugnis-Tool V7 – XML-Export
 * Baut aus dem Zeugnis-Modell (ZeugnisV6.buildModel) XML-Dateien nach offenen Standards:
 *   - XSchule 1.2  (XÖV-Standard der Länder, Nachricht „schueler.zeugnis.0003“, generisches Zeugnis)
 *   - Zeugnis-Tool-XML (eigenes, vollständiges Format: eine Datei je Klasse, Beschreibung in docs/xml/)
 * XSchule: Spezifikation und Schemata unter https://xschule.digital und im XRepository
 * (urn:xoev-de:xschule-digital:def:standard:xschule). Ein XSchule-Dokument beschreibt genau ein Zeugnis,
 * daher eine Datei je Schüler:in.
 *
 * Abbildung der Kompetenzbewertungen auf XSchule (eigene Festlegung, XSchule kennt keine Kompetenzraster):
 *   Fach                -> leistungen/kurs (bezeichnung = Fach, fach = Code aus der Liste des Zeugnis-Tools)
 *   Kompetenz + Wert    -> kurs/note (xbd:note = 0–8 | nf | ng, xbd:beschreibung = Kompetenztext,
 *                          xbd:bewertungsschemaNote = Beschreibung der Skala)
 *   Text statt Tabelle  -> kurs/beschreibung
 *   Fachnote 1–6        -> kurs/note mit Bewertungsschema de_kmk_schulnote_6_4_1
 *   Kopfnoten           -> kombinierteBewertung
 *   Zeugnisbemerkung    -> bemerkung (freie_formulierung)
 */
(function (global) {
  "use strict";

  const FORMATE = [
    { id: "xschule12", label: "XSchule 1.2 – Zeugnis (Standard der Länder)", datei: "je Schüler:in eine Datei (ZIP)" },
    { id: "zt", label: "Zeugnis-Tool-XML (vollständig: alle Kompetenzen, Bereiche, nf-Begründungen)", datei: "eine Datei für die Klasse" },
  ];
  // Destatis-Schlüssel Bundesland (urn:de:bund:destatis:bevoelkerungsstatistik:schluessel:bundesland)
  const BUNDESLAENDER = [["01", "Schleswig-Holstein"], ["02", "Hamburg"], ["03", "Niedersachsen"], ["04", "Bremen"], ["05", "Nordrhein-Westfalen"],
    ["06", "Hessen"], ["07", "Rheinland-Pfalz"], ["08", "Baden-Württemberg"], ["09", "Bayern"], ["10", "Saarland"], ["11", "Berlin"],
    ["12", "Brandenburg"], ["13", "Mecklenburg-Vorpommern"], ["14", "Sachsen"], ["15", "Sachsen-Anhalt"], ["16", "Thüringen"]];
  // KMK-Schularten (Codeliste ArtDerSchule aus XBildung); Realschule plus = Schule mit mehreren Bildungsgängen
  const SCHULFORMEN = [["schule_mit_mehreren_bildungsgaengen", "Schule mit mehreren Bildungsgängen (z. B. Realschule plus)"],
    ["integrierte_gesamtschule", "Integrierte Gesamtschule"], ["realschule", "Realschule"], ["hauptschule", "Hauptschule"],
    ["gymnasium", "Gymnasium"], ["grundschule_", "Grundschule"], ["foerderschule_sonderschule", "Förderschule"],
    ["schulartunabhaengige_orientierungsstufe", "Schulartunabhängige Orientierungsstufe"], ["freie_waldorfschule", "Freie Waldorfschule"]];
  const STD = { formate: [], schulnummer: "", bundesland: "07", schulform: "schule_mit_mehreren_bildungsgaengen" };

  const NOTEN_WORT = { 1: "sehr gut", 2: "gut", 3: "befriedigend", 4: "ausreichend", 5: "mangelhaft", 6: "ungenügend" };
  const norm = (s) => String(s == null ? "" : s).replace(/ /g, " ").replace(/\s+/g, " ").trim();
  // XML 1.0: Steuerzeichen entfernen, Sonderzeichen maskieren
  const x = (s) => String(s == null ? "" : s).replace(/[\u0000-\u0008\u000b\u000c\u000e-\u001f￾￿]/g, "")
    .replace(/[&<>"]/g, (c) => ({ "&": "&amp;", "<": "&lt;", ">": "&gt;", '"': "&quot;" }[c]));
  const skalaText = (sk) => (sk || []).map((t) => norm(String(t).replace(/-\n/g, "").replace(/\n/g, " ")));

  /** "29.01.2027" -> "2027-01-29" (sonst leer) */
  function isoDatum(d) {
    const m = String(d || "").match(/(\d{1,2})\.(\d{1,2})\.(\d{4})/);
    if (!m) return /^\d{4}-\d{2}-\d{2}$/.test(String(d || "")) ? String(d) : "";
    return `${m[3]}-${m[2].padStart(2, "0")}-${m[1].padStart(2, "0")}`;
  }
  /** Jahrgangsstufe aus der Klasse („5a“ -> 5, „10b“ -> 10) */
  function stufe(klasse) { const m = String(klasse || "").match(/\d{1,2}/); return m && +m[0] >= 1 && +m[0] <= 13 ? +m[0] : null; }
  const istJZ = (s) => /^jahres/i.test(String(s.zeugnisart || ""));
  const fachCode = (t) => norm(t).toLowerCase().replace(/ä/g, "ae").replace(/ö/g, "oe").replace(/ü/g, "ue").replace(/ß/g, "ss").replace(/[^a-z0-9]+/g, "_").replace(/^_|_$/g, "") || "fach";
  const bemerkung = (m) => { const b = norm(m.bemerkung); return b && !/^-?\s*keine\s*[-–]?$/i.test(b) ? String(m.bemerkung).trim() : ""; };

  /** Bewertungen eines Fachs in einfacher Form: [{bereich, text, art: wert|nf|ng|leer, wert, nfNr}] */
  function kompetenzen(fa) {
    const out = [];
    let bereich = "";
    for (const r of fa.rows || []) {
      if (r.type === "bereich") { bereich = r.text; continue; }
      if (r.type !== "komp") continue;
      const k = r.rating || { kind: "empty" };
      out.push({ bereich, text: r.text, art: k.kind === "value" ? "wert" : k.kind === "nf" ? "nf" : k.kind === "ng" ? "ng" : "leer", wert: k.kind === "value" ? k.value : null, nfNr: r.nfNr || null });
    }
    return out;
  }
  const sichtbar = (m) => (m.faecher || []).filter((f) => f.on);

  // ------------------------------------------------------------ XSchule
  // Nur XSchule 1.2: die Vorab-Fassung 1.3 verlangt Versionsangaben zu Codelisten, die noch nicht veröffentlicht sind.
  const NS = { "1.2": { xsc: "http://xschule.digital/def/xschule/1.2/xsd", xbd: "http://xbildung.de/def/xbildung/1.2/xsd", root: "schueler.zeugnis.0003" } };
  const XSC = "http://xschule.digital/def/xschule/1.0/code/";
  const SCHEMA_NOTE = "http://xbildung.de/def/xbildung/2025-02-04/code/bewertungsschema/de_kmk_schulnote_6_4_1";
  const FACHLISTE = 'listURI="urn:i2d:zeugnis-tool-v7:codeliste:fach" listVersionID="1.0"';

  /**
   * Ein Zeugnis als XSchule-Dokument.
   * m: Modell aus buildModel, o: { version: "1.2", schulnummer, bundesland, schulform }
   */
  function xschule(m, o) {
    o = Object.assign({}, STD, o);
    const v = NS[o.version] || NS["1.2"], s = m.settings || {};
    const jz = istJZ(s), stf = stufe(m.klasse), datum = isoDatum(s.datum);
    const L = [];
    const el = (ind, name, inhalt) => { if (inhalt !== "" && inhalt != null) L.push(`${"  ".repeat(ind)}<${name}>${x(inhalt)}</${name.split(" ")[0]}>`); };
    const open = (ind, name) => L.push(`${"  ".repeat(ind)}<${name}>`);
    const close = (ind, name) => L.push(`${"  ".repeat(ind)}</${name}>`);
    const code = (ind, name, c, attr) => L.push(`${"  ".repeat(ind)}<${name}${attr ? " " + attr : ""}><code>${x(c)}</code></${name}>`);

    L.push(`<?xml version="1.0" encoding="UTF-8"?>`);
    L.push(`<xsc:${v.root} xmlns:xsc="${v.xsc}" xmlns:xbd="${v.xbd}">`);
    L.push(`  <!-- Erzeugt mit dem Zeugnis-Tool V7 (Innovation2Didactics, www.i2d.info). Kompetenzbewertungen 0–8 stehen als Noten mit eigener Skala in den Kursen. -->`);
    // xbd:Dokument
    el(1, "xbd:titel", s.zeugnisart || "Zeugnis");
    if (datum || norm(s.ort)) {
      open(1, "xbd:ausstellung");
      el(2, "xbd:datum", datum);
      if (norm(s.ort)) { open(2, "xbd:ort"); el(3, "xbd:ort", norm(s.ort)); close(2, "xbd:ort"); }
      close(1, "xbd:ausstellung");
    }
    code(1, "xbd:sprache", "http://publications.europa.eu/resource/authority/language/DEU");
    // Allgemeine Angaben
    open(1, "xsc:allgemeineAngaben");
    code(2, "xsc:artDesZeugnisses", XSC + "zeugnisart/" + (jz ? "jahreszeugnis" : "halbsjahreszeugnis"));
    if (stf) code(2, "xsc:jahrgangsstufe", XSC + "jahrgangsstufe/jahrgangsstufe_" + stf);
    el(2, "xsc:klasse", norm(m.klasse));
    open(2, "xsc:nachweisperiode"); code(3, "xsc:code", XSC + "nachweisperiode/" + (jz ? "jahr" : "halbjahr")); close(2, "xsc:nachweisperiode");
    if (norm(s.schuljahr)) { open(2, "xsc:nachweiszeitraum"); el(3, "xsc:zusatz", `Schuljahr ${norm(s.schuljahr)}${jz ? "" : ", 1. Halbjahr"}`); close(2, "xsc:nachweiszeitraum"); }
    if (o.bundesland) code(2, "xsc:bundesland", o.bundesland, 'listVersionID="2010-04-01"');
    close(1, "xsc:allgemeineAngaben");
    // Schüler:in
    open(1, "xsc:schueler"); open(2, "xsc:nameNatuerlichePerson");
    open(3, "xsc:familienname"); el(4, "xsc:name", norm(m.nachname)); close(3, "xsc:familienname");
    open(3, "xsc:vorname"); el(4, "xsc:name", norm(m.vorname)); close(3, "xsc:vorname");
    close(2, "xsc:nameNatuerlichePerson"); close(1, "xsc:schueler");
    // Schule
    const sn = String(s.schule || "").split("\n").map(norm).filter(Boolean);
    open(1, "xsc:schule");
    open(2, "xsc:name"); el(3, "xsc:name", sn[0] || "Schule"); close(2, "xsc:name");
    if (norm(o.schulnummer)) {
      const bl = (BUNDESLAENDER.find((b) => b[0] === o.bundesland) || [])[1];
      open(2, "xsc:identifikation"); el(3, "xsc:id", norm(o.schulnummer)); el(3, "xsc:beschreibung", "Schulnummer" + (bl ? " " + bl : "")); close(2, "xsc:identifikation");
    }
    if (norm(s.ort)) { open(2, "xsc:anschrift"); el(3, "xsc:ort", norm(s.ort)); close(2, "xsc:anschrift"); }
    if (o.schulform) { open(2, "xsc:schulform"); code(3, "xsc:code", "http://xbildung.de/def/kmk/1.0/code/artderschule/" + o.schulform); close(2, "xsc:schulform"); }
    if (norm(s.untertitel)) el(2, "xsc:schulprofil", norm(s.untertitel).replace(/^[-–]\s*|\s*[-–]$/g, ""));
    close(1, "xsc:schule");
    // Fehlzeiten (Tage)
    if (m.e != null || m.ue != null) {
      open(1, "xsc:fehlzeiten"); el(2, "xsc:tageGesamt", (m.e || 0) + (m.ue || 0)); el(2, "xsc:tageEntschuldigt", m.e || 0); close(1, "xsc:fehlzeiten");
    }
    // Leistungen: Fächer in Zeugnisreihenfolge; Noten (Notenzeugnis) und Kompetenzen zum selben Fach zusammen
    const kurse = [];
    const kurs = (titel) => { let k = kurse.find((q) => q.titel === titel); if (!k) kurse.push((k = { titel, noten: [], text: "", komps: [], skala: null, abschnitt: "" })); return k; };
    for (const n of m.noten || []) kurs(norm(n.fach)).noten.push(norm(n.note));
    for (const fa of sichtbar(m)) {
      const k = kurs(norm(fa.titel) || norm(fa.abschnitt));
      k.abschnitt = k.abschnitt || fa.abschnitt;
      if (fa.layout === "text") { k.text = fa.text; continue; }
      k.skala = fa.skala; k.komps.push(...kompetenzen(fa));
    }
    if (kurse.length) {
      open(1, "xsc:leistungen");
      for (const k of kurse) {
        open(2, "xsc:kurs");
        el(3, "xsc:bezeichnung", k.titel);
        L.push(`      <xsc:fach ${FACHLISTE}><code>${x(fachCode(k.titel))}</code></xsc:fach>`);
        const beschr = [k.abschnitt && k.abschnitt !== k.titel ? k.abschnitt : "", k.text].filter(Boolean).join("\n");
        el(3, "xsc:beschreibung", beschr);
        code(3, "xsc:jahrgangsstufe", XSC + "jahrgangsstufe/" + (stf ? "jahrgangsstufe_" + stf : "nicht_zugeordnet"));
        code(3, "xsc:halbjahr", XSC + "halbjahr/" + (jz ? "ganzes_jahr" : "1_halbjahr"));
        for (const n of k.noten) {
          open(3, "xsc:note");
          const zahl = /^[1-6]$/.test(n);
          if (zahl) { el(4, "xbd:note", n); el(4, "xbd:wortbezeichnung", NOTEN_WORT[n]); open(4, "xbd:bewertungsschemaNote"); el(5, "xbd:schemaURI", SCHEMA_NOTE); close(4, "xbd:bewertungsschemaNote"); }
          else el(4, "xbd:wortbezeichnung", n);
          el(4, "xbd:beschreibung", "Zeugnisnote");
          close(3, "xsc:note");
        }
        const sk = skalaText(k.skala);
        for (const c of k.komps) {
          if (c.art === "leer") continue;
          open(3, "xsc:note");
          el(4, "xbd:note", c.art === "wert" ? String(c.wert) : c.art);
          if (c.art !== "wert") el(4, "xbd:wortbezeichnung", c.art === "nf" ? "nicht feststellbar" + (c.nfNr ? ` (Begründung ${c.nfNr})` : "") : "nicht gefordert");
          open(4, "xbd:bewertungsschemaNote");
          el(5, "xbd:beschreibung", `Kompetenzskala 0 bis 8 (${sk.join(" – ")}); nf = nicht feststellbar, ng = nicht gefordert`);
          el(5, "xbd:besteBewertung", "8"); el(5, "xbd:schlechtesteBewertung", "0");
          close(4, "xbd:bewertungsschemaNote");
          el(4, "xbd:beschreibung", (c.bereich ? c.bereich + ": " : "") + c.text);
          close(3, "xsc:note");
        }
        close(2, "xsc:kurs");
      }
      close(1, "xsc:leistungen");
    }
    // Kopfnoten (Notenzeugnis)
    for (const n of m.kopfnoten || []) {
      const w = norm(n.note), zahl = /^[1-6]$/.test(w);
      open(1, "xsc:kombinierteBewertung"); el(2, "xsc:bezeichnung", norm(n.fach));
      open(2, "xsc:note");
      if (zahl) { el(3, "xbd:note", w); el(3, "xbd:wortbezeichnung", NOTEN_WORT[w]); open(3, "xbd:bewertungsschemaNote"); el(4, "xbd:schemaURI", SCHEMA_NOTE); close(3, "xbd:bewertungsschemaNote"); }
      else el(3, "xbd:wortbezeichnung", w);
      close(2, "xsc:note"); close(1, "xsc:kombinierteBewertung");
    }
    // Bemerkung (wie im Zeugnis)
    const b = bemerkung(m);
    if (b) {
      open(1, "xsc:bemerkung");
      code(2, "xsc:art", "http://xbildung.de/def/xbildung/2025-02-04/code/artderbemerkung/freie_formulierung");
      el(2, "xsc:beschreibung", b);
      close(1, "xsc:bemerkung");
    }
    L.push(`</xsc:${v.root}>`);
    return L.join("\n") + "\n";
  }

  // ------------------------------------------------------------ Zeugnis-Tool-XML (vollständig)
  const ZT_NS = "urn:i2d:zeugnis-tool-v7:zeugnisse:1.0";
  /** Alle Zeugnisse einer Klasse in einer Datei. models: Modelle aus buildModel, o wie bei xschule */
  function zeugnisToolXml(models, o) {
    o = Object.assign({}, STD, o);
    const s = (models[0] && models[0].settings) || {};
    const a = (k, v) => (v === "" || v == null ? "" : ` ${k}="${x(v)}"`);
    const L = [`<?xml version="1.0" encoding="UTF-8"?>`,
      `<zeugnisse xmlns="${ZT_NS}" version="1.0"${a("erstellt", new Date().toISOString().slice(0, 19))} werkzeug="Zeugnis-Tool V7 (Innovation2Didactics)">`];
    const bl = BUNDESLAENDER.find((b) => b[0] === o.bundesland);
    L.push(`  <schule${a("schulnummer", norm(o.schulnummer))}${a("bundesland", bl ? bl[1] : "")}${a("bundeslandSchluessel", o.bundesland)}${a("schulform", o.schulform)}>`);
    L.push(`    <name>${x(String(s.schule || "").trim())}</name>`);
    if (norm(s.untertitel)) L.push(`    <untertitel>${x(norm(s.untertitel))}</untertitel>`);
    if (norm(s.ort)) L.push(`    <ort>${x(norm(s.ort))}</ort>`);
    L.push(`  </schule>`);
    for (const m of models) {
      const st = m.settings || s;
      L.push(`  <zeugnis${a("art", st.zeugnisart)}${a("schuljahr", st.schuljahr)}${a("datum", isoDatum(st.datum))}${a("ort", norm(st.ort))}${a("typ", m.typ || "kompetenz")}>`);
      L.push(`    <schueler${a("klasse", norm(m.klasse))}${a("jahrgangsstufe", stufe(m.klasse))}><nachname>${x(norm(m.nachname))}</nachname><vorname>${x(norm(m.vorname))}</vorname></schueler>`);
      L.push(`    <fehlzeiten${a("entschuldigt", m.e || 0)}${a("unentschuldigt", m.ue || 0)} einheit="Tage"/>`);
      if ((m.kopfnoten || []).length) {
        L.push(`    <kopfnoten>`);
        for (const n of m.kopfnoten) L.push(`      <note${a("bezeichnung", norm(n.fach))}${a("wert", norm(n.note))}${a("wort", NOTEN_WORT[norm(n.note)])}/>`);
        L.push(`    </kopfnoten>`);
      }
      if ((m.noten || []).length) {
        L.push(`    <noten>`);
        for (const n of m.noten) L.push(`      <note${a("fach", norm(n.fach))}${a("wert", norm(n.note))}${a("wort", NOTEN_WORT[norm(n.note)])}/>`);
        L.push(`    </noten>`);
      }
      for (const fa of sichtbar(m)) {
        L.push(`    <fach${a("titel", norm(fa.titel))}${a("abschnitt", norm(fa.abschnitt))}${a("vortitel", norm(fa.vorTitel))}${a("darstellung", fa.layout === "text" ? "text" : "kompetenzen")}>`);
        if (fa.layout === "text") L.push(`      <text>${x(fa.text)}</text>`);
        else {
          L.push(`      <skala>${skalaText(fa.skala).map((t, i) => `<stufe nr="${i + 1}">${x(t)}</stufe>`).join("")}</skala>`);
          for (const c of kompetenzen(fa)) L.push(`      <kompetenz${a("bereich", norm(c.bereich))}${a("bewertung", c.art === "wert" ? c.wert : c.art === "leer" ? "" : c.art)}${a("nf", c.art === "nf" ? c.nfNr || 1 : "")}>${x(c.text)}</kompetenz>`);
        }
        L.push(`    </fach>`);
      }
      for (const line of m.nfBegr || []) {
        const mm = String(line).match(/^(\d+)\)\s*([\s\S]*)$/);
        L.push(`    <nfBegruendung${a("nr", mm ? mm[1] : "")}>${x(mm ? mm[2] : line)}</nfBegruendung>`);
      }
      L.push(`    <bemerkung>${x(bemerkung(m))}</bemerkung>`);
      L.push(`  </zeugnis>`);
    }
    L.push(`</zeugnisse>`);
    return L.join("\n") + "\n";
  }

  /** Dateiname ohne Sonderzeichen */
  const dateiName = (m) => `${m.klasse ? m.klasse + "_" : ""}${m.nachname}_${m.vorname}`.replace(/[\\/:*?"<>|]+/g, "").replace(/\s+/g, "_");

  /**
   * Export für ein Format. models: Modelle der ausgewählten Schüler:innen.
   * Ergebnis: { name, bytes|text, typ } – mehrere XSchule-Dateien als ZIP (JSZip nötig).
   */
  async function exportiere(format, models, o, JSZip, basis) {
    basis = (basis || "Zeugnisse").replace(/[\\/:*?"<>|]+/g, "").replace(/\s+/g, "_");
    if (format === "zt") return { name: `${basis}_Zeugnis-Tool.xml`, text: zeugnisToolXml(models, o), typ: "application/xml" };
    const version = "1.2";
    const tag = "XSchule-" + version.replace(".", "_");
    if (models.length === 1) return { name: `${dateiName(models[0])}_${tag}.xml`, text: xschule(models[0], Object.assign({}, o, { version })), typ: "application/xml" };
    const z = new JSZip();
    for (const m of models) z.file(`${dateiName(m)}_${tag}.xml`, xschule(m, Object.assign({}, o, { version })));
    return { name: `${basis}_${tag}.zip`, bytes: await z.generateAsync({ type: "uint8array" }), typ: "application/zip" };
  }

  global.ZeugnisXML = { FORMATE, BUNDESLAENDER, SCHULFORMEN, STD, xschule, zeugnisToolXml, exportiere, isoDatum };
})(typeof window !== "undefined" ? window : globalThis);
