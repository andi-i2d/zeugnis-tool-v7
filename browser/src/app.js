/* Zeugnis-Tool V7 – Browser-Version: Dateneingabe, Assistent, Bemerkungen; Zeugnisse über den eingebauten Generator.
 * Datenhaltung im Browser (localStorage). Austausch: Kompetenz-Excel (V7-Aufbau) und CSV (Schülerliste, Kompetenzen).
 */
(function () {
  "use strict";
  const $ = (id) => document.getElementById(id);
  const C = window.ZeugnisCore, V = window.ZeugnisV6;
  const esc = (s) => String(s ?? "").replace(/[&<>"]/g, (c) => ({ "&": "&amp;", "<": "&lt;", ">": "&gt;", '"': "&quot;" }[c]));
  const norm = (s) => String(s == null ? "" : s).replace(/\s+/g, " ").trim();
  const LSKEY = "zv7b:daten";
  const NFMAX = 10;

  // Doppelte Einstellungen aus der Seitenleiste „Zeugnisse“ entfernen: Schule, Logo/Wappen, Zeugnisart und
  // Schuljahr stehen schon unter „Einstellungen“ bzw. „Schüler:innen“. Datum, Fehlzeiten und Bereichsüberschriften
  // gibt es nur dort, sie wandern in den Reiter „Einstellungen“ (dieselben Felder, nur verschoben).
  (function () {
    const zm = $("eZeugMount"), bm = $("eBerMount");
    if (zm) for (const id of ["sDatum", "sDatumFest", "sFehl"]) { const l = $(id) && $(id).closest("label"); if (l) zm.appendChild(l); }
    const bt = $("btable"), bd = bt && bt.closest("details");
    if (bm && bd) { bd.querySelectorAll("p").forEach((x) => bm.appendChild(x)); bm.appendChild(bt); }
    const mu = $("inMuster") && $("inMuster").closest("label"); if (mu && $("eMusterMount")) $("eMusterMount").appendChild(mu);
    if ($("xmlEinst") && $("eXmlMount")) $("eXmlMount").appendChild($("xmlEinst"));
    for (const el of [$("imgPanel"), $("sArt") && $("sArt").closest("details"), bd, $("xmlPanel")]) { const pn = el && el.closest(".panel"); if (pn) pn.style.display = "none"; }
  })();
  const ART = ["Halbjahreszeugnis", "Jahreszeugnis"];

  // ------------------------------------------------------------------ Einstellungen (Vorlagen, Textbausteine, Listen)
  const EKEY = "zv7b:einstellungen";
  const STD_VORLAGEN = (window.ZEUGNIS_VORLAGEN || []).map((v) => ({ id: v.id, label: v.label, faecher: v.spec }));
  function eStd() {
    return { vorlagen: JSON.parse(JSON.stringify(STD_VORLAGEN)), textbausteine: (V.NF_BAUSTEINE || []).slice(),
      listen: { relEthik: ["Religion", "ev. Religion", "kath. Religion", "Ethik"], wahlfach: ["Französisch", "Orientierungsangebot"],
        gruppen: [{ id: "relEthik", name: "Rel/Ethik" }, { id: "wahlfach", name: "Wahlfach" }] },
      noten: { tendenz: 0.25, grenze: 0.5, kopf: ["Mitarbeit", "Benehmen"] } };
  }
  let E = eStd();
  try { const x = JSON.parse(localStorage.getItem(EKEY) || "null"); if (x) E = Object.assign(eStd(), x); } catch (e) {}
  function eSave() {
    try { localStorage.setItem(EKEY, JSON.stringify(E)); } catch (e) { alert("Einstellungen konnten im Browser nicht gespeichert werden."); }
    window.ZEUGNIS_VORLAGEN = E.vorlagen.map((v) => ({ id: v.id, label: v.label, spec: v.faecher }));
  }
  window.ZEUGNIS_VORLAGEN = E.vorlagen.map((v) => ({ id: v.id, label: v.label, spec: v.faecher }));

  // ------------------------------------------------------------------ Daten
  let D = null;
  const uid = () => "p" + Math.random().toString(36).slice(2, 10);
  function schuljahrJetzt() { const d = new Date(), y = d.getMonth() >= 7 ? d.getFullYear() : d.getFullYear() - 1; return `${y}/${String(y + 1).slice(2)}`; }
  function leer() { return { version: 1, klasse: "", art: ART[0], schuljahr: schuljahrJetzt(), quelle: "", students: [], faecher: [], begr: {} }; }
  function newStudent(o) {
    return Object.assign({ id: uid(), nachname: "", vorname: "", klasse: "", relEthik: "", wahlfach: "", fehl: [{ e: "", ue: "", versp: "" }, { e: "", ue: "", versp: "" }], notiz: "", zeugnisBem: "" }, o || {});
  }
  function load() { try { const s = localStorage.getItem(LSKEY); D = s ? JSON.parse(s) : null; } catch (e) { D = null; } }
  let saveT = null;
  function save(now) {
    clearTimeout(saveT);
    const doit = () => {
      try { localStorage.setItem(LSKEY, JSON.stringify(D)); info(`gespeichert ${new Date().toLocaleTimeString("de-DE", { hour: "2-digit", minute: "2-digit" })}`); }
      catch (e) { info("⚠ Speichern im Browser fehlgeschlagen – bitte „Als Excel speichern“"); }
    };
    if (D) D.geaendert = Date.now();
    if (now) doit(); else saveT = setTimeout(doit, 250);
    dirtyZeug = true;
    if (typeof DB !== "undefined" && DB.h && DB.ok) { clearTimeout(DB.t); DB.t = setTimeout(() => dbSchreiben(false), 1200); }
  }
  const info = (t) => ($("bInfo").textContent = t);

  // Bewertung normalisieren: "", "0".."8", "ng", "nf", "nf 2".."nf 10"; null = ungültig
  function normWert(v) {
    const s = String(v == null ? "" : v).trim().toLowerCase().replace(/\s+/g, " ");
    if (!s) return "";
    if (/^[0-8]$/.test(s)) return s;
    const m = s.match(/^n\s*f\s*\*?\s*(\d{1,2})?\s*\)?$/);
    if (m) { const n = m[1] ? +m[1] : 1; if (n >= 1 && n <= NFMAX) return n === 1 ? "nf" : "nf " + n; }
    if (/^n\s*g$/.test(s)) return "ng";
    return null;
  }
  const nfNr = (w) => { const m = /^nf(?: (\d+))?$/.exec(w || ""); return m ? (m[1] ? +m[1] : 1) : 0; };
  const wertOf = (f, st, k) => ((f.werte || {})[st.id] || [])[k] || "";
  function setWert(f, st, k, w) {
    f.werte = f.werte || {};
    const a = (f.werte[st.id] = f.werte[st.id] || []);
    while (a.length < f.rows.length) a.push("");
    a[k] = w;
  }
  const textOf = (f, st) => ((f.texte || {})[st.id] || "");
  function setText(f, st, t) { f.texte = f.texte || {}; if (t) f.texte[st.id] = t; else delete f.texte[st.id]; }
  const begrOf = (st, n) => ((D.begr[st.id] || {})[n] || "");
  /** Begründung n setzen; fach = Fach, in dem sie angelegt wird (nur dort ist sie später änderbar) */
  function setBegr(st, n, t, fach) {
    const b = (D.begr[st.id] = D.begr[st.id] || {}), neu = !b[n];
    if (t) b[n] = t; else delete b[n];
    D.begrQ = D.begrQ || {};
    const q = (D.begrQ[st.id] = D.begrQ[st.id] || {});
    if (!t) delete q[n]; else if (fach && (neu || !begrQuelle(st, n))) q[n] = fach;
  }
  /** Fach, in dem Begründung n angelegt wurde. Kommt nf n dort nicht mehr vor: erstes Fach mit nf n. null = frei änderbar */
  function begrQuelle(st, n) {
    if (!begrOf(st, n)) return null;
    const used = nfUsed(st)[n] || [], q = ((D.begrQ || {})[st.id] || {})[n];
    return q && used.includes(q) ? q : used[0] || null;
  }

  // ------------------------------------------------------------------ Auswahllisten (Rel/Ethik, Wahlfach, eigene)
  /** Benannte Auswahllisten; ein Fach gehört zu höchstens einer. Jede Person wählt je Liste ein Fach. */
  const auswahlListen = () => { const g = (E.listen && E.listen.gruppen) || []; return g.length ? g : eStd().listen.gruppen; };
  /** Liste eines Fachs: f.liste (im Admin-Bereich gesetzt), sonst wie bisher am Namen erkannt */
  const listeVon = (f) => (f.liste !== undefined ? f.liste : /relig|ethik/i.test(f.fach) ? "relEthik" : /franz|orient|wpf|wahlpf/i.test(f.fach) ? "wahlfach" : "");
  const listeName = (id) => (auswahlListen().find((g) => g.id === id) || { name: id }).name;
  function wahlOf(st, id) { return norm(id === "relEthik" ? st.relEthik : id === "wahlfach" ? st.wahlfach : (st.wahl || {})[id]); }
  function setWahl(st, id, v) {
    v = norm(v);
    if (id === "relEthik") st.relEthik = v; else if (id === "wahlfach") st.wahlfach = v;
    else { st.wahl = st.wahl || {}; if (v) st.wahl[id] = v; else delete st.wahl[id]; }
  }
  /** Fächer einer Liste in der aktuellen Klasse = Auswahlmöglichkeiten */
  const listenFaecher = (id) => (D ? D.faecher.filter((f) => listeVon(f) === id).map((f) => f.fach) : []);
  /** Listen, die in der aktuellen Klasse vorkommen */
  const klassenListen = () => auswahlListen().filter((g) => listenFaecher(g.id).length);
  /** Gilt ein Fach für eine Person? Ohne Liste immer; sonst nur, wenn die Person dieses Fach gewählt hat (leer = noch offen = gilt) */
  function gilt(f, st) {
    const id = listeVon(f); if (!id) return true;
    const v = wahlOf(st, id).toLowerCase(), fa = f.fach.toLowerCase(); if (!v) return true;
    if (v === fa) return true;
    const alle = listenFaecher(id).map((x) => x.toLowerCase());
    if (alle.includes(v)) return false;
    // ältere Einträge wie „ev. Religion“ oder „WPF“: ähnlichstes Fach der Liste
    const k = (x) => x.replace(/[^a-zäöüß]/g, "").slice(0, 4);
    const treffer = alle.filter((x) => v.includes(k(x)) || x.includes(k(v)));
    if (treffer.length) return treffer.includes(fa);
    if (id === "relEthik") return /ethik/.test(v) ? /ethik/.test(fa) : !/ethik/.test(fa);
    if (id === "wahlfach") return /orient|wpf|wahlpf/.test(v) ? /orient|wpf|wahlpf/.test(fa) : /franz/.test(v) ? /franz/.test(fa) : false;
    return false;
  }
  /** Bereichsüberschrift je Zeile (gilt bis zur nächsten) */
  const bereiche = (f) => { let b = ""; return f.rows.map((r) => (r.bereich ? (b = r.bereich) : b)); };
  const isMedien = (b) => /^medien/i.test(b || "");

  // ------------------------------------------------------------------ Noten (Zeugnisart je Kind, Notenbuch mit Teilbereichen und Gewichten)
  const TYPEN = [["kompetenz", "Kompetenzen"], ["noten", "Noten"]];
  /** Bewertung gilt für die ganze Klasse: Kompetenzen oder Noten (D.bewertung) */
  const notenKlasse = () => !!D && D.bewertung === "noten";
  const typOf = () => (notenKlasse() ? "noten" : "kompetenz");
  /** Kopfnoten (nur Notenklasse), z. B. Mitarbeit und Benehmen */
  const kopfNamen = () => (D && D.kopfnoten && D.kopfnoten.length ? D.kopfnoten : (E.noten && E.noten.kopf) || ["Mitarbeit", "Benehmen"]);
  const kopfOf = (st, n) => ((st.kopf || {})[n] || "");
  function setKopf(st, n, v) { st.kopf = st.kopf || {}; if (v) st.kopf[n] = v; else delete st.kopf[n]; }
  const typLabel = (t) => (TYPEN.find((x) => x[0] === t) || TYPEN[0])[1];
  const isSoz = (f) => /soz|arbeits/i.test(f.fach);
  /** Fach erscheint im Notenzeugnis (Standard: alle außer Sozial- und Arbeitsverhalten) */
  const benotet = (f) => (f.benotet != null ? !!f.benotet : !isSoz(f));
  /** Kompetenztabelle nötig? Notenzeugnis: nur Sozial- und Arbeitsverhalten */
  const kompGilt = (f, st) => gilt(f, st) && !notenKlasse();
  const notenGilt = (f, st) => gilt(f, st) && benotet(f);
  const nid = () => "n" + Math.random().toString(36).slice(2, 8);
  /** Standard-Notenaufbau eines Fachs (im Admin-Bereich je Fach änderbar) */
  const nbStd = () => [
    { id: nid(), name: "Klassenarbeiten", gewicht: 2, spalten: [1, 2].map((i) => ({ id: nid(), name: "KA " + i, gewicht: 1 })) },
    { id: nid(), name: "Tests", gewicht: 1, spalten: [1, 2].map((i) => ({ id: nid(), name: "Test " + i, gewicht: 1 })) },
    { id: nid(), name: "mündlich", gewicht: 1, spalten: [1, 2].map((i) => ({ id: nid(), name: "mündlich " + i, gewicht: 1 })) }];
  /** Aufbau kopieren (neue Kennungen, ohne Noten) */
  const nbKopie = (gr) => (gr || []).map((g) => ({ id: nid(), name: g.name, gewicht: g.gewicht, spalten: (g.spalten || []).map((sp) => ({ id: nid(), name: sp.name, gewicht: sp.gewicht })) }));
  function nbOf(f) {
    if (!f.nb) f.nb = { gruppen: nbStd(), werte: {}, zeugnis: {} };
    f.nb.werte = f.nb.werte || {}; f.nb.zeugnis = f.nb.zeugnis || {};
    return f.nb;
  }
  /** Note als Zahl: 1–6, mit Tendenz (2+ / 2-) oder Dezimal (2,5). null = leer, NaN = ungültig */
  function noteZahl(v) {
    const s = String(v ?? "").trim().replace(/\s+/g, "").replace(/[–−]/g, "-");
    if (!s) return null;
    let m = /^([1-6])([+-])?$/.exec(s);
    if (m) { const t = +((E.noten || {}).tendenz) || 0, n = +m[1] + (m[2] === "+" ? -t : m[2] === "-" ? t : 0); return n > 0.5 && n <= 6 ? n : NaN; }
    m = /^([1-6])[.,](\d+)$/.exec(s);
    if (m) { const n = parseFloat(m[1] + "." + m[2]); return n >= 1 && n <= 6 ? n : NaN; }
    return NaN;
  }
  /** Plausibel: Note 1–6 (mit Tendenz oder Dezimalzahl); mit text = true auch ein Wort wie „befreit“ (Zeugnis- und Kopfnote). Leer ist erlaubt. */
  const noteOk = (v, text) => { const s = String(v ?? "").trim(); return !s || !isNaN(noteZahl(s)) || (!!text && /^[a-zäöü]/i.test(s)); };
  const NOTE_WARN = "Keine gültige Note. Erlaubt sind 1 bis 6, auch mit Tendenz (2+, 3-) oder als Dezimalzahl (2,5)";
  /** Feld rot markieren und kurz warnen, solange die Eingabe nicht plausibel ist */
  function noteFeld(t, text) {
    const ok = noteOk(t.value, text);
    t.classList.toggle("bad", !ok);
    t.title = ok ? (t.dataset.tip || t.title.replace(/^Keine gültige Note.*$/, "")) : NOTE_WARN + (text ? " oder ein Wort wie „befreit“." : ".");
    let w = $("nWarn");
    if (!w) { w = document.createElement("div"); w.id = "nWarn"; document.body.appendChild(w); }
    if (ok || document.activeElement !== t) { w.hidden = true; return ok; }
    const r = t.getBoundingClientRect();
    w.textContent = "⚠ " + t.title; w.hidden = false;
    w.style.left = Math.max(8, Math.min(r.left + window.scrollX, window.scrollX + innerWidth - 340)) + "px"; w.style.top = (r.bottom + window.scrollY + 4) + "px";
    return ok;
  }
  document.addEventListener("focusout", () => { const w = $("nWarn"); if (w) w.hidden = true; });
  const gewZahl = (v) => { const n = parseFloat(String(v ?? "").replace(",", ".").replace("%", "")); return isNaN(n) || n < 0 ? 1 : n; };
  /** Durchschnitte: je Teilbereich (gewichtete Einzelnoten) und gesamt (gewichtete Teilbereiche; leere Teilbereiche zählen nicht) */
  function schnitt(f, st) {
    const nb = f.nb; if (!nb) return { gr: [], ges: null };
    const w = nb.werte[st.id] || {};
    let sg = 0, sw = 0;
    const gr = nb.gruppen.map((g) => {
      let a = 0, b = 0;
      for (const sp of g.spalten) { const n = noteZahl(w[sp.id]); if (n != null && !isNaN(n)) { const gw = gewZahl(sp.gewicht); a += gw * n; b += gw; } }
      const avg = b ? a / b : null, gg = gewZahl(g.gewicht);
      if (avg != null && gg > 0) { sg += gg * avg; sw += gg; }
      return avg;
    });
    return { gr, ges: sw ? sg / sw : null };
  }
  /** Gerundeter Durchschnitt; ab „grenze“ (Standard ,50) die schlechtere Note */
  function vorschlag(avg) {
    if (avg == null) return "";
    const g = parseFloat((E.noten || {}).grenze), n = Math.floor(avg + 1e-9), fr = avg - n;
    return String(Math.min(6, Math.max(1, fr >= (isNaN(g) ? 0.5 : g) - 1e-9 ? n + 1 : n)));
  }
  const zOverride = (f, st) => ((f.nb && f.nb.zeugnis) || {})[st.id] || "";
  const zeugnisNote = (f, st) => zOverride(f, st) || vorschlag(schnitt(f, st).ges);
  const fmtN = (n) => (n == null ? "" : n.toFixed(2).replace(".", ","));
  const notenOffen = (st) => (!notenKlasse() ? 0 : D.faecher.filter((f) => notenGilt(f, st) && !zeugnisNote(f, st)).length + kopfNamen().filter((n) => !kopfOf(st, n)).length);
  /** Notenbuch-Zeile übernehmen (CSV oder Excel). x = {n, v, f, tb, tbg, l, lg, note}; Struktur = ohne Namen. */
  function nbApply(d, x, person) {
    const f = d.faecher.find((y) => y.fach.toLowerCase() === String(x.f).toLowerCase());
    if (!f || !x.tb) return false;
    const nb = f.nb || (f.nb = { gruppen: [], werte: {}, zeugnis: {} });
    const lc = (a) => String(a).toLowerCase();
    let g = nb.gruppen.find((y) => lc(y.name) === lc(x.tb));
    if (!g) nb.gruppen.push((g = { id: nid(), name: x.tb, gewicht: 1, spalten: [] }));
    if (!x.n && !x.v && !x.l) { if (x.tbg !== "" && x.tbg != null) g.gewicht = gewZahl(x.tbg); return true; }
    if (!x.l) return false;
    let sp = g.spalten.find((y) => lc(y.name) === lc(x.l));
    if (!sp) g.spalten.push((sp = { id: nid(), name: x.l, gewicht: 1 }));
    if (!x.n && !x.v) { if (x.lg !== "" && x.lg != null) sp.gewicht = gewZahl(x.lg); return true; }
    const st = person(x); if (!st) return false;
    const w = (nb.werte[st.id] = nb.werte[st.id] || {});
    if (x.note === "" || x.note == null) delete w[sp.id]; else w[sp.id] = String(x.note);
    return true;
  }

  /** Benutzte nf-Nummern einer Person (über alle Fächer, Text-statt-Tabelle-Fächer ohne ihre Tabelle). */
  function nfUsed(st) {
    const used = {};
    for (const f of D.faecher) {
      if (!kompGilt(f, st)) continue;
      const tx = !!textOf(f, st), ber = bereiche(f);
      f.rows.forEach((r, k) => {
        if (tx && !isMedien(ber[k])) return;
        const n = nfNr(wertOf(f, st, k));
        if (n) (used[n] = used[n] || []).push(f.fach);
      });
    }
    return used;
  }
  function fachStatus(f, st) {
    if (!kompGilt(f, st)) return { na: true };
    const tx = !!textOf(f, st), ber = bereiche(f);
    let offen = 0, nfm = 0;
    f.rows.forEach((r, k) => {
      if (tx && !isMedien(ber[k])) return;
      const w = wertOf(f, st, k);
      if (!w) offen++;
      else if (nfNr(w) && !begrOf(st, nfNr(w))) nfm++;
    });
    return { tx, offen, nfm, fertig: !offen && !nfm };
  }
  function personStatus(st) {
    let offen = 0, nfm = 0, faecher = 0, fertig = 0;
    for (const f of D.faecher) { const s = fachStatus(f, st); if (s.na) continue; faecher++; offen += s.offen; nfm += s.nfm; if (s.fertig) fertig++; }
    const noten = notenOffen(st);
    if (typOf(st) !== "kompetenz") { faecher++; if (!noten) fertig++; }
    return { offen: offen + noten, nfm, faecher, fertig, noten };
  }
  function begrLines(st) {
    const used = nfUsed(st);
    return Object.keys(used).map(Number).sort((a, b) => a - b).filter((n) => begrOf(st, n)).map((n) => `${n}) ${begrOf(st, n).replace(/\s*-\/-\s*$/, "")}`);
  }
  function bemPruefung(st) {
    const used = nfUsed(st), fehlt = Object.keys(used).filter((n) => !begrOf(st, n));
    if (fehlt.length) return { level: "err", text: `nf ${fehlt.join(", ")} ohne Begründung` };
    const lines = begrLines(st), bem = st.zeugnisBem || "";
    const nf = lines.filter((l) => !bem.includes(l.slice(0, 40)));
    if (nf.length) return { level: "err", text: `Begründung ${nf.map((l) => l.split(")")[0] + ")").join(", ")} fehlt in der Zeugnisbemerkung` };
    return { level: "ok", text: "ok" };
  }

  // ------------------------------------------------------------------ Excel <-> Daten
  function dateiname() {
    const m = /^(\d{4})\/(\d{2})$/.exec(D.schuljahr || ""), sj = m ? `${m[1].slice(2)}_${m[2]}` : "";
    return `${(D.klasse || "Klasse").replace(/[\\/:*?"<>|\s]+/g, "_")}_${D.art === "Jahreszeugnis" ? "JZ" : "HJZ"}${sj ? "_" + sj : ""}.xlsx`;
  }
  async function toXlsx(fuerZeugnis) {
    const NFa = D.faecher.filter(benotet);
    const spec = D.faecher.map((f) => ({ fach: f.fach, rows: f.rows }));
    const studs = D.students.map((s) => ({ nachname: s.nachname, vorname: s.vorname, klasse: s.klasse || D.klasse, relEthik: s.relEthik, wahlfach: s.wahlfach, fehl: s.fehl, notiz: s.notiz, zeugnisBem: s.zeugnisBem }));
    // Begründung n steht im ersten Fach, in dem „nf n“ vorkommt (sonst im ersten Fach)
    const where = D.students.map((st) => {
      const w = {};
      D.faecher.forEach((f, j) => { if (!kompGilt(f, st)) return; (f.werte[st.id] || []).forEach((x) => { const n = nfNr(x); if (n && !(n in w)) w[n] = j; }); });
      for (const n of Object.keys(w)) { const q = begrQuelle(st, +n), j = q ? D.faecher.findIndex((f) => f.fach === q) : -1; if (j >= 0) w[n] = j; }
      return w;
    });
    return V.vorlageXlsx(JSZip, spec, {
      klasse: D.klasse, students: studs, plaetze: Math.max(32, studs.length),
      wert: (j, k, i) => (!fuerZeugnis || gilt(D.faecher[j], D.students[i]) ? wertOf(D.faecher[j], D.students[i], k) : ""),
      begr: (j, n, i) => { const t = begrOf(D.students[i], n); return t && (where[i][n] ?? 0) === j ? t : ""; },
      text: (j, i) => textOf(D.faecher[j], D.students[i]),
      bausteine: E.textbausteine,
      noten: {
        faecher: NFa.map((f) => f.fach),
        typ: () => typLabel(typOf()),
        kopf: notenKlasse() ? kopfNamen() : [],
        kopfnote: (n, i) => kopfOf(D.students[i], n),
        note: (name, i) => { const f = NFa.find((x) => x.fach === name), st = D.students[i]; return f && notenGilt(f, st) ? zeugnisNote(f, st) : ""; },
        schnitt: (name, i) => { const f = NFa.find((x) => x.fach === name), st = D.students[i]; const g = f && notenGilt(f, st) ? schnitt(f, st).ges : null; return g == null ? "" : g; },
      },
      notenbuch: notenbuchZeilen(),
    });
  }
  /** Notenbuch als Zeilen: Nachname, Vorname, Fach, Teilbereich, Gewicht Teilbereich, Leistung, Gewicht, Note (Aufbau = Zeilen ohne Namen) */
  function notenbuchZeilen() {
    const rows = [];
    for (const f of D.faecher) {
      if (!f.nb) continue;
      for (const g of f.nb.gruppen) {
        rows.push(["", "", f.fach, g.name, g.gewicht, "", "", ""]);
        for (const sp of g.spalten) rows.push(["", "", f.fach, g.name, "", sp.name, sp.gewicht, ""]);
      }
      for (const st of D.students) {
        const w = f.nb.werte[st.id] || {};
        for (const g of f.nb.gruppen) for (const sp of g.spalten) if (w[sp.id]) rows.push([st.nachname, st.vorname, f.fach, g.name, "", sp.name, "", w[sp.id]]);
      }
    }
    return rows;
  }
  function download(bytes, name, type) {
    const a = document.createElement("a");
    a.href = URL.createObjectURL(new Blob([bytes], { type }));
    a.download = name; document.body.appendChild(a); a.click(); a.remove();
  }
  function fromExcel(bytes, name) {
    const ex = C.parseExcel(XLSX, bytes);
    if (!ex.students.length) throw new Error((ex.messages.find((m) => m.level === "error") || {}).text || "Keine Schülerliste gefunden.");
    const set = V.defaultSettings(name);
    const spec = V.vorlageSpec(ex, set);
    const sheets = ex.sheets.filter((s) => s.comps.length);
    const d = leer();
    d.quelle = name;
    d.art = set.zeugnisart; d.schuljahr = set.schuljahr;
    d.klasse = (ex.students.find((s) => s.klasse) || {}).klasse || "";
    d.students = ex.students.map((s) => newStudent({ nachname: s.nachname, vorname: s.vorname, klasse: s.klasse, relEthik: s.relEthik, wahlfach: s.wahlfach,
      fehl: s.fehl.map((f) => ({ e: f.e ?? "", ue: f.ue ?? "", versp: f.versp ?? "" })), notiz: s.bemerkung || "", zeugnisBem: s.zeugnisBem || "" }));
    const raw2w = (v) => {
      const r = C.parseRating(v);
      if (r.kind === "value") return String(r.value);
      if (r.kind === "ng") return "ng";
      if (r.kind === "nf") { const n = r.footnote ? +(String(r.footnote).match(/\d+/) || [1])[0] : 1; return n > 1 && n <= NFMAX ? "nf " + n : "nf"; }
      return r.kind === "empty" ? "" : String(v).trim();
    };
    spec.forEach((sp, j) => {
      const sh = sheets[j];
      const f = { fach: sp.fach, rows: sp.rows.map((r) => ({ bereich: r.bereich || "", text: r.text })), werte: {}, texte: {} };
      ex.students.forEach((st, i) => {
        const ci = sh ? C.findStudentCol(sh, st) : -1;
        if (ci < 0) return;
        const id = d.students[i].id;
        f.werte[id] = sp.rows.map((r) => { const c = sh.comps.find((x) => x.text === r.text); return c ? raw2w(c.values[ci]) : ""; });
        if (sh.texte && sh.texte[ci]) f.texte[id] = sh.texte[ci];
        for (const [n, row] of Object.entries(sh.begr || {})) {
          const t = norm(row[ci] || "");
          if (t && !(d.begr[id] && d.begr[id][n])) { (d.begr[id] = d.begr[id] || {})[n] = t; ((d.begrQ = d.begrQ || {})[id] = d.begrQ[id] || {})[n] = f.fach; }
        }
      });
      d.faecher.push(f);
    });
    if (ex.notenFaecher) {
      // Blatt „Notenbuch“ (Einzelnoten) und „Noten“ (Zeugnisart, Zeugnisnoten)
      const wb = XLSX.read(bytes, { type: "array" });
      const nbName = wb.SheetNames.find((n) => /^notenbuch$/i.test(norm(n)));
      for (const fa of ex.notenFaecher) if (!d.faecher.some((y) => y.fach.toLowerCase() === fa.toLowerCase())) d.faecher.push({ fach: fa, rows: [], werte: {}, texte: {} });
      const kid = (x) => d.students.find((s) => s.nachname.toLowerCase() === x.n.toLowerCase() && s.vorname.toLowerCase() === x.v.toLowerCase()) || null;
      if (nbName) {
        const aoa = XLSX.utils.sheet_to_json(wb.Sheets[nbName], { header: 1, defval: "", raw: true });
        for (const r of aoa.slice(1)) {
          const c = (i) => (r[i] == null ? "" : typeof r[i] === "number" ? r[i] : norm(r[i]));
          nbApply(d, { n: String(c(0)), v: String(c(1)), f: String(c(2)), tb: String(c(3)), tbg: c(4), l: String(c(5)), lg: c(6), note: String(c(7)) }, kid);
        }
      }
      const lc = ex.notenFaecher.map((x) => x.toLowerCase());
      for (const f of d.faecher) { const b = lc.includes(f.fach.toLowerCase()); if (b !== !isSoz(f)) f.benotet = b; }
      d.bewertung = ex.students.some((s) => s.zeugnisTyp && s.zeugnisTyp !== "kompetenz") ? "noten" : "kompetenz";
      if (ex.kopfnotenNamen && ex.kopfnotenNamen.length) d.kopfnoten = ex.kopfnotenNamen.slice();
      ex.students.forEach((s, i) => {
        const st = d.students[i];
        for (const k of s.kopfnoten || []) (st.kopf = st.kopf || {})[k.fach] = String(k.note);
        for (const n of s.noten || []) {
          const f = d.faecher.find((y) => y.fach.toLowerCase() === n.fach.toLowerCase());
          if (f && String(n.note) !== vorschlag(schnitt(f, st).ges)) { const nb = f.nb || (f.nb = { gruppen: [], werte: {}, zeugnis: {} }); nb.zeugnis[st.id] = String(n.note); }
        }
      });
    }
    return { d, warn: ex.messages.filter((m) => m.level !== "info") };
  }

  // ------------------------------------------------------------------ CSV
  function csvParse(text) {
    text = text.replace(/^﻿/, "");
    const first = text.split(/\r?\n/)[0] || "";
    const sep = [";", "\t", ","].map((s) => [s, first.split(s).length]).sort((a, b) => b[1] - a[1])[0][0];
    const rows = []; let row = [], cur = "", q = false;
    for (let i = 0; i < text.length; i++) {
      const ch = text[i];
      if (q) { if (ch === '"') { if (text[i + 1] === '"') { cur += '"'; i++; } else q = false; } else cur += ch; }
      else if (ch === '"') q = true;
      else if (ch === sep) { row.push(cur); cur = ""; }
      else if (ch === "\n" || ch === "\r") { if (ch === "\r" && text[i + 1] === "\n") i++; row.push(cur); rows.push(row); row = []; cur = ""; }
      else cur += ch;
    }
    if (cur || row.length) { row.push(cur); rows.push(row); }
    return rows.filter((r) => r.some((x) => x.trim()));
  }
  const csvCell = (v) => { const s = String(v ?? ""); return /[;"\n\r]/.test(s) ? `"${s.replace(/"/g, '""')}"` : s; };
  const csvOut = (rows) => "﻿" + rows.map((r) => r.map(csvCell).join(";")).join("\r\n") + "\r\n";
  const KOPF = ["Nr", "Klasse", "Name", "Vorname", "Rel/Ethik", "Wahlfach", "e (Halbjahr)", "ue (Halbjahr)", "versp. (Halbjahr)", "e (Jahr)", "ue (Jahr)", "versp. (Jahr)", "Notiz (intern)"];
  function schuelerCsv() {
    return csvOut([KOPF, ...D.students.map((s, i) => [i + 1, s.klasse || D.klasse, s.nachname, s.vorname, s.relEthik, s.wahlfach, s.fehl[0].e, s.fehl[0].ue, s.fehl[0].versp, s.fehl[1].e, s.fehl[1].ue, s.fehl[1].versp, s.notiz])]);
  }
  function schuelerAusCsv(text) {
    const rows = csvParse(text);
    if (!rows.length) throw new Error("Die Datei ist leer.");
    const h = rows[0].map((x) => norm(x).toLowerCase());
    const col = (re, from = 0) => h.findIndex((x, i) => i >= from && re.test(x));
    let cN = col(/^(nach)?name$/), cV = col(/^vorname/);
    const kopf = cN >= 0 && cV >= 0;
    if (!kopf) { cN = 0; cV = 1; }
    const cK = kopf ? col(/^kl(\.|asse)?$/) : -1, cR = kopf ? col(/rel|ethik/) : -1, cW = kopf ? col(/wahl/) : -1, cNo = kopf ? col(/notiz|bemerk/) : -1;
    const eC = kopf ? h.map((x, i) => (/^e( |$|\()/.test(x) ? i : -1)).filter((i) => i >= 0) : [];
    const uC = kopf ? h.map((x, i) => (/^ue( |$|\()/.test(x) ? i : -1)).filter((i) => i >= 0) : [];
    const vC = kopf ? h.map((x, i) => (/^versp/.test(x) ? i : -1)).filter((i) => i >= 0) : [];
    let neu = 0, akt = 0;
    const key = (n, v) => norm(n).toLowerCase() + "|" + norm(v).toLowerCase();
    for (const r of rows.slice(kopf ? 1 : 0)) {
      const n = norm(r[cN]), v = norm(r[cV]);
      if (!n && !v) continue;
      let st = D.students.find((s) => key(s.nachname, s.vorname) === key(n, v));
      if (!st) { st = newStudent({ nachname: n, vorname: v }); D.students.push(st); neu++; } else akt++;
      const g = (c) => (c >= 0 ? norm(r[c]) : null);
      if (g(cK) !== null) st.klasse = g(cK);
      if (g(cR) !== null) st.relEthik = g(cR);
      if (g(cW) !== null) st.wahlfach = g(cW);
      if (g(cNo) !== null) st.notiz = g(cNo);
      [0, 1].forEach((b) => { if (eC[b] != null) st.fehl[b].e = g(eC[b]); if (uC[b] != null) st.fehl[b].ue = g(uC[b]); if (vC[b] != null) st.fehl[b].versp = g(vC[b]); });
    }
    if (!D.klasse) D.klasse = (D.students.find((s) => s.klasse) || {}).klasse || "";
    return { neu, akt };
  }
  function kompCsv() {
    const rows = [["Fach", "Bereich (Überschrift im Zeugnis)", "Kompetenz"]];
    for (const f of D.faecher) f.rows.forEach((r) => rows.push([f.fach, r.bereich, r.text]));
    return csvOut(rows);
  }
  function kompAusCsv(text) {
    const rows = csvParse(text);
    const h = (rows[0] || []).map((x) => norm(x).toLowerCase());
    const start = h[0] === "fach" ? 1 : 0;
    const neu = [];
    for (const r of rows.slice(start)) {
      const fach = norm(r[0]), text = norm(r[2]);
      if (!fach || !text) continue;
      let f = neu.find((x) => x.fach === fach);
      if (!f) neu.push((f = { fach, rows: [] }));
      f.rows.push({ bereich: norm(r[1]), text });
    }
    if (!neu.length) throw new Error("Keine Zeilen mit Fach und Kompetenz gefunden.");
    // Bewertungen gleicher Texte (im gleichen Fach) bleiben erhalten
    D.faecher = neu.map((nf) => {
      const alt = D.faecher.find((f) => f.fach === nf.fach);
      const f = { fach: nf.fach, rows: nf.rows, werte: {}, texte: alt ? alt.texte || {} : {} };
      if (alt && alt.nb) f.nb = alt.nb;
      if (alt && alt.benotet != null) f.benotet = alt.benotet;
      if (alt) for (const st of D.students) f.werte[st.id] = nf.rows.map((r) => { const k = alt.rows.findIndex((x) => x.text === r.text); return k >= 0 ? wertOf(alt, st, k) : ""; });
      return f;
    });
    return neu.length;
  }

  // ------------------------------------------------------------------ Klassendaten-CSV (alles in einer Datei, eine Zeile pro Angabe)
  // Spalten: Name; Vorname; Fach; Nr; Bereich; Kompetenz; Wert
  //  Fach „Klasse“: Kompetenz = Klasse | Zeugnisart | Schuljahr
  //  Fach „Stammdaten“: Kompetenz = Klasse | Rel/Ethik | Wahlfach | e/ue/versp. (Halbjahr|Jahr) | Notiz (intern)
  //  Fach „nf-Begründung“: Nr = Nummer, Bereich = Fach, in dem sie angelegt wurde, Wert = Text;  Fach „Zeugnisbemerkung“: Wert = Text
  //  sonst Fachname: Nr = Zeile im Fach, Bereich, Kompetenz, Wert (0–8, ng, nf, nf 2 …); Nr „Text“ = Text statt Tabelle
  const STAMM = [["Klasse", (s) => s.klasse, (s, v) => (s.klasse = v)], ["Rel/Ethik", (s) => s.relEthik, (s, v) => (s.relEthik = v)], ["Wahlfach", (s) => s.wahlfach, (s, v) => (s.wahlfach = v)],
    ...[0, 1].flatMap((b) => ["e", "ue", "versp"].map((k) => [`${k === "versp" ? "versp." : k} (${b ? "Jahr" : "Halbjahr"})`, (s) => s.fehl[b][k], (s, v) => (s.fehl[b][k] = v === "" || isNaN(+v) ? v : +v)])),
    ["Notiz (intern)", (s) => s.notiz, (s, v) => (s.notiz = v)]];
  function datenCsv() {
    const rows = [["Name", "Vorname", "Fach", "Nr", "Bereich", "Kompetenz", "Wert"]];
    rows.push(["", "", "Klasse", "", "", "Klasse", D.klasse], ["", "", "Klasse", "", "", "Zeugnisart", D.art], ["", "", "Klasse", "", "", "Schuljahr", D.schuljahr],
      ["", "", "Klasse", "", "", "Bewertung", typLabel(typOf())]);
    if (notenKlasse()) rows.push(["", "", "Klasse", "", "", "Kopfnoten", kopfNamen().join(", ")]);
    for (const st of D.students) {
      const p = [st.nachname, st.vorname];
      for (const [lab, get] of STAMM) { const v = get(st); if (v !== "" && v != null) rows.push([...p, "Stammdaten", "", "", lab, v]); }
      for (const g of auswahlListen()) if (g.id !== "relEthik" && g.id !== "wahlfach" && wahlOf(st, g.id)) rows.push([...p, "Stammdaten", "", "", "Auswahl: " + g.name, wahlOf(st, g.id)]);
      for (const f of D.faecher) {
        const ber = bereiche(f);
        f.rows.forEach((r, k) => { const w = wertOf(f, st, k); if (w) rows.push([...p, f.fach, k + 1, ber[k], r.text, w]); });
        if (textOf(f, st)) rows.push([...p, f.fach, "Text", "", "Text statt Tabelle", textOf(f, st)]);
        if (f.nb) {
          const w = f.nb.werte[st.id] || {};
          for (const g of f.nb.gruppen) for (const sp of g.spalten) if (w[sp.id]) rows.push([...p, f.fach, "Note", g.name, sp.name, w[sp.id]]);
          if (zOverride(f, st)) rows.push([...p, f.fach, "Zeugnisnote", "", "", zOverride(f, st)]);
        }
      }
      for (const [n, t] of Object.entries(st.kopf || {})) if (t) rows.push([...p, "Kopfnote", "", "", n, t]);
      for (const [n, t] of Object.entries(D.begr[st.id] || {})) if (t) rows.push([...p, "nf-Begründung", n, begrQuelle(st, +n) || "", "", t]);
      if (st.zeugnisBem) rows.push([...p, "Zeugnisbemerkung", "", "", "", st.zeugnisBem]);
    }
    // Fächer ohne jede Bewertung trotzdem mit Aufbau (ohne Name), damit eine neue Klasse vollständig entsteht
    for (const f of D.faecher) { const ber = bereiche(f); f.rows.forEach((r, k) => rows.push(["", "", f.fach, k + 1, ber[k], r.text, ""])); }
    // Notenbuch-Aufbau: Teilbereiche (Wert = Gewicht) und Leistungen (Wert = Gewicht); „Benotet“ = Fach im Notenzeugnis
    for (const f of D.faecher) {
      if (f.benotet != null) rows.push(["", "", f.fach, "Benotet", "", "", f.benotet ? "ja" : "nein"]);
      if (f.nb) for (const g of f.nb.gruppen) {
        rows.push(["", "", f.fach, "Teilbereich", g.name, "", g.gewicht]);
        for (const sp of g.spalten) rows.push(["", "", f.fach, "Leistung", g.name, sp.name, sp.gewicht]);
      }
    }
    return csvOut(rows);
  }
  /** Klassendaten-CSV übernehmen. neu = true: neue Klasse nur aus der CSV aufbauen. */
  function datenAusCsv(text, neu) {
    const rows = csvParse(text);
    const h = (rows[0] || []).map((x) => norm(x).toLowerCase());
    const ix = (re, d) => { const i = h.findIndex((x) => re.test(x)); return i >= 0 ? i : d; };
    const cN = ix(/^(nach)?name$/, 0), cV = ix(/^vorname/, 1), cF = ix(/^fach$/, 2), cNr = ix(/^nr/, 3), cB = ix(/^bereich/, 4), cK = ix(/^kompetenz|^feld/, 5), cW = ix(/^wert/, 6);
    if (h[cF] !== "fach") throw new Error("Keine Klassendaten-CSV (Spalte „Fach“ fehlt).");
    const data = rows.slice(1).map((r) => ({ n: norm(r[cN]), v: norm(r[cV]), f: norm(r[cF]), nr: norm(r[cNr]), b: norm(r[cB]), k: norm(r[cK]), w: String(r[cW] ?? "").replace(/\r\n?/g, "\n").trim() }));
    if (neu) D = leer();
    const SPEZ = /^(klasse|stammdaten|nf-begründung|zeugnisbemerkung|kopfnote)$/i;
    // Fächer und Kompetenzen (Reihenfolge wie in der Datei, Zeilen nach Nr)
    const fz = new Map();
    // Reihenfolge der Fächer: zuerst aus den Aufbau-Zeilen (ohne Namen), dann aus den übrigen
    for (const x of [...data.filter((y) => !y.n && !y.v), ...data.filter((y) => y.n || y.v)]) if (!SPEZ.test(x.f) && x.k && x.nr !== "Text" && /^\d+$/.test(x.nr)) {
      if (!fz.has(x.f)) fz.set(x.f, new Map());
      const m = fz.get(x.f); if (!m.has(+x.nr)) m.set(+x.nr, { bereich: x.b, text: x.k });
    }
    let neueF = 0;
    for (const [fach, m] of fz) {
      let f = D.faecher.find((y) => y.fach.toLowerCase() === fach.toLowerCase());
      if (!f) {
        const rs = [...m.entries()].sort((a, b) => a[0] - b[0]).map((e) => e[1]);
        let last = null;
        f = { fach, rows: rs.map((r) => { const b = r.bereich && r.bereich !== last ? r.bereich : ""; last = r.bereich || last; return { bereich: b, text: r.text }; }), werte: {}, texte: {} };
        D.faecher.push(f); neueF++;
      }
    }
    const key = (n, v) => n.toLowerCase() + "|" + v.toLowerCase();
    const person = (x) => {
      if (!x.n && !x.v) return null;
      let st = D.students.find((s) => key(s.nachname, s.vorname) === key(x.n, x.v));
      if (!st) { st = newStudent({ nachname: x.n, vorname: x.v }); D.students.push(st); }
      return st;
    };
    // Fächer nur mit Noten (ohne Kompetenzen) anlegen
    for (const x of data) if (!SPEZ.test(x.f) && x.f && /^(teilbereich|leistung|note|zeugnisnote|benotet)$/i.test(x.nr) && !D.faecher.some((y) => y.fach.toLowerCase() === x.f.toLowerCase())) { D.faecher.push({ fach: x.f, rows: [], werte: {}, texte: {} }); neueF++; }
    // Notenbuch-Aufbau zuerst (Zeilen ohne Namen)
    for (const x of data) {
      if (x.n || x.v) continue;
      if (/^benotet$/i.test(x.nr)) { const f = D.faecher.find((y) => y.fach.toLowerCase() === x.f.toLowerCase()); if (f) f.benotet = /^(ja|j|1|x|true)$/i.test(x.w); }
      else if (/^teilbereich$/i.test(x.nr)) nbApply(D, { f: x.f, tb: x.b, tbg: x.w }, person);
      else if (/^leistung$/i.test(x.nr)) nbApply(D, { f: x.f, tb: x.b, l: x.k, lg: x.w }, person);
    }
    let n = 0, skip = 0;
    for (const x of data) {
      if (/^klasse$/i.test(x.f) && !x.n) { if (/^klasse/i.test(x.k)) D.klasse = x.w; else if (/^zeugnisart/i.test(x.k)) D.art = ART.includes(x.w) ? x.w : D.art; else if (/^schuljahr/i.test(x.k)) D.schuljahr = x.w; else if (/^bewertung/i.test(x.k)) D.bewertung = /^not/i.test(x.w) ? "noten" : "kompetenz"; else if (/^kopfnoten/i.test(x.k)) D.kopfnoten = x.w.split(/[,;]/).map(norm).filter(Boolean); continue; }
      const st = person(x); if (!st) continue;
      if (/^stammdaten$/i.test(x.f)) { const d = STAMM.find((s) => s[0].toLowerCase() === x.k.toLowerCase()); if (d) { d[2](st, x.w); n++; } else { const g = auswahlListen().find((y) => "auswahl: " + y.name.toLowerCase() === x.k.toLowerCase()); if (g) { setWahl(st, g.id, x.w); n++; } else skip++; } continue; }
      if (/^nf-begründung$/i.test(x.f)) { if (+x.nr >= 1 && +x.nr <= NFMAX) { setBegr(st, +x.nr, x.w); if (x.b && x.w) ((D.begrQ = D.begrQ || {})[st.id] = D.begrQ[st.id] || {})[+x.nr] = x.b; n++; } else skip++; continue; }
      if (/^zeugnisbemerkung$/i.test(x.f)) { st.zeugnisBem = x.w; n++; continue; }
      if (/^kopfnote$/i.test(x.f)) { setKopf(st, x.k, x.w); n++; continue; }
      if (/^note$/i.test(x.nr)) { if (nbApply(D, { n: x.n, v: x.v, f: x.f, tb: x.b, l: x.k, note: x.w }, person)) n++; else skip++; continue; }
      const f = D.faecher.find((y) => y.fach.toLowerCase() === x.f.toLowerCase());
      if (!f) { skip++; continue; }
      if (/^zeugnisnote$/i.test(x.nr)) { const nb = f.nb || (f.nb = { gruppen: [], werte: {}, zeugnis: {} }); if (x.w) nb.zeugnis[st.id] = x.w; else delete nb.zeugnis[st.id]; n++; continue; }
      if (x.nr === "Text" || /^text statt tabelle/i.test(x.k)) { setText(f, st, x.w); n++; continue; }
      let k = f.rows.findIndex((r) => r.text === x.k);
      if (k < 0 && /^\d+$/.test(x.nr) && +x.nr <= f.rows.length) k = +x.nr - 1;
      if (k < 0) { skip++; continue; }
      const w = normWert(x.w); setWert(f, st, k, w === null ? x.w : w); n++;
    }
    if (!D.klasse) D.klasse = (D.students.find((s) => s.klasse) || {}).klasse || "";
    return { n, skip, neueF, personen: D.students.length };
  }
  async function readText(file) {
    const buf = new Uint8Array(await file.arrayBuffer());
    let text = new TextDecoder("utf-8").decode(buf);
    if (text.includes("\uFFFD")) text = new TextDecoder("windows-1252").decode(buf);
    return text;
  }

  // ------------------------------------------------------------------ Einstellungen (Tab + JSON)
  function renderVTab() {
    $("eVTab").innerHTML = `<thead><tr><th>Bezeichnung</th><th>Fächer</th><th>Kompetenzen</th><th></th></tr></thead><tbody>` + E.vorlagen.map((v, i) => `<tr data-i="${i}">
      <td><input data-vlab value="${esc(v.label)}" style="width:100%;font:inherit;padding:4px;border:1px solid var(--line);border-radius:6px"></td>
      <td>${v.faecher.map((f) => esc(f.fach)).join(", ")}</td><td>${v.faecher.reduce((a, f) => a + f.rows.length, 0)}</td>
      <td style="white-space:nowrap"><button class="btn" data-vcsv>CSV</button> <button class="btn" data-vdel>Löschen</button></td></tr>`).join("") + "</tbody>";  }
  function renderEinst() {
    const s = window.ZG.getSettings(), d = V.defaultSettings("");
    $("eSchule").value = s.schule || d.schule; $("eUnter").value = s.untertitel || d.untertitel; $("eOrt").value = s.ort || d.ort;
    const im = window.ZG.getImages(), A = window.ZEUGNIS_ASSETS;
    $("eBilder").innerHTML = [["wappen", "Wappen"], ["logo", "Logo"]].map(([k, l]) => `<div style="text-align:center"><img src="${A[k]}" style="height:70px;display:block;margin:0 auto 4px"><label class="file btn">${l} ändern …<input type="file" accept="image/*" data-img="${k}"></label>${im[k] ? ` <button class="btn" data-std="${k}">Standard</button>` : ""}</div>`).join("");
    $("eBaust").value = (E.textbausteine || []).join("\n");
    $("eListen").innerHTML = auswahlListen().map((g) => `<b>${esc(g.name)}</b>`).join(", ") + ". Listen anlegen, umbenennen und Fächer zuordnen: im Admin-Bereich unten.";
    $("eKopf").value = kopfNamen().join(", ");
    $("eTend").value = String((E.noten || {}).tendenz ?? 0.25).replace(".", ","); $("eGrenze").value = String((E.noten || {}).grenze ?? 0.5).replace(".", ",");
    renderVTab();
    renderAdmin();
  }
  const setSchule = () => { const s = window.ZG.getSettings(); window.ZG.setSettings(Object.assign(s, { schule: $("eSchule").value.trim(), untertitel: $("eUnter").value.trim(), ort: $("eOrt").value.trim() })); dirtyZeug = true; };
  for (const id of ["eSchule", "eUnter", "eOrt"]) $(id).addEventListener("change", setSchule);
  $("eBaust").addEventListener("change", () => { E.textbausteine = $("eBaust").value.split("\n").map(norm).filter(Boolean); eSave(); });
  const num = (v, d) => { const n = parseFloat(String(v).replace(",", ".")); return isNaN(n) ? d : n; };
  $("eTend").addEventListener("change", () => { E.noten = Object.assign({}, E.noten, { tendenz: Math.min(0.5, Math.max(0, num($("eTend").value, 0.25))) }); eSave(); renderEinst(); dirtyZeug = true; });
  $("eGrenze").addEventListener("change", () => { E.noten = Object.assign({}, E.noten, { grenze: Math.min(0.99, Math.max(0.01, num($("eGrenze").value, 0.5))) }); eSave(); renderEinst(); dirtyZeug = true; });
  $("eKopf").addEventListener("change", () => {
    const neu = $("eKopf").value.split(/[,;]/).map(norm).filter(Boolean); if (!neu.length) { renderEinst(); return; }
    const alt = kopfNamen().slice();
    E.noten = Object.assign({}, E.noten, { kopf: neu }); eSave();
    if (D && notenKlasse()) { // Noten bleiben in derselben Reihenfolge erhalten
      for (const st of D.students) { const k = {}; neu.forEach((n, i) => { const v = kopfOf(st, alt[i] || n); if (v) k[n] = v; }); st.kopf = k; }
      D.kopfnoten = neu; save();
    }
    renderEinst();
  });
  $("eBilder").addEventListener("change", async (e) => {
    const k = e.target.dataset.img, f = e.target.files && e.target.files[0]; if (!k || !f) return;
    const url = await new Promise((r) => { const fr = new FileReader(); fr.onload = () => r(fr.result); fr.readAsDataURL(f); });
    await window.ZG.setImage(k, url); renderEinst();
  });
  $("eBilder").addEventListener("click", async (e) => { const k = e.target.dataset.std; if (k) { await window.ZG.setImage(k, null); renderEinst(); } });
  $("eVTab").addEventListener("change", (e) => { if (e.target.dataset.vlab == null) return; E.vorlagen[+e.target.closest("tr").dataset.i].label = e.target.value.trim(); eSave(); });
  $("eVTab").addEventListener("click", (e) => {
    const tr = e.target.closest("tr"); if (!tr || tr.dataset.i == null) return;
    const v = E.vorlagen[+tr.dataset.i];
    if (e.target.dataset.vdel != null && confirm(`Vorlage „${v.label}“ löschen?`)) { E.vorlagen.splice(+tr.dataset.i, 1); eSave(); renderEinst(); }
    if (e.target.dataset.vcsv != null) {
      const rows = [["Fach", "Bereich (Überschrift im Zeugnis)", "Kompetenz"]];
      for (const f of v.faecher) f.rows.forEach((r) => rows.push([f.fach, r.bereich, r.text]));
      download(new TextEncoder().encode(csvOut(rows)), `Vorlage_${v.label.replace(/[^\wäöüÄÖÜß-]+/g, "_").slice(0, 40)}.csv`, "text/csv;charset=utf-8");
    }
  });
  // ------------------------------------------------------------------ Admin: Fächer und Kompetenzen
  const AD = { ziel: "", fach: 0, frei: false };
  const adKlasse = () => AD.ziel === "klasse" && !!D;
  function adListe() {
    if (AD.ziel === "klasse" && D) return D.faecher;
    const v = E.vorlagen.find((x) => x.id === AD.ziel);
    return v ? v.faecher : null;
  }
  function adGeaendert() {
    if (adKlasse()) { save(); } else { eSave(); renderVTab(); }
  }
  /** Anzahl Bewertungen einer Kompetenzzeile (nur aktuelle Klasse) */
  const adZeileWerte = (f, k) => (adKlasse() ? D.students.filter((st) => { const v = ((f.werte || {})[st.id] || [])[k]; return v != null && v !== ""; }).length : 0);
  function adFachWerte(f) {
    if (!adKlasse()) return 0;
    let n = 0;
    for (const st of D.students) {
      n += ((f.werte || {})[st.id] || []).filter((v) => v != null && v !== "").length;
      if ((f.texte || {})[st.id]) n++;
      if (f.nb && f.nb.werte && f.nb.werte[st.id]) n += Object.values(f.nb.werte[st.id]).filter((v) => v !== "" && v != null).length;
      if (f.nb && f.nb.zeugnis && f.nb.zeugnis[st.id]) n++;
    }
    return n;
  }
  /** Bewertungen der Klasse mitführen: fn(arr) verändert das Werte-Array jeder Person wie die Zeilen */
  function adWerte(f, fn) {
    if (!adKlasse()) return;
    f.werte = f.werte || {};
    for (const st of D.students) { const a = f.werte[st.id] || []; while (a.length < f.rows.length) a.push(""); fn(a); f.werte[st.id] = a; }
  }
  /** Bereich jeder Zeile ausschreiben bzw. wieder auf „nur bei neuem Bereich“ verdichten (Zeilen behalten beim Verschieben ihren Bereich) */
  const adEff = (rows) => { let b = ""; return rows.map((r) => (b = r.bereich || b)); };
  const adSetEff = (rows, eff) => rows.forEach((r, i) => { r.bereich = i === 0 || eff[i] !== eff[i - 1] ? eff[i] : ""; });
  /** Notenaufbau eines Fachs im Admin-Bereich (Klasse: mit Noten; Vorlage: nur Aufbau) */
  const adNb = (f) => (adKlasse() ? nbOf(f) : (f.nb = f.nb && f.nb.gruppen ? f.nb : { gruppen: nbStd() }));
  const adNbWerte = (f, ids) => (adKlasse() && f.nb ? Object.values(f.nb.werte || {}).reduce((a, w) => a + ids.filter((id) => w[id] !== undefined && w[id] !== "").length, 0) : 0);
  const adKurz = (g) => { const n = g.spalten.length ? g.spalten[g.spalten.length - 1].name.replace(/\s*\d+\s*$/, "") : ""; return n || g.name; };
  const zahlTxt = (x) => String(x).replace(".", ",");
  function adNotenHtml(f, dis) {
    const nb = adNb(f), sum = nb.gruppen.reduce((a, g) => a + (+g.gewicht || 0), 0) || 1;
    const zeilen = nb.gruppen.map((g, gi) => `<tr data-gi="${gi}"><td><input data-ngn="${gi}" value="${esc(g.name)}"${dis}></td>
        <td><input data-nga="${gi}" type="number" min="0" max="30" value="${g.spalten.length}" style="width:60px"${dis}></td>
        <td><input data-ngw="${gi}" value="${esc(zahlTxt(g.gewicht))}" style="width:60px"${dis}> <span class="adw">${Math.round((100 * (+g.gewicht || 0)) / sum)} %</span></td>
        <td class="adsp">${g.spalten.map((sp, si) => `<span class="adspi"><input data-nsn="${gi}|${si}" value="${esc(sp.name)}"${dis}><input data-nsw="${gi}|${si}" value="${esc(zahlTxt(sp.gewicht))}" title="Gewicht dieser Note im Teilbereich"${dis}></span>`).join("")}</td>
        <td class="adk"><button class="mini" data-ngu="${gi}"${gi === 0 ? " disabled" : dis}>▲</button><button class="mini" data-ngd="${gi}"${gi === nb.gruppen.length - 1 ? " disabled" : dis}>▼</button><button class="mini" data-ngx="${gi}" title="Leistungsart löschen"${dis}>🗑</button></td></tr>`).join("");
    return `<h3 style="margin:14px 0 4px">Noten (für Notenklassen)</h3>
      <div class="brow"><label class="chk"><input type="checkbox" id="adBen"${benotet(f) ? " checked" : ""}${dis}> Fach erscheint im Notenzeugnis</label></div>
      <table class="bm"><thead><tr><th style="width:150px">Leistungsart</th><th style="width:70px">Anzahl</th><th style="width:120px">Gewicht im Fach</th><th>Einzelnoten (Name und Gewicht)</th><th></th></tr></thead>
      <tbody>${zeilen || `<tr><td colspan="5" class="adw">Noch keine Leistungsarten.</td></tr>`}</tbody></table>
      <div class="brow" style="margin-top:6px"><button class="btn" id="adNgNeu"${dis}>+ Leistungsart</button><button class="btn" id="adNgStd"${dis}>Standard einsetzen</button><span style="flex:1"></span>
        <button class="btn" id="adNgAlle"${dis} title="Diesen Notenaufbau in alle anderen benoteten Fächer übernehmen">Auf alle Fächer übertragen</button></div>
      <div class="bnote">Beispiel: Klassenarbeiten, Anzahl 2, Gewicht 2 · Tests, Anzahl 2, Gewicht 1 · mündlich, Anzahl 2, Gewicht 1. Der Durchschnitt jeder Leistungsart zählt mit ihrem Gewicht. Leere Leistungsarten zählen nicht. Lehrkräfte tragen im Reiter „Noten“ nur noch die Einzelnoten ein.</div>
      <h3 style="margin:14px 0 4px">Kompetenzen</h3>`;
  }
  /** Anzahl der Einzelnoten einer Leistungsart ändern; vorhandene Noten bleiben */
  function adAnzahl(f, g, n) {
    n = Math.max(0, Math.min(30, Math.round(n) || 0));
    if (n < g.spalten.length) {
      const weg = g.spalten.slice(n), k = adNbWerte(f, weg.map((x) => x.id));
      if (k && !confirm(`${weg.length} Einzelnote${weg.length === 1 ? "" : "n"} bei „${g.name}“ entfernen? ${k} eingetragene Note${k === 1 ? " geht" : "n gehen"} verloren.`)) return false;
      g.spalten.splice(n);
    }
    const kurz = adKurz(g), gw = g.spalten.length ? g.spalten[g.spalten.length - 1].gewicht : 1;
    while (g.spalten.length < n) g.spalten.push({ id: nid(), name: `${kurz} ${g.spalten.length + 1}`, gewicht: gw });
    return true;
  }
  function adNeueListe() {
    const n = norm(prompt("Name der neuen Auswahlliste (z. B. 2. Fremdsprache, Wahlpflichtfach):") || ""); if (!n) return "";
    const da = auswahlListen().find((x) => x.name.toLowerCase() === n.toLowerCase()); if (da) return da.id;
    const id = "l" + Date.now().toString(36);
    E.listen.gruppen = [...auswahlListen(), { id, name: n }]; eSave();
    return id;
  }
  function renderAdmin() {
    if (!$("adBody")) return;
    const ziele = (D ? [["klasse", `Aktuelle Klasse${D.klasse ? " " + D.klasse : ""}`]] : []).concat(E.vorlagen.map((v) => [v.id, "Vorlage: " + v.label]));
    if (!ziele.some(([id]) => id === AD.ziel)) { AD.ziel = ziele.length ? ziele[0][0] : ""; AD.fach = 0; }
    $("adZiel").innerHTML = ziele.map(([id, l]) => `<option value="${esc(id)}"${id === AD.ziel ? " selected" : ""}>${esc(l)}</option>`).join("");
    $("adLock").textContent = AD.frei ? "🔓 Bearbeiten sperren" : "🔒 Bearbeiten freischalten";
    const L = adListe(), dis = AD.frei ? "" : " disabled";
    $("adBody").classList.toggle("zu", !AD.frei);
    if (!L) { $("adBody").innerHTML = `<div class="bnote">Keine Klasse geöffnet und keine Vorlage vorhanden.</div>`; return; }
    AD.fach = Math.max(0, Math.min(AD.fach, L.length - 1));
    const fl = L.map((f, j) => `<div class="adfi${j === AD.fach ? " on" : ""}" data-adf="${j}"><span title="${esc(f.fach)}">${esc(f.fach)} <small>(${f.rows.length})</small></span>
      <button class="mini" data-adfu="${j}" title="nach oben"${j === 0 ? " disabled" : dis}>▲</button><button class="mini" data-adfd="${j}" title="nach unten"${j === L.length - 1 ? " disabled" : dis}>▼</button></div>`).join("");
    const f = L[AD.fach];
    let rechts = "";
    if (f) {
      let bereich = "";
      const zeilen = f.rows.map((r, k) => {
        const geerbt = bereich; if (r.bereich) bereich = r.bereich;
        const n = adZeileWerte(f, k);
        return `<tr data-k="${k}"${r.bereich ? ' class="neub"' : ""}><td style="width:28%"><input data-adb="${k}" value="${esc(r.bereich || "")}" placeholder="${esc(geerbt ? "wie oben: " + geerbt : "keine Überschrift")}"${dis}></td>
          <td><textarea data-adt="${k}" rows="1"${dis}>${esc(r.text)}</textarea>${n ? `<div class="adw">${n} Bewertung${n === 1 ? "" : "en"}</div>` : ""}</td>
          <td class="adk"><button class="mini" data-adu="${k}" title="nach oben"${k === 0 ? " disabled" : dis}>▲</button><button class="mini" data-add="${k}" title="nach unten"${k === f.rows.length - 1 ? " disabled" : dis}>▼</button>
          <button class="mini" data-adi="${k}" title="neue Kompetenz darunter einfügen"${dis}>＋</button><button class="mini" data-adx="${k}" title="Kompetenz löschen"${dis}>🗑</button></td></tr>`;
      }).join("");
      const li = listeVon(f);
      rechts = `<div class="brow" style="margin-bottom:6px"><label style="flex:1">Fachname <input id="adName" value="${esc(f.fach)}"${dis}></label>
          <label title="Gehört das Fach zu einer Auswahlliste, gilt es nur für Personen, die es dort gewählt haben">Auswahlliste <select id="adListe"${dis}><option value="">keine (Pflichtfach)</option>${auswahlListen().map((g) => `<option value="${esc(g.id)}"${g.id === li ? " selected" : ""}>${esc(g.name)}</option>`).join("")}<option value="+">+ neue Liste …</option></select></label>
          <button class="btn" id="adFDel"${dis}>Fach löschen</button></div>
        ${isSoz(f) && !f.benotet ? `<div class="bnote">Sozial- und Arbeitsverhalten: Im Notenzeugnis stehen dafür die Kopfnoten (unter „Notenberechnung“).</div><label class="chk"><input type="checkbox" id="adBen"${dis}> trotzdem als Fach benoten</label><h3 style="margin:14px 0 4px">Kompetenzen</h3>` : adNotenHtml(f, dis)}
        <table class="bm"><thead><tr><th>Bereichsüberschrift (nur bei neuem Bereich)</th><th>Kompetenz</th><th></th></tr></thead><tbody>${zeilen ||
          `<tr><td colspan="3" class="adw">Noch keine Kompetenzen.</td></tr>`}</tbody></table>
        <div class="brow" style="margin-top:6px"><button class="btn" id="adNeuK"${dis}>+ Kompetenz am Ende</button></div>`;
    }
    const lv = `<div class="adl"><b>Auswahllisten</b>${auswahlListen().map((g) => { const fa = L.filter((x) => listeVon(x) === g.id).map((x) => x.fach);
        return `<div class="adli"><input data-lname="${esc(g.id)}" value="${esc(g.name)}"${dis}><button class="mini" data-ldel="${esc(g.id)}" title="Liste löschen"${dis}>🗑</button></div><small>${fa.length ? esc(fa.join(", ")) : "noch keine Fächer"}</small>`; }).join("")}
      <button class="btn" id="adNeuL" style="margin-top:6px;width:100%"${dis}>+ Auswahlliste</button>
      <div class="bnote">Jede Person wählt je Liste eines der Fächer (unter „Schüler:innen“). Nur das gewählte Fach erscheint im Zeugnis.</div></div>`;
    $("adBody").innerHTML = `<div class="adf">${fl}<button class="btn" id="adNeuF" style="margin-top:6px"${dis}>+ Fach</button>${lv}</div><div>${rechts}</div>`;
    for (const t of $("adBody").querySelectorAll("textarea")) { t.style.height = "auto"; t.style.height = Math.max(34, t.scrollHeight + 2) + "px"; }
  }
  $("adZiel").addEventListener("change", () => { AD.ziel = $("adZiel").value; AD.fach = 0; renderAdmin(); });
  $("adLock").addEventListener("click", () => { AD.frei = !AD.frei; renderAdmin(); });
  $("adBody").addEventListener("input", (e) => { if (e.target.tagName === "TEXTAREA") { e.target.style.height = "auto"; e.target.style.height = Math.max(34, e.target.scrollHeight + 2) + "px"; } });
  $("adBody").addEventListener("change", (e) => {
    const L = adListe(); if (!L || !AD.frei) return; const f = L[AD.fach], t = e.target;
    if (t.id === "adName") {
      const n = norm(t.value);
      if (!n || L.some((x, j) => j !== AD.fach && x.fach.toLowerCase() === n.toLowerCase())) { alert(n ? `Das Fach „${n}“ gibt es schon.` : "Der Fachname darf nicht leer sein."); t.value = f.fach; return; }
      f.fach = n; adGeaendert(); renderAdmin(); return;
    }
    if (t.dataset.adb != null) { f.rows[+t.dataset.adb].bereich = norm(t.value); adGeaendert(); renderAdmin(); return; }
    if (t.id === "adListe") {
      let id = t.value;
      if (id === "+") { id = adNeueListe(); if (!id) { renderAdmin(); return; } }
      f.liste = id; adGeaendert(); renderAdmin(); return;
    }
    if (t.dataset.lname != null) {
      const g = auswahlListen().find((x) => x.id === t.dataset.lname), n = norm(t.value);
      if (!n || auswahlListen().some((x) => x !== g && x.name.toLowerCase() === n.toLowerCase())) { alert(n ? `Die Liste „${n}“ gibt es schon.` : "Der Name darf nicht leer sein."); t.value = g.name; return; }
      E.listen.gruppen = auswahlListen().map((x) => (x === g ? Object.assign({}, x, { name: n }) : x)); eSave(); if (D) save(); renderAdmin(); return;
    }
    if (t.id === "adBen") { const b = t.checked; f.benotet = b === !isSoz(f) ? undefined : b; if (f.benotet === undefined) delete f.benotet; adGeaendert(); renderAdmin(); return; }
    const two = (x) => x.split("|").map(Number);
    if (t.dataset.ngn != null || t.dataset.nga != null || t.dataset.ngw != null || t.dataset.nsn != null || t.dataset.nsw != null) {
      const nb = adNb(f);
      if (t.dataset.ngn != null) {
        const g = nb.gruppen[+t.dataset.ngn], alt = adKurz(g), neu = norm(t.value) || "Leistungsart";
        // Einzelnoten heißen wie die Leistungsart, wenn sie bisher auch so hießen (mündlich 1 …)
        if (alt.toLowerCase() === g.name.toLowerCase()) g.spalten.forEach((sp, i) => { sp.name = `${neu} ${i + 1}`; });
        g.name = neu;
      } else if (t.dataset.nga != null) { if (!adAnzahl(f, nb.gruppen[+t.dataset.nga], +t.value)) { renderAdmin(); return; } }
      else if (t.dataset.ngw != null) nb.gruppen[+t.dataset.ngw].gewicht = gewZahl(t.value);
      else if (t.dataset.nsn != null) { const [gi, si] = two(t.dataset.nsn); nb.gruppen[gi].spalten[si].name = norm(t.value) || "Note " + (si + 1); }
      else if (t.dataset.nsw != null) { const [gi, si] = two(t.dataset.nsw); nb.gruppen[gi].spalten[si].gewicht = gewZahl(t.value); }
      adGeaendert(); renderAdmin(); return;
    }
    if (t.dataset.adt != null) {
      const n = norm(t.value); if (!n) { t.value = f.rows[+t.dataset.adt].text; alert("Leere Kompetenz: bitte mit 🗑 löschen."); return; }
      f.rows[+t.dataset.adt].text = n; adGeaendert();
    }
  });
  $("adBody").addEventListener("click", (e) => {
    const L = adListe(); if (!L) return;
    const b = e.target.closest("button,[data-adf]"); if (!b) return;
    const d = b.dataset;
    if (d.adf != null && !b.matches("button")) { AD.fach = +d.adf; renderAdmin(); return; }
    if (!AD.frei || b.disabled) return;
    const tausch = (a, i, j) => { const x = a[i]; a[i] = a[j]; a[j] = x; };
    if (d.adfu != null || d.adfd != null) { const i = +(d.adfu ?? d.adfd), j = d.adfu != null ? i - 1 : i + 1; tausch(L, i, j); AD.fach = j; adGeaendert(); renderAdmin(); return; }
    if (b.id === "adNeuL") { if (adNeueListe()) { adGeaendert(); renderAdmin(); } return; }
    if (d.ldel != null) {
      const g = auswahlListen().find((x) => x.id === d.ldel);
      const betr = [...(D ? D.faecher : []), ...E.vorlagen.flatMap((v) => v.faecher)].filter((x) => listeVon(x) === g.id);
      if (!confirm(`Auswahlliste „${g.name}“ löschen?` + (betr.length ? `\n\n${betr.length} Fach/Fächer (${[...new Set(betr.map((x) => x.fach))].join(", ")}) werden dann Pflichtfächer für alle.` : ""))) return;
      for (const x of betr) x.liste = "";
      E.listen.gruppen = auswahlListen().filter((x) => x !== g); eSave(); if (D) save(); renderAdmin(); return;
    }
    if (b.id === "adNeuF") {
      const n = norm(prompt("Name des neuen Fachs:") || ""); if (!n) return;
      if (L.some((x) => x.fach.toLowerCase() === n.toLowerCase())) { alert(`Das Fach „${n}“ gibt es schon.`); return; }
      L.push(adKlasse() ? { fach: n, rows: [], werte: {}, texte: {} } : { fach: n, rows: [] }); AD.fach = L.length - 1; adGeaendert(); renderAdmin(); return;
    }
    const f = L[AD.fach]; if (!f) return;
    if (b.id === "adFDel") {
      const n = adFachWerte(f);
      if (!confirm(`Fach „${f.fach}“ mit ${f.rows.length} Kompetenz${f.rows.length === 1 ? "" : "en"} löschen?` + (n ? `\n\nAchtung: ${n} Eintragung${n === 1 ? "" : "en"} (Bewertungen, Noten, Texte) dieser Klasse gehen verloren.` : ""))) return;
      L.splice(AD.fach, 1); AD.fach = Math.max(0, AD.fach - 1); adGeaendert(); renderAdmin(); return;
    }
    if (/^adNg/.test(b.id) || d.ngu != null || d.ngd != null || d.ngx != null) {
      const nb = adNb(f);
      if (b.id === "adNgNeu") { const n = norm(prompt("Name der Leistungsart (z. B. Klassenarbeiten, Tests, mündlich, Referat):") || ""); if (!n) return; nb.gruppen.push({ id: nid(), name: n, gewicht: 1, spalten: [{ id: nid(), name: n + " 1", gewicht: 1 }] }); }
      else if (b.id === "adNgStd") {
        const k = adNbWerte(f, nb.gruppen.flatMap((g) => g.spalten.map((x) => x.id)));
        if (!confirm(`Standard-Aufbau einsetzen (Klassenarbeiten 2 × Gewicht 2, Tests 2 × Gewicht 1, mündlich 2 × Gewicht 1)?` + (k ? `\n\nAchtung: ${k} eingetragene Noten dieses Fachs gehen verloren.` : ""))) return;
        nb.gruppen = nbStd(); if (nb.werte) nb.werte = {};
      } else if (b.id === "adNgAlle") {
        if (!confirm(`Notenaufbau von „${f.fach}“ in alle anderen benoteten Fächer übernehmen? Eingetragene Noten bleiben, soweit Leistungsart und Einzelnote gleich heißen.`)) return;
        for (const x of L) {
          if (x === f || !benotet(x)) continue;
          const alt = x.nb, neu = { gruppen: nbKopie(nb.gruppen) };
          if (adKlasse()) {
            neu.werte = {}; neu.zeugnis = alt ? alt.zeugnis || {} : {};
            if (alt) for (const [sid, w] of Object.entries(alt.werte || {})) for (const g of neu.gruppen) for (const sp of g.spalten) {
              const og = alt.gruppen.find((y) => y.name === g.name), os = og && og.spalten.find((y) => y.name === sp.name);
              if (os && w[os.id]) (neu.werte[sid] = neu.werte[sid] || {})[sp.id] = w[os.id];
            }
          }
          x.nb = neu;
        }
      } else {
        const gi = +(d.ngu ?? d.ngd ?? d.ngx);
        if (d.ngx != null) {
          const g = nb.gruppen[gi], k = adNbWerte(f, g.spalten.map((x) => x.id));
          if (!confirm(`Leistungsart „${g.name}“ löschen?` + (k ? `\n\nAchtung: ${k} eingetragene Note${k === 1 ? " geht" : "n gehen"} verloren.` : ""))) return;
          nb.gruppen.splice(gi, 1);
        } else { const j = d.ngu != null ? gi - 1 : gi + 1; const x = nb.gruppen[gi]; nb.gruppen[gi] = nb.gruppen[j]; nb.gruppen[j] = x; }
      }
      adGeaendert(); renderAdmin(); return;
    }
    if (b.id === "adNeuK") { adWerte(f, (a) => a.push("")); f.rows.push({ bereich: "", text: "Neue Kompetenz" }); adGeaendert(); renderAdmin(); adFokus(f.rows.length - 1); return; }
    const k = +(d.adu ?? d.add ?? d.adi ?? d.adx);
    const eff = adEff(f.rows);
    if (d.adu != null || d.add != null) { const j = d.adu != null ? k - 1 : k + 1; adWerte(f, (a) => tausch(a, k, j)); tausch(f.rows, k, j); tausch(eff, k, j); adSetEff(f.rows, eff); adGeaendert(); renderAdmin(); return; }
    if (d.adi != null) { adWerte(f, (a) => a.splice(k + 1, 0, "")); f.rows.splice(k + 1, 0, { bereich: "", text: "Neue Kompetenz" }); eff.splice(k + 1, 0, eff[k]); adSetEff(f.rows, eff); adGeaendert(); renderAdmin(); adFokus(k + 1); return; }
    if (d.adx != null) {
      const n = adZeileWerte(f, k), r = f.rows[k];
      if (!confirm(`Kompetenz löschen?\n\n„${r.text}“` + (n ? `\n\nAchtung: ${n} Bewertung${n === 1 ? "" : "en"} gehen verloren.` : ""))) return;
      adWerte(f, (a) => a.splice(k, 1)); f.rows.splice(k, 1); eff.splice(k, 1); adSetEff(f.rows, eff); adGeaendert(); renderAdmin();
    }
  });
  function adFokus(k) { const t = $("adBody").querySelector(`textarea[data-adt="${k}"]`); if (t) { t.focus(); t.select(); } }

  $("eVAkt").addEventListener("click", () => {
    if (!D) { alert("Es ist noch keine Klasse angelegt."); return; }
    const label = prompt("Bezeichnung der Vorlage:", `Klassenstufe ${(D.klasse.match(/\d+/) || [""])[0]} (aus ${D.klasse || "Klasse"})`);
    if (!label) return;
    E.vorlagen.push({ id: "v" + Date.now(), label, faecher: D.faecher.map((f) => Object.assign({ fach: f.fach, rows: f.rows.map((r) => ({ bereich: r.bereich, text: r.text })) },
      f.nb ? { nb: { gruppen: nbKopie(f.nb.gruppen) } } : {}, f.benotet != null ? { benotet: f.benotet } : {}, f.liste !== undefined ? { liste: f.liste } : {})) });
    eSave(); renderEinst();
  });
  $("eVCsv").addEventListener("change", async (e) => {
    const f = e.target.files[0]; e.target.value = ""; if (!f) return;
    const rows = csvParse(await readText(f)); const h = (rows[0] || []).map((x) => norm(x).toLowerCase());
    const faecher = [];
    for (const r of rows.slice(h[0] === "fach" ? 1 : 0)) {
      const fach = norm(r[0]), text = norm(r[2]); if (!fach || !text) continue;
      let x = faecher.find((y) => y.fach === fach); if (!x) faecher.push((x = { fach, rows: [] }));
      x.rows.push({ bereich: norm(r[1]), text });
    }
    if (!faecher.length) { alert("Keine Zeilen mit Fach und Kompetenz gefunden."); return; }
    const label = prompt("Bezeichnung der Vorlage:", f.name.replace(/\.[^.]+$/, ""));
    if (!label) return;
    E.vorlagen.push({ id: "v" + Date.now(), label, faecher }); eSave(); renderEinst();
  });
  $("eOut").addEventListener("click", () => {
    const s = window.ZG.getSettings(), d = V.defaultSettings(""), im = window.ZG.getImages();
    const json = { typ: "Zeugnis-Tool V7 – Einstellungen", version: 1, erstellt: new Date().toISOString(),
      schule: Object.assign({ name: s.schule || d.schule, untertitel: s.untertitel || d.untertitel, ort: s.ort || d.ort }, s.datumFest && s.datum ? { datum: s.datum } : {}),
      bilder: { wappen: im.wappen, logo: im.logo }, bereiche: s.bereiche || {}, xml: s.xml || undefined,
      vorlagen: E.vorlagen, textbausteine: E.textbausteine, listen: E.listen, noten: E.noten };
    download(new TextEncoder().encode(JSON.stringify(json, null, 2)), "Zeugnis-Einstellungen.json", "application/json");
  });
  $("eIn").addEventListener("change", async (e) => {
    const f = e.target.files[0]; e.target.value = ""; if (!f) return;
    let j; try { j = JSON.parse(await readText(f)); } catch (err) { alert("Die Datei ist kein gültiges JSON."); return; }
    if (!j || !(j.schule || j.vorlagen || j.textbausteine)) { alert("Keine Einstellungen des Zeugnis-Tools gefunden."); return; }
    if (!confirm("Einstellungen aus der Datei übernehmen? Vorhandene Einstellungen werden ersetzt (Klassendaten bleiben).")) return;
    if (Array.isArray(j.vorlagen)) E.vorlagen = j.vorlagen.filter((v) => v && Array.isArray(v.faecher)).map((v, i) => ({ id: v.id || "v" + i, label: v.label || "Vorlage " + (i + 1), faecher: v.faecher }));
    if (Array.isArray(j.textbausteine)) E.textbausteine = j.textbausteine.map(String);
    if (j.listen) E.listen = Object.assign(eStd().listen, j.listen);
    if (j.noten) E.noten = Object.assign(eStd().noten, j.noten);
    eSave();
    const s = window.ZG.getSettings();
    if (j.schule) Object.assign(s, { schule: j.schule.name || s.schule, untertitel: j.schule.untertitel ?? s.untertitel, ort: j.schule.ort || s.ort });
    if (j.schule && j.schule.datum) Object.assign(s, { datum: String(j.schule.datum), datumFest: true });
    if (j.bereiche) s.bereiche = j.bereiche;
    if (j.xml) s.xml = j.xml;
    window.ZG.setSettings(s);
    if (j.bilder) { await window.ZG.setImage("wappen", j.bilder.wappen || null); await window.ZG.setImage("logo", j.bilder.logo || j.bilder.lina || null); }
    dirtyZeug = true; renderEinst(); alert("Einstellungen übernommen.");
  });

  // ------------------------------------------------------------------ Tabs
  let tab = "start", dirtyZeug = true;
  function showTab(t) {
    if (!D && t !== "start" && t !== "einst") t = "start";
    if (t === "tabelle" && notenKlasse()) t = "noten";
    if (t === "noten" && D && !notenKlasse()) t = "tabelle";
    tab = t;
    modusKlasse();
    document.body.classList.toggle("t-zeug", t === "zeug");
    for (const b of document.querySelectorAll("#bTabs .tab")) { b.classList.toggle("on", b.dataset.tab === t); b.disabled = !D && b.dataset.tab !== "start" && b.dataset.tab !== "einst"; }
    for (const s of document.querySelectorAll("section.bt")) s.hidden = s.id !== "tab-" + t;
    $("bSaveX").disabled = !D;
    ({ start: renderStart, schueler: renderSchueler, assist: renderAssist, tabelle: renderGrid, noten: renderNoten, bem: renderBem, zeug: openZeugnisse, einst: einstTab })[t]();
    window.scrollTo(0, 0);
  }
  /** Einstellungen: Datum, Fehlzeiten und Bereichsüberschriften gehören zum eingebauten Generator und brauchen eine geladene Klasse */
  function einstTab() { renderEinst(); $("eZeugGrid").style.display = D ? "" : "none"; if (D) openZeugnisse(); }
  /** Notenklasse: Reiter „Noten“ statt „Tabelle“ (CSS) */
  function modusKlasse() { document.body.classList.toggle("nmode", notenKlasse()); }
  $("bTabs").addEventListener("click", (e) => { const b = e.target.closest(".tab"); if (b && !b.disabled) showTab(b.dataset.tab); });
  $("bSaveX").addEventListener("click", async () => {
    try { download(await toXlsx(), dateiname(), "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"); info("Excel gespeichert: " + dateiname()); }
    catch (e) { alert("Excel konnte nicht erzeugt werden: " + e.message); }
  });

  // ------------------------------------------------------------------ Start
  function renderStart() {
    $("nVorlage").innerHTML = E.vorlagen.map((v) => `<option value="${esc(v.id)}">${esc(v.label)}</option>`).join("");
    if (!$("nJahr").value) $("nJahr").value = schuljahrJetzt();
    accStart();
    $("sWeiter").hidden = !D;
    if (!D) { $("sAkt").textContent = "Noch keine Klasse in diesem Browser. Lege unten eine neue an oder öffne eine vorhandene."; return; }
    const p = D.students.map(personStatus);
    $("sAkt").innerHTML = `Klasse <b>${esc(D.klasse || "–")}</b> · ${esc(D.art)} ${esc(D.schuljahr)} · ${D.students.length} Schüler:innen · ${D.faecher.length} Fächer${D.quelle ? ` · aus „${esc(D.quelle)}“` : ""}<br>` +
      `Bewertung: <b>${typLabel(typOf())}</b> · Offene ${notenKlasse() ? "Noten" : "Bewertungen"}: ${p.reduce((a, x) => a + x.offen, 0)}${notenKlasse() ? "" : ` · nf ohne Begründung: ${p.reduce((a, x) => a + x.nfm, 0)}`}`;
  }
  /** Akkordeons der Startseite: Zustand merken; ohne gespeicherten Zustand „Neue Klasse“ bzw. „Klasse öffnen“ offen, wenn noch keine Klasse da ist */
  function accStart() {
    let z = null; try { z = JSON.parse(localStorage.getItem("zv7b:startAcc") || "null"); } catch (e) {}
    for (const d of document.querySelectorAll("#tab-start details.acc")) {
      const k = d.dataset.acc;
      d.open = z && k in z ? !!z[k] : !D && (k === "neu" || k === "oeffnen");
      if (k === "db" && typeof DB !== "undefined" && DB.h) d.open = true;
    }
    const kurz = $("dbKurz"); if (kurz && typeof DB !== "undefined" && DB.h) kurz.textContent = `verknüpft mit „${DB.h.name}“${DB.ok ? "" : " (Verbindung bestätigen)"}`;
  }
  // nur Klicks merken (programmatisches Öffnen löst ebenfalls „toggle“ aus)
  for (const d of document.querySelectorAll("#tab-start details.acc")) d.querySelector("summary").addEventListener("click", () => {
    let z = {}; try { z = JSON.parse(localStorage.getItem("zv7b:startAcc") || "{}") || {}; } catch (e) {}
    z[d.dataset.acc] = !d.open; localStorage.setItem("zv7b:startAcc", JSON.stringify(z));
  });
  $("sWeiter").addEventListener("click", () => showTab("assist"));
  const confirmReplace = () => !D || confirm("In diesem Browser sind schon Daten gespeichert. Ersetzen?\n\nTipp: vorher „Als Excel speichern“.");
  $("nLos").addEventListener("click", () => {
    if (!confirmReplace()) return;
    const v = E.vorlagen.find((x) => x.id === $("nVorlage").value);
    if (!v) { alert("Bitte zuerst unter „Einstellungen“ eine Vorlage anlegen."); return; }
    D = leer();
    D.klasse = $("nKlasse").value.trim(); D.art = $("nArt").value; D.schuljahr = $("nJahr").value.trim() || schuljahrJetzt();
    D.bewertung = $("nBew").value; if (D.bewertung === "noten") D.kopfnoten = kopfNamen().slice();
    D.faecher = v.faecher.map((f) => Object.assign({ fach: f.fach, rows: f.rows.map((r) => ({ bereich: r.bereich || "", text: r.text })), werte: {}, texte: {} },
      f.nb && f.nb.gruppen ? { nb: { gruppen: nbKopie(f.nb.gruppen), werte: {}, zeugnis: {} } } : {}, f.benotet != null ? { benotet: f.benotet } : {}, f.liste !== undefined ? { liste: f.liste } : {}));
    save(true); showTab("schueler");
  });
  $("oExcel").addEventListener("change", async (e) => {
    const f = e.target.files[0]; e.target.value = "";
    if (!f || !confirmReplace()) return;
    try {
      const { d, warn } = fromExcel(new Uint8Array(await f.arrayBuffer()), f.name);
      D = d; save(true);
      if (warn.length) alert("Hinweise beim Einlesen:\n" + warn.map((w) => "• " + w.text).join("\n"));
      showTab("schueler");
    } catch (err) { alert("Excel konnte nicht gelesen werden: " + err.message); }
  });
  $("sLeeren").addEventListener("click", () => {
    if (!D || !confirm("Alle Daten dieser Klasse in diesem Browser löschen? Das lässt sich nicht rückgängig machen.")) return;
    D = null; localStorage.removeItem(LSKEY); info(""); showTab("start");
  });

  // ------------------------------------------------------------------ Schüler:innen
  const sel = (f, list, v) => { const o = ["", ...list]; if (v && !o.includes(v)) o.push(v); return `<select data-f="${f}">${o.map((x) => `<option${x === v ? " selected" : ""}>${esc(x)}</option>`).join("")}</select>`; };
  const wahlSel = (id, st, attr) => { const v = wahlOf(st, id), o = ["", ...listenFaecher(id)]; if (v && !o.includes(v)) o.push(v);
    return `<select ${attr}="${esc(id)}" title="${esc(listeName(id))}">${o.map((x) => `<option value="${esc(x)}"${x === v ? " selected" : ""}>${esc(x || "–")}</option>`).join("")}</select>`; };
  function renderSchueler() {
    $("mKlasse").value = D.klasse || ""; $("mArt").value = D.art; $("mJahr").value = D.schuljahr || ""; $("mBew").value = typOf();
    const fk = (s, b, k) => `<td><input class="n" data-f="fehl.${b}.${k}" value="${esc(s.fehl[b][k])}" inputmode="numeric"></td>`;
    $("sTab").innerHTML = `<thead><tr><th>Nr</th><th>Kl.</th><th>Name</th><th>Vorname</th>${klassenListen().map((g) => `<th>${esc(g.name)}</th>`).join("")}<th colspan="3">Fehltage Halbjahr<br><small>e · ue · versp.</small></th><th colspan="3">Fehltage Jahr (JZ)<br><small>e · ue · versp.</small></th><th>Notiz (intern)</th><th></th></tr></thead><tbody>` +
      D.students.map((s, i) => `<tr data-id="${s.id}"><td>${i + 1}</td>
        <td><input class="n" data-f="klasse" value="${esc(s.klasse)}" placeholder="${esc(D.klasse)}"></td>
        <td><input data-f="nachname" value="${esc(s.nachname)}"></td><td><input data-f="vorname" value="${esc(s.vorname)}"></td>
        ${klassenListen().map((g) => `<td>${wahlSel(g.id, s, "data-w")}</td>`).join("")}
        ${fk(s, 0, "e")}${fk(s, 0, "ue")}${fk(s, 0, "versp")}${fk(s, 1, "e")}${fk(s, 1, "ue")}${fk(s, 1, "versp")}
        <td><input data-f="notiz" value="${esc(s.notiz)}" style="min-width:160px"></td>
        <td><button class="del" title="Person entfernen">×</button></td></tr>`).join("") + `</tbody>`;
  }
  for (const [id, k] of [["mKlasse", "klasse"], ["mArt", "art"], ["mJahr", "schuljahr"]]) $(id).addEventListener("change", () => { D[k] = $(id).value.trim(); save(); });
  $("sTab").addEventListener("change", (e) => {
    const t = e.target, tr = t.closest("tr"); if (!tr || (!t.dataset.f && !t.dataset.w)) return;
    const st = D.students.find((s) => s.id === tr.dataset.id); if (!st) return;
    if (t.dataset.w) { setWahl(st, t.dataset.w, t.value); save(); return; }
    const f = t.dataset.f.split(".");
    if (f[0] === "fehl") { const v = t.value.trim(); st.fehl[+f[1]][f[2]] = v === "" ? "" : isNaN(+v) ? v : +v; }
    else st[f[0]] = t.value.trim();
    save();
  });
  $("sTab").addEventListener("click", (e) => {
    if (!e.target.classList.contains("del")) return;
    const id = e.target.closest("tr").dataset.id, st = D.students.find((s) => s.id === id);
    if (!confirm(`${st.vorname} ${st.nachname} mit allen Bewertungen entfernen?`)) return;
    D.students = D.students.filter((s) => s.id !== id);
    for (const f of D.faecher) { delete f.werte[id]; delete (f.texte || {})[id]; }
    delete D.begr[id];
    save(); renderSchueler();
  });
  $("mBew").addEventListener("change", () => {
    const v = $("mBew").value;
    if (!confirm(v === "noten" ? "Die ganze Klasse bekommt ein Notenzeugnis (Kopfnoten und Fachnoten, keine Kompetenztabellen). Eingetragene Kompetenzen bleiben gespeichert. Umstellen?" : "Die ganze Klasse bekommt ein Kompetenzzeugnis. Eingetragene Noten bleiben gespeichert. Umstellen?")) { $("mBew").value = typOf(); return; }
    D.bewertung = v; if (v === "noten" && !(D.kopfnoten && D.kopfnoten.length)) D.kopfnoten = kopfNamen().slice();
    save(); modusKlasse(); renderSchueler();
  });
  $("sAdd").addEventListener("click", () => {
    D.students.push(newStudent()); save(); renderSchueler();
    const ins = $("sTab").querySelectorAll('input[data-f="nachname"]'); ins[ins.length - 1].focus();
  });
  $("sCsvIn").addEventListener("change", async (e) => {
    const f = e.target.files[0]; e.target.value = ""; if (!f) return;
    try {
      const buf = new Uint8Array(await f.arrayBuffer());
      let text = new TextDecoder("utf-8").decode(buf);
      if (text.includes("�")) text = new TextDecoder("windows-1252").decode(buf); // ältere Excel-CSV (ANSI)
      const r = schuelerAusCsv(text); save(); renderSchueler();
      alert(`${r.neu} neu, ${r.akt} aktualisiert.`);
    } catch (err) { alert("CSV konnte nicht gelesen werden: " + err.message); }
  });
  $("sCsvOut").addEventListener("click", () => download(new TextEncoder().encode(schuelerCsv()), `Klassenliste_${(D.klasse || "Klasse").replace(/\s+/g, "_")}.csv`, "text/csv;charset=utf-8"));
  $("dCsvOut").addEventListener("click", () => D && download(new TextEncoder().encode(datenCsv()), `Klassendaten_${(D.klasse || "Klasse").replace(/\s+/g, "_")}.csv`, "text/csv;charset=utf-8"));
  $("dCsvIn").addEventListener("change", async (e) => {
    const f = e.target.files[0]; e.target.value = ""; if (!f) return;
    if (!D) { alert("Bitte zuerst eine Klasse anlegen oder auf der Startseite „Klassendaten-CSV öffnen“."); return; }
    try { const r = datenAusCsv(await readText(f), false); save(); modusKlasse(); renderStart(); alert(`${r.n} Angaben übernommen${r.skip ? `, ${r.skip} übersprungen (Fach oder Kompetenz unbekannt)` : ""}${r.neueF ? `, ${r.neueF} neue Fächer` : ""}.`); }
    catch (err) { alert("CSV konnte nicht gelesen werden: " + err.message); }
  });
  $("oCsv").addEventListener("change", async (e) => {
    const f = e.target.files[0]; e.target.value = ""; if (!f || !confirmReplace()) return;
    const alt = D;
    try { const r = datenAusCsv(await readText(f), true); D.quelle = f.name; save(true); alert(`Klasse ${D.klasse || ""} mit ${r.personen} Personen und ${D.faecher.length} Fächern angelegt.`); showTab("schueler"); }
    catch (err) { D = alt; alert("CSV konnte nicht gelesen werden: " + err.message); }
  });
  $("kCsvOut").addEventListener("click", () => download(new TextEncoder().encode(kompCsv()), `Kompetenzen_${(D.klasse || "Klasse").replace(/\s+/g, "_")}.csv`, "text/csv;charset=utf-8"));
  $("kCsvIn").addEventListener("change", async (e) => {
    const f = e.target.files[0]; e.target.value = ""; if (!f) return;
    if (!confirm("Fächer und Kompetenzen durch die CSV ersetzen? Bewertungen bleiben bei gleichem Fach und gleichem Kompetenztext erhalten.")) return;
    try {
      const buf = new Uint8Array(await f.arrayBuffer());
      let text = new TextDecoder("utf-8").decode(buf);
      if (text.includes("�")) text = new TextDecoder("windows-1252").decode(buf);
      const n = kompAusCsv(text); save(); if (tab === "einst") renderEinst(); else renderGrid(); alert(`${n} Fächer übernommen.`);
    } catch (err) { alert("CSV konnte nicht gelesen werden: " + err.message); }
  });

  // ------------------------------------------------------------------ Tabelle (alle Kinder × Kompetenzen)
  let gFach = 0;
  function renderGrid() {
    gFach = Math.min(gFach, D.faecher.length - 1);
    $("gFach").innerHTML = D.faecher.map((f, j) => `<option value="${j}"${j === gFach ? " selected" : ""}>${esc(f.fach)}</option>`).join("");
    const f = D.faecher[gFach]; if (!f) { $("gTab").innerHTML = ""; return; }
    const ber = bereiche(f), S = D.students;
    let h = `<thead><tr><th class="ktx">Kompetenz</th>${S.map((s) => `<th class="nm${kompGilt(f, s) ? "" : " na"}${textOf(f, s) ? " tx" : ""}" title="${esc(s.vorname + " " + s.nachname)}${textOf(f, s) ? " – Text statt Tabelle" : ""}">${esc(s.nachname)}, ${esc((s.vorname || "").split(" ")[0])}</th>`).join("")}</tr></thead><tbody>`;
    let last = null;
    f.rows.forEach((r, k) => {
      if (ber[k] && ber[k] !== last) h += `<tr class="ber"><td colspan="${S.length + 1}">• ${esc(ber[k])}</td></tr>`;
      last = ber[k];
      h += `<tr><td class="ktx">${esc(r.text)}</td>${S.map((s, i) => cellHtml(f, s, k, i, ber[k])).join("")}</tr>`;
    });
    h += `<tr class="st"><td class="ktx">Stand</td>${S.map((s) => { const x = fachStatus(f, s); return `<td>${x.na ? "–" : x.tx && !x.offen ? "Text" : x.nfm ? '<span class="berr">⚠</span>' : x.offen ? x.offen : "✓"}</td>`; }).join("")}</tr>`;
    $("gTab").innerHTML = h + "</tbody>";
  }
  function cellHtml(f, s, k, i, ber) {
    const w = wertOf(f, s, k), n = nfNr(w);
    const cls = ["c", kompGilt(f, s) ? "" : "na", textOf(f, s) && !isMedien(ber) ? "tx" : "", normWert(w) === null ? "bad" : "", n ? (begrOf(s, n) ? "nfok" : "nfm") : "", w === "0" ? "v0" : "", w === "ng" ? "vng" : ""].filter(Boolean).join(" ");
    return `<td class="${cls}"><input data-k="${k}" data-i="${i}" value="${esc(w)}"${n ? ` title="Begründung ${n}: ${esc(begrOf(s, n) || "fehlt")}"` : ""}></td>`;
  }
  $("gFach").addEventListener("change", () => { gFach = +$("gFach").value; renderGrid(); });
  $("gTab").addEventListener("change", (e) => {
    const inp = e.target; if (inp.dataset.k == null) return;
    const f = D.faecher[gFach], k = +inp.dataset.k, s = D.students[+inp.dataset.i];
    const w = normWert(inp.value);
    setWert(f, s, k, w === null ? inp.value.trim() : w);
    save();
    const td = inp.parentNode, tmp = document.createElement("tr");
    tmp.innerHTML = cellHtml(f, s, k, +inp.dataset.i, bereiche(f)[k]);
    td.className = tmp.firstChild.className; inp.value = wertOf(f, s, k); inp.title = tmp.firstChild.firstChild.title;
  });
  $("gTab").addEventListener("keydown", (e) => {
    const inp = e.target; if (inp.dataset.k == null) return;
    const mv = { ArrowDown: [1, 0], Enter: [1, 0], ArrowUp: [-1, 0], ArrowRight: [0, 1], ArrowLeft: [0, -1] }[e.key];
    if (!mv) return;
    if ((e.key === "ArrowLeft" || e.key === "ArrowRight") && inp.selectionStart !== inp.selectionEnd && inp.value) { /* Text markiert: Spalte wechseln */ }
    e.preventDefault();
    const nx = $("gTab").querySelector(`input[data-k="${+inp.dataset.k + mv[0]}"][data-i="${+inp.dataset.i + mv[1]}"]`);
    if (nx) { inp.dispatchEvent(new Event("change", { bubbles: true })); nx.focus(); nx.select(); }
  });
  $("gTab").addEventListener("focusin", (e) => { if (e.target.dataset.k != null) e.target.select(); });

  // ------------------------------------------------------------------ Assistent (Kind für Kind)
  const A = { sid: null, step: 0, row: 0 };
  const stepsFor = (st) => [{ typ: "daten" }, ...D.faecher.map((f, j) => ({ typ: "fach", j })).filter((x) => kompGilt(D.faecher[x.j], st)),
    ...(notenKlasse() ? [{ typ: "noten" }] : [{ typ: "begr" }]), { typ: "bem" }];
  function renderAssist() {
    if (!D.students.length) { $("aList").innerHTML = ""; $("aMain").innerHTML = `<div class="acard">Noch keine Schüler:innen. Bitte zuerst unter „Schüler:innen“ eintragen oder die Klassenliste (CSV) importieren.</div>`; return; }
    if (!D.students.some((s) => s.id === A.sid)) { A.sid = D.students[0].id; A.step = 0; A.row = 0; }
    $("aList").innerHTML = D.students.map((s) => {
      const p = personStatus(s);
      const b = notenFalsch(s) ? `<span class="badge b-rot" title="unplausible Note">⚠ Note</span>` : p.nfm ? `<span class="badge b-rot">⚠ ${p.nfm}</span>` : p.offen ? `<span class="badge b-of">${p.fertig}/${p.faecher}</span>` : `<span class="badge b-ok">✓</span>`;
      return `<div class="it${s.id === A.sid ? " sel" : ""}" data-id="${s.id}"><span>${esc(s.nachname)}, ${esc(s.vorname)}</span>${b}</div>`;
    }).join("");
    renderStep();
  }
  $("aList").addEventListener("click", (e) => { const it = e.target.closest(".it"); if (!it) return; A.sid = it.dataset.id; A.step = 0; A.row = 0; renderAssist(); });
  const curSt = () => D.students.find((s) => s.id === A.sid);
  /** hier = Fach des aktuellen Schritts (null = Übersicht „Begründungen“). Änderbar nur im Fach, in dem sie angelegt wurde. */
  function begrBox(st, n, wo, hier) {
    const t = begrOf(st, n), bs = E.textbausteine || [], q = begrQuelle(st, n);
    const kopf = `<h3>Begründung ${n} (für „${n === 1 ? "nf" : "nf " + n}“)${wo ? ` <span class="bnote">– benutzt in ${esc([...new Set(wo)].join(", "))}</span>` : ""}</h3>`;
    const geh = (fach) => `<button class="btn" data-gofach="${esc(fach)}">Zu ${esc(fach)} wechseln</button>`;
    if (t && q && q !== hier)
      return `<div class="begr fremd">${kopf}<div class="btxt">${esc(t)}</div>
        <div class="bnote">🔒 Diese Begründung wurde in <b>${esc(q)}</b> angelegt und kann nur dort geändert werden. ${geh(q)}</div></div>`;
    if (!t && !hier) {
      const ziel = (wo || [])[0];
      return `<div class="begr fehlt">${kopf}<div class="berr">Die Begründung fehlt noch. Bitte im Fach eintragen, in dem „nf${n > 1 ? " " + n : ""}“ vergeben wurde.</div>${ziel ? `<div style="margin-top:6px">${geh(ziel)}</div>` : ""}</div>`;
    }
    return `<div class="begr${t ? "" : " fehlt"}">${kopf}
      <select class="bsel" data-bn="${n}"><option value="">Textbaustein wählen …</option>${bs.map((b) => `<option>${esc(b)}</option>`).join("")}</select>
      <textarea data-begr="${n}" placeholder="Begründung für das Zeugnis (gilt für dieses Kind in allen Fächern)">${esc(t)}</textarea>
      ${t ? (wo && new Set(wo).size > 1 ? `<div class="bnote">Wird hier angelegt; in den anderen Fächern ist sie nur lesbar.</div>` : "") : '<div class="berr">Die Begründung fehlt noch.</div>'}</div>`;
  }
  function renderStep() {
    const st = curSt(), steps = stepsFor(st);
    A.step = Math.max(0, Math.min(A.step, steps.length - 1));
    const sp = steps[A.step];
    const used = nfUsed(st);
    const stepBtn = (x, i) => {
      let lab, cls = "";
      if (x.typ === "daten") lab = "Daten";
      else if (x.typ === "begr") { lab = "Begründungen"; cls = Object.keys(used).some((n) => !begrOf(st, n)) ? "err" : Object.keys(used).length ? "ok" : ""; }
      else if (x.typ === "bem") { lab = "Bemerkung"; cls = bemPruefung(st).level === "ok" ? "ok" : "err"; }
      else if (x.typ === "noten") { lab = "Noten"; cls = notenFalsch(st) ? "err" : notenOffen(st) ? "" : "ok"; }
      else { const f = D.faecher[x.j], s = fachStatus(f, st); lab = f.fach; cls = s.nfm ? "err" : s.fertig ? (s.tx ? "ok tx" : "ok") : ""; }
      return `<button data-step="${i}" class="${cls}${i === A.step ? " on" : ""}">${esc(lab)}</button>`;
    };
    let body = "";
    if (sp.typ === "daten") {
      const fi = (b, k, l) => `<label>${l}<input data-fehl="${b}.${k}" value="${esc(st.fehl[b][k])}" size="4" inputmode="numeric"></label>`;
      body = `<div class="ahead"><h2>${esc(st.vorname)} ${esc(st.nachname)}</h2><span class="fach">Daten</span></div>
        <div class="brow"><label>Klasse<input data-st="klasse" value="${esc(st.klasse)}" placeholder="${esc(D.klasse)}" size="6"></label>
          ${klassenListen().map((g) => `<label>${esc(g.name)}${wahlSel(g.id, st, "data-aw")}</label>`).join("")}</div>
        <div class="brow"><b style="width:110px">Fehltage Halbjahr</b>${fi(0, "e", "entschuldigt")}${fi(0, "ue", "unentschuldigt")}${fi(0, "versp", "verspätet")}</div>
        <div class="brow"><b style="width:110px">Fehltage Jahr (JZ)</b>${fi(1, "e", "entschuldigt")}${fi(1, "ue", "unentschuldigt")}${fi(1, "versp", "verspätet")}</div>
        <p class="bnote">Die Auswahllisten (${esc(klassenListen().map((g) => g.name).join(", ") || "keine")}) bestimmen, welche Fächer der Assistent abfragt. Welche Fächer zu welcher Liste gehören, legt der Admin-Bereich fest.</p>`;
    } else if (sp.typ === "fach") {
      const f = D.faecher[sp.j], tx = textOf(f, st), ber = bereiche(f);
      const txMode = A.txMode != null && A.txFach === sp.j ? A.txMode : !!tx;
      body = `<div class="ahead"><h2>${esc(st.vorname)} ${esc(st.nachname)}</h2><span class="fach">${esc(f.fach)}</span></div>
        <div class="modus"><button data-modus="tab" class="${txMode ? "" : "on"}">Kompetenztabelle</button><button data-modus="text" class="${txMode ? "on" : ""}">Textfeld statt Tabelle</button></div>`;
      if (txMode) {
        const med = f.rows.map((r, k) => k).filter((k) => isMedien(ber[k]));
        body += `<p class="bnote">Der Text (z. B. ein Fördergutachten) ersetzt im Zeugnis die Kompetenztabelle von „${esc(f.fach)}“. Leerzeile = neuer Absatz. Eingetragene Bewertungen bleiben gespeichert, erscheinen aber nicht.</p>
          <textarea class="big" id="aText" placeholder="Text für das Zeugnis …">${esc(tx)}</textarea>
          ${med.length ? `<h3>Medienkompetenz (bleibt als Tabelle)</h3>${med.map((k) => kRow(f, st, k, ber)).join("")}` : ""}`;
      } else {
        body += f.rows.map((r, k) => (k === 0 || ber[k] !== ber[k - 1]) && ber[k] ? `<div class="krow"><div class="kb">• ${esc(ber[k])}</div></div>` + kRow(f, st, k, ber) : kRow(f, st, k, ber)).join("");
        const here = [...new Set(f.rows.map((r, k) => nfNr(wertOf(f, st, k))).filter(Boolean))].sort((a, b) => a - b);
        body += here.map((n) => begrBox(st, n, used[n], f.fach)).join("");
      }
    } else if (sp.typ === "noten") {
      const fs = D.faecher.map((f, j) => ({ f, j })).filter((x) => notenGilt(x.f, st));
      body = `<div class="ahead"><h2>${esc(st.vorname)} ${esc(st.nachname)}</h2><span class="fach">Noten</span></div>
        <p class="bnote">Einzelnoten: 1–6, mit Tendenz (2+, 3-) oder als Dezimalzahl (2,5). Ø wird sofort berechnet, Gewichte und Teilbereiche stellst du im Reiter „Noten“ ein. Die Zeugnisnote ist der gerundete Durchschnitt und lässt sich überschreiben (z. B. pädagogische Note oder „befreit“).</p>
        <h3>Kopfnoten</h3><div class="brow">${kopfNamen().map((n) => `<label>${esc(n)}<input class="nz${noteOk(kopfOf(st, n), true) ? "" : " bad"}" data-akn="${esc(n)}" value="${esc(kopfOf(st, n))}" size="6"></label>`).join("")}</div>
        <h3>Fachnoten</h3>
        <table class="bm ntab"><thead><tr><th>Fach</th><th>Einzelnoten</th><th>Ø</th><th>Zeugnisnote</th></tr></thead><tbody>` +
        fs.map(({ f, j }) => {
          const nb = nbOf(f), w = nb.werte[st.id] || {};
          return `<tr data-j="${j}"><td><b>${esc(f.fach)}</b></td><td>${nb.gruppen.map((g, gi) => `<div class="ngr"><span class="ngl">${esc(g.name)}${nb.gruppen.length > 1 ? ` <small>×${esc(g.gewicht)}</small>` : ""}</span>${g.spalten.map((sp) => `<input class="ni${isNaN(noteZahl(w[sp.id])) ? " bad" : ""}" data-an="${sp.id}" value="${esc(w[sp.id] || "")}" placeholder="${esc(sp.name)}" title="${esc(sp.name)} (Gewicht ${esc(sp.gewicht)})">`).join("")}<span class="nga" data-gavg="${gi}"></span></div>`).join("")}</td>
            <td class="nges"></td><td><input class="nz${noteOk(zOverride(f, st), true) ? "" : " bad"}" data-az value="${esc(zOverride(f, st))}" size="9"><div class="nvs bnote"></div></td></tr>`;
        }).join("") + `</tbody></table>`;
    } else if (sp.typ === "begr") {
      const ns = Object.keys(used).map(Number).sort((a, b) => a - b);
      body = `<div class="ahead"><h2>${esc(st.vorname)} ${esc(st.nachname)}</h2><span class="fach">nf-Begründungen</span></div>` +
        (ns.length ? `<p class="bnote">Jede Nummer gilt für dieses Kind in allen Fächern und erscheint im Zeugnis als hochgestellte Zahl am Kreuz.</p>` + ns.map((n) => begrBox(st, n, used[n], null)).join("") : `<p>Kein „nf“ eingetragen – keine Begründung nötig.</p>`);
    } else {
      const lines = begrLines(st), pr = bemPruefung(st);
      body = `<div class="ahead"><h2>${esc(st.vorname)} ${esc(st.nachname)}</h2><span class="fach">Zeugnisbemerkung</span></div>
        ${lines.length ? `<p class="bnote">Begründungen: ${esc(lines.join(" · "))} <a href="#" id="aUeb">in die Bemerkung übernehmen</a></p>` : ""}
        <textarea id="aBem" style="min-height:140px" placeholder="leer = „- keine –“">${esc(st.zeugnisBem)}</textarea>
        <div class="${pr.level === "ok" ? "bok" : "berr"}" style="margin-top:6px">${pr.level === "ok" ? "✓ Bemerkung passt zu den nf-Begründungen." : "⚠ " + esc(pr.text)}</div>
        <label class="bnote" style="display:block;margin-top:10px">Notiz (intern, kommt nicht ins Zeugnis)<input id="aNotiz" value="${esc(st.notiz)}" style="width:100%;font:inherit;padding:5px;border:1px solid var(--line);border-radius:6px"></label>`;
    }
    const last = A.step === steps.length - 1, idx = D.students.indexOf(st);
    renderKeys(sp, st);
    $("aMain").innerHTML = `<div class="steps">${steps.map(stepBtn).join("")}</div><div class="acard">${body}
      <div class="anav"><button class="btn" id="aPrev"${A.step === 0 ? " disabled" : ""}>← zurück</button>
      ${last ? `<button class="btn primary" id="aNextKid"${idx === D.students.length - 1 ? " disabled" : ""}>Fertig – nächstes Kind →</button>` : `<button class="btn primary" id="aNext">weiter →</button>`}</div></div>`;
    if (sp.typ === "noten") for (const tr of $("aMain").querySelectorAll("tr[data-j]")) nbRowUpdate(tr, D.faecher[+tr.dataset.j], st);
    const cur = $("aMain").querySelector(".krow.cur");
    if (cur && !document.activeElement.matches("textarea,input,select")) cur.scrollIntoView({ block: "nearest" });
  }
  function kRow(f, st, k, ber) {
    const w = wertOf(f, st, k), n = nfNr(w);
    const nums = [...Array(NFMAX)].map((x, i) => i + 1);
    return `<div class="krow${k === A.row ? " cur" : ""}" data-k="${k}"><div class="ktx">${esc(f.rows[k].text)}</div><div class="wb">
      ${[0, 1, 2, 3, 4, 5, 6, 7, 8].map((v) => `<button data-w="${v}" class="${w === String(v) ? "sel" : ""}">${v}</button>`).join("")}<span class="sep"></span>
      <button data-w="nf" class="nf${n ? " sel" : ""}" title="nicht feststellbar">nf${n > 1 ? " " + n : ""}</button>
      <select data-nfn title="Nummer der Begründung">${nums.map((i) => `<option value="${i}"${(n || 1) === i ? " selected" : ""}>${i}</option>`).join("")}</select>
      <button data-w="ng" class="ng${w === "ng" ? " sel" : ""}" title="nicht gefordert">ng</button>
      <button data-w="" title="leer">–</button></div></div>`;
  }
  function setAndAdvance(f, st, k, w) {
    setWert(f, st, k, w); save();
    if (k === A.row) A.row = Math.min(k + 1, f.rows.length - 1);
    renderAssistKeepScroll();
  }
  /** Tastenkürzel als große, einklappbare Karte rechts neben der Eingabe */
  function renderKeys(sp, st) {
    const box = $("aKeys"); if (!box) return;
    const min = localStorage.getItem("zv7b:keysMin") === "1";
    box.closest(".alay").classList.toggle("kmin", min);
    if (min) { box.innerHTML = `<div title="Tastenkürzel einblenden">⌨<div class="kv">Tastenkürzel</div></div>`; box.onclick = () => { localStorage.setItem("zv7b:keysMin", "0"); renderKeys(sp, st); }; return; }
    box.onclick = null;
    const f = sp && sp.typ === "fach" ? D.faecher[sp.j] : null;
    const bewerten = !!f && !(textOf(f, st) && !f.rows.some((r, k) => isMedien(bereiche(f)[k])));
    const k = (...x) => x.map((y) => `<kbd>${y}</kbd>`).join("");
    const zeilen = [
      [k("0", "…", "8"), "Bewertung setzen, weiter zur nächsten Zeile", bewerten],
      [k("N"), "nf eintragen (mit Begründung 1)", bewerten],
      [k("⇧", "N"), "nf mit nächster freier Nummer (nf 2 …)", bewerten],
      [k("G"), "ng eintragen", bewerten],
      [k("Entf"), "Bewertung löschen", bewerten],
      [k("↑", "↓"), "Zeile wechseln", bewerten],
      [k("Enter"), "fertig, nächstes Fach", bewerten],
      [k("Bild↓"), "nächstes Fach / Schritt", true],
      [k("Bild↑"), "voriges Fach / Schritt", true]];
    box.innerHTML = `<div class="khead"><b>⌨ Tastenkürzel</b><button class="kmin-btn" id="aKeysMin" title="einklappen">–</button></div>` +
      zeilen.map(([kk, t, an]) => `<div class="kr${an ? "" : " aus"}"><span class="kk">${kk}</span><span>${t}</span></div>`).join("") +
      `<div class="kn">${bewerten ? "Wirken, solange kein Textfeld ausgewählt ist. Die aktuelle Zeile ist umrandet." : "Bewertungstasten wirken im Schritt eines Fachs mit Kompetenztabelle."}</div>`;
    $("aKeysMin").onclick = (e) => { e.stopPropagation(); localStorage.setItem("zv7b:keysMin", "1"); renderKeys(sp, st); };
  }
  function renderAssistKeepScroll() { const y = window.scrollY; renderAssist(); window.scrollTo(0, y); }
  function nextFreeNf(st) { const u = nfUsed(st); let n = 1; while (u[n] || begrOf(st, n)) n++; return Math.min(n, NFMAX); }
  $("aMain").addEventListener("click", (e) => {
    const st = curSt(), steps = stepsFor(st), sp = steps[A.step];
    const b = e.target.closest("button,a"); if (!b) return;
    if (b.dataset.step != null) { A.step = +b.dataset.step; A.row = 0; A.txMode = null; renderAssist(); return; }
    if (b.dataset.gofach != null) { const i = steps.findIndex((x) => x.typ === "fach" && D.faecher[x.j].fach === b.dataset.gofach); if (i >= 0) { A.step = i; A.row = 0; A.txMode = null; renderAssist(); setTimeout(() => { const t = $("aMain").querySelector("textarea[data-begr]"); if (t) { t.scrollIntoView({ block: "center" }); t.focus(); } }, 50); } return; }
    if (b.id === "aPrev") { A.step--; A.row = 0; A.txMode = null; renderAssist(); return; }
    if (b.id === "aNext") { A.step++; A.row = 0; A.txMode = null; renderAssist(); return; }
    if (b.id === "aNextKid") { const i = D.students.indexOf(st); A.sid = D.students[i + 1].id; A.step = 0; A.row = 0; A.txMode = null; renderAssist(); return; }
    if (b.id === "aUeb") { e.preventDefault(); st.zeugnisBem = mergeBem(st); save(); renderAssist(); return; }
    if (b.dataset.modus) { A.txFach = sp.j; A.txMode = b.dataset.modus === "text"; if (!A.txMode && textOf(D.faecher[sp.j], st) && confirm("Den Text entfernen und wieder die Kompetenztabelle verwenden?")) { setText(D.faecher[sp.j], st, ""); save(); } else if (!A.txMode && textOf(D.faecher[sp.j], st)) A.txMode = true; renderAssist(); return; }
    if (b.dataset.w != null && sp.typ === "fach") {
      const row = b.closest(".krow"), k = +row.dataset.k, f = D.faecher[sp.j];
      let w = b.dataset.w;
      if (w === "nf") { const n = +row.querySelector("select[data-nfn]").value; w = n > 1 ? "nf " + n : "nf"; }
      A.row = k; setAndAdvance(f, st, k, w);
    }
  });
  $("aMain").addEventListener("change", (e) => {
    const st = curSt(), sp = stepsFor(st)[A.step], t = e.target;
    if (t.dataset.nfn != null) { const k = +t.closest(".krow").dataset.k, n = +t.value; A.row = k; setAndAdvance(D.faecher[sp.j], st, k, n > 1 ? "nf " + n : "nf"); return; }
    const hierFach = sp && sp.typ === "fach" ? D.faecher[sp.j].fach : null;
    if (t.dataset.bn) { if (t.value) { setBegr(st, +t.dataset.bn, t.value, hierFach); save(); renderAssistKeepScroll(); } return; }
    if (t.dataset.st) { st[t.dataset.st] = t.value.trim(); save(); renderAssistKeepScroll(); return; }
    if (t.dataset.aw) { setWahl(st, t.dataset.aw, t.value); save(); renderAssistKeepScroll(); return; }
    if (t.dataset.fehl) { const [b, k] = t.dataset.fehl.split("."); const v = t.value.trim(); st.fehl[+b][k] = v === "" ? "" : isNaN(+v) ? v : +v; save(); return; }
    if (t.dataset.begr) { setBegr(st, +t.dataset.begr, t.value.trim(), hierFach); save(); renderAssistKeepScroll(); return; }
    if (t.id === "aText") { setText(D.faecher[sp.j], st, t.value.trim()); save(); renderAssistKeepScroll(); return; }
    if (t.id === "aBem") { st.zeugnisBem = t.value.trim(); save(); renderAssistKeepScroll(); return; }
    if (t.id === "aNotiz") { st.notiz = t.value.trim(); save(); }
  });
  $("aMain").addEventListener("input", (e) => {
    const st = curSt(), sp = stepsFor(st)[A.step], t = e.target;
    if (t.dataset.akn != null) { noteFeld(t, true); setKopf(st, t.dataset.akn, t.value.trim()); save(); updateStepBtn(); return; }
    if (t.dataset.an != null || t.dataset.az != null) {
      const tr = t.closest("tr"), f = D.faecher[+tr.dataset.j];
      notenEingabe(f, st, t); nbRowUpdate(tr, f, st); save(); updateStepBtn(); return;
    }
    // laufend speichern, ohne neu zu zeichnen (Fokus bleibt im Feld)
    if (t.id === "aText") { setText(D.faecher[sp.j], st, t.value.trim()); save(); }
    else if (t.id === "aBem") { st.zeugnisBem = t.value.trim(); save(); }
    else if (t.dataset.begr) { setBegr(st, +t.dataset.begr, t.value.trim(), sp && sp.typ === "fach" ? D.faecher[sp.j].fach : null); save(); }
  });
  document.addEventListener("keydown", (e) => {
    if (tab !== "assist" || !D || !D.students.length) return;
    if (e.target.matches("textarea,input,select") || e.ctrlKey || e.metaKey || e.altKey) return;
    const st = curSt(), steps = stepsFor(st), sp = steps[A.step];
    if (e.key === "PageDown") { e.preventDefault(); if (A.step < steps.length - 1) { A.step++; A.row = 0; A.txMode = null; renderAssist(); } return; }
    if (e.key === "PageUp") { e.preventDefault(); if (A.step > 0) { A.step--; A.row = 0; A.txMode = null; renderAssist(); } return; }
    if (sp.typ !== "fach") return;
    const f = D.faecher[sp.j];
    if (textOf(f, st) && !f.rows.some((r, k) => isMedien(bereiche(f)[k]))) return;
    let w;
    if (/^[0-8]$/.test(e.key)) w = e.key;
    else if (e.key === "n" || e.key === "N") w = e.shiftKey ? "nf " + Math.max(2, nextFreeNf(st)) : "nf";
    else if (e.key === "g" || e.key === "G") w = "ng";
    else if (e.key === "Delete" || e.key === "Backspace") w = "";
    else if (e.key === "ArrowDown") { e.preventDefault(); A.row = Math.min(A.row + 1, f.rows.length - 1); renderAssistKeepScroll(); return; }
    else if (e.key === "ArrowUp") { e.preventDefault(); A.row = Math.max(A.row - 1, 0); renderAssistKeepScroll(); return; }
    else if (e.key === "Enter") { e.preventDefault(); if (A.step < steps.length - 1) { A.step++; A.row = 0; A.txMode = null; renderAssist(); } return; }
    else return;
    e.preventDefault();
    if (w === "nf 1") w = "nf";
    setAndAdvance(f, st, A.row, w);
  });
  function updateStepBtn() {
    const st = curSt(), b = $("aMain").querySelector(".steps button.on");
    if (b && stepsFor(st)[A.step].typ === "noten") b.className = "on" + (notenFalsch(st) ? " err" : notenOffen(st) ? "" : " ok");
  }
  function mergeBem(st) {
    const rest = (st.zeugnisBem || "").split("\n").filter((l) => !/^\s*\d+\)/.test(l)).join("\n").replace(/\s*-\/-\s*$/, "").trim();
    const lines = begrLines(st);
    return [...lines, ...(rest ? [rest] : [])].join("\n") + (lines.length || rest ? " -/-" : "");
  }

  // ------------------------------------------------------------------ Noten-Tab (Notenbuch je Fach)
  /** Eingabe einer Einzelnote (data-an / data-n = Leistung) oder Zeugnisnote (data-az / data-z) */
  function notenEingabe(f, st, t) {
    const nb = nbOf(f), v = t.value.trim();
    const spid = t.dataset.an || t.dataset.n;
    if (spid) {
      const w = (nb.werte[st.id] = nb.werte[st.id] || {});
      if (v) w[spid] = v; else delete w[spid];
      noteFeld(t);
    } else { noteFeld(t, true); if (v) nb.zeugnis[st.id] = v; else delete nb.zeugnis[st.id]; }
  }
  /** Durchschnitte einer Zeile neu anzeigen (ohne neu zu zeichnen, Fokus bleibt) */
  function nbRowUpdate(tr, f, st) {
    const sc = schnitt(f, st), vs = vorschlag(sc.ges);
    for (const el of tr.querySelectorAll("[data-gavg]")) { const g = sc.gr[+el.dataset.gavg]; el.textContent = g == null ? "" : "Ø " + fmtN(g); }
    const ges = tr.querySelector(".nges"); if (ges) ges.textContent = sc.ges == null ? "–" : fmtN(sc.ges);
    const z = tr.querySelector("[data-az],[data-z]");
    if (z) { z.placeholder = vs || "–"; z.classList.toggle("ov", !!z.value.trim() && z.value.trim() !== vs); }
    const nv = tr.querySelector(".nvs"); if (nv) nv.textContent = z && z.value.trim() && z.value.trim() !== vs && vs ? `berechnet: ${vs}` : "";
    const wo = tr.querySelector(".nwort"); if (wo) wo.textContent = V.notenWort(zeugnisNote(f, st));
    if (!tr.querySelector(".nges") && tr.querySelector(".vs")) tr.querySelector(".vs").textContent = vs;
  }
  let nFach = -1;
  function renderKopfnoten() {
    const K = kopfNamen();
    let h = `<thead><tr><th class="nmn">Name</th>${K.map((n) => `<th class="sum">${esc(n)}</th>`).join("")}<th class="sum">im Zeugnis</th></tr></thead><tbody>`;
    D.students.forEach((st, r) => {
      h += `<tr data-id="${st.id}"><td class="nmn"><b>${esc(st.nachname)}</b>, ${esc(st.vorname)}</td>${K.map((n, c) => `<td class="c"><input data-kn="${esc(n)}" data-r="${r}" data-c="${c}" value="${esc(kopfOf(st, n))}" class="${noteOk(kopfOf(st, n), true) ? "" : "bad"}"></td>`).join("")}<td class="nwort">${K.map((n) => esc(V.notenWort(kopfOf(st, n)) || "–")).join(" · ")}</td></tr>`;
    });
    $("nbTab").innerHTML = h + "</tbody>";
  }
  function renderNoten() {
    const fl = D.faecher.map((f, j) => ({ f, j }));
    if (nFach !== "k" && (nFach < 0 || !D.faecher[nFach])) nFach = "k";
    $("nbFach").innerHTML = `<option value="k"${nFach === "k" ? " selected" : ""}>Kopfnoten (${esc(kopfNamen().join(", "))})</option>` +
      fl.filter(({ f }) => !isSoz(f) || f.benotet).map(({ f, j }) => `<option value="${j}"${j === nFach ? " selected" : ""}>${esc(f.fach)}${benotet(f) ? "" : " (nicht im Zeugnis)"}</option>`).join("");
    document.body.classList.toggle("nb-kopf", nFach === "k");
    if (nFach === "k") { renderKopfnoten(); return; }
    const f = D.faecher[nFach]; if (!f) { $("nbTab").innerHTML = ""; return; }
    const nb = nbOf(f);
    const anz = nb.gruppen.map((g) => `${g.spalten.length} × ${g.name}`).join(", ");
    $("nbInfo").textContent = (benotet(f) ? "" : "erscheint nicht im Zeugnis · ") + (anz || "noch kein Aufbau festgelegt");
    const S = D.students;
    let h = `<thead><tr><th class="nmn" rowspan="2">Name</th>` + nb.gruppen.map((g, gi) => `<th class="gr" colspan="${g.spalten.length + 1}"><div class="gh"><b>${esc(g.name)}</b>${nb.gruppen.length > 1 ? ` <small title="Gewicht im Fach">×${esc(String(g.gewicht).replace(".", ","))}</small>` : ""}</div></th>`).join("") +
      `<th rowspan="2" class="sum">Ø</th><th rowspan="2" class="sum">Zeugnis-<br>note</th><th rowspan="2" class="sum">im Zeugnis</th></tr><tr>` +
      nb.gruppen.map((g, gi) => g.spalten.map((sp, si) => `<th class="sp">${esc(sp.name)}${+sp.gewicht !== 1 ? `<div><small>×${esc(String(sp.gewicht).replace(".", ","))}</small></div>` : ""}</th>`).join("") + `<th class="ga">Ø ${esc(g.name)}</th>`).join("") + `</tr></thead><tbody>`;
    S.forEach((st, r) => {
      const ok = notenGilt(f, st), w = nb.werte[st.id] || {};
      let c = 0;
      h += `<tr data-id="${st.id}" class="${ok ? "" : "na"}"><td class="nmn"><b>${esc(st.nachname)}</b>, ${esc(st.vorname)}</td>` +
        nb.gruppen.map((g, gi) => g.spalten.map((sp) => `<td class="c"><input data-n="${sp.id}" data-r="${r}" data-c="${c++}" value="${esc(w[sp.id] || "")}" class="${isNaN(noteZahl(w[sp.id])) ? "bad" : ""}"${ok ? "" : " disabled"}></td>`).join("") + `<td class="ga" data-gavg="${gi}"></td>`).join("") +
        `<td class="nges"></td><td class="c"><input data-z data-r="${r}" data-c="${c++}" value="${esc(zOverride(f, st))}" class="${noteOk(zOverride(f, st), true) ? "" : "bad"}"${ok ? "" : " disabled"} title="leer = gerundeter Durchschnitt; eigene Note oder Text (z. B. befreit) überschreibt ihn"></td><td class="nwort"></td></tr>`;
    });
    $("nbTab").innerHTML = h + "</tbody>";
    for (const tr of $("nbTab").querySelectorAll("tbody tr")) {
      const st = D.students.find((s) => s.id === tr.dataset.id);
      if (notenGilt(f, st)) nbRowUpdate(tr, f, st); else tr.querySelector(".nwort").textContent = "–";
    }
  }
  $("nbFach").addEventListener("change", () => { nFach = $("nbFach").value === "k" ? "k" : +$("nbFach").value; renderNoten(); });
  $("nbAdmin").addEventListener("click", () => { if (nFach === "k") return; AD.ziel = "klasse"; AD.fach = nFach; showTab("einst"); setTimeout(() => $("adCard").scrollIntoView({ behavior: "smooth" }), 50); });
  $("nbTab").addEventListener("input", (e) => {
    const t = e.target;
    if (t.dataset.kn != null) {
      const tr = t.closest("tr"), st = D.students.find((s) => s.id === tr.dataset.id);
      noteFeld(t, true); setKopf(st, t.dataset.kn, t.value.trim()); save();
      tr.querySelector(".nwort").textContent = kopfNamen().map((n) => V.notenWort(kopfOf(st, n)) || "–").join(" · ");
      return;
    }
    if (t.dataset.n == null && t.dataset.z == null) return;
    const tr = t.closest("tr"), f = D.faecher[nFach], st = D.students.find((s) => s.id === tr.dataset.id);
    notenEingabe(f, st, t); nbRowUpdate(tr, f, st); save();
  });
  $("nbTab").addEventListener("keydown", (e) => {
    const t = e.target; if (t.dataset.r == null) return;
    const mv = { ArrowDown: [1, 0], Enter: [1, 0], ArrowUp: [-1, 0] }[e.key] || (e.key === "ArrowRight" && t.selectionStart === t.value.length ? [0, 1] : e.key === "ArrowLeft" && t.selectionStart === 0 ? [0, -1] : null);
    if (!mv) return;
    const nx = $("nbTab").querySelector(`input[data-r="${+t.dataset.r + mv[0]}"][data-c="${+t.dataset.c + mv[1]}"]`);
    if (nx) { e.preventDefault(); nx.focus(); nx.select(); }
  });
  $("nbTab").addEventListener("focusin", (e) => { if (e.target.dataset.r != null) e.target.select(); });

  // ------------------------------------------------------------------ Bemerkungen
  function renderBem() {
    $("bTab").innerHTML = `<thead><tr><th style="width:170px">Name</th><th style="width:30%">Begründungen (automatisch)</th><th>Zeugnisbemerkung</th><th style="width:170px">Notiz (intern)</th><th style="width:170px">Prüfung</th></tr></thead><tbody>` +
      D.students.map((s) => {
        const pr = bemPruefung(s), lines = begrLines(s);
        return `<tr data-id="${s.id}"><td><b>${esc(s.nachname)}</b>, ${esc(s.vorname)}</td>
          <td class="auto">${esc(lines.join("\n")) || "–"}${lines.length ? `<br><a href="#" data-ueb>übernehmen</a>` : ""}</td>
          <td><textarea data-bem placeholder="leer = „- keine –“">${esc(s.zeugnisBem)}</textarea></td>
          <td class="auto">${esc(s.notiz) || "–"}</td>
          <td class="${pr.level === "ok" ? "bok" : "berr"}">${pr.level === "ok" ? "✓" : "⚠ " + esc(pr.text)}</td></tr>`;
      }).join("") + "</tbody>";
  }
  $("bTab").addEventListener("change", (e) => {
    if (e.target.dataset.bem == null) return;
    const st = D.students.find((s) => s.id === e.target.closest("tr").dataset.id);
    st.zeugnisBem = e.target.value.trim(); save(); renderBem();
  });
  $("bTab").addEventListener("click", (e) => {
    if (e.target.dataset.ueb == null) return;
    e.preventDefault();
    const st = D.students.find((s) => s.id === e.target.closest("tr").dataset.id);
    st.zeugnisBem = mergeBem(st); save(); renderBem();
  });
  $("bAlle").addEventListener("click", () => {
    let n = 0;
    for (const st of D.students) if (!norm(st.zeugnisBem) && begrLines(st).length) { st.zeugnisBem = mergeBem(st); n++; }
    save(); renderBem(); alert(`${n} Bemerkung${n === 1 ? "" : "en"} ergänzt.`);
  });

  // ------------------------------------------------------------------ Zeugnisse (eingebauter Generator)
  let zeugMap = null;
  async function openZeugnisse() {
    if (!dirtyZeug && window.ZG.state.excel) return;
    const bytes = await toXlsx(true);
    zeugMap = null;
    await window.ZG.loadExcel(new File([bytes], dateiname()));
    dirtyZeug = false;
  }
  // Nach dem Laden: Daten kommen aus der Eingabe, alte Änderungen im Generator verwerfen (Fächerauswahl bleibt)
  window.ZG_afterLoad = (state) => {
    for (const o of Object.values(state.ov || {})) { delete o.werte; delete o.bemerkung; }
    zeugMap = new Map(state.excel.sheets.map((sh, j) => [sh.name, j]));
  };
  // Änderungen im Generator (Wert neben der Vorschau, Bemerkung) zurück in die Daten
  window.ZG_onOv = (state) => {
    if (!zeugMap) return;
    for (const st of state.excel.students) {
      const o = state.ov[window.ZG.sid(st)]; if (!o) continue;
      const me = D.students.find((s) => s.nachname === st.nachname && s.vorname === st.vorname); if (!me) continue;
      for (const [key, v] of Object.entries(o.werte || {})) {
        const i = key.lastIndexOf("|"), j = zeugMap.get(key.slice(0, i)), k = +key.slice(i + 1) - 6;
        if (j == null || !D.faecher[j] || k < 0 || k >= D.faecher[j].rows.length) continue;
        const w = normWert(v); setWert(D.faecher[j], me, k, w === null ? String(v).trim() : w);
      }
      if (o.bemerkung != null) me.zeugnisBem = o.bemerkung.trim();
    }
    const keep = dirtyZeug; save(); dirtyZeug = keep; // Generator zeigt die Änderung schon an
  };

  /** Gibt es für dieses Kind eine unplausible Note? */
  const notenFalsch = (st) => kopfNamen().some((n) => !noteOk(kopfOf(st, n), true)) ||
    D.faecher.some((f) => f.nb && notenGilt(f, st) && (!noteOk(zOverride(f, st), true) || f.nb.gruppen.some((g) => g.spalten.some((sp) => !noteOk((f.nb.werte[st.id] || {})[sp.id])))));
  $("eLayout").addEventListener("click", () => window.ZG.openLayout());
  /** Zusätzliche Einträge für die Prüfliste: unplausible Noten (Einzel-, Zeugnis- und Kopfnoten) */
  window.ZG_extraMsgs = () => {
    if (!D) return [];
    const out = [];
    for (const st of D.students) {
      const who = `${st.vorname} ${st.nachname}`, zst = { nachname: st.nachname, vorname: st.vorname };
      for (const n of kopfNamen()) { const v = kopfOf(st, n); if (!noteOk(v, true)) out.push({ level: "error", ziel: { typ: "note", st: zst }, text: `${who} · Kopfnote ${n}: „${v}“ ist keine gültige Note (1–6).` }); }
      D.faecher.forEach((f, j) => {
        if (!f.nb || !notenGilt(f, st)) return;
        const w = f.nb.werte[st.id] || {}, schlecht = [];
        for (const g of f.nb.gruppen) for (const sp of g.spalten) if (!noteOk(w[sp.id])) schlecht.push(`${sp.name} „${w[sp.id]}“`);
        if (schlecht.length) out.push({ level: "error", ziel: { typ: "note", st: zst, fach: f.fach }, text: `${who} · ${f.fach}: keine gültige Note (1–6): ${schlecht.join(", ")}.` });
        const z = zOverride(f, st);
        if (!noteOk(z, true)) out.push({ level: "error", ziel: { typ: "note", st: zst, fach: f.fach }, text: `${who} · ${f.fach}: Zeugnisnote „${z}“ ist keine gültige Note (1–6).` });
      });
    }
    return out;
  };
  /** Prüfliste (Reiter Zeugnisse): Klick auf einen Eintrag springt in den Assistenten an die Stelle, an der man es ändert. */
  window.ZG_onMsg = (z) => {
    const st = z.st && D.students.find((s) => s.nachname === z.st.nachname && s.vorname === z.st.vorname);
    if (!st) return false;
    const steps = stepsFor(st);
    let j = zeugMap && z.sheet ? zeugMap.get(z.sheet) : null;
    if (j == null && z.fach) j = D.faecher.findIndex((f) => f.fach === z.fach);
    const fachStep = j != null && j >= 0 ? steps.findIndex((x) => x.typ === "fach" && x.j === j) : -1;
    let step = 0, row = 0, fokus = null;
    if (z.typ === "note") { step = steps.findIndex((x) => x.typ === "noten"); fokus = "input.bad"; }
    else if (z.typ === "bem") { step = steps.findIndex((x) => x.typ === "bem"); fokus = "#aBem"; }
    else if (z.typ === "begr") {
      if (fachStep >= 0) { step = fachStep; fokus = "textarea[data-begr]"; }
      else { step = steps.findIndex((x) => x.typ === "begr"); }
    } else if (z.typ === "wert" && fachStep >= 0) { step = fachStep; row = z.row != null ? Math.max(0, z.row - 6) : 0; fokus = "row"; }
    A.sid = st.id; A.step = Math.max(0, step); A.row = row; A.txMode = null;
    showTab("assist");
    setTimeout(() => {
      const el = fokus === "row" ? $("aMain").querySelector(`.krow[data-k="${row}"]`) : fokus ? $("aMain").querySelector(fokus) : null;
      if (el) { el.scrollIntoView({ block: "center" }); if (el.focus && fokus !== "row") el.focus(); }
      else window.scrollTo(0, 0);
    }, 60);
    return true;
  };

  // ------------------------------------------------------------------ JSON: Stand speichern / Datenbank-Datei verknüpfen
  const DBTYP = "Zeugnis-Tool V7 – Datenbank";
  function stand() {
    return { typ: DBTYP, version: 1, gespeichert: new Date().toISOString(), daten: D,
      einstellungen: { vorlagen: E.vorlagen, textbausteine: E.textbausteine, listen: E.listen, noten: E.noten, generator: window.ZG.getSettings(), bilder: window.ZG.getImages() } };
  }
  async function ausStand(j) {
    if (!j || j.typ !== DBTYP || !j.daten) throw new Error("Das ist keine Datenbank-Datei des Zeugnis-Tools.");
    D = j.daten;
    const e = j.einstellungen;
    if (e) {
      if (Array.isArray(e.vorlagen)) E.vorlagen = e.vorlagen;
      if (Array.isArray(e.textbausteine)) E.textbausteine = e.textbausteine;
      if (e.listen) E.listen = Object.assign(eStd().listen, e.listen);
      if (e.noten) E.noten = Object.assign(eStd().noten, e.noten);
      eSave();
      if (e.generator) window.ZG.setSettings(Object.assign(window.ZG.getSettings(), e.generator));
      if (e.bilder) { await window.ZG.setImage("wappen", e.bilder.wappen || null); await window.ZG.setImage("logo", e.bilder.logo || e.bilder.lina || null); }
    }
    try { localStorage.setItem(LSKEY, JSON.stringify(D)); } catch (err) {}
    dirtyZeug = true;
  }
  const idb = (mode, fn) => new Promise((res, rej) => {
    const r = indexedDB.open("zv7b", 1);
    r.onupgradeneeded = () => r.result.createObjectStore("kv");
    r.onsuccess = () => { try { const tx = r.result.transaction("kv", mode); const q = fn(tx.objectStore("kv")); tx.oncomplete = () => res(q && q.result); tx.onerror = () => rej(tx.error); } catch (e) { rej(e); } };
    r.onerror = () => rej(r.error);
  });
  const fsOk = typeof window.showSaveFilePicker === "function";
  let DB = { h: null, ok: false, mod: 0, t: null, zeit: null, fehler: "" };
  const DBTYPES = [{ description: "Zeugnis-Datenbank (JSON)", accept: { "application/json": [".json"] } }];
  async function dbMerken(h) { try { await idb("readwrite", (st) => (h ? st.put(h, "db") : st.delete("db"))); } catch (e) {} }
  function dbAnzeige() {
    const b = $("bDb"), z = (d) => d.toLocaleTimeString("de-DE", { hour: "2-digit", minute: "2-digit" });
    b.hidden = !DB.h;
    if (DB.h) {
      b.textContent = DB.fehler ? `⚠ ${DB.h.name}` : DB.ok ? `Datenbank: ${DB.h.name}${DB.zeit ? " ✓ " + z(DB.zeit) : ""}` : `Datenbank „${DB.h.name}“ verbinden`;
      b.title = DB.fehler ? "Speichern in die Datenbank fehlgeschlagen: " + DB.fehler : DB.ok ? "Jede Änderung wird automatisch in diese Datei gespeichert." : "Nach dem Neuladen muss der Browser einmal um Erlaubnis fragen.";
      b.classList.toggle("warn", !!DB.fehler || !DB.ok);
    }
    if ($("dbStat")) $("dbStat").innerHTML = !fsOk ? "Dieser Browser kann keine Datei dauerhaft verknüpfen (bitte Edge oder Chrome). „Stand als JSON speichern“ und „JSON öffnen“ gehen trotzdem." :
      DB.h ? `Verknüpft mit <b>${esc(DB.h.name)}</b>${DB.ok ? (DB.zeit ? ` · zuletzt gespeichert ${z(DB.zeit)}` : "") : " · noch nicht verbunden (Knopf oben rechts)"}${DB.fehler ? ` · <span class="berr">${esc(DB.fehler)}</span>` : ""}` : "Keine Datenbank-Datei verknüpft. Die Daten liegen nur in diesem Browser.";
    for (const id of ["dbNeu", "dbVerk"]) $(id).hidden = !fsOk;
    $("dbLos").hidden = !DB.h;
  }
  // Mehrere Personen an derselben Datei: Dreiwege-Zusammenführung (Basis = Stand beim letzten Abgleich mit der Datei)
  const J = (x) => JSON.stringify(x);
  const kopie = (x) => (x === undefined ? undefined : JSON.parse(JSON.stringify(x)));
  const kern = (st) => kopie({ daten: st.daten, einstellungen: st.einstellungen });
  /** Führt lokale und fremde Änderungen zusammen. k zählt Felder, die auf beiden Seiten verschieden geändert wurden (dort gilt lokal). */
  function merge3(b, l, r, k, pfad) {
    if (J(l) === J(r)) return l;
    if (J(l) === J(b)) return r;
    if (J(r) === J(b)) return l;
    const obj = (x) => !!x && typeof x === "object" && !Array.isArray(x);
    if (obj(l) && obj(r)) {
      const out = {}, B = obj(b) ? b : {};
      for (const key of new Set([...Object.keys(r), ...Object.keys(l)])) {
        if (key === "geaendert") { out[key] = Math.max(+l[key] || 0, +r[key] || 0); continue; }
        const v = merge3(B[key], l[key], r[key], k, pfad + "." + key);
        if (v !== undefined) out[key] = v;
      }
      return out;
    }
    const idOf = (x) => (x && typeof x === "object" ? (x.id != null ? "i:" + x.id : x.fach != null ? "f:" + x.fach : undefined) : undefined);
    if (Array.isArray(l) && Array.isArray(r) && [...l, ...r].every((x) => idOf(x) !== undefined)) {
      // Listen mit Kennung (Schüler:innen, Fächer, Teilbereiche, Leistungen): je Eintrag zusammenführen
      const mp = (a) => new Map((Array.isArray(a) ? a : []).filter((x) => idOf(x) !== undefined).map((x) => [idOf(x), x]));
      const mb = mp(b), ml = mp(l), mr = mp(r), out = [];
      for (const id of [...r.map(idOf), ...l.map(idOf).filter((x) => !mr.has(x))]) {
        const v = merge3(mb.get(id), ml.get(id), mr.get(id), k, pfad + "[" + id + "]");
        if (v !== undefined) out.push(v);
      }
      return out;
    }
    if (Array.isArray(l) && Array.isArray(r) && [...l, ...r].every((x) => x === null || typeof x !== "object")) {
      // einfache Listen (Bewertungen einer Person in einem Fach): Feld für Feld
      const B = Array.isArray(b) ? b : [];
      return Array.from({ length: Math.max(l.length, r.length) }, (x, i) => { const v = merge3(B[i], l[i], r[i], k, pfad + "[" + i + "]"); return v === undefined ? "" : v; });
    }
    k.n++; if (k.felder.length < 5) k.felder.push(pfad);
    return l;
  }
  async function dbBasis(st) { DB.basis = kern(st); try { await idb("readwrite", (x) => x.put(J(DB.basis), "basis")); } catch (e) {} }
  /** Stand übernehmen, ohne unveränderte Einstellungen neu zu setzen (sonst flackern Bilder) */
  async function standAnwenden(st) {
    const alt = stand();
    D = st.daten;
    const e = st.einstellungen || {}, a = alt.einstellungen;
    if (J([e.vorlagen, e.textbausteine, e.listen, e.noten]) !== J([a.vorlagen, a.textbausteine, a.listen, a.noten])) {
      if (Array.isArray(e.vorlagen)) E.vorlagen = e.vorlagen;
      if (Array.isArray(e.textbausteine)) E.textbausteine = e.textbausteine;
      if (e.listen) E.listen = Object.assign(eStd().listen, e.listen);
      if (e.noten) E.noten = Object.assign(eStd().noten, e.noten);
      eSave();
    }
    if (e.generator && J(e.generator) !== J(a.generator)) window.ZG.setSettings(Object.assign(window.ZG.getSettings(), e.generator));
    if (e.bilder && J(e.bilder) !== J(a.bilder)) { await window.ZG.setImage("wappen", e.bilder.wappen || null); await window.ZG.setImage("logo", e.bilder.logo || e.bilder.lina || null); }
    try { localStorage.setItem(LSKEY, JSON.stringify(D)); } catch (err) {}
    dirtyZeug = true;
  }
  /** Ansicht nach fremden Änderungen auffrischen (nicht, während jemand tippt) */
  function ansichtAuffrischen() {
    const a = document.activeElement;
    if (a && a.matches && a.matches("input,textarea,select") && !a.closest("#tab-start")) { DB.auffrischen = true; return; }
    DB.auffrischen = false;
    if (tab !== "zeug") { const y = window.scrollY; showTab(D ? tab : "start"); window.scrollTo(0, y); }
  }
  async function dbSchreibenRoh(st) {
    const w = await DB.h.createWritable(); await w.write(JSON.stringify(st, null, 1)); await w.close();
    DB.zeit = new Date(); DB.fehler = "";
    // Basis bleibt der zuletzt GELESENE Stand: Hat jemand im selben Moment überschrieben, werden die eigenen
    // Änderungen beim nächsten Abgleich erneut eingearbeitet. DB.mod = 0 erzwingt, dass die Datei neu gelesen wird.
    DB.mod = 0;
    if (!DB.basis) await dbBasis(st);
    // kurz danach nachsehen, ob jemand gleichzeitig gespeichert hat
    clearTimeout(DB.nach); DB.nach = setTimeout(() => dbSync(true), 2500);
  }
  /** Abgleich mit der Datei: fremde Änderungen übernehmen, eigene hineinschreiben. nurLesen = nur nachsehen (Zeitgeber).
      Ob jemand anders gespeichert hat, wird am Inhalt erkannt (Vergleich mit der Basis = zuletzt gemeinsamer Stand). */
  async function dbSync(nurLesen) {
    if (!DB.h || !DB.ok || !D) return;
    if (DB.busy) { DB.nochmal = DB.nochmal === "s" || !nurLesen ? "s" : "l"; return; }
    DB.busy = true;
    try {
      const f = await DB.h.getFile();
      const lokal = stand();
      const lokalGeaendert = !DB.basis || J(kern(lokal)) !== J(DB.basis);
      const unveraendert = DB.basis && DB.mod && f.lastModified === DB.mod && (f.size === undefined || f.size === DB.size);
      if (unveraendert) { if (lokalGeaendert && !nurLesen) await dbSchreibenRoh(lokal); }
      else {
        const txt = await f.text(), r = txt.trim() ? JSON.parse(txt) : null;
        if (r && r.typ === DBTYP && r.daten) {
          const rk = kern(r);
          if (DB.basis && J(rk) === J(DB.basis)) {
            // Datei unverändert (nur neu gespeichert): eigene Änderungen schreiben
            DB.mod = f.lastModified; DB.size = f.size;
            if (lokalGeaendert && !nurLesen) await dbSchreibenRoh(lokal);
          } else {
            const k = { n: 0, felder: [] };
            const m = lokalGeaendert && DB.basis ? merge3(DB.basis, kern(lokal), rk, k, "") : rk;
            const neuHier = J(m) !== J(kern(lokal));
            if (neuHier) { await standAnwenden(Object.assign({}, r, m)); ansichtAuffrischen(); }
            DB.mod = f.lastModified; DB.size = f.size;
            if (J(m) === J(rk)) { await dbBasis(r); DB.zeit = new Date(f.lastModified); DB.fehler = ""; }
            else await dbSchreibenRoh(stand());
            if (k.n) info(`⚠ ${k.n} Angabe${k.n === 1 ? " wurde" : "n wurden"} gleichzeitig hier und von jemand anderem geändert – es gilt der Stand aus diesem Fenster`);
            else if (neuHier) info("Änderungen anderer übernommen " + new Date().toLocaleTimeString("de-DE", { hour: "2-digit", minute: "2-digit" }));
          }
        } else if (!nurLesen) await dbSchreibenRoh(lokal);
      }
    } catch (e) { DB.fehler = e.message || String(e); }
    DB.busy = false;
    dbAnzeige();
    if (DB.nochmal) { const n = DB.nochmal; DB.nochmal = null; await dbSync(n === "l"); }
  }
  const dbSchreiben = (force) => (force ? (async () => { try { await dbSchreibenRoh(stand()); } catch (e) { DB.fehler = e.message; } dbAnzeige(); })() : dbSync(false));
  async function dbLaden() {
    const f = await DB.h.getFile(), txt = await f.text();
    if (txt.trim()) { const j = JSON.parse(txt); await ausStand(j); await dbBasis(j); }
    DB.mod = f.lastModified; DB.size = f.size; DB.zeit = new Date(f.lastModified); DB.fehler = "";
    dbAnzeige(); showTab(D ? (tab === "start" ? "schueler" : tab) : "start");
  }
  /** Verbinden nach dem Neuladen: mit gespeicherter Basis zusammenführen, sonst neuerer Stand gewinnt */
  async function dbVerbinden() {
    if ((await DB.h.requestPermission({ mode: "readwrite" })) !== "granted") return;
    DB.ok = true;
    if (DB.basis && D) { DB.mod = 0; await dbSync(false); showTab(tab); return; }
    const f = await DB.h.getFile(), txt = await f.text();
    const j = txt.trim() ? JSON.parse(txt) : null;
    const dateiZeit = j ? Date.parse(j.gespeichert) || f.lastModified : 0, lokal = (D && D.geaendert) || 0;
    if (j && lokal > dateiZeit + 2000 && !confirm(`In diesem Browser gibt es neuere Änderungen als in „${DB.h.name}“.\n\nOK = Stand aus der Datei laden\nAbbrechen = Browser-Stand in die Datei schreiben`)) { await dbSchreiben(true); return; }
    if (j) await dbLaden(); else await dbSchreiben(true);
  }
  // alle 10 Sekunden nachsehen, ob jemand anderes gespeichert hat
  setInterval(() => { if (DB.h && DB.ok && !document.hidden) dbSync(true); if (DB.auffrischen) ansichtAuffrischen(); }, 10000);
  // aufgeschobene Auffrischung nachholen, sobald das Eingabefeld verlassen wird
  document.addEventListener("focusout", () => { if (DB.auffrischen) setTimeout(() => { if (DB.auffrischen) ansichtAuffrischen(); }, 300); });
  document.addEventListener("visibilitychange", () => { if (!document.hidden && DB.h && DB.ok) dbSync(true); });
  $("bDb").addEventListener("click", async () => {
    try { if (DB.h && !DB.ok) await dbVerbinden(); else showTab("start"); } catch (e) { alert("Verbinden fehlgeschlagen: " + e.message); }
  });
  $("dbDown").addEventListener("click", () => {
    if (!D) { alert("Es ist noch keine Klasse angelegt."); return; }
    const d = new Date(), ts = `${d.getFullYear()}-${String(d.getMonth() + 1).padStart(2, "0")}-${String(d.getDate()).padStart(2, "0")}_${String(d.getHours()).padStart(2, "0")}${String(d.getMinutes()).padStart(2, "0")}`;
    download(new TextEncoder().encode(JSON.stringify(stand(), null, 1)), `Zeugnisse_${(D.klasse || "Klasse").replace(/[\\/:*?"<>|\s]+/g, "_")}_${ts}.json`, "application/json");
  });
  $("dbIn").addEventListener("change", async (e) => {
    const f = e.target.files[0]; e.target.value = ""; if (!f || !confirmReplace()) return;
    try { await ausStand(JSON.parse(await readText(f))); save(true); alert(`Stand geladen: Klasse ${D.klasse || ""}, ${D.students.length} Schüler:innen.`); showTab("schueler"); }
    catch (err) { alert("JSON konnte nicht geladen werden: " + err.message); }
  });
  $("dbNeu").addEventListener("click", async () => {
    if (!D) { alert("Bitte zuerst eine Klasse anlegen oder öffnen."); return; }
    try {
      const h = await window.showSaveFilePicker({ suggestedName: `Zeugnisse_${(D.klasse || "Klasse").replace(/[\\/:*?"<>|\s]+/g, "_")}.json`, types: DBTYPES });
      DB = { h, ok: true, mod: 0, t: null, zeit: null, fehler: "", basis: null }; await dbMerken(h); await dbSchreiben(true);
    } catch (e) { if (e.name !== "AbortError") alert("Datei konnte nicht angelegt werden: " + e.message); }
  });
  $("dbVerk").addEventListener("click", async () => {
    try {
      const [h] = await window.showOpenFilePicker({ types: DBTYPES });
      if ((await h.requestPermission({ mode: "readwrite" })) !== "granted") return;
      const txt = await (await h.getFile()).text();
      if (txt.trim()) { const j = JSON.parse(txt); if (j.typ !== DBTYP) throw new Error("Das ist keine Datenbank-Datei des Zeugnis-Tools."); if (!confirmReplace()) return; }
      DB = { h, ok: true, mod: 0, t: null, zeit: null, fehler: "", basis: null }; await dbMerken(h);
      if (txt.trim()) await dbLaden(); else await dbSchreiben(true);
    } catch (e) { if (e.name !== "AbortError") alert("Datei konnte nicht verknüpft werden: " + e.message); }
  });
  $("dbLos").addEventListener("click", async () => {
    if (!confirm("Verknüpfung lösen? Die Datei bleibt unverändert, weitere Änderungen landen nur noch im Browser.")) return;
    DB = { h: null, ok: false, mod: 0, t: null, zeit: null, fehler: "", basis: null }; await dbMerken(null); try { await idb("readwrite", (x) => x.delete("basis")); } catch (e) {} dbAnzeige();
  });
  (async () => {
    try {
      const h = await idb("readonly", (st) => st.get("db"));
      if (h) {
        DB.h = h;
        try { const b = await idb("readonly", (st) => st.get("basis")); if (b) DB.basis = JSON.parse(b); } catch (e) {}
        DB.ok = (await h.queryPermission({ mode: "readwrite" })) === "granted";
        if (DB.ok) { DB.mod = 0; dbSync(false); }
      }
    } catch (e) {}
    dbAnzeige();
  })();

  // ------------------------------------------------------------------ Start
  document.body.classList.add("bmode");
  document.title = "Zeugnis-Tool V7 (Browser) · Innovation2Didactics";
  load();
  showTab(D ? "assist" : "start");
  if (D) info("Daten aus diesem Browser geladen");
  window.addEventListener("beforeunload", () => { if (D) save(true); });
})();
