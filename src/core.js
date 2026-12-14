/* Zeugnis-Generator V6 – Kernlogik (läuft komplett im Browser, offline).
 * Eingabe: Lehrer-Excel (ein Blatt pro Fach + Hinweise-Blatt) und Word-Vorlagen.
 * Ausgabe: ein .docx pro Schüler:in.
 * Prinzip: Das Excel ist die Wahrheit für Kompetenztexte und Anzahl der Zeilen.
 * Die Word-Vorlage liefert nur Layout. Zeilen werden per Textähnlichkeit
 * zugeordnet; neue Zeilen werden eingefügt, entfallene entfernt.
 */
(function (global) {
  "use strict";

  const W = "http://schemas.openxmlformats.org/wordprocessingml/2006/main";
  const BLUE = "5B9BD5";
  const WHITE = "FFFFFF";
  const MATCH_THRESHOLD = 0.5;

  // ---------------------------------------------------------------- Hilfen
  const norm = (s) =>
    String(s == null ? "" : s)
      .replace(/ /g, " ")
      .replace(/\s+/g, " ")
      .trim();
  const key = (s) => norm(s).toLowerCase();

  function simText(s) {
    return key(s)
      .replace(/\.\.\.|…/g, " ")
      .replace(/[^a-zäöüß0-9 ]/g, " ")
      .replace(/\s+/g, " ")
      .trim();
  }
  function trigrams(s) {
    const t = " " + simText(s) + " ";
    const m = new Map();
    for (let i = 0; i < t.length - 2; i++) {
      const g = t.substr(i, 3);
      m.set(g, (m.get(g) || 0) + 1);
    }
    return m;
  }
  function similarity(a, b) {
    const A = a instanceof Map ? a : trigrams(a);
    const B = b instanceof Map ? b : trigrams(b);
    let inter = 0, na = 0, nb = 0;
    for (const [g, c] of A) { na += c; if (B.has(g)) inter += Math.min(c, B.get(g)); }
    for (const c of B.values()) nb += c;
    return na + nb === 0 ? 0 : (2 * inter) / (na + nb);
  }

  // ---------------------------------------------------------------- Excel
  function findHeaderCol(row, pred) {
    for (let c = 0; c < row.length; c++) if (pred(key(row[c]))) return c;
    return -1;
  }

  function parseRating(v) {
    if (v === null || v === undefined || (typeof v === "string" && norm(v) === ""))
      return { kind: "empty", raw: "" };
    if (typeof v === "number") {
      if (Number.isInteger(v) && v >= 0 && v <= 8) return { kind: "value", value: v, raw: String(v) };
      return { kind: "invalid", raw: String(v) };
    }
    const s = key(v);
    // Grundwert + optionale Fußnote (z. B. "5 *1", "5*1,3", "nf 1)", "nf*")
    const m = s.match(/^([0-8]|n\s*f|n\s*g)\s*([*\d][\s*\d,;)]*)?$/);
    if (m) {
      const base = m[1].replace(/\s/g, "");
      const footnote = m[2] ? m[2].replace(/\s/g, "") : null;
      if (base === "nf") return { kind: "nf", footnote, raw: norm(v) };
      if (base === "ng") return { kind: "ng", footnote, raw: norm(v) };
      return { kind: "value", value: +base, footnote, raw: norm(v) };
    }
    return { kind: "invalid", raw: norm(v) };
  }

  function parseExcel(XLSX, data) {
    const wb = XLSX.read(data, { type: "array" });
    const result = { students: [], sheets: [], infoSheet: null, messages: [] };

    let bemAoa = null, bemName = "", notenAoa = null;
    for (const name of wb.SheetNames) {
      const aoa = XLSX.utils.sheet_to_json(wb.Sheets[name], { header: 1, raw: true, defval: null, blankrows: true });
      // V7-nf-Vorlage: Hilfsblätter ohne Zeugnisinhalt, Blatt „Bemerkungen“ (Zeugnisbemerkung je Kind)
      if (/^(kontrolle|nf-liste|textbausteine nf)$/i.test(norm(name))) continue;
      if (/^bemerkungen$/i.test(norm(name))) { bemAoa = aoa; bemName = name; continue; }
      // Noten: Blatt „Noten“ (Zeugnisart je Kind + Zeugnisnoten), „Notenbuch“ (Einzelnoten, nur Browser-Version)
      if (/^notenbuch$/i.test(norm(name))) continue;
      if (/^noten$/i.test(norm(name))) { notenAoa = aoa; continue; }
      // Hinweise-Blatt: Zeile mit "Name" und "Vorname"
      let infoRow = -1;
      for (let r = 0; r < Math.min(aoa.length, 15); r++) {
        const row = aoa[r] || [];
        if (findHeaderCol(row, (x) => x === "vorname") >= 0 && findHeaderCol(row, (x) => x === "name") >= 0) { infoRow = r; break; }
      }
      if (infoRow >= 0) { result.infoSheet = parseInfoSheet(name, aoa, infoRow, result.messages); continue; }

      // Fachblatt: Zeile mit Zelle "Kompetenz"
      let hdr = -1, textCol = -1;
      for (let r = 0; r < Math.min(aoa.length, 15); r++) {
        const c = findHeaderCol(aoa[r] || [], (x) => /^kompetenz/.test(x));
        if (c >= 0) { hdr = r; textCol = c; break; }
      }
      if (hdr < 1) { result.messages.push({ level: "info", text: `Blatt „${name}“ übersprungen (keine Spalte „Kompetenz“ gefunden).` }); continue; }

      const lastRow = aoa[hdr - 1] || [], firstRow = aoa[hdr] || [];
      const cols = [];
      const width = Math.max(lastRow.length, firstRow.length);
      for (let c = textCol + 1; c < width; c++) {
        const nach = norm(lastRow[c]), vor = norm(firstRow[c]);
        if (!/[a-zäöüß]/i.test(nach + vor)) continue;
        if (/^bemerk/i.test(nach) || /^bemerk/i.test(vor) || /^spalte\d*$/i.test(nach)) continue;
        cols.push({ col: c, nachname: nach, vorname: vor });
      }
      const bereichCol = textCol - 1;
      const comps = [];
      let remarks = null, remarksAt = -1, bereich = "";
      for (let r = hdr + 1; r < aoa.length; r++) {
        const row = aoa[r] || [];
        const t = row[textCol];
        if (typeof t === "string" && /^bemerkung/i.test(norm(t))) { remarks = row; remarksAt = r; break; }
        if (bereichCol >= 0 && typeof row[bereichCol] === "string" && norm(row[bereichCol])) bereich = norm(row[bereichCol]);
        if (typeof t !== "string") continue;
        const text = norm(t);
        if ((text.match(/[a-zäöüß]/gi) || []).length < 3) continue;
        comps.push({ text, bereich, excelRow: r + 1, values: cols.map((c) => row[c.col]), tri: trigrams(text) });
      }
      // nf-Vorlage: Zeilen „nf-Begründung 1/2/3“ (je Schülerspalte) nach „Bemerkungen“
      const begr = {};
      let texte = null, textRow = -1;
      const ptext = (v) => String(v == null ? "" : v).replace(/\r\n?/g, "\n").split("\n").map(norm).join("\n").replace(/\n{3,}/g, "\n\n").trim();
      if (remarksAt >= 0) for (let r = remarksAt + 1; r < aoa.length; r++) {
        const lab = norm((aoa[r] || [])[textCol]);
        const m = lab.match(/^nf-begr(ü|ue)ndung\s*(\d+)/i);
        if (m) begr[+m[2]] = cols.map((c) => norm((aoa[r] || [])[c.col]));
        // V7: „Text statt Tabelle“ (z. B. Fördergutachten) ersetzt im Zeugnis die Kompetenztabelle dieses Fachs
        else if (/^text statt tabelle/i.test(lab)) { texte = cols.map((c) => ptext((aoa[r] || [])[c.col])); textRow = r + 1; }
      }
      // V7: ausdrückliche Fachangabe („Fach:“ | Name) oberhalb der Kopfzeile
      let fach = "";
      for (let r = 0; r < hdr - 1 && !fach; r++) {
        const row = aoa[r] || [];
        for (let c = 0; c < row.length; c++) {
          if (/^fach\s*:?$/.test(key(row[c]))) { for (let d = c + 1; d < row.length; d++) if (norm(row[d])) { fach = norm(row[d]); break; } break; }
        }
      }
      const title = fach || name.replace(/^\s*\d+\s*[a-z]?\s*_?\s*/i, "").replace(/^\s*HJZ\s*/i, "").replace(/\s+(H?JZ)\s*$/i, "").trim();
      result.sheets.push({
        name, title, cols, comps, explicit: !!fach, begr: Object.keys(begr).length ? begr : null, texte, textRow,
        remarks: remarks ? cols.map((c) => norm(remarks[c.col])) : cols.map(() => ""),
      });
    }

    if (!result.infoSheet) {
      result.messages.push({ level: "error", text: "Kein Blatt mit Schülerliste gefunden (Spalten „Name“ und „Vorname“)." });
      return result;
    }
    result.students = result.infoSheet.students;
    if (bemAoa) applyBemerkungen(bemAoa, result, bemName);
    if (notenAoa) applyNoten(notenAoa, result);
    return result;
  }

  const zbText = (v) => {
    const t = String(v == null ? "" : v).replace(/\r\n?/g, "\n").split("\n").map(norm).join("\n").replace(/\n{3,}/g, "\n\n").trim();
    return /^[-–]?\s*keine\s*[-–]?$/i.test(t) ? "" : t;
  };

  /** Zeugnisart je Kind: Kompetenzen (Standard), Noten oder beides. */
  function zeugnisTyp(v) {
    const t = key(v);
    if (!t) return "kompetenz";
    if (/beid|und|\+/.test(t)) return "beide";
    if (/^not/.test(t)) return "noten";
    return "kompetenz";
  }
  /** Blatt „Noten“: Nachname, Vornamen, Zeugnis (Kompetenzen | Noten | beides), je Fach eine Spalte mit der Zeugnisnote (Spalten mit „Ø“ = nur Info). */
  function applyNoten(aoa, result) {
    let h = -1;
    for (let r = 0; r < Math.min(aoa.length, 15) && h < 0; r++) if ((aoa[r] || []).some((x) => key(x) === "zeugnis")) h = r;
    if (h < 0) return;
    const hd = (aoa[h] || []).map(norm), k = hd.map((x) => x.toLowerCase());
    const cN = k.findIndex((x) => /^nachname$|^name$/.test(x)), cV = k.findIndex((x) => /^vorname/.test(x)), cT = k.indexOf("zeugnis");
    const fc = [];
    const kc = [];
    for (let c = cT + 1; c < hd.length; c++) {
      if (!hd[c] || /ø|schnitt/i.test(hd[c])) continue;
      const m = hd[c].match(/^kopfnote\s*:?\s*(.+)$/i);
      if (m) kc.push({ c, fach: norm(m[1]) }); else fc.push({ c, fach: hd[c] });
    }
    const nk = (s) => norm(s).toLowerCase().replace(/\s*-\s*/g, "");
    const byName = new Map(), byRow = new Map();
    for (let r = h + 1; r < aoa.length; r++) {
      const row = aoa[r] || [];
      byRow.set(r + 1, row);
      const n = cN >= 0 ? norm(row[cN]) : "", v = cV >= 0 ? norm(row[cV]) : "";
      if (n || v) byName.set(nk(n) + "|" + nk(v), row);
    }
    result.notenFaecher = fc.map((x) => x.fach);
    result.kopfnotenNamen = kc.map((x) => x.fach);
    for (const st of result.students) {
      const row = byName.get(nk(st.nachname) + "|" + nk(st.vorname)) || (byName.size ? null : byRow.get(st.infoRow));
      st.zeugnisTyp = row ? zeugnisTyp(row[cT]) : "kompetenz";
      st.noten = row ? fc.map(({ c, fach }) => ({ fach, note: norm(row[c]) })).filter((x) => x.note) : [];
      st.kopfnoten = row ? kc.map(({ c, fach }) => ({ fach, note: norm(row[c]) })).filter((x) => x.note) : [];
    }
  }

  /** nf-Vorlage: Blatt „Bemerkungen“ (Nachname, Vornamen, Notizen (intern), Zeugnisbemerkung). Nur „Zeugnisbemerkung“ kommt ins Zeugnis. */
  function applyBemerkungen(aoa, result, sheetName) {
    let h = -1;
    for (let r = 0; r < Math.min(aoa.length, 15) && h < 0; r++) if ((aoa[r] || []).some((x) => key(x) === "zeugnisbemerkung")) h = r;
    if (h < 0) { result.messages.push({ level: "warn", text: "Blatt „Bemerkungen“ ohne Spalte „Zeugnisbemerkung“ – Bemerkungen bitte im Programm eintragen." }); return; }
    const hd = (aoa[h] || []).map(key);
    const cN = hd.findIndex((x) => /^nachname$|^name$/.test(x)), cV = hd.findIndex((x) => /^vorname/.test(x));
    const cZ = hd.indexOf("zeugnisbemerkung"), cI = hd.findIndex((x) => /^notiz|^bemerkungen? ?\(intern/.test(x));
    const nk = (s) => norm(s).toLowerCase().replace(/\s*-\s*/g, "");
    const byName = new Map(), byRow = new Map();
    for (let r = h + 1; r < aoa.length; r++) {
      const row = aoa[r] || [];
      const e = { zeugnis: zbText(row[cZ]), intern: cI >= 0 ? norm(row[cI]) : "", ref: { sheet: sheetName, row: r + 1, col: cZ } };
      byRow.set(r + 1, e);
      const n = cN >= 0 ? norm(row[cN]) : "", v = cV >= 0 ? norm(row[cV]) : "";
      if (n || v) byName.set(nk(n) + "|" + nk(v), e);
    }
    result.bemSheet = true;
    for (const st of result.students) {
      // Namen per Formel aus der Schülerliste: ohne gespeicherte Werte gilt dieselbe Zeile wie in der Schülerliste
      const e = byName.get(nk(st.nachname) + "|" + nk(st.vorname)) || (byName.size ? null : byRow.get(st.infoRow));
      st.zeugnisBem = e ? e.zeugnis : "";
      st.bemRef = e ? e.ref : null; // Zelle der Zeugnisbemerkung (für „Excel mit Änderungen“)
      st.bemerkung = e ? e.intern : st.bemerkung;
    }
  }

  /**
   * nf-Begründungen (nf-Vorlage, Stand 06.12.2026 spät): „nf N“ (nf = nf 1) bedeutet in allen Fächern Begründung N
   * desselben Kindes. Text N = erster nicht leerer Text der Zeile „nf-Begründung N“ in Blattreihenfolge.
   * Hochzahl im Zeugnis = N. ratingOf(sh, comp, ci) liefert die (ggf. geänderte) Bewertung.
   * Ergebnis: { nr: Map("Blatt|Excelzeile" -> N), lines: ["N) …"], warn: [{level, text}] } oder null (Excel ohne Begründungszeilen).
   */
  function nfNummern(data, st, ratingOf) {
    if (!data.sheets.some((sh) => sh.begr)) return null;
    ratingOf = ratingOf || ((sh, c, ci) => parseRating(c.values[ci]));
    const text = {}, where = {}, used = {}, nr = new Map(), warn = [];
    for (const sh of data.sheets) {
      const ci = findStudentCol(sh, st);
      if (ci < 0) continue;
      for (const c of sh.comps) {
        const r = ratingOf(sh, c, ci);
        if (r.kind !== "nf") continue;
        const k = r.footnote ? +(String(r.footnote).match(/\d+/) || [1])[0] : 1;
        nr.set(`${sh.name}|${c.excelRow}`, k);
        (used[k] = used[k] || []).push(sh.title);
      }
      for (const [k, row] of Object.entries(sh.begr || {})) {
        const t = norm(row[ci] || "");
        if (!t) continue;
        if (!(k in text)) { text[k] = t; where[k] = sh.title; }
        else if (key(t) !== key(text[k])) warn.push({ level: "warn", fach: sh.title, nf: +k, text: `Begründung ${k} in Fächern unterschiedlich (${where[k]} / ${sh.title}) – im Zeugnis gilt der Text aus ${where[k]}` });
      }
    }
    for (const k of Object.keys(used)) if (!(k in text)) warn.push({ level: "error", fach: used[k][0], nf: +k, text: `„${+k === 1 ? "nf" : "nf " + k}“ (${[...new Set(used[k])].join(", ")}) ohne nf-Begründung ${k}` });
    for (const k of Object.keys(text)) if (!(k in used)) warn.push({ level: "info", fach: where[k], nf: +k, text: `nf-Begründung ${k} (${where[k]}) ohne „${+k === 1 ? "nf" : "nf " + k}“` });
    const ks = Object.keys(text).filter((k) => k in used).map(Number).sort((a, b) => a - b);
    return { nr, nums: ks, lines: ks.map((k) => `${k}) ${text[k].replace(/\s*-\/-\s*$/, "")}`), warn };
  }

  function parseInfoSheet(name, aoa, hdr, messages) {
    const h = (aoa[hdr] || []).map(key);
    const all = (pred) => h.map((x, i) => (pred(x) ? i : -1)).filter((i) => i >= 0);
    const col = (pred) => { const a = all(pred); return a.length ? a[0] : -1; };
    const cName = col((x) => x === "name"), cVor = col((x) => x === "vorname");
    const cKl = col((x) => /^kl\.?$|^klasse$/.test(x));
    const cRel = col((x) => /rel/.test(x) && /eth/.test(x));
    const cWahl = col((x) => /wahl/.test(x));
    const cE = all((x) => x === "e"), cUe = all((x) => x === "ue"), cV = all((x) => /^versp/.test(x));
    const cBem = col((x) => /^bemerk/.test(x));
    const cZB = col((x) => /zeugnisbemerk/.test(x)); // Text für das Zeugnis (Spalte „Zeugnisbemerkungen“)
    const students = [];
    for (let r = hdr + 1; r < aoa.length; r++) {
      const row = aoa[r] || [];
      const nach = norm(row[cName]), vor = norm(row[cVor]);
      if (!/[a-zäöüß]/i.test(nach + vor)) continue;
      const num = (c) => (c >= 0 && row[c] !== null && row[c] !== "" && !isNaN(+row[c]) ? +row[c] : null);
      students.push({
        nachname: nach, vorname: vor,
        klasse: cKl >= 0 ? norm(row[cKl]) : "",
        relEthik: cRel >= 0 ? norm(row[cRel]) : "",
        wahlfach: cWahl >= 0 ? norm(row[cWahl]) : "",
        fehl: [0, 1].map((i) => ({ e: num(cE[i] ?? -1), ue: num(cUe[i] ?? -1), versp: num(cV[i] ?? -1) })),
        bemerkung: cBem >= 0 ? norm(row[cBem]) : "",
        zeugnisBem: cZB >= 0 ? zbText(row[cZB]) : "",
        bemRef: cZB >= 0 ? { sheet: name, row: r + 1, col: cZB } : null,
        infoRow: r + 1,
      });
    }
    if (cRel < 0) messages.push({ level: "warn", text: `Spalte „Rel/Ethik“ im Blatt „${name}“ nicht gefunden – Vorlage bitte manuell wählen.` });
    if (!cE.length) messages.push({ level: "warn", text: `Spalten für Fehlzeiten („e“/„ue“) im Blatt „${name}“ nicht gefunden.` });
    return { name, students };
  }

  /** Spalte eines Schülers in einem Fachblatt finden (über Namen, nicht über Position). */
  function findStudentCol(sheet, st) {
    // Trennstriche aus der Silbentrennung im Spaltenkopf ignorieren („Muster-mann“ = „Mustermann“)
    const key = (s) => norm(s).toLowerCase().replace(/\s*-\s*/g, "");
    const nk = key(st.nachname), vk = key(st.vorname);
    const base = (s) => key(s).replace(/\(.*?\)/g, "").replace(/\s+/g, " ").trim();
    let hits = sheet.cols.map((c, i) => i).filter((i) => key(sheet.cols[i].nachname) === nk);
    if (hits.length === 1) return hits[0];
    if (hits.length > 1) {
      const h2 = hits.filter((i) => key(sheet.cols[i].vorname) === vk || base(sheet.cols[i].vorname) === base(st.vorname));
      if (h2.length) return h2[0];
    }
    hits = sheet.cols.map((c, i) => i).filter((i) => key(sheet.cols[i].vorname) === vk && sheet.cols[i].vorname);
    if (hits.length === 1 && !sheet.cols[hits[0]].nachname) return hits[0];
    return -1;
  }

  // ---------------------------------------------------------------- Word-DOM
  const kids = (el, local) => {
    const out = [];
    for (let n = el.firstChild; n; n = n.nextSibling) if (n.nodeType === 1 && n.namespaceURI === W && (!local || n.localName === local)) out.push(n);
    return out;
  };
  const desc = (el, local) => Array.from(el.getElementsByTagNameNS(W, local));
  const textOf = (el) => desc(el, "t").map((t) => t.textContent).join("");
  const wEl = (doc, local) => doc.createElementNS(W, "w:" + local);
  const setW = (el, attr, v) => el.setAttributeNS(W, "w:" + attr, v);

  function isCompRow(tr) {
    return kids(tr, "tc").length >= 12 && desc(tr, "checkBox").length >= 2;
  }
  function isEmptyRow(tr) {
    return !isCompRow(tr) && norm(textOf(tr)) === "" && desc(tr, "checkBox").length === 0;
  }

  /** Alle Tabellen mit Kompetenzzeilen samt Titel. */
  function scanTables(doc) {
    const body = doc.getElementsByTagNameNS(W, "body")[0];
    const tables = [];
    for (const tbl of desc(body, "tbl")) {
      const rows = kids(tbl, "tr");
      const slots = rows.filter(isCompRow);
      if (!slots.length) continue;
      const head = norm(textOf(rows[0]));
      const title = head.includes(":") ? head.split(":")[0].trim() : "";
      tables.push({ tbl, title, slots });
    }
    return tables;
  }

  const ALIASES = [
    [/soz|arbeit/, /^$|medien/],
    [/medien/, /medien/],
    [/mathe/, /mathe/],
    [/^gl\b|gesellschaft/, /gesellschaft/],
    [/^bk\b|kunst/, /kunst/],
    [/nawi|naturwiss/, /naturwiss/],
    [/wpf|orientierung/, /orientierung|wpf|wahlpflicht/],
    [/franz/, /franz/],
    [/relig/, /relig/],
    [/ethik/, /ethik/],
    [/deutsch/, /deutsch/],
    [/englisch/, /englisch/],
    [/sport/, /sport/],
    [/musik/, /musik/],
  ];
  function nameBonus(sheetTitle, tableTitle) {
    const s = key(sheetTitle), t = key(tableTitle);
    for (const [rs, rt] of ALIASES) if (rs.test(s) && rt.test(t)) return 0.2;
    return 0;
  }

  /** Ordnet Tabellen den Fachblättern zu (Inhalt + Name). */
  function assignTables(tables, sheets) {
    for (const t of tables) {
      const tris = t.slots.map((tr) => trigrams(textOf(kids(tr, "tc")[0])));
      let best = null;
      for (const sh of sheets) {
        if (!sh.comps.length) continue;
        let sum = 0;
        for (const tri of tris) { let m = 0; for (const c of sh.comps) m = Math.max(m, similarity(tri, c.tri)); sum += m; }
        const score = sum / tris.length + nameBonus(sh.title, t.title);
        if (!best || score > best.score) best = { sheet: sh, score };
      }
      t.sheet = best && best.score >= 0.4 ? best.sheet : null;
      t.score = best ? best.score : 0;
    }
  }

  /** Reihenfolge-erhaltende Zuordnung (Alignment) Excel-Zeilen ↔ Word-Zeilen. */
  function align(comps, slotTexts) {
    const n = comps.length, m = slotTexts.length;
    const st = slotTexts.map(trigrams);
    const sim = comps.map((c) => st.map((s) => similarity(c.tri, s)));
    const S = Array.from({ length: n + 1 }, () => new Float64Array(m + 1));
    for (let i = 1; i <= n; i++)
      for (let j = 1; j <= m; j++) {
        let v = Math.max(S[i - 1][j], S[i][j - 1]);
        const s = sim[i - 1][j - 1];
        if (s >= MATCH_THRESHOLD) v = Math.max(v, S[i - 1][j - 1] + s);
        S[i][j] = v;
      }
    const pairOf = new Array(n).fill(-1);
    let i = n, j = m;
    while (i > 0 && j > 0) {
      const s = sim[i - 1][j - 1];
      if (s >= MATCH_THRESHOLD && Math.abs(S[i][j] - (S[i - 1][j - 1] + s)) < 1e-9) { pairOf[i - 1] = j - 1; i--; j--; }
      else if (S[i - 1][j] >= S[i][j - 1]) i--;
      else j--;
    }
    return { pairOf, sim };
  }

  function stripCloneIds(el) {
    for (const b of [...desc(el, "bookmarkStart"), ...desc(el, "bookmarkEnd")]) b.parentNode.removeChild(b);
    const all = [el, ...Array.from(el.getElementsByTagName("*"))];
    for (const n of all) {
      for (const a of Array.from(n.attributes || [])) if (a.localName === "paraId" || a.localName === "textId") n.removeAttributeNode(a);
    }
    for (const nm of desc(el, "name")) if (nm.parentNode && nm.parentNode.localName === "ffData") setW(nm, "val", "");
  }

  function setCellText(tc, text) {
    const doc = tc.ownerDocument;
    const ps = kids(tc, "p");
    for (let k = 1; k < ps.length; k++) tc.removeChild(ps[k]);
    const p = ps[0];
    const runs = kids(p, "r");
    let keep = runs.find((r) => kids(r, "t").length) || runs[0];
    for (const r of runs) if (r !== keep) p.removeChild(r);
    if (!keep) { keep = wEl(doc, "r"); p.appendChild(keep); }
    for (const c of kids(keep)) if (c.localName !== "rPr") keep.removeChild(c);
    const t = wEl(doc, "t");
    t.setAttributeNS("http://www.w3.org/XML/1998/namespace", "xml:space", "preserve");
    t.textContent = text;
    keep.appendChild(t);
  }

  /**
   * Bereitet eine Vorlage für ein Fachblatt-Set vor: Zeilen zuordnen, einfügen, löschen, Texte setzen.
   * Gibt das serialisierte document.xml und die Slot-Belegung (in Dokumentreihenfolge) zurück.
   */
  function prepareTemplate(xml, sheets, tplName, Parser, Serializer) {
    const doc = new Parser().parseFromString(xml, "application/xml");
    const report = [];
    const tables = scanTables(doc);
    assignTables(tables, sheets);
    const slotInfo = new Map(); // tr -> {sheet, comp}

    for (const t of tables) {
      if (!t.sheet) report.push({ level: "warn", text: `${tplName}: Tabelle „${t.title || "(ohne Titel)"}“ passt zu keinem Excel-Blatt – Bewertungen bleiben leer.` });
    }
    const used = new Set(tables.filter((t) => t.sheet).map((t) => t.sheet));
    for (const sh of sheets) {
      if (!used.has(sh) && sh.comps.length) report.push({ level: "info", text: `${tplName}: Blatt „${sh.name}“ wird in dieser Vorlage nicht verwendet.` });
    }

    for (const sh of used) {
      const ts = tables.filter((t) => t.sheet === sh);
      const slots = ts.flatMap((t) => t.slots);
      const { pairOf } = align(sh.comps, slots.map((tr) => textOf(kids(tr, "tc")[0])));
      const matched = new Set(pairOf.filter((j) => j >= 0));

      // Einfügen nicht gefundener Excel-Zeilen
      let anchor = null; // letzte Zeile (tr), nach der eingefügt wird
      const blockEnd = (tr) => { let e = tr; while (e.nextSibling && e.nextSibling.nodeType === 1 && e.nextSibling.localName === "tr" && isEmptyRow(e.nextSibling)) e = e.nextSibling; return e; };
      sh.comps.forEach((c, i) => {
        const j = pairOf[i];
        if (j >= 0) { anchor = slots[j]; slotInfo.set(slots[j], { sheet: sh, comp: c }); return; }
        const proto = anchor || slots[0];
        const clone = proto.cloneNode(true);
        stripCloneIds(clone);
        const spacer = proto.nextSibling && proto.nextSibling.nodeType === 1 && isEmptyRow(proto.nextSibling) ? proto.nextSibling.cloneNode(true) : null;
        if (spacer) stripCloneIds(spacer);
        if (anchor) {
          const end = blockEnd(anchor);
          const parent = end.parentNode;
          parent.insertBefore(clone, end.nextSibling);
          if (spacer) parent.insertBefore(spacer, clone.nextSibling);
        } else {
          const parent = slots[0].parentNode;
          parent.insertBefore(clone, slots[0]);
          if (spacer) parent.insertBefore(spacer, slots[0]);
        }
        slotInfo.set(clone, { sheet: sh, comp: c });
        anchor = clone;
        report.push({ level: "info", text: `${tplName} · ${sh.title}: neue Zeile eingefügt: „${c.text}“` });
      });

      // Entfernen nicht mehr vorhandener Word-Zeilen
      slots.forEach((tr, j) => {
        if (matched.has(j)) return;
        report.push({ level: "info", text: `${tplName} · ${sh.title}: Zeile entfernt (nicht mehr im Excel): „${norm(textOf(kids(tr, "tc")[0]))}“` });
        let n = tr.nextSibling;
        while (n && n.nodeType === 1 && n.localName === "tr" && isEmptyRow(n)) { const nx = n.nextSibling; n.parentNode.removeChild(n); n = nx; }
        tr.parentNode.removeChild(tr);
      });

      // Texte aus Excel übernehmen
      for (const [tr, info] of slotInfo) if (info.sheet === sh) setCellText(kids(tr, "tc")[0], info.comp.text);
    }

    // Verwaiste Bereichsüberschriften entfernen
    for (const t of tables) {
      const rows = kids(t.tbl, "tr");
      rows.forEach((tr, idx) => {
        if (idx === 0 || isCompRow(tr) || isEmptyRow(tr)) return;
        if (!/^[•·\-–]/.test(norm(textOf(tr)))) return;
        let k = idx + 1;
        while (k < rows.length && isEmptyRow(rows[k])) k++;
        if (k < rows.length && isCompRow(rows[k]) && rows[k].parentNode) return;
        report.push({ level: "info", text: `${tplName}: Bereichsüberschrift ohne Kompetenzen entfernt: „${norm(textOf(tr))}“` });
        for (let x = idx + 1; x < k; x++) if (rows[x].parentNode) rows[x].parentNode.removeChild(rows[x]);
        tr.parentNode.removeChild(tr);
      });
    }

    // Slot-Belegung in Dokumentreihenfolge
    const order = [];
    for (const tr of desc(doc, "tr")) if (isCompRow(tr)) order.push(slotInfo.get(tr) || null);
    return { xml: new Serializer().serializeToString(doc), order, report };
  }

  // ---------------------------------------------------------------- Befüllen
  const TCPR_AFTER_SHD = ["noWrap", "tcMar", "textDirection", "tcFitText", "vAlign", "hideMark", "headers", "cellIns", "cellDel", "cellMerge", "tcPrChange"];
  function setFill(tc, fill) {
    const doc = tc.ownerDocument;
    let pr = kids(tc, "tcPr")[0];
    if (!pr) { pr = wEl(doc, "tcPr"); tc.insertBefore(pr, tc.firstChild); }
    let shd = kids(pr, "shd")[0];
    if (!shd) {
      shd = wEl(doc, "shd");
      const after = kids(pr).find((c) => TCPR_AFTER_SHD.includes(c.localName));
      pr.insertBefore(shd, after || null);
    }
    setW(shd, "val", "clear");
    setW(shd, "color", "auto");
    setW(shd, "fill", fill);
  }
  function setCheck(tc, on) {
    for (const cb of desc(tc, "checkBox")) {
      let ch = kids(cb, "checked")[0];
      if (!ch) { ch = wEl(cb.ownerDocument, "checked"); cb.appendChild(ch); }
      setW(ch, "val", on ? "1" : "0");
    }
  }
  function applyRating(tr, rating) {
    const cells = kids(tr, "tc");
    const cbIdx = cells.map((c, i) => (desc(c, "checkBox").length ? i : -1)).filter((i) => i >= 0);
    const nf = cbIdx[0], ng = cbIdx[cbIdx.length - 1];
    const scale = cells.slice(nf + 2, nf + 11);
    const v = rating.kind === "value" ? rating.value : -1;
    scale.forEach((c, k) => setFill(c, k <= v ? BLUE : WHITE));
    setCheck(cells[nf], rating.kind === "nf");
    setCheck(cells[ng], rating.kind === "ng");
  }

  function fillSdts(doc, values) {
    for (const sdt of desc(doc, "sdt")) {
      const pr = kids(sdt, "sdtPr")[0];
      const tag = pr && kids(pr, "tag")[0];
      if (!tag) continue;
      const name = tag.getAttributeNS(W, "val");
      if (!(name in values) || values[name] === null || values[name] === undefined) continue;
      const content = kids(sdt, "sdtContent")[0];
      if (!content) continue;
      const ph = kids(pr, "showingPlcHdr")[0];
      if (ph) pr.removeChild(ph);
      const ts = desc(content, "t");
      if (!ts.length) continue;
      ts[0].textContent = String(values[name]);
      ts[0].setAttributeNS("http://www.w3.org/XML/1998/namespace", "xml:space", "preserve");
      for (let k = 1; k < ts.length; k++) ts[k].parentNode.removeChild(ts[k]);
      for (const rs of desc(content, "rStyle")) if (/platzhalter|placeholder/i.test(rs.getAttributeNS(W, "val"))) rs.parentNode.removeChild(rs);
    }
  }

  function headerValues(st, opts) {
    const f = st.fehl, pick = (k) => {
      if (opts.fehlzeiten === "sum") { const a = f[0][k], b = f[1][k]; return a == null && b == null ? 0 : (a || 0) + (b || 0); }
      const x = f[opts.fehlzeiten === "hj2" ? 1 : 0][k]; return x == null ? 0 : x;
    };
    const e = pick("e"), ue = pick("ue");
    const v = {
      Vorname: st.vorname, Name: st.nachname, VornameName: `${st.vorname} ${st.nachname}`.trim(),
      Klasse: st.klasse,
      num_entschuldigt: String(e), Tage_entschuldigt: e === 1 ? "Tag" : "Tage",
      num_unentschuldigt: String(ue), Tage_unentschuldigt: ue === 1 ? "Tag" : "Tage",
    };
    if (opts.bemerkungen && st.bemerkung) v.Bemerkungen = st.bemerkung.replace(/\s*\n\s*/g, " ");
    return v;
  }

  // ---------------------------------------------------------------- Vorlagenwahl
  function guessTemplate(st, templateNames) {
    const rel = /^r|kath|ev/i.test(st.relEthik) ? "reli" : /eth/i.test(st.relEthik) ? "ethik" : "";
    const wahl = /fr/i.test(st.wahlfach) ? "franz" : /orient|wpf|wahlpf/i.test(st.wahlfach) ? "wpf" : "";
    const score = (n) => { const k = n.toLowerCase(); return (rel && k.includes(rel) ? 2 : 0) + (wahl && k.includes(wahl) ? 1 : 0); };
    let best = null;
    for (const n of templateNames) if (!best || score(n) > score(best)) best = n;
    return best && score(best) > 0 ? best : templateNames.length === 1 ? templateNames[0] : null;
  }

  // ---------------------------------------------------------------- Prüfen
  function checkStudents(data) {
    const msgs = [];
    for (const st of data.students) {
      const who = `${st.vorname} ${st.nachname}`;
      // ziel = Stelle zum Ändern (Klick in der Prüfliste): typ daten | wert | begr | bem
      const ziel = (typ, sh, comp, extra) => Object.assign({ typ, st, sheet: sh ? sh.name : "", fach: sh ? sh.title : "", comp: comp == null ? -1 : comp, row: sh && comp != null && sh.comps[comp] ? sh.comps[comp].excelRow : null }, extra);
      for (const sh of data.sheets) {
        if (!sh.comps.length) continue;
        const ci = findStudentCol(sh, st);
        st.cols = st.cols || {};
        st.cols[sh.name] = ci;
        if (ci < 0) { msgs.push({ level: "warn", ziel: ziel("daten", sh), text: `${who}: keine Spalte im Blatt „${sh.name}“.` }); continue; }
        const notes = [], leer = [], leerI = [];
        const any = sh.comps.some((c) => parseRating(c.values[ci]).kind !== "empty");
        sh.comps.forEach((c, k) => {
          const r = parseRating(c.values[ci]);
          if (any && r.kind === "empty") { leer.push(c.excelRow); leerI.push(k); }
          if (r.kind === "invalid") msgs.push({ level: "error", ziel: ziel("wert", sh, k), text: `${who} · ${sh.title}: unbekannter Wert „${r.raw}“ (Zeile ${c.excelRow}).` });
          if (r.footnote) notes.push(`${r.raw} (Z. ${c.excelRow})`);
        });
        if (leer.length) msgs.push({ level: "warn", ziel: ziel("wert", sh, leerI[0]), text: `${who} · ${sh.title}: Bewertung fehlt (Zeile ${leer.join(", ")}) – im Zeugnis weder Balken noch Kreuz.` });
        if (notes.length && !sh.begr) msgs.push({ level: "info", ziel: ziel("wert", sh), text: `${who} · ${sh.title}: Fußnoten ${notes.join(", ")}${sh.remarks[ci] ? ` – Bemerkung: „${sh.remarks[ci]}“` : ""}` });
      }
      const nf = nfNummern(data, st);
      if (nf) {
        for (const w of nf.warn) msgs.push({ level: w.level, ziel: ziel("begr", data.sheets.find((sh) => sh.title === w.fach), null, { nf: w.nf }), text: `${who} · ${w.text}.` });
        const zb = st.zeugnisBem || "";
        const fehlt = nf.nums.filter((n) => !new RegExp(`(^|\\D)${n}\\)`).test(zb));
        if (fehlt.length) msgs.push({ level: "warn", ziel: ziel("bem"), text: `${who}: Zeugnisbemerkung enthält Begründung ${fehlt.map((n) => n + ")").join(", ")} nicht (Blatt „Bemerkungen“).` });
      }
    }
    return msgs;
  }

  // ---------------------------------------------------------------- Erzeugen
  async function generate({ JSZip, XLSX, Parser, Serializer, excel, templates, students, opts, onProgress, prepared }) {
    prepared = prepared || new Map();
    const report = [];
    const out = new JSZip();
    const templateZips = new Map();
    for (const [name, buf] of templates) templateZips.set(name, await JSZip.loadAsync(buf));

    let done = 0;
    for (const st of students) {
      const tplName = st.template;
      if (!tplName || !templateZips.has(tplName)) { report.push({ level: "error", text: `${st.vorname} ${st.nachname}: keine Vorlage gewählt – übersprungen.` }); continue; }
      const zip = templateZips.get(tplName);
      if (!prepared.has(tplName)) {
        const xml = await zip.file("word/document.xml").async("string");
        const p = prepareTemplate(xml, excel.sheets, tplName, Parser, Serializer);
        report.push(...p.report);
        prepared.set(tplName, p);
      }
      const p = prepared.get(tplName);
      // Fächer ohne jede Bewertung melden (Hinweis auf falsche Vorlage oder fehlende Eingabe)
      for (const sh of new Set(p.order.filter(Boolean).map((o) => o.sheet))) {
        const ci = st.cols ? st.cols[sh.name] : findStudentCol(sh, st);
        if (ci < 0 || sh.comps.every((c) => parseRating(c.values[ci]).kind === "empty"))
          report.push({ level: "warn", text: `${st.vorname} ${st.nachname}: im Fach „${sh.title}“ ist nichts eingetragen (Vorlage ${tplName}).` });
      }
      const doc = new Parser().parseFromString(p.xml, "application/xml");
      const rows = desc(doc, "tr").filter(isCompRow);
      rows.forEach((tr, k) => {
        const info = p.order[k];
        if (!info) { applyRating(tr, { kind: "empty" }); return; }
        const ci = st.cols ? st.cols[info.sheet.name] : findStudentCol(info.sheet, st);
        const r = ci >= 0 ? parseRating(info.comp.values[ci]) : { kind: "empty" };
        applyRating(tr, r.kind === "invalid" ? { kind: "empty" } : r);
      });
      const vals = headerValues(st, opts);
      fillSdts(doc, vals);

      const outZip = new JSZip();
      for (const f of Object.keys(zip.files)) {
        const entry = zip.files[f];
        if (entry.dir) continue;
        if (f === "word/document.xml") { outZip.file(f, new Serializer().serializeToString(doc)); continue; }
        if (/^word\/(header|footer)\d*\.xml$/.test(f)) {
          const hd = new Parser().parseFromString(await entry.async("string"), "application/xml");
          fillSdts(hd, vals);
          outZip.file(f, new Serializer().serializeToString(hd));
          continue;
        }
        outZip.file(f, await entry.async("uint8array"));
      }
      const fname = `${st.klasse ? st.klasse + "_" : ""}${st.nachname}_${st.vorname}`.replace(/[\\/:*?"<>|]+/g, "").replace(/\s+/g, "_") + ".docx";
      out.file(fname, await outZip.generateAsync({ type: "uint8array", compression: "DEFLATE" }));
      done++;
      if (onProgress) onProgress(done, students.length, fname);
    }
    return { zip: out, report, count: done };
  }

  global.ZeugnisCore = { zeugnisTyp, parseExcel, parseRating, nfNummern, checkStudents, guessTemplate, prepareTemplate, generate, findStudentCol, similarity,
    dom: { W, kids, desc, textOf, isCompRow, isEmptyRow, setCellText, applyRating, fillSdts, stripCloneIds } };
})(typeof window !== "undefined" ? window : globalThis);
