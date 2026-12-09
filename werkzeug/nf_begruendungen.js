/* Referenz für den Generator: nf-Begründungen aus den Fachblättern lesen (globale Nummern je Person).
 * Aufruf (Node): node nf_begruendungen.js <excel.xlsx>   (braucht xlsx + V7/src/core.js)
 *
 * Regeln (Stand 06.12.2026, 10 Zeilen)
 *  - Bewertung „nf“ = nf 1, „nf 2“ … „nf 10“. Die Nummer N gilt für die Person in ALLEN Fächern.
 *  - Im Fachblatt nach „Bemerkungen (intern …)“: ältere Dateien: graue Zeile „Bereits vergebene …“ wird ignoriert,
 *    und darunter 10 gelbe Zeilen „nf-Begründung N“ (Spalte der Person).
 *  - Begründung N einer Person = erster nicht leerer Text (TRIM) in Zeile N über die Fachblätter
 *    in Blattreihenfolge. Hochzahl im Zeugnis = N (keine Neunummerierung).
 *  - Fehler: nf N ohne Begründung N (in keinem Fach). Warnung: abweichender Text in einem anderen Fach
 *    (der erste gilt), Begründung N ohne nf N, Nummern nicht fortlaufend.
 *  - Ins Zeugnis kommt NUR Bemerkungen!„Zeugnisbemerkung“ (human in the loop). lines dient zur Gegenprobe
 *    und entspricht der Excel-Spalte „Begründungen (automatisch)“.
 */
(function (global) {
  const norm = (s) => String(s == null ? "" : s).replace(/\s+/g, " ").trim();
  const trimX = (s) => String(s == null ? "" : s).replace(/ +/g, " ").trim(); // wie Excel TRIM
  const KMAX = 10;

  /** Begründungszeilen eines Blatts: { 1: [Zeile als Array], …, 10: [...] } */
  function readBegrRows(XLSX, ws) {
    const aoa = XLSX.utils.sheet_to_json(ws, { header: 1, raw: true, defval: null, blankrows: true });
    const res = {};
    for (const row of aoa) {
      const m = norm((row || [])[2]).match(/^nf-Begr(ü|ue)ndung\s*(\d+)/i);
      if (m && +m[2] >= 1 && +m[2] <= KMAX && !res[+m[2]]) res[+m[2]] = row;
    }
    return res;
  }
  const nfNum = (v) => { const m = norm(v).toLowerCase().match(/^nf(?:\s*(\d+))?$/); return m ? (m[1] ? +m[1] : 1) : 0; };

  /**
   * @returns Map studentIndex -> { nr: Map("Blatt|Excelzeile" -> N), defs: {N: Text}, lines: ["N) …"], fehler: [], warn: [] }
   */
  function nfAuswertung(XLSX, wb, parsed, findCol) {
    const out = new Map();
    parsed.students.forEach((st, si) => {
      const defs = {}, quelle = {}, used = {}, nr = new Map(), fehler = [], warn = [];
      const proBlatt = [];
      for (const sh of parsed.sheets) {
        const ci = findCol(sh, st); if (ci < 0) continue;
        const begr = readBegrRows(XLSX, wb.Sheets[sh.name]);
        proBlatt.push([sh, ci, begr]);
        for (let k = 1; k <= KMAX; k++) {
          const t = trimX(begr[k] ? begr[k][sh.cols[ci].col] : "");
          if (!t) continue;
          if (defs[k] === undefined) { defs[k] = t; quelle[k] = sh.title; }
          else if (t !== defs[k]) warn.push(`${sh.title}: Begründung ${k} weicht von ${quelle[k]} ab (es gilt ${quelle[k]})`);
        }
      }
      for (const [sh, ci] of proBlatt) {
        for (const c of sh.comps) {
          const k = nfNum(c.values[ci]); if (!k) continue;
          used[k] = (used[k] || 0) + 1;
          nr.set(`${sh.name}|${c.excelRow}`, k);
          if (defs[k] === undefined) fehler.push(`${sh.title}: „${k === 1 ? "nf" : "nf " + k}“ ohne Begründung ${k}`);
        }
      }
      const lines = [];
      for (let k = 1; k <= KMAX; k++) {
        if (used[k] && defs[k] !== undefined) lines.push(`${k}) ${defs[k]}`);
        if (!used[k] && defs[k] !== undefined) warn.push(`Begründung ${k} ohne „${k === 1 ? "nf" : "nf " + k}“`);
      }
      const ks = Object.keys(used).map(Number).sort((a, b) => a - b);
      if (ks.length && ks[ks.length - 1] > ks.length) warn.push(`Nummern nicht fortlaufend (${ks.join(", ")})`);
      out.set(si, { nr, defs, lines, fehler: [...new Set(fehler)], warn });
    });
    return out;
  }

  /** Fertige Zeugnisbemerkung: nf-Begründungen + Text der Verwaltung, Abschluss „-/-“. */
  function bemerkung(lines, verwaltungsText) {
    const rest = norm(verwaltungsText).replace(/\s*-\/-\s*$/, "");
    const all = [...lines, ...(rest && !/^-?\s*keine\s*-?$/i.test(rest) ? [rest] : [])];
    return all.length ? all.join("\n") + " -/-" : "";
  }

  /** Blatt „Bemerkungen“: Map "nachname|vorname" (klein) -> { zeugnis, begruendungen } */
  function readZeugnisbemerkungen(XLSX, wb) {
    const name = wb.SheetNames.find((n) => /^bemerkungen$/i.test(norm(n)));
    const out = new Map(); if (!name) return out;
    const aoa = XLSX.utils.sheet_to_json(wb.Sheets[name], { header: 1, raw: true, defval: null, blankrows: true });
    let h = -1;
    for (let r = 0; r < Math.min(10, aoa.length); r++) if ((aoa[r] || []).some((x) => /^zeugnisbemerkung$/i.test(norm(x)))) { h = r; break; }
    if (h < 0) return out;
    const hdr = aoa[h].map((x) => norm(x).toLowerCase());
    const cN = hdr.findIndex((x) => /^nachname|^name$/.test(x)), cV = hdr.findIndex((x) => /^vorname/.test(x));
    const cZ = hdr.findIndex((x) => x === "zeugnisbemerkung"), cB = hdr.findIndex((x) => /^begründungen/.test(x));
    for (let r = h + 1; r < aoa.length; r++) {
      const row = aoa[r] || []; const n = norm(row[cN]), v = norm(row[cV]); if (!n && !v) continue;
      const z = String(row[cZ] == null ? "" : row[cZ]).replace(/\r\n?/g, "\n").trim();
      out.set((n + "|" + v).toLowerCase(), { zeugnis: /^-?\s*keine\s*-?$/i.test(z) ? "" : z, begruendungen: String(row[cB] || "") });
    }
    return out;
  }

  global.NfBegruendungen = { nfAuswertung, bemerkung, readBegrRows, readZeugnisbemerkungen };

  // ---- Test in Node
  if (typeof require !== "undefined" && require.main === module) {
    const XLSX = require("xlsx"), fs = require("fs"), path = require("path");
    require(process.env.V7_CORE || path.resolve(__dirname, "../src/core.js"));
    const C = globalThis.ZeugnisCore;
    const data = fs.readFileSync(process.argv[2]);
    const wb = XLSX.read(data, { type: "buffer" });
    const parsed = C.parseExcel(XLSX, data);
    const res = nfAuswertung(XLSX, wb, parsed, C.findStudentCol);
    const zb = readZeugnisbemerkungen(XLSX, wb);
    parsed.students.forEach((st, i) => {
      const r = res.get(i);
      if (!r.lines.length && !r.warn.length && !r.fehler.length) return;
      const nums = [...new Set(r.nr.values())];
      console.log(`\n${st.vorname} ${st.nachname}: ${r.nr.size}× nf, Nummern ${nums.join(",")}`);
      const e = zb.get((st.nachname + "|" + st.vorname).toLowerCase()) || { zeugnis: "", begruendungen: "" };
      console.log("  Zeugnisbemerkung: " + (e.zeugnis || "(leer)").replace(/\n/g, " ⏎ "));
      const passt = r.lines.every((l) => e.zeugnis.split("\n").some((z) => z.replace(/\s*-\/-$/, "").trim() === l));
      console.log("  Alle Begründungen mit richtiger Nummer enthalten: " + (passt ? "ja" : "NEIN"));
      console.log("  Excel-Spalte Begründungen = Generator: " + (e.begruendungen.trim() === r.lines.join("\n") ? "ja" : "NEIN"));
      r.fehler.forEach((w) => console.log("  ✖ " + w));
      r.warn.forEach((w) => console.log("  ⚠ " + w));
    });
  }
})(typeof window !== "undefined" ? window : globalThis);
