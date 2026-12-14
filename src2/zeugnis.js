/* Zeugnis-Generator V6 (ohne Word-Vorlage)
 * Baut jedes Zeugnis direkt aus den Excel-Daten:
 *   Modell  -> HTML-Seiten (Vorschau + Druck/PDF)
 *   Modell  -> .docx (selbst erzeugtes WordprocessingML, bearbeitbar)
 * Benötigt: ZeugnisCore (parseExcel, parseRating, findStudentCol) und JSZip.
 */
(function (global) {
  "use strict";
  const C = global.ZeugnisCore;

  // ------------------------------------------------------------ Standards
  const SKALA = ["noch\nnicht", "mit Unter-\nstützung", "selbst-\nständig", "eigenständig\nund sicher"];
  const SKALA_MEDIEN = ["noch\nnicht", "versteht\nGrundlagen", "zeigt gutes\nVerständnis", "nutzt Wissen\neigenständig"];
  const LERN = "Aussagen über Lernentwicklung und Leistungsstand";

  const FAECHER = [
    { match: "soz|arbeits", titel: "", abschnitt: "Aussagen zum Sozial- und Arbeitsverhalten",
      split: { bereich: "medien", titel: "Medienkompetenz", abschnitt: LERN, skala: SKALA_MEDIEN } },
    { match: "relig", titel: "Religion" },
    { match: "ethik", titel: "Ethik" },
    { match: "deutsch", titel: "Deutsch" },
    { match: "englisch", titel: "Englisch" },
    { match: "mathe", titel: "Mathematik" },
    { match: "^gl\\b|gesellsch", titel: "Gesellschaftslehre" },
    { match: "wpf|orientierung", titel: "Orientierungsangebot", vorTitel: "Wahlpflichtbereich" },
    { match: "franz", titel: "Französisch", vorTitel: "Wahlpflichtbereich" },
    { match: "sport", titel: "Sport" },
    { match: "musik", titel: "Musik" },
    { match: "^bk\\b|kunst", titel: "Bildende Kunst" },
    { match: "nawi|naturw", titel: "Naturwissenschaften" },
  ];

  // Bereichsüberschriften (Fach | Kürzel -> Überschrift). "" = keine Überschrift.
  const BEREICHE = {
    "|koopfah": "Kooperationsfähigkeit",
    "|verantwbew": "Verantwortungsbereitschaft/-bewusstsein",
    "|konflverh": "Konfliktverhalten",
    "|leistgsberschft": "Leistungsbereitschaft",
    "|zuuverlusorgfalt": "Zuverlässigkeit und Sorgfalt",
    "|zuverlusorgfalt": "Zuverlässigkeit und Sorgfalt",
    "|komukonfl": "Kommunikations- und Konfliktfähigkeit",
    "|lernuarbverh": "Lern- und Arbeitsverhalten",
    "Deutsch|rundz": "Rechtschreibung und Zeichensetzung",
    "Deutsch|schreiben": "Schreiben (Informieren u. Argumentieren)",
    "Deutsch|sprechen": "Sprechen",
    "Deutsch|lesen": "Lesen",
    "Deutsch|sprgr": "Sprachbetrachtung und Grammatik",
    "Englisch|horen": "Hörverstehen und Hörsehverstehen",
    "Englisch|sprechen": "Sprechen",
    "Englisch|lesen": "Leseverstehen",
    "Englisch|schreiben": "Schreiben",
    "Englisch|mitt": "Sprachmittlung",
    "Englisch|wortsch": "Wortschatz",
    "Englisch|gr": "Grammatik",
    "Englisch|ausspr": "Aussprache und Intonation",
    "Englisch|wortr": "Wortschatz",
    "Mathematik|basiskompetenz": "Basiskompetenzen",
    "Mathematik|korper": "Körper",
    "Mathematik|teilbarkuvielf": "Teilbarkeit und Vielfache",
    "Mathematik|bruche": "Brüche",
    "Mathematik|dezimalbruche": "Dezimalbrüche",
    "Mathematik|daten": "Daten und Zufall",
    "Mathematik|natzahlen": "Natürliche Zahlen",
    "Mathematik|rechnen": "Rechnen mit natürlichen Zahlen",
    "Mathematik|geometrie": "Geometrie",
    "Orientierungsangebot|orientierung": "-", // "-" = immer ausblenden
    "Orientierungsangebot|hus": "Hauswirtschaft und Sozialwesen",
    "Orientierungsangebot|tun": "Technik und Naturwissenschaft",
    "Orientierungsangebot|wuv": "Wirtschaft und Verwaltung",
    "Orientierungsangebot|ib": "Informatorische Bildung",
    "Französisch|horen": "Hören",
    "Französisch|sprechen": "Sprechen",
    "Französisch|lesen": "Lesen",
    "Französisch|schreiben": "Schreiben",
    "Bildende Kunst|zeichnung": "",
    "Bildende Kunst|plastik": "",
    "Bildende Kunst|werken": "",
    "Bildende Kunst|druckgrafik": "",
    "Bildende Kunst|zeichnungmalerei": "",
  };
  // Abweichungen in Klassenstufe 5 (Blattname beginnt mit „5“), gleiche Kürzel wie Kl. 6
  const BEREICHE_K5 = {
    "|verantwbew": "Verantwortungsbereitschaft",
  };

  const LEGENDE = [
    ["nicht feststellbar", "Die Fähigkeit kann momentan nicht eindeutig bewertet werden (siehe Begründung)."],
    ["noch nicht", "Arbeitet daran, ein grundlegendes Verständnis zu entwickeln und grundlegende Aufgaben mit Hilfe zu bewältigen."],
    ["mit Unterstützung", "Nutzt Hilfen effektiv, um wichtige Grundlagen zu bearbeiten und beginnt, erworbenes Wissen anzuwenden."],
    ["selbständig", "Wendet Wissen auch bei anspruchsvolleren Aufgaben an und zeigt ein gutes Verständnis."],
    ["eigenständig und sicher", "Löst komplexe Aufgaben sicher und eigenständig und wendet Wissen in verschiedenen Situationen an."],
    ["nicht gefordert", "Die Fähigkeit wurde bisher im Unterricht noch nicht gezielt behandelt."],
  ];

  function defaultSettings(excelName) {
    // Schuljahr nur aus aufeinanderfolgenden Jahren im Dateinamen („25_26“), nicht aus einem Datum („2026_11_15“)
    const m = [...String(excelName || "").matchAll(/(?<!\d)(\d{2})[_\-/](\d{2})(?!\d)/g)].find((x) => +x[2] === +x[1] + 1);
    const now = new Date();
    const y = now.getMonth() >= 7 ? now.getFullYear() : now.getFullYear() - 1;
    const jz = /(^|[^a-z])jz/i.test(excelName || "") && !/hjz/i.test(excelName || "");
    return {
      schule: "Sonnenberg-Realschule plus\nMusterstadt",
      untertitel: "- Integrative Realschule plus -",
      ort: "Musterstadt",
      zeugnisart: jz ? "Jahreszeugnis" : "Halbjahreszeugnis",
      schuljahr: m ? `20${m[1]}/${m[2]}` : `${y}/${String(y + 1).slice(2)}`,
      datum: now.toLocaleDateString("de-DE", { day: "2-digit", month: "2-digit", year: "numeric" }),
      fehlzeiten: jz ? "hj2" : "hj1", // Jahreszeugnis: Spalten „Fehlzeiten JZ“ (zweiter Block)
      bereiche: {},
    };
  }

  // ------------------------------------------------------------ Hilfen
  const norm = (s) => String(s == null ? "" : s).replace(/ /g, " ").replace(/\s+/g, " ").trim();
  const kuerzelKey = (s) =>
    norm(s).toLowerCase().replace(/^[\d/]+[_.]\d+\s*/, "")
      .normalize("NFD").replace(/[̀-ͯ]/g, "").replace(/[^a-z0-9]/g, "");
  const cleanKuerzel = (s) => norm(s).replace(/^[\d/]+[_.]\d+\s*/, "").replace(/(\w)-\s?(\w)/g, "$1$2");

  function fachConfig(sheet) {
    const t = sheet.title.toLowerCase();
    return FAECHER.find((f) => new RegExp(f.match, "i").test(t)) || { titel: sheet.title };
  }

  function bereichTitel(settings, fachTitel, kuerzel, explicit, sheetName) {
    if (!norm(kuerzel)) return "";
    const k = `${fachTitel}|${kuerzelKey(kuerzel)}`;
    if (settings.bereiche && k in settings.bereiche) return settings.bereiche[k];
    if (explicit) return norm(kuerzel) === "-" ? "" : norm(kuerzel); // V7-Vorlage: Überschrift steht ausgeschrieben im Excel
    const k0 = `|${kuerzelKey(kuerzel)}`;
    if (/^\s*5/.test(sheetName || "") && (k in BEREICHE_K5 || k0 in BEREICHE_K5)) return k in BEREICHE_K5 ? BEREICHE_K5[k] : BEREICHE_K5[k0];
    if (k in BEREICHE) return BEREICHE[k] === "-" ? "" : BEREICHE[k];
    return cleanKuerzel(kuerzel);
  }

  /** Liste aller Bereiche (für den Editor). */
  function listBereiche(excel, settings) {
    const out = [], seen = new Set();
    for (const sh of excel.sheets) {
      const f = fachConfig(sh);
      for (const c of sh.comps) {
        if (!norm(c.bereich)) continue;
        const split = f.split && new RegExp(f.split.bereich, "i").test(c.bereich);
        if (split) continue;
        const key = `${f.titel}|${kuerzelKey(c.bereich)}`;
        if (seen.has(key)) continue;
        seen.add(key);
        out.push({ key, fach: f.titel || sh.title, kuerzel: norm(c.bereich), titel: bereichTitel(settings, f.titel, c.bereich, sh.explicit, sh.name) });
      }
    }
    return out;
  }

  // ------------------------------------------------------------ Modell
  function buildModel(excel, st, settings, ov) {
    ov = ov || {};
    const faecher = [];
    // Zeugnisart je Kind: kompetenz (Standard) | noten (Noten + Sozial-/Arbeitsverhalten) | beide
    const typ = st.zeugnisTyp || "kompetenz";
    for (const sh of excel.sheets) {
      if (!sh.comps.length) continue;
      const f = fachConfig(sh);
      // Notenzeugnis: keine Kompetenztabellen (Sozialverhalten als Kopfnoten); mit Kopfnoten auch ohne Sozialtabelle
      if (typ === "noten" && (!f.split || (excel.kopfnotenNamen && excel.kopfnotenNamen.length) || (st.kopfnoten && st.kopfnoten.length))) continue;
      const ci = C.findStudentCol(sh, st);
      const parts = [{ cfg: f, comps: [] }];
      if (f.split) parts.push({ cfg: Object.assign({ match: f.match }, f.split), comps: [] });
      for (const c of sh.comps) {
        const toSplit = f.split && new RegExp(f.split.bereich, "i").test(c.bereich);
        parts[toSplit ? 1 : 0].comps.push(c);
      }
      const txt = ci >= 0 && sh.texte ? sh.texte[ci] || "" : "";
      for (const p of parts) {
        if (!p.comps.length) continue;
        if (typ === "noten" && p === parts[1]) continue;
        const id = `${sh.name}#${p.cfg.titel}`;
        if (txt && p === parts[0]) {
          // Text statt Tabelle (z. B. Fördergutachten)
          const on = id in (ov.faecher || {}) ? ov.faecher[id] : true;
          faecher.push({ id, sheet: sh.name, titel: p.cfg.titel, auto: true, on, filled: 1, layout: "text", text: txt,
            abschnitt: p.cfg.abschnitt || LERN, vorTitel: p.cfg.vorTitel || "", skala: p.cfg.skala || SKALA, rows: [] });
          continue;
        }
        const rows = [];
        let lastB = null;
        let filled = 0;
        // Vorgabe „Bereich ausblenden“ nur, wenn sie für alle Bereiche des Blatts gilt (sonst uneinheitlich)
        const titles = p.comps.map((c) => (p === parts[1] ? "" : bereichTitel(settings, p.cfg.titel, c.bereich, sh.explicit, sh.name)));
        const someShown = !sh.explicit && titles.some((t) => t);
        p.comps.forEach((c, i) => {
          if (someShown && !titles[i] && norm(c.bereich)) {
            const k = `${p.cfg.titel}|${kuerzelKey(c.bereich)}`;
            if (!(settings.bereiche && k in settings.bereiche) && BEREICHE[k] !== "-") titles[i] = cleanKuerzel(c.bereich);
          }
        });
        for (const [ix, c] of p.comps.entries()) {
          const key = `${sh.name}|${c.excelRow}`;
          const excelRaw = ci >= 0 ? String(c.values[ci] ?? "").trim() : "";
          const edited = !!(ov.werte && key in ov.werte);
          const raw = edited ? String(ov.werte[key]) : excelRaw;
          const r = ci >= 0 || edited ? C.parseRating(raw) : { kind: "empty" };
          if (r.kind !== "empty") filled++;
          const bt = titles[ix];
          if (bt && bt !== lastB) rows.push({ type: "bereich", text: bt });
          lastB = bt || lastB;
          rows.push({ type: "komp", text: c.text, rating: r.kind === "invalid" ? { kind: "empty" } : r, missing: r.kind === "empty" || r.kind === "invalid", key, raw, excelRaw, edited, invalid: r.kind === "invalid" });
        }
        const auto = filled > 0;
        const on = id in (ov.faecher || {}) ? ov.faecher[id] : auto;
        faecher.push({
          id, sheet: sh.name, titel: p.cfg.titel, auto, on, filled,
          layout: p === parts[1] ? "medien" : f.split ? "soz" : "std",
          abschnitt: p.cfg.abschnitt || LERN, vorTitel: p.cfg.vorTitel || "",
          skala: p.cfg.skala || SKALA, rows,
        });
      }
    }
    // nf: hochgestellte Nummer am Kreuz (Fußnote aus dem Excel, z. B. „nf 2)“, sonst 1) -> Begründung in der Zeugnisbemerkung
    // nf-Vorlage (Zeilen „nf-Begründung“): Nummer pro Kind über alle Fächer, gleicher Text = gleiche Nummer
    const nfG = C.nfNummern(excel, st, (sh, c, ci) => {
      if (typ === "noten" && !(fachConfig(sh).split && !new RegExp(fachConfig(sh).split.bereich, "i").test(c.bereich))) return { kind: "empty" };
      if (sh.texte && sh.texte[ci] && !(fachConfig(sh).split && new RegExp(fachConfig(sh).split.bereich, "i").test(c.bereich))) return { kind: "empty" };
      const k = `${sh.name}|${c.excelRow}`;
      return C.parseRating(ov.werte && k in ov.werte ? String(ov.werte[k]) : String(c.values[ci] ?? "").trim());
    });
    const nfNrs = new Set();
    for (const fa of faecher) for (const r of fa.rows) if (r.type === "komp" && r.rating.kind === "nf") {
      const n = nfG && nfG.nr.has(r.key) ? nfG.nr.get(r.key) : r.rating.footnote ? +(String(r.rating.footnote).match(/\d+/) || [1])[0] : 1;
      r.nfNr = n; if (fa.on) nfNrs.add(n);
    }
    const f = st.fehl, hj = settings.fehlzeiten;
    const pick = (k) => hj === "sum" ? (f[0][k] || 0) + (f[1][k] || 0) : (f[hj === "hj2" ? 1 : 0][k] || 0);
    return {
      vorname: st.vorname, nachname: st.nachname, klasse: st.klasse,
      settings, faecher,
      e: pick("e"), ue: pick("ue"),
      bemerkung: ov.bemerkung != null ? ov.bemerkung : st.zeugnisBem || "",
      bemerkungQuelle: ov.bemerkung != null ? "manuell" : st.zeugnisBem ? "excel" : "",
      nfNrs: [...nfNrs].sort((a, b) => a - b),
      nfBegr: nfG ? nfG.lines : null, nfWarn: nfG ? nfG.warn : [],
      typ, noten: typ === "kompetenz" ? [] : (st.noten || []).filter((n) => norm(n.note)),
      kopfnoten: typ === "kompetenz" ? [] : (st.kopfnoten || []).filter((n) => norm(n.note)),
    };
  }

  // ------------------------------------------------------------ HTML
  const esc = (s) => String(s ?? "").replace(/[&<>"]/g, (c) => ({ "&": "&amp;", "<": "&lt;", ">": "&gt;", '"': "&quot;" }[c]));
  // Kästchen und Leiste als Inline-SVG: wird immer gedruckt (auch ohne „Hintergrundgrafiken“)
  const box = (on) => `<svg class="cb" viewBox="0 0 32 32" aria-hidden="true"><rect x=".9" y=".9" width="30.2" height="30.2" fill="#fff" stroke="#000" stroke-width="1.8"/>${on ? '<path d="M1 1L31 31M31 1L1 31" stroke="#000" stroke-width="1.8"/>' : ""}</svg>`;
  // Abschnittsbreiten der Leiste in 1/100 mm (Wert 0 = 20 % des ersten Schritts, wie im Word-Export)
  const BAR_W = [129, 516, 646, 646, 647, 646, 646, 646, 647];
  const BAR_TOTAL = BAR_W.reduce((a, b) => a + b, 0);
  function barSvg(v) {
    let x = 0, fill = 0;
    BAR_W.forEach((w, i) => { if (i <= v) fill = x + w; x += w; });
    const H = 388; // 11 pt
    return `<svg class="bar" viewBox="0 0 ${BAR_TOTAL} ${H}" preserveAspectRatio="none" aria-hidden="true"><rect x="0" y="0" width="${BAR_TOTAL}" height="${H}" fill="#fff"/>${fill ? `<rect x="0" y="0" width="${fill}" height="${H}" fill="#5B9BD5"/>` : ""}<rect x="13" y="13" width="${BAR_TOTAL - 26}" height="${H - 26}" fill="none" stroke="#595959" stroke-width="26"/></svg>`;
  }
  const tage = (n) => (n === 1 ? "Tag" : "Tage");

  function fachKopfHtml(m, fa, fortsetzung) {
    if (fa.layout === "text") return `<div class="tfk${fortsetzung ? " cont" : ""}"><b>${esc(fa.titel)}:</b>${fortsetzung ? " <i>(Fortsetzung)</i>" : ""}</div>`;
    const sk = fa.skala;
    return `<div class="g fk fk-${fa.layout || "std"}${fortsetzung ? " cont" : ""}">
      <div class="fkt">${fa.titel ? `<b>${esc(fa.titel)}:</b>&nbsp;&nbsp;&nbsp;` : ""}${esc(m.vorname)} ...</div>
      <div class="lab c2">nicht<br>feststellbar</div>
      ${sk.map((t, k) => `<div class="lab s${k + 1}">${esc(t).replace(/\n/g, "<br>")}</div>`).join("")}
      <div class="lab c13">nicht<br>gefordert</div></div>`;
  }
  function kompHtml(row) {
    const r = row.rating, v = r.kind === "value" ? r.value : -1;
    const bar = `<div class="scw">${barSvg(v)}</div>`;
    const inp = row.key ? `<input class="wert${row.edited ? " edited" : ""}${row.invalid ? " bad" : ""}" data-key="${esc(row.key)}" value="${esc(row.raw)}" title="${row.edited ? `geändert – im Excel: ${esc(row.excelRaw || "leer")}` : "Wert aus dem Excel"} (0–8, nf, ng; leer = keine Bewertung)">` : "";
    return `<div class="g kr${row.missing ? " missing" : ""}">${inp}<div class="kt">${esc(row.text)}</div><div class="c2 cbw">${box(r.kind === "nf")}${r.kind === "nf" ? `<sup class="nfn">${row.nfNr || 1}</sup>` : ""}</div>${bar}<div class="c13 cbw">${box(r.kind === "ng")}</div></div>`;
  }

  /** Welche Kompetenzzeilen mit der nächsten zusammenbleiben (gleiche Regel im Word-Export). */
  function keepPlan(n) {
    if (n <= 4) return Array.from({ length: n }, (_, i) => i < n - 1);
    return Array.from({ length: n }, (_, i) => i === 0 || i === n - 2);
  }

  const NOTEN_WORT = { 1: "sehr gut", 2: "gut", 3: "befriedigend", 4: "ausreichend", 5: "mangelhaft", 6: "ungenügend" };
  const NOTEN_TITEL = "Leistungen in den Fächern";
  /** Zeugnisnote als Wort (1–6), sonst der Text, wie er eingetragen ist (z. B. „befreit“). */
  const notenWort = (n) => { const t = norm(n); return /^[1-6]$/.test(t) ? NOTEN_WORT[t] : t; };
  function notenHtml(m, liste) {
    return `<div class="noten">${(liste || m.noten).map((n) => `<div class="nr"><span class="nfa">${esc(n.fach)}</span><span class="nw">${esc(notenWort(n.note))}</span></div>`).join("")}</div>`;
  }

  /** Lage im Kopf aus der geladenen Mustervorlage (ui.html setzt ZEUGNIS_KOPF), sonst CSS-Standard */
  /** Eigene Textfelder aus dem Layout-Editor (Kopf bzw. Schlussteil); dx/dy = Ausgleich zur Vorschau */
  function felderHtml(liste, m, dx, dy, cls) {
    const ft = global.ZeugnisMaster && global.ZeugnisMaster.feldText ? global.ZeugnisMaster.feldText : (t) => t;
    return (liste || []).map((f, i) => `<div class="${cls}" data-i="${i}" style="left:${f.x + dx}pt;top:${f.y + dy}pt;width:${f.w}pt;font-size:${+f.size || 11}pt;line-height:${(+f.size || 11) * 1.15}pt;text-align:${f.align || "left"};${f.bold ? "font-weight:700;" : ""}${f.italic ? "font-style:italic;" : ""}">${esc(ft(f.text, m)).replace(/\n/g, "<br>") || "&nbsp;"}</div>`).join("");
  }
  const kopfStil = (n) => (global.ZEUGNIS_KOPF && global.ZEUGNIS_KOPF[n] ? ` style="${global.ZEUGNIS_KOPF[n]}"` : "");

  /** Erzeugt die Blockliste (Bausteine für den Seitenumbruch). */
  function blocks(m) {
    const s = m.settings, out = [];
    const sjLang = String(s.schuljahr || "").replace(/^(\d{2})(\d{2})\/(\d{2})$/, "$1$2/$1$3");
    out.push({ kind: "kopf", html: `<div class="kopf"${global.ZEUGNIS_KOPF && global.ZEUGNIS_KOPF.dy ? ` style="--dy:${global.ZEUGNIS_KOPF.dy}"` : ""}>
      <img class="wap"${kopfStil("wap")} src="${global.ZEUGNIS_ASSETS.wappen}" alt="">
      <div class="schule"${kopfStil("schule")}><div class="sn"${kopfStil("sn")}>${esc(s.schule).replace(/\n/g, "<br>")}</div><div class="su"${kopfStil("su")}>${esc(s.untertitel)}</div><div class="za"${kopfStil("za")}>${esc(s.zeugnisart)}</div></div>
      <img class="logo"${kopfStil("logo")} src="${global.ZEUGNIS_ASSETS.logo}" alt="">
      <div class="t l1">Vor- und Familienname:</div><div class="t v1">${esc(m.vorname)} ${esc(m.nachname)}</div>
      <div class="t l2">Klasse:</div><div class="t v2">${esc(m.klasse)}</div>
      <div class="t l3">Schuljahr:</div><div class="t v3">${esc(sjLang)}</div>${global.ZEUGNIS_KOPF ? felderHtml(global.ZEUGNIS_KOPF.felder, m, global.ZEUGNIS_KOPF.fdx || 0, global.ZEUGNIS_KOPF.fdy || 0, "kfeld") : ""}</div>` });
    let abschnitt = null, notenDa = !(m.noten && m.noten.length);
    // Kopfnoten (Notenzeugnis): statt der Tabelle zum Sozial- und Arbeitsverhalten
    if (m.kopfnoten && m.kopfnoten.length) {
      out.push({ kind: "abschnitt", keep: true, html: `<div class="abs">${FAECHER[0].abschnitt}</div>` });
      out.push({ kind: "noten", html: notenHtml(m, m.kopfnoten) });
      out.push({ kind: "gap", html: `<div class="gap gap-std"></div>`, fach: null });
      abschnitt = FAECHER[0].abschnitt;
    }
    // Notenblock nach dem Sozial- und Arbeitsverhalten, vor den Aussagen über Lernentwicklung
    const notenBlock = () => {
      notenDa = true;
      out.push({ kind: "abschnitt", keep: true, html: `<div class="abs">${NOTEN_TITEL}</div>` });
      out.push({ kind: "noten", html: notenHtml(m) });
      out.push({ kind: "gap", html: `<div class="gap gap-std"></div>`, fach: null });
      abschnitt = NOTEN_TITEL;
    };
    for (const fa of m.faecher.filter((f) => f.on)) {
      if (!notenDa && fa.layout !== "soz") notenBlock();
      if (fa.abschnitt !== abschnitt) { abschnitt = fa.abschnitt; out.push({ kind: "abschnitt", keep: true, html: `<div class="abs">${esc(abschnitt)}</div>` }); }
      if (fa.vorTitel) out.push({ kind: "vortitel", keep: true, html: `<div class="vt">${esc(fa.vorTitel)}</div>` });
      out.push({ kind: "fachkopf", keep: true, fach: fa, html: fachKopfHtml(m, fa, false) });
      if (fa.layout === "text") {
        // Absätze einzeln, damit der Seitenumbruch zwischen ihnen liegen kann; erster bleibt beim Fachtitel
        // lange Absätze an Satzgrenzen in Stücke teilen (Seitenumbruch auch innerhalb eines langen Gutachtens)
        for (const par of String(fa.text).split(/\n\s*\n/)) {
          const sents = par.trim().match(/[^.!?\n]+(?:[.!?]+["“”»]?|\n|$)\s*/g) || [par];
          const chunks = [""];
          for (const x of sents) { if (chunks[chunks.length - 1].length + x.length > 600 && chunks[chunks.length - 1]) chunks.push(""); chunks[chunks.length - 1] += x; }
          chunks.forEach((t, i) => out.push({ kind: "text", fach: fa, html: `<div class="tft${i < chunks.length - 1 ? " cnt" : ""}">${esc(t.trim()).replace(/\n/g, "<br>")}</div>` }));
        }
        out.push({ kind: "gap", html: `<div class="gap gap-std"></div>`, fach: null });
        continue;
      }
      const komp = [];
      for (const r of fa.rows) {
        if (r.type === "bereich") out.push({ kind: "bereich", keep: true, fach: fa, html: `<div class="ber">• ${esc(r.text)}</div>` });
        else { const b = { kind: "komp", fach: fa, html: kompHtml(r) }; komp.push(b); out.push(b); }
      }
      // kleine Fächer nicht trennen; sonst mind. 2 Zeilen oben und unten zusammenhalten (wie im Word-Export)
      keepPlan(komp.length).forEach((k, i) => { if (k) komp[i].keep = true; });
      out.push({ kind: "gap", html: `<div class="gap gap-${fa.layout}"></div>`, fach: null });
    }
    if (!notenDa) notenBlock();
    const bem = norm(m.bemerkung) ? esc(m.bemerkung).replace(/\n/g, "<br>") : "- keine –";
    out.push({ kind: "schluss", html: `<div class="schluss">
      <div class="s1"><span>Versäumt wurden entschuldigt</span><span class="ul n">${m.e}</span><span>${tage(m.e)}, unentschuldigt</span><span class="ul n">${m.ue}</span><span>${tage(m.ue)}.</span></div>
      <div class="s2"><span class="bl">Bemerkungen:</span><div class="bemt">${bem}</div></div>
      <div class="s3">Das Zeugnis besteht aus <span class="npages">?</span> Seiten.</div>
      <div class="s4"><span>${esc(s.ort)}, den</span><span class="ul d">${esc(s.datum)}</span></div>
      <div class="sig"><div class="a">Schulleiter(in)</div><div class="b">Klassenleiter(in)</div></div>
      <div class="sig"><div class="a">Ein(e) Erziehungsberechtigte(r)</div></div>${global.ZEUGNIS_FUSS ? felderHtml(global.ZEUGNIS_FUSS.felder, m, 0, 0, "sfeld") : ""}</div>` });
    if (m.faecher.some((f) => f.on && f.layout !== "text")) out.push({ kind: "legende", html: `<div class="leg"><b class="lt">Erläuterung der Kompetenzeinschätzung:</b>${LEGENDE.map(([a, b]) => `<div class="lr"><span>${esc(a)}:</span><span>${esc(b)}</span></div>`).join("")}</div>` });
    return out;
  }

  /**
   * Seitenumbruch: misst jeden Block im Messcontainer und verteilt ihn auf A4-Seiten.
   * measureEl: unsichtbarer Container mit Inhaltsbreite; pageContentPx: nutzbare Höhe.
   */
  function paginate(m, measureEl, heights) {
    const bl = blocks(m);
    // Fortlaufend messen (wie auf der Seite, inkl. Margin-Collapse): Höhe = Abstand zum nächsten Block
    measureEl.innerHTML = `<div class="mb">${bl.map((b) => b.html).join("")}<div class="sent"></div></div><div class="mb">${fachKopfHtml(m, { titel: "X", skala: SKALA }, true)}</div>`;
    const flow = [...measureEl.children[0].children];
    bl.forEach((b, i) => (b.h = flow[i + 1].getBoundingClientRect().top - flow[i].getBoundingClientRect().top));
    const kids = [...measureEl.children];
    const contHeight = kids[kids.length - 1].getBoundingClientRect().height;

    const pages = [];
    let cur = [], used = 0, first = true, curFach = null;
    const cap = () => (first ? heights.first : heights.other);
    const newPage = () => { pages.push(cur); cur = []; used = 0; first = false; };

    for (let i = 0; i < bl.length; i++) {
      // Einheit: Block + alle folgenden, solange keep gesetzt (bleibt mit dem nächsten zusammen)
      let j = i, h = bl[i].h;
      while (bl[j].keep && j + 1 < bl.length) { j++; h += bl[j].h; }
      const unit = bl.slice(i, j + 1);
      const contFach = unit[0].kind !== "fachkopf" && unit[0].kind !== "abschnitt" && unit[0].kind !== "vortitel" && unit[0].fach ? unit[0].fach : null;
      // Leerabsatz nach einer Tabelle braucht in Word etwas mehr Platz als gemessen (~8pt)
      const extra = unit[0].kind === "gap" ? (8 * 96) / 72 : 0;
      if (used + h + extra > cap() && cur.length) {
        // Leerabsatz passt nicht mehr: Word schiebt ihn an den Anfang der nächsten Seite
        newPage();
        if (contFach) { cur.push({ kind: "fachkopf", html: fachKopfHtml(m, contFach, true) }); used += contHeight; }
      }
      for (const b of unit) { cur.push(b); used += b.h; }
      if (unit.some((b) => b.kind === "fachkopf")) curFach = unit.find((b) => b.kind === "fachkopf").fach;
      i = j;
    }
    if (cur.length) pages.push(cur);
    // Leerabsatz der Vorlage blieb auf der Vorseite -> Schlussblock ohne Vorabstand (wie Word)
    for (let k = 1; k < pages.length; k++) {
      const f = pages[k][0], prev = pages[k - 1][pages[k - 1].length - 1];
      if (f && f.kind === "schluss" && prev && prev.kind === "gap") pages[k][0] = Object.assign({}, f, { html: f.html.replace('class="schluss"', 'class="schluss nogap"') });
    }
    return pages;
  }

  function pagesHtml(m, pages) {
    const s = m.settings, n = pages.length;
    return pages.map((p, i) => `<section class="page">
      ${i ? `<div class="ph"><span>Vor- und Familienname: ${esc(m.vorname)} ${esc(m.nachname)}</span><span>Seite ${i + 1} des ${esc(s.zeugnisart === "Jahreszeugnis" ? "Jahreszeugnisses" : "Halbjahreszeugnisses")}, Schuljahr ${esc(s.schuljahr)}</span></div>` : ""}
      <div class="pc">${p.map((b) => b.html).join("").replace('<span class="npages">?</span> Seiten', n === 1 ? '1 Seite' : n + ' Seiten')}</div>
      <div class="pf">Seite ${i + 1} von ${n}</div></section>`).join("");
  }

  // ------------------------------------------------------------ DOCX
  const x = (s) => String(s ?? "").replace(/[&<>"]/g, (c) => ({ "&": "&amp;", "<": "&lt;", ">": "&gt;", '"': "&quot;" }[c]));
  const TW = (mm) => Math.round(mm * 56.6929);
  // Spalten (mm): Text | nf | Abstand | 9 × Skala | Abstand | ng  = 175 mm Inhaltsbreite
  const COLS_MM = [97.5, 12, 2, 5.5, 5.5, 5.5, 5.5, 5.5, 5.5, 5.5, 5.5, 5.5, 2, 12];
  const COLS = COLS_MM.map(TW);
  const BLUE = "5B9BD5";

  function run(text, o = {}) {
    const rp = [];
    if (o.font) rp.push(`<w:rFonts w:ascii="${o.font}" w:hAnsi="${o.font}" w:cs="${o.font}" w:eastAsia="${o.font}"/>`);
    if (o.b) rp.push("<w:b/>");
    if (o.i) rp.push("<w:i/>");
    if (o.color) rp.push(`<w:color w:val="${o.color}"/>`);
    if (o.sz) rp.push(`<w:sz w:val="${o.sz}"/><w:szCs w:val="${o.sz}"/>`);
    return `<w:r>${rp.length ? `<w:rPr>${rp.join("")}</w:rPr>` : ""}<w:t xml:space="preserve">${x(text)}</w:t></w:r>`;
  }
  const field = (instr, shown, o = {}) =>
    `<w:r><w:fldChar w:fldCharType="begin"/></w:r><w:r><w:instrText xml:space="preserve"> ${instr} </w:instrText></w:r><w:r><w:fldChar w:fldCharType="separate"/></w:r>${run(shown, o)}<w:r><w:fldChar w:fldCharType="end"/></w:r>`;
  function para(inner, o = {}) {
    const pp = [];
    if (o.keepNext) pp.push("<w:keepNext/>");
    if (o.keepLines) pp.push("<w:keepLines/>");
    pp.push(`<w:spacing w:before="${o.before || 0}" w:after="${o.after || 0}"/>`);
    if (o.ind) pp.push(`<w:ind w:left="${o.ind}" w:hanging="${o.hanging || 0}"/>`);
    if (o.jc) pp.push(`<w:jc w:val="${o.jc}"/>`);
    return `<w:p><w:pPr>${pp.join("")}</w:pPr>${inner}</w:p>`;
  }
  function cell(w, inner, o = {}) {
    const tp = [`<w:tcW w:w="${w}" w:type="dxa"/>`];
    if (o.span) tp.push(`<w:gridSpan w:val="${o.span}"/>`);
    if (o.borders) tp.push(`<w:tcBorders>${o.borders}</w:tcBorders>`);
    if (o.fill) tp.push(`<w:shd w:val="clear" w:color="auto" w:fill="${o.fill}"/>`);
    tp.push(`<w:vAlign w:val="${o.valign || "center"}"/>`);
    return `<w:tc><w:tcPr>${tp.join("")}</w:tcPr>${inner || para("")}</w:tc>`;
  }
  const sideB = (c = "8EAADB") => `<w:top w:val="single" w:sz="4" w:color="${c}"/><w:bottom w:val="single" w:sz="4" w:color="${c}"/><w:left w:val="single" w:sz="4" w:color="${c}"/><w:right w:val="single" w:sz="4" w:color="${c}"/>`;
  const chk = (on) => para(run(on ? "☒" : "☐", { font: "Segoe UI Symbol", sz: 22 }), { jc: "center" });
  function row(cells, o = {}) {
    const trp = ["<w:cantSplit/>"];
    if (o.header) trp.push("<w:tblHeader/>");
    if (o.h) trp.push(`<w:trHeight w:val="${o.h}"/>`);
    return `<w:tr><w:trPr>${trp.join("")}</w:trPr>${cells}</w:tr>`;
  }
  function table(rows, cols, o = {}) {
    return `<w:tbl><w:tblPr><w:tblW w:w="${cols.reduce((a, b) => a + b, 0)}" w:type="dxa"/><w:tblLayout w:type="fixed"/><w:tblCellMar><w:top w:w="15" w:type="dxa"/><w:left w:w="40" w:type="dxa"/><w:bottom w:w="15" w:type="dxa"/><w:right w:w="40" w:type="dxa"/></w:tblCellMar></w:tblPr><w:tblGrid>${cols.map((c) => `<w:gridCol w:w="${c}"/>`).join("")}</w:tblGrid>${rows}</w:tbl>`;
  }

  function fachTable(m, fa) {
    const sk = fa.skala;
    const lab = (t) => para(run(t, { sz: 13, color: "404040" }), { jc: "center" });
    const head = row(
      cell(COLS[0], para((fa.titel ? run(fa.titel + ":", { b: true, sz: 21 }) + run("    ", { sz: 21 }) : "") + run(`${m.vorname} ...`, { sz: 21 }), { keepNext: true })) +
      cell(COLS[1], lab("nicht fest\u00ADstellbar")) + cell(COLS[2], "") +
      cell(COLS[3] * 2, lab(sk[0]), { span: 2 }) + cell(COLS[3] * 2, lab(sk[1]), { span: 2 }) +
      cell(COLS[3] * 2, lab(sk[2]), { span: 2 }) + cell(COLS[3] * 3, lab(sk[3]), { span: 3 }) +
      cell(COLS[12], "") + cell(COLS[13], lab("nicht gefordert")), { header: true });
    let body = "";
    for (const r of fa.rows) {
      if (r.type === "bereich") {
        body += row(cell(COLS.reduce((a, b) => a + b, 0), para(run("• " + r.text, { b: true, sz: 19 }), { keepNext: true, before: 60 }), { span: COLS.length }));
        continue;
      }
      const v = r.rating.kind === "value" ? r.rating.value : -1;
      let cells = cell(COLS[0], para(run(r.text, { sz: 18 }), { ind: 170, hanging: 170 })) + cell(COLS[1], chk(r.rating.kind === "nf")) + cell(COLS[2], "");
      for (let k = 0; k < 9; k++) cells += cell(COLS[3 + k], para(run("", { sz: 8 })), { fill: k <= v ? BLUE : "FFFFFF", borders: sideB() });
      cells += cell(COLS[12], "") + cell(COLS[13], chk(r.rating.kind === "ng"));
      body += row(cells, { h: 260 });
      body += `<w:tr><w:trPr><w:cantSplit/><w:trHeight w:val="70" w:hRule="exact"/></w:trPr>${cell(COLS.reduce((a, b) => a + b, 0), para(run("", { sz: 4 })), { span: COLS.length })}</w:tr>`;
    }
    return table(head + body, COLS) + para("", { after: 120 });
  }

  function imageXml(rid, id, wmm, hmm, name) {
    const cx = Math.round(wmm * 36000), cy = Math.round(hmm * 36000);
    return `<w:r><w:drawing><wp:inline distT="0" distB="0" distL="0" distR="0"><wp:extent cx="${cx}" cy="${cy}"/><wp:docPr id="${id}" name="${name}"/><a:graphic xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/picture"><pic:pic xmlns:pic="http://schemas.openxmlformats.org/drawingml/2006/picture"><pic:nvPicPr><pic:cNvPr id="${id}" name="${name}"/><pic:cNvPicPr/></pic:nvPicPr><pic:blipFill><a:blip r:embed="${rid}"/><a:stretch><a:fillRect/></a:stretch></pic:blipFill><pic:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="${cx}" cy="${cy}"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></pic:spPr></pic:pic></a:graphicData></a:graphic></wp:inline></w:drawing></w:r>`;
  }

  function documentXml(m) {
    const s = m.settings;
    let b = "";
    // Kopf mit Logos
    const lines = s.schule.split("\n").map((l) => para(run(l, { b: true, sz: 36 }), { jc: "center" })).join("");
    b += table(row(
      cell(TW(35), para(imageXml("rIdImg1", 1, 22, 27, "Wappen"), { jc: "left" })) +
      cell(TW(105), lines + para(run(s.untertitel, { sz: 22 }), { jc: "center" }) + para(run(s.zeugnisart, { b: true, sz: 36 }), { jc: "center", before: 160 })) +
      cell(TW(35), para(imageXml("rIdImg2", 2, 27, 27, "Logo"), { jc: "right" }))), [TW(35), TW(105), TW(35)]);
    const ul = `<w:bottom w:val="single" w:sz="4" w:color="000000"/>`;
    b += para("", { after: 200 });
    b += table(
      row(cell(TW(45), para(run("Vor- und Familienname:", { sz: 21 }))) + cell(TW(130), para(run(`${m.vorname} ${m.nachname}`, { sz: 21 })), { borders: ul, span: 3 })) +
      row(cell(TW(45), para(run("Klasse:", { sz: 21 }), { jc: "right" })) + cell(TW(50), para(run(m.klasse, { sz: 21 })), { borders: ul }) + cell(TW(30), para(run("Schuljahr:", { sz: 21 }), { jc: "right" })) + cell(TW(50), para(run(s.schuljahr, { sz: 21 })), { borders: ul }), { h: 420 }),
      [TW(45), TW(50), TW(30), TW(50)]);
    let abschnitt = null;
    for (const fa of m.faecher.filter((f) => f.on)) {
      if (fa.abschnitt !== abschnitt) { abschnitt = fa.abschnitt; b += para(run(abschnitt, { b: true, sz: 22 }), { keepNext: true, before: 280, after: 120 }); }
      if (fa.vorTitel) b += para(run(fa.vorTitel, { b: true, sz: 22 }), { keepNext: true, before: 120, after: 80 });
      b += fachTable(m, fa);
    }
    // Schluss
    b += para(run("Versäumt wurden entschuldigt ") + run(String(m.e), { b: true }) + run(` ${tage(m.e)}, unentschuldigt `) + run(String(m.ue), { b: true }) + run(` ${tage(m.ue)}.`), { before: 240, after: 160, keepNext: true });
    b += para(run("Bemerkungen:", { b: true }), { keepNext: true });
    const bem = norm(m.bemerkung) ? m.bemerkung.split("\n") : ["– keine –"];
    b += bem.map((l) => para(run(l), { keepNext: true })).join("");
    b += para(run("Das Zeugnis besteht aus ") + field("NUMPAGES", "?") + run(" Seiten."), { before: 240, keepNext: true });
    b += para(run(`${s.ort}, den ${s.datum}`), { before: 160, after: 600, keepNext: true });
    const top = `<w:top w:val="single" w:sz="4" w:color="000000"/>`;
    b += table(row(cell(TW(75), para(run("Schulleiter(in)", { sz: 18 })), { borders: top, valign: "top" }) + cell(TW(25), "") + cell(TW(75), para(run("Klassenleiter(in)", { sz: 18 })), { borders: top, valign: "top" })), [TW(75), TW(25), TW(75)]);
    b += para("", { after: 600, keepNext: true });
    b += table(row(cell(TW(75), para(run("Ein(e) Erziehungsberechtigte(r)", { sz: 18 })), { borders: top, valign: "top" }) + cell(TW(100), "")), [TW(75), TW(100)]);
    // Legende
    b += para(run("Erläuterung der Kompetenzeinschätzung:", { b: true, sz: 18 }), { before: 360, after: 80, keepNext: true });
    b += table(LEGENDE.map(([k, v]) => row(cell(TW(40), para(run(k + ":", { sz: 17, b: true }))) + cell(TW(135), para(run(v, { sz: 17 }))))).join(""), [TW(40), TW(135)]);

    const sect = `<w:sectPr><w:headerReference w:type="default" r:id="rIdH1"/><w:footerReference w:type="default" r:id="rIdF1"/><w:footerReference w:type="first" r:id="rIdF1"/><w:pgSz w:w="11906" w:h="16838"/><w:pgMar w:top="950" w:right="851" w:bottom="706" w:left="1134" w:header="504" w:footer="369" w:gutter="0"/><w:titlePg/></w:sectPr>`;
    return `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing"><w:body>${b}${sect}</w:body></w:document>`;
  }

  function headerXml(m) {
    const s = m.settings;
    const gen = s.zeugnisart === "Jahreszeugnis" ? "Jahreszeugnisses" : "Halbjahreszeugnisses";
    return `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><w:hdr xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">${para(
      run(`Vor- und Familienname: ${m.vorname} ${m.nachname}`, { sz: 17 }) + `<w:r><w:tab/></w:r>` + run("Seite ", { sz: 17 }) + field("PAGE", "2", { sz: 17 }) + run(` des ${gen}, Schuljahr ${s.schuljahr}`, { sz: 17 })
    ).replace("<w:pPr>", `<w:pPr><w:tabs><w:tab w:val="right" w:pos="${TW(175)}"/></w:tabs><w:pBdr><w:bottom w:val="single" w:sz="4" w:color="808080"/></w:pBdr>`)}</w:hdr>`;
  }
  const footerXml = () => `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><w:ftr xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">${para(run("Seite ", { sz: 17 }) + field("PAGE", "1", { sz: 17 }) + run(" von ", { sz: 17 }) + field("NUMPAGES", "1", { sz: 17 }), { jc: "center" })}</w:ftr>`;

  const STYLES = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><w:styles xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:docDefaults><w:rPrDefault><w:rPr><w:rFonts w:ascii="Arial" w:hAnsi="Arial" w:cs="Arial" w:eastAsia="Arial"/><w:sz w:val="20"/><w:szCs w:val="20"/><w:lang w:val="de-DE"/></w:rPr></w:rPrDefault><w:pPrDefault><w:pPr><w:spacing w:after="0" w:line="240" w:lineRule="auto"/></w:pPr></w:pPrDefault></w:docDefaults><w:style w:type="paragraph" w:default="1" w:styleId="Standard"><w:name w:val="Normal"/></w:style><w:style w:type="table" w:default="1" w:styleId="NormaleTabelle"><w:name w:val="Normal Table"/><w:tblPr><w:tblInd w:w="0" w:type="dxa"/><w:tblCellMar><w:top w:w="0" w:type="dxa"/><w:left w:w="108" w:type="dxa"/><w:bottom w:w="0" w:type="dxa"/><w:right w:w="108" w:type="dxa"/></w:tblCellMar></w:tblPr></w:style></w:styles>`;
  const SETTINGS = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><w:settings xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:updateFields w:val="true"/><w:defaultTabStop w:val="708"/><w:compat><w:compatSetting w:name="compatibilityMode" w:uri="http://schemas.microsoft.com/office/word" w:val="15"/></w:compat></w:settings>`;

  const b64ToBytes = (dataUri) => {
    const b = atob(dataUri.split(",")[1]); const u = new Uint8Array(b.length);
    for (let i = 0; i < b.length; i++) u[i] = b.charCodeAt(i);
    return u;
  };

  async function docxBytes(JSZip, m) {
    const z = new JSZip();
    z.file("[Content_Types].xml", `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Default Extension="png" ContentType="image/png"/><Default Extension="jpg" ContentType="image/jpeg"/><Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/><Override PartName="/word/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.styles+xml"/><Override PartName="/word/settings.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.settings+xml"/><Override PartName="/word/header1.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.header+xml"/><Override PartName="/word/footer1.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.footer+xml"/></Types>`);
    z.file("_rels/.rels", `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/></Relationships>`);
    z.file("word/_rels/document.xml.rels", `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rIdS" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/><Relationship Id="rIdSet" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/settings" Target="settings.xml"/><Relationship Id="rIdH1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/header" Target="header1.xml"/><Relationship Id="rIdF1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/footer" Target="footer1.xml"/><Relationship Id="rIdImg1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/image" Target="media/wappen.png"/><Relationship Id="rIdImg2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/image" Target="media/logo.jpg"/></Relationships>`);
    z.file("word/document.xml", documentXml(m));
    z.file("word/styles.xml", STYLES);
    z.file("word/settings.xml", SETTINGS);
    z.file("word/header1.xml", headerXml(m));
    z.file("word/footer1.xml", footerXml());
    z.file("word/media/wappen.png", b64ToBytes(global.ZEUGNIS_ASSETS.wappen));
    z.file("word/media/logo.jpg", b64ToBytes(global.ZEUGNIS_ASSETS.logo));
    return z.generateAsync({ type: "uint8array", compression: "DEFLATE" });
  }

  // ------------------------------------------------------------ V7: Excel-Vorlage
  const SOZ_NAME = "Sozial- und Arbeitsverhalten";

  /** Aufbau (Fächer, Bereichsüberschriften, Kompetenztexte) aus einer gelesenen Excel – ohne Schülerdaten. */
  function vorlageSpec(excel, settings) {
    settings = settings || { bereiche: {} };
    const out = [];
    for (const sh of excel.sheets) {
      if (!sh.comps.length) continue;
      const f = fachConfig(sh);
      const fach = sh.explicit ? sh.title : f.titel || (f.split ? SOZ_NAME : sh.title);
      const isSplit = (c) => f.split && new RegExp(f.split.bereich, "i").test(c.bereich);
      const main = sh.comps.filter((c) => !isSplit(c));
      const titles = main.map((c) => bereichTitel(settings, f.titel, c.bereich, sh.explicit, sh.name));
      const someShown = !sh.explicit && titles.some((t) => t);
      main.forEach((c, i) => {
        if (someShown && !titles[i] && norm(c.bereich)) {
          const k = `${f.titel}|${kuerzelKey(c.bereich)}`;
          if (!(settings.bereiche && k in settings.bereiche) && BEREICHE[k] !== "-") titles[i] = cleanKuerzel(c.bereich);
        }
      });
      const rows = [];
      let last = null;
      main.forEach((c, i) => { const t = titles[i] || ""; rows.push({ bereich: t !== last ? t : "", text: c.text }); last = t; });
      const medien = sh.comps.filter(isSplit);
      medien.forEach((c, i) => rows.push({ bereich: i === 0 ? f.split.titel : "", text: c.text }));
      out.push({ fach, rows });
    }
    return out;
  }

  const xesc = (s) => String(s ?? "").replace(/[&<>"]/g, (c) => ({ "&": "&amp;", "<": "&lt;", ">": "&gt;", '"': "&quot;" }[c])).replace(/[\u0000-\u0008\u000b\u000c\u000e-\u001f]/g, "");
  const colL = (c) => { let s = ""; c++; while (c) { const m = (c - 1) % 26; s = String.fromCharCode(65 + m) + s; c = Math.floor((c - 1) / 26); } return s; };
  const ref = (r, c) => colL(c) + (r + 1);

  const XSTYLES = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<styleSheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">
<fonts count="11"><font><sz val="11"/><name val="Calibri"/><family val="2"/></font><font><b/><sz val="11"/><name val="Calibri"/><family val="2"/></font><font><b/><sz val="14"/><color rgb="FFFFFFFF"/><name val="Calibri"/><family val="2"/></font><font><i/><sz val="9"/><color rgb="FF595959"/><name val="Calibri"/><family val="2"/></font><font><b/><sz val="14"/><name val="Calibri"/><family val="2"/></font><font><sz val="9"/><name val="Calibri"/><family val="2"/></font><font><b/><sz val="10"/><name val="Calibri"/><family val="2"/></font><font><b/><sz val="12"/><name val="Calibri"/><family val="2"/></font><font><b/><sz val="9"/><name val="Calibri"/><family val="2"/></font><font><i/><sz val="9"/><name val="Calibri"/><family val="2"/></font><font><sz val="10"/><name val="Calibri"/><family val="2"/></font></fonts>
<fills count="8"><fill><patternFill patternType="none"/></fill><fill><patternFill patternType="gray125"/></fill><fill><patternFill patternType="solid"><fgColor rgb="FF2F6FB3"/><bgColor indexed="64"/></patternFill></fill><fill><patternFill patternType="solid"><fgColor rgb="FFDDEBF7"/><bgColor indexed="64"/></patternFill></fill><fill><patternFill patternType="solid"><fgColor rgb="FFF2F2F2"/><bgColor indexed="64"/></patternFill></fill><fill><patternFill patternType="solid"><fgColor rgb="FFFFF2CC"/><bgColor indexed="64"/></patternFill></fill><fill><patternFill patternType="solid"><fgColor rgb="FFEDEDED"/><bgColor indexed="64"/></patternFill></fill><fill><patternFill patternType="solid"><fgColor rgb="FFC6E0B4"/><bgColor indexed="64"/></patternFill></fill></fills>
<borders count="2"><border><left/><right/><top/><bottom/><diagonal/></border><border><left style="thin"><color rgb="FFBFBFBF"/></left><right style="thin"><color rgb="FFBFBFBF"/></right><top style="thin"><color rgb="FFBFBFBF"/></top><bottom style="thin"><color rgb="FFBFBFBF"/></bottom><diagonal/></border></borders>
<cellStyleXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/></cellStyleXfs>
<cellXfs count="24">
<xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0"/>
<xf numFmtId="0" fontId="1" fillId="0" borderId="0" xfId="0" applyFont="1" applyAlignment="1"><alignment vertical="center"/></xf>
<xf numFmtId="0" fontId="2" fillId="2" borderId="0" xfId="0" applyFont="1" applyFill="1" applyAlignment="1"><alignment vertical="center"/></xf>
<xf numFmtId="0" fontId="3" fillId="0" borderId="0" xfId="0" applyFont="1" applyAlignment="1"><alignment vertical="top" wrapText="1"/></xf>
<xf numFmtId="0" fontId="1" fillId="3" borderId="1" xfId="0" applyFont="1" applyFill="1" applyBorder="1" applyAlignment="1"><alignment horizontal="center" vertical="center" wrapText="1"/></xf>
<xf numFmtId="0" fontId="0" fillId="0" borderId="1" xfId="0" applyBorder="1" applyAlignment="1"><alignment vertical="center" wrapText="1"/></xf>
<xf numFmtId="0" fontId="1" fillId="4" borderId="1" xfId="0" applyFont="1" applyFill="1" applyBorder="1" applyAlignment="1"><alignment vertical="center" wrapText="1"/></xf>
<xf numFmtId="0" fontId="0" fillId="0" borderId="1" xfId="0" applyBorder="1" applyAlignment="1"><alignment horizontal="center" vertical="center"/></xf>
<xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0"/>
<xf numFmtId="0" fontId="4" fillId="0" borderId="0" xfId="0" applyFont="1" applyAlignment="1"><alignment vertical="center"/></xf>
<xf numFmtId="0" fontId="0" fillId="0" borderId="1" xfId="0" applyBorder="1" applyAlignment="1"><alignment vertical="center"/></xf>
<xf numFmtId="0" fontId="6" fillId="5" borderId="1" xfId="0" applyFont="1" applyFill="1" applyBorder="1" applyAlignment="1"><alignment vertical="top" wrapText="1"/></xf>
<xf numFmtId="0" fontId="5" fillId="5" borderId="1" xfId="0" applyFont="1" applyFill="1" applyBorder="1" applyAlignment="1"><alignment vertical="top" wrapText="1"/></xf>
<xf numFmtId="0" fontId="8" fillId="0" borderId="0" xfId="0" applyFont="1" applyAlignment="1"><alignment horizontal="center" vertical="center" wrapText="1"/></xf>
<xf numFmtId="0" fontId="5" fillId="0" borderId="0" xfId="0" applyFont="1" applyAlignment="1"><alignment horizontal="center" wrapText="1"/></xf>
<xf numFmtId="0" fontId="6" fillId="0" borderId="0" xfId="0" applyFont="1" applyAlignment="1"><alignment horizontal="center" vertical="bottom" textRotation="90" wrapText="1"/></xf>
<xf numFmtId="0" fontId="0" fillId="6" borderId="1" xfId="0" applyFill="1" applyBorder="1" applyAlignment="1"><alignment vertical="top" wrapText="1"/></xf>
<xf numFmtId="0" fontId="0" fillId="0" borderId="1" xfId="0" applyBorder="1" applyAlignment="1"><alignment vertical="top" wrapText="1"/></xf>
<xf numFmtId="0" fontId="7" fillId="0" borderId="0" xfId="0" applyFont="1"/>
<xf numFmtId="0" fontId="1" fillId="7" borderId="1" xfId="0" applyFont="1" applyFill="1" applyBorder="1" applyAlignment="1"><alignment horizontal="center" vertical="center" wrapText="1"/></xf>
<xf numFmtId="0" fontId="1" fillId="6" borderId="1" xfId="0" applyFont="1" applyFill="1" applyBorder="1" applyAlignment="1"><alignment horizontal="center" vertical="center" wrapText="1"/></xf>
<xf numFmtId="0" fontId="9" fillId="0" borderId="0" xfId="0" applyFont="1"/>
<xf numFmtId="0" fontId="1" fillId="0" borderId="0" xfId="0" applyFont="1"/>
<xf numFmtId="0" fontId="6" fillId="0" borderId="0" xfId="0" applyFont="1" applyAlignment="1"><alignment horizontal="right" vertical="center" wrapText="1"/></xf>
</cellXfs>
<cellStyles count="1"><cellStyle name="Standard" xfId="0" builtinId="0"/></cellStyles>
<dxfs count="6"><dxf><font><b/><color rgb="FF9C0006"/></font><fill><patternFill patternType="solid"><bgColor rgb="FFFFC7CE"/></patternFill></fill></dxf><dxf><fill><patternFill patternType="solid"><bgColor rgb="FFFFC7CE"/></patternFill></fill></dxf><dxf><fill><patternFill patternType="solid"><bgColor rgb="FFFCE4D6"/></patternFill></fill></dxf><dxf><font><b/><color rgb="FF38761D"/></font><fill><patternFill patternType="solid"><bgColor rgb="FFD9EAD3"/></patternFill></fill></dxf><dxf><font><b/><color rgb="FF9C0006"/></font></dxf><dxf><fill><patternFill patternType="solid"><bgColor rgb="FFBFBFBF"/></patternFill></fill></dxf></dxfs>
</styleSheet>`;
  const S = { label: 1, fach: 2, hint: 3, head: 4, text: 5, bereich: 6, val: 7, title: 9, cell: 10, begrL: 11, begr: 12, status: 13, small: 14, rot: 15, grey: 16, wrap: 17, t12: 18, headG: 19, headE: 20, it9: 21, b11: 22, right: 23 };
  const DX = { red: 0, redFill: 1, orange: 2, green: 3, redFont: 4, grau: 5 };

  /** Ein Tabellenblatt als SpreadsheetML. */
  function sheetXml(sh) {
    const rows = new Map();
    for (const c of sh.cells) { if (!rows.has(c.r)) rows.set(c.r, []); rows.get(c.r).push(c); }
    const rk = [...rows.keys()].sort((a, b) => a - b);
    let data = "";
    for (const r of rk) {
      const ht = sh.heights && sh.heights[r];
      data += `<row r="${r + 1}"${ht ? ` ht="${ht}" customHeight="1"` : ""}>`;
      for (const c of rows.get(r).sort((a, b) => a.c - b.c)) {
        const a = ref(c.r, c.c), st = c.s ? ` s="${c.s}"` : "";
        if (c.f) data += typeof c.v === "number" ? `<c r="${a}"${st}><f>${xesc(c.f)}</f><v>${c.v}</v></c>` : `<c r="${a}"${st} t="str"><f>${xesc(c.f)}</f><v>${xesc(c.v ?? "")}</v></c>`;
        else if (typeof c.v === "number") data += `<c r="${a}"${st}><v>${c.v}</v></c>`;
        else if (c.v != null && c.v !== "") data += `<c r="${a}"${st} t="inlineStr"><is><t xml:space="preserve">${xesc(c.v)}</t></is></c>`;
        else data += `<c r="${a}"${st}/>`;
      }
      data += `</row>`;
    }
    const pane = sh.freeze ? `<pane${sh.freeze[1] ? ` xSplit="${sh.freeze[1]}"` : ""} ySplit="${sh.freeze[0]}" topLeftCell="${ref(sh.freeze[0], sh.freeze[1])}" activePane="${sh.freeze[1] ? "bottomRight" : "bottomLeft"}" state="frozen"/><selection pane="${sh.freeze[1] ? "bottomRight" : "bottomLeft"}" activeCell="${ref(sh.freeze[0], sh.freeze[1])}" sqref="${ref(sh.freeze[0], sh.freeze[1])}"/>` : "";
    const cols = sh.cols.map((w, i) => `<col min="${i + 1}" max="${i + 1}" width="${w}" customWidth="1"/>`).join("");
    const merges = sh.merges && sh.merges.length ? `<mergeCells count="${sh.merges.length}">${sh.merges.map((m) => `<mergeCell ref="${m}"/>`).join("")}</mergeCells>` : "";
    let prio = 0;
    const cf = (sh.cf || []).map((x) => `<conditionalFormatting sqref="${x.sqref}">${x.rules.map((r) => `<cfRule type="expression" dxfId="${r.dxf}" priority="${++prio}"${r.stop ? ' stopIfTrue="1"' : ""}><formula>${xesc(r.f)}</formula></cfRule>`).join("")}</conditionalFormatting>`).join("");
    const nl = (s) => xesc(s).replace(/\n/g, "&#10;");
    const dv = sh.valid && sh.valid.length ? `<dataValidations count="${sh.valid.length}">${sh.valid.map((v) => `<dataValidation type="list" errorStyle="${v.style || "warning"}" allowBlank="1"${v.prompt ? ` showInputMessage="1" promptTitle="${nl(v.title)}" prompt="${nl(v.prompt)}"` : ""} showErrorMessage="1" errorTitle="${nl(v.errTitle || v.title)}" error="${nl(v.error)}" sqref="${v.sqref}"><formula1>${v.range ? xesc(v.range) : `"${xesc(v.list)}"`}</formula1></dataValidation>`).join("")}</dataValidations>` : "";
    return `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"><sheetPr><tabColor rgb="${sh.tab || "FF2F6FB3"}"/></sheetPr><sheetViews><sheetView workbookViewId="0"${sh.first ? ' tabSelected="1"' : ""}>${pane}</sheetView></sheetViews><sheetFormatPr defaultRowHeight="15"/><cols>${cols}</cols><sheetData>${data}</sheetData>${merges}${cf}${dv}<pageMargins left="0.4" right="0.4" top="0.5" bottom="0.5" header="0.3" footer="0.3"/><pageSetup paperSize="9" orientation="landscape" fitToHeight="0"/></worksheet>`;
  }

  const lines = (s, perLine) => Math.max(1, String(s || "").split("\n").reduce((n, l) => n + Math.max(1, Math.ceil(l.length / perLine)), 0));
  const LISTE = "Schülerliste";
  const NF_BAUSTEINE = [
    "Aufgrund der Teilnahme am Eingliederungslehrgang in Deutsch als Zweitsprache war eine kompetenzorientierte Beurteilung nicht in allen Bereichen möglich (siehe Beiblatt).",
    "Aufgrund entschuldigter Fehlzeiten und der Berücksichtigung individueller Lernbedürfnisse war eine kompetenzorientierte Beurteilung nicht in allen Bereichen möglich.",
    "Aufgrund entschuldigter Fehlzeiten war eine kompetenzorientierte Beurteilung nicht in allen Bereichen möglich.",
    "Aufgrund des Eintritts in die Klasse während des Schuljahres war eine kompetenzorientierte Beurteilung nicht in allen Bereichen möglich.",
    "Aufgrund einer Lese-Rechtschreib-Schwäche wurde die Beurteilung der Rechtschreibung ausgesetzt.",
    "Aufgrund einer Lese-Rechtschreib-Schwäche wurde die Beurteilung des Lesens ausgesetzt.",
  ];
  const NF_V = ["nf", ...Array.from({ length: 9 }, (x, i) => `nf ${i + 2}`)]; // nf = Begründung 1, nf 2 … nf 10

  /**
   * Kompetenz-Excel (Vorlage) mit nf-Begründungen erzeugen (Aufbau wie nf-Vorlage 06.12.2026).
   * Blätter: Schülerliste, Kontrolle, Fachblätter, Bemerkungen, Textbausteine nf, nf-Liste (versteckt).
   * spec: [{fach, rows:[{bereich, text}]}], opts: {klasse, students:[{nachname, vorname, klasse, relEthik, wahlfach}], plaetze}
   * Mit Daten (Browser-Version, „Als Excel speichern“): students[i].fehl [{e,ue,versp},{…}], .notiz, .zeugnisBem;
   * opts.wert(j, k, i) = Bewertung Fach j, Zeile k, Person i; opts.begr(j, n, i) = Text der nf-Begründung n, der in Fach j steht.
   */
  async function vorlageXlsx(JSZip, spec, opts) {
    opts = opts || {};
    const studs = opts.students || [];
    const N = Math.max(opts.plaetze || 32, studs.length);
    const L0 = 4; // erste Schülerzeile (0-basiert) = Zeile 5 in Schülerliste, Bemerkungen, Kontrolle
    const LASTC = colL(2 + N);
    const sheets = [];
    const q = (n) => `'${String(n).replace(/'/g, "''")}'`;
    const sheetOf = (name, extra) => Object.assign({ name, cells: [], heights: {}, cols: [], merges: [], valid: [], cf: [] }, extra);
    const putter = (sh) => (r, c, v, s, f) => sh.cells.push({ r, c, v, s, f });

    // ---------------- Schülerliste (Spalten A–L, füllt die Verwaltung)
    const SL = sheetOf(LISTE, { first: true, tab: "FF595959", cols: [5, 7, 20, 18, 11, 18, 6, 6, 7, 6, 6, 7], freeze: [4, 4], merges: ["A2:L2", "G3:I3", "J3:L3"] });
    {
      const put = putter(SL);
      put(0, 0, "Schülerliste", S.title);
      put(1, 0, "Eine Zeile pro Schüler:in (füllt die Verwaltung). Name und Vorname erscheinen automatisch in allen Fachblättern. Bemerkungen und Zeugnisbemerkung stehen im Blatt „Bemerkungen“.", S.hint);
      SL.heights[1] = 30;
      put(2, 6, "Fehltage Halbjahr", S.head); put(2, 7, "", S.head); put(2, 8, "", S.head);
      put(2, 9, "Fehltage Jahr (JZ)", S.head); put(2, 10, "", S.head); put(2, 11, "", S.head);
      ["Nr", "Kl.", "Name", "Vorname", "Rel/Ethik", "Wahlfach", "e", "ue", "versp.", "e", "ue", "versp."].forEach((h, c) => put(3, c, h, S.head));
      SL.heights[3] = 20;
      for (let i = 0; i < N; i++) {
        const st = studs[i] || {}, r = L0 + i;
        put(r, 0, i + 1, S.val);
        put(r, 1, st.klasse || opts.klasse || "", S.val);
        put(r, 2, st.nachname || "", S.cell); put(r, 3, st.vorname || "", S.cell);
        put(r, 4, st.relEthik || "", S.cell); put(r, 5, st.wahlfach || "", S.cell);
        for (let c = 6; c < 12; c++) { const f = ((st.fehl || [])[c < 9 ? 0 : 1] || {})[["e", "ue", "versp"][(c - 6) % 3]]; put(r, c, f == null || f === "" ? "" : +f, S.val); }
      }
      const last = L0 + N;
      SL.valid.push(
        { sqref: `E5:E${last}`, list: "Religion,Ethik", title: "Rel/Ethik", error: "Bitte Religion oder Ethik eintragen.", style: "information" },
        { sqref: `F5:F${last}`, list: "Französisch,Orientierungsangebot", title: "Wahlfach", error: "Bitte Französisch oder Orientierungsangebot eintragen.", style: "information" });
    }
    sheets.push(SL);
    const KO = sheetOf("Kontrolle", { tab: "FFC00000", freeze: [4, 2] });
    sheets.push(KO);

    // ---------------- Fachblätter
    const used = new Set([LISTE.toLowerCase(), "kontrolle", "bemerkungen", "textbausteine nf", "nf-liste"]);
    const sheetName = (fach) => {
      let n = String(fach).replace(/[\\/?*[\]:']/g, " ").replace(/\s+/g, " ").trim();
      if (n === SOZ_NAME) n = "Soz.- u. Arbeitsverhalten";
      n = n.slice(0, 31) || "Fach";
      let k = n, i = 2;
      while (used.has(k.toLowerCase())) k = n.slice(0, 28) + " " + i++;
      used.add(k.toLowerCase());
      return k;
    };
    const HINT = "Bewertung: 0 (noch nicht) bis 8 (eigenständig und sicher) · ng = nicht gefordert · nf = nicht feststellbar · leer = nicht bewertet. nf = Begründung 1 der Person, nf 2 … nf 10 = Begründung 2 … 10. Die Nummer gilt für die Person in ALLEN Fächern: ist das gelbe Feld mit dieser Nummer grau, steht die Begründung schon in einem anderen Fach und das nf genügt. Sonst den Text in die gelbe Zeile mit derselben Nummer schreiben. Keine Sternchen oder Hochzahlen. Spalte „Bereich“ = Überschrift im Zeugnis. Fachname in B1 nicht löschen.";
    // Hilfsblatt nf-Liste: Spaltenblöcke (1-basiert, je KMAX Spalten), Zeile 3+i = Person i
    const NLC = { def: 3, used: 13, konf: 23, line: 33, dline: 43, miss: 57, konfk: 67, unused: 77, usednum: 88 };
    const NL_ALL = 53, NL_MISS = 54, NL_KONF = 55, NL_UNUSED = 56, NL_GAP = 87;
    const NLq = q("nf-Liste");
    const nlref = (kind, k, i) => `${NLq}!$${colL(NLC[kind] + k - 2)}$${3 + i}`;
    const defcol = (k) => { const c = colL(NLC.def + k - 2); return `${NLq}!$${c}$4:$${c}$${3 + N}`; };
    const FACH = [];
    const cellVal = (v) => { v = v == null ? "" : String(v).trim(); return /^[0-8]$/.test(v) ? +v : v; };
    const shown = {}; // Person i, Begründung n -> erster Text (Anzeige in späteren Blättern)
    for (const fa of spec) {
      const J = FACH.length;
      const name = sheetName(fa.fach);
      const sh = sheetOf(name, { cols: [5, 28, 64, ...Array(N).fill(11)], freeze: [5, 3], merges: ["B1:C1", "A2:C2", "A3:C3"] });
      const put = putter(sh);
      const R0 = 6, R1 = 5 + fa.rows.length, rb = R1 + 1; // 1-basiert
      const bz = NF_V.map((v, j) => rb + 1 + j);
      put(0, 0, "Fach:", S.label); put(0, 1, fa.fach, S.fach); put(0, 2, "", S.fach);
      sh.heights[0] = 24;
      put(0, 3, "", S.b11, `IF(COUNTIF(D3:${LASTC}3,"⚠*")>0,"⚠ "&COUNTIF(D3:${LASTC}3,"⚠*")&"× nf ohne Begründung (siehe rote Felder in Zeile 3 und unten)",IF(COUNTIF(D3:${LASTC}3,"*offen")>0,"Noch offen: "&SUMPRODUCT((D${R0}:${LASTC}${R1}="")*(D$4:${LASTC}$4&D$5:${LASTC}$5<>""))&" Felder","Alles eingetragen ✓"))`);
      put(1, 0, HINT, S.hint); sh.heights[1] = 54;
      put(2, 0, "Stand je Person (⚠ = Begründung fehlt, siehe gelbe Zeilen unten) →", S.right); sh.heights[2] = 30;
      put(3, 2, "Name →", S.head);
      put(4, 0, "Nr", S.head); put(4, 1, "Bereich (Überschrift im Zeugnis)", S.head); put(4, 2, "Kompetenz", S.head);
      sh.heights[3] = 30; sh.heights[4] = 30;
      for (let i = 0; i < N; i++) {
        const st = studs[i] || {}, lr = L0 + 1 + i, L = colL(3 + i);
        put(3, 3 + i, st.nachname || "", S.head, `IF(${q(LISTE)}!$C${lr}="","",${q(LISTE)}!$C${lr})`);
        put(4, 3 + i, st.vorname || "", S.head, `IF(${q(LISTE)}!$D${lr}="","",${q(LISTE)}!$D${lr})`);
        // Statuszeile 3 je Person (reiner Text)
        const kk = `${L}$${R0}:${L}$${R1}`, n = R1 - R0 + 1;
        const miss = NF_V.map((v, j) => `AND(COUNTIF(${kk},"${v}")>0,${nlref("def", j + 1, i + 1)}="")`).join(",");
        const abw = bz.map((rr, j) => `AND(${L}$${rr}<>"",TRIM(${L}$${rr})<>${nlref("def", j + 1, i + 1)})`).join(",");
        put(2, 3 + i, "", S.status, `IF(${L}$4&${L}$5="","",IF(OR(${miss}),"⚠ Begründung fehlt",IF(OR(${abw}),"Begründung abweichend",IF(COUNTBLANK(${kk})=${n},"–",IF(COUNTBLANK(${kk})>0,COUNTBLANK(${kk})&" offen","✓")))))`);
      }
      fa.rows.forEach((row, k) => {
        const r = 5 + k;
        put(r, 0, k + 1, S.val);
        put(r, 1, row.bereich || "", row.bereich ? S.bereich : S.text);
        put(r, 2, row.text, S.text);
        for (let i = 0; i < N; i++) put(r, 3 + i, opts.wert && i < studs.length ? cellVal(opts.wert(J, k, i)) : "", S.val);
        sh.heights[r] = 15 * Math.max(lines(row.text, 72), lines(row.bereich, 28)) + 2;
      });
      put(rb - 1, 0, "", S.cell); put(rb - 1, 1, "", S.cell); put(rb - 1, 2, "Bemerkungen (intern, kommen nicht ins Zeugnis)", S.bereich);
      for (let i = 0; i < N; i++) put(rb - 1, 3 + i, "", S.cell);
      sh.heights[rb - 1] = 30;
      bz.forEach((rr, j) => {
        put(rr - 1, 0, "", S.begr); put(rr - 1, 1, "", S.begr);
        put(rr - 1, 2, `nf-Begründung ${j + 1} (für „${NF_V[j]}“)${j === 0 ? " – kommt ins Zeugnis" : ""}`, S.begrL);
        for (let i = 0; i < N; i++) {
          // Anzeige: Text aus einem FRÜHEREN Fachblatt (nur rückwärts, sonst Zirkelbezug); eigener Text überschreibt die Formel
          let expr = null;
          if (FACH.length) {
            const L = colL(3 + i);
            expr = '""';
            for (const f of [...FACH].reverse()) { const rf = `TRIM(${q(f.name)}!${L}${f.bz[j]}&"")`; expr = `IF(${rf}<>"",${rf},${expr})`; }
          }
          const own = opts.begr && i < studs.length ? String(opts.begr(J, j + 1, i) || "").trim() : "";
          const sk = i + "|" + j;
          if (own) { put(rr - 1, 3 + i, own, S.begr); if (!(sk in shown)) shown[sk] = own; }
          else put(rr - 1, 3 + i, shown[sk] || "", S.begr, expr);
        }
        sh.heights[rr - 1] = j === 0 ? 45 : 24;
      });
      if (fa.rows.length) {
        const rng = `D${R0}:${LASTC}${R1}`;
        sh.valid.push({ sqref: rng, list: `0,1,2,3,4,5,6,7,8,${NF_V.join(",")},ng`, style: "stop", title: "Bewertung",
          error: "Erlaubt sind 0 bis 8, ng, nf, nf 2 … nf 10 – ohne Sternchen und Hochzahlen. Die Begründung gehört in die gelben Zeilen unten.",
          prompt: "0–8 · ng · nf (= Begründung 1) · nf 2 … nf 10\nDie Nummer gilt für diese Person in allen Fächern. Graues Feld unten = Begründung schon in einem anderen Fach vergeben." });
        sh.cf.push({ sqref: rng, rules: NF_V.map((v, j) => ({ f: `AND(D${R0}="${v}",INDEX(${defcol(j + 1)},COLUMN(D${R0})-3)="")`, dxf: DX.red, stop: true })) });
      }
      {
        const rt = bz[bz.length - 1] + 1; // 1-basiert
        put(rt - 1, 0, "", S.begr); put(rt - 1, 1, "", S.begr);
        put(rt - 1, 2, "Text statt Tabelle (z. B. Fördergutachten) – ersetzt im Zeugnis die Bewertungen dieses Fachs", S.begrL);
        for (let i = 0; i < N; i++) put(rt - 1, 3 + i, opts.text && i < studs.length ? String(opts.text(J, i) || "") : "", S.wrap);
        sh.heights[rt - 1] = 60;
      }
      sh.valid.push({ sqref: `D${bz[0]}:${LASTC}${bz[bz.length - 1]}`, range: `${q("Textbausteine nf")}!$A$5:$A$40`, style: "information", title: "nf-Begründung", errTitle: "Eigener Text",
        error: "Der Satz steht nicht in den Textbausteinen. Mit „OK“ wird er trotzdem übernommen.",
        prompt: "Grau = schon in einem anderen Fach begründet, hier nichts eintragen (Text steht im Feld, wenn er aus einem früheren Blatt kommt). Sonst Textbaustein wählen oder eigenen Satz schreiben." });
      NF_V.forEach((v, j) => {
        const rr = bz[j], dc = defcol(j + 1);
        sh.cf.push({ sqref: `D${rr}:${LASTC}${rr}`, rules: [
          { f: `AND(D${rr}="",COUNTIF(D$${R0}:D$${R1},"${v}")>0,INDEX(${dc},COLUMN(D${rr})-3)="")`, dxf: DX.redFill, stop: true },
          { f: `AND(D${rr}<>"",TRIM(D${rr})<>INDEX(${dc},COLUMN(D${rr})-3))`, dxf: DX.orange, stop: true },
          { f: `OR(AND(D${rr}="",INDEX(${dc},COLUMN(D${rr})-3)<>""),AND(_xlfn.ISFORMULA(D${rr}),D${rr}<>""))`, dxf: DX.grau, stop: true }] });
      });
      sh.cf.push({ sqref: `D3:${LASTC}3`, rules: [{ f: 'LEFT(D3,1)="⚠"', dxf: DX.red, stop: true }, { f: 'LEFT(D3,10)="Begründung"', dxf: DX.orange, stop: true }, { f: 'D3="✓"', dxf: DX.green, stop: true }] });
      sh.cf.push({ sqref: "D1", rules: [{ f: 'LEFT($D$1,1)="⚠"', dxf: DX.redFont }] });
      sheets.push(sh);
      FACH.push({ name, fach: fa.fach, R0, R1, bz });
    }

    // ---------------- Kontrolle (Personen × Fächer)
    {
      const put = putter(KO);
      put(0, 0, "Kontrolle: Stand je Person und Fach", S.t12);
      put(1, 0, "Wird automatisch aus Zeile 3 der Fachblätter gebildet. ⚠ = nf ohne Begründung, „x offen“ = Felder ohne Wert, – = in diesem Fach nicht bewertet (z. B. Religion/Ethik), ✓ = vollständig. Nichts eintragen.", S.hint);
      KO.merges.push("A2:H2"); KO.heights[1] = 30;
      put(3, 0, "Nachname", S.b11); put(3, 1, "Rufname", S.b11);
      FACH.forEach((f, j) => put(3, 2 + j, f.fach, S.rot));
      const kc = 2 + FACH.length;
      put(3, kc, "Zeugnisbemerkung", S.rot);
      KO.heights[3] = 120;
      KO.cols = [18, 16, ...Array(FACH.length + 1).fill(13)];
      for (let i = 0; i < N; i++) {
        const st = studs[i] || {}, r = L0 + i, lr = r + 1;
        put(r, 0, st.nachname || "", 0, `IF(${q(LISTE)}!C${lr}="","",${q(LISTE)}!C${lr})`);
        put(r, 1, st.vorname || "", 0, `IF(${q(LISTE)}!D${lr}="","",${q(LISTE)}!D${lr})`);
        FACH.forEach((f, j) => put(r, 2 + j, "", S.small, `IF($A${lr}="","",${q(f.name)}!${colL(3 + i)}3)`));
        put(r, kc, "", S.small, `IF($A${lr}="","",IF(Bemerkungen!J${lr}="ok","✓",Bemerkungen!J${lr}))`);
      }
      const last = colL(1 + FACH.length);
      KO.cf.push({ sqref: `C5:${last}${4 + N}`, rules: [{ f: 'LEFT(C5,1)="⚠"', dxf: DX.red, stop: true }, { f: 'LEFT(C5,10)="Begründung"', dxf: DX.orange, stop: true }, { f: 'C5="✓"', dxf: DX.green, stop: true }] });
      const K = colL(kc);
      KO.cf.push({ sqref: `${K}5:${K}${4 + N}`, rules: [{ f: `LEFT(${K}5,1)="⚠"`, dxf: DX.red, stop: true }, { f: `${K}5="✓"`, dxf: DX.green, stop: true }] });
    }

    // ---------------- nf-Liste (versteckt): Begründung k = erster Text über alle Fachblätter, Nummer gilt fächerübergreifend
    const NL = sheetOf("nf-Liste", { hidden: true, tab: "FFBFBFBF", cols: [5, 18] });
    {
      const put = putter(NL);
      const K = NF_V.length;
      put(0, 0, "Hilfsblatt: Begründung k einer Person = erster Text in Zeile „nf-Begründung k“ über alle Fachblätter (Blattreihenfolge). Ins Zeugnis kommen die Nummern, die als nf/nf k vorkommen. Nicht ändern.", S.it9);
      const heads = { def: "Text", used: "benutzt", konf: "abweichend", line: "Zeile", dline: "vergeben", miss: "fehlt", konfk: "abw.Nr", unused: "ohne nf", usednum: "Nr benutzt" };
      put(2, 0, "Nr"); put(2, 1, "Name");
      for (const [kind, c0] of Object.entries(NLC)) for (let k = 1; k <= K; k++) put(2, c0 + k - 2, `${heads[kind]} ${k}`);
      for (const [c, h] of [[NL_ALL, "alle vergebenen"], [NL_MISS, "fehlt"], [NL_KONF, "abweichend"], [NL_UNUSED, "ohne nf"], [NL_GAP, "Lücke"]]) put(2, c - 1, h);
      const cl = (kind, k) => colL(NLC[kind] + k - 2);
      for (let i = 1; i <= N; i++) {
        const R = 3 + i, r = R - 1;
        put(r, 0, i);
        put(r, 1, (studs[i - 1] || {}).nachname || "", 0, `IF(${q(LISTE)}!C${4 + i}="","",${q(LISTE)}!C${4 + i})`);
        for (let k = 1; k <= K; k++) {
          const v = NF_V[k - 1];
          const ts = FACH.map((f) => `TRIM(INDEX(${q(f.name)}!$D$${f.bz[k - 1]}:$${LASTC}$${f.bz[k - 1]},1,$A${R})&"")`);
          let expr = '""';
          for (const t of [...ts].reverse()) expr = `IF(${t}<>"",${t},${expr})`;
          const D_ = `${cl("def", k)}${R}`, U_ = `${cl("used", k)}${R}`;
          put(r, NLC.def + k - 2, "", 0, expr);
          put(r, NLC.used + k - 2, "", 0, `(${FACH.map((f) => `COUNTIF(INDEX(${q(f.name)}!$D$${f.R0}:$${LASTC}$${f.R1},0,$A${R}),"${v}")`).join("+") || "0"})>0`);
          put(r, NLC.konf + k - 2, "", 0, `(${ts.map((t) => `(${t}<>"")*(${t}<>${D_})`).join("+") || "0"})>0`);
          put(r, NLC.line + k - 2, "", 0, `IF(AND(${U_},${D_}<>""),"${k}) "&${D_},"")`);
          put(r, NLC.dline + k - 2, "", 0, `IF(${D_}<>"","${k}) "&${D_},"")`);
          put(r, NLC.miss + k - 2, "", 0, `IF(AND(${U_},${D_}=""),${k},"")`);
          put(r, NLC.konfk + k - 2, "", 0, `IF(${cl("konf", k)}${R},${k},"")`);
          put(r, NLC.unused + k - 2, "", 0, `IF(AND(NOT(${U_}),${D_}<>""),${k},"")`);
          put(r, NLC.usednum + k - 2, "", 0, `IF(${U_},${k},"")`);
        }
        const rngc = (kind) => `${cl(kind, 1)}${R}:${cl(kind, K)}${R}`;
        put(r, NL_ALL - 1, "", 0, `_xlfn.TEXTJOIN(CHAR(10),TRUE,${rngc("dline")})`);
        put(r, NL_MISS - 1, "", 0, `_xlfn.TEXTJOIN(", ",TRUE,${rngc("miss")})`);
        put(r, NL_KONF - 1, "", 0, `_xlfn.TEXTJOIN(", ",TRUE,${rngc("konfk")})`);
        put(r, NL_UNUSED - 1, "", 0, `_xlfn.TEXTJOIN(", ",TRUE,${rngc("unused")})`);
        put(r, NL_GAP - 1, "", 0, `IF(MAX(${rngc("usednum")})>COUNT(${rngc("usednum")}),"Lücke","")`);
      }
    }

    // ---------------- Bemerkungen (vor „Textbausteine nf“)
    const BM = sheetOf("Bemerkungen", { tab: "FF70AD47", cols: [5, 6, 18, 16, 60, 28, 36, 30, 70, 22], freeze: [4, 4], merges: ["A2:J2"] });
    {
      const put = putter(BM);
      put(0, 0, "Bemerkungen", S.title);
      put(1, 0, "„Begründungen“ wird automatisch aus den gelben nf-Zeilen der Fachblätter gebildet (mit Verweiszahl, je eine Zeile). Die Klassenleitung stellt daraus und aus „weitere Bemerkung“ die „Zeugnisbemerkung“ zusammen (kopieren, prüfen, ggf. anpassen; Abschluss „-/-“, ohne Text „-keine-“). Nur die Spalte „Zeugnisbemerkung“ kommt ins Zeugnis. „Prüfung“ meldet, wenn eine Begründung in der Zeugnisbemerkung fehlt.", S.hint);
      BM.heights[1] = 48;
      put(2, 4, "automatisch", S.it9); put(2, 8, "kommt ins Zeugnis", S.it9); put(2, 9, "automatisch", S.it9);
      ["Nr", "Kl.", "Nachname", "Vornamen", "Begründungen (automatisch)", "Notizen (intern)", "weitere Bemerkung fürs Zeugnis", "Notenkonferenz", "Zeugnisbemerkung", "Prüfung"]
        .forEach((h, c) => put(3, c, h, c === 8 ? S.headG : c === 4 ? S.headE : S.head));
      BM.heights[3] = 30;
      const K = NF_V.length;
      for (let i = 1; i <= N; i++) {
        const st = studs[i - 1] || {}, R = 4 + i, r = R - 1, nr = 3 + i;
        const nl = (c) => `${NLq}!${colL(c - 1)}${nr}`;
        put(r, 0, i, S.wrap);
        put(r, 1, st.klasse || opts.klasse || "", S.wrap, `IF(${q(LISTE)}!B${R}="","",${q(LISTE)}!B${R})`);
        put(r, 2, st.nachname || "", S.wrap, `IF(${q(LISTE)}!C${R}="","",${q(LISTE)}!C${R})`);
        put(r, 3, st.vorname || "", S.wrap, `IF(${q(LISTE)}!D${R}="","",${q(LISTE)}!D${R})`);
        put(r, 4, "", S.grey, `_xlfn.TEXTJOIN(CHAR(10),TRUE,${NLq}!${colL(NLC.line - 1)}${nr}:${colL(NLC.line + K - 2)}${nr})`);
        for (const c of [5, 6, 7, 8]) put(r, c, c === 5 ? st.notiz || "" : c === 8 && studs.length >= i ? (st.zeugnisBem ? st.zeugnisBem : st.nachname && opts.wert ? "-keine-" : "") : "", S.wrap);
        const mx = `MAX(${NLq}!${colL(NLC.usednum - 1)}${nr}:${colL(NLC.usednum + K - 2)}${nr})`;
        put(r, 9, "", S.grey, `IF(C${R}="","",IF(${nl(NL_MISS)}<>"","⚠ nf "&${nl(NL_MISS)}&" ohne Begründung",IF(${nl(NL_KONF)}<>"","⚠ Begründung "&${nl(NL_KONF)}&" in Fächern unterschiedlich",IF(TRIM(I${R})="",IF(E${R}&G${R}="","Zeugnisbemerkung leer (-keine-?)","⚠ Zeugnisbemerkung fehlt"),IF(AND(E${R}<>"",ISERROR(SEARCH(LEFT(E${R},40),I${R}))),"⚠ Begründungen fehlen in der Zeugnisbemerkung",IF(AND(E${R}<>"",ISERROR(SEARCH(${mx}&") ",I${R}))),"⚠ Begründung "&${mx}&") fehlt",IF(${nl(NL_UNUSED)}<>"","Begründung "&${nl(NL_UNUSED)}&" ohne nf",IF(${nl(NL_GAP)}<>"","Nummern nicht fortlaufend","ok"))))))))`);
      }
      BM.cf.push({ sqref: `J5:J${4 + N}`, rules: [{ f: 'LEFT(J5,1)="⚠"', dxf: DX.red, stop: true }, { f: 'J5="ok"', dxf: DX.green, stop: true }, { f: 'AND(J5<>"",J5<>"ok")', dxf: DX.orange }] });
    }
    sheets.push(BM);

    // ---------------- Noten (Zeugnisart je Kind + Zeugnisnoten) und Notenbuch (Einzelnoten), nur wenn opts.noten
    // opts.noten = { faecher: [Name], typ(i) -> "Kompetenzen"|"Noten"|"beides", note(f, i) -> Zeugnisnote, schnitt(f, i) -> Ø (Zahl oder "") }
    // opts.notenbuch = [[Nachname, Vorname, Fach, Teilbereich, Gewicht Teilbereich, Leistung, Gewicht, Note], …]
    if (opts.noten) {
      const NF = opts.noten.faecher || [], KN = opts.noten.kopf || [], K0 = 5 + KN.length;
      const NO = sheetOf("Noten", { tab: "FF7030A0", cols: [5, 6, 18, 16, 13, ...KN.map(() => 14), ...NF.flatMap(() => [7, 12])], freeze: [4, 5], merges: [`A2:${colL(Math.max(9, K0 - 1 + NF.length * 2))}2`] });
      const put = putter(NO);
      put(0, 0, "Noten", S.title);
      put(1, 0, "„Zeugnis“: Kompetenzen = Kompetenzzeugnis, Noten = Notenzeugnis (Kopfnoten + Fachnoten, keine Kompetenztabellen). Je Fach: Ø = Durchschnitt aus dem Notenbuch (nur Info), daneben die Zeugnisnote (1–6 oder Text, z. B. „befreit“). Nur die Zeugnisnote kommt ins Zeugnis.", S.hint);
      NO.heights[1] = 36;
      ["Nr", "Kl.", "Nachname", "Vornamen", "Zeugnis"].forEach((h, c) => put(3, c, h, c === 4 ? S.headG : S.head));
      KN.forEach((n, k) => put(3, 5 + k, "Kopfnote " + n, S.headG));
      NF.forEach((f, k) => { put(3, K0 + 2 * k, f + " Ø", S.headE); put(3, K0 + 1 + 2 * k, f, S.headG); });
      NO.heights[3] = 30;
      for (let i = 1; i <= N; i++) {
        const st = studs[i - 1], R = 4 + i, r = R - 1;
        put(r, 0, i, S.wrap);
        put(r, 1, (st && st.klasse) || opts.klasse || "", S.wrap, `IF(${q(LISTE)}!B${R}="","",${q(LISTE)}!B${R})`);
        put(r, 2, (st && st.nachname) || "", S.wrap, `IF(${q(LISTE)}!C${R}="","",${q(LISTE)}!C${R})`);
        put(r, 3, (st && st.vorname) || "", S.wrap, `IF(${q(LISTE)}!D${R}="","",${q(LISTE)}!D${R})`);
        put(r, 4, st ? opts.noten.typ(i - 1) : "", S.wrap);
        const zahl = (v) => (/^[1-6]$/.test(String(v)) ? +v : v || "");
        KN.forEach((n, k) => put(r, 5 + k, st && opts.noten.kopfnote ? zahl(opts.noten.kopfnote(n, i - 1)) : "", S.wrap));
        NF.forEach((f, k) => {
          const sv = st ? opts.noten.schnitt(f, i - 1) : "";
          put(r, K0 + 2 * k, sv === "" || sv == null ? "" : Math.round(sv * 100) / 100, S.grey);
          const nv = st ? opts.noten.note(f, i - 1) : "";
          put(r, K0 + 1 + 2 * k, zahl(nv), S.wrap);
        });
      }
      NO.valid.push({ sqref: `E5:E${4 + N}`, list: "Kompetenzen,Noten,beides", style: "stop", title: "Zeugnis", error: "Bitte Kompetenzen, Noten oder beides wählen." });
      sheets.push(NO);
      const NB = sheetOf("Notenbuch", { tab: "FFB4A7D6", cols: [18, 16, 22, 18, 10, 22, 9, 8], freeze: [1, 0] });
      const pb = putter(NB);
      ["Nachname", "Vorname", "Fach", "Teilbereich", "Gewicht Teilbereich", "Leistung", "Gewicht", "Note"].forEach((h, c) => pb(0, c, h, S.head));
      (opts.notenbuch || []).forEach((row, r) => row.forEach((v, c) => pb(r + 1, c, typeof v === "number" ? v : v == null ? "" : String(v), S.wrap)));
      sheets.push(NB);
    }

    // ---------------- Textbausteine nf
    const TB = sheetOf("Textbausteine nf", { tab: "FFFFC000", cols: [125] });
    {
      const put = putter(TB);
      put(0, 0, "Textbausteine für nf-Begründungen", S.t12);
      put(1, 0, "Diese Sätze stehen in den Fachblättern in den gelben Zeilen „nf-Begründung“ zur Auswahl; eigener Text ist dort ebenfalls erlaubt. Liste mit der Schulleitung abstimmen, Zeilen dürfen ergänzt werden (bis Zeile 40). Gleicher Satz in mehreren Fächern = eine Nummer im Zeugnis.", S.hint);
      TB.heights[1] = 42;
      put(3, 0, "Textbaustein", S.b11);
      (opts.bausteine || NF_BAUSTEINE).forEach((t, i) => put(4 + i, 0, t, S.wrap));
    }
    sheets.push(TB);
    sheets.push(NL);

    const z = new JSZip();
    z.file("[Content_Types].xml", `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/><Override PartName="/xl/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml"/>${sheets.map((s, i) => `<Override PartName="/xl/worksheets/sheet${i + 1}.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>`).join("")}</Types>`);
    z.file("_rels/.rels", `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="xl/workbook.xml"/></Relationships>`);
    z.file("xl/workbook.xml", `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"><bookViews><workbookView activeTab="0"/></bookViews><sheets>${sheets.map((s, i) => `<sheet name="${xesc(s.name)}" sheetId="${i + 1}"${s.hidden ? ' state="hidden"' : ""} r:id="rId${i + 1}"/>`).join("")}</sheets><calcPr calcId="191029" fullCalcOnLoad="1"/></workbook>`);
    z.file("xl/_rels/workbook.xml.rels", `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">${sheets.map((s, i) => `<Relationship Id="rId${i + 1}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet${i + 1}.xml"/>`).join("")}<Relationship Id="rIdSt" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/></Relationships>`);
    z.file("xl/styles.xml", XSTYLES);
    sheets.forEach((s, i) => z.file(`xl/worksheets/sheet${i + 1}.xml`, sheetXml(s)));
    return z.generateAsync({ type: "uint8array", compression: "DEFLATE" });
  }

  global.ZeugnisV6 = { SOZ_TITEL: FAECHER[0].abschnitt, NOTEN_WORT, NOTEN_TITEL, notenWort, NF_BAUSTEINE, keepPlan, defaultSettings, buildModel, blocks, paginate, pagesHtml, docxBytes, listBereiche, documentXml, kuerzelKey, vorlageSpec, vorlageXlsx };
})(typeof window !== "undefined" ? window : globalThis);
