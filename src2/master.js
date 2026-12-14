/* Word-Export aus der Mustervorlage.
 * Die Mustervorlage (eine beliebige der bisherigen Zeugnisvorlagen) liefert ausschließlich
 * Formatierung: Kopf, Tabellenköpfe, Bereichs-, Kompetenz- und Abstandszeilen, Schlussteil,
 * Legende, Kopf-/Fußzeilen, Formatvorlagen. Inhalt und Anzahl der Zeilen kommen aus den Daten.
 * Alle Bausteine werden 1:1 geklont, damit die Formatierung exakt der Vorlage entspricht.
 */
(function (global) {
  "use strict";
  const D = global.ZeugnisCore.dom;
  const { W, kids, desc, textOf, isCompRow, isEmptyRow, setCellText, applyRating, fillSdts, stripCloneIds } = D;
  const norm = (s) => String(s == null ? "" : s).replace(/\s+/g, " ").trim();

  /** Analysiert die Mustervorlage einmal und merkt sich die Bausteine. */
  function analyse(xml, Parser, stylesXml) {
    const doc = new Parser().parseFromString(xml, "application/xml");
    const body = desc(doc, "body")[0];
    const items = kids(body);
    const tables = items.filter((e) => e.localName === "tbl");
    const titleOf = (t) => { const h = norm(textOf(kids(t, "tr")[0])); return h.includes(":") ? h.split(":")[0].trim() : ""; };
    const hasComp = (t) => kids(t, "tr").some(isCompRow);
    const find = (pred, what) => { const t = tables.find(pred); if (!t) throw new Error(`Mustervorlage: ${what} nicht gefunden.`); return t; };

    const kopf = find((t) => /Vor- und Familienname/.test(textOf(t)), "Kopf (Vor- und Familienname)");
    const soz = find((t) => hasComp(t) && !titleOf(t), "Tabelle Sozial- und Arbeitsverhalten");
    const medien = tables.find((t) => hasComp(t) && /^Medien/i.test(titleOf(t))) || null;
    const std = find((t) => hasComp(t) && titleOf(t) && !/^Medien/i.test(titleOf(t)) && kids(t, "tr").some((r) => /^•/.test(norm(textOf(r)))), "Fachtabelle mit Bereichszeilen");
    const schluss = find((t) => /Versäumt/.test(textOf(t)), "Schlussteil (Versäumt wurden …)");
    const legende = tables.find((t) => /Erläuterung der Kompetenz/.test(textOf(t))) || null;
    const absP = items.find((e) => e.localName === "p" && /^Aussagen/.test(norm(textOf(e))));
    const vtP = items.find((e) => e.localName === "p" && /^Wahlpflicht/.test(norm(textOf(e)))) || absP;
    const iStd = items.indexOf(std);
    const emptyP = items.slice(iStd + 1).find((e) => e.localName === "p" && !norm(textOf(e))) || null;
    const sectPr = items.find((e) => e.localName === "sectPr");
    // Was folgt in der Vorlage direkt auf eine Abschnittsüberschrift? (Leerabsatz oder direkt die Tabelle)
    const absNext = {};
    items.forEach((e, i) => {
      if (e.localName === "p" && /^Aussagen/.test(norm(textOf(e)))) {
        const n = items[i + 1];
        absNext[norm(textOf(e))] = n && n.localName === "p" && !norm(textOf(n)) ? n : null;
      }
    });

    const proto = (t) => {
      const rows = kids(t, "tr");
      const header = rows.filter((r) => desc(r, "tblHeader").length);
      const comp = rows.find(isCompRow);
      const ci = rows.indexOf(comp);
      const spacer = rows[ci + 1] && isEmptyRow(rows[ci + 1]) ? rows[ci + 1] : null;
      const ber = rows.find((r) => /^•/.test(norm(textOf(r))));
      const bi = ber ? rows.indexOf(ber) : -1;
      const berSpacer = ber && rows[bi + 1] && isEmptyRow(rows[bi + 1]) ? rows[bi + 1] : null;
      return { t, title: titleOf(t), header: header.length ? header : [rows[0]], comp, spacer, ber, berSpacer };
    };
    const P = { soz: proto(soz), std: proto(std), medien: medien ? proto(medien) : null };
    // fehlende Bereichszeilen aus der Standardtabelle leihen
    for (const k of ["soz", "medien"]) if (P[k] && !P[k].ber) { P[k].ber = P.std.ber; P[k].berSpacer = P.std.berSpacer; }

    return { doc, body, items, kopf, schluss, legende, absP, vtP, emptyP, sectPr, P, absNext, kopfPos: (ungroupKopf(items.slice(0, items.indexOf(kopf))), kopfLage(items.slice(0, items.indexOf(kopf)), stylesXml && new Parser().parseFromString(stylesXml, "application/xml"))) };
  }

  const DSC = (el, n) => Array.from(el.getElementsByTagNameNS("*", n));
  /** Alle Zeichnungsobjekte im Kopf (ohne die VML-Ersatzdarstellung), in Dokumentreihenfolge */
  const kopfAnker = (vorKopf) => vorKopf.flatMap((it) => DSC(it, "anchor").filter((an) => !(an.parentNode && an.parentNode.parentNode && an.parentNode.parentNode.localName === "Fallback")));
  const MC = "http://schemas.openxmlformats.org/markup-compatibility/2006";
  const URI = { pic: "http://schemas.openxmlformats.org/drawingml/2006/picture", wsp: "http://schemas.microsoft.com/office/word/2010/wordprocessingShape" };

  /** Gruppen im Kopf (z. B. Logo + Textfeld) in Einzelobjekte an derselben Stelle zerlegen, damit sie sich getrennt verschieben lassen. */
  function ungroupKopf(vorKopf) {
    for (const an of kopfAnker(vorKopf)) {
      const grp = DSC(an, "wgp")[0]; if (!grp) continue;
      const teile = Array.from(grp.children).filter((c) => !/^(cNvGrpSpPr|grpSpPr|cNvPr)$/.test(c.localName));
      if (!teile.length || teile.some((c) => c.localName !== "pic" && c.localName !== "wsp")) continue;
      let run = an; while (run && !(run.localName === "r" && run.namespaceURI === W)) run = run.parentNode;
      if (!run) continue;
      const doc = an.ownerDocument, num = (el, n) => +(el && el.getAttribute(n)) || 0;
      const gx = DSC(Array.from(grp.children).find((c) => c.localName === "grpSpPr") || grp, "xfrm")[0];
      const ge = gx && Array.from(gx.children).find((c) => c.localName === "ext"), co = gx && Array.from(gx.children).find((c) => c.localName === "chOff"), ce = gx && Array.from(gx.children).find((c) => c.localName === "chExt");
      if (!ge || !co || !ce) continue;
      const sx = num(ge, "cx") / (num(ce, "cx") || 1), sy = num(ge, "cy") / (num(ce, "cy") || 1);
      const pos = (d) => { const p = DSC(an, "position" + d)[0], o = p && DSC(p, "posOffset")[0]; return o ? +o.textContent : 0; };
      const x0 = pos("H"), y0 = pos("V");
      const rPr = Array.from(run.children).find((c) => c.localName === "rPr");
      let n = 0;
      for (const teil of teile) {
        const xf = DSC(teil, "xfrm")[0], o = xf && Array.from(xf.children).find((c) => c.localName === "off"), e = xf && Array.from(xf.children).find((c) => c.localName === "ext");
        if (!o || !e) continue;
        const X = Math.round(x0 + (num(o, "x") - num(co, "x")) * sx), Y = Math.round(y0 + (num(o, "y") - num(co, "y")) * sy), cx = Math.round(num(e, "cx") * sx), cy = Math.round(num(e, "cy") * sy);
        const na = an.cloneNode(true);
        for (const a of ["anchorId", "editId"]) for (const at of Array.from(na.attributes)) if (at.localName === a) na.removeAttributeNode(at);
        DSC(DSC(na, "positionH")[0], "posOffset")[0].textContent = String(X);
        DSC(DSC(na, "positionV")[0], "posOffset")[0].textContent = String(Y);
        const ext = DSC(na, "extent")[0]; ext.setAttribute("cx", cx); ext.setAttribute("cy", cy);
        const ef = DSC(na, "effectExtent")[0]; if (ef) for (const k of ["l", "t", "r", "b"]) ef.setAttribute(k, "0");
        const dp = DSC(na, "docPr")[0]; if (dp) { dp.setAttribute("id", String(9100 + n)); dp.setAttribute("name", teil.localName === "pic" ? "Logo" : "Textfeld Schule"); }
        const gd = DSC(na, "graphicData")[0]; while (gd.firstChild) gd.removeChild(gd.firstChild);
        gd.setAttribute("uri", URI[teil.localName]);
        const t2 = teil.cloneNode(true), xf2 = DSC(t2, "xfrm")[0];
        for (const c of Array.from(xf2.children)) { if (c.localName === "off") { c.setAttribute("x", "0"); c.setAttribute("y", "0"); } if (c.localName === "ext") { c.setAttribute("cx", cx); c.setAttribute("cy", cy); } }
        gd.appendChild(t2);
        const nr = doc.createElementNS(W, "w:r"); if (rPr) nr.appendChild(rPr.cloneNode(true));
        const dr = doc.createElementNS(W, "w:drawing"); dr.appendChild(na);
        if (teil.localName === "wsp") {
          const ac = doc.createElementNS(MC, "mc:AlternateContent"), chc = doc.createElementNS(MC, "mc:Choice");
          chc.setAttribute("Requires", "wps"); chc.appendChild(dr); ac.appendChild(chc); nr.appendChild(ac);
        } else nr.appendChild(dr);
        run.parentNode.insertBefore(nr, run); n++;
      }
      if (n) run.parentNode.removeChild(run);
    }
  }

  /** Lage von Wappen, Logo und Schul-Textfeld im Kopf (pt, relativ zu Spalte/Absatz wie in der Vorlage).
   *  Erkennt einzelne Objekte und Gruppen (z. B. Logo mit Textfeld gruppiert). Bilder: erstes = Wappen, zweites = Logo. */
  function kopfLage(vorKopf, styles) {
    const dsc = (el, n) => Array.from(el.getElementsByTagNameNS("*", n)), kid = (el, n) => Array.from(el.children || el.childNodes).filter((c) => c.nodeType === 1 && c.localName === n);
    const pt = (emu) => +emu / 12700, num = (el, n) => +(el && el.getAttribute(n)) || 0;
    const bilder = [], texte = [];
    // Absatzhöhen schätzen (Zeilenhöhe ≈ 1,15 × Schriftgröße + Abstände), damit Objekte „relativ zum Absatz“ und die Kopftabelle richtig liegen
    const szVon = (rPr) => { const z = rPr && kid(rPr, "sz")[0]; return z ? +z.getAttributeNS(W, "val") / 2 : null; };
    let grund = 10;
    if (styles) {
      const dd = dsc(styles, "rPrDefault")[0], z0 = dd && szVon(dsc(dd, "rPr")[0]); if (z0) grund = z0;
      const nst = dsc(styles, "style").find((x) => x.getAttributeNS(W, "default") === "1" && x.getAttributeNS(W, "type") === "paragraph");
      const z1 = nst && szVon(kid(nst, "rPr")[0]); if (z1) grund = z1;
    }
    const hoehe = (p) => {
      const pPr = kid(p, "pPr")[0];
      let sz = (pPr && szVon(kid(pPr, "rPr")[0])) || grund;
      for (const r of kid(p, "r")) if (kid(r, "t").some((t) => t.textContent.trim())) sz = Math.max(sz, szVon(kid(r, "rPr")[0]) || grund);
      const sp = pPr && kid(pPr, "spacing")[0], tw = (n) => (sp && sp.getAttributeNS(W, n) ? +sp.getAttributeNS(W, n) / 20 : 0);
      let zeile = 1.15 * sz;
      if (sp && sp.getAttributeNS(W, "line")) { const l = +sp.getAttributeNS(W, "line"), rule = sp.getAttributeNS(W, "lineRule"); zeile = rule === "exact" ? l / 20 : rule === "atLeast" ? Math.max(zeile, l / 20) : zeile * l / 240; }
      return tw("before") + zeile + tw("after");
    };
    let yAbs = 0;
    for (const it of vorKopf) { it.__y = yAbs; yAbs += it.localName === "p" ? hoehe(it) : 0; }
    const alle = kopfAnker(vorKopf);
    for (const it of vorKopf) for (const an of dsc(it, "anchor")) {
      if (alle.indexOf(an) < 0) continue;
      const off = (dir) => { const p = dsc(an, "position" + dir)[0]; const o = p && dsc(p, "posOffset")[0]; return o ? +o.textContent : null; };
      const x0 = off("H"), yRel = off("V"), ext = dsc(an, "extent")[0];
      const y0 = yRel == null ? null : yRel + it.__y * 12700;
      if (x0 == null || y0 == null || !ext) continue;
      const W0 = num(ext, "cx"), H0 = num(ext, "cy");
      const grp = dsc(an, "wgp")[0];
      let sx = 1, sy = 1, cox = 0, coy = 0;
      if (grp) {
        const xf = dsc(kid(grp, "grpSpPr")[0] || grp, "xfrm")[0];
        const e = xf && kid(xf, "ext")[0], co = xf && kid(xf, "chOff")[0], ce = xf && kid(xf, "chExt")[0];
        if (e && co && ce) { sx = num(e, "cx") / (num(ce, "cx") || 1); sy = num(e, "cy") / (num(ce, "cy") || 1); cox = num(co, "x"); coy = num(co, "y"); }
      }
      const teil = (el) => {
        if (!grp) return { x: pt(x0), y: pt(y0), w: pt(W0), h: pt(H0), ai: alle.indexOf(an), py: it.__y };
        const xf = dsc(el, "xfrm")[0], o = xf && kid(xf, "off")[0], e = xf && kid(xf, "ext")[0];
        if (!o || !e) return null;
        return { x: pt(x0 + (num(o, "x") - cox) * sx), y: pt(y0 + (num(o, "y") - coy) * sy), w: pt(num(e, "cx") * sx), h: pt(num(e, "cy") * sy) };
      };
      for (const pic of dsc(an, "pic")) { const b = teil(pic); if (b) bilder.push(b); }
      for (const wsp of dsc(an, "wsp")) {
        const tb = dsc(wsp, "txbxContent")[0]; if (!tb) continue;
        const b = teil(wsp); if (!b) continue;
        const bp = dsc(wsp, "bodyPr")[0], ins = (n, d) => (bp && bp.getAttribute(n) != null ? pt(bp.getAttribute(n)) : d);
        b.li = ins("lIns", 7.2); b.ri = ins("rIns", 7.2); b.ti = ins("tIns", 3.6);
        b.schule = /zeugnis/i.test(textOf(tb));
        texte.push(b);
      }
    }
    for (const it of vorKopf) delete it.__y;
    return { wappen: bilder[0] || null, logo: bilder[1] || null, schule: texte.find((t) => t.schule) || texte[0] || null, tabelle: yAbs };
  }

  const clone = (n) => { const c = n.cloneNode(true); if (c.nodeType === 1) stripCloneIds(c); return c; };

  /** Vom Layout-Editor festgelegte Schriftgrößen (pt): kt Kompetenztext, ber Bereich, fkt Fachüberschrift, abs Abschnitt, sfs Schlussteil; familie */
  const LS_ = () => ((global.ZEUGNIS_LAYOUT || {}).schrift || {});
  const RPR_NACH = ["highlight", "u", "effect", "bdr", "shd", "fitText", "vertAlign", "rtl", "cs", "em", "lang", "eastAsianLayout", "specVanish", "oMath", "rPrChange"];
  /** Schriftgröße (pt) aller Läufe in el setzen; sz/szCs an der laut Schema richtigen Stelle einfügen */
  function setSz(el, size) {
    const v = String(Math.round(size * 2));
    for (const run of desc(el, "r")) {
      const d = run.ownerDocument;
      let rPr = kids(run, "rPr")[0];
      if (!rPr) { rPr = d.createElementNS(W, "w:rPr"); run.insertBefore(rPr, run.firstChild); }
      for (const n of ["sz", "szCs"]) {
        let e = kids(rPr, n)[0];
        if (!e) { e = d.createElementNS(W, "w:" + n); const nach = n === "sz" ? kids(rPr).find((c) => c.localName === "szCs" || RPR_NACH.includes(c.localName)) : kids(rPr).find((c) => RPR_NACH.includes(c.localName)); rPr.insertBefore(e, nach || null); }
        e.setAttributeNS(W, "w:val", v);
      }
    }
  }
  const PPR_NACH = ["ind", "contextualSpacing", "mirrorIndents", "suppressOverlap", "jc", "textDirection", "textAlignment", "textboxTightWrap", "outlineLvl", "divId", "cnfStyle", "rPr", "sectPr", "pPrChange"];
  function setVorAbstand(p, twips) {
    const d = p.ownerDocument;
    let pPr = kids(p, "pPr")[0];
    if (!pPr) { pPr = d.createElementNS(W, "w:pPr"); p.insertBefore(pPr, p.firstChild); }
    let sp = kids(pPr, "spacing")[0];
    if (!sp) { sp = d.createElementNS(W, "w:spacing"); pPr.insertBefore(sp, kids(pPr).find((c) => PPR_NACH.includes(c.localName)) || null); }
    sp.setAttributeNS(W, "w:before", String(Math.max(0, Math.round(twips))));
  }
  const xe = (t) => String(t ?? "").replace(/[&<>"]/g, (c) => ({ "&": "&amp;", "<": "&lt;", ">": "&gt;", '"': "&quot;" }[c]));
  /** Platzhalter in eigenen Textfeldern */
  function feldText(t, m) {
    const s = m.settings || {};
    const map = { vorname: m.vorname, name: m.nachname, nachname: m.nachname, klasse: m.klasse, schuljahr: s.schuljahr, datum: s.datum, ort: s.ort, zeugnisart: s.zeugnisart, schule: String(s.schule || "").replace(/\n/g, " ") };
    return String(t || "").replace(/\{(\w+)\}/g, (a, k) => (k.toLowerCase() in map ? map[k.toLowerCase()] ?? "" : a));
  }
  /** Eigenes Textfeld als frei schwebendes Word-Textfeld (ohne Rand und Innenabstand), y relativ zum Absatz */
  let feldId = 9200;
  function feldRun(doc, f, yRel, m, familie, ausserhalbZelle) {
    const E = (pt) => Math.round(pt * 12700), size = +f.size || 11;
    const zeilen = feldText(f.text, m).split("\n");
    const h = Math.max(size * 1.2, zeilen.length * size * 1.2);
    const jc = { center: "center", right: "right", left: "left" }[f.align] || "left";
    const rpr = `<w:rPr><w:rFonts w:ascii="${xe(familie)}" w:hAnsi="${xe(familie)}" w:cs="${xe(familie)}"/>${f.bold ? "<w:b/><w:bCs/>" : ""}${f.italic ? "<w:i/><w:iCs/>" : ""}<w:sz w:val="${Math.round(size * 2)}"/><w:szCs w:val="${Math.round(size * 2)}"/></w:rPr>`;
    const paras = zeilen.map((z) => `<w:p><w:pPr><w:spacing w:before="0" w:after="0" w:line="240" w:lineRule="auto"/><w:jc w:val="${jc}"/></w:pPr><w:r>${rpr}<w:t xml:space="preserve">${xe(z)}</w:t></w:r></w:p>`).join("");
    const id = feldId++;
    const xml = `<w:r xmlns:w="${W}" xmlns:mc="${MC}" xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:wps="${URI.wsp}"><mc:AlternateContent><mc:Choice Requires="wps"><w:drawing><wp:anchor distT="0" distB="0" distL="0" distR="0" simplePos="0" relativeHeight="${251670000 + id}" behindDoc="0" locked="0" layoutInCell="${ausserhalbZelle ? 0 : 1}" allowOverlap="1"><wp:simplePos x="0" y="0"/><wp:positionH relativeFrom="column"><wp:posOffset>${E(f.x)}</wp:posOffset></wp:positionH><wp:positionV relativeFrom="paragraph"><wp:posOffset>${E(yRel)}</wp:posOffset></wp:positionV><wp:extent cx="${E(f.w)}" cy="${E(h)}"/><wp:effectExtent l="0" t="0" r="0" b="0"/><wp:wrapNone/><wp:docPr id="${id}" name="Textfeld ${id}"/><wp:cNvGraphicFramePr/><a:graphic><a:graphicData uri="${URI.wsp}"><wps:wsp><wps:cNvSpPr txBox="1"/><wps:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="${E(f.w)}" cy="${E(h)}"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom><a:noFill/><a:ln><a:noFill/></a:ln></wps:spPr><wps:txbx><w:txbxContent>${paras}</w:txbxContent></wps:txbx><wps:bodyPr rot="0" vert="horz" wrap="square" lIns="0" tIns="0" rIns="0" bIns="0" anchor="t" anchorCtr="0" upright="1"><a:spAutoFit/></wps:bodyPr></wps:wsp></a:graphicData></a:graphic></wp:anchor></w:drawing></mc:Choice></mc:AlternateContent></w:r>`;
    const frag = new global.DOMParser().parseFromString(xml, "application/xml").documentElement;
    return doc.importNode ? doc.importNode(frag, true) : frag;
  }
  /** Lage und Größe eines Objekts im Kopf setzen (pt, Vorlagen-Koordinaten; py = Lage des Ankerabsatzes) */
  function setAnker(an, b, py) {
    const E = (pt) => String(Math.round(pt * 12700));
    DSC(DSC(an, "positionH")[0], "posOffset")[0].textContent = E(b.x);
    DSC(DSC(an, "positionV")[0], "posOffset")[0].textContent = E(b.y - py);
    const ext = DSC(an, "extent")[0]; ext.setAttribute("cx", E(b.w)); ext.setAttribute("cy", E(b.h));
    const gd = DSC(an, "graphicData")[0], xf = gd && DSC(gd, "xfrm")[0], e = xf && Array.from(xf.children).find((c) => c.localName === "ext");
    if (e) { e.setAttribute("cx", E(b.w)); e.setAttribute("cy", E(b.h)); }
  }
  /** Einstellungen des Layout-Editors auf das Word-Dokument übertragen */
  function layoutAnwenden(A, m, doc, kopfItems, vorSchluss, schluss) {
    const L = global.ZEUGNIS_LAYOUT; if (!L) return;
    const S = L.schrift || {}, K = L.kopf || {}, F = L.fuss || {}, KP = A.kopfPos || {};
    const familie = S.familie || "Times New Roman";
    const anker = kopfAnker(kopfItems);
    for (const k of ["wappen", "logo", "schule"]) { const t = KP[k], b = K[k]; if (t && b && t.ai != null && anker[t.ai]) setAnker(anker[t.ai], b, t.py); }
    // Schriftgrößen im Schul-Textfeld
    if (KP.schule && KP.schule.ai != null && anker[KP.schule.ai]) {
      const tb = DSC(anker[KP.schule.ai], "txbxContent")[0];
      const ps = tb ? kids(tb, "p").filter((p) => norm(textOf(p))) : [];
      if (S.sn && ps[0]) setSz(ps[0], S.sn);
      if (S.su && ps[1]) setSz(ps[1], S.su);
      const za = ps.find((p) => /zeugnis/i.test(textOf(p)));
      if (S.za && za) setSz(za, S.za);
    }
    // eigene Textfelder im Kopf: im ersten Absatz verankert (y = 0)
    const p0 = kopfItems.find((e) => e.localName === "p");
    if (p0 && kopfItems.indexOf(p0) === 0) for (const f of K.felder || []) if (norm(f.text)) p0.appendChild(feldRun(doc, f, f.y, m, familie));
    // Schlussteil
    if (S.sfs) setSz(schluss, S.sfs);
    if (F.abstand) setVorAbstand(vorSchluss, F.abstand * 56.6929);
    // eigene Textfelder im Schlussteil: im ersten Absatz der Schlusstabelle verankert (Vorschau misst ab Oberkante des Schlussteils inkl. Abstand)
    const p1 = desc(schluss, "p")[0], obenPt = 20.13 + (F.abstand || 0) / 0.35278;
    for (const f of F.felder || []) if (norm(f.text) && p1) p1.appendChild(feldRun(doc, f, f.y - obenPt, m, familie, true));
  }

  function setParaText(p, text) {
    const ts = desc(p, "t");
    if (!ts.length) return;
    ts[0].textContent = text;
    for (let i = 1; i < ts.length; i++) ts[i].textContent = "";
  }

  function addKeepNext(tr) {
    for (const p of tr.localName === "p" ? [tr] : desc(tr, "p")) {
      let pPr = kids(p, "pPr")[0];
      if (!pPr) { pPr = p.ownerDocument.createElementNS(W, "w:pPr"); p.insertBefore(pPr, p.firstChild); }
      if (!kids(pPr, "keepNext").length) {
        const k = p.ownerDocument.createElementNS(W, "w:keepNext");
        const after = kids(pPr).find((c) => !["pStyle", "keepNext"].includes(c.localName));
        pPr.insertBefore(k, after || null);
      }
    }
  }
  /** Folgezeilen eingerückt wie in der Vorlage (links 227, hängend 227). */
  function hangingIndent(tc) {
    for (const p of kids(tc, "p")) {
      let pPr = kids(p, "pPr")[0];
      if (!pPr) { pPr = p.ownerDocument.createElementNS(W, "w:pPr"); p.insertBefore(pPr, p.firstChild); }
      let ind = kids(pPr, "ind")[0];
      if (!ind) {
        ind = p.ownerDocument.createElementNS(W, "w:ind");
        const after = kids(pPr).find((c) => ["contextualSpacing", "mirrorIndents", "suppressOverlap", "jc", "textDirection", "textAlignment", "textboxTightWrap", "outlineLvl", "divId", "cnfStyle", "rPr", "sectPr", "pPrChange"].includes(c.localName));
        pPr.insertBefore(ind, after || null);
      }
      ind.setAttributeNS(W, "w:left", "227");
      ind.setAttributeNS(W, "w:hanging", "227");
    }
  }
  function cantSplit(tr) {
    let trPr = kids(tr, "trPr")[0];
    if (!trPr) { trPr = tr.ownerDocument.createElementNS(W, "w:trPr"); tr.insertBefore(trPr, tr.firstChild); }
    if (!kids(trPr, "cantSplit").length) trPr.insertBefore(tr.ownerDocument.createElementNS(W, "w:cantSplit"), trPr.firstChild);
  }


  /**
   * Skalenleiste als eingebettete Tabelle mit fester Höhe (einzeilig),
   * vertikal mittig – auch wenn der Kompetenztext zweizeilig umbricht.
   */
  const BAR_H = 220;
  const BAR_TOP = 20; // twips: Leiste 1 pt unter Zellenanfang, sonst schneidet Word die obere Rahmenlinie ab
  const STD_ROW_H = 258; // Mindesthöhe einzeiliger Kompetenzzeilen (wie Vorlage)
  function minRowHeight(tr, h) {
    let trPr = kids(tr, "trPr")[0];
    if (!trPr) { trPr = tr.ownerDocument.createElementNS(W, "w:trPr"); tr.insertBefore(trPr, tr.firstChild); }
    let th = kids(trPr, "trHeight")[0];
    if (!th) { th = tr.ownerDocument.createElementNS(W, "w:trHeight"); trPr.appendChild(th); }
    th.setAttributeNS(W, "w:val", String(h)); th.removeAttributeNS(W, "hRule");
  } // twips (≈ 12,2 pt) = sichtbare Leistenhöhe einer einzeiligen Zeile
  function nestBar(tr) {
    const doc = tr.ownerDocument;
    const el = (n) => doc.createElementNS(W, "w:" + n);
    const set = (e, a, v) => (e.setAttributeNS(W, "w:" + a, String(v)), e);
    const cells = kids(tr, "tc");
    const cbIdx = cells.map((c, i) => (desc(c, "checkBox").length ? i : -1)).filter((i) => i >= 0);
    const nf = cbIdx[0];
    const spacer = cells[nf + 1], scale = cells.slice(nf + 2, nf + 11);
    if (scale.length !== 9) return;
    let span = 0, width = 0;
    const inner = el("tbl");
    const tblPr = el("tblPr");
    tblPr.appendChild(set(set(el("tblW"), "w", 0), "type", "auto"));
    tblPr.appendChild(set(el("tblLayout"), "type", "fixed"));
    const mar = el("tblCellMar");
    for (const side of ["top", "left", "bottom", "right"]) mar.appendChild(set(set(el(side), "w", 0), "type", "dxa"));
    tblPr.appendChild(mar);
    inner.appendChild(tblPr);
    const grid = el("tblGrid");
    const row = el("tr");
    const trPr = el("trPr");
    trPr.appendChild(set(set(el("trHeight"), "val", BAR_H), "hRule", "exact"));
    trPr.appendChild(el("cantSplit"));
    row.appendChild(trPr);
    scale.forEach((c, k) => {
      const tcPr = kids(c, "tcPr")[0];
      const gs = tcPr && kids(tcPr, "gridSpan")[0];
      span += gs ? +gs.getAttributeNS(W, "val") : 1;
      const wEl = tcPr && kids(tcPr, "tcW")[0];
      const w = wEl ? +wEl.getAttributeNS(W, "w") : 0;
      width += w;
      grid.appendChild(set(el("gridCol"), "w", w));
      const nc = c.cloneNode(true);
      const npr = kids(nc, "tcPr")[0];
      if (npr) {
        for (const g of kids(npr, "gridSpan")) npr.removeChild(g);
        const b = kids(npr, "tcBorders")[0];
        if (b) {
          // linker Rand der Leiste kam bisher von der Abstandszelle
          if (k === 0) { for (const l of kids(b, "left")) b.removeChild(l); const L = set(set(set(set(el("left"), "val", "single"), "sz", 6), "space", 0), "color", "595959"); const top = kids(b, "top")[0]; b.insertBefore(L, top ? top.nextSibling : b.firstChild); }
        }
      }
      row.appendChild(nc);
    });
    inner.appendChild(grid);
    inner.appendChild(row);
    // neue Sammelzelle
    const tc = el("tc");
    const tcPr = el("tcPr");
    tcPr.appendChild(set(set(el("tcW"), "w", width), "type", "dxa"));
    tcPr.appendChild(set(el("gridSpan"), "val", span));
    const sp = kids(spacer, "tcPr")[0];
    const sb = sp && kids(sp, "tcBorders")[0];
    const nb = el("tcBorders");
    for (const side of ["top", "bottom"]) { const x = sb && kids(sb, side)[0]; if (x) nb.appendChild(x.cloneNode(true)); }
    tcPr.appendChild(nb);
    tcPr.appendChild(set(el("vAlign"), "val", "center"));
    tc.appendChild(tcPr);
    tc.appendChild(inner);
    // Pflichtabsatz nach der Tabelle: minimal hoch
    const p = el("p"), pPr = el("pPr");
    pPr.appendChild(set(set(set(set(el("spacing"), "before", 0), "after", 0), "line", 10), "lineRule", "exact"));
    const rPr = el("rPr"); rPr.appendChild(set(el("sz"), "val", 2)); rPr.appendChild(set(el("szCs"), "val", 2));
    pPr.appendChild(rPr);
    p.appendChild(pPr);
    tc.appendChild(p);
    // Abstandszelle: rechter Rand (bisher linke Leistenkante) entfernen
    if (sb) for (const r of kids(sb, "right")) sb.removeChild(r);
    // rechte Leistenkante: Zelle hinter der Leiste verliert ihren linken Rand, letzte Leistenzelle bekommt ihn
    const next = scale[8].nextSibling && scale[8].nextSibling.localName === "tc" ? scale[8].nextSibling : null;
    const nxPr = next && kids(next, "tcPr")[0], nxB = nxPr && kids(nxPr, "tcBorders")[0];
    if (nxB) for (const l of kids(nxB).filter((x) => x.localName === "left" || x.localName === "start")) { l.setAttributeNS(W, "w:val", "nil"); for (const a of ["sz", "space", "color", "themeColor", "themeTint", "themeShade"]) l.removeAttributeNS(W, a); }
    const lastPr = kids(row, "tc").slice(-1)[0] && kids(kids(row, "tc").slice(-1)[0], "tcPr")[0];
    const lastB = lastPr && kids(lastPr, "tcBorders")[0];
    if (lastB) {
      for (const r of kids(lastB).filter((x) => x.localName === "right" || x.localName === "end")) lastB.removeChild(r);
      const R = set(set(set(set(el("right"), "val", "single"), "sz", 6), "space", 0), "color", "595959");
      const after = kids(lastB).find((x) => ["insideH", "insideV", "tl2br", "tr2bl"].includes(x.localName));
      lastB.insertBefore(R, after || null);
    }
    tr.insertBefore(tc, scale[0]);
    for (const c of scale) tr.removeChild(c);
  }

  /** Abstandszeilen: Rahmen entfernen (sonst sichtbar, seit die Leiste nicht mehr die volle Zeilenhöhe füllt). */
  function clearBorders(tr) {
    for (const tc of kids(tr, "tc")) {
      const pr = kids(tc, "tcPr")[0];
      const b = pr && kids(pr, "tcBorders")[0];
      if (!b) continue;
      for (const x of kids(b)) if (["top", "bottom", "left", "right", "start", "end"].includes(x.localName)) { x.setAttributeNS(W, "w:val", "nil"); for (const a of ["sz", "space", "color", "themeColor", "themeTint", "themeShade"]) x.removeAttributeNS(W, a); }
    }
  }
  /**
   * Hochgestellte Fußnotennummer (ohne *) direkt rechts neben dem nf-Kästchen.
   * Als kleines schwebendes Bild im Kästchen-Absatz: das Kästchen bleibt an seinem Platz,
   * die Zeile wird nicht höher und nichts wird an der Zellgrenze abgeschnitten.
   */
  let NUMS = null; // Map n -> {rid, file, n}
  const NUM_W = 150, NUM_H = 150; // twips
  function nfCell(tr, n) {
    if (n == null) return;
    const tc = kids(tr, "tc").find((c) => desc(c, "checkBox").length);
    const cb = tc && desc(tc, "checkBox")[0];
    let para = cb; while (para && para.localName !== "p") para = para.parentNode;
    if (!para) return;
    if (!NUMS.has(n)) NUMS.set(n, { rid: "rIdNf" + n, file: "media/nf_" + n + ".png", n });
    const num = NUMS.get(n), id = ++DOCPR;
    const cx = NUM_W * 635, cy = NUM_H * 635;
    const x = 412 + 40, y = -10; // twips: rechts neben dem Kästchen (Zelle 624, Kästchen ~200 mittig), leicht hochgestellt
    const xml = `<w:r xmlns:w="${W}" xmlns:wp="${NS_WP}" xmlns:a="${NS_A}" xmlns:pic="${NS_PIC}" xmlns:r="${NS_R}"><w:rPr><w:noProof/><w:sz w:val="4"/><w:szCs w:val="4"/></w:rPr><w:drawing><wp:anchor distT="0" distB="0" distL="0" distR="0" simplePos="0" relativeHeight="${id}" behindDoc="0" locked="1" layoutInCell="1" allowOverlap="1"><wp:simplePos x="0" y="0"/><wp:positionH relativeFrom="column"><wp:posOffset>${x * 635}</wp:posOffset></wp:positionH><wp:positionV relativeFrom="paragraph"><wp:posOffset>${y * 635}</wp:posOffset></wp:positionV><wp:extent cx="${cx}" cy="${cy}"/><wp:effectExtent l="0" t="0" r="0" b="0"/><wp:wrapNone/><wp:docPr id="${id}" name="Fussnote ${id}" descr="${n}"/><wp:cNvGraphicFramePr><a:graphicFrameLocks noChangeAspect="1"/></wp:cNvGraphicFramePr><a:graphic><a:graphicData uri="${NS_PIC}"><pic:pic><pic:nvPicPr><pic:cNvPr id="${id}" name="nf.png" descr="${n}"/><pic:cNvPicPr/></pic:nvPicPr><pic:blipFill><a:blip r:embed="${num.rid}"/><a:stretch><a:fillRect/></a:stretch></pic:blipFill><pic:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="${cx}" cy="${cy}"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></pic:spPr></pic:pic></a:graphicData></a:graphic></wp:anchor></w:drawing></w:r>`;
    para.insertBefore(tr.ownerDocument.importNode(new DOMParser().parseFromString(xml, "application/xml").documentElement, true), kids(para, "r")[0] || null);
  }
  async function numPng(num) {
    const k = 600 / 1440, Wp = Math.round(NUM_W * k), Hp = Math.round(NUM_H * k);
    const cv = document.createElement("canvas"); cv.width = Wp; cv.height = Hp;
    const g = cv.getContext("2d");
    g.fillStyle = "#000"; g.textBaseline = "top"; g.textAlign = "left";
    g.font = `${Math.round((7 / 72) * 600)}px "Times New Roman", Times, serif`;
    g.fillText(String(num.n), 0, Math.round(Hp * 0.05));
    const blob = await new Promise((res) => cv.toBlob(res, "image/png"));
    return new Uint8Array(await blob.arrayBuffer());
  }
  /** Kästchen-Zellen oben, bündig mit der ersten Textzeile (wie die Leiste). */
  function centerChecks(tr) {
    for (const tc of kids(tr, "tc")) {
      if (!desc(tc, "checkBox").length) continue;
      const pr = kids(tc, "tcPr")[0];
      if (!pr || kids(pr, "vAlign").length) continue;
      const v = tr.ownerDocument.createElementNS(W, "w:vAlign"); v.setAttributeNS(W, "w:val", "top");
      const after = kids(pr).find((c) => ["hideMark", "headers", "cellIns", "cellDel", "cellMerge", "tcPrChange"].includes(c.localName));
      pr.insertBefore(v, after || null);
    }
  }

  /**
   * Skalenleiste über Absatzschattierung/-rahmen statt Zellschattierung:
   * feste Höhe (einzeilig), vertikal mittig – auch bei zweizeiligem Kompetenztext.
   * Die Tabellenstruktur der Vorlage bleibt unverändert.
   */
  function paraBar(tr) {
    const doc = tr.ownerDocument;
    const el = (n) => doc.createElementNS(W, "w:" + n);
    const set = (e, a, v) => (e.setAttributeNS(W, "w:" + a, String(v)), e);
    const nil = (x) => { x.setAttributeNS(W, "w:val", "nil"); for (const a of ["sz", "space", "color", "themeColor", "themeTint", "themeShade"]) x.removeAttributeNS(W, a); };
    const cells = kids(tr, "tc");
    const cbIdx = cells.map((c, i) => (desc(c, "checkBox").length ? i : -1)).filter((i) => i >= 0);
    const nf = cbIdx[0];
    const spacer = cells[nf + 1], scale = cells.slice(nf + 2, nf + 11), after = cells[nf + 11];
    if (scale.length !== 9) return;
    const sideNil = (tc, sides) => {
      const pr = kids(tc, "tcPr")[0]; const b = pr && kids(pr, "tcBorders")[0];
      if (b) for (const x of kids(b)) if (sides.includes(x.localName)) nil(x);
    };
    sideNil(spacer, ["right", "end"]);
    if (after) sideNil(after, ["left", "start"]);
    const line = () => set(set(set(set(el("top"), "val", "single"), "sz", 6), "space", 0), "color", "595959");
    scale.forEach((c, k) => {
      const pr = kids(c, "tcPr")[0];
      const shd = pr && kids(pr, "shd")[0];
      const fill = shd ? shd.getAttributeNS(W, "fill") : "FFFFFF";
      if (shd) { shd.setAttributeNS(W, "w:fill", "FFFFFF"); shd.removeAttributeNS(W, "themeFill"); }
      sideNil(c, ["top", "bottom", "left", "right", "start", "end"]);
      if (pr && !kids(pr, "vAlign").length) {
        const v = set(el("vAlign"), "val", "center");
        const aft = kids(pr).find((x) => ["hideMark", "headers", "cellIns", "cellDel", "cellMerge", "tcPrChange"].includes(x.localName));
        pr.insertBefore(v, aft || null);
      }
      for (const p of kids(c, "p")) {
        let pPr = kids(p, "pPr")[0];
        if (!pPr) { pPr = el("pPr"); p.insertBefore(pPr, p.firstChild); }
        for (const x of kids(pPr)) if (["pBdr", "shd", "spacing", "ind"].includes(x.localName)) pPr.removeChild(x);
        const bdr = el("pBdr");
        bdr.appendChild(line());
        if (k === 0) { const l = line(); const L = el("left"); for (const a of ["val", "sz", "space", "color"]) L.setAttributeNS(W, "w:" + a, l.getAttributeNS(W, a)); bdr.appendChild(L); }
        { const l = line(); const B = el("bottom"); for (const a of ["val", "sz", "space", "color"]) B.setAttributeNS(W, "w:" + a, l.getAttributeNS(W, a)); bdr.appendChild(B); }
        if (k === 8) { const l = line(); const R = el("right"); for (const a of ["val", "sz", "space", "color"]) R.setAttributeNS(W, "w:" + a, l.getAttributeNS(W, a)); bdr.appendChild(R); }
        const sh = set(set(set(el("shd"), "val", "clear"), "color", "auto"), "fill", fill);
        const sp = set(set(set(set(el("spacing"), "before", 0), "after", 0), "line", BAR_H), "lineRule", "exact");
        // Schema-Reihenfolge: pStyle, keepNext, keepLines, pageBreakBefore, framePr, widowControl, numPr, suppressLineNumbers, pBdr, shd, tabs, suppressAutoHyphens, kinsoku, wordWrap, overflowPunct, topLinePunct, autoSpaceDE, autoSpaceDN, bidi, adjustRightInd, snapToGrid, spacing, ind, ...
        const before = ["pStyle", "keepNext", "keepLines", "pageBreakBefore", "framePr", "widowControl", "numPr", "suppressLineNumbers"];
        const firstAfter = kids(pPr).find((x) => !before.includes(x.localName));
        pPr.insertBefore(bdr, firstAfter || null);
        pPr.insertBefore(sh, firstAfter || null);
        const beforeSp = before.concat(["pBdr", "shd", "tabs", "suppressAutoHyphens", "kinsoku", "wordWrap", "overflowPunct", "topLinePunct", "autoSpaceDE", "autoSpaceDN", "bidi", "adjustRightInd", "snapToGrid"]);
        const spAfter = kids(pPr).find((x) => !beforeSp.includes(x.localName));
        pPr.insertBefore(sp, spAfter || null);
      }
    });
  }

  /**
   * Skalenleiste als Bild (feste Höhe, einzeilig, vertikal mittig) in einer
   * zusammengefassten Zelle. Bilder werden in docx() erzeugt und eingebettet.
   */
  const NS_WP = "http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing";
  const NS_A = "http://schemas.openxmlformats.org/drawingml/2006/main";
  const NS_PIC = "http://schemas.openxmlformats.org/drawingml/2006/picture";
  const NS_R = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
  let BARS = null; // Map key -> {rid, file, v, widths}
  let DOCPR = 9000;
  function imgBar(tr, rating) {
    const doc = tr.ownerDocument;
    const el = (n) => doc.createElementNS(W, "w:" + n);
    const set = (e, a, v) => (e.setAttributeNS(W, "w:" + a, String(v)), e);
    const nil = (x) => { x.setAttributeNS(W, "w:val", "nil"); for (const a of ["sz", "space", "color", "themeColor", "themeTint", "themeShade"]) x.removeAttributeNS(W, a); };
    const cells = kids(tr, "tc");
    const cbIdx = cells.map((c, i) => (desc(c, "checkBox").length ? i : -1)).filter((i) => i >= 0);
    const nf = cbIdx[0];
    const spacer = cells[nf + 1], scale = cells.slice(nf + 2, nf + 11), after = cells[nf + 11];
    if (scale.length !== 9) return;
    const sideNil = (tc, sides) => {
      const pr = kids(tc, "tcPr")[0]; const b = pr && kids(pr, "tcBorders")[0];
      if (b) for (const x of kids(b)) if (sides.includes(x.localName)) nil(x);
    };
    sideNil(spacer, ["right", "end"]);
    if (after) sideNil(after, ["left", "start"]);
    let span = 0; const widths = [];
    for (const c of scale) {
      const pr = kids(c, "tcPr")[0];
      const gs = pr && kids(pr, "gridSpan")[0];
      span += gs ? +gs.getAttributeNS(W, "val") : 1;
      const w = pr && kids(pr, "tcW")[0];
      widths.push(w ? +w.getAttributeNS(W, "w") : 0);
    }
    const width = widths.reduce((a, b) => a + b, 0);
    // Wert 0 = schmaler Anfang (20 % des ersten Schritts); Wert 1 füllt den ganzen ersten Schritt (Summe bleibt)
    { const t = widths[0] + widths[1]; widths[0] = Math.round(t * 0.2); widths[1] = t - widths[0]; }
    const v = rating.kind === "value" ? rating.value : -1;
    const key = v + "|" + widths.join(",");
    if (!BARS.has(key)) BARS.set(key, { rid: "rIdLeiste" + BARS.size, file: "media/leiste_" + BARS.size + ".png", v, widths });
    const bar = BARS.get(key);
    const tc = el("tc"), tcPr = el("tcPr");
    tcPr.appendChild(set(set(el("tcW"), "w", width), "type", "dxa"));
    tcPr.appendChild(set(el("gridSpan"), "val", span));
    const b = el("tcBorders");
    for (const side of ["top", "left", "bottom", "right"]) b.appendChild(set(el(side), "val", "nil"));
    tcPr.appendChild(b);
    tcPr.appendChild(set(el("vAlign"), "val", "top"));
    tc.appendChild(tcPr);
    const cx = width * 635, cy = BAR_H * 635, id = ++DOCPR;
    // Schwebend im Zellenabsatz verankert: keine Beschneidung durch die feste Zeilenhöhe, beeinflusst die Zeilenhöhe nicht
    const xml = `<w:p xmlns:w="${W}" xmlns:wp="${NS_WP}" xmlns:a="${NS_A}" xmlns:pic="${NS_PIC}" xmlns:r="${NS_R}"><w:pPr><w:spacing w:before="0" w:after="0" w:line="${BAR_H}" w:lineRule="exact"/><w:rPr><w:sz w:val="4"/><w:szCs w:val="4"/></w:rPr></w:pPr><w:r><w:rPr><w:noProof/><w:sz w:val="4"/><w:szCs w:val="4"/></w:rPr><w:drawing><wp:anchor distT="0" distB="0" distL="0" distR="0" simplePos="0" relativeHeight="${id}" behindDoc="0" locked="1" layoutInCell="1" allowOverlap="1"><wp:simplePos x="0" y="0"/><wp:positionH relativeFrom="column"><wp:posOffset>0</wp:posOffset></wp:positionH><wp:positionV relativeFrom="paragraph"><wp:posOffset>${BAR_TOP * 635}</wp:posOffset></wp:positionV><wp:extent cx="${cx}" cy="${cy}"/><wp:effectExtent l="0" t="0" r="0" b="0"/><wp:wrapNone/><wp:docPr id="${id}" name="Leiste ${id}"/><wp:cNvGraphicFramePr><a:graphicFrameLocks noChangeAspect="1"/></wp:cNvGraphicFramePr><a:graphic><a:graphicData uri="${NS_PIC}"><pic:pic><pic:nvPicPr><pic:cNvPr id="${id}" name="leiste.png"/><pic:cNvPicPr/></pic:nvPicPr><pic:blipFill><a:blip r:embed="${bar.rid}"/><a:stretch><a:fillRect/></a:stretch></pic:blipFill><pic:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="${cx}" cy="${cy}"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></pic:spPr></pic:pic></a:graphicData></a:graphic></wp:anchor></w:drawing></w:r></w:p>`;
    const frag = new DOMParser().parseFromString(xml, "application/xml").documentElement;
    tc.appendChild(doc.importNode(frag, true));
    tr.insertBefore(tc, scale[0]);
    for (const c of scale) tr.removeChild(c);
  }

  /** PNG einer Leiste (600 dpi) über ein Canvas. */
  const PNG_CACHE = new Map();
  async function barPng(bar) {
    const key = bar.v + "|" + bar.widths.join(",");
    if (PNG_CACHE.has(key)) return PNG_CACHE.get(key);
    const k = 600 / 1440; // px pro twip
    const Wpx = Math.round(bar.widths.reduce((a, b) => a + b, 0) * k), Hpx = Math.round(BAR_H * k);
    const cv = document.createElement("canvas"); cv.width = Wpx; cv.height = Hpx;
    const g = cv.getContext("2d");
    g.fillStyle = "#FFFFFF"; g.fillRect(0, 0, Wpx, Hpx);
    g.fillStyle = "#5B9BD5";
    let x = 0;
    bar.widths.forEach((w, i) => { const x2 = x + w * k; if (i <= bar.v) g.fillRect(Math.round(x), 0, Math.round(x2) - Math.round(x), Hpx); x = x2; });
    const lw = (0.75 / 72) * 600;
    g.strokeStyle = "#595959"; g.lineWidth = lw;
    g.strokeRect(lw / 2, lw / 2, Wpx - lw, Hpx - lw);
    const blob = await new Promise((res) => cv.toBlob(res, "image/png"));
    const bytes = new Uint8Array(await blob.arrayBuffer());
    PNG_CACHE.set(key, bytes);
    return bytes;
  }

  /** Fach als Text statt Tabelle: fetter Titel + Absätze (Blocksatz, 10 pt). */
  function textParas(d, fa) {
    const el = (n) => d.createElementNS(W, "w:" + n);
    const set = (e, a, v) => (e.setAttributeNS(W, "w:" + a, String(v)), e);
    const para = (text, o) => {
      const p = el("p"), pPr = el("pPr");
      if (o.keep) pPr.appendChild(el("keepNext"));
      pPr.appendChild(set(set(el("spacing"), "before", o.before || 0), "after", o.after || 0));
      if (o.jc) pPr.appendChild(set(el("jc"), "val", o.jc));
      p.appendChild(pPr);
      String(text).split("\n").forEach((line, i) => {
        const r = el("r"), rPr = el("rPr");
        if (o.b) rPr.appendChild(el("b"));
        rPr.appendChild(set(el("sz"), "val", o.sz || 20)); rPr.appendChild(set(el("szCs"), "val", o.sz || 20));
        r.appendChild(rPr);
        if (i) r.appendChild(el("br"));
        const t = el("t"); t.setAttributeNS("http://www.w3.org/XML/1998/namespace", "xml:space", "preserve"); t.textContent = line; r.appendChild(t);
        p.appendChild(r);
      });
      return p;
    };
    const out = [para(fa.titel + ":", { b: true, sz: 22, keep: true, before: 60, after: 60 })];
    String(fa.text).split(/\n\s*\n/).forEach((t) => out.push(para(t.trim(), { jc: "both", after: 100 })));
    return out;
  }

  /** Notenblock: Tabelle Fach | Note | Abstand | Fach | Note, Note grau hinterlegt (wie Vorschau). */
  function notenTable(d, noten) {
    const el = (n) => d.createElementNS(W, "w:" + n);
    const set = (e, a, v) => (e.setAttributeNS(W, "w:" + a, String(v)), e);
    const add = (p, ...c) => { for (const x of c) p.appendChild(x); return p; };
    const COLS = [2960, 1800, 401, 2960, 1800]; // = 9921 twips (175 mm)
    const t = el("tbl"), pr = el("tblPr");
    add(pr, set(set(el("tblW"), "w", COLS.reduce((a, b) => a + b, 0)), "type", "dxa"), set(el("tblLayout"), "type", "fixed"));
    const mar = el("tblCellMar"); add(mar, set(set(el("left"), "w", 0), "type", "dxa"), set(set(el("right"), "w", 0), "type", "dxa")); add(pr, mar);
    add(t, pr);
    const grid = el("tblGrid"); for (const w of COLS) add(grid, set(el("gridCol"), "w", w)); add(t, grid);
    const wort = (global.ZeugnisV6 && global.ZeugnisV6.notenWort) || ((x) => x);
    const cell = (w, text, o) => {
      const tc = el("tc"), tcPr = el("tcPr");
      add(tcPr, set(set(el("tcW"), "w", w), "type", "dxa"));
      if (o.shade) add(tcPr, set(set(set(el("shd"), "val", "clear"), "color", "auto"), "fill", "D9D9D9"));
      add(tcPr, set(el("vAlign"), "val", "center"));
      add(tc, tcPr);
      const p = el("p"), pPr = el("pPr");
      add(pPr, el("keepNext"), set(set(el("spacing"), "before", 50), "after", 50));
      if (o.jc) add(pPr, set(el("jc"), "val", o.jc));
      add(p, pPr);
      if (text) {
        const r = el("r"), rPr = el("rPr");
        if (o.b) add(rPr, el("b"));
        add(rPr, set(el("sz"), "val", 20), set(el("szCs"), "val", 20));
        const tt = el("t"); tt.setAttributeNS("http://www.w3.org/XML/1998/namespace", "xml:space", "preserve"); tt.textContent = text;
        add(p, add(r, rPr, tt));
      }
      return add(tc, p);
    };
    for (let i = 0; i < noten.length; i += 2) {
      const tr = el("tr"), trPr = el("trPr"); add(trPr, el("cantSplit")); add(tr, trPr);
      const a = noten[i], b = noten[i + 1];
      add(tr, cell(COLS[0], a.fach, { b: true }), cell(COLS[1], wort(a.note), { shade: true, jc: "center" }), cell(COLS[2], "", {}),
        cell(COLS[3], b ? b.fach : "", { b: true }), cell(COLS[4], b ? wort(b.note) : "", { shade: !!b, jc: "center" }));
      add(t, tr);
    }
    return t;
  }

  function fachTable(A, fa) {
    const pr = fa.layout === "soz" ? A.P.soz : fa.layout === "medien" && A.P.medien ? A.P.medien : A.P.std;
    const t = pr.t.cloneNode(false);
    for (const c of kids(pr.t)) if (c.localName !== "tr") t.appendChild(clone(c));
    pr.header.forEach((h, i) => {
      const r = clone(h);
      if (i === 0) {
        // Fachtitel ersetzen
        if (pr.title) {
          const ts = desc(r, "t");
          const tt = ts.find((x) => norm(x.textContent) === pr.title);
          if (tt) tt.textContent = fa.titel;
        }
        if (LS_().fkt) setSz(kids(r, "tc")[0], LS_().fkt);
        // Skalen-Beschriftung bleibt wie in der Vorlage
      }
      addKeepNext(r);
      t.appendChild(r);
    });
    const plan = (global.ZeugnisV6 && global.ZeugnisV6.keepPlan) ? global.ZeugnisV6.keepPlan(fa.rows.filter((x) => x.type !== "bereich").length) : [];
    let ki = 0;
    for (const row of fa.rows) {
      if (row.type === "bereich") {
        const r = clone(pr.ber);
        setCellText(kids(r, "tc")[0], "• " + row.text);
        if (LS_().ber) setSz(kids(r, "tc")[0], LS_().ber);
        addKeepNext(r); cantSplit(r);
        t.appendChild(r);
        if (pr.berSpacer) { const s = clone(pr.berSpacer); clearBorders(s); addKeepNext(s); t.appendChild(s); }
        continue;
      }
      const r = clone(pr.comp);
      setCellText(kids(r, "tc")[0], row.text);
      hangingIndent(kids(r, "tc")[0]);
      if (LS_().kt) setSz(kids(r, "tc")[0], LS_().kt);
      applyRating(r, row.rating);
      nfCell(r, row.rating.kind === "nf" ? row.nfNr || 1 : null);
      imgBar(r, row.rating);
      minRowHeight(r, fa.layout === "soz" ? 251 : STD_ROW_H);
      centerChecks(r);
      cantSplit(r);
      const keep = plan[ki++];
      if (keep) addKeepNext(r);
      t.appendChild(r);
      if (pr.spacer) { const sp = clone(pr.spacer); clearBorders(sp); if (keep) addKeepNext(sp); t.appendChild(sp); }
    }
    return t;
  }

  function setSchuljahrDropdown(scope, schuljahr) {
    const long = /^(\d{4})\/(\d{2})$/.test(schuljahr) ? schuljahr.replace(/^(\d{4})\/(\d{2})$/, (m, a, b) => `${a}/${a.slice(0, 2)}${b}`) : schuljahr;
    for (const dd of desc(scope, "ddList")) {
      const entries = kids(dd, "listEntry");
      let idx = entries.findIndex((e) => e.getAttributeNS(W, "val") === long);
      if (idx < 0) {
        const e = dd.ownerDocument.createElementNS(W, "w:listEntry");
        e.setAttributeNS(W, "w:val", long);
        dd.insertBefore(e, entries[0] || null);
        idx = 0;
        for (const r of kids(dd, "result")) dd.removeChild(r);
      }
      let res = kids(dd, "result")[0];
      if (!res) { res = dd.ownerDocument.createElementNS(W, "w:result"); dd.insertBefore(res, kids(dd, "listEntry")[0]); }
      res.setAttributeNS(W, "w:val", String(idx));
    }
  }

  function setDateField(scope, datum) {
    for (const ti of desc(scope, "textInput")) {
      const def = kids(ti, "default")[0];
      if (!def || !/^\d{2}\.\d{2}\.\d{4}$/.test(def.getAttributeNS(W, "val"))) continue;
      const old = def.getAttributeNS(W, "val");
      def.setAttributeNS(W, "w:val", datum);
      // angezeigtes Ergebnis zwischen "separate" und "end"
      let p = ti; while (p && p.localName !== "p") p = p.parentNode;
      if (p) for (const t of desc(p, "t")) if (t.textContent === old) t.textContent = datum;
    }
  }

  function replaceZeugnisart(scope, art) {
    if (art !== "Jahreszeugnis") return;
    for (const t of desc(scope, "t")) {
      if (t.textContent === "Halbjahr") t.textContent = "Jahr";
      else if (/Halbjahreszeugnis/.test(t.textContent)) t.textContent = t.textContent.replace(/Halbjahreszeugnis/g, "Jahreszeugnis");
    }
  }

  /** Erzeugt document.xml für eine Person. pageCount: Seitenzahl für den Text „besteht aus … Seiten“. */
  function buildDocumentXml(A, m, Serializer, pageCount) {
    BARS = new Map(); NUMS = new Map();
    const { doc, body, items } = A;
    const tpl = A.doc;
    // Neuer Body: alles bis einschließlich der Leerabsätze nach dem Kopf übernehmen
    const work = tpl.cloneNode(true);
    const wb = desc(work, "body")[0];
    const wItems = kids(wb);
    const iK = A.items.indexOf(A.kopf);
    const iAbs = A.items.indexOf(A.absP);
    const keepUntil = iAbs >= 0 ? iAbs : iK + 1;
    const sect = wItems[A.items.indexOf(A.sectPr)];
    const schluss = wItems[A.items.indexOf(A.schluss)];
    const legende = A.legende ? wItems[A.items.indexOf(A.legende)] : null;
    for (let i = keepUntil; i < wItems.length; i++) wb.removeChild(wItems[i]);

    const W2 = work; // Elemente aus der Analyse-Kopie müssen in das Arbeitsdokument importiert werden
    const imp = (n) => W2.importNode ? W2.importNode(n, true) : n.cloneNode(true);
    const emptyP = () => (A.emptyP ? imp(clone(A.emptyP)) : W2.createElementNS(W, "w:p"));

    let abschnitt = null, notenDa = !(m.noten && m.noten.length);
    const NT = (global.ZeugnisV6 && global.ZeugnisV6.NOTEN_TITEL) || "Leistungen in den Fächern";
    if (m.kopfnoten && m.kopfnoten.length) {
      const KT = (global.ZeugnisV6 && global.ZeugnisV6.SOZ_TITEL) || "Aussagen zum Sozial- und Arbeitsverhalten";
      const p = imp(clone(A.absP)); setParaText(p, KT + "    "); if (LS_().abs) setSz(p, LS_().abs); wb.appendChild(p);
      wb.appendChild(notenTable(W2, m.kopfnoten));
      wb.appendChild(emptyP());
      abschnitt = KT;
    }
    const notenBlock = () => {
      notenDa = true; abschnitt = NT;
      const p = imp(clone(A.absP)); setParaText(p, NT + "    "); if (LS_().abs) setSz(p, LS_().abs); wb.appendChild(p);
      wb.appendChild(notenTable(W2, m.noten));
      wb.appendChild(emptyP());
    };
    for (const fa of m.faecher.filter((f) => f.on)) {
      if (!notenDa && fa.layout !== "soz") notenBlock();
      if (fa.abschnitt !== abschnitt) {
        abschnitt = fa.abschnitt;
        const p = imp(clone(A.absP)); setParaText(p, abschnitt + "    "); if (LS_().abs) setSz(p, LS_().abs); wb.appendChild(p);
        const nx = Object.prototype.hasOwnProperty.call(A.absNext, abschnitt) ? A.absNext[abschnitt] : A.absNext[norm(textOf(A.absP))];
        if (nx) wb.appendChild(imp(clone(nx)));
      }
      if (fa.vorTitel) {
        const p = imp(clone(A.vtP)); setParaText(p, fa.vorTitel + "    "); if (LS_().abs) setSz(p, LS_().abs);
        // Beginnt die Überschrift in der Vorschau eine neue Seite, dann auch in Word (nie allein am Seitenende)
        if (m.vtBreak && m.vtBreak.has(fa.id)) {
          let pPr = kids(p, "pPr")[0];
          if (!pPr) { pPr = W2.createElementNS(W, "w:pPr"); p.insertBefore(pPr, p.firstChild); }
          const br = W2.createElementNS(W, "w:pageBreakBefore");
          pPr.insertBefore(br, kids(pPr).find((c) => !["pStyle", "keepNext", "keepLines"].includes(c.localName)) || null);
        }
        wb.appendChild(p);
      }
      if (fa.layout === "text") { for (const p of textParas(W2, fa)) wb.appendChild(p); }
      else wb.appendChild(imp(fachTable(A, fa)));
      wb.appendChild(emptyP());
    }
    if (!notenDa) notenBlock();
    const vorSchluss = emptyP();
    wb.appendChild(vorSchluss);
    wb.appendChild(schluss);
    wb.appendChild(emptyP());
    if (legende && m.faecher.some((f) => f.on && f.layout !== "text")) wb.appendChild(legende);
    const last = W2.createElementNS(W, "w:p"); wb.appendChild(last);
    wb.appendChild(sect);

    // Kopfdaten, Fehlzeiten, Bemerkungen
    fillSdts(work, {
      Vorname: m.vorname, Name: m.nachname, VornameName: `${m.vorname} ${m.nachname}`, Klasse: m.klasse,
      num_entschuldigt: String(m.e), Tage_entschuldigt: m.e === 1 ? "Tag" : "Tage",
      num_unentschuldigt: String(m.ue), Tage_unentschuldigt: m.ue === 1 ? "Tag" : "Tage",
      Bemerkungen: norm(m.bemerkung) ? m.bemerkung.trim() : null,
    });
    // Schulname, Untertitel und Ort aus den Einstellungen (statt fest aus der Mustervorlage)
    const S = m.settings || {};
    for (const tb of desc(work, "txbxContent")) {
      if (!/zeugnis/i.test(textOf(tb))) continue;
      const ps = kids(tb, "p").filter((p) => norm(textOf(p)));
      if (ps.length < 3 || !S.schule) continue;
      const ts0 = desc(ps[0], "t"), lines = String(S.schule).split("\n");
      if (ts0.length >= 2) {
        ts0[0].textContent = lines[0]; ts0[1].textContent = lines.slice(1).join("\n");
        for (let i = 2; i < ts0.length; i++) ts0[i].textContent = "";
        if (lines.length < 2) for (const br of desc(ps[0], "br")) br.parentNode.removeChild(br);
      } else if (ts0.length) ts0[0].textContent = S.schule;
      const ts1 = desc(ps[1], "t");
      if (ts1.length) { ts1[0].textContent = S.untertitel || ""; for (let i = 1; i < ts1.length; i++) ts1[i].textContent = ""; }
    }
    if (S.ort) for (const t of desc(work, "t")) if (/^[^<>]{2,60}, den$/.test(t.textContent)) t.textContent = `${S.ort}, den`;
    // Zeilenumbrüche in der Bemerkung als w:br
    for (const t of desc(work, "t")) {
      if (!t.textContent.includes("\n")) continue;
      const parts = t.textContent.split("\n"), run = t.parentNode;
      t.textContent = parts[0];
      let ref = t;
      for (const part of parts.slice(1)) {
        const br = W2.createElementNS(W, "w:br"), nt = W2.createElementNS(W, "w:t");
        nt.setAttributeNS("http://www.w3.org/XML/1998/namespace", "xml:space", "preserve"); nt.textContent = part;
        run.insertBefore(br, ref.nextSibling); run.insertBefore(nt, br.nextSibling); ref = nt;
      }
    }
    // Kopfschrift kleiner (Schulname 20 -> 16 pt, Zeugnisart 22 -> 18 pt)
    for (const tb of desc(work, "txbxContent")) {
      if (!/zeugnis/i.test(textOf(tb))) continue;
      for (const n of [...desc(tb, "sz"), ...desc(tb, "szCs")]) {
        const v = n.getAttributeNS(W, "val");
        if (v === "40") n.setAttributeNS(W, "w:val", "32");
        else if (v === "44") n.setAttributeNS(W, "w:val", "36");
      }
    }
    layoutAnwenden(A, m, W2, wItems.slice(0, iK), vorSchluss, schluss);
    setSchuljahrDropdown(work, m.settings.schuljahr);
    setDateField(work, m.settings.datum);
    replaceZeugnisart(work, m.settings.zeugnisart);
    // „besteht aus 1 Seiten“ -> „1 Seite“
    if (pageCount === 1) for (const it of desc(work, "instrText")) if (/NUMPAGES/.test(it.textContent)) {
      let p = it.parentNode; while (p && p.localName !== "p") p = p.parentNode;
      if (p) for (const t of desc(p, "t")) if (/Seiten/.test(t.textContent)) t.textContent = t.textContent.replace("Seiten", "Seite");
    }
    // Seitenzahl-Feld (NUMPAGES) mit voraussichtlicher Seitenzahl vorbelegen
    if (pageCount) for (const it of desc(work, "instrText")) if (/NUMPAGES/.test(it.textContent)) {
      let r = it.parentNode, n = r.nextSibling, seenSep = false;
      while (n) {
        if (n.nodeType === 1 && desc(n, "fldChar").some((f) => f.getAttributeNS(W, "fldCharType") === "separate")) seenSep = true;
        else if (seenSep && n.nodeType === 1 && desc(n, "t").length) { desc(n, "t")[0].textContent = String(pageCount); break; }
        if (n.nodeType === 1 && desc(n, "fldChar").some((f) => f.getAttributeNS(W, "fldCharType") === "end")) break;
        n = n.nextSibling;
      }
    }
    return new Serializer().serializeToString(work);
  }

  function fillHeaderXml(xml, m, Parser, Serializer) {
    const d = new Parser().parseFromString(xml, "application/xml");
    fillSdts(d, { Vorname: m.vorname, Name: m.nachname, VornameName: `${m.vorname} ${m.nachname}`, Klasse: m.klasse });
    for (const t of desc(d, "t")) t.textContent = t.textContent.replace(/Schuljahr \d{4}\/\d{2,4}/, "Schuljahr " + m.settings.schuljahr);
    replaceZeugnisart(d, m.settings.zeugnisart);
    if (m.settings.zeugnisart === "Jahreszeugnis") for (const t of desc(d, "t")) t.textContent = t.textContent.replace("Halbjahreszeugnisses", "Jahreszeugnisses");
    return new Serializer().serializeToString(d);
  }

  /** Schriftart aus dem Layout-Editor: „Times New Roman“ in allen Schriftzuweisungen ersetzen */
  function schriftArt(xml) {
    const fam = ((global.ZEUGNIS_LAYOUT || {}).schrift || {}).familie;
    if (!fam || fam === "Times New Roman") return xml;
    return xml.replace(/(w:(?:ascii|hAnsi|cs|eastAsia)=")Times New Roman(")/g, (a, p1, p2) => p1 + xe(fam) + p2);
  }

  /** Baut die komplette .docx-Datei aus der Mustervorlage. */
  async function docx(JSZip, masterZip, A, m, Parser, Serializer, pageCount, images) {
    const out = new JSZip();
    for (const f of Object.keys(masterZip.files)) {
      const e = masterZip.files[f];
      if (e.dir) continue;
      if (f === "word/document.xml") out.file(f, schriftArt(buildDocumentXml(A, m, Serializer, pageCount)));
      else if (f === "word/styles.xml") out.file(f, schriftArt(await e.async("string")));
      else if (f === "word/_rels/document.xml.rels" || f === "[Content_Types].xml") continue;
      else if (/^word\/(header|footer)\d*\.xml$/.test(f)) out.file(f, schriftArt(fillHeaderXml(await e.async("string"), m, Parser, Serializer)));
      else out.file(f, await e.async("uint8array"));
    }
    // Leistenbilder + Beziehungen
    let rels = await masterZip.file("word/_rels/document.xml.rels").async("string");
    let ct = await masterZip.file("[Content_Types].xml").async("string");
    const add = [];
    for (const num of NUMS.values()) {
      out.file("word/" + num.file, await numPng(num));
      add.push(`<Relationship Id="${num.rid}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/image" Target="${num.file}"/>`);
    }
    for (const bar of BARS.values()) {
      out.file("word/" + bar.file, await barPng(bar));
      add.push(`<Relationship Id="${bar.rid}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/image" Target="${bar.file}"/>`);
    }
    rels = rels.replace("</Relationships>", add.join("") + "</Relationships>");
    // V7: eigenes Wappen / Logo (erstes bzw. zweites Bild im Kopf der Mustervorlage)
    if (images && (images.wappen || images.logo)) {
      const src = await masterZip.file("word/document.xml").async("string");
      const ids = [...new Set([...src.matchAll(/r:embed="([^"]+)"/g)].map((x) => x[1]))];
      [["wappen", ids[0]], ["logo", ids[1]]].forEach(([k, id]) => {
        if (!images[k] || !id) return;
        const file = `media/eigen_${k}.png`;
        rels = rels.replace(new RegExp(`<Relationship\\b[^>]*\\bId="${id}"[^>]*>`), (el) => el.replace(/Target="[^"]*"/, `Target="${file}"`));
        out.file("word/" + file, images[k]);
      });
    }
    if (!/Extension="png"/i.test(ct)) ct = ct.replace("<Types ", '<Types ').replace(/(<Types[^>]*>)/, '$1<Default Extension="png" ContentType="image/png"/>');
    out.file("word/_rels/document.xml.rels", rels);
    out.file("[Content_Types].xml", ct);
    return out.generateAsync({ type: "uint8array", compression: "DEFLATE" });
  }

  global.ZeugnisMaster = { analyse, docx, buildDocumentXml, feldText };
})(typeof window !== "undefined" ? window : globalThis);
