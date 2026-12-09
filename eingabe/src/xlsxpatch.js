/* Zellwerte in einer .xlsx ändern, ohne Formate, Auswahllisten, Farbregeln oder Formeln anzufassen.
 * Nur die betroffenen <c>-Elemente im Tabellenblatt-XML werden ersetzt; alles andere bleibt Byte für Byte.
 * Abhängigkeiten: JSZip, DOMParser, XMLSerializer (im Browser vorhanden, in Node über @xmldom/xmldom).
 */
(function (global) {
  const NS = "http://schemas.openxmlformats.org/spreadsheetml/2006/main";
  const RNS = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";

  function colNum(letters) { let n = 0; for (const ch of letters) n = n * 26 + (ch.charCodeAt(0) - 64); return n; }
  function colName(n) { let s = ""; while (n > 0) { const m = (n - 1) % 26; s = String.fromCharCode(65 + m) + s; n = Math.floor((n - 1) / 26); } return s; }
  function splitRef(ref) { const m = /^([A-Z]+)(\d+)$/.exec(ref); return { col: colNum(m[1]), row: +m[2] }; }

  /** Blattname -> Pfad im Zip (z. B. "xl/worksheets/sheet3.xml") */
  async function sheetPaths(zip, P) {
    const wb = P.parse(await zip.file("xl/workbook.xml").async("string"));
    const rels = P.parse(await zip.file("xl/_rels/workbook.xml.rels").async("string"));
    const target = {};
    const rs = rels.getElementsByTagName("Relationship");
    for (let i = 0; i < rs.length; i++) target[rs[i].getAttribute("Id")] = rs[i].getAttribute("Target");
    const out = {};
    const sh = wb.getElementsByTagNameNS(NS, "sheet");
    for (let i = 0; i < sh.length; i++) {
      const id = sh[i].getAttributeNS(RNS, "id") || sh[i].getAttribute("r:id");
      let t = target[id];
      t = t.startsWith("/") ? t.slice(1) : "xl/" + t.replace(/^\.\//, "");
      out[sh[i].getAttribute("name")] = t;
    }
    return out;
  }

  function setCell(doc, ref, value) {
    const sd = doc.getElementsByTagNameNS(NS, "sheetData")[0];
    const { row, col } = splitRef(ref);
    // Zeile suchen / anlegen
    let rowEl = null, before = null;
    for (let r = sd.firstChild; r; r = r.nextSibling) {
      if (r.nodeType !== 1) continue;
      const rn = +r.getAttribute("r");
      if (rn === row) { rowEl = r; break; }
      if (rn > row) { before = r; break; }
    }
    if (!rowEl) {
      rowEl = doc.createElementNS(NS, "row"); rowEl.setAttribute("r", String(row));
      sd.insertBefore(rowEl, before);
    }
    rowEl.removeAttribute("spans");
    // Zelle suchen / anlegen
    let c = null; before = null;
    for (let x = rowEl.firstChild; x; x = x.nextSibling) {
      if (x.nodeType !== 1) continue;
      const cn = splitRef(x.getAttribute("r")).col;
      if (cn === col) { c = x; break; }
      if (cn > col) { before = x; break; }
    }
    if (!c) {
      c = doc.createElementNS(NS, "c"); c.setAttribute("r", ref);
      // Stil der linken Nachbarzelle übernehmen, falls vorhanden
      rowEl.insertBefore(c, before);
    }
    while (c.firstChild) c.removeChild(c.firstChild);
    c.removeAttribute("t");
    if (value === null || value === undefined || value === "") return;
    if (typeof value === "number") {
      const v = doc.createElementNS(NS, "v"); v.appendChild(doc.createTextNode(String(value))); c.appendChild(v);
    } else {
      c.setAttribute("t", "inlineStr");
      const is = doc.createElementNS(NS, "is"), t = doc.createElementNS(NS, "t");
      t.setAttributeNS("http://www.w3.org/XML/1998/namespace", "xml:space", "preserve");
      t.appendChild(doc.createTextNode(String(value)));
      is.appendChild(t); c.appendChild(is);
    }
  }

  /**
   * @param JSZip  JSZip-Klasse
   * @param data   ArrayBuffer/Uint8Array der Original-.xlsx
   * @param edits  { Blattname: { "D7": 5, "E7": "nf", "F20": "Text", "G7": "" } }
   * @param P      { parse(xmlString) -> Document, serialize(Document) -> string }
   * @returns Uint8Array der neuen .xlsx
   */
  async function patchXlsx(JSZip, data, edits, P) {
    const zip = await JSZip.loadAsync(data);
    const paths = await sheetPaths(zip, P);
    for (const [name, cells] of Object.entries(edits)) {
      const p = paths[name]; if (!p) throw new Error("Blatt nicht gefunden: " + name);
      const doc = P.parse(await zip.file(p).async("string"));
      for (const [ref, val] of Object.entries(cells)) setCell(doc, ref, val);
      zip.file(p, P.serialize(doc));
    }
    // Excel soll Formeln (z. B. Namen aus der Schülerliste) beim Öffnen neu rechnen
    const wbx = await zip.file("xl/workbook.xml").async("string");
    if (!/fullCalcOnLoad/.test(wbx)) {
      const neu = /<calcPr\b/.test(wbx) ? wbx.replace(/<calcPr\b/, '<calcPr fullCalcOnLoad="1"')
        : wbx.replace(/<\/workbook>/, '<calcPr fullCalcOnLoad="1"/></workbook>');
      zip.file("xl/workbook.xml", neu);
    }
    return zip.generateAsync({ type: "uint8array", compression: "DEFLATE", mimeType: "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet" });
  }

  global.XlsxPatch = { patchXlsx, colName, colNum, splitRef };
})(typeof window !== "undefined" ? window : globalThis);
