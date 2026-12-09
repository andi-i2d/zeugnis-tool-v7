// Erfundene Notenklasse 6c (Demo): Klassendaten-CSV mit Kopfnoten, Notenbuch und Sonderfällen
const fs = require('fs');
const out = process.argv[2];
const F = ['Religion', 'Ethik', 'Deutsch', 'Englisch', 'Mathematik', 'Gesellschaftslehre', 'Orientierungsangebot', 'Französisch', 'Sport', 'Musik', 'Bildende Kunst', 'Naturwissenschaften'];
const aufbau = (f) => /deutsch|englisch|mathe|franz/i.test(f) ? [['schriftlich', 2, [['KA 1', 1], ['KA 2', 1], ['KA 3', 1]]], ['mündlich', 1, [['mündlich 1', 1], ['mündlich 2', 1], ['Vokabeltest', 0.5]]]]
  : /sport/i.test(f) ? [['praktisch', 2, [['Leichtathletik', 1], ['Ballspiele', 1], ['Turnen', 1]]], ['Theorie', 1, [['Test', 1]]]]
  : /musik|kunst/i.test(f) ? [['praktisch', 1, [['Projekt 1', 1], ['Projekt 2', 1]]], ['mündlich', 1, [['mündlich', 1]]]]
  : [['schriftlich', 1, [['Test 1', 1], ['Test 2', 1]]], ['mündlich', 1, [['mündlich 1', 1], ['mündlich 2', 1]]]];
// [Nachname, Vorname, Rel/Ethik, Wahlfach, Grundnote, Mitarbeit, Benehmen, e, ue, Bemerkung]
const K = [
  ['Albers', 'Jonas', 'ev. Religion', 'Französisch', 2.0, '2', '1', 3, 0, ''],
  ['Bauer', 'Mila', 'kath. Religion', 'Orientierungsangebot', 3.0, '3', '2', 6, 0, ''],
  ['Çelik', 'Deniz', 'Ethik', 'Orientierungsangebot', 3.6, '4', '3', 12, 2, 'Deniz nahm an der Streitschlichter-AG teil. -/-'],
  ['Dietrich', 'Lea Marie', 'ev. Religion', 'Französisch', 1.3, '1', '1', 0, 0, 'Lea Marie vertrat die Klasse als Klassensprecherin. -/-'],
  ['Engel', 'Tim', 'kath. Religion', 'Orientierungsangebot', 4.2, '4', '4', 18, 4, ''],
  ['Fuchs', 'Hannah', 'Ethik', 'Französisch', 2.4, '2', '2', 2, 0, ''],
  ['Gashi', 'Arben', 'Ethik', 'Orientierungsangebot', 3.2, '3', '3', 5, 0, ''],
  ['Hartmann', 'Ole', 'ev. Religion', 'Orientierungsangebot', 2.8, '2', '3', 4, 1, ''],
  ['Ivanova', 'Sofia', 'Ethik', 'Französisch', 2.1, '1', '2', 1, 0, ''],
  ['Jansen', 'Luis', 'kath. Religion', 'Orientierungsangebot', 3.8, '3', '2', 9, 0, ''],
  ['Krüger', 'Emma', 'ev. Religion', 'Französisch', 1.8, '2', '1', 0, 0, ''],
  ['Lehmann', 'Ben', 'ev. Religion', 'Orientierungsangebot', 2.9, '3', '3', 7, 0, 'Ben ist vom Sportunterricht befreit (ärztliches Attest). -/-'],
  ['Mansour', 'Yara', 'Ethik', 'Orientierungsangebot', 3.3, '2', '2', 3, 0, 'Yara kam im Februar neu in die Klasse. -/-'],
  ['Neumann', 'Paula', 'kath. Religion', 'Französisch', 2.6, '2', '2', 2, 0, ''],
  ['Ozturk', 'Emir', 'Ethik', 'Orientierungsangebot', 4.6, '5', '3', 25, 6, ''],
  ['Peters', 'Clara', 'ev. Religion', 'Französisch', 1.6, '1', '1', 1, 0, ''],
  ['Quast', 'Felix', 'kath. Religion', 'Orientierungsangebot', 3.1, '3', '4', 8, 3, ''],
  ['Roth', 'Nele', 'ev. Religion', 'Französisch', 2.3, '2', '1', 4, 0, ''],
];
const gilt = (f, k) => /relig/i.test(f) ? !/ethik/i.test(k[2]) : /ethik/i.test(f) ? /ethik/i.test(k[2]) : /franz/i.test(f) ? /franz/i.test(k[3]) : /orient/i.test(f) ? /orient/i.test(k[3]) : true;
let seed = 42; const rnd = () => (seed = (seed * 16807) % 2147483647) / 2147483647;
const T = ['+', '', '', '-'];
const note = (b) => { const x = Math.min(6, Math.max(1, Math.round(b + (rnd() - 0.5) * 2.4))); const t = T[Math.floor(rnd() * 4)]; return (x === 1 && t === '+') || (x === 6 && t === '-') ? String(x) : x + t; };
const R = [['Name', 'Vorname', 'Fach', 'Nr', 'Bereich', 'Kompetenz', 'Wert'],
  ['', '', 'Klasse', '', '', 'Klasse', '6c'], ['', '', 'Klasse', '', '', 'Zeugnisart', 'Jahreszeugnis'], ['', '', 'Klasse', '', '', 'Schuljahr', '2026/27'],
  ['', '', 'Klasse', '', '', 'Bewertung', 'Noten'], ['', '', 'Klasse', '', '', 'Kopfnoten', 'Mitarbeit, Benehmen']];
F.forEach(f => aufbau(f).forEach(([g, gw, sp]) => { R.push(['', '', f, 'Teilbereich', g, '', gw]); sp.forEach(([s, w]) => R.push(['', '', f, 'Leistung', g, s, w])); }));
for (const k of K) {
  const p = [k[0], k[1]];
  R.push([...p, 'Stammdaten', '', '', 'Klasse', '6c'], [...p, 'Stammdaten', '', '', 'Rel/Ethik', k[2]], [...p, 'Stammdaten', '', '', 'Wahlfach', k[3]],
    [...p, 'Stammdaten', '', '', 'e (Halbjahr)', Math.round(k[7] / 2)], [...p, 'Stammdaten', '', '', 'ue (Halbjahr)', Math.round(k[8] / 2)],
    [...p, 'Stammdaten', '', '', 'e (Jahr)', k[7]], [...p, 'Stammdaten', '', '', 'ue (Jahr)', k[8]], [...p, 'Stammdaten', '', '', 'versp. (Jahr)', k[8] ? 2 : 0]);
  R.push([...p, 'Kopfnote', '', '', 'Mitarbeit', k[5]], [...p, 'Kopfnote', '', '', 'Benehmen', k[6]]);
  for (const f of F) {
    if (!gilt(f, k)) continue;
    if (k[0] === 'Lehmann' && f === 'Sport') { R.push([...p, f, 'Zeugnisnote', '', '', 'befreit']); continue; }
    aufbau(f).forEach(([g, gw, sp]) => sp.forEach(([s], i) => {
      if (k[0] === 'Mansour' && i === 0) return;               // Neuzugang: erste Leistungen fehlen
      if (k[0] === 'Engel' && f === 'Englisch' && s === 'KA 3') return; // Klassenarbeit versäumt
      R.push([...p, f, 'Note', g, s, note(k[4] + (/mathe/i.test(f) ? 0.3 : /sport|musik|kunst/i.test(f) ? -0.5 : 0))]);
    }));
  }
  if (k[0] === 'Ozturk') R.push([...p, 'Mathematik', 'Zeugnisnote', '', '', '4']); // pädagogische Note (berechnet 5)
  if (k[9]) R.push([...p, 'Zeugnisbemerkung', '', '', '', k[9]]);
}
const cell = (v) => { const s = String(v ?? ''); return /[;"\n]/.test(s) ? `"${s.replace(/"/g, '""')}"` : s; };
fs.writeFileSync(out, '﻿' + R.map(r => r.map(cell).join(';')).join('\r\n') + '\r\n');
console.log(R.length, 'Zeilen');
