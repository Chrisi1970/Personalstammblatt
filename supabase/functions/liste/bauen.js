// Baut die Excel-Liste aller Personalstammblaetter. Wird von index.ts benutzt.
export const GRUPPEN = [
  ['pdf', 'Personaldatenblatt'], ['pass', 'Pass / ID'], ['bewilligung', 'Bewilligung'],
  ['bank', 'Bankkarte'], ['ahv', 'AHV-Ausweis'], ['pid', 'Ausweis Partner/in'], ['pbew', 'Bewilligung Partner/in']
];
const erst = (o, keys) => { for (const k of keys) if (o && o[k]) return String(o[k]); return ''; };
const pad = n => String(n).padStart(2, '0');
function zeit(iso) {
  const d = new Date(iso);
  const f = new Intl.DateTimeFormat('de-CH', { timeZone: 'Europe/Zurich', day: '2-digit', month: '2-digit', year: 'numeric', hour: '2-digit', minute: '2-digit', hour12: false }).formatToParts(d);
  const g = t => f.find(x => x.type === t).value;
  return `${g('day')}.${g('month')}.${g('year')} ${g('hour')}:${g('minute')}`;
}
export async function bauen(ExcelJS, zeilen, link, jetztIso) {
  // Seiten pro Gruppe zaehlen
  const max = {};
  for (const z of zeilen) for (const p of (z.dateien || [])) {
    const n = p.split('/').pop(); const m = /^([a-z]+)-(\d+)\./.exec(n); if (!m) continue;
    max[m[1]] = Math.max(max[m[1]] || 0, +m[2]);
  }
  const gruppen = GRUPPEN.filter(([id]) => max[id] || ['pdf', 'pass', 'bewilligung', 'bank', 'ahv'].includes(id))
    .map(([id, label]) => ({ id, label, seiten: id === 'pdf' ? 1 : Math.max(max[id] || 0, 2) }));
  const wb = new ExcelJS.Workbook();
  const MONATE = ['Januar','Februar','März','April','Mai','Juni','Juli','August','September','Oktober','November','Dezember'];
  const monat = iso => { const f = new Intl.DateTimeFormat('de-CH', { timeZone: 'Europe/Zurich', month: 'numeric', year: 'numeric' }).formatToParts(new Date(iso));
    return { m: +f.find(x => x.type === 'month').value, y: +f.find(x => x.type === 'year').value }; };
  let links = 0;
  const gruppen_ = gruppen;
  const blatt = async (name, titel, liste) => { links += await blattBauen(wb, name, titel, liste, gruppen_, link, jetztIso); };
  await blatt('Alle', 'AAAB Personalstammblätter · alle Einträge', zeilen);
  const reihe = [];
  for (const z of zeilen) { const { m, y } = monat(z.eingegangen_am); const k = y * 100 + m; if (!reihe.find(r => r.k === k)) reihe.push({ k, m, y }); }
  reihe.sort((p, q) => q.k - p.k);
  for (const r of reihe) await blatt(MONATE[r.m - 1] + ' ' + r.y, 'AAAB Personalstammblätter · Eingang ' + MONATE[r.m - 1] + ' ' + r.y,
    zeilen.filter(z => { const x = monat(z.eingegangen_am); return x.m === r.m && x.y === r.y; }));
  return { buffer: await wb.xlsx.writeBuffer(), zeilen: zeilen.length, links, blaetter: wb.worksheets.map(w => w.name) };
}
async function blattBauen(wb, name, titel, zeilen, gruppen, link, jetztIso) {
  const ws = wb.addWorksheet(name, { views: [{ state: 'frozen', xSplit: 4, ySplit: 5, showGridLines: false }] });
  const A = 'Arial', BLAU = 'FF1F5FAE';
  ws.getCell('A1').value = titel; ws.getCell('A1').font = { name: A, size: 16, bold: true, color: { argb: 'FF14243A' } };
  ws.getCell('A2').value = `Stand ${zeit(jetztIso)} · Quelle Supabase, Tabelle einsendungen · Auf «öffnen» klicken, das Dokument öffnet sich im Browser und lässt sich dort speichern.`;
  ws.getCell('A2').font = { name: A, size: 9, color: { argb: 'FF5A6B80' } };
  const kopf = ['Eingang', 'Eintritt per', 'Vorname', 'Nachname', 'Probetag in', 'Sprache', 'WhatsApp', 'E-Mail', 'Noch offen'];
  const r0 = 4;
  kopf.forEach((h, i) => { ws.getCell(r0, i + 1).value = h; ws.mergeCells(r0, i + 1, r0 + 1, i + 1); });
  let c = kopf.length + 1;
  for (const g of gruppen) {
    ws.getCell(r0, c).value = g.label; if (g.seiten > 1) ws.mergeCells(r0, c, r0, c + g.seiten - 1);
    for (let i = 0; i < g.seiten; i++) ws.getCell(r0 + 1, c + i).value = g.seiten > 1 ? 'Seite ' + (i + 1) : 'Datei';
    c += g.seiten;
  }
  const ncol = c - 1;
  for (const rr of [r0, r0 + 1]) for (let k = 1; k <= ncol; k++) {
    const z = ws.getCell(rr, k); z.font = { name: A, bold: true, size: 10, color: { argb: 'FFFFFFFF' } };
    z.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: BLAU } }; z.alignment = { horizontal: 'center', vertical: 'middle', wrapText: true };
  }
  let r = r0 + 2, links = 0;
  for (const z of zeilen) {
    const pa = (z.angaben || {})['Persönliche Angaben'] || {};
    const werte = [zeit(z.eingegangen_am), z.eintritt || '', z.vorname || '', z.nachname || '',
      erst(pa, ['Probetag war in', 'El día del juicio fue en', 'Gewünschter Arbeitsort']), z.sprache || '',
      erst(pa, ['WhatsApp-Nummer', 'Número de WhatsApp']), erst(pa, ['E-Mail', 'correo electrónico']), z.offene_punkte || '–'];
    werte.forEach((v, i) => {
      const cell = ws.getCell(r, i + 1); cell.value = v;
      const offen = i === 8 && z.offene_punkte;
      cell.font = { name: A, size: 10, bold: !!offen, color: { argb: offen ? 'FF9A4A00' : 'FF14243A' } };
      cell.alignment = { vertical: 'top', wrapText: i === 8 };
    });
    let k = kopf.length + 1;
    const dat = z.dateien || [];
    for (const g of gruppen) for (let i = 1; i <= g.seiten; i++, k++) {
      const cell = ws.getCell(r, k);
      const p = dat.find(x => { const n = x.split('/').pop(); return n.startsWith(g.id + '-' + i + '.'); });
      if (p) { cell.value = { text: 'öffnen', hyperlink: await link(p) }; cell.font = { name: A, size: 10, color: { argb: BLAU }, underline: true }; links++; }
      else { cell.value = '–'; cell.font = { name: A, size: 10, color: { argb: 'FFB0B8C4' } }; }
      cell.alignment = { horizontal: 'center', vertical: 'top' };
    }
    for (let q = 1; q <= ncol; q++) ws.getCell(r, q).border = { bottom: { style: 'thin', color: { argb: 'FFD5DEE9' } } };
    r++;
  }
  [16, 12, 14, 15, 12, 12, 17, 30, 42].forEach((w, i) => ws.getColumn(i + 1).width = w);
  for (let q = 10; q <= ncol; q++) ws.getColumn(q).width = 12;
  ws.autoFilter = { from: { row: r0 + 1, column: 1 }, to: { row: Math.max(r - 1, r0 + 1), column: ncol } };
  ws.getCell(r + 1, 1).value = 'Hinweis. Jeder Link gilt für genau ein Dokument. Diese Datei enthält Personendaten, bitte intern speichern und nicht weiterleiten.';
  ws.getCell(r + 1, 1).font = { name: A, size: 9, italic: true, color: { argb: 'FF5A6B80' } };
  ws.getCell('A3').value = zeilen.length + (zeilen.length === 1 ? ' Eintrag' : ' Einträge');
  ws.getCell('A3').font = { name: A, size: 10, bold: true, color: { argb: 'FF14243A' } };
  return links;
}
