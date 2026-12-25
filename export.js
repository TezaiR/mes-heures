// Excel export in the layout of the family's own spreadsheet: Totaux, Clients, one sheet per month,
// then "Détails" and "Fiches clients" (everything the layout has no column for; used by Restaurer).
// Style numbers (s) come from that spreadsheet's styles.xml, shipped in modele.js.
(() => {
const M = ['Janvier', 'Février', 'Mars', 'Avril', 'Mai', 'Juin', 'Juillet', 'Août', 'Septembre', 'Octobre', 'Novembre', 'Décembre'];
const D = ['Dimanche', 'Lundi', 'Mardi', 'Mercredi', 'Jeudi', 'Vendredi', 'Samedi'];
const X = s => String(s).replace(/[\x00-\x08\x0B\x0C\x0E-\x1F]/g, '').replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;').replace(/"/g, '&quot;');
const col = i => String.fromCharCode(65 + i);
const NS = 'xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"';
const HEAD = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>';

// cell: null (nothing), [style], [style, value], [style, cachedValue, formula]
function cell(ref, c) {
  if (!c) return '';
  const [s, v, f] = c, a = `r="${ref}" s="${s || 0}"`;
  if (f) return typeof v === 'number' ? `<c ${a}><f>${X(f)}</f><v>${v}</v></c>` : `<c ${a} t="str"><f>${X(f)}</f><v>${X(v ?? '')}</v></c>`;
  if (v === undefined || v === '') return `<c ${a}/>`;
  return typeof v === 'number' ? `<c ${a}><v>${v}</v></c>` : `<c ${a} t="inlineStr"><is><t xml:space="preserve">${X(v)}</t></is></c>`;
}
function sheetXml({ rows, widths, merge, tall, extra = '' }) {
  return `${HEAD}<worksheet ${NS}><sheetViews><sheetView workbookViewId="0"/></sheetViews><sheetFormatPr defaultRowHeight="15"/>` +
    `<cols>${widths.map((w, i) => `<col min="${i + 1}" max="${i + 1}" width="${w}" customWidth="1"/>`).join('')}</cols><sheetData>` +
    rows.map((r, i) => `<row r="${i + 1}"${i === 0 && tall ? ` ht="${tall}" customHeight="1"` : ''}>${(r || []).map((c, j) => cell(col(j) + (i + 1), c)).join('')}</row>`).join('') +
    `</sheetData>${merge ? `<mergeCells count="1"><mergeCell ref="${merge}"/></mergeCells>` : ''}${extra}<pageMargins left="0.5" right="0.5" top="0.75" bottom="0.75" header="0.3" footer="0.3"/></worksheet>`;
}

// data: app entries. minutes(e): duration of one entry. Returns the xlsx file as a Uint8Array.
function build({ data, clients, year, minutes, modele }) {
  const hours = m => Math.round(m / 60 * 100) / 100;
  const names = clients.map(c => c.n), slots = Math.max(60, names.length), last = 5 + slots; // client list: A6..A<last>
  const perClient = {};

  // month sheets: every day, same layout every year (February always has 29 lines)
  const months = M.map((name, m) => {
    const rows = [['N° jour', 'Jour', 'Client 1', 'Heures 1', 'Client 2', 'Heures 2', 'Client 3', 'Heures 3', 'Client 4', 'Heures 4', 'Total jour'].map(t => [17, t])];
    let sum = 0, listed = 0;
    for (let d = 1; d <= [31, 29, 31, 30, 31, 30, 31, 31, 30, 31, 30, 31][m]; d++) {
      const date = `${year}-${String(m + 1).padStart(2, '0')}-${String(d).padStart(2, '0')}`, wd = new Date(year, m, d).getDay();
      const list = data.filter(x => x.d === date);
      const dayName = d <= new Date(year, m + 1, 0).getDate() ? D[wd] : '—';
      const by = new Map(); // hours per client that day
      for (const x of list.filter(x => !x.t)) by.set(x.c || '', (by.get(x.c || '') || 0) + minutes(x));
      const slot = [...by].map(([c, mn]) => ({ c: c || 'Sans client', h: hours(mn) }));
      for (const c of new Set(list.filter(x => x.t).map(x => x.m || { maladie: 'Maladie', repos: 'Repos / congé', client: 'CP CLIENT' }[x.t]))) slot.push({ c }); // x.m: her own wording, e.g. "CP"
      for (const s of slot) if (s.h) perClient[s.c] = (perClient[s.c] || 0) + s.h;
      do { // a second line for the same day when there are more than 4 clients
        const part = slot.splice(0, 4), n = rows.length + 1, tot = part.reduce((t, s) => t + (s.h || 0), 0);
        const r = [[18, d], [listed++ % 2 ? 21 : 19, dayName, `IF(OR(A${n}="",Annee=""),"",IF(A${n}>DAY(DATE(Annee,${m + 2},0)),"—",CHOOSE(WEEKDAY(DATE(Annee,${m + 1},A${n}),2),"Lundi","Mardi","Mercredi","Jeudi","Vendredi","Samedi","Dimanche")))`]];
        for (let i = 0; i < 4; i++) r.push([14, part[i]?.c], [16, part[i]?.h]);
        r.push([20, tot ? Math.round(tot * 100) / 100 : '', `IF(COUNT(D${n},F${n},H${n},J${n})=0,"",SUM(D${n},F${n},H${n},J${n}))`]);
        rows.push(r); sum += tot;
      } while (slot.length);
    }
    const end = rows.length; sum = Math.round(sum * 100) / 100;
    rows.push([null, null, null, null, null, null, null, null, null, [12, 'Total mois'], [22, sum, `SUM(K2:K${end})`]]);
    return { name, end, sum, rows };
  });
  const lists = m => `<dataValidations count="1"><dataValidation type="list" allowBlank="1" showErrorMessage="0" sqref="C2:C${m.end} E2:E${m.end} G2:G${m.end} I2:I${m.end}"><formula1>Clients_Liste</formula1></dataValidation></dataValidations>`;
  const clientSum = i => months.map(m => ['CD', 'EF', 'GH', 'IJ'].map(([c, h]) => `SUMIF('${m.name}'!${c}2:${c}${m.end},Clients!A${i},'${m.name}'!${h}2:${h}${m.end})`).join('+')).join('+');
  const totalOf = n => Math.round((perClient[n] || 0) * 100) / 100;
  const usual = c => { if (!c.s) return ''; const mn = minutes({ s: c.s, e: c.e, p: c.p || 0 }); return mn ? hours(mn) : ''; };

  const cl = [[[10, 'CLIENTS & PARAMÈTRES'], [10]], [], [[12, 'Année'], [13, year]], [], [[2, 'Client'], [2, 'Total heures'], [2, 'Heures par jour']]];
  for (let i = 0; i < slots; i++) {
    const n = i + 6, c = clients[i];
    cl.push([[14, c?.n], [6, c ? totalOf(c.n) : '', `IF(A${n}="","",${clientSum(n)})`], [15, c ? usual(c) : '']]);
  }
  cl.push([], [[9, 'Ajoutez vos clients dans la colonne A, à la suite et sans ligne vide. Ils alimentent les listes déroulantes des feuilles mensuelles.']]);

  const year_ = Math.round(months.reduce((t, m) => t + m.sum, 0) * 100) / 100;
  const tot = [[[10, 'TOTAUX GLOBAUX — SUIVI DES HEURES'], [10], [10], [10], [10]], [], [[2, 'Mois'], [2, 'Heures'], null, [2, 'Client'], [2, 'Heures']]];
  for (let i = 0; i < Math.max(slots, 13); i++) {
    const r = tot.length + 1, odd = i % 2;
    const left = i < 12 ? [[odd ? 5 : 3, M[i]], [odd ? 6 : 4, months[i].sum, `SUM('${M[i]}'!K2:K${months[i].end})`], null]
      : i === 12 ? [[7, 'Total annuel'], [8, year_, 'SUM(B4:B15)'], null] : [null, null, null];
    if (i < slots) {
      const c = clients[i], a = `Clients!A${i + 6}`;
      left.push([odd ? 5 : 3, c?.n || '', `IF(${a}="","",${a})`], [odd ? 6 : 4, c ? totalOf(c.n) : '', `IF(${a}="","",Clients!B${i + 6})`]);
    }
    tot[r - 1] = left;
  }
  const endC = tot.length; // last client line
  tot.push([null, null, null, [7, 'Total'], [8, Math.round(names.reduce((t, n) => t + totalOf(n), 0) * 100) / 100, `SUM(E4:E${endC})`]], [],
    [[9, "Totaux automatiques. Les heures de chaque client sont cumulées sur l'année, tous mois et tous créneaux confondus."]]);

  // everything, all years, readable and restorable
  const table = (head, rows) => [head.map(t => [2, t]), ...rows.map(r => r.map(v => [1, v]))];
  const fr = d => d.split('-').reverse().join('/');
  const details = table(['Date', 'Type', 'Client', 'Arrivée', 'Départ', 'Pause (min)', 'Heures', 'Kilomètres', 'Commentaire'],
    [...data].sort((a, b) => (a.d + (a.s || '')).localeCompare(b.d + (b.s || ''))).map(x => [fr(x.d), x.t ? { repos: 'Repos / congé', maladie: 'Maladie', client: 'CP client' }[x.t] : 'Travail',
      x.c || '', x.s || '', x.e || '', x.t ? '' : x.p || 0, x.t ? '' : hours(minutes(x)), x.t ? '' : x.k || 0, x.m || '']));
  const fiches = table(['Nom', 'Adresse', 'Arrivée habituelle', 'Départ habituel', 'Pause (min)', 'Kilomètres', 'Commentaire'],
    clients.map(c => [c.n, c.a || '', c.s || '', c.e || '', c.p || 0, c.k || 0, c.m || '']));

  // leave and sick days per month, next to the client table (G3:I16)
  const KINDS = [ // wordings counted as leave, then as sick days: [COUNTIF criteria, same test in JS]
    [['Repos*', 'CP*', 'Congé*', '*Noel*', '*Noël*', '*férié*', 'visite*'], /^(repos|cp|congé|visite)|no[eë]l|férié/i],
    [['*maladie*'], /maladie/i]];
  const put = (row, cells) => { const line = tot[row - 1] ||= []; while (line.length < 6) line.push(null); line.length = 6; line.push(...cells); };
  put(3, [[2, 'Mois'], [2, 'Repos / congé'], [2, 'Maladie']]);
  const sums = [0, 0];
  months.forEach((m, i) => put(4 + i, [[i % 2 ? 5 : 3, m.name], ...KINDS.map(([words, re], k) => {
    const v = m.rows.slice(1, m.end).reduce((t, r) => t + [2, 4, 6, 8].filter(j => !r[j + 1]?.[1] && re.test(r[j]?.[1] || '') && !/^cp client/i.test(r[j][1])).length, 0); sums[k] += v;
    return [i % 2 ? 6 : 4, v, words.map(w => `COUNTIF('${m.name}'!C2:J${m.end},"${w}")`).join('+') + (k ? '' : `-COUNTIF('${m.name}'!C2:J${m.end},"CP CLIENT*")`)]; // client away: not her leave
  })]));
  put(16, [[7, 'Total jours'], [8, sums[0], 'SUM(H4:H15)'], [8, sums[1], 'SUM(I4:I15)']]);

  const sheets = [
    { name: 'Totaux', rows: tot, widths: [14.9, 12.7, 3.1, 27.4, 12.7, 3.1, 14.9, 16, 12], merge: 'A1:E1', tall: 25.5 },
    { name: 'Clients', rows: cl, widths: [29.6, 13.6, 16.6], merge: 'A1:B1', tall: 25.5 },
    ...months.map(m => ({ name: m.name, rows: m.rows, widths: [8.4, 11.6, 18, 9.6, 18, 9.6, 18, 9.6, 18, 9.6, 11.6], tall: 21.75, extra: lists(m) })),
    { name: 'Détails', rows: details, widths: [12, 14, 22, 9, 9, 12, 9, 12, 45] },
    { name: 'Fiches clients', rows: fiches, widths: [24, 36, 18, 16, 12, 12, 45] },
  ];
  const T = 'application/vnd.openxmlformats-officedocument.', R = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
  const rel = (id, type, target) => `<Relationship Id="rId${id}" Type="${R}/${type}" Target="${target}"/>`;
  const rels = l => `${HEAD}<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">${l}</Relationships>`;
  const n = sheets.length;
  return zip({
    '[Content_Types].xml': `${HEAD}<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/xl/workbook.xml" ContentType="${T}spreadsheetml.sheet.main+xml"/><Override PartName="/xl/styles.xml" ContentType="${T}spreadsheetml.styles+xml"/><Override PartName="/xl/theme/theme1.xml" ContentType="${T}theme+xml"/>${sheets.map((_, i) => `<Override PartName="/xl/worksheets/sheet${i + 1}.xml" ContentType="${T}spreadsheetml.worksheet+xml"/>`).join('')}</Types>`,
    '_rels/.rels': rels(rel(1, 'officeDocument', 'xl/workbook.xml')),
    'xl/workbook.xml': `${HEAD}<workbook ${NS} xmlns:r="${R}"><bookViews><workbookView/></bookViews><sheets>${sheets.map((s, i) => `<sheet name="${s.name}" sheetId="${i + 1}" r:id="rId${i + 1}"/>`).join('')}</sheets><definedNames><definedName name="Annee">Clients!$B$3</definedName><definedName name="Clients_Liste">OFFSET(Clients!$A$6,0,0,MAX(1,COUNTA(Clients!$A$6:$A$${last})),1)</definedName></definedNames><calcPr fullCalcOnLoad="1"/></workbook>`,
    'xl/_rels/workbook.xml.rels': rels(sheets.map((_, i) => rel(i + 1, 'worksheet', `worksheets/sheet${i + 1}.xml`)).join('') + rel(n + 1, 'styles', 'styles.xml') + rel(n + 2, 'theme', 'theme/theme1.xml')),
    'xl/styles.xml': modele.styles,
    'xl/theme/theme1.xml': modele.theme,
    ...Object.fromEntries(sheets.map((s, i) => [`xl/worksheets/sheet${i + 1}.xml`, sheetXml(s)])),
  });
}

// minimal zip writer, files stored uncompressed
function zip(files) {
  const table = Array.from({ length: 256 }, (_, n) => { for (let k = 0; k < 8; k++) n = n & 1 ? 0xedb88320 ^ (n >>> 1) : n >>> 1; return n >>> 0; });
  const crc = b => { let c = ~0; for (const x of b) c = table[(c ^ x) & 255] ^ (c >>> 8); return ~c >>> 0; };
  const enc = new TextEncoder(), parts = [], dir = [];
  const le = list => Uint8Array.from(list.flatMap(([v, n]) => Array.from({ length: n }, (_, i) => (v >>> (8 * i)) & 255)));
  let off = 0;
  for (const [path, text] of Object.entries(files)) {
    const name = enc.encode(path), body = enc.encode(text);
    const common = [[20, 2], [0x800, 2], [0, 2], [0, 2], [0x21, 2], [crc(body), 4], [body.length, 4], [body.length, 4], [name.length, 2], [0, 2]];
    const local = le([[0x04034b50, 4], ...common]);
    dir.push(le([[0x02014b50, 4], [20, 2], ...common, [0, 2], [0, 2], [0, 2], [0, 4], [off, 4]]), name);
    parts.push(local, name, body); off += local.length + name.length + body.length;
  }
  const size = dir.reduce((t, b) => t + b.length, 0), count = dir.length / 2;
  const all = [...parts, ...dir, le([[0x06054b50, 4], [0, 2], [0, 2], [count, 2], [count, 2], [size, 4], [off, 4], [0, 2]])];
  const out = new Uint8Array(all.reduce((t, b) => t + b.length, 0));
  all.reduce((p, b) => (out.set(b, p), p + b.length), 0);
  return out;
}
window.buildSuivi = build;
})();
