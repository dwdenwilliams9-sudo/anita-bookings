/* Excel in, Excel out, invoice and statement files */
'use strict';
const cellV = c => { let v = c && c.value; if (v && typeof v === 'object' && !(v instanceof Date)) v = 'result' in v ? v.result : v.richText ? v.richText.map(t => t.text).join('') : 'text' in v ? v.text : v.formula || v.sharedFormula ? 0 : null; return v && typeof v === 'object' && !(v instanceof Date) ? null : v ?? null; };
const xD = v => v instanceof Date ? v.getUTCFullYear() + '-' + pad(v.getUTCMonth() + 1) + '-' + pad(v.getUTCDate()) : '';
const txt = v => v instanceof Date ? dmy(xD(v)) : norm(v);

/* Read an Anita Bookings workbook (or an export of this app) and list what is new. Nothing is saved here. */
async function readWorkbook(buf) {
  await lib('exceljs.min.js');
  const wb = new ExcelJS.Workbook(); await wb.xlsx.load(buf);
  const sh = n => wb.worksheets.find(w => key(w.name) === key(n));
  const R = { b: [], c: [], up: {}, g: [], skipped: 0, total: 0, checks: {} };
  const ds = sh('DATA (Corrected)'); if (!ds) throw Error('No sheet named “DATA (Corrected)” in this workbook.');
  const names = {}; live('c').forEach(c => names[fold(c.n)] = c);
  const addC = (n, o = {}) => { n = norm(n); const k = fold(n); if (!n || k === 'type here new name and surname') return null; if (!names[k]) { const c = { id: 'c' + hash(key(n)), n, gn: '', g: '', no: '', ct: '', rt: '', vn: '', em: '', ph: '', a: ['', '', ''], ...o }; names[k] = c; R.c.push(c); return c; }
    const c = names[k], add = Object.entries(o).filter(([f, v]) => f !== 'a' && f !== 'org' && v && !c[f]);           // known client: fill in only what is still blank
    if (add.length) { const n = R.c.includes(c) ? c : R.up[c.id] = { ...c }; add.forEach(([f, v]) => n[f] = v); names[k] = n; }
    return names[k]; };
  const cl = sh('List of Clients'); if (cl) {
    const ch = {}; cl.getRow(1).eachCell((c, n) => ch[key(cellV(c))] = n); const ca = (r, h) => ch[key(h)] ? txt(cellV(r.getCell(ch[key(h)]))) : '';
    cl.eachRow((r, n) => n > 1 && addC(txt(cellV(r.getCell(1))), { gn: ca(r, 'GROUP CLIENT NUMBER'), g: ca(r, 'GROUP CLIENT DESCRIPTION'), no: ca(r, 'CLIENT NUMBER'), ct: ca(r, 'CLIENT TYPE'), rt: ca(r, 'RATE TYPE'), vn: ca(r, 'CLIENT VAT NUMBER'), em: ca(r, 'EMAIL'), ph: ca(r, 'PHONE'), ma: ca(r, 'MEDICAL AID'), mp: ca(r, 'MEDICAL AID PLAN'), mn: ca(r, 'MEDICAL AID NUMBER') }));
  }
  const head = {}; ds.getRow(1).eachCell((c, n) => head[key(cellV(c))] = n);
  const at = (r, h) => head[key(h)] ? cellV(r.getCell(head[key(h)])) : null;
  if (!head['date of session'] || !head['client description']) throw Error('The DATA (Corrected) headings are not as expected.');
  const seen = {};
  ds.eachRow((r, n) => {
    if (n === 1) return; const d = xD(at(r, 'DATE OF SESSION')), name = txt(at(r, 'CLIENT DESCRIPTION')); if (!d || !name) return;
    R.total++;
    const own = txt(at(r, 'BOOKING ID')), l = COLS.map(c => [c[0], num(at(r, c[1]))]).filter(x => x[1]).map(([c, a]) => ({ c, q: 1, r: a }));
    const sig = [d, key(name), ...l.map(x => x.c + x.r), num(at(r, 'Combo Amount')), num(at(r, 'Total to Pay'))].join('|'); seen[sig] = (seen[sig] || 0) + 1;
    const id = own || d.slice(0, 7).replace('-', '') + '-' + hash(sig + '|' + seen[sig]);
    const c = addC(name, { gn: txt(at(r, 'GROUP CLIENT NUMBER')), g: txt(at(r, 'GROUP CLIENT DESCRIPTION')), no: txt(at(r, 'CLIENT NUMBER')), vn: txt(at(r, 'CLIENT VAT NUMBER')), em: txt(at(r, 'EMAIL')), ph: txt(at(r, 'PHONE')), ma: txt(at(r, 'MEDICAL AID')), mp: txt(at(r, 'MEDICAL AID PLAN')), mn: txt(at(r, 'MEDICAL AID NUMBER')) });
    if (S.b[id]) { R.skipped++; return; }
    const rawPay = at(r, 'Total to Pay'), pay = typeof rawPay === 'number' ? rawPay : null, pd = num(at(r, 'Paid')), ca = at(r, 'Combo Amount'), tv = num(at(r, 'Total')), o = num(at(r, 'Total Outstanding'));
    const meth = ['Card', 'EFT', 'Cash', 'Vital'].find(m => norm(at(r, m))) || (norm(at(r, 'PAID ON ACCOUNT')) ? 'On Account' : norm(at(r, 'PAID BY MEDICAL AID')) ? 'Medical Aid' : ''), t = txt(at(r, 'START TIME')), e = txt(at(r, 'END TIME'));
    const b = { id, d, t: /^\d\d:\d\d$/.test(t) ? t : '', e: /^\d\d:\d\d$/.test(e) ? e : '', py: txt(at(r, 'PHYSIO')), cl: c.n, ct: txt(at(r, 'CLIENT TYPE')), rt: txt(at(r, 'RATE TYPE')), l, co: num(ca) || null, cc: txt(at(r, 'Combo Comment')) || (typeof ca === 'string' ? norm(ca) : ''), pay, pd, m: meth, rd: xD(at(r, 'Date of Receipt')), rn: txt(at(r, 'Receipt Number')).replace(/^`$/, ''), inv: txt(at(r, 'Invoice Number')), st: key(at(r, 'STATUS')) === 'cancelled' ? 'x' : '', h: 1, xo: 0, row: n, by: txt(at(r, 'BOOKED BY')).replace(/^Workbook$/, ''), at: unwall(at(r, 'BOOKED ON')), mb: txt(at(r, 'LAST CHANGED BY')), ma: unwall(at(r, 'LAST CHANGED ON')) };
    if (b.st !== 'x') { b.xo = r2(o - (num(pay) - pd)); if (Math.abs(b.xo) < .005) b.xo = 0; }
    if (Math.abs(tv - lineSum(b)) > .005) b.tv = tv;
    R.b.push(b);
  });
  const ph = sh('List Of Physio'); if (ph) { const v = []; ph.eachRow((r, n) => n > 1 && txt(cellV(r.getCell(1))) && v.push(txt(cellV(r.getCell(1))))); if (v.length) R.g.push({ id: 'physios', v }); }
  const sv = sh('List of Services');
  if (sv) {
    const v = []; sv.eachRow((r, n) => {
      const g = i => cellV(r.getCell(i)), nm = norm(g(1)); if (n === 1 || !nm || !num(g(4))) return;
      const ap = norm(g(7)); v.push({ id: 's' + (n - 1), n: nm, f: norm(g(2)) || 'PER SESSION', cat: norm(g(3)), r: g(4), d: parseInt(g(5)) || 45, q: norm(g(6)) || Q3, ap, c: colFor(nm), rule: /holiday|saturday/i.test(ap) ? 'after' : /mon-fri/i.test(ap) ? 'normal' : 'all' });
    }); if (v.length) R.g.push({ id: 'services', v });
  }
  const iv = wb.worksheets.find(w => key(w.name) === 'vital invoice');
  if (iv) {
    const g = a => txt(cellV(iv.getCell(a)));
    if (g('H26')) R.g.push({ id: 'letter', v: { left: ['B3', 'B4', 'B5'].map(g), right: ['E3', 'E4', 'E5', 'E6', 'E7'].map(g), bank: ['H26', 'H27', 'H28', 'H29'].map(g), foot: ['B31', 'B32', 'B33'].map(g) } });
    const bt = g('B14'); if (bt && !names[fold(bt)]) addC(bt, { a: [g('B10'), g('B11'), g('B15')], vn: g('C16'), org: 1 });
  }
  return R;
}
function applyImport(R) {
  if (R.c.length) put('c', R.c, 1);
  if (Object.keys(R.up).length) put('c', Object.values(R.up));
  R.g.forEach(r => { const o = cfg(r.id); if (!o || (Array.isArray(o) && !o.length)) setCfg(r.id, r.v, 1); });
  if (R.b.length) put('b', R.b, 1);
  audit({ ac: 'Workbook loaded', det: `${R.b.length} new sessions, ${R.c.length} new clients` });
}
/* Rows of the original workbook whose figures do not agree with each other. */
const CHECKS = {
  xo: ['The workbook’s Outstanding is not Total to Pay less Paid', b => b.h && b.xo], nopay: ['Services recorded but no Total to Pay', b => b.h && b.st !== 'x' && b.pay == null && lineSum(b) > 0],
  over: ['Paid more than Total to Pay', b => out(b) < -.005], tv: ['Total differs from the sum of the services', b => b.tv != null]
};

const PETROL = 'FF0F4761', ORANGE = 'FFC04F15', R0 = '"R"#,##0.00;[Red]\\-"R"#,##0.00';
const fill = c => ({ type: 'pattern', pattern: 'solid', fgColor: { argb: c } });
const thin = { style: 'thin' }, hair = { style: 'hair' }, boxB = { top: thin, left: thin, bottom: thin, right: thin };
/* Standing print settings for large data sheets: A4 landscape, fit to width, narrow margins, 80% zoom. */
function bigSheet(ws, last) {
  ws.pageSetup = { paperSize: 9, orientation: 'landscape', fitToPage: true, fitToWidth: 1, fitToHeight: 0, margins: { left: .315, right: .315, top: .354, bottom: .354, header: .315, footer: .315 }, printTitlesRow: '1:1', printArea: last };
  ws.headerFooter = { oddFooter: '&L&A&RPage &P of &N' };
}
const wall = ms => { if (!ms) return null; const d = new Date(ms); return new Date(Date.UTC(d.getFullYear(), d.getMonth(), d.getDate(), d.getHours(), d.getMinutes())); };
const unwall = v => v instanceof Date ? new Date(v.getUTCFullYear(), v.getUTCMonth(), v.getUTCDate(), v.getUTCHours(), v.getUTCMinutes()).getTime() : 0;
async function exportWorkbook(list, label, whole) {
  await lib('exceljs.min.js');
  const wb = new ExcelJS.Workbook(); wb.creator = 'Anita van der Lingen Physiotherapy'; wb.calcProperties = { fullCalcOnLoad: true };
  const ws = wb.addWorksheet('DATA (Corrected)', { views: [{ state: 'frozen', ySplit: 1, zoomScale: 80 }] });
  const H = ['DATE OF SESSION', 'GROUP CLIENT NUMBER', 'GROUP CLIENT DESCRIPTION', 'CLIENT NUMBER', 'CLIENT TYPE', 'RATE TYPE', 'CLIENT DESCRIPTION', 'CLIENT VAT NUMBER', 'EMAIL', 'PHONE', ...COLS.map(c => c[1]), 'Total', 'Combo Amount', 'Combo Comment', 'Total to Pay', 'Invoice Number', 'Paid', 'Total Outstanding', 'Card', 'EFT', 'Cash', 'Vital', 'Date of Receipt', 'Receipt Number', 'START TIME', 'END TIME', 'PHYSIO', 'STATUS', 'BOOKING ID', 'BOOKED BY', 'BOOKED ON', 'LAST CHANGED BY', 'LAST CHANGED ON', 'MEDICAL AID', 'MEDICAL AID PLAN', 'MEDICAL AID NUMBER', 'PAID ON ACCOUNT', 'PAID BY MEDICAL AID'];
  const W = [12, 12, 18, 12, 11, 16, 24, 14, 22, 14, 12, 12, 15, 15, 16, 10, 9, 9, 9, 9, 9, 11, 10, 14, 11, 15, 11, 12, 6, 6, 6, 6, 12, 16, 8, 8, 12, 11, 20, 13, 17, 13, 17, 20, 18, 18, 12, 12];
  ws.columns = W.map(width => ({ width }));
  const h = ws.addRow(H); h.height = 58; h.eachCell(c => { c.font = { name: 'Aptos Narrow', size: 11, bold: true }; c.fill = fill('FF83CAEB'); c.border = boxB; c.alignment = { wrapText: true, vertical: 'middle', horizontal: 'center' }; });
  const M = {}; live('c').forEach(c => M[key(c.n)] = c);
  list = [...list].sort((a, b) => a.d < b.d ? -1 : a.d > b.d ? 1 : (a.t || '').localeCompare(b.t || '') || a.cl.localeCompare(b.cl));
  const utc = s => s ? new Date(s + 'T00:00:00Z') : null;
  list.forEach((b, i) => {
    const n = i + 2, c = M[key(b.cl)] || {}, amt = COLS.map(([k]) => { const v = b.l.filter(l => l.c === k).reduce((t, l) => t + l.q * l.r, 0); return v || null; });
    const x = b.st === 'x', tot = r2(amt.reduce((t, v) => t + (v || 0), 0));
    const pf = b.pay == null ? null : x ? 0 : b.h ? b.pay : b.co ? { formula: 'W' + n, result: b.pay } : { formula: 'V' + n, result: b.pay };
    ws.addRow([utc(b.d), c.gn, c.g, c.no, b.ct, b.rt, b.cl, c.vn, c.em, c.ph, ...amt, b.tv != null ? b.tv : { formula: `SUM(K${n}:U${n})`, result: tot }, b.co, b.cc, pf, invNo(b), b.pd || null,
      { formula: `Y${n}-AA${n}`, result: out(b) }, ...['Card', 'EFT', 'Cash', 'Vital'].map(m => b.m === m ? 'Yes' : null), utc(b.rd), b.rn, b.t, b.e, b.py, x ? 'Cancelled' : 'Booked', b.id, b.by || (b.h ? 'Workbook' : null), wall(b.at), b.mb, wall(b.ma), c.ma, c.mp, c.mn, b.m === 'On Account' ? 'Yes' : null, b.m === 'Medical Aid' ? 'Yes' : null].map(v => v === '' || v === undefined ? null : v));
  });
  const N = list.length + 1;
  [1, 33].forEach(k => ws.getColumn(k).numFmt = 'dd/mm/yyyy'); for (let k = 11; k <= 28; k++) if (k !== 24 && k !== 26) ws.getColumn(k).numFmt = R0;
  ws.eachRow((r, n) => n > 1 && (r.font = { name: 'Aptos Narrow', size: 11 })); [41, 43].forEach(k => ws.getColumn(k).numFmt = 'dd/mm/yyyy hh:mm'); ws.autoFilter = `A1:AV${N}`; bigSheet(ws, `A1:AV${N}`);

  const st = wb.addWorksheet('Statement', { views: [{ state: 'frozen', ySplit: 1, zoomScale: 80 }] });
  st.columns = [26, 15, 18, 8, 8, 8, 9, 9, 8, 14, 15, 15, 17].map(width => ({ width }));
  st.addRow(['CLIENT DESCRIPTION', 'Invoice Number', 'Receipt Number', ...METHODS, 'Date of Receipt', 'Sum of Total to Pay', 'Sum of Paid', 'Sum of Total Outstanding']);
  const G = {}; list.filter(b => b.st !== 'x').forEach(b => { const k = [b.cl, invNo(b), b.rn, b.m, b.rd].join('\u0001'); const g = G[k] = G[k] || { b, p: 0, d: 0, o: 0 }; g.p += num(b.pay); g.d += num(b.pd); g.o += out(b); });
  const gs = Object.values(G).sort((a, b) => a.b.cl.localeCompare(b.b.cl) || invNo(a.b).localeCompare(invNo(b.b)));
  gs.forEach(({ b, p, d, o }) => st.addRow([b.cl, invNo(b) || null, b.rn || null, ...METHODS.map(m => b.m === m ? 'Yes' : null), utc(b.rd), r2(p), r2(d), r2(o)]));
  const e = gs.length + 1, sum = (c, f) => ({ formula: `SUM(${c}2:${c}${e})`, result: r2(gs.reduce((t, g) => t + g[f], 0)) });
  st.addRow(['Grand Total', ...Array(9).fill(null), sum('K', 'p'), sum('L', 'd'), sum('M', 'o')]).font = { bold: true };
  st.getColumn(10).numFmt = 'dd/mm/yyyy'; [11, 12, 13].forEach(k => st.getColumn(k).numFmt = R0); headRow(st); bigSheet(st, `A1:M${e + 1}`);

  const iv = wb.addWorksheet('Invoices', { views: [{ state: 'frozen', ySplit: 1, zoomScale: 80 }] });
  iv.columns = [18, 12, 28, 16, 22, 14, 13, 14, 12].map(width => ({ width })); iv.addRow(['Invoice Number', 'Date', 'Invoiced to', 'Customer VAT number', 'VAT applied', 'Amount excl VAT', 'VAT', 'Amount incl VAT', 'Status']);
  live('i').sort((a, b) => a.no < b.no ? -1 : 1).forEach(v => { const t = invTotals(v); iv.addRow([v.no, utc(v.d), v.bt, v.vn, vatLabel(v), t.ex, t.vat, t.inc, v.st === 'x' ? 'Cancelled' : invOut(v) < .005 ? 'Paid' : 'Not paid']); });
  iv.getColumn(2).numFmt = 'dd/mm/yyyy'; [6, 7, 8].forEach(k => iv.getColumn(k).numFmt = R0); headRow(iv); bigSheet(iv, `A1:I${iv.rowCount}`);

  const au = wb.addWorksheet('Audit Trail', { views: [{ state: 'frozen', ySplit: 1, zoomScale: 80 }] }); au.columns = [17, 13, 24, 26, 13, 9, 13, 70, 20].map(width => ({ width }));
  au.addRow(['DATE AND TIME', 'USER', 'ACTION', 'CLIENT', 'SESSION DATE', 'START', 'PHYSIO', 'DETAILS', 'BOOKING ID']); const ids = whole ? null : new Set(list.map(b => b.id));
  live('a').filter(a => !ids || ids.has(a.ref)).sort((a, b) => b.ts - a.ts).forEach(a => au.addRow([wall(a.ts), a.by, a.ac, a.cl, utc(a.d), a.t, a.py, a.det, a.ref].map(v => v || null)));
  au.getColumn(1).numFmt = 'dd/mm/yyyy hh:mm'; au.getColumn(5).numFmt = 'dd/mm/yyyy'; au.getColumn(8).alignment = { wrapText: true, vertical: 'top' }; headRow(au); au.autoFilter = `A1:I${au.rowCount}`; bigSheet(au, `A1:I${au.rowCount}`);

  const cs = wb.addWorksheet('List of Clients'); cs.columns = [28, 14, 24, 14, 12, 22, 16, 26, 16, 20, 18, 18, 40].map(width => ({ width }));
  cs.addRow(['Name and Surname', 'GROUP CLIENT NUMBER', 'GROUP CLIENT DESCRIPTION', 'CLIENT NUMBER', 'CLIENT TYPE', 'RATE TYPE', 'CLIENT VAT NUMBER', 'EMAIL', 'PHONE', 'MEDICAL AID', 'MEDICAL AID PLAN', 'MEDICAL AID NUMBER', 'ADDRESS']);
  clients().forEach(c => cs.addRow([c.n, c.gn, c.g, c.no, c.ct, c.rt, c.vn, c.em, c.ph, c.ma, c.mp, c.mn, (c.a || []).filter(Boolean).join(', ')].map(v => v || null))); headRow(cs); bigSheet(cs, `A1:M${cs.rowCount}`);
  const ss = wb.addWorksheet('List of Services'); ss.columns = [44, 22, 24, 14, 10, 24, 60].map(width => ({ width })); ss.addRow(['Type of Service', 'Frequency', 'Category', 'Rate Incl VAT Per Session', 'Duration', 'Session QTY', 'Apply to']);
  services().forEach(s => ss.addRow([s.n, s.f, s.cat || null, s.r, s.d + 'min', s.q, s.ap])); ss.getColumn(4).numFmt = R0; headRow(ss); bigSheet(ss, `A1:G${ss.rowCount}`);
  const ps = wb.addWorksheet('List Of Physio'); ps.columns = [{ width: 20 }]; ps.addRow(['Physio']); physios().forEach(p => ps.addRow([p])); headRow(ps); bigSheet(ps, `A1:A${ps.rowCount}`);
  await saveFile(`Anita Bookings ${label} ${today()}.xlsx`, await wb.xlsx.writeBuffer(), 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet');
}
function headRow(ws) { const r = ws.getRow(1); r.height = 32; r.eachCell(c => { c.font = { bold: true }; c.fill = fill('FF83CAEB'); c.border = boxB; c.alignment = { wrapText: true, vertical: 'middle' }; }); }

/* ---------- invoices ---------- */
const vatLabel = v => v.vt === 'S' ? `STANDARD RATE ${v.vr}%` : 'ZERO RATED 0%';
const invLine = (v, l) => { const inc = r2(l.q * l.r), vat = v.vt === 'S' ? r2(inc * v.vr / (100 + v.vr)) : 0; return { ...l, inc, vat, ex: r2(inc - vat) }; };
const invLines = v => v.ln.map(l => invLine(v, l));
const invTotals = v => invLines(v).reduce((t, l) => ({ inc: r2(t.inc + l.inc), vat: r2(t.vat + l.vat), ex: r2(t.ex + l.ex) }), { inc: 0, vat: 0, ex: 0 });
const invBooks = v => bookings().filter(b => v.ids.includes(b.id));
const invOut = v => v.st === 'x' ? 0 : r2(invBooks(v).reduce((t, b) => t + out(b), 0));
const letter = () => cfg('letter', { left: ['Anita van der Lingen Physiotherapy', '', ''], right: ['', '', '', '', ''], bank: ['', '', '', ''], foot: ['', '', ''] });
function linesFrom(bs) {                                  // one line per patient, service and rate, as on the template
  const m = new Map(), add = (p, ds, q, r) => { const k = p + '|' + ds + '|' + r, o = m.get(k); o ? o.q += q : m.set(k, { p, ds, q, r }); };
  [...bs].sort((a, b) => a.cl.localeCompare(b.cl) || (a.d < b.d ? -1 : 1)).forEach(b => {
    if (Math.abs(lineSum(b) - num(b.pay)) < .005) b.l.forEach(l => l.r && add(b.cl, l.n || COL[l.c][2], l.q, l.r));
    else add(b.cl, (b.co ? 'Combo: ' : 'Agreed price: ') + ([...new Set(b.l.map(l => COL[l.c][2].replace(' (oxygen)', '')))].join(', ') || 'services'), 1, num(b.pay));
  });
  return [...m.values()];
}

/* Who treated, who booked and which medical aid applies, per session. Kept with the invoice as it was when issued. */
const onAid = (b, c) => !/private|foreign/i.test(b.rt || '') && !!(c.ma || c.mp || c.mn || /medical aid/i.test(b.rt || ''));
const sessOf = bs => bs.filter(b => !b.f).sort((a, b) => a.d < b.d ? -1 : a.d > b.d ? 1 : a.cl.localeCompare(b.cl)).map(b => { const c = clientBy(b.cl) || {}, m = onAid(b, c); return { d: b.d, p: b.cl, py: b.py || '', by: b.by || '', ma: m ? c.ma || '' : 'Not applicable', mp: m ? c.mp || '' : '', mn: m ? c.mn || '' : '' }; });
const sess = v => v.sd || sessOf(invBooks(v));
const SH = ['DATE', 'PATIENT', 'PHYSIO', 'BOOKED BY', 'MEDICAL AID', 'PLAN', 'MEDICAL AID NO'], sRow = x => [dmy(x.d), x.p, x.py || '–', x.by || '–', x.ma || '–', x.mp || '–', x.mn || '–'];
function invoiceHTML(v) {
  const L = letter(), T = invTotals(v), box = (h, rows) => `<div class="ih">${h}</div>${rows.map(r => `<div class="ic">${esc(r) || '&nbsp;'}</div>`).join('')}`;
  return `<div class="paper"><div class="ilogo"><img src="logo.png" alt="Vital Recovery"></div>${v.st === 'x' ? '<div class="void">CANCELLED</div>' : ''}
  <div class="i2"><div>${L.left.map(x => `<b>${esc(x)}</b>`).join('')}</div><div>${L.right.map(x => `<b>${esc(x)}</b>`).join('')}</div></div>
  <div class="i2"><div>${box('DELIVERED TO:', v.dl)}${box('INVOICED TO:', v.il)}<div class="ivn"><span>CUSTOMER VAT NUMBER:</span><b>${esc(v.vn)}</b></div></div>
  <div class="i22"><div>${box('INVOICE #:', [v.no])}</div><div>${box('DATE:', [dmy(v.d)])}</div><div>${box('VAT APPLIED:', [vatLabel(v)])}</div><div>${box('CURRENCY:', [v.cur])}</div></div></div>
  <div class="scroll"><table class="it"><thead><tr><th>PATIENT<th>DESCRIPTION<th>QTY<th>SESSIONS<th>VAT<th>AMOUNT EXCL VAT<th>AMOUNT INCL VAT</tr></thead><tbody>${invLines(v).map(l => `<tr><td>${esc(l.p)}<td>${esc(l.ds)}<td>${l.q}<td>${money(l.r)}<td>${money(l.vat)}<td>${money(l.ex)}<td>${money(l.inc)}</tr>`).join('')}</tbody><tfoot><tr><td colspan="4">TOTAL<td>${money(T.vat)}<td>${money(T.ex)}<td>${money(T.inc)}</tr></tfoot></table></div>
  <div class="scroll"><table class="sdt"><thead><tr>${SH.map(h => `<th>${h}`).join('')}</tr></thead><tbody>${sess(v).map(x => `<tr>${sRow(x).map(t => `<td>${esc(t)}`).join('')}</tr>`).join('')}</tbody></table></div>
  <div class="ibank"><b>BANKING DETAILS:</b>${L.bank.map(x => `<div>${esc(x)}</div>`).join('')}</div>
  <div class="ifoot"><div>${esc(L.foot[0])}</div><div class="y">${esc(L.foot[1])}</div><div>${esc(L.foot[2])}</div></div></div>`;
}
async function pdfDoc() {
  await Promise.all([lib('jspdf.umd.min.js'), lib('fonts.js')]);
  const p = new jspdf.jsPDF({ unit: 'mm', format: 'a4' });
  p.addFileToVFS('r.ttf', CARLITO.r); p.addFont('r.ttf', 'C', 'normal'); p.addFileToVFS('b.ttf', CARLITO.b); p.addFont('b.ttf', 'C', 'bold');
  const img = await new Promise((ok, no) => { const i = new Image(); i.onload = () => { const c = document.createElement('canvas'); c.width = i.width; c.height = i.height; c.getContext('2d').drawImage(i, 0, 0); ok(c.toDataURL('image/png')); }; i.onerror = () => no(Error('logo')); i.src = 'logo.png'; });
  const X = {
    p, img, T(s, x, y, o = {}) { p.setFont('C', o.b ? 'bold' : 'normal'); p.setFontSize(o.s || 9); p.setTextColor(...(o.c || [0, 0, 0])); s = String(s ?? ''); let z = o.s || 9; if (o.w) while (z > 5.5 && p.getTextWidth(s) > o.w) p.setFontSize(z -= .25); p.text(s, x, y, { align: o.a || 'left' }); },
    F(c, x, y, w, h) { p.setFillColor(...c); p.rect(x, y, w, h, 'F'); }, B(x, y, w, h) { p.setDrawColor(90); p.setLineWidth(.15); p.rect(x, y, w, h); }
  }; return X;
}
const PE = [15, 71, 97], OR = [192, 79, 21], WH = [255, 255, 255];
async function invoicePDF(v, print) {
  const { p, img, T, F, B } = await pdfDoc(), L = letter(), x0 = 15, x1 = 195, mid = 110.5, H = 4.5;
  p.addImage(img, 'PNG', x0, 14, 94, 27);
  L.left.forEach((s, i) => T(s, x0, 48 + i * H, { b: 1 })); L.right.forEach((s, i) => T(s, mid, 48 + i * H, { b: 1 }));
  const bar = (s, x, y, w, c = PE, a) => { F(c, x, y, w, 5); T(s, a === 'right' ? x + w - 1 : a === 'center' ? x + w / 2 : x + 1, y + 3.6, { b: 1, s: 10.5, c: WH, a }); };
  const cell = (s, x, y, w, a) => { B(x, y, w, H); T(s, a === 'right' ? x + w - 1 : a === 'center' ? x + w / 2 : x + 1, y + 3.3, { b: 1, a, w: w - 2 }); };
  let y = 69; bar('DELIVERED TO:', x0, y, 85); bar('INVOICE #:', mid, y, 44); bar('DATE:', 172, y, 23);
  cell(v.no, mid, y + 5, 44); cell(dmy(v.d), 172, y + 5, 23); v.dl.forEach((s, i) => cell(s, x0, y + 5 + i * H, 85));
  y += 5 + v.dl.length * H + 1.5; bar('INVOICED TO:', x0, y, 85); v.il.forEach((s, i) => cell(s, x0, y + 5 + i * H, 85));
  const yb = y + 5 + (v.il.length - 1) * H; bar('VAT APPLIED:', mid, yb - .5, 44, PE, 'center'); bar('CURRENCY:', 172, yb - .5, 23, PE, 'right');
  y = yb + H; bar('CUSTOMER VAT NUMBER:', x0, y, 46, OR); B(61, y, 39, 5); T(v.vn, 62, y + 3.5, { b: 1, w: 37 }); cell(vatLabel(v), mid, y, 44, 'center'); cell(v.cur, 172, y, 23, 'right');
  y += 6.5; const C = [15, 58, 99, 109, 127, 146, 170, 195], R = (s, i, yy, o = {}) => T(s, C[i + 1] - 1, yy, { a: 'right', ...o });
  const head = () => {
    F(PE, x0, y, 180, 9); const o = { b: 1, c: WH, s: 8.5 }; T('PATIENT', 16, y + 5.5, o); T('DESCRIPTION', 59, y + 5.5, o); T('QTY', 104, y + 5.5, { ...o, a: 'center' }); R('SESSIONS', 3, y + 5.5, o); R('VAT', 4, y + 5.5, o);
    R('AMOUNT', 5, y + 3.8, o); R('EXCL VAT', 5, y + 7.4, o); R('AMOUNT', 6, y + 3.8, o); R('INCL VAT', 6, y + 7.4, o); y += 9;
  }; head();
  const ls = invLines(v); while (ls.length < 4) ls.push(null);
  ls.forEach(l => {
    if (y > 268) { p.addPage(); y = 15; head(); }
    for (let i = 0; i < 7; i++) B(C[i], y, C[i + 1] - C[i], 5.8); const yy = y + 4;
    if (l) { T(l.p, 16, yy, { w: 41 }); T(l.ds, 59, yy, { w: 39 }); T(l.q, 104, yy, { a: 'center' }); R(money(l.r), 3, yy, { w: 17 }); R(money(l.vat), 4, yy, { b: 1, w: 18 }); R(money(l.ex), 5, yy, { b: 1 }); R(money(l.inc), 6, yy, { b: 1 }); } y += 5.8;
  });
  if (y > 270) { p.addPage(); y = 15; }
  const t = invTotals(v); F(OR, x0, y, 180, 6); T('TOTAL', 16, y + 4.4, { b: 1, s: 12, c: WH }); [[4, t.vat], [5, t.ex], [6, t.inc]].forEach(([i, a]) => R(money(a), i, y + 4.2, { b: 1, c: WH, s: 9.5 })); y += 10;
  const D = [15, 32, 65, 84, 103, 144, 171, 195], dh = () => { F([226, 236, 241], x0, y, 180, 5.5); SH.forEach((h, i) => T(h, D[i] + 1, y + 3.8, { b: 1, s: 7.5, c: PE, w: D[i + 1] - D[i] - 2 })); y += 5.5; }; dh();
  sess(v).forEach(x => { if (y > 278) { p.addPage(); y = 15; dh(); } sRow(x).forEach((s, i) => { B(D[i], y, D[i + 1] - D[i], 5); T(s, D[i] + 1, y + 3.5, { s: 8, w: D[i + 1] - D[i] - 2 }); }); y += 5; });
  y += 7; if (y > 245) { p.addPage(); y = 18; }
  T('BANKING DETAILS:', 194, y, { b: 1, s: 10, a: 'right' }); L.bank.forEach((s, i) => T(s, 194, y + 4.5 + i * 4.3, { s: 8.5, a: 'right' })); y += 28;
  T(L.foot[0], 105, y, { s: 7.5, a: 'center' }); F([255, 255, 0], x0, y + 1.5, 180, 4.5); T(L.foot[1], 105, y + 4.7, { b: 1, s: 7.5, a: 'center' }); T(L.foot[2], 105, y + 9, { s: 7.5, a: 'center' });
  if (v.st === 'x') T('CANCELLED', 105, 60, { b: 1, s: 34, c: [200, 30, 30], a: 'center' });
  await outPDF(`Invoice ${v.no} ${v.bt}.pdf`, p, print);
}
const XL = 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet';
const logoBuf = async () => (await fetch('logo.png')).arrayBuffer();
async function invoiceXLSX(v) {
  await lib('exceljs.min.js'); const wb = new ExcelJS.Workbook(), ws = wb.addWorksheet('VITAL Invoice', { views: [{ showGridLines: false }] }), L = letter();
  wb.calcProperties = { fullCalcOnLoad: true };
  ws.columns = [4.3, 28.9, 27, 6.6, 12.1, 13.5, 13.5, 14].map(width => ({ width })); const f = (s = 10, b = true, c) => ({ name: 'Calibri', size: s, bold: b, ...(c ? { color: { argb: c } } : {}) }), W = 'FFFFFFFF';
  const set = (a, val, font = f(), o = {}) => { const c = ws.getCell(a); c.value = val === '' ? null : val; c.font = font; if (o.bg) c.fill = fill(o.bg); if (o.b) c.border = { top: hair, left: hair, bottom: hair, right: hair }; if (o.a) c.alignment = { horizontal: o.a, vertical: 'middle', wrapText: !!o.wr }; if (o.nf) c.numFmt = o.nf; return c; };
  ws.getRow(1).height = 91; ws.addImage(wb.addImage({ buffer: await logoBuf(), extension: 'png' }), { tl: { col: 1, row: 0 }, ext: { width: 400, height: 115 } });
  L.left.forEach((s, i) => set('B' + (3 + i), s)); L.right.forEach((s, i) => set('E' + (3 + i), s));
  const row2 = (n, s, o) => { ws.mergeCells(`B${n}:C${n}`); set('B' + n, s, o ? f(12, true, W) : f(), o ? { bg: PETROL } : { b: 1, a: 'left' }); };
  const e2 = (n, s, o, a) => { ws.mergeCells(`E${n}:F${n}`); set('E' + n, s, o ? f(12, true, W) : f(), { ...(o ? { bg: PETROL } : { b: 1 }), a }); };
  let n = 8; row2(n, 'DELIVERED TO:', 1); e2(n, 'INVOICE #:', 1); set('H8', 'DATE:', f(12, true, W), { bg: PETROL }); e2(9, v.no); set('H9', new Date(v.d + 'T00:00:00Z'), f(), { b: 1, nf: 'dd/mm/yyyy', a: 'right' });
  v.dl.forEach(s => row2(++n, s)); n += 2; row2(n, 'INVOICED TO:', 1); v.il.forEach(s => row2(++n, s));
  e2(n, 'VAT APPLIED:', 1, 'center'); set('H' + n, 'CURRENCY:', f(12, true, W), { bg: PETROL, a: 'right' }); n++;
  set('B' + n, 'CUSTOMER VAT NUMBER:', f(12, true, W), { bg: ORANGE }); set('C' + n, v.vn, f(), { b: 1, a: 'left' }); e2(n, vatLabel(v), 0, 'center'); set('H' + n, v.cur, f(), { b: 1, a: 'right' });
  n += 2; ws.getRow(n).height = 31.5; ['PATIENT', 'DESCRIPTION', 'QTY', 'SESSIONS', 'VAT', 'AMOUNT EXCL VAT', 'AMOUNT INCL VAT'].forEach((s, i) => set('BCDEFGH'[i] + n, s, f(10, true, W), { bg: PETROL, wr: 1, a: i > 2 ? 'right' : i === 2 ? 'center' : 'left' }));
  const a = n + 1; invLines(v).forEach(l => {
    n++; ws.getRow(n).height = 20; const k = v.vt === 'S' ? v.vr : 0, nf = '"R"#,##0.00';
    set('B' + n, l.p, f(10, false), { b: 1 }); set('C' + n, l.ds, f(10, false), { b: 1 }); set('D' + n, l.q, f(10, false), { b: 1, a: 'center' }); set('E' + n, l.r, f(10, false), { b: 1, nf });
    set('H' + n, { formula: `ROUND(D${n}*E${n},2)`, result: l.inc }, f(), { b: 1, nf }); set('F' + n, { formula: `ROUND(H${n}*${k}/${100 + k},2)`, result: l.vat }, f(), { b: 1, nf }); set('G' + n, { formula: `H${n}-F${n}`, result: l.ex }, f(), { b: 1, nf });
  });
  const z = n++, t = invTotals(v); ws.getRow(n).height = 20; 'BCDEFGH'.split('').forEach(c => set(c + n, c === 'B' ? 'TOTAL' : null, f(c === 'B' ? 14 : 10, true, W), { bg: ORANGE }));
  [['F', t.vat], ['G', t.ex], ['H', t.inc]].forEach(([c, r]) => { const k = ws.getCell(c + n); k.value = { formula: `SUM(${c}${a}:${c}${z})`, result: r }; k.numFmt = '"R"#,##0.00'; });
  n += 2; const dr = (c, s, h) => { ws.mergeCells(`D${n}:E${n}`); ['B', 'C', 'D', 'F', 'G', 'H'].forEach((k, i) => set(k + n, s[i], f(9, h, h ? PETROL : undefined), { b: 1, a: 'left', ...(h ? { bg: 'FFE2ECF1' } : {}) })); };
  dr(0, ['PATIENT AND DATE', 'MEDICAL AID', 'PLAN', 'MEDICAL AID NO', 'PHYSIO', 'BOOKED BY'], true); sess(v).forEach(x => { n++; const r = sRow(x); dr(0, [r[1] + ', ' + r[0], r[4], r[5], r[6], r[2], r[3]], false); });
  n += 2; set('H' + n, 'BANKING DETAILS:', f(11), { a: 'right' }); L.bank.forEach(s => set('H' + ++n, s, f(9, false), { a: 'right' })); n++;
  L.foot.forEach((s, i) => { n++; ws.mergeCells(`B${n}:H${n}`); set('B' + n, s, f(8, i === 1), { a: 'center', ...(i === 1 ? { bg: 'FFFFFF00' } : {}) }); });
  if (v.st === 'x') set('E1', 'CANCELLED', f(26, true, 'FFC81E1E'));
  ws.pageSetup = { paperSize: 9, orientation: 'portrait', fitToPage: true, fitToWidth: 1, fitToHeight: 0, printArea: `B1:H${n}`, margins: { left: .5, right: .5, top: .5, bottom: .5, header: .3, footer: .3 } };
  await saveFile(`Invoice ${v.no} ${v.bt}.xlsx`, await wb.xlsx.writeBuffer(), XL);
}

/* ---------- statements ---------- */
function statement(name, from, to, open) {
  const k = key(name), mem = new Set(live('c').filter(c => key(c.n) === k || key(c.g) === k).map(c => key(c.n))); mem.add(k);
  const all = bookings().filter(b => mem.has(key(b.cl)) && b.st !== 'x' && (!to || b.d <= to)).sort((a, b) => a.d < b.d ? -1 : 1);
  const bf = r2(all.filter(b => from && b.d < from).reduce((t, b) => t + out(b), 0));
  let rows = all.filter(b => !from || b.d >= from); if (open) rows = rows.filter(b => Math.abs(out(b)) > .005);
  const sum = f => r2(rows.reduce((t, b) => t + f(b), 0)), age = [0, 0, 0, 0], end = toD(to || today());
  let cr = 0; all.forEach(b => { const dd = Math.round((end - toD(b.d)) / 864e5), o = out(b); if (o < 0) cr -= o; else age[dd <= 30 ? 0 : dd <= 60 ? 1 : dd <= 90 ? 2 : 3] += o; });
  for (let i = 3; i >= 0; i--) { const x = Math.min(cr, age[i]); age[i] -= x; cr -= x; } age[0] -= cr;      // overpayments settle the oldest sessions first
  return { name, from, to: to || today(), rows, bf, pay: sum(b => num(b.pay)), pd: sum(b => num(b.pd)), out: sum(out), bal: r2(bf + sum(out)), age: age.map(r2), multi: mem.size > 1, c: clientBy(name) || {}, open };
}
const desc = b => b.f ? 'International transfer fee' : b.l.map(l => (l.n || COL[l.c][2].replace('Physiotherapy services', 'Physio').replace(' (oxygen)', '')) + (l.q > 1 ? ' x' + l.q : '')).join(', ') + (b.co ? ' (combo)' : '') || b.cc || 'Session';
/* What makes up one transaction: services, any price adjustment, the payment and what is left. */
function detail(b) {
  const L = b.l.map(l => ({ t: l.n || COL[l.c][2], q: l.q, r: l.r, a: r2(l.q * l.r) })), dif = r2(num(b.pay) - lineSum(b));
  if (Math.abs(dif) > .005) L.push({ t: !b.l.length ? 'Session, amount as captured' : b.co ? 'Combo price adjustment' : b.pay == null ? 'Not charged in the workbook' : 'Agreed price adjustment', a: dif });
  return { L, pay: num(b.pay), pd: num(b.pd), how: [b.m, b.rd && dmy(b.rd), b.rn && 'receipt ' + b.rn].filter(Boolean).join(', '), out: out(b), head: [b.t && b.t + (b.e ? '–' + b.e : ''), b.py && 'Physio: ' + b.py, b.by && 'Booked by: ' + b.by, invNo(b) && 'Invoice: ' + invNo(b)].filter(Boolean).join('  |  ') };
}
/* Save the PDF, or send it to the printer in the installed app. */
async function outPDF(name, p, print) {
  if (!print || HOST === 'claude') return saveFile(name, p.output('arraybuffer'), 'application/pdf');
  const old = $('#pf'); if (old) old.remove(); const f = document.createElement('iframe'); f.id = 'pf'; f.title = 'Print'; f.style.cssText = 'position:fixed;right:0;bottom:0;width:1px;height:1px;border:0;opacity:0';
  f.onload = () => setTimeout(() => { try { f.contentWindow.focus(); f.contentWindow.print(); } catch { saveFile(name, p.output('arraybuffer'), 'application/pdf'); } }, 400); f.src = URL.createObjectURL(p.output('blob')); document.body.append(f);
}
/* Draw transaction blocks from y downwards; returns where each one starts. */
function drawDetail(X, rows, y) {
  const { p, T, F } = X, at = {};
  rows.forEach(b => {
    const d = detail(b), need = 13 + d.L.length * 4.6 + (d.pd ? 4.6 : 0); if (y + need > 284) { p.addPage(); y = 15; }
    at[b.id] = { pg: p.getNumberOfPages(), y }; F([226, 236, 241], 15, y, 180, 5.6); T(`${dmy(b.d)}   ${b.cl}`, 16, y + 4, { b: 1, s: 9, c: PE, w: 62 }); T(d.head, 194, y + 4, { s: 7.5, a: 'right', c: PE, w: 114 }); y += 5.6;
    const ln = (t, q, r, a, o = {}) => { T(t, 18, y + 3.4, { s: 8, w: 100, ...o }); if (q) T(q, 132, y + 3.4, { s: 8, a: 'center' }); if (r != null) T(money(r), 164, y + 3.4, { s: 8, a: 'right' }); T(money(a), 194, y + 3.4, { s: 8, a: 'right', ...o }); p.setDrawColor(215); p.setLineWidth(.1); p.line(15, y + 4.6, 195, y + 4.6); y += 4.6; };
    d.L.forEach(l => ln(l.t, l.q, l.r, l.a)); if (d.pd) ln('Paid' + (d.how ? ': ' + d.how : ''), '', null, -d.pd); ln('Outstanding', '', null, d.out, { b: 1 }); y += 2.6;
  }); return at;
}
async function detailPDF(rows, title, name, print) {
  const X = await pdfDoc(), { p, img, T, F } = X, L = letter(); p.addImage(img, 'PNG', 15, 12, 80, 23); T('TRANSACTION DETAIL', 195, 24, { b: 1, s: 17, a: 'right', c: PE }); T(title, 195, 31, { b: 1, s: 10, a: 'right', w: 95 });
  L.left.forEach((x, i) => T(x, 15, 42 + i * 4.5, { b: 1 })); L.right.slice(0, 3).forEach((x, i) => T(x, 110, 42 + i * 4.5, { b: 1 })); drawDetail(X, rows, 58);
  await outPDF(name, p, print);
}
const AG = ['0–30 days', '31–60 days', '61–90 days', 'Over 90 days'];
async function statementPDF(s, print) {
  const X = await pdfDoc(), { p, img, T, F, B } = X, L = letter(), spots = []; p.addImage(img, 'PNG', 15, 12, 80, 23); T('STATEMENT', 195, 24, { b: 1, s: 22, a: 'right', c: PE });
  L.left.forEach((x, i) => T(x, 15, 42 + i * 4.5, { b: 1 })); L.right.slice(0, 4).forEach((x, i) => T(x, 110, 42 + i * 4.5, { b: 1 }));
  F(PE, 15, 62, 88, 5); T('CLIENT:', 16, 65.6, { b: 1, s: 10.5, c: WH }); [s.name, ...(s.c.a || []), s.c.vn ? 'VAT No: ' + s.c.vn : ''].filter(Boolean).slice(0, 5).forEach((x, i) => T(x, 16, 71 + i * 4.5, { b: !i, w: 86 }));
  F(PE, 110, 62, 85, 5); T('PERIOD:', 111, 65.6, { b: 1, s: 10.5, c: WH }); T((s.from ? dmy(s.from) : 'All sessions') + ' to ' + dmy(s.to), 111, 71, { b: 1 }); T('Balance due: ' + money(s.bal), 111, 77, { b: 1, s: 11 });
  let y = 94; const C = s.multi ? [15, 31, 57, 90, 107, 122, 143, 160, 177, 195] : [15, 31, 31, 77, 96, 112, 140, 158, 176, 195], R = (x, i, yy, o = {}) => T(x, C[i + 1] - 1, yy, { a: 'right', s: 8, ...o });
  const head = () => { F(PE, 15, y, 180, 6); ['DATE', 'PATIENT', 'SERVICE', 'PHYSIO', 'INVOICE', 'RECEIPT'].forEach((h, i) => (s.multi || i !== 1) && T(h, C[i] + 1, y + 4, { b: 1, s: 8, c: WH })); ['TO PAY', 'PAID', 'BALANCE'].forEach((h, i) => R(h, 6 + i, y + 4, { b: 1, c: WH })); y += 6; }; head();
  const row = (c, o = {}) => { if (y > 272) { p.addPage(); y = 15; head(); } c.forEach((x, i) => i < 6 ? (s.multi || i !== 1) && T(x, C[i] + 1, y + 3.7, { s: 8, w: C[i + 1] - C[i] - 2, ...o }) : R(x, i, y + 3.7, o)); p.setDrawColor(200); p.setLineWidth(.1); p.line(15, y + 5, 195, y + 5); y += 5; };
  if (s.bf) row([dmy(s.from), '', 'Balance brought forward', '', '', '', '', '', money(s.bf)], { b: 1 });
  s.rows.forEach(b => { row([dmy(b.d), b.cl, desc(b), b.py, invNo(b), [b.m, b.rn, b.rd && dmy(b.rd)].filter(Boolean).join(' '), money(num(b.pay)), money(num(b.pd)), money(out(b))], V.sdt ? { c: [29, 78, 160] } : {}); spots.push([b.id, p.getNumberOfPages(), y - 5]); });
  if (y > 245) { p.addPage(); y = 15; } F(OR, 15, y, 180, 6.5); T('TOTAL DUE', 16, y + 4.6, { b: 1, s: 11, c: WH }); R(money(s.pay), 6, y + 4.5, { b: 1, c: WH, s: 9 }); R(money(s.pd), 7, y + 4.5, { b: 1, c: WH, s: 9 }); R(money(s.bal), 8, y + 4.5, { b: 1, c: WH, s: 9 }); y += 12;
  AG.forEach((h, i) => { F([226, 236, 241], 15 + i * 27, y, 26.5, 5); T(h, 28 + i * 27, y + 3.6, { b: 1, s: 8, a: 'center' }); B(15 + i * 27, y + 5, 26.5, 5.5); T(money(s.age[i]), 28 + i * 27, y + 8.8, { a: 'center' }); });
  T('BANKING DETAILS:', 194, y + 3, { b: 1, s: 10, a: 'right' }); L.bank.forEach((x, i) => T(x, 194, y + 7.5 + i * 4.3, { s: 8.5, a: 'right' })); y += 31; T(L.foot[0].replace('invoice', 'statement'), 105, y, { s: 7.5, a: 'center' }); T(L.foot[1], 105, y + 4, { b: 1, s: 7.5, a: 'center' });
  if (V.sdt && s.rows.length) {                                              // every row of the statement jumps to its detail
    p.addPage(); T('TRANSACTION DETAIL', 15, 20, { b: 1, s: 14, c: PE }); T(`${s.name}, ${s.from ? dmy(s.from) : 'all sessions'} to ${dmy(s.to)}`, 195, 20, { s: 9, a: 'right', w: 110 });
    const at = drawDetail(X, s.rows, 26), last = p.getNumberOfPages(); spots.forEach(([id, pg, yy]) => { p.setPage(pg); p.link(15, yy, 180, 5, { pageNumber: at[id].pg, magFactor: 'XYZ', zoom: 0, top: at[id].y }); }); p.setPage(last);
  }
  await outPDF(`Statement ${s.name} ${s.to}.pdf`, p, print);
}
async function statementXLSX(s) {
  await lib('exceljs.min.js'); const wb = new ExcelJS.Workbook(), ws = wb.addWorksheet('Statement', { views: [{ showGridLines: false, zoomScale: 90 }] }), L = letter(); wb.calcProperties = { fullCalcOnLoad: true };
  ws.columns = [12, 24, 34, 13, 16, 18, 8, 8, 8, 9, 9, 8, 14, 13, 13, 15].map(width => ({ width })); ws.getRow(1).height = 80; ws.addImage(wb.addImage({ buffer: await logoBuf(), extension: 'png' }), { tl: { col: 0, row: 0 }, ext: { width: 345, height: 99 } });
  [['STATEMENT: ' + s.name], [(s.from ? dmy(s.from) : 'All sessions') + ' to ' + dmy(s.to)], [L.left.filter(Boolean).join(', ')], [L.right.filter(Boolean).join(' | ')], []].forEach((r, i) => ws.addRow(r).font = { bold: i < 2, size: i ? 10 : 14 });
  const h = ws.addRow(['Date', 'CLIENT DESCRIPTION', 'Service', 'Physio', 'Invoice Number', 'Receipt Number', ...METHODS, 'Date of Receipt', 'Total to Pay', 'Paid', 'Total Outstanding']); h.eachCell(c => { c.font = { bold: true, color: { argb: 'FFFFFFFF' } }; c.fill = fill(PETROL); c.alignment = { wrapText: true, vertical: 'middle' }; });
  const a = ws.rowCount + 1, U = d => d ? new Date(d + 'T00:00:00Z') : null; if (s.bf) ws.addRow([U(s.from), null, 'Balance brought forward', ...Array(12).fill(null), s.bf]);
  s.rows.forEach(b => { const n = ws.rowCount + 1; ws.addRow([U(b.d), b.cl, desc(b), b.py || null, invNo(b) || null, b.rn || null, ...METHODS.map(m => b.m === m ? 'Yes' : null), U(b.rd), num(b.pay), num(b.pd), { formula: `N${n}-O${n}`, result: out(b) }]); });
  const z = Math.max(a, ws.rowCount), t = ws.addRow(['Grand Total', ...Array(12).fill(null), ...[['N', s.pay], ['O', s.pd], ['P', s.bal]].map(([c, result]) => ({ formula: `SUM(${c}${a}:${c}${z})`, result }))]); for (let i = 1; i < 17; i++) { t.getCell(i).font = { bold: true, color: { argb: 'FFFFFFFF' } }; t.getCell(i).fill = fill(ORANGE); }
  ws.addRow([]); const ah = ws.addRow([null, ...AG]), av = ws.addRow([null, ...s.age]); ah.font = { bold: true }; av.eachCell(c => c.numFmt = R0); ws.addRow([]); ['BANKING DETAILS:', ...L.bank].forEach((x, i) => ws.addRow([x]).font = { bold: !i });
  for (let r = a; r <= z + 1; r++) { [1, 13].forEach(c => ws.getCell(r, c).numFmt = 'dd/mm/yyyy'); [14, 15, 16].forEach(c => ws.getCell(r, c).numFmt = R0); }
  ws.pageSetup = { paperSize: 9, orientation: 'landscape', fitToPage: true, fitToWidth: 1, fitToHeight: 0, printArea: `A1:P${ws.rowCount}`, margins: { left: .315, right: .315, top: .354, bottom: .354, header: .315, footer: .315 } };
  if (s.rows.length) {                                                       // second sheet with the detail; client names link to it and back
    const ds = wb.addWorksheet('Detail', { views: [{ state: 'frozen', ySplit: 1, zoomScale: 80 }] }); ds.columns = [12, 26, 40, 7, 13, 14, 14, 14, 16, 22, 30].map(width => ({ width })); ds.addRow(['Date', 'CLIENT DESCRIPTION', 'Detail', 'QTY', 'Rate', 'Amount', 'Physio', 'Booked by', 'Invoice Number', 'Paid by', 'Receipt']); headRow(ds);
    s.rows.forEach((b, i) => {
      const d = detail(b), r0 = ds.rowCount + 1, sr = a + (s.bf ? 1 : 0) + i, lk = { color: { argb: 'FF0563C1' }, underline: true }, nm = b.cl.replace(/"/g, '""');
      d.L.forEach(l => ds.addRow([U(b.d), b.cl, l.t, l.q || null, l.r ?? null, l.a, b.py || null, b.by || null, invNo(b) || null])); if (d.pd) ds.addRow([U(b.rd) || U(b.d), b.cl, 'Paid', null, null, -d.pd, null, null, invNo(b) || null, b.m || null, b.rn || null]);
      const r1 = ds.rowCount, t = ds.addRow([null, b.cl, 'Outstanding', null, null, r1 >= r0 ? { formula: `SUM(F${r0}:F${r1})`, result: d.out } : 0]); t.font = { bold: true }; t.eachCell(c => c.border = { bottom: thin });
      const back = ds.getCell(r0, 2), go = ws.getCell(sr, 2); go.value = { formula: `HYPERLINK("#'Detail'!A${r0}","${nm}")`, result: b.cl }; go.font = lk; back.value = { formula: `HYPERLINK("#'Statement'!B${sr}","${nm}")`, result: b.cl }; back.font = { ...lk, bold: r0 === ds.rowCount };
    });
    ds.getColumn(1).numFmt = 'dd/mm/yyyy'; [5, 6].forEach(k => ds.getColumn(k).numFmt = R0); bigSheet(ds, `A1:K${ds.rowCount}`);
  }
  await saveFile(`Statement ${s.name} ${s.to}.xlsx`, await wb.xlsx.writeBuffer(), XL);
}
