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
  const ours = []; ds.getRow(1).eachCell(c => ours.push(key(cellV(c)))); const isOurs = ours.includes('booking id');          // a download of this app: only DATA counts, the other sheets are extracts
  const cl = isOurs ? null : sh('List of Clients'); if (cl) {
    const ch = {}; cl.getRow(1).eachCell((c, n) => ch[key(cellV(c))] = n); const ca = (r, h) => ch[key(h)] ? txt(cellV(r.getCell(ch[key(h)]))) : '';
    cl.eachRow((r, n) => n > 1 && addC(txt(cellV(r.getCell(1))), { gn: ca(r, 'GROUP CLIENT NUMBER'), g: ca(r, 'GROUP CLIENT DESCRIPTION'), no: ca(r, 'CLIENT NUMBER'), ct: ca(r, 'CLIENT TYPE'), rt: ca(r, 'RATE TYPE'), vn: ca(r, 'CLIENT VAT NUMBER'), em: ca(r, 'EMAIL'), ph: ca(r, 'PHONE'), ma: ca(r, 'MEDICAL AID'), mp: ca(r, 'MEDICAL AID PLAN'), mn: ca(r, 'MEDICAL AID NUMBER') }));
  }
  const head = {}; ds.getRow(1).eachCell((c, n) => head[key(cellV(c))] = n);
  const at = (r, h) => head[key(h)] ? cellV(r.getCell(head[key(h)])) : null;
  if (!head['date of session'] || !head['client description']) throw Error('The DATA (Corrected) headings are not as expected.');
  const seen = {};
  ds.eachRow((r, n) => {
    if (n === 1) return; const d = xD(at(r, 'DATE OF SESSION')), name = txt(at(r, 'CLIENT DESCRIPTION')); if (!name || (!d && !/no session/i.test(txt(at(r, 'RECORD TYPE'))))) return;
    const A3 = [1, 2, 3].map(i => txt(at(r, 'CLIENT ADDRESS ' + i))), tyT = s => /anita/i.test(s) ? 'A' : /^vital$/i.test(s) ? 'V' : '', info = { cty: tyT(txt(at(r, 'CLIENT USUAL TYPE'))), rt: txt(at(r, 'CLIENT RATE TYPE')), vt: /zero/i.test(txt(at(r, 'CLIENT USUAL VAT'))) ? 'Z' : '' };
    if (d) R.total++;
    const own = txt(at(r, 'BOOKING ID')), l = COLS.map(c => [c[0], num(at(r, c[1]))]).filter(x => x[1]).map(([c, a]) => ({ c, q: 1, r: a })), lines = /^workbook$/i.test(txt(at(r, 'BOOKED BY'))) ? l : readSvc(txt(at(r, 'SERVICES, SESSIONS AND RATES')), l);
    const sig = [d, key(name), ...l.map(x => x.c + x.r), num(at(r, 'Combo Amount')), num(at(r, 'Total to Pay'))].join('|'); seen[sig] = (seen[sig] || 0) + 1;
    const id = own || d.slice(0, 7).replace('-', '') + '-' + hash(sig + '|' + seen[sig]);
    const c = addC(name, { gn: txt(at(r, 'GROUP CLIENT NUMBER')), g: txt(at(r, 'GROUP CLIENT DESCRIPTION')), no: txt(at(r, 'CLIENT NUMBER')), vn: txt(at(r, 'CLIENT VAT NUMBER')), em: txt(at(r, 'EMAIL')), ph: txt(at(r, 'PHONE')), ma: txt(at(r, 'MEDICAL AID')), mp: txt(at(r, 'MEDICAL AID PLAN')), mn: txt(at(r, 'MEDICAL AID NUMBER')) , ...info });
    if (c && A3.some(Boolean) && !(c.a || []).some(Boolean)) { const n = R.c.includes(c) ? c : R.up[c.id] = { ...c }; n.a = A3; names[fold(name)] = n; }
    if (!d) return;
    if (S.b[id]) { R.skipped++; return; }
    const rawPay = at(r, 'Total to Pay'), dc = num(at(r, 'SETTLEMENT DISCOUNT')), pay = typeof rawPay === 'number' ? r2(rawPay + dc) : null, pd = num(at(r, 'Paid')), ca = at(r, 'Combo Amount'), tv = num(at(r, 'Total')), o = num(at(r, 'Total Outstanding'));
    const meth = ['Card', 'EFT', 'Cash', 'Vital'].find(m => norm(at(r, m))) || (norm(at(r, 'PAID BY MEDICAL AID')) ? 'Medical Aid' : ''), t = txt(at(r, 'START TIME')), e = txt(at(r, 'END TIME'));
    const b = { id, d, t: /^\d\d:\d\d$/.test(t) ? t : '', e: /^\d\d:\d\d$/.test(e) ? e : '', py: txt(at(r, 'PHYSIO')), cl: c.n, ct: txt(at(r, 'CLIENT TYPE')), ...(head['client usual type'] && tyT(txt(at(r, 'CLIENT TYPE'))) ? { ty: tyT(txt(at(r, 'CLIENT TYPE'))) } : {}), rt: txt(at(r, 'RATE TYPE')), l: lines, ...(dc ? { dc } : {}), co: num(ca) || null, cc: txt(at(r, 'Combo Comment')) || (typeof ca === 'string' ? norm(ca) : ''), pay, pd, m: meth, rd: xD(at(r, 'Date of Receipt')), rn: txt(at(r, 'Receipt Number')).replace(/^`$/, ''), inv: txt(at(r, 'Invoice Number')), st: key(at(r, 'STATUS')) === 'cancelled' ? 'x' : '', h: 1, xo: 0, row: n, by: txt(at(r, 'BOOKED BY')).replace(/^Workbook$/, ''), at: unwall(at(r, 'BOOKED ON')), mb: txt(at(r, 'LAST CHANGED BY')), ma: unwall(at(r, 'LAST CHANGED ON')) };
    if (b.st === 'x' && at(r, 'VALUE BEFORE CANCELLING') != null) b.pay = num(at(r, 'VALUE BEFORE CANCELLING')); if (/fee/i.test(txt(at(r, 'RECORD TYPE')))) b.f = 1; if (/on account/i.test(txt(at(r, 'RECORD TYPE')))) b.f = b.oa = 1;
    if (b.st !== 'x') { b.xo = r2(o - (num(pay) - dc - pd)); if (Math.abs(b.xo) < .005) b.xo = 0; }
    if (Math.abs(tv - lineSum(b)) > .005) b.tv = tv;
    R.b.push(b);
  });
  const ph = sh('List Of Physio'); if (ph) { const v = []; ph.eachRow((r, n) => n > 1 && txt(cellV(r.getCell(1))) && v.push(txt(cellV(r.getCell(1))))); if (v.length) R.g.push({ id: 'physios', v }); }
  const sv = sh('List of Services');
  if (sv) {
    const v = []; sv.eachRow((r, n) => {
      const g = i => cellV(r.getCell(i)), nm = norm(g(1)); if (n === 1 || !nm || !num(g(4))) return;
      const ap = norm(g(7)); v.push({ id: 's' + (n - 1), n: nm, f: norm(g(2)) || 'PER SESSION', cat: norm(g(3)), r: g(4), d: parseInt(g(5)) || 45, q: norm(g(6)) || Q3, ap, ...(/discount/i.test(txt(cellV(sv.getRow(1).getCell(8)))) ? { cd: num(g(8)) } : {}), c: colFor(nm), rule: /holiday|saturday/i.test(ap) ? 'after' : /mon-fri/i.test(ap) ? 'normal' : 'all' });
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
/* ---------- the Excel database ----------
   DATA (Corrected) holds everything, one row per session. The other sheets only read from it and are locked. */
const svcText = b => b.l.map(l => `${COL[l.c][1].trim()}${l.n ? ' (' + l.n + ')' : ''}: ${l.q} x ${(+l.r).toFixed(2)}`).join('; ');
function readSvc(s, amounts) {                                // back to service lines, but only while it still agrees with the amount columns
  const L = String(s || '').split(';').map(x => /^\s*(.+?)(?: \((.+)\))?: (\d+) x ([\d.]+)\s*$/.exec(x)).filter(Boolean).map(m => { const c = COLS.find(k => k[1].trim() === m[1]); return c && { c: c[0], q: +m[3], r: +m[4], ...(m[2] ? { n: m[2] } : {}) }; }).filter(Boolean);
  const sum = l => JSON.stringify(COLS.map(([c]) => r2(l.filter(x => x.c === c).reduce((t, x) => t + x.q * x.r, 0))));
  if (!L.length || sum(L) !== sum(amounts)) return amounts;
  return L.map(l => { const v = !l.n && services().find(x => x.c === l.c && x.r === l.r); return v ? { s: v.id, ...l } : l; });
}
/* VAT of an issued invoice, shared over its sessions so that the rows add up to the invoice to the cent. */
function vatRows() {
  const m = {}; live('i').forEach(v => {
    if (v.st === 'x') return; const T = invTotals(v), bs = invBooks(v); let left = T.vat;
    bs.forEach((b, i) => { const p = onInv(v, b), a = i === bs.length - 1 ? r2(left) : v.vt === 'S' ? r2(p * v.vr / (100 + v.vr)) : 0; left -= a; m[b.id] = { vat: a, ex: r2(p - a) }; });
  }); return m;
}
const colL = n => { let s = ''; while (n > 0) { s = String.fromCharCode(65 + (n - 1) % 26) + s; n = Math.floor((n - 1) / 26); } return s; };
const utc = s => s ? new Date(s + 'T00:00:00Z') : null;
async function exportWorkbook(list, label, whole) {
  await lib('exceljs.min.js');
  const wb = new ExcelJS.Workbook(); wb.creator = 'Anita van der Lingen Physiotherapy'; wb.calcProperties = { fullCalcOnLoad: true };
  const ws = wb.addWorksheet('DATA (Corrected)', { views: [{ state: 'frozen', ySplit: 1, zoomScale: 80 }] });
  const M = {}, hist = {}, off = {}, VT = vatRows(); live('c').forEach(c => M[key(c.n)] = c);
  live('a').sort((a, b) => a.ts - b.ts).forEach(a => a.ref && (hist[a.ref] = hist[a.ref] || []).push(`${sTime(a.ts)} ${a.by}: ${a.ac}${a.det ? ' - ' + a.det : ''}`));
  live('i').forEach(v => v.st === 'x' && v.ids.forEach(i => (off[i] = off[i] || []).push(`${v.no} dated ${v.d.split('-').reverse().join('/')} to ${v.bt}, ${vatLabel(v)}${v.vn ? ', VAT no ' + v.vn : ''}, excl R${invTotals(v).ex.toFixed(2)}, VAT R${invTotals(v).vat.toFixed(2)}, incl R${invTotals(v).inc.toFixed(2)}`)));
  list = [...list].sort((a, b) => a.d < b.d ? -1 : a.d > b.d ? 1 : (a.t || '').localeCompare(b.t || '') || a.cl.localeCompare(b.cl));
  const D = 'dd/mm/yyyy', DT = 'dd/mm/yyyy hh:mm', yes = k => ({ b }) => b.m === k ? 'Yes' : null, can = b => b.st === 'x', A = (c, i) => (c.a || [])[i];
  /* heading, width, number format, value; x = { b: booking, c: client, v: invoice, n: row, L: column letters } */
  const base = [
    ['DATE OF SESSION', 12, D, x => utc(x.b.d)], ['GROUP CLIENT NUMBER', 12, 0, x => x.c.gn], ['GROUP CLIENT DESCRIPTION', 18, 0, x => x.c.g], ['CLIENT NUMBER', 12, 0, x => x.c.no], ['CLIENT TYPE', 20, 0, x => TYN[typeOf(x.b)]], ['RATE TYPE', 16, 0, x => x.b.rt], ['CLIENT DESCRIPTION', 24, 0, x => x.b.cl], ['CLIENT VAT NUMBER', 14, 0, x => x.c.vn], ['EMAIL', 22, 0, x => x.c.em], ['PHONE', 14, 0, x => x.c.ph],
    ...COLS.map(([k, h]) => [h, Math.max(10, Math.min(16, h.length)), R0, x => x.b.l.filter(l => l.c === k).reduce((t, l) => t + l.q * l.r, 0) || null]),
    ['Total', 11, R0, x => x.b.tv != null ? x.b.tv : { formula: `SUM(K${x.n}:U${x.n})`, result: lineSum(x.b) }], ['Combo Amount', 10, R0, x => x.b.co], ['Combo Comment', 14, 0, x => x.b.cc],
    ['Total to Pay', 11, R0, ({ b, n, L }) => b.pay == null ? null : can(b) ? 0 : b.h ? (b.dc ? { formula: `${num(b.pay)}-${L['SETTLEMENT DISCOUNT']}${n}`, result: net(b) } : b.pay) : { formula: (b.co ? 'W' : 'V') + n + (b.dc ? `-${L['SETTLEMENT DISCOUNT']}${n}` : ''), result: net(b) }], ['Invoice Number', 15, 0, x => invNo(x.b)], ['Paid', 11, R0, x => x.b.pd || null], ['Total Outstanding', 12, R0, ({ b, n }) => can(b) ? 0 : { formula: `Y${n}-AA${n}`, result: out(b) }],
    ...['Card', 'EFT', 'Cash', 'Vital'].map(m => [m, 6, 0, yes(m)]), ['Date of Receipt', 12, D, x => utc(x.b.rd)], ['Receipt Number', 16, 0, x => x.b.rn]];
  const more = [
    ['FFC6E9B8', ['RECORD TYPE', 14, 0, x => x.b.oa ? 'Payment on account' : x.b.f ? 'Transfer fee' : 'Session'], ['STATUS', 11, 0, x => can(x.b) ? 'Cancelled' : 'Booked'], ['START TIME', 8, 0, x => x.b.t], ['END TIME', 8, 0, x => x.b.e], ['MINUTES', 9, 0, x => x.b.t && x.b.e ? t2m(x.b.e) - t2m(x.b.t) : null], ['PHYSIO', 12, 0, x => x.b.py], ['HOURS', 12, 0, x => x.b.t ? dayKind(x.b.d, x.b.t) === 'after' ? 'After hours' : 'Normal' : null], ['PUBLIC HOLIDAY', 16, 0, x => holiday(x.b.d)],
      ['SERVICES, SESSIONS AND RATES', 46, 0, x => svcText(x.b)], ['SESSIONS QTY', 10, 0, x => x.b.l.reduce((t, l) => t + l.q, 0) || null], ['VALUE BEFORE CANCELLING', 13, R0, x => can(x.b) ? x.b.pay : null]],
    ['FFFFE699', ['PAYMENT STATUS', 12, 0, x => STN[status(x.b)]], ['PAID BY', 12, 0, x => x.b.m], ['SETTLEMENT DISCOUNT', 13, R0, x => x.b.dc || null], ['PAID BY MEDICAL AID', 12, 0, yes('Medical Aid')], ['PHYSIO SERVICES EXCL VAT', 12, R0, x => can(x.b) || x.b.f ? null : exVat(x.b) || null], ['COMMISSION MONTHLY THRESHOLD', 14, R0, x => can(x.b) || !x.b.py || x.b.f ? null : commRule(x.b.py, x.b.d).t || null], ['COMMISSION EARNED ON', 13, R0, x => can(x.b) ? null : commOn(x.b) || null], ['COMMISSION %', 12, '0.##', x => can(x.b) ? null : commPct(x.b.py || '', x.b.d) || null], ['COMMISSION', 12, R0, x => can(x.b) ? null : comm(x.b) || null]],
    ['FFF7C7AC', ['MEDICAL AID', 20, 0, x => x.c.ma], ['MEDICAL AID PLAN', 18, 0, x => x.c.mp], ['MEDICAL AID NUMBER', 18, 0, x => x.c.mn], ['CLIENT USUAL TYPE', 20, 0, x => x.c.n ? TYN[x.c.cty] || 'By service' : null], ['CLIENT RATE TYPE', 18, 0, x => x.c.rt], ['CLIENT ADDRESS 1', 24, 0, x => A(x.c, 0)], ['CLIENT ADDRESS 2', 24, 0, x => A(x.c, 1)], ['CLIENT ADDRESS 3', 24, 0, x => A(x.c, 2)], ['CLIENT USUAL VAT', 14, 0, x => x.c.n ? x.c.vt === 'Z' ? 'Zero rated' : 'Standard rate' : null]],
    ['FFD9C9F2', ['INVOICE DATE', 12, D, x => x.v && utc(x.v.d)], ['INVOICED TO', 26, 0, x => x.v && x.v.il.filter(Boolean).join(', ')], ['DELIVERED TO', 26, 0, x => x.v && x.v.dl.filter(Boolean).join(', ')], ['INVOICE VAT NUMBER', 14, 0, x => x.v && x.v.vn], ['VAT APPLIED', 20, 0, x => x.v && vatLabel(x.v)], ['VAT RATE %', 8, 0, x => x.v && (x.v.vt === 'S' ? x.v.vr : 0)], ['AMOUNT EXCL VAT', 12, R0, x => x.v && (VT[x.b.id] || {}).ex], ['VAT AMOUNT', 12, R0, x => x.v && (VT[x.b.id] || {}).vat], ['AMOUNT INCL VAT', 12, R0, x => x.v && onInv(x.v, x.b)], ['CURRENCY', 10, 0, x => x.v && x.v.cur], ['EXCHANGE RATE', 11, '0.00##', x => x.v && isEuro(x.v) ? x.v.fx : null], ['INVOICE TOTAL IN EURO', 13, '"€"#,##0.00', x => x.v && isEuro(x.v) ? invTotals(invDisp(x.v)).inc : null], ['CANCELLED INVOICES', 44, 0, x => (off[x.b.id] || []).join('; ')]],
    ['FFD9D9D9', ['BOOKED BY', 13, 0, x => x.b.by || (x.b.h ? 'Workbook' : null)], ['BOOKED ON', 17, DT, x => wall(x.b.at)], ['LAST CHANGED BY', 13, 0, x => x.b.mb], ['LAST CHANGED ON', 17, DT, x => wall(x.b.ma)], ['CHANGE HISTORY', 70, 0, x => (hist[x.b.id] || []).join('\n').slice(0, 32000)], ['BOOKING ID', 20, 0, x => x.b.id], ['BLOCKED TIME', 50, 0, () => null],
      ['STATEMENT KEY', 30, 0, ({ b, n, L }) => ({ formula: `IF(${L.STATUS}${n}="Cancelled","",G${n}&"|"&Z${n}&"|"&AH${n}&"|"&${L['PAID BY']}${n})`, result: can(b) ? '' : skey(b) })]]];
  const skey = b => [b.cl, invNo(b), b.rn, b.m].join('|'), K = [...base.map(c => ['FF83CAEB', c]), ...more.flatMap(([f, ...cs]) => cs.map(c => [f, c]))], L = {}; K.forEach(([, c], i) => L[c[0]] = colL(i + 1));
  ws.columns = K.map(([, c]) => ({ width: c[1] }));
  const h = ws.addRow(K.map(([, c]) => c[0])); h.height = 58; h.eachCell((c, i) => { c.font = { name: 'Aptos Narrow', size: 11, bold: true }; c.fill = fill(K[i - 1][0]); c.border = boxB; c.alignment = { wrapText: true, vertical: 'middle', horizontal: 'center' }; });
  const put1 = x => ws.addRow(K.map(([, c]) => { const v = c[3](x); return v === '' || v === undefined || v === false ? null : v; })).font = { name: 'Aptos Narrow', size: 11 };
  list.forEach((b, i) => put1({ b, c: M[key(b.cl)] || {}, v: invOf(b), n: i + 2, L }));
  const seen = new Set(list.map(b => key(b.cl))), idle = whole ? clients().filter(c => !seen.has(key(c.n))) : [];     // clients who have no session yet still belong in DATA
  const own = new Set(['GROUP CLIENT NUMBER', 'GROUP CLIENT DESCRIPTION', 'CLIENT NUMBER', 'CLIENT VAT NUMBER', 'EMAIL', 'PHONE', 'MEDICAL AID', 'MEDICAL AID PLAN', 'MEDICAL AID NUMBER', 'CLIENT USUAL TYPE', 'CLIENT RATE TYPE', 'CLIENT ADDRESS 1', 'CLIENT ADDRESS 2', 'CLIENT ADDRESS 3', 'CLIENT USUAL VAT']);
  idle.forEach(c => ws.addRow(K.map(([, k]) => k[0] === 'CLIENT DESCRIPTION' ? c.n : k[0] === 'CLIENT TYPE' ? TYN[c.cty] || null : k[0] === 'RECORD TYPE' ? 'Client, no session yet' : own.has(k[0]) ? k[3]({ c }) || null : null)).font = { name: 'Aptos Narrow', size: 11 });
  const blk = whole ? blocks().sort((a, b) => a.v.d < b.v.d ? -1 : 1) : [], BK = { 'DATE OF SESSION': r => utc(r.v.d), 'RECORD TYPE': () => 'Blocked time', STATUS: () => 'Blocked', 'START TIME': r => r.v.ad ? null : r.v.t, 'END TIME': r => r.v.ad ? null : r.v.e, PHYSIO: r => r.v.py || 'All physios', 'BLOCKED TIME': r => blkText(r.v), 'BOOKED BY': r => r.v.by, 'BOOKED ON': r => wall(r.v.at) };
  blk.forEach(r => ws.addRow(K.map(([, k]) => BK[k[0]] ? BK[k[0]](r) || null : null)).font = { name: 'Aptos Narrow', size: 11 });
  const N = list.length + idle.length + blk.length + 1, Z = N + 3000, last = colL(K.length);
  K.forEach(([, c], i) => { if (c[2]) ws.getColumn(i + 1).numFmt = c[2]; }); ws.autoFilter = `A1:${last}${N}`; bigSheet(ws, `A1:${last}${N}`); ws.pageSetup.fitToWidth = 6;
  const R = h => `'DATA (Corrected)'!$${L[h]}$2:$${L[h]}$${Z}`, sumBy = (h, by, cell, r) => ({ formula: `SUMIFS(${R(h)},${R(by)},${cell})`, result: r }), look = (h, by, cell, r) => ({ formula: `IFERROR(IF(INDEX(${R(h)},MATCH(${cell},${R(by)},0))="","",INDEX(${R(h)},MATCH(${cell},${R(by)},0))),"")`, result: r || '' });
  const T2P = 'Total to Pay', OUT = 'Total Outstanding', PD = 'Paid';
  /* An extract: grey tab, locked, filters still work. */
  const extract = async (w, range) => { headRow(w); bigSheet(w, range); w.properties.tabColor = { argb: 'FF7F7F7F' }; w.headerFooter.oddHeader = '&L&8Extract of DATA (Corrected). Do not capture information here.'; await w.protect('', { selectLockedCells: true, selectUnlockedCells: true, autoFilter: true, sort: true, formatColumns: true }); };
  const sheet = (n, heads, widths) => { const w = wb.addWorksheet(n, { views: [{ state: 'frozen', ySplit: 1, zoomScale: 80 }] }); w.columns = widths.map(width => ({ width })); w.addRow(heads); return w; };

  const st = sheet('Statement', ['CLIENT DESCRIPTION', 'Invoice Number', 'Receipt Number', ...METHODS, 'Date of Receipt', 'Sum of Total to Pay', 'Sum of Paid', 'Sum of Total Outstanding', 'Paid by'], [26, 15, 18, 8, 8, 8, 9, 8, 14, 15, 15, 17, 13]);
  const G = {}; list.filter(b => b.st !== 'x').forEach(b => { const g = G[skey(b)] = G[skey(b)] || { b, p: 0, d: 0, o: 0 }; g.p += due(b); g.d += num(b.pd); g.o += out(b); });
  const gs = Object.values(G).sort((a, b) => a.b.cl.localeCompare(b.b.cl) || invNo(a.b).localeCompare(invNo(b.b)));
  gs.forEach(({ b, p, d, o }, i) => { const n = i + 2, k = `$A${n}&"|"&$B${n}&"|"&$C${n}&"|"&$M${n}`; st.addRow([b.cl, invNo(b) || null, b.rn || null, ...METHODS.map(m => ({ formula: `IF($M${n}="${m}","Yes","")`, result: b.m === m ? 'Yes' : '' })), look('Date of Receipt', 'STATEMENT KEY', k, utc(b.rd)), sumBy(T2P, 'STATEMENT KEY', k, r2(p)), sumBy(PD, 'STATEMENT KEY', k, r2(d)), sumBy(OUT, 'STATEMENT KEY', k, r2(o)), b.m || null]); });
  const e = gs.length + 1, sum = (c, f) => ({ formula: `SUM(${c}2:${c}${e})`, result: r2(gs.reduce((t, g) => t + g[f], 0)) });
  st.addRow(['Grand Total', ...Array(8).fill(null), sum('J', 'p'), sum('K', 'd'), sum('L', 'o')]).font = { bold: true };
  st.addRow(['Difference from DATA (must be zero)', ...Array(8).fill(null), ...[[T2P, 'J'], [PD, 'K'], [OUT, 'L']].map(([f, c]) => ({ formula: `ROUND(${c}${e + 1}-SUMIFS(${R(f)},${R('STATUS')},"<>Cancelled"),2)`, result: 0 }))]).font = { italic: true };
  st.getColumn(9).numFmt = D; [10, 11, 12].forEach(k => st.getColumn(k).numFmt = R0); await extract(st, `A1:M${e + 2}`);

  const iv = sheet('Invoices', ['Invoice Number', 'Date', 'Invoiced to', 'Customer VAT number', 'VAT applied', 'Amount excl VAT', 'VAT', 'Amount incl VAT', 'Outstanding', 'Status'], [18, 12, 30, 16, 22, 14, 13, 14, 14, 24]);
  const nos = {}; live('i').forEach(v => (whole || list.some(b => v.ids.includes(b.id))) && (nos[v.no] = v)); list.forEach(b => { const n = invNo(b); if (n && !nos[n]) nos[n] = null; });
  Object.entries(nos).sort((a, b) => invKey(a[0]) < invKey(b[0]) ? -1 : 1).forEach(([no, v]) => {
    if (v && v.st === 'x') { const t = invTotals(v); return iv.addRow([no, utc(v.d), v.bt, v.vn || null, vatLabel(v), 0, 0, 0, 0, `Cancelled (was R${t.inc.toFixed(2)})`]); }
    const n = iv.rowCount + 1, k = `$A${n}`, t = v ? invTotals(v) : null, bs = list.filter(b => invNo(b) === no), o = r2(bs.reduce((s, b) => s + out(b), 0)), p = r2(bs.reduce((s, b) => s + (v ? onInv(v, b) : due(b)), 0)), I = 'Invoice Number';
    iv.addRow([no, look('INVOICE DATE', I, k, v && utc(v.d)), v ? look('INVOICED TO', I, k, v.il.filter(Boolean).join(', ')) : look('CLIENT DESCRIPTION', I, k, bs[0].cl), look('INVOICE VAT NUMBER', I, k, v && v.vn), v ? look('VAT APPLIED', I, k, vatLabel(v)) : 'Original workbook', ...(v ? [sumBy('AMOUNT EXCL VAT', I, k, t.ex), sumBy('VAT AMOUNT', I, k, t.vat)] : [null, null]), sumBy(v ? 'AMOUNT INCL VAT' : T2P, I, k, p), sumBy(OUT, I, k, o), { formula: `IF(ABS(I${n})<0.005,"Paid",IF(I${n}<0,"Overpaid","Not paid"))`, result: Math.abs(o) < .005 ? 'Paid' : o < 0 ? 'Overpaid' : 'Not paid' }]);
  });
  iv.getColumn(2).numFmt = D; [6, 7, 8, 9].forEach(k => iv.getColumn(k).numFmt = R0); await extract(iv, `A1:J${iv.rowCount}`);

  const CF = [['GROUP CLIENT NUMBER', 'gn', 14], ['GROUP CLIENT DESCRIPTION', 'g', 24], ['CLIENT NUMBER', 'no', 14], ['CLIENT RATE TYPE', 'rt', 22], ['CLIENT VAT NUMBER', 'vn', 16], ['EMAIL', 'em', 26], ['PHONE', 'ph', 16], ['MEDICAL AID', 'ma', 20], ['MEDICAL AID PLAN', 'mp', 18], ['MEDICAL AID NUMBER', 'mn', 18], ['CLIENT ADDRESS 1', 0, 24], ['CLIENT ADDRESS 2', 1, 24], ['CLIENT ADDRESS 3', 2, 24]];
  const cs = sheet('List of Clients', ['Name and Surname', ...CF.map(f => f[0]), 'Sessions', T2P, PD, OUT], [28, ...CF.map(f => f[2]), 10, 14, 14, 14]), B = {};
  list.forEach(b => { const o = B[key(b.cl)] = B[key(b.cl)] || { n: 0, p: 0, d: 0, o: 0 }; if (!b.f && !can(b)) o.n++; o.p += due(b); o.d += num(b.pd); o.o += out(b); });
  clients().filter(c => whole || seen.has(key(c.n))).forEach((c, i) => { const k = `$A${i + 2}`, o = B[key(c.n)] || { n: 0, p: 0, d: 0, o: 0 }, by = 'CLIENT DESCRIPTION'; cs.addRow([c.n, ...CF.map(([h, f]) => look(h, by, k, typeof f === 'number' ? A(c, f) : c[f])), { formula: `COUNTIFS(${R(by)},${k},${R('RECORD TYPE')},"Session",${R('STATUS')},"Booked")`, result: o.n }, sumBy(T2P, by, k, r2(o.p)), sumBy(PD, by, k, r2(o.d)), sumBy(OUT, by, k, r2(o.o))]); });
  const cc = CF.length + 3; [0, 1, 2].forEach(j => cs.getColumn(cc + j).numFmt = R0); await extract(cs, `A1:${colL(cc + 2)}${cs.rowCount}`);

  const ps = sheet('List Of Physio', ['Physio', 'Sessions', T2P, 'Commission'], [20, 12, 16, 16]); [...new Set([...physios(), ...list.map(b => b.py).filter(Boolean)])].forEach((p, i) => { const k = `$A${i + 2}`, l = list.filter(b => b.py === p && !can(b)); ps.addRow([p, { formula: `COUNTIFS(${R('PHYSIO')},${k},${R('STATUS')},"Booked")`, result: l.length }, sumBy(T2P, 'PHYSIO', k, r2(l.reduce((t, b) => t + due(b), 0))), sumBy('COMMISSION', 'PHYSIO', k, r2(l.reduce((t, b) => t + comm(b), 0)))]); });
  ps.getColumn(3).numFmt = ps.getColumn(4).numFmt = R0; await extract(ps, `A1:D${ps.rowCount}`);
  const ss = sheet('List of Services', ['Type of Service', 'Frequency', 'Category', 'Rate Incl VAT Per Session', 'Duration', 'Session QTY', 'Apply to', 'Cash Settlement Discount Per Session'], [44, 22, 24, 14, 10, 24, 60, 18]);
  services().forEach(s => ss.addRow([s.n, s.f, s.cat || null, s.r, s.d + 'min', s.q, s.ap, s.cd])); ss.getColumn(4).numFmt = ss.getColumn(8).numFmt = R0; await extract(ss, `A1:H${ss.rowCount}`); ss.headerFooter.oddHeader = '&L&8Price list from the app. Change it in the app under Rates and setup.';
  const au = sheet('Audit Trail', ['DATE AND TIME', 'USER', 'ACTION', 'CLIENT', 'SESSION DATE', 'START', 'PHYSIO', 'DETAILS', 'BOOKING ID'], [17, 13, 24, 26, 13, 9, 13, 70, 20]), ids = whole ? null : new Set(list.map(b => b.id));
  live('a').filter(a => !ids || ids.has(a.ref)).sort((a, b) => b.ts - a.ts).forEach(a => au.addRow([wall(a.ts), a.by, a.ac, a.cl, utc(a.d), a.t, a.py, a.det, a.ref].map(v => v || null)));
  au.getColumn(1).numFmt = DT; au.getColumn(5).numFmt = D; au.getColumn(8).alignment = { wrapText: true, vertical: 'top' }; au.autoFilter = `A1:I${au.rowCount}`; await extract(au, `A1:I${au.rowCount}`); au.headerFooter.oddHeader = '&L&8Log written by the app. Do not capture information here.';
  wb.views = [{ activeTab: 0 }];
  await saveFile(`Anita Bookings ${label} ${today()}.xlsx`, await wb.xlsx.writeBuffer(), XL);
}
function headRow(ws) { const r = ws.getRow(1); r.height = 32; r.eachCell(c => { c.font = { bold: true }; c.fill = fill('FF83CAEB'); c.border = boxB; c.alignment = { wrapText: true, vertical: 'middle' }; }); }

/* ---------- invoices ---------- */
const vatLabel = v => v.vt === 'N' ? 'NOT APPLICABLE' : v.vt === 'S' ? `STANDARD RATE ${v.vr}%` : 'ZERO RATED 0%';
const invLine = (v, l) => { const inc = r2(l.q * l.r), vat = v.vt === 'S' ? r2(inc * v.vr / (100 + v.vr)) : 0; return { ...l, inc, vat, ex: r2(inc - vat) }; };
const invLines = v => v.ln.map(l => invLine(v, l));
const invTotals = v => invLines(v).reduce((t, l) => ({ inc: r2(t.inc + l.inc), vat: r2(t.vat + l.vat), ex: r2(t.ex + l.ex) }), { inc: 0, vat: 0, ex: 0 });
const onInv = (v, b) => r2(num(b.pay) - num((v.dcs || {})[b.id]));                // what the invoice charged for this booking; a discount given later is not on it
const invBooks = v => bookings().filter(b => v.ids.includes(b.id));
const invOut = v => v.st === 'x' ? 0 : r2(invBooks(v).reduce((t, b) => t + out(b), 0));
const letter = (ty = 'V') => ty === 'A' ? cfg('letterA', letter('V')) : cfg('letter', { left: ['Anita van der Lingen Physiotherapy', '', ''], right: ['', '', '', '', ''], bank: ['', '', '', ''], foot: ['', '', ''] });
/* Two accounts only when the account numbers differ, not the wording around them. */
const acctOf = ty => { const t = letter(ty).bank; return (/\d{8,}/.exec(t.join('|')) || [t.join('|')])[0]; };
const DISC = 'Settlement discount, paid in cash';
/* The discount on an issued invoice follows the payments on its sessions: added when they are settled in cash, taken off if that payment is undone. Number, date and services stay as issued. */
function followDisc(ids) {
  const seen = new Set(), up = []; ids.map(i => S.b[i]).filter(Boolean).forEach(b => { const v = invOf(b); if (!v || seen.has(v.id)) return; seen.add(v.id);
    const bs = invBooks(v).filter(x => num(x.dc)), dcs = Object.fromEntries(bs.map(x => [x.id, x.dc])), was = v.dcs || {}; if (Object.keys({ ...dcs, ...was }).every(k => num(dcs[k]) === num(was[k]))) return;
    const ln = v.ln.filter(l => l.ds !== DISC); linesFrom(bs).filter(l => l.ds === DISC).forEach(l => { const at = ln.map(x => x.p).lastIndexOf(l.p); ln.splice(at < 0 ? ln.length : at + 1, 0, l); });
    up.push({ ...v, ln, dcs }); });
  if (up.length) put('i', up); return up;
}
function linesFrom(bs) {                                  // one line per patient, service and rate, as on the template
  const m = new Map(), add = (p, ds, q, r) => { const k = p + '|' + ds + '|' + r, o = m.get(k); o ? o.q += q : m.set(k, { p, ds, q, r }); };
  [...bs].sort((a, b) => a.cl.localeCompare(b.cl) || (a.d < b.d ? -1 : 1)).forEach(b => {
    if (Math.abs(lineSum(b) - num(b.pay)) < .005) b.l.forEach(l => l.r && add(b.cl, l.n || COL[l.c][2], l.q, l.r));
    else add(b.cl, (b.co ? 'Combo: ' : 'Agreed price: ') + ([...new Set(b.l.map(l => COL[l.c][2].replace(' (oxygen)', '')))].join(', ') || 'services'), 1, num(b.pay));
    if (b.dc) add(b.cl, DISC, 1, -b.dc);
  });
  return [...m.values()];
}

/* Who treated, who booked and which medical aid applies, per session. Kept with the invoice as it was when issued. */
const onAid = (b, c) => !/private|foreign/i.test(b.rt || '') && !!(c.ma || c.mp || c.mn || /medical aid/i.test(b.rt || ''));
const sessOf = bs => bs.filter(b => !b.f).sort((a, b) => a.d < b.d ? -1 : a.d > b.d ? 1 : a.cl.localeCompare(b.cl)).map(b => { const c = clientBy(b.cl) || {}, m = onAid(b, c); return { d: b.d, p: b.cl, py: b.py || '', by: b.by || '', ma: m ? c.ma || '' : 'Not applicable', mp: m ? c.mp || '' : '', mn: m ? c.mn || '' : '' }; });
const sess = v => v.sd || sessOf(invBooks(v));
const SH = ['DATE', 'PATIENT', 'PHYSIO', 'BOOKED BY', 'MEDICAL AID', 'PLAN', 'MEDICAL AID NO'], sRow = x => [dmy(x.d), x.p, x.py || '–', x.by || '–', x.ma || '–', x.mp || '–', x.mn || '–'];
/* A Euro invoice: the records stay in rand, and the invoice shows each price in Euro, at the exchange rate or as typed. */
const isEuro = v => /euro/i.test(v.cur || '') && num(v.fx) > 0, curF = v => isEuro(v) ? n => money(n).replace('R', '€') : money;
const invDisp = v => isEuro(v) ? { ...v, ln: v.ln.map(l => ({ ...l, r: l.e ?? r2(l.r / v.fx) })) } : v;
const fxNote = v => isEuro(v) && v.vt === 'S' ? (t => `Rand value at R${v.fx} to €1: excl VAT ${money(t.ex)}, VAT ${money(t.vat)}, incl VAT ${money(t.inc)}`)(invTotals(v)) : '';
const LOGO = { A: 'logo.png', V: 'logo-vital.png' };
const bare = L => ![...L.left, ...L.right].some(Boolean);                     // logo only, no address block
function invoiceHTML(v) {
  const fx = fxNote(v), money = curF(v); v = invDisp(v);
  const ty = v.ty || 'V', L = letter(ty), T = invTotals(v), box = (h, rows) => `<div class="ih">${h}</div>${rows.map(r => `<div class="ic">${esc(r) || '&nbsp;'}</div>`).join('')}`;
  return `<div class="paper"><div class="ilogo ${ty}"><img src="${LOGO[ty]}" alt="${ty === 'V' ? 'Vital Recovery' : TYN.A}"></div>${v.st === 'x' ? '<div class="void">CANCELLED</div>' : ''}
  ${bare(L) ? '' : `<div class="i2"><div>${L.left.map(x => `<b>${esc(x)}</b>`).join('')}</div><div>${L.right.map(x => `<b>${esc(x)}</b>`).join('')}</div></div>`}
  <div class="i2"><div>${box('DELIVERED TO:', v.dl)}${box('INVOICED TO:', v.il)}<div class="ivn"><span>CUSTOMER VAT NUMBER:</span><b>${esc(v.vn)}</b></div></div>
  <div class="i22"><div>${box('INVOICE #:', [v.no])}</div><div>${box('DATE:', [dmy(v.d)])}</div><div>${box('VAT APPLIED:', [vatLabel(v)])}</div><div>${box('CURRENCY:', [v.cur])}</div></div></div>
  <div class="scroll"><table class="it"><thead><tr><th>PATIENT<th>DESCRIPTION<th>QTY<th>SESSIONS<th>VAT<th>AMOUNT EXCL VAT<th>AMOUNT INCL VAT</tr></thead><tbody>${invLines(v).map(l => `<tr><td>${esc(l.p)}<td>${esc(l.ds)}<td>${l.q}<td>${money(l.r)}<td>${money(l.vat)}<td>${money(l.ex)}<td>${money(l.inc)}</tr>`).join('')}</tbody><tfoot><tr><td colspan="4">TOTAL<td>${money(T.vat)}<td>${money(T.ex)}<td>${money(T.inc)}</tr></tfoot></table></div>${fx ? `<p class="fxn">${fx}</p>` : ''}
  <div class="scroll"><table class="sdt"><thead><tr>${SH.map(h => `<th>${h}`).join('')}</tr></thead><tbody>${sess(v).map(x => `<tr>${sRow(x).map(t => `<td>${esc(t)}`).join('')}</tr>`).join('')}</tbody></table></div>
  <div class="ibank"><b>BANKING DETAILS:</b>${L.bank.map(x => `<div>${esc(x)}</div>`).join('')}</div>
  <div class="ifoot"><div>${esc(L.foot[0])}</div><div class="${ty === 'V' ? 'y' : 'yb'}">${esc(L.foot[1])}</div><div>${esc(L.foot[2])}</div></div></div>`;
}
async function pdfDoc(ty = 'A') {
  await Promise.all([lib('jspdf.umd.min.js'), lib('fonts.js')]);
  const p = new jspdf.jsPDF({ unit: 'mm', format: 'a4' });
  p.addFileToVFS('r.ttf', CARLITO.r); p.addFont('r.ttf', 'C', 'normal'); p.addFileToVFS('b.ttf', CARLITO.b); p.addFont('b.ttf', 'C', 'bold');
  let ratio = 1; const img = await new Promise((ok, no) => { const i = new Image(); i.onload = () => { ratio = i.width / i.height; const c = document.createElement('canvas'); c.width = i.width; c.height = i.height; c.getContext('2d').drawImage(i, 0, 0); ok(c.toDataURL('image/png')); }; i.onerror = () => no(Error('logo')); i.src = LOGO[ty]; });
  const X = {
    p, img, logo(x, y, h) { p.addImage(img, 'PNG', x, y, h * ratio, h); }, T(s, x, y, o = {}) { p.setFont('C', o.b ? 'bold' : 'normal'); p.setFontSize(o.s || 9); p.setTextColor(...(o.c || [0, 0, 0])); s = String(s ?? ''); let z = o.s || 9; if (o.w) while (z > 5.5 && p.getTextWidth(s) > o.w) p.setFontSize(z -= .25); p.text(s, x, y, { align: o.a || 'left' }); },
    F(c, x, y, w, h) { p.setFillColor(...c); p.rect(x, y, w, h, 'F'); }, B(x, y, w, h) { p.setDrawColor(90); p.setLineWidth(.15); p.rect(x, y, w, h); }
  }; return X;
}
const PE = [15, 71, 97], OR = [192, 79, 21], WH = [255, 255, 255];
async function invoicePDF(v, print) {
  const fx = fxNote(v), money = curF(v); v = invDisp(v);
  const ty = v.ty || 'V', { p, logo, T, F, B } = await pdfDoc(ty), L = letter(ty), x0 = 15, x1 = 195, mid = 110.5, H = 4.5;
  logo(x0, ty === 'V' ? 14 : 11, ty === 'V' ? 27 : 31);
  L.left.forEach((s, i) => T(s, x0, 48 + i * H, { b: 1 })); L.right.forEach((s, i) => T(s, mid, 48 + i * H, { b: 1 }));
  const bar = (s, x, y, w, c = PE, a) => { F(c, x, y, w, 5); T(s, a === 'right' ? x + w - 1 : a === 'center' ? x + w / 2 : x + 1, y + 3.6, { b: 1, s: 10.5, c: WH, a }); };
  const cell = (s, x, y, w, a) => { B(x, y, w, H); T(s, a === 'right' ? x + w - 1 : a === 'center' ? x + w / 2 : x + 1, y + 3.3, { b: 1, a, w: w - 2 }); };
  let y = bare(L) ? 47 : 69; bar('DELIVERED TO:', x0, y, 85); bar('INVOICE #:', mid, y, 44); bar('DATE:', 172, y, 23);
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
  const t = invTotals(v); F(OR, x0, y, 180, 6); T('TOTAL', 16, y + 4.4, { b: 1, s: 12, c: WH }); [[4, t.vat], [5, t.ex], [6, t.inc]].forEach(([i, a]) => R(money(a), i, y + 4.2, { b: 1, c: WH, s: 9.5 })); y += 10; if (fx) { T(fx, 194, y, { s: 8, a: 'right' }); y += 4; }
  const D = [15, 32, 65, 84, 103, 144, 171, 195], dh = () => { F([226, 236, 241], x0, y, 180, 5.5); SH.forEach((h, i) => T(h, D[i] + 1, y + 3.8, { b: 1, s: 7.5, c: PE, w: D[i + 1] - D[i] - 2 })); y += 5.5; }; dh();
  sess(v).forEach(x => { if (y > 278) { p.addPage(); y = 15; dh(); } sRow(x).forEach((s, i) => { B(D[i], y, D[i + 1] - D[i], 5); T(s, D[i] + 1, y + 3.5, { s: 8, w: D[i + 1] - D[i] - 2 }); }); y += 5; });
  y += 7; if (y > 245) { p.addPage(); y = 18; }
  T('BANKING DETAILS:', 194, y, { b: 1, s: 10, a: 'right' }); L.bank.forEach((s, i) => T(s, 194, y + 4.5 + i * 4.3, { s: 8.5, a: 'right' })); y += 28 + Math.max(0, L.bank.filter(Boolean).length - 4) * 4.3;
  T(L.foot[0], 105, y, { s: 7.5, a: 'center' }); if (ty === 'V') F([255, 255, 0], x0, y + 1.5, 180, 4.5); T(L.foot[1], 105, y + 4.7, { b: 1, s: 7.5, a: 'center' }); T(L.foot[2], 105, y + 9, { s: 7.5, a: 'center' });
  if (v.st === 'x') T('CANCELLED', 105, 60, { b: 1, s: 34, c: [200, 30, 30], a: 'center' });
  await outPDF(`Invoice ${v.no} ${v.bt}.pdf`, p, print);
}
const XL = 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet';
const logoBuf = async ty => LOGO[ty].startsWith('data:') ? unb64(LOGO[ty].split(',')[1]).buffer : (await fetch(LOGO[ty])).arrayBuffer();
async function invoiceXLSX(v) {
  const fx = fxNote(v), NF = isEuro(v) ? '"€"#,##0.00' : '"R"#,##0.00'; v = invDisp(v);
  await lib('exceljs.min.js'); const wb = new ExcelJS.Workbook(), ty = v.ty || 'V', ws = wb.addWorksheet(ty === 'V' ? 'VITAL Invoice' : 'Anita VAT Invoice', { views: [{ showGridLines: false }] }), L = letter(ty);
  wb.calcProperties = { fullCalcOnLoad: true };
  ws.columns = [4.3, 28.9, 27, 6.6, 12.1, 13.5, 13.5, 14].map(width => ({ width })); const f = (s = 10, b = true, c) => ({ name: 'Calibri', size: s, bold: b, ...(c ? { color: { argb: c } } : {}) }), W = 'FFFFFFFF';
  const set = (a, val, font = f(), o = {}) => { const c = ws.getCell(a); c.value = val === '' ? null : val; c.font = font; if (o.bg) c.fill = fill(o.bg); if (o.b) c.border = { top: hair, left: hair, bottom: hair, right: hair }; if (o.a) c.alignment = { horizontal: o.a, vertical: 'middle', wrapText: !!o.wr }; if (o.nf) c.numFmt = o.nf; return c; };
  ws.getRow(1).height = 91; ws.addImage(wb.addImage({ buffer: await logoBuf(ty), extension: 'png' }), { tl: { col: 1, row: 0 }, ext: ty === 'V' ? { width: 400, height: 115 } : { width: 212, height: 120 } });
  L.left.forEach((s, i) => set('B' + (3 + i), s)); L.right.forEach((s, i) => set('E' + (3 + i), s)); if (bare(L)) [2, 3, 4, 5, 6, 7].forEach(i => ws.getRow(i).height = 4);
  const row2 = (n, s, o) => { ws.mergeCells(`B${n}:C${n}`); set('B' + n, s, o ? f(12, true, W) : f(), o ? { bg: PETROL } : { b: 1, a: 'left' }); };
  const e2 = (n, s, o, a) => { ws.mergeCells(`E${n}:F${n}`); set('E' + n, s, o ? f(12, true, W) : f(), { ...(o ? { bg: PETROL } : { b: 1 }), a }); };
  let n = 8; row2(n, 'DELIVERED TO:', 1); e2(n, 'INVOICE #:', 1); set('H8', 'DATE:', f(12, true, W), { bg: PETROL }); e2(9, v.no); set('H9', new Date(v.d + 'T00:00:00Z'), f(), { b: 1, nf: 'dd/mm/yyyy', a: 'right' });
  v.dl.forEach(s => row2(++n, s)); n += 2; row2(n, 'INVOICED TO:', 1); v.il.forEach(s => row2(++n, s));
  e2(n, 'VAT APPLIED:', 1, 'center'); set('H' + n, 'CURRENCY:', f(12, true, W), { bg: PETROL, a: 'right' }); n++;
  set('B' + n, 'CUSTOMER VAT NUMBER:', f(12, true, W), { bg: ORANGE }); set('C' + n, v.vn, f(), { b: 1, a: 'left' }); e2(n, vatLabel(v), 0, 'center'); set('H' + n, v.cur, f(), { b: 1, a: 'right' });
  n += 2; ws.getRow(n).height = 31.5; ['PATIENT', 'DESCRIPTION', 'QTY', 'SESSIONS', 'VAT', 'AMOUNT EXCL VAT', 'AMOUNT INCL VAT'].forEach((s, i) => set('BCDEFGH'[i] + n, s, f(10, true, W), { bg: PETROL, wr: 1, a: i > 2 ? 'right' : i === 2 ? 'center' : 'left' }));
  const a = n + 1; invLines(v).forEach(l => {
    n++; ws.getRow(n).height = 20; const k = v.vt === 'S' ? v.vr : 0, nf = NF;
    set('B' + n, l.p, f(10, false), { b: 1 }); set('C' + n, l.ds, f(10, false), { b: 1 }); set('D' + n, l.q, f(10, false), { b: 1, a: 'center' }); set('E' + n, l.r, f(10, false), { b: 1, nf });
    set('H' + n, { formula: `ROUND(D${n}*E${n},2)`, result: l.inc }, f(), { b: 1, nf }); set('F' + n, { formula: `ROUND(H${n}*${k}/${100 + k},2)`, result: l.vat }, f(), { b: 1, nf }); set('G' + n, { formula: `H${n}-F${n}`, result: l.ex }, f(), { b: 1, nf });
  });
  const z = n++, t = invTotals(v); ws.getRow(n).height = 20; 'BCDEFGH'.split('').forEach(c => set(c + n, c === 'B' ? 'TOTAL' : null, f(c === 'B' ? 14 : 10, true, W), { bg: ORANGE }));
  [['F', t.vat], ['G', t.ex], ['H', t.inc]].forEach(([c, r]) => { const k = ws.getCell(c + n); k.value = { formula: `SUM(${c}${a}:${c}${z})`, result: r }; k.numFmt = NF; });
  if (fx) { n++; ws.mergeCells(`B${n}:H${n}`); set('B' + n, fx, f(8, false), { a: 'right' }); }
  n += 2; const dr = (c, s, h) => { ws.mergeCells(`D${n}:E${n}`); ['B', 'C', 'D', 'F', 'G', 'H'].forEach((k, i) => set(k + n, s[i], f(9, h, h ? PETROL : undefined), { b: 1, a: 'left', ...(h ? { bg: 'FFE2ECF1' } : {}) })); };
  dr(0, ['PATIENT AND DATE', 'MEDICAL AID', 'PLAN', 'MEDICAL AID NO', 'PHYSIO', 'BOOKED BY'], true); sess(v).forEach(x => { n++; const r = sRow(x); dr(0, [r[1] + ', ' + r[0], r[4], r[5], r[6], r[2], r[3]], false); });
  n += 2; set('H' + n, 'BANKING DETAILS:', f(11), { a: 'right' }); L.bank.forEach(s => set('H' + ++n, s, f(9, false), { a: 'right' })); n++;
  L.foot.forEach((s, i) => { n++; ws.mergeCells(`B${n}:H${n}`); set('B' + n, s, f(8, i === 1), { a: 'center', ...(i === 1 && ty === 'V' ? { bg: 'FFFFFF00' } : {}) }); });
  if (v.st === 'x') set('E1', 'CANCELLED', f(26, true, 'FFC81E1E'));
  ws.pageSetup = { paperSize: 9, orientation: 'portrait', fitToPage: true, fitToWidth: 1, fitToHeight: 0, printArea: `B1:H${n}`, margins: { left: .5, right: .5, top: .5, bottom: .5, header: .3, footer: .3 } };
  await saveFile(`Invoice ${v.no} ${v.bt}.xlsx`, await wb.xlsx.writeBuffer(), XL);
}

/* ---------- statements ---------- */
/* What is owed on these sessions at a date, by age of the session. Overpayments settle the oldest sessions first. */
function ageOf(all, to) {
  const age = [0, 0, 0, 0], end = toD(to || today()); let cr = 0; all.forEach(b => { const dd = Math.round((end - toD(b.d)) / 864e5), o = out(b); if (o < 0) cr -= o; else age[dd <= 30 ? 0 : dd <= 60 ? 1 : dd <= 90 ? 2 : 3] += o; });
  for (let i = 3; i >= 0; i--) { const x = Math.min(cr, age[i]); age[i] -= x; cr -= x; } age[0] -= cr; return age.map(r2);
}
function statement(name, from, to, open, ty = '') {
  const k = key(name), mem = new Set(live('c').filter(c => key(c.n) === k || key(c.g) === k).map(c => key(c.n))); mem.add(k);
  const all = bookings().filter(b => mem.has(key(b.cl)) && b.st !== 'x' && (!ty || typeOf(b) === ty) && (!to || b.d <= to)).sort((a, b) => a.d < b.d ? -1 : 1);
  const bf = r2(all.filter(b => from && b.d < from).reduce((t, b) => t + out(b), 0));
  let rows = all.filter(b => !from || b.d >= from); if (open) rows = rows.filter(b => Math.abs(out(b)) > .005);
  const sum = f => r2(rows.reduce((t, b) => t + f(b), 0));
  const two = !ty && acctOf('A') !== acctOf('V'), byT = two ? ['A', 'V'].map(t => [t, r2(all.filter(b => typeOf(b) === t).reduce((x, b) => x + out(b), 0))]) : null;
  return { name, ty, byT, from, to: to || today(), rows, bf, pay: sum(due), pd: sum(b => num(b.pd)), out: sum(out), bal: r2(bf + sum(out)), age: ageOf(all, to), multi: mem.size > 1, c: clientBy(name) || {}, open };
}
const desc = b => b.oa ? 'Payment on account' : b.f ? 'International transfer fee' : b.l.map(l => (l.n || COL[l.c][2].replace('Physiotherapy services', 'Physio').replace(' (oxygen)', '')) + (l.q > 1 ? ' x' + l.q : '')).join(', ') + (b.co ? ' (combo)' : '') || b.cc || 'Session';
/* What makes up one transaction: services, any price adjustment, the payment and what is left. */
function detail(b) {
  const L = b.l.map(l => ({ t: l.n || COL[l.c][2], q: l.q, r: l.r, a: r2(l.q * l.r) })), dif = r2(num(b.pay) - lineSum(b));
  if (b.oa) L.push({ t: 'Payment on account', q: '', r: 0, a: 0 }); else if (Math.abs(dif) > .005) L.push({ t: !b.l.length ? 'Session, amount as captured' : b.co ? 'Combo price adjustment' : b.pay == null ? 'Not charged in the workbook' : 'Agreed price adjustment', a: dif });
  if (b.dc) L.push({ t: 'Settlement discount' + (b.m === 'Cash' ? ', paid in cash' : ''), a: -b.dc });
  return { L, pay: net(b), pd: num(b.pd), how: [b.m, b.rd && dmy(b.rd), b.rn && 'receipt ' + b.rn].filter(Boolean).join(', '), out: out(b), head: [b.t && b.t + (b.e ? '–' + b.e : ''), b.py && 'Physio: ' + b.py, b.by && 'Booked by: ' + b.by, invNo(b) && 'Invoice: ' + invNo(b)].filter(Boolean).join('  |  ') };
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
  const X = await pdfDoc(), { p, img, T, F } = X, L = letter('A'); X.logo(15, 11, 26); T('TRANSACTION DETAIL', 195, 24, { b: 1, s: 17, a: 'right', c: PE }); T(title, 195, 31, { b: 1, s: 10, a: 'right', w: 95 });
  L.left.forEach((x, i) => T(x, 15, 42 + i * 4.5, { b: 1 })); L.right.slice(0, 3).forEach((x, i) => T(x, 110, 42 + i * 4.5, { b: 1 })); drawDetail(X, rows, 58);
  await outPDF(name, p, print);
}
const AG = ['0–30 days', '31–60 days', '61–90 days', 'Over 90 days'];
async function statementPDF(s, print) {
  const X = await pdfDoc(s.ty || 'A'), { p, T, F, B } = X, L = letter(s.ty || 'A'), spots = []; X.logo(15, s.ty === 'V' ? 14 : 11, s.ty === 'V' ? 27 : 31); T('Date: ' + dmy(today()), 195, 31, { b: 1, s: 10, a: 'right' }); if (s.ty) T(TYN[s.ty] + ' services only', 195, 36.5, { b: 1, s: 9, a: 'right' }); T('STATEMENT', 195, 24, { b: 1, s: 22, a: 'right', c: PE });
  L.left.forEach((x, i) => T(x, 15, 48 + i * 4.5, { b: 1 })); L.right.forEach((x, i) => T(x, 110.5, 48 + i * 4.5, { b: 1 }));      // the same letterhead as on the invoice
  F(PE, 15, 69, 85, 5); T('CLIENT:', 16, 72.6, { b: 1, s: 10.5, c: WH }); [s.name, ...(s.c.a || []), s.c.vn ? 'VAT No: ' + s.c.vn : ''].filter(Boolean).slice(0, 5).concat(['', '', '', '', '']).slice(0, 5).forEach((x, i) => { B(15, 74 + i * 4.5, 85, 4.5); T(x, 16, 77.3 + i * 4.5, { b: 1, w: 83 }); });
  F(PE, 110.5, 69, 84.5, 5); T('PERIOD:', 111.5, 72.6, { b: 1, s: 10.5, c: WH }); B(110.5, 74, 84.5, 4.5); T((s.from ? dmy(s.from) : 'All sessions') + ' to ' + dmy(s.to), 111.5, 77.3, { b: 1 }); F(OR, 110.5, 82, 84.5, 6); T('BALANCE DUE:', 111.5, 86.3, { b: 1, s: 11, c: WH }); T(money(s.bal), 194, 86.3, { b: 1, s: 11, c: WH, a: 'right' });
  let y = 101; const C = s.multi ? [15, 31, 57, 90, 107, 122, 143, 160, 177, 195] : [15, 31, 31, 77, 96, 112, 140, 158, 176, 195], R = (x, i, yy, o = {}) => T(x, C[i + 1] - 1, yy, { a: 'right', s: 8, ...o });
  const head = () => { F(PE, 15, y, 180, 6); ['DATE', 'PATIENT', 'SERVICE', 'PHYSIO', 'INVOICE', 'RECEIPT'].forEach((h, i) => (s.multi || i !== 1) && T(h, C[i] + 1, y + 4, { b: 1, s: 8, c: WH })); ['TO PAY', 'PAID', 'BALANCE'].forEach((h, i) => R(h, 6 + i, y + 4, { b: 1, c: WH })); y += 6; }; head();
  const row = (c, o = {}) => { if (y > 272) { p.addPage(); y = 15; head(); } c.forEach((x, i) => i < 6 ? (s.multi || i !== 1) && T(x, C[i] + 1, y + 3.7, { s: 8, w: C[i + 1] - C[i] - 2, ...o }) : R(x, i, y + 3.7, o)); p.setDrawColor(200); p.setLineWidth(.1); p.line(15, y + 5, 195, y + 5); y += 5; };
  if (s.bf) row([dmy(s.from), '', 'Balance brought forward', '', '', '', '', '', money(s.bf)], { b: 1 });
  s.rows.forEach(b => { row([dmy(b.d), b.cl, desc(b), b.py, invNo(b), [b.m, b.rn, b.rd && dmy(b.rd)].filter(Boolean).join(' '), money(due(b)), money(num(b.pd)), money(out(b))], V.sdt ? { c: [29, 78, 160] } : {}); spots.push([b.id, p.getNumberOfPages(), y - 5]); });
  if (y > (s.byT ? 215 : 245)) { p.addPage(); y = 15; } F(OR, 15, y, 180, 6.5); T('TOTAL DUE', 16, y + 4.6, { b: 1, s: 11, c: WH }); R(money(s.pay), 6, y + 4.5, { b: 1, c: WH, s: 9 }); R(money(s.pd), 7, y + 4.5, { b: 1, c: WH, s: 9 }); R(money(s.bal), 8, y + 4.5, { b: 1, c: WH, s: 9 }); y += 12;
  AG.forEach((h, i) => { F([226, 236, 241], 15 + i * 27, y, 26.5, 5); T(h, 28 + i * 27, y + 3.6, { b: 1, s: 8, a: 'center' }); B(15 + i * 27, y + 5, 26.5, 5.5); T(money(s.age[i]), 28 + i * 27, y + 8.8, { a: 'center' }); });
  if (s.byT) { y += 17; s.byT.forEach(([t, a], i) => { const x = 15 + i * 92; F(PE, x, y, 88, 5.5); T(`${TYN[t]}: ${money(a)}`, x + 1.5, y + 4, { b: 1, s: 9.5, c: WH }); T('Banking details', x + 1.5, y + 10, { b: 1, s: 9 }); letter(t).bank.forEach((b, j) => T(b, x + 1.5, y + 14.3 + j * 4.3, { s: 8.5, w: 85 })); }); y += 38 + Math.max(0, ...['A', 'V'].map(t => letter(t).bank.filter(Boolean).length - 4)) * 4.3; }
  else { T('BANKING DETAILS:', 194, y + 3, { b: 1, s: 10, a: 'right' }); L.bank.forEach((x, i) => T(x, 194, y + 7.5 + i * 4.3, { s: 8.5, a: 'right' })); y += 31 + Math.max(0, L.bank.filter(Boolean).length - 4) * 4.3; } if (y > 278) { p.addPage(); y = 18; } T(L.foot[0].replace('invoice', 'statement'), 105, y, { s: 7.5, a: 'center' }); if (s.ty === 'V') F([255, 255, 0], 15, y + 1.5, 180, 4.5); T(L.foot[1], 105, y + 4.7, { b: 1, s: 7.5, a: 'center' }); T(L.foot[2], 105, y + 9, { s: 7.5, a: 'center' });
  if (V.sdt && s.rows.length) {                                              // every row of the statement jumps to its detail
    p.addPage(); T('TRANSACTION DETAIL', 15, 20, { b: 1, s: 14, c: PE }); T(`${s.name}, ${s.from ? dmy(s.from) : 'all sessions'} to ${dmy(s.to)}`, 195, 20, { s: 9, a: 'right', w: 110 });
    const at = drawDetail(X, s.rows, 26), last = p.getNumberOfPages(); spots.forEach(([id, pg, yy]) => { p.setPage(pg); p.link(15, yy, 180, 5, { pageNumber: at[id].pg, magFactor: 'XYZ', zoom: 0, top: at[id].y }); }); p.setPage(last);
  }
  const np = p.getNumberOfPages(); for (let i = 1; i <= np; i++) { p.setPage(i); T(`Statement: ${s.name}, ${dmy(today())}`, 15, 291, { s: 7.5, c: [90, 90, 90], w: 120 }); T(`Page ${i} of ${np}`, 195, 291, { s: 7.5, a: 'right', c: [90, 90, 90] }); }
  await outPDF(`Statement ${s.name} ${s.to}.pdf`, p, print);
}
async function statementXLSX(s) {
  await lib('exceljs.min.js'); const wb = new ExcelJS.Workbook(), ws = wb.addWorksheet('Statement', { views: [{ showGridLines: false, zoomScale: 90 }] }), L = letter(s.ty || 'A'); wb.calcProperties = { fullCalcOnLoad: true };
  ws.columns = [12, 24, 34, 13, 16, 18, 8, 8, 8, 9, 8, 14, 13, 13, 15].map(width => ({ width })); ws.getRow(1).height = 80; ws.addImage(wb.addImage({ buffer: await logoBuf(s.ty || 'A'), extension: 'png' }), { tl: { col: 0, row: 0 }, ext: s.ty === 'V' ? { width: 345, height: 99 } : { width: 184, height: 104 } });
  [0, 1, 2, 3, 4].forEach(i => ws.addRow([L.left[i] || null, null, null, L.right[i] || null]).font = { bold: true, size: 10 }); ws.addRow([]);      // the same letterhead as on the invoice
  [['STATEMENT: ' + s.name + (s.ty ? ' (' + TYN[s.ty] + ' services only)' : '')], ['Period: ' + (s.from ? dmy(s.from) : 'All sessions') + ' to ' + dmy(s.to)], ['Balance due: ' + money(s.bal)], [...(s.c.a || []), s.c.vn ? 'VAT No: ' + s.c.vn : ''].filter(Boolean).length ? [[...(s.c.a || []), s.c.vn ? 'VAT No: ' + s.c.vn : ''].filter(Boolean).join(', ')] : [], []].forEach((r, i) => ws.addRow(r).font = { bold: i < 3, size: i ? 10 : 14 });
  const h = ws.addRow(['Date', 'CLIENT DESCRIPTION', 'Service', 'Physio', 'Invoice Number', 'Receipt Number', ...METHODS, 'Date of Receipt', 'Total to Pay', 'Paid', 'Total Outstanding']); h.eachCell(c => { c.font = { bold: true, color: { argb: 'FFFFFFFF' } }; c.fill = fill(PETROL); c.alignment = { wrapText: true, vertical: 'middle' }; });
  const a = ws.rowCount + 1, U = d => d ? new Date(d + 'T00:00:00Z') : null; if (s.bf) ws.addRow([U(s.from), null, 'Balance brought forward', ...Array(11).fill(null), s.bf]);
  s.rows.forEach(b => { const n = ws.rowCount + 1; ws.addRow([U(b.d), b.cl, desc(b), b.py || null, invNo(b) || null, b.rn || null, ...METHODS.map(m => b.m === m ? 'Yes' : null), U(b.rd), due(b), num(b.pd), { formula: `M${n}-N${n}`, result: out(b) }]); });
  const z = Math.max(a, ws.rowCount), t = ws.addRow(['Grand Total', ...Array(11).fill(null), ...[['M', s.pay], ['N', s.pd], ['O', s.bal]].map(([c, result]) => ({ formula: `SUM(${c}${a}:${c}${z})`, result }))]); for (let i = 1; i < 16; i++) { t.getCell(i).font = { bold: true, color: { argb: 'FFFFFFFF' } }; t.getCell(i).fill = fill(ORANGE); }
  ws.addRow([]); const ah = ws.addRow([null, ...AG]), av = ws.addRow([null, ...s.age]); ah.font = { bold: true }; av.eachCell(c => c.numFmt = R0); ws.addRow([]); (s.byT ? s.byT : [['', 0]]).forEach(([t, a]) => ['BANKING DETAILS' + (t ? ` ${TYN[t].toUpperCase()}, balance ${money(a)}` : '') + ':', ...(t ? letter(t) : letter(s.ty || 'A')).bank].forEach((x, i) => ws.addRow([x]).font = { bold: !i })); ws.addRow([]); L.foot.forEach((x, i) => { const r = ws.addRow([i ? x : x.replace('invoice', 'statement')]); r.font = { bold: i === 1, size: 8 }; ws.mergeCells(r.number, 1, r.number, 15); r.getCell(1).alignment = { horizontal: 'center' }; });
  for (let r = a; r <= z + 1; r++) { [1, 12].forEach(c => ws.getCell(r, c).numFmt = 'dd/mm/yyyy'); [13, 14, 15].forEach(c => ws.getCell(r, c).numFmt = R0); }
  ws.pageSetup = { paperSize: 9, orientation: 'landscape', fitToPage: true, fitToWidth: 1, fitToHeight: 0, printArea: `A1:O${ws.rowCount}`, margins: { left: .315, right: .315, top: .354, bottom: .354, header: .315, footer: .315 } };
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
  wb.eachSheet(w => w.eachRow(r => r.eachCell(c => { c.font = { size: 10, ...(c.font || {}), name: 'Calibri' }; })));
  await saveFile(`Statement ${s.name} ${s.to}.xlsx`, await wb.xlsx.writeBuffer(), XL);
}

/* ---------- print or download the page on screen ----------
   Every tab goes through here: the page is built once more without paging, and its tables become the print-out or the workbook. */
const MON = Object.fromEntries(MN.map((m, i) => [m, i + 1])), MNY = /^-?R[\d,]+\.\d\d$/;
function cellOf(td) {
  const c = td.cloneNode(true); c.querySelectorAll('button.quiet').forEach(e => e.remove()); c.querySelectorAll('br').forEach(e => e.replaceWith(' '));
  const bx = c.querySelector('input[type=checkbox][data-ml]'); if (bx) return { s: bx.hasAttribute('checked') ? 'Yes' : 'No', v: bx.hasAttribute('checked') ? 'Yes' : 'No', k: 's' };
  const f = c.querySelector('select,input:not([type=checkbox])'); let s = f ? f.tagName === 'SELECT' ? (f.querySelector('option[selected]') || f.options[0] || {}).textContent : f.getAttribute('value') : c.textContent; s = norm(s || ''); let m;
  if (MNY.test(s)) return { s, v: td.dataset.x ? +td.dataset.x : +s.replace(/[R,]/g, ''), k: 'm' };
  if (/^\d+(\.\d+)?%$/.test(s)) return { s, v: r2(parseFloat(s)) / 100, k: 'p' };
  if (/^-?\d+(\.\d+)?$/.test(s) && (td.classList.contains('n') || f && f.getAttribute('inputmode')) ) return { s, v: +s, k: 'n' };
  if (m = /^(?:(?:Mon|Tue|Wed|Thu|Fri|Sat|Sun) )?(\d{1,2}) ([A-Z][a-z]{2,3}) (\d{4})(?: (\d\d:\d\d))?$/.exec(s)) if (MON[m[2]]) return { s, v: new Date(`${m[3]}-${pad(MON[m[2]])}-${pad(m[1])}T${m[4] || '00:00'}:00Z`), k: m[4] ? 't' : 'd' };
  if (m = /^(\d\d)\/(\d\d)\/(\d{4}) (\d\d:\d\d)$/.exec(s)) return { s, v: new Date(`${m[3]}-${m[2]}-${m[1]}T${m[4]}:00Z`), k: 't' };
  return { s, v: s || null, k: 's' };
}
const addTable = (h, heads, rows) => ({ h, heads, right: heads.map(() => false), rows: rows.map(r => ({ c: r.map(x => ({ s: String(x ?? ''), v: x ?? null, k: 's' })) })) });
function pageModel() {
  const keep = { ...V }, tab = V.tab; V.full = true; V.pg = V.cpg = V.apg = 0; let html;
  try { html = tab === 'cal' && fold(V.cs).length < 2 ? calList() : { cal, tx, bank, inv, stm, age, phy, cli, rate, data, usr, aud }[tab](); } finally { Object.keys(V).forEach(k => k in keep || delete V[k]); Object.assign(V, keep); }
  const T = document.createElement('template'); T.innerHTML = html; const R = T.content, title = norm((R.querySelector('h1') || {}).textContent || 'Page'), S = [];
  R.querySelectorAll('table').forEach(t => {
    const H = [...t.querySelectorAll('thead th')], use = H.map((h, i) => norm(h.textContent) ? i : -1).filter(i => i >= 0), right = use.map(i => H[i].classList.contains('n'));
    const rows = [...t.querySelectorAll('tbody tr')].map(r => ({ tot: r.classList.contains('tot'), c: use.map(i => r.cells[i] ? cellOf(r.cells[i]) : { s: '', v: null, k: 's' }) }));
    const w = t.closest('.scroll'), b = w && w.previousElementSibling, h = b && b.tagName === 'H2' ? norm(b.textContent) : '';
    if (rows.length && !rows.some(r => r.tot) && ['tx', 'inv', 'cli'].includes(tab)) rows.push({ tot: 1, c: use.map((_, i) => { if (!i) return { s: 'Total', v: 'Total', k: 's' }; if (!rows.some(r => r.c[i].k === 'm')) return { s: '', v: null, k: 's' }; const v = r2(rows.filter(r => tab !== 'inv' || r.c[r.c.length - 1].s !== 'Cancelled').reduce((t, r) => t + (r.c[i].k === 'm' ? r.c[i].v : 0), 0)); return { s: money(v), v, k: 'm' }; }) });
    S.push({ h, heads: use.map(i => norm(H[i].textContent)), right, rows });
  });
  if (tab === 'rate') { const y = +V.d.slice(0, 4), L = letter(); S.push(addTable('Physios', ['Physio'], physios().map(p => [p])), addTable(`Public holidays ${y}`, ['Date', 'Holiday'], [...Object.entries(holidays(y)), ...cfg('hols', []).map(h => [h.d, h.n])].sort().map(([d, n]) => [dmy(d), n])), addTable('Setup', ['Item', 'Value'], [['Standard VAT rate', vatRate() + '%'], ['Next Vital invoice number', nextInvNo()], ['Anita van der Lingen invoice numbers', 'A, invoice date, number for the day, such as ' + nextInvNo('A')], ['Practice and address', L.left.filter(Boolean).join(', ')], ['Contact and registration', L.right.filter(Boolean).join(', ')], ['Banking details', L.bank.filter(Boolean).join(', ')]])); }
  if (tab === 'data') { const B = bookings(); S.push(addTable('Records in the app', ['Records', 'Number'], [['Sessions', B.filter(b => !b.f).length], ['Clients', clients().length], ['Invoices', live('i').length], ['Physios', physios().length], ['Audit trail entries', live('a').length]]), addTable('Rows to check from the workbook', ['Check', 'Rows'], Object.values(CHECKS).map(([n, f]) => [n, B.filter(f).length]))); S.slice(-2).forEach(s => { s.right[1] = true; s.rows.forEach(r => r.c[1].k = 'n'); }); }
  const per = (a, b) => a || b ? `${a ? dmy(a) : 'Start'} to ${b ? dmy(b) : 'latest'}` : '', so = (v, t) => v ? t + v : '';
  const sub = { bank: [per(V.bfr, V.bto), V.bs !== 'all' && 'Status: ' + (V.bs === 'todo' ? 'Still to allocate' : BST[V.bs]), so(V.bq, 'Search: ')], tx: [per(V.from, V.to), V.ty && TYN[V.ty], so(V.q, 'Search: '), V.mth && 'Paid by: ' + (V.mth === 'none' ? 'not recorded' : V.mth), V.st !== 'all' && 'Status: ' + (STN[V.st] || { owing: 'Any amount owing', uninv: 'Not invoiced yet' }[V.st] || (CHECKS[V.st] || [''])[0])], cal: [so(V.ph, 'Physio: '), fold(V.cs).length > 1 && 'Name: ' + norm(V.cs)], phy: [phyPer()], cli: [so(V.cq, 'Search: ')], aud: [per(V.auf, V.auz), so(V.auu, 'User: '), so(V.aut, 'Action: '), so(V.auq, 'Search: ')], age: ['At ' + dmy(V.ad || today()), V.agt && TYN[V.agt], V.agf && AGF.find(x => x[0] === V.agf)[1], so(V.agr, 'Rate type: '), so(V.agq, 'Search: ')], stm: [V.mail ? 'To ' + dmy(V.md) : 'At ' + dmy(today())] }[tab] || [];
  return { title, sub: sub.filter(Boolean).join('  |  '), S: S.filter(s => s.rows.length) };
}
const pageName = M => (M.title + (M.sub ? ' ' + M.sub : '')).replace(/[\\/:*?"<>|–]+/g, '-').replace(/\s+/g, ' ').slice(0, 90).trim();
async function pagePDF() {
  const M = pageModel(); if (!M.S.length) throw Error('There is nothing on this page to print.');
  const X = await pdfDoc(), { p, img, T, F } = X; p.addPage('a4', 'landscape'); p.deletePage(1); const W = 281, x0 = 8, end = 199;
  X.logo(x0, 5, 19); T(M.title, 289, 14, { b: 1, s: 15, a: 'right', c: PE, w: 200 }); if (M.sub) T(M.sub, 289, 20, { s: 9, a: 'right', w: 200 }); let y = 27;
  for (const s of M.S) {
    const fs = s.heads.length > 9 ? 7 : 8, lh = fs * .42, wd = (t, b) => { p.setFont('C', b ? 'bold' : 'normal'); p.setFontSize(fs); return p.getTextWidth(t); };
    const full = s.heads.map((h, i) => Math.max(wd(h, 1), ...s.rows.map(r => wd(r.c[i].s, r.tot))) + 3), least = s.heads.map((h, i) => Math.min(full[i], s.right[i] || s.rows.some(r => 'mdt'.includes(r.c[i].k)) ? full[i] : 24));
    let C = full, tot = full.reduce((a, b) => a + b, 0); if (tot > W) { const base = least.reduce((a, b) => a + b, 0), k = Math.max(0, (W - base) / (tot - base)); C = least.map((m, i) => m + (full[i] - m) * k); tot = C.reduce((a, b) => a + b, 0); if (tot > W) C = C.map(c => c * W / tot); } else if (s.heads.length > 3) C = full.map(c => c * W / tot);
    const at = C.map((c, i) => x0 + C.slice(0, i).reduce((a, b) => a + b, 0)), tw = C.reduce((a, b) => a + b, 0);
    const head = () => { F(PE, x0, y, tw, 6); s.heads.forEach((h, i) => T(h, s.right[i] ? at[i] + C[i] - 1.5 : at[i] + 1.5, y + 4.1, { b: 1, s: fs, c: WH, a: s.right[i] ? 'right' : 'left', w: C[i] - 2.5 })); y += 6; };
    if (y > end - 25) { p.addPage('a4', 'landscape'); y = 12; } if (s.h) { T(s.h, x0, y + 4, { b: 1, s: 11, c: PE }); y += 7; } head();
    for (const r of s.rows) {
      p.setFont('C', r.tot ? 'bold' : 'normal'); p.setFontSize(fs); const c = r.c.map((x, i) => s.right[i] || x.k !== 's' ? [x.s] : p.splitTextToSize(x.s, C[i] - 2.5)), hh = Math.max(...c.map(l => l.length)) * lh + 1.9;
      if (y + hh > end) { p.addPage('a4', 'landscape'); y = 12; head(); } if (r.tot) F([226, 236, 241], x0, y, tw, hh);
      c.forEach((l, i) => l.forEach((t, j) => T(t, s.right[i] ? at[i] + C[i] - 1.5 : at[i] + 1.5, y + lh + .4 + j * lh, { b: r.tot, s: fs, a: s.right[i] ? 'right' : 'left', w: C[i] - 2 }))); p.setDrawColor(205); p.setLineWidth(.1); p.line(x0, y + hh, x0 + tw, y + hh); y += hh;
    } y += 8;
  }
  const n = p.getNumberOfPages(); for (let i = 1; i <= n; i++) { p.setPage(i); T('Anita van der Lingen Physiotherapy', x0, 205, { s: 7.5, c: [90, 90, 90] }); T(`Printed ${sTime(Date.now())}${U ? ' by ' + U.n : ''}   Page ${i} of ${n}`, 289, 205, { s: 7.5, a: 'right', c: [90, 90, 90] }); }
  await outPDF(pageName(M) + '.pdf', p, true);
}
async function pageXLSX() {
  const M = pageModel(); if (!M.S.length) throw Error('There is nothing on this page to download.'); await lib('exceljs.min.js');
  const wb = new ExcelJS.Workbook(), names = new Set(), FM = { p: '0.##%', m: R0, d: 'dd/mm/yyyy', t: 'dd/mm/yyyy hh:mm' }; wb.creator = 'Anita van der Lingen Physiotherapy'; wb.calcProperties = { fullCalcOnLoad: true };
  const put1 = (s, nm) => {
    nm = nm.replace(/[\\/:*?[\]]+/g, ' ').replace(/\s+/g, ' ').slice(0, 28).trim() || 'Page'; let k = nm, i = 2; while (names.has(k.toLowerCase())) k = nm + ' ' + i++; names.add(k.toLowerCase());
    const ws = wb.addWorksheet(k, { views: [{ state: 'frozen', ySplit: 1, zoomScale: 80 }] }); ws.addRow(s.heads); headRow(ws);
    s.rows.forEach(r => { const n = ws.rowCount + 1, w = ws.addRow(r.c.map((c, i) => r.tot && c.k !== 's' && c.k !== 'p' && n > 2 && Math.abs(s.rows.filter(x => !x.tot).reduce((t, x) => t + (typeof x.c[i].v === 'number' ? x.c[i].v : 0), 0) - c.v) < .005 ? { formula: `SUM(${colL(i + 1)}2:${colL(i + 1)}${n - 1})`, result: c.v } : c.v)); r.c.forEach((c, i) => { if (FM[c.k]) w.getCell(i + 1).numFmt = FM[c.k]; }); if (r.tot) { w.font = { bold: true }; w.eachCell({ includeEmpty: true }, c => { c.fill = fill('FFE2ECF1'); c.border = { top: thin }; }); } });
    s.heads.forEach((h, i) => { const l = Math.max(h.length, ...s.rows.map(r => r.c[i].s.length)); ws.getColumn(i + 1).width = Math.min(60, Math.max(9, l + 3)); ws.getColumn(i + 1).alignment = { wrapText: l > 57, vertical: 'top' }; }); ws.getRow(1).alignment = { wrapText: true, vertical: 'middle' };
    const z = s.rows.filter(r => !r.tot).length + 1; if (z > 2) ws.autoFilter = `A1:${colL(s.heads.length)}${z}`; bigSheet(ws, `A1:${colL(s.heads.length)}${ws.rowCount}`); ws.headerFooter.oddHeader = '&L&8' + (M.title + (M.sub ? ', ' + M.sub : '')).replace(/&/g, '&&').slice(0, 200); return ws;
  };
  if (V.tab === 'phy' && !V.pp) phyBook(M, put1, wb); else M.S.forEach(s => put1(s, s.h || M.title));
  await saveFile(pageName(M) + '.xlsx', await wb.xlsx.writeBuffer(), XL);
}
/* The physio summary as a workbook: the figures add up the Sessions sheet, and every name and amount links to that physio's sessions. */
function phyBook(M, put1, wb) {
  const s = M.S[0], keep = V.pp; V.pp = { p: '*', f: 'all', sort: 1 }; let d; try { d = pageModel().S[0]; } finally { V.pp = keep; } if (!d) return put1(s, 'Physio summary');
  const ws = put1(s, 'Physio summary'), ds = put1(d, 'Sessions'), P = d.heads.indexOf('Physio'), last = d.rows.filter(r => !r.tot).length + 1, rg = h => { const c = colL(d.heads.indexOf(h) + 1); return `Sessions!$${c}$2:$${c}$${last}`; }, lk = { color: { argb: 'FF0563C1' }, underline: true };
  const tr = s.rows.findIndex(r => r.tot) + 2; s.heads.forEach((h, j) => { if (h === 'Bookings' || j && h !== 'Commission %' && d.heads.includes(h)) ws.getCell(tr, j + 1).value = { formula: h === 'Bookings' ? `COUNTA(${rg('Physio')})` : `SUM(${rg(h)})`, result: s.rows[tr - 2].c[j].v }; });
  s.rows.forEach((r, i) => { if (r.tot) return; const n = i + 2, nm = r.c[0].s, at = d.rows.findIndex(x => !x.tot && x.c[P].s === nm) + 2; s.heads.forEach((h, j) => { if (h === 'Commission %' || h === 'Monthly threshold') return; const c = ws.getCell(n, j + 1); if (d.heads.includes(h) && d.right[d.heads.indexOf(h)]) c.value = { formula: `SUMIFS(${rg(h)},${rg('Physio')},$A${n})`, result: r.c[j].v }; else if (h === 'Bookings') c.value = { formula: `COUNTIFS(${rg('Physio')},$A${n})`, result: r.c[j].v }; else if (!j && at > 1) c.value = { text: nm, hyperlink: `#'Sessions'!A${at}` }; if (at > 1) { c.font = lk; if (j) c.value = { formula: `HYPERLINK("#'Sessions'!A${at}",${c.value && c.value.formula || r.c[j].v})`, result: r.c[j].v }; } }); });
}
