/* Bank statements: read the bank's PDF, CSV or Excel file, match each deposit to a client, and post it to the invoices or the account.
   A deposit is kept as a 't-' record in the setup collection, so that devices with an older version of the app carry it along untouched.
   v = { d date, a amount, t bank text, ac last 4 digits of the account, f file, al [{ b booking, a amount, o: 1 if that payment was already recorded by hand }], how, ig: not a client payment, dup, by, at } */
'use strict';
const bankL = () => Object.values(S.g).filter(r => r.id.startsWith('t-') && !r.x);
const bRest = v => r2(v.a - (v.al || []).reduce((t, x) => t + x.a, 0));
const bankOn = () => { const m = {}; bankL().forEach(r => (r.v.al || []).forEach(x => m[x.b] = r2((m[x.b] || 0) + x.a))); return m; };      // booking -> paid through the bank
const bSt = (r, on = bankOn()) => r.v.ig ? 'ig' : !(r.v.al || []).length ? r.v.dup ? 'dup' : 'open' : r.v.al.some(x => { const b = S.b[x.b]; return !b || b.x || b.st === 'x' || num(b.pd) < on[x.b] - .004; }) ? 'chk' : bRest(r.v) > .004 ? 'part' : 'al';
const BST = { open: 'Not allocated', dup: 'Loaded before?', part: 'Part allocated', chk: 'Check', al: 'Allocated', ig: 'Not a client payment' }, BPILL = { open: 'unpaid', dup: 'part', part: 'part', chk: 'unpaid', al: 'paid', ig: 'cancelled' };

/* ---------- reading the file ---------- */
const BMON = { jan: 1, feb: 2, mar: 3, mrt: 3, apr: 4, may: 5, mei: 5, jun: 6, jul: 7, aug: 8, sep: 9, sept: 9, oct: 10, okt: 10, nov: 11, dec: 12, des: 12 };
const okD = (y, m, d) => m >= 1 && m <= 12 && d >= 1 && d <= new Date(y, m, 0).getDate() ? y + '-' + pad(m) + '-' + pad(d) : '';
const monN = s => BMON[s.slice(0, 4).toLowerCase()] || BMON[s.slice(0, 3).toLowerCase()] || 0, yr4 = y => +y < 100 ? 2000 + +y : +y;
const D_RE = "(?:20\\d\\d[-/. ]\\d{1,2}[-/. ]\\d{1,2}|20\\d{6}|\\d{1,2}[-/.]\\d{1,2}[-/.](?:20)?\\d\\d|\\d{1,2}[- ]?[A-Za-z]{3,9}\\.?(?:[- ]?20\\d\\d|[- ]\\d\\d(?=\\s*$))?)";
/* A date as banks write it. Without a year it gives '--MM-DD'; the year follows from the statement period. */
function bDate(s) {
  s = norm(s).replace(/^'|'$/g, '').replace(/[T ]\d\d:\d\d(:\d\d)?.*$/, ''); let m;
  if (m = /^(20\d\d)[-/. ]?(\d{1,2})[-/. ]?(\d{1,2})$/.exec(s)) return okD(+m[1], +m[2], +m[3]);
  if (m = /^(\d{1,2})[-/.](\d{1,2})[-/.]((?:20)?\d\d)$/.exec(s)) return okD(yr4(m[3]), +m[2], +m[1]) || okD(yr4(m[3]), +m[1], +m[2]);
  if (m = /^(\d{1,2})[- ]?([A-Za-z]{3,9})\.?(?:[- ]?((?:20)?\d\d))?$/.exec(s)) { const k = monN(m[2]); return !k ? '' : m[3] ? okD(yr4(m[3]), k, +m[1]) : +m[1] >= 1 && +m[1] <= 31 ? '--' + pad(k) + '-' + pad(m[1]) : ''; }
  return '';
}
/* An amount as banks write it: { v: size, s: 1 in, -1 out, 0 not shown }. */
function bAmt(s, dec) {
  const m = /^([-+(])?\s*R?\s*([-+])?\s*(\d{1,3}(?:[ ,\u00a0]\d{3})+|\d+)?([.,]\d{1,2})?\s*(\))?\s*(cr|kt|dr|dt|-|\+)?$/i.exec(norm(s).replace(/\u2212/g, '-')); if (!m || !(m[3] || m[4]) || dec && !/^[.,]\d\d$/.test(m[4] || '')) return null;
  const g = [m[1], m[2], m[6]].join('').toLowerCase(), v = r2(+((m[3] || '0').replace(/\D/g, '') + (m[4] || '').replace(',', '.')));
  return { v, s: /-|\(|d[rt]/.test(g) ? -1 : /\+|cr|kt/.test(g) ? 1 : 0 };
}
const HEAD = [['bal', /balance|saldo/i], ['fee', /\bfees?\b|charges|koste/i], ['cr', /^(credits?|money in|deposits?|krediete?|paid in|amount in|in\b)/i], ['db', /^(debits?|money out|withdrawals?|debiete?|paid out|amount out|payments?|out\b)/i], ['amt', /amount|bedrag|^value$/i], ['date', /date|datum|^posted/i], ['cat', /categor|^nr$|^no\.?$|^account$|type|branch|teller|code/i], ['txt', /descri|detail|narrat|reference|verwysing|beskryw|transaction|memo|particulars/i]];
const headOf = s => (HEAD.find(([, r]) => r.test(norm(s))) || [''])[0];
function csvGrid(t) {
  t = t.replace(/^\ufeff/, ''); const head = t.split(/\r?\n/).slice(0, 30).join('\n'), c = x => head.split(x).length, sep = [',', ';', '\t', '|'].sort((a, b) => c(b) - c(a))[0], G = []; let r = [], f = '', q = false;
  for (let i = 0; i < t.length; i++) { const x = t[i]; if (q) { if (x === '"') { if (t[i + 1] === '"') { f += '"'; i++; } else q = false; } else f += x; } else if (x === '"' && !f.trim()) { q = true; f = ''; } else if (x === sep) { r.push(f); f = ''; } else if (x === '\n' || x === '\r') { if (x === '\r' && t[i + 1] === '\n') i++; r.push(f); G.push(r); r = []; f = ''; } else f += x; }
  if (f || r.length) { r.push(f); G.push(r); } return G.map(r => r.map(norm)).filter(r => r.some(Boolean));
}
/* Give every amount its direction. The running balance is the best proof: it goes up by a deposit and down by a payment. */
function bSigns(R) {
  const step = (i, j) => R[j] && R[i].bal != null && R[j].bal != null ? r2(R[i].bal - R[j].bal) : null, hit = k => R.filter((r, i) => r.v != null && step(i, i + k) !== null && Math.abs(Math.abs(step(i, i + k)) - r.v) < .006).length;
  const up = hit(-1), dn = hit(1), k = dn > up ? 1 : -1, mixed = R.some(r => r.s < 0), plus = R.some(r => r.s > 0); let ok = 0, n = 0;
  R.forEach((r, i) => { if (r.v == null) return; const d = step(i, i + k); if (d !== null) n++; if (d !== null && Math.abs(Math.abs(d) - r.v) < .006 && r.v) { r.s = d > 0 ? 1 : -1; r.ok = 1; ok++; } else if (!r.s) r.s = mixed ? 1 : plus ? -1 : 0; });
  return { ok, n };
}
function gridRows(G) {
  let h = -1, K = []; for (let i = 0; i < Math.min(G.length, 40); i++) { const k = G[i].map(headOf); if (k.includes('date') && k.some(x => ['amt', 'cr', 'db'].includes(x)) && !G[i].some(c => bDate(c))) { h = i; K = k; break; } }
  const at = t => K.map((k, i) => k === t ? i : -1).filter(i => i >= 0), B = G.slice(h + 1), R = [];
  if (h < 0) {                                                            // no headings: work the columns out from what is in them
    const L = B.filter(r => r.some(c => bDate(c).length === 10)), w = Math.max(0, ...L.map(r => r.length)), cnt = f => Array.from({ length: w }, (_, i) => L.filter(r => f(r[i] || '')).length), best = a => a.indexOf(Math.max(...a)), dc = best(cnt(c => bDate(c).length === 10));
    const nums = cnt(c => bAmt(c) && /[.,]\d{1,2}\b/.test(c)).map((n, i) => [n, i]).filter(([n, i]) => i !== dc && n > L.length * .5).map(x => x[1]); if (!L.length || !nums.length) return R;
    K = Array(w).fill('txt'); K[dc] = 'date'; nums.forEach(i => K[i] = 'fee'); let a = nums[0], b = -1, top = 0;
    nums.forEach(i => nums.forEach(j => { if (i === j) return; const t = L.map(r => ({ v: (bAmt(r[i]) || {}).v, s: 0, bal: (x => x ? x.v * (x.s || 1) : null)(bAmt(r[j] || '')) })), n = bSigns(t).ok; if (n > top) { top = n; a = i; b = j; } })); K[a] = 'amt'; if (b >= 0) K[b] = 'bal';
  }
  const dts = at('date'), dc = dts.find(i => /transaction/i.test((G[h] || [])[i] || '')) ?? dts[0], one = (r, t) => { for (const i of at(t)) { const x = bAmt(r[i] || ''); if (x) return x; } return null; };
  B.forEach(r => {
    if (r.some(c => /^(open|close|opening|closing|acc-no)( balance)?$/i.test(c))) return; const d = bDate(r[dc] || '') || dts.map(i => bDate(r[i] || '')).find(Boolean); if (!d) return; const c = one(r, 'cr'), o = one(r, 'db'), a = one(r, 'amt'), b = one(r, 'bal'); let v = null, s = 0;
    if (c && c.v) { v = c.v; s = 1; } else if (o && o.v) { v = o.v; s = -1; } else if (a) ({ v, s } = a); if (v == null) return;
    R.push({ d, v, s, bal: b ? b.v * (b.s || 1) : null, t: at('txt').map(i => r[i]).filter(c => c && (h >= 0 || /[a-z]/i.test(c) && !/^(hist|all|acc-no)$/i.test(c) || /\d{5}/.test(c))).filter((c, i, a) => !a.some((o, j) => j !== i && (o.length > c.length || o === c && j < i) && fold(o).includes(fold(c)))).join(' ') });
  });
  return R;
}
/* The text of a PDF as lines of cells, each with its place on the page. */
async function pdfLines(buf, pass) {
  await lib('pdf.worker.min.js'); await lib('pdf.min.js');
  const doc = await pdfjsLib.getDocument({ data: new Uint8Array(buf), password: pass || undefined, isEvalSupported: false, disableFontFace: true, useSystemFonts: false, verbosity: 0 }).promise, P = [];
  for (let n = 1; n <= doc.numPages; n++) {
    const pg = await doc.getPage(n), V1 = pg.getViewport({ scale: 1 }), tc = await pg.getTextContent(), I = tc.items.filter(i => i.str && i.str.trim()).map(i => { const m = pdfjsLib.Util.transform(V1.transform, i.transform), h = Math.hypot(m[2], m[3]) || 8; return { s: i.str, x: m[4], y: m[5], h, w: i.width }; }).sort((a, b) => a.y - b.y || a.x - b.x), L = [];
    I.forEach(i => { const l = L.slice(-3).find(l => Math.abs(l.y - i.y) < Math.max(2, i.h * .35)); l ? l.i.push(i) : L.push({ y: i.y, h: i.h, i: [i] }); });
    P.push(L.map(l => { const c = []; l.i.sort((a, b) => a.x - b.x).forEach(i => { const p = c[c.length - 1], gap = p ? i.x - p.r : 99; if (p && gap < i.h * .75) { p.s += (gap > i.h * .12 && !/\s$/.test(p.s) && !/^\s/.test(i.s) ? ' ' : '') + i.s; p.r = i.x + i.w; } else c.push({ s: i.s, x: i.x, r: i.x + i.w }); }); c.forEach(x => x.s = norm(x.s)); return { y: l.y, h: l.h, c, s: c.map(x => x.s).join('  ') }; }));
  }
  doc.destroy(); return P;
}
function pdfRows(P) {
  const all = P.flat(), full = []; all.forEach(l => (l.s.match(/\b\d{1,2} ?[A-Za-z]{3,9} ?20\d\d\b|\b20\d\d[-/]\d\d[-/]\d\d\b|\b\d\d\/\d\d\/20\d\d\b/g) || []).forEach(x => { const d = bDate(x); if (d.length === 10) full.push([d, /period|statement|from|tot\b|to\b/i.test(l.s)]); }));
  const lim = addD(today(), 45), F = full.filter(x => x[0] <= lim), end = ((F.filter(x => x[1]).length ? F.filter(x => x[1]) : F).map(x => x[0]).sort().pop()) || today(), year = d => { if (d.length === 10) return d; const t = d.slice(2); let y = +end.slice(0, 4); if (y + '-' + t > addD(end, 5)) y--; return okD(y, +t.slice(0, 2), +t.slice(3)); };
  const read = useHead => {
    const R = []; let H = [];
    P.forEach(L => L.forEach((l, n) => {
      const ks = l.c.map(c => headOf(c.s)); if (l.c.length > 1 && ks.filter(k => ['bal', 'cr', 'db', 'amt'].includes(k)).length && !l.c.some(c => bAmt(c.s, 1)) && (ks.includes('date') || ks.includes('txt') || ks.filter(k => ['bal', 'cr', 'db', 'amt'].includes(k)).length > 1)) { H = [L[n - 1], l, L[n + 1]].filter(x => x && Math.abs(x.y - l.y) < l.h * 2.2 && !x.c.some(c => bAmt(c.s, 1))).flatMap(x => x.c.map(c => ({ k: headOf(c.s), s: c.s, x: c.x, r: c.r }))).filter(x => x.k); return; }
      const money = [], rest = []; l.c.forEach(c => { const a = bAmt(c.s, 1), m = !a && /^(.*\S)\s+([-+(]?R?\s?\d[\d ,]*[.,]\d\d\)?\s?(?:cr|dr|-|\+)?)$/i.exec(c.s), z = m && bAmt(m[2], 1); if (a) money.push({ ...a, x: c.x, r: c.r }); else if (z && !H.some(h => h.k === 'txt' && c.r <= h.r)) { money.push({ ...z, x: c.r - 30, r: c.r }); rest.push({ ...c, s: m[1] }); } else if (!H.some(h => h.k === 'cat' && /categor/i.test(h.s) && Math.abs(h.x - c.x) < 8)) rest.push(c); });
      const txt = rest.map(c => c.s).join(' '); if (/opening balance|brought forward|balance b\/?f|openingsaldo|beginsaldo/i.test(txt) && money.length) { const m = money[money.length - 1]; R.push({ v: null, s: 0, bal: m.v * (m.s || 1), t: '' }); return; } if (/closing balance|carried forward|balance c\/?f|eindsaldo/i.test(txt)) return;
      let d = '', t = txt; const m = new RegExp('^' + D_RE).exec(txt); if (m) { d = bDate(m[0]); t = txt.slice(m[0].length).trim(); const m2 = d && new RegExp('^' + D_RE + '(?=\\s|$)').exec(t); if (m2 && bDate(m2[0])) t = t.slice(m2[0].length).trim(); }
      if (!d) { const hd = H.find(h => h.k === 'date'); if (hd) { const c = rest.find(c => c.x < hd.r + 12 && c.r > hd.x - 12), q = c && /^(\d\d) (\d\d)$/.exec(c.s), full1 = c && bDate(c.s); if (q && +q[1] <= 12) d = '--' + q[1] + '-' + q[2]; else if (full1) d = full1; if (d) t = rest.filter(x => x !== c).map(c => c.s).join(' '); } }
      const last = R[R.length - 1];
      if (!d || !money.length) { if (!money.length && last && last.v != null && last.pg === L && l.y - last.y < l.h * 1.9 && last.more < 2 && txt && !/page \d|statement|balance|total|bladsy|vat |registration/i.test(txt)) { last.t = norm(last.t + ' ' + (d ? txt : t)); last.y = l.y; last.more++; } return; }
      let v = null, s = 0, bal = null; const mh = H.filter(h => ['bal', 'cr', 'db', 'amt', 'fee'].includes(h.k));
      if (useHead && mh.length) money.forEach(x => { const k = mh.map(h => [Math.min(Math.abs(h.r - x.r), Math.abs((h.x + h.r) / 2 - (x.x + x.r) / 2)), h.k]).sort((a, b) => a[0] - b[0])[0][1]; if (k === 'bal') bal = x.v * (x.s || 1); else if (k !== 'fee' && x.v) { v = x.v; s = k === 'cr' ? 1 : k === 'db' ? -1 : x.s; } });
      else { const z = money.length > 1 ? money[money.length - 1] : null; bal = z ? z.v * (z.s || 1) : null; const x = z ? money[money.length - 2] : money[0]; v = x.v; s = x.s; }
      if (v != null) R.push({ d: year(d), v, s, bal, t, y: l.y, pg: L, more: 0 }); else if (bal != null) R.push({ v: null, s: 0, bal, t: '' });
    }));
    return { R, q: bSigns(R) };
  };
  const a = read(1), b = read(0), n = x => x.R.filter(r => r.v != null).length, sc = x => x.q.ok * 3 + x.R.filter(r => r.v != null && r.s).length; return sc(b) > sc(a) || !n(a) ? b : a;
}
async function readBank(file, pass) {
  const buf = await file.arrayBuffer(), h = new Uint8Array(buf.slice(0, 5)), sig = String.fromCharCode(...h); let R, q, text;
  if (sig.startsWith('%PDF')) { const P = await pdfLines(buf, pass); text = P.flat().map(l => l.s).join('\n'); if (text.replace(/\s/g, '').length < 40) throw Error('This PDF is a scan or photo, so it has no text to read. Download the statement from internet banking as PDF or CSV.'); ({ R, q } = pdfRows(P)); }
  else {
    let G; if (sig.startsWith('PK')) { await lib('exceljs.min.js'); const wb = new ExcelJS.Workbook(); await wb.xlsx.load(buf); const ws = wb.worksheets[0]; G = []; ws.eachRow(r => G.push(Array.from({ length: r.cellCount }, (_, i) => { const v = r.getCell(i + 1).value, x = v && typeof v === 'object' && 'result' in v ? v.result : v; return x instanceof Date ? x.toISOString().slice(0, 10) : x && typeof x === 'object' ? norm(x.text || (x.richText || []).map(t => t.text).join('')) : norm(x); }))); }
    else { let t = new TextDecoder('utf-8').decode(buf); if (t.includes('\ufffd')) t = new TextDecoder('windows-1252').decode(buf); G = csvGrid(t); }
    text = G.slice(0, 12).map(r => r.join(' ')).join('\n'); R = gridRows(G); q = bSigns(R);
  }
  const ac = (/(?:account|acc|rekening)[^\d\n]{0,40}?((?:\d[ -]?){8,16})/i.exec(text) || [])[1], L = R.filter(r => r.v && r.d); if (!L.length) throw Error('No transactions were found in this file. Check that it is a bank statement with dates and amounts.');
  return { f: norm(file.name).slice(0, 80), ac: ac ? ac.replace(/\D/g, '').slice(-4) : '', L, q, inn: L.filter(r => r.s > 0), outn: L.filter(r => r.s < 0), un: L.filter(r => !r.s) };
}

/* ---------- which client is it? ---------- */
const PARTS = ['van', 'von', 'de', 'du', 'der', 'den', 'le', 'la', 'ter', 'te', 'janse', 'jansen', 'st', 'mc', 'mac'], GEN = new Set('payment payments pay paid from frm to for eft eftpos credit cr deposit dep cash transfer trf tfr trnsfr inter internet int bank banking app mobile instant realtime real time rtc immediate received rec ref reference inv invoice no nr number acc account statement physio fisio physiotherapy fisioterapie fnb absa capitec nedbank standard std investec tyme tymebank discovery african bidvest ob obc online magtape branch atm adt via send money sent geld betaling session sessions sauna hbot boots ice bath towel treatment mr mrs ms mev mnr dr prof me mej the and en vir met by at of jan feb mar apr may jun jul aug sep oct nov dec ewallet payshap shap rcvd zar south africa potchefstroom potch'.split(' '));
const bankTxt = t => ' ' + fold(t).replace(/\b(anita )?van der lingen\b|\bvital recovery\b|\banita vd lingen\b/g, ' ').replace(/\s+/g, ' ').trim() + ' ';
const payerKey = t => bankTxt(t).split(' ').filter(w => w && !/\d/.test(w) && !GEN.has(w) && w.length > 1).sort().join(' ');
/* The facts about each client that can appear in a bank description, worked out once per round. */
function facts() {
  const C = clients().map(c => { const w = fold(c.n).split(' ').filter(Boolean), i = w.findIndex((x, k) => k && PARTS.includes(x)), sn = w.length > 1 ? w.slice(i > 0 ? i : -1) : []; return { c, w, sn: sn.join(' '), fi: w.length > 1 ? w[0] : '', no: String(c.no || '').toLowerCase().replace(/[^a-z0-9]/g, ''), mn: String(c.mn || '').toLowerCase().replace(/[^a-z0-9]/g, ''), gn: String(c.gn || '').toLowerCase().replace(/[^a-z0-9]/g, ''), ph: String(c.ph || '').replace(/\D/g, '').slice(-9) }; });
  const sn = {}, learnt = {}; C.forEach(f => f.sn && (sn[f.sn] = sn[f.sn] || []).push(f));
  bankL().forEach(r => { if (!/^(manual|learnt)$/.test(r.v.how || '')) return; const k = payerKey(r.v.t), cl = bankCl(r.v); if (k && cl.length === 1) (learnt[k] = learnt[k] || new Set()).add(cl[0]); });
  return { C, sn, learnt, inv: live('i').filter(v => v.st !== 'x') };
}
const bankCl = v => [...new Set((v.al || []).map(x => S.b[x.b]).filter(b => b && !b.x).map(b => b.cl))];
/* lv 3: certain enough to post. 2: one client has this surname, posted only if the amount fits exactly. 1: a suggestion to confirm. */
function whoIs(t, F) {
  const T = bankTxt(t), W = T.trim().split(' ').filter(Boolean), raw = String(t).toLowerCase().replace(/[^a-z0-9]/g, ''), runs = new Set(), hit = (l, lv, how, x = {}) => ({ l: [...new Set(l.map(f => f.c.n))], lv, how, ...x });
  for (let i = 0; i < W.length; i++) for (let j = i + 1, s = ''; j <= Math.min(W.length, i + 4); j++) { s += W[j - 1]; runs.add(s); }
  const inv = F.inv.filter(v => { const k = v.no.toLowerCase(); return runs.has(k) || k[0] === 'a' && raw.includes(k) || vNum(v.no) && new RegExp(`(^| )(v|vital|inv|invoice) ?0*${vNum(v.no)} `).test(T); }); if (inv.length === 1) return { l: [inv[0].bt], lv: 3, how: 'invoice number', inv: inv[0].id };
  const isNo = n => { if (!n) return false; if (!runs.has(n)) return false; if (/^\d+$/.test(n) && (n.length < 4 || /^(19|20)\d\d$/.test(n))) return new RegExp(`(^| )(no|nr|client|klient|customer|cust|acc|account|ref|number|cl) ?0*${n} `).test(T); return true; };
  const no = F.C.filter(f => isNo(f.no)); if (no.length === 1) return hit(no, 3, 'client number');
  const aid = F.C.filter(f => f.mn.length >= 6 && runs.has(f.mn)); if (aid.length === 1) return hit(aid, 3, 'medical aid number');
  const ph = F.C.filter(f => f.ph.length === 9 && raw.includes(f.ph)); if (ph.length === 1) return hit(ph, 3, 'phone number');
  const k = payerKey(t), lt = F.learnt[k]; if (lt && lt.size === 1) { const n = [...lt][0]; if (clientBy(n)) return { l: [clientBy(n).n], lv: 3, how: 'learnt' }; }
  const gp = F.C.filter(f => isNo(f.gn) && f.c.g); if (gp.length && new Set(gp.map(f => key(f.c.g))).size === 1) return { l: [gp[0].c.g], lv: 3, how: 'group number' };
  let nm = F.C.filter(f => f.w.length > 1 && (f.w.every(w => T.includes(` ${w} `)) || f.w.join('').length > 7 && raw.includes(f.w.join('')))); nm = nm.filter(f => !nm.some(g => g !== f && g.w.length > f.w.length && f.w.every(w => g.w.includes(w)))); if (nm.length === 1) return hit(nm, 3, 'name');
  if (nm.length) return hit(nm, 1, 'name, more than one client');
  const grp = [...new Set(F.C.map(f => f.c.g).filter(Boolean))].filter(g => fold(g).length > 3 && T.includes(` ${fold(g)} `)); if (grp.length === 1) return { l: [grp[0]], lv: 3, how: 'group name' };
  const sn = Object.keys(F.sn).filter(s => s.length > 2 && !GEN.has(s) && T.includes(` ${s} `)), big = sn.filter(s => !sn.some(o => o !== s && ` ${o} `.includes(` ${s} `)));
  if (big.length === 1) {
    const s = big[0], L = F.sn[s], at = T.indexOf(` ${s} `), bef = T.slice(0, at).trim().split(' ').pop() || '', aft = T.slice(at + s.length + 2).trim().split(' ')[0] || '', nb = [bef, aft].filter(x => x && !/\d/.test(x) && !GEN.has(x)), ini = nb.filter(x => x.length <= 3);
    const fit = L.filter(f => nb.some(x => x === f.fi || x.length <= 3 && x[0] === f.fi[0])); if (fit.length === 1) return hit(fit, 3, ini.length && !nb.includes(fit[0].fi) ? 'surname and initial' : 'name');
    if (fit.length) return hit(fit, 1, 'surname, more than one client'); return L.length === 1 ? hit(L, nb.length ? 1 : 2, 'surname') : hit(L, 1, 'surname, more than one client');
  }
  if (big.length > 1) return hit(big.flatMap(s => F.sn[s]), 1, 'surname, more than one client');
  const w1 = F.C.filter(f => f.w.length === 1 && f.w[0].length > 2 && !GEN.has(f.w[0]) && W.includes(f.w[0])); if (w1.length) return hit(w1, 1, 'name on the list has one word only');
  const near = F.C.filter(f => f.w.length > 1 && f.w.join('').length > 7 && (() => { const n = f.w.length, j = f.w.join(' '); for (let i = 0; i + n <= W.length; i++) { const x = W.slice(i, i + n).join(' '); if (lev(x, j) <= 2 || i + n === W.length && x.length > 7 && j.startsWith(x)) return true; } return false; })()); if (near.length && near.length < 6) return hit(near, 1, 'similar name');
  const fn = F.C.filter(f => f.fi.length > 3 && !GEN.has(f.fi) && W.includes(f.fi)); return fn.length && fn.length < 6 ? hit(fn, 1, 'first name only') : null;
}
/* ---------- which invoices does it pay? ---------- */
const famOf = n => { const k = key(n), m = new Set(live('c').filter(c => key(c.g) === k).map(c => key(c.n))); m.add(k); return m; };
const owedBy = n => { const m = famOf(n); return bookings().filter(b => m.has(key(b.cl)) && out(b) > .004).sort((a, b) => a.d < b.d ? -1 : a.d > b.d ? 1 : 0); };
const unitsOf = L => { const U1 = new Map(); L.forEach(b => { const n = docNo(b), k = n || b.id; if (!U1.has(k)) U1.set(k, { k, no: n, bs: [], t: 0 }); const u = U1.get(k); u.bs.push(b); u.t = r2(u.t + out(b)); }); return [...U1.values()]; };
const spread = (bs, a) => { const l = []; for (const b of bs) { if (a < .005) break; const x = Math.min(a, out(b)); l.push({ b: b.id, a: r2(x) }); a = r2(a - x); } return l; };
function planFor(n, a, inv) {
  const L = owedBy(n), U1 = unitsOf(L), eq = (x, y) => Math.abs(x - y) < .005, tot = r2(L.reduce((t, b) => t + out(b), 0)), no = inv && S.i[inv] && S.i[inv].no, one = no && U1.find(u => u.no === no);
  const mk = (bs, exact) => { const al = spread(bs, a); return { al, exact, rest: r2(a - al.reduce((t, x) => t + x.a, 0)) }; };
  if (one) return mk([...one.bs, ...L.filter(b => !one.bs.includes(b))], eq(one.t, a)); if (eq(tot, a)) return mk(L, true);
  const u = U1.find(u => u.no && eq(u.t, a)) || U1.find(u => eq(u.t, a)); if (u) return mk(u.bs, true); const b = L.find(b => eq(out(b), a)); if (b) return mk([b], true);
  return mk(L, false);
}
/* A payment that someone already marked as EFT by hand: the deposit is linked to it, and nothing is added again. */
function already(n, v, on, inv) {
  if (inv && S.i[inv] && invOut(S.i[inv]) > .004) return null;                  // the payer names an invoice that is still open
  const m = famOf(n), near = d => d && Math.abs((toD(d) - toD(v.d)) / 864e5) <= 10, L = bookings().filter(b => m.has(key(b.cl)) && b.st !== 'x' && b.m === 'EFT' && num(b.pd) > .004 && near(b.rd) && !(on[b.id] > 0)).sort((a, b) => a.d < b.d ? -1 : 1), S1 = l => r2(l.reduce((t, b) => t + b.pd, 0)), al = l => l.map(b => ({ b: b.id, a: r2(b.pd), o: 1 }));
  const one = L.find(b => Math.abs(b.pd - v.a) < .005); if (one) return al([one]); const G = {}; L.forEach(b => { (G['i' + docNo(b)] = G['i' + docNo(b)] || []).push(b); (G['d' + b.rd] = G['d' + b.rd] || []).push(b); }); const g = Object.entries(G).find(([k, l]) => k !== 'i' && Math.abs(S1(l) - v.a) < .005); return g ? al(g[1]) : null;
}
/* ---------- posting ---------- */
function post(r, al, acc, cl, how, ty) {
  const up = [], A1 = al.filter(x => x.a > .004); A1.forEach(x => { if (x.o) return; const b = up.find(b => b.id === x.b) || { ...S.b[x.b] }; b.pd = r2(num(b.pd) + x.a); b.m = 'EFT'; b.rd = r.v.d; if (!up.includes(b)) up.push(b); });
  if (acc > .004) { const n = (clientBy(cl) || {}).n || cl, b = blank({ d: r.v.d, cl: n, f: 1, oa: 1, pd: r2(acc), m: 'EFT', rd: r.v.d, ty, ct: TYN[ty] }); up.push(b); A1.push({ b: b.id, a: r2(acc) }); }
  if (up.length) put('b', up); const { dup, ig, ...v } = r.v; put('g', { id: r.id, v: { ...v, al: [...(r.v.al || []), ...A1.map(({ b, a, o }) => ({ b, a, ...(o ? { o: 1 } : {}) }))], how } });
}
function unpost(r) {
  const up = [], gone = []; (r.v.al || []).forEach(x => { const b = S.b[x.b]; if (x.o || !b || b.x) return; if (b.oa) return gone.push(b); const c = up.find(y => y.id === b.id) || { ...b }; c.pd = Math.max(0, r2(num(c.pd) - x.a)); if (c.pd < .005) Object.assign(c, { pd: 0, m: '', rd: '' }); if (!up.includes(c)) up.push(c); });
  if (up.length) put('b', up); gone.forEach(b => drop('b', b)); put('g', { id: r.id, v: { ...r.v, al: [], how: '', ig: 0 } });
}
/* Match everything not allocated yet. Only certain matches are posted; the rest wait for someone to choose. */
function autoBank(ids) {
  let n = 0; const F = facts(); bankL().filter(r => (!ids || ids.includes(r.id)) && bSt(r) === 'open' && !r.v.man).sort((a, b) => a.v.d < b.v.d ? -1 : 1).forEach(r => {
    const w = whoIs(r.v.t, F); if (!w || w.l.length !== 1 || w.lv < 2) return; const old = already(w.l[0], r.v, bankOn(), w.inv), p = old ? { al: old, exact: true } : planFor(w.l[0], r.v.a, w.inv); if (!p.al.length || w.lv === 2 && !p.exact) return;
    post(r, p.al, 0, w.l[0], w.how); n++;
  }); return n;
}
function loadBank(B, L) {
  const seen = {}, add = [], had = bankL(); let same = 0, dup = 0;
  L.forEach(x => {
    const t = norm(x.t).slice(0, 160), k = [x.d, x.v.toFixed(2), fold(t)].join('|'), n = seen[k] = (seen[k] || 0) + 1; let id = 't-' + hash(k + '|' + n); const o = S.g[id];
    if (o && o.v && o.v.ac && B.ac && o.v.ac !== B.ac) id = 't-' + hash(k + '|' + n + '|' + B.ac); if (S.g[id]) { same++; return; }
    const tw = had.filter(r => r.v.f !== B.f && r.v.d === x.d && Math.abs(r.v.a - x.v) < .005 && (!r.v.ac || !B.ac || r.v.ac === B.ac)).length > add.filter(r => r.v.dup && r.v.d === x.d && r.v.a === x.v).length; if (tw) dup++;
    add.push({ id, v: { d: x.d, a: x.v, t, ac: B.ac, f: B.f, al: [], how: '', ...(tw ? { dup: 1 } : {}), by: U ? U.n : '', at: Date.now() } });
  });
  if (add.length) { put('g', add, 0, 'quiet'); audit({ ac: 'Bank statement loaded', det: `${B.f}: ${add.length} deposits, ${money(add.reduce((t, r) => t + r.v.a, 0))}` }); } return { add, same, dup };
}

/* ---------- the tab ---------- */
let BF = null, BK = null;
const bankWho = (r, F) => { const w = whoIs(r.v.t, F); if (!w) return null; const p = w.l.length === 1 ? already(w.l[0], r.v, bankOn(), w.inv) || planFor(w.l[0], r.v.a, w.inv) : null; return { ...w, p }; };
function bankRows() { const on = bankOn(), q = fold(V.bq), st = V.bs; return bankL().map(r => ({ r, s: bSt(r, on) })).filter(({ r, s }) => (st === 'all' || (st === 'todo' ? ['open', 'dup', 'part', 'chk'].includes(s) : s === st)) && (!V.bfr || r.v.d >= V.bfr) && (!V.bto || r.v.d <= V.bto) && (!q || fold([r.v.t, r.v.a, ...bankCl(r.v)].join(' ')).includes(q))).sort((a, b) => a.r.v.d > b.r.v.d ? -1 : a.r.v.d < b.r.v.d ? 1 : a.r.id < b.r.id ? -1 : 1); }
function bank() {
  const on = bankOn(), all = bankL().map(r => ({ r, s: bSt(r, on) })), todo = all.filter(x => ['open', 'dup', 'part', 'chk'].includes(x.s)), l = bankRows(), F = facts(), n = V.full ? 1e9 : 60, pages = Math.max(1, Math.ceil(l.length / n)); V.bp = Math.min(V.bp, pages - 1);
  const T = l.reduce((t, { r, s }) => [t[0] + r.v.a, t[1] + (s === 'ig' ? 0 : r.v.a - bRest(r.v)), t[2] + (s === 'ig' ? 0 : bRest(r.v))], [0, 0, 0]), sum = L => L.reduce((t, { r }) => t + bRest(r.v), 0), HOW = { manual: 'by hand', learnt: 'same payer as before' };
  const to = v => v.al.map(x => { const b = S.b[x.b]; return !b || b.x ? 'Deleted booking' : b.oa ? 'On account' : invOf(b) ? `<button class="lnk" data-a="iv" data-v="${invOf(b).id}">${esc(invOf(b).no)}</button>` : docNo(b) || 'Session ' + fd(b.d); }).filter((x, i, a) => a.indexOf(x) === i).join(', ');
  const row = ({ r, s }) => {
    const v = r.v, w = ['open', 'part'].includes(s) ? bankWho(r, F) : null, one = w && w.l.length === 1, cl = bankCl(v), fits = one && (Array.isArray(w.p) ? w.p.length : w.p && w.p.al.length), id = r.id;
    const who = cl.length ? cl.map(c => `<button class="lnk" data-a="sopen" data-v="${esc(c)}" title="Open the statement">${esc(c)}</button>`).join(', ') : s === 'ig' ? '' : w ? `<span class="sug">${one ? 'Suggested: ' : 'Could be: '}${w.l.slice(0, 4).map(esc).join(', ')}${w.l.length > 4 ? ' and others' : ''}</span>` : '<span class="sug">Not recognised</span>';
    const how = cl.length ? `Matched ${HOW[v.how] || 'by ' + esc(v.how)}${v.al.some(x => x.o) ? ', payment was already recorded' : ''}` : s === 'dup' ? 'Same date and amount as a deposit from another file' : s === 'ig' ? '' : w ? 'By ' + w.how + (one && !fits ? ', nothing outstanding' : one && w.p && !Array.isArray(w.p) && !w.p.exact ? ', amount differs' : '') : '';
    const b = (a, t, c = '') => `<button class="${c}" data-a="${a}" data-v="${id}">${t}</button>`;
    return `<tr><td>${fd(v.d)}<td class="bt">${esc(v.t) || 'No description'}<td class="n">${money(v.a)}<td>${who}<td>${v.al.length ? to(v) : ''}<td>${how}<td class="n">${s === 'ig' ? money(0) : money(bRest(v))}<td><span class="pill ${BPILL[s]}">${BST[s]}</span><td><span class="row nw">${s === 'al' || s === 'chk' ? b('bkundo', 'Undo', 'quiet') : s === 'ig' ? b('bkign', 'Bring back', 'quiet') : s === 'dup' ? b('bksame', 'Same, remove') + b('bknew', 'Different deposit', 'quiet') : `${one && fits && s === 'open' ? b('bkok', 'Accept', 'pri') : ''}${b('bkas', 'Assign')}${s === 'part' ? b('bkundo', 'Undo', 'quiet') : b('bkign', 'Not a client', 'quiet')}`}</span></tr>`;
  };
  return `<div class="bar"><h1>Bank statements</h1><dl class="fig"><div><dt>Deposits loaded</dt><dd>${all.length}</dd></div><div><dt>Allocated</dt><dd>${money(all.reduce((t, x) => t + (x.s === 'ig' ? 0 : x.r.v.a - bRest(x.r.v)), 0))}</dd></div><div><dt>Still to allocate (${todo.length})</dt><dd class="hot">${money(sum(todo))}</dd></div></dl></div>
  <section class="card up"><label>Upload a bank statement: PDF, CSV or Excel <input type="file" id="fbank" accept=".pdf,.csv,.txt,.xlsx"></label><button data-a="bkauto" ${todo.length ? '' : 'disabled'}>Match again</button><p class="sub">The app reads the deposits, matches them by invoice number, client number, name or surname, and marks the invoices as paid by EFT. You see what was found before anything is saved. Payments out are left out, and the file itself is not kept. Use Match again after you add clients, client numbers or invoices.</p></section>
  ${all.length ? `<div class="row filt"><input type="search" id="bkq" placeholder="Search description, client or amount" value="${esc(V.bq)}" aria-label="Search"><select id="bks" aria-label="Status">${[['all', 'All deposits'], ['todo', `Still to allocate (${todo.length})`], ['al', 'Allocated'], ['part', 'Part allocated'], ['dup', 'Loaded before?'], ['chk', 'Check'], ['ig', 'Not a client payment']].map(([k, t]) => opt(k, t, V.bs)).join('')}</select><label>From <input type="date" id="bkf" value="${V.bfr}"></label><label>To <input type="date" id="bkt" value="${V.bto}"></label></div>
  ${all.some(x => x.s === 'chk') ? '<p class="note warn">A deposit marked Check was allocated, but the booking was later cancelled, deleted or marked as not paid. Undo it here and assign it again.</p>' : ''}
  ${l.length ? `<div class="scroll"><table class="tbl stack bank"><thead><tr><th>Date<th>Bank description<th class="n">Deposit<th>Client<th>Allocated to<th>Match<th class="n">Not allocated<th>Status<th></tr></thead><tbody>${l.slice(V.bp * n, V.bp * n + n).map(row).join('')}${V.full || pages === 1 ? `<tr class="tot"><td>Total<td><td class="n">${money(T[0])}<td><td><td><td class="n">${money(T[2])}<td><td></tr>` : ''}</tbody></table></div>${pages > 1 ? `<div class="row pg"><button data-a="bkpg" data-v="-1" ${V.bp ? '' : 'disabled'}>Newer</button><span>Page ${V.bp + 1} of ${pages}</span><button data-a="bkpg" data-v="1" ${V.bp < pages - 1 ? '' : 'disabled'}>Older</button></div>` : ''}` : '<p class="empty">No deposits match this choice.</p>'}` : '<p class="empty">No deposits loaded yet. Download the statement from internet banking and choose it above.</p>'}`;
}
/* Show what was read, before anything is saved. */
function bankPrev(B) {
  BF = B; const t = l => money(l.reduce((s, r) => s + r.v, 0)), ds = B.L.map(r => r.d).sort(), bad = B.q.n ? B.q.n - B.q.ok : 0, L = B.inn.concat(B.un).sort((a, b) => a.d < b.d ? -1 : 1); BF.show = L;
  dlg('Deposits found', `<p><b>${esc(B.f)}</b>${B.ac ? `, account ending ${B.ac}` : ''}, ${fd(ds[0])} to ${fd(ds[ds.length - 1])}</p><dl class="fig"><div><dt>Deposits</dt><dd>${B.inn.length}</dd></div><div><dt>Total deposits</dt><dd>${t(B.inn)}</dd></div><div><dt>Payments out, left out (${B.outn.length})</dt><dd>${t(B.outn)}</dd></div></dl>
  ${B.un.length ? `<p class="note warn">For ${B.un.length} ${B.un.length === 1 ? 'amount' : 'amounts'} the file does not show whether it is money in or out. Tick only the deposits.</p>` : B.q.n && bad <= 1 ? '<p class="note">The amounts agree with the running balance on the statement.</p>' : `<p class="note warn">${B.q.n ? `${bad} of ${B.q.n} amounts could not be checked against the running balance.` : 'This file has no running balance to check against.'} Compare the total deposits with your statement before you continue.</p>`}
  <div class="scroll pv"><table class="tbl"><thead><tr><th><th>Date<th>Bank description<th class="n">Deposit</tr></thead><tbody>${L.map((r, i) => `<tr><td><input type="checkbox" data-bpv="${i}" ${r.s > 0 ? 'checked' : ''} aria-label="Load this deposit"><td>${fd(r.d)}<td class="bt">${esc(r.t)}<td class="n">${money(r.v)}</tr>`).join('')}</tbody></table></div>`, `<button class="pri" data-a="bkload" ${L.length ? '' : 'disabled'}>Load and match</button><button data-a="close">Cancel</button>`);
}
function bankPass(file, wrong) { BF = { file }; dlg('This statement has a password', `<p>Banks often protect emailed statements, usually with an ID or account number. It is used only to open this file on this device and is not kept.</p>${wrong ? '<p class="note warn">That password is not right.</p>' : ''}<label>Password <input type="password" id="bkpw" autocomplete="off"></label>`, '<button class="pri" data-a="bkpass">Open</button><button data-a="close">Cancel</button>'); setTimeout(() => $('#bkpw') && $('#bkpw').focus(), 50); }
async function takeBank(file, pass) { toast('Reading the statement…'); try { const B = await readBank(file, pass); $('#toast').className = ''; bankPrev(B); } catch (e) { if (e && e.name === 'PasswordException') { $('#toast').className = ''; return bankPass(file, !!pass); } if (e && e.name === 'InvalidPDFException') throw Error('This PDF is damaged or not complete. Download it again.'); throw e; } }
/* Assign by hand: choose the client, then the invoices, and leave the rest on the account. */
function bankDlg(id, cl) {
  const r = S.g[id], v = r.v, rest = bRest(v), w = cl == null ? whoIs(v.t, facts()) : null; if (cl == null) cl = w && w.l.length === 1 ? w.l[0] : ''; const old = cl && !v.al.length ? already(cl, v, bankOn(), w && w.inv) : null, p = cl ? planFor(cl, rest, w && w.inv) : { al: [], rest }, G = cl ? unitsOf(owedBy(cl)) : [], of = u => r2(p.al.filter(x => u.bs.some(b => b.id === x.b)).reduce((t, x) => t + x.a, 0));
  BK = { id, cl, G, old, rest }; const many = new Set(G.flatMap(u => u.bs.map(b => b.cl))).size > 1;
  dlg('Assign deposit', `<p><b>${money(v.a)}</b> on ${fd(v.d)}${rest < v.a - .004 ? `, <b>${money(rest)}</b> still to allocate` : ''}<br><span class="bt">${esc(v.t)}</span></p>${w && w.l.length > 1 ? `<p class="sub">Could be: ${w.l.slice(0, 8).map(n => `<button class="lnk" data-a="bkcl" data-v="${esc(n)}">${esc(n)}</button>`).join(', ')}</p>` : ''}<label>Client or group ${comboH('bkc', cl, 'Search or pick a client')}</label>
  ${!cl ? '<p class="sub">Pick the client and the open invoices appear here.</p>' : `${old ? `<label class="ck note"><input type="checkbox" id="bkold" checked><span>This payment is already recorded in the app as EFT. Link the deposit to it, and do not add it again.</span></label>` : ''}<div id="bkun" ${old ? 'hidden' : ''}>${G.length ? `<div class="scroll"><table class="tbl"><thead><tr><th>Invoice or session${many ? '<th>Client' : ''}<th class="n">Outstanding<th class="n">Pay now (R)</tr></thead><tbody>${G.map((u, i) => `<tr><td>${u.no ? `<b>${esc(u.no)}</b>, ` : ''}${fd(u.bs[0].d)}${u.bs.length > 1 ? ` and ${u.bs.length - 1} more` : ''}<br><small>${esc([...new Set(u.bs.map(desc))].join('; ').slice(0, 70))}</small>${many ? `<td>${esc([...new Set(u.bs.map(b => b.cl))].join(', '))}` : ''}<td class="n">${money(u.t)}<td class="n"><input data-bku="${i}" inputmode="decimal" value="${of(u) ? of(u).toFixed(2) : ''}" placeholder="0" aria-label="Pay now">`).join('')}</tbody></table></div>` : `<p class="note">Nothing is outstanding for ${esc(cl)}. The deposit can stay on the account as a payment in advance.</p>`}
  <div class="g2"><label>Keep on the account, in advance (R) <input id="bkacc" inputmode="decimal" value="${p.rest > .004 ? p.rest.toFixed(2) : ''}" placeholder="0"></label><label>Account for <select id="bkty">${opt('A', TYN.A, bankTy(cl))}${opt('V', TYN.V, bankTy(cl))}</select></label></div><p class="total"><span>Still not allocated</span><b id="bkleft"></b></p></div>`}`, `<button class="pri" data-a="bksave" ${cl ? '' : 'disabled'}>Assign</button><button data-a="close">Back</button>`); bankSum();
}
const bankTy = cl => { const m = famOf(cl), l = bookings().filter(b => m.has(key(b.cl)) && !b.oa).sort((a, b) => a.d < b.d ? 1 : -1)[0]; return l ? typeOf(l) : 'A'; };
const bkIn = () => ({ u: $$('[data-bku]').map(i => num(P(i.value))), acc: num(P(($('#bkacc') || {}).value || 0)) });
function bankSum() { const e = $('#bkleft'); if (!e) return; const { u, acc } = bkIn(), left = r2(BK.rest - acc - u.reduce((a, b) => a + b, 0)); e.textContent = money(left); e.className = left < -.004 ? 'hot' : ''; }
const BA = {
  bkauto: (x, b) => run(async () => { if (store.sync) await store.sync(); const n = autoBank(); render(); toast(n ? `${n} ${n === 1 ? 'deposit' : 'deposits'} matched and posted.` : 'No new certain matches. Accept the suggestions or assign the rest by hand.'); }, b),
  bkpg: v => { V.bp += +v; render(); }, bkpass: () => run(() => takeBank(BF.file, $('#bkpw').value)),
  bkload: (x, btn) => run(async () => {
    const L = $$('[data-bpv]').filter(i => i.checked).map(i => BF.show[+i.dataset.bpv]); if (!L.length) throw Error('Tick at least one deposit.'); if (store.sync) await store.sync();
    const R = loadBank(BF, L), n = autoBank(R.add.map(r => r.id)); closeD(); Object.assign(V, { bs: 'all', bq: '', bfr: '', bto: '', bp: 0 }); render();
    const left = R.add.length - n; toast(`${R.add.length} new ${R.add.length === 1 ? 'deposit' : 'deposits'}: ${n} matched, ${left} to allocate.${R.same ? ` ${R.same} already loaded before and left out.` : ''}`);
  }, btn),
  bkok: id => { const r = S.g[id], w = r && bSt(r) === 'open' && bankWho(r, facts()); if (!w || w.l.length !== 1) return render(); const al = Array.isArray(w.p) ? w.p : w.p.al; if (!al.length) return bankDlg(id); post(r, al, 0, w.l[0], 'manual'); render(); toast(`${money(r.v.a)} posted to ${w.l[0]}.${bRest(S.g[id].v) > .004 ? ` ${money(bRest(S.g[id].v))} is still to allocate.` : ''}`); },
  bkas: id => bankDlg(id), bkcl: n => bankDlg(BK.id, n),
  bksave: () => {
    const r = S.g[BK.id], ck = $('#bkold'); if (Math.abs(bRest(r.v) - BK.rest) > .004) { closeD(); render(); return toast('This deposit changed in the meantime. Open it again.', 1); } if (ck && ck.checked) post(r, BK.old, 0, BK.cl, 'manual');
    else {
      const { u, acc } = bkIn(), t = r2(acc + u.reduce((a, b) => a + b, 0)), bad = u.findIndex((x, i) => x < 0 || x > BK.G[i].t + .004); if (bad >= 0) return toast(`Enter at most ${money(BK.G[bad].t)} on ${BK.G[bad].no || 'that session'}. Put anything extra on the account.`, 1);
      if (acc < 0 || !(t > 0)) return toast('Enter an amount to allocate.', 1); if (t > BK.rest + .004) return toast(`That is more than the ${money(BK.rest)} still to allocate.`, 1);
      if (acc > .004 && !clientBy(BK.cl)) return toast('Pick one client for the amount on the account, not a group.', 1); post(r, u.flatMap((x, i) => spread(BK.G[i].bs.map(b => S.b[b.id]), x)), acc, BK.cl, 'manual', $('#bkty').value);
    }
    closeD(); render(); const x = bRest(S.g[BK.id].v); toast(`Assigned to ${BK.cl}.${x > .004 ? ` ${money(x)} is still to allocate.` : ''}`);
  },
  bkundo: id => { const r = S.g[id]; ask('Undo allocation', `This takes ${money(r2(r.v.a - bRest(r.v)))} off ${bankCl(r.v).map(esc).join(', ') || 'the booking'} again${r.v.al.some(x => x.o) ? ', except for payments that were recorded by hand' : ''}. The deposit goes back to Not allocated.`, 'Undo', () => { unpost(r); put('g', { id, v: { ...S.g[id].v, man: 1 } }, 0, 'quiet'); render(); toast('Allocation undone.'); }); },
  bkign: id => { const r = S.g[id]; put('g', { id, v: { ...r.v, ig: r.v.ig ? 0 : 1 } }); render(); toast(S.g[id].v.ig ? 'Marked as not a client payment.' : 'Brought back.'); },
  bksame: id => { put('g', { id, v: S.g[id].v, x: 1 }); render(); toast('Removed. The deposit that was loaded first stays.'); },
  bknew: id => { const { dup, ...v } = S.g[id].v; put('g', { id, v }, 0, 'quiet'); const n = autoBank([id]); render(); toast(n ? 'Matched and posted.' : 'Kept as a separate deposit.'); }
};
