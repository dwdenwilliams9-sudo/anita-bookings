/* Anita van der Lingen Physiotherapy – booking app: data model, rates, storage */
'use strict';
const HOST = document.documentElement.dataset.host;            // 'claude' or 'github'
const $ = (s, r = document) => r.querySelector(s), $$ = (s, r = document) => [...r.querySelectorAll(s)];
const esc = v => String(v ?? '').replace(/[&<>"']/g, c => ({ '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;', "'": '&#39;' }[c]));
const r2 = n => Math.round((+n || 0) * 100 + 1e-7) / 100;
const num = v => typeof v === 'number' && isFinite(v) ? v : 0;
const money = n => { n = r2(n); const s = Math.abs(n).toFixed(2).replace(/\B(?=(\d{3})+(?!\d))/g, ','); return (n < 0 ? '-R' : 'R') + s; };
const pad = n => String(n).padStart(2, '0');
const iso = d => d.getFullYear() + '-' + pad(d.getMonth() + 1) + '-' + pad(d.getDate());
const toD = s => { const [y, m, d] = s.split('-').map(Number); return new Date(y, m - 1, d); };
const addD = (s, n) => { const d = toD(s); d.setDate(d.getDate() + n); return iso(d); };
const today = () => iso(new Date());
const DN = ['Sun', 'Mon', 'Tue', 'Wed', 'Thu', 'Fri', 'Sat'];
const MN = ['Jan', 'Feb', 'Mar', 'Apr', 'May', 'Jun', 'Jul', 'Aug', 'Sep', 'Oct', 'Nov', 'Dec'];
const fd = s => s ? +s.slice(8) + ' ' + MN[+s.slice(5, 7) - 1] + ' ' + s.slice(0, 4) : '';
const dmy = s => s ? s.slice(8) + '/' + s.slice(5, 7) + '/' + s.slice(0, 4) : '';
const t2m = t => { const [h, m] = t.split(':').map(Number); return h * 60 + m; };
const m2t = m => { m = Math.min(m, 1439); return pad(Math.floor(m / 60)) + ':' + pad(m % 60); };
const norm = s => String(s ?? '').trim().replace(/\s+/g, ' ');
const key = s => norm(s).toLowerCase();
/* Names compared without capitals, accents, dots or extra spaces, so one client is not added twice. */
const fold = s => String(s ?? '').normalize('NFD').replace(/[\u0300-\u036f]/g, '').toLowerCase().replace(/['’`]/g, '').replace(/[^\p{L}\p{N}]+/gu, ' ').trim();
function lev(a, b) { let p = Array.from({ length: b.length + 1 }, (_, i) => i); for (let i = 1; i <= a.length; i++) { const c = [i]; for (let j = 1; j <= b.length; j++) c[j] = Math.min(p[j] + 1, c[j - 1] + 1, p[j - 1] + (a[i - 1] !== b[j - 1])); p = c; } return p[b.length]; }
const uid = () => Math.random().toString(36).slice(2, 8) + Date.now().toString(36).slice(-4);
const hash = s => { let a = 5381, b = 52711; for (let i = 0; i < s.length; i++) { const c = s.charCodeAt(i); a = (a * 33 ^ c) >>> 0; b = (b * 31 + c) >>> 0; } return a.toString(36) + b.toString(36); };

/* The service columns of the DATA (Corrected) sheet, K to U, and the wording used on an invoice. */
const COLS = [
  ['FN', 'FISIO NORMAL', 'Physiotherapy services'], ['FA', 'FISIO AFTER HOURS', 'Physiotherapy services (after hours)'],
  ['TC', 'TRACK CONSULTATION', 'Track consultation'], ['EC', 'EXTERNAL CONSULTATION', 'External consultation'],
  ['TS', 'TECAR/SHOCKWAVE', 'Tecar / shockwave'], ['OX', 'OXYGEN', 'HBOT (oxygen)'], ['SA', 'SAUNA', 'Sauna'], ['BO', 'BOOTS', 'Boots'],
  ['IC', 'ICE', 'Ice bath'], ['TO', 'Towel ', 'Towel'], ['OT', 'Other', 'Other']];
const COL = Object.fromEntries(COLS.map(c => [c[0], c]));

/* List of Services sheet. rule: normal = Mon-Fri 8:00-17:00, after = all other times, all = any time. */
const NH = 'PHYSIO NORMAL HOURS (8:00-17:00 MON-FRI)', Q3 = 'Single, Double, Triple', MF = '8:00-17:00 MON-FRI';
const SERVICES = [
  { id: 's1', n: NH, f: 'INITIAL SESSION', cat: 'Medical Aid', r: 750, d: 45, q: Q3, ap: MF, c: 'FN', rule: 'normal' },
  { id: 's2', n: NH, f: 'FOLLOW UP SESSION', cat: 'Medical Aid', r: 690, d: 45, q: Q3, ap: MF, c: 'FN', rule: 'normal' },
  { id: 's3', n: NH, f: 'PER SESSION', cat: 'Private Non Medical Aid', r: 720, d: 45, q: Q3, ap: MF, c: 'FN', rule: 'normal' },
  { id: 's4', n: 'PHYSIO AFTER HOURS', f: 'PER SESSION', cat: 'For Athletes Foreign', r: 1400, d: 45, q: Q3, ap: 'Only for South African Public Holidays and Saturdays and Sundays, Apply After Hour Rates', c: 'FA', rule: 'after' },
  { id: 's5', n: NH, f: 'PER SESSION', cat: 'For Athletes Foreign', r: 990, d: 45, q: Q3, ap: MF, c: 'FN', rule: 'normal' },
  { id: 's6', n: 'HBOT', f: 'PER SESSION', cat: '', r: 500, d: 45, q: Q3, ap: 'All Hours', c: 'OX', rule: 'all' },
  { id: 's7', n: 'SAUNA', f: 'PER SESSION', cat: '', r: 150, d: 45, q: Q3, ap: 'All Hours', c: 'SA', rule: 'all' },
  { id: 's8', n: 'BOOTS', f: 'PER SESSION', cat: '', r: 180, d: 45, q: Q3, ap: 'All Hours', c: 'BO', rule: 'all' },
  { id: 's9', n: 'ICE BATH', f: 'PER SESSION', cat: '', r: 110, d: 45, q: Q3, ap: 'All Hours', c: 'IC', rule: 'all' },
  { id: 's10', n: 'TOWEL', f: 'PER SESSION', cat: '', r: 40, d: 45, q: Q3, ap: 'All Hours', c: 'TO', rule: 'all' }];
const colFor = n => { n = n.toUpperCase(); return /AFTER/.test(n) ? 'FA' : /PHYSIO|FISIO/.test(n) ? 'FN' : /HBOT|OXY/.test(n) ? 'OX' : /SAUNA/.test(n) ? 'SA' : /BOOT/.test(n) ? 'BO' : /ICE/.test(n) ? 'IC' : /TOWEL/.test(n) ? 'TO' : /TRACK/.test(n) ? 'TC' : /EXTERNAL/.test(n) ? 'EC' : /TECAR|SHOCK/.test(n) ? 'TS' : 'OT'; };
const svcName = s => /NORMAL HOURS/i.test(s.n) ? (s.rule === 'all' ? 'Physio' : 'Physio normal hours') : /AFTER HOURS/i.test(s.n) ? 'Physio after hours' : s.n === 'HBOT' ? 'HBOT' : s.n[0] + s.n.slice(1).toLowerCase();
const svcSub = s => [s.f === 'PER SESSION' ? '' : s.f[0] + s.f.slice(1).toLowerCase(), s.cat].filter(Boolean).join(' · ');

/* South African public holidays (Public Holidays Act: a holiday on a Sunday moves to the Monday). */
const hc = {};
function holidays(y) {
  if (hc[y]) return hc[y];
  const a = y % 19, b = Math.floor(y / 100), c = y % 100, d = Math.floor(b / 4), e = b % 4, f = Math.floor((b + 8) / 25), g = Math.floor((b - f + 1) / 3),
    h = (19 * a + b - d - g + 15) % 30, i = Math.floor(c / 4), k = c % 4, l = (32 + 2 * e + 2 * i - h - k) % 7, m = Math.floor((a + 11 * h + 22 * l) / 451),
    em = Math.floor((h + l - 7 * m + 114) / 31), ed = (h + l - 7 * m + 114) % 31 + 1, es = y + '-' + pad(em) + '-' + pad(ed), o = {};
  [['01-01', "New Year's Day"], ['03-21', 'Human Rights Day'], ['04-27', 'Freedom Day'], ['05-01', "Workers' Day"], ['06-16', 'Youth Day'], ['08-09', "National Women's Day"],
  ['09-24', 'Heritage Day'], ['12-16', 'Day of Reconciliation'], ['12-25', 'Christmas Day'], ['12-26', 'Day of Goodwill']].forEach(([x, n]) => o[y + '-' + x] = n);
  for (const x of Object.keys(o)) if (toD(x).getDay() === 0 && !o[addD(x, 1)]) o[addD(x, 1)] = o[x] + ' (observed)';
  o[addD(es, -2)] = 'Good Friday'; o[addD(es, 1)] = 'Family Day';
  return hc[y] = o;
}
const holiday = d => holidays(+d.slice(0, 4))[d] || (cfg('hols', []).find(h => h.d === d) || {}).n || '';
/* After hours = weekends and public holidays, or more than half of the session falling before 8:00 or after 17:00 on a weekday. */
function dayKind(d, t, len = 45) {
  const w = toD(d).getDay(); if (w === 0 || w === 6 || holiday(d)) return 'after'; if (!t) return 'normal';
  const s = t2m(t), inside = Math.max(0, Math.min(s + len, 1020) - Math.max(s, 480)); return len - inside > len / 2 ? 'after' : 'normal';
}
/* Of n sessions back to back from time t, how many are after hours. */
const afterCount = (d, t, n, len = 45) => { let c = 0; for (let i = 0; i < n; i++) if (dayKind(d, t && m2t(t2m(t) + i * len), len) === 'after') c++; return c; };

/* ---------- state: three collections of records, each {…, u: time changed, x: 1 if deleted} ---------- */
const S = { b: {}, c: {}, i: {}, g: {}, a: {} }, KINDS = ['b', 'c', 'i', 'g', 'a'];
const cfg = (k, d) => S.g[k] && !S.g[k].x ? S.g[k].v : d;
/* Practice rule: only foreign athletes have an after-hours rate. Every other client pays the normal rate at all hours. */
const foreign = c => /foreign/i.test(c || '');
/* Settlement discount per physio session when the account is settled in cash. Set per rate on Rates & setup; R80 for private (non medical aid) clients and foreign athletes unless changed there. */
const cashOff = s => s.cd != null ? num(s.cd) : /foreign|private/i.test(s.cat || '') ? 80 : 0;
const services = () => cfg('services', SERVICES).map(s => ({ ...s, cd: cashOff(s) })).map(s => s.rule === 'normal' && !foreign(s.cat) ? { ...s, rule: 'all', ap: 'All Hours' } : s), physios = () => cfg('physios', []), vatRate = () => cfg('vat', 15);
const live = k => Object.values(S[k]).filter(r => !r.x);
const bookings = () => live('b');
const clients = () => live('c').sort((a, b) => a.n.localeCompare(b.n, undefined, { sensitivity: 'base' }));
const clientBy = n => { const k = key(n), f = fold(n), l = live('c'); return k ? l.find(c => key(c.n) === k) || (f && l.find(c => fold(c.n) === f)) || undefined : undefined; };
/* Clients already listed whose name looks like the typed one: same first name, or a spelling slip. */
function similar(n) { const f = fold(n), a = f.split(' ')[0]; if (f.length < 2) return []; return clients().filter(c => { const g = fold(c.n); return g !== f && (g.split(' ')[0] === a || g.startsWith(f) || (f.length > 3 && lev(f, g) <= (f.length > 6 ? 2 : 1))); }).slice(0, 12); }
/* Commission: a percentage per physio, of the month's total billed excluding VAT. v = { r: { name: [{ m: 'YYYY-MM', p, t, w }] } }; a new percentage counts from its month, so earlier months keep theirs. The first one also covers the months before it.
   t = monthly turnover (physio services excluding VAT) that must be exceeded before commission is earned, 0 = none; w = 'all' pays on the whole month once t is exceeded, otherwise only on the part above t. */
const commCfg = () => cfg('comm', { r: {} });
const commRule = (py, d) => { const l = [...(commCfg().r[py] || [])].sort((a, b) => a.m < b.m ? -1 : 1), m = d.slice(0, 7), x = l.filter(x => x.m <= m).pop() || l[0] || {}; return { p: num(x.p), t: num(x.t), w: x.w === 'all' ? 'all' : '' }; };
const commPct = (py, d) => commRule(py, d).p;
const commTxt = r => r.t ? r.w === 'all' ? `on all of the month once ${money(r.t)} is exceeded` : `on the part above ${money(r.t)} a month` : '';
/* Kept unrounded per session and rounded on the total, so that a month agrees with the same sum done by hand. */
const r6 = n => Math.round(n * 1e6) / 1e6;
/* The physio services of a booking, after their share of a combo price and the cash discount. Recovery services (HBOT, sauna, boots, ice bath, towel) earn no commission, also when a physio is on the booking. */
const phNet = b => { if (b.st === 'x' || b.f || !b.l.some(isPh)) return 0; const s = lineSum(b), p = s ? num(b.pay) * lineSum({ l: b.l.filter(isPh) }) / s : num(b.pay); return Math.max(0, r6(p - num(b.dc))); };
/* Billed excluding VAT: as on the invoice, or at the client's usual VAT treatment until it is invoiced. Zero rated has no VAT to take off. */
const exVat = b => { const v = invOf(b), z = v ? v.vt !== 'S' : typeOf(b) === 'V' || (clientBy(b.cl) || {}).vt === 'Z', r = v && !z ? num(v.vr) : vatRate(), a = phNet(b); return z ? a : r6(a * 100 / (100 + r)); };
/* The part of a session that earns commission. The threshold is always tested on the physio's whole calendar month, in date and time order, whatever period is on the screen. Kept until a record changes. */
let CX = null;
function commOn(b) {
  if (!b.py || b.f || b.st === 'x') return 0; const r = commRule(b.py, b.d); if (!r.t) return exVat(b);
  if (!CX) { CX = {}; bookings().forEach(x => { if (x.py && !x.f && x.st !== 'x' && commRule(x.py, x.d).t) { const k = x.py + '|' + x.d.slice(0, 7); (CX[k] = CX[k] || { l: [] }).l.push(x); } }); }
  const g = CX[b.py + '|' + b.d.slice(0, 7)]; if (!g) return 0;
  if (!g.on) {
    const at = x => x.d + (x.t || '99:99') + x.id, tot = r6(g.l.reduce((t, x) => t + exVat(x), 0)); let run = 0; g.on = {};
    g.l.sort((x, y) => at(x) < at(y) ? -1 : 1).forEach(x => { const v = exVat(x), was = Math.max(0, run - r.t); run = r6(run + v); g.on[x.id] = r.w === 'all' ? (tot > r.t + .004 ? v : 0) : r6(Math.max(0, run - r.t) - was); });
  }
  return num(g.on[b.id]);
}
const comm = b => b.py && !b.f ? r6(commOn(b) * commPct(b.py, b.d) / 100) : 0;
const lineSum = b => r2(b.l.reduce((t, l) => t + l.q * l.r, 0));
const net = b => r2(num(b.pay) - num(b.dc));                      // pay = the price, dc = settlement discount given
const due = b => b.st === 'x' ? 0 : net(b);
const out = b => b.st === 'x' ? 0 : r2(net(b) - num(b.pd));
const cashDisc = b => b.co ? 0 : r2(b.l.reduce((t, l) => { const s = services().find(s => l.s ? s.id === l.s : s.c === l.c && s.cat && s.cat === b.rt); return t + (s ? s.cd * l.q : 0); }, 0));
const status = b => b.st === 'x' ? 'cancelled' : out(b) < -.005 ? 'over' : out(b) < .005 ? (num(b.pay) || num(b.pd) ? 'paid' : 'nil') : num(b.pd) > 0 ? 'part' : 'unpaid';
const STN = { cancelled: 'Cancelled', over: 'Overpaid', paid: 'Paid', nil: 'No charge', part: 'Part paid', unpaid: 'Not paid' };
const docOf = (k, r) => k === 'b' ? 'b-' + r.id.slice(0, 6) : k === 'i' ? 'i-' + r.id.slice(0, 6) : k === 'c' ? 'c-' + (parseInt(r.id.slice(-2), 36) % 8) : k === 'a' ? 'a-' + r.id.slice(0, 7) : r.id.startsWith('t-') ? 'g-t' + (parseInt(r.id.slice(-2), 36) % 8) : 'g';

let store, onChange = () => { };
/* ---------- how a session was paid ---------- */
const METHODS = ['Cash', 'Card', 'EFT', 'Medical Aid', 'Vital'];      // Vital stays for the sessions of the original workbook

/* ---------- people ---------- */
/* full = everything, including other administrators; admin = runs the practice and the physios' profiles; user = bookings and payments */
const USERS0 = [['den', 'Den', 'full'], ['beunda', 'Beunda', 'full'], ['celine', 'Celine', 'admin'], ['anita', 'Anita', 'admin'], ['karien', 'Karien', 'user'], ['samantha', 'Samantha', 'user'], ['anje', 'Anje', 'user'], ['lizhan', 'Lizhan', 'user']];
const ROLE = { full: 'Full administrator', admin: 'Administrator', user: 'User' };
let U = null;
const users = () => { const m = {}; USERS0.forEach(([id, n, role]) => m[id] = { id, n, role }); Object.values(S.g).forEach(r => { if (r.id.startsWith('u-') && !r.x) { const id = r.id.slice(2); m[id] = { ...m[id], ...r.v, id }; } }); return Object.values(m); };
const userBy = id => users().find(u => u.id === id);
const isAdmin = () => !!U && U.role !== 'user', isFull = () => !!U && U.role === 'full';
const mayManage = u => isFull() || (isAdmin() && u.role === 'user');
function putUser(id, ch, act) { const { id: _, ...v } = { ...(userBy(id) || {}), ...ch }; put('g', { id: 'u-' + id, v }, 0, act); }

/* ---------- audit trail: who did what, written with every change and never edited ---------- */
const sTime = ms => { const d = new Date(ms); return dmy(iso(d)) + ' ' + pad(d.getHours()) + ':' + pad(d.getMinutes()); };
const FLD = { cl: ['Client'], d: ['Date', dmy], t: ['Start'], e: ['End'], py: ['Physio'], ct: ['Client type'], rt: ['Rate type'], co: ['Combo price', v => v ? money(v) : ''], cc: ['Combo comment'], pay: ['To pay', money], dc: ['Settlement discount', money], pd: ['Paid', money], m: ['Method'], rd: ['Receipt date', dmy], rn: ['Receipt number'], inv: ['Invoice'] };
function auditOf(k, o, r, act) {
  if (k === 'a') return [];
  const A = (ac, det, x = {}) => [{ ac, det, ...x }];
  if (k === 'b') {
    const s = r.x ? o || r : r, at = { ref: r.id, cl: s.cl || '', d: s.d || '', t: s.t || '', py: s.py || '' };
    if (r.x) return A('Booking deleted', o ? desc(o) + ', ' + money(num(o.pay)) : '', at);
    if (!o) return A(r.oa ? 'Payment on account' : r.f ? 'Transfer fee added' : 'Booked', desc(r) + ', ' + money(num(r.pay)) + (r.e ? ', until ' + r.e : '') + (r.pd ? ', paid ' + money(r.pd) : ''), at);
    const ch = Object.entries(FLD).filter(([f]) => (o[f] || '') !== (r[f] || '')).map(([f, [n, s = String]]) => `${n}: ${o[f] ? s(o[f]) : 'blank'} to ${r[f] ? s(r[f]) : 'blank'}`);
    if (desc(o) !== desc(r)) ch.push(`Services: ${desc(o)} to ${desc(r)}`);
    if ((o.st || '') !== (r.st || '')) return A(r.st === 'x' ? 'Booking cancelled' : 'Booking restored', ch.join('; '), at);
    if (!ch.length) return [];
    return A(num(o.pd) !== num(r.pd) ? (num(r.pd) > num(o.pd) ? 'Marked as paid' : 'Marked as not paid') : (o.inv || '') !== (r.inv || '') ? (r.inv ? 'Invoiced' : 'Removed from invoice') : 'Booking changed', ch.join('; '), at);
  }
  if (k === 'c') return A(r.x ? 'Client deleted' : o ? 'Client changed' : 'Client added', o && !r.x ? Object.entries({ n: 'name', no: 'client number', ph: 'phone', em: 'email', vn: 'VAT number', cty: 'client type', rt: 'rate type', g: 'group', gn: 'group number', vt: 'VAT treatment', ma: 'medical aid', mp: 'medical aid plan', mn: 'medical aid number', a: 'address' }).filter(([f]) => String(o[f] || '').replace(/,/g, '') !== String(r[f] || '').replace(/,/g, '')).map(([f, n]) => f === 'n' ? `name ${o.n} to ${r.n}` : n).join(', ') : '', { cl: r.n });
  if (k === 'i') return A(r.st === 'x' ? 'Invoice cancelled' : o ? 'Invoice discount updated' : 'Invoice issued', `${r.no}, ${o && r.st !== 'x' ? `settlement discount ${money(r2(Object.values(r.dcs || {}).reduce((t, x) => t + x, 0)))}, now ` : ''}${money(invTotals(r).inc)} incl. VAT, ${vatLabel(r)}${isEuro(r) ? `, in Euro at R${r.fx}: ${curF(r)(invTotals(invDisp(r)).inc)}` : ''}`, { cl: r.bt, d: r.d });
  if (r.id.startsWith('k-')) return A(r.x ? 'Blocked time removed' : o ? 'Blocked time changed' : 'Time blocked', blkText(r.v), { d: r.v.d, t: r.v.ad ? '' : r.v.t, py: r.v.py || 'All physios' });
  if (r.id.startsWith('t-')) {
    if (act === 'quiet') return []; const v = r.v || {}, was = (o && o.v) || {}, n = l => (l || []).length, cl = [...new Set((n(v.al) ? v.al : was.al || []).map(x => (S.b[x.b] || {}).cl).filter(Boolean))].join(', ');
    return A(r.x ? 'Deposit removed, loaded twice' : n(v.al) > n(was.al) ? 'Deposit allocated' : n(v.al) < n(was.al) ? 'Deposit allocation undone' : v.ig ? 'Deposit marked as not a client payment' : 'Deposit brought back', `${money(v.a)} on ${dmy(v.d)}: ${v.t}${n(v.al) > n(was.al) && v.how ? `. Matched ${{ manual: 'by hand', learnt: 'as the same payer as before' }[v.how] || 'by ' + v.how}` : ''}`, { cl, d: v.d });
  }
  if (r.id === 'mail') return A('Statement email setup changed', `automatic ${r.v.on ? 'on' : 'off'}`);
  if (r.id === 'comm') return A('Commission changed', Object.entries((r.v || {}).r || {}).map(([n, l]) => [n, (o && o.v && o.v.r[n]) || [], l]).filter(([, a, l]) => JSON.stringify(a) !== JSON.stringify(l)).map(([n, , l]) => { const x = l[l.length - 1], c = commTxt({ t: num(x.t), w: x.w }); return `${n} ${x.p}%${c ? ' ' + c : ''} from ${x.m}`; }).join(', '));
  return A(act || { services: 'Rates changed', physios: 'Physio list changed', vat: 'VAT rate changed', hols: 'Extra holidays changed', invFrom: 'Invoice numbering changed', letter: 'Vital letterhead changed', letterA: 'Anita van der Lingen letterhead changed' }[r.id] || 'Setup changed', act && r.v ? r.v.n || '' : '');
}
function audit(list) { const ts = Date.now(), p = iso(new Date()).replace(/-/g, ''), l = [].concat(list).map(x => ({ id: p + '-' + uid(), ts, u: ts, by: U ? U.n : '', cl: '', d: '', t: '', py: '', det: '', ref: '', ...x })); l.forEach(r => S.a[r.id] = r); store.save('a', l); }

/* ---------- invoice numbers: one running series, and one live invoice per booking ---------- */
let IX = null;                                            // booking id -> its live invoice, taken from the invoices themselves
function invOf(b) { if (!IX) { IX = { by: {}, off: new Set() }; live('i').forEach(v => v.st === 'x' ? IX.off.add(v.no) : v.ids.forEach(i => IX.by[i] = v)); } return IX.by[b.id] || null; }
const invNo = b => { const v = invOf(b); return v ? v.no : b.inv && !IX.off.has(b.inv) ? b.inv : ''; };
/* Client type: A = Anita van der Lingen (the physio services), V = Vital (everything else), unless someone chose otherwise on the booking or the client. An issued invoice fixes it. */
const TYN = { A: 'Anita van der Lingen', V: 'Vital' }, PHC = ['FN', 'FA', 'TC', 'EC', 'TS'], isPh = l => PHC.includes(l.c);
const typeOf = b => { const v = invOf(b); return v ? v.ty || 'V' : b.ty || (docNo(b) ? 'V' : b.l.some(isPh) ? 'A' : 'V'); };
const isMixed = b => b.l.some(isPh) && b.l.some(l => !isPh(l) && l.q * l.r);
/* A booking with both kinds of service becomes two, so that each has its own invoice: the physio part keeps the physio and the start, the rest follows on. Price, discount and payment are shared out to the cent. */
function splitB(b) {
  if (b.f || b.h || b.tym || !isMixed(b) || docNo(b)) return [b];
  const A = b.l.filter(isPh), V = b.l.filter(l => !isPh(l)), sA = lineSum({ l: A }), s = lineSum(b), pA = b.co ? r2(num(b.pay) * (s ? sA / s : 0)) : sA, pV = r2(num(b.pay) - pA), dA = Math.min(num(b.dc), pA), dV = r2(num(b.dc) - dA), full = num(b.pd) >= net(b) - .004;
  const pdA = full ? r2(num(b.pd) - (pV - dV)) : Math.min(num(b.pd), r2(pA - dA)), pdV = r2(num(b.pd) - pdA), len = A.reduce((t, l) => t + l.q * ((services().find(x => x.id === l.s) || {}).d || 45), 0), mid = b.t ? t2m(b.t) + len : 0, end = b.t && b.e ? t2m(b.e) : 0, at = mid < 1380 && mid ? m2t(mid) : b.t;
  const pay = (x, dc, pd) => ({ ...x, dc, pd, ...(pd ? {} : { m: '', rd: '', rn: '' }) });
  return [pay({ ...b, l: A, pay: pA, co: b.co ? pA : null, ty: 'A', ct: TYN.A, ...(end > mid ? { e: at } : {}) }, dA, pdA), pay({ ...b, id: newId(b.d), l: V, pay: pV, co: b.co ? pV : null, ty: 'V', ct: TYN.V, py: '', t: at, e: at && end > mid ? b.e : at ? m2t(t2m(at) + 45) : '' }, dV, pdV)];
}
const vNum = s => { const m = /^V\s*0*(\d{1,7})\b/i.exec(s || ''); return m ? +m[1] : 0; };
/* The workbook often has the V number in its Receipt column; such a session counts as invoiced too. */
const docNo = b => invNo(b) || (b.h && vNum(b.rn) ? norm(b.rn) : '');
const toInvoice = b => !docNo(b) && due(b) > 0;
const usedInv = () => Math.max(0, ...Object.values(S.i).map(v => vNum(v.no)), ...Object.values(S.b).map(b => Math.max(vNum(b.inv), b.h ? vNum(b.rn) : 0)));
const lastInv = () => Math.max(usedInv(), cfg('invFrom', 1) - 1);
/* Vital: one running series, V00261 and on. Anita van der Lingen: A, the invoice date and a number for that day, as on the template: A0708202601. */
const aPre = d => 'A' + d.slice(8) + d.slice(5, 7) + d.slice(0, 4);
const nextInvNo = (ty = 'V', d = today()) => ty === 'V' ? 'V' + String(lastInv() + 1).padStart(5, '0') : aPre(d) + String(1 + Math.max(0, ...[...Object.values(S.i).map(v => v.no), ...Object.values(S.b).map(b => b.inv)].filter(n => n && n.startsWith(aPre(d))).map(n => +n.slice(9) || 0))).padStart(2, '0');
const invKey = no => { const m = /^A(\d\d)(\d\d)(\d{4})(\d+)$/.exec(no); return m ? 'A' + m[3] + m[2] + m[1] + m[4].padStart(4, '0') : 'V' + String(vNum(no)).padStart(9, '0') + no; };
const holdAll = () => { const c = {}; KINDS.forEach(k => c[k] = { ...S[k] }); return () => { KINDS.forEach(k => S[k] = c[k]); IX = CX = null; }; };

/* ---------- one physio, one client at a time ---------- */
const endOf = b => b.e ? t2m(b.e) : t2m(b.t) + 45;
/* Time an administrator has blocked: v = { py ('' = all physios), d, d2, rp (how it repeats), ad (all day), t, e, n (reason) }. */
const RPT = { all: 'every day', wd: 'Monday to Friday', wk: 'same weekday every week' };
const blocks = () => Object.values(S.g).filter(r => r.id.startsWith('k-') && !r.x);
const blockOn = (v, d) => d >= v.d && d <= (v.d2 || v.d) && (v.rp === 'wd' ? toD(d).getDay() % 6 !== 0 : v.rp === 'wk' ? toD(d).getDay() === toD(v.d).getDay() : true);
const blkText = v => `${v.py || 'All physios'}, ${dmy(v.d)}${v.d2 && v.d2 !== v.d ? ' to ' + dmy(v.d2) + ', ' + RPT[v.rp || 'all'] : ''}, ${v.ad ? 'all day' : v.t + ' to ' + v.e}${v.n ? ': ' + v.n : ''}`;
/* A blocked period looks like a booking to the double-booking check, so every way of booking respects it. */
const blockedFor = b => !b.py || b.st === 'x' ? [] : blocks().filter(({ v }) => (!v.py || v.py === b.py) && blockOn(v, b.d) && (v.ad || b.t && t2m(v.t) < endOf(b) && t2m(v.e) > t2m(b.t))).map(r => ({ id: r.id, blk: r.v, d: b.d, py: b.py, t: r.v.ad ? '00:00' : r.v.t, e: r.v.ad ? '24:00' : r.v.e, cl: 'Blocked' + (r.v.n ? ': ' + r.v.n : '') }));
const clashOf = (b, also = []) => !b.t || !b.py || b.st === 'x' ? blockedFor(b) : [...blockedFor(b), ...bookings().filter(o => !also.some(a => a.id === o.id)), ...also].filter(o => o.id !== b.id && o.st !== 'x' && o.d === b.d && o.py === b.py && o.t && t2m(o.t) < endOf(b) && endOf(o) > t2m(b.t));

function put(k, recs, at, act) {                              // save one or more records everywhere; at = 1 for workbook rows, so any later edit wins
  recs = [].concat(recs); const u = at || Date.now();
  const notes = []; IX = CX = null;
  recs.forEach(r => {
    const o = S[k][r.id];
    if (!at) {
      const n = auditOf(k, o, r, act); notes.push(...n);
      if (k === 'b' && !r.x) { if (!o) { r.by = U ? U.n : ''; r.at = u; } else { r.by = o.by || ''; r.at = o.at || 0; r.mb = n.length && U ? U.n : o.mb || ''; r.ma = n.length ? u : o.ma || 0; } }
    }
    r.u = Math.max(u, ((o || {}).u || 0) + 1); S[k][r.id] = r;
  });
  store.save(k, recs); if (notes.length) audit(notes); onChange();
}
const setCfg = (id, v, at) => put('g', { id, v }, at);
const drop = (k, r) => put(k, { id: r.id, x: 1, ...(k === 'c' ? { n: r.n } : {}), ...(k === 'b' ? { d: r.d, l: [] } : {}) });
function merge(from) {                                   // newest change of each record wins
  let n = 0; IX = CX = null;
  for (const k of KINDS) for (const [id, r] of Object.entries(from[k] || {})) {
    if (!r || typeof r !== 'object' || !/^[\w-]+$/.test(id) || r.id !== id) continue;
    if (k === 'b' && r.m === 'On Account') Object.assign(r, { m: '', pd: 0, rd: '', rn: '' });      // on account is not a payment: the amount is still owed
    if (!S[k][id] || (r.u || 0) > (S[k][id].u || 0)) { S[k][id] = r; n++; }
  }
  return n;
}
const snapshotAll = () => ({ app: 'anita-bookings', v: 2, b: S.b, c: S.c, i: S.i, g: S.g, a: S.a });
/* A copy to carry elsewhere leaves out the profiles, because each copy of the app has its own access codes. */
const backupAll = () => ({ ...snapshotAll(), g: Object.fromEntries(Object.entries(S.g).filter(([i]) => !i.startsWith('u-'))) });

/* ---------- storage inside Claude: the artifact's own private database ---------- */
function claudeStore() {
  let db, busy = new Set(), q = {}, fails = 0; const me = 't' + uid();
  const take = snap => { const f = { b: {}, c: {}, i: {}, g: {}, a: {} }; snap.docs.forEach(d => Object.entries(d.data().r || {}).forEach(([p, r]) => { if (f[p[0]]) f[p[0]][p.slice(2)] = JSON.parse(JSON.stringify(r)); })); return merge(f); };
  const flush = async doc => {
    if (busy.has(doc) || !q[doc]) return; busy.add(doc);
    const part = q[doc]; delete q[doc];
    try {
      const ref = db.doc('vital/' + doc), body = { r: JSON.parse(JSON.stringify(part)) };
      const s = await ref.get();
      if (s.exists) await ref.update(body); else await ref.set(body);
      fails = 0; state(Object.keys(q).length ? 'Saving…' : 'Saved');
    } catch (e) {
      q[doc] = { ...part, ...(q[doc] || {}) }; fails++;
      if (fails > 4 || !['unavailable', 'resource_exhausted'].includes(e.code)) state('Not saved: ' + (e.message || e.code) + ' – tap to retry', 1);
      else setTimeout(() => flush(doc), 1500 * fails + Math.random() * 800);
    }
    busy.delete(doc); if (q[doc] && !fails) flush(doc);
  };
  const state = (t, bad) => { store.msg = t; store.bad = !!bad; syncLabel(); };
  return {
    msg: 'Connecting…', raw: null,
    async use(raw) { store.raw = raw; }, async create(raw) { store.raw = raw; }, begin() { },
    save(k, recs) {
      if (!db) { state('Not saved – data store not reached yet', 1); }
      for (const r of recs) { const d = docOf(k, r); (q[d] = q[d] || {})[k + ':' + r.id] = r; }
      state('Saving…'); if (db) Object.keys(q).forEach(flush);
    },
    retry() { fails = 0; Object.keys(q).forEach(flush); },
    /* Run a change that must not happen twice at once, on the newest records: others wait for the lease. */
    async alone(fn) {
      const lock = db.doc('vital/lock'); let got = false;
      for (let i = 0; i < 12 && !got; i++) { got = (await lock.acquire({ holder: me, ttlMs: 8000 })).acquired; if (!got) await new Promise(r => setTimeout(r, 900)); }
      if (!got) throw Error('Someone else is issuing an invoice right now. Try again in a moment.');
      take(await db.collection('vital').limit(1000).get()); const out = fn();
      for (let i = 0; i < 60 && (Object.keys(q).length || busy.size); i++) { if (store.bad) throw Error('The invoice is not saved yet. Use the red message at the top to retry.'); await new Promise(r => setTimeout(r, 150)); }
      return out;
    },
    async start(ready) {
      db = window.claude && await window.claude.use('db');
      if (!db) return ready('This view cannot reach the app’s data. Open the app signed in to claude.ai.');
      let first = true;
      try { const r = await fetch('seed.json'); if (r.ok) merge(await r.json()); else throw 0; } catch { setTimeout(() => toast('The client list could not be read. Reload the app.', 1), 500); }   // the practice's workbook; saved changes are laid over it
      const timer = setTimeout(() => state('Data not reached yet – still trying', 1), 10000);
      db.collection('vital').onSnapshot(snap => {
        const n = take(snap);
        if (!snap.metadata.fromCache) { clearTimeout(timer); if (!Object.keys(q).length) state('Saved'); if (first) { first = false; return ready(); } }
        if (n && !first) onChange();
      }, e => { clearTimeout(timer); state('Data store closed: ' + e.message, 1); if (first) ready(e.message); });
    }
  };
}

/* ---------- storage in the GitHub app: encrypted on the device, optional sync to a private repository ---------- */
const b64 = u => { let s = ''; for (let i = 0; i < u.length; i += 32768) s += String.fromCharCode(...u.subarray(i, i + 32768)); return btoa(s); };
const unb64 = s => Uint8Array.from(atob(s.replace(/\s/g, '')), c => c.charCodeAt(0));
async function deriveKey(code, salt) {
  const m = await crypto.subtle.importKey('raw', new TextEncoder().encode(code), 'PBKDF2', false, ['deriveKey']);
  return crypto.subtle.deriveKey({ name: 'PBKDF2', hash: 'SHA-256', salt, iterations: 400000 }, m, { name: 'AES-GCM', length: 256 }, false, ['encrypt', 'decrypt']);
}
const pipe = async (u, s) => new Uint8Array(await new Response(new Blob([u]).stream().pipeThrough(s)).arrayBuffer());
const rnd = n => crypto.getRandomValues(new Uint8Array(n));
async function seal(obj, key) {
  const iv = rnd(12), z = await pipe(new TextEncoder().encode(JSON.stringify(obj)), new CompressionStream('gzip'));
  return { iv: b64(iv), data: b64(new Uint8Array(await crypto.subtle.encrypt({ name: 'AES-GCM', iv }, key, z))) };
}
async function unseal(box, key) {
  const z = new Uint8Array(await crypto.subtle.decrypt({ name: 'AES-GCM', iv: unb64(box.iv) }, key, unb64(box.data)));
  return JSON.parse(new TextDecoder().decode(await pipe(z, new DecompressionStream('gzip'))));
}
/* The records have one random key. Each person's record holds that key locked under their own access code; no code is stored. */
async function wrap(code, raw) { const s = rnd(16), i = rnd(12), k = await deriveKey(code, s); return { s: b64(s), i: b64(i), w: b64(new Uint8Array(await crypto.subtle.encrypt({ name: 'AES-GCM', iv: i }, k, raw))) }; }
async function unwrap(code, o) { const k = await deriveKey(code, unb64(o.s)); return new Uint8Array(await crypto.subtle.decrypt({ name: 'AES-GCM', iv: unb64(o.i) }, k, unb64(o.w))); }
/* A typed code may have Caps Lock on, a capital first letter or a stray space: try those before refusing it. */
async function unwrapTyped(c, o) {
  const t = c.trim(), swap = x => [...x].map(h => h === h.toUpperCase() ? h.toLowerCase() : h.toUpperCase()).join(''); let err;
  for (const v of new Set([c, t, t + ' ', swap(t), swap(t.slice(0, 1)) + t.slice(1)])) try { return await unwrap(v, o); } catch (e) { err = e; }
  throw err;
}
const setupCode = () => { const A = 'ABCDEFGHJKMNPQRSTUVWXYZ23456789', c = [...rnd(12)].map(x => A[x % 31]).join(''); return c.slice(0, 4) + '-' + c.slice(4, 8) + '-' + c.slice(8); };
const cleanSetup = s => String(s).toUpperCase().replace(/[^A-Z0-9]/g, '');
const idb = (mode, f) => new Promise((ok, no) => {
  const o = indexedDB.open('anita-bookings', 1); o.onupgradeneeded = () => o.result.createObjectStore('s'); o.onerror = () => no(o.error);
  o.onsuccess = () => { const t = o.result.transaction('s', mode), r = f(t.objectStore('s')); t.oncomplete = () => { ok(r.result); o.result.close(); }; t.onerror = () => no(t.error); };
});
function githubStore() {
  let key = null, held = false, dev = {}, tSave, tSync, syncing = false, again = false, started = false;
  const state = (t, bad) => { store.msg = t; store.bad = !!bad; syncLabel(); };
  const people = () => Object.fromEntries(Object.entries(S.g).filter(([i]) => i.startsWith('u-')));
  const boxed = async extra => ({ v: 2, users: people(), ...await seal({ ...snapshotAll(), ...extra }, key) });      // only names, roles and locked keys stay readable
  const writeLocal = async () => { const s = JSON.stringify(await boxed({ dev })); await idb('readwrite', o => o.put(s, 'box')); };
  const api = (opt = {}) => fetch(`https://api.github.com/repos/${dev.repo}/contents/bookings.enc.json`, { cache: 'no-store', ...opt, headers: { Authorization: 'Bearer ' + dev.token, Accept: 'application/vnd.github+json', ...(opt.headers || {}) } });
  const hm = () => new Date().toTimeString().slice(0, 5), imp = raw => crypto.subtle.importKey('raw', raw, 'AES-GCM', false, ['encrypt', 'decrypt']);
  const self = {
    msg: 'Locked', raw: null, old: false,
    get dev() { return dev; },
    async look() { const t = await idb('readonly', s => s.get('box')); if (!t) return false; const b = JSON.parse(t); self.old = b.v === 1; if (!self.old) merge({ g: b.users }); return true; },
    async openOld(code) { const b = JSON.parse(await idb('readonly', s => s.get('box'))), o = await unseal(b, await deriveKey(code, unb64(b.salt))); dev = o.dev || {}; merge(o); self.legacy = code; },
    async use(raw) {
      key = await imp(raw); self.raw = raw; const o = await unseal(JSON.parse(await idb('readonly', s => s.get('box'))), key);
      Object.keys(S.g).filter(i => i.startsWith('u-')).forEach(i => delete S.g[i]); dev = o.dev || {}; merge(o); state('Saved on this device');
      const prev = await idb('readonly', s => s.get('prev'));                              // records this device had before a setup file was opened on it
      if (prev) { try { const p = await unseal(JSON.parse(prev), key); if (!dev.repo) dev = p.dev || {}; merge(p); await writeLocal(); await idb('readwrite', s => s.delete('prev')); } catch { } }
    },
    async create(raw) { key = await imp(raw); self.raw = raw; state('Saved on this device'); },
    begin() { if (started) return; started = true; self.sync(); setInterval(() => document.visibilityState === 'visible' && self.sync(), 30000); addEventListener('online', () => self.sync()); },
    async takeSetup(text) { const o = JSON.parse(text); if (!['anita-setup', 'anita-offline'].includes(o.app) || !o.box || o.box.v !== 2) throw Error('That is not a setup file or offline file from this app.'); const was = await idb('readonly', s => s.get('box')); if (was && !(await idb('readonly', s => s.get('prev')))) await idb('readwrite', s => s.put(was, 'prev')); await idb('readwrite', s => s.put(JSON.stringify(o.box), 'box')); Object.keys(S.g).filter(i => i.startsWith('u-')).forEach(i => delete S.g[i]); self.old = false; },
    /* The offline file: everything on this device, encrypted like the shared records. It opens only in this practice's app. */
    async offlineFile() { await writeLocal(); return JSON.stringify({ app: 'anita-offline', by: U ? U.n : '', at: Date.now(), box: JSON.parse(await idb('readonly', s => s.get('box'))) }); },
    /* The offline copy: the whole app in one page with the encrypted records inside, for a double-click on a computer. */
    async offlinePage() { const data = (await self.offlineFile()).replace(/</g, '\\u003c'), r = await fetch('offline.html'); if (!r.ok) throw Error('The offline copy is not available yet. Open the app once while online, then try again.'); const t = await r.text(), m = '<script type="application/json" id="offc"></scr' + 'ipt>'; if (!t.includes(m)) throw Error('The offline copy could not be made.'); return t.replace(m, () => m.replace('></', '>' + data + '</')); },
    /* Records inside an offline copy are taken over once; later openings continue with what this browser has kept. */
    async embedded() { const e = document.getElementById('offc'), t = e && e.textContent.trim(); if (!t) return; const at = JSON.parse(t).at; if (await idb('readonly', s => s.get('emb')) === at) return; await self.takeSetup(t); await idb('readwrite', s => s.put(at, 'emb')); },
    async openOffline(text) { let o; try { o = JSON.parse(text); } catch { o = {}; } if (!['anita-setup', 'anita-offline'].includes(o.app) || !o.box || o.box.v !== 2) throw Error('That is not an offline file from this app.'); try { return await unseal(o.box, key); } catch { throw Error('This file belongs to a different setup of the app, so it was not loaded.'); } },
    async setupFile() { await writeLocal(); return JSON.stringify({ app: 'anita-setup', box: JSON.parse(await idb('readonly', s => s.get('box'))) }); },
    save() { if (held) return; state('Saving…'); clearTimeout(tSave); tSave = setTimeout(self.flush, 250); clearTimeout(tSync); tSync = setTimeout(() => self.sync(), 2500); },
    async flush() { if (!key) return; try { await writeLocal(); state(dev.repo ? 'Saved here, sync waiting' : 'Saved on this device'); } catch (e) { state('Not saved on this device: ' + e.message, 1); } },
    retry() { self.flush().then(() => self.sync()); },
    async connect(repo, token) {
      const r = await fetch('https://api.github.com/repos/' + repo, { headers: { Authorization: 'Bearer ' + token } });
      if (!r.ok) throw Error(r.status === 404 ? 'Repository not found with this key.' : 'GitHub refused the key (' + r.status + ').');
      const j = await r.json(); if (!j.private) throw Error('That repository is public. Client records may only go to a private repository.');
      dev = { repo, token }; await writeLocal(); try { await self.sync(true); } catch (e) { dev = {}; await writeLocal(); throw e; }
    },
    /* Issue on the newest shared records, and keep the change only if GitHub accepts it. If another device saved
       in between, GitHub refuses, the change is undone here and made again on the newer records. */
    async alone(fn) {
      if (!dev.repo) { const out = fn(); await writeLocal(); return out; }
      for (let i = 0; syncing && i < 80; i++) await new Promise(r => setTimeout(r, 150));
      if (syncing) throw Error('The app is still syncing. Try again in a moment.');
      syncing = true; let undo = null;
      try {
        for (let n = 0; n < 6; n++) {
          const g = await api(); let sha;
          if (g.status === 200) { const j = await g.json(); sha = j.sha; const box = JSON.parse(j.content ? new TextDecoder().decode(unb64(j.content)) : await (await api({ headers: { Accept: 'application/vnd.github.raw+json' } })).text()); merge(await unseal(box, key)); }
          else if (g.status !== 404) throw Error('GitHub answered ' + g.status);
          undo = holdAll(); held = true; let out; try { out = fn(); } finally { held = false; }
          const p = await api({ method: 'PUT', body: JSON.stringify({ message: 'Issue invoice', content: b64(new TextEncoder().encode(JSON.stringify(await boxed()))), ...(sha ? { sha } : {}) }) });
          if (p.ok) { undo = null; await writeLocal(); state('Synced ' + hm()); return out; }
          undo(); undo = null; if (p.status !== 409 && p.status !== 422) throw Error('GitHub refused the save (' + p.status + ').');
        }
        throw Error('Other devices are saving at the same time. Try again in a moment.');
      } catch (e) { if (undo) undo(); throw e instanceof TypeError || !navigator.onLine ? Error('You need an internet connection to issue an invoice, so that its number stays unique.') : e; }
      finally { syncing = false; if (again) { again = false; self.sync(); } }
    },
    async disconnect() { dev = {}; await writeLocal(); state('Saved on this device'); },
    async sync(loud) {
      if (!dev.repo || !key) return; if (syncing) { again = true; return; } syncing = true;
      try {
        for (let n = 0; n < 4; n++) {
          const g = await api(); let sha;
          if (g.status === 200) {
            const j = await g.json(); sha = j.sha;
            const box = JSON.parse(j.content ? new TextDecoder().decode(unb64(j.content)) : await (await api({ headers: { Accept: 'application/vnd.github.raw+json' } })).text());
            let o; try { o = await unseal(box, box.v === 1 ? await deriveKey(self.legacy || '', unb64(box.salt)) : key); } catch { throw Error('The shared records belong to a different setup. Open the app on this device with a setup file from Den or Beunda.'); }
            if (merge(o)) onChange();
            const mine = box.v === 1 || KINDS.some(c => Object.values(S[c]).some(r => !(o[c] || {})[r.id] || o[c][r.id].u < r.u));
            await writeLocal(); if (!mine) { state('Synced ' + hm()); break; }
          } else if (g.status !== 404) throw Error(g.status === 401 ? 'GitHub access key expired or refused' : 'GitHub answered ' + g.status);
          const p = await api({ method: 'PUT', body: JSON.stringify({ message: 'Update bookings', content: b64(new TextEncoder().encode(JSON.stringify(await boxed()))), ...(sha ? { sha } : {}) }) });
          if (p.ok) { state('Synced ' + hm()); break; }
          if (p.status !== 409 && p.status !== 422) throw Error('GitHub refused the save (' + p.status + '). The key needs Contents: read and write.');
          if (n === 3) throw Error('Sync is busy, will try again');
        }
      } catch (e) { state(navigator.onLine ? 'Saved here, not synced: ' + e.message : 'Offline – saved on this device', navigator.onLine); if (loud) { syncing = false; throw e; } }
      syncing = false; if (again) { again = false; self.sync(); }
    }
  };
  return self;
}

/* ---------- files out ---------- */
async function saveFile(name, data, type) {
  name = name.replace(/[^\p{L}\p{N} ._()-]/gu, '').replace(/ +/g, ' ');
  if (HOST === 'claude') {
    const d = await window.claude.use('downloads'); if (!d) return toast('Downloads are not available in this view.', 1);
    try { await d.save({ filename: name, data: new Blob([data], { type }) }); toast(name + ' saved'); } catch (e) { if (e.code !== 'declined') toast('Download failed: ' + e.message, 1); }
  } else { const a = document.createElement('a'); a.href = URL.createObjectURL(new Blob([data], { type })); a.download = name; a.click(); setTimeout(() => URL.revokeObjectURL(a.href), 60000); toast(name + ' downloaded'); }
}
const libs = {};
const lib = f => libs[f] = libs[f] || new Promise((ok, no) => { const inl = document.getElementById('lib-' + f); if (inl) { const s = document.createElement('script'); s.textContent = inl.textContent; document.head.append(s); return ok(); } const s = document.createElement('script'); s.src = 'vendor/' + f; s.onload = ok; s.onerror = () => { delete libs[f]; no(Error('Could not load ' + f)); }; document.head.append(s); });
