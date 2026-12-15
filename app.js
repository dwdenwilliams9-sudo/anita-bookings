/* Screens */
'use strict';
const V = { tab: 'cal', cal: innerWidth < 700 ? 'day' : 'week', d: today(), q: '', from: '', to: '', st: 'all', sel: new Set(), pg: 0, cq: '', cpg: 0, iv: null, draft: null, sn: '', sf: '', sto: today(), so: false, sdt: true, imp: null, ph: '', cs: '', pf: today().slice(0, 8) + '01', pt: iso(new Date(+today().slice(0, 4), +today().slice(5, 7), 0)), pp: null, ad: today(), agq: '', mail: false, md: iso(new Date(+today().slice(0, 4), +today().slice(5, 7), 0)), mo: null, ty: '', sty: '', agt: '', lt: 'V', next: null, agk: 'n', agd: 1, agf: '', agr: '' };
try { Object.assign(V, JSON.parse(localStorage.getItem('ab-view') || '{}')); } catch { }
const remember = () => { try { localStorage.setItem('ab-view', JSON.stringify({ cal: V.cal })); } catch { } };
const TABS = [['cal', 'Calendar'], ['tx', 'Transactions'], ['inv', 'Invoices'], ['stm', 'Statements'], ['age', 'Age analysis'], ['phy', 'Physio summary'], ['cli', 'Clients'], ['rate', 'Rates & setup'], ['data', 'Data Input'], ['usr', 'Users'], ['aud', 'Audit trail']], ADMIN_TABS = ['phy', 'rate', 'data', 'usr', 'aud'];
const tabs = () => TABS.filter(([k]) => isAdmin() || !ADMIN_TABS.includes(k));
/* Actions only administrators may take. */
const ADMIN = ['mlopen', 'mlsave', 'mlsend', 'pxl', 'phopen', 'commdlg', 'commsave', 'blk', 'blkedit', 'blksave', 'blkdel', 'bdel', 'cdel', 'ivvoid', 'xl', 'bk', 'svcsave', 'svcadd', 'svcdel', 'setsave', 'letsave', 'numsave', 'syncon', 'syncoff', 'syncnow', 'uadd', 'uaddok', 'ucode', 'urole', 'uoff', 'uon'];
const H0 = 6, H1 = 21, PX = 52, HUE = ['#2f55d4', '#b3261e', '#0f766e', '#8a4b08', '#7a2e8e', '#3f6212', '#9d174d', '#155e75'];
const hue = p => { const i = physios().indexOf(p); return i < 0 ? '#4b5563' : HUE[i % HUE.length]; };
let tT; function toast(t, bad) { const e = $('#toast'); e.textContent = t; e.className = 'on' + (bad ? ' bad' : ''); clearTimeout(tT); tT = setTimeout(() => e.className = '', bad ? 7000 : 3500); }
function syncLabel() { const e = $('#sync'); if (e) { e.textContent = store.msg; e.className = store.bad ? 'bad' : ''; } }
const opt = (v, l, s) => `<option value="${esc(v)}"${v === s ? ' selected' : ''}>${esc(l)}</option>`;
const pill = b => `<span class="pill ${status(b)}">${STN[status(b)]}</span>`;

function render() {
  if (!U) return; if (!tabs().some(([k]) => k === V.tab)) V.tab = 'cal'; $$('[data-admin]').forEach(e => e.hidden = !isAdmin()); $('#me').textContent = U.n;
  const a = document.activeElement, f = a && a.id && $('#main').contains(a) ? [a.id, a.selectionStart] : null, sy = $('.grid') ? $('.grid').scrollTop : null;
  $('#tabs').innerHTML = tabs().map(([k, n]) => `<button data-a="tab" data-v="${k}"${V.tab === k ? ' aria-current="page"' : ''}>${n}</button>`).join('');
  $('#main').innerHTML = tools() + { cal, tx, inv, stm, age, phy, cli, rate, data, usr, aud }[V.tab]();
  const g = $('.grid'); if (g) g.scrollTop = sy ?? ($('.nt .ev') ? 0 : (8 - H0) * PX - 14);
  if (f) { const e = document.getElementById(f[0]); if (e) { e.focus({ preventScroll: true }); try { e.setSelectionRange(f[1], f[1]); } catch { } } }
  $$('[data-combo]', $('#main')).forEach(combo);
}

/* Print and Excel buttons on every page. An open invoice or statement has its own, in its own layout; a draft invoice has none until it is issued. */
const tools = () => V.tab === 'inv' && (V.draft || V.iv) || V.tab === 'stm' && V.sn ? '' : `<div class="row tools"><button data-a="pprint">${HOST === 'github' ? 'Print page' : 'Print page (PDF)'}</button>${isAdmin() ? '<button data-a="pxl">Download to Excel</button>' : ''}</div>`;

/* ---------- calendar ---------- */
/* The bookings of the day, week or month on screen as a list, for printing and Excel. */
function calList() {
  const mon = addD(V.d, -((toD(V.d).getDay() + 6) % 7)), m1 = V.d.slice(0, 8) + '01', a = V.cal === 'day' ? V.d : V.cal === 'week' ? mon : m1, z = V.cal === 'day' ? V.d : V.cal === 'week' ? addD(mon, 6) : iso(new Date(+V.d.slice(0, 4), +V.d.slice(5, 7), 0)), rows = [];
  bookings().filter(b => !b.f && b.d >= a && b.d <= z && (!V.ph || b.py === V.ph)).forEach(b => rows.push([b.d + (b.t || '00:00') + '1', `<tr><td>${DN[toD(b.d).getDay()]} ${fd(b.d)}<td>${b.t ? b.t + (b.e ? '–' + b.e : '') : ''}<td>${esc(b.cl)}<td>${esc(b.py)}<td>${esc(desc(b))}<td class="n">${money(due(b))}<td>${STN[status(b)]}</tr>`]));
  for (let d = a; d <= z; d = addD(d, 1)) blocks().filter(({ v }) => blockOn(v, d) && (!V.ph || !v.py || v.py === V.ph)).forEach(({ v }) => rows.push([d + (v.ad ? '00:00' : v.t) + '0', `<tr><td>${DN[toD(d).getDay()]} ${fd(d)}<td>${v.ad ? 'All day' : v.t + '–' + v.e}<td>Blocked time<td>${esc(v.py || 'All physios')}<td>${esc(v.n || '')}<td class="n"><td>Blocked</tr>`]));
  const l = bookings().filter(b => !b.f && b.d >= a && b.d <= z && (!V.ph || b.py === V.ph));
  return `<h1>Calendar ${a === z ? fd(a) : fd(a) + ' to ' + fd(z)}</h1><table><thead><tr><th>Date<th>Time<th>Client<th>Physio<th>Services<th class="n">To pay<th>Status</tr></thead><tbody>${rows.sort((x, y) => x[0] < y[0] ? -1 : 1).map(r => r[1]).join('')}${rows.length ? `<tr class="tot"><td>Total<td><td><td><td><td class="n">${money(l.reduce((t, b) => t + due(b), 0))}<td></tr>` : '<tr><td>No bookings<td><td><td><td><td class="n"><td></tr>'}</tbody></table>`;
}
const bar = b => `<button class="ev ${b.st === 'x' ? 'off' : ''}" data-a="edit" data-v="${b.id}" style="--h:${hue(b.py)}`;
function dayCol(d, list, col) {
  const ts = list.filter(b => b.t).map(b => { const s = t2m(b.t); return { b, s, e: Math.max(s + 20, b.e ? t2m(b.e) : s + 45) }; }).sort((a, b) => a.s - b.s);
  let grp = [], end = 0; const close = () => { const n = Math.max(0, ...grp.map(x => x.c)) + 1; grp.forEach(x => x.n = n); grp = []; };
  ts.forEach(x => { if (x.s >= end) close(); const used = grp.filter(y => y.e > x.s).map(y => y.c); x.c = 0; while (used.includes(x.c)) x.c++; grp.push(x); end = Math.max(end, x.e); }); close();
  const kind = dayKind(d), now = new Date(), nm = now.getHours() * 60 + now.getMinutes();
  const bl = blocks().filter(({ v }) => blockOn(v, d) && (col === undefined ? !V.ph || !v.py || v.py === V.ph : col && (!v.py || v.py === col)));
  const shade = bl.map(({ id, v }, i) => { const s = v.ad ? H0 * 60 : Math.max(t2m(v.t), H0 * 60), e = v.ad ? H1 * 60 : Math.min(t2m(v.e), H1 * 60), w = 100 / bl.length; return e <= s ? '' : `<div class="blk" style="top:${(s / 60 - H0) * PX}px;height:${(e - s) / 60 * PX}px;left:${i * w}%;width:${w}%"><button ${isAdmin() ? `data-a="blkedit" data-v="${id}"` : 'data-a="blkinfo" data-v="' + id + '"'}>${esc(`${v.py || 'All physios'}: ${v.n || 'blocked'}`)}</button></div>`; }).join('');
  return `<div class="col ${kind}" data-a="slot" data-v="${d}" data-p="${esc(col || '')}" style="height:${(H1 - H0) * PX}px">${kind === 'normal' ? `<i class="wk" style="top:${(8 - H0) * PX}px;height:${9 * PX}px"></i>` : ''}${d === today() && nm > H0 * 60 && nm < H1 * 60 ? `<i class="now" style="top:${(nm / 60 - H0) * PX}px"></i>` : ''}${shade}${ts.map(x => {
    const top = Math.max(0, (x.s / 60 - H0) * PX), h = Math.max(22, (Math.min(x.e, H1 * 60) - x.s) / 60 * PX - 2);
    return bar(x.b) + `;top:${top}px;height:${h}px;left:${x.c / x.n * 100}%;width:calc(${100 / x.n}% - 3px)"><b>${esc(x.b.cl)}</b><span>${x.b.t} ${esc(x.b.py || 'No physio')}</span><span>${esc(desc(x.b))}</span><em>${x.b.st === 'x' ? 'Cancelled' : money(due(x.b)) + ' · ' + STN[status(x.b)]}</em></button>`;
  }).join('')}</div>`;
}
/* Name search on the calendar: every booking from 12 months ago onwards. All words typed must be in the client's name, in any order. */
const yearAgo = () => { const t = today(), y = +t.slice(0, 4) - 1; return y + (t.slice(5) === '02-29' ? '-02-28' : t.slice(4)); };
function findNames() {
  const w = fold(V.cs).split(' ').filter(Boolean), from = yearAgo(), t = today(), l = bookings().filter(b => !b.f && (!V.ph || b.py === V.ph) && (V.csn === V.cs ? b.cl === V.cs : (f => w.every(x => f.includes(x)))(fold(b.cl))));
  const k = b => b.d + (b.t || '99'), up = l.filter(b => b.d >= t).sort((a, b) => k(a) < k(b) ? -1 : 1), past = l.filter(b => b.d < t && b.d >= from).sort((a, b) => k(a) < k(b) ? 1 : -1);
  const names = {}; [...up, ...past].forEach(b => names[b.cl] = (names[b.cl] || 0) + 1); const nm = Object.entries(names).sort((a, b) => b[1] - a[1] || a[0].localeCompare(b[0])), old = l.length - up.length - past.length, MAX = V.full ? 1e9 : 300;
  const tbl = (h, x, none) => { const c = x.filter(b => b.st === 'x').length; return `<h2>${h}: ${x.length - c}${c ? ` <small>and ${c} cancelled</small>` : ''}</h2>${x.length ? `<div class="scroll"><table class="tbl stack"><thead><tr><th>Date<th>Time<th>Client<th>Physio<th>Services<th class="n">To pay<th>Status</tr></thead><tbody>${x.slice(0, MAX).map(b => `<tr><td><button class="lnk" data-a="day" data-v="${b.d}" title="Show this day on the calendar">${DN[toD(b.d).getDay()]} ${fd(b.d)}</button><td>${b.t ? b.t + (b.e ? '–' + b.e : '') : ''}<td><button class="lnk" data-a="edit" data-v="${b.id}" title="Open booking">${esc(b.cl)}</button><td>${esc(b.py)}<td>${esc(desc(b))}<td class="n">${money(due(b))}<td>${pill(b)}</tr>`).join('')}</tbody></table></div>${x.length > MAX ? `<p class="sub">The first ${MAX} are shown. Type more of the name to narrow the list.</p>` : ''}` : `<p class="sub">${none}</p>`}`; };
  const none = !up.length && !past.length;
  return `${nm.length > 1 ? `<div class="row names"><span>${nm.length} names match:</span>${nm.slice(0, 12).map(([n, c]) => `<button class="quiet" data-a="cname" data-v="${esc(n)}">${esc(n)} (${c})</button>`).join('')}</div>` : ''}
  ${none ? `<p class="empty">No bookings from ${fd(from)} onwards for “${esc(V.cs.trim())}”${V.ph ? ' with ' + esc(V.ph) : ''}. Check the spelling, or type only part of the name.</p>` : tbl('Upcoming bookings', up, 'None booked from today onwards.') + tbl('Past 12 months', past, `None since ${fd(from)}.`)}
  ${old ? `<p class="sub">${old} older ${old === 1 ? 'booking is' : 'bookings are'} on the Transactions tab.</p>` : ''}`;
}
function cal() {
  const box = `<input type="search" id="cse" placeholder="Search a name" value="${esc(V.cs)}" aria-label="Search bookings by name" autocomplete="off">`, phs = `<select id="calph" aria-label="Physio">${opt('', 'All physios', V.ph)}${physios().map(p => opt(p, p, V.ph)).join('')}</select>`;
  if (fold(V.cs).length > 1) return `<div class="bar"><h1>Bookings by name</h1><div class="row">${box}${phs}<button data-a="csx">Back to calendar</button></div></div>${findNames()}`;
  const all = bookings().filter(b => !b.f && (!V.ph || b.py === V.ph)), by = {}; all.forEach(b => (by[b.d] = by[b.d] || []).push(b));
  const mon = addD(V.d, -((toD(V.d).getDay() + 6) % 7)), days = V.cal === 'day' ? [V.d] : Array.from({ length: 7 }, (_, i) => addD(mon, i));
  const title = V.cal === 'day' ? DN[toD(V.d).getDay()] + ' ' + fd(V.d) : V.cal === 'week' ? +days[0].slice(8) + ' ' + MN[+days[0].slice(5, 7) - 1] + ' – ' + fd(days[6]) : toD(V.d).toLocaleString('en-ZA', { month: 'long', year: 'numeric' });
  const dh = d => `<div class="dh ${d === today() ? 'td' : ''}"><button data-a="day" data-v="${d}">${DN[toD(d).getDay()]} <b>${+d.slice(8)}</b></button>${holiday(d) ? `<small>${esc(holiday(d))}</small>` : ''}</div>`;
  const nt = (d, p) => { const l = (by[d] || []).filter(b => !b.t && (p == null || (b.py || '') === p)); return `<div class="nt">${l.slice(0, V.cal === 'day' ? 60 : 3).map(b => bar(b) + `"><b>${esc(b.cl)}</b></button>`).join('')}${V.cal !== 'day' && l.length > 3 ? `<button class="more" data-a="day" data-v="${d}">${l.length - 3} more</button>` : ''}</div>`; };
  const hrs = `<div class="hrs">${Array.from({ length: H1 - H0 }, (_, i) => `<span style="height:${PX}px">${pad(H0 + i)}:00</span>`).join('')}</div>`;
  let body;
  if (V.cal === 'month') {
    const s = V.d.slice(0, 8) + '01', st = addD(s, -((toD(s).getDay() + 6) % 7)), n = Math.ceil(((toD(s).getDay() + 6) % 7 + new Date(+s.slice(0, 4), +s.slice(5, 7), 0).getDate()) / 7) * 7;
    body = `<div class="month">${['Mon', 'Tue', 'Wed', 'Thu', 'Fri', 'Sat', 'Sun'].map(x => `<div class="mh">${x}</div>`).join('')}${Array.from({ length: n }, (_, i) => addD(st, i)).map(d => { const l = (by[d] || []).sort((a, b) => (a.t || '').localeCompare(b.t || '')); return `<button class="md ${d.slice(0, 7) !== V.d.slice(0, 7) ? 'dim' : ''} ${d === today() ? 'td' : ''} ${dayKind(d)}" data-a="day" data-v="${d}"><b>${+d.slice(8)}</b>${holiday(d) ? `<small>${esc(holiday(d))}</small>` : ''}${l.length ? `<strong>${l.length} ${l.length === 1 ? 'session' : 'sessions'}</strong>` : ''}${blocks().some(({ v }) => blockOn(v, d) && (!V.ph || !v.py || v.py === V.ph)) ? '<em class="bm">Blocked time</em>' : ''}${l.slice(0, 3).map(b => `<span style="--h:${hue(b.py)}">${b.t ? b.t + ' ' : ''}${esc(b.cl)}</span>`).join('')}</button>`; }).join('')}</div>`;
  } else {
    const cols = V.cal === 'day' && innerWidth > 700 && !V.ph ? [...physios(), ''] : null, n = cols ? cols.length : days.length;
    body = `<div class="grid" style="--n:${n}"><div class="gh"><div></div>${cols ? cols.map(p => `<div class="dh"><b style="color:${hue(p)}">${esc(p || 'No physio / recovery')}</b></div>`).join('') : days.map(dh).join('')}</div>
    <div class="gh ntr"><div>No time</div>${cols ? cols.map(p => nt(V.d, p)).join('') : days.map(d => nt(d)).join('')}</div>
    <div class="gb">${hrs}${cols ? cols.map(p => dayCol(V.d, (by[V.d] || []).filter(b => (physios().includes(b.py) ? b.py : '') === p), p)).join('') : days.map(d => dayCol(d, by[d] || [])).join('')}</div></div>`;
  }
  const t = days.flatMap(d => by[d] || []).filter(b => b.st !== 'x');
  return `<div class="bar"><h1>${title}</h1><div class="seg">${['day', 'week', 'month'].map(k => `<button data-a="view" data-v="${k}" aria-pressed="${V.cal === k}">${k[0].toUpperCase() + k.slice(1)}</button>`).join('')}</div>
  <div class="row"><button data-a="nav" data-v="-1" aria-label="Previous">‹</button><button data-a="nav" data-v="0">Today</button><button data-a="nav" data-v="1" aria-label="Next">›</button><input type="date" id="cald" value="${V.d}" aria-label="Go to date">${phs}${box}${isAdmin() ? '<button data-a="blk">Block time</button>' : ''}</div></div>
  ${clashBar()}${V.cal === 'day' && holiday(V.d) ? `<p class="note">${esc(holiday(V.d))}: the after-hours rate applies to foreign athletes only.</p>` : ''}${body}
  ${V.cal !== 'month' ? `<p class="sum">${t.length} ${t.length === 1 ? 'session' : 'sessions'} · to pay ${money(t.reduce((a, b) => a + due(b), 0))} · outstanding ${money(t.reduce((a, b) => a + out(b), 0))}. Tap an open slot to book.</p>` : ''}`;
}

/* ---------- transactions ---------- */
function txList() {
  const q = key(V.q), f = V.st;
  return bookings().filter(b => (!V.ty || typeOf(b) === V.ty) && (!q || key([b.cl, invNo(b), b.rn, b.py, b.cc, (clientBy2[key(b.cl)] || {}).g].join(' ')).includes(q)) && (!V.from || b.d >= V.from) && (!V.to || b.d <= V.to) && (!V.mth || (V.mth === 'none' ? num(b.pd) && !b.m : b.m === V.mth && num(b.pd))) &&
    (f === 'all' || (f === 'owing' ? out(b) > .005 : f === 'uninv' ? toInvoice(b) : CHECKS[f] ? CHECKS[f][1](b) : status(b) === f))).sort((a, b) => b.d < a.d ? -1 : b.d > a.d ? 1 : (b.t || '').localeCompare(a.t || ''));
}
let clientBy2 = {}; const indexC = () => { clientBy2 = {}; live('c').forEach(c => clientBy2[key(c.n)] = c); };
const tySel = (id, v) => `<select id="${id}" aria-label="Client type">${opt('', 'All client types', v)}${opt('A', TYN.A, v)}${opt('V', TYN.V, v)}</select>`, tySh = t => t === 'A' ? 'Anita' : 'Vital';
function tx() {
  indexC(); const l = txList(), by = METHODS.map(m => [m, l.reduce((t, b) => t + (b.m === m && b.st !== 'x' ? num(b.pd) : 0), 0)]).filter(x => x[1]), T = l.reduce((t, b) => [t[0] + due(b), t[1] + (b.st === 'x' ? 0 : num(b.pd)), t[2] + out(b)], [0, 0, 0]), n = V.full ? 1e9 : 60, pages = Math.max(1, Math.ceil(l.length / n)); V.pg = Math.min(V.pg, pages - 1);
  const sel = l.filter(b => V.sel.has(b.id));
  return `<div class="bar"><h1>Transactions</h1><dl class="fig"><div><dt>To pay</dt><dd>${money(T[0])}</dd></div><div><dt>Paid</dt><dd>${money(T[1])}</dd></div><div><dt>Outstanding</dt><dd class="hot">${money(T[2])}</dd></div></dl></div>
  <div class="row filt"><input type="search" id="txq" placeholder="Search client, invoice or receipt" value="${esc(V.q)}" aria-label="Search"><label>From <input type="date" id="txf" value="${V.from}"></label><label>To <input type="date" id="txt" value="${V.to}"></label>
  ${tySel('txy', V.ty)}<select id="txm" aria-label="Paid by">${opt('', 'Paid by: any', V.mth || '')}${METHODS.map(m => opt(m, 'Paid by ' + m, V.mth)).join('')}${opt('none', 'Paid, method not recorded', V.mth)}</select><select id="txs" aria-label="Status">${[['all', 'All statuses'], ['owing', 'Any amount owing'], ['unpaid', 'Not paid'], ['part', 'Part paid'], ['paid', 'Paid'], ['uninv', 'Not invoiced yet'], ['cancelled', 'Cancelled'], ...Object.entries(CHECKS).map(([k, c]) => [k, 'Check: ' + c[0]])].map(([k, t]) => opt(k, t, V.st)).join('')}</select>
  ${isAdmin() ? '<button data-a="xl" data-v="filtered">Download in DATA sheet format</button>' : ''}</div>
  <div class="row act ${sel.length ? 'on' : ''}"><label class="ck"><input type="checkbox" id="txall" ${l.length && sel.length === l.length ? 'checked' : ''}> Select all ${l.length}</label>${sel.length ? `<b>${sel.length} selected, ${money(sel.reduce((t, b) => t + out(b), 0))} outstanding</b><button class="pri" data-a="paysel">Mark as paid</button><button data-a="unpaysel">Mark as not paid</button><button data-a="invsel">Create invoice</button><select id="asg" aria-label="Assign physio"><option value="">Assign physio…</option>${physios().map(p => opt(p, p)).join('')}</select>` : '<span>Select transactions to mark them paid or invoice them together.</span>'}</div>
  ${by.length ? `<p class="sum">Paid by: ${by.map(([m, a]) => `${m} <b>${money(a)}</b>`).join(' · ')}</p>` : ''}
  ${l.length ? `<div class="scroll"><table class="tbl stack"><thead><tr><th><th>Date<th>Client<th>Type<th>Physio<th>Services<th>Invoice<th>Receipt<th class="n">To pay<th class="n">Paid<th class="n">Outstanding<th>Status<th></tr></thead><tbody>${l.slice(V.pg * n, V.pg * n + n).map(b => `<tr class="${V.sel.has(b.id) ? 'sel' : ''}"><td><input type="checkbox" data-sel="${b.id}" ${V.sel.has(b.id) ? 'checked' : ''} aria-label="Select ${esc(b.cl)}"><td>${fd(b.d)}${b.t ? ' ' + b.t : ''}<td><button class="lnk" data-a="edit" data-v="${b.id}">${esc(b.cl)}</button><td>${tySh(typeOf(b))}<td>${esc(b.py)}<td>${esc(desc(b))}${V.st === 'xo' ? `<br><small>Workbook row ${b.row} shows ${money(out(b) + b.xo)} outstanding</small>` : ''}<td>${invCell(b)}<td>${esc([b.m, b.rn, b.rd && fd(b.rd)].filter(Boolean).join(' · '))}<td class="n">${b.pay == null ? '–' : money(due(b))}<td class="n">${money(num(b.pd))}<td class="n">${money(out(b))}<td>${pill(b)}<td>${b.st === 'x' ? '' : out(b) > .005 ? `<button data-a="pay" data-v="${b.id}">Mark paid</button>` : num(b.pd) ? `<button class="quiet" data-a="unpay" data-v="${b.id}">Not paid</button>` : ''}</tr>`).join('')}</tbody></table></div>
  <div class="row pg"><button data-a="pg" data-v="-1" ${V.pg ? '' : 'disabled'}>Newer</button><span>Page ${V.pg + 1} of ${pages}</span><button data-a="pg" data-v="1" ${V.pg < pages - 1 ? '' : 'disabled'}>Older</button></div>` : '<p class="empty">No transactions match. Clear a filter, or book a session on the calendar.</p>'}`;
}

/* ---------- physio summary ---------- */
const PHYS = ['FN', 'FA', 'TC', 'EC', 'TS'], NOPY = 'No physio / recovery', pyOf = b => b.py || NOPY;
const phyPer = () => V.pf || V.pt ? `${V.pf ? dmy(V.pf) : 'Start'} to ${V.pt ? dmy(V.pt) : 'latest'}` : 'All dates';
const phyQ = b => b.l.reduce((t, l) => t + (PHYS.includes(l.c) ? l.q : 0), 0), othQ = b => b.l.reduce((t, l) => t + (PHYS.includes(l.c) ? 0 : l.q), 0);
const phyAll = () => bookings().filter(b => b.st !== 'x' && !b.f && (!V.pf || b.d >= V.pf) && (!V.pt || b.d <= V.pt));
const phySum = l => ({ n: l.length, c: new Set(l.map(b => key(b.cl))).size, q: l.reduce((t, b) => t + phyQ(b), 0), o: l.reduce((t, b) => t + othQ(b), 0), com: r2([...new Set(l.map(b => b.py))].reduce((t, p) => t + r2(l.filter(b => b.py === p).reduce((x, b) => x + comm(b), 0)), 0)), ex: r2(l.reduce((t, b) => t + exVat(b), 0)), pay: r2(l.reduce((t, b) => t + due(b), 0)), pd: r2(l.reduce((t, b) => t + num(b.pd), 0)), out: r2(l.reduce((t, b) => t + out(b), 0)) });
function phy() {
  const all = phyAll(), filt = `<div class="row filt"><label>From <input type="date" id="phf" value="${V.pf}"></label><label>To <input type="date" id="phz" value="${V.pt}"></label>${[['m', 'This month'], ['l', 'Last month'], ['y', 'This year'], ['a', 'All dates']].map(([k, n]) => `<button data-a="phper" data-v="${k}">${n}</button>`).join('')}</div>`;
  if (V.pp) {
    const { p, f } = V.pp, one = p !== '*', l = all.filter(b => (!one || pyOf(b) === p) && (f === 'pd' ? num(b.pd) : f === 'out' ? Math.abs(out(b)) > .005 : f === 'q' ? phyQ(b) : f === 'o' ? othQ(b) : true)), T = phySum(l), rank = b => b.py ? (physios().indexOf(b.py) + 1 || 900) : 999;
    l.sort((a, b) => (V.pp.sort ? rank(a) - rank(b) || pyOf(a).localeCompare(pyOf(b)) : 0) || (a.d + (a.t || '99') < b.d + (b.t || '99') ? -1 : 1));
    const what = { pd: ', paid only', out: ', outstanding only', q: ', physio sessions only', o: ', other services only' }[f] || '', k = (b, x) => `<button class="lnk" data-a="sdet" data-v="${b.id}" title="See what makes up this amount">${money(x)}</button>`;
    return `<div class="bar"><h1>${esc(one ? p : 'All physios')}: sessions${what}</h1><button data-a="phback">‹ Back to summary</button></div>${filt}<p class="sum">${phyPer()}: ${T.n} ${T.n === 1 ? 'booking' : 'bookings'} for ${T.c} ${T.c === 1 ? 'client' : 'clients'}.${f !== 'all' ? ` <button class="lnk" data-a="phopen" data-v="${esc(p)}" data-q="all">Show all</button>` : ''}</p>
    ${l.length ? `<div class="scroll"><table class="tbl stack"><thead><tr><th>Date<th>Time<th>Client${one ? '' : '<th>Physio'}<th>Services<th class="n">Physio sessions<th class="n">Other services<th class="n">To pay<th class="n">Paid<th class="n">Outstanding<th class="n">Billed excl VAT<th class="n">Commission %<th class="n">Commission<th>Status</tr></thead><tbody>${l.map(b => `<tr><td>${fd(b.d)}<td>${b.t ? b.t + (b.e ? '–' + b.e : '') : ''}<td><button class="lnk" data-a="edit" data-v="${b.id}" title="Open booking">${esc(b.cl)}</button>${one ? '' : `<td>${esc(pyOf(b))}`}<td>${esc(desc(b))}<td class="n">${phyQ(b)}<td class="n">${othQ(b)}<td class="n">${k(b, due(b))}<td class="n">${k(b, num(b.pd))}<td class="n">${k(b, out(b))}<td class="n" data-x="${exVat(b)}">${money(exVat(b))}<td class="n">${b.py ? commPct(b.py, b.d) + '%' : ''}<td class="n" data-x="${comm(b)}">${b.py ? money(comm(b)) : ''}<td>${pill(b)}</tr>`).join('')}<tr class="tot"><td>Total<td><td>${one ? '' : '<td>'}<td><td class="n">${T.q}<td class="n">${T.o}<td class="n">${money(T.pay)}<td class="n">${money(T.pd)}<td class="n">${money(T.out)}<td class="n">${money(T.ex)}<td><td class="n">${money(T.com)}<td></tr></tbody></table></div>` : '<p class="empty">No sessions for this choice. Change the dates.</p>'}`;
  }
  const names = [...new Set([...physios(), ...all.map(b => b.py).filter(Boolean)])]; if (all.some(b => !b.py)) names.push(NOPY);
  const pct = n => { const s = new Set(all.filter(b => b.py === n).map(b => commPct(n, b.d))); return s.size > 1 ? 'Changed in period' : (s.size ? [...s][0] : commPct(n, V.pt || today())) + '%'; };
  const row = (n, T, v, tot) => { const k = (x, q) => T.n ? `<button class="lnk" data-a="phopen" data-v="${esc(v)}" data-q="${q}">${x}</button>` : x; return `<tr${tot ? ' class="tot"' : ''}><td>${k(esc(n), 'all')}<td class="n">${k(T.n, 'all')}<td class="n">${k(T.c, 'all')}<td class="n">${k(T.q, 'q')}<td class="n">${k(T.o, 'o')}<td class="n">${k(money(T.pay), 'all')}<td class="n">${k(money(T.pd), 'pd')}<td class="n">${k(money(T.out), 'out')}<td class="n">${k(money(T.ex), 'all')}<td class="n">${tot || v === NOPY ? '' : pct(n)}<td class="n">${v === NOPY ? '' : k(money(T.com), 'all')}</tr>`; };
  const fee = bookings().filter(b => b.f && b.st !== 'x' && (!V.pf || b.d >= V.pf) && (!V.pt || b.d <= V.pt)).reduce((t, b) => t + due(b), 0);
  return `<div class="bar"><h1>Physio summary</h1><button data-a="commdlg">Set commission</button></div>${filt}${Object.keys(commCfg().r).length ? '' : '<p class="note">No commission percentages are set yet. Select Set commission to enter them.</p>'}<p class="lead">Click a physio or any figure to see the sessions behind it. A double session counts as 2. Cancelled bookings are left out. Commission is the percentage for the month of each session, on the total billed excluding VAT and after any cash discount, whether or not it has been paid.</p>
  <div class="scroll"><table class="tbl stack"><thead><tr><th>Physio<th class="n">Bookings<th class="n">Clients<th class="n">Physio sessions<th class="n">Other services<th class="n">To pay<th class="n">Paid<th class="n">Outstanding<th class="n">Billed excl VAT<th class="n">Commission %<th class="n">Commission</tr></thead><tbody>${names.map(n => row(n, phySum(all.filter(b => pyOf(b) === n)), n)).join('')}${row('Total', phySum(all), '*', 1)}</tbody></table></div>${fee ? `<p class="sub">International transfer fees of ${money(fee)} are not sessions and are not included.</p>` : ''}`;
}

/* ---------- invoices ---------- */
/* In a list: open the invoice of a booking, or make one if it has none. */
const invCell = b => { const v = invOf(b); return v ? `<button class="lnk" data-a="iv" data-v="${v.id}" title="Open invoice">${esc(v.no)}</button>` : docNo(b) ? `<span title="Invoiced in the original workbook">${esc(docNo(b))}</span>` : b.st !== 'x' && due(b) > 0 ? `<button class="quiet" data-a="gen" data-v="${b.id}">Generate invoice</button>` : ''; };
function inv() {
  if (V.draft) return draftView();
  if (V.iv && S.i[V.iv] && !S.i[V.iv].x) {
    const v = S.i[V.iv], o = invOut(v);
    return `${V.next ? `<div class="note row"><span>${V.next.ids.length} ${V.next.ids.length === 1 ? 'booking' : 'bookings'} of ${esc(V.next.bt)} still ${V.next.ids.length === 1 ? 'needs' : 'need'} the other invoice.</span><button class="pri" data-a="nextinv">Make the ${TYN[V.next.ty]} invoice</button></div>` : ''}<div class="row act on"><button data-a="ivback">‹ All invoices</button>${HOST === 'github' ? '<button class="pri" data-a="ivprint">Print</button>' : ''}<button data-a="ivpdf">Download PDF</button><button data-a="ivxl">Download Excel</button>${v.st === 'x' ? '' : o > .005 ? `<button data-a="ivpay">Mark as paid</button>` : `<button data-a="ivunpay">Mark as not paid</button>`}${v.st === 'x' || !isAdmin() ? '' : '<button class="dan" data-a="ivvoid">Cancel invoice</button>'}<b>${v.st === 'x' ? 'Cancelled' : o > .005 ? money(o) + ' outstanding' : 'Paid'}</b></div>${invoiceHTML(v)}`;
  }
  const l = live('i').sort((a, b) => a.d !== b.d ? (a.d < b.d ? 1 : -1) : invKey(a.no) < invKey(b.no) ? 1 : -1), un = bookings().filter(toInvoice);
  return `<div class="bar"><h1>Invoices</h1><dl class="fig"><div><dt>Sessions not invoiced</dt><dd>${un.length}</dd></div><div><dt>Value</dt><dd>${money(un.reduce((t, b) => t + due(b), 0))}</dd></div></dl></div>
  <div class="row"><button class="pri" data-a="newinv">New invoice</button></div>
  ${l.length ? `<div class="scroll"><table class="tbl stack"><thead><tr><th>Invoice<th>Type<th>Date<th>Invoiced to<th>VAT<th class="n">Excl VAT<th class="n">VAT<th class="n">Incl VAT<th>Status</tr></thead><tbody>${l.map(v => { const t = invTotals(v), o = invOut(v); return `<tr><td><button class="lnk" data-a="iv" data-v="${v.id}">${esc(v.no)}</button><td>${tySh(v.ty || 'V')}<td>${fd(v.d)}<td>${esc(v.bt)}<td>${v.vt === 'S' ? 'Standard ' + v.vr + '%' : v.vt === 'N' ? 'Not applicable' : 'Zero rated'}<td class="n">${money(t.ex)}<td class="n">${money(t.vat)}<td class="n">${money(t.inc)}<td><span class="pill ${v.st === 'x' ? 'cancelled' : o > .005 ? 'unpaid' : 'paid'}">${v.st === 'x' ? 'Cancelled' : o > .005 ? money(o) + ' due' : 'Paid'}</span></tr>`; }).join('')}</tbody></table></div>` : '<p class="empty">No invoices issued in the app yet. Start one here, or select sessions under Transactions and choose Create invoice. Invoice numbers already in the workbook stay on their transactions.</p>'}`;
}
/* Older bookings with both kinds of service are split before they are invoiced. Returns the ids to invoice. */
function splitOld(ids) { const out_ = []; ids.forEach(i => { const b = S.b[i], p = b && toInvoice(b) && !b.ty ? splitB(b) : [b]; if (p.length > 1) put('b', p, 0); p.forEach(x => x && out_.push(x.id)); }); return out_; }
function newDraft(name, ids) {
  if (ids) ids = splitOld(ids); V.next = null;
  V.draft = { bt: '', dl: ['', '', ''], il: ['', '', ''], vn: '', vt: 'S', d: today(), cur: 'Rand', from: '', to: today(), ids: new Set(ids || []), fixed: ids ? [...ids] : null, fee: '' };
  V.tab = 'inv'; V.iv = null; if (name) billTo(name); else pickTy(); render(); scrollTo(0, 0);
}
const pickTy = () => { const l = poolAll(); V.draft.ty = !l.length || l.some(b => typeOf(b) === 'A') ? 'A' : 'V'; };
function billTo(n) {
  const D = V.draft, c = clientBy(n) || {}; D.bt = n; D.il = [n, ...((c.a || []).filter(Boolean).length ? [c.a.slice(0, 2).filter(Boolean).join(', '), c.a[2]] : ['', ''])]; D.dl = [n, (c.a || [])[0] || '', (c.a || [])[1] || '']; if (c.org) D.il = [n, c.a[2] || '', '']; D.vn = c.vn || '';
  D.vt = c.vt || 'S'; if (!D.fixed) { splitOld(poolAll().map(b => b.id)); D.ids = new Set(poolAll().map(b => b.id)); } pickTy();
}
const pool = () => poolAll().filter(b => typeOf(b) === V.draft.ty);
function poolAll() {
  const D = V.draft; if (D.fixed) return bookings().filter(b => D.fixed.includes(b.id) && toInvoice(b));
  if (!D.bt) return []; const k = key(D.bt), m = new Set(live('c').filter(c => key(c.g) === k).map(c => key(c.n))); m.add(k);
  return bookings().filter(b => m.has(key(b.cl)) && toInvoice(b) && (!D.from || b.d >= D.from) && (!D.to || b.d <= D.to)).sort((a, b) => a.d < b.d ? -1 : 1);
}
/* The sessions on the draft, as they will be once issued: with the payment chosen on the draft, and its discount. */
function draftBooks() {
  const D = V.draft, bs = pool().filter(b => D.ids.has(b.id)); if (!D.pm) return bs;
  const auto = D.pm === 'Cash' ? r2(bs.reduce((t, b) => t + offer(b), 0)) : 0, dc = Math.min(Math.max(0, D.pdc ?? auto), r2(bs.reduce((t, b) => t + Math.max(0, out(b)), 0))), sh = splitDisc(bs, dc); D.dcv = dc;
  return bs.map(b => { const x = sh[b.id] ? { ...b, dc: r2(num(b.dc) + sh[b.id]) } : { ...b }; return out(x) > .004 || sh[b.id] ? { ...x, pd: net(x), m: D.pm, rd: D.prd || today() } : x; });
}
function draftInv() { const D = V.draft, bs = draftBooks(), ln = linesFrom(bs), fee = r2(parseFloat(D.fee)); if (fee > 0) ln.push({ p: 'International transfer fee', ds: '', q: 1, r: fee }); return { no: nextInvNo(D.ty, D.d), ty: D.ty, d: D.d, bt: D.bt, dl: D.dl, il: D.il.filter((x, i) => i < 2 || x), vn: D.vn, vt: D.vt, vr: vatRate(), cur: D.cur, ln, sd: sessOf(bs), ids: bs.map(b => b.id), ...(bs.some(b => b.dc) ? { dcs: Object.fromEntries(bs.filter(b => b.dc).map(b => [b.id, b.dc])) } : {}), st: '' }; }
function draftView() {
  const D = V.draft, P = pool(), v = draftInv(), more = D.fixed && D.bt ? (D.fixed2 = D.fixed, D.fixed = null, D.to2 = D.to, D.to = '', pool().length) - P.length : 0; if (D.fixed2) { D.fixed = D.fixed2; D.to = D.to2; delete D.fixed2; }
  return `<div class="bar"><h1>New invoice</h1><div class="row"><button data-a="dcancel">Discard</button><button class="pri" data-a="issue" ${v.ids.length && D.bt ? '' : 'disabled'}>Issue ${v.no}</button></div></div>
  ${HOST === 'claude' ? '<p class="note warn"><b>Use this copy for trial invoices only.</b> It does not share records with the installed booking app, so both would give out the same number. Issue the real invoices in the installed app.</p>' : ''}
  <div class="two"><section class="card"><label>Invoiced to ${comboH('dbt', D.bt, 'Client or group')}</label><div class="row">${D.fixed ? `<p class="note">${D.fixed.length === 1 ? 'One booking chosen.' : D.fixed.length + ' bookings chosen.'}${more ? ` <button class="lnk" data-a="dall">Include all ${more + P.length} sessions of ${esc(D.bt)} not invoiced yet</button>` : ''}</p>` : `<label>Sessions from <input type="date" id="dfrom" value="${D.from}"></label><label>to <input type="date" id="dto" value="${D.to}"></label>`}<label>Invoice date <input type="date" id="dd" value="${D.d}"></label></div>
  <fieldset><legend>Client type</legend>${['A', 'V'].map(t => { const k = poolAll().filter(b => typeOf(b) === t).length; return `<label class="ck"><input type="radio" name="dty" value="${t}" ${D.ty === t ? 'checked' : ''}> ${TYN[t]} invoice${D.bt || D.fixed ? `, ${k} ${k === 1 ? 'session' : 'sessions'}` : ''}</label>`; }).join('')}</fieldset>
  <fieldset><legend>Payment</legend><div class="row"><label>Paid by <select id="dpm">${opt('', 'Not paid yet', D.pm || '')}${METHODS.slice(0, 4).map(m => opt(m, m, D.pm)).join('')}</select></label>${D.pm ? `<label>Settlement discount (R) <input id="dpdc" inputmode="decimal" value="${D.dcv || ''}" placeholder="0"></label><label>Date of receipt <input type="date" id="dprd" value="${D.prd || today()}"></label>` : ''}</div><p class="sub">${D.pm ? 'The sessions are marked as paid in full when you issue the invoice.' : 'Choose Cash and the settlement discount is added to the invoice.'}</p></fieldset>
  <fieldset><legend>VAT</legend><label class="ck"><input type="radio" name="dvt" value="S" ${D.vt === 'S' ? 'checked' : ''}> Standard rate ${vatRate()}%, included in the price</label><label class="ck"><input type="radio" name="dvt" value="Z" ${D.vt === 'Z' ? 'checked' : ''}> Zero rated, same price with 0% VAT</label><label class="ck"><input type="radio" name="dvt" value="N" ${D.vt === 'N' ? 'checked' : ''}> Not applicable, no VAT</label></fieldset>
  <div class="g2"><div><b>Delivered to</b>${D.dl.map((x, i) => `<input id="ddl${i}" value="${esc(x)}" aria-label="Delivered to line ${i + 1}">`).join('')}</div><div><b>Invoiced to</b>${D.il.map((x, i) => `<input id="dil${i}" value="${esc(x)}" aria-label="Invoiced to line ${i + 1}">`).join('')}</div></div>
  <div class="g2"><label>Customer VAT number <input id="dvn" value="${esc(D.vn)}"></label><label>International transfer fee (R) <input id="dfee" inputmode="decimal" value="${esc(D.fee)}"></label></div></section>
  <section class="card"><h2>${v.ids.length} of ${P.length} sessions on this invoice</h2><div class="pick">${P.map(b => `<label class="ck"><input type="checkbox" data-dsel="${b.id}" ${D.ids.has(b.id) ? 'checked' : ''}><span>${fd(b.d)} <b>${esc(b.cl)}</b> ${esc(desc(b))}</span><em>${money(due(b))}</em>${pill(b)}</label>`).join('') || `<p class="empty">${D.bt ? 'No sessions left to invoice for this client in these dates.' : 'Choose who the invoice goes to and their sessions appear here.'}</p>`}</div></section></div>
  ${(() => { const l = [...new Set(pool().filter(b => D.ids.has(b.id)).map(b => [b, clientBy(b.cl) || {}]).filter(([b, c]) => onAid(b, c) && !(c.ma && c.mp && c.mn)).map(([, c]) => c))].filter(c => c.id); return l.length ? `<p class="note">Medical aid details are not complete for ${l.map(c => `<button class="lnk" data-a="cedit" data-v="${c.id}">${esc(c.n)}</button>`).join(', ')}. Add them before you issue, because an issued invoice does not change.</p>` : ''; })()}
  ${v.ids.length ? `<h2>Preview</h2>${invoiceHTML(v)}` : ''}`;
}

/* ---------- statements ---------- */
/* ---------- age analysis ---------- */
function ageRows(to, ty) { const G = {}; bookings().filter(b => b.st !== 'x' && b.d <= to && (!ty || typeOf(b) === ty)).forEach(b => (G[b.cl] = G[b.cl] || []).push(b)); return Object.entries(G).map(([n, l]) => { const a = ageOf(l, to), open = l.filter(b => Math.abs(out(b)) > .004), ts = new Set(open.map(typeOf)), last = l.filter(b => b.rt).sort((x, y) => x.d < y.d ? 1 : -1)[0]; return { n, a, ct: ts.size > 1 ? 'Anita and Vital' : ts.has('A') ? TYN.A : TYN.V, rt: (clientBy(n) || {}).rt || (last || {}).rt || 'Not set', t: r2(l.reduce((t, b) => t + out(b), 0)) }; }).filter(x => Math.abs(x.t) > .004 || x.a.some(v => Math.abs(v) > .004)); }
const AGF = [['', 'All categories'], ...AG.map((h, i) => [String(i), h]), ['o', 'Older than 30 days'], ['c', 'Paid in advance']], AGS = [['n', 'Client'], ['k', 'Client type'], ['r', 'Rate type'], ...AG.map((h, i) => [String(i), h]), ['t', 'Total outstanding']];
const agHas = (x, f) => f === '' ? true : f === 'o' ? r2(x.a[1] + x.a[2] + x.a[3]) > .004 : f === 'c' ? x.t < -.004 : x.a[+f] > .004;
function age() {
  const to = V.ad || today(), q = fold(V.agq), l = ageRows(to, V.agt).filter(x => (!q || fold(x.n).includes(q)) && agHas(x, V.agf) && (!V.agr || x.rt === V.agr)).sort((a, b) => { const k = V.agk; if (k === 'k' || k === 'r') { const f = k === 'k' ? 'ct' : 'rt', e = x => x[f] === 'Not set'; return e(a) - e(b) || a[f].localeCompare(b[f]) * V.agd || a.n.localeCompare(b.n); } const v = x => k === 't' ? x.t : x.a[+k]; return (k === 'n' ? 0 : (v(a) - v(b)) * V.agd) || a.n.localeCompare(b.n) * (k === 'n' ? V.agd : 1); }), T = [0, 1, 2, 3].map(i => r2(l.reduce((t, x) => t + x.a[i], 0))), tot = r2(l.reduce((t, x) => t + x.t, 0)), pc = v => tot > 0 ? Math.round(v / tot * 100) + '%' : '';
  const k = (n, v) => `<button class="lnk" data-a="agopen" data-v="${esc(n)}" title="Open the statement">${v}</button>`;
  return `<div class="bar"><h1>Age analysis</h1><dl class="fig"><div><dt>Total outstanding</dt><dd class="hot">${money(tot)}</dd></div>${AG.map((h, i) => `<div><dt>${h}</dt><dd>${money(T[i])} <small>${pc(T[i])}</small></dd></div>`).join('')}</dl></div>
  <div class="row filt"><input type="search" id="agq" placeholder="Search a client" value="${esc(V.agq)}" aria-label="Search a client"><select id="agf" aria-label="Days outstanding">${AGF.map(([k, n]) => opt(k, n, V.agf)).join('')}</select><select id="ago" aria-label="Sort by">${AGS.flatMap(([k, n]) => 'nkr'.includes(k) ? [opt(k + '1', `Sort: ${n}, A to Z`, V.agk + V.agd), opt(k + '-1', `Sort: ${n}, Z to A`, V.agk + V.agd)] : [opt(k + '-1', `Sort: ${n}, highest first`, V.agk + V.agd), opt(k + '1', `Sort: ${n}, lowest first`, V.agk + V.agd)]).join('')}</select>${tySel('agt', V.agt)}<select id="agr" aria-label="Rate type">${opt('', 'All rate types', V.agr)}${[...cats(), 'Not set'].map(x => opt(x, x === 'Not set' ? 'Rate type not set' : x, V.agr)).join('')}</select><label>At date <input type="date" id="agd" value="${to}"></label></div>
  <p class="lead">Age counts from the date of the session. Click a client or an amount to open the statement, or a column heading to sort.${V.agf ? ' Only clients with an amount in the chosen category are shown, with all their amounts.' : ''} An amount in minus is money paid in advance.${to < today() ? ' Payments recorded after this date are already taken off.' : ''}</p>
  ${l.length ? `<div class="scroll"><table class="tbl stack"><thead><tr>${AGS.map(([k, n]) => `<th${'nkr'.includes(k) ? '' : ' class="n"'}${V.agk === k ? ` aria-sort="${V.agd > 0 ? 'ascending' : 'descending'}"` : ''}><button class="srt" data-a="agsort" data-v="${k}" title="Sort by ${n}">${n}</button>`).join('')}</tr></thead><tbody>${l.map(x => `<tr><td>${k(x.n, esc(x.n))}<td>${esc(x.ct)}<td>${esc(x.rt)}${x.a.map(v => `<td class="n">${Math.abs(v) > .004 ? k(x.n, money(v)) : money(0)}`).join('')}<td class="n">${k(x.n, money(x.t))}</tr>`).join('')}<tr class="tot"><td>Total<td><td>${T.map(v => `<td class="n">${money(v)}`).join('')}<td class="n">${money(tot)}</tr></tbody></table></div>` : '<p class="empty">Nothing outstanding for this choice.</p>'}`;
}

/* ---------- month-end statement emails ----------
   Everything is prepared here. mailer.linked() stays false until the practice's Outlook account is connected, and nothing is sent before that. */
const mailer = { linked: () => false, account: () => '' };
const MAIL0 = { on: 0, owe: 1, off: [], sub: 'Statement {month}: {client}', msg: 'Dear {client}\n\nPlease find attached your statement to {date}. The balance due is {balance}.\n\nOur banking details are on the statement. Please use your name as the payment reference.\n\nKind regards\nAnita van der Lingen Physiotherapy' };
const mailCfg = () => ({ ...MAIL0, ...cfg('mail', {}) }), okMail = e => /^[^\s@]+@[^\s@]+\.[^\s@]+$/.test(norm(e));
const mailFill = (t, x) => t.replace(/\{client\}/g, x.n).replace(/\{month\}/g, toD(V.md).toLocaleString('en-ZA', { month: 'long', year: 'numeric' })).replace(/\{date\}/g, fd(V.md)).replace(/\{balance\}/g, money(x.t));
function mailRows(c) {
  const m = V.md.slice(0, 7), A = Object.fromEntries(ageRows(V.md).map(x => [x.n, x])), N = new Set(Object.keys(A)); if (!c.owe) bookings().forEach(b => b.st !== 'x' && b.d.slice(0, 7) === m && N.add(b.cl));
  return [...N].map(n => { const cl = clientBy(n) || { n, id: '' }, x = A[n] || { n, t: 0, a: [0, 0, 0, 0] }; return { n, id: cl.id, em: norm(cl.em), t: x.t, old: r2(x.a[1] + x.a[2] + x.a[3]) }; }).filter(x => !c.owe || x.t > .004).sort((a, b) => a.n.localeCompare(b.n)).map(x => ({ ...x, ok: okMail(x.em), yes: okMail(x.em) && !c.off.includes(x.id) }));
}
function mailView() {
  const c = V.mo || (V.mo = JSON.parse(JSON.stringify(mailCfg()))), l = mailRows(c), go = l.filter(x => x.yes), no = l.filter(x => !x.ok), s = go[0] || { n: 'Client name', t: 0 }, L = mailer.linked();
  return `<div class="bar"><h1>Month-end statement emails</h1><button data-a="mlback">‹ Back to statements</button></div>
  ${L ? `<p class="note">Sent from ${esc(mailer.account())}.</p>` : '<p class="note warn"><b>Outlook is not linked yet, so no emails are sent.</b> You can set everything up now. Sending starts only after the Outlook account is linked.</p>'}
  <div class="two"><section class="card"><h2>Settings</h2><label class="ck"><input type="checkbox" id="mlon" ${c.on ? 'checked' : ''}> Email statements automatically at the end of each month</label><p class="sub">${c.on ? L ? 'Next run: ' + fd(V.md) + '.' : 'Switched on, and waiting for the Outlook link.' : 'Switched off.'}</p>
  <label>Send to <select id="mlowe">${opt('1', 'Clients with a balance owing', String(+!!c.owe))}${opt('0', 'Those, and everyone with a session in the month', String(+!!c.owe))}</select></label><label>Month end <input type="date" id="mld" value="${V.md}"></label>
  <label>Subject <input id="mlsub" value="${esc(c.sub)}"></label><label>Message <textarea id="mlmsg" rows="9">${esc(c.msg)}</textarea></label><p class="sub">The app fills in {client}, {month}, {date} and {balance}. The statement is attached as a PDF.</p>
  <div class="row"><button class="pri" data-a="mlsave">Save</button><button data-a="mlsend" ${L ? '' : 'disabled title="Link the Outlook account first"'}>Send now</button></div></section>
  <section class="card"><h2>Example</h2><p><b>From:</b> ${L ? esc(mailer.account()) : 'Outlook account, to be linked'}<br><b>To:</b> ${esc(s.em || '')}<br><b>Subject:</b> ${esc(mailFill(c.sub, s))}</p><p style="white-space:pre-wrap">${esc(mailFill(c.msg, s))}</p></section></div>
  <h2>Statements to ${fd(V.md)}</h2><p class="sum">${go.length} of ${l.length} ready to send${no.length ? `. <b>${no.length} ${no.length === 1 ? 'client has' : 'clients have'} no valid email address.</b> Click Add email to enter one` : ''}.</p>
  ${l.length ? `<div class="scroll"><table class="tbl stack"><thead><tr><th>Send<th>Client<th>Email address<th class="n">Balance<th class="n">Older than 30 days</tr></thead><tbody>${l.map(x => `<tr><td><input type="checkbox" data-ml="${x.id}" ${x.yes ? 'checked' : ''} ${x.ok ? '' : 'disabled'} aria-label="Send to ${esc(x.n)}"><td><button class="lnk" data-a="mlprev" data-v="${esc(x.n)}" title="See the statement">${esc(x.n)}</button><td>${x.id ? `<button class="lnk" data-a="cedit" data-v="${x.id}">${x.ok ? esc(x.em) : x.em ? esc(x.em) + ' (not valid)' : 'Add email'}</button>` : ''}<td class="n">${money(x.t)}<td class="n">${money(x.old)}</tr>`).join('')}<tr class="tot"><td>Total<td><td><td class="n">${money(l.reduce((t, x) => t + x.t, 0))}<td class="n">${money(l.reduce((t, x) => t + x.old, 0))}</tr></tbody></table></div>` : '<p class="empty">No statements for this month end.</p>'}`;
}
function stm() {
  if (V.mail && isAdmin()) return mailView();
  const s = V.sn ? statement(V.sn, V.sf, V.sto, V.so, V.sty) : null;
  const owe = {}; if (!s) bookings().forEach(b => { const o = out(b); if (Math.abs(o) > .005) owe[b.cl] = (owe[b.cl] || 0) + o; });
  const top = Object.entries(owe).sort((a, b) => b[1] - a[1]);
  return `<div class="bar"><h1>Statements</h1>${s ? `<div class="row"><button class="pri" data-a="sprint">${HOST === 'github' ? 'Print statement' : 'Download PDF'}</button>${HOST === 'github' ? '<button data-a="spdf">Download PDF</button>' : ''}<button data-a="sxl">Download Excel</button></div>` : ''}${isAdmin() ? '<button data-a="mlopen">Email statements at month end</button>' : ''}</div>
  <div class="row filt"><label>Client or group ${comboH('sn', V.sn, 'Search or pick a client')}</label><label>From <input type="date" id="sf" value="${V.sf}"></label><label>To <input type="date" id="sto" value="${V.sto}"></label>${s ? tySel('sty', V.sty) : ''}<label class="ck"><input type="checkbox" id="so" ${V.so ? 'checked' : ''}> Open items only</label>${s ? `<label class="ck"><input type="checkbox" id="sdt" ${V.sdt ? 'checked' : ''}> Include transaction detail</label>` : ''}${s ? '<button data-a="sclear">All balances</button>' : ''}</div>
  ${s ? `<dl class="fig"><div><dt>Balance due</dt><dd class="hot">${money(s.bal)}</dd></div>${AG.map((h, i) => `<div><dt>${h}</dt><dd>${money(s.age[i])}</dd></div>`).join('')}</dl>
  <div class="scroll"><table class="tbl stack"><thead><tr><th>Date<th>Client<th>Services<th>Physio<th>Invoice<th>Receipt<th class="n">To pay<th class="n">Paid<th class="n">Outstanding</tr></thead><tbody>${s.bf ? `<tr><td>${fd(s.from)}<td><td>Balance brought forward<td><td><td><td><td><td class="n">${money(s.bf)}</tr>` : ''}${s.rows.map(b => { const k = t => `<button class="lnk" data-a="sdet" data-v="${b.id}" title="See what makes up this transaction">${t}</button>`; return `<tr><td>${fd(b.d)}<td>${k(esc(b.cl))}<td>${esc(desc(b))}<td>${esc(b.py)}<td>${invCell(b)}<td>${esc([b.m, b.rn, b.rd && fd(b.rd)].filter(Boolean).join(' · '))}<td class="n">${k(money(due(b)))}<td class="n">${k(money(num(b.pd)))}<td class="n">${k(money(out(b)))}</tr>`; }).join('')}<tr class="tot"><td>Grand Total<td><td><td><td><td>${[s.pay, s.pd, s.bal].map(x => `<td class="n"><button class="lnk" data-a="sdet" data-v="all" title="See all the detail">${money(x)}</button>`).join('')}</tr></tbody></table></div>`
      : top.length ? `<h2>Client balances</h2><div class="scroll"><table class="tbl"><thead><tr><th>Client<th class="n">Outstanding</tr></thead><tbody>${top.map(([n, o]) => `<tr><td><button class="lnk" data-a="sopen" data-v="${esc(n)}">${esc(n)}</button><td class="n"><button class="lnk" data-a="sopen" data-v="${esc(n)}">${money(o)}</button></tr>`).join('')}<tr class="tot"><td>Total<td class="n">${money(top.reduce((t, x) => t + x[1], 0))}</tr></tbody></table></div>` : '<p class="empty">No balances yet. Statements draw on the sessions you book.</p>'}`;
}

/* The detail behind a statement line, or behind the whole statement. */
const detRows = v => v === 'all' ? statement(V.sn, V.sf, V.sto, V.so, V.sty).rows : [S.b[v]];
function detDlg(v) {
  const l = detRows(v), one = v !== 'all' && l[0], iv = one && invOf(one);
  dlg(one ? `${esc(one.cl)}, ${fd(one.d)}` : `Detail: ${esc(V.sn)}`, l.map(b => { const d = detail(b); return `<div class="scroll"><table class="tbl det">${one ? '' : `<caption><b>${fd(b.d)} ${esc(b.cl)}</b></caption>`}<thead><tr><th>${esc(d.head) || 'Detail'}<th class="n">Qty<th class="n">Rate<th class="n">Amount</tr></thead><tbody>${d.L.map(x => `<tr><td>${esc(x.t)}<td class="n">${x.q || ''}<td class="n">${x.r != null ? money(x.r) : ''}<td class="n">${money(x.a)}</tr>`).join('')}<tr class="tot"><td>To pay<td><td><td class="n">${money(d.pay)}</tr>${d.pd ? `<tr><td>Paid${d.how ? ': ' + esc(d.how) : ''}<td><td><td class="n">${money(-d.pd)}</tr>` : ''}<tr class="tot"><td>Outstanding<td><td><td class="n">${money(d.out)}</tr></tbody></table></div>`; }).join(''),
    `<button class="pri" data-a="sdprint" data-v="${v}">${HOST === 'github' ? 'Print detail' : 'Download detail as PDF'}</button>${one ? `<button data-a="edit" data-v="${v}">Open booking</button>${iv ? `<button data-a="iv" data-v="${iv.id}">Open invoice ${esc(iv.no)}</button>` : ''}` : ''}<button data-a="close">Close</button>`);
}

/* ---------- clients ---------- */
function cli() {
  const q = key(V.cq), B = {}; bookings().forEach(b => { const o = B[key(b.cl)] = B[key(b.cl)] || { n: 0, o: 0, l: '' }; if (!b.f) o.n++; o.o += out(b); if (b.d > o.l) o.l = b.d; });
  const l = clients().filter(c => !q || key([c.n, c.g, c.em, c.ph, c.no, c.ma, c.mp, c.mn].join(' ')).includes(q)), n = V.full ? 1e9 : 80, pages = Math.max(1, Math.ceil(l.length / n)); V.cpg = Math.min(V.cpg, pages - 1);
  return `<div class="bar"><h1>Clients</h1><div class="row"><input type="search" id="cq" placeholder="Search ${clients().length} clients" value="${esc(V.cq)}" aria-label="Search clients"><button class="pri" data-a="cedit" data-v="">Add client</button></div></div>
  ${l.length ? `<div class="scroll"><table class="tbl stack"><thead><tr><th>Name<th>Group<th>Type<th>Rate type<th>Medical aid<th>Plan<th>Medical aid number<th>Phone<th>Email<th class="n">Sessions<th>Last session<th class="n">Outstanding</tr></thead><tbody>${l.slice(V.cpg * n, V.cpg * n + n).map(c => { const b = B[key(c.n)] || { n: 0, o: 0 }; return `<tr><td><button class="lnk" data-a="cedit" data-v="${c.id}">${esc(c.n)}</button><td>${esc(c.g)}<td>${c.cty ? tySh(c.cty) : 'By service'}<td>${esc(c.rt)}<td>${esc(c.ma)}<td>${esc(c.mp)}<td>${esc(c.mn)}<td>${esc(c.ph)}<td>${esc(c.em)}<td class="n">${b.n}<td>${fd(b.l)}<td class="n">${money(b.o)}</tr>`; }).join('')}</tbody></table></div><div class="row pg"><button data-a="cpg" data-v="-1" ${V.cpg ? '' : 'disabled'}>Back</button><span>Page ${V.cpg + 1} of ${pages}</span><button data-a="cpg" data-v="1" ${V.cpg < pages - 1 ? '' : 'disabled'}>Next</button></div>` : '<p class="empty">No clients here yet. Load the workbook under Data Input, or type a new name when you book.</p>'}`;
}
function clientDlg(id, name) {
  const c = S.c[id] || { n: name || '', gn: '', g: '', no: '', ct: '', rt: '', vn: '', em: '', ph: '', a: ['', '', ''] }, f = (k, l, t = 'text') => `<label>${l} <input id="c_${k}" type="${t}" value="${esc(c[k])}"></label>`;
  dlg(id ? 'Client' : 'New client', `${f('n', 'Name and surname')}<div class="g2">${f('no', 'Client number')}${f('ph', 'Phone', 'tel')}${f('em', 'Email', 'email')}${f('vn', 'VAT number')}<label>Client type <select id="c_cty">${opt('', 'By service (usual)', c.cty || '')}${opt('A', 'Always ' + TYN.A, c.cty || '')}${opt('V', 'Always ' + TYN.V, c.cty || '')}</select></label><label>Rate type <select id="c_rt">${opt('', 'Not set', c.rt)}${cats().map(x => opt(x, x, c.rt)).join('')}</select></label>${f('g', 'Group (team or payer)')}${f('gn', 'Group number')}</div><fieldset><legend>Medical aid</legend><div class="g2"><label>Medical aid <input id="c_ma" list="mas" value="${esc(c.ma)}"></label>${f('mp', 'Plan')}${f('mn', 'Medical aid number')}</div></fieldset><b>Address for invoices</b>${[0, 1, 2].map(i => `<input id="c_a${i}" value="${esc((c.a || [])[i])}" aria-label="Address line ${i + 1}">`).join('')}<label>Usual VAT treatment <select id="c_vt">${opt('', 'Standard rate', c.vt || '')}${opt('Z', 'Zero rated', c.vt || '')}</select></label>`,
    `<button class="pri" data-a="csave" data-v="${id || ''}">Save client</button>${id ? `<button data-a="sopen" data-v="${esc(c.n)}">Statement</button>${isAdmin() ? `<button class="dan" data-a="cdel" data-v="${id}">Delete</button>` : ''}` : ''}`);
}
const cats = () => [...new Set(services().map(s => s.cat).filter(Boolean))];

/* ---------- rates and setup ---------- */
function rate() {
  const L = letter(V.lt), y = +V.d.slice(0, 4);
  return `<div class="bar"><h1>Rates &amp; setup</h1></div><h2>List of services</h2><p class="lead">Rates include VAT, per session. A change applies to new bookings only. Foreign athletes pay the after-hours rate on weekends and public holidays, and on weekdays for any session with more than half its time before 8:00 or after 17:00. Every other client pays the normal rate at all hours. The cash discount is per session, and is offered when the account is settled in full in cash. It can be changed on each payment.</p>
  <div class="scroll"><table class="tbl edit"><thead><tr><th>Type of service<th>Frequency<th>Category<th>Rate (R)<th>Cash discount (R)<th>Minutes<th>Applies<th>DATA column<th></tr></thead><tbody>${services().map((s, i) => `<tr data-svc="${i}"><td><input data-k="n" value="${esc(s.n)}" aria-label="Service"><td><input data-k="f" value="${esc(s.f)}" aria-label="Frequency"><td><input data-k="cat" value="${esc(s.cat)}" aria-label="Category"><td><input data-k="r" inputmode="decimal" value="${s.r}" aria-label="Rate"><td><input data-k="cd" inputmode="decimal" value="${s.cd || ''}" placeholder="0" aria-label="Cash discount"><td><input data-k="d" inputmode="numeric" value="${s.d}" aria-label="Minutes"><td><select data-k="rule" aria-label="Applies">${opt('normal', 'Mon–Fri 8:00–17:00', s.rule)}${opt('after', 'After hours, weekends, holidays', s.rule)}${opt('all', 'All hours', s.rule)}</select><td><select data-k="c" aria-label="DATA column">${COLS.map(c => opt(c[0], c[1].trim(), s.c)).join('')}</select><td><button class="quiet" data-a="svcdel" data-v="${i}">Remove</button></tr>`).join('')}</tbody></table></div>
  <div class="row"><button class="pri" data-a="svcsave">Save services</button><button data-a="svcadd">Add a service</button></div>
  <div class="two"><section class="card"><h2>Physios</h2><label>One name per line <textarea id="phys" rows="6">${esc(physios().join('\n'))}</textarea></label><label>Standard VAT rate (%) <input id="vat" inputmode="decimal" value="${vatRate()}"></label><h2>Public holidays ${y}</h2><ul class="hol">${Object.entries(holidays(y)).sort().map(([d, n]) => `<li>${DN[toD(d).getDay()]} ${fd(d)}: ${esc(n)}</li>`).join('')}</ul><label>Extra days, such as an election day (one per line: 2027-01-31 Name) <textarea id="hols" rows="3">${esc(cfg('hols', []).map(h => h.d + ' ' + h.n).join('\n'))}</textarea></label><button class="pri" data-a="setsave">Save</button></section>
  <section class="card"><h2>Invoice numbers</h2><p><b>Anita van der Lingen:</b> A, the invoice date and a number for that day. The next one today is <b>${nextInvNo('A')}</b>.</p><p><b>Vital:</b> one running series. The next invoice is <b>${nextInvNo()}</b>. If later numbers were already used outside this app, enter the next free number.</p><label>Next Vital invoice number <input id="inum" inputmode="numeric" value="${lastInv() + 1}"></label><button class="pri" data-a="numsave">Save number</button><h2>Invoice letterhead</h2><label>For invoices of <select id="llt">${opt('V', TYN.V, V.lt)}${opt('A', TYN.A, V.lt)}</select></label>${[['left', 'Practice and address'], ['right', 'Contact and registration'], ['bank', 'Banking details'], ['foot', 'Footer']].map(([k, n]) => `<label>${n} <textarea id="l_${k}" rows="${L[k].length}">${esc(L[k].join('\n'))}</textarea></label>`).join('')}<button class="pri" data-a="letsave">Save letterhead</button></section></div>`;
}

/* ---------- data input ---------- */
function data() {
  const R = V.imp, B = bookings(), ck = Object.entries(CHECKS).map(([k, [n, f]]) => [k, n, B.filter(f)]), dev = store.dev;
  return `<div class="bar"><h1>Data Input</h1></div><div class="two"><section class="card"><h2>Load from Excel</h2><p>Choose an Anita Bookings workbook. The app reads DATA (Corrected), the clients, services and physios, and the letterhead on VITAL Invoice. Sessions already in the app are left alone.</p>
  ${HOST === 'claude' ? '<p>Your Anita Bookings workbook is already loaded in this copy. Choose a file only to add newer sessions or clients.</p>' : clients().length ? '' : '<p class="note"><b>Start here.</b> Until the workbook is loaded, the client and physio lists are empty.</p>'}<input type="file" id="fxl" accept=".xlsx" aria-label="Excel workbook">
  ${R ? `<div class="res"><b>Loaded: ${R.b.length} new sessions and ${R.c.length} new clients.</b>${R.up ? ` Details filled in for ${R.up} existing ${R.up === 1 ? 'client' : 'clients'}.` : ''} The app now has ${clients().length} clients and ${physios().length} physios (${esc(physios().join(', '))}). ${R.skipped ? R.skipped + ' sessions were already in the app and stay as they are. ' : ''}${R.b.length ? `To pay ${money(R.b.reduce((t, b) => t + num(b.pay), 0))}, paid ${money(R.b.reduce((t, b) => t + num(b.pd), 0))}, outstanding ${money(R.b.reduce((t, b) => t + out(b), 0))}.` : ''}</div>` : ''}
  <h2>Download</h2><div class="row"><button data-a="xl" data-v="all">Download Excel database</button></div></section>
  <section class="card"><h2>Backup</h2><p>${HOST === 'claude' ? 'Use a backup file to carry records between this copy and the GitHub app. Loading one keeps the newest version of every record.' : 'Use a backup file to carry records between this app and the copy in Claude. Loading one keeps the newest version of every record.'} The file is not encrypted, so keep it private.</p><div class="row"><button data-a="bk">Download backup</button></div><label>Load backup <input type="file" id="fbk" accept=".json"></label>
  ${HOST === 'github' ? `<h2>Share between devices</h2>${dev.repo ? `<p>Syncing with the private repository <b>${esc(dev.repo)}</b>. ${esc(store.msg)}.</p><div class="row"><button data-a="syncnow">Sync now</button><button data-a="syncoff">Stop syncing on this device</button></div>` : `<p>Records stay on this device until you connect a <b>private</b> GitHub repository. Use a fine-grained access key with Contents: read and write on that repository only. Other devices connect through the setup files you make on the Users tab.</p><label>Repository <input id="srepo" placeholder="owner/repository" autocomplete="off"></label><label>GitHub access key <input id="stok" type="password" autocomplete="off"></label><button class="pri" data-a="syncon">Connect</button>`}` : ''}</section></div>
  ${B.length ? `<h2>Rows to check from the workbook</h2><p class="lead">The app works out every balance as Total to Pay less Paid. These rows do not add up as captured in the workbook; open one, correct it and save.</p><ul class="chk">${ck.map(([k, n, l]) => `<li><button class="lnk" data-a="check" data-v="${k}">${l.length} rows</button> ${n}</li>`).join('')}</ul>` : ''}`;
}

/* ---------- searchable client box: pick, search or type a new name ---------- */
const comboH = (id, v, ph) => `<span class="combo"><input id="${id}" data-combo value="${esc(v)}" placeholder="${ph}" autocomplete="off" role="combobox" aria-expanded="false" aria-controls="${id}_l"><button type="button" tabindex="-1" aria-label="Show list">▾</button><span class="cl" id="${id}_l" role="listbox" hidden></span></span>`;
function combo(i) {
  const box = i.nextElementSibling.nextElementSibling, start = i.value; let hi = -1, items = [], picked = false;
  const show = all => {
    const q = all ? '' : fold(i.value), ts = q.split(' '), names = [...new Set([...clients().map(c => c.n), ...(i.id === 'bcl' ? [] : clients().map(c => c.g).filter(Boolean))])], ex = names.some(n => fold(n) === fold(i.value));
    const hit = names.filter(n => { const w = fold(n); return ts.every(t => w.includes(t)); }).sort((a, b) => q ? fold(b).startsWith(q) - fold(a).startsWith(q) : 0);
    const sim = q && !ex ? similar(i.value).map(c => c.n).filter(n => !hit.includes(n)) : []; items = [...hit.slice(0, 400), ...sim]; const li = (n, k) => `<span role="option" data-k="${k}">${esc(n)}</span>`;
    box.innerHTML = hit.slice(0, 400).map(li).join('') + (sim.length ? '<small>Similar names on the list</small>' + sim.map((n, k) => li(n, k + Math.min(400, hit.length))).join('') : '') +
      (!names.length ? '<small>The client list is empty. Load the workbook under Data Input.</small>' : '') + (!ex && norm(i.value) && i.id !== 'sn' ? `<span class="new" data-new>${items.length ? 'None of these: add' : 'Not on the list: add'} “${esc(norm(i.value))}” as a new client</span>` : !items.length && names.length ? '<small>No match</small>' : '');
    box.hidden = false; box.scrollTop = 0; i.setAttribute('aria-expanded', 'true'); hi = -1;
  };
  const hide = () => { box.hidden = true; i.setAttribute('aria-expanded', 'false'); };
  const pick = (n, isNew) => { i.value = n; i.dataset.new = isNew ? n : ''; picked = true; hide(); i.dispatchEvent(new CustomEvent('pick', { bubbles: true, detail: n })); };
  const listed = v => (clientBy(v) || {}).n || (i.id !== 'bcl' && clients().map(c => c.g).find(g => g && fold(g) === fold(v)));
  i.onfocus = () => i.select(); i.oninput = () => { picked = false; show(); };
  i.onclick = () => box.hidden && show(1); i.nextElementSibling.onmousedown = e => { e.preventDefault(); if (box.hidden) { i.focus(); show(1); } else hide(); };
  i.onkeydown = e => {
    if (e.key === 'ArrowDown' || e.key === 'ArrowUp') { e.preventDefault(); if (box.hidden) show(1); const o = $$('[data-k]', box); hi = Math.max(0, Math.min(o.length - 1, hi + (e.key === 'ArrowDown' ? 1 : -1))); o.forEach((x, k) => x.classList.toggle('hi', k === hi)); o[hi] && o[hi].scrollIntoView({ block: 'nearest' }); }
    else if (e.key === 'Enter') { e.preventDefault(); if (!box.hidden && hi >= 0) pick(items[hi]); else if (listed(i.value)) pick(listed(i.value)); else show(); } else if (e.key === 'Escape' && !box.hidden) { e.preventDefault(); e.stopPropagation(); hide(); }
  };
  box.onmousedown = e => { e.preventDefault(); const o = e.target.closest('span[data-k],span[data-new]'); if (o) o.dataset.k ? pick(items[+o.dataset.k]) : pick(norm(i.value), 1); };
  i.onblur = () => { hide(); if (picked || i.value === start || !norm(i.value)) return; const n = listed(i.value); if (n) pick(n); else if (i.id !== 'bcl') { toast(`“${norm(i.value)}” is not on the client list. Pick a name from the list${i.id === 'sn' ? '' : ', or choose to add it as new'}.`, 1); i.value = start; } };
}

/* ---------- booking dialog ---------- */
let E;
function dlg(title, body, foot) { const d = $('#dlg'); d.innerHTML = `<form method="dialog"><header><h2>${title}</h2><button type="button" data-a="close" aria-label="Close">×</button></header><div class="db">${body}</div><footer>${foot}</footer></form>`; $('form', d).onsubmit = e => e.preventDefault(); if (!d.open) d.showModal(); $$('[data-combo]', d).forEach(combo); }
const closeD = () => $('#dlg').open && $('#dlg').close();
function bookDlg(b, isNew) {
  E = JSON.parse(JSON.stringify(b)); E.isNew = isNew; E.manE = !isNew && !!E.e; E.q = {}; E.r = {}; E.rest = [];
  E.l.forEach(l => { if (l.s && services().some(s => s.id === l.s)) { E.q[l.s] = l.q; E.r[l.s] = l.r; } else E.rest.push(l); }); E.lock = !!invOf(b); E.dc = num(b.dc); E.dcMan = !!E.dc || (!isNew && num(b.pd) > 0);
  const dis = E.lock ? 'disabled' : '';
  dlg(isNew ? 'New booking' : 'Booking', `${clients().length ? '' : '<p class="note warn">The client and physio lists are empty. Load the Anita Bookings workbook first. <button type="button" data-a="toload">Load the workbook</button></p>'}${E.lock ? `<p class="note">On invoice ${esc(invNo(b))}. Cancel that invoice to change the client, services or price.</p>` : ''}${!isNew && !invOf(b) && docNo(b) ? `<p class="note">Already invoiced as ${esc(docNo(b))} in the original workbook, so it cannot be invoiced again here.</p>` : ''}${E.f ? '<p class="note">This is the transfer fee from an invoice.</p>' : ''}
  <label>Client ${comboH('bcl', E.cl, 'Search, pick or type a new name')}</label>
  <div class="g4"><label>Date <input type="date" id="bd" value="${E.d}" ${dis}></label><label>Start <input type="time" id="bt" step="300" value="${E.t}"></label><label>End <input type="time" id="be" step="300" value="${E.e}"></label><label>Physio <select id="bpy">${opt('', 'None', E.py)}${[...new Set([...physios(), E.py].filter(Boolean))].map(p => opt(p, p, E.py)).join('')}</select></label>
  <label>Client type <select id="bct" ${dis}>${E.lock || E.f ? opt(typeOf(b), TYN[typeOf(b)], typeOf(b)) : opt('', 'By service', E.tym ? E.ty : '') + opt('A', TYN.A, E.tym ? E.ty : '') + opt('V', TYN.V, E.tym ? E.ty : '')}</select></label><label>Rate type <select id="brt" ${dis}>${opt('', 'Choose', E.rt)}${cats().map(x => opt(x, x, E.rt)).join('')}</select></label>${isNew ? `<label>Repeat weekly <select id="brep">${[1, 2, 3, 4, 5, 6, 8, 10, 12].map(n => `<option value="${n}">${n === 1 ? 'Once only' : 'For ' + n + ' weeks'}</option>`).join('')}</select></label>` : ''}</div>
  <div id="baid"></div><fieldset id="bsv" ${dis}></fieldset>
  <div class="g2"><label>Combo price, replaces the total (R) <input id="bco" inputmode="decimal" value="${E.co ?? ''}" ${dis}></label><label>Combo comment <input id="bcc" value="${esc(E.cc)}"></label></div><div id="btot"></div>
  <fieldset><legend>Payment</legend><div class="g4"><label>Paid (R) <input id="bpd" inputmode="decimal" value="${E.pd || ''}"></label><label>Method <select id="bm">${['', ...METHODS].filter(m => m !== 'Vital' || E.m === 'Vital').map(m => opt(m, m || 'None', E.m)).join('')}</select></label><label>Settlement discount (R) <input id="bdc" inputmode="decimal" value="${E.dc || ''}"></label><label>Date of receipt <input type="date" id="brd" value="${E.rd}"></label><label>Receipt number <input id="brn" value="${esc(E.rn)}"></label></div><div class="row"><button type="button" data-a="bfull">Paid in full</button><button type="button" data-a="bnone">Not paid</button></div></fieldset>${isNew ? '' : history(b)}`,
    `<button class="pri" data-a="bsave">${isNew ? 'Book' : 'Save'}</button>${isNew || E.f ? '' : `${E.lock ? '' : `<button data-a="bcancel">${b.st === 'x' ? 'Restore booking' : 'Cancel booking'}</button>${isAdmin() ? '<button class="dan" data-a="bdel">Delete</button>' : ''}`}<button data-a="bcopy">Book again</button>`}${isNew || E.f || b.st === 'x' ? '' : invOf(b) ? `<button class="pri" data-a="iv" data-v="${invOf(b).id}">Open invoice ${esc(invNo(b))}</button>` : docNo(b) ? '' : `<button data-a="bgen">Generate invoice</button>`}`);
  if (E.lock || E.f) { const i = $('#bcl'); i.disabled = true; i.nextElementSibling.disabled = true; }
  drawSvc();
}
function allowed(s) { return s.rule === 'all' || s.rule === dayKind(E.d, E.t); }
/* Medical aid details belong to the client; they are asked here when the medical aid rate is chosen. */
function drawAid() {
  const el = $('#baid'), c = clientBy($('#bcl').value) || {}, on = onAid({ rt: E.rt }, c); if (!el) return; if (!on) { el.innerHTML = ''; el.dataset.c = ''; return; }
  const id = c.id || 'new'; if (el.dataset.c === id) return; el.dataset.c = id;
  el.innerHTML = `<fieldset><legend>Medical aid, saved with the client</legend><div class="g2"><label>Medical aid <input id="bma" list="mas" value="${esc(c.ma)}"></label><label>Plan <input id="bmp" value="${esc(c.mp)}"></label><label>Medical aid number <input id="bmn" value="${esc(c.mn)}"></label></div></fieldset>`;
}
function drawSvc(changed) {
  drawAid();
  const k = dayKind(E.d, E.t), h = holiday(E.d), wd = toD(E.d).getDay(), fits = s => !s.cat || !E.rt || s.cat === E.rt; let moved = '';
  if (changed) {                                                                                      // keep the number of sessions, move them to the rates that apply
    const sel = services().filter(s => s.cat && E.q[s.id]), cat = E.rt || (sel[0] || {}).cat, two = services().filter(s => s.cat === cat && s.rule !== 'all'), N = two.find(s => s.rule === 'normal'), F = two.find(s => s.rule === 'after');
    if (sel.length && (N && F || sel.some(s => s.cat !== cat))) {
      const n = Math.min(3, sel.reduce((t, s) => t + E.q[s.id], 0)), before = JSON.stringify(sel.map(s => [s.id, E.q[s.id]])), put = (s, q) => { if (q) E.q[s.id] = q; };
      sel.forEach(s => delete E.q[s.id]);
      if (N && F) { const m = afterCount(E.d, E.t, n, N.d); put(N, n - m); put(F, m); if (m && m < n) moved = `${n - m} of the ${n} sessions at ${money(N.r)} and ${m} at the after-hours rate of ${money(F.r)}, because more than half of ${m > 1 ? 'those sessions fall' : 'that session falls'} outside 8:00–17:00.`; }
      else { const l = services().filter(s => s.cat === cat && allowed(s)), to = l.find(s => s.f === sel[0].f) || l[0]; if (to) put(to, n); }
      const now = services().filter(s => s.cat && E.q[s.id]); if (JSON.stringify(now.map(s => [s.id, E.q[s.id]])) !== before) { sel.concat(now).forEach(s => delete E.r[s.id]); if (!moved && now.length) moved = `Rate now ${money(now[0].r)}.`; }
    }
  }
  const vis = services().filter(s => E.q[s.id] || allowed(s) && fits(s));
  const why = E.rt && !foreign(E.rt) ? moved : k === 'after' ? `${h ? esc(h) : wd === 0 || wd === 6 ? 'Weekend' : 'More than half outside 8:00–17:00'}: foreign athletes pay the after-hours physio rate, all other clients the normal rate. ${moved}` : moved;
  $('#bsv').innerHTML = `<legend>Services</legend>${why ? `<p class="note">${why}</p>` : ''}${vis.map(s => `<div class="sv ${E.q[s.id] ? 'on' : ''}"><div><b>${esc(svcName(s))}</b><small>${esc(svcSub(s))}</small></div><div class="seg">${[['', 'None'], [1, 'Single'], [2, 'Double'], [3, 'Triple']].map(([q, n]) => `<button type="button" data-a="qty" data-v="${s.id}" data-q="${q}" aria-pressed="${(E.q[s.id] || '') === q}">${n}</button>`).join('')}</div><label class="rt">R <input data-rate="${s.id}" inputmode="decimal" value="${E.r[s.id] ?? s.r}" aria-label="Rate for ${esc(svcName(s))}"></label></div>`).join('')}
  ${E.rest.map((l, i) => `<div class="sv on"><div><select data-rc="${i}" aria-label="Column">${COLS.map(c => opt(c[0], c[2], l.c)).join('')}</select><input data-rn="${i}" value="${esc(l.n || '')}" placeholder="Description (optional)" aria-label="Description"></div><button type="button" class="quiet" data-a="rdel" data-v="${i}">Remove</button><label class="rt">R <input data-rr="${i}" inputmode="decimal" value="${r2(l.q * l.r) || ''}" aria-label="Amount"></label></div>`).join('')}<button type="button" data-a="radd">Add another service or amount</button>`;
  calc();
}
function eLines() { return [...services().filter(s => E.q[s.id]).map(s => ({ s: s.id, c: s.c, q: E.q[s.id], r: r2(E.r[s.id] ?? s.r) })), ...E.rest.filter(l => l.r)]; }
const P = v => r2(parseFloat(String(v).replace(/[R\s,]/g, '')));
function calc() {
  const l = eLines(), tot = lineSum({ l }), co = P($('#bco').value) || null, chg = JSON.stringify(l) !== JSON.stringify(E.l0 ||= JSON.stringify(E.l) === '[]' ? [] : E.l) || co !== E.co;
  E.np = E.h && !chg ? E.pay : co ?? tot; E.nl = l; E.nco = co; E.chg = chg;
  if (!E.manE && E.t) { const m = services().reduce((t, s) => t + (E.q[s.id] && s.c !== 'TO' ? E.q[s.id] * s.d : 0), 0); E.e = m2t(t2m(E.t) + (m || 45)); $('#be').value = E.e; }
  autoDisc(); const mix = !E.lock && !E.f && !E.h && !$('#bct').value && isMixed({ l: E.nl }), bt_ = $('#bct').value || (E.nl.some(isPh) ? 'A' : 'V');
  const clash = clashOf({ id: E.id, d: E.d, t: E.t, e: E.e, py: E.py, st: E.st });
  $('#btot').innerHTML = `<p class="total"><span>Total to pay</span><b>${money(r2(num(E.np) - E.dc))}</b></p>${E.dc ? `<p class="sub">${money(num(E.np))} less ${money(E.dc)} settlement discount</p>` : ''}<p class="sub">${mix ? 'Saved as two bookings, each with its own invoice: the physio services under Anita van der Lingen and the rest under Vital.' : E.nl.length && !E.lock && !E.f ? 'Invoiced by ' + TYN[bt_] + '.' : ''}</p><p class="sub">Services ${money(tot)} incl. VAT${co ? ', charged as a combo at ' + money(co) : ''}</p>${clash.some(b => b.blk) ? `<p class="note warn">${clash.filter(b => b.blk).map(b => `${esc(E.py)} is not available, ${esc(blkText(b.blk))}`).join('. ')}. Choose another time or physio.</p>` : ''}${clash.some(b => !b.blk) ? `<p class="note warn">${esc(E.py)} is already booked: ${clash.filter(b => !b.blk).map(b => esc(b.cl) + ' ' + b.t + '–' + m2t(endOf(b))).join(', ')}. Choose another time or physio.</p>` : ''}`;
}
/* The discount follows the method: filled in for cash, cleared for anything else, unless someone typed an amount. */
function setDisc(n, typed) {
  const was = E.dc, pd = num(P($('#bpd').value)); E.dc = r2(Math.max(0, n)); if (!typed) $('#bdc').value = E.dc || '';
  if (pd && Math.abs(pd - (num(E.np) - was)) < .005) $('#bpd').value = r2(num(E.np) - E.dc) || '';
}
function autoDisc() { if (!E.dcMan) { const n = $('#bm').value === 'Cash' ? cashDisc({ l: E.nl, co: E.nco, rt: E.rt }) : 0; if (n !== E.dc) setDisc(n); } }
let SAVED = [];
function saveBooking(extra = {}) {
  if (!E.lock && !E.isNew && invOf(S.b[E.id])) { const b = S.b[E.id]; bookDlg(b); return toast(`This booking was invoiced on ${invNo(b)} in the meantime, so the screen is refreshed.`, 1); }
  const cn = norm($('#bcl').value); if (!cn) { $('#bcl').focus(); return toast('Choose or type the client’s name.', 1); }
  if (!E.d) return toast('Choose a date.', 1); if (E.t && E.e && t2m(E.e) <= t2m(E.t)) return toast('The end time must be after the start time.', 1);
  calc(); if (E.isNew && !E.nl.length && !E.nco) return toast('Choose at least one service.', 1);
  if (E.isNew && !$('#bpy').value && E.nl.some(l => ['FN', 'FA', 'TC', 'EC', 'TS'].includes(l.c))) { $('#bpy').focus(); return toast('Choose the physio for this session.', 1); }
  let c = clientBy(cn); if (!c && $('#bcl').dataset.new !== cn) { $('#bcl').focus(); $('#bcl').dispatchEvent(new Event('input')); return toast(`“${cn}” is not on the client list. Pick the client, or choose to add the name as new.`, 1); } const tc = E.lock || E.f ? '' : $('#bct').value, ty = E.lock || E.f ? typeOf(S.b[E.id]) : tc || (E.nl.some(isPh) ? 'A' : 'V'), ct = TYN[ty], rt = $('#brt').value;
  const was = S.b[E.id], isNewC = !c; if (!c) c = { id: 'c' + hash(key(cn) + uid()), n: cn, gn: '', g: '', no: '', ct: '', rt, vn: '', em: '', ph: '', a: ['', '', ''] }; const saveC = () => { const m = $('#bma') ? { ma: norm($('#bma').value), mp: norm($('#bmp').value), mn: norm($('#bmn').value) } : {}, n = { ...c, rt: c.rt || rt, ...m }; if (isNewC || ['rt', 'ma', 'mp', 'mn'].some(f => (n[f] || '') !== (c[f] || ''))) put('c', n); };
  const b = { id: E.id, d: E.d, t: E.t, e: E.t ? E.e : '', py: $('#bpy').value, cl: c.n, ct, ty, ...(tc || E.lock && E.tym ? { tym: 1 } : {}), rt, l: E.nl, co: E.nco, cc: norm($('#bcc').value), pay: E.np, ...(E.dc ? { dc: E.dc } : {}), pd: P($('#bpd').value), m: $('#bm').value, rd: $('#brd').value, rn: norm($('#brn').value), inv: invNo(S.b[E.id] || {}), st: E.st, h: E.h || 0, xo: 0, row: E.row || 0, ...(E.f ? { f: 1 } : {}), ...(E.h && !E.chg && E.tv != null ? { tv: E.tv } : {}), ...extra };
  if (b.pd && !b.m && num(b.pd) !== num((was || {}).pd)) { $('#bm').focus(); return toast('Choose how it was paid.', 1); }
  if (E.dc && (b.st || extra.st) !== 'x') { if (E.dc > num(b.pay) + .004) { $('#bdc').focus(); return toast('The discount is more than the amount to pay.', 1); } if (num(b.pd) + .004 < r2(num(b.pay) - E.dc)) { $('#bpd').focus(); return toast(`The discount is for settling in full. Enter ${money(r2(num(b.pay) - E.dc))} as paid, or clear the discount.`, 1); } }
  if (b.pd && !b.rd) b.rd = E.h && b.pd === num(E.pd) ? '' : today();
  let list = [b]; const n = E.isNew ? +$('#brep').value : 1; let note = '';
  for (let i = 1; i < n; i++) { const d = addD(b.d, i * 7); if (dayKind(d, b.t) !== dayKind(b.d, b.t) && services().some(s => E.q[s.id] && s.rule !== 'all')) { note = ' Weeks on a public holiday were left out, because another rate applies.'; continue; } list.push({ ...b, id: newId(d), d, dc: 0, pd: 0, m: '', rd: '', rn: '' }); }
  const before = list.length; if (!E.lock && !E.f && !docNo(b)) list = list.flatMap(splitB); if (list.length > before) note += ' Physio and other services are saved as separate bookings.'; SAVED = list.filter(x => x.d === b.d).map(x => x.id);
  if (E.isNew || b.st !== was.st || ['d', 't', 'e', 'py'].some(f => (b[f] || '') !== (was[f] || ''))) { const bad = list.flatMap(x => clashOf(x).map(o => [x, o])); if (bad.length) return clashPop(bad); }
  saveC(); put('b', list); followDisc([b.id]); if (E.isNew) { V.d = b.d; V.tab = 'cal'; V.cs = ''; } closeD(); render(); toast((E.isNew ? (before > 1 ? before + ' sessions booked for ' : 'Booked ') : 'Saved ') + c.n + '.' + note); return b.id;
}
const newId = d => d.slice(0, 7).replace('-', '') + '-' + uid();
const ownPy = () => U && physios().includes(U.n) ? U.n : '';
const blank = (o = {}) => { const d = o.d || V.d; return { id: newId(d), d, t: '', e: '', py: '', cl: '', ct: '', rt: '', l: [], co: null, cc: '', pay: 0, pd: 0, m: '', rd: '', rn: '', inv: '', st: '', xo: 0, ...o }; };

/* ---------- payments ---------- */
/* Share one discount over several sessions: by what each would get, or by what each owes if that does not fit. */
function splitDisc(L, dc) {
  const share = {}; if (!dc || !L.length) return share; let w = L.map(offer), W = w.reduce((x, y) => x + y, 0); if (!W || L.some((b, i) => dc * w[i] / W > out(b) + .004)) { w = L.map(out); W = w.reduce((x, y) => x + y, 0); } if (!W) return share;
  let left = dc; const z = w.map((x, i) => x ? i : -1).reduce((x, y) => Math.max(x, y)); L.forEach((b, i) => { share[b.id] = i === z ? r2(left) : r2(dc * w[i] / W); left = r2(left - share[b.id]); }); return share;
}
let PAY; const offer = b => b.dc || b.f ? 0 : Math.min(cashDisc(b), out(b));
function payDlg(ids, title) {
  PAY = ids.map(i => S.b[i]).filter(b => b && b.st !== 'x' && out(b) > .005).sort((a, b) => a.d < b.d ? -1 : 1); if (!PAY.length) return toast('Nothing outstanding in this selection.');
  const t = r2(PAY.reduce((s, b) => s + out(b), 0));
  const inv = PAY.filter(invOf), pre = PAY.filter(b => b.dc);
  dlg('Mark as paid', `<p>${title || (PAY.length === 1 ? esc(PAY[0].cl) + ', ' + fd(PAY[0].d) : PAY.length + ' transactions')}: <b>${money(t)}</b> outstanding.</p><fieldset><legend>Paid by</legend><div class="seg pm">${METHODS.slice(0, 4).map(m => `<button type="button" data-a="pm" data-v="${m}" aria-pressed="false">${m}</button>`).join('')}</div></fieldset><div class="g2"><label>Amount received (R) <input id="pa" inputmode="decimal" value="${t.toFixed(2)}"></label><label>Settlement discount (R) <input id="pdc" inputmode="decimal" placeholder="0" ${pre.length ? 'disabled' : ''}></label><label>Date of receipt <input type="date" id="pd" value="${today()}"></label><label>Receipt number <input id="pr"></label></div>${PAY.length > 1 ? '<p class="sub">A smaller amount settles the oldest sessions first.</p>' : ''}${inv.length && !pre.length ? `<p class="sub">Already on invoice ${[...new Set(inv.map(invNo))].slice(0, 4).map(esc).join(', ')}. A cash settlement discount is added to the invoice automatically.</p>` : ''}`, '<button class="pri" data-a="payok">Mark as paid</button><button data-a="close">Back</button>');
}
function payOk() {
  const how = ($('.pm [aria-pressed=true]') || { dataset: {} }).dataset.v; if (!how) return toast('Choose how it was paid.', 1);
  let a = P($('#pa').value); const dc = num(P($('#pdc').value)), t = r2(PAY.reduce((s, b) => s + out(b), 0) - dc), share = {}; if (dc < 0 || t < 0) return toast('The discount is more than the amount outstanding.', 1);
  if (dc && Math.abs(a - t) > .004) return toast(`The discount is for settling in full: ${money(t)}. Change the amount received, or clear the discount.`, 1);
  if (dc) Object.assign(share, splitDisc(PAY, dc));
  const owed = b => r2(out(b) - num(share[b.id])); if (!(a > 0)) return toast('Enter the amount received.', 1);
  if (a > t + .005 && PAY.length > 1) return toast('That is more than the ' + money(t) + ' outstanding on this selection.', 1);
  const u = []; PAY.forEach(b => { if (a <= .004 && !share[b.id]) return; const x = PAY.length === 1 ? a : Math.min(a, owed(b)); a = r2(a - x); u.push({ ...S.b[b.id], ...(share[b.id] ? { dc: share[b.id] } : {}), pd: r2(num(S.b[b.id].pd) + x), m: how, rd: $('#pd').value, rn: norm($('#pr').value) || b.rn }); });
  put('b', u); const fol = followDisc(u.map(b => b.id)); V.sel.clear(); closeD(); render(); toast((u.length === 1 ? `Marked as paid by ${how}.` : `${u.length} transactions marked as paid by ${how}.`) + (fol.length ? ` Discount shown on ${fol.map(v => v.no).join(', ')}.` : ''));
}
function unpay(ids) {
  const l = ids.map(i => S.b[i]).filter(b => b && num(b.pd)); if (!l.length) return toast('No payments recorded in this selection.');
  ask('Mark as not paid', `This removes ${money(l.reduce((t, b) => t + b.pd, 0))} of recorded payments from ${l.length === 1 ? esc(l[0].cl) + ', ' + fd(l[0].d) : l.length + ' transactions'}.`, 'Mark as not paid', () => { put('b', l.map(b => ({ ...b, pd: 0, dc: 0, m: '', rd: '', rn: '' }))); followDisc(ids); V.sel.clear(); render(); });
}
let ASK; function ask(t, body, yes, f) { ASK = f; dlg(t, `<p>${body}</p>`, `<button class="dan" data-a="askok">${yes}</button><button data-a="close">Back</button>`); }

/* ---------- actions ---------- */
const run = async (f, b) => { if (b) b.disabled = true; try { await f(); } catch (e) { console.error(e); toast(e.message || 'Something went wrong', 1); } if (b && b.isConnected) b.disabled = false; };
const cur = () => S.i[V.iv];
const A = {
  csx: () => { V.cs = ''; render(); }, cname: v => { V.cs = V.csn = v; render(); },
  tab: v => { V.tab = v; V.iv = null; V.cs = ''; V.pp = null; V.mail = false; V.mo = null; render(); scrollTo(0, 0); }, view: v => { V.cal = v; remember(); render(); }, day: v => { V.d = v; V.cal = 'day'; V.cs = ''; render(); },
  nav: v => { if (v === '0') V.d = today(); else if (V.cal === 'month') { const d = toD(V.d.slice(0, 8) + '01'); d.setMonth(d.getMonth() + +v); V.d = iso(d); } else V.d = addD(V.d, v * (V.cal === 'week' ? 7 : 1)); render(); },
  slot: (v, el, e) => { const y = e.clientY - el.getBoundingClientRect().top, m = Math.floor((H0 * 60 + y / PX * 60) / 30) * 30; bookDlg(blank({ d: v, t: m2t(m), py: el.dataset.p || V.ph || ownPy() }), true); },
  book: () => bookDlg(blank({ t: '08:00', py: V.ph || ownPy() }), true), edit: v => S.b[v] && bookDlg(S.b[v]), close: closeD, askok: () => { closeD(); ASK(); },
  qty: (v, el) => { const s0 = services().find(s => s.id === v), pair = s0.cat && s0.rule !== 'all'; if (pair) services().filter(s => s.cat === s0.cat).forEach(s => delete E.q[s.id]); el.dataset.q ? E.q[v] = +el.dataset.q : delete E.q[v]; const s = $('.db').scrollTop; drawSvc(pair); $('.db').scrollTop = s; }, radd: () => { E.rest.push({ c: 'OT', q: 1, r: 0 }); drawSvc(); }, rdel: v => { E.rest.splice(+v, 1); drawSvc(); },
  bfull: () => { calc(); $('#bpd').value = r2(num(E.np) - E.dc); if (!$('#brd').value) $('#brd').value = today(); if (!$('#bm').value) { $('#bm').focus(); toast('Now choose the payment method.'); } }, bnone: () => { $('#bpd').value = ''; $('#bm').value = ''; $('#brd').value = ''; $('#brn').value = ''; E.dcMan = false; E.dc = 0; $('#bdc').value = ''; calc(); },
  bsave: () => saveBooking(), bcancel: () => saveBooking({ st: E.st === 'x' ? '' : 'x' }),
  bdel: () => { const b = S.b[E.id]; ask('Delete booking', `Delete ${esc(b.cl)} on ${fd(b.d)} for good? Cancel the booking instead if you want to keep a record.`, 'Delete', () => { drop('b', b); render(); toast('Booking deleted.'); }); },
  bcopy: () => { const b = S.b[E.id]; bookDlg(blank({ cl: b.cl, ...(b.tym ? { ty: b.ty, tym: 1 } : {}), rt: b.rt, py: b.py, t: b.t, e: b.e, l: b.l.filter(l => l.s), d: addD(b.d, 7) }), true); },
  pm: (v, el) => { $$('.pm button').forEach(b => b.setAttribute('aria-pressed', b === el)); const i = $('#pdc'); if (!i || i.disabled || PAY.man) return; const t = r2(PAY.reduce((s, b) => s + out(b), 0)), was = num(P(i.value)), n = v === 'Cash' ? r2(PAY.reduce((s, b) => s + offer(b), 0)) : 0; i.value = n || ''; if (Math.abs(P($('#pa').value) - (t - was)) < .005) $('#pa').value = r2(t - n).toFixed(2); else if (n) { i.value = ''; } },
  commdlg: () => { const c = commCfg(), m = today().slice(0, 7); dlg('Set commission', `<p>Each physio’s percentage of their total billed for the month, excluding VAT.</p><div class="g4">${physios().map((p, i) => `<label>${esc(p)} (%) <input data-cp="${i}" inputmode="decimal" value="${(c.r[p] || []).length ? commPct(p, '9999-12') : ''}" placeholder="0"></label>`).join('')}</div><label>New percentages count from <input type="month" id="cpm" value="${m}"></label><p class="sub">Earlier months keep the percentage they had. The first percentage you enter for a physio also covers the months before it.</p>`, '<button class="pri" data-a="commsave">Save</button><button data-a="close">Back</button>'); },
  commsave: () => {
    const c = commCfg(), m = $('#cpm').value, r = JSON.parse(JSON.stringify(c.r)); if (!/^\d{4}-\d\d$/.test(m)) return toast('Choose the month, for example 2026-12.', 1);
    for (const i of $$('[data-cp]')) { const p = physios()[+i.dataset.cp], t = norm(i.value).replace('%', '').replace(',', '.'), v = t === '' ? 0 : +t; if (!(v >= 0 && v <= 100)) { i.focus(); return toast(`Enter a percentage from 0 to 100 for ${p}.`, 1); } if (!r[p] && !v) continue; if (r[p] && commPct(p, '9999-12') === v) continue; r[p] = [...(r[p] || []).filter(x => x.m < m), { m, p: r2(v) }]; }
    setCfg('comm', { r }); closeD(); render(); toast('Commission saved.');
  },
  agsort: v => { if (V.agk === v) V.agd = -V.agd; else { V.agk = v; V.agd = 'nkr'.includes(v) ? 1 : -1; } render(); },
  agopen: v => { Object.assign(V, { tab: 'stm', mail: false, sn: v, sf: '', sto: V.ad || today(), so: true, sty: V.agt }); render(); scrollTo(0, 0); },
  mlopen: () => { V.mail = true; V.mo = null; V.sn = ''; render(); scrollTo(0, 0); }, mlback: () => { V.mail = false; V.mo = null; render(); }, mlprev: v => { Object.assign(V, { mail: false, mo: null, sn: v, sf: '', sto: V.md, so: true, sty: '' }); render(); scrollTo(0, 0); },
  mlsave: () => { const c = V.mo; c.sub = norm($('#mlsub').value); c.msg = $('#mlmsg').value.trim(); if (!c.sub || !c.msg) return toast('Enter a subject and a message.', 1); setCfg('mail', { on: c.on ? 1 : 0, owe: c.owe ? 1 : 0, off: c.off, sub: c.sub, msg: c.msg }); V.mo = null; render(); toast(mailer.linked() ? 'Saved.' : 'Saved. Nothing is sent until Outlook is linked.'); },
  mlsend: () => { if (!mailer.linked()) toast('Link the Outlook account first. Nothing was sent.', 1); },
  pprint: (v, b) => run(() => pagePDF(), b), pxl: (v, b) => run(() => pageXLSX(), b), phback: () => { V.pp = null; render(); },
  phopen: (v, el) => { V.pp = { p: v, f: el.dataset.q || 'all' }; render(); scrollTo(0, 0); },
  phper: v => { const y = +today().slice(0, 4), m = +today().slice(5, 7), R = { m: [new Date(y, m - 1, 1), new Date(y, m, 0)], l: [new Date(y, m - 2, 1), new Date(y, m - 1, 0)], y: [new Date(y, 0, 1), new Date(y, 11, 31)] }[v]; [V.pf, V.pt] = R ? R.map(iso) : ['', '']; render(); },
  blk: () => blockDlg(), blkedit: v => S.g[v] && blockDlg(S.g[v]), blksave: () => blockSave(), blkinfo: v => S.g[v] && toast(blkText(S.g[v].v)),
  blkdel: v => { const r = S.g[v]; if (r) ask('Remove blocked time', esc(blkText(r.v)) + '. Bookings can be made in this time again.', 'Remove', () => { put('g', { id: v, v: r.v, x: 1 }); render(); toast('Blocked time removed.'); }); }, pay: v => payDlg([v]), unpay: v => unpay([v]), paysel: () => payDlg([...V.sel]), unpaysel: () => unpay([...V.sel]), payok: payOk, pg: v => { V.pg += +v; render(); }, apg: v => { V.apg += +v; render(); }, cpg: v => { V.cpg += +v; render(); },
  bgen: () => { const id = saveBooking(); if (!id) return; if (!toInvoice(S.b[id])) return toast(docNo(S.b[id]) ? 'This booking is already invoiced.' : 'There is nothing to charge on this booking yet.', 1); newDraft(S.b[id].cl, SAVED.filter(i => S.b[i] && toInvoice(S.b[i]))); },
  gen: v => { const b = S.b[v]; if (b && toInvoice(b)) newDraft(b.cl, [v]); },
  dall: () => { const D = V.draft; D.fixed = null; D.to = ''; D.ids = new Set(pool().map(b => b.id)); render(); },
  invsel: () => { const l = [...V.sel].map(i => S.b[i]).filter(b => b && toInvoice(b)); if (!l.length) return toast('The selected transactions are already invoiced or have nothing to charge.', 1); if (l.length < V.sel.size) toast(`${V.sel.size - l.length} of the selected transactions are left out: already invoiced, or nothing to charge.`); const g = [...new Set(l.map(b => b.cl))], gr = [...new Set(l.map(b => (clientBy(b.cl) || {}).g || ''))]; newDraft(g.length === 1 ? g[0] : gr.length === 1 ? gr[0] : '', l.map(b => b.id)); },
  nextinv: () => { const N = V.next; if (!N) return; newDraft(N.bt, N.ids); const { bt, ids, ty, ...o } = N; Object.assign(V.draft, o); render(); },
  newinv: () => newDraft(), dcancel: () => { V.draft = null; render(); }, iv: v => { V.next = null; closeD(); V.draft = null; V.tab = 'inv'; V.iv = v; render(); scrollTo(0, 0); }, ivback: () => { V.iv = null; V.next = null; render(); },
  issue: (x, btn) => run(async () => {
    const D = V.draft, want = pool().filter(b => D.ids.has(b.id)).map(b => b.id); if (!want.length || !D.bt) return;
    const v = await store.alone(() => {                                                   // on the newest records: number and bookings are checked again here
      const taken = want.map(i => S.b[i]).filter(b => !b || b.x || !toInvoice(b)); if (taken.length) throw Error(`Not issued: ${taken.map(b => b && docNo(b) ? `${b.cl} on ${fd(b.d)} is already on invoice ${docNo(b)}` : 'a booking has changed').slice(0, 4).join(', ')}.`);
      const v = { ...draftInv(), id: newId(D.d) }; if (Object.values(S.i).some(o => o.no === v.no) || v.ids.length !== want.length) throw Error('The records changed. Check the invoice and issue it again.');
      const up = draftBooks().map(b => ({ ...b, inv: v.no })), fee = v.ln.find(l => l.p === 'International transfer fee' && !l.ds);
      if (!clientBy(v.bt)) put('c', { id: 'c' + hash(key(v.bt) + uid()), n: v.bt, gn: '', g: '', no: '', ct: '', rt: '', vn: v.vn, em: '', ph: '', a: ['', '', v.il[1] || ''], org: 1 });
      if (fee) { const f = blank({ d: v.d, cl: clientBy(v.bt).n, l: [{ c: 'OT', q: 1, r: fee.r, n: 'International transfer fee' }], pay: fee.r, inv: v.no, f: 1, ty: v.ty, ct: TYN[v.ty], ...(D.pm ? { pd: fee.r, m: D.pm, rd: D.prd || today() } : {}) }); up.push(f); v.ids.push(f.id); }
      put('i', v); put('b', up); return v;
    });
    const rest = (D.fixed || [...D.ids]).filter(i => S.b[i] && !S.b[i].x && toInvoice(S.b[i])); V.next = rest.length ? { bt: D.bt, ids: rest, ty: D.ty === 'A' ? 'V' : 'A', pm: D.pm, prd: D.prd, d: D.d, vt: D.vt, vn: D.vn, dl: D.dl, il: D.il } : null;
    V.draft = null; V.sel.clear(); V.iv = v.id; render(); scrollTo(0, 0); toast('Invoice ' + v.no + ' issued.');
  }, btn),
  ivpdf: (v, b) => run(() => invoicePDF(cur()), b), ivxl: (v, b) => run(() => invoiceXLSX(cur()), b), ivpay: () => payDlg(cur().ids, 'Invoice ' + esc(cur().no)), ivunpay: () => unpay(cur().ids),
  ivvoid: () => { const v = cur(); ask('Cancel invoice', `Invoice ${esc(v.no)} keeps its number and is marked cancelled. Its sessions can be invoiced again.${invBooks(v).some(b => num(b.pd)) ? ' Payments already recorded stay on the sessions.' : ''}`, 'Cancel invoice', () => { put('b', invBooks(v).map(b => b.f ? { id: b.id, d: b.d, l: [], x: 1 } : { ...b, inv: '', dc: num(b.pd) ? num(b.dc) : 0 })); put('i', { ...v, st: 'x' }); render(); }); },
  spdf: (v, b) => run(() => statementPDF(statement(V.sn, V.sf, V.sto, V.so, V.sty)), b), sprint: (v, b) => run(() => statementPDF(statement(V.sn, V.sf, V.sto, V.so, V.sty), true), b),
  sdet: v => detDlg(v), sdprint: (v, b) => run(() => { const l = detRows(v); return detailPDF(l, v === 'all' ? V.sn : `${l[0].cl}, ${dmy(l[0].d)}`, `Detail ${v === 'all' ? V.sn : l[0].cl + ' ' + l[0].d}.pdf`, true); }, b), ivprint: (v, b) => run(() => invoicePDF(cur(), true), b), sxl: (v, b) => run(() => statementXLSX(statement(V.sn, V.sf, V.sto, V.so, V.sty)), b), sclear: () => { V.sn = ''; V.sty = ''; render(); }, sopen: v => { closeD(); V.sn = v; V.sty = ''; V.tab = 'stm'; render(); scrollTo(0, 0); },
  cedit: v => clientDlg(v), csave: v => {
    const g = k => norm($('#c_' + k).value), n = g('n'); if (!n) return toast('Enter a name.', 1); const o = clientBy(n); if (o && o.id !== v) return toast(o.n + ' is already on the client list.', 1);
    const go = () => { const old = S.c[v], c = { ...(old || { id: 'c' + hash(key(n) + uid()) }), n, no: g('no'), ph: g('ph'), em: g('em'), vn: g('vn'), ct: '', cty: $('#c_cty').value, rt: $('#c_rt').value, ma: g('ma'), mp: g('mp'), mn: g('mn'), g: g('g'), gn: g('gn'), vt: $('#c_vt').value, a: [0, 1, 2].map(i => norm($('#c_a' + i).value)) }; put('c', c);
    if (old && old.n !== n) { const l = bookings().filter(b => key(b.cl) === key(old.n)); if (l.length) put('b', l.map(b => ({ ...b, cl: n }))); } closeD(); render(); toast('Client saved.'); };
    const f0 = {}; $$('#dlg [id^=c_]').forEach(x => f0[x.id] = x.value); const sm = v ? [] : similar(n); if (!sm.length) return go();
    const c0 = { id: 'c' + hash(key(n) + uid()), n, no: g('no'), ph: g('ph'), em: g('em'), vn: g('vn'), ct: '', cty: f0.c_cty, rt: f0.c_rt, ma: g('ma'), mp: g('mp'), mn: g('mn'), g: g('g'), gn: g('gn'), vt: f0.c_vt, a: [0, 1, 2].map(i => norm(f0['c_a' + i])) };
    ask('Already on the list?', `These clients have similar names: <b>${sm.map(c => esc(c.n)).join(', ')}</b>. Add ${esc(n)} as a separate client?`, 'Add as a separate client', () => { put('c', c0); render(); toast('Client added.'); });
  },
  cdel: v => { const c = S.c[v], n = bookings().filter(b => key(b.cl) === key(c.n)).length; if (n) return toast(`${c.n} has ${n} sessions and cannot be deleted.`, 1); ask('Delete client', `Remove ${esc(c.n)} from the client list?`, 'Delete', () => { drop('c', c); render(); }); },
  svcsave: () => { const l = svcRead(); if (l.some(s => !s.n || !(s.r > 0))) return toast('Every service needs a name and a rate.', 1); setCfg('services', l); render(); toast('Services saved.'); },
  svcadd: () => { setCfg('services', [...svcRead(), { id: 's' + uid(), n: 'NEW SERVICE', f: 'PER SESSION', cat: '', r: 1, d: 45, q: Q3, ap: 'All Hours', c: 'OT', rule: 'all' }]); render(); }, svcdel: v => ask('Remove service', 'Remove this service from new bookings? Past sessions keep their amounts.', 'Remove', () => { setCfg('services', services().filter((s, i) => i !== +v)); render(); }),
  setsave: () => { const v = parseFloat($('#vat').value), h = $('#hols').value.split('\n').map(norm).filter(Boolean).map(x => ({ d: x.slice(0, 10), n: x.slice(11) || 'Public holiday' })); if (!(v >= 0 && v < 100) || h.some(x => !/^\d{4}-\d\d-\d\d$/.test(x.d))) return toast('Check the VAT rate and the dates (year-month-day).', 1); setCfg('physios', $('#phys').value.split('\n').map(norm).filter(Boolean)); setCfg('vat', v); setCfg('hols', h); render(); toast('Saved.'); },
  numsave: () => { const n = parseInt(String($('#inum').value).replace(/\D/g, '')); if (!(n > usedInv()) || n > 9999999) return toast(`Enter a number after ${'V' + String(usedInv()).padStart(5, '0')}, which is already used.`, 1); setCfg('invFrom', n); render(); toast('The next invoice is ' + nextInvNo() + '.'); },
  letsave: () => { const g = k => $('#l_' + k).value.split('\n').map(norm); setCfg(V.lt === 'A' ? 'letterA' : 'letter', Object.fromEntries(['left', 'right', 'bank', 'foot'].map(k => { const a = g(k), n = letter(V.lt)[k].length; while (a.length < n) a.push(''); return [k, a.slice(0, 6)]; }))); render(); toast('Letterhead saved.'); },
  xl: (v, b) => run(() => exportWorkbook(v === 'filtered' ? txList() : bookings(), v === 'filtered' ? 'Selection' : 'Database', v !== 'filtered'), b), bk: (v, b) => run(() => saveFile(`Anita Bookings backup ${today()}.json`, JSON.stringify(backupAll()), 'application/json'), b),
  toload: () => { closeD(); V.tab = 'data'; render(); }, check: v => { Object.assign(V, { tab: 'tx', st: v, q: '', from: '', to: '', mth: '', pg: 0 }); render(); scrollTo(0, 0); },
  syncon: (v, b) => run(async () => { const r = norm($('#srepo').value).replace(/^https:\/\/github\.com\//, '').replace(/\.git$|\/$/g, ''), t = norm($('#stok').value); if (!/^[\w.-]+\/[\w.-]+$/.test(r) || !t) throw Error('Enter owner/repository and the access key.'); await store.connect(r, t); render(); toast('Connected and synced.'); }, b), syncnow: (v, b) => run(async () => { await store.sync(true); render(); }, b), syncoff: () => run(async () => { await store.disconnect(); render(); }),
  retry: () => store.bad && store.retry(), lock: () => run(signOut), popok: () => $('#pop').close(), me: () => meDlg(), mecode: () => run(changeCode),
  uadd: () => dlg('Add a user', `<div class="g2"><label>Name <input id="un"></label><label>Rights <select id="ur">${(isFull() ? ['user', 'admin', 'full'] : ['user']).map(r => opt(r, ROLE[r], 'user')).join('')}</select></label></div>`, '<button class="pri" data-a="uaddok">Add user</button>'),
  uaddok: () => { const n = norm($('#un').value), r = $('#ur').value; if (!n) return toast('Enter a name.', 1); if (users().some(u => fold(u.n) === fold(n))) return toast(n + ' already has a profile.', 1); if (!isFull() && r !== 'user') return; const id = uid(); putUser(id, { n, role: r }, 'User added'); closeD(); render(); run(() => giveCode(id)); },
  ucode: v => { const u = userBy(v); if (!mayManage(u) || u.id === U.id) return; u.k ? ask('New setup code', `${esc(u.n)}’s current access code stops working, and ${esc(u.n)} chooses a new one with the setup code.`, 'Make a setup code', () => run(() => giveCode(v))) : run(() => giveCode(v)); },
  uoff: v => { const u = userBy(v); if (!mayManage(u) || u.id === U.id) return; ask('Block user', `${esc(u.n)} can no longer open the app. Past bookings and the audit trail keep the name.`, 'Block', () => { putUser(v, { off: 1, k: null, p: null }, 'User blocked'); render(); }); },
  uon: v => { const u = userBy(v); if (!mayManage(u)) return; putUser(v, { off: 0 }, 'User unblocked'); render(); run(() => giveCode(v)); },
  ufile: (v, b) => run(async () => saveFile(`Vital Bookings setup ${userBy(v).n}.json`, await store.setupFile(), 'application/json'), b)
};
const svcRead = () => $$('[data-svc]').map(tr => { const g = k => norm($(`[data-k=${k}]`, tr).value), o = services()[+tr.dataset.svc], rule = g('rule'); return { ...o, n: g('n'), f: g('f'), cat: g('cat'), r: P(g('r')), cd: Math.max(0, num(P(g('cd')))), d: parseInt(g('d')) || 45, c: g('c'), rule, ap: rule === o.rule ? o.ap : { normal: MF, after: 'Weekdays outside 8:00-17:00, Saturdays, Sundays and South African Public Holidays', all: 'All Hours' }[rule] }; });
/* Records from a backup: merge, then save only what was new. */
function takeAll(o) {
  if (!o || o.app !== 'anita-bookings') throw Error('That is not a backup from this app.');
  Object.keys(o.g || {}).filter(i => i.startsWith('u-')).forEach(i => delete o.g[i]);
  const before = {}; for (const k of KINDS) before[k] = Object.fromEntries(Object.entries(S[k]).map(([i, r]) => [i, r.u])); const n = merge(o);
  for (const k of KINDS) { const l = Object.values(S[k]).filter(r => before[k][r.id] !== r.u); if (l.length) store.save(k, l); } audit({ ac: 'Backup loaded', det: n + ' records added or updated' }); return n;
}
document.addEventListener('click', e => { const el = e.target.closest('[data-a]'); if (!el || el.disabled) return; const f = A[el.dataset.a]; if (ADMIN.includes(el.dataset.a) && !isAdmin()) return toast('Only an administrator can do this.', 1); if (f) f(el.dataset.v, el, e); });
document.addEventListener('pick', e => {
  const i = e.target.id, n = e.detail;
  if (i === 'bcl') { const c = clientBy(n); if (c) { $('#bct').value = c.cty || ''; if (c.rt) { $('#brt').value = c.rt; E.rt = c.rt; } drawSvc(1); } }
  if (i === 'dbt') { billTo(n); render(); } if (i === 'sn') { V.sn = (clientBy(n) || {}).n || n; render(); }
});
document.addEventListener('input', e => {
  const i = e.target.id, v = e.target.value, d = e.target.dataset;
  if (i === 'auq') { V.auq = v; V.apg = 0; render(); } else if (i === 'txq') { V.q = v; V.pg = 0; render(); } else if (i === 'cse') { V.cs = v; V.csn = null; render(); } else if (i === 'agq') { V.agq = v; render(); } else if (i === 'mlsub') { V.mo.sub = v; } else if (i === 'mlmsg') { V.mo.msg = v; } else if (i === 'cq') { V.cq = v; V.cpg = 0; render(); } else if (i === 'bco') calc(); else if (i === 'bdc') { E.dcMan = true; setDisc(num(P(v)), 1); calc(); } else if (i === 'pdc') { const t = r2(PAY.reduce((s, b) => s + out(b), 0)); PAY.man = true; $('#pa').value = Math.max(0, r2(t - num(P(v)))).toFixed(2); }
  else if (d.rate) { E.r[d.rate] = P(v); calc(); } else if (d.rr) { E.rest[d.rr].q = 1; E.rest[d.rr].r = P(v); calc(); } else if (d.rn) { const n = norm(v); n ? E.rest[d.rn].n = n : delete E.rest[d.rn].n; calc(); }
});
document.addEventListener('change', async e => {
  const t = e.target, i = t.id, v = t.value, d = t.dataset, D = V.draft;
  if (d.sel) { t.checked ? V.sel.add(d.sel) : V.sel.delete(d.sel); render(); } else if (i === 'txall') { txList().forEach(b => t.checked ? V.sel.add(b.id) : V.sel.delete(b.id)); render(); }
  else if (i === 'asg' && v) { const l = [...V.sel].map(x => S.b[x]).filter(b => b && b.py !== v).map(b => ({ ...b, py: v })), bad = l.flatMap(x => clashOf(x, l).map(o => [x, o])); if (bad.length) { render(); return clashPop(bad); } if (l.length) put('b', l); V.sel.clear(); render(); toast(`${v} assigned to ${l.length} ${l.length === 1 ? 'session' : 'sessions'}.`); }
  else if (t.dataset.role) { const u = userBy(t.dataset.role); if (isFull() && u.id !== U.id) putUser(u.id, { role: v }, 'User rights changed'); render(); } else if (i === 'auu' || i === 'aut' || i === 'auf' || i === 'auz') { V[i] = v; V.apg = 0; render(); }
  else if (i === 'txf') { V.from = v; V.pg = 0; render(); } else if (i === 'txt') { V.to = v; V.pg = 0; render(); } else if (i === 'txm') { V.mth = v; V.pg = 0; render(); } else if (i === 'txs') { V.st = v; V.pg = 0; render(); }
  else if (i === 'txy') { V.ty = v; V.pg = 0; render(); } else if (i === 'sty') { V.sty = v; render(); } else if (i === 'agr') { V.agr = v; render(); } else if (i === 'agf') { V.agf = v; render(); } else if (i === 'ago') { V.agk = v[0]; V.agd = +v.slice(1); render(); } else if (i === 'agt') { V.agt = v; render(); } else if (i === 'bct') { calc(); } else if (i === 'llt') { V.lt = v; render(); } else if (i === 'agd') { V.ad = v || today(); render(); } else if (i === 'mlon') { V.mo.on = t.checked ? 1 : 0; render(); } else if (i === 'mlowe') { V.mo.owe = +v; render(); } else if (i === 'mlsub' || i === 'mlmsg') render(); else if (i === 'mld' && v) { V.md = iso(new Date(+v.slice(0, 4), +v.slice(5, 7), 0)); render(); } else if ('ml' in d) { V.mo.off = t.checked ? V.mo.off.filter(x => x !== d.ml) : [...V.mo.off, d.ml]; render(); } else if (i === 'phf') { V.pf = v; render(); } else if (i === 'phz') { V.pt = v; render(); } else if (i === 'cald' && v) { V.d = v; render(); } else if (i === 'calph') { V.ph = v; render(); }
  else if (i === 'sf') { V.sf = v; render(); } else if (i === 'sto') { V.sto = v || today(); render(); } else if (i === 'sdt') { V.sdt = t.checked; } else if (i === 'so') { V.so = t.checked; render(); }
  else if (i === 'bd' && v) { E.d = v; if (E.isNew) E.id = newId(v); drawSvc(1); } else if (i === 'bt') { E.t = v; drawSvc(1); } else if (i === 'be') { E.e = v; E.manE = !!v; calc(); } else if (i === 'brt') { E.rt = v; drawSvc(1); } else if (i === 'bpy') { E.py = v; calc(); } else if (i === 'bm') { calc(); } else if (i === 'kad') { $('#kt').disabled = $('#ke').disabled = t.checked; } else if (i === 'kd') { if ($('#kd2').value < v) $('#kd2').value = v; } else if (d.rc) { E.rest[d.rc].c = v; calc(); }
  else if (d.dsel) { t.checked ? D.ids.add(d.dsel) : D.ids.delete(d.dsel); render(); } else if (t.name === 'dvt') { D.vt = v; render(); } else if (t.name === 'dty') { D.ty = v; D.pdc = null; render(); } else if (i === 'dfrom' || i === 'dto') { D[i.slice(1)] = v; splitOld(poolAll().map(b => b.id)); D.ids = new Set(poolAll().map(b => b.id)); render(); } else if (i === 'dd' && v) { D.d = v; render(); } else if (/^d[di]l\d$/.test(i)) { D[i.slice(1, 3)][+i[3]] = v; render(); } else if (i === 'dpm') { D.pm = v; D.pdc = null; render(); } else if (i === 'dpdc') { D.pdc = num(P(v)); render(); } else if (i === 'dprd') { D.prd = v; render(); } else if (i === 'dvn') { D.vn = norm(v); render(); } else if (i === 'dfee') { D.fee = v; render(); }
  else if (i === 'fxl' && t.files[0]) run(async () => { toast('Reading workbook…'); const R = await readWorkbook(await t.files[0].arrayBuffer()); applyImport(R); V.imp = { b: R.b, c: R.c, up: Object.keys(R.up).length, skipped: R.skipped }; render(); toast('Workbook loaded.'); }); else if (i === 'fbk' && t.files[0]) run(async () => { const n = takeAll(JSON.parse(await t.files[0].text())); render(); toast(n + ' records added or updated.'); });
});
let rq; onChange = () => { clearTimeout(rq); rq = setTimeout(() => { if (!$('#app').hidden && !['rate', 'data'].includes(V.tab) && !$('#dlg').open && !(V.tab === 'inv' && V.draft) && !(document.activeElement.dataset && 'combo' in document.activeElement.dataset)) render(); }, 60); };
const open = () => { $('#gate').hidden = true; $('#gate').innerHTML = ''; $('#app').hidden = false; V.tab = isAdmin() && !clients().length ? 'data' : 'cal'; V.sel.clear(); V.draft = null; V.cs = ''; render(); syncLabel(); };

/* ---------- blocked time ---------- */
let BL;
function blockDlg(r) {
  const v = r ? r.v : { py: V.ph || '', d: V.d < today() ? today() : V.d, d2: '', rp: 'all', ad: 0, t: '12:00', e: '13:00', n: '' }; BL = r ? r.id : '';
  const l = blocks().filter(x => (x.v.d2 || x.v.d) >= today() && x.id !== BL).sort((a, b) => a.v.d < b.v.d ? -1 : 1);
  dlg(r ? 'Blocked time' : 'Block time', `<p>No physio session can be booked in this time.</p><div class="g4"><label>Physio <select id="kpy">${opt('', 'All physios', v.py)}${[...new Set([...physios(), v.py].filter(Boolean))].map(p => opt(p, p, v.py)).join('')}</select></label><label>From date <input type="date" id="kd" value="${v.d}"></label><label>To date <input type="date" id="kd2" value="${v.d2 || v.d}"></label><label>On <select id="krp">${Object.entries({ all: 'Every day in these dates', wd: 'Monday to Friday', wk: 'Same weekday every week' }).map(([k, n]) => opt(k, n, v.rp || 'all')).join('')}</select></label></div>
  <label class="ck"><input type="checkbox" id="kad" ${v.ad ? 'checked' : ''}> All day</label><div class="g4"><label>Start <input type="time" id="kt" step="300" value="${v.t || ''}" ${v.ad ? 'disabled' : ''}></label><label>End <input type="time" id="ke" step="300" value="${v.e || ''}" ${v.ad ? 'disabled' : ''}></label></div><label>Reason, shown on the calendar <input id="kn" value="${esc(v.n || '')}" placeholder="For example lunch, leave or a meeting"></label>${v.by ? `<p class="sub">Blocked by ${esc(v.by)}, ${sTime(v.at)}</p>` : ''}
  ${!r && l.length ? `<h3>Blocked now and later</h3>${l.map(x => `<p><button type="button" class="lnk" data-a="blkedit" data-v="${x.id}">${esc(blkText(x.v))}</button></p>`).join('')}` : ''}`, `<button class="pri" data-a="blksave">${r ? 'Save' : 'Block this time'}</button>${r ? `<button class="dan" data-a="blkdel" data-v="${r.id}">Remove block</button>` : ''}<button data-a="close">Back</button>`);
}
function blockSave() {
  const g = i => $('#' + i).value, ad = $('#kad').checked ? 1 : 0, o = BL && S.g[BL], v = { py: g('kpy'), d: g('kd'), d2: g('kd2') || g('kd'), rp: g('krp'), ad, t: ad ? '' : g('kt'), e: ad ? '' : g('ke'), n: norm(g('kn')), by: o ? o.v.by : U.n, at: o ? o.v.at : Date.now() };
  if (!v.d) return toast('Choose a date.', 1); if (v.d2 < v.d) return toast('The last date must not be before the first.', 1);
  if (!ad && (!v.t || !v.e)) return toast('Enter a start and end time, or tick All day.', 1); if (!ad && t2m(v.e) <= t2m(v.t)) return toast('The end time must be after the start time.', 1);
  let hit = false; for (let d = v.d, i = 0; d <= v.d2 && i < 7; d = addD(d, 1), i++) hit = hit || blockOn(v, d); if (!hit) return toast('None of these dates is a weekday. Change the dates or the days.', 1);
  const save = () => { put('g', { id: BL || 'k-' + uid(), v }); V.d = v.d; closeD(); render(); toast('Time blocked.'); };
  const in_ = bookings().filter(b => b.st !== 'x' && b.py && (!v.py || b.py === v.py) && b.d >= today() && blockOn(v, b.d) && (ad || b.t && t2m(v.t) < endOf(b) && t2m(v.e) > t2m(b.t))).sort((a, b) => a.d + a.t < b.d + b.t ? -1 : 1);
  if (!in_.length) return save();
  ask('Bookings in this time', `${in_.length} ${in_.length === 1 ? 'booking is' : 'bookings are'} already in this time and will stay until you move or cancel ${in_.length === 1 ? 'it' : 'them'}: ${in_.slice(0, 8).map(b => `<b>${esc(b.cl)}</b>, ${esc(b.py)}, ${fd(b.d)} ${b.t}`).join('; ')}${in_.length > 8 ? ' and more' : ''}.`, 'Block anyway', save);
}

/* ---------- double bookings ---------- */
function clashPop(bad) {
  const lines = bad.slice(0, 6).map(([x, o]) => o.blk ? `<li>${fd(o.d)}: ${esc(blkText(o.blk))}.</li>` : `<li><b>${esc(x.py)}</b> already has <b>${esc(o.cl)}</b> on ${fd(o.d)} from <b>${o.t} to ${m2t(endOf(o))}</b>${o.by ? ', booked by ' + esc(o.by) : ''}.</li>`).join(''), x = bad[0][0];
  const blk = bad.every(([, o]) => o.blk); let free = endOf(bad[0][1]), len = x.t ? endOf(x) - t2m(x.t) : 1440, c; while (free + len < 1439 && (c = clashOf({ ...x, t: m2t(free), e: m2t(free + len) })).length) free = Math.max(...c.map(endOf));
  $('#pop').innerHTML = `<h2>${blk ? 'This time is blocked' : 'Physio already booked'}</h2><p>This booking was not saved.</p><ul>${lines}</ul>${bad.length > 6 ? `<p>And ${bad.length - 6} more.</p>` : ''}${bad.length === 1 && free + len < 1439 ? `<p>${esc(x.py)} is next free for ${len} minutes from <b>${m2t(free)}</b>.</p>` : ''}<button class="pri" data-a="popok">OK, choose another time or physio</button>`;
  $('#pop').showModal();
}
/* Two people can book the same slot while one is offline; show it as soon as the records meet. */
function clashBar() {
  const t = today(), seen = new Set(), l = []; bookings().filter(b => b.d >= t && b.t && b.py && b.st !== 'x').forEach(b => clashOf(b).forEach(o => { const k = [b.id, o.id].sort().join(); if (!seen.has(k)) { seen.add(k); l.push([b, o]); } }));
  const k = l.filter(([, o]) => o.blk), w = k.length ? `<div class="note warn"><b>Bookings in blocked time.</b> Move or cancel: ${k.slice(0, 6).map(([b]) => `${esc(b.py)}, ${fd(b.d)}: <button class="lnk" data-a="edit" data-v="${b.id}">${esc(b.cl)} ${b.t}</button>`).join('; ')}${k.length > 6 ? ` and ${k.length - 6} more` : ''}</div>` : ''; l.splice(0, l.length, ...l.filter(([, o]) => !o.blk));
  return w + (l.length ? `<div class="note warn"><b>Double booking to fix.</b> Made on two devices before they synced: ${l.slice(0, 5).map(([b, o]) => `${esc(b.py)}, ${fd(b.d)}: <button class="lnk" data-a="edit" data-v="${b.id}">${esc(b.cl)} ${b.t}</button> and <button class="lnk" data-a="edit" data-v="${o.id}">${esc(o.cl)} ${o.t}</button>`).join('; ')}</div>` : '');
}
const history = b => { const l = live('a').filter(a => a.ref === b.id).sort((x, y) => y.ts - x.ts); return `<details class="hist"><summary>${b.by ? `Booked by ${esc(b.by)}, ${sTime(b.at)}` : b.h ? 'From the workbook' : 'Booked before profiles were added'}${b.mb ? `. Last changed by ${esc(b.mb)}, ${sTime(b.ma)}` : ''}</summary>${l.map(a => `<p><b>${sTime(a.ts)} ${esc(a.by)}</b>: ${esc(a.ac)}${a.det ? '. ' + esc(a.det) : ''}</p>`).join('') || '<p>No changes recorded.</p>'}</details>`; };

/* ---------- users ---------- */
function usr() {
  return `<div class="bar"><h1>Users</h1><button class="pri" data-a="uadd">Add a user</button></div><p class="lead">Each person chooses a private access code the first time they open the app. ${isFull() ? '' : 'You can manage the profiles with User rights. '}Codes are never shown or stored; if someone forgets theirs, make them a new setup code.</p>
  <div class="scroll"><table class="tbl stack"><thead><tr><th>Name<th>Rights<th>Access code<th></tr></thead><tbody>${users().map(u => `<tr><td><b>${esc(u.n)}</b>${u.id === U.id ? ' (you)' : ''}<td>${isFull() && u.id !== U.id ? `<select data-role="${u.id}" aria-label="Rights for ${esc(u.n)}">${Object.keys(ROLE).map(r => opt(r, ROLE[r], u.role)).join('')}</select>` : ROLE[u.role]}<td>${u.off ? 'Blocked' : u.k ? 'Chosen' : u.p ? 'Waiting: setup code of ' + sTime((S.g['u-' + u.id] || {}).u || 0) + ' not used yet' : 'Needs a setup code'}<td>${u.id === U.id ? '<button data-a="mecode">Change my code</button>' : !mayManage(u) ? '' : u.off ? `<button data-a="uon" data-v="${u.id}">Unblock</button>` : `<button data-a="ucode" data-v="${u.id}">${u.k ? 'Reset code' : u.p ? 'New setup code' : 'Make setup code'}</button> <button class="quiet" data-a="uoff" data-v="${u.id}">Block</button>`}</tr>`).join('')}</tbody></table></div>
  <h2>What each level can do</h2><ul class="hol"><li><b>Full administrator:</b> everything, including the profiles and rights of other administrators.</li><li><b>Administrator:</b> everything in the practice’s daily work, rates and setup, Data Input, Excel downloads, the audit trail, deleting, cancelling invoices, and the profiles with User rights.</li><li><b>User:</b> the calendar, bookings, clients, payments, invoices and statements.</li></ul>`;
}
async function giveCode(id) {
  const c = setupCode(), p = await wrap(cleanSetup(c), store.raw), u = userBy(id); putUser(id, { p, k: null }, 'Setup code made'); render();
  dlg('Setup code for ' + esc(u.n), `<p class="code">${c}</p><p>${esc(u.n)} uses this once, chooses the name ${esc(u.n)} on the opening screen, and then picks a private access code.</p>${HOST === 'github' ? `<p><b>On a device that does not have the app’s records yet,</b> ${esc(u.n)} also needs the setup file below. Send the file and the code separately, for example the file by email and the code by phone.</p>` : `<p>${esc(u.n)} also needs this page shared to their own Claude account, as a Contributor.</p>`}`, `${HOST === 'github' ? `<button class="pri" data-a="ufile" data-v="${id}">Download setup file</button>` : ''}<button data-a="close">Done</button>`);
}
function meDlg() { dlg(esc(U.n), `<p>Signed in as <b>${esc(U.n)}</b>, ${ROLE[U.role].toLowerCase()}. Everything you book or change is recorded under your name, so log out when someone else uses this device.</p>`, '<button class="pri" data-a="lock">Log out</button><button data-a="mecode">Change my access code</button>'); }
const codeForm = (b, t) => `<label>${t} <input id="nc1" type="password" minlength="8" autocomplete="new-password"></label><label>Repeat it <input id="nc2" type="password" autocomplete="new-password"></label>`;
function newCode() { const box = $('#gate').hidden ? $('#dlg') : $('#gate'), a = $('#nc1', box).value, b = $('#nc2', box).value; if (a.length < 8) throw Error('Use at least 8 characters.'); if (a !== b) throw Error('The two codes are not the same.'); return a; }
async function changeCode() {
  if (!$('#oc')) return dlg('Change my access code', `<label>Current access code <input id="oc" type="password" autocomplete="current-password"></label>${codeForm(0, 'New access code, at least 8 characters')}<label class="ck"><input type="checkbox" onchange="document.querySelectorAll('#dlg #oc,#dlg #nc1,#dlg #nc2').forEach(e=>e.type=this.checked?'text':'password')"> Show what I type</label>`, '<button class="pri" data-a="mecode">Save new code</button>');
  try { await unwrapTyped($('#oc').value, userBy(U.id).k); } catch { throw Error('The current access code is wrong.'); }
  putUser(U.id, { k: await wrap(newCode(), store.raw), p: null }, 'Access code changed'); closeD(); toast('Your access code is changed.');
}

/* ---------- audit trail ---------- */
function aud() {
  const q = fold(V.auq || ''), all = live('a').sort((a, b) => b.ts - a.ts), l = all.filter(a => (!V.auu || a.by === V.auu) && (!V.aut || a.ac === V.aut) && (!V.auf || iso(new Date(a.ts)) >= V.auf) && (!V.auz || iso(new Date(a.ts)) <= V.auz) && (!q || fold([a.cl, a.det, a.py, a.by, a.ac].join(' ')).includes(q))), n = V.full ? 1e9 : 80, pages = Math.max(1, Math.ceil(l.length / n)); V.apg = Math.min(V.apg || 0, pages - 1);
  const un = f => [...new Set(all.map(a => a[f]).filter(Boolean))].sort();
  return `<div class="bar"><h1>Audit trail</h1></div><div class="row filt"><input type="search" id="auq" placeholder="Search client, physio or detail" value="${esc(V.auq || '')}" aria-label="Search"><select id="auu" aria-label="User">${opt('', 'All users', V.auu || '')}${un('by').map(x => opt(x, x, V.auu)).join('')}</select><select id="aut" aria-label="Action">${opt('', 'All actions', V.aut || '')}${un('ac').map(x => opt(x, x, V.aut)).join('')}</select><label>From <input type="date" id="auf" value="${V.auf || ''}"></label><label>To <input type="date" id="auz" value="${V.auz || ''}"></label></div>
  ${l.length ? `<div class="scroll"><table class="tbl stack"><thead><tr><th>When<th>User<th>Action<th>Client<th>Session<th>Physio<th>Details</tr></thead><tbody>${l.slice(V.apg * n, V.apg * n + n).map(a => `<tr><td>${sTime(a.ts)}<td><b>${esc(a.by)}</b><td>${esc(a.ac)}<td>${a.ref && S.b[a.ref] && !S.b[a.ref].x ? `<button class="lnk" data-a="edit" data-v="${a.ref}">${esc(a.cl)}</button>` : esc(a.cl)}<td>${a.d ? fd(a.d) + (a.t ? ' ' + a.t : '') : ''}<td>${esc(a.py)}<td>${esc(a.det)}</tr>`).join('')}</tbody></table></div><div class="row pg"><button data-a="apg" data-v="-1" ${V.apg ? '' : 'disabled'}>Newer</button><span>Page ${V.apg + 1} of ${pages}, ${l.length} entries</span><button data-a="apg" data-v="1" ${V.apg < pages - 1 ? '' : 'disabled'}>Older</button></div>` : '<p class="empty">Nothing recorded for this choice.</p>'}`;
}

/* ---------- opening screen ---------- */
let idle; const wake = () => { clearTimeout(idle); if (U) idle = setTimeout(signOut, 20 * 60000); };
['click', 'keydown', 'touchstart'].forEach(e => document.addEventListener(e, wake, { passive: true }));
async function signOut() { if (!U) return; audit({ ac: 'Logged out' }); if (store.flush) { await store.flush(); await store.sync(); return location.reload(); } U = null; closeD(); $('#app').hidden = true; gate(); }
const enter = (u, ac) => { U = u; audit({ ac }); try { localStorage.setItem('ab-who', u.id); } catch { } store.begin(); open(); wake(); };
function gate(step, o = {}) {
  const G = $('#gate'), L = users().filter(u => !u.off), set = L.some(u => u.k), has = o.has ?? gate.has; gate.has = has; G.hidden = false; let last = ''; try { last = localStorage.getItem('ab-who') || ''; } catch { }
  const form = (t, body, btn, f, more = '') => { G.innerHTML = `<form class="gate"><img src="logo.png" alt="Anita van der Lingen"><h1>${t}</h1>${body}<button class="pri">${btn}</button><p id="gerr" role="alert"></p>${more}</form>`; $$('input[type=password]', G).length && $('.pri', G).insertAdjacentHTML('beforebegin', '<label class="ck"><input type="checkbox" id="see"> Show what I type</label>'); const see = $('#see'); if (see) see.onchange = () => ['code', 'nc1', 'nc2'].forEach(i => { const e = document.getElementById(i); if (e) e.type = see.checked ? 'text' : 'password'; }); $('form', G).onsubmit = async e => { e.preventDefault(); const b = $('.pri', G), er = $('#gerr'); er.textContent = ''; b.disabled = true; try { await f(); } catch (x) { er.textContent = x.name === 'OperationError' ? 'That code is not right. Check it and try again.' : x.message; } if (b.isConnected) b.disabled = false; }; };
  const who = l => `<label>Your name <select id="gw">${opt('', 'Choose your name', last)}${l.map(u => opt(u.id, u.n, last)).join('')}</select></label>`, me = () => { const u = L.find(x => x.id === $('#gw').value); if (!u) throw Error('Choose your name.'); return u; };
  const choose = (u, raw, ac) => form('Welcome, ' + esc(u.n), `<p>Choose your own access code. You enter it each time you open the app. Keep it to yourself, because bookings are recorded under your name.</p>${codeForm(0, 'Your access code, at least 8 characters')}`, 'Save and open', async () => { const k = await wrap(newCode(), raw); if (has) await store.use(raw); else await store.create(raw); U = userBy(u.id); putUser(u.id, { k, p: null }, 'Access code chosen'); if (store.flush) await store.flush(); enter(userBy(u.id), ac); });
  if (store.old && step !== 'first') { form('Booking calendar', '<p>Each person now has their own profile. Den or Beunda goes first: enter the access code you used until now.</p><label>Access code used until now <input id="code" type="password" autocomplete="current-password"></label>', 'Continue', async () => { await store.openOld($('#code').value); store.old = false; gate('first', { has: false }); }, '<details class="hist" open><summary>Sent a setup file?</summary><p>Choose it here, then pick your name and enter your setup code:</p><input type="file" id="sfile" accept=".json" aria-label="Setup file"></details>'); return sfile(); }
  if (!set) {
    const setup = HOST === 'github' ? '<hr><p><b>Not Den or Beunda?</b> Open the setup file you were sent:</p><input type="file" id="sfile" accept=".json" aria-label="Setup file">' : '';
    form('Booking calendar', `<p>First time here. A full administrator sets up the practice, then gives everyone else a setup code.</p>${who(L.filter(u => u.role === 'full'))}`, 'Set up the practice', async () => { const u = me(); choose(u, rnd(32), 'Practice set up'); }, step === 'first' ? '' : setup);
    return sfile();
  }
  function sfile() { const s = $('#sfile'); if (s) s.onchange = async () => { try { await store.takeSetup(await s.files[0].text()); await store.look(); gate('', { has: true }); } catch (x) { $('#gerr').textContent = x instanceof SyntaxError ? 'That is not a setup file from this app.' : x.message; } }; }
  form('Booking calendar', `${who(L)}<label id="gl">Access code <input id="code" type="password" autocomplete="current-password"></label><p id="gh" class="sub"></p>`, 'Open', async () => {
    const u = me(), c = $('#code').value;
    if (u.k) { const raw = await unwrapTyped(c, u.k); await store.use(raw); const v = userBy(u.id); if (!v || v.off) throw Error('This profile is blocked. Speak to Den or Beunda.'); return enter(v, 'Logged in'); }
    if (u.p) { const raw = await unwrap(cleanSetup(c), u.p); return choose(u, raw, 'Logged in'); }
    throw Error(`${u.n} needs a setup code first. Ask Den, Beunda${u.role === 'user' ? ', Celine or Anita' : ''} to make one on the Users tab.`);
  }, HOST === 'github' ? '<details class="hist" open><summary>Forgot your code, or sent a setup file?</summary><p>Ask Den, Beunda, Celine or Anita to reset your code. Then open the setup file they send you:</p><input type="file" id="sfile" accept=".json" aria-label="Setup file"></details>' : '<p class="sub">Forgot your code? Ask Den, Beunda, Celine or Anita to reset it on the Users tab.</p>'); sfile();
  const hint = () => { const u = L.find(x => x.id === $('#gw').value), n = u && !u.k; $('#gl').firstChild.textContent = n ? 'Setup code ' : 'Access code '; $('#code').type = n || ($('#see') || {}).checked ? 'text' : 'password'; $('#gh').textContent = n ? 'First time: enter the setup code you were given, then choose your own access code.' : ''; }; $('#gw').onchange = hint; hint();
}

/* ---------- start ---------- */
const stop = t => $('#gate').innerHTML = `<div class="gate"><img src="logo.png" alt="Anita van der Lingen"><p>${esc(t)}</p></div>`;
if (HOST === 'claude') { store = claudeStore(); store.start(err => err ? stop(err) : gate('', { has: true })); }
else {
  store = githubStore(); addEventListener('beforeunload', () => U && store.flush());
  if ('serviceWorker' in navigator && location.protocol === 'https:') navigator.serviceWorker.register('sw.js').catch(() => { });
  store.look().then(has => gate('', { has })).catch(() => stop('This browser does not allow the app to keep records. Leave private browsing and open it again.'));
}
