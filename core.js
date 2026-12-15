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
/* After hours = weekends, public holidays, and weekdays before 8:00 or from 17:00, going by the start time. */
function dayKind(d, t) { const w = toD(d).getDay(), m = t ? t2m(t) : 480; return w === 0 || w === 6 || holiday(d) || m < 480 || m >= 1020 ? 'after' : 'normal'; }

/* ---------- state: three collections of records, each {…, u: time changed, x: 1 if deleted} ---------- */
const S = { b: {}, c: {}, i: {}, g: {} };
const cfg = (k, d) => S.g[k] && !S.g[k].x ? S.g[k].v : d;
/* Practice rule: only foreign athletes have an after-hours rate. Every other client pays the normal rate at all hours. */
const foreign = c => /foreign/i.test(c || '');
const services = () => cfg('services', SERVICES).map(s => s.rule === 'normal' && !foreign(s.cat) ? { ...s, rule: 'all', ap: 'All Hours' } : s), physios = () => cfg('physios', []), vatRate = () => cfg('vat', 15);
const live = k => Object.values(S[k]).filter(r => !r.x);
const bookings = () => live('b');
const clients = () => live('c').sort((a, b) => a.n.localeCompare(b.n, undefined, { sensitivity: 'base' }));
const clientBy = n => { const k = key(n), f = fold(n), l = live('c'); return k ? l.find(c => key(c.n) === k) || (f && l.find(c => fold(c.n) === f)) || undefined : undefined; };
/* Clients already listed whose name looks like the typed one: same first name, or a spelling slip. */
function similar(n) { const f = fold(n), a = f.split(' ')[0]; if (f.length < 2) return []; return clients().filter(c => { const g = fold(c.n); return g !== f && (g.split(' ')[0] === a || g.startsWith(f) || (f.length > 3 && lev(f, g) <= (f.length > 6 ? 2 : 1))); }).slice(0, 12); }
const lineSum = b => r2(b.l.reduce((t, l) => t + l.q * l.r, 0));
const due = b => b.st === 'x' ? 0 : num(b.pay);
const out = b => b.st === 'x' ? 0 : r2(num(b.pay) - num(b.pd));
const status = b => b.st === 'x' ? 'cancelled' : out(b) < -.005 ? 'over' : out(b) < .005 ? (num(b.pay) || num(b.pd) ? 'paid' : 'nil') : num(b.pd) > 0 ? 'part' : 'unpaid';
const STN = { cancelled: 'Cancelled', over: 'Overpaid', paid: 'Paid', nil: 'No charge', part: 'Part paid', unpaid: 'Not paid' };
const docOf = (k, r) => k === 'b' ? 'b-' + r.id.slice(0, 6) : k === 'i' ? 'i-' + r.id.slice(0, 6) : k === 'c' ? 'c-' + (parseInt(r.id.slice(-2), 36) % 8) : 'g';

let store, onChange = () => { };
function put(k, recs, at) {                              // save one or more records everywhere; at = 1 for workbook rows, so any later edit wins
  recs = [].concat(recs); const u = at || Date.now();
  recs.forEach(r => { r.u = Math.max(u, ((S[k][r.id] || {}).u || 0) + 1); S[k][r.id] = r; });
  store.save(k, recs); onChange();
}
const setCfg = (id, v, at) => put('g', { id, v }, at);
const drop = (k, r) => put(k, { id: r.id, x: 1, ...(k === 'c' ? { n: r.n } : {}), ...(k === 'b' ? { d: r.d, l: [] } : {}) });
function merge(from) {                                   // newest change of each record wins
  let n = 0;
  for (const k of ['b', 'c', 'i', 'g']) for (const [id, r] of Object.entries(from[k] || {})) {
    if (!r || typeof r !== 'object' || !/^[\w-]+$/.test(id) || r.id !== id) continue;
    if (!S[k][id] || (r.u || 0) > (S[k][id].u || 0)) { S[k][id] = r; n++; }
  }
  return n;
}
const snapshotAll = () => ({ app: 'anita-bookings', v: 1, b: S.b, c: S.c, i: S.i, g: S.g });

/* ---------- storage inside Claude: the artifact's own private database ---------- */
function claudeStore() {
  let db, busy = new Set(), q = {}, fails = 0;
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
    msg: 'Connecting…',
    save(k, recs) {
      if (!db) { state('Not saved – data store not reached yet', 1); }
      for (const r of recs) { const d = docOf(k, r); (q[d] = q[d] || {})[k + ':' + r.id] = r; }
      state('Saving…'); if (db) Object.keys(q).forEach(flush);
    },
    retry() { fails = 0; Object.keys(q).forEach(flush); },
    async start(ready) {
      db = window.claude && await window.claude.use('db');
      if (!db) return ready('This view cannot reach the app’s data. Open the app signed in to claude.ai.');
      let first = true;
      try { const r = await fetch('seed.json'); if (r.ok) merge(await r.json()); else throw 0; } catch { setTimeout(() => toast('The client list could not be read. Reload the app.', 1), 500); }   // the practice's workbook; saved changes are laid over it
      const timer = setTimeout(() => state('Data not reached yet – still trying', 1), 10000);
      db.collection('vital').onSnapshot(snap => {
        const f = { b: {}, c: {}, i: {}, g: {} };
        snap.docs.forEach(d => Object.entries(d.data().r || {}).forEach(([p, r]) => { if (f[p[0]]) f[p[0]][p.slice(2)] = JSON.parse(JSON.stringify(r)); }));
        const n = merge(f);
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
async function seal(obj, k) {
  const iv = crypto.getRandomValues(new Uint8Array(12));
  const z = await pipe(new TextEncoder().encode(JSON.stringify(obj)), new CompressionStream('gzip'));
  return { v: 1, salt: b64(k.salt), iv: b64(iv), data: b64(new Uint8Array(await crypto.subtle.encrypt({ name: 'AES-GCM', iv }, k.key, z))) };
}
async function unseal(box, k) {
  const z = new Uint8Array(await crypto.subtle.decrypt({ name: 'AES-GCM', iv: unb64(box.iv) }, k.key, unb64(box.data)));
  return JSON.parse(new TextDecoder().decode(await pipe(z, new DecompressionStream('gzip'))));
}
const idb = (mode, f) => new Promise((ok, no) => {
  const o = indexedDB.open('anita-bookings', 1); o.onupgradeneeded = () => o.result.createObjectStore('s'); o.onerror = () => no(o.error);
  o.onsuccess = () => { const t = o.result.transaction('s', mode), r = f(t.objectStore('s')); t.oncomplete = () => { ok(r.result); o.result.close(); }; t.onerror = () => no(t.error); };
});
function githubStore() {
  let k, dev = {}, code = '', tSave, tSync, syncing = false, again = false, dirty = false;
  const state = (t, bad) => { store.msg = t; store.bad = !!bad; syncLabel(); };
  const writeLocal = async () => { const bs = await seal({ ...snapshotAll(), dev }, k), bd = JSON.stringify(bs); await idb('readwrite', s => s.put(bd, 'box')); };
  const api = (opt = {}) => fetch(`https://api.github.com/repos/${dev.repo}/contents/bookings.enc.json`, { cache: 'no-store', ...opt, headers: { Authorization: 'Bearer ' + dev.token, Accept: 'application/vnd.github+json', ...(opt.headers || {}) } });
  const self = {
    msg: 'Locked',
    get dev() { return dev; },
    hasLocal: () => idb('readonly', s => s.get('box')),
    async unlock(c) {
      const t = JSON.parse(await self.hasLocal()); const kk = { salt: unb64(t.salt) }; kk.key = await deriveKey(c, kk.salt);
      const o = await unseal(t, kk); k = kk; code = c; dev = o.dev || {}; merge(o); state('Saved on this device'); self.begin();
    },
    async create(c) { const kk = { salt: crypto.getRandomValues(new Uint8Array(16)) }; kk.key = await deriveKey(c, kk.salt); k = kk; code = c; await writeLocal(); state('Saved on this device'); },
    begin() { self.sync(); setInterval(() => document.visibilityState === 'visible' && self.sync(), 60000); addEventListener('online', () => self.sync()); },
    save() { dirty = true; state('Saving…'); clearTimeout(tSave); tSave = setTimeout(self.flush, 250); clearTimeout(tSync); tSync = setTimeout(() => self.sync(), 4000); },
    async flush() { try { await writeLocal(); state(dev.repo ? 'Saved here, sync waiting' : 'Saved on this device'); } catch (e) { state('Not saved on this device: ' + e.message, 1); } },
    retry() { self.flush().then(() => self.sync()); },
    async connect(repo, token) {
      const r = await fetch('https://api.github.com/repos/' + repo, { headers: { Authorization: 'Bearer ' + token } });
      if (!r.ok) throw Error(r.status === 404 ? 'Repository not found with this key.' : 'GitHub refused the key (' + r.status + ').');
      const j = await r.json(); if (!j.private) throw Error('That repository is public. Client records may only go to a private repository.');
      dev = { repo, token }; dirty = true; await writeLocal(); await self.sync(true);
    },
    async disconnect() { dev = {}; await writeLocal(); state('Saved on this device'); },
    async sync(loud) {
      if (!dev.repo || !k) return; if (syncing) { again = true; return; } syncing = true;
      try {
        for (let n = 0; n < 4; n++) {
          let g = await api(), sha;
          if (g.status === 200) {
            const j = await g.json(); sha = j.sha;
            const raw = j.content ? new TextDecoder().decode(unb64(j.content)) : await (await api({ headers: { Accept: 'application/vnd.github.raw+json' } })).text();
            const box = JSON.parse(raw); let kk = k;
            if (box.salt !== b64(k.salt)) { kk = { salt: unb64(box.salt) }; kk.key = await deriveKey(code, kk.salt); }
            let o; try { o = await unseal(box, kk); } catch { throw Error('The shared data uses a different access code. Log out, and use the practice’s code on every device.'); }
            k = kk; if (merge(o)) onChange();
            const mine = ['b', 'c', 'i', 'g'].some(c => Object.values(S[c]).some(r => !(o[c] || {})[r.id] || o[c][r.id].u < r.u));
            await writeLocal(); if (!mine) { dirty = false; state('Synced ' + new Date().toTimeString().slice(0, 5)); break; }
          } else if (g.status !== 404) throw Error(g.status === 401 ? 'GitHub access key expired or refused' : 'GitHub answered ' + g.status);
          const body = JSON.stringify(await seal(snapshotAll(), k));
          const p = await api({ method: 'PUT', body: JSON.stringify({ message: 'Update bookings', content: b64(new TextEncoder().encode(body)), ...(sha ? { sha } : {}) }) });
          if (p.ok) { dirty = false; state('Synced ' + new Date().toTimeString().slice(0, 5)); break; }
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
const lib = f => libs[f] = libs[f] || new Promise((ok, no) => { const s = document.createElement('script'); s.src = 'vendor/' + f; s.onload = ok; s.onerror = () => { delete libs[f]; no(Error('Could not load ' + f)); }; document.head.append(s); });
