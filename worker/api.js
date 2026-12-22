// TCK Wholesale API — Cloudflare Worker + D1 (binding DB).
// Secrets: GAS_URL = Apps Script web app /exec URL, GAS_KEY = Script property API_KEY (also authenticates Apps Script → /sync/*).
// Apps Script reads the source price sheet twice a day and pushes it here (/sync/cards, /sync/commit), and mirrors
// partners / requests / acquisitions to the private spreadsheet from /sync/dump after every change.
const ORIGIN = 'https://m0ch4771.github.io';
// The employee buyback site (no sign-in) may call only these two actions: list wanted cards and record 素体 purchases.
const STAFF_ORIGIN = 'https://mocha0908.github.io';
const STAFF_ACTIONS = new Set(['sotaiList', 'sotaiRecord', 'deskList', 'deskRecord','deskStatus']);
const STAFF_RECORD_LIMIT = 60; // records per IP per 10 minutes
const STAFF_QTY_MAX = 100; // cards per record
const DEFAULT_FEE_PCT = 3;
const SESSION_MS = 24 * 60 * 60 * 1000;
const PART_SIZE = 4000; // cards per public catalog part (each part stays well below D1's 2 MB value limit)
const UNLIMITED_JA = '無制限', STATUS_JA = { ACTIVE: '有効', PAUSED: '一時停止', CANCELLED: 'キャンセル' };
const MUTATIONS = new Set(['submitRequests', 'updateRequest', 'recordAcquisition', 'deleteAcquisition', 'sotaiRecord', 'savePartner', 'raiseMax', 'saveSettings', 'adjustRates', 'decideSignup', 'setStaff', 'markAcquisitions']);

const SCHEMA = [
  'CREATE TABLE IF NOT EXISTS staff_receipts(id TEXT PRIMARY KEY, fp TEXT NOT NULL, reply TEXT NOT NULL, created TEXT NOT NULL)',
  'CREATE TABLE IF NOT EXISTS staff_sheet_ops(id TEXT PRIMARY KEY, fp TEXT NOT NULL, started INTEGER NOT NULL, state TEXT NOT NULL)',
  'CREATE TABLE IF NOT EXISTS staff_guard(ok INTEGER NOT NULL CHECK(ok=1))',
  `CREATE TABLE IF NOT EXISTS meta(key TEXT PRIMARY KEY, value TEXT)`,
  `CREATE TABLE IF NOT EXISTS blobs(key TEXT PRIMARY KEY, value TEXT)`,
  `CREATE TABLE IF NOT EXISTS cards(id TEXT PRIMARY KEY, name TEXT, number TEXT, set_code TEXT, rarity TEXT, image TEXT, base INTEGER, removed INTEGER NOT NULL DEFAULT 0)`,
  `CREATE TABLE IF NOT EXISTS price_log(card_id TEXT NOT NULL, slot TEXT NOT NULL, base INTEGER, prev INTEGER, PRIMARY KEY(card_id, slot))`,
  `CREATE INDEX IF NOT EXISTS price_log_slot ON price_log(slot)`,
  `CREATE TABLE IF NOT EXISTS partners(id TEXT PRIMARY KEY, name TEXT, hash TEXT, rates TEXT, active INTEGER, default_max TEXT, fee_pct REAL, updated_at TEXT)`,
  `CREATE TABLE IF NOT EXISTS requests(id TEXT PRIMARY KEY, partner_id TEXT, card_id TEXT, name TEXT, number TEXT, set_code TEXT, quantity INTEGER, max_spec TEXT, status TEXT, created_at TEXT, updated_at TEXT, over_since TEXT)`,
  `CREATE INDEX IF NOT EXISTS requests_partner ON requests(partner_id)`,
  `CREATE TABLE IF NOT EXISTS acquisitions(id TEXT PRIMARY KEY, request_id TEXT, qty INTEGER, unit INTEGER, at TEXT, fee_pct REAL)`,
  `CREATE INDEX IF NOT EXISTS acquisitions_request ON acquisitions(request_id)`,
  `CREATE TABLE IF NOT EXISTS favorites(partner_id TEXT, card_id TEXT, active INTEGER, updated_at TEXT, PRIMARY KEY(partner_id, card_id))`,
  `CREATE TABLE IF NOT EXISTS staff(id TEXT PRIMARY KEY, name TEXT, hash TEXT, active INTEGER NOT NULL DEFAULT 1, updated_at TEXT)`,
  `CREATE TABLE IF NOT EXISTS signups(id TEXT PRIMARY KEY, kind TEXT, name TEXT, hash TEXT, contact TEXT, note TEXT, created_at TEXT)`,
  `CREATE TABLE IF NOT EXISTS sessions(key TEXT PRIMARY KEY, account TEXT, credential TEXT, expires_at INTEGER)`,
  `CREATE TABLE IF NOT EXISTS fails(key TEXT PRIMARY KEY, n INTEGER, expires_at INTEGER)`
];
let schemaReady = null;
// Columns added after the first release. ALTER fails when the column exists, which is fine.
const COLUMNS = ['ALTER TABLE cards ADD COLUMN reg TEXT', 'ALTER TABLE partners ADD COLUMN filter TEXT', 'ALTER TABLE partners ADD COLUMN created_at TEXT', 'ALTER TABLE acquisitions ADD COLUMN settled_at TEXT', 'ALTER TABLE acquisitions ADD COLUMN delivered_at TEXT'];
function ensureSchema(env) { return schemaReady ||= env.DB.batch(SCHEMA.map(s => env.DB.prepare(s))).then(() => Promise.all(COLUMNS.map(c => env.DB.prepare(c).run().catch(() => null)))).then(() => env.DB.prepare('UPDATE partners SET created_at=COALESCE(MIN((SELECT MIN(created_at) FROM requests r WHERE r.partner_id=partners.id), updated_at), updated_at) WHERE created_at IS NULL').run()).catch(e => { schemaReady = null; throw e }) }

// ---------- small helpers ----------
class UserError extends Error {}
const fail = msg => { throw new UserError(msg) };
const PUBLIC_ERRORS = new Set(['Invalid credentials.', 'Try again later.', 'Invalid ID.', 'Enter your name.', 'Enter contact details.', 'That ID is already in use.', 'Too many applications.', 'Owner access required.', 'Application not found.', 'Sign in again.', 'Account disabled.', 'Enter a valid positive integer.', 'At least one rate is required.', 'Rates must begin at 0 with increasing minimum prices and 0–1000% markup.', 'Partner access required.', 'Invalid request.', 'Card unavailable. Refresh the catalog.', 'Request not found.', 'Request is closed.', 'Quantity cannot be below collected quantity.', 'Invalid status.', 'Request is not active.', 'Quantity exceeds request.', 'Price exceeds maximum.', 'Invalid partner ID.', 'Enter partner name.', 'Password must have at least 8 characters.', 'Password too long.', 'Enter a valid percentage.', 'Enter a valid maximum price.', 'Enter a valid default.', 'Daily write limit.', 'Invalid markup.', 'The cap must be at least the follow percentage.', 'Record not found.', 'Catalog unavailable.', 'Catalog refresh failed.']);
const enc = new TextEncoder();
const b64url = buf => btoa(String.fromCharCode(...new Uint8Array(buf))).replace(/\+/g, '-').replace(/\//g, '_');
const sha = async s => b64url(await crypto.subtle.digest('SHA-256', enc.encode(s)));
function eq(a, b) { a = String(a); b = String(b); let v = a.length ^ b.length; for (let i = 0; i < Math.max(a.length, b.length); i++) v |= (a.charCodeAt(i) || 0) ^ (b.charCodeAt(i) || 0); return v === 0 }
async function hmac(pepper, value) { const k = await crypto.subtle.importKey('raw', enc.encode(pepper), { name: 'HMAC', hash: 'SHA-256' }, false, ['sign']); return b64url(await crypto.subtle.sign('HMAC', k, enc.encode(value))) }
const uuid = () => crypto.randomUUID();
const nowIso = () => new Date().toISOString();
function jst(d = new Date()) { const j = new Date(d.getTime() + 9 * 3600000); return { date: j.toISOString().slice(0, 10), hour: j.getUTCHours(), month: j.toISOString().slice(0, 7) } }
// Price slots start at 03:00 and 15:00 JST (00:00 / 12:00 before 2026-12-09); labels sort in time order.
function slotOf(d = new Date()) { const j = jst(new Date(d.getTime() - 3 * 3600000)); return j.date + (j.hour < 12 ? ' 03:00' : ' 15:00') }
function recentSlots(current, count) { const out = []; let t = Date.parse(current.replace(' ', 'T') + ':00+09:00'); for (let i = 0; i < count; i++) { t -= 12 * 3600000; const j = new Date(t + 9 * 3600000).toISOString(); out.push(j.slice(0, 10) + ' ' + j.slice(11, 16)) } return out.reverse() }
function ipBucket(ip) {
  ip = String(ip || '').trim().toLowerCase();
  if (!/^[0-9a-f:.]{2,45}$/.test(ip)) return 'unknown';
  if (!ip.includes(':')) return ip;
  const [head, tail] = ip.split('::'), h = head ? head.split(':') : [], t = tail === undefined ? [] : tail ? tail.split(':') : [];
  const full = tail === undefined ? h : [...h, ...Array(Math.max(0, 8 - h.length - t.length)).fill('0'), ...t];
  return full.slice(0, 4).map(x => x.replace(/^0+(?=.)/, '') || '0').join(':') + '::/64';
}
function posInt(v, max = 100000000) { const n = Number(v); if (!Number.isSafeInteger(n) || n < 1 || n > max) fail('Enter a valid positive integer.'); return n }
function feePct(v) { if (v === '' || v == null) return DEFAULT_FEE_PCT; const n = Number(v); return Number.isFinite(n) && n >= 0 && n <= 100 ? n : DEFAULT_FEE_PCT }

// ---------- markup rates and prices (same rules as before) ----------
function rates_(v) { if (!Array.isArray(v) || !v.length || v.length > 20) fail('At least one rate is required.'); const a = v.map(x => ({ min: Number(x.min), pct: Number(x.pct) })); if (a[0].min !== 0 || a.some((x, i) => !Number.isSafeInteger(x.min) || x.min < 0 || !Number.isFinite(x.pct) || x.pct < 0 || x.pct > 1000 || i && x.min <= a[i - 1].min)) fail('Rates must begin at 0 with increasing minimum prices and 0–1000% markup.'); return a }
function parseRates(v) {
  if (Array.isArray(v)) return rates_(v);
  const s = String(v ?? '').trim();
  if (!s) throw Error('empty');
  if (s.startsWith('[')) return rates_(JSON.parse(s));
  if (/^\d+(?:\.\d+)?\s*[%％]?$/.test(s)) return rates_([{ min: 0, pct: Number(s.replace(/[%％]/, '')) }]);
  return rates_(s.split(/[,、\n]+/).map(x => x.trim()).filter(Boolean).map(x => { const m = x.match(/^([\d,]+)\s*[:：]\s*(\d+(?:\.\d+)?)\s*[%％]?$/); if (!m) throw Error('format'); return { min: Number(m[1].replace(/,/g, '')), pct: Number(m[2]) } }));
}
function ratesOrNull(v) { try { return parseRates(v) } catch { return null } }
function formatRates(rates) { return rates.length === 1 ? String(rates[0].pct) : rates.map(r => r.min + ':' + r.pct).join(', ') }
function price(base, rates) { let rate = rates[0].pct; for (const r of rates) if (base >= r.min) rate = r.pct; const p = base * (1 + rate / 100); const unit = p >= 10000 ? 1000 : p >= 1000 ? 100 : p >= 100 ? 10 : 1; const rounded = Math.ceil((p - 1e-8) / unit) * unit; const next = rounded >= 10000 ? 1000 : rounded >= 1000 ? 100 : rounded >= 100 ? 10 : 1; return Math.ceil(rounded / next) * next }
function niceCeil(x) { const unit = x >= 10000 ? 1000 : x >= 1000 ? 100 : x >= 100 ? 10 : 1; return Math.ceil((x - 1e-8) / unit) * unit }
function pct_(v) { const n = Number(v); if (!Number.isFinite(n) || n < 0 || n > 1000 || Math.round(n * 10) !== n * 10) fail('Enter a valid percentage.'); return n }
function maxInput(v) {
  if (v && typeof v === 'object') {
    if (v.mode === 'none') return { mode: 'none' };
    if (v.mode === 'follow') return { mode: 'follow', pct: pct_(v.pct), cap: posInt(v.cap) };
    if (v.mode === 'fixed') return { mode: 'fixed', max: posInt(v.max) };
    fail('Enter a valid maximum price.');
  }
  const s = String(v ?? '').trim();
  if (/^(上限なし|なし|no\s*limit|none|unlimited)$/i.test(s)) return { mode: 'none' };
  const f = s.match(/^\+?\s*(\d+(?:\.\d+)?)\s*[%％]\s*(?:[（(]|\/|,|、)?\s*(?:最大|上限|cap|max)?\s*[¥￥]?\s*([\d,]+)\s*(?:円)?\s*[)）]?$/i);
  if (f) return { mode: 'follow', pct: pct_(f[1]), cap: posInt(f[2].replace(/,/g, '')) };
  return { mode: 'fixed', max: posInt(typeof v === 'number' ? v : s.replace(/[¥￥,\s円]/g, '')) };
}
function maxSpec(v) { try { return maxInput(typeof v === 'string' && v.startsWith('{') ? JSON.parse(v) : v) } catch { return null } }
function maxText(spec) { return spec.mode === 'fixed' ? spec.max : spec.mode === 'none' ? '上限なし' : '+' + spec.pct + '%（最大¥' + spec.cap.toLocaleString('ja-JP') + '）' }
function effectiveMax(spec, current) { if (!spec) return 0; if (spec.mode === 'none') return Infinity; if (spec.mode === 'fixed') return spec.max; return current == null ? spec.cap : Math.min(spec.cap, niceCeil(current * (1 + spec.pct / 100))) }
function parseDefault(v) {
  const s = String(v ?? '').trim();
  if (!s) return { mode: 'fixed', pct: 0 };
  if (/^(上限なし|なし|none|no\s*limit)$/i.test(s)) return { mode: 'none' };
  let m = s.match(/^(?:金額|fixed)?\s*\+?\s*(\d+(?:\.\d+)?)\s*[%％]$/i); if (m) return { mode: 'fixed', pct: pct_(m[1]) };
  m = s.match(/^(?:追従|follow)\s*\+?\s*(\d+(?:\.\d+)?)\s*[%％]\s*[（(]?\s*(?:最大|cap|max)\s*\+?\s*(\d+(?:\.\d+)?)\s*[%％]\s*[)）]?$/i);
  if (m) { const pct = pct_(m[1]), capPct = pct_(m[2]); if (capPct < pct) fail('The cap must be at least the follow percentage.'); return { mode: 'follow', pct, capPct } }
  fail('Enter a valid default.');
}
function defaultInput(v) {
  if (!v || typeof v !== 'object') fail('Enter a valid default.');
  if (v.mode === 'none') return { mode: 'none' };
  if (v.mode === 'fixed') return { mode: 'fixed', pct: pct_(v.pct) };
  if (v.mode === 'follow') { const pct = pct_(v.pct), capPct = pct_(v.capPct); if (capPct < pct) fail('The cap must be at least the follow percentage.'); return { mode: 'follow', pct, capPct } }
  fail('Enter a valid default.');
}
function defaultText(d) { return d.mode === 'none' ? '上限なし' : d.mode === 'fixed' ? '金額 +' + d.pct + '%' : '追従 +' + d.pct + '%（最大 +' + d.capPct + '%）' }
function specFromDefault(d, current) { if (d.mode === 'none') return { mode: 'none' }; if (d.mode === 'fixed') return { mode: 'fixed', max: niceCeil(current * (1 + d.pct / 100)) }; return { mode: 'follow', pct: d.pct, cap: niceCeil(current * (1 + d.capPct / 100)) } }
// Per-partner catalog filter: base price range (source column 買取価格), rarities (レアリティ) and regulation blocks
// (レギュレーションブロック). An empty part means "all"; null means no filter.
function filterInput(v) {
  if (v == null || v === '') return null;
  if (typeof v !== 'object' || Array.isArray(v)) fail('Invalid request.');
  const num = x => { if (x === '' || x == null) return null; const n = Number(x); if (!Number.isSafeInteger(n) || n < 0 || n > 1e9) fail('Enter a valid positive integer.'); return n };
  const list = x => { if (x == null) return []; if (!Array.isArray(x) || x.length > 300) fail('Invalid request.'); return [...new Set(x.map(y => String(y).slice(0, 100)))].sort() };
  const f = { min: num(v.min), max: num(v.max), rarities: list(v.rarities), regs: list(v.regs) };
  if (f.min != null && f.max != null && f.min > f.max) fail('Invalid request.');
  return f.min == null && f.max == null && !f.rarities.length && !f.regs.length ? null : f;
}
function parseFilter(t) { try { return t ? filterInput(JSON.parse(t)) : null } catch { return null } }
function allowed(f, base, rarity, reg) { return !f || ((f.min == null || base >= f.min) && (f.max == null || base <= f.max) && (!f.rarities.length || f.rarities.includes(rarity || '')) && (!f.regs.length || f.regs.includes(reg || ''))) }
function filterSql(f) {
  if (!f) return { sql: '1', args: [] };
  const w = [], a = [];
  if (f.min != null) { w.push('base>=?'); a.push(f.min) }
  if (f.max != null) { w.push('base<=?'); a.push(f.max) }
  if (f.rarities.length) { w.push("COALESCE(rarity,'') IN (SELECT value FROM json_each(?))"); a.push(JSON.stringify(f.rarities)) }
  if (f.regs.length) { w.push("COALESCE(reg,'') IN (SELECT value FROM json_each(?))"); a.push(JSON.stringify(f.regs)) }
  return { sql: w.join(' AND ') || '1', args: a };
}
function buyCap(maximum, rates) { let best = 0; for (let i = 0; i < rates.length; i++) { let lo = Math.max(1, rates[i].min), hi = Math.min(maximum, i + 1 < rates.length ? rates[i + 1].min - 1 : maximum); while (lo <= hi) { const mid = Math.floor((lo + hi) / 2); if (price(mid, rates) <= maximum) { best = Math.max(best, mid); lo = mid + 1 } else hi = mid - 1 } } return best }

// ---------- data access ----------
const all = async (env, sql, ...args) => (await env.DB.prepare(sql).bind(...args).all()).results;
const first = (env, sql, ...args) => env.DB.prepare(sql).bind(...args).first();
const run = (env, sql, ...args) => env.DB.prepare(sql).bind(...args).run();
async function getMeta(env, keys) { const rows = await all(env, `SELECT key, value FROM meta WHERE key IN (${keys.map(() => '?').join(',')})`, ...keys); const m = {}; for (const r of rows) m[r.key] = r.value; return m }
const setMeta = (env, key, value) => env.DB.prepare('INSERT INTO meta(key,value) VALUES(?,?) ON CONFLICT(key) DO UPDATE SET value=excluded.value').bind(key, value == null ? null : String(value));

// ---------- accounts and sessions ----------
async function login(env, req, id, password) {
  id = String(id || '').trim().toLowerCase();
  if (!/^[a-z0-9_-]{1,40}$/.test(id) || typeof password !== 'string' || password.length > 256) fail('Invalid credentials.');
  const ip = ipBucket(req.ip), kId = 'fail:' + id + ':' + ip, kIp = 'failip:' + ip, now = Date.now();
  const fails = await all(env, 'SELECT key, n FROM fails WHERE key IN (?,?) AND expires_at > ?', kId, kIp, now);
  const nId = fails.find(f => f.key === kId)?.n || 0, nIp = fails.find(f => f.key === kIp)?.n || 0;
  if (nId >= 8 || nIp >= 30) fail('Try again later.');
  const m = await getMeta(env, ['pepper', 'admin_id', 'admin_hash']);
  const adminId = /^[a-z0-9_-]{1,40}$/.test(m.admin_id || '') ? m.admin_id : 'admin', admin = id === adminId;
  const partner = admin ? null : await first(env, 'SELECT * FROM partners WHERE id=? AND active=1', id);
  const staff = admin || partner ? null : await first(env, 'SELECT * FROM staff WHERE id=? AND active=1', id);
  const expected = admin ? m.admin_hash : partner?.hash ?? staff?.hash;
  if (!m.pepper || !expected || !eq(expected, await hmac(m.pepper, (admin ? 'admin' : id) + '\n' + password))) {
    const exp = now + 900000, up = 'INSERT INTO fails(key,n,expires_at) VALUES(?,1,?) ON CONFLICT(key) DO UPDATE SET n=CASE WHEN fails.expires_at>? THEN fails.n+1 ELSE 1 END, expires_at=excluded.expires_at';
    await env.DB.batch([env.DB.prepare(up).bind(kId, exp, now), env.DB.prepare(up).bind(kIp, exp, now)]);
    fail('Invalid credentials.');
  }
  const token = uuid() + uuid(), expiresAt = now + SESSION_MS;
  await env.DB.batch([
    env.DB.prepare('DELETE FROM fails WHERE key=? OR expires_at<?').bind(kId, now),
    env.DB.prepare('DELETE FROM sessions WHERE expires_at<?').bind(now),
    env.DB.prepare('INSERT INTO sessions(key,account,credential,expires_at) VALUES(?,?,?,?)').bind(await sha(token), id, expected, expiresAt)]);
  return { token, role: admin || staff ? 'admin' : 'partner', owner: Boolean(admin || staff), name: admin ? 'Administrator' : (partner || staff).name, accountId: id, expiresAt };
}
async function auth(env, token, admin = false) {
  if (typeof token !== 'string' || !/^[-a-f0-9]{72}$/.test(token)) fail('Sign in again.');
  const key = await sha(token);
  const s = await first(env, 'SELECT * FROM sessions WHERE key=?', key);
  if (!s || s.expires_at <= Date.now()) { if (s) await run(env, 'DELETE FROM sessions WHERE key=?', key); fail('Sign in again.') }
  const m = await getMeta(env, ['admin_id', 'admin_hash']), adminId = /^[a-z0-9_-]{1,40}$/.test(m.admin_id || '') ? m.admin_id : 'admin';
  if (s.account === adminId) {
    if (!eq(s.credential, m.admin_hash)) { await run(env, 'DELETE FROM sessions WHERE key=?', key); fail('Sign in again.') }
    return { id: adminId, admin: true, owner: true, deskManager:true };
  }
  const p = await first(env, 'SELECT * FROM partners WHERE id=? AND active=1', s.account);
  if (!p) {
    const st = await first(env, 'SELECT * FROM staff WHERE id=? AND active=1', s.account);
    if (st && eq(s.credential, st.hash)) return { id: st.id, name: st.name, admin: true, owner: true };
    await run(env, 'DELETE FROM sessions WHERE key=?', key); fail(st ? 'Sign in again.' : 'Account disabled.');
  }
  if (admin) fail('Sign in again.');
  if (!eq(s.credential, p.hash)) { await run(env, 'DELETE FROM sessions WHERE key=?', key); fail('Sign in again.') }
  const rates = ratesOrNull(p.rates); if (!rates) fail('Account disabled.');
  return { id: p.id, name: p.name, rates, ratesText: p.rates, defaultMax: p.default_max, filter: parseFilter(p.filter), filterText: p.filter || '', admin: false };
}
async function owner(env, token) { const u = await auth(env, token, true); if (!u.owner) fail('Owner access required.'); return u }
async function partnerOnly(env, token) { const u = await auth(env, token); if (u.admin) fail('Partner access required.'); return u }
async function logout(env, token) { if (typeof token === 'string' && /^[-a-f0-9]{72}$/.test(token)) await run(env, 'DELETE FROM sessions WHERE key=?', await sha(token)) }

// ---------- catalog and prices ----------
async function catalogState(env) { const m = await getMeta(env, ['version', 'slot', 'from_slot', 'count']); if (!m.version) fail('Catalog unavailable.'); return m }
const priceMemo = new Map(); // per isolate: version|rates|filter -> "p1,p2,..."
const ATTRS_SQL = "SELECT COALESCE(group_concat(COALESCE(rarity,'') || char(31) || COALESCE(reg,''), char(30) ORDER BY id),'') v FROM cards WHERE removed=0";
async function pricesCsv(env, version, ratesText, rates, filter = null) {
  const filterText = filter ? JSON.stringify(filter) : '';
  const key = version + '|' + ratesText + '|' + filterText;
  if (priceMemo.has(key)) return priceMemo.get(key);
  // Computed once per price update, markup and filter, then kept in D1 so later sign-ins only read it.
  // Cards outside the partner's filter get 0, which the site leaves out of the catalog.
  const blobKey = 'prices:' + version + ':' + (await sha(ratesText + (filterText ? '\n' + filterText : ''))).slice(0, 16);
  const [saved, row, attrRow] = await env.DB.batch([env.DB.prepare('SELECT value FROM blobs WHERE key=?').bind(blobKey), env.DB.prepare('SELECT value FROM blobs WHERE key=? AND NOT EXISTS (SELECT 1 FROM blobs WHERE key=?)').bind('bases:' + version, blobKey), env.DB.prepare('SELECT value FROM blobs WHERE key=?1 AND ?3 AND NOT EXISTS (SELECT 1 FROM blobs WHERE key=?2)').bind('attrs:' + version, blobKey, filter ? 1 : 0)]);
  let csv = saved.results[0]?.value;
  if (csv == null) {
    const bases = row.results[0]?.value; if (bases == null) fail('Catalog unavailable.');
    const list = bases ? bases.split(',') : [], out = new Array(list.length);
    let attrs = null;
    if (filter) {
      let a = attrRow.results[0]?.value;
      if (a == null) { a = (await first(env, ATTRS_SQL))?.v ?? ''; await run(env, 'INSERT OR REPLACE INTO blobs(key,value) VALUES(?,?)', 'attrs:' + version, a) }
      attrs = a ? a.split('\x1e') : [];
      if (attrs.length !== list.length) fail('Catalog unavailable.');
    }
    for (let i = 0; i < list.length; i++) {
      const b = +list[i];
      if (attrs) { const [r, g] = attrs[i].split('\x1f'); if (!allowed(filter, b, r, g)) { out[i] = 0; continue } }
      out[i] = price(b, rates);
    }
    csv = out.join(',');
    await run(env, 'INSERT OR REPLACE INTO blobs(key,value) VALUES(?,?)', blobKey, csv);
  }
  if (priceMemo.size > 20) priceMemo.clear();
  priceMemo.set(key, csv); return csv;
}
// Responses carrying a long price list are assembled as text to keep CPU time low.
const RAW = Symbol('raw');
async function pricesResult(env, ratesText, rates, filter, extra = {}) {
  const m = await catalogState(env), csv = await pricesCsv(env, m.version, ratesText, rates, filter);
  return { [RAW]: JSON.stringify({ ...extra, version: m.version, slot: m.slot }).slice(0, -1) + ',"prices":[' + csv + ']}' };
}
async function getPrices(env, token) { const u = await partnerOnly(env, token); return pricesResult(env, u.ratesText, u.rates, u.filter) }
async function previewPrices(env, token, partnerId) {
  await auth(env, token, true);
  const p = await first(env, 'SELECT rates, filter FROM partners WHERE id=?', String(partnerId)); if (!p) fail('Request not found.');
  const rates = ratesOrNull(p.rates); if (!rates) fail('Rates must begin at 0 with increasing minimum prices and 0–1000% markup.');
  return pricesResult(env, p.rates, rates, parseFilter(p.filter));
}
async function publicCatalog(env, request, origin) {
  const m = await getMeta(env, ['version']), h = { ...corsHeaders(origin), 'Content-Type': 'application/json; charset=utf-8', 'Cache-Control': 'no-cache', ETag: '"' + (m.version || 'none') + '"' };
  if (!m.version) return new Response('{"version":null,"cards":[]}', { status: 200, headers: h });
  // Cloudflare compresses the response and weakens the ETag (W/"…"), so compare without the W/ prefix.
  if ((request.headers.get('If-None-Match') || '').split(',').some(t => t.trim().replace(/^W\//, '') === h.ETag)) return new Response(null, { status: 304, headers: h });
  const parts = await all(env, 'SELECT value FROM blobs WHERE key LIKE ? ORDER BY key', 'cat:' + m.version + ':%');
  const body = '{"version":' + JSON.stringify(m.version) + ',"cards":[' + parts.map(p => p.value.slice(1, -1)).filter(Boolean).join(',') + ']}';
  return new Response(body, { status: 200, headers: h });
}
function statusOf(m) { const current = slotOf(); let error = null, exportError = null; try { error = JSON.parse(m.catalog_error || 'null') } catch { } try { exportError = JSON.parse(m.export_error || 'null') } catch { } return { slot: m.slot || '', current, count: Number(m.count || 0), upToDate: m.slot >= current, error, syncedAt: m.synced_at || '', exportAt: m.export_at || '', exportError } }
async function catalogStatus(env, token) { await auth(env, token, true); return { ...statusOf(await getMeta(env, ['slot', 'count', 'synced_at', 'catalog_error', 'export_at', 'export_error'])), writes: { used: await writesToday(env), limit: writeLimit(env) } } }
async function refreshCatalog(env, token) {
  await auth(env, token, true);
  const r = await callGas(env, 'refreshCatalog', []);
  if (!r?.ok) fail('Catalog refresh failed.');
  return statusOf(await getMeta(env, ['slot', 'count', 'synced_at', 'catalog_error', 'export_at', 'export_error']));
}
async function callGas(env, action, args, timeoutMs = 120000) {
  if (!env.GAS_URL || !env.GAS_KEY) return null;
  const r = await fetch(env.GAS_URL, { method: 'POST', headers: { 'Content-Type': 'application/json' }, body: JSON.stringify({ action, args, key: env.GAS_KEY }), redirect: 'follow', signal: AbortSignal.timeout(timeoutMs) });
  try { return await r.json() } catch { return null }
}

// Test accounts (default: the partner ID "test"; override with the TEST_PARTNER_IDS variable, comma separated).
// They are left out of every total: dashboard, fees, per-card aggregation and the acquisitions list (unless asked for).
const isTestId = (env, id) => String(env.TEST_PARTNER_IDS || 'test').split(',').map(x => x.trim()).filter(Boolean).includes(String(id));

// ---------- requests ----------
async function requestData(env, u, ctx, onlyIds = null) {
  const where = u.admin ? '' : ' WHERE partner_id=?1', args = u.admin ? [] : [u.id];
  const [req, acq, partners, cards] = await env.DB.batch([
    env.DB.prepare('SELECT * FROM requests' + where + ' ORDER BY created_at').bind(...args),
    env.DB.prepare('SELECT * FROM acquisitions' + (u.admin ? '' : ' WHERE request_id IN (SELECT id FROM requests WHERE partner_id=?1)') + ' ORDER BY at').bind(...args),
    env.DB.prepare(u.admin ? 'SELECT * FROM partners' : 'SELECT * FROM partners WHERE 0').bind(),
    env.DB.prepare('SELECT id, base, image, rarity FROM cards WHERE removed=0 AND id IN (SELECT card_id FROM requests' + where + ')').bind(...args)]);
  const acqBy = new Map(); for (const a of acq.results) { if (!acqBy.has(a.request_id)) acqBy.set(a.request_id, []); acqBy.get(a.request_id).push(a) }
  const pMap = new Map(partners.results.map(p => [p.id, p])), cMap = new Map(cards.results.map(c => [c.id, c])), fixes = [], now = nowIso();
  const out = [];
  for (const r of req.results) {
    if (onlyIds && !onlyIds.has(r.id)) continue;
    const a = acqBy.get(r.id) || [], collected = a.reduce((s, x) => s + x.qty, 0), c = cMap.get(r.card_id), partner = pMap.get(r.partner_id);
    const qty = r.quantity == null ? 'UNLIMITED' : r.quantity;
    const rates = u.admin ? (partner ? ratesOrNull(partner.rates) : null) : u.rates;
    const current = c && rates ? price(c.base, rates) : null;
    const spec = maxSpec(r.max_spec), eff = effectiveMax(spec, current), noLimit = eff === Infinity, partnerFee = u.admin ? feePct(partner?.fee_pct) : 0;
    const status = qty !== 'UNLIMITED' && collected >= qty ? 'Completed' : r.status === 'CANCELLED' ? 'Cancelled' : r.status === 'PAUSED' || u.admin && partner?.active !== 1 ? 'Paused' : current === null ? 'Unavailable' : !noLimit && current > eff ? 'Over Budget' : 'Collecting';
    let overSince = r.over_since;
    // Partner accounts that are paused show requests as Paused only to the store; keep the stored start for them.
    const over = status === 'Over Budget';
    if (over && !overSince) { overSince = now; fixes.push([r.id, now]) }
    else if (!over && overSince && (u.admin || status !== 'Paused')) { overSince = null; fixes.push([r.id, null]) }
    out.push({
      id: r.id, cardId: r.card_id, partner: u.admin ? r.partner_id : undefined, partnerName: u.admin ? (partner?.name || r.partner_id) : undefined, test: u.admin ? isTestId(env, r.partner_id) : undefined,
      name: r.name, number: r.number, set: r.set_code, image: c?.image || '', rarity: c?.rarity || '', quantity: qty,
      max: noLimit ? null : eff, maxSpec: spec, maxInvalid: !spec, overBy: over ? current - eff : 0, current, status, rawStatus: r.status, collected,
      remaining: qty === 'UNLIMITED' ? 'UNLIMITED' : Math.max(0, qty - collected),
      total: a.reduce((s, x) => s + x.qty * x.unit, 0),
      base: u.admin ? c?.base : undefined, rates: u.admin && rates ? rates : undefined, buyCap: u.admin && rates ? (noLimit ? null : buyCap(eff, rates)) : undefined,
      eligible: u.admin ? Boolean(partner?.active === 1 && r.status === 'ACTIVE' && (qty === 'UNLIMITED' || collected < qty)) : undefined,
      created: r.created_at, updated: u.admin ? r.updated_at : undefined, overSince: over ? overSince : null,
      feePct: u.admin ? partnerFee : undefined,
      fee: u.admin ? Math.floor(a.reduce((s, x) => s + x.qty * x.unit * (x.fee_pct == null ? partnerFee : feePct(x.fee_pct)) / 100, 0) + 1e-9) : undefined,
      acquisitions: a.map(x => ({ id: u.admin ? x.id : undefined, quantity: x.qty, price: x.unit, date: x.at, settled: Boolean(x.settled_at), delivered: Boolean(x.delivered_at) }))
    });
  }
  if (fixes.length) { const p = env.DB.batch(fixes.map(([id, v]) => env.DB.prepare('UPDATE requests SET over_since=? WHERE id=?').bind(v, id))); ctx ? ctx.waitUntil(p) : await p }
  return out;
}
const listRequests = async (env, ctx, token) => requestData(env, await auth(env, token), ctx);
async function submitRequests(env, token, items) {
  const u = await auth(env, token);
  if (u.admin || !Array.isArray(items) || !items.length || items.length > 100) fail('Invalid request.');
  const ids = [...new Set(items.map(x => String(x?.id || '')))];
  const cards = new Map((await all(env, `SELECT id,name,number,set_code,base,rarity,reg FROM cards WHERE removed=0 AND id IN (${ids.map(() => '?').join(',')})`, ...ids)).filter(c => allowed(u.filter, c.base, c.rarity, c.reg)).map(c => [c.id, c]));
  const now = nowIso();
  const stmts = items.map(x => {
    const c = cards.get(String(x?.id || '')); if (!c) fail('Card unavailable. Refresh the catalog.');
    const qty = x.quantity === 'UNLIMITED' ? null : posInt(x.quantity, 1000000), spec = maxInput(x.max);
    return env.DB.prepare('INSERT INTO requests(id,partner_id,card_id,name,number,set_code,quantity,max_spec,status,created_at,updated_at) VALUES(?,?,?,?,?,?,?,?,?,?,?)').bind(uuid(), u.id, c.id, c.name, c.number, c.set_code, qty, JSON.stringify(spec), 'ACTIVE', now, now);
  });
  await env.DB.batch(stmts);
  return items.length;
}
async function updateRequest(env, token, id, quantity, max, status) {
  const u = await auth(env, token);
  const r = await first(env, 'SELECT * FROM requests WHERE id=?' + (u.admin ? '' : ' AND partner_id=?'), ...(u.admin ? [String(id)] : [String(id), u.id]));
  if (!r) fail('Request not found.');
  const collected = (await first(env, 'SELECT COALESCE(SUM(qty),0) n FROM acquisitions WHERE request_id=?', r.id)).n;
  if (r.status === 'CANCELLED' || r.quantity != null && collected >= r.quantity) fail('Request is closed.');
  const qty = quantity === 'UNLIMITED' ? null : posInt(quantity, 1000000);
  if (qty != null && qty < collected) fail('Quantity cannot be below collected quantity.');
  if (!['ACTIVE', 'PAUSED', 'CANCELLED'].includes(status)) fail('Invalid status.');
  await run(env, 'UPDATE requests SET quantity=?, max_spec=?, status=?, updated_at=? WHERE id=?', qty, JSON.stringify(maxInput(max)), status, nowIso(), r.id);
  return true;
}
async function raiseMax(env, ctx, token, ids, how) {
  const u = await auth(env, token);
  if (!Array.isArray(ids) || !ids.length || ids.length > 500 || ids.some(x => typeof x !== 'string')) fail('Invalid request.');
  const d = defaultInput(how), want = new Set(ids), now = nowIso(), stmts = [];
  for (const r of await requestData(env, u, null, want)) {
    if (r.rawStatus === 'CANCELLED' || r.status === 'Completed' || r.current == null) continue;
    stmts.push(env.DB.prepare('UPDATE requests SET max_spec=?, updated_at=? WHERE id=?').bind(JSON.stringify(specFromDefault(d, r.current)), now, r.id));
  }
  if (stmts.length) await env.DB.batch(stmts);
  return stmts.length;
}
function guardInteractive(env,id,n){return env.DB.prepare("INSERT INTO staff_guard(ok) SELECT COALESCE((SELECT CASE WHEN r.status='ACTIVE' AND (r.quantity IS NULL OR r.quantity-COALESCE((SELECT SUM(qty) FROM acquisitions WHERE request_id=r.id),0)>=?2) THEN 1 ELSE 0 END FROM requests r WHERE id=?1),0)").bind(id,n)}
async function recordAcquisition(env, token, id, qty, unit, at) {
  await auth(env, token, true); qty = posInt(qty, 1000000); unit = posInt(unit);
  const when = at ? new Date(at) : new Date(); if (isNaN(when)) fail('Invalid request.');
  const [r] = await requestData(env, { admin: true }, null, new Set([String(id)]));
  if (!r || r.rawStatus !== 'ACTIVE') fail('Request is not active.');
  if (r.remaining !== 'UNLIMITED' && qty > r.remaining) fail('Quantity exceeds request.');
  if (unit > effectiveMax(r.maxSpec, r.current)) fail('Price exceeds maximum.');
  await env.DB.batch([guardInteractive(env,r.id,qty),env.DB.prepare('INSERT INTO acquisitions(id,request_id,qty,unit,at,fee_pct) VALUES(?,?,?,?,?,?)').bind(uuid(),r.id,qty,unit,when.toISOString(),r.feePct),env.DB.prepare('DELETE FROM staff_guard')]);
  return true;
}
// ---------- employee site (no sign-in): list wanted cards and record purchases ----------
// Requests that can take cards now: active partner, state Collecting, not the test partner.
async function sotaiRequests(env) {
  return (await requestData(env, { admin: true }, null)).filter(r => r.status === 'Collecting' && r.eligible && !r.test && r.current != null);
}
async function sotaiList(env) {
  const by = new Map();
  for (const r of await sotaiRequests(env)) {
    let c = by.get(r.cardId); if (!c) by.set(r.cardId, c = { id: r.cardId, name: r.name, number: r.number, set: r.set, image: r.image, rarity: r.rarity, need: 0, unlimited: 0, partners: 0, buyCap: 0, oldest: r.created });
    if (r.remaining === 'UNLIMITED') c.unlimited++; else c.need += r.remaining;
    c.partners++; c.buyCap = c.buyCap === null || r.buyCap == null ? null : Math.max(c.buyCap, r.buyCap);
    if (r.created < c.oldest) c.oldest = r.created;
  }
  return [...by.values()].sort((a, b) => (b.unlimited ? 1 : 0) - (a.unlimited ? 1 : 0) || b.need - a.need || a.name.localeCompare(b.name, 'ja'));
}
// Add 確保 records for a card, oldest request first. Limited requests are filled first; leftovers go to the oldest unlimited request.
async function sotaiRecord(env, req, cardId, qty) {
  cardId = String(cardId || ''); if (!/^[\w-]{1,80}$/.test(cardId)) fail('Invalid request.');
  qty = posInt(qty, STAFF_QTY_MAX);
  const ip = ipBucket(req.ip), key = 'sotai:' + ip, now = Date.now();
  const f = await first(env, 'SELECT n FROM fails WHERE key=? AND expires_at>?', key, now);
  if ((f?.n || 0) >= STAFF_RECORD_LIMIT) fail('Try again later.');
  const rows = (await sotaiRequests(env)).filter(r => r.cardId === cardId);
  if (!rows.length) fail('Request is not active.');
  let left = qty; const plan = [];
  for (const r of rows) { if (left <= 0) break; if (r.remaining === 'UNLIMITED') continue; const n = Math.min(left, r.remaining); if (n > 0) { plan.push([r, n]); left -= n } }
  if (left > 0) { const u = rows.find(r => r.remaining === 'UNLIMITED'); if (!u) fail('Quantity exceeds request.'); plan.push([u, left]); left = 0 }
  for (const [r] of plan) if (r.max != null && r.current > r.max) fail('Price exceeds maximum.');
  const at = nowIso();
  await env.DB.batch([
    env.DB.prepare('INSERT INTO fails(key,n,expires_at) VALUES(?,1,?) ON CONFLICT(key) DO UPDATE SET n=CASE WHEN fails.expires_at>? THEN fails.n+1 ELSE 1 END, expires_at=CASE WHEN fails.expires_at>? THEN fails.expires_at ELSE excluded.expires_at END').bind(key, now + 600000, now, now),
    ...plan.map(([r, n]) => guardInteractive(env,r.id,n)),env.DB.prepare('DELETE FROM staff_guard'),
    ...plan.map(([r, n]) => env.DB.prepare('INSERT INTO acquisitions(id,request_id,qty,unit,at,fee_pct) VALUES(?,?,?,?,?,?)').bind(uuid(), r.id, n, r.current, at, r.feePct))]);
  return { name: rows[0].name, qty, parts: await Promise.all(plan.map(async ([r, n]) => ({ partner: 'Wholesale '+(await deskId('d',['raw',r.partner])).slice(1,7).toUpperCase(), qty: n }))) };
}
// Settlement (精算) happens about weekly and hand-over (受け渡し) monthly; each record is checked off separately.
async function markAcquisitions(env, token, ids, field, on) {
  await auth(env, token, true);
  if (!Array.isArray(ids) || !ids.length || ids.length > 2000 || ids.some(i => typeof i !== 'string' || i.length > 100) || !['settled', 'delivered'].includes(field) || typeof on !== 'boolean') fail('Invalid request.');
  const col = field === 'settled' ? 'settled_at' : 'delivered_at';
  const r = await run(env, `UPDATE acquisitions SET ${col}=?1 WHERE id IN (SELECT value FROM json_each(?2)) AND ${col} IS ${on ? '' : 'NOT '}NULL`, on ? nowIso() : null, JSON.stringify(ids));
  return r.meta.changes;
}
async function deleteAcquisition(env, token, id) { await auth(env, token, true); const r = await run(env, 'DELETE FROM acquisitions WHERE id=?', String(id)); if (!r.meta.changes) fail('Record not found.'); return true }

// ---------- partners and partner settings ----------
async function listPartners(env, token) { await auth(env, token, true); return (await all(env, 'SELECT * FROM partners ORDER BY id')).map(r => ({ id: r.id, name: r.name, rates: ratesOrNull(r.rates) || [{ min: 0, pct: 0 }], active: r.active === 1, feePct: feePct(r.fee_pct), defaultMax: r.default_max || '', filter: parseFilter(r.filter) })) }
// Rough count of D1 rows written by catalog imports today (UTC day, same as the free plan's daily limit), kept in meta 'wr:<date>'.
// D1's free plan allows 100,000 row writes a day; a full markup change rewrites about 4 rows per card (card + price log with its indexes).
const utcDay = () => new Date().toISOString().slice(0, 10);
const writeLimit = env => Number(env.D1_DAILY_WRITES) > 0 ? Number(env.D1_DAILY_WRITES) : 1000000;
async function noteWrites(env, results) {
  try {
    const n = (results || []).reduce((s, r) => s + (Number(r?.meta?.rows_written) || 0), 0);
    if (n > 0) await run(env, "INSERT INTO meta(key,value) VALUES(?1,?2) ON CONFLICT(key) DO UPDATE SET value=CAST(COALESCE(meta.value,'0') AS INTEGER)+?3", 'wr:' + utcDay(), String(n), n);
  } catch (e) { console.error(JSON.stringify({ message: 'noteWrites failed', error: String(e) })) }
}
async function writesToday(env) { const k = 'wr:' + utcDay(); return Number((await getMeta(env, [k]))[k] || 0) || 0 }
const writesFor = imp => (Number(imp?.up) + Number(imp?.down)) * 4;
// Markup tiers for the wholesale base price: [{min, pct}] by the source (ラッシュ) buy price. Apps Script reads them from /sync/state
// and applies them while importing the source sheet.
const DEFAULT_MARKUP = [{ min: 0, pct: 10 }];
function markupOk(v) {
  if (!Array.isArray(v) || !v.length || v.length > 12) return null;
  const out = []; let prev = -1;
  for (const r of v) {
    const min = Number(r?.min), pct = Number(r?.pct);
    if (!Number.isSafeInteger(min) || min < 0 || min > 1e9 || !Number.isFinite(pct) || pct < 0 || pct > 1000 || Math.round(pct * 10) !== pct * 10 || min <= prev) return null;
    prev = min; out.push({ min, pct });
  }
  return out[0].min === 0 ? out : null;
}
async function getMarkup(env, token) { await owner(env, token); return markupOk(JSON.parse((await getMeta(env, ['markup'])).markup || 'null')) || DEFAULT_MARKUP }
async function markupImpact(env, token, tiers) {
  await owner(env, token);
  const t = markupOk(tiers); if (!t) fail('Invalid markup.');
  const r = await callGas(env, 'markupImpact', [t], 40000);
  if (!r?.ok) fail('Catalog refresh failed.');
  return { ...r.result, estWrites: writesFor(r.result), usedWrites: await writesToday(env), writeLimit: writeLimit(env) };
}
async function saveMarkup(env, ctx, token, tiers) {
  await owner(env, token);
  const t = markupOk(tiers); if (!t) fail('Invalid markup.');
  let cur = null; try { cur = markupOk(JSON.parse((await getMeta(env, ['markup'])).markup || 'null')) } catch { }
  if (JSON.stringify(cur || DEFAULT_MARKUP) === JSON.stringify(t)) return { tiers: t, changed: false, savedAt: Date.now() };
  // Stop a change that would use up today's D1 write allowance (it would block logins and every save until midnight UTC).
  // Apps Script sometimes answers slowly; the check is only a safeguard, so it never holds up saving.
  const imp = await callGas(env, 'markupImpact', [t], 8000).catch(() => null);
  if (imp?.ok && writesFor(imp.result) > writeLimit(env) - await writesToday(env)) fail('Daily write limit.');
  await setMeta(env, 'markup', JSON.stringify(t)).run();
  // Apps Script re-imports the source sheet with the new markup (the response does not wait for it).
  ctx.waitUntil(callGas(env, 'refreshCatalog', []).catch(e => console.error(JSON.stringify({ message: 'Markup refresh failed', error: String(e) }))));
  return { tiers: t, changed: true, savedAt: Date.now() };
}
// Add or set the markup of every partner at once. mode 'add': value is percentage points (can be negative); 'set': one flat percentage.
async function adjustRates(env, token, mode, value) {
  await owner(env, token);
  const v = Number(value);
  if (!Number.isFinite(v) || Math.round(v * 10) !== v * 10 || (mode === 'add' ? Math.abs(v) > 100 : v < 0 || v > 1000) || (mode !== 'add' && mode !== 'set')) fail('Enter a valid percentage.');
  const rows = await all(env, 'SELECT id, rates FROM partners ORDER BY id'), stmts = [], now = nowIso();
  for (const r of rows) {
    const cur = ratesOrNull(r.rates) || fail('Account disabled.');
    const next = mode === 'set' ? [{ min: 0, pct: v }] : cur.map(x => ({ min: x.min, pct: Math.round((x.pct + v) * 10) / 10 }));
    let ok; try { ok = rates_(next) } catch { fail('Enter a valid percentage.') }
    stmts.push(env.DB.prepare('UPDATE partners SET rates=?, updated_at=? WHERE id=?').bind(formatRates(ok), now, r.id));
  }
  if (stmts.length) await env.DB.batch(stmts);
  return stmts.length;
}
// Choices for the partner filter (with card counts) and the number of cards a filter keeps.
async function filterOptions(env, token) {
  await auth(env, token, true);
  const [r, g, b] = await env.DB.batch([env.DB.prepare("SELECT COALESCE(rarity,'') v, COUNT(*) n FROM cards WHERE removed=0 GROUP BY 1 ORDER BY n DESC"), env.DB.prepare("SELECT COALESCE(reg,'') v, COUNT(*) n FROM cards WHERE removed=0 GROUP BY 1 ORDER BY n DESC"), env.DB.prepare('SELECT COUNT(*) n FROM cards WHERE removed=0')]);
  return { rarities: r.results.map(x => [x.v, x.n]), regs: g.results.map(x => [x.v, x.n]), total: b.results[0]?.n || 0 };
}
async function filterCount(env, token, input) { await auth(env, token, true); const q = filterSql(filterInput(input)); return (await first(env, `SELECT COUNT(*) n FROM cards WHERE removed=0 AND ${q.sql}`, ...q.args))?.n || 0 }
async function savePartner(env, token, input) {
  await auth(env, token, true);
  const m = await getMeta(env, ['admin_id', 'pepper']);
  const id = String(input?.id || '').trim().toLowerCase();
  if (!/^[a-z0-9_-]{1,40}$/.test(id) || id === 'admin' || id === m.admin_id) fail('Invalid partner ID.');
  const name = String(input.name || '').trim(); if (!name || name.length > 100) fail('Enter partner name.');
  const rates = rates_(input.rates), filter = filterInput(input.filter);
  let fee = null;
  if (input.feePct !== undefined && input.feePct !== null && input.feePct !== '') { fee = Number(input.feePct); if (!Number.isFinite(fee) || fee < 0 || fee > 100 || Math.round(fee * 100) !== fee * 100) fail('Enter a valid percentage.') }
  const existing = await first(env, 'SELECT * FROM partners WHERE id=?', id), pass = String(input.password || '');
  if ((!existing || pass) && pass.length < 8) fail('Password must have at least 8 characters.');
  if (pass.length > 256) fail('Password too long.');
  const hash = pass ? await hmac(m.pepper, id + '\n' + pass) : existing.hash;
  await run(env, 'INSERT INTO partners(id,name,hash,rates,active,default_max,fee_pct,updated_at,filter,created_at) VALUES(?,?,?,?,?,?,?,?,?,?) ON CONFLICT(id) DO UPDATE SET name=excluded.name, hash=excluded.hash, rates=excluded.rates, active=excluded.active, fee_pct=COALESCE(?,partners.fee_pct), updated_at=excluded.updated_at, filter=excluded.filter',
    id, name, hash, formatRates(rates), input.active ? 1 : 0, existing?.default_max ?? null, fee ?? DEFAULT_FEE_PCT, nowIso(), filter ? JSON.stringify(filter) : null, nowIso(), fee);
  return true;
}
// ---------- sign-up applications ----------
// Anyone can apply (partner or store staff); only the owner (admin account) can approve. Passwords are stored hashed.
const SIGNUP_MAX_PENDING = 100, SIGNUP_TRIES_PER_HOUR = 10;
async function idTaken(env, id, adminId) {
  if (id === 'admin' || id === adminId) return true;
  const [a, b, c] = await env.DB.batch(['partners', 'staff', 'signups'].map(t => env.DB.prepare(`SELECT 1 x FROM ${t} WHERE id=?`).bind(id)));
  return Boolean(a.results.length || b.results.length || c.results.length);
}
async function applySignup(env, req, input) {
  const kind = input?.kind === 'staff' ? 'staff' : input?.kind === 'partner' ? 'partner' : fail('Invalid request.');
  const id = String(input.id || '').trim().toLowerCase(), name = String(input.name || '').trim(), contact = String(input.contact || '').trim(), note = String(input.note || '').trim(), pass = String(input.password || '');
  if (!/^[a-z0-9_-]{1,40}$/.test(id)) fail('Invalid ID.');
  if (!name || name.length > 100) fail('Enter your name.');
  if (!contact || contact.length > 200) fail('Enter contact details.');
  if (note.length > 500) fail('Invalid request.');
  if (pass.length < 8) fail('Password must have at least 8 characters.');
  if (pass.length > 256) fail('Password too long.');
  const now = Date.now(), k = 'signup:' + ipBucket(req.ip);
  const f = await first(env, 'SELECT n FROM fails WHERE key=? AND expires_at>?', k, now);
  if ((f?.n || 0) >= SIGNUP_TRIES_PER_HOUR) fail('Try again later.');
  await run(env, 'INSERT INTO fails(key,n,expires_at) VALUES(?,1,?) ON CONFLICT(key) DO UPDATE SET n=CASE WHEN fails.expires_at>? THEN fails.n+1 ELSE 1 END, expires_at=CASE WHEN fails.expires_at>? THEN fails.expires_at ELSE excluded.expires_at END', k, now + 3600000, now, now);
  if ((await first(env, 'SELECT COUNT(*) n FROM signups')).n >= SIGNUP_MAX_PENDING) fail('Too many applications.');
  const m = await getMeta(env, ['admin_id', 'pepper']);
  if (await idTaken(env, id, m.admin_id)) fail('That ID is already in use.');
  await run(env, 'INSERT INTO signups(id,kind,name,hash,contact,note,created_at) VALUES(?,?,?,?,?,?,?)', id, kind, name, await hmac(m.pepper, id + '\n' + pass), contact, note, nowIso());
  return true;
}
async function signupCount(env, token) { const u = await auth(env, token, true); return { owner: u.owner, deskManager:!!u.deskManager, count: u.owner ? (await first(env, 'SELECT COUNT(*) n FROM signups')).n : 0 } }
async function listSignups(env, token) { await owner(env, token); return (await all(env, 'SELECT id, kind, name, contact, note, created_at FROM signups ORDER BY created_at')).map(r => ({ id: r.id, kind: r.kind, name: r.name, contact: r.contact, note: r.note || '', at: r.created_at })) }
async function decideSignup(env, token, id, decision) {
  await owner(env, token);
  const r = await first(env, 'SELECT * FROM signups WHERE id=?', String(id));
  if (!r) fail('Application not found.');
  if (decision === 'reject') { await run(env, 'DELETE FROM signups WHERE id=?', r.id); return true }
  if (decision !== 'approve') fail('Invalid request.');
  // New partners start at the default markup; the owner can change rates, filters and fee in 取引先管理 afterwards.
  const add = r.kind === 'staff'
    ? env.DB.prepare('INSERT INTO staff(id,name,hash,active,updated_at) VALUES(?,?,?,1,?)').bind(r.id, r.name, r.hash, nowIso())
    : env.DB.prepare('INSERT INTO partners(id,name,hash,rates,active,default_max,fee_pct,updated_at,filter,created_at) VALUES(?,?,?,?,1,NULL,?,?,NULL,?)').bind(r.id, r.name, r.hash, formatRates([{ min: 0, pct: 10 }]), DEFAULT_FEE_PCT, nowIso(), nowIso());
  await env.DB.batch([add, env.DB.prepare('DELETE FROM signups WHERE id=?').bind(r.id)]);
  return true;
}
async function listStaff(env, token) { await owner(env, token); return (await all(env, 'SELECT id, name, active FROM staff ORDER BY id')).map(r => ({ id: r.id, name: r.name, active: r.active === 1 })) }
async function setStaff(env, token, id, active) {
  await owner(env, token);
  if (typeof active !== 'boolean') fail('Invalid request.');
  const r = await run(env, 'UPDATE staff SET active=?, updated_at=? WHERE id=?', active ? 1 : 0, nowIso(), String(id));
  if (!r.meta.changes) fail('Application not found.');
  if (!active) await run(env, 'DELETE FROM sessions WHERE account=?', String(id));
  return true;
}
async function getSettings(env, token) { const u = await partnerOnly(env, token); let d; try { d = parseDefault(u.defaultMax) } catch { d = { mode: 'fixed', pct: 0 } } return { defaultMax: d } }
async function saveSettings(env, token, input) { const u = await partnerOnly(env, token), d = defaultInput(input?.defaultMax); await run(env, 'UPDATE partners SET default_max=?, updated_at=? WHERE id=?', defaultText(d), nowIso(), u.id); return { defaultMax: d } }
async function getFavorites(env, token) { const u = await partnerOnly(env, token); return { accountId: u.id, ids: (await all(env, 'SELECT card_id FROM favorites WHERE partner_id=? AND active=1', u.id)).map(r => r.card_id) } }
async function setFavorite(env, token, id, active) {
  const u = await partnerOnly(env, token);
  if (typeof id !== 'string' || id.length > 2000 || typeof active !== 'boolean') fail('Invalid request.');
  if (active && !await first(env, 'SELECT 1 FROM cards WHERE id=? AND removed=0', id)) fail('Card unavailable. Refresh the catalog.');
  await run(env, 'INSERT INTO favorites(partner_id,card_id,active,updated_at) VALUES(?,?,?,?) ON CONFLICT(partner_id,card_id) DO UPDATE SET active=excluded.active, updated_at=excluded.updated_at', u.id, id, active ? 1 : 0, nowIso());
  return true;
}

// ---------- price changes, history, notifications ----------
async function latestChanges(env, m) {
  if (!m.from_slot) return [];
  const row = await first(env, `SELECT json_group_array(json_array(l.card_id, l.prev, l.base, c.rarity, c.reg)) j FROM price_log l LEFT JOIN cards c ON c.id=l.card_id WHERE l.slot=? AND l.prev>0 AND l.base>0 AND l.base<>l.prev`, m.slot);
  return JSON.parse(row?.j || '[]');
}
async function priceChanges(env, token) {
  const u = await partnerOnly(env, token), m = await catalogState(env), out = [];
  for (const [id, prev, base, rarity, reg] of await latestChanges(env, m)) { if (!allowed(u.filter, base, rarity, reg)) continue; const b = price(prev, u.rates), n = price(base, u.rates); if (b !== n) out.push([id, b, n]) }
  return { date: m.from_slot || null, changes: out };
}
async function cardHistory(env, token, id) {
  const u = await partnerOnly(env, token); if (typeof id !== 'string' || id.length > 2000) fail('Invalid request.');
  const m = await catalogState(env);
  const [card, log] = await env.DB.batch([env.DB.prepare('SELECT name, base, rarity, reg FROM cards WHERE id=? AND removed=0').bind(id), env.DB.prepare('SELECT slot, base FROM price_log WHERE card_id=? ORDER BY slot').bind(id)]);
  const c = card.results[0]; if (!c || !allowed(u.filter, c.base, c.rarity, c.reg)) fail('Card unavailable. Refresh the catalog.');
  // Only the time since this wholesale account was registered is shown.
  const reg = (await first(env, 'SELECT created_at FROM partners WHERE id=?', u.id))?.created_at, since = reg && !isNaN(Date.parse(reg)) ? jst(new Date(reg)).date : null;
  const entries = log.results, points = []; let j = 0, last = null;
  for (const slot of recentSlots(m.slot, 800)) { while (j < entries.length && entries[j].slot <= slot) { last = entries[j].base; j++ } if (last > 0 && (!since || slot.slice(0, 10) >= since)) points.push({ date: slot, price: price(last, u.rates) }) }
  points.push({ date: m.slot, price: price(c.base, u.rates) });
  return { name: c.name, points, since };
}
async function notificationsFor(env, ctx, u, m) {
  const none = { slot: m.slot, since: null, items: [] };
  if (!m.from_slot) return none;
  const [list, prevRows] = await Promise.all([requestData(env, u, ctx), all(env, 'SELECT card_id, prev FROM price_log WHERE slot=? AND prev>0 AND card_id IN (SELECT card_id FROM requests WHERE partner_id=?)', m.slot, u.id)]);
  const before = new Map(prevRows.map(r => [r.card_id, r.prev])), items = [];
  for (const r of list) {
    if (r.rawStatus !== 'ACTIVE' || !['Collecting', 'Over Budget'].includes(r.status) || !before.has(r.cardId) || !r.maxSpec) continue;
    const prev = price(before.get(r.cardId), u.rates), prevEff = effectiveMax(r.maxSpec, prev), wasOver = prevEff !== Infinity && prev > prevEff, isOver = r.status === 'Over Budget';
    if (wasOver !== isOver) items.push({ id: r.id, cardId: r.cardId, name: r.name, number: r.number, set: r.set, image: r.image, from: wasOver ? 'Over Budget' : 'Collecting', to: r.status, previous: prev, current: r.current, max: r.max });
  }
  return { slot: m.slot, since: m.from_slot || null, items };
}
async function notifications(env, ctx, token) { const u = await partnerOnly(env, token); return notificationsFor(env, ctx, u, await catalogState(env)) }
// Everything a partner needs after signing in, in one round trip.
async function bootstrap(env, ctx, token) {
  const u = await partnerOnly(env, token), m = await catalogState(env);
  const [fav, updates, csv] = await Promise.all([all(env, 'SELECT card_id FROM favorites WHERE partner_id=? AND active=1', u.id), notificationsFor(env, ctx, u, m), pricesCsv(env, m.version, u.ratesText, u.rates, u.filter)]);
  let d; try { d = parseDefault(u.defaultMax) } catch { d = { mode: 'fixed', pct: 0 } }
  return { [RAW]: JSON.stringify({ accountId: u.id, favorites: fav.map(r => r.card_id), defaultMax: d, updates, version: m.version, slot: m.slot }).slice(0, -1) + ',"prices":[' + csv + ']}' };
}

// ---------- store dashboard, acquisitions, broker fee ----------
function jstMonth(iso) { return jst(new Date(iso)).month }
function jstDate(iso) { return jst(new Date(iso)).date }
async function acquisitionRows(env, includeTest = false) {
  const rows = await all(env, `SELECT a.id, a.request_id, a.qty, a.unit, a.at, a.fee_pct, a.settled_at, a.delivered_at, r.partner_id, r.card_id, r.name, r.number, r.set_code, p.name partner_name, p.fee_pct partner_fee
    FROM acquisitions a LEFT JOIN requests r ON r.id=a.request_id LEFT JOIN partners p ON p.id=r.partner_id ORDER BY a.at DESC`);
  return includeTest ? rows : rows.filter(a => !isTestId(env, a.partner_id));
}
const rowFee = a => a.qty * a.unit * (a.fee_pct == null ? feePct(a.partner_fee) : feePct(a.fee_pct)) / 100;
function feeTable(rows, month, partners) {
  const by = new Map(partners.map(p => [p.id, { id: p.id, name: p.name, qty: 0, sales: 0, feeRaw: 0, rates: new Set(), currentPct: feePct(p.fee_pct) }]));
  for (const a of rows) {
    if (jstMonth(a.at) !== month) continue;
    let g = by.get(a.partner_id); if (!g) { g = { id: a.partner_id || '', name: a.partner_name || a.partner_id || '（不明）', qty: 0, sales: 0, feeRaw: 0, rates: new Set(), currentPct: feePct(a.partner_fee) }; by.set(a.partner_id, g) }
    g.qty += a.qty; g.sales += a.qty * a.unit; g.feeRaw += rowFee(a); g.rates.add(a.fee_pct == null ? feePct(a.partner_fee) : feePct(a.fee_pct));
  }
  return [...by.values()].map(g => ({ id: g.id, name: g.name, qty: g.qty, sales: g.sales, fee: Math.floor(g.feeRaw + 1e-9), rates: g.rates.size ? [...g.rates].sort((a, b) => a - b) : [g.currentPct] }));
}
async function feeReport(env, token, month) {
  await auth(env, token, true);
  if (month && !/^\d{4}-\d{2}$/.test(month)) fail('Invalid request.');
  month = month || jst().month;
  const [rows, partners0] = await Promise.all([acquisitionRows(env), all(env, 'SELECT id, name, fee_pct FROM partners ORDER BY id')]);
  const partners = partners0.filter(p => !isTestId(env, p.id));
  const months = [...new Set(rows.map(a => jstMonth(a.at)))].sort().reverse();
  const history = months.map(mo => { const t = feeTable(rows, mo, []); return { month: mo, sales: t.reduce((s, g) => s + g.sales, 0), fee: t.reduce((s, g) => s + g.fee, 0) } });
  const table = feeTable(rows, month, partners);
  return { month, partners: table, totals: { qty: table.reduce((s, g) => s + g.qty, 0), sales: table.reduce((s, g) => s + g.sales, 0), fee: table.reduce((s, g) => s + g.fee, 0) }, history, months: [...new Set([jst().month, ...months])].sort().reverse() };
}
async function acquisitionList(env, token, filter) {
  await auth(env, token, true);
  const f = filter || {}, from = /^\d{4}-\d{2}-\d{2}$/.test(f.from || '') ? f.from : '', to = /^\d{4}-\d{2}-\d{2}$/.test(f.to || '') ? f.to : '', pid = String(f.partner || ''), st = ['unsettled', 'undelivered', 'past'].includes(f.status) ? f.status : '';
  const rows = (await acquisitionRows(env, Boolean(f.includeTest))).filter(a => (!pid || a.partner_id === pid) && (st !== 'unsettled' || !a.settled_at) && (st !== 'undelivered' || !a.delivered_at) && (st !== 'past' || a.delivered_at) && (!from || jstDate(a.at) >= from) && (!to || jstDate(a.at) <= to));
  const list = rows.map(a => ({ id: a.id, requestId: a.request_id, date: a.at, partner: a.partner_id, partnerName: a.partner_name || a.partner_id || '', cardId: a.card_id, name: a.name, number: a.number, set: a.set_code, quantity: a.qty, price: a.unit, amount: a.qty * a.unit, feePct: a.fee_pct == null ? feePct(a.partner_fee) : feePct(a.fee_pct), settledAt: a.settled_at || null, deliveredAt: a.delivered_at || null }));
  return { rows: list.slice(0, 2000), count: list.length, totals: { qty: list.reduce((s, a) => s + a.quantity, 0), amount: list.reduce((s, a) => s + a.amount, 0), unsettledAmount: list.filter(a => !a.settledAt).reduce((s, a) => s + a.amount, 0), undeliveredQty: list.filter(a => !a.deliveredAt).reduce((s, a) => s + a.quantity, 0) } };
}
// Partner view of their own acquisitions: "active" = not handed over yet, "past" = handed over. No fee data.
async function partnerAcquisitions(env, token, filter) {
  const u = await partnerOnly(env, token);
  const tab = (filter || {}).tab === 'past' ? 'past' : 'active';
  const rows = await all(env, 'SELECT a.qty, a.unit, a.at, a.settled_at, a.delivered_at, r.name, r.number, r.set_code FROM acquisitions a JOIN requests r ON r.id=a.request_id WHERE r.partner_id=?1 ORDER BY a.at DESC', u.id);
  const mine = rows.filter(a => tab === 'past' ? a.delivered_at : !a.delivered_at);
  const list = mine.map(a => ({ date: a.at, name: a.name, number: a.number, set: a.set_code, quantity: a.qty, price: a.unit, amount: a.qty * a.unit, settledAt: a.settled_at || null, deliveredAt: a.delivered_at || null }));
  return { rows: list.slice(0, 2000), count: list.length, other: rows.length - mine.length, totals: { qty: list.reduce((s, a) => s + a.quantity, 0), amount: list.reduce((s, a) => s + a.amount, 0), unsettledAmount: list.filter(a => !a.settledAt).reduce((s, a) => s + a.amount, 0), undeliveredQty: list.filter(a => !a.deliveredAt).reduce((s, a) => s + a.quantity, 0) } };
}
async function adminOverview(env, ctx, token) {
  const u = await auth(env, token, true);
  const [list0, rows, partners0, m] = await Promise.all([requestData(env, u, ctx), acquisitionRows(env), all(env, 'SELECT id, name, active, fee_pct FROM partners ORDER BY id'), getMeta(env, ['slot', 'from_slot', 'count', 'synced_at', 'catalog_error', 'export_at', 'export_error', 'version'])]);
  const list = list0.filter(r => !r.test), partners = partners0.filter(p => !isTestId(env, p.id));
  const month = jst().month, monthRows = rows.filter(a => jstMonth(a.at) === month), fees = feeTable(rows, month, partners);
  const per = partners.map(p => {
    const mine = list.filter(r => r.partner === p.id), acq = rows.filter(a => a.partner_id === p.id);
    return { id: p.id, name: p.name, active: p.active === 1, collecting: mine.filter(r => r.status === 'Collecting').length, over: mine.filter(r => r.status === 'Over Budget').length, paused: mine.filter(r => r.status === 'Paused').length, completed: mine.filter(r => r.status === 'Completed').length, qty: acq.reduce((s, a) => s + a.qty, 0), amount: acq.reduce((s, a) => s + a.qty * a.unit, 0), monthAmount: acq.filter(a => jstMonth(a.at) === month).reduce((s, a) => s + a.qty * a.unit, 0), lastRequest: mine.reduce((x, r) => r.created > x ? r.created : x, '') };
  });
  let moves = { up: 0, down: 0, total: 0, top: [] };
  if (m.from_slot && m.slot) {
    const [cnt, top] = await env.DB.batch([
      env.DB.prepare('SELECT SUM(base>prev) up, SUM(base<prev) down, COUNT(*) total FROM price_log WHERE slot=? AND prev>0 AND base>0 AND base<>prev').bind(m.slot),
      env.DB.prepare(`SELECT l.card_id id, l.prev, l.base, c.name, c.number, c.set_code "set", c.rarity FROM price_log l JOIN cards c ON c.id=l.card_id WHERE l.slot=? AND l.prev>0 AND l.base>0 AND l.base<>l.prev ORDER BY ABS(l.base-l.prev)*1.0/l.prev DESC LIMIT 300`).bind(m.slot)]);
    moves = { ...cnt.results[0], top: top.results };
  }
  return {
    month, kpi: { activePartners: partners.filter(p => p.active === 1).length, collecting: list.filter(r => r.status === 'Collecting').length, over: list.filter(r => r.status === 'Over Budget').length, paused: list.filter(r => r.status === 'Paused').length, monthQty: monthRows.reduce((s, a) => s + a.qty, 0), monthAmount: monthRows.reduce((s, a) => s + a.qty * a.unit, 0), totalAmount: rows.reduce((s, a) => s + a.qty * a.unit, 0), monthFee: fees.reduce((s, g) => s + g.fee, 0) },
    partners: per, status: statusOf(m), moves: { ...moves, since: m.from_slot || null, slot: m.slot || null }
  };
}

// ---------- sync endpoints for Apps Script ----------
async function syncCards(env, slot, body, quiet) {
  // body: JSON array of [id, name, number, set, rarity, image, base], passed to SQLite unparsed.
  const stmts = [];
  if (!quiet) stmts.push(env.DB.prepare(`INSERT INTO price_log(card_id, slot, base, prev)
    SELECT json_extract(j.value,'$[0]'), ?2, json_extract(j.value,'$[6]'), CASE WHEN c.removed=0 THEN c.base END
    FROM json_each(?1) j LEFT JOIN cards c ON c.id=json_extract(j.value,'$[0]')
    WHERE c.id IS NULL OR c.removed<>0 OR c.base IS NOT json_extract(j.value,'$[6]')
    ON CONFLICT(card_id, slot) DO UPDATE SET base=excluded.base`).bind(body, slot));
  // body rows: [id, name, number, set, rarity, image, base, regulation block]
  stmts.push(env.DB.prepare(`INSERT INTO cards(id,name,number,set_code,rarity,image,base,removed,reg)
    SELECT json_extract(value,'$[0]'), json_extract(value,'$[1]'), json_extract(value,'$[2]'), json_extract(value,'$[3]'), json_extract(value,'$[4]'), json_extract(value,'$[5]'), json_extract(value,'$[6]'), 0, json_extract(value,'$[7]') FROM json_each(?1) WHERE true
    ON CONFLICT(id) DO UPDATE SET name=excluded.name, number=excluded.number, set_code=excluded.set_code, rarity=excluded.rarity, image=excluded.image, base=excluded.base, removed=0, reg=excluded.reg
    WHERE cards.removed<>0 OR cards.base IS NOT excluded.base OR cards.name IS NOT excluded.name OR cards.number IS NOT excluded.number OR cards.set_code IS NOT excluded.set_code OR cards.rarity IS NOT excluded.rarity OR cards.image IS NOT excluded.image OR cards.reg IS NOT excluded.reg`).bind(body));
  await noteWrites(env, await env.DB.batch(stmts));
  return { ok: true };
}
async function syncCommit(env, ctx, slot, version, idsJson, quiet) {
  const m = await getMeta(env, ['slot', 'version', 'from_slot']);
  const stmts = [];
  if (!quiet) stmts.push(env.DB.prepare(`INSERT INTO price_log(card_id, slot, base, prev) SELECT id, ?2, 0, base FROM cards WHERE removed=0 AND id NOT IN (SELECT value FROM json_each(?1)) ON CONFLICT(card_id, slot) DO NOTHING`).bind(idsJson, slot));
  stmts.push(env.DB.prepare('UPDATE cards SET removed=1 WHERE removed=0 AND id NOT IN (SELECT value FROM json_each(?1))').bind(idsJson));
  await noteWrites(env, await env.DB.batch(stmts));
  const count = (await first(env, 'SELECT COUNT(*) n FROM cards WHERE removed=0')).n;
  const build = [env.DB.prepare(`INSERT OR REPLACE INTO blobs(key,value) SELECT ?1, COALESCE(group_concat(base, ',' ORDER BY id),'') FROM cards WHERE removed=0`).bind('bases:' + version),
    env.DB.prepare(`INSERT OR REPLACE INTO blobs(key,value) SELECT ?1, v FROM (${ATTRS_SQL})`).bind('attrs:' + version)];
  for (let i = 0; i * PART_SIZE < count; i++) build.push(env.DB.prepare(`INSERT OR REPLACE INTO blobs(key,value) SELECT ?1, json_group_array(json_array(id,name,number,set_code,rarity,image) ORDER BY id) FROM (SELECT * FROM cards WHERE removed=0 ORDER BY id LIMIT ?2 OFFSET ?3)`).bind('cat:' + version + ':' + String(i).padStart(3, '0'), PART_SIZE, i * PART_SIZE));
  const from = m.slot && m.slot !== slot ? m.slot : (m.from_slot || '');
  build.push(setMeta(env, 'version', version), setMeta(env, 'slot', slot), setMeta(env, 'from_slot', from), setMeta(env, 'count', count), setMeta(env, 'synced_at', nowIso()), setMeta(env, 'catalog_error', null));
  // Keep this and the previous version (a visitor may be mid-load); drop older catalog parts, bases and price lists.
  build.push(env.DB.prepare(`DELETE FROM blobs WHERE (key LIKE 'bases:%' OR key LIKE 'attrs:%' OR key LIKE 'cat:%' OR key LIKE 'prices:%') AND substr(key, instr(key, ':') + 1, length(?1)) NOT IN (?1) AND substr(key, instr(key, ':') + 1, length(?2)) NOT IN (?2)`).bind(version, m.version || '-'));
  await noteWrites(env, await env.DB.batch(build));
  priceMemo.clear();
  await requestData(env, { admin: true }, null); // refresh over-budget start times against the new prices
  return { ok: true, count, from };
}
async function syncDump(env) {
  const [p, r, a, st] = await env.DB.batch([env.DB.prepare('SELECT * FROM partners ORDER BY id'), env.DB.prepare('SELECT * FROM requests ORDER BY created_at'), env.DB.prepare('SELECT * FROM acquisitions ORDER BY at'), env.DB.prepare('SELECT * FROM staff ORDER BY id')]);
  let mk = null; try { mk = markupOk(JSON.parse((await getMeta(env, ['markup'])).markup || 'null')) } catch { }
  return {
    markup: mk || DEFAULT_MARKUP,
    staff: st.results.map(x => [x.id, x.name, x.hash, x.active === 1]),
    partners: p.results.map(x => [x.id, x.name, x.hash, x.rates, x.active === 1, x.default_max || '', x.fee_pct ?? DEFAULT_FEE_PCT, x.filter || '', x.created_at || '']),
    requests: r.results.map(x => { const spec = maxSpec(x.max_spec); return [x.id, x.partner_id, x.card_id, x.name, x.number, x.set_code, x.quantity == null ? UNLIMITED_JA : x.quantity, spec ? maxText(spec) : '', STATUS_JA[x.status] || x.status, x.created_at, x.updated_at, x.over_since || ''] }),
    acquisitions: a.results.map(x => [x.id, x.request_id, x.qty, x.unit, x.at, x.fee_pct ?? '', x.settled_at || '', x.delivered_at || ''])
  };
}
// One-time import from the spreadsheet (accounts and requests) and of the price log.
async function syncImport(env, kind, body) {
  if (kind === 'pricelog') { await run(env, `INSERT INTO price_log(card_id,slot,base,prev) SELECT json_extract(value,'$[0]'), json_extract(value,'$[1]'), json_extract(value,'$[2]'), json_extract(value,'$[3]') FROM json_each(?1) WHERE true ON CONFLICT(card_id,slot) DO UPDATE SET base=excluded.base, prev=excluded.prev`, body); return { ok: true } }
  const x = JSON.parse(body), s = [];
  if (kind === 'meta') { for (const [k, v] of Object.entries(x)) if (['from_slot', 'pepper', 'admin_id', 'admin_hash'].includes(k)) s.push(setMeta(env, k, v)); if (x.markup) { let mk = null; try { mk = markupOk(typeof x.markup === 'string' ? JSON.parse(x.markup) : x.markup) } catch { } if (mk) s.push(setMeta(env, 'markup', JSON.stringify(mk))) } }
  if (kind === 'accounts') {
    s.push(env.DB.prepare('DELETE FROM partners'), env.DB.prepare('DELETE FROM requests'), env.DB.prepare('DELETE FROM acquisitions'), env.DB.prepare('DELETE FROM favorites'));
    for (const p of x.partners) s.push(env.DB.prepare('INSERT INTO partners(id,name,hash,rates,active,default_max,fee_pct,updated_at,filter,created_at) VALUES(?,?,?,?,?,?,?,?,?,?)').bind(p[0], p[1], p[2], p[3], p[4] ? 1 : 0, p[5] || null, p[6] === '' || p[6] == null ? DEFAULT_FEE_PCT : Number(p[6]), nowIso(), (f => f ? JSON.stringify(f) : null)(parseFilter(p[7])), p[8] && !isNaN(Date.parse(p[8])) ? new Date(p[8]).toISOString() : null));
    if (Array.isArray(x.staff)) { s.push(env.DB.prepare('DELETE FROM staff')); for (const t of x.staff) s.push(env.DB.prepare('INSERT INTO staff(id,name,hash,active,updated_at) VALUES(?,?,?,?,?)').bind(t[0], t[1], t[2], t[3] ? 1 : 0, nowIso())) }
    for (const r of x.requests) { const spec = maxSpec(r[7]); s.push(env.DB.prepare('INSERT INTO requests(id,partner_id,card_id,name,number,set_code,quantity,max_spec,status,created_at,updated_at,over_since) VALUES(?,?,?,?,?,?,?,?,?,?,?,?)').bind(r[0], r[1], r[2], r[3], r[4], r[5], r[6] === 'UNLIMITED' ? null : Number(r[6]), spec ? JSON.stringify(spec) : String(r[7] ?? ''), r[8], r[9], r[10], r[11] || null)) }
    for (const a of x.acquisitions) s.push(env.DB.prepare('INSERT INTO acquisitions(id,request_id,qty,unit,at,fee_pct,settled_at,delivered_at) VALUES(?,?,?,?,?,?,?,?)').bind(a[0], a[1], Number(a[2]), Number(a[3]), a[4], a[5] === '' || a[5] == null ? null : Number(a[5]), a[6] || null, a[7] || null));
    for (const f of x.favorites) s.push(env.DB.prepare('INSERT OR REPLACE INTO favorites(partner_id,card_id,active,updated_at) VALUES(?,?,?,?)').bind(f[0], f[1], f[2] ? 1 : 0, f[3] || nowIso()));
  }
  if (s.length) await env.DB.batch(s);
  return { ok: true, statements: s.length };
}

// ---------- HTTP ----------

// Public staff-desk actions intentionally publish only the purchase-side fields.
// No environment config, contract price, account ID, contact or receipt log is returned.
const deskId = async (prefix, s) => prefix + Array.from(new Uint8Array(await crypto.subtle.digest('SHA-256',enc.encode(JSON.stringify(s))))).slice(0,20).map(x=>x.toString(16).padStart(2,'0')).join('');
const deskValidKey = s => typeof s==='string' && /^[a-f0-9-]{36}$/.test(s);
const deskFail = () => fail('Request is not active.');
const deskNum = n => Number.isSafeInteger(n) && n>0 && n<=1000000000;
const deskNorm = s => String(s||'').normalize('NFKC').trim().replace(/\s+/g,' ').toLowerCase();
function deskRulesParse(raw){try { const a=JSON.parse(raw||'{}');return a && typeof a==='object' && !Array.isArray(a)?a:{} } catch {return {}}}
async function deskSettings(env){return deskRulesParse((await first(env,"SELECT value FROM meta WHERE key='staff_routing_v1'"))?.value)}
async function deskOwner(env,tok){const u=await auth(env,tok,true);if(!u.deskManager)fail('Owner access required.');return u}
async function deskSet(env,tok,key,dest,rank){await deskOwner(env,tok);if(env.STAFF_DESK_WRITES==='disabled')fail('Recording is not enabled.');if(typeof key!=='string'||!(key==='*'||/^p[0-9a-f]{40}$/.test(key))||!/^d[0-9a-f]{40}$/.test(dest)||!(rank===null||Number.isInteger(rank)&&rank>=1&&rank<=999))fail('Invalid request.');
 const k=key+':'+dest;await run(env,"INSERT INTO meta(key,value) VALUES('staff_routing_v1',json_object(?1,?2)) ON CONFLICT(key) DO UPDATE SET value=json_patch(COALESCE(meta.value,'{}'),json_object(?1,?2))",k,rank);return true}
async function deskSheet(env,action,args){let v;try{v=await callGas(env,action,args,19000)}catch{throw Error('sheet unavailable')}if(!v?.ok||v.result==null){if(v?.error==='STALE')deskFail();if(v?.error==='CAP')fail('Quantity exceeds request.');throw Error('sheet unavailable')}return v.result}
async function deskOffers(env){
 const writeEnabled=env.STAFF_DESK_WRITES!=='disabled';
 const [raw,rules,ext]=await Promise.all([sotaiRequests(env),deskSettings(env),deskSheet(env,'employeeSheetList',[]).catch(()=>null)]);
 let publicNames={};try{publicNames=JSON.parse(env.STAFF_PUBLIC_LABELS||'{}')||{}}catch{};const rawLabel=async id=>{const k=await deskId('d',['raw',id]),alias=publicNames[k];return typeof alias==='string'&&alias.length>=1&&alias.length<=40?alias:(rawPartners.size===1?'Wholesale':'Wholesale '+k.slice(1,7).toUpperCase())};
 const rawPartners=new Set(raw.map(r=>r.partner));const options=await Promise.all(raw.map(async r=>({sku:await deskId('p',['素体',r.cardId]),dest:await deskId('d',['raw',r.partner]),src:'raw',target:r,category:'素体',name:r.name,number:r.number||'',set:r.set||'',image:r.image||'',label:await rawLabel(r.partner),cap:r.buyCap??null,unit:r.base,remain:r.remaining==='UNLIMITED'?null:r.remaining})));
 for(const x of (Array.isArray(ext)?ext:[])){
  if(!x||typeof x.id!=='string'||!['PSA','BOX','素体'].includes(x.category)||!deskNum(x.unit)||!Number.isSafeInteger(x.remain)||x.remain<1||!x.source||!x.name||!x.signature)continue;
  options.push({sku:await deskId('p',[x.category,x.productKey]),dest:await deskId('d',['sheet',x.source]),src:'sheet',target:x,category:x.category,name:x.name,number:x.number||'',set:'',image:'',label:x.label,cap:x.unit,unit:x.unit,remain:x.remain});
 }
 const out=new Map();
 for(const o of options){const k=JSON.stringify([o.sku,o.dest,o.unit,o.cap]);let g=out.get(k);
  if(!g){g={...o,alloc:[],remain:0,rawOrder:0};delete g.target;out.set(k,g)}
  g.alloc.push(o.target);g.remain=(g.remain===null||o.remain===null)?null:g.remain+o.remain;
  g.writeEnabled=writeEnabled;g.rank=rules[o.sku+':'+o.dest]??rules['*:'+o.dest]??100;
 }
 for(const g of out.values()){
  if(g.src==='raw'){
   g.multiPrice=g.alloc.some(r=>r.base!==g.unit||r.buyCap!==g.cap);g.alloc.sort((a,b)=>Number(a.remaining==='UNLIMITED')-Number(b.remaining==='UNLIMITED')||String(a.created).localeCompare(String(b.created))||a.id.localeCompare(b.id));
   g.version=await deskId('v',g.alloc.map(r=>[r.id,r.remaining,r.current,r.buyCap,r.updated,r.feePct]));
  }else{
   g.alloc.sort((a,b)=>a.order-b.order);
   // Source rows with different daily units must never be silently combined.
   g.multiPrice=g.alloc.some(r=>r.unit!==g.unit);g.version=await deskId('v',g.alloc.map(r=>[r.id,r.signature]));
  }
 }
 return {offers:[...out.values()],sheetAvailable:Array.isArray(ext)};
}
function deskPublic(o){return {sku:o.sku,dest:o.dest,source:o.src,category:o.category,name:o.name,number:o.number,set:o.set,image:o.image,label:o.label,cap:o.cap,unit:o.unit,remain:o.remain,rank:o.rank,version:o.version,writable:o.writeEnabled===true&&!o.multiPrice&&(o.src==='raw'||o.alloc.every(r=>r.writable))}}
async function deskList(env){const d=await deskOffers(env);return {items:d.offers.map(deskPublic).sort((a,b)=>a.name.localeCompare(b.name,'ja')||a.rank-b.rank||a.label.localeCompare(b.label,'ja')),sheetAvailable:d.sheetAvailable}}
async function deskRawRecord(env,req,offer,x,ipKey,fp){
 const at=nowIso(), now=Date.now(), q=offer.alloc;let left=x.qty;const plan=[];
 for(const r of q){if(!left)break;const n=r.remaining==='UNLIMITED'?left:Math.min(r.remaining,left);if(n<1)continue;if(r.max!=null&&r.current>r.max)fail('Price exceeds maximum.');plan.push([r,n]);left-=n}
 if(left)fail('Quantity exceeds request.');
 const st=(s,...v)=>env.DB.prepare(s).bind(...v), reply={qty:x.qty,unit:x.unit,receipt:x.key,status:"applied"};
 const batch=[st("INSERT INTO staff_receipts(id,fp,reply,created) VALUES(?,?,?,?)",x.key,fp,JSON.stringify(reply),at),
 st("INSERT INTO fails(key,n,expires_at) VALUES(?,1,?) ON CONFLICT(key) DO UPDATE SET n=CASE WHEN expires_at>? THEN n+1 ELSE 1 END,expires_at=CASE WHEN expires_at>? THEN expires_at ELSE excluded.expires_at END",ipKey,now+600000,now,now),
 st("INSERT INTO staff_guard(ok) SELECT CASE WHEN n<=? THEN 1 ELSE 0 END FROM fails WHERE key=?",STAFF_RECORD_LIMIT,ipKey)];
 for(const [r,n] of plan){
  batch.push(st(`INSERT INTO staff_guard(ok) SELECT COALESCE((SELECT CASE WHEN r.status='ACTIVE' AND r.card_id=?2 AND r.updated_at IS ?3 AND p.active=1 AND c.removed=0 AND c.base=?4 AND p.rates=?5 AND COALESCE(p.fee_pct,?)=?7 AND (r.quantity IS NULL OR r.quantity-COALESCE((SELECT SUM(qty) FROM acquisitions WHERE request_id=r.id),0)>=?8) THEN 1 ELSE 0 END FROM requests r JOIN cards c ON c.id=r.card_id JOIN partners p ON p.id=r.partner_id WHERE r.id=?1),0)`,r.id,r.cardId,r.updated,r.base,formatRates(r.rates),DEFAULT_FEE_PCT,r.feePct,n));
  batch.push(st("INSERT INTO acquisitions(id,request_id,qty,unit,at,fee_pct) VALUES(?,?,?,?,?,?)",uuid(),r.id,n,r.current,at,r.feePct));
 }
 batch.push(st("DELETE FROM staff_guard"));try{await env.DB.batch(batch)}catch{
  const saved=await first(env,"SELECT fp,reply FROM staff_receipts WHERE id=?",x.key);if(saved&&saved.fp===fp)return JSON.parse(saved.reply);
  if((await first(env,"SELECT n FROM fails WHERE key=? AND expires_at>?",ipKey,now))?.n>=STAFF_RECORD_LIMIT)fail('Try again later.');deskFail();
 }
 return reply;
}
async function deskKnownSheet(env,x,fp){
 const seen=await first(env,'SELECT fp,started,state FROM staff_sheet_ops WHERE id=?',x.key);
 if(!seen)return null;if(seen.fp!==fp)fail('Invalid request.');
 const r=await deskSheet(env,'employeeSheetReceipt',[x.key,fp]);if(r.found)return {receipt:x.key,qty:r.qty,unit:r.unit,status:r.status};
 return {receipt:x.key,qty:x.qty,unit:x.unit,status:seen.state==='rejected'?'rejected':Date.now()-seen.started>120000?'review':'pending'};
}
async function deskRecord(env,req,x){
 if(env.STAFF_DESK_WRITES==='disabled')fail('Recording is not enabled.');
 if(!x||typeof x!=='object'||!deskValidKey(x.key)||!/^p[0-9a-f]{40}$/.test(x.sku)||!/^d[0-9a-f]{40}$/.test(x.dest)||!/^v[0-9a-f]{40}$/.test(x.version)||!deskNum(x.unit)||!Number.isInteger(x.qty)||x.qty<1||x.qty>STAFF_QTY_MAX)fail('Invalid request.');
 const fp=await deskId('f',[x.sku,x.dest,x.version,x.unit,x.qty]);const saved=await first(env,'SELECT fp,reply FROM staff_receipts WHERE id=?',x.key);if(saved){if(saved.fp!==fp)fail('Invalid request.');return JSON.parse(saved.reply)}
 const ipKey='desk:'+ipBucket(req.ip), now=Date.now();if((await first(env,"SELECT n FROM fails WHERE key=? AND expires_at>?",ipKey,now))?.n>=STAFF_RECORD_LIMIT)fail('Try again later.');
 // Cross-service idempotency: the source receipt is authoritative after ambiguous network timeouts.
 if(x.source==='sheet'){const known=await deskKnownSheet(env,x,fp);if(known)return known;const prev=await deskSheet(env,'employeeSheetReceipt',[x.key,fp]);if(prev.found)return {receipt:x.key,qty:prev.qty,unit:prev.unit,status:prev.status}}
 const {offers}=await deskOffers(env);const o=offers.find(z=>z.sku===x.sku&&z.dest===x.dest&&z.version===x.version);
 if(!o||o.version!==x.version||!deskPublic(o).writable||o.src!==x.source)deskFail();if(o.remain!==null&&x.qty>o.remain)fail('Quantity exceeds request.');
 if(o.cap!=null&&x.unit>o.cap||x.unit>o.unit)fail('Price exceeds maximum.');if(o.src==='sheet'&&x.unit!==o.unit)fail('Price must match the source.');
 if(o.src==='raw')return deskRawRecord(env,req,o,x,ipKey,fp);
 // Do not charge writes to the real sheet for validation; the source performs its own atomic commit and readback.
 await run(env,"INSERT INTO fails(key,n,expires_at) VALUES(?,1,?) ON CONFLICT(key) DO UPDATE SET n=CASE WHEN expires_at>? THEN n+1 ELSE 1 END,expires_at=CASE WHEN expires_at>? THEN expires_at ELSE excluded.expires_at END",ipKey,now+600000,now,now);
 if((await first(env,'SELECT n FROM fails WHERE key=?',ipKey))?.n>STAFF_RECORD_LIMIT)fail('Try again later.');
 const claimed=await first(env,"INSERT INTO staff_sheet_ops(id,fp,started,state) VALUES(?,?,?,'sending') ON CONFLICT(id) DO NOTHING RETURNING id",x.key,fp,now);if(!claimed)return await deskKnownSheet(env,x,fp);
 let ack;try{ack=await deskSheet(env,'employeeSheetRecord',[{key:x.key,fp,qty:x.qty,unit:x.unit,rows:o.alloc.map(r=>({id:r.id,source:r.source,signature:r.signature}))}])}catch(e){if(['Quantity exceeds request.','Request is not active.','Invalid request.'].includes(e.message)){await run(env,"UPDATE staff_sheet_ops SET state='rejected' WHERE id=? AND fp=?",x.key,fp);throw e}return {receipt:x.key,qty:x.qty,unit:x.unit,status:'review'}}
 if(ack.receipt!==x.key||ack.qty!==x.qty||ack.unit!==x.unit)throw Error('receipt mismatch');
 if(ack.status!=='applied'){if(!['pending','review'].includes(ack.status))throw Error('unknown receipt status');return ack;}
 await run(env,"INSERT OR IGNORE INTO staff_receipts(id,fp,reply,created) VALUES(?,?,?,?)",x.key,fp,JSON.stringify(ack),nowIso());return ack;
}

const ACTIONS = {
  deskStatus:[1,async(env,ctx,req,a)=>{const x=a[0]||{};if(!deskValidKey(x.key)||!['sheet','raw'].includes(x.source))fail('Invalid request.');const fp=await deskId('f',[x.sku,x.dest,x.version,x.unit,x.qty]);const saved=await first(env,'SELECT fp,reply FROM staff_receipts WHERE id=?',x.key);if(saved){if(saved.fp!==fp)fail('Invalid request.');return {...JSON.parse(saved.reply),status:'applied'}}if(x.source==='sheet'){const known=await deskKnownSheet(env,x,fp);if(known)return known;const r=await deskSheet(env,'employeeSheetReceipt',[x.key,fp]);if(r.found)return r}return {status:'not-found'}}],
  deskList: [0,env=>deskList(env)], deskRecord:[1,(env,ctx,req,a)=>deskRecord(env,req,...a)],
  deskRules:[1,async(env,ctx,req,a)=>{await deskOwner(env,a[0]);return {catalog:await deskList(env),rules:await deskSettings(env)}}], deskSetRank:[4,(env,ctx,req,a)=>deskSet(env,...a)],
  login: [2, (env, ctx, req, a) => login(env, req, ...a)], logout: [1, (env, ctx, req, a) => logout(env, ...a)],
  bootstrap: [1, (env, ctx, req, a) => bootstrap(env, ctx, ...a)], getPrices: [2, (env, ctx, req, a) => getPrices(env, a[0])],
  submitRequests: [2, (env, ctx, req, a) => submitRequests(env, ...a)], listRequests: [1, (env, ctx, req, a) => listRequests(env, ctx, ...a)],
  sotaiList: [0, (env) => sotaiList(env)], sotaiRecord: [2, (env, ctx, req, a) => sotaiRecord(env, req, ...a)],
  updateRequest: [5, (env, ctx, req, a) => updateRequest(env, ...a)], recordAcquisition: [4, (env, ctx, req, a) => recordAcquisition(env, ...a)],
  markAcquisitions: [4, (env, ctx, req, a) => markAcquisitions(env, ...a)], deleteAcquisition: [2, (env, ctx, req, a) => deleteAcquisition(env, ...a)], listPartners: [1, (env, ctx, req, a) => listPartners(env, ...a)],
  savePartner: [2, (env, ctx, req, a) => savePartner(env, ...a)], getFavorites: [1, (env, ctx, req, a) => getFavorites(env, ...a)],
  setFavorite: [3, (env, ctx, req, a) => setFavorite(env, ...a)], previewPrices: [3, (env, ctx, req, a) => previewPrices(env, a[0], a[1])],
  priceChanges: [1, (env, ctx, req, a) => priceChanges(env, ...a)], cardHistory: [2, (env, ctx, req, a) => cardHistory(env, ...a)],
  catalogStatus: [1, (env, ctx, req, a) => catalogStatus(env, ...a)], refreshCatalog: [1, (env, ctx, req, a) => refreshCatalog(env, ...a)],
  getSettings: [1, (env, ctx, req, a) => getSettings(env, ...a)], saveSettings: [2, (env, ctx, req, a) => saveSettings(env, ...a)],
  raiseMax: [3, (env, ctx, req, a) => raiseMax(env, ctx, ...a)], notifications: [1, (env, ctx, req, a) => notifications(env, ctx, ...a)],
  adminOverview: [1, (env, ctx, req, a) => adminOverview(env, ctx, ...a)], feeReport: [2, (env, ctx, req, a) => feeReport(env, ...a)],
  acquisitionList: [2, (env, ctx, req, a) => acquisitionList(env, ...a)],
  partnerAcquisitions: [2, (env, ctx, req, a) => partnerAcquisitions(env, ...a)],
  getMarkup: [1, (env, ctx, req, a) => getMarkup(env, ...a)], markupImpact: [2, (env, ctx, req, a) => markupImpact(env, ...a)], adjustRates: [3, (env, ctx, req, a) => adjustRates(env, ...a)], saveMarkup: [2, (env, ctx, req, a) => saveMarkup(env, ctx, ...a)],
  applySignup: [1, (env, ctx, req, a) => applySignup(env, req, ...a)], signupCount: [1, (env, ctx, req, a) => signupCount(env, ...a)], listSignups: [1, (env, ctx, req, a) => listSignups(env, ...a)], decideSignup: [3, (env, ctx, req, a) => decideSignup(env, ...a)], listStaff: [1, (env, ctx, req, a) => listStaff(env, ...a)], setStaff: [3, (env, ctx, req, a) => setStaff(env, ...a)],
  filterOptions: [1, (env, ctx, req, a) => filterOptions(env, ...a)], filterCount: [2, (env, ctx, req, a) => filterCount(env, ...a)]
};
function corsHeaders(origin) { const h = { 'X-Content-Type-Options': 'nosniff', Vary: 'Origin' }; if (origin === ORIGIN || origin === STAFF_ORIGIN) { h['Access-Control-Allow-Origin'] = origin; h['Access-Control-Allow-Methods'] = 'GET, POST, OPTIONS'; h['Access-Control-Allow-Headers'] = 'Content-Type'; h['Access-Control-Expose-Headers'] = 'ETag'; h['Access-Control-Max-Age'] = '600' } return h }
const json = (origin, obj, status = 200) => new Response(typeof obj === 'string' ? obj : JSON.stringify(obj), { status, headers: { ...corsHeaders(origin), 'Cache-Control': 'no-store', 'Content-Type': 'application/json; charset=utf-8' } });
async function boundedText(request, limit) { if (Number(request.headers.get('Content-Length') || 0) > limit) throw Error('size'); const t = await request.text(); if (t.length > limit) throw Error('size'); return t }
async function handleRpc(request, env, ctx, origin) {
  if (origin !== ORIGIN && origin !== STAFF_ORIGIN) return json(origin, { ok: false, error: 'Origin not allowed.' }, 403);
  let body; try { body = JSON.parse(await boundedText(request, 140000)); if (!body || typeof body.action !== 'string' || !Object.prototype.hasOwnProperty.call(ACTIONS, body.action) || !Array.isArray(body.args)) throw Error('invalid') } catch { return json(origin, { ok: false, error: 'Invalid request.' }, 400) }
  if (origin === STAFF_ORIGIN && !STAFF_ACTIONS.has(body.action)) return json(origin, { ok: false, error: 'Origin not allowed.' }, 403);
  const [arity, fn] = ACTIONS[body.action];
  if (body.args.length !== arity && !(body.action === 'recordAcquisition' && body.args.length === 5)) return json(origin, { ok: false, error: 'Invalid request.' });
  try {
    await ensureSchema(env);
    const result = await fn(env, ctx, { ip: request.headers.get('CF-Connecting-IP') || '' }, body.args);
    if (MUTATIONS.has(body.action) || body.action==='deskRecord' && body.args[0]?.source==='raw') ctx.waitUntil(mirror(env));
    if (result && result[RAW]) return json(origin, '{"ok":true,"result":' + result[RAW] + '}');
    return json(origin, { ok: true, result: result === undefined ? null : result });
  } catch (err) {
    if (!(err instanceof UserError)) console.error(JSON.stringify({ message: 'Wholesale API error', action: body.action, error: String(err?.stack || err) }));
    const msg = String(err?.message || '');
    return json(origin, { ok: false, error: err instanceof UserError && PUBLIC_ERRORS.has(msg) ? msg : 'Request failed. Please try again.' });
  }
}
// Ask Apps Script to copy the latest data to the spreadsheet (lists, 集荷リスト, TCK買取管理). Runs after the response is sent.
async function mirror(env) { try { await callGas(env, 'mirror', []) } catch (e) { console.error(JSON.stringify({ message: 'Mirror request failed', error: String(e) })) } }
async function handleSync(request, env, ctx, path, url) {
  if (!env.GAS_KEY || !eq(request.headers.get('X-Sync-Key') || '', env.GAS_KEY)) return json(null, { ok: false, error: 'Forbidden' }, 403);
  await ensureSchema(env);
  const slot = url.searchParams.get('slot') || '', version = url.searchParams.get('version') || '', quiet = url.searchParams.get('quiet') === '1';
  try {
    if (path === '/sync/state' && request.method === 'GET') { const m = await getMeta(env, ['version', 'slot', 'count', 'synced_at', 'markup']); let mk = null; try { mk = markupOk(JSON.parse(m.markup || 'null')) } catch { } delete m.markup; return json(null, { ok: true, ...m, markup: mk || DEFAULT_MARKUP }) }
    if (path === '/sync/dump' && request.method === 'GET') return json(null, { ok: true, ...(await syncDump(env)) });
    if (request.method !== 'POST') return json(null, { ok: false, error: 'Method not allowed' }, 405);
    const body = await boundedText(request, 3000000);
    if (path === '/sync/cards') { if (!/^\d{4}-\d{2}-\d{2} (00|03|12|15):00$/.test(slot)) throw Error('slot'); return json(null, await syncCards(env, slot, body, quiet)) }
    if (path === '/sync/commit') { if (!/^\d{4}-\d{2}-\d{2} (00|03|12|15):00$/.test(slot) || !version) throw Error('slot/version'); return json(null, await syncCommit(env, ctx, slot, version, body, quiet)) }
    if (path === '/sync/meta') { const x = JSON.parse(body), s = []; for (const k of ['catalog_error', 'export_at', 'export_error']) if (k in x) s.push(setMeta(env, k, x[k] == null ? null : typeof x[k] === 'string' ? x[k] : JSON.stringify(x[k]))); if (s.length) await env.DB.batch(s); return json(null, { ok: true }) }
    if (path === '/sync/import') return json(null, await syncImport(env, url.searchParams.get('kind'), body));
    return json(null, { ok: false, error: 'Not found' }, 404);
  } catch (err) { console.error(JSON.stringify({ message: 'Sync error', path, error: String(err?.stack || err) })); return json(null, { ok: false, error: String(err?.message || err) }, 500) }
}
export default {
  async fetch(request, env, ctx) {
    const origin = request.headers.get('Origin'), url = new URL(request.url), path = url.pathname;
    if (request.method === 'OPTIONS') return new Response(null, { status: 204, headers: corsHeaders(origin) });
    if (path === '/health' && request.method === 'GET') return json(origin, { ok: true, service: 'TCK Wholesale' });
    if (path === '/catalog' && request.method === 'GET') { try { await ensureSchema(env); return await publicCatalog(env, request, origin) } catch (e) { console.error(String(e)); return json(origin, { ok: false, error: 'Catalog unavailable.' }, 503) } }
    if (path === '/rpc' && request.method === 'POST') return handleRpc(request, env, ctx, origin);
    if (path.startsWith('/sync/')) return handleSync(request, env, ctx, path, url);
    return json(origin, { ok: false, error: 'Not found.' }, 404);
  }
};
