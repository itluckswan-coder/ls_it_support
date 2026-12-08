/* LUX FO — shift-close checker for Front Office (API on Cloudflare Workers + D1)
 * Serves /api/*; every other path is the static web app (../fo-app).
 * Same building blocks as the sales system (worker/): PBKDF2 passwords, hashed session tokens, login lockout. */

const ROLES = ['fo', 'fo_head', 'gm', 'acc', 'admin'];
const ROLE_TH = { fo: 'พนักงาน FO', fo_head: 'หัวหน้า FO', gm: 'ผู้บริหาร / GM', acc: 'บัญชี', admin: 'ผู้ดูแลระบบ (IT)' };
// what each role may do; the web app mirrors this to show or hide menus, the server enforces it
const PERM = {
  close: ['fo', 'fo_head', 'admin'],          // check documents and save a shift close
  review: ['fo_head', 'gm', 'admin'],         // decide notes left on a shift close
  dash: ['fo_head', 'gm', 'acc', 'admin'],    // executive dashboard
  users: ['admin']                            // manage accounts
};
const SITES = ['resort', 'boutique', 'manee'];
const PBKDF2_ITER = 10000; // modest so login fits the Workers free-plan CPU budget (same as the sales system)
const SESSION_DAYS = { remember: 30, normal: 1 };
const AI_DAILY_LIMIT = 400;            // photos read by AI per user per day
const MAX_IMAGE_BYTES = 1500000;       // base64-decoded size of one photo
const MAX_SHIFT_BYTES = 200000;        // one saved shift close

/* ---------------- helpers ---------------- */
const now = () => new Date(Date.now() + 7 * 3600e3).toISOString().slice(0, 19); // Thailand time (UTC+7)
const json = (data, status = 200) => new Response(JSON.stringify(data), {
  status, headers: { 'content-type': 'application/json; charset=utf-8', 'cache-control': 'no-store', 'x-content-type-options': 'nosniff' }
});
class HttpError extends Error { constructor(status, msg) { super(msg); this.status = status; } }
const fail = (status, msg) => { throw new HttpError(status, msg); };
const hex = buf => Array.from(new Uint8Array(buf), b => b.toString(16).padStart(2, '0')).join('');
const randomHex = n => hex(crypto.getRandomValues(new Uint8Array(n)));
const sha256 = async s => hex(await crypto.subtle.digest('SHA-256', new TextEncoder().encode(s)));
const clean = (s, n = 120) => String(s == null ? '' : s).trim().slice(0, n);

async function hashPassword(pw, saltHex) {
  const salt = saltHex || randomHex(16);
  const key = await crypto.subtle.importKey('raw', new TextEncoder().encode(pw), 'PBKDF2', false, ['deriveBits']);
  const bits = await crypto.subtle.deriveBits({ name: 'PBKDF2', hash: 'SHA-256', salt: new TextEncoder().encode(salt), iterations: PBKDF2_ITER }, key, 256);
  return { hash: hex(bits), salt };
}
function safeEqual(a, b) {
  if (typeof a !== 'string' || typeof b !== 'string' || a.length !== b.length) return false;
  let r = 0; for (let i = 0; i < a.length; i++) r |= a.charCodeAt(i) ^ b.charCodeAt(i);
  return r === 0;
}
async function readJson(req) { try { return await req.json(); } catch (e) { fail(400, 'ข้อมูลไม่ถูกต้อง'); } }
const can = (u, p) => PERM[p].includes(u.role);
const need = (u, p) => { if (!can(u, p)) fail(403, 'บัญชีนี้ไม่มีสิทธิ์ทำรายการนี้'); };
const userSites = u => u.role === 'admin' || !Array.isArray(u.sites) || !u.sites.length ? SITES : SITES.filter(s => u.sites.includes(s));
const publicUser = row => Object.assign(JSON.parse(row.data), { id: row.id, email: row.email });
const checkPassword = pw => { if (String(pw || '').length < 8) fail(400, 'รหัสผ่านต้องมีอย่างน้อย 8 ตัว'); };

/* ---------------- auth ---------------- */
const userCount = async env => (await env.DB.prepare('SELECT COUNT(*) AS n FROM users').first()).n;
async function createSession(env, userId, remember) {
  const token = randomHex(32);
  await env.DB.prepare('INSERT INTO sessions (token_hash, user_id, expires_at, created_at) VALUES (?, ?, ?, ?)')
    .bind(await sha256(token), userId, Date.now() + (remember ? SESSION_DAYS.remember : SESSION_DAYS.normal) * 864e5, now()).run();
  return token;
}
async function authUser(req, env) {
  const m = /^Bearer ([0-9a-f]{64})$/.exec(req.headers.get('authorization') || '');
  if (!m) fail(401, 'กรุณาเข้าสู่ระบบ');
  const th = await sha256(m[1]);
  const s = await env.DB.prepare('SELECT user_id, expires_at FROM sessions WHERE token_hash = ?').bind(th).first();
  if (!s || s.expires_at < Date.now()) fail(401, 'เซสชันหมดอายุ กรุณาเข้าสู่ระบบใหม่');
  const row = await env.DB.prepare('SELECT * FROM users WHERE id = ?').bind(s.user_id).first();
  if (!row) fail(401, 'ไม่พบผู้ใช้');
  const u = publicUser(row);
  if (u.status === 'disabled') fail(403, 'บัญชีนี้ถูกปิดใช้งาน');
  u._tokenHash = th; u._version = row.version;
  return u;
}
async function saveUserRow(env, u) {
  const { id, email, _tokenHash, _version, ...rest } = u;
  await env.DB.prepare('UPDATE users SET email = ?, data = ?, version = version + 1, updated_at = ? WHERE id = ?')
    .bind(email, JSON.stringify(rest), now(), id).run();
}
const audit = (env, user, action, ref, note) => env.DB.prepare('INSERT INTO audit (at, user_id, action, ref, note) VALUES (?, ?, ?, ?, ?)')
  .bind(now(), user ? user.id : null, action, ref || null, note ? String(note).slice(0, 500) : null).run();

async function login(req, env) {
  const { email, password, remember } = await readJson(req);
  const ident = clean(email).toLowerCase();
  if (!ident || !password) fail(400, 'กรุณากรอกอีเมลหรือรหัสพนักงาน และรหัสผ่าน');
  const lf = await env.DB.prepare('SELECT * FROM login_fail WHERE ident = ?').bind(ident).first();
  if (lf && lf.count >= 5 && Date.now() - lf.first_at < 15 * 60e3) fail(429, 'ใส่รหัสผิดหลายครั้ง กรุณารอ 15 นาทีแล้วลองใหม่');
  // email, the part before @, or the employee code
  const row = await env.DB.prepare("SELECT * FROM users WHERE email = ? OR (instr(email, '@') > 0 AND lower(substr(email, 1, instr(email, '@') - 1)) = ?) OR lower(json_extract(data, '$.empCode')) = ? LIMIT 1")
    .bind(ident, ident, ident).first();
  const check = row && row.pw_hash ? await hashPassword(String(password), row.pw_salt) : null;
  if (!row || !check || !safeEqual(check.hash, row.pw_hash)) {
    const fresh = !lf || Date.now() - lf.first_at >= 15 * 60e3;
    await env.DB.prepare('INSERT INTO login_fail (ident, count, first_at) VALUES (?, 1, ?) ON CONFLICT(ident) DO UPDATE SET count = ?, first_at = ?')
      .bind(ident, Date.now(), fresh ? 1 : lf.count + 1, fresh ? Date.now() : lf.first_at).run();
    fail(401, 'อีเมล/รหัสพนักงาน หรือรหัสผ่านไม่ถูกต้อง');
  }
  const u = publicUser(row);
  if (u.status === 'disabled') fail(403, 'บัญชีนี้ถูกปิดใช้งาน กรุณาติดต่อผู้ดูแลระบบ');
  await env.DB.prepare('DELETE FROM login_fail WHERE ident = ?').bind(ident).run();
  u.lastLogin = now();
  await saveUserRow(env, u);
  await env.DB.prepare('DELETE FROM sessions WHERE expires_at < ?').bind(Date.now()).run();
  return json({ token: await createSession(env, u.id, !!remember), user: u });
}

// first start: the very first account becomes the system admin
async function setup(req, env) {
  if (await userCount(env)) fail(409, 'ตั้งค่าระบบแล้ว กรุณาเข้าสู่ระบบ');
  const b = await readJson(req);
  const email = clean(b.email).toLowerCase(), name = clean(b.name, 80);
  if (!/^[^@\s]+@[^@\s]+\.[^@\s]+$/.test(email) || !name) fail(400, 'กรุณากรอกชื่อและอีเมลให้ถูกต้อง');
  checkPassword(b.password);
  const { hash, salt } = await hashPassword(String(b.password));
  const id = 'u_' + randomHex(6);
  await env.DB.prepare('INSERT INTO users (id, email, data, pw_hash, pw_salt, version, updated_at) VALUES (?, ?, ?, ?, ?, 1, ?)')
    .bind(id, email, JSON.stringify({ name, role: 'admin', sites: [], status: 'active', empCode: '', createdAt: now(), lastLogin: now() }), hash, salt, now()).run();
  const row = await env.DB.prepare('SELECT * FROM users WHERE id = ?').bind(id).first();
  await audit(env, { id }, 'setup', id);
  return json({ token: await createSession(env, id, false), user: publicUser(row) });
}

/* ---------------- users ---------------- */
function userInput(b, isNew) {
  const out = {};
  if (isNew || b.name != null) { out.name = clean(b.name, 80); if (!out.name) fail(400, 'กรุณากรอกชื่อ'); }
  if (isNew || b.role != null) { if (!ROLES.includes(b.role)) fail(400, 'บทบาทไม่ถูกต้อง'); out.role = b.role; }
  if (b.sites != null) { if (!Array.isArray(b.sites)) fail(400, 'สาขาไม่ถูกต้อง'); out.sites = b.sites.filter(s => SITES.includes(s)); }
  if (b.empCode != null) out.empCode = clean(b.empCode, 30);
  if (b.phone != null) out.phone = clean(b.phone, 30);
  if (b.status != null) { if (!['active', 'disabled'].includes(b.status)) fail(400, 'สถานะไม่ถูกต้อง'); out.status = b.status; }
  return out;
}
async function listUsers(env, me) {
  const rows = (await env.DB.prepare('SELECT * FROM users ORDER BY email').all()).results.map(publicUser);
  if (can(me, 'users')) return json({ users: rows, roles: ROLE_TH, sites: SITES });
  // everyone else gets a short list (names for the receiver box and the dashboards)
  return json({ users: rows.filter(u => u.status !== 'disabled').map(u => ({ id: u.id, name: u.name, role: u.role, sites: u.sites || [] })), roles: ROLE_TH, sites: SITES });
}
async function createUser(req, env, me) {
  need(me, 'users');
  const b = await readJson(req);
  const email = clean(b.email).toLowerCase();
  if (!/^[^@\s]+@[^@\s]+\.[^@\s]+$/.test(email)) fail(400, 'อีเมลไม่ถูกต้อง');
  if (await env.DB.prepare('SELECT 1 FROM users WHERE email = ?').bind(email).first()) fail(409, 'อีเมลนี้มีผู้ใช้แล้ว');
  const data = Object.assign({ sites: [], status: 'active', empCode: '', createdAt: now(), mustChange: true }, userInput(b, true));
  if (data.empCode && await env.DB.prepare("SELECT 1 FROM users WHERE lower(json_extract(data, '$.empCode')) = ?").bind(data.empCode.toLowerCase()).first()) fail(409, 'รหัสพนักงานนี้มีผู้ใช้แล้ว');
  const pw = String(b.password || env.DEFAULT_PASSWORD || ''); checkPassword(pw);
  const { hash, salt } = await hashPassword(pw);
  const id = 'u_' + randomHex(6);
  await env.DB.prepare('INSERT INTO users (id, email, data, pw_hash, pw_salt, version, updated_at) VALUES (?, ?, ?, ?, ?, 1, ?)')
    .bind(id, email, JSON.stringify(data), hash, salt, now()).run();
  await audit(env, me, 'user.create', id, `${email} ${data.role}`);
  return json({ user: publicUser(await env.DB.prepare('SELECT * FROM users WHERE id = ?').bind(id).first()) });
}
async function updateUser(req, env, me, id) {
  need(me, 'users');
  const row = await env.DB.prepare('SELECT * FROM users WHERE id = ?').bind(id).first();
  if (!row) fail(404, 'ไม่พบผู้ใช้');
  const b = await readJson(req), u = publicUser(row), ch = userInput(b, false);
  if (b.email != null) {
    const email = clean(b.email).toLowerCase();
    if (!/^[^@\s]+@[^@\s]+\.[^@\s]+$/.test(email)) fail(400, 'อีเมลไม่ถูกต้อง');
    if (email !== u.email && await env.DB.prepare('SELECT 1 FROM users WHERE email = ?').bind(email).first()) fail(409, 'อีเมลนี้มีผู้ใช้แล้ว');
    u.email = email;
  }
  // never leave the system without an active admin
  const losesAdmin = u.role === 'admin' && ((ch.role && ch.role !== 'admin') || ch.status === 'disabled');
  if (losesAdmin) {
    const n = (await env.DB.prepare("SELECT COUNT(*) AS n FROM users WHERE json_extract(data, '$.role') = 'admin' AND IFNULL(json_extract(data, '$.status'), 'active') != 'disabled'").first()).n;
    if (n <= 1) fail(400, 'ต้องมีผู้ดูแลระบบที่ใช้งานได้อย่างน้อย 1 คน');
  }
  Object.assign(u, ch);
  await saveUserRow(env, u);
  if (b.password) {
    checkPassword(b.password);
    const { hash, salt } = await hashPassword(String(b.password));
    await env.DB.prepare('UPDATE users SET pw_hash = ?, pw_salt = ? WHERE id = ?').bind(hash, salt, id).run();
    u.mustChange = true; await saveUserRow(env, u);
    await env.DB.prepare('DELETE FROM sessions WHERE user_id = ?').bind(id).run();
    await audit(env, me, 'user.reset_password', id);
  }
  if (ch.status === 'disabled') await env.DB.prepare('DELETE FROM sessions WHERE user_id = ?').bind(id).run();
  await audit(env, me, 'user.update', id, JSON.stringify(ch));
  return json({ user: publicUser(await env.DB.prepare('SELECT * FROM users WHERE id = ?').bind(id).first()) });
}
async function changeOwnPassword(req, env, me) {
  const { old, password } = await readJson(req);
  const row = await env.DB.prepare('SELECT * FROM users WHERE id = ?').bind(me.id).first();
  const check = await hashPassword(String(old || ''), row.pw_salt);
  if (!safeEqual(check.hash, row.pw_hash)) fail(400, 'รหัสผ่านเดิมไม่ถูกต้อง');
  checkPassword(password);
  const { hash, salt } = await hashPassword(String(password));
  await env.DB.prepare('UPDATE users SET pw_hash = ?, pw_salt = ? WHERE id = ?').bind(hash, salt, me.id).run();
  await env.DB.prepare('DELETE FROM sessions WHERE user_id = ? AND token_hash != ?').bind(me.id, me._tokenHash).run();
  const u = publicUser(row); delete u.mustChange; await saveUserRow(env, u);
  await audit(env, me, 'password.change', me.id);
  return json({ ok: true });
}

/* ---------------- shift closes ---------------- */
// id = <branch>_<yyyymmdd>_<shift>; the web app writes the whole record, the server stamps who and when
const SHIFT_ID = /^(resort|boutique|manee)_(\d{8})_(Morning|Afternoon|Night)$/;
async function listShifts(url, env, me) {
  const q = url.searchParams, where = [], args = [];
  const sites = userSites(me);
  const br = q.get('branch');
  if (br) { if (!sites.includes(br)) return json({ shifts: [] }); where.push('branch = ?'); args.push(br); }
  else { where.push(`branch IN (${sites.map(() => '?').join(',')})`); args.push(...sites); }
  const dayIn = (q.get('dayIn') || '').split(',').filter(d => /^\d{8}$/.test(d));
  if (dayIn.length) { where.push(`day IN (${dayIn.map(() => '?').join(',')})`); args.push(...dayIn); }
  if (/^\d{8}$/.test(q.get('dayFrom') || '')) { where.push('day >= ?'); args.push(q.get('dayFrom')); }
  if (/^\d{8}$/.test(q.get('dayTo') || '')) { where.push('day <= ?'); args.push(q.get('dayTo')); }
  if (q.get('noteOpen') === '1') where.push('note_open = 1');
  const limit = Math.min(1000, Math.max(1, +q.get('limit') || 300));
  const rows = (await env.DB.prepare(`SELECT id, data FROM shifts WHERE ${where.join(' AND ')} ORDER BY day DESC, id LIMIT ${limit}`).bind(...args).all()).results;
  return json({ shifts: rows.map(r => Object.assign(JSON.parse(r.data), { id: r.id })) });
}
async function saveShift(req, env, me, id) {
  need(me, 'close');
  const m = SHIFT_ID.exec(id); if (!m) fail(400, 'รหัสรอบปิดเวรไม่ถูกต้อง');
  if (!userSites(me).includes(m[1])) fail(403, 'บัญชีนี้ไม่มีสิทธิ์ในสาขานี้');
  const body = await req.text();
  if (body.length > MAX_SHIFT_BYTES) fail(413, 'ข้อมูลใหญ่เกินไป');
  let d; try { d = JSON.parse(body); } catch (e) { fail(400, 'ข้อมูลไม่ถูกต้อง'); }
  if (!d || d.branch !== m[1] || d.day !== m[2] || d.shift !== m[3]) fail(400, 'ข้อมูลไม่ตรงกับรอบปิดเวร');
  const prev = await env.DB.prepare('SELECT data FROM shifts WHERE id = ?').bind(id).first();
  d.closedBy = { id: me.id, name: me.name };
  d.savedAt = now();
  if (prev) { const p = JSON.parse(prev.data); d.history = [...(p.history || []), { by: p.closedBy || null, at: p.savedAt || null, status: p.status }].slice(-10); }
  await env.DB.prepare('INSERT INTO shifts (id, branch, day, shift, data, note_open, updated_at, updated_by) VALUES (?, ?, ?, ?, ?, ?, ?, ?) ON CONFLICT(id) DO UPDATE SET data = excluded.data, note_open = excluded.note_open, updated_at = excluded.updated_at, updated_by = excluded.updated_by')
    .bind(id, m[1], m[2], m[3], JSON.stringify(d), d.noteOpen ? 1 : 0, now(), me.id).run();
  await audit(env, me, prev ? 'shift.resave' : 'shift.save', id, d.status);
  return json({ ok: true, shift: Object.assign(d, { id }) });
}
async function reviewShift(req, env, me, id) {
  need(me, 'review');
  const row = await env.DB.prepare('SELECT branch, data FROM shifts WHERE id = ?').bind(id).first();
  if (!row) fail(404, 'ไม่พบรอบปิดเวร');
  if (!userSites(me).includes(row.branch)) fail(403, 'บัญชีนี้ไม่มีสิทธิ์ในสาขานี้');
  const { result, comment } = await readJson(req);
  if (!['system_wrong', 'real_issue'].includes(result)) fail(400, 'ผลการตรวจไม่ถูกต้อง');
  const d = JSON.parse(row.data);
  if (!d.noteOpen) fail(409, 'รอบนี้ตรวจแล้ว');
  d.noteOpen = false;
  d.note = Object.assign({}, d.note, { status: 'closed', reviewer: me.name, reviewerId: me.id, result, comment: clean(comment, 300), closedAt: now() });
  await env.DB.prepare('UPDATE shifts SET data = ?, note_open = 0, updated_at = ?, updated_by = ? WHERE id = ?').bind(JSON.stringify(d), now(), me.id, id).run();
  await audit(env, me, 'shift.review', id, result);
  return json({ ok: true, shift: Object.assign(d, { id }) });
}

/* ---------------- AI photo reading (Anthropic API) ---------------- */
async function readPhoto(req, env, me) {
  need(me, 'close');
  if (!env.ANTHROPIC_API_KEY) fail(503, 'ยังไม่ได้ตั้งค่า AI อ่านรูป (ANTHROPIC_API_KEY) กรุณาแจ้งผู้ดูแลระบบ');
  const { prompt, image, mediaType } = await readJson(req);
  if (!prompt || typeof image !== 'string') fail(400, 'ข้อมูลไม่ครบ');
  if (image.length * 0.75 > MAX_IMAGE_BYTES) fail(413, 'รูปใหญ่เกินไป');
  const day = now().slice(0, 10);
  const used = await env.DB.prepare('SELECT count FROM ai_usage WHERE day = ? AND user_id = ?').bind(day, me.id).first();
  if (used && used.count >= AI_DAILY_LIMIT) fail(429, `วันนี้ใช้ AI อ่านรูปครบ ${AI_DAILY_LIMIT} รูปแล้ว`);
  await env.DB.prepare('INSERT INTO ai_usage (day, user_id, count) VALUES (?, ?, 1) ON CONFLICT(day, user_id) DO UPDATE SET count = count + 1').bind(day, me.id).run();
  const r = await fetch('https://api.anthropic.com/v1/messages', {
    method: 'POST',
    headers: { 'x-api-key': env.ANTHROPIC_API_KEY, 'anthropic-version': '2023-06-01', 'content-type': 'application/json' },
    body: JSON.stringify({
      model: env.AI_MODEL || 'claude-sonnet-5-5', max_tokens: 2000,
      messages: [{ role: 'user', content: [
        { type: 'image', source: { type: 'base64', media_type: /^image\/(jpeg|png|webp)$/.test(mediaType) ? mediaType : 'image/jpeg', data: image } },
        { type: 'text', text: String(prompt).slice(0, 8000) }] }]
    })
  });
  if (r.status === 429 || r.status === 529) fail(429, 'ระบบ AI ไม่ว่าง ลองใหม่อีกครั้ง');
  if (!r.ok) fail(502, 'AI อ่านรูปไม่สำเร็จ (' + r.status + ')');
  const out = await r.json();
  const text = (out.content || []).filter(c => c.type === 'text').map(c => c.text).join('');
  const a = text.indexOf('{'), b = text.lastIndexOf('}');
  let data = null; try { data = JSON.parse(text.slice(a, b + 1)); } catch (e) { /* not JSON */ }
  if (!data) fail(502, 'AI ตอบกลับไม่ใช่ข้อมูลที่อ่านได้');
  return json({ data });
}

/* ---------------- router ---------------- */
async function api(req, env, url) {
  const p = url.pathname.replace(/\/+$/, ''), M = req.method;
  if (p === '/api/health') { await env.DB.prepare('SELECT 1').first(); return json({ ok: true, time: now() }); }
  if (p === '/api/setup' && M === 'GET') return json({ needsSetup: !(await userCount(env)), ai: !!env.ANTHROPIC_API_KEY });
  if (p === '/api/setup' && M === 'POST') return setup(req, env);
  if (p === '/api/login' && M === 'POST') return login(req, env);
  const me = await authUser(req, env);
  if (p === '/api/logout' && M === 'POST') { await env.DB.prepare('DELETE FROM sessions WHERE token_hash = ?').bind(me._tokenHash).run(); return json({ ok: true }); }
  if (p === '/api/me' && M === 'GET') { const { _tokenHash, _version, ...u } = me; return json({ user: u, perms: Object.fromEntries(Object.keys(PERM).map(k => [k, can(me, k)])), sites: userSites(me), ai: !!env.ANTHROPIC_API_KEY }); }
  if (p === '/api/me/password' && M === 'POST') return changeOwnPassword(req, env, me);
  if (p === '/api/users' && M === 'GET') return listUsers(env, me);
  if (p === '/api/users' && M === 'POST') return createUser(req, env, me);
  let m;
  if ((m = /^\/api\/users\/(u_[0-9a-f]{12})$/.exec(p)) && M === 'PUT') return updateUser(req, env, me, m[1]);
  if (p === '/api/shifts' && M === 'GET') return listShifts(url, env, me);
  if ((m = /^\/api\/shifts\/([A-Za-z0-9_]+)$/.exec(p)) && M === 'PUT') return saveShift(req, env, me, m[1]);
  if ((m = /^\/api\/shifts\/([A-Za-z0-9_]+)\/review$/.exec(p)) && M === 'POST') return reviewShift(req, env, me, m[1]);
  if (p === '/api/ai/read' && M === 'POST') return readPhoto(req, env, me);
  fail(404, 'ไม่พบ');
}

export default {
  async fetch(req, env) {
    const url = new URL(req.url);
    if (!url.pathname.startsWith('/api/')) return env.ASSETS.fetch(req);
    try { return await api(req, env, url); }
    catch (e) {
      if (e instanceof HttpError) return json({ error: e.message }, e.status);
      console.error(e);
      return json({ error: 'เซิร์ฟเวอร์ขัดข้อง ลองใหม่อีกครั้ง' }, 500);
    }
  }
};
