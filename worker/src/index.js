/* Luck Swan Sales — API on Cloudflare Workers + D1
 * Serves /api/*; every other path is the static web app (../sales-app). */

const RANK = { sales: 1, acc: 1, head: 2, manager: 3, admin: 4 };
const ALL_PERMS = ['create_quote', 'discount10', 'discount_over', 'view_beo', 'customers', 'staff', 'users', 'edit_prices', 'leave_hr'];
const PBKDF2_ITER = 10000; // kept modest so login fits the Workers free-plan CPU budget
const SESSION_DAYS = { remember: 30, normal: 1 };
const KINDS = ['quote', 'beo', 'staff', 'employees', 'settings', 'catalog', 'task', 'leave', 'roster'];
// properties (สถานที่): a quotation's site (missing = resort); function sheets and staff plans follow their quotation.
// user.sites limits which an account may open (missing or empty = all); admins open all
const SITE_IDS = ['resort', 'boutique', 'maneein'];
const userSites = u => u.role === 'admin' || !Array.isArray(u.sites) || !u.sites.length ? SITE_IDS : SITE_IDS.filter(x => u.sites.includes(x));
const siteOk = (u, site) => userSites(u).includes(site || 'resort');
const quoteSite = async (env, qid) => { const r = qid && await env.DB.prepare("SELECT json_extract(data, '$.site') AS site FROM docs WHERE kind = 'quote' AND id = ?").bind(String(qid)).first(); return r ? r.site || 'resort' : null; };
// may this user see / change this doc? (only quote, beo and staff belong to a property)
async function docSiteOk(env, user, kind, id, data) {
  if (userSites(user).length === SITE_IDS.length) return true;
  if (kind === 'quote') return siteOk(user, data ? data.site : await quoteSite(env, id));
  if (kind === 'beo' || kind === 'staff') { const s = await quoteSite(env, kind === 'beo' ? data && data.quoteId : id); return s == null || siteOk(user, s); }
  if (kind === 'roster') return siteOk(user, (data && data.site) || String(id).split(':')[0]);
  return true;
}
const MAX_IMAGE_BYTES = 1500000;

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
async function readJson(req) {
  try { return await req.json(); } catch (e) { fail(400, 'ข้อมูลไม่ถูกต้อง'); }
}
const can = (u, p) => u.role === 'admin' || !!(u.perms && u.perms[p]);
// the sales side: admin, sales manager and sales roles, and anyone given "สร้างและส่งใบเสนอราคา" (mirrors App.salesRole)
const salesSideOf = u => ['admin', 'manager', 'sales'].includes(u.role) || can(u, 'create_quote');
const publicUser = row => Object.assign(JSON.parse(row.data), { id: row.id, email: row.email });

/* ---------------- auth ---------------- */
async function userCount(env) { return (await env.DB.prepare('SELECT COUNT(*) AS n FROM users').first()).n; }
async function createSession(env, userId, remember) {
  const token = randomHex(32);
  const days = remember ? SESSION_DAYS.remember : SESSION_DAYS.normal;
  await env.DB.prepare('INSERT INTO sessions (token_hash, user_id, expires_at, created_at) VALUES (?, ?, ?, ?)')
    .bind(await sha256(token), userId, Date.now() + days * 864e5, now()).run();
  return token;
}
async function authUser(req, env) {
  const m = /^Bearer ([0-9a-f]{64})$/.exec(req.headers.get('authorization') || '');
  if (!m) fail(401, 'กรุณาเข้าสู่ระบบ');
  const s = await env.DB.prepare('SELECT user_id, expires_at FROM sessions WHERE token_hash = ?').bind(await sha256(m[1])).first();
  if (!s || s.expires_at < Date.now()) fail(401, 'เซสชันหมดอายุ กรุณาเข้าสู่ระบบใหม่');
  const row = await env.DB.prepare('SELECT * FROM users WHERE id = ?').bind(s.user_id).first();
  if (!row) fail(401, 'ไม่พบผู้ใช้');
  const u = publicUser(row);
  if (u.status === 'disabled') fail(403, 'บัญชีนี้ถูกปิดใช้งาน');
  u._tokenHash = await sha256(m[1]);
  return u;
}

async function login(req, env) {
  const { email, password, remember } = await readJson(req);
  const ident = String(email || '').trim().toLowerCase();
  if (!ident || !password) fail(400, 'กรุณากรอกอีเมลและรหัสผ่าน');
  const lockKey = ident.includes('@') ? ident : ident + '@';
  const lf = await env.DB.prepare('SELECT * FROM login_fail WHERE email = ?').bind(lockKey).first();
  if (lf && lf.count >= 5 && Date.now() - lf.first_at < 15 * 60e3) fail(429, 'ใส่รหัสผิดหลายครั้ง กรุณารอ 15 นาทีแล้วลองใหม่');
  const row = await env.DB.prepare("SELECT * FROM users WHERE email = ? OR (instr(email, '@') > 0 AND lower(substr(email, 1, instr(email, '@') - 1)) = ?) OR lower(id) = ? LIMIT 1")
    .bind(ident, ident, ident).first();
  const check = row && row.pw_hash ? await hashPassword(String(password), row.pw_salt) : null;
  if (!row || !check || !safeEqual(check.hash, row.pw_hash)) {
    const fresh = !lf || Date.now() - lf.first_at >= 15 * 60e3;
    await env.DB.prepare('INSERT INTO login_fail (email, count, first_at) VALUES (?, 1, ?) ON CONFLICT(email) DO UPDATE SET count = ?, first_at = ?')
      .bind(lockKey, Date.now(), fresh ? 1 : lf.count + 1, fresh ? Date.now() : lf.first_at).run();
    fail(401, row ? 'รหัสผ่านไม่ถูกต้อง' : 'ไม่พบผู้ใช้นี้ในระบบ');
  }
  const u = publicUser(row);
  if (u.status === 'disabled') fail(403, 'บัญชีนี้ถูกปิดใช้งาน กรุณาติดต่อผู้ดูแลระบบ');
  await env.DB.prepare('DELETE FROM login_fail WHERE email = ?').bind(lockKey).run();
  if (u.status === 'invited') u.status = 'active';
  u.lastLogin = now();
  let dev = String(req.headers.get('x-device') || '');
  try { dev = decodeURIComponent(dev); } catch (e) { /* keep as is */ }
  u.lastDevice = dev.slice(0, 40);
  await saveUserRow(env, u, row.version + 1);
  await env.DB.prepare('DELETE FROM sessions WHERE expires_at < ?').bind(Date.now()).run();
  return json({ token: await createSession(env, u.id, !!remember), user: u });
}

async function saveUserRow(env, u, version) {
  const { id, email, pw, _tokenHash, ...rest } = u;
  await env.DB.prepare('UPDATE users SET email = ?, data = ?, version = ?, updated_at = ? WHERE id = ?')
    .bind(email, JSON.stringify(rest), version, now(), id).run();
}

/* ---------------- state ---------------- */
/* leave requests (การแจ้งใบลา, HRSD08.1) are personal: the requester, the head of their department and the
   approvers (ผู้จัดการทั่วไป / ฝ่ายบุคคล) see them; nobody else gets them from the server */
const sameDept = (a, b) => !!a && !!b && String(a).trim() === String(b).trim();
const leaveHead = (l, u) => (u.role === 'head' || u.role === 'manager') && sameDept(l.dept, u.dept);
const leaveSeen = (l, u) => !!l && (l.by === u.id || can(u, 'leave_hr') || leaveHead(l, u));
// every signature and the approval on a leave request is the admin's
const leaveSigner = u => u.role === 'admin';
const leaveUnsigned = l => !Object.keys((l && l.sign) || {}).length;
async function state(env, since, user) {
  const docs = since
    ? (await env.DB.prepare('SELECT kind, id, data, version, deleted, updated_at FROM docs WHERE updated_at >= ?').bind(since).all()).results
    : (await env.DB.prepare('SELECT kind, id, data, version, deleted, updated_at FROM docs WHERE deleted = 0').all()).results;
  const users = since
    ? (await env.DB.prepare('SELECT * FROM users WHERE updated_at >= ?').bind(since).all()).results
    : (await env.DB.prepare('SELECT * FROM users').all()).results;
  // every user id, so clients can drop accounts that were deleted since their last sync
  const userIds = since ? (await env.DB.prepare('SELECT id FROM users').all()).results.map(r => r.id) : users.map(r => r.id);
  // only the properties this user may open
  let siteDocs = docs;
  if (user && userSites(user).length < SITE_IDS.length) {
    const qs = new Map((await env.DB.prepare("SELECT id, json_extract(data, '$.site') AS site FROM docs WHERE kind = 'quote'").all()).results.map(r => [r.id, r.site || 'resort']));
    const ok = qid => !qs.has(qid) || siteOk(user, qs.get(qid));
    siteDocs = docs.filter(d => d.deleted || (d.kind === 'quote' ? ok(d.id) : d.kind === 'staff' ? ok(d.id) : d.kind === 'beo' ? ok(JSON.parse(d.data).quoteId) : d.kind === 'roster' ? siteOk(user, JSON.parse(d.data).site) : true));
  }
  return {
    serverTime: now(),
    userIds,
    docs: siteDocs.filter(d => d.kind !== 'leave' || !user || d.deleted || leaveSeen(JSON.parse(d.data), user)).map(d => ({ kind: d.kind, id: d.id, version: d.version, deleted: !!d.deleted, data: d.deleted ? null : JSON.parse(d.data) })),
    users: users.map(r => Object.assign(publicUser(r), { _v: r.version }))
  };
}

/* ---------------- business rules ---------------- */
// the monthly work roster (ตารางการทำงาน, mirrors js/roster.js), one per department (data.dept): a head of department
// fills their own department's roster, HR (leave_hr) and admins any; signed in turn by that department's head (or an
// admin) → HR (ทรัพยากรบุคคล) → an admin (ผู้จัดการ); a change to the table after anyone signed clears the signatures.
// Rosters from before the split (no data.dept) hold every department: there a head changes only their own rows.
const isHr = u => u.role === 'admin' || !!(u.perms && u.perms.leave_hr);
const isHeadRole = u => u.role === 'head' || u.role === 'manager';
function applyRoster(user, data, prev) {
  if (!isHr(user) && !isHeadRole(user)) fail(403, 'แก้ไขตารางการทำงานได้เฉพาะหัวหน้าแผนก ฝ่ายบุคคล และผู้ดูแลระบบ');
  if (JSON.stringify(data).length > 400000) fail(413, 'ตารางการทำงานใหญ่เกินไป');
  const body = r => { const { sign, ...c } = r || {}; return JSON.stringify(c); };
  if (data.dept && !isHr(user) && (deptOf(user) !== data.dept || (prev && prev.dept !== data.dept) || (data.rows || []).some(r => r.dept !== data.dept))) fail(403, 'หัวหน้าแผนกแก้ไขได้เฉพาะตารางของแผนกตัวเอง');
  if (!data.dept && !isHr(user) && prev) {
    // a head changes only the rows of their own department (a new table may start with every row)
    const mine = deptOf(user), pr = new Map(((prev && prev.rows) || []).map(r => [r.id, JSON.stringify(r)]));
    const nr = new Map((data.rows || []).map(r => [r.id, JSON.stringify(r)]));
    for (const r of data.rows || []) if (pr.get(r.id) !== JSON.stringify(r) && r.dept !== mine) fail(403, 'หัวหน้าแผนกแก้ไขได้เฉพาะแถวของแผนกตัวเอง');
    for (const r of (prev && prev.rows) || []) if (!nr.has(r.id) && r.dept !== mine) fail(403, 'หัวหน้าแผนกแก้ไขได้เฉพาะแถวของแผนกตัวเอง');
  }
  const ps = (prev && prev.sign) || {}, ns = data.sign || {};
  if (prev && body(prev) !== body(data)) { data.sign = {}; return; }
  const may = { head: user.role === 'admin' || (isHeadRole(user) && (!data.dept || deptOf(user) === data.dept)), hr: isHr(user), gm: user.role === 'admin' };
  const order = ['head', 'hr', 'gm'], out = {};
  for (const k of order) {
    if (JSON.stringify(ps[k] || null) === JSON.stringify(ns[k] || null)) { if (ps[k]) out[k] = ps[k]; continue; }
    if (!ns[k]) continue; // withdrawn
    if (!may[k]) fail(403, 'คุณไม่มีสิทธิ์ลงนามช่องนี้');
    if (order.slice(0, order.indexOf(k)).some(x => !out[x])) fail(400, 'ต้องลงนามตามลำดับ หัวหน้า → ทรัพยากรบุคคล → ผู้จัดการ');
    out[k] = { by: user.id, byName: user.name, at: now() };
  }
  data.sign = out;
}
// what a function sheet's approval looks at: not its workflow fields, and not its tags (who comes, kind of event — labels for the departments)
const beoContent = b => {
  const { approval, status, rev, revNote, signoff, ss, tags, reqs, ...c } = b || {};
  c.depts = Object.fromEntries(Object.entries((b && b.depts) || {}).map(([k, v]) => [k, { items: v.items || [], owner: v.owner || '' }]));
  return c;
};
// ใบเบิกอุปกรณ์งานเลี้ยง (b.reqs, one per meal; mirrors js/equipreq.js): made by whoever may design floor plans, approved by
// an admin, a sales manager or a head of F&B / banquet. Approval (ok, with the list as approved in snap) is stamped here; a
// change to what is drawn clears it, ticking boxes (tk) does not. Requisitions stay outside the sheet's approval.
const isPlanner = u => salesSideOf(u) || /f\s*&\s*b|ครัว|อาหารและเครื่องดื่ม|kitchen|จัดเลี้ยง|banquet/i.test(String(u.dept || ''));
const canReqOk = u => u.role === 'admin' || u.role === 'manager' || (u.role === 'head' && ['banquet', 'kitchen'].includes(deptOf(u)));
const reqBody = r => { const { ok, snap, tk, by, byName, at, ...c } = r || {}; return JSON.stringify(c); };
function reqRules(user, data, prev) {
  const old = (prev && prev.reqs) || {};
  if (data.reqs == null) { if (prev && prev.reqs && !isPlanner(user)) data.reqs = prev.reqs; return; }
  if (typeof data.reqs !== 'object' || Array.isArray(data.reqs)) fail(400, 'ใบเบิกอุปกรณ์ไม่ถูกต้อง');
  if (JSON.stringify(data.reqs).length > 300000) fail(413, 'ใบเบิกอุปกรณ์ใหญ่เกินไป');
  const planner = isPlanner(user), approver = canReqOk(user), out = {};
  for (const k of new Set(Object.keys(old).concat(Object.keys(data.reqs)))) {
    const c = data.reqs[k], o = old[k];
    // only those who may make requisitions add, change or remove them
    if (!planner) { if (o) out[k] = o; continue; }
    if (!c || typeof c !== 'object') { if (o && o.ok && !approver) out[k] = o; continue; } // an approved one is removed only by an approver
    const same = !!o && reqBody(o) === reqBody(c);
    if (same) { c.by = o.by; c.byName = o.byName; c.at = o.at; } else { c.by = user.id; c.byName = user.name; c.at = now(); }
    const kept = same && o.ok && c.ok && c.ok.at === o.ok.at;
    if (kept) { c.ok = o.ok; c.snap = o.snap; }
    else if (c.ok && approver && Array.isArray(c.snap)) c.ok = { by: user.id, byName: user.name, at: now() };
    else if (!c.ok && same && o.ok && !approver) { c.ok = o.ok; c.snap = o.snap; }
    else { delete c.ok; delete c.snap; }
    out[k] = c;
  }
  data.reqs = out;
}
// department of a user, from the free-text dept on their account (mirrors DEPT_WORDS in js/v-tasks.js)
const DEPT_WORDS = { kitchen: ['ครัว', 'f&b'], banquet: ['จัดเลี้ยง', 'banquet'], av: ['ช่าง', 'av'], front: ['ส่วนหน้า', 'front'], hk: ['แม่บ้าน', 'housekeeping'], acc: ['บัญชี', 'account'] };
const deptOf = u => { const d = String((u && u.dept) || '').toLowerCase(); return Object.keys(DEPT_WORDS).find(k => DEPT_WORDS[k].some(w => d.includes(w))) || null; };
const isAssignee = (t, u) => !!t && !!t.to && (t.to.type === 'user' ? t.to.id === u.id : t.to.type === 'dept' && t.to.dept === deptOf(u));
// who may assign work to whom (settings.taskPerms, set by the admin; mirrors js/task-perms.js): 'org' = a role assigns to
// every role and department below it in the chart; 'form' = the roles and departments ticked for that role
const TP_BASE_PARENT = { manager: 'admin', sales: 'manager', head: 'admin', acc: 'admin' };
const tpCustom = st => ((st.roles || {}).custom || []).filter(c => c && c.id);
const tpRoleKey = (u, st) => u.roleId && tpCustom(st).some(c => c.id === u.roleId && c.base === u.role) ? u.roleId : u.role;
function tpParent(st, n) {
  if (n === 'role:admin') return null;
  const p = ((st.taskPerms || {}).parent || {})[n];
  if (p && String(p).startsWith('role:') && p !== n) return p;
  if (n.startsWith('dept:')) return 'role:admin';
  const id = n.slice(5), c = tpCustom(st).find(x => x.id === id);
  return 'role:' + (TP_BASE_PARENT[c ? c.base : id] || 'admin');
}
function tpBelow(st, node, top) {
  const seen = new Set([node]);
  for (let p = tpParent(st, node); p; p = tpParent(st, p)) { if (p === top) return true; if (seen.has(p)) return false; seen.add(p); }
  return false;
}
async function canAssignTo(env, user, to) {
  if (user.role === 'admin') return true;
  const row = await env.DB.prepare("SELECT data FROM docs WHERE kind = 'settings' AND id = 'main' AND deleted = 0").first();
  const st = row ? JSON.parse(row.data) : {}, tp = st.taskPerms || {}, key = tpRoleKey(user, st);
  let target;
  if (to.type === 'dept') target = 'dept:' + String(to.dept || '');
  else {
    if (!to.id || to.id === user.id) return false;
    const r = await env.DB.prepare('SELECT * FROM users WHERE id = ?').bind(to.id).first();
    if (!r) return false;
    target = 'role:' + tpRoleKey(publicUser(r), st);
  }
  if (target === 'role:admin') return false;
  if (tp.mode === 'org') return tpBelow(st, target, 'role:' + key);
  const rule = (tp.rules || {})[key] || {};
  return to.type === 'dept' ? (rule.depts || []).includes(to.dept) : (rule.roles || []).includes(target.slice(5));
}
// a menu priced by the table also charges each guest past tbl.base per table (as U.lineTotal in the app)
const tblExtra = it => { const t = it && it.tbl; return t ? Math.max(0, (Number(t.pax) || 0) - (Number(t.base) || 8) * (Number(it.q1) || 0)) : 0; };
const lineTotal = it => ((Number(it.price) || 0) * (Number(it.q1) || 0) + (it.tbl ? tblExtra(it) * (Number(it.tbl.ex) || 0) : 0)) * (it.q2 == null || it.q2 === '' ? 1 : Number(it.q2) || 0) * (it.free ? 0 : 1);

async function applyRules(env, user, kind, id, data, prev) {
  if (kind === 'quote') {
    if (!can(user, 'create_quote')) fail(403, 'คุณไม่มีสิทธิ์แก้ไขใบเสนอราคา');
    const sub = (data.items || []).reduce((a, it) => a + lineTotal(it), 0);
    const d = data.discount || {};
    const pct = d.type === 'amt' ? (sub ? (Number(d.value) || 0) / sub * 100 : 0) : Number(d.value) || 0;
    // แยกใบเสนอราคา (owner, 15 Dec 2026): a new quotation split from another of the same customer and hotel keeps that
    // one's approvals and status, as if it were the same quotation
    let base = prev;
    if (!prev && data.splitFrom) {
      const r = await env.DB.prepare("SELECT data FROM docs WHERE kind = 'quote' AND id = ? AND deleted = 0").bind(String(data.splitFrom)).first();
      const src = r ? JSON.parse(r.data) : null, key = x => String(x || '').replace(/\s+/g, '').toLowerCase();
      if (src && (src.site || 'resort') === (data.site || 'resort') && key(src.client) === key(data.client)) base = src; else delete data.splitFrom;
    }
    const srcPct = base && !prev ? (q => { const s2 = (q.items || []).reduce((a, it) => a + lineTotal(it), 0), d2 = q.discount || {}; return d2.type === 'amt' ? (s2 ? (Number(d2.value) || 0) / s2 * 100 : 0) : Number(d2.value) || 0; })(base) : null;
    if (pct > 10.0001 && !can(user, 'discount_over') && !(base && base.approval === 'approved' && (JSON.stringify(base.discount) === JSON.stringify(data.discount) || (srcPct != null && pct <= srcPct + 0.01)))) data.approval = 'pending';
    // approval to book a meeting room over another booking's times, and the quotation approval (อนุมัติใบเสนอราคา): only admins give or withdraw them
    // … and the event approval (อนุมัติจัดงาน, after the customer confirmed; owner, 13 Nov 2026)
    if (user.role !== 'admin') for (const k of ['overlapOk', 'bookOk', 'eventOk']) { if (base && base[k]) data[k] = base[k]; else delete data[k]; }
    // จองชั่วคราว / ยืนยันแล้ว only once the admin approved the quotation; only admins send one back (ตีกลับ)
    if (user.role !== 'admin' && ['tentative', 'confirmed'].includes(data.status) && !data.bookOk && !(base && base.status === data.status)) fail(409, 'ต้องให้ผู้ดูแลระบบอนุมัติใบเสนอราคาก่อน');
    // อนุมัติจัดงาน (status confirmed) is the admin's step only
    if (user.role !== 'admin' && data.status === 'confirmed' && !(base && base.status === 'confirmed')) fail(409, 'ต้องให้ผู้ดูแลระบบอนุมัติจัดงาน');
    if (user.role !== 'admin') { if (prev && prev.okBack && data.status !== 'pending') data.okBack = prev.okBack; else if (!prev || !prev.okBack) delete data.okBack; }
  }
  if (kind === 'beo') {
    if (!can(user, 'create_quote') && !can(user, 'staff')) {
      // F&B / banquet staff (who may design floor plans) change only the equipment requisitions (ใบเบิกอุปกรณ์) on a sheet
      if (!prev || !isPlanner(user)) fail(403, 'คุณมีสิทธิ์ดูใบฟังก์ชันอย่างเดียว');
      const reqs = data.reqs;
      for (const k of Object.keys(data)) delete data[k];
      Object.assign(data, prev); if (reqs) data.reqs = reqs; else delete data.reqs;
    }
    // a new function sheet needs its quotation approved by an admin (อนุมัติใบเสนอราคา)
    if (!prev) {
      const qr = await env.DB.prepare("SELECT json_extract(data, '$.bookOk.by') AS ok, json_extract(data, '$.status') AS st FROM docs WHERE kind = 'quote' AND id = ? AND deleted = 0").bind(String(data.quoteId || '')).first();
      if (!qr || !qr.ok) fail(403, 'ต้องให้ผู้ดูแลระบบอนุมัติใบเสนอราคาก่อน จึงออกใบฟังก์ชันได้');
      if (qr.st !== 'confirmed') fail(403, 'ออกใบฟังก์ชันได้หลังลูกค้ายืนยันการจอง');
    }
    // other quotations joined to the sheet (owner, 15 Dec 2026): same customer and hotel as the main one, confirmed and
    // approved, on no other function sheet; checked only when newly added
    let splitOnly = false; // only quotations split off ones already on the sheet were added: its lines did not change
    if (data.quoteIds != null) {
      if (!Array.isArray(data.quoteIds) || data.quoteIds.length > 10 || data.quoteIds.some(x => typeof x !== 'string')) fail(400, 'รายการใบเสนอราคาที่รวมไม่ถูกต้อง');
      const had = new Set([prev && prev.quoteId].concat((prev && prev.quoteIds) || []));
      const fresh = [...new Set(data.quoteIds)].filter(x => !had.has(x));
      if (data.quoteIds.includes(data.quoteId)) fail(400, 'รายการใบเสนอราคาที่รวมไม่ถูกต้อง');
      if (fresh.length) {
        const key = x => String(x || '').replace(/\s+/g, '').toLowerCase();
        const main = await env.DB.prepare("SELECT json_extract(data, '$.site') AS site, json_extract(data, '$.client') AS client FROM docs WHERE kind = 'quote' AND id = ? AND deleted = 0").bind(String(data.quoteId || '')).first();
        for (const qid of fresh) {
          const r = await env.DB.prepare("SELECT json_extract(data, '$.bookOk.by') AS ok, json_extract(data, '$.status') AS st, json_extract(data, '$.site') AS site, json_extract(data, '$.client') AS client, json_extract(data, '$.splitFrom') AS sf FROM docs WHERE kind = 'quote' AND id = ? AND deleted = 0").bind(qid).first();
          if (!main || !r || !r.ok || r.st !== 'confirmed') fail(403, 'รวมได้เฉพาะใบเสนอราคาที่ลูกค้ายืนยันการจองและผู้ดูแลระบบอนุมัติแล้ว (' + qid + ')');
          if ((r.site || 'resort') !== (main.site || 'resort') || key(r.client) !== key(main.client)) fail(403, 'รวมได้เฉพาะใบเสนอราคาของลูกค้าและโรงแรมเดียวกัน (' + qid + ')');
          const other = await env.DB.prepare("SELECT id FROM docs WHERE kind = 'beo' AND deleted = 0 AND id != ? AND (json_extract(data, '$.quoteId') = ? OR EXISTS (SELECT 1 FROM json_each(docs.data, '$.quoteIds') WHERE value = ?))").bind(String(id), qid, qid).first();
          if (other) fail(409, qid + ' อยู่ในใบฟังก์ชัน ' + other.id + ' แล้ว');
          fresh.split = (fresh.split || 0) + (r.sf && had.has(r.sf) ? 1 : 0);
        }
        splitOnly = !!prev && fresh.split === fresh.length;
      }
    }
    const rank = RANK[user.role] || 1;
    const cmp = x => { const c = beoContent(x); if (splitOnly) delete c.quoteIds; return JSON.stringify(c); };
    const changed = !prev || cmp(prev) !== cmp(data);
    const prevAppr = prev ? (prev.approval || { state: 'approved' }) : null;
    if (changed) {
      if (rank >= RANK.manager) data.approval = { state: 'approved', by: user.id, byName: user.name, at: now(), auto: true };
      else data.approval = {
        state: 'pending', requestedBy: user.id, requestedByName: user.name, requestedAt: now(),
        base: prevAppr && prevAppr.state === 'approved' ? beoContent(prev) : (prevAppr ? prevAppr.base || null : null)
      };
    } else data.approval = prevAppr || data.approval || { state: 'approved' };
    reqRules(user, data, prev);
    // the sales summary (ใบสรุปสำหรับฝ่ายขาย) belongs to admins, sales managers and sales staff
    if (!salesSideOf(user)) { if (prev && prev.ss) data.ss = prev.ss; else delete data.ss; }
    // admin sign-off: only admins set it, and any change to the content clears it
    if (user.role !== 'admin') { if (prev && prev.signoff) data.signoff = prev.signoff; else delete data.signoff; }
    // an admin's own edit is their approval and sign-off (owner, 10 Dec 2026: one approval, not two); anyone else's clears it
    if (changed) { if (user.role === 'admin') data.signoff = { by: user.id, byName: user.name, at: now() }; else delete data.signoff; }
    const sending = data.status === 'sent' && (!prev || prev.status !== 'sent' || (data.rev || 0) > (prev.rev || 0));
    if (sending && data.approval.state !== 'approved') fail(409, 'ใบฟังก์ชันนี้ต้องได้รับอนุมัติก่อนส่งให้แผนก');
  }
  if (kind === 'staff') {
    if (!can(user, 'staff') && !can(user, 'create_quote')) fail(403, 'คุณไม่มีสิทธิ์แก้ไขรอบพนักงาน');
    const prevOt = Object.fromEntries(((prev && prev.ot) || []).map(o => [o.id, o]));
    for (const o of data.ot || []) {
      const was = prevOt[o.id] && prevOt[o.id].status;
      if ((o.status === 'approved' || o.status === 'rejected') && was !== o.status && !can(user, 'staff')) o.status = 'pending';
    }
  }
  if (kind === 'task') {
    if (user.role !== 'admin') {
      const keep = ({ status, doneBy, doneByName, doneAt, doneNote, ...rest }) => rest;
      if (prev && isAssignee(prev, user) && JSON.stringify(keep(prev)) === JSON.stringify(keep(data)) && prev.by !== user.id) {
        // assignees may only confirm their own task; everything else stays as the assigner wrote it
        if (prev.status === 'done') fail(409, 'งานนี้ยืนยันแล้ว');
        if (data.status !== 'done') fail(400, 'สถานะไม่ถูกต้อง');
        Object.assign(data, { doneBy: user.id, doneByName: user.name, doneAt: now(), doneNote: String(data.doneNote || '').slice(0, 500) });
      } else {
        // an assigner the admin allowed (settings.taskPerms) creates and changes only their own tasks, to whom they may assign
        if (prev && prev.by !== user.id) fail(403, isAssignee(prev, user) ? 'แก้ไขได้เฉพาะการยืนยันงานที่ได้รับมอบหมาย' : 'แก้ไขได้เฉพาะงานที่คุณมอบหมาย');
        if (!data.to || !['user', 'dept'].includes(data.to.type)) fail(400, 'ระบุผู้รับมอบหมาย');
        if (!(await canAssignTo(env, user, data.to))) fail(403, 'คุณไม่มีสิทธิ์มอบหมายงานให้ผู้รับนี้');
        Object.assign(data, prev ? { by: prev.by, byName: prev.byName } : { by: user.id, byName: user.name });
        // the confirmation is the assignee's to give
        const sameDone = prev && prev.status === 'done' && data.status === 'done' && prev.doneBy === data.doneBy && prev.doneAt === data.doneAt;
        if (data.status === 'done' && !sameDone && !isAssignee(data, user)) fail(403, 'ผู้รับงานเป็นผู้ยืนยันงาน');
        if (data.status === 'done' && !sameDone) Object.assign(data, { doneBy: user.id, doneByName: user.name, doneAt: now() });
        if (data.status !== 'done') { data.status = 'open'; for (const k of ['doneBy', 'doneByName', 'doneAt', 'doneNote']) delete data[k]; }
      }
    }
    if (!data.to || !['user', 'dept'].includes(data.to.type)) fail(400, 'ระบุผู้รับมอบหมาย');
    if (JSON.stringify(data).length > 20000) fail(413, 'รายละเอียดงานยาวเกินไป');
  }
  if (kind === 'roster') applyRoster(user, data, prev);
  if (kind === 'leave') {
    if (!prev) {
      // a new request: always the caller's own, unsigned and waiting for the head of department
      Object.assign(data, { by: user.id, byName: user.name, at: now(), status: 'pending', sign: {} });
    } else {
      if (!leaveSeen(prev, user)) fail(403, 'คุณไม่มีสิทธิ์แก้ไขใบลานี้');
      const keep = ({ status, sign, ...rest }) => rest, fixed = ({ id, no, type, by, byName, at }) => JSON.stringify({ id, no, type, by, byName, at });
      // the requester may still change the details while nobody has signed; who, when and the number stay as sent
      const ownEdit = prev.by === user.id && prev.status === 'pending' && leaveUnsigned(prev) && data.status === 'pending' && leaveUnsigned(data) && fixed(prev) === fixed(data);
      if (!ownEdit && JSON.stringify(keep(prev)) !== JSON.stringify(keep(data))) fail(403, 'แก้ไขรายละเอียดใบลาที่ลงนามแล้วไม่ได้');
      const ps = prev.sign || {}, ns = data.sign || {}, steps = ['head', 'gm', 'dgm', 'hr'];
      const added = steps.filter(k => JSON.stringify(ps[k] || null) !== JSON.stringify(ns[k] || null));
      if (added.length > 1 || added.some(k => ps[k])) fail(409, 'ใบลานี้ถูกลงนามไปแล้ว — โหลดใหม่แล้วลองอีกครั้ง');
      const k = added[0], ok = k && ns[k].ok !== false;
      const allowed = !k ? (data.status === prev.status || (data.status === 'cancelled' && prev.by === user.id && ['pending', 'gm'].includes(prev.status)))
        : !leaveSigner(user) ? false
        : k === 'head' ? prev.status === 'pending' && data.status === (ok ? 'gm' : 'rejected')
        : k === 'gm' ? prev.status === 'gm' && data.status === (ok ? 'approved' : 'rejected')
        : k === 'dgm' ? ['approved', 'done'].includes(prev.status) && ok && data.status === prev.status
        : prev.status === 'approved' && ok && data.status === 'done';
      if (!allowed) fail(403, 'คุณลงนามหรือเปลี่ยนสถานะใบลานี้ไม่ได้');
      if (k) Object.assign(ns[k], { by: user.id, byName: user.name, at: now(), note: String(ns[k].note || '').slice(0, 500) });
    }
    if (!['qt', 'change', 'scan'].includes(data.type)) fail(400, 'ประเภทใบลาไม่ถูกต้อง');
    if (JSON.stringify(data).length > 20000) fail(413, 'ข้อมูลใบลายาวเกินไป');
  }
  if (kind === 'catalog') {
    if (!can(user, 'edit_prices')) fail(403, 'คุณไม่มีสิทธิ์แก้ไขเมนูและแพ็กเกจ');
    if (id !== 'food' || !Array.isArray(data.list)) fail(400, 'ข้อมูลเมนูไม่ถูกต้อง');
    if (JSON.stringify(data).length > 800000) fail(413, 'ข้อมูลเมนูใหญ่เกินไป');
  }
  if (kind === 'employees' || kind === 'settings') {
    // the function sheet's attendee / event-type choices (settings.beoTags) belong to the sales roles: they save them
    // even without settings rights, and nobody else changes them
    const salesSide = salesSideOf(user);
    if (!can(user, 'edit_prices') && !can(user, 'staff')) {
      // … and the equipment per food category for ใบเบิกอุปกรณ์ (settings.equip): whoever may make requisitions
      const planner = isPlanner(user);
      if (kind !== 'settings' || !(salesSide || planner)) fail(403, 'คุณไม่มีสิทธิ์แก้ไขข้อมูลนี้');
      const equip = data.equip;
      // a sales user without settings rights: only their beoTags is taken, the rest stays as saved
      // … and the breakfast numbers typed on the Function forecast (settings.bkf)
      const tags = data.beoTags, bkf = data.bkf;
      for (const k of Object.keys(data)) delete data[k];
      Object.assign(data, prev || {}); if (tags) data.beoTags = tags; else delete data.beoTags;
      if (bkf && typeof bkf === 'object' && JSON.stringify(bkf).length < 60000) data.bkf = bkf; else if (!bkf) delete data.bkf;
      if (!salesSide) { if (prev && prev.beoTags) data.beoTags = prev.beoTags; else delete data.beoTags; if (prev && prev.bkf) data.bkf = prev.bkf; else delete data.bkf; }
      if (planner && equip && typeof equip === 'object' && JSON.stringify(equip).length < 60000) data.equip = equip; else if (planner && !equip) delete data.equip;
    }
    if (kind === 'settings' && !salesSide) { if (prev && prev.beoTags) data.beoTags = prev.beoTags; else delete data.beoTags; }
    // role names and added roles (settings.roles) are the admin's to change
    if (kind === 'settings' && user.role !== 'admin') { if (prev && prev.roles) data.roles = prev.roles; else delete data.roles; }
    // so is who may assign work to whom (settings.taskPerms)
    if (kind === 'settings' && user.role !== 'admin') { if (prev && prev.taskPerms) data.taskPerms = prev.taskPerms; else delete data.taskPerms; }
  }
  return data;
}

async function putDoc(req, env, user, kind, id, ctx) {
  if (!KINDS.includes(kind)) fail(404, 'ไม่รู้จักประเภทข้อมูล');
  if (!id || id.length > 80) fail(400, 'รหัสไม่ถูกต้อง');
  const { data, version } = await readJson(req);
  if (!data || typeof data !== 'object') fail(400, 'ข้อมูลไม่ถูกต้อง');
  const row = await env.DB.prepare('SELECT * FROM docs WHERE kind = ? AND id = ?').bind(kind, id).first();
  const live = row && !row.deleted;
  // a new quotation / function sheet whose number is already used — by another property's (which this user may not
  // see, e.g. a sales user of the boutique only), or by someone who made one at the same moment: never send that doc
  // back (it would replace the new one on this device and show another property's data); name the next free number
  // instead, and the app renumbers its new doc and saves it again (owner, 23 Nov 2026)
  const nm = /^((?:QT|FS)-\d{4}-)(\d+)$/.exec(id);
  if (live && !(Number(version) || 0) && nm && (kind === 'quote' || kind === 'beo')) {
    const ids = (await env.DB.prepare('SELECT id FROM docs WHERE kind = ? AND id LIKE ?').bind(kind, nm[1] + '%').all()).results;
    const max = ids.reduce((a, r) => Math.max(a, Number((/-(\d+)$/.exec(r.id) || [])[1]) || 0), 0);
    const next = nm[1] + String(max + 1).padStart(nm[2].length, '0');
    return json({ error: 'taken', message: 'เลขที่ ' + id + ' มีอยู่แล้ว — เปลี่ยนเป็น ' + next, next }, 409);
  }
  // a conflict on a doc of a property this user may not open: say so without sending its data
  if (live && row.version !== (Number(version) || 0) && !(await docSiteOk(env, user, kind, id, JSON.parse(row.data)))) fail(403, 'คุณไม่มีสิทธิ์เข้าสถานที่นี้');
  if ((live ? row.version : 0) !== (Number(version) || 0)) {
    return json({ error: 'conflict', message: 'ข้อมูลนี้ถูกแก้ไขโดยผู้อื่น — โหลดเวอร์ชันล่าสุดแล้ว', doc: live ? { kind, id, version: row.version, data: JSON.parse(row.data) } : null }, 409);
  }
  const prev = live ? JSON.parse(row.data) : null;
  if (!(await docSiteOk(env, user, kind, id, data)) || (prev && !(await docSiteOk(env, user, kind, id, prev)))) fail(403, 'คุณไม่มีสิทธิ์เข้าสถานที่นี้');
  const out = await applyRules(env, user, kind, id, data, prev);
  const v = (row ? row.version : 0) + 1, at = now();
  await env.DB.prepare('INSERT INTO docs (kind, id, data, version, updated_at, updated_by, deleted) VALUES (?, ?, ?, ?, ?, ?, 0) ON CONFLICT(kind, id) DO UPDATE SET data = excluded.data, version = excluded.version, updated_at = excluded.updated_at, updated_by = excluded.updated_by, deleted = 0')
    .bind(kind, id, JSON.stringify(out), v, at, user.id).run();
  if (kind === 'beo' && env.LINE_CHANNEL_TOKEN) { const p = notifyBeo(env, user, req, out, prev).catch(e => console.error('line', e.message)); if (ctx && ctx.waitUntil) ctx.waitUntil(p); }
  if (kind === 'quote' && env.LINE_CHANNEL_TOKEN) { const p = notifyQuote(env, user, req, out, prev).catch(e => console.error('line', e.message)); if (ctx && ctx.waitUntil) ctx.waitUntil(p); }
  if (kind === 'beo' || kind === 'quote' || kind === 'task' || kind === 'leave') await audit(env, user, kind, id, prev ? 'update' : 'create', kind === 'beo' ? out.approval && out.approval.state : kind === 'task' || kind === 'leave' ? out.status : '');
  return json({ doc: { kind, id, version: v, data: out } });
}

/* ---------------- notifications to the LINE group (owner, 12 Dec 2026: sent straight to LINE, no service in between) ----------------
 * With the secret LINE_CHANNEL_TOKEN (the LINE OA's Messaging API channel access token) set, every change worth telling
 * about is pushed to the LINE group LINE_GROUP_ID (a secret too; the group in use since Nov 2026 when it is not set),
 * one message per event. Without the token nothing is sent and the app works as before.
 * Function sheets: created · sent (to the departments; rev > 0 = a revised sheet) · pending (a change waits for approval) ·
 * approved · rejected · ack (a department acknowledged). Quotations (owner, 13 Nov 2026): quote_pending (sent for approval,
 * ส่งขออนุมัติ) · quote_approved (bookOk) · quote_rejected (okBack, with the reason) · quote_custok (the customer confirmed,
 * waiting for อนุมัติจัดงาน) · quote_eventok (อนุมัติจัดงาน). Only what the message needs: no prices, no customer contacts. */
const LINE_GROUP = 'Cdfa4f3ef64472a17e5176618a318a81a';
// which events go to the group (owner, 13 Nov 2026: only the approval steps, for function sheets and quotations)
const LINE_SEND = {
  created: false, sent: false, pending: true, approved: true, rejected: true, ack: false,
  quote_pending: true, quote_approved: true, quote_rejected: true, quote_custok: true, quote_eventok: true, test: true
};
const TH_M = ['ม.ค.', 'ก.พ.', 'มี.ค.', 'เม.ย.', 'พ.ค.', 'มิ.ย.', 'ก.ค.', 'ส.ค.', 'ก.ย.', 'ต.ค.', 'พ.ย.', 'ธ.ค.'];
const thDate = s => { const x = /^(\d{4})-(\d{2})-(\d{2})/.exec(s || ''); return x ? `${Number(x[3])} ${TH_M[Number(x[2]) - 1]} ${Number(x[1]) + 543}` : ''; };
const thRange = (a, b) => !a ? '' : (!b || a === b ? thDate(a) : `${thDate(a)} – ${thDate(b)}`);
// every notification an admin can route to a group (owner, 22 Dec 2026: one LINE OA, several groups, each with its own list)
const LINE_EVENTS = ['quote_pending', 'quote_approved', 'quote_rejected', 'quote_custok', 'quote_eventok', 'created', 'sent', 'pending', 'approved', 'rejected', 'ack'];
function lineText(e) {
  if (!LINE_EVENTS.includes(e.event) && e.event !== 'test') return '';
  if (e.event === 'test') return ['🔔 ทดสอบการแจ้งเตือนจาก LUX', e.by ? 'โดย ' + e.by : '', 'ถ้าเห็นข้อความนี้ แปลว่า LUX → LINE ทำงานครบ'].filter(Boolean).join('\n');
  const b = e.beo || {}, q = e.quote || {}, lines = [];
  if (e.kind === 'quote') {
    const qn = `ใบเสนอราคา ${q.id}`;
    lines.push({ quote_pending: `⏳ ${qn} ส่งขออนุมัติ`, quote_approved: `✅ ${qn} อนุมัติแล้ว`, quote_rejected: `↩️ ${qn} ถูกตีกลับ`,
      quote_custok: `🤝 ${qn} ลูกค้ายืนยันการจองแล้ว รออนุมัติจัดงาน`, quote_eventok: `🎉 ${qn} อนุมัติจัดงานแล้ว — ออกใบฟังก์ชันได้` }[e.event],
    [q.title, q.client].filter(Boolean).join(' · '), [thRange(q.start, q.end), q.pax ? q.pax + ' ท่าน' : ''].filter(Boolean).join(' · '));
    if (q.owner) lines.push('พนักงานขาย: ' + q.owner);
    if (e.event === 'quote_rejected' && e.reason) lines.push('เหตุผล: ' + e.reason);
  } else {
    const name = `ใบฟังก์ชัน ${b.id}${b.no ? ' (' + b.no + ')' : ''}`;
    lines.push({
      created: `🆕 สร้าง${name}`, sent: b.rev ? `📋 ${name} แก้ไขครั้งที่ ${b.rev} — ส่งให้แผนกแล้ว` : `📋 ${name} — ส่งให้แผนกแล้ว`,
      pending: `⏳ ${name} มีการแก้ไข รออนุมัติ`, approved: `✅ ${name} อนุมัติแล้ว`, rejected: `↩️ ${name} ถูกตีกลับ`,
      ack: `👍 ${(e.acked || []).join(', ')} รับทราบ${name}`
    }[e.event], [q.title, q.client].filter(Boolean).join(' · '), [thRange(q.start, q.end), b.pax || (q.pax ? q.pax + ' ท่าน' : '')].filter(Boolean).join(' · '));
    if (e.event === 'rejected' && e.reason) lines.push('เหตุผล: ' + e.reason);
    if ((e.event === 'sent' || e.event === 'ack') && (e.waiting || []).length) lines.push('รอรับทราบ: ' + e.waiting.join(', '));
    if (e.event === 'ack' && !(e.waiting || []).length) lines.push('ครบทุกแผนกแล้ว');
  }
  if (e.by) lines.push('โดย ' + e.by);
  if (e.link) lines.push(e.link);
  return lines.filter(Boolean).join('\n').slice(0, 4900);
}
// LINE_API_URL is only for tests on this machine (a stand-in for LINE); anything else goes to LINE itself
const lineLocal = env => { const u = String(env.LINE_API_URL || '').trim(); return /^http:\/\/(localhost|127\.0\.0\.1)[:/]/.test(u) ? u : ''; };
const lineApi = env => lineLocal(env) || 'https://api.line.me/v2/bot/message/push';
const lineBase = env => lineLocal(env) ? new URL(lineLocal(env)).origin : 'https://api.line.me';
const lineToken = env => String(env.LINE_CHANNEL_TOKEN || '').trim();
// the groups an admin gave notifications to; none chosen yet = the one group as before (LINE_GROUP_ID, else LINE_GROUP)
async function lineRoutes(env) {
  let rows = [];
  try { rows = (await env.DB.prepare("SELECT id, ev FROM line_groups WHERE left_at IS NULL AND ev IS NOT NULL AND ev != '[]'").all()).results || []; } catch (e) { rows = []; }
  const out = rows.map(r => { let ev = []; try { ev = JSON.parse(r.ev); } catch (e) { /* none */ } return { to: r.id, ev: Array.isArray(ev) ? ev : [] }; }).filter(r => r.ev.length);
  return out.length ? out : [{ to: String(env.LINE_GROUP_ID || '').trim() || LINE_GROUP, ev: Object.keys(LINE_SEND).filter(k => LINE_SEND[k] && k !== 'test') }];
}
async function pushLine(env, events, only) {
  const token = lineToken(env); if (!token) return [];
  const routes = only ? [{ to: only, ev: ['test'] }] : await lineRoutes(env);
  const jobs = [];
  for (const e of events) for (const r of routes) if (e.event === 'test' ? (only || r === routes[0]) : r.ev.includes(e.event)) jobs.push([r.to, e]);
  return Promise.all(jobs.map(async ([to, e]) => {
    const text = lineText(e); if (!text) return null;
    try {
      const r = await fetch(lineApi(env), { method: 'POST', headers: { 'content-type': 'application/json', authorization: 'Bearer ' + token }, body: JSON.stringify({ to, messages: [{ type: 'text', text }] }) });
      const body = r.ok ? '' : (await r.text().catch(() => '')).slice(0, 300);
      if (!r.ok) console.error('line', r.status, body);
      return { status: r.status, ok: r.ok, body };
    } catch (err) { console.error('line', err.message); return { ok: false, error: String(err.message || err).slice(0, 200) }; }
  }));
}
/* The LINE webhook (owner, 22 Dec 2026): LINE calls it when the bot joins, leaves or hears from a group, signed with the
 * channel secret (LINE_CHANNEL_SECRET). It only notes the group's ID and name so an admin can choose what each group gets:
 * nothing from LINE is shown to anyone else or acted on. Unsigned or wrongly signed calls change nothing. */
async function lineWebhook(req, env, ctx) {
  const secret = String(env.LINE_CHANNEL_SECRET || '').trim(), raw = await req.text();
  if (!secret || raw.length > 200000) return json({ ok: false });
  const key = await crypto.subtle.importKey('raw', new TextEncoder().encode(secret), { name: 'HMAC', hash: 'SHA-256' }, false, ['sign']);
  const mac = new Uint8Array(await crypto.subtle.sign('HMAC', key, new TextEncoder().encode(raw)));
  const want = btoa(String.fromCharCode(...mac)), got = String(req.headers.get('x-line-signature') || '');
  let diff = want.length === got.length ? 0 : 1; if (!diff) for (let i = 0; i < want.length; i++) diff |= want.charCodeAt(i) ^ got.charCodeAt(i);
  if (diff) return json({ ok: false }, 401);
  let body; try { body = JSON.parse(raw); } catch (e) { return json({ ok: false }, 400); }
  const seen = {};
  for (const e of (body && Array.isArray(body.events) ? body.events : []).slice(0, 50)) {
    const s = e && e.source, id = s && s.type === 'group' ? String(s.groupId || '') : '';
    if (/^C[0-9a-f]{32}$/.test(id)) seen[id] = e.type === 'leave' ? 'leave' : seen[id] || 'here';
  }
  const ids = Object.keys(seen); if (!ids.length) return json({ ok: true });
  const stm = [];
  for (const id of ids) {
    if (seen[id] === 'leave') stm.push(env.DB.prepare('UPDATE line_groups SET left_at = ? WHERE id = ?').bind(now(), id));
    else stm.push(env.DB.prepare('INSERT INTO line_groups (id, seen) SELECT ?, ? WHERE (SELECT COUNT(*) FROM line_groups) < 50 ON CONFLICT(id) DO UPDATE SET seen = excluded.seen, left_at = NULL').bind(id, now()));
  }
  await env.DB.batch(stm);
  const names = (async () => { for (const id of ids.filter(i => seen[i] !== 'leave')) { const nm = await lineGroupName(env, id); if (nm) await env.DB.prepare('UPDATE line_groups SET name = ? WHERE id = ?').bind(nm, id).run(); } })().catch(e => console.error('line', e.message));
  if (ctx && ctx.waitUntil) ctx.waitUntil(names);
  return json({ ok: true });
}
async function lineGroupName(env, id) {
  const tok = lineToken(env); if (!tok) return '';
  try { const r = await fetch(lineBase(env) + '/v2/bot/group/' + id + '/summary', { headers: { authorization: 'Bearer ' + tok } }); if (!r.ok) return ''; const j = await r.json(); return String(j.groupName || '').slice(0, 100); } catch (e) { return ''; }
}
async function notifyQuote(env, user, req, out, prev) {
  const ev = [];
  if (out.status === 'pending' && (!prev || prev.status !== 'pending')) ev.push({ event: 'quote_pending' });
  if (out.bookOk && !(prev && prev.bookOk)) ev.push({ event: 'quote_approved' });
  if (out.okBack && !(prev && prev.okBack && prev.okBack.at === out.okBack.at)) ev.push({ event: 'quote_rejected', reason: out.okBack.why || '' });
  // the customer confirmed → waiting for the admin's อนุมัติจัดงาน; then the admin approved the event
  if (out.custOk && !(prev && prev.custOk) && out.status !== 'confirmed') ev.push({ event: 'quote_custok' });
  if (out.status === 'confirmed' && out.eventOk && !(prev && prev.eventOk)) ev.push({ event: 'quote_eventok' });
  if (!ev.length) return;
  let owner = '';
  if (out.owner) { const r = await env.DB.prepare("SELECT json_extract(data, '$.name') AS name FROM users WHERE id = ?").bind(String(out.owner)).first().catch(() => null); owner = (r && r.name) || ''; }
  const base = {
    kind: 'quote',
    quote: { id: out.id || '', title: out.title || '', client: out.client || '', start: out.start || '', end: out.end || '', pax: out.pax || '', owner },
    by: user.name || '', at: now(), link: new URL(req.url).origin + '/#/quote/' + encodeURIComponent(out.id || '')
  };
  await pushLine(env, ev.map(e => Object.assign({}, base, e)));
}
async function notifyBeo(env, user, req, out, prev) {
  const ev = [], st = b => (b && b.approval && b.approval.state) || 'approved';
  if (!prev) ev.push({ event: 'created' });
  if (out.status === 'sent' && (!prev || prev.status !== 'sent' || (out.rev || 0) > (prev.rev || 0))) ev.push({ event: 'sent' });
  if (prev && st(prev) !== st(out) && ['pending', 'approved', 'rejected'].includes(st(out))) ev.push({ event: st(out), reason: out.approval.comment || '' });
  else if (!prev && st(out) === 'pending') ev.push({ event: 'pending', reason: '' });
  const acked = Object.keys(out.depts || {}).filter(k => out.depts[k] && out.depts[k].ack && !(prev && prev.depts && prev.depts[k] && prev.depts[k].ack));
  if (prev && acked.length) ev.push({ event: 'ack', ackedIds: acked });
  if (!ev.length) return;
  // the quotation (title, client, dates) and the department names (settings.depts, else the built-in list)
  const qr = await env.DB.prepare("SELECT data FROM docs WHERE kind = 'quote' AND id = ? AND deleted = 0").bind(String(out.quoteId || '')).first();
  const q = qr ? JSON.parse(qr.data) : {};
  const sr = await env.DB.prepare("SELECT json_extract(data, '$.depts') AS d FROM docs WHERE kind = 'settings' AND id = 'main' AND deleted = 0").first();
  let names = { kitchen: 'ครัว/F&B', banquet: 'จัดเลี้ยง', av: 'ช่าง/AV', front: 'ส่วนหน้า', hk: 'แม่บ้าน', acc: 'บัญชี' };
  try { const list = sr && sr.d ? JSON.parse(sr.d) : null; if (Array.isArray(list)) for (const d of list) if (d && d.id) names[d.id] = d.short || d.name || d.id; } catch (e) { /* keep the built-in names */ }
  const ids = Object.keys(out.depts || {}), nm = k => names[k] || k;
  const base = {
    beo: { id: out.id, no: (out.fn && out.fn.no) || '', rev: out.rev || 0, status: out.status, pax: out.confirmPax || '' },
    quote: { id: q.id || out.quoteId || '', title: q.title || '', client: q.client || '', start: q.start || '', end: q.end || '', pax: q.pax || '' },
    by: user.name || '', at: now(), link: new URL(req.url).origin + '/#/beo/' + encodeURIComponent(out.id),
    depts: ids.map(nm), waiting: ids.filter(k => !(out.depts[k] && out.depts[k].ack)).map(nm)
  };
  await pushLine(env, ev.map(e => Object.assign({}, base, e, e.ackedIds ? { acked: e.ackedIds.map(nm), ackedIds: undefined } : {})));
}

async function deleteDoc(env, user, kind, id) {
  if (kind === 'leave' && user.role !== 'admin') {
    // the requester may delete their own request while nobody has signed it
    const row = await env.DB.prepare('SELECT data FROM docs WHERE kind = ? AND id = ? AND deleted = 0').bind(kind, id).first();
    const l = row && JSON.parse(row.data);
    if (!l || l.by !== user.id || !leaveUnsigned(l) || !['pending', 'cancelled'].includes(l.status)) fail(403, 'ลบได้เฉพาะใบของตัวเองที่ยังไม่มีผู้ลงนาม');
  } else if (kind === 'task' && user.role !== 'admin') {
    // an assigner may delete the tasks they assigned
    const row = await env.DB.prepare('SELECT data FROM docs WHERE kind = ? AND id = ? AND deleted = 0').bind(kind, id).first();
    const t = row && JSON.parse(row.data);
    if (!t || t.by !== user.id) fail(403, 'ลบได้เฉพาะงานที่คุณมอบหมาย');
  } else {
    if (user.role !== 'admin' && !(RANK[user.role] >= RANK.manager)) fail(403, 'เฉพาะผู้จัดการขึ้นไปที่ลบข้อมูลได้');
    const row = await env.DB.prepare('SELECT data FROM docs WHERE kind = ? AND id = ? AND deleted = 0').bind(kind, id).first();
    if (row && !(await docSiteOk(env, user, kind, id, JSON.parse(row.data)))) fail(403, 'คุณไม่มีสิทธิ์เข้าสถานที่นี้');
  }
  await env.DB.prepare('UPDATE docs SET deleted = 1, version = version + 1, updated_at = ?, updated_by = ? WHERE kind = ? AND id = ?').bind(now(), user.id, kind, id).run();
  await audit(env, user, kind, id, 'delete');
  return json({ ok: true });
}

async function decideBeo(req, env, user, id, decision, ctx) {
  const { comment } = await readJson(req);
  const row = await env.DB.prepare("SELECT * FROM docs WHERE kind = 'beo' AND id = ? AND deleted = 0").bind(id).first();
  if (!row) fail(404, 'ไม่พบใบฟังก์ชัน');
  const b = JSON.parse(row.data), a = b.approval || {};
  if (a.state !== 'pending') fail(409, 'ใบฟังก์ชันนี้ไม่ได้รออนุมัติ');
  const req2 = await env.DB.prepare('SELECT * FROM users WHERE id = ?').bind(a.requestedBy).first();
  const reqRank = req2 ? RANK[publicUser(req2).role] || 1 : 1;
  if ((RANK[user.role] || 1) <= reqRank) fail(403, 'ต้องเป็นผู้มีตำแหน่งสูงกว่าผู้ขอจึงจะอนุมัติได้');
  if (decision === 'reject' && !String(comment || '').trim()) fail(400, 'กรุณาระบุเหตุผลที่ตีกลับ');
  b.approval = decision === 'approve'
    ? { state: 'approved', by: user.id, byName: user.name, at: now(), comment: String(comment || '').slice(0, 500), requestedBy: a.requestedBy, requestedByName: a.requestedByName }
    : Object.assign({}, a, { state: 'rejected', by: user.id, byName: user.name, at: now(), comment: String(comment).slice(0, 500) });
  // an admin approving on the sheet also signs it off, so Assignment & Approve does not ask again
  if (decision === 'approve' && user.role === 'admin') b.signoff = { by: user.id, byName: user.name, at: now() };
  const v = row.version + 1;
  await env.DB.prepare("UPDATE docs SET data = ?, version = ?, updated_at = ?, updated_by = ? WHERE kind = 'beo' AND id = ?").bind(JSON.stringify(b), v, now(), user.id, id).run();
  await audit(env, user, 'beo', id, decision, comment || '');
  if (env.LINE_CHANNEL_TOKEN) { const p = notifyBeo(env, user, req, b, JSON.parse(row.data)).catch(e => console.error('line', e.message)); if (ctx && ctx.waitUntil) ctx.waitUntil(p); }
  return json({ doc: { kind: 'beo', id, version: v, data: b } });
}

async function audit(env, user, kind, id, action, note) {
  await env.DB.prepare('INSERT INTO audit (at, user_id, kind, doc_id, action, note) VALUES (?, ?, ?, ?, ?, ?)').bind(now(), user && user.id, kind, id, action, note || null).run();
}

/* ---------------- uploaded photos (menus / packages) ---------------- */
async function putImage(req, env, user) {
  // menu / room photos (price editors), the meeting-room photo on a quotation (sales), and a floor-plan picture
  // under a plan (whoever may design plans: mirrors App.canPlan — admins, sales, F&B / banquet departments)
  const plans = salesSideOf(user) || /f\s*&\s*b|ครัว|อาหารและเครื่องดื่ม|kitchen|จัดเลี้ยง|banquet/i.test(String(user.dept || ''));
  if (!can(user, 'edit_prices') && !can(user, 'create_quote') && !can(user, 'users') && !plans) fail(403, 'คุณไม่มีสิทธิ์อัปโหลดรูป');
  const { mime, data } = await readJson(req);
  if (!['image/jpeg', 'image/png', 'image/webp'].includes(mime)) fail(400, 'รองรับเฉพาะรูป JPG, PNG, WebP');
  if (typeof data !== 'string' || !/^[A-Za-z0-9+/=]+$/.test(data)) fail(400, 'ข้อมูลรูปไม่ถูกต้อง');
  if (data.length * 0.75 > MAX_IMAGE_BYTES) fail(413, 'รูปใหญ่เกินไป (สูงสุด 1.5 MB)');
  const id = randomHex(16);
  await env.DB.prepare('INSERT INTO images (id, mime, data, created_at, created_by) VALUES (?, ?, ?, ?, ?)').bind(id, mime, data, now(), user.id).run();
  await audit(env, user, 'image', id, 'upload');
  return json({ id, url: 'api/images/' + id });
}
async function getImage(env, id) {
  const row = await env.DB.prepare('SELECT mime, data FROM images WHERE id = ?').bind(id).first();
  if (!row) return new Response('Not found', { status: 404 });
  const bin = atob(row.data), bytes = new Uint8Array(bin.length);
  for (let i = 0; i < bin.length; i++) bytes[i] = bin.charCodeAt(i);
  return new Response(bytes, { headers: { 'content-type': row.mime, 'cache-control': 'public, max-age=31536000, immutable', 'x-content-type-options': 'nosniff' } });
}

/* ---------------- users ---------------- */
async function putUser(req, env, user, id) {
  if (!can(user, 'users')) fail(403, 'คุณไม่มีสิทธิ์จัดการผู้ใช้');
  const { data, version, password } = await readJson(req);
  if (!data || !/.+@.+\..+/.test(String(data.email || ''))) fail(400, 'อีเมลไม่ถูกต้อง');
  if (password != null && (String(password).length < 6 || String(password).length > 128)) fail(400, 'รหัสผ่านต้องมี 6–128 ตัวอักษร');
  if (!['sales', 'manager', 'head', 'acc', 'admin'].includes(data.role)) fail(400, 'บทบาทไม่ถูกต้อง');
  if (data.role === 'admin' && user.role !== 'admin') fail(403, 'เฉพาะผู้ดูแลระบบที่ตั้งผู้ดูแลระบบได้');
  const row = await env.DB.prepare('SELECT * FROM users WHERE id = ?').bind(id).first();
  const dupe = await env.DB.prepare('SELECT id FROM users WHERE email = ? AND id != ?').bind(data.email, id).first();
  if (dupe) fail(409, 'อีเมลนี้มีผู้ใช้อยู่แล้ว');
  if (id === user.id && !(data.perms && data.perms.users) && user.role !== 'admin') fail(400, 'ไม่สามารถถอดสิทธิ์จัดการผู้ใช้ของตัวเองได้');
  const clean = { name: String(data.name || '').slice(0, 100), role: data.role, roleId: /^r_[a-z0-9]{4,20}$/.test(String(data.roleId || '')) ? data.roleId : '', dept: String(data.dept || '').slice(0, 100), phone: String(data.phone || '').slice(0, 40),
    status: ['active', 'invited', 'disabled'].includes(data.status) ? data.status : 'invited', twoFA: !!data.twoFA,
    perms: Object.fromEntries(ALL_PERMS.map(p => [p, !!(data.perms && data.perms[p])])),
    // signature picture (an uploaded image), shown on the papers this user issues
    sig: typeof data.sig === 'string' && /^api\/images\/[0-9a-f]{16,64}$/.test(data.sig) ? data.sig : '', lastLogin: row ? JSON.parse(row.data).lastLogin || null : null, lastDevice: row ? JSON.parse(row.data).lastDevice || '' : '',
    // which properties the account may open: set by admins only
    sites: user.role === 'admin' ? SITE_IDS.filter(x => Array.isArray(data.sites) && data.sites.includes(x)) : row ? JSON.parse(row.data).sites || [] : [] };
  if (row) {
    if (row.version !== Number(version)) fail(409, 'ข้อมูลผู้ใช้นี้ถูกแก้ไขโดยผู้อื่น กรุณาโหลดใหม่');
    await env.DB.prepare('UPDATE users SET email = ?, data = ?, version = version + 1, updated_at = ? WHERE id = ?').bind(data.email, JSON.stringify(clean), now(), id).run();
    if (clean.status === 'disabled') await env.DB.prepare('DELETE FROM sessions WHERE user_id = ?').bind(id).run();
  } else {
    const pw = await hashPassword(password != null ? String(password) : (env.DEFAULT_PASSWORD || 'luckswan'));
    await env.DB.prepare('INSERT INTO users (id, email, data, pw_hash, pw_salt, version, updated_at) VALUES (?, ?, ?, ?, ?, 1, ?)').bind(id, data.email, JSON.stringify(clean), pw.hash, pw.salt, now()).run();
  }
  await audit(env, user, 'user', id, row ? 'update' : 'create');
  const fresh = await env.DB.prepare('SELECT * FROM users WHERE id = ?').bind(id).first();
  return json({ user: Object.assign(publicUser(fresh), { _v: fresh.version }) });
}

async function setPassword(env, id, password) {
  if (String(password || '').length < 6) fail(400, 'รหัสผ่านต้องมีอย่างน้อย 6 ตัวอักษร');
  if (String(password).length > 128) fail(400, 'รหัสผ่านยาวเกินไป');
  const pw = await hashPassword(String(password));
  await env.DB.prepare('UPDATE users SET pw_hash = ?, pw_salt = ?, updated_at = ? WHERE id = ?').bind(pw.hash, pw.salt, now(), id).run();
}

/* ---------------- setup & import ---------------- */
async function importData(env, user, data, opts = {}) {
  const stmts = [], at = now();
  const put = (kind, id, d) => stmts.push(env.DB.prepare('INSERT INTO docs (kind, id, data, version, updated_at, updated_by, deleted) VALUES (?, ?, ?, 1, ?, ?, 0) ON CONFLICT(kind, id) DO UPDATE SET data = excluded.data, version = docs.version + 1, updated_at = excluded.updated_at, updated_by = excluded.updated_by, deleted = 0')
    .bind(kind, String(id), JSON.stringify(d), at, user.id));
  for (const q of data.quotes || []) put('quote', q.id, q);
  for (const b of data.beos || []) put('beo', b.id, Object.assign({ approval: { state: 'approved', imported: true } }, b));
  for (const [k, v] of Object.entries(data.staff || {})) put('staff', k, v);
  if (Array.isArray(data.employees)) put('employees', 'all', { list: data.employees });
  if (data.settings) put('settings', 'main', data.settings);
  if (data.catalog && Array.isArray(data.catalog.food) && JSON.stringify(data.catalog).length < 800000) put('catalog', 'food', { list: data.catalog.food });
  if (opts.users) for (const u of data.users || []) {
    if (!u.email || !u.id) continue;
    const exists = await env.DB.prepare('SELECT id FROM users WHERE email = ? OR id = ?').bind(u.email, u.id).first();
    if (exists) continue;
    const { id, email, pw, ...rest } = u;
    const h = await hashPassword(env.DEFAULT_PASSWORD || 'luckswan');
    stmts.push(env.DB.prepare('INSERT INTO users (id, email, data, pw_hash, pw_salt, version, updated_at) VALUES (?, ?, ?, ?, ?, 1, ?)').bind(id, email, JSON.stringify(rest), h.hash, h.salt, at));
  }
  for (let i = 0; i < stmts.length; i += 50) await env.DB.batch(stmts.slice(i, i + 50));
  await audit(env, user, 'all', '-', 'import', `${(data.quotes || []).length} quotes, ${(data.beos || []).length} beos`);
  return stmts.length;
}

async function setup(req, env) {
  if (await userCount(env) > 0) fail(409, 'ระบบถูกตั้งค่าแล้ว');
  const { name, email, password, sample } = await readJson(req);
  if (!name || !/.+@.+\..+/.test(String(email || ''))) fail(400, 'กรุณากรอกชื่อและอีเมลให้ถูกต้อง');
  if (String(password || '').length < 8) fail(400, 'รหัสผ่านผู้ดูแลต้องมีอย่างน้อย 8 ตัวอักษร');
  const id = 'u1';
  const pw = await hashPassword(String(password));
  const profile = { name: String(name).slice(0, 100), role: 'admin', dept: 'ผู้บริหาร', phone: '', status: 'active', twoFA: false, perms: Object.fromEntries(ALL_PERMS.map(p => [p, true])), lastLogin: now() };
  const r = await env.DB.prepare('INSERT INTO users (id, email, data, pw_hash, pw_salt, version, updated_at) SELECT ?, ?, ?, ?, ?, 1, ? WHERE NOT EXISTS (SELECT 1 FROM users)')
    .bind(id, String(email).trim(), JSON.stringify(profile), pw.hash, pw.salt, now()).run();
  if (!r.meta || !r.meta.changes) fail(409, 'ระบบถูกตั้งค่าแล้ว');
  const user = Object.assign({ id, email }, profile);
  if (sample && typeof sample === 'object') await importData(env, user, sample, { users: false });
  return json({ token: await createSession(env, id, true), user });
}

/* ---------------- router ---------------- */
async function api(req, env, url, ctx) {
  const path = url.pathname.replace(/\/+$/, '');
  const m = req.method;
  if (path === '/api/health') return json({ ok: true, setup: (await userCount(env)) === 0, serverTime: now() });
  if (path === '/api/setup' && m === 'POST') return setup(req, env);
  if (path === '/api/login' && m === 'POST') return login(req, env);
  let ri;
  if ((ri = /^\/api\/images\/([0-9a-f]{32})$/.exec(path)) && m === 'GET') return getImage(env, ri[1]);

  if (path === '/api/line-webhook' && m === 'POST') return lineWebhook(req, env, ctx);

  const user = await authUser(req, env);
  if (path === '/api/logout' && m === 'POST') { await env.DB.prepare('DELETE FROM sessions WHERE token_hash = ?').bind(user._tokenHash).run(); return json({ ok: true }); }
  if (path === '/api/state' && m === 'GET') {
    const since = url.searchParams.get('since');
    if (since && !/^\d{4}-\d{2}-\d{2}T\d{2}:\d{2}:\d{2}$/.test(since)) fail(400, 'since ไม่ถูกต้อง');
    return json(Object.assign(await state(env, since, user), { me: user.id }));
  }
  let r;
  if ((r = /^\/api\/doc\/([a-z]+)\/(.+)$/.exec(path))) {
    const id = decodeURIComponent(r[2]);
    if (m === 'PUT') return putDoc(req, env, user, r[1], id, ctx);
    if (m === 'DELETE') return deleteDoc(env, user, r[1], id);
  }
  if ((r = /^\/api\/beo\/(.+)\/(approve|reject)$/.exec(path)) && m === 'POST') return decideBeo(req, env, user, decodeURIComponent(r[1]), r[2], ctx);
  if ((r = /^\/api\/users\/([^/]+)$/.exec(path)) && m === 'PUT') return putUser(req, env, user, decodeURIComponent(r[1]));
  if ((r = /^\/api\/users\/([^/]+)$/.exec(path)) && m === 'DELETE') {
    if (user.role !== 'admin') fail(403, 'เฉพาะผู้ดูแลระบบที่ลบบัญชีผู้ใช้ได้');
    const id = decodeURIComponent(r[1]);
    if (id === user.id) fail(400, 'ไม่สามารถลบบัญชีของตัวเองได้');
    const target = await env.DB.prepare('SELECT id FROM users WHERE id = ?').bind(id).first();
    if (!target) fail(404, 'ไม่พบผู้ใช้');
    await env.DB.batch([env.DB.prepare('DELETE FROM sessions WHERE user_id = ?').bind(id), env.DB.prepare('DELETE FROM users WHERE id = ?').bind(id)]);
    await audit(env, user, 'user', id, 'delete');
    return json({ ok: true });
  }
  if ((r = /^\/api\/users\/([^/]+)\/password$/.exec(path)) && m === 'POST') {
    if (!can(user, 'users')) fail(403, 'คุณไม่มีสิทธิ์จัดการผู้ใช้');
    const { password } = await readJson(req);
    const id = decodeURIComponent(r[1]);
    const target = await env.DB.prepare('SELECT * FROM users WHERE id = ?').bind(id).first();
    if (!target) fail(404, 'ไม่พบผู้ใช้');
    if (publicUser(target).role === 'admin' && user.role !== 'admin') fail(403, 'เฉพาะผู้ดูแลระบบที่เปลี่ยนรหัสผ่านของผู้ดูแลระบบได้');
    await setPassword(env, id, password);
    // sign the user out everywhere (keep the current session when admins change their own password)
    await env.DB.prepare('DELETE FROM sessions WHERE user_id = ? AND token_hash != ?').bind(id, user._tokenHash).run();
    await audit(env, user, 'user', id, 'reset-password');
    return json({ ok: true });
  }
  if (path === '/api/me/password' && m === 'POST') {
    const { current, next } = await readJson(req);
    const row = await env.DB.prepare('SELECT * FROM users WHERE id = ?').bind(user.id).first();
    const chk = await hashPassword(String(current || ''), row.pw_salt);
    if (!safeEqual(chk.hash, row.pw_hash)) fail(400, 'รหัสผ่านปัจจุบันไม่ถูกต้อง');
    await setPassword(env, user.id, next);
    await env.DB.prepare('DELETE FROM sessions WHERE user_id = ? AND token_hash != ?').bind(user.id, user._tokenHash).run();
    return json({ ok: true });
  }
  if (path === '/api/images' && m === 'POST') return putImage(req, env, user);
  if (path === '/api/import' && m === 'POST') {
    if (user.role !== 'admin') fail(403, 'เฉพาะผู้ดูแลระบบที่นำเข้าข้อมูลได้');
    const { data, users } = await readJson(req);
    if (!data || !Array.isArray(data.quotes)) fail(400, 'ไฟล์สำรองไม่ถูกต้อง');
    return json({ ok: true, rows: await importData(env, user, data, { users: !!users }) });
  }
  // admin: push one test message to the LINE group and report LINE's answer, so a missing message can be traced
  // (LINE answers 401 for a wrong or expired token, 400 when the bot is not in the group, 429 when the month's quota is used up)
  if (path === '/api/line-test' && m === 'POST') {
    if (user.role !== 'admin') fail(403, 'เฉพาะผู้ดูแลระบบ');
    const raw = String(env.LINE_CHANNEL_TOKEN || ''), tok = raw.trim();
    const info = { tokenSet: !!tok, tokenSpaces: raw !== tok, ownGroup: !!String(env.LINE_GROUP_ID || '').trim() };
    if (!tok) return json(Object.assign(info, { ok: false, why: 'no_token' }));
    const body = await readJson(req).catch(() => ({})), gid = body && typeof body.group === 'string' && /^C[0-9a-f]{32}$/.test(body.group) ? body.group : '';
    const [r] = await pushLine(env, [{ event: 'test', by: user.name || '', at: now() }], gid || undefined);
    return json(Object.assign(info, r || { ok: false, why: 'not_sent' }));
  }
  // admin: the LINE groups the bot is in and which notifications each gets
  if (path === '/api/line-groups') {
    if (user.role !== 'admin') fail(403, 'เฉพาะผู้ดูแลระบบ');
    if (m === 'PUT') {
      const b = await readJson(req), id = String(b.id || '');
      if (!/^C[0-9a-f]{32}$/.test(id)) fail(400, 'รหัสกลุ่มไม่ถูกต้อง');
      if (b.remove) await env.DB.prepare('DELETE FROM line_groups WHERE id = ?').bind(id).run();
      else {
        const ev = Array.isArray(b.ev) ? LINE_EVENTS.filter(k => b.ev.includes(k)) : [];
        await env.DB.prepare('UPDATE line_groups SET ev = ? WHERE id = ?').bind(JSON.stringify(ev), id).run();
      }
      await audit(env, user, 'settings', 'line', b.remove ? 'remove-group' : 'group-events', id);
    }
    const rows = (await env.DB.prepare('SELECT id, name, seen, left_at, ev FROM line_groups ORDER BY seen DESC LIMIT 50').all()).results || [];
    // names LINE did not give yet (the bot joined before the name lookup): ask again, a few at a time
    const tok = lineToken(env);
    if (tok) for (const r of rows.filter(r => !r.name && !r.left_at).slice(0, 5)) { r.name = await lineGroupName(env, r.id); if (r.name) await env.DB.prepare('UPDATE line_groups SET name = ? WHERE id = ?').bind(r.name, r.id).run(); }
    return json({ groups: rows.map(r => ({ id: r.id, name: r.name || '', seen: r.seen, left: r.left_at || '', ev: (() => { try { return JSON.parse(r.ev || '[]'); } catch (e) { return []; } })() })),
      events: LINE_EVENTS, oldDefault: Object.keys(LINE_SEND).filter(k => LINE_SEND[k] && k !== 'test'), tokenSet: !!tok, secretSet: !!String(env.LINE_CHANNEL_SECRET || '').trim(),
      webhook: new URL(req.url).origin + '/api/line-webhook' });
  }
  if (path === '/api/audit' && m === 'GET') {
    const kind = url.searchParams.get('kind'), id = url.searchParams.get('id');
    const rows = (await env.DB.prepare('SELECT a.at, a.action, a.note, a.user_id FROM audit a WHERE a.kind = ? AND a.doc_id = ? ORDER BY a.id DESC LIMIT 50').bind(kind, id).all()).results;
    return json({ rows });
  }
  fail(404, 'ไม่พบ API นี้');
}

export default {
  async fetch(req, env, ctx) {
    const url = new URL(req.url);
    if (url.pathname.startsWith('/api/')) {
      try { return await api(req, env, url, ctx); }
      catch (e) {
        if (e instanceof HttpError) return json({ error: e.message }, e.status);
        console.error(e);
        return json({ error: 'เกิดข้อผิดพลาดของเซิร์ฟเวอร์' }, 500);
      }
    }
    return env.ASSETS.fetch(req);
  }
};
