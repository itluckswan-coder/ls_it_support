/* LUX FO — sign-in, session, menus and the bridge between the checker page and the server */
(function (g) {
  'use strict';
  const $ = id => document.getElementById(id);
  const esc = s => String(s ?? '').replace(/[&<>"']/g, c => ({ '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;', "'": '&#39;' }[c]));
  const ROLE_TH = { fo: 'พนักงาน FO', fo_head: 'หัวหน้า FO', gm: 'ผู้บริหาร / GM', acc: 'บัญชี', admin: 'ผู้ดูแลระบบ (IT)' };
  const BRANCHES = [
    { id: 'resort', name: 'สาขาที่ 1 · รีสอร์ท', short: 'รีสอร์ท', note: 'Luck Swan Resort', match: /Luck\s*Swan\s*Resort/i, off: true },
    { id: 'boutique', name: 'สาขาที่ 2 · บูติก', short: 'บูติก', note: 'Luck Swan Boutique Hotel', match: /Luck\s*Swan\s*Boutique/i },
    { id: 'manee', name: 'สาขาที่ 3 · มณีอินน์', short: 'มณีอินน์', note: 'Manee Inn', match: /Manee\s*Inn|มณี\s*อินน์/i, off: true }
  ];
  const TOKEN_KEY = 'luxfo-token';
  let token = null;
  try { token = localStorage.getItem(TOKEN_KEY) || sessionStorage.getItem(TOKEN_KEY); } catch (e) {}

  async function api(path, opts = {}) {
    const r = await fetch(path, {
      method: opts.method || 'GET',
      headers: Object.assign({ 'content-type': 'application/json' }, token ? { authorization: 'Bearer ' + token } : {}),
      body: opts.body == null ? undefined : JSON.stringify(opts.body)
    });
    let j = {}; try { j = await r.json(); } catch (e) {}
    if (r.status === 401 && token && !opts.login) { signOut(true); }
    if (!r.ok) { const e = new Error(j.error || 'เชื่อมต่อระบบไม่ได้'); e.status = r.status; throw e; }
    return j;
  }

  /* ---- the checker page talks to storage through this small query object (same shape it used before) ---- */
  function query(filters = {}) {
    return {
      where(field, op, val) {
        const f = Object.assign({}, filters);
        if (field === 'branch' && op === '==') f.branch = val;
        else if (field === 'day' && op === 'in') f.dayIn = val.join(',');
        else if (field === 'day' && op === '>=') f.dayFrom = val;
        else if (field === 'noteOpen' && op === '==' && val) f.noteOpen = '1';
        return query(f);
      },
      limit(n) { return query(Object.assign({}, filters, { limit: n })); },
      async get() {
        const j = await api('/api/shifts?' + new URLSearchParams(filters));
        const docs = j.shifts.map(s => ({ id: s.id, data: () => s }));
        return { docs, empty: !docs.length };
      },
      doc(id) { return { set: d => api('/api/shifts/' + encodeURIComponent(id), { method: 'PUT', body: d }) }; }
    };
  }
  const db = { collection: () => query() };

  // AI photo reading goes through the server, which holds the Anthropic key
  const blobToB64 = b => new Promise((res, rej) => { const r = new FileReader(); r.onload = () => res(String(r.result).split(',')[1]); r.onerror = rej; r.readAsDataURL(b); });
  const sample = {
    async json(prompt, o) {
      const b = o.images[0];
      try { return (await api('/api/ai/read', { method: 'POST', body: { prompt, image: await blobToB64(b), mediaType: b.type || 'image/jpeg' } })).data; }
      catch (e) { const x = new Error(e.message); x.code = e.status === 429 ? 'rate_limited' : e.status === 503 ? 'not_granted' : 'error'; throw x; }
    }
  };
  const dl = { save({ filename, data }) { const a = document.createElement('a'); a.href = URL.createObjectURL(new Blob([data], { type: 'text/html' })); a.download = filename; document.body.append(a); a.click(); setTimeout(() => { URL.revokeObjectURL(a.href); a.remove(); }, 500); } };

  const FO = g.FO = { api, db, sample, dl, esc, BRANCHES, ROLE_TH, me: null, perms: {}, sites: [], ai: false, users: [],
    can: p => !!FO.perms[p],
    review: (id, result, comment) => api('/api/shifts/' + encodeURIComponent(id) + '/review', { method: 'POST', body: { result, comment } }),
    async loadUsers() { try { FO.users = (await api('/api/users')).users; } catch (e) { FO.users = []; } return FO.users; } };

  /* ---------------- sign-in ---------------- */
  function showLogin(setup) {
    document.body.classList.add('auth');
    $('login').innerHTML = `<div class="lg-card">
      <p class="lg-mark">L<b>Ü</b>X <span>FO</span></p>
      <h1>${setup ? 'ตั้งค่าระบบครั้งแรก' : 'เข้าสู่ระบบ'}</h1>
      <p class="lead">${setup ? 'สร้างบัญชีผู้ดูแลระบบ (IT) คนแรก แล้วเพิ่มพนักงานคนอื่นในเมนูผู้ใช้งาน' : 'ระบบตรวจปิดเวร Front Office · ลักษวรรณ'}</p>
      <form id="lgForm" novalidate>
        ${setup ? `<label>ชื่อ-นามสกุล<input id="lgName" autocomplete="name" required></label>` : ''}
        <label>${setup ? 'อีเมล' : 'อีเมลหรือรหัสพนักงาน'}<input id="lgUser" type="${setup ? 'email' : 'text'}" autocomplete="username" required placeholder="name@luckswangroup.com"></label>
        <label>รหัสผ่าน<input id="lgPw" type="password" autocomplete="${setup ? 'new-password' : 'current-password'}" required></label>
        ${setup ? `<label>ยืนยันรหัสผ่าน<input id="lgPw2" type="password" autocomplete="new-password" required></label>` : `<label class="chk"><input type="checkbox" id="lgRemember"> จดจำการเข้าสู่ระบบ 30 วัน (เครื่องส่วนตัวเท่านั้น)</label>`}
        <button id="lgBtn">${setup ? 'สร้างบัญชีและเข้าสู่ระบบ' : 'เข้าสู่ระบบ'}</button>
        <p class="lg-err" id="lgErr" role="alert"></p>
      </form>
      ${setup ? '' : '<p class="note">ลืมรหัสผ่าน ติดต่อผู้ดูแลระบบ (IT) ให้รีเซ็ตให้</p>'}</div>`;
    $('lgForm').addEventListener('submit', async e => {
      e.preventDefault(); const err = $('lgErr'); err.textContent = '';
      const user = $('lgUser').value.trim(), pw = $('lgPw').value;
      if (setup && pw !== $('lgPw2').value) { err.textContent = 'รหัสผ่านสองช่องไม่ตรงกัน'; return; }
      $('lgBtn').disabled = true;
      try {
        const j = setup ? await api('/api/setup', { method: 'POST', body: { name: $('lgName').value, email: user, password: pw }, login: true })
          : await api('/api/login', { method: 'POST', body: { email: user, password: pw, remember: $('lgRemember').checked }, login: true });
        token = j.token;
        try { (setup || $('lgRemember').checked ? localStorage : sessionStorage).setItem(TOKEN_KEY, token); } catch (x) {}
        location.reload();
      } catch (x) { err.textContent = x.message; $('lgBtn').disabled = false; }
    });
    (setup ? $('lgName') : $('lgUser')).focus();
  }
  function signOut(expired) {
    const t = token; token = null;
    try { localStorage.removeItem(TOKEN_KEY); sessionStorage.removeItem(TOKEN_KEY); } catch (e) {}
    if (t && !expired) fetch('/api/logout', { method: 'POST', headers: { authorization: 'Bearer ' + t } }).finally(() => location.reload());
    else location.reload();
  }

  /* ---------------- menus ---------------- */
  function menus() {
    for (const el of document.querySelectorAll('[data-p]')) el.hidden = !FO.can(el.dataset.p);
    $('userBtn').textContent = (FO.me.name || '?').trim().split(/\s+/).slice(0, 2).map(w => w[0]).join('').toUpperCase();
    $('userBtn').title = FO.me.name;
  }
  function userMenu() {
    const old = document.querySelector('.umenu'); if (old) { old.remove(); return; }
    const m = document.createElement('div'); m.className = 'umenu'; m.setAttribute('role', 'menu');
    m.innerHTML = `<div class="um-h"><b>${esc(FO.me.name)}</b><span>${esc(ROLE_TH[FO.me.role] || FO.me.role)} · ${esc(FO.me.email)}</span><span>${FO.sites.length === 3 ? 'ทุกสาขา' : esc(FO.sites.map(s => (BRANCHES.find(b => b.id === s) || {}).short || s).join(', '))}</span></div>
      <button class="ghost" data-um="pw">เปลี่ยนรหัสผ่าน</button><button class="ghost" data-um="out">ออกจากระบบ</button>`;
    document.body.append(m);
    m.addEventListener('click', e => { const a = e.target.closest('[data-um]'); if (!a) return; m.remove(); if (a.dataset.um === 'out') signOut(); else changePw(false); });
  }
  function changePw(forced) {
    const d = document.createElement('dialog'); d.className = 'dlg';
    d.innerHTML = `<form method="dialog" id="pwForm"><h2>${forced ? 'ตั้งรหัสผ่านใหม่ก่อนใช้งาน' : 'เปลี่ยนรหัสผ่าน'}</h2>
      ${forced ? '<p class="note">ผู้ดูแลระบบตั้งรหัสผ่านชั่วคราวให้ กรุณาตั้งรหัสของคุณเอง</p>' : ''}
      <label>รหัสผ่านเดิม<input type="password" id="pwOld" autocomplete="current-password" required></label>
      <label>รหัสผ่านใหม่ (8 ตัวขึ้นไป)<input type="password" id="pwNew" autocomplete="new-password" required></label>
      <label>ยืนยันรหัสผ่านใหม่<input type="password" id="pwNew2" autocomplete="new-password" required></label>
      <p class="lg-err" id="pwErr" role="alert"></p>
      <div class="row">${forced ? '' : '<button type="button" class="ghost" id="pwCancel">ยกเลิก</button>'}<button id="pwSave">บันทึก</button></div></form>`;
    document.body.append(d); d.showModal();
    if (forced) d.addEventListener('cancel', e => e.preventDefault());
    const c = d.querySelector('#pwCancel'); if (c) c.onclick = () => { d.close(); d.remove(); };
    d.querySelector('#pwForm').addEventListener('submit', async e => {
      e.preventDefault(); const err = d.querySelector('#pwErr');
      if (d.querySelector('#pwNew').value !== d.querySelector('#pwNew2').value) { err.textContent = 'รหัสผ่านใหม่สองช่องไม่ตรงกัน'; return; }
      try { await api('/api/me/password', { method: 'POST', body: { old: d.querySelector('#pwOld').value, password: d.querySelector('#pwNew').value } }); d.close(); d.remove(); FO.toast('เปลี่ยนรหัสผ่านแล้ว'); }
      catch (x) { err.textContent = x.message; }
    });
  }
  FO.toast = t => { const p = document.createElement('div'); p.className = 'mini-toast'; p.textContent = t; document.body.append(p); setTimeout(() => p.remove(), 3000); };

  /* ---------------- start ---------------- */
  async function boot() {
    if (!token) {
      let setup = false; try { setup = (await api('/api/setup', { login: true })).needsSetup; } catch (e) {}
      return showLogin(setup);
    }
    let me; try { me = await api('/api/me'); } catch (e) { if (e.status === 401 || e.status === 403) return; document.body.classList.add('auth'); $('login').innerHTML = `<div class="lg-card"><h1>เชื่อมต่อระบบไม่ได้</h1><p class="lead">${esc(e.message)}</p><button onclick="location.reload()">ลองใหม่</button></div>`; return; }
    Object.assign(FO, { me: me.user, perms: me.perms, sites: me.sites, ai: me.ai });
    document.body.classList.remove('auth'); menus();
    $('userBtn').addEventListener('click', e => { e.stopPropagation(); userMenu(); });
    document.addEventListener('click', e => { if (!e.target.closest('.umenu')) { const m = document.querySelector('.umenu'); if (m) m.remove(); } if (!e.target.closest('.grp')) for (const x of document.querySelectorAll('.grp.open')) x.classList.remove('open'); });
    for (const gb of document.querySelectorAll('.grp > button')) gb.addEventListener('click', e => { e.stopPropagation(); const p = gb.parentElement; p.classList.toggle('open'); const r = gb.getBoundingClientRect(), pop = p.querySelector('.pop'); pop.style.left = Math.max(8, Math.min(r.left, innerWidth - 220)) + 'px'; pop.style.top = (r.bottom + 6) + 'px'; gb.setAttribute('aria-expanded', p.classList.contains('open')); });
    await FO.loadUsers();
    if (!FO.can('close') && !location.hash) location.hash = FO.can('dash') ? '#dash' : FO.can('review') ? '#review' : '#manual';
    g.startClose();
    if (FO.me.mustChange) changePw(true);
  }
  g.addEventListener('DOMContentLoaded', boot);
})(window);
