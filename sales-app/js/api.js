/* Luck Swan Sales — cloud sync (Cloudflare Workers + D1) and function-sheet approval rules.
 * When the app is served by the worker, /api/health answers and the app runs in shared "online" mode.
 * Anywhere else (GitHub Pages, a local file) it keeps working on this device's own data. */
(function (g) {
  'use strict';
  const U = g.U, Store = g.Store;

  /* ---------------- approval rules (mirrors worker/src/index.js) ---------------- */
  const RANK = { sales: 1, acc: 1, head: 2, manager: 3, admin: 4 };
  const Approval = {
    RANK,
    content(b) {
      const { approval, status, rev, revNote, signoff, ss, tags, reqs, ...c } = b || {};
      c.depts = Object.fromEntries(Object.entries((b && b.depts) || {}).map(([k, v]) => [k, { items: v.items || [], owner: v.owner || '' }]));
      return c;
    },
    state(b) { return (b && b.approval && b.approval.state) || 'approved'; },
    // the admin's sign-off (owner, 10 Dec 2026: one approval, not two): the stored sign-off, or an approval an admin gave
    // on the sheet itself (pressing อนุมัติ there, or an admin's own edit), so the admin is never asked to approve it again
    signoff(b) {
      if (!b) return null;
      if (b.signoff) return b.signoff;
      const a = b.approval;
      if (!a || a.state !== 'approved' || !a.by || a.imported) return null;
      const u = (Store.db.users || []).find(x => x.id === a.by);
      return u && u.role === 'admin' ? { by: a.by, byName: a.byName || u.name, at: a.at || '' } : null;
    },
    rank(u) { return (u && RANK[u.role]) || 1; },
    // called when a function sheet was saved; prev = the version before this edit
    apply(b, prev, user) {
      // quotations split off ones already on the sheet (แยกใบเสนอราคา) change no line on it: not an edit to approve
      const had = prev ? [prev.quoteId].concat(prev.quoteIds || []) : [];
      const splitOnly = !!prev && (b.quoteIds || []).filter(x => !had.includes(x)).every(x => { const q = Store.quote(x); return q && had.includes(q.splitFrom); });
      const cmp = x => { const c = this.content(x); if (splitOnly) delete c.quoteIds; return JSON.stringify(c); };
      const changed = !prev || cmp(prev) !== cmp(b);
      if (!changed) { if (prev && prev.approval) b.approval = prev.approval; return; }
      // an edited sheet needs the admin's sign-off again, unless an admin made the edit (their edit is their approval)
      if (user && user.role === 'admin') b.signoff = { by: user.id, byName: user.name, at: U.nowTH() }; else delete b.signoff;
      const prevAppr = prev ? (prev.approval || { state: 'approved' }) : null;
      if (this.rank(user) >= RANK.manager) b.approval = { state: 'approved', by: user.id, byName: user.name, at: U.nowTH(), auto: true };
      else b.approval = { state: 'pending', requestedBy: user.id, requestedByName: user.name, requestedAt: U.nowTH(),
        base: prevAppr && prevAppr.state === 'approved' ? this.content(prev) : (prevAppr ? prevAppr.base || null : null) };
    },
    canDecide(b, me) {
      const a = b && b.approval;
      if (!a || a.state !== 'pending' || !me) return false;
      const req = Store.db.users.find(u => u.id === a.requestedBy);
      return this.rank(me) > (req ? this.rank(req) : 1);
    }
  };

  /* ---------------- sync ---------------- */
  const TOKEN = 'lsSales.token';
  const kindsOf = db => ({
    quote: db.quotes.map(q => [q.id, q]),
    beo: db.beos.map(b => [b.id, b]),
    staff: Object.entries(db.staff || {}),
    employees: [['all', { list: db.employees || [] }]],
    settings: [['main', db.settings || {}]],
    catalog: db.catalog && Array.isArray(db.catalog.food) ? [['food', { list: db.catalog.food }]] : [],
    task: (db.tasks || []).map(t => [t.id, t]),
    leave: (db.leaves || []).map(l => [l.id, l]),
    roster: (db.rosters || []).map(r => [r.id, r])
  });
  const userView = u => JSON.stringify({ sig: u.sig || '', name: u.name, email: u.email, role: u.role, roleId: u.roleId || '', dept: u.dept, phone: u.phone || '', status: u.status, twoFA: !!u.twoFA, perms: u.perms || {}, sites: u.sites || [] });

  const API = {
    online: false, setup: false, token: null, serverTime: null, offline: false, serverErr: false, down: null,
    // the live site (any address but a local test one or GitHub Pages) never falls back to this device's own data
    isReal() {
      const h = location.hostname;
      return /^https?:/.test(location.protocol) && !/\.github\.io$/.test(h) && !/^(localhost|127\.|10\.|192\.168\.|0\.0\.0\.0|\[?::1\]?$)/.test(h);
    },
    ver: {}, snap: {}, userSnap: {}, beoPrev: {}, pushing: false, again: false, timer: null, poller: null,

    async detect() {
      if (!/^https?:/.test(location.protocol) || /\.github\.io$/.test(location.hostname)) return false;
      this.down = null;
      try {
        const r = await fetch('api/health', { cache: 'no-store' });
        if (!r.ok || !/json/.test(r.headers.get('content-type') || '')) {
          if (this.isReal()) { let m = ''; try { const j = await r.json(); m = j.message || j.error || ''; } catch (e) { /* not JSON */ } this.down = 'เซิร์ฟเวอร์ตอบกลับผิดปกติ (' + r.status + ')' + (m ? ' · ' + String(m).slice(0, 160) : ''); }
          return false;
        }
        const j = await r.json();
        this.online = !!j.ok; this.setup = !!j.setup;
      } catch (e) { this.online = false; if (this.isReal()) this.down = 'ติดต่อเซิร์ฟเวอร์ไม่ได้ (อินเทอร์เน็ตหรือเซิร์ฟเวอร์ขัดข้อง)'; }
      if (this.online) {
        Store.KEY = 'lsSales.cloud';
        try { this.token = localStorage.getItem(TOKEN) || sessionStorage.getItem(TOKEN); } catch (e) { /* ignore */ }
      }
      return this.online;
    },
    async req(method, path, body) {
      const headers = { 'content-type': 'application/json', 'x-device': g.App ? encodeURIComponent(g.App.deviceName()) : '' };
      if (this.token) headers.authorization = 'Bearer ' + this.token;
      let r;
      try { r = await fetch('api/' + path, { method, headers, body: body === undefined ? undefined : JSON.stringify(body), cache: 'no-store' }); }
      catch (e) { this.setOffline(true); const err = new Error('ไม่สามารถเชื่อมต่อเซิร์ฟเวอร์ได้'); err.network = true; throw err; }
      this.setOffline(false);
      this.setServerErr(r.status >= 500);
      const j = await r.json().catch(() => ({}));
      if (r.status === 401 && path !== 'login') { this.expired(j.error); const err = new Error(j.error || 'กรุณาเข้าสู่ระบบ'); err.status = 401; throw err; }
      if (!r.ok) { const err = new Error(j.message || j.error || 'เกิดข้อผิดพลาด (' + r.status + ')'); err.status = r.status; err.body = j; throw err; }
      return j;
    },
    setOffline(v) {
      if (this.offline === v) return;
      this.offline = v;
      if (g.App) g.App.toast(v ? 'ออฟไลน์ — การแก้ไขจะถูกส่งเมื่อกลับมาออนไลน์' : 'กลับมาออนไลน์แล้ว');
      if (!v) this.queuePush();
      this.netBar();
    },
    // the server answers with an error (e.g. the database's daily limit): saving does not work until it recovers
    setServerErr(v) {
      if (this.serverErr === v) return;
      this.serverErr = v;
      if (!v && g.App) g.App.toast('เซิร์ฟเวอร์กลับมาปกติแล้ว');
      this.netBar();
    },
    // a red bar on top while the server cannot be reached or keeps failing; it stays until things work again
    netBar() {
      let el = document.getElementById('netBar');
      const msg = this.serverErr ? 'เซิร์ฟเวอร์ขัดข้อง — ตอนนี้บันทึกงานไม่ได้ กรุณาหยุดแก้ไขก่อน ระบบจะลองเชื่อมต่อใหม่เอง'
        : this.offline ? 'ออฟไลน์ — การแก้ไขเก็บไว้ในเครื่องนี้ และจะส่งเมื่อกลับมาออนไลน์ อย่าเพิ่งออกจากระบบ' : '';
      if (!msg) { if (el) el.remove(); return; }
      if (!el) { el = document.createElement('div'); el.id = 'netBar'; el.className = 'net-bar'; el.setAttribute('role', 'alert'); document.body.appendChild(el); }
      el.textContent = g.I18N && g.I18N.t ? g.I18N.t(msg) : msg;
    },
    saveToken(token, remember) {
      this.token = token;
      try { localStorage.removeItem(TOKEN); sessionStorage.removeItem(TOKEN); (remember ? localStorage : sessionStorage).setItem(TOKEN, token); } catch (e) { /* ignore */ }
    },
    clearToken() { this.token = null; try { localStorage.removeItem(TOKEN); sessionStorage.removeItem(TOKEN); localStorage.removeItem(Store.KEY); } catch (e) { /* ignore */ } },
    expired(msg) {
      this.clearToken(); this.stopPolling();
      if (g.App && g.App.state.uid) { g.App.state.uid = null; g.App.toast(msg || 'กรุณาเข้าสู่ระบบใหม่'); g.App.go('#/login'); }
    },

    async login(ident, pw, remember) {
      const j = await this.req('POST', 'login', { email: ident, password: pw, remember: !!remember });
      this.saveToken(j.token, remember);
      await this.loadState();
      return j.user;
    },
    async setupAdmin(form, sample) {
      const j = await this.req('POST', 'setup', { name: form.name, email: form.email, password: form.password, sample });
      this.saveToken(j.token, true); this.setup = false;
      await this.loadState();
      return j.user;
    },
    async logout() { try { await this.req('POST', 'logout', {}); } catch (e) { /* ignore */ } this.clearToken(); this.stopPolling(); },

    /* full download */
    async loadState() {
      const j = await this.req('GET', 'state');
      const seed = Store.seedData();
      const db = { v: 1, settings: seed.settings, users: [], quotes: [], beos: [], employees: [], staff: {}, tasks: [], leaves: [], rosters: [], seq: {} };
      this.ver = {}; this.snap = {}; this.userSnap = {};
      Store.db = db;
      g.DATA.applyDepts(null); g.DATA.applyFoodCats(null); g.DATA.applyMeetRooms(null); g.DATA.applyCatalog(null); // built-in menu unless the shared database has an edited one
      for (const d of j.docs) this.applyDoc(d, true);
      for (const u of j.users) this.applyUser(u);
      this.serverTime = j.serverTime;
      this.rememberBeos();
      Store.write();
      this.startPolling();
      return j.me;
    },
    rememberBeos() { this.beoPrev = {}; for (const b of Store.db.beos) this.beoPrev[b.id] = JSON.stringify(b); },

    applyDoc(d, fresh) {
      const key = d.kind + ':' + d.id, db = Store.db;
      if (d.deleted) {
        if (d.kind === 'quote') db.quotes = db.quotes.filter(x => x.id !== d.id);
        if (d.kind === 'beo') db.beos = db.beos.filter(x => x.id !== d.id);
        if (d.kind === 'staff') delete db.staff[d.id];
        if (d.kind === 'task') db.tasks = (db.tasks || []).filter(x => x.id !== d.id);
        if (d.kind === 'leave') db.leaves = (db.leaves || []).filter(x => x.id !== d.id);
        if (d.kind === 'roster') db.rosters = (db.rosters || []).filter(x => x.id !== d.id);
        delete this.ver[key]; delete this.snap[key]; return;
      }
      const data = d.data;
      const replace = (arr) => { const i = arr.findIndex(x => x.id === d.id); if (i >= 0) arr[i] = data; else arr.push(data); };
      if (d.kind === 'quote') { g.DATA.fixQuote(data); replace(db.quotes); }
      else if (d.kind === 'beo') { replace(db.beos); this.beoPrev[d.id] = JSON.stringify(data); }
      else if (d.kind === 'staff') db.staff[d.id] = data;
      else if (d.kind === 'task') replace(db.tasks || (db.tasks = []));
      else if (d.kind === 'leave') replace(db.leaves || (db.leaves = []));
      else if (d.kind === 'roster') replace(db.rosters || (db.rosters = []));
      else if (d.kind === 'employees') db.employees = data.list || [];
      else if (d.kind === 'settings') { db.settings = Object.assign({}, Store.seedData().settings, data); if (typeof db.settings.address === 'string') db.settings.address = db.settings.address.replace(/(จ\.เชียงราย\s*)57000\b/, '$157100'); /* the resort's postcode is 57100 (owner, 25 Dec 2026) */ g.DATA.applyRoomRates(db.settings.roomRates); g.DATA.applyMeetRooms(db.settings.meetRooms); g.DATA.applyDepts(db.settings.depts); g.DATA.applyFoodCats(db.settings.foodCats); }
      else if (d.kind === 'catalog' && d.id === 'food') { db.catalog = { food: data.list || [] }; g.DATA.applyCatalog(db.catalog.food); }
      this.ver[key] = d.version;
      this.snap[key] = JSON.stringify(d.kind === 'employees' ? { list: db.employees } : d.kind === 'settings' ? db.settings : d.kind === 'catalog' ? { list: db.catalog.food } : data);
    },
    applyUser(u) {
      const db = Store.db, i = db.users.findIndex(x => x.id === u.id);
      if (i >= 0) db.users[i] = u; else db.users.push(u);
      this.userSnap[u.id] = userView(u);
    },

    /* upload what changed since the last sync */
    queuePush() {
      if (!this.online || !this.token) return;
      clearTimeout(this.timer);
      this.timer = setTimeout(() => this.push(), 350);
    },
    dirty() {
      const out = [], seen = new Set();
      for (const [kind, list] of Object.entries(kindsOf(Store.db))) for (const [id, data] of list) {
        const key = kind + ':' + id; seen.add(key);
        const s = JSON.stringify(data);
        if (s !== this.snap[key]) out.push({ kind, id, data, key });
      }
      for (const key of Object.keys(this.snap)) if (!seen.has(key) && !/^(catalog|employees|settings):/.test(key)) { const [kind, ...rest] = key.split(':'); out.push({ kind, id: rest.join(':'), del: true, key }); }
      const users = Store.db.users.filter(u => userView(u) !== this.userSnap[u.id]);
      return { docs: out, users };
    },
    async push() {
      if (this.pushing) { this.again = true; return; }
      this.pushing = true;
      let rerender = false;
      try {
        const { docs, users } = this.dirty();
        for (const d of docs) {
          try {
            if (d.del) { await this.req('DELETE', 'doc/' + d.kind + '/' + encodeURIComponent(d.id)); delete this.snap[d.key]; delete this.ver[d.key]; continue; }
            const sent = JSON.stringify(d.data);
            const j = await this.req('PUT', 'doc/' + d.kind + '/' + encodeURIComponent(d.id), { data: d.data, version: this.ver[d.key] || 0 });
            if (JSON.stringify(d.data) !== sent) {
              // edited again while this save was on its way (e.g. a second table moved on the floor plan):
              // keep the newer local copy, take only the server's version, and send the rest next
              this.ver[d.key] = j.doc.version; this.snap[d.key] = JSON.stringify(j.doc.data);
              if (d.kind === 'beo') this.beoPrev[d.id] = JSON.stringify(d.data);
              this.again = true;
            } else {
              this.applyDoc(j.doc);
              if (JSON.stringify(j.doc.data) !== sent) rerender = true;
            }
          } catch (e) {
            if (e.network || e.status === 401) throw e;
            rerender = true;
            // the number of a new quotation / function sheet is taken (e.g. by another property's): renumber, send again
            if (e.status === 409 && e.body && e.body.next) { this.renameLocal(d, e.body.next); this.again = true; if (g.App) g.App.toast(e.message); continue; }
            if (e.status === 409 && e.body && 'doc' in e.body) {
              if (e.body.doc) this.applyDoc(e.body.doc); else this.dropLocal(d);
            } else this.revert(d);
            if (g.App) g.App.toast(e.message);
          }
        }
        for (const u of users) {
          try {
            const j = await this.req('PUT', 'users/' + encodeURIComponent(u.id), { data: u, version: u._v || 0 });
            this.applyUser(j.user); rerender = true;
          } catch (e) {
            if (e.network || e.status === 401) throw e;
            const i = Store.db.users.indexOf(u); if (this.userSnap[u.id] && i >= 0) Object.assign(u, JSON.parse(this.userSnap[u.id])); else if (i >= 0) Store.db.users.splice(i, 1);
            rerender = true; if (g.App) g.App.toast(e.message);
          }
        }
        Store.write();
      } catch (e) { /* offline or signed out: retry later */ }
      finally {
        this.pushing = false;
        if (rerender && g.App && g.App.state.uid) g.App.softRender();
        if (this.again) { this.again = false; this.queuePush(); }
      }
    },
    revert(d) { if (this.snap[d.key]) this.applyDoc({ kind: d.kind, id: d.id, version: this.ver[d.key], data: JSON.parse(this.snap[d.key]) }); else this.dropLocal(d); },
    dropLocal(d) { this.applyDoc({ kind: d.kind, id: d.id, deleted: true }); },
    // give a new, not yet saved quotation / function sheet another number, with everything that points at it
    renameLocal(d, id) {
      const db = Store.db, App = g.App, enc = encodeURIComponent;
      if (d.kind === 'quote') {
        const q = db.quotes.find(x => x.id === d.id); if (!q) return; q.id = id;
        db.beos.forEach(b => { if (b.quoteId === d.id) b.quoteId = id; if (Array.isArray(b.quoteIds)) b.quoteIds = b.quoteIds.map(x => x === d.id ? id : x); });
        if (db.staff && db.staff[d.id]) { db.staff[id] = db.staff[d.id]; delete db.staff[d.id]; }
        if (App) { if (App.state.ctx === d.id) App.setCtx(id); const u = App.state.ui || {}; if (u.staffQ === d.id) u.staffQ = id; if (u.doc && u.doc.id === d.id) u.doc.id = id; }
      } else if (d.kind === 'beo') { const b = db.beos.find(x => x.id === d.id); if (!b) return; b.id = id; }
      if (location.hash.includes('/' + enc(d.id))) location.replace(location.hash.replace('/' + enc(d.id), '/' + enc(id)));
    },

    /* pull other people's changes */
    startPolling() {
      this.stopPolling();
      this.poller = setInterval(() => this.pull(), 30000);
      if (!this._vis) { this._vis = true; document.addEventListener('visibilitychange', () => { if (document.visibilityState === 'visible' && this.online && this.token) this.pull(); }); }
    },
    stopPolling() { clearInterval(this.poller); this.poller = null; },
    async pull() {
      if (!this.token || this.pushing) return;
      try {
        const j = await this.req('GET', 'state?since=' + encodeURIComponent(this.serverTime || ''));
        const { docs: dirty } = this.dirty();
        const busy = new Set(dirty.map(d => d.key));
        let changed = false;
        for (const d of j.docs) {
          const key = d.kind + ':' + d.id;
          if (busy.has(key) || (this.ver[key] && this.ver[key] >= d.version && !d.deleted)) continue;
          this.applyDoc(d); changed = true;
        }
        for (const u of j.users) if (!this.userSnap[u.id] || u._v !== (Store.db.users.find(x => x.id === u.id) || {})._v) { this.applyUser(u); changed = true; }
        if (j.userIds) {
          // drop accounts deleted on the server (only ones the server already knew, never unsent new ones)
          const live = new Set(j.userIds), db = Store.db;
          const gone = db.users.filter(u => this.userSnap[u.id] && !live.has(u.id));
          if (gone.length) { gone.forEach(u => delete this.userSnap[u.id]); db.users = db.users.filter(u => !gone.includes(u)); changed = true; }
        }
        this.serverTime = j.serverTime;
        if (changed) { Store.write(); if (g.App) g.App.softRender(); }
      } catch (e) { /* retry next tick */ }
    },

    /* hooks used by Store.save() */
    beforeSave() {
      const me = g.App && g.App.me();
      if (!me) return;
      for (const b of Store.db.beos) {
        const prevS = this.beoPrev[b.id], cur = JSON.stringify(b);
        if (prevS === cur) continue;
        Approval.apply(b, prevS ? JSON.parse(prevS) : null, me);
        this.beoPrev[b.id] = JSON.stringify(b);
      }
    }
  };

  // wrap Store.save so every edit goes through the approval rules and, when online, to the server
  Store.save = function () { API.beforeSave(); Store.write(); API.queuePush(); };

  g.API = API;
  g.Approval = Approval;
})(window);
