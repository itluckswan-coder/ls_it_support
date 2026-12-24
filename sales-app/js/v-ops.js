/* Luck Swan Sales — operations: function sheet (1j), calendar (1k), staff (1l), users (1m) */
(function (g) {
  'use strict';
  const U = g.U, D = g.DATA, Store = g.Store, App = g.App, ICON = App.ICON;
  const H = U.esc;
  const dept = id => D.DEPTS.find(d => d.id === id) || { name: id, short: id, color: '#999', bg: '#eee', fg: '#333' };
  const tag = id => { const d = dept(id); return `<span class="dept-tag" style="background:${d.bg};color:${d.fg}">${H(d.short)}</span>`; };

  /* =====================================================================
     FUNCTION SHEET / BEO (1j)
     ===================================================================== */
  // the starting schedule and department lists a quotation gives; off = days after the function sheet's first day,
  // tag = the quotation's number on the accounting lines of a joined quotation
  function beoParts(q, off, tag) {
    off = off || 0;
    const days = U.daysOf(q.start, q.end), schedule = {};
    days.forEach((d, i) => schedule[i + 1 + off] = []);
    const push = (day, time, task, place, dp) => { day = (Number(day) || 1) + off; (schedule[day] = schedule[day] || []).push({ time, task, place, dept: dp }); };
    const mr = q.items.find(i => i.sec === 'meet' && D.MEETING_ROOMS.some(r => r.id === i.ref));
    const room = mr && D.MEETING_ROOMS.find(r => r.id === mr.ref);
    for (const it of q.items) for (const s of it.sched || []) {
      if (it.sec === 'meet' && room && it === mr) {
        push(s.day, U.fromHm(Math.max(5, U.hm(s.start) - 2.5)), `จัดห้อง ${(D.LAYOUTS.find(l => l.id === it.layout) || {}).name || ''} ${q.pax} ที่ + โต๊ะลงทะเบียน`, room.name, 'banquet');
        push(s.day, U.fromHm(Math.max(5, U.hm(s.start) - 1.5)), 'ทดสอบเสียงและภาพ', room.name, 'av');
        push(s.day, U.fromHm(Math.max(5, U.hm(s.start) - 1)), 'เปิดลงทะเบียน', 'หน้าห้อง', 'banquet');
      } else if (it.sec === 'food') push(s.day, s.start, it.name + ` · ${U.n(it.q1)} ที่`, s.place || 'หน้าห้อง', 'kitchen');
    }
    const rooms = q.items.filter(i => i.sec === 'room' && !i.free);
    if (rooms.length) {
      push(1, '14:00', `เช็กอินกรุ๊ป ${rooms.reduce((a, r) => a + Number(r.q1), 0)} ห้อง`, 'ล็อบบี้', 'front');
      push(Math.min(days.length, 1 + (Number(rooms[0].q2) || 1)), '12:00', 'เช็กเอาต์กรุ๊ป · เก็บกุญแจ', 'ล็อบบี้', 'front');
    }
    Object.values(schedule).forEach(l => l.sort((a, b) => a.time.localeCompare(b.time)));
    const foods = q.items.filter(i => i.sec === 'food');
    const c = App.calc(q);
    const depts = {
      kitchen: { items: foods.map(f => `${f.name} · ${App.qtyLabel(f)}`).concat((q.dietary || []).length ? [(q.dietary || []).map(x => x.k + ' ' + x.n).join(' · ')] : []), owner: '', ack: false },
      banquet: { items: mr ? [`${(D.LAYOUTS.find(l => l.id === mr.layout) || {}).name || ''} ${q.pax} ที่`, 'โต๊ะลงทะเบียน + ป้ายต้อนรับ', 'น้ำดื่ม กระดาษ ปากกา ทุกที่นั่ง'] : [], owner: '', ack: false },
      av: { items: q.items.filter(i => i.ref && i.ref.startsWith('svc:')).map(i => i.name + ' · ' + i.desc), owner: '', ack: false },
      front: { items: rooms.map(r => `${r.name} ${r.q1} ห้อง × ${r.q2} คืน`), owner: '', ack: false },
      hk: { items: rooms.length ? [`เตรียม ${rooms.reduce((a, r) => a + Number(r.q1), 0)} ห้องก่อน 13:00`, 'ทำความสะอาดห้องประชุมหลังเลิก'] : ['ทำความสะอาดห้องประชุมหลังเลิก'], owner: '', ack: false },
      acc: { items: [`${tag ? q.id + ' · ' : ''}ยอดสุทธิ ${U.n2(c.net)} ฿`, (tag ? q.id + ' · ' : '') + 'มัดจำ ' + (q.deposit || '-'), 'ใบกำกับภาษีในนาม ' + (q.clientFull || q.client)], owner: '', ack: false }
    };
    return { schedule, depts };
  }
  App.makeBEO = function (q) {
    const { schedule, depts } = beoParts(q);
    const b = { id: Store.nextId('FS'), quoteId: q.id, rev: 0, status: 'draft', confirmPax: q.pax + ' ท่าน', payment: q.status === 'confirmed' ? 'มัดจำแล้ว' : 'รอมัดจำ', schedule, depts,
      note: (q.dietary || []).length ? 'ข้อจำกัดอาหาร: ' + q.dietary.map(x => x.k + ' ' + x.n).join(' / ') : '' };
    // the Function No. (RS / BT / MI …/yy, by the quotation's hotel) is issued as the sheet is made; it can still be typed over on the function details page
    if (App.fnNextNo) b.fn = { no: App.fnNextNo(App.siteOfQ(q)) };
    Store.db.beos.unshift(b); Store.save(); App.toast('สร้างใบฟังก์ชัน ' + b.id + (b.fn ? ' · Function No. ' + b.fn.no : '')); return b;
  };

  /* ---------- joining quotations (owner, 15 Dec 2026: some events are split over several quotations) ---------- */
  const nameKey = x => String(x || '').replace(/\s+/g, '').toLowerCase();
  // a quotation that can join: the same customer and hotel as the main one, confirmed and approved, on no other function sheet
  const joinable = (b, q) => { const m = Store.quote(b.quoteId); return !!m && !!q && q.id !== m.id && !App.beoOfQ(q.id) && q.status === 'confirmed' && !!q.bookOk && App.siteOfQ(q) === App.siteOfQ(m) && nameKey(q.client) === nameKey(m.client); };
  // the days of the schedule and floor plans are counted from the first day: renumber them when it moves (delta > 0 = later numbers)
  function shiftDays(b, delta) {
    if (!delta) return;
    const mv = o => { const n = {}; for (const [k, v] of Object.entries(o || {})) { const m = String(k).match(/^(\d+)(.*)$/); if (!m) { n[k] = v; continue; } const d = Number(m[1]) + delta; if (d >= 1) n[d + m[2]] = v; } return n; };
    b.schedule = mv(b.schedule); if (b.plans) b.plans = mv(b.plans);
  }
  const paxTxt = q => (Number(q.pax) || 0) + ' ท่าน';
  App.beoJoinable = joinable;
  App.beoJoin = function (b, id) {
    const q = Store.quote(id); if (!joinable(b, q)) return false;
    const before = App.beoQuote(b);
    b.quoteIds = (b.quoteIds || []).concat(id);
    const after = App.beoQuote(b);
    shiftDays(b, U.diffDays(after.start, before.start));
    const p = beoParts(q, U.diffDays(after.start, q.start), true);
    b.schedule = b.schedule || {};
    U.daysOf(after.start, after.end).forEach((x, i) => { if (!b.schedule[i + 1]) b.schedule[i + 1] = []; });
    for (const [d, rows] of Object.entries(p.schedule)) { const l = b.schedule[d] || (b.schedule[d] = []); l.push(...rows); l.sort((x, y) => x.time.localeCompare(y.time)); }
    b.depts = b.depts || {};
    for (const [k, v] of Object.entries(p.depts)) { const d = b.depts[k] || (b.depts[k] = { items: [], owner: '', ack: false }); d.items = d.items || []; for (const it of v.items) if (!d.items.includes(it)) d.items.push(it); }
    if (b.confirmPax === paxTxt(before)) b.confirmPax = paxTxt(after);
    if ((q.dietary || []).length) { const t = q.dietary.map(x => x.k + ' ' + x.n).join(' / '); if (!String(b.note || '').includes(t)) b.note = [b.note, (b.note ? '' : 'ข้อจำกัดอาหาร: ') + t].filter(Boolean).join(' / '); }
    return true;
  };
  App.beoUnjoin = function (b, id) {
    if (!(b.quoteIds || []).includes(id)) return false;
    const before = App.beoQuote(b), q = Store.quote(id);
    b.quoteIds = b.quoteIds.filter(x => x !== id);
    const after = App.beoQuote(b);
    if (q) {
      // take out what the quotation added, unless the quotations still on the sheet give the same line
      const p = beoParts(q, U.diffDays(before.start, q.start), true);
      const keep = new Set(App.beoQids(b).map(x => Store.quote(x)).filter(Boolean).flatMap(x => Object.values(beoParts(x, 0, true).depts).flatMap(d => d.items)));
      for (const [k, v] of Object.entries(p.depts)) { const d = (b.depts || {})[k]; if (d && d.items) d.items = d.items.filter(it => keep.has(it) || !v.items.includes(it)); }
      for (const [d, rows] of Object.entries(p.schedule)) { const l = (b.schedule || {})[d]; if (!l) continue; for (const r of rows) { const i = l.findIndex(x => x.time === r.time && x.task === r.task && x.dept === r.dept); if (i >= 0) l.splice(i, 1); } }
    }
    shiftDays(b, U.diffDays(after.start, before.start));
    const n = U.daysOf(after.start, after.end).length; for (const k of Object.keys(b.schedule || {})) if (Number(k) > n && !(b.schedule[k] || []).length) delete b.schedule[k];
    if (b.confirmPax === paxTxt(before)) b.confirmPax = paxTxt(after);
    if (!b.quoteIds.length) delete b.quoteIds;
    return true;
  };
  // the quotations on a function sheet, with join / remove for the sales side
  function joinBar(b) {
    const ids = App.beoQids(b), edit = App.salesRole() && App.can('create_quote');
    if (ids.length < 2 && !edit) return '';
    const chip = (id, i) => { const q = Store.quote(id); return `<span class="beo-qchip${q && q.status === 'cancelled' ? ' off' : ''}"><a class="link" href="#/quote/${encodeURIComponent(id)}">${H(id)}</a>${i === 0 ? (ids.length > 1 ? ' <span class="xs muted">(หลัก)</span>' : '') : `${q ? ' <span class="xs muted">' + H(q.title || '') + (q.status === 'cancelled' ? ' · ยกเลิกแล้ว ไม่นับ' : '') + '</span>' : ''}${edit ? `<button class="icon-btn" data-act="beoUnjoin" data-id="${H(id)}" aria-label="เอาใบเสนอราคา ${H(id)} ออก" title="เอาออกจากใบฟังก์ชันนี้">×</button>` : ''}`}</span>`; };
    return `<div class="beo-qbar row wrap small"><span class="muted">ใบเสนอราคาในใบฟังก์ชันนี้</span>${ids.map(chip).join('')}${edit ? '<button class="link" data-act="beoJoin">+ รวมใบเสนอราคาอื่น</button>' : ''}</div>`;
  }

  /* ---------- ประเภทผู้เข้าร่วมงาน และ ลักษณะงาน: two branches of choices on the function sheet ---------- */
  const BT = {
    guests: { name: 'ประเภทผู้เข้าร่วมงาน', def: ['เด็กนักเรียนอนุบาล', 'เด็กนักเรียนมัธยม', 'เด็กนักเรียนมหาวิทยาลัย', 'อาจารย์', 'เจ้าหน้าที่หน่วยงาน', 'ผู้สูงอายุ', 'นักกีฬา', 'นักวิชาการ', 'ผู้อำนวยการหน่วยงาน'] },
    kinds: { name: 'ลักษณะงาน', def: ['ค่ายนักเรียนมีกิจกรรม', 'เข้าร่วมแข่งขันกิจกรรม', 'เปิดตัวสินค้า', 'งานเลี้ยงกินข้าว', 'งานเลี้ยงมีพิธีการ', 'Team building', 'คลาสสอน', 'แข่งขันวิชาการ', 'แข่งขันกีฬา', 'จัดบูธแสดงสินค้า'] }
  };
  const btList = k => { const s = (Store.db.settings || {}).beoTags; return s && Array.isArray(s[k]) ? s[k] : BT[k].def.map((name, i) => ({ id: k[0] + i, name })); };
  // the names picked on a function sheet: { guests: [...], kinds: [...] } (used by the printed forms)
  App.beoTagNames = b => Object.fromEntries(['guests', 'kinds'].map(k => { const list = btList(k); return [k, ((b && b.tags && b.tags[k]) || []).map(id => (list.find(x => x.id === id) || {}).name).filter(Boolean)]; }));
  const btSave = (k, list) => { const st = Store.db.settings || (Store.db.settings = {}); st.beoTags = Object.assign({}, st.beoTags, { [k]: list }); Store.save(); };
  // the lists are shared settings, changed by the sales roles only (admins, sales managers, sales staff; the worker checks too)
  const btCanList = () => App.salesRole();
  function beoTagsCard(b, ui) {
    const pick = App.salesRole(), open = ui.btOpen || {}, tags = b.tags || {};
    const branch = k => {
      const list = btList(k), on = (tags[k] || []).filter(id => list.some(x => x.id === id)), names = on.map(id => list.find(x => x.id === id).name), isOpen = !!open[k], editing = ui.btEdit === k;
      const chips = list.map(x => pick
        ? `<button type="button" class="chip ${on.includes(x.id) ? 'on' : ''}" data-act="btPick" data-k="${k}" data-v="${H(x.id)}" aria-pressed="${on.includes(x.id)}">${on.includes(x.id) ? '<span aria-hidden="true">✓</span>' : ''}<span>${H(x.name)}</span></button>`
        : on.includes(x.id) ? `<span class="chip on">${H(x.name)}</span>` : '').join('');
      const edit = list.map(x => `<div class="pos-row"><input class="input sm" value="${H(x.name)}" data-change="btRen" data-k="${k}" data-v="${H(x.id)}" aria-label="แก้ชื่อ"><button type="button" class="icon-btn" data-act="btDel" data-k="${k}" data-v="${H(x.id)}" aria-label="ลบ ${H(x.name)}" style="color:var(--red)">${ICON.trash}</button></div>`).join('') + '</div>'
        + `<div class="pos-row" style="margin-top:8px"><input class="input sm" id="btNew-${k}" placeholder="เพิ่มตัวเลือกใหม่" aria-label="เพิ่มตัวเลือกใหม่"><button type="button" class="btn red sm" data-act="btAdd" data-k="${k}">+ เพิ่ม</button></div>`;
      const msg = ui.btMsg && editing ? `<div class="xs ${/^!/.test(ui.btMsg) ? 'red' : 'teal'}" style="margin-top:6px" role="status">${H(ui.btMsg.replace(/^!/, ''))}</div>` : '';
      return `<div class="bt-branch"><button class="rm-fold ${isOpen ? 'open' : ''}" data-act="btFold" data-k="${k}" aria-expanded="${isOpen}"><span><b>${H(BT[k].name)}</b>${names.length ? `<span class="small" style="display:block;color:var(--teal-d)">${names.map(H).join(' · ')}</span>` : `<span class="xs muted" style="display:block">${pick ? 'กดเพื่อเลือก' : 'ยังไม่ได้เลือก'}</span>`}</span><i class="rm-chev">▾</i></button>
        ${isOpen ? `<div class="bt-body">${editing ? `<div class="pos-list">${edit}` : `<div class="row wrap" style="gap:6px">${chips || '<span class="small muted">ยังไม่ได้เลือก</span>'}</div>`}
          ${pick && btCanList() ? `<div style="margin-top:10px"><button type="button" class="link xs" data-act="btEdit" data-k="${k}">${editing ? '✓ เสร็จแล้ว' : '✏️ แก้ไข / เพิ่ม / ลบตัวเลือก'}</button></div>` : ''}${msg}</div>` : ''}</div>`;
    };
    return `<section class="card pad" style="margin-bottom:16px"><h2 style="margin-bottom:10px">ประเภทผู้เข้าร่วมงาน และ ลักษณะงาน</h2><div class="bt-grid">${branch('guests')}${branch('kinds')}</div></section>`;
  }
  App.V.beo = {
    title: 'ใบฟังก์ชัน',
    render(p) {
      const ui = App.state.ui.beo || (App.state.ui.beo = { f: 'soon', day: 1 });
      const today = U.today();
      const all = App.siteBeos().map(b => ({ b, q: App.beoQuote(b) })).filter(x => x.q).sort((a, b) => a.q.start.localeCompare(b.q.start));
      // tabs (owner, 26 Nov 2026): ยังไม่อนุมัติ · ใกล้ถึง · งานจบแล้ว (the event's last day has passed, latest first) · ทั้งหมด
      const ended = q => q.end < today;
      const list = all.filter(({ b, q }) => ui.f === 'all' || (ui.f === 'draft' ? g.Approval.state(b) !== 'approved' : ui.f === 'done' ? ended(q) : !ended(q) && U.diffDays(today, q.start) <= 60));
      if (ui.f === 'done') list.sort((a, b) => b.q.end.localeCompare(a.q.end) || b.q.start.localeCompare(a.q.start));
      const sel = all.find(x => x.b.id === p[0]) || list[0] || all[0];
      if (sel && !p[0]) { history.replaceState(null, '', '#/beo/' + encodeURIComponent(sel.b.id)); }
      // the current approval state of a function sheet (owner, 17 Nov 2026): รออนุมัติ · ถูกตีกลับ · อนุมัติแล้ว — not the
      // sending / acknowledging by the departments (before, an approved sheet not yet sent read "ร่าง")
      const fnStage = b => {
        const st = g.Approval.state(b), badge = (c, t) => `<span class="badge st-${c}">${t}</span>`;
        if (st === 'pending') return badge('pending', b.rev ? 'แก้ไข · รออนุมัติ' : 'รออนุมัติ');
        if (st === 'rejected') return badge('tentative', 'ถูกตีกลับ');
        return badge('confirmed', 'อนุมัติแล้ว');
      };
      const left = `<aside>
        <div class="between" style="margin-bottom:14px"><h2 style="font-size:22px">ใบฟังก์ชัน</h2><button class="btn red sm" data-act="beoNew">+ สร้างจากใบเสนอ</button></div>
        <div class="seg fn-tabs" style="width:100%;margin-bottom:14px">${[['draft', 'ยังไม่อนุมัติ'], ['soon', 'ใกล้ถึง'], ['done', 'งานจบแล้ว'], ['all', 'ทั้งหมด']].map(([k, l]) => `<button style="flex:1" class="${ui.f === k ? 'on' : ''}" data-act="beoF" data-v="${k}">${l}</button>`).join('')}</div>
        ${list.map(({ b, q }) => `<a class="beo-item ${sel && sel.b.id === b.id ? 'on' : ''}" href="#/beo/${encodeURIComponent(b.id)}" style="color:inherit">
          <div class="between xs"><span class="mono muted">${H(b.id)}</span><span class="muted">${U.fmtRange(q.start, q.end, { year: false })}</span></div>
          <div class="b" style="margin:4px 0 0">${H(q.title)}</div><div class="small muted" style="margin-bottom:6px">${H(q.client)}</div>
          <div class="between small"><span class="muted">${H((App.beoVenue(b, q).room || {}).name || '')} · ${q.pax} ท่าน</span>
          <span class="row" style="gap:4px">${ui.f !== 'done' && ended(q) ? '<span class="badge fn-ended">งานจบแล้ว</span>' : ''}${fnStage(b)}</span></div></a>`).join('') || '<div class="empty small">ไม่มีใบฟังก์ชัน</div>'}
      </aside>`;
      if (!sel) return `<div class="split left">${left}<div class="empty">ยังไม่มีใบฟังก์ชัน — สร้างจากใบเสนอราคาที่อนุมัติจัดงานแล้ว</div></div>`;
      const { b, q } = sel, days = U.daysOf(q.start, q.end);
      if (ui.day > days.length) ui.day = 1;
      const schedEdit = App.salesRole(); // only the sales side changes the schedule
      const sched = (b.schedule[ui.day] || []).slice().sort((a, c) => a.time.localeCompare(c.time));
      const owner = Store.db.users.find(u => u.id === q.owner);
      const pending = Object.values(b.depts).filter(d => !d.ack).length;
      return `<div class="split left side260">${left}
  <div style="min-width:0">
    <div class="page-hd" style="align-items:flex-start;margin-bottom:16px"><div>
      <div class="row wrap small" style="gap:8px"><span class="mono muted">${H(b.id)}</span>${b.fn && b.fn.no ? `<span class="badge st-draft">Function No. ${H(b.fn.no)}</span>` : ''}<a class="link" href="#/quote/${encodeURIComponent(q.id)}">อ้างอิง ${H(q.id)}</a>${b.rev ? `<span class="badge st-tentative">แก้ไขครั้งที่ ${b.rev}${b.revNote ? ' · ' + H(b.revNote) : ''}</span>` : ''}</div>
      <h1 style="margin-top:6px">${H(q.title)} · ${H(q.client)}</h1>${joinBar(b)}</div>
      <div class="row wrap"><a class="btn ghost no-print" href="#/fn/${encodeURIComponent(b.id)}">รายละเอียดฟังก์ชัน</a>${App.canSalesSum && App.canSalesSum() ? `<a class="btn ghost no-print" href="#/ss/${encodeURIComponent(b.id)}">ใบสรุปสำหรับฝ่ายขาย</a>` : ''}${App.canPlan() ? `<a class="btn ghost no-print" href="#/plan/${encodeURIComponent(b.id)}/${ui.day}">ออกแบบผังงาน</a>` : ''}${App.canReq && App.canReq() ? `<a class="btn ghost no-print" href="#/req/${encodeURIComponent(b.id)}">ใบเบิกอุปกรณ์</a>` : ''}${App.me() && App.me().role === 'admin' ? '<a class="btn ghost no-print" href="#/plansetup">แก้ไขปรับปรุง</a>' : ''}<button class="btn ghost" data-act="docPrint">พิมพ์ / PDF</button><button class="btn red" data-act="beoSend" ${g.Approval.state(b) === 'approved' ? '' : 'disabled title="ต้องได้รับอนุมัติก่อน"'}>${b.status === 'draft' ? 'ส่งให้ ' + Object.keys(D.DEPTS).length + ' แผนก' : 'ส่งฉบับแก้ไข'}</button></div></div>
    ${apprBanner(b)}
    <section class="card facts" style="margin-bottom:16px">
      <div><div class="k">วันงาน</div><div class="v">${U.fmtRange(q.start, q.end)}</div></div>
      <div><div class="k">ยืนยันจำนวน</div><div class="v" data-act="beoEditF" data-f="confirmPax" style="cursor:pointer">${H(b.confirmPax)}</div></div>
      <div><div class="k">ห้องจัดงาน${b.venue ? ' <span class="xs" style="color:var(--teal-d)">(เปลี่ยนจากใบเสนอราคา)</span>' : ''}</div>${(v => { const t = H(((v.room || {}).name) || '-') + (v.layoutName ? ' · ' + H(v.layoutName) : '');
        return canVenue() ? `<div class="v" data-act="beoVenue" style="cursor:pointer" title="เปลี่ยนห้องหรือรูปแบบการจัดห้อง">${t} <span class="xs" aria-hidden="true">✏️</span></div>` : `<div class="v">${t}</div>`; })(App.beoVenue(b, q))}</div>
      <div><div class="k">ผู้ติดต่อลูกค้า</div><div class="v">${H(q.contact || '-')} ${q.phone ? `<a href="${App.tel(q.phone)}">${H(q.phone)}</a>` : ''}</div></div>
      <div><div class="k">ฝ่ายขาย</div><div class="v">${H(owner ? App.firstName(owner) : '-')}${owner && owner.phone ? ' · ' + H(owner.phone) : ''}</div></div>
      <div><div class="k">การชำระเงิน</div><div class="v" data-act="beoEditF" data-f="payment" style="cursor:pointer">${H(b.payment)}</div></div>
    </section>
    ${beoTagsCard(b, ui)}
    <section class="card" style="margin-bottom:16px;overflow:hidden">
      <div class="card-hd"><h2>กำหนดการ · วันที่ ${ui.day} ${U.DS[U.d(days[ui.day - 1]).getDay()]} ${U.fmtD(days[ui.day - 1], { year: false })}</h2>
        <div class="row">${days.length > 1 ? `<div class="seg">${days.map((d, i) => `<button class="${ui.day === i + 1 ? 'on' : ''}" data-act="beoDay" data-v="${i + 1}">วันที่ ${i + 1}</button>`).join('')}</div>` : ''}${schedEdit ? '<button class="btn ghost sm no-print" data-act="beoImport">นำเข้าจากไฟล์</button><button class="btn ghost sm no-print" data-act="beoRow" data-i="-1">+ เพิ่ม</button>' : ''}</div></div>
      <table class="tbl sched resp"><tbody>${sched.map(s => { const i = b.schedule[ui.day].indexOf(s); return `<tr ${schedEdit ? `class="click" data-act="beoRow" data-i="${i}"` : ''}><td class="b num" style="width:80px">${H(s.time)}</td><td>${H(s.task)}</td><td class="muted hide-m">${H(s.place)}</td><td class="r">${tag(s.dept)}</td></tr>`; }).join('') || `<tr><td><div class="empty small">ยังไม่มีกำหนดการ${schedEdit ? ' — กด “+ เพิ่ม”' : ''}</div></td></tr>`}</tbody></table>
    </section>
    ${Object.keys(b.plans || {}).filter(k => k === String(ui.day) || k.startsWith(ui.day + ':')).map(k => { const pl = b.plans[k], rid = k.split(':')[1]; if (!pl) return ''; const rm = rid && D.MEETING_ROOMS.find(r => r.id === rid), seats = App.planSeats(pl); return `<section class="card" style="margin-bottom:16px;overflow:hidden">
      <div class="card-hd"><div><h2>ผังงาน · วันที่ ${ui.day}${rm ? ' · ' + H(rm.th || rm.name) : ''}</h2><div class="small muted">ที่นั่งรวม ${seats} ที่${q.pax && seats !== Number(q.pax) ? ' · ใบเสนอ ' + q.pax + ' ท่าน' : ''}</div></div>${App.canPlan() ? `<a class="btn ghost sm no-print" href="#/plan/${encodeURIComponent(b.id)}/${ui.day}${rid ? '/' + encodeURIComponent(rid) : ''}">แก้ไขผัง</a>` : ''}</div>
      ${App.canPlan() ? `<a href="#/plan/${encodeURIComponent(b.id)}/${ui.day}${rid ? '/' + encodeURIComponent(rid) : ''}" class="fp-thumb" aria-label="เปิดผังงานวันที่ ${ui.day}">${App.planSvg(pl)}</a>` : `<div class="fp-thumb">${App.planSvg(pl)}</div>`}</section>`; }).join('')}
    <div class="dcards" style="margin-bottom:16px">${D.DEPTS.map(dp => {
      const x = b.depts[dp.id] || { items: [], owner: '', ack: false };
      return `<section class="card dcard"><div class="between"><div class="row"><span class="dot" style="background:${dp.color};border-radius:3px;width:11px;height:11px"></span><h3 style="font-size:15px">${H(dp.name)}</h3></div>
        <button class="small b ${x.ack ? 'teal' : 'red'}" style="white-space:nowrap;flex:none" data-act="beoAck" data-v="${dp.id}" title="สลับสถานะรับทราบ">${x.ack ? ICON.check + ' รับทราบแล้ว' : 'รอรับทราบ'}</button></div>
        <ul>${x.items.map(t => `<li>${H(t)}</li>`).join('') || '<li class="muted">—</li>'}</ul>
        <div class="own between"><span>ผู้รับผิดชอบ: ${H(x.owner || '-')}</span><button class="link no-print" data-act="beoDept" data-v="${dp.id}">แก้ไข</button></div></section>`;
    }).join('')}</div>
    <div class="note" style="cursor:pointer" data-act="beoNote"><b>หมายเหตุพิเศษ:</b> ${H(b.note || 'แตะเพื่อเพิ่มหมายเหตุ')}</div>
    ${b.status !== 'draft' && pending ? `<div class="small muted" style="margin-top:10px">ส่งแล้ว · รอรับทราบ ${pending} แผนก</div>` : ''}
  </div></div>`;
    }
  };
  const curB = () => Store.db.beos.find(b => b.id === App.state.params[0]) || App.siteBeos()[0];

  /* kitchen card: add a dish (kind → dish → how many → note) or a menu / package set up on the catering page (owner, 24 Dec 2026).
     Each pick becomes one line of the card's list, which the user can still edit before saving. */
  function kitchenPicker(bg, pax, quote, b) {
    const box = bg.querySelector('#kp'), ta = bg.querySelector('textarea[name=items]'), LIB = D.dishLib();
    const st = { mode: '', cat: '', dish: '', pkg: '', qty: pax, unit: 'ท่าน', note: '', withItems: true, picks: [], lim: [] };
    const staged = {}; // menu → dishes picked here, written to the sheet (b.menuPicks) when the popup is saved
    const curF = () => D.FOOD.find(x => x.id === st.pkg);
    // a menu where the customer picks dishes: start from what the quote picked, then tick here like in the quote (owner, 24 Dec 2026)
    const initPicks = f => {
      const saved = f && (staged[f.id] || ((b && b.menuPicks) || {})[f.id]), qi = f && f.groups && (quote ? quote.items || [] : []).find(i => i.ref === f.id && i.pick);
      const src = saved ? saved.pick : qi ? qi.pick : null;
      st.picks = f && f.groups ? f.groups.map(g => { const o = src && src.find(x => x && x[0] === g.n); return o ? o[1].filter(d => g.d.includes(d)) : []; }) : [];
      st.lim = f && f.groups ? f.groups.map((g, i) => Math.max(st.picks[i].length, Number(saved && saved.lim && saved.lim[i]) || g.pick)) : [];
      if (saved && saved.pickNote) st.note = saved.pickNote;
    };
    const UNITS = ['ท่าน', 'ที่', 'โต๊ะ', 'ถาด', 'ชุด', 'รอบ', 'มื้อ'];
    const cats = D.FOOD_CATS.filter(c => c.id !== 'all' && D.FOOD.some(f => f.cat === c.id));
    const fields = () => `<div class="grid g2" style="margin-top:10px"><div><label class="f">3. จำนวน</label><div class="row" style="gap:6px"><input class="input" data-k="qty" inputmode="numeric" value="${H(st.qty)}" style="flex:1;min-width:0" aria-label="จำนวน"><select class="input" data-k="unit" style="width:auto" aria-label="หน่วย">${UNITS.map(u => `<option value="${u}" ${u === st.unit ? 'selected' : ''}>${u}</option>`).join('')}</select></div></div>
      <div><label class="f">4. หมายเหตุ (ไม่บังคับ)</label><input class="input" data-k="note" value="${H(st.note)}" placeholder="เช่น ไม่เผ็ด 1 โต๊ะ"></div></div>`;
    // the card gets one line per kind for a pick-your-dishes menu (owner, 24 Dec 2026), else one line
    const lines = () => {
      const qty = String(st.qty || '').trim(), note = st.note.trim(), f = st.mode === 'pkg' && curF();
      const head = st.mode === 'dish' ? st.dish : f ? f.name : '';
      if (!head) return [];
      const top = [head, qty ? qty + ' ' + st.unit : ''].filter(Boolean).join(' · ');
      if (f && f.groups) return [top].concat(f.groups.map((g, i) => (st.picks[i] || []).length ? '– ' + D.shortGroup(g.n) + ': ' + st.picks[i].join(', ') : '').filter(Boolean), note ? ['– หมายเหตุ: ' + note] : []);
      const sub = f && st.withItems ? (f.items || []).map(D.itemText).filter(Boolean).join(', ') : '';
      return [[top, sub, note ? 'หมายเหตุ: ' + note : ''].filter(Boolean).join(' · ')];
    };
    const line = () => lines().join('\n');
    function draw() {
      if (!st.mode) { box.innerHTML = ''; return; }
      let h = '';
      if (st.mode === 'dish') {
        h = `<div class="ce-step xs">1. เลือกประเภทอาหาร · 2. เลือกเมนูอาหาร</div><div class="kp-tree">${LIB.map(c => { const open = st.cat === c.id; return `<div class="kp-node${open ? ' open' : ''}"><button type="button" class="kp-head" data-kc="${H(c.id)}" aria-expanded="${open}"><span>${open ? '▾' : '▸'} ${H(c.n)}</span><span class="xs muted">${c.d.length} เมนู</span></button>
          ${open ? `<div class="ce-dishes kp-dishes">${c.d.map(x => `<button type="button" class="chip sm ${st.dish === x ? 'on-teal' : ''}" data-kd="${H(x)}" aria-pressed="${st.dish === x}">${st.dish === x ? '✓ ' : ''}${H(x)}</button>`).join('')}</div>` : ''}</div>`; }).join('')}</div>`;
      } else {
        const f = D.FOOD.find(x => x.id === st.pkg);
        h = `<label class="f">1. เลือกแพ็กเกจ / เมนูที่เซ็ตไว้</label><select class="input" data-k="pkg"><option value="">เลือก…</option>${cats.map(c => `<optgroup label="${H(c.name)}">${D.FOOD.filter(x => x.cat === c.id).map(x => `<option value="${H(x.id)}" ${x.id === st.pkg ? 'selected' : ''}>${H(x.name)} · ${U.n(x.price)}/${H(x.unit || 'ท่าน')}</option>`).join('')}</optgroup>`).join('')}</select>
          ${f && f.groups ? (() => { const left = f.groups.map((g, i) => (st.picks[i] || []).length < st.lim[i] ? D.shortGroup(g.n) + ' อีก ' + (st.lim[i] - st.picks[i].length) : '').filter(Boolean);
            return `<div class="xs muted" style="margin-top:8px">2. เลือกเมนูอาหารตามประเภท${quote && quote.items.some(i => i.ref === f.id && i.pick) ? ' (ดึงจากใบเสนอราคาแล้ว แก้ได้)' : ''}</div><div class="dp-groups" style="margin-top:6px">${f.groups.map((g, i) => { const n = st.picks[i].length, lim = st.lim[i]; return `<div class="dp-grp"><div class="between" style="gap:8px;margin-bottom:4px"><b class="small">${H(g.n)}</b><span class="row" style="gap:4px;flex:none"><button type="button" class="kp-lim" data-kl="${i}" data-d="-1" ${lim <= 1 ? 'disabled' : ''} aria-label="ลดจำนวนที่เลือกได้">−</button><span class="badge ${n >= lim ? 'st-confirmed' : ''}">${n}/${lim}</span><button type="button" class="kp-lim" data-kl="${i}" data-d="1" ${lim >= g.d.length ? 'disabled' : ''} aria-label="เพิ่มจำนวนที่เลือกได้">+</button></span></div>${g.d.map(d => { const on = st.picks[i].includes(d), off = !on && n >= lim; return `<label class="dp-dish${off ? ' off' : ''}"><input type="checkbox" data-kg="${i}" value="${H(d)}"${on ? ' checked' : ''}${off ? ' disabled' : ''}> ${H(d)}</label>`; }).join('')}</div>`; }).join('')}</div>${left.length ? `<div class="xs" style="color:#9A5B00;margin-top:6px">ยังเลือกไม่ครบ: ${H(left.join(' · '))}</div>` : ''}`; })() : ''}${f && !f.groups && (f.items || []).length ? `<div class="xs muted" style="margin-top:6px">2. ในเมนูนี้: ${H(f.items.map(D.itemText).filter(Boolean).join(', '))}</div><label class="row xs" style="gap:6px;margin-top:4px"><input type="checkbox" data-k="withItems" ${st.withItems ? 'checked' : ''}> ใส่รายละเอียดเมนูลงในรายการด้วย</label>` : ''}`;
      }
      const ready = st.mode === 'dish' ? !!st.dish : !!st.pkg;
      box.innerHTML = `<div class="kp">${h}${ready ? fields() : ''}
        ${ready ? `<div class="kp-prev small">จะเพิ่ม:<b style="display:block;white-space:pre-line">${H(line())}</b></div>` : ''}
        <div class="row" style="gap:8px;justify-content:flex-end;margin-top:10px"><button type="button" class="btn ghost sm" data-kx>ปิด</button><button type="button" class="btn sm red" data-kadd ${ready ? '' : 'disabled'}>+ เพิ่มลงรายการ</button></div></div>`;
    }
    // put the current pick on the list (also when "บันทึก" is pressed without "+ เพิ่มลงรายการ")
    function addNow() {
      const l = line(); if (!l) return false;
      const f = st.mode === 'pkg' && curF();
      if (f && f.groups) staged[f.id] = { pick: f.groups.map((g, i) => [g.n, st.picks[i].slice()]), lim: st.lim.slice(), pickNote: st.note.trim(), qty: String(st.qty || '').trim(), unit: st.unit };
      ta.value = (ta.value.trim() ? ta.value.replace(/\s+$/, '') + '\n' : '') + l;
      st.dish = st.pkg = ''; st.picks = []; st.lim = []; st.note = ''; st.qty = pax; st.unit = 'ท่าน';
      return true;
    }
    bg._kpFlush = () => { addNow(); return staged; };
    bg.addEventListener('click', e => {
      const t = e.target.closest('[data-kp],[data-kc],[data-kd],[data-kx],[data-kadd],[data-kl]'); if (!t || !box.parentNode.contains(t)) return;
      if (t.dataset.kl != null) { const i = Number(t.dataset.kl), g = curF().groups[i]; st.lim[i] = Math.max(1, Math.min(g.d.length, st.lim[i] + Number(t.dataset.d))); if (st.picks[i].length > st.lim[i]) st.picks[i].length = st.lim[i]; draw(); return; }
      if (t.dataset.kp) { st.mode = st.mode === t.dataset.kp ? '' : t.dataset.kp; st.dish = st.pkg = ''; st.picks = []; st.note = ''; st.qty = pax; st.unit = 'ท่าน'; }
      if (t.dataset.kc != null) { st.cat = st.cat === t.dataset.kc ? '' : t.dataset.kc; }
      if (t.dataset.kd != null) st.dish = st.dish === t.dataset.kd ? '' : t.dataset.kd;
      if (t.dataset.kx != null) st.mode = '';
      if (t.dataset.kadd != null) { if (!addNow()) return; App.toast('เพิ่มลงรายการแล้ว — กดบันทึกเพื่อเก็บ'); }
      draw();
    });
    const onField = e => {
      if (e.type === 'change' && e.target.matches && e.target.matches('input[data-kg]') && box.contains(e.target)) {
        const i = Number(e.target.dataset.kg), f = curF(), a = st.picks[i], g = f.groups[i];
        if (e.target.checked) { if (!a.includes(e.target.value) && a.length < st.lim[i]) a.push(e.target.value); } else if (a.includes(e.target.value)) a.splice(a.indexOf(e.target.value), 1);
        a.sort((x, y) => g.d.indexOf(x) - g.d.indexOf(y)); draw(); return;
      }
      if (e.target.dataset && e.target.dataset.kg != null) return;
      const k = e.target.dataset && e.target.dataset.k; if (!k || !box.contains(e.target)) return;
      if (k === 'withItems') st.withItems = e.target.checked; else st[k] = e.target.value;
      if (k === 'pkg') { const f = D.FOOD.find(x => x.id === st.pkg); initPicks(f); if (f && /โต๊ะ/.test(f.unit || '')) st.unit = 'โต๊ะ'; draw(); return; }
      if (e.type === 'change' && (k === 'unit' || k === 'withItems')) { draw(); return; }
      const pv = box.querySelector('.kp-prev b'); if (pv) pv.textContent = line();
    };
    bg.addEventListener('input', onField); bg.addEventListener('change', onField);
    draw();
  }

  /* banquet card: pick a room layout, or an item (kind → item → how many → note), the same way as the kitchen card (owner, 24 Dec 2026) */
  const BQ_LIB = [
    { id: 'tbl', n: 'โต๊ะ / เก้าอี้', d: [['โต๊ะลงทะเบียน', 'ตัว'], ['โต๊ะประธาน', 'ตัว'], ['โต๊ะกลม 10 ที่', 'ตัว'], ['โต๊ะค็อกเทล', 'ตัว'], ['โต๊ะวางอาหาร / บุฟเฟ่ต์', 'ตัว'], ['โต๊ะเบรก', 'ตัว'], ['โต๊ะวางของ', 'ตัว'], ['เก้าอี้เสริม', 'ตัว'], ['เก้าอี้คลุมผ้า', 'ตัว']] },
    { id: 'cloth', n: 'ผ้า / ตกแต่ง', d: [['ผ้าคลุมโต๊ะสีครีม', 'ผืน'], ['ผ้าคลุมโต๊ะสีขาว', 'ผืน'], ['ผ้าระบายโต๊ะ', 'ตัว'], ['ดอกไม้หน้าเวที', 'จุด'], ['ดอกไม้โต๊ะประธาน', 'จุด'], ['ดอกไม้บนโต๊ะ', 'แจกัน'], ['ฉากหลัง / Backdrop', 'ชุด'], ['ป้ายไวนิล', 'ป้าย']] },
    { id: 'sign', n: 'ป้าย / ต้อนรับ', d: [['ป้ายต้อนรับ', 'ป้าย'], ['ป้ายบอกทาง', 'ป้าย'], ['ป้ายชื่อบนโต๊ะ', 'ป้าย'], ['ป้ายชื่อวิทยากร', 'ป้าย'], ['ขาตั้งป้าย', 'ตัว']] },
    { id: 'desk', n: 'ของบนโต๊ะผู้เข้าร่วม', d: [['น้ำดื่ม กระดาษ ปากกา ทุกที่นั่ง', 'ชุด'], ['น้ำดื่ม', 'ขวด'], ['แก้วน้ำ', 'ใบ'], ['กระดาษโน้ต', 'ชุด'], ['ปากกา', 'ด้าม'], ['ลูกอม', 'จาน']] },
    { id: 'stage', n: 'เวที / อุปกรณ์', d: [['เวที', 'ชุด'], ['โพเดียม / แท่นบรรยาย', 'ตัว'], ['ไวท์บอร์ด', 'ตัว'], ['ฟลิปชาร์ต', 'ชุด'], ['บอร์ดติดประกาศ', 'ตัว']] }
  ];
  function bqPicker(bg, pax, quote) {
    const box = bg.querySelector('#kp'), ta = bg.querySelector('textarea[name=items]');
    const qLay = quote && (quote.items || []).find(i => i.sec === 'meet' && i.layout), lay0 = qLay ? qLay.layout : '';
    const fresh = () => ({ lay: lay0, item: '', unit: 'ตัว', qty: '', note: '' });
    const st = Object.assign({ mode: '', cat: '' }, fresh());
    const UNITS = ['ที่', 'ตัว', 'ชุด', 'ผืน', 'จุด', 'ป้าย', 'แจกัน', 'ขวด', 'ใบ', 'ด้าม', 'จาน', 'ชิ้น'];
    const layName = id => (D.LAYOUTS.find(l => l.id === id) || {}).name || '';
    const line = () => {
      const head = st.mode === 'lay' ? layName(st.lay) : st.item.trim(); if (!head) return '';
      const qty = String(st.qty || '').trim(), unit = st.mode === 'lay' ? 'ที่' : st.unit, note = st.note.trim();
      return [head, qty ? qty + ' ' + unit : ''].filter(Boolean).join(' ') + (note ? ' · ' + note : '');
    };
    function draw() {
      if (!st.mode) { box.innerHTML = ''; return; }
      let h;
      if (st.mode === 'lay') {
        h = `<div class="ce-step xs">1. เลือกรูปแบบจัดห้อง${lay0 ? ' (ดึงจากใบเสนอราคาแล้ว แก้ได้)' : ''}</div><div class="row wrap" style="gap:6px">${D.LAYOUTS.map(l => `<button type="button" class="chip sm ${st.lay === l.id ? 'on-teal' : ''}" data-bl="${H(l.id)}" aria-pressed="${st.lay === l.id}">${st.lay === l.id ? '✓ ' : ''}${H(l.name)}</button>`).join('')}</div>
          ${st.lay ? `<div class="grid g2" style="margin-top:10px"><div><label class="f">2. จำนวนที่นั่ง</label><div class="row" style="gap:6px"><input class="input" data-k="qty" inputmode="numeric" value="${H(st.qty)}" style="flex:1;min-width:0" aria-label="จำนวนที่นั่ง"><span class="small muted">ที่</span></div></div>
          <div><label class="f">3. หมายเหตุ (ไม่บังคับ)</label><input class="input" data-k="note" value="${H(st.note)}" placeholder="เช่น ผ้าคลุมโต๊ะสีครีม"></div></div>` : ''}`;
      } else {
        h = `<div class="ce-step xs">1. เลือกประเภท · 2. เลือกรายการ</div><div class="kp-tree">${BQ_LIB.map(c => { const open = st.cat === c.id; return `<div class="kp-node${open ? ' open' : ''}"><button type="button" class="kp-head" data-bc="${H(c.id)}" aria-expanded="${open}"><span>${open ? '▾' : '▸'} ${H(c.n)}</span><span class="xs muted">${c.d.length} รายการ</span></button>
          ${open ? `<div class="ce-dishes kp-dishes">${c.d.map(([x, u]) => `<button type="button" class="chip sm ${st.item === x ? 'on-teal' : ''}" data-bi="${H(x)}" data-u="${H(u)}" aria-pressed="${st.item === x}">${st.item === x ? '✓ ' : ''}${H(x)}</button>`).join('')}</div>` : ''}</div>`; }).join('')}</div>
          <div class="row" style="gap:6px;margin-top:8px"><input class="input sm" style="flex:1;min-width:0" data-k="item" value="${H(BQ_LIB.some(c => c.d.some(([x]) => x === st.item)) ? '' : st.item)}" placeholder="หรือพิมพ์รายการอื่นเอง" aria-label="รายการอื่น"></div>
          ${`<div class="grid g2" style="margin-top:10px"><div><label class="f">3. จำนวน</label><div class="row" style="gap:6px"><input class="input" data-k="qty" inputmode="numeric" value="${H(st.qty)}" style="flex:1;min-width:0" aria-label="จำนวน"><select class="input" data-k="unit" style="width:auto" aria-label="หน่วย">${UNITS.concat(UNITS.includes(st.unit) ? [] : [st.unit]).map(u => `<option value="${H(u)}" ${u === st.unit ? 'selected' : ''}>${H(u)}</option>`).join('')}</select></div></div>
          <div><label class="f">4. หมายเหตุ (ไม่บังคับ)</label><input class="input" data-k="note" value="${H(st.note)}" placeholder="เช่น หน้าห้อง"></div></div>`}`;
      }
      const ready = !!line();
      box.innerHTML = `<div class="kp">${h}<div class="kp-prev small"${ready ? '' : ' hidden'}>จะเพิ่ม:<b style="display:block">${H(line())}</b></div>
        <div class="row" style="gap:8px;justify-content:flex-end;margin-top:10px"><button type="button" class="btn ghost sm" data-bx>ปิด</button><button type="button" class="btn sm red" data-badd ${ready ? '' : 'disabled'}>+ เพิ่มลงรายการ</button></div></div>`;
    }
    function addNow() {
      const l = line(); if (!l) return false;
      ta.value = (ta.value.trim() ? ta.value.replace(/\s+$/, '') + '\n' : '') + l;
      Object.assign(st, fresh()); if (st.mode === 'lay') st.qty = pax; return true;
    }
    bg._kpFlush = () => { addNow(); return {}; };
    bg.addEventListener('click', e => {
      const t = e.target.closest('[data-bp],[data-bl],[data-bc],[data-bi],[data-bx],[data-badd]'); if (!t || !box.parentNode.contains(t)) return;
      if (t.dataset.bp) { st.mode = st.mode === t.dataset.bp ? '' : t.dataset.bp; Object.assign(st, fresh()); if (st.mode === 'lay') st.qty = pax; }
      if (t.dataset.bl != null) st.lay = st.lay === t.dataset.bl ? '' : t.dataset.bl;
      if (t.dataset.bc != null) st.cat = st.cat === t.dataset.bc ? '' : t.dataset.bc;
      if (t.dataset.bi != null) { if (st.item === t.dataset.bi) st.item = ''; else { st.item = t.dataset.bi; st.unit = t.dataset.u || 'ตัว'; if (/ทุกที่นั่ง/.test(st.item)) st.qty = ''; } }
      if (t.dataset.bx != null) st.mode = '';
      if (t.dataset.badd != null) { if (!addNow()) return; App.toast('เพิ่มลงรายการแล้ว — กดบันทึกเพื่อเก็บ'); }
      draw();
    });
    const onField = e => {
      const k = e.target.dataset && e.target.dataset.k; if (!k || !box.contains(e.target)) return;
      st[k] = e.target.value;
      // never redraw from a typed box: that would replace the box being typed in, or the one just tapped
      if (e.type === 'change' && k === 'unit') { draw(); return; }
      if (k === 'item') box.querySelectorAll('[data-bi]').forEach(c => { const on = c.dataset.bi === st.item; c.classList.toggle('on-teal', on); c.setAttribute('aria-pressed', on); c.textContent = (on ? '✓ ' : '') + c.dataset.bi; });
      const pv = box.querySelector('.kp-prev'), l = line(); if (pv) { pv.hidden = !l; pv.querySelector('b').textContent = l; }
      const add = box.querySelector('[data-badd]'); if (add) add.disabled = !l;
    };
    bg.addEventListener('input', onField); bg.addEventListener('change', onField);
    draw();
  }

  /* ---------- approval ---------- */
  const fmtAt = iso => iso ? U.fmtD(iso.slice(0, 10), { year: false }) + ' ' + iso.slice(11, 16) : '';
  // who may change the room: those who may edit a function sheet (the worker allows quotation or staff rights)
  const canVenue = () => App.can('create_quote') || App.can('staff');
  function apprBanner(b) {
    const a = b.approval || {}, st = g.Approval.state(b), me = App.me();
    if (st === 'pending') {
      const mine = g.Approval.canDecide(b, me);
      return `<div class="note" style="margin-bottom:16px;display:flex;gap:12px;align-items:center;flex-wrap:wrap"><div style="flex:1;min-width:220px"><b>รออนุมัติ</b> — แก้ไขโดย ${H(a.requestedByName || '-')} ${fmtAt(a.requestedAt)}<div class="xs">${mine ? 'คุณเป็นผู้อนุมัติได้ — ตรวจการเปลี่ยนแปลงแล้วกดอนุมัติหรือตีกลับ' : 'ส่งให้แผนกได้หลังผู้มีตำแหน่งสูงกว่าอนุมัติ'}</div></div>
        <button class="btn ghost sm" data-act="beoDiff">ดูการเปลี่ยนแปลง</button>${mine ? '<button class="btn ghost sm" data-act="beoReject" style="color:var(--red)">ตีกลับ</button><button class="btn teal sm" data-act="beoApprove">อนุมัติ</button>' : ''}</div>`;
    }
    if (st === 'rejected') return `<div class="note red" style="margin-bottom:16px;display:flex;gap:12px;align-items:center;flex-wrap:wrap"><div style="flex:1;min-width:220px"><b>ถูกตีกลับ</b> โดย ${H(a.byName || '-')} ${fmtAt(a.at)}${a.comment ? ' — “' + H(a.comment) + '”' : ''}<div class="xs">แก้ไขข้อมูลแล้วระบบจะส่งขออนุมัติใหม่อัตโนมัติ</div></div><button class="btn ghost sm" data-act="beoDiff">ดูการเปลี่ยนแปลง</button></div>`;
    if (a.by && !a.imported) return `<div class="small teal" style="margin:-6px 0 12px">${ICON.check} อนุมัติแล้วโดย ${H(a.byName || '-')} ${fmtAt(a.at)}${a.comment ? ' — “' + H(a.comment) + '”' : ''}</div>`;
    return '';
  }
  function beoDiff(base, cur) {
    const rows = [], add = (t, cls) => rows.push(`<li class="${cls}">${t}</li>`);
    if (!base) return '<p class="muted">ใบฟังก์ชันใหม่ ยังไม่เคยได้รับอนุมัติ — ตรวจข้อมูลทั้งหมดในหน้านี้</p>';
    for (const [k, label] of [['confirmPax', 'ยืนยันจำนวน'], ['payment', 'การชำระเงิน'], ['note', 'หมายเหตุพิเศษ']])
      if ((base[k] || '') !== (cur[k] || '')) add(`${label}: <s>${H(base[k] || '—')}</s> → <b>${H(cur[k] || '—')}</b>`, 'chg');
    const days = new Set([...Object.keys(base.schedule || {}), ...Object.keys(cur.schedule || {})]);
    const key = r => [r.time, r.task, r.place, r.dept].join('|');
    for (const d of [...days].sort()) {
      const A = (base.schedule || {})[d] || [], B = (cur.schedule || {})[d] || [];
      const ka = new Set(A.map(key)), kb = new Set(B.map(key));
      B.filter(r => !ka.has(key(r))).forEach(r => add(`วันที่ ${d} · เพิ่ม ${H(r.time)} ${H(r.task)} (${H(dept(r.dept).short)}${r.place ? ' · ' + H(r.place) : ''})`, 'plus'));
      A.filter(r => !kb.has(key(r))).forEach(r => add(`วันที่ ${d} · ลบ ${H(r.time)} ${H(r.task)} (${H(dept(r.dept).short)})`, 'minus'));
    }
    if (JSON.stringify(base.fn || {}) !== JSON.stringify(cur.fn || {})) {
      const A = base.fn || {}, B = cur.fn || {}, keys = [...new Set([...Object.keys(A), ...Object.keys(B)])].filter(k => JSON.stringify(A[k]) !== JSON.stringify(B[k]));
      add(`รายละเอียดฟังก์ชัน · แก้ไข ${keys.length} ช่อง${B.no !== A.no ? ' (Function No. ' + H(A.no || '—') + ' → <b>' + H(B.no || '—') + '</b>)' : ''}`, 'chg');
    }
    for (const d of new Set([...Object.keys(base.plans || {}), ...Object.keys(cur.plans || {})])) {
      const A = (base.plans || {})[d], B = (cur.plans || {})[d];
      if (JSON.stringify(A || null) === JSON.stringify(B || null)) continue;
      if (!A) add(`วันที่ ${H(d)} · เพิ่มผังงาน (${App.planSeats(B)} ที่นั่ง)`, 'plus');
      else if (!B) add(`วันที่ ${H(d)} · ลบผังงาน`, 'minus');
      else add(`วันที่ ${H(d)} · แก้ไขผังงาน (ที่นั่ง <s>${App.planSeats(A)}</s> → <b>${App.planSeats(B)}</b>)`, 'chg');
    }
    for (const dp of D.DEPTS) {
      const A = (base.depts || {})[dp.id] || { items: [], owner: '' }, B = (cur.depts || {})[dp.id] || { items: [], owner: '' };
      B.items.filter(x => !A.items.includes(x)).forEach(x => add(`${H(dp.short)} · เพิ่ม “${H(x)}”`, 'plus'));
      A.items.filter(x => !B.items.includes(x)).forEach(x => add(`${H(dp.short)} · ลบ “${H(x)}”`, 'minus'));
      if ((A.owner || '') !== (B.owner || '')) add(`${H(dp.short)} · ผู้รับผิดชอบ <s>${H(A.owner || '—')}</s> → <b>${H(B.owner || '—')}</b>`, 'chg');
    }
    return rows.length ? `<ul class="diff">${rows.join('')}</ul>` : '<p class="muted">ไม่มีความแตกต่างจากฉบับที่อนุมัติล่าสุด</p>';
  }
  async function decide(b, decision, comment) {
    const me = App.me();
    if (g.API && g.API.online) {
      try { const j = await g.API.req('POST', 'beo/' + encodeURIComponent(b.id) + '/' + decision, { comment }); g.API.applyDoc(j.doc); Store.write(); }
      catch (e) { App.toast(e.message); return; }
    } else {
      const a = b.approval || {}, at = U.nowTH();
      b.approval = decision === 'approve' ? { state: 'approved', by: me.id, byName: me.name, at, comment, requestedBy: a.requestedBy, requestedByName: a.requestedByName }
        : Object.assign({}, a, { state: 'rejected', by: me.id, byName: me.name, at, comment });
      if (decision === 'approve' && me.role === 'admin') b.signoff = { by: me.id, byName: me.name, at };
      g.API.beoPrev[b.id] = JSON.stringify(b); Store.save();
    }
    App.closeModal(); App.render(); App.toast(decision === 'approve' ? 'อนุมัติแล้ว — ส่งให้แผนกได้' : 'ตีกลับแล้ว');
  }
  Object.assign(App.ACT, {
    beoDiff() {
      const b = curB(), a = b.approval || {};
      App.modal(`<h2>การเปลี่ยนแปลงที่รออนุมัติ</h2><div class="small muted" style="margin-bottom:12px">${H(b.id)} · เทียบกับฉบับที่อนุมัติล่าสุด</div>${beoDiff(a.base, g.Approval.content(b))}
        <div class="acts">${g.Approval.canDecide(b, App.me()) ? '<button class="btn ghost" data-act="beoReject" style="color:var(--red)">ตีกลับ</button><button class="btn teal" data-act="beoApprove">อนุมัติ</button>' : '<button class="btn dark" data-act="closeModal">ปิด</button>'}</div>`);
    },
    beoApprove() {
      const b = curB();
      App.modal(`<h2>อนุมัติใบฟังก์ชัน ${H(b.id)}</h2><label class="f">ความเห็น (ไม่บังคับ)</label><textarea class="input" name="c" rows="3"></textarea>
        <div class="acts"><button class="btn ghost" data-act="closeModal">ยกเลิก</button><button class="btn teal" id="ok">อนุมัติ</button></div>`, bg => bg.querySelector('#ok').onclick = () => decide(b, 'approve', App.formData(bg).c.trim()));
    },
    beoReject() {
      const b = curB();
      App.modal(`<h2>ตีกลับใบฟังก์ชัน ${H(b.id)}</h2><label class="f">เหตุผล / สิ่งที่ต้องแก้ *</label><textarea class="input" name="c" rows="3"></textarea><div class="small red" id="rjErr"></div>
        <div class="acts"><button class="btn ghost" data-act="closeModal">ยกเลิก</button><button class="btn red" id="ok">ตีกลับ</button></div>`, bg => bg.querySelector('#ok').onclick = () => {
        const c = App.formData(bg).c.trim(); if (!c) { bg.querySelector('#rjErr').textContent = 'กรุณาระบุเหตุผล'; return; } decide(b, 'reject', c);
      });
    }
  });

  /* ---------- import schedule from .xlsx / .csv ---------- */
  const DEPT_WORDS = [
    ['kitchen', /ครัว|อาหาร|f\s*&\s*b|fnb|kitchen|chef|เชฟ/i],
    ['banquet', /จัดเลี้ยง|banquet|จัดห้อง/i],
    ['av', /ช่าง|เสียง|ภาพ|\bav\b|a\/v|technic|engineer/i],
    ['front', /ส่วนหน้า|ต้อนรับ|front|reception|fo\b/i],
    ['hk', /แม่บ้าน|housekeep|\bhk\b/i],
    ['acc', /บัญชี|การเงิน|account|finance/i]
  ];
  const HEAD = { day: /^(วัน(ที่)?|day|date)$/i, time: /เวลา|time/i, task: /รายละเอียด|งาน|task|activity|กิจกรรม/i, place: /สถานที่|place|location|ห้อง|venue/i, dept: /แผนก|ฝ่าย|dept|department/i };
  function parseDept(v) {
    const t = String(v || '').trim(); if (!t) return null;
    const d = D.DEPTS.find(x => x.id === t.toLowerCase() || x.name === t || x.short === t);
    if (d) return d.id;
    const m = DEPT_WORDS.find(([, re]) => re.test(t)); return m ? m[0] : null;
  }
  function parseTime(v) {
    if (typeof v === 'number') { const f = v % 1 || (v < 1 ? v : 0); if (v >= 0 && v < 1 || f) return U.fromHm(Math.round(f * 24 * 60) / 60); if (v >= 0 && v <= 24) return U.fromHm(v); return null; }
    const t = String(v || '').trim().replace(/\s*(น\.|นาฬิกา|hrs?)$/i, '').split(/\s*[-–~]\s*/)[0];
    let m = /^(\d{1,2})[:.](\d{2})$/.exec(t) || /^(\d{2})(\d{2})$/.exec(t) || /^(\d{1,2})$/.exec(t);
    if (!m) return null;
    const h = Number(m[1]), mi = Number(m[2] || 0);
    return h <= 24 && mi < 60 ? String(h).padStart(2, '0') + ':' + String(mi).padStart(2, '0') : null;
  }
  function parseDay(v, days, fallback) {
    if (v === '' || v == null) return fallback;
    if (typeof v === 'number') {
      if (v >= 1 && v <= days.length && Number.isInteger(v)) return v;
      if (v > 20000) { // Excel date serial
        const d = new Date(Math.round(v - 25569) * 864e5), i = days.indexOf(U.iso(new Date(d.getUTCFullYear(), d.getUTCMonth(), d.getUTCDate())));
        return i >= 0 ? i + 1 : null;
      }
      return null;
    }
    const t = String(v).trim();
    let m = /^(?:วันที่|day)?\s*(\d{1,2})$/i.exec(t);
    if (m) { const n = Number(m[1]); return n >= 1 && n <= days.length ? n : null; }
    m = /^(\d{4})-(\d{1,2})-(\d{1,2})/.exec(t);
    let y, mo, d;
    if (m) { y = +m[1]; mo = +m[2]; d = +m[3]; }
    else if ((m = /^(\d{1,2})[/.-](\d{1,2})[/.-](\d{2,4})$/.exec(t))) { d = +m[1]; mo = +m[2]; y = +m[3]; if (y < 100) y += 2500; }
    else {
      m = /^(\d{1,2})\s*([ก-๙.]+)\s*(\d{2,4})?$/.exec(t);
      if (m) { const k = U.MS.findIndex(x => x.replace(/\./g, '') === m[2].replace(/\./g, '')); const kl = U.ML.indexOf(m[2]); const mi = k >= 0 ? k : kl; if (mi < 0) return null; d = +m[1]; mo = mi + 1; y = m[3] ? +m[3] : U.d(days[0]).getFullYear(); if (y < 100) y += 2500; }
      else return null;
    }
    if (y > 2400) y -= 543;
    const i = days.indexOf(U.iso(new Date(y, mo - 1, d)));
    return i >= 0 ? i + 1 : null;
  }
  function parseSchedule(rows, days, fallbackDay) {
    rows = rows.filter(r => r && r.some(c => String(c).trim() !== ''));
    let map = { day: 0, time: 1, task: 2, place: 3, dept: 4 }, start = 0;
    const hi = rows.findIndex((r, i) => i < 5 && r.some(c => HEAD.time.test(String(c))) && r.some(c => HEAD.task.test(String(c))));
    if (hi >= 0) {
      map = {}; start = hi + 1;
      rows[hi].forEach((c, i) => { const t = String(c).trim(); for (const k of ['day', 'time', 'dept', 'place', 'task']) if (map[k] == null && HEAD[k].test(t)) { map[k] = i; break; } });
    }
    return rows.slice(start).map((r, i) => {
      const get = k => map[k] == null ? '' : (r[map[k]] == null ? '' : r[map[k]]);
      const out = { line: start + i + 1, raw: r, day: parseDay(get('day'), days, fallbackDay), time: parseTime(get('time')), task: String(get('task')).trim(), place: String(get('place')).trim(), dept: parseDept(get('dept')), errs: [] };
      if (!out.task) out.errs.push('ไม่มีรายละเอียดงาน');
      if (!out.time) out.errs.push('เวลาไม่ถูกต้อง');
      if (!out.day) out.errs.push('วันไม่อยู่ในช่วงงาน');
      if (!out.dept) out.errs.push(String(get('dept')).trim() ? 'ไม่รู้จักแผนก "' + String(get('dept')).trim() + '"' : 'ไม่ได้ระบุแผนก');
      return out;
    });
  }
  function templateRows(b) {
    const q = App.beoQuote(b), days = U.daysOf(q.start, q.end);
    const rows = [['วัน', 'เวลา', 'รายละเอียดงาน', 'สถานที่', 'แผนก']];
    const cur = Object.entries(b.schedule).flatMap(([d, l]) => l.map(s => [Number(d), s.time, s.task, s.place, dept(s.dept).short]));
    if (cur.length) return rows.concat(cur.sort((a, c) => a[0] - c[0] || a[1].localeCompare(c[1])));
    const room = ((App.beoVenue(b, q).room || {}).name) || 'ห้องประชุม';
    return rows.concat([[1, '06:00', 'จัดห้อง ' + q.pax + ' ที่ + โต๊ะลงทะเบียน', room, 'จัดเลี้ยง'], [1, '07:00', 'ทดสอบเสียงและภาพ', room, 'ช่าง/AV'], [1, '10:00', 'Coffee break ' + q.pax + ' ที่', 'หน้าห้อง', 'ครัว'],
      [1, '12:00', 'อาหารกลางวัน', 'ห้องอาหาร', 'ครัว'], [1, '14:00', 'เช็กอินกรุ๊ป', 'ล็อบบี้', 'ส่วนหน้า']].concat(days.length > 1 ? [[2, '12:00', 'เช็กเอาต์กรุ๊ป', 'ล็อบบี้', 'ส่วนหน้า']] : []));
  }
  const IMPORT_HELP = `
    <ol style="margin:0 0 14px;padding-left:20px;line-height:1.8">
      <li>ดาวน์โหลดแม่แบบ (Excel หรือ CSV) — มีกำหนดการของงานนี้ใส่ไว้เป็นตัวอย่าง</li>
      <li>กรอกหรือแก้ใน Excel / Google Sheets ทีละ 1 แถวต่อ 1 รายการ แล้วบันทึกไฟล์</li>
      <li>กด “เลือกไฟล์” แล้วตรวจตัวอย่าง แถวสีแดงคือข้อมูลที่ต้องแก้ (จะไม่ถูกนำเข้า)</li>
      <li>เลือก “เพิ่มต่อจากเดิม” หรือ “แทนที่ทั้งหมด” แล้วกดนำเข้า</li>
    </ol>
    <div style="overflow-x:auto;border:1px solid var(--line);border-radius:10px;margin-bottom:8px"><table class="tbl compact" style="font-size:12.5px"><thead><tr><th>วัน</th><th>เวลา</th><th>รายละเอียดงาน</th><th>สถานที่</th><th>แผนก</th></tr></thead><tbody>
      <tr><td>1</td><td>06:00</td><td>จัดห้อง Classroom 80 ที่</td><td>Thikhampon</td><td>จัดเลี้ยง</td></tr>
      <tr><td>1</td><td>10:00</td><td>Coffee break 80 ที่</td><td>หน้าห้อง</td><td>ครัว</td></tr>
      <tr><td>2</td><td>12:00</td><td>เช็กเอาต์กรุ๊ป</td><td>ล็อบบี้</td><td>ส่วนหน้า</td></tr></tbody></table></div>
    <div class="xs muted" style="line-height:1.7"><b>วัน</b> = ลำดับวันของงาน (1, 2, …) หรือวันที่จริง เช่น 12/11/2569, 2026-11-12, 12 พ.ย. 2569 · เว้นว่าง = วันที่เปิดอยู่<br>
    <b>เวลา</b> = 06:00, 6.00 หรือ 0600 (ถ้าเป็นช่วง เช่น 10:00–10:30 จะใช้เวลาเริ่ม)<br>
    <b>แผนก</b> = ครัว, จัดเลี้ยง, ช่าง/AV, ส่วนหน้า, แม่บ้าน, บัญชี (ชื่อเต็มหรือภาษาอังกฤษก็ได้)<br>
    ลำดับคอลัมน์สลับกันได้ ถ้ามีแถวหัวตาราง · รองรับไฟล์ .xlsx และ .csv</div>`;

  App.ACT.beoImport = () => {
    if (!App.salesRole()) { App.toast('เฉพาะฝ่ายขายและผู้ดูแลระบบที่แก้กำหนดการได้'); return; }
    const b = curB(), q = App.beoQuote(b), days = U.daysOf(q.start, q.end), fallback = App.state.ui.beo.day || 1;
    let parsed = null;
    const bg = App.modal(`<h2>นำเข้ากำหนดการจากไฟล์</h2>
      <div id="impBody">${IMPORT_HELP}
        <div class="row wrap" style="margin:16px 0 12px"><button class="btn ghost sm" id="tplX">ดาวน์โหลดแม่แบบ Excel</button><button class="btn ghost sm" id="tplC">ดาวน์โหลดแม่แบบ CSV</button></div>
        <label class="btn dark block" style="cursor:pointer">เลือกไฟล์ (.xlsx / .csv)<input type="file" id="impF" accept=".xlsx,.csv,.txt,text/csv,application/vnd.openxmlformats-officedocument.spreadsheetml.sheet" class="sr"></label>
        <div id="impMsg" class="small red" style="margin-top:10px" role="alert"></div></div>
      <div class="acts" id="impActs"><button class="btn ghost" data-act="closeModal">ปิด</button></div>`);
    bg.querySelector('.modal').style.maxWidth = '760px';
    const fname = 'กำหนดการ-' + b.id;
    bg.querySelector('#tplX').onclick = () => {
      const blob = g.Sheet.writeXlsx(templateRows(b), { sheetName: 'กำหนดการ', widths: [8, 10, 46, 22, 14] });
      const a = document.createElement('a'); a.href = URL.createObjectURL(blob); a.download = fname + '.xlsx'; document.body.appendChild(a); a.click(); setTimeout(() => { URL.revokeObjectURL(a.href); a.remove(); }, 500);
    };
    bg.querySelector('#tplC').onclick = () => U.download(fname + '.csv', '﻿' + templateRows(b).map(r => r.map(c => /[",\n]/.test(String(c)) ? '"' + String(c).replace(/"/g, '""') + '"' : c).join(',')).join('\r\n') + '\r\n', 'text/csv');
    bg.querySelector('#impF').onchange = async e => {
      const f = e.target.files[0]; if (!f) return;
      const msg = bg.querySelector('#impMsg'); msg.textContent = 'กำลังอ่านไฟล์…';
      try { parsed = parseSchedule(await g.Sheet.readFile(f), days, fallback); }
      catch (err) { msg.textContent = err.message || 'อ่านไฟล์ไม่สำเร็จ'; e.target.value = ''; return; }
      if (!parsed.length) { msg.textContent = 'ไม่พบข้อมูลในไฟล์'; return; }
      const ok = parsed.filter(r => !r.errs.length), bad = parsed.length - ok.length;
      bg.querySelector('#impBody').innerHTML = `
        <div class="between" style="margin-bottom:10px;flex-wrap:wrap"><b>${U.esc(f.name)}</b><span class="small"><span class="teal b">พร้อมนำเข้า ${ok.length} รายการ</span>${bad ? ` · <span class="red b">มีปัญหา ${bad} แถว</span>` : ''}</span></div>
        <div style="max-height:46vh;overflow:auto;border:1px solid var(--line);border-radius:12px"><table class="tbl compact" style="font-size:12.5px"><thead><tr><th>แถว</th><th>วัน</th><th>เวลา</th><th>รายละเอียดงาน</th><th>สถานที่</th><th>แผนก</th></tr></thead><tbody>
        ${parsed.map(r => `<tr style="${r.errs.length ? 'background:var(--red-tint)' : ''}"><td class="muted">${r.line}</td><td>${r.day || '<span class="red">?</span>'}</td><td>${r.time || '<span class="red">?</span>'}</td>
          <td>${U.esc(r.task) || '<span class="red">—</span>'}${r.errs.length ? `<div class="xs red">${r.errs.map(U.esc).join(' · ')}</div>` : ''}</td><td>${U.esc(r.place)}</td><td>${r.dept ? tag(r.dept) : '<span class="red">?</span>'}</td></tr>`).join('')}
        </tbody></table></div>
        <div class="row wrap" style="margin-top:14px;gap:18px"><label class="row small"><input type="radio" name="mode" value="append" checked style="accent-color:var(--teal);width:18px;height:18px"> เพิ่มต่อจากกำหนดการเดิม</label>
          <label class="row small"><input type="radio" name="mode" value="replace" style="accent-color:var(--red);width:18px;height:18px"> แทนที่กำหนดการเดิมทั้งหมด</label></div>`;
      bg.querySelector('#impActs').innerHTML = `<button class="btn ghost" id="impBack">เลือกไฟล์ใหม่</button><button class="btn red" id="impGo" ${ok.length ? '' : 'disabled'}>นำเข้า ${ok.length} รายการ</button>`;
      bg.querySelector('#impBack').onclick = () => { App.closeModal(); App.ACT.beoImport(); };
      bg.querySelector('#impGo').onclick = () => {
        const mode = (bg.querySelector('input[name=mode]:checked') || {}).value;
        if (mode === 'replace') Object.keys(b.schedule).forEach(k => b.schedule[k] = []);
        for (const r of ok) (b.schedule[r.day] = b.schedule[r.day] || []).push({ time: r.time, task: r.task, place: r.place, dept: r.dept });
        Object.values(b.schedule).forEach(l => l.sort((x, y) => x.time.localeCompare(y.time)));
        Store.save(); App.closeModal(); App.render();
        App.toast(`นำเข้า ${ok.length} รายการแล้ว${bad ? ' · ข้าม ' + bad + ' แถว' : ''}`);
      };
    };
  };
  Object.assign(App.ACT, {
    beoF(el) { App.state.ui.beo.f = el.dataset.v; App.go('#/beo'); },
    beoDay(el) { App.state.ui.beo.day = Number(el.dataset.v); App.render(); },
    beoNew() {
      App.pickQuoteModal('สร้างใบฟังก์ชันจากใบเสนอราคา', id => {
        const ex = App.beoOfQ(id);
        const b = ex || App.makeBEO(Store.quote(id)); App.go('#/beo/' + encodeURIComponent(b.id));
      }, q => !!App.beoOfQ(q.id) || (q.status === 'confirmed' && !!q.bookOk)); // only quotations the admin approved and the customer confirmed
    },
    beoJoin() {
      const b = curB(); if (!b || !App.salesRole()) return;
      App.pickQuoteModal('รวมใบเสนอราคาเข้าใบฟังก์ชัน ' + b.id, id => {
        if (!App.beoJoin(b, id)) { App.toast('รวมใบนี้ไม่ได้ — ต้องเป็นลูกค้าและโรงแรมเดียวกัน ที่ยืนยันการจองและอนุมัติแล้ว'); return; }
        Store.save(); App.render(); App.toast('รวม ' + id + ' เข้าใบฟังก์ชัน ' + b.id + ' แล้ว' + (g.Approval && g.Approval.state(b) === 'pending' ? ' · รออนุมัติใหม่' : ''));
      }, q => joinable(b, q));
    },
    beoUnjoin(el) {
      const b = curB(), id = el.dataset.id; if (!b || !App.salesRole()) return;
      App.confirm('เอาใบเสนอราคา ' + id + ' ออกจากใบฟังก์ชัน ' + b.id + '? รายการที่มาจากใบนี้ในตารางงานและรายการแผนกจะถูกเอาออกด้วย', () => {
        if (!App.beoUnjoin(b, id)) return;
        Store.save(); App.render(); App.toast('เอา ' + id + ' ออกแล้ว');
      }, 'เอาออก');
    },
    beoSend() {
      const b = curB(), q = App.beoQuote(b);
      if (g.Approval.state(b) !== 'approved') { App.toast('ใบฟังก์ชันนี้ต้องได้รับอนุมัติก่อนส่งให้แผนก'); return; }
      if (b.status !== 'draft') { b.rev = (b.rev || 0) + 1; b.revNote = ''; }
      b.status = 'sent'; Object.values(b.depts).forEach(d => d.ack = false);
      Store.save(); App.render();
      App.toast('ส่งใบฟังก์ชันให้ทุกแผนกแล้ว');
      const text = `ใบฟังก์ชัน ${b.id}${b.rev ? ' (แก้ไขครั้งที่ ' + b.rev + ')' : ''}\n${q.title} · ${q.client}\n${U.fmtRange(q.start, q.end)} · ${b.confirmPax}`;
      if (navigator.share) navigator.share({ title: b.id, text, url: location.href }).catch(() => { /* cancelled */ });
    },
    beoAck(el) { const b = curB(); const d = b.depts[el.dataset.v] || (b.depts[el.dataset.v] = { items: [], owner: '', ack: false }); d.ack = !d.ack; Store.save(); App.render(); },
    beoRow(el) {
      if (!App.salesRole()) { App.toast('เฉพาะฝ่ายขายและผู้ดูแลระบบที่แก้กำหนดการได้'); return; }
      const b = curB(), ui = App.state.ui.beo, i = Number(el.dataset.i), list = b.schedule[ui.day] = b.schedule[ui.day] || [];
      const s = i >= 0 ? list[i] : { time: '08:00', task: '', place: '', dept: 'banquet' };
      App.modal(`<h2>${i >= 0 ? 'แก้ไข' : 'เพิ่ม'}กำหนดการ</h2>
        <div class="grid g2"><div><label class="f">เวลา</label><input class="input" type="time" name="time" value="${H(s.time)}"></div><div><label class="f">แผนก</label><select class="input" name="dept">${D.DEPTS.map(d => `<option value="${d.id}" ${s.dept === d.id ? 'selected' : ''}>${H(d.name)}</option>`).join('')}</select></div></div>
        <div class="field" style="margin-top:14px"><label class="f">รายละเอียดงาน</label><input class="input" name="task" value="${H(s.task)}"></div>
        <div class="field"><label class="f">สถานที่</label><input class="input" name="place" value="${H(s.place)}"></div>
        <div class="acts">${i >= 0 ? '<button class="btn ghost" id="del" style="color:var(--red);margin-right:auto">ลบ</button>' : ''}<button class="btn ghost" data-act="closeModal">ยกเลิก</button><button class="btn red" id="ok">บันทึก</button></div>`, bg => {
        bg.querySelector('#ok').onclick = () => { const f = App.formData(bg); if (!f.task) return; Object.assign(s, f); if (i < 0) list.push(s); Store.save(); App.closeModal(); App.render(); };
        const del = bg.querySelector('#del'); if (del) del.onclick = () => { list.splice(i, 1); Store.save(); App.closeModal(); App.render(); };
      });
    },
    beoDept(el) {
      const b = curB(), id = el.dataset.v, d = b.depts[id] || (b.depts[id] = { items: [], owner: '', ack: false });
      const food = id === 'kitchen', q = Store.quote(b.quoteId), pax = (q && Number(q.pax)) || '';
      const bq = id === 'banquet';
      App.modal(`<h2>${H(dept(id).name)}</h2>
        ${food ? `<div class="row wrap" style="gap:8px;margin-bottom:10px"><button type="button" class="btn ghost sm" data-kp="dish">🍽 เลือกอาหาร</button><button type="button" class="btn ghost sm" data-kp="pkg">📦 เลือกแพ็กเกจ / เมนูที่เซ็ตไว้</button></div><div id="kp"></div>` : ''}
        ${bq ? `<div class="row wrap" style="gap:8px;margin-bottom:10px"><button type="button" class="btn ghost sm" data-bp="lay">🪑 เลือกรูปแบบจัดห้อง</button><button type="button" class="btn ghost sm" data-bp="item">🧰 เลือกอุปกรณ์ / ของจัดเลี้ยง</button></div><div id="kp"></div>` : ''}
        <div class="field"><label class="f">รายการสั่งงาน (บรรทัดละ 1 รายการ)</label><textarea class="input" name="items" rows="6">${H(d.items.join('\n'))}</textarea></div>
        <div class="field"><label class="f">ผู้รับผิดชอบ</label><input class="input" name="owner" value="${H(d.owner)}"></div>
        <div class="acts"><button class="btn ghost" data-act="closeModal">ยกเลิก</button><button class="btn red" id="ok">บันทึก</button></div>`,
      bg => {
        bg.querySelector('#ok').onclick = () => {
          const picked = bg._kpFlush ? bg._kpFlush() : {};
          if (Object.keys(picked).length) b.menuPicks = Object.assign({}, b.menuPicks || {}, picked);
          const f = App.formData(bg);
          d.items = f.items.split('\n').map(s => s.trim()).filter(Boolean); d.owner = f.owner;
          // the card and its box on the function sheet are one list: drop any old copy typed on the sheet so both show the card
          const k = Object.keys(App.DEPT_BOX || {}).find(x => App.DEPT_BOX[x][0] === id);
          if (k && b.fn && b.fn[k] != null) { delete b.fn[k]; if (b.fn.rich) delete b.fn.rich[k]; }
          Store.save(); App.closeModal(); App.render();
        };
        if (food) kitchenPicker(bg, pax, q, b);
        if (bq) bqPicker(bg, pax, q);
      });
    },
    beoNote() {
      const b = curB();
      App.modal(`<h2>หมายเหตุพิเศษ</h2><textarea class="input" name="note" rows="5">${H(b.note || '')}</textarea><div class="acts"><button class="btn ghost" data-act="closeModal">ยกเลิก</button><button class="btn red" id="ok">บันทึก</button></div>`,
        bg => bg.querySelector('#ok').onclick = () => { b.note = App.formData(bg).note; Store.save(); App.closeModal(); App.render(); });
    },
    // who comes and what kind of event: pick on the function sheet; the lists themselves are shared (settings.beoTags)
    btFold(el) { const ui = App.state.ui.beo, o = ui.btOpen || (ui.btOpen = {}), k = el.dataset.k; o[k] = !o[k]; if (!o[k] && ui.btEdit === k) ui.btEdit = null; App.render(); },
    btPick(el) {
      const b = curB(); if (!b || !App.salesRole()) return;
      const t = b.tags || (b.tags = {}), l = t[el.dataset.k] || (t[el.dataset.k] = []), i = l.indexOf(el.dataset.v);
      if (i >= 0) l.splice(i, 1); else l.push(el.dataset.v);
      Store.save(); App.render();
    },
    btEdit(el) { const ui = App.state.ui.beo; ui.btEdit = ui.btEdit === el.dataset.k ? null : el.dataset.k; ui.btMsg = ''; App.render(); },
    btAdd(el) {
      const k = el.dataset.k, inp = document.getElementById('btNew-' + k), v = String(inp ? inp.value : '').trim().replace(/\s+/g, ' ').slice(0, 60), ui = App.state.ui.beo;
      if (!v) { ui.btMsg = '!กรุณากรอกชื่อ'; App.render(); return; }
      const list = btList(k); if (list.some(x => x.name === v)) { ui.btMsg = '!มีชื่อนี้อยู่แล้ว'; App.render(); return; }
      let id; do id = k[0] + Math.random().toString(36).slice(2, 8); while (list.some(x => x.id === id));
      btSave(k, list.concat({ id, name: v })); ui.btMsg = 'เพิ่ม ' + v + ' แล้ว'; App.render();
      const n = document.getElementById('btNew-' + k); if (n) n.focus();
    },
    btDel(el) {
      const k = el.dataset.k, list = btList(k), x = list.find(o => o.id === el.dataset.v); if (!x) return;
      const used = Store.db.beos.filter(b => ((b.tags || {})[k] || []).includes(x.id)).length;
      App.state.ui.beo.btMsg = 'ลบ ' + x.name + ' แล้ว' + (used ? ` (ใช้อยู่ใน ${used} ใบ — ใบเหล่านั้นจะไม่แสดงตัวเลือกนี้)` : '');
      btSave(k, list.filter(o => o !== x)); App.render();
    },
    // change the event's room and layout on this function sheet (owner, 17 Nov 2026); the quotation and its prices stay
    beoVenue() {
      const b = curB(), q = App.beoQuote(b); if (!b || !q || !canVenue()) return;
      const v = App.beoVenue(b, q), pax = Number(q.pax) || 0;
      const opt = (name, val, on, txt, sub) => `<label class="vn-opt"><input type="radio" name="${name}" value="${H(val)}" ${on ? 'checked' : ''}><span>${txt}${sub ? `<small>${sub}</small>` : ''}</span></label>`;
      const capOf = (r, l) => (r && r.cap && r.cap[l]) || [0, 0];
      const draw = (roomId, lay) => {
        const r = D.MEETING_ROOMS.find(x => x.id === roomId), [lo, hi] = capOf(r, lay);
        return `<div class="small muted" style="margin:2px 0 8px">ห้องจัดงาน</div><div class="vn-grid">${D.MEETING_ROOMS.map(x => { const c = capOf(x, lay); return opt('room', x.id, x.id === roomId, H(x.name) + (x.th && x.th !== x.name ? ` <span class="muted">${H(x.th)}</span>` : ''), c[1] ? `${c[0]}–${c[1]} คน (${H((D.LAYOUTS.find(l => l.id === lay) || {}).name || '')})` : 'จัดรูปแบบนี้ไม่ได้'); }).join('')}</div>
          <div class="small muted" style="margin:14px 0 8px">รูปแบบการจัดห้อง</div><div class="vn-grid lay">${D.LAYOUTS.map(l => opt('layout', l.id, l.id === lay, H(l.name), capOf(r, l.id)[1] ? capOf(r, l.id)[0] + '–' + capOf(r, l.id)[1] + ' คน' : '—')).join('')}</div>
          ${hi && pax > hi ? `<div class="note red" style="margin-top:12px">${pax} ท่าน เกินความจุของห้องนี้แบบ ${H((D.LAYOUTS.find(l => l.id === lay) || {}).name || '')} (${hi} คน)</div>` : !hi ? '<div class="note red" style="margin-top:12px">ห้องนี้จัดรูปแบบนี้ไม่ได้</div>' : ''}`;
      };
      App.modal(`<h2>เปลี่ยนห้องจัดงาน</h2><p class="small muted" style="margin-top:-6px">${H(b.id)} · ${pax} ท่าน — เปลี่ยนเฉพาะในใบฟังก์ชันนี้ ราคาในใบเสนอราคาไม่เปลี่ยน</p>
        <div id="vnBody">${draw(v.roomId, v.layout || 'classroom')}</div>
        <div class="acts">${b.venue ? '<button class="btn ghost" id="vnReset" style="margin-right:auto">ใช้ตามใบเสนอราคา</button>' : ''}<button class="btn ghost" data-act="closeModal">ยกเลิก</button><button class="btn red" id="ok">บันทึก</button></div>`, bg => {
        const val = n => (bg.querySelector(`input[name="${n}"]:checked`) || {}).value;
        bg.querySelector('#vnBody').addEventListener('change', () => { bg.querySelector('#vnBody').innerHTML = draw(val('room'), val('layout')); });
        bg.querySelector('#ok').onclick = () => {
          const room = val('room'), layout = val('layout'), base = App.beoVenue({}, q);
          if (room === base.roomId && layout === base.layout) delete b.venue; else b.venue = { room, layout };
          Store.save(); App.closeModal(); App.render(); App.toast('เปลี่ยนห้องจัดงานแล้ว' + (g.Approval.state(b) === 'pending' ? ' · รอผู้ดูแลระบบอนุมัติการแก้ไข' : ''));
        };
        const rs = bg.querySelector('#vnReset'); if (rs) rs.onclick = () => { delete b.venue; Store.save(); App.closeModal(); App.render(); App.toast('ใช้ห้องตามใบเสนอราคาแล้ว'); };
      });
    },
    beoEditF(el) {
      const b = curB(), f = el.dataset.f;
      App.modal(`<h2>${f === 'payment' ? 'การชำระเงิน' : 'ยืนยันจำนวน'}</h2><input class="input" name="v" value="${H(b[f])}"><div class="acts"><button class="btn ghost" data-act="closeModal">ยกเลิก</button><button class="btn red" id="ok">บันทึก</button></div>`,
        bg => bg.querySelector('#ok').onclick = () => { b[f] = App.formData(bg).v; Store.save(); App.closeModal(); App.render(); });
    }
  });

  /* =====================================================================
     CALENDAR (1k)
     ===================================================================== */
  const ST_COLOR = {
    draft: ['#E4E2DA', '#3D4542', '#8A8A82'], pending: ['#FFF1C2', '#7a5c00', '#D4A21A'], tentative: ['#FFE08A', '#6B4E00', '#E0A800'], confirmed: ['#DDF3EF', '#0B7C6F', '#0E9F8E']
  };
  // an event on the calendar opens its function sheet; a quote without one (e.g. a draft) opens the quote
  const beoOf = q => App.can('view_beo') && !App.navHidden().includes('beo') ? App.beoOfQ(q.id) : null;
  const calHref = q => { const b = beoOf(q); return b ? '#/beo/' + encodeURIComponent(b.id) : '#/quote/' + encodeURIComponent(q.id); };
  App.ACT.calOpen = el => { const q = Store.quote(el.dataset.id); if (!q) return; if (!beoOf(q)) App.toast('งานนี้ยังไม่มีใบฟังก์ชัน — เปิดใบเสนอราคาแทน'); App.go(calHref(q)); };
  /* ---------- Function forecast (owner, 15 Dec 2026): the month as the resort's own forecast sheet — each day lists its
     functions (room, times, guests, breaks / lunches) and the breakfasts the next morning; saved as PNG / PDF ---------- */
  const FC_DAYS = [['SUNDAY', '#f6b8b8'], ['MONDAY', '#f7e08a'], ['Tuesday', '#f49ad6'], ['WEDNESDAY', '#b8e0ae'], ['THURSDAY', '#f7c48c'], ['FRIDAY', '#b8d3f4'], ['SATURDAY', '#d8c5ee']];
  const PARTY = ['gala', 'cocktail', 'wedding'];
  const hm = t => String(t || '').replace(':', '.');
  // one entry per event: a function sheet that joins several quotations counts once, as the joined quotation
  function fcEvents() {
    const out = [], seen = new Set();
    for (const q of App.siteQuotes()) {
      if (!['tentative', 'confirmed'].includes(q.status) || !q.start) continue;
      const b = App.beoOfQ(q.id);
      if (b && App.beoQids(b).length > 1) { if (seen.has(b.id)) continue; seen.add(b.id); const m = App.beoQuote(b); if (m) out.push({ q: m, b }); continue; }
      out.push({ q, b });
    }
    return out.map(x => Object.assign(x, { end: x.q.end && x.q.end >= x.q.start ? x.q.end : x.q.start }));
  }
  const fcOn = (i, day) => !(i.sched || []).length || i.sched.some(s => Number(s.day) === day);
  // the line for one event on one date, e.g. "ประชุม @กินรี 08.00-17.00น. 80 ท่าน 2B1L"
  function fcLine(q, b, d) {
    const day = U.diffDays(q.start, d) + 1, items = q.items || [];
    const meet = items.filter(i => i.sec === 'meet' && D.MEETING_ROOMS.some(r => r.id === i.ref) && fcOn(i, day));
    const food = items.filter(i => i.sec === 'food' && !i.free && fcOn(i, day));
    const sched = arr => arr.flatMap(i => (i.sched || []).filter(s => Number(s.day) === day && s.start));
    const times = sched(meet).length ? sched(meet) : sched(food);
    const t0 = times.map(s => s.start).sort()[0], t1 = times.map(s => s.end || s.start).sort().slice(-1)[0];
    const cat = i => (D.FOOD.find(f => f.id === i.ref) || {}).cat;
    let B = 0, L = 0, Dn = 0;
    for (const i of food) {
      const n = (i.sched || []).filter(s => Number(s.day) === day).length || 1, st = ((i.sched || []).find(s => Number(s.day) === day) || {}).start || '';
      if (cat(i) === 'coffee') B += n; else if (PARTY.includes(cat(i)) || st >= '17:00') Dn += n; else if (cat(i) === 'lunch' || (st >= '10:30' && st < '15:00')) L += n;
    }
    const code = (B ? B + 'B' : '') + (L ? L + 'L' : '') + (Dn ? Dn + 'D' : '');
    const party = meet.some(i => ['banquet', 'cocktail'].includes(i.layout)) || food.some(i => PARTY.includes(cat(i)));
    const venue = App.beoVenue(b, q), rooms = [...new Set((meet.length ? meet.map(i => i.ref) : venue.roomId && (food.length) ? [venue.roomId] : []))].map(id => ((D.MEETING_ROOMS.find(r => r.id === id) || {}).th || '').replace(/^ห้อง/, '')).filter(Boolean);
    const tables = food.filter(i => i.tbl).reduce((a, i) => a + (Number(i.q1) || 0), 0);
    const stays = items.filter(i => i.sec === 'room' && i.ref !== 'late' && (i.ci || q.start) === d).reduce((a, i) => a + (Number(i.q1) || 0), 0);
    if (!meet.length && !food.length && !stays) return '';
    const pax = Number(q.pax) || 0;
    const kind = meet.length || food.length ? (party ? 'งานเลี้ยง' : meet.length ? 'ประชุม' : 'จัดเลี้ยง') : 'ห้องพักกรุ๊ป';
    const parts = [kind + (rooms.length ? ' @' + rooms.join(', ') : '')];
    if (t0) parts.push(hm(t0) + (t1 && t1 !== t0 ? '-' + hm(t1) : '') + 'น.');
    if (meet.length || food.length) parts.push(pax + ' ท่าน' + (code ? ' ' + code : ''));
    if (tables) parts.push('ลงโต๊ะ ' + tables + ' โต๊ะ');
    let txt = parts.join(' ');
    if (stays) txt += (meet.length || food.length ? ' + ' : ' ') + 'ห้องพัก ' + stays + ' ห้อง';
    return txt;
  }
  // breakfasts on a morning: the group rooms that stayed the night before, 2 guests a room (typed numbers win)
  function fcBkfAuto(evs, d) {
    let n = 0;
    for (const { q } of evs) for (const i of q.items || []) {
      if (i.sec !== 'room' || i.ref === 'late') continue;
      const ci = i.ci || q.start, nights = Math.max(1, Number(i.q2) || 1);
      if (d > ci && d <= U.addDays(ci, nights)) n += (Number(i.q1) || 0) * 2;
    }
    return n;
  }
  const fcBkfSet = () => (((Store.db.settings || {}).bkf || {})[App.site() || 'resort']) || {};
  const fcCanEdit = () => App.salesRole() || App.can('edit_prices') || App.can('staff');
  function fcView(ui) {
    const [y, m] = ui.ym.split('-').map(Number), t = U.today(), evs = fcEvents(), set = fcBkfSet(), edit = ui.fcEdit && fcCanEdit();
    const first = new Date(y, m - 1, 1), start = U.addDays(U.iso(first), -first.getDay()), last = U.addDays(U.iso(new Date(y, m, 1)), -1);
    const weeks = []; for (let w = start; w <= last; w = U.addDays(w, 7)) weeks.push(w);
    const prop = App.prop(App.site() || 'resort');
    const site = App.site() === 'boutique' ? 'บูติก' : App.site() === 'maneein' ? 'มณีอินทร์' : 'รีสอร์ท';
    const head = () => `<tr class="fc-dh">${FC_DAYS.map(([n, c]) => `<th style="--dc:${c}">${n}</th>`).join('')}</tr>`;
    const body = weeks.map(w => {
      const ds = [0, 1, 2, 3, 4, 5, 6].map(i => U.addDays(w, i));
      const cls = d => d.slice(0, 7) !== ui.ym ? 'out' : d < t ? 'past' : '';
      return head() + `<tr class="fc-num">${ds.map(d => `<td class="${cls(d)}">${d.slice(0, 7) === ui.ym ? U.d(d).getDate() : ''}</td>`).join('')}</tr>
        <tr class="fc-ev">${ds.map(d => { if (d.slice(0, 7) !== ui.ym) return '<td class="out"></td>';
          const lines = evs.filter(x => d >= x.q.start && d <= x.end).map(x => ({ x, txt: fcLine(x.q, x.b, d) })).filter(l => l.txt);
          return `<td class="${cls(d)}">${lines.map(({ x, txt }) => `<a class="fc-l ${x.q.status}" href="${x.b ? '#/beo/' + encodeURIComponent(x.b.id) : '#/quote/' + encodeURIComponent(x.q.id)}" title="${H(x.q.client + ' · ' + x.q.title)}">${H(txt)}${x.q.status === 'tentative' ? ' <i>(จองชั่วคราว)</i>' : ''}<span class="fc-c">${H(x.q.client)}</span></a>`).join('')}</td>`; }).join('')}</tr>
        <tr class="fc-bk">${ds.map(d => { if (d.slice(0, 7) !== ui.ym) return '<td class="out"></td>';
          const typed = set[d], auto = fcBkfAuto(evs, d), n = typed != null && typed !== '' ? Number(typed) : auto;
          return `<td class="${cls(d)}">${edit ? `อาหารเช้า <input class="fc-in" inputmode="numeric" value="${typed != null ? H(String(typed)) : ''}" placeholder="${auto}" data-change="fcBkf" data-d="${d}" aria-label="อาหารเช้า ${d}"> คน` : `อาหารเช้า ${U.n(n)} คน${typed != null && typed !== '' ? '<span class="fc-typed no-print" title="พิมพ์เอง (ระบบคำนวณได้ ' + auto + ')">✎</span>' : ''}`}</td>`; }).join('')}</tr>`;
    }).join('');
    return `<div class="fc-bar no-print">
        <span class="small muted">งานที่ยืนยันแล้ว <b class="fc-key confirmed">สีเขียว</b> · จองชั่วคราว <b class="fc-key tentative">สีส้ม</b> (ไฟล์ที่บันทึกใช้สีแบบฟอร์ม Function forecast) · อาหารเช้า = ห้องพักกรุ๊ปที่พักคืนก่อนหน้า × 2 ท่าน (พิมพ์แก้ได้)</span>
        <div class="row wrap" style="gap:8px">${fcCanEdit() ? `<button class="btn ghost sm" data-act="fcBkEdit">${edit ? 'เสร็จ' : 'แก้ตัวเลขอาหารเช้า'}</button>` : ''}<button class="btn ghost sm" data-act="fcSave" data-k="png">บันทึก PNG</button><button class="btn red sm" data-act="fcSave" data-k="pdf">บันทึก PDF</button></div></div>
      <div class="fc-wrap"><div class="fc-paper" id="fcPaper">
        <table class="fc-t"><thead><tr><th colspan="7" class="fc-title">Function forecast + จำนวนอาหารเช้า @${H(site)}<br>เดือน ${U.ML[m - 1]} ${U.be(y)}</th></tr>
        <tr><th colspan="7" class="fc-upd">updated : ${U.fmtD(t, { long: true })}</th></tr></thead><tbody>${body}</tbody></table>
        <div class="fc-foot">${H(prop.name)}</div></div></div>`;
  }
  App.V.cal = {
    title: 'ปฏิทิน',
    render() {
      const t = U.today();
      const ui = App.state.ui.cal || (App.state.ui.cal = { ym: t.slice(0, 7), view: 'month', area: 'all', sel: t });
      const [y, m] = ui.ym.split('-').map(Number);
      const first = new Date(y, m - 1, 1), startD = U.addDays(U.iso(first), -first.getDay());
      // drafts, tentative and confirmed quotes with a date show (sent and cancelled ones don't); a missing end date counts as a one-day event
      const qs = App.siteQuotes().filter(q => q.status !== 'cancelled' && q.status !== 'pending' && q.start && (ui.area === 'all' || q.room === ui.area || (q.items || []).some(i => i.ref === ui.area))).map(q => q.end && q.end >= q.start ? q : Object.assign({}, q, { end: q.start }));
      const inMonth = qs.filter(q => q.start.slice(0, 7) === ui.ym || q.end.slice(0, 7) === ui.ym);
      const stat = s => { const l = inMonth.filter(q => q.status === s); return [l.length, l.reduce((a, q) => a + App.calc(q).net, 0)]; };
      const evOn = d => qs.filter(q => d >= q.start && d <= q.end);
      const evBtn = q => { const c = ST_COLOR[q.status] || ST_COLOR.draft; return `<button class="e" style="background:${c[0]};color:${c[1]}" data-act="calOpen" data-id="${H(q.id)}" title="${H(q.client + ' · ' + q.title)}">${H(q.title.length > 14 ? q.client.replace(/^(บจก\.|บมจ\.|คุณ)\s*/, '') + ' ' + q.title.split(' ')[0] : q.title)} · ${H(((D.MEETING_ROOMS.find(r => r.id === q.room) || {}).name) || '')}</button>`; };
      const areas = [['all', 'ทั้งหมด']].concat(D.MEETING_ROOMS.map(r => [r.id, r.id === 'pool' ? 'สระว่ายน้ำ' : r.name]));
      let main = '';
      if (ui.view === 'month') {
        const cells = [];
        for (let i = 0; i < 42; i++) {
          const d = U.addDays(startD, i); if (i >= 35 && d.slice(0, 7) !== ui.ym) break;
          const ev = evOn(d);
          cells.push(`<div class="d ${d.slice(0, 7) !== ui.ym ? 'out' : ''} ${d === ui.sel ? 'sel' : ''} ${d === t ? 'today' : ''}" data-act="calSel" data-v="${d}"><span class="dn">${U.d(d).getDate()}</span>${ev.slice(0, 3).map(evBtn).join('')}${ev.length > 3 ? `<div class="xs muted" style="margin-top:3px">+${ev.length - 3} งาน</div>` : ''}</div>`);
        }
        main = `<div class="cal">${U.DS.map(d => `<div class="dh">${d}</div>`).join('')}${cells.join('')}</div>`;
      } else if (ui.view === 'week') {
        const ws = U.addDays(ui.sel, -U.d(ui.sel).getDay());
        main = `<div style="padding:8px 0">${[0, 1, 2, 3, 4, 5, 6].map(i => { const d = U.addDays(ws, i), ev = evOn(d); return `<div class="row" style="padding:12px 20px;border-bottom:1px solid var(--line);align-items:flex-start;${d === ui.sel ? 'background:var(--red-tint)' : ''}"><div style="width:90px;flex:none"><b>${U.DS[i]} ${U.d(d).getDate()}</b><div class="xs muted">${U.MS[U.d(d).getMonth()]}</div></div><div style="flex:1;display:grid;gap:6px">${ev.map(q => `<button class="pick" data-act="calOpen" data-id="${H(q.id)}" style="padding:8px 12px"><span><b style="font-weight:500">${H(q.client)}</b> · ${H(q.title)}<br><span class="small muted">${H(((D.MEETING_ROOMS.find(r => r.id === q.room) || {}).name) || '')} · ${q.pax} ท่าน</span></span>${App.statusBadge(q)}</button>`).join('') || '<span class="small muted">—</span>'}</div></div>`; }).join('')}</div>`;
      } else if (ui.view === 'fc') {
        main = fcView(ui);
      } else {
        main = `<div class="grid g3" style="padding:16px;align-items:start">${['draft', 'tentative', 'confirmed'].map(s => { const l = qs.filter(q => q.status === s && q.end >= t).sort((a, b) => a.start.localeCompare(b.start)); return `<div><div class="between" style="margin-bottom:10px"><b>${D.STATUS[s]}</b><span class="small muted">${l.length} · ${U.short(l.reduce((a, q) => a + App.calc(q).net, 0))}</span></div>${l.map(q => `<button class="pick" style="display:block;border-left:4px solid ${ST_COLOR[s][2]}" data-act="calOpen" data-id="${H(q.id)}"><b style="font-weight:500">${H(q.client)}</b><div class="small muted">${H(q.title)} · ${U.fmtRange(q.start, q.end, { year: false })}</div><div class="small b num">฿${U.n(Math.round(App.calc(q).net))}</div></button>`).join('') || '<div class="small muted">—</div>'}</div>`; }).join('')}</div>`;
      }
      const selEv = evOn(ui.sel);
      return `<div class="split left side260">
  <aside>
    <h1 style="margin-bottom:16px">ปฏิทินการจอง</h1>
    ${['draft', 'tentative', 'confirmed'].map(s => { const [n, v] = stat(s); return `<div class="stat-row"><span class="sq" style="border-color:${ST_COLOR[s][2]};background:${ST_COLOR[s][0]}"></span><span style="flex:1">${D.STATUS[s]}</span><b style="font:600 18px var(--fh);width:36px;text-align:center">${n}</b><span class="xs muted" style="width:44px;text-align:right">${U.short(v)}</span></div>`; }).join('')}
    <div class="small muted" style="margin:18px 0 8px">พื้นที่</div>
    <div class="row wrap" style="gap:6px">${areas.map(([k, l]) => `<button class="chip ${ui.area === k ? 'on' : ''}" data-act="calArea" data-v="${k}">${H(l)}</button>`).join('')}</div>
    ${selEv.length ? `<div class="card pad" style="margin-top:14px"><b>${U.fmtD(ui.sel, { dow: true })}</b>${selEv.map(q => `<a class="row" style="padding:8px 0;color:inherit;border-top:1px solid var(--line);margin-top:8px" href="${calHref(q)}"><i class="dot" style="background:${(ST_COLOR[q.status] || ST_COLOR.draft)[2]}"></i><span class="small" style="flex:1">${H(q.client)} · ${H(q.title)}</span></a>`).join('')}</div>` : ''}
  </aside>
  <section class="card" style="overflow:hidden;min-width:0">
    <div class="between" style="padding:16px 20px;border-bottom:1px solid var(--line);flex-wrap:wrap">
      <div class="row"><button class="icon-btn" data-act="calNav" data-v="-1" aria-label="เดือนก่อนหน้า">${ICON.left}</button><h2 style="font-size:20px;min-width:170px;text-align:center">${U.ML[m - 1]} ${U.be(y)}</h2><button class="icon-btn" data-act="calNav" data-v="1" aria-label="เดือนถัดไป">${ICON.right}</button><button class="link" data-act="calToday">วันนี้</button></div>
      <div class="seg">${[['week', 'สัปดาห์'], ['month', 'เดือน'], ['fc', 'Function forecast'], ['pipe', 'ไปป์ไลน์']].map(([k, l]) => `<button class="${ui.view === k ? 'on' : ''}" data-act="calView" data-v="${k}">${l}</button>`).join('')}</div>
    </div>
    ${main}
  </section></div>`;
    }
  };
  Object.assign(App.ACT, {
    calNav(el) { const ui = App.state.ui.cal; const [y, m] = ui.ym.split('-').map(Number); const d = new Date(y, m - 1 + Number(el.dataset.v), 1); ui.ym = U.iso(d).slice(0, 7); ui.sel = ui.ym + '-01'; App.render(); },
    calToday() { const ui = App.state.ui.cal; ui.sel = U.today(); ui.ym = ui.sel.slice(0, 7); App.render(); },
    calView(el) { App.state.ui.cal.view = el.dataset.v; App.render(); },
    fcBkEdit() { const ui = App.state.ui.cal; ui.fcEdit = !ui.fcEdit; App.render(); },
    async fcSave(el) {
      const p = document.getElementById('fcPaper'); if (!p || !App.savePaper) return;
      App.toast('กำลังสร้างไฟล์…');
      // the file carries the forecast sheet's own colours; the screen keeps the calm ones
      p.classList.add('fc-file');
      try { await App.savePaper(el.dataset.k, p, 'function-forecast-' + App.state.ui.cal.ym + '-' + (App.site() || 'resort'), { width: 1120, orient: 'landscape', cuts: 'tr.fc-bk' }); }
      catch (e) { App.toast('บันทึกไฟล์ไม่สำเร็จ: ' + e.message); }
      finally { p.classList.remove('fc-file'); }
    },
    calArea(el) { App.state.ui.cal.area = el.dataset.v; App.render(); },
    calSel(el, e) { if (e.target.closest('.e')) return; const ui = App.state.ui.cal; ui.sel = el.dataset.v; if (ui.sel.slice(0, 7) !== ui.ym) ui.ym = ui.sel.slice(0, 7); App.render(); }
  });

  /* =====================================================================
     STAFF SHIFTS (1l)
     ===================================================================== */
  const PENCIL = '<svg width="15" height="15" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2" stroke-linecap="round" stroke-linejoin="round" aria-hidden="true"><path d="M12 20h9"/><path d="M16.5 3.5a2.1 2.1 0 0 1 3 3L7 19l-4 1 1-4Z"/></svg>';
  const TRASH = '<svg width="15" height="15" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2" stroke-linecap="round" stroke-linejoin="round" aria-hidden="true"><path d="M3 6h18"/><path d="M8 6V4h8v2"/><path d="M19 6l-1 14H6L5 6"/><path d="M10 11v6M14 11v6"/></svg>';
  const EMP = id => Store.db.employees.find(e => e.id === id);
  // staffing rules: { dept: [{ upTo: 50, n: 1 }, …, { upTo: null, n: 4 }] } — n people per shift by guests per event;
  // housekeeping (hk) counts guest rooms instead, and the banquet has a second table for parties ('banquet:party')
  // the owner's manpower plan (แผนงานกรอบ อัตรากำลังคน, 17 Nov 2026): ห้องอาหาร → kitchen/F&B, จัดเลี้ยง ประชุม / งานเลี้ยงสังสรรค์,
  // แม่บ้าน by rooms. Settings saved before it (staffRulesV < 2) read with these four tables; saving the rules page stores them.
  const OWNER_RULES = {
    kitchen: [{ upTo: 30, n: 1 }, { upTo: 50, n: 2 }, { upTo: 100, n: 3 }, { upTo: 150, n: 4 }, { upTo: null, n: 5 }],
    banquet: [{ upTo: 50, n: 1 }, { upTo: 100, n: 2 }, { upTo: 150, n: 3 }, { upTo: null, n: 4 }],
    'banquet:party': [{ upTo: 50, n: 2 }, { upTo: 100, n: 3 }, { upTo: 150, n: 4 }, { upTo: null, n: 5 }],
    hk: [{ upTo: 16, n: 1 }, { upTo: 36, n: 2 }, { upTo: 53, n: 3 }, { upTo: 70, n: 4 }, { upTo: null, n: 5 }]
  };
  const RULES_V = 2;
  const staffRules = () => {
    const st = Store.db.settings || {}, r = st.staffRules;
    return r && st.staffRulesV === RULES_V ? r : Object.assign({}, r || {}, JSON.parse(JSON.stringify(OWNER_RULES)));
  };
  const BY_ROOMS = dp => dp === 'hk';
  const PARTY_CATS = ['gala', 'cocktail', 'wedding'];
  // guest rooms in the quotation (the organiser's free rooms too; not the late check-out line)
  const roomsOf = q => (q.items || []).filter(i => i.sec === 'room' && i.ref !== 'late').reduce((a, i) => a + (Number(i.q1) || 0), 0);
  // a party day: a gala / cocktail / wedding menu served that day
  const partyDay = (q, idx) => (q.items || []).some(i => i.sec === 'food' && PARTY_CATS.includes((D.FOOD.find(f => f.id === i.ref) || {}).cat) && (!(i.sched || []).length || i.sched.some(x => x.day === idx)));
  const tierN = (tiers, v) => { const t = tiers.find(x => x.upTo == null || v <= x.upTo) || tiers[tiers.length - 1]; return Math.max(0, Number(t.n) || 0); };
  // people per shift for a department on day idx of the event (1, 2, …); null = no rule for it
  const ruleNeed = (dp, q, idx) => {
    const R = staffRules(), tiers = R[dp]; if (!tiers || !tiers.length) return null;
    if (BY_ROOMS(dp)) return tierN(tiers, roomsOf(q));
    const party = dp === 'banquet' && partyDay(q, idx) && (R['banquet:party'] || []).length;
    return tierN(party ? R['banquet:party'] : tiers, Number(q.pax) || 0);
  };
  // only the departments with rules switched on get shifts, each sized by its rule; the others are added by hand
  function genPlan(q) {
    const plan = genPlanBase(q);
    Object.keys(plan.days).sort().forEach((d, i) => { const day = plan.days[d];
      for (const [dp, shifts] of Object.entries(day)) { const n = ruleNeed(dp, q, i + 1); if (!n) delete day[dp]; else shifts.forEach(s => { s.need = n; }); } });
    return plan;
  }
  /* ---- automatic staffing (owner, 17 Nov 2026): fill each shift up to what it needs with that department's people of
     the event's own property — not anyone off that day in the work roster (DAY OFF · EXTRA · VC · WOP · CDO), already on a
     shift that day (this event or another), or over 48 h a week; the fewest hours first. People already chosen stay. ---- */
  const OFF = c => ['OFF', 'EX', 'VC', 'WOP'].includes(c) || /^CDO/.test(c || '');
  const rosterKey = iso => { const d = U.d(iso); let y = d.getFullYear(), m = d.getMonth() + 1; if (d.getDate() >= 26) { m++; if (m > 12) { m = 1; y++; } } return y + '-' + String(m).padStart(2, '0'); };
  const rosterCode = (site, dp, id, date) => {
    const r = (Store.db.rosters || []).find(x => x.id === site + ':' + dp + ':' + rosterKey(date)), row = r && (r.rows || []).find(x => x.emp === id);
    return (row && row.cells && row.cells[date]) || '';
  };
  const shiftH = s => Math.max(0, U.hm(s.end) - U.hm(s.start));
  const onDay = (date, id, except) => Object.values(Store.db.staff || {}).some(p => p && p.days && Object.values(p.days[date] || {}).flat().some(x => x !== except && x.staff.includes(id)));
  const planHours = (plan, id) => Object.values(plan.days).flatMap(d => Object.values(d).flat()).filter(x => x.staff.includes(id)).reduce((a, x) => a + shiftH(x), 0);
  // who could take shift s of department dp on date (best first)
  function pickFor(q, plan, date, dp, s) {
    const site = App.siteOfQ(q), load = e => (Number(e.hours) || 0) + otHours(e.id, plan) + planHours(plan, e.id);
    return Store.db.employees.filter(e => e.dept === dp && siteOf(e) === site && !s.staff.includes(e.id) && !onDay(date, e.id, s)
      && !OFF(rosterCode(site, dp, e.id, date)) && load(e) + shiftH(s) <= 48)
      .sort((a, b) => load(a) - load(b) || String(a.name).localeCompare(String(b.name), 'th'));
  }
  function autoFill(q, plan) {
    let added = 0, short = 0;
    for (const date of Object.keys(plan.days).sort()) for (const [dp, shifts] of Object.entries(plan.days[date])) for (const s of shifts) {
      while (s.staff.length < s.need) { const p = pickFor(q, plan, date, dp, s)[0]; if (!p) break; s.staff.push(p.id); added++; }
      short += Math.max(0, s.need - s.staff.length);
    }
    return { added, short };
  }
  const autoResult = (r, q) => App.modal(`<h2>${r.added ? 'จัดพนักงานแล้ว' : 'ไม่มีพนักงานที่จัดได้'}</h2>
    <p>${r.added ? `ลงรอบให้ ${r.added} คน` : 'ไม่มีพนักงานของแผนกนั้นที่ว่างในวันงาน'} · เฉพาะพนักงานของ${H(siteName(App.siteOfQ(q)))}</p>
    ${r.short ? `<div class="note red">ยังขาด ${r.short} คน — กดที่รอบสีแดงเพื่อเลือกเพิ่ม หรือ “+ ขอกำลังพล”</div>` : '<div class="note" style="background:var(--teal-soft);color:var(--teal-d)">ครบทุกรอบแล้ว</div>'}
    <div class="acts"><button class="btn dark" data-act="closeModal">ตกลง</button></div>`);
  const ruleDepts = () => D.DEPTS.filter(d => { const t = staffRules()[d.id]; return t && t.length; });
  function genPlanBase(q) {
    const days = {}, pax = q.pax;
    const need = { kitchen: Math.max(2, Math.ceil(pax / 10)), banquet: Math.max(2, Math.ceil(pax / 12)), av: q.items.some(i => i.ref === 'svc:av') ? 2 : 1, front: q.items.some(i => i.sec === 'room') ? 4 : 2, hk: q.items.some(i => i.sec === 'room') ? Math.max(2, Math.ceil(q.items.filter(i => i.sec === 'room').reduce((a, r) => a + Number(r.q1), 0) / 6)) : 2 };
    U.daysOf(q.start, q.end).forEach(d => {
      let n = 0; const sid = () => 'g' + U.uid();
      days[d] = {
        kitchen: [{ id: sid(), type: 'morning', label: 'รอบเช้า', start: '06:00', end: '14:00', need: Math.ceil(need.kitchen / 2), staff: [] }, { id: sid(), type: 'evening', label: 'รอบบ่าย', start: '14:00', end: '22:00', need: Math.floor(need.kitchen / 2), staff: [] }],
        banquet: [{ id: sid(), type: 'morning', label: 'รอบเช้า', start: '06:00', end: '14:00', need: Math.ceil(need.banquet / 2), staff: [] }, { id: sid(), type: 'evening', label: 'รอบบ่าย', start: '14:00', end: '22:00', need: Math.floor(need.banquet / 2), staff: [] }],
        av: [{ id: sid(), type: 'morning', label: 'รอบเต็มวัน', start: '07:00', end: '17:00', need: need.av, staff: [] }],
        front: [{ id: sid(), type: 'morning', label: 'รอบเช้า', start: '06:00', end: '14:00', need: Math.ceil(need.front / 2), staff: [] }, { id: sid(), type: 'evening', label: 'รอบบ่าย', start: '14:00', end: '22:00', need: Math.floor(need.front / 2), staff: [] }],
        hk: [{ id: sid(), type: 'morning', label: 'รอบกลางวัน', start: '08:00', end: '16:00', need: need.hk, staff: [] }]
      }; n++;
    });
    return { days, ot: [] };
  }
  const REQUEST_STAFF_URL = 'https://lin.ee/q04WgSh'; // LINE contact for requesting extra manpower
  const otHours = (empId, plan) => (plan ? plan.ot : []).filter(o => o.status !== 'rejected' && o.staff.includes(empId)).reduce((a, o) => a + o.hours, 0);

  App.V.staff = {
    title: 'พนักงาน',
    render(p) {
      const tab = App.state.ui.staffTab || 'shifts';
      const tabs = `<div class="seg white no-print" style="margin-bottom:18px" role="tablist"><button role="tab" class="${tab === 'shifts' ? 'on' : ''}" data-act="stTab" data-v="shifts">รอบพนักงาน</button><button role="tab" class="${tab === 'emps' ? 'on' : ''}" data-act="stTab" data-v="emps">พนักงานทั้งหมด</button><button role="tab" class="${tab === 'rules' ? 'on' : ''}" data-act="stTab" data-v="rules">เงื่อนไขจำนวนพนักงาน</button><button role="tab" class="${tab === 'roster' ? 'on' : ''}" data-act="stTab" data-v="roster">ตารางการทำงาน</button></div>`;
      return tabs + (tab === 'emps' ? App.V.staff.renderEmps() : tab === 'roster' && App.V.staff.renderRoster ? App.V.staff.renderRoster() : tab === 'rules' ? App.V.staff.renderRules() : App.V.staff.renderShifts(p));
    },
    /* ---- staffing rules: people needed per shift by guest count ---- */
    renderRules() {
      const canEdit = App.can('staff'), ui = App.state.ui;
      if (!ui.rulesDraft) ui.rulesDraft = JSON.parse(JSON.stringify(staffRules()));
      const R = ui.rulesDraft, dis = canEdit ? '' : 'disabled';
      // one table of tiers for a rule key ('banquet', 'banquet:party', …); housekeeping counts rooms, the others guests
      const table = (key, title) => {
        const tiers = R[key], rooms = BY_ROOMS(key), unit = rooms ? 'ห้อง' : 'คน';
        return `${title ? `<div class="small b" style="margin-top:12px">${H(title)}</div>` : ''}
          <table class="tbl" style="margin-top:8px"><thead><tr><th>${rooms ? 'จำนวนห้องพักของงาน' : 'จำนวนลูกค้าต่องาน'}</th><th class="r">พนักงานต่อรอบ</th>${canEdit ? '<th></th>' : ''}</tr></thead><tbody>
          ${tiers.map((t, i) => { const from = i ? (Number(tiers[i - 1].upTo) || 0) + 1 : 1, last = i === tiers.length - 1; return `<tr>
            <td><div class="row" style="gap:6px;flex-wrap:nowrap">${last ? `<span>${from} ${unit}ขึ้นไป</span>` : `<span style="white-space:nowrap">${from} –</span><input class="input" style="width:76px;height:36px" type="number" min="${from}" value="${t.upTo}" data-change="ruleUp" data-d="${key}" data-i="${i}" ${dis} aria-label="ถึงจำนวน${unit}"><span>${unit}</span>`}</div></td>
            <td class="r"><span class="row" style="gap:6px;flex-wrap:nowrap;justify-content:flex-end"><input class="input" style="width:70px;height:36px" type="number" min="0" value="${t.n}" data-change="ruleN" data-d="${key}" data-i="${i}" ${dis} aria-label="จำนวนพนักงาน"><span>คน</span></span></td>
            ${canEdit ? `<td class="r">${tiers.length > 1 ? `<button class="icon-btn us-edit emp-del" data-act="ruleDel" data-d="${key}" data-i="${i}" title="ลบช่วงนี้" aria-label="ลบช่วงนี้">${TRASH}</button>` : ''}</td>` : ''}</tr>`; }).join('')}
          </tbody></table>${canEdit ? `<button class="link" style="margin-top:8px" data-act="ruleAdd" data-d="${key}">+ เพิ่มช่วงจำนวน${rooms ? 'ห้องพัก' : 'ลูกค้า'}</button>` : ''}`;
      };
      const card = dp => {
        const tiers = R[dp.id];
        const body = !tiers ? '<p class="small muted" style="margin:6px 0 0">ไม่จัดรอบให้แผนกนี้ตอนสร้างแผน — เปิด “ใช้เงื่อนไข” เพื่อให้สร้างรอบตามจำนวนลูกค้า หรือเพิ่มรอบเองภายหลัง</p>'
          : dp.id === 'banquet' ? table('banquet', 'งานประชุม (เบรก / เบรกและอาหารกลางวัน)') + (R['banquet:party'] ? table('banquet:party', 'งานเลี้ยงสังสรรค์ (ดื่มสังสรรค์พร้อมทานอาหาร) — วันที่มี Gala dinner · Cocktail · งานแต่งงาน') : '')
          : (BY_ROOMS(dp.id) ? '<div class="xs muted" style="margin-top:6px">คิดจากจำนวนห้องพักในใบเสนอราคา (เฉลี่ย 16 ห้องต่อคนต่อวัน)</div>' : '') + table(dp.id);
        return `<section class="card pad"><div class="between"><div class="row" style="gap:8px"><i class="dot" style="background:${dp.color};border-radius:3px"></i><h3>${H(dp.name)}</h3></div>
          <label class="row small" style="gap:8px;cursor:pointer">ใช้เงื่อนไข${App.sw('ใช้เงื่อนไขของ ' + dp.short, !!tiers, `data-change="ruleOn" data-d="${dp.id}" ${dis}`)}</label></div>${body}</section>`;
      };
      return `
<div class="page-hd"><div><h1>เงื่อนไขจำนวนพนักงาน</h1><div class="small muted">จำนวนพนักงานที่ต้องใช้ในแต่ละรอบ ตามจำนวนลูกค้าต่องาน — ใช้ตอนกด “สร้างแผนจากใบเสนอราคา” หรือ “ใช้เงื่อนไขกับแผนนี้”</div></div>
  ${canEdit ? '<div class="row wrap"><button class="btn ghost" data-act="ruleReset">ยกเลิกการแก้ไข</button><button class="btn red" data-act="ruleSave">บันทึกเงื่อนไข</button></div>' : ''}</div>
<div class="grid g2">${D.DEPTS.filter(d => d.id !== 'acc').map(card).join('')}</div>
${canEdit ? '' : '<div class="note" style="margin-top:14px">คุณดูเงื่อนไขได้อย่างเดียว — การแก้ไขต้องใช้สิทธิ์ “จัดรอบพนักงาน / อนุมัติต่อรอบ”</div>'}`;
    },
    /* ---- employee directory: add / edit / delete per department ---- */
    renderEmps() {
      const db = Store.db, canEdit = App.can('staff');
      const ui = App.state.ui.emps || (App.state.ui.emps = { q: '', dept: 'all', page: 1 });
      if (!ui.site || (ui.site !== 'all' && !sites().some(x => x.id === ui.site))) ui.site = SITES_DEFAULT[0].id;
      const atSite = db.employees.filter(e => ui.site === 'all' || siteOf(e) === ui.site), sCnt = id => db.employees.filter(e => siteOf(e) === id).length;
      const list = atSite.filter(e => (ui.dept === 'all' || e.dept === ui.dept) && (!ui.q || (e.name + ' ' + (e.role || '') + ' ' + (e.phone || '')).toLowerCase().includes(ui.q.toLowerCase())))
        .sort((a, b) => D.DEPTS.findIndex(d => d.id === a.dept) - D.DEPTS.findIndex(d => d.id === b.dept) || a.name.localeCompare(b.name, 'th'));
      const per = 15, pages = Math.max(1, Math.ceil(list.length / per)); ui.page = Math.min(ui.page, pages);
      const rows = list.slice((ui.page - 1) * per, ui.page * per);
      const cnt = d => atSite.filter(e => d === 'all' || e.dept === d).length;
      return `
<div class="page-hd"><div><h1>พนักงานทั้งหมด</h1><div class="small muted">${ui.site === 'all' ? '' : H(siteName(ui.site)) + ' · '}${atSite.length} คน${atSite.length ? ' · ' : ''}${D.DEPTS.filter(d => cnt(d.id)).map(d => d.short + ' ' + cnt(d.id)).join(' · ')}</div></div>
  ${canEdit ? '<div class="row wrap"><button class="btn ghost" data-act="empImport">นำเข้าไฟล์รายชื่อ</button><button class="btn red" data-act="empNew">+ เพิ่มพนักงาน</button></div>' : ''}</div>
<div class="site-tabs" role="tablist" aria-label="สถานที่">${PIN}${sites().map(x => `<button role="tab" aria-selected="${ui.site === x.id}" class="${ui.site === x.id ? 'on' : ''}" data-act="empSite" data-v="${x.id}">${H(x.name)} <span class="n">${sCnt(x.id)}</span></button>`).join('')}<button role="tab" aria-selected="${ui.site === 'all'}" class="${ui.site === 'all' ? 'on' : ''}" data-act="empSite" data-v="all">ทุกสถานที่ <span class="n">${db.employees.length}</span></button></div>
<div class="row wrap" style="margin-bottom:16px">
  <input class="input" style="max-width:260px;border-radius:999px" placeholder="ค้นหาชื่อ ตำแหน่ง เบอร์โทร…" value="${H(ui.q)}" data-change="empQ" aria-label="ค้นหาพนักงาน">
  <button class="chip ${ui.dept === 'all' ? 'on' : ''}" data-act="empDept" data-v="all">ทั้งหมด <span class="n">${cnt('all')}</span></button>
  ${D.DEPTS.map(d => `<button class="chip ${ui.dept === d.id ? 'on' : ''}" data-act="empDept" data-v="${d.id}">${H(d.short)} <span class="n">${cnt(d.id)}</span></button>`).join('')}
</div>
<section class="card" style="overflow:hidden">
  <table class="tbl resp"><thead><tr><th>พนักงาน</th><th>ตำแหน่ง</th><th>แผนก</th><th>เบอร์โทร</th><th class="r">ชม.สะสม/สัปดาห์</th>${canEdit ? '<th class="r">จัดการ</th>' : ''}</tr></thead><tbody>
  ${rows.map(e => { const dp = dept(e.dept); return `<tr>
    <td><div class="row"><span class="avatar sm" style="background:${dp.bg};color:${dp.fg}">${H(U.initials(e.name))}</span><div style="min-width:0"><div style="font-weight:500">${H(e.name)}</div><div class="sub">${H(e.role || '-')} · ${H(dp.short)}${ui.site === 'all' ? ' · ' + H(siteName(siteOf(e))) : ''}</div></div></div></td>
    <td class="hide-m">${H(e.role || '-')}</td>
    <td class="hide-m"><span class="role-badge" style="background:${dp.bg};color:${dp.fg}">${H(dp.short)}</span></td>
    <td class="hide-m small">${H(e.phone || '-')}</td>
    <td class="r hide-m">${Number(e.hours) || 0} ชม.</td>
    ${canEdit ? `<td class="r"><div class="row" style="gap:6px;justify-content:flex-end;flex-wrap:nowrap"><button class="icon-btn us-edit" data-act="empEdit" data-v="${e.id}" title="แก้ไข" aria-label="แก้ไข ${H(e.name)}">${PENCIL}</button><button class="icon-btn us-edit emp-del" data-act="empDel" data-v="${e.id}" title="ลบ" aria-label="ลบ ${H(e.name)}">${TRASH}</button></div></td>` : ''}</tr>`; }).join('') || `<tr><td colspan="6"><div class="empty">${atSite.length ? 'ไม่พบพนักงาน' : 'ยังไม่มีรายชื่อพนักงานของสถานที่นี้ — กด “+ เพิ่มพนักงาน”'}</div></td></tr>`}
  </tbody></table>
  <div class="between" style="padding:14px 22px;border-top:1px solid var(--line)"><span class="small muted">แสดง ${list.length ? (ui.page - 1) * per + 1 : 0}–${Math.min(ui.page * per, list.length)} จาก ${list.length} คน</span>
    <div class="pager"><button data-act="empPage" data-v="${ui.page - 1}" ${ui.page <= 1 ? 'disabled' : ''} aria-label="ก่อนหน้า">‹</button>${Array.from({ length: pages }, (_, i) => `<button class="${ui.page === i + 1 ? 'on' : ''}" data-act="empPage" data-v="${i + 1}">${i + 1}</button>`).join('')}<button data-act="empPage" data-v="${ui.page + 1}" ${ui.page >= pages ? 'disabled' : ''} aria-label="ถัดไป">›</button></div></div>
</section>
${canEdit ? '' : '<div class="note" style="margin-top:14px">คุณดูรายชื่อได้อย่างเดียว — การเพิ่ม/แก้ไข/ลบพนักงานต้องใช้สิทธิ์ “จัดรอบพนักงาน / อนุมัติต่อรอบ”</div>'}`;
    },
    renderShifts(p) {
      const db = Store.db;
      const candidates = App.siteQuotes().filter(q => q.status !== 'cancelled' && q.status !== 'draft').sort((a, b) => a.start.localeCompare(b.start));
      const q = Store.quote(p[0]) || Store.quote(App.state.ui.staffQ) || candidates.find(x => db.staff[x.id]) || candidates[0];
      if (!q) return '<div class="empty">ยังไม่มีงานที่ต้องจัดรอบพนักงาน</div>';
      App.state.ui.staffQ = q.id;
      const plan = db.staff[q.id];
      const head = (extra) => `<div class="page-hd"><div><h1>รอบพนักงาน</h1><div class="small muted"><button class="link" data-act="stPickQ">${H(q.id)} · ${H(q.title)} · ${H(q.client)} · ${q.pax} ท่าน ▾</button></div></div>${extra || ''}</div>`;
      if (!plan) return head() + `<div class="card pad" style="text-align:center"><p class="muted">ยังไม่มีแผนรอบพนักงานสำหรับงานนี้</p>${(rd => rd.length ? `<p class="small muted" style="margin:-4px 0 14px">จัดรอบตามเงื่อนไขจำนวนพนักงาน (${U.n(q.pax)} ท่าน) · ${rd.map(d => `${H(d.short)} ${ruleNeed(d.id, q, 1)} คน/รอบ${BY_ROOMS(d.id) ? ' (' + roomsOf(q) + ' ห้อง)' : ''}`).join(' · ')}</p>` : '<p class="small muted" style="margin:-4px 0 14px">ยังไม่ได้ตั้งเงื่อนไขจำนวนพนักงานของแผนกใด — ตั้งได้ที่แท็บ “เงื่อนไขจำนวนพนักงาน”</p>')(ruleDepts())}<button class="btn red" data-act="stGen">สร้างแผนจากใบเสนอราคา</button></div>`;
      const dates = Object.keys(plan.days).sort();
      const ui = App.state.ui.staff && App.state.ui.staff.q === q.id ? App.state.ui.staff : (App.state.ui.staff = { q: q.id, date: dates[0], ot: null });
      if (!plan.days[ui.date]) ui.date = dates[0];
      const day = plan.days[ui.date], date = ui.date, dayIdx = dates.indexOf(date) + 1;
      // KPIs
      let need = 0, have = 0; const short = {};
      for (const [dp, shifts] of Object.entries(day)) for (const s of shifts) { need += s.need; have += Math.min(s.staff.length, s.need); if (s.staff.length < s.need) short[dp] = (short[dp] || 0) + s.need - s.staff.length; }
      const otToday = plan.ot.filter(o => o.date === date && o.status !== 'rejected');
      const otH = otToday.reduce((a, o) => a + o.hours * o.staff.length, 0), otN = new Set(otToday.flatMap(o => o.staff)).size;
      // timeline
      const A = 6, B = 24, pos = t => (U.hm(t) - A) / (B - A) * 100;
      const evRow = q.items.flatMap(it => (it.sched || []).filter(s => s.day === dayIdx).map(s => ({ it, s }))).filter(x => x.it.sec === 'meet' && !String(x.it.ref).startsWith('svc:') || (D.FOOD.find(f => f.id === x.it.ref) || {}).cat === 'gala');
      const lanes = D.DEPTS.filter(d => day[d.id]).map(dp => {
        const shifts = day[dp.id];
        const got = shifts.reduce((a, s) => a + s.staff.length, 0), nd = shifts.reduce((a, s) => a + s.need, 0);
        const blocks = shifts.map(s => {
          const l = pos(s.start), w = pos(s.end) - l;
          if (!s.staff.length && s.need) return `<div class="blk short" style="left:${l}%;width:${w}%" data-act="stAssign" data-dept="${dp.id}" data-s="${s.id}"><b>ขาด ${s.need} คน</b><br>ยังไม่มอบหมาย</div>`;
          if (!s.need && !s.staff.length) return '';
          const lack = s.need - s.staff.length;
          return `<div class="blk ${s.type === 'evening' ? 'evening' : 'morning'} ${lack > 0 ? 'short-edge' : ''}" style="left:${l}%;width:${w}%" data-act="stAssign" data-dept="${dp.id}" data-s="${s.id}"><b>${H(s.label)}${s.type === 'morning' && s.label === 'รอบเต็มวัน' ? ' ' + s.start + '–' + s.end : ''}</b><br>${lack > 0 ? `${s.staff.length} / ${s.need} คน · ขาด ${lack}` : s.staff.length + ' คน'}</div>`;
        }).join('');
        const ots = plan.ot.filter(o => o.date === date && o.dept === dp.id && o.status !== 'rejected').map(o => {
          const s = shifts.find(x => x.id === o.shiftId) || shifts[shifts.length - 1];
          const l = pos(s.end), w = Math.min(pos(U.fromHm(Math.min(24, U.hm(s.end) + o.hours))) - l, 100 - l);
          return `<div class="blk ot ${o.status === 'approved' ? 'ok' : ''}" style="left:${l}%;width:${w}%" data-act="stOtOpen" data-id="${o.id}"><b>+${o.hours} ชม.</b><br>${o.staff.length} คน${o.status === 'approved' ? ' ✓' : ''}</div>`;
        }).join('');
        return `<div class="lab"><div class="row" style="align-items:flex-start;gap:8px"><i class="dot" style="background:${dp.color};border-radius:3px;margin-top:6px"></i><div><b style="font-weight:600">${H(dp.name)}</b><div class="xs muted">จัดแล้ว ${got} / ${nd} คน</div></div></div></div><div class="lane">${blocks}${ots}</div>`;
      }).join('');
      // OT panel state
      let ot = ui.ot && plan.ot.find(o => o.id === ui.ot && o.date === date);
      if (!ot && ui.ot !== '__new') ot = plan.ot.find(o => o.date === date && o.status === 'draft') || null;
      const otPanel = App.V.staff.otPanel(q, plan, day, date, ot);
      // todos
      const todos = [];
      for (const [dp, shifts] of Object.entries(day)) for (const s of shifts) if (s.staff.length < s.need) {
        const free = pickFor(q, plan, date, dp, s);
        todos.push({ c: 'var(--red)', t: `${dept(dp).short} ขาด ${s.need - s.staff.length} คน · ${s.label} ${s.start}–${s.end}`, s: free.length ? `มีพนักงานว่าง ${free.length} คน — แนะนำ: ${free[0].name}` : 'ไม่มีพนักงานว่างในแผนก', a: `<button class="btn dark sm" data-act="stAssign" data-dept="${dp}" data-s="${s.id}">มอบหมาย</button>` });
      }
      for (const o of plan.ot.filter(o => o.status === 'pending')) todos.push({ c: 'var(--yellow)', t: `ต่อรอบ ${dept(o.dept).short} รออนุมัติ · ${o.staff.length} คน`, s: `${U.fmtD(o.date, { year: false })} · +${o.hours} ชม. · ${o.reason}`, a: App.can('staff') ? `<button class="btn ghost sm" data-act="stOtApprove" data-id="${o.id}">อนุมัติ</button>` : '<span class="small muted">รอผู้จัดการ</span>' });
      for (const e of Store.db.employees) { const h = e.hours + otHours(e.id, plan); if (h >= 48 && Object.values(day).flat().some(s => s.staff.includes(e.id))) todos.push({ c: 'var(--muted2)', t: `${e.name} ชั่วโมงสะสม ${h} ชม.`, s: 'ครบ 48 ชม./สัปดาห์ ควรจัดวันหยุด', a: `<button class="btn ghost sm" data-act="stOff" data-e="${e.id}">จัดวันหยุด</button>` }); }
      return head(`<div class="row wrap"><div class="seg white">${dates.map((d, i) => `<button class="${d === date ? 'on' : ''}" data-act="stDate" data-v="${d}">${U.DS[U.d(d).getDay()]} ${U.fmtD(d, { year: false })}</button>`).join('')}</div>
        ${App.can('staff') ? '<button class="btn ghost" data-act="stApplyRules">ใช้เงื่อนไขกับแผนนี้</button><button class="btn teal" data-act="stAuto">จัดคนอัตโนมัติ</button>' : ''}<button class="btn ghost" data-act="stShare">ส่งตารางให้หัวหน้าแผนก</button><button class="btn dark" data-act="stShift">+ เพิ่มรอบ</button></div>`) + `
<div class="grid g4" style="margin-bottom:16px">
  <div class="card kpi"><div class="small muted">พนักงานที่ต้องใช้</div><div class="v">${need} <small>คน</small></div><div class="small muted">${Object.keys(day).length} แผนก · วันที่ ${dayIdx} (${U.DS[U.d(date).getDay()]} ${U.fmtD(date, { year: false })})</div></div>
  <div class="card kpi"><div class="small muted">จัดรอบแล้ว</div><div class="v">${have} <small>/ ${need} คน</small></div><div class="bar"><i style="width:${need ? have / need * 100 : 0}%"></i></div><div class="small muted" style="margin-top:6px">${need ? Math.round(have / need * 100) : 0}% ของที่ต้องใช้</div></div>
  <div class="card kpi"><div class="small muted">ขาดคน</div><div class="v ${need - have ? 'red' : ''}">${need - have} <small>คน</small></div><div class="small muted">${Object.entries(short).map(([k, v]) => dept(k).short + ' ' + v).join(' · ') || 'ครบทุกแผนก'}</div></div>
  <div class="card kpi"><div class="small muted">ต่อรอบ (QT)</div><div class="v" style="color:var(--yellow-d)">${otH} <small>ชม.</small></div><div class="small muted">รวมชั่วโมงทำงานเกินกำหนดการ · ${otN} คน</div></div>
</div>
<div class="split" style="margin-bottom:16px">
  <section class="card" style="overflow:hidden;min-width:0">
    <div class="card-hd"><h2>ไทม์ไลน์รอบ · ${U.DS[U.d(date).getDay()]} ${U.fmtD(date, { year: false })}</h2><div class="row wrap xs muted" style="gap:10px"><span>▢ รอบเช้า</span><span>■ รอบบ่าย</span><span style="color:var(--yellow-d)">▢ ต่อรอบ</span><span class="red">▢ ขาดคน</span></div></div>
    <div class="st-scroll"><div class="st-tl">
      <div></div><div class="st-axis">${[6, 8, 10, 12, 14, 16, 18, 20, 22, 24].map(h => `<span style="left:${(h - A) / (B - A) * 100}%">${String(h).padStart(2, '0')}</span>`).join('')}</div>
      <div class="lab b">กำหนดการงาน</div><div class="lane">${evRow.map(({ it, s }) => `<div class="blk event ${it.sec === 'food' ? 'gala' : ''}" style="left:${pos(s.start)}%;width:${pos(s.end) - pos(s.start)}%"><b>${it.sec === 'food' ? 'งานเลี้ยง' : 'งาน' + (q.title.split(' ')[0].length < 12 ? q.title.split(' ')[0] : '')} ${s.start}–${s.end}</b></div>`).join('')}</div>
      ${lanes}
    </div></div>
  </section>
  <aside class="card pad sticky">${otPanel}</aside>
</div>
<div class="grid g2">
  <section class="card" style="overflow:hidden"><div class="card-hd"><div class="row"><h2>ต้องดำเนินการ</h2><span class="badge" style="background:var(--red);color:#fff">${todos.length}</span></div></div>
    ${todos.map(t => `<div class="todo"><i class="dot" style="background:${t.c}"></i><div style="flex:1;min-width:0"><b style="font-weight:600">${H(t.t)}</b><div class="small muted">${H(t.s)}</div></div>${t.a}</div>`).join('') || '<div class="empty small">ไม่มีงานค้าง</div>'}</section>
  <section class="card" style="overflow:hidden"><div class="card-hd"><h2>สรุปรายแผนก</h2></div>
    <table class="tbl"><thead><tr><th>แผนก</th><th>จัดแล้ว / ต้องใช้</th><th class="hide-m">ต่อรอบ</th><th class="r">สถานะ</th></tr></thead><tbody>
    ${D.DEPTS.filter(d => day[d.id]).map(dp => { const sh = day[dp.id], got = sh.reduce((a, s) => a + Math.min(s.staff.length, s.need), 0), nd = sh.reduce((a, s) => a + s.need, 0), o = otToday.filter(x => x.dept === dp.id); const lack = nd - got;
      return `<tr><td><span class="row"><i class="dot" style="background:${dp.color};border-radius:3px"></i>${H(dp.short)}</span></td><td><div class="row"><div class="bar ${lack ? 'red' : ''}" style="flex:1;min-width:60px"><i style="width:${nd ? got / nd * 100 : 100}%"></i></div><span class="small num">${got} / ${nd}</span></div></td>
        <td class="small muted hide-m">${o.length ? o.reduce((a, x) => a + x.staff.length, 0) + ' คน · ' + o.reduce((a, x) => a + x.hours * x.staff.length, 0) + ' ชม.' : '—'}</td><td class="r">${lack ? `<span class="badge st-tentative">ขาด ${lack}</span>` : '<span class="badge st-confirmed">ครบ</span>'}</td></tr>`; }).join('')}
    </tbody></table></section>
</div>`;
    },
    otPanel(q, plan, day, date, ot) {
      const shifts = Object.entries(day).flatMap(([dp, l]) => l.filter(s => s.staff.length).map(s => ({ dp, s })));
      if (!shifts.length) return '<h2>ต่อรอบ</h2><div class="small muted" style="margin-top:8px">ยังไม่มีรอบที่มอบหมายพนักงาน</div>';
      const d = App.state.ui.staffOtDraft && App.state.ui.staffOtDraft.date === date && !ot ? App.state.ui.staffOtDraft : null;
      const cur = ot || d || (App.state.ui.staffOtDraft = { id: null, date, dept: shifts[0].dp, shiftId: shifts[0].s.id, hours: 2, reason: 'เก็บงานเลี้ยง + ล้างครัว', staff: [], status: 'new' });
      const sh = (day[cur.dept] || []).find(s => s.id === cur.shiftId) || shifts[0].s;
      const emps = sh.staff.map(EMP).filter(Boolean);
      const here = e => siteOf(e) === App.siteOfQ(q);
      const extra = Store.db.employees.filter(e => here(e) && e.dept === cur.dept && !sh.staff.includes(e.id) && !cur.staff.includes(e.id));
      const others = Store.db.employees.filter(e => here(e) && e.dept !== cur.dept && !cur.staff.includes(e.id));
      const editable = cur.status === 'new' || cur.status === 'draft';
      const stLabel = { new: 'ใหม่', draft: 'ร่าง · ยังไม่ส่ง', pending: 'รออนุมัติ', approved: 'อนุมัติแล้ว', rejected: 'ไม่อนุมัติ' }[cur.status];
      return `<div class="row" style="margin-bottom:14px"><h2>ต่อรอบ</h2><span class="badge ${cur.status === 'approved' ? 'st-confirmed' : 'st-sent'}">${stLabel}</span>${plan.ot.some(o => o.date === date) ? `<span class="spacer"></span><button class="link" data-act="stOtNew">+ ใหม่</button>` : ''}</div>
        <div style="background:var(--bg);border-radius:12px;padding:12px 14px;margin-bottom:14px">
          <select class="input sm" style="background:transparent;border:0;padding:0;height:auto;font-size:12px;color:var(--muted)" data-change="stOtShift" ${editable ? '' : 'disabled'} aria-label="รอบ">${shifts.map(({ dp, s }) => `<option value="${dp}|${s.id}" ${s.id === sh.id ? 'selected' : ''}>${H(dept(dp).name)} · ${H(s.label)}</option>`).join('')}</select>
          <div style="font:600 20px var(--fh);margin-top:4px">${sh.start}–${sh.end} <span class="muted" style="font-size:14px">→</span> <span style="color:var(--yellow-d)">${sh.start}–${U.fromHm(Math.min(24, U.hm(sh.end) + cur.hours))}</span></div></div>
        <div class="small muted" style="margin-bottom:6px">ต่อเพิ่ม</div>
        <div class="grid g4" style="gap:6px;grid-template-columns:repeat(4,1fr)">${[1, 2, 3].map(h => `<button class="btn ${cur.hours === h ? 'dark' : 'ghost'} sm" style="border-radius:12px;height:44px" data-act="stOtH" data-v="${h}" ${editable ? '' : 'disabled'}>+${h} ชม.</button>`).join('')}<button class="btn ${[1, 2, 3].includes(cur.hours) ? 'ghost' : 'dark'} sm" style="border-radius:12px;height:44px;padding:0 4px" data-act="stOtH" data-v="custom" ${editable ? '' : 'disabled'}>${[1, 2, 3].includes(cur.hours) ? 'กำหนดเอง' : '+' + cur.hours}</button></div>
        <div class="small muted" style="margin:14px 0 6px">เหตุผล</div>
        <select class="input" data-change="stOtReason" ${editable ? '' : 'disabled'}>${['เก็บงานเลี้ยง + ล้างครัว', 'เก็บงานเลี้ยงขันโตก + ล้างครัว', 'เก็บสถานที่งานเลี้ยง', 'งานเลิกช้ากว่ากำหนด', 'เตรียมงานวันถัดไป', 'ทดแทนพนักงานลา'].concat(cur.reason ? [cur.reason] : []).filter((v, i, a) => a.indexOf(v) === i).map(r => `<option ${r === cur.reason ? 'selected' : ''}>${H(r)}</option>`).join('')}</select>
        <div class="between small" style="margin:14px 0 8px"><span class="muted">เลือกพนักงาน (${cur.staff.length} / ${emps.length})</span>${editable ? '<button class="link" data-act="stOtAll">เลือกทั้งหมดที่ว่าง</button>' : ''}</div>
        ${emps.concat(cur.staff.map(EMP).filter(e => e && !emps.includes(e))).map(e => {
          const h = e.hours + otHours(e.id, plan) - (ot && ot.staff.includes(e.id) ? ot.hours : 0), on = cur.staff.includes(e.id), full = h + cur.hours > 48 && !on;
          return `<div class="emp ${full ? 'dis' : ''}" ${editable && !full ? `data-act="stOtEmp" data-e="${e.id}"` : ''}><span class="check ${on ? 'on' : ''}">${on ? ICON.check : ''}</span><span class="avatar sm" style="background:var(--red-soft);color:var(--red-d)">${H(U.initials(e.name))}</span><div style="flex:1;min-width:0"><b style="font-weight:500">${H(e.name)}</b><div class="xs muted">${H(e.role)} · ${e.dept === cur.dept ? H(sh.label) : 'จากแผนก' + H(dept(e.dept).short)}</div></div><span class="xs ${h >= 48 ? 'red' : h >= 44 ? '' : 'muted'}" style="${h >= 44 && h < 48 ? 'color:var(--yellow-d)' : ''}">${h >= 48 ? 'ครบ 48 ชม.' : h + ' / 48 ชม.'}</span></div>`;
        }).join('')}
        ${editable ? `<div style="display:flex;flex-direction:column;align-items:flex-start;gap:8px;margin-top:8px">
          ${extra.length ? `<button class="link" data-act="stOtMore">+ พนักงานอื่นในแผนก (${extra.length})</button>` : ''}
          ${others.length ? `<button class="link" data-act="stOtOther">+ พนักงานอื่นนอกแผนก (${others.length})</button>` : ''}
          <a class="link" href="${REQUEST_STAFF_URL}" target="_blank" rel="noopener noreferrer">+ ขอกำลังพล ↗</a></div>` : ''}
        <div style="background:var(--bg);border-radius:12px;padding:14px;margin:14px 0"><div class="small muted">${cur.staff.length} คน × ${cur.hours} ชม.</div>
          <div class="between" style="margin-top:4px"><b>รวมชั่วโมงทำงานเกินกำหนดการ</b><b style="font:700 20px var(--fh)" class="num">${cur.staff.length * cur.hours} ชม.</b></div></div>
        <div class="xs muted" style="margin-bottom:14px">ต่อรอบเกิน 2 ชม./วัน หรือสะสมเกิน 48 ชม./สัปดาห์ ต้องให้ผู้จัดการแผนกอนุมัติ</div>
        ${editable ? `<button class="btn red block" data-act="stOtSubmit" ${cur.staff.length ? '' : 'disabled'}>ขออนุมัติต่อรอบ (${cur.staff.length} คน)</button>${cur.status === 'draft' ? '<button class="link red" style="display:block;margin:12px auto 0" data-act="stOtDel">ลบร่าง</button>' : ''}`
          : cur.status === 'pending' && App.can('staff') ? `<div class="row"><button class="btn ghost" style="flex:1" data-act="stOtReject" data-id="${cur.id}">ไม่อนุมัติ</button><button class="btn teal" style="flex:1" data-act="stOtApprove" data-id="${cur.id}">อนุมัติ</button></div>`
          : `<div class="small muted" style="text-align:center">${cur.status === 'pending' ? 'ส่งขออนุมัติแล้ว — รอผู้จัดการแผนก' : 'ดำเนินการแล้ว'}</div>`}`;
    }
  };
  const SP = () => Store.db.staff[App.state.ui.staffQ];
  const curOt = () => {
    const ui = App.state.ui.staff, p = SP();
    if (ui.ot === '__new') return App.state.ui.staffOtDraft;
    return (ui.ot && p.ot.find(o => o.id === ui.ot && o.date === ui.date)) || p.ot.find(o => o.date === ui.date && o.status === 'draft') || App.state.ui.staffOtDraft;
  };
  Object.assign(App.ACT, {
    stPickQ() { App.pickQuoteModal('เลือกงาน', id => { App.state.ui.staff = null; App.go('#/staff/' + encodeURIComponent(id)); }, q => q.status !== 'cancelled' && q.status !== 'draft'); },
    stGen() {
      const q = Store.quote(App.state.ui.staffQ);
      if (!ruleDepts().length) { App.toast('ยังไม่ได้ตั้งเงื่อนไขจำนวนพนักงาน — ตั้งที่แท็บ “เงื่อนไขจำนวนพนักงาน” ก่อน'); return; }
      const plan = Store.db.staff[q.id] = genPlan(q); Store.save(); App.render();
      App.modal(`<h2>จัดพนักงานลงรอบอัตโนมัติไหม?</h2>
        <p>สร้างแผนรอบพนักงานของงาน ${H(q.id)} แล้ว — ให้ระบบเลือกพนักงานของแต่ละแผนก <b>เฉพาะ${H(siteName(App.siteOfQ(q)))}</b> ลงทุกรอบตามจำนวนในเงื่อนไขเลยไหม?</p>
        <ul class="small muted" style="margin:0 0 6px;padding-left:18px"><li>ไม่เลือกคนที่หยุดวันนั้นในตารางการทำงาน (DAY OFF · EXTRA · VC · WOP · CDO)</li><li>ไม่เลือกคนที่ติดรอบอื่นวันเดียวกัน หรือเกิน 48 ชม./สัปดาห์</li><li>เลือกคนที่ชั่วโมงสะสมน้อยก่อน · แก้รายชื่อทีหลังได้</li></ul>
        <div class="acts"><button class="btn ghost" data-act="stAutoNo">จัดเอง</button><button class="btn red" data-act="stAutoGo">จัดคนอัตโนมัติ</button></div>`);
    },
    stAutoNo() { App.closeModal(); App.toast('กดที่รอบสีแดง หรือ “มอบหมาย” เพื่อเลือกพนักงานของแผนกนั้น'); },
    stAutoGo() {
      const q = Store.quote(App.state.ui.staffQ), p = SP(); if (!q || !p || !App.can('staff')) return;
      const r = autoFill(q, p); Store.save(); App.render(); autoResult(r, q);
    },
    stAuto() {
      const q = Store.quote(App.state.ui.staffQ), p = SP(); if (!q || !p || !App.can('staff')) return;
      App.confirm(`จัดพนักงานของ${siteName(App.siteOfQ(q))} ลงทุกรอบที่ยังขาดของงาน ${q.id}? (คนที่เลือกไว้แล้วยังอยู่)`, () => { const r = autoFill(q, p); Store.save(); App.render(); autoResult(r, q); }, 'จัดคนอัตโนมัติ');
    },
    stDate(el) { App.state.ui.staff.date = el.dataset.v; App.state.ui.staff.ot = null; App.render(); },
    stShare() {
      const q = Store.quote(App.state.ui.staffQ), p = SP(), date = App.state.ui.staff.date, day = p.days[date];
      const lines = Object.entries(day).map(([dp, l]) => dept(dp).name + ': ' + l.map(s => `${s.label} ${s.start}–${s.end} (${s.staff.map(id => (EMP(id) || {}).name).filter(Boolean).join(', ') || '-'})`).join(' / ')).join('\n');
      const text = `ตารางรอบพนักงาน ${q.title} · ${U.fmtD(date)}\n${lines}`;
      if (navigator.share) navigator.share({ title: 'ตารางรอบพนักงาน', text }).catch(() => { /* cancelled */ });
      else (navigator.clipboard ? navigator.clipboard.writeText(text) : Promise.reject()).then(() => App.toast('คัดลอกตารางแล้ว — วางใน LINE กลุ่มหัวหน้าแผนกได้เลย'), () => App.toast('แชร์ไม่สำเร็จ'));
    },
    stShift() {
      const p = SP(), date = App.state.ui.staff.date;
      App.modal(`<h2>เพิ่มรอบ</h2><div class="grid g2">
        <div><label class="f">แผนก</label><select class="input" name="dept">${D.DEPTS.filter(d => d.id !== 'acc').map(d => `<option value="${d.id}">${H(d.name)}</option>`).join('')}</select></div>
        <div><label class="f">ชื่อรอบ</label><input class="input" name="label" value="รอบเสริม"></div>
        <div><label class="f">เริ่ม</label><input class="input" type="time" name="start" value="16:00"></div><div><label class="f">สิ้นสุด</label><input class="input" type="time" name="end" value="22:00"></div>
        <div><label class="f">จำนวนที่ต้องใช้</label><input class="input" name="need" inputmode="numeric" value="2"></div>
        <div><label class="f">ประเภท</label><select class="input" name="type"><option value="morning">กลางวัน</option><option value="evening">กลางคืน/บ่าย</option></select></div></div>
        <div class="acts"><button class="btn ghost" data-act="closeModal">ยกเลิก</button><button class="btn red" id="ok">เพิ่มรอบ</button></div>`,
      bg => bg.querySelector('#ok').onclick = () => { const f = App.formData(bg); (p.days[date][f.dept] = p.days[date][f.dept] || []).push({ id: 'x' + U.uid(), type: f.type, label: f.label, start: f.start, end: f.end, need: parseInt(f.need, 10) || 1, staff: [] }); Store.save(); App.closeModal(); App.render(); });
    },
    stAssign(el) {
      const p = SP(), date = App.state.ui.staff.date, day = p.days[date], s = day[el.dataset.dept].find(x => x.id === el.dataset.s);
      const busy = new Set(Object.values(day).flat().filter(x => x !== s && !(U.hm(x.end) <= U.hm(s.start) || U.hm(x.start) >= U.hm(s.end))).flatMap(x => x.staff));
      const q = Store.quote(App.state.ui.staffQ), site = App.siteOfQ(q), emps = Store.db.employees.filter(e => e.dept === el.dataset.dept && siteOf(e) === site);
      App.modal(`<h2>${H(dept(el.dataset.dept).name)} · ${H(s.label)} ${s.start}–${s.end}</h2>
        <div class="grid g3" style="margin-bottom:12px"><div><label class="f">ต้องใช้ (คน)</label><input class="input" name="need" inputmode="numeric" value="${s.need}"></div><div><label class="f">เริ่ม</label><input class="input" type="time" name="start" value="${s.start}"></div><div><label class="f">สิ้นสุด</label><input class="input" type="time" name="end" value="${s.end}"></div></div>
        <div class="small muted" style="margin-bottom:8px">เลือกพนักงาน</div>
        <div style="max-height:44vh;overflow:auto">${emps.map(e => { const b = busy.has(e.id), on = s.staff.includes(e.id); return `<label class="emp ${b ? 'dis' : ''}"><input type="checkbox" name="e_${e.id}" ${on ? 'checked' : ''} ${b ? 'disabled' : ''} style="width:20px;height:20px;accent-color:var(--teal)"><div style="flex:1"><b style="font-weight:500">${H(e.name)}</b><div class="xs muted">${H(e.role)}${b ? ' · อยู่รอบอื่นแล้ว' : ''}</div></div><span class="xs muted">${e.hours + otHours(e.id, p)} / 48 ชม.</span></label>`; }).join('')}</div>
        <div class="acts"><button class="btn ghost" id="del" style="color:var(--red);margin-right:auto">ลบรอบ</button><button class="btn ghost" data-act="closeModal">ยกเลิก</button><button class="btn red" id="ok">บันทึก</button></div>`, bg => {
        bg.querySelector('#ok').onclick = () => {
          const f = App.formData(bg);
          s.staff = emps.filter(e => f['e_' + e.id]).map(e => e.id); s.need = parseInt(f.need, 10) || 0; s.start = f.start; s.end = f.end;
          Store.save(); App.closeModal(); App.render(); App.toast('บันทึกการมอบหมายแล้ว');
        };
        bg.querySelector('#del').onclick = () => { const l = day[el.dataset.dept]; l.splice(l.indexOf(s), 1); p.ot = p.ot.filter(o => o.shiftId !== s.id); Store.save(); App.closeModal(); App.render(); };
      });
    },
    stOtOpen(el) { App.state.ui.staff.ot = el.dataset.id; App.render(); },
    stOtNew() { App.state.ui.staffOtDraft = null; App.state.ui.staff.ot = '__new'; App.render(); },
    stOtH(el) {
      const o = curOt();
      if (el.dataset.v === 'custom') {
        App.modal(`<h2>ชั่วโมงต่อรอบ</h2><input class="input" name="h" inputmode="decimal" value="${o.hours}"><div class="acts"><button class="btn ghost" data-act="closeModal">ยกเลิก</button><button class="btn red" id="ok">ตกลง</button></div>`,
          bg => bg.querySelector('#ok').onclick = () => { o.hours = U.clamp(parseFloat(App.formData(bg).h) || 1, 0.5, 8); persistOt(o); App.closeModal(); App.render(); });
        return;
      }
      o.hours = Number(el.dataset.v); persistOt(o); App.render();
    },
    stOtEmp(el) { const o = curOt(), i = o.staff.indexOf(el.dataset.e); if (i >= 0) o.staff.splice(i, 1); else o.staff.push(el.dataset.e); persistOt(o); App.render(); },
    stOtAll() {
      const o = curOt(), p = SP(), sh = p.days[o.date][o.dept].find(s => s.id === o.shiftId);
      o.staff = sh.staff.filter(id => { const e = EMP(id); return e && e.hours + otHours(id, p) - (o.id && o.staff.includes(id) ? o.hours : 0) + o.hours <= 48; });
      persistOt(o); App.render();
    },
    stOtMore() {
      const o = curOt(), p = SP(), site = App.siteOfQ(Store.quote(App.state.ui.staffQ)), emps = Store.db.employees.filter(e => e.dept === o.dept && siteOf(e) === site && !o.staff.includes(e.id));
      App.modal(`<h2>เพิ่มพนักงาน</h2>${emps.map(e => `<button class="pick" data-e="${e.id}"><span>${H(e.name)}<br><span class="xs muted">${H(e.role)}</span></span><span class="xs muted">${e.hours + otHours(e.id, p)} / 48</span></button>`).join('')}<div class="acts"><button class="btn ghost" data-act="closeModal">ปิด</button></div>`,
        bg => bg.querySelectorAll('.pick').forEach(b => b.onclick = () => { o.staff.push(b.dataset.e); persistOt(o); App.closeModal(); App.render(); }));
    },
    stOtOther() {
      const o = curOt(), p = SP(), site = App.siteOfQ(Store.quote(App.state.ui.staffQ));
      const groups = D.DEPTS.filter(d => d.id !== o.dept).map(d => ({ d, emps: Store.db.employees.filter(e => e.dept === d.id && siteOf(e) === site && !o.staff.includes(e.id)) })).filter(g => g.emps.length);
      App.modal(`<h2>เพิ่มพนักงานจากแผนกอื่น</h2><p class="small muted" style="margin-top:-8px">มาช่วยต่อรอบ ${H(dept(o.dept).short)} · ${U.fmtD(o.date, { year: false })}</p>
        <input class="input" id="otoQ" placeholder="ค้นหาชื่อ ตำแหน่ง…" style="margin-bottom:10px" aria-label="ค้นหาพนักงาน">
        <div id="otoList">${groups.map(g => `<div class="oto-g"><div class="row small" style="gap:8px;margin:12px 0 6px"><i class="dot" style="background:${g.d.color};border-radius:3px"></i><b>${H(g.d.name)}</b></div>
          ${g.emps.map(e => { const h = e.hours + otHours(e.id, p); return `<button class="pick" data-e="${e.id}" data-s="${H((e.name + ' ' + e.role).toLowerCase())}"><span>${H(e.name)}<br><span class="xs muted">${H(e.role)} · ${H(g.d.short)}</span></span><span class="xs ${h >= 48 ? 'red' : 'muted'}">${h} / 48</span></button>`; }).join('')}</div>`).join('')}</div>
        <div class="acts"><button class="btn ghost" data-act="closeModal">ปิด</button></div>`, bg => {
        bg.querySelectorAll('.pick').forEach(b => b.onclick = () => { o.staff.push(b.dataset.e); persistOt(o); App.closeModal(); App.render(); });
        bg.querySelector('#otoQ').oninput = e => {
          const v = e.target.value.trim().toLowerCase();
          bg.querySelectorAll('.oto-g').forEach(g => { let any = false; g.querySelectorAll('.pick').forEach(b => { const ok = !v || b.dataset.s.includes(v); b.style.display = ok ? '' : 'none'; any = any || ok; }); g.style.display = any ? '' : 'none'; });
        };
      });
    },
    stOtSubmit() {
      const o = curOt(); persistOt(o, true);
      o.status = App.can('staff') ? 'approved' : 'pending'; Store.save();
      App.toast(o.status === 'approved' ? 'บันทึกและอนุมัติต่อรอบแล้ว' : 'ส่งขออนุมัติแล้ว'); App.state.ui.staffOtDraft = null; App.state.ui.staff.ot = o.id; App.render();
    },
    stOtApprove(el) { const o = SP().ot.find(x => x.id === el.dataset.id); o.status = 'approved'; Store.save(); App.render(); App.toast('อนุมัติแล้ว'); },
    stOtReject(el) { const o = SP().ot.find(x => x.id === el.dataset.id); o.status = 'rejected'; Store.save(); App.state.ui.staff.ot = null; App.render(); },
    stOtDel() { const p = SP(), o = curOt(); p.ot = p.ot.filter(x => x !== o); Store.save(); App.state.ui.staff.ot = null; App.render(); },
    stOff(el) {
      const e = EMP(el.dataset.e), p = SP(), date = App.state.ui.staff.date;
      App.confirm(`จัดวันหยุดให้ ${e.name} และนำออกจากรอบวันที่ ${U.fmtD(date, { year: false })}?`, () => {
        Object.values(p.days[date]).flat().forEach(s => s.staff = s.staff.filter(x => x !== e.id));
        p.ot.forEach(o => { if (o.date === date) o.staff = o.staff.filter(x => x !== e.id); });
        Store.save(); App.render(); App.toast('จัดวันหยุดแล้ว');
      }, 'จัดวันหยุด');
    }
  });
  // workplaces: everyone already on the list is at the resort; sites can be added or renamed on the staff form (settings.sites)
  const SITES_DEFAULT = [{ id: 'resort', name: 'รีสอร์ท' }, { id: 'boutique', name: 'บูติก' }, { id: 'maneein', name: 'มณีอินทร์' }, { id: 'chdrugs', name: 'ช.ดรักส์' }, { id: 'chhouse', name: 'ช.เฮ้าส์' }, { id: 'phumanee', name: 'ภูมณีพันธุ์' }];
  const sites = () => { const s = Store.db.settings && Store.db.settings.sites; return Array.isArray(s) && s.length ? s : SITES_DEFAULT; };
  const siteOf = e => e.site || SITES_DEFAULT[0].id;
  const siteName = id => (sites().find(x => x.id === id) || { name: id }).name;
  App.SITES = { list: sites, of: siteOf, name: siteName };
  const PIN = '<svg width="16" height="16" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2" stroke-linecap="round" stroke-linejoin="round" aria-hidden="true"><path d="M20 10c0 6-8 12-8 12s-8-6-8-12a8 8 0 0 1 16 0Z"/><circle cx="12" cy="10" r="3"/></svg>';
  const POSITIONS = { kitchen: ['เชฟ', 'ผู้ช่วยเชฟ', 'พนักงานครัว'], banquet: ['หัวหน้าจัดเลี้ยง', 'พนักงานจัดเลี้ยง'], av: ['หัวหน้าช่าง', 'ช่างเทคนิค'], front: ['หัวหน้าส่วนหน้า', 'พนักงานต้อนรับ'], hk: ['หัวหน้าแม่บ้าน', 'แม่บ้าน'], acc: ['หัวหน้าบัญชี', 'พนักงานบัญชี'] };
  // each department's positions: the list kept in settings.positions once someone edits it (else the defaults),
  // plus any position people already hold, so nobody's position goes missing from the choice
  const posSaved = dp => { const s = Store.db.settings && Store.db.settings.positions; return s && Array.isArray(s[dp]) ? s[dp] : null; };
  const posList = dp => [...new Set((posSaved(dp) || POSITIONS[dp] || []).concat(Store.db.employees.filter(x => x.dept === dp).map(x => x.role).filter(Boolean)))];
  const posSave = (dp, list) => { const st = Store.db.settings || (Store.db.settings = {}); st.positions = Object.assign({}, st.positions, { [dp]: list }); };
  function empForm(e) {
    const isNew = !e.id;
    App.modal(`<h2>${isNew ? 'เพิ่มพนักงาน' : 'แก้ไขข้อมูลพนักงาน'}</h2>${isNew ? '' : `<p class="muted" style="margin-top:-8px">${H(e.name)} · รหัส ${H(e.id)}</p>`}
      <div class="field"><label class="f" for="emName">ชื่อ-นามสกุล</label><input class="input" id="emName" name="name" value="${H(e.name || '')}"></div>
      <div style="margin-top:14px"><label class="f" for="emSite">สถานที่</label><div class="row" style="gap:8px;flex-wrap:nowrap"><select class="input" id="emSite" name="site" style="flex:1;min-width:0">${sites().map(x => `<option value="${x.id}" ${x.id === siteOf(e) ? 'selected' : ''}>${H(x.name)}</option>`).join('')}</select><button type="button" class="icon-btn pos-plus" id="emSiteBtn" title="เพิ่ม / แก้ไขสถานที่" aria-label="เพิ่ม / แก้ไขสถานที่" aria-expanded="false" aria-controls="emSiteBox">+</button></div></div>
      <div class="pos-box" id="emSiteBox" hidden></div>
      <div class="grid g2" style="margin-top:14px">
        <div><label class="f" for="emDept">แผนก</label><div class="row" style="gap:8px;flex-wrap:nowrap"><select class="input" id="emDept" name="dept" style="flex:1;min-width:0">${D.DEPTS.map(d => `<option value="${d.id}" ${d.id === e.dept ? 'selected' : ''}>${H(d.name)}</option>`).join('')}</select><button type="button" class="icon-btn pos-plus" id="emDeptBtn" title="เพิ่ม / แก้ไขแผนก" aria-label="เพิ่ม / แก้ไขแผนก" aria-expanded="false" aria-controls="emDeptBox">+</button></div></div>
        <div><label class="f" for="emRole">ตำแหน่ง</label><div class="row" style="gap:8px;flex-wrap:nowrap"><select class="input" id="emRole" name="role" style="flex:1;min-width:0"></select><button type="button" class="icon-btn pos-plus" id="emPosBtn" title="เพิ่ม / แก้ไขตำแหน่ง" aria-label="เพิ่ม / แก้ไขตำแหน่ง" aria-expanded="false" aria-controls="emPos">+</button></div></div>
      </div>
      <div class="pos-box" id="emDeptBox" hidden></div>
      <div class="pos-box" id="emPos" hidden></div>
      <div class="grid g2" style="margin-top:14px">
        <div><label class="f" for="emPhone">เบอร์โทร</label><input class="input" id="emPhone" type="tel" name="phone" value="${H(e.phone || '')}"></div>
        <div><label class="f" for="emHours">ชั่วโมงทำงานสะสม/สัปดาห์</label><input class="input" id="emHours" type="number" min="0" max="168" step="1" name="hours" value="${Number(e.hours) || 0}"></div>
      </div>
      <div class="small red" id="emErr" style="min-height:20px;margin-top:6px" role="alert"></div>
      <div class="acts"><button class="btn ghost" data-act="closeModal">ยกเลิก</button><button class="btn red" id="emOk">${isNew ? 'เพิ่มพนักงาน' : 'บันทึก'}</button></div>`, bg => {
      const sel = bg.querySelector('#emDept'), role = bg.querySelector('#emRole'), box = bg.querySelector('#emPos'), btn = bg.querySelector('#emPosBtn');
      let pick = e.role || '', editing = null;
      const fill = () => {
        const list = posList(sel.value); if (pick && !list.includes(pick)) list.unshift(pick);
        role.innerHTML = `<option value="">— เลือกตำแหน่ง —</option>` + list.map(r => `<option value="${H(r)}" ${r === pick ? 'selected' : ''}>${H(r)}</option>`).join('');
      };
      // the + panel: add a position to this department, rename one (people holding it move with it) or remove an unused one
      const drawBox = (msg) => {
        const dp = sel.value, list = posList(dp), used = r => Store.db.employees.filter(x => x.dept === dp && x.role === r).length;
        box.innerHTML = `<div class="between" style="margin-bottom:8px"><b class="small">ตำแหน่งในแผนก${H(dept(dp).name)}</b><span class="xs muted">${list.length} ตำแหน่ง</span></div>
          <div class="pos-list">${list.map((r, i) => editing === i
            ? `<div class="pos-row"><input class="input" id="emPosRen" value="${H(r)}" aria-label="ชื่อตำแหน่งใหม่"><button type="button" class="btn red sm" data-pos="ren" data-i="${i}">บันทึก</button><button type="button" class="btn ghost sm" data-pos="cancel">ยกเลิก</button></div>`
            : `<div class="pos-row"><span class="pos-name">${H(r)}</span><span class="xs muted">${used(r) ? used(r) + ' คน' : ''}</span><button type="button" class="icon-btn" data-pos="edit" data-i="${i}" title="แก้ไขตำแหน่ง" aria-label="แก้ไขตำแหน่ง ${H(r)}">${PENCIL}</button><button type="button" class="icon-btn" data-pos="del" data-i="${i}" title="ลบตำแหน่ง" aria-label="ลบตำแหน่ง ${H(r)}">${TRASH}</button></div>`).join('') || '<div class="xs muted">ยังไม่มีตำแหน่งในแผนกนี้</div>'}</div>
          <div class="pos-row" style="margin-top:8px"><input class="input" id="emPosNew" placeholder="ชื่อตำแหน่งใหม่" aria-label="ชื่อตำแหน่งใหม่"><button type="button" class="btn red sm" data-pos="add">+ เพิ่ม</button></div>
          <div class="xs ${msg && msg.err ? 'red' : 'muted'}" style="min-height:16px;margin-top:6px" role="status">${H(msg ? msg.text : 'แก้ชื่อตำแหน่งแล้ว พนักงานที่ใช้ตำแหน่งนั้นจะเปลี่ยนตามให้')}</div>`;
      };
      const done = (text) => { Store.save(); editing = null; fill(); drawBox({ text }); };
      box.addEventListener('click', ev => {
        const b = ev.target.closest('[data-pos]'); if (!b) return;
        const dp = sel.value, list = posList(dp), i = +b.dataset.i, act = b.dataset.pos;
        if (act === 'edit') { editing = i; drawBox(); const inp = box.querySelector('#emPosRen'); inp.focus(); inp.select(); return; }
        if (act === 'cancel') { editing = null; drawBox(); return; }
        if (act === 'add') {
          const v = box.querySelector('#emPosNew').value.trim().replace(/\s+/g, ' ');
          if (!v) return drawBox({ text: 'กรุณากรอกชื่อตำแหน่ง', err: 1 });
          if (list.includes(v)) return drawBox({ text: 'มีตำแหน่งนี้อยู่แล้ว', err: 1 });
          posSave(dp, list.concat(v)); pick = v; return done('เพิ่มตำแหน่ง ' + v + ' แล้ว');
        }
        if (act === 'ren') {
          const old = list[i], v = box.querySelector('#emPosRen').value.trim().replace(/\s+/g, ' ');
          if (!v) return drawBox({ text: 'กรุณากรอกชื่อตำแหน่ง', err: 1 });
          if (v !== old && list.includes(v)) return drawBox({ text: 'มีตำแหน่งนี้อยู่แล้ว', err: 1 });
          Store.db.employees.forEach(x => { if (x.dept === dp && x.role === old) x.role = v; });
          list[i] = v; posSave(dp, list); if (pick === old) pick = v; return done('เปลี่ยนชื่อตำแหน่งแล้ว');
        }
        if (act === 'del') {
          const r = list[i], n = Store.db.employees.filter(x => x.dept === dp && x.role === r).length;
          if (n) return drawBox({ text: 'มีพนักงาน ' + n + ' คนใช้ตำแหน่งนี้ — เปลี่ยนตำแหน่งของพนักงานก่อนจึงจะลบได้', err: 1 });
          posSave(dp, list.filter((_, k) => k !== i)); if (pick === r) pick = ''; return done('ลบตำแหน่ง ' + r + ' แล้ว');
        }
      });
      box.addEventListener('keydown', ev => { if (ev.key !== 'Enter') return; ev.preventDefault(); const b = box.querySelector(ev.target.id === 'emPosRen' ? '[data-pos=ren]' : '[data-pos=add]'); if (b) b.click(); });
      btn.onclick = () => { const open = box.hidden; box.hidden = !open; btn.setAttribute('aria-expanded', String(open)); btn.classList.toggle('on', open); if (open) { editing = null; drawBox(); box.querySelector('#emPosNew').focus(); } };
      role.onchange = () => { pick = role.value; };
      // the + beside the department: add a department, rename one, or remove an added one nobody is in
      const dBox = bg.querySelector('#emDeptBox'), dBtn = bg.querySelector('#emDeptBtn');
      let dEditing = null;
      const fillDept = () => { const cur = sel.value; sel.innerHTML = D.DEPTS.map(d => `<option value="${d.id}" ${d.id === cur ? 'selected' : ''}>${H(d.name)}</option>`).join(''); };
      const deptSave = list => { const st = Store.db.settings || (Store.db.settings = {}); st.depts = list.map(d => ({ id: d.id, name: d.name, short: d.short })); D.applyDepts(st.depts); };
      const drawDept = (msg) => {
        const used = id => Store.db.employees.filter(x => x.dept === id).length, builtIn = id => D.DEPTS_DEFAULT.some(x => x.id === id);
        dBox.innerHTML = `<div class="between" style="margin-bottom:8px"><b class="small">แผนกทั้งหมด</b><span class="xs muted">${D.DEPTS.length} แผนก</span></div>
          <div class="pos-list">${D.DEPTS.map((d, i) => dEditing === i
            ? `<div class="pos-row"><input class="input" id="emDeptRen" value="${H(d.name)}" aria-label="ชื่อแผนกใหม่"><button type="button" class="btn red sm" data-dp="ren" data-i="${i}">บันทึก</button><button type="button" class="btn ghost sm" data-dp="cancel">ยกเลิก</button></div>`
            : `<div class="pos-row"><span class="dept-dot" style="background:${d.color}"></span><span class="pos-name">${H(d.name)}</span><span class="xs muted">${used(d.id) ? used(d.id) + ' คน' : ''}</span><button type="button" class="icon-btn" data-dp="edit" data-i="${i}" title="แก้ไขแผนก" aria-label="แก้ไขแผนก ${H(d.name)}">${PENCIL}</button>${builtIn(d.id) ? '<span class="icon-btn" style="visibility:hidden"></span>' : `<button type="button" class="icon-btn" data-dp="del" data-i="${i}" title="ลบแผนก" aria-label="ลบแผนก ${H(d.name)}">${TRASH}</button>`}</div>`).join('')}</div>
          <div class="pos-row" style="margin-top:8px"><input class="input" id="emDeptNew" placeholder="ชื่อแผนกใหม่" aria-label="ชื่อแผนกใหม่"><button type="button" class="btn red sm" data-dp="add">+ เพิ่ม</button></div>
          <div class="xs ${msg && msg.err ? 'red' : 'muted'}" style="min-height:16px;margin-top:6px" role="status">${H(msg ? msg.text : 'แผนกหลักของระบบแก้ชื่อได้แต่ลบไม่ได้ · แผนกที่เพิ่มเองลบได้เมื่อไม่มีพนักงาน')}</div>`;
      };
      const dDone = (text, pickDept) => { Store.save(); dEditing = null; fillDept(); if (pickDept) { sel.value = pickDept; pick = ''; } fill(); drawDept({ text }); if (!box.hidden) drawBox(); };
      dBox.addEventListener('click', ev => {
        const b = ev.target.closest('[data-dp]'); if (!b) return;
        const list = D.DEPTS.slice(), i = +b.dataset.i, act = b.dataset.dp, clash = (v, k) => list.some((d, j) => j !== k && d.name === v);
        if (act === 'edit') { dEditing = i; drawDept(); const inp = dBox.querySelector('#emDeptRen'); inp.focus(); inp.select(); return; }
        if (act === 'cancel') { dEditing = null; drawDept(); return; }
        if (act === 'add') {
          const v = dBox.querySelector('#emDeptNew').value.trim().replace(/\s+/g, ' ');
          if (!v) return drawDept({ text: 'กรุณากรอกชื่อแผนก', err: 1 });
          if (clash(v, -1)) return drawDept({ text: 'มีแผนกนี้อยู่แล้ว', err: 1 });
          let id; do id = 'd' + Math.random().toString(36).slice(2, 8); while (list.some(d => d.id === id));
          deptSave(list.concat({ id, name: v, short: v })); return dDone('เพิ่มแผนก ' + v + ' แล้ว', id);
        }
        if (act === 'ren') {
          const v = dBox.querySelector('#emDeptRen').value.trim().replace(/\s+/g, ' ');
          if (!v) return drawDept({ text: 'กรุณากรอกชื่อแผนก', err: 1 });
          if (clash(v, i)) return drawDept({ text: 'มีแผนกนี้อยู่แล้ว', err: 1 });
          if (v !== list[i].name) list[i] = Object.assign({}, list[i], { name: v, short: v });
          deptSave(list); return dDone('เปลี่ยนชื่อแผนกแล้ว');
        }
        if (act === 'del') {
          const d = list[i], n = Store.db.employees.filter(x => x.dept === d.id).length;
          if (D.DEPTS_DEFAULT.some(x => x.id === d.id)) return;
          if (n) return drawDept({ text: 'มีพนักงาน ' + n + ' คนในแผนกนี้ — ย้ายพนักงานไปแผนกอื่นก่อนจึงจะลบได้', err: 1 });
          deptSave(list.filter((_, k) => k !== i));
          return dDone('ลบแผนก ' + d.name + ' แล้ว', sel.value === d.id ? D.DEPTS[0].id : null);
        }
      });
      dBox.addEventListener('keydown', ev => { if (ev.key !== 'Enter') return; ev.preventDefault(); const b = dBox.querySelector(ev.target.id === 'emDeptRen' ? '[data-dp=ren]' : '[data-dp=add]'); if (b) b.click(); });
      dBtn.onclick = () => { const open = dBox.hidden; dBox.hidden = !open; dBtn.setAttribute('aria-expanded', String(open)); dBtn.classList.toggle('on', open); if (open) { dEditing = null; drawDept(); dBox.querySelector('#emDeptNew').focus(); } };
      // the + beside the workplace: add a site or rename one; a site can go once nobody works there (the resort stays)
      const sSel = bg.querySelector('#emSite'), sBox = bg.querySelector('#emSiteBox'), sBtn = bg.querySelector('#emSiteBtn');
      let sEditing = null;
      const fillSite = (to) => { const cur = to || sSel.value; sSel.innerHTML = sites().map(x => `<option value="${x.id}" ${x.id === cur ? 'selected' : ''}>${H(x.name)}</option>`).join(''); };
      const drawSite = (msg) => {
        const used = id => Store.db.employees.filter(x => siteOf(x) === id).length, list = sites();
        sBox.innerHTML = `<div class="between" style="margin-bottom:8px"><b class="small">สถานที่ทั้งหมด</b><span class="xs muted">${list.length} สถานที่</span></div>
          <div class="pos-list">${list.map((x, i) => sEditing === i
            ? `<div class="pos-row"><input class="input" id="emSiteRen" value="${H(x.name)}" aria-label="ชื่อสถานที่ใหม่"><button type="button" class="btn red sm" data-st="ren" data-i="${i}">บันทึก</button><button type="button" class="btn ghost sm" data-st="cancel">ยกเลิก</button></div>`
            : `<div class="pos-row"><span class="pos-name">${H(x.name)}</span><span class="xs muted">${used(x.id) ? used(x.id) + ' คน' : ''}</span><button type="button" class="icon-btn" data-st="edit" data-i="${i}" title="แก้ไขสถานที่" aria-label="แก้ไขสถานที่ ${H(x.name)}">${PENCIL}</button>${i === 0 ? '<span class="icon-btn" style="visibility:hidden"></span>' : `<button type="button" class="icon-btn" data-st="del" data-i="${i}" title="ลบสถานที่" aria-label="ลบสถานที่ ${H(x.name)}">${TRASH}</button>`}</div>`).join('')}</div>
          <div class="pos-row" style="margin-top:8px"><input class="input" id="emSiteNew" placeholder="ชื่อสถานที่ใหม่" aria-label="ชื่อสถานที่ใหม่"><button type="button" class="btn red sm" data-st="add">+ เพิ่ม</button></div>
          <div class="xs ${msg && msg.err ? 'red' : 'muted'}" style="min-height:16px;margin-top:6px" role="status">${H(msg ? msg.text : 'ลบสถานที่ได้เมื่อไม่มีพนักงานอยู่')}</div>`;
      };
      const siteSave = list => { const st = Store.db.settings || (Store.db.settings = {}); st.sites = list; };
      const sDone = (text, to) => { Store.save(); sEditing = null; fillSite(to); drawSite({ text }); };
      sBox.addEventListener('click', ev => {
        const b = ev.target.closest('[data-st]'); if (!b) return;
        const list = sites().map(x => ({ id: x.id, name: x.name })), i = +b.dataset.i, act = b.dataset.st, clash = (v, k) => list.some((x, j) => j !== k && x.name === v);
        if (act === 'edit') { sEditing = i; drawSite(); const inp = sBox.querySelector('#emSiteRen'); inp.focus(); inp.select(); return; }
        if (act === 'cancel') { sEditing = null; drawSite(); return; }
        const v = act === 'del' ? '' : (sBox.querySelector(act === 'add' ? '#emSiteNew' : '#emSiteRen').value || '').trim().replace(/\s+/g, ' ');
        if (act !== 'del' && !v) return drawSite({ text: 'กรุณากรอกชื่อสถานที่', err: 1 });
        if (act === 'add') {
          if (clash(v, -1)) return drawSite({ text: 'มีสถานที่นี้อยู่แล้ว', err: 1 });
          let id; do id = 's' + Math.random().toString(36).slice(2, 8); while (list.some(x => x.id === id));
          siteSave(list.concat({ id, name: v })); return sDone('เพิ่มสถานที่ ' + v + ' แล้ว', id);
        }
        if (act === 'ren') {
          if (clash(v, i)) return drawSite({ text: 'มีสถานที่นี้อยู่แล้ว', err: 1 });
          list[i].name = v; siteSave(list); return sDone('เปลี่ยนชื่อสถานที่แล้ว');
        }
        if (act === 'del' && i > 0) {
          const x = list[i], n = Store.db.employees.filter(y => siteOf(y) === x.id).length;
          if (n) return drawSite({ text: 'มีพนักงาน ' + n + ' คนที่สถานที่นี้ — ย้ายพนักงานไปสถานที่อื่นก่อนจึงจะลบได้', err: 1 });
          siteSave(list.filter((_, k) => k !== i)); return sDone('ลบสถานที่ ' + x.name + ' แล้ว', sSel.value === x.id ? list[0].id : null);
        }
      });
      sBox.addEventListener('keydown', ev => { if (ev.key !== 'Enter') return; ev.preventDefault(); const b = sBox.querySelector(ev.target.id === 'emSiteRen' ? '[data-st=ren]' : '[data-st=add]'); if (b) b.click(); });
      sBtn.onclick = () => { const open = sBox.hidden; sBox.hidden = !open; sBtn.setAttribute('aria-expanded', String(open)); sBtn.classList.toggle('on', open); if (open) { sEditing = null; drawSite(); sBox.querySelector('#emSiteNew').focus(); } };
      fill(); sel.onchange = () => { pick = ''; editing = null; fill(); if (!box.hidden) drawBox(); };
      bg.querySelector('#emOk').onclick = () => {
        const f = App.formData(bg), err = bg.querySelector('#emErr');
        f.name = f.name.trim(); f.role = f.role.trim(); f.phone = f.phone.trim();
        if (!f.name) { err.textContent = 'กรุณากรอกชื่อพนักงาน'; return; }
        if (!f.role) { err.textContent = 'กรุณากรอกตำแหน่ง'; return; }
        if (Store.db.employees.some(x => x.id !== e.id && x.name.replace(/\s+/g, ' ') === f.name.replace(/\s+/g, ' ') && x.dept === f.dept && siteOf(x) === f.site)) { err.textContent = 'มีพนักงานชื่อนี้ในแผนกนี้อยู่แล้ว'; return; }
        const hours = Math.max(0, Math.min(168, Math.round(Number(f.hours) || 0)));
        const db = Store.db;
        if (isNew) {
          const ids = db.employees.map(x => parseInt(String(x.id).slice(1), 10) || 0);
          db.employees.push({ id: 'e' + (Math.max(0, ...ids) + 1), name: f.name, site: f.site, dept: f.dept, role: f.role, phone: f.phone, hours });
        } else {
          const cur = db.employees.find(x => x.id === e.id); if (!cur) { App.closeModal(); return; }
          // moving to another department takes the person off that department's old shifts
          if (cur.dept !== f.dept) unassign(cur.id);
          Object.assign(cur, { name: f.name, site: f.site, dept: f.dept, role: f.role, phone: f.phone, hours });
        }
        Store.save(); App.closeModal(); App.render(); App.toast(isNew ? 'เพิ่ม ' + f.name + ' แล้ว' : 'บันทึกแล้ว');
      };
    });
  }
  // remove an employee from every shift and OT request in all plans
  /* ---------- import the staff list from .xlsx / .csv ---------- */
  const EHEAD = { name: /^(ชื่อ[-\s]*(นามสกุล|สกุล)?|ชื่อพนักงาน|name|full ?name)$/i, last: /^(นามสกุล|สกุล|last ?name|surname)$/i, role: /ตำแหน่ง|position|job|title/i, dept: /แผนก|ฝ่าย|dept|department/i, phone: /โทร|phone|mobile|tel/i, hours: /ชั่วโมง|ชม|hours?/i, site: /สถานที่|สาขา|site|location|branch/i };
  const normName = t => String(t || '').replace(/\s+/g, ' ').trim();
  const parseSite = t => { const v = normName(t).toLowerCase(); return !v ? null : (sites().find(x => x.id === v || normName(x.name).toLowerCase() === v) || {}).id || false; };
  function parseEmps(rows, defSite) {
    rows = rows.filter(r => r && r.some(c => String(c).trim() !== ''));
    let map = { name: 0, role: 1, dept: 2, phone: 3, hours: 4, site: 5 }, start = 0;
    const hi = rows.findIndex((r, i) => i < 5 && r.some(c => EHEAD.name.test(String(c).trim())));
    if (hi >= 0) {
      map = {}; start = hi + 1;
      rows[hi].forEach((c, i) => { const t = String(c).trim(); for (const k of ['site', 'last', 'name', 'dept', 'role', 'phone', 'hours']) if (map[k] == null && EHEAD[k].test(t)) { map[k] = i; break; } });
    }
    const seen = new Set();
    return rows.slice(start).map((r, i) => {
      const get = k => map[k] == null || r[map[k]] == null ? '' : String(r[map[k]]).trim();
      const name = normName(get('name') + ' ' + get('last')), dRaw = get('dept'), h = get('hours'), sRaw = get('site'), site = parseSite(sRaw);
      const out = { line: start + i + 1, name, site: site || defSite, role: get('role'), dept: parseDept(dRaw), phone: get('phone'), hours: h === '' ? null : Math.max(0, Math.min(168, Math.round(Number(h) || 0))), errs: [] };
      if (!out.name) out.errs.push('ไม่มีชื่อ');
      // a department the app does not know yet is added with the import (renamed or merged later on the staff form)
      if (!out.dept && dRaw) { out.newDept = normName(dRaw); out.dept = 'new:' + out.newDept; }
      if (!out.dept) out.errs.push('ไม่ได้ระบุแผนก');
      if (site === false) out.errs.push('ไม่รู้จักสถานที่ "' + sRaw + '"');
      const key = out.name + '|' + out.dept + '|' + out.site;
      if (out.name && out.dept) { if (seen.has(key)) out.errs.push('ชื่อซ้ำในไฟล์'); seen.add(key); }
      out.match = out.errs.length ? null : Store.db.employees.find(e => normName(e.name) === out.name && e.dept === out.dept && siteOf(e) === out.site) || null;
      return out;
    });
  }
  const empTplRows = () => [['ชื่อ-นามสกุล', 'ตำแหน่ง', 'แผนก', 'เบอร์โทร', 'ชั่วโมงสะสม/สัปดาห์', 'สถานที่']].concat(Store.db.employees.length
    ? Store.db.employees.map(e => [e.name, e.role || '', dept(e.dept).short, e.phone || '', Number(e.hours) || 0, siteName(siteOf(e))])
    : [['สมชาย ใจดี', 'เชฟ', 'ครัว', '081-000-0000', 0, siteName(SITES_DEFAULT[0].id)], ['สมหญิง รักงาน', 'พนักงานจัดเลี้ยง', 'จัดเลี้ยง', '', 0, siteName(SITES_DEFAULT[0].id)]]);
  App.ACT.empImport = () => {
    if (!App.can('staff')) return;
    const st = App.state.ui.emps && App.state.ui.emps.site, defSite = st && st !== 'all' ? st : SITES_DEFAULT[0].id;
    const bg = App.modal(`<h2>นำเข้ารายชื่อพนักงานจากไฟล์</h2>
      <div id="eiBody">
        <ol style="margin:0 0 14px;padding-left:20px;line-height:1.8">
          <li>ดาวน์โหลดแม่แบบ (มีรายชื่อปัจจุบันใส่ไว้ให้) หรือใช้ไฟล์ของคุณเอง</li>
          <li>1 แถวต่อ 1 คน · คอลัมน์: <b>ชื่อ-นามสกุล, ตำแหน่ง, แผนก, เบอร์โทร, ชั่วโมงสะสม/สัปดาห์</b> (สลับลำดับได้ถ้ามีแถวหัวตาราง · แยกคอลัมน์ชื่อ/นามสกุลก็ได้)</li>
          <li><b>แผนก</b> = ครัว, จัดเลี้ยง, ช่าง/AV, ส่วนหน้า, แม่บ้าน, บัญชี (ชื่อเต็มหรือภาษาอังกฤษก็ได้) · ชื่อแผนกที่ยังไม่มีในระบบ จะเพิ่มเป็นแผนกใหม่ให้</li>
          <li><b>สถานที่</b> (ไม่บังคับ) = ${sites().map(x => H(x.name)).join(', ')} · ถ้าไม่ใส่ จะเป็น <b>${H(siteName(defSite))}</b></li>
          <li>ชื่อที่มีอยู่แล้วในแผนกและสถานที่เดียวกัน จะอัปเดตตำแหน่ง/เบอร์โทร/ชั่วโมงให้ ไม่เพิ่มซ้ำ</li>
        </ol>
        <div class="row wrap" style="margin-bottom:12px"><button class="btn ghost sm" id="eiTplX">ดาวน์โหลดแม่แบบ Excel</button><button class="btn ghost sm" id="eiTplC">ดาวน์โหลดแม่แบบ CSV</button></div>
        <label class="btn dark block" style="cursor:pointer">เลือกไฟล์ (.xlsx / .csv)<input type="file" id="eiF" accept=".xlsx,.csv,.txt,text/csv,application/vnd.openxmlformats-officedocument.spreadsheetml.sheet" class="sr"></label>
        <div id="eiMsg" class="small red" style="margin-top:10px" role="alert"></div></div>
      <div class="acts" id="eiActs"><button class="btn ghost" data-act="closeModal">ปิด</button></div>`);
    bg.querySelector('.modal').style.maxWidth = '820px';
    bg.querySelector('#eiTplX').onclick = () => {
      const blob = g.Sheet.writeXlsx(empTplRows(), { sheetName: 'พนักงาน', widths: [28, 22, 14, 16, 12, 14] });
      const a = document.createElement('a'); a.href = URL.createObjectURL(blob); a.download = 'รายชื่อพนักงาน.xlsx'; document.body.appendChild(a); a.click(); setTimeout(() => { URL.revokeObjectURL(a.href); a.remove(); }, 500);
    };
    bg.querySelector('#eiTplC').onclick = () => U.download('รายชื่อพนักงาน.csv', '﻿' + empTplRows().map(r => r.map(c => /[",\n]/.test(String(c)) ? '"' + String(c).replace(/"/g, '""') + '"' : c).join(',')).join('\r\n') + '\r\n', 'text/csv');
    bg.querySelector('#eiF').onchange = async e => {
      const f = e.target.files[0]; if (!f) return;
      const msg = bg.querySelector('#eiMsg'); msg.textContent = 'กำลังอ่านไฟล์…';
      let parsed;
      try { parsed = parseEmps(await g.Sheet.readFile(f), defSite); }
      catch (err) { msg.textContent = err.message || 'อ่านไฟล์ไม่สำเร็จ'; e.target.value = ''; return; }
      if (!parsed.length) { msg.textContent = 'ไม่พบข้อมูลในไฟล์'; return; }
      const ok = parsed.filter(r => !r.errs.length), bad = parsed.length - ok.length, upd = ok.filter(r => r.match).length;
      bg.querySelector('#eiBody').innerHTML = `
        <div class="between" style="margin-bottom:10px;flex-wrap:wrap"><b>${H(f.name)}</b><span class="small"><span class="teal b">เพิ่มใหม่ ${ok.length - upd} คน</span> · อัปเดต ${upd} คน${bad ? ` · <span class="red b">มีปัญหา ${bad} แถว</span>` : ''}</span></div>
        <div style="max-height:46vh;overflow:auto;border:1px solid var(--line);border-radius:12px"><table class="tbl compact" style="font-size:12.5px"><thead><tr><th>แถว</th><th>ชื่อ-นามสกุล</th><th>สถานที่</th><th>ตำแหน่ง</th><th>แผนก</th><th>เบอร์โทร</th><th class="r">ชม.</th><th></th></tr></thead><tbody>
        ${parsed.map(r => `<tr style="${r.errs.length ? 'background:var(--red-tint)' : ''}"><td class="muted">${r.line}</td><td>${H(r.name) || '<span class="red">—</span>'}${r.errs.length ? `<div class="xs red">${r.errs.map(H).join(' · ')}</div>` : ''}</td>
          <td>${H(siteName(r.site))}</td><td>${H(r.role) || '<span class="muted">-</span>'}</td><td>${r.newDept ? H(r.newDept) + ' <span class="badge st-confirmed">แผนกใหม่</span>' : r.dept ? H(dept(r.dept).short) : '<span class="red">?</span>'}</td><td>${H(r.phone)}</td><td class="r">${r.hours == null ? '' : r.hours}</td>
          <td>${r.errs.length ? '' : r.match ? '<span class="badge st-sent">อัปเดต</span>' : '<span class="badge st-confirmed">ใหม่</span>'}</td></tr>`).join('')}
        </tbody></table></div>
        <div class="row wrap" style="margin-top:14px;gap:18px"><label class="row small"><input type="radio" name="mode" value="merge" checked style="accent-color:var(--teal);width:18px;height:18px"> เพิ่มต่อจากรายชื่อเดิม</label>
          <label class="row small"><input type="radio" name="mode" value="replace" style="accent-color:var(--red);width:18px;height:18px"> แทนที่ทั้งหมดของสถานที่ในไฟล์ (ลบคนที่ไม่มีในไฟล์ และเอาออกจากรอบงาน)</label></div>`;
      bg.querySelector('#eiActs').innerHTML = `<button class="btn ghost" id="eiBack">เลือกไฟล์ใหม่</button><button class="btn red" id="eiGo" ${ok.length ? '' : 'disabled'}>นำเข้า ${ok.length} คน</button>`;
      bg.querySelector('#eiBack').onclick = () => { App.closeModal(); App.ACT.empImport(); };
      bg.querySelector('#eiGo').onclick = () => {
        const db = Store.db, replace = (bg.querySelector('input[name=mode]:checked') || {}).value === 'replace';
        let next = Math.max(0, ...db.employees.map(x => parseInt(String(x.id).slice(1), 10) || 0));
        const keep = new Set();
        const added = [...new Set(ok.filter(r => r.newDept).map(r => r.newDept))];
        if (added.length) {
          const list = D.DEPTS.map(d => ({ id: d.id, name: d.name, short: d.short })), ids = {};
          for (const name of added) { let id; do id = 'd' + Math.random().toString(36).slice(2, 8); while (list.some(d => d.id === id)); list.push({ id, name, short: name }); ids[name] = id; }
          const st = db.settings || (db.settings = {}); st.depts = list; D.applyDepts(list);
          for (const r of ok) if (r.newDept) r.dept = ids[r.newDept];
        }
        for (const r of ok) {
          if (r.match) {
            Object.assign(r.match, { role: r.role || r.match.role, phone: r.phone || r.match.phone || '' }, r.hours == null ? {} : { hours: r.hours });
            keep.add(r.match.id);
          } else {
            const id = 'e' + (++next);
            db.employees.push({ id, name: r.name, site: r.site, dept: r.dept, role: r.role, phone: r.phone, hours: r.hours || 0 }); keep.add(id);
          }
        }
        let removed = 0;
        // replacing only touches the sites in the file: other workplaces' lists stay as they are
        const inFile = new Set(ok.map(r => r.site)), drop = x => replace && !keep.has(x.id) && inFile.has(siteOf(x));
        for (const x of db.employees) if (drop(x)) { unassign(x.id); removed++; }
        db.employees = db.employees.filter(x => !drop(x));
        Store.save(); App.closeModal(); App.render();
        App.toast(`นำเข้าแล้ว · ใหม่ ${ok.length - upd} · อัปเดต ${upd}${removed ? ' · ลบ ' + removed : ''}${bad ? ' · ข้าม ' + bad + ' แถว' : ''}${added.length ? ' · แผนกใหม่ ' + added.length : ''}`);
      };
    };
  };
  function unassign(id) {
    for (const plan of Object.values(Store.db.staff)) {
      for (const day of Object.values(plan.days || {})) for (const s of Object.values(day).flat()) s.staff = s.staff.filter(x => x !== id);
      for (const o of plan.ot || []) o.staff = o.staff.filter(x => x !== id);
    }
  }
  Object.assign(App.ACT, {
    stTab(el) { App.state.ui.staffTab = el.dataset.v; App.state.ui.rulesDraft = null; App.render(); },
    ruleAdd(el) {
      const t = App.state.ui.rulesDraft[el.dataset.d], last = t[t.length - 1], prev = t.length > 1 ? Number(t[t.length - 2].upTo) || 0 : 0;
      // the open-ended last tier gets a limit; a new open-ended tier goes after it
      last.upTo = prev + 50; t.push({ upTo: null, n: (Number(last.n) || 0) + 1 }); App.render();
    },
    ruleDel(el) { const t = App.state.ui.rulesDraft[el.dataset.d]; t.splice(Number(el.dataset.i), 1); t[t.length - 1].upTo = null; App.render(); },
    ruleReset() { App.state.ui.rulesDraft = null; App.render(); },
    ruleSave() {
      const R = App.state.ui.rulesDraft;
      for (const [dp, t] of Object.entries(R)) {
        if (!t) continue;
        let prev = 0;
        for (let i = 0; i < t.length - 1; i++) {
          const up = Number(t[i].upTo);
          if (!Number.isInteger(up) || up <= prev) { App.toast(`${dept(dp.split(':')[0]).short}: ช่วงจำนวนต้องเรียงจากน้อยไปมาก (ช่วงที่ ${i + 1})`); return; }
          prev = up;
        }
        if (t.some(x => !Number.isInteger(Number(x.n)) || Number(x.n) < 0)) { App.toast(`${dept(dp.split(':')[0]).short}: จำนวนพนักงานต้องเป็นจำนวนเต็ม 0 ขึ้นไป`); return; }
        t.forEach((x, i) => { x.n = Number(x.n); x.upTo = i === t.length - 1 ? null : Number(x.upTo); });
      }
      Store.db.settings.staffRules = JSON.parse(JSON.stringify(R)); Store.db.settings.staffRulesV = RULES_V; Store.save();
      App.state.ui.rulesDraft = null; App.render(); App.toast('บันทึกเงื่อนไขแล้ว — ใช้กับแผนที่สร้างใหม่ หรือกด “ใช้เงื่อนไขกับแผนนี้” ในแต่ละงาน');
    },
    stApplyRules() {
      const q = Store.quote(App.state.ui.staffQ), p = SP(); if (!q || !p) return;
      App.confirm(`ตั้งจำนวนพนักงานที่ต้องใช้ของงาน ${q.id} (${q.pax} ท่าน) ใหม่ตามเงื่อนไข?`, () => {
        let n = 0;
        Object.keys(p.days).sort().forEach((d, i) => { for (const [dp, shifts] of Object.entries(p.days[d])) { const k = ruleNeed(dp, q, i + 1); if (k != null) shifts.forEach(s => { s.need = k; n++; }); } });
        Store.save(); App.render(); App.toast(n ? 'ปรับจำนวนที่ต้องใช้ตามเงื่อนไขแล้ว (คนที่มอบหมายไว้ยังอยู่)' : 'ยังไม่มีแผนกที่ตั้งเงื่อนไขไว้');
      }, 'ใช้เงื่อนไข');
    },
    empSite(el) { Object.assign(App.state.ui.emps, { site: el.dataset.v, dept: 'all', page: 1 }); App.render(); },
    empDept(el) { App.state.ui.emps.dept = el.dataset.v; App.state.ui.emps.page = 1; App.render(); },
    empPage(el) { App.state.ui.emps.page = Number(el.dataset.v); App.render(); },
    empNew() {
      if (!App.can('staff')) return;
      const d = App.state.ui.emps && App.state.ui.emps.dept;
      const st = App.state.ui.emps && App.state.ui.emps.site;
      empForm({ dept: d && d !== 'all' ? d : D.DEPTS[0].id, site: st && st !== 'all' ? st : SITES_DEFAULT[0].id, hours: 0 });
    },
    empEdit(el) { const e = Store.db.employees.find(x => x.id === el.dataset.v); if (e && App.can('staff')) empForm(e); },
    empDel(el) {
      const e = Store.db.employees.find(x => x.id === el.dataset.v); if (!e || !App.can('staff')) return;
      const used = Object.values(Store.db.staff).some(p => Object.values(p.days || {}).some(day => Object.values(day).flat().some(s => s.staff.includes(e.id))));
      App.modal(`<h2>ลบพนักงานคนนี้?</h2><p class="muted" style="margin-top:-8px">${H(e.name)} · ${H(e.role || '')} · ${H(dept(e.dept).short)}</p>
        <p class="small">${used ? 'พนักงานคนนี้ถูกจัดอยู่ในรอบงาน — เมื่อลบ ชื่อจะถูกเอาออกจากทุกรอบและคำขอต่อรอบด้วย ' : ''}ลบแล้วกู้คืนไม่ได้</p>
        <div class="acts"><button class="btn ghost" data-act="closeModal">ยกเลิก</button><button class="btn red" id="emDelOk">ลบพนักงาน</button></div>`, bg => bg.querySelector('#emDelOk').onclick = () => {
        unassign(e.id); Store.db.employees = Store.db.employees.filter(x => x.id !== e.id);
        Store.save(); App.closeModal(); App.render(); App.toast('ลบ ' + e.name + ' แล้ว');
      });
    }
  });
  const RD = el => App.state.ui.rulesDraft[el.dataset.d][Number(el.dataset.i)];
  App.CHG.ruleUp = el => { RD(el).upTo = el.value; App.render(); };
  App.CHG.ruleN = el => { RD(el).n = el.value; };
  App.CHG.ruleOn = el => { const R = App.state.ui.rulesDraft, k = el.dataset.d; R[k] = el.checked ? (R[k] || JSON.parse(JSON.stringify(OWNER_RULES[k] || [{ upTo: 50, n: 1 }, { upTo: null, n: 2 }]))) : null; if (!el.checked) delete R[k];
    if (k === 'banquet') { if (el.checked) R['banquet:party'] = R['banquet:party'] || JSON.parse(JSON.stringify(OWNER_RULES['banquet:party'])); else delete R['banquet:party']; } App.render(); };
  App.CHG.empQ = el => { App.state.ui.emps.q = el.value; App.state.ui.emps.page = 1; App.render(); };
  App.CHG.stOtShift = el => { const o = curOt(); const [dp, sid] = el.value.split('|'); o.dept = dp; o.shiftId = sid; o.staff = []; persistOt(o); App.render(); };
  App.CHG.stOtReason = el => { const o = curOt(); o.reason = el.value; persistOt(o); };
  function persistOt(o, force) {
    const p = SP();
    if (!o.id && (force || o.staff.length)) { o.id = 'ot' + U.uid(); o.status = 'draft'; p.ot.push(o); App.state.ui.staff.ot = o.id; App.state.ui.staffOtDraft = null; }
    Store.save();
  }

  /* =====================================================================
     USERS (1m)
     ===================================================================== */
  const ROLE_CLS = { sales: 'r-sales', manager: 'r-manager', admin: 'r-admin', head: 'r-head', acc: 'r-acc' };
  /* roles: the five built-in ones (their names can be changed) plus roles added here. An added role sits on one of
     the built-in levels (`base`), which is what the server checks; it brings its own name and default permissions.
     Stored in settings.roles = { names: { builtInId: name }, custom: [{ id, name, base, perms: [permId] }] } */
  const permIds = D.PERMS.map(p => p.id);
  App.roles = () => {
    const st = (Store.db.settings && Store.db.settings.roles) || {}, names = st.names || {};
    return D.ROLES.map(r => ({ id: r.id, name: String(names[r.id] || r.name), base: r.id, perms: D.ROLE_PERMS[r.id], custom: false }))
      .concat((st.custom || []).filter(c => c && /^r_[a-z0-9]{4,20}$/.test(c.id) && D.ROLE_PERMS[c.base]).map(c => ({ id: c.id, name: String(c.name || 'บทบาทใหม่'), base: c.base, perms: (c.perms || []).filter(p => permIds.includes(p)), custom: true })));
  };
  const roleKey = u => (u.roleId && App.roles().some(r => r.custom && r.id === u.roleId && r.base === u.role)) ? u.roleId : u.role;
  App.roleOf = u => { const k = roleKey(u); return App.roles().find(r => r.id === k) || { id: u.role, name: u.role, base: u.role, perms: [] }; };
  App.roleName = u => (u ? App.roleOf(u).name : '');
  const permsOf = r => Object.fromEntries(D.PERMS.map(p => [p.id, r.base === 'admin' || r.perms.includes(p.id)]));
  // pick a role for a user record: the level the server checks + which named role it is
  const setRole = (u, r) => { u.role = r.base; if (r.custom) u.roleId = r.id; else delete u.roleId; };
  const ST = { active: ['ใช้งานอยู่', 'st-confirmed'], invited: ['รอ', 'st-sent'], disabled: ['ปิดใช้', 'st-draft'] };
  const depts = ['ฝ่ายขายและการตลาด', 'ผู้บริหาร', 'ครัว / F&B', 'จัดเลี้ยง', 'ช่าง / AV', 'ส่วนหน้า', 'แม่บ้าน', 'บัญชี'];
  const fmtLast = iso => {
    if (!iso) return 'ยังไม่เคยเข้า';
    const d = iso.slice(0, 10), t = U.today();
    if (d === t) return 'วันนี้ ' + iso.slice(11, 16);
    if (d === U.addDays(t, -1)) return 'เมื่อวาน ' + iso.slice(11, 16);
    return U.fmtD(d, { year: false });
  };
  App.V.users = {
    title: 'ผู้ใช้งาน',
    render() {
      const db = Store.db, canEdit = App.can('users');
      const ui = App.state.ui.users || (App.state.ui.users = { q: '', role: 'all', page: 1, sel: App.state.uid, draft: null });
      const list = db.users.filter(u => (ui.role === 'all' || roleKey(u) === ui.role) && (!ui.q || (u.name + ' ' + u.email).toLowerCase().includes(ui.q.toLowerCase())));
      const per = 7, pages = Math.max(1, Math.ceil(list.length / per)); ui.page = Math.min(ui.page, pages);
      const rows = list.slice((ui.page - 1) * per, ui.page * per);
      const u = db.users.find(x => x.id === ui.sel) || db.users[0];
      if (!ui.draft || ui.draft.id !== u.id) ui.draft = JSON.parse(JSON.stringify(u));
      const dr = ui.draft;
      const cnt = r => db.users.filter(x => r === 'all' || roleKey(x) === r).length, roles = App.roles(), isAdmin = App.me().role === 'admin';
      return `
<div class="page-hd"><div><h1>ผู้ใช้งาน</h1><div class="small muted">${db.users.length} คน · ใช้งานอยู่ ${db.users.filter(x => x.status === 'active').length} · รอ ${db.users.filter(x => x.status === 'invited').length} · ปิดใช้ ${db.users.filter(x => x.status === 'disabled').length}</div></div>
  ${canEdit ? '<div class="row wrap"><button class="btn ghost" data-act="usCsv">นำเข้าจากไฟล์ CSV</button><button class="btn red" data-act="usInvite">+ เพิ่มผู้ใช้งาน</button></div>' : ''}</div>
<div class="row wrap" style="margin-bottom:16px">
  <input class="input" style="max-width:260px;border-radius:999px" placeholder="ค้นหาชื่อ อีเมล…" value="${H(ui.q)}" data-change="usQ" aria-label="ค้นหาผู้ใช้">
  <button class="chip ${ui.role === 'all' ? 'on' : ''}" data-act="usRole" data-v="all">ทั้งหมด <span class="n">${cnt('all')}</span></button>
  ${roles.map(r => `<button class="chip ${ui.role === r.id ? 'on' : ''}" data-act="usRole" data-v="${H(r.id)}">${H(r.name)} <span class="n">${cnt(r.id)}</span></button>`).join('')}
</div>
<div class="split wide-side">
  <section class="card" style="overflow:hidden">
    <table class="tbl resp"><thead><tr><th>ผู้ใช้</th><th>บทบาท</th><th>แผนก</th><th>เข้าใช้ล่าสุด</th><th class="r">สถานะ</th></tr></thead><tbody>
    ${rows.map(x => `<tr class="click" data-act="usSel" data-v="${x.id}" style="${x.id === u.id ? 'background:var(--red-tint);box-shadow:inset 3px 0 var(--red)' : ''};${x.status === 'disabled' ? 'opacity:.55' : ''}">
      <td><div class="row"><span class="avatar sm" style="background:${x.role === 'admin' ? 'var(--ink)' : x.role === 'head' ? 'var(--yellow-soft)' : x.role === 'acc' ? 'var(--navy-soft)' : x.role === 'manager' ? 'var(--red-soft)' : 'var(--teal-soft)'};color:${x.role === 'admin' ? 'var(--yellow)' : 'var(--ink)'}">${H(U.initials(x.name))}</span><div style="min-width:0"><div class="row" style="gap:6px;flex-wrap:nowrap"><span style="font-weight:500">${H(x.name)}</span>${canEdit ? `<button class="icon-btn us-edit" data-act="usEdit" data-v="${x.id}" title="แก้ไขข้อมูลผู้ใช้" aria-label="แก้ไขข้อมูล ${H(x.name)}">${PENCIL}</button>` : ''}</div><div class="sub" style="overflow:hidden;text-overflow:ellipsis">${H(x.email)}</div></div></div></td>
      <td class="hide-m"><span class="role-badge ${ROLE_CLS[x.role]}">${H(App.roleName(x))}</span></td><td class="hide-m">${H(x.dept)}</td><td class="hide-m small">${fmtLast(x.lastLogin)}</td>
      <td class="r"><span class="badge ${ST[x.status][1]}">${ST[x.status][0]}</span></td></tr>`).join('') || '<tr><td colspan="5"><div class="empty">ไม่พบผู้ใช้</div></td></tr>'}
    </tbody></table>
    <div class="between" style="padding:14px 22px;border-top:1px solid var(--line)"><span class="small muted">แสดง ${list.length ? (ui.page - 1) * per + 1 : 0}–${Math.min(ui.page * per, list.length)} จาก ${list.length} คน</span>
      <div class="pager"><button data-act="usPage" data-v="${ui.page - 1}" ${ui.page <= 1 ? 'disabled' : ''} aria-label="ก่อนหน้า">‹</button>${Array.from({ length: pages }, (_, i) => `<button class="${ui.page === i + 1 ? 'on' : ''}" data-act="usPage" data-v="${i + 1}">${i + 1}</button>`).join('')}<button data-act="usPage" data-v="${ui.page + 1}" ${ui.page >= pages ? 'disabled' : ''} aria-label="ถัดไป">›</button></div></div>
  </section>
  <aside class="card pad sticky" id="usPanel">
    <div class="row" style="align-items:flex-start;gap:14px"><span class="avatar lg">${H(U.initials(u.name))}</span><div style="flex:1;min-width:0"><h2 style="font-size:20px">${H(u.name)}</h2><div class="small muted" style="word-break:break-all">${H(u.email)}${u.phone ? ' · ' + H(u.phone) : ''}</div></div><span class="badge ${ST[u.status][1]}">${ST[u.status][0]}</span></div>
    <div class="small muted" style="margin:18px 0 8px">บทบาท</div>
    <div class="row wrap" style="gap:6px">${roles.filter(r => r.base !== 'admin' || isAdmin || dr.role === 'admin').map(r => `<button class="chip ${roleKey(dr) === r.id ? 'on' : ''}" data-act="usDraftRole" data-v="${H(r.id)}" ${canEdit ? '' : 'disabled'}>${H(r.name)}</button>`).join('')}
      ${isAdmin ? '<button class="chip role-add" data-act="roleAdd" title="เพิ่มบทบาทใหม่" aria-label="เพิ่มบทบาทใหม่">＋</button><button class="chip role-edit" data-act="roleEdit" title="แก้ไขชื่อบทบาท">✎ แก้ไขบทบาท</button>' : ''}</div>
    <div class="small muted" style="margin:16px 0 8px">แผนก</div>
    <select class="input" data-change="usDept" ${canEdit ? '' : 'disabled'}>${depts.concat(depts.includes(dr.dept) ? [] : [dr.dept]).map(d => `<option ${d === dr.dept ? 'selected' : ''}>${H(d)}</option>`).join('')}</select>
    <div class="small muted" style="margin:16px 0 8px">สถานที่ที่เข้าได้</div>
    <div class="row wrap" style="gap:6px">${dr.role === 'admin' ? '<span class="small muted">ผู้ดูแลระบบเข้าได้ทุกสถานที่</span>' : App.PROPS.map(p => `<button class="chip ${App.sitesOf(dr).includes(p.id) ? 'on' : ''}" data-act="usSite" data-v="${p.id}" ${isAdmin ? '' : 'disabled'}>${H(p.th)}</button>`).join('')}</div>
    <div class="small muted" style="margin:16px 0 4px">สิทธิ์การใช้งาน</div>
    ${D.PERMS.map(p => `<div class="perm"><div><div>${H(p.name)}</div>${p.note ? `<div class="xs muted">${H(p.note)}</div>` : ''}</div>${App.sw(p.name, dr.perms[p.id], `data-change="usPerm" data-p="${p.id}" ${canEdit ? '' : 'disabled'}`)}</div>`).join('')}
    <div style="background:var(--bg);border-radius:12px;padding:12px 14px;margin:14px 0" class="small">
      <div class="between"><span class="muted">เข้าสู่ระบบล่าสุด</span><span>${fmtLast(u.lastLogin)}${u.lastDevice ? ' · ' + H(u.lastDevice) : ''}</span></div>
      <div class="between" style="margin-top:8px;align-items:center;gap:10px"><span class="muted">ลายเซ็น</span><span class="row" style="gap:10px;align-items:center">${u.sig ? `<img class="us-sig" src="${H(u.sig)}" alt="ลายเซ็น ${H(u.name)}">` : '<span class="xs muted">ยังไม่มี</span>'}${canEdit ? `<button class="link" data-act="usSig">${u.sig ? 'เปลี่ยน' : 'อัปโหลด'}</button>${u.sig ? '<button class="link red" data-act="usSigDel">ลบ</button>' : ''}` : ''}</span></div>
      ${canEdit && !u.sig ? '<div class="xs muted" style="margin-top:4px">เซ็นบนกระดาษขาวแล้วถ่ายรูป · ระบบทำพื้นหลังโปร่งใสและตัดขอบให้ · ใช้ในช่อง “ออกโดย” ของรายละเอียดฟังก์ชัน</div>' : ''}
      <div class="between" style="margin-top:6px"><span class="muted">ยืนยันตัวตน 2 ขั้นตอน</span>${canEdit ? `<button class="link" data-act="us2fa">${dr.twoFA ? 'เปิดอยู่' : 'ปิดอยู่'}</button>` : `<b class="teal">${dr.twoFA ? 'เปิดอยู่' : 'ปิดอยู่'}</b>`}</div></div>
    ${canEdit ? `<div class="note" style="margin-bottom:14px">การเปลี่ยนบทบาทมีผลทันที ใบเสนอราคาที่ส่งไปแล้วจะไม่เปลี่ยน</div>
    <div class="row"><button class="btn ghost" style="flex:1" data-act="usResetPw">เปลี่ยนรหัสผ่าน</button><button class="btn red" style="flex:1" data-act="usSave">บันทึก</button></div>
    ${u.id !== App.state.uid ? `<button class="link red" style="display:block;margin:14px auto 0" data-act="usToggle">${u.status === 'disabled' ? 'เปิดใช้งานบัญชีนี้' : 'ปิดใช้งานบัญชีนี้'}</button>` : ''}
    ${u.id !== App.state.uid && App.me().role === 'admin' ? '<button class="btn ghost red" style="width:100%;margin-top:14px" data-act="usDelete">ลบบัญชีนี้</button>' : ''}`
    : '<div class="note">คุณดูข้อมูลได้อย่างเดียว — การแก้ไขผู้ใช้ต้องใช้สิทธิ์ “จัดการผู้ใช้งาน”</div>'}
  </aside>
</div>`;
    }
  };
  const UU = () => App.state.ui.users;
  // a signature photo → PNG with the paper transparent (light pixels fade out), trimmed to the ink with a small margin
  async function sigPng(file) {
    if (!/^image\//.test(file.type)) throw new Error('ไฟล์ ' + file.name + ' ไม่ใช่รูปภาพ');
    const src = URL.createObjectURL(file);
    try {
      const img = await new Promise((ok, bad) => { const i = new Image(); i.onload = () => ok(i); i.onerror = () => bad(new Error('เปิดรูป ' + file.name + ' ไม่ได้')); i.src = src; });
      const k = Math.min(1, 900 / Math.max(img.naturalWidth, img.naturalHeight)), W = Math.max(1, Math.round(img.naturalWidth * k)), Hh = Math.max(1, Math.round(img.naturalHeight * k));
      const c = document.createElement('canvas'); c.width = W; c.height = Hh;
      const x = c.getContext('2d'); x.drawImage(img, 0, 0, W, Hh);
      const im = x.getImageData(0, 0, W, Hh), p = im.data;
      let x0 = W, y0 = Hh, x1 = -1, y1 = -1;
      for (let i = 0; i < p.length; i += 4) {
        const lum = 0.299 * p[i] + 0.587 * p[i + 1] + 0.114 * p[i + 2], a = lum >= 200 ? 0 : Math.min(255, Math.round((200 - lum) * 255 / 90));
        p[i + 3] = Math.min(p[i + 3], a);
        if (p[i + 3] > 40) { const n = i / 4, px = n % W, py = (n - px) / W; if (px < x0) x0 = px; if (px > x1) x1 = px; if (py < y0) y0 = py; if (py > y1) y1 = py; }
      }
      if (x1 < 0) throw new Error('ไม่พบลายเซ็นในรูป — ลองถ่ายบนกระดาษขาวให้เส้นชัดขึ้น');
      x.putImageData(im, 0, 0);
      const m = 6, cx = Math.max(0, x0 - m), cy = Math.max(0, y0 - m), cw = Math.min(W, x1 + m) - cx, ch = Math.min(Hh, y1 + m) - cy;
      const out = document.createElement('canvas'); out.width = cw; out.height = ch; out.getContext('2d').drawImage(c, cx, cy, cw, ch, 0, 0, cw, ch);
      return out.toDataURL('image/png');
    } finally { URL.revokeObjectURL(src); }
  }
  // a signature photo, made transparent and trimmed, stored like other pictures (the function details use it too)
  App.sigUpload = async file => {
    const png = await sigPng(file);
    return g.API && g.API.online ? (await g.API.req('POST', 'images', { mime: 'image/png', data: png.slice(png.indexOf(',') + 1) })).url : png;
  };
  Object.assign(App.ACT, {
    usRole(el) { UU().role = el.dataset.v; UU().page = 1; App.render(); },
    usPage(el) { UU().page = Number(el.dataset.v); App.render(); },
    usSel(el) { UU().sel = el.dataset.v; UU().draft = null; App.render(); if (window.innerWidth <= 1100) document.getElementById('usPanel')?.scrollIntoView({ behavior: 'smooth' }); },
    usDraftRole(el) { const d = UU().draft, r = App.roles().find(x => x.id === el.dataset.v); if (!r) return; setRole(d, r); d.perms = permsOf(r); App.render(); },
    us2fa() { const d = UU().draft; d.twoFA = !d.twoFA; App.render(); },
    // properties an account may open (admins only set this; admins themselves open all)
    usSite(el) {
      if (App.me().role !== 'admin') return;
      const d = UU().draft, id = el.dataset.v, cur = App.sitesOf(d);
      const next = cur.includes(id) ? cur.filter(x => x !== id) : cur.concat(id);
      if (!next.length) { App.toast('ต้องเลือกอย่างน้อย 1 สถานที่'); return; }
      d.sites = App.PROPS.map(p => p.id).filter(x => next.includes(x)); App.render();
    },
    usSave() {
      const d = UU().draft, u = Store.db.users.find(x => x.id === d.id);
      if (u.id === App.state.uid && !d.perms.users) { App.toast('ไม่สามารถถอดสิทธิ์จัดการผู้ใช้ของตัวเองได้'); return; }
      Object.assign(u, { role: d.role, dept: d.dept, perms: d.perms, twoFA: d.twoFA }); if (App.me().role === 'admin' && d.sites) u.sites = d.sites; if (d.roleId) u.roleId = d.roleId; else delete u.roleId; Store.save(); UU().draft = null; App.render(); App.toast('บันทึกแล้ว');
    },
    // signature: a photo of a signature on white paper → the paper made transparent, trimmed to the ink, stored as a PNG
    async usSig() {
      const u = Store.db.users.find(x => x.id === UU().sel); if (!u || !g.CatalogImages) return;
      const [file] = await g.CatalogImages.pickFiles(false); if (!file) return;
      try {
        const png = await sigPng(file), cloud = g.API && g.API.online;
        let url = png;
        if (cloud) url = (await g.API.req('POST', 'images', { mime: 'image/png', data: png.slice(png.indexOf(',') + 1) })).url;
        u.sig = url; Store.save(); App.render(); App.toast('บันทึกลายเซ็นของ ' + u.name + ' แล้ว');
      } catch (e) { App.toast(e.message || 'อัปโหลดลายเซ็นไม่สำเร็จ'); }
    },
    usSigDel() {
      const u = Store.db.users.find(x => x.id === UU().sel); if (!u || !u.sig) return;
      App.confirm('ลบลายเซ็นของ ' + u.name + '?', () => { u.sig = ''; Store.save(); App.render(); }, 'ลบ');
    },
    usToggle() {
      const u = Store.db.users.find(x => x.id === UU().sel);
      const run = () => { u.status = u.status === 'disabled' ? 'active' : 'disabled'; Store.save(); UU().draft = null; App.render(); };
      if (u.status !== 'disabled') App.confirm('ปิดใช้งานบัญชี ' + u.name + '?', run, 'ปิดใช้งาน'); else run();
    },
    usEdit(el) {
      const u = Store.db.users.find(x => x.id === el.dataset.v), me = App.me();
      if (!u) return;
      if (u.role === 'admin' && me.role !== 'admin') { App.toast('เฉพาะผู้ดูแลระบบที่แก้ไขข้อมูลของผู้ดูแลระบบได้'); return; }
      UU().sel = u.id; UU().draft = null; App.render();
      const self = u.id === me.id, d = JSON.parse(JSON.stringify(u));
      const roles = App.roles().filter(r => r.base !== 'admin' || me.role === 'admin' || u.role === 'admin'), cur = roleKey(u);
      App.modal(`<h2>แก้ไขข้อมูลผู้ใช้งาน</h2><p class="muted" style="margin-top:-8px">${H(u.name)} · รหัส ${H(u.id)}</p>
        <div class="field"><label class="f" for="ueName">ชื่อ-นามสกุล</label><input class="input" id="ueName" name="name" value="${H(u.name)}"></div>
        <div class="grid g2" style="margin-top:14px">
          <div><label class="f" for="ueEmail">อีเมล (ใช้เข้าสู่ระบบ)</label><input class="input" id="ueEmail" type="email" name="email" value="${H(u.email)}" autocomplete="off"></div>
          <div><label class="f" for="uePhone">เบอร์โทร</label><input class="input" id="uePhone" type="tel" name="phone" value="${H(u.phone || '')}"></div>
        </div>
        <div class="grid g2" style="margin-top:14px">
          <div><label class="f" for="ueRole">บทบาท</label><select class="input" id="ueRole" name="role">${roles.map(r => `<option value="${H(r.id)}" ${r.id === cur ? 'selected' : ''}>${H(r.name)}</option>`).join('')}</select></div>
          <div><label class="f" for="ueDept">แผนก</label><input class="input" id="ueDept" name="dept" value="${H(u.dept || '')}" list="ueDepts"><datalist id="ueDepts">${depts.map(x => `<option value="${H(x)}">`).join('')}</datalist></div>
        </div>
        <div class="grid g2" style="margin-top:14px">
          <div><label class="f" for="ueStatus">สถานะ</label><select class="input" id="ueStatus" name="status" ${self ? 'disabled' : ''}>${Object.entries(ST).map(([k, v]) => `<option value="${k}" ${k === u.status ? 'selected' : ''}>${v[0]}</option>`).join('')}</select></div>
          <div><label class="f">ยืนยันตัวตน 2 ขั้นตอน</label><div style="padding-top:8px">${App.sw('ยืนยันตัวตน 2 ขั้นตอน', d.twoFA, 'id="ue2fa"')}</div></div>
        </div>
        <p class="xs muted" style="margin:10px 0 0">เปลี่ยนบทบาทแล้ว สิทธิ์การใช้งานจะตั้งตามบทบาทใหม่ (ปรับรายข้อได้ที่แผงรายละเอียดผู้ใช้)</p>
        <button type="button" class="link" id="uePw" style="margin-top:12px">เปลี่ยนรหัสผ่าน…</button>
        <div class="small red" id="ueErr" style="min-height:20px;margin-top:6px" role="alert"></div>
        <div class="acts"><button class="btn ghost" data-act="closeModal">ยกเลิก</button><button class="btn red" id="ueOk">บันทึก</button></div>`, bg => {
        const err = bg.querySelector('#ueErr');
        bg.querySelector('#ue2fa').onchange = e => { d.twoFA = e.target.checked; };
        bg.querySelector('#uePw').onclick = () => { App.closeModal(); App.ACT.usResetPw(); };
        bg.querySelector('#ueOk').onclick = async e => {
          const f = App.formData(bg), btn = e.currentTarget;
          f.name = (f.name || '').trim(); f.email = (f.email || '').trim(); f.dept = (f.dept || '').trim();
          if (!f.name) { err.textContent = 'กรุณากรอกชื่อ'; return; }
          if (!/.+@.+\..+/.test(f.email)) { err.textContent = 'อีเมลไม่ถูกต้อง'; return; }
          if (Store.db.users.some(x => x.id !== u.id && x.email.toLowerCase() === f.email.toLowerCase())) { err.textContent = 'อีเมลนี้มีผู้ใช้อยู่แล้ว'; return; }
          // a new role brings that role's default permissions; same role keeps the current ones
          const r = roles.find(x => x.id === f.role) || App.roleOf(u);
          const perms = r.id === cur ? d.perms : permsOf(r);
          if (self && !perms.users) { err.textContent = 'ไม่สามารถเปลี่ยนบทบาทของตัวเองเป็นบทบาทที่ไม่มีสิทธิ์จัดการผู้ใช้ได้'; return; }
          const next = Object.assign({}, u, { name: f.name, email: f.email, phone: (f.phone || '').trim(), dept: f.dept || u.dept, status: self ? u.status : f.status, perms, twoFA: d.twoFA }); setRole(next, r);
          btn.disabled = true;
          try {
            if (g.API && g.API.online) {
              const j = await g.API.req('PUT', 'users/' + encodeURIComponent(u.id), { data: next, version: u._v || 0 });
              g.API.applyUser(j.user); Store.write();
            } else { Object.assign(u, next); Store.save(); }
          } catch (x) { err.textContent = x.message; btn.disabled = false; return; }
          App.closeModal(); UU().draft = null; App.render(); App.toast('บันทึกข้อมูลของ ' + f.name + ' แล้ว');
        };
      });
    },
    usDelete() {
      const u = Store.db.users.find(x => x.id === UU().sel), me = App.me();
      if (!u || me.role !== 'admin') { App.toast('เฉพาะผู้ดูแลระบบที่ลบบัญชีผู้ใช้ได้'); return; }
      if (u.id === me.id) { App.toast('ไม่สามารถลบบัญชีของตัวเองได้'); return; }
      App.modal(`<h2>ลบบัญชีนี้?</h2><p class="muted" style="margin-top:-8px">${H(u.name)} · ${H(u.email)}</p>
        <p class="small">ผู้ใช้นี้จะเข้าสู่ระบบไม่ได้อีกและกู้คืนไม่ได้ ส่วนใบเสนอราคาและใบฟังก์ชันที่เคยทำไว้ยังอยู่ครบ — ถ้าต้องการระงับชั่วคราว ให้ใช้ “ปิดใช้งานบัญชีนี้” แทน</p>
        <div class="acts"><button class="btn ghost" data-act="closeModal">ยกเลิก</button><button class="btn red" id="delYes">ลบบัญชี</button></div>`, bg => bg.querySelector('#delYes').onclick = async e => {
        e.currentTarget.disabled = true;
        try {
          if (g.API && g.API.online) { await g.API.req('DELETE', 'users/' + encodeURIComponent(u.id)); delete g.API.userSnap[u.id]; }
        } catch (x) { App.closeModal(); App.toast(x.message); return; }
        Store.db.users = Store.db.users.filter(x => x.id !== u.id);
        if (g.API && g.API.online) Store.write(); else Store.save();
        App.closeModal(); UU().sel = me.id; UU().draft = null; App.render(); App.toast('ลบบัญชี ' + u.name + ' แล้ว');
      });
    },
    usResetPw() {
      const u = Store.db.users.find(x => x.id === UU().sel), me = App.me();
      if (u.role === 'admin' && me.role !== 'admin') { App.toast('เฉพาะผู้ดูแลระบบที่เปลี่ยนรหัสผ่านของผู้ดูแลระบบได้'); return; }
      App.modal(`<h2>เปลี่ยนรหัสผ่าน</h2><p class="muted" style="margin-top:-8px">${H(u.name)} · ${H(u.email)}</p>
        <div class="field"><label class="f" for="cpPw">รหัสผ่านใหม่ (อย่างน้อย 6 ตัวอักษร)</label><div class="pw-wrap"><input class="input" id="cpPw" type="password" autocomplete="new-password"><button type="button" id="cpShow">แสดง</button></div></div>
        <div class="field"><label class="f" for="cpPw2">ยืนยันรหัสผ่านใหม่</label><input class="input" id="cpPw2" type="password" autocomplete="new-password"></div>
        <button type="button" class="link" id="cpGen" style="margin-top:8px">สุ่มรหัสผ่านให้</button>
        ${u.id === me.id ? '' : '<p class="small muted" style="margin:10px 0 0">ผู้ใช้คนนี้จะถูกออกจากระบบทุกเครื่อง และต้องเข้าสู่ระบบใหม่ด้วยรหัสผ่านนี้</p>'}
        <div class="small red" id="cpErr" style="min-height:20px;margin-top:6px" role="alert"></div>
        <div class="acts"><button class="btn ghost" data-act="closeModal">ยกเลิก</button><button class="btn red" id="cpOk">บันทึกรหัสผ่าน</button></div>`, bg => {
        const pw = bg.querySelector('#cpPw'), pw2 = bg.querySelector('#cpPw2'), show = bg.querySelector('#cpShow'), err = bg.querySelector('#cpErr');
        const setShown = on => { pw.type = pw2.type = on ? 'text' : 'password'; show.textContent = on ? 'ซ่อน' : 'แสดง'; };
        show.onclick = () => setShown(pw.type === 'password');
        bg.querySelector('#cpGen').onclick = () => {
          const abc = 'abcdefghjkmnpqrstuvwxyzABCDEFGHJKMNPQRSTUVWXYZ23456789', r = crypto.getRandomValues(new Uint32Array(10));
          pw.value = pw2.value = Array.from(r, x => abc[x % abc.length]).join(''); setShown(true); err.textContent = '';
        };
        bg.querySelector('#cpOk').onclick = async e => {
          const btn = e.currentTarget;
          if (pw.value.length < 6) { err.textContent = 'รหัสผ่านต้องมีอย่างน้อย 6 ตัวอักษร'; return; }
          if (pw.value !== pw2.value) { err.textContent = 'รหัสผ่านทั้งสองช่องไม่ตรงกัน'; return; }
          btn.disabled = true;
          try {
            if (g.API && g.API.online) await g.API.req('POST', 'users/' + encodeURIComponent(u.id) + '/password', { password: pw.value });
            else { u.pw = await g.hashPw(pw.value); Store.save(); }
          } catch (x) { err.textContent = x.message; btn.disabled = false; return; }
          App.closeModal(); App.toast('เปลี่ยนรหัสผ่านของ ' + u.name + ' แล้ว');
        };
      });
    },
    usInvite() {
      App.modal(`<h2>เพิ่มผู้ใช้งาน</h2>
        <div class="field"><label class="f">ชื่อ-นามสกุล</label><input class="input" name="name"></div>
        <div class="field"><label class="f">อีเมล</label><input class="input" type="email" name="email" placeholder="name@luckswangroup.com" autocomplete="off"></div>
        <div class="field"><label class="f">เบอร์โทร</label><input class="input" type="tel" name="phone"></div>
        <div class="grid g2" style="margin-top:14px"><div><label class="f">บทบาท</label><select class="input" name="role">${App.roles().filter(r => r.base !== 'admin' || App.me().role === 'admin').map(r => `<option value="${H(r.id)}">${H(r.name)}</option>`).join('')}</select></div><div><label class="f">แผนก</label><input class="input" name="dept" value="ฝ่ายขายและการตลาด"></div></div>
        <div class="grid g2" style="margin-top:14px">
          <div><label class="f" for="nuPw">รหัสผ่าน (อย่างน้อย 6 ตัวอักษร)</label><div class="pw-wrap"><input class="input" id="nuPw" name="pw" type="password" autocomplete="new-password"><button type="button" id="nuShow">แสดง</button></div></div>
          <div><label class="f" for="nuPw2">ยืนยันรหัสผ่าน</label><input class="input" id="nuPw2" name="pw2" type="password" autocomplete="new-password"></div>
        </div>
        <button type="button" class="link" id="nuGen" style="margin-top:8px">สุ่มรหัสผ่านให้</button>
        <div class="small red" id="invErr" style="min-height:20px;margin-top:6px" role="alert"></div>
        <div class="acts"><button class="btn ghost" data-act="closeModal">ยกเลิก</button><button class="btn red" id="ok">เพิ่มผู้ใช้งาน</button></div>`, bg => {
        const pw = bg.querySelector('#nuPw'), pw2 = bg.querySelector('#nuPw2'), show = bg.querySelector('#nuShow'), err = bg.querySelector('#invErr');
        const setShown = on => { pw.type = pw2.type = on ? 'text' : 'password'; show.textContent = on ? 'ซ่อน' : 'แสดง'; };
        show.onclick = () => setShown(pw.type === 'password');
        bg.querySelector('#nuGen').onclick = () => {
          const abc = 'abcdefghjkmnpqrstuvwxyzABCDEFGHJKMNPQRSTUVWXYZ23456789', r = crypto.getRandomValues(new Uint32Array(10));
          pw.value = pw2.value = Array.from(r, x => abc[x % abc.length]).join(''); setShown(true); err.textContent = '';
        };
        bg.querySelector('#ok').onclick = async e => {
          const f = App.formData(bg), btn = e.currentTarget;
          f.name = f.name.trim(); f.email = f.email.trim();
          if (!f.name || !/.+@.+\..+/.test(f.email)) { err.textContent = 'กรุณากรอกชื่อและอีเมลให้ถูกต้อง'; return; }
          if (Store.db.users.some(u => u.email.toLowerCase() === f.email.toLowerCase())) { err.textContent = 'อีเมลนี้มีอยู่แล้ว'; return; }
          if (f.pw.length < 6) { err.textContent = 'รหัสผ่านต้องมีอย่างน้อย 6 ตัวอักษร'; return; }
          if (f.pw !== f.pw2) { err.textContent = 'รหัสผ่านทั้งสองช่องไม่ตรงกัน'; return; }
          const u = makeUser(f);
          btn.disabled = true;
          try {
            if (g.API && g.API.online) {
              // create on the server directly so the password goes with it (never stored in the local cache)
              const j = await g.API.req('PUT', 'users/' + encodeURIComponent(u.id), { data: u, version: 0, password: f.pw });
              g.API.applyUser(j.user); Store.write();
            } else { u.pw = await g.hashPw(f.pw); Store.db.users.push(u); Store.save(); }
          } catch (x) { err.textContent = x.message; btn.disabled = false; return; }
          App.closeModal(); UU().sel = u.id; UU().draft = null; App.render();
          const link = location.href.split('#')[0];
          App.modal(`<h2>เพิ่ม ${H(u.name)} แล้ว</h2><p class="muted">แจ้งข้อมูลนี้ให้ผู้ใช้ และแจ้งรหัสผ่านที่ตั้งไว้แยกต่างหาก (เช่น บอกด้วยตัวเองหรือทาง LINE ส่วนตัว)</p><div class="card pad small">ลิงก์: ${H(link)}<br>อีเมล: ${H(u.email)}</div>
            <div class="acts"><a class="btn ghost" href="mailto:${encodeURIComponent(u.email)}?subject=${encodeURIComponent('บัญชีเข้าใช้ระบบฝ่ายขาย ลักษวรรณ รีสอร์ต')}&body=${encodeURIComponent('ลิงก์: ' + link + '\nอีเมล: ' + u.email + '\nรหัสผ่าน: ตามที่ผู้ดูแลระบบแจ้ง\nกรุณาเปลี่ยนรหัสผ่านหลังเข้าสู่ระบบ (เมนูรูปโปรไฟล์ → เปลี่ยนรหัสผ่าน)')}">ส่งอีเมลแจ้งผู้ใช้</a><button class="btn dark" data-act="closeModal">ปิด</button></div>`);
        };
      });
    },
    usCsv() {
      App.modal(`<h2>นำเข้าผู้ใช้จาก CSV</h2><p class="small muted">คอลัมน์: ชื่อ, อีเมล, บทบาท (sales/manager/head/acc/admin), แผนก, เบอร์โทร — แถวแรกเป็นหัวตารางได้</p>
        <input type="file" accept=".csv,text/csv" class="input" style="padding-top:10px" id="csvF"><div class="small" id="csvMsg" style="margin-top:10px"></div>
        <div class="acts"><button class="btn ghost" data-act="usCsvTpl">ดาวน์โหลดตัวอย่าง</button><button class="btn dark" data-act="closeModal">ปิด</button></div>`, bg => {
        bg.querySelector('#csvF').onchange = e => {
          const file = e.target.files[0]; if (!file) return;
          file.text().then(t => {
            const rows = U.parseCSV(t.replace(/^﻿/, '')); let n = 0, skip = 0;
            for (const r of rows) {
              const [name, email, role, dp, phone] = r.map(x => (x || '').trim());
              if (!email || !/@/.test(email) || /email|อีเมล/i.test(email)) { skip++; continue; }
              if (Store.db.users.some(u => u.email.toLowerCase() === email.toLowerCase())) { skip++; continue; }
              const rid = App.roles().find(x => x.id === role || x.name === role) || App.roles()[0];
              addUser({ name: name || email, email, role: rid.id, dept: dp || 'ฝ่ายขายและการตลาด', phone }); n++;
            }
            Store.save(); bg.querySelector('#csvMsg').textContent = `นำเข้า ${n} คน · ข้าม ${skip} แถว`; App.render();
          });
        };
      });
    },
    usCsvTpl() { U.download('users-template.csv', '﻿ชื่อ,อีเมล,บทบาท,แผนก,เบอร์โทร\nสมหญิง ใจดี,somying@luckswangroup.com,sales,ฝ่ายขายและการตลาด,081-000-0000\n', 'text/csv'); }
  });
  function makeUser(f) {
    const ids = Store.db.users.map(u => parseInt(u.id.slice(1), 10) || 0);
    const r = App.roles().find(x => x.id === f.role) || App.roles()[0];
    const u = { id: 'u' + (Math.max(0, ...ids) + 1), name: f.name, email: f.email, dept: f.dept, status: 'invited', phone: f.phone || '', lastLogin: null,
      perms: permsOf(r), twoFA: false, pw: null };
    setRole(u, r); return u;
  }
  /* ---------- adding and renaming roles (admin) ---------- */
  function saveRoles(fn) {
    const s = Store.db.settings || (Store.db.settings = {}), st = JSON.parse(JSON.stringify(s.roles || {}));
    st.names = st.names || {}; st.custom = st.custom || [];
    fn(st); s.roles = st; Store.save();
  }
  const hiddenOf = r => { const v = (((Store.db.settings || {}).roles || {}).views || {})[r ? r.id : ''] || []; return Array.isArray(v) ? v : []; };
  function roleForm(r) {
    const isNew = !r, base = r ? r.base : 'sales', perms = r ? r.perms : D.ROLE_PERMS.sales;
    App.modal(`<h2>${isNew ? 'เพิ่มบทบาทใหม่' : 'แก้ไขบทบาท'}</h2>
      <div class="field"><label class="f" for="rlName">ชื่อบทบาท</label><input class="input" id="rlName" maxlength="40" value="${H(r ? r.name : '')}" placeholder="เช่น พนักงานต้อนรับ"></div>
      ${!r || r.custom ? `<div class="field"><label class="f" for="rlBase">ระดับสิทธิ์ของระบบ</label><select class="input" id="rlBase">${D.ROLES.map(x => `<option value="${x.id}" ${x.id === base ? 'selected' : ''}>เทียบเท่า ${H(App.roles().find(y => y.id === x.id).name)}</option>`).join('')}</select>
        <div class="xs muted" style="margin-top:4px">ใช้กำหนดสิ่งที่ระบบอนุญาตตามตำแหน่ง เช่น การอนุมัติ การลบข้อมูล</div></div>
      <div class="small muted" style="margin:12px 0 4px">สิทธิ์เริ่มต้นของบทบาทนี้</div>
      ${D.PERMS.map(p => `<label class="perm" style="cursor:pointer"><span>${H(p.name)}</span><input type="checkbox" class="rl-perm" value="${p.id}" ${perms.includes(p.id) ? 'checked' : ''}></label>`).join('')}` : '<div class="xs muted">บทบาทหลักของระบบ เปลี่ยนชื่อและหมวดหมู่ที่มองเห็นได้</div>'}
      <div class="small muted" style="margin:14px 0 4px">หมวดหมู่ที่มองเห็น</div>
      <div id="rlViewsBox">${App.NAV.map(([id, label]) => `<label class="perm" style="cursor:pointer"><span>${H(label)}${id === 'home' ? ' <span class="xs muted">(เห็นเสมอ)</span>' : id === 'dash' ? ' <span class="xs muted">(เฉพาะผู้ดูแลระบบ)</span>' : ''}</span><input type="checkbox" class="rl-view" value="${id}" ${id === 'home' ? 'checked disabled' : hiddenOf(r).includes(id) ? '' : 'checked'}></label>`).join('')}</div>
      <div class="xs muted" id="rlViewsAdmin" style="margin-top:4px">${base === 'admin' && (!r || r.custom || r.id === 'admin') ? 'บทบาทระดับผู้ดูแลระบบเห็นทุกหมวดหมู่เสมอ' : 'หมวดหมู่ที่ไม่ได้ติ๊กจะไม่แสดงในเมนูของบทบาทนี้ และเปิดผ่านลิงก์ไม่ได้'}</div>
      <div class="small red" id="rlErr" style="min-height:20px;margin-top:6px" role="alert"></div>
      <div class="acts">${r && r.custom ? '<button class="btn ghost red" id="rlDel" style="margin-right:auto">ลบบทบาท</button>' : ''}<button class="btn ghost" data-act="closeModal">ยกเลิก</button><button class="btn red" id="rlOk">${isNew ? 'เพิ่มบทบาท' : 'บันทึก'}</button></div>`, bg => {
      const err = bg.querySelector('#rlErr');
      bg.querySelector('#rlOk').onclick = () => {
        const name = bg.querySelector('#rlName').value.trim();
        if (!name) { err.textContent = 'กรุณากรอกชื่อบทบาท'; return; }
        if (App.roles().some(x => x.name === name && (!r || x.id !== r.id))) { err.textContent = 'มีบทบาทชื่อนี้อยู่แล้ว'; return; }
        const baseSel = bg.querySelector('#rlBase'), ps = [...bg.querySelectorAll('.rl-perm:checked')].map(x => x.value);
        const hide = [...bg.querySelectorAll('.rl-view:not(:checked)')].map(x => x.value).filter(x => x !== 'home');
        let newId = '';
        saveRoles(st => {
          st.views = st.views || {};
          if (isNew) { newId = 'r_' + Math.random().toString(36).slice(2, 10); st.custom.push({ id: newId, name, base: baseSel.value, perms: ps }); }
          else if (r.custom) Object.assign(st.custom.find(x => x.id === r.id) || {}, { name, base: baseSel.value, perms: ps });
          else st.names[r.id] = name;
          const key = isNew ? newId : r.id;
          if (hide.length) st.views[key] = hide; else delete st.views[key];
        });
        // people on an edited added role follow its new level and get its permissions (ones the role no longer has are taken away;
        // anything else given to one person by hand stays)
        if (r && r.custom) Store.db.users.filter(u => u.roleId === r.id).forEach(u => {
          u.role = baseSel.value; u.perms = Object.assign({}, u.perms);
          for (const p of D.PERMS) { if (ps.includes(p.id)) u.perms[p.id] = true; else if ((r.perms || []).includes(p.id)) u.perms[p.id] = false; }
        });
        if (r && r.custom) Store.save();
        App.closeModal(); UU().draft = null; App.render(); App.toast(isNew ? 'เพิ่มบทบาท ' + name + ' แล้ว' : 'บันทึกบทบาทแล้ว');
      };
      const del = bg.querySelector('#rlDel');
      if (del) del.onclick = () => {
        const n = Store.db.users.filter(u => u.roleId === r.id).length;
        if (n) { err.textContent = `มีผู้ใช้ ${n} คนอยู่ในบทบาทนี้ — เปลี่ยนบทบาทของผู้ใช้ก่อนจึงจะลบได้`; return; }
        App.confirm('ลบบทบาท ' + r.name + '?', () => { saveRoles(st => { st.custom = st.custom.filter(x => x.id !== r.id); if (st.views) delete st.views[r.id]; }); if (UU().role === r.id) UU().role = 'all'; App.render(); App.toast('ลบบทบาทแล้ว'); }, 'ลบ');
      };
    });
  }
  Object.assign(App.ACT, {
    roleAdd() { if (App.me().role !== 'admin') return; roleForm(null); },
    roleEdit() {
      if (App.me().role !== 'admin') return;
      const roles = App.roles();
      App.modal(`<h2>แก้ไขบทบาท</h2><p class="muted" style="margin-top:-8px">เลือกบทบาทที่ต้องการแก้ไขชื่อ</p>
        <div class="role-list">${roles.map(r => `<button class="pick" data-act="roleOpen" data-v="${H(r.id)}"><span><b style="font-weight:500">${H(r.name)}</b><br><span class="xs muted">${r.custom ? 'บทบาทที่เพิ่ม · เทียบเท่า ' + H(roles.find(x => x.id === r.base).name) : 'บทบาทหลักของระบบ'} · ${Store.db.users.filter(u => roleKey(u) === r.id).length} คน</span></span><span class="muted">✎</span></button>`).join('')}</div>
        <div class="acts"><button class="btn ghost" data-act="roleAdd">＋ เพิ่มบทบาทใหม่</button><button class="btn dark" data-act="closeModal">ปิด</button></div>`);
    },
    roleOpen(el) { const r = App.roles().find(x => x.id === el.dataset.v); if (r) roleForm(r); }
  });
  function addUser(f) { const u = makeUser(f); Store.db.users.push(u); return u; }
  // breakfasts typed over the calculated number (settings.bkf[site][date]; blank = calculated again)
  App.CHG.fcBkf = el => {
    const st = Store.db.settings || (Store.db.settings = {}), site = App.site() || 'resort', v = String(el.value).replace(/[^\d]/g, '');
    const all = Object.assign({}, st.bkf), m = Object.assign({}, all[site]);
    if (v === '') delete m[el.dataset.d]; else m[el.dataset.d] = Number(v);
    all[site] = m; st.bkf = all; Store.save(); App.render();
  };
  Object.assign(App.CHG, {
    btRen(el) {
      const k = el.dataset.k, v = String(el.value).trim().replace(/\s+/g, ' ').slice(0, 60), list = btList(k), x = list.find(o => o.id === el.dataset.v), ui = App.state.ui.beo;
      if (!x || v === x.name) return;
      if (!v || list.some(o => o !== x && o.name === v)) { ui.btMsg = v ? '!มีชื่อนี้อยู่แล้ว' : '!กรุณากรอกชื่อ'; App.render(); return; }
      btSave(k, list.map(o => o === x ? { id: o.id, name: v } : o)); ui.btMsg = 'แก้ชื่อเป็น ' + v + ' แล้ว'; App.render();
    }
  });
  Object.assign(App.CHG, {
    usQ(el) { UU().q = el.value; UU().page = 1; App.render(); },
    usDept(el) { UU().draft.dept = el.value; },
    usPerm(el) { UU().draft.perms[el.dataset.p] = el.checked; }
  });
})(window);
