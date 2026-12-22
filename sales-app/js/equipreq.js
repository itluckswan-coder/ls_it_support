/* Luck Swan Sales — ใบเบิกอุปกรณ์งานเลี้ยง (owner, 17 Dec 2026): the equipment the banquet team draws from the store for one
 * meal of a function sheet, worked out from the meal on the quotation (guests, tables, the dishes the customer picked) with
 * the formulas of the hotel's banquet calculator. One requisition per meal: b.reqs["<food line id>:<day>"], kept outside the
 * sheet's approval (worker: beoContent). The equipment each food category needs per table is set by the hotel itself
 * (settings.equip). A department head approves it in the app (req.ok, with the list frozen in req.snap) and it prints on A4
 * with tick boxes and signature lines.
 * Who: App.canPlan (admins, sales, F&B / banquet staff); approve: admin, sales manager, or a head of F&B / banquet. */
(function (g) {
  'use strict';
  const { U, App, Store } = g, D = g.DATA, H = U.esc;
  const up = n => Math.ceil(n - 1e-9);
  const num = (v, d) => { if (v == null || v === '') return d; const n = Number(String(v).replace(/,/g, '')); return Number.isFinite(n) ? n : d; };

  /* ---------- who ---------- */
  const can = me => !!App.canPlan && App.canPlan(me);
  const canOk = me => { me = me === undefined ? App.me() : me; if (!me) return false; if (me.role === 'admin' || me.role === 'manager') return true; const d = App.userDept ? App.userDept(me) : null; return me.role === 'head' && (d === 'banquet' || d === 'kitchen'); };
  App.canReq = can; App.canReqOk = canOk;

  /* ---------- equipment per food category (settings.equip) ---------- */
  // items: [name, qty, unit, per bundle (0 = none), per: 't' table | 'p' seat]
  const CATS_DEFAULT = [
    { id: 'rice', n: 'ข้าว (ทุกเมนูโต๊ะ)', all: true, key: [], items: [['โบว์ข้าว', 1, 'ใบ', 0, 't'], ['ฝาโบว์ข้าว', 1, 'ฝา', 0, 't'], ['ทัพพี', 1, 'อัน', 0, 't']] },
    { id: 'soup', n: 'ประเภทแกง หรือ ซุป', key: ['แกง', 'ซุป', 'ต้ม'], items: [['หม้อไฟ', 1, 'ชุด', 0, 't'], ['จานรอง', 1, 'ใบ', 0, 't'], ['แอลกอฮอล์จุดไฟ', 1, 'ก้อน', 0, 't'], ['กระบวยตักแกงเล็ก', 1, 'อัน', 0, 't']],
      ex: [{ w: 'แกงจืด', items: [['ถ้วยเรือ', 1, 'ใบ', 0, 't'], ['กระบวยตักแกงเล็ก', 1, 'อัน', 0, 't']] }] },
    { id: 'fry', n: 'ประเภทผัด', key: ['ผัด'], items: [['จานเหลี่ยม', 1, 'ใบ', 0, 't'], ['ช้อนกลางเล็ก', 1, 'คัน', 10, 't']],
      ex: [{ w: 'เต้าหู้ทรงเครื่อง', items: [['ถ้วยเรือ', 1, 'ใบ', 0, 't'], ['ช้อนกลางเล็ก', 1, 'คัน', 10, 't']] }] },
    { id: 'egg', n: 'ประเภทไข่', key: ['ไข่'], items: [['จานเหลี่ยม', 1, 'ใบ', 0, 't'], ['ช้อนกลางเล็ก', 1, 'คัน', 10, 't']] },
    { id: 'chili', n: 'ประเภทน้ำพริก (เสิร์ฟพร้อมผักลวก/ผักสด/ผักทอด)', key: ['น้ำพริก', 'หลน'], items: [['ถ้วยน้ำจิ้มเหลี่ยม', 1, 'ใบ', 0, 't'], ['จานผัก', 1, 'ใบ', 0, 't'], ['ช้อนกาแฟ', 1, 'คัน', 10, 't']] },
    { id: 'yum', n: 'ประเภทยำ หรือ ลาบ หรือ ทอด', key: ['ยำ', 'ลาบ', 'ทอด'], items: [['จานเหลี่ยม', 1, 'ใบ', 0, 't'], ['ช้อนกลางเล็ก', 1, 'คัน', 10, 't']],
      ex: [{ w: 'ยำปลาดุกฟู', items: [['จานเหลี่ยม', 1, 'ใบ', 0, 't'], ['ช้อน', 2, 'คัน', 10, 't'], ['ส้อม', 1, 'คัน', 10, 't'], ['ถ้วยน้ำราด', 1, 'ใบ', 0, 't']] }] },
    { id: 'fish', n: 'ประเภทปลา', key: ['ปลา'], items: [['หม้อไฟปลา', 1, 'ชุด', 0, 't'], ['จานรอง', 1, 'ใบ', 0, 't'], ['ช้อนกลางเล็ก', 1, 'คัน', 10, 't']] },
    { id: 'sweet', n: 'ประเภทของหวาน', key: ['หวาน', 'ผลไม้'], items: [['ถ้วยของหวาน', 1, 'ใบ', 0, 'p'], ['ช้อนของหวาน', 1, 'คัน', 10, 'p']],
      ex: [{ w: 'ผลไม้', items: [['จานเหลี่ยมใหญ่', 1, 'ใบ', 0, 't'], ['ส้อมใหญ่', 10, 'อัน', 10, 't']] }] }
  ];
  const clone = x => JSON.parse(JSON.stringify(x));
  const cats = () => { const e = Store.db.settings && Store.db.settings.equip; return e && Array.isArray(e.cats) ? e.cats : CATS_DEFAULT; };
  const has = (txt, w) => !!w && String(txt || '').toLowerCase().includes(String(w).toLowerCase());
  // the category of a group of dishes (a picked menu's group name) or, for a set menu, of one dish
  // a dish group named as a category (brackets and spaces aside, e.g. "ประเภทน้ำพริก (เสิร์ฟพร้อม…)") is that category, else keywords
  const nk = s => String(s || '').replace(/\([^)]*\)/g, '').replace(/\s+/g, '').toLowerCase();
  const catOf = txt => { const l = cats().filter(c => !c.all), k = nk(txt); return (k && l.find(c => nk(c.n) === k)) || l.find(c => (c.key || []).some(w => has(txt, w))); };

  /* ---------- the meals of a function sheet ---------- */
  const isBreak = (i, f) => (f && f.cat === 'coffee') || /coffee|เบรก|อาหารว่าง/i.test(i.name + ' ' + (i.desc || ''));
  function meals(b) {
    const q = App.beoQuote(b); if (!q) return [];
    const out = [];
    for (const i of q.items || []) {
      if (i.sec !== 'food' || i.free && !i.q1) continue;
      const f = D.FOOD.find(x => x.id === i.ref);
      if (f && f.unit === 'งาน') continue; // e.g. พิธีเช้า: a set-up, not a meal
      if (f && f.cat === 'package') { pkgMeals(q, i, f).forEach(x => out.push(x)); continue; }
      // a menu served by the table (tbl, or priced per table like a Chinese table) is a table set-up
      const fmt = i.tbl || /โต๊ะ/.test((f && f.unit) || i.u1 || '') ? 'A' : isBreak(i, f) ? 'C' : 'B';
      const sch = (i.sched || []).length ? i.sched : [{ day: 1 }];
      // one requisition per serving: the line and the serving's place in its schedule (two breaks on one day are two)
      sch.forEach((s, n) => {
        const day = Number(s.day) || 1, date = q.start ? U.addDays(q.start, day - 1) : '';
        out.push({ key: i.id + ':' + n, i, f, fmt, day, date, start: s.start || '', end: s.end || '', place: s.place || '' });
      });
    }
    return out.sort((a, x) => (a.date + a.start).localeCompare(x.date + x.start));
  }
  // a seminar package line: its coffee breaks and meals (D.FOOD items "Coffee break 4 มื้อ", "Thai Lunch 2 มื้อ"…), spread over
  // the package's days ("2 วัน 1 คืน") in order; the guests are the line's quantity
  function pkgMeals(q, i, f) {
    const qd = q.start ? U.daysOf(q.start, q.end).length : 1, pd = Number((/(\d+)\s*วัน/.exec(f.sub || '') || [])[1]) || qd, days = Math.max(1, Math.min(pd, qd || pd));
    const out = []; let n = 0;
    for (const x of f.items || []) {
      const t = String(x.name || ''), fmt = /coffee|เบรก|อาหารว่าง/i.test(t) ? 'C' : /lunch|dinner|อาหารกลางวัน|อาหารเย็น|อาหารค่ำ|มื้อ/i.test(t + ' ' + (x.unit || '')) ? 'B' : null;
      if (!fmt) continue;
      const times = Math.max(1, Number(x.qty) || 1);
      for (let j = 0; j < times; j++) {
        const day = Math.floor(j * days / times) + 1, date = q.start ? U.addDays(q.start, day - 1) : '';
        out.push({ key: i.id + ':p' + n++, i, f, fmt, day, date, start: '', end: '', place: '', name: t + (times > 1 ? ' (' + (j + 1) + '/' + times + ')' : '') + ' · ' + i.name });
      }
    }
    return out;
  }
  const mName = m => m.name || m.i.name;
  // the format typed on the requisition (a Thai lunch can be served by the table or as a buffet) over the guessed one
  const withFmt = (m, r) => r && r.fmt && r.fmt !== m.fmt && FMT[r.fmt] ? Object.assign({}, m, { fmt: r.fmt, fmt0: m.fmt }) : m;
  const mealOf = (b, k) => { const m = meals(b).find(x => x.key === k); return m && withFmt(m, reqOf(b, k)); };
  const FMT = { A: 'โต๊ะจีน / เซตลงโต๊ะ', B: 'ไลน์บุฟเฟ่ต์', C: 'ชุดเบรกประชุม' };
  // dishes of a table menu: what the customer picked (by group), else the set menu's own list
  function dishesOf(m) {
    const i = m.i, f = m.f || {};
    if (Array.isArray(i.pick) && i.pick.some(x => x && x[1] && x[1].length)) return i.pick.filter(x => x && x[1] && x[1].length).flatMap(([grp, ds]) => ds.map(d => ({ d, grp })));
    return (Array.isArray(f.items) ? f.items.map(D.itemText) : f.feat || []).filter(Boolean).map(d => ({ d, grp: '' }));
  }
  // auto values from the quotation
  function guestsOf(m) {
    const i = m.i;
    if (i.tbl) return Number(i.tbl.pax) || (Number(i.q1) || 1) * (Number(i.tbl.base) || 8);
    if (/โต๊ะ/.test((m.f && m.f.unit) || i.u1 || '')) { const s = /(\d+)\s*(?:ท่าน|คน|ที่)/.exec(i.name + ' ' + ((m.f && m.f.name) || '')); return (Number(i.q1) || 1) * (s ? Number(s[1]) : 10); }
    return Number(i.q1) || 0;
  }
  function autoOf(m) {
    const i = m.i;
    if (m.fmt === 'A' && m.fmt0) { const g = guestsOf(m); return { g, seats: 10, tables: up(g / 10) }; }
    // a table menu: tbl.pax guests in all at q1 tables of tbl.base seats; a menu priced per table: q1 tables of the
    // seats in its name ("(10 ท่าน)"), else 10
    if (m.fmt === 'A') {
      const tables = Math.max(1, Number(i.q1) || 1);
      if (i.tbl) { const seats = Number(i.tbl.base) || 8; return { g: Number(i.tbl.pax) || tables * seats, seats, tables }; }
      const s = /(\d+)\s*(?:ท่าน|คน|ที่)/.exec(i.name + ' ' + ((m.f && m.f.name) || '')), seats = s ? Number(s[1]) : 10;
      return { g: tables * seats, seats, tables };
    }
    return { g: guestsOf(m), seats: 8 };
  }
  // the inputs: typed values over the auto ones
  function inputs(m, r) {
    const a = autoOf(m), v = r || {};
    const g = Math.max(0, Math.round(num(v.g, a.g))), seats = Math.max(1, Math.round(num(v.seats, a.seats)));
    return { a, g, seats, bf: Math.max(0, Math.min(100, num(v.bf, 10))) / 100, dishes: Math.max(1, Math.round(num(v.dishes, 3))), menus: Math.max(1, Math.round(num(v.menus, 5))),
      seatSet: v.seatSet !== false, byDish: !!v.byDish, tables: v.g == null && v.seats == null && a.tables ? a.tables : up(g / seats) };
  }

  /* ---------- the calculation (the hotel's banquet calculator) ---------- */
  // the spare margins (spare % on place settings, soup bowls × 1.2, soft drinks + 10%, 4 extra spoons) are switched off for
  // now (owner, 22 Dec 2026): set SPARE to true to bring them and the "เผื่อสำรอง %" box back
  const SPARE = false;
  // a number typed on a row (r.q) is kept by its group (without the counts in the title), item and unit
  const qKey = (t, it) => String(t).replace(/^\d+\. /, '').replace(/ \([^()]*\)$/, '') + '|' + it[0] + '|' + it[2];
  function calc(b, m, r, spare) {
    if (spare === undefined) spare = SPARE;
    const x = inputs(m, r), g = x.g; if (!spare) x.bf = 0;
    const more = (n, k) => spare ? up(n * k) : n, setsU = spare ? 'ชุด (เผื่อ ' + Math.round(x.bf * 100) + '%)' : 'ชุด';
    const sets = up(g * (1 + x.bf)), T = x.tables, groups = [], miss = [];
    let sum = [];
    const row = (n, q, u, bs, note, bw) => [n, q, u, bs || 0, note || '', bw || ''];
    if (m.fmt === 'A') {
      sum = [['จำนวนแขก', g, 'คน'], ['จำนวนโต๊ะ', T, 'โต๊ะ (' + x.seats + ' ที่นั่ง)'], ['ชุดประจำที่นั่ง', sets, setsU], ['พนักงานเสิร์ฟ', up(g / 50), 'คน (1 คน/50 แขก)']];
      groups.push(['ชุดอุปกรณ์ประจำที่นั่ง (× ' + sets + ' ชุด)', [row('จานข้าว', sets, 'ใบ'), row('ช้อน', sets, 'คัน', 10), row('ส้อม', sets, 'คัน', 10), row('ถ้วยแบ่งซุป', sets, 'ใบ'), row('ช้อนซุปขาว', sets, 'คัน', 10), row('แก้วน้ำ', sets, 'ใบ')]]);
      groups.push(['อุปกรณ์กลางโต๊ะ (' + T + ' โต๊ะ)', [row('แป้นหมุน', T, 'ชุด', 0, '1 ชุด/โต๊ะ'), row('กล่องทิชชู่', T, 'กล่อง', 0, '1 กล่อง/โต๊ะ'), row('ไม้จิ้มฟัน', T, 'ชุด', 0, '1 ชุด/โต๊ะ'), row('ป้ายเมนูวางโต๊ะ', T, 'อัน', 0, '1 อัน/โต๊ะ'), row('ป้ายเลขโต๊ะ', T, 'อัน', 0, '1 อัน/โต๊ะ')]]);
      // what each dish needs: its category's list (or an exception for that dish); the rice set goes with every table menu
      const per = []; // [dish label, items]
      cats().filter(c => c.all).forEach(c => per.push([c.n, c.items || []]));
      for (const { d, grp } of dishesOf(m)) {
        const c = catOf(grp) || catOf(d);
        if (!c) { miss.push(d); continue; }
        const ex = (c.ex || []).find(e => has(d, e.w));
        per.push([d, (ex || c).items || []]);
      }
      const qty = it => (Number(it[1]) || 0) * (it[4] === 'p' ? sets : T);
      const unitTxt = it => (Number(it[1]) || 0) + ' ' + it[2] + (it[4] === 'p' ? '/ที่นั่ง' : '/โต๊ะ');
      const tray = row('ถาดอาหารเสิร์ฟ', up(T / 4), 'อัน', 0, '1 อัน/พนักงานเสิร์ฟ (1 คนดูแล 4 โต๊ะ)');
      if (x.byDish) {
        per.forEach(([d, items]) => groups.push([d + ' (× ' + T + ' โต๊ะ)', items.map(it => row(it[0], qty(it), it[2], it[3], unitTxt(it)))]));
        groups.push(['อุปกรณ์เสิร์ฟส่วนกลาง', [tray]]);
      } else {
        const agg = {}, order = [];
        per.forEach(([d, items]) => items.forEach(it => {
          const k = it[0] + '|' + it[2] + '|' + (it[4] || 't');
          if (!agg[k]) { agg[k] = { it, q: 0, per: 0, from: [] }; order.push(k); }
          agg[k].q += qty(it); agg[k].per += Number(it[1]) || 0; agg[k].from.push(d);
        }));
        const rows = order.map(k => { const a = agg[k]; return row(a.it[0], a.q, a.it[2], a.it[3], a.per + ' ' + a.it[2] + (a.it[4] === 'p' ? '/ที่นั่ง' : '/โต๊ะ') + ' · ' + a.from.join(', ')); });
        rows.push(tray);
        groups.push(['ภาชนะ & อุปกรณ์ตักตามเมนู (' + T + ' โต๊ะ)', rows]);
      }
      groups.push(['เครื่องดื่ม Softdrink & น้ำแข็ง', [
        row('น้ำเปล่า', g, 'ขวด', 12, 'คนละ 1 ขวด — เซตโต๊ะ 4 ขวด/โต๊ะ (' + T * 4 + ' ขวด) · สำรองเติม ' + Math.max(0, g - T * 4) + ' ขวด', 'แพ็ก'),
        row('โซดา', g, 'ขวด', 24, 'คนละ 1 ขวด — เซตโต๊ะ 4 ขวด/โต๊ะ (' + T * 4 + ' ขวด) · สำรองเติม ' + Math.max(0, g - T * 4) + ' ขวด', 'แพ็ก'),
        row('โค้ก', more(T * 2, 1.1), 'ขวด', 6, '2 ขวด/โต๊ะ (' + T * 2 + ' ขวด)' + (spare ? ' + เผื่อ 10%' : ''), 'แพ็ก'),
        row('น้ำส้ม', more(T * 2, 1.1), 'ขวด', 6, '2 ขวด/โต๊ะ (' + T * 2 + ' ขวด)' + (spare ? ' + เผื่อ 10%' : ''), 'แพ็ก'),
        row('รถเข็นบาร์น้ำ', up(T / 2), 'คัน', 0, '1 คัน ใช้งาน 2 โต๊ะ'),
        row('ถังน้ำแข็ง', up(T * 1.5), 'ถัง', 0, '1.5 ถัง/โต๊ะ (เผื่อแช่เบียร์/ไวน์)'),
        row('น้ำแข็งกระสอบ (หลอดใหญ่)', up(g / 20), 'กระสอบ', 0, '1 กระสอบ ต่อแขก 20 คน')]]);
    } else if (m.fmt === 'B') {
      sum = [['จำนวนแขก', g, 'คน'], ['ถาดอุ่นอาหาร', x.dishes, 'ใบ'], ['ถ้วยแบ่งซุป', more(g, 1.2), 'ใบ'], ['พนักงานเสิร์ฟ', up(g / 50), 'คน (1 คน/50 แขก)']];
      groups.push(['อุปกรณ์ไลน์อาหาร', [row('ถาดอุ่นอาหาร Full-Size (Chafing Dish)', x.dishes, 'ใบ', 0, '1 ใบ/กับข้าว 1 อย่าง'), row('แอลกอฮอล์ก้อน', x.dishes * 2, 'ก้อน', 0, '2 ก้อน/ถาด'),
        row('ถาดหลุมซุปทรงลึก', 1, 'ชุด', 0, '1 ชุด/ไลน์'), row('กระบวยตักซุป', 2, 'อัน', 0, '2 อัน/ชุดซุป'), row('ถ้วยแบ่งซุป', more(g, 1.2), 'ใบ', 0, spare ? 'จำนวนแขก × 1.2' : '1 ใบ/คน')]]);
      groups.push(['อุปกรณ์ตัก & ป้ายเมนู (' + x.menus + ' เมนู)', [row('ช้อนกลาง / ที่คีบ', x.menus * 2 + (spare ? 4 : 0), 'อัน', 10, '2 อัน/เมนู' + (spare ? ' + สำรอง 4 อัน' : '')), row('ป้ายชื่อเมนูอะคริลิก', x.menus, 'อัน', 0, '1 อัน/เมนู')]]);
      if (x.seatSet) groups.push(['ชุดอุปกรณ์ประจำที่นั่ง (× ' + sets + ' ชุด)', [row('จานอาหาร', sets, 'ใบ'), row('ช้อน', sets, 'คัน', 10), row('ส้อม', sets, 'คัน', 10), row('แก้วน้ำ', sets, 'ใบ')]]);
    } else {
      sum = [['จำนวนแขก', g, 'คน'], ['ชุดเบรก', sets, setsU], ['ขนมเบรก', sets * 2, 'ชิ้น'], ['หม้อต้มน้ำร้อน', up(g / 50), 'หม้อ']];
      groups.push(['ชุดเบรกต่อคน (× ' + sets + ' ชุด)', [row('จานสี่เหลี่ยมจัตุรัส', sets, 'ใบ'), row('ถ้วยกาแฟขาว', sets, 'ใบ'), row('ช้อนกาแฟ', sets, 'คัน', 10), row('กระดาษรองขนมโลโก้โรงแรม', sets, 'แผ่น'), row('กระดาษทิชชู่รองแก้ว', sets, 'แผ่น')]]);
      groups.push(['เครื่องปรุง & ขนม', [row('ซองครีมเทียม', sets, 'ซอง', 0, '1 ซอง/ชุด'), row('ซองน้ำตาลทราย', sets, 'ซอง', 0, '1 ซอง/ชุด'), row('ขนมเบรก', sets * 2, 'ชิ้น', 0, '2 ชิ้น/ชุด')]]);
      groups.push(['อุปกรณ์ส่วนกลาง', [row('หม้อต้มน้ำร้อนสเตนเลส', up(g / 50), 'หม้อ', 0, '1 หม้อ/50 คน')]]);
    }
    // numbers typed over the calculated ones; the calculated one stays in the row's 7th place for "↺"
    const typed = (r && r.q) || {};
    groups.forEach(([t, rows]) => rows.forEach(it => { const v = typed[qKey(t, it)]; if (v != null && v !== it[1]) { it[6] = it[1]; it[1] = v; } }));
    const stAt = {}; // group index → the station's place in r.st and its rows' places: those numbers live in the station itself
    for (const [si, st] of ((r && r.st) || []).entries()) {
      const its = (st.it || []).map((it, ii) => [it, ii]).filter(([it]) => String(it[0] || '').trim() && num(it[1], 0) > 0);
      if (its.length) stAt[groups.length] = [si, its.map(z => z[1])];
      const rows = its.map(([it]) => row(String(it[0]).trim(), Math.ceil(num(it[1], 0)), String(it[2] || '').trim() || 'ชิ้น', Math.round(num(it[3], 0))));
      if (rows.length) groups.push([(st.n || '').trim() || 'ซุ้มอาหาร', rows]);
    }
    return { x, sum, groups: groups.map((gr, n) => [(n + 1) + '. ' + gr[0], gr[1]]), miss, stAt };
  }
  // an approved requisition prints and shows the list as it was approved
  // (one approved while the spare margins were on keeps its summary numbers too)
  function listOf(b, m, r) {
    if (!(r && r.ok && r.snap)) return calc(b, m, r);
    const c = calc(b, m, r), old = calc(b, m, r, true), is = z => JSON.stringify(z.groups) === JSON.stringify(r.snap);
    return Object.assign(!is(c) && is(old) ? old : c, { groups: r.snap });
  }
  const tickKey = (gi, it) => gi + ':' + it[0];
  const bundle = (q, bs, unit, bw) => { if (!(bs > 0 && q > 0)) return ''; const nb = up(q / bs), rem = q % bs; bw = bw || 'มัด'; return `<b>${nb}</b> ${bw}<small>${bw}ละ ${bs} ${H(unit)}${rem ? ' · เบิกเต็ม ' + nb * bs : ''}</small>`; };

  /* ---------- state ---------- */
  const curB = () => Store.db.beos.find(b => b.id === App.state.params[0]);
  const reqOf = (b, k) => (b.reqs || {})[k];
  const status = r => !r ? ['ยังไม่ทำ', 'n'] : r.ok ? ['อนุมัติแล้ว', 'ok'] : ['รออนุมัติ', 'w'];
  function setReq(fn, opts) {
    const b = curB(), k = App.state.params[1]; if (!b || !k || !can()) return;
    const me = App.me(), old = reqOf(b, k), r = old ? clone(old) : {};
    fn(r);
    if (!(opts && opts.tick)) {
      // a change to what is drawn: approval again (ticking boxes is not)
      if (!(opts && opts.ok)) { delete r.ok; delete r.snap; }
      r.by = me.id; r.byName = me.name; r.at = U.nowTH();
    }
    b.reqs = Object.assign({}, b.reqs, { [k]: r });
    Store.save();
    if (!(opts && opts.later)) { App.render(); return; }
    // typing down the list: draw once the next box has the focus, then give it back
    setTimeout(() => {
      const a = document.activeElement, id = a && a.id, tick = a && a.dataset.change === 'rqTick' ? a.dataset.k : null;
      App.render();
      const n = id ? document.getElementById(id) : tick && [...document.querySelectorAll('[data-change=rqTick]')].find(z => z.dataset.k === tick);
      if (n) { n.focus({ preventScroll: true }); if (n.classList.contains('rq-q')) n.select(); }
    }, 0);
  }
  const ui = () => App.state.ui.req || (App.state.ui.req = {});

  // Enter goes to the next number down the list (Shift + Enter: up)
  document.addEventListener('keydown', e => {
    if (e.key !== 'Enter' || !e.target.classList || !e.target.classList.contains('rq-q')) return;
    e.preventDefault();
    const l = [...document.querySelectorAll('.rq-q')], n = l[l.indexOf(e.target) + (e.shiftKey ? -1 : 1)];
    if (n) { n.focus(); n.select(); } else e.target.blur();
  });

  /* ---------- the page ---------- */
  const unitL = u => g.I18N && g.I18N.lang !== 'th' && g.I18N.reqUnit ? g.I18N.reqUnit(u, g.I18N.lang) : u;
  const dt = s => s ? U.fmtD(s) : '';
  const fn = b => (App.fnNo && App.fnNo(b)) || b.id;
  function paper(b, q, m, r, c) {
    const ok = r && r.ok;
    return `<div class="rq-paper" id="rqPaper">
  <div class="rq-ph"><div><h2>ใบเบิกอุปกรณ์งานเลี้ยง</h2><div class="rq-ps">${H(App.prop(App.siteOfQ(q)).th)} · แผนกจัดเลี้ยง</div></div>
    <div class="rq-pr">ใบฟังก์ชัน ${H(fn(b))}<br>พิมพ์ ${dt(U.today())}</div></div>
  <div class="rq-meta"><span><b>งาน:</b> ${H(q.title || '')}${q.client && q.client !== q.title ? ' · ' + H(q.client) : ''}</span><span><b>วันที่:</b> ${dt(m.date)}${m.start ? ' · ' + H(m.start) + 'น.' : ''}</span><span><b>ห้อง:</b> ${H(m.place || roomTxt(b, q) || '..................')}</span>
    <span><b>มื้อ:</b> ${H(mName(m))}</span><span><b>รูปแบบ:</b> ${FMT[m.fmt]}</span><span><b>แขก:</b> ${c.x.g} คน${m.fmt === 'A' ? ' · ' + c.x.tables + ' โต๊ะ' : ''}</span>
    <span><b>ผู้เบิก:</b> ${H((r && r.byName) || '..................')}</span></div>
  ${c.groups.map(([t, rows]) => `<table class="rq-t"><caption>${H(t)}</caption><thead><tr><th class="ck">✓</th><th>รายการ</th><th class="n">จำนวน</th><th class="n">เบิกเป็น</th></tr></thead><tbody>
    ${rows.map(it => `<tr><td class="ck">☐</td><td>${H(it[0])}${it[4] ? `<small>${H(it[4])}</small>` : ''}</td><td class="n">${U.n(it[1])}&nbsp;${H(it[2])}</td><td class="n">${bundle(it[1], it[3], it[2], it[5]) || '—'}</td></tr>`).join('')}</tbody></table>`).join('')}
  ${r && r.note ? `<div class="rq-note"><b>หมายเหตุ:</b> ${H(r.note).replace(/\n/g, '<br>')}</div>` : ''}
  <div class="rq-sig"><div><span class="rq-ln"></span>ผู้เบิก${r && r.byName ? '<br>(' + H(r.byName) + ')' : ''}<br>วันที่ ......../......../........</div>
    <div><span class="rq-ln">${ok ? '<em>อนุมัติในระบบ</em>' : ''}</span>หัวหน้าแผนก${ok ? '<br>(' + H(ok.byName) + ')<br>อนุมัติ ' + H(String(ok.at || '').slice(0, 16).replace('T', ' ')) : '<br><br>วันที่ ......../......../........'}</div>
    <div><span class="rq-ln"></span>ผู้จ่ายของ / สโตร์<br><br>วันที่ ......../......../........</div></div>
</div>`;
  }
  const roomTxt = (b, q) => { const v = App.beoVenue ? App.beoVenue(b, q) : {}; const r = v.room; return r ? r.th || r.name : ''; };

  App.V.req = {
    title: 'ใบเบิกอุปกรณ์', nav: 'beo',
    render() {
      const b = curB(), q = b && App.beoQuote(b);
      if (!b || !q) return '<div class="empty">ไม่พบใบฟังก์ชัน — <a href="#/beo">กลับ</a></div>';
      const back = `<a class="link" href="#/beo/${encodeURIComponent(b.id)}">← ใบฟังก์ชัน ${H(b.id)}</a>`;
      if (!can()) return `<div class="empty">ใบเบิกอุปกรณ์ใช้ได้เฉพาะผู้ดูแลระบบ ฝ่ายขาย แผนก F&B และแผนกจัดเลี้ยง — ${back}</div>`;
      const ms = meals(b);
      const head = sub => `<div class="page-hd no-print"><div><div class="small">${back}</div><h1>ใบเบิกอุปกรณ์งานเลี้ยง</h1><div class="small muted">${H(q.title)} · ${H(q.client)} · ${U.fmtRange(q.start, q.end)}${sub || ''}</div></div>
        <div class="row wrap"><a class="btn ghost" href="#/equip">ตั้งค่าอุปกรณ์ตามหมวดอาหาร</a></div></div>`;
      if (!ms.length) return head() + '<div class="card pad">ใบฟังก์ชันนี้ยังไม่มีรายการอาหาร — เพิ่มอาหารในใบเสนอราคาก่อน แล้วจึงทำใบเบิกได้</div>';
      let k = App.state.params[1];
      if (!ms.some(m => m.key === k)) { k = ms[0].key; App.state.params[1] = k; history.replaceState(null, '', '#/req/' + encodeURIComponent(b.id) + '/' + encodeURIComponent(k)); }
      const r = reqOf(b, k), m = withFmt(ms.find(x => x.key === k), r), c = listOf(b, m, r), x = c.x, me = App.me();
      ui().from = b.id;
      const chips = `<div class="rq-meals no-print">${ms.map(m0 => { const rr = reqOf(b, m0.key), mm = withFmt(m0, rr), st = status(rr), cc = rr ? listOf(b, mm, rr) : null, all = cc ? cc.groups.reduce((a, gr) => a + gr[1].length, 0) : 0, n = rr && rr.tk ? Object.keys(rr.tk).length : 0;
        return `<a class="rq-meal ${mm.key === k ? 'on' : ''}" href="#/req/${encodeURIComponent(b.id)}/${encodeURIComponent(mm.key)}"><b>${dt(mm.date)}${mm.start ? ' ' + H(mm.start) : ''} · ${H(mName(mm))}</b><span>${FMT[mm.fmt]} · ${mm.fmt === 'A' ? autoOf(mm).g + ' ท่าน · ' + autoOf(mm).tables + ' โต๊ะ' : autoOf(mm).g + ' ท่าน'}</span><i class="rq-st ${st[1]}">${st[0]}${rr && all ? ' · ติ๊กแล้ว ' + Math.min(n, all) + '/' + all : ''}</i></a>`; }).join('')}</div>`;
      const fld = (label, key, val, auto, opts) => `<div><label class="f" for="rq-${key}">${label}</label><div class="row" style="gap:4px"><input class="input${r && r[key] != null ? '' : ' rq-auto'}" id="rq-${key}" inputmode="numeric" value="${H(String(val))}" data-change="rqSet" data-k="${key}"${opts || ''}>${r && r[key] != null && auto != null ? `<button class="btn ghost sm" data-act="rqRv" data-k="${key}" title="ใช้ตัวเลขจากใบฟังก์ชัน (${H(String(auto))})">↺</button>` : ''}</div></div>`;
      const dishes = m.fmt === 'A' ? dishesOf(m) : [];
      const left = `<section class="card pad rq-card"><h3>ข้อมูลงาน <span class="rq-tag">ดึงจากใบฟังก์ชัน</span></h3>
          <div class="rq-kv"><span>งาน / ลูกค้า</span><b>${H(q.title || '')}${q.client && q.client !== q.title ? ' · ' + H(q.client) : ''}</b>
          <span>วันที่</span><b>${dt(m.date)}${m.start ? ' · ' + H(m.start) + (m.end ? '–' + H(m.end) : '') + 'น.' : ''}</b>
          <span>ห้องจัดงาน</span><b>${H(m.place || roomTxt(b, q) || '-')}</b><span>มื้ออาหาร</span><b>${H(mName(m))}</b><span>รูปแบบงาน</span><b class="rq-fmt">${Object.keys(FMT).map(f => `<button class="chip${m.fmt === f ? ' on' : ''}" data-act="rqFmt" data-v="${f}" aria-pressed="${m.fmt === f}">${FMT[f]}</button>`).join('')}</b>
          <span>ผู้เบิก</span><b>${H((r && r.byName) || me.name)}</b></div></section>
        <section class="card pad rq-card"><h3>ตัวเลขคำนวณ</h3><div class="grid g3">
          ${fld('จำนวนแขก', 'g', x.g, x.a.g)}${m.fmt === 'A' ? fld('ที่นั่งต่อโต๊ะ', 'seats', x.seats, x.a.seats) : ''}${SPARE && (m.fmt !== 'B' || x.seatSet) ? fld('เผื่อสำรอง %', 'bf', Math.round(x.bf * 100)) : ''}
          ${m.fmt === 'B' ? fld('กับข้าวในถาดอุ่น', 'dishes', x.dishes) + fld('เมนูทั้งหมด', 'menus', x.menus) : ''}</div>
          ${m.fmt === 'B' ? `<label class="rq-chk"><input type="checkbox" data-change="rqFlag" data-k="seatSet" ${x.seatSet ? 'checked' : ''}> เพิ่มชุดประจำที่นั่ง (จาน ช้อน ส้อม แก้ว)</label>` : ''}
          ${m.fmt === 'A' ? `<label class="rq-chk"><input type="checkbox" data-change="rqFlag" data-k="byDish" ${x.byDish ? 'checked' : ''}> แยกอุปกรณ์ตามเมนู (สำหรับจัดหน้างาน)</label>` : ''}
          <div class="xs muted" style="margin-top:6px">${m.fmt === 'A' ? 'จำนวนโต๊ะ = แขก ÷ ที่นั่งต่อโต๊ะ (ปัดขึ้น) · ' : ''}แก้ตัวเลขได้ · กด ↺ เพื่อกลับไปใช้ตัวเลขจากใบฟังก์ชัน</div></section>
        ${m.fmt === 'A' ? `<section class="card pad rq-card"><h3>เมนูที่ลูกค้าเลือก <span class="rq-tag">ดึงจากใบฟังก์ชัน</span></h3>
          ${dishes.map(({ d, grp }) => { const cc = catOf(grp) || catOf(d), ex = cc && (cc.ex || []).find(e => has(d, e.w)), its = cc ? (ex || cc).items || [] : null;
            return `<div class="rq-pk"><span>${H(cc ? cc.n : grp || '-')}</span><b>${H(d)}</b>${its ? `<i>${its.map(it => H(it[0]) + (Number(it[1]) > 1 ? ' ×' + it[1] : '') + (it[4] === 'p' ? ' (ต่อที่นั่ง)' : '')).join(' · ')}</i>` : '<i class="red">ยังไม่ได้ตั้งอุปกรณ์ของหมวดนี้</i>'}</div>`; }).join('') || '<div class="small muted">เมนูนี้ยังไม่มีรายการอาหารให้เลือก</div>'}
          ${c.miss.length ? `<div class="xs red" style="margin-top:6px">ยังไม่รู้หมวดของ: ${H(c.miss.join(', '))} — ตั้งคำค้นของหมวดได้ที่ <a class="link" href="#/equip">ตั้งค่าอุปกรณ์ตามหมวดอาหาร</a></div>` : ''}
          <div class="xs muted" style="margin-top:6px">อุปกรณ์ของแต่ละหมวดตั้งไว้ที่ <a class="link" href="#/equip">ตั้งค่า › อุปกรณ์ตามหมวดอาหาร</a></div></section>` : ''}
        <section class="card pad rq-card"><div class="between"><h3>ซุ้มอาหาร</h3></div>
          ${((r && r.st) || []).map((st, si) => `<div class="rq-st-box"><div class="row" style="gap:6px"><input class="input" placeholder="ชื่อซุ้ม เช่น ซุ้มก๋วยเตี๋ยว" value="${H(st.n || '')}" data-change="rqStN" data-s="${si}" aria-label="ชื่อซุ้ม"><button class="btn ghost sm" data-act="rqStDel" data-s="${si}">ลบซุ้ม</button></div>
            ${(st.it || []).map((it, ii) => `<div class="rq-st-row"><input class="input" placeholder="ชื่ออุปกรณ์" value="${H(it[0] || '')}" data-change="rqStI" data-s="${si}" data-i="${ii}" data-c="0" aria-label="ชื่ออุปกรณ์"><input class="input" inputmode="numeric" placeholder="จำนวน" value="${H(String(it[1] || ''))}" data-change="rqStI" data-s="${si}" data-i="${ii}" data-c="1" aria-label="จำนวน"><input class="input" placeholder="หน่วย" value="${H(it[2] || '')}" data-change="rqStI" data-s="${si}" data-i="${ii}" data-c="2" aria-label="หน่วย"><input class="input" inputmode="numeric" placeholder="มัดละ" value="${H(String(it[3] || ''))}" data-change="rqStI" data-s="${si}" data-i="${ii}" data-c="3" aria-label="มัดละ"><button class="icon-btn emp-del" data-act="rqStIDel" data-s="${si}" data-i="${ii}" aria-label="ลบรายการ">×</button></div>`).join('')}
            <button class="link xs" data-act="rqStIAdd" data-s="${si}">+ เพิ่มรายการ</button></div>`).join('')}
          <div class="row" style="gap:6px;margin-top:6px"><button class="btn ghost sm" data-act="rqStAdd" data-v="rice">+ ซุ้มข้าวต้ม</button><button class="btn ghost sm" data-act="rqStAdd">+ ซุ้มอื่น</button></div></section>
        <section class="card pad rq-card"><h3>หมายเหตุ</h3><textarea class="input" rows="3" style="height:auto;padding-top:10px" data-change="rqNote" aria-label="หมายเหตุ">${H((r && r.note) || '')}</textarea></section>`;
      const all = c.groups.reduce((a, gr) => a + gr[1].length, 0), tk = (r && r.tk) || {}, nt = c.groups.reduce((a, gr, gi) => a + gr[1].filter(it => tk[tickKey(gi, it)]).length, 0);
      const okBar = !r ? `<div class="rq-ok n">ยังไม่ได้บันทึกใบเบิกมื้อนี้ — กด “บันทึกใบเบิก” เพื่อส่งให้หัวหน้าแผนกอนุมัติ</div>`
        : r.ok ? `<div class="rq-ok ok">✓ อนุมัติแล้วโดย ${H(r.ok.byName)} ${H(String(r.ok.at || '').slice(0, 16).replace('T', ' '))}${canOk() ? ' <button class="link" data-act="rqUnok">ยกเลิกอนุมัติ</button>' : ''}<span class="xs">แก้ตัวเลขหรือรายการแล้วต้องอนุมัติใหม่ (การติ๊กไม่ต้อง)</span></div>`
        : `<div class="rq-ok w">รอหัวหน้าแผนกอนุมัติ · บันทึกโดย ${H(r.byName || '')} ${H(String(r.at || '').slice(0, 16).replace('T', ' '))}${canOk() ? ' <button class="btn sm teal" data-act="rqOk">อนุมัติใบเบิก</button>' : ''}</div>`;
      const right = `<div class="rq-sum">${c.sum.map(s => `<div><b>${U.n(s[1])}</b><span>${H(s[0])}<br>${H(s[2])}</span></div>`).join('')}</div>
        ${okBar}
        <div class="rq-bar"><span class="muted small">ติ๊กแล้ว ${nt} / ${all} รายการ</span><span class="grow"></span>
          <button class="btn ghost sm" data-act="rqTickAll" data-v="${nt === all ? 0 : 1}">${nt === all && all ? 'ล้างติ๊ก' : 'ติ๊กทั้งหมด'}</button>
          ${!r ? '<button class="btn teal sm" data-act="rqSave">บันทึกใบเบิก</button>' : ''}<button class="btn red sm" data-act="rqPrint">พิมพ์ / PDF</button></div>
        ${c.groups.map(([t, rows], gi) => { const on = rows.filter(it => tk[tickKey(gi, it)]).length;
          return `<table class="tbl rq-t"><caption><span>${H(t)}</span><label class="rq-gall"><input type="checkbox" data-change="rqTickG" data-g="${gi}" ${on && on === rows.length ? 'checked' : ''}> ทั้งหมด</label></caption><thead><tr><th class="ck">✓</th><th>รายการ</th><th class="n">จำนวน</th><th class="n">เบิกเป็น</th></tr></thead><tbody>
          ${rows.map((it, ri) => `<tr class="${tk[tickKey(gi, it)] ? 'on' : ''}"><td class="ck"><input type="checkbox" data-change="rqTick" data-k="${H(tickKey(gi, it))}" ${tk[tickKey(gi, it)] ? 'checked' : ''} aria-label="${H(it[0])}"></td><td>${H(it[0])}${it[4] ? `<small>${H(it[4])}</small>` : ''}</td><td class="n"><span class="rq-qty"><input class="input rq-q${it[6] != null ? ' ed' : ''}" id="rqq-${gi}-${ri}" inputmode="numeric" autocomplete="off" value="${H(String(it[1]))}" data-change="rqQty" data-g="${gi}" data-i="${ri}" aria-label="จำนวน ${H(it[0])}"><span data-noi18n>${H(unitL(it[2]))}</span></span>${it[6] != null ? `<button class="rq-rv" data-act="rqQRv" data-g="${gi}" data-i="${ri}" title="กลับไปใช้ตัวเลขที่ระบบคำนวณ">↺ ระบบคำนวณ ${U.n(it[6])}</button>` : ''}</td><td class="n">${bundle(it[1], it[3], it[2], it[5]) || '<span class="muted">—</span>'}</td></tr>`).join('')}</tbody></table>`; }).join('')}`;
      return head(' · เลือกมื้อที่จะเบิก ระบบคำนวณจากใบฟังก์ชันให้') + chips + `<div class="rq-grid no-print"><div>${left}</div><div>${right}</div></div>` + paper(b, q, m, r, c);
    }
  };

  /* ---------- ตั้งค่าอุปกรณ์ตามหมวดอาหาร ---------- */
  function setCats(fn) {
    if (!can()) return;
    const st = Store.db.settings, list = clone(cats());
    fn(list);
    st.equip = Object.assign({}, st.equip, { cats: list });
    Store.save(); App.render();
  }
  App.V.equip = {
    title: 'อุปกรณ์ตามหมวดอาหาร', nav: 'beo',
    render() {
      if (!can()) return '<div class="empty">หน้านี้ใช้ได้เฉพาะผู้ดูแลระบบ ฝ่ายขาย แผนก F&B และแผนกจัดเลี้ยง — <a href="#/beo">กลับ</a></div>';
      const list = cats(), u = ui(), ci = Math.min(list.length - 1, Math.max(0, Number(u.cat) || 0)), c = list[ci];
      const itRows = (items, path) => `<div class="eq-row h"><span>อุปกรณ์</span><span>จำนวน</span><span>หน่วย</span><span>มัดละ</span><span>คิดต่อ</span><span></span></div>` + items.map((it, ii) => `<div class="eq-row">
          <input class="input" value="${H(it[0] || '')}" placeholder="ชื่ออุปกรณ์" data-change="eqI" data-p="${path}" data-i="${ii}" data-c="0" aria-label="ชื่ออุปกรณ์">
          <input class="input" inputmode="numeric" value="${H(String(it[1] == null ? '' : it[1]))}" data-change="eqI" data-p="${path}" data-i="${ii}" data-c="1" aria-label="จำนวน">
          <input class="input" value="${H(it[2] || '')}" data-change="eqI" data-p="${path}" data-i="${ii}" data-c="2" aria-label="หน่วย">
          <input class="input" inputmode="numeric" value="${it[3] ? H(String(it[3])) : ''}" placeholder="—" data-change="eqI" data-p="${path}" data-i="${ii}" data-c="3" aria-label="มัดละ">
          <select class="input" data-change="eqI" data-p="${path}" data-i="${ii}" data-c="4" aria-label="คิดต่อ"><option value="t" ${it[4] !== 'p' ? 'selected' : ''}>ต่อโต๊ะ</option><option value="p" ${it[4] === 'p' ? 'selected' : ''}>ต่อที่นั่ง</option></select>
          <button class="icon-btn emp-del" data-act="eqIDel" data-p="${path}" data-i="${ii}" aria-label="ลบอุปกรณ์">×</button></div>`).join('') + `<button class="link small" data-act="eqIAdd" data-p="${path}">+ เพิ่มอุปกรณ์</button>`;
      const used = D.FOOD.filter(f => f.tbl && (f.groups || []).some(gr => catOf(gr.n) === c)).map(f => f.name);
      return `<div class="page-hd"><div><div class="small">${u.from ? `<a class="link" href="#/req/${encodeURIComponent(u.from)}">← ใบเบิกอุปกรณ์</a>` : '<a class="link" href="#/beo">← ใบฟังก์ชัน</a>'}</div><h1>อุปกรณ์ตามหมวดอาหาร</h1>
        <div class="small muted">ตั้งว่าอาหารแต่ละหมวดใช้อุปกรณ์อะไร กี่ชิ้นต่อโต๊ะ (หรือต่อที่นั่ง) — ใบเบิกอุปกรณ์ของเมนูแบบโต๊ะคำนวณจากตรงนี้</div></div>
        <div class="row wrap">${Store.db.settings && Store.db.settings.equip ? '<button class="btn ghost" data-act="eqReset">ใช้ค่าเริ่มต้น</button>' : ''}</div></div>
      <div class="eq-grid"><section class="card pad eq-list">${list.map((x, i) => `<button class="${i === ci ? 'on' : ''}" data-act="eqCat" data-i="${i}"><span>${H(x.n)}</span><small>${(x.items || []).length}</small></button>`).join('')}
        <button class="eq-add" data-act="eqCatAdd">+ เพิ่มหมวด</button></section>
      <div>${c ? `<section class="card pad" style="margin-bottom:14px"><div class="between"><h2>${H(c.n)}</h2>${list.length > 1 ? '<button class="btn ghost sm" data-act="eqCatDel">ลบหมวด</button>' : ''}</div>
        <div class="grid g2" style="margin:10px 0 12px"><div><label class="f" for="eqN">ชื่อหมวด</label><input class="input" id="eqN" value="${H(c.n)}" data-change="eqCatSet" data-k="n"></div>
          <div><label class="f" for="eqK">คำค้น (คั่นด้วย ,)</label><input class="input" id="eqK" value="${H((c.key || []).join(', '))}" ${c.all ? 'disabled' : ''} data-change="eqCatSet" data-k="key"></div></div>
        <label class="rq-chk"><input type="checkbox" data-change="eqCatAll" ${c.all ? 'checked' : ''}> ใช้กับทุกเมนูแบบโต๊ะ (เช่น ข้าว)</label>
        <div class="xs muted" style="margin:4px 0 12px">${c.all ? 'อุปกรณ์หมวดนี้เบิกทุกครั้งที่เป็นเมนูแบบโต๊ะ' : 'หมวดอาหารที่ลูกค้าเลือก (หรือชื่ออาหาร) มีคำค้นคำใดคำหนึ่ง = ใช้หมวดนี้ · หมวดที่อยู่บนกว่าได้ก่อน'}</div>
        ${itRows(c.items || [], 'c')}</section>
        ${c.all ? '' : `<section class="card pad" style="margin-bottom:14px"><h2>ยกเว้นบางเมนู</h2><div class="xs muted" style="margin-bottom:8px">ชื่ออาหารมีคำนี้ = ใช้อุปกรณ์ชุดนี้แทน เช่น แกงจืด ใช้ถ้วยเรือแทนหม้อไฟ</div>
          ${(c.ex || []).map((e, ei) => `<div class="eq-ex"><div class="row" style="gap:6px;margin-bottom:6px"><label class="f" style="margin:0">ชื่ออาหารมีคำว่า</label><input class="input" style="max-width:200px" value="${H(e.w || '')}" data-change="eqExW" data-e="${ei}" aria-label="คำในชื่ออาหาร"><button class="btn ghost sm" data-act="eqExDel" data-e="${ei}">ลบ</button></div>${itRows(e.items || [], 'e' + ei)}</div>`).join('')}
          <button class="btn ghost sm" data-act="eqExAdd">+ เพิ่มข้อยกเว้น</button></section>
        <section class="card pad"><h2>เมนูที่ใช้หมวดนี้</h2><div class="small">${used.length ? H(used.join(' · ')) : '<span class="muted">ยังไม่มีเมนูแบบโต๊ะที่มีหมวดนี้ (เมนูชุดที่ไม่ให้เลือก ใช้ชื่ออาหารจับหมวด)</span>'}</div></section>`}` : ''}</div></div>`;
    }
  };

  const itemsAt = (c, p) => p === 'c' ? (c.items = c.items || []) : ((c.ex || [])[Number(p.slice(1))] || {}).items || [];
  const cleanTxt = (v, n) => String(v || '').replace(/\s+/g, ' ').trim().slice(0, n);
  const cleanNum = v => { const n = Math.round(num(v, 0)); return Math.max(0, Math.min(99999, n)); };
  const curCat = list => list[Math.min(list.length - 1, Math.max(0, Number(ui().cat) || 0))];
  // the number of one row of the list: v = null goes back to the calculated one
  function setQty(el, v, opts) {
    const b = curB(), k = App.state.params[1], m = b && mealOf(b, k); if (!m) return;
    const r0 = reqOf(b, k), c = listOf(b, m, r0), gi = Number(el.dataset.g), ri = Number(el.dataset.i), gr = c.groups[gi], it = gr && gr[1][ri]; if (!it) return;
    if (v === it[1] || (v == null && (c.stAt[gi] || it[6] == null))) { el.value = it[1]; return; }
    setReq(r => {
      const at = c.stAt[gi];
      if (at) { r.st[at[0]].it[at[1][ri]][1] = v; return; }
      const q = Object.assign({}, r.q), key = qKey(gr[0], it);
      if (v == null || v === it[6]) delete q[key]; else q[key] = v;
      if (Object.keys(q).length) r.q = q; else delete r.q;
    }, opts);
  }
  Object.assign(App.ACT, {
    rqSave() { setReq(() => {}); App.toast('บันทึกใบเบิกแล้ว · รอหัวหน้าแผนกอนุมัติ'); },
    rqQRv(el) { setQty(el, null); },
    rqRv(el) { setReq(r => { delete r[el.dataset.k]; }); },
    // the format the meal is served in; back to the guessed one clears it (guests and seats typed for the old format go too)
    rqFmt(el) {
      const b = curB(), k = App.state.params[1], m0 = b && meals(b).find(x => x.key === k), v = el.dataset.v; if (!m0 || !FMT[v]) return;
      const r = reqOf(b, k); if ((r && r.fmt || m0.fmt) === v) return;
      setReq(x => { if (v === m0.fmt) delete x.fmt; else x.fmt = v; delete x.seats; delete x.byDish; delete x.q; });
    },
    rqPrint() { setTimeout(() => window.print(), 50); },
    rqOk() {
      const b = curB(), k = App.state.params[1], m = b && mealOf(b, k); if (!m || !canOk()) return;
      const me = App.me();
      setReq(r => { r.snap = calc(b, m, r).groups; r.ok = { by: me.id, byName: me.name, at: U.nowTH() }; }, { tick: true, ok: true });
      App.toast('อนุมัติใบเบิกแล้ว');
    },
    rqUnok() { if (!canOk()) return; App.confirm('ยกเลิกการอนุมัติใบเบิกนี้?', () => setReq(r => { delete r.ok; delete r.snap; }, { tick: true }), 'ยกเลิกอนุมัติ'); },
    rqTickAll(el) {
      const b = curB(), k = App.state.params[1], m = b && mealOf(b, k); if (!m) return;
      const c = listOf(b, m, reqOf(b, k)), on = el.dataset.v === '1';
      setReq(r => { r.tk = {}; if (on) c.groups.forEach((gr, gi) => gr[1].forEach(it => { r.tk[tickKey(gi, it)] = 1; })); }, { tick: !!reqOf(b, k) });
    },
    rqStAdd(el) { setReq(r => { r.st = (r.st || []).concat(el.dataset.v === 'rice' ? [{ n: 'ซุ้มข้าวต้ม', it: [['ถ้วยข้าวต้ม', 100, 'ใบ', 0], ['ช้อนซุปขาว', 100, 'คัน', 10]] }] : [{ n: '', it: [['', '', '', '']] }]); }); },
    rqStDel(el) { setReq(r => { r.st = (r.st || []).filter((x, i) => i !== Number(el.dataset.s)); }); },
    rqStIAdd(el) { setReq(r => { const s = (r.st || [])[Number(el.dataset.s)]; if (s) s.it = (s.it || []).concat([['', '', '', '']]); }); },
    rqStIDel(el) { setReq(r => { const s = (r.st || [])[Number(el.dataset.s)]; if (s) s.it = (s.it || []).filter((x, i) => i !== Number(el.dataset.i)); }); },
    eqCat(el) { ui().cat = Number(el.dataset.i); App.render(); },
    eqCatAdd() { setCats(l => { l.push({ id: U.uid('c'), n: 'หมวดใหม่', key: [], items: [['', 1, 'ใบ', 0, 't']] }); ui().cat = l.length - 1; }); },
    eqCatDel() { const l = cats(), c = curCat(l); App.confirm('ลบหมวด “' + c.n + '”?', () => setCats(list => { list.splice(list.indexOf(curCat(list)), 1); ui().cat = 0; }), 'ลบหมวด'); },
    eqReset() { App.confirm('กลับไปใช้อุปกรณ์ค่าเริ่มต้นทุกหมวด? รายการที่ตั้งไว้จะหายไป', () => { const st = Store.db.settings; st.equip = Object.assign({}, st.equip); delete st.equip.cats; Store.save(); App.render(); }, 'ใช้ค่าเริ่มต้น'); },
    eqIAdd(el) { setCats(l => { const c = curCat(l); itemsAt(c, el.dataset.p).push(['', 1, 'ใบ', 0, 't']); }); },
    eqIDel(el) { setCats(l => { const c = curCat(l), its = itemsAt(c, el.dataset.p); its.splice(Number(el.dataset.i), 1); }); },
    eqExAdd() { setCats(l => { const c = curCat(l); c.ex = (c.ex || []).concat([{ w: '', items: [['', 1, 'ใบ', 0, 't']] }]); }); },
    eqExDel(el) { setCats(l => { const c = curCat(l); c.ex = (c.ex || []).filter((x, i) => i !== Number(el.dataset.e)); }); }
  });
  Object.assign(App.CHG, {
    rqQty(el) { const v = String(el.value).replace(/[^\d.]/g, ''); setQty(el, v === '' ? null : cleanNum(v), { later: true }); },
    rqSet(el) { const k = el.dataset.k, v = String(el.value).replace(/[^\d.]/g, ''); setReq(r => { if (v === '') delete r[k]; else r[k] = Math.min(k === 'bf' ? 100 : 99999, Number(v) || 0); }); },
    rqFlag(el) { const k = el.dataset.k; setReq(r => { if (k === 'seatSet') { if (el.checked) delete r.seatSet; else r.seatSet = false; } else if (el.checked) r[k] = true; else delete r[k]; }); },
    rqNote(el) { setReq(r => { const v = el.value.slice(0, 1000); if (v.trim()) r.note = v; else delete r.note; }); },
    rqStN(el) { setReq(r => { const s = (r.st || [])[Number(el.dataset.s)]; if (s) s.n = cleanTxt(el.value, 60); }); },
    rqStI(el) { setReq(r => { const s = (r.st || [])[Number(el.dataset.s)], it = s && (s.it || [])[Number(el.dataset.i)], c = Number(el.dataset.c); if (it) it[c] = c === 1 || c === 3 ? (el.value === '' ? '' : cleanNum(el.value)) : cleanTxt(el.value, 60); }); },
    rqTick(el) { const k = el.dataset.k; setReq(r => { r.tk = Object.assign({}, r.tk); if (el.checked) r.tk[k] = 1; else delete r.tk[k]; }, { tick: !!reqOf(curB(), App.state.params[1]) }); },
    rqTickG(el) {
      const b = curB(), k = App.state.params[1], m = b && mealOf(b, k); if (!m) return;
      const gi = Number(el.dataset.g), gr = listOf(b, m, reqOf(b, k)).groups[gi]; if (!gr) return;
      setReq(r => { r.tk = Object.assign({}, r.tk); gr[1].forEach(it => { if (el.checked) r.tk[tickKey(gi, it)] = 1; else delete r.tk[tickKey(gi, it)]; }); }, { tick: !!reqOf(b, k) });
    },
    eqCatSet(el) { const k = el.dataset.k; setCats(l => { const c = curCat(l); if (k === 'key') c.key = String(el.value).split(/[,،]/).map(s => cleanTxt(s, 30)).filter(Boolean).slice(0, 20); else c.n = cleanTxt(el.value, 60) || c.n; }); },
    eqCatAll(el) { setCats(l => { const c = curCat(l); if (el.checked) c.all = true; else delete c.all; }); },
    eqExW(el) { setCats(l => { const e = (curCat(l).ex || [])[Number(el.dataset.e)]; if (e) e.w = cleanTxt(el.value, 30); }); },
    eqI(el) { setCats(l => { const it = itemsAt(curCat(l), el.dataset.p)[Number(el.dataset.i)], c = Number(el.dataset.c); if (!it) return; it[c] = c === 1 || c === 3 ? cleanNum(el.value) : c === 4 ? (el.value === 'p' ? 'p' : 't') : cleanTxt(el.value, 60); }); }
  });
  App.reqMeals = meals; App.reqStatus = (b, k) => status(reqOf(b, k));
})(window);
