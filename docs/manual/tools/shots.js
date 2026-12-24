// every screen for the user manual, in th / en / my
const { chromium } = require('playwright'); const BASE = 'http://localhost:8765/'; const OUT = process.argv[2]; // folder for the PNGs, e.g. /tmp/manual-raw
const ONLY = process.argv[3] && process.argv[3] !== 'all' ? process.argv[3].split(',') : null;
const LANGS = process.argv[4] ? process.argv[4].split(',') : ['th', 'en', 'my']; // e.g. node shots.js /tmp/raw all th
const W = ms => new Promise(r => setTimeout(r, ms));
(async () => {
  const b = await chromium.launch(); const errs = [];
  for (const L of LANGS) {
    const p = await (await b.newContext({ viewport: { width: 1280, height: 820 } })).newPage(); p.on('pageerror', e => errs.push(L + ':' + e.message));
    const shot = async (n, full) => { if (ONLY && !ONLY.includes(n)) return; await W(350); await p.screenshot({ path: `${OUT}/${n}-${L}.png`, fullPage: !!full }); };
    const go = async h => { await p.evaluate(h => { App.closeModal && App.closeModal(); App.closeNavPop && App.closeNavPop(); location.hash = h; }, h); await W(500); };
    const click = async (s, opt) => { try { await p.click(s, Object.assign({ timeout: 4000 }, opt)); await W(350); } catch (e) { errs.push(L + ': click ' + s); } };
    const close = async () => { await p.evaluate(() => { App.closeModal && App.closeModal(); App.closeNavPop && App.closeNavPop(); document.querySelectorAll('.lang-pop,.theme-pop,.pop').forEach(x => x.remove()); }); await W(150); };
    await p.goto(BASE); await p.evaluate(L => { localStorage.clear(); localStorage.setItem('lsSales.lang', L); }, L); await p.goto(BASE + '#/login'); await p.reload(); await p.waitForSelector('#lgU'); await W(500);
    await shot('login');
    await p.fill('#lgU', 'laksika@luckswangroup.com'); await p.fill('#lgP', 'luckswan'); await p.click('button[type=submit]'); await W(1200);
    // after sign-in: choose a property
    if (await p.$('.site-card')) { await shot('site'); await click('.site-card[data-v=resort]'); await W(600); }
    await shot('home');
    await click('[data-act=langMenu]'); await shot('lang'); await close();
    await click('[data-act=themeMenu]'); await shot('theme'); await close();
    await click('[data-act=notifs]'); await shot('notifs'); await close();
    await click('[data-act=userMenu]'); await shot('usermenu'); await close();
    await go('#/meet'); await shot('meet'); await click('[data-act=meetSel]'); await shot('meet-sel'); await click('[data-act=meetEdit]'); await shot('meet-edit'); await close();
    await p.evaluate(() => { const r = DATA.MEETING_ROOMS.find(x => x.id === 'kinnaree') || DATA.MEETING_ROOMS[0]; if ((r.imgs || []).length < 2) r.imgs = [r.img, 'img/meet-ruenhong.jpg', 'img/meet-thikhampon.jpg']; App.render(); }); await click('.mg[data-room] .mg-zoom'); await shot('meet-zoom'); await p.evaluate(() => document.getElementById('lbox')?.remove());
    await go('#/rooms'); await shot('rooms'); await click('[data-act=rmSite][data-v=boutique]'); await click('[data-act=bqStep][data-k=bq_sup][data-v="1"]'); await click('[data-act=bqTier][data-k=bf][data-v="1"]'); await click('[data-act=bqPax][data-k=bf][data-v="1"]'); await p.evaluate(() => window.scrollTo(0, 0)); await shot('rooms-bq'); await p.evaluate(() => { App.state.ui.rooms = null; });
    await go('#/roomrates'); await shot('roomrates'); await p.evaluate(() => document.querySelector('[data-change=rrBq]').scrollIntoView({ block: 'center' })); await shot('roomrates-bq');
    await go('#/food'); await shot('food'); await click('[data-act=fcEdit]:not([data-v])'); await shot('food-cats'); await close(); await click('[data-act=foodEdit]'); await shot('food-edit'); await close();
    // the resort's lunch / set-table menus: the cards, and the editor's dish groups and price by the table
    await click('[data-act=foodCat][data-v=lunch]'); await p.evaluate(() => { const c = document.querySelector('[data-act=foodAdd][data-v=lt-set1]'); if (c) c.closest('.card, article, div').scrollIntoView({ block: 'center' }); }); await shot('food-lunch');
    await click('[data-act=foodEdit][data-v=lt-set1]'); await p.evaluate(() => { const h = [...document.querySelectorAll('#ceBody h3')].find(x => /ให้ลูกค้าเลือกอาหาร|Customer picks|ဖောက်သည်/.test(x.textContent)) || document.querySelector('.ce-grps'); if (h) h.scrollIntoView({ block: 'start' }); }); await shot('food-groups'); await close(); await click('[data-act=foodCat][data-v=all]');
    await go('#/quotes'); await shot('quotes');
    await go('#/quote/QT-2611-042'); await shot('quote-edit');
    // sales sends it for approval (รออนุมัติ) → the admin approves it → tentative, yellow box
    await p.evaluate(() => { const q = Store.quote('QT-2611-042'); delete q.bookOk; delete q.okBack; q.status = 'draft'; App.render(); }); await click('[data-act=qAskOk]'); await click('.modal-bg .acts .btn:last-child');
    await p.evaluate(() => document.querySelector('section.card:has([data-act=qBookOk])').scrollIntoView({ block: 'center' })); await shot('quote-ask');
    await click('[data-act=qBookOk]'); await click('.modal-bg .acts .btn:last-child');
    await p.evaluate(() => document.querySelector('section.card:has([data-act=qCustOk])').scrollIntoView({ block: 'center' })); await shot('quote-approve');
    // sales mark the customer's confirmation → the admin's อนุมัติจัดงาน box (orange)
    await click('[data-act=qCustOk]'); await click('.modal-bg .acts .btn:last-child');
    await p.evaluate(() => document.querySelector('section.card:has([data-act=qEventOk])').scrollIntoView({ block: 'center' })); await shot('quote-event');
    await go('#/doc/QT-2611-042'); await shot('quote-doc'); await click('[data-act=docVer][data-v="1"]'); await shot('quote-doc-full'); await click('[data-act=qdTab][data-v=edit]'); await shot('quote-doc-edit');
    await p.evaluate(() => { document.querySelectorAll('.toast').forEach(x => x.remove()); const e = document.querySelector('[data-qd=sigDate]'); if (e) e.scrollIntoView({ block: 'center' }); }); await shot('quote-sig');
    await click('[data-act=qdCancel]'); await click('[data-act=docVer][data-v="0"]');
    await go('#/doc/QT-2611-044'); await p.evaluate(() => { const r = document.querySelector('.qd-rimgs'); if (r) r.scrollIntoView({ block: 'center' }); }); await shot('quote-doc-rooms');
    await go('#/doc/QT-2611-042'); await click('[data-act=docSave]'); await shot('quote-save'); await close();
    // a lunch menu priced by the table on a quotation of its own: the dish / table window, then the paper
    const lq = await p.evaluate(() => { const q = Store.db.quotes.find(x => App.siteOfQ(x) === 'resort' && !['QT-2611-042', 'QT-2611-044'].includes(x.id) && !Store.db.beos.some(b => b.quoteId === x.id)) || Store.db.quotes[Store.db.quotes.length - 1];
      q.pax = 11; q.end = q.start; const it = DATA.tblFit(DATA.foodItem('lt-set1', 2, 1, '', [{ day: 1, start: '12:00', end: '13:00' }]), 11); q.items = [it]; Store.save(); return q.id; });
    await go('#/quote/' + lq); await click('[data-act=dishPick]');
    await p.evaluate(() => { const b = document.querySelector('.dp-warn [data-dp=tables]'); if (b) b.click(); });
    for (let k = 0; k < 6; k++) await p.evaluate(k => { const g = document.querySelectorAll('.dp-grp')[k]; if (g) g.querySelector('input').click(); }, k);
    await p.evaluate(() => { const t = document.getElementById('dpNote'); if (t) { t.value = 'ไม่เผ็ด 1 โต๊ะ'; t.dispatchEvent(new Event('input', { bubbles: true })); } document.querySelector('.modal').scrollTop = 0; }); await shot('quote-dish');
    await click('#dpSave'); await go('#/doc/' + lq); await p.evaluate(() => { const t = document.querySelector('#qdPaper table'); if (t) t.scrollIntoView({ block: 'start' }); window.scrollBy(0, -80); }); await shot('quote-dish-doc');
    await p.evaluate(() => { App.state.wiz = null; }); await go('#/new');
    for (const [f, v] of [['title', 'สัมมนาประจำปี 2027'], ['client', 'บจก. ตัวอย่าง จำกัด']]) { try { await p.fill(`[data-f=${f}]`, v); await p.dispatchEvent(`[data-f=${f}]`, 'input'); await p.dispatchEvent(`[data-f=${f}]`, 'change'); } catch (e) { errs.push('fill ' + f); } }
    await shot('wiz1');
    for (let i = 2; i <= 5; i++) { await click('[data-act=wizNext]'); await W(300); const e = await p.$('[data-act=wizSel]'); if (e && await e.isVisible()) { await e.click().catch(() => {}); await W(250); await close(); } await shot('wiz' + i); }
    // split the rooms of QT-2611-042 into a new quotation, which joins its function sheet
    await go('#/quote/QT-2611-042'); await click('[data-act=qSplit]');
    await p.evaluate(() => { const c = document.querySelector('.modal input[data-sec=room]') || document.querySelector('.modal input[data-sec]'); if (c) c.click(); }); await shot('quote-split');
    await click('#qsGo'); await W(1200); await close();
    await go('#/beo/FS-2611-018'); await p.evaluate(() => { document.querySelectorAll('.toast').forEach(x => x.remove()); const b = document.querySelector('.beo-qbar'); if (b) b.scrollIntoView({ block: 'center' }); }); await shot('beo-join');
    await go('#/beo'); await click('[data-act=beoF][data-v=all]'); await shot('beo-list'); await click('[data-act=beoF][data-v=soon]');
    await go('#/beo/FS-2611-018'); await shot('beo'); await click('[data-act=beoVenue]'); await shot('beo-venue'); await close(); await click('[data-act=btFold][data-k=guests]'); await click('[data-act=btFold][data-k=kinds]'); await click('[data-act=btPick][data-k=guests][data-v=g4]'); await click('[data-act=btPick][data-k=kinds][data-v=k6]'); await p.evaluate(() => document.querySelector('.bt-grid').scrollIntoView({ block: 'center' })); await shot('beo-tags');
    await go('#/plan/FS-2611-018/1'); await click('[data-act=fpAuto]'); await shot('plan'); await click('[data-act=fpSave]');
    // a text box, selected: rotate handle and the 15 / 45 / 90 / 180 buttons
    await click('[data-act=fpAdd][data-v=text]'); await p.keyboard.type({ th: 'ทางเข้า VIP', en: 'VIP entrance', my: 'VIP ဝင်ပေါက်' }[L]); await W(700); await click('[data-act=fpRot][data-v="45"]');
    await p.setViewportSize({ width: 1280, height: 1820 }); await p.evaluate(() => window.scrollTo(0, 0)); await shot('plan-tools'); await p.setViewportSize({ width: 1280, height: 820 });
    await click('[data-act=fpDel]'); await click('[data-act=fpSave]');
    // a floor-plan picture used as the plan (drawn here on a canvas; in real use it is an uploaded .jpg)
    await p.evaluate(() => {
      const c = document.createElement('canvas'); c.width = 1200; c.height = 900; const x = c.getContext('2d');
      x.fillStyle = '#fff'; x.fillRect(0, 0, 1200, 900); x.strokeStyle = '#222'; x.lineWidth = 10; x.strokeRect(30, 30, 1140, 840);
      x.fillStyle = '#7d9cc9'; x.fillRect(360, 60, 480, 130); x.fillStyle = '#fff'; x.font = 'bold 40px sans-serif'; x.fillText('STAGE', 535, 140);
      x.strokeStyle = '#a33'; x.lineWidth = 6; for (let i = 0; i < 5; i++) for (let j = 0; j < 3; j++) { x.beginPath(); x.arc(220 + i * 190, 360 + j * 170, 55, 0, 7); x.stroke(); }
      const b = Store.db.beos.find(z => z.id === 'FS-2611-018'), pl = b.plans['1'] || Object.values(b.plans)[0];
      pl.bg = { src: c.toDataURL('image/jpeg', 0.8), op: 100, only: true, seats: 150 }; App.render();
    }); await W(500); await p.evaluate(() => window.scrollTo(0, 0)); await shot('plan-image');
    await p.evaluate(() => { const b = Store.db.beos.find(z => z.id === 'FS-2611-018'), pl = b.plans['1'] || Object.values(b.plans)[0]; delete pl.bg; Store.save(); App.render(); });
    await go('#/plansetup'); await shot('plansetup');
    await go('#/fn/FS-2611-018'); await shot('fn');
    await p.evaluate(() => { const r = document.querySelector('.fnf-t th.st'); if (r) { const tr = r.closest('tr'); (tr.previousElementSibling || tr).scrollIntoView({ block: 'start' }); window.scrollBy(0, -20); } }); await shot('fn-front'); await click('[data-act=fnSave]'); await shot('fn-save'); await close();
    await go('#/ss/FS-2611-018'); await click('[data-act=ssTab][data-v=form]'); await shot('ss');
    // the monthly income report branch (รายงานการสรุปรายรับการประชุม)
    await click('[data-act=ssTab][data-v=preview]'); await click('[data-act=ssBr][data-v=rep]'); await p.evaluate(() => window.scrollTo(0, 0)); await shot('ss-rep'); await click('[data-act=ssBr][data-v=sum]');
    // the sales summary's salesperson box (edit tab)
    await click('[data-act=ssTab][data-v=form]'); await p.evaluate(() => { const e = document.getElementById('ssSales'); if (e) { e.closest('section').scrollIntoView({ block: 'center' }); } }); await shot('ss-sales'); await click('[data-act=ssTab][data-v=preview]');
    // the banquet equipment requisition (ใบเบิกอุปกรณ์): a set-table lunch with the dishes picked, approved, its A4 paper, and the settings
    await p.evaluate(() => { const q = Store.quote('QT-2611-042'), f = DATA.FOOD.find(x => x.id === 'lt-set1'); q.items = q.items.filter(i => i.id !== 'mreq');
      q.items.push({ id: 'mreq', sec: 'food', ref: 'lt-set1', name: f.name, price: 1, q1: 10, u1: 'โต๊ะ', tbl: { pax: 80, base: 8, max: 10, ex: 50 }, sched: [{ day: 1, start: '18:30', end: '21:00', place: '' }],
        pick: [['ประเภทแกง หรือ ซุป', ['ต้มแซ่บซี่โครงหมู']], ['ประเภทผัด', ['เต้าหู้ทรงเครื่อง']], ['ประเภทไข่', ['ไข่เจียวหมูสับ']], ['ประเภทน้ำพริก (เสิร์ฟพร้อมผักลวก/ผักสด/ผักทอด)', ['น้ำพริกอ่อง']], ['ประเภทยำ หรือ ลาบ', ['ยำวุ้นเส้นหมูยอ']], ['ประเภทของหวาน', ['ผลไม้ตามฤดูกาล']]] });
      const b = Store.db.beos.find(x => x.id === 'FS-2611-018'); if (b && b.reqs) delete b.reqs['mreq:0']; Store.save(); });
    await go('#/beo/FS-2611-018'); await p.evaluate(() => { const a = document.querySelector('a[href^="#/req/"]'); if (a) a.closest('.row').scrollIntoView({ block: 'center' }); }); await shot('req-btn');
    await go('#/req/FS-2611-018/mreq:0'); await p.evaluate(() => window.scrollTo(0, 0)); await shot('req');
    await click('[data-act=rqSave]'); await click('[data-act=rqOk]'); await p.evaluate(() => { document.querySelectorAll('.toast').forEach(x => x.remove()); const e = document.querySelector('.rq-ok'); if (e) e.scrollIntoView({ block: 'center' }); }); await shot('req-ok');
    await p.emulateMedia({ media: 'print' }); await p.evaluate(() => window.scrollTo(0, 0)); await shot('req-paper'); await p.emulateMedia({ media: 'screen' });
    await go('#/equip'); await click('[data-act=eqCat][data-i="1"]'); await p.evaluate(() => window.scrollTo(0, 0)); await shot('equip');
    await p.evaluate(() => { const q = Store.quote('QT-2611-042'); q.items = q.items.filter(i => i.id !== 'mreq'); const b = Store.db.beos.find(x => x.id === 'FS-2611-018'); if (b && b.reqs) delete b.reqs['mreq:0']; Store.save(); });
    await go('#/cal'); await click('[data-act=calNav][data-v="1"]'); await shot('cal-month'); await click('[data-act=calView][data-v=week]'); await shot('cal-week'); await click('[data-act=calView][data-v=pipe]'); await shot('cal-pipe');
    await click('[data-act=calView][data-v=fc]'); await p.evaluate(() => { const ui = App.state.ui.cal; ui.ym = '2026-11'; ui.sel = '2026-11-01'; App.render(); window.scrollTo(0, 0); }); await W(400); await p.evaluate(() => { const t = document.querySelector('.fc-l'); if (t) t.scrollIntoView({ block: 'center' }); }); await shot('cal-fc');
    await go('#/staff'); await click('[data-act=stTab][data-v=shifts]');
    // a new plan → the pop-up (auto or by hand) → filled automatically
    await p.evaluate(() => { delete Store.db.staff[App.state.ui.staffQ]; App.state.ui.staff = null; App.render(); }); await W(300);
    await click('[data-act=stGen]'); await shot('staff-auto'); await click('[data-act=stAutoGo]'); await close(); await shot('staff-shifts'); await click('[data-act=stAssign]'); await shot('staff-assign'); await close();
    await click('[data-act=stTab][data-v=emps]'); await shot('staff-emps'); await click('[data-act=empEdit]'); await shot('staff-empform');
    await click('#emSiteBtn'); await click('#emDeptBtn'); await click('#emPosBtn'); await shot('staff-plus', true); await close();
    await click('[data-act=empImport]'); await shot('staff-import'); await close();
    await click('[data-act=stTab][data-v=rules]'); await shot('staff-rules');
    // work roster: front office, a few shifts filled
    await p.evaluate(() => { App.state.ui.staffTab = 'roster'; App.state.ui.roster = null; App.render(); }); await W(300); await click('[data-act=rsDept][data-v=front]');
    if (await p.$('[data-act=rsNew]')) await click('[data-act=rsNew]');
    await p.evaluate(() => { const ui = App.state.ui.roster, r = Store.db.rosters.find(x => x.id.endsWith(':front:' + ui.key)); if (!r) return; const codes = ['ช7', 'ช7', 'ช7', 'บ2', 'บ2', 'OFF', 'ช7', 'ช7', 'EX', 'ช7', 'ช7', 'OFF', 'VC'];
      r.rows.forEach((row, i) => { const ds = Object.keys(row.cells || {}); row.cells = {}; let d = new Date(+ui.key.slice(0, 4), +ui.key.slice(5) - 2, 26); for (let k = 0; k < 31; k++) { const iso = U.iso(d); const c = codes[(k + i * 3) % codes.length]; if (iso.slice(5) <= ui.key.slice(5) + '-25' || true) row.cells[iso] = c; d = new Date(d.getFullYear(), d.getMonth(), d.getDate() + 1); } row.code = String(20050 + i); row.vcStart = 6; });
      r.occ = {}; Store.save(); App.render(); }); await W(300);
    await click('[data-act=rsBrush][data-v="ช7"]'); await shot('roster'); await click('[data-act=rsBrush][data-v="ช7"]');
    await go('#/tasks'); await shot('tasks'); await click('[data-act=tkNew]'); await shot('task-new'); await click('[data-to=dept]'); await shot('task-site'); await close();
    await click('[data-act=tpOpen]'); await click('[data-tp-mode=org]'); await click('[data-tp-zoom=fit]'); await shot('task-perms-org'); await click('[data-tp-mode=form]'); await shot('task-perms-form'); await close();
    await go('#/home'); await click('[data-act=tkView]'); await shot('task-view'); await close();
    await go('#/tasks/approve'); await shot('tasks-approve');
    // leave: sample requests
    await p.evaluate(() => { const me = App.me(); const mk = (type, x, st) => Store.db.leaves.push(Object.assign({ id: U.uid('lv'), no: 'HRSD08.1/69102100' + (Store.db.leaves.length + 1), type, by: me.id, byName: me.name, fullName: 'วิศรุต เสนตา', nick: 'โอ๊ค', position: 'IT', dept: 'IT', branch: 'ลักษวรรณ รีสอร์ท', reason: 'ติดตั้งและทดสอบโปรแกรม', at: U.nowTH(), status: st, sign: st === 'approved' ? { head: { byName: me.name, at: U.nowTH(), ok: true }, gm: { byName: me.name, at: U.nowTH(), ok: true } } : {} }, x));
      mk('qt', { qt: { mode: 'do', from: '08:00', to: '17:00', date: U.today(), hours: 9 } }, 'approved'); mk('change', { ch: { mode: 'day', fromDate: U.today(), toDate: U.addDays(U.today(), 3) } }, 'pending');
      mk('scan', { sc: { cause: 'fail', inTime: '08:01', outTime: '', date: U.today(), witness: 'ชนิดา มั่นคง', witnessPos: 'แม่บ้าน' } }, 'pending'); Store.save(); });
    await go('#/leave'); await shot('leave');
    await click('[data-act=lvNew][data-v=qt]'); await shot('leave-qt'); await close();
    await click('[data-act=lvNew][data-v=change]'); await shot('leave-change'); await close();
    await click('[data-act=lvNew][data-v=scan]'); await shot('leave-scan'); await close();
    await click('[data-act=lvTab][data-v=all]'); await click('tbody tr:nth-child(2)'); await shot('leave-view'); await close();
    await click('[data-act=lvTab][data-v=info]'); await shot('leave-info');
    await go('#/users'); await shot('users'); await click('[data-act=usEdit]'); await shot('user-edit'); await close(); await click('[data-act=roleAdd]'); await shot('role'); await close();
    await go('#/dash'); await shot('dash');
    // food (24 Dec 2026): the menu editor's tick boxes for a break, the kitchen card's package picker, the banquet card's break snacks
    if (!ONLY || ['food-break', 'beo-kitchen', 'beo-break'].some(n => ONLY.includes(n))) {
      await go('#/food'); await click('[data-act=foodCat][data-v=coffee]');
      await p.evaluate(() => App.ACT.foodEdit({ dataset: { v: 'cbk-50' } })); await W(300);
      await click('[data-ce=gCat][data-i="0"][data-c=thai]');
      for (const x of ['ขนมชั้น', 'ทองหยอด', 'เม็ดขนุน', 'วุ้นกะทิใบเตย']) await click(`input[data-ce=gDish][data-i="0"][value="${x}"]`);
      await p.fill('[data-grp="0"][data-f=pick]', '2').catch(() => {});
      await p.evaluate(() => { const g = document.querySelector('.ce-grp'); if (g) g.scrollIntoView({ block: 'start' }); }); await shot('food-break'); await close();
      await go('#/beo/FS-2611-018'); await click('[data-act=beoDept][data-v=kitchen]'); await click('[data-kp=pkg]');
      await p.selectOption('#kp [data-k=pkg]', 'fm-300').catch(() => {}); await W(200); await click('#kp [data-kl="2"][data-d="1"]');
      for (const w of ['ต้มแซ่บซี่โครงหมู', 'ผัดฉ่าลูกชิ้นปลา', 'หมูมะนาว/ไก่มะนาว', 'ปลาดอลลี่น้ำมะนาว', 'ไก่กรอบซอสมะนาว', 'บวชฟักทอง']) await p.check(`#kp input[data-kg][value="${w}"]`).catch(() => {});
      await p.evaluate(() => { const m = document.querySelector('.modal'); if (m) m.scrollTop = 0; }); await shot('beo-kitchen'); await close();
      await click('[data-act=beoDept][data-v=banquet]');
      for (const x of ['ขนมชั้น', 'ทองหยอด', 'เค้กหน้านิ่มใบเตย', 'กาแฟ']) await p.check(`input[data-bk][value="${x}"]`).catch(() => {});
      await p.evaluate(() => { const m = document.querySelector('.modal'); if (m) m.scrollTop = 0; }); await shot('beo-break'); await close();
    }
    // admin: LINE groups for notifications (cloud only; the answer from the server is stood in for here)
    if (!ONLY || ONLY.includes('line-groups')) {
      await p.evaluate(() => {
        const G1 = 'C' + '1'.repeat(32), G2 = 'C' + 'a'.repeat(31) + '2', d = U.today() + 'T09:00:00';
        const all = ['quote_pending', 'quote_approved', 'quote_rejected', 'quote_custok', 'quote_eventok', 'created', 'sent', 'pending', 'approved', 'rejected', 'ack'];
        API.req = async () => ({ groups: [
          { id: G1, name: 'ฝ่ายขาย LUX', seen: d, left: '', ev: ['quote_pending', 'quote_approved', 'quote_rejected', 'quote_custok', 'quote_eventok', 'pending', 'approved', 'rejected'] },
          { id: G2, name: 'ฝ่ายปฏิบัติการ', seen: d, left: '', ev: ['sent', 'approved', 'ack'] }],
          events: all, tokenSet: true, secretSet: true, webhook: 'https://luckswan-sales.it-luckswan.workers.dev/api/line-webhook' });
        App.ACT.lineGroups();
      });
      await W(600); await shot('line-groups'); await close();
    }
    await p.close();
  }
  console.log('errors:', errs.join(' | ') || 'none'); await b.close();
})();
