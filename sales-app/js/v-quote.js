/* Luck Swan Sales — quotes: list, editor (table + timeline), wizard, document */
(function (g) {
  'use strict';
  const U = g.U, D = g.DATA, Store = g.Store, App = g.App, ICON = App.ICON;
  const H = U.esc;
  const SEC = [
    { id: 'meet', name: 'ห้องประชุม', color: 'var(--teal)' },
    { id: 'food', name: 'อาหารและเครื่องดื่ม', color: 'var(--red)' },
    { id: 'room', name: 'ห้องพัก', color: 'var(--yellow)' },
    { id: 'other', name: 'บริการอื่น ๆ', color: 'var(--ink2)' }
  ];
  const qid = id => encodeURIComponent(id);
  // deleting a quote is for sales managers and admins only (the server enforces the same rule)
  const canDelQ = () => { const me = App.me(); return !!me && (me.role === 'admin' || me.role === 'manager'); };
  const ownerName = q => { const u = q.owner && (Store.db.users || []).find(x => x.id === q.owner); return u ? u.name : ''; };
  const TRASH = '<svg width="15" height="15" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2" stroke-linecap="round" stroke-linejoin="round" aria-hidden="true"><path d="M3 6h18"/><path d="M8 6V4h8v2"/><path d="M19 6l-1 14H6L5 6"/><path d="M10 11v6M14 11v6"/></svg>';
  const timeNow = iso => iso ? iso.slice(11, 16) : '';

  /* =====================================================================
     QUOTES LIST
     ===================================================================== */
  App.V.quotes = {
    nav: 'quote', title: 'ใบเสนอราคา',
    render() {
      const ui = App.state.ui.quotes || (App.state.ui.quotes = { st: 'all', q: '' });
      const all = App.siteQuotes();
      const qs = all.filter(q => (ui.st === 'all' || q.status === ui.st) && (!ui.q || [q.id, q.client, q.title, q.contact].join(' ').toLowerCase().includes(ui.q.toLowerCase())))
        .sort((a, b) => (b.updatedAt || '').localeCompare(a.updatedAt || ''));
      const cnt = s => all.filter(q => s === 'all' || q.status === s).length;
      const canDel = canDelQ();
      return `
<div class="page-hd"><div><h1>ใบเสนอราคา</h1><div class="muted small">${all.length} ใบ · รออนุมัติ ${cnt('pending')} · รอยืนยันการจอง ${cnt('tentative')} · อนุมัติจัดงาน ${cnt('confirmed')}</div></div><a class="btn red" href="#/new">+ ใบเสนอราคาใหม่</a></div>
<div class="row wrap" style="margin-bottom:16px">
  <input class="input" style="max-width:280px;border-radius:999px" placeholder="ค้นหาลูกค้า เลขที่…" value="${H(ui.q)}" data-change="qlSearch" aria-label="ค้นหาใบเสนอราคา">
  ${['all', 'draft', 'pending', 'tentative', 'confirmed', 'cancelled'].map(s => `<button class="chip ${ui.st === s ? 'on' : ''}" data-act="qlSt" data-v="${s}">${s === 'all' ? 'ทั้งหมด' : D.STATUS[s]} <span class="n">${cnt(s)}</span></button>`).join('')}
</div>
<section class="card" style="overflow:hidden">
<table class="tbl resp"><thead><tr><th>เลขที่</th><th class="hide-m">ผู้รับผิดชอบ</th><th>ลูกค้า / งาน</th><th>วันงาน</th><th>ท่าน</th><th class="r">ยอดสุทธิ (฿)</th><th class="r">สถานะ</th></tr></thead><tbody>
${qs.map(q => `<tr class="click" data-act="openQuote" data-id="${H(q.id)}"><td class="mono small muted hide-m">${H(q.id)}</td>
  <td class="hide-m">${(n => n ? `<span class="row" style="gap:8px;flex-wrap:nowrap"><span class="avatar sm">${H(U.initials(n))}</span><span class="small">${H(n)}</span></span>` : '<span class="muted">—</span>')(ownerName(q))}</td>
  <td><b style="font-weight:500">${H(q.client)}</b><div class="sub">${H(q.title)} · <span class="mono">${H(q.id)}</span><span class="show-m">${H(ownerName(q) || "—")}</span></div></td>
  <td class="hide-m">${U.fmtRange(q.start, q.end)}</td><td class="hide-m num">${U.n(q.pax)}</td>
  <td class="r num b">${U.n(App.calc(q).net, 2)}<div class="sub show-m" style="font-weight:400">${U.fmtRange(q.start, q.end, { year: false })} · ${U.n(q.pax)} ท่าน</div></td><td class="r"><div class="row" style="gap:8px;justify-content:flex-end;flex-wrap:nowrap">${App.statusBadge(q)}${canDel ? `<button class="icon-btn us-edit emp-del" data-act="qDelete" data-id="${H(q.id)}" title="ลบใบเสนอราคา" aria-label="ลบใบเสนอราคา ${H(q.id)}">${TRASH}</button>` : ''}</div></td></tr>`).join('') || '<tr><td colspan="7"><div class="empty">ไม่พบใบเสนอราคา</div></td></tr>'}
</tbody></table></section>`;
    }
  };
  App.CHG.qlSearch = el => { App.state.ui.quotes.q = el.value; App.render(); };
  App.ACT.qlSt = el => { App.state.ui.quotes.st = el.dataset.v; App.render(); };

  /* =====================================================================
     QUOTE EDITOR (1b table / 1c timeline)
     ===================================================================== */
  const cur = () => Store.quote(App.state.params[0]);

  App.V.quote = {
    nav: 'quote', title: p => p[0],
    render(p) {
      const q = Store.quote(p[0]);
      if (!q) return `<div class="empty"><h2>ไม่พบใบเสนอราคา ${H(p[0])}</h2><p><a class="link" href="#/quotes">กลับไปรายการ</a></p></div>`;
      App.setCtx(q.id);
      const mode = p[1] === 'timeline' ? 'timeline' : 'table';
      const c = App.calc(q);
      const head = `
<div class="page-hd" style="align-items:flex-start">
  <div style="min-width:0">
    <div class="eyebrow"><a href="#/quotes" style="color:inherit">ใบเสนอราคา</a> / <b style="color:var(--ink)">${H(q.id)}</b></div>
    <h1>${H(q.title)} · ${H(q.client)}</h1>
    <div class="row wrap" style="margin-top:12px;gap:8px">
      <button class="pill" data-act="qDetails">${U.fmtRange(q.start, q.end)} (${U.DS[U.d(q.start).getDay()]}${q.end !== q.start ? '–' + U.DS[U.d(q.end).getDay()] : ''})</button>
      <button class="pill" data-act="qDetails">${U.n(q.pax)} ท่าน</button>
      <button class="pill" data-act="qDetails">ผู้ติดต่อ: ${H(q.contact || '—')}</button>
      <span class="pill gray">${H(D.STATUS[q.status])} · บันทึกอัตโนมัติ ${timeNow(q.updatedAt)}</span>
    </div>
  </div>
  <div class="row wrap">
    <div class="seg white"><button class="${mode === 'table' ? 'on' : ''}" data-act="qMode" data-v="table">ตาราง</button><button class="${mode === 'timeline' ? 'on' : ''}" data-act="qMode" data-v="timeline">ไทม์ไลน์</button></div>
    <button class="btn ghost" data-act="qDup">ทำสำเนา</button>
    ${q.status !== 'cancelled' && App.canQuote() ? ((q.items || []).length > 1 ? '<button class="btn ghost" data-act="qSplit">แยกใบเสนอราคา</button>'
      // one line: nothing to split; shown faded and says why when pressed (owner, 15 Dec 2026)
      : '<button class="btn ghost q-split-off" data-act="qSplit" aria-disabled="true" title="ต้องมีอย่างน้อย 2 รายการจึงจะแยกใบเสนอราคาได้">แยกใบเสนอราคา</button>') : ''}
    <a class="btn red" href="#/doc/${qid(q.id)}">ดูตัวอย่างและส่ง ${ICON.arrow}</a>
  </div>
</div>`;
      return head + (mode === 'table' ? this.table(q, c) : this.timeline(q, c));
    },

    table(q, c) {
      const secs = SEC.filter(s => s.id !== 'other' || q.items.some(i => i.sec === 'other'));
      const disc = q.discount || { type: 'pct', value: 0 };
      const dv = disc.type === 'pct' && [0, 5, 10].includes(Number(disc.value)) ? String(disc.value) : 'custom';
      const over = c.pct > 10.0001;
      return `
<div class="split">
  <div>
    <div class="col-hd"><span>รายการ</span><span>จำนวน</span><span style="text-align:right">ราคา/หน่วย</span><span style="text-align:right">รวม (฿)</span><span></span></div>
    ${secs.map(s => {
      const items = q.items.filter(i => i.sec === s.id);
      return `<section class="card sec"><div class="sec-hd"><span class="sq" style="background:${s.color}"></span><h3>${s.name}</h3><b class="num" style="font:600 16px var(--fh)">${U.n(c.by[s.id] || 0)}</b></div>
      ${items.map(it => `<div class="li">
        <div style="min-width:0"><div style="cursor:pointer" data-act="itemEdit" data-id="${it.id}"><div class="name">${H(it.name)}${it.free ? ' <span class="badge st-confirmed">ฟรี</span>' : ''}</div><div class="desc" style="white-space:pre-line">${H(it.desc || '')}</div></div>${dishTools(it)}</div>
        <div class="qcol"><span class="qty-chip"><input inputmode="numeric" data-change="itemF" data-id="${it.id}" data-f="q1" value="${H(it.q1)}" style="width:${String(it.q1).length + 1.5}ch" aria-label="จำนวน">${it.u1 && (it.q2 == null || it.sec !== 'food' || it.tbl) ? ' ' + H(it.u1) : ''}${it.q2 != null ? ` × <input inputmode="numeric" data-change="itemF" data-id="${it.id}" data-f="q2" value="${H(it.q2)}" style="width:${String(it.q2).length + 1.5}ch" aria-label="จำนวนครั้ง"> ${H(it.u2 || '')}` : ''}</span></div>
        <div class="pcol"><input class="price-in num" inputmode="decimal" data-change="itemF" data-id="${it.id}" data-f="price" value="${U.n(it.price)}" aria-label="ราคาต่อหน่วย"></div>
        <div class="tcol num b" style="text-align:right">${it.free ? 'แถม' : U.n(U.lineTotal(it))}${c.roomFree && it.sec === 'meet' && D.MEETING_ROOMS.some(r => r.id === it.ref) && !['banquet', 'cocktail'].includes(it.layout) ? '<div class="xs teal" style="font-weight:600">ฟรี · ไม่นำมาคิด</div>' : ''}</div>
        <button class="del" data-act="itemDel" data-id="${it.id}" aria-label="ลบรายการ">${ICON.trash}</button>
      </div>`).join('')}
      <button class="add-row" data-act="itemAdd" data-sec="${s.id}">+ เพิ่มรายการใน${s.name}</button></section>`;
    }).join('')}
    ${q.items.some(i => i.sec === 'other') ? '' : `<button class="link" data-act="itemAdd" data-sec="other" style="margin:4px 0 0 4px">+ เพิ่มบริการอื่น ๆ</button>`}
  </div>
  <aside class="sticky stack">
    <section class="card pad">
      <h2 style="margin-bottom:10px">สรุปยอด</h2>
      ${q.items.filter(i => i.sec === 'meet' && ['banquet', 'cocktail'].includes(i.layout)).map(i => D.MEETING_ROOMS.find(r => r.id === i.ref)).filter(r => r && r.minBanquet && Number(q.pax) < r.minBanquet).map(r => `<div class="note red" style="margin-bottom:10px">งานเลี้ยงที่${H(r.th || r.name)} ต้องการันตี ${r.minBanquet} ท่านขึ้นไป · ใบนี้ ${U.n(q.pax)} ท่าน</div>`).join('')}
      ${c.credit ? `<div class="sum-row"><span class="l">ยอดรวมรายการ</span><span class="num">${U.n2(c.gross)}</span></div>
      <div class="sum-row"><span class="l">หักค่าห้องประชุมด้วยค่าอาหาร<br><span class="xs muted">${c.roomFree ? 'ค่าบุฟเฟ่ต์กลางวัน/เบรกครอบคลุมค่าห้อง → ห้องประชุมฟรี' : 'ค่าเช่าห้องส่วนต่าง ' + U.n2(c.roomFee - c.credit) + ' บาท'}</span></span><span class="num red">−${U.n2(c.credit)}</span></div>` : ''}
      <div class="sum-row"><span class="l">ยอดรวมก่อนส่วนลด</span><span class="num">${U.n2(c.sub)}</span></div>
      <div class="sum-row"><span class="l">ส่วนลด</span><div class="seg" style="padding:3px">${['0', '5', '10'].map(v => `<button class="${dv === v ? 'on' : ''}" data-act="qDisc" data-v="${v}" style="height:28px">${v}%</button>`).join('')}<button class="${dv === 'custom' ? 'on' : ''}" data-act="qDisc" data-v="custom" style="height:28px">${dv === 'custom' ? (disc.type === 'amt' ? U.n(disc.value) + ' ฿' : disc.value + '%') : 'กำหนดเอง'}</button></div></div>
      <div class="sum-row" style="justify-content:flex-end"><span class="num red">−${U.n2(c.disc)}</span></div>
      <div class="sum-row"><span class="l">ราคาก่อน Service Charge และ VAT</span><span class="num">${U.n2(c.base)}</span></div>
      <div class="sum-row"><span class="l">ค่าบริการ ${Math.round(Store.db.settings.service * 100)}%</span><span class="num">${U.n2(c.svc)}</span></div>
      <div class="sum-row"><span class="l">รวมก่อน VAT</span><span class="num">${U.n2(c.pre)}</span></div>
      <div class="sum-row"><span class="l">ภาษีมูลค่าเพิ่ม ${Math.round(Store.db.settings.vat * 100)}%</span><span class="num">${U.n2(c.vat)}</span></div>
      <div class="net"><div class="small" style="opacity:.75">ยอดสุทธิ</div><div class="v num">฿${U.n2(c.net)}</div><div class="small" style="opacity:.75">เฉลี่ย ${U.n(Math.round(c.perPax))} บาท / ท่าน</div></div>
      ${over ? (q.approval === 'approved' ? `<div class="note" style="margin-top:12px;background:var(--teal-soft);color:var(--teal-d)">ส่วนลด ${U.n(c.pct, 1)}% อนุมัติแล้ว</div>` :
        `<div class="note red" style="margin-top:12px">ส่วนลดเกิน 10% ต้องขออนุมัติผู้จัดการฝ่ายขาย${App.can('discount_over') ? ` · <button class="link red" data-act="qApprove" style="font-weight:700">อนุมัติ</button>` : ''}</div>`) :
        `<div class="small muted" style="margin-top:12px">ส่วนลดเกิน 10% ต้องขออนุมัติผู้จัดการฝ่ายขาย</div>`}
    </section>
    <section class="card pad">
      <div class="sum-row"><span class="l">ยืนราคาถึง</span><b>${U.fmtD(q.validUntil)}</b></div>
      <div class="sum-row"><span class="l">มัดจำ</span><b style="text-align:right">${H(q.deposit || '—')}</b></div>
      <div class="sum-row"><span class="l">กันห้องประชุมไว้</span><b class="${q.holdUntil ? 'red' : ''}">${q.holdUntil ? 'กันห้องไว้ถึง ' + U.fmtD(q.holdUntil, { year: false }) : '—'}</b></div>
      <button class="link" data-act="qDetails" style="margin-top:8px">แก้ไขข้อมูลลูกค้าและเงื่อนไข</button>
    </section>
    <section class="card pad">
      <div class="between" style="margin-bottom:12px"><h3>สถานะ</h3>${App.statusBadge(q)}</div>
      ${apprStep(q)}
      <div class="row wrap">
        ${q.status === 'draft' ? `<button class="btn teal sm" data-act="qAskOk">ส่งขออนุมัติ</button>` : ''}
        ${(q.status === 'draft' || q.status === 'pending') && q.bookOk ? `<button class="btn teal sm" data-act="qStatus" data-v="tentative">ไปขั้นรอยืนยันการจอง</button>` : ''}
        ${q.status === 'tentative' && !q.custOk ? `<button class="btn teal sm" data-act="qCustOk">ลูกค้ายืนยันการจอง</button>` : ''}
        ${q.status === 'confirmed' ? `<button class="btn ghost sm" data-act="qToBeo">ใบฟังก์ชัน</button>` : ''}${App.holding(q) ? `<a class="btn ghost sm" href="#/staff/${qid(q.id)}">จัดรอบพนักงาน</a>` : ''}
        ${q.status !== 'cancelled' ? `<button class="btn ghost sm" data-act="qStatus" data-v="cancelled" style="color:var(--red)">ยกเลิก</button>` : `<button class="btn ghost sm" data-act="qStatus" data-v="draft">กู้คืนเป็นร่าง</button>`}
      </div>
      ${q.status === 'tentative' && !App.beoOfQ(q.id) ? `<div class="xs muted" style="margin-top:10px">ออกใบฟังก์ชันได้หลังผู้ดูแลระบบอนุมัติจัดงาน</div>` : ''}
      ${eventOkBox(q)}
      ${bookOkBox(q)}
      ${canDelQ() ? `<button class="btn ghost red sm" style="width:100%;margin-top:12px" data-act="qDelete" data-id="${H(q.id)}">ลบใบเสนอราคา</button>` : ''}
      ${q.history && q.history.length ? `<div class="hr"></div><div class="small muted" style="margin-bottom:6px">ประวัติ</div>${q.history.slice(0, 5).map((h, i) => `<div class="row small" style="padding:4px 0;align-items:flex-start"><i class="dot" style="margin-top:6px;background:${i ? '#cfccc2' : 'var(--teal)'}"></i><span class="muted">${H(h.t)} — ${U.fmtD(h.at.slice(0, 10), { year: false })} ${h.at.slice(11, 16)}</span></div>`).join('')}` : ''}
    </section>
    ${overlapCard(q)}
    ${App.otCard ? App.otCard(q) : ''}
  </aside>
</div>`;
    },

    /* ---------- timeline ---------- */
    timeline(q, c) {
      const days = U.daysOf(q.start, q.end);
      const ui = App.state.ui.tl || (App.state.ui.tl = { f: 'all', s: '' });
      let h0 = 8, h1 = 22;
      for (const it of q.items) for (const s of it.sched || []) { h0 = Math.min(h0, Math.floor(U.hm(s.start))); h1 = Math.max(h1, Math.ceil(U.hm(s.end))); }
      const PX = 46, H0 = h0, height = (h1 - h0) * PX;
      const hours = []; for (let h = h0; h <= h1; h++) hours.push(h);
      const rooms = q.items.filter(i => i.sec === 'room');
      const roomTotal = rooms.reduce((a, i) => a + U.lineTotal(i), 0);
      const dayStats = days.map((d, i) => {
        const its = q.items.filter(it => (it.sched || []).some(s => s.day === i + 1));
        let tot = 0;
        for (const it of q.items) {
          const n = (it.sched || []).length, k = (it.sched || []).filter(s => s.day === i + 1).length;
          if (n) tot += U.lineTotal(it) * k / n;
        }
        return { n: its.length, tot };
      });
      const evClass = it => {
        if (it.sec === 'meet') return it.ref && it.ref.startsWith('svc:') ? 'other' : 'meet';
        const f = D.FOOD.find(x => x.id === it.ref);
        if (f && (f.cat === 'gala' || f.cat === 'wedding')) return 'gala';
        if (f && f.cat === 'lunch') return 'food big';
        return 'food';
      };
      const svcNoSched = q.items.filter(i => i.sec === 'meet' && i.ref && i.ref.startsWith('svc:') && !(i.sched || []).length);
      const cols = days.map((d, di) => {
        const evs = [];
        for (const it of q.items) (it.sched || []).forEach((s, si) => {
          if (s.day !== di + 1) return;
          const top = (U.hm(s.start) - H0) * PX, ht = Math.max(22, (U.hm(s.end) - U.hm(s.start)) * PX - 2);
          const cls = evClass(it);
          let inner;
          if (cls === 'meet') inner = `<b>${H(it.name.split(' — ')[0])}</b><br>${H((D.LAYOUTS.find(l => l.id === it.layout) || {}).name || '')} ${U.n(q.pax)}<br>${s.start}–${s.end}${svcNoSched.map(x => '<br>+ ' + H(x.name)).join('')}`;
          else if (cls === 'gala') inner = `<b>Gala dinner ${s.start}–${s.end}</b><br>${H(it.name)}${s.place ? ' · ' + H(s.place) : ''}<br>${U.n(it.q1)} × ${U.n(it.price)} = ${U.n(it.q1 * it.price)} ฿`;
          else if (cls === 'food big') inner = `<b>${s.start}–${s.end}</b><br>${H(it.name)}`;
          else inner = `<b>${s.start}</b> ${H(it.name)}`;
          evs.push(`<div class="ev ${cls}" style="top:${top + 2}px;height:${ht}px" data-act="schedEdit" data-id="${it.id}" data-i="${si}">${inner}</div>`);
        });
        return `<div><div style="margin-bottom:10px"><h3>วันที่ ${di + 1} · ${U.DS[U.d(d).getDay()]} ${U.fmtD(d, { year: false })}</h3><div class="small muted">${dayStats[di].n} รายการ · ${U.n(Math.round(dayStats[di].tot))} ฿</div></div>
          <div class="tl-col" data-day="${di + 1}" style="height:${height}px">${hours.map(h => `<div class="hl" style="top:${(h - H0) * PX}px"></div>`).join('')}${evs.join('')}</div></div>`;
      });
      const lib = App.V.quote.libItems().filter(x => (ui.f === 'all' || x.kind === ui.f) && (!ui.s || x.name.toLowerCase().includes(ui.s.toLowerCase())));
      return `
<div class="tl-wrap">
  <div style="min-width:0">
    ${rooms.length ? `<div style="background:var(--yellow);border-radius:12px;padding:12px 16px;margin:0 0 14px 66px;display:flex;gap:12px;align-items:center;flex-wrap:wrap"><b>ห้องพัก</b><span style="flex:1;min-width:200px" class="small">${rooms.map(r => H(r.name) + ' ' + r.q1 + ' ห้อง').join(' · ')} · เช็กอิน ${U.fmtD(q.start, { year: false })}</span><b class="num">${U.n(roomTotal)} ฿</b></div>` : ''}
    <div class="tl-days" style="--days:${days.length}">
      <div class="tl-hours" style="height:${height}px;margin-top:58px">${hours.map(h => `<div style="top:${(h - H0) * PX}px">${String(h).padStart(2, '0')}:00</div>`).join('')}</div>
      ${cols.join('')}
    </div>
  </div>
  <aside class="card pad sticky">
    <h3 style="margin-bottom:12px">คลังรายการ</h3>
    <input class="input fill sm" placeholder="ค้นหาเมนู แพ็กเกจ…" value="${H(ui.s)}" data-change="tlSearch" aria-label="ค้นหาคลังรายการ">
    <div class="row wrap" style="margin:12px 0;gap:6px">${[['all', 'ทั้งหมด'], ['food', 'อาหาร'], ['meet', 'ห้อง'], ['other', 'บริการเสริม']].map(([k, l]) => `<button class="chip ${ui.f === k ? 'on' : ''}" style="height:30px" data-act="tlF" data-v="${k}">${l}</button>`).join('')}</div>
    <div class="small muted" style="margin-bottom:10px">ลากรายการไปวางบนช่วงเวลา หรือแตะเพื่อเลือกวัน/เวลา</div>
    <div style="max-height:56vh;overflow:auto;padding-right:2px">${lib.map(x => `<div class="lib-item" draggable="true" data-lib="${H(x.key)}" data-act="libTap" data-key="${H(x.key)}"><span class="bar-l ${x.kind}"></span><div style="flex:1;min-width:0"><div style="font-weight:500;font-size:13.5px">${H(x.name)}</div><div class="xs muted">${H(x.sub)}</div></div><b class="num small">${U.n(x.price)}</b></div>`).join('')}</div>
  </aside>
</div>
<div class="bottom-dock">
  <span class="small" style="opacity:.8">จำนวนผู้เข้าร่วม</span>
  <span class="stepper"><button class="minus" data-act="paxStep" data-v="-1" aria-label="ลด">−</button><input inputmode="numeric" value="${q.pax}" data-change="paxSet" aria-label="จำนวนผู้เข้าร่วม"><button class="plus" data-act="paxStep" data-v="1" aria-label="เพิ่ม">+</button></span>
  <span class="small" style="opacity:.7;flex:1;min-width:200px">ก่อนส่วนลด ${U.n(c.sub)} · ส่วนลด ${U.n(c.pct, c.pct % 1 ? 1 : 0)}% · รวม Service ${Math.round(Store.db.settings.service * 100)}% + VAT ${Math.round(Store.db.settings.vat * 100)}%</span>
  <div style="text-align:right"><div class="xs" style="opacity:.6">ยอดสุทธิ</div><div style="font:700 26px var(--fh);color:var(--yellow)" class="num">฿${U.n2(c.net)}</div></div>
  <a class="btn red" href="#/doc/${qid(q.id)}">สร้างใบเสนอราคา ${ICON.arrow}</a>
</div>`;
    },
    libItems() {
      const out = [];
      D.FOOD.filter(f => f.cat !== 'package').forEach(f => out.push({ key: 'food:' + f.id, kind: 'food', name: f.name, sub: (D.FOOD_CATS.find(c => c.id === f.cat) || {}).name + (f.sub ? ' · ' + f.sub : ''), price: f.price }));
      D.MEETING_ROOMS.forEach(r => out.push({ key: 'meet:' + r.id, kind: 'meet', name: r.name, sub: 'ห้องประชุม ' + (r.cap.classroom[1] ? r.cap.classroom[0] + '–' + r.cap.classroom[1] + ' ท่าน' : 'กลางแจ้ง'), price: r.full }));
      D.SERVICES.forEach(s => out.push({ key: 'svc:' + s.id, kind: 'other', name: s.name, sub: 'บริการเสริม', price: s.price }));
      return out;
    },
    after(p) {
      if (p[1] !== 'timeline') return;
      document.querySelectorAll('.lib-item').forEach(el => el.addEventListener('dragstart', e => { e.dataTransfer.setData('text/plain', el.dataset.lib); e.dataTransfer.effectAllowed = 'copy'; }));
      document.querySelectorAll('.tl-col').forEach(col => {
        col.addEventListener('dragover', e => { e.preventDefault(); col.classList.add('drop'); });
        col.addEventListener('dragleave', () => col.classList.remove('drop'));
        col.addEventListener('drop', e => {
          e.preventDefault(); col.classList.remove('drop');
          const key = e.dataTransfer.getData('text/plain'); if (!key) return;
          const q = cur(); let h0 = 8;
          for (const it of q.items) for (const s of it.sched || []) h0 = Math.min(h0, Math.floor(U.hm(s.start)));
          const y = e.clientY - col.getBoundingClientRect().top;
          const t = Math.round((h0 + y / 46) * 2) / 2;
          addFromLib(q, key, Number(col.dataset.day), U.fromHm(U.clamp(t, 6, 23)));
        });
      });
    }
  };

  function defaultDur(key) {
    const [k, id] = key.split(':');
    if (k === 'meet') return 8.5;
    if (k === 'svc') return 8;
    const f = D.FOOD.find(x => x.id === id) || {};
    return { coffee: 0.5, lunch: 1, gala: 3, cocktail: 2, wedding: 4 }[f.cat] || 1;
  }
  function addFromLib(q, key, day, start) {
    const [k, id] = key.split(':');
    const end = U.fromHm(Math.min(24, U.hm(start) + defaultDur(key)));
    const ref = k === 'svc' ? 'svc:' + id : id;
    let it = q.items.find(i => i.ref === ref);
    const s = { day, start, end, place: '' };
    if (it) {
      it.sched = it.sched || []; it.sched.push(s);
      if (it.sec === 'food' && it.q2 != null) it.q2 = it.sched.length;
      if (it.sec === 'meet') it.q1 = new Set(it.sched.map(x => x.day)).size;
    } else {
      if (k === 'food') { const f = D.FOOD.find(x => x.id === id); it = D.tblFit(D.foodItem(id, /โต๊ะ/.test(f.unit) ? Math.ceil(q.pax / 10) : q.pax, /โต๊ะ|งาน/.test(f.unit) && !f.tbl ? null : 1, f.place || '', [s]), q.pax); }
      else if (k === 'meet') { it = D.meetItem(id, 1, 'classroom', { pax: q.pax, desc: start + '–' + end, sched: [s] }); }
      else { it = D.svcItem(id, 1, [s]); }
      q.items.push(it);
    }
    App.touch(q); App.render(); App.toast('เพิ่ม ' + it.name + ' วันที่ ' + day + ' เวลา ' + start);
  }

  App.splitQuote = function (q, ids, title) {
    const all = q.items.slice(), moved = all.filter(i => ids.has(i.id)), kept = all.filter(i => !ids.has(i.id));
    const n = JSON.parse(JSON.stringify(q)), now = U.nowTH();
    n.id = Store.nextId('QT'); n.title = title; n.items = JSON.parse(JSON.stringify(moved)); n.splitFrom = q.id;
    n.history = [{ at: now, t: 'แยกจาก ' + q.id + ' (' + moved.length + ' รายการ) · สถานะอนุมัติตามใบเดิม' }]; n.views = 0; n.createdAt = n.updatedAt = now;
    delete n.docEdit; // the paper's typed-over texts belong to the old quotation
    // a discount in baht is shared by the two quotations in proportion to their totals (a % discount stays as it is)
    if (q.discount && q.discount.type === 'amt' && Number(q.discount.value)) {
      const sub = x => U.calc(Object.assign({}, q, { items: x, discount: null }), Store.db.settings).sub, a = sub(moved), b = sub(kept), v = Number(q.discount.value) || 0;
      const part = a + b ? Math.round(v * a / (a + b) * 100) / 100 : 0;
      n.discount = Object.assign({}, q.discount, { value: part }); q.discount = Object.assign({}, q.discount, { value: Math.round((v - part) * 100) / 100 });
    }
    q.items = kept;
    Store.db.quotes.push(n);
    // the new quotation joins the function sheet of the old one; its lines are on the sheet already, so nothing is added there
    const b = App.beoOfQ(q.id);
    if (b) b.quoteIds = (b.quoteIds || []).concat(n.id);
    App.touch(q, 'แยก ' + moved.length + ' รายการไปใบเสนอราคา ' + n.id);
    return n;
  };
  Object.assign(App.ACT, {
    qMode(el) { const q = cur(); App.go('#/quote/' + qid(q.id) + (el.dataset.v === 'timeline' ? '/timeline' : '')); },
    tlF(el) { App.state.ui.tl.f = el.dataset.v; App.render(); },
    libTap(el) {
      const q = cur(), days = U.daysOf(q.start, q.end);
      App.modal(`<h2>เพิ่มลงไทม์ไลน์</h2><div class="g2 grid">
        <div><label class="f">วัน</label><select class="input" name="day">${days.map((d, i) => `<option value="${i + 1}">วันที่ ${i + 1} · ${U.fmtD(d, { year: false })}</option>`).join('')}</select></div>
        <div><label class="f">เวลาเริ่ม</label><input class="input" type="time" name="start" value="10:00" step="900"></div></div>
        <div class="acts"><button class="btn ghost" data-act="closeModal">ยกเลิก</button><button class="btn red" id="okAdd">เพิ่ม</button></div>`,
      bg => bg.querySelector('#okAdd').onclick = () => { const f = App.formData(bg); App.closeModal(); addFromLib(q, el.dataset.key, Number(f.day), f.start || '10:00'); });
    },
    schedEdit(el) {
      const q = cur(), it = q.items.find(i => i.id === el.dataset.id), idx = Number(el.dataset.i), s = it.sched[idx], days = U.daysOf(q.start, q.end);
      App.modal(`<h2>${H(it.name)}</h2>
        <div class="grid g3"><div><label class="f">วัน</label><select class="input" name="day">${days.map((d, i) => `<option value="${i + 1}" ${s.day === i + 1 ? 'selected' : ''}>วันที่ ${i + 1}</option>`).join('')}</select></div>
        <div><label class="f">เริ่ม</label><input class="input" type="time" name="start" value="${H(s.start)}"></div><div><label class="f">สิ้นสุด</label><input class="input" type="time" name="end" value="${H(s.end)}"></div></div>
        <div class="field"><label class="f">สถานที่</label><input class="input" name="place" value="${H(s.place || '')}"></div>
        <div class="acts"><button class="btn ghost" id="del" style="color:var(--red);margin-right:auto">ลบช่วงเวลานี้</button><button class="btn ghost" data-act="closeModal">ยกเลิก</button><button class="btn red" id="ok">บันทึก</button></div>`, bg => {
        bg.querySelector('#ok').onclick = () => { const f = App.formData(bg); Object.assign(s, { day: Number(f.day), start: f.start, end: f.end, place: f.place }); App.closeModal(); App.touch(q); App.render(); };
        bg.querySelector('#del').onclick = () => {
          it.sched.splice(idx, 1);
          if (it.sec === 'food' && it.q2 != null) it.q2 = Math.max(it.sched.length, 0);
          if (it.sec === 'meet' && it.sched.length) it.q1 = new Set(it.sched.map(x => x.day)).size;
          if (!it.sched.length && it.sec === 'food') q.items = q.items.filter(i => i !== it);
          App.closeModal(); App.touch(q); App.render();
        };
      });
    },
    paxStep(el) { setPax(cur(), cur().pax + Number(el.dataset.v)); },
    qDisc(el) {
      const q = cur(), v = el.dataset.v;
      if (v !== 'custom') { setDisc(q, { type: 'pct', value: Number(v) }); return; }
      App.modal(`<h2>ส่วนลดกำหนดเอง</h2><div class="grid g2"><div><label class="f">ประเภท</label><select class="input" name="type"><option value="pct">เปอร์เซ็นต์ (%)</option><option value="amt" ${q.discount.type === 'amt' ? 'selected' : ''}>จำนวนเงิน (฿)</option></select></div>
        <div><label class="f">มูลค่า</label><input class="input" name="value" inputmode="decimal" value="${H(q.discount.value)}"></div></div>
        <div class="acts"><button class="btn ghost" data-act="closeModal">ยกเลิก</button><button class="btn red" id="ok">ใช้ส่วนลด</button></div>`,
      bg => bg.querySelector('#ok').onclick = () => { const f = App.formData(bg); App.closeModal(); setDisc(q, { type: f.type, value: Math.max(0, parseFloat(String(f.value).replace(/,/g, '')) || 0) }); });
    },
    qApprove() { const q = cur(); q.approval = 'approved'; App.touch(q, 'อนุมัติส่วนลด ' + U.n(App.calc(q).pct, 1) + '%'); App.render(); },
    qDelete(el) {
      const q = Store.quote(el.dataset.id); if (!q) return;
      if (!canDelQ()) { App.toast('เฉพาะผู้ดูแลระบบและผู้จัดการฝ่ายขายที่ลบใบเสนอราคาได้'); return; }
      const db = Store.db, beos = db.beos.filter(b => b.quoteId === q.id), joined = db.beos.filter(b => b.quoteId !== q.id && App.beoQids(b).includes(q.id)), plan = !!db.staff[q.id];
      const also = [beos.length ? 'ใบฟังก์ชัน ' + beos.map(b => b.id).join(', ') + (beos.some(b => App.beoQids(b).length > 1) ? ' (ใบที่รวมใบเสนอราคาอื่นไว้จะย้ายไปใช้ใบเสนอราคาที่เหลือแทน ไม่ถูกลบ)' : '') : '', joined.length ? 'รายการของใบนี้ในใบฟังก์ชัน ' + joined.map(b => b.id).join(', ') : '', plan ? 'แผนรอบพนักงานของงานนี้' : ''].filter(Boolean);
      App.modal(`<h2>ลบใบเสนอราคานี้?</h2><p class="muted" style="margin-top:-8px">${H(q.id)} · ${H(q.client)} · ${H(q.title)}</p>
        ${also.length ? `<div class="note" style="margin-bottom:10px">จะลบ ${H(also.join(' และ '))} ที่ผูกกับใบเสนอนี้ไปด้วย</div>` : ''}
        <p class="small">ลบแล้วกู้คืนไม่ได้ — ถ้าลูกค้าแค่ยกเลิกงาน แนะนำให้ใช้ปุ่ม “ยกเลิก” แทนเพื่อเก็บประวัติไว้</p>
        <div class="acts"><button class="btn ghost" data-act="closeModal">ยกเลิก</button><button class="btn red" id="qdYes">ลบใบเสนอราคา</button></div>`, bg => bg.querySelector('#qdYes').onclick = () => {
        db.quotes = db.quotes.filter(x => x.id !== q.id);
        // a function sheet that joins other quotations loses only this one (the next becomes its main quotation)
        db.beos.forEach(b => { if (App.beoQids(b).length > 1 && App.beoQids(b).includes(q.id)) { const rest = App.beoQids(b).filter(x => x !== q.id); b.quoteId = rest[0]; b.quoteIds = rest.slice(1); } });
        db.beos = db.beos.filter(b => b.quoteId !== q.id);
        delete db.staff[q.id];
        if (App.state.ctx === q.id) App.setCtx('');
        if (App.state.ui.staffQ === q.id) { App.state.ui.staffQ = null; App.state.ui.staff = null; }
        Store.save(); App.closeModal();
        if (location.hash.startsWith('#/quote/')) App.go('#/quotes'); else App.render();
        App.toast('ลบใบเสนอราคา ' + q.id + ' แล้ว');
      });
    },
    qStatus(el) {
      const q = cur(), v = el.dataset.v;
      // held / confirmed only after the admin approved the quotation (อนุมัติใบเสนอราคา)
      if ((v === 'tentative' || v === 'confirmed') && !q.bookOk && App.me().role !== 'admin') { App.toast('ต้องให้ผู้ดูแลระบบอนุมัติใบเสนอราคาก่อน'); return; }
      if (v === 'confirmed' && App.me().role !== 'admin') { App.toast('ต้องให้ผู้ดูแลระบบอนุมัติจัดงาน'); return; }
      if ((v === 'tentative' || v === 'confirmed') && !App.overlapOk(q)) {
        App.toast('ห้องประชุมทับเวลากับการจองอื่น — ต้องให้ผู้ดูแลระบบอนุมัติก่อน'); document.getElementById('qOverlap')?.scrollIntoView({ behavior: 'smooth', block: 'center' }); return;
      }
      const run = () => {
        q.status = v; if (v === 'draft' || v === 'cancelled') { delete q.custOk; delete q.eventOk; }
        if (v === 'tentative' && !q.holdUntil) q.holdUntil = U.addDays(U.today(), 10);
        App.touch(q, 'เปลี่ยนสถานะเป็น ' + D.STATUS[v]); App.render(); App.toast('อัปเดตสถานะแล้ว');
      };
      if (v === 'cancelled') App.confirm('ยกเลิกใบเสนอราคา ' + q.id + '?', run, 'ยกเลิกใบเสนอ'); else run();
    },
    /* แยกใบเสนอราคา (owner, 15 Dec 2026): ticked lines move to a new quotation of the same customer and event, with the
       same approvals and status as this one; on a function sheet the new quotation is joined to it at once */
    qSplit() {
      const q = cur(); if (!q || !App.canQuote()) return;
      if ((q.items || []).length < 2) { App.toast('ต้องมีอย่างน้อย 2 รายการจึงจะแยกใบเสนอราคาได้ — เพิ่มรายการก่อน แล้วกดแยกอีกครั้ง'); return; }
      const SEC = { meet: 'ห้องประชุม', food: 'อาหารและเครื่องดื่ม', room: 'ห้องพัก', other: 'บริการอื่นๆ' };
      const secs = [...new Set(q.items.map(i => i.sec || 'other'))];
      const b = App.beoOfQ(q.id);
      App.modal(`<h2>แยกใบเสนอราคา</h2><p class="muted" style="margin-top:-8px">${H(q.id)} · ${H(q.client)} · ${H(q.title)}</p>
        <p class="small">ติ๊กรายการที่จะย้ายไปใบเสนอราคาใหม่ ใบใหม่ใช้ลูกค้า วันงาน และจำนวนคนเดียวกัน พร้อมสถานะอนุมัติตามใบนี้${b ? ` และจะรวมอยู่ในใบฟังก์ชัน ${H(b.id)} เดิม` : ''}</p>
        <div class="qs-list">${secs.map(k => `<div class="qs-sec"><label class="qs-row qs-all"><input type="checkbox" data-sec="${k}"> <b>${H(SEC[k] || k)}</b> <span class="xs muted">(ทั้งหมวด)</span></label>
          ${q.items.filter(i => (i.sec || 'other') === k).map(i => `<label class="qs-row"><input type="checkbox" data-id="${H(i.id)}" data-s="${k}"> <span>${H(i.name)}${i.desc ? `<span class="xs muted"> · ${H(i.desc)}</span>` : ''}</span><span class="num small">${i.free ? 'แถม' : U.n(U.lineTotal(i))}</span></label>`).join('')}</div>`).join('')}</div>
        <label class="f" for="qsTitle" style="margin-top:12px">ชื่องานของใบใหม่</label><input class="input" id="qsTitle" value="${H(q.title + ' (' + (SEC[q.items[q.items.length - 1].sec] || 'แยก') + ')')}">
        <div class="note" id="qsWarn" style="margin-top:10px;display:none"></div>
        <div class="acts"><button class="btn ghost" data-act="closeModal">ยกเลิก</button><button class="btn red" id="qsGo" disabled>แยกเป็นใบใหม่</button></div>`, bg => {
        const boxes = () => [...bg.querySelectorAll('input[data-id]')], go = bg.querySelector('#qsGo'), warn = bg.querySelector('#qsWarn');
        const sync = () => {
          const on = boxes().filter(x => x.checked).length, all = boxes().length;
          bg.querySelectorAll('input[data-sec]').forEach(s => { const l = boxes().filter(x => x.dataset.s === s.dataset.sec); s.checked = l.every(x => x.checked); s.indeterminate = !s.checked && l.some(x => x.checked); });
          go.disabled = !on || on === all; go.textContent = on ? 'แยก ' + on + ' รายการเป็นใบใหม่' : 'แยกเป็นใบใหม่';
          warn.style.display = on === all ? '' : 'none'; warn.textContent = 'ต้องเหลือรายการไว้ในใบเดิมอย่างน้อย 1 รายการ';
          // the title follows the section(s) picked
          const ss = [...new Set(boxes().filter(x => x.checked).map(x => x.dataset.s))], t = bg.querySelector('#qsTitle');
          if (!t.dataset.typed && ss.length) t.value = q.title + ' (' + ss.map(k => SEC[k] || k).join(' + ') + ')';
        };
        bg.querySelector('#qsTitle').oninput = e => { e.target.dataset.typed = '1'; };
        bg.querySelectorAll('input[data-sec]').forEach(s => s.onchange = () => { boxes().filter(x => x.dataset.s === s.dataset.sec).forEach(x => { x.checked = s.checked; }); sync(); });
        boxes().forEach(x => x.onchange = sync); sync();
        go.onclick = () => {
          const ids = new Set(boxes().filter(x => x.checked).map(x => x.dataset.id)); if (!ids.size || ids.size === q.items.length) return;
          const title = bg.querySelector('#qsTitle').value.trim() || q.title;
          const n = App.splitQuote(q, ids, title); App.closeModal();
          App.toast('แยกเป็น ' + n.id + ' แล้ว' + (App.beoOfQ(n.id) ? ' · รวมอยู่ในใบฟังก์ชัน ' + App.beoOfQ(n.id).id : ''));
          App.go('#/quote/' + qid(n.id));
        };
      });
    },
    qDup() {
      const q = cur(), n = JSON.parse(JSON.stringify(q));
      n.id = Store.nextId('QT'); n.status = 'draft'; n.history = []; n.views = 0; n.approval = null; n.holdUntil = ''; delete n.bookOk; delete n.askOk; delete n.okBack; delete n.custOk; delete n.eventOk;
      n.createdAt = n.updatedAt = U.nowTH();
      n.items.forEach(i => i.id = U.uid('i'));
      n.history.unshift({ at: n.createdAt, t: 'สร้างจากสำเนา ' + q.id });
      Store.db.quotes.push(n); Store.save(); App.toast('ทำสำเนาเป็น ' + n.id); App.go('#/quote/' + qid(n.id));
    },
    qToBeo() {
      const q = cur(); const b = App.beoOfQ(q.id);
      // a function sheet is issued only from a quotation the admin approved (อนุมัติใบเสนอราคา)
      if (!b && !q.bookOk) { App.toast('ต้องให้ผู้ดูแลระบบอนุมัติใบเสนอราคาก่อน จึงออกใบฟังก์ชันได้'); return; }
      if (!b && q.status !== 'confirmed') { App.toast('ออกใบฟังก์ชันได้หลังลูกค้ายืนยันการจอง'); return; }
      if (b) App.go('#/beo/' + qid(b.id)); else { const nb = App.makeBEO(q); App.go('#/beo/' + qid(nb.id)); }
    },
    qDetails() { detailsModal(cur()); },
    itemDel(el) { const q = cur(); const it = q.items.find(i => i.id === el.dataset.id); q.items = q.items.filter(i => i !== it); App.touch(q); App.render(); App.toast('ลบ ' + it.name + ' แล้ว'); },
    itemEdit(el) { itemModal(cur(), cur().items.find(i => i.id === el.dataset.id)); },
    dishPick(el) { const q = cur(), it = q.items.find(i => i.id === el.dataset.id); if (it) dishModal(q, it); },
    itemAdd(el) { addItemModal(cur(), el.dataset.sec); }
  });
  Object.assign(App.CHG, {
    itemF(el) {
      const q = cur(), it = q.items.find(i => i.id === el.dataset.id), f = el.dataset.f;
      const v = parseFloat(String(el.value).replace(/,/g, ''));
      it[f] = isNaN(v) ? 0 : Math.max(0, v);
      App.touch(q); App.render();
    },
    tlSearch(el) { App.state.ui.tl.s = el.value; App.render(); },
    paxSet(el) { setPax(cur(), parseInt(el.value, 10) || 0); }
  });

  function setPax(q, n) {
    n = Math.max(1, n); const old = q.pax;
    q.items.forEach(it => { if (it.sec === 'food' && Number(it.q1) === old && !/โต๊ะ|งาน/.test(it.u1 || '')) it.q1 = n; });
    q.pax = n; App.touch(q); App.render();
  }
  function setDisc(q, d) {
    q.discount = d; q.approval = null;
    const c = App.calc(q);
    if (c.pct > 10.0001) { q.approval = App.can('discount_over') ? 'approved' : 'pending'; }
    App.touch(q, 'ปรับส่วนลดเป็น ' + (d.type === 'amt' ? U.n(d.value) + ' ฿' : d.value + '%')); App.render();
  }

  function detailsModal(q, isNew) {
    App.modal(`<h2>ข้อมูลลูกค้าและงาน</h2>
      <div class="field"><label class="f">ชื่องาน</label><input class="input" name="title" value="${H(q.title)}"></div>
      <div class="grid g2" style="margin-top:14px"><div><label class="f">ลูกค้า (ชื่อย่อ)</label><input class="input" name="client" value="${H(q.client)}"></div><div><label class="f">ชื่อบริษัท/หน่วยงานเต็ม</label><input class="input" name="clientFull" value="${H(q.clientFull || '')}"></div>
      <div><label class="f">ผู้ติดต่อ</label><input class="input" name="contact" value="${H(q.contact || '')}"></div><div><label class="f">โทรศัพท์</label><input class="input" name="phone" type="tel" value="${H(q.phone || '')}"></div>
      <div><label class="f">อีเมล</label><input class="input" name="email" type="email" value="${H(q.email || '')}"></div><div><label class="f">สำเนาถึง (คั่นด้วย ,)</label><input class="input" name="cc" value="${H((q.cc || []).join(', '))}"></div>
      <div><label class="f">วันเริ่มงาน</label><input class="input" type="date" name="start" value="${H(q.start)}"></div><div><label class="f">วันสิ้นสุด</label><input class="input" type="date" name="end" value="${H(q.end)}"></div>
      <div><label class="f">จำนวนผู้เข้าร่วม</label><input class="input" name="pax" inputmode="numeric" value="${H(q.pax)}"></div><div><label class="f">เลขผู้เสียภาษี</label><input class="input" name="taxId" value="${H(q.taxId || '')}"></div>
      <div><label class="f">ยืนราคาถึง</label><input class="input" type="date" name="validUntil" value="${H(q.validUntil || '')}"></div><div><label class="f">กันห้องประชุมไว้ถึง</label><input class="input" type="date" name="holdUntil" value="${H(q.holdUntil || '')}"></div></div>
      <div class="field" style="margin-top:14px"><label class="f">ที่อยู่</label><input class="input" name="address" value="${H(q.address || '')}"></div>
      <div class="field"><label class="f">เงื่อนไขมัดจำ</label><input class="input" name="deposit" value="${H(q.deposit || '')}"></div>
      <div class="field"><label class="f">บันทึกติดตาม (แสดงในหน้าแรก)</label><input class="input" name="followUp" value="${H(q.followUp || '')}"></div>
      <div class="acts"><button class="btn ghost" data-act="closeModal">ยกเลิก</button><button class="btn red" id="ok">บันทึก</button></div>`, bg => {
      const st = bg.querySelector('[name=start]'), en = bg.querySelector('[name=end]');
      let len = q.end >= q.start ? U.diffDays(q.start, q.end) : 0;
      st.onchange = () => { if (st.value) en.value = U.addDays(st.value, len); };
      en.onchange = () => { if (en.value && st.value && en.value >= st.value) len = U.diffDays(st.value, en.value); };
      bg.querySelector('#ok').onclick = () => {
        const f = App.formData(bg), oldDays = U.daysOf(q.start, q.end).length;
        if (!f.start) { App.toast('กรุณาระบุวันงาน'); return; }
        if (!f.end || f.end < f.start) f.end = f.start;
        const oldPax = q.pax;
        Object.assign(q, { title: f.title, client: f.client, clientFull: f.clientFull, contact: f.contact, phone: f.phone, email: f.email, cc: f.cc.split(',').map(s => s.trim()).filter(Boolean),
          start: f.start, end: f.end, taxId: f.taxId, validUntil: f.validUntil, holdUntil: f.holdUntil, address: f.address, deposit: f.deposit, followUp: f.followUp });
        const days = U.daysOf(q.start, q.end).length;
        q.items.forEach(it => { it.sched = (it.sched || []).filter(s => s.day <= days); });
        // a new number of days: lines counted per day (rooms/services in days, meals and breaks per day) follow it
        let moved = 0;
        if (days !== oldDays) for (const it of q.items) {
          if (it.sec === 'meet' && /วัน/.test(it.u1 || '') && Number(it.q1) === oldDays) { it.q1 = days; moved++; }
          else if (it.sec === 'food' && it.q2 != null && it.q2 !== '') {
            if (Number(it.q2) === oldDays * 2 && oldDays > 0) { it.q2 = days * 2; moved++; } else if (Number(it.q2) === oldDays) { it.q2 = days; moved++; }
          }
        }
        if (moved) setTimeout(() => App.toast(`ปรับจำนวนวัน/มื้อของ ${moved} รายการเป็น ${days} วันตามวันงานใหม่`), 50);
        App.closeModal();
        const np = parseInt(f.pax, 10) || q.pax;
        if (np !== oldPax) setPax(q, np); else { App.touch(q, 'แก้ไขข้อมูลลูกค้า'); App.render(); }
      };
    });
  }

  /* ---------- a menu the customer picks dishes from, priced by the table (owner, 26 Nov 2026) ---------- */
  // the line's button and what it shows: guests and tables, how many dishes are chosen, and a warning when a table is over or under
  const tblWarn = it => {
    const t = it.tbl; if (!t) return null;
    const P = Number(t.pax) || 0, T = Number(it.q1) || 0;
    if (T && P > t.max * T) return { k: 'over', t: `เกิน ${t.max} ท่านต่อโต๊ะ (${P} ท่าน / ${T} โต๊ะ)` };
    if (T && P < t.base * T) return { k: 'under', t: `ไม่ถึง ${t.base} ท่านต่อโต๊ะ (${P} ท่าน / ${T} โต๊ะ) · คิดราคาเต็มโต๊ะ` };
    return null;
  };
  function dishTools(it) {
    const f = it.sec === 'food' && D.FOOD.find(x => x.id === it.ref);
    if (!f || !(f.groups || it.tbl)) return '';
    const need = (f.groups || []).reduce((a, g) => a + g.pick, 0), got = (it.pick || []).reduce((a, x) => a + ((x && x[1]) || []).length, 0);
    const w = tblWarn(it), bits = [];
    if (it.tbl) bits.push(`${U.n(it.tbl.pax)} ท่าน · ${U.n(it.q1)} โต๊ะ${U.tblExtra(it) ? ` · เพิ่ม ${U.tblExtra(it)} ท่าน × ${U.n(it.tbl.ex)}` : ''}`);
    if (f.groups) bits.push(got >= need ? `เลือกอาหารครบ ${got} รายการ` : `เลือกอาหารแล้ว ${got}/${need}`);
    return `<div class="row wrap" style="gap:6px;margin-top:6px"><button class="btn ghost sm" data-act="dishPick" data-id="${it.id}">🍽 ${f.groups ? 'เลือกอาหาร' : ''}${f.groups && it.tbl ? ' · ' : ''}${it.tbl ? 'จัดโต๊ะ' : ''}</button><span class="xs ${f.groups && got < need ? 'red' : 'muted'}">${H(bits.join(' · '))}</span></div>${w ? `<div class="xs" style="color:#9A5B00;margin-top:4px">⚠ ${H(w.t)}</div>` : ''}`;
  }
  function dishModal(q, it) {
    const f = D.FOOD.find(x => x.id === it.ref) || {};
    const groups = f.groups || [];
    const st = { pax: it.tbl ? Number(it.tbl.pax) || q.pax : 0, T: Number(it.q1) || 1, note: it.pickNote || '',
      pick: groups.map(g => { const old = (it.pick || []).find(x => x && x[0] === g.n); return old ? old[1].filter(d => g.d.includes(d)) : []; }) };
    const bg = App.modal('<div id="dpBody"></div>');
    const modal = bg.querySelector('.modal'); modal.style.maxWidth = '860px';
    const tb = it.tbl;
    function body() {
      const P = st.pax, T = st.T, extra = tb ? Math.max(0, P - tb.base * T) : 0;
      let warn = '';
      if (tb && P > tb.max * T) warn = `<div class="dp-warn">⚠ เกิน ${tb.max} ท่านต่อโต๊ะ (${P} ท่าน / ${T} โต๊ะ)<div class="row wrap" style="gap:6px;margin-top:6px"><button type="button" class="btn sm dark" data-dp="tables" data-v="${Math.ceil(P / tb.max)}">เพิ่มเป็น ${Math.ceil(P / tb.max)} โต๊ะ</button><span class="xs">หรือคงไว้ ${T} โต๊ะ คิดเป็น ${tb.base}+${P - tb.base * T} ท่าน</span></div></div>`;
      else if (tb && P < tb.base * T) warn = `<div class="dp-warn">⚠ มีไม่ถึง ${tb.base} ท่านต่อโต๊ะ (${P} ท่าน / ${T} โต๊ะ) · ตอนนี้คิดราคาเต็ม ${T} โต๊ะ ไม่มีค่าท่านที่เพิ่ม${T > 1 ? `<div class="row wrap" style="gap:6px;margin-top:6px"><button type="button" class="btn sm dark" data-dp="tables" data-v="${T - 1}">ลดเป็น ${T - 1} โต๊ะ (คิด ${tb.base}+${Math.max(0, P - tb.base * (T - 1))} ท่าน)</button><span class="xs">หรือคงไว้ คิดเต็มโต๊ะ</span></div>` : ''}</div>`;
      const left = groups.map((g, i) => st.pick[i].length < g.pick ? D.shortGroup(g.n) + ' อีก ' + (g.pick - st.pick[i].length) : '').filter(Boolean);
      return `<h2>${groups.length ? 'เลือกอาหาร' : ''}${groups.length && tb ? ' · ' : ''}${tb ? 'จัดโต๊ะ' : ''}</h2><p class="small muted" style="margin:-2px 0 12px">${H(it.name)}</p>
        ${tb ? `<div class="dp-tbl"><label class="f">จำนวนท่าน<input class="input" id="dpPax" inputmode="numeric" value="${P}"></label>
          <div><div class="f">จำนวนโต๊ะ</div><div class="row" style="gap:6px"><button type="button" class="btn ghost sm" data-dp="tables" data-v="${Math.max(1, T - 1)}" aria-label="ลดโต๊ะ">−</button><b class="num" style="min-width:2ch;text-align:center">${T}</b><button type="button" class="btn ghost sm" data-dp="tables" data-v="${T + 1}" aria-label="เพิ่มโต๊ะ">+</button></div></div>
          <div class="dp-sum num">${T} โต๊ะ × ${U.n(it.price)} (${tb.base} ท่าน)${extra ? ` + ${extra} ท่าน × ${U.n(tb.ex)}` : ''} = <b>${U.n(T * it.price + extra * tb.ex)}</b> บาท${it.q2 != null && it.q2 !== '' && Number(it.q2) !== 1 ? ` /มื้อ × ${it.q2} มื้อ` : ''}<div class="xs muted">โต๊ะละ ${tb.base} ท่าน · ท่านที่เพิ่ม +${U.n(tb.ex)} บาท · ไม่เกิน ${tb.max} ท่าน/โต๊ะ</div></div></div>${warn}` : ''}
        ${groups.length ? `<div class="dp-groups">${groups.map((g, i) => { const n = st.pick[i].length; return `<div class="dp-grp"><div class="between" style="gap:8px;margin-bottom:4px"><b class="small">${H(g.n)}</b><span class="badge ${n >= g.pick ? 'st-confirmed' : ''}">${n}/${g.pick}</span></div>${g.d.map(d => { const on = st.pick[i].includes(d), off = !on && n >= g.pick; return `<label class="dp-dish${off ? ' off' : ''}"><input type="checkbox" data-g="${i}" value="${H(d)}"${on ? ' checked' : ''}${off ? ' disabled' : ''}> ${H(d)}</label>`; }).join('')}</div>`; }).join('')}</div>
        <p class="small" role="status" style="margin:8px 0 0;color:${left.length ? '#9A5B00' : 'var(--teal-d)'}">${left.length ? 'ยังเลือกไม่ครบ: ' + H(left.join(' · ')) : '✓ เลือกครบทุกหมวดแล้ว'}</p>` : ''}
        <label class="f" style="margin-top:12px">เพิ่มเติม / คำขอพิเศษ / จานนอกเมนู</label><textarea class="input" id="dpNote" rows="2" style="height:auto;min-height:64px;padding:10px 12px" placeholder="เช่น ไม่เผ็ด 1 โต๊ะ · เปลี่ยนไก่เป็นหมู">${H(st.note)}</textarea>
        <div class="acts"><button class="btn ghost" data-act="closeModal">ยกเลิก</button><button class="btn red" id="dpSave">บันทึก</button></div>`;
    }
    const draw = () => { const y = modal.scrollTop; modal.querySelector('#dpBody').innerHTML = body(); modal.scrollTop = y; };
    draw();
    modal.addEventListener('click', e => { const b = e.target.closest('[data-dp="tables"]'); if (b) { st.T = Math.max(1, Number(b.dataset.v) || 1); draw(); } });
    modal.addEventListener('change', e => {
      const c = e.target;
      if (c.matches('input[type=checkbox][data-g]')) { const a = st.pick[Number(c.dataset.g)], g = groups[Number(c.dataset.g)]; if (c.checked) { if (!a.includes(c.value)) a.push(c.value); } else a.splice(a.indexOf(c.value), 1); a.sort((x, y) => g.d.indexOf(x) - g.d.indexOf(y)); draw(); }
      if (c.id === 'dpPax') { st.pax = Math.max(1, Math.round(Number(String(c.value).replace(/[^\d]/g, '')) || 1)); draw(); }
    });
    modal.addEventListener('input', e => { if (e.target.id === 'dpNote') st.note = e.target.value; });
    modal.addEventListener('click', e => {
      if (e.target.id !== 'dpSave') return;
      if (tb) { it.tbl.pax = st.pax; it.q1 = st.T; }
      if (groups.length) it.pick = groups.map((g, i) => [g.n, st.pick[i].slice()]);
      it.pickNote = st.note.trim(); if (!it.pickNote) delete it.pickNote;
      const lines = D.pickLines(it); if (groups.length || it.pickNote) it.desc = lines.join('\n');
      App.closeModal(); App.touch(q, 'เลือกอาหาร / จัดโต๊ะ ' + it.name); App.render();
    });
  }
  function itemModal(q, it) {
    App.modal(`<h2>แก้ไขรายการ</h2>
      <div class="field"><label class="f">ชื่อรายการ</label><input class="input" name="name" value="${H(it.name)}"></div>
      <div class="field"><label class="f">รายละเอียด</label><input class="input" name="desc" value="${H(it.desc || '')}"></div>
      <div class="grid g2" style="margin-top:14px">
        <div><label class="f">ราคาต่อหน่วย (฿)</label><input class="input" name="price" inputmode="decimal" value="${H(it.price)}"></div><div></div>
        <div><label class="f">จำนวน</label><input class="input" name="q1" inputmode="decimal" value="${H(it.q1)}"></div><div><label class="f">หน่วย</label><input class="input" name="u1" value="${H(it.u1 || '')}"></div>
        <div><label class="f">คูณ (เว้นว่างได้)</label><input class="input" name="q2" inputmode="decimal" value="${it.q2 == null ? '' : H(it.q2)}"></div><div><label class="f">หน่วย</label><input class="input" name="u2" value="${H(it.u2 || '')}"></div>
      </div>
      <label class="row" style="margin-top:16px">${App.sw('ฟรี', it.free, 'name="free"')} รายการแถม (ไม่คิดเงิน)</label>
      <div class="acts"><button class="btn ghost" data-act="closeModal">ยกเลิก</button><button class="btn red" id="ok">บันทึก</button></div>`, bg => {
      bg.querySelector('#ok').onclick = () => {
        const f = App.formData(bg), num = v => Math.max(0, parseFloat(String(v).replace(/,/g, '')) || 0);
        Object.assign(it, { name: f.name || it.name, desc: f.desc, price: num(f.price), q1: num(f.q1), u1: f.u1, q2: f.q2 === '' ? null : num(f.q2), u2: f.u2, free: f.free });
        App.closeModal(); App.touch(q); App.render();
      };
    });
  }

  function addItemModal(q, sec) {
    const days = U.daysOf(q.start, q.end).length, nights = Math.max(1, days - 1);
    let list = [];
    if (sec === 'meet') {
      list = D.MEETING_ROOMS.map(r => ({ k: 'meet:' + r.id, name: r.name, sub: r.desc, price: r.full }))
        .concat(D.SERVICES.map(s => ({ k: 'svc:' + s.id, name: s.name, sub: s.desc, price: s.price })));
    } else if (sec === 'food') {
      list = D.FOOD.map(f => ({ k: 'food:' + f.id, name: f.name, sub: (D.FOOD_CATS.find(c => c.id === f.cat) || {}).name + ' · ' + f.unit, price: f.price }));
    } else if (sec === 'room') {
      list = D.ROOM_TYPES.map(t => ({ k: 'room:' + t.id, name: t.full, sub: t.zone + ' · ' + t.beds + ' · รวมอาหารเช้า', price: D.roomPrice(t, q.start, true) }));
    } else {
      list = D.SERVICES.map(s => ({ k: 'svc:' + s.id, name: s.name, sub: s.desc, price: s.price }));
    }
    App.modal(`<h2>เพิ่มรายการ</h2>
      <input class="input fill sm" placeholder="ค้นหา…" id="addQ" style="margin-bottom:12px">
      <div id="addList" style="max-height:46vh;overflow:auto">${list.map(x => `<button class="pick" data-k="${H(x.k)}" data-s="${H((x.name + ' ' + x.sub).toLowerCase())}"><span><b style="font-weight:500">${H(x.name)}</b><br><span class="small muted">${H(x.sub)}</span></span><b class="num">${U.n(x.price)}</b></button>`).join('')}</div>
      <div class="hr"></div><button class="link" id="custom">+ รายการกำหนดเอง</button>
      <div class="acts"><button class="btn ghost" data-act="closeModal">ปิด</button></div>`, bg => {
      bg.querySelector('#addQ').oninput = e => { const v = e.target.value.toLowerCase(); bg.querySelectorAll('#addList .pick').forEach(b => b.style.display = b.dataset.s.includes(v) ? '' : 'none'); };
      bg.querySelectorAll('.pick').forEach(b => b.onclick = () => {
        const [k, id] = b.dataset.k.split(':'); let it;
        if (k === 'meet') it = D.meetItem(id, days, 'classroom', { pax: q.pax });
        else if (k === 'svc') { it = D.svcItem(id, days); if (sec === 'other') it.sec = 'other'; }
        else if (k === 'food') {
          const f = D.FOOD.find(x => x.id === id);
          const times = f.cat === 'coffee' ? days * 2 : f.cat === 'lunch' ? days : f.cat === 'package' || f.cat === 'wedding' ? null : 1;
          it = D.foodItem(id, /โต๊ะ/.test(f.unit) ? Math.ceil(q.pax / 10) : /งาน/.test(f.unit) ? 1 : q.pax, times);
          D.tblFit(it, q.pax);
        } else { const t = D.ROOM_TYPES.find(x => x.id === id), lines = App.roomLines(t, Math.ceil(q.pax / t.pax), q.start, nights, true, 'เช็กอิน ' + U.fmtD(q.start, { year: false })); it = lines[0]; q.items.push(...lines.slice(1)); }
        q.items.push(it); App.closeModal(); App.touch(q); App.render(); App.toast('เพิ่ม ' + it.name);
      });
      bg.querySelector('#custom').onclick = () => {
        const it = { id: U.uid('i'), sec, ref: '', name: 'รายการใหม่', desc: '', price: 0, q1: 1, u1: '', q2: null, u2: '', sched: [] };
        q.items.push(it); App.closeModal(); itemModal(q, it);
      };
    });
  }

  /* =====================================================================
     WIZARD (1d) — new quote
     ===================================================================== */
  const SLOTS = [
    { k: 'cbAM', name: 'Coffee break เช้า', cat: 'coffee', def: 'cb-morning', time: '10:00', end: '10:30', when: 'all', label: 'ทั้ง {n} วัน' },
    { k: 'lunch', name: 'อาหารกลางวัน', cat: 'lunch', def: 'ln-buffet', time: '12:00', end: '13:00', when: 'all', label: 'ทั้ง {n} วัน' },
    { k: 'cbPM', name: 'Coffee break บ่าย', cat: 'coffee', def: 'cb-morning', time: '14:30', end: '15:00', when: 'all', label: 'ทั้ง {n} วัน' },
    { k: 'gala', name: 'Gala dinner', cat: 'gala', def: 'gd-khantoke', time: '18:30', end: '21:30', when: 'first', label: 'วันที่ 1' },
    { k: 'cocktail', name: 'Cocktail ต้อนรับ', cat: 'cocktail', def: 'ck-sunset', time: '17:00', end: '19:00', when: 'last', label: 'วันที่ {n}' }
  ];
  const STEPS = ['ลูกค้า', 'ห้องประชุม', 'อาหาร', 'ห้องพัก', 'สรุป'];

  function newWiz() {
    const start = U.addDays(U.today(), 30);
    const w = {
      step: 1,
      q: { id: '', title: '', client: '', clientFull: '', contact: '', phone: '', email: '', cc: [], start, end: start, pax: 50, status: 'draft',
        discount: { type: 'pct', value: 0 }, validUntil: U.addDays(U.today(), 14), holdUntil: '', deposit: '30% ภายใน 7 วันหลังยืนยัน', items: [], history: [], views: 0, dietary: [] },
      sel: { room: '', layout: 'classroom', half: false, av: true, slots: {}, rooms: {}, nights: 1 },
      changed: null
    };
    SLOTS.forEach(s => w.sel.slots[s.k] = { on: s.k !== 'cocktail' && s.k !== 'gala', ref: s.def });
    return w;
  }
  function wizBuild(w) {
    const q = w.q, s = w.sel, days = U.daysOf(q.start, q.end), n = days.length;
    const items = [];
    if (s.room) {
      const sched = days.map((d, i) => ({ day: i + 1, start: s.half ? '13:00' : '08:30', end: s.half ? '17:00' : '17:00', place: (D.MEETING_ROOMS.find(r => r.id === s.room) || {}).name }));
      items.push(D.meetItem(s.room, n, s.layout, { pax: q.pax, half: s.half, desc: s.half ? 'ครึ่งวัน 13:00–17:00' : 'เต็มวัน 08:00–17:00', sched }));
      if (s.av) items.push(D.svcItem('av', n));
    }
    for (const sl of SLOTS) {
      const v = s.slots[sl.k]; if (!v || !v.on) continue;
      if (!D.FOOD.some(x => x.id === v.ref)) { const alt = D.FOOD.find(x => x.cat === sl.cat); if (!alt) continue; v.ref = alt.id; }
      const dl = sl.when === 'all' ? days.map((d, i) => i + 1) : sl.when === 'first' ? [1] : [n];
      const sched = dl.map(dd => ({ day: dd, start: sl.time, end: sl.end, place: '' }));
      const f = D.FOOD.find(x => x.id === v.ref);
      const it = D.foodItem(v.ref, /โต๊ะ/.test(f.unit) ? Math.ceil(q.pax / 10) : q.pax, /โต๊ะ|งาน/.test(f.unit) ? null : sched.length, sl.name + ' · ' + sl.time, sched);
      it.slot = sl.k;
      // merge duplicates of same menu (e.g. morning + afternoon coffee)
      const ex = items.find(x => x.ref === it.ref && x.sec === 'food');
      if (ex && ex.q2 != null) { ex.sched = ex.sched.concat(sched); ex.q2 = ex.sched.length; ex.desc = 'เช้า–บ่าย วันละ 2 รอบ'; } else items.push(it);
    }
    const nights = s.nights;
    for (const t of D.ROOM_TYPES) {
      const c = s.rooms[t.id] || 0;
      if (c > 0) items.push(...App.roomLines(t, c, q.start, nights, true, 'เช็กอิน ' + U.fmtD(q.start, { year: false }) + ' · ' + nights + ' คืน'));
    }
    const tot = Object.values(s.rooms).reduce((a, b) => a + b, 0);
    if (tot >= 20) items.push(D.roomItem('ห้องเจ้าหน้าที่ (ฟรีสำหรับผู้จัด)', Math.floor(tot / 20), nights, D.roomPrice(D.ROOM_TYPES.find(t => (s.rooms[t.id] || 0) > 0) || D.ROOM_TYPES[0], q.start, true), 'ทุก 20 ห้อง ฟรี 1 ห้อง', 'comp', { free: true }));
    q.items = items;
  }

  App.V.new = {
    nav: 'quote', title: 'ใบเสนอราคาใหม่', bleed: true,
    render() {
      const w = App.state.wiz || (App.state.wiz = newWiz());
      wizBuild(w);
      const q = w.q, c = App.calc(q), n = U.daysOf(q.start, q.end).length;
      const steps = STEPS.map((s, i) => {
        const k = i + 1, st = k < w.step ? 'done' : k === w.step ? 'cur' : '';
        return (i ? `<span class="ln ${k <= w.step ? 'done' : ''}"></span>` : '') + `<button class="s ${st}" data-act="wizGo" data-v="${k}"><i>${k < w.step ? ICON.check : k}</i>${s}</button>`;
      }).join('');
      let body = '';
      if (w.step === 1) body = `
        <h1>ข้อมูลลูกค้าและงาน</h1><div class="muted" style="margin:4px 0 20px">กรอกข้อมูลพื้นฐาน — แก้ไขได้ภายหลัง</div>
        <div class="card pad">
          <div class="field"><label class="f">ชื่องาน *</label><input class="input" data-change="wizF" data-f="title" value="${H(q.title)}" placeholder="เช่น สัมมนาประจำปี 2027"></div>
          <div class="grid g2" style="margin-top:14px">
            <div><label class="f">ลูกค้า / บริษัท *</label><input class="input" data-change="wizF" data-f="client" value="${H(q.client)}" placeholder="บจก. ตัวอย่าง"></div>
            <div><label class="f">เลขผู้เสียภาษี</label><input class="input" inputmode="numeric" maxlength="20" data-change="wizF" data-f="taxId" value="${H(q.taxId || '')}" placeholder="เลข 13 หลัก"></div>
            <div><label class="f">ผู้ติดต่อ</label><input class="input" data-change="wizF" data-f="contact" value="${H(q.contact)}" placeholder="คุณ…"></div>
            <div><label class="f">โทรศัพท์</label><input class="input" type="tel" data-change="wizF" data-f="phone" value="${H(q.phone)}"></div>
            <div><label class="f">อีเมล</label><input class="input" type="email" data-change="wizF" data-f="email" value="${H(q.email)}"></div>
            <div><label class="f">วันเริ่มงาน</label><input class="input" type="date" data-change="wizF" data-f="start" value="${H(q.start)}"></div>
            <div><label class="f">วันสิ้นสุด</label><input class="input" type="date" data-change="wizF" data-f="end" value="${H(q.end)}"><div class="xs ${U.daysOf(q.start, q.end).length > 7 ? 'red' : 'muted'}" style="margin-top:4px">รวม ${U.daysOf(q.start, q.end).length} วัน (${U.fmtRange(q.start, q.end)})</div></div>
            <div><label class="f">จำนวนผู้เข้าร่วม</label><input class="input" inputmode="numeric" data-change="wizF" data-f="pax" value="${H(q.pax)}"></div>
          </div></div>`;
      if (w.step === 2) {
        const pax = q.pax;
        body = `<h1>ห้องประชุม</h1><div class="muted" style="margin:4px 0 16px">${U.n(pax)} ท่าน · ${n} วัน — เลือกรูปแบบและห้อง</div>
          <div class="seg white" style="margin-bottom:14px;flex-wrap:wrap">${D.LAYOUTS.map(l => `<button class="${w.sel.layout === l.id ? 'on' : ''}" data-act="wizSel" data-f="layout" data-v="${l.id}">${l.name}</button>`).join('')}</div>
          ${D.MEETING_ROOMS.map(r => {
            const [mn, mx] = r.cap[w.sel.layout]; const fit = !mx ? 'ไม่รองรับ' : pax > mx ? 'ไม่พอ' : pax < mn ? 'กว้างขวาง' : 'พอดี';
            const busy = U.daysOf(q.start, q.end).map(d => App.meetBooking(r.id, d)).find(Boolean);
            return `<button class="slot ${w.sel.room === r.id ? 'hl' : ''}" style="width:100%;text-align:left" data-act="wizSel" data-f="room" data-v="${r.id}">
              <span class="check ${w.sel.room === r.id ? 'on' : ''}">${w.sel.room === r.id ? ICON.check : ''}</span>
              <span style="flex:1"><b>${H(r.name)}</b><br><span class="small muted">${r.area} ตร.ม. · ${H(r.desc)}${busy ? ' · <span class="red">ไม่ว่าง (' + H(busy.client) + ')</span>' : ''}</span></span>
              <span style="text-align:right"><span class="small ${fit === 'ไม่พอ' || fit === 'ไม่รองรับ' ? 'red' : 'teal'}">${mx ? mn + '–' + mx : '—'} · ${fit}</span><br><b class="num">${U.n(w.sel.half ? r.half : r.full)} ฿</b></span></button>`;
          }).join('')}
          <div class="slot" style="margin-top:14px"><label class="row" style="flex:1">${App.sw('ครึ่งวัน', w.sel.half, 'data-change="wizSw" data-f="half"')} ครึ่งวัน (13:00–17:00)</label><label class="row">${App.sw('AV', w.sel.av, 'data-change="wizSw" data-f="av"')} AV Package (8,000/วัน)</label></div>`;
      }
      if (w.step === 3) {
        const dl = q.dietary || [];
        body = `<h1>อาหารและเครื่องดื่ม</h1><div class="muted" style="margin:4px 0 16px">${U.n(q.pax)} ท่าน · ${n} วัน — เลือกเมนูให้แต่ละช่วง ราคาอัปเดตทันที</div>
          ${SLOTS.map(sl => {
            const v = w.sel.slots[sl.k], f = D.FOOD.find(x => x.id === v.ref);
            const it = q.items.find(x => x.ref === v.ref && x.sec === 'food');
            const opts = D.FOOD.filter(x => x.cat === sl.cat);
            const share = it ? U.lineTotal(it) * (sl.when === 'all' ? n : 1) / Math.max(1, (it.sched || []).length) : 0;
            return `<div class="slot ${v.on ? (w.changed === sl.k ? 'hl' : '') : 'off'}">
              ${App.sw(sl.name, v.on, `data-change="wizSlot" data-k="${sl.k}"`)}
              <div style="flex:1;min-width:120px"><b>${sl.name}</b><div class="small muted">${sl.time} · ${sl.label.replace('{n}', n)}</div></div>
              <select class="input fill sm" data-change="wizMenu" data-k="${sl.k}" aria-label="เมนู">${opts.map(o => `<option value="${o.id}" ${o.id === v.ref ? 'selected' : ''}>${H(o.name)} · ${U.n(o.price)}</option>`).join('')}</select>
              <b class="num" style="min-width:80px;text-align:right">${v.on ? U.n(Math.round(share)) : '—'}</b></div>`;
          }).join('')}
          <h3 style="margin:22px 0 10px">ข้อจำกัดด้านอาหาร</h3>
          <div class="row wrap">${dl.map((x, i) => `<button class="chip on-teal" data-act="wizDiet" data-i="${i}">${H(x.k)} · ${x.n} ✕</button>`).join('')}<button class="chip" data-act="wizDietAdd" style="border-style:dashed">+ เพิ่ม</button></div>`;
      }
      if (w.step === 4) {
        const tot = Object.values(w.sel.rooms).reduce((a, b) => a + b, 0);
        body = `<h1>ห้องพัก</h1><div class="muted" style="margin:4px 0 16px">ราคารวมอาหารเช้า ช่วง ${H(D.seasonOf(q.start).name)} · เช็กอิน ${U.fmtD(q.start)}</div>
          <div class="slot"><span style="flex:1"><b>จำนวนคืน</b></span><span class="stepper"><button class="minus" data-act="wizNights" data-v="-1">−</button><input value="${w.sel.nights}" readonly aria-label="จำนวนคืน"><button class="plus" data-act="wizNights" data-v="1">+</button></span></div>
          ${D.ROOM_TYPES.map(t => {
            const c = w.sel.rooms[t.id] || 0;
            return `<div class="slot ${c ? 'hl' : ''}"><div style="flex:1"><b>${H(t.full)}</b><div class="small muted">${H(t.zone)} · ${H(t.beds)}</div></div><b class="num">${U.n(D.roomPrice(t, q.start, true))} ฿</b>
              <span class="stepper"><button class="minus" data-act="wizRoom" data-k="${t.id}" data-v="-1">−</button><input value="${c}" data-change="wizRoomSet" data-k="${t.id}" inputmode="numeric" aria-label="จำนวนห้อง"><button class="plus" data-act="wizRoom" data-k="${t.id}" data-v="1">+</button></span></div>`;
          }).join('')}
          <div class="small muted" style="margin-top:12px">รวม ${tot} ห้อง · รองรับ ${tot * 2} ท่าน${tot >= 20 ? ' · ฟรีห้องผู้จัด ' + Math.floor(tot / 20) + ' ห้อง' : ''}</div>`;
      }
      if (w.step === 5) {
        const d = q.discount;
        body = `<h1>สรุปและเงื่อนไข</h1><div class="muted" style="margin:4px 0 16px">ตรวจสอบก่อนสร้างใบเสนอราคา</div>
          <div class="card pad">
            <div class="sum-row"><span class="l">ส่วนลด</span><div class="seg">${[0, 5, 10].map(v => `<button class="${d.type === 'pct' && d.value === v ? 'on' : ''}" data-act="wizDisc" data-v="${v}">${v}%</button>`).join('')}</div></div>
            <div class="grid g2" style="margin-top:12px"><div><label class="f">ยืนราคาถึง</label><input class="input" type="date" data-change="wizF" data-f="validUntil" value="${H(q.validUntil)}"></div>
            <div><label class="f">กันห้องประชุมไว้ถึง (ถ้ามี)</label><input class="input" type="date" data-change="wizF" data-f="holdUntil" value="${H(q.holdUntil)}"></div></div>
            <div class="field" style="margin-top:14px"><label class="f">เงื่อนไขมัดจำ</label><input class="input" data-change="wizF" data-f="deposit" value="${H(q.deposit)}"></div>
          </div>
          ${!q.client || !q.title ? '<div class="note red" style="margin-top:14px">กรุณากรอกชื่องานและชื่อลูกค้าในขั้นที่ 1</div>' : ''}`;
      }
      const nextLabel = w.step < 5 ? 'ถัดไป: ' + STEPS[w.step] : 'สร้างใบเสนอราคา';
      const mix = ['meet', 'food', 'room'].map(s => ({ s, v: c.by[s] || 0 }));
      const mixTot = mix.reduce((a, b) => a + b.v, 0) || 1;
      const colors = { meet: 'var(--teal)', food: 'var(--red)', room: 'var(--yellow)' };
      const hlSec = { 2: 'meet', 3: 'food', 4: 'room' }[w.step];
      return `<div class="wiz">
  <div class="wiz-l">
    <div class="steps">${steps}</div>
    ${body}
    <div class="between" style="margin-top:26px">
      ${w.step > 1 ? `<button class="btn ghost" data-act="wizGo" data-v="${w.step - 1}">${ICON.back} ${STEPS[w.step - 2]}</button>` : `<button class="btn ghost" data-act="wizCancel">ยกเลิก</button>`}
      <button class="btn red" data-act="${w.step < 5 ? 'wizNext' : 'wizFinish'}">${nextLabel} ${ICON.arrow}</button>
    </div>
  </div>
  <div class="wiz-r">
    <div class="between" style="align-items:flex-end"><div><div class="small" style="opacity:.7">ยอดสุทธิ (รวม Service + VAT)</div><div style="font:700 clamp(40px,6vw,64px)/1.05 var(--fh);color:var(--yellow)" class="num">฿${U.n(Math.round(c.net))}</div></div>
      <div style="text-align:right"><div style="font:600 24px var(--fh)" class="num">${U.n(Math.round(c.perPax))}</div><div class="small" style="opacity:.7">บาท / ท่าน</div></div></div>
    <div class="mixbar">${mix.map(m => m.v ? `<i style="flex:${m.v / mixTot};background:${colors[m.s]}"></i>` : '').join('') || '<i style="flex:1;background:#2a3431"></i>'}</div>
    <div class="row wrap small" style="opacity:.8;gap:16px">${mix.map(m => `<span>● ${SEC.find(s => s.id === m.s).name} ${U.n(m.v)}</span>`).join('')}</div>
    <div class="prev-doc">
      <div class="between" style="align-items:flex-start"><div><img src="img/logo-wide-sm.png" alt="" style="width:100px"><div class="xs muted" style="margin-top:4px">ใบเสนอราคา (ร่าง)</div></div><div class="small muted" style="text-align:right">${q.contact ? 'เรียน ' + H(q.contact) + '<br>' : ''}${H(q.client)}</div></div>
      <h3 style="margin:14px 0 8px">${H(q.title || 'ชื่องาน')}</h3>
      ${q.items.filter(i => !i.free).map(i => `<div class="pl ${i.sec === hlSec ? 'hl' : ''}"><span>${H(i.name)}</span><b class="num">${U.n(U.lineTotal(i))}</b></div>`).join('') || '<div class="small muted" style="padding:10px 8px">ยังไม่มีรายการ</div>'}
      <div class="hr" style="margin:10px 0"></div>
      <div class="pl"><b>ยอดสุทธิ</b><b class="num">${U.n2(c.net)} ฿</b></div>
    </div>
    ${hlSec ? '<div class="small" style="opacity:.6;margin-top:14px">ไฮไลต์สีส้ม = รายการที่เพิ่งเปลี่ยนในขั้นนี้</div>' : ''}
  </div></div>`;
    }
  };
  const W = () => App.state.wiz;
  Object.assign(App.ACT, {
    wizGo(el) { W().step = Number(el.dataset.v); App.render(); },
    wizNext() {
      const w = W();
      if (w.step === 1 && (!w.q.title.trim() || !w.q.client.trim())) { App.toast('กรุณากรอกชื่องานและชื่อลูกค้า'); return; }
      if (w.step === 1) w.sel.nights = Math.max(1, U.daysOf(w.q.start, w.q.end).length - 1);
      w.step++; w.changed = null; App.render();
    },
    wizCancel() { App.confirm('ยกเลิกการสร้างใบเสนอราคานี้?', () => { App.state.wiz = null; App.go('#/quotes'); }, 'ยกเลิก'); },
    wizSel(el) { W().sel[el.dataset.f] = el.dataset.v; App.render(); },
    wizDisc(el) { W().q.discount = { type: 'pct', value: Number(el.dataset.v) }; App.render(); },
    wizNights(el) { const s = W().sel; s.nights = U.clamp(s.nights + Number(el.dataset.v), 1, 14); App.render(); },
    wizRoom(el) { const s = W().sel, k = el.dataset.k; s.rooms[k] = U.clamp((s.rooms[k] || 0) + Number(el.dataset.v), 0, Number(el.dataset.max || 999)); App.render(); },
    wizDiet(el) { W().q.dietary.splice(Number(el.dataset.i), 1); App.render(); },
    wizDietAdd() {
      App.modal(`<h2>เพิ่มข้อจำกัดด้านอาหาร</h2><div class="grid g2"><div><label class="f">ประเภท</label><input class="input" name="k" list="dietL" placeholder="เช่น ฮาลาล"><datalist id="dietL"><option>ฮาลาล</option><option>มังสวิรัติ</option><option>เจ</option><option>แพ้อาหารทะเล</option><option>แพ้ถั่ว</option><option>ไม่ทานเนื้อวัว</option></datalist></div>
        <div><label class="f">จำนวนที่</label><input class="input" name="n" inputmode="numeric" value="1"></div></div><div class="acts"><button class="btn ghost" data-act="closeModal">ยกเลิก</button><button class="btn red" id="ok">เพิ่ม</button></div>`,
      bg => bg.querySelector('#ok').onclick = () => { const f = App.formData(bg); if (f.k) W().q.dietary.push({ k: f.k, n: parseInt(f.n, 10) || 1 }); App.closeModal(); App.render(); });
    },
    wizFinish() {
      const w = W(), q = w.q;
      if (!q.title.trim() || !q.client.trim()) { w.step = 1; App.render(); App.toast('กรุณากรอกชื่องานและชื่อลูกค้า'); return; }
      wizBuild(w);
      q.id = Store.nextId('QT'); q.owner = App.state.uid; q.room = w.sel.room; q.site = App.site() || 'resort';
      q.createdAt = q.updatedAt = U.nowTH();
      q.history = [{ at: q.createdAt, t: 'สร้างใบเสนอราคา', by: App.me().name }];
      if (q.discount.value > 10) q.approval = App.can('discount_over') ? 'approved' : 'pending';
      Store.db.quotes.push(q); Store.save(); App.state.wiz = null; App.setCtx(q.id);
      App.toast('สร้าง ' + q.id + ' แล้ว'); App.go('#/quote/' + qid(q.id));
    }
  });
  Object.assign(App.CHG, {
    wizF(el) {
      const q = W().q, f = el.dataset.f, len = q.start && q.end && q.end >= q.start ? U.diffDays(q.start, q.end) : 0;
      q[f] = f === 'pax' ? Math.max(1, parseInt(el.value, 10) || 1) : el.value;
      // moving the start date keeps the event's length (the default dates are a month ahead — moving only the start used to stretch the event)
      if (f === 'start' && q.start) q.end = U.addDays(q.start, len);
      if (f === 'end' && q.end < q.start) q.end = q.start;
      App.render();
    },
    wizSw(el) { W().sel[el.dataset.f] = el.checked; App.render(); },
    wizSlot(el) { const w = W(); w.sel.slots[el.dataset.k].on = el.checked; w.changed = el.dataset.k; App.render(); },
    wizMenu(el) { const w = W(); w.sel.slots[el.dataset.k].ref = el.value; w.sel.slots[el.dataset.k].on = true; w.changed = el.dataset.k; App.render(); },
    wizRoomSet(el) { const s = W().sel; s.rooms[el.dataset.k] = U.clamp(parseInt(el.value, 10) || 0, 0, Number(el.dataset.max || 999)); App.render(); }
  });

  /* =====================================================================
     DOCUMENT (1i) — review & send
     ===================================================================== */
  App.V.doc = {
    nav: 'quote', title: p => 'ใบเสนอราคา ' + p[0], bleed: true,
    after() {
      const pp = document.getElementById('qdPaper'); if (!pp || !DU() || !DU().edit) return;
      // typing on the sheet goes into the draft as plain text (Enter = new line, pasted text comes in plain)
      pp.addEventListener('input', e => {
        const b = e.target.closest && e.target.closest('[data-qd]'), ui = DU(); if (!b || !ui.draft) return;
        (ui.draft.t || (ui.draft.t = {}))[b.dataset.qd] = b.innerText.replace(/\u00a0/g, ' ').replace(/\n$/, '');
        if (!ui.dirty) { ui.dirty = true; const s = document.getElementById('qdDirty'); if (s) { s.textContent = 'มีการแก้ไขที่ยังไม่บันทึก'; s.className = 'small red'; } }
      });
      pp.addEventListener('keydown', e => { if (e.key === 'Enter' && e.target.closest('[data-qd]')) { e.preventDefault(); document.execCommand('insertLineBreak'); } });
      pp.addEventListener('paste', e => { if (!e.target.closest || !e.target.closest('[data-qd]')) return; e.preventDefault(); document.execCommand('insertText', false, (e.clipboardData || window.clipboardData).getData('text/plain')); });
    },
    render(p) {
      const q = Store.quote(p[0]);
      if (!q) return '<div class="empty">ไม่พบใบเสนอราคา</div>';
      const ui = App.state.ui.doc && App.state.ui.doc.id === q.id ? App.state.ui.doc :
        (App.state.ui.doc = { id: q.id, ch: 'email', to: [q.email].concat(q.cc || []).filter(Boolean), unit: true, online: true, full: false, msg: null });
      if (ui.msg == null) ui.msg = `เรียน ${q.contact || 'ลูกค้า'}\nขอบคุณที่ไว้วางใจ ${App.prop(App.siteOfQ(q)).th} ค่ะ แนบใบเสนอราคาสำหรับงาน${q.title} ${U.fmtRange(q.start, q.end)}${q.room ? ' ห้อง ' + ((D.MEETING_ROOMS.find(r => r.id === q.room) || {}).name || '') : ''}${q.holdUntil ? ' กันไว้ให้ถึง ' + U.fmtD(q.holdUntil, { year: false }) : ''} ค่ะ`;
      const pending = q.approval === 'pending' && App.calc(q).pct > 10, noOk = !q.bookOk && q.status !== 'confirmed';
      const chLabel = { email: 'ส่งใบเสนอราคา', line: 'ส่งทาง LINE', link: 'คัดลอกลิงก์', pdf: 'พิมพ์ / บันทึก PDF' }[ui.ch];
      return `<div class="doc-wrap">
  <div class="doc-area"><div class="row no-print" style="max-width:820px;margin:0 auto 14px;flex-wrap:wrap;gap:8px"><a class="link" href="#/quote/${qid(q.id)}">${ICON.back} กลับไปแก้ไข</a><span class="spacer"></span>${App.can('create_quote') ? `<div class="seg white"><button class="${ui.edit ? '' : 'on'}" data-act="qdTab" data-v="preview">ตัวอย่างพิมพ์</button><button class="${ui.edit ? 'on' : ''}" data-act="qdTab" data-v="edit">แก้ไขข้อมูล</button></div>` : ''}<button class="btn ghost sm" data-act="docPrint">พิมพ์ / PDF</button><button class="btn red sm" data-act="docSave">บันทึก</button></div>
    ${ui.edit ? `<div class="fnf-bar no-print" style="max-width:820px;margin:0 auto 14px"><div><b>แก้ไขข้อมูลบนใบ</b> — พิมพ์แก้ในช่องได้เลย ปุ่ม ↺ = ใช้ค่าจากระบบ · กดที่รูปเพื่อเปลี่ยนรูป<div id="qdDirty" class="${ui.dirty ? 'small red' : 'small muted'}">${ui.dirty ? 'มีการแก้ไขที่ยังไม่บันทึก' : 'ยังไม่มีการแก้ไข'}</div></div>
      <div class="row"><button class="btn ghost" data-act="qdCancel">ยกเลิก</button><button class="btn red" data-act="qdSave">บันทึกแก้ไขข้อมูล</button></div></div>` : ''}
    <div class="doc-scroll">${App.V.doc.doc(q, ui)}</div></div>
  <aside class="doc-side no-print">
    <h2 style="font-size:22px;margin-bottom:18px">ส่งใบเสนอราคา</h2>
    <div class="f" style="margin-bottom:6px">รูปแบบใบเสนอราคา</div>
    <div class="seg white qd-ver" role="radiogroup" style="margin-bottom:18px">${[[false, 'ใบเสนอราคาสำหรับลูกค้า'], [true, 'ใบเสนอราคาฉบับเต็ม']].map(([v, l]) => `<button class="${!!ui.full === v ? 'on' : ''}" data-act="docVer" data-v="${v ? 1 : 0}" role="radio" aria-checked="${!!ui.full === v}">${l}</button>`).join('')}</div>
    <div class="grid g4" style="gap:8px;grid-template-columns:repeat(4,1fr)">${[['email', 'อีเมล'], ['line', 'LINE'], ['link', 'ลิงก์'], ['pdf', 'PDF']].map(([k, l]) => `<button class="btn ${ui.ch === k ? 'dark' : 'ghost'}" style="border-radius:12px;padding:0 6px" data-act="docCh" data-v="${k}">${l}</button>`).join('')}</div>
    ${ui.ch === 'email' ? `<label class="f" style="margin-top:20px">ถึง</label><div class="mail-to">${ui.to.map((e, i) => `<span>${H(e)}<button data-act="docToDel" data-i="${i}" aria-label="ลบ">${ICON.x}</button></span>`).join('')}<input type="email" placeholder="เพิ่มอีเมล…" data-change="docToAdd" aria-label="เพิ่มอีเมล"></div>` : ''}
    <label class="f" style="margin-top:18px">ข้อความ</label><textarea class="input" rows="5" data-change="docMsg">${H(ui.msg)}</textarea>
    <div class="perm" style="border:0;margin-top:8px"><span>ให้ลูกค้ากดยืนยันและเซ็นออนไลน์</span>${App.sw('ยืนยันออนไลน์', ui.online, 'data-change="docT" data-f="online"')}</div>
    <div class="perm" style="border:0"><span>แสดงราคาต่อหน่วย</span>${App.sw('ราคาต่อหน่วย', ui.unit, 'data-change="docT" data-f="unit"')}</div>
    <div class="perm" style="border:0"><span>ยืนราคาถึง</span><input type="date" class="input sm" style="width:auto" value="${H(q.validUntil || '')}" data-change="docValid"></div>
    ${pending ? '<div class="note red" style="margin:10px 0">ส่วนลดเกิน 10% รออนุมัติจากผู้จัดการฝ่ายขาย จึงยังส่งไม่ได้</div>' : ''}
    ${noOk && !pending ? '<div class="note red" style="margin:10px 0">ยังไม่ได้รับอนุมัติจากผู้ดูแลระบบ จึงยังส่งให้ลูกค้าไม่ได้ · พิมพ์ (PDF) ให้ผู้ดูแลระบบเซ็นได้</div>' : ''}
    <button class="btn red block" style="margin-top:14px" data-act="docSend" ${(pending || noOk) && ui.ch !== 'pdf' ? 'disabled' : ''}>${chLabel}</button>
    <div class="hr"></div>
    <h3 style="margin-bottom:8px">ประวัติ</h3>
    ${(q.history || []).slice(0, 8).map((h, i) => `<div class="row small" style="padding:5px 0;align-items:flex-start"><i class="dot" style="margin-top:6px;background:${i ? '#cfccc2' : 'var(--teal)'}"></i><span class="muted">${H(h.t)} — ${U.fmtD(h.at.slice(0, 10), { year: false })} ${h.at.slice(11, 16)}</span></div>`).join('') || '<div class="small muted">ยังไม่มีประวัติ</div>'}
  </aside></div>`;
    },
    doc(q, ui) {
      const S = Store.db.settings, c = App.calc(q), owner = Store.db.users.find(u => u.id === q.owner) || App.me();
      const unit = ui.unit !== false;
      // what was typed over the system's text (q.docEdit.t) and the meeting-room photo (q.docEdit.img); while editing, the draft
      const ed = ui.edit ? ui.draft : null, X = ed || q.docEdit || {}, T = X.t || {};
      const nl = t => H(t).replace(/\n/g, '<br>');
      const F = (k, sys, ph = '') => {
        sys = sys == null ? '' : String(sys);
        const v = T[k] != null ? T[k] : sys;
        if (!ed) return nl(v);
        return `<span class="qd-ed">${T[k] != null && T[k] !== sys ? `<button type="button" class="qd-rv" data-act="qdRv" data-k="${H(k)}" title="ใช้ค่าจากระบบ">↺</button>` : ''}<span class="qd-in" contenteditable="true" spellcheck="false" data-qd="${H(k)}" data-ph="${H(ph)}">${nl(v)}</span></span>`;
      };
      const ik = it => 'i.' + (it.id || q.items.indexOf(it));
      // the signature over ผู้เสนอราคา: the named user's (below), or one set on this quotation in the edit tab (X.sig: '' = none)
      const sigCell = () => {
        const auto = (u => u && u.sig || '')(T.sigOwner != null ? userByName(T.sigOwner) : owner), own = X.sig !== undefined, src = own ? X.sig : auto;
        const img = src ? `<img class="qd-sig" src="${H(src)}" alt="ลายเซ็น">` : '';
        return img;
      };
      const sigTools = () => {
        if (!ed) return '';
        const auto = (u => u && u.sig || '')(T.sigOwner != null ? userByName(T.sigOwner) : owner), own = X.sig !== undefined, src = own ? X.sig : auto;
        return `<div class="qd-sigtools"><button type="button" data-act="qdSig">${src ? 'เปลี่ยนลายเซ็น' : '+ ใส่ลายเซ็น'}</button>${src ? '<button type="button" data-act="qdSigDel">✕ ลบลายเซ็น</button>' : ''}${own && auto ? '<button type="button" data-act="qdSigRv">↺ ใช้ลายเซ็นของเจ้าของใบเสนอราคา</button>' : ''}</div>`;
      };
      const period = it => {
        if (it.sec === 'room') return `IN ${U.d(q.start).getDate()} OUT ${U.fmtD(U.addDays(q.start, Number(it.q2) || 1))}\nจำนวน ${it.q2 || 1} คืน`;
        if (it.sched && it.sched.length === 1 && q.end !== q.start) return 'คืนวันที่ ' + it.sched[0].day + ' ' + U.fmtD(U.addDays(q.start, it.sched[0].day - 1), { year: false });
        return U.fmtRange(q.start, q.end);
      };
      const unitTxt = it => it.sec === 'room' ? 'บาท/ห้อง' : it.sec === 'meet' ? 'บาท' : it.q2 != null ? 'บาท/ท่าน/' + (it.u2 || 'มื้อ') : 'บาท/' + (it.u1 || 'ท่าน');
      const qtyTxt = it => it.sec === 'room' ? it.q1 + ' ห้อง' : it.sec === 'meet' ? '' : it.tbl ? U.n(it.q1) + ' โต๊ะ\n(' + U.n(it.tbl.pax) + ' ท่าน)' : U.n(it.q1) + ' ' + (it.u1 || 'ท่าน');
      // a table-priced menu: the table price, then the guests past 8 a table (and the meals when more than one)
      const tblTxt = it => { const x = U.tblExtra(it), m = it.q2 != null && it.q2 !== '' && Number(it.q2) !== 1 ? '\n× ' + it.q2 + ' ' + (it.u2 || 'มื้อ') : ''; return U.n(it.price) + ' บาท/โต๊ะ (' + it.tbl.base + ' ท่าน)' + (x ? '\n+ ' + x + ' ท่าน × ' + U.n(it.tbl.ex) + ' บาท' : '') + m; };
      const priceTxt = it => it.sec === 'meet' ? U.n(it.price) + ' บาท × ' + it.q1 + ' ' + (it.u1 || 'วัน') : it.tbl ? tblTxt(it) : U.n(it.price) + ' ' + unitTxt(it);
      const row = it => { const k = ik(it), desc = T[k + '.desc'] != null ? T[k + '.desc'] : it.desc || ''; return `<tr><td>- ${F(k + '.name', it.name, 'ชื่อรายการ')}${desc || ed ? `<br><span style="color:#666">${F(k + '.desc', it.desc || '', 'รายละเอียด')}</span>` : ''}</td><td class="c">${F(k + '.period', period(it))}</td><td class="c">${F(k + '.qty', qtyTxt(it))}</td>
        <td class="c">${unit ? F(k + '.unit', priceTxt(it)) : ''}</td><td class="r"><b>${it.free ? '<span style="color:#c00">แถม</span>' : U.n(U.lineTotal(it)) + ' บาท'}</b></td></tr>`; };
      // the meeting-room block: its photo (the room's cover unless one was uploaded or removed) and a note the sales person writes;
      // the room's name and its service list are no longer printed on their own
      const isRoomIt = it => D.MEETING_ROOMS.some(r => r.id === it.ref);
      const meetAuto = r => r ? `${r.name}\n${r.desc}\n\nให้บริการ ดังนี้\n- โต๊ะพร้อมเก้าอี้ (รวมผ้าคลุม) สำหรับผู้เข้าร่วมประชุม\n- โต๊ะลงทะเบียนด้านหน้าห้อง\n- ${r.amen.join(' / ')}\n- น้ำดื่มบริการ และพนักงานบริการ` : '';
      const meetBlock = (k, room) => {
        const img = X.img !== undefined ? X.img : (room && room.img) || '';
        const pic = ed ? `<div class="qd-img">${img ? `<img src="${H(img)}" alt="">` : '<span>📷<br>เพิ่มรูป</span>'}<button type="button" class="qd-img-btn" data-act="qdImg" aria-label="เปลี่ยนรูป"></button>${img ? '<button type="button" class="ce-x" data-act="qdImgDel" aria-label="ลบรูป">' + ICON.x + '</button>' : ''}${X.img !== undefined ? '<button type="button" class="qd-rv" data-act="qdImgRv" title="ใช้รูปของห้อง">↺</button>' : ''}</div>`
          : img ? `<img src="${H(img)}" alt="" style="width:150px;border-radius:2px;flex:none">` : '';
        const items = q.items.filter(i => i.sec === k).map(it => { const ky = ik(it), sysName = isRoomIt(it) ? '' : it.name, sysDesc = isRoomIt(it) ? '' : it.desc || '';
          const name = T[ky + '.name'] != null ? T[ky + '.name'] : sysName, desc = T[ky + '.desc'] != null ? T[ky + '.desc'] : sysDesc;
          return `<tr><td style="padding:3px 0">${name || ed ? `<b>${F(ky + '.name', sysName, 'ชื่อห้อง (ไม่บังคับ)')}</b>` : ''}${desc || ed ? '<br>' + F(ky + '.desc', sysDesc, 'รายละเอียด (ไม่บังคับ)') : ''}</td><td class="r" style="padding:3px 0;white-space:nowrap">${unit ? F(ky + '.unit', U.n(it.price) + ' บาท × ' + it.q1 + ' ' + (it.u1 || '')) : ''}</td><td class="r" style="padding:3px 0 3px 12px;white-space:nowrap"><b>${it.free ? '<span style="color:#c00">แถม</span>' : U.n(U.lineTotal(it)) + ' บาท'}</b></td></tr>`; }).join('');
        const note = T.meetNote || '';
        return `<tr><td colspan="5"><div style="display:flex;gap:14px;align-items:flex-start">${pic}<div style="flex:1"><table>${items}</table>
          ${note || ed ? `<div style="margin-top:6px;color:#444">${F('meetNote', '', 'พิมพ์รายละเอียดห้องประชุมที่ต้องการแสดง (ไม่บังคับ)')}</div>` : ''}
          ${ed && room && !note ? `<button type="button" class="link no-print" data-act="qdMeetAuto" style="margin-top:6px">+ ใส่รายละเอียดห้องจากระบบ</button>` : ''}</div></div></td></tr>`;
      };
      // guest-room photos under the room line (one strip per room type): the type's photo unless changed on this quotation
      // (q.docEdit.rimg[key] = list of photos, [] = none). A line typed in by hand (no ref) is matched to a room type or a
      // meeting room by its name, e.g. "Deluxe Triple …" → Deluxe, "ห้องกินรี (…)" → Kinnaree; boutique / unmatched lines start without one
      const lc = x => String(x || '').toLowerCase();
      const famOf = t => t.fam.replace(/ ชั้น .*$/, '').replace(/ \(.*\)$/, '');
      const typeOf = it => D.ROOM_TYPES.find(r => r.id === it.ref) || (it.ref ? null : D.ROOM_TYPES.filter(t => t.img && lc(it.name).includes(lc(famOf(t)))).sort((a, b) => famOf(b).length - famOf(a).length)[0]);
      const meetOf = it => D.MEETING_ROOMS.find(r => r.id === it.ref) || (it.ref ? null : D.MEETING_ROOMS.find(r => [r.th, String(r.th || '').replace(/^ห้อง/, ''), r.name].filter(x => x && x.length > 2).some(x => lc(it.name).includes(lc(x)))));
      const rKey = it => { if (it.sec === 'meet') { const m = meetOf(it); return m ? 'm.' + m.id : ik(it); } const t = typeOf(it); return t ? 'r.' + t.id : it.ref && it.ref !== 'late' ? 'r.' + it.ref : ik(it); };
      // a room's photos: the ones set on the rooms page (✏️), else the built-in one; boutique rooms by their own ref
      const rSys = it => { if (it.sec === 'meet') { const m = meetOf(it); return m && m.img ? [m.img] : []; } const t = typeOf(it); if (t) return App.roomPhotosFor ? App.roomPhotosFor(t.id) : t.img ? [t.img] : [];
        const own = it.ref && App.roomPhotosFor ? App.roomPhotosFor(it.ref) : null; return own || []; };
      const roomPics = (it, i, all) => {
        if (it.ref === 'late' || it.free || all.findIndex(x => rKey(x) === rKey(it)) !== i) return '';
        // in the meeting section only room lines get a photo slot (not e.g. an LED screen)
        if (it.sec === 'meet' && !meetOf(it) && !/ห้อง|room|hall|ลาน/i.test(it.name || '')) return '';
        const k = rKey(it), own = (X.rimg || {})[k], list = own !== undefined ? own : rSys(it);
        if (!ed) return list.length ? `<tr><td colspan="5" style="padding-top:0"><div class="qd-rimgs">${list.map(u => `<img src="${H(u)}" alt="">`).join('')}</div></td></tr>` : '';
        return `<tr><td colspan="5" style="padding-top:0"><div class="qd-rimgs">${list.map((u, j) => `<div class="qd-img"><img src="${H(u)}" alt=""><button type="button" class="ce-x" data-act="qdRImgDel" data-k="${H(k)}" data-i="${j}" aria-label="ลบรูป">${ICON.x}</button></div>`).join('')}
          <div class="qd-img"><span>📷<br>เพิ่มรูปห้อง</span><button type="button" class="qd-img-btn" data-act="qdRImgAdd" data-k="${H(k)}" aria-label="เพิ่มรูปห้อง"></button>${own !== undefined ? `<button type="button" class="qd-rv" data-act="qdRImgRv" data-k="${H(k)}" title="ใช้รูปของห้องจากระบบ">↺</button>` : ''}</div></div></td></tr>`;
      };
      const condSys = [`- เพื่อเป็นการยืนยันการจัดงาน กรุณา เซ็นยืนยันใช้บริการในใบเสนอราคาและ/หรือ ชำระมัดจำ ${q.deposit || '30-50%'} จากยอดรวมตามใบเสนอราคาที่ ${S.bank}`,
        `- เมื่อทำการชำระเงินเรียบร้อยแล้ว นำส่งหลักฐานการชำระเงินมาที่ ${S.email} หรือ Line Official : ${S.line}`,
        '- หากมีการเปลี่ยนแปลงรายละเอียดการจัดงาน สามารถแจ้งที่เจ้าหน้าที่ฝ่ายขายล่วงหน้าอย่างน้อย 7 วัน',
        '- กรณียกเลิกกรุณาแจ้งล่วงหน้าอย่างน้อย 14 วัน ก่อนวันงาน หากแจ้งยกเลิกหลังจากนั้นต้องทำการชำระเงิน 100% ของยอดใบเสนอราคา',
        `- ยืนราคาถึงวันที่ ${U.fmtD(q.validUntil, { long: true })}${q.holdUntil ? ' · กันห้องประชุมไว้ชั่วคราวถึงวันที่ ' + U.fmtD(q.holdUntil, { long: true }) : ''}${q.items.some(i => i.sec === 'room') ? ' · วันปล่อยห้องพัก (cut-off) ' + U.fmtD(U.addDays(q.start, -14), { long: true }) : ''}`]
        .concat(ui.online !== false ? ['- ลูกค้าสามารถยืนยันและลงนามออนไลน์ผ่านลิงก์ที่แนบในอีเมล'] : [])
        .concat(['- เมื่อทำการชำระเงินผ่านบัตรเครดิตจะมีค่าบริการเพิ่ม 3% ของยอดใบเสนอราคา']).join('\n');
      const groups = [['room', 'ห้องพัก'], ['food', 'อาหารและเครื่องดื่ม'], ['meet', 'ห้องประชุม ณ โรงแรมลักษวรรณรีสอร์ท'], ['other', 'บริการอื่น ๆ']].filter(([k]) => q.items.some(i => i.sec === k));
      const mainRoom = D.MEETING_ROOMS.find(r => q.items.some(i => i.sec === 'meet' && i.ref === r.id));
      App.state.ui.doc.meetAuto = meetAuto(mainRoom);
      App.state.ui.doc.rSys = Object.fromEntries(q.items.filter(i => i.sec === 'room' || i.sec === 'meet').map(it => [rKey(it), rSys(it)]));
      return `<article class="doc${ed ? ' qd-editing' : ''}" id="qdPaper">
  <div style="display:flex;justify-content:space-between;gap:20px;align-items:flex-start">
    <div><b>${H(S.company)}</b><br>${H(S.address)}<br>ติดต่อโรงแรม ${H(S.phone)} / ติดต่อสำนักงานใหญ่ ${H(S.hq)}<br>สาขา <span style="background:#cfe6fb;padding:1px 40px 1px 8px;color:#1a3fd8">${F('branch', App.prop(App.siteOfQ(q)).th)}</span></div>
    ${(p => p.logo ? `<img src="${p.logo}" alt="${H(p.name)}" style="width:170px;flex:none">` : App.propLogo(p, 'doc-word'))(App.prop(App.siteOfQ(q)))}
  </div>
  <div class="blue b" style="margin:16px 0 10px;font-size:13px">Quotation<br>ใบเสนอราคา</div>
  <div style="display:grid;grid-template-columns:1.3fr 1fr 1fr 1fr;gap:6px 14px;margin-bottom:14px">
    <b>ผู้รับบริการ</b><b>ชื่อโครงการ/งาน</b><b>เสนอราคาโดย</b><b style="text-align:right">เลขที่ใบเสนอราคา</b>
    <span>เรียน : <span class="it">${F('contact', q.contact || '-')}</span></span><span class="it">${F('title', q.title)}</span><span class="it">${F('owner', owner ? owner.name : '')}</span><span class="it" style="text-align:right">${H(q.id)}</span>
    <span>ชื่อ บริษัท/หน่วยงาน : <span class="it">${F('client', q.clientFull || q.client)}</span></span><b>เบอร์ติดต่อ ผู้ประสานงาน</b><b style="text-align:center">วันที่จัดงาน</b><b style="text-align:right">วันที่เสนอราคา</b>
    <span>ที่อยู่ : <span class="it">${F('address', q.address || '-')}</span><br>เลขผู้เสียภาษี : <span class="it">${F('taxId', q.taxId || '-')}</span></span><span class="it">${F('phone', q.phone || '-')}</span><span class="it" style="text-align:center">${F('date', U.fmtRange(q.start, q.end, { long: true }))}</span><span class="it" style="text-align:right">${F('qdate', U.fmtD((q.updatedAt || U.today()).slice(0, 10), { long: true }))}</span>
  </div>
  <table><thead><tr><th>คำอธิบาย/รายละเอียด</th><th class="c">ระยะเวลาการใช้บริการ</th><th class="c">จำนวน หน่วย</th><th class="c">${unit ? 'ราคาต่อหน่วย' : ''}</th><th class="r">ราคารวม</th></tr></thead><tbody>
  ${groups.map(([k, name], gi) => `<tr class="grp"><td colspan="5">${gi + 1}. ${name}</td></tr>` +
    (k === 'meet' && mainRoom ? meetBlock(k, mainRoom) : k === 'room' || k === 'meet' ? q.items.filter(i => i.sec === k).map((it, i, all) => row(it) + roomPics(it, i, all)).join('') : q.items.filter(i => i.sec === k).map(row).join(''))).join('')}
  </tbody></table>
  <div style="display:flex;justify-content:flex-end;margin-top:12px"><table style="width:auto;min-width:260px">
    ${c.credit ? `<tr><td>ยอดรวมรายการ</td><td class="r">${U.n2(c.gross)}</td></tr><tr><td>หักค่าห้องประชุมด้วยค่าบุฟเฟ่ต์กลางวัน/เบรก${c.roomFree ? ' (ห้องประชุมฟรี)' : ''}</td><td class="r">−${U.n2(c.credit)}</td></tr>` : ''}
    ${c.disc || c.credit ? `<tr><td>ยอดรวมก่อนส่วนลด</td><td class="r">${U.n2(c.sub)}</td></tr>` : ''}
    ${c.disc ? `<tr><td>ส่วนลด ${q.discount.type === 'amt' ? '' : U.n(c.pct, c.pct % 1 ? 1 : 0) + '%'}</td><td class="r">−${U.n2(c.disc)}</td></tr>` : ''}
    ${ui.full ? `<tr><td>ราคาก่อนค่าบริการและภาษีมูลค่าเพิ่ม</td><td class="r">${U.n2(c.base)}</td></tr>
    <tr><td>ค่าบริการ (Service Charge) ${Math.round(S.service * 100)}%</td><td class="r">${U.n2(c.svc)}</td></tr>
    <tr><td>รวมก่อนภาษีมูลค่าเพิ่ม</td><td class="r">${U.n2(c.pre)}</td></tr>
    <tr><td>ภาษีมูลค่าเพิ่ม (VAT) ${Math.round(S.vat * 100)}%</td><td class="r">${U.n2(c.vat)}</td></tr>` : ''}</table></div>
  <div style="display:flex;justify-content:space-between;gap:12px;border-top:1px solid #999;margin-top:10px;padding-top:10px;flex-wrap:wrap"><b>ราคารวม ภาษีมูลค่าเพิ่ม(Vat) และค่าบริการ(Service Charge) แล้ว</b>
    <div style="text-align:right" class="blue"><b style="font-size:14px">${U.n2(c.net)} บาท</b><br><b>(${U.bahtText(c.net)})</b></div></div>
  <div style="display:grid;grid-template-columns:110px 1fr;gap:8px;margin-top:18px;color:#444;font-size:11px">
    <span>เงื่อนไขการจองห้องพัก และการชำระเงิน:</span>
    <div>${F('cond', condSys)}</div></div>
  <div class="sig">
    <div>(.................................................)<br>ผู้ยืนยันการจัดงาน/ผู้ชำระค่าบริการ<br>วันที่ ........./............./.................</div>
    <div>(.....${F('gm', S.gm)}.....)<br>ผู้จัดการทั่วไป<br>ผู้อนุมัติใบเสนอราคา ในนามบจก.ลักษวรรณ<br>วันที่ ........./............./.................</div>
    <div>${sigCell()}(${F('sigOwner', owner ? owner.name : '')})<br>พนักงานขายและการตลาด<br>Tel. ${F('sigTel', owner && owner.phone || S.phone)}<br>ผู้เสนอราคา ในนามบจก.ลักษวรรณ<br>${F('sigDate', U.fmtD((q.updatedAt || U.today()).slice(0, 10), { long: true }), 'วันที่')}${sigTools()}</div>
  </div>
</article>`;
    }
  };
  const DU = () => App.state.ui.doc;
  // the signature over ผู้เสนอราคา (owner, 19 Nov 2026): the quotation owner's; when another name is typed there, that
  // user's (none if the name matches no user, so nobody's signature appears under someone else's name).
  // Names are compared without titles (นาย / นาง / นางสาว / น.ส. / Mr …), nicknames in brackets, spaces and dots.
  const nameKey = s => String(s || '').replace(/\([^)]*\)/g, ' ').trim().replace(/^(นางสาว|นาง|นาย|น\.ส\.|ด\.ช\.|ด\.ญ\.|mrs\.?|mr\.?|ms\.?|miss)\s*/i, '').replace(/[\s.]+/g, '').toLowerCase();
  const userByName = s => {
    const k = nameKey(s); if (k.length < 2) return null;
    const us = Store.db.users.filter(u => u.name);
    return us.find(u => nameKey(u.name) === k) || us.find(u => { const n = nameKey(u.name); return n.length >= 4 && k.length >= 4 && (k.includes(n) || n.includes(k)); }) || null;
  };
  // print: a quotation that runs only a little past one A4 page (up to about 25%, e.g. just the signatures spilling over)
  // is shrunk evenly to fit one page (down to 80%); a longer one prints on several pages as before. Runs for the print button and Ctrl+P.
  const MM = 96 / 25.4, PG_W = 190, PG_H = 275; // the A4 area inside the 10 mm print margins, with a little room
  let fitOld = null;
  const qdUnfit = () => { const p = document.getElementById('qdPaper'); if (p && fitOld != null) { p.setAttribute('style', fitOld); if (!fitOld) p.removeAttribute('style'); } fitOld = null; };
  const qdFit = () => {
    const p = document.getElementById('qdPaper'); if (!p) return;
    qdUnfit(); fitOld = p.getAttribute('style') || '';
    Object.assign(p.style, { width: PG_W + 'mm', maxWidth: 'none', minWidth: '0', padding: '0', boxShadow: 'none' });
    const k = PG_H * MM / p.offsetHeight;
    if (k >= 1 || k < 0.8) return;
    p.style.zoom = k; p.style.width = (PG_W / k) + 'mm';
  };
  window.addEventListener('beforeprint', qdFit); window.addEventListener('afterprint', qdUnfit);
  Object.assign(App.ACT, {
    docCh(el) { DU().ch = el.dataset.v; App.render(); },
    docToDel(el) { DU().to.splice(Number(el.dataset.i), 1); App.render(); },
    docPrint() { qdFit(); window.print(); },
    // save the quotation as a file made in the browser (not the print window): on a phone the print/share sheet can snapshot
    // only the part of the paper that is on screen, so this draws the whole paper at A4 width whatever the screen
    docSave() {
      const ui = DU(), q = Store.db.quotes.find(x => x.id === ui.id);
      if (!q || !App.savePaper) return;
      if (ui.edit && ui.dirty) { App.toast('กด “บันทึกแก้ไขข้อมูล” ก่อนบันทึกเป็นไฟล์'); return; }
      if (ui.edit) { ui.edit = false; App.render(); }
      App.modal(`<h2>บันทึกเป็นไฟล์</h2><p class="small muted" style="margin-top:-4px">บันทึกใบเสนอราคา ${H(q.id)} ลงเครื่องนี้</p>
        <div class="grid g3" style="gap:8px;margin:14px 0">${[['pdf', 'PDF', 'กระดาษ A4'], ['png', 'รูปภาพ PNG', 'คมชัด'], ['jpg', 'รูปภาพ JPG', 'ไฟล์เล็ก ส่งทาง LINE']].map(([k, t, d]) => `<button class="btn ghost" style="height:auto;padding:12px;flex-direction:column;gap:2px" data-kind="${k}"><b>${t}</b><span class="xs muted">${d}</span></button>`).join('')}</div>
        <div class="small" id="qsMsg" style="min-height:20px" role="status"></div>
        <div class="acts"><button class="btn ghost" data-act="closeModal">ปิด</button></div>`, bg => {
        const msg = bg.querySelector('#qsMsg');
        bg.querySelectorAll('[data-kind]').forEach(x => x.onclick = () => {
          const el = document.getElementById('qdPaper'); if (!el) return;
          bg.querySelectorAll('[data-kind]').forEach(y => { y.disabled = true; });
          msg.className = 'small muted'; msg.textContent = 'กำลังสร้างไฟล์…';
          App.savePaper(x.dataset.kind, el, 'quotation-' + String(q.id).replace(/[^A-Za-z0-9-]/g, ''), { orient: 'portrait', width: Math.round(PG_W * MM), style: { padding: '28px 26px', fontSize: '12px' }, cuts: 'tr, table, .sig' })
            .then(() => { App.closeModal(); App.toast('บันทึกไฟล์แล้ว'); App.touch(q, 'บันทึกไฟล์ใบเสนอราคา (' + x.dataset.kind.toUpperCase() + ')'); })
            .catch(e => { msg.className = 'small red'; msg.textContent = 'บันทึกไม่สำเร็จ: ' + (e.message || e); bg.querySelectorAll('[data-kind]').forEach(y => { y.disabled = false; }); });
        });
      });
    },
    // the customer's copy leaves out the service charge / VAT breakdown; the full copy shows it
    docVer(el) { DU().full = el.dataset.v === '1'; App.render(); },
    qdTab(el) {
      const ui = DU(), q = Store.quote(App.state.params[0]);
      if (el.dataset.v === 'edit') { if (!ui.edit) { ui.edit = true; ui.dirty = false; ui.draft = JSON.parse(JSON.stringify(q.docEdit || {})); } App.render(); return; }
      if (!ui.edit) return;
      const leave = () => { ui.edit = false; ui.draft = null; ui.dirty = false; App.render(); };
      if (ui.dirty) App.confirm('ยังไม่ได้บันทึกการแก้ไข — ทิ้งการแก้ไขนี้?', leave, 'ทิ้งการแก้ไข'); else leave();
    },
    qdCancel() { const ui = DU(); ui.edit = false; ui.draft = null; ui.dirty = false; App.render(); },
    qdSave() {
      const ui = DU(), q = Store.quote(App.state.params[0]), d = ui.draft || {};
      const out = {}; if (d.t && Object.keys(d.t).length) out.t = d.t; if (d.img !== undefined) out.img = d.img; if (d.sig !== undefined) out.sig = d.sig; if (d.rimg && Object.keys(d.rimg).length) out.rimg = d.rimg;
      if (Object.keys(out).length) q.docEdit = out; else delete q.docEdit;
      ui.edit = false; ui.draft = null; ui.dirty = false;
      App.touch(q, 'แก้ไขข้อมูลบนใบเสนอราคา'); App.render(); App.toast('บันทึกการแก้ไขบนใบเสนอราคาแล้ว');
    },
    qdRv(el) { const d = DU().draft; if (d && d.t) { delete d.t[el.dataset.k]; DU().dirty = true; App.render(); } },
    qdMeetAuto() { const ui = DU(), d = ui.draft; if (!d) return; (d.t || (d.t = {})).meetNote = ui.meetAuto || ''; ui.dirty = true; App.render(); },
    async qdImg() {
      const ui = DU(), d = ui.draft; if (!d || !g.CatalogImages) return;
      const [f] = await g.CatalogImages.pickFiles(false); if (!f) return;
      App.toast('กำลังอัปโหลดรูป…');
      try { d.img = await g.CatalogImages.storeImage(f); ui.dirty = true; App.render(); } catch (e) { App.toast(e.message || 'อัปโหลดรูปไม่สำเร็จ'); }
    },
    // guest-room photos on the quotation (per room type)
    async qdRImgAdd(el) {
      const ui = DU(), d = ui.draft, k = el.dataset.k; if (!d || !g.CatalogImages) return;
      const fs = await g.CatalogImages.pickFiles(true); if (!fs.length) return;
      App.toast('กำลังอัปโหลดรูป…');
      try {
        const cur = (d.rimg || {})[k] !== undefined ? d.rimg[k].slice() : (App.state.ui.doc.rSys || {})[k] || [];
        for (const f of fs) cur.push(await g.CatalogImages.storeImage(f));
        (d.rimg || (d.rimg = {}))[k] = cur; ui.dirty = true; App.render();
      } catch (e) { App.toast(e.message || 'อัปโหลดรูปไม่สำเร็จ'); }
    },
    qdRImgDel(el) {
      const ui = DU(), d = ui.draft, k = el.dataset.k; if (!d) return;
      const cur = (d.rimg || {})[k] !== undefined ? d.rimg[k].slice() : ((App.state.ui.doc.rSys || {})[k] || []).slice();
      cur.splice(Number(el.dataset.i), 1); (d.rimg || (d.rimg = {}))[k] = cur; ui.dirty = true; App.render();
    },
    qdRImgRv(el) { const ui = DU(), d = ui.draft; if (d && d.rimg) { delete d.rimg[el.dataset.k]; ui.dirty = true; App.render(); } },
    async qdSig() {
      const ui = DU(), d = ui.draft; if (!d || !g.CatalogImages) return;
      const [f] = await g.CatalogImages.pickFiles(false); if (!f) return;
      App.toast('กำลังอัปโหลดลายเซ็น…');
      try { d.sig = await App.sigUpload(f); ui.dirty = true; App.render(); } catch (e) { App.toast(e.message || 'อัปโหลดลายเซ็นไม่สำเร็จ'); }
    },
    qdSigDel() { const ui = DU(); if (ui.draft) { ui.draft.sig = ''; ui.dirty = true; App.render(); } },
    qdSigRv() { const ui = DU(); if (ui.draft) { delete ui.draft.sig; ui.dirty = true; App.render(); } },
    qdImgDel() { const ui = DU(); if (ui.draft) { ui.draft.img = ''; ui.dirty = true; App.render(); } },
    qdImgRv() { const ui = DU(); if (ui.draft) { delete ui.draft.img; ui.dirty = true; App.render(); } },
    docSend() {
      const q = Store.quote(App.state.params[0]), ui = DU(), c = App.calc(q);
      if (ui.ch !== 'pdf' && !q.bookOk && q.status !== 'confirmed') { App.toast('ต้องให้ผู้ดูแลระบบอนุมัติใบเสนอราคาก่อน จึงส่งให้ลูกค้าได้'); return; }
      const subject = `ใบเสนอราคา ${q.id} · ${q.title} · ${App.prop(App.siteOfQ(q)).th}`;
      const summary = `${ui.msg}\n\nเลขที่: ${q.id}\nงาน: ${q.title}\nวันที่: ${U.fmtRange(q.start, q.end)} · ${q.pax} ท่าน\nยอดสุทธิ: ${U.n2(c.net)} บาท (รวม Service และ VAT)\nยืนราคาถึง: ${U.fmtD(q.validUntil)}`;
      let note = '';
      if (ui.ch === 'email') {
        if (!ui.to.length) { App.toast('กรุณาระบุอีเมลผู้รับ'); return; }
        const [to, ...cc] = ui.to;
        location.href = `mailto:${encodeURIComponent(to)}?${cc.length ? 'cc=' + encodeURIComponent(cc.join(',')) + '&' : ''}subject=${encodeURIComponent(subject)}&body=${encodeURIComponent(summary + '\n\n(แนบไฟล์ PDF ใบเสนอราคา)')}`;
        note = 'ส่งอีเมลถึง ' + ui.to.join(', ');
        App.toast('เปิดโปรแกรมอีเมลแล้ว — แนบไฟล์ PDF จากปุ่ม “พิมพ์ / PDF”');
      } else if (ui.ch === 'line') {
        window.open('https://line.me/R/msg/text/?' + encodeURIComponent(summary), '_blank', 'noopener');
        note = 'ส่งทาง LINE';
      } else if (ui.ch === 'link') {
        const url = location.href.split('#')[0] + '#/doc/' + qid(q.id);
        (navigator.clipboard ? navigator.clipboard.writeText(url) : Promise.reject()).then(() => App.toast('คัดลอกลิงก์แล้ว'), () => App.modal(`<h2>ลิงก์ใบเสนอราคา</h2><input class="input" value="${H(url)}" readonly onclick="this.select()"><div class="acts"><button class="btn dark" data-act="closeModal">ปิด</button></div>`));
        note = 'คัดลอกลิงก์ใบเสนอราคา';
      } else { qdFit(); window.print(); note = 'พิมพ์ / บันทึก PDF'; }
      const ver = (q.history || []).filter(h => /^เวอร์ชัน/.test(h.t)).length + 1;
      App.touch(q, `เวอร์ชัน ${ver} · ${note}`);
      setTimeout(() => App.render(), 50);
    }
  });
  Object.assign(App.CHG, {
    docToAdd(el) { const v = el.value.trim(); if (v && /.+@.+/.test(v)) { DU().to.push(v); App.render(); } else if (v) App.toast('อีเมลไม่ถูกต้อง'); },
    docMsg(el) { DU().msg = el.value; },
    docT(el) { DU()[el.dataset.f] = el.checked; App.render(); },
    docValid(el) { const q = Store.quote(App.state.params[0]); q.validUntil = el.value; App.touch(q); App.render(); }
  });
  /* ---------- meeting-room overtime: a separate bill on a confirmed quote ----------
   * 2,000 baht per room per hour past 17:00 (or past the booked end); the bill refers back to the agreed quote */
  const OT_RATE = 2000;
  const otRooms = q => q.items.filter(i => i.sec === 'meet' && D.MEETING_ROOMS.some(r => r.id === i.ref)).map(i => D.MEETING_ROOMS.find(r => r.id === i.ref)).filter((r, k, all) => all.indexOf(r) === k);
  const otCalc = bill => { const S = Store.db.settings, sub = (Number(bill.hours) || 0) * (Number(bill.rate) || OT_RATE), svc = Math.round(sub * S.service * 100) / 100, vat = Math.round((sub + svc) * S.vat * 100) / 100; return { sub, svc, vat, net: Math.round((sub + svc + vat) * 100) / 100 }; };
  const canOT = q => q.status === 'confirmed' && App.salesRole() && otRooms(q).length;
  App.otCard = q => {
    const bills = q.otBills || [];
    if (q.status !== 'confirmed' && !bills.length) return '';
    return `<section class="card pad"><div class="between" style="margin-bottom:8px"><h3>ค่าล่วงเวลาห้องประชุม</h3>${canOT(q) ? '<button class="btn ghost sm" data-act="otNew">+ ออกบิล</button>' : ''}</div>
      <div class="xs muted" style="margin-bottom:8px">ใช้ห้องเกินเวลา ${U.n(OT_RATE)} บาท/ห้อง/ชั่วโมง · ออกบิลแยกจากใบเสนอราคา</div>
      ${bills.map(b => { const c = otCalc(b); return `<div class="between" style="padding:8px 0;border-top:1px solid var(--line)"><span class="small"><b>${H(b.no)}</b> · ${H(b.roomName)} · ${U.fmtD(b.date, { year: false })} · ${b.hours} ชม.<br><span class="xs muted">${H(b.byName || '')} · ${H((b.at || '').slice(0, 16).replace('T', ' '))}</span></span>
        <span class="row" style="gap:6px;flex-wrap:nowrap"><b class="num small">฿${U.n2(c.net)}</b><a class="btn ghost sm" href="#/otbill/${encodeURIComponent(q.id)}/${encodeURIComponent(b.id)}">ดู/พิมพ์</a></span></div>`; }).join('') || '<div class="small muted">ยังไม่มีบิลค่าล่วงเวลา</div>'}</section>`;
  };
  Object.assign(App.ACT, {
    otNew() {
      const q = Store.quote(App.state.params[0]); if (!q || !canOT(q)) return;
      const rooms = otRooms(q), days = U.daysOf(q.start, q.end);
      App.modal(`<h2>ออกบิลค่าล่วงเวลา</h2><p class="muted" style="margin-top:-8px">${H(q.id)} · ${H(q.client)} · ${H(q.title)}</p>
        <div class="grid g2"><div><label class="f" for="otRoom">ห้องประชุม</label><select class="input" id="otRoom">${rooms.map(r => `<option value="${r.id}">${H(r.th || r.name)}</option>`).join('')}</select></div>
          <div><label class="f" for="otDate">วันที่ใช้ห้องเกินเวลา</label><select class="input" id="otDate">${days.map(d => `<option value="${d}" ${d === U.today() ? 'selected' : ''}>${U.fmtD(d)}</option>`).join('')}</select></div></div>
        <div class="grid g2" style="margin-top:14px"><div><label class="f" for="otFrom">เวลาเลิกตามกำหนด</label><input class="input" id="otFrom" type="time" value="17:00"></div><div><label class="f" for="otTo">เวลาเลิกจริง</label><input class="input" id="otTo" type="time" value="19:00"></div></div>
        <div class="field" style="margin-top:14px"><label class="f" for="otHours">จำนวนชั่วโมงที่คิดเงิน</label><input class="input" id="otHours" type="number" min="0.5" max="24" step="0.5" value="2"><div class="xs muted" style="margin-top:4px">คิดจากเวลาให้อัตโนมัติ ปัดขึ้นทีละครึ่งชั่วโมง แก้ได้</div></div>
        <div class="field"><label class="f" for="otNote">หมายเหตุ</label><input class="input" id="otNote" placeholder="เช่น ประชุมต่อเนื่องจากช่วงบ่าย"></div>
        <div class="note" id="otSum" style="margin-top:6px"></div>
        <div class="small red" id="otErr" role="alert"></div>
        <div class="acts"><button class="btn ghost" data-act="closeModal">ยกเลิก</button><button class="btn red" id="otOk">ออกบิล</button></div>`, bg => {
        const $ = id => bg.querySelector('#' + id);
        const sum = () => { const h = Number($('otHours').value) || 0, c = otCalc({ hours: h, rate: OT_RATE }); $('otSum').innerHTML = `${h} ชม. × ${U.n(OT_RATE)} = ${U.n2(c.sub)} · ค่าบริการ ${U.n2(c.svc)} · VAT ${U.n2(c.vat)} · <b>สุทธิ ${U.n2(c.net)} บาท</b>`; };
        const fromTimes = () => { const [a, b] = [$('otFrom').value, $('otTo').value].map(t => { const [h, m] = (t || '0:0').split(':').map(Number); return h * 60 + m; }); const mins = b - a; if (mins > 0) $('otHours').value = Math.ceil(mins / 30) / 2; sum(); };
        $('otFrom').onchange = fromTimes; $('otTo').onchange = fromTimes; $('otHours').oninput = sum; sum();
        $('otOk').onclick = () => {
          const h = Number($('otHours').value);
          if (!(h > 0 && h <= 24)) { $('otErr').textContent = 'จำนวนชั่วโมงต้องอยู่ระหว่าง 0.5–24'; return; }
          const r = D.MEETING_ROOMS.find(x => x.id === $('otRoom').value), me = App.me(), bills = q.otBills || (q.otBills = []);
          const b = { id: 'ot' + Date.now().toString(36), no: 'OT-' + q.id.replace(/^QT-/, '') + '-' + (bills.length + 1), room: r.id, roomName: r.th || r.name, date: $('otDate').value, from: $('otFrom').value, to: $('otTo').value, hours: h, rate: OT_RATE, note: $('otNote').value.trim().slice(0, 200), at: U.nowTH(), by: me.id, byName: me.name };
          bills.push(b); App.closeModal(); App.touch(q, `ออกบิลค่าล่วงเวลา ${b.no} (${r.th || r.name} ${h} ชม.)`);
          App.go('#/otbill/' + encodeURIComponent(q.id) + '/' + encodeURIComponent(b.id));
        };
      });
    },
    otDel(el) {
      const q = Store.quote(App.state.params[0]); if (!q || !App.salesRole()) return;
      const b = (q.otBills || []).find(x => x.id === el.dataset.id); if (!b) return;
      App.confirm('ลบบิล ' + b.no + '?', () => { q.otBills = q.otBills.filter(x => x !== b); App.touch(q, 'ลบบิลค่าล่วงเวลา ' + b.no); App.go('#/quote/' + encodeURIComponent(q.id)); }, 'ลบบิล');
    }
  });
  // the printable overtime bill, with the agreed quote it belongs to
  App.V.otbill = {
    nav: 'quote', title: 'บิลค่าล่วงเวลา',
    render(p) {
      const q = Store.quote(p[0]), b = q && (q.otBills || []).find(x => x.id === p[1]);
      if (!b) return '<div class="empty">ไม่พบบิล — <a href="#/quotes">กลับ</a></div>';
      const S = Store.db.settings, c = otCalc(b), qc = App.calc(q);
      return `<div class="page-hd no-print"><div><div class="small"><a class="link" href="#/quote/${encodeURIComponent(q.id)}">← ${H(q.id)}</a></div><h1>บิลค่าล่วงเวลา ${H(b.no)}</h1></div>
        <div class="row">${App.salesRole() ? `<button class="btn ghost red" data-act="otDel" data-id="${H(b.id)}">ลบบิล</button>` : ''}<button class="btn red" onclick="window.print()">พิมพ์ / PDF</button></div></div>
      <article class="doc">
        <div style="display:flex;justify-content:space-between;gap:20px;align-items:flex-start"><div><b>${H(S.company)}</b><br>${H(S.address)}<br>โทร ${H(S.phone || '')}</div>${(p => p.logo ? `<img src="${p.logo}" alt="${H(p.name)}" style="width:170px;flex:none">` : App.propLogo(p, 'doc-word'))(App.prop(App.siteOfQ(q)))}</div>
        <div class="blue b" style="margin:16px 0 10px;font-size:13px">Overtime Invoice<br>ใบแจ้งค่าล่วงเวลาห้องประชุม</div>
        <div style="display:grid;grid-template-columns:1.3fr 1fr 1fr;gap:6px 14px;margin-bottom:14px">
          <b>ผู้รับบริการ</b><b>เลขที่บิล</b><b>วันที่ออกบิล</b>
          <span>${H(q.clientFull || q.client)}<br>${H(q.contact || '')} ${H(q.phone || '')}</span><span class="it">${H(b.no)}</span><span class="it">${U.fmtD(b.at.slice(0, 10))}</span>
        </div>
        <div style="background:#f5f5f5;padding:8px 10px;margin-bottom:12px;font-size:12px"><b>อ้างอิงใบเสนอราคาที่ตกลงไว้</b> · ${H(q.id)} · ${H(q.title)} · วันงาน ${U.fmtRange(q.start, q.end)} · ${U.n(q.pax)} ท่าน · ยอดตามใบเสนอราคา ${U.n2(qc.net)} บาท</div>
        <table><thead><tr><th>รายการ</th><th class="c">วันที่</th><th class="c">เวลา</th><th class="c">ชั่วโมง</th><th class="c">ราคา/ชม.</th><th class="r">จำนวนเงิน</th></tr></thead><tbody>
          <tr><td>ค่าล่วงเวลาห้องประชุม ${H(b.roomName)}${b.note ? `<br><span style="color:#666">${H(b.note)}</span>` : ''}</td><td class="c">${U.fmtD(b.date)}</td><td class="c">${H(b.from || '')}–${H(b.to || '')}</td><td class="c">${b.hours}</td><td class="c">${U.n(b.rate)}</td><td class="r">${U.n2(c.sub)}</td></tr>
        </tbody></table>
        <div style="display:flex;justify-content:flex-end;margin-top:12px"><table style="width:auto;min-width:260px">
          <tr><td>รวม</td><td class="r">${U.n2(c.sub)}</td></tr>
          <tr><td>ค่าบริการ (Service Charge) ${Math.round(S.service * 100)}%</td><td class="r">${U.n2(c.svc)}</td></tr>
          <tr><td>ภาษีมูลค่าเพิ่ม (VAT) ${Math.round(S.vat * 100)}%</td><td class="r">${U.n2(c.vat)}</td></tr></table></div>
        <div style="display:flex;justify-content:space-between;gap:12px;border-top:1px solid #999;margin-top:10px;padding-top:10px;flex-wrap:wrap"><b>ยอดชำระ (รวมค่าบริการและภาษีมูลค่าเพิ่ม)</b><div style="text-align:right" class="blue"><b style="font-size:14px">${U.n2(c.net)} บาท</b><br><b>(${U.bahtText(c.net)})</b></div></div>
        <div style="margin-top:14px;color:#444;font-size:11px">ห้องประชุมเต็มวัน 08:00–17:00 (พักกลางวัน 12:00–13:00) · ใช้ห้องเกินเวลา คิด ${U.n(OT_RATE)} บาท/ห้อง/ชั่วโมง · บิลนี้แยกจากใบเสนอราคา ${H(q.id)}</div>
        <div style="display:grid;grid-template-columns:1fr 1fr;gap:40px;margin-top:40px;text-align:center"><div><div style="border-bottom:1px solid #333;margin:0 30px 6px;height:30px"></div>ผู้รับบริการ</div><div><div style="border-bottom:1px solid #333;margin:0 30px 6px;height:30px"></div>${H(b.byName || '')}<br>ผู้ออกบิล</div></div>
      </article>`;
    }
  };
  /* ---------- the admin approves the quotation (อนุมัติใบเสนอราคา) ---------- */
  // ร่าง → ส่งขออนุมัติ (รออนุมัติ) → ผู้ดูแลระบบอนุมัติ (รอยืนยันการจอง · กันห้องไว้) → ลูกค้ายืนยัน → ผู้ดูแลระบบอนุมัติจัดงาน
  // → ใบฟังก์ชัน → ใบฟังก์ชันได้รับอนุมัติ (อนุมัติฟังก์ชั่น)
  function apprStep(q) {
    if (q.status === 'pending' && q.bookOk) return `<div class="note red" style="margin-bottom:12px"><b>อนุมัติใบเสนอราคาแล้ว แต่ห้องประชุมทับเวลากับการจองอื่น</b><div class="xs" style="margin-top:2px">ต้องให้ผู้ดูแลระบบอนุมัติจองทับเวลาก่อน แล้วกด “ไปขั้นรอยืนยันการจอง”</div></div>`;
    if (q.status === 'pending') return `<div class="note" style="margin-bottom:12px;background:#FFE1C2;color:#7A3500"><b>รออนุมัติจากผู้ดูแลระบบ</b>
      <div class="xs" style="margin-top:2px">${q.askOk ? 'ส่งขออนุมัติโดย ' + H(q.askOk.byName || '-') + ' · ' + H((q.askOk.at || '').slice(0, 16).replace('T', ' ')) : ''}</div>
      <div class="xs" style="margin-top:2px">พิมพ์ใบเสนอราคาให้ผู้ดูแลระบบเซ็น แล้วรอผู้ดูแลระบบกด “อนุมัติใบเสนอราคา”</div>
      <div class="row" style="gap:12px;margin-top:6px"><a class="link small" href="#/doc/${qid(q.id)}" style="font-weight:700">พิมพ์ใบเสนอราคา</a><button class="link small" data-act="qAskUndo">ดึงกลับมาแก้ไข</button></div></div>`;
    if (q.status === 'draft' && q.okBack) return `<div class="note red" style="margin-bottom:12px"><b>ผู้ดูแลระบบตีกลับ</b><div class="xs" style="margin-top:2px">${H(q.okBack.byName || '-')} · ${H((q.okBack.at || '').slice(0, 16).replace('T', ' '))}${q.okBack.why ? ' · ' + H(q.okBack.why) : ''}</div></div>`;
    if (q.status === 'draft') return `<div class="xs muted" style="margin-bottom:10px">ร่างเสร็จแล้วกด “ส่งขออนุมัติ” แล้วพิมพ์ใบเสนอราคาให้ผู้ดูแลระบบเซ็น</div>`;
    return '';
  }
  Object.assign(App.ACT, {
    qAskOk() {
      const q = cur(), me = App.me(); if (q.status !== 'draft') return;
      App.confirm('ส่งใบเสนอราคา ' + q.id + ' ให้ผู้ดูแลระบบอนุมัติ?', () => {
        q.status = 'pending'; q.askOk = { by: me.id, byName: me.name, at: U.nowTH() }; delete q.okBack;
        App.touch(q, 'ส่งขออนุมัติใบเสนอราคา'); App.render(); App.toast('ส่งขออนุมัติแล้ว · พิมพ์ใบเสนอราคาให้ผู้ดูแลระบบเซ็น');
      }, 'ส่งขออนุมัติ');
    },
    qAskUndo() {
      const q = cur(); if (q.status !== 'pending') return;
      q.status = 'draft'; delete q.askOk; App.touch(q, 'ดึงใบเสนอราคากลับมาแก้ไข'); App.render();
    },
    qOkBack() {
      const q = cur(), me = App.me(); if (me.role !== 'admin' || q.status !== 'pending') return;
      App.modal(`<h2>ตีกลับใบเสนอราคา ${H(q.id)}</h2><label class="f">เหตุผล (ไม่บังคับ)</label><textarea class="input" rows="3" id="okBackWhy"></textarea>
        <div class="acts"><button class="btn ghost" data-act="closeModal">ยกเลิก</button><button class="btn red" data-act="qOkBackGo">ตีกลับ</button></div>`);
    },
    qOkBackGo() {
      const q = cur(), me = App.me(); if (me.role !== 'admin' || q.status !== 'pending') return;
      const why = ((document.getElementById('okBackWhy') || {}).value || '').trim().slice(0, 500);
      q.status = 'draft'; delete q.askOk; q.okBack = { by: me.id, byName: me.name, at: U.nowTH(), why };
      App.touch(q, 'ผู้ดูแลระบบตีกลับใบเสนอราคา' + (why ? ' · ' + why : '')); App.closeModal(); App.render(); App.toast('ตีกลับแล้ว');
    }
  });
  // after the customer confirms (sales marks it), the admin approves the event (อนุมัติจัดงาน) → function sheets can be made
  // a button whose Thai is the same as a status name (อนุมัติจัดงาน) gets its own translation ('… (ปุ่ม)')
  const btnT = (th, key) => (g.I18N && g.I18N.lang && g.I18N.lang !== 'th' ? g.I18N.t(key) : th);
  function eventOkBox(q) {
    const admin = App.me().role === 'admin', t = x => H((x.at || '').slice(0, 16).replace('T', ' '));
    if (q.status === 'confirmed') return q.eventOk ? `<div class="note" style="margin-top:12px;background:var(--teal-soft);color:var(--teal-d)"><b>✓ อนุมัติจัดงานแล้ว</b><div class="xs" style="margin-top:2px">โดย ${H(q.eventOk.byName)} · ${t(q.eventOk)}${q.custOk ? ' · ลูกค้ายืนยันเมื่อ ' + t(q.custOk) : ''}</div>
      ${admin && !App.beoOfQ(q.id) ? '<button class="link red small" data-act="qEventUndo" style="margin-top:6px">ยกเลิกการอนุมัติจัดงาน</button>' : ''}</div>` : '';
    if (q.status !== 'tentative' || !q.bookOk) return '';
    if (!q.custOk) return admin ? `<button class="btn ghost sm" style="width:100%;margin-top:10px" data-act="qEventOk">อนุมัติจัดงาน (ลูกค้ายืนยันแล้ว)</button>` : '';
    return `<div class="note" style="margin-top:12px;background:#FFE1C2;color:#8A3F00"><b>ลูกค้ายืนยันการจองแล้ว · รอผู้ดูแลระบบอนุมัติจัดงาน</b>
      <div class="xs" style="margin-top:2px">โดย ${H(q.custOk.byName)} · ${t(q.custOk)}</div>
      <div class="row" style="gap:12px;margin-top:6px">${admin ? `<button class="btn teal sm" data-act="qEventOk">${btnT('อนุมัติจัดงาน', 'อนุมัติจัดงาน (ปุ่ม)')}</button>` : ''}<button class="link small" data-act="qCustUndo">ยกเลิกการยืนยันของลูกค้า</button></div></div>`;
  }
  Object.assign(App.ACT, {
    qCustOk() {
      const q = cur(), me = App.me(); if (q.status !== 'tentative' || !q.bookOk) return;
      App.confirm('ลูกค้ายืนยันการจอง ' + q.id + ' · ' + q.client + ' แล้ว? ระบบจะส่งให้ผู้ดูแลระบบอนุมัติจัดงาน', () => {
        q.custOk = { by: me.id, byName: me.name, at: U.nowTH() }; App.touch(q, 'ลูกค้ายืนยันการจอง · รออนุมัติจัดงาน'); App.render(); App.toast('บันทึกแล้ว · รอผู้ดูแลระบบอนุมัติจัดงาน');
      }, 'ลูกค้ายืนยันแล้ว');
    },
    qCustUndo() { const q = cur(); if (q.status !== 'tentative') return; delete q.custOk; App.touch(q, 'ยกเลิกการยืนยันของลูกค้า'); App.render(); },
    qEventOk() {
      const q = cur(), me = App.me(); if (me.role !== 'admin' || q.status !== 'tentative' || !q.bookOk) return;
      if (!App.overlapOk(q)) { App.toast('ห้องประชุมทับเวลากับการจองอื่น — อนุมัติจองทับเวลาก่อน'); return; }
      App.confirm('อนุมัติจัดงาน ' + q.id + ' · ' + q.client + '? หลังอนุมัติจะออกใบฟังก์ชันได้', () => {
        if (!q.custOk) q.custOk = { by: me.id, byName: me.name, at: U.nowTH() };
        q.eventOk = { by: me.id, byName: me.name, at: U.nowTH() }; q.status = 'confirmed';
        App.touch(q, 'อนุมัติจัดงาน'); App.render(); App.toast('อนุมัติจัดงานแล้ว · ออกใบฟังก์ชันได้');
      }, btnT('อนุมัติจัดงาน', 'อนุมัติจัดงาน (ปุ่ม)'));
    },
    qEventUndo() {
      const q = cur(); if (App.me().role !== 'admin' || q.status !== 'confirmed' || App.beoOfQ(q.id)) return;
      App.confirm('ยกเลิกการอนุมัติจัดงาน ' + q.id + '? สถานะจะกลับเป็นรอยืนยันการจอง', () => { delete q.eventOk; q.status = 'tentative'; App.touch(q, 'ยกเลิกการอนุมัติจัดงาน'); App.render(); }, 'ยกเลิกการอนุมัติ');
    }
  });
  function bookOkBox(q) {
    const ok = q.bookOk, admin = App.me().role === 'admin', net = Math.round(App.calc(q).net * 100) / 100;
    if (!ok) return admin && q.status !== 'cancelled' ? `<div class="row" style="gap:8px;margin-top:12px"><button class="btn teal sm" style="flex:1" data-act="qBookOk">อนุมัติใบเสนอราคา</button>${q.status === 'pending' ? '<button class="btn ghost sm" style="color:var(--red)" data-act="qOkBack">ตีกลับ</button>' : ''}</div>` : '';
    // yellow while waiting for the customer; green once sales marks ลูกค้ายืนยันการจอง
    const moved = Math.abs((Number(ok.net) || 0) - net) > 0.005, done = q.status === 'confirmed' && !moved;
    return `<div class="note" style="margin-top:12px;background:${done ? 'var(--teal-soft)' : 'var(--yellow-soft)'};color:${done ? 'var(--teal-d)' : 'var(--yellow-d)'}">
      <b><span>✓</span> <span>อนุมัติใบเสนอราคาแล้ว</span></b><div class="xs" style="margin-top:2px">โดย ${H(ok.byName)} · ${H((ok.at || '').slice(0, 16).replace('T', ' '))} · ฿${U.n2(ok.net)}</div>
      ${q.status === 'confirmed' || q.custOk ? '' : `<div class="xs" style="margin-top:2px;font-weight:600">รอลูกค้ายืนยันการจอง</div>`}
      ${moved ? `<div class="xs red" style="margin-top:4px">ยอดเปลี่ยนหลังอนุมัติ · ตอนนี้ ฿${U.n2(net)}</div>` : ''}
      ${admin ? `<div class="row" style="gap:12px;margin-top:6px">${moved ? '<button class="link small" data-act="qBookOk" style="font-weight:700">อนุมัติอีกครั้ง</button>' : ''}${q.status === 'confirmed' ? '' : '<button class="link red small" data-act="qBookUndo">ยกเลิกการอนุมัติ</button>'}</div>` : ''}
    </div>`;
  }
  Object.assign(App.ACT, {
    qBookOk() {
      const q = cur(), me = App.me(); if (me.role !== 'admin') return;
      App.confirm('อนุมัติใบเสนอราคา ' + q.id + ' · ' + q.client + '?', () => {
        q.bookOk = { by: me.id, byName: me.name, at: U.nowTH(), net: Math.round(App.calc(q).net * 100) / 100 }; delete q.okBack;
        App.touch(q, 'อนุมัติใบเสนอราคา');
        // approved before the customer confirms → hold it (จองชั่วคราว), unless its rooms overlap another booking without approval
        let held = false;
        if (q.status === 'draft' || q.status === 'pending') {
          if (App.overlapOk(q)) { q.status = 'tentative'; if (!q.holdUntil) q.holdUntil = U.addDays(U.today(), 10); App.touch(q, 'เปลี่ยนสถานะเป็น ' + D.STATUS.tentative); held = true; }
          else App.toast('ห้องประชุมทับเวลากับการจองอื่น — ยังไม่เข้าขั้นรอยืนยันการจอง');
        }
        App.render(); if (held || q.status !== 'draft' && q.status !== 'pending') App.toast(held ? 'อนุมัติแล้ว · รอยืนยันการจอง (กันห้องไว้ให้)' : 'อนุมัติใบเสนอราคาแล้ว');
      }, 'อนุมัติใบเสนอราคา');
    },
    qBookUndo() {
      const q = cur(); if (App.me().role !== 'admin') return;
      App.confirm('ยกเลิกการอนุมัติใบเสนอราคา ' + q.id + '?', () => { delete q.bookOk; delete q.custOk; if (q.status === 'tentative') { q.status = 'pending'; q.holdUntil = ''; } App.touch(q, 'ยกเลิกการอนุมัติใบเสนอราคา'); App.render(); }, 'ยกเลิกการอนุมัติ');
    }
  });
  /* ---------- meeting rooms booked over each other ---------- */
  function overlapCard(q) {
    const list = App.meetConflicts(q); if (!list.length) return '';
    const ok = App.overlapOk(q), admin = App.me().role === 'admin', rn = id => { const r = D.MEETING_ROOMS.find(x => x.id === id); return r ? r.th || r.name : id; };
    return `<section class="card pad" id="qOverlap" style="border:1.5px solid ${ok ? 'var(--teal)' : 'var(--red)'}">
      <h3 style="margin-bottom:8px">${ok ? '✓ อนุมัติให้จองทับเวลาแล้ว' : '⚠ ห้องประชุมทับเวลากับการจองอื่น'}</h3>
      ${list.map(c => `<div class="small" style="padding:6px 0;border-top:1px solid var(--line)"><b>${H(rn(c.room))}</b> · ${U.fmtD(c.date, { year: false })}<br>ใบนี้ ${H(c.mine)} ทับกับ <a href="#/quote/${encodeURIComponent(c.other.id)}">${H(c.other.id)}</a> ${H(c.other.client)} ${H(c.theirs)} <span class="xs muted">(${H(D.STATUS[c.other.status])})</span></div>`).join('')}
      ${ok ? `<div class="xs muted" style="margin-top:8px">โดย ${H(q.overlapOk.byName)} · ${H((q.overlapOk.at || '').slice(0, 16).replace('T', ' '))}</div>${admin ? '<button class="link red small" data-act="qOverlapUndo" style="margin-top:6px">ยกเลิกการอนุมัติ</button>' : ''}`
        : admin ? `<button class="btn teal sm" style="width:100%;margin-top:10px" data-act="qOverlapOk">อนุมัติให้จองทับเวลา</button>`
        : q.overlapReq ? `<div class="note" style="margin-top:10px">ส่งขออนุมัติแล้ว · รอผู้ดูแลระบบ (${H(q.overlapReq.byName)})</div>`
        : `<div class="xs muted" style="margin-top:8px">เข้าขั้นรอยืนยันการจอง / อนุมัติจัดงานได้เมื่อผู้ดูแลระบบอนุมัติ</div><button class="btn ghost sm" style="width:100%;margin-top:8px" data-act="qOverlapReq">ขออนุมัติจากผู้ดูแลระบบ</button>`}
    </section>`;
  }
  Object.assign(App.ACT, {
    qOverlapReq() { const q = cur(), me = App.me(); q.overlapReq = { by: me.id, byName: me.name, at: U.nowTH() }; App.touch(q, 'ขออนุมัติจองห้องประชุมทับเวลา'); App.render(); App.toast('ส่งขออนุมัติแล้ว'); },
    qOverlapOk() {
      const q = cur(), me = App.me(); if (me.role !== 'admin') return;
      App.confirm('อนุมัติให้ ' + q.id + ' จองห้องประชุมทับเวลากับการจองอื่น?', () => {
        q.overlapOk = { key: App.overlapKey(App.meetConflicts(q)), by: me.id, byName: me.name, at: U.nowTH() }; delete q.overlapReq;
        App.touch(q, 'อนุมัติจองห้องประชุมทับเวลา'); App.render(); App.toast('อนุมัติแล้ว');
      }, 'อนุมัติ');
    },
    qOverlapUndo() { const q = cur(); if (App.me().role !== 'admin') return; delete q.overlapOk; App.touch(q, 'ยกเลิกการอนุมัติจองทับเวลา'); App.render(); }
  });
})(window);
