/* Luck Swan Sales — ใบสรุปรายละเอียดสำหรับฝ่ายขาย (function income summary).
 * Admins, sales managers and sales staff only. Figures come from the quote at prices that already include
 * the discount, service charge and VAT, so the rows add up to the quote's net total; numbers can be edited,
 * and OV, tax invoices and notes are typed in. Kept on the function sheet (b.ss), outside the approval flow. */
(function (g) {
  'use strict';
  const { U, App, Store } = g, D = g.DATA, H = U.esc;

  const ROLES = ['admin', 'manager', 'sales'];
  // the sales side (App.salesRole): sales roles, and anyone given "สร้างและส่งใบเสนอราคา"
  const allowed = () => { const me = App.me(); return !!me && (ROLES.includes(me.role) || App.salesRole(me)); };
  App.canSalesSum = allowed;
  const curB = () => Store.db.beos.find(b => b.id === App.state.params[0]);
  const num = v => Number(String(v == null ? '' : v).replace(/,/g, '')) || 0;
  const money = v => U.n(Math.round(num(v) * 100) / 100, Math.round(num(v)) === num(v) ? 0 : 2);

  // sections of the paper form: [section, category, Thai, English, column headings]
  const SEC = {
    food: { name: 'ค่าอาหาร', cols: ['ราคาต่อมื้อ', 'จำนวนมื้อ', 'จำนวนคน'], cats: [['breakfast', 'เช้า', 'Breakfast'], ['lunch', 'กลางวัน', 'Lunch'], ['dinner', 'เย็น', 'Dinner']] },
    snack: { name: 'ค่าอาหารว่าง', cols: ['ราคาต่อมื้อ', 'จำนวนมื้อ', 'จำนวนคน'], cats: [['coffee', 'อาหารว่าง', 'Coffee Break'], ['comp', 'อภินันทนาการ', 'Complimentary'], ['other', 'อื่นๆ', 'Other']] },
    room: { name: 'ค่าห้องพัก', cols: ['ราคาต่อห้อง', 'จำนวนห้อง', 'จำนวนคืน'], cats: [['room', 'ห้องพัก', 'Room Charge'], ['extrabed', 'เตียงเสริม', 'Extra Bed'], ['comp', 'อภินันทนาการ', 'Complimentary'], ['other', 'อื่นๆ', 'Other']] },
    other: { name: 'รายรับอื่นๆ', cols: ['ราคา', 'จำนวน', 'ครั้ง/วัน'], cats: [['other', 'อื่นๆ', 'Other']] }
  };
  const total = r => Math.round(num(r.price) * num(r.a) * (r.b === '' || r.b == null ? 1 : num(r.b)) * 100) / 100;
  // a section's total (owner, 8 Dec 2026: each section of the summary shows its own total); complimentary rows not counted
  const secSum = (d, k) => d.rows.filter(r => r.sec === k && counted(r)).reduce((x, r) => x + total(r), 0);
  // อภินันทนาการ (complimentary) rows are shown for reference only and never added to the totals
  const counted = r => r.cat !== 'comp';
  const ncNote = '<div class="ssf-ncl">ไม่นำมาคิดรวม</div>';
  const totalCell = r => counted(r) ? money(total(r)) : `<span class="ssf-nc">${money(total(r))}</span>${ncNote}`;

  /* ---------- rows from the quote (prices including discount, service charge and VAT) ---------- */
  function autoRows(q) {
    if (q && q._parts) return q._parts.flatMap(autoRows); // joined quotations: each with its own discount
    const c = App.calc(q), f = c.sub ? c.net / c.sub : 1, rows = [];
    const inc = v => num(v) * f; // kept unrounded so the rows add up to the quote's net total
    for (const i of q.items || []) {
      const food = i.sec === 'food' ? D.FOOD.find(x => x.id === i.ref) : null, s = (i.sched || [])[0], t = s ? s.start : '';
      const nm = (i.name + ' ' + (i.desc || '')).toLowerCase();
      let sec = 'other', cat = 'other';
      if (i.sec === 'food') {
        if (i.free) { sec = 'snack'; cat = 'comp'; }
        else if ((food && food.cat === 'coffee') || /coffee|เบรก|อาหารว่าง/.test(nm)) { sec = 'snack'; cat = 'coffee'; }
        else { sec = 'food'; cat = /เช้า|breakfast/.test(nm) || (t && t < '10:30') ? 'breakfast' : /เย็น|dinner|gala|ขันโตก|wedding|โต๊ะจีน|party/.test(nm) || (food && /gala|wedding|cocktail/.test(food.cat)) || (t && t >= '16:00') ? 'dinner' : 'lunch'; }
      } else if (i.sec === 'room') { sec = 'room'; cat = i.free ? 'comp' : /เตียงเสริม|extra bed/.test(nm) ? 'extrabed' : 'room'; }
      const two = i.q2 != null && i.q2 !== '';
      // food: price × meals × people; rooms: price × rooms × nights; other: price × qty × days
      const row = i.sec === 'food' ? { price: inc(i.price), a: two ? i.q2 : 1, b: i.q1 } : { price: inc(i.price), a: i.q1, b: two ? i.q2 : '' };
      rows.push(Object.assign({ sec, cat, label: i.name + (i.free ? ' (ฟรี)' : ''), src: i.sec === 'meet' && D.MEETING_ROOMS.some(m => m.id === i.ref) ? 'meet' : i.sec === 'meet' ? 'svc' : i.sec || 'other' }, row, i.free ? { price: 0 } : {}));
    }
    return rows;
  }
  function data(b, q) {
    const s = b.ss || {}, auto = autoRows(q);
    const rows = Array.isArray(s.rows) ? s.rows : auto;
    const sum = rows.filter(counted).reduce((a, r) => a + total(r), 0), ov = num(s.ov);
    const owner = Store.db.users.find(u => u.id === q.owner);
    return { s, rows, custom: Array.isArray(s.rows), sum, ov, received: sum + ov, no: (App.fnNo && App.fnNo(b)) || b.id, sales: String(s.salesName || '').trim() || (owner ? owner.name : '-'), salesAuto: owner ? owner.name : '', inv: s.inv || [], invSum: (s.inv || []).reduce((a, x) => a + num(x.amt), 0) };
  }

  /* ---------- the paper form (A4 portrait) ---------- */
  function paper(d, q) {
    const sec = k => { const S = SEC[k]; return `<table class="ssf-t"><thead><tr><th class="l">${S.name}</th>${S.cols.map(c => `<th>${c}</th>`).join('')}<th>รวม</th></tr></thead><tbody>
      ${S.cats.map(([cat, th, en]) => { const rs = d.rows.filter(r => r.sec === k && r.cat === cat);
        return `<tr class="ssf-cat"><td class="l" rowspan="${Math.max(1, rs.length)}"><b>${th}</b><br><small>(${en})</small></td>${rs.length ? row1(rs[0]) : '<td></td><td></td><td></td><td></td>'}</tr>${rs.slice(1).map(r => `<tr>${row1(r)}</tr>`).join('')}`; }).join('')}
      <tr class="ssf-tot"><td class="l"><b>รวม${S.name}</b></td><td></td><td></td><td></td><td class="r">${money(secSum(d, k))}</td></tr>
      ${k === 'other' ? `<tr><td class="l"><b>OV</b></td><td colspan="2" class="r">${d.ov ? money(d.ov) + ' บาท' : 'บาท'}</td><td class="r">${H(d.s.ovPct || '')} %</td><td></td></tr>` : ''}
      </tbody></table>`; };
    const row1 = r => `<td class="r"><div class="ssf-lbl">${H(r.label || '')}</div>${r.price === '' ? '' : money(r.price)}</td><td class="r">${H(String(r.a == null ? '' : r.a))}</td><td class="r">${H(String(r.b == null ? '' : r.b))}</td><td class="r b">${totalCell(r)}</td>`;
    return `<div class="ssf-paper" id="ssPaper">
  <h2>ใบสรุปรายละเอียดงานฟังก์ชั่น</h2>
  <div class="ssf-kv"><b>ฟังก์ชั่น เลขที่ :</b> <span>${H(d.no)}</span></div>
  <div class="ssf-kv"><b>พนักงานขาย :</b> <span>${H(d.sales)}</span></div>
  <div class="ssf-kv"><b>ยอดรวมรายรับจากฟังก์ชั่น :</b> <span>${money(d.received)}</span> <b>บาท</b></div>
  <div class="ssf-sub">${H(q.client || '')} · ${H(q.title || '')} · ${U.fmtRange(q.start, q.end)} · ${H(q.id)}</div>
  <h3>รายละเอียดการรับเงิน</h3>
  ${['food', 'snack', 'room', 'other'].map(sec).join('')}
  <div class="ssf-sum"><b>รวมจำนวนเงินที่รับเงิน</b> <span>${money(d.received)}</span> <b>บาท</b></div>
  <h3>รายละเอียดใบกำกับภาษี</h3>
  ${(d.inv.length ? d.inv : [{}, {}, {}, {}]).map(x => `<div class="ssf-inv"><span>เล่มที่/เลขที่</span><span class="dot">${H(x.no || '')}</span><span>จำนวนเงินรวม</span><span class="dot r">${x.amt ? money(x.amt) : ''}</span><span>บาท</span></div>`).join('')}
  <div class="ssf-sum"><b>รวมยอดออกใบกำกับภาษี</b> <span>${d.invSum ? money(d.invSum) : ''}</span> <b>บาท</b></div>
  <h3>หมายเหตุอื่นๆ :</h3><div class="ssf-note">${H(d.s.note || '').replace(/\n/g, '<br>') || '<br><br>'}</div>
</div>`;
  }

  /* ---------- รายงานการสรุปรายรับการประชุม / จัดเลี้ยง (owner, 11 Dec 2026; laid out like the shop's commission sheet) ----------
   * One row per function sheet of the month (by the event's first day) at this hotel. Columns 1–5, 8 and 9–11 come from each
   * function's sales summary; ห้องอาหาร, Bev., เงินคืน, card/bank fees, withholding tax and the note are typed in (b.ss.rep).
   * รวมรับทั้งสิ้น = 1–11; คงเหลือ = รวมรับทั้งสิ้น − (9–14); ค่าคอม = คงเหลือ × the manager's % (default 1%). */
  const RCOL = [['room', 'Room'], ['bf', 'Breakfast'], ['cb', 'Coffee Break'], ['lu', 'Lunch'], ['dn', 'Dinner'], ['rest', 'ห้องอาหาร'], ['bev', 'Bev.'], ['sem', 'Seminar room'],
    ['ov', 'OV'], ['comp', 'Comp./Barter/Ent.'], ['oth', 'รายได้อื่น'], ['disc', 'ส่วนลด'], ['fee', 'ค่าธรรมเนียมรูดบัตร/ธนาคาร'], ['wht', 'หัก ณ ที่จ่าย']];
  const MAN = ['rest', 'bev', 'disc', 'fee', 'wht'];
  const MONTHS = ['มกราคม', 'กุมภาพันธ์', 'มีนาคม', 'เมษายน', 'พฤษภาคม', 'มิถุนายน', 'กรกฎาคม', 'สิงหาคม', 'กันยายน', 'ตุลาคม', 'พฤศจิกายน', 'ธันวาคม'];
  const lc = s => String(s || '').toLowerCase();
  // a meeting-room line: marked when it came from the quote; older rows (and rows typed in) are known by their name
  const isSem = r => r.src ? r.src === 'meet' : /ห้องประชุม|meeting|seminar/i.test(r.label || '') || D.MEETING_ROOMS.some(m => [m.name, m.th].some(n => n && lc(r.label).includes(lc(n))));
  const colOf = r => !counted(r) ? 'comp' : r.sec === 'room' ? 'room' : r.sec === 'food' ? ({ breakfast: 'bf', dinner: 'dn' }[r.cat] || 'lu') : r.sec === 'snack' ? (r.cat === 'coffee' ? 'cb' : 'oth') : isSem(r) ? 'sem' : 'oth';
  const CODE = { room: 'Room', bf: 'ABF', lu: 'L', dn: 'D/N', cb: 'C/B' };
  const lineTxt = r => { const c = colOf(r), nm = CODE[c] || String(r.label || '').slice(0, 34); return `${nm} ${money(r.price)}*${H(String(r.a == null || r.a === '' ? 1 : r.a))}*${H(String(r.b == null || r.b === '' ? 1 : r.b))}`; };
  const pctKey = 'lsSales.commPct';
  const getPct = () => { let v = null; try { v = localStorage.getItem(pctKey); } catch (e) { /* ignore */ } return v == null || v === '' ? 1 : num(v); };
  const BE = s => { const [y, m, d] = String(s || '').split('-'); return y ? `${Number(d)}/${Number(m)}/${Number(y) + 543}` : ''; };
  const dateTxt = q => { if (!q.end || q.end === q.start) return BE(q.start); const [y1, m1, d1] = q.start.split('-'), [y2, m2, d2] = q.end.split('-'); return y1 === y2 && m1 === m2 ? `${Number(d1)}-${Number(d2)}/${Number(m1)}/${Number(y1) + 543}` : BE(q.start) + '-' + BE(q.end); };
  function repRows(ui) {
    const out = [];
    for (const b of App.siteBeos()) {
      const q = App.beoQuote(b); if (!q || q.status === 'cancelled' || !q.start || q.start.slice(0, 7) !== ui.mon) continue;
      if (ui.who && q.owner !== ui.who) continue;
      const d = data(b, q), v = {}, m = d.s.rep || {};
      RCOL.forEach(([k]) => { v[k] = 0; });
      d.rows.forEach(r => { v[colOf(r)] += total(r); });
      v.ov = d.ov; MAN.forEach(k => { v[k] = num(m[k]); });
      v.inc = RCOL.slice(0, 11).reduce((a, [k]) => a + v[k], 0);
      out.push({ b, q, d, v, note: m.note || '', lines: d.rows.filter(r => total(r) || num(r.price)).map(lineTxt) });
    }
    return out.sort((a, b) => a.q.start.localeCompare(b.q.start) || String(a.d.no).localeCompare(String(b.d.no)));
  }
  function repSums(rows, pct) {
    const t = {}; RCOL.forEach(([k]) => { t[k] = rows.reduce((a, x) => a + x.v[k], 0); }); t.inc = rows.reduce((a, x) => a + x.v.inc, 0);
    const ded = RCOL.slice(8).reduce((a, [k]) => a + t[k], 0), left = t.inc - ded;
    return { t, ded, left, comm: Math.round(left * pct) / 100 };
  }
  function repPaper(rows, ui, curId, hotel) {
    const pct = getPct(), s = repSums(rows, pct), [y, mo] = ui.mon.split('-'), who = ui.who && Store.db.users.find(u => u.id === ui.who);
    const cell = v => v ? money(v) : '';
    return `<div class="ssr-paper" id="ssPaper">
  <h2>รายงานการสรุปรายรับการประชุม / จัดเลี้ยง ${H(hotel)}</h2>
  <div class="ssr-sub">Commission เดือน ${MONTHS[Number(mo) - 1]} ${Number(y) + 543}${who ? ' · พนักงานขาย ' + H(who.name) : ''}</div>
  <table class="ssr-t"><thead>
    <tr><th rowspan="2">วันเดือนปี-<br>ที่จัดงาน</th><th rowspan="2">F/C No.</th><th rowspan="2" class="l">ชื่องาน / หน่วยงาน</th><th colspan="8">รายรับ</th>
      <th rowspan="2">OV</th><th rowspan="2">Comp./<br>Barter/Ent.</th><th rowspan="2">รายได้อื่น</th><th>ส่วนลด</th><th rowspan="2">ค่าธรรมเนียม<br>รูดบัตร/ธนาคาร</th><th rowspan="2">หัก ณ<br>ที่จ่าย</th><th>รวมรับทั้งสิ้น</th><th rowspan="2">หมายเหตุ</th></tr>
    <tr>${RCOL.slice(0, 8).map(([, n]) => `<th>${n}</th>`).join('')}<th>เงินคืน</th><th>1-11</th></tr>
    <tr class="ssr-no"><th></th><th></th><th></th>${Array.from({ length: 15 }, (_, i) => `<th>${i + 1}</th>`).join('')}<th></th></tr></thead><tbody>
    ${rows.map(x => `<tr class="${x.b.id === curId ? 'on' : ''}"><td class="c">${dateTxt(x.q)}</td><td class="c">${H(x.d.no)}</td>
      <td class="l"><b>${H(x.q.client || x.q.title || '')}</b>${x.q.title && x.q.title !== x.q.client ? `<div class="ssr-ln">${H(x.q.title)}</div>` : ''}${x.lines.map(l => `<div class="ssr-ln">${l}</div>`).join('')}</td>
      ${RCOL.map(([k]) => `<td class="r">${cell(x.v[k])}</td>`).join('')}
      <td class="r b">${cell(x.v.inc)}</td><td class="l">${H(x.note)}</td></tr>`).join('') || `<tr><td colspan="19" class="c" style="padding:18px">ยังไม่มีงานฟังก์ชันในเดือนนี้</td></tr>`}
    <tr class="ssr-tot"><td colspan="3" class="c">Total (${rows.length} งาน)</td>${RCOL.map(([k]) => `<td class="r">${money(s.t[k])}</td>`).join('')}<td class="r">${money(s.t.inc)}</td><td></td></tr>
  </tbody></table>
  <div class="ssr-foot">
    <div class="ssr-how">
      <div>* นำข้อมูลจาก 'ใบสรุปรายละเอียดงานฟังก์ชั่น' กรอกลงในตาราง</div><div>* ตรวจสอบโดยเปรียบเทียบกับ Folio</div>
      <div class="ssr-eq"><span>รายรับทั้งสิ้น (1-11)<b>${money(s.t.inc)}</b></span><i>−</i><span>จำนวนที่ถูกหักออก (9-14)<b>${money(s.ded)}</b></span><i>=</i><span>ยอดคงเหลือ<b>${money(s.left)}</b></span></div>
      <div>* % ค่าคอมที่จะได้รับ ขึ้นอยู่กับผู้จัดการ · นำยอดคงเหลือมาคูณกับ % ที่ได้รับค่าคอม</div>
      <div class="ssr-eq"><span>ยอดคงเหลือ<b>${money(s.left)}</b></span><i>×</i><span>ค่าคอม<b>${U.n(pct, pct % 1 ? 2 : 0)}%</b></span><i>=</i><span>ค่าคอมที่ได้รับ<b>${money(s.comm)}</b></span></div>
    </div>
    <table class="ssr-ded"><tbody>
      ${[13, 12, 11, 10, 9, 8].map(i => `<tr><td class="c">${i + 1}</td><td>${i === 11 ? 'เงินคืน' : RCOL[i][1]}</td><td class="r">${money(s.t[RCOL[i][0]])}</td></tr>`).join('')}
      <tr class="ssr-tot"><td></td><td>รวมหัก (9-14)</td><td class="r">${money(s.ded)}</td></tr>
      <tr><td></td><td>รวมรับทั้งสิ้น (1-11)</td><td class="r">${money(s.t.inc)}</td></tr>
      <tr class="ssr-tot"><td></td><td>คงเหลือ</td><td class="r">${money(s.left)}</td></tr>
      <tr class="ssr-big"><td></td><td>ค่าคอม ${U.n(pct, pct % 1 ? 2 : 0)}%</td><td class="r">${money(s.comm)}</td></tr>
    </tbody></table>
  </div>
</div>`;
  }
  function repView(ui, b, q) {
    const rows = repRows(ui), hotel = App.prop(App.siteOfQ(q)).th;
    const owners = [...new Set(App.siteBeos().map(x => (App.beoQuote(x) || {}).owner).filter(Boolean))].map(id => Store.db.users.find(u => u.id === id)).filter(Boolean);
    const bar = `<div class="ssr-bar no-print"><label class="f" for="ssrMon">เดือนที่จัดงาน</label><input class="input sm" type="month" id="ssrMon" value="${H(ui.mon)}" data-change="ssrSet" data-k="mon">
      <label class="f" for="ssrWho">พนักงานขาย</label><select class="input sm" id="ssrWho" data-change="ssrSet" data-k="who"><option value="">ทุกคน</option>${owners.map(u => `<option value="${H(u.id)}" ${u.id === ui.who ? 'selected' : ''}>${H(u.name)}</option>`).join('')}</select>
      <label class="f" for="ssrPct">ค่าคอม (%)</label><input class="input sm r" id="ssrPct" style="width:80px" inputmode="decimal" value="${H(String(getPct()))}" data-change="ssrSet" data-k="pct"></div>`;
    if (ui.tab === 'preview') return bar + `<div class="ssf-wrap">${repPaper(rows, ui, b.id, hotel)}</div>`;
    const inp = (x, k, w) => `<input class="input sm r" style="width:${w || 96}px" inputmode="decimal" value="${H(String((x.d.s.rep || {})[k] || ''))}" data-change="ssrRep" data-id="${H(x.b.id)}" data-k="${k}" aria-label="${k}">`;
    return bar + `<div class="note" style="margin-bottom:14px">ตัวเลขช่อง 1–5, 8 และ 9–11 ดึงจากใบสรุปของแต่ละงาน (แก้ได้ที่ใบสรุปของงานนั้น) · ช่องด้านล่างนี้กรอกเพิ่มเอง</div>
      <section class="card" style="overflow:hidden"><div style="overflow-x:auto"><table class="tbl ssr-ed"><thead><tr><th>วันที่</th><th>F/C No.</th><th>ชื่องาน / หน่วยงาน</th><th class="r">รวมจากใบสรุป</th><th class="r">6 ห้องอาหาร</th><th class="r">7 Bev.</th><th class="r">12 ส่วนลด / เงินคืน</th><th class="r">13 ค่าธรรมเนียมรูดบัตร/ธนาคาร</th><th class="r">14 หัก ณ ที่จ่าย</th><th>หมายเหตุ / Folio</th></tr></thead><tbody>
      ${rows.map(x => `<tr class="${x.b.id === b.id ? 'ssr-cur' : ''}"><td class="nw">${dateTxt(x.q)}</td><td class="nw"><a class="link" href="#/ss/${encodeURIComponent(x.b.id)}">${H(x.d.no)}</a></td><td>${H(x.q.client || x.q.title || '')}</td>
        <td class="r num">${money(x.v.inc - x.v.rest - x.v.bev)}</td><td>${inp(x, 'rest')}</td><td>${inp(x, 'bev')}</td><td>${inp(x, 'disc')}</td><td>${inp(x, 'fee')}</td><td>${inp(x, 'wht')}</td>
        <td><input class="input sm" style="min-width:140px" value="${H(x.note)}" data-change="ssrRep" data-id="${H(x.b.id)}" data-k="note" aria-label="หมายเหตุ"></td></tr>`).join('') || '<tr><td colspan="10" class="muted" style="text-align:center;padding:18px">ยังไม่มีงานฟังก์ชันในเดือนนี้</td></tr>'}
      </tbody></table></div></section>`;
  }

  /* ---------- the page ---------- */
  App.V.ss = {
    title: 'ใบสรุปสำหรับฝ่ายขาย', nav: 'beo',
    render() {
      if (!allowed()) return '<div class="card pad" style="max-width:520px;margin:40px auto;text-align:center"><h2>เฉพาะฝ่ายขาย</h2><p class="muted">ใบสรุปสำหรับฝ่ายขายเปิดได้เฉพาะผู้ดูแลระบบ ผู้จัดการฝ่ายขาย และพนักงานขาย</p><a class="btn ghost" href="#/beo">กลับ</a></div>';
      const b = curB(), q = b && App.beoQuote(b);
      if (!b || !q) return '<div class="empty">ไม่พบใบฟังก์ชัน — <a href="#/beo">กลับ</a></div>';
      const d = data(b, q), ui = App.state.ui.ss || (App.state.ui.ss = { tab: 'preview' });
      if (!ui.br) ui.br = 'sum'; if (!ui.mon) ui.mon = (q.start || U.today()).slice(0, 7);
      const head = `<div class="page-hd no-print"><div><div class="small"><a class="link" href="#/beo/${encodeURIComponent(b.id)}">← ใบฟังก์ชัน ${H(b.id)}</a></div><h1>ใบสรุปสำหรับฝ่ายขาย</h1>
        <div class="small muted">${H(q.title)} · ${H(q.client)} · ฟังก์ชั่น ${H(d.no)} · รายรับ ฿${money(d.received)}</div>
        <div class="ss-br" role="tablist"><button class="${ui.br === 'sum' ? 'on' : ''}" data-act="ssBr" data-v="sum" role="tab">ใบสรุปรายละเอียดงานฟังก์ชั่น</button><button class="${ui.br === 'rep' ? 'on' : ''}" data-act="ssBr" data-v="rep" role="tab">รายงานการสรุปรายรับการประชุม</button></div></div>
        <div class="row wrap"><div class="seg white"><button class="${ui.tab === 'preview' ? 'on' : ''}" data-act="ssTab" data-v="preview">ตัวอย่างพิมพ์</button><button class="${ui.tab === 'form' ? 'on' : ''}" data-act="ssTab" data-v="form">แก้ไขข้อมูล</button></div>
        <button class="btn red" data-act="ssPrint">พิมพ์ / PDF</button></div></div>`;
      if (ui.br === 'rep') return head + repView(ui, b, q);
      if (ui.tab === 'preview') return head + `<div class="ssf-wrap">${paper(d, q)}</div>`;
      const c = App.calc(q);
      const rowEd = (r, i) => `<tr><td><input class="input" value="${H(r.label || '')}" data-change="ssRow" data-i="${i}" data-k="label" aria-label="รายการ"></td>
        <td><input class="input r" inputmode="decimal" value="${r.price === '' ? '' : Math.round(num(r.price) * 100) / 100}" data-change="ssRow" data-i="${i}" data-k="price" aria-label="ราคา"></td>
        <td><input class="input r" inputmode="decimal" value="${H(String(r.a == null ? '' : r.a))}" data-change="ssRow" data-i="${i}" data-k="a" aria-label="จำนวน"></td>
        <td><input class="input r" inputmode="decimal" value="${H(String(r.b == null ? '' : r.b))}" data-change="ssRow" data-i="${i}" data-k="b" aria-label="จำนวน"></td>
        <td class="r b num">${totalCell(r)}</td><td><button class="icon-btn us-edit emp-del" data-act="ssDel" data-i="${i}" aria-label="ลบแถว">×</button></td></tr>`;
      const secEd = k => { const S = SEC[k]; return `<section class="card" style="overflow:hidden;margin-bottom:14px"><div class="card-hd between"><h2>${S.name}</h2><span class="small">รวม <b class="num">฿${money(secSum(d, k))}</b></span></div><div style="overflow-x:auto"><table class="tbl ss-ed">
        <thead><tr><th>รายการ</th><th class="r">${S.cols[0]}</th><th class="r">${S.cols[1]}</th><th class="r">${S.cols[2]}</th><th class="r">รวม</th><th></th></tr></thead><tbody>
        ${S.cats.map(([cat, th, en]) => `<tr class="ss-cat"><td colspan="6"><b>${th}</b> <span class="xs muted">${en}</span> <button class="link xs" data-act="ssAdd" data-s="${k}" data-c="${cat}">+ เพิ่มแถว</button></td></tr>` +
          d.rows.map((r, i) => r.sec === k && r.cat === cat ? rowEd(r, i) : '').join('')).join('')}
        </tbody></table></div></section>`; };
      return head + `<div class="note" style="margin-bottom:14px">ตัวเลขดึงจากใบเสนอราคา ${H(q.id)} โดยใช้ราคาที่รวมส่วนลด ค่าบริการ 10% และ VAT 7% แล้ว (ยอดรวมจากระบบ ฿${money(c.net)}) — แก้ตัวเลข/เพิ่มแถวได้ ${d.custom ? '· <button class="link" data-act="ssReset">ใช้ตัวเลขจากระบบ</button>' : ''}</div>
        <div class="ss-grid"><div>${['food', 'snack', 'room', 'other'].map(secEd).join('')}</div>
        <div><section class="card pad" style="margin-bottom:14px"><h2>พนักงานขาย</h2>
          <div class="row" style="gap:6px"><input class="input" id="ssSales" value="${H(d.s.salesName || '')}" placeholder="${H(d.salesAuto || 'ชื่อพนักงานขาย')}" data-change="ssSet" data-k="salesName" aria-label="พนักงานขาย">${d.s.salesName ? '<button class="btn ghost sm" data-act="ssSalesRv" title="ใช้ชื่อจากระบบ">↺</button>' : ''}</div>
          <div class="xs muted" style="margin-top:6px">ชื่อที่แสดงบนใบสรุป — เว้นว่าง = ใช้ชื่อเจ้าของใบเสนอราคา${d.salesAuto ? ' (' + H(d.salesAuto) + ')' : ''} · รายงานค่าคอมยังนับตามเจ้าของใบเสนอราคา</div></section>
        <section class="card pad" style="margin-bottom:14px"><h2>OV</h2>
          <div class="grid g2"><div><label class="f" for="ssOv">จำนวนเงิน (บาท)</label><input class="input" id="ssOv" inputmode="decimal" value="${H(d.s.ov || '')}" data-change="ssSet" data-k="ov"></div>
          <div><label class="f" for="ssOvPct">%</label><input class="input" id="ssOvPct" inputmode="decimal" value="${H(d.s.ovPct || '')}" data-change="ssSet" data-k="ovPct"></div></div>
          <div class="xs muted" style="margin-top:6px">ตอนนี้ OV รวมเข้าในยอดรับเงิน</div></section>
        <section class="card pad" style="margin-bottom:14px"><div class="between"><h2>รวมจำนวนเงินที่รับเงิน</h2><b class="num" style="font:700 20px var(--fh)">฿${money(d.received)}</b></div>
          <div class="small muted">รายการ ฿${money(d.sum)}${d.ov ? ' + OV ฿' + money(d.ov) : ''}</div></section>
        <section class="card pad" style="margin-bottom:14px"><div class="between"><h2>ใบกำกับภาษี</h2><button class="link" data-act="ssInvAdd">+ เพิ่ม</button></div>
          ${d.inv.map((x, i) => `<div class="row" style="gap:6px;margin-top:8px"><input class="input" placeholder="เล่มที่/เลขที่" value="${H(x.no || '')}" data-change="ssInv" data-i="${i}" data-k="no" aria-label="เล่มที่/เลขที่"><input class="input r" style="max-width:140px" inputmode="decimal" placeholder="จำนวนเงิน" value="${H(x.amt || '')}" data-change="ssInv" data-i="${i}" data-k="amt" aria-label="จำนวนเงินรวม"><button class="icon-btn us-edit emp-del" data-act="ssInvDel" data-i="${i}" aria-label="ลบ">×</button></div>`).join('') || '<div class="small muted" style="margin-top:6px">ยังไม่มีใบกำกับภาษี</div>'}
          <div class="between small" style="margin-top:10px"><span class="muted">รวมยอดออกใบกำกับภาษี</span><b>฿${money(d.invSum)}</b></div>
          ${d.inv.length && Math.round(d.invSum) !== Math.round(d.received) ? `<div class="xs red" style="margin-top:4px">ต่างจากยอดรับเงิน ฿${money(d.received - d.invSum)}</div>` : ''}</section>
        <section class="card pad"><h2>หมายเหตุอื่นๆ</h2><textarea class="input" rows="4" style="height:auto;padding-top:10px" data-change="ssSet" data-k="note" aria-label="หมายเหตุอื่นๆ">${H(d.s.note || '')}</textarea></section></div></div>`;
    }
  };

  function setSs(fn) {
    const b = curB(); if (!b || !allowed()) return;
    const q = App.beoQuote(b);
    b.ss = Object.assign({}, b.ss); fn(b.ss, () => (b.ss.rows = Array.isArray(b.ss.rows) ? b.ss.rows.map(r => Object.assign({}, r)) : autoRows(q)));
    Store.save(); App.render();
  }
  const clean = (k, v) => k === 'label' ? String(v).slice(0, 120) : k === 'salesName' ? String(v).replace(/\s+/g, ' ').trim().slice(0, 80) : String(v).replace(/[^\d.,-]/g, '').slice(0, 14);
  Object.assign(App.ACT, {
    ssSalesRv() { setSs(s => { delete s.salesName; }); },
    ssTab(el) { App.state.ui.ss.tab = el.dataset.v; App.render(); },
    ssBr(el) { App.state.ui.ss.br = el.dataset.v; App.render(); },
    ssPrint() { const ui = App.state.ui.ss || (App.state.ui.ss = {}); if (ui.tab !== 'preview') { ui.tab = 'preview'; App.render(); } setTimeout(() => window.print(), 50); },
    ssReset() { App.confirm('ใช้ตัวเลขจากใบเสนอราคาแทนตัวเลขที่แก้ไว้?', () => setSs(s => { delete s.rows; }), 'ใช้ค่าจากระบบ'); },
    ssAdd(el) { setSs((s, rows) => { rows().push({ sec: el.dataset.s, cat: el.dataset.c, label: '', price: '', a: 1, b: el.dataset.s === 'other' ? '' : 1 }); }); },
    ssDel(el) { setSs((s, rows) => { rows().splice(Number(el.dataset.i), 1); }); },
    ssInvAdd() { setSs(s => { s.inv = (s.inv || []).concat({ no: '', amt: '' }); }); },
    ssInvDel(el) { setSs(s => { s.inv = (s.inv || []).filter((x, i) => i !== Number(el.dataset.i)); }); }
  });
  Object.assign(App.CHG, {
    ssrSet(el) {
      const ui = App.state.ui.ss, k = el.dataset.k;
      if (k === 'pct') { const v = String(el.value).replace(/[^\d.]/g, '').slice(0, 6); try { localStorage.setItem(pctKey, v); } catch (e) { /* ignore */ } }
      else if (k === 'mon') { if (/^\d{4}-\d{2}$/.test(el.value)) ui.mon = el.value; }
      else ui.who = el.value;
      App.render();
    },
    ssrRep(el) {
      const b = Store.db.beos.find(x => x.id === el.dataset.id); if (!b || !allowed()) return;
      const k = el.dataset.k; b.ss = Object.assign({}, b.ss); b.ss.rep = Object.assign({}, b.ss.rep, { [k]: k === 'note' ? el.value.slice(0, 200) : clean(k, el.value) });
      Store.save(); App.render();
    },
    ssRow(el) { setSs((s, rows) => { const r = rows()[Number(el.dataset.i)]; if (r) r[el.dataset.k] = clean(el.dataset.k, el.value); }); },
    ssSet(el) { setSs(s => { const k = el.dataset.k; s[k] = k === 'note' ? el.value.slice(0, 2000) : clean(k, el.value); }); },
    ssInv(el) { setSs(s => { s.inv = (s.inv || []).map(x => Object.assign({}, x)); const x = s.inv[Number(el.dataset.i)]; if (x) x[el.dataset.k] = el.dataset.k === 'no' ? el.value.slice(0, 60) : clean('amt', el.value); }); }
  });
})(window);
