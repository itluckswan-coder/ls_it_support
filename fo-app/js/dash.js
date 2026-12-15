/* LUX FO — executive dashboard: four categories (by branch & shift, finance, check category, staff) */
(function (g) {
  'use strict';
  const FO = g.FO, esc = FO.esc;
  const SH = [['Morning', 'เช้า'], ['Afternoon', 'บ่าย'], ['Night', 'ดึก']];
  const SETS = { A: 'เงินสด', B: 'รายงานระบบ', C: 'เอกสารจริง', D: 'ห้องพักและแม่บ้าน', E: 'กุญแจ' };
  const TABS = [['dash', 'ตามสาขาและกะ'], ['dash-fin', 'การเงิน'], ['dash-check', 'หมวดตรวจ'], ['dash-staff', 'พนักงาน']];
  // finance-related checks: cash, slips, tax invoices, EDC settlement, card fee, City Ledger
  const FIN_ID = /^(A\d|S1|C3|C4|EDC|CF|CL)/;
  const ui = { days: 7, branch: '' };
  const fmt = n => n == null || isNaN(n) ? '–' : Number(n).toLocaleString('en-US', { minimumFractionDigits: 2, maximumFractionDigits: 2 });
  const int = n => Number(n || 0).toLocaleString('en-US');
  const pct = (a, b) => b ? Math.round(a / b * 100) + '%' : '–';
  const key = d => `${d.getFullYear()}${String(d.getMonth() + 1).padStart(2, '0')}${String(d.getDate()).padStart(2, '0')}`;
  const hotelToday = () => { const d = new Date(); if (d.getHours() < 5) d.setDate(d.getDate() - 1); return key(d); };
  const addDays = (k, n) => key(new Date(+k.slice(0, 4), +k.slice(4, 6) - 1, +k.slice(6, 8) + n));
  const dShow = k => `${k.slice(6, 8)}/${k.slice(4, 6)}`;
  const active = () => FO.BRANCHES.filter(b => !b.off && FO.sites.includes(b.id) && (!ui.branch || ui.branch === b.id));
  const bName = id => (FO.BRANCHES.find(b => b.id === id) || {}).short || id;
  // a shift is overdue once its window has passed (morning 15:00, afternoon 23:00, night 07:00 next day)
  const overdueSlot = (day, sh) => new Date() > new Date(+day.slice(0, 4), +day.slice(4, 6) - 1, +day.slice(6, 8), sh === 'Morning' ? 15 : sh === 'Afternoon' ? 23 : 31);
  const bars = (rows, unit = '') => { const max = Math.max(1, ...rows.map(r => r[1])); return `<div class="bars">${rows.map(([l, v, sub]) => `<div class="bar-r" title="${esc(l)}: ${esc(unit === '฿' ? fmt(v) : int(v))}"><span>${esc(l)}</span><span class="bar-t"><i style="width:${v / max * 100}%"></i></span><b>${unit === '฿' ? fmt(v) : int(v)}${sub ? ` <small style="color:var(--mute);font-weight:400">${esc(sub)}</small>` : ''}</b></div>`).join('')}</div>`; };

  async function load() {
    const to = hotelToday(), from = addDays(to, -(ui.days - 1));
    const q = new URLSearchParams({ dayFrom: from, dayTo: to, limit: '1000' }); if (ui.branch) q.set('branch', ui.branch);
    const j = await FO.api('/api/shifts?' + q);
    return { list: j.shifts, from, to, days: Array.from({ length: ui.days }, (_, i) => addDays(to, -i)) };
  }

  function head(tab) {
    const sites = FO.BRANCHES.filter(b => !b.off && FO.sites.includes(b.id));
    return `<div class="pg-h"><div><span class="cap">Dashboard ผู้บริหาร</span><h1>${esc(TABS.find(t => t[0] === tab)[1])}</h1></div>
      <div class="filters"><label class="sr">ช่วงเวลา <select id="dDays">${[7, 14, 30].map(n => `<option value="${n}" ${ui.days === n ? 'selected' : ''}>${n} วันล่าสุด</option>`).join('')}</select></label>
      <label class="sr">สาขา <select id="dBranch"><option value="">ทุกสาขาที่เปิดใช้</option>${sites.map(b => `<option value="${b.id}" ${ui.branch === b.id ? 'selected' : ''}>${esc(b.name)}</option>`).join('')}</select></label></div></div>
      <nav class="tabs" aria-label="หมวด Dashboard">${TABS.map(([id, n]) => `<a href="#${id}" ${id === tab ? 'aria-current="page"' : ''}>${esc(n)}</a>`).join('')}</nav><div id="dBody"><p class="empty-msg">กำลังโหลด…</p></div>`;
  }

  /* 1 · by branch and shift */
  function vBranch(d) {
    const by = Object.fromEntries(d.list.map(s => [`${s.branch}_${s.day}_${s.shift}`, s]));
    const first = d.list.reduce((m, s) => s.day < m ? s.day : m, d.to);
    let closed = 0, miss = 0, notes = 0, expected = 0;
    const cell = (b, day, sh) => {
      const s = by[`${b.id}_${day}_${sh}`];
      if (s) { closed++; expected++; if (s.status === 'note') notes++; return s.status === 'pass' ? '<td><span class="st pass">✓ ผ่าน</span></td>' : `<td><span class="st na" title="${esc((s.note || {}).reason || '')}">${s.noteOpen ? '! หมายเหตุ' : '✓ ตรวจแล้ว'}</span></td>`; }
      if (day < first) return '<td><span class="st off">–</span></td>';
      if (overdueSlot(day, sh)) { miss++; expected++; return '<td><span class="st warn">✗ ไม่ได้ปิด</span></td>'; }
      return '<td><span class="st off">รอ</span></td>';
    };
    const br = active();
    const grid = d.days.map(day => `<tr><td>${dShow(day)}</td>${br.map(b => SH.map(([sh]) => cell(b, day, sh)).join('')).join('')}</tr>`).join('');
    const tk = hotelToday(), overdue = d.list.filter(s => s.noteOpen && s.note && s.note.due < tk).length;
    const rev = d.list.filter(s => s.note && s.note.status === 'closed'), wrong = rev.filter(s => s.note.result === 'system_wrong').length;
    const perBranch = br.map(b => { const l = d.list.filter(s => s.branch === b.id); return [b.short, l.filter(s => s.status === 'pass').length, `จาก ${l.length} รอบ`]; });
    return `<div class="tiles">
      <div class="tile"><strong>${closed}</strong><span>รอบที่ปิดแล้ว (ถึงกำหนด ${expected})</span></div>
      <div class="tile ${miss ? 'bad' : 'good'}"><strong>${miss}</strong><span>รอบที่ไม่ได้ปิด</span></div>
      <div class="tile"><strong>${pct(closed - notes, closed)}</strong><span>ปิดผ่านโดยไม่มีหมายเหตุ</span></div>
      <div class="tile ${overdue ? 'bad' : ''}"><strong>${overdue}</strong><span>หมายเหตุเลยกำหนดตรวจ</span></div>
      <div class="tile"><strong>${pct(wrong, rev.length)}</strong><span>หมายเหตุที่ระบบตรวจผิด (${wrong}/${rev.length})</span></div></div>
      <div class="box"><h2>สถานะรายรอบ</h2><div class="scroll"><table class="dt"><thead><tr><th rowspan="2">วันที่</th>${br.map(b => `<th colspan="3">${esc(b.short)}</th>`).join('')}</tr><tr>${br.map(() => SH.map(x => `<th>${x[1]}</th>`).join('')).join('')}</tr></thead><tbody>${grid}</tbody></table></div></div>
      <div class="box"><h2>รอบที่ปิดผ่านโดยไม่มีหมายเหตุ ตามสาขา</h2>${br.length ? bars(perBranch) : '<p class="empty-msg">ยังไม่มีสาขาที่เปิดใช้</p>'}</div>`;
  }

  /* 2 · finance */
  const CH = [['cash', 'เงินสด'], ['transfer', 'โอนเข้าบัญชี'], ['qrcard', 'QR / บัตร (EDC)'], ['cityLedger', 'City Ledger'], ['other', 'อื่น ๆ']];
  function vFin(d) {
    const L = d.list.filter(s => s.fin);
    const tot = Object.fromEntries(CH.map(([k]) => [k, L.reduce((a, s) => a + (+s.fin[k] || 0), 0)]));
    const all = CH.reduce((a, [k]) => a + tot[k], 0);
    const finIss = d.list.flatMap(s => (s.issues || []).filter(i => i.level === 'warn' && FIN_ID.test(i.id)).map(i => Object.assign({ s }, i)));
    const stRows = L.filter(s => s.fin.settlement != null);
    const stDiff = stRows.filter(s => s.fin.settlementCheck === 'warn');
    const daily = d.days.map(day => { const l = L.filter(s => s.day === day); return [day, ...CH.map(([k]) => l.reduce((a, s) => a + (+s.fin[k] || 0), 0)), l.reduce((a, s) => a + (s.fin.settlement || 0), 0), l.length]; }).filter(r => r[r.length - 1]);
    return `<div class="tiles">
      <div class="tile"><strong>${fmt(all)}</strong><span>รับชำระรวม (บาท) จาก ${L.length} รอบ</span></div>
      <div class="tile"><strong>${fmt(tot.cash)}</strong><span>เงินสด</span></div>
      <div class="tile"><strong>${fmt(tot.transfer + tot.qrcard)}</strong><span>โอน + QR/บัตร</span></div>
      <div class="tile ${finIss.length ? 'bad' : 'good'}"><strong>${finIss.length}</strong><span>จุดการเงินที่ไม่ตรง</span></div>
      <div class="tile ${stDiff.length ? 'bad' : ''}"><strong>${stDiff.length}/${stRows.length}</strong><span>รอบที่ Settlement ไม่ตรงกับระบบ</span></div></div>
      <div class="two-col"><div class="box"><h2>ช่องทางรับชำระ (บาท)</h2>${L.length ? bars(CH.map(([k, n]) => [n, tot[k], pct(tot[k], all)]), '฿') : '<p class="empty-msg">ยังไม่มีรอบที่บันทึกพร้อม Hotel Posting Journal</p>'}</div>
      <div class="box"><h2>จุดการเงินที่ไม่ตรงล่าสุด</h2>${finIss.length ? `<table class="dt"><tbody>${finIss.slice(0, 10).map(i => `<tr><td>${esc(bName(i.s.branch))} ${dShow(i.s.day)} ${esc((SH.find(x => x[0] === i.s.shift) || [, ''])[1])}</td><td>${esc(i.title)}</td></tr>`).join('')}</tbody></table>` : '<p class="empty-msg">ไม่มีจุดการเงินที่ไม่ตรงในช่วงนี้</p>'}</div></div>
      <div class="box"><h2>รายวัน</h2>${daily.length ? `<div class="scroll"><table class="dt"><thead><tr><th>วันที่</th>${CH.map(c => `<th class="n">${esc(c[1])}</th>`).join('')}<th class="n">Settlement</th><th class="n">รอบ</th></tr></thead><tbody>${daily.map(r => `<tr><td>${dShow(r[0])}</td>${r.slice(1, 7).map(v => `<td class="n">${fmt(v)}</td>`).join('')}<td class="n">${r[7]}</td></tr>`).join('')}</tbody>
        <tfoot><tr><td>รวม</td>${CH.map(([k]) => `<td class="n">${fmt(tot[k])}</td>`).join('')}<td class="n">${fmt(stRows.reduce((a, s) => a + s.fin.settlement, 0))}</td><td class="n">${L.length}</td></tr></tfoot></table></div>
        <p class="note">ยอดตามรายการรับชำระใน Hotel Posting Journal ที่ส่งในแต่ละรอบ · Settlement จากรูปใบ Settlement เครื่อง EDC</p>` : '<p class="empty-msg">ยังไม่มีข้อมูลในช่วงนี้</p>'}</div>`;
  }

  /* 3 · check category */
  function vCheck(d) {
    const iss = d.list.flatMap(s => (s.issues || []).filter(i => i.level === 'warn').map(i => Object.assign({ s, set: i.set || i.id[0] }, i)));
    const rows = Object.entries(SETS).map(([k, n]) => {
      const mine = iss.filter(i => i.set === k), shifts = new Set(mine.map(i => i.s.id)).size;
      const top = {}; for (const i of mine) { const t = i.title.replace(/^[^:]*:\s*/, ''); top[t] = (top[t] || 0) + 1; }
      return { k, n, count: mine.length, shifts, top: Object.entries(top).sort((a, b) => b[1] - a[1]).slice(0, 3) };
    });
    const worst = rows.slice().sort((a, b) => b.count - a.count)[0];
    return `<div class="tiles">${rows.map(r => `<div class="tile ${r.count ? 'bad' : 'good'}"><strong>${r.count}</strong><span>${r.k} · ${esc(r.n)} · ${r.shifts} รอบ</span></div>`).join('')}</div>
      <div class="two-col"><div class="box"><h2>จุดที่ต้องแก้ตามหมวด</h2>${bars(rows.map(r => [`${r.k} · ${r.n}`, r.count, `${pct(r.shifts, d.list.length)} ของรอบ`]))}
        ${worst && worst.count ? `<p class="note">หมวดที่พลาดบ่อยที่สุด: ${esc(worst.n)}</p>` : ''}</div>
      <div class="box"><h2>เรื่องที่พลาดซ้ำในแต่ละหมวด</h2>${rows.filter(r => r.top.length).map(r => `<h3 style="font-size:16px;margin:12px 0 4px">${r.k} · ${esc(r.n)}</h3><ol style="margin:0;padding-left:20px">${r.top.map(([t, n]) => `<li>${esc(t)} · ${n} ครั้ง</li>`).join('')}</ol>`).join('') || '<p class="empty-msg">ไม่มีจุดที่ต้องแก้ในช่วงนี้</p>'}</div></div>`;
  }

  /* 4 · staff */
  function vStaff(d) {
    const by = {};
    for (const s of d.list) {
      const id = (s.closedBy && s.closedBy.id) || s.closerId || s.closer || '?', name = (s.closedBy && s.closedBy.name) || s.closer || '-';
      const r = by[id] || (by[id] = { name, n: 0, pass: 0, notes: 0, real: 0, wrong: 0, warn: 0, branches: new Set() });
      r.n++; r.branches.add(s.branch); if (s.status === 'pass') r.pass++; else r.notes++;
      r.warn += (s.counts && s.counts.warn) || 0;
      if (s.note && s.note.result === 'real_issue') r.real++; if (s.note && s.note.result === 'system_wrong') r.wrong++;
    }
    const rows = Object.values(by).sort((a, b) => b.n - a.n);
    const revs = {}; for (const s of d.list) if (s.note && s.note.reviewer) revs[s.note.reviewer] = (revs[s.note.reviewer] || 0) + 1;
    return `<div class="tiles"><div class="tile"><strong>${rows.length}</strong><span>พนักงานที่ปิดเวรในช่วงนี้</span></div>
      <div class="tile"><strong>${d.list.length ? (d.list.reduce((a, s) => a + ((s.counts && s.counts.warn) || 0), 0) / d.list.length).toFixed(1) : '–'}</strong><span>จุดต้องแก้เฉลี่ยต่อรอบ</span></div>
      <div class="tile"><strong>${Object.values(revs).reduce((a, b) => a + b, 0)}</strong><span>หมายเหตุที่หัวหน้าตรวจแล้ว</span></div></div>
      <div class="box"><h2>ผลการปิดเวรรายคน</h2>${rows.length ? `<div class="scroll"><table class="dt"><thead><tr><th>พนักงาน</th><th>สาขา</th><th class="n">รอบที่ปิด</th><th class="n">ผ่านไม่มีหมายเหตุ</th><th class="n">ปิดแบบมีหมายเหตุ</th><th class="n">ผิดจริง</th><th class="n">ระบบตรวจผิด</th><th class="n">จุดต้องแก้เฉลี่ย</th></tr></thead>
        <tbody>${rows.map(r => `<tr><td>${esc(r.name)}</td><td>${esc([...r.branches].map(bName).join(', '))}</td><td class="n">${r.n}</td><td class="n">${r.pass} (${pct(r.pass, r.n)})</td><td class="n">${r.notes}</td><td class="n">${r.real ? `<span class="st warn">${r.real}</span>` : 0}</td><td class="n">${r.wrong}</td><td class="n">${(r.warn / r.n).toFixed(1)}</td></tr>`).join('')}</tbody></table></div>` : '<p class="empty-msg">ยังไม่มีการปิดเวรในช่วงนี้</p>'}</div>
      ${Object.keys(revs).length ? `<div class="box"><h2>หัวหน้าที่ตรวจหมายเหตุ</h2>${bars(Object.entries(revs).sort((a, b) => b[1] - a[1]))}</div>` : ''}`;
  }

  FO.dash = async function (tab) {
    if (!TABS.some(t => t[0] === tab)) tab = 'dash';
    const box = document.getElementById('dash'); box.innerHTML = head(tab);
    box.querySelector('#dDays').onchange = e => { ui.days = +e.target.value; FO.dash(tab); };
    box.querySelector('#dBranch').onchange = e => { ui.branch = e.target.value; FO.dash(tab); };
    try { const d = await load(); box.querySelector('#dBody').innerHTML = { dash: vBranch, 'dash-fin': vFin, 'dash-check': vCheck, 'dash-staff': vStaff }[tab](d); }
    catch (e) { box.querySelector('#dBody').innerHTML = `<p class="dbmsg">โหลดข้อมูลไม่ได้: ${esc(e.message)}</p>`; }
  };
})(window);
