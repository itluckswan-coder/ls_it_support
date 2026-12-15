// ---- checks: pure function of parsed reports + form + AI photo readings ----
const CASH_CODES = ['300', '4400'];
const NONCASH_PAY = /QR|Tran?s?fer|Visa|Card|Bank/i;
const fmt = n => n == null || isNaN(n) ? '–' : Number(n).toLocaleString('en-US', { minimumFractionDigits: 2, maximumFractionDigits: 2 });
const eq = (a, b) => a != null && b != null && Math.abs(a - b) < 0.005;
const isHouse = r => /^HF/.test(r);
const tmin = t => { if (!t) return null; const [h, m] = t.split(':').map(Number); return h * 60 + m; };
const thaiSkel = s => (s || '').replace(/[^ก-ฮa-zA-Z]/g, '').toLowerCase();
function nameScore(a, b) { // longest common subsequence of consonant skeletons / shorter length
  const x = thaiSkel(a), y = thaiSkel(b); if (!x || !y) return 0;
  let prev = new Array(y.length + 1).fill(0);
  for (const cx of x) { const cur = [0]; for (let j = 0; j < y.length; j++) cur.push(cx === y[j] ? prev[j] + 1 : Math.max(prev[j + 1], cur[j])); prev = cur; }
  return prev[y.length] / Math.min(x.length, y.length);
}

// guess why two amounts differ (document vs system)
function amtHints(doc, sys, sameRoomRows) {
  const h = [], d = Math.round((doc - sys) * 100) / 100;
  if (doc == null || sys == null || eq(doc, sys)) return h;
  if (eq(doc, sys * 1.07) || eq(doc * 1.07, sys)) h.push('ยอดหนึ่งรวม VAT 7% อีกยอดยังไม่รวม');
  if (eq(doc, sys * 1.1) || eq(doc * 1.1, sys) || eq(doc, sys * 1.177) || eq(doc * 1.177, sys)) h.push('ยอดหนึ่งรวม Service Charge 10% อีกยอดไม่รวม');
  if (eq(doc, sys * 10) || eq(doc * 10, sys)) h.push('พิมพ์ศูนย์เกินหรือขาดไป 1 หลัก');
  const dg = n => String(Math.round(n * 100)).split('').sort().join('');
  if (dg(doc) === dg(sys)) h.push(`ตัวเลขสลับหลัก (${fmt(doc)} กับ ${fmt(sys)})`);
  if (Math.abs(d) < 1) h.push('ปัดเศษสตางค์ต่างกัน');
  const row = (sameRoomRows || []).find(x => eq(Math.abs(x.amt), Math.abs(d)));
  if (row) h.push(`${d > 0 ? 'ใบรวม' : 'ใบขาด'}รายการ ${row.desc || row.code} ${fmt(Math.abs(d))} ของห้องเดียวกัน`);
  else if (Math.abs(d) >= 1) h.push(`${d > 0 ? 'ในเอกสารมากกว่า' : 'ในเอกสารน้อยกว่า'}ระบบ ${fmt(Math.abs(d))} อาจมีส่วนลด มัดจำ หรือค่าใช้จ่ายเพิ่มที่ลงไม่ครบ`);
  return h;
}
const CAUSES = {
  A0: ['ส่ง Cashier Drop ของกะอื่น', 'ระบบออกรายงานก่อนปิดกะ', 'เลือกกะผิดในหน้าแรก'],
  A1: ['นับเงินผิดหรือกรอกผิดหลัก', 'มีเงินสดรับที่ยังไม่ได้ลงระบบ หรือลงซ้ำ', 'ทอนเงินผิดหรือหยิบเงินทอนไปใช้'],
  A2: ['นับจำนวนธนบัตรในตาราง Cash Count ผิด', 'กรอกจำนวนใบผิดช่องราคา', 'มีเหรียญหรือแบงก์ที่ไม่ได้ใส่ในตาราง'],
  A3: ['เงินขาดหรือเกินจริง', 'รับเงินแล้วไม่ได้ลงระบบ หรือลงระบบแล้วยังไม่ได้รับเงิน', 'ลงประเภทชำระเงินผิด เช่น โอนแต่ลงเป็นเงินสด'],
  A4: ['กรอกยอดที่นับผิด', 'นับเงินก่อนรวมรายการสุดท้ายของกะ', 'มีเงินทอนตั้งต้นปนอยู่ในยอดที่นับ'],
  A5: ['ยังมีบางกะไม่ได้บันทึกปิดเวร', 'มีเงินสดลงระบบหลังปิดกะ', 'ลงประเภทชำระเงินผิดกะหรือผิดรหัส (300 / 4400)'],
  A6: ['ยังไม่ได้เซ็น', 'เซ็นผิดช่อง', 'รูปไม่ชัด AI มองไม่เห็นลายเซ็น'],
  A7: ['ธนบัตรในรูปไม่ครบหรือซ้อนกัน', 'นับเงินผิด', 'เขียน Cash Count ผิดช่อง'],
  A8: ['ส่งใบของกะอื่น', 'แก้ยอดในระบบหลังพิมพ์ใบ', 'AI อ่านตัวเลขผิด ให้ดูรูปจริง'],
  S1: ['ลืมติ๊กว่ามีคนเดียวในกะ', 'กรอกชื่อคนรับเวรผิด', 'คนปิดเวรรับเวรต่อเองจริง ต้องแจ้งหัวหน้า'],
  B0: ['ดาวน์โหลดรายงานผิดสาขาใน SORASO', 'เลือกสาขาในแอปผิด', 'ใช้ไฟล์เก่าที่ค้างในเครื่อง'],
  B3: ['มีรายการลงหลัง Night Audit', 'ไฟล์คนละวัน', 'มีห้องที่ปรับราคาแต่ยังไม่ Post'],
  B4: ['เช็กอินหรือเช็กเอาต์หลังออกรายงาน', 'ไฟล์คนละวัน', 'มีห้อง House Use ปนอยู่'],
  B5: ['มีมัดจำที่ยังไม่ได้ Apply', 'ไฟล์คนละวัน', 'ลงรายการผิดรหัส'],
  B6: ['มีมัดจำค้างที่ยังไม่ได้ตัด', 'ตัดมัดจำผิดห้อง', 'ไฟล์คนละวัน'],
  B7: ['มีรายการตั้งให้ลงวันถัดไป', 'ลงรายการหลัง Night Audit', 'ต้องเคลียร์ก่อนปิดวัน'],
  CL1: ['รายงานตัดหน้า อ่านไม่ครบทุกห้อง', 'มีห้องยอดติดลบหรือปรับยอด', 'ไฟล์ไม่ใช่ฉบับล่าสุด'],
  CL2: ['ลูกค้าบริษัทหรือเครดิตที่ไม่ใช่ OTA', 'โอนเข้า City Ledger ผิดบัญชี', 'ยังไม่ได้ตั้งชื่อ OTA ใน SORASO'],
  CL3: ['โอนเข้า City Ledger หลังออก Daily Income', 'ไฟล์คนละวัน', 'ลงรหัส 306 ผิดห้องหรือผิดยอด'],
  C1: ['คิดจำนวนหรือราคาต่อหน่วยผิด', 'แก้ยอดรวมด้วยมือ', 'AI อ่านตัวเลขผิด ให้ดูรูปจริง'],
  C2: ['คิด VAT จากยอดผิด (รวมหรือไม่รวม Service Charge)', 'ปัดเศษผิด', 'พิมพ์ยอดก่อน VAT หรือ VAT ผิด'],
  'C4.1': ['แขกโอนเข้าบัญชีอื่นที่ไม่ใช่ของโรงแรม', 'สลิปเป็นของรายการอื่น', 'AI อ่านชื่อผู้รับผิด ให้ดูรูปจริง'],
  'C4.2': ['ยังไม่ได้ลงรับเงินในระบบ', 'ลงยอดในระบบไม่เท่ากับสลิป (แบ่งจ่ายหรือรวมหลายห้อง)', 'ลงไว้ในกะอื่นที่ยังไม่ได้ส่งไฟล์'],
  'C4.3': ['ลงระบบช้า หลังแขกโอนนาน', 'สลิปเป็นของวันอื่น', 'จับคู่กับรายการที่ยอดเท่ากันของห้องอื่น'],
  'C4.5': ['ส่งรูปสลิปใบเดียวกันซ้ำ', 'แขกใช้สลิปเก่ามาแสดง', 'ถ่ายสลิปเดียวกันสองรอบ'],
  C6: ['กรอกเลขห้องหรือวันเข้าพักผิด', 'แขกย้ายห้องแล้ว', 'ประเภทห้องในใบไม่ตรงระบบ'],
  C7: ['พนักงานลืมให้แขกกรอกหรือเซ็น', 'แขกไม่ยอมกรอกบางช่อง', 'รูปไม่ชัด AI มองไม่เห็น'],
  D1: ['แม่บ้านยังไม่ได้ทำห้อง', 'ยังไม่ได้เปลี่ยนสถานะในระบบ', 'แขกยังไม่ออกจริง (Late Check-out)'],
  D2: ['ให้แขกเข้าก่อนห้องสะอาด', 'ไม่ได้เปลี่ยนสถานะในระบบ', 'เวลาเช็กอินในระบบผิด'],
  D5: ['ฟร้อนท์ยังไม่ได้ตรวจห้อง', 'ลืมใส่ชื่อผู้ตรวจในระบบ', 'ห้องเพิ่งทำเสร็จหลังออกรายงาน'],
  RT0: ['รายงานตัดหน้า', 'มีรายการที่ยกเลิก', 'ไฟล์ไม่ใช่ฉบับล่าสุด'],
  RT1: ['ลืมปรับราคาหลังย้ายห้อง', 'ตั้งใจให้ราคาเดิม (อัปเกรดฟรี) แต่ไม่ได้หมายเหตุ', 'ย้ายไปห้องคนละประเภท'],
  RT3: ['ลืมใส่ผู้อนุมัติ', 'ย้ายห้องโดยไม่ได้ขออนุมัติ', 'ผู้อนุมัติยังไม่ได้ยืนยันในระบบ'],
  RT4: ['ย้ายแล้วแขกเช็กเอาต์ไปแล้ว', 'ย้ายซ้ำหลายครั้ง', 'เลขห้องปลายทางลงผิด'],
  E2: ['ช่างยืมไปซ่อมห้อง', 'กุญแจมาสเตอร์ไม่อยู่ในตู้', 'แขกเช็กเอาต์แล้วไม่คืนกุญแจ'],
  E3: ['แขกที่ยังพักฝากกุญแจไว้', 'มีกุญแจสำรองปนอยู่', 'นับซ้ำ']
};
const SHIFT_TH = { Morning: 'เช้า', Afternoon: 'บ่าย', Night: 'ดึก' };

function runChecks(S) {
  const R = S.reports, F = S.form, P = S.photos || [];
  const out = []; let PID = null; const add = (set, id, level, title, detail, causes) => out.push({ set, id, level, title, detail: detail || '', pid: PID, causes: level === 'warn' && causes ? causes : null });
  const hd = F.hotelDate;

  // ---------- A: cash ----------
  const drops = R.cashier || [];
  const mine = drops.find(d => d.shift === F.shift && (!hd || d.date === hd));
  if (drops.length && !mine) add('A', 'A0', 'na', 'ไฟล์ตรงกะที่กำลังปิด', `ไม่พบ Cashier Drop ของกะ${SHIFT_TH[F.shift] || F.shift} วันที่ ${hd || '–'} (ที่มี: ${drops.map(d => (SHIFT_TH[d.shift] || d.shift) + ' ' + d.date).join(', ')})`);
  for (const d of drops) {
    const tag = `กะ${SHIFT_TH[d.shift] || d.shift} ${d.date}`;
    const cash = d.tx.filter(t => CASH_CODES.includes(t.code)).reduce((s, t) => s + t.amt, 0);
    add('A', 'A1', eq(cash, d.net) ? 'pass' : 'warn', `${tag}: รายการเงินสดรวม = Net Cash Drop`, `300 + 4400 = ${fmt(cash)} · Net Cash Drop ${fmt(d.net)}`);
    const cnt = d.count.reduce((s, c) => s + c.qty * c.note, 0);
    add('A', 'A2', eq(cnt, d.total) ? 'pass' : 'warn', `${tag}: นับธนบัตร = Total Cash Count`, `${d.count.map(c => c.note + '×' + c.qty).join(' + ') || '–'} = ${fmt(cnt)} · Total ${fmt(d.total)}`);
    add('A', 'A3', eq(d.overShort, 0) ? 'pass' : 'warn', `${tag}: Over / Short = 0`, `Over / Short ${fmt(d.overShort)}`);
  }
  if (mine) {
    if (F.cash === '' || F.cash == null) add('A', 'A4', 'na', 'ยอดที่พนักงานนับ = Total Cash Count', 'ยังไม่ได้กรอกยอดเงินสดที่นับได้');
    else add('A', 'A4', eq(+F.cash, mine.total) ? 'pass' : 'warn', 'ยอดที่พนักงานนับ = Total Cash Count', `กรอก ${fmt(+F.cash)} · ในใบ ${fmt(mine.total)}`);
  }
  const daily = R.daily && R.daily[0];
  if (daily) {
    const dayCash = CASH_CODES.reduce((s, c) => s + (daily.codes[c]?.amt || 0), 0);
    const same = drops.filter(d => d.date === daily.date).map(d => ({ shift: d.shift, net: d.net }));
    for (const o of F.otherDrops || []) if (o.date === daily.date && !same.some(d => d.shift === o.shift)) same.push(o);
    const got = same.reduce((s, d) => s + (d.net || 0), 0);
    if (same.length >= 3) add('A', 'A5', eq(got, dayCash) ? 'pass' : 'warn', 'รวม 3 กะ = เงินสดทั้งวันใน Daily Income', `3 กะ ${fmt(got)} · Daily Income ${fmt(dayCash)}`);
    else add('A', 'A5', 'info', 'รวม 3 กะ = เงินสดทั้งวันใน Daily Income', `มี ${same.length} กะ ส่งแล้ว ${fmt(got)} จากทั้งวัน ${fmt(dayCash)} · กะที่เหลือต้องรวมได้ ${fmt(dayCash - got)}`);
  }
  for (const ph of P.filter(p => p.data?.kind === 'cashier_drop')) {
    PID = ph.id;
    const c = ph.data.cashier_drop || {}; const tag = `รูป ${ph.name}`;
    const s = c.signed || {};
    add('A', 'A6', s.cashier && s.witness_drop ? 'pass' : 'warn', `${tag}: ลายเซ็น Cashier และ Witness Drop`, `Cashier ${s.cashier ? 'มี' : 'ไม่มี'} · Witness Drop ${s.witness_drop ? 'มี' : 'ไม่มี'}`);
    const b = c.banknotes_in_photo || {};
    if (!b.all_visible || !Array.isArray(b.notes)) add('A', 'A7', 'na', `${tag}: ธนบัตรในรูปตรงกับ Cash Count`, 'ธนบัตรซ้อนกันหรือมองไม่ครบ ให้วางเรียงให้เห็นทุกใบแล้วถ่ายใหม่');
    else {
      const key = a => (a || []).filter(n => n.qty > 0).map(n => +n.note + '×' + +n.qty).sort().join(' + ');
      const want = key(c.cash_count), seen = key(b.notes);
      add('A', 'A7', want === seen ? 'pass' : 'warn', `${tag}: ธนบัตรในรูปตรงกับ Cash Count`, `ในใบ ${want || '–'} · ในรูป ${seen || '–'}`);
    }
    const pdf = drops.find(d => d.audit && d.audit === c.audit_no);
    if (pdf && c.net_cash_drop != null) add('A', 'A8', eq(c.net_cash_drop, pdf.net) ? 'pass' : 'warn', `${tag}: ยอดในรูปตรงกับไฟล์ ${pdf.audit}`, `รูป ${fmt(c.net_cash_drop)} · ไฟล์ ${fmt(pdf.net)}`);
  }

  PID = null;
  // ---------- B: reports vs each other ----------
  const tb = R.trial && R.trial[0], ih = R.inhouse && R.inhouse[0], mg = R.mgmt && R.mgmt[0], po = R.posting && R.posting[0];
  if (tb && daily) {
    if (tb.date !== daily.date) add('B', 'B0', 'na', 'Trial Balance กับ Daily Income วันเดียวกัน', `${tb.date} กับ ${daily.date}`);
    else {
      add('B', 'B1', eq(tb.revenue, daily.revenue) ? 'pass' : 'warn', 'Total Revenue ตรงกัน', `Trial ${fmt(tb.revenue)} · Daily ${fmt(daily.revenue)}`);
      add('B', 'B2', eq(tb.payment, daily.payment) ? 'pass' : 'warn', 'Total Payment ตรงกัน', `Trial ${fmt(tb.payment)} · Daily ${fmt(daily.payment)}`);
      const okTotals = eq(tb.revenue, daily.revenue) && eq(tb.payment, daily.payment);
      const da = (tb.balApply ?? 0) - (daily.balApply ?? 0), dl = (tb.balLedger ?? 0) - (daily.balLedger ?? 0);
      if (Math.abs(da) > 0.005 || Math.abs(dl) > 0.005) add('B', 'B6', okTotals ? 'info' : 'warn', 'ยอดคงเหลือ Deposit ต่างกัน', `Deposit Apply ต่าง ${fmt(da)} · Deposit Ledger ต่าง ${fmt(dl)}${okTotals ? ' · ยอดรวมของวันตรงกัน (มัดจำล่วงหน้า)' : ''}`);
    }
  }
  const ref = tb || daily, refName = tb ? 'Trial' : 'Daily Income';
  if (ih && ref && ih.date === ref.date) add('B', 'B3', eq(ih.total, ref.codes['100']?.amt) ? 'pass' : 'warn', 'ยอด Guest In House = Room Charge (100)', `In House ${fmt(ih.total)} · ${refName} ${fmt(ref.codes['100']?.amt)}`);
  if (ih && mg) add('B', 'B4', ih.totalRooms === mg.occ ? 'pass' : 'warn', 'จำนวนห้องที่มีแขก = OCC ใน Management Report', `In House ${ih.totalRooms} · Management ${mg.occ}`);
  if (po && ref && po.date === ref.date) add('B', 'B5', eq(po.grand, ref.diffLedger) ? 'pass' : 'warn', 'Grand Total Posting = DIFF by Deposit Ledger', `Posting ${fmt(po.grand)} · ${refName} ${fmt(ref.diffLedger)}`);
  if (tb && tb.nextDay != null) add('B', 'B7', eq(tb.nextDay, 0) ? 'pass' : 'warn', 'ไม่มีรายการค้างลงวันถัดไป', `TOTAL OTHERS POST ON NEXT DAY ${fmt(tb.nextDay)}`);

  // ---------- C: photos of documents vs reports ----------
  const refs = {}, rUsed = new Set();
  const allPay = (R.posting || []).flatMap(p => p.rows || []).filter(x => x.amt < 0 && /^(P|D)$/.test(x.status) && x.code !== '306');
  for (const ph of P.filter(p => p.data?.kind === 'receipt')) {
    PID = ph.id;
    const r = ph.data.receipt || {}; const tag = `ใบกำกับภาษี ${r.number || ph.name}`;
    const lines = r.lines || []; const lineSum = lines.reduce((s, l) => s + (+l.amount || 0), 0);
    const mult = lines.every(l => eq((+l.qty) * (+l.unit_price), +l.amount));
    add('C', 'C1', mult && eq(lineSum, r.total) ? 'pass' : 'warn', `${tag}: จำนวน × ราคา = ยอดรวม`, lines.map(l => `${l.qty} × ${fmt(l.unit_price)} = ${fmt(l.amount)}`).join(' · ') + ` · รวม ${fmt(r.total)}`);
    const before = Math.round(r.total * 100 / 107 * 100) / 100;
    add('C', 'C2', eq(before, r.before_vat) && eq(r.total - before, r.vat) ? 'pass' : 'warn', `${tag}: คำนวณ VAT 7%`, `ก่อน VAT ควรเป็น ${fmt(before)} (ในใบ ${fmt(r.before_vat)}) · VAT ควรเป็น ${fmt(r.total - before)} (ในใบ ${fmt(r.vat)})`);
    if (r.number) { if (refs[r.number]) add('C', 'C0', 'info', `${tag}: ส่งซ้ำ`, 'ใบนี้ส่งมาแล้ว นับครั้งเดียว'); refs[r.number] = 1; }
    // C3: receipt total vs a payment in Hotel Posting Journal (all uploaded posting files = shift or whole day)
    if (r.total == null) add('C', 'C3', 'na', `${tag}: ยอดตรงกับระบบ`, 'อ่านยอดรวมในใบไม่ได้');
    else if (!allPay.length) add('C', 'C3', 'na', `${tag}: ยอดตรงกับระบบ`, 'ต้องมี Hotel Posting Journal ของกะหรือวันเดียวกัน');
    else {
      const room = (r.room || '').replace(/\D/g, '');
      const pool = allPay.filter(x => !rUsed.has(x));
      const exact = pool.filter(x => eq(-x.amt, r.total) && (!r.date || x.date === r.date));
      const roomPays = room ? pool.filter(x => x.room === room) : [];
      const hit = exact.find(x => x.room === room) || (roomPays.length ? null : exact[0]);
      if (hit) { rUsed.add(hit); add('C', 'C3', room && hit.room !== room ? 'warn' : 'pass', `${tag}: ยอดตรงกับระบบ`, `${fmt(r.total)} · ห้อง ${hit.room} · รหัส ${hit.code} ${hit.desc || ''} · ${hit.date} ${hit.time}${room && hit.room !== room ? ` · แต่ในใบเขียนห้อง ${room}` : ''}`, room && hit.room !== room ? ['เขียนเลขห้องในใบผิด', 'ลงรับเงินในระบบผิดห้อง (คนละ folio)', 'แขกจ่ายแทนห้องอื่นแต่ไม่ได้หมายเหตุไว้'] : null); }
      else {
        const other = allPay.find(x => eq(-x.amt, r.total));
        const near = (roomPays.length ? roomPays : pool).map(x => ({ x, d: Math.abs(-x.amt - r.total) })).sort((p, q) => p.d - q.d)[0];
        const sys = near ? -near.x.amt : null;
        const hints = other ? [`พบยอดนี้ในระบบวันที่ ${other.date} ห้อง ${other.room} · ใบกับระบบลงคนละวัน`] : sys != null ? amtHints(r.total, sys, allPay.filter(x => near && x.room === near.x.room)) : [];
        add('C', 'C3', 'warn', roomPays.length ? `${tag}: ยอดไม่ตรงกับห้อง ${room} ในระบบ` : `${tag}: ไม่พบยอดนี้ในระบบ`, `ในใบ ${fmt(r.total)}${r.date ? ` วันที่ ${r.date}` : ''}${room ? ` ห้อง ${room}` : ''}${near ? ` · ใกล้สุดในระบบ ${fmt(sys)} ห้อง ${near.x.room} รหัส ${near.x.code} (ต่าง ${fmt(r.total - sys)})` : ''}`,
          [...hints, 'ยังไม่ได้ลงรับเงินในระบบ หรือลงไว้ในกะอื่นที่ยังไม่ได้ส่งไฟล์', 'ออกใบกำกับภาษียอดไม่ครบ หรือรวมหลายรายการในใบเดียว', 'พิมพ์ยอดผิดตอนออกใบ หรือ AI อ่านตัวเลขในรูปผิด ให้ดูรูปจริง']);
      }
    }
  }
  // card fee 3% when a card payment is under 1,000 baht (set up in advance: fee row = a charge in the same room whose name has 3% / card fee)
  {
    const all = (R.posting || []).flatMap(p => p.rows || []);
    const cards = all.filter(x => x.amt < 0 && /^(P|D)$/.test(x.status) && (/Visa|Master|JCB|Amex|Union|Alipay|Card/i.test(x.desc || '') || x.code === '4401') && !/QR|Bank/i.test(x.desc || ''));
    const fees = all.filter(x => x.amt > 0 && /3\s*%|Credit\s*card|Card\s*(Fee|Charge)|Surcharge|ธรรมเนียม/i.test(x.desc || ''));
    const used = new Set(), miss = [], wrong = [], extra = [];
    for (const c of cards) {
      const pay = -c.amt, f = fees.find(x => !used.has(x) && x.room === c.room);
      if (f) used.add(f);
      const base = pay - (f ? f.amt : 0), want = Math.round(base * 3) / 100;
      if (base < 1000) { if (!f) miss.push(c); else if (Math.abs(f.amt - want) > 1 && Math.abs(f.amt - Math.round(pay * 3) / 100) > 1) wrong.push([c, f, want]); }
      else if (f) extra.push([c, f]);
    }
    if (cards.length) {
      if (miss.length || wrong.length) add('B', 'CF1', 'warn', 'ค่าธรรมเนียมบัตร 3% (ยอดต่ำกว่า 1,000 บาท)', [
        miss.length ? `ไม่พบค่าธรรมเนียม: ${miss.map(c => `ห้อง ${c.room} ${c.desc || c.code} ${fmt(-c.amt)} (${c.time}) ควรเก็บ ${fmt(Math.round(-c.amt * 3) / 100)}`).join(', ')}` : '',
        wrong.length ? `ยอดค่าธรรมเนียมไม่ถูก: ${wrong.map(([c, f, w]) => `ห้อง ${c.room} เก็บ ${fmt(f.amt)} ควรเป็น ${fmt(w)}`).join(', ')}` : ''].filter(Boolean).join(' · '),
        ['ลืม Post Credit card 3% charge ก่อนรับชำระ', 'Post ค่าธรรมเนียมไว้คนละห้องหรือคนละ folio', 'คิด 3% จากยอดผิด', 'ลงประเภทชำระเป็นบัตร แต่จริงเป็น QR (QR ไม่มีค่าธรรมเนียม)']);
      else add('B', 'CF1', 'pass', 'ค่าธรรมเนียมบัตร 3% (ยอดต่ำกว่า 1,000 บาท)', `ตรวจ ${cards.length} รายการบัตร ครบถูกต้อง`);
      if (extra.length) add('B', 'CF2', 'info', 'เก็บค่าธรรมเนียมบัตรทั้งที่ยอดตั้งแต่ 1,000 บาท', extra.map(([c, f]) => `ห้อง ${c.room} ${fmt(-c.amt)} ค่าธรรมเนียม ${fmt(f.amt)}`).join(', '));
    }
  }

  // EDC settlement vs QR / card payments in Hotel Posting Journal (rows up to the settlement time)
  const EDC = /QR|Visa|Master|Card|JCB|Amex|Union|Alipay|EDC/i;
  const edcRows = allPay.filter(x => EDC.test(x.desc || '') && !/Bank/i.test(x.desc || ''));
  const nm = t => { const m = tmin(t); return m == null ? null : m < 300 ? m + 1440 : m; }; // after midnight but before Night Audit = same hotel day
  const BR_WORD = { boutique: /BOUTIQUE/i, resort: /RESORT/i, manee: /MANEE/i };
  const setts = P.filter(p => p.data?.kind === 'settlement');
  for (const ph of setts) {
    PID = ph.id;
    const t = ph.data.settlement || {}, tag = `Settlement ${t.host || ''} ${t.date || ''} ${t.time || ''}`.replace(/\s+/g, ' ').trim();
    if (t.successful === false) add('C', 'EDC0', 'warn', `${tag}: สรุปยอดสำเร็จ`, 'ไม่พบคำว่า SETTLEMENT SUCCESSFUL', ['กด Settlement ไม่สำเร็จ ต้องกดใหม่', 'กระดาษหมดระหว่างพิมพ์', 'รูปตัดส่วนท้ายใบ']);
    if (t.merchant && BR_WORD[F.branch] && Object.values(BR_WORD).some(r => r.test(t.merchant)) && !BR_WORD[F.branch].test(t.merchant)) add('C', 'EDC3', 'warn', `${tag}: เครื่องของสาขานี้`, `ชื่อร้านบนใบ ${t.merchant}`, ['ส่งใบของสาขาอื่น', 'เลือกสาขาในแอปผิด', 'ใช้เครื่อง EDC ของสาขาอื่นรับเงิน']);
    const g = t.groups || [], gs = g.reduce((a, x) => a + (+x.total || 0), 0);
    if (g.length && t.grand_total != null) add('C', 'EDC1', eq(gs, t.grand_total) ? 'pass' : 'warn', `${tag}: ยอดแต่ละประเภทรวม = GRAND TOTAL`, `${g.map(x => `${x.name} ${fmt(x.total)}`).join(' + ')} = ${fmt(gs)} · GRAND TOTAL ${fmt(t.grand_total)}`, ['AI อ่านตัวเลขผิด ให้ดูรูปจริง', 'รูปไม่ครบทุกหัวข้อ', 'มีหัวข้อที่ซ่อนอยู่นอกรูป']);
    const vd = g.filter(x => +x.void_count > 0);
    if (vd.length) add('C', 'EDC2', 'info', `${tag}: มีรายการยกเลิก (VOID)`, vd.map(x => `${x.name} ${x.void_count} รายการ ${fmt(Math.abs(+x.void_amount || 0))}`).join(', ') + ' · ตรวจว่ายกเลิกในระบบด้วย');
  }
  if (setts.length) {
    PID = setts.length === 1 ? setts[0].id : null;
    const sv = setts.map(p => p.data.settlement || {});
    const tot = sv.reduce((a, t) => a + (+t.grand_total || 0), 0);
    const day = sv.find(t => t.date)?.date, cut = Math.max(...sv.map(t => nm(t.time) ?? 1739));
    if (!po) add('C', 'EDC4', 'na', 'Settlement ตรงกับรายการ QR/บัตรในระบบ', 'ต้องมี Hotel Posting Journal');
    else {
      const rows = edcRows.filter(x => (!day || x.date === day) && (nm(x.time) ?? 0) <= cut), after = edcRows.filter(x => (!day || x.date === day) && (nm(x.time) ?? 0) > cut);
      const sys = rows.reduce((a, x) => a - x.amt, 0);
      const detail = `Settlement ${fmt(tot)} · ในระบบ (QR/บัตร ถึง ${sv.map(t => t.time).filter(Boolean).join(', ') || '–'}) ${fmt(sys)} จาก ${rows.length} รายการ${after.length ? ` · หลังกด Settlement อีก ${after.length} รายการ ${fmt(after.reduce((a, x) => a - x.amt, 0))} (ไปอยู่รอบถัดไป)` : ''}`;
      if (eq(tot, sys)) add('C', 'EDC4', 'pass', 'Settlement ตรงกับรายการ QR/บัตรในระบบ', detail);
      else {
        const d = Math.round((tot - sys) * 100) / 100, one = rows.find(x => eq(Math.abs(x.amt), Math.abs(d))) || after.find(x => eq(Math.abs(x.amt), Math.abs(d)));
        const hints = one ? [d > 0 ? `ส่วนต่างเท่ากับรายการห้อง ${one.room} ${fmt(-one.amt)} (${one.time}) พอดี อาจสแกนหรือรูดซ้ำ 2 ครั้ง` : `ส่วนต่างเท่ากับรายการห้อง ${one.room} ${fmt(-one.amt)} (${one.time}) พอดี อาจไม่ได้รับผ่านเครื่องนี้ (รับวิธีอื่นหรือใช้อีกเครื่อง)`] : amtHints(tot, sys, []).filter(x => !/^ในเอกสาร/.test(x));
        add('C', 'EDC4', 'warn', `Settlement ไม่ตรงกับระบบ (ต่าง ${fmt(d)})`, detail, [...hints,
          d > 0 ? 'สแกนหรือรูดบัตรแล้ว แต่ยังไม่ได้ลงรับเงินในระบบ หรือลงเป็นเงินสด/โอน' : 'ลงในระบบเป็น QR/บัตร แต่จริงรับเป็นเงินสดหรือโอนเข้าบัญชี',
          'ทำรายการใกล้เวลากด Settlement จึงอยู่คนละรอบกับระบบ',
          'มีรายการ VOID ในเครื่องแต่ยังไม่ได้ยกเลิกในระบบ (หรือกลับกัน)',
          'ยังไม่ได้ส่ง Hotel Posting Journal ของทุกกะในวันนั้น']);
      }
    }
  } else if (F.shift === 'Night' && edcRows.length) add('C', 'EDC4', 'info', 'ยังไม่ได้ส่งใบ Settlement เครื่อง EDC', `ในระบบมีรายการ QR/บัตร ${edcRows.length} รายการ ${fmt(edcRows.reduce((a, x) => a - x.amt, 0))}`);

  PID = null;
  if (P.some(p => p.data?.kind === 'receipt') && allPay.length) {
    const left = allPay.filter(x => !rUsed.has(x) && !isHouse(x.room));
    add('C', 'C3.9', left.length ? 'info' : 'pass', 'รายการรับเงินในระบบที่ยังไม่มีใบกำกับภาษี', left.length ? `${left.length} รายการ เช่น ${left.slice(0, 8).map(x => `ห้อง ${x.room} ${fmt(-x.amt)}`).join(', ')}` : 'ทุกรายการรับเงินมีใบกำกับภาษี');
  }
  PID = null;
  const payRows = po ? po.rows.filter(r => r.amt < 0 && /^(P|D)$/.test(r.status) && (NONCASH_PAY.test(r.desc) || ['313', '408', '411', '4401', '4411', '509', '510'].includes(r.code))) : [];
  const used = new Set();
  for (const ph of P.filter(p => p.data?.kind === 'transfer_slip' || p.data?.kind === 'card_slip')) {
    PID = ph.id;
    const s = ph.data.slip || {}; const tag = `สลิป ${fmt(s.amount)} ${s.time || ''}`;
    // slip check = 3 points only: receiver, amount, time
    const acct = new RegExp(S.form.hotelPayee || 'ลักษ\\s*วรรณ|LU?C?KS?AWAN|LAKSAWAN', 'i').test(s.receiver_name || '') || /(475-?4|046-?9)$/.test((s.receiver_account || '').replace(/\s/g, ''));
    if (ph.data.kind === 'transfer_slip') add('C', 'C4.1', s.receiver_name ? (acct ? 'pass' : 'warn') : 'na', `${tag}: ผู้รับเงิน`, s.receiver_name ? `${s.receiver_name} ${s.receiver_account || ''}${acct ? ' · บัญชีโรงแรม' : ' · ไม่ใช่บัญชีโรงแรม (โอน 045-8-38475-4 · QR บูติก 039-1-79046-9)'}` : 'อ่านชื่อผู้รับไม่ได้ ให้ดูด้วยตา');
    if (s.reference) { if (refs[s.reference]) add('C', 'C4.5', 'warn', `${tag}: รหัสอ้างอิงซ้ำ`, `${s.reference} ถูกส่งมาแล้ว`); refs[s.reference] = 1; }
    if (s.amount == null) { add('C', 'C4.2', 'na', `${tag}: ยอดเงิน`, 'อ่านยอดเงินบนสลิปไม่ได้'); continue; }
    if (!po) { add('C', 'C4.2', 'na', `${tag}: ยอดเงินตรงกับระบบ`, 'ต้องมี Hotel Posting Journal'); continue; }
    const st = tmin(s.time);
    const same = payRows.filter(r => !used.has(r) && eq(-r.amt, s.amount) && (!s.date || r.date === s.date))
      .map(r => ({ r, dt: st == null ? null : tmin(r.time) - st }));
    if (!same.length) { add('C', 'C4.2', 'warn', `${tag}: ยอดเงินตรงกับระบบ`, `ไม่พบรายการรับเงิน ${fmt(s.amount)} บาท${s.date ? ` วันที่ ${s.date}` : ''} ใน Hotel Posting Journal`); continue; }
    const inWin = same.filter(c => c.dt != null && c.dt >= -5 && c.dt <= 90).sort((x, y) => Math.abs(x.dt) - Math.abs(y.dt));
    const c = inWin[0] || same.sort((x, y) => Math.abs(x.dt ?? 1e9) - Math.abs(y.dt ?? 1e9))[0];
    used.add(c.r);
    add('C', 'C4.2', 'pass', `${tag}: ยอดเงินตรงกับระบบ`, `${fmt(s.amount)} บาท · ห้อง ${c.r.room} · รหัส ${c.r.code}${same.length > 1 ? ` · มียอดเท่ากัน ${same.length} รายการ เลือกรายการที่เวลาใกล้ที่สุด` : ''}`);
    if (st == null) add('C', 'C4.3', 'na', `${tag}: เวลา`, 'อ่านเวลาบนสลิปไม่ได้');
    else add('C', 'C4.3', inWin.length ? 'pass' : 'warn', `${tag}: เวลาตรงกับระบบ`, `โอน ${s.time} · ลงระบบ ${c.r.time} (${c.dt >= 0 ? `${c.dt} นาทีหลังโอน` : `ก่อนโอน ${-c.dt} นาที`})${inWin.length ? '' : ' · เกินช่วงที่รับได้ (ลงระบบภายใน 90 นาทีหลังโอน)'}`);
  }
  PID = null;
  if (po && P.some(p => /slip/.test(p.data?.kind || ''))) {
    const left = payRows.filter(r => !used.has(r) && !isHouse(r.room) && (!F.shift || true));
    if (left.length) add('C', 'C5', 'info', 'รายการโอน/QR ในระบบที่ยังไม่มีสลิป', `${left.length} รายการ เช่น ${left.slice(0, 5).map(r => `ห้อง ${r.room} ${fmt(-r.amt)} (${r.time})`).join(', ')}`);
  }
  const cards = P.filter(p => p.data?.kind === 'registration_card');
  for (const ph of cards) {
    PID = ph.id;
    const c = ph.data.registration_card || {}; const tag = `ร.ร.3 ห้อง ${c.room || '?'}`;
    const g = ih && ih.rooms.find(r => r.room === String(c.room));
    if (ih) add('C', 'C6', g && (!c.room_type || g.type === c.room_type) && (!c.arrival_date || g.arr === c.arrival_date) ? 'pass' : 'warn', `${tag}: ตรงกับ Guest In House`, g ? `ระบบ ${g.type} เข้า ${g.arr} · ใบ ${c.room_type || '–'} เข้า ${c.arrival_date || '–'}` : 'ไม่พบห้องนี้ใน Guest In House');
    const miss = [['has_guest_name', 'ชื่อ'], ['has_id_or_passport', 'เลขบัตร/พาสปอร์ต'], ['has_nationality', 'สัญชาติ'], ['payment_method_ticked', 'วิธีชำระเงิน'], ['guest_signed', 'ลายเซ็นแขก']].filter(([k]) => !c[k]).map(([, t]) => t);
    add('C', 'C7', miss.length ? 'warn' : 'pass', `${tag}: กรอกช่องบังคับครบ`, miss.length ? 'ขาด: ' + miss.join(', ') : 'ครบ');
  }

  PID = null;
  // ---------- D: rooms and housekeeping ----------
  const md = R.maid && R.maid[0], dp = R.departure && R.departure[0], ar = R.arrival && R.arrival[0];
  const cl = R.cityledger && R.cityledger[0];
  if (cl) {
    const sum = cl.rows.reduce((t, r) => t + r.amt, 0);
    add('B', 'CL1', eq(sum, cl.grand) ? 'pass' : 'warn', 'City Ledger: ผลรวมรายห้อง = Grand Total', `${cl.rows.length} ห้อง รวม ${fmt(sum)} · Grand Total ${fmt(cl.grand)}`);
    const non = cl.rows.filter(r => !r.ota);
    const rej = F.clPolicy === 'reject';
    add('B', 'CL2', non.length ? (rej ? 'warn' : 'info') : 'pass', rej ? 'City Ledger ต้องเป็น OTA เท่านั้น' : 'City Ledger แยกตาม OTA', non.length ? `${rej ? 'ตั้งค่าไม่รับ City Ledger ที่ไม่ใช่ OTA · ' : ''}OTA ${cl.rows.length - non.length} ห้อง · ไม่ใช่ OTA: ${non.map(r => `ห้อง ${r.room} ${fmt(-r.amt)}`).join(', ')}` : `ครบ ${cl.rows.length} ห้อง`);
    if (daily) {
      if (daily.date !== cl.date) add('B', 'CL3', 'na', 'City Ledger ตรงกับ Daily Income (306)', `City Ledger วันที่ ${cl.date} แต่ Daily Income วันที่ ${daily.date}`);
      else add('B', 'CL3', eq(-cl.grand, daily.codes['306']?.amt) ? 'pass' : 'warn', 'City Ledger ตรงกับ Daily Income (306)', `City Ledger ${fmt(-cl.grand)} · Daily Income ${fmt(daily.codes['306']?.amt)}`);
    }
    if (dp && dp.date === cl.date) {
      const out = cl.rows.filter(r => /^\d/.test(r.room) || /^PHU/.test(r.room)).filter(r => !dp.rooms.includes(r.room)).map(r => r.room);
      add('B', 'CL4', out.length ? 'info' : 'pass', 'ห้องที่ลง City Ledger อยู่ใน Expected Departure', out.length ? `ไม่อยู่ใน Departure: ${out.join(', ')}` : `ครบ ${cl.rows.length} ห้อง`);
    }
  }
  if (md) {
    const byRoom = {}; for (const r of md.rows) (byRoom[r.room] = byRoom[r.room] || []).push(r);
    const dps = dp || (F.storedDep && F.storedDep.date === md.date ? F.storedDep : null);
    if (dps) {
      if (dps.date !== md.date) add('D', 'D1', 'na', 'ห้องเช็กเอาต์ถูกทำความสะอาด', `Departure วันที่ ${dps.date} แต่รายงานแม่บ้านวันที่ ${md.date}`);
      else { const miss = dps.rooms.filter(r => !(byRoom[r] || []).some(x => x.to === 'VC'));
        add('D', 'D1', miss.length ? 'warn' : 'pass', `ห้องเช็กเอาต์ถูกทำความสะอาด (VD → VC)${dp ? '' : ' · Departure จากกะดึก'}`, miss.length ? `${miss.length} ห้องยังไม่มีรายการ: ${miss.join(', ')}` : `ครบ ${dps.rooms.length} ห้อง`); }
    }
    let arrRooms = null, src = '';
    if (ar && ar.date === md.date) { arrRooms = ar.rows.filter(r => r.room).map(r => r.room); src = 'Expected Arrival'; }
    else if (ih && ih.date === md.date) { arrRooms = ih.rooms.filter(r => r.arr === md.date && !isHouse(r.room)).map(r => r.room); src = 'Guest In House (แขกเข้าวันนี้)'; }
    if (arrRooms) {
      const ok = arrRooms.filter(r => (byRoom[r] || []).some(x => x.to === 'AC' || x.to === 'VC'));
      const none = arrRooms.filter(r => !ok.includes(r));
      add('D', 'D2', 'pass', `ห้องที่แขกเข้าใหม่สะอาดก่อนเข้า (${src})`, `${ok.length} จาก ${arrRooms.length} ห้องมีรายการ AC/VC`);
      if (none.length) add('D', 'D3', 'info', 'ห้องที่แขกเข้าแต่ไม่มีรายการทำห้องวันนี้', `${none.join(', ')} · อาจสะอาดค้างจากวันก่อน ตรวจได้เมื่อมีรายงานแม่บ้านวันก่อน`);
      for (const ph of cards) { PID = ph.id; const c = ph.data.registration_card || {}; const ct = tmin(c.arrival_time); const cl = (byRoom[c.room] || []).filter(x => x.to === 'AC' || x.to === 'VC');
        if (ct != null && ct >= 300 && cl.length && cl.every(x => tmin(x.time) > ct)) add('D', 'D2', 'warn', `ห้อง ${c.room}: แขกเข้าก่อนห้องสะอาด`, `เช็กอินจริง ${c.arrival_time} (ร.ร.3) · ห้องสะอาด ${cl.map(x => x.time).join(', ')}`); }
      PID = null;
    }
    const unins = md.rows.filter(r => !r.inspected); add('D', 'D5', unins.length ? 'warn' : 'pass', 'ทุกห้องมีผู้ตรวจจากฟร้อนท์', unins.length ? unins.map(r => r.room).join(', ') : `ครบ ${md.rows.length} รายการ`);
    if (ih && ih.date === md.date) { const stay = ih.rooms.filter(r => r.arr !== md.date && !isHouse(r.room) && !byRoom[r.room]).map(r => r.room);
      if (stay.length) add('D', 'D6', 'info', 'ห้องพักต่อที่ไม่ได้ทำ service', `${stay.length} ห้อง (ทำตามที่แขกแจ้ง): ${stay.join(', ')}`); }
    const dup = Object.entries(byRoom).filter(([, v]) => v.length > 1).map(([k]) => k); if (dup.length) add('D', 'D7', 'info', 'ห้องที่ทำซ้ำในวันเดียวกัน', dup.join(', '));
  }
  const rt = R.transfer && R.transfer[0];
  if (rt) {
    if (rt.total != null) add('D', 'RT0', rt.total === rt.rows.length ? 'pass' : 'warn', 'Room Transfer อ่านครบทุกรายการ', `อ่านได้ ${rt.rows.length} · ในรายงาน ${rt.total}`);
    const rate = rt.rows.filter(r => !eq(r.fromRate, r.toRate));
    add('D', 'RT1', rate.length ? 'warn' : 'pass', 'ย้ายห้องแล้วราคาห้องเท่าเดิม', rate.length ? rate.map(r => `${r.doc} ${r.from}→${r.to} ${fmt(r.fromRate)}→${fmt(r.toRate)}`).join(', ') : `ครบ ${rt.rows.length} รายการ`);
    const typ = rt.rows.filter(r => r.fromType !== r.toType);
    if (typ.length) add('D', 'RT2', 'info', 'ย้ายห้องแล้วประเภทห้องเปลี่ยน', typ.map(r => `${r.from} ${r.fromType} → ${r.to} ${r.toType}`).join(', '));
    const noAp = rt.rows.filter(r => !r.approved);
    add('D', 'RT3', noAp.length ? 'warn' : 'pass', 'การย้ายห้องมีผู้อนุมัติ', noAp.length ? noAp.map(r => r.doc).join(', ') : `ครบ ${rt.rows.length} รายการ`);
    if (ih) {
      const final = rt.rows.filter((r, i) => !rt.rows.slice(i + 1).some(x => x.from === r.to && x.name === r.name));
      const bad = final.filter(r => !ih.rooms.some(x => x.room === r.to && x.type === r.toType));
      add('D', 'RT4', bad.length ? 'warn' : 'pass', 'ห้องปลายทางตรงกับ Guest In House', bad.length ? bad.map(r => `${r.doc}: ห้อง ${r.to} ${r.toType} ไม่พบใน In House`).join(', ') : `${final.length} ห้องปลายทางอยู่ใน In House ถูกห้องและประเภท`);
    }
  }
  if (ar) { const wait = ar.rows.filter(r => !r.room); if (wait.length) add('D', 'D4', 'info', 'Arrival ที่รอจัดห้อง', wait.map(r => `${r.rr} (${r.type})`).join(', ')); }

  // ---------- E: keys ----------
  // counter keys = all rooms (120) - rooms with in-house guests (from Guest In House); out-of-order rooms keep their key at the counter
  const total = 120, keysTyped = F.keys !== '' && F.keys != null;
  const occ = ih ? ih.rooms.filter(r => !isHouse(r.room)).length : null;
  if (!keysTyped || occ == null) add('E', 'E1', 'na', 'กุญแจที่เคาน์เตอร์', !keysTyped ? 'ยังไม่ได้กรอกจำนวนกุญแจที่นับได้' : 'ต้องส่ง Guest In House (กะดึก) จึงจะคำนวณกุญแจที่ควรมีได้');
  else {
    const exp = total - occ, k = +F.keys, how = `${total} − ${occ} ห้องที่มีแขก (Guest In House)`;
    if (k === exp) add('E', 'E1', 'pass', 'กุญแจที่เคาน์เตอร์ครบ', `นับได้ ${k} = ${how}`);
    else if (k < exp) add('E', 'E2', 'warn', `กุญแจขาด ${exp - k} ดอก`, `นับได้ ${k} · ควรมี ${exp} (${how}) · ถ้าช่างยืมหรือเป็นมาสเตอร์ ให้ใส่เหตุผลแล้วปิดแบบมีหมายเหตุ${dp ? ` · เริ่มตามจากห้องที่เช็กเอาต์วันนี้: ${dp.rooms.filter(r => !ih.rooms.some(x => x.room === r && x.dep !== dp.date)).slice(0, 20).join(', ')}` : ''}`);
    else add('E', 'E3', 'info', `กุญแจเกิน ${k - exp} ดอก`, `นับได้ ${k} · ควรมี ${exp} (${how}) · แขกที่ยังพักอาจฝากกุญแจไว้`);
  }

  if (F.closer && F.receiver && F.closer.trim() === F.receiver.trim() && !F.single) add('A', 'S1', 'warn', 'คนปิดกับคนรับเวรเป็นคนเดียวกัน', 'ติ๊ก "มีคนเดียวในกะ" ถ้าเป็นแบบนั้นจริง');
  for (const o of out) if (o.level === 'warn') {
    const base = CAUSES[o.id] || CAUSES[o.id.replace(/\..*/, '')] || (o.causes ? [] : ['กรอกหรือพิมพ์ผิด', 'ไฟล์คนละวันหรือคนละกะ', 'AI หรือระบบอ่านเอกสารผิด ให้ดูเอกสารจริง']);
    o.causes = [...new Set([...(o.causes || []), ...base])].slice(0, 5);
  }
  return out;
}
if (typeof module !== 'undefined') module.exports = { runChecks, nameScore };
