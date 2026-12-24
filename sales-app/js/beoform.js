/* Luck Swan Sales — รายละเอียดฟังก์ชัน: the hotel's "Banquet Function Event" form for a function sheet.
 * Every field starts from the quote and the sheet; anything typed in is kept on the sheet (b.fn) and prints
 * on A4 landscape like the paper form. */
(function (g) {
  'use strict';
  const { U, App, Store } = g, D = g.DATA, H = U.esc;

  const curB = () => Store.db.beos.find(b => b.id === App.state.params[0]);
  // editing the function sheet (its "แก้ไขข้อมูล" tab, extra details, Function No.) is for admins, sales managers and sales staff
  const canEdit = () => !!App.salesRole();
  const nl = t => H(t || '').replace(/\n/g, '<br>');
  const money = v => U.n(Math.round(Number(v) || 0));

  // the hotel a sheet belongs to: its quotation's property (a boutique event is the boutique's, not the resort's)
  const siteOfB = b => { const q = b && App.beoQuote(b); return q ? App.siteOfQ(q) : App.site(); };
  // Function No. per hotel (owner, 1 Dec 2026): RS (resort), BT (boutique), MI (Manee Inn) + number/2-digit Buddhist year,
  // each hotel counting on from its own highest number this year
  const FN_PRE = { resort: 'RS', boutique: 'BT', maneein: 'MI' };
  // a number given with another hotel's letters (e.g. RS on a boutique sheet, issued before 1 Dec 2026): that hotel, else null
  const noOther = no => { const m = /^\s*([A-Z]{2})\s*\d/i.exec(no || ''), own = FN_PRE[siteOfB(curB())]; if (!m || !own || m[1].toUpperCase() === own) return null; const k = Object.keys(FN_PRE).find(x => FN_PRE[x] === m[1].toUpperCase()); return k || null; };
  function nextNo(site) {
    const pre = FN_PRE[site || siteOfB(curB())] || 'RS', yy = String(U.be(U.d(U.today()).getFullYear())).slice(-2);
    const re = new RegExp('^' + pre + '\\s*(\\d+)\\s*\\/\\s*(\\d{2})$', 'i');
    const max = Store.db.beos.reduce((m, b) => { const r = re.exec((b.fn && b.fn.no) || ''); return r && r[2] === yy ? Math.max(m, Number(r[1])) : m; }, 0);
    return pre + (max + 1) + '/' + yy;
  }

  /* ---------- stays: each room line of the quote is one block on the sheet (as on the old paper form) ---------- */
  const STAY_MAX = 20, STAY_KEYS = ['checkin', 'checkout', 'roomType', 'roomQty'];
  function staysOf(q, rooms) {
    const st = rooms.map((it, i) => { const ci = it.ci || q.start, n = Math.max(1, Number(it.q2) || 1); return { ci, n, co: U.addDays(ci, n), lines: [it], i }; });
    st.sort((a, b) => a.ci.localeCompare(b.ci) || a.i - b.i);
    // more lines than blocks: the rest go into the last block
    if (st.length > STAY_MAX) { const last = st[STAY_MAX - 1]; for (const g of st.slice(STAY_MAX)) last.lines.push(g.lines[0]); }
    return st.slice(0, STAY_MAX);
  }
  const stayKey = (k, i) => k + (i ? String(i + 1) : '');
  // saved before the split (old room boxes typed over, no block boxes, no stayV mark) → keep one block as typed
  const legacyStays = f => !f.stayV && STAY_KEYS.some(k => f[k] != null) && !Object.keys(f).some(k => /^(checkin|checkout|roomType|roomQty)\d+$/.test(k));
  const STAY_EDIT = Array.from({ length: STAY_MAX }, (_, i) => STAY_KEYS.map(k => stayKey(k, i))).flat();

  /* ---------- values taken from the quote and the function sheet ---------- */
  function auto(b, q) {
    const c = App.calc(q), meet = q.items.filter(i => i.sec === 'meet'), food = q.items.filter(i => i.sec === 'food'), rooms = q.items.filter(i => i.sec === 'room');
    const ven = App.beoVenue(b, q), room = ven.room || D.MEETING_ROOMS.find(r => meet.some(i => i.ref === r.id));
    const times = q.items.flatMap(i => i.sched || []).filter(s => s.start);
    const t0 = times.map(s => s.start).sort()[0], t1 = times.map(s => s.end || s.start).sort().slice(-1)[0];
    const layout = ven.layout || (meet.find(i => i.layout) || {}).layout;
    const isParty = layout === 'banquet' || layout === 'cocktail' || food.some(i => (D.FOOD.find(f => f.id === i.ref) || {}).cat === 'gala');
    const dept = id => ((b.depts || {})[id] || {}).items || [];
    const unitTxt = i => i.u1 || 'ท่าน';
    // menu: one block per food line, titled by its serving time
    // dishes picked on the function sheet's kitchen card (b.menuPicks, owner 24 Dec 2026) come before the quote's own picks
    const mp = b.menuPicks || {}, mpLines = m => D.pickLines(m);
    const menu = food.map(i => {
      const f = D.FOOD.find(x => x.id === i.ref), s = (i.sched || [])[0], k = mp[i.ref];
      // a menu the customer picked dishes from lists what was picked (and the note to the kitchen), not the menu's summary
      const dishes = k ? mpLines(k) : i.pick || i.pickNote ? D.pickLines(i) : f && Array.isArray(f.items) ? f.items.map(D.itemText).filter(Boolean) : [];
      if (i.tbl) dishes.unshift(`${i.tbl.pax} ท่าน · ${i.q1} โต๊ะ`);
      return { time: s ? s.start + (s.end ? ' - ' + s.end : '') + 'น.' : '', title: i.name, items: dishes.join('\n') };
    });
    // a menu picked on the kitchen card that is not on the quotation gets its own column
    Object.keys(mp).filter(id => !food.some(i => i.ref === id)).forEach(id => { const f = D.FOOD.find(x => x.id === id), k = mp[id], l = D.pickLines(k);
      if (f && l.length) menu.push({ time: '', title: f.name + (k.qty ? ' · ' + k.qty + ' ' + (k.unit || 'ท่าน') : ''), items: l.join('\n') }); });
    const cost = q.items.filter(i => U.lineTotal(i)).map(i => `${i.name} ${money(i.price)} × ${i.q1}${i.tbl ? ' โต๊ะ' + (U.tblExtra(i) ? ' + ' + U.tblExtra(i) + ' ท่าน × ' + money(i.tbl.ex) : '') : ''}${i.q2 != null && i.q2 !== '' ? ' × ' + i.q2 : ''} = ${money(U.lineTotal(i))} บาท`);
    if (c.credit) cost.push(`หักค่าห้องประชุมด้วยค่าอาหาร −${money(c.credit)} บาท${c.roomFree ? ' (ห้องประชุมฟรี)' : ''}`);
    if (c.disc) cost.push(`ส่วนลด −${money(c.disc)} บาท`);
    if (c.svc) cost.push(`ค่าบริการ 10% ${money(c.svc)} บาท`);
    if (c.vat) cost.push(`VAT 7% ${money(c.vat)} บาท`);
    const sched = Object.entries(b.schedule || {}).flatMap(([d, rows]) => rows.slice().sort((a, x) => a.time.localeCompare(x.time)).map(r => (Object.keys(b.schedule).length > 1 ? 'วันที่ ' + d + ' ' : '') + r.time + ' ' + r.task));
    const owner = Store.db.users.find(u => u.id === q.owner);
    const stays = staysOf(q, rooms), sk = i => i ? String(i + 1) : '';
    const stayVals = {}; stays.forEach((g, i) => Object.assign(stayVals, { ['checkin' + sk(i)]: U.fmtD(g.ci), ['checkout' + sk(i)]: U.fmtD(g.co) + ' (' + g.n + ' คืน)', ['roomType' + sk(i)]: g.lines.map(l => l.name).join('\n'), ['roomQty' + sk(i)]: g.lines.map(l => l.q1 + ' ห้อง').join('\n') }));
    return {
      no: '', issued: U.today(), org: q.clientFull || q.client || '', coord: [q.contact, q.phone].filter(Boolean).join(' '), quote: (q._parts || [q]).map(x => x.id).join(', '),
      date: U.fmtRange(q.start, q.end, { long: true }),
      venue: [isParty ? 'งานเลี้ยง' : 'ประชุม', room ? '@' + (room.th || room.name).replace(/^ห้อง/, '') : '', t0 ? t0 + 'น. - ' + t1 + 'น.' : ''].filter(Boolean).join(' '),
      // ประเภทงาน: the type of event and who comes, as picked on the function sheet (else meeting / party from the quote; see values())
      type: (t => t.kinds.length || t.guests.length ? [t.kinds.join(' + '), t.guests.join(' และ ')].filter(Boolean).join('\n') : isParty ? 'งานเลี้ยง' : 'ประชุม / สัมมนา')(App.beoTagNames ? App.beoTagNames(b) : { kinds: [], guests: [] }),
      pax: b.confirmPax || (q.pax + ' ท่าน'),
      pricing: q.items.filter(i => i.sec !== 'room' && i.price).map(i => `${i.name}@${money(i.price)}/${unitTxt(i)}`).join('\n'),
      layout: dept('banquet').map(x => markLine(x, '- ')).join('\n'),
      fyi: [b.note, ...sched].filter(Boolean).join('\n'),
      stage: '', vinyl: '',
      menu, kitchen: dept('kitchen').join('\n'),
      hk: dept('hk').join('\n'), av: dept('av').map(x => markLine(x, '/ ')).join('\n'),
      total: money(c.net) + ' บาท', cost: cost.join('\n'), bill: 'แจ้งภายหลัง',
      checkin: '-', checkout: '-', roomType: '-', roomQty: '-', ...stayVals,
      // the earlier one-box version (all rooms in one row), kept for sheets whose room boxes were typed over before the split
      _legacy: { checkin: rooms.length ? U.fmtD(q.start) : '-', checkout: rooms.length ? U.fmtD(U.addDays(q.end, 1)) : '-', roomType: rooms.length ? rooms.map(i => i.name).join('\n') : '-', roomQty: rooms.length ? rooms.map(i => i.q1 + ' ห้อง × ' + (i.q2 || 1) + ' คืน').join('\n') : '-' },
      front: rooms.length ? dept('front').join('\n') : '** ไม่มีห้องพัก **',
      by: owner ? owner.name : '', byTitle: 'Sales and Marketing', bySig: owner && owner.sig ? owner.sig : '',
      appr: (g.Approval.signoff(b) || {}).byName || '', apprTitle: (so => so && so.at ? 'อนุมัติ ' + U.fmtD(so.at.slice(0, 10)) : '')(g.Approval.signoff(b))
    };
  }
  // the sheet boxes fed by a department card (two-way: editing either one changes both) and the mark before each line
  const DEPT_BOX = { layout: ['banquet', '- '], kitchen: ['kitchen', ''], hk: ['hk', ''], av: ['av', '/ '], front: ['front', ''] };
  const markLine = (x, m) => !m || x.startsWith(m.trim()) ? x : m + x; // a line that already starts with the mark keeps one
  const boxToItems = (text, m) => String(text || '').split('\n').map(x => x.trim()).filter(Boolean).map(x => m && x.startsWith(m.trim()) ? x.slice(m.trim().length).trim() : x).filter(Boolean);
  App.DEPT_BOX = DEPT_BOX;
  // what shows: typed-in value if there is one, else the value from the system
  function values(b, q) {
    const a = auto(b, q), f = b.fn || {}, v = {};
    for (const k of Object.keys(a)) if (k !== '_legacy') v[k] = f[k] != null && !DEPT_BOX[k] ? f[k] : a[k];
    for (const k of STAY_EDIT) if (!(k in a) && f[k] != null) v[k] = f[k];
    // ประเภทงาน follows the attendee / event-type picks on the function sheet whenever there are any (over text typed earlier)
    const tg = App.beoTagNames ? App.beoTagNames(b) : { kinds: [], guests: [] };
    if (tg.kinds.length || tg.guests.length) v.type = a.type;
    v.menu = Array.isArray(f.menu) ? f.menu : a.menu;
    v.split = f.split || {}; // cells divided with “วาดตาราง”: { field: node }, node = { o:1 } | { text } | { d:'v'|'h', at, a, b }
    v.rich = f.rich || {}; // formatted copies of fields where only part of the text is styled
    v.sty = f.sty || {}; // text style per field (size, colour, weight…) from the edit toolbar
    v.more = f.more || {}; // lines added inside a cell with its corner "+": { field: [{ t: 'h'|'d', text }] }
    v.appr = a.appr; v.apprTitle = a.apprTitle; // always the real sign-off
    // the signature over ออกโดย (owner, 10 Dec 2026): the quotation owner's unless this sheet removed it ('') or has its own
    v.bySigAuto = a.bySig; if (f.sig !== undefined) v.bySig = f.sig;
    v.stageImgs = Array.isArray(f.stageImgs) ? f.stageImgs : []; // pictures of the stage sign / banner, under its text
    // room blocks: a sheet whose room boxes were typed over before the split keeps one block, as it was typed
    if (legacyStays(f)) { for (const k of STAY_KEYS) v[k] = f[k] != null ? f[k] : a._legacy[k]; v.stays = 1; }
    else v.stays = Math.max(1, ...Array.from({ length: STAY_MAX }, (_, i) => STAY_KEYS.some(k => a[stayKey(k, i)] != null || f[stayKey(k, i)] != null) ? i + 1 : 0));
    return { v, a };
  }

  /* ---------- extra details added with "+" (b.fn.extra) ---------- */
  const XSEC = [['event', 'ข้อมูลงาน'], ['banquet', 'แผนกจัดเลี้ยง / ห้องอาหาร'], ['hk', 'แผนกแม่บ้าน'], ['av', 'แผนกช่างเครื่องเสียง'], ['acc', 'แผนกบัญชี / การเงิน'], ['front', 'แผนกต้อนรับ'], ['other', 'รายละเอียดเพิ่มเติม']];
  const xName = k => (XSEC.find(x => x[0] === k) || XSEC[XSEC.length - 1])[1];

  /* ---------- text styles (edit toolbar): { sz, c, b, w, i, u, al } per box ---------- */
  const PT = [8, 9, 10, 11, 12, 14, 16, 18, 20, 22, 24, 26, 28, 36, 48, 72]; // font sizes in points, like Word
  const SIZES = { s: '.85em', l: '1.25em', xl: '1.6em' }; // older named sizes, still shown if saved
  const COLORS = { k: ['ดำ', '#111111'], r: ['แดง', '#b3262e'], b: ['น้ำเงิน', '#1d4ed8'], g: ['เขียว', '#127a6e'], o: ['ส้ม', '#c2410c'], y: ['ทอง', '#a16207'], p: ['ม่วง', '#7e22ce'], s: ['เทา', '#6b7280'] };
  const ALIGN = { l: 'left', c: 'center', r: 'right' };
  function css(st) {
    if (!st) return '';
    const o = [];
    if (PT.includes(st.pt)) o.push('font-size:' + st.pt + 'pt'); else if (SIZES[st.sz]) o.push('font-size:' + SIZES[st.sz]);
    if (COLORS[st.c]) o.push('color:' + COLORS[st.c][1]);
    if (st.b) o.push('font-weight:600'); else if (st.w) o.push('font-weight:300');
    if (st.i) o.push('font-style:italic');
    if (st.u) o.push('text-decoration:underline');
    if (ALIGN[st.al]) o.push('text-align:' + ALIGN[st.al]);
    return o.join(';');
  }
  const sa = st => { const c = css(st); return c ? ` style="${c}"` : ''; };
  const wrapS = (st, html, tag = 'div') => css(st) ? `<${tag}${sa(st)}>${html}</${tag}>` : html;

  /* ---------- part-of-the-text styling ----------
   * A box can hold <span style> runs for the bit that was highlighted. Whatever is stored or typed is rebuilt
   * here from scratch: only text, line breaks and spans with the toolbar's own sizes/colours/weights survive. */
  const HEX = Object.values(COLORS).map(c => c[1]);
  const rgbHex = c => { const m = /^rgb\((\d+),\s*(\d+),\s*(\d+)\)$/.exec(c || ''); return m ? '#' + m.slice(1).map(n => Number(n).toString(16).padStart(2, '0')).join('') : String(c || '').toLowerCase(); };
  function runCss(el) {
    const s = el.style || {}, o = [], tag = el.nodeName;
    const pt = /^(\d+)pt$/.exec(s.fontSize || ''); if (pt && PT.includes(Number(pt[1]))) o.push('font-size:' + pt[1] + 'pt');
    const c = rgbHex(s.color); if (HEX.includes(c)) o.push('color:' + c);
    const w = tag === 'B' || tag === 'STRONG' ? '600' : String(s.fontWeight || ''); if (w === '300' || w === '400') o.push('font-weight:' + w); else if (w === '600' || w === '700' || w === 'bold') o.push('font-weight:600');
    const fs = tag === 'I' || tag === 'EM' ? 'italic' : s.fontStyle; if (fs === 'italic' || fs === 'normal') o.push('font-style:' + fs);
    const td = tag === 'U' ? 'underline' : (s.textDecorationLine || s.textDecoration || ''); if (/underline/.test(td)) o.push('text-decoration:underline'); else if (/^none/.test(td)) o.push('text-decoration:none');
    return o.join(';');
  }
  function walk(node, out) {
    node.childNodes.forEach(c => {
      if (c.nodeType === 3) { const t = c.nodeValue.replace(/\u00a0/g, ' ').replace(/\r/g, ''); out.h += H(t).replace(/\n/g, '<br>'); out.t += t; return; }
      if (c.nodeType !== 1 || /^(SCRIPT|STYLE|TEMPLATE|NOSCRIPT|IFRAME|OBJECT|SVG|MATH|TEXTAREA|SELECT|TITLE)$/i.test(c.nodeName)) return;
      if (c.nodeName === 'BR') { out.h += '<br>'; out.t += '\n'; return; }
      if (/^(DIV|P)$/.test(c.nodeName) && out.t && !out.t.endsWith('\n')) { out.h += '<br>'; out.t += '\n'; }
      const st = /^(SPAN|B|STRONG|I|EM|U|FONT)$/.test(c.nodeName) ? runCss(c) : '';
      if (st) out.h += `<span style="${st}">`;
      walk(c, out);
      if (st) out.h += '</span>';
    });
    return out;
  }
  const tpl = html => { const t = document.createElement('template'); t.innerHTML = html; return t.content; };
  const tidyText = t => t.replace(/\n+$/, '');
  const richSan = html => walk(tpl(html || ''), { h: '', t: '' }).h.replace(/(<br>)+$/, '');
  const richPlain = html => tidyText(walk(tpl(html || ''), { h: '', t: '' }).t);
  // stored formatting is used only while it still matches the text (the text may have changed since)
  const rtx = (text, rich, dash = '') => rich && richPlain(rich) === String(text == null ? '' : text) && String(text) ? richSan(rich) : nl(text || dash);
  // an editable box on the sheet
  const ce = (attr, text, rich, ph, cls = '', st) => `<div class="fnf-in ${cls}" contenteditable="true" spellcheck="false" ${attr} data-ph="${H(ph)}"${sa(st)}>${rtx(text, rich)}</div>`;

  /* ---------- “วาดตาราง”: dividing a cell into smaller cells, like Word's Draw Table ----------
   * A cell's tree: a leaf is the cell's original content ({ o: 1 }) or a new cell ({ text }); a split holds two parts
   * side by side (d:'v', the first part is `at`% wide) or one above the other (d:'h'). Paths are strings of a/b. */
  const nodeAt = (n, path) => { for (const c of path) { if (!n || !n.d) return null; n = n[c]; } return n || null; };
  const hasOrig = n => !!n && (n.o ? true : !!n.d && (hasOrig(n.a) || hasOrig(n.b)));
  const hasText = n => !!n && (n.d ? hasText(n.a) || hasText(n.b) : !n.o && !!String(n.text || '').trim());
  function cleanSplit(n, depth = 0) { // rebuilt on every render/save: only the shapes above, at most 6 levels deep
    if (!n || typeof n !== 'object') return null;
    if (n.d === 'v' || n.d === 'h') {
      if (depth >= 6) return { o: 1 };
      const a = cleanSplit(n.a, depth + 1), b = cleanSplit(n.b, depth + 1);
      if (!a || !b) return a || b;
      return { d: n.d, at: Math.max(10, Math.min(90, Math.round(Number(n.at) || 50))), a, b };
    }
    if (n.o) return { o: 1 };
    const leaf = { text: String(n.text || '').slice(0, 2000) };
    if (n.rich) leaf.rich = String(n.rich); if (n.sty && typeof n.sty === 'object') leaf.sty = n.sty;
    return leaf;
  }

  /* ---------- the paper form ----------
   * ed = the system values while editing: every value cell becomes a box you type into, right on the sheet */
  function paper(v, extra = [], ed = null) {
    // pictures of the stage sign / banner (ป้ายข้อความบนเวที), under the text; added and removed in the edit tab
    const stagePics = () => {
      const l = v.stageImgs || []; if (!l.length && !ed) return '';
      return `<div class="fnf-imgs">${l.map((u, i) => `<span class="fnf-img"><img src="${H(u)}" alt="ป้ายบนเวที ${i + 1}">${ed ? `<button type="button" class="fnf-rv red fnf-imgx no-print" data-act="fnStageImgDel" data-i="${i}" title="ลบรูป" aria-label="ลบรูป">✕</button>` : ''}</span>`).join('')}
        ${ed && l.length < 4 ? '<button type="button" class="fnf-add no-print" data-act="fnStageImg">+ ใส่รูปป้าย</button>' : ''}</div>`;
    };
    // lines added inside a cell (heading or detail) + the cell's corner "+" that adds them
    const more = (key, list = []) => ed
      ? list.map((it, j) => `<div class="fnf-ed fnf-more${it.t === 'h' ? ' fnf-hbar' : ''}"><button class="fnf-rv red" data-act="fnDCDel" data-key="${key}" data-j="${j}" title="ลบบรรทัดนี้">✕</button>${ce(`data-input="fnDC" data-key="${key}" data-j="${j}"`, it.text, it.rich, it.t === 'h' ? 'หัวข้อ' : 'รายละเอียดข้อมูล', it.t === 'h' ? 'b' : '', it.sty)}</div>`).join('')
        + `<button class="fnf-cplus" data-act="fnCPlus" data-key="${key}" title="เพิ่มหัวข้อ หรือ รายละเอียดข้อมูลในช่องนี้">＋</button>`
      : list.filter(it => (it.text || '').trim()).map(it => `<div class="${it.t === 'h' ? 'fnf-mh2' : 'fnf-md'}"${sa(it.sty)}>${rtx(it.text, it.rich)}</div>`).join('');
    const mv = v.more || {}, sty = v.sty || {}, rich = v.rich || {};
    const T = (k, dash = '', ph = '', plus = true) => {
      if (!ed) return wrapS(sty[k], rtx(v[k], rich[k], dash)) + (plus ? more(k, mv[k]) : '');
      const val = v[k] == null ? '' : String(v[k]), rv = ed[k] != null && val !== String(ed[k]);
      return `<div class="fnf-ed${plus ? ' fnf-cell' : ''}">${rv ? `<button class="fnf-rv" data-act="fnDRv" data-k="${k}" title="ใช้ค่าจากระบบ">↺</button>` : ''}${ce(`data-input="fnD" data-k="${k}" aria-label="${H(ph || k)}"`, val, rich[k], ph, '', sty[k])}${plus ? more(k, mv[k]) : ''}</div>`;
    };
    // a value cell of the form; when it has been divided, its parts are drawn inside it
    const splitOf = key => { const m = /^(menu|x)\.(\d+)$/.exec(key), o = m ? (m[1] === 'menu' ? v.menu : extra)[Number(m[2])] : null; return cleanSplit(m ? o && o.split : (v.split || {})[key]); };
    const da = (key, path) => ed ? ` data-cell="${key}" data-path="${path}"` : '';
    const spHtml = (key, n, orig, path, top) => {
      if (!n.d) return `<div class="fnf-lf"${da(key, path)}>${n.o ? orig : ed ? ce(`data-input="fnDS" data-key="${key}" data-path="${path}"`, n.text, n.rich, 'พิมพ์ข้อความ', '', n.sty) : wrapS(n.sty, rtx(n.text, n.rich))}</div>`;
      const A = spHtml(key, n.a, orig, path + 'a'), B = spHtml(key, n.b, orig, path + 'b');
      const line = `<i class="fnf-spl ${n.d}"${n.d === 'v' ? ` style="left:${n.at}%"` : ''}${da(key, path)}></i>`;
      if (n.d === 'v') return `<div class="fnf-sp v${top ? ' top' : ''}"><div class="fnf-c" style="flex:0 0 ${n.at}%">${A}</div><div class="fnf-c" style="flex:1 1 0">${B}</div>${top ? '' : line}</div>${top ? line : ''}`;
      return `<div class="fnf-sp h${top ? ' top' : ''}"><div class="fnf-c">${A}</div><div class="fnf-c hb">${line}${B}</div></div>`;
    };
    const tdc = (key, cls, inner, span = 1) => {
      const n = splitOf(key);
      return `<td class="${cls}${n ? ' fnf-hasp' : ''}"${span > 1 ? ` colspan="${span}"` : ''}${da(key, '')}>${n ? spHtml(key, n, inner, '', true) : inner}</td>`;
    };
    const cell = (k, cls = '', dash = '', ph = '') => tdc(k, cls, T(k, dash, ph));
    const box = (attr, val, ph, cls = '', st, rc) => ce(attr, val, rc, ph, cls, st);
    const xs = k => extra.map((x, i) => Object.assign({ i }, x)).filter(x => (XSEC.some(s => s[0] === x.sec) ? x.sec : 'other') === k);
    const xdel = x => `<button class="fnf-rv red" data-act="fnDXDel" data-i="${x.i}" title="ลบรายการนี้">✕</button>`;
    const xst = (x, k) => (x.sty || {})[k], xr = (x, k) => (x.rich || {})[k];
    const xth = x => ed ? `<th><div class="fnf-ed">${xdel(x)}${box(`data-input="fnDX" data-i="${x.i}" data-k="label"`, x.label, 'หัวข้อ', '', xst(x, 'label'), xr(x, 'label'))}</div></th>`
      : `<th>${wrapS(xst(x, 'label'), rtx(x.label, xr(x, 'label')) + (x.label ? ' :' : ''), 'span')}</th>`;
    const xtd = (x, span = 1) => tdc('x.' + x.i, '', ed ? `<div class="fnf-ed fnf-cell">${box(`data-input="fnDX" data-i="${x.i}" data-k="text"`, x.text, 'รายละเอียด', '', xst(x, 'text'), xr(x, 'text'))}${more('x.' + x.i, x.more)}</div>` : wrapS(xst(x, 'text'), rtx(x.text, xr(x, 'text'))) + more('x.' + x.i, x.more), span);
    const xIn = k => xs(k).map(x => ed ? `<div class="fnf-x fnf-ed">${xdel(x)}${box(`data-input="fnDX" data-i="${x.i}" data-k="label"`, x.label, 'หัวข้อ', 'b', xst(x, 'label'), xr(x, 'label'))}${box(`data-input="fnDX" data-i="${x.i}" data-k="text"`, x.text, 'รายละเอียด', '', xst(x, 'text'), xr(x, 'text'))}</div>`
      : `<div class="fnf-x">${x.label ? `<b${sa(xst(x, 'label'))}>${rtx(x.label, xr(x, 'label'))} :</b> ` : ''}${wrapS(xst(x, 'text'), rtx(x.text, xr(x, 'text')), 'span')}</div>`).join('');
    const acc = xs('acc'), front = xs('front'), mc = Math.max(1, v.menu.length);
    // the front office's room blocks: Check-in / Check-out, then room type / number of rooms, once per stay
    const nst = Math.max(1, Number(v.stays) || 1);
    // room blocks: no lines inside a block, one line under each block (Check-in, Check-out, room, rooms, then the line)
    const stayRows = Array.from({ length: nst }, (_, i) => [`<th class="st st-l">Check-in :</th>${cell(stayKey('checkin', i), 'c st')}<th class="st">Check-out :</th>${cell(stayKey('checkout', i), 'c st st-r')}`, `<th class="st st-l st-b">ห้องพัก (ประเภท) :</th>${cell(stayKey('roomType', i), 'c st st-b')}<th class="st st-b">จำนวนห้อง :</th>${cell(stayKey('roomQty', i), 'c st st-r st-b')}`]).flat();
    // the accounting / money part is for admins, sales managers, sales staff and accounting; everyone else sees the front desk part alone
    // "สำหรับ Operation" shows them the operations copy too (what every other role sees)
    const showMoney = moneyRole() && fnUi().view !== 'ops';
    // "+" inside each section while editing: adds a heading + detail row shaped like the rows above it
    const add = sec => ed ? `<button class="fnf-add" data-act="fnDXAdd" data-sec="${sec}" title="เพิ่มหัวข้อ/ช่องข้อมูลในส่วนนี้">＋ เพิ่มช่อง</button>` : '';
    const addRow = (sec, span) => ed ? `<tr class="fnf-addrow"><td colspan="${span}">${add(sec)}</td></tr>` : '';
    const menuCols = v.menu.length ? v.menu.map((m, i) => ed
      ? tdc('menu.' + i, 'fnf-menu', `<div class="fnf-ed"><button class="fnf-rv red" data-act="fnDMDel" data-i="${i}" title="ลบช่วงนี้">✕</button>${box(`data-input="fnDM" data-i="${i}" data-k="time"`, m.time, 'ช่วงเวลา', 'b', (m.sty || {}).time, (m.rich || {}).time)}</div>${box(`data-input="fnDM" data-i="${i}" data-k="title"`, m.title, 'หัวข้อ', 'b', (m.sty || {}).title, (m.rich || {}).title)}${box(`data-input="fnDM" data-i="${i}" data-k="items"`, m.items, 'รายการอาหาร (บรรทัดละรายการ)', '', (m.sty || {}).items, (m.rich || {}).items)}<div class="fnf-ed fnf-cell">${more('menu.' + i, m.more)}</div>`)
      : tdc('menu.' + i, 'fnf-menu', `<div class="fnf-mt"${sa((m.sty || {}).time)}>${rtx(m.time, (m.rich || {}).time)}</div><div class="fnf-mh"${sa((m.sty || {}).title)}>${rtx(m.title, (m.rich || {}).title)}</div>${wrapS((m.sty || {}).items, rtx(m.items, (m.rich || {}).items))}${more('menu.' + i, m.more)}`)).join('') : '<td class="fnf-menu">-</td>';
    const kv = (k, ph) => ed ? `<span class="fnf-kvin">${T(k, '', ph, false)}</span>` : wrapS(sty[k], rtx(v[k], rich[k]), 'span');
    return `<div class="fnf-paper${ed ? ' editing' : ''}" id="fnPaper">
  <div class="fnf-head">
    ${(p => p.logo ? `<img src="${H(p.logo)}" alt="${H(p.name)}">` : App.propLogo(p, 'doc-word fnf-word'))(App.prop(siteOfB(curB())))}
    <div class="fnf-title"><b>${H(App.prop(siteOfB(curB())).th)}</b><br>Banquet Function Event</div>
    <table class="fnf-meta"><tr><th>Function No.</th><td class="fnf-no">${ed ? T('no', '', (FN_PRE[siteOfB(curB())] || 'RS') + '…/', false) + (!v.no ? `<button class="link xs" data-act="fnNo">ออกเลขอัตโนมัติ (${H(nextNo())})</button>` : '') : wrapS(sty.no, rtx(v.no, rich.no, '—'), 'span')}</td></tr><tr><th>วันที่ออกเอกสาร</th><td>${kv('issued', 'วันที่')}</td></tr><tr><th>Quotation No. :</th><td>${kv('quote', 'เลขใบเสนอราคา')}</td></tr></table>
  </div>
  <div class="fnf-org"><span><b>สำนักงาน/องค์กร :</b> ${kv('org', 'ชื่อสำนักงาน / องค์กร')}</span><span><b>ผู้ประสานงาน :</b> ${kv('coord', 'ชื่อ / เบอร์โทร')}</span></div>
  <table class="fnf-t">
    <tr><th>วันที่จัดงาน :</th>${cell('date', 'c')}<th>สถานที่จัดงาน :</th>${cell('venue', 'c')}<th>ประเภทงาน :</th>${cell('type', 'c')}</tr>
    <tr><th>จำนวนการันตี :</th>${cell('pax', 'c')}${tdc('pricing', 'c', T('pricing', '', 'ราคาต่อหน่วย (บรรทัดละรายการ)'), 4)}</tr>
    ${xs('event').map(x => `<tr>${xth(x)}${xtd(x, 5)}</tr>`).join('')}
    ${addRow('event', 6)}
  </table>
  <table class="fnf-t">
    <tr><th colspan="2" class="sec">แผนกจัดเลี้ยง / ห้องอาหาร</th><th colspan="${mc}" class="sec">เมนูอาหาร${ed ? ' <button class="link xs" data-act="fnDMAdd">+ เพิ่มช่วงเวลา</button>' : ''}</th></tr>
    <tr><th>รูปแบบการจัดห้อง :</th>${tdc('layout', '', T('layout', '', 'รูปแบบการจัดห้อง') + (v.fyi || ed ? `<div class="fnf-fyi"><b>FYI</b><br>${T('fyi', '', 'กำหนดการ / หมายเหตุ')}</div>` : ''))}${menuCols}</tr>
    <tr><th>ข้อความบนเวที :${v.vinyl || ed ? `<div class="fnf-small">${T('vinyl', '', 'ไวนิล / ป้าย')}</div>` : ''}</th>${tdc('stage', 'c', T('stage', (v.stageImgs || []).length ? '' : '-', 'ข้อความบนเวที') + stagePics())}${tdc('kitchen', 'fnf-small', v.kitchen || ed ? '<b>ครัว:</b> ' + T('kitchen', '', 'หมายเหตุครัว') : '', mc)}</tr>
    ${xs('banquet').map(x => `<tr>${xth(x)}${xtd(x, 1 + mc)}</tr>`).join('')}
    ${addRow('banquet', 2 + mc)}
  </table>
  <table class="fnf-t">
    <tr><th class="sec" style="width:50%">แผนกแม่บ้าน</th><th class="sec">แผนกช่างเครื่องเสียง</th></tr>
    <tr>${tdc('hk', 'c', T('hk', '-', 'แผนกแม่บ้าน') + xIn('hk') + add('hk'))}${tdc('av', '', T('av', '-', 'แผนกช่างเครื่องเสียง') + xIn('av') + add('av'))}</tr>
  </table>
  ${showMoney ? `<table class="fnf-t">
    <tr><th colspan="2" class="sec" style="width:50%">แผนกบัญชี / การเงิน</th><th colspan="4" class="sec">แผนกต้อนรับ</th></tr>
    <tr><th>ยอดรวม :</th>${tdc('total', 'c fnf-total', ed ? T('total') : wrapS(sty.total, rtx(v.total, rich.total), 'span'))}${stayRows[0]}</tr>
    <tr><th${stayRows.length > 2 ? ` rowspan="${stayRows.length - 1}"` : ''}>รายละเอียดค่าใช้จ่าย :</th>${stayRows.length > 2 ? cell('cost', 'c').replace('<td ', `<td rowspan="${stayRows.length - 1}" `) : cell('cost', 'c')}${stayRows[1]}</tr>
    ${stayRows.slice(2).map(r => `<tr>${r}</tr>`).join('')}
    <tr><th>ที่อยู่ออกบิล :</th>${cell('bill', 'c')}${tdc('front', 'c', T('front', '', 'หมายเหตุต้อนรับ'), 4)}</tr>
    ${Array.from({ length: Math.max(acc.length, front.length) }, (_, i) => `<tr>${acc[i] ? xth(acc[i]) + xtd(acc[i]) : '<td colspan="2"></td>'}${front[i] ? xth(front[i]) + xtd(front[i], 3) : '<td colspan="4"></td>'}</tr>`).join('')}
    ${ed ? `<tr class="fnf-addrow"><td colspan="2">${add('acc')}</td><td colspan="4">${add('front')}</td></tr>` : ''}
  </table>` : `<table class="fnf-t">
    <tr><th colspan="4" class="sec">แผนกต้อนรับ</th></tr>
    ${stayRows.map(r => `<tr>${r}</tr>`).join('')}
    <tr>${tdc('front', 'c', T('front', '', 'หมายเหตุต้อนรับ'), 4)}</tr>
    ${front.map(x => `<tr>${xth(x)}${xtd(x, 3)}</tr>`).join('')}
    ${ed ? `<tr class="fnf-addrow"><td colspan="4">${add('front')}</td></tr>` : ''}
  </table>`}
  ${xs('other').length || ed ? `<table class="fnf-t"><tr><th colspan="2" class="sec">รายละเอียดเพิ่มเติม</th></tr>${xs('other').map(x => `<tr>${xth(x)}${xtd(x)}</tr>`).join('')}${addRow('other', 2)}</table>` : ''}
  <div class="fnf-sign">
    <div><span>ออกโดย :</span>${v.bySig ? `<span class="fnf-sigw"><img class="fnf-sig" src="${H(v.bySig)}" alt="ลายเซ็น">${ed ? '<button type="button" class="fnf-rv red no-print fnf-sigx" data-act="fnSigDel" title="ลบลายเซ็น" aria-label="ลบลายเซ็น">✕</button>' : ''}</span>` : ''}${ed ? `<div class="fnf-sigtools no-print">${v.bySig ? '<button type="button" class="link xs" data-act="fnSig">เปลี่ยนลายเซ็น</button>' : '<button type="button" class="fnf-add" data-act="fnSig">+ ใส่ลายเซ็น</button>'}${v.sigOwn && v.bySigAuto ? ' <button type="button" class="link xs" data-act="fnSigAuto">↺ ใช้ลายเซ็นของเจ้าของใบเสนอราคา</button>' : ''}</div>` : ''}<div class="fnf-line${v.bySig ? ' has-sig' : ''}"></div><div>${ed ? T('by', '', 'ชื่อผู้ออกเอกสาร') : wrapS(sty.by, `(${rtx(v.by, rich.by, '................................')})`, 'span')}</div><div>${ed ? T('byTitle', '', 'ตำแหน่ง') : wrapS(sty.byTitle, rtx(v.byTitle, rich.byTitle), 'span')}</div></div>
    <div><span>อนุมัติโดย :</span><div class="fnf-line"></div><div>(${H(v.appr || '................................')})</div><div>${H(v.apprTitle || 'ยังไม่อนุมัติ')}</div></div>
  </div>
</div>`;
  }

  /* ---------- บันทึก: the sheet as a picture (PNG / JPG) or a PDF file, made in the browser ---------- */
  // the two drawing libraries ship with the app (vendor/, MIT) and load only when someone saves
  const loadJs = src => new Promise((ok, bad) => { if (document.querySelector(`script[data-src="${src}"]`)) return ok(); const t = document.createElement('script'); t.src = src; t.dataset.src = src; t.onload = ok; t.onerror = () => bad(new Error('โหลดตัวแปลงไฟล์ไม่สำเร็จ')); document.head.appendChild(t); });
  async function saveSheet(kind, b) {
    const el = document.getElementById('fnPaper'); if (!el) throw new Error('ไม่พบใบรายละเอียดฟังก์ชัน');
    const base = 'function-' + String(b.id).replace(/[^A-Za-z0-9-]/g, '') + '-' + (fnUi().view === 'ops' ? 'operation' : 'sales');
    return savePaper(kind, el, base, { orient: 'landscape', cuts: 'tr, table, .fnf-sign, .fnf-foot' });
  }
  // any paper on screen (the function sheet, the quotation) → PNG / JPG / PDF on A4; opt.width (px) draws it at that width
  // whatever the screen (a phone shows it narrow or scrolled sideways), opt.orient 'portrait' | 'landscape'
  async function savePaper(kind, el, base, opt = {}) {
    await loadJs('vendor/html2canvas-1.4.1.min.js');
    if (kind === 'pdf') await loadJs('vendor/jspdf-2.5.1.umd.min.js');
    if (document.fonts && document.fonts.ready) await document.fonts.ready;
    const old = el.getAttribute('style');
    // the drawing is laid out at the real screen width (as the page is measured for the page breaks); opt.style sets what a
    // phone layout would change, so the file looks the same from a phone or a computer
    if (opt.width) Object.assign(el.style, { width: opt.width + 'px', maxWidth: 'none', minWidth: '0', zoom: '1' }, opt.style || {});
    let canvas;
    try {
      canvas = await g.html2canvas(el, { scale: 2, backgroundColor: '#ffffff', useCORS: true, logging: false, scrollX: 0, scrollY: 0, ignoreElements: x => x.classList && x.classList.contains('no-print') });
      if (kind === 'pdf') await pdfOf(canvas, el, base, opt);
    } finally { if (old == null) el.removeAttribute('style'); else el.setAttribute('style', old); }
    if (kind === 'png' || kind === 'jpg') {
      const type = kind === 'png' ? 'image/png' : 'image/jpeg';
      const blob = await new Promise(r => canvas.toBlob(r, type, 0.92));
      U.download(base + '.' + kind, blob, type); return;
    }
  }
  // PDF on A4 (landscape as the function sheet is printed, portrait for a quotation): full width; a paper longer than a page goes
  // on to more pages, cut between table rows (never through a line of text); one that is only a little too long is shrunk onto one page
  async function pdfOf(canvas, el, base, opt) {
    const land = opt.orient !== 'portrait';
    const pdf = new g.jspdf.jsPDF({ unit: 'mm', format: 'a4', orientation: land ? 'landscape' : 'portrait' });
    const PW = land ? 297 : 210, PH = land ? 210 : 297, m = land ? 8 : 10, fitW = PW - 2 * m, fitH = PH - 2 * m;
    const pagePx = Math.floor(fitH / fitW * canvas.width); // canvas pixels that fill one page at full width
    if (canvas.height <= pagePx * 1.12) {
      const k = Math.min(fitW / canvas.width, fitH / canvas.height), w = canvas.width * k, h = canvas.height * k;
      pdf.addImage(canvas.toDataURL('image/jpeg', 0.92), 'JPEG', (PW - w) / 2, m, w, h);
    } else {
      const sc = canvas.width / el.getBoundingClientRect().width, top0 = el.getBoundingClientRect().top;
      const cuts = [...new Set([...el.querySelectorAll(opt.cuts || 'tr, table')].map(x => Math.round((x.getBoundingClientRect().bottom - top0) * sc)))].filter(y => y > 0 && y < canvas.height).sort((x, y) => x - y);
      // every line of text on the sheet (canvas pixels): a page may also end between two lines when no line, in any column, crosses there
      const lines = [], tw = document.createTreeWalker(el, NodeFilter.SHOW_TEXT, { acceptNode: n => n.nodeValue.trim() ? NodeFilter.FILTER_ACCEPT : NodeFilter.FILTER_REJECT });
      for (let n; (n = tw.nextNode());) { const r = document.createRange(); r.selectNodeContents(n); for (const q of r.getClientRects()) if (q.height) lines.push([(q.top - top0) * sc, (q.bottom - top0) * sc]); }
      for (const im of el.querySelectorAll('img')) { const q = im.getBoundingClientRect(); lines.push([(q.top - top0) * sc, (q.bottom - top0) * sc]); }
      // a page never ends through a picture or a line of text
      const clear = y => !lines.some(([t, b]) => t < y - 1 && b > y + 1);
      const gaps = [...new Set(lines.map(([, b]) => Math.ceil(b) + 2))].filter(clear).sort((x, y) => x - y);
      // pages for a page height (in canvas pixels): each ends at the last row that fits; a row taller than a page ends between two lines
      const paginate = ph => {
        const out = [];
        for (let start = 0; start < canvas.height - 2;) {
          const limit = start + ph; if (canvas.height <= limit) { out.push([start, canvas.height]); break; }
          const fit = cuts.filter(c => c > start && c <= limit && clear(c)); let end = fit.length ? fit[fit.length - 1] : limit;
          if (end - start < ph * 0.35) { const g2 = gaps.filter(c => c > start + ph * 0.35 && c <= limit); end = g2.length ? g2[g2.length - 1] : limit; }
          out.push([start, end]); start = end;
        }
        return out;
      };
      // full width, or a little smaller (down to 75%) when that saves a page
      let best = null;
      for (let k = 1; k >= 0.749; k -= 0.05) { const pages = paginate(pagePx / k); if (!best || pages.length < best.pages.length) best = { k, pages }; }
      const w = fitW * best.k, x0 = (PW - w) / 2;
      best.pages.forEach(([start, end], pg) => {
        const part = document.createElement('canvas'); part.width = canvas.width; part.height = end - start;
        const cx = part.getContext('2d'); cx.fillStyle = '#fff'; cx.fillRect(0, 0, part.width, part.height); cx.drawImage(canvas, 0, start, canvas.width, part.height, 0, 0, canvas.width, part.height);
        if (pg) pdf.addPage();
        pdf.addImage(part.toDataURL('image/jpeg', 0.92), 'JPEG', x0, m, w, part.height * w / canvas.width);
      });
    }
    U.download(base + '.pdf', pdf.output('blob'), 'application/pdf');
  }

  App.savePaper = savePaper;

  /* ---------- the page ---------- */
  const moneyRole = () => { const me = App.me(); return !!App.salesRole() || (!!me && me.role === 'acc' && !(App.roleOf && App.roleOf(me).custom)); };
  const EDIT_KEYS = ['no', 'issued', 'quote', 'org', 'coord', 'date', 'venue', 'type', 'pax', 'pricing', 'layout', 'fyi', 'stage', 'vinyl', 'kitchen', 'hk', 'av', 'total', 'cost', 'bill', ...STAY_EDIT, 'front', 'by', 'byTitle'];
  const clone = o => JSON.parse(JSON.stringify(o));
  const fnUi = () => App.state.ui.fn || (App.state.ui.fn = { tab: 'preview' });
  // the unsaved copy being edited on the sheet; nothing is stored until "บันทึกแก้ไขข้อมูล"
  function draft(b) {
    const ui = fnUi();
    // an untouched copy is rebuilt every time, so changes made meanwhile (a department card, the quotation) show up
    if (!ui.draft || ui.draft.bid !== b.id || !ui.dirty) {
      const { v } = values(b, App.beoQuote(b)), d = { bid: b.id, sig: v.bySig, sigAuto: !b.fn || b.fn.sig === undefined, v: {}, stageImgs: clone(v.stageImgs), menu: clone(v.menu), extra: clone((b.fn && b.fn.extra) || []), more: clone(v.more), sty: clone(v.sty), rich: clone(v.rich), split: clone(v.split) };
      for (const k of EDIT_KEYS) d.v[k] = v[k] == null ? '' : String(v[k]);
      d.base = Object.assign({}, d.v); // what each box showed when editing began
      ui.draft = d; ui.dirty = false;
    }
    return ui.draft;
  }
  const dropDraft = () => { const ui = fnUi(); ui.draft = null; ui.dirty = false; };
  const markDirty = () => { fnUi().dirty = true; const s = document.getElementById('fnDirty'); if (s) { s.textContent = 'มีการแก้ไขที่ยังไม่บันทึก'; s.className = 'small red'; } };
  App.V.fn = {
    title: 'รายละเอียดฟังก์ชัน', nav: 'beo',
    render() {
      const b = curB(), q = b && App.beoQuote(b);
      if (!b || !q) return '<div class="empty">ไม่พบใบฟังก์ชัน — <a href="#/beo">กลับ</a></div>';
      const { v, a } = values(b, q), edit = canEdit(), ui = fnUi();
      const tab = edit ? ui.tab : 'preview', own = b.fn || {};
      const head = `<div class="page-hd no-print"><div><div class="small"><a class="link" href="#/beo/${encodeURIComponent(b.id)}">← ใบฟังก์ชัน ${H(b.id)}</a></div><h1>รายละเอียดฟังก์ชัน</h1>
        <div class="small muted">${H(q.title)} · ${H(q.client)} · ${H(v.no || 'ยังไม่มี Function No.')}${g.Approval.signoff(b) ? ' · อนุมัติแล้ว' : ''}</div></div>
        <div class="row wrap">${moneyRole() ? `<div class="seg white" role="group" aria-label="ฉบับของใบ"><button class="${ui.view !== 'ops' ? 'on' : ''}" data-act="fnView" data-v="sales">สำหรับเซลล์</button><button class="${ui.view === 'ops' ? 'on' : ''}" data-act="fnView" data-v="ops">สำหรับ Operation</button></div>` : ''}
        ${edit ? `<div class="seg white"><button class="${tab === 'preview' ? 'on' : ''}" data-act="fnTab" data-v="preview">ตัวอย่างพิมพ์</button><button class="${tab === 'form' ? 'on' : ''}" data-act="fnTab" data-v="form">แก้ไขข้อมูล</button></div>` : ''}
        ${edit ? '<button class="btn ghost fnf-plus" data-act="fnX" title="เพิ่มรายละเอียดลงในใบรายละเอียดฟังก์ชัน">＋ เพิ่มรายละเอียด</button>' : ''}
        <button class="btn red" data-act="fnPrint">พิมพ์ / PDF</button><button class="btn ghost" data-act="fnSave">บันทึก</button></div></div>`;
      if (tab === 'preview') return head + `${!v.no && edit ? '<div class="note no-print" style="margin-bottom:12px">ยังไม่มี Function No. — <button class="link" data-act="fnNo">ออกเลขอัตโนมัติ (' + H(nextNo()) + ')</button> หรือกรอกเองในแท็บ “แก้ไขข้อมูล”</div>' : ''}${v.no && edit && noOther(v.no) ? '<div class="note no-print" style="margin-bottom:12px">Function No. ' + H(v.no) + ' เป็นเลขของ' + H(App.prop(noOther(v.no)).th) + ' แต่งานนี้เป็นของ' + H(App.prop(siteOfB(curB())).th) + ' — <button class="link" data-act="fnNo">เปลี่ยนเป็น ' + H(nextNo()) + '</button></div>' : ''}<div class="fnf-wrap">${paper(v, own.extra || [])}</div>`;
      const d = draft(b), dv = Object.assign({}, d.v, { bySig: d.sigAuto ? v.bySigAuto : d.sig, bySigAuto: v.bySigAuto, sigOwn: !d.sigAuto, stageImgs: d.stageImgs, menu: d.menu, more: d.more, sty: d.sty, rich: d.rich, split: d.split, stays: v.stays, appr: v.appr, apprTitle: v.apprTitle });
      const tdMode = ui.td ? ' tdraw-' + ui.td : '';
      return head + `<div class="fnf-bar no-print"><div><b>แก้ไขข้อมูลบนใบ</b> — พิมพ์แก้ในช่องได้เลย ปุ่ม ↺ = ใช้ค่าจากระบบ<div id="fnDirty" class="${ui.dirty ? 'small red' : 'small muted'}">${ui.dirty ? 'มีการแก้ไขที่ยังไม่บันทึก' : 'ยังไม่มีการแก้ไข'}</div></div>
        <div class="row"><button class="btn ghost" data-act="fnDCancel">ยกเลิก</button><button class="btn red" data-act="fnDSave">บันทึกแก้ไขข้อมูล</button></div>${tools()}</div>
        ${ui.td ? `<div class="note no-print fnf-tdnote">${ui.td === 'pen' ? '✏️ <b>วาดตาราง</b>: ลากเส้นแนวตั้งในช่องเพื่อแบ่งซ้าย-ขวา หรือแนวนอนเพื่อแบ่งบน-ล่าง แล้วพิมพ์ในช่องใหม่ได้เลย' : '⌫ <b>ยางลบเส้น</b>: แตะเส้นที่วาดไว้เพื่อลบและรวมช่องกลับ'} — กดปุ่มเดิมอีกครั้งเพื่อเลิกวาด</div>` : ''}
        <div class="fnf-wrap${tdMode}">${paper(dv, d.extra, a)}</div>`;
    },
    after() {
      if (fnUi().tab === 'form' && fnUi().td) wireTD();
      const tb = document.getElementById('fnTools'), pp = document.getElementById('fnPaper');
      if (tb && pp) {
        tb.addEventListener('mousedown', e => { if (e.target.closest('.fnt-b')) e.preventDefault(); });
        pp.addEventListener('focusin', e => { const b = e.target.closest && e.target.closest('.fnf-in'); if (b) { selEl = b; showTools(); } });
        // Enter = line break (not a new block); pasted text comes in plain
        pp.addEventListener('keydown', e => { if (e.key === 'Enter' && e.target.closest('.fnf-in')) { e.preventDefault(); document.execCommand('insertLineBreak'); } });
        pp.addEventListener('paste', e => { if (!e.target.closest || !e.target.closest('.fnf-in')) return; e.preventDefault(); document.execCommand('insertText', false, (e.clipboardData || window.clipboardData).getData('text/plain')); });
        selEl = null; savedRange = null; showTools();
      }
      const ui = fnUi();
      if (ui.focusS) { const t = document.querySelector(`[data-input="fnDS"][data-key="${ui.focusS.key}"][data-path="${ui.focusS.path}"]`); ui.focusS = null; if (t) t.focus(); }
      if (ui.focusC) { const t = document.querySelector(`[data-input="fnDC"][data-key="${ui.focusC.key}"][data-j="${ui.focusC.j}"]`); ui.focusC = null; if (t) t.focus(); }
      if (ui.focusX != null) { const t = document.querySelector(`[data-input="fnDX"][data-i="${ui.focusX}"][data-k="label"]`); ui.focusX = null; if (t) t.focus(); }
    }
  };
  // the formatting toolbar; it styles whichever box on the sheet was clicked last
  function tools() {
    const b = (p, v, label, title, cls = '') => `<button class="fnt-b ${cls}" data-act="fnSty" data-p="${p}" data-v="${v}" title="${H(title)}">${label}</button>`;
    return `<div class="fnf-tools" id="fnTools">
      <span class="fnt-sel" id="fnSel">คลิกช่องบนใบก่อน แล้วเลือกรูปแบบ</span>
      <span class="fnt-g"><span class="xs muted">ขนาด</span>${b('pt', '-', 'A<small>−</small>', 'ลดขนาดตัวอักษร')}<select class="fnt-size" id="fnSize" data-change="fnStyPt" title="ขนาดตัวอักษร (pt)"><option value="">ปกติ</option>${PT.map(n => `<option value="${n}">${n}</option>`).join('')}</select>${b('pt', '+', 'A<small>+</small>', 'เพิ่มขนาดตัวอักษร')}</span>
      <span class="fnt-g">${b('b', 1, '<b>B</b>', 'ตัวหนา')}${b('w', 1, '<span style="font-weight:300">บาง</span>', 'ตัวบาง')}${b('i', 1, '<i>I</i>', 'ตัวเอียง')}${b('u', 1, '<u>U</u>', 'ขีดเส้นใต้')}</span>
      <span class="fnt-g"><span class="xs muted">สี</span>${Object.entries(COLORS).map(([k, [t, c]]) => b('c', k, `<i style="background:${c}"></i>`, 'สี' + t, 'sw')).join('')}</span>
      <span class="fnt-g">${b('al', 'l', '⯇', 'ชิดซ้าย')}${b('al', 'c', '≡', 'กึ่งกลาง')}${b('al', 'r', '⯈', 'ชิดขวา')}</span>
      ${b('clear', 1, 'ล้างรูปแบบ', 'ล้างรูปแบบของช่องนี้', 'clr')}
      <span class="fnt-g fnt-td"><button class="fnt-b${fnUi().td === 'pen' ? ' on' : ''}" data-act="fnTD" data-v="pen" title="วาดเส้นในช่องเพื่อแบ่งเป็นช่องย่อย (เหมือนวาดตารางใน Word)">✏️ วาดตาราง</button><button class="fnt-b${fnUi().td === 'erase' ? ' on' : ''}" data-act="fnTD" data-v="erase" title="แตะเส้นที่วาดเพื่อลบ (รวมช่องกลับ)">⌫ ยางลบเส้น</button></span>
    </div>`;
  }
  // where a box's text, part-formatting and whole-box style live in the draft (make = create containers)
  // drawing: drag inside a cell (or a part of one) — mostly up-down divides it left|right, mostly sideways divides it top/bottom
  function wireTD() {
    const pp = document.getElementById('fnPaper'); if (!pp) return;
    const ui = fnUi();
    let st = null;
    const target = e => { const lf = e.target.closest('.fnf-lf[data-cell]'); if (lf) return { el: lf, box: lf.parentElement }; const td = e.target.closest('td[data-cell]'); return td && !td.classList.contains('fnf-hasp') ? { el: td, box: td } : null; };
    pp.addEventListener('pointerdown', e => {
      if (e.target.closest('button')) return;
      if (ui.td === 'erase') {
        const ln = e.target.closest('.fnf-spl[data-cell]'); if (!ln) return;
        e.preventDefault(); mergeAt(ln.dataset.cell, ln.dataset.path); return;
      }
      const t = target(e); if (!t) return;
      e.preventDefault(); pp.setPointerCapture(e.pointerId);
      const r = t.box.getBoundingClientRect(), pv = document.createElement('i'); pv.className = 'fnf-tdpv'; t.box.appendChild(pv);
      st = { key: t.el.dataset.cell, path: t.el.dataset.path, r, x: e.clientX, y: e.clientY, pv, box: t.box };
    });
    pp.addEventListener('pointermove', e => {
      if (!st) return;
      const dx = e.clientX - st.x, dy = e.clientY - st.y, v = Math.abs(dy) >= Math.abs(dx), k = st.box.offsetWidth / st.r.width;
      st.pv.className = 'fnf-tdpv ' + (v ? 'v' : 'h');
      st.pv.style.cssText = v ? `left:${(st.x - st.r.left) * k}px` : `top:${(Math.max(st.y, e.clientY) - st.r.top) * k}px`;
    });
    const end = e => {
      if (!st) return; const s0 = st; st = null; s0.pv.remove();
      const dx = e.clientX - s0.x, dy = e.clientY - s0.y; if (Math.max(Math.abs(dx), Math.abs(dy)) < 12) return;
      const d = Math.abs(dy) >= Math.abs(dx) ? 'v' : 'h', at = d === 'v' ? ((s0.x + e.clientX) / 2 - s0.r.left) / s0.r.width * 100 : 50;
      splitAt(s0.key, s0.path, d, at);
    };
    pp.addEventListener('pointerup', end); pp.addEventListener('pointercancel', () => { if (st) { st.pv.remove(); st = null; } });
  }
  function splitAt(key, path, d, at) {
    const r = splitRef(key); if (!r) return;
    const root = r.get() || { o: 1 }, leaf = nodeAt(root, path); if (!leaf || leaf.d) return;
    if (path.length >= 6) { App.toast('แบ่งช่องย่อยได้ไม่เกิน 6 ชั้น'); return; }
    const node = { d, at: Math.max(10, Math.min(90, Math.round(at))), a: leaf, b: { text: '' } };
    const nr = path ? root : node;
    if (path) { const parent = nodeAt(root, path.slice(0, -1)); parent[path.slice(-1)] = node; }
    r.set(nr); fnUi().dirty = true; fnUi().focusS = null; App.render();
  }
  function mergeAt(key, path) {
    const r = splitRef(key), root = r && r.get(), n = root && nodeAt(root, path); if (!n || !n.d) return;
    const keep = hasOrig(n.b) && !hasOrig(n.a) ? n.b : n.a, drop = keep === n.a ? n.b : n.a;
    const go = () => { if (!path) r.set(keep); else { nodeAt(root, path.slice(0, -1))[path.slice(-1)] = keep; r.set(root); } fnUi().dirty = true; App.render(); };
    if (hasText(drop)) App.confirm('ลบเส้นนี้? ข้อความในช่องที่ถูกรวมจะหายไป', go, 'ลบเส้น'); else go();
  }
  // the tree of a divided cell in the draft, and replacing it
  function splitRef(key) {
    const d = fnUi().draft; if (!d) return null;
    const m = /^(menu|x)\.(\d+)$/.exec(key), o = m ? (m[1] === 'menu' ? d.menu : d.extra)[Number(m[2])] : (d.split || (d.split = {}));
    if (!o) return null;
    const k = m ? 'split' : key;
    return { get: () => cleanSplit(o[k]), set: n => { if (n && n.d) o[k] = n; else delete o[k]; } };
  }
  function slot(el, make) {
    const d = fnUi().draft; if (!d || !el) return null;
    const ds = el.dataset, sub = (o, n) => { if (!o[n] && make) o[n] = {}; return o[n]; };
    if (ds.input === 'fnD') return { o: d.v, k: ds.k, r: sub(d, 'rich'), rk: ds.k, s: sub(d, 'sty'), sk: ds.k, max: 4000 };
    if (ds.input === 'fnDM' || ds.input === 'fnDX') {
      const o = (ds.input === 'fnDM' ? d.menu : d.extra)[Number(ds.i)]; if (!o) return null;
      return { o, k: ds.k, r: sub(o, 'rich'), rk: ds.k, s: sub(o, 'sty'), sk: ds.k, max: ds.k === 'label' ? 80 : 2000 };
    }
    if (ds.input === 'fnDS') { const r = splitRef(ds.key), root = r && r.get(); if (!root) return null; const lf = nodeAt(root, ds.path); if (!lf || lf.d || lf.o) return null; return { o: lf, k: 'text', r: lf, rk: 'rich', s: lf, sk: 'sty', max: 2000, done: () => r.set(root) }; }
    if (ds.input === 'fnDC') { const it = (cellList(ds.key) || [])[Number(ds.j)]; return it ? { o: it, k: 'text', r: it, rk: 'rich', s: it, sk: 'sty', max: 2000 } : null; }
    return null;
  }
  function styleOf(el, make) {
    const t = slot(el, make); if (!t || !t.s) return null;
    if (!t.s[t.sk] && make) t.s[t.sk] = {};
    if (t.done) t.done(); // a divided cell's part lives in a rebuilt tree: store it back (same objects)
    return t.s[t.sk] || null;
  }
  // typing in a box: keep its plain text, plus a formatted copy when part of it is styled
  function readBox(el) {
    const t = slot(el, true); if (!t) return;
    const w = walk(el, { h: '', t: '' }), text = tidyText(w.t).slice(0, t.max);
    t.o[t.k] = text;
    if (t.r) { if (/<span /.test(w.h) && text) t.r[t.rk] = w.h.replace(/(<br>)+$/, ''); else delete t.r[t.rk]; }
    if (t.done) t.done();
    markDirty();
  }
  // the highlighted part of the selected box (null when nothing is highlighted)
  let savedRange = null;
  document.addEventListener('selectionchange', () => {
    const sel = window.getSelection(); if (!sel || !sel.rangeCount) return;
    const r = sel.getRangeAt(0), box = r.commonAncestorContainer.nodeType === 1 ? r.commonAncestorContainer.closest('.fnf-in') : r.commonAncestorContainer.parentElement && r.commonAncestorContainer.parentElement.closest('.fnf-in');
    if (box && box.closest('#fnPaper')) { savedRange = r.cloneRange(); if (selEl !== box) selEl = box; showTools(); }
  });
  const liveRange = () => savedRange && !savedRange.collapsed && selEl && document.body.contains(selEl) && selEl.contains(savedRange.commonAncestorContainer) ? savedRange : null;
  const startEl = r => { const n = r.startContainer; return n.nodeType === 1 ? (n.childNodes[r.startOffset] && n.childNodes[r.startOffset].nodeType === 1 ? n.childNodes[r.startOffset] : n) : n.parentElement; };
  const underlined = (el, stop) => { for (let e = el; e && e !== stop.parentElement; e = e.parentElement) { const d = getComputedStyle(e).textDecorationLine; if (/underline/.test(d)) return true; if (e.style && /none/.test(e.style.textDecorationLine || '')) return false; } return false; };
  // style just the highlighted text: wrap it in a span; the same property inside it is cleared so the new value wins
  function styleRange(r, prop, val) {
    const frag = r.extractContents();
    frag.querySelectorAll('*').forEach(e => { if (e.style) e.style[prop] = ''; if (prop === 'fontWeight' && /^(B|STRONG)$/.test(e.nodeName)) e.replaceWith(...e.childNodes); });
    const sp = document.createElement('span'); if (val) sp.style[prop] = val; sp.appendChild(frag);
    r.insertNode(sp);
    const sel = window.getSelection(), nr = document.createRange(); nr.selectNodeContents(sp); sel.removeAllRanges(); sel.addRange(nr); savedRange = nr.cloneRange();
  }
  function clearRange(r) {
    const frag = r.extractContents(), box = document.createElement('div'); box.appendChild(frag);
    const t = tidyText(walk(box, { h: '', t: '' }).t) || box.textContent, out = document.createDocumentFragment();
    t.split('\n').forEach((line, i) => { if (i) out.appendChild(document.createElement('br')); out.appendChild(document.createTextNode(line)); });
    const sp = document.createElement('span'); sp.style.fontWeight = '400'; sp.style.fontStyle = 'normal'; sp.style.textDecorationLine = 'none'; sp.appendChild(out); r.insertNode(sp);
  }
  // what the toolbar shows: the highlighted text's look, else the box's own style
  function lookOf() {
    const r = liveRange();
    if (r) {
      const e = startEl(r), cs = getComputedStyle(e), w = Number(cs.fontWeight), hex = rgbHex(cs.color);
      const ck = Object.keys(COLORS).find(k => COLORS[k][1] === hex);
      return { part: true, pt: Math.round(parseFloat(cs.fontSize) * 0.75 * 2) / 2, b: w >= 600, w: w <= 300, i: cs.fontStyle === 'italic', u: underlined(e, selEl), c: ck || '', al: (styleOf(selEl) || {}).al };
    }
    const st = styleOf(selEl) || {};
    return Object.assign({ part: false, own: st.pt }, st, { pt: ptOf(selEl, st), c: st.c || 'k' });
  }
  let selEl = null;
  function showTools() {
    const sel = document.getElementById('fnSel'); if (!sel) return;
    const on = !!(selEl && document.body.contains(selEl)), lk = on ? lookOf() : {};
    sel.textContent = !on ? 'คลิกช่องบนใบ หรือคลุมข้อความ แล้วเลือกรูปแบบ' : lk.part ? 'ข้อความที่คลุม: “' + String(liveRange()).replace(/\s+/g, ' ').slice(0, 18) + '”' : 'ทั้งช่อง: ' + ((selEl.textContent || '').trim().slice(0, 20) || selEl.dataset.ph || '(ว่าง)');
    const size = document.getElementById('fnSize');
    if (size) {
      size.disabled = !on;
      const own = lk.part ? (PT.includes(lk.pt) ? lk.pt : '') : lk.own || '';
      size.value = own ? String(own) : '';
      size.options[0].textContent = on && !own ? (lk.part ? lk.pt + ' (ไม่อยู่ในรายการ)' : 'ปกติ (' + lk.pt + ')') : 'ปกติ';
    }
    document.querySelectorAll('#fnTools .fnt-b[data-act="fnSty"]').forEach(x => {
      const p = x.dataset.p, v = x.dataset.v;
      x.disabled = !on || (lk.part && p === 'al');
      x.classList.toggle('on', on && (p === 'pt' || p === 'clear' ? false : p === 'c' ? lk.c === v : p === 'al' ? lk.al === v : !!lk[p]));
    });
  }
  // the size a box shows now, in pt (its own setting, else what the sheet gives it)
  const ptOf = (el, st) => st.pt || Math.round(parseFloat(getComputedStyle(el).fontSize) * 0.75 * 2) / 2;

  function setFn(fn) {
    const b = curB(); if (!b || !canEdit()) return;
    b.fn = Object.assign({}, b.fn); fn(b.fn, b);
    for (const k of Object.keys(b.fn)) if (b.fn[k] === undefined) delete b.fn[k];
    Store.save(); App.render();
  }
  Object.assign(App.ACT, {
    fnView(el) { fnUi().view = el.dataset.v === 'ops' ? 'ops' : 'sales'; App.render(); },
    fnTab(el) {
      const ui = fnUi(), go = () => { if (el.dataset.v === 'preview') dropDraft(); ui.td = null; ui.tab = el.dataset.v; App.render(); };
      if (ui.tab === 'form' && el.dataset.v === 'preview' && ui.dirty) App.confirm('ทิ้งการแก้ไขที่ยังไม่บันทึก?', go, 'ทิ้งการแก้ไข'); else go();
    },
    fnDCancel() { App.ACT.fnTab({ dataset: { v: 'preview' } }); },
    fnDSave() {
      const b = curB(), d = fnUi().draft; if (!b || !d || !canEdit()) return;
      const a = auto(b, App.beoQuote(b));
      setFn(f => {
        if (!legacyStays(f)) f.stayV = 1; // room boxes saved in the block layout
        // only boxes that were changed are stored: an untouched box keeps following the system (department cards, quotation)
        for (const k of EDIT_KEYS) {
          const val = d.v[k];
          if (DEPT_BOX[k]) {
            // the box and its department card are one list: a change here goes to the card, nothing is kept on the sheet
            delete f[k];
            if (!d.base || val !== d.base[k]) { const [dp, m] = DEPT_BOX[k], dd = (b.depts = b.depts || {})[dp] || (b.depts[dp] = { items: [], owner: '', ack: false }); dd.items = boxToItems(val, m).slice(0, 200); }
            continue;
          }
          if (d.base && val === d.base[k]) continue;
          if (val === (a[k] == null ? '' : String(a[k]))) delete f[k]; else f[k] = val.slice(0, 4000);
        }
        // drop style entries that no longer change anything
        const tidyMap = o => {
          if (o.sty) { for (const k of Object.keys(o.sty)) if (!css(o.sty[k])) delete o.sty[k]; if (!Object.keys(o.sty).length) delete o.sty; }
          if (o.rich) { for (const k of Object.keys(o.rich)) if (!o[k] || richPlain(o.rich[k]) !== o[k]) delete o.rich[k]; else o.rich[k] = richSan(o.rich[k]); if (!Object.keys(o.rich).length) delete o.rich; }
        };
        const tidyOne = it => { if (it.sty && !css(it.sty)) delete it.sty; if (it.rich && (!it.text || richPlain(it.rich) !== it.text)) delete it.rich; else if (it.rich) it.rich = richSan(it.rich); };
        d.menu.forEach(tidyMap); d.extra.forEach(x => { tidyMap(x); (x.more || []).forEach(tidyOne); });
        d.menu.forEach(m => (m.more || []).forEach(tidyOne)); Object.values(d.more).forEach(l => (l || []).forEach(tidyOne));
        const keep = l => (l || []).filter(it => (it.text || '').trim());
        const menu = d.menu.map(m => { const o = Object.assign({}, m), l = keep(m.more); if (l.length) o.more = l; else delete o.more; return o; });
        f.menu = JSON.stringify(menu) === JSON.stringify(a.menu) ? undefined : menu;
        const mo = {}; for (const k of Object.keys(d.more)) { const l = keep(d.more[k]); if (l.length) mo[k] = l; }
        f.more = Object.keys(mo).length ? mo : undefined;
        const tidyTree = n => { if (!n) return n; if (n.d) { tidyTree(n.a); tidyTree(n.b); } else if (!n.o) { if (n.sty && !css(n.sty)) delete n.sty; if (n.rich && (!n.text || richPlain(n.rich) !== n.text)) delete n.rich; else if (n.rich) n.rich = richSan(n.rich); } return n; };
        const sp = {}; for (const k of Object.keys(d.split || {})) { const n = tidyTree(cleanSplit(d.split[k])); if (n && n.d) sp[k] = n; }
        f.split = Object.keys(sp).length ? sp : undefined;
        d.menu.forEach(m => { const n = tidyTree(cleanSplit(m.split)); if (n && n.d) m.split = n; else delete m.split; });
        d.extra.forEach(x => { const n = tidyTree(cleanSplit(x.split)); if (n && n.d) x.split = n; else delete x.split; });
        const rc = {}; for (const k of Object.keys(d.rich || {})) if (d.rich[k] && d.v[k] && richPlain(d.rich[k]) === d.v[k]) rc[k] = richSan(d.rich[k]);
        f.rich = Object.keys(rc).length ? rc : undefined;
        const sy = {}; for (const k of Object.keys(d.sty || {})) if (css(d.sty[k])) sy[k] = d.sty[k];
        f.sty = Object.keys(sy).length ? sy : undefined;
        const ex = d.extra.filter(x => (x.label || '').trim() || (x.text || '').trim() || keep(x.more).length || x.split).map(x => { const o = Object.assign({}, x), l = keep(x.more); if (l.length) o.more = l; else delete o.more; return o; });
        f.extra = ex.length ? ex : undefined;
        f.stageImgs = d.stageImgs && d.stageImgs.length ? d.stageImgs.slice(0, 4) : undefined;
        f.sig = d.sigAuto ? undefined : (d.sig || '');
      });
      dropDraft(); fnUi().td = null; fnUi().tab = 'preview'; App.render(); App.toast('บันทึกแก้ไขข้อมูลแล้ว');
    },
    fnDRv(el) { const b = curB(), d = fnUi().draft; if (!b || !d) return; const a = auto(b, App.beoQuote(b)); d.v[el.dataset.k] = a[el.dataset.k] == null ? '' : String(a[el.dataset.k]); if (d.rich) delete d.rich[el.dataset.k]; fnUi().dirty = true; App.render(); },
    fnDMAdd() { const d = fnUi().draft; if (!d) return; d.menu.push({ time: '', title: '', items: '' }); fnUi().dirty = true; App.render(); },
    fnDMDel(el) { const d = fnUi().draft; if (!d) return; d.menu.splice(Number(el.dataset.i), 1); fnUi().dirty = true; App.render(); },
    // pictures of the stage sign: picked from the device, shrunk and stored like menu photos, kept in the draft until saved
    async fnStageImg() {
      const d = fnUi().draft; if (!d || !g.CatalogImages) return;
      const files = (await g.CatalogImages.pickFiles(true)).slice(0, 4 - (d.stageImgs || []).length); if (!files.length) return;
      App.toast('กำลังอัปโหลดรูป…');
      for (const f of files) { try { (d.stageImgs = d.stageImgs || []).push(await g.CatalogImages.storeImage(f)); } catch (e) { App.toast(e.message || 'อัปโหลดรูปไม่สำเร็จ'); } }
      fnUi().dirty = true; App.render();
    },
    // the signature over ออกโดย: remove it, put another (a photo made transparent and trimmed), or go back to the owner's
    async fnSig() {
      const d = fnUi().draft; if (!d || !g.CatalogImages || !App.sigUpload) return;
      const [file] = await g.CatalogImages.pickFiles(false); if (!file) return;
      App.toast('กำลังอัปโหลดลายเซ็น…');
      try { d.sig = await App.sigUpload(file); d.sigAuto = false; fnUi().dirty = true; App.render(); } catch (e) { App.toast(e.message || 'อัปโหลดลายเซ็นไม่สำเร็จ'); }
    },
    fnSigDel() { const d = fnUi().draft; if (!d) return; d.sig = ''; d.sigAuto = false; fnUi().dirty = true; App.render(); },
    fnSigAuto() { const d = fnUi().draft; if (!d) return; d.sigAuto = true; d.sig = undefined; fnUi().dirty = true; App.render(); },
    fnStageImgDel(el) { const d = fnUi().draft; if (!d || !d.stageImgs) return; d.stageImgs.splice(Number(el.dataset.i), 1); fnUi().dirty = true; App.render(); },
    fnDXAdd(el) { const d = fnUi().draft; if (!d) return; d.extra.push({ sec: el.dataset.sec, label: '', text: '' }); fnUi().dirty = true; fnUi().focusX = d.extra.length - 1; App.render(); },
    // a cell's corner "+": choose heading or detail, then a new line appears inside that cell
    fnCPlus(el) {
      document.querySelectorAll('.fnf-pick').forEach(x => x.remove());
      const pk = document.createElement('div'); pk.className = 'fnf-pick';
      pk.innerHTML = `<div class="xs muted">เพิ่มในช่องนี้</div><button data-act="fnCAdd" data-key="${H(el.dataset.key)}" data-t="h"><b>หัวข้อ</b></button><button data-act="fnCAdd" data-key="${H(el.dataset.key)}" data-t="d">รายละเอียดข้อมูล</button>`;
      el.parentNode.appendChild(pk);
      setTimeout(() => document.addEventListener('mousedown', function off(e) { if (!pk.contains(e.target)) { pk.remove(); document.removeEventListener('mousedown', off); } }));
    },
    fnCAdd(el) { const l = cellList(el.dataset.key, true); if (!l) return; l.push({ t: el.dataset.t, text: '' }); fnUi().dirty = true; fnUi().focusC = { key: el.dataset.key, j: l.length - 1 }; App.render(); },
    fnDCDel(el) { const l = cellList(el.dataset.key); if (!l) return; l.splice(Number(el.dataset.j), 1); fnUi().dirty = true; App.render(); },
    fnSty(el) {
      if (!selEl || !document.body.contains(selEl)) { App.toast('คลิกช่องที่ต้องการบนใบก่อน'); return; }
      const p = el.dataset.p, v = el.dataset.v, r = liveRange();
      if (r && p !== 'al') { // only the highlighted text
        const lk = lookOf();
        if (p === 'clear') clearRange(r);
        else if (p === 'pt') { const n = v === '+' ? PT.find(x => x > lk.pt) : PT.slice().reverse().find(x => x < lk.pt); if (n) styleRange(r, 'fontSize', n + 'pt'); }
        else if (p === 'c') styleRange(r, 'color', COLORS[v][1]);
        else if (p === 'b') styleRange(r, 'fontWeight', lk.b ? '400' : '600');
        else if (p === 'w') styleRange(r, 'fontWeight', lk.w ? '400' : '300');
        else if (p === 'i') styleRange(r, 'fontStyle', lk.i ? 'normal' : 'italic');
        else if (p === 'u') styleRange(r, 'textDecorationLine', lk.u ? 'none' : 'underline');
        readBox(selEl); showTools(); return;
      }
      const st = styleOf(selEl, true); if (!st) return; // the whole box
      if (p === 'clear') Object.keys(st).forEach(k => delete st[k]);
      else if (p === 'pt') {
        const cur = ptOf(selEl, st), next = v === '+' ? PT.find(n => n > cur) : PT.slice().reverse().find(n => n < cur);
        if (next) { st.pt = next; delete st.sz; }
      }
      else if (p === 'c') { if (v === 'k') delete st.c; else st.c = v; }
      else if (p === 'al') { if (st.al === v) delete st.al; else st.al = v; }
      else { if (st[p]) delete st[p]; else { st[p] = 1; if (p === 'b') delete st.w; if (p === 'w') delete st.b; } }
      selEl.style.cssText = css(st); selEl.focus(); markDirty(); showTools();
    },
    fnTD(el) { const ui = fnUi(); ui.td = ui.td === el.dataset.v ? null : el.dataset.v; App.render(); },
    fnDXDel(el) { const d = fnUi().draft; if (!d) return; d.extra.splice(Number(el.dataset.i), 1); fnUi().dirty = true; App.render(); },
    fnSave() {
      const ui = fnUi(), b = curB(); if (!b) return;
      if (ui.tab === 'form' && ui.dirty) { App.toast('กด “บันทึกแก้ไขข้อมูล” ก่อนบันทึกเป็นไฟล์'); return; }
      if (ui.tab !== 'preview') { dropDraft(); ui.tab = 'preview'; App.render(); }
      App.modal(`<h2>บันทึกเป็นไฟล์</h2><p class="small muted" style="margin-top:-4px">บันทึกใบรายละเอียดฟังก์ชัน${moneyRole() ? (ui.view === 'ops' ? ' (สำหรับ Operation)' : ' (สำหรับเซลล์)') : ''} ลงเครื่องนี้</p>
        <div class="grid g3" style="gap:8px;margin:14px 0">${[['png', 'รูปภาพ PNG', 'คมชัด'], ['jpg', 'รูปภาพ JPG', 'ไฟล์เล็ก ส่งทาง LINE'], ['pdf', 'PDF', 'กระดาษ A4']].map(([k, t, d]) => `<button class="btn ghost" style="height:auto;padding:12px;flex-direction:column;gap:2px" data-kind="${k}"><b>${t}</b><span class="xs muted">${d}</span></button>`).join('')}</div>
        <div class="small" id="fsMsg" style="min-height:20px" role="status"></div>
        <div class="acts"><button class="btn ghost" data-act="closeModal">ปิด</button></div>`, bg => {
        const msg = bg.querySelector('#fsMsg');
        bg.querySelectorAll('[data-kind]').forEach(x => x.onclick = () => {
          bg.querySelectorAll('[data-kind]').forEach(y => { y.disabled = true; });
          msg.className = 'small muted'; msg.textContent = 'กำลังสร้างไฟล์…';
          saveSheet(x.dataset.kind, b).then(() => { App.closeModal(); App.toast('บันทึกไฟล์แล้ว'); })
            .catch(e => { msg.className = 'small red'; msg.textContent = 'บันทึกไม่สำเร็จ: ' + (e.message || e); bg.querySelectorAll('[data-kind]').forEach(y => { y.disabled = false; }); });
        });
      });
    },
    fnPrint() { const ui = fnUi(); if (ui.tab === 'form' && ui.dirty) { App.toast('กด “บันทึกแก้ไขข้อมูล” ก่อนพิมพ์'); return; } if (ui.tab !== 'preview') { dropDraft(); ui.tab = 'preview'; App.render(); } setTimeout(() => window.print(), 50); },
    fnNo() { const d = fnUi().tab === 'form' && fnUi().draft; if (d) { d.v.no = nextNo(); fnUi().dirty = true; App.render(); return; } setFn(f => { f.no = nextNo(); }); App.toast('ออกเลข ' + curB().fn.no); App.render(); },
    // "+": a small form laid out like the paper sheet — pick the department, give a heading and the details
    fnX(el) {
      const b = curB(); if (!b || !canEdit()) return;
      const i = el.dataset.i != null ? Number(el.dataset.i) : -1, x = i >= 0 ? ((b.fn || {}).extra || [])[i] : { sec: 'banquet', label: '', text: '' };
      if (!x) return;
      App.modal(`<h2>${i >= 0 ? 'แก้ไขรายละเอียด' : 'เพิ่มรายละเอียด'}</h2>
        <div class="field"><label class="f" for="fnxSec">เพิ่มลงในส่วน</label><select class="input" id="fnxSec">${XSEC.map(([k, t]) => `<option value="${k}" ${k === x.sec ? 'selected' : ''}>${H(t)}</option>`).join('')}</select></div>
        <div class="fnf-xform"><table class="fnf-t"><tr><th colspan="2" class="sec" id="fnxHd">${H(xName(x.sec))}</th></tr>
          <tr><th><input class="input" id="fnxLabel" maxlength="80" placeholder="หัวข้อ เช่น ดอกไม้" value="${H(x.label)}"></th>
          <td><textarea class="input" id="fnxText" rows="5" maxlength="2000" placeholder="รายละเอียด (ขึ้นบรรทัดใหม่ได้)">${H(x.text)}</textarea></td></tr></table></div>
        <div class="small red" id="fnxErr"></div>
        <div class="acts"><button class="btn ghost" data-act="closeModal">ยกเลิก</button><button class="btn red" id="fnxOk">${i >= 0 ? 'บันทึก' : 'เพิ่มลงใบ'}</button></div>`, bg => {
        bg.classList.add('wide');
        const sec = bg.querySelector('#fnxSec');
        sec.onchange = () => { bg.querySelector('#fnxHd').textContent = xName(sec.value); };
        bg.querySelector('#fnxOk').onclick = () => {
          const label = bg.querySelector('#fnxLabel').value.trim(), text = bg.querySelector('#fnxText').value.trim();
          if (!label && !text) { bg.querySelector('#fnxErr').textContent = 'กรอกหัวข้อหรือรายละเอียดอย่างน้อยหนึ่งช่อง'; return; }
          App.closeModal();
          const item = { sec: sec.value, label, text }, d = fnUi().tab === 'form' && fnUi().draft;
          if (d) { if (i >= 0) d.extra[i] = item; else d.extra.push(item); fnUi().dirty = true; App.render(); return; }
          setFn(f => { const list = (f.extra || []).map(o => Object.assign({}, o)); if (i >= 0) list[i] = item; else list.push(item); f.extra = list; });
          App.toast(i >= 0 ? 'บันทึกแล้ว' : 'เพิ่มลงใบรายละเอียดฟังก์ชันแล้ว');
        };
      });
    }
  });
  App.fnNo = b => (b.fn && b.fn.no) || '';
  App.fnNextNo = nextNo;
  // the list of added lines for a cell key: a field name, "menu.<i>" or "x.<i>" (an added row)
  function cellList(key, make) {
    const d = fnUi().draft; if (!d) return null;
    const m = /^(menu|x)\.(\d+)$/.exec(key), o = m ? (m[1] === 'menu' ? d.menu : d.extra)[Number(m[2])] : d.more;
    if (!o) return null;
    const k = m ? 'more' : key;
    if (!Array.isArray(o[k])) { if (!make) return null; o[k] = []; }
    return o[k];
  }
  App.CHG.fnStyPt = el => {
    if (!selEl || !document.body.contains(selEl)) { App.toast('คลิกช่องที่ต้องการบนใบก่อน'); el.value = ''; return; }
    const r = liveRange();
    if (r) { // restore the highlight (the list took focus) and size just that part
      const sel = window.getSelection(); sel.removeAllRanges(); sel.addRange(r);
      styleRange(r, 'fontSize', el.value ? el.value + 'pt' : ''); readBox(selEl); selEl.focus(); showTools(); return;
    }
    const st = styleOf(selEl, true); if (!st) return;
    delete st.sz; if (el.value) st.pt = Number(el.value); else delete st.pt;
    selEl.style.cssText = css(st); selEl.focus(); markDirty(); showTools();
  };
  Object.assign(App.INP, { fnD: readBox, fnDM: readBox, fnDX: readBox, fnDC: readBox, fnDS: readBox });
})(window);
