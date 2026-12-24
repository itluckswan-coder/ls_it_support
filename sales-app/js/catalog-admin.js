/* Luck Swan Sales — catering menu / package editor (add, edit, delete, prices, item list, photos) */
(function (g) {
  'use strict';
  const U = g.U, D = g.DATA, Store = g.Store, App = g.App, ICON = App.ICON;
  const H = U.esc;
  const UNITS = ['ท่าน', 'ท่าน/รอบ', 'ท่าน/มื้อ', 'โต๊ะ', 'งาน'];
  const ITEM_UNITS = ['มื้อ', 'รอบ', 'คืน', 'ห้อง', 'ชั่วโมง/วัน', 'ชั่วโมง', 'อย่าง', 'รายการ', 'ที่'];
  const TAGS = [['halal', 'ฮาลาล'], ['veg', 'มังสวิรัติ'], ['gf', 'ไม่มีกลูเตน']];

  /* ---------- images: shrink in the browser, then store (cloud: D1 via API · local: inside the menu data) ---------- */
  async function shrink(file, max = 1000, quality = 0.82) {
    if (!/^image\//.test(file.type)) throw new Error('ไฟล์ ' + file.name + ' ไม่ใช่รูปภาพ');
    const url = URL.createObjectURL(file);
    try {
      const img = await new Promise((ok, bad) => { const i = new Image(); i.onload = () => ok(i); i.onerror = () => bad(new Error('เปิดรูป ' + file.name + ' ไม่ได้')); i.src = url; });
      const k = Math.min(1, max / Math.max(img.naturalWidth, img.naturalHeight));
      const c = document.createElement('canvas');
      c.width = Math.round(img.naturalWidth * k); c.height = Math.round(img.naturalHeight * k);
      const ctx = c.getContext('2d'); ctx.fillStyle = '#fff'; ctx.fillRect(0, 0, c.width, c.height); ctx.drawImage(img, 0, 0, c.width, c.height);
      return c.toDataURL('image/jpeg', quality);
    } finally { URL.revokeObjectURL(url); }
  }
  async function storeImage(file) {
    const cloud = g.API && g.API.online;
    const dataUrl = await shrink(file, cloud ? 1200 : 800, cloud ? 0.82 : 0.72);
    if (!cloud) return dataUrl;
    const j = await g.API.req('POST', 'images', { mime: 'image/jpeg', data: dataUrl.slice(dataUrl.indexOf(',') + 1) });
    return j.url;
  }
  const pickFiles = multiple => new Promise(res => {
    const inp = document.createElement('input'); inp.type = 'file'; inp.accept = 'image/*'; inp.multiple = !!multiple;
    inp.onchange = () => res(Array.from(inp.files || [])); inp.click();
  });
  g.CatalogImages = { storeImage, pickFiles };

  /* ---------- save the whole menu list (synced to the shared database when online) ---------- */
  function saveCatalog() {
    Store.db.catalog = { food: JSON.parse(JSON.stringify(D.FOOD)) };
    Store.save();
  }

  /* ---------- editor ---------- */
  function openEditor(id) {
    const orig = id ? D.FOOD.find(f => f.id === id) : null;
    const draft = orig ? JSON.parse(JSON.stringify(orig)) : D.normFood({ id: '', cat: (App.state.ui.food && App.state.ui.food.cat !== 'all' ? App.state.ui.food.cat : 'package'), name: '', sub: '', price: 0, unit: 'ท่าน', min: '', place: '', tags: [], photos: [], items: [{ name: '', qty: '', unit: '', detail: '', img: null }] });
    let busy = 0, err = '';
    // the dish picker is where a menu or package starts (owner, 24 Dec 2026): open with one empty group; a group left without dishes is dropped on save
    if (!draft.groups) draft.groups = [{ n: '', pick: 1, d: [] }];
    const bg = App.modal('<div id="ceBody"></div>');
    const modal = bg.querySelector('.modal');
    modal.style.maxWidth = '760px';

    const thumb = (src, act, i, label) => `<div class="ce-ph">${src ? `<img src="${H(src)}" alt="">` : '<span>📷</span>'}<button type="button" class="ce-ph-btn" data-ce="${act}" data-i="${i}" aria-label="${H(label)}"></button>${src ? `<button type="button" class="ce-x" data-ce="${act}Del" data-i="${i}" aria-label="ลบรูป">${ICON.x}</button>` : ''}</div>`;
    // choice groups: branch 1 = kind of food (from the dish library), branch 2 = the dishes of that kind
    const SRC = D.FOOD.filter(f => f.groups && f.groups.length && (!orig || f.id !== orig.id));
    const LIB = D.dishLib(), inLib = new Set([].concat(...LIB.map(c => c.d)).map(D.dishKey));
    const catOfDish = x => LIB.find(c => c.d.some(y => D.dishKey(y) === D.dishKey(x)));
    const openOf = g => { const o = new Set(); (g.d || []).forEach(x => { const c = catOfDish(x); if (c) o.add(c.id); }); if (!o.size) { const c = LIB.find(c => g.n && D.dishKey(g.n).includes(D.dishKey(c.n.split(' ')[0]))); if (c) o.add(c.id); } return o; };
    const opens = (draft.groups || []).map(openOf), auto = (draft.groups || []).map(g => !g.n);
    const has = (g, x) => (g.d || []).some(y => D.dishKey(y) === D.dishKey(x));
    function grpBox(g, i) {
      const open = opens[i], own = (g.d || []).filter(x => !inLib.has(D.dishKey(x)));
      return `<div class="ce-grp">
        <div class="row wrap" style="gap:6px"><input class="input sm" style="flex:1;min-width:160px" data-grp="${i}" data-f="n" value="${H(g.n)}" placeholder="ชื่อหมวด เช่น ประเภทผัด หรือ ไข่" aria-label="ชื่อหมวด"><label class="xs muted row" style="gap:4px">ลูกค้าเลือกได้<input class="input sm" style="width:52px" data-grp="${i}" data-f="pick" inputmode="numeric" value="${H(g.pick)}" aria-label="เลือกได้กี่จาน">จาน</label><button type="button" class="icon-btn" data-ce="grpDel" data-i="${i}" aria-label="ลบหมวด">${ICON.trash || '✕'}</button></div>
        <div class="ce-step xs">1. เลือกประเภทอาหาร</div>
        <div class="row wrap" style="gap:6px">${LIB.map(c => { const n = c.d.filter(x => has(g, x)).length; return `<button type="button" class="chip sm ${open.has(c.id) ? 'on' : ''}" data-ce="gCat" data-i="${i}" data-c="${H(c.id)}" aria-pressed="${open.has(c.id)}">${H(c.n)}${n ? ` <b>✓${n}</b>` : ''}</button>`; }).join('')}</div>
        ${open.size ? `<div class="ce-step xs">2. ติ๊กเมนูอาหารที่ให้ลูกค้าเลือก</div>` : ''}
        ${open.size ? `<div class="dp-groups ce-boxes">${LIB.filter(c => open.has(c.id)).map(c => { const n = c.d.filter(x => has(g, x)).length; return `<div class="dp-grp">
          <div class="between" style="gap:6px;margin-bottom:4px"><b class="small">${H(c.n)}</b><span class="badge ${n ? 'st-confirmed' : ''}">${n}/${c.d.length}</span></div>
          <div class="xs row" style="gap:10px;margin-bottom:4px"><button type="button" class="link xs" data-ce="gAll" data-i="${i}" data-c="${H(c.id)}">ทั้งหมด</button><button type="button" class="link xs" data-ce="gNone" data-i="${i}" data-c="${H(c.id)}">ไม่เลือก</button></div>
          ${c.d.map(x => `<label class="dp-dish"><input type="checkbox" data-ce="gDish" data-i="${i}" value="${H(x)}" data-v="${H(x)}"${has(g, x) ? ' checked' : ''}> ${H(x)}</label>`).join('')}</div>`; }).join('')}</div>` : ''}
        ${own.length ? `<div class="ce-dcat"><b class="small">เมนูที่พิมพ์เอง</b> <span class="xs muted">(กดเพื่อเอาออก)</span><div class="ce-dishes">${own.map(x => `<button type="button" class="chip sm on-teal" data-ce="gDish" data-i="${i}" data-v="${H(x)}">✓ ${H(x)} ✕</button>`).join('')}</div></div>` : ''}
        <div class="row" style="gap:6px;margin-top:8px"><input class="input sm" style="flex:1;min-width:0" data-gnew="${i}" placeholder="เมนูนอกรายการ พิมพ์แล้วกดเพิ่ม" aria-label="เพิ่มเมนูอาหารเอง"><button type="button" class="btn sm ghost" data-ce="gNew" data-i="${i}">+ เพิ่ม</button></div>
        <div class="xs ${g.d && g.d.length ? 'muted' : 'red'}" style="margin-top:6px">${g.d && g.d.length ? `เลือกไว้ ${g.d.length} จาน: ${H(g.d.join(', '))}` : 'ยังไม่ได้เลือกเมนูอาหาร'}</div></div>`;
    }
    const autoName = i => { if (!auto[i]) return; const g = draft.groups[i], ns = LIB.filter(c => opens[i].has(c.id)).map(c => c.n); g.n = ns.length ? 'ประเภท' + ns.join(' / ') : ''; };
    function addDish(i) {
      const inp = modal.querySelector(`[data-gnew="${i}"]`), v = inp ? inp.value.trim() : '', g = draft.groups[i];
      if (!v) return;
      if (!has(g, v)) g.d.push(v);
      draw(); const n = modal.querySelector(`[data-gnew="${i}"]`); if (n) n.focus();
    }
    function draw() {
      const y = modal.scrollTop, pkg = draft.cat === 'package';
      modal.querySelector('#ceBody').innerHTML = `
        <h2>${orig ? 'แก้ไข ' + H(orig.name) : 'เพิ่มเมนู / แพ็กเกจ'}</h2>
        <div class="grid g2">
          <div><label class="f">ประเภท</label><select class="input" data-top="cat">${D.FOOD_CATS.filter(c => c.id !== 'all').map(c => `<option value="${c.id}" ${draft.cat === c.id ? 'selected' : ''}>${H(c.name)}</option>`).join('')}</select></div>
          <div><label class="f">ชื่อ${pkg ? 'แพ็กเกจ' : 'เมนู'} *</label><input class="input" data-top="name" value="${H(draft.name)}" placeholder="${pkg ? 'เช่น Standard Package' : 'เช่น Morning Bright'}"></div>
          <div><label class="f">ราคา (บาท) *</label><input class="input" data-top="price" inputmode="decimal" value="${H(draft.price)}"></div>
          <div><label class="f">ต่อ</label><input class="input" data-top="unit" list="ceUnits" value="${H(draft.unit)}"><datalist id="ceUnits">${UNITS.map(u => `<option>${u}</option>`).join('')}</datalist></div>
          <div><label class="f">คำอธิบายสั้น</label><input class="input" data-top="sub" value="${H(draft.sub || '')}" placeholder="${pkg ? 'เช่น 2 วัน 1 คืน' : 'เช่น 2 ชม.'}"></div>
          <div><label class="f">ขั้นต่ำ (ท่าน/วัน)</label><input class="input" data-top="min" inputmode="numeric" value="${H(draft.min || '')}" placeholder="ไม่บังคับ"></div>
          <div><label class="f">สถานที่ (ถ้ามี)</label><input class="input" data-top="place" value="${H(draft.place || '')}"></div>
          <div><label class="f">ป้ายและความเหมาะสม</label><div class="row wrap" style="gap:6px">
            <button type="button" class="chip ${draft.best ? 'on' : ''}" data-ce="best">ขายดี</button>
            ${['lunch', 'coffee'].includes(draft.cat) ? `<button type="button" class="chip ${draft.rc ? 'on' : ''}" data-ce="rc" title="ใช้หักค่าห้องประชุมในงานประชุม">หักค่าห้องประชุมได้</button>` : ''}
            ${TAGS.map(([k, l]) => `<button type="button" class="chip ${draft.tags.includes(k) ? 'on-teal' : ''}" data-ce="tag" data-v="${k}">${l}</button>`).join('')}</div></div>
        </div>

        <h3 style="margin:20px 0 8px">รูปหลัก</h3>
        <div class="ce-photos">${draft.photos.map((p, i) => thumb(p, 'photo', i, 'เปลี่ยนรูป')).join('')}<button type="button" class="ce-add-ph" data-ce="photoAdd">+ อัปโหลดรูป<small>เลือกได้หลายรูป</small></button></div>

        <div class="between" style="margin:20px 0 8px"><h3>${pkg ? 'รายการในแพ็กเกจ' : 'รายละเอียดเมนู'}</h3><span class="xs muted">กดช่องรูปเพื่ออัปโหลดรูปของรายการ</span></div>
        <div class="ce-items">${draft.items.map((x, i) => `<div class="ce-row">
          ${thumb(x.img, 'itemImg', i, 'อัปโหลดรูปรายการ')}
          <input class="input sm ce-name" data-item="${i}" data-f="name" value="${H(x.name)}" placeholder="${pkg ? 'เช่น Coffee break' : 'เช่น ชา กาแฟ น้ำผลไม้'}" aria-label="ชื่อรายการ">
          <span class="stepper ce-qty"><button type="button" class="minus" data-ce="qty" data-i="${i}" data-d="-1" aria-label="ลด">−</button><input data-item="${i}" data-f="qty" inputmode="numeric" value="${H(x.qty)}" placeholder="–" aria-label="จำนวน"><button type="button" class="plus" data-ce="qty" data-i="${i}" data-d="1" aria-label="เพิ่ม">+</button></span>
          <input class="input sm ce-unit" data-item="${i}" data-f="unit" list="ceItemUnits" value="${H(x.unit)}" placeholder="หน่วย" aria-label="หน่วย">
          <input class="input sm ce-detail" data-item="${i}" data-f="detail" value="${H(x.detail)}" placeholder="รายละเอียดเพิ่มเติม" aria-label="รายละเอียด">
          <span class="ce-ord"><button type="button" class="icon-btn" data-ce="up" data-i="${i}" aria-label="เลื่อนขึ้น" ${i ? '' : 'disabled'}>↑</button><button type="button" class="icon-btn" data-ce="down" data-i="${i}" aria-label="เลื่อนลง" ${i < draft.items.length - 1 ? '' : 'disabled'}>↓</button><button type="button" class="icon-btn" data-ce="del" data-i="${i}" aria-label="ลบรายการ" style="color:var(--red)">${ICON.trash}</button></span>
          <div class="ce-preview xs muted">${H(D.itemText(x)) || '&nbsp;'}</div>
        </div>`).join('')}</div>
        <datalist id="ceItemUnits">${ITEM_UNITS.map(u => `<option>${u}</option>`).join('')}</datalist>
        <button type="button" class="add-row" style="padding:12px 0" data-ce="add">+ เพิ่มรายการ</button>

        <div class="between" style="margin:20px 0 8px"><h3>ให้ลูกค้าเลือกอาหาร</h3><button type="button" class="chip ${draft.groups ? 'on' : ''}" data-ce="grpOn">${draft.groups ? 'เปิดอยู่' : 'ปิดอยู่'}</button></div>
        ${draft.groups ? `<p class="xs muted" style="margin:-4px 0 8px">แต่ละหมวด: ตั้งชื่อหมวด › เลือกประเภทอาหาร › ติ๊กเมนูอาหารในประเภทนั้น · หมวดที่ไม่ได้ติ๊กเมนูอาหาร ระบบไม่บันทึก</p>
        ${SRC.length ? `<div class="row wrap" style="gap:6px;margin:0 0 10px"><label class="xs muted" for="ceCopy">ใช้หมวดอาหารของเมนูอื่นเป็นตั้งต้น</label><select class="input sm" id="ceCopy" style="flex:1;min-width:180px;max-width:100%"><option value="">เลือกเมนู…</option>${SRC.map(f => `<option value="${H(f.id)}">${H(f.name)} (${f.groups.length} หมวด)</option>`).join('')}</select><button type="button" class="btn sm ghost" data-ce="grpCopy">ใช้เป็นตั้งต้น</button></div>` : ''}
        <div class="ce-grps">${draft.groups.map((g, i) => grpBox(g, i)).join('')}</div>
        <button type="button" class="add-row" style="padding:12px 0" data-ce="grpAdd">+ เพิ่มหมวด</button>` : ''}
        <div class="between" style="margin:16px 0 8px"><h3>คิดราคาแบบโต๊ะ</h3><button type="button" class="chip ${draft.tbl ? 'on' : ''}" data-ce="tblOn">${draft.tbl ? 'เปิดอยู่' : 'ปิดอยู่'}</button></div>
        ${draft.tbl ? `<div class="grid g3"><div><label class="f">ราคาแพ็กเกจรวม (ท่าน/โต๊ะ)</label><input class="input" data-tbl="base" inputmode="numeric" value="${H(draft.tbl.base)}"></div><div><label class="f">ท่านที่เพิ่ม (บาท/ท่าน)</label><input class="input" data-tbl="ex" inputmode="decimal" value="${H(draft.tbl.ex)}"></div><div><label class="f">ไม่เกิน (ท่าน/โต๊ะ)</label><input class="input" data-tbl="max" inputmode="numeric" value="${H(draft.tbl.max)}"></div></div>` : ''}

        <div class="small red" style="min-height:20px;margin-top:6px" role="alert">${H(err)}</div>
        ${busy ? `<div class="small teal">กำลังอัปโหลดรูป ${busy} รูป…</div>` : ''}
        <div class="acts" style="flex-wrap:wrap">${orig ? '<button type="button" class="btn ghost" data-ce="remove" style="color:var(--red);margin-right:auto">ลบเมนูนี้</button>' : ''}<button type="button" class="btn ghost" data-act="closeModal">ยกเลิก</button><button type="button" class="btn red" data-ce="save" ${busy ? 'disabled' : ''}>บันทึก</button></div>`;
      modal.scrollTop = y;
    }

    async function upload(files, put) {
      if (!files.length) return;
      busy += files.length; err = ''; draw();
      for (const f of files) {
        try { put(await storeImage(f)); }
        catch (e) { err = e.message || 'อัปโหลดรูปไม่สำเร็จ'; }
        busy--; draw();
      }
    }

    modal.addEventListener('input', e => {
      const t = e.target;
      if (t.dataset.top) {
        draft[t.dataset.top] = t.value;
        if (t.dataset.top === 'cat') draw();
      } else if (t.dataset.grp != null) {
        const gi = Number(t.dataset.grp), g = draft.groups[gi], f = t.dataset.f;
        if (f === 'n') auto[gi] = !t.value.trim();
        g[f] = f === 'd' ? t.value.split('\n').map(x => x.trim()).filter(Boolean) : f === 'pick' ? Math.max(1, parseInt(t.value, 10) || 1) : t.value;
      } else if (t.dataset.tbl != null) {
        draft.tbl[t.dataset.tbl] = t.value;
      } else if (t.dataset.item != null) {
        const x = draft.items[Number(t.dataset.item)];
        x[t.dataset.f] = t.dataset.f === 'qty' ? (t.value.trim() === '' ? '' : Math.max(0, parseInt(t.value, 10) || 0)) : t.value;
        const pv = t.closest('.ce-row').querySelector('.ce-preview'); if (pv) pv.textContent = D.itemText(x) || ' ';
      }
    });
    modal.addEventListener('keydown', e => { const t = e.target; if (e.key === 'Enter' && t.dataset && t.dataset.gnew != null) { e.preventDefault(); addDish(Number(t.dataset.gnew)); } });
    modal.addEventListener('click', async e => {
      const b = e.target.closest('[data-ce]'); if (!b) return;
      const i = Number(b.dataset.i), act = b.dataset.ce;
      if (act === 'best') { draft.best = !draft.best; draw(); }
      if (act === 'rc') { draft.rc = !draft.rc; draw(); }
      if (act === 'grpOn') { if (draft.groups) { delete draft.groups; opens.length = auto.length = 0; } else { draft.groups = [{ n: '', pick: 1, d: [] }]; opens.splice(0, opens.length, new Set()); auto.splice(0, auto.length, true); } draw(); }
      if (act === 'grpAdd') { draft.groups.push({ n: '', pick: 1, d: [] }); opens.push(new Set()); auto.push(true); draw(); }
      if (act === 'grpDel') { draft.groups.splice(i, 1); opens.splice(i, 1); auto.splice(i, 1); if (!draft.groups.length) delete draft.groups; draw(); }
      if (act === 'gCat') { const o = opens[i], c = b.dataset.c; if (o.has(c)) o.delete(c); else o.add(c); autoName(i); draw(); }
      if (act === 'gDish') { const g = draft.groups[i], v = b.dataset.v, j = g.d.findIndex(y => D.dishKey(y) === D.dishKey(v)); if (j >= 0) g.d.splice(j, 1); else g.d.push(v); draw(); }
      if (act === 'gAll' || act === 'gNone') { const g = draft.groups[i], c = LIB.find(x => x.id === b.dataset.c); if (c) { if (act === 'gAll') c.d.forEach(x => { if (!has(g, x)) g.d.push(x); }); else g.d = g.d.filter(x => !c.d.some(y => D.dishKey(y) === D.dishKey(x))); } draw(); }
      if (act === 'gNew') addDish(i);
      if (act === 'grpCopy') {
        const sel = modal.querySelector('#ceCopy'), src = SRC.find(f => f.id === (sel && sel.value));
        if (!src) { App.toast('เลือกเมนูที่จะใช้เป็นตั้งต้นก่อน'); return; }
        const keep = draft.groups.filter(g => g.n || (g.d && g.d.length)), add = JSON.parse(JSON.stringify(src.groups));
        draft.groups = keep.concat(add);
        opens.splice(0, opens.length, ...draft.groups.map(openOf)); auto.splice(0, auto.length, ...draft.groups.map(() => false));
        App.toast('ใช้หมวดอาหาร ' + add.length + ' หมวดจาก ' + src.name + ' แล้ว — แก้หรือติ๊กเพิ่มได้'); draw();
      }
      if (act === 'tblOn') { if (draft.tbl) delete draft.tbl; else { draft.tbl = { base: 8, max: 10, ex: 50 }; if (!/โต๊ะ/.test(draft.unit || '')) draft.unit = 'โต๊ะ'; } draw(); }
      if (act === 'tag') { const k = b.dataset.v, j = draft.tags.indexOf(k); if (j >= 0) draft.tags.splice(j, 1); else draft.tags.push(k); draw(); }
      if (act === 'add') { draft.items.push({ name: '', qty: '', unit: '', detail: '', img: null }); draw(); const ins = modal.querySelectorAll('.ce-name'); ins[ins.length - 1].focus(); }
      if (act === 'del') { draft.items.splice(i, 1); draw(); }
      if (act === 'up' && i > 0) { [draft.items[i - 1], draft.items[i]] = [draft.items[i], draft.items[i - 1]]; draw(); }
      if (act === 'down' && i < draft.items.length - 1) { [draft.items[i + 1], draft.items[i]] = [draft.items[i], draft.items[i + 1]]; draw(); }
      if (act === 'qty') { const x = draft.items[i], n = (x.qty === '' ? 0 : Number(x.qty)) + Number(b.dataset.d); x.qty = n <= 0 ? '' : n; draw(); }
      if (act === 'photoAdd') upload(await pickFiles(true), url => draft.photos.push(url));
      if (act === 'photo') upload(await pickFiles(false), url => { draft.photos[i] = url; });
      if (act === 'photoDel') { draft.photos.splice(i, 1); draw(); }
      if (act === 'itemImg') upload(await pickFiles(false), url => { draft.items[i].img = url; });
      if (act === 'itemImgDel') { draft.items[i].img = null; draw(); }
      if (act === 'remove') {
        App.confirm(`ลบ “${orig.name}” ออกจากรายการจัดเลี้ยง? (ใบเสนอราคาเดิมที่มีเมนูนี้จะไม่เปลี่ยน)`, () => {
          const j = D.FOOD.findIndex(f => f.id === orig.id); if (j >= 0) D.FOOD.splice(j, 1);
          saveCatalog(); App.render(); App.toast('ลบ ' + orig.name + ' แล้ว');
        }, 'ลบเมนู');
      }
      if (act === 'save') {
        draft.name = String(draft.name || '').trim();
        const price = parseFloat(String(draft.price).replace(/,/g, ''));
        if (!draft.name) { err = 'กรุณาใส่ชื่อ'; draw(); return; }
        if (!(price >= 0)) { err = 'ราคาไม่ถูกต้อง'; draw(); return; }
        draft.price = price;
        if (!['lunch', 'coffee'].includes(draft.cat)) delete draft.rc; else if (!draft.rc) delete draft.rc;
        draft.unit = String(draft.unit || '').trim() || 'ท่าน';
        draft.min = draft.min === '' || draft.min == null ? '' : Math.max(0, parseInt(draft.min, 10) || 0) || '';
        if (draft.groups && draft.groups.some(g => !String(g.n || '').trim() && (g.d || []).length)) { err = 'ให้ลูกค้าเลือกอาหาร: ใส่ชื่อหมวดของทุกหมวดที่ติ๊กเมนูอาหารไว้'; draw(); return; }
        if (draft.groups) { draft.groups = draft.groups.map(g => ({ n: String(g.n || '').trim(), pick: Math.max(1, parseInt(g.pick, 10) || 1), d: (g.d || []).map(x => String(x).trim()).filter(Boolean) })).filter(g => g.n && g.d.length); if (!draft.groups.length) delete draft.groups; }
        if (draft.tbl) { const t = draft.tbl, base = parseInt(t.base, 10) || 0, max = parseInt(t.max, 10) || 0, ex = parseFloat(String(t.ex).replace(/,/g, '')); if (!(base > 0) || !(max >= base) || !(ex >= 0)) { err = 'คิดราคาแบบโต๊ะ: ใส่จำนวนท่านต่อโต๊ะ และ “ไม่เกิน” ต้องไม่น้อยกว่าจำนวนท่านต่อโต๊ะ'; draw(); return; } draft.tbl = { base, max, ex }; }
        draft.items = draft.items.map(x => Object.assign(x, { name: String(x.name || '').trim(), unit: String(x.unit || '').trim(), detail: String(x.detail || '').trim() })).filter(x => x.name || x.detail || x.img);
        if (orig) Object.keys(orig).forEach(k => delete orig[k]);
        const target = orig || {};
        Object.assign(target, draft);
        if (!orig) { target.id = 'c-' + U.uid(); D.FOOD.push(target); }
        D.normFood(target);
        saveCatalog(); App.closeModal(); App.render();
        App.toast((orig ? 'บันทึก ' : 'เพิ่ม ') + target.name + ' แล้ว' + (orig ? ' — ราคาใหม่ใช้กับรายการที่เพิ่มใหม่' : ''));
      }
    });
    draw();
  }

  App.ACT.foodNew = () => { if (App.can('edit_prices')) openEditor(null); };
  App.ACT.foodEdit = el => { if (App.can('edit_prices')) openEditor(el.dataset.v); };
})(window);
