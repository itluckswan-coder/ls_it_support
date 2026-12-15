/* LUX FO — user management (admins only): add, edit role and branches, reset password, disable */
(function (g) {
  'use strict';
  const FO = g.FO, esc = FO.esc;
  const ROLE_NOTE = { fo: 'ปิดเวรสาขาที่ได้รับสิทธิ์', fo_head: 'ปิดเวร ตรวจหมายเหตุ ดู Dashboard', gm: 'ตรวจหมายเหตุ ดู Dashboard ทุกสาขาที่ได้รับสิทธิ์', acc: 'ดู Dashboard (เน้นการเงิน)', admin: 'ทำได้ทุกอย่าง และจัดการผู้ใช้' };
  let list = [], q = '';

  async function draw() {
    const box = document.getElementById('users');
    try { const j = await FO.api('/api/users'); list = j.users; } catch (e) { box.innerHTML = `<p class="dbmsg">${esc(e.message)}</p>`; return; }
    const rows = list.filter(u => !q || `${u.name} ${u.email} ${u.empCode || ''}`.toLowerCase().includes(q));
    const site = u => !u.sites || !u.sites.length || u.role === 'admin' ? 'ทุกสาขา' : u.sites.map(s => (FO.BRANCHES.find(b => b.id === s) || {}).short || s).join(', ');
    box.innerHTML = `<div class="pg-h"><div><span class="cap">ผู้ดูแลระบบ</span><h1>ผู้ใช้งาน</h1></div>
      <div class="filters"><input type="search" id="uQ" placeholder="ค้นหาชื่อ อีเมล รหัสพนักงาน" value="${esc(q)}" aria-label="ค้นหาผู้ใช้"><button id="uAdd">+ เพิ่มผู้ใช้</button></div></div>
      <div class="tiles">${Object.entries(FO.ROLE_TH).map(([k, n]) => `<div class="tile"><strong>${list.filter(u => u.role === k && u.status !== 'disabled').length}</strong><span>${esc(n)}</span></div>`).join('')}</div>
      <div class="box"><div class="scroll"><table class="dt"><thead><tr><th>ชื่อ</th><th>อีเมล / รหัสพนักงาน</th><th>บทบาท</th><th>สาขา</th><th>สถานะ</th><th>เข้าระบบล่าสุด</th><th></th></tr></thead><tbody>
      ${rows.map(u => `<tr><td><b>${esc(u.name)}</b>${u.id === FO.me.id ? ' <span class="st off">คุณ</span>' : ''}</td><td>${esc(u.email)}${u.empCode ? `<br><small>${esc(u.empCode)}</small>` : ''}</td>
        <td>${esc(FO.ROLE_TH[u.role] || u.role)}</td><td>${esc(site(u))}</td>
        <td>${u.status === 'disabled' ? '<span class="st off">ปิดใช้</span>' : u.mustChange ? '<span class="st na">รอตั้งรหัสใหม่</span>' : '<span class="st pass">ใช้งาน</span>'}</td>
        <td>${esc((u.lastLogin || '').replace('T', ' ').slice(0, 16) || '–')}</td>
        <td><div class="u-actions"><button class="ghost" data-edit="${esc(u.id)}">แก้ไข</button></div></td></tr>`).join('') || '<tr><td colspan="7" class="empty-msg">ไม่พบผู้ใช้</td></tr>'}</tbody></table></div></div>
      <div class="box"><h2>บทบาทในระบบ</h2><table class="dt"><tbody>${Object.entries(FO.ROLE_TH).map(([k, n]) => `<tr><td>${esc(n)}</td><td>${esc(ROLE_NOTE[k])}</td></tr>`).join('')}</tbody></table>
      <p class="note">พนักงานลาออก: แก้ไข › สถานะ ปิดใช้ (ประวัติการปิดเวรยังอยู่) · ลืมรหัสผ่าน: แก้ไข › ใส่รหัสผ่านชั่วคราว แล้วบอกทางโทรศัพท์หรือพูดต่อหน้า</p></div>`;
    box.querySelector('#uQ').oninput = e => { q = e.target.value.trim().toLowerCase(); clearTimeout(draw.t); draw.t = setTimeout(draw, 250); };
    box.querySelector('#uAdd').onclick = () => edit(null);
    box.querySelectorAll('[data-edit]').forEach(b => b.onclick = () => edit(list.find(u => u.id === b.dataset.edit)));
  }

  function edit(u) {
    const isNew = !u; u = u || { role: 'fo', sites: ['boutique'], status: 'active' };
    const d = document.createElement('dialog'); d.className = 'dlg';
    d.innerHTML = `<form id="uf" novalidate><h2>${isNew ? 'เพิ่มผู้ใช้' : 'แก้ไขผู้ใช้'}</h2>
      <label>ชื่อ-นามสกุล<input name="name" value="${esc(u.name || '')}" required></label>
      <label>อีเมล<input name="email" type="email" value="${esc(u.email || '')}" required></label>
      <label>รหัสพนักงาน (ใช้แทนอีเมลตอนเข้าสู่ระบบได้)<input name="empCode" value="${esc(u.empCode || '')}"></label>
      <label>บทบาท<select name="role">${Object.entries(FO.ROLE_TH).map(([k, n]) => `<option value="${k}" ${u.role === k ? 'selected' : ''}>${esc(n)}</option>`).join('')}</select></label>
      <fieldset style="border:0;padding:0;margin:0"><legend class="cap">สาขาที่เข้าได้ (ไม่เลือก = ทุกสาขา)</legend><div class="sites">${FO.BRANCHES.map(b => `<label class="chk"><input type="checkbox" name="site" value="${b.id}" ${(u.sites || []).includes(b.id) ? 'checked' : ''}> ${esc(b.short)}</label>`).join('')}</div></fieldset>
      ${isNew ? '' : `<label>สถานะ<select name="status"><option value="active" ${u.status !== 'disabled' ? 'selected' : ''}>ใช้งาน</option><option value="disabled" ${u.status === 'disabled' ? 'selected' : ''}>ปิดใช้ (ลาออก/พักงาน)</option></select></label>`}
      <label>${isNew ? 'รหัสผ่านชั่วคราว (8 ตัวขึ้นไป)' : 'รีเซ็ตรหัสผ่าน (เว้นว่าง = ไม่เปลี่ยน)'}<input name="password" type="text" autocomplete="off" ${isNew ? 'required' : ''}></label>
      <p class="note">ผู้ใช้จะถูกขอให้ตั้งรหัสผ่านของตัวเองตอนเข้าสู่ระบบครั้งถัดไป</p>
      <p class="lg-err" id="ufErr" role="alert"></p>
      <div class="row"><button type="button" class="ghost" id="ufCancel">ยกเลิก</button><button id="ufSave">${isNew ? 'เพิ่มผู้ใช้' : 'บันทึก'}</button></div></form>`;
    document.body.append(d); d.showModal();
    const close = () => { d.close(); d.remove(); };
    d.querySelector('#ufCancel').onclick = close;
    d.querySelector('#uf').addEventListener('submit', async e => {
      e.preventDefault(); const f = e.target, err = d.querySelector('#ufErr'); err.textContent = '';
      const body = { name: f.name.value, email: f.email.value, empCode: f.empCode.value, role: f.role.value, sites: [...f.querySelectorAll('[name=site]:checked')].map(x => x.value) };
      if (!isNew) body.status = f.status.value;
      if (f.password.value) body.password = f.password.value;
      d.querySelector('#ufSave').disabled = true;
      try { await FO.api(isNew ? '/api/users' : '/api/users/' + u.id, { method: isNew ? 'POST' : 'PUT', body }); close(); FO.toast(isNew ? 'เพิ่มผู้ใช้แล้ว' : 'บันทึกแล้ว'); FO.loadUsers(); draw(); }
      catch (x) { err.textContent = x.message; d.querySelector('#ufSave').disabled = false; }
    });
  }
  FO.usersPage = draw;
})(window);
