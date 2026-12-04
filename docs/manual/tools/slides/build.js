// training decks by department (th / en / my) from the manual's quick guides: one Slides deck per language
// usage: node build.js <manual dir> <lang> <out root>
const fs = require('fs'), path = require('path');
const [, , MAN, L, OUT] = process.argv;
global.window = {}; eval(fs.readFileSync(path.join(MAN, 'content.' + L + '.js'), 'utf8'));
const M = window.MANUAL[L], BLOB = JSON.parse(fs.readFileSync(path.join(__dirname, 'blobs.json'), 'utf8'))[L];
const NOW = process.env.NOW || new Date().toISOString().slice(0, 19) + 'Z';
const T = {
  th: { title: 'อบรมการใช้งานระบบ LUX ตามแผนก', sub: 'ระบบงานขาย ลักษวรรณ รีสอร์ท — งานประจำวันของแต่ละแผนก พร้อมรูปหน้าจอจริง',
    agenda: 'เนื้อหา', dept: 'แผนก', screen: 'หน้าจอจริง', foot: 'LÜX · อบรมตามแผนก', end: 'ศึกษาเพิ่มเติม',
    endLines: ['คู่มือฉบับเต็ม 3 ภาษา (ไทย · English · မြန်မာ) — เปิดได้ทุกเครื่อง', 'เข้าระบบ: luckswan-sales.it-luckswan.workers.dev', 'ลืมรหัสผ่านหรือมีปัญหา: ติดต่อผู้ดูLแลระบบ โทร 053-750-855'.replace('ดูL', 'ดู')],
    budget: 640, open: 'เปิดอบรม', closeD: 'ปิดท้าย: แหล่งข้อมูลเพิ่มเติม' },
  en: { title: 'LUX Training by Department', sub: 'Luck Swan Resort sales system — each department’s daily work, with real screens',
    agenda: 'Contents', dept: 'Department', screen: 'Real screen', foot: 'LÜX · Training by department', end: 'Learn more',
    endLines: ['The full manual in 3 languages (ไทย · English · မြန်မာ) — opens on any device', 'Sign in: luckswan-sales.it-luckswan.workers.dev', 'Forgot your password or stuck? Call the administrator on 053-750-855'],
    budget: 620, open: 'Opening', closeD: 'Closing: where to learn more' },
  my: { title: 'LUX ဌာနအလိုက် သင်တန်း', sub: 'Luck Swan Resort အရောင်းစနစ် — ဌာနတစ်ခုချင်း၏ နေ့စဉ်အလုပ်၊ တကယ့်မျက်နှာပြင်ပုံများနှင့်',
    agenda: 'မာတိကာ', dept: 'ဌာန', screen: 'တကယ့်မျက်နှာပြင်', foot: 'LÜX · ဌာနအလိုက် သင်တန်း', end: 'ထပ်မံလေ့လာရန်',
    endLines: ['ဘာသာ 3 မျိုး (ไทย · English · မြန်မာ) ဖြင့် လက်စွဲအပြည့် — စက်တိုင်းတွင် ဖွင့်နိုင်သည်', 'စနစ်သို့ ဝင်ရန်: luckswan-sales.it-luckswan.workers.dev', 'စကားဝှက်မေ့လျှင် သို့မဟုတ် အခက်အခဲရှိလျှင်: စနစ်စီမံသူ 053-750-855 ကို ဆက်သွယ်ပါ'],
    budget: 560, open: 'ဖွင့်ပွဲ', closeD: 'နိဂုံး: ထပ်မံလေ့လာရန်' }
}[L];
const ORDER = ['q-all', 'q-sales', 'q-manager', 'q-ops', 'q-acc', 'q-hr', 'q-admin'];
const EXTRA = { 'q-sales': ['quote-dish', 'quote-save'] }; // new in 1.9: show them to sales
const H = s => String(s).replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;').replace(/"/g, '&quot;');
const short = t => t.replace(/\s*\(.*\)\s*$/, '').trim(); // "ฝ่ายขาย (พนักงานขาย)" → "ฝ่ายขาย"
const shotOf = img => { for (const c of M.chapters) for (const s of c.shots || []) { const n = typeof s === 'string' ? s : s.img; if (n === img) return { ch: c, cap: typeof s === 'string' ? '' : s.cap }; } return null; };
const slides = [], sections = {};
const add = (id, html) => { slides.push([id, html]); };
const foot = `<p class="foot">${H(T.foot)}</p>`;

// cover
add('cover', `<section id="cover" class="s-dark s-cover">
<p class="mark">L<span class="o">Ü</span>X</p>
<h1 class="cover-t">${H(T.title)}</h1>
<p class="cover-s">${H(T.sub)}</p>
<p class="cover-f">Luck Swan Resort · ${H(M.ui.version)} ${H(M.meta.version)} · ${H(M.meta.updated)}</p>
<aside>${H(M.meta.intro || '')}</aside>
</section>`);
sections.s0 = { description: T.open, start: 'cover' };

// contents
const Q = ORDER.map(id => M.quick.find(q => q.id === id));
add('agenda', `<section id="agenda" class="s-light s-foot">
<p class="eyebrow">${H(M.ui.quick)}</p>
<h2>${H(T.agenda)}</h2>
<div class="agenda">${Q.map((q, i) => `<div class="ag"><p class="ag-n">${i + 1}</p><p class="ag-t">${H(short(q.title))}</p></div>`).join('')}</div>
${foot}
</section>`);

Q.forEach((q, qi) => {
  const k = q.id.replace(/^q-/, ''), name = short(q.title);
  // divider: menus and what this department can do
  add(k, `<section id="${k}" class="s-dark s-div">
<p class="div-n">${H(T.dept)} ${qi + 1} / ${Q.length}</p>
<h1 class="div-t">${H(q.title)}</h1>
<p class="div-m"><b>${H(M.ui.menu)}:</b> ${H(q.menus)}</p>
${(q.can || []).length ? `<p class="div-c">${H(M.ui.can)}</p><div class="pills">${q.can.map(c => `<p class="pill">${H(c)}</p>`).join('')}</div>` : ''}
<aside>${H(q.title)} — ${H(M.ui.menu)}: ${H(q.menus)}</aside>
</section>`);
  sections['d' + (qi + 1)] = { description: q.title, start: k };
  // daily steps, a few per slide
  const pages = []; let cur = [], n = 0;
  q.steps.forEach((s, i) => { if (cur.length && (n + s.length > T.budget || cur.length >= 4)) { pages.push(cur); cur = []; n = 0; } cur.push([i + 1, s]); n += s.length; });
  if (cur.length) pages.push(cur);
  pages.forEach((pg, pi) => {
    const id = `${k}-steps${pi + 1}`;
    add(id, `<section id="${id}" class="s-light s-foot">
<p class="eyebrow">${H(name)}</p>
<h2>${H(M.ui.daily)}${pages.length > 1 ? ` <span class="part">${pi + 1}/${pages.length}</span>` : ''}</h2>
<div class="steps">${pg.map(([no, s], j) => `<div class="step" style="--i:${j}"><p class="step-n">${no}</p><p class="step-t">${H(s)}</p></div>`).join('')}</div>
${foot}
<aside>${H(pg.map(([no, s]) => no + '. ' + s).join('\n'))}</aside>
</section>`);
  });
  // real screens
  const imgs = [...new Set([...(q.shots || []), ...(EXTRA[q.id] || [])])].filter(n => BLOB[n]);
  imgs.forEach((img, si) => {
    const id = `${k}-screen${si + 1}`, info = shotOf(img) || { ch: { title: '', intro: '', steps: [] }, cap: '' };
    const intro = info.ch.intro && info.ch.intro.length <= 230 ? info.ch.intro : '';
    add(id, `<section id="${id}" class="s-light s-foot">
<p class="eyebrow">${H(name)} · ${H(T.screen)}</p>
<h2>${H(info.ch.title)}</h2>
<div class="screen"><div class="shot"><img src="${BLOB[img]}" alt="${H(info.cap || info.ch.title)}"></div>
<div class="side">${info.cap ? `<p class="cap">${H(info.cap)}</p>` : ''}${intro ? `<p class="intro">${H(intro)}</p>` : ''}</div></div>
${foot}
<aside>${H((info.ch.steps || []).slice(0, 4).map((s, i) => (i + 1) + '. ' + s).join('\n')).slice(0, 3900)}</aside>
</section>`);
  });
});

// closing
add('end', `<section id="end" class="s-dark s-end">
<p class="mark">L<span class="o">Ü</span>X</p>
<h1 class="div-t">${H(T.end)}</h1>
<div class="end-l">${T.endLines.map(t => `<p class="end-p">${H(t)}</p>`).join('')}</div>
<aside>${H(T.endLines.join('\n'))}</aside>
</section>`);
sections.s9 = { description: T.closeD, start: 'end' };

// files
const P = path.join(OUT, 'project'); fs.mkdirSync(path.join(P, 'slides'), { recursive: true });
const faces = {
  'bai-jamjuree': { family: 'Bai Jamjuree', href: 'https://fonts.googleapis.com/css2?family=Bai+Jamjuree:wght@600;700&display=swap' },
  'ibm-plex-sans-thai': { family: 'IBM Plex Sans Thai', href: 'https://fonts.googleapis.com/css2?family=IBM+Plex+Sans+Thai:wght@400;600&display=swap' }
};
if (L === 'my') faces['noto-sans-myanmar'] = { family: 'Noto Sans Myanmar', href: 'https://fonts.googleapis.com/css2?family=Noto+Sans+Myanmar:wght@400;600&display=swap' };
const deck = { v: 5, createdOnFiles: { v: 1, at: NOW }, lists: 'css', format: { v: 1, shared: ['project/deck.css'] }, title: T.title, cover: 'cover',
  order: slides.map(s => s[0]), sections, faces,
  designSystems: [{ title: 'LÜX Design System', namespace: 'lux', artifact: 'https://claude.ai/artifact/VtFMCHjb4oBby9sigoe4PU', version: '1791618462-1d8a', copiedAt: NOW }] };
fs.writeFileSync(path.join(P, 'deck.json'), JSON.stringify(deck, null, 1));
const MYF = L === 'my' ? "'Noto Sans Myanmar', " : '';
fs.writeFileSync(path.join(P, 'deck.css'), `/* LÜX: white first, colour only from the brand oranges; ink text on every orange fill */
:root{--surface:#FFFFFF;--canvas:#FAF9F7;--line:#ECE8E3;--line-soft:#F0EDE9;--ink:#1F1A17;--ink-2:#4D4743;--muted:#6E6862;--subtle:#8F8983;
--orange-600:#FE7E00;--orange-500:#FF9700;--amber-400:#FBA51A;--orange-ink:#A84F00;--orange-tint:#FFF1E0;--amber-tint:#FFF4DE;
--meeting:#2F5D80;--meeting-tint:#E8EFF6;--danger:#D92D20;--danger-ink:#B42318;--danger-tint:#FEF3F2;--success:#1E7B3C;--success-tint:#E7F5EC;
--on-ink:#F5F1EC;--on-ink-2:#CFC6BD}
body{font-family:${MYF}'IBM Plex Sans Thai',Tahoma,sans-serif;color:var(--ink)}
section{padding:128px;box-sizing:border-box;counter-increment:page}
h1,h2,h3{font-family:'Bai Jamjuree',${MYF}'IBM Plex Sans Thai',Tahoma,sans-serif}
.s-light{background:var(--canvas)}
.s-dark{background:var(--ink);color:var(--on-ink)}
.s-foot{padding:120px 128px 160px}
.foot{position:absolute;left:128px;bottom:64px;width:1664px;font-size:24px;color:var(--muted);margin:0}
.eyebrow{font-size:26px;font-weight:600;color:var(--orange-ink);margin:0 0 8px}
h2{font-size:56px;font-weight:600;line-height:1.2;margin:0 0 36px;color:var(--ink)}
.part{color:var(--muted);font-weight:600}
.mark{font-family:'Bai Jamjuree',Tahoma,sans-serif;font-size:56px;font-weight:700;letter-spacing:4px;margin:0;color:var(--on-ink)}
.mark .o{color:var(--orange-600)}
.s-cover{display:flex;flex-direction:column;justify-content:center;gap:28px}
.cover-t{font-size:96px;font-weight:700;line-height:1.15;margin:0;color:var(--on-ink);max-width:1500px}
.cover-s{font-size:34px;line-height:1.5;margin:0;color:var(--on-ink-2);max-width:1400px}
.cover-f{position:absolute;left:128px;bottom:96px;font-size:26px;margin:0;color:var(--amber-400)}
.agenda{display:grid;grid-template-columns:1fr 1fr;gap:20px 48px}
.ag{display:flex;align-items:center;gap:24px;background:var(--surface);border:1px solid var(--line);border-radius:14px;padding:20px 28px}
.ag-n{font-family:'Bai Jamjuree',Tahoma,sans-serif;font-size:36px;font-weight:700;margin:0;width:64px;height:64px;border-radius:999px;background:var(--orange-600);color:var(--ink);display:flex;align-items:center;justify-content:center;flex:none}
.ag-t{font-size:32px;font-weight:600;line-height:1.35;margin:0}
.s-div{display:flex;flex-direction:column;justify-content:center;gap:28px}
.div-n{font-size:30px;font-weight:600;color:var(--amber-400);margin:0}
.div-t{font-size:72px;font-weight:700;line-height:1.2;margin:0;color:var(--on-ink);max-width:1600px}
.div-m{font-size:30px;line-height:1.55;margin:0;color:var(--on-ink-2);max-width:1600px}
.div-m b{color:var(--on-ink)}
.div-c{font-size:26px;font-weight:600;color:var(--amber-400);margin:12px 0 0}
.pills{display:flex;flex-wrap:wrap;gap:14px}
.pill{font-size:28px;margin:0;padding:10px 26px;border-radius:999px;background:var(--orange-tint);color:var(--ink)}
.steps{display:flex;flex-direction:column;gap:20px}
.step{display:flex;gap:28px;align-items:flex-start;background:var(--surface);border:1px solid var(--line);border-radius:14px;padding:22px 32px;animation:rise .5s ease-out both;animation-delay:calc(var(--i) * 120ms)}
.step-n{font-family:'Bai Jamjuree',Tahoma,sans-serif;font-size:30px;font-weight:700;margin:0;width:56px;height:56px;border-radius:999px;background:var(--orange-600);color:var(--ink);display:flex;align-items:center;justify-content:center;flex:none}
.step-t{font-size:32px;line-height:1.5;margin:0;color:var(--ink)}
@keyframes rise{from{opacity:0;transform:translateY(16px)}to{opacity:1;transform:translateY(0)}}
.screen{display:flex;gap:48px;align-items:flex-start}
.shot{background:var(--surface);border:1px solid var(--line);border-radius:14px;padding:12px;flex:none}
.shot img{width:844px;height:540px;object-fit:contain;border-radius:8px;display:block}
.side{display:flex;flex-direction:column;gap:20px;width:720px}
.cap{font-size:32px;font-weight:600;line-height:1.45;margin:0;padding-left:20px;border-left:6px solid var(--orange-600)}
.intro{font-size:26px;line-height:1.6;margin:0;color:var(--ink-2)}
.s-end{display:flex;flex-direction:column;justify-content:center;gap:32px}
.end-l{display:flex;flex-direction:column;gap:18px}
.end-p{font-size:32px;line-height:1.5;margin:0;color:var(--on-ink-2);padding-left:24px;border-left:6px solid var(--orange-600)}
`);
for (const [id, html] of slides) fs.writeFileSync(path.join(P, 'slides', id + '.html'), html + '\n');
console.log(L, slides.length, 'slides');
