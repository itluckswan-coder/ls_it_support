// The training decks as plain web pages on the LUX site (sales-app/training/), for any browser without signing in.
// Reads the decks build.js made (<decks>/<lang>/project/…), swaps each uploaded picture for a copy beside the pages,
// and writes training/index.html (pick a language) and training/<lang>.html (a slideshow: arrows, swipe, tap, full screen).
// usage: node web.js <decks dir> <manual img dir> <sales-app dir>
const fs = require('fs'), path = require('path');
const [, , DECKS, IMG, APP] = process.argv;
const OUT = path.join(APP, 'training'); fs.mkdirSync(path.join(OUT, 'img'), { recursive: true });
const blobs = JSON.parse(fs.readFileSync(path.join(__dirname, 'blobs.json'), 'utf8'));
const LANGS = [['th', 'ไทย', 'อบรมการใช้งานระบบ LUX ตามแผนก'], ['en', 'English', 'LUX Training by Department'], ['my', 'မြန်မာ', 'LUX ဌာနအလိုက် သင်တန်း']];
const UI = {
  th: { prev: 'ก่อนหน้า', next: 'ถัดไป', full: 'เต็มจอ', home: 'เลือกภาษา', hint: 'ใช้ปุ่มลูกศร ปัดซ้าย-ขวา หรือแตะขอบจอเพื่อเปลี่ยนหน้า' },
  en: { prev: 'Previous', next: 'Next', full: 'Full screen', home: 'Languages', hint: 'Use the arrow keys, swipe, or tap the sides to change slides' },
  my: { prev: 'ယခင်', next: 'နောက်', full: 'မျက်နှာပြင်အပြည့်', home: 'ဘာသာစကား', hint: 'မြှားခလုတ်၊ ဘယ်ညာပွတ်ဆွဲခြင်း သို့မဟုတ် ဘေးဘက်ကို ထိ၍ စာမျက်နှာပြောင်းပါ' }
};
const H = s => String(s).replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;').replace(/"/g, '&quot;');
const VIEWER_CSS = `html,body{margin:0;height:100%;background:#1F1A17;overflow:hidden}
.stage{position:fixed;inset:0;display:flex;align-items:center;justify-content:center}
.frame{width:1920px;height:1080px;position:relative;transform-origin:center center;flex:none;box-shadow:0 10px 40px rgba(0,0,0,.4)}
.frame section{position:absolute;inset:0;width:1920px;height:1080px;display:none;overflow:hidden}
.frame section.on{display:flex}.frame section.on:not(.s-cover):not(.s-div):not(.s-end){display:block}
.frame section aside{display:none}
.bar{position:fixed;left:0;right:0;bottom:0;display:flex;align-items:center;gap:8px;padding:8px max(12px,env(safe-area-inset-right)) calc(8px + env(safe-area-inset-bottom)) max(12px,env(safe-area-inset-left));background:rgba(31,26,23,.86);color:#F5F1EC;font:14px 'IBM Plex Sans Thai',Tahoma,sans-serif;transition:opacity .3s}
.bar button,.bar a{background:#3A332F;color:#F5F1EC;border:0;border-radius:999px;padding:8px 16px;font:inherit;cursor:pointer;text-decoration:none}
.bar button:focus-visible,.bar a:focus-visible{outline:2px solid #FE7E00;outline-offset:2px}
.bar .n{min-width:72px;text-align:center}.bar .sp{flex:1}.bar .hint{opacity:.7;font-size:13px}
.bar.idle{opacity:0}
.bar button,.bar a{white-space:nowrap}
@media (max-width:1000px),(max-height:500px){.bar .hint{display:none}.bar button,.bar a{padding:6px 12px}.bar{padding-top:6px;padding-bottom:calc(6px + env(safe-area-inset-bottom))}}`;
const VIEWER_JS = `(function(){
var S=[].slice.call(document.querySelectorAll('.frame section')),F=document.querySelector('.frame'),bar=document.querySelector('.bar'),cnt=document.querySelector('.n'),i=0;
function fit(){var k=Math.min(innerWidth/1920,innerHeight/1080);F.style.transform='scale('+k+')';}
function go(n){i=Math.max(0,Math.min(S.length-1,n));S.forEach(function(s,j){s.classList.toggle('on',j===i);});cnt.textContent=(i+1)+' / '+S.length;try{history.replaceState(null,'','#'+(i+1));}catch(e){}}
var t;function wake(){bar.classList.remove('idle');clearTimeout(t);t=setTimeout(function(){bar.classList.add('idle');},3000);}
document.getElementById('prev').onclick=function(){go(i-1);};document.getElementById('next').onclick=function(){go(i+1);};
document.getElementById('full').onclick=function(){var d=document.documentElement;if(document.fullscreenElement){document.exitFullscreen();}else if(d.requestFullscreen){d.requestFullscreen().catch(function(){});}else if(d.webkitRequestFullscreen){d.webkitRequestFullscreen();}};
addEventListener('keydown',function(e){if(['ArrowRight','ArrowDown','PageDown',' '].indexOf(e.key)>=0){e.preventDefault();go(i+1);}else if(['ArrowLeft','ArrowUp','PageUp'].indexOf(e.key)>=0){e.preventDefault();go(i-1);}else if(e.key==='Home'){go(0);}else if(e.key==='End'){go(S.length-1);}wake();});
var x0=null;addEventListener('touchstart',function(e){x0=e.touches[0].clientX;wake();},{passive:true});
addEventListener('touchend',function(e){if(x0===null)return;var dx=e.changedTouches[0].clientX-x0;if(Math.abs(dx)>40)go(i+(dx<0?1:-1));x0=null;},{passive:true});
document.querySelector('.stage').addEventListener('click',function(e){wake();if(e.clientX>innerWidth*0.66)go(i+1);else if(e.clientX<innerWidth*0.33)go(i-1);});
addEventListener('mousemove',wake);addEventListener('resize',fit);
addEventListener('hashchange',function(){var n=parseInt(location.hash.slice(1),10);if(!isNaN(n)&&n-1!==i)go(n-1);});
var h=parseInt(location.hash.slice(1),10);fit();go(isNaN(h)?0:h-1);wake();})();`;
const copied = new Set();
for (const [L, name, title] of LANGS) {
  const P = path.join(DECKS, L, 'project'), deck = JSON.parse(fs.readFileSync(path.join(P, 'deck.json'), 'utf8'));
  const back = Object.fromEntries(Object.entries(blobs[L]).map(([n, u]) => [u, n]));
  const css = fs.readFileSync(path.join(P, 'deck.css'), 'utf8');
  const secs = deck.order.map(id => fs.readFileSync(path.join(P, 'slides', id + '.html'), 'utf8').replace(/src="(\/_blob\/[0-9a-f]+)"/g, (m, u) => {
    const f = back[u] + '-' + L + '.webp'; if (!copied.has(f)) { fs.copyFileSync(path.join(IMG, f), path.join(OUT, 'img', f)); copied.add(f); } return `src="img/${f}" loading="lazy"`;
  })).join('');
  const u = UI[L], my = L === 'my' ? '<link rel="stylesheet" href="https://fonts.googleapis.com/css2?family=Noto+Sans+Myanmar:wght@400;600&display=swap">' : '';
  fs.writeFileSync(path.join(OUT, L + '.html'), `<!doctype html>
<html lang="${L}"><head><meta charset="utf-8"><meta name="viewport" content="width=device-width,initial-scale=1,viewport-fit=cover">
<title>${H(title)}</title><link rel="stylesheet" href="../fonts.css">${my}
<style>${css}\n${VIEWER_CSS}</style></head><body>
<div class="stage"><div class="frame">${secs}</div></div>
<div class="bar"><a href="./">${H(u.home)}</a><button id="prev" aria-label="${H(u.prev)}">‹ ${H(u.prev)}</button><span class="n" aria-live="polite"></span><button id="next" aria-label="${H(u.next)}">${H(u.next)} ›</button><span class="hint">${H(u.hint)}</span><span class="sp"></span><button id="full">${H(u.full)}</button></div>
<script>${VIEWER_JS}</script></body></html>
`);
  console.log(L, deck.order.length, 'slides');
}
fs.writeFileSync(path.join(OUT, 'index.html'), `<!doctype html>
<html lang="th"><head><meta charset="utf-8"><meta name="viewport" content="width=device-width,initial-scale=1,viewport-fit=cover">
<title>LUX อบรมตามแผนก</title><link rel="stylesheet" href="../fonts.css">
<link rel="stylesheet" href="https://fonts.googleapis.com/css2?family=Noto+Sans+Myanmar:wght@400;600&display=swap">
<style>:root{--ink:#1F1A17;--canvas:#FAF9F7;--line:#ECE8E3;--orange:#FE7E00;--orange-ink:#A84F00;--muted:#6E6862}
body{margin:0;min-height:100vh;background:var(--canvas);color:var(--ink);font:16px 'IBM Plex Sans Thai','Noto Sans Myanmar',Tahoma,sans-serif;display:flex;align-items:center;justify-content:center;padding:24px max(16px,env(safe-area-inset-right)) 24px max(16px,env(safe-area-inset-left));box-sizing:border-box}
main{max-width:860px;width:100%}.mark{font:700 40px 'Bai Jamjuree',Tahoma,sans-serif;letter-spacing:3px;margin:0}.mark span{color:var(--orange)}
h1{font:600 28px/1.35 'Bai Jamjuree','IBM Plex Sans Thai',Tahoma,sans-serif;margin:8px 0 6px}p.s{color:var(--muted);margin:0 0 24px}
.grid{display:grid;grid-template-columns:repeat(auto-fit,minmax(220px,1fr));gap:16px}
a.c{display:block;background:#fff;border:1px solid var(--line);border-radius:14px;padding:20px 22px;color:var(--ink);text-decoration:none}
a.c:hover,a.c:focus-visible{border-color:var(--orange);outline:none}a.c b{display:block;font:600 22px 'Bai Jamjuree','Noto Sans Myanmar',Tahoma,sans-serif;margin-bottom:6px}a.c span{color:var(--orange-ink);font-size:15px}</style></head><body><main>
<p class="mark">L<span>Ü</span>X</p><h1>อบรมการใช้งานระบบตามแผนก · Training by department</h1>
<p class="s">ลักษวรรณ รีสอร์ท · เลือกภาษา / Choose a language / ဘာသာစကား ရွေးပါ</p>
<div class="grid">${LANGS.map(([L, name, title]) => `<a class="c" href="${L}.html"><b>${H(name)}</b><span>${H(title)}</span></a>`).join('')}</div>
</main></body></html>
`);
console.log('pictures', copied.size);
