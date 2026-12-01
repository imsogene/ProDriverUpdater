"""Builds mockups/live/index.html: the redesign mockup (mockups/app-redesign.html) as a
live, phone-friendly prototype of the app as it is now: scan screens with the app's orb
(still at rest, the dial's faint glint, dots that orbit when pointed at, rings that open
into the gyroscope when Scan is pressed), real-feeling scans that end in the results,
page switches that fade and glide, results tabs whose highlight slides and whose rows
rise in, and a phone layout (the sidebar as a drawer, details as a sheet).
Run:  py -3.14 tools/build_live_mockup.py"""
import os
import shutil

ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
SRC = os.path.join(ROOT, "mockups", "app-redesign.html")
OUT_DIR = os.path.join(ROOT, "mockups", "live")
s = open(SRC, encoding="utf-8").read()


def rep(a, b, n=1):
    global s
    assert s.count(a) == n, (s.count(a), a[:80])
    s = s.replace(a, b)


def cut(start, end, new, keep_end=True):
    """Replace from `start` up to `end` (end kept) with new."""
    global s
    i = s.index(start)
    j = s.index(end, i)
    s = s[:i] + new + (s[j:] if keep_end else s[j + len(end):])


rep("<title>PRO Driver Updater Redesign</title>", "<meta charset=\"utf-8\">\n<title>PRO Driver Updater</title>\n"
    "<meta name=\"viewport\" content=\"width=device-width, initial-scale=1, viewport-fit=cover\">")

# ---- page frame: the app window fills the screen; no mockup toolbar ----------------------------
cut('<div class="mock">', '<div class="scroll">', "")
rep('<div class="scroll"><div class="win">', '<div class="win" id="win">')
rep('</div></div>\n\n<script>', '</div>\n<div class="scrim" id="scrim"></div>\n\n<script>')
rep('<div class="who"><div class="av" id="whoi"></div><div><b>Administrator</b><span>Version 1.2.0</span></div></div>',
    '<div class="who"><span>&copy; 2025-2027 Gene\'s PRO Apps Inc.</span></div>')
rep('<header class="top"><div>', '<header class="top"><button class="menu" id="menu" aria-label="Menu"></button><div class="ttl">')

CSS = r"""
/* ================= live prototype ================= */
body{padding-block:16px;height:100%}
html{height:100%}
.win{min-width:0;height:calc(100dvh - 32px);min-height:560px;max-width:1500px;margin:0 auto;background:var(--bg);
  grid-template-columns:var(--sw,218px) 1fr;transition:grid-template-columns .34s cubic-bezier(.2,0,0,1)}
.win.rail{--sw:72px}
.win.rail .nav button{font-size:0;gap:0;justify-content:center;padding:10px 0}
.win.rail .nav button svg{opacity:1}
.win.rail .nav button .badge,.win.rail .nav h6,.win.rail .brand div:last-child,.win.rail .who{display:none}
.win.rail .brand{padding:4px 7px 22px}
.side{overflow:hidden}
.main{background:radial-gradient(900px 360px at 50% -6%,rgba(124,92,255,.24),transparent 70%),var(--bg);position:relative;overflow:hidden}
.ghost{position:absolute;pointer-events:none;z-index:6;will-change:opacity,transform}
.who{padding:14px 22px;color:var(--dim);font-size:11px}
.top{align-items:center}
.top .ttl{flex:1;min-width:0}
.menu{width:38px;height:38px;border-radius:12px;display:grid;place-items:center;color:var(--soft);flex:none}
.menu:hover{background:var(--card)}
.menu svg{width:20px;height:20px}
.nav button svg{transition:opacity .15s}
:focus-visible{outline:2px solid var(--accent2);outline-offset:2px}

/* scan screen */
.sc{display:flex;flex-direction:column;align-items:center;text-align:center;min-height:100%;padding:4px 0 8px;gap:0}
.orbw{position:relative;flex:none;cursor:pointer;-webkit-tap-highlight-color:transparent;touch-action:manipulation}
.orbw canvas{display:block;width:100%;height:100%}
.oc{position:absolute;left:50%;top:50%;transform:translate(-50%,-50%);display:grid;justify-items:center;gap:6px;pointer-events:none;color:var(--text);font-weight:700}
.oc svg{stroke-width:1.9}
.oc .pct{font-size:var(--pct);font-weight:800;letter-spacing:-.02em;line-height:1}
.oc .lbl{font-size:12px;color:var(--muted);font-weight:500}
.oc .tile{border-radius:22%;display:grid;place-items:center;color:#fff;background:linear-gradient(135deg,var(--t0),var(--t1));box-shadow:0 10px 24px -10px var(--t1)}
.oc .pop{animation:pop .42s cubic-bezier(.3,1.5,.5,1) both}
@keyframes pop{from{transform:scale(.4);opacity:0}}
.sc .hint{color:var(--muted);margin:6px 0 0;font-size:13px;line-height:1.5;max-width:62ch;min-height:2.6em}
.abort{margin-top:12px;height:36px;padding:0 22px;border-radius:999px;border:1px solid rgba(251,113,133,.55);background:rgba(251,113,133,.07);font-weight:700}
.abort:hover{background:rgba(251,113,133,.16);color:var(--bad)}
.info{display:grid;grid-template-columns:1fr auto;gap:10px 24px;align-items:center;width:100%;max-width:880px;margin-top:18px;text-align:left}
.info h4{grid-column:1/-1;margin:0;font-size:16.5px;letter-spacing:-.01em}
.info ul{list-style:none;margin:0;padding:0;display:grid;gap:14px}
.info li{display:grid;grid-template-columns:28px 1fr;gap:4px 14px;align-items:start}
.info li svg{color:var(--accent2);width:22px;height:22px;margin-top:2px}
.info b{display:block;font-size:13.5px}.info span{color:var(--muted);font-size:12.3px;line-height:1.45}
.info img{width:172px;height:172px;object-fit:contain}
.chips{display:grid;grid-template-columns:repeat(var(--cols),minmax(0,240px));gap:10px;justify-content:center;width:100%;margin-top:18px}
.chip{display:flex;align-items:center;gap:12px;background:rgba(255,255,255,.05);border-radius:10px;height:44px;padding:0 12px;font-weight:700;font-size:12.5px;min-width:0}
.chip .st{width:18px;height:18px;border-radius:50%;border:1.5px solid rgba(140,136,159,.6);flex:none;display:grid;place-items:center;color:#fff}
.chip .st svg{width:12px;height:12px;stroke-width:2.8}
.chip.ok .st{background:var(--good);border-color:var(--good)}
.chip .nm{min-width:0;overflow:hidden;text-overflow:ellipsis;white-space:nowrap}
.chip .rs{margin-left:auto;color:var(--muted);font-weight:500;font-size:11.5px;white-space:nowrap}
.chip.ok .rs.good{color:var(--good)}.chip.ok .rs.bad{color:var(--bad)}.chip.ok .rs.warn{color:var(--warn)}
.chip.wait{color:rgba(245,244,251,.45)}
.spin{width:13px;height:13px;border-radius:50%;border:2px solid var(--accent);border-right-color:transparent;margin-left:auto;animation:spin .7s linear infinite;flex:none}
@keyframes spin{to{transform:rotate(360deg)}}

/* results: tabs with a sliding highlight, rows that rise in */
.tabs{position:relative;overflow-x:auto;scrollbar-width:none}
.tabs::-webkit-scrollbar{display:none}
.tabs button{z-index:1;background:rgba(255,255,255,.015);transition:color .25s;flex:none}
.tabs button.on{background:transparent;box-shadow:none;border-color:var(--line)}
.tabs .ind{position:absolute;bottom:0;top:0;left:0;width:0;border:1px solid var(--line2);border-bottom:0;border-radius:12px 12px 0 0;
  background:#12111c;box-shadow:inset 0 2px 0 var(--accent);z-index:0;pointer-events:none;transform:translateY(1px)}
.rise>*{animation:rise .34s cubic-bezier(.2,.8,.2,1) both;animation-delay:calc(var(--i,0) * 28ms)}
@keyframes rise{from{opacity:0;transform:translateY(16px)}}
.back{display:none}
.srch input{background:none;border:0;color:var(--text);font:inherit;outline:0;width:100%;min-width:0}
.srch input::placeholder{color:var(--dim)}
.srch:focus-within{border-color:rgba(139,92,246,.6)}

/* phone */
@media (max-width:820px){
  body{padding-block:0;padding-left:0;padding-right:0}
  .win{height:100dvh;min-height:0;border-radius:0;border:0;grid-template-columns:1fr}
  .win.rail{--sw:218px}
  .side{position:fixed;z-index:20;top:0;bottom:0;left:0;width:min(280px,84vw);transform:translateX(-102%);
    transition:transform .3s cubic-bezier(.2,0,0,1);padding-top:calc(22px + env(safe-area-inset-top,0px));
    padding-bottom:env(safe-area-inset-bottom,0px);padding-left:max(12px,env(safe-area-inset-left,0px))}
  .win.drawer .side{transform:none;box-shadow:24px 0 60px rgba(0,0,0,.6)}
  .scrim{position:fixed;inset:0;background:rgba(0,0,0,.5);z-index:15;opacity:0;pointer-events:none;transition:opacity .3s}
  .win.drawer~.scrim{opacity:1;pointer-events:auto}
  .winctl{display:none}
  .top{padding:12px max(14px,env(safe-area-inset-right,0px)) 12px max(10px,env(safe-area-inset-left,0px));gap:10px}
  .top .eyebrow{display:none}
  .top h2{font-size:19px}
  .top .acts .pill{display:none}
  .body{padding:14px max(14px,env(safe-area-inset-right,0px)) calc(14px + env(safe-area-inset-bottom,0px)) max(14px,env(safe-area-inset-left,0px))}
  .body .grid{grid-template-columns:1fr!important}
  .body .grid.acts4{grid-template-columns:repeat(2,1fr)!important}
  .body .grid[style*="repeat(4"]{grid-template-columns:repeat(2,1fr)!important}
  .wel3{margin-top:24px}
  .cores{grid-template-columns:repeat(4,1fr)}
  .row{flex-wrap:wrap}
  .res{min-height:0;border-radius:18px}
  .res-h{padding:14px 14px 10px;gap:10px}
  .srch{min-width:0;flex:1;max-width:60%}
  .tabs{padding:0 14px}
  .tabs button{padding:9px 13px;font-size:12.5px}
  .res-b{grid-template-columns:1fr;position:relative}
  .rl{border-right:0}
  .rr{padding-left:22px}
  .rd{position:absolute;inset:0;background:#0f0e18;transform:translateX(102%);transition:transform .3s cubic-bezier(.2,0,0,1);padding:18px 18px;z-index:3}
  .rd.intro{display:none}
  .res.det .rd{transform:none}
  .back{display:inline-flex;align-items:center;gap:6px;color:var(--accent2);font-weight:700;margin-bottom:12px;align-self:flex-start}
  .back svg{transform:rotate(90deg);width:16px;height:16px}
  .res-f{flex-wrap:wrap;gap:10px;padding:12px 14px}
  .res-f .note{display:none}
  .res-f .cnt{width:100%;margin:0}
  .res-f .pill.big{flex:1;justify-content:center;padding:0 12px;height:44px;font-size:13px}
  .info{grid-template-columns:1fr}
  .info img{grid-row:1;justify-self:center;width:140px;height:140px}
  .info h4{grid-row:2}
  .chips{grid-template-columns:1fr}
}
@media (prefers-reduced-motion:reduce){
  .rise>*,.oc .pop{animation:none}
  .win,.side,.rd{transition:none}
}
"""
rep("[hidden]{display:none!important}\n</style>", "[hidden]{display:none!important}\n" + CSS + "</style>")

# ---- results panel: sliding tab highlight, rows that rise, a back button for phones ----------
rep("""const R={""", """const R={""")
# rows shown per tab (the Uninstaller and Startup tabs filter their lists)
rep("""function resultsHTML(id){
 const d=R[id], rows=d.groups.flatMap(g=>g.rows), on=rows.filter(r=>r.on);""",
    """function shown(id,g,r){const d=R[id],t=d.tab;
 if(id==='uninstaller'){if(t===1)return (r.bytes||0)>=GB;if(t===2)return /2026/.test(r.sub||'');}
 if(id==='startup'){if(t===1)return r.on;if(t===2)return !r.on;if(t===3)return /missing/.test(r.sub||'');}
 return true}
function resultsHTML(id){
 const d=R[id], rows=d.groups.flatMap(g=>g.rows), on=rows.filter(r=>r.on);
 let ri_=0;""")
rep("""  left+=`<div class="rg ${g.open?'':'shut'}" data-a="open" data-g="${gi}">""",
    """  const vis=g.rows.filter(r=>shown(id,g,r)&&(!Q||r.name.toLowerCase().includes(Q)));if(!vis.length)return;
  left+=`<div class="rg ${g.open?'':'shut'}" style="--i:${ri_++}" data-a="open" data-g="${gi}">""")
rep("""  if(g.open)g.rows.forEach((r,ri)=>{""", """  if(g.open)g.rows.forEach((r,ri)=>{if(!vis.includes(r))return;""")
rep("""   left+=`<div class="rr ${d.sel&&d.sel[0]===gi&&d.sel[1]===ri?'sel':''}" data-a="row\"""",
    """   left+=`<div class="rr ${d.sel&&d.sel[0]===gi&&d.sel[1]===ri?'sel':''}" style="--i:${ri_++}" data-a="row\"""")
rep("""  det=`<div class="rd"><div class="row" style="margin-bottom:14px">""",
    """  det=`<div class="rd"><button class="back" data-a="row" data-g="${d.sel[0]}" data-r="${d.sel[1]}">${ic('chev')}Back</button><div class="row" style="margin-bottom:14px">""")
rep("""  <div class="res-h"><h3>${d.title}</h3><div class="srch">${ic('search')}${d.search}</div></div>
  <div class="tabs">${d.tabs.map(([t,i,c],k)=>`<button class="${k===d.tab?'on':''}" data-a="tab" data-t="${k}">${ic(i)}${t}${c!==undefined?`<em>${c}</em>`:''}</button>`).join('')}</div>""",
    """  <div class="res-h"><h3>${d.title}</h3><label class="srch">${ic('search')}<input id="q" type="search" placeholder="${d.search}" value="${Q}" aria-label="${d.search}"></label></div>
  <div class="tabs"><span class="ind"></span>${d.tabs.map(([t,i,c],k)=>`<button class="${k===d.tab?'on':''}" data-a="tab" data-t="${k}">${ic(i)}${t}${c!==undefined?`<em>${c}</em>`:''}</button>`).join('')}</div>""")
rep("""    <button class="pill big" data-a="${d.toggles?'undo':'rescan'}\"""", """    <button class="pill big" data-a="${d.toggles?'undo':'rescan'}\"""")
rep(""" return `<div class="card res">""", """ return `<div class="card res ${d.sel?'det':''}">""")

# ---- scan screens (replaces the static orb) and the app's behaviour --------------------------
cut("function scanHTML(id){", "/* ---------- pages ---------- */", r"""
/* What each scan does (as under the app's orbs) and how it ends. */
const INFO={
 drivers:['drivers','Keep your hardware running its best',[['bolt','Fix glitches and crashes','Newer drivers cure flicker, dropouts and devices that misbehave.'],['check','You choose what installs','Tick the drivers you want. Nothing is installed without you.'],['shield','Easy to undo','Windows makes a restore point first, so you can go back.']]],
 programs:['programs','Keep your apps up to date',[['shield','Security fixes first','Updates close the holes that older versions leave open.'],['bolt','All in one go','Update every program you tick with a single click.'],['down','Straight from the publisher','Windows Package Manager fetches the official installers.']]],
 python:['python','Keep Python current',[['search','Every Python on this PC','Finds each installed version and where it lives.'],['down','Compared with the latest','Shows the newest release of each series beside yours.'],['check','Updated when you say','Nothing changes until you choose it.']]],
 dotnet:['dotnet','Keep .NET current',[['search','Runtimes and SDKs','Lists every .NET runtime and SDK installed on this PC.'],['shield','Security patches',"Compares them with Microsoft's latest releases."],['check','Only what you pick','Install just the updates you tick.']]],
 vcredist:['vcredist','Keep Visual C++ packages current',[['bolt','Needed by games and apps',"Many programs won't start without these packages."],['search','Old builds found','Compares yours with the latest supported versions.'],['check','Only what you pick','Install just the updates you tick.']]],
 cleanup:['cleanup','Clear out the clutter',[['bolt','Free up storage space','Remove temp files, browser caches and old error reports.'],['search','Scanning only reads','Nothing is deleted until you tick it and press Clean.'],['clock','Recent files are kept','Temp files from the last 24 hours are left alone.']]],
 uninstaller:['uninstall','Make room for what matters',[['disk','See what takes up space','Every program, with its size and the day it was installed.'],['check','Remove several at once',"Tick the ones you don't need; each uninstalls in turn."],['broom',"Clear what's left behind",'Leftover files and settings can be cleaned up afterwards.']]],
 startup:['startup','Start Windows faster',[['search','See what starts with Windows','Every app that launches when you sign in.'],['bolt',"Switch off what you don't need","Apps stay installed; they just stop starting on their own."],['shield','Spot the odd ones','Unsigned apps and missing files are pointed out.']]]};
/* label in the orb, its centre, ring colour, hint, steps [name, result, colour], finish [big, small] */
const SC={
 drivers:{label:'Scan Drivers',center:'tile',tile:['#22d3ee','#6366f1'],icon:'chip',ring:'#9d6bff',hint:'Checks Windows Update (and Intel, for Wi-Fi) for newer drivers. Nothing is installed unless you choose it.',
  steps:[['Installed drivers','212 found'],['Windows Update','3 updates','good'],['Intel Wi-Fi','1 update','good']],fin:['4','driver updates available'],scanHint:'Reading your installed drivers and asking Windows Update'},
 programs:{label:'Scan Programs',center:'tile',tile:['#7c5cff','#2b3fc2'],icon:'sync',ring:'#4c8dff',hint:'Check to see which programs have a newer version available. Nothing is installed unless you choose it.',
  steps:[['winget: newer versions','6 found','good'],['Installed apps','154 matched']],fin:['6','outdated programs'],scanHint:'Asking Windows Package Manager for newer versions'},
 python:{label:'Scan Python',center:'tile',tile:['#4f8fe0','#1d3f7a'],icon:'code',ring:'#ffd43b',hint:'Finds your Python versions and packages with a newer release. Nothing is installed unless you choose it.',
  steps:[['Python releases','1 newer','good'],['Installed apps','4 packages']],fin:['5','updates'],scanHint:'Comparing your Python versions with the latest releases'},
 dotnet:{label:'Scan .NET',center:'tile',tile:['#a97bff','#3b1fa3'],icon:'net',ring:'#c4a7ff',hint:'Finds .NET runtimes and SDKs with a newer servicing release. Nothing is installed unless you choose it.',
  steps:[['.NET releases','3 newer','good'],['Installed apps','9 found']],fin:['3','updates'],scanHint:"Comparing your runtimes with Microsoft's latest"},
 vcredist:{label:'Scan VC++',center:'tile',tile:['#f472b6','#6d2bbf'],icon:'hex',ring:'#f9a8d4',hint:'Finds Visual C++ Redistributables with a newer build. Nothing is installed unless you choose it.',
  steps:[['Visual C++ versions','2 newer','good'],['Installed apps','8 found']],fin:['2','updates'],scanHint:'Comparing your packages with the latest builds'},
 cleanup:{label:'SCAN',center:'word',ring:'#9d6bff',hint:'Clears temp files, browser caches and the Recycle Bin. Nothing is deleted until you choose.',
  steps:[['System temp files','2.8 GB'],['Error reports','5.2 MB'],['Crash dumps','50.9 MB'],['Recycle Bin','Zero KB'],['Chrome cache','590 MB'],['Edge cache','Zero KB'],['Chrome cookies','640 KB'],['Edge cookies','76 KB']],fin:['3.4 GB','can be cleaned'],scanHint:'found so far',sizeHint:true},
 uninstaller:{label:'Scan',center:'icon',icon:'trash',ring:'#f472b6',hint:'Lists every program installed on this PC, with its size and date. Nothing is removed until you choose it.',
  steps:[['Installed programs','715 found'],['Removable','713 can be removed','good']],fin:['715','programs installed'],scanHint:'Reading the list of installed programs'},
 startup:{label:'Scan',center:'icon',icon:'power',ring:'#ffa45f',hint:"See which apps start when you sign in, how they're signed, and how much they slow it down. Nothing changes until you press Apply.",
  steps:[['Startup entries','20 found'],['Signatures','1 needs a look','bad'],['Measured impact','Needs admin','warn']],fin:['3','start at sign-in'],scanHint:"Reading startup entries and checking each app's signature"}};
const scanned={}, reduce=matchMedia('(prefers-reduced-motion: reduce)').matches;
let Q='';

/* ---- the scan orb: the app's own drawing, on a canvas ---- */
const BG=[8,8,14], TXT=[245,244,251], ACC=[139,92,246];
const hexrgb=h=>[1,3,5].map(k=>parseInt(h.slice(k,k+2),16));
const rgba=(c,a)=>`rgba(${c[0]},${c[1]},${c[2]},${a})`;
const mix=(a,b,t)=>a.map((v,k)=>Math.round(v+(b[k]-v)*t));
let ORB=null;
function scanHTML(id){
 const c=SC[id],[art,head,rows]=INFO[id],cols=c.steps.length>4?4:c.steps.length;
 return `<div class="sc" data-scan="${id}"><div class="orbw" id="orbw" role="button" tabindex="0" aria-label="${c.label}"><canvas id="orbc"></canvas><div class="oc" id="oc"></div></div>
  <p class="hint" id="hint"></p><button class="abort" id="abort" hidden>Abort Scan</button>
  <div class="info" id="info"><h4>${head}</h4><ul>${rows.map(([i,t,x])=>`<li>${ic(i)}<div><b>${t}</b><span>${x}</span></div></li>`).join('')}</ul><img src="art/${art}.png" alt=""></div>
  <div class="chips" id="chips" style="--cols:${cols}">${c.steps.map(([n],k)=>`<div class="chip" data-k="${k}"><span class="st"></span><span class="nm">${n}</span></div>`).join('')}</div></div>`}
class Orb{
 constructor(id,autostart){
  this.id=id;this.c=SC[id];this.ring=hexrgb(this.c.ring);
  this.cv=$('#orbc');this.wrap=$('#orbw');this.oc=$('#oc');this.ctx=this.cv.getContext('2d');
  this.mode='idle';this.hov=0;this.hover=false;this.dotA=0;this.t0=performance.now();this.last=this.t0;
  this.disp=0;this.done=0;this.ripples=[];this.note='';this.alive=true;
  this.wrap.addEventListener('pointerenter',()=>this.hover=true);
  this.wrap.addEventListener('pointerleave',()=>this.hover=false);
  this.wrap.addEventListener('pointerdown',e=>{if(e.pointerType!=='mouse')this.hover=true});
  this.wrap.addEventListener('pointerup',e=>{if(e.pointerType!=='mouse')setTimeout(()=>this.hover=false,900)});
  this.wrap.addEventListener('click',()=>this.start());
  this.wrap.addEventListener('keydown',e=>{if(e.key==='Enter'||e.key===' '){e.preventDefault();this.start()}});
  $('#abort').addEventListener('click',()=>this.abort());
  this.size();this.center();this.hint();
  this.ro=new ResizeObserver(()=>this.size());this.ro.observe($('#body'));
  if(autostart)this.start();
  requestAnimationFrame(t=>this.frame(t));
 }
 size(){const bw=$('#body').clientWidth,ph=bw<560;
  this.r=Math.round(Math.max(54,Math.min(ph?92:104,bw*(ph?.26:.13))));
  const S=Math.ceil(this.r*2.9),d=devicePixelRatio||1;
  this.wrap.style.width=this.wrap.style.height=S+'px';this.cv.width=this.cv.height=Math.round(S*d);this.S=S;this.dpr=d;
  this.oc.style.setProperty('--pct',Math.round(this.r*.36)+'px');this.center()}
 center(){const c=this.c,r=this.r;let h='';
  if(this.mode==='idle'){
   if(c.center==='tile')h=`<div class="tile" style="width:${r*.8}px;height:${r*.8}px;--t0:${c.tile[0]};--t1:${c.tile[1]}">${ic(c.icon).replace('class="i ','style="width:'+r*.42+'px;height:'+r*.42+'px" class="i ')}</div><div style="font-size:${Math.max(11,r*.14)}px">${c.label}</div>`;
   else if(c.center==='word')h=`<div style="font-size:${r*.3}px;letter-spacing:.02em">${c.label}</div>`;
   else h=`${ic(c.icon).replace('class="i ','style="width:'+r*.7+'px;height:'+r*.7+'px;stroke-width:1.6" class="i ')}<div style="font-size:${Math.max(12,r*.16)}px">${c.label}</div>`;
  }else if(this.mode==='scan')h=`<div class="pct" id="pct">0%</div><div class="lbl" id="lbl"></div>`;
  else h=`<div class="pop" style="display:grid;justify-items:center;gap:6px"><div style="font-size:${this.c.fin[0].length>4?r*.24:r*.3}px;font-weight:800">${this.c.fin[0]}</div><div class="lbl">${this.c.fin[1]}</div></div>`;
  this.oc.innerHTML=h}
 hint(){const el=$('#hint');if(!el)return;const c=this.c;
  if(this.mode==='idle')el.textContent=this.note?`${this.note}. Press ${c.label==='SCAN'?'SCAN':'Scan'} to start again.`:c.hint;
  else if(this.mode==='scan'){
   if(c.sizeHint){let gb=0;const map={'GB':1024,'MB':1,'KB':1/1024};c.steps.slice(0,this.rev()).forEach(([_,v])=>{const m=v.match(/([\d.]+) (GB|MB|KB)/);if(m)gb+=parseFloat(m[1])*map[m[2]]});
    el.textContent=(gb>=1024?(gb/1024).toFixed(1)+' GB':gb>=1?gb.toFixed(1)+' MB':'Zero KB')+' found so far'}
   else el.textContent=c.scanHint}
  else el.textContent="Here's what was found"}
 rev(){const n=this.c.steps.length;return this.mode==='scan'?Math.min(n,Math.floor(this.disp*n+1e-6)):n}
 chips(){const n=this.c.steps.length,rv=this.rev();
  document.querySelectorAll('#chips .chip').forEach((el,k)=>{const st=this.c.steps[k];
   const state=this.mode==='idle'?'':k<rv?'ok':k===rv?'cur':'wait';if(el.dataset.s===state)return;el.dataset.s=state;
   el.className='chip '+(state==='ok'?'ok':state==='wait'?'wait':'');
   el.querySelector('.st').innerHTML=state==='ok'?ic('check'):'';
   el.querySelectorAll('.rs,.spin').forEach(x=>x.remove());
   if(state==='ok')el.insertAdjacentHTML('beforeend',`<span class="rs ${st[2]||''}">${st[1]}</span>`);
   if(state==='cur')el.insertAdjacentHTML('beforeend','<span class="spin"></span>');})}
 start(){if(this.mode!=='idle')return;
  this.mode='scan';this.note='';this.disp=0;this.done=0;this.scanT0=performance.now();this.doneT=this.scanT0;this.ripples=[];this.lastRip=0;
  const n=this.c.steps.length;this.plan=[];let t=0;for(let k=0;k<n;k++){t+=(n>4?.32:.9)+Math.random()*(n>4?.35:.9);this.plan.push(t*1000)}
  $('#info').hidden=true;$('#abort').hidden=false;this.center();this.hint();this.chips()}
 abort(){this.mode='idle';this.note='Scan aborted';this.disp=0;$('#info').hidden=false;$('#abort').hidden=true;this.center();this.hint();this.chips()}
 frame(now){if(!this.alive||!this.cv.isConnected)return;
  const dt=Math.min(.1,(now-this.last)/1000);this.last=now;
  const want=this.hover&&this.mode==='idle'?1:0;this.hov+=(want-this.hov)*Math.min(1,dt*12);
  if(!reduce)this.dotA+=dt*(this.mode==='idle'?.75*this.hov:1.9);
  if(this.mode==='scan')this.advance(now,dt);
  else if(this.mode==='finish'&&now-this.finT>1600){this.alive=false;reveal(this.id);return}
  this.draw(now);requestAnimationFrame(t=>this.frame(t))}
 advance(now,dt){const n=this.c.steps.length,el=now-this.scanT0;
  const done=this.plan.filter(t=>t<=el).length;if(done!==this.done){this.done=done;this.doneT=now}
  const fin=done>=n,creep=fin?0:.85*(1-Math.exp(-(now-this.doneT)/1000/1.2));
  const target=Math.min(1,(done+creep)/n,reduce?1:el/2600);
  this.disp+=(target-this.disp)*(reduce?1:Math.min(1,dt*6));if(target>=1&&this.disp>.996)this.disp=1;
  if(!reduce&&now-this.lastRip>1100){this.ripples.push(now);this.lastRip=now}
  this.ripples=this.ripples.filter(r=>now-r<1800);
  const p=$('#pct');if(p)p.textContent=Math.floor(this.disp*100)+'%';
  const l=$('#lbl'),rv=this.rev();if(l)l.textContent=rv<n?this.c.steps[rv][0]:'Finishing up';
  this.chips();this.hint();
  if(fin&&this.disp>=1){this.mode='finish';this.finT=now;$('#abort').hidden=true;this.center();this.hint()}}
 draw(now){const g=this.ctx,S=this.S,d=this.dpr,r=this.r,cx=S/2,cy=S/2,t=(now-this.t0)/1000,busy=this.mode!=='idle';
  g.setTransform(d,0,0,d,0,0);g.clearRect(0,0,S,S);g.lineCap='round';
  for(const st of this.mode==='scan'?this.ripples:[]){const age=(now-st)/1800;if(age<0||age>=1)continue;
   const rad=r*(1.08+.55*age);g.strokeStyle=rgba([196,176,255],.55*(1-age));g.lineWidth=2;g.beginPath();g.arc(cx,cy,rad,0,7);g.stroke()}
  for(let k=0;k<3;k++){const a=this.dotA*(1+.35*k)+k*2.1,R=r*(1.30+.05*k),dd=2.5+k*.8;
   g.fillStyle='rgba(169,193,255,.75)';g.beginPath();g.arc(cx+R*Math.cos(a),cy+R*Math.sin(a),dd,0,7);g.fill()}
  const n=72,r0=r*1.165,r1=r*1.225;g.lineWidth=1.6;
  const glint=reduce?-99:(t/9%1)*n,lit=this.disp*n;
  for(let k=0;k<n;k++){const a=(90-360*k/n)*Math.PI/180,ca=Math.cos(a),sa=Math.sin(a);let col,len=1;
   if(busy){const f=Math.max(0,Math.min(1,lit-k));len=1+.35*f*(1-Math.min(1,Math.max(0,lit-k-1)/4));col=rgba(mix(mix(BG,TXT,.13),this.ring,f),1)}
   else{const dd=Math.min(Math.abs(k-glint),n-Math.abs(k-glint)),f=.30*Math.exp(-((dd/4)**2));col=rgba(mix(mix(BG,TXT,.13+.05*this.hov),this.ring,f),1)}
   g.strokeStyle=col;g.beginPath();g.moveTo(cx+r0*ca,cy-r0*sa);g.lineTo(cx+(r0+(r1-r0)*len)*ca,cy-(r0+(r1-r0)*len)*sa);g.stroke()}
  if(busy){const ext=2*Math.PI*this.disp,R1=r*1.10;g.strokeStyle=rgba(this.ring,1);g.lineWidth=3;g.lineCap='butt';
   if(ext>.01){g.beginPath();g.arc(cx,cy,R1,-Math.PI/2,-Math.PI/2+ext);g.stroke()}
   const ha=-Math.PI/2+ext;g.fillStyle='#dbe6ff';g.beginPath();g.arc(cx+R1*Math.cos(ha),cy+R1*Math.sin(ha),3.3,0,7);g.fill();g.lineCap='round'}
  if(this.mode!=='finish'){const open=this.mode==='scan'?(reduce?1:1-(1-Math.min(1,(now-this.scanT0)/900))**3):0,
   gt=this.mode==='scan'&&!reduce?(now-this.scanT0)/1000:0,a=r*.92,ink=this.mode==='idle'?mix(ACC,TXT,.2*this.hov):ACC;
   [[.62,.90,0],[-.47,.70,2.1],[.36,1.15,4.2]].forEach(([spin,tip,ph],k)=>{
    const mv=a*(.34+.52*Math.abs(Math.sin(gt*tip+ph))),b=a+(mv-a)*open;
    g.strokeStyle=rgba(ink,.95-.2*k*open);g.lineWidth=1.6;g.beginPath();g.ellipse(cx,cy,a,Math.max(.5,b),gt*spin+ph,0,7);g.stroke()})}}
 destroy(){this.alive=false;this.ro&&this.ro.disconnect()}
}

/* ---- seamless changes: a copy of the area fades and glides away over the new content ---- */
function fadeOver(el,mutate,dir=1,glide=14,dur=230){
 if(reduce||!el){mutate();return}
 const g=el.cloneNode(true);g.querySelectorAll('[id]').forEach(x=>x.removeAttribute('id'));
 el.querySelectorAll('canvas').forEach((c,k)=>{const cc=g.querySelectorAll('canvas')[k];if(cc){cc.width=c.width;cc.height=c.height;cc.getContext('2d').drawImage(c,0,0)}});
 const sc=[...el.querySelectorAll('.body,.rscroll')].map(x=>x.scrollTop);
 g.classList.add('ghost');Object.assign(g.style,{left:el.offsetLeft+'px',top:el.offsetTop+'px',width:el.offsetWidth+'px',height:el.offsetHeight+'px',margin:0});
 el.parentNode.appendChild(g);[...g.querySelectorAll('.body,.rscroll')].forEach((x,k)=>x.scrollTop=sc[k]||0);
 mutate();
 requestAnimationFrame(()=>requestAnimationFrame(()=>{g.style.transition=`opacity ${dur}ms cubic-bezier(.4,0,.2,1),transform ${dur}ms cubic-bezier(.2,.8,.2,1)`;
  g.style.opacity='0';g.style.transform=`translateY(${-dir*glide}px)`}));
 setTimeout(()=>g.remove(),dur+80)}
function reveal(id){fadeOver($('.main'),()=>{scanned[id]=true;render()},1,30,340)}
""", keep_end=True)

cut("function header(){", "</script>", r"""function header(){
 const p=PAGES.find(x=>x.id===page);
 $('#eyebrow').textContent=p.eye; $('#title').textContent=p.h;
 const pri={dashboard:['Check everything','shield'],welcome:['Open dashboard','grid']}[page];
 $('#acts').innerHTML=`<button class="round" title="Alerts">${ic('bell')}<span class="dot"></span></button>`+(pri?`<button class="pill pri" ${page==='welcome'?'data-go="dashboard"':''}>${ic(pri[1])}${pri[0]}</button>`:'');
}
const lastTab={};
function placeInd(animate){const tb=$('.tabs');if(!tb)return;const on=tb.querySelector('button.on'),ind=tb.querySelector('.ind');if(!on||!ind)return;
 const from=lastTab[page];ind.style.transition='none';
 if(animate&&from){ind.style.left=from[0]+'px';ind.style.width=from[1]+'px';ind.offsetWidth;
  ind.style.transition='left .3s cubic-bezier(.2,.8,.2,1),width .3s cubic-bezier(.2,.8,.2,1)'}
 ind.style.left=on.offsetLeft+'px';ind.style.width=on.offsetWidth+'px';lastTab[page]=[on.offsetLeft,on.offsetWidth];
 if(animate)on.scrollIntoView({block:'nearest',inline:'nearest'})}
function render(opts={}){
 header();
 $('#nav').innerHTML=PAGES.map(p=>p.sec!==undefined?(p.sec?`<h6>${p.sec}</h6>`:'<span class="sp"></span>'):`<button class="${p.id===page?'on':''}" data-go="${p.id}" title="${p.t}">${ic(p.i)}${p.t}${p.badge?`<span class="badge">${p.badge}</span>`:''}</button>`).join('');
 if(ORB){ORB.destroy();ORB=null}
 const b=$('#body');
 if(R[page]&&!scanned[page]){b.innerHTML=scanHTML(page);ORB=new Orb(page,opts.autostart)}
 else if(R[page]) b.innerHTML=page==='startup'?`<div style="display:flex;flex-direction:column;height:100%">${startupTop()}<div style="flex:1;min-height:0">${resultsHTML(page)}</div></div>`:resultsHTML(page);
 else b.innerHTML=VIEWS[page]();
 placeInd(opts.tab);
 if(opts.tab){const r=$('.rscroll');if(r)r.classList.add('rise')}
 const q=$('#q');if(q&&opts.focusQ){q.focus();q.setSelectionRange(q.value.length,q.value.length)}
}
function go(id){if(id===page){$('#win').classList.remove('drawer');return}
 const order=PAGES.filter(p=>p.id).map(p=>p.id),dir=order.indexOf(id)>order.indexOf(page)?1:-1;
 $('#win').classList.remove('drawer');
 fadeOver($('.main'),()=>{page=id;Q='';render();$('#body').scrollTop=0},dir);
 try{history.replaceState(null,'','#'+id)}catch(e){}}
document.addEventListener('input',e=>{if(e.target.id==='q'){Q=e.target.value.trim().toLowerCase();const k=$('.rscroll')?$('.rscroll').scrollTop:0;render({focusQ:true});if($('.rscroll'))$('.rscroll').scrollTop=k}});
document.addEventListener('click',e=>{
 if(e.target.closest('#menu')){const w=$('#win');if(matchMedia('(max-width:820px)').matches)w.classList.toggle('drawer');else w.classList.toggle('rail');return}
 if(e.target.closest('#scrim')){$('#win').classList.remove('drawer');return}
 const gq=e.target.closest('[data-go]'); if(gq){go(gq.dataset.go);return}
 const o=e.target.closest('[data-opts] button'); if(o){[...o.parentNode.children].forEach(x=>x.classList.toggle('on',x===o));return}
 const sw=e.target.closest('[data-sw]'); if(sw){sw.classList.toggle('on');return}
 const a=e.target.closest('[data-a]'); if(!a||!R[page])return;
 const d=R[page], g=a.dataset.g!==undefined?d.groups[+a.dataset.g]:null, keep=$('.rscroll')?$('.rscroll').scrollTop:0;
 switch(a.dataset.a){
  case 'rescan': if(a.disabled)return; fadeOver($('.main'),()=>{scanned[page]=false;d.sel=null;render({autostart:true})},-1,18,300);return;
  case 'undo': if(a.disabled)return; d.groups.forEach(x=>x.rows.forEach(r=>r.on=r.orig));break;
  case 'tab': {const t=+a.dataset.t;if(t===d.tab)return;if(page==='cleanup'){d.tab=t;break}d.tab=t;d.sel=null;render({tab:true});return}
  case 'all': {const rows=d.groups.flatMap(x=>x.rows),t=!rows.every(r=>r.on);rows.forEach(r=>r.on=t);break}
  case 'gchk': e.stopPropagation(); {const t=!g.rows.every(r=>r.on);g.rows.forEach(r=>r.on=t);break}
  case 'chk': g.rows[+a.dataset.r].on=!g.rows[+a.dataset.r].on;break;
  case 'open': g.open=!g.open;break;
  case 'row': {const k=[+a.dataset.g,+a.dataset.r];d.sel=d.sel&&d.sel[0]===k[0]&&d.sel[1]===k[1]?null:k;break}
 }
 render(); if($('.rscroll'))$('.rscroll').scrollTop=keep;
});
addEventListener('resize',()=>placeInd(false));
$('#logo').innerHTML=ic('chip');
$('#menu').innerHTML='<svg class="i" viewBox="0 0 24 24"><path d="M4 7h16M4 12h16M4 17h16"/></svg>';
$('#winctl').innerHTML=`<span>${ic('minus')}</span><span>${ic('sq')}</span><span>${ic('x')}</span>`;
{const h=location.hash.slice(1);if(PAGES.some(p=>p.id===h))page=h}
addEventListener('hashchange',()=>{const h=location.hash.slice(1);if(h!==page&&PAGES.some(p=>p.id===h))go(h)});
render();
</script>""", keep_end=False)
s = s.rstrip() + "\n"

# the "who" block's old avatar icon is gone
rep("$('#logo').innerHTML=ic('chip'); $('#whoi').innerHTML=ic('shield');\n", "", n=0) if "$('#whoi')" not in s else None

os.makedirs(os.path.join(OUT_DIR, "art"), exist_ok=True)
for name in ("drivers", "programs", "python", "dotnet", "vcredist", "cleanup", "startup", "uninstall"):
    shutil.copyfile(os.path.join(ROOT, "art", "intro", "parts", f"_{name}_art.png"), os.path.join(OUT_DIR, "art", f"{name}.png"))
with open(os.path.join(OUT_DIR, "index.html"), "w", encoding="utf-8", newline="\n") as f:
    f.write(s)
print("wrote", os.path.join(OUT_DIR, "index.html"), len(s), "chars")
