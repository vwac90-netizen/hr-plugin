"""대시보드 HTML 한 장을 만든다 — 시안 A(왼쪽 사이드 탭 · 한 페이지 스크롤) 기준. DASHBOARD_PLAN.md 4~7장.

파이썬은 뼈대(머리 · 메뉴 · 칸 · 설정 · 팝업)와 데이터(JSON)를 넣고, 그림 · 표는 파일 안의 JS가 그린다.
공통 필터를 바꿀 때마다 화면 전체를 다시 그려야 하기 때문이다. 외부 주소 · 글자 링크(<a) 없음.
"""
import json
from xlsx_read import e

SCORE_NOTE = "점수와 등급은 퇴사 확률이 아니라 HR이 먼저 확인할 순서입니다. '상'은 먼저 살펴볼 사람이지 곧 떠날 사람이라는 뜻이 아닙니다."
RETAIN_NOTE = '꼭 붙잡아야 할 사람(핵심 인재 · 유지 우선순위)은 HR이 따로 정합니다. 위험 점수에 섞지 않았습니다.'
USE_NOTE = '지원 조치(면담 · 보상 · 업무 조정)를 위한 자료입니다. 평가 · 징계 근거로 쓰지 않습니다.'
TITLE = 'HR 리스크 대시보드'
SMALL_TEAM = 10  # 이보다 작은 팀에 '소규모' 표시 — 1명이 상 비율을 10%p 넘게 움직인다(2026-12-18 강사 피드백 4, 기준 10명은 검토자가 정한 값)
TOP_N = 10  # 먼저 확인할 직원 표에 처음 보이는 인원(나머지는 펼치기)

ICON = {  # 인라인 SVG 아이콘 — 버튼에만 쓴다
    'status': '<path d="M5 12l4 4 10-10"/>', 'warn': '<path d="M12 4l9 16H3z"/><path d="M12 10v4M12 17h.01"/>',
    'people': '<circle cx="9" cy="8" r="3"/><path d="M3 20c0-3 3-5 6-5s6 2 6 5"/><path d="M16 11a3 3 0 1 0 0-6M21 20c0-2-1.5-4-4-4.6"/>',
    'chart': '<path d="M4 20V10M10 20V4M16 20v-7M22 20H2"/>', 'org': '<rect x="3" y="4" width="18" height="16" rx="1"/><path d="M3 10h18M9 10v10"/>',
    'list': '<path d="M8 6h13M8 12h13M8 18h13M3 6h.01M3 12h.01M3 18h.01"/>', 'print': '<path d="M6 9V3h12v6M6 18H4v-7h16v7h-2M7 14h10v7H7z"/>',
    'doc': '<path d="M14 3H6v18h12V7z"/><path d="M14 3v4h4M9 12h6M9 16h6"/>', 'share': '<path d="M4 12v8h16v-8M12 3v12M7 8l5-5 5 5"/>',
    'gear': '<circle cx="12" cy="12" r="3"/><path d="M12 2v3M12 19v3M4.2 4.2l2.1 2.1M17.7 17.7l2.1 2.1M2 12h3M19 12h3M4.2 19.8l2.1-2.1M17.7 6.3l2.1-2.1"/>',
    'up': '<path d="M12 19V5M5 12l7-7 7 7"/>', 'close': '<path d="M6 6l12 12M18 6L6 18"/>', 'copy': '<rect x="8" y="8" width="12" height="12" rx="1"/><path d="M4 16V4h12"/>',
    'hepta': '<path d="M12 3l7 3.4 1.7 7.6-4.8 6.1H8.1l-4.8-6.1L5 6.4z"/><path d="M12 8l3 2-1 4h-4l-1-4z"/>', 'grid': '<rect x="3" y="3" width="7" height="7"/><rect x="14" y="3" width="7" height="7"/><rect x="3" y="14" width="7" height="7"/><rect x="14" y="14" width="7" height="7"/>',
    'search': '<circle cx="11" cy="11" r="7"/><path d="M21 21l-5-5"/>', 'swap': '<path d="M7 4L3 8l4 4M3 8h14M17 20l4-4-4-4M21 16H7"/>', 'down': '<path d="M6 9l6 6 6-6"/>',
    'memo': '<path d="M4 20h4L19 9l-4-4L4 16z"/><path d="M13 7l4 4"/>', 'filter': '<path d="M3 5h18l-7 8v6l-4-2v-4z"/>', 'save': '<path d="M5 3h11l3 3v15H5z"/><path d="M8 3v5h7M8 21v-7h8v7"/>',
    'zoom': '<circle cx="11" cy="11" r="7"/><path d="M21 21l-5-5M11 8v6M8 11h6"/>', 'trash': '<path d="M4 7h16M9 7V4h6v3M6 7l1 13h10l1-13"/>', 'out': '<path d="M12 3v12M7 10l5 5 5-5M4 21h16"/>',
}
def ic(n, s=18): return f'<svg class="ic" width="{s}" height="{s}" viewBox="0 0 24 24" aria-hidden="true">{ICON[n]}</svg>'
def chip(g, cls=None): return f'<span class="chip g-{cls or {"상": "hi", "중": "mid", "하": "lo"}.get(g, "na")}">{e(g)}</span>'

CSS = """
:root{--ink:#1d232b;--sub:#5b6573;--line:#dde1e6;--bg:#f4f5f7;--card:#fff;--hi:#b83227;--mid:#c7790a;--lo:#8a939e;--ok:#1f7a3a;--warn:#b42318;--focus:#1d4ed8}
*{box-sizing:border-box}html{scroll-behavior:smooth}body{margin:0;font:14px/1.5 'Malgun Gothic','맑은 고딕',system-ui,sans-serif;color:var(--ink);background:var(--bg)}
h1,h2,h3{margin:0}h2{font-size:15px;font-weight:700}.sub{color:var(--sub);font-size:12px}
.ic{fill:none;stroke:currentColor;stroke-width:2;stroke-linecap:round;stroke-linejoin:round;flex:none}
button,select,input,textarea{font:inherit;color:inherit}button{cursor:pointer}.btn{display:inline-flex;align-items:center;gap:6px;height:32px;padding:0 12px;border:1px solid var(--line);background:#fff;border-radius:4px;white-space:nowrap}
.btn:hover{border-color:#9aa3ad}button:focus-visible,select:focus-visible,input:focus-visible,textarea:focus-visible{outline:2px solid var(--focus);outline-offset:1px}.btn.icon{width:32px;padding:0;justify-content:center}
.btn.pri{background:var(--ink);color:#fff;border-color:var(--ink)}.btn[disabled]{opacity:.5;cursor:default}
.chip{display:inline-block;padding:0 7px;border-radius:3px;font-size:12px;font-weight:700;line-height:20px;color:#fff;white-space:nowrap}.g-hi{background:var(--hi)}.g-mid{background:var(--mid)}.g-lo{background:var(--lo)}
.g-na{background:#eef0f3;color:var(--sub);font-weight:400}.k-note{grid-column:1/-1;margin:0}.na{color:var(--sub);font-size:11px;font-weight:400;white-space:nowrap}.g-line{background:#fff;color:var(--sub);border:1px solid var(--line);font-weight:400;line-height:18px}
.st{display:inline-flex;align-items:center;gap:6px;font-weight:700;font-size:13px;padding:2px 10px;border-radius:3px;white-space:nowrap}.st.ok{background:#e6f4ea;color:var(--ok)}.st.warn{background:#fdecea;color:var(--warn)}
button.st{border:0;cursor:pointer;font-family:inherit}button.st:hover{filter:brightness(.96)}button.st:focus-visible{outline:2px solid var(--focus);outline-offset:2px}.st.na{background:#eef0f3;color:var(--sub)}.st .vfm{font-weight:500;font-size:12px;opacity:.8;border-left:1px solid currentColor;padding-left:6px;margin-left:2px}
#vf{max-width:720px}#vf .lead{margin:0 0 10px;font-size:14px}#vf h4{margin:16px 0 6px;font-size:13px}#vf td.ok{color:var(--ok);font-weight:700}#vf td.ng{color:var(--warn);font-weight:700}.vbar{position:relative;display:inline-block;width:110px;height:8px;background:var(--line);border-radius:2px;vertical-align:middle;margin-right:8px}.vbar i{position:absolute;left:0;top:0;bottom:0;border-radius:2px;background:var(--sub)}.vbar i.g-hi{background:var(--hi)}.vbar i.g-mid{background:var(--mid)}.vbar i.g-lo{background:var(--lo)}.vbar b{position:absolute;top:-4px;bottom:-4px;border-left:1.5px dashed var(--ink)}.vbar b.x2{border-left-style:dotted}#vf .vtbl{overflow-x:auto}#vf .vtbl th,#vf .vtbl td{white-space:nowrap}@media(max-width:600px){#vf .vbar{width:56px}}#vf tr.tot td{font-weight:700}
table{border-collapse:collapse;width:100%;font-size:13px}th,td{padding:7px 10px;border-bottom:1px solid var(--line);text-align:left;vertical-align:top}
th{position:sticky;top:0;background:#f8f9fa;font-weight:700;color:var(--sub);font-size:12px;z-index:1}td.n,th.n{text-align:right;font-variant-numeric:tabular-nums}
.num{font-variant-numeric:tabular-nums}.rules p{margin:4px 0;font-size:12px;color:var(--sub)}
.bar{transform-origin:left;animation:grow .6s ease-out both}@keyframes grow{from{transform:scaleX(0)}}
dialog{border:1px solid var(--line);border-radius:6px;padding:0;max-width:620px;width:92vw}dialog[open]{animation:pop .2s ease-out}@keyframes pop{from{opacity:0;transform:translateY(8px)}}
dialog::backdrop{background:rgba(20,24,30,.45)}.dlg-h{display:flex;justify-content:space-between;align-items:center;padding:12px 16px;border-bottom:1px solid var(--line)}
.dlg-b{padding:14px 16px}.dlg-f{display:flex;gap:8px;justify-content:flex-end;padding:12px 16px;border-top:1px solid var(--line);flex-wrap:wrap}
code{display:block;background:#f1f3f5;padding:8px;border-radius:4px;font-size:12px;word-break:break-all;margin-top:8px}
.why{display:grid;grid-template-columns:repeat(3,minmax(76px,1fr));gap:4px;min-width:250px}.why span{border:1px solid var(--line);border-radius:3px;padding:3px 7px;background:#f8f9fa;line-height:1.3}
.why small{display:block;font-size:11px;color:var(--sub);white-space:nowrap;overflow:hidden;text-overflow:ellipsis}.why b{font-size:13px;font-variant-numeric:tabular-nums}.why .pt{float:right;font-style:normal;font-size:11px;font-weight:700;color:#fff;background:#8a939e;border-radius:3px;padding:0 4px;margin-left:4px;line-height:16px}.why .pt.p3{background:var(--ink)}.ecard .why{margin:6px 0 8px;min-width:0}
.wrap{display:grid;grid-template-columns:216px 1fr;min-height:100vh}aside{position:sticky;top:0;height:100vh;background:#fff;border-right:1px solid var(--line);padding:16px 12px;display:flex;flex-direction:column;gap:4px}
aside .brand{padding:4px 8px 14px;border-bottom:1px solid var(--line);margin-bottom:8px}aside .brand b{display:block;font-size:15px}
.nav{display:flex;align-items:center;gap:10px;width:100%;height:36px;padding:0 10px;border:0;background:none;border-radius:4px;text-align:left;color:var(--sub)}
.nav:hover,.nav.on{background:#eef0f3;color:var(--ink)}.nav.on{font-weight:700;box-shadow:inset 3px 0 0 var(--ink)}aside .acts{margin-top:auto;display:flex;flex-direction:column;gap:6px}
aside .nav-set{margin-top:8px;border-top:1px solid var(--line);border-radius:0 0 4px 4px;padding-top:10px}
main{padding:20px 28px 60px;max-width:1120px;min-width:0}section{background:var(--card);border:1px solid var(--line);border-radius:4px;padding:16px 18px;margin-bottom:14px;scroll-margin-top:64px}
.sh{display:flex;justify-content:space-between;align-items:baseline;margin-bottom:12px;gap:12px;flex-wrap:wrap}.sh h2{display:flex;align-items:center;gap:8px}
.top{display:flex;justify-content:space-between;align-items:center;margin-bottom:12px;gap:12px}.top h1{font-size:20px}.hstat{display:flex;align-items:center;gap:8px;white-space:nowrap;flex:none}
.flt{position:sticky;top:0;z-index:4;display:flex;flex-wrap:wrap;gap:8px 12px;align-items:center;background:var(--bg);padding:8px 0 10px;margin-bottom:6px;border-bottom:1px solid var(--line)}
.flt label{display:flex;align-items:center;gap:6px;font-size:12px;color:var(--sub);white-space:nowrap;flex:none}.flt>*{flex:none}.flt select{height:30px;border:1px solid var(--line);border-radius:4px;background:#fff;padding:0 6px;min-width:110px}
.seg{height:30px;padding:0 12px;border:1px solid var(--line);background:#fff;margin-right:-1px}.segs{display:inline-flex}.segs .seg:first-child{border-radius:4px 0 0 4px}.segs .seg:last-child{border-radius:0 4px 4px 0;margin-right:0}
.seg[aria-pressed=true]{background:var(--ink);color:#fff;border-color:var(--ink)}.seg[aria-pressed=true]+.seg[aria-pressed=true]{border-left-color:#5b6573}.flt .scope{margin-left:auto;font-size:12px;color:var(--sub);white-space:nowrap}.flt .scope b{color:var(--ink)}
.kpi{display:grid;grid-template-columns:repeat(4,1fr);border:1px solid var(--line);border-radius:4px}.kpi>div{padding:12px 16px;border-left:1px solid var(--line)}.kpi>div:first-child{border-left:0}
.kpi b{display:block;font-size:28px;line-height:1.2}.k-hi b{color:var(--hi)}.k-mid b{color:var(--mid)}.kpi .off{opacity:.35}
.chart{width:100%;max-width:680px;display:block}.tools{display:flex;gap:8px;align-items:center;flex-wrap:wrap;margin-bottom:10px}
.search{display:flex;align-items:center;gap:6px;border:1px solid var(--line);border-radius:4px;padding:0 8px;height:30px;background:#fff;margin-left:auto}.search input{border:0;outline:0;width:180px}
.tbl{max-height:560px;overflow:auto;border:1px solid var(--line);border-radius:4px}.tbl.all{max-height:none}.more{margin-top:8px}td.ref,th.ref{color:#8a939e}.vnum{font-size:12px;color:var(--sub);white-space:nowrap}.vnum b{color:var(--ink);font-variant-numeric:tabular-nums}.chip.sm{background:#fff;color:var(--sub);border:1px solid var(--line);font-weight:400;margin-left:4px}.nw{white-space:nowrap}td.act{color:var(--sub);font-size:12px;max-width:300px}
.memo{position:relative;width:28px;height:28px;border:1px solid var(--line);border-radius:4px;background:#fff;display:inline-flex;align-items:center;justify-content:center;vertical-align:middle;margin-left:4px}
.mg{width:24px;height:24px;border:1px solid var(--line);border-radius:4px;background:#fff;display:inline-flex;align-items:center;justify-content:center;vertical-align:middle;margin-left:4px;padding:0}.mg:hover{border-color:var(--ink)}
.memo.has::after{content:'';position:absolute;top:-3px;right:-3px;width:8px;height:8px;border-radius:50%;background:var(--ink);border:2px solid #fff}
.ecards,.ocards{display:none}.mnav,.mtop{display:none}.totop{position:fixed;right:20px;bottom:20px}
.dash{columns:2;column-gap:12px}.dcard{border:1px solid var(--line);border-radius:4px;background:#fff;padding:12px 14px;min-width:0;break-inside:avoid;margin-bottom:12px}
.dcard .dh{display:flex;justify-content:space-between;align-items:center;gap:8px;flex-wrap:wrap;margin-bottom:6px}.dcard h3{font-size:14px;display:flex;gap:6px;align-items:center}.dcard svg{width:100%;height:auto;display:block}.dcard p{margin:6px 0 0}
.lg{display:inline-flex;gap:10px;font-size:12px;color:var(--sub);flex-wrap:wrap}.sw{display:inline-block;width:10px;height:10px;border-radius:2px;margin-right:4px;vertical-align:-1px}
.empty{padding:18px 4px;color:var(--sub);font-size:13px}[data-tip]:hover{opacity:.8}#tip{position:fixed;pointer-events:none;background:#1d232b;color:#fff;font-size:12px;padding:4px 8px;border-radius:4px;z-index:60;display:none;white-space:nowrap}
.hxw{display:grid;grid-template-columns:300px 1fr;gap:16px;align-items:start}.hxw svg{width:100%;height:auto}.hxt td.hi3{font-weight:700}.hxt th,#empt th{white-space:nowrap}#hxm-b svg{max-width:340px;display:block;margin:0 auto}
.hxp .segs{margin-bottom:8px}.hxp .hxq{width:100%;height:32px;border:1px solid var(--line);border-radius:4px;padding:0 10px;background:#fff}.hxbar{display:flex;justify-content:space-between;align-items:center;margin:8px 0 6px}
.hx-list{max-height:360px;overflow:auto;border:1px solid var(--line);border-radius:4px}.hx-it{display:flex;align-items:center;gap:6px;width:100%;padding:7px 10px;border:0;border-bottom:1px solid var(--line);background:#fff;text-align:left;font-size:13px}
.hx-it:last-child{border-bottom:0}.hx-it .sw{background:var(--c);outline:1px solid var(--line)}.hx-it .sub{flex:1;overflow:hidden;text-overflow:ellipsis;white-space:nowrap}.hx-it .t{font-variant-numeric:tabular-nums;color:var(--sub)}.hx-it[aria-pressed=true]{background:#f3f5f7;font-weight:600}
#hx-ch svg{max-width:440px;display:block;margin:0 auto}#hx-ch .tbl{margin-top:10px}
.set{display:grid;grid-template-columns:repeat(2,minmax(0,1fr));gap:12px}.set .card{border:1px solid var(--line);border-radius:4px;padding:12px 14px;background:#fff}.set .wide{grid-column:1/-1}
.set h3{font-size:14px;display:flex;align-items:center;gap:8px}.set .ln{display:flex;flex-wrap:wrap;gap:8px 12px;align-items:center;margin-top:10px}.set .lab{width:110px;color:var(--sub);font-size:12px}
.opt{display:inline-flex}.opt button{height:30px;padding:0 12px;border:1px solid var(--line);background:#fff;margin-right:-1px;white-space:nowrap}.opt button:first-child{border-radius:4px 0 0 4px}.opt button:last-child{border-radius:0 4px 4px 0;margin-right:0}
.opt button[aria-pressed=true]{background:var(--ink);color:#fff;border-color:var(--ink)}.set ul{margin:8px 0 0;padding-left:18px;font-size:13px}.set li{margin:2px 0}.set table{margin-top:8px}
.saved{font-size:12px;color:var(--ok);opacity:0;transition:opacity .2s}.saved.on{opacity:1}body.big main{zoom:1.12}body.nomo *{animation:none!important;transition:none!important}
textarea{width:100%;min-height:120px;border:1px solid var(--line);border-radius:4px;padding:8px;resize:vertical}.warnline{font-size:12px;color:var(--warn);margin:6px 0 0}
@media (max-width:760px){.wrap{display:block}aside{display:none}main{padding:0 0 76px}.top{display:none}
.mtop{display:flex;position:sticky;top:0;z-index:5;background:#fff;border-bottom:1px solid var(--line);padding:10px 14px;justify-content:space-between;align-items:center;gap:8px}.mtop b{font-size:15px}
.flt{top:53px;flex-wrap:nowrap;overflow-x:auto;padding:8px 12px;background:#fff;margin:0}.flt .scope{margin-left:0}
section{border-radius:0;border-left:0;border-right:0;margin-bottom:8px;padding:14px;scroll-margin-top:110px}.kpi{grid-template-columns:1fr 1fr}.kpi>div:nth-child(3){border-left:0}.kpi>div:nth-child(n+3){border-top:1px solid var(--line)}
.tbl{display:none}.ecards,.ocards{display:block}.ocard,.ecard{border:1px solid var(--line);border-radius:4px;padding:10px 12px;margin-bottom:8px;background:#fff}
.oc-h{display:flex;gap:8px;align-items:center;flex-wrap:wrap}.oc-h .chip{margin-left:auto}.ecard summary{display:flex;gap:8px;align-items:center;list-style:none;cursor:pointer}.ecard summary::-webkit-details-marker{display:none}
.ecard .sc{margin-left:auto;color:var(--sub);font-size:12px}.ecard[open] summary .ic{transform:rotate(180deg)}.ecard p{margin:8px 0 0;font-size:13px}
.search{margin-left:0;width:100%}.search input{width:100%}.totop{display:none}.dash{columns:1}.dcard{border-radius:0;border-left:0;border-right:0}.hxw{grid-template-columns:1fr}.set{grid-template-columns:1fr}.set .lab{width:100%}
.mnav{display:grid;grid-template-columns:repeat(var(--n),1fr);position:fixed;bottom:0;left:0;right:0;background:#fff;border-top:1px solid var(--line);z-index:6}
.mnav button{display:flex;flex-direction:column;align-items:center;gap:2px;border:0;background:none;padding:8px 0;font-size:11px;color:var(--sub)}.mnav button.on{color:var(--ink);font-weight:700}}
@media (prefers-reduced-motion:reduce){*{animation:none!important;transition:none!important;scroll-behavior:auto!important}}
@media print{aside,.mnav,.flt .segs,.acts,.totop,.memo,.mtop{display:none!important}body{background:#fff}.wrap{display:block}}
"""

JS = r"""
const D=JSON.parse(document.getElementById('data').textContent);const HR=D.meta.hr,G=['상','중','하'],GC={상:'#b83227',중:'#c7790a',하:'#8a939e'},SMALL=D.meta.small;
const $=id=>document.getElementById(id);const esc=s=>String(s??'').replace(/[&<>"']/g,c=>({'&':'&amp;','<':'&lt;','>':'&gt;','"':'&quot;',"'":'&#39;'}[c]));
const pct=v=>Math.round(v*100)+'%';const f1=v=>(Math.round(v*10)/10).toFixed(1);
let SET={};try{SET=JSON.parse(localStorage.getItem('hrdash-set')||'{}')}catch(_){}
const RM=()=>matchMedia('(prefers-reduced-motion: reduce)').matches||SET.motion==='off';
const ICON=n=>document.getElementById('ic-'+n).innerHTML;
// ---- 공통 필터: 주소 #f=d:본부;t:팀;g:상중;l:L3 ----
const DIVS=[...new Set(D.org.map(o=>o.d))];const TEAMS=D.org.filter(o=>!o.small).map(o=>({d:o.d,t:o.t}));
const LVS=HR?[...new Set(D.units.map(u=>u.lv))].sort():[];
function readF(){const f={d:'',t:'',g:SET.grade||'상중하',l:''};const m=location.hash.match(/^#f=(.*)$/);
 if(m)decodeURIComponent(m[1]).split(';').forEach(p=>{const i=p.indexOf(':');if(i>0){const k=p.slice(0,i),v=p.slice(i+1);if(k in f)f[k]=v}});
 if(!DIVS.includes(f.d))f.d='';if(!TEAMS.some(x=>x.t===f.t&&(!f.d||x.d===f.d)))f.t='';if(f.t&&!f.d)f.d=TEAMS.find(x=>x.t===f.t).d;
 f.g=G.filter(g=>f.g.includes(g)).join('')||'상중하';if(!HR||!LVS.includes(f.l))f.l='';return f}
let F=readF();
function writeF(){const p=[];if(F.d)p.push('d:'+F.d);if(F.t)p.push('t:'+F.t);if(F.g!=='상중하')p.push('g:'+F.g);if(F.l)p.push('l:'+F.l);
 history.replaceState(null,'',p.length?'#f='+encodeURIComponent(p.join(';')):location.pathname+location.search)}
const inD=x=>(!F.d||x.d===F.d)&&(!F.t||x.t===F.t);const inS=u=>inD(u)&&(!HR||!F.l||u.lv===F.l);const gOn=g=>g?F.g.includes(g):F.g==='상중하';
function agg(){const a={n:0,u:0,c:{상:0,중:0,하:0},h:{상:Array(8).fill(0),중:Array(8).fill(0),하:Array(8).fill(0)},dr:{}};
 D.units.forEach(u=>{if(!inS(u))return;if(HR){a.n++;if(!G.includes(u.g)){a.u++;return}a.c[u.g]++;if(u.a!=null)a.h[u.g][Math.min(Math.max(u.a,0),7)]++;if(u.g==='상')u.dk.forEach(k=>a.dr[k]=(a.dr[k]||0)+1)}
  else{a.n+=u.n;a.u+=u.u||0;G.forEach(g=>{a.c[g]+=u.c[g];u.h[g].forEach((v,i)=>a.h[g][i]+=v)});for(const k in u.dr)a.dr[k]=(a.dr[k]||0)+u.dr[k]}});
 a.sel=G.filter(gOn).reduce((s,g)=>s+a.c[g],0)+(gOn('')?a.u:0);return a}
// 미분류(빈 등급) 읽는 법 — 빈 등급이 1명 이상일 때만 미분류를 보인다. 등급이 매겨진 인원이 0명이면 비율을 0%로 두지 않고 '–'와 아래 문구를 적는다(0%만 보이면 위험이 없다고 읽히기 때문).
const NOG='등급이 매겨진 인원이 없다',gd=x=>G.reduce((s,g)=>s+x.c[g],0),nogH=k=>`<p class="empty">미분류 ${k}명 — ${NOG}. 0%가 아니라 판단할 수 없음입니다.</p>`;
const inc=k=>k>0?` · 미분류 ${k}명 포함`:'';
const few=n=>!HR&&n>0&&n<SMALL;
// 소규모 팀 — 인원이 SMALLT명 미만이면 1명 차이로 상 비율이 10%p 넘게 움직인다. 표시만 하고 조직 등급(hr-risk 값)은 바꾸지 않는다.
const SMALLT=D.meta.smallt,isSm=o=>!o.small&&o.n<SMALLT,SMH=`<span class="chip sm" title="${SMALLT}명 미만 팀 — 1명 차이로 비율이 10%p 넘게 움직입니다">소규모</span>`;const FEW=`<p class="empty">선택한 범위가 ${SMALL}명 미만이라 가렸습니다(공유용 규칙).</p>`;
// ---- 그림 도구 ----
const T=(x,y,t,a='start',c='#5b6573',s=12,b=0)=>`<text x="${(+x).toFixed(1)}" y="${(+y).toFixed(1)}" text-anchor="${a}" font-size="${s}" fill="${c}" stroke="#fff" stroke-width="3" paint-order="stroke"${b?' font-weight="700"':''}>${esc(t)}</text>`;
const svg=(w,h,lab,inner)=>`<svg viewBox="0 0 ${w} ${h}" role="img" aria-label="${esc(lab)}">${inner}</svg>`;
const lg=it=>'<span class="lg">'+it.map(([t,c])=>`<span><i class="sw" style="background:${c}"></i>${esc(t)}</span>`).join('')+'</span>';
const card=(id,title,note,body,legend='')=>{$(id).innerHTML=`<div class="dh"><h3>${title}</h3>${legend}</div>${body}<p class="sub">${note}</p>`};
function rateRows(rows,W,left,mx,ref,rh=28){const H=rh*rows.length+24,pw=W-left-92;let o='';
 for(const k of [0,.1,.2,.3,.4,.5,.6,.7,.8,.9,1])if(k<=mx+1e-9){const x=left+pw*k/mx;o+=`<line x1="${x.toFixed(1)}" x2="${x.toFixed(1)}" y1="0" y2="${H-20}" stroke="#eef0f3"/>`+T(x,H-6,pct(k),'middle','#8a939e',10)}
 if(ref!=null){const x=left+pw*ref/mx;o+=`<line x1="${x.toFixed(1)}" x2="${x.toFixed(1)}" y1="0" y2="${H-20}" stroke="#1d232b" stroke-dasharray="3 3"/>`}
 rows.forEach(([nm,v,c,txt,tip],i)=>{const y=i*rh+6;o+=T(left-8,y+13,nm,'end','#1d232b');if(v==null){o+=T(left,y+13,txt,'start','#8a939e',11);return}
  const w=Math.max(pw*v/mx,2);o+=`<rect class="bar" data-tip="${esc(tip)}" x="${left}" y="${y+2}" width="${w.toFixed(1)}" height="14" rx="3" fill="${c}"/>`+T(left+w+6,y+13,txt,'start','#1d232b',12)});return[H,o]}
const scopeName=()=>[F.d,F.t,HR&&F.l].filter(Boolean).join(' · ')||'회사 전체';
// ---- 대시보드 그림 6개 ----
function cScore(a){const sel=G.filter(gOn),n=[...Array(8)].map((_,v)=>sel.reduce((s,g)=>s+a.h[g][v],0)),tot=n.reduce((p,q)=>p+q,0);
 const note='3개 이상 해당 = 상 · 2개 = 중 · 0~1개 = 하. 점수는 먼저 확인할 순서이고 퇴사 확률이 아닙니다.',L=lg(sel.map(g=>[g,GC[g]]));
 if(!tot)return card('c-score','점수 분포',note,a.u&&!gd(a)?nogH(a.u):'<p class="empty">선택한 범위에 사람이 없습니다.</p>',L);if(few(tot))return card('c-score','점수 분포',note,FEW,L);
 const W=440,H=176,top=22,base=140,left=16,bw=(W-left*2)/8,mx=Math.max(1,...n);let o=`<line x1="${left}" x2="${W-left}" y1="${base}" y2="${base}" stroke="#c5cbd3"/>`;
 n.forEach((k,v)=>{const x=left+v*bw+3,g=sel.reduce((b,g)=>a.h[g][v]>a.h[b][v]?g:b,sel[0]),h=Math.max((base-top)*k/mx,5);
  if(k)o+=`<path data-tip="점수 ${v} · ${k}명 · 가장 많은 등급 ${g}" d="M${x.toFixed(1)},${base} V${(base-h+4).toFixed(1)} q0,-4 4,-4 H${(x+bw-10).toFixed(1)} q4,0 4,4 V${base} Z" fill="${GC[g]}"/>`+T(x+(bw-6)/2,base-h-6,k,'middle','#1d232b',12,1);
  o+=T(x+(bw-6)/2,base+16,v,'middle')});o+=T(W/2,base+33,'해당한 기준 수(점수 A, 0~7)','middle','#5b6573',11);
 card('c-score','점수 분포',note,svg(W,H,'점수 A별 인원',o),L)}
const HXS=D.meta.hxsrc==='결과'?'결과 엑셀의 근거 값으로 셈':'원본 인사 데이터로 셈',HXE='최신 hr-risk 결과(근거 값 시트)나 원본 인사 데이터(실행할 때 --source)를 넣으면 보입니다.';
// 평균은 스크립트(dash_data.py)가 기준마다 '자료가 있는 인원'으로 나눠 넣는다. null = 자료 없음(0점 아님).
const NA=()=>({n:0,v:Array(D.hx.axes.length).fill(null)});
const sm=v=>v.reduce((p,q)=>p+(q??0),0),cn=v=>v.filter(x=>x!=null).length,fv=v=>v==null?'–':f1(v);
const NAH='<span class="na">자료 없음</span>';
const totH=(v,f=f1)=>f(sm(v))+(cn(v)<v.length?` <span class="na">${cn(v)}개 기준</span>`:'');
function hxTeam(d,t){return D.hx.teams.find(r=>(!d||r.d===d)&&r.t===t)}
function hxAvg(on){if(on&&F.t)return hxTeam(F.d,F.t)||NA();if(on&&F.d)return D.hx.div[F.d]||NA();return D.hx.all}
function cAxes(){const t='기준별 근거 점수 평균 '+'<span class="chip g-line">검토용</span>';
 if(!D.hx)return card('c-axes',t,'점수표: md/평가 주요 근거 점수기준표.md (검토용).',`<p class="empty">${HXE}</p>`);
 const al=hxAvg(0),sc=hxAvg(1),on=!!(F.d||F.t),A=D.hx.axes,W=440,left=76,rh=26,pw=W-left-70,H=rh*A.length+24;let o='';
 for(let k=0;k<6;k++){const x=left+pw*k/5;o+=`<line x1="${x.toFixed(1)}" x2="${x.toFixed(1)}" y1="0" y2="${H-20}" stroke="#eef0f3"/>`+T(x,H-6,k,'middle','#8a939e',10)}
 const x3=left+pw*3/5;o+=`<line x1="${x3.toFixed(1)}" x2="${x3.toFixed(1)}" y1="0" y2="${H-20}" stroke="#c5cbd3" stroke-dasharray="3 3"/>`;
 A.forEach((a,i)=>{const y=i*rh+6,xa=left+pw*(al.v[i]??0)/5,xs=left+pw*(sc.v[i]??0)/5,na=v=>v==null?'자료 없음':f1(v);o+=T(left-8,y+13,a,'end','#1d232b');
  if(al.v[i]!=null)o+=`<rect class="bar" x="${left}" y="${y+4}" width="${Math.max(xa-left,2).toFixed(1)}" height="10" rx="3" fill="#c5cbd3" data-tip="${esc(a)} 회사 전체 평균 ${f1(al.v[i])}점"/>`;
  if(on&&sc.v[i]!=null)o+=`<circle cx="${xs.toFixed(1)}" cy="${y+9}" r="5.5" fill="#1d232b" stroke="#fff" stroke-width="2" data-tip="${esc(a)} ${esc(scopeName())} 평균 ${f1(sc.v[i])}점"/>`;
  o+=T(left+pw+10,y+13,on?`${na(sc.v[i])} / ${na(al.v[i])}`:na(al.v[i]),'start',(on?sc.v[i]:al.v[i])==null?'#8a939e':'#1d232b',11)});
 card('c-axes',t,`0~5점, 점선 3점 = 해당이 시작되는 점수. 빈칸(설문 미응답 등)은 0점으로 세지 않고 자료가 있는 사람만으로 평균을 냅니다. ${HXS} · ${on?`오른쪽 = ${esc(scopeName())} / 회사 전체. `:''}등급 · 직급 필터는 적용되지 않습니다(팀 단위 평균).`,svg(W,H,'기준별 근거 점수 평균',o),lg(on?[[scopeName(),'#1d232b'],['회사 전체','#c5cbd3']]:[['회사 전체','#c5cbd3']]))}
function cDrv(a){const note=`상 ${a.c['상']}명의 주요 근거(사람당 최대 3개)에 몇 번 나왔는지. 사람 수가 아닌 합계입니다.`;
 if(!gOn('상'))return card('c-drv','상 등급의 주요 근거',note,'<p class="empty">등급 필터에 상이 없어 비어 있습니다.</p>');
 if(!a.c['상'])return card('c-drv','상 등급의 주요 근거',note,a.u&&!gd(a)?nogH(a.u):'<p class="empty">선택한 범위에 상 등급이 없습니다.</p>');if(few(a.c['상']))return card('c-drv','상 등급의 주요 근거',note,FEW);
 const rows=Object.entries(a.dr).sort((p,q)=>q[1]-p[1]).slice(0,7),W=440,left=92,rh=26,pw=W-left-70,H=rh*rows.length+6,n=a.c['상'];let o='';
 rows.forEach(([k,c],i)=>{const y=i*rh+4,w=pw*c/n;o+=T(left-8,y+13,k,'end','#1d232b')+`<rect class="bar" data-tip="상 ${n}명 중 ${c}명의 주요 근거에 ${esc(k)}" x="${left}" y="${y+2}" width="${w.toFixed(1)}" height="14" rx="3" fill="${GC['상']}"/>`+T(left+w+6,y+13,`${c}명 · ${pct(c/n)}`,'start','#1d232b',12)});
 card('c-drv','상 등급의 주요 근거',note,svg(W,H,'상 등급 주요 근거 빈도',o))}
function totalRate(){let n=0,h=0,k=0;D.units.forEach(u=>{if(HR){n++;h+=u.g==='상';k+=G.includes(u.g)}else{n+=u.n;h+=u.c['상'];k+=gd(u)}});return n&&k?h/n:null}
const totTxt=t=>t==null?`– (${NOG})`:pct(t);
function byKey(key){const m={};D.units.forEach(u=>{if(!inS(u))return;const k=key(u);if(k==null)return;const x=m[k]||(m[k]={n:0,h:0,c:{상:0,중:0,하:0}});
 if(HR){x.n++;x.h+=u.g==='상';if(G.includes(u.g))x.c[u.g]++}else{x.n+=u.n;x.h+=u.c['상'];G.forEach(g=>x.c[g]+=u.c[g])}});return m}
function cDiv(){const tot=totalRate(),m=byKey(u=>u.d),rows=Object.entries(m).map(([d,x])=>[d,gd(x)?x.h/x.n:null,x.n,x.h,x.n-gd(x)]).sort((p,q)=>(q[1]??-1)-(p[1]??-1));
 const note=`점선 = 회사 전체 ${totTxt(tot)}. ${rows.some(r=>r[4]>0)?'비율 = 상 ÷ 전체 인원(미분류 포함). ':''}인원이 다르니 수보다 비율로 비교합니다. 등급 필터는 적용되지 않습니다.`;
 if(!rows.length)return card('c-div','본부별 상 비율',note,'<p class="empty">선택한 범위에 사람이 없습니다.</p>');
 const mx=Math.max(.3,Math.max(0,...rows.map(r=>r[1]??0))+.05),[H,o]=rateRows(rows.map(([d,r,n,s,k])=>[d,r,GC['상'],r==null?`– · ${NOG} (미분류 ${k}명)`:`${pct(r)} · ${s}/${n}명${inc(k)}`,`${d} 상 ${s}명 / ${n}명 = ${r==null?'–':pct(r)}${inc(k)}`]),440,92,mx,tot);
 card('c-div','본부별 상 비율',note,svg(440,H,'본부별 상 비율',o))}
function cTeam(){const tot=totalRate(),m=byKey(u=>u.t),og={};D.org.forEach(o=>og[o.d+'/'+o.t]=o);const rows=[];
 D.org.filter(inD).forEach(o=>{if(o.small){rows.push([o.t,null,'',`${SMALL}명 미만 · 가림`,'',-1]);return}const x=m[o.t];if(!x)return;
  const k=x.n-gd(x);if(!gd(x)){rows.push([o.t,null,'',`– · ${NOG} (미분류 ${k}명)`,'',-.5]);return}
  rows.push([o.t,x.h/x.n,GC[o.og]||'#8a939e',`${pct(x.h/x.n)} · ${x.h}/${x.n}명${inc(k)}${isSm(o)?' · 소규모':''}`,`${o.d} ${o.t} 상 ${x.h}명 / ${x.n}명${inc(k)} · 조직 등급 ${o.og}${isSm(o)?` · 소규모(${SMALLT}명 미만)`:''}`,x.h/x.n])});
 rows.sort((p,q)=>q[5]-p[5]);const note=`막대 색 = 조직 등급. 점선 = 회사 전체 ${totTxt(tot)}. 소규모 = ${SMALLT}명 미만 팀 — 1명 차이로 비율이 10%p 넘게 움직이니 비율만으로 비교하지 않습니다(조직 등급은 그대로).`+(HR?'':` ${SMALL}명 미만 팀은 비율을 가립니다.`)+' 등급 필터는 적용되지 않습니다.',L=lg([['조직 상',GC['상']],['중',GC['중']],['하',GC['하']]]);
 if(!rows.length)return card('c-team','팀별 상 비율',note,'<p class="empty">선택한 범위에 팀이 없습니다.</p>',L);
 const vs=rows.filter(r=>r[1]!=null).map(r=>r[1]),mx=Math.max(.3,(vs.length?Math.max(...vs):0)+.05),[H,o]=rateRows(rows,440,104,mx,tot,24);
 card('c-team','팀별 상 비율',note,svg(440,H,'팀별 상 비율',o),L)}
function cRef(){const it=D.ref;if(!it.length){$('c-ref').hidden=true;return}const W=440,left=120,rh=26,pw=W-left-50,cx=left+pw/2,mx=Math.max(.25,...it.map(x=>Math.abs(x[1]))),H=rh*it.length+24;
 let o=`<line x1="${cx.toFixed(1)}" x2="${cx.toFixed(1)}" y1="0" y2="${H-20}" stroke="#8a939e"/>`+T(cx,H-6,'0','middle','#8a939e',10)+T(left,H-6,'-'+mx.toFixed(2),'start','#8a939e',10)+T(left+pw,H-6,'+'+mx.toFixed(2),'end','#8a939e',10);
 it.forEach(([k,v],i)=>{const y=i*rh+6,w=pw/2*Math.abs(v)/mx,x=v>=0?cx:cx-w,c=v>=0?'#b83227':'#1f5fa8',s=(v>=0?'+':'')+v.toFixed(2);
  o+=T(left-8,y+13,k,'end','#1d232b')+`<rect data-tip="${esc(k)} ${s}" x="${x.toFixed(1)}" y="${y+2}" width="${w.toFixed(1)}" height="14" rx="3" fill="${c}"/>`+T(v>=0?cx+w+6:cx-w-6,y+13,s,v>=0?'start':'end','#1d232b',11)});
 card('c-ref','참고 지표 — 기준 밖 강한 신호','퇴사와 함께 움직인 정도(상관). 점수에는 넣지 않았고 HR이 볼 참고용입니다. 회사 전체 값이라 필터와 무관합니다.',svg(W,H,'참고 지표',o),lg([['+ 높을수록 퇴사 쪽','#b83227'],['- 낮을수록 퇴사 쪽','#1f5fa8']]))}
function cTrend(){const t=D.trend||[],note='회사 전체 상 · 중 · 하 인원(결과/ 아래 달마다 결과 엑셀). 필터와 무관합니다.';
 if(t.length<2)return card('c-trend','월별 변화',note,`<p class="empty">자료 없음 — 결과가 ${t.length?esc(t[0].m)+' 한 달':'0개월'}뿐이라 비교할 달이 없습니다. hr-risk를 다음 달 기준일로 실행하면 여기에 쌓입니다.</p>`);
 const W=440,H=170,l=34,r=16,top=14,base=130,mx=Math.max(...t.map(x=>Math.max(x.c['상'],x.c['중'],x.c['하']))),X=i=>l+(W-l-r)*i/(t.length-1),Y=v=>base-(base-top)*v/mx;let o=`<line x1="${l}" x2="${W-r}" y1="${base}" y2="${base}" stroke="#c5cbd3"/>`;
 G.forEach(g=>{o+=`<polyline fill="none" stroke="${GC[g]}" stroke-width="2" points="${t.map((x,i)=>X(i).toFixed(1)+','+Y(x.c[g]).toFixed(1)).join(' ')}"/>`;t.forEach((x,i)=>o+=`<circle cx="${X(i).toFixed(1)}" cy="${Y(x.c[g]).toFixed(1)}" r="4" fill="${GC[g]}" stroke="#fff" stroke-width="2" data-tip="${esc(x.m)} ${g} ${x.c[g]}명"/>`);o+=T(X(t.length-1)+6,Y(t[t.length-1].c[g])+4,t[t.length-1].c[g],'start','#1d232b',11)});
 t.forEach((x,i)=>o+=T(X(i),base+16,x.m,'middle','#5b6573',11));card('c-trend','월별 변화',note,svg(W,H,'월별 등급 인원',o),lg(G.map(g=>[g,GC[g]])))}
// ---- 인원 · 본부 · 조직 · 근거 점수 · 직원 ----
let first=true;
function count(el,t){if(!first||RM()){el.textContent=t;return}let s=null;const f=ts=>{s=s||ts;const p=Math.min((ts-s)/500,1);el.textContent=Math.round(t*(1-Math.pow(1-p,3)));if(p<1)requestAnimationFrame(f)};requestAnimationFrame(f)}
function rKpi(a){const box=$('kpi');box.innerHTML=`<div><span class="sub">${esc(scopeName())}</span><b class="num"></b></div>`+G.map((g,i)=>`<div class="k-${['hi','mid','lo'][i]}${gOn(g)?'':' off'}"><span class="sub"><span class="chip g-${['hi','mid','lo'][i]}">${g}</span> ${a.n&&gd(a)?pct(a.c[g]/a.n):'–'}</span><b class="num"></b></div>`).join('')
  +(a.u?`<div class="k-na${gOn('')?'':' off'}"><span class="sub"><span class="chip g-na">미분류</span> ${pct(a.u/a.n)} · 등급 빈칸</span><b class="num"></b></div>`:'')
  +(a.u?`<p class="sub k-note">${gd(a)?`비율은 미분류 ${a.u}명을 포함한 ${a.n}명 기준입니다.`:`${NOG} — 상 · 중 · 하 비율은 0%가 아니라 판단할 수 없음입니다.`}</p>`:'');
 box.style.gridTemplateColumns=a.u&&innerWidth>720?'repeat(5,1fr)':'';
 const bs=box.querySelectorAll('b');count(bs[0],a.n);G.forEach((g,i)=>count(bs[i+1],a.c[g]));if(a.u)count(bs[4],a.u)}
function rDiv(){const m=byKey(u=>u.d),en=Object.entries(m),W=620,rh=32,left=96;if(!en.length){$('divbars').innerHTML='<p class="empty">선택한 범위에 사람이 없습니다.</p>';return}
 const sel=G.filter(gOn),mx=Math.max(1,...en.map(([,x])=>sel.reduce((s,g)=>s+x.c[g],0)));let o='';
 en.forEach(([d,x],i)=>{const y=i*rh+4;let px=left;o+=T(left-8,y+15,d,'end');sel.forEach(g=>{const w=(W-left-50)*x.c[g]/mx;
  if(w)o+=`<rect class="bar" style="animation-delay:${(i*.08).toFixed(2)}s" x="${px.toFixed(1)}" y="${y}" width="${w.toFixed(1)}" height="20" fill="${GC[g]}" data-tip="${esc(d)} ${g} ${x.c[g]}명"/>`;
  if(w>20)o+=`<text x="${(px+w/2).toFixed(1)}" y="${y+14}" text-anchor="middle" font-size="11" fill="#fff" font-weight="700">${x.c[g]}</text>`;px+=w});
  o+=T(px+6,y+15,gd(x)?sel.reduce((s,g)=>s+x.c[g],0)+'명':`미분류 ${x.n}명 — ${NOG}`,'start',gd(x)?'#1d232b':'#8a939e')});
 $('divbars').innerHTML=`<svg viewBox="0 0 ${W} ${rh*en.length+6}" class="chart" role="img" aria-label="본부별 등급 인원">${o}</svg>`}
const MEMO_KEY='hrdash-memo';let MEMO={};if(HR){try{MEMO=JSON.parse(localStorage.getItem(MEMO_KEY)||'{}')}catch(_){}}
const mk=k=>D.meta.asof+'/'+k;const mbtn=(k,lab)=>HR?`<button class="memo${MEMO[mk(k)]?' has':''}" data-memo="${esc(k)}" data-lab="${esc(lab)}" aria-label="${esc(lab)} 메모">${ICON('memo')}</button>`:'';
function rOrg(){const rows=D.org.filter(inD);$('orgn').textContent=rows.length+'개 팀';
 $('orgt').innerHTML='<tr><th>본부</th><th>팀</th><th class="n">인원</th><th class="n">상</th><th class="n">중</th><th class="n">하</th><th class="n">상 비율</th><th>조직 등급</th><th>조치 방향</th>'+(HR?'<th>메모</th>':'')+'</tr>'+rows.map(o=>{
  const cells=o.small?`<td class="n" colspan="3"><span class="chip g-na">${SMALL}명 미만</span></td>`:G.map(g=>`<td class="n">${o.c[g]}</td>`).join(''),k=o.small?0:o.n-gd(o),rate=o.small?'–':!gd(o)?`– <span class="na">${NOG}</span>`:pct(o.c['상']/o.n)+(k>0?` <span class="na">미분류 ${k}명 포함</span>`:'')+(isSm(o)?SMH:'');
  return `<tr><td class="nw">${esc(o.d)}${zb('d:'+o.d,o.d)}</td><td class="nw">${esc(o.t)}${o.small?'':zb('t:'+o.d+'/'+o.t,o.t)}</td><td class="n">${o.n}</td>${cells}<td class="n">${rate}</td><td><span class="chip g-${{상:'hi',중:'mid',하:'lo'}[o.og]||'na'}">${esc(o.og)}</span></td><td class="act">${esc(o.act)}</td>${HR?`<td>${mbtn('팀/'+o.d+'/'+o.t,o.t)}</td>`:''}</tr>`}).join('');
 $('orgc').innerHTML=rows.map(o=>`<div class="ocard"><div class="oc-h"><b>${esc(o.t)}</b>${o.small?'':zb('t:'+o.d+'/'+o.t,o.t)}<span class="sub">${esc(o.d)} · ${o.n}명</span>${HR?mbtn('팀/'+o.d+'/'+o.t,o.t):''}<span class="chip g-${{상:'hi',중:'mid',하:'lo'}[o.og]||'na'}">${esc(o.og)}</span></div><div class="num">${o.small?`<span class="chip g-na">${SMALL}명 미만</span>`:G.map(g=>`${g} <b>${o.c[g]}</b>`).join(' · ')+(isSm(o)?SMH:'')}</div><div class="sub">${esc(o.act)}</div></div>`).join('')}
function hept(sets){const A=D.hx.axes,P=(i,v)=>{const a=-Math.PI/2+2*Math.PI*i/A.length;return[(92*v/5*Math.cos(a)),(92*v/5*Math.sin(a))]},pg=v=>v.map((x,i)=>P(i,x).map(n=>n.toFixed(1)).join(',')).join(' ');
 let o='';[5,3].forEach(l=>o+=`<polygon points="${pg(Array(A.length).fill(l))}" fill="none" stroke="${l===3?'#9aa3ad':'#dde1e6'}"${l===3?' stroke-dasharray="3 3"':''}/>`);
  const miss=new Set();sets.forEach(([v])=>v.forEach((x,i)=>{if(x==null)miss.add(i)}));
 A.forEach((a,i)=>{const[x,y]=P(i,5),[lx,ly]=P(i,6.1),an=Math.abs(lx)<8?'middle':lx>0?'start':'end';o+=`<line x1="0" y1="0" x2="${x.toFixed(1)}" y2="${y.toFixed(1)}" stroke="#eef0f3"/>`+T(lx,ly+4,a,an,'#1d232b',11)+(miss.has(i)?T(lx,ly+17,'자료 없음',an,'#8a939e',10):'')});
 // 자료 없는 축은 0점(중심)과 구별되게 그 꼭짓점에 닿는 변을 회색 점선으로 그린다
 const eg=(v,c,w)=>v.map((x,i)=>{const j=(i+1)%v.length,na=x==null||v[j]==null,[x1,y1]=P(i,x??0),[x2,y2]=P(j,v[j]??0);return`<line x1="${x1.toFixed(1)}" y1="${y1.toFixed(1)}" x2="${x2.toFixed(1)}" y2="${y2.toFixed(1)}" stroke="${na?'#9aa3ad':c}" stroke-width="${na?1.5:w}"${na?' stroke-dasharray="3 3"':''}/>`}).join('');
 sets.forEach(([v,lab,fill,c])=>{const full=v.every(x=>x!=null),pv=v.map(x=>x??0);
  o+=fill?`<polygon points="${pg(pv)}" fill="#8a939e" fill-opacity=".25" stroke="${full?'#5b6573':'none'}" data-tip="${esc(lab)}"/>`+(full?'':eg(v,'#5b6573',1))
         :`<polygon points="${pg(pv)}" fill="none" stroke="${full?c||'#1d232b':'none'}" stroke-width="2.5" data-tip="${esc(lab)}"/>`+(full?'':eg(v,c||'#1d232b',2.5))});
 return `<svg viewBox="-178 -118 356 236" role="img" aria-label="근거 점수 칠각형">${o}</svg>`+lg(sets.map(([,l,f,c])=>[l,f?'#8a939e':(c||'#1d232b')]))}
function avgOf(k){const[kind,rest]=[k.slice(0,1),k.slice(2)];
 if(kind==='d')return D.hx.div[rest]||NA();const r=D.hx.teams.find(r=>r.d+'/'+r.t===rest);return r||NA()}
const zb=(k,lab)=>D.hx?`<button class="mg" data-hxm="${esc(k)}" aria-label="${esc(lab)} 근거 점수 보기" title="${esc(lab)} 근거 점수">${ICON('zoom')}</button>`:'';
document.addEventListener('click',ev=>{const b=ev.target.closest&&ev.target.closest('[data-hxm]');if(!b||!D.hx)return;const k=b.dataset.hxm,lab=k.slice(2).replace('/',' '),x=avgOf(k),al=hxAvg(0),A=D.hx.axes;
 if(!x.n)return;$('hxm-h').textContent=lab+' 근거 점수';
 $('hxm-b').innerHTML=`<div class="hxw" style="grid-template-columns:1fr">${hept([[al.v,'회사 전체 평균',1],[x.v,lab+' 평균 ('+x.n+'명)',0]])}<table class="hxt"><tr><th>기준</th><th class="n">${esc(lab)}</th><th class="n">회사 전체</th></tr>`+
  A.map((a,i)=>`<tr><td>${esc(a)}</td><td class="n${x.v[i]>=3?' hi3':''}">${x.v[i]==null?NAH:f1(x.v[i])}</td><td class="n">${al.v[i]==null?NAH:f1(al.v[i])}</td></tr>`).join('')+
  `<tr><td><b>합계(35)</b></td><td class="n"><b>${totH(x.v)}</b></td><td class="n">${totH(al.v)}</td></tr></table></div><p class="sub">${HXS} 본부 · 팀 평균(검토용 점수표). 빈칸은 0점으로 세지 않고 자료가 있는 사람만으로 평균을 냅니다. ${HR?'직원별 7개 점수는 직원 표 번호 옆 돋보기에서 봅니다.':'직원 한 명의 점수는 이 파일에 없습니다.'}</p>`;$('hxm').showModal()});
function rHx(){if(!D.hx){$('hxw').innerHTML=`<p class="empty">기준 7개 × 0~5점 칠각형과 팀별 표 — ${HXE}</p>`;return}
 const A=D.hx.axes,al=hxAvg(0);
 const rows=D.hx.teams.filter(r=>r.t&&inD(r)),cell=(v,i,r)=>`<td class="n${v>=3?' hi3':''}">${v==null?NAH:f1(v)}${HR&&r&&r.m&&r.m[i]<r.n?` <span class="na">· ${r.m[i]}/${r.n}명</span>`:''}</td>`;
 if(!HX.modes.includes(HX.mode))HX.mode=HX.modes[0];
 $('hxw').innerHTML=`<div class="hxp"><div class="segs" role="group" aria-label="비교 단위">${HX.modes.map(m=>`<button class="seg" data-hxmode="${m}" aria-pressed="${m===HX.mode}">${HXN[m]}</button>`).join('')}</div>`+
  `<input class="hxq" id="hx-q" placeholder="${HR?'번호 · ':''}팀 · 본부 찾기" aria-label="비교할 대상 찾기" value="${esc(HX.q)}">`+
  `<div class="hxbar"><span class="sub" id="hx-n"></span><button class="btn" id="hx-clr">모두 빼기</button></div><div class="hx-list" id="hx-list"></div></div><div id="hx-ch"></div>`+
  `<div class="tbl hxt" style="display:block;grid-column:1/-1"><table><tr><th>본부</th><th>팀</th><th class="n">인원</th>${A.map(a=>`<th class="n">${esc(a)}</th>`).join('')}<th class="n">합계(35)</th></tr>`+
  rows.map(r=>`<tr><td class="nw">${esc(r.d)}${zb('d:'+r.d,r.d)}</td><td class="nw">${esc(r.t)}${zb('t:'+r.d+'/'+r.t,r.t)}</td><td class="n">${r.n}</td>${r.v.map((v,i)=>cell(v,i,r)).join('')}<td class="n"><b>${totH(r.v)}</b></td></tr>`).join('')+
  `<tr><td colspan="2"><b>회사 전체</b></td><td class="n">${al.n}</td>${al.v.map((v,i)=>cell(v,i,al)).join('')}<td class="n"><b>${totH(al.v)}</b></td></tr></table></div>`+
  `<p class="sub">빈칸(설문 미응답 등)은 0점으로 세지 않고 자료가 있는 사람만으로 평균을 냅니다.${HR?' 기준 옆 n/m명 = 자료가 있는 인원(HR용에만 표시).':''}</p>`;
 document.querySelectorAll('[data-hxmode]').forEach(b=>b.onclick=()=>{HX.mode=b.dataset.hxmode;document.querySelectorAll('[data-hxmode]').forEach(x=>x.setAttribute('aria-pressed',x===b));hxList()});
 $('hx-q').oninput=ev=>{HX.q=ev.target.value;hxList()};$('hx-clr').onclick=()=>{HX.sel=[];hxList();hxDraw()};hxList();hxDraw()}
// 근거 점수 비교 — 시안 A: 개인(HR용) · 팀 평균 · 본부 평균 중 최대 6개를 겹쳐 본다. 점수는 그대로, 공통 필터는 목록만 거른다.
const HXC=['#b83227','#1f5fa8','#c7790a','#2e7d32','#7b3fa0','#0f766e'],HXN={p:'개인',t:'팀 평균',d:'본부 평균'};
const HX={modes:(HR&&D.units.some(u=>u.x)?['p']:[]).concat(['t','d']),mode:'t',q:'',sel:[]};
function hxItems(m,all){const okD=all?()=>true:inD;
 if(m==='p')return D.units.filter(u=>u.x&&(all||inS(u)&&gOn(u.g))).map(u=>({id:'p:'+u.id,label:u.id,sub:u.t+' · '+u.lv,g:u.g,v:u.x.map(x=>x[1])}));
 if(m==='t')return D.hx.teams.filter(r=>r.t&&okD(r)).map(r=>({id:'t:'+r.d+'/'+r.t,label:r.t,sub:r.d+' · '+r.n+'명',v:r.v}));
 return[...new Set(D.hx.teams.filter(okD).map(r=>r.d))].map(d=>{const x=avgOf('d:'+d);return{id:'d:'+d,label:d,sub:x.n+'명',v:x.v}})}
function hxFind(id){return hxItems(id[0],1).find(x=>x.id===id)}
function hxList(){const q=HX.q.trim(),it=hxItems(HX.mode).filter(x=>!q||(x.label+' '+x.sub).includes(q));
 $('hx-list').innerHTML=it.length?it.map(x=>{const j=HX.sel.indexOf(x.id);return`<button class="hx-it" data-hxid="${esc(x.id)}" aria-pressed="${j>=0}" style="--c:${j>=0?HXC[j]:'transparent'}"><i class="sw"></i>${x.g?`<span class="chip g-${{상:'hi',중:'mid',하:'lo'}[x.g]}">${x.g}</span>`:''}<b>${esc(x.label)}</b><span class="sub">${esc(x.sub)}</span><span class="t">${f1(sm(x.v))}${cn(x.v)<x.v.length?'*':''}</span></button>`}).join(''):'<p class="empty">선택한 범위 · 찾는 말에 맞는 대상이 없습니다.</p>';
 $('hx-n').textContent=`${it.length}개 · 고른 것 ${HX.sel.length}/6`;
 document.querySelectorAll('.hx-it').forEach(b=>b.onclick=()=>{const id=b.dataset.hxid,j=HX.sel.indexOf(id);if(j>=0)HX.sel.splice(j,1);else if(HX.sel.length<6)HX.sel.push(id);else{$('hx-n').textContent='최대 6개까지 겹쳐 봅니다 — 하나를 빼고 고르세요.';return}hxList();hxDraw()})}
function hxDraw(){const A=D.hx.axes,al=hxAvg(0),L=HX.sel.map((id,j)=>{const x=hxFind(id);return x&&{...x,c:HXC[j]}}).filter(Boolean);
 const sets=[[al.v,'회사 전체 평균',1],...L.map(x=>[x.v,x.label+(x.id[0]==='p'?'':' 평균'),0,x.c])];
 $('hx-ch').innerHTML=hept(sets)+(L.length?`<div class="tbl hxt" style="display:block"><table><tr><th>대상</th>${A.map(a=>`<th class="n">${esc(a)}</th>`).join('')}<th class="n">합계(35)</th></tr>`+
  [...L,{label:'회사 전체 평균',v:al.v,c:'#8a939e',id:'all'}].map(x=>`<tr><td class="nw"><i class="sw" style="background:${x.c}"></i> ${esc(x.label)}${x.id[0]==='t'||x.id[0]==='d'?' 평균':''}</td>${x.v.map(v=>`<td class="n${v>=3?' hi3':''}">${v==null?NAH:f1(v)}</td>`).join('')}<td class="n"><b>${totH(x.v)}</b></td></tr>`).join('')+'</table></div>'
  :'<p class="sub">왼쪽 목록에서 고르면 회사 전체 평균 위에 겹쳐 그립니다(최대 6개). 점선 = 3점(A 방식에서 해당이 시작되는 구간).</p>')}
function whyH(w){return'<div class="why">'+w.map(([k,v,p])=>`<span${p!=null?` data-tip="근거 점수 ${p}점 (0~5, 3점부터 해당)"`:''}><small>${esc(k)}</small><b>${esc(v)}</b>${p!=null?`<i class="pt${p>=3?' p3':''}">${p}점</i>`:''}</span>`).join('')+'</div>'}
const pz=u=>`<button class="mg" data-pz="${esc(u.id)}" aria-label="${esc(u.id)} 근거 점수 보기" title="${esc(u.id)} 근거 점수">${ICON('zoom')}</button>`;
document.addEventListener('click',ev=>{const b=ev.target.closest&&ev.target.closest('[data-pz]');if(!b)return;ev.preventDefault();const u=D.units.find(x=>x.id===b.dataset.pz);if(!u)return;
 const A=D.meta.axes,sc={};if(u.x)A.forEach((a,i)=>sc[a]=u.x[i]);else u.w.forEach(([k,v,p])=>{if(p!=null)sc[k]=[v,p]});
 const tm=D.hx?avgOf('t:'+u.d+'/'+u.t):null,al=D.hx?hxAvg(0):null,got=Object.values(sc).filter(q=>q[1]!=null),tot=got.reduce((p,q)=>p+q[1],0),full=!!(u.x&&D.hx);
 $('hxm-h').textContent=u.id+' 근거 점수';
 $('hxm-b').innerHTML=`<p><span class="chip g-${{상:'hi',중:'mid',하:'lo'}[u.g]||'na'}">${u.g||'미분류'}</span> ${esc(u.t)} · ${esc(u.lv)} · 점수 A ${u.a??NAH}</p>`+
  `<div class="hxw" style="grid-template-columns:1fr">${full?'<div>'+hept([[tm.v,u.t+' 평균 ('+tm.n+'명)',1],[u.x.map(x=>x[1]),u.id,0]])+'</div>':''}<table class="hxt"><tr><th>기준</th><th>${u.x?'값':'주요 근거 값'}</th><th class="n">이 직원</th>${D.hx?'<th class="n">팀 평균</th><th class="n">회사 평균</th>':''}</tr>`+
  A.map((a,i)=>{const x=sc[a];return`<tr><td>${esc(a)}</td><td>${x?esc(x[0]):'<span class="chip g-na">없음</span>'}</td><td class="n${x&&x[1]>=3?' hi3':''}">${x&&x[1]!=null?x[1]+'점':x?NAH:'–'}</td>${D.hx?`<td class="n">${fv(tm.v[i])}</td><td class="n">${fv(al.v[i])}</td>`:''}</tr>`}).join('')+
  (u.x?`<tr><td><b>합계(35)</b></td><td></td><td class="n"><b>${tot}</b>${got.length<A.length?` <span class="na">${got.length}개 기준</span>`:''}</td>${D.hx?`<td class="n">${totH(tm.v)}</td><td class="n">${totH(al.v)}</td>`:''}</tr>`:'')+
  `</table></div><p class="sub">점수표: md/평가 주요 근거 점수기준표.md (검토용) — 0~5점, 3점 = A 방식에서 해당이 시작되는 구간. `+
  (u.x?'결과 엑셀의 근거 값(기준 7개)으로 셈. 빈칸(설문 미응답 · 평가 없음 등)은 점수를 매기지 않고 자료 없음으로 둡니다(0점 아님). 합계는 자료가 있는 기준만 더합니다. 근거 점수는 면담 때 볼 참고이고 등급(점수 A)과 따로입니다.'
      :`주요 근거(최대 3개)에 나온 기준만 점수가 있고, 나머지는 '없음'으로 둡니다. ${got.length?'이 직원 주요 근거 점수 합 '+tot+'점('+got.length+'개).':''} 7개 모두 보려면 최신 hr-risk로 결과를 다시 만드세요(근거 값 시트).`)+`</p>`;$('hxm').showModal()});
// 먼저 확인할 직원 — 점수 A(지금 등급 방식) 높은 순으로 위 10명만 먼저 보이고, 나머지는 [펼치기]로 연다(상자 안 스크롤 없음).
// 점수 C는 검증 결과에 따라 '참고 · 검증 미통과' 라벨 · % 단위 · 회색으로 둔다. 확인 순서는 점수 A로만 정한다.
const TOPN=10;let EXP=false;
function rEmp(){if(!HR)return;const q=($('q').value||'').trim(),rows=D.units.filter(u=>inS(u)&&gOn(u.g)&&(!q||(u.d+' '+u.t+' '+u.w.map(x=>x.join(' ')).join(' ')).includes(q))).sort((x,y)=>(y.a??-1)-(x.a??-1));
 const vis=EXP?rows:rows.slice(0,TOPN),rest=rows.length-vis.length;$('shown').textContent=rows.length;$('vis').textContent=vis.length;
 const g2=g=>`<span class="chip g-${{상:'hi',중:'mid',하:'lo'}[g]||'na'}">${g||'미분류'}</span>`,CR=D.meta.cref,cv=c=>c==null||String(c).trim()===''?NAH:esc(c)+'%';
 $('empt').innerHTML=`<tr><th>번호</th><th>팀</th><th>직급</th><th>등급</th><th class="n">점수 A</th><th class="n${CR.ok?'':' ref'}">점수 C${CR.ok?'':' <span class="chip g-na">참고 · 검증 미통과</span>'}</th><th>주요 근거</th><th>조치 방향</th><th>메모</th></tr>`+vis.map(u=>
  `<tr><td class="nw">${esc(u.id)}${pz(u)}</td><td class="nw">${esc(u.t)}<div class="sub">${esc(u.d)}</div></td><td class="nw">${esc(u.lv)}</td><td>${g2(u.g)}${u.st&&u.st!=='재직'?' <span class="chip g-na">'+esc(u.st)+'</span>':''}</td><td class="n">${u.a??NAH}</td><td class="n${CR.ok?'':' ref'}">${cv(u.c)}</td><td>${whyH(u.w)}</td><td class="act">${esc(u.act)}</td><td>${mbtn(u.id,u.id)}</td></tr>`).join('');
 const mb=$('emp-more');mb.hidden=rows.length<=TOPN;mb.setAttribute('aria-expanded',EXP);mb.innerHTML=EXP?`${ICON('up')} 위 ${TOPN}명만 보기`:`${ICON('down')} 나머지 ${rest}명 펼치기`;
 $('empc').innerHTML=vis.map(u=>`<details class="ecard"><summary>${g2(u.g)}<b>${esc(u.id)}</b>${pz(u)}${mbtn(u.id,u.id)}<span class="sub">${esc(u.t)} · ${esc(u.lv)}</span><span class="sc num">A ${u.a??'–'}</span>${ICON('down')}</summary><div class="sub">근거</div>${whyH(u.w)}<p><span class="sub">조치</span> ${esc(u.act)}</p></details>`).join('')}
// ---- 필터 줄 ----
function rFilter(){const ds=$('f-d'),ts=$('f-t');ds.innerHTML='<option value="">전체 본부</option>'+DIVS.map(d=>`<option${d===F.d?' selected':''}>${esc(d)}</option>`).join('');
 ts.innerHTML='<option value="">전체 팀</option>'+TEAMS.filter(x=>!F.d||x.d===F.d).map(x=>`<option${x.t===F.t?' selected':''}>${esc(x.t)}</option>`).join('');
 if(HR){$('f-l').innerHTML='<option value="">전체 직급</option>'+LVS.map(l=>`<option${l===F.l?' selected':''}>${esc(l)}</option>`).join('')}
 document.querySelectorAll('[data-fg]').forEach(b=>b.setAttribute('aria-pressed',gOn(b.dataset.fg)));
 const on=F.d||F.t||F.l||F.g!=='상중하';$('fclear').disabled=!on;document.querySelectorAll('.fon').forEach(x=>x.hidden=!on)}
function render(){writeF();const a=agg();rFilter();$('scope').innerHTML=`${D.meta.n}명 중 <b>${a.sel}</b>명`;
 cScore(a);cAxes();cDrv(a);cDiv();cTeam();cRef();cTrend();rKpi(a);rDiv();rOrg();rHx();rEmp();first=false}
$('f-d').onchange=e=>{F.d=e.target.value;F.t='';render()};$('f-t').onchange=e=>{F.t=e.target.value;if(F.t)F.d=TEAMS.find(x=>x.t===F.t).d;render()};
if(HR)$('f-l').onchange=e=>{F.l=e.target.value;render()};
document.querySelectorAll('[data-fg]').forEach(b=>b.onclick=()=>{const g=b.dataset.fg;let s=gOn(g)?F.g.replace(g,''):F.g+g;s=G.filter(x=>s.includes(x)).join('');if(!s)return;F.g=s;render()});
$('fclear').onclick=()=>{F={d:'',t:'',g:'상중하',l:''};render()};addEventListener('hashchange',()=>{F=readF();render()});
if(HR){$('q').oninput=rEmp;$('emp-more').onclick=()=>{EXP=!EXP;rEmp();if(!EXP)$('s-emp').scrollIntoView()}}
// ---- HR 메모 (이 브라우저에만) ----
if(HR){const dlg=$('memo'),ta=$('memo-t');let cur=null;
 const saveM=()=>{try{localStorage.setItem(MEMO_KEY,JSON.stringify(MEMO))}catch(_){alert('이 브라우저에 저장하지 못했습니다.')}};
 document.addEventListener('click',ev=>{const b=ev.target.closest&&ev.target.closest('[data-memo]');if(!b)return;ev.preventDefault();ev.stopPropagation();cur=b.dataset.memo;
  $('memo-h').textContent=b.dataset.lab+' 메모';const m=MEMO[mk(cur)];ta.value=m?m.text:'';$('memo-at').textContent=m?'마지막 저장 '+m.at:'';dlg.showModal();ta.focus()},true);
 $('memo-save').onclick=()=>{const v=ta.value.trim();if(v)MEMO[mk(cur)]={text:v,at:new Date().toLocaleString('ko-KR')};else delete MEMO[mk(cur)];saveM();dlg.close();render();rMemoSet()};
 $('memo-del').onclick=()=>{delete MEMO[mk(cur)];saveM();dlg.close();render();rMemoSet()};dlg.querySelectorAll('[data-close]').forEach(b=>b.onclick=()=>dlg.close());
 window.rMemoSet=()=>{const ks=Object.keys(MEMO),me=ks.filter(k=>k.startsWith(D.meta.asof+'/')).length;$('memo-n').textContent=`이 기준일(${D.meta.asof}) ${me}건 · 지난 기준일 ${ks.length-me}건`};rMemoSet();
 $('memo-out').onclick=()=>{const b=new Blob([JSON.stringify(MEMO,null,2)],{type:'application/json'}),u=URL.createObjectURL(b),l=document.createElement('a');l.href=u;l.download='hr-memo_'+D.meta.asof+'.json';l.click();setTimeout(()=>URL.revokeObjectURL(u),1000)};
 $('memo-in').onclick=()=>$('memo-file').click();
 $('memo-file').onchange=ev=>{const f=ev.target.files[0];if(!f)return;f.text().then(s=>{let j;try{j=JSON.parse(s)}catch(_){alert('JSON 파일이 아닙니다.');return}let n=0;for(const k in j){const v=j[k];if(/^\d{4}-\d{2}-\d{2}\//.test(k)&&v&&typeof v.text==='string'){MEMO[k]={text:v.text.slice(0,2000),at:String(v.at||'')};n++}}saveM();render();rMemoSet();alert(`메모 ${n}건을 가져왔습니다(같은 키는 덮어씀).`)});ev.target.value=''};
 $('memo-clr').onclick=()=>{Object.keys(MEMO).filter(k=>k.startsWith(D.meta.asof+'/')).forEach(k=>delete MEMO[k]);saveM();render();rMemoSet()};
 $('memo-all').onclick=()=>{if(!confirm('이 브라우저의 HR 메모를 모두 지웁니다. 되돌릴 수 없습니다.'))return;MEMO={};saveM();render();rMemoSet()}}
// ---- 설정 · 팝업 · 이동 ----
(()=>{const save=()=>{try{localStorage.setItem('hrdash-set',JSON.stringify(SET))}catch(_){}const m=document.querySelector('.saved');if(m){m.classList.add('on');setTimeout(()=>m.classList.remove('on'),1200)}};
 const paint=()=>{document.body.classList.toggle('big',SET.font==='big');document.body.classList.toggle('nomo',SET.motion==='off');
  document.querySelectorAll('[data-set]').forEach(b=>{const[k,v]=b.dataset.set.split(':');b.setAttribute('aria-pressed',(SET[k]||b.closest('.opt').dataset.def)===v)})};
 document.querySelectorAll('[data-set]').forEach(b=>b.onclick=()=>{const[k,v]=b.dataset.set.split(':');SET[k]=v;save();paint();if(k==='grade'){F.g=v;render()}});paint()})();
$('hxm').querySelectorAll('[data-close]').forEach(b=>b.onclick=()=>$('hxm').close());
const vf=$('vf');if(vf){document.querySelectorAll('[data-open-vf]').forEach(b=>b.onclick=()=>vf.showModal());vf.querySelectorAll('[data-close]').forEach(b=>b.onclick=()=>vf.close())}
const sw=$('sw');if(sw){document.querySelectorAll('[data-open-sw]').forEach(b=>b.onclick=()=>sw.showModal());sw.querySelectorAll('[data-close]').forEach(b=>b.onclick=()=>sw.close());
 const go=$('go');if(go)go.onclick=()=>{$('cmd').hidden=false;$('cp').hidden=false};const cp=$('cp');if(cp)cp.onclick=ev=>{navigator.clipboard&&navigator.clipboard.writeText($('cmd').textContent);ev.currentTarget.lastChild.textContent=' 복사됨'};
 if(D.switch)setTimeout(()=>sw.showModal(),300)}
document.querySelectorAll('[data-print]').forEach(b=>b.onclick=()=>print());document.querySelectorAll('[data-open]').forEach(b=>b.onclick=()=>open(b.dataset.open,'_blank'));
document.querySelectorAll('[data-go]').forEach(b=>b.onclick=()=>{const t=b.dataset.go;if(t==='top')scrollTo({top:0});else $(t)?.scrollIntoView()});
const secs=[...document.querySelectorAll('main section[id]')],navs=document.querySelectorAll('.nav[data-go],.mnav [data-go]');
function hl(){const y=innerHeight*0.3,end=innerHeight+scrollY>=document.documentElement.scrollHeight-4;let cur=secs[0];secs.forEach(s=>{if(s.getBoundingClientRect().top<=y)cur=s});if(end)cur=secs[secs.length-1];if(scrollY<8)cur=secs[0];navs.forEach(n=>n.classList.toggle('on',n.dataset.go===cur.id))}
addEventListener('scroll',hl,{passive:true});addEventListener('resize',hl);
const tip=$('tip');document.addEventListener('pointermove',ev=>{const m=ev.target.closest&&ev.target.closest('[data-tip]');if(!m){tip.style.display='none';return}tip.textContent=m.dataset.tip;tip.style.display='block';tip.style.left=Math.min(ev.clientX+12,innerWidth-tip.offsetWidth-8)+'px';tip.style.top=(ev.clientY+14)+'px'});
render();hl();
"""


def _settings(d):
    m, hr = d['meta'], d['meta']['hr']
    def opt(k, de, items): return f'<span class="opt" data-def="{de}">' + ''.join(f'<button data-set="{k}:{v}">{t}</button>' for v, t in items) + '</span>'
    if hr:
        cmp = ''.join(f'<tr><td>{e(r[0])}{" " + chip("지금", "na") if str(r[0]).strip().startswith(m["method"]) else ""}</td><td class="n">{e(r[1])}</td><td class="n">{e(r[2])}</td><td class="n">{e(r[3])}</td><td class="nw">{e(r[4])}</td></tr>' for r in d['cmp'])
        score = (f'<div class="card wide"><h3>{ic("swap", 16)}점수 방식 (hr-risk A · B · C)</h3><p class="sub">지금 결과는 방식 {e(m["method"])} · {"검증 통과" if m["ok"] else "검증 미통과"}. 바꾸면 hr-risk를 다시 실행해야 합니다(화면에서 바로 바뀌지 않음).</p>'
                 + (f'<table><tr><th>방식</th><th class="n">AUC</th><th class="n">상 퇴사 비율</th><th class="n">하 퇴사 비율</th><th>통과</th></tr>{cmp}</table>' if cmp else '')
                 + f'<div class="ln"><button class="btn" data-open-sw>{ic("swap", 16)}방식 전환 팝업</button></div></div>')
    else:
        score = f'<div class="card wide"><h3>{ic("swap", 16)}점수 방식</h3><p class="sub">지금 결과는 방식 {e(m["method"])} · {"검증 통과" if m["ok"] else "검증 미통과"}. 방식별 비교 · 바꾸기는 HR 담당자용 화면에만 있습니다.</p></div>'
    view = (f'<div class="card"><h3>{ic("filter", 16)}보기</h3>'
            f'<div class="ln"><span class="lab">등급 필터 기본값</span>{opt("grade", "상중하", (("상중하", "전체"), ("상중", "상 · 중"), ("상", "상만")))}</div>'
            f'<div class="ln"><span class="lab">움직임</span>{opt("motion", "on", (("on", "켜기"), ("off", "줄이기")))}</div>'
            f'<div class="ln"><span class="lab">글자 크기</span>{opt("font", "base", (("base", "보통"), ("big", "크게")))}</div>'
            '<p class="sub">이 브라우저에만 저장됩니다(서버 · 파일에 안 남음). <span class="saved">저장됨</span></p></div>')
    priv = (f'<div class="card"><h3>{ic("status", 16)}개인정보 · 공유 범위 {chip("고정", "na")}</h3><p class="sub">규칙이라 화면에서 바꿀 수 없습니다.</p><ul>'
            '<li>사번 · 이름 · 생년월일 · 거주지는 두 화면 모두 없음</li><li>공유용: 직원 행 · 번호 · 메모 없음, 본부 · 팀 요약만</li>'
            f'<li>{m["small"]}명 미만 팀은 등급 인원을 가림 · 필터로 좁힌 범위가 {m["small"]}명 미만이면 분포 그림을 가림(공유용)</li><li>빈칸(설문 미응답 포함)은 근거 점수를 매기지 않고 자료 없음으로 표시 · 평균은 자료가 있는 사람만으로 냄(0점으로 채우지 않음)</li></ul></div>')
    data = (f'<div class="card"><h3>{ic("doc", 16)}데이터</h3><ul><li>기준일 {e(m["asof"])} · 예측 대상 {e(m["target"])}</li><li>결과 파일 {e(m["file"])}</li>'
            f'<li>직원 {m["n"]}명 · {m["teams"]}개 팀</li><li>원본 인사 데이터 {"사용(근거 점수 · 본부 · 팀 단위)" if m["src"] else "없음 — 근거 점수 칸은 안내만"}</li><li>점수는 퇴사 확률이 아니라 HR이 먼저 확인할 순서</li></ul></div>')
    memo = (f'<div class="card wide"><h3>{ic("memo", 16)}HR 메모 {chip("이 PC 브라우저에만 저장됨", "line")}</h3><p class="sub" id="memo-n"></p>'
            f'<div class="ln"><button class="btn" id="memo-out">{ic("out", 16)}메모 내보내기</button><button class="btn" id="memo-in">{ic("share", 16)}메모 가져오기</button><input type="file" id="memo-file" accept=".json,application/json" hidden><button class="btn" id="memo-clr">{ic("trash", 16)}이 기준일 메모 지우기</button><button class="btn" id="memo-all">{ic("trash", 16)}모두 지우기</button></div>'
            '<p class="sub">메모는 파일 · 서버 · 공유용에 들어가지 않습니다. 번호(R-001)는 달마다 새로 매기므로 다른 기준일 메모는 이 화면에 붙지 않습니다.</p></div>') if hr else ''
    return f'<div class="sh"><h2>설정</h2><span class="sub">점수 방식 · 보기 · 개인정보{" · 메모" if hr else ""}</span></div><div class="set">{score}{view}{priv}{data}{memo}</div>'


def _switch(d):
    m, P = d['meta'], d.get('switch')
    if P:
        trs = ''.join(f"<tr><td>{e(k)}</td><td class='n'>{e(v.get('auc'))}</td><td class='n'>{e(v.get('상'))}</td><td class='n'>{e(v.get('하'))}</td><td>{'통과' if v.get('통과') else '미통과'}</td></tr>" for k, v in P.get('비교', {}).items())
        body = (f'<p>지금 방식 {e(P.get("현재"))}은 검증을 통과하지 못했습니다. {e(P.get("제안"))}로 바꾸면 통과합니다.</p>'
                f'<table><tr><th>방식</th><th class="n">AUC</th><th class="n">상 퇴사 비율</th><th class="n">하 퇴사 비율</th><th>통과</th></tr>{trs}</table>'
                f'<p class="sub">바꾸면 등급 인원: {e(" · ".join(f"{k} {v}명" for k, v in P.get("바꾸면", {}).items()))}</p>'
                f'<code id="cmd" hidden>python hr-risk/scripts/hr_risk.py --input &lt;원본 파일&gt; --asof {e(m["asof"])} {e(P.get("명령", ""))}</code>')
        foot = f'<button class="btn" data-close>지금 방식 유지</button><button class="btn" id="cp" hidden>{ic("copy", 16)} 명령 복사</button><button class="btn pri" id="go">{ic("swap", 16)} {e(P.get("제안"))}로 바꾸기</button>'
    else:
        trs = ''.join(f'<tr><td>{e(r[0])}</td><td class="n">{e(r[1])}</td><td class="n">{e(r[2])}</td><td class="n">{e(r[3])}</td><td>{e(r[4])}</td></tr>' for r in d['cmp'])
        body = (f'<p>지금 방식 {e(m["method"])}{"은 검증을 통과해 바꿀 필요가 없습니다." if m["ok"] else "은 검증을 통과하지 못했지만, 통과하는 다른 방식이 없어 제안이 없습니다."}</p>'
                + (f'<table><tr><th>방식</th><th class="n">AUC</th><th class="n">상 퇴사 비율</th><th class="n">하 퇴사 비율</th><th>통과</th></tr>{trs}</table>' if trs else '')
                + '<p class="sub">값은 결과 엑셀 \'검증\' 시트 그대로입니다. 방식을 바꾸려면 hr-risk를 다른 방식으로 다시 실행합니다.</p>')
        foot = '<button class="btn" data-close>닫기</button>'
    return (f'<dialog id="sw" aria-labelledby="swt"><div class="dlg-h"><h3 id="swt">점수 방식 바꾸기</h3><button class="btn icon" data-close aria-label="닫기">{ic("close")}</button></div>'
            f'<div class="dlg-b">{body}</div><div class="dlg-f">{foot}</div></dialog>')


def _num(x):
    try: return float(x)
    except (TypeError, ValueError): return None


def _verify(d):
    """배지 '검증 통과'의 근거 — 결과 엑셀 '검증' 시트 숫자 그대로(다시 계산하지 않음). 공유용은 비율 · 배수만."""
    m = d['meta']; v = m['vf']; hr = v['hr']; rows = v['rows']
    pct = lambda x: '–' if _num(x) is None else f'{_num(x) * 100:.1f}%'
    base = next((_num(rt) / _num(x) for _, _, _, rt, x in rows if _num(rt) is not None and _num(x)), None)
    if m['nolabel'] or not rows:
        body = ('<p class="lead">이번 데이터에는 지난 퇴사 기록(퇴사라벨)이 없어 등급이 실제 퇴사를 잘 가르는지 <b>맞춰 보지 못했습니다(검증 생략)</b>.</p>'
                '<p class="sub">라벨이 있는 지난 파일로 hr-risk를 다시 돌리거나(--train), 90일 뒤 실제 퇴사 여부를 붙여 다시 실행하면 검증됩니다.</p>')
    else:
        top = max([_num(r[3]) or 0 for r in rows] + [2 * base if base else 0]) * 1.1 or 1
        mark = (f'<b style="left:{base / top * 100:.1f}%"></b><b class="x2" style="left:{2 * base / top * 100:.1f}%"></b>' if base else '')
        def judge(g, x):
            x = _num(x)
            if x is None or g == '중': return '<td>–</td><td>–</td>'
            okv = x >= 2 if g == '상' else x <= 1
            return f'<td>{"평균의 2배 이상" if g == "상" else "평균 이하"}</td><td class="{"ok" if okv else "ng"}">{"✓ 통과" if okv else "✗ 미달"}</td>'
        trs = ''.join(
            f'<tr><td>{chip(g)}</td>' + (f'<td class="n">{e(n)}명</td><td class="n">{e(k)}명</td>' if hr else '')
            + f'<td class="nw"><span class="vbar"><i class="g-{ {"상": "hi", "중": "mid", "하": "lo"}[g]}" style="width:{(_num(rt) or 0) / top * 100:.1f}%"></i>{mark}</span><span class="num">{pct(rt)}</span></td>'
            f'<td class="n">{"–" if _num(x) is None else f"{_num(x):.2f}배"}</td>{judge(g, x)}</tr>' for g, n, k, rt, x in rows)
        if hr:
            tn = sum(int(_num(r[1]) or 0) for r in rows); tk = sum(int(_num(r[2]) or 0) for r in rows)
            trs += f'<tr class="tot"><td>전체</td><td class="n">{tn}명</td><td class="n">{tk}명</td><td class="nw"><span class="num">{pct(tk / tn if tn else None)}</span></td><td class="n">1.00배</td><td colspan="2">기준선(평균)</td></tr>'
        else:
            trs += f'<tr class="tot"><td>전체 평균</td><td class="nw"><span class="num">{pct(base)}</span></td><td class="n">1.00배</td><td colspan="2">기준선</td></tr>'
        head = '<tr><th>등급</th>' + ('<th class="n">인원</th><th class="n">실제 퇴사</th>' if hr else '') + '<th>퇴사 비율</th><th class="n">평균 대비</th><th>통과 기준</th><th>판정</th></tr>'
        rel = ('상대' in v['eval']) or ('부서별' in v['ratio'])
        body = (f'<p class="lead"><b>검증 = 지난 퇴사 기록(퇴사라벨)으로 이번 등급을 맞춰 본 결과</b>입니다. \'상\'에서 실제로 더 많이 떠났고 \'하\'에서 덜 떠났으면 등급이 순서를 잘 가른 것입니다. '
                f'이번 달 개인의 퇴사 확률이 아닙니다.</p>'
                f'<div class="vtbl"><table>{head}{trs}</table></div>'
                f'<p class="sub">막대: 퇴사 비율 · 점선 = 전체 평균 {pct(base)} · 점점선 = 평균의 2배 {pct(2 * base if base else None)}. 통과 기준: {e(v["rule"] or "상 ≥ 평균 × 2 · 하 ≤ 평균")}. {e(v["title"])}.</p>'
                + (f'<p class="warnline">이 결과는 {e(v["eval"] or "상대평가")}{" · " + e(v["ratio"]) if "부서별" in v["ratio"] else ""}입니다. 판정은 최종 등급으로 했고, 위 표는 등급 방식 {e(m["method"])}의 점수 등급이라 숫자가 다를 수 있습니다.{" 판정: " + e(m["fail"]) if m["fail"] else ""}</p>' if rel else ''))
    meta = v['meta']
    info = ' · '.join(f'{k} {e(meta[k])}' for k in ('고른 대상', '라벨 출처', '관측 기간', '휴직자') if meta.get(k) not in (None, ''))
    body += f'<h4>함께 확인한 것</h4><ul class="sub">' + (f'<li>{info}</li>' if info else '')
    if v['time']:
        cut = [t for t in v['time'] if _num(t[1]) and not str(t[2]).startswith('안 씀')]
        body += f'<li>미래 정보 제외: 기준일 뒤 행이 있던 시트 {len(cut)}개(' + ', '.join(f'{e(t[0])} {int(_num(t[1]))}행' for t in cut) + ') — 점수 계산에서 뺐습니다. 퇴사라벨은 점수에 쓰지 않고 이 점검에만 씁니다.</li>'
    if hr: body += '<li>방식 A · B · C 비교는 아래 \'설정\'의 점수 방식 표에 있습니다.</li>'
    else: body += '<li>공유용이라 등급별 인원 · 퇴사 수는 넣지 않았습니다.</li>'
    if v['limit']: body += f'<li>한계: {e(v["limit"])}</li>'
    body += '</ul><p class="sub">값은 결과 엑셀 \'검증\' 시트 그대로입니다. 대시보드에서 다시 계산하지 않습니다.</p>'
    return (f'<dialog id="vf" aria-labelledby="vf-h"><div class="dlg-h"><h3 id="vf-h">검증 근거</h3><button class="btn icon" data-close aria-label="닫기">{ic("close")}</button></div>'
            f'<div class="dlg-b">{body}</div><div class="dlg-f"><button class="btn" data-close>닫기</button></div></dialog>')


def _vnum(m):
    """검증 라벨 옆 숫자 3개 — 상 · 하 실제 퇴사 비율(결과 엑셀 '검증' 시트) · 지금 방식 AUC. 다시 계산하지 않는다."""
    if m['nolabel']: return ''
    rt = {r[0]: _num(r[3]) for r in m['vf']['rows']}
    it = [f'{g} 실제 퇴사 <b>{rt[g] * 100:.1f}%</b>' for g in ('상', '하') if rt.get(g) is not None]
    if _num(m.get('auc')) is not None: it.append(f'AUC <b>{_num(m["auc"]):.3f}</b>')
    return f' <span class="vnum">{" · ".join(it)}</span>' if it else ''


def _cref(d):
    """점수 C(통계 모델)의 검증 통과 여부 — 결과 엑셀 '검증' 시트 [방식 비교]의 C 줄 그대로. 줄이 없으면 미통과로 본다(참고 표시)."""
    r = next((r for r in d.get('cmp') or [] if str(r[0]).strip().startswith('C')), None)
    return {'ok': bool(r) and '미통과' not in str(r[4]) and '통과' in str(r[4]), 'auc': r[1] if r else '–'}


def render(d):
    m, hr = d['meta'], d['meta']['hr']
    kind = 'HR 담당자 전용' if hr else '공유용 · 부서 요약'
    cls, lab = ('na', '검증 생략') if m['nolabel'] else (('ok', '검증 통과') if m['ok'] else ('warn', '검증 미통과'))
    st = (f'<button class="st {cls}" data-open-vf aria-haspopup="dialog" title="무엇을 검증했는지 숫자로 보기">{ic("status" if cls == "ok" else "warn", 14)}{lab}<span class="vfm">근거 보기</span></button>'
          + _vnum(m) + (f' <span class="sub">{e(m["fail"])}</span>' if m['fail'] else ''))
    m['smallt'] = SMALL_TEAM; m['cref'] = _cref(d)
    # 결론 먼저, 근거 나중 — 인원 요약 → 먼저 확인할 직원 → 그림 → 본부 → 조직 → 근거 점수 → 설정(메뉴도 같은 순서)
    tabs = [('s-kpi', 'people', '인원', '인원')] + ([('s-emp', 'list', '먼저 확인할 직원', '직원')] if hr else []) + [
        ('s-dash', 'grid', '대시보드', '그림'), ('s-div', 'chart', '본부', '본부'), ('s-org', 'org', '조직', '조직'), ('s-why', 'hepta', '근거 점수', '근거 점수')]
    nav = ''.join(f'<button class="nav" data-go="{i}">{ic(n)}{t}</button>' for i, n, t, _ in tabs)
    acts = ''
    if hr:
        if m['report']: acts += f'<button class="btn" data-open="{e(m["report"])}">{ic("doc", 16)}보고서 열기</button>'
        acts += f'<button class="btn" data-open="dashboard_share.html">{ic("share", 16)}공유용 열기</button>'
    acts += f'<button class="btn" data-print>{ic("print", 16)}인쇄</button>'
    if hr: acts += f'<button class="btn" data-open-sw>{ic("swap", 16)}방식 전환 팝업</button>'
    flt = (f'<div class="flt" role="group" aria-label="전사 공통 필터">{ic("filter", 16)}'
           '<label>본부 <select id="f-d" aria-label="본부"></select></label><label>팀 <select id="f-t" aria-label="팀"></select></label>'
           + ('<label>직급 <select id="f-l" aria-label="직급"></select></label>' if hr else '')
           + '<span class="segs" role="group" aria-label="등급">' + ''.join(f'<button class="seg" data-fg="{g}" aria-pressed="true">{g}</button>' for g in '상중하') + '</span>'
           + f'<button class="btn" id="fclear">{ic("close", 16)}모두 해제</button><span class="scope" id="scope"></span></div>')
    fon = f'<span class="fon" hidden>{chip("필터 적용", "line")}</span>'
    sec = lambda i, title, sub, inner: f'<section id="{i}"><div class="sh"><h2>{title} {fon}</h2><span class="sub">{sub}</span></div>{inner}</section>'
    body = (f'<div class="wrap"><aside><div class="brand"><b>{TITLE}</b><span class="sub">{kind} · 기준일 {e(m["asof"])}</span></div>{nav}<div class="acts">{acts}</div>'
            f'<button class="nav nav-set" data-go="s-set">{ic("gear")}설정</button></aside><main>'
            f'<div class="mtop"><b>{TITLE} <span class="sub">{"HR용" if hr else "공유용"}</span></b><span style="display:flex;gap:6px;align-items:center">{st.split(" <span class=")[0]}<button class="btn icon" data-go="s-set" aria-label="설정">{ic("gear")}</button></span></div>'
            f'<div class="top"><div><h1>{TITLE} {chip("HR 전용" if hr else "공유용", "na")}</h1><span class="sub">기준일 {e(m["asof"])} · 예측 대상 {e(m["target"])} · 등급 방식 {e(m["method"])}</span></div><div class="hstat">{st}</div></div>'
            + flt
            + sec('s-kpi', '등급 인원', '고른 범위의 상 · 중 · 하', '<div class="kpi" id="kpi"></div>'))
    if hr:
        cr = m['cref']
        cnote = (f' 점수 C는 통계 모델(방식 C)의 값(0~100%)입니다. 검증을 통과하지 못해(AUC {e(cr["auc"])}) 회색 참고로만 두고, 퇴사 확률로 읽지 않습니다.' if not cr['ok']
                 else ' 점수 C는 통계 모델(방식 C)의 값(0~100%)이며 참고용입니다.')
        body += sec('s-emp', '먼저 확인할 직원', f'HR 담당자 전용 · 공유 금지 · 점수 {e(m["method"] or "A")} 높은 순 · <b id="shown" class="num"></b>명 중 <b id="vis" class="num"></b>명 표시',
                    f'<div class="tools"><label class="search">{ic("search", 16)}<input id="q" placeholder="팀 · 근거 찾기" aria-label="팀 또는 근거로 찾기"></label></div>'
                    '<div class="tbl all"><table id="empt"></table></div><div class="ecards" id="empc"></div>'
                    f'<button class="btn more" id="emp-more" aria-controls="empt" hidden></button>'
                    f'<p class="sub">확인 순서는 지금 등급 방식의 점수({e(m["method"] or "A")})로만 정합니다. 처음에는 위 {TOP_N}명만 보이고, 나머지는 [펼치기]로 엽니다.{cnote} 번호는 이번 달 실행에서 매긴 번호입니다. 사번 · 이름은 이 파일에 없습니다. 등급 거르기는 위 공통 필터를 씁니다.</p>')
    body += (sec('s-dash', '대시보드', '막대에 마우스를 올리면 값', '<div class="dash">' + ''.join(f'<div class="dcard" id="{i}"></div>' for i in ('c-score', 'c-axes', 'c-drv', 'c-div', 'c-team', 'c-ref', 'c-trend')) + '</div>')
             + sec('s-div', '본부별 등급 인원', f'{chip("상")} {chip("중")} {chip("하")}', '<div id="divbars"></div>')
             + sec('s-org', '조직', '<span id="orgn"></span>' + f' · 소규모 = {SMALL_TEAM}명 미만 팀(1명이 상 비율을 10%p 넘게 움직임 · 조직 등급은 hr-risk 값 그대로)' + (f' · {m["small"]}명 미만 팀은 인원 가림' if not hr else ''), '<div class="tbl"><table id="orgt"></table></div><div class="ocards" id="orgc"></div>')
             + sec('s-why', '근거 점수', '기준 7개 × 0~5점(합 35점) · 골라서 겹쳐 보기 최대 6개 ' + chip('검토용', 'line'), '<div class="hxw" id="hxw"></div>'))
    body += (f'<section id="s-set">{_settings(d)}</section>'
             f'<section class="rules"><p>※ {e(SCORE_NOTE)}</p><p>{e(RETAIN_NOTE)}</p><p>{e(USE_NOTE)}</p></section></main></div>'
             f'<button class="btn icon totop" data-go="top" aria-label="맨 위로">{ic("up")}</button>'
             f'<nav class="mnav" style="--n:{len(tabs)}">' + ''.join(f'<button data-go="{i}">{ic(n, 20)}{t}</button>' for i, n, _, t in tabs) + '</nav><div id="tip" role="tooltip"></div>'
             + f'<template id="ic-memo">{ic("memo", 14)}</template><template id="ic-down">{ic("down", 16)}</template><template id="ic-up">{ic("up", 16)}</template><template id="ic-zoom">{ic("zoom", 14)}</template>'
             + f'{_verify(d)}<dialog id="hxm" aria-labelledby="hxm-h"><div class="dlg-h"><h3 id="hxm-h">근거 점수</h3><button class="btn icon" data-close aria-label="닫기">{ic("close")}</button></div><div class="dlg-b" id="hxm-b"></div></dialog>')
    if hr:
        body += _switch(d)
        body += (f'<dialog id="memo" aria-labelledby="memo-h"><div class="dlg-h"><h3 id="memo-h">메모</h3><button class="btn icon" data-close aria-label="닫기">{ic("close")}</button></div>'
                 '<div class="dlg-b"><textarea id="memo-t" aria-label="메모 내용" maxlength="2000"></textarea>'
                 f'<p class="sub">{chip("이 PC 브라우저에만 저장됨", "line")} <span id="memo-at"></span></p><p class="warnline">메모에 이름 · 사번 · 건강 · 가족 같은 민감 정보를 쓰지 마세요.</p></div>'
                 f'<div class="dlg-f"><button class="btn" id="memo-del">{ic("trash", 16)}지우기</button><button class="btn" data-close>닫기</button><button class="btn pri" id="memo-save">{ic("save", 16)}저장</button></div></dialog>')
    js = JS if hr else _strip_memo(JS)
    data = json.dumps(d, ensure_ascii=False).replace('</', '<\\/')
    title = f'{TITLE} — {"HR 담당자용" if hr else "공유용"} · {m["asof"]}'
    return (f'<!DOCTYPE html><html lang="ko"><head><meta charset="utf-8"><meta name="viewport" content="width=device-width,initial-scale=1"><title>{e(title)}</title>'
            f'<style>{CSS}</style></head><body>{body}<script type="application/json" id="data">{data}</script><script>{js}</script></body></html>')


def _strip_memo(js):
    """공유용에는 메모 코드를 아예 넣지 않는다(DASHBOARD_PLAN.md 6장)."""
    a = js.index('// ---- HR 메모'); b = js.index('// ---- 설정 · 팝업')
    js = js[:a] + js[b:]
    a = js.index("const MEMO_KEY="); b = js.index('function rOrg()')
    return js[:a] + "const mbtn=()=>'';" + js[b:]
