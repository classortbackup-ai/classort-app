// ================= utils =================
const $=(s,r=document)=>r.querySelector(s),$$=(s,r=document)=>[...r.querySelectorAll(s)];
const FD='۰۱۲۳۴۵۶۷۸۹';const fa=x=>String(x??'').replace(/\d/g,d=>FD[d]);
const toEn=x=>String(x??'').replace(/[۰-۹]/g,d=>FD.indexOf(d)).replace(/[٠-٩]/g,d=>'٠١٢٣٤٥٦٧٨٩'.indexOf(d));
const num=x=>{const n=parseFloat(toEn(x));return isNaN(n)?0:n};
const uid=()=>Math.random().toString(36).slice(2,9);
const esc=s=>String(s??'').replace(/[&<>"]/g,c=>({'&':'&amp;','<':'&lt;','>':'&gt;','"':'&quot;'}[c]));
const DN=['شنبه','یکشنبه','دوشنبه','سه‌شنبه','چهارشنبه','پنج‌شنبه','جمعه'];
const RELAX={sgap:'پرت دانشجو',pgap:'پرت زمانی استاد',pdays:'سقف روز استاد',sdays:'سقف روز دانشجو'};
const TONES=['var(--t0)','var(--t1)','var(--t2)','var(--t3)'];
const KEY='gaah-state-v1';
const pad=n=>String(n).padStart(2,'0');
const tmin=t=>{const [h,m]=toEn(t).split(':').map(Number);return (h||0)*60+(m||0)};
const tstr=m=>pad(Math.floor(m/60))+':'+pad(m%60);
function ask(msg,ok='تأیید'){return new Promise(res=>{modal(`<div class="mh"><h3 style="font-size:17px">${esc(msg)}</h3></div><div class="row" style="justify-content:flex-end"><button class="btn ghost" id="ask-n">انصراف</button><button class="btn pri ${/پاک|حذف/.test(ok)?'tone-danger':/جایگزین/.test(ok)?'tone-warn':''}" id="ask-y">${ok}</button></div>`,'440px');
  $('#ask-y').onclick=()=>{closeModal(true);res(true)};$('#ask-n').onclick=()=>{closeModal(true);res(false)}})}
const later=(msg,fn,ok)=>{ask(msg,ok).then(y=>{if(y){fn();save();render()}});return false};
function writeX(wb,name){const buf=XLSX.write(wb,{type:'array',bookType:'xlsx'});download(name,new Blob([buf],{type:'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet'}))}
function toast(m){const t=$('#toast');t.textContent=m;t.classList.add('on');clearTimeout(toast._);toast._=setTimeout(()=>t.classList.remove('on'),2800)}
let dlCap;async function download(name,blob){
  if(window.claude&&window.claude.use){if(dlCap===undefined){try{dlCap=await window.claude.use('downloads')}catch(e){dlCap=null}}
    if(dlCap){try{await dlCap.save({filename:name,data:blob})}catch(e){if(e&&e.code!=='declined')toast('ذخیره‌ی فایل در این نما ممکن نشد؛ نسخه‌ی فایل HTML را باز کنید.')}return}}
  const a=document.createElement('a');a.href=URL.createObjectURL(blob);a.download=name;document.body.appendChild(a);a.click();setTimeout(()=>{URL.revokeObjectURL(a.href);a.remove()},500)}


// a session's clock time; a class that runs across the break is written in two pieces ("10:30 تا 12:10، 12:40 تا 13:30")
function tspan(s,h){const sl=slots(),c=cellsLoose(s,h);if(!c.length)return'';const R=[];let a=c[0],p=c[0];
  for(let i=1;i<=c.length;i++){const q=c[i];if(q===p+1){p=q;continue}R.push(fa(sl[a].start)+' تا '+fa(sl[p].end));a=q;p=q}return R.join('، ')}
// units → hours per week: theory n units = n H, practical n units = 2n H
const unitHrs=co=>num(co.uT)+2*num(co.uP);
const fixH=co=>{const T0=unitHrs(co);if(!(T0>0))return true;const ses=Math.max(1,num(co.ses)||1);if(T0%ses===0){co.h=T0/ses;return true}return Math.max(1,num(co.ses)||1)*num(co.h)===T0};
const unitTxt=co=>[num(co.uT)?fa(num(co.uT))+' نظری':'',num(co.uP)?fa(num(co.uP))+' عملی':''].filter(Boolean);


// ================= state =================
const RULES={sgap:'پرت دانشجو',pgap:'پرت زمانی استاد',pdays:'سقف روز استاد',sdays:'سقف روز دانشجو',ppat:'ترجیح الگوی دسترسی استاد',pdiv:'کم‌تنوعی درس استاد',pmust:'کد بیشتر برای استاد اجباری'};
// ---- alternative availability patterns (exactly one per teacher is used) ----
const hasPats=p=>!!(p&&Array.isArray(p.pats)&&p.pats.length);
// cells where the teacher is unavailable in every pattern (or the plain grid when no patterns)
const naAll=p=>{if(!hasPats(p))return p.na||[];const L=p.pats.map(pt=>new Set(pt.na||[]));return[...L[0]].filter(k=>L.every(z=>z.has(k)))};
// which pattern a schedule uses: fewest violations, then best priority
function patChoice(V){const out={};const hp=S.profs.filter(hasPats);if(!hp.length||!V)return out;const A=V.assign||{},occ={};
  sessions().forEach(x=>{const a=A[x.sid];if(!a||a.d==null)return;const pid=pidOf(x,V);if(!pid)return;const o=occ[pid]??=[];cellsLoose(a.s,x.h).forEach(c=>o.push(a.d+'-'+c))});
  hp.forEach(p=>{const o=occ[p.id]||[];let bi=0,bv=[1e9,1e9];p.pats.forEach((pt,i)=>{const na=new Set(pt.na||[]);const v=[o.filter(k=>na.has(k)).length,num(pt.pri)||1];if(v[0]<bv[0]||v[0]===bv[0]&&v[1]<bv[1]){bv=v;bi=i}});out[p.id]=bi});return out}
const effNA=(p,V,PC)=>{if(!hasPats(p))return p.na||[];const i=(PC||patChoice(V))[p.id];return(p.pats[i??0]||p.pats[0]).na||[]};
const patLbl=(p,i)=>`الگوی ${fa(i+1)}${(num(p.pats[i].pri)||1)>1?` (اولویت ${fa(num(p.pats[i].pri)||1)})`:''}`;
const placeMin=()=>Math.max(1,num((S.settings.defs||{}).placeMin)||20);
const totMin=()=>Math.max(5,num((S.settings.defs||{}).totalMin)||60);
const MAXMS=()=>Math.max(1,num(S.settings.maxMin)||10)*60*1000;
const cname=n=>String(n||'').trim();
// the faculty's fixed timetable grid (50-minute periods, 12:10–12:40 break)
const FIXED_SLOTS=[['08:00','08:50'],['08:50','09:40'],['09:40','10:30'],['10:30','11:20'],['11:20','12:10'],['12:10','12:40',1],['12:40','13:30'],['13:30','14:20'],['14:20','15:10'],['15:10','16:00'],['16:00','16:50'],['16:50','17:40']];
function defSlots(){return FIXED_SLOTS.map(([start,end,b])=>({start,end,brk:!!b}))}
function defTerm(){let y=1405,m=9;try{const p=new Intl.DateTimeFormat('en-u-ca-persian-nu-latn',{year:'numeric',month:'numeric'}).formatToParts(new Date());y=+p.find(x=>x.type==='year').value;m=+p.find(x=>x.type==='month').value}catch(e){}
  const yy=(a)=>String(a)+'–'+String(a+1);
  if(m>=7&&m<=10)return{fac:'دانشکده‌ی معماری',sem:'اول',year:yy(y),start:''};
  if(m>=11)return{fac:'دانشکده‌ی معماری',sem:'دوم',year:yy(y),start:''};
  if(m<=3)return{fac:'دانشکده‌ی معماری',sem:'دوم',year:yy(y-1),start:''};
  return{fac:'دانشکده‌ی معماری',sem:'تابستان',year:yy(y-1),start:''}}
const term=()=>Object.assign(defTerm(),S.settings.term||{});
function termLine(withStart){const t=term();const p=[];if(t.fac)p.push(t.fac);p.push('نیمسال '+t.sem+(t.year?' '+fa(t.year):''));if(withStart&&t.start)p.push('شروع کلاس‌ها: '+fa(t.start));return p.join('، ')}
function defState(){return{v:5,settings:{days:[0,1,2,3,4],slots:defSlots(),roomTypes:['نظری','آتلیه','کارگاه','سایت'],faculties:[],fallback:{'نظری':['آتلیه']},relax:['pdiv','pdays','pgap','sgap','sdays','ppat'],hard:[],maxMin:10,defs:{pDays:0,pH:0,gSize:50},term:defTerm()},
  rooms:[],profs:[],cohorts:[],locks:[],versions:[],active:null}}
function parseOldName(n){n=String(n).trim();let j=1,b=0,old=false;const mj=n.match(/\s*\(\s*جلسه\s*([0-9۰-۹]+)\s*\)\s*$/);if(mj){j=num(mj[1]);n=n.slice(0,mj.index).trim();old=true}
  const mb=n.match(/\s*[-–]\s*بخش\s*([0-9۰-۹]+)\s*$/);if(mb){b=num(mb[1]);n=n.slice(0,mb.index).trim();old=true}return{base:n.trim(),b,j,old}}
// merge rows like «درس - بخش ۲ (جلسه ۱)» into one course; theory = 1 professor per group, practical = 2
function mergeCourses(o){const report=[];
  (o.cohorts||[]).forEach(c=>{const maxSz=Math.max(0,...c.groups.map(g=>num(g.size)));const out=[],by={};
    c.courses.forEach(co=>{const pr=parseOldName(co.name);const base=pr.base;let m=by[base];
      const practical=pr.b>0||co.kind==='عملی'||(num(co.cap)>0&&num(co.cap)<maxSz)||num(co.par)>1;
      if(!m){m=by[base]={...co,id:co.id,name:base,kind:practical?'عملی':(co.kind||'نظری'),ses:Math.max(1,num(co.ses)||1,pr.j),h:num(co.h)||1,type:co.type,gap:co.gap||'diff',rows:1};out.push(m)}else if(!m.code&&co.code)m.code=co.code;
      else{m.rows++;if(!pr.old&&co.name.trim()===base)m.id=co.id;m.ses=Math.max(m.ses,pr.old?pr.j:Math.max(1,num(co.ses)||1));if(practical)m.kind='عملی'}});
    out.forEach(m=>{if(m.rows>1)report.push(`${c.name}: «${m.name}» از ${fa(m.rows)} ردیف ادغام شد`);delete m.rows});
    c.courses=out});
  (o.profs||[]).forEach(p=>{const by={};(p.teach||[]).forEach(t=>{const pr=parseOldName(t.name);const e=by[pr.base]||(by[pr.base]={name:pr.base,pri:9,base:null,parts:{},inf:false});
      e.pri=Math.min(e.pri,num(t.pri)||1);const mx=num(t.max);if(!mx)e.inf=true;
      if(pr.old){const k=pr.b||1;e.parts[k]=Math.max(e.parts[k]||0,mx)}else e.base=Math.max(e.base||0,mx)});
    p.teach=Object.values(by).map(e=>{const sum=Object.values(e.parts).reduce((a,b)=>a+b,0);return{name:e.name,pri:Math.min(5,e.pri),max:e.inf?0:Math.max(sum,e.base||0)}})});
  return report}
// v1–v3: professors stored per course section; v4: «what each professor can teach»; v5: practical/theory instead of capacity, old rows merged
function migrate(o){if(o&&o.settings&&Array.isArray(o.settings.days))o.settings.days=o.settings.days.filter(x=>x!==6);const v=o.v||1;o=Object.assign(defState(),o);o.settings=Object.assign(defState().settings,o.settings);delete o.settings.secs;if(!Array.isArray(o.settings.faculties))o.settings.faculties=[];{const tf=String((o.settings.term||{}).fac||'').trim();if(!o.settings.faculties.length&&tf)o.settings.faculties=[tf]}(o.rooms||[]).forEach(r=>{if(r.fac==null)r.fac=''});(o.cohorts||[]).forEach(c=>{if(c.fac==null)c.fac='';if(c.lvl==null)c.lvl=guessLvl(c.name)});
  (o.profs||[]).forEach(p=>{if(p.maxH==null)p.maxH=0;if(!Array.isArray(p.teach))p.teach=[]});
  if(v<4){const cnt={};
    (o.cohorts||[]).forEach(c=>c.courses.forEach(co=>{
      let list=co.profs;if(!Array.isArray(list))list=c.groups.map(g=>(co.prof||{})[g.id]||'');
      list.filter(Boolean).forEach(pid=>{const k=pid+'|'+co.name.trim();cnt[k]=(cnt[k]||0)+1});
      delete co.profs;delete co.prof;if(!co.ses)co.ses=1;if(!co.gap)co.gap='diff'}));
    for(const[k,n]of Object.entries(cnt)){const[pid,name]=k.split('|');const p=o.profs.find(x=>x.id===pid);if(p&&!p.teach.some(t=>t.name===name))p.teach.push({name,pri:1,max:n})}}
  if(v<5){o.migrateReport=mergeCourses(o);(o.cohorts||[]).forEach(c=>c.courses.forEach(co=>{delete co.cap;delete co.par}));o.versions=[];o.active=null;o.locks=[]}
  (o.cohorts||[]).forEach(c=>c.courses.forEach(co=>{co.name=cname(co.name);if(co.kind!=='عملی')co.kind='نظری'}));
  const st=o.settings;if(!st.relax.includes('sgap'))st.relax.push('sgap');if(!st.relax.includes('ppat'))st.relax.push('ppat');if(!st.relax.includes('pdiv'))st.relax.unshift('pdiv');if(!st.relax.includes('pmust'))st.relax.push('pmust');
  // ladder engine (Nov 2026): default order — student day cap, student gaps, professor gaps, professor days
  if(!st.ladder1){st.relax=['pdiv','pdays','pgap','sgap','sdays','ppat','pmust'];st.hard=[];st.ladder1=1}if(!Array.isArray(st.hard))st.hard=['sgap'];
  if(!st.maxMin)st.maxMin=10;if(st.virtRooms===undefined)st.virtRooms=true;if(!st.defs)st.defs={pDays:0,pH:0,gSize:50};
  o.v=5;return o}
let S=defState();
try{const raw=localStorage.getItem(KEY);if(raw){const o=JSON.parse(raw);if(o&&o.settings)S=migrate(o)}}catch(e){}
// a file built with ready data (window.GAAH_SEED): load it on first open, or ask before replacing existing data
let seedPending=false;try{const SD=window.GAAH_SEED;if(SD&&localStorage.getItem('gaah-seed')!==SD.id){if(!localStorage.getItem(KEY)){S=migrate(JSON.parse(JSON.stringify(SD.state)));localStorage.setItem('gaah-seed',SD.id);localStorage.setItem(KEY,JSON.stringify(S))}else seedPending=true}}catch(e){}
async function offerSeed(){if(!seedPending)return;seedPending=false;const SD=window.GAAH_SEED;
  const yes=await ask(`این فایل «${SD.title}» را آماده همراه دارد. جایگزین داده‌های فعلی شود؟`,'جایگزین کن');localStorage.setItem('gaah-seed',SD.id);
  if(yes){S=migrate(JSON.parse(JSON.stringify(SD.state)));save();render()}}
function save(){try{localStorage.setItem(KEY,JSON.stringify(S))}catch(e){}navCounts()}

const days=()=>[...S.settings.days].sort((a,b)=>a-b);
const slots=()=>S.settings.slots;
const brks=()=>slots().map(x=>!!x.brk);
const slotLbl=i=>slots()[i]?fa(slots()[i].start):'?';
// «کلاس کمبود»: virtual rooms used when no real room is free (ids like v:نظری:3) — reported as a shortage
const vRoom=id=>{const[,t,k]=String(id).split(':');return{id,name:'کمبود — '+t+' '+fa(k),type:t,cap:9999,na:[],virt:true}};
const roomById=id=>S.rooms.find(r=>r.id===id)||(typeof id==='string'&&id.startsWith('v:')?vRoom(id):undefined);
const profById=id=>S.profs.find(p=>p.id===id);
const activeV=()=>S.versions.find(v=>v.id===S.active)||null;
const facList=()=>(S.settings.faculties||[]);
const facShort=n=>String(n||'').replace(/^دانشکده(ی|‌ی| ی)?\s+/,'').trim();
const facTag=r=>facList().length>1&&r&&r.fac?' · '+facShort(r.fac):'';
const facOpts=v=>`<option value="" ${v?'':'selected'}>—</option>`+facList().map(f=>`<option value="${esc(f)}" title="${esc(f)}" ${f===v?'selected':''}>${esc(facShort(f)||f)}</option>`).join('')+(v&&!facList().includes(v)?`<option value="${esc(v)}" selected>${esc(facShort(v)||v)}</option>`:'');
let roomFac='all',cohFac='all',cohLvl='all',cohSort=false;
const LVLS=['کارشناسی','کارشناسی ارشد','دکترا'];
const guessLvl=n=>{n=String(n||'');return/دکتر|phd/i.test(n)?'دکترا':/ارشد|ارشد/i.test(n)?'کارشناسی ارشد':/کارشناس|کاردان/i.test(n)?'کارشناسی':''};
const lvlBar=()=>{const n=v=>S.cohorts.filter(c=>v==='all'?true:(c.lvl||'')===v).length;const L=LVLS.filter(v=>n(v));if(!L.length&&!S.cohorts.length)return'';
  return`<div class="chips facbar">${[['all','همه'],...L.map(v=>[v,v]),...(n('')?[['','بدون مقطع']]:[])].map(([v,t])=>`<span class="chip ${cohLvl===v?'on':''}" data-act="clvl" data-f="${esc(v)}">${esc(t)} <b>${fa(n(v))}</b></span>`).join('')}</div>`};
const facBar=(cur,act,items)=>{const L=facList();if(!L.length)return'';const n=f=>items.filter(x=>f==='all'?true:f===''?!x.fac:x.fac===f).length;
  return`<div class="chips facbar">${[['all','همه'],...L.map(f=>[f,f]),['','بدون دانشکده']].map(([f,t])=>`<span class="chip ${cur===f?'on':''}" data-act="${act}" data-f="${esc(f)}">${esc(t)} <b>${fa(n(f))}</b></span>`).join('')}</div>`};
const facHit=(cur,x)=>cur==='all'||(cur===''?!x.fac:x.fac===cur);
const rName=r=>!r?'بدون کلاس':(/^[0-9۰-۹]/.test(String(r.name).trim())?'کلاس '+r.name:r.name)+facTag(r);
const allowed=t=>[t,...((S.settings.fallback||{})[t]||[])];
function cellsOf(s,h,brk=brks()){if(s<0||brk[s])return null;const a=[];for(let i=s;i<brk.length&&a.length<h;i++)if(!brk[i])a.push(i);return a.length===h?a:null}
function cellsLoose(s,h){const brk=brks();const a=[];for(let i=s;i<brk.length&&a.length<h;i++)if(!brk[i])a.push(i);return a}
const allCourseNames=()=>[...new Set(S.cohorts.flatMap(c=>c.courses.map(co=>cname(co.name))).filter(Boolean))];
// eligible professors for a course name: [{p, t:{name,pri,max}}], best priority first
const eligOf=name=>S.profs.flatMap(p=>(p.teach||[]).filter(t=>cname(t.name)===cname(name)).map(t=>({p,t}))).sort((a,b)=>(a.t.pri||1)-(b.t.pri||1));
const needOf=(co,g)=>co.kind==='عملی'&&co.split!==false?2:1;
const kindLbl=co=>co.kind==='عملی'?(co.split!==false?'عملی — ۲ استاد':'عملی — ۱ استاد'):'نظری — ۱ استاد';

// sessions: cohort × course × group × section (theory 1, practical 2) × weekly session j
function sessions(){const out=[];
  S.cohorts.forEach((c,ci)=>c.courses.forEach(co=>{const nJ=Math.max(1,num(co.ses)||1),h=Math.max(1,num(co.h)||1);
    c.groups.forEach(g=>{const need=needOf(co,g);for(let kl=0;kl<need;kl++)for(let j=0;j<nJ;j++)
      out.push({sid:`${c.id}:${co.id}:${g.id}:${kl}:${j}`,sec:`${c.id}:${co.id}:${g.id}:${kl}`,ck:`${c.id}:${co.id}:${j}`,grp:`${c.id}:${co.id}:${g.id}:${j}`,
        c,co,g,ci,kl,need,j,nJ,h,type:co.type,size:Math.ceil(num(g.size)/need)})})}));return out}
const c0g=x=>x.c.groups[0];
const sesMap=()=>Object.fromEntries(sessions().map(x=>[x.sid,x]));
const pidOf=(x,V)=>(V&&V.profMap&&V.profMap[x.sec])||'';
const pName=(x,V)=>profById(pidOf(x,V))?.name||'بدون استاد';
const title=(x,V)=>`${x.co.name}${x.need>1?' - '+pName(x,V):''}${x.nJ>1?' - جلسه '+fa(x.j+1):''}`;
const gKey=x=>x.c.id+':'+x.g.id;
const gLabel=x=>`${x.c.name} گروه ${x.g.name}`;
// a time lock may name the class (kl) of a two-class practical course; without kl it applies to every class of that session
let BP_SK=new Set();const skipK=k=>BP_SK.has(k);
const anyS=l=>l.s===''||l.s==='*';
// can a session of h slots start somewhere on day d without touching unavailable cells?
const dayFree=(na,d,h)=>{const N=new Set(na);return slots().some((s,i)=>!s.brk&&cellsLoose(i,h).length>=Math.min(h,1)&&cellsLoose(i,h).every(c=>!N.has(d+'-'+c)))};
const timeLockOf=x=>S.locks.find((l,li)=>l.kind==='time'&&!skipK('tl:'+li)&&l.cid===x.c.id&&l.coid===x.co.id&&l.gid===x.g.id&&num(l.j)===x.j&&(l.kl==null||l.kl===''||num(l.kl)===x.kl));
// teacher fixed by a time lock for a whole section (a lock without a half applies its teacher to the first half)
const lockPidOf=x=>{const L=S.locks.find((l,li)=>l.kind==='time'&&l.pid&&!skipK('tl:'+li)&&!skipK('tlp:'+li)&&!skipK('patl:'+l.pid)&&l.cid===x.c.id&&l.coid===x.co.id&&l.gid===x.g.id&&((l.kl==null||l.kl==='')?x.kl===0:num(l.kl)===x.kl));return L?L.pid:''};
// teacher locks: «this teacher gives this course only at these day/time starts» → {pid:{keys:Set('d-s'), rows}}
const profLocksOf=(cid,coid)=>{const o={};S.locks.filter(l=>l.kind==='prof'&&l.cid===cid&&l.coid===coid&&l.pid&&!skipK('pl:'+cid+':'+coid+':'+l.pid)).forEach(l=>{(o[l.pid]??={keys:new Set(),rows:[]}).keys.add(num(l.d)+'-'+(anyS(l)?'*':num(l.s)));o[l.pid].rows.push(l)});return o};
const plHas=(o,d,s)=>o.keys.has(d+'-'+s)||o.keys.has(d+'-*');
const lockTimeLbl=l=>DN[num(l.d)]+' '+(anyS(l)?'(هر ساعت)':slotLbl(num(l.s)));

// ================= problem build + diagnosis =================
function buildProblem(SK){BP_SK=SK||new Set();try{return buildProblem0()}finally{BP_SK=new Set()}}
function buildProblem0(){
  const ds=days(),D=ds.length,Sn=slots().length,brk=brks(),N=D*Sn;
  const pIdx={},rIdx={};S.profs.forEach((p,i)=>pIdx[p.id]=i);S.rooms.forEach((r,i)=>rIdx[r.id]=i);
  const rNA=S.rooms.map(r=>new Set(r.na||[]));
  const VR={},vIds=[],vIdx=[];if(S.settings.virtRooms!==false){const cnt={};sessions().forEach(x=>{cnt[x.type]=(cnt[x.type]||0)+1});let i0=S.rooms.length;for(const[t,n]of Object.entries(cnt)){VR[t]=[];for(let k=1;k<=Math.min(n,40);k++){const id='v:'+t+':'+k;rIdx[id]=i0;rNA.push(new Set());VR[t].push(i0);vIds.push(id);vIdx.push(i0);i0++}}}
  const groups=[],gIdx={},ckIdx={},secs=[],secIdx={},keys=[],keyIdx={},bunMap={},issues=[],sess=[];
  S.cohorts.forEach(c=>c.groups.forEach(g=>{gIdx[c.id+':'+g.id]=groups.length;groups.push({max:num(c.maxDays)})}));
  const NP=S.profs.length,nameList=allCourseNames();nameList.forEach((n,i)=>keyIdx[n]=i);
  const maxCap=new Int32Array(Math.max(1,nameList.length*Math.max(1,NP)));
  S.profs.forEach((p,pi)=>(p.teach||[]).forEach(t=>{const mk=keyIdx[cname(t.name)];if(mk!=null)maxCap[mk*NP+pi]=num(t.max)||0}));
  const profsP=S.profs.map(p=>{const cellsOf=na0=>{const na=new Set(na0||[]);const m=[];let av=0;ds.forEach((d,di)=>{for(let s=0;s<Sn;s++){if(na.has(d+'-'+s))m.push(di*Sn+s);else if(!brk[s])av++}});return[m,av]};
    let[m,av]=cellsOf(naAll(p)),pats=null;if(hasPats(p)){const cs=p.pats.map(pt=>cellsOf(pt.na));pats=p.pats.map((pt,i)=>({na:cs[i][0],pri:Math.max(1,num(pt.pri)||1)}));av=Math.max(...cs.map(c=>c[1]))}const tn=new Set((p.teach||[]).map(t=>cname(t.name)));const lim=(p.lims||[]).map(l=>[num(l.max),[...new Set((l.names||[]).map(cname).filter(n=>tn.has(n)&&keyIdx[n]!=null).map(n=>keyIdx[n]))]]).filter(l=>l[1].length>l[0]);
    return{max:num(p.maxDays),maxH:num(p.maxH),na:m,avail:av,lim,pats,maxK:skipK('mk:'+p.id)?0:num(p.maxK),must:!!p.must&&!skipK('mn:'+p.id),minK:p.must&&!skipK('mn:'+p.id)?num(p.minK):0}});
  const cLoad=S.cohorts.map(()=>0),need=new Map(),seenC=new Set(),nsSeen=new Set();
  for(const x of sessions()){
    const ckey=x.c.id+':'+x.co.id,lbl=`«${x.co.name}» ${x.c.name}`,mk=keyIdx[cname(x.co.name)];
    if(!(x.ck in ckIdx))ckIdx[x.ck]=Object.keys(ckIdx).length;
    if(!(x.sec in secIdx)){let el=eligOf(x.co.name).map(e=>[pIdx[e.p.id],num(e.t.pri)||1]);
      {const lp=lockPidOf(x);if(lp){const f=el.filter(e=>e[0]===pIdx[lp]);if(f.length)el=f;else issues.push({lvl:'warn',text:`«${x.co.name}» ${x.c.name} گروه ${x.g.name}: استادِ قفل زمان (${profById(lp)?.name||'—'}) در فهرست استادهای این درس نیست؛ قفل استاد نادیده گرفته شد.`})}}
      {const FX0=FIXRUN&&S.versions.find(v=>v.id===FIXRUN.vid);if(FX0&&x.c.id!==FIXRUN.cid){const fp=pidOf(x,FX0);if(fp&&fp in pIdx)el=[[pIdx[fp],1]]}}
      secIdx[x.sec]=secs.length;secs.push({key:x.sec,g:gIdx[gKey(x)],rule:x.co.gap||'diff',elig:el,mk,h:x.h*x.nJ,fixP:-1});
      need.set(cname(x.co.name),(need.get(cname(x.co.name))||0)+1)}
    if(x.kl===0&&x.g===x.c.groups[0])cLoad[x.ci]+=x.h;
    const types=allowed(x.type),ofType=S.rooms.map((r,i)=>i).filter(i=>types.includes(S.rooms[i].type));
    const prim=ofType.filter(i=>S.rooms[i].type===x.type),capOk=ofType.filter(i=>num(S.rooms[i].cap)>=x.size),cand=capOk.length?capOk:ofType;
    const fb=cand.filter(i=>S.rooms[i].type!==x.type);
    if(!seenC.has(ckey)){seenC.add(ckey);
      {const U=unitHrs(x.co),have=Math.max(1,num(x.co.ses)||1)*num(x.co.h);if(U>0&&have!==U)issues.push({lvl:'warn',text:`${lbl}: طبق واحدها (نظری ${fa(num(x.co.uT))}، عملی ${fa(num(x.co.uP))}) باید ${fa(U)} ساعت در هفته باشد، ولی ${fa(Math.max(1,num(x.co.ses)||1))} جلسه × ${fa(num(x.co.h))}H = ${fa(have)} ساعت است.`})}
      if(!ofType.length)issues.push({lvl:'err',text:`${lbl}: هیچ کلاسی از نوع «${x.type||'—'}» تعریف نشده است.`});
      else if(!capOk.length){const mx=Math.max(...ofType.map(i=>num(S.rooms[i].cap)));issues.push({lvl:'warn',text:`${lbl}: هر بخش ${fa(x.size)} نفر است ولی بزرگ‌ترین کلاس مناسب ${fa(mx)} نفر جا دارد.`})}
      else if(!prim.length&&fb.length)issues.push({lvl:'warn',text:`${lbl}: کلاس ${x.type} ندارید؛ در ${[...new Set(fb.map(i=>S.rooms[i].type))].join('، ')} برگزار می‌شود.`})}
    const dom=[];
    const candV=VR[x.type]?cand.concat(VR[x.type]):cand;
    if(candV.length)for(let di=0;di<D;di++)for(let s=0;s<Sn;s++){const cells=cellsOf(s,x.h,brk);if(!cells)continue;
      const rs=candV.filter(r=>{for(const c of cells)if(rNA[r].has(ds[di]+'-'+c))return false;return true});if(rs.length)dom.push([di,s,rs,cells])}
    let fdom=dom;const co=x.co;
    {const cd=(co.days||[]).filter(d=>ds.includes(d)),fr=co.from!==''&&co.from!=null?num(co.from):null,to=co.to!==''&&co.to!=null?num(co.to):null,cr=co.room&&co.room in rIdx?rIdx[co.room]:-1;
     if(cd.length||fr!=null||to!=null||cr>=0){const before=fdom.length;
       fdom=fdom.filter(e=>(!cd.length||cd.includes(ds[e[0]]))&&(fr==null||e[1]>=fr)&&(to==null||Math.max(...e[3])<=to));
       if(cr>=0)fdom=fdom.map(e=>[e[0],e[1],e[2].includes(cr)?[cr]:[],e[3]]).filter(e=>e[2].length);
       if(before&&!fdom.length&&x.g===c0g(x)&&x.kl===0&&x.j===0)issues.push({lvl:'err',text:`«${co.name}» (${x.c.name}): با محدودیت‌های روز، ساعت یا کلاس ثابتِ این درس هیچ زمانی باقی نمی‌ماند.`})}}
    {const cdays=(x.c.days||[]).filter(d=>ds.includes(d));if(cdays.length&&!skipK('cd:'+x.c.id)){const before=fdom.length;fdom=fdom.filter(e=>cdays.includes(ds[e[0]]));
      if(before&&!fdom.length&&x.g===c0g(x)&&x.kl===0)issues.push({lvl:'err',block:1,sk:'cd:'+x.c.id,text:`«${x.co.name}» (${x.c.name}): در «روزهای مجاز» این ورودی (${cdays.map(d=>DN[d]).join('، ')}) هیچ زمانی برای این درس باقی نمی‌ماند.`})}}
    const FX=FIXRUN&&S.versions.find(v=>v.id===FIXRUN.vid),fixed=FX&&x.c.id!==FIXRUN.cid;
    const L=fixed?null:timeLockOf(x);
    {const cdays=(x.c.days||[]).filter(d=>ds.includes(d));if(L&&cdays.length&&!skipK('cd:'+x.c.id)&&!cdays.includes(num(L.d)))issues.push({lvl:'err',block:1,sk:'tl:'+S.locks.indexOf(L),text:`${lbl} گروه ${x.g.name}: قفل زمان روی ${DN[num(L.d)]} است ولی این روز جزو «روزهای مجاز» ورودی نیست.`})}
    {const lp=L&&lockPidOf(x),LP=lp&&profById(lp);if(LP){const cl=cellsLoose(num(L.s),x.h);if(anyS(L)?!dayFree(naAll(LP),num(L.d),x.h):cl.some(cc=>naAll(LP).includes(num(L.d)+'-'+cc)))issues.push({lvl:'err',block:1,sk:'tlp:'+S.locks.indexOf(L),text:`${lbl} گروه ${x.g.name}: ${LP.name} در زمان قفل‌شده (${lockTimeLbl(L)}) در دسترس نیست.`})}
     else if(L&&!lp){const el=eligOf(x.co.name).map(e=>e.p);const cl=cellsLoose(num(L.s),x.h);
       if(el.length&&el.every(P=>anyS(L)?!dayFree(naAll(P),num(L.d),x.h):cl.some(cc=>naAll(P).includes(num(L.d)+'-'+cc))))issues.push({lvl:'err',block:1,sk:'tl:'+S.locks.indexOf(L),text:`${lbl} گروه ${x.g.name}: هیچ‌کدام از استادهای این درس در زمان قفل‌شده (${lockTimeLbl(L)}) در دسترس نیستند.`})}}
    if(L){const di=ds.indexOf(num(L.d)),ri=L.room&&L.room in rIdx?rIdx[L.room]:-1;
      if(di<0)issues.push({lvl:'err',block:1,sk:'tl:'+S.locks.indexOf(L),text:`${lbl}: قفل زمان روی روزی است که فعال نیست.`});
      else if(anyS(L)){let f=dom.filter(e=>e[0]===di);if(ri>=0)f=f.map(e=>[e[0],e[1],e[2].includes(ri)?[ri]:[],e[3]]).filter(e=>e[2].length);
        if(!f.length)issues.push({lvl:'err',block:1,sk:'tl:'+S.locks.indexOf(L),text:`${lbl} گروه ${x.g.name}: در ${DN[num(L.d)]} هیچ ساعتی برای این جلسه ممکن نیست (قفل روز).`});else fdom=f}
      else{let f=dom.filter(e=>e[0]===di&&e[1]===num(L.s));if(ri>=0)f=f.map(e=>[e[0],e[1],e[2].includes(ri)?[ri]:[],e[3]]).filter(e=>e[2].length);
        if(!f.length){const cells=cellsLoose(num(L.s),x.h);issues.push({lvl:'warn',text:`${lbl} گروه ${x.g.name}: قفل زمان با دسترسی کلاس‌ها سازگار نیست؛ به‌اجبار اعمال می‌شود.`});if(cells.length)f=[[di,num(L.s),ri>=0?[ri]:cand,cells]]}
        fdom=f}}
    // «ساخت دوباره‌ی فقط این ترم»: other terms keep their day, hour, room and teacher
    if(fixed){const f=FX.assign[x.sid];if(f&&f.d!=null){const di=ds.indexOf(f.d),ri=f.r&&f.r in rIdx?rIdx[f.r]:-1;let ff=dom.filter(e=>e[0]===di&&e[1]===f.s);if(ri>=0)ff=ff.map(e=>[e[0],e[1],[ri],e[3]]);
      if(!ff.length&&di>=0){const cells=cellsLoose(f.s,x.h);if(cells.length)ff=[[di,f.s,ri>=0?[ri]:cand,cells]]}if(ff.length)fdom=ff}}
    const rl=S.locks.filter(l=>l.kind==='room'&&l.cid===x.c.id&&l.coid===x.co.id&&l.room in rIdx).map(l=>[rIdx[l.room],l.pid&&l.pid in pIdx?pIdx[l.pid]:-1]);
    if(rl.some(l=>l[1]<0)){const only=rl.filter(l=>l[1]<0).map(l=>l[0]);fdom=fdom.map(e=>[e[0],e[1],e[2].filter(r=>only.includes(r)).length?e[2].filter(r=>only.includes(r)):only,e[3]])}
    const bk=x.need>1?x.grp:null;
    let pl=null;{const PL=profLocksOf(x.c.id,x.co.id);for(const[pid,o]of Object.entries(PL)){if(!(pid in pIdx))continue;
      const ok=[...o.keys].flatMap(k=>{const[d0,s0]=k.split('-');const di=ds.indexOf(+d0);if(di<0)return[];return s0==='*'?[...Array(Sn).keys()].map(s=>di*Sn+s):[di*Sn+(+s0)]});
      (pl??=[]).push([pIdx[pid],ok])}}
    // a session with no possible time/room at all: say so before running (the exact engine cannot start otherwise)
    if(!fdom.length&&!nsSeen.has(ckey)&&!skipK('ns:'+ckey)){nsSeen.add(ckey);const why=!cand.length?'هیچ کلاسی از نوع «'+(x.type||'—')+'» نیست':(co.days||[]).length||co.from||co.to||co.room?'روز، ساعت یا کلاس ثابتِ این درس جایی باقی نمی‌گذارد':(x.c.days||[]).length?'«روزهای مجاز» ورودی جایی باقی نمی‌گذارد':'کلاس‌ها یا بازه‌های زمانی برای جلسه‌ی '+fa(x.h)+' ساعته جا ندارند';
      issues.push({lvl:'err',block:1,sk:'ns:'+ckey,text:`${lbl}: هیچ زمان و کلاسی برای جلسه‌های این درس پیدا نمی‌شود (${why})؛ این جلسه‌ها چیده نمی‌شوند.`})}
    sess.push({sid:x.sid,sec:secIdx[x.sec],ck:ckIdx[x.ck],g:gIdx[gKey(x)],h:x.h,dom:fdom,fb,rl:rl.length?rl:null,bk,pl});
  }
  // parallel bundles: sections of one group & course-session
  const bundles=[];sess.forEach((s,i)=>{s.bun=-1;if(!s.bk)return;if(!(s.bk in bunMap)){bunMap[s.bk]=bundles.length;bundles.push([])}s.bun=bunMap[s.bk];bundles[s.bun].push(i)});
  sess.forEach(s=>delete s.bk);
  // professor pools
  for(const[name,n]of need){const el=eligOf(name);
    if(!el.length){if(!skipK('np:'+name))issues.push({lvl:'err',block:1,sk:'np:'+name,text:`«${name}»: هیچ استادی برای این درس تعریف نشده (${fa(n)} بخش لازم است)؛ این درس بدون استاد چیده می‌شود.`})}
    else{const capT=el.reduce((a,e)=>a+(num(e.t.max)>0?num(e.t.max):1e9),0);if(capT<n)issues.push({lvl:'err',text:`«${name}»: ${fa(n)} بخش لازم است ولی مجموع «حداکثر بخش» استادها ${fa(capT)} است.`})}}
  const plMust=[];{const seen=new Set();S.locks.filter(l=>l.kind==='prof'&&l.pid).forEach(l=>{const k=l.cid+':'+l.coid+':'+l.pid;if(seen.has(k)||skipK('pl:'+k))return;seen.add(k);
    const c=S.cohorts.find(z=>z.id===l.cid),co=c&&c.courses.find(z=>z.id===l.coid),p=profById(l.pid);if(!c||!co||!p)return;
    if(!eligOf(co.name).some(e=>e.p.id===p.id)){issues.push({lvl:'err',block:1,sk:'pl:'+k,text:`قفل استاد: ${p.name} در فهرست استادهای «${co.name}» نیست؛ اول او را به این درس اضافه کنید.`});return}
    const rows=S.locks.filter(z=>z.kind==='prof'&&z.cid===l.cid&&z.coid===l.coid&&z.pid===l.pid);
    if(rows.some(z=>!ds.includes(num(z.d))))issues.push({lvl:'err',block:1,sk:'pl:'+k,text:`قفل استاد ${p.name} — «${co.name}»: روزی انتخاب شده که فعال نیست.`});
    {const h=Math.max(1,num(co.h)||1),bad=rows.filter(z=>anyS(z)?!dayFree(naAll(p),num(z.d),h):cellsLoose(num(z.s),h).some(cc=>naAll(p).includes(num(z.d)+'-'+cc)));
     if(bad.length===rows.length)issues.push({lvl:'err',block:1,sk:'pl:'+k,text:`قفل استاد ${p.name} — «${co.name}»: استاد در هیچ‌کدام از زمان‌های قفل در دسترس نیست.`});
     else if(bad.length)issues.push({lvl:'warn',text:`قفل استاد ${p.name} — «${co.name}»: بعضی زمان‌های قفل در «زمان‌های ناموجود» استاد است و استفاده نمی‌شوند.`})}
    const si=[...new Set(sessions().filter(x=>x.c.id===l.cid&&x.co.id===l.coid).map(x=>secIdx[x.sec]))].filter(v=>v!=null);
    if(si.length)plMust.push([pIdx[p.id],si])})}
  // impossible combinations caught before solving
  // mandatory teachers with a minimum number of codes
  S.profs.forEach(p=>{const pi=pIdx[p.id],mn=num(p.minK);if(pi==null||!p.must||!(mn>0)||skipK('mn:'+p.id))return;const bad=t=>issues.push({lvl:'err',block:1,sk:'mn:'+p.id,text:`استاد اجباری ${p.name}: حداقل ${fa(mn)} کد لازم است، ولی ${t}`});
    const mine=secs.filter(z=>z.elig.some(e=>e[0]===pi));if(!(p.teach||[]).length)return bad('هیچ درسی برایش ثبت نشده است.');
    if(mine.length<mn)return bad(`از درس‌های ثبت‌شده‌اش فقط ${fa(mine.length)} کد (گروه) وجود دارد.`);
    const k=num(p.maxK);if(k>0&&k<mn)return bad(`«سقف کل کد» او ${fa(k)} است.`);
    const byMk={};mine.forEach(z=>{byMk[z.mk]=(byMk[z.mk]||0)+1});let capT=0;for(const[mk,n]of Object.entries(byMk)){const t=(p.teach||[]).find(t=>keyIdx[cname(t.name)]===+mk),mx=num(t&&t.max);capT+=mx>0?Math.min(mx,n):n}
    if(capT<mn)return bad(`با «حداکثر بخش» درس‌هایش حداکثر ${fa(capT)} کد می‌تواند بگیرد.`);
    const q=profsP[pi];let capH=q.avail;if(num(p.maxH)>0)capH=Math.min(capH,num(p.maxH)*(num(p.maxDays)>0?Math.min(num(p.maxDays),D):D));else if(num(p.maxDays)>0)capH=Math.min(capH,num(p.maxDays)*Sn);
    const needH=mine.map(z=>z.h).sort((a,b)=>a-b).slice(0,mn).reduce((a,b)=>a+b,0);if(needH>capH)return bad(`برای ${fa(mn)} کد دست‌کم ${fa(needH)} ساعت در هفته لازم است، ولی زمان در دسترس و سقف‌هایش فقط ${fa(capH)} ساعت اجازه می‌دهد.`)});
  S.profs.forEach(p=>{const pi=pIdx[p.id],k=skipK('mk:'+p.id)?0:num(p.maxK);if(pi==null)return;
    if(k>0){const only=secs.filter(z=>z.elig.length===1&&z.elig[0][0]===pi).length;if(only>k)issues.push({lvl:'err',block:1,sk:'mk:'+p.id,text:`${p.name}: ${fa(only)} گروه فقط با این استاد ممکن است، ولی «سقف کل کد» او ${fa(k)} است.`})}
    if(hasPats(p)){const need=[];sessions().forEach(x=>{const L=timeLockOf(x);if(!L||anyS(L)||lockPidOf(x)!==p.id)return;cellsLoose(num(L.s),x.h).forEach(c=>need.push(num(L.d)+'-'+c))});
      if(need.length&&!p.pats.some(pt=>{const na=new Set(pt.na||[]);return need.every(k2=>!na.has(k2))}))issues.push({lvl:'err',block:1,sk:'patl:'+p.id,text:`${p.name}: قفل‌های زمانِ این استاد در هیچ‌کدام از الگوهای دسترسی‌اش با هم جا نمی‌شوند.`})}});
  const usable=brk.filter(b=>!b).length;
  S.cohorts.forEach((c,ci)=>{const mx=num(c.maxDays),cap=(mx>0?Math.min(mx,D):D)*usable;if(cLoad[ci]>cap)issues.push({lvl:'err',text:`${c.name}: هر گروه ${fa(cLoad[ci])}H درس دارد ولی در ${fa(mx||D)} روز فقط ${fa(cap)}H جا هست.`})});
  return{P:{D,Sn,brk,days:ds,sess,secs,bundles,nCK:Object.keys(ckIdx).length,nKeys:Math.max(1,nameList.length),maxCap:[...maxCap],
    profs:profsP,profIds:S.profs.map(p=>p.id),plMust,groups,rooms:S.rooms.length+vIds.length,roomIds:[...S.rooms.map(r=>r.id),...vIds],virt:vIdx},issues};
}

// ================= analysis of an assignment (display + manual edits) =================
function analyze(V){
  const ds=days(),brk=brks(),SM=sesMap(),A=(V&&V.assign)||{},rel=(V&&V.relaxed)||[],PC=patChoice(V);
  const items=[],bad=new Set(),soft=new Set(),occ={p:{},g:{},r:{}},un=[];let placed=0,fbN=0,priSum=0;const secS={},bund={},secP={};
  const add=(o,k,d,s,sid)=>{o[k]??={};(o[k][d+'-'+s]??=[]).push(sid)};
  const softDay=new Set();const push=(lvl,text,sids,meta)=>{items.push({lvl,text,sids,meta});const dayCap=meta&&(meta.k==='sdays'||meta.k==='pdays');sids.forEach(x=>(lvl==='hard'?bad:dayCap?softDay:soft).add(x))};
  for(const x of Object.values(SM)){
    const a=A[x.sid];if(!a||a.d==null){un.push(x);continue}placed++;
    const pid=pidOf(x,V),P=profById(pid),R=a.r?roomById(a.r):null,lbl=`«${title(x,V)}» ${gLabel(x)}`;
    if(x.j===0)secP[x.sec]=[x,pid];
    const cells=cellsOf(a.s,x.h,brk);
    if(!cells)push('hard',`${lbl} از آخرین بازه‌ی روز بیرون زده یا روی استراحت شروع شده است.`,[x.sid]);
    const naP=new Set(P?effNA(P,V,PC):[]),naR=new Set(R?.na||[]);let e3=0;
    for(const s of (cells||cellsLoose(a.s,x.h))){if(P&&naP.has(a.d+'-'+s))e3|=1;if(R&&naR.has(a.d+'-'+s))e3|=2;
      add(occ.g,gKey(x),a.d,s,x.sid);if(pid)add(occ.p,pid,a.d,s,x.sid);if(a.r)add(occ.r,a.r,a.d,s,x.sid)}
    (secS[x.sec]??=[]).push([a.d,x.sid,a.r]);
    if(x.need>1)(bund[x.grp]??=[]).push([a.d+'-'+a.s,x.sid]);
    if(!ds.includes(a.d))push('hard',`${lbl} در روز غیرفعال (${DN[a.d]}) است.`,[x.sid]);
    if(e3&1)push('hard',`${lbl}: ${P.name} در این زمان در دسترس نیست.`,[x.sid],{k:'pna',pid,x,d:a.d,s:a.s});
    if(e3&2)push('hard',`${lbl}: ${rName(R)} در این زمان در دسترس نیست.`,[x.sid],{k:'rna',rid:R.id,x,d:a.d});
    if(!R)push('warn',`${lbl}: کلاس تعیین نشده.`,[x.sid]);
    else{if(!allowed(x.type).includes(R.type))push('hard',`${lbl} در ${rName(R)} (${R.type}) است ولی ${x.type} لازم دارد.`,[x.sid],{k:'rtype',x});
      else if(R.type!==x.type)fbN++;
      if(num(R.cap)<x.size)push('warn',`${lbl}: ${fa(x.size)} نفر در ${rName(R)} با ظرفیت ${fa(R.cap)}.`,[x.sid],{k:'cap',x})}
  }
  // teacher locks (time lock with teacher, and «this teacher only at these times»)
  for(const[sec,[x,pid]]of Object.entries(secP)){const sids=(secS[sec]||[]).map(z=>z[1]);const lp=lockPidOf(x);
    if(lp&&pid!==lp)push('hard',`«${x.co.name}» ${gLabel(x)}: قفل شده با ${profById(lp)?.name||'—'} ولی الان ${profById(pid)?.name||'بدون استاد'} است.`,sids,{k:'lockp',x});
    const PL=profLocksOf(x.c.id,x.co.id)[pid];if(PL){const bad=sids.filter(sid=>{const a=A[sid];return a&&!plHas(PL,a.d,a.s)});
      if(bad.length)push('hard',`«${x.co.name}» ${gLabel(x)}: ${profById(pid)?.name||''} این درس را فقط ${PL.rows.map(lockTimeLbl).join('، ')} می‌گوید.`,bad,{k:'lockpt',x})}}
  {const seen=new Set();S.locks.filter(l=>l.kind==='prof'&&l.pid).forEach(l=>{const k=l.cid+':'+l.coid+':'+l.pid;if(seen.has(k))return;seen.add(k);
    const xs=Object.values(SM).filter(x=>x.c.id===l.cid&&x.co.id===l.coid);if(!xs.length)return;
    if(!xs.some(x=>pidOf(x,V)===l.pid)){const p=profById(l.pid);push('hard',`قفل استاد: ${p?.name||'—'} هیچ گروهی از «${xs[0].co.name}» (${xs[0].c.name}) را نگرفته است.`,xs.filter(x=>A[x.sid]).map(x=>x.sid),{k:'lockpm'})}})}
  // cohort allowed days
  {const bad={};Object.values(SM).forEach(x=>{const a=A[x.sid];const cd=(x.c.days||[]).filter(d=>ds.includes(d));if(a&&a.d!=null&&cd.length&&!cd.includes(a.d))(bad[x.c.id]??=[]).push(x)});
   Object.values(bad).forEach(L=>push('hard',`${L[0].c.name}: ${fa(L.length)} جلسه بیرون از «روزهای مجاز» ورودی (${(L[0].c.days||[]).map(d=>DN[d]).join('، ')}) است.`,L.map(x=>x.sid),{k:'cdays'}))}
  // total sections ("codes") per teacher
  let pminDef=0,pmustDef=0;
  {const cnt={};for(const[,[x,pid]]of Object.entries(secP))if(pid)(cnt[pid]??=[]).push(x);
   S.profs.filter(P=>P.must).forEach(P=>{const got=(cnt[P.id]||[]).length,mn=num(P.minK);
     if(mn>0){if(got<mn){pminDef+=mn-got;push('hard',`استاد اجباری ${P.name}: ${fa(got)} کد گرفته؛ حداقل ${fa(mn)} است.`,(cnt[P.id]||[]).flatMap(x=>(secS[x.sec]||[]).map(z=>z[1])),{k:'pmin',pid:P.id})}}
     else{const n=Object.values(secP).filter(([x])=>eligOf(x.co.name).some(e=>e.p.id===P.id)).length,cap=num(P.maxK)>0?Math.min(num(P.maxK),n):n;pmustDef+=Math.max(0,cap-got)}});
   for(const[pid,L]of Object.entries(cnt)){const P=profById(pid),k=num(P?.maxK);if(k>0&&L.length>k)push('hard',`${P.name}: ${fa(L.length)} کد گرفته؛ سقف کل کد ${fa(k)} است.`,L.flatMap(x=>(secS[x.sec]||[]).map(z=>z[1])),{k:'maxk',pid})}}
  // professors per section: eligibility, max sections, priority
  const used={};
  for(const[sec,[x,pid]]of Object.entries(secP)){const sids=(secS[sec]||[]).map(z=>z[1]);
    if(!pid){push('hard',`«${x.co.name}» ${gLabel(x)}: استاد ندارد.`,sids,{k:'nop',x});continue}
    const e=eligOf(x.co.name).find(z=>z.p.id===pid);
    if(!e)push('warn',`«${x.co.name}» ${gLabel(x)}: ${profById(pid)?.name||'—'} در فهرست استادهای این درس نیست.`,sids);else priSum+=(num(e.t.pri)||1)-1;
    const k=pid+'|'+cname(x.co.name);(used[k]??=[]).push(...sids)}
  {const byP={};for(const k of Object.keys(used)){const[pid,name]=k.split('|');(byP[pid]??=new Set()).add(name)}
   for(const[pid,names]of Object.entries(byP)){const P=profById(pid);(P?.lims||[]).forEach(l=>{const set=new Set((l.names||[]).map(cname)),got=[...names].filter(n=>set.has(n));
     if(got.length>num(l.max))push('hard',`${P.name}: ${fa(got.length)} درس از گروه «حداکثر ${fa(num(l.max))} درس» گرفته (${got.join('، ')}).`,got.flatMap(n=>used[pid+'|'+n]),{k:'plim',pid})})}}
  for(const[k,sids]of Object.entries(used)){const[pid,name]=k.split('|');const e=eligOf(name).find(z=>z.p.id===pid);const n=new Set(sids.map(s=>SM[s].sec)).size;
    if(e&&num(e.t.max)>0&&n>num(e.t.max))push('hard',`${e.p.name}: ${fa(n)} بخش از «${name}» گرفته (سقف ${fa(e.t.max)}).`,sids,{k:'pmax',pid,co:name})}
  let adjN=0,parN=0;
  for(const arr of Object.values(secS)){const x=SM[arr[0][1]],rule=x.co.gap||'diff';const by={};arr.forEach(([d,sid])=>(by[d]??=[]).push(sid));
    for(const[d,l]of Object.entries(by))if(l.length>1)push('hard',`دو جلسه‌ی «${x.co.name}» ${gLabel(x)} هر دو ${DN[d]} هستند؛ باید در روزهای جدا باشند.`,l,{k:'sameday',x});
    if(rule!=='diff')for(let i=0;i<arr.length;i++)for(let j=i+1;j<arr.length;j++)if(Math.abs(arr[i][0]-arr[j][0])===1){adjN++;
      push(rule==='gap1'?'hard':'soft',`جلسه‌های «${x.co.name}» ${gLabel(x)} در دو روز پشت‌سرهم (${DN[arr[i][0]]} و ${DN[arr[j][0]]}) هستند${rule==='gap1'?'؛ باید حداقل یک روز فاصله باشد':''}.`,[arr[i][1],arr[j][1]],{k:'adj',x})}}
  for(const arr of Object.values(bund)){const st=new Set(arr.map(z=>z[0]));if(st.size>1){parN+=st.size-1;const x=SM[arr[0][1]];
    /* parallel sections at different times: preferred, not reported */}}
  const ovName={p:k=>profById(k)?.name||'—',g:k=>{const[c,g]=k.split(':');const C=S.cohorts.find(z=>z.id===c);return C?`${C.name} گروه ${C.groups.find(z=>z.id===g)?.name||''}`:'—'},r:k=>rName(roomById(k))};
  const ovKind={p:'استاد',g:'',r:''};
  for(const kd of ['p','g','r']){for(const[k,cells]of Object.entries(occ[kd])){const seen=new Set();
    for(const[ck,arr]of Object.entries(cells)){if(arr.length<2)continue;if(kd==='g'&&new Set(arr.map(z=>SM[z].ck)).size<2)continue;
      const key=[...arr].sort().join('|');if(seen.has(key))continue;seen.add(key);
      const[d,s]=ck.split('-').map(Number);push('hard',`تداخل ${ovKind[kd]} ${ovName[kd](k)} — ${DN[d]} ${slotLbl(s)}: ${arr.map(z=>'«'+title(SM[z],V)+'»').join(' و ')}`,arr,{k:'ov'+kd,key:k,arr,d})}}}
  const m={sgap:0,pgap:0,sdx:0,pdx:0,sdays:0,ng:0,pdays:0,fb:fbN,par:parN,adj:adjN,pri:priSum,ppat:S.profs.filter(hasPats).reduce((a,p)=>a+((num(p.pats[PC[p.id]??0].pri)||1)-1),0),pdiv:(()=>{const b={};for(const[,[x,pid]]of Object.entries(secP))if(pid)(b[pid]??=new Set()).add(cname(x.co.name));return Object.values(b).reduce((a,z)=>a+z.size-1,0)})(),pmin:pminDef,pmust:pmustDef};
  const spanF=(cells,lvlG,lvlD,max,name,kind,maxH)=>{const byD={};for(const ck of Object.keys(cells)){const[d,s]=ck.split('-').map(Number);(byD[d]??=[]).push(s)}
    let gaps=0;const gs=[];for(const[d,arr]of Object.entries(byD)){const lo=Math.min(...arr),hi=Math.max(...arr);let g=0;for(let s=lo+1;s<hi;s++)if(!brk[s]&&!cells[d+'-'+s])g++;
      if(g){gaps+=g;gs.push([d,g,[...new Set(arr.flatMap(s=>cells[d+'-'+s]))]])}
      if(maxH>0&&arr.length>maxH)push('hard',`${kind} ${name} — ${DN[d]}: ${fa(arr.length)}H تدریس (سقف ${fa(maxH)}H).`,[...new Set(arr.flatMap(s=>cells[d+'-'+s]))],{k:'hx',who:name,d})}
    const nd=Object.keys(byD).length;
    gs.forEach(([d,g,sids])=>push(lvlG,`پرت زمانی ${kind} ${name} — ${DN[d]}: ${fa(g)} بازه‌ی خالی بین کلاس‌ها.`,sids,{k:kind?'pgap':'sgap',who:name,d,g}));
    if(max>0&&nd>max)push(lvlD,`${kind} ${name}: ${fa(nd)} روز حضور (سقف ${fa(max)}).`,[...new Set(Object.values(cells).flat())],{k:kind?'pdays':'sdays',who:name,nd,max});
    return[gaps,nd,max>0?Math.max(0,nd-max):0]};
  for(const c of S.cohorts)for(const g of c.groups){const cells=occ.g[c.id+':'+g.id];if(!cells)continue;const[a,b,e]=spanF(cells,rel.includes('sgap')?'soft':'hard',rel.includes('sdays')?'soft':'hard',num(c.maxDays),`${c.name} گروه ${g.name}`,'',0);m.sgap+=a;m.sdays+=b;m.ng++;m.sdx+=e}
  for(const p of S.profs){const cells=occ.p[p.id];if(!cells)continue;const[a,b,e]=spanF(cells,rel.includes('pgap')?'soft':'hard',rel.includes('pdays')?'soft':'hard',num(p.maxDays),p.name,'استاد',num(p.maxH));m.pgap+=a;m.pdays+=b;m.pdx+=e}
  const whyUn=x=>{const pid0=pidOf(x,V),pids=pid0?[pid0]:[...new Set(eligOf(x.co.name).map(e=>e.p.id))];const cd=(x.c.days||[]).filter(d=>ds.includes(d)),kd=x.co.days||[];const T={g:0,pna:0,pb:0,ok:0,np:0},blk={};let tot=0;
    const NA={};pids.forEach(pid=>{const P=profById(pid);NA[pid]=new Set(P?effNA(P,V,PC):[])});
    for(const d of ds){if(cd.length&&!cd.includes(d))continue;if(kd.length&&!kd.includes(d))continue;for(let s=0;s<brk.length;s++){const cells=cellsOf(s,x.h,brk);if(!cells)continue;tot++;
      const gb=[...new Set(cells.flatMap(c=>(occ.g[gKey(x)]||{})[d+'-'+c]||[]))];if(gb.length){T.g++;gb.forEach(z=>blk[z]=(blk[z]||0)+1);continue}
      if(!pids.length){T.np++;continue}let free=false,na=0;
      for(const pid of pids){if(cells.some(c=>NA[pid].has(d+'-'+c))){na++;continue}const pb=[...new Set(cells.flatMap(c=>(occ.p[pid]||{})[d+'-'+c]||[]))];if(pb.length){pb.forEach(z=>blk[z]=(blk[z]||0)+1);continue}free=true;break}
      if(free)T.ok++;else if(na===pids.length)T.pna++;else T.pb++}}
    if(!tot)return'هیچ زمانی با «روزهای مجاز» ورودی و درس جور نیست';if(!pids.length)return'هیچ استادی این درس را نمی‌دهد';
    const pn=pids.length===1?(profById(pids[0])?.name||'استاد'):'استادهای این درس';const parts=[];
    if(T.g)parts.push(`${fa(T.g)} زمان: همین گروه درس دیگری دارد`);if(T.pb)parts.push(`${fa(T.pb)} زمان: ${pn} کلاس دیگری دارد`);if(T.pna)parts.push(`${fa(T.pna)} زمان: ${pn} در دسترس نیست`);
    if(T.ok)parts.push(`${fa(T.ok)} زمان استاد و گروه آزاد بودند ولی قانون‌های دیگر (کلاس، هم‌زمانی گروه‌های موازی، قفل‌ها) اجازه ندادند`);
    const top=Object.entries(blk).sort((a,b)=>b[1]-a[1]).slice(0,2).map(([z])=>SM[z]).filter(Boolean).map(z=>`«${z.co.name}» ${gLabel(z)}`);
    return `از ${fa(tot)} زمانِ ممکن — ${parts.join('؛ ')}${top.length?`. بیشترین مانع: ${top.join(' و ')}`:''}`};
  un.forEach(x=>items.push({lvl:'hard',text:`«${title(x,V)}» ${gLabel(x)} جای‌گذاری نشده — چرا: ${whyUn(x)}.`,sids:[x.sid],meta:{k:'un',x}}));
  const rank={hard:0,soft:1,warn:2};items.sort((a,b)=>rank[a.lvl]-rank[b.lvl]);
  return{items,bad,soft,softDay,un,placed,total:placed+un.length,m,hard:items.filter(i=>i.lvl==='hard').length};
}

// ================= solver (worker) + live log =================
let worker=null,running=null;
function getWorker(){if(worker)return worker;const src=`${CORE.toString()};const C=CORE();onmessage=e=>{const out=C.run(e.data,m=>postMessage(m));postMessage({type:'done',...out})}`;
  worker=new Worker(URL.createObjectURL(new Blob([src],{type:'text/javascript'})));return worker}
const secTxt=ms=>{const s=Math.round(ms/1000);return s<60?`${fa(s)} ثانیه`:`${fa(Math.floor(s/60))} دقیقه و ${fa(s%60)} ثانیه`};
function logLine(text,state='run',key){const L=running.log;const same=key&&L.find(l=>l.key===key);
  if(same){if(same.state==='done'&&key==='hard'&&/برقرار/.test(same.text)&&/برقرار/.test(text))return;if(same===L[L.length-1]){same.text=text;same.state=state;return}}
  const prev=L[L.length-1];if(prev&&prev.state==='run')prev.state='done';L.push({text,state,key})}
let logOpen=false,lastLine='';
const STEP_MS=3000; // every log line stays on screen at least this long
const visLog=()=>{if(!running)return[];const n=Math.max(1,Math.min(running.shown||1,running.log.length));return running.log.slice(0,n).map((l,i,arr)=>i<arr.length-1?{...l,state:'done'}:(i<running.log.length-1?{...l,state:'run'}:l))};
function pace(){if(!running)return;const now=performance.now();
  {const done=!!running.finish,cur=running.disp||0;
   // step by step: follows the engine's stages and the log lines shown; when the engine is stuck it keeps creeping slowly instead of freezing
   const stepT=done?1:Math.min(0.94,running.f,running.shown/(running.log.length+1));
   let tgt=stepT;if(!done&&cur>=stepT-0.002)tgt=cur+(0.94-cur)*0.006;
   const step=done?0.02:0.006;
   running.disp=(running.disp||0)+Math.max(0,Math.min(step,tgt-(running.disp||0)))}
  if(!running.shown){running.shown=1;running.lastAt=now}
  else if(running.shown<running.log.length&&now-running.lastAt>=STEP_MS){running.shown++;running.lastAt=now}
  if(running.finish&&running.shown>=running.log.length&&running.disp>=0.999){const f=running.finish;running.finish=null;f();return}
  drawRun()}
function drawRun(){if(!running||!$('#logline'))return;const V=visLog();
  const fd=running.disp||0;
  $('#prog i').style.width=(Math.max(0,fd)*100).toFixed(1)+'%';
  $('#progt').textContent=`${secTxt(performance.now()-running.t0)} — سقف ${fa(MAXMS()/60000)} دقیقه`;
  const cur=(V[V.length-1]||{}).text||'';const ll=$('#logline');
  if(cur!==lastLine){lastLine=cur;ll.classList.remove('in');void ll.offsetWidth;ll.textContent=cur;ll.classList.add('in')}
  const rl=$('#runlog');if(rl)syncLog(rl,V)}
const LOG_N=10;
// keeps the last 10 lines; a new line slides in at the bottom while the oldest fades out at the top
function syncLog(rl,V){const start=Math.max(0,V.length-LOG_N);
  [...rl.children].forEach(li=>{if(+li.dataset.i<start&&!li.classList.contains('out')){li.classList.add('out');setTimeout(()=>li.remove(),420)}});
  for(let i=start;i<V.length;i++){const l=V[i];let li=rl.querySelector(`li[data-i="${i}"]`);
    if(!li){li=document.createElement('li');li.dataset.i=i;li.innerHTML='<i></i><span></span>';li.className=l.state+' in';rl.appendChild(li)}
    else{const c=l.state+(li.classList.contains('in')?' in':'');if(li.className!==c)li.className=c}
    const sp=li.lastChild;if(sp.textContent!==l.text)sp.textContent=l.text}}
function diagnose(c,issues){const out=[];
  if(c.nop>0){const pools=issues.filter(i=>i.lvl==='err'&&/استاد/.test(i.text)).map(i=>i.text);out.push(`${fa(c.nop)} بخش استاد ندارند.${pools.length?' '+pools.slice(0,4).join(' '):''}`)}
  const brk=brks(),ds=days(),usable=brk.filter(b=>!b).length,dem={};
  sessions().forEach(x=>{dem[x.type]=(dem[x.type]||0)+x.h});
  for(const[t,h]of Object.entries(dem)){const rs=S.rooms.filter(r=>allowed(t).includes(r.type));let sup=0;rs.forEach(r=>{const na=new Set(r.na||[]);ds.forEach(d=>brk.forEach((b,s)=>{if(!b&&!na.has(d+'-'+s))sup++}))});
    if(h>sup)out.push(`کلاس‌های «${allowed(t).join('/')}» کافی نیست: ${fa(h)}H جلسه در هفته لازم است ولی فقط ${fa(sup)}H جای خالی هست.`)}
  issues.filter(i=>i.lvl==='err'&&/جا هست/.test(i.text)).forEach(i=>out.push(i.text));
  if(!out.length)out.push(`${fa(c.ov)} تداخل باقی ماند؛ زمان‌های در دسترس استادها و کلاس‌ها اجازه‌ی چیدن بی‌نقص نمی‌دهند. موارد در صفحه‌ی خروجی فهرست شده‌اند.`);
  return out}
let runSkipped=[],genSkip=false,FIXRUN=null,runTerm=null;
function generate(force,skip){genSkip=!!skip;runTerm=FIXRUN&&S.versions.some(v=>v.id===FIXRUN.vid)?(S.cohorts.find(c=>c.id===FIXRUN.cid)||{}).name||null:null;if(!runTerm)FIXRUN=null;
  let{P,issues}=buildProblem();runSkipped=[];
  // «بدون این‌ها بساز»: leave out only the impossible rules, keep everything else, report them with the version
  if(skip){const SK=new Set();for(let round=0;round<4;round++){const bl=issues.filter(i=>i.lvl==='err'&&i.block&&i.sk&&!SK.has(i.sk));if(!bl.length)break;
      bl.forEach(i=>{if(SK.has(i.sk))return;SK.add(i.sk);if(!runSkipped.includes(i.text))runSkipped.push(i.text)});({P,issues}=buildProblem(SK))}}
  if(!P.sess.length){toast('ابتدا ورودی، گروه و درس تعریف کنید.');return}
  const errs=issues.filter(i=>i.lvl==='err');
  const blk=errs.filter((i,k,arr)=>i.block&&arr.findIndex(z=>z.block&&z.text===i.text)===k);
  if(blk.length){modal(`<div class="mh"><h3 style="font-size:18px">${fa(blk.length)} قانون ناممکن</h3><button class="x" data-act="close">×</button></div>
    <p class="hint" style="color:var(--ink2);margin:0 0 10px">این قانون‌ها (قفل‌ها، روزهای مجاز، سقف کد یا الگوها) با هم یا با زمان‌های در دسترس جور درنمی‌آیند و هیچ برنامه‌ای نمی‌تواند رعایتشان کند. یا اصلاحشان کنید، یا «بدون این‌ها بساز» را بزنید: برنامه فقط همین قانون‌ها را در این اجرا کنار می‌گذارد، بقیه را رعایت می‌کند و در صفحه‌ی خروجی می‌نویسد چه چیزهایی انجام نشد. (چیزی از داده‌هایتان پاک نمی‌شود.)</p>
    <ul class="dx">${blk.slice(0,10).map(i=>`<li><span class="lv err">ناممکن</span><span>${esc(i.text)}</span></li>`).join('')}</ul>${blk.length>10?`<p class="hint">و ${fa(blk.length-10)} مورد دیگر…</p>`:''}
    <div class="row" style="justify-content:flex-end;margin-top:16px;gap:8px"><button class="btn" data-act="genskip">بدون این‌ها بساز</button><button class="btn pri" data-act="close">اصلاح می‌کنم</button></div>`,'640px');return}
  if(errs.length&&!force){modal(`<div class="mh"><h3 style="font-size:18px">${fa(errs.length)} مشکل قطعی در داده‌ها</h3><button class="x" data-act="close">×</button></div>
    <p class="hint" style="color:var(--ink2);margin:0 0 10px">با این مشکل‌ها برنامه کامل نمی‌شود و نتیجه «پیش‌نویس ناقص» خواهد بود.</p>
    <ul class="dx">${errs.slice(0,8).map(i=>`<li><span class="lv err">قطعی</span><span>${esc(i.text)}</span></li>`).join('')}</ul>${errs.length>8?`<p class="hint">و ${fa(errs.length-8)} مورد دیگر…</p>`:''}
    <div class="row" style="justify-content:flex-end;margin-top:16px"><button class="btn ghost" data-act="close">اصلاح داده‌ها</button><button class="btn pri" data-act="genforce">با همین داده اجرا کن</button></div>`,'620px');return}
  if(S.settings.engine!=='fast'){generateExact(P,issues,errs);return}
  const w=getWorker();const seed=(Math.random()*1e9)|0,relax=S.settings.relax.filter(k=>!(S.settings.hard||[]).includes(k));
  running={t0:performance.now(),f:0,log:[],stage:0,shown:0,lastAt:0,finish:null};lastLine='';
  logLine(`بررسی داده‌ها: ${errs.length?fa(errs.length)+' مشکل قطعی':'سالم'}${issues.length-errs.length?`، ${fa(issues.length-errs.length)} هشدار`:''}`,'done');
  const tick=setInterval(pace,200);
  w.onmessage=e=>{const d=e.data;
    if(d.type==='log'){const x=d.x;
      if(d.t==='model')logLine(`ساخت مدل: ${fa(x.s)} جلسه، ${fa(x.k)} بخش، ${fa(x.p)} استاد، ${fa(x.r)} کلاس`,'done');
      else if(d.t==='assign'){if(!running.stage)logLine(`انتخاب استاد برای ${fa(x)} بخش بر اساس اولویت و ظرفیت`,'done')}
      else if(d.t==='greedy'){if(!running.stage)logLine(`چیدمان اولیه آماده شد — ${x?fa(x)+' مورد نقص قطعی':'بدون نقص قطعی'}`,'done')}
      else if(d.t==='hard')logLine(x?`بهینه‌سازی… نقص باقی‌مانده: ${fa(x)}`:'همه‌ی قوانین قطعی برقرار شد','run','hard');
      else if(d.t==='retry')logLine(`تلاش ${fa(x.k+1)} از نقطه‌ی تازه — ${fa(x.h)} نقص هنوز باز است`,'run','retry');
      else if(d.t==='stage'){running.stage++;logLine(`جواب بی‌نقص پیدا نشد؛ انعطاف در «${x.join('، ')}»`,'run')}
      else if(d.t==='stop')logLine(x==='unsolv'?'توقف: نقص‌های باقی‌مانده با این داده حل‌شدنی نیستند — پیگیری لازم است':'سقف زمان تمام شد — بهترین نتیجه نگه داشته شد','done');
      drawRun();return}
    if(d.type==='prog'){running.f=Math.max(running.f,(d.stage+d.f)/d.stages);if(d.hard===0&&!running.log.some(l=>l.key==='polish')){logLine('همه‌ی قوانین قطعی برقرار شد','done','hard');logLine('صیقل: کم کردن پرت و روزهای حضور، رعایت اولویت استادها…','run','polish')}drawRun();return}
    if(d.type==='done'){const el=performance.now()-running.t0;const n=S.versions.length?Math.max(...S.versions.map(v=>v.n||0))+1:1;
      const causes=d.res.ok?[]:diagnose(d.res.counts,issues);
      logLine(d.res.ok?`تمام شد در ${secTxt(el)}`:`تمام شد در ${secTxt(el)} — پیش‌نویس ناقص`,'done');
      running.finish=()=>{clearInterval(tick);
      const V={id:uid(),n,name:'نسخه‌ی '+fa(n)+(runTerm?` — ${runTerm} دوباره`:''),ts:Date.now(),skipped:runSkipped.slice(),assign:d.res.assign,profMap:d.res.profMap,relaxed:d.res.relaxed,sums:d.sums,ok:d.res.ok,causes,seed,log:running.log.map(l=>({...l,state:'done'})),el};
      running=null;S.versions.push(V);S.active=V.id;lastMove=null;save();
      toast(d.res.ok?(d.res.relaxed.length?`جواب با انعطاف در «${d.res.relaxed.map(k=>RULES[k]).join('، ')}» پیدا شد.`:'برنامه‌ی کامل و بدون تداخل پیدا شد.'):'پیش‌نویس ناقص ذخیره شد؛ علت‌ها را ببینید.');
      render()};drawRun()}};
  closeModal(true);render();
  w.postMessage({P,relax,seed,maxMs:MAXMS()});
}


// ================= navigation & pages =================
const PAGES=[['settings','تنظیمات'],['rooms','کلاس‌ها'],['profs','استادها'],['cohorts','ورودی‌ها و دروس'],['solve','تولید برنامه'],['output','خروجی']];
let page='settings';try{page=sessionStorage.getItem('gaah-page')||'settings';if(page==='locks')page='cohorts'}catch(e){}
const ICONS={settings:'<path d="M4 7h10M18 7h2M4 17h4M12 17h8"/><circle cx="16" cy="7" r="2.2"/><circle cx="10" cy="17" r="2.2"/>',
 rooms:'<path d="M4 20V6.5a2 2 0 0 1 1.3-1.9l6-2.2A2 2 0 0 1 14 4.3V20M14 8h4a2 2 0 0 1 2 2v10M2.5 20h19"/><path d="M10.5 12v1.5"/>',
 profs:'<circle cx="12" cy="8" r="3.6"/><path d="M4.5 20c.8-3.6 3.8-5.6 7.5-5.6s6.7 2 7.5 5.6"/>',
 cohorts:'<path d="M12 3.5 21 8l-9 4.5L3 8z"/><path d="M3 12.5l9 4.5 9-4.5M3 16.5l9 4.5 9-4.5"/>',
 solve:'<path d="M13 2.8 5 13.2h6l-1 8 8-10.4h-6z"/>',
 output:'<rect x="3.5" y="4.5" width="17" height="16" rx="3"/><path d="M3.5 9.5h17M8 2.8v3.4M16 2.8v3.4"/><path d="M7.5 13.5h4M7.5 17h7"/>'};
const svgI=p=>`<svg viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="1.7" stroke-linecap="round" stroke-linejoin="round">${p}</svg>`;
function themeIcon(){const d=document.documentElement.dataset.theme==='dark';return svgI(d?'<circle cx="12" cy="12" r="4"/><path d="M12 2.5v2M12 19.5v2M4.6 4.6l1.4 1.4M18 18l1.4 1.4M2.5 12h2M19.5 12h2M4.6 19.4 6 18M18 6l1.4-1.4"/>':'<path d="M20 14.5A8 8 0 1 1 9.5 4a6.5 6.5 0 0 0 10.5 10.5z"/>')}
const OMODES=[['group','گروه'],['prof','استاد'],['room','کلاس'],['all','کلان'],['list','لیست'],['stats','نمای کلی']];
function renderNav(){const cnt={rooms:S.rooms.length,profs:S.profs.length,cohorts:S.cohorts.length,solve:S.versions.length};
  $('nav').innerHTML=PAGES.map(([k,t],i)=>(i===4?'<div class="sep"></div>':'')+`<a data-p="${k}" class="${page===k?'on':''}" aria-label="${t}">${svgI(ICONS[k])}${cnt[k]?`<span class="c">${fa(cnt[k])}</span>`:''}<span class="tip">${t}</span></a>`).join('');
  const P=PAGES.find(p=>p[0]===page)||PAGES[0];
  $('#tabs').className='tabs'+(page==='output'?' seg2':'');$('#tabs').innerHTML=page==='output'?OMODES.map(([m,t])=>`<a class="${OV.mode===m?'on':''}" data-act="mode" data-m="${m}">${t}</a>`).join(''):`<a class="on">${P[1]}</a>`;
  $('.rail .theme').innerHTML=themeIcon()}
function navCounts(){}
function go(p){page=p;try{sessionStorage.setItem('gaah-page',p)}catch(e){}render();window.scrollTo(0,0)}
function ph(k,t,p,acts=''){return`<div class="ph"><div><div class="k">${k}</div><h2>${t}</h2>${p?`<p>${p}</p>`:''}</div><div class="acts">${acts}</div></div>`}
let openProf=new Set(),openLocks=new Set();
function hoistPh(){const ph=$('main .ph');const d=$('#tdesc'),a=$('#tacts');if(!d)return;
  d.innerHTML=ph?($('p',ph)?.innerHTML||''):'';a.innerHTML=ph?($('.acts',ph)?.innerHTML||''):'';if(ph)ph.remove()}
function render(){renderNav();const m=$('main');const y=window.scrollY;m.innerHTML=({settings:pSettings,rooms:pRooms,profs:pProfs,cohorts:pCohorts,solve:pSolve,output:pOutput}[page]||pSettings)();hoistPh();
  if(page==='output')afterOutput();if(page==='solve')drawRun();applySearch();window.scrollTo(0,y)}

// ================= search (filters the open tab) =================
const SQ={},SPH={rooms:'جست‌وجوی کلاس، نوع یا دانشکده…',profs:'جست‌وجوی استاد یا درس…',cohorts:'جست‌وجوی درس، کد، استاد یا ورودی…',output:'جست‌وجوی درس، استاد، کلاس یا گروه…'};
const nrm=t=>toEn(String(t||'')).toLowerCase().replace(/[يى]/g,'ی').replace(/ك/g,'ک').replace(/[\u200c\u200e\u200f\u064b-\u0652]/g,'').replace(/\s+/g,' ').trim();
const elText=el=>{let t='';const w=document.createTreeWalker(el,NodeFilter.SHOW_TEXT,{acceptNode:n=>n.parentElement&&n.parentElement.closest('select,option')?NodeFilter.FILTER_REJECT:NodeFilter.FILTER_ACCEPT});while(w.nextNode())t+=' '+w.currentNode.nodeValue;el.querySelectorAll('input:not([type=number])').forEach(i=>t+=' '+i.value);el.querySelectorAll('select').forEach(x=>{const o=x.options[x.selectedIndex];if(o)t+=' '+o.text});return nrm(t)};
const hit=(txt,q)=>q.split(' ').every(w=>txt.includes(w));
function applySearch(){const box=$('#srch');if(!box)return;const on=page in SPH;box.style.display=on?'':'none';if(!on)return;
  const inp=$('#sq');inp.placeholder=SPH[page];if(document.activeElement!==inp)inp.value=SQ[page]||'';
  const q=nrm(SQ[page]||'');box.classList.toggle('has',!!q);box.classList.toggle('open',!!q||document.activeElement===inp);
  const show=(el,v)=>{el.style.display=v?'':'none'};let n=0,tot=0;const M=$('main');
  M.querySelectorAll('.sdim').forEach(e=>e.classList.remove('sdim'));M.querySelectorAll('[data-shid]').forEach(e=>{e.style.display='';e.removeAttribute('data-shid')});
  const hide=el=>{el.style.display='none';el.setAttribute('data-shid','1')};
  if(page==='rooms'){M.querySelectorAll('table.rooms tr').forEach(tr=>{if(tr.querySelector('th'))return;tot++;if(!q||hit(elText(tr),q))n++;else hide(tr)})}
  else if(page==='profs'){M.querySelectorAll('table.profs tr').forEach(tr=>{if(tr.querySelector('th')||tr.classList.contains('sub'))return;tot++;
      const id=tr.querySelector('[data-ent=prof]')?.dataset.id,p=profById(id);const txt=elText(tr)+' '+nrm(((p&&p.teach)||[]).map(t=>t.name).join(' '));
      const ok=!q||hit(txt,q);if(ok)n++;else{hide(tr);const nx=tr.nextElementSibling;if(nx&&nx.classList.contains('sub'))hide(nx)}})}
  else if(page==='cohorts'){M.querySelectorAll('.coh').forEach(c=>{const head=elText(c.querySelector('.coh-h'));const all=!q||hit(head,q);let vis=0;
      c.querySelectorAll('.crs').forEach(k=>{tot++;if(all||hit(head+' '+elText(k),q)){vis++;n++}else hide(k)});if(!all&&!vis)hide(c)})}
  else if(page==='output'){const v=activeV(),SM=sesMap();M.querySelectorAll('[data-sid]').forEach(e=>{const x=SM[e.dataset.sid];if(!x)return;tot++;
      const a=v&&v.assign[x.sid];const txt=nrm([x.co.name,x.co.code,x.c.name,'گروه '+x.g.name,profById(pidOf(x,v))?.name,a&&a.r?rName(roomById(a.r)):''].join(' '));
      if(!q||hit(txt,q))n++;else e.classList.add('sdim')})}
  $('#sqn').textContent=q?`${fa(n)} از ${fa(tot)}`:''}
{const box=$('#srch');if(box){const inp=$('#sq');
  $('#sbtn').addEventListener('click',()=>{const o=box.classList.toggle('open');if(o)setTimeout(()=>inp.focus(),30);else{SQ[page]='';inp.value='';applySearch()}});
  inp.addEventListener('input',()=>{SQ[page]=inp.value;applySearch()});
  inp.addEventListener('keydown',e=>{if(e.key==='Escape'){e.stopPropagation();SQ[page]='';inp.value='';box.classList.remove('open');applySearch();inp.blur()}});
  document.addEventListener('keydown',e=>{if((e.ctrlKey||e.metaKey)&&e.key.toLowerCase()==='f'&&page in SPH&&!$('#mask').classList.contains('on')){e.preventDefault();box.classList.add('open');inp.focus();inp.select()}})}}

const typeOpts=v=>S.settings.roomTypes.map(t=>`<option ${t===v?'selected':''}>${esc(t)}</option>`).join('');
const profOpts=(v,empty='— استاد —',list=S.profs)=>`<option value="">${empty}</option>`+list.map(p=>`<option value="${p.id}" ${p.id===v?'selected':''}>${esc(p.name||'بی‌نام')}</option>`).join('');
const priOpts=v=>[1,2,3,4,5].map(n=>`<option value="${n}" ${num(v||1)===n?'selected':''}>${fa(n)}</option>`).join('');
function avStat(e){if(hasPats(e)){const r=e.pats.map(pt=>avStat({na:pt.na}));return r.reduce((a,b)=>b[0]>a[0]?b:a)}const tot=days().length*slots().filter(s=>!s.brk).length;const na=new Set(e.na||[]);let av=0;days().forEach(d=>slots().forEach((s,i)=>{if(!s.brk&&!na.has(d+'-'+i))av++}));return[av,tot]}
function avBtn(kind,e){const[a,t]=avStat(e);return`<span class="av" data-act="avail" data-kind="${kind}" data-id="${e.id}"><span class="bar"><i style="width:${t?a/t*100:0}%"></i></span>${fa(a)} از ${fa(t)}${kind==='prof'&&hasPats(e)?` · ${fa(e.pats.length)} الگو`:''}</span>`}
// which pattern each teacher uses in a schedule, as short HTML lines
function patSummary(V){const PC=patChoice(V);const L=S.profs.filter(hasPats).map(p=>`<b>${esc(p.name)}</b>: ${patLbl(p,PC[p.id]??0)}`);return L.length?`<div class="patsum">الگوی انتخاب‌شده — ${L.join('، ')}</div>`:''}

// ---- settings
function pSettings(){const st=S.settings;const imp=st.relax.slice().reverse();
  return ph('۰۱ — پایه','تنظیمات','روزهای کاری، مشخصات ترم، قوانین و بازه‌های زمانی. همه‌ی بخش‌های بعد روی همین شبکه ساخته می‌شوند.')+
  `<div class="cols three">
   <div class="card days-card"><h3>روزهای کاری</h3><p class="hint">روزهایی که دانشکده کلاس برگزار می‌کند.</p>
     <div class="dgrid">${DN.slice(0,6).map((d,i)=>`<span class="dtile ${st.days.includes(i)?'on':''}" data-act="day" data-i="${i}">${d}</span>`).join('')}</div></div>
   <div class="card term-card"><h3>مشخصات ترم</h3><p class="hint">در سربرگ همه‌ی خروجی‌ها می‌آید: چاپ، PDF، اکسل و لیست دانشجو.</p>${(()=>{const t=term();return`
     <div class="tgrid">
      <label class="field" style="grid-column:1/-1">نام دانشکده<input value="${esc(t.fac)}" placeholder="مثلاً دانشکده‌ی معماری" data-ent="term" data-f="fac"></label>
      <label class="field">نیمسال<select data-ent="term" data-f="sem">${['اول','دوم','تابستان'].map(x=>`<option ${x===t.sem?'selected':''}>${x}</option>`).join('')}</select></label>
      <label class="field">سال تحصیلی<input value="${esc(fa(t.year))}" placeholder="۱۴۰۵–۱۴۰۶" data-ent="term" data-f="year"></label>
      <label class="field" style="grid-column:1/-1">شروع کلاس‌ها<input value="${esc(fa(t.start))}" placeholder="مثلاً ۱۴۰۵/۰۷/۰۵ — اختیاری" data-ent="term" data-f="start"></label>
     </div>
     <div class="tprev"><span>پیش‌نمایش سربرگ</span><b>${esc(termLine(true))}</b></div>`})()}</div>
   <div class="card"><h3>سلسله‌مراتب قوانین</h3><p class="hint">بالاترین، مهم‌ترین است. قانون «قطعی» هیچ‌وقت شکسته نمی‌شود؛ بقیه اگر لازم شد، از پایین به بالا کوتاه می‌آیند.</p>
     <ol class="rules">
       <li class="lockd"><b>بدون تداخل</b><span>استاد، گروه، کلاس</span><span class="rtag">همیشه قطعی</span></li>
       ${imp.map((k,i)=>{const h=(st.hard||[]).includes(k);return`<li class="${h?'hard':''}"><b>${RULES[k]}</b>${k==='ppat'||k==='pdiv'||k==='pmust'?'<span class="rtag">ترجیح</span>':`<button class="rtog ${h?'on':''}" data-act="hardtog" data-k="${k}">${h?'قطعی':'قابل انعطاف'}</button>`}<span class="mv"><button class="x" data-act="rule" data-i="${i}" data-dir="-1" ${i?'':'disabled'}>↑</button><button class="x" data-act="rule" data-i="${i}" data-dir="1" ${i<imp.length-1?'':'disabled'}>↓</button></span></li>`}).join('')}
     </ol></div>

  </div>
  <div class="card fac-card" style="margin-top:18px"><h3>دانشکده‌ها <span class="k">${fa(facList().length)}</span></h3><p class="hint">برای نمایش و فیلتر: هر کلاس و هر ورودی می‌تواند مال یکی از این دانشکده‌ها باشد. روی چیدمان برنامه اثری ندارد. وقتی بیش از یک دانشکده تعریف شود، نام کوتاه دانشکده کنار نام کلاس در خروجی و چاپ هم می‌آید.</p>
   <div class="chips">${facList().map((f,i)=>{const nr=S.rooms.filter(r=>r.fac===f).length,nc=S.cohorts.filter(c=>c.fac===f).length;return`<span class="chip on" style="cursor:default">${esc(f)} <span style="opacity:.75;font-size:12px">${fa(nr)} کلاس · ${fa(nc)} ورودی</span><button class="x" data-act="delfac" data-i="${i}" title="حذف از لیست">×</button></span>`}).join('')||'<span class="hint" style="margin:0">هنوز دانشکده‌ای تعریف نشده.</span>'}</div>
   <div class="row" style="margin-top:12px"><input id="newfac" placeholder="مثلاً دانشکده‌ی معماری" style="flex:1;max-width:360px"><button class="btn sm" data-act="addfac">+ افزودن دانشکده</button></div></div>
  <div class="card" style="margin-top:18px"><h3>بازه‌های زمانی <span class="k">${fa(st.slots.length)} بازه</span></h3><p class="hint">ساعت‌های ثابت دانشکده. در بازه‌ی «استراحت» کلاس تعطیل است: کلاسی که به آن برسد، بعد از استراحت ادامه پیدا می‌کند. استراحت پرت حساب نمی‌شود.</p>
   <div class="row" style="margin-bottom:12px"><button class="btn sm" data-act="resetslots">بازگردانی ساعت‌های ثابت دانشکده</button></div>
   <table class="t"><tr><th style="width:40px">#</th><th>شروع</th><th>پایان</th><th>استراحت</th><th></th></tr>
   ${st.slots.map((s,i)=>`<tr><td style="color:var(--mute);font-weight:700">${fa(i+1)}</td><td><input class="time" value="${s.start}" data-ent="slot" data-id="${i}" data-f="start"></td><td><input class="time" value="${s.end}" data-ent="slot" data-id="${i}" data-f="end"></td><td><button class="tog ${s.brk?'on':''}" data-act="brk" data-i="${i}"></button></td><td class="act"><button class="x" data-act="delslot" data-i="${i}">×</button></td></tr>`).join('')}
   </table><button class="btn sm" data-act="addslot" style="margin-top:10px">+ افزودن بازه</button></div>`}

// ---- profs
const kindOfName=n=>{for(const c of S.cohorts)for(const co of c.courses)if(cname(co.name)===cname(n))return co.kind==='عملی'?'kp':'kt';return'kt'};
const avaCls=s=>{let h=0;for(const ch of String(s))h=(h*31+ch.charCodeAt(0))>>>0;return'c'+(h%6)};
const ava=p=>`<span class="ava ${avaCls(p.id||p.name)}" title="${esc(p.name)}">${esc((String(p.name).trim()[0]||'?'))}</span>`;
function lvlHTML(v,max,txt,over){const p=max?Math.min(1,v/max):0;const k=over?'r':p>=.75?'a':'g';return`<span class="lvl ${k}"><span class="bar"><i style="width:${(p*100).toFixed(0)}%"></i></span>${txt}</span>`}
function profDays(){const v=activeV(),out={};if(!v)return out;sessions().forEach(x=>{const p=pidOf(x,v),a=v.assign[x.sid];if(p&&a&&a.d!=null)(out[p]||(out[p]=new Set)).add(a.d)});return out}
function profLoad(){const v=activeV(),out={};if(!v)return null;sessions().forEach(x=>{const p=pidOf(x,v);if(p&&v.assign[x.sid])out[p]=(out[p]||0)+x.h});return out}
function teachEditor(p){const names=allCourseNames();return`<div class="teach">${(p.teach||[]).map((t,i)=>`<div class="te">
    <select data-ent="teach" data-id="${p.id}" data-i="${i}" data-f="name"><option value="">— درس —</option>${[...new Set([...names,t.name].filter(Boolean))].map(n=>`<option ${n===t.name?'selected':''}>${esc(n)}</option>`).join('')}</select>
    <label>اولویت<select data-ent="teach" data-id="${p.id}" data-i="${i}" data-f="pri" data-num>${priOpts(t.pri)}</select></label>
    <label>حداکثر بخش<input type="number" min="0" value="${num(t.max)||''}" placeholder="∞" data-ent="teach" data-id="${p.id}" data-i="${i}" data-f="max" data-num></label>
    <button class="x" data-act="delteach" data-id="${p.id}" data-i="${i}">×</button></div>`).join('')}
  <button class="btn sm" data-act="addteach" data-id="${p.id}">+ درس</button><span class="hint" style="margin:0 8px">اولویت ۱ = بهترین. حداکثر بخش خالی = بدون سقف.</span>
  ${limEditor(p)}</div>`}
function limEditor(p){const tn=[...new Set((p.teach||[]).map(t=>t.name).filter(Boolean))];const L=p.lims||[];
  return`<div class="lims"><div class="sub" style="margin:14px 0 6px">سقف تعداد درس — مثلاً از بین این سه درس حداکثر یکی (برنامه انتخاب می‌کند کدام)</div>
  ${L.map((l,i)=>{const sel=(l.names||[]).filter(n=>tn.includes(n));return`<div class="lim"><span>حداکثر</span><input type="number" min="0" value="${num(l.max)}" data-ent="lim" data-id="${p.id}" data-i="${i}" data-f="max" data-num style="width:64px"><span>درس از بین:</span>
    <span class="chips">${tn.map(n=>`<span class="chip ${sel.includes(n)?'on':''}" data-act="limtog" data-id="${p.id}" data-i="${i}" data-n="${esc(n)}">${esc(n)}</span>`).join('')||'<span class="hint" style="margin:0">اول درس‌های این استاد را اضافه کنید.</span>'}</span>
    ${sel.length&&sel.length<=num(l.max)?`<span class="hint" style="margin:0;color:var(--warn-t)">بی‌اثر است: فقط ${fa(sel.length)} درس انتخاب شده.</span>`:''}
    <button class="x" data-act="dellim" data-id="${p.id}" data-i="${i}">×</button></div>`}).join('')}
  <button class="btn sm" data-act="addlim" data-id="${p.id}" ${tn.length>1?'':'disabled'}>+ سقف تعداد درس</button></div>`}
function pProfs(){const load=profLoad(),pdays=profDays(),mxL=load?Math.max(1,...Object.values(load)):1;
  return ph('۰۳ — آدم‌ها','استادها','زمان در دسترس، سقف‌ها و درس‌هایی که هر استاد می‌تواند بدهد (با اولویت ۱ تا ۵). برنامه از بین استادهای هر درس انتخاب می‌کند.',`<button class="btn pri" data-act="addprof">+ استاد جدید</button>`)+
  (S.profs.length?`<div class="card"><table class="t profs"><tr><th>نام</th><th>سقف روز</th><th>سقف H روزانه</th><th title="مجموع گروه‌هایی که این استاد در همه‌ی درس‌ها می‌گیرد؛ ۰ = بدون سقف">سقف کل کد</th><th title="استاد اجباری باید کد بگیرد؛ «حداقل کد» خالی = هر چقدر دسترسی و سقف‌ها اجازه بدهد">اجباری / حداقل کد</th><th>زمان در دسترس</th><th>دروس</th><th>بار تدریس</th><th></th></tr>
  ${S.profs.map(p=>`<tr><td><span class="pn-w">${ava(p)}<input value="${esc(p.name)}" data-ent="prof" data-id="${p.id}" data-f="name"></span></td><td class="num"><input type="number" min="0" value="${p.maxDays}" data-ent="prof" data-id="${p.id}" data-f="maxDays" data-num></td>
   <td class="num"><input type="number" min="0" value="${p.maxH||0}" data-ent="prof" data-id="${p.id}" data-f="maxH" data-num></td>
   <td class="num"><input type="number" min="0" value="${num(p.maxK)||0}" data-ent="prof" data-id="${p.id}" data-f="maxK" data-num></td>
   <td class="mustc"><label><input type="checkbox" data-act="pmusttog" data-id="${p.id}" ${p.must?'checked':''}><span>اجباری</span></label>${p.must?`<input type="number" min="0" placeholder="حداقل" value="${num(p.minK)||''}" data-ent="prof" data-id="${p.id}" data-f="minK" data-num title="حداقل کد؛ خالی = هر چقدر بشود">`:''}</td>
   <td style="width:150px">${avBtn('prof',p)}</td>
   <td><span class="tsum" data-act="toggleprof" data-id="${p.id}">${(p.teach||[]).length?(p.teach||[]).slice(0,3).map(t=>`<span class="tag ${kindOfName(t.name)}">${esc(t.name)} <b>${fa(t.pri||1)}</b></span>`).join('')+((p.teach||[]).length>3?`<span class="tag">+${fa(p.teach.length-3)}</span>`:''):'<span class="tag" style="border-style:dashed">بدون درس</span>'} <span class="caret">${openProf.has(p.id)?'▴':'▾'}</span></span></td>
   <td style="width:150px">${load?lvlHTML(load[p.id]||0,mxL,fa(load[p.id]||0)+'H',num(p.maxDays)&&(pdays[p.id]||new Set).size>num(p.maxDays)):'—'}</td><td class="act"><button class="x" data-act="del" data-kind="prof" data-id="${p.id}">×</button></td></tr>
   ${openProf.has(p.id)?`<tr class="sub"><td colspan="9">${teachEditor(p)}</td></tr>`:''}`).join('')}</table>
  <p class="hint" style="margin:10px 0 0">سقف ۰ یعنی بدون محدودیت. «بار تدریس» از نسخه‌ی فعال برنامه محاسبه می‌شود.</p></div>`
  :`<div class="empty"><b>هنوز استادی تعریف نشده</b>استادها را اضافه کنید یا فایل اکسل را وارد کنید.</div>`)}

// ---- cohorts (courses + optional locks)
const GAPS={diff:'روز متفاوت',gap1:'حداقل یک روز فاصله',soft:'ترجیحاً فاصله‌دار'};
let openCrs=new Set();
const PRI_T=['','بهترین','خوب','معمولی','کم','آخرین'];
function courseCard(c,co){const op=openCrs.has(co.id),ses=Math.max(1,num(co.ses)||1);
  const lim=[(co.days||[]).length?'روز':'',(co.from!==''&&co.from!=null)||(co.to!==''&&co.to!=null)?'ساعت':'',co.room?'کلاس ثابت':''].filter(Boolean);
  const sl=slots(),opt=(v,first,end)=>`<option value="">${first}</option>`+sl.map((s,i)=>s.brk?'':`<option value="${i}" ${String(v)===String(i)?'selected':''}>${fa(end?s.end:s.start)}</option>`).join('');
  return`<div class="crs ${co.kind==='عملی'?'kp':'kt'} ${op?'open':''}">
   <div class="crs-h">
     <label class="field code">کد درس<input value="${esc(co.code||'')}" placeholder="—" data-ent="course" data-cid="${c.id}" data-id="${co.id}" data-f="code"></label>
     <label class="field" style="flex:1;min-width:220px">نام درس<input class="cname" value="${esc(co.name)}" data-ent="course" data-cid="${c.id}" data-id="${co.id}" data-f="name"></label>
     <div class="crs-tags"><span class="ktag ${co.kind==='عملی'?'p':'t'}">${kindLbl(co)}</span><span class="tag">${fa(ses)} جلسه × ${fa(num(co.h)||1)}H</span><span class="tag">${esc(co.type||'—')}</span>${co.req?`<span class="rq ${co.req==='اجباری'?'m':'o'}">${co.req}</span>`:''}${unitTxt(co).length?`<span class="tag">${unitTxt(co).join(' + ')} واحد</span>`:''}${lim.length?`<span class="tag lim">محدودیت: ${lim.join('، ')}</span>`:''}</div>
     <button class="btn sm more" data-act="togcrs" data-id="${co.id}">${op?'بستن':'تنظیمات بیشتر'}</button>
     <button class="x" data-act="delcourse" data-cid="${c.id}" data-id="${co.id}" title="حذف درس">×</button></div>
   ${courseProfs(c,co)}
   ${op?`<div class="crs-more">
     <div class="grpl">مشخصات</div>
     <div class="crs-r">
       <label class="field">نوع درس<select data-ent="course" data-cid="${c.id}" data-id="${co.id}" data-f="kind"><option value="نظری" ${co.kind!=='عملی'?'selected':''}>نظری</option><option value="عملی" ${co.kind==='عملی'?'selected':''}>عملی</option></select></label>
       ${co.kind==='عملی'?`<label class="field">گروه نصف شود؟<select data-ent="course" data-cid="${c.id}" data-id="${co.id}" data-f="split"><option value="1" ${co.split!==false?'selected':''}>بله — ۲ استاد، هر کدام نصف گروه</option><option value="0" ${co.split===false?'selected':''}>نه — ۱ استاد برای کل گروه</option></select></label>`:''}
       <label class="field">جلسه در هفته<input type="number" min="1" max="5" value="${ses}" data-ent="course" data-cid="${c.id}" data-id="${co.id}" data-f="ses" data-num></label>
       <label class="field">H هر جلسه<input type="number" min="1" value="${co.h}" data-ent="course" data-cid="${c.id}" data-id="${co.id}" data-f="h" data-num>${unitHrs(co)>0&&Math.max(1,num(co.ses)||1)*num(co.h)!==unitHrs(co)?`<span class="mini" style="color:var(--warn-t)">طبق واحدها ${fa(unitHrs(co))}H در هفته است</span>`:''}</label>
       <label class="field">نوع کلاس<select data-ent="course" data-cid="${c.id}" data-id="${co.id}" data-f="type">${typeOpts(co.type)}</select></label>
       <label class="field">اجباری / اختیاری<select data-ent="course" data-cid="${c.id}" data-id="${co.id}" data-f="req"><option value="">—</option><option ${co.req==='اجباری'?'selected':''}>اجباری</option><option ${co.req==='اختیاری'?'selected':''}>اختیاری</option></select></label>
       <label class="field">واحد نظری<input type="number" min="0" step="0.5" value="${num(co.uT)||''}" placeholder="۰" data-ent="course" data-cid="${c.id}" data-id="${co.id}" data-f="uT" data-num></label>
       <label class="field">واحد عملی<input type="number" min="0" step="0.5" value="${num(co.uP)||''}" placeholder="۰" data-ent="course" data-cid="${c.id}" data-id="${co.id}" data-f="uP" data-num></label>
       <label class="field">فاصله‌ی جلسه‌ها<select data-ent="course" data-cid="${c.id}" data-id="${co.id}" data-f="gap" ${ses>1?'':'disabled'}>${Object.entries(GAPS).map(([k,t])=>`<option value="${k}" ${co.gap===k?'selected':''}>${t}</option>`).join('')}</select></label></div>
     <div class="grpl">محدودیت‌ها <span>اختیاری — برنامه فقط در این چارچوب می‌چیند</span></div>
     <div class="crs-r">
       <div class="field">روزهای مجاز <span class="mini">هیچ‌کدام = همه‌ی روزها</span><div class="chips">${days().map(d=>`<span class="chip sm ${(co.days||[]).includes(d)?'on':''}" data-act="cday" data-cid="${c.id}" data-id="${co.id}" data-d="${d}">${DN[d]}</span>`).join('')}</div></div>
       <label class="field">زودترین شروع<select data-ent="course" data-cid="${c.id}" data-id="${co.id}" data-f="from">${opt(co.from,'— آزاد —')}</select></label>
       <label class="field">دیرترین پایان<select data-ent="course" data-cid="${c.id}" data-id="${co.id}" data-f="to">${opt(co.to,'— آزاد —',1)}</select></label>
       <label class="field">کلاس ثابت<select data-ent="course" data-cid="${c.id}" data-id="${co.id}" data-f="room"><option value="">— هر کلاس مناسب —</option>${S.rooms.filter(r=>allowed(co.type).includes(r.type)).map(r=>`<option value="${r.id}" ${co.room===r.id?'selected':''}>${esc(rName(r))}</option>`).join('')}</select></label></div>
   </div>`:''}</div>`}
function courseProfs(c,co){const el=eligOf(co.name),need=c.groups.reduce((a,g)=>a+needOf(co,g),0);
  const capT=el.reduce((a,e)=>a+(num(e.t.max)>0?num(e.t.max):Infinity),0);const ok=el.length&&capT>=need;
  return`<div class="crs-p"><div class="pl"><span class="st ${ok?'ok':'err'}">${ok?'استاد کافی':'استاد کم است'}</span><span>${fa(el.length)} استاد، نیاز ${fa(need)} بخش${capT!==Infinity&&el.length?`، ظرفیت ${fa(capT)}`:''}</span></div>
   <div class="pchips">${el.map(e=>{const pr=num(e.t.pri)||1;return`<span class="pchip pr${pr}">${ava(e.p)}<span class="pn">${esc(e.p.name)}</span>
     <label class="mf">اولویت<select data-ent="teachc" data-id="${e.p.id}" data-name="${esc(e.t.name)}" data-f="pri" data-num>${priOpts(e.t.pri)}</select></label>
     <label class="mf">حداکثر بخش<input type="number" min="0" placeholder="∞" value="${num(e.t.max)||''}" data-ent="teachc" data-id="${e.p.id}" data-name="${esc(e.t.name)}" data-f="max" data-num></label>
     <button class="x" data-act="untach" data-id="${e.p.id}" data-name="${esc(e.t.name)}">×</button></span>`}).join('')}
      <select class="addp" data-act="addcp" data-name="${esc(co.name)}">${profOpts('','+ افزودن استاد',S.profs.filter(p=>!el.some(e=>e.p.id===p.id)))}</select></div></div>`}
function lockSection(c){const tl=S.locks.filter(l=>l.kind==='time'&&l.cid===c.id),rl=S.locks.filter(l=>l.kind==='room'&&l.cid===c.id),pl=S.locks.filter(l=>l.kind==='prof'&&l.cid===c.id);const open=openLocks.has(c.id)||tl.length+rl.length+pl.length>0;
  const dOpts=v=>days().map(d=>`<option value="${d}" ${d===num(v)?'selected':''}>${DN[d]}</option>`).join(''),sOpts=v=>slots().map((s,j)=>s.brk?'':`<option value="${j}" ${j===num(v)?'selected':''}>${fa(s.start)}</option>`).join('');
  const eligP=co=>co?eligOf(co.name).map(e=>e.p):[];
  const cOpts=v=>c.courses.map(co=>`<option value="${co.id}" ${co.id===v?'selected':''}>${esc(co.name)}</option>`).join('');
  const rOpts=(v,co,empty)=>`<option value="">${empty}</option>`+S.rooms.filter(r=>!co||allowed(co.type).includes(r.type)).map(r=>`<option value="${r.id}" ${r.id===v?'selected':''}>${esc(r.name)}</option>`).join('');
  return`<details class="locks" ${open?'open':''} data-cid="${c.id}"><summary>قفل‌ها (اختیاری) <span class="k">${fa(tl.length+rl.length+pl.length)}</span></summary>
   <div class="sub" style="margin-top:6px">قفل زمان — درس یک گروه همیشه در این روز و ساعت</div>
   ${tl.length?`<table class="t">${tl.map(l=>{const co=c.courses.find(x=>x.id===l.coid);const i=S.locks.indexOf(l);return`<tr>
     <td><select data-ent="lock" data-id="${i}" data-f="coid">${cOpts(l.coid)}</select></td>
     <td style="width:110px"><select data-ent="lock" data-id="${i}" data-f="gid">${c.groups.map(g=>`<option value="${g.id}" ${g.id===l.gid?'selected':''}>گروه ${esc(g.name)}</option>`).join('')}</select></td>
     <td style="width:100px"><select data-ent="lock" data-id="${i}" data-f="j" data-num>${Array.from({length:Math.max(1,num(co?.ses)||1)},(_,j)=>`<option value="${j}" ${j===num(l.j)?'selected':''}>جلسه ${fa(j+1)}</option>`).join('')}</select></td>
     <td style="width:120px"><select data-ent="lock" data-id="${i}" data-f="d" data-num>${days().map(d=>`<option value="${d}" ${d===num(l.d)?'selected':''}>${DN[d]}</option>`).join('')}</select></td>
     <td style="width:120px"><select data-ent="lock" data-id="${i}" data-f="s"><option value="" ${anyS(l)?'selected':''}>— هر ساعت —</option>${slots().map((s,j)=>s.brk?'':`<option value="${j}" ${!anyS(l)&&j===num(l.s)?'selected':''}>${fa(s.start)}</option>`).join('')}</select></td>
     <td style="width:150px"><select data-ent="lock" data-id="${i}" data-f="room">${rOpts(l.room,co,'— هر کلاس —')}</select></td>
     ${co&&needOf(co)>1?`<td style="width:120px"><select data-ent="lock" data-id="${i}" data-f="kl"><option value="" ${l.kl==null||l.kl===''?'selected':''}>هر دو نیمه</option><option value="0" ${l.kl!=null&&l.kl!==''&&num(l.kl)===0?'selected':''}>نیمه‌ی ۱</option><option value="1" ${num(l.kl)===1?'selected':''}>نیمه‌ی ۲</option></select></td>`:''}
     <td style="width:170px"><select data-ent="lock" data-id="${i}" data-f="pid">${profOpts(l.pid||'','— هر استاد —',eligP(co))}</select></td>
     <td class="act"><button class="x" data-act="dellock" data-i="${i}">×</button></td></tr>`}).join('')}</table>`:''}
   <button class="btn sm" data-act="addtlock" data-cid="${c.id}" ${c.courses.length&&c.groups.length?'':'disabled'}>+ قفل زمان</button>
   <div class="sub">قفل کلاس — درس (یا یک استادِ آن درس) همیشه در این کلاس</div>
   ${rl.length?`<table class="t">${rl.map(l=>{const co=c.courses.find(x=>x.id===l.coid);const i=S.locks.indexOf(l);return`<tr>
     <td><select data-ent="lock" data-id="${i}" data-f="coid">${cOpts(l.coid)}</select></td>
     <td style="width:200px"><select data-ent="lock" data-id="${i}" data-f="pid">${profOpts(l.pid,'— همه‌ی استادها —',co?eligOf(co.name).map(e=>e.p):[])}</select></td>
     <td style="width:180px"><select data-ent="lock" data-id="${i}" data-f="room">${rOpts(l.room,co,'— کلاس —')}</select></td>
     <td class="act"><button class="x" data-act="dellock" data-i="${i}">×</button></td></tr>`}).join('')}</table>`:''}
   <button class="btn sm" data-act="addrlock" data-cid="${c.id}" ${c.courses.length&&S.rooms.length?'':'disabled'}>+ قفل کلاس</button>
   <div class="sub">قفل استاد — این استاد این درس را فقط در این روز و ساعت می‌گوید (برنامه گروهش را انتخاب می‌کند؛ برای چند زمان، چند ردیف بزنید)</div>
   ${pl.length?`<table class="t">${pl.map(l=>{const co=c.courses.find(x=>x.id===l.coid);const i=S.locks.indexOf(l);return`<tr>
     <td><select data-ent="lock" data-id="${i}" data-f="coid">${cOpts(l.coid)}</select></td>
     <td style="width:190px"><select data-ent="lock" data-id="${i}" data-f="pid">${profOpts(l.pid||'','— استاد —',eligP(co))}</select></td>
     <td style="width:120px"><select data-ent="lock" data-id="${i}" data-f="d" data-num>${dOpts(l.d)}</select></td>
     <td style="width:120px"><select data-ent="lock" data-id="${i}" data-f="s"><option value="" ${anyS(l)?'selected':''}>— هر ساعت —</option>${sOpts(anyS(l)?-1:l.s)}</select></td>
     <td class="act"><button class="x" data-act="dellock" data-i="${i}">×</button></td></tr>`}).join('')}</table>`:''}
   <button class="btn sm" data-act="addplock" data-cid="${c.id}" ${c.courses.length&&S.profs.length?'':'disabled'}>+ قفل استاد</button></details>`}
function pCohorts(){return ph('۰۴ — برنامه‌ی آموزشی','ورودی‌ها و دروس','درس نظری: یک استاد برای هر گروه. درس عملی: دو استاد برای هر گروه، هر کدام با نصف گروه، و دانشجو یکی را انتخاب می‌کند (اگر «گروه نصف شود» خاموش باشد، یک استاد برای کل گروه). برنامه از بین استادهای هر درس، بهترین‌ها را با توجه به اولویت و زمانشان انتخاب می‌کند.',`${S.cohorts.length>1?`<button class="btn ${cohSort?'pri':''}" data-act="cohsort">${cohSort?'باز کردن همه':'جمع کردن و مرتب‌سازی'}</button>`:''}<button class="btn pri" data-act="addcoh">+ ورودی جدید</button>`)+
  (cohSort?cohSortHTML():lvlBar()+(S.cohorts.length?S.cohorts.filter(c=>cohLvl==='all'||(c.lvl||'')===cohLvl).map(c=>`<div class="coh">
   <div class="coh-h"><label class="field name">ورودی / ترم<input value="${esc(c.name)}" data-ent="cohort" data-id="${c.id}" data-f="name"></label>
     <div class="field">روزهای مجاز<span class="cdays">${days().map(d=>`<span class="chip ${(c.days||[]).includes(d)?'on':''}" data-act="cohday" data-id="${c.id}" data-d="${d}">${DN[d]}</span>`).join('')}</span><small class="hint" style="margin:0">${(c.days||[]).filter(d=>days().includes(d)).length?'فقط همین روزها':'هیچ‌کدام = همه‌ی روزها'}</small></div>
     <label class="field">مقطع<select data-ent="cohort" data-id="${c.id}" data-f="lvl" style="min-width:150px"><option value="" ${c.lvl?'':'selected'}>—</option>${LVLS.map(v=>`<option ${c.lvl===v?'selected':''}>${v}</option>`).join('')}</select></label>
     ${facList().length?`<label class="field">دانشکده<select data-ent="cohort" data-id="${c.id}" data-f="fac" style="min-width:160px">${facOpts(c.fac)}</select></label>`:''}
     <label class="field">حداکثر روز در هفته<input type="number" min="0" value="${c.maxDays}" data-ent="cohort" data-id="${c.id}" data-f="maxDays" data-num style="width:120px"></label>
     <span style="flex:1"></span><span style="color:var(--mute);font-size:12px">${fa(c.groups.length)} گروه، ${fa(c.courses.length)} درس، ${fa(c.courses.reduce((a,x)=>a+num(x.h)*Math.max(1,num(x.ses)),0))}H در هفته برای هر گروه</span>
     <button class="x" data-act="del" data-kind="cohort" data-id="${c.id}" title="حذف ورودی">×</button></div>
   <div class="coh-b">
     <div class="sub" style="margin-top:0">گروه‌ها و تعداد دانشجو</div>
     <div class="row">${c.groups.map((g,k)=>`<span class="grp"><input class="gn" value="${esc(g.name)}" data-ent="group" data-cid="${c.id}" data-id="${g.id}" data-f="name"><input type="number" value="${g.size}" data-ent="group" data-cid="${c.id}" data-id="${g.id}" data-f="size" data-num title="تعداد دانشجو"><span style="font-size:11px;color:var(--mute)">نفر</span><button class="x" data-act="delgrp" data-cid="${c.id}" data-k="${k}">×</button></span>`).join('')}
       <button class="btn sm" data-act="addgrp" data-cid="${c.id}">+ گروه</button></div>
     <div class="sub">دروس</div>
     ${c.courses.map(co=>courseCard(c,co)).join('')}
     <button class="btn sm" data-act="addcourse" data-cid="${c.id}" style="margin-top:10px">+ درس</button>
     ${lockSection(c)}
   </div></div>`).join('')
  :`<div class="empty"><b>هنوز ورودی‌ای تعریف نشده</b>مثلاً «ترم ۳» با ۴ گروه. یا فایل اکسل فعلی‌تان را از «ورود اکسل» وارد کنید.</div>`))}
// compact list of terms: drag (or ↑ ↓) to set their order
function cohSortHTML(){return`<div class="card cohsort"><p class="hint" style="margin:0 0 12px">ردیف‌ها را بکشید یا با ↑ ↓ جابه‌جا کنید. همین ترتیب در همه‌جا (خروجی، چاپ، اکسل) استفاده می‌شود.</p>
  <ol class="csl">${S.cohorts.map((c,i)=>`<li draggable="true" data-ci="${i}"><span class="grip" title="بکشید">⠿</span><b>${esc(c.name)}</b>${c.lvl?`<span class="tag">${esc(c.lvl)}</span>`:''}<span class="hint" style="margin:0">${fa(c.groups.length)} گروه · ${fa(c.courses.length)} درس</span><span style="flex:1"></span>
   <button class="x" data-act="cmove" data-i="${i}" data-dir="-1" ${i?'':'disabled'}>↑</button><button class="x" data-act="cmove" data-i="${i}" data-dir="1" ${i<S.cohorts.length-1?'':'disabled'}>↓</button></li>`).join('')}</ol></div>`}
document.addEventListener('dragstart',e=>{const li=e.target.closest&&e.target.closest('.csl li');if(li){e.dataTransfer.setData('text/plain',li.dataset.ci);li.classList.add('drag')}});
document.addEventListener('dragover',e=>{const li=e.target.closest&&e.target.closest('.csl li');if(li){e.preventDefault();document.querySelectorAll('.csl li.over').forEach(x=>x.classList.remove('over'));li.classList.add('over')}});
document.addEventListener('drop',e=>{const li=e.target.closest&&e.target.closest('.csl li');if(!li)return;e.preventDefault();const a=+e.dataTransfer.getData('text/plain'),b=+li.dataset.ci;if(isNaN(a)||a===b)return;const[c]=S.cohorts.splice(a,1);S.cohorts.splice(b,0,c);save();render()});
document.addEventListener('dragend',()=>document.querySelectorAll('.csl li').forEach(x=>x.classList.remove('drag','over')));

// ---- solve
function pSolve(){const{issues}=buildProblem();const nS=sessions().length;
  const A=S.versions.map(v=>[v,analyze(v)]);const v=activeV();const shownLog=running?null:(v&&v.log&&v.log.length?v.log:null);
  return ph('۰۵ — موتور','تولید برنامه','موتور استاد هر بخش، زمان و کلاس هر جلسه را با هم می‌چیند. زمانش را خودش تعیین می‌کند: وقتی دیگر بهتر نشود، تمام می‌کند.')+
  `<div class="card runcard"><div class="solve-top"><h3 style="font-size:18px;margin:0">${fa(nS)} جلسه، ${fa(S.rooms.length)} کلاس، ${fa(S.profs.length)} استاد</h3>
     ${running&&running.exact?`<button class="btn exenough" data-act="exenough">همین کافی است</button>`:`<button class="btn pri big" id="gen" data-act="gen" ${nS&&!running?'':'disabled'}>${running?'در حال کار…':S.versions.length?'تولید نسخه‌ی جدید':'تولید برنامه'}</button>`}</div>
     ${running&&running.exact?`<div id="exbox" class="exbox">${exStepsHTML(running)}</div>`:''}
     ${!running?`<label class="row" style="gap:8px;align-items:center;margin:10px 0 0;font-size:13px;color:var(--ink2);cursor:pointer"><input type="checkbox" data-act="virttog" ${S.settings.virtRooms!==false?'checked':''}><span>اول زمان و استاد؛ اگر کلاس کم آمد، جلسه به «کلاس کمبود» برود و آخر کار گزارش کمبود کلاس بیاید</span></label>`:''}
     ${!running&&S.settings.engine!=='fast'?`<div class="row" style="gap:8px;align-items:center;margin:10px 0 0;font-size:13px;color:var(--ink2)"><span>مهلت پله‌ی صفر</span><input type="number" min="1" max="120" value="${placeMin()}" data-ent="defs" data-f="placeMin" data-num style="width:70px"><span>دقیقه — بعد از آن با بهترین برنامه‌ی پیداشده به پله‌ی بعد می‌رود</span></div>`:''}
     ${!running&&S.settings.engine!=='fast'?`<div class="row" style="gap:8px;align-items:center;margin:8px 0 0;font-size:13px;color:var(--ink2)"><span>سقف کل زمان</span><input type="number" min="5" max="240" value="${totMin()}" data-ent="defs" data-f="totalMin" data-num style="width:70px"><span>دقیقه — زمان بین پله‌ها تقسیم می‌شود و سر وقت، بهترین برنامه‌ی تا آن لحظه ذخیره می‌شود</span></div>`:''}
     ${!running&&S.autosave?`<div class="skipbar" style="display:flex;gap:8px;align-items:center;flex-wrap:wrap;margin:10px 0 0;padding:10px 12px"><span style="flex:1;min-width:200px">یک اجرای نیمه‌کاره ذخیره شده (بعد از پله‌ی «${esc(S.autosave.label||'')}»، ${new Date(S.autosave.ts).toLocaleTimeString('fa-IR',{hour:'2-digit',minute:'2-digit'})}). اگر اجرا قطع شد، از همین نسخه بسازید.</span><button class="btn pri" data-act="asrestore">ساختن نسخه از آن</button><button class="btn ghost" data-act="asdrop">حذف</button></div>`:''}
     ${typeof EX_WEBKIT!=='undefined'&&EX_WEBKIT&&!running&&S.settings.engine!=='fast'?`<div class="exwarn">در سافاری موتور پله‌ای و پیش‌نمایش‌ها اجرا نمی‌شوند و فقط جست‌وجوی ساده انجام می‌شود. برای بهترین نتیجه، همین فایل را با Chrome باز کنید.</div>`:''}
     ${running&&running.exact?'':`<div class="prog ${!running&&v?(v.ok===false?'bad':'done'):''}" id="prog"><i style="width:${running?(running.f*100).toFixed(1):(shownLog?100:0)}%"></i></div>
     <div class="runrow"><div class="logline" id="logline">${esc(running?(visLog().slice(-1)[0]||{}).text||'':shownLog?shownLog[shownLog.length-1].text:'آماده')}</div><span id="progt">${running?'':v&&v.el?secTxt(v.el):''}</span></div>`}
     ${v&&v.causes&&v.causes.length&&!running?`<ul class="causes">${v.causes.map(c=>`<li>${esc(c)}</li>`).join('')}</ul>`:''}
     <details class="logdet" id="logdet" ${logOpen?'open':''}><summary>جزئیات</summary><ul class="runlog" id="runlog">${(()=>{const L=running?visLog():shownLog||[],s=Math.max(0,L.length-LOG_N);return L.slice(s).map((l,k)=>`<li data-i="${s+k}" class="${l.state}"><i></i><span>${esc(l.text)}</span></li>`).join('')})()}</ul></details></div>
  <div class="card" ${running?'hidden':''}><h3>تشخیص پیش از اجرا <span class="k">${issues.length?fa(issues.length)+' مورد':''}</span></h3>
   ${issues.length?`<ul class="dx">${issues.map(i=>`<li><span class="lv ${i.lvl}">${i.lvl==='err'?'قطعی':'هشدار'}</span><span>${esc(i.text)}</span></li>`).join('')}</ul>`:`<div class="okmsg"><span class="lv ok">سالم</span>داده‌ها مشکل آشکاری ندارند.</div>`}</div>
  ${A.length&&!running?`<div class="card"><h3>نسخه‌ها و مقایسه</h3><p class="hint">اعداد با داده‌ها و ویرایش‌های فعلی دوباره محاسبه شده‌اند. «اولویت» = مجموع فاصله از اولویت ۱ (کمتر بهتر).</p>
   <table class="t"><tr><th>نسخه</th><th>زمان</th><th>جای‌گذاری</th><th>نقص قطعی</th><th>پرت استاد</th><th>اولویت</th><th>میانگین روز دانشجو</th><th>انعطاف</th><th></th></tr>
   ${A.slice().reverse().map(([v,a])=>`<tr class="${v.id===S.active?'act':''}"><td style="font-weight:800">${esc(v.name)}${v.ok===false?' <span class="tag draft">پیش‌نویس ناقص</span>':''}${v.draft?' <span class="tag">پیش‌نویس</span>':''}${v.final?(a.hard?' <span class="tag draft">نهایی — بعد از ویرایش نقص قطعی دارد</span>':' <span class="tag proof">نهایی</span>'):''}${v.exact&&v.exact.proven?` <span class="tag proof">${v.exact.perfect?'بی‌نقص':'بهترین — ثابت‌شده'}</span>`:''}</td><td style="color:var(--mute);font-size:12px">${fa(new Date(v.ts).toLocaleTimeString('en-GB',{hour:'2-digit',minute:'2-digit'}))}${v.el?'، '+secTxt(v.el):''}</td>
    <td><span class="num ${a.placed<a.total?'w':'g'}">${fa(a.placed)}/${fa(a.total)}</span></td><td><span class="num ${a.hard?'r':'g'}">${fa(a.hard)}</span></td><td><span class="num ${a.m.pgap?'w':''}">${fa(a.m.pgap)}</span></td><td>${fa(a.m.pri)}</td><td>${a.m.ng?fa((a.m.sdays/a.m.ng).toFixed(1)):'—'}</td>
    <td>${(v.relaxed||[]).map(k=>`<span class="tag">${RULES[k]}</span>`).join('')||'—'}</td>
    <td style="white-space:nowrap;text-align:left">${v.id===S.active?'<span class="vact">فعال</span>':`<button class="btn sm vbtn-on" data-act="activate" data-id="${v.id}">فعال کن</button>`}
    <button class="btn sm vbtn-view" data-act="viewv" data-id="${v.id}">مشاهده</button><button class="x" data-act="delv" data-id="${v.id}">×</button></td></tr>`).join('')}</table></div>`:''}`}

// ---- rooms
let roomsMore=false;
function supplyHTML(){const st=S.settings,ss=sessions();
  const rows=st.roomTypes.map(t=>{const sup=S.rooms.filter(r=>r.type===t).reduce((a,r)=>a+avStat(r)[0],0),dem=ss.filter(x=>x.type===t).reduce((a,x)=>a+x.h,0);
    const fbSup=(st.fallback[t]||[]).reduce((a,u)=>a+S.rooms.filter(r=>r.type===u).reduce((b,r)=>b+avStat(r)[0],0),0);return{t,sup,dem,fbSup}}).filter(r=>r.sup||r.dem);
  const max=Math.max(1,...rows.map(r=>Math.max(r.sup,r.dem)));
  return`<div class="supply"><h4>ظرفیت در برابر نیاز</h4><p class="hint">در هفته، به بازه. نوار کم‌رنگ = بازه‌های آزاد کلاس‌های این نوع؛ نوار پر = بازه‌ای که درس‌هایش لازم دارند.</p>
   ${rows.length?rows.map(r=>{const p=r.sup?r.dem/r.sup:(r.dem?9:0);const k=p>1?(r.fbSup&&r.dem<=r.sup+r.fbSup?'w':'r'):p>=.8?'w':'g';
     const msg=p>1?(k==='w'?'کمبود؛ با جایگزین جبران می‌شود':'کمبود؛ کلاس یا جایگزین لازم است'):p>=.8?'تقریباً پر':'جا هست';
     return`<div class="sp ${k}"><div class="sp-h"><b>${esc(r.t)}</b><span>${fa(r.dem)} از ${fa(r.sup)}</span></div>
      <div class="sp-bar"><i class="cap" style="width:${(r.sup/max*100).toFixed(1)}%"></i><i class="need" style="width:${(Math.min(r.dem,max)/max*100).toFixed(1)}%"></i></div><em>${msg}</em></div>`}).join(''):'<div class="hint">هنوز درس یا کلاسی تعریف نشده.</div>'}
  </div>`}
function roomsMoreHTML(){const st=S.settings;
  const nR=t=>S.rooms.filter(r=>r.type===t).length,nC=t=>S.cohorts.reduce((a,c)=>a+c.courses.filter(x=>x.type===t).length,0);
  return`<details class="card more-card" ${roomsMore?'open':''} id="roomsmore"><summary><b>تنظیمات بیشتر</b><span>انواع کلاس و کلاس جایگزین</span></summary>
   <div class="fbx tsplit"><div><h4>انواع کلاس و جایگزین</h4><p class="hint">نوع هر درس تعیین می‌کند در چه کلاسی برگزار شود. درس اول در کلاس هم‌نوع خودش می‌نشیند؛ اگر جا نبود، در کلاس‌های جایگزینِ علامت‌خورده. اولویت همیشه با درس صاحب آن کلاس است.</p>
     <table class="t types"><tr><th>نوع</th><th>کلاس</th><th>درس</th><th>جایگزین وقتی جا نیست</th><th></th></tr>
     ${st.roomTypes.map((t,i)=>{const r=nR(t),c=nC(t);return`<tr><td style="width:120px;font-weight:800">${esc(t)}</td>
       <td style="width:80px"><span class="cnt ${r?'':'z'}">${fa(r)}</span></td><td style="width:80px"><span class="cnt ${c&&!r?'w':c?'':'z'}" ${c&&!r?'title="درس دارد ولی کلاس هم‌نوع ندارد"':''}>${fa(c)}</span></td>
       <td><div class="chips">${st.roomTypes.filter(u=>u!==t).map(u=>`<span class="chip ${(st.fallback[t]||[]).includes(u)?'on':''}" data-act="fb" data-t="${esc(t)}" data-u="${esc(u)}" style="padding:3px 11px;font-size:12.5px">${esc(u)}</span>`).join('')||'<span class="hint" style="margin:0">—</span>'}</div></td>
       <td class="act"><button class="x" data-act="deltype" data-i="${i}" title="حذف نوع">×</button></td></tr>`}).join('')}
     </table>
     <div class="row" style="margin-top:12px"><input id="newtype" placeholder="نوع جدید، مثلاً کارگاه ماکت" style="flex:1"><button class="btn sm" data-act="addtype">+ افزودن نوع</button></div></div>
     ${supplyHTML()}</div>
</details>`}
function pRooms(){return ph('۰۲ — فضا','کلاس‌ها','کلاس‌هایی که در اختیار دانشکده است: شماره، دانشکده، نوع، ظرفیت و زمان‌هایی که آزادند.',`<button class="btn pri" data-act="addroom">+ کلاس جدید</button>`)+
  (S.rooms.length?(()=>{const v=activeV(),SM=v?sesMap():{},ds=days(),sl=slots(),occ={};
    if(v)Object.values(SM).forEach(x=>{const a=v.assign[x.sid];if(!a||a.d==null||!a.r)return;cellsLoose(a.s,x.h).forEach(s=>{(occ[a.r]||(occ[a.r]=new Set)).add(a.d+'-'+s)})});
    const strip=r=>{const na=new Set(r.na||[]),o=occ[r.id]||new Set;return`<span class="wk" data-act="avail" data-kind="room" data-id="${r.id}" title="برای ویرایش زمان در دسترس کلیک کنید">${ds.map(d=>`<span class="wd"><em>${DN[d].slice(0,1)}</em>${sl.map((s,i)=>s.brk?'':`<i class="${na.has(d+'-'+i)?'na':o.has(d+'-'+i)?'u':''}"></i>`).join('')}</span>`).join('')}</span>`};
    const use=r=>{const[a]=avStat(r);const u=(occ[r.id]||new Set).size;const p=a?Math.round(u/a*100):0;return v?lvlHTML(u,a||1,fa(p)+'٪',p>95):'<span class="hint" style="margin:0">—</span>'};
    const FL=facList().length,RL=S.rooms.filter(r=>facHit(roomFac,r));
    return`${facBar(roomFac,'rfac',S.rooms)}<div class="card"><table class="t rooms"><tr><th>شماره</th>${FL?'<th>دانشکده</th>':''}<th>نوع</th><th>ظرفیت</th><th>هفته <span class="mini">در دسترس / پر در ${v?esc(v.name):'—'} / ناموجود</span></th><th>اشغال</th><th></th></tr>
  ${RL.map(r=>`<tr><td style="width:150px"><input value="${esc(r.name)}" data-ent="room" data-id="${r.id}" data-f="name"></td>${FL?`<td style="width:180px"><select data-ent="room" data-id="${r.id}" data-f="fac" title="${esc(r.fac||'')}">${facOpts(r.fac)}</select></td>`:''}<td style="width:150px"><select data-ent="room" data-id="${r.id}" data-f="type">${typeOpts(r.type)}</select></td>
  <td style="width:130px"><input type="number" value="${r.cap}" data-ent="room" data-id="${r.id}" data-f="cap" data-num></td><td>${strip(r)}</td><td style="width:130px">${use(r)}</td><td class="act"><button class="x" data-act="del" data-kind="room" data-id="${r.id}">×</button></td></tr>`).join('')}</table>${RL.length?'':'<p class="hint" style="margin:14px 0 0">کلاسی با این فیلتر نیست.</p>'}</div>`})()
  +roomsMoreHTML()
  :`<div class="empty"><b>هنوز کلاسی تعریف نشده</b>کلاس‌ها را یکی‌یکی اضافه کنید یا از «ورود اکسل» استفاده کنید.</div>`)}


function modal(html,w){const m=$('#mask');m.innerHTML=`<div class="modal" style="${w?'max-width:'+w:''}">${html}</div>`;m.classList.add('on')}
function closeModal(quiet){$('#mask').classList.remove('on');$('#mask').innerHTML='';if(!quiet&&(page==='rooms'||page==='profs'))render()}

// availability editor
let agEnd=null;document.addEventListener('mouseup',()=>agEnd&&agEnd());
function openAvail(kind,id,tab){const e=(kind==='room'?S.rooms:S.profs).find(z=>z.id===id);if(!e)return;e.na=e.na||[];
  const ds=days(),sl=slots(),isP=kind==='prof';if(isP&&!Array.isArray(e.pats))e.pats=[];
  let ti=isP&&e.pats.length?Math.min(tab??0,e.pats.length-1):-1;const cur=()=>ti>=0?e.pats[ti]:e;
  const draw=()=>{const na=new Set(cur().na||[]);return`<div class="ag" style="grid-template-columns:90px repeat(${sl.length},1fr)"><div></div>${sl.map((s,i)=>`<div class="hd" data-col="${i}">${fa(s.start)}</div>`).join('')}
    ${ds.map(d=>`<div class="dh" data-rowd="${d}">${DN[d]}</div>${sl.map((s,i)=>`<div class="c ${na.has(d+'-'+i)?'off':''} ${s.brk?'brk':''}" data-c="${d}-${i}"></div>`).join('')}`).join('')}</div>`};
  const tabsHTML=()=>!isP?'':`<div class="pattabs">${e.pats.length?'':`<button class="on" disabled>دسترسی (بدون الگو)</button>`}${e.pats.map((pt,i)=>`<button class="${i===ti?'on':''}" data-pt="${i}">الگوی ${fa(i+1)} <small>اولویت ${fa(num(pt.pri)||1)}</small></button>`).join('')}<button class="add" id="pt-add">+ افزودن الگوی جایگزین</button></div>
    ${ti>=0?`<div class="patbar"><label class="field">اولویت این الگو<input type="number" min="1" id="pt-pri" value="${num(cur().pri)||1}" style="width:80px"></label><span class="hint" style="margin:0">۱ = بهترین. برنامه دقیقاً یکی از الگوها را برای این استاد انتخاب می‌کند و همه‌ی کلاس‌هایش در همان الگو قرار می‌گیرند.</span><button class="btn sm" id="pt-copy">کپی از الگوی فعلی</button><button class="btn sm ghost" id="pt-del">حذف این الگو</button></div>`:''}`;
  modal(`<div class="mh"><div><div style="font-size:12px;color:var(--acc);font-weight:800">${kind==='room'?'کلاس':'استاد'}</div><h3>زمان در دسترس — ${esc(e.name)}</h3></div><button class="x" data-act="close">×</button></div>
   <div id="ptw">${tabsHTML()}</div>
   <p class="hint" style="color:var(--mute);margin:0 0 12px">کلیک کنید یا بکشید. روی نام روز یا ساعت کلیک کنید تا کل ردیف/ستون عوض شود.${isP?' «الگوی جایگزین» برای وقتی است که استاد چند حالت دارد (مثلاً یا یکشنبه کامل، یا سه‌شنبه کامل) یا یک روز را به روز دیگر ترجیح می‌دهد (هر روز یک الگو با اولویت ۱، ۲، ۳).':''}</p><div id="agw">${draw()}</div>
   <div class="legend"><span><i style="background:var(--dat)"></i>در دسترس</span><span><i style="background:var(--cell)"></i>ناموجود</span><span style="flex:1"></span><button class="btn sm" id="ag-all">همه در دسترس</button><button class="btn sm" id="ag-none">هیچ</button><button class="btn sm pri" data-act="close">تأیید</button></div>`);
  const w=$('#agw');let paint=null;
  const set=(k,off)=>{const o=cur();const s=new Set(o.na||[]);off?s.add(k):s.delete(k);o.na=[...s]};
  const refresh=()=>{w.innerHTML=draw();save()};
  const bindTabs=()=>{const pw=$('#ptw');if(!pw)return;pw.innerHTML=tabsHTML();
    pw.querySelectorAll('[data-pt]').forEach(b=>b.onclick=()=>{ti=+b.dataset.pt;bindTabs();refresh()});
    const add=$('#pt-add');if(add)add.onclick=()=>{const all=ds.flatMap(d=>sl.map((s,i)=>d+'-'+i));e.pats.push({pri:e.pats.length+1,na:e.pats.length?all:[...(e.na||[])]});ti=e.pats.length-1;bindTabs();refresh()};
    const pri=$('#pt-pri');if(pri)pri.oninput=()=>{cur().pri=Math.max(1,num(pri.value)||1);save();const t=pw.querySelector('[data-pt="'+ti+'"] small');if(t)t.textContent='اولویت '+fa(cur().pri)};
    const cp=$('#pt-copy');if(cp)cp.onclick=()=>{const src=ti>0?e.pats[ti-1]:e;cur().na=[...(src.na||[])];refresh()};
    const del=$('#pt-del');if(del)del.onclick=()=>{e.pats.splice(ti,1);ti=e.pats.length?Math.min(ti,e.pats.length-1):-1;bindTabs();refresh()}};
  bindTabs();
  w.onmousedown=ev=>{const c=ev.target.closest('.c');if(c){paint=!c.classList.contains('off');set(c.dataset.c,paint);c.classList.toggle('off',paint);ev.preventDefault();return}
    const col=ev.target.closest('[data-col]');if(col){const i=+col.dataset.col;const allOn=ds.every(d=>!(cur().na||[]).includes(d+'-'+i));ds.forEach(d=>set(d+'-'+i,allOn));refresh();return}
    const row=ev.target.closest('[data-rowd]');if(row){const d=+row.dataset.rowd;const allOn=sl.every((s,i)=>!(cur().na||[]).includes(d+'-'+i));sl.forEach((s,i)=>set(d+'-'+i,allOn));refresh()}};
  w.onmouseover=ev=>{if(paint===null)return;const c=ev.target.closest('.c');if(c){set(c.dataset.c,paint);c.classList.toggle('off',paint)}};
  agEnd=()=>{if(paint!==null){paint=null;save()}};
  $('#ag-all').onclick=()=>{cur().na=[];refresh()};$('#ag-none').onclick=()=>{cur().na=ds.flatMap(d=>sl.map((s,i)=>d+'-'+i));refresh()}}



// ---- output
let OV={mode:'group',ent:null,hl:null,term:''},lastMove=null;
const termC=()=>OV.term?S.cohorts.find(c=>c.id===OV.term)||null:null;
function entities(mode){if(mode==='list')return S.cohorts.map(c=>({id:c.id,name:c.name}));
  if(mode==='group')return S.cohorts.flatMap(c=>c.groups.map(g=>({id:c.id+':'+g.id,name:`${c.name} — گروه ${g.name}`})));
  if(mode==='prof')return S.profs.map(p=>({id:p.id,name:p.name}));
  if(mode==='room')return S.rooms.map(r=>({id:r.id,name:`${rName(r)} (${r.type})`}));
  return[{id:'all',name:'کل دانشکده'}]}
// rules this version left out because they were impossible
// shortage of rooms: sessions that had to go to a «کلاس کمبود»
function shortageOf(V){const A=V&&V.assign||{},sl=slots(),by={};sessions().forEach(x=>{const a=A[x.sid];if(!a||a.d==null||!a.r||!String(a.r).startsWith('v:'))return;const t=String(a.r).split(':')[1];const T=by[t]||(by[t]={n:0,cells:{},list:[]});T.n++;T.list.push([x,a]);cellsLoose(a.s,x.h).forEach(c=>{const k=a.d+'-'+c;T.cells[k]=(T.cells[k]||0)+1})});
  return Object.entries(by).map(([t,T])=>{const peak=Math.max(...Object.values(T.cells));const win={};Object.entries(T.cells).forEach(([k,n])=>{const[d,c]=k.split('-').map(Number);(win[d]??=[]).push([c,n])});
    const when=Object.entries(win).map(([d,L])=>{L.sort((a,b)=>a[0]-b[0]);const R=[];L.forEach(([c,n])=>{const r=R[R.length-1];if(r&&r.e===c-1)r.e=c,r.n=Math.max(r.n,n);else R.push({b:c,e:c,n})});return R.map(r=>({d:+d,b:r.b,e:r.e,n:r.n,txt:`${DN[d]} ${sl[r.b]?.start}–${sl[r.e]?.end} (${fa(r.n)} کلاس)`}))}).flat();return{t,n:T.n,peak,when,list:T.list}})}
function shortageHTML(V){const L=shortageOf(V);if(!L.length)return'';return`<details class="skipbar shortbar"><summary><b>کمبود کلاس: ${L.map(s=>`${fa(s.peak)} ${esc(s.t)}`).join('، ')} (حداکثرِ هم‌زمان)</b><span>${fa(L.reduce((a,s)=>a+s.n,0))} جلسه به «کلاس کمبود» رفت چون کلاس واقعیِ آزاد نبود. برای نامه‌ی درخواست کلاس، جزئیات را باز کنید یا «اکسل» بگیرید (شیت «کمبود کلاس»).</span></summary>${L.map(s=>`<p style="margin:8px 0 4px"><b>${esc(s.t)}</b> — ${fa(s.n)} جلسه، حداکثر ${fa(s.peak)} کلاس هم‌زمان</p><ul>${s.when.map(w=>`<li>${esc(w.txt)}</li>`).join('')}</ul>`).join('')}</details>`}
// mandatory teachers: codes taken / minimum
function mustHTML(V){const L=S.profs.filter(p=>p.must);if(!L.length||!V)return'';const cnt={},seen=new Set();sessions().forEach(x=>{const pid=pidOf(x,V);if(!pid||seen.has(x.sec))return;seen.add(x.sec);cnt[pid]=(cnt[pid]||0)+1});
  return`<div class="mustbar"><b>استادهای اجباری <small>(گرفته / حداقل)</small></b>${L.map(p=>{const g=cnt[p.id]||0,mn=num(p.minK),ok=mn>0?g>=mn:g>0;return`<span class="mtag ${ok?'ok':'bad'}" title="${esc(p.mustNote||'')}">${esc(p.name)} <b>${fa(g)} / ${mn>0?fa(mn):'بدون حداقل'}</b></span>`}).join('')}</div>`}
function skippedHTML(v){const L=v&&v.skipped||[];if(!L.length)return'';return`<details class="skipbar" open><summary><b>${fa(L.length)} قانون انجام نشد چون ناممکن بود</b><span>این نسخه بدون این‌ها ساخته شد؛ بقیه‌ی قانون‌ها رعایت شده است. برای رعایتشان، اول اصلاحشان کنید و دوباره بسازید.</span></summary><ul>${L.map(t=>`<li>${esc(t)}</li>`).join('')}</ul></details>`}
function pOutput(){const v=activeV();
  if(!v)return ph('۰۶ — نتیجه','خروجی','')+`<div class="empty"><b>هنوز برنامه‌ای تولید نشده</b>از صفحه‌ی «تولید برنامه» شروع کنید.</div>`;
  const ents=entities(OV.mode);if(!ents.find(e=>e.id===OV.ent))OV.ent=ents[0]?.id||null;
  const an=analyze(v);
  return ph('۰۶ — نتیجه','خروجی',`بلوک‌ها را بکشید و رها کنید تا جابه‌جا شوند؛ تداخل‌ها زنده بررسی می‌شوند. روی هر بلوک کلیک کنید برای تغییر استاد، کلاس یا قفل.`)+
  `${an.hard?`<div class="draftbar"><b>${v.final?'نهایی، ولی نیاز به بازبینی':'پیش‌نویس ناقص'}</b><span>${fa(an.hard)} نقص قطعی ${v.final?'بعد از ویرایش پیدا شد':'باقی مانده'} — پیگیری‌ها در نوار زیر</span></div>`
     :v.final?`<div class="draftbar final"><b>نهایی</b><span>«${esc(v.name)}» نسخه‌ی نهایی است.</span><button class="btn sm" data-act="printby" data-by="group">چاپ</button><button class="btn sm" data-act="xls">اکسل</button></div>`
     :v.ok===false?`<div class="draftbar fixed"><b>نقص قطعی برطرف شد</b><span>این نسخه با نقص قطعی ساخته شده بود و با جابه‌جایی‌های شما درست شد.</span><button class="btn sm pri" data-act="vfinal">نهایی کن</button></div>`:''}${skippedHTML(v)}${shortageHTML(v)}${mustHTML(v)}${fxbarHTML(v,an)}<div class="kpis">${kpi(fa(an.placed)+'<small>/'+fa(an.total)+'</small>','جلسه‌ی جای‌گذاری‌شده',an.placed===an.total?'ok':'warn')}${kpi(fa(an.hard),'نقص قطعی',an.hard?'err':'ok')}${kpi(fa(an.m.sgap),'پرت دانشجو (بازه)',an.m.sgap?'warn':'ok')}${kpi(fa(an.m.pgap),'پرت استاد (بازه)',an.m.pgap?'warn':'ok')}${kpi(an.m.ng?fa((an.m.sdays/an.m.ng).toFixed(1)):'—','میانگین روز حضور دانشجو','')}</div>
  <div class="vbar">
   ${OV.mode!=='all'&&OV.mode!=='stats'?`<select id="entsel">${ents.map(e=>`<option value="${e.id}" ${e.id===OV.ent?'selected':''}>${esc(e.name)}</option>`).join('')}</select>`:''}
   <select id="termsel" title="خروجی (اکسل و چاپ) و ساخت دوباره برای یک ترم"><option value="">خروجی: همه‌ی ترم‌ها</option>${S.cohorts.map(c=>`<option value="${c.id}" ${OV.term===c.id?'selected':''}>خروجی: ${esc(c.name)}</option>`).join('')}</select>${termC()?`<button class="btn sm" data-act="rerunterm" title="بقیه‌ی ترم‌ها همان‌طور که هستند می‌مانند">ساخت دوباره‌ی فقط ${esc(termC().name)}</button>`:''}
   <select id="versel" title="نسخه">${S.versions.map(x=>`<option value="${x.id}" ${x.id===S.active?'selected':''}>${esc(x.name)}</option>`).join('')}</select>
   <span class="sp"></span>
   ${OV.mode==='stats'?'':`<button class="btn sm" data-act="print1">چاپ این نما</button>${['group','all','list'].includes(OV.mode)?`<button class="btn sm" data-act="printby" data-by="group">چاپ — هر گروه یک برگه</button><button class="btn sm" data-act="printby" data-by="day">چاپ — هر روز یک برگه</button>`:`<button class="btn sm" data-act="printall">چاپ همه‌ی ${({prof:'استادها',room:'کلاس‌ها'})[OV.mode]}</button>`}
   <button class="btn sm" data-act="png">PNG</button>`}<button class="btn sm" data-act="xls">اکسل</button></div>
  ${lastMove&&lastMove.vid===v.id?`<div class="movebar"><span>${esc(lastMove.text)}</span><span class="${an.hard>lastMove.before?'up':an.hard<lastMove.before?'down':''}">نقص قطعی: ${fa(lastMove.before)} ← ${fa(an.hard)}</span><button class="btn sm" data-act="undo">برگردان</button><button class="x" data-act="hidemove">×</button></div>`:''}
  ${OV.mode==='stats'?statsHTML(v,an):OV.mode==='list'?`<div id="vcard" class="vcard">${listHTML(v,S.cohorts.find(c=>c.id===OV.ent)||S.cohorts[0])}</div>`:`<div class="outw"><div id="vcard" class="vcard">${viewHTML(v,an,OV.mode,OV.ent)}</div>
   <div class="issues"><div class="card"><h3>بررسی زنده <span class="k">${fa(an.items.length)}</span></h3>
   ${an.items.length?`<ul class="dx">${an.items.slice(0,200).map((it,i)=>`<li data-act="hl" data-i="${i}"><span class="lv ${it.lvl}">${{hard:'قطعی',soft:'نرم',warn:'هشدار'}[it.lvl]}</span><span>${esc(it.text)}</span></li>`).join('')}</ul>`:`<div class="okmsg"><span class="lv ok">سالم</span>هیچ تداخل یا نقصی وجود ندارد.</div>`}</div></div></div>`}`}
let lastAn=null;
function afterOutput(){lastAn=analyze(activeV());const es=$('#entsel');if(es)es.onchange=()=>{OV.ent=es.value;render()};const ts=$('#termsel');if(ts)ts.onchange=()=>{OV.term=ts.value;render()};const vs=$('#versel');if(vs)vs.onchange=()=>{S.active=vs.value;lastMove=null;save();render()}}

const KS={ok:'سالم',warn:'هشدار',err:'مشکل'};
function kpi(v,l,s){return`<div class="kpi f-${s||'n'}"><div class="kt"><span class="l">${l}</span>${s?`<span class="st ${s}">${KS[s]}</span>`:''}</div><div class="v">${v}</div></div>`}
function listRows(v,c,opt={}){const A=v.assign,sl=slots(),all=sessions().filter(x=>x.c.id===c.id),out=[];
  c.groups.filter(g=>!opt.g||g.id===opt.g).forEach(g=>{const rows=[];c.courses.forEach(co=>{const L=all.filter(x=>x.g.id===g.id&&x.co.id===co.id);const ks=[...new Set(L.map(x=>x.kl))].sort((a,b)=>a-b);
    ks.forEach(kl=>{const S2=L.filter(x=>x.kl===kl&&(opt.d==null||(A[x.sid]&&A[x.sid].d===opt.d))).sort((a,b)=>(A[a.sid]?.d??9)-(A[b.sid]?.d??9)||(A[a.sid]?.s??0)-(A[b.sid]?.s??0));if(!S2.length)return;
      const pid=S2.length?pidOf(S2[0],v):null,p=S.profs.find(x=>x.id===pid);
      const when=S2.map(x=>{const a=A[x.sid];const r=a&&S.rooms.find(q=>q.id===a.r);return a&&a.d!=null?{d:DN[a.d],t:tspan(a.s,x.h),r:r?rName(r):'—'}:{d:'—',t:'جای‌گذاری نشده',r:'—'}});
      const times=when.map(w=>w.d==='—'?w.t:w.d+' '+w.t);const cap=num(co.cap)>0?num(co.cap):Math.ceil(num(g.size)/Math.max(1,ks.length));
      const rooms=[...new Set(S2.map(x=>{const a=A[x.sid];const r=a&&S.rooms.find(q=>q.id===a.r);return r?rName(r):'—'}))];
      rows.push({co,kl,sec:ks.length>1?kl+1:0,prof:p?p.name:'—',times,when,rooms,cap})})});if(rows.length||!opt.d)out.push({g,rows})});return out}
function listHTML(v,c,opt={}){const D=listRows(v,c,opt);const g1=opt.g&&c.groups.find(g=>g.id===opt.g);
  const sub=[g1?'گروه '+esc(g1.name):'',opt.d!=null?DN[opt.d]:''].filter(Boolean).join(' — ');
  return`<div class="vt"><h3>${esc(c.name)}${sub?' — '+sub:''} — فهرست دروس</h3><div class="meta">${esc(v.name)}</div></div>
  <table class="lst"><tr><th>کد درس</th><th>نام درس</th><th>نوع</th><th>واحد</th><th>اجباری / اختیاری</th><th>کلاس</th><th>ظرفیت</th><th>استاد</th><th>روز</th><th>ساعت</th><th>مکان</th></tr>
  ${D.length?'':'<tr><td colspan="11" class="hint" style="text-align:center;padding:18px">در این روز کلاسی نیست.</td></tr>'}
  ${D.map(({g,rows})=>`<tr class="gh"><td colspan="11">گروه ${esc(g.name)} <span class="hint" style="margin:0;font-weight:500">— ${fa(num(g.size))} دانشجو</span></td></tr>`+rows.map(r=>`<tr class="${r.co.kind==='عملی'?'kp':'kt'}"><td class="cd">${esc(r.co.code||'—')}</td><td><b>${esc(r.co.name)}</b></td>
    <td><span class="ktag ${r.co.kind==='عملی'?'p':'t'}">${r.co.kind==='عملی'?'عملی':'نظری'}</span></td><td class="un">${unitTxt(r.co).map(u=>`<div>${u}</div>`).join('')||'—'}</td>
    <td>${r.co.req?`<span class="rq ${r.co.req==='اجباری'?'m':'o'}">${r.co.req}</span>`:'—'}</td><td>${r.sec?`<span class="sec">کلاس ${fa(r.sec)}</span>`:'—'}</td><td class="cp">${fa(r.cap)}</td><td>${esc(r.prof)}</td>
    <td class="dy">${r.when.map(w=>`<div>${w.d}</div>`).join('')}</td><td class="tm">${r.when.map(w=>`<div>${w.t}</div>`).join('')}</td><td class="dy">${r.when.map(w=>`<div>${esc(w.r)}</div>`).join('')}</td></tr>`).join('')).join('')}</table>
  ${D.some(d=>d.rows.some(r=>r.sec))?'<p class="hint" style="margin:14px 0 0">درس‌های عملی دو کلاس دارند؛ دانشجو یکی از دو کلاس را انتخاب می‌کند.</p>':''}`}
function statsHTML(v,an){const SM=sesMap(),A=v.assign,brk=brks(),ds=days(),sl=slots();if(!ds.includes(OV.hday))OV.hday=ds[0];
  const occ={};S.rooms.forEach(r=>occ[r.id]={});
  Object.values(SM).forEach(x=>{const a=A[x.sid];if(!a||a.d==null||!a.r||!occ[a.r])return;cellsLoose(a.s,x.h).forEach(s=>{const k=a.d+'-'+s;(occ[a.r][k]||(occ[a.r][k]=[])).push(x.sid)})});
  const byT={};let av=0,us=0;
  S.rooms.forEach(r=>{const na=new Set(r.na||[]);const t=byT[r.type]||(byT[r.type]={av:0,us:0,n:0});t.n++;
    ds.forEach(d=>brk.forEach((b,s)=>{if(b||na.has(d+'-'+s))return;av++;t.av++;if(occ[r.id][d+'-'+s]){us++;t.us++}}))});
  const pc=o=>o&&o.av?o.us/o.av:0,T=Object.entries(byT).sort((a,b)=>b[1].n-a[1].n);
  const outer=T[0],inner=T[1];const arc=(r,p,col)=>{const C=2*Math.PI*r;return`<circle cx="90" cy="90" r="${r}" fill="none" stroke="var(--cell)" stroke-width="14"/><circle cx="90" cy="90" r="${r}" fill="none" stroke="${col}" stroke-width="14" stroke-linecap="round" stroke-dasharray="${(C*p).toFixed(1)} ${C.toFixed(1)}"/>`};
  const donut=`<div class="ring"><svg viewBox="0 0 180 180">${outer?arc(74,pc(outer[1]),'var(--chart)'):''}${inner?arc(50,pc(inner[1]),'var(--chart2)'):''}</svg>
    <ul class="ringl">${outer?`<li><i style="background:var(--chart)"></i><span>${esc(outer[0])}</span><b>${fa(Math.round(pc(outer[1])*100))}٪</b></li>`:''}${inner?`<li><i style="background:var(--chart2)"></i><span>${esc(inner[0])}</span><b>${fa(Math.round(pc(inner[1])*100))}٪</b></li>`:''}
    ${T.slice(2).map(([t,o])=>`<li><i style="background:var(--cell)"></i><span>${esc(t)}</span><b>${fa(Math.round(pc(o)*100))}٪</b></li>`).join('')}<li class="tot"><span>کل</span><b>${fa(Math.round((av?us/av:0)*100))}٪</b></li></ul></div>`;
  const d=OV.hday,cols=sl.map((s,i)=>i).filter(i=>!brk[i]);
  const cell=(r,s)=>{const k=d+'-'+s,L=occ[r.id][k]||[];if((r.na||[]).includes(k)&&!L.length)return'na';if(!L.length)return'';
    if(L.length>1||L.some(x=>an.bad.has(x)))return'x';if(L.some(x=>an.soft.has(x)))return'w';return'on'};
  const heat=`<div class="heatw"><div class="heat" style="--S:${cols.length}"><span></span>${cols.map(i=>`<span class="hh">${fa(sl[i].start)}</span>`).join('')}
    ${S.rooms.map(r=>`<span class="rn" title="${esc(rName(r))}">${esc(rName(r))}</span>${cols.map(s=>{const k=cell(r,s);return`<i class="${k}" title="${esc(rName(r))} — ${DN[d]} ${sl[s].start}"></i>`}).join('')}`).join('')}</div></div>
    <div class="legend"><span><i style="background:var(--chart)"></i>کلاس سالم</span><span><i style="background:var(--warn-s)"></i>نقص نرم</span><span><i style="background:var(--err-s)"></i>مشکل‌دار / تداخل</span><span><i style="background:var(--cell)"></i>خالی</span><span><i style="background:var(--na)"></i>در دسترس نیست</span></div>`;
  const ld={},dd={};Object.values(SM).forEach(x=>{const a=A[x.sid];if(!a||a.d==null)return;const p=pidOf(x,v);if(!p)return;ld[p]=(ld[p]||0)+x.h;(dd[p]||(dd[p]=new Set)).add(a.d)});
  const L=S.profs.filter(p=>ld[p.id]).sort((a,b)=>ld[b.id]-ld[a.id]),mx=Math.max(1,...L.map(p=>ld[p.id])),idle=S.profs.length-L.length;
  const load=`<ul class="load">${L.map(p=>`<li><span class="n" title="${esc(p.name)}">${esc(p.name)}</span><span class="b"><i class="${num(p.maxDays)&&dd[p.id].size>num(p.maxDays)?'r':ld[p.id]/mx>=.75?'a':'g'}" style="width:${(ld[p.id]/mx*100).toFixed(1)}%"></i></span><span class="v">${fa(ld[p.id])} ساعت، ${fa(dd[p.id].size)} روز</span></li>`).join('')}</ul>${idle?`<p class="hint" style="margin:12px 0 0">${fa(idle)} استاد در این نسخه کلاسی ندارند.</p>`:''}`;
  return`<div class="stats"><div class="card"><h3>اشغال کلاس‌ها</h3><p class="hint">درصد بازه‌های در دسترس که پر شده‌اند.</p>${donut}</div>
    <div class="card"><div class="hrow2"><h3>کلاس × زمان</h3><div class="pills">${ds.map(x=>`<button class="${x===d?'on':''}" data-act="hday" data-d="${x}">${DN[x]}</button>`).join('')}</div></div>${heat}</div></div>
   <div class="card" style="margin-top:18px"><h3>بار استادها <span class="k">${fa(L.length)}</span></h3><p class="hint">ساعت تدریس در هفته و تعداد روزهای حضور.</p>${load}</div>`}
function span(a,x){const c=cellsLoose(a.s,x.h);return c.length?c[c.length-1]-a.s+1:1}
function blockHTML(x,a,line,an,V){let lk=timeLockOf(x);if(lk&&a&&num(lk.d)!==a.d)lk=null;const tone=TONES[x.ci%TONES.length];const R=a&&a.r&&roomById(a.r);const fb=R&&R.type!==x.type;
  const brkIn=a&&span(a,x)>x.h;const ttl=OV.mode==='group'||OV.mode==='all'?x.co.name:title(x,V);
  return`<div class="blk ${x.co.kind==='عملی'?'kp':'kt'} ${an.bad.has(x.sid)?'bad':an.soft.has(x.sid)?'soft':''} ${lk?'lk':''} ${OV.hl&&OV.hl.includes(x.sid)?'hl':''}" draggable="true" data-sid="${x.sid}" style="${a?`grid-column:${a.s+1}/span ${span(a,x)};grid-row:${a.row+1};`:''}--tone:${tone}" title="${esc(title(x,V))} — ${esc(line)}${a&&a.d!=null?' — '+tspan(a.s,x.h):''}"><span class="h"><i class="ktag ${x.co.kind==='عملی'?'p':'t'}">${x.co.kind==='عملی'?'عملی':'نظری'}</i>${fa(x.h)}H${brkIn?' ⋯':''}</span><b>${esc(ttl)}</b><span>${esc(line)}${fb?' *':''}</span></div>`}
function lineFor(mode,x,a,V){const P=pName(x,V),R=a&&a.r?rName(roomById(a.r)):'بدون کلاس';
  return mode==='group'?`${P}، ${R}`:mode==='prof'?`${gLabel(x)}، ${R}`:mode==='room'?`${gLabel(x)}، ${P}`:`${P}، ${R}`}
function gridHead(){return`<div class="tt-h"><div></div><div class="sl">${slots().map(s=>`<div class="${s.brk?'brk':''}">${fa(s.start)}<small>${s.brk?'استراحت':fa(s.end)}</small></div>`).join('')}</div></div>`}
function laneHTML(d,list,mode,an,naSet,label,V){
  list.forEach(o=>o.end=o.a.s+span(o.a,o.x));list.sort((p,q)=>p.a.s-q.a.s);const ends=[];
  list.forEach(o=>{let r=ends.findIndex(e=>e<=o.a.s);if(r<0){r=ends.length;ends.push(0)}ends[r]=o.end;o.a=Object.assign({},o.a,{row:r})});
  const nr=Math.max(1,ends.length);
  return`<div class="tt-r"><div class="dn">${label}</div><div class="lane" data-d="${d}" style="grid-template-rows:repeat(${nr},minmax(var(--rowh),auto))">
   ${slots().map((s,i)=>`<div class="cell ${s.brk?'brk':''} ${naSet&&naSet.has(d+'-'+i)?'na':''}" data-d="${d}" data-s="${i}" style="grid-column:${i+1};grid-row:1/span ${nr}"></div>`).join('')}
   ${list.map(o=>blockHTML(o.x,o.a,lineFor(mode,o.x,o.a,V),an,V)).join('')}</div></div>`}
function viewHTML(v,an,mode,ent,forPrint){
  const SM=sesMap(),A=v.assign,all=Object.values(SM);const sty=`--S:${slots().length}`;
  const metaR=`${esc(v.name)}${(v.relaxed||[]).length?'، انعطاف: '+v.relaxed.map(k=>RULES[k]).join('، '):''}`;
  if(mode==='all'){const one=ent&&typeof ent==='object'?ent:null;const dl=one?[one.d]:typeof ent==='number'?[ent]:days();const cs=one?S.cohorts.filter(c=>c.id===one.c):S.cohorts;
    return`<div class="vt"><h3>${one?esc(cs[0].name)+' — همه‌ی گروه‌ها':'جدول کلان دانشکده'}${dl.length===1?' — '+DN[dl[0]]:''}</h3><div class="meta">${metaR}</div></div><div class="tt compact" style="${sty}">${dl.map(d=>`<div class="mday"><h4>${DN[d]}</h4>${gridHead()}
      ${cs.flatMap(c=>c.groups.map(g=>{const L=all.filter(x=>x.c.id===c.id&&x.g.id===g.id&&A[x.sid]&&A[x.sid].d===d).map(x=>({x,a:A[x.sid]}));return laneHTML(d,L,'all',an,null,`${esc(c.name)} گروه ${esc(g.name)}`,v)})).join('')}</div>`).join('')}</div>`}
  const filt=mode==='group'?(x=>gKey(x)===ent):mode==='prof'?(x=>pidOf(x,v)===ent):(x=>A[x.sid]&&A[x.sid].r===ent);
  const mine=all.filter(filt);const ent0=mode==='prof'?profById(ent):mode==='room'?roomById(ent):null;const na=ent0?new Set(mode==='prof'?effNA(ent0,v):(ent0.na||[])):null;
  const ttl=entities(mode).find(e=>e.id===ent)?.name||'';
  const un=mine.filter(x=>!A[x.sid]||A[x.sid].d==null);
  const h=mode==='group'?[...new Map(mine.map(x=>[x.ck,x.h])).values()].reduce((s,q)=>s+q,0):mine.reduce((s,x)=>s+x.h,0),nd=new Set(mine.filter(x=>A[x.sid]).map(x=>A[x.sid].d)).size;
  return`<div class="vt"><h3>${esc(ttl)}</h3><div class="meta">${fa(h)}H در هفته، ${fa(nd)} روز${mode==='prof'&&hasPats(ent0)?'، '+patLbl(ent0,patChoice(v)[ent0.id]??0):''}<br>${metaR}</div></div>
   ${(()=>{if(forPrint)return'';const tr=mode==='group'&&v.transit?all.find(y=>y.sid===v.transit&&gKey(y)!==ent&&(!A[y.sid]||A[y.sid].d==null)):null;
     if(!un.length&&!tr&&mode!=='group')return'';
     return`<div class="tray ${un.length||tr?'':'empty'}" data-tray="1"><div class="lbl">${un.length||tr?'جای‌گذاری‌نشده — بکشید روی جدول':''}<span class="tdrop">برای برداشتن از جدول یا بردن به گروه دیگرِ همین ترم، اینجا رها کنید</span></div>${un.map(x=>blockHTML(x,null,lineFor(mode,x,null,v),an,v)).join('')}
       ${tr?`<div class="trx"><span>از ${esc(tr.c.name)} گروه ${esc(tr.g.name)} — روی جدول این گروه رها کنید</span>${blockHTML(tr,null,lineFor(mode,tr,null,v),an,v)}</div>`:''}</div>`})()}
   <div class="tt" style="${sty}">${gridHead()}${days().map(d=>laneHTML(d,mine.filter(x=>A[x.sid]&&A[x.sid].d===d).map(x=>({x,a:A[x.sid]})),mode,an,na,DN[d],v)).join('')}</div>
   <div class="legend"><span><i style="background:var(--acc)"></i>عملی</span><span><i style="background:var(--blk)"></i>نظری</span><span><i style="background:var(--warn-t);box-shadow:inset 0 0 0 1.5px var(--warn-s)"></i>نقص نرم</span><span><i style="background:var(--err-t);box-shadow:inset 0 0 0 1.5px var(--err-s)"></i>نقص قطعی</span><span><b class="ktag p">عملی</b><b class="ktag t">نظری</b></span><span><i class="lk-sw"></i>قفل‌شده</span><span><i style="background:var(--line2)"></i>استراحت</span><span>* در کلاس جایگزین</span>${na?'<span><i style="background:var(--na)"></i>ناموجود</span>':''}</div>`}

// manual move + one-line summary with undo
function clash(d,cells,list){return list.some(o=>o.d===d&&o.cells.some(c=>cells.includes(c)))}
function roomUse(r,excl){const A=activeV().assign,SM=sesMap();return Object.entries(A).filter(([k,a])=>k!==excl&&a&&a.r===r&&SM[k]).map(([k,a])=>({d:a.d,cells:cellsLoose(a.s,SM[k].h)}))}
function freeRoom(x,d,s,excl){const cells=cellsLoose(s,x.h);
  const ok=r=>{const na=new Set(r.na||[]);return!cells.some(c=>na.has(d+'-'+c))&&!clash(d,cells,roomUse(r.id,excl))};
  const c=S.rooms.filter(r=>allowed(x.type).includes(r.type)).sort((p,q)=>(p.type===x.type?0:1)-(q.type===x.type?0:1));
  return(c.find(r=>num(r.cap)>=x.size&&ok(r))||c.find(ok)||c[0]||{}).id||null}
function snapshot(v,sids){return{assign:Object.fromEntries(sids.map(s=>[s,v.assign[s]?{...v.assign[s]}:null])),profMap:{...v.profMap},locks:JSON.parse(JSON.stringify(S.locks))}}
function remember(v,sids,text){lastMove={vid:v.id,snap:snapshot(v,sids),before:analyze(v).hard,text}}
function moveSes(sid,d,s){const v=activeV();if(!v)return;const x=sesMap()[sid];if(!x)return;
  if(brks()[s]){let i=s;while(i<slots().length&&brks()[i])i++;s=i}
  const old=v.assign[sid];if(old&&old.d===d&&old.s===s)return;
  remember(v,[sid],'');
  let r=old&&old.r;const R=r&&roomById(r);const cells=cellsLoose(s,x.h);
  if(!R||!allowed(x.type).includes(R.type)||clash(d,cells,roomUse(r,sid))||cells.some(c=>(R.na||[]).includes(d+'-'+c)))r=freeRoom(x,d,s,sid);
  v.assign[sid]={d,s,r};const L=timeLockOf(x);if(L){L.d=d;if(!anyS(L))L.s=s;L.room=r||''}
  lastMove.text=`«${title(x,v)}» ${gLabel(x)} ← ${DN[d]} ${slotLbl(s)}، ${rName(roomById(r))}`;
  save();render()}
// lift a placed block into the tray: it leaves the timetable and can be dropped into another group of the same term
// a draft that was fixed by hand becomes a final version (after a short summary of the soft issues left)
function finalizeV(sure){const v=activeV();if(!v)return;const an=analyze(v);if(an.hard){toast('هنوز '+fa(an.hard)+' نقص قطعی باقی است');return}
  const left=[[an.m.sgap,'پرت دانشجو'],[an.m.pgap,'پرت استاد'],[an.m.sdx,'روز اضافه‌ی دانشجو'],[an.m.pdx,'روز اضافه‌ی استاد']].filter(([n])=>n);
  if(!sure&&left.length){modal(`<div class="mh"><div><div class="eyebrow">نهایی کردن «${esc(v.name)}»</div><h3>تداخلی نمانده؛ این موارد ملایم باقی است</h3></div></div>
    <ul class="pvtr">${left.map(([n,t])=>`<li class="dn"><b>${t}</b> ${fa(n)}</li>`).join('')}</ul><p class="hint">با نهایی کردن، برچسب پیش‌نویس برداشته می‌شود؛ بعداً هم می‌توانید ویرایشش کنید.</p>
    <div class="row" style="justify-content:flex-end;gap:8px;margin-top:14px"><button class="btn ghost" data-act="close">بعداً</button><button class="btn pri" data-act="vfinalok">نهایی کن</button></div>`,'480px');return}
  v.ok=true;v.final=true;closeModal(true);save();toast(`«${v.name}» نهایی شد`);render()}
function liftSes(sid){const v=activeV(),x=sesMap()[sid];if(!v||!x)return;remember(v,[sid],`«${title(x,v)}» ${gLabel(x)} به سینی رفت`);
  delete v.assign[sid];v.transit=sid;lastMove.text=`«${title(x,v)}» ${gLabel(x)} به سینی رفت — در گروه دیگرِ همین ترم رها کنید`;save();render()}
// move a class (all its sessions, with its professor) from its group to group G of the same term;
// G's class of that course goes to the tray and now belongs to the source group
function transferSes(sid,gid,d,s,kl){const v=activeV(),sm=sesMap(),x=sm[sid];if(!v||!x)return;
  const c=x.c,g2=c.groups.find(g=>g.id===gid);if(!g2)return;
  const need=needOf(x.co,g2);
  if(kl==null){if(need>1){const opts=[...Array(need).keys()].map(k=>{const sec=`${c.id}:${x.co.id}:${g2.id}:${k}`,p=profById(v.profMap[sec]),a=v.assign[`${sec}:0`];
      return`<button class="exopt" data-act="xferpick" data-sid="${sid}" data-g="${gid}" data-d="${d}" data-s="${s}" data-kl="${k}"><b>کلاس ${fa(k+1)} — ${esc(p?p.name:'بدون استاد')}</b><span>${a&&a.d!=null?DN[a.d]+' '+tspan(a.s,x.h):'جای‌گذاری‌نشده'}</span></button>`}).join('');
      modal(`<div class="mh"><div><div class="eyebrow">جابه‌جایی بین گروه‌ها</div><h3>کدام کلاسِ گروه ${esc(g2.name)} جایش را بدهد؟</h3></div></div><p class="hint">«${esc(x.co.name)}» در این گروه ${fa(need)} کلاس دارد. کلاسی که انتخاب کنید به سینی می‌رود و از این به بعد مال گروه ${esc(x.g.name)} است.</p><div class="exopts">${opts}</div>`,'520px');return}
    kl=0}
  const secA=x.sec,secB=`${c.id}:${x.co.id}:${g2.id}:${kl}`,nJ=x.nJ;
  const sA=[...Array(nJ).keys()].map(j=>`${secA}:${j}`),sB=[...Array(nJ).keys()].map(j=>`${secB}:${j}`);
  remember(v,[...sA,...sB],'');
  const oldA=sA.map(k=>v.assign[k]),oldB=sB.map(k=>v.assign[k]),pA=v.profMap[secA],pB=v.profMap[secB];
  // B takes A's class: the dropped session at the new time, the other sessions at the times they already had
  sA.forEach((k,j)=>{if(j===x.j)return;if(oldA[j]&&oldA[j].d!=null)v.assign[sB[j]]={...oldA[j]};else delete v.assign[sB[j]]});
  if(pA)v.profMap[secB]=pA;else delete v.profMap[secB];
  // A gets B's former class, unplaced, with B's former professor
  sA.forEach(k=>{delete v.assign[k]});if(pB)v.profMap[secA]=pB;else delete v.profMap[secA];
  delete v.assign[sB[x.j]];
  v.transit=null;
  moveSesRaw(v,sm[sB[x.j]],d,s);
  lastMove.text=`«${x.co.name}» با استادش از گروه ${x.g.name} به گروه ${g2.name} رفت؛ کلاس قبلیِ گروه ${g2.name} در سینیِ گروه ${x.g.name} است`;
  closeModal(true);save();render()}
function moveSesRaw(v,x,d,s){if(!x)return;if(brks()[s]){let i=s;while(i<slots().length&&brks()[i])i++;s=i}
  const old=v.assign[x.sid];let r=old&&old.r;const R=r&&roomById(r);const cells=cellsLoose(s,x.h);
  if(!R||!allowed(x.type).includes(R.type)||clash(d,cells,roomUse(r,x.sid))||cells.some(c=>(R.na||[]).includes(d+'-'+c)))r=freeRoom(x,d,s,x.sid);
  v.assign[x.sid]={d,s,r}}
function undoMove(){const v=activeV();if(!lastMove||!v||lastMove.vid!==v.id)return;const sn=lastMove.snap;
  for(const[k,a]of Object.entries(sn.assign)){if(a)v.assign[k]=a;else delete v.assign[k]}v.profMap=sn.profMap;S.locks=sn.locks;lastMove=null;save();render();toast('برگردانده شد')}

// session dialog
function openSes(sid){const v=activeV(),x=sesMap()[sid];if(!x)return;const a=v.assign[sid];const L=timeLockOf(x);const pid=pidOf(x,v);
  const an=analyze(v);const its=an.items.filter(i=>i.sids.includes(sid));const el=eligOf(x.co.name);
  modal(`<div class="mh"><div><div style="font-size:12px;color:var(--acc);font-weight:800">${esc(gLabel(x))}${x.nJ>1?` — جلسه‌ی ${fa(x.j+1)} از ${fa(x.nJ)}`:''}</div><h3>${esc(x.co.name)}</h3></div><button class="x" data-act="close">×</button></div>
  <div class="sd"><span class="l">استاد</span><span><select id="sd-p" style="width:100%">${el.map(e=>`<option value="${e.p.id}" ${e.p.id===pid?'selected':''}>${esc(e.p.name)} — اولویت ${fa(e.t.pri||1)}</option>`).join('')}${pid&&!el.some(e=>e.p.id===pid)?`<option value="${pid}" selected>${esc(profById(pid)?.name||'—')}</option>`:''}</select></span>
   <span class="l">مدت</span><span>${fa(x.h)}H، ${x.type}${x.need>1?`، بخش ${fa(x.kl+1)} از ${fa(x.need)} (${fa(x.size)} نفر)`:''}</span>
   <span class="l">روز و ساعت</span><span class="row"><select id="sd-d">${days().map(d=>`<option value="${d}" ${a&&a.d===d?'selected':''}>${DN[d]}</option>`).join('')}</select><select id="sd-s">${slots().map((s,i)=>s.brk?'':`<option value="${i}" ${a&&a.s===i?'selected':''}>${fa(s.start)}</option>`).join('')}</select></span>
   <span class="l">کلاس</span><span><select id="sd-r" style="width:100%"><option value="">—</option>${S.rooms.filter(r=>allowed(x.type).includes(r.type)).map(r=>`<option value="${r.id}" ${a&&a.r===r.id?'selected':''}>${esc(rName(r))}، ${esc(r.type)}، ${fa(r.cap)} نفر</option>`).join('')}</select></span>
   <span class="l">قفل زمان و استاد</span><span><button class="tog ${L?'on':''}" id="sd-l"></button></span></div>
  <p class="hint" style="color:var(--mute);font-size:12px;margin:10px 0 0">تغییر استاد روی همه‌ی جلسه‌های این بخش اعمال می‌شود.${x.need>1?' قفل زمان برای همه‌ی بخش‌های موازی این جلسه است.':''}</p>
  ${its.length?`<ul class="dx" style="margin-top:14px">${its.map(i=>`<li><span class="lv ${i.lvl}">${{hard:'قطعی',soft:'نرم',warn:'هشدار'}[i.lvl]}</span><span>${esc(i.text)}</span></li>`).join('')}</ul>`:''}
  <div class="row" style="margin-top:18px;justify-content:space-between"><button class="btn sm ghost" data-act="unplace" data-sid="${sid}">برداشتن از جدول</button><button class="btn pri" data-act="sdsave" data-sid="${sid}">اعمال</button></div>`,'520px');
  $('#sd-l').onclick=e=>e.currentTarget.classList.toggle('on')}

// ================= success score + follow-ups =================
let fxOpen=false;
function successOf(an){const T=Math.max(1,an.total),bad=an.bad.size+an.un.length,soft=new Set([...an.soft,...(an.softDay||[])].filter(s=>!an.bad.has(s))).size;
  const p=Math.max(0,Math.min(100,Math.round(100*(1-bad/T-0.25*soft/T))));
  const k=p>=95?['g','عالی']:p>=85?['g','خوب']:p>=70?['w','قابل قبول']:['r','نیازمند اصلاح'];return{p,k:k[0],lbl:k[1],ok:T-bad,T,soft}}
function followups(V,an){const out=[],by={},PCf=patChoice(V);
  an.items.forEach(i=>{if(!i.meta)return;(by[i.meta.k]??=[]).push(i)});
  const SMm=sesMap(),A=V.assign||{},sl=slots();
  const secCo={};sessions().forEach(x=>secCo[x.sec]=x.co);const secCount={};Object.entries(V.profMap||{}).forEach(([sec,pid])=>{const co=secCo[sec];if(!pid||!co)return;const k=pid+'|'+cname(co.name);secCount[k]=(secCount[k]||0)+1});
  // when exactly a session sits: «دوشنبه ۰۸:۰۰ تا ۱۲:۱۰»
  const when=x=>{const a=A[x.sid];if(!a||a.d==null)return'';return`${DN[a.d]} ${tspan(a.s,x.h)}`};
  const freeAt=(p,x)=>{const a=A[x.sid];if(!a)return false;const na=new Set(effNA(p,V,PCf));return cellsLoose(a.s,x.h).every(s=>!na.has(a.d+'-'+s))};
  const busyAt=(pid,x)=>{const a=A[x.sid];const c=new Set(cellsLoose(a.s,x.h));return sessions().some(y=>y.sid!==x.sid&&pidOf(y,V)===pid&&A[y.sid]&&A[y.sid].d===a.d&&cellsLoose(A[y.sid].s,y.h).some(s=>c.has(s)))};
  // eligible teachers with spare capacity who are actually free at that exact time
  const altFor=(x,exclude)=>eligOf(x.co.name).filter(e=>e.p.id!==exclude&&(!num(e.t.max)||(secCount[e.p.id+'|'+cname(x.co.name)]||0)<num(e.t.max))&&freeAt(e.p,x)&&!busyAt(e.p.id,x)).slice(0,2).map(e=>e.p.name);
  const newProf=(x)=>`استاد تازه برای «${x.co.name}» (${gLabel(x)}) بگیرید که ${when(x)} آزاد باشد؛ در «استادها» اضافه‌اش کنید و این درس را با اولویت ۱ برایش بزنید.`;
  const list=a=>a.length>3?a.slice(0,3).join('، ')+' و '+fa(a.length-3)+' مورد دیگر':a.join('، ');
  const add=(lvl,title,opts,n)=>out.push({lvl,title,opts:opts.filter(Boolean),n});
  const g1=(arr,f)=>{const m={};arr.forEach(i=>{const k=f(i);(m[k]??=[]).push(i)});return m};
  // ---- hard
  Object.entries(g1(by.pna||[],i=>i.meta.pid)).forEach(([pid,L])=>{const P=profById(pid),x=L[0].meta.x,alt=altFor(x,pid);
    add('hard',`${P?.name}: ${fa(L.length)} جلسه در زمانی که در دسترس نیست`,[
      `${P?.name} این ${L.length>1?'زمان‌ها':'زمان'} را آزاد کند: ${list(L.map(i=>`«${i.meta.x.co.name}» ${when(i.meta.x)}`))}.`,
      alt.length?`همین جلسه را به ${alt.join(' یا ')} بدهید؛ ${when(x)} آزادند و ظرفیت «${x.co.name}» را دارند.`:'',
      newProf(x)],L.length)});
  Object.entries(g1(by.ovp||[],i=>i.meta.key)).forEach(([pid,L])=>{const P=profById(pid);const[av]=P?avStat(P):[0];const h=sessions().filter(x=>pidOf(x,V)===pid).reduce((a,x)=>a+x.h,0);
    const x=SMm[L[0].meta.arr[1]]||SMm[L[0].meta.arr[0]];const alt=x?altFor(x,pid):[];
    add('hard',`${P?.name}: ${fa(L.length)} کلاس هم‌زمان`,[
      `${fa(h)} بازه کلاس دارد و ${fa(av)} بازه در دسترس است${h>av*0.85?' — وقتش تقریباً پر است':''}.`,
      x&&alt.length?`«${x.co.name}» ${gLabel(x)} (${when(x)}) را به ${alt.join(' یا ')} بدهید.`:'',
      P?`یک روز دیگر به دسترسی ${P.name} اضافه شود تا موتور بتواند کلاس‌ها را از هم جدا کند.`:'',
      x?newProf(x):''],L.length)});
  Object.entries(g1(by.ovr||[],i=>roomById(i.meta.key)?.type||'—')).forEach(([t,L])=>{const fb=(S.settings.fallback[t]||[]);const x=SMm[L[0].meta.arr[0]];
    add('hard',`کمبود کلاس ${t}: ${fa(L.length)} تداخل کلاس`,[
      x?`یک کلاس ${t} دیگر برای ${when(x)} پیدا کنید و در «کلاس‌ها» اضافه کنید.`:`یک کلاس ${t} دیگر اضافه کنید.`,
      'ساعت‌های بسته‌ی کلاس‌های '+t+' را اگر می‌شود آزاد کنید.',
      fb.length?'':`در «کلاس‌ها ← تنظیمات بیشتر» برای ${t} کلاس جایگزین بزنید.`],L.length)});
  Object.entries(g1(by.ovg||[],i=>i.meta.key)).forEach(([k,L])=>{const[c,g]=k.split(':');const C=S.cohorts.find(z=>z.id===c);const x=SMm[L[0].meta.arr[0]];
    add('hard',`${C?.name} گروه ${C?.groups.find(z=>z.id===g)?.name}: ${fa(L.length)} کلاس هم‌زمان`,[
      x?`${L[0].meta.arr.map(s=>'«'+SMm[s]?.co.name+'»').join(' و ')} هر دو ${when(x)} افتاده‌اند.`:'',
      `سقف روز ${C?.name} را از ${fa(num(C?.maxDays))} به ${fa(num(C?.maxDays)+1)} برسانید یا «سقف روز دانشجو» را قابل انعطاف کنید.`],L.length)});
  Object.entries(g1(by.rna||[],i=>i.meta.rid)).forEach(([rid,L])=>{const R=roomById(rid);
    add('hard',`${rName(R)}: ${fa(L.length)} جلسه در زمان بسته`,[`${rName(R)} را این زمان‌ها آزاد کنید: ${list(L.map(i=>when(i.meta.x)))}.`,`یا یک کلاس ${R?.type} دیگر برای همین زمان‌ها اضافه کنید.`],L.length)});
  Object.entries(g1(by.nop||[],i=>i.meta.x.co.name)).forEach(([co,L])=>{const x=L[0].meta.x;const el=eligOf(co);
    add('hard',`«${co}»: ${fa(L.length)} بخش بدون استاد`,[
      el.length?`«حداکثر بخش» یکی از ${list(el.map(e=>e.p.name))} را برای این درس ${fa(L.length)} عدد بالا ببرید.`:'',
      `استاد تازه برای «${co}» بگیرید که بتواند ${fa(L.length)} بخش (${list([...new Set(L.map(i=>gLabel(i.meta.x)))])}) را بدهد${when(x)?'؛ مثلاً '+when(x):''}.`],L.length)});
  (by.pmax||[]).forEach(i=>add('hard',i.text,['سقف بخش این استاد را یک عدد بالا ببرید.','یا یک بخش را به استاد دیگری از همین درس بدهید.'],1));
  (by.hx||[]).forEach(i=>add('hard',i.text,[`سقف H روزانه‌ی ${i.meta.who} را بالا ببرید.`,`یا یک روز دیگر به دسترسی ${i.meta.who} اضافه شود.`],1));
  Object.entries(g1((by.sameday||[]).concat((by.adj||[]).filter(i=>i.lvl==='hard')),i=>i.meta.x.co.name)).forEach(([co,L])=>{const x=L[0].meta.x,P=profById(pidOf(x,V));
    add('hard',`«${co}» ${gLabel(x)}: جلسه‌ها در یک روز`,[P?`${P.name} فقط ${fa(new Set(days().filter(d=>slots().some((s,i)=>!s.brk&&!effNA(P,V,PCf).includes(d+'-'+i)))).size)} روز در دسترس است؛ یک روز دیگر آزاد کند.`:'',newProf(x)],L.length)});
  ['sgap','pgap','pdays'].forEach(k=>{const L=(by[k]||[]).filter(i=>i.lvl==='hard');if(L.length)add('hard',`«${RULES[k]}» قطعی است و ${fa(L.length)} بار شکسته`,['در «تنظیمات ← سلسله‌مراتب قوانین» آن را قابل انعطاف کنید.','یا ظرفیت بیشتری بدهید: کلاس، استاد یا یک روز بیشتر.'],L.length)});
  Object.entries(g1(by.un||[],i=>i.meta.x.co.name)).forEach(([co,L])=>add('hard',`«${co}»: ${fa(L.length)} جلسه جای‌گذاری نشده`,['زمانی پیدا نشد که استاد، کلاس و گروه هم‌زمان آزاد باشند.','محدودیت‌های درس (روز، ساعت، کلاس ثابت) یا دسترسی استاد را بازتر کنید.',`یا استاد تازه برای «${co}» با روزهای دسترسی متفاوت اضافه کنید.`],L.length));
  // ---- soft
  const sm=(k,f)=>{const L=(by[k]||[]).filter(i=>i.lvl==='soft');if(L.length)f(L)};
  {const L=by.sdays||[];if(L.length)add(L.some(i=>i.lvl==='hard')?'hard':'soft',`سقف روز دانشجو در ${fa(L.length)} گروه شکسته`,(()=>{const RES=[];return L.map(i=>dayPlan(V,i,RES))})(),L.length)}
  sm('pdays',L=>add('soft',`سقف روز استاد در ${fa(L.length)} استاد شکسته`,[`${L.map(i=>`${i.meta.who} (${fa(i.meta.nd)} روز به جای ${fa(i.meta.max)})`).join('، ')}.`,'بخشی از درس‌هایشان را به هم‌درس‌ها بدهید یا سقف روزشان را بالا ببرید.'],L.length));
  sm('sgap',L=>{const tot=L.reduce((a,i)=>a+i.meta.g,0);add('soft',`پرت دانشجو: ${fa(tot)} بازه`,[`${list(L.map(i=>`${i.meta.who} ${DN[i.meta.d]}`))}.`,'«پرت دانشجو» را در سلسله‌مراتب بالاتر ببرید یا یک نسخه‌ی دیگر بگیرید.'],L.length)});
  sm('pgap',L=>{const m={};L.forEach(i=>{const k=i.meta.who+' '+DN[i.meta.d];m[k]=(m[k]||0)+i.meta.g});const top=Object.entries(m).sort((a,b)=>b[1]-a[1]);const tot=top.reduce((a,x)=>a+x[1],0);
    add('soft',`پرت استاد: ${fa(tot)} بازه`,[`بیشترین: ${top.slice(0,3).map(([n,g])=>`${n} (${fa(g)} بازه)`).join('، ')}.`,'اگر این استادها نیمه‌روز دیگری هم در دسترس باشند، کلاس‌هایشان فشرده‌تر می‌شود.'],L.length)});
  sm('adj',L=>add('soft',`${fa(L.length)} درس با جلسه‌های پشت‌سرهم`,[`${list([...new Set(L.map(i=>'«'+i.meta.x.co.name+'» '+gLabel(i.meta.x)))])}.`,'با یک روز دیگر دسترسی برای استادشان، جلسه‌ها فاصله می‌گیرند.'],L.length));
  if(an.m.pri>0)add('soft',`اولویت استادها: ${fa(an.m.pri)} پله فاصله از اولویت ۱`,['بعضی بخش‌ها به استاد اولویت پایین‌تر رسیده‌اند.','«حداکثر بخش» استادهای اولویت ۱ را بالا ببرید یا روزهای در دسترسشان را بیشتر کنید.'],0);
  (by.cap||[]).length&&add('soft',`${fa(by.cap.length)} جلسه در کلاس کوچک‌تر از گروه`,['کلاس بزرگ‌تر از همان نوع اضافه کنید یا گروه را کوچک‌تر کنید.'],by.cap.length);
  return out.sort((a,b)=>(a.lvl==='hard'?0:1)-(b.lvl==='hard'?0:1)||b.n-a.n)}
function fxbarHTML(v,an){const s=successOf(an),F=followups(v,an),h=F.filter(f=>f.lvl==='hard').length,so=F.length-h;
  return`<details class="fxbar ${s.k}" id="fxbar" ${fxOpen?'open':''}><summary>
   <span class="fx-score"><b>${fa(s.p)}٪</b><span>موفقیت چینش، ${s.lbl}</span></span>
   <span class="fx-meter"><i style="width:${s.p}%"></i></span>
   <span class="fx-sub">${fa(s.ok)} از ${fa(s.T)} جلسه بی‌نقص قطعی${s.soft?`، ${fa(s.soft)} با نقص ملایم`:''}</span>
   <span class="fx-cnt">${F.length?`پیگیری‌ها: ${h?`<em class="r">${fa(h)} قطعی</em>`:''}${so?`<em class="w">${fa(so)} ملایم</em>`:''}`:'<em class="g">پیگیری لازم نیست</em>'}</span></summary>
   ${F.length?`<ol class="fx-list">${F.map(f=>`<li class="${f.lvl}"><span class="lv ${f.lvl==='hard'?'err':'warn'}">${f.lvl==='hard'?'قطعی':'ملایم'}</span><div><b>${esc(f.title)}</b><ul class="fx-opts">${f.opts.map(o=>{const k=o.indexOf(' — ');return`<li>${k>0&&k<40?`<b class="fx-who">${esc(o.slice(0,k))}</b>${esc(o.slice(k))}`:esc(o)}</li>`}).join('')}</ul></div></li>`).join('')}</ol>`:''}</details>`}

// ---- exact plan for one group that comes more days than its cap: try to empty its lightest days
function dayPlan(V,item,RES=[]){const A=V.assign||{},all=sessions(),sl=slots(),brk=brks(),ds=days(),PCd=patChoice(V);
  const who=item.meta.who,max=item.meta.max;
  const mine=all.filter(x=>`${x.c.name} گروه ${x.g.name}`===who&&A[x.sid]&&A[x.sid].d!=null);if(!mine.length)return`${who}: —`;
  const gk=gKey(mine[0]);
  // occupancy of everything else
  const occ={};const mark=(k,d,c,sid)=>((occ[k+'|'+d+'-'+c]??=new Set).add(sid));
  all.forEach(x=>{const a=A[x.sid];if(!a||a.d==null)return;cellsLoose(a.s,x.h).forEach(c=>{mark('g'+gKey(x),a.d,c,x.sid);const p=pidOf(x,V);if(p)mark('p'+p,a.d,c,x.sid);if(a.r)mark('r'+a.r,a.d,c,x.sid)})});
  const busy=(k,d,c,ign)=>[...(occ[k+'|'+d+'-'+c]||[])].some(s=>!ign.has(s));
  const tm=(d,s,h)=>`${DN[d]} ${tspan(s,h)}`;
  const byDay={};mine.forEach(x=>(byDay[A[x.sid].d]??=[]).push(x));
  const used=Object.keys(byDay).map(Number),need=used.length-max;
  const order=used.slice().sort((a,b)=>byDay[a].reduce((t,x)=>t+x.h,0)-byDay[b].reduce((t,x)=>t+x.h,0));
  const moves=[],blocks=[];let freed=0;
  for(const d0 of order){if(freed>=need)break;
    const keep=used.filter(d=>d!==d0&&!order.slice(0,freed).includes(d));
    // move units: parallel sections of one course-session move together
    const units={};byDay[d0].forEach(x=>(units[x.grp]??=[]).push(x));
    const plan=[],fail=[];const tmp=RES,mark0=RES.length;
    for(const U of Object.values(units)){const ign=new Set(U.map(x=>x.sid)),h=U[0].h;let ok=null;
      for(const d of keep){if(ok)break;
        if(U.some(x=>mine.some(y=>y.sec===x.sec&&y.sid!==x.sid&&A[y.sid].d===d)))continue; // sessions of a section stay on different days
        for(let s=0;s<sl.length&&!ok;s++){const cs=cellsOf(s,h,brk);if(!cs)continue;
          if(cs.some(c=>busy('g'+gk,d,c,ign)||tmp.some(t=>t.d===d&&t.cs.includes(c)&&t.k==='g')))continue;
          const usedR=new Set();let good=true;const rr=[];
          for(const x of U){const pid=pidOf(x,V),P=profById(pid);
            if(P&&cs.some(c=>effNA(P,V,PCd).includes(d+'-'+c)||busy('p'+pid,d,c,ign)||tmp.some(t=>t.d===d&&t.k==='p'+pid&&t.cs.includes(c)))){good=false;break}
            const R=S.rooms.find(r=>!usedR.has(r.id)&&allowed(x.type).includes(r.type)&&num(r.cap)>=x.size&&cs.every(c=>!(r.na||[]).includes(d+'-'+c)&&!busy('r'+r.id,d,c,ign)&&!tmp.some(t=>t.d===d&&t.k==='r'+r.id&&t.cs.includes(c))));
            if(!R){good=false;break}usedR.add(R.id);rr.push([x,pid,R])}
          if(good){ok={d,s,cs,rr}}}}
      if(ok){tmp.push({d:ok.d,cs:ok.cs,k:'g'});ok.rr.forEach(([x,pid,R])=>{if(pid)tmp.push({d:ok.d,cs:ok.cs,k:'p'+pid});tmp.push({d:ok.d,cs:ok.cs,k:'r'+R.id})});
        plan.push(`«${U[0].co.name}» از ${tm(d0,A[U[0].sid].s,h)} به ${tm(ok.d,ok.s,h)}${ok.rr.length>1?' (هر دو بخش)':''} در ${ok.rr.map(z=>rName(z[2])).join(' و ')}`)}
      else{// what blocks this unit, and the exact fix
        const fixes=[];const seen=new Set();
        U.forEach(x=>{const pid=pidOf(x,V),P=profById(pid);if(!P||seen.has(pid))return;seen.add(pid);
          const off=keep.filter(d=>!sl.some((s,i)=>!s.brk&&!effNA(P,V,PCd).includes(d+'-'+i)));
          const alt=eligOf(x.co.name).filter(e=>e.p.id!==pid&&(!num(e.t.max)||all.filter(y=>pidOf(y,V)===e.p.id&&cname(y.co.name)===cname(x.co.name)&&y.j===0).length<num(e.t.max))&&keep.some(d=>sl.filter((s,i)=>!s.brk&&!(e.p.na||[]).includes(d+'-'+i)).length>=h)).slice(0,2).map(e=>e.p.name);
          if(off.length)fixes.push(`${P.name} ${off.map(d=>DN[d]).join(' یا ')} هم بیاید${alt.length?`، یا این بخش را به ${alt.join(' یا ')} بدهید`:''}`);
          else fixes.push(`${P.name} در ${keep.map(d=>DN[d]).join('/')} ${fa(h)} ساعت پیوسته‌ی آزاد هم‌زمان با کلاس خالی ندارد؛ یک نیمه‌روز دیگر از همین روزها را آزاد کند${alt.length?`، یا این بخش را به ${alt.join(' یا ')} بدهید`:''}`)});
        if(!fixes.length)fixes.push(`در ${keep.map(d=>DN[d]).join('/')} کلاس ${U[0].type} خالی نیست؛ یک کلاس ${U[0].type} دیگر اضافه کنید`);
        fail.push(`«${U[0].co.name}» (${tm(d0,A[U[0].sid].s,h)}) جا نمی‌شود: ${fixes.join('؛ ')}`)}}
    if(!fail.length){freed++;moves.push(`${DN[d0]} خالی می‌شود: ${plan.join('، ')}`)}
    else{RES.splice(mark0);blocks.push({d0,fail,plan})}}
  const head=`${who} — ${fa(used.length)} روز به جای ${fa(max)}: `;
  const parts=[...moves];
  for(const b of blocks){if(parts.length>=need)break;
    parts.push(`برای خالی شدن ${DN[b.d0]}، ${b.fail.join(' | ')}`)}
  if(freed>=need)return head+parts.join('. ')+'. استاد و کلاس در زمان تازه آزادند.';
  return head+parts.join('. ')+(parts.length<need?`. بقیه‌ی روزها هم درس‌های سنگین دارند؛ اگر نمی‌شود، سقف روز را ${fa(used.length)} کنید`:'')+'.'}

// ================= hybrid engine: fast search → exact CP-SAT (proof, diagnosis, decision, optimum) =================
// stages: fast search, then one step per rule in the operator's order of importance (settings), then the details
const EX_NAMES={vroom:'کم کردن «کلاس کمبود»',pmin:'حداقل کد استاد اجباری',pmust:'کد بیشتر برای استاد اجباری',pdiv:'کم‌تنوعی درس استاد',ppat:'ترجیح الگوی دسترسی استاد',place:'جای دادن همه‌ی جلسه‌ها',sdays:'سقف روز دانشجو',sgap:'پرت دانشجو',pgap:'پرت زمانی استاد',pdays:'سقف روز استاد',minor:'جزئیات'};
const EX_DESC={vroom:'تا جای ممکن کلاس واقعی؛ بقیه در گزارش کمبود کلاس',pmin:'هر استاد اجباری که «حداقل کد» دارد دست‌کم همین تعداد گروه بگیرد',pmust:'استادهای اجباریِ بدون عدد تا جای ممکن کد بگیرند',pdiv:'هر استاد تا جای ممکن گروه‌هایش را از درس‌های کمتری بگیرد (مثلاً ۳ کد از یک درس به‌جای ۳ درس متفاوت)',ppat:'استادهایی که چند الگوی دسترسی دارند، تا جای ممکن الگوی با اولویت بهتر را بگیرند',place:'اگر نقطه‌ی شروع تداخل دارد، اول هر جلسه یک جای بی‌تداخل پیدا می‌کند',sdays:'هر گروه تا جای ممکن در سقف روزش؛ اگر نشد، فقط همان گروه',sgap:'کم کردن فاصله‌ی خالی بین کلاس‌های دانشجو',pgap:'کم کردن فاصله‌ی خالی استادها',pdays:'روزهای حضور استاد در سقفش',minor:'اولویت استاد، موازی بودن، کلاس جایگزین'};
let EX_STAGES=[];
function exPlan(){EX_STAGES=[{k:'fast',t:'جست‌وجوی سریع',d:'یک چینش کامل، به‌عنوان نقطه‌ی شروع'},{k:'place',t:'پله‌ی صفر: '+EX_NAMES.place,d:EX_DESC.place},...(S.profs.some(p=>p.must&&num(p.minK)>0)?[{k:'pmin',t:'قطعی: '+EX_NAMES.pmin,d:EX_DESC.pmin}]:[]),...exImp().filter(k=>k!=='pmust'||S.profs.some(p=>p.must&&!(num(p.minK)>0))).map((k,i)=>({k,t:`پله‌ی ${fa(i+1)}: ${EX_NAMES[k]}`,d:EX_DESC[k]})),...(S.settings.virtRooms!==false?[{k:'vroom',t:'پله‌ی آخر: '+EX_NAMES.vroom,d:EX_DESC.vroom}]:[]),{k:'minor',t:'جزئیات',d:EX_DESC.minor}]}
let exW=null;
// Safari (and every iPhone/iPad browser) runs on WebKit, whose WebAssembly engine runs this solver very slowly and its memory
// keeps growing until the page is killed — so there the exact stage is not started
const EX_WEBKIT=/AppleWebKit/.test(navigator.userAgent)&&!/(Chrome|Chromium|Edg)\//.test(navigator.userAgent);
function exAvailable(){if(window.CLASSORT_ENGINE)return !EX_WEBKIT;return !EX_WEBKIT&& !!(document.getElementById('cpsat-wk')&&document.getElementById('cpsat-wk').textContent.length>1000&&window.DecompressionStream)}
function exAssets(){if(window.CLASSORT_ENGINE)return window.CLASSORT_ENGINE.assets;try{return JSON.parse(document.getElementById('cpsat-assets').textContent)}catch(e){return null}}
function exStage(k){return running&&running.exact?running.st[k]:null}
function exSet(k,o){if(!running||!running.exact)return;const s=running.st[k];Object.assign(s,o);if(o.state==='run'){running.cur=k;s.t0=performance.now();s.skipReq=false}drawExact()}
const exImp=()=>{const K=['ppat','sdays','sgap','pgap','pdays','pdiv','pmust'];const r=[...(S.settings.relax||[])].reverse().filter(k=>K.includes(k));K.forEach(k=>{if(!r.includes(k))r.push(k)});return r};
function countsOf(V){const a=analyze(V);return{hard:a.hard,sgap:a.m.sgap,pgap:a.m.pgap,sdays:a.m.sdx,pdays:a.m.pdx,ppat:a.m.ppat,pdiv:a.m.pdiv,pmust:a.m.pmust,pmin:a.m.pmin,a}}
// lexicographic comparison in the order of the rule hierarchy: hard clashes, then rules by importance, then preferences
function scoreOf(V){const c=countsOf(V);return[c.hard,...exImp().map(k=>c[k]),c.a.m.pri*3+c.a.m.par*6+c.a.m.fb*3]}
const better=(a,b)=>{for(let i=0;i<a.length;i++){if(a[i]<b[i])return true;if(a[i]>b[i])return false}return false};

function generateExact(P,issues,errs){
  exPlan();const st={};EX_STAGES.forEach(s=>st[s.k]={state:'wait',text:'',p:0});
  running={exact:true,P,t0:performance.now(),f:0,log:[],shown:0,lastAt:0,finish:null,st,cur:'fast',best:null,heur:null,lastSol:null};lastLine='';
  logLine(`بررسی داده‌ها: ${errs.length?fa(errs.length)+' مشکل قطعی':'سالم'}${issues.length-errs.length?`، ${fa(issues.length-errs.length)} هشدار`:''}`,'done');
  running.tick=setInterval(()=>{pace();exCreep();drawExact();const R=running;if(R&&R.exact&&!R.finishing&&(performance.now()-R.t0)/1e3>=totMin()*60+30){R.timeup=true;closeModal(true);logLine(`سقف کل زمان (${fa(totMin())} دقیقه) تمام شد — بهترین چینشِ تا این لحظه نگه داشته شد`,'done');exFinish('enough')}},250);
  closeModal(true);render();
  // ---- stage 1: fast heuristic search
  exSet('fast',{state:'run'});
  const w=getWorker();const seed=12345,relax=S.settings.relax.filter(k=>!(S.settings.hard||[]).includes(k));
  w.onmessage=e=>{const d=e.data;if(!running)return;
    if(d.type==='log'){if(d.t==='hard')running.st.fast.text=d.x?'در حال ساختن نقطه‌ی شروع':'یک چینش کامل پیدا شد — در حال صیقل';return}
    if(d.type==='prog'){running.st.fast.p=Math.max(running.st.fast.p,Math.min(.97,(d.stage+d.f)/d.stages));return}
    if(d.type==='done'){
      const H={assign:d.res.assign,profMap:d.res.profMap,relaxed:d.res.relaxed||[]};const c=countsOf(H);
      running.heur=H;running.best={V:H,src:'fast'};
      const perfect=c.hard===0&&!c.sgap&&!c.pgap&&!c.sdays&&!c.pdays;
      exSet('fast',{state:'done',p:1,text:perfect?'چینش بی‌نقص پیدا شد':'نقطه‌ی شروع آماده شد'});
      logLine(perfect?'جست‌وجوی سریع: چینش بی‌نقص پیدا شد':'جست‌وجوی سریع تمام شد — حالا بررسی دقیق','done');
      if(!exAvailable()){exRescue(EX_WEBKIT?'سافاری موتور پله‌ای را اجرا نمی‌کند — برای بهترین نتیجه فایل را با Chrome باز کنید':'این مرورگر از باز کردن موتور دقیق پشتیبانی نمی‌کند');return}
      exStart(P,{...H,counts:{hard:c.hard,sgap:c.sgap,pgap:c.pgap,sdays:c.sdays,pdays:c.pdays}})}};
  // fast search: stops as soon as it is perfect, at most 1 minute (the ladder's own search is stronger after that)
  w.postMessage({P,relax,seed,maxMs:Math.min(MAXMS(),60000)});
}
function exStart(P,H){
  const A=exAssets();if(!A){exRescue('فایل موتور دقیق ناقص است');return}
  const url=window.CLASSORT_ENGINE?window.CLASSORT_ENGINE.worker:URL.createObjectURL(new Blob([document.getElementById('cpsat-wk').textContent],{type:'text/javascript'}));
  exW=new Worker(url);
  const small=P.sess.length<=60;
  exW.onerror=e=>{if(e&&e.preventDefault)e.preventDefault();if(running&&running.exact)exRescue('موتور دقیق در این مرورگر بالا نیامد'+(e&&e.message?' ('+e.message+')':''))};
  exW.onmessage=e=>{const{type}=e.data;let data=e.data.data;if(!running||!running.exact)return;const R=running;
    if(data&&typeof data.text==='string')data={...data,text:fa(data.text)};if(data&&typeof data.label==='string')data={...data,label:fa(data.label)};
    if(type==='stage'){R.clean=data.label==='clean';if(R.clean)return;if(!R.st[data.stage])return;if(R.st[data.stage].state==='done'&&data.label){R.st[data.stage].state='wait'}exSet(data.stage,{state:'run',p:0,shown:0,best:null,bound:null,b0:null,chunk:0,text:data.label==='alt'?'راه دیگر: این قانون کمتر، به قیمت قانون قبلی':data.label==='again'?'دور دیگری برای جزئیات':''});if(page==='solve')render()}
    else if(type==='stageDone'){exSet(data.stage,{state:data.skip?'skip':'done',p:1,text:data.text,warn:!!data.warn});
      if(R.lastSol&&!runTerm){S.autosave={ts:Date.now(),assign:R.lastSol.assign,profMap:R.lastSol.profMap,stage:data.stage,label:EX_NAMES[data.stage]||data.stage};save()}
      if(data.stage==='feas'&&!data.warn){exSet('diag',{state:'skip',text:'لازم نشد'});exSet('decide',{state:'skip',text:'لازم نشد'})}}
    else if(type==='substep'){const s=R.st[data.stage];s.sub=data.i;s.subT0=performance.now();s.text='در حال سنجش «'+data.label+'»'}
    else if(type==='chunk'){if(R.clean)return;const s=R.st[R.cur];if(s){if(data.n===1||s.tag!==data.tag){s.prT0=performance.now();if(data.n===1&&String(data.tag).startsWith('mix-'))s.mixI=(s.mixI==null?0:s.mixI+1);s.best=null;s.bound=null}s.tag=data.tag;s.chunk=data.n;s.tl=data.tl;s.budget=data.budget;s.chT0=performance.now()}}
    else if(type==='progress'){if(R.clean)return;const s=R.st[R.cur];if(s&&data.best!=null){s.best=data.best;s.bound=data.bound;s.b0??=data.best}}
    else if(type==='log')logLine(data.text,data.kind==='run'?'run':'done',data.key);
    else if(type==='solution'){R.lastImpAt=performance.now();R.lastSol={assign:data.assign,profMap:data.profMap,relaxed:['sgap','pgap','sdays','pdays']};R.met=data.met}
    else if(type==='preview')exPreview(data);
    else if(type==='cost')exCost(data);
    else if(type==='decide')exDecide(data);
    else if(type==='precompMiss'){window.__PRECOMP_MISS=(window.__PRECOMP_MISS||[]).concat(data);console.warn('CPSAT precompiled-codegen miss',data.length)}
    else if(type==='done'){R.exactOut=data;exFinish(data.why==='approved'?'approved':'done')}
    else if(type==='stopped')exFinish('stopped');
    else if(type==='startConflicts'){const lab=sid=>{const x=sessions().find(z=>z.sid===sid);return x?`«${x.co.name}» ${x.c.name} گروه ${x.g.name}`:sid};const L=(data.list||[]).filter(g=>g[0]!=='*');R.startConf=L.map(g=>g.map(lab).join(' + '));
      if(L.length)logLine(`${fa(L.length)} مورد از برنامه‌ی جست‌وجوی سریع با قانون‌های قطعی جور نبود و آن جلسه‌ها از نو چیده می‌شوند: ${R.startConf.slice(0,4).join('؛ ')}${L.length>4?' …':''}`,'done');
      if((data.list||[]).some(g=>g[0]==='*'))logLine('شروع از برنامه‌ی سریع ممکن نشد — موتور از حالت خالی شروع کرد','done');drawExact()}
    else if(type==='error'&&data&&data.code==='nosol'){const conf=R.startConf||[];
      modal(`<div class="mh"><h3 style="font-size:18px">برنامه‌ی دقیق پیدا نشد</h3><button class="x" data-act="close">×</button></div><p>موتور دقیق در مهلت ${fa(placeMin())} دقیقه‌ی پله‌ی صفر هیچ برنامه‌ی بدون تداخلی پیدا نکرد. حالا جست‌وجوی سریع ادامه پیدا می‌کند و بهترین پیش‌نویسش ذخیره می‌شود؛ نقص‌هایش در صفحه‌ی خروجی فهرست می‌شود.</p>${conf.length?`<p class="hint" style="color:var(--ink2)">جلسه‌هایی که با قانون‌های قطعی جور نبودند (معمولاً علتِ گیر کردن همین‌هاست):</p><ul class="causes">${conf.slice(0,12).map(c=>`<li>${esc(c)}</li>`).join('')}</ul>`:''}<p class="hint">راه‌حل: مهلت پله‌ی صفر را بیشتر کنید، یا محدودیت‌های همین درس‌ها (روز و ساعت، کلاس ثابت، دسترسی استاد، نصف شدن گروه) را بازتر کنید.</p><div class="row" style="justify-content:flex-end;margin-top:12px"><button class="btn pri" data-act="close">باشه</button></div>`,'620px');
      exRescue('موتور دقیق در مهلت پله‌ی صفر برنامه‌ی بدون تداخل پیدا نکرد')}
    else if(type==='error'){console.error('CPSAT',data&&data.code,data&&data.message);try{window.Classort&&Classort.reportError('ENGINE '+((data&&data.code)||'error'),(data&&data.message)||'',{engine:1})}catch(e){}R.exErr=(data&&data.message)||(data&&data.code)||'';if(data.code==='core'){logLine('حتی با انعطاف همه‌ی قوانین، چینش بدون تداخل وجود ندارد — بهترین نتیجه‌ی موجود نگه داشته شد','done');exFinish('error')}else exRescue('موتور دقیق با خطا متوقف شد'+(R.exErr&&!/^\w*@\[native code\]/.test(String(R.exErr))?': '+String(R.exErr).split('\n')[0].slice(0,140):''))}};
  exW.postMessage({type:'run',assets:A,P,cfg:{importance:exImp(),locks:[],placeMax:placeMin()*60,totalMax:Math.max(240,totMin()*60-(performance.now()-running.t0)/1e3-30)},H});
}
function exDecide(opts){exSet('decide',{state:'run',p:.5});
  const card=(o,i)=>`<button class="exopt" data-act="exchoose" data-i="${i}"><b>${o.rules.map((r,j)=>`${esc(o.names[j])} — حداکثر <em>${fa(o.vals[r])}</em>${r==='sgap'||r==='pgap'?' بازه':r==='sdays'||r==='pdays'?' روز اضافه':''}`).join('<br>')}</b>
    <i class="go">ادامه با این</i><span>${o.proven?'ثابت‌شده، ':'بهترین پیداشده، ثابت نشده، '}${o.mix?'ترکیبی، به ترتیب اهمیت قوانین':'فقط همین قانون منعطف می‌شود؛ بقیه قطعی می‌مانند'}${o.hardRelaxed.length?`، «${o.hardRelaxed.map(r=>RULES[r]).join('، ')}» قطعی است و فقط برای این اجرا منعطف می‌شود`:''}</span></button>`;
  modal(`<div class="mh"><div><div class="eyebrow" style="color:var(--err)">نتیجه‌ی بررسی دقیق</div><h3 style="font-size:19px">${opts.every(o=>o.proven)?'با این داده، چینش بی‌نقص ممکن نیست':'چینش بی‌نقص پیدا نشد'}</h3></div></div>
   <p class="hint" style="color:var(--ink2);margin:0 0 14px">${opts.every(o=>o.proven)?'این عددها ثابت‌شده‌اند: کمتر از آن‌ها با هیچ چینشی ممکن نیست.':'عددهای «ثابت نشده» بهترین چیزی است که در زمان هر مرحله پیدا شد؛ ممکن است کمتر هم ممکن باشد.'} برای ادامه یکی را انتخاب کنید.</p>
   <div class="exopts">${opts.map(card).join('')}</div>
   <div class="row" style="justify-content:flex-end;margin-top:16px"><button class="btn ghost" data-act="exstop">توقف — نتیجه‌ی موتور سریع بماند</button></div>`,'600px');
  running.decideOpts=opts}
function exChoose(i){if(!exW)return;closeModal(true);const o=running.decideOpts[i];exSet('decide',{state:'done',p:1,text:'ادامه با: '+o.rules.map((r,j)=>`${o.names[j]} ${fa(o.vals[r])}`).join('، ')});exW.postMessage({type:'decision',choice:+i})}
function exStopDecide(){if(!exW)return;closeModal(true);exW.postMessage({type:'decision',choice:null})}
// an exact run cut off (phone locked, tab closed): rebuild a version from the last autosaved stage
function asRestore(){const A=S.autosave;if(!A)return;const V={assign:A.assign,profMap:A.profMap,relaxed:[]};const a=analyze(V);
  const n=S.versions.length?Math.max(...S.versions.map(v=>v.n||0))+1:1;const relaxed=['sgap','sdays','pdays','pgap'].filter(k=>(k==='sgap'?a.m.sgap:k==='pgap'?a.m.pgap:k==='sdays'?a.m.sdx:a.m.pdx)>0);
  const Vn={id:uid(),n,name:'نسخه‌ی '+fa(n)+' — نیمه‌کاره',ts:A.ts,skipped:[],assign:A.assign,profMap:A.profMap,relaxed,sums:[],ok:a.hard===0,causes:[],seed:0,log:[],el:0,exact:{src:'exact',why:'autosave',proven:false,perfect:false,vals:{},stages:{}}};
  delete S.autosave;S.versions.push(Vn);S.active=Vn.id;save();toast(`«${Vn.name}» ساخته شد.`);render()}
// «همین کافی است»: keep the best timetable found so far
function exEnough(){if(!running||!running.exact)return;logLine('متوقف شد به درخواست شما — بهترین چینشِ تا این لحظه نگه داشته شد','done');exFinish('enough')}
function exFinish(why){const R=running;if(!R||!R.exact||R.finishing)return;R.finishing=true;
  if(exW){exW.terminate();exW=null}if(R.rescued&&why!=='fallback'&&worker){worker.terminate();worker=null}clearInterval(R.tick);
  let V=R.heur,src='fast',proof=null;
  const cand=R.exactOut&&!R.exactOut.keepHeuristic?R.exactOut:(why==='enough'&&R.lastSol?R.lastSol:null);
  if(why==='approved'&&cand){V={assign:cand.assign,profMap:cand.profMap,relaxed:['sgap','pgap','sdays','pdays']};src='exact'}else
  if(cand&&cand.assign){const Vc={assign:cand.assign,profMap:cand.profMap,relaxed:cand.relaxed||[]};if(!V||!better(scoreOf(V),scoreOf(Vc))){V=Vc;src='exact'}}
  if(R.exactOut)proof={proven:!!R.exactOut.proven,perfect:!!R.exactOut.perfect,relaxed:R.exactOut.relaxed||[],vals:R.exactOut.vals||{},obj:R.exactOut.obj,bound:R.exactOut.bound};
  if(!V){running=null;render();toast('موتور نتیجه‌ای نداد.');return}
  const a=analyze(V);const ok=a.hard===0;const el=performance.now()-R.t0;
  const n=S.versions.length?Math.max(...S.versions.map(v=>v.n||0))+1:1;
  const relaxed=['sgap','sdays','pdays','pgap'].filter(k=>(k==='sgap'?a.m.sgap:k==='pgap'?a.m.pgap:k==='sdays'?a.m.sdx:a.m.pdx)>0);
  const label=why==='fallback'?'بدون موتور دقیق (جست‌وجوی کامل)':proof&&proof.proven&&why==='done'?(proof.perfect?'بی‌نقص — همه‌ی قوانین برقرار است':'بهترین ممکن — ثابت‌شده'):why==='enough'?(R.timeup?'سقف کل زمان تمام شد — بهترین چینشِ تا آن لحظه':'متوقف به درخواست شما'):why==='approved'?'تأییدشده در پیش‌نمایش':'';
  logLine(`تمام شد در ${secTxt(el)}${label?' — '+label:''}`,'done');
  Object.values(R.st).forEach(s=>{if(s.state==='run'||s.state==='wait'){s.state=s.state==='run'?'cut':'skip'}});drawExact();
  setTimeout(()=>{
    const Vn={id:uid(),n,name:'نسخه‌ی '+fa(n)+(runTerm?` — ${runTerm} دوباره`:''),ts:Date.now(),skipped:runSkipped.slice(),assign:V.assign,profMap:V.profMap,relaxed,sums:[],ok,causes:[],seed:0,log:R.log.map(l=>({...l,state:'done'})),el,
      exact:{src,why,proven:!!(proof&&proof.proven&&why==='done'),perfect:!!(proof&&proof.perfect),vals:proof?proof.vals:{},stages:Object.fromEntries(Object.entries(R.st).map(([k,s])=>[k,{state:s.state,text:s.text}]))}};
    if(why==='approved'){Vn.final=true;Vn.ok=true}
    running=null;delete S.autosave;S.versions.push(Vn);S.active=Vn.id;lastMove=null;save();pvNotify(false);
    toast(Vn.exact.proven?(Vn.exact.perfect?'چینش بی‌نقص — همه‌ی قوانین برقرار است.':'بهترین چینش ممکن — ثابت‌شده.'):ok?'برنامه آماده شد.':'پیش‌نویس ناقص ذخیره شد.');if(why==='approved'){toast(`«${Vn.name}» نهایی شد`);go('output')}else render()},why==='fallback'?300:900)}
// smooth, stage-local progress: every stage fills its own bar; long proofs creep, never freeze
function exCreep(){const R=running;if(!R||!R.exact)return;const s=R.st[R.cur];if(!s||s.state!=='run')return;const now=performance.now(),el=(now-(s.t0||now))/1000;
  let tgt=s.p;
  if(R.cur==='fast')tgt=Math.max(s.p,.9*(1-Math.exp(-el/25)));
  else if(R.cur!=='fast'&&R.cur!=='opt'&&R.cur!=='diag'&&R.cur!=='decide'&&!R.rescued){const g=s.best!=null&&s.bound!=null&&s.b0!=null?(s.b0>s.bound?(s.b0-s.best)/(s.b0-s.bound):1):0;tgt=Math.max(.03,Math.min(.97,g))}
  else if(R.cur==='feas'){const pe=(now-(s.prT0||s.t0||now))/1000;tgt=s.budget?Math.min(.98,pe/s.budget):.92*(1-Math.exp(-el/45))}
  else if(R.cur==='diag'){const n=Math.max(1,s.steps||1),sub=s.sub||0,pe=(now-(s.prT0||s.subT0||now))/1000,fr=s.budget?Math.min(.98,pe/s.budget):.9*(1-Math.exp(-pe/30));tgt=(sub+(sub===n-1&&s.mixI!=null?(s.mixI+fr)/4:fr))/n}
  else if(R.cur==='decide')tgt=.5;
  else if(R.cur==='opt'){const g=s.best!=null&&s.bound!=null&&R.optB0!=null&&R.optB0>s.bound?1-(s.best-s.bound)/(R.optB0-s.bound):0;tgt=Math.max(.03,Math.min(.97,g))} // real: how much of the gap between the first answer and the proven bound is closed
  if(R.rescued&&R.cur==='minor')tgt=Math.max(s.p||0,.9*(1-Math.exp(-el/(MAXMS()/2400))));
  const cur=s.shown||0;if(R.cur!=='opt')tgt=Math.max(tgt,cur);s.shown=tgt>cur?cur+Math.max(.002,(tgt-cur)*.18):cur}
function exStepsHTML(R){const order=EX_STAGES.filter(s=>R.st[s.k].state!=='skip'||true);const n=EX_STAGES.length;
  const curI=EX_STAGES.findIndex(s=>s.k===R.cur);
  return`<div class="exhead"><b>مرحله‌ی ${fa(curI+1)} از ${fa(n)}</b><span>${esc(EX_STAGES[curI].t)}</span><span class="exclock" id="exclock">${secTxt(performance.now()-R.t0)}</span></div>
   <div class="exseg" style="grid-template-columns:repeat(${n},1fr)">${EX_STAGES.map(s=>{const x=R.st[s.k];const w=x.state==='done'||x.state==='skip'||x.state==='cut'?100:x.state==='run'?Math.round((x.shown||0)*100):0;return`<i class="${x.state}${x.state==='run'?' wave':''}"><b style="width:${w}%"></b></i>`}).join('')}</div>
   <ol class="exsteps">${EX_STAGES.map((s,i)=>{const x=R.st[s.k];const pct=Math.round((x.shown||0)*100);
     const sub=exSubText(s,x);
     const wave=x.state==='run';
     return`<li class="${x.state}${x.warn?' warn':''}"><span class="ico"></span><div><b>${esc(s.t)}</b><span>${esc(sub)}</span>${x.state==='run'?`<div class="exbar${wave?' wave':''}"><i style="width:${wave?'':pct+'%'}"></i></div>${s.k!=='fast'&&!R.rescued&&!R.pvOpen?`<button class="exskiplink" data-act="exskip">${x.skipReq?'بعد از این دور می‌رود…':'رد شدن از این پله ›'}</button>`:''}`:''}</div></li>`}).join('')}</ol>`}
function drawExact(){const R=running;if(!R||!R.exact)return;const box=$('#exbox');if(!box)return;
  const sig=R.cur+'|'+EX_STAGES.map(s=>{const x=R.st[s.k];return x.state+(x.warn?'!':'')+(x.state==='run'?'':x.text||'')}).join('|');
  if(box.dataset.sig!==sig||!box.firstChild){box.innerHTML=exStepsHTML(R);box.dataset.sig=sig}
  else{const c=box.querySelector('#exclock');if(c)c.textContent=secTxt(performance.now()-R.t0);
    const segs=box.querySelectorAll('.exseg i b');EX_STAGES.forEach((s,i)=>{const x=R.st[s.k];if(x.state==='run'&&segs[i])segs[i].style.width=Math.round((x.shown||0)*100)+'%'});
    const li=box.querySelector('.exsteps li.run');if(li){const s=EX_STAGES.find(z=>z.k===R.cur),x=R.st[R.cur],pct=Math.round((x.shown||0)*100);
      const t=li.querySelector('div>span');const nt=exSubText(s,x);if(t&&t.textContent!==nt)t.textContent=nt;
      const b=li.querySelector('.exbar:not(.wave) i');if(b)b.style.width=pct+'%';0}}
  const rl=$('#runlog');if(rl)syncLog(rl,visLog())}

function exSubText(s,x){if(x.state!=='run')return x.text||(x.state==='wait'?s.d:'');
  if(x.skipReq)return 'بعد از پایان دور فعلی، با بهترین جواب همین مرحله می‌رود مرحله‌ی بعد';
  const M=running&&running.met;if(running&&running.pvOpen)return 'منتظر تصمیم شما در پیش‌نمایش';
  const nums=x.best==null||!M?'':s.k==='place'?(M.drop?`فعلاً ${fa(M.drop)} جلسه بی‌جا`:'همه‌ی جلسه‌ها جا گرفتند'):s.k==='sdays'?(M.over?`فعلاً ${fa(M.over)} گروه بیش از سقف`:'همه‌ی گروه‌ها در سقف'):s.k==='minor'?`امتیاز جزئیات: ${fa(Math.round(x.best))}`:s.k in M?`فعلاً: ${fa(M[s.k])}${x.bound!=null&&x.bound>0&&s.k!=='sdays'?`، کمتر از ${fa(Math.round(x.bound))} ممکن نیست`:''}`:'';
  const ago=running&&running.lastImpAt?Math.round((performance.now()-running.lastImpAt)/1000):null;
  const when=ago==null?'':ago<5?'همین الان بهتر شد':`آخرین بهبود ${secTxt(ago*1000)} پیش`;
  return nums?[nums,when].filter(Boolean).join('، '):(x.text||s.d)}
// the exact engine could not run here: never hand over the 30-second draft — keep searching for the full time limit, and say why
function exRescue(reason){const R=running;if(!R||!R.exact||R.finishing)return;
  if(exW){exW.terminate();exW=null}
  if(R.rescued||!R.P){exFinish('fallback');return}R.rescued=true;R.exErr=reason;
  logLine(reason+' — جست‌وجوی کامل تا سقف زمان ادامه دارد (بدون اثبات)','done');
  const ks=EX_STAGES.map(s=>s.k).filter(k=>k!=='fast'&&k!=='minor');exSet(ks[0],{state:'cut',p:1,text:reason,warn:true});ks.slice(1).forEach(k=>exSet(k,{state:'skip',text:'بدون موتور دقیق ممکن نیست'}));
  exSet('minor',{state:'run',p:0,shown:0,text:`جست‌وجوی کامل تا ${fa(MAXMS()/60000)} دقیقه — نتیجه بهترین پیداشده است، نه ثابت‌شده`});
  const w=getWorker(),relax=S.settings.relax.filter(k=>!(S.settings.hard||[]).includes(k));
  w.onmessage=e=>{const d=e.data;if(!running||running!==R)return;
    if(d.type==='prog'){R.st.minor.p=Math.max(R.st.minor.p||0,Math.min(.97,(d.stage+d.f)/d.stages));return}
    if(d.type==='log'&&d.t==='hard'){R.st.minor.text=d.x?`نقص قطعی باقی‌مانده: ${fa(d.x)}`:'همه‌ی قوانین قطعی برقرار شد — در حال صیقل';return}
    if(d.type==='done'){const H={assign:d.res.assign,profMap:d.res.profMap,relaxed:d.res.relaxed||[]};if(!R.heur||better(scoreOf(H),scoreOf(R.heur)))R.heur=H;exFinish('fallback')}};
  w.postMessage({P:R.P,relax,seed:12345,maxMs:MAXMS()})}

// operator: keep this stage's best answer and go on
function exSkip(){const R=running;if(!R||!R.exact||!exW||R.cur==='fast')return;const s=R.st[R.cur];if(s.skipReq)return;s.skipReq=true;const bx=$('#exbox');if(bx)bx.dataset.sig='';exW.postMessage({type:'skip'});logLine('رفتن به مرحله‌ی بعد پس از پایان دور فعلی','run');drawExact()}

// ================= preview & cost windows (the engine waits for the answer) =================
const pvVer=d=>({name:'پیش‌نمایش',assign:d.sol.assign,profMap:d.sol.profMap,relaxed:['sgap','pgap','sdays','pdays']});
// days each group comes in vs its cap, and why an over-cap group could not be packed tighter
function pvGroupDays(V){const out=[],A=V.assign,all=sessions(),PCg=patChoice(V);
  S.cohorts.forEach(c=>c.groups.forEach(g=>{const L=all.filter(x=>x.c.id===c.id&&x.g.id===g.id&&A[x.sid]&&A[x.sid].d!=null);
    const dd=[...new Set(L.map(x=>A[x.sid].d))].sort((a,b)=>a-b),cap=num(c.maxDays);
    if(cap>0&&dd.length>cap){const why=[];const seen=new Set();
      L.forEach(x=>{const pid=V.profMap[x.sec],p=profById(pid);if(!p||seen.has(pid))return;seen.add(pid);const na=new Set(effNA(p,V,PCg));
        const av=days().filter(d=>slots().some((s,i)=>!brks()[i]&&!na.has(d+'-'+i)));if(av.length<=2)why.push(`${p.name} فقط ${av.map(d=>DN[d]).join(' و ')} آزاد است`)});
      out.push({c,g,n:dd.length,cap,days:dd,why:why.slice(0,2)})}}));return out}
function pvCounts(V){const a=analyze(V);return{sgap:a.m.sgap,pgap:a.m.pgap,pdays:a.m.pdx,over:pvGroupDays(V).length,hard:a.hard}}
function exPreview(d){const R=running;R.pvOpen=true;R.pv=d;R.pvTab='all';pvNotify(true,'پیش‌نمایش آماده است');
  if(!R.pvLocks)R.pvLocks=new Set();drawPreview()}
function drawPreview(){const R=running;if(!R||!R.pv)return;const d=R.pv,V=pvVer(d),an=analyze(V),C=pvCounts(V);
  const P0=d.prevSol?{assign:d.prevSol.assign,profMap:d.prevSol.profMap,relaxed:['sgap','pgap','sdays','pdays']}:null,C0=P0?pvCounts(P0):null;
  const moved=P0?Object.keys(V.assign).filter(sid=>{const a=V.assign[sid],b=P0.assign[sid];return !b||a.d!==b.d||a.s!==b.s}):[];
  const head={first:'اولین برنامه‌ی کامل',improve:'برنامه‌ی بهتری پیدا شد',stale:'۵ دقیقه است بهتر نشده — احتمالاً همین بهترین است',last:'بهتر از این پیدا نشد'}[d.kind]||'پیش‌نمایش';
  const delta=(k,unit)=>{if(!C0)return'';const v=C[k]-C0[k];return v?`<i class="${v<0?'up':'dn'}">${v<0?'':'+'}${fa(v)}${unit||''}</i>`:''};
  const over=pvGroupDays(V);
  const chip=(t,v,k,ok)=>`<div class="pvc ${ok?'ok':''}"><span>${t}</span><b>${v}</b>${k?delta(k):''}</div>`;
  const tabs=[['all','نمای کلان'],...S.cohorts.flatMap(c=>c.groups.map(g=>[c.id+':'+g.id,`${c.name} — گروه ${g.name}`]))];
  const body=R.pvTab==='all'?viewHTML(V,an,'all',null,true):viewHTML(V,an,'group',R.pvTab,true);
  const sc=$('#mask .pvbody');const keep=sc?sc.scrollTop:0,keepV=$('#mask .pvview')?$('#mask .pvview').scrollTop:0;
  modal(`<div class="pv"><div class="pvbody"><div class="pvh"><div><div class="eyebrow">${d.kind==='last'||d.kind==='stale'?'پایان جست‌وجو':'پیش‌نمایش'}، ${secTxt(performance.now()-R.t0)}</div><h3>${head}</h3></div></div>
   <div class="pvcs">${chip('سقف روز دانشجو',over.length?fa(over.length)+' گروه بیشتر':'همه رعایت شد','over',!over.length)}${chip('پرت دانشجو',fa(C.sgap),'sgap',!C.sgap)}${chip('پرت استاد',fa(C.pgap),'pgap',!C.pgap)}${chip('سقف روز استاد',C.pdays?fa(C.pdays)+' روز بیشتر':'رعایت شد','pdays',!C.pdays)}${P0?chip('جابه‌جاشده نسبت به قبلی',fa(moved.length)+' کلاس','',false):''}</div>
   ${mustHTML(V)}${over.length?`<ul class="pvwhy">${over.map(o=>`<li><b>${esc(o.c.name)} گروه ${esc(o.g.name)}: ${fa(o.n)} روز</b> به جای ${fa(o.cap)}${o.why.length?' — '+o.why.map(esc).join('؛ '):' — زمان‌های آزاد استادها و کلاس‌ها اجازه‌ی فشرده‌تر شدن نداد'}</li>`).join('')}</ul>`:''}
   ${patSummary(V)}
   <div class="pvtabs">${tabs.map(([k,t])=>`<button class="${R.pvTab===k?'on':''}" data-act="pvtab" data-k="${k}">${esc(t)}</button>`).join('')}</div>
   <div class="pvview">${body}</div>
   </div><div class="pvfoot"><p class="hint">روی هر کلاس بزنید تا قفل شود؛ در دور بعد جابه‌جا نمی‌شود و بعد از پایان هم قفل می‌ماند. ${R.pvLocks.size?`<b>${fa(R.pvLocks.size)} کلاس قفل شده.</b>`:''}${P0?' کلاس‌های جابه‌جاشده نسبت به پیش‌نمایش قبلی حاشیه‌ی نارنجی دارند.':''}</p>
    <div class="pvb"><button class="btn ghost" data-act="pvdraft">ذخیره‌ی پیش‌نویس</button><button class="btn" data-act="pvmore">${d.kind==='last'?'باز هم بگرد':'بهترش کن'}</button><button class="btn pri" data-act="pvfinal">همین نهایی است</button></div></div></div>`);
  $('#mask .modal').classList.add('pvfull');{const b=$('#mask .pvbody');if(b)b.scrollTop=keep;const w=$('#mask .pvview');if(w)w.scrollTop=keepV}
  const mv=new Set(moved);document.querySelectorAll('#mask .pvview .blk').forEach(b=>{if(mv.has(b.dataset.sid))b.classList.add('pvchg');if(R.pvLocks.has(b.dataset.sid))b.classList.add('lk','pvlk');b.removeAttribute('draggable')});
  drawExact()}
function pvToggle(sid){const R=running;if(!R||!R.pvOpen)return;R.pvLocks.has(sid)?R.pvLocks.delete(sid):R.pvLocks.add(sid);drawPreview()}
function pvReply(action){const R=running;if(!R||!R.pvOpen||!exW)return;const d=R.pv,A=d.sol.assign;
  const locks=[...R.pvLocks].filter(sid=>A[sid]).map(sid=>[sid,A[sid].d,A[sid].s]);
  if(action==='final'||R.pvLocks.size){// preview locks become ordinary time locks of the app
    const sm=sesMap();R.pvLocks.forEach(sid=>{const x=sm[sid],a=A[sid];if(!x||!a)return;S.locks=S.locks.filter(l=>!(l.kind==='time'&&l.cid===x.c.id&&l.coid===x.co.id&&l.gid===x.g.id&&num(l.j)===x.j&&(l.kl==null||num(l.kl)===x.kl)));S.locks.push({kind:'time',cid:x.c.id,coid:x.co.id,gid:x.g.id,j:x.j,kl:x.kl,d:a.d,s:a.s,room:a.r||'',pid:((d.sol&&d.sol.profMap)||{})[x.sec]||''})});save()}
  R.pvOpen=false;pvNotify(false);closeModal(true);exW.postMessage({type:'previewReply',reply:{action,locks}});
  if(action==='continue')logLine(R.pvLocks.size?`ادامه برای بهتر شدن — ${fa(R.pvLocks.size)} کلاس قفل`:'ادامه برای بهتر شدن','run');drawExact();if(page==='solve')render()}
function pvDraft(){const R=running;if(!R||!R.pv)return;const d=R.pv,n=S.versions.length?Math.max(...S.versions.map(v=>v.n||0))+1:1;
  const V={id:uid(),n,name:'پیش‌نویس '+fa(n),ts:Date.now(),assign:JSON.parse(JSON.stringify(d.sol.assign)),profMap:{...d.sol.profMap},relaxed:['sgap','pgap','sdays','pdays'],ok:analyze(pvVer(d)).hard===0,causes:[],log:[],el:performance.now()-R.t0,draft:true};
  S.versions.push(V);save();toast(`«${V.name}» در فهرست نسخه‌ها ذخیره شد`)}
function exCost(d){const R=running;R.pvOpen=true;R.cost=d;
  pvNotify(true,'تصمیم شما لازم است');
  const ln=(o,dir)=>{const f=o.over?o.over[0]:o.from,t=o.over?o.over[1]:o.to;return`<div class="cstrow ${dir}"><span>${esc(o.name)}${o.over?' <small>(گروه بیش از سقف)</small>':''}</span><b>${fa(f)}</b><i>←</i><b class="to">${fa(t)}</b></div>`};
  const body=d.r==='pmin'?`<h3>بعضی استادهای اجباری به «حداقل کد» نمی‌رسند</h3>${(d.list||[]).map(o=>`<div class="cstrow dn"><span>${esc(profById(o.id)?.name||'—')} <small>(گرفته / حداقل)</small></span><b>${fa(o.got)}</b><i>/</i><b class="to">${fa(o.min)}</b></div>`).join('')}<p>${d.proven?'با قانون‌های مهم‌ترِ قبلی، بیشتر از این ممکن نیست':'بهترین چیزی که پیدا شد همین است'}: در مجموع <b>${fa(d.value)}</b> کد کم است. با همین ادامه بدهم، یا همین‌جا متوقف شوم تا دسترسی یا درس‌های این استادها را اصلاح کنید؟</p>`
    :d.kind==='ideal'?`<h3>«${esc(d.name)}» به صفر نمی‌رسد</h3><div class="cstrow dn"><span>${esc(d.name)} <small>(ایده‌آل ← بهترینِ ممکن)</small></span><b>۰</b><i>←</i><b class="to">${fa(d.value)}</b></div><p>${d.proven?`با قوانینِ مهم‌ترِ قبلی، کمتر از <b>${fa(d.value)}</b> ممکن نیست.`:`بهترین چیزی که پیدا شد <b>${fa(d.value)}</b> است.`} با همین ادامه بدهم، یا امتحان کنم با کمی کوتاه آمدن قانون قبلی، این عدد پایین بیاید؟</p>`
    :`<h3>بهتر شدن یکی، به قیمت دیگری</h3>${(d.better||[]).map(o=>ln(o,'up')).join('')}${(d.worse||[]).map(o=>ln(o,'dn')).join('')}<p>این معامله قبول است؟ اگر نه، دنبال راهی می‌گردم که هیچ‌کدام بدتر نشود.</p>`;
  modal(`<div class="pvcost"><div class="eyebrow">اعلام هزینه</div>${body}<div class="row" style="justify-content:flex-end;gap:8px;margin-top:16px"><button class="btn ghost" data-act="costno">${d.r==='pmin'?'متوقف کن، اصلاح می‌کنم':d.kind==='ideal'?'راه دیگری امتحان کن':'نه، راه دیگری'}</button><button class="btn pri" data-act="costok">قبول، ادامه</button></div></div>`,'560px');drawExact()}
function costReply(ok){const R=running;if(!R||!exW)return;R.pvOpen=false;pvNotify(false);closeModal(true);exW.postMessage({type:'costReply',ok});logLine(ok?'هزینه قبول شد — ادامه':'رد شد — امتحان راه دیگر','run');drawExact()}

// tell the operator a decision is waiting when they are in another tab: tab title + a short chime
let pvTitle0=null,pvBlink=null;
function pvNotify(on,txt){try{
  if(!on){if(pvTitle0!=null){document.title=pvTitle0;pvTitle0=null}clearInterval(pvBlink);pvBlink=null;return}
  if(pvTitle0==null)pvTitle0=document.title;const t='● '+txt;document.title=t;clearInterval(pvBlink);
  pvBlink=setInterval(()=>{if(document.hidden)document.title=document.title===t?pvTitle0:t;else document.title=t},1200);
  const AC=window.AudioContext||window.webkitAudioContext;if(!AC)return;const ac=pvNotify.ac||(pvNotify.ac=new AC());if(ac.state==='suspended')ac.resume();
  [[880,0],[1175,.16]].forEach(([f,t0])=>{const o=ac.createOscillator(),g=ac.createGain();o.type='sine';o.frequency.value=f;
    g.gain.setValueAtTime(0,ac.currentTime+t0);g.gain.linearRampToValueAtTime(.18,ac.currentTime+t0+.02);g.gain.exponentialRampToValueAtTime(.001,ac.currentTime+t0+.35);
    o.connect(g).connect(ac.destination);o.start(ac.currentTime+t0);o.stop(ac.currentTime+t0+.4)})}catch(e){}}

// ================= print / png / excel =================
function printPages(pages){const tl=esc(termLine(true));const body=pages.map(p=>`<section class="page vcard bw" style="border:0;padding:0"><div class="pterm">${tl}</div>${p.html}</section>`).join('');
  if(window.claude&&window.claude.use){const css=$('style').textContent;
    const doc=`<!DOCTYPE html><html lang="fa" dir="rtl"><head><meta charset="utf-8"><title>کلاسورت — ${esc(termLine())}</title><style>${css}</style><style>@media screen{body{background:#fff;padding:20px}#print-root{display:block}.page{margin-bottom:40px}}</style></head><body><div id="print-root">${body}</div><script>addEventListener('load',()=>setTimeout(()=>print(),300))<\/script></body></html>`;
    download('کلاسورت - چاپ.html',new Blob([doc],{type:'text/html'}));toast('فایل چاپ آماده شد؛ بازش کنید و «ذخیره به PDF» را بزنید.');return}
  const r=$('#print-root');r.innerHTML=body;setTimeout(()=>window.print(),60)}
function printAll(){const v=activeV(),an=analyze(v);
  if(OV.mode==='list'){printPages(S.cohorts.map(c=>({html:listHTML(v,c)})));return}
  if(OV.mode==='all'){printPages(days().map(d=>({html:viewHTML(v,an,'all',d,true)})));return}
  printPages(entities(OV.mode).map(e=>({html:viewHTML(v,an,OV.mode,e.id,true)})))}
function exportPNG(){const n=$('#vcard');if(!window.htmlToImage){toast('کتابخانه‌ی تصویر در دسترس نیست');return}
  toast('در حال ساخت تصویر…');n.classList.add('bw');htmlToImage.toPng(n,{pixelRatio:2,backgroundColor:'#ffffff'}).then(u=>{n.classList.remove('bw');fetch(u).then(r=>r.blob()).then(b=>download('کلاسورت - '+($('.vt h3',n)?.textContent||'').replace(/‌/g,' ')+'.png',b))}).catch(e=>{n.classList.remove('bw');toast('خطا در ساخت تصویر')})}

// A4 sheets: one per group (each group's week) or one per day (per term, so a page never holds the whole faculty)
function printBy(by){const v=activeV();if(!v)return;const an=analyze(v),L=OV.mode==='list',pages=[],tc=termC(),CS=tc?[tc]:S.cohorts;
  if(by==='group')CS.forEach(c=>c.groups.forEach(g=>pages.push({html:L?listHTML(v,c,{g:g.id}):viewHTML(v,an,'group',c.id+':'+g.id,true)})));
  else days().forEach(d=>CS.forEach(c=>{if(L){pages.push({html:listHTML(v,c,{d})});return}
    if(sessions().some(x=>x.c.id===c.id&&v.assign[x.sid]&&v.assign[x.sid].d===d))pages.push({html:viewHTML(v,an,'all',{d,c:c.id},true)})}));
  if(!pages.length){toast('چیزی برای چاپ نیست');return}printPages(pages)}

const BUILD='۱۴۰۵/۰۹/۳۰ — نسخه‌ی ۵۳';

// ================= events =================
document.addEventListener('click',ev=>{
  document.querySelectorAll('details.menu[open]').forEach(m=>{if(!m.contains(ev.target)||ev.target.closest('.pop button'))m.open=false});
  const n=ev.target.closest('nav a[data-p]');if(n){go(n.dataset.p);return}
  if(running&&running.pvOpen&&$('#mask').contains(ev.target)){const b=ev.target.closest('.pvview .blk');if(b){pvToggle(b.dataset.sid);return}if(ev.target.id==='mask')return}
  const t=ev.target.closest('[data-act]');
  if(!t){const b=ev.target.closest('.blk');if(b&&page==='output')openSes(b.dataset.sid);if(ev.target.id==='mask')closeModal();return}
  if(t.tagName==='SELECT')return;
  const a=t.dataset.act,st=S.settings,C=()=>S.cohorts.find(c=>c.id===t.dataset.cid);
  const acts={
    day(){const i=+t.dataset.i;st.days=st.days.includes(i)?st.days.filter(x=>x!==i):[...st.days,i]},
    deltype(){const ty=st.roomTypes[+t.dataset.i];const nR=S.rooms.filter(r=>r.type===ty).length,nC=S.cohorts.reduce((a,c)=>a+c.courses.filter(x=>x.type===ty).length,0);
      if((nR||nC)&&!confirm(`«${ty}» در ${fa(nR)} کلاس و ${fa(nC)} درس استفاده شده. حذف شود؟`))return false;
      st.roomTypes.splice(+t.dataset.i,1);delete st.fallback[ty];Object.keys(st.fallback).forEach(k=>st.fallback[k]=(st.fallback[k]||[]).filter(u=>u!==ty))},
    addtype(){const v=$('#newtype').value.trim();if(v&&!st.roomTypes.includes(v))st.roomTypes.push(v)},
    addfac(){const v=$('#newfac').value.trim();if(!st.faculties)st.faculties=[];if(v&&!st.faculties.includes(v))st.faculties.push(v)},
    delfac(){const f=st.faculties[+t.dataset.i];const nR=S.rooms.filter(r=>r.fac===f).length,nC=S.cohorts.filter(c=>c.fac===f).length;
      if((nR||nC)&&!confirm(`«${f}» برای ${fa(nR)} کلاس و ${fa(nC)} ورودی انتخاب شده. از لیست حذف شود؟ (کلاس‌ها و ورودی‌ها پاک نمی‌شوند؛ فقط «بدون دانشکده» می‌شوند)`))return false;
      st.faculties.splice(+t.dataset.i,1);S.rooms.forEach(r=>{if(r.fac===f)r.fac=''});S.cohorts.forEach(c=>{if(c.fac===f)c.fac=''});if(roomFac===f)roomFac='all';if(cohFac===f)cohFac='all'},
    rfac(){roomFac=t.dataset.f;render();return false},
    cfac(){cohFac=t.dataset.f;render();return false},
    fb(){const T=t.dataset.t,U=t.dataset.u;const l=new Set(st.fallback[T]||[]);l.has(U)?l.delete(U):l.add(U);st.fallback[T]=[...l]},
    rule(){const imp=st.relax.slice().reverse(),i=+t.dataset.i,j=i+ +t.dataset.dir;[imp[i],imp[j]]=[imp[j],imp[i]];st.relax=imp.reverse()},
    brk(){st.slots[+t.dataset.i].brk=!st.slots[+t.dataset.i].brk},
    delslot(){st.slots.splice(+t.dataset.i,1)},
    addslot(){const l=st.slots[st.slots.length-1];const b=l?tmin(l.end):480;st.slots.push({start:tstr(b),end:tstr(b+50),brk:false})},
    genslots(){const s0=tmin($('#g-start').value),L=num($('#g-len').value)||50,G=num($('#g-gap').value),N=Math.min(30,num($('#g-n').value)||10);
      return later('بازه‌ها دوباره ساخته شوند؟ زمان‌های در دسترس و قفل‌ها بر اساس شماره‌ی بازه ذخیره شده‌اند.',()=>{st.slots=Array.from({length:N},(x,i)=>({start:tstr(s0+i*(L+G)),end:tstr(s0+i*(L+G)+L),brk:false}))},'ساخت')},
    addroom(){S.rooms.push({id:uid(),name:fa(100+S.rooms.length+1),type:st.roomTypes[0]||'',cap:30,na:[],fac:roomFac!=='all'?roomFac:''})},
    addprof(){const p={id:uid(),name:'استاد '+fa(S.profs.length+1),maxDays:num(st.defs?.pDays),maxH:num(st.defs?.pH),na:[],teach:[]};S.profs.push(p);openProf.add(p.id)},
    del(){const k=t.dataset.kind,id=t.dataset.id;return later('حذف شود؟',()=>{
      if(k==='room')S.rooms=S.rooms.filter(x=>x.id!==id);if(k==='prof')S.profs=S.profs.filter(x=>x.id!==id);if(k==='cohort')S.cohorts=S.cohorts.filter(x=>x.id!==id)},'حذف')},
    avail(){openAvail(t.dataset.kind,t.dataset.id);return false},
    toggleprof(){const id=t.dataset.id;openProf.has(id)?openProf.delete(id):openProf.add(id)},
    addteach(){profById(t.dataset.id).teach.push({name:'',pri:1,max:0})},
    addlim(){const p=profById(t.dataset.id);(p.lims??=[]).push({max:1,names:[]})},
    dellim(){profById(t.dataset.id).lims.splice(+t.dataset.i,1)},
    limtog(){const l=profById(t.dataset.id).lims[+t.dataset.i],n=t.dataset.n;l.names=l.names||[];l.names.includes(n)?l.names.splice(l.names.indexOf(n),1):l.names.push(n)},
    delteach(){profById(t.dataset.id).teach.splice(+t.dataset.i,1)},
    untach(){const p=profById(t.dataset.id);p.teach=p.teach.filter(x=>cname(x.name)!==cname(t.dataset.name))},
    addcoh(){const gs=[1,2].map(n=>({id:uid(),name:fa(n),size:30}));const nm='ترم '+fa(S.cohorts.length*2+3);S.cohorts.push({id:uid(),name:nm,maxDays:0,groups:gs,courses:[],fac:cohFac!=='all'?cohFac:'',lvl:cohLvl!=='all'?cohLvl:guessLvl(nm)});cohSort=false},
    cohsort(){cohSort=!cohSort;render();return false},
    cmove(){const i=+t.dataset.i,j=i+ +t.dataset.dir;if(j<0||j>=S.cohorts.length)return false;const[c]=S.cohorts.splice(i,1);S.cohorts.splice(j,0,c)},
    clvl(){cohLvl=t.dataset.f;render();return false},
    virttog(){st.virtRooms=st.virtRooms===false},
    asrestore(){asRestore();return false},
    asdrop(){delete S.autosave},
    pmusttog(){const p=profById(t.dataset.id);if(!p)return false;p.must=!p.must;if(!p.must)p.minK=0},
    cohday(){const c=S.cohorts.find(z=>z.id===t.dataset.id);if(!c)return false;const d=+t.dataset.d;c.days=c.days||[];c.days.includes(d)?c.days.splice(c.days.indexOf(d),1):c.days.push(d);c.days.sort((a,b)=>a-b)},
    addgrp(){const c=C();c.groups.push({id:uid(),name:fa(c.groups.length+1),size:num(st.defs?.gSize)||50})},
    delgrp(){const c=C(),k=+t.dataset.k;c.groups.splice(k,1)},
    addcourse(){const c=C();c.courses.push({id:uid(),name:'درس '+fa(c.courses.length+1),kind:'نظری',ses:1,h:2,gap:'diff',type:st.roomTypes[0]||''})},
    delcourse(){const c=C();c.courses=c.courses.filter(x=>x.id!==t.dataset.id)},
    addtlock(){const c=C();openLocks.add(c.id);S.locks.push({kind:'time',cid:c.id,coid:c.courses[0].id,gid:c.groups[0].id,j:0,d:days()[0],s:0,room:''})},
    addrlock(){const c=C();openLocks.add(c.id);S.locks.push({kind:'room',cid:c.id,coid:c.courses[0].id,pid:'',room:''})},
    addplock(){const c=C();openLocks.add(c.id);const co=c.courses[0];S.locks.push({kind:'prof',cid:c.id,coid:co.id,pid:(eligOf(co.name)[0]?.p.id)||'',d:days()[0],s:slots().findIndex(x=>!x.brk)})},
    dellock(){S.locks.splice(+t.dataset.i,1)},
    gen(){FIXRUN=null;generate();return false},
    rerunterm(){const v=activeV(),c=termC();if(!v||!c)return false;FIXRUN={vid:v.id,cid:c.id};go('solve');generate();return false},
    hardtog(){const k=t.dataset.k;st.hard=st.hard||[];st.hard=st.hard.includes(k)?st.hard.filter(x=>x!==k):[...st.hard,k]},
    maxmin(){st.maxMin=+t.dataset.m},
    togcrs(){const id=t.dataset.id;openCrs.has(id)?openCrs.delete(id):openCrs.add(id)},
    cday(){const co=C().courses.find(x=>x.id===t.dataset.id),dd=+t.dataset.d;co.days=co.days||[];co.days=co.days.includes(dd)?co.days.filter(x=>x!==dd):[...co.days,dd]},
    help(){openHelp();return false},
    start(){renderHub();$('#landing').classList.add('hubmode');return false},
    hubgo(){go(t.dataset.p);closeLanding();return false},
    hubhelp(){closeLanding();openHelp();return false},
    quickgen(){go('solve');generate();return false},
    theme(){setTimeout(()=>{if($('#hub'))renderHub()},0);const h=document.documentElement;const t=h.dataset.theme==='dark'?'light':'dark';h.dataset.theme=t;try{localStorage.setItem('gaah-theme',t)}catch(e){}$('.rail .theme').innerHTML=themeIcon();return false},
    genforce(){generate(true,genSkip);return false},
    genskip(){generate(true,true);return false},
    resetslots(){return later('ساعت‌ها به ساعت‌های ثابت دانشکده برگردد؟',()=>{st.slots=defSlots()},'بازگردانی')},
    activate(){S.active=t.dataset.id;lastMove=null},
    viewv(){S.active=t.dataset.id;lastMove=null;save();go('output');return false},
    delv(){const id=t.dataset.id;return later('این نسخه حذف شود؟',()=>{S.versions=S.versions.filter(v=>v.id!==id);if(S.active===id)S.active=S.versions[S.versions.length-1]?.id||null},'حذف')},
    mode(){OV.mode=t.dataset.m;OV.ent=null;OV.hl=null},
    hday(){OV.hday=+t.dataset.d},
    hl(){const it=lastAn&&lastAn.items[+t.dataset.i];if(!it)return false;OV.hl=it.sids;const v=activeV(),x=sesMap()[it.sids[0]],a=v.assign[it.sids[0]];
      if(x){if(OV.mode==='group'||OV.mode==='all'){OV.mode='group';OV.ent=gKey(x)}else if(OV.mode==='prof')OV.ent=pidOf(x,v);else if(OV.mode==='room'&&a&&a.r)OV.ent=a.r}},
    close(){closeModal();return false},
    sdsave(){const sid=t.dataset.sid,v=activeV(),x=sesMap()[sid],d=+$('#sd-d').value,s=+$('#sd-s').value,r=$('#sd-r').value||null,lk=$('#sd-l').classList.contains('on'),p=$('#sd-p').value;
      const sibs=sessions().filter(y=>y.sec===x.sec).map(y=>y.sid);remember(v,[sid,...sibs],'');
      if(p)v.profMap[x.sec]=p;v.assign[sid]={d,s,r};
      S.locks=S.locks.filter(l=>!(l.kind==='time'&&l.cid===x.c.id&&l.coid===x.co.id&&l.gid===x.g.id&&num(l.j)===x.j&&(l.kl==null||num(l.kl)===x.kl)));
      if(lk)S.locks.push({kind:'time',cid:x.c.id,coid:x.co.id,gid:x.g.id,j:x.j,kl:x.kl,d,s,room:r||'',pid:p||pidOf(x,v)||''});
      lastMove.text=`«${x.co.name}» ${gLabel(x)} ← ${DN[d]} ${slotLbl(s)}، ${profById(p)?.name||''}، ${rName(roomById(r))}`;$('#mask').classList.remove('on')},
    unplace(){const v=activeV(),x=sesMap()[t.dataset.sid];remember(v,[t.dataset.sid],`«${title(x,v)}» ${gLabel(x)} از جدول برداشته شد`);delete v.assign[t.dataset.sid];$('#mask').classList.remove('on')},
    undo(){undoMove();return false},
    hidemove(){lastMove=null},
    print1(){printPages([{html:$('#vcard').innerHTML}]);return false},
    printall(){printAll();return false},printby(){printBy(t.dataset.by);return false},
    png(){exportPNG();return false},
    exchoose(){exChoose(t.dataset.i);return false},exstop(){exStopDecide();return false},exenough(){exEnough();return false},vfinal(){finalizeV(false);return false},vfinalok(){finalizeV(true);return false},xferpick(){transferSes(t.dataset.sid,t.dataset.g,+t.dataset.d,+t.dataset.s,+t.dataset.kl);return false},pvfinal(){pvReply('final');return false},pvmore(){pvReply('continue');return false},pvdraft(){pvDraft();return false},pvtab(){running.pvTab=t.dataset.k;drawPreview();return false},costok(){costReply(true);return false},costno(){costReply(false);return false},exskip(){exSkip();return false},
    xls(){OV.mode==='list'?exportListXLSX():exportScheduleXLSX();return false},
    tpl(){exportDataXLSX(true);return false},
    expdata(){exportDataXLSX(false);return false},
    impx(){$('#fx').click();return false},
    savej(){download('کلاسورت - پرونده.json',new Blob([JSON.stringify(S,null,1)],{type:'application/json'}));return false},
    loadj(){$('#fj').click();return false},
    reset(){return later('همه‌ی داده‌ها و نسخه‌ها پاک شود؟',()=>{S=defState();lastMove=null},'پاک کن')},
  };
  if(acts[a]){const r=acts[a]();if(r===false)return;save();render()}
});
function renameCourse(oldN,newN,self){oldN=cname(oldN);newN=cname(newN);if(!oldN||oldN===newN)return;
  const still=S.cohorts.some(c=>c.courses.some(co=>co!==self&&cname(co.name)===oldN));if(still)return;
  S.profs.forEach(p=>(p.teach||[]).forEach(t=>{if(cname(t.name)===oldN)t.name=newN}))}
function setField(t){const ent=t.dataset.ent,id=t.dataset.id,f=t.dataset.f;let o;
  let val=t.value;if('num' in t.dataset||t.classList.contains('numf'))val=num(val);
  if(ent==='teach'){o=profById(id)?.teach[+t.dataset.i]}
  else if(ent==='lim'){o=(profById(id)?.lims||[])[+t.dataset.i]}
  else if(ent==='teachc'){o=profById(id)?.teach.find(x=>cname(x.name)===cname(t.dataset.name))}
  else if(ent==='room')o=roomById(id);else if(ent==='prof')o=profById(id);else if(ent==='cohort')o=S.cohorts.find(c=>c.id===id);
  else if(ent==='group')o=S.cohorts.find(c=>c.id===t.dataset.cid)?.groups.find(g=>g.id===id);
  else if(ent==='course')o=S.cohorts.find(c=>c.id===t.dataset.cid)?.courses.find(g=>g.id===id);
  else if(ent==='slot'){o=S.settings.slots[+id];val=toEn(val)}else if(ent==='defs'){o=S.settings.defs||(S.settings.defs={})}else if(ent==='term'){o=S.settings.term||(S.settings.term=defTerm());if(f!=='fac')val=toEn(val)}else if(ent==='lock')o=S.locks[+id];
  if(!o)return;
  if(ent==='course'&&f==='split')val=val!=='0';
  if(ent==='cohort'&&f==='name'&&o&&!o.lvl){const g=guessLvl(val);if(g)o.lvl=g}
  if(ent==='lock'&&f==='kl')val=val===''?null:+val;
  if(ent==='lock'&&f==='s')val=val===''?'':+val;
  if(ent==='course'&&f==='name')renameCourse(o.name,val,o);
  o[f]=val;if(ent==='course'&&['uT','uP','ses'].includes(f))fixH(o);save()}
document.addEventListener('input',ev=>{const t=ev.target;if(t.dataset.ent&&t.tagName==='INPUT')setField(t)});
document.addEventListener('change',ev=>{const t=ev.target;
  if(t.dataset.ent){setField(t);if(t.dataset.ent==='term'){const b=$('.tprev b');if(b)b.textContent=termLine(true);return}if(t.tagName==='SELECT'||t.dataset.ent==='group'||['h','ses','cap','max','name','uT','uP'].includes(t.dataset.f))render();return}
  if(t.dataset.act==='addcp'&&t.value){const p=profById(t.value);if(p&&!p.teach.some(x=>cname(x.name)===cname(t.dataset.name)))p.teach.push({name:cname(t.dataset.name),pri:1,max:0});save();render()}});
document.addEventListener('toggle',ev=>{const d=ev.target;if(d.classList&&d.classList.contains('locks')){d.open?openLocks.add(d.dataset.cid):openLocks.delete(d.dataset.cid)}if(d.id==='logdet')logOpen=d.open;if(d.id==='roomsmore')roomsMore=d.open;if(d.id==='fxbar')fxOpen=d.open},true);
// drag & drop — the grid is re-rendered after a drop, so the dragged element never gets its dragend: clean up on drop too
let dragSid=null,dragOff=0; // dragOff: how many slots from the block's start it was grabbed (else a long block dropped back lands shifted)
const endDrag=()=>{document.body.classList.remove('dragging');$$('.drag').forEach(b=>b.classList.remove('drag'));$$('.cell.hov').forEach(c=>c.classList.remove('hov'));dragSid=null};
document.addEventListener('dragstart',ev=>{const b=ev.target.closest&&ev.target.closest('.blk');if(!b)return;dragSid=b.dataset.sid;dragOff=0;
  {const v=activeV(),a=v&&v.assign[dragSid],x=sesMap()[dragSid];if(a&&a.d!=null&&x&&b.closest('.lane')){const cl=cellsLoose(a.s,x.h),cols=cl[cl.length-1]-a.s+1,r=b.getBoundingClientRect(),w=r.width/cols,rtl=getComputedStyle(b).direction==='rtl';
    dragOff=Math.max(0,Math.min(cols-1,Math.floor((rtl?r.right-ev.clientX:ev.clientX-r.left)/w)))}}ev.dataTransfer.setData('text/plain',dragSid);ev.dataTransfer.effectAllowed='move';b.classList.add('drag');setTimeout(()=>{if(dragSid)document.body.classList.add('dragging')},0)});
document.addEventListener('dragend',endDrag);
document.addEventListener('dragover',ev=>{const c=ev.target.closest&&ev.target.closest('.cell');if(!c||!dragSid)return;ev.preventDefault();
  const x=sesMap()[dragSid];$$('.cell.hov').forEach(z=>z.classList.remove('hov'));const lane=c.parentElement;
  for(const k of cellsLoose(Math.max(0,+c.dataset.s-dragOff),x?x.h:1)){const z=lane.querySelector(`.cell[data-s="${k}"]`);z&&z.classList.add('hov')}});
document.addEventListener('drop',ev=>{if(!dragSid){endDrag();return}
  const tray=ev.target.closest&&ev.target.closest('[data-tray]');
  if(tray){ev.preventDefault();const sid=dragSid;endDrag();const a=activeV()&&activeV().assign[sid];if(a&&a.d!=null)liftSes(sid);return}
  const c=ev.target.closest&&ev.target.closest('.cell');if(!c){endDrag();return}ev.preventDefault();const sid=dragSid,off=dragOff;endDrag();
  const x=sesMap()[sid],d=+c.dataset.d,s=Math.max(0,+c.dataset.s-off);
  // dropped into another group's timetable (group view): only within the same term
  if(x&&OV.mode==='group'&&OV.ent&&OV.ent!==gKey(x)){const[cid,gid]=OV.ent.split(':');
    if(cid!==x.c.id){toast('جابه‌جایی فقط بین گروه‌های همان ترم ممکن است — این کلاس مال '+x.c.name+' است');return}
    transferSes(sid,gid,d,s,null);return}
  moveSes(sid,d,s)});
document.addEventListener('dragover',ev=>{const t=ev.target.closest&&ev.target.closest('[data-tray]');if(t&&dragSid)ev.preventDefault()});
document.addEventListener('keydown',e=>{if(e.key==='Escape'&&$('#mask').classList.contains('on')&&!(running&&running.pvOpen))closeModal();
  if((e.ctrlKey||e.metaKey)&&e.key==='z'&&page==='output'&&lastMove&&!/INPUT|SELECT/.test(document.activeElement.tagName)){e.preventDefault();undoMove()}});

// ================= excel: schedule export =================
const sheetName=(s,used)=>{let b=String(s).replace(/[\[\]\*\?\/\\:]/g,'-').slice(0,28)||'Sheet';let n=b,i=2;while(used.has(n))n=b.slice(0,26)+'_'+i++;used.add(n);return n};
function schedSheet(list,mode,V){const A=V.assign,sl=slots(),ds=days();const rows=[[termLine()],['روز',...sl.map(s=>s.start+'–'+s.end+(s.brk?' (استراحت)':''))]];const merges=[];
  ds.forEach(d=>{const L=list.filter(x=>A[x.sid]&&A[x.sid].d===d).sort((p,q)=>A[p.sid].s-A[q.sid].s);const ends=[],lanes=[];
    L.forEach(x=>{const a=A[x.sid];let r=ends.findIndex(e=>e<=a.s);if(r<0){r=ends.length;ends.push(0);lanes.push([])}ends[r]=a.s+span(a,x);lanes[r].push(x)});
    if(!lanes.length)lanes.push([]);const r0=rows.length;
    lanes.forEach((ln,li)=>{const row=[li?'':DN[d],...sl.map(s=>s.brk?'—':'')];ln.forEach(x=>{const a=A[x.sid],w=span(a,x);row[a.s+1]=`${mode==='group'?x.co.name:title(x,V)}\n${lineFor(mode,x,a,V)}`;if(w>1)merges.push({s:{r:rows.length,c:a.s+1},e:{r:rows.length,c:Math.min(sl.length,a.s+w)}})});rows.push(row)});
    if(lanes.length>1)merges.push({s:{r:r0,c:0},e:{r:rows.length-1,c:0}})});
  const ws=XLSX.utils.aoa_to_sheet(rows);ws['!merges']=merges;ws['!cols']=[{wch:11},...sl.map(()=>({wch:22}))];ws['!rows']=rows.map((r,i)=>({hpt:i>1?46:22}));return ws}
function exportListXLSX(){const v=activeV();if(!v)return;const wb=XLSX.utils.book_new();wb.Workbook={Views:[{RTL:true}]};const used=new Set();
  S.cohorts.forEach(c=>{const rows=[[termLine(true)+' — '+c.name],[],['گروه','کد درس','نام درس','نوع','واحد نظری','واحد عملی','اجباری/اختیاری','کلاس','ظرفیت','استاد','روز','ساعت','مکان']];
    listRows(v,c).forEach(({g,rows:R})=>R.forEach(r=>r.when.forEach(w=>rows.push([g.name,r.co.code||'',r.co.name,r.co.kind==='عملی'?'عملی':'نظری',num(r.co.uT)||'',num(r.co.uP)||'',r.co.req||'',r.sec?'کلاس '+fa(r.sec):'',r.cap,r.prof,w.d,w.t,w.r]))));
    const ws=XLSX.utils.aoa_to_sheet(rows);ws['!cols']=[{wch:8},{wch:12},{wch:30},{wch:8},{wch:9},{wch:9},{wch:13},{wch:9},{wch:8},{wch:20},{wch:10},{wch:30},{wch:20}];ws['!views']=[{RTL:true}];
    XLSX.utils.book_append_sheet(wb,ws,sheetName(c.name+' — فهرست',used))});
  writeX(wb,`کلاسورت - فهرست دروس - ${v.name}.xlsx`)}
function exportScheduleXLSX(){const v=activeV();if(!v)return;const wb=XLSX.utils.book_new();wb.Workbook={Views:[{RTL:true}]};const tc=termC(),used=new Set(),all=sessions().filter(x=>!tc||x.c.id===tc.id),A=v.assign,sl=slots();
  (tc?[tc]:S.cohorts).forEach(c=>c.groups.forEach(g=>XLSX.utils.book_append_sheet(wb,schedSheet(all.filter(x=>x.c.id===c.id&&x.g.id===g.id),'group',v),sheetName(`${c.name} گروه ${g.name}`,used))));
  S.profs.forEach(p=>{const L=all.filter(x=>pidOf(x,v)===p.id);if(L.length)XLSX.utils.book_append_sheet(wb,schedSheet(L,'prof',v),sheetName(p.name,used))});
  S.rooms.forEach(r=>XLSX.utils.book_append_sheet(wb,schedSheet(all.filter(x=>A[x.sid]&&A[x.sid].r===r.id),'room',v),sheetName(rName(r),used)));
  const flat=[['ورودی','گروه','درس','استاد','اولویت','جلسه','H','روز','شروع','پایان','ساعت','کلاس','نوع کلاس','دانشکده‌ی کلاس','دانشکده‌ی ورودی']];
  all.forEach(x=>{const a=A[x.sid],cl=a?cellsLoose(a.s,x.h):[];const pid=pidOf(x,v);const e=eligOf(x.co.name).find(z=>z.p.id===pid);
    flat.push([x.c.name,x.g.name,x.co.name,pName(x,v),e?num(e.t.pri)||1:'',x.j+1,x.h,a?DN[a.d]:'جای‌گذاری نشده',a?sl[a.s]?.start:'',cl.length?sl[cl[cl.length-1]]?.end:'',a?tspan(a.s,x.h):'',a&&a.r?roomById(a.r)?.name:'',a&&a.r?roomById(a.r)?.type:'',a&&a.r?roomById(a.r)?.fac||'':'',x.c.fac||''])});
  const ws=XLSX.utils.aoa_to_sheet(flat);ws['!cols']=[14,6,30,20,6,6,4,10,8,8,14,10,10,20,20].map(w=>({wch:w}));XLSX.utils.book_append_sheet(wb,ws,sheetName('کلان',used));const KN=wb.SheetNames[wb.SheetNames.length-1];
  {const SG=shortageOf(v).filter(s=>!tc||s.list.some(([x])=>x.c.id===tc.id));if(SG.length){const rows=[['نوع کلاس','حداکثر کلاسِ هم‌زمانِ کم','روز','از','تا','تعداد کلاس کم در این بازه']];SG.forEach(s=>s.when.forEach(w=>rows.push([s.t,s.peak,DN[w.d],sl[w.b]?.start,sl[w.e]?.end,w.n])));rows.push([]);rows.push(['ورودی','گروه','درس','استاد','روز','ساعت','نوع کلاس']);SG.forEach(s=>s.list.filter(([x])=>!tc||x.c.id===tc.id).forEach(([x,a])=>rows.push([x.c.name,x.g.name,x.co.name,pName(x,v),DN[a.d],tspan(a.s,x.h),s.t])));const w2=XLSX.utils.aoa_to_sheet(rows);w2['!cols']=[14,20,30,20,10,14,12].map(w=>({wch:w}));XLSX.utils.book_append_sheet(wb,w2,sheetName('کمبود کلاس',used))}}
  wb.SheetNames.splice(wb.SheetNames.indexOf(KN),1);wb.SheetNames.unshift(KN);
  writeX(wb,`کلاسورت - برنامه ${v.name.replace(/‌/g,' ')}${tc?' - '+tc.name:''}.xlsx`)}

// ================= excel: data template / export / import =================
const SH={info:'راهنما',slots:'بازه‌ها',rooms:'کلاس‌ها',profs:'استادها',must:'استاد اجباری',teach:'استاد-درس',coh:'ورودی‌ها',grp:'گروه‌ها',crs:'دروس',asg:'تخصیص استاد',pav:'دسترسی استاد',alt:'دسترسی جایگزین',rav:'دسترسی کلاس'};
const GAPX={diff:'روز متفاوت',gap1:'حداقل یک روز فاصله',soft:'ترجیحاً فاصله‌دار'};
function exportDataXLSX(tpl){const wb=XLSX.utils.book_new();wb.Workbook={Views:[{RTL:true}]};const sl=slots(),ds=days();
  const add=(n,rows,w)=>{const ws=XLSX.utils.aoa_to_sheet(rows);if(w)ws['!cols']=w.map(x=>({wch:x}));XLSX.utils.book_append_sheet(wb,ws,n)};
  const avRows=(list)=>[['نام','روز',...sl.map(s=>s.start)],...list.flatMap(e=>ds.map(d=>[e.name,DN[d],...sl.map((s,i)=>s.brk?'':(new Set(e.na||[]).has(d+'-'+i)?0:1))]))];
  let rooms=S.rooms,profs=S.profs,cohs=S.cohorts;
  if(tpl){rooms=[{name:'کلاس ۱۸',type:'نظری',cap:50,na:[],fac:'دانشکده‌ی معماری'},{name:'آتلیه ۲۱۶',type:'آتلیه',cap:30,na:[ds[0]+'-0',ds[0]+'-1'],fac:'دانشکده‌ی معماری'},{name:'آتلیه ۲۱۷',type:'آتلیه',cap:30,na:[],fac:'دانشکده‌ی هنر'}];
    profs=[{name:'فاطمه ثبوت',maxDays:3,maxH:8,na:[ds[ds.length-1]+'-0'],teach:[{name:'مقدمات طراحی معماری ۳',pri:1,max:2}]},{name:'مریم میرزایی',maxDays:0,maxH:0,na:[],teach:[{name:'مقدمات طراحی معماری ۳',pri:2,max:0}]},
      {name:'صدف سرمدی',maxDays:0,maxH:0,na:[],teach:[{name:'مقدمات طراحی معماری ۳',pri:1,max:0}]},{name:'تارا تواره',maxDays:0,maxH:0,maxK:1,must:true,minK:1,mustNote:'هیئت علمی؛ دست‌کم یک کد',na:[],teach:[{name:'ارائه معماری به کمک رایانه',pri:1,max:3},{name:'مقدمات طراحی معماری ۳',pri:2,max:0}]}];
    // examples: alternative patterns, and a day preference (one pattern per day)
    {const only=(spec)=>{const ok=new Set();Object.entries(spec).forEach(([d,rs])=>rs.forEach(([a,b])=>sl.forEach((s,i)=>{if(s.start>=a&&s.end<=b)ok.add(d+'-'+i)})));return ds.flatMap(d=>sl.map((s,i)=>d+'-'+i)).filter(k=>!ok.has(k))};
     const D=n=>DN.indexOf(n);const full=[['00:00','23:59']];
     profs.push({name:'رضا نیک‌نام',maxDays:0,maxH:0,must:true,mustNote:'هر چقدر بشود',na:[],teach:[{name:'مقدمات طراحی معماری ۳',pri:1,max:0}],pats:[
       {pri:1,na:only({[D('یکشنبه')]:full})},{pri:1,na:only({[D('سه‌شنبه')]:full})},
       {pri:2,na:only({[D('شنبه')]:[['13:30','17:40']],[D('دوشنبه')]:[['08:00','10:30'],['13:30','17:40']]})}]});
     profs.push({name:'نسرین کاظمی',maxDays:0,maxH:0,na:[],teach:[{name:'ارائه معماری به کمک رایانه',pri:1,max:0}],pats:[
       {pri:1,na:only({[D('چهارشنبه')]:full})},{pri:2,na:only({[D('سه‌شنبه')]:full})}]})}
    cohs=[{name:'ترم ۳',maxDays:0,fac:'دانشکده‌ی معماری',lvl:'کارشناسی',days:[DN.indexOf('شنبه'),DN.indexOf('یکشنبه'),DN.indexOf('دوشنبه'),DN.indexOf('سه‌شنبه')],groups:[{name:'۱',size:50},{name:'۲',size:50}],courses:[{name:'مقدمات طراحی معماری ۳',kind:'عملی',ses:2,h:5,gap:'diff',type:'آتلیه'},{name:'ارائه معماری به کمک رایانه',kind:'نظری',ses:1,h:3,gap:'diff',type:'نظری'}]}]}
  add(SH.info,[['راهنمای فایل ورود داده'],[''],['• نام شیت‌ها و عنوان ستون‌ها را تغییر ندهید.'],
    ['• بازه‌ها: ساعت‌های ثابت دانشکده؛ «استراحت» = ۱ یعنی کلاس تعطیل و بعدش ادامه. اگر این شیت نباشد، همان ساعت‌های ثابت استفاده می‌شود.'],
    ['• دروس: «عملی/نظری»، «جلسه در هفته» و «H هر جلسه». نظری = یک استاد برای هر گروه. عملی = دو استاد برای هر گروه (هر کدام نصف گروه؛ دانشجو یکی را انتخاب می‌کند).'],
    ['• استاد-درس: هر ردیف یعنی این استاد می‌تواند این درس را بدهد. اولویت ۱ = بهترین تا ۵. «حداکثر بخش» = حداکثر چند کلاس از این درس (خالی = بدون سقف). درس‌های هم‌نام در ورودی‌های مختلف مشترک‌اند.'],
    ['• فرمت قدیمی هم پذیرفته می‌شود (درس‌های «… - بخش ۱ (جلسه ۱)» و شیت «تخصیص استاد»).'],
    ['• شیت دروس: «H هر جلسه» از واحدها ساخته می‌شود: نظری n واحد = n ساعت، عملی n واحد = ۲n ساعت در هفته؛ H هر جلسه = کل ساعت ÷ «جلسه در هفته». ستون‌های «روزهای مجاز درس» (با «،» جدا)، «زودترین شروع»، «دیرترین پایان» (ساعت‌ها مثل شیت بازه‌ها، مثلاً 10:30) و «کلاس ثابت» (نام کلاس) اختیاری‌اند؛ خالی = آزاد.'],['• شیت «استاد اجباری»: استادهایی که حتماً باید کد بگیرند. «حداقل کد» عدد = دست‌کم همین تعداد گروه از درس‌های ثبت‌شده‌اش به او می‌رسد (قانون قطعی). «حداقل کد» خالی = تا جایی که دسترسی و سقف‌ها اجازه بدهد کد بگیرد. استادی که در این شیت نیست اجباری نیست.'],['• سقف روز و سقف H روزانه‌ی ۰ یعنی بدون محدودیت. در شیت‌های دسترسی: ۱ = در دسترس، ۰ = ناموجود.'],['• «سقف کل کد» در شیت استادها: حداکثر تعداد گروه‌هایی که استاد در همه‌ی درس‌ها روی هم می‌گیرد (خالی یا ۰ = بدون سقف). مثال: ۱ یعنی فقط یکی از درس‌هایش، فقط یک گروه.'],['• دسترسی جایگزین: برای استادی که چند حالت زمانی دارد و فقط یکی باید انتخاب شود. هر الگو برای هر روز یک ردیف دارد (نام، شماره‌ی الگو، اولویت، روز و ستون‌های ساعت مثل «دسترسی استاد»). اولویت ۱ = بهترین. برای ترجیح روز (مثلاً اول چهارشنبه، اگر نشد سه‌شنبه) هر روز را یک الگو با اولویت ۱، ۲، … بنویسید. اگر استادی در این شیت باشد، ردیف‌هایش در «دسترسی استاد» نادیده گرفته می‌شود.'],['• «روزهای مجاز» در شیت ورودی‌ها: روزهایی که همه‌ی جلسه‌های درس‌های آن ورودی فقط در آن‌ها چیده می‌شوند، با «،» جدا (مثلاً «یکشنبه، دوشنبه»). خالی = همه‌ی روزها. این قانون قطعی است.'],['• ستون «دانشکده» در شیت‌های کلاس‌ها و ورودی‌ها اختیاری است و فقط برای نمایش و فیلتر استفاده می‌شود؛ اگر خالی یا نباشد، دانشکده‌ی قبلی هر کلاس/ورودی حفظ می‌شود.']],[110]);
  add(SH.slots,[['شروع','پایان','استراحت'],...sl.map(s=>[s.start,s.end,s.brk?1:0])],[8,8,9]);
  add(SH.rooms,[['نام','نوع','ظرفیت','دانشکده'],...rooms.map(r=>[r.name,r.type,num(r.cap),r.fac||''])],[18,12,8,22]);
  add(SH.profs,[['نام','سقف روز','سقف H روزانه','سقف کل کد'],...profs.map(p=>[p.name,num(p.maxDays),num(p.maxH),num(p.maxK)||''])],[22,10,13,11]);
  add(SH.must,[['نام','حداقل کد','توضیح'],...profs.filter(p=>p.must).map(p=>[p.name,num(p.minK)||'',p.mustNote||''])],[22,11,44]);
  add(SH.teach,[['استاد','درس','اولویت','حداکثر بخش'],...profs.flatMap(p=>(p.teach||[]).map(t=>[p.name,t.name,num(t.pri)||1,num(t.max)||'']))],[22,32,8,12]);
  add(SH.coh,[['ورودی','سقف روز','دانشکده','مقطع','روزهای مجاز'],...cohs.map(c=>[c.name,num(c.maxDays),c.fac||'',c.lvl||'',(c.days||[]).map(d=>DN[d]).join('، ')])],[14,10,22,16,26]);
  add(SH.grp,[['ورودی','گروه','تعداد دانشجو'],...cohs.flatMap(c=>c.groups.map(g=>[c.name,g.name,num(g.size)]))],[14,8,14]);
  add(SH.crs,[['ورودی','درس','کد درس','عملی/نظری','جلسه در هفته','H هر جلسه','فاصله‌ی جلسه‌ها','نوع کلاس','واحد نظری','واحد عملی','اجباری/اختیاری','نصف گروه (عملی)','روزهای مجاز درس','زودترین شروع','دیرترین پایان','کلاس ثابت'],...cohs.flatMap(c=>c.courses.map(x=>[c.name,x.name,x.code||'',x.kind==='عملی'?'عملی':'نظری',Math.max(1,num(x.ses)),num(x.h),GAPX[x.gap||'diff'],x.type,num(x.uT)||'',num(x.uP)||'',x.req||'',x.kind==='عملی'?(x.split===false?'خیر':'بله'):'',(x.days||[]).filter(d=>days().includes(d)).map(d=>DN[d]).join('، '),x.from!==''&&x.from!=null&&sl[+x.from]?sl[+x.from].start:'',x.to!==''&&x.to!=null&&sl[+x.to]?sl[+x.to].end:'',x.room&&roomById(x.room)?roomById(x.room).name:'']))],[14,32,12,11,12,10,18,10,10,10,13,14,20,12,12,22]);
  add(SH.pav,avRows(profs),[22,10,...sl.map(()=>7)]);
  add(SH.alt,[['نام','الگو','اولویت','روز',...sl.map(s=>s.start)],...profs.filter(hasPats).flatMap(p=>p.pats.flatMap((pt,k)=>ds.map(d=>[p.name,k+1,num(pt.pri)||1,DN[d],...sl.map((s,i)=>s.brk?'':(new Set(pt.na||[]).has(d+'-'+i)?0:1))])))],[22,7,7,10,...sl.map(()=>7)]);add(SH.rav,avRows(rooms),[18,10,...sl.map(()=>7)]);
  writeX(wb,tpl?'کلاسورت - نمونه ورود داده.xlsx':'کلاسورت - داده ها.xlsx')}

function importXLSX(buf){const wb=XLSX.read(buf,{type:'array'});
  const raw=n=>{const ws=wb.Sheets[n];return ws?XLSX.utils.sheet_to_json(ws,{header:1,defval:''}):[]};
  const T=x=>String(x??'').trim();const st=S.settings;const warn=[];
  const table=n=>{const r=raw(n);const hd=(r[0]||[]).map(T);const col=(...names)=>hd.findIndex(h=>names.some(x=>h===x||h.includes(x)));return{rows:r.slice(1).filter(x=>x.some(c=>T(c)!=='')),col,hd}};
  if(!wb.Sheets[SH.rooms]&&!wb.Sheets[SH.profs]&&!wb.Sheets[SH.coh])throw new Error('شیت‌های استاندارد پیدا نشد. از «اکسل نمونه» استفاده کنید.');
  const sT=table(SH.slots);
  if(sT.rows.length){st.slots=sT.rows.map(r=>({start:toEn(T(r[0])).padStart(5,'0'),end:toEn(T(r[1])).padStart(5,'0'),brk:num(r[2])===1}))}
  else{const av=raw(SH.pav).length?raw(SH.pav):raw(SH.rav);if(av.length){const hd=av[0].slice(2).map(h=>toEn(T(h)).replace(/^(\d):/,'0$1:')).filter(Boolean);
    if(hd.length&&hd.join()!==slots().map(s=>s.start).join()){const blank=hd.map((h,i)=>av.slice(1).every(r=>T(r[i+2])===''));
      const ms=hd.map(tmin);st.slots=hd.map((h,i)=>{const nx=ms[i+1];const len=nx&&nx-ms[i]<=60?nx-ms[i]:50;return{start:h,end:tstr(ms[i]+len),brk:blank[i]}})}
    const dset=[...new Set(av.slice(1).map(r=>DN.indexOf(T(r[1]))).filter(d=>d>=0))];if(dset.length)st.days=dset.sort((a,b)=>a-b)}}
  const sl=slots();
  const old={r:S.rooms,p:S.profs,c:S.cohorts};const reuse=(list,name)=>(list.find(x=>x.name===name)||{}).id||uid();
  const rT=table(SH.rooms),rF=rT.col('دانشکده');const keepFac=(list,name)=>(list.find(x=>x.name===name)||{}).fac||'';const rooms=rT.rows.map(r=>({id:reuse(old.r,T(r[0])),name:T(r[0]),type:T(r[1]),cap:num(r[2]),na:[],fac:(rF>=0&&T(r[rF]))||keepFac(old.r,T(r[0]))}));
  rooms.forEach(r=>{if(r.type&&!st.roomTypes.includes(r.type))st.roomTypes.push(r.type)});
  const pT=table(SH.profs),pH=pT.col('سقف H'),pK=pT.col('سقف کل کد');const keepP=n=>old.p.find(x=>x.name===n)||{};const keepLims=n=>JSON.parse(JSON.stringify((old.p.find(x=>x.name===n)||{}).lims||[]));const profs=pT.rows.map(r=>({id:reuse(old.p,T(r[0])),name:T(r[0]),maxDays:num(r[1]),maxH:pH>=0?num(r[pH]):0,maxK:pK>=0?num(r[pK]):num(keepP(T(r[0])).maxK),na:[],teach:[],lims:keepLims(T(r[0])),pats:JSON.parse(JSON.stringify(keepP(T(r[0])).pats||[]))}));
  const pBy=n=>{n=T(n);let p=profs.find(x=>x.name===n);if(!p&&n){p={id:reuse(old.p,n),name:n,maxDays:0,maxH:0,maxK:num(keepP(n).maxK),na:[],teach:[],lims:keepLims(n),pats:JSON.parse(JSON.stringify(keepP(n).pats||[]))};profs.push(p)}return p};
  const kT=table(SH.coh),kF=kT.col('دانشکده'),kL=kT.col('مقطع'),kD=kT.col('روزهای مجاز');const keepDays=n=>{const o=old.c.find(x=>x.name===n);return o&&o.days?[...o.days]:[]};const dKey=z=>String(z).replace(/[يى]/g,'ی').replace(/ك/g,'ک').replace(/[\s\u200c]+/g,'');const daysOf=v=>[...new Set(T(v).replace(/(سه|پنج)[\s\u200c]+شنبه/g,'$1شنبه').split(/[،,؛;\/\-\s]+/).map(z=>DN.findIndex(n=>dKey(n)===dKey(z))).filter(d=>d>=0))].sort((a,b)=>a-b);const keepLvl=n=>{const o=old.c.find(x=>x.name===n);return o&&o.lvl!=null?o.lvl:guessLvl(n)};const lvlOf=v=>{v=T(v);return LVLS.find(x=>x===v)||(v?guessLvl(v)||v:'')};const cohs=kT.rows.map(r=>({id:reuse(old.c,T(r[0])),name:T(r[0]),maxDays:num(r[1]),groups:[],courses:[],fac:(kF>=0&&T(r[kF]))||keepFac(old.c,T(r[0])),lvl:(kL>=0&&T(r[kL]))?lvlOf(r[kL]):keepLvl(T(r[0])),days:kD>=0?daysOf(r[kD]):keepDays(T(r[0]))}));if(!Array.isArray(st.faculties))st.faculties=[];[...rooms,...cohs].forEach(x=>{if(x.fac&&!st.faculties.includes(x.fac))st.faculties.push(x.fac)});
  const cBy=n=>{n=T(n);let c=cohs.find(c=>c.name===n||fa(c.name)===fa(n));if(!c&&n){c={id:reuse(old.c,n),name:n,maxDays:0,groups:[],courses:[],fac:keepFac(old.c,n),lvl:keepLvl(n),days:keepDays(n)};cohs.push(c)}return c};
  const oc=c=>old.c.find(x=>x.id===(c&&c.id));
  table(SH.grp).rows.forEach(r=>{const c=cBy(r[0]);if(c)c.groups.push({id:reuse(oc(c)?oc(c).groups:[],fa(T(r[1]))),name:fa(T(r[1])),size:num(r[2])})});
  const cT=table(SH.crs);const ci={ses:cT.col('جلسه در هفته','تعداد جلسه'),h:cT.col('H هر جلسه','H'),par:cT.col('استاد موازی'),cap:cT.col('ظرفیت'),kind:cT.col('عملی'),code:cT.col('کد'),gap:cT.col('فاصله'),type:cT.col('نوع کلاس','نوع'),uT:cT.col('واحد نظری'),uP:cT.col('واحد عملی'),req:cT.col('اجباری','اختیاری'),split:cT.col('نصف گروه'),cd:cT.col('روزهای مجاز درس'),fr:cT.col('زودترین شروع'),to:cT.col('دیرترین پایان'),rm:cT.col('کلاس ثابت')};
  const tKey=v=>(typeof v==='number'&&v>0&&v<1?(()=>{const m=Math.round(v*1440);return Math.floor(m/60)+':'+String(m%60).padStart(2,'0')})():toEn(T(v))).replace(/^0(?=\d:)/,'').replace(/\s/g,''),slT=slots(),slIdx=(v,end)=>{const k=tKey(v);if(!k)return'';const i=slT.findIndex(z=>!z.brk&&tKey(end?z.end:z.start)===k);return i>=0?String(i):''};
  const cDays=v=>{const dK=z=>String(z).replace(/[يى]/g,'ی').replace(/ك/g,'ک').replace(/[\s\u200c]+/g,'');return[...new Set(T(v).replace(/(سه|پنج)[\s\u200c]+شنبه/g,'$1شنبه').split(/[،,؛;\/\-\s]+/).map(z=>DN.findIndex(n=>dK(n)===dK(z))).filter(d=>d>=0))].sort((a,b)=>a-b)};
  const gapOf=v=>{v=T(v);return v.includes('حداقل')?'gap1':v.includes('ترجیح')?'soft':'diff'};
  // rows are read as-is; mergeCourses() then folds «درس - بخش ۲ (جلسه ۱)» rows into one course
  cT.rows.forEach(r=>{const c=cBy(r[0]);if(!c)return;const ty=T(r[ci.type]);if(ty&&!st.roomTypes.includes(ty))st.roomTypes.push(ty);
    const nm=T(r[1]);if(!nm||c.courses.some(x=>x.name===nm))return;
    c.courses.push({id:reuse(oc(c)?oc(c).courses:[],parseOldName(nm).base),name:nm,ses:ci.ses>=0?Math.max(1,num(r[ci.ses])):1,h:num(r[ci.h])||1,
      cap:ci.cap>=0?num(r[ci.cap]):0,par:ci.par>=0?num(r[ci.par]):0,kind:ci.kind>=0&&T(r[ci.kind]).includes('عملی')?'عملی':'نظری',code:ci.code>=0?T(r[ci.code]):'',gap:ci.gap>=0?gapOf(r[ci.gap]):'diff',type:ty,
      uT:ci.uT>=0?num(r[ci.uT]):0,uP:ci.uP>=0?num(r[ci.uP]):0,req:ci.req>=0?(T(r[ci.req]).includes('اختیار')?'اختیاری':T(r[ci.req]).includes('اجبار')?'اجباری':''):'',split:(()=>{const v=ci.split>=0?T(r[ci.split]):'';if(v)return!/خیر|نه|^0$|^۰$/.test(v);const oco=(oc(c)?oc(c).courses:[]).find(x=>x.name===nm||x.name===parseOldName(nm).base);return oco&&oco.split===false?false:undefined})()});
    {const co=c.courses[c.courses.length-1],oco=(oc(c)?oc(c).courses:[]).find(x=>x.name===nm||x.name===parseOldName(nm).base)||{};
     co.days=ci.cd>=0?cDays(r[ci.cd]):[...(oco.days||[])];co.from=ci.fr>=0?slIdx(r[ci.fr]):(oco.from??'');co.to=ci.to>=0?slIdx(r[ci.to],1):(oco.to??'');
     if(ci.fr>=0&&T(r[ci.fr])&&co.from==='')warn.push(`«${nm}» (${c.name}): «زودترین شروع» ${T(r[ci.fr])} در بازه‌ها نیست.`);if(ci.to>=0&&T(r[ci.to])&&co.to==='')warn.push(`«${nm}» (${c.name}): «دیرترین پایان» ${T(r[ci.to])} در بازه‌ها نیست.`);
     if(ci.rm>=0){const rn=T(r[ci.rm]),rr=rn&&rooms.find(z=>z.name===rn);co.room=rr?rr.id:'';if(rn&&!rr)warn.push(`«${nm}» (${c.name}): «کلاس ثابت» ${rn} در شیت کلاس‌ها نیست.`)}else co.room=oco.room&&rooms.some(z=>z.id===oco.room)?oco.room:'';
     if(!fixH(co))warn.push(`«${nm}» (${c.name}): طبق واحدها باید ${fa(unitHrs(co))} ساعت در هفته باشد، ولی ${fa(co.ses)} جلسه × ${fa(co.h)}H است (تعداد جلسه را عوض کنید).`)}});
  // who teaches what: new sheet, else counted from the old assignment sheet (priority 1, max = times listed)
  const tT=table(SH.teach);
  if(tT.rows.length){tT.rows.forEach(r=>{const p=pBy(r[0]),n=cname(r[1]);if(!p||!n)return;if(!p.teach.some(t=>t.name===n))p.teach.push({name:n,pri:Math.min(5,Math.max(1,num(r[2])||1)),max:num(r[3])||0})})}
  else{const aT=table(SH.asg),cnt={};
    aT.rows.forEach(r=>{const c=cBy(r[0]);if(!c)return;const nm=T(r[1]),p=pBy(r[3]);if(!p||!nm)return;const k=p.id+'|'+nm;cnt[k]=(cnt[k]||0)+1});
    for(const[k,n]of Object.entries(cnt)){const i=k.indexOf('|');const p=profs.find(x=>x.id===k.slice(0,i));if(p)p.teach.push({name:k.slice(i+1),pri:1,max:n})}}
  const report=mergeCourses({cohorts:cohs,profs});const merged=report.length;
  cohs.forEach(c=>c.courses.forEach(co=>{delete co.cap;delete co.par}));
  const avRead=(n,list)=>{const rows=raw(n);if(!rows.length)return;const hd=rows[0]||[];
    const colOf=hd.map(h=>{const v=toEn(T(h)).replace(/^(\d):/,'0$1:');return sl.findIndex(s=>s.start===v)});
    rows.slice(1).forEach(r=>{const e=list.find(x=>x.name===T(r[0]));const d=DN.indexOf(T(r[1]));if(!e||d<0)return;colOf.forEach((si,ci)=>{if(si>=0&&T(r[ci])!==''&&num(r[ci])===0)e.na.push(d+'-'+si)})})};
  // alternative patterns: when the sheet exists it is the source; its teachers ignore their «دسترسی استاد» rows
  const altR=raw(SH.alt);const altNames=new Set();
  if(altR.length){const hd=altR[0].map(T),cP=hd.findIndex(h=>h.includes('الگو')),cR=hd.findIndex(h=>h.includes('اولویت')),cD=hd.findIndex(h=>h==='روز');
    const colOf=hd.map(h=>{const v=toEn(T(h)).replace(/^(\d):/,'0$1:');return sl.findIndex(s=>s.start===v)});
    const byP=new Map();altR.slice(1).forEach(r=>{const n=T(r[0]);if(!n)return;const e=profs.find(x=>x.name===n);if(!e){warn.push('دسترسی جایگزین: استاد «'+n+'» پیدا نشد');return}
      const k=T(r[cP])||'1',d=DN.indexOf(T(r[cD]));const m=byP.get(e)||byP.set(e,new Map()).get(e);const pt=m.get(k)||m.set(k,{pri:Math.max(1,num(r[cR])||1),zero:new Set(),days:new Set()}).get(k);
      if(d<0)return;pt.days.add(d);colOf.forEach((si,ci)=>{if(si>=0&&T(r[ci])!==''&&num(r[ci])===0)pt.zero.add(d+'-'+si)})});
    profs.forEach(e=>{e.pats=[]});
    byP.forEach((m,e)=>{altNames.add(e.name);e.pats=[...m.entries()].sort((a,b)=>num(a[0])-num(b[0])).map(([,pt])=>({pri:pt.pri,na:days().flatMap(d=>sl.map((s,i)=>d+'-'+i)).filter(k=>pt.zero.has(k)||!pt.days.has(+k.split('-')[0]))}))})}
  avRead(SH.pav,profs.filter(p=>!altNames.has(p.name)));avRead(SH.rav,rooms);
  if(wb.Sheets[SH.must]){const mT=table(SH.must),mK=mT.col('حداقل'),mN=mT.col('توضیح');profs.forEach(p=>{p.must=false;p.minK=0;p.mustNote=''});
    mT.rows.forEach(r=>{const p=profs.find(x=>x.name===T(r[0]));if(!p){warn.push(`شیت «${SH.must}»: استاد «${T(r[0])}» در شیت استادها نیست.`);return}p.must=true;p.minK=mK>=0?num(r[mK]):0;p.mustNote=mN>=0?T(r[mN]):''})}
  else profs.forEach(p=>{const o=keepP(p.name);p.must=!!o.must;p.minK=num(o.minK);p.mustNote=o.mustNote||''});
  S.rooms=rooms;S.profs=profs;S.cohorts=cohs;
  const ok=new Set(S.cohorts.map(c=>c.id));S.locks=S.locks.filter(l=>ok.has(l.cid));S.versions=S.versions.filter(v=>Object.keys(v.assign||{}).every(k=>k.split(':').length===5));
  if(!S.versions.find(v=>v.id===S.active))S.active=S.versions[0]?.id||null;lastMove=null;save();render();
  toast(`وارد شد: ${fa(rooms.length)} کلاس، ${fa(profs.length)} استاد، ${fa(cohs.length)} ورودی${merged?`، ${fa(merged)} درس از ردیف‌های قدیمی ادغام شد`:''}${warn.length?` — ${fa(warn.length)} هشدار`:''}`);if(warn.length)console.warn(warn)}

$('#fx').onchange=e=>{const f=e.target.files[0];if(!f)return;e.target.value='';ask('داده‌های فعلی (کلاس، استاد، ورودی) با فایل اکسل جایگزین شود؟ نام‌های یکسان حفظ می‌شوند.','جایگزین کن').then(y=>{if(!y)return;
  f.arrayBuffer().then(b=>{try{importXLSX(b)}catch(err){console.error(err);toast(err.message||'فایل قابل خواندن نیست')}})})};
$('#fj').onchange=e=>{const f=e.target.files[0];if(!f)return;f.text().then(t=>{try{const o=JSON.parse(t);if(!o.settings)throw 0;S=migrate(o);const rep=S.migrateReport||[];delete S.migrateReport;lastMove=null;save();render();toast(rep.length?`فایل بارگذاری شد؛ ${fa(rep.length)} درس ادغام شد`:'فایل بارگذاری شد')}catch(err){toast('فایل JSON معتبر نیست')}e.target.value=''})};
window.addEventListener('afterprint',()=>{$('#print-root').innerHTML=''});
render();setTimeout(offerSeed,400);
if(S.migrateReport){const r=S.migrateReport;delete S.migrateReport;save();if(r.length)setTimeout(()=>toast(`داده‌ها به نسخه‌ی جدید منتقل شد؛ ${fa(r.length)} درس از ردیف‌های قدیمی ادغام شد.`),300)}

// ===== custom dropdown (replaces the OS list) =====
let selPop=null;
function closeSel(){if(selPop){selPop.remove();selPop=null}}
function openSel(s){closeSel();const r=s.getBoundingClientRect();const p=document.createElement('div');p.className='selpop';
  const many=s.options.length>6;
  p.innerHTML=(many?`<div class="sps"><input type="search" placeholder="جست‌وجو…" autocomplete="off"></div>`:'')+[...s.options].map((o,i)=>`<button type="button" data-i="${i}" class="${o.selected?'on':''}" ${o.disabled?'disabled':''}>${esc(o.text)}</button>`).join('')+(many?'<div class="spn" style="display:none">چیزی پیدا نشد</div>':'');
  document.body.appendChild(p);const w=Math.max(r.width,190);p.style.minWidth=w+'px';
  const h=Math.min(p.scrollHeight,320);const below=innerHeight-r.bottom>h+12||r.top<h+12;
  if(below)p.style.top=(r.bottom+6)+'px';else p.style.bottom=(innerHeight-r.top+6)+'px';p.style.left=Math.max(8,Math.min(r.right-w,innerWidth-w-8))+'px';
  p.onmousedown=e=>{if(!e.target.closest('.sps'))e.preventDefault()};
  const pick=b=>{s.selectedIndex=+b.dataset.i;closeSel();s.dispatchEvent(new Event('input',{bubbles:true}));s.dispatchEvent(new Event('change',{bubbles:true}))};
  p.onclick=e=>{const b=e.target.closest('button[data-i]');if(b)pick(b)};
  if(many){const inp=p.querySelector('.sps input');const btns=[...p.querySelectorAll('button[data-i]')];
    inp.addEventListener('input',()=>{const q=nrm(inp.value);let n=0;btns.forEach((b,i)=>{const ok=!q||i===0&&!s.options[0].value||hit(nrm(b.textContent),q);b.style.display=ok?'':'none';if(ok&&(i>0||s.options[0].value))n++});p.querySelector('.spn').style.display=n?'none':''});
    inp.addEventListener('keydown',e=>{if(e.key==='Enter'){e.preventDefault();const b=btns.find((b,i)=>b.style.display!=='none'&&(i>0||s.options[0].value)&&!b.disabled);if(b)pick(b)}else if(e.key==='Escape'){e.stopPropagation();closeSel();s.focus()}});
    if(matchMedia('(hover:hover)').matches)setTimeout(()=>inp.focus({preventScroll:true}),0)}
  const on=p.querySelector('button.on');if(on)on.scrollIntoView({block:'nearest'});selPop=p}
document.addEventListener('mousedown',e=>{const s=e.target.closest('select');
  if(s&&!s.disabled&&!s.multiple){e.preventDefault();s.focus();selPop&&selPop._s===s?closeSel():(openSel(s),selPop._s=s);return}
  if(selPop&&!e.target.closest('.selpop'))closeSel()},true);
const spTyping=()=>selPop&&document.activeElement&&document.activeElement.closest&&document.activeElement.closest('.selpop');
window.addEventListener('scroll',e=>{if(selPop&&!spTyping()&&!(e.target&&e.target.closest&&e.target.closest('.selpop')))closeSel()},true);
window.addEventListener('resize',()=>{if(!spTyping())closeSel()});
document.addEventListener('keydown',e=>{if(e.key==='Escape')closeSel()});
// (dropdowns with more than 6 items get a search box at the top)
// ===== number fields: − / + with Persian digits =====
function enhNum(root){(root.querySelectorAll?root:document).querySelectorAll('input[type=number]').forEach(i=>{
  const st=+i.step||1,mn=i.min!==''?+i.min:null,mx=i.max!==''?+i.max:null;
  i.type='text';i.inputMode='decimal';i.classList.add('numf');i.value=fa(i.value);
  const w=document.createElement('span');w.className='step';i.replaceWith(w);
  const mk=(t,dv)=>{const b=document.createElement('button');b.type='button';b.textContent=t;b.tabIndex=-1;
    b.onmousedown=e=>e.preventDefault();
    b.onclick=()=>{let v=(num(i.value)||0)+dv;if(mn!=null)v=Math.max(mn,v);if(mx!=null)v=Math.min(mx,v);v=Math.round(v*100)/100;i.value=fa(v);
      i.dispatchEvent(new Event('input',{bubbles:true}));i.dispatchEvent(new Event('change',{bubbles:true}))};return b};
  w.append(mk('+',st),i,mk('−',-st));
  i.addEventListener('blur',()=>{if(i.value!=='')i.value=fa(toEn(i.value))})})}
new MutationObserver(ms=>ms.forEach(m=>m.addedNodes.forEach(n=>{if(n.nodeType===1){if(n.matches&&n.matches('input[type=number]'))enhNum(n.parentNode);else enhNum(n)}}))).observe(document.body,{childList:true,subtree:true});
enhNum(document);

// ===== help guide: searchable, by section =====
const HELP=[
 ['شروع سریع','کار با کلاسورت چهار قدم دارد: ۱) در «تنظیمات» روزها و انواع کلاس را مشخص کنید. ۲) در «کلاس‌ها» و «استادها» فضا و آدم‌ها را وارد کنید (یا از منوی اکسل در پایین سایدبار، فایل را وارد کنید). ۳) در «ورودی‌ها و دروس» ترم‌ها، گروه‌ها و درس‌ها را بسازید. ۴) به «تولید برنامه» بروید و اجرا کنید؛ نتیجه در «خروجی» است.'],
 ['تنظیمات — روزهای کاری','روزهایی که روشن هستند، روزهای برگزاری کلاس‌اند. خاموش کردن یک روز آن را از کل برنامه حذف می‌کند.'],
 ['تنظیمات — بازه‌های زمانی','ساعت‌های ثابت دانشکده از ۰۸:۰۰ تا ۱۷:۴۰ است. بازه‌ی «استراحت» (۱۲:۱۰ تا ۱۲:۴۰) کلاس ندارد؛ کلاسی که به آن برسد بعد از استراحت ادامه پیدا می‌کند و استراحت پرت حساب نمی‌شود. دکمه‌ی «بازگردانی ساعت‌های ثابت» همه را به حالت اول برمی‌گرداند.'],
 ['تنظیمات — مشخصات ترم','نام دانشکده، نیمسال، سال تحصیلی و تاریخ شروع کلاس‌ها. این خط در سربرگ چاپ، PDF، اکسل و لیست دانشجو می‌آید.'],
 ['کلاس‌ها — انواع کلاس و جایگزین','هر درس یک نوع کلاس می‌خواهد (نظری، آتلیه، کارگاه، سایت…). در صفحه‌ی «کلاس‌ها»، بخش «تنظیمات بیشتر ← انواع کلاس و جایگزین»، نوع تازه اضافه یا حذف می‌کنید و مشخص می‌کنید اگر کلاس هم‌نوع پر بود، درس در کدام نوع دیگر بنشیند. اولویت همیشه با درس صاحب آن کلاس است.'],
 ['تنظیمات — سلسله‌مراتب قوانین','«بدون تداخل» همیشه قطعی است: یک استاد یا یک گروه یا یک کلاس نمی‌تواند هم‌زمان دو جا باشد. بقیه‌ی قوانین به ترتیبی که اینجا می‌چینید یکی‌یکی بهتر می‌شوند؛ ترتیب پیش‌فرض: سقف روز دانشجو، پرت دانشجو، پرت استاد، سقف روز استاد. موتور هر قانون را تا جای ممکن کم می‌کند و بعد آن را ثابت نگه می‌دارد و سراغ قانون بعدی می‌رود؛ پس قانون بالاتر هیچ‌وقت فدای پایین‌تر نمی‌شود. سقف روز اگر برای گروهی ممکن نباشد، فقط برای همان گروه بالا می‌رود و دلیلش در پیش‌نمایش نوشته می‌شود. «ترجیح الگوی دسترسی استاد» هم یکی از همین قوانین است: برای استادهایی که چند الگوی دسترسی دارند، تعیین می‌کند گرفتن الگوی با اولویت بهتر چقدر مهم است؛ با ↑ ↓ جایش را عوض کنید (این قانون «قطعی» نمی‌شود؛ خودِ ماندن در یکی از الگوها همیشه قطعی است). «کم‌تنوعی درس استاد» هم یک ترجیح است: هر استاد تا جای ممکن گروه‌هایش را از درس‌های کمتری بگیرد (اگر ۳ کد دارد، بهتر است ۳ گروه از یک درس باشد تا ۳ درس متفاوت). درس‌های هم‌نام در ورودی‌های مختلف یک درس حساب می‌شوند. پیش‌فرض این قانون بعد از «پرت زمانی استاد» و «سقف روز استاد» است؛ با ↑ ↓ جایش را عوض کنید. «کد بیشتر برای استاد اجباری» (برای استادهای اجباریِ بدون عدد) هم یک پله است و پیش‌فرض بالاتر از همه‌ی قانون‌های نرم قرار دارد. «حداقل کد» استادهای اجباریِ عدددار قطعی است و همیشه درست بعد از «جای دادن همه‌ی جلسه‌ها» بررسی می‌شود.'],
 ['دانشکده‌ها','در «تنظیمات ← دانشکده‌ها» اسم دانشکده‌ها را یک بار بنویسید. بعد در صفحه‌ی «کلاس‌ها» برای هر کلاس و در «ورودی‌ها و دروس» برای هر ورودی، دانشکده را از منو انتخاب کنید (دروس، دانشکده‌ی ورودی‌شان را دارند). بالای صفحه‌ی کلاس‌ها با دکمه‌های فیلتر فقط کلاس‌های یک دانشکده را ببینید (صفحه‌ی ورودی‌ها بر اساس «مقطع» فیلتر می‌شود). این ستون فقط برای نمایش و فیلتر است و روی چیدمان برنامه اثری ندارد. وقتی بیش از یک دانشکده تعریف شده، نام کوتاه دانشکده کنار نام کلاس در جدول، لیست، چاپ و اکسل برنامه هم می‌آید. حذف یک دانشکده از لیست چیزی را پاک نمی‌کند؛ فقط آن کلاس‌ها و ورودی‌ها «بدون دانشکده» می‌شوند. در اکسل، ستون «دانشکده» در شیت‌های کلاس‌ها و ورودی‌ها اختیاری است.'],
 ['جست‌وجو','در صفحه‌های کلاس‌ها، استادها، ورودی‌ها و دروس، و خروجی، دکمه‌ی ذره‌بین بالا سمت چپ را بزنید (یا Ctrl+F / ⌘F). با تایپ، فقط موارد منطبق در همان صفحه می‌مانند: در کلاس‌ها شماره، نوع یا دانشکده؛ در استادها نام استاد یا درس‌هایش؛ در ورودی‌ها نام یا کد درس، استادها یا نام ورودی؛ در خروجی، بلوک‌های همان درس، استاد، کلاس یا گروه پررنگ می‌مانند و بقیه کم‌رنگ می‌شوند. چند کلمه با فاصله یعنی همه‌شان باید باشند. Esc یا دوباره زدن ذره‌بین جست‌وجو را پاک می‌کند. منوهای بازشونده‌ای که بیش از ۶ گزینه دارند (مثل انتخاب درس یا استاد) هم بالایشان یک کادر جست‌وجو دارند؛ تایپ کنید و Enter بزنید تا اولین مورد انتخاب شود.'],
 ['کلاس‌ها','هر ردیف یک کلاس است: شماره، دانشکده، نوع و ظرفیت. نوار هفته نشان می‌دهد هر بازه آزاد است، در نسخه‌ی فعال پر شده یا ناموجود است؛ روی آن یا روی «زمان آزاد» کلیک کنید تا زمان‌های در دسترس را با کشیدن روی جدول تغییر دهید. ستون «اشغال» درصد استفاده در نسخه‌ی فعال است.'],
 ['استادها','برای هر استاد سقف روز، سقف ساعت روزانه و زمان در دسترس را تعیین کنید. صفر یعنی بدون سقف. با باز کردن هر استاد، درس‌هایی که می‌تواند بدهد را با اولویت و حداکثر بخش اضافه کنید. با «سقف تعداد درس» می‌گویید از بین چند درسش حداکثر چندتا را بگیرد (مثلاً از بین این سه درس حداکثر یکی)؛ برنامه انتخاب می‌کند کدام، و از هر درسی که گرفت می‌تواند تا «حداکثر بخش» همان درس گروه بگیرد. این سقف در اکسل نیست و با ورود اکسل برای استادِ هم‌نام حفظ می‌شود. «سقف کل کد» = حداکثر تعداد گروه‌هایی که استاد در همه‌ی درس‌هایش روی هم می‌گیرد (۰ = بدون سقف)؛ مثلاً ۱ یعنی فقط یک گروه از یکی از درس‌هایش، و ۴ یعنی در کل ۴ گروه. تیک «اجباری» یعنی این استاد حتماً باید کد بگیرد: اگر «حداقل کد» عدد باشد، دست‌کم همین تعداد گروه از درس‌های ثبت‌شده‌اش به او می‌رسد (قانون قطعی؛ اگر با دسترسی، «سقف کل کد» یا «حداکثر بخش» جور نباشد قبل از ساخت خبر می‌دهد، و اگر وسط ساخت نرسید پنجره‌ی هزینه می‌گوید کدام استاد چند کد کم دارد). اگر «حداقل کد» خالی باشد، تا جایی که دسترسی و سقف‌هایش اجازه بدهد کد می‌گیرد (پله‌ی «کد بیشتر برای استاد اجباری» در تنظیمات). در پیش‌نمایش و صفحه‌ی خروجی، کنار هر استاد اجباری «گرفته / حداقل» نوشته می‌شود. در اکسل، شیت «استاد اجباری» با ستون‌های «نام»، «حداقل کد» و «توضیح» است.'],
 ['الگوهای جایگزین دسترسی استاد','وقتی استادی چند حالت زمانی دارد و فقط یکی باید انتخاب شود (مثلاً «یا یکشنبه کامل، یا سه‌شنبه کامل، یا شنبه بعدازظهر + دوشنبه»)، در پنجره‌ی «زمان در دسترس» استاد دکمه‌ی «+ افزودن الگوی جایگزین» را بزنید. هر الگو تب خودش را دارد با جدول روز × ساعت و یک «اولویت» (۱ = بهترین). اگر استاد حتی یک الگو داشته باشد، جدول قبلی‌اش استفاده نمی‌شود. برنامه دقیقاً یکی از الگوها را برای او انتخاب می‌کند و همه‌ی کلاس‌هایش فقط در همان الگو قرار می‌گیرند؛ سقف روز و سقف H روزانه‌اش هم مثل قبل رعایت می‌شود. الگوی با اولویت بدتر فقط وقتی انتخاب می‌شود که لازم باشد (قانون «ترجیح الگوی دسترسی استاد»). برای ترجیح روز (مثلاً اول چهارشنبه، اگر نشد سه‌شنبه) هر روز را یک الگو بگذارید با اولویت ۱، ۲، ۳. در پیش‌نمایش و در جدول هر استاد نوشته می‌شود کدام الگو انتخاب شد. در اکسل، شیت «دسترسی جایگزین» همین را نگه می‌دارد (نام، الگو، اولویت، روز و ستون‌های ساعت).'],
 ['اولویت و حداکثر بخش','اولویت ۱ یعنی بهترین گزینه برای آن درس و ۵ یعنی آخرین گزینه. «حداکثر بخش» یعنی این استاد حداکثر چند کلاس از این درس بگیرد؛ خالی یعنی بدون سقف. این دو در صفحه‌ی استاد و زیر هر درس یکی هستند و با هم هماهنگ می‌شوند.'],
 ['ورودی‌ها و دروس','هر ورودی (مثلاً «ترم ۳») گروه‌ها، تعداد دانشجو و سقف روز حضور دارد. زیر هر درس، استادهای آن درس دیده می‌شوند؛ بقیه‌ی تنظیمات درس با دکمه‌ی «تنظیمات بیشتر» باز می‌شود. در درس عملی، گزینه‌ی «گروه نصف شود؟» تعیین می‌کند گروه بین دو استاد نصف شود (پیش‌فرض) یا یک استاد کل گروه را بگیرد؛ در اکسل، ستون «نصف گروه (عملی)» با «بله / خیر» همین را می‌گوید و اگر نباشد، مقدار قبلی می‌ماند. هر ورودی یک «مقطع» دارد (کارشناسی، کارشناسی ارشد، دکترا) که از روی نامش حدس زده می‌شود و از منو عوض می‌شود؛ دکمه‌های بالای صفحه ورودی‌ها را بر اساس مقطع فیلتر می‌کنند. با دکمه‌ی «جمع کردن و مرتب‌سازی» همه‌ی ورودی‌ها به یک فهرست کوتاه تبدیل می‌شوند که با کشیدن یا ↑ ↓ ترتیبشان را عوض می‌کنید؛ همین ترتیب در خروجی، چاپ و اکسل استفاده می‌شود. «باز کردن همه» برمی‌گرداند. در اکسل، ستون «مقطع» در شیت ورودی‌ها است. در سربرگ هر ورودی، «روزهای مجاز» را با زدن روی روزها انتخاب کنید: همه‌ی جلسه‌های درس‌های آن ورودی فقط در همین روزها چیده می‌شوند (قانون قطعی). اگر هیچ روزی انتخاب نشده باشد یعنی همه‌ی روزها. در اکسل، ستون «روزهای مجاز» در شیت ورودی‌ها با «،» جدا می‌شود (مثلاً «یکشنبه، دوشنبه»).'],
 ['درس عملی و نظری','درس نظری برای هر گروه یک استاد می‌گیرد. درس عملی برای هر گروه دو استاد می‌گیرد که هر کدام نصف گروه را دارند و دانشجو یکی را انتخاب می‌کند؛ این دو کلاس لازم نیست هم‌زمان باشند.'],
 ['محدودیت‌های درس','در «تنظیمات بیشتر» هر درس می‌توانید روزهای مجاز، زودترین شروع، دیرترین پایان و یک کلاس ثابت تعیین کنید. برنامه فقط در همین چارچوب می‌چیند؛ اگر چارچوب جایی باقی نگذارد، قبل از اجرا هشدار قطعی می‌دهد. این محدودیت‌ها در اکسل هم می‌آیند: ستون‌های «روزهای مجاز درس»، «زودترین شروع»، «دیرترین پایان» و «کلاس ثابت» در شیت دروس. ساعت هر جلسه هم از واحدها ساخته می‌شود: نظری n واحد = n ساعت و عملی n واحد = ۲n ساعت در هفته؛ با عوض کردن واحد یا «جلسه در هفته»، «H هر جلسه» خودش به‌روز می‌شود، و اگر کل ساعت بر تعداد جلسه بخش‌پذیر نباشد هشدار می‌دهد.'],
 ['قفل‌ها','در پایین هر ورودی، «قفل‌ها» را باز کنید. قفل زمان یک جلسه‌ی یک گروه را به روز و ساعت مشخص می‌بندد (در درس عملی دوکلاسه، فقط همان کلاس). در قفل زمان می‌توانید استاد را هم انتخاب کنید (پیش‌فرض «هر استاد»)؛ در درس عملیِ نصف‌شده، نیمه را هم انتخاب کنید (اگر «هر دو نیمه» باشد، استاد برای نیمه‌ی ۱ قفل می‌شود). قفل کلاس یک درس (یا یکی از استادهایش) را همیشه در یک کلاس می‌نشاند. قفل استاد یعنی «این استاد این درس را فقط این روز و این ساعت می‌گوید»: گروه را برنامه انتخاب می‌کند، استاد حتماً حداقل یک گروه از این درس را می‌گیرد و همه‌ی جلسه‌هایش از این درس فقط در زمان‌های قفل شروع می‌شوند؛ برای چند زمان (مثلاً درس دوجلسه‌ای) چند ردیف بزنید. استاد باید در فهرست استادهای آن درس باشد. اگر قفلی ناممکن باشد (مثلاً استادِ قفل‌شده در آن ساعت در دسترس نیست، یا روز قفل فعال نیست)، برنامه اصلاً شروع نمی‌شود و فهرست قفل‌های ناممکن را نشان می‌دهد تا اصلاحشان کنید. در پنجره‌ی پیش‌نمایش با زدن روی هر کلاس، و در جدول خروجی با کلید «قفل زمان و استاد»، زمان و استاد فعلی آن جلسه با هم قفل می‌شوند؛ این قفل‌ها بعد از پایان کار هم می‌مانند. در قفل زمان و قفل استاد می‌توانید ساعت را «— هر ساعت —» بگذارید تا فقط روز قفل شود و ساعت را برنامه انتخاب کند. اگر هنگام «تولید برنامه» قانونی ناممکن باشد (قفل، روزهای مجاز، سقف کل کد، الگوی دسترسی، درسی که هیچ استادی ندارد، یا درسی که هیچ زمان و کلاس مناسبی برایش نمی‌ماند)، پنجره‌ای فهرستشان را نشان می‌دهد با دو دکمه: «اصلاح می‌کنم» یا «بدون این‌ها بساز». در حالت دوم برنامه فقط همان قانون‌ها را در این اجرا کنار می‌گذارد، بقیه را رعایت می‌کند و بالای صفحه‌ی خروجی، زیر عنوان «… قانون انجام نشد چون ناممکن بود»، فهرستشان را با نسخه نگه می‌دارد. چیزی از داده‌ها پاک نمی‌شود.'],
 ['تولید برنامه','دکمه‌ی تولید را بزنید. اول یک «جست‌وجوی سریع» (حداکثر یک دقیقه) نقطه‌ی شروع می‌سازد. اگر داده خیلی فشرده باشد و نقطه‌ی شروع تداخل داشته باشد، «پله‌ی صفر» اول برای هر جلسه یک جای بی‌تداخل پیدا می‌کند (روی داده‌ی خیلی فشرده ممکن است ده تا بیست دقیقه طول بکشد؛ عدد «جلسه‌ی بی‌جا» کم‌کم پایین می‌آید). اگر در آخر یکی دو جلسه بی‌جا بماند، در سینی می‌رود تا دستی بچینید. بعد موتور پله‌پله جلو می‌رود: یک پله برای هر قانون به ترتیب تنظیمات و در آخر «جزئیات» (اولویت استاد، موازی بودن، کلاس جایگزین). در هر پله، کلاس‌های چند گروه یا چند استاد یا یک روز آزاد می‌شوند و بقیه ثابت می‌مانند تا آن بخش بهتر چیده شود. وقتی پله‌ای دیگر بهتر نشود، پله‌ی بعد شروع می‌شود. «رد شدن از این پله» در کارت همان پله، بعد از دور فعلی می‌رود پله‌ی بعد. «همین کافی است» بهترین چینشِ تا آن لحظه را نگه می‌دارد. «مهلت پله‌ی صفر» (پیش‌فرض ۲۰ دقیقه، زیر دکمه‌ی تولید برنامه) سقف زمانِ پله‌ی صفر است: بعد از آن موتور با بهترین برنامه‌ی بدون تداخلی که پیدا کرده به پله‌ی ۱ می‌رود. اگر تا آن موقع هیچ برنامه‌ی بدون تداخلی پیدا نشده باشد، پنجره‌ی «برنامه‌ی دقیق پیدا نشد» علت را می‌گوید و جلسه‌هایی را که با قانون‌های قطعی جور نبودند فهرست می‌کند. اگر برنامه‌ی جست‌وجوی سریع با قانون‌های قطعی جور نباشد، موتور فقط همان جلسه‌ها را کنار می‌گذارد (و در لاگ می‌نویسد کدام‌ها)، و اگر لازم شد از حالت خالی شروع می‌کند. «اول زمان و استاد؛ اگر کلاس کم آمد…» (زیر دکمه‌ی تولید برنامه، پیش‌فرض روشن): وقتی کلاس واقعیِ آزاد نیست، جلسه به‌جای جا نیفتادن به یک «کلاس کمبود» (مثلاً «کمبود — نظری ۲») می‌رود. موتور تا جای ممکن کلاس واقعی می‌دهد (در موتور دقیق یک پله‌ی آخرِ جدا). در صفحه‌ی خروجی نوار «کمبود کلاس» می‌گوید از هر نوع چند کلاسِ هم‌زمان و در چه روز و ساعتی کم است، و اکسل خروجی شیت «کمبود کلاس» دارد برای نامه‌ی درخواست کلاس.'],
 ['سقف زمان، ذخیره‌ی خودکار و «چرا جا نشد»','«سقف کل زمان» (زیر دکمه‌ی تولید، پیش‌فرض ۶۰ دقیقه): موتور دقیق زمان باقی‌مانده را بین پله‌ها تقسیم می‌کند و سر وقت، بهترین برنامه‌ی تا آن لحظه را به‌عنوان نسخه ذخیره می‌کند؛ دیگر بی‌پایان نمی‌ماند. بعد از هر پله، بهترین برنامه خودکار کنار گذاشته می‌شود؛ اگر اجرا قطع شد (مثلاً گوشی قفل شد یا صفحه بسته شد)، در صفحه‌ی تولید نوار «یک اجرای نیمه‌کاره ذخیره شده» می‌آید و با «ساختن نسخه از آن» چیزی از دست نمی‌رود. بعد از هر پله، موتور تا یک دقیقه «کلاس کمبود»ها را جمع می‌کند بی‌آنکه نتیجه‌ی آن پله بدتر شود، تا گزارش کمبود فقط کمبود واقعی را نشان دهد. برای هر جلسه‌ی جانیفتاده، در فهرست ایرادها علتش آمده: از چند زمانِ ممکن، چندتا را همین گروه پر کرده، چندتا استاد کلاس دیگری داشته یا در دسترس نبوده، و کدام درس‌ها بیشترین مانع بوده‌اند. نکته: روی گوشی، اگر صفحه قفل شود یا برنامه به پس‌زمینه برود، مرورگر موتور را متوقف می‌کند؛ برای اجرای کامل صفحه را باز نگه دارید یا روی کامپیوتر اجرا کنید.'],
 ['پیش‌نویس ناقص','اگر نسخه‌ای نقص قطعی (مثل تداخل) داشته باشد، بالای خروجی برچسب «پیش‌نویس ناقص» می‌گیرد. اگر با جابه‌جا کردن بلوک‌ها نقص قطعی را برطرف کنید، نوار سبز می‌شود و دکمه‌ی «نهایی کن» می‌آید؛ اگر هنوز نقص ملایم (مثل پرت) مانده باشد، قبل از نهایی کردن خلاصه‌اش را می‌بینید. نسخه‌ی نهایی در جدول نسخه‌ها و بالای خروجی برچسب «نهایی» دارد.'],
 ['پیش‌نمایش و تأیید','هر وقت برنامه‌ی کاملی آماده شود و بعد هر بار که محسوس بهتر شود (یک گروه کمتر از سقف روز رد شود، یا پرت‌ها دست‌کم ۱۰٪ یا ۲ بازه کم شود؛ حداکثر هر یک دقیقه یک‌بار)، پنجره‌ی تمام‌صفحه‌ی پیش‌نمایش باز می‌شود: نمای کلان، یک تب برای هر گروه، خلاصه‌ی عددی با تغییر نسبت به پیش‌نمایش قبلی، و کلاس‌های جابه‌جاشده با حاشیه‌ی نارنجی. «همین نهایی است» آن را نسخه‌ی نهایی می‌کند و به خروجی می‌رود؛ «بهترش کن» ادامه می‌دهد؛ «ذخیره‌ی پیش‌نویس» یک نسخه‌ی کمکی می‌سازد و پنجره باز می‌ماند. اگر ۵ دقیقه بهبود محسوسی پیدا نشود، پیش‌نمایشی با پیام «احتمالاً همین بهترین است» می‌آید. اگر در تب دیگری باشید، عنوان تب عوض می‌شود و صدای کوتاهی پخش می‌شود.'],,
 ['اعلام هزینه','دو جا قبل از ادامه می‌پرسد: وقتی قانونی به صفر نمی‌رسد («کمتر از ۸ ممکن نیست» یعنی ثابت شده؛ «بهترین پیداشده» یعنی ثابت نشده)، و وقتی بهتر شدن یک قانون قانون دیگری را بدتر می‌کند. «قبول، ادامه» با همان ادامه می‌دهد. «راه دیگری امتحان کن» در حالت اول کمی از قانون قبلی کوتاه می‌آید تا این عدد پایین بیاید و نتیجه را دوباره نشان می‌دهد؛ در حالت دوم دنبال راهی می‌گردد که هیچ قانونی بدتر نشود.'],,
 ['خروجی لیستی','نمای «لیست» برای هر کلاس کد درس، نام، نوع، واحد نظری و عملی، اجباری/اختیاری، کلاس، ظرفیت، استاد، روز، ساعت و مکان را جدا نشان می‌دهد. ظرفیت، ظرفیت همان کلاسِ ارائه‌شده است (برای درس عملی دوکلاسه، نصف گروه). کلاسی که از وقت استراحت رد می‌شود دوتکه نوشته می‌شود؛ مثلاً «۱۰:۳۰ تا ۱۲:۱۰، ۱۲:۴۰ تا ۱۳:۳۰». واحدها و اجباری/اختیاری در «تنظیمات بیشتر» هر درس یا ستون‌های اکسل ورودی وارد می‌شوند.'],,
 ['مرورگر','موتور پله‌ای، پیش‌نمایش‌ها و اعلام هزینه در Chrome (و Edge) کامل کار می‌کنند. سافاری و همه‌ی مرورگرهای آیفون و آیپد فقط جست‌وجوی ساده را اجرا می‌کنند، چون موتورِ WebAssembly آن‌ها این حل‌کننده را بسیار کند اجرا می‌کند و حافظه‌اش پر می‌شود.'],
 ['خروجی — جدول هفتگی','تب‌های بالا نما را عوض می‌کنند: گروه، استاد، کلاس، کلان، لیست، نمای کلی. بلوک‌ها را بکشید و رها کنید تا جابه‌جا شوند (از هر جای بلوک که بگیرید، همان‌جا که رها کنید می‌نشیند)؛ یک خط خلاصه با دکمه‌ی «برگردان» ظاهر می‌شود. برای بردن یک کلاس به گروه دیگرِ همان ترم، بلوک را روی سینی بالای جدول رها کنید، به گروه مقصد بروید و از سینی روی جدولش بکشید: استاد همراه کلاس می‌رود، درس دوجلسه‌ای با هر دو جلسه می‌رود، و کلاسِ قبلیِ گروه مقصد به سینیِ گروه مبدأ می‌رود. در درس عملی دوکلاسه می‌پرسد کدام کلاس جایش را بدهد. بردن به ترم دیگر ممکن نیست. روی هر بلوک کلیک کنید تا استاد، روز، ساعت، کلاس یا قفل را تغییر دهید.'],
 ['رنگ‌ها','آبی تیره: کلاس سالم و رنگ اصلی برنامه. طلایی: نقص نرم یا کلاس قفل‌شده. مرجانی: نقص قطعی و تداخل. تگ آبی پر = درس عملی، تگ روشن = درس نظری.'],
 ['نمای کلی','حلقه درصد اشغال کلاس‌ها را بر اساس نوع کلاس نشان می‌دهد. هیت‌مپ «کلاس × زمان» برای هر روز نشان می‌دهد کدام کلاس در کدام بازه پر است. «بار استادها» ساعت تدریس و روزهای حضور هر استاد است.'],
 ['اکسل — ورود و خروج','از آیکون اکسل در پایین سایدبار: «اکسل نمونه» فرمت درست را می‌دهد، «ورود اکسل» داده را جایگزین می‌کند (نام‌های یکسان حفظ می‌شوند) و «خروجی داده‌ها به اکسل» همه‌چیز را در همان فرمت ذخیره می‌کند. ردیف‌های قدیمی مثل «درس - بخش ۲ (جلسه ۱)» خودکار ادغام می‌شوند.'],
 ['پرونده، چاپ و تصویر','از آیکون پرونده: ذخیره و بازکردن کل کار به صورت JSON، یا پاک کردن همه. در خروجی: «چاپ این نما»، «چاپ — هر گروه یک برگه» و «چاپ — هر روز یک برگه» (هر برگه A4 جدا) و «PNG» نسخه‌ی چاپی می‌سازند و «اکسل» برنامه را به اکسل می‌برد. «خروجی: …» در نوار بالای صفحه‌ی خروجی اکسل و چاپ را به یک ترم محدود می‌کند (مثلاً فقط ترم ۲ یا دکترا). وقتی یک ترم انتخاب شده، دکمه‌ی «ساخت دوباره‌ی فقط این ترم» هم می‌آید: فقط برنامه‌ی همان ترم از نو چیده می‌شود و بقیه‌ی ترم‌ها با همان روز، ساعت، کلاس و استاد ثابت می‌مانند؛ نتیجه یک نسخه‌ی تازه است («… — ترم X دوباره») و نسخه‌ی قبلی سر جایش می‌ماند تا مقایسه کنید.'],
 ['تم روشن و تیره','آیکون ماه/خورشید در پایین سایدبار تم را عوض می‌کند و انتخاب شما ذخیره می‌شود.']];
let helpSel=0;
function openHelp(){const draw=q=>{q=(q||'').trim();const L=HELP.map((h,i)=>({h,i})).filter(({h})=>!q||h[0].includes(q)||h[1].includes(q));
    if(!L.some(x=>x.i===helpSel)&&L.length)helpSel=L[0].i;
    const hl=t=>q?esc(t).split(esc(q)).join(`<mark>${esc(q)}</mark>`):esc(t);
    $('#hl').innerHTML=L.length?L.map(({h,i})=>`<button class="${i===helpSel?'on':''}" data-i="${i}">${hl(h[0])}</button>`).join(''):'<p class="hint" style="padding:8px 12px">چیزی پیدا نشد.</p>';
    const H=HELP[helpSel];$('#hc').innerHTML=L.length?`<h4>${esc(H[0])}</h4><p>${hl(H[1])}</p>`:''};
  modal(`<div class="mh"><div><div style="font-size:12px;color:var(--acc);font-weight:800">دفترچه‌ی راهنما — ${BUILD}</div><h3>چطور از کلاسورت استفاده کنم؟</h3></div><button class="x" data-act="close">×</button></div>
   <input id="hq" class="hq" placeholder="جست‌وجو در راهنما… مثلاً «قفل» یا «اولویت»" autocomplete="off">
   <div class="help"><div id="hl" class="hl"></div><article id="hc" class="hc"></article></div>`,'880px');
  const q=$('#hq');q.oninput=()=>draw(q.value);$('#hl').onclick=e=>{const b=e.target.closest('button[data-i]');if(b){helpSel=+b.dataset.i;draw(q.value)}};draw('');setTimeout(()=>q.focus(),50)}

// ===== landing hub =====
function closeLanding(){const l=$('#landing');if(!l)return;l.classList.add('out');setTimeout(()=>l.remove(),420)}
function renderHub(){const h=$('#hub');if(!h)return;const mark=$('.hero .lm').outerHTML;
  const D={settings:'روزها، ساعت‌ها، انواع کلاس و قوانین',rooms:'فضاها، ظرفیت و زمان آزاد',profs:'زمان، سقف‌ها و درس‌ها',cohorts:'ترم‌ها، گروه‌ها و دروس'};
  const cnt={rooms:S.rooms.length,profs:S.profs.length,cohorts:S.cohorts.length,solve:S.versions.length};
  const tile=(k,cls,desc)=>{const t=PAGES.find(p=>p[0]===k)[1];return`<button class="tile ${cls||''}" data-act="hubgo" data-p="${k}">${cnt[k]?`<span class="n">${fa(cnt[k])}</span>`:''}<span class="ic">${svgI(ICONS[k])}</span>${cls?`<div><b>${t}</b><small>${desc}</small></div>`:`<b>${t}</b><small>${desc}</small>`}</button>`};
  const v=activeV();
  h.innerHTML=`<div class="hub-h">${mark.replace('class="lm"','class=""')}<b>کلاسورت</b><span>از کجا شروع کنیم؟ <small style="opacity:.6">— ${BUILD}</small></span></div>
   <div class="hub-r r1">${['settings','rooms','profs','cohorts'].map(k=>tile(k,'',D[k])).join('')}</div>
   <div class="hub-r r2">${tile('solve','gen',S.versions.length?`${fa(S.versions.length)} نسخه ساخته شده — ساخت نسخه‌ی جدید`:'ساخت اولین برنامه از روی داده‌ها')}${tile('output','out',v?`${esc(v.name)} — جدول، لیست دانشجو و نمای کلی`:'بعد از تولید برنامه در دسترس است')}</div>
   <div class="hub-r r3"><button class="mini-t" data-act="hubhelp">${svgI('<path d="M4.5 5.5A2 2 0 0 1 6.5 3.5H19v15H6.5a2 2 0 0 0-2 2z"/><path d="M4.5 20.5v-15M8.5 8h6.5M8.5 11.5h4.5"/>')}راهنما</button><button class="mini-t" data-act="theme">${themeIcon()}${document.documentElement.dataset.theme==='dark'?'تم روشن':'تم تیره'}</button></div>`}

// landing: stretch «کلاسورت» and CLASSORT to exactly the logo width
function fitHero(){const l=$('#landing');if(l)l.style.setProperty('--hs',(innerWidth/1440).toFixed(4))}
(document.fonts&&document.fonts.ready?document.fonts.ready:Promise.resolve()).then(fitHero);window.addEventListener('resize',fitHero);setTimeout(fitHero,300);


// ===== online version only: cloud workspace (window.Classort from classort-auth.js) =====
// Everything still works on the local copy (localStorage) — the solver keeps running if the internet drops.
// save() is wrapped: each local save also queues an upload. Conflicts (someone else saved first) are asked about.
const CLOUD = window.Classort ? (function () {
  const CL = window.Classort, TENANT_KEY = 'classort-tenant';
  let ready = false, dirty = false, busy = false, timer = null;
  const set = (s, t) => CL.setSync(s, t);
  const save0 = save;
  save = function () { save0(); if (ready) queue(); };   // eslint-disable-line no-global-assign
  function queue() {
    if (!CL.canWrite) { set('readonly'); return; }
    dirty = true; set(navigator.onLine ? 'pending' : 'offline');
    clearTimeout(timer); timer = setTimeout(push, 1200);
  }
  async function push(force) {
    if (!CL.canWrite) { set('readonly'); return; }
    if (!navigator.onLine) { set('offline'); return; }
    if (busy) { clearTimeout(timer); timer = setTimeout(push, 800); return; }
    busy = true; set('saving');
    const r = await CL.save(S, { force: !!force });
    busy = false;
    if (r.ok) { dirty = false; set('saved'); return; }
    if (r.reason === 'conflict') return conflict();
    if (r.reason === 'offline') return set('offline');
    if (r.reason === 'readonly' || r.reason === 'forbidden') return set('readonly');
    set('error', r.message || ''); clearTimeout(timer); timer = setTimeout(push, 15000);
  }
  async function conflict() {
    let remote = null; try { remote = await CL.load(); } catch (e) {}
    const who = remote && remote.updated_by ? `«${remote.updated_by}»` : 'یک کاربر دیگر';
    const mine = await ask(`${who} همین الان داده‌های دانشکده را تغییر داده. تغییرات خودت را روی آن بنویسم؟ (اگر «انصراف» بزنی، نسخه‌ی او بارگذاری می‌شود و تغییرات اخیر تو کنار گذاشته می‌شود.)`, 'بله، نسخه‌ی من');
    if (mine) return push(true);
    if (remote && remote.data && remote.data.settings) adopt(remote.data);
    dirty = false; set('saved'); toast('نسخه‌ی تازه از سرور بارگذاری شد');
  }
  const engineBusy = () => { try { return !!exW; } catch (e) { return false; } };
  function adopt(data) { S = migrate(JSON.parse(JSON.stringify(data))); save0(); render(); if ($('#hub')) renderHub(); }
  const hasLocal = () => !!(S.rooms.length || S.profs.length || S.cohorts.length || S.versions.length);

  CL.contextProvider = () => ({ build: BUILD, page: (() => { try { return sessionStorage.getItem('gaah-page'); } catch (e) { return ''; } })(),
    counts: { rooms: S.rooms.length, profs: S.profs.length, cohorts: S.cohorts.length, versions: S.versions.length },
    active: (activeV() || {}).name || null, engine: engineBusy() });

  // hub (landing) covers the rail: give it its own «حساب» button
  const renderHub0 = renderHub;
  renderHub = function () { renderHub0(); const r3 = $('#hub .hub-r.r3'); if (!r3 || !CL.info || r3.querySelector('[data-cls]')) return;
    const b = document.createElement('button'); b.className = 'mini-t'; b.dataset.cls = 'acct'; b.type = 'button';
    b.innerHTML = svgI('<circle cx="12" cy="8.5" r="3.8"/><path d="M4.5 20a7.5 7.5 0 0 1 15 0"/>') + esc(CL.info.tenant.name);
    b.onclick = (e) => { e.stopPropagation(); CL.openMenu(b); }; r3.prepend(b); };
  CL.onLock(() => { clearTimeout(timer); ready = false; });
  window.addEventListener('online', () => { if (dirty) push(); });
  window.addEventListener('beforeunload', (e) => { if (dirty && CL.canWrite) { e.preventDefault(); e.returnValue = ''; } });
  // someone else saved: refresh quietly when we have nothing pending and the engine is idle
  window.addEventListener('classort:info', async (e) => {
    const i = e.detail; if (!ready || dirty || busy || engineBusy() || i.ws_rev == null || i.ws_rev <= CL.rev) return;
    try { const r = await CL.load(); if (r.data && r.data.settings) { adopt(r.data); toast(`داده‌ها با تغییرات ${r.updated_by ? '«' + r.updated_by + '»' : 'همکارت'} به‌روز شد`); } } catch (x) {}
  });

  CL.ready.then(async (info) => {
    const tag = (() => { try { return localStorage.getItem(TENANT_KEY); } catch (e) { return null; } })();
    if (tag && tag !== info.tenant.id) { S = defState(); save0(); }   // another faculty's copy on this browser
    let remote = null;
    try { remote = await CL.load(); } catch (e) { toast(e.message); }
    if (remote && remote.data && remote.data.settings) adopt(remote.data);
    else if (!tag && hasLocal() && CL.canWrite) {
      const up = await ask('روی همین مرورگر داده‌هایی از قبل هست، ولی فضای ابری دانشکده هنوز خالی است. این داده‌ها به حساب دانشکده منتقل شود؟', 'منتقل کن');
      if (!up) { S = defState(); save0(); }
      try { localStorage.setItem(TENANT_KEY, info.tenant.id); } catch (e) {}
      ready = true; render(); if ($('#hub')) renderHub();
      if (up) await push(true);
      return;
    } else if (tag !== info.tenant.id) { S = defState(); save0(); render(); if ($('#hub')) renderHub(); }
    try { localStorage.setItem(TENANT_KEY, info.tenant.id); } catch (e) {}
    ready = true; set(CL.canWrite ? 'saved' : 'readonly'); if ($('#hub')) renderHub();
  });
  return { push, get dirty() { return dirty; } };
})() : null;

// guide: online sections first
HELP.unshift(
 ['حساب و ورود','کلاسورت آنلاین است: برای باز کردن برنامه باید وارد حساب دانشکده شوید (ایمیل و رمز). دکمه‌ی «حساب» (آیکون آدم، بالای آیکون‌های پایین سایدبار) نام دانشکده، نقش شما، تاریخ لایسنس و وضعیت ذخیره را نشان می‌دهد؛ تغییر رمز و خروج هم همان‌جاست. نقطه‌ی روی آیکون: سبز یعنی ذخیره شده، طلایی یعنی آفلاین، قرمز یعنی ذخیره ناموفق.'],
 ['ذخیره‌ی ابری و کار هم‌زمان','هر تغییری که می‌دهید چند ثانیه بعد خودکار روی حساب دانشکده ذخیره می‌شود و همکاران‌تان همان داده را می‌بینند. اگر دو نفر هم‌زمان تغییر بدهند، از نفر دوم پرسیده می‌شود تغییرات خودش را روی نسخه‌ی دیگری بنویسد یا نسخه‌ی تازه را بارگذاری کند. وقتی تغییری در صف دارید و موتور در حال اجراست، داده‌ی همکار جایگزین کار شما نمی‌شود.'],
 ['اینترنت و آفلاین','برای ورود اینترنت لازم است. بعد از ورود اگر اینترنت قطع شود، کار و محاسبه‌ی برنامه ادامه پیدا می‌کند و نوار طلایی بالای صفحه می‌گوید ذخیره منتظر اتصال است؛ با وصل شدن، خودکار ذخیره می‌شود. پنجره را در حالت آفلاین نبندید تا تغییرات از دست نرود.'],
 ['نقش‌ها','ادمین دانشکده: همه‌ی کارها به‌علاوه‌ی مدیریت کاربران، تاریخچه و دسترسی پشتیبانی. ویرایشگر: ساختن و ویرایش برنامه. فقط‌خواندنی: دیدن، چاپ و خروجی؛ تغییراتش ذخیره نمی‌شود.'],
 ['کاربران دانشکده (ادمین)','از «حساب ← کاربران دانشکده» همکار اضافه کنید (ایمیل و رمز اولیه)، نقشش را عوض کنید، غیرفعالش کنید، دستگاه‌هایش را ریست کنید یا حذفش کنید. تعداد کاربر و دستگاه هر نفر را لایسنس تعیین می‌کند؛ اگر کسی به سقف دستگاه رسید، خودش از صفحه‌ی قفل «ریست دستگاه‌های من» را می‌زند (هر ۷ روز فقط یک بار، و در تاریخچه ثبت می‌شود)، وگرنه تو «ریست دستگاه» را بزن؛ ریست ادمین محدودیت زمانی ندارد.'],
 ['دسترسی پشتیبانی (ادمین)','اگر به مشکلی خوردید، از «حساب ← دسترسی پشتیبانی» یک خط درباره‌ی مشکل بنویسید و اجازه‌ی ۲۴ ساعته بدهید. پشتیبانی کلاسورت می‌تواند وارد فضای کاری شود، ببیند و اصلاح کند. وقتی پشتیبانی داخل است، همه‌ی کاربران نوار اطلاع را می‌بینند؛ همه‌ی کارهایش در تاریخچه ثبت می‌شود؛ و قبل از اولین تغییرش یک نسخه‌ی پشتیبان ساخته می‌شود که از همان پنجره می‌توانید به آن برگردید. هر وقت خواستید «لغو همین الان» را بزنید.'],
 ['گزارش مشکل','از «حساب ← گزارش مشکل» بنویسید چه شد. نسخه‌ی برنامه، مرورگر، صفحه‌ی باز، تعداد داده‌ها و آخرین خطاها خودکار همراه گزارش می‌رود؛ خود داده‌ی برنامه فرستاده نمی‌شود. خطاهای فنی برنامه هم بدون داده‌ی دانشکده خودکار برای پشتیبانی ثبت می‌شود.'],
 ['تاریخچه‌ی فعالیت (ادمین)','«حساب ← تاریخچه‌ی فعالیت» نشان می‌دهد چه کسی و کی داده را ذخیره کرد، نسخه ساخت، کاربر اضافه یا حذف کرد، و پشتیبانی کی وارد و خارج شد.']
);

