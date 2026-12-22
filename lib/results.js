/* SprintGate results: athletes and saved runs, kept in this phone's browser storage (localStorage, keys "sgr.*").
   Shared by the timers (which save runs) and results.html (which shows athletes, PRs and rankings).
   Distances are always stored in metres; each run also keeps the unit it was entered in (m, ft, yd) for display. */
(function(){
const P='sgr.';
const get=(k,def)=>{try{const v=localStorage.getItem(P+k);return v==null?def:JSON.parse(v)}catch(e){return def}};
const put=(k,v)=>{try{localStorage.setItem(P+k,JSON.stringify(v));return true}catch(e){return false}};
const uid=()=>Date.now().toString(36)+Math.random().toString(36).slice(2,7);

/* ---------- units ---------- */
const DU={m:{f:1,l:'m',name:'metres'},ft:{f:.3048,l:'ft',name:'feet'},yd:{f:.9144,l:'yd',name:'yards'}};
const SU={ms:{f:1,l:'m/s',dp:2},kmh:{f:3.6,l:'km/h',dp:1},mph:{f:2.2369363,l:'mph',dp:1}};
const okDU=u=>DU[u]?u:'m',okSU=u=>SU[u]?u:'kmh';
const num=(v,dp)=>{const s=(+v).toFixed(dp);return s.indexOf('.')<0?s:s.replace(/\.?0+$/,'')};
/* metres -> "40 yd" in the given unit */
const distText=(m,u)=>{u=okDU(u);return num(m/DU[u].f,2)+' '+DU[u].l};
const toM=(v,u)=>(+v||0)*DU[okDU(u)].f;
const speedText=(m,T,u)=>{if(!(m>0)||!(T>0))return'';u=okSU(u);return(m/T*SU[u].f).toFixed(SU[u].dp)+' '+SU[u].l};

/* ---------- athletes ---------- */
const athletes=()=>get('athletes',[]).filter(a=>a&&a.id&&typeof a.name==='string');
const saveAthletes=a=>put('athletes',a);
function addAthlete(name){
 name=String(name||'').trim().slice(0,60);if(!name)return null;
 const list=athletes(),hit=list.find(a=>a.name.toLowerCase()===name.toLowerCase());if(hit)return hit;
 const a={id:uid(),name};list.push(a);saveAthletes(list);return a;
}
const athlete=id=>athletes().find(a=>a.id===id)||null;
const current=()=>{const id=get('cur','');return athlete(id)?id:''};
const setCurrent=id=>put('cur',id||'');

/* ---------- runs ----------
   {id, at (ms since 1970), aid (athlete id or ''), timer:'start'|'fly'|'gated'|'splits'|'race', du (distance unit),
    start: d,T · fly: d,T · gated: d1,d2,T1,T2,Tt · splits: d[] (gap before each gate), t[] (time from GO to each gate) · race: d,T,place,n,race (race id; one run per finisher)}  (d in metres, T in seconds; a missed split is null)
   frz (any timer): the camera froze this many ms at a crossing, so the time is not exact: the run is kept and marked, but never a PR or ranked */
const runs=()=>get('runs',[]).filter(r=>r&&r.id&&r.timer);
const saveRuns=r=>put('runs',r);
function addRun(r){
 const run=Object.assign({id:uid(),at:Date.now(),aid:current()},r);run.du=okDU(run.du);
 const list=runs();list.push(run);saveRuns(list);sheetSend({rows:sheetRows([run])});return run;
}
function setRunAthlete(id,aid){const l=runs(),r=l.find(x=>x.id===id);if(r){r.aid=aid||'';saveRuns(l);sheetSend({rows:sheetRows([r])})}}
function deleteRun(id){saveRuns(runs().filter(r=>r.id!==id));sheetSend({del:[id]})}
function deleteAthlete(id){saveAthletes(athletes().filter(a=>a.id!==id));const l=runs();l.forEach(r=>{if(r.aid===id)r.aid=''});saveRuns(l);if(get('cur','')===id)setCurrent('');sheetSend({rows:sheetRows(l.filter(r=>!r.aid))})}
function renameAthlete(id,name){name=String(name||'').trim().slice(0,60);if(!name)return;const l=athletes(),a=l.find(x=>x.id===id);if(a){a.name=name;saveAthletes(l);sheetSend({rows:sheetRows(runs().filter(r=>r.aid===id))})}}

/* every run turns into efforts:
   sprint = from a standing start (gun) over d · fly = flying start over d (speed = d/T)
   Start timer, Race -> sprint d. Speed gates -> fly d. Start gated sprint -> sprint d1 (split 1), fly d2 (split 2), sprint d1+d2 (total).
   Split sprint -> sprint to every gate it reached (0-20, 0-40 ... from the gun), fly for each split between two gates. */
const good=(d,T)=>d>0&&T>0&&isFinite(d)&&isFinite(T);
const efforts=r=>r.frz?[]:allEfforts(r); /* what PRs, rankings and conversions are made from */
function allEfforts(r){
 const e=[],add=(kind,d,T,part)=>{if(good(d,T))e.push({kind,d,T,part,run:r})};
 if(r.timer==='start')add('sprint',r.d,r.T,'');
 else if(r.timer==='race')add('sprint',r.d,r.T,'place '+(r.place||'?')+' of '+(r.n||'?'));
 else if(r.timer==='fly')add('fly',r.d,r.T,'');
 else if(r.timer==='gated'){add('sprint',r.d1,r.T1,'split 1');add('fly',r.d2,r.T2,'split 2');add('sprint',(r.d1||0)+(r.d2||0),r.Tt,'total')}
 else if(r.timer==='splits'&&Array.isArray(r.d)&&Array.isArray(r.t)){
  let cum=0,pc=0,pt=0,first=true;const n=r.d.length,m=x=>num(x/DU[okDU(r.du)].f,2);
  for(let i=0;i<n;i++){cum+=+r.d[i]||0;const T=r.t[i];if(T==null||!(T>0))continue;
   add('sprint',cum,T,i===n-1?'total':'to gate '+(i+1));
   if(!first)add('fly',cum-pc,T-pt,m(pc)+'–'+m(cum));
   first=false;pc=cum;pt=T}
 }
 return e;
}
const dkey=d=>Math.round(d*100); /* distances within 1 cm count as the same */

/* ---------- athlete picker for the timer pages ----------
   mountPicker(el): a "Results go to" select with every athlete, "No athlete", and "+ New athlete". */
function mountPicker(el){
 if(!el)return;
 el.innerHTML='';
 const lab=document.createElement('label');lab.textContent='Athlete (results are saved on this phone)';
 const row=document.createElement('div');row.style.cssText='display:flex;gap:8px;align-items:center';
 const sel=document.createElement('select');sel.setAttribute('aria-label','Athlete for the next run');
 sel.style.cssText='flex:1;font:inherit;font-size:16px;padding:10px;border-radius:10px;border:1px solid #2a333f;background:#0b0f14;color:#f2f5f8;min-height:46px';
 const link=document.createElement('a');link.href='results.html';link.target='_blank';link.rel='noopener';link.textContent='Results';
 link.style.cssText='color:#22d37a;font-weight:700;text-decoration:none;padding:12px 4px;white-space:nowrap';
 row.append(sel,link);
 const add=document.createElement('div');add.style.cssText='display:none;gap:8px;margin-top:8px';
 const inp=document.createElement('input');inp.placeholder='Athlete name';inp.maxLength=60;inp.setAttribute('aria-label','New athlete name');inp.style.flex='1';
 const ok=document.createElement('button');ok.type='button';ok.textContent='Add';ok.style.cssText='width:auto;min-height:46px;margin:0;padding:8px 18px';
 add.append(inp,ok);
 const note=document.createElement('p');note.className='mut';note.style.margin='6px 0 0';
 el.append(lab,row,add,note);
 function fill(){
  const cur=current();sel.innerHTML='';
  const o=(v,t)=>{const x=document.createElement('option');x.value=v;x.textContent=t;sel.append(x)};
  o('','No athlete (save as unassigned)');
  athletes().slice().sort((a,b)=>a.name.localeCompare(b.name)).forEach(a=>o(a.id,a.name));
  o('+','+ New athlete…');sel.value=cur;
 }
 sel.onchange=()=>{if(sel.value==='+'){add.style.display='flex';inp.focus();sel.value=current();return}setCurrent(sel.value);note.textContent=''};
 const commit=()=>{const a=addAthlete(inp.value);if(!a)return;setCurrent(a.id);inp.value='';add.style.display='none';fill()};
 ok.onclick=commit;inp.onkeydown=e=>{if(e.key==='Enter')commit()};
 /* another tab (the results page) may add or rename athletes */
 window.addEventListener('storage',e=>{if(e.key&&e.key.indexOf(P)===0)fill()});
 fill();
 el._note=note;
}
/* after a run is saved, say where it went */
function savedNote(el,run){if(el&&el._note){const a=athlete(run.aid);el._note.textContent='Saved to '+(a?a.name:'unassigned')+' ✓'}}

/* on a timer page, "Results" opens over the timer instead of leaving it, so the phones stay paired and the camera keeps running */
function openOverlay(){
 let ov=document.getElementById('sgrOv');
 if(!ov){
  ov=document.createElement('div');ov.id='sgrOv';ov.setAttribute('role','dialog');ov.setAttribute('aria-modal','true');ov.setAttribute('aria-label','Results');
  ov.style.cssText='position:fixed;inset:0;z-index:100;background:#0b0f14;display:flex;flex-direction:column;padding:env(safe-area-inset-top) 0 env(safe-area-inset-bottom)';
  const bar=document.createElement('div');bar.style.cssText='display:flex;justify-content:space-between;align-items:center;gap:8px;padding:8px 12px;border-bottom:1px solid #2a333f';
  const t=document.createElement('b');t.textContent='Results';t.style.cssText='font-size:17px;color:#f2f5f8';
  const x=document.createElement('button');x.type='button';x.textContent='Back to the timer';x.style.cssText='width:auto;min-height:44px;margin:0;padding:8px 16px';
  x.onclick=()=>{ov.style.display='none';document.documentElement.style.overflow=''};
  const f=document.createElement('iframe');f.title='Results';f.style.cssText='flex:1;border:0;width:100%;background:#0b0f14';
  bar.append(t,x);ov.append(bar,f);document.body.append(ov);ov._f=f;
 }
 ov._f.src='results.html?embed=1&t='+Date.now();
 ov.style.display='flex';document.documentElement.style.overflow='hidden';
}
if(!/results\.html$/.test(location.pathname))document.addEventListener('click',e=>{
 const a=e.target.closest&&e.target.closest('a[href="results.html"]');
 if(!a)return;e.preventDefault();openOverlay();
});
/* ---------- Google Sheets link ----------
   The person pastes a small Apps Script into their own Google Sheet and deploys it as a web app (see results.html).
   Every saved, moved or deleted run is sent to that web app, one row per effort (start or flying, per distance);
   the script keeps the "Efforts" sheet and rebuilds a "PRs" sheet. If a send fails (no signal), the next send is a full one. */
const SHEET_RE=/^https:\/\/script\.google\.com\/(a\/macros\/[\w.-]+|macros(\/u\/\d+)?)\/s\/[\w-]+\/exec$/;
const sheetUrl=()=>{const u=get('sheet','');return typeof u==='string'&&SHEET_RE.test(u)?u:''};
const SRC={start:'Start timer',fly:'Speed gates',gated:'Gated sprint',splits:'Split sprint',race:'Race'};
const pad=n=>String(n).padStart(2,'0');
const dayText=t=>{const d=new Date(t);return d.getFullYear()+'-'+pad(d.getMonth()+1)+'-'+pad(d.getDate())};
const clockText=t=>{const d=new Date(t);return pad(d.getHours())+':'+pad(d.getMinutes())+':'+pad(d.getSeconds())};
function sheetRows(list){
 const A={};athletes().forEach(a=>A[a.id]=a.name);
 return list.flatMap(allEfforts).map(e=>({day:dayText(e.run.at),clock:clockText(e.run.at),key:e.run.id+':'+e.kind+':'+dkey(e.d)+':'+(e.part||''),run:e.run.id,at:e.run.at,athlete:A[e.run.aid]||'(unassigned)',
  type:e.kind==='fly'?'Flying':'Start',dist:+num(e.d/DU[okDU(e.run.du)].f,2),unit:DU[okDU(e.run.du)].l,dm:Math.round(e.d*1000)/1000,
  /* text, not a number: the Google Sheet's PRs and charts then skip it, with the script people already have */
  frz:!!e.run.frz,time:e.run.frz?e.T.toFixed(3)+' (camera froze)':Math.round(e.T*1000)/1000,ms:e.run.frz?'':Math.round(e.d/e.T*1000)/1000,timer:SRC[e.run.timer]||e.run.timer,part:e.part||''}));
}
function sheetPost(payload){
 const u=sheetUrl();if(!u)return Promise.resolve(false);
 /* Apps Script web apps don't answer CORS requests, so this is a "no-cors" post: it gets there, but the reply can't be read */
 return fetch(u,{method:'POST',mode:'no-cors',headers:{'Content-Type':'text/plain;charset=utf-8'},body:JSON.stringify(Object.assign({app:'sprintgate',v:1},payload))})
  .then(()=>{put('sheetAt',Date.now());put('sheetDirty',0);return true},()=>{put('sheetDirty',1);return false});
}
/* ask the sheet how many rows it has: a script tag (JSONP), because the web app can't answer fetch across sites */
function sheetCheck(){
 const u=sheetUrl();if(!u)return Promise.resolve(null);
 return new Promise(res=>{
  const cb='__sgr'+Date.now().toString(36),s=document.createElement('script');let done=false;
  const end=v=>{if(done)return;done=true;delete window[cb];s.remove();res(v)};
  window[cb]=o=>end(o&&o.ok?o:null);s.onerror=()=>end(null);setTimeout(()=>end(null),12000);
  s.src=u+'?cb='+cb+'&t='+Date.now();document.head.append(s);
 });
}
function sheetSendAll(){return sheetPost({rows:sheetRows(runs())})}
function sheetSend(payload){if(!sheetUrl())return;sheetPost(get('sheetDirty',0)?{rows:sheetRows(runs()),del:payload.del}:payload)}

window.SGR={SHEET_RE,sheetCheck,sheetUrl,sheetRows,sheetPost,sheetSendAll,openOverlay,DU,SU,okDU,okSU,num,distText,toM,speedText,athletes,addAthlete,athlete,current,setCurrent,runs,saveRuns,addRun,setRunAthlete,deleteRun,deleteAthlete,renameAthlete,saveAthletes,efforts,dkey,mountPicker,savedNote,get,put};
})();
