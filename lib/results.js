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
   {id, at (ms since 1970), aid (athlete id or ''), timer:'start'|'fly'|'gated'|'splits', du (distance unit),
    start: d,T · fly: d,T · gated: d1,d2,T1,T2,Tt · splits: d[] (gap before each gate), t[] (time from GO to each gate)}  (d in metres, T in seconds; a missed split is null) */
const runs=()=>get('runs',[]).filter(r=>r&&r.id&&r.timer);
const saveRuns=r=>put('runs',r);
function addRun(r){
 const run=Object.assign({id:uid(),at:Date.now(),aid:current()},r);run.du=okDU(run.du);
 const list=runs();list.push(run);saveRuns(list);return run;
}
function setRunAthlete(id,aid){const l=runs(),r=l.find(x=>x.id===id);if(r){r.aid=aid||'';saveRuns(l)}}
function deleteRun(id){saveRuns(runs().filter(r=>r.id!==id))}
function deleteAthlete(id){saveAthletes(athletes().filter(a=>a.id!==id));const l=runs();l.forEach(r=>{if(r.aid===id)r.aid=''});saveRuns(l);if(get('cur','')===id)setCurrent('')}
function renameAthlete(id,name){name=String(name||'').trim().slice(0,60);if(!name)return;const l=athletes(),a=l.find(x=>x.id===id);if(a){a.name=name;saveAthletes(l)}}

/* every run turns into efforts:
   sprint = from a standing start (gun) over d · fly = flying start over d (speed = d/T)
   Start timer -> sprint d. Speed gates -> fly d. Start gated sprint -> sprint d1 (split 1), fly d2 (split 2), sprint d1+d2 (total).
   Split sprint -> sprint to every gate it reached (0-20, 0-40 ... from the gun), fly for each split between two gates. */
const good=(d,T)=>d>0&&T>0&&isFinite(d)&&isFinite(T);
function efforts(r){
 const e=[],add=(kind,d,T,part)=>{if(good(d,T))e.push({kind,d,T,part,run:r})};
 if(r.timer==='start')add('sprint',r.d,r.T,'');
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
window.SGR={openOverlay,DU,SU,okDU,okSU,num,distText,toM,speedText,athletes,addAthlete,athlete,current,setCurrent,runs,saveRuns,addRun,setRunAthlete,deleteRun,deleteAthlete,renameAthlete,saveAthletes,efforts,dkey,mountPicker,savedNote,get,put};
})();
