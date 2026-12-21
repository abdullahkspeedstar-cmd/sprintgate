/* The Google Apps Script people paste into their sheet. Its layout() is also used by the Excel download and the Sheets page. */
window.SG_GS_SRC=String.raw`// SprintGate → Google Sheets
// Paste this into Extensions → Apps Script of your Google Sheet, save, then Deploy → New deployment → Web app
// (Execute as: Me, Who has access: Anyone). Paste the Web app URL into the SprintGate results page.
// Tabs it keeps: "PRs" (one row per athlete), "Progress" (first vs latest vs best, with trend lines),
// one "Progress · name" tab per athlete (best of each day, a chart per sprint type), one tab per day, and "Log" (raw rows).
const LOG=['Date','Time','Athlete','Type','Distance','Unit','Time (s)','Speed (m/s)','Timer','Part','Distance (m)','Key','Run ID'];

function book(){
  let ss=SpreadsheetApp.getActiveSpreadsheet();
  if(ss)return ss;
  // pasted into a stand-alone Apps Script project: keep the results in a sheet of its own
  const pr=PropertiesService.getScriptProperties(),id=pr.getProperty('sheet');
  if(id)try{return SpreadsheetApp.openById(id)}catch(e){}
  ss=SpreadsheetApp.create('SprintGate results');pr.setProperty('sheet',ss.getId());return ss;
}
function out(o,cb){
  // a callback name means the results page asked by script tag (JSONP), so it can read the answer
  if(cb&&/^[\w.]+$/.test(cb))return ContentService.createTextOutput(cb+'('+JSON.stringify(o)+')').setMimeType(ContentService.MimeType.JAVASCRIPT);
  return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON);
}
function doGet(e){
  const ss=book(),sh=ss.getSheetByName('Log');
  return out({ok:true,ver:2,rows:sh?Math.max(0,sh.getLastRow()-1):0,url:ss.getUrl(),name:ss.getName()},e&&e.parameter&&e.parameter.cb);
}
function doPost(e){
  const lock=LockService.getScriptLock();lock.waitLock(20000);
  try{
    const p=JSON.parse(e.postData.contents);
    if(p.app!=='sprintgate')return out({ok:false});
    if(p.frames){ // a row from the Frame analysis page
      const o=p.frames,ss=book();
      const FA=['Date','Time','Athlete','Type','Note','Steps','Contacts','Speed (m/s)','Step rate (/s)','Step length (m)','Contact (ms)','Flight (ms)','Peak thigh ω (°/s)','Angles & distances','Angular velocity','Time marks','Real fps'];
      const sh=tab(ss,'Frame analysis',FA,2);
      sh.appendRow([o.day,o.clock,o.athlete,o.type,o.note,o.steps,o.contacts,o.speed,o.rate,o.len,o.contact,o.flight,o.thighW,o.marks,o.omega,o.times,o.fps]);
      return out({ok:true});
    }
    const ss=book(),sh=tab(ss,'Log',LOG,99);
    const n=sh.getLastRow()-1;
    let data=n>0?sh.getRange(2,1,n,LOG.length).getValues():[];
    const del=new Set((p.del||[]).map(String));
    data=data.filter(r=>r[12]!==''&&!del.has(String(r[12])));
    const idx=new Map();data.forEach((r,i)=>idx.set(String(r[11]),i));
    (p.rows||[]).forEach(o=>{
      const row=[o.day,o.clock,o.athlete,o.type,o.dist,o.unit,o.time,o.ms,o.timer,o.part,o.dm,o.key,o.run];
      const i=idx.get(String(o.key));
      if(i!=null)data[i]=row;else{idx.set(String(o.key),data.length);data.push(row)}
    });
    data.sort((a,b)=>(String(b[0])+b[1]).localeCompare(String(a[0])+a[1]));
    if(n>0)sh.getRange(2,1,n,LOG.length).clearContent();
    if(data.length){sh.getRange(2,1,data.length,2).setNumberFormat('@');sh.getRange(2,1,data.length,LOG.length).setValues(data)}
    const rows=data.map(r=>({day:String(r[0]),clock:String(r[1]),athlete:r[2],type:r[3],dist:r[4],unit:r[5],time:+r[6],ms:+r[7],timer:r[8],part:r[9],dm:+r[10],run:String(r[12])}));
    draw(ss,layout(rows));
    return out({ok:true,rows:data.length});
  }finally{lock.releaseLock()}
}

// ---- layout, shared with the Excel download on the results page ----
// columns: "10 m", "30 m" … (from the gun, fastest first) then "Fly 10 m" … ; cells are times in seconds
function layout(rows){
  const cats=new Map();
  rows.forEach(r=>{const k=(r.type==='Flying'?'F':'S')+Math.round(r.dm*100);if(!cats.has(k))cats.set(k,{k:k,fly:r.type==='Flying',dm:r.dm,label:(r.type==='Flying'?'Fly ':'')+r.dist+' '+r.unit})});
  const C=[...cats.values()].sort((a,b)=>a.fly-b.fly||a.dm-b.dm);
  const key=r=>(r.type==='Flying'?'F':'S')+Math.round(r.dm*100);
  const kmh=ms=>Math.round(ms*36)/10,mph=ms=>Math.round(ms*22.369363)/10;
  // PRs: one row per athlete
  const A=new Map();
  rows.forEach(r=>{let a=A.get(r.athlete);if(!a)A.set(r.athlete,a={best:{},top:0,topDay:''});
    const k=key(r);if(!(a.best[k]>0)||r.time<a.best[k])a.best[k]=r.time;
    if(r.type==='Flying'&&r.ms>a.top){a.top=r.ms;a.topDay=r.day}});
  const prs=[['Athlete','MaxV (km/h)','MaxV (mph)'].concat(C.map(c=>c.label))];
  [...A.keys()].sort((a,b)=>String(a).localeCompare(String(b))).forEach(n=>{const a=A.get(n);
    prs.push([n,a.top?kmh(a.top):'',a.top?mph(a.top):''].concat(C.map(c=>a.best[c.k]||'')))});
  // days: one row per sprint
  const days={},runs=new Map();
  rows.forEach(r=>{let x=runs.get(r.run);if(!x)runs.set(r.run,x={day:r.day,clock:r.clock,athlete:r.athlete,timer:r.timer,t:{},top:0});
    x.t[key(r)]=r.time;if(r.type==='Flying'&&r.ms>x.top)x.top=r.ms});
  [...runs.values()].sort((a,b)=>(a.clock).localeCompare(b.clock)).forEach(x=>{
    (days[x.day]=days[x.day]||{runs:[]}).runs.push(x)});
  Object.keys(days).forEach(d=>{
    const rs=days[d].runs,cs=C.filter(c=>rs.some(x=>x.t[c.k]>0));
    days[d]=[['Time','Athlete','Timer','Top speed (km/h)'].concat(cs.map(c=>c.label))]
      .concat(rs.map(x=>[x.clock,x.athlete,x.timer,x.top?kmh(x.top):''].concat(cs.map(c=>x.t[c.k]||''))));
  });
  // progress: one tab per athlete, best of each day for every sprint type (oldest day first), plus a summary
  const P=new Map();
  rows.forEach(r=>{let p=P.get(r.athlete);if(!p)P.set(r.athlete,p={});
    const d=p[r.day]=p[r.day]||{t:{},top:0},k=key(r);
    if(!(d.t[k]>0)||r.time<d.t[k])d.t[k]=r.time;
    if(r.type==='Flying'&&r.ms>d.top)d.top=r.ms});
  const prog=[],used=new Set(),summary=[['Athlete','Sprint','Days','First day','First','Latest day','Latest','Best','Best day','Better by','Better by %']],refs=[];
  const tabName=n=>{let b=('Progress · '+n).replace(/[\[\]*?\/\\:]/g,'').slice(0,31).replace(/'+$/,'').trim(),s=b,i=2; /* no apostrophe at the end: Excel rejects it */while(used.has(s.toLowerCase()))s=b.slice(0,28)+' '+(i++);used.add(s.toLowerCase());return s};
  const r2=v=>Math.round(v*100)/100;
  [...P.keys()].sort((a,b)=>String(a).localeCompare(String(b))).forEach(n=>{
    const p=P.get(n),ds=Object.keys(p).sort(),cs=C.filter(c=>ds.some(d=>p[d].t[c.k]>0)),top=ds.some(d=>p[d].top>0);
    const series=cs.map(c=>({label:c.label,unit:'s',low:true,v:d=>p[d].t[c.k]||''}));
    if(top)series.push({label:'MaxV',unit:'km/h',low:false,v:d=>p[d].top?kmh(p[d].top):''});
    const name=tabName(n);
    const table=[['Day'].concat(series.map(s=>s.label+' ('+s.unit+')'))].concat(ds.map(d=>[d].concat(series.map(s=>s.v(d)))));
    const charts=series.map((s,i)=>({col:i+1,title:n+' · '+s.label+(s.low?' (best time each day)':' (top speed each day)'),
      axis:s.low?'Time (s), lower is better':'Speed (km/h), higher is better'}));
    prog.push({name:name,athlete:n,rows:table,charts:charts});
    series.forEach((s,i)=>{
      const pts=ds.map(d=>({d:d,v:s.v(d)})).filter(x=>x.v>0);if(!pts.length)return;
      const f=pts[0],l=pts[pts.length-1],b=pts.reduce((a,x)=>(s.low?x.v<a.v:x.v>a.v)?x:a);
      const gain=s.low?f.v-l.v:l.v-f.v;
      summary.push([n,s.label+' ('+s.unit+')',pts.length,f.d,f.v,l.d,l.v,b.v,b.d,pts.length>1?r2(gain):'',pts.length>1?r2(gain/f.v*100):'']);
      refs.push({tab:name,col:i+1,n:ds.length});
    });
  });
  return {prs:prs,days:days,prog:prog,summary:summary,refs:refs};
}

function tab(ss,name,head,pos){
  let sh=ss.getSheetByName(name);
  if(!sh){sh=ss.insertSheet(name,Math.min(pos,ss.getSheets().length));}
  if(head&&sh.getLastRow()===0){sh.appendRow(head);sh.setFrozenRows(1);sh.getRange(1,1,1,head.length).setFontWeight('bold')}
  return sh;
}
function put(sh,table,firstTime){
  sh.clear();if(!table.length)return;
  const w=Math.max.apply(null,table.map(r=>r.length));
  table=table.map(r=>r.concat(Array(w-r.length).fill('')));
  sh.getRange(1,1,table.length,w).setValues(table);
  sh.getRange(1,1,1,w).setFontWeight('bold').setBackground('#e8f5ee');
  sh.setFrozenRows(1);sh.setFrozenColumns(firstTime?2:1);
  if(table.length>1)sh.getRange(2,firstTime?5:4,table.length-1,Math.max(1,w-(firstTime?4:3))).setNumberFormat('0.00');
  sh.autoResizeColumns(1,w);
}
// a table where some columns are text (days), the rest numbers shown with 2 decimals
function putTable(sh,table,textCols,freeze){
  sh.clear();if(!table.length)return 0;
  const w=Math.max.apply(null,table.map(r=>r.length)),n=table.length;
  table=table.map(r=>r.concat(Array(w-r.length).fill('')));
  sh.getRange(1,1,n,w).setNumberFormat('0.00');
  textCols.forEach(c=>sh.getRange(1,c+1,n,1).setNumberFormat('@'));
  sh.getRange(1,1,n,w).setValues(table);
  sh.getRange(1,1,1,w).setFontWeight('bold').setBackground('#e8f5ee').setWrap(true);
  sh.setFrozenRows(1);sh.setFrozenColumns(freeze);
  sh.autoResizeColumns(1,w);
  return w;
}
function drawProgress(ss,L){
  // summary: every athlete and sprint type, first vs latest vs best, with a small trend line
  const sum=tab(ss,'Progress',null,1);
  const w=putTable(sum,L.summary,[0,1,3,5,8],2);
  sum.getRange(1,3,L.summary.length,1).setNumberFormat('0');
  if(w){
    sum.getRange(1,w+1).setValue('Trend').setFontWeight('bold').setBackground('#e8f5ee');
    L.refs.forEach((f,i)=>{
      const c=f.col<26?String.fromCharCode(65+f.col):String.fromCharCode(64+Math.floor(f.col/26),65+f.col%26),q="'"+f.tab.replace(/'/g,"''")+"'";
      sum.getRange(i+2,w+1).setFormula('=SPARKLINE('+q+'!'+c+'2:'+c+(f.n+1)+',{"charttype","line";"empty","ignore";"color","#0D0F12";"linewidth",2})');
    });
    sum.setColumnWidth(w+1,140);
  }
  // one tab per athlete: best of each day, with a chart for every sprint type
  const keep=new Set();
  L.prog.forEach((a,i)=>{
    keep.add(a.name);
    const sh=tab(ss,a.name,null,2+i);
    sh.getCharts().forEach(c=>sh.removeChart(c));
    const cols=putTable(sh,a.rows,[0],1),n=a.rows.length;
    a.charts.forEach((c,j)=>{
      const ch=sh.newChart().setChartType(Charts.ChartType.LINE)
        .addRange(sh.getRange(1,1,n,1)).addRange(sh.getRange(1,c.col+1,n,1))
        .setNumHeaders(1)
        .setOption('title',c.title).setOption('legend',{position:'none'})
        .setOption('colors',['#0D0F12']).setOption('pointSize',7).setOption('lineWidth',2)
        .setOption('interpolateNulls',true)
        .setOption('vAxis',{title:c.axis}).setOption('hAxis',{title:'Day'})
        .setOption('width',520).setOption('height',300)
        .setPosition(1+Math.floor(j/2)*16,cols+2+(j%2)*6,0,0)
        .build();
      sh.insertChart(ch);
    });
  });
  // athletes that are gone (deleted, renamed): remove their tab
  ss.getSheets().forEach(sh=>{const n=sh.getName();if(n.indexOf('Progress · ')===0&&!keep.has(n)&&ss.getSheets().length>1)ss.deleteSheet(sh)});
}
function draw(ss,L){
  put(tab(ss,'PRs',null,0),L.prs,false);
  drawProgress(ss,L);
  const days=Object.keys(L.days).sort().reverse(),at=2+L.prog.length;
  days.forEach((d,i)=>put(tab(ss,d,null,at+i),L.days[d],true));
  // a day with no sprints left (all deleted): clear its tab
  ss.getSheets().forEach(sh=>{const n=sh.getName();if(/^\d{4}-\d\d-\d\d$/.test(n)&&!L.days[n])sh.clear()});
  const s1=ss.getSheetByName('Sheet1');if(s1&&s1.getLastRow()===0&&ss.getSheets().length>1)ss.deleteSheet(s1);
}`;
