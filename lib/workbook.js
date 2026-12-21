/* SprintGate workbook: turns the saved results (lib/results.js) into spreadsheet tabs, and writes .xlsx files.
   Used by results.html (Excel download) and sheets.html (the in-site spreadsheet).
   A tab is {name, rows (array of rows; a cell is a number, text, or {f:'=SUM(A1:A3)', v:computed}), first (frozen columns),
   ints (columns shown without decimals), charts, bold (["row:col", ...]), gen (made from results)}.
   A chart is {type:'line'|'bar', title, axis, xaxis, cat (column of the labels), vals [columns], r0 (header row), r1 (last row), ax, ay (cell it sits at)}. */
(function(){
const layout=new Function(window.SG_GS_SRC+';return layout')();
/* the older chart shape {col,title,axis}: labels in column A, values in column col, every row */
function normChart(c,nRows){
 if(c.vals)return Object.assign({type:'line',cat:0,r0:0,r1:nRows-1},c,{r1:Math.min(c.r1==null?nRows-1:c.r1,nRows-1)});
 return Object.assign({type:'line',cat:0,r0:0,r1:nRows-1,vals:[c.col],xaxis:'Day'},c);
}
const FA=['Date','Time','Athlete','Type','Note','Steps','Contacts','Speed (m/s)','Step rate (/s)','Step length (m)','Contact (ms)','Flight (ms)','Peak thigh ω (°/s)','Angles & distances','Angular velocity','Time marks','Real fps'];
const LOG=['Date','Time','Athlete','Type','Distance','Unit','Time (s)','Speed (m/s)','Timer','Part','Distance (m)'];
/* every tab, in the same order as the Google Sheet: PRs, Progress, Progress · name…, Race, Frame analysis, one per day (newest first), Log */
function fromResults(){
 const R=window.SGR,rows=R.sheetRows(R.runs()),L=layout(rows);
 const out=[{name:'PRs',rows:L.prs,first:1},{name:'Progress',rows:L.summary,first:2,ints:[2]},
  ...L.prog.map(a=>({name:a.name,rows:a.rows,first:1,charts:a.charts.map(c=>normChart(c,a.rows.length)),width:13}))];
 /* Race: one row per finisher, grouped by race */
 const A={};R.athletes().forEach(a=>A[a.id]=a.name);
 const races=R.runs().filter(r=>r.timer==='race'&&r.T>0);
 if(races.length){
  const by=new Map();races.forEach(r=>{const k=r.race||r.id;if(!by.has(k))by.set(k,[]);by.get(k).push(r)});
  const pad=n=>String(n).padStart(2,'0'),day=t=>{const d=new Date(t);return d.getFullYear()+'-'+pad(d.getMonth()+1)+'-'+pad(d.getDate())},clk=t=>{const d=new Date(t);return pad(d.getHours())+':'+pad(d.getMinutes())};
  const t=[['Date','Start','Race','Distance','Unit','Place','Athlete','Time (s)','Behind winner (s)','Speed (m/s)']];
  [...by.values()].sort((a,b)=>Math.min(...b.map(r=>r.at))-Math.min(...a.map(r=>r.at))).forEach((g,gi,all)=>{
   g.sort((a,b)=>(a.place||99)-(b.place||99)||a.T-b.T);const w=g[0].T,at=Math.min(...g.map(r=>r.at)),du=R.okDU(g[0].du);
   g.forEach(r=>t.push([day(at),clk(at),'Race '+(all.length-gi),+R.num(r.d/R.DU[du].f,2),R.DU[du].l,r.place||'',A[r.aid]||'(unassigned)',Math.round(r.T*1000)/1000,Math.round((r.T-w)*1000)/1000,r.d>0?Math.round(r.d/r.T*100)/100:'']));
  });
  out.push({name:'Race',rows:t,first:3,ints:[5]});
 }
 /* Frame analysis: rows saved on the Frame analysis page */
 const fr=R.get('frames',[]);
 if(Array.isArray(fr)&&fr.length){
  out.push({name:'Frame analysis',rows:[FA].concat(fr.slice().sort((a,b)=>(b.at||0)-(a.at||0)).map(o=>[o.day,o.clock,o.athlete,o.type,o.note,o.steps,o.contacts,o.speed,o.rate,o.len,o.contact,o.flight,o.thighW,o.marks,o.omega,o.times,o.fps])),first:3,ints:[5,6,10,11,12,16]});
 }
 Object.keys(L.days).sort().reverse().forEach(d=>out.push({name:d,rows:L.days[d],first:2}));
 out.push({name:'Log',rows:[LOG].concat(rows.slice().sort((a,b)=>b.at-a.at).map(r=>[r.day,r.clock,r.athlete,r.type,r.dist,r.unit,r.time,r.ms,r.timer,r.part,r.dm])),first:3});
 out.forEach(s=>s.gen=true);
 return out;
}
function xlsx(sheets){
 sheets=sheets.map(s=>Object.assign({},s,{charts:(s.charts||[]).filter(c=>normChart(c,s.rows.length).r1>normChart(c,s.rows.length).r0)}));
 const enc=new TextEncoder(),X=v=>String(v).replace(/&/g,'&amp;').replace(/</g,'&lt;').replace(/>/g,'&gt;').replace(/"/g,'&quot;');
 const col=i=>{let s='';i++;while(i){const m=(i-1)%26;s=String.fromCharCode(65+m)+s;i=(i-m-1)/26}return s};
 const sheetXml=(s,si)=>{const rows=s.rows,nFirst=s.first||0,ints=s.ints||[],bold=new Set(s.bold||[]),w=Math.max(1,...rows.map(r=>r.length));
  return'<?xml version="1.0" encoding="UTF-8" standalone="yes"?><worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"><sheetViews><sheetView workbookViewId="0">'+(s.plain?'':'<pane ySplit="1" xSplit="'+nFirst+'" topLeftCell="'+col(nFirst)+'2" activePane="bottomRight" state="frozen"/>')+'</sheetView></sheetViews><cols><col min="1" max="'+w+'" width="'+(s.width||14)+'" customWidth="1"/></cols><sheetData>'+
  rows.map((r,ri)=>'<row r="'+(ri+1)+'">'+r.map((v,ci)=>{const ref=col(ci)+(ri+1);
   if(v===''||v==null)return'';
   const b=bold.has(ri+':'+ci)||(ri===0&&!s.plain);
   if(typeof v==='object'){const cv=v.v,fx='<f>'+X(String(v.f).replace(/^=/,''))+'</f>';
    if(typeof cv==='number'&&isFinite(cv))return'<c r="'+ref+'" s="'+(b?1:ints.includes(ci)?3:2)+'">'+fx+'<v>'+cv+'</v></c>';
    if(typeof cv==='boolean')return'<c r="'+ref+'" t="b"'+(b?' s="1"':'')+'>'+fx+'<v>'+(cv?1:0)+'</v></c>';
    return'<c r="'+ref+'" t="str"'+(b?' s="1"':'')+'>'+fx+'<v>'+X(cv==null?'':cv)+'</v></c>'}
   if(typeof v==='number')return'<c r="'+ref+'" s="'+(b?1:ints.includes(ci)?3:2)+'"><v>'+v+'</v></c>';
   return'<c r="'+ref+'" t="inlineStr"'+(b?' s="1"':'')+'><is><t>'+X(v)+'</t></is></c>'}).join('')+'</row>').join('')+'</sheetData>'+(s.charts&&s.charts.length?'<drawing r:id="rId1"/>':'')+'</worksheet>'};
 /* a line chart per sprint type on an athlete's progress tab: days along the bottom, best time (or top speed) up the side */
 const charts=[];sheets.forEach((s,si)=>(s.charts||[]).forEach((c,j)=>charts.push({s,si,c,j})));
 const cv=v=>v&&typeof v==='object'?v.v:v;
 const chartXml=({s,c})=>{
  c=normChart(c,s.rows.length);
  const r0=c.r0,r1=c.r1,n=r1-r0,q="'"+s.name.replace(/'/g,"''")+"'",cc0=col(c.cat),body=s.rows.slice(r0+1,r1+1);
  const cat=c.cat<0?'':'<c:cat><c:strRef><c:f>'+X(q)+'!$'+cc0+'$'+(r0+2)+':$'+cc0+'$'+(r1+1)+'</c:f><c:strCache><c:ptCount val="'+n+'"/>'+body.map((r,i)=>'<c:pt idx="'+i+'"><c:v>'+X(cv(r[c.cat])==null?'':cv(r[c.cat]))+'</c:v></c:pt>').join('')+'</c:strCache></c:strRef></c:cat>';
  const COL=['0D0F12','338CED','E76624','00A888','E24D8B','9887EF'];
  const ser=c.vals.map((vc,k)=>{const cc=col(vc),clr=COL[k%COL.length];
   const val='<c:val><c:numRef><c:f>'+X(q)+'!$'+cc+'$'+(r0+2)+':$'+cc+'$'+(r1+1)+'</c:f><c:numCache><c:formatCode>0.00</c:formatCode><c:ptCount val="'+n+'"/>'+body.map((r,i)=>{const v=cv(r[vc]);return typeof v==='number'&&isFinite(v)?'<c:pt idx="'+i+'"><c:v>'+v+'</c:v></c:pt>':''}).join('')+'</c:numCache></c:numRef></c:val>';
   const name='<c:tx><c:strRef><c:f>'+X(q)+'!$'+cc+'$'+(r0+1)+'</c:f><c:strCache><c:ptCount val="1"/><c:pt idx="0"><c:v>'+X(cv((s.rows[r0]||[])[vc])==null?'':cv(s.rows[r0][vc]))+'</c:v></c:pt></c:strCache></c:strRef></c:tx>';
   const look=c.type==='bar'?'<c:spPr><a:solidFill><a:srgbClr val="'+(k?clr:'0D0F12')+'"/></a:solidFill></c:spPr><c:invertIfNegative val="0"/>'
    :'<c:spPr><a:ln w="28575" cap="rnd"><a:solidFill><a:srgbClr val="'+clr+'"/></a:solidFill><a:round/></a:ln></c:spPr><c:marker><c:symbol val="circle"/><c:size val="8"/><c:spPr><a:solidFill><a:srgbClr val="'+(k?clr:'E8FF47')+'"/></a:solidFill><a:ln w="15875"><a:solidFill><a:srgbClr val="'+clr+'"/></a:solidFill></a:ln></c:spPr></c:marker>';
   const lbl=c.vals.length===1&&n<=15?'<c:dLbls><c:numFmt formatCode="0.00" sourceLinked="0"/><c:spPr><a:noFill/><a:ln><a:noFill/></a:ln></c:spPr><c:txPr><a:bodyPr/><a:p><a:pPr><a:defRPr sz="800"/></a:pPr><a:endParaRPr lang="en-US"/></a:p></c:txPr>'+(c.type==='bar'?'<c:dLblPos val="outEnd"/>':'<c:dLblPos val="t"/>')+'<c:showLegendKey val="0"/><c:showVal val="1"/><c:showCatName val="0"/><c:showSerName val="0"/><c:showPercent val="0"/><c:showBubbleSize val="0"/></c:dLbls>':'';
   return'<c:ser><c:idx val="'+k+'"/><c:order val="'+k+'"/>'+name+look+lbl+cat+val+(c.type==='bar'?'':'<c:smooth val="0"/>')+'</c:ser>'}).join('');
  const tx=(t,sz)=>'<c:tx><c:rich><a:bodyPr/><a:p><a:pPr><a:defRPr sz="'+sz+'" b="1"/></a:pPr><a:r><a:rPr lang="en-US" sz="'+sz+'" b="1"/><a:t>'+X(t)+'</a:t></a:r></a:p></c:rich></c:tx>';
  const grid='<c:majorGridlines><c:spPr><a:ln w="6350"><a:solidFill><a:srgbClr val="E4E7EC"/></a:solidFill></a:ln></c:spPr></c:majorGridlines>';
  return'<?xml version="1.0" encoding="UTF-8" standalone="yes"?><c:chartSpace xmlns:c="http://schemas.openxmlformats.org/drawingml/2006/chart" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"><c:roundedCorners val="0"/><c:chart>'+(c.title?'<c:title>'+tx(c.title,1300)+'<c:overlay val="0"/></c:title><c:autoTitleDeleted val="0"/>':'<c:autoTitleDeleted val="1"/>')+'<c:plotArea><c:layout/>'+(c.type==='bar'?'<c:barChart><c:barDir val="col"/><c:grouping val="clustered"/><c:varyColors val="0"/>'+ser+'<c:gapWidth val="80"/><c:axId val="1001"/><c:axId val="1002"/></c:barChart>':'<c:lineChart><c:grouping val="standard"/><c:varyColors val="0"/>'+ser+'<c:marker val="1"/><c:axId val="1001"/><c:axId val="1002"/></c:lineChart>')+
   '<c:catAx><c:axId val="1001"/><c:scaling><c:orientation val="minMax"/></c:scaling><c:delete val="0"/><c:axPos val="b"/>'+(c.xaxis?'<c:title>'+tx(c.xaxis,900)+'<c:overlay val="0"/></c:title>':'')+'<c:numFmt formatCode="General" sourceLinked="0"/><c:majorTickMark val="none"/><c:minorTickMark val="none"/><c:tickLblPos val="low"/><c:txPr><a:bodyPr rot="-2700000"/><a:p><a:pPr><a:defRPr sz="800"/></a:pPr><a:endParaRPr lang="en-US"/></a:p></c:txPr><c:crossAx val="1002"/><c:crosses val="autoZero"/><c:auto val="1"/><c:lblAlgn val="ctr"/><c:lblOffset val="100"/><c:noMultiLvlLbl val="0"/></c:catAx>'+
   '<c:valAx><c:axId val="1002"/><c:scaling><c:orientation val="minMax"/></c:scaling><c:delete val="0"/><c:axPos val="l"/>'+grid+(c.axis?''+(c.axis?'<c:title>'+tx(c.axis,900)+'<c:overlay val="0"/></c:title>':'')+'':'')+'<c:numFmt formatCode="0.00" sourceLinked="0"/><c:majorTickMark val="none"/><c:minorTickMark val="none"/><c:tickLblPos val="nextTo"/><c:spPr><a:ln><a:noFill/></a:ln></c:spPr><c:txPr><a:bodyPr/><a:p><a:pPr><a:defRPr sz="800"/></a:pPr><a:endParaRPr lang="en-US"/></a:p></c:txPr><c:crossAx val="1001"/><c:crosses val="autoZero"/><c:crossBetween val="between"/></c:valAx>'+
   '</c:plotArea>'+(c.vals.length>1?'<c:legend><c:legendPos val="b"/><c:overlay val="0"/></c:legend>':'')+'<c:plotVisOnly val="1"/><c:dispBlanksAs val="span"/></c:chart><c:spPr><a:solidFill><a:srgbClr val="FFFFFF"/></a:solidFill><a:ln><a:noFill/></a:ln></c:spPr></c:chartSpace>'};
 const drawingXml=(s,list)=>{const w=Math.max(1,...s.rows.map(r=>r.length));
  return'<?xml version="1.0" encoding="UTF-8" standalone="yes"?><xdr:wsDr xmlns:xdr="http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" xmlns:c="http://schemas.openxmlformats.org/drawingml/2006/chart">'+
  list.map((x,k)=>{const c0=x.c.ax!=null?x.c.ax:w+1+(x.j%2)*8,r0=x.c.ay!=null?x.c.ay:1+Math.floor(x.j/2)*18;
   return'<xdr:twoCellAnchor editAs="oneCell"><xdr:from><xdr:col>'+c0+'</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>'+r0+'</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:from><xdr:to><xdr:col>'+(c0+7)+'</xdr:col><xdr:colOff>400000</xdr:colOff><xdr:row>'+(r0+17)+'</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:to><xdr:graphicFrame macro=""><xdr:nvGraphicFramePr><xdr:cNvPr id="'+(k+2)+'" name="Chart '+(k+1)+'"/><xdr:cNvGraphicFramePr/></xdr:nvGraphicFramePr><xdr:xfrm><a:off x="0" y="0"/><a:ext cx="0" cy="0"/></xdr:xfrm><a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/chart"><c:chart r:id="rId'+(k+1)+'"/></a:graphicData></a:graphic></xdr:graphicFrame><xdr:clientData/></xdr:twoCellAnchor>'}).join('')+'</xdr:wsDr>'};
 const withCharts=sheets.map((s,si)=>({s,si,list:charts.filter(x=>x.si===si)})).filter(x=>x.list.length);
 const rels=b=>'<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'+b+'</Relationships>';
 const files=[
  ['[Content_Types].xml','<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/><Override PartName="/xl/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml"/>'+sheets.map((s,i)=>'<Override PartName="/xl/worksheets/sheet'+(i+1)+'.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>').join('')+withCharts.map(x=>'<Override PartName="/xl/drawings/drawing'+(x.si+1)+'.xml" ContentType="application/vnd.openxmlformats-officedocument.drawing+xml"/>').join('')+charts.map((x,k)=>'<Override PartName="/xl/charts/chart'+(k+1)+'.xml" ContentType="application/vnd.openxmlformats-officedocument.drawingml.chart+xml"/>').join('')+'</Types>'],
  ['_rels/.rels','<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="xl/workbook.xml"/></Relationships>'],
  ['xl/workbook.xml','<?xml version="1.0" encoding="UTF-8" standalone="yes"?><workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"><sheets>'+sheets.map((s,i)=>'<sheet name="'+X(s.name)+'" sheetId="'+(i+1)+'" r:id="rId'+(i+1)+'"/>').join('')+'</sheets></workbook>'],
  ['xl/_rels/workbook.xml.rels','<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'+sheets.map((s,i)=>'<Relationship Id="rId'+(i+1)+'" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet'+(i+1)+'.xml"/>').join('')+'<Relationship Id="rId'+(sheets.length+1)+'" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/></Relationships>'],
  ['xl/styles.xml','<?xml version="1.0" encoding="UTF-8" standalone="yes"?><styleSheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><fonts count="2"><font><sz val="11"/><name val="Calibri"/></font><font><b/><sz val="11"/><name val="Calibri"/></font></fonts><fills count="3"><fill><patternFill patternType="none"/></fill><fill><patternFill patternType="gray125"/></fill><fill><patternFill patternType="solid"><fgColor rgb="FFE8F5EE"/></patternFill></fill></fills><borders count="1"><border><left/><right/><top/><bottom/><diagonal/></border></borders><cellStyleXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/></cellStyleXfs><cellXfs count="4"><xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0"/><xf numFmtId="0" fontId="1" fillId="2" borderId="0" xfId="0" applyFont="1" applyFill="1"/><xf numFmtId="2" fontId="0" fillId="0" borderId="0" xfId="0" applyNumberFormat="1"/><xf numFmtId="1" fontId="0" fillId="0" borderId="0" xfId="0" applyNumberFormat="1"/></cellXfs><cellStyles count="1"><cellStyle name="Normal" xfId="0" builtinId="0"/></cellStyles></styleSheet>'],
  ...sheets.map((s,i)=>['xl/worksheets/sheet'+(i+1)+'.xml',sheetXml(s,i)]),
  ...withCharts.flatMap(x=>{const k0=charts.indexOf(x.list[0]);return[
   ['xl/worksheets/_rels/sheet'+(x.si+1)+'.xml.rels',rels('<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/drawing" Target="../drawings/drawing'+(x.si+1)+'.xml"/>')],
   ['xl/drawings/drawing'+(x.si+1)+'.xml',drawingXml(x.s,x.list)],
   ['xl/drawings/_rels/drawing'+(x.si+1)+'.xml.rels',rels(x.list.map((c,k)=>'<Relationship Id="rId'+(k+1)+'" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/chart" Target="../charts/chart'+(k0+k+1)+'.xml"/>').join(''))]]}),
  ...charts.map((x,k)=>['xl/charts/chart'+(k+1)+'.xml',chartXml(x)])
 ].map(([n,t])=>[enc.encode(n),enc.encode(t)]);
 /* zip, stored (no compression) */
 const crcT=[];for(let n=0;n<256;n++){let c=n;for(let k=0;k<8;k++)c=c&1?0xEDB88320^(c>>>1):c>>>1;crcT[n]=c>>>0}
 const crc=b=>{let c=0xFFFFFFFF;for(let i=0;i<b.length;i++)c=crcT[(c^b[i])&255]^(c>>>8);return(c^0xFFFFFFFF)>>>0};
 const parts=[],cen=[];let off=0;
 const h=(n,len)=>{const a=new Uint8Array(len),v=new DataView(a.buffer);return{a,v}};
 files.forEach(([name,data])=>{
  const c=crc(data),L=h(0,30);L.v.setUint32(0,0x04034b50,true);L.v.setUint16(4,20,true);L.v.setUint32(14,c,true);L.v.setUint32(18,data.length,true);L.v.setUint32(22,data.length,true);L.v.setUint16(26,name.length,true);
  parts.push(L.a,name,data);
  const C=h(0,46);C.v.setUint32(0,0x02014b50,true);C.v.setUint16(4,20,true);C.v.setUint16(6,20,true);C.v.setUint32(16,c,true);C.v.setUint32(20,data.length,true);C.v.setUint32(24,data.length,true);C.v.setUint16(28,name.length,true);C.v.setUint32(42,off,true);
  cen.push(C.a,name);off+=30+name.length+data.length;
 });
 const cl=cen.reduce((a,b)=>a+b.length,0),E=h(0,22);E.v.setUint32(0,0x06054b50,true);E.v.setUint16(8,files.length,true);E.v.setUint16(10,files.length,true);E.v.setUint32(12,cl,true);E.v.setUint32(16,off,true);
 return new Blob([...parts,...cen,E.a],{type:'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet'});
}
/* ---------- the simple set of tabs (Sheets page and the Excel download) ----------
   PRs · Progress (per athlete: best each day + charts + first/latest/best) · Runs (every run, newest first) · Frame analysis (only if any) */
function simple(){
 const R=window.SGR,rows=R.sheetRows(R.runs()),L=layout(rows);
 const key=r=>(r.type==='Flying'?'F':'S')+Math.round(r.dm*100);
 const cats=new Map();rows.forEach(r=>{const k=key(r);if(!cats.has(k))cats.set(k,{k,fly:r.type==='Flying',dm:r.dm,label:(r.type==='Flying'?'Fly ':'')+r.dist+' '+r.unit})});
 const C=[...cats.values()].sort((a,b)=>a.fly-b.fly||a.dm-b.dm);
 const runs=new Map();
 rows.forEach(r=>{let x=runs.get(r.run);if(!x)runs.set(r.run,x={at:r.at,day:r.day,clock:r.clock.slice(0,5),athlete:r.athlete,timer:r.timer,t:{},top:0,place:''});
  x.t[key(r)]=r.time;if(r.type==='Flying'&&r.ms>x.top)x.top=r.ms;if(r.timer==='Race'&&/^place/.test(r.part))x.place=r.part.replace(/^place /,'')});
 const all=[...runs.values()].sort((a,b)=>b.at-a.at),used=C.filter(c=>all.some(x=>x.t[c.k]>0)),race=all.some(x=>x.place);
 const runT=[['Date','Time','Athlete','Timer','Top speed (km/h)'].concat(used.map(c=>c.label+' (s)'),race?['Race place']:[])]
  .concat(all.map(x=>[x.day,x.clock,x.athlete,x.timer,x.top?Math.round(x.top*36)/10:''].concat(used.map(c=>x.t[c.k]||''),race?[x.place]:[])));
 const prog=L.prog.map(a=>{
  const n=a.rows.length,sum=L.summary.filter(s=>s[0]===a.athlete);
  const rowsP=a.rows.concat([[],['Summary','Days','First','Latest','Best','Better by','Better by %']],sum.map(s=>[s[1],s[2],s[4],s[6],s[7],s[9],s[10]]));
  return{athlete:a.athlete,rows:rowsP,table:n,sumAt:n+1,charts:a.charts.map(c=>normChart(Object.assign({},c,{r0:0,r1:n-1}),n))};
 });
 const fr=R.get('frames',[]);let frames=null;
 if(Array.isArray(fr)&&fr.length)frames=[FA].concat(fr.slice().sort((a,b)=>(b.at||0)-(a.at||0)).map(o=>[o.day,o.clock,o.athlete,o.type,o.note,o.steps,o.contacts,o.speed,o.rate,o.len,o.contact,o.flight,o.thighW,o.marks,o.omega,o.times,o.fps]));
 return{prs:L.prs,runs:runT,prog,frames};
}
/* the same tabs as one Excel file; Progress holds every athlete, one block under the other, charts beside each block */
function simpleBook(){
 const S=simple(),out=[{name:'PRs',rows:S.prs,first:1}];
 const P=[],bold=[],charts=[];
 S.prog.forEach(p=>{
  const at=P.length,w=Math.max(...p.rows.map(r=>r.length));
  P.push([p.athlete]);bold.push(at+':0');
  p.rows.forEach((r,i)=>{P.push(r.slice());if(i===0||i===p.sumAt)r.forEach((v,c)=>bold.push((at+1+i)+':'+c))});
  p.charts.forEach((c,k)=>charts.push(Object.assign({},c,{r0:at+1,r1:at+p.table,ax:w+1+(k%2)*8,ay:at+Math.floor(k/2)*18})));
  const need=at+Math.ceil(p.charts.length/2)*18+1;while(P.length<need)P.push([]);P.push([]);
 });
 if(P.length)out.push({name:'Progress',rows:P,plain:true,bold,charts,width:13});
 out.push({name:'Runs',rows:S.runs,first:3});
 if(S.frames)out.push({name:'Frame analysis',rows:S.frames,first:3,ints:[5,6,10,11,12,16]});
 return out;
}

function download(blob,name){const a=document.createElement('a');a.href=URL.createObjectURL(blob);a.download=name;document.body.append(a);a.click();a.remove();setTimeout(()=>URL.revokeObjectURL(a.href),5000)}
window.SGX={layout,fromResults,simple,simpleBook,xlsx,normChart,download};
})();
