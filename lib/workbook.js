/* SprintGate workbook: turns the saved results (lib/results.js) into spreadsheet tabs, and writes .xlsx files.
   Used by results.html (Excel download) and sheets.html (the in-site spreadsheet).
   A tab is {name, rows (array of rows; a cell is a number, text, or {f:'=SUM(A1:A3)', v:computed}), first (frozen columns),
   ints (columns shown without decimals), dp1 (columns shown with 1 decimal: speeds), plainNum (columns in Excel's General format:
   distances), charts, bold (["row:col", ...]), note (a line above the table, e.g. "Snapshot from 14:05"), gen (made from results)}.
   Other numbers (times) are shown and written with 3 decimals, so 4.310 and 4.315 never read as the same time.
   A chart is {type:'line'|'bar', title, axis, xaxis, cat (column of the labels), vals [columns], r0 (header row), r1 (last row), ax, ay (cell it sits at)}. */
(function(){
const layout=new Function(window.SG_GS_SRC+';return layout')();
/* the older chart shape {col,title,axis}: labels in column A, values in column col, every row */
function normChart(c,nRows){
 if(c.vals)return Object.assign({type:'line',cat:0,r0:0,r1:nRows-1},c,{r1:Math.min(c.r1==null?nRows-1:c.r1,nRows-1)});
 return Object.assign({type:'line',cat:0,r0:0,r1:nRows-1,vals:[c.col],xaxis:'Day'},c);
}
const FA=['Date','Time','Athlete','Type','Note','Steps','Contacts','Speed (m/s)','Step rate (/s)','Step length (m)','Contact (ms)','Flight (ms)','Peak thigh ω (°/s)','Angles & distances','Angular velocity','Time marks','Real fps'];
const LOG=['Date','Time','Athlete','Type','Distance','Unit','Time (s)','Speed (m/s)','Timer','Part','Distance (m)','Run ID','Saved at'];
/* a sheet name Excel accepts without a repair prompt: none of [ ] * ? / \ :, no apostrophe first or last, 1–31 characters, unique */
function xlName(n,used){
 let b=String(n==null?'':n).replace(/[\[\]*?\/\\:]/g,'').slice(0,31).replace(/^'+|'+$/g,'').trim()||'Sheet';let s=b,i=2;
 while(used.has(s.toLowerCase()))s=(b.slice(0,28).replace(/'+$/,'')+' '+(i++));used.add(s.toLowerCase());return s;
}
function xlsx(sheets){
 {const used=new Set();sheets=sheets.map(s=>Object.assign({},s,{name:xlName(s.name,used)}))}
 sheets=sheets.map(s=>Object.assign({},s,{charts:(s.charts||[]).filter(c=>normChart(c,s.rows.length).r1>normChart(c,s.rows.length).r0)}));
 const enc=new TextEncoder(),X=v=>String(v).replace(/&/g,'&amp;').replace(/</g,'&lt;').replace(/>/g,'&gt;').replace(/"/g,'&quot;');
 const col=i=>{let s='';i++;while(i){const m=(i-1)%26;s=String.fromCharCode(65+m)+s;i=(i-m-1)/26}return s};
 /* styles: the six fixed ones the results tabs use, plus one per distinct cell format on your own sheets
    (s.styles = {"r:c": {nf: Excel number format, b, i, fc: text colour, bg: fill, al: l|c|r, wr: wrap, bd: {t,r,b,l}}}) */
 const REG={fonts:['<font><sz val="11"/><name val="Calibri"/></font>','<font><b/><sz val="11"/><name val="Calibri"/></font>'],
  fills:['<fill><patternFill patternType="none"/></fill>','<fill><patternFill patternType="gray125"/></fill>','<fill><patternFill patternType="solid"><fgColor rgb="FFE8F5EE"/></patternFill></fill>'],
  borders:['<border><left/><right/><top/><bottom/><diagonal/></border>'],numFmts:[[164,'0.000'],[165,'0.0']],
  xfs:['<xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0"/>','<xf numFmtId="0" fontId="1" fillId="2" borderId="0" xfId="0" applyFont="1" applyFill="1"/>','<xf numFmtId="164" fontId="0" fillId="0" borderId="0" xfId="0" applyNumberFormat="1"/>','<xf numFmtId="1" fontId="0" fillId="0" borderId="0" xfId="0" applyNumberFormat="1"/>','<xf numFmtId="165" fontId="0" fillId="0" borderId="0" xfId="0" applyNumberFormat="1"/>','<xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0"/>'],dxfs:[]};
 const idx=(a,x)=>{let i=a.indexOf(x);if(i<0){a.push(x);i=a.length-1}return i};
 const BUILTIN={'General':0,'0':1,'0.00':2,'#,##0':3,'#,##0.00':4,'0%':9,'0.00%':10,'@':49};
 const nfId=code=>{if(code in BUILTIN)return BUILTIN[code];let f=REG.numFmts.find(x=>x[1]===code);if(!f){f=[164+REG.numFmts.length,code];REG.numFmts.push(f)}return f[0]};
 const rgb=h=>'FF'+String(h||'').replace('#','').toUpperCase();
 const xfOf=st=>{
  const font=idx(REG.fonts,'<font>'+(st.b?'<b/>':'')+(st.i?'<i/>':'')+'<sz val="11"/>'+(st.fc?'<color rgb="'+rgb(st.fc)+'"/>':'')+'<name val="Calibri"/></font>');
  const fill=st.bg?idx(REG.fills,'<fill><patternFill patternType="solid"><fgColor rgb="'+rgb(st.bg)+'"/><bgColor indexed="64"/></patternFill></fill>'):0;
  const bd=st.bd||{},side=(k,t)=>bd[k]?'<'+t+' style="thin"><color rgb="FF667085"/></'+t+'>':'<'+t+'/>';
  const border=st.bd?idx(REG.borders,'<border>'+side('l','left')+side('r','right')+side('t','top')+side('b','bottom')+'<diagonal/></border>'):0;
  const al=st.al||st.wr?'<alignment'+(st.al?' horizontal="'+({l:'left',c:'center',r:'right'}[st.al]||'general')+'"':'')+(st.wr?' wrapText="1" vertical="top"':'')+'/>':'';
  return idx(REG.xfs,'<xf numFmtId="'+nfId(st.nf||'General')+'" fontId="'+font+'" fillId="'+fill+'" borderId="'+border+'" xfId="0" applyNumberFormat="1" applyFont="1" applyFill="1" applyBorder="1"'+(al?' applyAlignment="1">'+al+'</xf>':'/>'));
 };
 /* conditional formatting: colour scales (green = best) and top/bottom N highlights */
 const cfXml=s=>{if(!s.cf||!s.cf.length)return'';let pr=1;return s.cf.map(q=>{const sq=col(q.c1)+(q.r1+1)+':'+col(q.c2)+(q.r2+1);
  if(q.type==='scale'){const g='FF63BE7B',y='FFFFEB84',r='FFF8696B',lo=q.low?g:r,hi=q.low?r:g;return'<conditionalFormatting sqref="'+sq+'"><cfRule type="colorScale" priority="'+(pr++)+'"><colorScale><cfvo type="min"/><cfvo type="percentile" val="50"/><cfvo type="max"/><color rgb="'+lo+'"/><color rgb="'+y+'"/><color rgb="'+hi+'"/></colorScale></cfRule></conditionalFormatting>'}
  const d=idx(REG.dxfs,'<dxf><font><b/><color rgb="FF1F2A00"/></font><fill><patternFill><bgColor rgb="FFE8FF47"/></patternFill></fill></dxf>');
  return'<conditionalFormatting sqref="'+sq+'"><cfRule type="top10" dxfId="'+d+'" priority="'+(pr++)+'" rank="'+(q.n||3)+'"'+(q.low?' bottom="1"':'')+'/></conditionalFormatting>'}).join('')};
 const sheetXml=(s,si)=>{const rows=s.rows,nFirst=s.first||0,ints=s.ints||[],dp1=s.dp1||[],gn=s.plainNum||[],bold=new Set(s.bold||[]),w=Math.max(1,...rows.map(r=>r.length)),STY=s.styles||null;
  const st=ci=>ints.includes(ci)?3:dp1.includes(ci)?4:gn.includes(ci)?5:2;
  const fRow=s.frow!=null?s.frow:(s.plain?0:1),pane=fRow||nFirst?'<pane'+(fRow?' ySplit="'+fRow+'"':'')+(nFirst?' xSplit="'+nFirst+'"':'')+' topLeftCell="'+col(nFirst)+(fRow+1)+'" activePane="'+(fRow&&nFirst?'bottomRight':fRow?'bottomLeft':'topRight')+'" state="frozen"/>':'';
  const cols=s.colW?'<cols>'+Array.from({length:Math.max(w,s.colW.length)},(_,c)=>'<col min="'+(c+1)+'" max="'+(c+1)+'" width="'+(s.colW[c]?Math.max(2,Math.round(s.colW[c]/7*100)/100):(s.width||14))+'" customWidth="1"/>').join('')+'</cols>':'<cols><col min="1" max="'+w+'" width="'+(s.width||14)+'" customWidth="1"/></cols>';
  const rh=s.rowH||{};
  return'<?xml version="1.0" encoding="UTF-8" standalone="yes"?><worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">'+(s.tabColor?'<sheetPr><tabColor rgb="'+rgb(s.tabColor)+'"/></sheetPr>':'')+'<sheetViews><sheetView workbookViewId="0">'+pane+'</sheetView></sheetViews>'+cols+'<sheetData>'+
  rows.map((r,ri)=>'<row r="'+(ri+1)+'"'+(rh[ri]?' ht="'+Math.round(rh[ri]*0.75*100)/100+'" customHeight="1"':'')+'>'+r.map((v,ci)=>{const ref=col(ci)+(ri+1);
   if(v===''||v==null)return'';
   const b=bold.has(ri+':'+ci)||(ri===0&&!s.plain);
   if(STY&&STY[ri+':'+ci]){const S=Object.assign({},STY[ri+':'+ci]);if(b)S.b=1;const x=xfOf(S);
    if(typeof v==='object'){const cv=v.v,fx='<f>'+X(String(v.f).replace(/^=/,''))+'</f>';
     if(typeof cv==='number'&&isFinite(cv))return'<c r="'+ref+'" s="'+x+'">'+fx+'<v>'+cv+'</v></c>';
     if(typeof cv==='boolean')return'<c r="'+ref+'" t="b" s="'+x+'">'+fx+'<v>'+(cv?1:0)+'</v></c>';
     return'<c r="'+ref+'" t="str" s="'+x+'">'+fx+'<v>'+X(cv==null?'':cv)+'</v></c>'}
    if(typeof v==='number')return'<c r="'+ref+'" s="'+x+'"><v>'+v+'</v></c>';
    return'<c r="'+ref+'" t="inlineStr" s="'+x+'"><is><t xml:space="preserve">'+X(v)+'</t></is></c>'}
   if(typeof v==='object'){const cv=v.v,fx='<f>'+X(String(v.f).replace(/^=/,''))+'</f>';
    if(typeof cv==='number'&&isFinite(cv))return'<c r="'+ref+'" s="'+(b?1:st(ci))+'">'+fx+'<v>'+cv+'</v></c>';
    if(typeof cv==='boolean')return'<c r="'+ref+'" t="b"'+(b?' s="1"':'')+'>'+fx+'<v>'+(cv?1:0)+'</v></c>';
    return'<c r="'+ref+'" t="str"'+(b?' s="1"':'')+'>'+fx+'<v>'+X(cv==null?'':cv)+'</v></c>'}
   if(typeof v==='number')return'<c r="'+ref+'" s="'+(b?1:st(ci))+'"><v>'+v+'</v></c>';
   return'<c r="'+ref+'" t="inlineStr"'+(b?' s="1"':'')+'><is><t>'+X(v)+'</t></is></c>'}).join('')+'</row>').join('')+'</sheetData>'+cfXml(s)+(s.charts&&s.charts.length?'<drawing r:id="rId1"/>':'')+'</worksheet>'};
 const sheetXmls=sheets.map((s,i)=>sheetXml(s,i));
 /* a line chart per sprint type on an athlete's progress tab: days along the bottom, best time (or top speed) up the side */
 const charts=[];sheets.forEach((s,si)=>(s.charts||[]).forEach((c,j)=>charts.push({s,si,c,j})));
 const cv=v=>v&&typeof v==='object'?v.v:v;
 const chartXml=({s,c})=>{
  c=normChart(c,s.rows.length);
  const r0=c.r0,r1=c.r1,n=r1-r0,q="'"+s.name.replace(/'/g,"''")+"'",cc0=col(c.cat),body=s.rows.slice(r0+1,r1+1);
  const cat=c.cat<0?'':'<c:cat><c:strRef><c:f>'+X(q)+'!$'+cc0+'$'+(r0+2)+':$'+cc0+'$'+(r1+1)+'</c:f><c:strCache><c:ptCount val="'+n+'"/>'+body.map((r,i)=>'<c:pt idx="'+i+'"><c:v>'+X(cv(r[c.cat])==null?'':cv(r[c.cat]))+'</c:v></c:pt>').join('')+'</c:strCache></c:strRef></c:cat>';
  const COL=['0D0F12','338CED','E76624','00A888','E24D8B','9887EF'];
  const ser=c.vals.map((vc,k)=>{const cc=col(vc),clr=COL[k%COL.length];
   const val='<c:val><c:numRef><c:f>'+X(q)+'!$'+cc+'$'+(r0+2)+':$'+cc+'$'+(r1+1)+'</c:f><c:numCache><c:formatCode>0.000</c:formatCode><c:ptCount val="'+n+'"/>'+body.map((r,i)=>{const v=cv(r[vc]);return typeof v==='number'&&isFinite(v)?'<c:pt idx="'+i+'"><c:v>'+v+'</c:v></c:pt>':''}).join('')+'</c:numCache></c:numRef></c:val>';
   const name='<c:tx><c:strRef><c:f>'+X(q)+'!$'+cc+'$'+(r0+1)+'</c:f><c:strCache><c:ptCount val="1"/><c:pt idx="0"><c:v>'+X(cv((s.rows[r0]||[])[vc])==null?'':cv(s.rows[r0][vc]))+'</c:v></c:pt></c:strCache></c:strRef></c:tx>';
   const look=c.type==='bar'?'<c:spPr><a:solidFill><a:srgbClr val="'+(k?clr:'0D0F12')+'"/></a:solidFill></c:spPr><c:invertIfNegative val="0"/>'
    :'<c:spPr><a:ln w="28575" cap="rnd"><a:solidFill><a:srgbClr val="'+clr+'"/></a:solidFill><a:round/></a:ln></c:spPr><c:marker><c:symbol val="circle"/><c:size val="8"/><c:spPr><a:solidFill><a:srgbClr val="'+(k?clr:'E8FF47')+'"/></a:solidFill><a:ln w="15875"><a:solidFill><a:srgbClr val="'+clr+'"/></a:solidFill></a:ln></c:spPr></c:marker>';
   const lbl=c.vals.length===1&&n<=15?'<c:dLbls><c:numFmt formatCode="0.000" sourceLinked="0"/><c:spPr><a:noFill/><a:ln><a:noFill/></a:ln></c:spPr><c:txPr><a:bodyPr/><a:p><a:pPr><a:defRPr sz="800"/></a:pPr><a:endParaRPr lang="en-US"/></a:p></c:txPr>'+(c.type==='bar'?'<c:dLblPos val="outEnd"/>':'<c:dLblPos val="t"/>')+'<c:showLegendKey val="0"/><c:showVal val="1"/><c:showCatName val="0"/><c:showSerName val="0"/><c:showPercent val="0"/><c:showBubbleSize val="0"/></c:dLbls>':'';
   return'<c:ser><c:idx val="'+k+'"/><c:order val="'+k+'"/>'+name+look+lbl+cat+val+(c.type==='bar'?'':'<c:smooth val="0"/>')+'</c:ser>'}).join('');
  const tx=(t,sz)=>'<c:tx><c:rich><a:bodyPr/><a:p><a:pPr><a:defRPr sz="'+sz+'" b="1"/></a:pPr><a:r><a:rPr lang="en-US" sz="'+sz+'" b="1"/><a:t>'+X(t)+'</a:t></a:r></a:p></c:rich></c:tx>';
  const grid='<c:majorGridlines><c:spPr><a:ln w="6350"><a:solidFill><a:srgbClr val="E4E7EC"/></a:solidFill></a:ln></c:spPr></c:majorGridlines>';
  return'<?xml version="1.0" encoding="UTF-8" standalone="yes"?><c:chartSpace xmlns:c="http://schemas.openxmlformats.org/drawingml/2006/chart" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"><c:roundedCorners val="0"/><c:chart>'+(c.title?'<c:title>'+tx(c.title,1300)+'<c:overlay val="0"/></c:title><c:autoTitleDeleted val="0"/>':'<c:autoTitleDeleted val="1"/>')+'<c:plotArea><c:layout/>'+(c.type==='bar'?'<c:barChart><c:barDir val="col"/><c:grouping val="clustered"/><c:varyColors val="0"/>'+ser+'<c:gapWidth val="80"/><c:axId val="1001"/><c:axId val="1002"/></c:barChart>':'<c:lineChart><c:grouping val="standard"/><c:varyColors val="0"/>'+ser+'<c:marker val="1"/><c:axId val="1001"/><c:axId val="1002"/></c:lineChart>')+
   '<c:catAx><c:axId val="1001"/><c:scaling><c:orientation val="minMax"/></c:scaling><c:delete val="0"/><c:axPos val="b"/>'+(c.xaxis?'<c:title>'+tx(c.xaxis,900)+'<c:overlay val="0"/></c:title>':'')+'<c:numFmt formatCode="General" sourceLinked="0"/><c:majorTickMark val="none"/><c:minorTickMark val="none"/><c:tickLblPos val="low"/><c:txPr><a:bodyPr rot="-2700000"/><a:p><a:pPr><a:defRPr sz="800"/></a:pPr><a:endParaRPr lang="en-US"/></a:p></c:txPr><c:crossAx val="1002"/><c:crosses val="autoZero"/><c:auto val="1"/><c:lblAlgn val="ctr"/><c:lblOffset val="100"/><c:noMultiLvlLbl val="0"/></c:catAx>'+
   '<c:valAx><c:axId val="1002"/><c:scaling><c:orientation val="minMax"/></c:scaling><c:delete val="0"/><c:axPos val="l"/>'+grid+(c.axis?''+(c.axis?'<c:title>'+tx(c.axis,900)+'<c:overlay val="0"/></c:title>':'')+'':'')+'<c:numFmt formatCode="0.00" sourceLinked="0"/><c:majorTickMark val="none"/><c:minorTickMark val="none"/><c:tickLblPos val="nextTo"/><c:spPr><a:ln><a:noFill/></a:ln></c:spPr><c:txPr><a:bodyPr/><a:p><a:pPr><a:defRPr sz="800"/></a:pPr><a:endParaRPr lang="en-US"/></a:p></c:txPr><c:crossAx val="1001"/><c:crosses val="autoZero"/><c:crossBetween val="between"/></c:valAx>'+
   '</c:plotArea>'+(c.vals.length>1?'<c:legend><c:legendPos val="b"/><c:overlay val="0"/></c:legend>':'')+'<c:plotVisOnly val="1"/><c:dispBlanksAs val="span"/></c:chart><c:spPr><a:solidFill><a:srgbClr val="FFFFFF"/></a:solidFill><a:ln><a:noFill/></a:ln></c:spPr></c:chartSpace>'};
 const drawingXml=(s,list)=>{const w=Math.max(1,...s.rows.map(r=>r.length));
  return'<?xml version="1.0" encoding="UTF-8" standalone="yes"?><xdr:wsDr xmlns:xdr="http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" xmlns:c="http://schemas.openxmlformats.org/drawingml/2006/chart">'+
  list.map((x,k)=>{const c0=x.c.ax!=null?x.c.ax:w+1+(x.j%2)*8,r0=x.c.ay!=null?x.c.ay:1+Math.floor(x.j/2)*18,c1=x.c.bx!=null&&x.c.bx>c0?x.c.bx:c0+7,r1=x.c.by!=null&&x.c.by>r0?x.c.by:r0+17,co=x.c.bx!=null?0:400000;
   return'<xdr:twoCellAnchor editAs="oneCell"><xdr:from><xdr:col>'+c0+'</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>'+r0+'</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:from><xdr:to><xdr:col>'+c1+'</xdr:col><xdr:colOff>'+co+'</xdr:colOff><xdr:row>'+r1+'</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:to><xdr:graphicFrame macro=""><xdr:nvGraphicFramePr><xdr:cNvPr id="'+(k+2)+'" name="Chart '+(k+1)+'"/><xdr:cNvGraphicFramePr/></xdr:nvGraphicFramePr><xdr:xfrm><a:off x="0" y="0"/><a:ext cx="0" cy="0"/></xdr:xfrm><a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/chart"><c:chart r:id="rId'+(k+1)+'"/></a:graphicData></a:graphic></xdr:graphicFrame><xdr:clientData/></xdr:twoCellAnchor>'}).join('')+'</xdr:wsDr>'};
 const withCharts=sheets.map((s,si)=>({s,si,list:charts.filter(x=>x.si===si)})).filter(x=>x.list.length);
 const rels=b=>'<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'+b+'</Relationships>';
 const files=[
  ['[Content_Types].xml','<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/><Override PartName="/xl/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml"/>'+sheets.map((s,i)=>'<Override PartName="/xl/worksheets/sheet'+(i+1)+'.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>').join('')+withCharts.map(x=>'<Override PartName="/xl/drawings/drawing'+(x.si+1)+'.xml" ContentType="application/vnd.openxmlformats-officedocument.drawing+xml"/>').join('')+charts.map((x,k)=>'<Override PartName="/xl/charts/chart'+(k+1)+'.xml" ContentType="application/vnd.openxmlformats-officedocument.drawingml.chart+xml"/>').join('')+'</Types>'],
  ['_rels/.rels','<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="xl/workbook.xml"/></Relationships>'],
  ['xl/workbook.xml','<?xml version="1.0" encoding="UTF-8" standalone="yes"?><workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"><sheets>'+sheets.map((s,i)=>'<sheet name="'+X(s.name)+'" sheetId="'+(i+1)+'" r:id="rId'+(i+1)+'"/>').join('')+'</sheets></workbook>'],
  ['xl/_rels/workbook.xml.rels','<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'+sheets.map((s,i)=>'<Relationship Id="rId'+(i+1)+'" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet'+(i+1)+'.xml"/>').join('')+'<Relationship Id="rId'+(sheets.length+1)+'" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/></Relationships>'],
  ['xl/styles.xml','<?xml version="1.0" encoding="UTF-8" standalone="yes"?><styleSheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><numFmts count="'+REG.numFmts.length+'">'+REG.numFmts.map(f=>'<numFmt numFmtId="'+f[0]+'" formatCode="'+X(f[1])+'"/>').join('')+'</numFmts><fonts count="'+REG.fonts.length+'">'+REG.fonts.join('')+'</fonts><fills count="'+REG.fills.length+'">'+REG.fills.join('')+'</fills><borders count="'+REG.borders.length+'">'+REG.borders.join('')+'</borders><cellStyleXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/></cellStyleXfs><cellXfs count="'+REG.xfs.length+'">'+REG.xfs.join('')+'</cellXfs><cellStyles count="1"><cellStyle name="Normal" xfId="0" builtinId="0"/></cellStyles>'+(REG.dxfs.length?'<dxfs count="'+REG.dxfs.length+'">'+REG.dxfs.join('')+'</dxfs>':'')+'</styleSheet>'],
  ...sheets.map((s,i)=>['xl/worksheets/sheet'+(i+1)+'.xml',sheetXmls[i]]),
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
   PRs (with a rank per category) · Progress (per athlete: best each day + charts + first/latest/best + velocity profile of split runs)
   · Runs (every run, newest first) · Frame analysis (only if any) · Log (every effort, one row each) */
const r3=v=>Math.round(v*1000)/1000;
/* standard competition ranking (1, 2, 2, 4): equal values (to the millisecond, or 0.1 km/h) share a rank */
function ranks(vals,low,dp){
 const k=Math.pow(10,dp),q=v=>typeof v==='number'&&v>0?Math.round(v*k):null,qs=vals.map(q);
 return qs.map(x=>x==null?'':1+qs.filter(y=>y!=null&&(low?y<x:y>x)).length);
}
/* PRs from layout() with a rank column after MaxV and after each sprint type. Display only, recomputed with every run. */
function rankPRs(prs){
 if(prs.length<2)return{rows:prs,ints:[],dp1:[1,2],rankCols:[],cats:[]};
 const head=prs[0],body=prs.slice(1),out=[[]],ints=[],dp1=[],cats=[];
 body.forEach(()=>out.push([]));
 head.forEach((h,c)=>{
  out[0].push(h);body.forEach((r,i)=>out[i+1].push(r[c]===undefined?'':r[c]));
  if(c===0)return;
  if(/mph/.test(h)){dp1.push(out[0].length-1);return}
  const isV=/km\/h/.test(h),col=out[0].length-1;if(isV)dp1.push(col);
  cats.push({c:col,label:isV?'MaxV':h,low:!isV});
  const rk=ranks(body.map(r=>r[c]),!isV,isV?1:3);
  out[0].push((isV?'MaxV':h)+' rank');ints.push(out[0].length-1);body.forEach((r,i)=>out[i+1].push(rk[i]));
 });
 return{rows:out,ints,dp1,cats};
}
/* speed in each split of a run, from split sprint and gated sprint runs: one block per gate layout, newest runs first */
function velocityProfiles(runs){
 const segs=r=>{
  if(r.timer==='splits'&&Array.isArray(r.d)&&Array.isArray(r.t)){let cum=0,pt=0,ok=true;const o=[];
   /* a split is only known if the gates at both ends were crossed; the first one runs from GO */
   r.d.forEach((d,i)=>{const a=cum;cum+=+d||0;const T=r.t[i];o.push(T>0&&ok?{a,b:cum,T:T-pt}:null);ok=T>0;if(T>0)pt=T});
   return o}
  if(r.timer==='gated'){return[r.T1>0?{a:0,b:r.d1,T:r.T1}:null,r.T2>0?{a:r.d1,b:(r.d1||0)+(r.d2||0),T:r.T2}:null]}
  return null};
 const groups=new Map();
 runs.slice().sort((a,b)=>b.at-a.at).forEach(r=>{const s=segs(r);if(!s||!s.some(x=>x&&x.b>x.a&&x.T>0))return;
  const key=r.timer+':'+(r.timer==='splits'?r.d.join(','):r.d1+','+r.d2);if(!groups.has(key))groups.set(key,{r0:r,list:[]});groups.get(key).list.push({r,s})});
 return [...groups.values()].slice(0,3).map(g=>{
  const R=window.SGR,u=R.okDU(g.r0.du),f=R.DU[u].f,m=x=>R.num(x/f,2),list=g.list.slice(0,6);
  const n=list[0].s.length,bounds=[];let cum=0;
  if(g.r0.timer==='splits')g.r0.d.forEach(d=>{bounds.push([cum,cum+(+d||0)]);cum+=+d||0});else bounds.push([0,g.r0.d1],[g.r0.d1,(g.r0.d1||0)+(g.r0.d2||0)]);
  const head=['Split ('+R.DU[u].l+')'].concat(list.map(x=>{const d=new Date(x.r.at),p=v=>String(v).padStart(2,'0');return p(d.getDate())+'/'+p(d.getMonth()+1)+' '+p(d.getHours())+':'+p(d.getMinutes())+' (m/s)'}));
  const rows=[head];
  for(let i=0;i<n;i++)rows.push([m(bounds[i][0])+'–'+m(bounds[i][1])].concat(list.map(x=>{const q=x.s[i];return q&&q.b>q.a&&q.T>0?Math.round((q.b-q.a)/q.T*100)/100:''})));
  return{title:(g.r0.timer==='splits'?'Split sprint':'Gated sprint')+' · gates at '+bounds.map(b=>m(b[1])).join(', ')+' '+R.DU[u].l,rows};
 });
}
function simple(){
 const R=window.SGR,rows=R.sheetRows(R.runs()),L=layout(rows.filter(r=>!r.frz));
 const key=r=>(r.type==='Flying'?'F':'S')+Math.round(r.dm*100);
 const cats=new Map();rows.forEach(r=>{const k=key(r);if(!cats.has(k))cats.set(k,{k,fly:r.type==='Flying',dm:r.dm,label:(r.type==='Flying'?'Fly ':'')+r.dist+' '+r.unit})});
 const C=[...cats.values()].sort((a,b)=>a.fly-b.fly||a.dm-b.dm);
 const runs=new Map();
 rows.forEach(r=>{let x=runs.get(r.run);if(!x)runs.set(r.run,x={at:r.at,day:r.day,clock:r.clock,athlete:r.athlete,timer:r.timer,t:{},top:0,avg:0,avgD:0,place:''});
  x.t[key(r)]=r.time;if(r.type==='Flying'&&r.ms>x.top)x.top=r.ms;
  /* average speed of the longest effort from the gun (the whole run for a start timer, race, gated or split sprint) */
  if(r.type!=='Flying'&&r.dm>x.avgD){x.avgD=r.dm;x.avg=r.ms}
  if(r.timer==='Race'&&/^place/.test(r.part))x.place=r.part.replace(/^place /,'')});
 const all=[...runs.values()].sort((a,b)=>b.at-a.at),used=C.filter(c=>all.some(x=>x.t[c.k])),race=all.some(x=>x.place);
 const runT=[['Date','Time','Athlete','Timer','Avg speed from the gun (km/h)','Top flying speed (km/h)'].concat(used.map(c=>c.label+' (s)'),race?['Race place']:[])]
  .concat(all.map(x=>[x.day,x.clock,x.athlete,x.timer,x.avg?Math.round(x.avg*36)/10:'',x.top?Math.round(x.top*36)/10:''].concat(used.map(c=>x.t[c.k]||''),race?[x.place]:[])));
 const A={};R.athletes().forEach(a=>A[a.name]=a.id);
 const prog=L.prog.map(a=>{
  const n=a.rows.length,sum=L.summary.filter(s=>s[0]===a.athlete);
  const rowsP=a.rows.concat([[],['Summary','Days','First','Latest','Best','Better by','Better by %']],sum.map(s=>[s[1],s[2],s[4],s[6],s[7],s[9],s[10]]));
  const bold=[n+1];
  const charts=a.charts.map(c=>normChart(Object.assign({},c,{r0:0,r1:n-1}),n));
  /* velocity profile: speed in each split, one column per run (values identical in the Sheets page and the Excel file) */
  const aid=A[a.athlete],vp=aid?velocityProfiles(R.runs().filter(r=>r.aid===aid&&!r.frz)):[];
  vp.forEach(v=>{rowsP.push([],['Velocity profile · '+v.title]);bold.push(rowsP.length-1);const r0=rowsP.length;bold.push(r0);v.rows.forEach(r=>rowsP.push(r));
   charts.push({type:'line',title:a.athlete+' · velocity profile ('+v.title+')',axis:'Speed (m/s)',xaxis:'Split',cat:0,vals:v.rows[0].slice(1).map((_,i)=>i+1),r0,r1:rowsP.length-1})});
  return{athlete:a.athlete,rows:rowsP,table:n,sumAt:n+1,bold,charts};
 });
 const fr=R.get('frames',[]);let frames=null;
 if(Array.isArray(fr)&&fr.length)frames=[FA].concat(fr.slice().sort((a,b)=>(b.at||0)-(a.at||0)).map(o=>[o.day,o.clock,o.athlete,o.type,o.note,o.steps,o.contacts,o.speed,o.rate,o.len,o.contact,o.flight,o.thighW,o.marks,o.omega,o.times,o.fps]));
 const log=[LOG].concat(rows.slice().sort((a,b)=>b.at-a.at).map(r=>[r.day,r.clock,r.athlete,r.type,r.dist,r.unit,r.time,r.ms,r.timer,r.part,r.dm,r.run,new Date(r.at).toISOString()]));
 const P=rankPRs(L.prs);
 return{prs:P.rows,prsInts:P.ints,prsDp1:P.dp1,prsCats:P.cats,runs:runT,prog,frames,log};
}
/* the same tabs as the Sheets page, as one Excel file: PRs, Progress (every athlete, one block under the other, charts beside
   each block), Runs, Frame analysis (if any) and Log */
function simpleBook(){
 const S=simple(),out=[{name:'PRs',rows:S.prs,first:1,ints:S.prsInts,dp1:S.prsDp1}];
 const P=[],bold=[],charts=[];
 S.prog.forEach(p=>{
  const at=P.length,w=Math.max(...p.rows.map(r=>r.length));
  P.push([p.athlete]);bold.push(at+':0');
  p.rows.forEach((r,i)=>{P.push(r.slice());if(i===0||p.bold.includes(i))r.forEach((v,c)=>bold.push((at+1+i)+':'+c))});
  p.charts.forEach((c,k)=>charts.push(Object.assign({},c,{r0:at+1+c.r0,r1:at+1+c.r1,ax:w+1+(k%2)*8,ay:at+Math.floor(k/2)*18})));
  const need=at+Math.ceil(p.charts.length/2)*18+1;while(P.length<need)P.push([]);P.push([]);
 });
 if(P.length)out.push({name:'Progress',rows:P,plain:true,bold,charts,width:13});
 out.push({name:'Runs',rows:S.runs,first:3,dp1:[4,5]});
 if(S.frames)out.push({name:'Frame analysis',rows:S.frames,first:3,ints:[5,6,10,11,12,16]});
 out.push({name:'Log',rows:S.log,first:3,dp1:[],plainNum:[4,10]});
 return out;
}

function download(blob,name){const a=document.createElement('a');a.href=URL.createObjectURL(blob);a.download=name;document.body.append(a);a.click();a.remove();setTimeout(()=>URL.revokeObjectURL(a.href),5000)}
window.SGX={layout,simple,simpleBook,xlsx,normChart,download,ranks,xlName};
})();
