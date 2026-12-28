/* ---- Excel export (own OOXML, zipped with SheetJS CFB) ---- */
const xe=s=>String(s??'').replace(/[\x00-\x08\x0b\x0c\x0e-\x1f]/g,'').replace(/[&<>"]/g,c=>({'&':'&amp;','<':'&lt;','>':'&gt;','"':'&quot;'}[c]));
const col=i=>XLSX.utils.encode_col(i),KI={g:0,i:1,m:2,p:3,x:4,d:5},st=(k,v=0)=>v*6+KI[k];
function workbook(rep){const own=rep.tpl==='t4'&&rep.recs;if(own)rep={...rep,recs:rep.recs.map(x=>({...x,results:x.results??x.purch}))};
 const M=model(rep),R=norm(rep),T=M.T,cur=rep.cur||'₹',m=rep.meta,t=rep.tpl,sheets=[];
 if(own){[T,...M.C,...M.D,...M.P].forEach(o=>{o.res=o.results;o.cpa=dz(o.spend,o.res);o.cvr=dz(o.res,o.clicks,100);o.aov=null;});M.res='Results';}
 const cell=(v,s=0,f)=>({v,s,f}),head=a=>a.map(x=>cell(x,18));
 const raw=rep.raw||(rep.aoa?[{name:rep.sheet,aoa:rep.aoa}]:rep.manual?[{name:'Manual',aoa:[['Campaign','Cost','Leads','Clicks','Impressions','Reach'],...rep.manual.map(x=>[x.name,num(x.spend),num(x.leads),num(x.clicks),num(x.impr),num(x.reach)])]}]:[{name:'Parsed records (original file not saved)',aoa:[Object.keys(rep.recs[0]),...rep.recs.map(o=>Object.values(o))]}]);
 /* columns that the shared mapper does not cover */
 const extra=(re,wt)=>{let n=0,d=0;raw.forEach(s=>{const hi=Math.max(0,hdrRow(s.aoa)),h=s.aoa[hi]||[],j=h.findIndex(x=>re.test(String(x))),w=h.findIndex(x=>/^impr/i.test(String(x)));if(j<0)return;s.aoa.slice(hi+1).forEach(a=>{if(/total/i.test(String(a[0])))return;const v=num(a[j]);if(v==null)return;const q=wt?num(a[w])??1:1;n+=v*q;d+=q;});});return d?(wt?n/d:n):null;};
 let sis=extra(/^search impr.*share/i,1);if(sis>1)sis/=100;
 const resName={t1:'Conversions',t2:'Results',t3:'Results',t4:'Leads / results'}[t],resKey='res';
 /* key:[label,kind,value,formula text,numerator,denominator,multiplier] */
 const DEF={spend:['Total spend','m',T.spend],impr:['Impressions','i',T.impr],reach:['Reach','i',T.reach],clicks:[t==='t2'?'Link clicks':'Clicks','i',T.clicks],
  res:[resName,'i',T.res],results:[resName,'i',T.results],purch:['Purchases','i',T.purch],orders:['Total orders','i',extra(/^(total )?(website )?orders$/i)],rev:[t==='t1'?'Conversion value':'Revenue','m',T.rev],
  installs:['App installs','i',T.installs],subs:['Subscriptions','i',T.subs],atc:['Add to cart','i',T.atc],ci:['Checkouts initiated','i',T.ci],
  ctr:['CTR','p',0,'Clicks ÷ Impressions','clicks','impr',100],cpc:['CPC','m',0,'Spend ÷ Clicks','spend','clicks'],cpm:['CPM','m',0,'Spend ÷ Impressions × 1000','spend','impr',1000],
  cpa:[t==='t2'?'Cost per result':'CPA','m',0,'Spend ÷ '+resName,'spend',resKey],cpp:['Cost per purchase','m',0,'Spend ÷ Purchases','spend','purch'],roas:['ROAS','x',0,'Revenue ÷ Spend','rev','spend'],
  aov:['Average order value','m',0,'Revenue ÷ Orders (or Purchases)','rev',extra(/^(total )?(website )?orders$/i)!=null?'orders':'purch'],cvr:['Conversion rate','p',0,(t==='t1'||t==='t4'?resName:'Purchases')+' ÷ Clicks',t==='t1'?'res':t==='t4'?resKey:'purch','clicks',100],
  freq:['Frequency','x',0,'Impressions ÷ Reach','impr','reach'],sis:['Search impression share','p',sis,'Impression-weighted average of the column']};
 const want={t1:'spend impr clicks res rev ctr cpc cpm cpa roas sis',t2:'spend reach impr clicks res purch rev ctr cpc cpm cpa roas freq atc ci',t3:'rev orders purch aov spend roas cvr cpp atc ci',t4:'spend impr reach clicks results purch rev ctr cpc cpm cpa roas cvr'}[t].split(' ');
 if(t==='t4')want[want.indexOf('results')]='res';
 const get=k=>{const d=DEF[k];if(!d)return null;if(!d[4])return d[2];const a=get(d[4]),b=get(d[5]);return a!=null&&b>0?a/b*(d[6]||1):null;};
 /* campaign + daily tables */
 const F=[['spend','Spend','m'],['impr','Impressions','i'],['reach','Reach','i'],['clicks','Clicks','i'],['res',M.res,'i'],['purch','Purchases','i'],['results','Results','i'],['rev','Revenue','m'],['atc','Add to cart','i'],['ci','Checkouts initiated','i'],['installs','App installs','i'],['subs','Subscriptions','i'],['appr','Approve events','i'],['ctr','CTR','p','clicks','impr'],['cpc','CPC','m','spend','clicks'],['cpm','CPM','m','spend','impr',1000],['cpa','CPA','m','spend','res'],['roas','ROAS','x','rev','spend'],['cvr','CVR','p'],['aov','AOV','m'],['freq','Frequency','x'],['budget','Ad set budget','m']];
 const val=(o,f)=>o[f[0]]==null?null:f[2]==='p'?o[f[0]]/100:o[f[0]];
 const table=(items,lead,rows,total)=>{const cols=F.filter(f=>!(f[0]==='results'&&t==='t4'||f[0]==='res'&&t==='t3'&&rep.recs)&&items.some(o=>o[f[0]]!=null)),n=lead.length,start=rows.length+2,end=start+items.length-1,L=k=>{const i=cols.findIndex(f=>f[0]===k);return i<0?null:col(n+i);};
  const line=(o,first,r,tot)=>first.map(v=>cell(v,tot?st('g',1):0)).concat(cols.map(f=>{let fx;const a=f[3]&&L(f[3]),b=f[3]&&L(f[4]);
   if(a&&b&&o[f[4]]>0&&o[f[3]]!=null)fx=`${a}${r}/${b}${r}${f[5]?'*1000':''}`;else if(tot&&!f[3]&&['i','m'].includes(f[2])&&!['budget','aov'].includes(f[0]))fx=`SUM(${L(f[0])}${start}:${L(f[0])}${end})`;
   return cell(val(o,f),st(f[2],tot?1:0),fx);}));
  rows.push(head(lead.map(l=>l[0]).concat(cols.map(f=>f[2]==='m'?`${f[1]} (${cur})`:f[1]))));items.forEach(o=>rows.push(line(o,lead.map(l=>l[1](o)),rows.length+1)));
  if(total)rows.push(line(T,lead.map((l,i)=>i?'':'Total'),rows.length+1,true));return{cols,start,end,n,L,total:end+1,filter:`A${start-1}:${col(n+cols.length-1)}${end}`};};
 const plat=o=>[...new Set(R.filter(x=>x.camp===o.n).map(x=>PN[x.plat]||'Other'))].join(', ');
 const S2=[],tc=table(M.C,[['Campaign',o=>o.n],['Platform',plat]],S2,true);
 /* KPI summary, then platform and funnel tables */
 const keys=[...new Set([...want,...Object.keys(DEF)])].filter(k=>!(k==='results'&&t==='t4')&&!(own&&(k==='aov'||k==='cpp'))&&get(k)!=null&&!(k==='results'&&want.includes('res'))&&!(k==='res'&&want.includes('results'))),at={};keys.forEach((k,i)=>at[k]=i+2);
 const S1=[head(['KPI','Value','Unit','Formula / calculation','Interpretation'])];
 keys.forEach(k=>{const d=DEF[k],v=get(k),pct=d[1]==='p'&&d[4];let fx,note='';
  if(d[4]){if(at[d[4]]&&at[d[5]])fx=`IFERROR(B${at[d[4]]}/B${at[d[5]]}${d[6]===1000?'*1000':''},0)`;}else if(tc.L(k))fx=`'Campaign Performance'!${tc.L(k)}${tc.total}`;
  if(k==='roas')note=v>=1?'Revenue is higher than spend':'Revenue is lower than spend';
  else if(d[4]&&M.C.length>1){const c=M.C.filter(x=>x[k]!=null).sort((a,b)=>a[k]-b[k]);if(c.length>1)note=`Ranges from ${nf(c[0][k],2)}${d[1]==='p'?'%':''} (${c[0].n}) to ${nf(c.at(-1)[k],2)}${d[1]==='p'?'%':''} (${c.at(-1).n})`;}
  if(k==='reach'&&M.D.length>1)note='Summed daily reach; not de-duplicated';
  S1.push([cell(d[0]),cell(pct?v/100:v,st(d[1],2),fx),cell({m:cur,i:'Count',p:'%',x:'Ratio (x)'}[d[1]]),cell(d[3]||'Sum of the uploaded column'),cell(note)]);});
 const kpiEnd=S1.length;S1.push([],[cell('Platform summary',19)]);const tp=table(M.P,[['Platform',o=>o.n]],S1,false);
 const stages=(t==='t2'||t==='t3'?['clicks','atc','ci','purch']:['impr','clicks',resKey]).filter(k=>T[k]!=null);
 S1.push([],head(['Funnel stage','Volume']));const f0=S1.length+1;stages.forEach(k=>S1.push([cell(DEF[k][0]),cell(T[k],st('i'),`B${at[k]}`)]));const f1=S1.length;
 /* daily */
 const S3=[],td=M.D.length>1?table(M.D,[['Date',o=>new Date(o.n+'T00:00')]],S3,true):null;
 /* dashboard charts */
 const ref=(sh,c,a,b)=>`'${sh}'!$${c}$${a}:$${c}$${b}`,charts=[];
 const add=(title,type,tb,sh,keys,o={})=>{if(!tb)return;const last=Math.min(tb.end,tb.start+(o.max||400)-1);
  const ks=keys.filter(k=>tb.L(k));if(ks.length<(o.need||keys.length)||last<tb.start)return;
  charts.push({title:title+(o.max&&tb.end>last?` (top ${o.max} by spend)`:''),type,...o,date:sh==='Daily Performance',points:last-tb.start+1,cat:ref(sh,'A',tb.start,last),series:ks.map((k,i)=>({name:F.find(f=>f[0]===k)[1],kind:F.find(f=>f[0]===k)[2],ref:ref(sh,tb.L(k),tb.start,last),sec:o.combo&&i>0}))});};
 const C=(title,type,keys,o)=>add(title,type,tc,'Campaign Performance',keys,{max:12,...o}),D=(title,keys,o)=>add(title,'line',td,'Daily Performance',keys,o),P=(title,type,keys,o)=>M.P.length>1&&add(title,type,tp,'KPI Summary',keys,o);
 const funnel=title=>stages.length>1&&charts.push({title,type:'bar',horiz:true,points:stages.length,cat:ref('KPI Summary','A',f0,f1),series:[{name:'Volume',kind:'i',ref:ref('KPI Summary','B',f0,f1)}]});
 if(t==='t1'){C('Spend vs conversions','bar',['spend','res'],{combo:1});C('Clicks and impressions','bar',['clicks','impr'],{combo:1});C('Spend by campaign','bar',['spend'],{horiz:1});C('Conversions by campaign','bar',['res']);C('CTR and CPC','bar',['ctr','cpc'],{combo:1});C('ROAS by campaign','bar',['roas']);D('Daily spend and conversions',['spend','res'],{combo:1});C('Conversion value vs spend','bar',['rev','spend']);}
 if(t==='t2'){C('Spend vs purchases','bar',['spend','purch'],{combo:1});C('Reach vs impressions','bar',['reach','impr']);C('Results by campaign','bar',['res']);C('Spend by campaign','bar',['spend'],{horiz:1});C('CTR and CPC','bar',['ctr','cpc'],{combo:1});C('ROAS by campaign','bar',['roas']);D('Daily performance',['spend',T.purch!=null?'purch':'res'],{combo:1});funnel('Conversion funnel');}
 if(t==='t3'){D('Revenue trend',['rev'],{});C('Purchases vs revenue','bar',['purch','rev'],{combo:1});C('Revenue by campaign','bar',['rev'],{horiz:1});C('ROAS by campaign','bar',['roas']);C('Spend vs revenue','bar',['spend','rev']);D('Average order value trend',['aov'],{});funnel('Sales conversion funnel');C('Purchases by campaign','bar',['purch']);}
 if(t==='t4'){P('Spend by platform','doughnut',['spend']);P('Platform performance (clicks vs results)','bar',['clicks','res'],{combo:1});C('Spend vs results','bar',['spend','res'],{combo:1});C('Revenue vs spend','bar',['rev','spend']);C('Campaigns ranked by spend','bar',['spend'],{horiz:1});D('Daily performance',['spend','res'],{combo:1});funnel('Conversion funnel');P('ROAS by platform','bar',['roas']);}
 /* highlights: facts only */
 const H=[],best=(k,low)=>{const c=M.C.filter(x=>x[k]!=null);return c.length>1?c.sort((a,b)=>low?a[k]-b[k]:b[k]-a[k])[0]:null;},money=v=>cur+' '+nf(v,2);let b;
 if(b=best('spend'))H.push(`Highest spend: ${b.n} (${money(b.spend)}${T.spend?', '+nf(b.spend/T.spend*100,1)+'% of total':''}).`);
 if((b=best('res'))&&b.res>0)H.push(`Most ${M.res.toLowerCase()}: ${b.n} (${nf(b.res)}).`);
 if(b=best('roas'))H.push(`Highest ROAS: ${b.n} (${nf(b.roas,2)}x).`);
 const pr=M.P.filter(x=>x.rev!=null).sort((a,c)=>c.rev-a.rev);if(pr.length>1)H.push(`${pr[0].n} contributed the most revenue (${money(pr[0].rev)}).`);
 if(get('cpa')!=null)H.push(`Overall cost per ${M.res.toLowerCase().replace(/s$/,'')}: ${money(get('cpa'))}.`);else if(get('cpc')!=null)H.push(`Overall cost per click: ${money(get('cpc'))}.`);
 M.C.filter(x=>x.roas!=null&&x.roas<1&&x.spend>0).slice(0,3).forEach(x=>H.push(`Review: ${x.n} returned less revenue than it spent (ROAS ${nf(x.roas,2)}x).`));
 if(get('cpa')!=null&&(b=best('cpa'))){const w=M.C.filter(x=>x.cpa!=null).sort((a,c)=>c.cpa-a.cpa)[0];H.push(`Improvement area: ${w.n} has the highest cost per result (${money(w.cpa)} vs ${money(get('cpa'))} overall).`);}
 /* dashboard sheet */
 const W=14,G=[],merges=[],ht={},row=(s=28)=>{const r=Array.from({length:W},()=>cell(null,s));G.push(r);return r;};
 const put=(r,c,span,v,s,f)=>{for(let i=0;i<span;i++)G[r][c+i]=cell(null,s);G[r][c]=cell(v,s,f);if(span>1)merges.push(`${col(c)}${r+1}:${col(c+span-1)}${r+1}`);};
 const type=TPL.find(x=>x[0]===t)[1];
 row();row();row();put(0,1,12,m.title||type,20);ht[0]=40;put(1,1,12,`${m.brand}  |  ${type}`,21);put(2,1,12,`${durTx(m)||'Campaign duration: not specified'}  |  Currency: ${cur}`,21);
 const cards=want.filter(k=>get(k)!=null),ks={m:23,i:24,p:25,x:26};
 cards.forEach((k,i)=>{if(i%4===0){row();const a=G.length;row();row();ht[a]=22;ht[a+1]=38;}const r=G.length-2,c=1+(i%4)*3,d=DEF[k],v=get(k);put(r,c,3,d[0],22);put(r+1,c,3,d[1]==='p'&&d[4]?v/100:v,ks[d[1]],`'KPI Summary'!B${at[k]}`);});
 row();const top=G.length;put(top-1,1,12,'Performance charts',29);
 charts.forEach((c,i)=>c.at=[1+(i%2)*6,top+Math.floor(i/2)*18,6,17]);for(let i=0;i<Math.ceil(charts.length/2)*18;i++)row();
 row();put(G.length-1,1,12,'Performance Highlights',29);H.forEach(h=>{row();put(G.length-1,1,12,h,27);ht[G.length-1]=22;});row();
 sheets.push({name:'Visual Dashboard',rows:G,merges,ht,widths:[2,...Array(12).fill(13),2],charts,dash:true});
 const scale=(k,low)=>tc.L(k)&&tc.end>tc.start?{ref:`${tc.L(k)}${tc.start}:${tc.L(k)}${tc.end}`,low}:null;
 sheets.push({name:'KPI Summary',rows:S1,freeze:1,filter:`A1:E${kpiEnd}`,charts:[]},{name:'Campaign Performance',rows:S2,freeze:1,filter:tc.filter,charts:[],scales:[scale('roas'),scale('ctr'),scale('cpa',1)].filter(Boolean)});
 raw.forEach((s,i)=>{const w=Math.max(...s.aoa.map(a=>a.length)),hi=Math.max(0,hdrRow(s.aoa));
  sheets.push({name:raw.length>1?`Raw Data ${i+1}`:'Raw Data',rows:s.aoa.map((a,r)=>Array.from({length:w},(_,j)=>cell(a[j],r===hi?18:a[j] instanceof Date?st('d'):0))),freeze:hi+1,filter:`A${hi+1}:${col(w-1)}${s.aoa.length}`,charts:[]});});
 if(td)sheets.push({name:'Daily Performance',rows:S3,freeze:1,filter:td.filter,charts:[]});
 return sheets;}
function xlsxBytes(sheets){const z=XLSX.CFB.utils.cfb_new(),put=(p,s)=>XLSX.CFB.utils.cfb_add(z,'/'+p,new TextEncoder().encode('<?xml version="1.0" encoding="UTF-8"?>'+s));
 const NS='http://schemas.openxmlformats.org/',R=NS+'officeDocument/2006/relationships',CT='application/vnd.openxmlformats-officedocument.';
 const rels=a=>`<Relationships xmlns="${NS}package/2006/relationships">${a.map((x,i)=>`<Relationship Id="rId${i+1}" Type="${R}/${x[0]}" Target="${x[1]}"/>`).join('')}</Relationships>`;
 let types='',cn=0,dn=0;const ov=(p,t)=>types+=`<Override PartName="/${p}" ContentType="${CT}${t}+xml"/>`;
 sheets.forEach((s,i)=>{const widths=[];s.rows.forEach(r=>r.forEach((c,j)=>{if(c.s!==19&&!s.dash)widths[j]=Math.min(45,Math.max(widths[j]||12,String(c.v instanceof Date?'':c.v??'').length+4));}));
  const data=s.rows.map((r,y)=>`<row r="${y+1}"${s.ht&&s.ht[y]?` ht="${s.ht[y]}" customHeight="1"`:''}>${r.map((c,x)=>{let v=c.v;const a=`r="${col(x)}${y+1}" s="${c.s}"`;if(v instanceof Date)v=(Date.UTC(v.getFullYear(),v.getMonth(),v.getDate(),v.getHours(),v.getMinutes())-Date.UTC(1899,11,30))/864e5;
   if(v==null||v==='')return`<c ${a}/>`;return typeof v==='number'&&isFinite(v)?`<c ${a}>${c.f?`<f>${c.f}</f>`:''}<v>${v}</v></c>`:`<c ${a} t="inlineStr"><is><t xml:space="preserve">${xe(v)}</t></is></c>`;}).join('')}</row>`).join('');
  put(`xl/worksheets/sheet${i+1}.xml`,`<worksheet xmlns="${NS}spreadsheetml/2006/main" xmlns:r="${R}">${s.dash?'<sheetPr><pageSetUpPr fitToPage="1"/></sheetPr>':''}<sheetViews><sheetView workbookViewId="0"${s.dash?' showGridLines="0" tabSelected="1"/>':`><pane ySplit="${s.freeze}" topLeftCell="A${s.freeze+1}" state="frozen"/></sheetView>`}</sheetViews><sheetFormatPr defaultRowHeight="16"/><cols>${Array.from(s.widths||widths,(w,j)=>`<col min="${j+1}" max="${j+1}" width="${w||12}" customWidth="1"/>`).join('')}</cols><sheetData>${data}</sheetData>${s.filter?`<autoFilter ref="${s.filter}"/>`:''}${s.merges?`<mergeCells count="${s.merges.length}">${s.merges.map(r=>`<mergeCell ref="${r}"/>`).join('')}</mergeCells>`:''}${(s.scales||[]).map((c,k)=>`<conditionalFormatting sqref="${c.ref}"><cfRule type="colorScale" priority="${k+1}"><colorScale><cfvo type="min"/><cfvo type="max"/><color rgb="FF${c.low?'C7E3D6':'FFFFFF'}"/><color rgb="FF${c.low?'FFFFFF':'C7E3D6'}"/></colorScale></cfRule></conditionalFormatting>`).join('')}<pageMargins left=".5" right=".5" top=".6" bottom=".6" header=".3" footer=".3"/><pageSetup orientation="landscape" paperSize="9"${s.dash?' fitToHeight="0"':''}/>${s.charts.length?'<drawing r:id="rId1"/>':''}</worksheet>`);
  ov(`xl/worksheets/sheet${i+1}.xml`,'spreadsheetml.worksheet');if(!s.charts.length)return;dn++;
  put(`xl/worksheets/_rels/sheet${i+1}.xml.rels`,rels([['drawing',`../drawings/drawing${dn}.xml`]]));
  const ids=s.charts.map(c=>{const n=++cn,pie=c.type==='doughnut',CL=['0F5C4A','B08D55'],fmt={m:'#,##0',i:'#,##0',p:'0.00%',x:'0.00"x"'};
   const fill=h=>`<a:solidFill><a:srgbClr val="${h}"/></a:solidFill>`,flag=(k,v)=>`<c:${k} val="${v}"/>`;
   const ser=(x,i,line)=>`<c:ser>${flag('idx',i)}${flag('order',i)}<c:tx><c:v>${xe(x.name)}</c:v></c:tx>${pie?'':`<c:spPr>${fill(CL[i%2])}<a:ln w="28575">${fill(CL[i%2])}</a:ln></c:spPr>`}${line?'<c:marker><c:symbol val="circle"/></c:marker>':''}${pie?Array.from({length:c.points},(_,k)=>`<c:dPt>${flag('idx',k)}<c:spPr>${fill(['0F5C4A','B08D55','202820','7FA89A'][k%4])}</c:spPr></c:dPt>`).join(''):''}${!x.sec&&c.points<=(c.series.length>1?6:12)?`<c:dLbls><c:numFmt formatCode="${xe(pie?'0.0%':x.kind==='x'||x.kind==='p'?fmt[x.kind]:'#,##0')}" sourceLinked="0"/>${flag('showLegendKey',0)}${flag('showVal',pie?0:1)}${flag('showCatName',0)}${flag('showSerName',0)}${flag('showPercent',pie?1:0)}${flag('showBubbleSize',0)}</c:dLbls>`:''}<c:cat><c:${c.date?'num':'str'}Ref><c:f>${xe(c.cat)}</c:f></c:${c.date?'num':'str'}Ref></c:cat><c:val><c:numRef><c:f>${xe(x.ref)}</c:f></c:numRef></c:val></c:ser>`;
   const group=(list,off,ids,line)=>{const tag=pie?'doughnutChart':line?'lineChart':'barChart';return`<c:${tag}>${pie?'':line?flag('grouping','standard'):flag('barDir',c.horiz?'bar':'col')+flag('grouping','clustered')}${flag('varyColors',pie?1:0)}${list.map((x,i)=>ser(x,i+off,line)).join('')}${pie?flag('holeSize',55):(line?flag('marker',1):flag('gapWidth',60))+ids.map(v=>flag('axId',v)).join('')}</c:${tag}>`;};
   const cax=(id,x,del)=>`<c:catAx>${flag('axId',id)}<c:scaling>${flag('orientation',c.horiz?'maxMin':'minMax')}</c:scaling>${flag('delete',del)}${flag('axPos',c.horiz?'l':'b')}${c.date?'<c:numFmt formatCode="dd-mmm" sourceLinked="0"/>':''}${flag('crossAx',x)}</c:catAx>`;
   const vax=(id,x,x2,k)=>`<c:valAx>${flag('axId',id)}<c:scaling>${flag('orientation','minMax')}${flag('min',0)}</c:scaling>${flag('delete',0)}${flag('axPos',x2?'r':c.horiz?'b':'l')}${x2?'':'<c:majorGridlines/>'}<c:numFmt formatCode="${xe(fmt[k])}" sourceLinked="0"/>${flag('crossAx',x)}${x2?flag('crosses','max'):''}</c:valAx>`;
   const A=c.series.filter(x=>!x.sec),B=c.series.filter(x=>x.sec),line=c.type==='line';
   put(`xl/charts/chart${n}.xml`,`<c:chartSpace xmlns:c="${NS}drawingml/2006/chart" xmlns:a="${NS}drawingml/2006/main"><c:chart><c:title><c:tx><c:rich><a:bodyPr/><a:p><a:pPr><a:defRPr sz="1200" b="1"/></a:pPr><a:r><a:rPr sz="1200" b="1"/><a:t>${xe(c.title)}</a:t></a:r></a:p></c:rich></c:tx>${flag('overlay',0)}</c:title>${flag('autoTitleDeleted',0)}<c:plotArea><c:layout/>${group(A,0,[1,2],line)}${B.length?group(B,A.length,[3,4],true):''}${pie?'':cax(1,2,0)+vax(2,1,0,A[0].kind)+(B.length?cax(3,4,1)+vax(4,3,1,B[0].kind):'')}</c:plotArea><c:legend>${flag('legendPos','b')}${flag('overlay',0)}</c:legend>${flag('plotVisOnly',1)}</c:chart></c:chartSpace>`);
   ov(`xl/charts/chart${n}.xml`,'drawingml.chart');return n;});
  put(`xl/drawings/drawing${dn}.xml`,`<xdr:wsDr xmlns:xdr="${NS}drawingml/2006/spreadsheetDrawing" xmlns:a="${NS}drawingml/2006/main" xmlns:c="${NS}drawingml/2006/chart" xmlns:r="${R}">${s.charts.map((c,k)=>`<xdr:twoCellAnchor><xdr:from><xdr:col>${c.at[0]}</xdr:col><xdr:colOff>60000</xdr:colOff><xdr:row>${c.at[1]}</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:from><xdr:to><xdr:col>${c.at[0]+c.at[2]}</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>${c.at[1]+c.at[3]}</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:to><xdr:graphicFrame macro=""><xdr:nvGraphicFramePr><xdr:cNvPr id="${k+2}" name="Chart ${k+1}"/><xdr:cNvGraphicFramePr/></xdr:nvGraphicFramePr><xdr:xfrm/><a:graphic><a:graphicData uri="${NS}drawingml/2006/chart"><c:chart r:id="rId${k+1}"/></a:graphicData></a:graphic></xdr:graphicFrame><xdr:clientData/></xdr:twoCellAnchor>`).join('')}</xdr:wsDr>`);
  put(`xl/drawings/_rels/drawing${dn}.xml.rels`,rels(ids.map(n=>['chart',`../charts/chart${n}.xml`])));ov(`xl/drawings/drawing${dn}.xml`,'drawing');});
 const font=(extra,color='111111',sz=11)=>`<font>${extra}<sz val="${sz}"/><color rgb="FF${color}"/><name val="Calibri"/></font>`,fill=c=>`<fill><patternFill patternType="solid"><fgColor rgb="FF${c}"/></patternFill></fill>`;
 const xf=(n,f=0,l=0,b=0,al='')=>`<xf numFmtId="${n}" fontId="${f}" fillId="${l}" borderId="${b}" applyNumberFormat="1" applyFont="1" applyFill="1" applyBorder="1" applyAlignment="1"><alignment vertical="center" ${al}/></xf>`,fm=[0,3,164,10,165,15];
 put('xl/styles.xml',`<styleSheet xmlns="${NS}spreadsheetml/2006/main"><numFmts count="2"><numFmt numFmtId="164" formatCode="&quot;${xe(rep0cur)}&quot; #,##0.00"/><numFmt numFmtId="165" formatCode="0.00&quot;x&quot;"/></numFmts><fonts count="8">${font('')}${font('<b/>')}${font('<b/>','FFFFFF')}${font('<b/>','0F5C4A',16)}${font('<b/>','FFFFFF',22)}${font('','FFFFFF',12)}${font('<b/>','0F5C4A')}${font('<b/>','202820',20)}</fonts><fills count="7"><fill><patternFill/></fill><fill><patternFill patternType="gray125"/></fill>${fill('0F5C4A')}${fill('F3EEE2')}${fill('DCEBE5')}${fill('FAF8F3')}${fill('FFFFFF')}</fills><borders count="2"><border/><border>${['left','right','top','bottom'].map(k=>`<${k} style="thin"><color rgb="FFE3D5B8"/></${k}>`).join('')}</border></borders><cellStyleXfs count="1"><xf/></cellStyleXfs><cellXfs count="30">${fm.map(n=>xf(n)).join('')}${fm.map(n=>xf(n,1,3)).join('')}${fm.map(n=>xf(n,1,4)).join('')}${xf(0,2,2)}${xf(0,3)}${xf(0,4,2,0,'indent="1"')}${xf(0,5,2,0,'indent="1"')}${xf(0,6,4,1,'horizontal="center"')}${[164,3,10,165].map(n=>xf(n,7,6,1,'horizontal="center"')).join('')}${xf(0,0,6,1,'indent="1" wrapText="1"')}${xf(0,0,5)}${xf(0,3,5)}</cellXfs><cellStyles count="1"><cellStyle name="Normal" xfId="0" builtinId="0"/></cellStyles></styleSheet>`);
 ov('xl/styles.xml','spreadsheetml.styles');ov('xl/workbook.xml','spreadsheetml.sheet.main');
 put('xl/workbook.xml',`<workbook xmlns="${NS}spreadsheetml/2006/main" xmlns:r="${R}"><sheets>${sheets.map((s,i)=>`<sheet name="${s.name}" sheetId="${i+1}" r:id="rId${i+1}"/>`).join('')}</sheets><calcPr fullCalcOnLoad="1"/></workbook>`);
 put('xl/_rels/workbook.xml.rels',rels([...sheets.map((s,i)=>['worksheet',`worksheets/sheet${i+1}.xml`]),['styles','styles.xml']]));
 put('_rels/.rels',rels([['officeDocument','xl/workbook.xml']]));
 put('[Content_Types].xml',`<Types xmlns="${NS}package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/>${types}</Types>`);
 return XLSX.CFB.write(z,{fileType:'zip',type:'array'});}
function exportXlsx(){try{rep0cur=CUR.cur||'₹';const a=document.createElement('a');a.href=URL.createObjectURL(new Blob([new Uint8Array(xlsxBytes(workbook(CUR)))],{type:'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet'}));a.download=(CUR.meta.brand.replace(/[^\p{L}\p{N}]+/gu,'_')||'Brand')+'_Performance_Report.xlsx';a.click();toast('Excel downloaded');}catch(e){console.error(e);toast('Excel export failed: '+e.message,'e');}}
let rep0cur='₹';
