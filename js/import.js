/* ---- AutoMap engine (extensible: add names to SYN) ---- */
const SYN={campaign:['campaign name','campaign','campaign title'],date:['date','reporting date','day','reporting starts','week','month'],
spend:['amount spent','spend','cost','total cost','total spend'],impr:['impressions','impr'],reach:['reach','unique reach'],clicks:['link clicks','clicks','outbound clicks'],
purch:['purchases','orders','website purchases','purchase conversions'],installs:['app installs','installs','mobile app installs'],subs:['subscriptions','subscribe','subscription'],
atc:['add to cart','adds to cart','atc','website adds to cart'],ci:['checkouts initiated','initiated checkout','checkouts','website checkouts initiated'],
rev:['purchase conversion value','revenue','conversion value','conv value','website purchases conversion value','purchases conversion value'],
results:['results','leads','conversions'],appr:['approve event','approve event purchase'],
ctr:['ctr','click through rate','ctr all','link click through rate'],cpc:['cpc','cost per click','avg cpc','cpc all'],cpm:['cpm','cost per 1000 impressions','cost per 1 000 impressions'],
roas:['roas','purchase roas','results roas','website purchase roas'],freq:['frequency','avg frequency'],aov:['aov','average order value','avg order value'],cvr:['cvr','conversion rate','conv rate'],
budget:['ad set budget','budget','daily budget'],ind:['result indicator','result type'],plat:['platform','publisher platform','network']};
const KEYS=Object.keys(SYN),ADD=['spend','impr','reach','clicks','purch','results','installs','subs','atc','ci','rev','appr'],RAT=['ctr','cpc','cpm','roas','freq','aov','cvr','budget'],SOFT=['date','plat','ind','appr','budget',...RAT];
const nz=s=>String(s??'').toLowerCase().replace(/\([^)]*\)/g,' ').replace(/[^a-z0-9]+/g,' ').trim();
function score(h,k){const L=String(h).toLowerCase();if(!L.trim()||/compare|change/.test(L))return 0;
 if((k==='campaign'?/status|type|\bid\b/:SOFT.includes(k)?/^$/:/\bper\b|\/|\brate\b|ratio|status|\bshare\b|%/).test(L))return 0;
 const t=nz(h);let b=0;SYN[k].forEach(s=>{if(t===s)b=Math.max(b,3);else if((' '+t+' ').includes(' '+s+' '))b=Math.max(b,1+s.length/100);});return b;}
function mapCols(h){const used=new Set(),c={};KEYS.forEach(k=>{let b=-1,bs=0;h.forEach((x,j)=>{if(used.has(j))return;const s=score(x,k);if(s>bs){bs=s;b=j;}});if(b>=0){c[k]=b;used.add(b);}});return c;}
function hdrRow(a){let bi=-1,bc=1;for(let i=0;i<Math.min(a.length,40);i++){const n=Object.keys(mapCols((a[i]||[]).map(x=>typeof x==='string'?x:''))).length;if(n>bc){bc=n;bi=i;}}return bi<0?findHeader(a):bi;}
const platOf=(n,h)=>{const a=n.toLowerCase(),t=(a+' '+h.join(' ')).toLowerCase();return /meta|facebook|instagram|\bfb\b/.test(a)?'meta':/google|adwords|youtube|gads|pmax/.test(a)?'google':/amount spent|link clicks|\breach\b/.test(t)?'meta':/impr\.|avg\. cpc|\bcost\b/.test(t)?'google':'other';};
function analyze(wb){const o=[];wb.SheetNames.forEach(n=>{const aoa=XLSX.utils.sheet_to_json(wb.Sheets[n],{header:1,raw:true,defval:null});if(aoa.length<2)return;
 const hi=hdrRow(aoa),h=headers(aoa,hi),cols=mapCols(h);if(!['spend','impr','clicks','results','purch','installs'].some(k=>cols[k]!=null))return;o.push({name:n,aoa,hi,h,cols,plat:platOf(n,h)});});return o;}
const y2=d=>{d=new Date(d.getTime()+43200000);return d.getFullYear()+'-'+String(d.getMonth()+1).padStart(2,'0')+'-'+String(d.getDate()).padStart(2,'0');};
const pd=s=>{s=s.trim();let m;if(m=s.match(/^(\d{4})-(\d{2})-(\d{2})/))return m[0];if(m=s.match(/^(\d{1,2})[\/\-.](\d{1,2})[\/\-.](\d{2,4})$/)){let y=+m[3],d=+m[1],mo=+m[2];if(y<100)y+=2000;if(mo>12&&d<=12)[d,mo]=[mo,d];return mo>=1&&mo<=12&&d>=1&&d<=31?y+'-'+String(mo).padStart(2,'0')+'-'+String(d).padStart(2,'0'):null;}if(/[a-z]{3}/i.test(s)&&/\d{4}/.test(s)){const t=new Date(s);if(!isNaN(t))return y2(t);}return null;};
function recsOf(s,cur){const {aoa,hi,cols}=s,R=[],seen=new Set();let sk=0;const g=(r,k)=>cols[k]!=null?r[cols[k]]:null;
 aoa.slice(hi+1).forEach(r=>{if(!r||!r.some(v=>v!=null&&v!==''))return;
  if(/^\s*(grand\s*|sub-?)?total/i.test(String(g(r,'campaign')??r[0]??''))||/^\s*(grand\s*)?total/i.test(String(r[0]??''))){sk++;return;}
  let d=g(r,'date');d=d instanceof Date?y2(d):typeof d==='string'?pd(d):null;const o={camp:String(g(r,'campaign')??'').trim(),date:d,plat:s.plat};
  [...ADD,...RAT].forEach(k=>o[k]=num(g(r,k)));o.ind=g(r,'ind')==null?null:String(g(r,'ind'));
  if(cols.plat!=null){const t=String(g(r,'plat')||'').toLowerCase();if(/facebook|instagram|meta|\bfb\b/.test(t))o.plat='meta';else if(/google|youtube|search|display|pmax|gdn/.test(t))o.plat='google';}
  if(![...ADD,...RAT].some(k=>o[k]!=null))return;const key=JSON.stringify(r);if(seen.has(key)){sk++;return;}seen.add(key);R.push(o);
  [cols.spend,cols.rev,cols.budget].forEach(j=>{if(j!=null&&typeof r[j]==='string'){const m=r[j].match(/[₹$€£]/);if(m&&!cur.v)cur.v=m[0];}});});return{R,sk};}
const sm=(a,k)=>{let s=null;a.forEach(x=>{if(x[k]!=null)s=(s||0)+x[k]});return s;},dz=(a,b,m=1)=>a!=null&&b!=null&&b>0?a/b*m:null;
function agg(a){const A={};ADD.forEach(k=>A[k]=sm(a,k));let rev=A.rev;if(rev==null){let t=null;a.forEach(x=>{if(x.roas!=null&&x.spend!=null)t=(t||0)+x.roas*x.spend});rev=t;}
 const wv=(k,w)=>{let n=0,d=0;a.forEach(x=>{if(x[k]!=null){const q=x[w]??1;n+=x[k]*q;d+=q;}});return d?n/d:null;};
 A.cpc=dz(A.spend,A.clicks)??wv('cpc','clicks');A.cpm=dz(A.spend,A.impr,1000)??wv('cpm','impr');A.ctr=dz(A.clicks,A.impr,100)??wv('ctr','impr');
 A.roas=dz(rev,A.spend)??wv('roas','spend');A.aov=dz(rev,A.purch)??wv('aov','purch');A.cvr=dz(A.purch,A.clicks,100)??wv('cvr','clicks');A.freq=dz(A.impr,A.reach)??wv('freq','impr');A.cpi=dz(A.spend,A.installs);
 A.budget=a.reduce((m,x)=>x.budget!=null&&(m==null||x.budget>m)?x.budget:m,null);A.ind=(a.find(x=>x.ind)||{}).ind||null;A.rev=rev;A.pr=A.purch??A.results;A.prl=A.purch!=null?'Purchases':'Results';return A;}
function groups(R){const m=new Map();R.forEach(r=>{const k=(r.camp||'Campaign data').toLowerCase();if(!m.has(k))m.set(k,{name:r.camp||'Campaign data',recs:[]});m.get(k).recs.push(r);});
 return[...m.values()].map(g=>({...g,A:agg(g.recs)})).sort((a,b)=>(b.A.spend||0)-(a.A.spend||0));}
function process(wb){const sh=analyze(wb);if(!sh.length)return{an:{err:'No sheet with recognisable marketing columns (spend, impressions, clicks, results…) was found.'}};
 const cur={v:null},warn=[];sh.forEach(s=>{const x=recsOf(s,cur);s.R=x.R;s.n=x.R.length;s.skip=x.sk?x.sk+' summary/duplicate row(s) ignored':'';});
 const acc=[],nm=s=>new Set(s.R.map(r=>r.camp.toLowerCase()).filter(Boolean)),sp=s=>sm(s.R,'spend')||0;
 sh.filter(s=>s.n).sort((a,b)=>b.n-a.n).forEach(s=>{const d=acc.find(a=>a.plat===s.plat&&(()=>{const A=nm(a),B=nm(s),o=[...B].filter(x=>A.has(x)).length;return B.size?o/B.size>.5:Math.abs(sp(a)-sp(s))<=Math.max(1,sp(a)*.01);})());
  if(d)warn.push('Sheet “'+s.name+'” looks like another view of “'+d.name+'” – skipped to avoid double-counting.');else acc.push(s);});
 if(!acc.length)return{an:{err:'Columns were recognised but no data rows were found.'}};
 const recs=acc.flatMap(s=>s.R),names=[...new Map(recs.filter(r=>r.camp).map(r=>[r.camp.toLowerCase(),r.camp])).values()],cols={};acc.forEach(s=>Object.keys(s.cols).forEach(k=>cols[k]=1));
 const hd=acc.flatMap(s=>s.h).join(' ').toLowerCase(),c=cur.v||(/usd|\$/.test(hd)?'$':/eur|€/.test(hd)?'€':/gbp|£/.test(hd)?'£':'₹');
 if(!names.length)warn.push('No campaign column found – the file name is used as the campaign name.');if(cols.reach&&cols.date)warn.push('Reach is summed across daily rows (it cannot be de-duplicated from daily data).');
 return{acc,recs,an:{sheets:acc.map(s=>({name:s.name,plat:s.plat,hi:s.hi,n:s.n,skip:s.skip})),names,rows:recs.length,warn,cur:c,cols}};}
function oldMap(s){const m=detect(s.aoa,s.hi),c=s.cols,cn=c.campaign!=null?new Set(s.aoa.slice(s.hi+1).map(r=>String(r[c.campaign]??'').trim()).filter(x=>x&&!/^total/i.test(x))).size:0;
 m.spend=c.spend??-1;m.clicks=c.clicks??-1;m.impr=c.impr??-1;m.reach=c.reach??-1;m.label=cn>1?c.campaign:(c.date??c.campaign??m.label);
 m.conv=['results','purch','installs','subs'].map(k=>c[k]).filter(j=>j!=null&&j!==m.label);return m;}
function useBest(){if(!S.acc)return;const b=S.acc.find(s=>s.plat===(S.tpl==='t1'?'google':'meta'))||S.acc[0];S.aoa=b.aoa;S.sheet=b.name;S.map=oldMap(b);}
function ingest(wb){const p=process(wb);S.an=p.an;S.acc=p.acc||null;S.recs=p.recs||null;S.aoa=null;S.map=null;useBest();autoUI();}
const tw=()=>{if(!S.an||S.an.err)return[];const c=S.an.cols||{},w=[...S.an.warn];if(S.tpl==='t3'&&!c.spend&&!c.purch&&!c.results)w.push('No spend or purchase column found – the Sales Report needs at least one.');if(S.tpl==='t4'&&!c.installs&&!c.subs)w.push('No App Installs / Subscription columns found – these will show N/A.');return w;};
function autoUI(){const a=S.an,b=$('#fileInfo');if(!b||!a)return;
 b.innerHTML=a.err?`<div class="note err">${esc(a.err)}</div>`:`<div class="note">✔ <b>${esc(S.fname)}</b> analysed automatically · ${a.sheets.length} usable sheet(s) · ${a.names.length} campaign(s) · ${a.rows} data rows</div><div class="sh">${a.sheets.map(s=>`<span>${esc(s.name)} · ${s.plat} · header row ${s.hi+1} · ${s.n} rows${s.skip?' · '+esc(s.skip):''}</span>`).join('')}</div>${a.names.length?`<div class="note">Campaigns: ${esc(a.names.slice(0,8).join(' · '))}${a.names.length>8?' …':''}</div>`:''}${tw().map(w=>`<div class="note err">${esc(w)}</div>`).join('')}`;primSel();}
