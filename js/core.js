/* Pure data logic (browser + node) */
(function(root){
const num=v=>{if(v==null||v==='')return null;if(typeof v==='number')return isFinite(v)?v:null;if(v instanceof Date)return null;
 const s=String(v).replace(/\b(rs|inr)\b\.?/gi,'').replace(/[^0-9.\-]/g,'');if(s===''||s==='-'||s==='.')return null;const n=parseFloat(s);return isFinite(n)?n:null;};
const pad=n=>String(n).padStart(2,'0');
const ymd=d=>{d=new Date(d.getTime()+43200000);return d.getFullYear()+'-'+pad(d.getMonth()+1)+'-'+pad(d.getDate());};
function parseDate(s){s=s.trim();let m;
 if(m=s.match(/^(\d{4})-(\d{2})-(\d{2})/))return m[1]+'-'+m[2]+'-'+m[3];
 if(m=s.match(/^(\d{1,2})[\/\-.](\d{1,2})[\/\-.](\d{2,4})$/)){let y=+m[3];if(y<100)y+=2000;return y+'-'+pad(+m[2])+'-'+pad(+m[1]);}
 return null;}
function findHeader(aoa){for(let i=0;i<Math.min(aoa.length,30);i++){const r=aoa[i]||[];
 if(r.filter(c=>typeof c==='string'&&c.trim()!=='').length>=2&&aoa[i+1])return i;}return 0;}
function headers(aoa,hi){const r=aoa[hi]||[];let w=r.length;aoa.slice(hi).forEach(x=>{if(x.length>w)w=x.length});
 return Array.from({length:w},(_,j)=>String(r[j]??'').trim()||('Column '+(j+1)));}
const COSTPER=/(cost|cpa|cpl|cpi)\s*(per|\/)|\b(cpc|cpm|cpa|cpl|cpi|ctr)\b|rate|%/i;
const CONV=/(lead|install|subscri|result|conversion|submit|action|purchase|registration|sign.?up|enquir|inquir|order|booking)/i;
function detect(aoa,hi){const h=headers(aoa,hi);const m={hi,label:-1,spend:-1,clicks:-1,impr:-1,reach:-1,conv:[]};
 h.forEach((l,j)=>{
  if(m.label<0&&/\b(day|date|campaign|ad ?set|ad group|ad name|week|month|name)\b/i.test(l))m.label=j;
  else if(COSTPER.test(l))return;
  else if(m.spend<0&&/(amount spent|spend|^cost\b|total cost)/i.test(l))m.spend=j;
  else if(m.clicks<0&&/click/i.test(l))m.clicks=j;
  else if(m.impr<0&&/impression/i.test(l))m.impr=j;
  else if(m.reach<0&&/^reach/i.test(l))m.reach=j;
  else if(CONV.test(l))m.conv.push(j);});
 if(m.label<0){const used=[m.spend,m.clicks,m.impr,m.reach,...m.conv];
  for(let j=0;j<h.length;j++){if(used.includes(j))continue;
   const vals=aoa.slice(hi+1).map(r=>r[j]).filter(v=>v!=null&&v!=='');
   if(vals.length&&vals.filter(v=>v instanceof Date||num(v)==null).length>vals.length/2){m.label=j;break;}}}
 return m;}
function build(aoa,m){const h=headers(aoa,m.hi);const rows=[];let skipped=0;
 aoa.slice(m.hi+1).forEach(r=>{if(!r)return;const g=j=>j>=0?r[j]:null;
  let lab=g(m.label),isDate=false;
  if(lab instanceof Date){isDate=true;lab=ymd(lab);}
  else if(typeof lab==='string'&&lab.trim()){if(/^\s*(grand\s*)?total/i.test(lab)){skipped++;return;}const d=parseDate(lab);if(d){isDate=true;lab=d;}}
  const row={spend:num(g(m.spend)),clicks:num(g(m.clicks)),impr:num(g(m.impr)),reach:num(g(m.reach)),conv:{}};
  m.conv.forEach(j=>row.conv[h[j]]=num(r[j]));
  const any=[row.spend,row.clicks,row.impr,row.reach,...Object.values(row.conv)].some(v=>v!=null);
  if(!any)return;
  if(lab==null||String(lab).trim()==='')lab='Row '+(rows.length+1);
  row.label=String(lab);row.isDate=isDate;rows.push(row);});
 const isDate=rows.length>0&&rows.every(r=>r.isDate);
 if(isDate)rows.sort((a,b)=>a.label<b.label?-1:1);
 return{rows,skipped,isDate,convNames:m.conv.map(j=>h[j])};}
const sum=(rows,f)=>{let s=null;rows.forEach(r=>{const v=f(r);if(v!=null)s=(s||0)+v});return s;};
function ratio(rows,nf,df,mult=1){let n=0,d=0,c=0;rows.forEach(r=>{const a=nf(r),b=df(r);if(a!=null&&b!=null){n+=a;d+=b;c++;}});return c&&d>0?n/d*mult:null;}
function metrics(rows,convNames,primary){const M={conv:{},costPer:{}};
 M.spend=sum(rows,r=>r.spend);M.clicks=sum(rows,r=>r.clicks);M.impr=sum(rows,r=>r.impr);M.reach=sum(rows,r=>r.reach);
 convNames.forEach(c=>{M.conv[c]=sum(rows,r=>r.conv[c]);M.costPer[c]=ratio(rows,r=>r.spend,r=>r.conv[c]);});
 M.cpr=M.costPer[primary]??null;M.cpc=ratio(rows,r=>r.spend,r=>r.clicks);
 M.ctr=ratio(rows,r=>r.clicks,r=>r.impr,100);M.cpm=ratio(rows,r=>r.spend,r=>r.impr,1000);return M;}
const dv=(a,b,m=1)=>a!=null&&b!=null&&b>0?a/b*m:null;
const rowM=(r,p)=>({cost:r.spend,conv:r.conv[p]??null,cpr:dv(r.spend,r.conv[p]),clicks:r.clicks,cpc:dv(r.spend,r.clicks),ctr:dv(r.clicks,r.impr,100),impr:r.impr,cpm:dv(r.spend,r.impr,1000)});
root.PMCore={num,findHeader,headers,detect,build,metrics,rowM,sum};
if(typeof module!=='undefined')module.exports=root.PMCore;
})(typeof window!=='undefined'?window:globalThis);
