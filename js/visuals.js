/* ---- shared data for visuals + Excel ---- */
const durOk=v=>/^[1-9]\d*$/.test(String(v??''));
const durTx=m=>durOk(m.duration)?'Campaign duration: '+m.duration+(m.duration==1?' day':' days'):'';
function norm(r){if(r.recs){const k=r.recs.some(x=>x.purch!=null)?'purch':'results';return r.recs.map(x=>({...x,camp:x.camp||'Campaign data',res:x[k]}));}
 if(!r.aoa)return r.rows.map(x=>({camp:x.label,plat:'other',spend:x.spend,impr:x.impr,reach:x.reach,clicks:x.clicks,results:x.conv[r.primary],res:x.conv[r.primary]}));
 const h=headers(r.aoa,r.map.hi),c=mapCols(h),pl=platOf(r.sheet||'',h),out=[],pj=h.indexOf(r.primary);
 r.aoa.slice(r.map.hi+1).forEach(a=>{if(!a||/^\s*(grand\s*|sub-?)?total/i.test(String(a[c.campaign??r.map.label]??'')))return;
  const g=j=>j!=null&&j>=0?num(a[j]):null;let d=c.date!=null?a[c.date]:null;d=d instanceof Date?y2(d):typeof d==='string'?pd(d):null;
  const o={camp:String(a[c.campaign??r.map.label]??'').trim()||'Campaign data',plat:pl,date:d,spend:g(r.map.spend),impr:g(r.map.impr),reach:g(r.map.reach),clicks:g(r.map.clicks),results:g(pj),res:g(pj)};
  if([o.spend,o.impr,o.reach,o.clicks,o.results].every(v=>v==null))return;
  Object.keys(c).forEach(k=>{if([...ADD,...RAT].includes(k)&&!(k in o))o[k]=num(a[c[k]]);});out.push(o);});return out;}
const K=a=>{const A=agg(a);A.res=sm(a,'res');A.cpa=dz(A.spend,A.res);return A;};
const by=(R,f)=>{const m=new Map();R.forEach(x=>{const k=f(x);if(k==null)return;m.has(k)||m.set(k,[]);m.get(k).push(x);});return[...m].map(([n,a])=>({n,...K(a)}));};
const PN={meta:'Meta Ads',google:'Google Ads',other:'Other'};
const model=r=>{const R=norm(r);return{T:K(R),C:by(R,x=>x.camp).sort((a,b)=>(b.spend||0)-(a.spend||0)),D:by(R,x=>x.date).sort((a,b)=>a.n<b.n?-1:1),P:by(R,x=>PN[x.plat]||'Other'),res:r.primary||(R.some(x=>x.purch!=null)?'Purchases':'Results')};};
/* ---- visual insights pages ---- */
function viz(rep){const {T,C:cs,D,P,res}=model(rep),top=cs.slice(0,8),note=cs.length>8?' (top 8 by spend)':'',has=(a,k)=>a.some(x=>x[k]!=null),short=s=>s.length>16?s.slice(0,15)+'…':s;
 const cards={},add=(key,title,draw,html)=>cards[key]={title,draw,html};
 const ax=(t,pos)=>({position:pos,beginAtZero:true,title:{display:true,text:t},grid:{display:pos==='left'}});
 const chart=(type,labels,sets,opt)=>id=>CH.push(new Chart($('#'+id),{type,data:{labels,datasets:sets},options:{responsive:true,maintainAspectRatio:false,animation:false,plugins:{legend:{display:true,position:'bottom',labels:{boxWidth:12,font:{family:'Montserrat',size:12}}}},...opt}}));
 const dual=(type,L,a,k1,n1,k2,n2)=>chart(type,L,[[k1,n1,'y',C.teal],[k2,n2,'y1','#b08d55']].map(s=>({label:s[1],data:a.map(x=>x[s[0]]),yAxisID:s[2],backgroundColor:s[3],borderColor:s[3],pointRadius:a.length>20?0:3})),{scales:{y:ax(n1,'left'),y1:ax(n2,'right')}});
 const cur=rep.cur||'₹',sp='Spend ('+cur+')';
 if(has(top,'spend')&&has(top,'res'))add('svr','Spend vs '+res+note,dual('bar',top.map(x=>short(x.n)),top,'spend',sp,'res',res));
 const hbar=(k,label)=>chart('bar',top.filter(x=>x[k]!=null).map(x=>short(x.n)),[{label,data:top.filter(x=>x[k]!=null).map(x=>+x[k].toFixed(2)),backgroundColor:C.teal,maxBarThickness:28}],{indexAxis:'y'});
 if(has(top,'roas'))add('roas','ROAS by campaign'+note,hbar('roas','Revenue ÷ spend (x)'));
 else if(has(top,'cpa'))add('roas','Cost per result by campaign'+note,hbar('cpa','Cost per result ('+cur+')'));
 const src=rep.tpl==='t4'&&P.length>1?P:cs,sl=src.filter(x=>x.spend>0);
 if(sl.length>1){const s=sl.slice(0,7),rest=sl.slice(7).reduce((t,x)=>t+x.spend,0),L=s.map(x=>short(x.n)),V=s.map(x=>x.spend),tot=sl.reduce((t,x)=>t+x.spend,0);if(rest){L.push('Others');V.push(rest);}
  add('bud','Budget distribution ('+cur+')',chart('doughnut',L.map((l,i)=>l+' · '+nf(V[i]/tot*100,1)+'%'),[{data:V,backgroundColor:PAL}],{}));}
 const st=[['Impressions',T.impr],['Clicks',T.clicks],[res,T.res]].filter(x=>x[1]!=null);
 if(st.length>1)add('fun','Conversion funnel',null,`<div class="fun">${st.map((s,i)=>`<div><span>${esc(s[0])}: <b>${nf(s[1])}</b>${i&&st[i-1][1]?' · '+nf(s[1]/st[i-1][1]*100,2)+'% of previous':''}</span><i style="width:${100-i*30}%;background:${PAL[i]}"></i></div>`).join('')}</div>`);
 if(P.length>1)add('plat','Google Ads vs Meta Ads',dual('bar',P.map(x=>x.n),P,'spend',sp,'res',res));
 if(D.length>1){const L=D.map(x=>fD(x.n,1));
  if(has(D,'spend')||has(D,'res'))add('d1','Daily spend and '+res.toLowerCase(),dual('line',L,D,'spend',sp,'res',res));
  if(has(D,'clicks')||has(D,'impr'))add('d2','Daily clicks and impressions',dual('line',L,D,'clicks','Clicks','impr','Impressions'));}
 const order={t1:'svr d1 d2 fun roas bud',t2:'fun bud svr d1 d2 roas',t3:'roas svr bud fun d1 d2 plat',t4:'plat bud svr d1 d2 fun roas'}[rep.tpl].split(' ').filter(k=>cards[k]);
 if(!order.length)return;const el=$('#report'),m=rep.meta;el.classList.add('vz');
 const pages=[];for(let i=0;i<order.length;i+=6)pages.push(order.slice(i,i+6));
 let gap=1492-(el.classList.contains('t1')||el.classList.contains('t2')?0:el.scrollHeight);gap=((gap%1492)+1492)%1492;
 el.insertAdjacentHTML('beforeend',pages.map((p,i)=>`<div class="vp" style="margin-top:${i?0:el.matches('.t1,.t2')?1492:gap}px"><h3>Performance visuals</h3><p>${esc([m.brand,durTx(m)].filter(Boolean).join(' · '))}</p><div>${p.map(k=>`<section><h4>${esc(cards[k].title)}</h4><figure>${cards[k].html||`<canvas id="v_${k}"></canvas>`}</figure></section>`).join('')}</div></div>`).join(''));
 order.forEach(k=>cards[k].draw&&cards[k].draw('v_'+k));}
