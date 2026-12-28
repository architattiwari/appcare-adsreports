/* ---- history sidebar ---- */
async function hist(){const q=$('#q').value.trim().toLowerCase();let a=(await dbAll()).sort((x,y)=>y.created-x.created);
 if(q)a=a.filter(r=>(r.meta.brand+' '+r.meta.campaign).toLowerCase().includes(q));
 $('#hist').innerHTML=a.length?a.map(r=>`<div class="hi ${CUR&&CUR.id===r.id?'on':''}" data-id="${r.id}"><button class="x" data-del="${r.id}" title="Delete">×</button><b>${esc(r.meta.brand)}</b><small>${esc(r.meta.campaign)}</small><small>${new Date(r.created).toLocaleDateString('en-GB',{day:'2-digit',month:'short',year:'numeric'})}</small><span class="tg">${TP[r.tpl]?TP[r.tpl][2]:'Report'}</span></div>`).join(''):`<div class="empty">${q?'No matching reports.':'No reports yet.<br>Create your first one.'}</div>`;}
$('#hist').onclick=async e=>{const d=e.target.dataset.del;if(d){e.stopPropagation();if(confirm('Delete this report permanently?')){await dbDel(d);if(CUR&&CUR.id===d){CUR=null;home();}hist();toast('Report deleted');}return;}
 const h=e.target.closest('.hi');if(h){const r=(await dbAll()).find(x=>x.id===h.dataset.id);if(r)show(r);}};
$('#q').oninput=hist;$('#newBtn').onclick=()=>form();
$('#clearAll').onclick=async()=>{if((await dbAll()).length&&confirm('Clear ALL report history? This cannot be undone.')){await dbClear();CUR=null;home();hist();toast('History cleared');}};
/* ---- home ---- */
function home(){CUR=null;destroy();$('#view').innerHTML=`<div class="card empty"><h2 class="pg">Performance Marketing Reports</h2><p>Upload campaign data and generate a client-ready report in seconds.</p><button class="btn pri" id="h1">+ New Report</button></div>`;$('#h1').onclick=()=>form();}
function destroy(){CH.forEach(c=>c.destroy());CH=[];}
