/* ---- storage: IndexedDB, falls back to memory when blocked ---- */
let dbp=null;const mem=new Map();let memMode=false;
const DB=()=>dbp||(dbp=new Promise((res,rej)=>{const q=indexedDB.open('pmr',1);q.onupgradeneeded=()=>q.result.createObjectStore('r',{keyPath:'id'});q.onsuccess=()=>res(q.result);q.onerror=()=>rej(q.error);}));
const tx=async(mode,f)=>{const d=await DB();return new Promise((res,rej)=>{const t=d.transaction('r',mode);const r=f(t.objectStore('r'));t.oncomplete=()=>res(r&&r.result);t.onerror=t.onabort=()=>rej(t.error);});};
const safe=async(db,fb)=>{if(!memMode)try{return await db();}catch(e){console.warn(e);memMode=true;toast('Browser storage is unavailable – reports will be lost when this tab closes','e');}return fb();};
const dbAll=()=>safe(()=>tx('readonly',s=>s.getAll()),()=>[...mem.values()]),dbPut=r=>safe(()=>tx('readwrite',s=>s.put(r)),()=>{mem.set(r.id,r)}),dbDel=id=>safe(()=>tx('readwrite',s=>s.delete(id)),()=>{mem.delete(id)}),dbClear=()=>safe(()=>tx('readwrite',s=>s.clear()),()=>mem.clear());
/* ---- state ---- */
let S={},CH=[],CUR=null;
const fresh=()=>({tpl:'t1',an:null,recs:null,acc:null,aoa:null,wb:null,sheet:null,map:null,mode:'file',man:[{},{},{}],meta:{},id:null,fname:''});
const fD=(iso,short)=>iso?new Date(iso+'T12:00').toLocaleDateString('en-GB',short?{day:'2-digit',month:'short'}:{day:'2-digit',month:'short',year:'numeric'}):'';
