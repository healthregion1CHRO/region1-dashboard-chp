(()=>{const store=new Map();const subs=[];const clone=v=>JSON.parse(JSON.stringify(v));
let pend=false;function notify(){if(pend)return;pend=true;setTimeout(()=>{pend=false;for(const s of subs)s()},5)}
const docSnap=p=>{const v=store.get(p);return{id:p.split('/').pop(),exists:v!==undefined,data:()=>v&&clone(v),metadata:{fromCache:false,hasPendingWrites:false}}};
const colSnap=c=>{const docs=[...store.keys()].filter(k=>k.split('/').slice(0,-1).join('/')===c).sort().map(docSnap);return{docs,size:docs.length,empty:!docs.length,metadata:{fromCache:false},docChanges:()=>[]}};
const doc=p=>({id:p.split('/').pop(),path:p,get:async()=>docSnap(p),set:async d=>{store.set(p,clone(d));notify()},update:async d=>{store.set(p,{...store.get(p),...clone(d)});notify()},delete:async()=>{store.delete(p);notify()},
  onSnapshot:(n)=>{const f=()=>n(docSnap(p));subs.push(f);setTimeout(f,0);return()=>{}}});
const collection=p=>({path:p,doc:id=>doc(p+'/'+(id||Math.random().toString(36).slice(2))),get:async()=>colSnap(p),onSnapshot:(n)=>{const f=()=>n(colSnap(p));subs.push(f);setTimeout(f,0);return()=>{}},
  add:async d=>{const r=doc(p+'/'+Math.random().toString(36).slice(2));await r.set(d);return r}});
window.__dl=[];
const downloads={save:async({filename,data})=>{const b=data instanceof Blob?data:new Blob([data]);const u=new Uint8Array(await b.arrayBuffer());let s='';for(let i=0;i<u.length;i+=32768)s+=String.fromCharCode(...u.subarray(i,i+32768));window.__dl.push({filename,b64:btoa(s)});return{status:'saved'}}};
const user={id:async()=>'u1',can:async()=>true,canEdit:async()=>!window.__notAdmin};
window.claude={use:async n=>n==='db'?{doc,collection}:n==='downloads'?downloads:n==='user'?user:null};
window.__store=store;})();
