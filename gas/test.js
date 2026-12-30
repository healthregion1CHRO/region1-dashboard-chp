// ทดสอบสิทธิ์ฝั่งเซิร์ฟเวอร์ด้วย Apps Script จำลอง (รัน: node gas/test.js) — ไม่แตะข้อมูลจริง
const fs=require('fs'),path=require('path'),crypto=require('crypto');
const mem={},cache={},prop={ADMIN_PASSWORD:'adminadmin'};
const mkSheet=()=>{const g=[['path','updated','deleted','json']];return{getLastRow:()=>g.length,getLastColumn:()=>Math.max(...g.map(r=>r.length)),setFrozenRows(){},getRange(r,c,n=1,m=1){return{getValues:()=>Array.from({length:n},(_,i)=>Array.from({length:m},(_,j)=>(g[r-1+i]||[])[c-1+j]??'')),setValues(v){v.forEach((row,i)=>{while(g.length<r+i)g.push([]);row.forEach((x,j)=>{g[r-1+i][c-1+j]=x})});return this},clearContent(){for(let i=0;i<n;i++)for(let j=0;j<m;j++)if(g[r-1+i])g[r-1+i][c-1+j]=''}}}}};
const ss={getSheetByName:n=>mem[n]||null,insertSheet:n=>mem[n]=mkSheet()};
const G={PropertiesService:{getScriptProperties:()=>({getProperty:k=>prop[k]??null,setProperty:(k,v)=>{prop[k]=v}})},CacheService:{getScriptCache:()=>({get:k=>cache[k]??null,put:(k,v)=>{cache[k]=v},remove:k=>{delete cache[k]}})},SpreadsheetApp:{getActive:()=>ss,flush(){}},LockService:{getScriptLock:()=>({waitLock(){},releaseLock(){}})},ContentService:{MimeType:{},createTextOutput:t=>({setMimeType:()=>t})},Logger:{log(){}},
Utilities:{DigestAlgorithm:{},Charset:{},getUuid:()=>crypto.randomUUID(),computeDigest:(a,t)=>[...crypto.createHash('sha256').update(t).digest()].map(x=>x>127?x-256:x)}};
const rd=f=>fs.readFileSync(path.join(__dirname,f),'utf8');
const api=new Function(...Object.keys(G),rd('Orgs.gs')+rd('Code.gs')+';return{doPost,hash_,put_,orgOf_,ORGS}')(...Object.values(G));
const call=(fn,...args)=>JSON.parse(api.doPost({postData:{contents:JSON.stringify({fn,args})}}));
let bad=0,n=0;const ok=(t,c,x)=>{n++;if(!c){bad++;console.log('FAIL',t,JSON.stringify(x))}};
const rec=(id,org,prov,x={})=>({p:'recs/'+id,d:{id,org,prov,name:id,st:'ผ่าน',pr:'1/2569',cm:'กรรมการลับ',cs:'c1',rounds:[{res:'ผ่าน'}],...x}});
const codes={};api.ORGS.forEach(o=>codes[o[0]]=api.hash_(o[0],'12345678'));
api.put_([{p:'access/codes',d:{codes}},rec('nan','รพท.น่าน','น่าน'),rec('pua','รพร.ปัว','น่าน'),rec('nanS','สสจ.น่าน','น่าน'),rec('phrae','รพท.แพร่','แพร่'),rec('old','','น่าน',{unit:'กลุ่มงาน รพ.ปัว'}),
 {p:'committee/c1',d:{id:'c1'}},{p:'meet/m1',d:{id:'m1',ids:['phrae'],round:'1/2569'}},{p:'cfg/budget',d:{rounds:[]}},{p:'logins/o3',d:{}},{p:'logins/o4',d:{}},{p:'posdb/j18_meta',d:{count:1}},{p:'extra/x',d:{a:1}},{p:'pw/o4',d:{base:'z'}}]);
const L=o=>call('login',o,'12345678').result.token,A=call('login','เขต','adminadmin').result.token,S=L('สสจ.น่าน'),H=L('รพท.น่าน'),P=L('รพร.ปัว'),F=L('รพท.แพร่');
const ids=(t,c='recs')=>call('sync',t,0).result.docs.filter(x=>x.p.startsWith(c+'/')).map(x=>x.p.split('/')[1]).sort().join();
ok('เขตเห็นทั้งหมด',ids(A)==='nan,nanS,old,phrae,pua',ids(A));ok('สสจ. เห็นทั้งจังหวัด',ids(S)==='nan,nanS,old,pua',ids(S));ok('รพ.น่าน เห็นของตน',ids(H)==='nan',ids(H));ok('รพ.ปัว รวมข้อมูลเดิมไม่มี org',ids(P)==='old,pua',ids(P));ok('แพร่',ids(F)==='phrae',ids(F));
for(const [t,w] of [[A,'c1'],[S,''],[H,'']])ok('committee',ids(t,'committee')===w,ids(t,'committee'));
ok('logins ของตน',ids(H,'logins')===''&&ids(S,'logins')==='o3',[ids(H,'logins'),ids(S,'logins')]);ok('extra ปิด',ids(S,'extra')==='');ok('pw คนอื่น',ids(S,'pw')==='');ok('อ่านส่วนกลางได้',ids(H,'cfg')==='budget'&&ids(H,'posdb')==='j18_meta');
const sd=call('sync',H,0).result.docs;ok('ซ่อนชื่อกรรมการ',!JSON.stringify(sd).includes('กรรมการลับ'));ok('meet ไม่มี ids',!('ids' in sd.find(x=>x.p==='meet/m1').d));ok('เขตเห็น cm',JSON.stringify(call('sync',A,0)).includes('กรรมการลับ'));
ok('get นอกขอบเขต',call('get',H,'recs/phrae').result.exists===false);ok('get ในขอบเขต',call('get',H,'recs/nan').result.exists===true);ok('get committee',!call('get',H,'committee/c1').result.exists);
ok('list',call('list',H,'recs').result.map(x=>x.p).join()==='recs/nan');ok('list committee',call('list',H,'committee').result.length===0);
const W=(t,p,d)=>call('write',t,[{p,d}]),dn=r=>r.code==='denied',cur=p=>call('get',A,p).result.d;
ok('แก้นอกจังหวัด',dn(W(S,'recs/phrae',{id:'phrae',org:'สสจ.น่าน',prov:'น่าน',name:'x'})));ok('รพ. แก้ของ รพ. อื่นในจังหวัด',dn(W(H,'recs/pua',{id:'pua',org:'รพท.น่าน',name:'x'})));ok('ไม่ถูกแก้',cur('recs/phrae').name==='phrae'&&cur('recs/pua').name==='pua');
ok('ย้ายออกนอกขอบเขต',dn(W(H,'recs/nan',{id:'nan',org:'รพท.แพร่',prov:'แพร่'})));ok('ไม่ระบุหน่วยงาน',dn(W(H,'recs/n0',{id:'n0',name:'x'})));ok('หน่วยงานปลอม',dn(W(S,'recs/n1',{id:'n1',org:'สสจ.ปลอม',prov:'น่าน'})));
ok('หน่วยงานลบไม่ได้',dn(W(H,'recs/nan',null))&&!!cur('recs/nan'));
for(const p of ['committee/c1','meet/m1','cfg/budget','posdb/j18_meta','access/codes','logins/o4','pw/o4','pwview/org_o4','demo/pos','extra/x','new/x'])ok('เขียน '+p,dn(W(H,p,{a:1})));
ok('แก้ของตนได้',!W(H,'recs/nan',{id:'nan',org:'รพท.น่าน',prov:'แพร่',name:'ใหม่',st:'ไม่ผ่าน',r1:'pass',rounds:[]}).error);let r=cur('recs/nan');ok('คงผลที่เขตบันทึก',r.name==='ใหม่'&&r.st==='ผ่าน'&&r.cm==='กรรมการลับ'&&r.cs==='c1'&&r.rounds.length===1&&!('r1' in r)&&r.prov==='น่าน',r);
W(H,'recs/n2',{id:'n2',org:'รพท.น่าน',st:'ผ่าน',pr:'9/2569',cm:'x'});r=cur('recs/n2');ok('คำขอใหม่เริ่มที่รอพิจารณา',r.st==='รอพิจารณา'&&!('pr' in r)&&!('cm' in r),r);
ok('สสจ. แก้ของ รพ. ในจังหวัด',!W(S,'recs/pua',{id:'pua',org:'รพร.ปัว',name:'ผ่าน สสจ.'}).error&&cur('recs/pua').name==='ผ่าน สสจ.');
const b=call('write',H,[{p:'recs/n3',d:{id:'n3',org:'รพท.น่าน'}},{p:'recs/phrae',d:{id:'phrae',org:'รพท.น่าน'}}]);ok('ชุดที่มีรายการต้องห้าม = ไม่บันทึกเลย',dn(b)&&!call('get',A,'recs/n3').result.exists);
ok('logins/pw ของตน',!W(H,'pw/o13',{base:1}).error&&!W(H,'logins/o13',{}).error);
const rv=call('sync',H,0).result.rev;W(A,'recs/n2',{...cur('recs/n2'),org:'รพท.แพร่',prov:'แพร่'});const y=call('sync',H,rv).result.docs;ok('ย้ายต้นสังกัด → ลบจากหน่วยงานเดิม',y.length===1&&y[0].d===null,y);ok('หน่วยงานใหม่ได้รับ',ids(F)==='n2,phrae');
ok('เขตเขียน/ลบได้',!W(A,'committee/c2',{id:'c2'}).error&&!W(A,'recs/n2',null).error&&!call('get',A,'recs/n2').result.exists);ok('token ปลอม',call('sync','zz',0).code==='auth');
// กฎ orgOf ต้องตรงกับ index.html
const hp=process.argv[2]||path.join(__dirname,'..','index.html');const h=fs.readFileSync(hp,'utf8').replace(/\r\n/g,'\n'),a=h.indexOf('function orgOf(r)');const web=new Function('ORGS',h.slice(a,h.indexOf('const STS=',a))+'return orgOf')(api.ORGS);
for(const u of ['รพ.น่าน','กลุ่มงาน รพ.เชียงรายฯ','โรงพยาบาลเชียงรายประชานุเคราะห์','รพ.นครพิงค์','รพร.ปัว','สสอ.สองแคว','รพ.เชียงกลาง',''])for(const p of ['น่าน','เชียงราย','เชียงใหม่',''])ok('orgOf '+u+p,web({unit:u,prov:p})===api.orgOf_({unit:u,prov:p}));
console.log(bad?`ไม่ผ่าน ${bad}/${n}`:`ผ่านทั้งหมด ${n} ข้อ`);process.exit(bad?1:0);
