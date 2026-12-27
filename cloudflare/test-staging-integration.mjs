/* Entire Worker -> signed Apps Script -> fake Google Spreadsheet integration.
   All external systems simulated in process. No network, secrets, real patients, or deployed systems. */
import assert from 'node:assert/strict';
import fs from 'node:fs';
import vm from 'node:vm';
import {createHmac,randomUUID} from 'node:crypto';
import {performance} from 'node:perf_hooks';
import {pathToFileURL} from 'node:url';
import {handle} from './worker.mjs';
const day='2026-12-27',origin='https://synthetic-fabella.example';
const env={ENABLE_STAGING_HEALTH:'true',APPS_SCRIPT_URL:'https://script.google.com/macros/s/SYNTHETIC_QA/exec',FABELLA_GATEWAY_KEY:'a'.repeat(64)};
const pin='736251',properties={FABELLA_SHEET_ID:'SYNTHETIC_ONLY',FABELLA_PIN_PEPPER:'TEST_ONLY_PEPPER',FABELLA_GATEWAY_KEY:env.FABELLA_GATEWAY_KEY,FABELLA_AI_EXPORT_ENABLED:'true',FABELLA_AI_EXPORT_STAGING_SHEET_ID:'SYNTHETIC_ONLY'};
const dateBack=n=>new Date(Date.parse(day+'T12:00:00Z')-n*86400000).toISOString().slice(0,10);
const roles=[
 ['QA Director','Direktur','', '','Cimanggis'],
 ['QA Manager','Manager','Manager Klinik','','Rolling'],
 ['QA Supervisor','Supervisor','Supervisor Cabang','Cimanggis','Cimanggis'],
 ['QA Coordinator','Koordinator','Koordinator & Kepala Tim','Kasir','Rolling'],
 ['QA Admin','Admin','','','Rolling'],
 ['QA Staff A','Staf','Kasir','','Cimanggis'],
 ['QA Staff B','Staf','Kasir','','Gunung Putri'],
 ['QA Leader','Leader','Leader','','Gunung Putri'],
 ['QA New Staff','Staf','Kasir','','Cimanggis'],
];
const keyFor=(name,pin)=>'h1:'+createHmac('sha256',properties.FABELLA_PIN_PEPPER).update(name+':'+pin).digest('base64url');
function fixture(source,worker){
 const records={},reads=[],writes=[],unexpected=[],cache=new Map(),props={...properties};
 let locked=false,flushes=0,clock=Date.now(),cacheFault=false; const lookups=[];
 const sheets={};
 const ss={getSheetByName:n=>{lookups.push(n);return sheets[n]||null},getUrl:()=>origin+'/synthetic-sheet',insertSheet(){throw Error('unexpected schema creation')}};
 const makeSheet=(n,cols)=>{
  const rows=records[n]=[cols.slice()];
  const s={getLastRow:()=>rows.length,getLastColumn:()=>cols.length,getMaxRows:()=>rows.length+10000,insertRowsAfter(){throw Error('unexpected expansion')},
    getRange(r,c,h=1,w=1){assert(r>0&&c>0&&h>0&&w>0);return {
     getValues(){reads.push({tab:n,r,c,h,w,cells:h*w});return Array.from({length:h},(_,i)=>Array.from({length:w},(_,j)=>rows[r+i-1]?.[c+j-1]??''));},
     setValues(v){assert.equal(v.length,h);for(let i=0;i<h;i++){assert.equal(v[i].length,w);while(rows.length<r+i)rows.push([]);for(let j=0;j<w;j++)rows[r+i-1][c+j-1]=v[i][j];}writes.push({tab:n,r,c,h,w});return this;},
     setValue(v){return this.setValues([[v]])},setNumberFormat(){return this},setFontWeight(){return this}
    }},setFrozenRows(){}};
  sheets[n]=s;return rows;
 };
 const context=vm.createContext({
  console:{error:x=>unexpected.push(String(x)),log(){}},Logger:{log(){}},
  Utilities:{getUuid:randomUUID,computeHmacSha256Signature:(p,k)=>Array.from(createHmac('sha256',k).update(p).digest()),base64EncodeWebSafe:b=>Buffer.from(b).toString('base64url'),formatDate:(d,z,f)=>f==='yyyy-MM-dd'?day:'10:00'},
  PropertiesService:{getScriptProperties:()=>({getProperty:k=>props[k]??null,setProperty:(k,v)=>{props[k]=v}})},
  CacheService:{getScriptCache:()=>({get:k=>{if(cacheFault&&k.startsWith('v45:dashboard-layout:'))throw Error('synthetic cache fault');let v=cache.get(k);if(v&&v.until<=clock){cache.delete(k);return null;}return v?.value??null;},put:(k,value,ttl)=>{if(cacheFault&&k.startsWith('v45:dashboard-layout:'))throw Error('synthetic cache fault');cache.set(k,{value,ttl,until:clock+ttl*1000});},remove:k=>cache.delete(k)})},
  LockService:{getScriptLock:()=>({tryLock(){if(locked)return false;locked=true;return true;},waitLock(){if(locked)throw Error('locked');locked=true},releaseLock(){assert(locked);locked=false;}})},
  SpreadsheetApp:{openById:id=>{assert.equal(id,'SYNTHETIC_ONLY');return ss},flush:()=>{flushes++}},
  ContentService:{MimeType:{JSON:'application/json'},createTextOutput:raw=>({raw,setMimeType(){return this}})}
 });
 vm.runInContext(fs.readFileSync(source,'utf8'),context);
 for(const [n,cols] of Object.entries(context.KOLOM))makeSheet(n,Array.from(cols));
 const append=(n,o)=>records[n].push(records[n][0].map(k=>String(o[k]??'')));
 const record=(n,key,value)=>{const idx=records[n][0].indexOf(key);const row=records[n].find((r,i)=>i>0&&r[idx]===value);return row?Object.fromEntries(records[n][0].map((k,j)=>[k,row[j]??''])):null};
 const edit=(n,key,value,changes)=>{const idx=records[n][0].indexOf(key),r=records[n].find((r,i)=>i>0&&r[idx]===value);assert(r);for(const [k,v] of Object.entries(changes))r[records[n][0].indexOf(k)]=v;};
 const catalog=context.aiExportCatalog_(),q=catalog.KSR_OMZET;
 append('PERTANYAAN',{...q,Urutan:10,Wajib:'Ya',Aktif:'Ya'});
 append('PERTANYAAN',{ID:'QA_PRIVATE',Divisi:'Kasir',Urutan:20,Pertanyaan:'Internal dummy note',Tipe:'teks',Wajib:'Tidak',Aktif:'Ya'});
 for(const [name,role,division,scope,branch] of roles)append('STAF',{Nama:name,PIN:keyFor(name,pin),Jabatan:'QA',Divisi:division,Akses:role,Lingkup:scope,HomeBase:branch,WajibHarian:'Ya',Aktif:'Ya'});
 for(let i=0;i<30;i++){let name='QA Fixture '+i;append('STAF',{Nama:name,PIN:keyFor(name,pin),Jabatan:'QA',Divisi:i%3===0?'Dokter':'Kasir',Akses:'Staf',HomeBase:i%2?'Gunung Putri':'Cimanggis',Aktif:'Ya',WajibHarian:'Ya'});}
 Object.entries({Cabang:'Cimanggis | Gunung Putri',Shift:'Pagi | Siang | Full',Divisi:'Kasir | Dokter | Manager Klinik | Supervisor Cabang | Koordinator & Kepala Tim | Leader','Budget Cimanggis':'1000000','Budget Gunung Putri':'2000000'}).forEach(([Kunci,Nilai])=>append('SETELAN',{Kunci,Nilai}));
 const report=(id,name,branch,division,date,value)=>append('LAPORAN',{ID:id,Tanggal:date,Jam:'10:00',Nama:name,Divisi:division,Cabang:branch,Shift:'Pagi',Status:'Baru',Revisi:'0',Susulan:'Tidak',PesanRahasia:'QA_PRIVATE_SECRET',Data:JSON.stringify([{i:'KSR_OMZET',q:q.Pertanyaan,d:'Kasir',n:value,v:value},{i:'QA_PRIVATE',d:'Kasir',v:'QA_PRIVATE_NOTE'},{i:'QA_ENTRI',d:'Dokter',jenis:'entri',n:1,v:[{kode:'P-001',status:'QA_PRIVATE_ENTRY'}]}])});
 for(let d=89;d>=0;d--)for(let i=0;i<30;i++)report('QA-'+d+'-'+i,'QA Fixture '+i,i%2?'Gunung Putri':'Cimanggis',i%3===0?'Dokter':'Kasir',dateBack(d),1000+i);
 report('QA-A','QA Staff A','Cimanggis','Kasir',day,100);
 report('QA-B','QA Staff B','Gunung Putri','Kasir',day,200);
 append('KEHADIRAN',{Tanggal:day,Nama:'QA Staff B',Status:'Izin',Oleh:'QA Director'});
 for(let i=0;i<10000;i++)append('LOG',{Waktu:day+' 10:00',Oleh:'QA',Aksi:'Laporan',Rincian:'synthetic only'});
 context.DB.kini=()=>({tgl:day,jam:'10:00'});
 const redirects=new Map();
 let upstreamCalls=0,networkCalls=0;
 async function fetcher(url,opts){
  networkCalls++;
  if(url===env.APPS_SCRIPT_URL){
   upstreamCalls++;assert.equal(opts.method,'POST');
   // Apps Script execution globals reset per request; synthetic data and cache persist.
   context.DB._ss=null;context.DB._kepala={};
   const out=context.doPost({postData:{contents:opts.body}});
   const target='https://script.googleusercontent.com/macros/echo?key='+randomUUID();redirects.set(target,out.raw);
   return new Response(null,{status:302,headers:{Location:target}});
  }
  assert.equal(opts.method,'GET');assert(redirects.has(url),'unexpected or external network URL');let raw=redirects.get(url);redirects.delete(url);
  return new Response(raw,{headers:{'Content-Type':'application/json'}});
 }
 async function call(aksi,token='',data={}){
  const response=await worker(new Request(origin+'/api',{method:'POST',headers:{Origin:origin,'X-Fabella-Request':'1','Content-Type':'application/json'},body:JSON.stringify({aksi,token,data})}),env,fetcher);
  assert.equal(response.headers.get('Cache-Control'),'no-store');
  return response.json();
 }
 async function login(name,p=pin){const r=await call('masuk','',{nama:name,pin:p});assert.equal(r.ok,true,r.pesan);return r.data.token;}
 return {call,login,records,reads,writes,record,edit,append,lookups,cache,advance:ms=>clock+=ms,setCacheFault:v=>cacheFault=v,withLock:f=>{assert(!locked);locked=true;try{return f()}finally{locked=false}},unexpected,context,metrics:()=>({upstreamCalls,networkCalls,flushes})};
}
let n=0;const pass=name=>{n++;console.log('PASS '+name)};
const file=new URL('../apps-script/Kode.gs',import.meta.url);
const qa=fixture(file,handle),tokens={};
for(const [name,role] of roles){tokens[name]=await qa.login(name);assert.equal((await qa.call('form',tokens[name])).data.profil.akses,role);}
assert.equal(qa.writes.length,0);pass('nine synthetic accounts authenticate with migrated PIN hashes; no staff table writes');
const check=(r,m)=>{assert.equal(r.ok,true,r.pesan||m);return r.data};
const dash=(name,d={})=>qa.call('dasbor',tokens[name],d);
const staffA=check(await qa.call('form',tokens['QA Staff A'])),staffB=check(await qa.call('form',tokens['QA Staff B']));
assert(staffA.riwayat.every(x=>x.Nama==='QA Staff A'));assert(staffB.riwayat.every(x=>x.Nama==='QA Staff B'));assert(staffA.riwayat[0].jawab.find(x=>x.i==='QA_ENTRI').v[0].status==='QA_PRIVATE_ENTRY');pass('staff form/history isolation and authorized own entries');
for(const name of ['QA Staff A','QA Staff B','QA Leader','QA Admin','QA New Staff'])assert.equal((await dash(name)).ok,false);
for(const name of ['QA Director','QA Manager','QA Supervisor','QA Coordinator'])assert.equal((await dash(name)).ok,true);
pass('dashboard role matrix for seven access roles');
const director=check(await dash('QA Director')),manager=check(await dash('QA Manager')),supervisor=check(await dash('QA Supervisor')),coord=check(await dash('QA Coordinator'));
assert(supervisor.laporan.every(x=>x.Cabang==='Cimanggis'||x.Nama==='QA Supervisor'));assert(coord.laporan.every(x=>x.Divisi.includes('Kasir')||x.Nama==='QA Coordinator'));assert.equal(manager.laporan.length,director.laporan.length);
assert(manager.laporan.every(x=>x.PesanRahasia===''));assert(director.laporan.some(x=>x.PesanRahasia==='QA_PRIVATE_SECRET'));
assert(director.laporan.every(x=>x.jawab.filter(j=>j.jenis==='entri').every(j=>j.v===null)));assert(director.staf.every(x=>!('PIN' in x)));pass('branch/division access, secret message and patient-entry privacy; PIN never returned');
for(const name of ['QA Staff A','QA Manager','QA Supervisor','QA Coordinator','QA Leader','QA Admin'])assert.equal((await qa.call('customLayoutGet',tokens[name])).ok,false);
for(const name of ['QA Manager','QA Supervisor','QA Staff A','QA Leader','QA Coordinator'])assert.equal((await qa.call('aiExport',tokens[name],{dari:day,sampai:day,cabang:'',divisi:''})).ok,false);
pass('customization and AI export role authorization');
const exportFilter={dari:day,sampai:day,cabang:'',divisi:''};
for(const name of ['QA Director','QA Admin']){
 const r=check(await qa.call('aiExport',tokens[name],exportFilter)),s=JSON.stringify(r);
 assert(!/QA_PRIVATE|QA Staff|QA Fixture|h1:|QA_ENTRI/.test(s));assert(r.jumlah_laporan_masuk>0);
}
pass('AI export uses safe sanitized aggregates, no notes or synthetic patient fields');
const before=qa.records.LAPORAN.length;
const form={tanggal:day,cabang:'Cimanggis',shift:'Pagi',divisi:['Kasir'],jawab:{KSR_OMZET:1000,QA_PRIVATE:'QA revision note'},rahasia:''};
assert.equal((await qa.call('kirim',tokens['QA New Staff'],{...form,divisi:['Dokter']})).ok,false);
const sent=check(await qa.call('kirim',tokens['QA New Staff'],form));assert.equal(qa.records.LAPORAN.length,before+1);
const rev=check(await qa.call('kirim',tokens['QA New Staff'],{...form,id:sent.id,jawab:{KSR_OMZET:1250}}));assert.equal(rev.id,sent.id);assert.equal(rev.revisi,1);assert.equal(qa.records.LAPORAN.length,before+1);
assert.equal(qa.record('LAPORAN','ID',sent.id).Revisi,'1');pass('submit, revise and validate division; same ID and no duplicate report row');
assert.equal((await qa.call('cek',tokens['QA Staff A'],{id:sent.id,status:'Dicek'})).ok,false);
check(await qa.call('cek',tokens['QA Director'],{id:sent.id,status:'Dicek',catatan:''}));assert.equal(qa.record('LAPORAN','ID',sent.id).Status,'Dicek');
assert.equal((await qa.call('kirim',tokens['QA New Staff'],{...form,id:sent.id})).ok,false);
pass('director review locks the record; staff cannot review or overwrite reviewed report');
assert.equal((await qa.call('hadir',tokens['QA Supervisor'],{nama:'QA Staff B',tanggal:day,status:'Cuti'})).ok,false);
check(await qa.call('hadir',tokens['QA Supervisor'],{nama:'QA Staff A',tanggal:day,status:'Cuti'}));assert.equal(qa.record('KEHADIRAN','Nama','QA Staff A').Status,'Cuti');pass('attendance update permitted only inside supervisor branch');
const config=check(await qa.call('customLayoutGet',tokens['QA Director']));
const changed=check(await qa.call('customLayoutSave',tokens['QA Director'],{expected:config.revision,config:{dashboard:['KSR_OMZET'],exportFields:['KSR_OMZET'],prompt:'kpi'}}));
assert.deepEqual(check(await dash('QA Director')).dashboardFields,['KSR_OMZET']);
assert.equal((await qa.call('customLayoutSave',tokens['QA Director'],{expected:config.revision,config:{dashboard:null,exportFields:null,prompt:'lengkap'}})).ok,false);
assert.equal(check(await qa.call('aiExport',tokens['QA Admin'],exportFilter)).format_prompt,'kpi');
check(await qa.call('customLayoutRollback',tokens['QA Director'],{expected:changed.revision,event:changed.revision}));assert.equal(check(await dash('QA Director')).dashboardFields,null);pass('save, conflict detection, export config and rollback with authoritative LOG data');
qa.edit('STAF','Nama','QA Staff B',{Aktif:'Tidak'});
assert.equal((await qa.call('form',tokens['QA Staff B'])).kode,'LOGIN');pass('disabled account denied on next request even with existing token');
check(await qa.call('keluar',tokens['QA Staff A']));assert.equal((await qa.call('form',tokens['QA Staff A'])).kode,'LOGIN');pass('logout revokes token');
assert.equal(qa.unexpected.length,0,qa.unexpected.join('\n'));pass('no unexpected server exceptions');
// Targeted V4.5 backend regression: private synthetic data and a controllable cache clock.
const lc='v45:dashboard-layout:SYNTHETIC_ONLY';
qa.cache.delete(lc);qa.reads.length=0;
const cold=check(await dash('QA Director'));
const coldLog=qa.reads.filter(r=>r.tab==='LOG').reduce((a,b)=>a+b.cells,0);
assert(coldLog>=10000);assert.equal(qa.cache.get(lc).ttl,15);
assert.deepEqual(JSON.parse(qa.cache.get(lc).value),{v:1,fields:null});
qa.reads.length=0;const warm=check(await dash('QA Director'));
assert.deepEqual(warm,cold);assert(!qa.reads.some(r=>r.tab==='LOG'));assert(qa.reads.some(r=>r.tab==='STAF'&&r.r===2));
console.log('LAYOUT_CACHE '+JSON.stringify({coldLogCells:coldLog,warmLogCells:0,ttlSeconds:15}));
pass('warm layout cache eliminates LOG reads, stores only display IDs, rechecks authorization');
qa.edit('LAPORAN','ID','QA-A',{Status:'Dicek'});
assert.equal(check(await dash('QA Director')).laporan.find(r=>r.ID==='QA-A').Status,'Dicek');
pass('warm display cache does not cache report data');
const external={id:'manual-layout-fixture',before:{dashboard:null,exportFields:null,prompt:'lengkap'},after:{dashboard:['KSR_OMZET'],exportFields:['KSR_OMZET'],prompt:'kpi'}};
qa.append('LOG',{Waktu:day+' 10:00',Oleh:'QA',Aksi:'V44_LAYOUT',Rincian:JSON.stringify(external)});
assert.equal(check(await dash('QA Director')).dashboardFields,null);
assert.equal(check(await qa.call('aiExport',tokens['QA Admin'],exportFilter)).format_prompt,'kpi');
assert.equal((await qa.call('customLayoutSave',tokens['QA Director'],{expected:config.revision,config:external.before})).kode,'CONFLICT');
qa.advance(15001);assert.deepEqual(check(await dash('QA Director')).dashboardFields,['KSR_OMZET']);
pass('layout metadata expires at 15s; exports and conflict checks never use stale cache');
const newLayout=check(await qa.call('customLayoutSave',tokens['QA Director'],{expected:external.id,config:external.before}));
assert(!qa.cache.has(lc));assert.equal(check(await dash('QA Director')).dashboardFields,null);
check(await qa.call('customLayoutRollback',tokens['QA Director'],{expected:newLayout.revision,event:newLayout.revision}));
assert(!qa.cache.has(lc));assert.deepEqual(check(await dash('QA Director')).dashboardFields,['KSR_OMZET']);
pass('save and rollback invalidate warm dashboard layout immediately');
qa.cache.set(lc,{value:'broken-json',until:Date.now()+60000});assert.deepEqual(check(await dash('QA Director')).dashboardFields,['KSR_OMZET']);
qa.cache.delete(lc);qa.setCacheFault(true);assert.deepEqual(check(await dash('QA Director')).dashboardFields,['KSR_OMZET']);assert(!qa.cache.has(lc));qa.setCacheFault(false);
qa.withLock(()=>assert.deepEqual(JSON.parse(JSON.stringify(qa.context.dashboardLayoutFields_())),['KSR_OMZET']));assert(!qa.cache.has(lc));
pass('corrupt/unavailable cache and competing writer use authoritative uncached fallback');
// Date order/gaps and a bounded wide query must preserve exact report rows and row IDs.
const w=fixture(file,handle),db=w.context.DB;
w.append('LAPORAN',{ID:'QA-OLDER',Tanggal:dateBack(120),Nama:'QA Staff A'});
w.append('LAPORAN',{ID:'QA-LATE-BACKFILL',Tanggal:dateBack(80),Nama:'QA Staff A'});
w.append('LAPORAN',{ID:'',Tanggal:day,Nama:'QA Staff A'});
function compareRange(days,wide){const from=dateBack(days-1);db._ss=null;db._kepala={};const want=JSON.stringify(db.baca('LAPORAN').filter(r=>r.Tanggal>=from&&r.Tanggal<=day));db._ss=null;db._kepala={};w.reads.length=0;w.lookups.length=0;const got=JSON.stringify(db.bacaLaporan(from,day));assert.equal(got,want);assert.equal(w.lookups.filter(n=>n==='LAPORAN').length,1);const dates=w.reads.filter(r=>r.tab==='LAPORAN'&&r.r===2&&r.w===1);assert.equal(dates.length,wide?0:1);}
compareRange(90,true);compareRange(14,false);
for(let i=0;i<900;i++)w.append('LAPORAN',{ID:'QA-ARCHIVE-'+i,Tanggal:dateBack(150),Nama:'QA Staff A'});
compareRange(90,false);pass('wide query, backfilled rows, blank IDs and large-sheet fallback match exact report range; one sheet lookup');
const baseWorker=process.env.BASELINE_WORKER,baseSource=process.env.BASELINE_GS;
if(baseWorker&&baseSource){
 const oldModule=await import(pathToFileURL(baseWorker).href),v44=fixture(baseSource,oldModule.handle),v45=fixture(file,handle);
 const t44=await v44.login('QA Director'),t45=await v45.login('QA Director');
 const results=[];
 for(const days of [14,30,90]){
  const filter={dari:dateBack(days-1),sampai:day};let row={days};
  for(const [name,x,t] of [['v44',v44,t44],['v45',v45,t45]]){
   x.reads.length=0;x.writes.length=0;
   const start=performance.now(),res=check(await x.call('dasbor',t,filter));row[name]={rows:res.laporan.length,ms:Number((performance.now()-start).toFixed(2)),readCalls:x.reads.length,cells:x.reads.reduce((a,b)=>a+b.cells,0),staffDataReads:x.reads.filter(r=>r.tab==='STAF'&&r.r===2).length};
   if(name==='v44')row.expected=JSON.stringify(res);else assert.equal(JSON.stringify(res),row.expected,'dashboard contents changed');
   assert.equal(x.writes.length,0);
  }
  delete row.expected;assert.equal(row.v44.staffDataReads,2);assert.equal(row.v45.staffDataReads,1);assert(row.v45.cells<row.v44.cells);results.push(row);
 }
 console.log('BENCHMARK '+JSON.stringify(results));pass('14/30/90 day baseline/candidate outputs identical; fewer spreadsheet cells & staff reads; zero write side effects');
 for(const concurrent of [1,5,10]){
  const users=Array.from({length:concurrent},(_,i)=>i%2?'QA Supervisor':'QA Manager');const start=performance.now();
  const res=await Promise.all(users.map(async name=>{const token=await v45.login(name);return {name,r:check(await v45.call('dasbor',token,{dari:dateBack(89),sampai:day}))};}));
  assert(res.every(x=>x.name==='QA Manager'||x.r.laporan.every(r=>r.Cabang==='Cimanggis'||r.Nama==='QA Supervisor')));
  console.log('CONCURRENT '+JSON.stringify({requests:concurrent,ms:Number((performance.now()-start).toFixed(2)),completed:res.length,scope:'in-process simulation'}));
 }
 pass('1/5/10 simultaneous client requests complete with branch isolation (simulated, not hosted concurrency)');
}
console.log('TOTAL '+n+' PASS (actual Worker and Apps Script source; synthetic in-memory Sheets/cache/locks; no live network)');
