import assert from 'node:assert/strict';
import fs from 'node:fs';
import vm from 'node:vm';
import {createHash} from 'node:crypto';
import {handle} from './worker.mjs';
let enabled=true, stagingSheet='SYNTHETIC_SHEET', productionSheet=null, roles={}, reports=[], reads=0;
const ctx=vm.createContext({PropertiesService:{getScriptProperties:()=>({getProperty:k=>k==='FABELLA_AI_EXPORT_ENABLED'&&enabled?'true':k==='FABELLA_SHEET_ID'?'SYNTHETIC_SHEET':k==='FABELLA_AI_EXPORT_STAGING_SHEET_ID'?stagingSheet:k==='FABELLA_AI_EXPORT_PRODUCTION_SHEET_ID'?productionSheet:null})},console});
vm.runInContext(fs.readFileSync(new URL('../apps-script/Kode.gs',import.meta.url),'utf8'),ctx);
const catalog=ctx.aiExportCatalog_();
const answer=(id,v)=>({i:id,q:catalog[id].Pertanyaan,d:catalog[id].Divisi,v,n:999999});
const row=(id,div,branch,answers,more={})=>({ID:id,Tanggal:'2026-12-26',Nama:'PRIVATE_STAFF',Divisi:div,Cabang:branch,Status:'Baru',PesanRahasia:'PRIVATE_DIRECTOR',CatatanAtasan:'PRIVATE_NOTE',Data:JSON.stringify(answers),...more});
const fake='PRIVATE_PATIENT 081234567890 123456 secret@example.test h1:PRIVATE_HASH';
reports=[
 row('m1','Manager Klinik','Cimanggis',[answer('V4_MGR_REV_CG',100),answer('V4_MGR_REV_GP',200),{i:'V4_MGR_TODO',q:fake,d:'Manager Klinik',v:fake}]),
 row('m2','Manager Klinik','Cimanggis',[answer('V4_MGR_REV_CG',100),answer('V4_MGR_REV_GP',250)]),
 row('k1','Kasir','Gunung Putri',[answer('KSR_OMZET',50),answer('V4_KSR_TOTAL',0),{...answer('KSR_TRX',fake)}, {i:'CUSTOM',q:fake,d:'Kasir',v:fake}, {...answer('KSR_VOID',2),q:fake}]),
 row('k2','Kasir','Gunung Putri',[answer('KSR_OMZET',75),answer('V4_KSR_TOTAL',3),answer('V4_KSR_TOTAL',99)]),
 row('cs','Customer Service, Kasir','Cimanggis',[answer('V3_CS_CG',2),answer('V3_CS_GP',3),answer('KSR_OMZET',15)]),
 row('doc','Dokter','Cimanggis',[answer('V3_DOK_ENTRI',[{kode:'P-001',nama:fake,anamnesis:fake}])]),
 row('old','Kasir','Cimanggis',[answer('KSR_OMZET',999)],{Tanggal:'2026-12-25'}),
 row('bad','Kasir','Unknown PRIVATE_BRANCH',[answer('KSR_OMZET',999)]),
 row('k1','Kasir','Gunung Putri',[answer('KSR_OMZET',999)],{Revisi:'-1'}),
 row('bad2','Kasir','Gunung Putri',[],{Data:'not JSON '+fake})
];
ctx.DB.kini=()=>({tgl:'2026-12-26',jam:'23:00'});
ctx.DB.bacaLaporan=()=>{reads++;return reports};
ctx.DB.sesi=t=>roles[t]?{nama:t,pin:'dummy'}:null;
ctx.DB.baca=n=>n==='STAF'?Object.entries(roles).map(([Nama,Akses])=>({Nama,Akses,Aktif:'Ya',PIN:'dummy'})):n==='SETELAN'?[{Kunci:'Cabang',Nilai:'Cimanggis | Gunung Putri | PRIVATE_BRANCH'},{Kunci:'Divisi',Nilai:'Manager Klinik | Kasir | Customer Service | Dokter | PRIVATE_DIVISION'}]:[];
ctx.DB._tab=n=>{assert.equal(n,'LOG');return {getLastRow:()=>1};};
ctx.DB.galat=e=>{throw e};
for(const r of ['Direktur','Admin','Manager','Supervisor','Koordinator','Leader','Staf','admin'])roles[r]=r;
const filter={dari:'2026-12-26',sampai:'2026-12-26',cabang:'',divisi:''};
const call=(action,role,data=filter)=>JSON.parse(ctx.api(action,role,data));
let count=0;function pass(n){count++;console.log('PASS '+n);}
for(const role of ['Manager','Supervisor','Koordinator','Leader','Staf','admin','']) {
 assert.equal(call('aiExport',role).ok,false);assert.equal(call('aiExportOptions',role,{}).ok,false);
}
assert.equal(reads,0);pass('RBAC restricted to authenticated exact Admin/Direktur');
enabled=false;assert.equal(call('aiExport','Direktur').kode,'DISABLED');assert.equal(reads,0);enabled=true;stagingSheet='OTHER_SHEET';assert.equal(call('aiExport','Direktur').kode,'DISABLED');stagingSheet='SYNTHETIC_SHEET';pass('disabled by default and mismatched staging database denied');
productionSheet='SYNTHETIC_SHEET';assert.equal(call('aiExport','Admin').kode,'DISABLED');stagingSheet=null;productionSheet='OTHER_SHEET';assert.equal(call('aiExport','Admin').kode,'DISABLED');productionSheet='SYNTHETIC_SHEET';assert.equal(call('aiExport','Admin').ok,true);productionSheet=null;stagingSheet='SYNTHETIC_SHEET';pass('production binding explicitly matched and mixed mode denied');
const o=call('aiExportOptions','Direktur',{});assert.equal(o.ok,true);assert(!JSON.stringify(o).includes('PRIVATE'));pass('safe filter options');
const result=call('aiExport','Direktur');assert.equal(result.ok,true);assert.equal(call('aiExport','Admin').ok,true);const a=result.data;
assert.equal(a.jumlah_laporan_masuk,7);
const get=(branch,div,id,r=a)=>r.grup.find(g=>g.cabang===branch&&g.divisi===div)?.metrics.find(m=>m.id===id);
assert.equal(get('Cimanggis','Manager Klinik','V4_MGR_REV_CG').nilai,100);
assert.equal(get('Gunung Putri','Manager Klinik','V4_MGR_REV_GP').nilai,null);
assert.equal(get('Gunung Putri','Manager Klinik','V4_MGR_REV_GP').konflik,true);
assert.equal(get('Gunung Putri','Kasir','KSR_OMZET').nilai,125);
assert.equal(get('Gunung Putri','Kasir','V4_KSR_TOTAL').nilai,3);
assert.equal(get('Gunung Putri','Kasir','V4_KSR_TOTAL').jumlah_jawaban,2);pass('revenue sources separate, duplicates handled, zero preserved and conflict marked');
assert.equal(get('Cimanggis','Dokter','V3_DOK_ENTRI').nilai,1);
for(const s of ['PRIVATE','081234567890','123456','secret@example.test','P-001','999999','PesanRahasia','CatatanAtasan','CUSTOM','KSR_TRX','KSR_VOID'])assert(!JSON.stringify(a).includes(s),s);
pass('PII, PIN/hash, notes, custom fields, changed labels, malicious numeric strings and raw clinical rows excluded');
const gp=call('aiExport','Direktur',{...filter,cabang:'Gunung Putri'}).data;
assert(gp.grup.every(g=>g.cabang==='Gunung Putri'));assert.equal(get('Gunung Putri','Customer Service','V3_CS_GP',gp).nilai,3);pass('branch-specific Manager/CS metric destination; no branch mixing');
const cs=call('aiExport','Direktur',{...filter,divisi:'Customer Service'}).data;
assert(cs.grup.every(g=>g.divisi==='Customer Service'));assert(!JSON.stringify(cs).includes('KSR_OMZET'));pass('multi-division filtering does not leak unrelated answers');
for(const f of [{dari:'2026-02-30'},{sampai:'2026-12-27'},{dari:'2026-01-01'},{cabang:'PRIVATE_BRANCH'},{divisi:'PRIVATE_DIVISION'},{cabang:['Cimanggis']},{dari:null}])assert.equal(call('aiExport','Admin',{...filter,...f}).kode,'FILTER');pass('invalid dates/filters rejected');
const empty=call('aiExport','Direktur',{...filter,dari:'2026-12-24',sampai:'2026-12-24'}).data;assert.equal(empty.jumlah_laporan_masuk,0);assert.deepEqual(empty.grup,[]);pass('empty exports valid');
const r=await handle(new Request('https://staging.example/'),{});const html=await r.text(),script=html.split('<script>')[1].split('</script>')[0];
assert(r.headers.get('Content-Security-Policy').includes('sha256-'+createHash('sha256').update(script).digest('base64')));
assert(html.includes('Copy for Claude'));assert(html.includes('Unduh TXT'));assert(html.includes('Unduh JSON'));new vm.Script(script);pass('frontend JS parses, CSP matches exact script, export controls present');
const req=new Request('https://staging.example/api',{method:'POST',headers:{Origin:'https://staging.example','X-Fabella-Request':'1','Content-Type':'application/json'},body:JSON.stringify({aksi:'aiExport',token:'',data:filter})});
assert.equal((await handle(req,{})).status,401);pass('gateway rejects unauthenticated export');
console.log(count+' PASS (synthetic data, no live writes)');
