import fs from 'node:fs';import vm from 'node:vm';import assert from 'node:assert/strict';import {performance} from 'node:perf_hooks';
const html=p=>JSON.parse(fs.readFileSync(p,'utf8').split('\n')[0].slice('const HTML = '.length,-1));
const script=p=>html(p).split('<script>')[1].split('</script>')[0];
const candidate=new URL('./worker.mjs',import.meta.url),baseline=process.env.BASELINE_WORKER;
let pass=0;const ok=s=>{pass++;console.log('PASS '+s)};
const profile={nama:'QA Director',akses:'Direktur',divisi:[],lingkup:'',homeBase:'',jabatan:'QA'},day='2026-12-27';
const staff=Array.from({length:30},(_,i)=>({Nama:'QA '+i,Aktif:'Ya',WajibHarian:'Ya',Akses:'Staf',Divisi:'Kasir',HomeBase:'Cimanggis',HariLibur:''}));
const laporan=Array.from({length:420},(_,i)=>({ID:'R'+i,Nama:staff[i%30].Nama,Tanggal:'2026-12-'+String(14+Math.floor(i/30)).padStart(2,'0'),Cabang:'Cimanggis',Divisi:'Kasir',Shift:'Pagi',Jam:'12:00',Status:'Baru',Susulan:'Tidak',Ringkasan:'QA',jawab:[{i:'KSR_OMZET',v:1000,n:1000}]}));
const fixture=(d={},p=profile)=>({profil:p,kini:{tgl:day,jam:'12:00'},dari:d.dari||'2026-12-14',sampai:d.sampai||day,laporan:laporan.filter(r=>r.Tanggal>=(d.dari||'2026-12-14')&&r.Tanggal<=(d.sampai||day)),staf:staff,hadir:[],tl:[],pertanyaan:[{ID:'KSR_OMZET',Divisi:'Kasir',Pertanyaan:'Omzet',Aktif:'Ya',Tipe:'rupiah',Rekap:'Jumlah',Target:'',Satuan:''}],setelan:{Cabang:'Cimanggis | Gunung Putri',Divisi:'Kasir',Shift:'Pagi'},dashboardFields:null});
function setup(file){
 let delay=40, controller=null, p=profile;
 const calls=[],nodes=new Map(),events={},state={writes:0,rendered:''};
 const node=id=>{if(!nodes.has(id)){let value='';nodes.set(id,{id,get innerHTML(){return value},set innerHTML(v){value=v;state.writes++;if(id==='app'||id==='main')state.rendered=v;},src:'data:image/png;base64,AA==',textContent:'',setAttribute(){},removeAttribute(){},close(){this.open=false},showModal(){this.open=true},open:false,remove(){}})}return nodes.get(id)};
 const doc={body:node('body'),getElementById:id=>['app','logo','dlg','info'].includes(id)?node(id):null,querySelector:s=>s==='#app main .w'&&node('app').innerHTML.includes('<main>')?node('main'):null,querySelectorAll:()=>[],addEventListener:(k,fn)=>events[k]=fn};
 const timer=(fn,n)=>{let t=setTimeout(fn,n);t.unref();return t;};
 const c=vm.createContext({console,document:doc,window:{DEMO:false},localStorage:{getItem:()=>null,setItem(){},removeItem(){}},setTimeout:timer,clearTimeout,scrollTo(){},fetch:async(_,opts)=>{
  const q=JSON.parse(opts.body);calls.push(q);let ms=controller?controller(q):delay;
  await new Promise(r=>setTimeout(r,ms));
  const data=q.aksi==='dasbor'?fixture(q.data,p):q.aksi==='form'?{profil:p,kini:{tgl:day},tanggal:day,mundur:2,cabang:['Cimanggis'],shift:['Pagi'],divisi:p.divisi,pertanyaan:[],riwayat:[]}:q.aksi==='aiExportOptions'?{hari:day,cabang:['Cimanggis'],divisi:['Kasir']}:q.aksi==='masuk'?{profil:p,token:'qa-token'}:{};
  return {text:async()=>JSON.stringify({ok:true,data})};
 }});
 vm.runInContext(script(file),c);
 c.S.p=profile;c.S.token='qa-token';c.S.tab='ringkas';c.S.hari=day;c.S.rentang=14;
 const navigate=tab=>{c.S.tab=tab;return c.muat('nav')};
 return {c,calls,state,events,navigate,setController:v=>controller=v,setProfile:v=>p=v};
}
for(const file of [baseline,candidate].filter(Boolean)){
 const t=setup(file);await t.c.muat();const count=t.calls.length,times=[];
 for(const menu of ['laporan','divisi','patuh','ringkas','laporan','ringkas']){const start=performance.now();await t.navigate(menu);times.push(Math.round(performance.now()-start));}
 console.log(JSON.stringify({version:file===candidate?'V4.5':'V4.4',requests:t.calls.length-count,timesMs:times,meanMs:Math.round(times.reduce((a,b)=>a+b,0)/times.length),apiDelayMs:40,fixtureRows:420}));
 if(file===candidate){assert.equal(t.calls.length,count);ok('six fresh navigation actions use zero requests');}
}
const t=setup(candidate),c=t.c;await c.muat();let n=t.calls.length;
await c.muat();assert.equal(t.calls.length,n+1);ok('manual refresh makes a new API call');
c.dashMeta.at=Date.now()-16000;n=t.calls.length;await t.navigate('laporan');assert.equal(t.calls.length,n+1);ok('TTL expiry forces server read');
n=t.calls.length;await c.panggil('hadir',{});await t.navigate('ringkas');assert.deepEqual(t.calls.slice(n).map(q=>q.aksi),['hadir','dasbor']);ok('mutation invalidates private cache');
n=t.calls.length;c.dashMeta.at=0;t.setController(q=>q.data.sampai==='2026-12-25'?100:10);
c.S.hari='2026-12-25';let old=c.muat();c.S.hari='2026-12-26';await c.muat();await old;assert.equal(c.S.d.sampai,'2026-12-26');ok('latest date wins despite reversed response order');
t.setController(()=>20);c.dashMeta.at=0;n=t.calls.length;let first=t.navigate('laporan');let second=t.navigate('patuh');await Promise.all([first,second]);assert.equal(t.calls.length,n+1);assert.equal(c.S.tab,'patuh');ok('rapid identical reads are deduplicated');
n=t.calls.length;await t.navigate('aiExport');assert.equal(t.calls[n].aksi,'aiExportOptions');ok('AI export uses dedicated endpoint');
await t.navigate('ringkas');c.dashMeta.at=0;t.setProfile({...profile,akses:'Manager'});await t.navigate('laporan');assert.equal(c.S.p,null);assert.equal(c.S.d,null);assert.equal(c.perfIndexData,null);assert.equal(c.dashMeta,null);ok('role changes clear session snapshot and require login');
const t2=setup(candidate);await t2.c.muat();t2.c.dashMeta.at=0;let pending=t2.navigate('laporan');t2.c.keluarLokal();await pending;assert.equal(t2.c.S.d,null);assert.equal(t2.c.perfIndexData,null);ok('response after logout cannot restore private data');
// Verify identical metric/attendance outputs on identical synthetic data.
if(baseline){let a=setup(baseline),b=setup(candidate);await a.c.muat();await b.c.muat();
 for(const d of ['2026-12-14','2026-12-27'])for(const s of staff){assert.equal(a.c.statusStaf(s,d),b.c.statusStaf(s,d));}
 assert.equal(JSON.stringify(a.c.tingkat(day)),JSON.stringify(b.c.tingkat(day)));assert.equal(JSON.stringify(a.c.nilaiQ('KSR_OMZET',a.c.S.d.laporan)),JSON.stringify(b.c.nilaiQ('KSR_OMZET',b.c.S.d.laporan)));ok('indexed calculations match baseline exactly');}
// Server LOG scan: fake sheet, including malformed latest event and older valid config.
const server=vm.createContext({console});vm.runInContext(fs.readFileSync(new URL('../apps-script/Kode.gs',import.meta.url),'utf8'),server);
const logs=Array.from({length:10000},()=>({Aksi:'Laporan',Rincian:'private synthetic data'}));
logs[100]={Aksi:'V44_LAYOUT',Rincian:JSON.stringify({id:'good',before:{dashboard:null},after:{dashboard:['KSR_OMZET'],exportFields:null,prompt:'lengkap'}})};
logs[9999]={Aksi:'V44_LAYOUT',Rincian:'invalid'};let rows=0,cells=0;
server.DB._kepala.LOG=['Waktu','Oleh','Aksi','Rincian'];server.DB._tab=()=>({getLastRow:()=>logs.length+1,getRange:(r,col,count,width)=>({getValues:()=>{cells+=count*width;return logs.slice(r-2,r-2+count).map(x=>[x.Aksi]);}})});
server.DB._baris=(n,i,count)=>{rows+=count;cells+=count*4;return logs.slice(i-2,i-2+count)};
assert.equal(server.layoutCurrent_().revision,'good');assert.equal(rows,2);assert.equal(cells,10008);ok('LOG reads 10,008 cells vs 40,000 full-row cells, skips malformed newest event');
console.log(pass+' PASS (VM runtime with isolated synthetic data; not browser or production benchmark)');
// Authenticated dashboard reuses the already-authorized STAF snapshot in this request only.
let staffReads=0;const u={Nama:'QA Director',Akses:'Direktur',PIN:'dummy',Aktif:'Ya',Divisi:''};server.DB.sesi=()=>({nama:u.Nama,pin:u.PIN});server.DB.baca=n=>{if(n==='STAF'){staffReads++;return [u]};return []};server.DB.bacaLaporan=()=>[];server.DB.kini=()=>({tgl:day});server.DB.tautan=()=>'';server.DB.galat=e=>{throw e};
let response=JSON.parse(server.jalankan_('dasbor','token',{}));assert.equal(response.ok,true);assert.equal(staffReads,1);assert.equal('PIN' in response.data.staf[0],false);
response=JSON.parse(server.jalankan_('dasbor','token',{}));assert.equal(response.ok,true);assert.equal(staffReads,2);ok('one STAF read per authenticated dashboard; authorization rechecked on every request');
console.log('TOTAL '+pass+' PASS');
