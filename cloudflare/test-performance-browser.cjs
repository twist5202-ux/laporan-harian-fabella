/* Isolated Chromium regression. All HTTP requests intercepted; no external traffic. */
const assert=require('node:assert/strict'), fs=require('node:fs'), path=require('node:path');
const {chromium}=require('playwright');
const {performance}=require('node:perf_hooks');
const origin='http://127.0.0.1:19845';
const candidate=path.resolve(__dirname,'worker.mjs');
const baseline=process.env.BASELINE_WORKER;
const parse=p=>JSON.parse(fs.readFileSync(p,'utf8').split('\n')[0].slice('const HTML = '.length,-1));
const day='2026-12-27', from='2026-12-14';
const p={nama:'QA Director',akses:'Direktur',jabatan:'QA',divisi:[],lingkup:'',homeBase:''};
const staff=Array.from({length:30},(_,i)=>({Nama:'QA '+i,Jabatan:'Kasir',Akses:'Staf',Aktif:'Ya',WajibHarian:'Ya',HomeBase:'Cimanggis',Divisi:'Kasir',HariLibur:''}));
const reports=Array.from({length:420},(_,i)=>({ID:'QA-'+i,Nama:staff[i%30].Nama,Tanggal:'2026-12-'+String(14+Math.floor(i/30)).padStart(2,'0'),Cabang:'Cimanggis',Divisi:'Kasir',Shift:'Pagi',Jam:'12:00',Status:'Baru',Susulan:'Tidak',Ringkasan:'QA',jawab:[{i:'KSR_OMZET',n:1000,v:1000,q:'Omzet',d:'Kasir'}]}));
const data=(d={},profile=p)=>({profil:profile,kini:{tgl:day,jam:'12:00'},dari:d.dari||from,sampai:d.sampai||day,laporan:reports.filter(r=>r.Tanggal>=(d.dari||from)&&r.Tanggal<=(d.sampai||day)),staf:staff,hadir:[],tl:[],pertanyaan:[{ID:'KSR_OMZET',Divisi:'Kasir',Pertanyaan:'Omzet',Aktif:'Ya',Tipe:'rupiah',Rekap:'Jumlah',Target:'',Satuan:''}],setelan:{Cabang:'Cimanggis | Gunung Putri',Divisi:'Kasir',Shift:'Pagi'},dashboardFields:null});
const sleep=ms=>new Promise(r=>setTimeout(r,ms));
let pass=0;function ok(s){pass++;console.log('PASS '+s);}
async function setup(browser,file,mobile=false){
 const context=await browser.newContext({viewport:mobile?{width:390,height:844}:{width:1280,height:800}});
 let calls=[], delay=250, profile={...p}, hold=null;
 const page=await context.newPage(), errors=[];
 page.on('pageerror',e=>errors.push(e.message));
 await context.route('**/*',async r=>{
  const u=new URL(r.request().url());
  if(u.origin!==origin)return r.abort();
  if(u.pathname==='/')return r.fulfill({contentType:'text/html',body:parse(file)});
  if(u.pathname!=='/api')return r.fulfill({status:404});
  const q=r.request().postDataJSON();calls.push(q.aksi);
  if(q.aksi==='masuk')return r.fulfill({json:{ok:true,data:{token:'synthetic-token-'+Date.now(),profil:profile}}});
  if(q.aksi==='dasbor'){
   const d=data(q.data,profile);let pause=hold?hold(q):delay;
   await sleep(pause);return r.fulfill({json:{ok:true,data:d}});
  }
  if(q.aksi==='form')return r.fulfill({json:{ok:true,data:{profil:profile,kini:{tgl:day},tanggal:day,mundur:2,cabang:['Cimanggis'],shift:['Pagi'],divisi:profile.divisi,pertanyaan:[],riwayat:[]}}});
  if(q.aksi==='aiExportOptions')return r.fulfill({json:{ok:true,data:{hari:day,cabang:['Cimanggis'],divisi:['Kasir']}}});
  return r.fulfill({json:{ok:true,data:{}}});
 });
 async function login(){await page.goto(origin);await page.locator('#nama').fill('QA');await page.locator('#pin').fill('000000');await page.locator('#fmasuk button').click();await page.locator('main h1').waitFor();}
 async function nav(tab){let button=page.locator((mobile?'.nav-mobile ':'.nav-desktop ')+`[data-tab="${tab}"]`);if(mobile&&!(await button.isVisible()))await page.locator('.nav-mobile summary').click();let t=performance.now();await button.click();await page.waitForFunction(tab=>document.querySelector('[data-tab="'+tab+'"][aria-current="page"]')&&document.querySelector('main h1')&&!document.querySelector('main [role="status"]'),tab);return performance.now()-t;}
 return {context,page,errors,calls,login,nav,setDelay:x=>delay=x,setHold:x=>hold=x,setProfile:x=>profile=x};
}
(async()=>{
 const browser=await chromium.launch({executablePath:process.env.CHROMIUM_PATH||'/usr/bin/chromium',headless:true,args:['--no-sandbox']});
 try{
  for(const f of [baseline,candidate].filter(Boolean)){
   const t=await setup(browser,f);await t.login();const n=t.calls.length,times=[];
   for(const tab of ['laporan','divisi','patuh','ringkas','laporan','ringkas'])times.push(Math.round(await t.nav(tab)));
   console.log(JSON.stringify({build:f===candidate?'V4.5':'V4.4',navigationMs:times,requests:t.calls.slice(n),meanMs:Math.round(times.reduce((a,b)=>a+b)/times.length)}));
   if(f===candidate){assert.equal(t.calls.length,n);assert.equal(t.errors.length,0);ok('six cached dashboard menus make zero requests');}
   await t.context.close();
  }
  const t=await setup(browser,candidate);await t.login();let n=t.calls.length;
  await t.page.locator('[data-a="muat"]').click();await t.page.locator('main h1').waitFor();assert.equal(t.calls.length,n+1);ok('explicit refresh bypasses cache');
  n=t.calls.length;await t.page.evaluate(()=>{dashMeta.at=Date.now()-16000;});await t.nav('laporan');assert.equal(t.calls.length,n+1);ok('cache expires at 15 seconds');
  n=t.calls.length;await t.page.evaluate(async()=>{await panggil('hadir',{status:'Masuk'});});await t.nav('ringkas');assert.deepEqual(t.calls.slice(n),['hadir','dasbor']);ok('write invalidates cached dashboard');
  n=t.calls.length;t.setHold(q=>q.data.sampai==='2026-12-25'?650:100);
  await t.page.locator('#shari').fill('2026-12-25');await t.page.waitForFunction(()=>document.querySelector('main [role="status"]'));
  // The loading shell permits navigation; force a newer date in the isolated client.
  await t.page.evaluate(()=>{S.hari='2026-12-26';muat();});
  await t.page.waitForFunction(()=>document.querySelector('#shari')?.value==='2026-12-26'&&document.querySelector('main h1'));
  await sleep(700);assert.equal(await t.page.locator('#shari').inputValue(),'2026-12-26');assert.equal(t.calls.length,n+2);ok('older filter response cannot replace newer date');
  t.setHold(null);n=t.calls.length;await t.page.evaluate(()=>{dashMeta.at=0;});await t.page.locator('.nav-desktop [data-tab="laporan"]').click();await t.page.locator('.nav-desktop [data-tab="patuh"]').click();await t.page.locator('main h1').waitFor();assert.equal(t.calls.length,n+1);assert.equal(await t.page.locator('.nav-desktop [aria-current="page"]').getAttribute('data-tab'),'patuh');ok('rapid menu clicks coalesce identical request');
  await t.nav('aiExport');assert.equal(t.calls.at(-1),'aiExportOptions');ok('AI export uses distinct authenticated API');
  await t.nav('ringkas');
  t.setProfile({...p,akses:'Manager'});await t.page.evaluate(()=>{dashMeta.at=0;});await t.page.locator('.nav-desktop [data-tab="laporan"]').click();await t.page.locator('#fmasuk').waitFor();assert.equal(await t.page.evaluate(()=>S.d===null&&perfIndexData===null&&dashMeta===null),true);ok('changed authorization clears private snapshot and forces login');
  assert.equal(t.errors.length,0);ok('no browser JS errors in desktop flow');await t.context.close();
  const m=await setup(browser,candidate,true);await m.login();n=m.calls.length;await m.nav('laporan');await m.nav('patuh');assert.equal(m.calls.length,n);assert.equal(m.errors.length,0);ok('390px mobile nav and cache');await m.context.close();
  console.log(pass+' PASS (isolated Chromium, synthetic responses, fixed 250 ms API delay; not production benchmark)');
 }finally{await browser.close();}
})().catch(e=>{console.error(e);process.exitCode=1;});
