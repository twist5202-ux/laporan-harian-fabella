import assert from 'node:assert/strict';
import fs from 'node:fs';
import vm from 'node:vm';
import { createHmac } from 'node:crypto';
import {handle} from './worker.mjs';
const base='https://fabella-staging.example',env={ENABLE_STAGING_HEALTH:'true',APPS_SCRIPT_URL:'https://script.google.com/macros/s/TEST_DEPLOYMENT/exec',FABELLA_GATEWAY_KEY:'a'.repeat(64)};
const cache=new Map(), calls=[];
const context={PropertiesService:{getScriptProperties:()=>({getProperty:()=>env.FABELLA_GATEWAY_KEY})},ContentService:{MimeType:{JSON:'application/json'},createTextOutput:raw=>({raw,setMimeType(){return this}})},Utilities:{computeHmacSha256Signature:(p,k)=>Array.from(createHmac('sha256',k).update(p).digest())},LockService:{getScriptLock:()=>({tryLock:()=>true,releaseLock(){}})},CacheService:{getScriptCache:()=>({get:k=>cache.get(k),put:(k,v)=>cache.set(k,v)})},api:(aksi,token,data)=>{calls.push({aksi,token,data});return JSON.stringify({ok:true,data:{aksi}})}};
vm.createContext(context);
vm.runInContext(fs.readFileSync(new URL('../apps-script/Kode.gs',import.meta.url),'utf8').split('// V4.2: authenticated server-to-server JSON bridge.')[1].replace(/^.*?\n/,''),context);
let pending, count=0;
async function fetcher(url,opts){
 count++;
 if(url===env.APPS_SCRIPT_URL){assert.equal(opts.method,'POST');let envelope=JSON.parse(opts.body);assert.equal(envelope.sig,createHmac('sha256',env.FABELLA_GATEWAY_KEY).update(envelope.payload).digest('hex'));assert(!opts.body.includes(env.FABELLA_GATEWAY_KEY));pending=context.doPost({postData:{contents:opts.body}}).raw;return new Response(null,{status:302,headers:{Location:'https://script.googleusercontent.com/macros/echo?key=mock'}});}
 assert.equal(url,'https://script.googleusercontent.com/macros/echo?key=mock');assert.equal(opts.method,'GET');assert(!opts.body);return new Response(pending,{headers:{'Content-Type':'application/json'}});
}
const req=(p,origin=base,headers={})=>new Request(base+'/api',{method:'POST',headers:{Origin:origin,'X-Fabella-Request':'1','Content-Type':'application/json',...headers},body:JSON.stringify(p)});
const p={aksi:'masuk',token:'',data:{nama:'QA only',pin:'123456'}};
function direct(payload,sig){return JSON.parse(context.doPost({postData:{contents:JSON.stringify({payload,sig})}}).raw)}
let cases=0;function pass(name){cases++;console.log('PASS '+name)}
let r=await handle(new Request(base+'/'),env,fetcher);assert.equal(r.status,200);assert((await r.text()).includes('V4.4 Web'));assert(r.headers.get('Content-Security-Policy').includes("frame-ancestors 'none'"));pass('frontend');
r=await handle(new Request(base+'/health'),env,fetcher);assert.equal(r.status,200);assert.equal((await r.json()).version,'4.4');assert.equal(calls.length,0);pass('signed health');
r=await handle(req(p),env,fetcher);assert.equal(r.status,200);assert.equal((await r.json()).data.aksi,'masuk');assert.equal(calls.length,1);assert.equal(r.headers.get('Cache-Control'),'no-store');pass('login RPC and redirect GET');
r=await handle(req({aksi:'form',token:'mock-token',data:{}}),env,fetcher);assert.equal((await r.json()).data.aksi,'form');assert.equal(calls[1].token,'mock-token');pass('authenticated RPC forwarded');
r=await handle(req(p,'https://evil.example'),env,fetcher);assert.equal(r.status,403);pass('cross-origin rejected');
r=await handle(req({...p,aksi:'pasangV4_'}),env,fetcher);assert.equal(r.status,400);pass('unknown action rejected');
r=await handle(req({aksi:'dasbor',token:'',data:{}}),env,fetcher);assert.equal(r.status,401);pass('missing token');
r=await handle(req({...p,data:{nama:'QA',pin:'bad'}}),env,fetcher);assert.equal(r.status,400);pass('invalid PIN shape');
r=await handle(req(p),{},fetcher);assert.equal(r.status,503);pass('unconfigured fails closed');
r=await handle(req(p),{...env,APPS_SCRIPT_URL:'https://evil.example/macros/s/test/exec'},fetcher);assert.equal(r.status,503);pass('upstream host validation');
let forwarded=0;r=await handle(req(p),env,async()=>{forwarded++;return new Response(null,{status:302,headers:{Location:'https://evil.example/'}})});assert.equal(r.status,502);assert.equal(forwarded,1);pass('redirect outside Google rejected');
r=await handle(req(p),env,async()=>new Response('<html>Error</html>',{headers:{'Content-Type':'text/html'}}));assert.equal(r.status,502);pass('HTML error not leaked');
r=await handle(req({...p,data:{nama:'QA',pin:'123456',x:'x'.repeat(260000)}}),env,fetcher);assert.equal(r.status,413);pass('body size guard');
const payload=JSON.stringify({ts:Date.now(),nonce:crypto.randomUUID(),aksi:'health',token:'',data:{}}),sig=createHmac('sha256',env.FABELLA_GATEWAY_KEY).update(payload).digest('hex');
assert.equal(direct(payload,'0'.repeat(64)).ok,false);pass('bad signature denied');
assert.equal(direct(payload,sig).ok,true);assert.equal(direct(payload,sig).ok,false);pass('nonce replay denied');
let expired=JSON.stringify({ts:Date.now()-300000,nonce:crypto.randomUUID(),aksi:'health',token:'',data:{}});assert.equal(direct(expired,createHmac('sha256',env.FABELLA_GATEWAY_KEY).update(expired).digest('hex')).ok,false);pass('expired signature denied');
assert.equal(calls.length,2);console.log(cases+' PASS (mock browser transport/Worker/Apps Script bridge; no hosted writes).');

