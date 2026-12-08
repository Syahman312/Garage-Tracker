// Checks Google sign-in and the Members tab in Code.gs with fake Google services. Run: node apps-script/auth.test.js
const vm=require('vm'),fs=require('fs'),assert=require('assert');
let src=fs.readFileSync(require('path').join(__dirname,'Code.gs'),'utf8').replace("const TOKEN = 'CHANGE_ME';","const TOKEN = 'secret-word-123456';");
const props={GOOGLE_CLIENT_ID:'cid'},cache={},tabs={},logs=[];
const now=Math.floor(Date.now()/1000);
const IDS={a:{aud:'cid',iss:'https://accounts.google.com',email:'Owner@Mail.com',email_verified:'true',name:'Ow',exp:now+3000},
b:{aud:'cid',iss:'accounts.google.com',email:'pal@mail.com',email_verified:'true',exp:now+3000},
x:{aud:'other',iss:'accounts.google.com',email:'pal@mail.com',email_verified:'true',exp:now+3000},
old:{aud:'cid',iss:'accounts.google.com',email:'pal@mail.com',email_verified:'true',exp:now-5}};
let fetches=0;
function tab(){const g=[];return{g,appendRow:r=>g.push(r.slice()),getLastRow:()=>g.length,deleteRow:n=>g.splice(n-1,1),getRange:(r,c,nr,nc)=>({getValues:()=>g.slice(r-1,r-1+nr).map(x=>x.slice(c-1,c-1+nc))})}}
const ctx={PropertiesService:{getScriptProperties:()=>({getProperty:k=>props[k]||null,setProperty:(k,v)=>props[k]=v,deleteProperty:k=>delete props[k]})},
CacheService:{getScriptCache:()=>({get:k=>cache[k]||null,put:(k,v)=>cache[k]=v})},
SpreadsheetApp:{getActiveSpreadsheet:()=>({getSheetByName:n=>n==='Log'?null:tabs[n]||null,insertSheet:n=>(n==='Log'?(logs.t=tab()):(tabs[n]=tab())),getNumSheets:()=>1})},
UrlFetchApp:{fetch:u=>{fetches++;const p=IDS[decodeURIComponent(u.split('id_token=')[1])];return{getResponseCode:()=>p?200:400,getContentText:()=>JSON.stringify(p||{error:'bad'})}}},
Utilities:{getUuid:()=>Math.random().toString(36).slice(2),base64Encode:x=>String(x),computeDigest:(a,t)=>t,DigestAlgorithm:{}},
ContentService:{createTextOutput:t=>({setMimeType(){return JSON.parse(t)}}),MimeType:{JSON:1}},
LockService:{getScriptLock:()=>({tryLock:()=>true,releaseLock(){}})},Logger:{log(){}},console};
vm.createContext(ctx);vm.runInContext(src,ctx);
const call=b=>ctx.doPost({postData:{contents:JSON.stringify(b)}});
// secret word works before Google sign-in, and replies carry the client ID
let r=call({token:'secret-word-123456',action:'members'});assert.equal(r.me.auth,'token');assert.equal(r.cid,'cid');
assert.equal(call({token:'nope'}).error,'Wrong token');
// first Google sign-in without the secret word is refused; with it -> Owner, secret word off
assert.match(call({idToken:'a',action:'members'}).error,/secret word/);
r=call({idToken:'a',token:'secret-word-123456',action:'members'});assert.equal(r.me.role,'owner');assert.equal(r.me.email,'owner@mail.com');assert.equal(props.AUTH,'google');
assert.deepEqual(r.members.map(m=>[m.email,m.role]),[['owner@mail.com','owner']]);
assert.equal(call({token:'secret-word-123456',action:'members'}).error,'Sign in with Google');
// cached: second call does not ask Google again
const f0=fetches;call({idToken:'a',action:'members'});assert.equal(fetches,f0);
// non-member, wrong app, expired token
assert.match(call({idToken:'b',action:'members'}).error,/Not a member/);
assert.match(call({idToken:'x',action:'members'}).error,/invalid/);
assert.match(call({idToken:'old',action:'members'}).error,/invalid/);
// owner adds pal -> pal gets in as member, cannot change the list
r=call({idToken:'a',action:'members',add:' Pal@Mail.com '});assert.equal(r.members.length,2);
r=call({idToken:'b',action:'members'});assert.equal(r.me.role,'member');
assert.match(call({idToken:'b',action:'members',add:'z@mail.com'}).error,/Only the owner/);
assert.match(call({idToken:'a',action:'members',add:'bad'}).error,/does not look right/);
assert.match(call({idToken:'a',action:'members',del:'owner@mail.com'}).error,/yourself/);
r=call({idToken:'a',action:'members',del:'pal@mail.com'});assert.equal(r.members.length,1);
assert.match(call({idToken:'b',action:'members'}).error,/Not a member/);
// long sign-in: a Google sign-in returns a session; it works without Google and survives the 1-hour token
r=call({idToken:'a',action:'members'});const ses=r.me.session;assert.ok(ses&&ses.length>10);
r=call({session:ses,action:'members'});assert.equal(r.me.email,'owner@mail.com');assert.equal(r.me.session,undefined);assert.equal(r.me.key,undefined);
IDS.a.exp=now-10;assert.equal(call({session:ses,action:'members'}).me.role,'owner');
assert.match(call({session:'made-up',action:'members'}).error,/Sign in again/);
// expired session -> refused and removed; nearly half-used session -> renewed
const k=Object.keys(props).find(x=>x.startsWith('S_')&&JSON.parse(props[x]).e==='owner@mail.com'&&x.includes(ses));
props[k]=JSON.stringify({e:'owner@mail.com',x:Date.now()+864e5});call({session:ses,action:'members'});assert.ok(JSON.parse(props[k]).x>Date.now()+100*864e5);
props[k]=JSON.stringify({e:'owner@mail.com',x:Date.now()-1});assert.match(call({session:ses,action:'members'}).error,/Sign in again/);assert.ok(!props[k]);
// removed member's session stops working; sign out deletes the session
IDS.a.exp=now+3000;delete cache['ga'];r=call({idToken:'a',action:'members',add:'pal@mail.com'});
const ps=call({idToken:'b',action:'members'}).me.session;assert.ok(call({session:ps,action:'members'}).members);
call({session:r.me.session,action:'members',del:'pal@mail.com'});assert.match(call({session:ps,action:'members'}).error,/Not a member/);
const s2=r.me.session;assert.equal(call({session:s2,action:'signout'}).ok,1);assert.match(call({session:s2,action:'members'}).error,/Sign in again/);
console.log('auth: all checks pass')
