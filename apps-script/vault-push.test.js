// Checks the Vault push in Code.gs with fake Google services. Run: node apps-script/vault-push.test.js
const vm=require('vm'),fs=require('fs'),assert=require('assert');
const src=fs.readFileSync(require('path').join(__dirname,'Code.gs'),'utf8');
const H=['ID','Created','Updated','Title','Category','Owner','DocNumber','Issuer','IssueDate','ExpiryDate','RenewalLeadDays','Tags','Files','LinkedApp','LinkedID','Notes','Status','Pinned','Extra','PrevID','Encrypted'];
let grid=[H.slice(),['d1','x','x','Passport','Travel','Me','','','','2030-01-01','','','[]','','','','Active','false','{}','','false']];
const props={VAULT_SHEET_ID:'S'};
const rng=(r,c,nr,nc)=>({setNumberFormat(){return this},setValues(vals){vals.forEach((row,i)=>{while(grid.length<r+i)grid.push(H.map(()=>''));row.forEach((x,j)=>grid[r+i-1][c+j-1]=x)})},setValue(x){this.setValues([[x]])}});
const ctx={PropertiesService:{getScriptProperties:()=>({getProperty:k=>props[k]||null,setProperty:(k,v)=>props[k]=v})},
SpreadsheetApp:{openById:()=>({getSheetByName:n=>n==='Documents'?{getDataRange:()=>({getValues:()=>grid.map(r=>r.slice())}),getLastRow:()=>grid.length,getRange:(r,c,nr,nc)=>rng(r,c,nr,nc)}:null})},
DriveApp:{getFileById:id=>{if(id==='gone')throw new Error('x');return{getName:()=>'2026 Road tax.jpg',getMimeType:()=>'image/jpeg',getSize:()=>1234}}},
Utilities:{formatDate:()=> '2026-12-06'},Logger:{log(){}},console};
vm.createContext(ctx);vm.runInContext(src,ctx);
const car={id:'c1',kind:'car',name:'Saga',plate:'ABC1234',updated:1};
let doc={id:'doc-roadtax-c1',kind:'doc',dtype:'roadtax',carId:'c1',name:'Road tax',date:'2027-03-01',lead:30,ref:'R9',notes:'n',rid:'f1',updated:10};
const ic={id:'k1',kind:'doc',dtype:'ic',name:'IC',date:'2025-01-01',updated:5};
let r=ctx.vaultPush_([car,doc,ic]);assert.equal(r,'ok 2');
const row=id=>{const x=grid.find(g=>g[0]===id);return x&&Object.fromEntries(H.map((h,i)=>[h,x[i]]))};
let a=row('g-doc-roadtax-c1');assert.equal(a.Title,'Road tax ABC1234');assert.equal(a.Category,'Vehicle');assert.equal(a.LinkedApp,'garage');assert.equal(a.LinkedID,'c1');assert.equal(a.ExpiryDate,'2027-03-01');assert.equal(a.Status,'Active');assert.equal(a.RenewalLeadDays,'30');
assert.deepEqual(JSON.parse(a.Files).map(f=>[f.driveId,f.ref]),[['f1',true]]);
const b=row('g-k1');assert.equal(b.Category,'Identity');assert.equal(b.Status,'Expired');assert.equal(b.LinkedApp,'');
assert.equal(row('d1').Title,'Passport');
// unchanged -> nothing written
assert.equal(ctx.vaultPush_([car,doc,ic]),'');
// user edits Vault: owner + an extra Vault file; then Garage changes file -> keep owner + extra file, swap garage file
let gi=grid.findIndex(g=>g[0]==='g-doc-roadtax-c1');grid[gi][H.indexOf('Owner')]='Me';grid[gi][H.indexOf('Files')]=JSON.stringify([{driveId:'f1',ref:true},{driveId:'v9',name:'extra'}]);
doc={...doc,rid:'f2',date:'2027-04-01',updated:20};assert.equal(ctx.vaultPush_([car,doc,ic]),'ok 1');
a=row('g-doc-roadtax-c1');assert.equal(a.Owner,'Me');assert.deepEqual(JSON.parse(a.Files).map(f=>f.driveId),['f2','v9']);assert.equal(a.ExpiryDate,'2027-04-01');assert.equal(grid.length,4);
// delete in Garage -> archived, garage file removed
doc={...doc,deleted:1,rid:'',updated:30};ctx.vaultPush_([car,doc,ic]);a=row('g-doc-roadtax-c1');assert.equal(a.Status,'Archived');assert.deepEqual(JSON.parse(a.Files).map(f=>f.driveId),['v9']);
// deleted doc never pushed before -> no row
ctx.vaultPush_([car,doc,ic,{id:'k2',kind:'doc',dtype:'other',deleted:1,updated:3}]);assert.ok(!row('g-k2'));
// no sheet id -> off
delete props.VAULT_SHEET_ID;assert.equal(ctx.vaultPush_([car,{...ic,updated:99}]),'');
console.log('vault push: all checks pass')
