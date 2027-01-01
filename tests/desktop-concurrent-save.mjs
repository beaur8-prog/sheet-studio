import {_electron} from 'playwright';
import path from 'node:path';
import fs from 'node:fs/promises';
import {createRequire} from 'node:module';
import assert from 'node:assert/strict';
import ExcelJS from 'exceljs';
import {root,results,enter,settle} from './desktop-session.mjs';

const tag=process.env.SHEET_STUDIO_AUDIT_NAME||'concurrent';
const packed=process.env.SHEET_STUDIO_EXECUTABLE;
const executablePath=packed||createRequire(import.meta.url)('electron');
await fs.mkdir(path.join(root,'.package'),{recursive:true});
await fs.mkdir(results,{recursive:true});
const temp=await fs.mkdtemp(path.join(root,'.package','concurrent-qa-'));
const profile=path.join(temp,'profile'),shared=path.join(temp,'같은 이름.xlsx'),copyDir=path.join(temp,'두 번째');
await fs.mkdir(copyDir);const alternate=path.join(copyDir,'같은 이름.xlsx');
const env={...process.env,SHEET_STUDIO_DATA:profile,STUDIO_DISABLE_UPDATES:'1'};
delete env.ELECTRON_RUN_AS_NODE;
let app;
const report={checks:[],errors:[]};
const check=(name,ok)=>{console.log(ok?'PASS':'FAIL',name);report.checks.push({name,ok:!!ok});};
async function setup(p){
  p.on('pageerror',e=>report.errors.push(e.message));
  p.setDefaultTimeout(40000);
  await p.waitForSelector('.cell');
  const h=await app.browserWindow(p);
  await h.evaluate(w=>{w.webContents.setBackgroundThrottling(false);w.hide();w.setContentSize(900,610);});
  await h.dispose();await settle(p);
  return p;
}
async function read(file){
  const b=new ExcelJS.Workbook();await b.xlsx.readFile(file);
  return b.worksheets[0].getCell('A1').value;
}
const raw=p=>p.evaluate(()=>sheetStudio.getCell('A1')?.raw);
const dirty=p=>p.evaluate(()=>sheetStudio.isDirty());
async function save(p){
  await p.locator('#save').click();
  await settle(p);
  return p.locator('.toast').allTextContents();
}
try{
 app=await _electron.launch({executablePath,args:packed?[]:[root],env,timeout:120000});
 const a=await setup(await app.firstWindow({timeout:90000}));
 const state=await app.evaluate(({app,dialog},file)=>{
   const qa=globalThis.qa={file,race:true,count:0,errors:[]};
   dialog.showErrorBox=(title,message)=>qa.errors.push({title,message});
   dialog.showSaveDialog=async()=>{
     qa.count++;
     if(qa.race){
       if(!qa.first)await new Promise((resolve,reject)=>{
         const timeout=setTimeout(()=>reject(Error('second save did not reach the dialog')),35000);
         qa.first=()=>{clearTimeout(timeout);resolve();};
       });
       else{qa.race=false;qa.first();}
     }
     return {canceled:false,filePath:qa.file};
   };
   return {profile:app.getPath('userData'),version:app.getVersion()};
 },shared);
 assert.equal(state.profile,profile);report.version=state.version;
 const created=app.waitForEvent('window');
 await a.keyboard.press('Control+n');
 const b=await setup(await created);
 check('separate window slots',await a.evaluate(()=>desktop.windowSlot())!==await b.evaluate(()=>desktop.windowSlot()));
 await enter(a,'A1','서울 편집 ①');await enter(b,'A1','부산 편집 ②');
 await Promise.all([settle(a),settle(b)]);
 const messages=await Promise.all([save(a),save(b)]);
 assert.equal(await app.evaluate(()=>qa.count),2);
 const [da,db]=await Promise.all([dirty(a),dirty(b)]);
 const winner=da?b:a,blocked=da?a:b,first=await raw(winner),second=await raw(blocked);
 check('simultaneous writes have precisely one winner',da!==db&&/다른 창/.test(messages[da?0:1].join(' ')));
 check('saved workbook holds only the winning window data',await read(shared)===first);
 check('blocked window keeps its complete draft',first!==second&&await raw(a)==='서울 편집 ①'&&await raw(b)==='부산 편집 ②');
 const originalBytes=await fs.readFile(shared);
 if(process.platform==='win32'){
   await app.evaluate((_,file)=>{qa.file=file;},shared.replace('.xlsx','.XLSX'));
   const msg=await save(blocked);
   check('case variant cannot replace another active workbook',/다른 창/.test(msg.join(' '))&&await dirty(blocked)&&(await fs.readFile(shared)).equals(originalBytes));
 }
 await app.evaluate((_,file)=>{qa.file=file;},alternate);
 await save(blocked);
 check('identical filenames in distinct folders both saved',!await dirty(blocked)&&await read(alternate)===second&&await read(shared)===first);
 await enter(winner,'B2','저장할 새 데이터');await settle(winner);
 await save(winner);
 check('opposite window conflict protected',await dirty(winner)&&await read(alternate)===second);
 await app.evaluate((_,file)=>{qa.file=file;},shared);
 await save(winner);
 check('retry to own file stays available',!await dirty(winner)&&await read(shared)===first);
 await Promise.all([a,b].map(p=>p.evaluate(()=>sheetStudio.flushRecovery())));
 const stateFile=JSON.parse(await fs.readFile(path.join(profile,'file-locations.json'),'utf8'));
 check('two file locations retained',new Set(stateFile.directories.map(([,p])=>p)).size===2);
 check('no leftover staging files',!(await fs.readdir(temp,{recursive:true})).some(n=>n.includes('.sheet-studio-')&&n.endsWith('.tmp')));
 report.errors.push(...await app.evaluate(()=>qa.errors));
 check('no native or renderer exceptions',report.errors.length===0);
 assert.ok(report.checks.every(c=>c.ok));
}finally{
 await fs.writeFile(path.join(results,tag+'.json'),JSON.stringify(report,null,2));
 if(app)await app.close().catch(()=>{});
 await fs.rm(temp,{recursive:true,force:true,maxRetries:5,retryDelay:250}).catch(e=>console.warn(e.message));
}
