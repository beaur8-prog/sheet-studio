import assert from 'node:assert/strict';
import fs from 'node:fs/promises';
import path from 'node:path';
import {desktopSession,enter,navigate,settle,root,results} from './desktop-session.mjs';
import {parseWorkbook} from '../src/engine.mjs';

// Test-only failure injection into a temporary renderer build, never into a user's installation.
const tag=process.env.SHEET_STUDIO_AUDIT_NAME||'faults';
await fs.mkdir(path.join(root,'.package'),{recursive:true});
const stage=await fs.mkdtemp(path.join(root,'.package','qa-faults-'));
const dir=path.join(stage,'dist');await fs.cp(path.join(root,'dist'),dir,{recursive:true});
const assets=path.join(dir,'assets');
const worker=path.join(assets,(await fs.readdir(assets)).find(n=>/^workbook-worker-.+\.js$/.test(n)));
const before=await fs.readFile(worker,'utf8');
await fs.writeFile(worker,[
  '(()=>{',
  "let abort=false;const tx=IDBDatabase.prototype.transaction;",
  "IDBDatabase.prototype.transaction=function(...args){",
  "const result=tx.apply(this,args);if(args[1]==='readwrite'){",
  "postMessage({testWrite:true});if(abort)queueMicrotask(()=>{try{result.abort();}catch{}});",
  "}return result;};",
  "addEventListener('message',e=>{if(e.data?.qaAbort!==undefined){e.stopImmediatePropagation();abort=e.data.qaAbort;postMessage({testAbort:abort});}},true);",
  '})();',before
].join('\n'));
function setup(){
 const RealWorker=window.Worker;window.writes=0;
 window.Worker=class extends RealWorker{
  constructor(url,options){
   super(url,options);
   if(String(url).includes('workbook-worker-')){
    window.mainWorker=this;
    this.addEventListener('message',e=>{
     if(e.data?.testWrite){window.writes++;e.stopImmediatePropagation();}
     if(e.data?.testAbort!==undefined){window.aborting=e.data.testAbort;e.stopImmediatePropagation();}
    },true);
   }
  }
 };
 window.desktop={
  getAppVersion:async()=>'test',windowSlot:async()=>0,setTitle(){},
  onBeforeClose(fn){window.closeRequest=fn;},
  saveFile:async({name,data})=>{
   if(window.cancelNext){window.cancelNext=false;return null;}
   window.savedFile={name,size:data.length,body:name.endsWith('.json')?new TextDecoder().decode(data):''};
   return 'C:/temp/'+name;
  }
 };
}
const session=await desktopSession({dir}),checks=[];
const record=(label,ok,detail)=>{checks.push({label,ok,detail});console.log(ok?'PASS':'FAIL',label,detail??'');};
let page;
try{
 page=await session.open({initScript:setup});
 const dirty=()=>page.evaluate(()=>sheetStudio.isDirty());
 const force=async on=>{await page.evaluate(qaAbort=>mainWorker.postMessage({qaAbort}),on);await page.waitForFunction(v=>window.aborting===v,on);};
 const close=()=>page.evaluate(async()=>{try{return await window.closeRequest()!==false;}catch{return false;}});
 await enter(page,'A1','승인 전');await page.evaluate(()=>sheetStudio.flushRecovery());
 await page.click('#save');await settle(page);
 record('explicit save clears dirty flag',!await dirty());
 await enter(page,'A2','100');await page.click('#undo');await settle(page);
 record('undo to save point restores clean status',!await dirty());
 await page.click('#redo');record('redo marks changed',await dirty());
 await page.click('#save');await settle(page);
 await page.locator('#sheet-list button.active').click();await settle(page);
 record('clicking active tab alone does not dirty the file',!await dirty());
 await navigate(page,'A1');await page.keyboard.press('F2');await page.fill('#editor','x'.repeat(32770));
 await page.press('#editor','Enter');await settle(page);
 const oversized=await page.evaluate(()=>({raw:sheetStudio.getCell('A1').raw,input:document.querySelector('#editor').value.length,addr:document.querySelector('#name-box').value}));
 record('oversize edit keeps draft, original cell, and selection',oversized.raw==='승인 전'&&oversized.addr==='A1'&&oversized.input===32770,JSON.stringify(oversized));
 record('close rejected until oversized edit is corrected or canceled',!await close());
 await navigate(page,'C4');
 record('failed navigation keeps the actual edit address and complete draft',await page.inputValue('#name-box')==='A1'&&(await page.inputValue('#editor')).length===32770&&await page.evaluate(()=>sheetStudio.getSelection().c===0));
 await page.keyboard.press('Escape');await settle(page);
 await page.evaluate(()=>sheetStudio.flushRecovery());
 await force(true);await enter(page,'A3','복구 기록 장애');
 await page.waitForFunction(()=>document.querySelector('#save-state').textContent.includes('실패'));
 record('aborted recovery cannot close modified document',!await close()&&await dirty());
 record('aborted recovery retains unsaved data',await page.evaluate(()=>sheetStudio.getCell('A3').raw==='복구 기록 장애'));
 await page.evaluate(()=>{window.cancelNext=true;});await page.click('#save');await settle(page);
 record('canceled manual save after recovery failure still prevents close',!await close());
 await page.click('#save');await settle(page);
 record('manual XLSX save succeeds independently of recovery failure',!await dirty()&&await page.evaluate(()=>savedFile.name.endsWith('.xlsx')&&savedFile.size>500));
 record('explicitly saved document can close after failed recovery',await close());
 await force(false);await page.evaluate(()=>sheetStudio.flushRecovery());await page.reload();await page.waitForSelector('.cell');await settle(page);
 record('recovery can retry after transaction failure',await page.evaluate(()=>sheetStudio.getCell('A3').raw==='복구 기록 장애'));
 await navigate(page,'B1');await page.keyboard.press('F2');await page.fill('#editor','아직 편집 중');
 record('normal close commits a valid active editor',await close()&&await page.evaluate(()=>sheetStudio.getCell('B1')?.raw==='아직 편집 중'));
 await page.reload();await page.waitForSelector('.cell');await settle(page);
 record('active edit survives reload',await page.evaluate(()=>sheetStudio.getCell('B1')?.raw==='아직 편집 중'));
 await navigate(page,'C2');await page.locator('[data-tab="검토"]').click();
 const openNote=()=>page.locator('#ribbon [data-action="note"]').click();
 const multiline='첫 번째 줄\n두 번째 줄 📎';
 await openNote();await page.fill('#prompt-value',multiline);
 record('native close blocked during note edit',!await close());
 await page.locator('.backdrop').click({position:{x:4,y:170}});
 record('accidental outside click keeps modal draft',!!await page.locator('#prompt-value').count());
 if(!await page.locator('#prompt-value').count()){await openNote();await page.fill('#prompt-value',multiline);}
 await page.locator('.modal .primary').click();await settle(page);
 record('note preserves line breaks when committed',await page.evaluate(value=>sheetStudio.getCell('C2')?.note===value,multiline));
 await openNote();
 record('note keeps original text on re-edit',await page.inputValue('#prompt-value')===multiline);
 await page.fill('#prompt-value','취소할 수정');await page.keyboard.press('Escape');
 record('explicit Escape cancels the draft',!await page.locator('.backdrop').count()&&await page.evaluate(value=>sheetStudio.getCell('C2')?.note===value,multiline));
 await enter(page,'D4','작업 스레드 오류 후에도 남을 값');await settle(page);
 await page.evaluate(()=>{window.mainWorker.terminate();mainWorker.dispatchEvent(new ErrorEvent('error',{message:'simulated worker unavailable'}));});
 record('worker outage cannot dismiss unsaved workbook',!await close());
 await enter(page,'D6','=SEQUENCE(2,2)');
 await page.locator('#save').click();
 await page.getByRole('button',{name:'작업 문서 저장'}).click();
 await page.locator('.workbook-busy').waitFor({state:'detached'});
 const rescue=await page.evaluate(()=>window.savedFile);
 record('dynamic formula after worker failure permits recovery via quick save',!!rescue?.body&&parseWorkbook(rescue.body).sheets[0].cells.D6?.raw==='=SEQUENCE(2,2)');
 await page.locator('[data-tab="파일"]').click();await page.locator('.file-screen [data-action="save-json"]').click();
 await page.locator('.workbook-busy').waitFor({state:'detached'});
 const file=await page.evaluate(()=>window.savedFile);
 record('emergency project includes all original and recent edits',!!file?.body&&parseWorkbook(file.body).sheets[0].cells.D4.raw==='작업 스레드 오류 후에도 남을 값');
 record('flushed project permits safe close',await close());
 record('renderer errors',!session.errors.length,session.errors.join(', '));
}finally{
 await fs.writeFile(path.join(results,tag+'-faults.json'),JSON.stringify({checks,errors:session.errors},null,2));
 await session.close();await fs.rm(stage,{recursive:true,force:true,maxRetries:4});
}
assert.equal(checks.filter(c=>!c.ok).length,0);
