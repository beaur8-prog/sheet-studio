// Burst input in a single long-lived desktop renderer. Keep a separate model
// of every value, traverse the entire undo window and finally inspect real XLSX.
import assert from 'node:assert/strict';
import fs from 'node:fs/promises';
import path from 'node:path';
import ExcelJS from 'exceljs';
import {desktopSession,root,results,settle} from './desktop-session.mjs';
import {createWorkbook} from '../src/engine.mjs';

const option=(key,fallback)=>Number(process.argv.find(s=>s.startsWith('--'+key+'='))?.split('=')[1]||fallback);
const rounds=option('rounds',20),perRound=option('edits',75),rows=option('rows',2100);
assert.ok(perRound>=60&&rows>perRound+1);
const tag=process.env.SHEET_STUDIO_AUDIT_NAME||'live';
const report={rounds,perRound,rows,completed:0,committed:0,canceled:0,undo:0,redo:0,checked:0,samples:[],errors:[],start:new Date()};
await fs.mkdir(path.join(root,'.package'),{recursive:true});
const temp=await fs.mkdtemp(path.join(root,'.package','qa-live-'));
const dir=path.join(temp,'dist');
await fs.cp(process.env.SHEET_STUDIO_RENDERER_DIR||path.join(root,'dist'),dir,{recursive:true});
const session=await desktopSession({dir});
const output=()=>fs.writeFile(path.join(results,tag+'.json'),JSON.stringify(report,null,2));
try{
 const page=await session.open({viewport:{width:985,height:612}});
 page.setDefaultTimeout(90000);
 const client=await page.context().newCDPSession(page);await client.send('Performance.enable');
 const book=createWorkbook(),s=book.sheets[0],expected=new Map();
 book.name='연속 편집 1';s.name='유지할 자료';
 for(let n=1;n<=rows;n++){
  s.cells['A'+n]={raw:String(50+n)};
  s.cells['B'+n]={raw:"'"+String(n).padStart(7,'0')};
  s.cells['C'+n]={raw:'서울·부산 '+n,...(n%137===0?{note:'수정해도 남을 메모 '+n,style:{bold:true}}:{})};
  expected.set(n,50+n);
 }
 s.cells.D1={raw:'=SUM(A1:A'+rows+')'};s.cells.D2={raw:'=D1*2'};
 await page.locator('#file-input').setInputFiles({name:'continuous.sheet.json',mimeType:'application/json',buffer:Buffer.from(JSON.stringify(book))});
 await page.waitForFunction(()=>sheetStudio.getWorkbook().name==='연속 편집 1');await settle(page);
 async function verify(label){
  const data=await page.evaluate(async rows=>{
    const sheet=sheetStudio.getWorkbook().sheets[0];
    const values=[],mismatch=[];
    for(let n=1;n<=rows;n++){
     values.push(sheet.cells['A'+n]?.raw);
     if(sheet.cells['B'+n]?.raw!=="'"+String(n).padStart(7,'0')||sheet.cells['C'+n]?.raw!=='서울·부산 '+n)mismatch.push(n);
     if(n%137===0&&(!sheet.cells['C'+n].style?.bold||sheet.cells['C'+n].note!=='수정해도 남을 메모 '+n))mismatch.push(n);
    }
    return {values,mismatch,total:await sheetStudio.evaluateAsync('D2'),stats:sheetStudio.historyStats()};
  },rows);
  assert.deepEqual(data.mismatch,[],label+' unchanged cells');
  for(const [n,v] of expected)assert.equal(data.values[n-1],String(v),label+' row '+n);
  const sum=[...expected.values()].reduce((a,b)=>a+b,0);
  assert.equal(data.total,sum*2,label+' dependent formula');
  assert.equal(data.stats.cells,rows*3+2,label+' cell count');
  report.checked+=rows*3+2;
  return data.stats;
 }
 const sample=async round=>{
  await client.send('HeapProfiler.collectGarbage');
  const metrics=Object.fromEntries((await client.send('Performance.getMetrics')).metrics.map(m=>[m.name,m.value]));
  const m={round,time:new Date(),heapMiB:Math.round(metrics.JSHeapUsedSize/1048576),nodes:metrics.Nodes,listeners:metrics.JSEventListeners};
  report.samples.push(m);console.log('SAMPLE',round,JSON.stringify(m));
 };
 await verify('initial');await sample(0);
 for(let r=1;r<=rounds;r++){
   const batch=[];
   for(let i=0;i<perRound;i++){
    const n=(r*17+i*29)%rows+1;
    const next=r*100000+i+10;
    batch.push({n,previous:expected.get(n),next,cancel:i%10===0});expected.set(n,next);
   }
   // Use the same F2, input and Enter/Escape handlers as a keyboard. Run in
   // bursts so the worker has to process many outstanding sync messages.
   const actions=await page.evaluate(async items=>{
     const editor=document.querySelector('#editor');
     const key=k=>editor.dispatchEvent(new KeyboardEvent('keydown',{key:k,code:k,bubbles:true,cancelable:true}));
     const type=text=>{editor.focus();key('F2');editor.value=String(text);editor.dispatchEvent(new InputEvent('input',{bubbles:true,inputType:'insertText',data:String(text)}));};
     let canceled=0;
     for(const [i,item] of items.entries()){
       sheetStudio.select(item.n-1,0);
       if(item.cancel){
         type('취소 '+item.n);key('Escape');canceled++;
         if(sheetStudio.getCell('A'+item.n)?.raw!==String(item.previous))throw Error('cancel changed A'+item.n);
       }
       type(item.next);key('Enter');
       if(sheetStudio.getCell('A'+item.n)?.raw!==String(item.next))throw Error('commit mismatch A'+item.n);
       if(i%8===7)await new Promise(r=>requestAnimationFrame(r));
     }
     return canceled;
   },batch);
   report.canceled+=actions;report.committed+=batch.length;await settle(page);
   const stats=await verify('edit '+r);assert.equal(stats.undo,60);
   const suffix=batch.slice(-60);
   await page.evaluate(()=>{for(let i=0;i<60;i++)document.querySelector('#undo').click();});
   for(const action of suffix.slice().reverse())expected.set(action.n,action.previous);
   report.undo+=60;await settle(page);
   const undone=await verify('undo '+r);assert.equal(undone.undo,0);assert.equal(undone.redo,60);
   await page.evaluate(()=>{for(let i=0;i<60;i++)document.querySelector('#redo').click();});
   for(const action of suffix)expected.set(action.n,action.next);
   report.redo+=60;await settle(page);
   const redone=await verify('redo '+r);assert.equal(redone.redo,0);assert.equal(redone.undo,60);
   await page.waitForFunction(()=>document.querySelector('#save-state')?.dataset.state==='saved');
   await page.evaluate(()=>{
     for(const button of document.querySelectorAll('.tabs [data-tab]'))if(button.dataset.tab!=='파일')button.click();
     document.querySelector('[data-tab="홈"]').click();
   });
   await settle(page);report.completed=r;
   if(r<3||r%3===0||r===rounds)await sample(r);
   await output();console.log('ROUND',r,report.checked,'checks');
 }
 const downloaded=page.waitForEvent('download',{timeout:180000});
 await page.click('#save');const file=path.join(temp,'확인.xlsx');
 await (await downloaded).saveAs(file);
 const external=new ExcelJS.Workbook();await external.xlsx.readFile(file);
 const sheet=external.worksheets[0];
 for(const [n,v] of expected){
  assert.equal(sheet.getCell('A'+n).value,v,'xlsx A'+n);
  assert.equal(sheet.getCell('B'+n).value,String(n).padStart(7,'0'),'xlsx B'+n);
  assert.equal(sheet.getCell('C'+n).value,'서울·부산 '+n,'xlsx C'+n);
 }
 assert.equal(sheet.getCell('D2').result,[...expected.values()].reduce((a,b)=>a+b,0)*2);
 report.checked+=rows*3+1;
 await page.reload();await page.waitForSelector('.cell');await settle(page);await verify('recovered');
 assert.deepEqual(session.errors,[]);
 report.passed=true;console.log('PASS',report.committed,'edits,',report.checked,'checks');
} catch(error){
 report.failure=error.stack;throw error;
} finally{
 report.errors=session.errors;report.end=new Date();await output();await session.close();
 await fs.rm(temp,{recursive:true,force:true,maxRetries:5});
}
