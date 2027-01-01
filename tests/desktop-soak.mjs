// Deterministic multi-sheet edit/export/reopen/restart loop with an independent expected value model.
import fs from 'node:fs/promises';
import path from 'node:path';
import assert from 'node:assert/strict';
import ExcelJS from 'exceljs';
import {createWorkbook} from '../src/engine.mjs';
import {desktopSession,results,root,settle,enter} from './desktop-session.mjs';

const opts=Object.fromEntries(process.argv.slice(2).map(v=>v.replace(/^--/,'').split('=')));
const rounds=Number(opts.rounds||3),perRound=Number(opts.edits||18),seed=Number(opts.seed||914621);
assert.ok(Number.isSafeInteger(rounds)&&rounds>0&&Number.isSafeInteger(perRound)&&perRound>0);
let state=seed;
const random=n=>{state=(Math.imul(state,1664525)+1013904223)>>>0;return Math.floor(state*2**-32*n);};
const tag=process.env.SHEET_STUDIO_AUDIT_NAME||'soak-'+seed;
const progress={seed,rounds,perRound,completed:0,edits:0,canceled:0,undos:0,redos:0,reopens:0,reloads:0,checks:0,started:new Date(),samples:[]};
const fixture=createWorkbook(),model=new Map();
fixture.name='반복 편집 검증';
fixture.sheets=['월별 합계','수입·지출','목록 2027'].map((name,i)=>{
 const s={...createWorkbook().sheets[0],id:'sheet-'+(i+1),name};
 const cells={A1:'보존할 값 '+(i+1),B1:String(7+i),C1:'=B1*2',D1:'=SUM(B1:C1)',A2:'병합 영역',G1:'=SUM(B5:B40)',H1:'한국어 / 문장 부호 & "한글"'};
 s.cells=Object.fromEntries(Object.entries(cells).map(([k,raw])=>[k,{raw}]));
 s.cells.A1.style={bold:true,background:'#ffff00'};s.cells.A1.note='원본 메모 '+i;
 s.merges=['A2:C2'];s.columnWidths={0:180};s.rowHeights={2:32};
 model.set(name,cells);
 return s;
});
await fs.mkdir(path.join(root,'.package'),{recursive:true});
const tmp=await fs.mkdtemp(path.join(root,'.package','soak-'));
const dir=path.join(tmp,'dist');
await fs.cp(path.join(root,'dist'),dir,{recursive:true});
const session=await desktopSession({dir});
const log=()=>fs.writeFile(path.join(results,tag+'.json'),JSON.stringify(progress,null,2));
const snap=async()=>await page.evaluate(()=>sheetStudio.getWorkbook());
let page;
const same=(actual,expected,label)=>{assert.deepEqual(actual,expected,label);progress.checks++;};
async function compareBook(where){
 const book=await snap();same(book.sheets.length,model.size,where+' sheet count');
 for(const [i,s] of book.sheets.entries()){
   const cells=model.get(s.name);assert.ok(cells,'unexpected sheet '+s.name);
   same(s.merges,['A2:C2'],where+' merges');
   same(s.cells.A1.style.bold,true,where+' style');
   same(s.cells.A1.note,'원본 메모 '+i,where+' note');
   const raw=Object.fromEntries(Object.entries(s.cells).filter(([,cell])=>cell.raw!==''&&cell.raw!=null).map(([k,cell])=>[k,cell.raw]));
   for(const [a,v] of Object.entries(cells))same(raw[a],v,where+' '+s.name+'!'+a);
   same(Object.keys(raw).length,Object.keys(cells).length,where+' stray cell '+s.name);
 }
}
function total(cells){
 let sum=0;
 for(let i=5;i<=40;i++){const v=cells['B'+i];if(v&&Number.isFinite(+v))sum+=Number(v);}
 return sum;
}
async function compareFile(file,round){
 const doc=new ExcelJS.Workbook();await doc.xlsx.readFile(file);
 same(doc.worksheets.length,model.size,'XLSX sheet count');
 for(const [name,cells] of model){
  const s=doc.getWorksheet(name);assert.ok(s);
  same(s.getCell('A1').font.bold,true,'XLSX bold');
  same(s.getCell('C2').master.address,'A2','XLSX merged');
  for(const [key,v] of Object.entries(cells)){
   const c=s.getCell(key);
   if(v.startsWith('=')){
    same(c.formula,v.slice(1),'XLSX formula '+name+'!'+key);
    const result=key==='C1'?+cells.B1*2:key==='D1'?+cells.B1*3:key==='G1'?total(cells):Number(v.slice(1).split('+')[0])+3;
    same(c.result,result,'XLSX result '+round+' '+name+'!'+key);
   }else same(String(c.value),v,'XLSX cell '+round+' '+name+'!'+key);
  }
 }
}
try{
 page=await session.open();page.setDefaultTimeout(30000);
 await page.locator('#file-input').setInputFiles({name:'qa.sheet.json',mimeType:'application/json',buffer:Buffer.from(JSON.stringify(fixture))});
 await page.waitForFunction(()=>sheetStudio.getWorkbook().sheets.length===3);
 await settle(page);await compareBook('initial');
 const db=await page.context().newCDPSession(page);await db.send('Performance.enable');
 const names=[...model.keys()];
 const logEvent=(what)=>{progress.step=what;};
 for(let round=0;round<rounds;round++){
  logEvent('round '+(round+1));
  const width=[984,1000,1280,1366,1440,800][round%6];
  await page.setViewportSize({width,height:round%2?650:720});
  const index=random(3),sheetName=names[index],cells=model.get(sheetName);
  await page.locator('#sheet-list .sheet-tab').nth(index).click();
  await settle(page);
  same(await page.locator('#sheet-list .active').innerText(),sheetName,'active sheet');
  for(let i=0;i<perRound;i++){
   const key='ABCDEF'[random(6)]+(5+random(36));
   const value=1000+progress.edits;
   const raw=key.startsWith('B')?String(value):[String(value),'셀 '+value+' · 테스트','='+value+'+3','작업, "'+value+'"','공백 '+value+' 🚀',String(-value)][random(6)];
   const old=cells[key]||'';
   logEvent([round,i,key,old,raw]);
   if(i%11===4){
    await page.evaluate(ref=>{const col=ref.charCodeAt(0)-65;sheetStudio.select(+ref.slice(1)-1,col);document.querySelector('#grid').focus();},key);
    await page.keyboard.press('F2');await page.fill('#editor','입력 취소 '+value);await page.keyboard.press('Escape');
    same(await page.evaluate(k=>sheetStudio.getCell(k)?.raw||'',key),old,'cancel');progress.canceled++;
   }
   await enter(page,key,raw);
   same(await page.evaluate(k=>sheetStudio.getCell(k)?.raw||'',key),raw,'editor '+key);
   cells[key]=raw;progress.edits++;
   if(i%7===2){
    await page.locator('#undo').click();
    same(await page.evaluate(k=>sheetStudio.getCell(k)?.raw||'',key),old,'undo '+key);progress.undos++;
    await page.locator('#redo').click();
    same(await page.evaluate(k=>sheetStudio.getCell(k)?.raw||'',key),raw,'redo '+key);progress.redos++;
   }
   if(i%6===1)await page.locator('.tab:not(.tab-file)').nth(random(9)).click();
  }
  await settle(page);await compareBook('before export '+round);
  same(await page.evaluate(()=>sheetStudio.evaluateAsync('G1')),total(cells),'live sum');
  if(round%4===1){
   await page.locator('#file-input').setInputFiles({name:'malformed.xlsx',mimeType:'application/octet-stream',buffer:Buffer.from('invalid at '+round)});
   await page.locator('.toast').filter({hasText:'파일을 열 수 없습니다'}).waitFor();
   await settle(page);await compareBook('failed import '+round);
  }
  logEvent('export '+round);
  const [download]=await Promise.all([page.waitForEvent('download'),page.click('#save')]);
  const dest=path.join(tmp,'pass-'+round+'.xlsx');
  await download.saveAs(dest);await download.delete();await settle(page);
  await compareFile(dest,round);
  await page.locator('#file-input').setInputFiles(dest);
  await page.locator('.toast').filter({hasText:'파일을 열었습니다'}).waitFor();
  await settle(page);await compareBook('xlsx reopen '+round);progress.reopens++;
  await fs.unlink(dest);
  logEvent('restart '+round);
  await page.evaluate(()=>sheetStudio.flushRecovery());
  await page.reload();await page.waitForSelector('.cell');await settle(page);
  await compareBook('restart '+round);progress.reloads++;
  same(session.errors,[],'uncaught renderer errors');
  const {metrics}=await db.send('Performance.getMetrics');
  const usage=Object.fromEntries(metrics.filter(m=>['JSHeapUsedSize','Nodes','JSEventListeners'].includes(m.name)).map(m=>[m.name,m.value]));
  progress.samples.push({round:round+1,time:new Date(),...usage});progress.completed++;
  await log();
  if(round<4||(round+1)%10===0||round+1===rounds)console.log('ROUND',round+1,'edits',progress.edits,'checks',progress.checks,'heap MiB',Math.round(usage.JSHeapUsedSize/1048576));
 }
 progress.result='PASS';
}catch(error){
 progress.error=error.stack;progress.errors=session.errors;
 await page?.screenshot({path:path.join(results,tag+'-failure.png')}).catch(()=>{});
 throw error;
}finally{
 progress.stopped=new Date();await log();await session.close();await fs.rm(tmp,{recursive:true,force:true,maxRetries:3});
}
