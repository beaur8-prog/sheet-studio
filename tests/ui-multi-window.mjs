import {_electron} from 'playwright';
import assert from 'node:assert/strict';
import fs from 'node:fs/promises';
import path from 'node:path';
import ExcelJS from 'exceljs';
import {desktopLaunch} from './electron-launch.mjs';

const root=path.resolve(import.meta.dirname,'..');
await fs.mkdir(path.join(root,'.package'),{recursive:true});
const dir=await fs.mkdtemp(path.join(root,'.package/multi-'));
const files=['서울','부산','대전'].map(name=>path.join(dir,name+'.csv'));
await Promise.all(files.map((file,i)=>fs.writeFile(file,'지역,금액\n'+['서울','부산','대전'][i]+','+(i+1)*100)));
const config=desktopLaunch(root,{...process.env,SHEET_STUDIO_DATA:path.join(dir,'profile'),STUDIO_DISABLE_UPDATES:'1'});
let app;
const errors=[];
async function launch(){
  app=await _electron.launch(config);
  app.on('window',p=>p.on('pageerror',e=>errors.push(e.message)));
  const p=await app.firstWindow();await p.locator('.cell').first().waitFor();return p;
}
const idle=async p=>{await p.locator('.workbook-busy').waitFor({state:'detached'});await p.evaluate(()=>sheetStudio.whenIdle());};
async function shown(p,city){
  await p.waitForFunction(city=>window.sheetStudio?.getCell('A2')?.raw===city,city);
  await idle(p);
}
async function edit(p,value){
  await p.locator('#name-box').fill('B2');await p.locator('#name-box').press('Enter');
  await p.keyboard.press('F2');await p.locator('#editor').fill(value);await p.keyboard.press('Enter');await idle(p);
}
const value=p=>p.evaluate(()=>sheetStudio.getCell('B2').raw);
const choose=paths=>app.evaluate(({dialog},paths)=>{dialog.showOpenDialog=async(_,o)=>{
  if(!o.properties.includes('multiSelections'))throw Error('multi-selection disabled');
  return {canceled:false,filePaths:paths};
};},paths);
async function save(p,file,blocked=false){
  await app.evaluate(({dialog},file)=>{dialog.showSaveDialog=async win=>({canceled:false,filePath:file});},file);
  await p.evaluate(()=>document.querySelector('.toast')?.remove());
  await p.locator('#save').click();
  await p.locator('.toast').filter({hasText:blocked?'다른 창':'파일을 저장했습니다.'}).waitFor();await idle(p);
}
try{
  const a=await launch();
  await choose(files.slice(0,2));
  const opened=app.waitForEvent('window');await a.keyboard.press('Control+o');
  const b=await opened;
  await Promise.all([shown(a,'서울'),shown(b,'부산')]);
  assert.equal(app.windows().length,2);
  await edit(a,'111');await edit(b,'222');
  await a.locator('#undo').click();await idle(a);
  assert.equal(await value(a),'100');assert.equal(await value(b),'222');
  await a.locator('#redo').click();await idle(a);
  await choose([files[0]]);await b.keyboard.press('Control+o');await idle(b);
  assert.equal(app.windows().length,2);
  assert.equal(await value(a),'111');assert.equal(await value(b),'222');
  console.log('PASS multi-select, duplicate focus and independent undo/redo');
  const first=path.join(dir,'first.xlsx'),second=path.join(dir,'second.xlsx');
  await save(a,first);await save(b,first,true);await save(b,second);
  for(const [file,n] of [[first,111],[second,222]]){
    const wb=new ExcelJS.Workbook();await wb.xlsx.readFile(file);
    assert.equal(wb.worksheets[0].getCell('B2').value,n);
  }
  await Promise.all([a,b].map(p=>p.evaluate(()=>sheetStudio.flushRecovery())));
  await a.reload();await shown(a,'서울');assert.equal(await value(a),'111');
  console.log('PASS separate XLSX files, cross-window overwrite guard, reload');
  const next=app.waitForEvent('window');await b.keyboard.press('Control+n');
  const blank=await next;await blank.locator('.cell').first().waitFor();
  assert.equal(await blank.evaluate(()=>sheetStudio.getCell('A2')?.raw),undefined);
  const closed=blank.waitForEvent('close');await blank.evaluate(()=>window.close());await closed;
  await choose([files[2]]);const third=app.waitForEvent('window');await b.keyboard.press('Control+o');
  const c=await third;await shown(c,'대전');assert.equal(await value(b),'222');
  await c.evaluate(()=>sheetStudio.flushRecovery());
  const closeFirst=a.waitForEvent('close');await a.evaluate(()=>window.close());await closeFirst;
  await edit(b,'223');assert.equal(await value(b),'223');
  console.log('PASS Ctrl+N, Ctrl+O, close one window and continue editing');
  await app.close();app=null;
  const p=await launch();
  for(const [slot,city,amount] of [[1,'부산','223'],[2,'대전','300'],[0,'서울','111']]){
    await p.locator('[data-tab="파일"]').click();await p.locator(':is(.file-screen,.menu) [data-action="recover"]').click();
    await p.locator('#restore-window').selectOption(slot?'current:'+slot:'previous');
    await p.getByRole('button',{name:'복구',exact:true}).click();
    await shown(p,city);assert.equal(await value(p),amount);
  }
  assert.deepEqual(errors,[]);
  console.log('PASS independent recovery after restart for all three documents');
}finally{
  if(app)await app.close();
  await fs.rm(dir,{recursive:true,force:true});
}
