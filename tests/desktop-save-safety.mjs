// Safe end-to-end tests against a dev build or SHEET_STUDIO_EXECUTABLE. All documents are temporary fixtures.
import {_electron} from 'playwright';
import fs from 'node:fs/promises';
import path from 'node:path';
import {createRequire} from 'node:module';
import assert from 'node:assert/strict';
import ExcelJS from 'exceljs';
import {enter,navigate,results,root,settle} from './desktop-session.mjs';

const require=createRequire(import.meta.url);
const executablePath=process.env.SHEET_STUDIO_EXECUTABLE||require('electron');
const tag=process.env.SHEET_STUDIO_AUDIT_NAME||'save';
await fs.mkdir(path.join(root,'.package'),{recursive:true});
await fs.mkdir(results,{recursive:true});
const data=await fs.mkdtemp(path.join(root,'.package','save-qa-'));
const env={...process.env,SHEET_STUDIO_DATA:path.join(data,'profile'),STUDIO_DISABLE_UPDATES:'1'};
delete env.ELECTRON_RUN_AS_NODE;
const doc=f=>path.join(data,f);
const errors=[],checks=[];
const check=(name,ok,detail='')=>{checks.push({name,ok,detail});console.log(ok?'PASS':'FAIL',name,detail);};
let app,page,version;
async function launch(files=[]) {
  app=await _electron.launch({executablePath,args:[...(process.env.SHEET_STUDIO_EXECUTABLE?[]:[root]),...files],env,timeout:120000});
  page=await app.firstWindow({timeout:90000});
  page.setDefaultTimeout(30000);page.on('pageerror',e=>errors.push(e.message));
  await app.evaluate(({BrowserWindow,dialog})=>{
    const w=BrowserWindow.getAllWindows()[0];
    globalThis.qa={errors:[],dialogs:[],dest:null};
    dialog.showErrorBox=(title,message)=>qa.errors.push({title,message});
    dialog.showOpenDialog=async()=>({canceled:true,filePaths:[]});
    dialog.showSaveDialog=async(_,options)=>{
      qa.dialogs.push(options);
      if(qa.hold)await new Promise(resolve=>qa.release=resolve);
      return qa.dest?{canceled:false,filePath:qa.dest}:{canceled:true};
    };
    if(w.isMaximized())w.unmaximize();
    w.setContentSize(1000,650);
  });
  await page.waitForSelector('.cell');
  await settle(page);version=await page.evaluate(()=>desktop.getAppVersion());
  console.log('APP',version);
}
async function close(){
  if(!app)return;
  if(page&&!page.isClosed())await page.evaluate(()=>sheetStudio.flushRecovery()).catch(()=>{});
  await app.close().catch(()=>{});app=undefined;
}
async function save(target,format='xlsx'){
  await app.evaluate((_,dest)=>{qa.dest=dest;qa.dialogs=[];},target);
  if(format==='xlsx')await page.locator('#save').click();
  else{
    await page.locator('[data-tab="파일"]').click();
    await page.locator('.backdrop [data-action="save-'+format+'"],.menu [data-action="save-'+format+'"]').click();
  }
  await settle(page);
  const msg=await page.locator('.toast').allTextContents();
  const dialogs=await app.evaluate(()=>qa.dialogs);
  assert.equal(dialogs.length,1,'expected one file dialog for '+format+' '+JSON.stringify(msg));
  return {msg:msg.join(' '),name:path.basename(dialogs[0].defaultPath)};
}
const dirty=()=>page.evaluate(()=>sheetStudio.isDirty());
const cell=address=>page.evaluate(a=>sheetStudio.getCell(a)?.raw,address);
const sheet=async file=>{const b=new ExcelJS.Workbook();await b.xlsx.readFile(file);return b.worksheets[0];};
async function observeClose(){
  const result=await app.evaluate(async({BrowserWindow})=>{
    const w=BrowserWindow.getAllWindows()[0];
    return await new Promise(resolve=>{
      const end=state=>{clearTimeout(timer);w.webContents?.removeListener?.('ipc-message',observe);resolve(state);};
      const observe=(_,channel)=>{if(channel==='sheet:close-ready')setImmediate(()=>{if(!w.isDestroyed())end('retained');});};
      const timer=setTimeout(()=>resolve(w.isDestroyed()?'closed':'pending'),2000);
      w.webContents.on('ipc-message',observe);
      w.once('closed',()=>{clearTimeout(timer);resolve('closed');});
      w.close();
    });
  }).catch(e=>{if(/closed|destroyed|disconnected/i.test(e.message))return 'closed';throw e;});
  return result;
}
try{
  await launch();
  await enter(page,'A1','기본값 한글 📋');await enter(page,'B1','351');await enter(page,'C1','=B1*2');await settle(page);
  check('new edit marked unsaved',await dirty());
  const canceled=await save(null);
  check('cancel keeps unsaved edits and .xlsx default',await dirty()&&await cell('A1')==='기본값 한글 📋'&&canceled.name.endsWith('.xlsx'));
  const original=doc('첫 번째 통합 문서.xlsx');
  await save(original);
  const first=await sheet(original);
  check('saved XLSX reads independently with formula result',first.getCell('A1').value==='기본값 한글 📋'&&first.getCell('C1').formula==='B1*2'&&first.getCell('C1').result===702&&!await dirty());
  await enter(page,'B2','추가된 값');
  const missing=await save(doc('없는 폴더/실패.xlsx'));
  check('write failure retains changes',/실패/.test(missing.msg)&&await dirty()&&await cell('B2')==='추가된 값');
  const csv=doc('따옴표 및 쉼표.csv');
  await enter(page,'A2','a,"인용"');await save(csv,'csv');
  check('CSV quotes and Unicode retained',(await fs.readFile(csv,'utf8')).includes('"a,""인용"""'));
  check('CSV export cannot mark workbook fully saved',await dirty());
  const other=doc('보호할 문서.xlsx');
  const bytes=await fs.readFile(original);
  await fs.writeFile(other,bytes);await save(other,'csv');
  check('wrong suffix cannot replace XLSX with CSV',(await fs.readFile(other)).equals(bytes));
  await enter(page,'A3','버전 2');await save(original);
  check('unchanged on disk can be saved again',(await sheet(original)).getCell('A3').value==='버전 2'&&!await dirty());
  const external=new ExcelJS.Workbook();external.addWorksheet('편집').getCell('A1').value='다른 앱의 변경분';
  await external.xlsx.writeFile(original);const externalBytes=await fs.readFile(original);
  await enter(page,'A3','버전 3');const conflict=await save(original);
  check('external edits preserved before overwrite',(await fs.readFile(original)).equals(externalBytes)&&await dirty(),conflict.msg);
  const duplicate=doc('다른 이름.xlsx');await save(duplicate);
  check('save-as after conflict still works',(await sheet(duplicate)).getCell('A3').value==='버전 3'&&!await dirty());
  await enter(page,'C6','원본으로 다시 저장 시도');
  await save(original);
  check('save as cannot bypass a previous version conflict',(await fs.readFile(original)).equals(externalBytes)&&await dirty());
  await enter(page,'A4','종료 중인 편집');
  await app.evaluate((_,dest)=>{qa.dest=dest;qa.hold=true;},doc('처리 중.xlsx'));
  await page.locator('#save').click();
  await app.evaluate(()=>new Promise((resolve,reject)=>{
    let n=0;const tick=()=>{if(qa.release)return resolve();if(++n>1000)return reject(Error('save dialog timeout'));setTimeout(tick,20);};tick();
  }));
  const pending=await observeClose();
  check('close while save is pending keeps window open',pending!=='closed'&&!page.isClosed(),pending);
  if(pending==='closed'||page.isClosed()){
    await close();await launch();
  }else{
    await app.evaluate(()=>{qa.hold=false;qa.release();});
    await settle(page);
    check('pending write completes with correct data',(await sheet(doc('처리 중.xlsx'))).getCell('A4').value==='종료 중인 편집');
  }
  await enter(page,'D2','7');await navigate(page,'D2');
  await page.locator('[data-tab="데이터"]').click();await page.locator('#ribbon [data-action="validation"]').click();
  await page.selectOption('#dv-type','whole');await page.fill('#dv-value','1');await page.fill('#dv-value2','10');
  await page.getByRole('dialog').getByRole('button',{name:'적용',exact:true}).click();
  await settle(page);await navigate(page,'D2');await page.keyboard.press('F2');await page.fill('#editor','999');
  const validation=await observeClose();
  const retained=validation!=='closed'&&!page.isClosed()&&await page.isVisible('#editor')&&await page.inputValue('#editor')==='999'&&await cell('D2')==='7';
  check('invalid edit cannot be silently discarded by closing',retained,validation);
  if(retained){
    await page.fill('#editor','9');await page.press('#editor','Enter');await settle(page);
    check('correcting after a blocked close still works',await cell('D2')==='9');
  }
  check('no orphan temporary files after normal write failure',!(await fs.readdir(data)).some(n=>n.endsWith('.tmp')));
  check('renderer exceptions',!errors.length,errors.join(', '));
}finally{
  await fs.writeFile(path.join(results,tag+'-safety.json'),JSON.stringify({version,checks,errors},null,2));
  await close();
  await fs.rm(data,{recursive:true,force:true,maxRetries:5,retryDelay:500});
}
assert.equal(checks.filter(c=>!c.ok).length,0);
