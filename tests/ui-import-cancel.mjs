import {desktopLaunch} from './electron-launch.mjs';
import {_electron} from 'playwright';
import assert from 'node:assert/strict';
import fs from 'node:fs/promises';
import path from 'node:path';
import {createWorkbook} from '../src/engine.mjs';
import {assertBlankStart,recoverPrevious} from './recovery-ui.mjs';
const root=path.resolve(import.meta.dirname,'..'),fixture=path.join(root,'.package','import-cancel-'+Date.now()),profile=path.join(fixture,'profile');await fs.mkdir(path.join(fixture,'original'),{recursive:true});await fs.mkdir(path.join(fixture,'candidate'),{recursive:true});
const keeper=createWorkbook();keeper.name='취소 후 유지';keeper.sheets[0].cells={A1:{raw:'기존 문서',note:'보존할 메모'},B1:{raw:'=7*3'}};
const original=path.join(fixture,'original','keeper.sheet.json'),candidate=path.join(fixture,'candidate','canceled.sheet.json');await fs.writeFile(original,JSON.stringify(keeper));const unwanted=createWorkbook();unwanted.name='취소한 문서';unwanted.sheets[0].cells={A1:{raw:'이 값이 들어오면 실패'}};await fs.writeFile(candidate,JSON.stringify(unwanted));
const errors=[],metrics=[];let app,page;
const settle=async()=>{await page.locator('.workbook-busy').waitFor({state:'detached'});await page.evaluate(()=>sheetStudio.whenIdle());};
async function parsersClosed(){const start=performance.now();while(page.workers().length>1&&performance.now()-start<5000)await new Promise(resolve=>setTimeout(resolve,20));assert.equal(page.workers().length,1);}
const snapshot=()=>page.evaluate(()=>({book:sheetStudio.getWorkbook(),id:localStorage.getItem('sheet-studio.document-location')}));
const menu=action=>app.evaluate(({BrowserWindow},action)=>BrowserWindow.getAllWindows()[0].webContents.send('sheet:menu-action',action),action);
async function launch(){app=await _electron.launch(desktopLaunch(root,{...process.env,SHEET_STUDIO_DATA:profile}));page=await app.firstWindow();page.setDefaultTimeout(20000);page.on('pageerror',e=>errors.push(e.message));await page.locator('.cell').first().waitFor();await settle();}
async function choose(file){await app.evaluate(({dialog},file)=>{dialog.showOpenDialog=async()=>({canceled:false,filePaths:[file]});},file);await menu('open');}
async function keep(){await choose(original);await page.waitForFunction(()=>sheetStudio.getWorkbook().name==='취소 후 유지');await settle();await page.evaluate(()=>sheetStudio.flushRecovery());}
async function holdParsers(hold=true){await page.evaluate(hold=>{globalThis.__holdImports=hold;if(globalThis.__originalImportWorker)return;globalThis.__originalImportWorker=Worker;globalThis.__importWorkers=[];globalThis.Worker=class extends globalThis.__originalImportWorker{constructor(url,options){super(url,options);this.__importParser=String(url).includes('workbook-import-worker');if(this.__importParser)globalThis.__importWorkers.push(this);}postMessage(message,transfer){if(this.__importParser&&globalThis.__holdImports){this.__held={message,transfer};return;}super.postMessage(message,transfer);}};},hold);}
async function cancel(label,keyboard=false){
  await page.locator('[data-busy-cancel]:not([disabled])').waitFor();
  const start=await page.evaluate(()=>{globalThis.__cancelStart=performance.now();globalThis.__cancelEnd=null;const observer=new MutationObserver(()=>{if(!document.querySelector('.workbook-busy')){globalThis.__cancelEnd=performance.now();observer.disconnect();}});observer.observe(document.body,{childList:true});return globalThis.__cancelStart;});
  if(keyboard)await page.keyboard.press('Escape');else await page.locator('[data-busy-cancel]').click();
  await page.locator('.workbook-busy').waitFor({state:'detached'});const end=await page.evaluate(()=>globalThis.__cancelEnd);assert.ok(end!==null&&end-start<1000,`${label}: cancel latency ${end-start}ms`);metrics.push({label,cancelMs:end-start});await settle();
}
try{
  await fs.mkdir(path.join(root,'test-results'),{recursive:true});await launch();
  if(!process.argv.includes('--baseline')){
    // An occupied window sends a second native open to another window.
    // Exercise a held native parser on a blank window before loading keeper.
    const blank=await snapshot();await holdParsers(true);await choose(candidate);
    await page.waitForFunction(()=>globalThis.__importWorkers?.some(w=>w.__held));
    await cancel('desktop file selection canceled');await parsersClosed();
    assert.deepEqual(await snapshot(),blank);await holdParsers(false);
  }
  await keep();const baseline=await snapshot();if(process.argv.includes('--baseline')){await page.evaluate(()=>{globalThis.__originalPost=Worker.prototype.postMessage;Worker.prototype.postMessage=function(message,...rest){if(message.type==='import')return;return globalThis.__originalPost.call(this,message,...rest);};});await page.locator('#file-input').setInputFiles(candidate);await page.locator('.workbook-busy').waitFor();assert.equal(await page.locator('[data-busy-cancel]').count(),0);await page.screenshot({path:path.join(root,'test-results/import-cancel-before.png')});console.log('BASELINE CONFIRMED: old package has no file-import cancel command');}else{await holdParsers();
  await page.locator('#file-input').setInputFiles(candidate);await page.waitForFunction(()=>globalThis.__importWorkers?.some(w=>w.__held));await cancel('before parser start');assert.deepEqual(await snapshot(),baseline);await parsersClosed();
  await holdParsers(false);const primary=page.workers().find(w=>w.url().includes('workbook-worker'));
  await primary.evaluate(()=>{self.__portPost=MessagePort.prototype.postMessage;self.__holdStageAck=true;self.__stageSeen=false;MessagePort.prototype.postMessage=function(message,...rest){if(self.__holdStageAck&&message?.staged&&message.token){self.__stageSeen=true;return;}return self.__portPost.call(this,message,...rest);};});
  await page.locator('#file-input').setInputFiles(candidate);for(let i=0;i<100;i++){if(await primary.evaluate(()=>self.__stageSeen))break;await new Promise(resolve=>setTimeout(resolve,20));}assert.equal(await primary.evaluate(()=>self.__stageSeen),true);await cancel('candidate staged before adoption',true);assert.deepEqual(await snapshot(),baseline);await primary.evaluate(()=>{self.__holdStageAck=false;MessagePort.prototype.postMessage=self.__portPost;});await parsersClosed();
  await app.evaluate(({dialog})=>{globalThis.__pickerCanceled=false;dialog.showOpenDialog=async()=>{globalThis.__pickerCanceled=true;return {canceled:true,filePaths:[]};};});
  await menu('open');
  for(let i=0;i<100&&!await app.evaluate(()=>globalThis.__pickerCanceled);i++)await new Promise(resolve=>setTimeout(resolve,20));
  assert.equal(await app.evaluate(()=>globalThis.__pickerCanceled),true);
  await settle();assert.deepEqual(await snapshot(),baseline);assert.equal(app.windows().length,1);
  await app.evaluate(({dialog})=>{globalThis.__saveDefault=null;dialog.showSaveDialog=async(_window,options)=>{globalThis.__saveDefault=options.defaultPath;return {canceled:true};};});await menu('save');await page.waitForFunction(()=>!document.querySelector('.workbook-busy'));for(let i=0;i<100;i++){if(await app.evaluate(()=>globalThis.__saveDefault))break;await new Promise(resolve=>setTimeout(resolve,20));}assert.ok((await app.evaluate(()=>globalThis.__saveDefault)).startsWith(path.dirname(original)),'canceled file cannot change the current save directory');
  await holdParsers(false);await page.locator('#file-input').setInputFiles({name:'broken.sheet.json',mimeType:'application/json',buffer:Buffer.from('{bad')});await page.locator('.toast').filter({hasText:'파일을 열 수 없습니다'}).waitFor();await settle();assert.deepEqual(await snapshot(),baseline);await page.keyboard.type('편집 가능');await page.keyboard.press('Enter');await settle();assert.equal(await page.evaluate(()=>sheetStudio.getCell('A1').raw),'편집 가능');await page.locator('#undo').click();await settle();assert.deepEqual(await snapshot(),baseline);
  await page.evaluate(()=>sheetStudio.flushRecovery());await app.close();await launch();await assertBlankStart(page);await recoverPrevious(page);await settle();assert.equal((await snapshot()).book.name,keeper.name);assert.equal(await page.evaluate(()=>sheetStudio.evaluateAsync('B1')),21);assert.equal((await snapshot()).book.sheets[0].cells.A1.note,'보존할 메모');
  const restored=page,opened=app.waitForEvent('window');await choose(candidate);
  page=await opened;page.on('pageerror',e=>errors.push(e.message));
  await page.waitForFunction(()=>window.sheetStudio?.getWorkbook().name==='취소한 문서');
  assert.equal(await restored.evaluate(()=>sheetStudio.getCell('A1').note),'보존할 메모');await settle();await parsersClosed();assert.deepEqual(errors,[]);await page.screenshot({path:path.join(root,'test-results/import-cancel.png')});await fs.writeFile(path.join(root,'test-results/import-cancel.json'),JSON.stringify({metrics,scenarios:['cancel before parse','cancel after candidate stage','Escape','native open cancellation','document ID/source directory','failure and immediate editing','undo','restart/recovery','next successful open','one remaining document worker'],pageErrors:errors},null,2));console.log('PASS: isolated parser cancellation before/after staging, current document/recovery/path preservation, failure recovery, keyboard editing and next open',JSON.stringify(metrics));}
}catch(error){await page?.screenshot({path:path.join(root,'test-results/import-cancel-failure.png')});throw error;}
finally{await app?.close();await fs.rm(fixture,{recursive:true,force:true});}
