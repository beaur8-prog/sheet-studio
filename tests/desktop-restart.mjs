// Real native windows, one temporary userData directory. No clipboard, OS file picker or user files.
import {_electron} from 'playwright';
import fs from 'node:fs/promises';
import path from 'node:path';
import assert from 'node:assert/strict';
import {createRequire} from 'node:module';
import ExcelJS from 'exceljs';
import {root,results,enter,settle,navigate} from './desktop-session.mjs';
import {assertBlankStart,recoverPrevious} from './recovery-ui.mjs';

const tag=process.env.SHEET_STUDIO_AUDIT_NAME||'restart';
const native=process.env.SHEET_STUDIO_EXECUTABLE;
const executablePath=native||createRequire(import.meta.url)('electron');
const base=path.join(root,'.package');
await fs.mkdir(base,{recursive:true});
await fs.mkdir(results,{recursive:true});
const temp=await fs.mkdtemp(path.join(base,'restart-qa-'));
const profile=path.join(temp,'profile'),original=path.join(temp,'외부 변경.xlsx'),copy=path.join(temp,'새 이름.xlsx');
const env={...process.env,SHEET_STUDIO_DATA:profile,STUDIO_DISABLE_UPDATES:'1'};
delete env.ELECTRON_RUN_AS_NODE;
let app,page,version,launches=0;
const checks=[],errors=[];
function check(name,ok,detail=''){
  checks.push({name,ok:!!ok,detail});console.log(ok?'PASS':'FAIL',name,detail);
}
async function launch(files=[]){
  app=await _electron.launch({executablePath,args:[...(native?[]:[root]),...files],env,timeout:120000});
  launches++;
  const data=await app.evaluate(({app,dialog})=>{
    globalThis.__restart={};
    dialog.showErrorBox=(title,message)=>{__restart.error={title,message};};
    dialog.showSaveDialog=async(_,o)=>{
      __restart.last=o.defaultPath;
      return __restart.save?{canceled:false,filePath:__restart.save}:{canceled:true};
    };
    return [app.getPath('userData'),app.getVersion()];
  });
  assert.equal(path.resolve(data[0]).toLowerCase(),profile.toLowerCase(),'isolated profile');
  version=data[1];console.log('APP',version,'START',launches);
  page=await app.firstWindow({timeout:90000});
  await app.evaluate(({BrowserWindow})=>{
    const w=BrowserWindow.getAllWindows()[0];w.webContents.setBackgroundThrottling(false);
    w.hide();w.setContentSize(1000,650);
  });
  page.setDefaultTimeout(45000);
  page.on('pageerror',e=>errors.push(e.message));
  await page.waitForSelector('.cell');
  if(files.length)await page.waitForFunction(()=>sheetStudio.getCell('A1')?.raw==='고객번호');
  await settle(page);
}
async function end(abrupt){
  if(!app)return;
  const feedback=await app.evaluate(()=>__restart.error);
  if(feedback)errors.push(feedback.message);
  const closed=app.waitForEvent('close',{timeout:50000});
  if(abrupt){
    // Skip browser window "close" and the renderer flush. Only this QA instance exits.
    await app.evaluate(({app},profile)=>{
      if(app.getPath('userData')!==profile)throw Error('Unexpected profile');
      setTimeout(()=>app.exit(0),20);
    },profile);
  }else await app.close();
  await closed;app=null;
}
const saved=()=>page.waitForFunction(()=>document.querySelector('#save-state')?.dataset.state==='saved');
const book=()=>page.evaluate(()=>sheetStudio.getWorkbook());
async function save(file){
  await app.evaluate((_,file)=>{__restart.save=file;__restart.last=null;},file);
  await page.keyboard.press('Control+s');
  await settle(page);
  const name=await app.evaluate(()=>__restart.last);
  return name&&path.basename(name);
}
async function fixture(external=false){
  const file=new ExcelJS.Workbook(),s=file.addWorksheet('원장');
  s.getCell('A1').value=external?'타 프로그램 수정':'고객번호';
  s.getCell('A2').value='000039';s.getCell('A2').note='한글 메모 📌';
  s.getCell('B2').value=1023;s.getCell('C2').value={formula:'B2*3',result:3069};
  s.getCell('A1').font={bold:true};
  await file.xlsx.writeFile(original);
}
try{
  await fixture();await launch([original]);
  check('opened disk workbook starts clean',!await page.evaluate(()=>sheetStudio.isDirty()));
  await enter(page,'B2','1137');await enter(page,'D4','미저장 😀');
  await page.locator('.sheetbar [data-action="add-sheet"]').click();
  await enter(page,'B3','보고서');
  await enter(page,'C3',"='원장'!B2*4");
  await settle(page);await saved();
  check('second sheet cross reference before exit',await page.evaluate(()=>sheetStudio.evaluateAsync('C3'))===4548);
  const before=await book();
  await end(true);
  await fixture(true);
  const external=await fs.readFile(original);
  await launch();await assertBlankStart(page);await recoverPrevious(page);await settle(page);
  const after=await book();
  check('two sheets restored after exit without close handler',after.sheets.length===2&&after.sheets[0].cells.D4?.raw==='미저장 😀'&&after.sheets[1].cells.B3?.raw==='보고서');
  check('formula, note, leading zeros and formatting survive',after.sheets[0].cells.A2?.raw==="'000039"&&after.sheets[0].cells.A2?.note===before.sheets[0].cells.A2.note&&!!before.sheets[0].cells.A2.note&&after.sheets[0].cells.C2?.raw==='=B2*3'&&after.sheets[0].cells.A1?.style?.bold&&after.sheets[1].cells.C3?.raw===before.sheets[1].cells.C3.raw);
  check('recovery still marked unsaved',await page.evaluate(()=>sheetStudio.isDirty()));
  await save(original);
  check('external writes while app was stopped stay intact',(await fs.readFile(original)).equals(external)&&await page.evaluate(()=>sheetStudio.isDirty()));
  const oldName=(await book()).name;
  await page.locator('#book-title').fill('취소된 제목');await page.locator('#book-title').press('Escape');
  check('Escape cancels title edit',(await book()).name===oldName&&await page.inputValue('#book-title')===oldName);
  await page.locator('#book-title').fill('다시 편집한 문서');
  const suggested=await save(copy);
  check('Ctrl+S uses pending workbook title',suggested==='다시 편집한 문서.xlsx'&&(await book()).name==='다시 편집한 문서',suggested);
  const readBack=new ExcelJS.Workbook();await readBack.xlsx.readFile(copy);
  check('independent ExcelJS read after recovery',readBack.worksheets.length===2&&readBack.worksheets[0].getCell('A2').value==='000039'&&readBack.worksheets[0].getCell('B2').value===1137&&readBack.worksheets[0].getCell('C2').result===3411&&readBack.worksheets[1].getCell('C3').result===4548);
  await page.locator('#sheet-list button').first().click();await settle(page);
  await enter(page,'B4','수정 후 취소');await page.keyboard.press('Control+z');await settle(page);
  check('recovered undo returns to file save point',!await page.evaluate(()=>sheetStudio.isDirty())&&!(await book()).sheets[0].cells.B4?.raw);
  await page.keyboard.press('Control+y');await settle(page);
  check('recovered redo marks unsaved',await page.evaluate(()=>sheetStudio.isDirty())&&(await book()).sheets[0].cells.B4?.raw==='수정 후 취소');
  await navigate(page,'B5');await page.keyboard.press('F2');await page.fill('#editor','종료 직전 한글');
  await end(false);
  await launch();await assertBlankStart(page);await recoverPrevious(page);
  check('normal exit commits an active cell draft',(await book()).sheets[0].cells.B5?.raw==='종료 직전 한글');
  await page.locator('#book-title').fill('종료 직전 문서 이름');
  await end(false);
  await launch();await assertBlankStart(page);await recoverPrevious(page);
  check('normal exit preserves pending title',(await book()).name==='종료 직전 문서 이름',(await book()).name);
  await saved();
  await page.locator('#sheet-list button').first().click();
  await enter(page,'D9','기존 메모');
  await saved();
  await navigate(page,'D9');await page.keyboard.press('F2');await page.fill('#editor','확정하지 않은 값 😀');
  await end(true);
  await launch();await assertBlankStart(page);
  check('recovery entry points visible on blank startup',await page.isVisible('#restore-previous')&&await page.isVisible('#restore-entry'));
  await page.click('#restore-entry');
  check('unrelated workbook cannot receive a pending input',await page.isDisabled('.entry-recovery .primary')&&await page.inputValue('#draft-text')==='확정하지 않은 값 😀');
  await page.keyboard.press('Escape');
  await page.click('#restore-previous');await page.getByRole('button',{name:'복구',exact:true}).click();
  await settle(page);
  check('recovery never overwrites a cell with its unconfirmed draft',(await book()).sheets[0].cells.D9?.raw==='기존 메모');
  await page.click('#restore-entry');await page.getByRole('button',{name:'편집 계속',exact:true}).click();
  check('explicit resume restores text in the right editor',await page.inputValue('#editor')==='확정하지 않은 값 😀'&&await page.inputValue('#name-box')==='D9');
  await page.press('#editor','Enter');await saved();
  check('confirm draft then clear its recovery record',(await book()).sheets[0].cells.D9?.raw==='확정하지 않은 값 😀'&&!await page.isVisible('#restore-entry'));
  await navigate(page,'D9');await page.keyboard.press('F2');await page.fill('#editor','버릴 메모');await page.press('#editor','Escape');
  await end(true);
  await launch();await assertBlankStart(page);
  check('canceled draft stays discarded',!await page.isVisible('#restore-entry'));
  await recoverPrevious(page);
  check('committed draft survives a second restart',(await book()).sheets[0].cells.D9?.raw==='확정하지 않은 값 😀');
  await end(false);check('no renderer/native errors',!errors.length,errors.join(' / '));
  assert.ok(checks.every(c=>c.ok),'A restart check failed');
} finally {
  if(app)await app.evaluate(({app},profile)=>{if(app.getPath('userData')===profile)setTimeout(()=>app.exit(0),5);},profile).catch(()=>{});
  await fs.writeFile(path.join(results,tag+'.json'),JSON.stringify({version,launches,checks,errors},null,2));
  await fs.rm(temp,{force:true,recursive:true,maxRetries:6,retryDelay:250}).catch(e=>console.warn(e.message));
}
