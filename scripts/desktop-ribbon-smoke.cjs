'use strict';
// Local Windows integration check. Never use the user's profile or a real save dialog.
const { _electron } = require('playwright');
const assert = require('node:assert/strict');
const fs = require('node:fs/promises');
const path = require('node:path');
const ExcelJS = require('exceljs');
const root = path.resolve(__dirname,'..');
async function test() {
  const data = await fs.mkdtemp(path.join(root,'.package','ribbon-'));
  const dest = path.join(data,'roundtrip.xlsx');
  const executablePath = process.env.SHEET_STUDIO_EXECUTABLE || require('electron');
  const env = {...process.env, SHEET_STUDIO_DATA:data};
  delete env.ELECTRON_RUN_AS_NODE;
  const app = await _electron.launch({executablePath, args:process.env.SHEET_STUDIO_EXECUTABLE?[]:[root],env,timeout:120000});
  try {
    const page=await app.firstWindow({timeout:90000});
    page.setDefaultTimeout(60000);
    const errors=[];
    page.on('pageerror',e=>errors.push(e.message));
    const click=selector=>page.locator(selector).click();
    const action=name=>click('#ribbon [data-action="'+name+'"]');
    const snap=name=>page.screenshot({path:path.join(root,'test-results',name+'.png')});
    await page.waitForSelector('.cell');
    await page.evaluate(()=>document.fonts.ready);
    assert.equal(await page.locator('.tabs [data-action="save"]').count(),0);
    assert.equal(await page.locator('.quick #save').count(),1);
    await click('.quick [data-action="quick-menu"]');
    await page.waitForSelector('.menu [data-action="print"]');
    await page.keyboard.press('Escape');
    await snap('studio-home');
    await app.evaluate(({BrowserWindow,dialog},dest)=>{
      const w=BrowserWindow.getAllWindows()[0];
      if(w.isMaximized())w.unmaximize();
      dialog.showSaveDialog=async(_,opts)=>{
        globalThis.dialogOptions=opts;
        return {canceled:false,filePath:dest};
      };
    },dest);
    const overflow=[];
    for(const width of [1000,1031,1100,1211,1261,1280,1366,1421,1536]){
      await app.evaluate(({BrowserWindow},width)=>BrowserWindow.getAllWindows()[0].setContentSize(width,710),width);
      await page.waitForFunction(w=>Math.abs(innerWidth-w)<4,width,{timeout:18000});
      const check=await page.evaluate(()=>['.tabs','#ribbon','.titlebar'].map(s=>{
        const el=document.querySelector(s);
        return [s,el.scrollWidth-el.clientWidth,el.scrollHeight-el.clientHeight];
      }));
      console.log(width,check);
      if(check.some(([,w,h])=>w>1||h>1))overflow.push([width,check]);
      if(width===1000||width===1366)await snap('studio-'+width);
    }
    for (const name of ['삽입','페이지 레이아웃','수식','데이터','검토','보기','개발 도구','도움말','홈']) {
      await click('[data-tab="'+name+'"]');
      assert.ok(await page.locator('#ribbon button').count());
      if(name==='데이터')await snap('studio-data');
    }
    await click('[data-tab="파일"]');
    await snap('studio-file');
    assert.match(await page.locator('.file-screen article button').first().innerText(),/xlsx/);
    await page.keyboard.press('Escape');
    await page.keyboard.press('Control+F1');
    assert.equal(await page.locator('#ribbon').isVisible(),false);
    await page.keyboard.press('Control+F1');
    await click('.search-command');
    await page.locator('.command-search input').fill('글꼴 크기 늘리기');
    await page.keyboard.press('Enter');
    await page.waitForFunction(()=>sheetStudio.getCell('A1')?.style?.fontSize===12);
    await action('vertical-bottom');
    assert.equal(await page.evaluate(()=>sheetStudio.getCell('A1').style.verticalAlign),'bottom');
    await action('insert-menu');
    await page.waitForSelector('.menu [data-action="insert-row"]');
    await page.keyboard.press('Escape');
    await action('dialog-alignment');
    await page.waitForSelector('#format-vertical');
    await page.keyboard.press('Escape');
    for(const [address,value] of [['A1','21'],['B1','=A1*2']]){
      await page.fill('#name-box',address);
      await page.press('#name-box','Enter');
      await page.keyboard.press('F2');
      await page.fill('#editor',value);
      await page.press('#editor','Enter');
    }
    await page.waitForFunction(()=>sheetStudio.evaluate('B1')===42);
    await page.keyboard.press('Control+s');
    await page.waitForFunction(()=>!sheetStudio.isDirty());
    const opts=await app.evaluate(()=>globalThis.dialogOptions);
    assert.match(opts.defaultPath,/\.xlsx$/i);
    assert.equal(opts.filters[0].extensions[0],'xlsx');
    const wb=new ExcelJS.Workbook();
    await wb.xlsx.readFile(dest);
    const ws=wb.worksheets[0];
    assert.equal(ws.getCell('A1').value,21);
    assert.equal(ws.getCell('B1').formula,'A1*2');
    assert.equal(ws.getCell('A1').alignment.vertical,'bottom');
    assert.equal(ws.getCell('B1').result,42);
    await app.evaluate(({dialog})=>{
      globalThis.dialogOptions=null;
      dialog.showSaveDialog=async(_,opts)=>{
        globalThis.dialogOptions=opts;
        return {canceled:true};
      };
    });
    await click('[data-tab="파일"]');
    await click('.file-screen article [data-action="save-xlsx"]');
    await page.waitForFunction(()=>!document.querySelector('.file-screen,.workbook-busy'));
    assert.equal(await app.evaluate(()=>globalThis.dialogOptions?.filters[0].extensions[0]),'xlsx');
    console.log('XLSX verified',path.basename(opts.defaultPath),ws.getCell('B1').value);
    assert.deepEqual(errors,[]);
    assert.deepEqual(overflow,[]);
  } finally {await app.close();}
}
test().catch(e=>{console.error(e);process.exitCode=1;});
