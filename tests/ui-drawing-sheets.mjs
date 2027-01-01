import {desktopLaunch} from './electron-launch.mjs';
import {_electron} from 'playwright';
import assert from 'node:assert/strict';
import fs from 'node:fs/promises';
import path from 'node:path';
import platform from '../scripts/platform.cjs';
import {chartsheetBook} from './fixtures/sheet-kinds.mjs';
import {drawingFixture} from './fixtures/drawings.mjs';
import {writeSpreadsheet,readSpreadsheet} from '../src/io.mjs';
const root=path.resolve(import.meta.dirname,'..'),dataDir=path.join(root,'.package','drawing-sheets-'+Date.now()),env={...process.env,SHEET_STUDIO_DATA:dataDir};delete env.ELECTRON_RUN_AS_NODE;
const app=await _electron.launch(desktopLaunch(root,env)),page=await app.firstWindow(),errors=[];page.on('pageerror',error=>errors.push(error.message));page.setDefaultTimeout(15000);await page.setViewportSize({width:1280,height:900});
const settle=async()=>{await page.locator('.workbook-busy').waitFor({state:'detached'});await page.evaluate(()=>sheetStudio.whenIdle());await page.evaluate(()=>new Promise(r=>requestAnimationFrame(()=>requestAnimationFrame(r))));};
const load=async(name,bytes)=>{await page.locator('#file-input').setInputFiles({name:name+'.xlsx',mimeType:'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',buffer:Buffer.from(bytes)});await page.waitForFunction(name=>sheetStudio.getWorkbook().name===name,name);await settle();};
const act=async name=>{await page.locator(`[data-action="${name}"]`).first().click();await settle();};
const edit=async(ref,raw)=>{await page.locator('#name-box').fill(ref);await page.locator('#name-box').press('Enter');await page.keyboard.press('F2');await page.locator('#editor').fill(raw);await page.locator('#editor').press('Enter');await settle();};
let sequence=0;async function roundtrip(){const file=path.join(dataDir,'result-'+ ++sequence+'.xlsx');await app.evaluate(({dialog},file)=>{dialog.showSaveDialog=async()=>({canceled:false,filePath:file});},file);await act('save');await page.waitForFunction(()=>document.querySelector('.toast')?.textContent.includes('파일을 저장했습니다.'));await page.locator('#file-input').setInputFiles(file);await settle();return readSpreadsheet(await fs.readFile(file),'output.xlsx');}
const tab=name=>page.locator('#sheet-list').getByRole('button',{name,exact:true});
try{
  await fs.mkdir(path.join(root,'test-results'),{recursive:true});await page.locator('.cell').first().waitFor();await load('dashboard',(await writeSpreadsheet(chartsheetBook())).data);assert.equal(await page.locator('#cells .cell').count(),0);assert.equal(await page.locator('.chart-point').count(),2);assert.equal(await tab('Source').count(),0);assert.equal(await page.locator('#formula').getAttribute('readonly'),'');
  await page.locator('#grid').focus();await page.keyboard.press('F2');await settle();assert.equal(await page.evaluate(()=>Object.keys(sheetStudio.getWorkbook().sheets[0].cells).length),0);await page.locator('[data-edit-chart]').click();await page.locator('#chart-title').fill('수정한 대시보드');await page.getByRole('button',{name:'적용',exact:true}).click();await settle();assert.equal(await page.locator('.chart-card h3').textContent(),'수정한 대시보드');
  await tab('Tail').click();await settle();assert.equal(await page.evaluate(()=>sheetStudio.evaluateAsync('A1')),20);await tab('Dashboard').click({button:'right'});await act('unhide-sheet');await page.getByRole('dialog').getByRole('button',{name:'표시',exact:true}).click();await settle();await edit('B2','30');await tab('Source').click({button:'right'});await act('hide-sheet');assert.equal(await tab('Source').count(),0);assert.match((await page.locator('.chart-point title').allTextContents()).join(' '),/30/);
  let book=await roundtrip();assert.equal(book.sheets[0].kind,'chart');assert.equal(book.sheets[0].charts[0].title,'수정한 대시보드');assert.equal(book.sheets[1].state,'hidden');assert.equal(book.sheets[1].cells.B2.raw,'30');assert.equal(await page.locator('.chart-point').count(),2);await page.screenshot({path:path.join(root,'test-results/chart-sheet.png')});
  await load('pictures',await drawingFixture());assert.equal(await page.locator('.xlsx-image').count(),1);await page.waitForFunction(()=>document.querySelector('.xlsx-image')?.complete&&document.querySelector('.xlsx-image').naturalWidth>0);assert.match(await page.locator('#drawing-status').textContent(),/1개/);await edit('A2','42');book=await roundtrip();assert.equal(book.sheets[0].cells.A2.raw,'42');assert.equal(book.sheets[0].xlsxDrawings[0].anchors.length,2);assert.equal(await page.locator('.xlsx-image').count(),1);assert.match(await page.locator('#drawing-status').textContent(),/1개/);await page.screenshot({path:path.join(root,'test-results/preserved-images.png')});
  assert.deepEqual(errors,[]);console.log('PASS: actual chart-sheet preview/settings/cell guards, hidden sheet show/edit/hide, names, XLSX reopen, raster image preview and unsupported shape preservation');
}catch(error){await fs.mkdir(path.join(root,'test-results'),{recursive:true});await page.screenshot({path:path.join(root,'test-results/drawing-sheets-failure.png')});throw error;}
finally{await app.close();await fs.rm(dataDir,{recursive:true,force:true});}
