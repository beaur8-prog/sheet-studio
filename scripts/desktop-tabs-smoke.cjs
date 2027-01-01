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
    page.setDefaultTimeout(20000);
    const errors=[];
    page.on('pageerror',e=>console.error(e.message)||errors.push(e.message));
    const click=selector=>page.locator(selector).click();
    const action=name=>click('#ribbon [data-action="'+name+'"]');
    const snap=name=>page.screenshot({path:path.join(root,'test-results',name+'.png')});
    await page.waitForSelector('.cell');
    await page.evaluate(()=>document.fonts.ready);
    await fs.mkdir(path.join(root,'test-results'),{recursive:true});
    const tab=name=>click('[data-tab="'+name+'"]');
    const close=()=>page.keyboard.press('Escape');
    const go=async addr=>{await page.fill('#name-box',addr);await page.press('#name-box','Enter');};
    const enter=async(addr,value)=>{await go(addr);await page.keyboard.press('F2');await page.fill('#editor',value);await page.press('#editor','Enter');};
    const dataAt=key=>page.evaluate(key=>sheetStudio.getCell(key),key);
    await app.evaluate(({BrowserWindow,dialog},dest)=>{
      const w=BrowserWindow.getAllWindows()[0];
      if(w.isMaximized())w.unmaximize();
      dialog.showSaveDialog=async()=>({canceled:false,filePath:dest});
      dialog.showOpenDialog=async(_,opts)=>{globalThis.openOptions=opts;return {canceled:true,filePaths:[]};};
    },dest);
    const overflow=[];
    for(const width of [1000,1121,1281,1440]){
      await app.evaluate(({BrowserWindow},width)=>BrowserWindow.getAllWindows()[0].setContentSize(width,710),width);
      await page.waitForFunction(w=>Math.abs(innerWidth-w)<4,width,{timeout:30000});
      const stats=await page.evaluate(()=>{
        const ribbon=document.querySelector('#ribbon');
        return [...document.querySelectorAll('.tab:not(.tab-file)')].map(el=>{
          el.click();
          return [el.dataset.tab,ribbon.scrollWidth-ribbon.clientWidth,ribbon.scrollHeight-ribbon.clientHeight,
            [...ribbon.querySelectorAll('button')].filter(b=>b.scrollHeight-b.clientHeight>2 && b.clientHeight>0).map(b=>b.dataset.action)];
        });
      });
      console.log(width,JSON.stringify(stats));
      for(const [name,w,h] of stats)if(w>1||h>1)overflow.push([width,name,w,h]);
      if(width===1440||width===1000){
        for(const name of ['삽입','페이지 레이아웃','수식','데이터','검토','보기','개발 도구','도움말']){
          await tab(name);
          await page.screenshot({path:path.join(root,'test-results','tab-'+width+'-'+name+'.png'),clip:{x:0,y:0,width,height:192},scale:'css'});
        }
      }
    }
    await action('ribbon-help');await page.waitForSelector('.about-list');await close();
    await tab('보기');
    for (const [id,selector] of [['toggle-formula-bar','.formula-bar'],['toggle-headings','#headings']]){
      await action(id);assert.ok(await page.locator(selector).isHidden());
      await action(id);assert.ok(await page.locator(selector).isVisible());
    }
    await action('zoom-dialog');await page.fill('#prompt-value','120');await page.press('#prompt-value','Enter');
    assert.equal(await page.locator('#zoom-label').innerText(),'120%');
    await action('zoom-reset');
    await tab('페이지 레이아웃');
    await action('print-margins');await page.waitForSelector('#ps-margin-top');await close();
    await action('print-titles');await page.waitForSelector('#ps-repeat-rows');await close();
    await action('orientation-menu');await click('.menu [data-action=landscape]');
    await action('paper-menu');await click('.menu [data-action="paper:8"]');
    await go('A1:D8');await action('area-menu');await click('.menu [data-action=set-area]');
    await page.selectOption('[data-scale=fitWidth]','2');
    await action('print-grid');await action('page-setup');
    assert.equal(await page.inputValue('#ps-paper'),'8');
    assert.equal(await page.inputValue('#ps-orientation'),'landscape');
    assert.equal(await page.inputValue('#ps-fit-width'),'2');
    assert.equal(await page.inputValue('#ps-areas'),'A1:D8');
    assert.ok(await page.isChecked('#ps-grid-lines'));await close();
    console.log('Page setup, view and zoom OK');
    await go('A6');await action('break-menu');await click('.menu [data-action=break-insert]');
    assert.match(await page.evaluate(()=>sheetStudio.getWorkbook().sheets[0].xlsxFeatures.rowBreaks),/id="5"/);
    await action('break-menu');await click('.menu [data-action=break-remove]');
    assert.equal(await page.evaluate(()=>sheetStudio.getWorkbook().sheets[0].xlsxFeatures.rowBreaks),undefined);
    await tab('수식');
    await go('A1');
    for(const c of ['재무','논리','텍스트','날짜·시간','찾기·참조','수학·삼각']){
      await action('category:'+c);
      assert.equal(await page.inputValue('#function-category'),c);
      assert.ok(await page.locator('[data-function-index]').count());
      if(c==='논리'){
        await page.fill('#function-search','IF');await click('[data-function-insert]');
        assert.match(await page.inputValue('#editor'),/^=IF\(/);
      }
      await close();
    }
    await action('define-name');await page.waitForSelector('#name-label');await close();
    await enter('A1','10');await enter('B1','=A1*2');await go('B1');
    await action('precedents');await click('[data-choice="0"]');await go('B1');
    await action('evaluate-formula');await page.waitForSelector('.formula-source');await close();
    console.log('Function categories and formula tools OK');
    await tab('검토');await action('note');await page.fill('#prompt-value','검토 필요');await page.press('#prompt-value','Control+Enter');
    await go('A2');await action('next-note');await page.waitForSelector('.note-text');await close();
    assert.equal((await dataAt('B1')).note,'검토 필요');
    await action('remove-note');assert.ok(!(await dataAt('B1')).note);
    await tab('데이터');await enter('A3','서울,한국');await go('A3');await action('split-column');
    await click('[data-modal-button="0"]');assert.equal((await dataAt('B3')).raw,'한국');
    await enter('A3','부산,수정');await go('A3');await action('split-column');await click('[data-modal-button="0"]');
    assert.equal((await dataAt('B3')).raw,'한국');await close();
    await action('open-text');await page.waitForFunction(()=>!document.querySelector('.workbook-busy'));
    assert.deepEqual(await app.evaluate(()=>globalThis.openOptions.filters[0].extensions),['csv','tsv']);
    console.log('Review, CSV and text splitting OK');
    await tab('삽입');assert.equal(await page.locator('.tool-tray button').count(),10);
    await go('D7');await action('picture');
    await page.locator('#picture-file').setInputFiles(path.join(root,'test-results','tab-1000-삽입.png'));
    await click('[data-modal-button="0"]');
    await page.waitForSelector('.xlsx-image');
    await action('print-headers');await page.waitForSelector('#ps-header-center');await close();
    await go('D4');await action('cell-link');await page.fill('#link-label','링크');await page.fill('#link-url','https://example.com');
    await click('[data-modal-button="0"]');
    await enter('A5','월');await enter('B5','합계');await enter('A6','1월');await enter('B6','5');await enter('A7','2월');await enter('B7','9');
    await go('A5:B7');await action('chart-pie');
    await page.waitForFunction(()=>sheetStudio.getWorkbook().sheets[0].charts.some(c=>c.type==='pie'));
    await page.keyboard.press('Control+s');
    await page.waitForFunction(()=>!sheetStudio.isDirty(),null,{timeout:90000});
    const wb=new ExcelJS.Workbook();await wb.xlsx.readFile(dest);
    const ws=wb.worksheets[0];
    const zip=await require('jszip').loadAsync(await fs.readFile(dest));
    assert.ok(Object.keys(zip.files).some(f=>f.endsWith('/picture.png')));
    const chartFile=Object.keys(zip.files).find(f=>/^xl\/charts\/[^/]+\.xml$/.test(f));
    assert.match(await zip.file(chartFile).async('string'),/<c:pieChart>/);
    const drawing=Object.keys(zip.files).find(f=>/^xl\/drawings\/[^/]+\.xml$/.test(f));
    assert.match(await zip.file(drawing).async('string'),/<xdr:pic>/);
    assert.equal(ws.getCell('D4').hyperlink,'https://example.com');
    assert.equal(ws.getCell('B3').value,'한국');
    assert.equal(ws.getCell('B1').result,20);
    assert.equal(ws.pageSetup.orientation,'landscape');
    console.log('XLSX hyperlink, formulas, columns, page layout and chart OK');
    assert.deepEqual(errors,[]);assert.deepEqual(overflow,[]);
  }finally {await app.close();}
}
test().catch(e=>{console.error(e);process.exitCode=1;});
