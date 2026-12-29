import {chromium} from 'playwright';
import assert from 'node:assert/strict';
import fs from 'node:fs/promises';
import path from 'node:path';
import http from 'node:http';
import {createWorkbook} from '../src/engine.mjs';

const root=path.resolve(import.meta.dirname,'..'),dist=path.join(root,'dist'),baseline=process.argv.includes('--baseline'),compare=process.argv.includes('--compare');
const output=path.join(root,'test-results/android-adaptive-menu',baseline?'before':'after');
const mime={'.html':'text/html','.js':'text/javascript','.css':'text/css','.json':'application/json','.svg':'image/svg+xml','.wasm':'application/wasm'};
const server=http.createServer(async(req,res)=>{try{const file=path.resolve(dist,decodeURIComponent((req.url||'/').split('?')[0]==='/'?'/index.html':req.url.split('?')[0]).slice(1));if(!file.startsWith(dist+path.sep))throw Error();res.setHeader('Content-Type',mime[path.extname(file)]||'application/octet-stream');res.end(await fs.readFile(file));}catch{res.statusCode=404;res.end();}});
await new Promise(r=>server.listen(0,'127.0.0.1',r));
const browser=await chromium.launch({channel:'chrome',headless:true}),url='http://127.0.0.1:'+server.address().port,errors=[],metrics={};let context,page;
const book=createWorkbook();book.name='Responsive QA';book.sheets[0].cells={A1:{raw:'10'},B1:{raw:'20'},A2:{raw:'=SUM(A1:B1)'},C3:{raw:'Keep selection'}};
const idle=async()=>{await page.evaluate(()=>sheetStudio.whenIdle());await page.evaluate(()=>new Promise(r=>requestAnimationFrame(()=>requestAnimationFrame(r))));};
async function boot({android=true,tablet=false,preference='auto',platform='Windows',width=390,height=844}={}){
 await context?.close();
 const ua=android?'Mozilla/5.0 (Linux; Android 14) AppleWebKit/537.36 Chrome/142.0.0.0 '+(tablet?'':'Mobile ')+'Safari/537.36':`Mozilla/5.0 (${platform==='Mac'?'Macintosh; Intel Mac OS X 14_0':platform==='Linux'?'X11; Linux x86_64':'Windows NT 10.0; Win64; x64'}) AppleWebKit/537.36 Chrome/142.0.0.0 Safari/537.36`;
 context=await browser.newContext({viewport:{width,height},screen:tablet?{width:1280,height:800}:{width,height},hasTouch:android,isMobile:android&&!tablet,userAgent:ua});
 await context.addInitScript(({tablet,preference})=>{window.__studioHostConfig={studio:'sheet',tablet};localStorage.setItem('sheet-studio.android-editor-layout',preference);Object.defineProperty(navigator,'clipboard',{configurable:true,value:{writeText:async()=>{},readText:async()=>''}});},{tablet,preference});
 page=await context.newPage();page.setDefaultTimeout(10000);page.on('pageerror',e=>errors.push(e.message));await page.goto(url);await page.waitForFunction(()=>!!window.sheetStudio);await idle();
 await page.locator('#file-input').setInputFiles({name:'responsive.sheet.json',mimeType:'application/json',buffer:Buffer.from(JSON.stringify(book))});await page.waitForFunction(()=>sheetStudio.getWorkbook().name==='Responsive QA');await idle();
 await page.addStyleTag({content:'.toast{visibility:hidden!important}'});await page.evaluate(()=>document.fonts.ready);
 if(!android){await page.waitForFunction(()=>document.querySelector('#save-state').textContent==='이 기기에 저장됨');await page.locator('#app-version').evaluate(el=>el.textContent='v0.7.53');await idle();}
}
const snapshot=()=>page.evaluate(()=>JSON.stringify({book:sheetStudio.getWorkbook(),selection:sheetStudio.getSelection(),history:sheetStudio.historyStats(),dirty:sheetStudio.isDirty()}));
async function measure(name){
 metrics[name]=await page.evaluate(()=>{
  const root=document.querySelector('#app'),desktop=!document.body.classList.contains('sheet-android')||document.body.classList.contains('android-desktop-editor'),header=document.querySelector(desktop?'.titlebar':'.android-header'),grid=document.querySelector('#grid-shell'),ribbon=document.querySelector('#ribbon');
  return {layout:desktop?'desktop':'touch',width:root.clientWidth,height:root.clientHeight,gridHeight:grid.clientHeight,headerOverflow:Math.max(0,header.scrollWidth-header.clientWidth),appOverflow:Math.max(0,root.scrollWidth-root.clientWidth),ribbonVisible:!!ribbon.getClientRects().length};
 });
 await page.screenshot({path:path.join(output,name+'.png'),animations:'disabled',mask:name.startsWith('desktop-')?[page.locator('.app-version')]:[]});return metrics[name];
}
async function resize(width,height){await page.setViewportSize({width,height});await idle();}
try{
 await fs.mkdir(output,{recursive:true});
 for(const platform of ['Windows','Mac','Linux']){
  await boot({android:false,platform,width:1280,height:800});const name='desktop-'+platform.toLowerCase();await measure(name);
  assert.equal(await page.locator('.android-header').count(),0);assert.equal(await page.locator('.android-ribbon-pager').count(),0);
  if(compare)assert.ok((await fs.readFile(path.join(output,name+'.png'))).equals(await fs.readFile(path.join(root,'test-results/android-adaptive-menu/before',name+'.png'))),platform+' desktop pixels changed; compare the saved before/after PNGs');
 }
 await boot({tablet:true,preference:'desktop',width:1280,height:800});const original=await snapshot();
 for(const [width,height] of [[1280,800],[600,800],[420,800],[320,800],[600,340]]){
  await resize(width,height);const value=await measure(`tablet-${width}x${height}`);
  if(!baseline){assert.equal(value.layout,'desktop');assert.equal(value.headerOverflow,0);assert.equal(value.appOverflow,0);if(height===340)assert.ok(value.gridHeight>=200);assert.equal(await snapshot(),original);}
 }
 for(const [width,height] of [[390,844],[320,740],[740,360]]){
  await boot({width:390,height:844});await resize(width,height);const original=await snapshot(),value=await measure(`phone-${width}x${height}`);
  if(!baseline){assert.equal(value.layout,'touch');assert.equal(value.headerOverflow,0);assert.equal(value.appOverflow,0);assert.equal(await snapshot(),original);}
 }
 if(!baseline){
  // Auto tablet detection and split windows retain the same command set.
  await boot({tablet:true,width:1280,height:800});assert.equal(await page.locator('.titlebar').isVisible(),true);
  await resize(420,800);const rangeBook=await page.evaluate(()=>JSON.stringify({book:sheetStudio.getWorkbook(),history:sheetStudio.historyStats(),dirty:sheetStudio.isDirty()}));
  await page.locator('.android-desktop-more').tap();assert.equal(await page.getByRole('button',{name:'범위 선택',exact:true}).count(),1,'tablet PC menus must keep touch range selection reachable');await page.getByRole('button',{name:'범위 선택',exact:true}).tap();await idle();
  const handle=await page.locator('[data-range-handle=end]').boundingBox();assert.ok(handle,'explicit tablet touch range handles must remain visible');const target=await page.locator('#android-cell-2-1').boundingBox(),touch=await context.newCDPSession(page);
  await touch.send('Input.dispatchTouchEvent',{type:'touchStart',touchPoints:[{x:handle.x+handle.width/2,y:handle.y+handle.height/2,id:0}]});await touch.send('Input.dispatchTouchEvent',{type:'touchMove',touchPoints:[{x:target.x+target.width/2,y:target.y+target.height/2,id:0}]});await page.waitForTimeout(60);await touch.send('Input.dispatchTouchEvent',{type:'touchEnd',touchPoints:[]});await idle();assert.equal(await page.evaluate(()=>sheetStudio.getSelection().r2),2);assert.equal(await page.evaluate(()=>sheetStudio.getSelection().c2),1);assert.equal(await page.evaluate(()=>JSON.stringify({book:sheetStudio.getWorkbook(),history:sheetStudio.historyStats(),dirty:sheetStudio.isDirty()})),rangeBook);await page.evaluate(()=>sheetStudio.select(0,0));
  console.log('PASS tablet touch range: explicit PC-menu selection handles and real touch drag preserve book/history');
  const names=()=>page.locator('.tabs .tab').evaluateAll(els=>els.filter(el=>getComputedStyle(el).display!=='none').map(el=>el.textContent));
  const originalTabs=await names(),original=await snapshot();
  for(const width of [600,420,320]){
   await resize(width,800);assert.deepEqual(await names(),originalTabs);
   for(const tab of ['홈','삽입','수식','데이터','검토','보기','도움말']){
    await page.locator(`[data-tab="${tab}"]`).click();await idle();assert.equal(await page.locator('#ribbon').evaluate(el=>el.scrollLeft),0);
    const next=page.getByRole('button',{name:'다음 도구 그룹',exact:true}),prev=page.getByRole('button',{name:'이전 도구 그룹',exact:true});
    for(let i=0;i<40&&await next.isVisible()&&!await next.isDisabled();i++){await next.click();await idle();}
    if(await next.isVisible())assert.equal(await next.isDisabled(),true,`${width} ${tab} last group unreachable`);
    for(let i=0;i<40&&await prev.isVisible()&&!await prev.isDisabled();i++){await prev.click();await idle();}
    assert.ok(await page.locator('#ribbon').evaluate(el=>el.scrollLeft)<=1);
    assert.equal(await page.locator('#ribbon').evaluate(el=>Math.max(0,el.scrollHeight-el.clientHeight)),0,`${width} ${tab} vertical ribbon clipping`);
   }
   assert.equal(await snapshot(),original);
  }
  console.log('PASS tablet auto/split windows: all existing tabs and groups reachable; tab reset, no vertical clipping or document/history changes');
  await page.locator('[data-tab="홈"]').click();await idle();
  const family=page.locator('#font-family');await family.evaluate(el=>{el.focus();el.value='Arial';});
  await page.getByRole('button',{name:'다음 도구 그룹',exact:true}).click();await idle();assert.equal(await family.inputValue(),'Arial');assert.equal(await family.evaluate(el=>document.activeElement===el),true);assert.equal(await snapshot(),original);
  await resize(600,340);await page.waitForFunction(()=>document.body.classList.contains('android-short-window'));
  assert.equal(await page.locator('#ribbon').isVisible(),true,'focused ribbon input should stay open temporarily');
  await page.locator('#grid').click({position:{x:120,y:180}});await idle();assert.equal(await page.locator('#ribbon').isVisible(),false);
  await page.locator('[data-tab="홈"]').click();await idle();assert.equal(await page.locator('#ribbon').isVisible(),true);assert.equal(await page.evaluate(()=>document.body.classList.contains('android-ribbon-temporary')),true);
  const height=await page.locator('#grid-shell').evaluate(el=>el.clientHeight);await page.getByRole('button',{name:'다음 도구 그룹',exact:true}).click();assert.equal(await page.locator('#grid-shell').evaluate(el=>el.clientHeight),height);
  await page.getByRole('button',{name:'리본 메뉴 고정',exact:true}).click();assert.equal(await page.evaluate(()=>document.body.classList.contains('android-ribbon-temporary')),false);
  await page.keyboard.press('Control+F1');await idle();assert.equal(await page.locator('#ribbon').isVisible(),false);assert.ok(await page.locator('#grid-shell').evaluate(el=>el.clientHeight)>=200);
  await resize(600,800);assert.equal(await page.locator('#ribbon').isVisible(),true);
  console.log('PASS short tablet ribbon: focused controls, temporary group paging, pin/fold, Ctrl+F1 and independent full-height preference');
  // A draft and its caret live in the same input across visual viewport changes.
  await boot();await page.locator('#android-cell-0-0').tap();await page.locator('#formula').fill('12345');
  await page.locator('#formula').evaluate(el=>{window.__draftInput=el;el.setSelectionRange(2,2);});const draft=await snapshot();
  const keyboard=height=>page.evaluate(height=>{Object.defineProperty(visualViewport,'height',{configurable:true,value:height});visualViewport.dispatchEvent(new Event('resize'));},height);
  await keyboard(300);await page.waitForFunction(()=>document.body.classList.contains('android-short-window'));await idle();
  assert.equal(await page.locator('.android-entry-tools').isVisible(),false);assert.equal(await page.locator('#formula').inputValue(),'12345');assert.equal(await page.locator('#formula').evaluate(el=>el===__draftInput&&document.activeElement===el&&el.selectionStart===2),true);assert.equal(await snapshot(),draft);
  await page.locator('.android-entry-toggle').click();await idle();assert.equal(await page.locator('.android-entry-tools').isVisible(),true);assert.equal(await page.locator('#formula').evaluate(el=>el===__draftInput&&document.activeElement===el),true);
  await page.locator('.android-entry-toggle').click();await idle();await measure('phone-keyboard-390x300');
  await keyboard(844);await idle();assert.equal(await page.locator('.android-entry-tools').isVisible(),true);assert.equal(await page.locator('#formula').inputValue(),'12345');
  await page.locator('#formula').press('Enter');await idle();assert.equal(await page.evaluate(()=>sheetStudio.getCell('A1').raw),'12345');assert.equal(await page.locator('#formula').evaluate(el=>el===__draftInput&&document.activeElement===el),true);
  const committed=await snapshot();await page.locator('#formula').dispatchEvent('compositionstart',{data:''});await page.locator('#formula').fill('한글');await keyboard(300);await idle();assert.equal(await page.locator('#formula').inputValue(),'한글');assert.equal(await page.locator('#formula').evaluate(el=>el===__draftInput&&document.activeElement===el),true);assert.equal(await snapshot(),committed);await page.locator('#formula').dispatchEvent('compositionend',{data:'한글'});await page.keyboard.press('Escape');await idle();assert.equal(await snapshot(),committed);
  console.log('PASS phone keyboard: automatic folding, manual formula tools, caret/draft/input identity and continued Enter input retained');
 }
 assert.deepEqual(errors,[]);await fs.writeFile(path.join(output,'metrics.json'),JSON.stringify(metrics,null,2)+'\n');console.log(JSON.stringify(metrics));
}catch(error){await page?.screenshot({path:path.join(output,'failure.png')});throw error;}finally{await context?.close();await browser.close();await new Promise(r=>server.close(r));}
