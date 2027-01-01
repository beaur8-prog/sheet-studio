import {desktopSession,results,settle,navigate} from './desktop-session.mjs';
import {createWorkbook} from '../src/engine.mjs';
import fs from 'node:fs/promises';
import path from 'node:path';
import assert from 'node:assert/strict';

const tag=process.env.SHEET_STUDIO_AUDIT_NAME||'reach';
const out=name=>path.join(results,tag+'-'+name);
const session=await desktopSession();
const tests=[],issues=[];
function check(id,ok,context) {
  tests.push(id);
  if(!ok){console.error(id,context);issues.push({id,context});}
}
const sizes=[[600,440],[640,480],[800,480],[984,610],[1280,720],[1440,900]];
try{
 const page=await session.open();
 const fixture=createWorkbook();
 fixture.name='기획안 · 여러 시트가 포함된 통합 문서 '+('한글 2027 '.repeat(9));
 fixture.sheets=Array.from({length:20},(_,i)=>({
   ...createWorkbook().sheets[0],id:'sheet-'+(i+1),name:'2027년 세부 집계 · 가나다라 마바사 '+(i+1),
   cells:{A1:{raw:'지역'},A2:{raw:'서울'},A3:{raw:'부산'},B1:{raw:'금액'},B2:{raw:'502175408.12'},B3:{raw:'803461452.65'}}
 }));
 fixture.activeSheetId='sheet-20';
 await page.locator('#file-input').setInputFiles({name:'long.sheet.json',mimeType:'application/json',buffer:Buffer.from(JSON.stringify(fixture))});
 await page.waitForFunction(()=>sheetStudio.getWorkbook().sheets.length===20);
 await settle(page);
 const hit=async selector=>page.locator(selector).first().evaluate(n=>{
   const r=n.getBoundingClientRect(),t=document.elementFromPoint((r.left+r.right)/2,(r.top+r.bottom)/2);
   return !!(n.clientWidth&&n.clientHeight&&n.contains(t)&&r.left>=-1&&r.top>=-1&&r.right<=innerWidth+1&&r.bottom<=innerHeight+1);
 });
 const a=id=>page.locator('#ribbon [data-action="'+id+'"]').first().click();
 const tab=name=>page.locator('[data-tab="'+name+'"]').click();
 const screenshot=name=>page.screenshot({path:out(name+'.png')});
 const frame=()=>page.evaluate(()=>new Promise(r=>requestAnimationFrame(()=>requestAnimationFrame(r))));
 for(const [width,height] of sizes){
   await page.setViewportSize({width,height});await frame();await tab('홈');
   await navigate(page,'B2:B3');
   check('active sheet in view '+width,await hit('.sheet-tab.active'));
   check('title and save '+width,await hit('#save')&&await hit('#book-title'));
   check('recovery visible '+width,await hit('#save-state'));
   check('status fits '+width,await page.evaluate(()=>{const el=document.querySelector('footer');return el.scrollWidth<=el.clientWidth+1&&el.scrollHeight<=el.clientHeight+2;}));
   check('zoom reachable '+width,await hit('#zoom-label'));
   if(!await hit('#ribbon [data-action=find]')){
      const right=page.locator('[data-ribbon-scroll="1"]');
      check('narrow menu has a scroll button '+width,await right.isVisible());
      if(await right.isVisible()){
        await right.click();await frame();
        check('last ribbon tool accessible '+width,await hit('#ribbon [data-action=find]'));
        await page.locator('[data-ribbon-scroll="-1"]').click();await frame();
        check('first ribbon tool accessible '+width,await hit('#ribbon [data-action=paste]'));
      }
   }
   await screenshot('long-'+width);
   await page.locator('.sheetbar [data-action=sheet-prev]').click();
   await frame();check('previous tab visible '+width,await hit('.sheet-tab.active'));
   await page.locator('.sheetbar [data-action=sheet-next]').click();
   await frame();check('next tab visible '+width,await hit('.sheet-tab.active'));
   await tab('파일');
   check('file panel stays within viewport '+width,await page.evaluate(()=>{const el=document.querySelector('.file-screen');return el.scrollWidth<=el.clientWidth+1;}));
   await page.keyboard.press('Shift+Tab');
   check('file tab wraps backwards '+width,await page.evaluate(()=>document.activeElement.dataset.action==='save-json'));
   await page.keyboard.press('Escape');
   check('file panel restores grid '+width,await page.evaluate(()=>!document.querySelector('#app').inert&&['editor','grid'].includes(document.activeElement.id)));
   await tab('도움말');await a('shortcuts');await frame();
   check('close always reachable '+width,await hit('.modal-actions [data-close]'));
   if(width===984)await screenshot('shortcuts');
   await page.keyboard.press('Escape');
   await tab('페이지 레이아웃');
   const old=await page.evaluate(()=>sheetStudio.getSelection());
   await a('paper-menu');await page.keyboard.press('End');
   check('keyboard menu End '+width,await page.evaluate(()=>document.activeElement.dataset.action==='page-setup'));
   await page.keyboard.press('Home');
   check('keyboard menu Home '+width,await page.evaluate(()=>document.activeElement.dataset.action==='paper:9'));
   await page.keyboard.press('Escape');
   check('menu did not change selection '+width,await page.evaluate(old=>JSON.stringify(sheetStudio.getSelection())===JSON.stringify(old),old));
   await tab('데이터');
   await navigate(page,'A1:B3');await a('filter');await settle(page);
   await page.locator('[data-filter-column]').last().click();
   await page.waitForSelector('.filter-popup');
   const fit=async()=>page.evaluate(()=>{const el=document.querySelector('.filter-popup');if(!el)return true;const r=el.getBoundingClientRect();return r.left>=0&&r.right<=innerWidth+1&&r.top>=0&&r.bottom<=innerHeight+1;});
   check('filter list fits '+width,await fit());
   await page.setViewportSize({width:760,height:460});await frame();
   check('filter list adapts on resize '+width,await fit());
   if(await page.locator('.filter-popup').count())await page.keyboard.press('Escape');
   await a('filter');await settle(page);
 }
 await page.setViewportSize({width:984,height:610});await tab('데이터');
 await navigate(page,'J9');await a('validation');
 await page.selectOption('#dv-type','list');
 await page.fill('#dv-source','XX'.repeat(95)+',짧은 값,마지막');
 await page.getByRole('button',{name:'적용',exact:true}).click();
 await settle(page);await navigate(page,'J9');
 await page.locator('#validation-list-button').click();await page.waitForSelector('.validation-menu');
 await screenshot('validation');
 check('very long validation choices fit',await page.evaluate(()=>{const e=document.querySelector('.validation-menu'),r=e.getBoundingClientRect();return r.left>=0&&r.right<=innerWidth&&r.top>=0&&r.bottom<=innerHeight&&e.scrollWidth<=e.clientWidth+2;}));
 await page.keyboard.press('End');await page.keyboard.press('Enter');
 await settle(page);
 check('keyboard list selection',await page.evaluate(()=>sheetStudio.getCell('J9')?.raw==='마지막'));
 check('no uncaught renderer errors',!session.errors.length,session.errors);
}finally{
 await fs.writeFile(out('reach.json'),JSON.stringify({tests,issues,errors:session.errors},null,2));
 await session.close();
}
console.log(tests.length,'checks,',issues.length,'issues');
assert.equal(issues.length,0);
