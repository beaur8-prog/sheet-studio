import assert from 'node:assert/strict';
import {desktopSession,settle} from './desktop-session.mjs';
const session=await desktopSession(),errors=session.errors;
const page=await session.open({viewport:{width:1540,height:950},initScript:()=>{
 let values=[];
 Object.defineProperty(navigator,'clipboard',{configurable:true,value:{
   write:async items=>{values=items;},read:async()=>values
 }});
}});
const go=async a=>{await page.locator('#name-box').fill(a);await page.locator('#name-box').press('Enter');await page.waitForTimeout(70)};
const enter=async(a,v)=>{await go(a);await page.keyboard.press('F2');await page.locator('#editor').fill(v);await page.locator('#editor').press('Enter');await page.waitForTimeout(70)};
const val=async a=>page.evaluate(a=>sheetStudio.evaluateAsync(a),a);
try{
 await settle(page);
await enter('A1','7');await enter('B1','=A1*3');await go('B1');await page.getByRole('button',{name:'복사',exact:true}).click();await go('B2');await page.getByRole('button',{name:'붙여넣기',exact:true}).click();await page.waitForTimeout(150);assert.equal(await val('B2'),0);await enter('A2','4');assert.equal(await val('B2'),12);
await go('D1:E1');await page.getByRole('button',{name:'병합하고 가운데 맞춤',exact:true}).click();await page.waitForTimeout(70);assert.deepEqual(await page.evaluate(()=>sheetStudio.getWorkbook().sheets[0].merges),['D1:E1']);
await go('A3');await page.keyboard.press('F2');await page.locator('#editor').fill('draft');await page.getByRole('button',{name:'새 시트',exact:true}).click();assert.equal(await val('A1'),'');assert.equal(await page.evaluate(()=>sheetStudio.getWorkbook().sheets[0].cells.A3.raw),'draft');
await page.getByRole('button',{name:'도움말',exact:true}).click();await page.getByRole('button',{name:'예제 통합 문서',exact:true}).click();await page.getByRole('button',{name:'예제 열기',exact:true}).click();await settle(page);await go('A5:F10');await page.getByRole('button',{name:'데이터',exact:true}).click();await page.locator('#ribbon [data-action=sort-desc]').click();
await settle(page);
const review=page.getByRole('dialog',{name:'정렬 범위 확인'});
if(await review.count()){
 if(await review.locator('#sort-expand').count())await review.locator('#sort-expand').uncheck();
 await review.locator('#sort-headers').uncheck();
 await review.getByRole('button',{name:'정렬',exact:true}).click();
}
await settle(page);
assert.equal(await val('A5'),'6월');assert.equal(await val('D5'),8800000);
await go('A4:F10');await page.getByRole('button',{name:'필터',exact:true}).click();await page.locator('[data-filter-column="0"]').click();await page.locator('#filter-search').fill('3월');await page.locator('#filter-ok').click();await settle(page);assert.equal(await page.locator('#status').innerText(),'필터 모드');assert.equal(await page.getByRole('gridcell',{name:'A8',exact:true}).innerText(),'3월');await page.getByRole('button',{name:'지우기',exact:true}).click();
await page.keyboard.press('ControlOrMeta+f');await page.locator('#find-text').fill('신제품');await page.getByRole('button',{name:'다음 찾기',exact:true}).click();await page.waitForFunction(()=>document.querySelector('#find-status')?.textContent.includes('1개 발견'));assert.match(await page.locator('#find-status').innerText(),/1개 발견/);await page.getByRole('button',{name:'닫기',exact:true}).click();
const downloaded=page.waitForEvent('download');await page.getByRole('button',{name:'파일',exact:true}).click();await page.locator('.file-screen [data-action=save-json]').click();const d=await downloaded;const path=await d.path();assert(path);await page.locator('#file-input').setInputFiles({name:'roundtrip.sheet.json',mimeType:'application/json',buffer:await (await import('node:fs/promises')).readFile(path)});await settle(page);assert.equal(await val('D12'),41300000);
assert.deepEqual(errors,[]);console.log('UI features: clipboard relative refs, merge, pending draft sheet switch, sort formulas, filtering, find, JSON roundtrip passed.');
}finally{await session.close();}
