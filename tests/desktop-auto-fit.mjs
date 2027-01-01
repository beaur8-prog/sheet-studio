// AutoFit must measure the values in the sheet, including off-screen cells,
// even before the asynchronous display cache has visited their rows.
import {desktopSession,results,settle,navigate} from './desktop-session.mjs';
import {createWorkbook} from '../src/engine.mjs';
import fs from 'node:fs/promises';
import path from 'node:path';
import assert from 'node:assert/strict';
const tag=process.env.SHEET_STUDIO_AUDIT_NAME||'auto-fit';
const session=await desktopSession(),report={checks:[],errors:[]};
function check(name,ok,value){report.checks.push({name,ok:!!ok,value});console.log(ok?'PASS':'FAIL',name,value||'');}
try{
 const page=await session.open({viewport:{width:1000,height:635}});
 const b=createWorkbook(),s=b.sheets[0];
 b.name='정확한 열 너비';s.columnWidths={0:190,1:90,2:90,3:90,4:90,5:90};
 s.cells.A1={raw:'열 너비를 마우스로 조절합니다',style:{bold:true}};
 s.cells.B1={raw:'이름'};s.cells.B1800={raw:'화면 밖의 글자까지 포함한 서울 상담 센터의 전체 주소입니다'};
 s.cells.C1={raw:'식'};s.cells.C1800={raw:'=REPT("W",32)'};
 s.cells.D1800={raw:'-922377129.75',style:{format:'number',decimals:2}};
 s.cells.E1800={raw:'첫 줄\n글자까지 넉넉하게 보여야 하는 가장 긴 두 번째 줄\n마지막',style:{wrap:true,fontSize:17}};
 s.cells.F1800={raw:'=B1800&" 2층"',style:{fontSize:14,bold:true}};
 s.cells.G1800={raw:'=IF(SEQUENCE(1,2)>1,REPT("W",31),"한글")'};
 s.cells.I5={raw:'첫 줄\n둘째 줄\n셋째 줄\n마지막 줄',style:{wrap:true,fontSize:15}};
 await page.locator('#file-input').setInputFiles({name:'fit.sheet.json',mimeType:'application/json',buffer:Buffer.from(JSON.stringify(b))});
 await page.waitForFunction(()=>sheetStudio.getWorkbook().name==='정확한 열 너비');
 await settle(page);
 const widths=()=>page.evaluate(()=>sheetStudio.getWorkbook().sheets[0].columnWidths);
 const source=await widths();
 await page.locator('[data-resize-col="0"]').dblclick();await settle(page);
 const first=(await widths())[0];
 check('real double click fits Korean text including padding',first>190,first);
 await page.locator('#undo').click();await settle(page);
 check('column resize has one reversible action',(await widths())[0]===190);
 await navigate(page,'B1:F1');await page.locator('[data-action=cell-format-menu]').click();
 await page.locator('.menu [data-action=autofit-col]').click();await settle(page);
 const all=await widths();
 for(const [i,minimum] of [[1,280],[2,325],[3,110],[4,330],[5,350]])check('unscreened column '+(i+1)+' width',all[i]>=minimum,all[i]);
 await navigate(page,'C1800');await settle(page);
 check('off-screen formula was valid',await page.evaluate(()=>sheetStudio.evaluateAsync('C1800'))==='W'.repeat(32));
 await page.locator('#undo').click();await settle(page);
 check('undo restores all source widths',JSON.stringify(await widths())===JSON.stringify(source));
 await page.locator('#redo').click();await settle(page);
 check('redo preserves fitted values',JSON.stringify(await widths())===JSON.stringify(all));
 check('source values and formulas unchanged',await page.evaluate(()=>sheetStudio.getCell('D1800').raw==='-922377129.75'&&sheetStudio.getCell('C1800').raw==='=REPT("W",32)'));
 await navigate(page,'H1');await page.locator('[data-action=cell-format-menu]').click();
 await page.locator('.menu [data-action=autofit-col]').click();await settle(page);
 const follow=(await widths())[7];
 check('dynamic spill outside the viewport has no stored follower and participates in AutoFit',
  !await page.evaluate(()=>sheetStudio.getCell('H1800'))&&follow>340,follow);
 await page.locator('#undo').click();await settle(page);
 await navigate(page,'A5');await page.locator('[data-action=cell-format-menu]').click();
 await page.locator('.menu [data-action=autofit-row]').click();await settle(page);
 const h=await page.evaluate(()=>sheetStudio.getWorkbook().sheets[0].rowHeights[4]);
 check('height reflects all four lines of wrapped text outside viewport',h>=100,h);
 await page.locator('#undo').click();await settle(page);
 check('row size undo keeps previous column fit',JSON.stringify(await widths())===JSON.stringify(all)&&await page.evaluate(()=>sheetStudio.getWorkbook().sheets[0].rowHeights[4]===undefined));
 report.errors=session.errors;
 check('no renderer exceptions',!session.errors.length,session.errors.join(','));
 assert.ok(report.checks.every(c=>c.ok));
}finally{
 await fs.writeFile(path.join(results,tag+'.json'),JSON.stringify(report,null,2));await session.close();
}
