import {desktopSession,results,navigate,settle} from './desktop-session.mjs';
import {createWorkbook} from '../src/engine.mjs';
import assert from 'node:assert/strict';
import path from 'node:path';
import fs from 'node:fs/promises';
import ExcelJS from 'exceljs';

const tag=process.env.SHEET_STUDIO_AUDIT_NAME||'numbers';
const session=await desktopSession();
const report={checks:0,cells:0,issues:[],cases:[],errors:session.errors};
const widths=[90,54,72,85,116,142,178,235];
const rows=[
 {raw:'502175408.12'},
 {raw:'-803461452.65'},
 {raw:'-123456789.45',style:{format:'number',decimals:2}},
 {raw:'=A1+A2',style:{format:'currency',bold:true}},
 {raw:'0.000000003422'},
 {raw:'-600010020030040'},
 {raw:'45868',style:{numberFormat:'yyyy-mm-dd'}},
 {raw:'-3.67848',style:{format:'percent',decimals:3}},
 {raw:'=ROUND(A1*100,0)',style:{format:'number',bold:true,italic:true,fontFamily:'맑은 고딕',fontSize:14}},
 {raw:'-15340213',style:{numberFormat:'#,##0;[Red](#,##0)'}},
 {raw:'0.125',style:{numberFormat:'0.0000'}},
 {raw:'=A1*128',style:{fontFamily:'Arial',fontSize:12,italic:true}}
];
const fixture=createWorkbook(),sheet=fixture.sheets[0];fixture.name='금액과 숫자 표시 시험';
widths.forEach((width,c)=>{
 sheet.columnWidths[c]=width;
 rows.forEach((cell,r)=>{sheet.cells[String.fromCharCode(65+c)+(r+1)]={...cell};});
});
function check(value,name,info){report.checks++;if(!value)report.issues.push({name,info});}
try{
 const page=await session.open({viewport:{width:1920,height:1050}});
 const load=async()=>{await page.locator('#file-input').setInputFiles({name:'money.sheet.json',mimeType:'application/json',buffer:Buffer.from(JSON.stringify(fixture))});
   await page.waitForFunction(()=>sheetStudio.getWorkbook().name==='금액과 숫자 표시 시험');await settle(page);};
 await load();
 for(const zoom of [100,50,67,80,90,100,110,125,133,150,175,180,100]){
  await page.locator('#zoom').evaluate((el,n)=>{el.value=n;el.dispatchEvent(new Event('input',{bubbles:true}));},zoom);
  await settle(page);
  const values=await page.evaluate(()=>{
    const out=[];
    for(const e of document.querySelectorAll('.cell[data-r][data-c]')){
      if(!e.textContent||+e.dataset.r>=12||+e.dataset.c>=8)continue;
      const range=document.createRange();range.selectNodeContents(e);
      const a=range.getBoundingClientRect(),r=e.getBoundingClientRect();
      out.push({address:e.getAttribute('aria-label'),text:e.textContent,raw:sheetStudio.getCell(e.getAttribute('aria-label')).raw,
       title:e.title,left:Math.round((a.left-r.left)*100)/100,right:Math.round((r.right-a.right)*100)/100});
    }
    return out;
  });
  report.cells+=values.length;
  report.cases.push({zoom,cells:values.length,example:values[0]});
  check(values.length>=72,'cells displayed',{zoom,n:values.length});
  for(const cell of values){
    const {address,text,raw,left,right,title}=cell;
    check(raw===sheet.cells[address].raw,'raw changed',{zoom,cell});
    check(left>=-0.55&&right>=-0.55,'partial number',{zoom,cell});
    if(raw.startsWith('-'))check(/^[-(#]/.test(text),'negative shown as positive',{zoom,cell});
    if(/^#+$/.test(text)||/[eE][+-]\d+$/.test(text))check(title.includes('전체 값:'),'missing full number',{zoom,cell});
    if(/E/i.test(text))check(/^-?\d+(?:\.\d+)?E[+-]\d{2,}$/i.test(text),'broken exponent',{zoom,cell});
  }
  check(await page.evaluate(()=>sheetStudio.evaluateAsync('A1'))===502175408.12,'calculation changed',zoom);
  if(zoom===100){
    await navigate(page,'A1');
    check(await page.inputValue('#formula')==='502175408.12','formula bar full value',zoom);
  }
 }
 await page.screenshot({path:path.join(results,tag+'-narrow.png'),clip:{x:0,y:148,width:1100,height:390}});
 await page.locator('[data-resize-col="0"]').dblclick();await settle(page);
 check(await page.locator('.cell[data-r="0"][data-c="0"]').textContent()==='502175408.12','automatic width restores amount');
 check(await page.locator('.cell[data-r="1"][data-c="0"]').textContent()==='-803461452.65','automatic width restores negative');
 const [download]=await Promise.all([page.waitForEvent('download'),page.click('#save')]);
 const book=new ExcelJS.Workbook();await book.xlsx.readFile(await download.path());await download.delete();
 const saved=book.worksheets[0];
 check(saved.getCell('A1').value===502175408.12&&saved.getCell('A2').value===-803461452.65,'XLSX raw numeric precision');
 check(saved.getCell('A4').formula==='A1+A2'&&Math.abs(saved.getCell('A4').result+301286044.53)<1e-5,'XLSX formula and result');
 check(!session.errors.length,'renderer errors',session.errors);
 console.log(report.cells,'cells checked at',report.cases.length,'zoom steps,',report.checks,'assertions,',report.issues.length,'findings');
 if(report.issues.length)console.log(report.issues.slice(0,5));
 assert.equal(report.issues.length,0);
}finally{
 await fs.writeFile(path.join(results,tag+'-numbers.json'),JSON.stringify(report,null,2));
 await session.close();
}
