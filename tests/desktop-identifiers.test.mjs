import {test} from 'node:test';
import assert from 'node:assert/strict';
import ExcelJS from 'exceljs';
import {createWorkbook,createEvaluator} from '../src/engine.mjs';
import {entryRaw} from '../src/cell-values.mjs';
import {pastePlan} from '../src/cell-paste.mjs';
import {readSpreadsheet,writeSpreadsheet} from '../src/io.mjs';

const identifier='12345678901234567890';
const encode=text=>new TextEncoder().encode(text);
async function xlsx(book){
 const out=await writeSpreadsheet(book,'xlsx');
 const external=new ExcelJS.Workbook();await external.xlsx.load(out.data);
 return [external.worksheets[0],await readSpreadsheet(out.data,'다시 열기.xlsx')];
}

test('long integer identifiers stay exact in General, plain-text paste, external XLSX and reopen',async()=>{
 const b=createWorkbook(),s=b.sheets[0];
 s.cells.A1={raw:entryRaw(identifier,{format:'general'}),style:{}};
 const p=pastePlan(s,{r:0,c:0,plainText:true,data:[[{raw:identifier}]]},{r:1,c:0});
 s.cells.A2=p.updates[0].cell;
 s.cells.A3={raw:entryRaw('999999999999999'),style:{}};
 const [ws,opened]=await xlsx(b);
 for(const ref of ['A1','A2']){
  assert.equal(ws.getCell(ref).value,identifier);
  assert.equal(createEvaluator(opened,opened.sheets[0].id)(ref),identifier);
 }
 assert.equal(ws.getCell('A3').value,999999999999999);
 assert.equal(entryRaw('=1234567890123456+1'),'=1234567890123456+1');
 assert.equal(entryRaw('1234567890123456',{format:'number'}),'1234567890123456');
});

test('CSV and TSV preserve positive and negative identifiers, zeros and ordinary numbers when converted to XLSX',async()=>{
 for(const ext of ['csv','tsv']){
  const delimiter=ext==='csv'?',':'\t';
  const fields=[identifier,'-'+identifier,'0000927','99.75','한글 😀','1234567890123456'];
  const b=await readSpreadsheet(encode(fields.join(delimiter)),'식별자.'+ext);
  const [ws]=await xlsx(b);
  assert.deepEqual(ws.getRow(1).values.slice(1),[identifier,'-'+identifier,'0000927',99.75,'한글 😀','1234567890123456']);
  const out=await writeSpreadsheet(b,ext);
  const again=await readSpreadsheet(out.data,'내보내기.'+ext);
  const e=createEvaluator(again,again.sheets[0].id);
  assert.equal(e('A1'),identifier);assert.equal(e('B1'),'-'+identifier);assert.equal(e('D1'),99.75);
 }
});
test('damaged UTF-16 cannot silently introduce replacement characters',async()=>{
 for(const malformed of [[0xff,0xfe,0x41],[0xfe,0xff,0x41],[0xff,0xfe,0,0xd8],[0xfe,0xff,0xd8,0]]){
   await assert.rejects(readSpreadsheet(Uint8Array.from(malformed),'잘린 입력.csv'),/인코딩/);
 }
 const text='검사,정상\n1,한글',little=Buffer.from('\uFEFF'+text,'utf16le');
 for(const bytes of [little,Buffer.from(little).swap16()]){
   const b=await readSpreadsheet(bytes,'한글.csv');
   assert.equal(b.sheets[0].cells.B2.raw,'한글');
 }
});
