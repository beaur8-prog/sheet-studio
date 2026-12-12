import test from 'node:test';
import assert from 'node:assert/strict';
import JSZip from 'jszip';
import {createWorkbook,evaluateFormula,formatValue} from '../src/engine.mjs';
import {entryRaw} from '../src/cell-values.mjs';
import {readSpreadsheet,writeSpreadsheet} from '../src/io.mjs';
import {pastePlan} from '../src/cell-paste.mjs';

test('grouped amounts and ISO dates work in pasted reports and survive XLSX',async()=>{
  const book=createWorkbook(),s=book.sheets[0];
  const clip={plainText:true,r:0,c:0,data:[['1,200','2026-12-12','=B1+1'],['800','','=SUM(A1:A2)']].map(row=>row.map(raw=>({raw})))};
  for(const {key,cell} of pastePlan(s,clip,{r:0,c:0}).updates)s.cells[key]=cell;
  for(const b of [book,await readSpreadsheet((await writeSpreadsheet(book)).data)]){
    const id=b.sheets[0].id;
    assert.equal(evaluateFormula(b,id,'=C2'),2000);
    assert.equal(evaluateFormula(b,id,'=C1'),46369);
  }
  for(const raw of ['1,23','1,2,300','0,123',"'1,200",'=SUM(1,200)'])assert.equal(entryRaw(raw),raw);
  assert.equal(entryRaw('1,200',{format:'text'}),'1,200');
  assert.equal(entryRaw('-1,234,567.50'),'-1234567.50');
});
test('General preserves long integers and amount comparisons ignore floating-point noise',()=>{
  const b=createWorkbook(),calc=f=>evaluateFormula(b,b.sheets[0].id,'='+f);
  assert.equal(formatValue(1234567890123),'1234567890123');
  assert.equal(calc('0.1+0.2=0.3'),true);
  assert.equal(calc('SUM(0.1,0.2)-0.3'),0);
  assert.equal(calc('1E-20=0'),false);
  assert.equal(calc('9007199254740991-9007199254740990'),1);
});
test('Korean CSV uses strict UTF-8 first and Windows-949 fallback with numeric amounts',async()=>{
  const data=Buffer.concat([Buffer.from([0xba,0xbc,0xc6,0xe6]),Buffer.from(',"1,200"')]);
  const s=(await readSpreadsheet(data,'orders.csv')).sheets[0];
  assert.equal(s.cells.A1.raw,'볼펜');assert.equal(s.cells.B1.raw,'1200');
  await assert.rejects(readSpreadsheet(Uint8Array.of(0xff),'bad.csv'),/인코딩/);
});
test('legacy plain notes with absolute OOXML part names survive re-export',async()=>{
  const b=createWorkbook();b.sheets[0].cells.A1={raw:'test',note:'거래 확인'};
  const zip=await JSZip.loadAsync((await writeSpreadsheet(b)).data);
  const rel='xl/worksheets/_rels/sheet1.xml.rels';
  let links=await zip.file(rel).async('string');
  for(const [from,to] of [['comments1.xml','comments/comment1.xml'],['drawings/vmlDrawing1.vml','drawings/commentsDrawing1.vml']]){
    const data=await zip.file('xl/'+from).async('string');
    zip.remove('xl/'+from);zip.file('xl/'+to,from.startsWith('comments')?data.replace(/<r>.*?<\/r>/s,'<t>거래 확인</t>'):data);
    links=links.replace('../'+from,'/xl/'+to);
  }
  zip.file(rel,links);
  const loaded=await readSpreadsheet(await zip.generateAsync({type:'uint8array'}));
  assert.equal(loaded.sheets[0].cells.A1.note,'거래 확인');
  assert.equal((await readSpreadsheet((await writeSpreadsheet(loaded)).data)).sheets[0].cells.A1.note,'거래 확인');
});
