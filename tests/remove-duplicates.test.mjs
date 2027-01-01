import test from 'node:test';
import assert from 'node:assert/strict';
import {createWorkbook,createEvaluator,validateWorkbook} from '../src/engine.mjs';
import {duplicateArea,duplicateRows,compactDuplicateRows} from '../src/remove-duplicates.mjs';
import {createHistory} from '../src/history.mjs';

function fixture(rows) {
 const book=createWorkbook(),sheet=book.sheets[0];
 rows.forEach((row,r)=>row.forEach((v,c)=>{if(v!==null)sheet.cells[String.fromCharCode(65+c)+(r+1)]={raw:v};}));
 return {book,sheet};
}
test('compact only selected rows, retain first, preserve formatting and adjust relative references once',()=>{
 const {book,sheet}=fixture([['제목','금액'],['가','1'],['가','1'],['나','=A4+3'],['다','3'],['다','3']]);
 sheet.cells.G3={raw:'메모',note:'이동 금지'};sheet.cells.B4.style={bold:true};
 sheet.cells.B7={raw:'아래쪽'};sheet.rowHeights[6]=62;
 const b=duplicateArea(sheet,{r1:0,c1:0,r2:5,c2:1});
 const remove=duplicateRows(sheet,b,true,createEvaluator(book,sheet.id));
 assert.deepEqual(remove,[2,5]);
 compactDuplicateRows(book,sheet,b,true,remove);
 assert.deepEqual(sheet.cells.B3,{raw:'=A3+3',style:{bold:true}});
 assert.equal(sheet.cells.B4.raw,'3');assert.equal(sheet.cells.A5,undefined);assert.equal(sheet.cells.B6,undefined);
 assert.deepEqual(sheet.cells.G3,{raw:'메모',note:'이동 금지'});assert.equal(sheet.cells.B7.raw,'아래쪽');
 assert.equal(sheet.rowHeights[6],62);validateWorkbook(book);
});
test('automatic region boundaries, header checkbox, blank rows, literal identifiers and unique annotations',()=>{
 const {book,sheet}=fixture([['001'],['001'],['001'],['1'],['1'],[null],[null],['1'],['1']]);
 sheet.cells.A5.note='유지';sheet.cells.A8.xlsxValue={raw:'1',value:{text:'1',hyperlink:'https://example.test'}};
 const evaluate=createEvaluator(book,sheet.id);
 const b=duplicateArea(sheet,{r1:1,r2:1,c1:0,c2:0});
 assert.deepEqual(b,{r1:0,c1:0,r2:4,c2:0});
 assert.deepEqual(duplicateRows(sheet,b,true,evaluate),[2]);
 assert.deepEqual(duplicateRows(sheet,b,false,evaluate),[1,2]);
 assert.deepEqual(duplicateRows(sheet,{...b,r2:8},true,evaluate),[2,8]);
});
test('invalid, oversized, hidden, merged, protected and calculated table regions fail without discarding data',()=>{
 const {book,sheet}=fixture([['열1','열2'],['가','값'],['가','값'],['나','다음']]);
 const b={r1:0,c1:0,r2:3,c2:1};
 assert.throws(()=>duplicateArea(sheet,{...b,r2:1000000}),/100,000/);
 assert.throws(()=>duplicateArea(sheet,{...b,r1:-1}),/범위/);
 for(const extra of [
  {rowHeights:{2:0}},{columnWidths:{1:0}},{merges:['A2:B2']},
  {autoFilter:{range:b,columns:{},hiddenRows:[1]}},
  {xlsxFeatures:{sheetProtection:'<sheetProtection sheet="1"/>'}},
  {tables:[{range:'A1:B4',headerRow:true,columns:[{name:'가'}, {name:'나',formula:'A2'}]}]}
 ]){
  const t={...sheet,...extra,cells:structuredClone(sheet.cells)};
  assert.throws(()=>compactDuplicateRows({...book,sheets:[t]},t,b,true,[2]),/숨김|필터|병합|보호|계산/);
  assert.deepEqual(t.cells,sheet.cells);
 }
});
test('separated duplicates across 100,000 cells do not require one structural pass per row',()=>{
 const {book,sheet}=fixture(Array.from({length:50000},(_,i)=>[String(i>>1),'열']));
 const b={r1:0,c1:0,r2:49999,c2:1};
 const drop=duplicateRows(sheet,duplicateArea(sheet,b),false,()=>{throw Error('unexpected formula');});
 assert.equal(drop.length,25000);
 compactDuplicateRows(book,sheet,b,false,drop);
 assert.equal(Object.keys(sheet.cells).length,50000);
 assert.equal(sheet.cells.A25000.raw,'24999');assert.equal(sheet.cells.B25000.raw,'열');
});
test('saved history identity survives undo/redo, detects an alternate branch and ignores a no-op',()=>{
 const journal=createHistory(createWorkbook(),{maxEntries:2});
 const edit=raw=>{journal.begin();journal.book.sheets[0].cells.A1={raw};journal.commit();};
 const first=journal.position;edit('a');const saved=journal.position;
 assert.notEqual(first,saved);edit('b');assert.notEqual(journal.position,saved);
 assert.ok(journal.undo());assert.equal(journal.position,saved);
 assert.ok(journal.undo());assert.equal(journal.position,first);
 assert.ok(journal.undo(true));assert.equal(journal.position,saved);
 journal.begin();journal.commit();assert.equal(journal.position,saved);
 journal.undo();edit('other');assert.notEqual(journal.position,saved);assert.equal(journal.canRedo,false);
});
