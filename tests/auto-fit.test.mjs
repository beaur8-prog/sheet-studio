import test from 'node:test';
import assert from 'node:assert/strict';
import {createWorkbook} from '../src/engine.mjs';
import {setCalculatedArrays} from '../src/calculated-arrays.mjs';
import {measureAutoFit} from '../src/auto-fit.mjs';

function fixture(){
 const book=createWorkbook(),sheet=book.sheets[0],measured=[];
 const ctx={measureText(text){measured.push({text,font:this.font});return {width:text.length*10};}};
 const options={book,sheet,axis:'c',start:0,end:10,zoom:100,defaultFont:'Arial',ctx,hasFilter:()=>false,
  calculate:async()=>{throw Error('literal values should not enter the calculation queue');}};
 return {sheet,measured,run:more=>measureAutoFit({...options,...more})};
}
test('AutoFit uses formatted literals, zero, multiline rows and filter padding without modifying the model',async()=>{
 const {run,sheet,measured}=fixture();
 sheet.columnWidths[1]=50;
 sheet.cells={A1:{raw:'0'},A900001:{raw:'-10000.1',style:{format:'number',decimals:2}},
  B2:{raw:'first\nsecond line',style:{wrap:true}},C2:{raw:"'01234567890123456789"},D1:{raw:'=42'}};
 const before=structuredClone(sheet);
 const sizes=await run({end:2,hasFilter:(_sheet,r,c)=>c===2});
 assert.ok(measured.some(x=>x.text==='0'));
 assert.ok(measured.some(x=>x.text==='-10,000.10'));
 assert.equal(sizes.get(0),118);
 assert.equal(sizes.get(1),128);
 assert.equal(sizes.get(2),230);
 const rows=await run({axis:'r',start:1,end:1});
 assert.ok(rows.get(1)>80);
 assert.deepEqual(sheet,before);
});
test('AutoFit includes formatted formula results and spill followers outside the visible and stored cells',async()=>{
 const {sheet,measured,run}=fixture();
 sheet.cells={A5:{raw:'=SEQUENCE(3,3)'},C6:{raw:'',style:{bold:true}}};
 setCalculatedArrays(sheet,[{ref:'A5',raw:sheet.cells.A5.raw,dynamic:true,blocked:false,r1:4,r2:6,c1:0,c2:2}]);
 const received=[];
 const sizes=await run({start:2,end:2,calculate:async refs=>refs.map(([id,ref])=>{
  received.push(ref);
  return [id,ref,ref==='C7'?'longest result':'v',ref==='C5'?{italic:true}:{}];
 })});
 assert.deepEqual(received,['C5','C6','C7']);
 assert.equal(sizes.get(2),158);
 assert.match(measured[0].font,/italic/);
 assert.match(measured[1].font,/bold/);
});
test('AutoFit uses current cached values for unsupported formulas and ignores stale caches',async()=>{
 const {sheet,run}=fixture();
 sheet.cells={A1:{raw:'=UNKNOWN()'},B1:{raw:'=UNKNOWN()'}};
 const sizes=await run({calculate:async refs=>refs.map(([id,ref])=>[id,ref,'#NAME?',{},'#NAME?',{cached:true,cachedValue:'saved result',stale:ref==='B1'}])});
 assert.equal(sizes.get(0),138);
 assert.equal(sizes.get(1),78);
});
test('AutoFit bounds worker batches and stops after cancellation or failure with no document change',async()=>{
 const {sheet,run}=fixture();
 for(let r=1;r<=2401;r++)sheet.cells['B'+r]={raw:'=1'};
 const before=structuredClone(sheet),batches=[];
 const sizes=await run({calculate:async refs=>{
  batches.push(refs.length);
  return refs.map(([id,ref])=>[id,ref,ref==='B2401'?'final result':1]);
 }});
 assert.deepEqual(batches,[1024,1024,353]);assert.equal(sizes.get(1),138);
 const abort=new AbortController();let calls=0;
 await assert.rejects(run({signal:abort.signal,calculate:async()=>{calls++;abort.abort();return [];}}),{name:'AbortError'});
 assert.equal(calls,1);
 await assert.rejects(run({calculate:async()=>{throw Error('worker stopped');}}),/worker stopped/);
 assert.deepEqual(sheet,before);
});
