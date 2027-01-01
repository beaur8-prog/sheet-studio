import {test} from 'node:test';
import assert from 'node:assert/strict';
import {axisOffsets} from '../src/grid-axis.mjs';

test('sparse layout matches individual row/column measurements across zoom levels and filters',()=>{
  const sizes={0:0,1:3,3:237,179:50.125,180:0,999:16,1250:190,3000:0,4901:140,4999:30};
  const hidden=new Set([1,4,150,180,1999,3250,4998]);
  for(const [normal,min] of [[25,18],[90,26],[12,18],[34.5,18]])for(const scale of [.5,.73,1,1.25,1.8]){
    const offsets=axisOffsets(5000,sizes,normal,min,scale,hidden);
    let expected=0;assert.equal(offsets[0],expected);
    for(let i=0;i<5000;i++){
      expected+=hidden.has(i)||sizes[i]===0?0:Math.max(min,sizes[i]||normal)*scale;
      assert.equal(offsets[i+1],expected);
    }
  }
});
test('last row, hidden first and last columns, empty dimensions and preceding snapshots',()=>{
  const rows=axisOffsets(1048576,{1048575:43},25,18,1);
  assert.equal(rows[1048576],1048575*25+43);
  const cols=axisOffsets(16384,{0:0,16383:0},90,26,1);
  assert.equal(cols[16384],16382*90);
  const next=axisOffsets(16384,null,90,26,1);
  assert.equal(next[16384],16384*90);
  assert.equal(cols[16384],16382*90);
});
