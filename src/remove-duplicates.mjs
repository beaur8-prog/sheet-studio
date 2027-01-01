import {address,parseAddress,shiftFormula} from './engine.mjs';
import {assertSortAllowed,validateCellUpdates} from './cell-constraints.mjs';
import {MAX_EDIT_CELLS} from './limits.mjs';
import {currentRegion} from './data-region.mjs';
import {filteredRowsForSheet,tableBounds} from './table-schema.mjs';
import {sortStyleResolver} from './sort-style.mjs';

const intersects=(a,b)=>a.r1<=b.r2&&a.r2>=b.r1&&a.c1<=b.c2&&a.c2>=b.c1;
export function duplicateArea(sheet,selection) {
  const {r1,r2,c1,c2}=selection;
  const b=r1===r2&&c1===c2?currentRegion(sheet,selection):selection;
  if(!b||![b.r1,b.r2,b.c1,b.c2].every(Number.isInteger)||b.r1<0||b.c1<0||b.r2>=1048576||b.c2>=16384||b.c2<b.c1||b.r2<=b.r1)
    throw Error('비교할 데이터가 있는 두 행 이상의 범위를 선택하세요.');
  if((b.r2-b.r1+1)*(b.c2-b.c1+1)>MAX_EDIT_CELLS)throw Error('중복 제거는 한 번에 최대 100,000셀까지 지원합니다.');
  return b;
}

// Compare all selected columns. A duplicate must never silently drop a different
// note, link, text representation or formula, even if the visible label matches.
export function duplicateRows(sheet,b,headers,evaluate){
  const seen=new Map(),remove=[];
  for(let r=b.r1+Number(headers);r<=b.r2;r++){
    const row=[];let occupied=false;
    for(let c=b.c1;c<=b.c2;c++){
      const key=address(r,c),cell=sheet.cells[key],raw=cell?.raw??'';
      if(raw!=='')occupied=true;
      row.push([raw,cell?.xlsxValue?.value??null,raw.startsWith('=')?evaluate(key):null]);
    }
    if(!occupied)continue;
    const key=JSON.stringify(row),first=seen.get(key);
    if(first===undefined){seen.set(key,r);continue;}
    let distinct=false;
    for(let c=b.c1;c<=b.c2;c++){
      const note=sheet.cells[address(r,c)]?.note;
      if(note&&note!==sheet.cells[address(first,c)]?.note){distinct=true;break;}
    }
    if(!distinct)remove.push(r);
  }
  return remove;
}

// Apply to a private worker snapshot. Never delete entire worksheet rows or
// start several concurrent structural edits for one command.
export function compactDuplicateRows(book,sheet,b,headers,remove) {
  const first=b.r1+Number(headers),data={...b,r1:first};
  if(!remove.length)return;
  if(sheet.pivot||sheet.kind==='chart')throw Error('워크시트의 일반 데이터 범위를 선택하세요.');
  assertSortAllowed(book,sheet,data);
  for(const item of sheet.tables||[]){
    const bounds=tableBounds(item.range);
    if(!intersects(bounds,data))continue;
    if(data.c1!==bounds.c1||data.c2!==bounds.c2||data.r1<bounds.r1+Number(!!item.headerRow)||
        data.r2>bounds.r2-Number(!!item.totalsRow)||item.columns.some(c=>c.formula!==undefined))
      throw Error('표의 머리글·요약 행·계산 열을 제외하고 데이터 본문의 전체 열을 선택하세요.');
  }
  if(sheet.merges?.some(m=>{
    const [start,end]=m.split(':').map(parseAddress);
    return intersects(data,{r1:start.r,c1:start.c,r2:end.r,c2:end.c});
  }))throw Error('병합된 셀이 포함된 범위에서는 중복을 제거할 수 없습니다.');
  const hidden=filteredRowsForSheet(sheet);
  for(let r=first;r<=b.r2;r++)if(hidden?.has(r)||sheet.rowHeights?.[r]===0)
    throw Error('필터나 숨김 행을 해제한 뒤 중복을 제거하세요.');
  for(let c=b.c1;c<=b.c2;c++)if(sheet.columnWidths?.[c]===0)
    throw Error('숨김 열을 표시한 뒤 중복을 제거하세요.');
  const drop=new Set(remove),style=sortStyleResolver(book,sheet,data),updates=[];
  let to=first;
  for(let from=first;from<=b.r2;from++){
    if(drop.has(from))continue;
    if(to!==from)for(let c=b.c1;c<=b.c2;c++){
      const key=address(to,c),cell=style(sheet.cells[address(from,c)],from,to,c);
      const next=cell?.raw?.startsWith('=')?{...cell,raw:shiftFormula(cell.raw,to-from,0)}:cell;
      if(next)sheet.cells[key]=next;else delete sheet.cells[key];
      updates.push({key,cell:next||{raw:''}});
    }
    to++;
  }
  for(let r=to;r<=b.r2;r++)for(let c=b.c1;c<=b.c2;c++){
    const key=address(r,c);delete sheet.cells[key];
    updates.push({key,cell:{raw:''}});
  }
  const invalid=validateCellUpdates(book,sheet,updates);
  if(invalid)throw Error(invalid.ref+' 셀의 유효성 검사 조건에 맞지 않아 중복 제거를 취소했습니다.');
}
