import {address,parseAddress,cellLiteralResult,formatValue} from './engine.mjs';
import {worksheetCellStyle} from './cell-style.mjs';
import {numberFormatStyle} from './number-formats.mjs';
import {arrayRegions} from './cell-constraints.mjs';
import {storedArrayIndex} from './stored-arrays.mjs';

// Use the sparse model, not the renderer cache. A cell outside the viewport
// might never have requested a display value. Keep worker messages bounded
// and finish the entire measurement before mutating any dimensions.
export async function measureAutoFit({book,sheet,axis,start,end,zoom,defaultFont,ctx,hasFilter,calculate,signal}){
  const sizes=new Map(),columns=axis==='c',refs=[],regions=arrayRegions(sheet);
  const arrays=regions.length?storedArrayIndex(sheet,{regions}):null;
  const conditional=!!sheet.conditionalRules?.length;
  let lastFont,visited=0,stamp=performance.now();
  function measure({r,c},value,error,conditionalStyle){
    if(value==null||value==='')return;
    const base=numberFormatStyle(value,worksheetCellStyle(book,sheet,r,c));
    const style=conditionalStyle?{...base,...conditionalStyle}:base;
    const text=String(formatValue(value,style,{error,date1904:book.date1904}));
    const font=(style.italic?'italic ':'')+(style.bold?'bold ':'')+(style.fontSize||11)*4/3+'px '+(style.fontFamily||defaultFont);
    if(font!==lastFont){ctx.font=font;lastFont=font;}
    const filter=hasFilter(sheet,r,c),padding=(filter?30:12)*100/zoom;
    const available=Math.max(20,(sheet.columnWidths?.[c]||sheet.defaultColumnWidth||90)-padding);
    let width=0,lines=0;
    for(const line of text.split('\n')){
      const w=ctx.measureText(line).width;
      width=Math.max(width,w);
      lines+=style.wrap?Math.max(1,Math.ceil(w/available)):1;
    }
    const n=columns?c:r,size=columns?width+Math.max(18,Math.ceil(padding)):lines*(style.fontSize||11)*1.6+5;
    sizes.set(n,Math.max(sizes.get(n)||0,size));
  }
  async function batch(){
    signal?.throwIfAborted();
    const values=await calculate(refs.splice(0));
    signal?.throwIfAborted();
    for(const [,ref,value,style,error,source] of values){
      const useCache=source?.cached&&!source.stale&&source.cachedValue!==undefined;
      measure(parseAddress(ref),useCache?source.cachedValue:value,useCache?source.cachedError:error,style);
    }
  }
  async function yieldToUI(){
    await new Promise(resolve=>setTimeout(resolve,0));
    signal?.throwIfAborted();
    stamp=performance.now();
  }
  signal?.throwIfAborted();
  for(const ref in sheet.cells){
    if(++visited%1024===0&&performance.now()-stamp>24)await yieldToUI();
    const p=parseAddress(ref);
    if(!p||p[axis]<start||p[axis]>end)continue;
    // Compute array cells once in the range pass, including blank followers.
    if(arrays?.at(p))continue;
    const raw=sheet.cells[ref]?.raw;
    if(raw==null||raw==='')continue;
    if(conditional||typeof raw==='string'&&raw.startsWith('=')){
      refs.push([sheet.id,ref]);
      if(refs.length===1024)await batch();
    }else{
      const result=cellLiteralResult(raw);
      measure(p,result.value,result.error);
    }
  }
  for(const region of regions){
    const r1=columns?region.r1:Math.max(start,region.r1),r2=columns?region.r2:Math.min(end,region.r2);
    const c1=columns?Math.max(start,region.c1):region.c1,c2=columns?Math.min(end,region.c2):region.c2;
    if(r2<r1||c2<c1)continue;
    for(let r=r1;r<=r2;r++)for(let c=c1;c<=c2;c++){
      refs.push([sheet.id,address(r,c)]);
      if(refs.length===1024)await batch();
    }
  }
  if(refs.length)await batch();
  signal?.throwIfAborted();
  return sizes;
}
