// Prefix offsets used by hit testing, scrolling, frozen panes and merged cells.
// Work only with the explicit dimensions before the hot loop. Reading a
// journaled sheet proxy for each of Excel's 1,048,576 rows is very costly.
export function axisOffsets(count,sizes,defaultSize,minimum,scale,hidden){
  const offsets=new Float64Array(count+1);
  const step=Math.max(minimum,defaultSize)*scale;
  if(sizes)for(const key of Object.keys(sizes)){
    const i=Number(key);
    if(!Number.isInteger(i)||i<0||i>=count||String(i)!==key)continue;
    const size=sizes[key];
    offsets[i+1]=size===0?-1:Math.max(minimum,size||defaultSize)*scale;
  }
  if(hidden?.size)for(const i of hidden)if(Number.isInteger(i)&&i>=0&&i<count)offsets[i+1]=-1;
  let total=0;
  for(let i=1;i<=count;i++){
    const custom=offsets[i];
    total+=custom===0?step:custom===-1?0:custom;
    offsets[i]=total;
  }
  return offsets;
}
