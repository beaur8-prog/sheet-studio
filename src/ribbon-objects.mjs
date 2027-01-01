import {D,A,R,xml,xmlEscape,attr,children,stringify} from './chart-xml.mjs';
import {validateDrawings} from './xlsx-drawings.mjs';
import {modifyPrint} from './desktop-tabs.mjs';

const emu=9525;
export function imageGroup({r,c,width,height,contentType,data,name}){
  const target='xl/media/picture.'+(contentType==='image/png'?'png':'jpeg');
  const cx=Math.round(width*emu),cy=Math.round(height*emu);
  const anchor=`<xdr:oneCellAnchor xmlns:xdr="${D}" xmlns:a="${A}" xmlns:r="${R}">
    <xdr:from><xdr:col>${c}</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>${r}</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:from>
    <xdr:ext cx="${cx}" cy="${cy}"/>
    <xdr:pic>
      <xdr:nvPicPr><xdr:cNvPr id="1" name="${xmlEscape(name)}"/><xdr:cNvPicPr><a:picLocks noChangeAspect="1"/></xdr:cNvPicPr></xdr:nvPicPr>
      <xdr:blipFill><a:blip r:embed="rId1"/><a:stretch><a:fillRect/></a:stretch></xdr:blipFill>
      <xdr:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="${cx}" cy="${cy}"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></xdr:spPr>
    </xdr:pic><xdr:clientData/>
  </xdr:oneCellAnchor>`;
  return {anchors:[anchor],rels:[{id:'rId1',type:R+'/image',target}],parts:{[target]:{contentType,data}}};
}

export function insertPicture({modal,selection,sheet,apply}){
  const {r,c}=selection;
  const dialog=modal('그림 삽입',
    '<label>그림 파일<input id="picture-file" type="file" accept="image/png,image/jpeg"></label>'+
    '<label>너비 (픽셀)<input id="picture-width" type="number" min="1" max="10000" value="320"></label>'+
    '<p>선택한 셀에서 시작하며 원래 비율을 유지합니다.</p><p role="alert" class="worksheet-error"></p>',
    [{label:'삽입',primary:true,action:async el=>{
      const input=el.querySelector('#picture-file'),width=el.querySelector('#picture-width').valueAsNumber;
      const file=input.files[0],submit=el.querySelector('[data-modal-button]');
      submit.disabled=true;
      try{
        if(!file||!['image/png','image/jpeg'].includes(file.type))throw Error('PNG 또는 JPEG 파일을 선택하세요.');
        if(!Number.isInteger(width)||width<1||width>10000)throw Error('너비를 1~10,000 사이의 정수로 입력하세요.');
        const signature=new Uint8Array(await file.slice(0,8).arrayBuffer());
        const bytes=file.type==='image/png'?[137,80,78,71,13,10,26,10]:[255,216,255];
        if(!bytes.every((n,i)=>signature[i]===n))throw Error('그림 파일의 형식을 확인하세요.');
        const existing=sheet.xlsxDrawings||[];
        const total=existing.reduce((sum,g)=>sum+Object.values(g.parts).reduce((n,p)=>n+p.data.length*.75,0),0);
        if(total+file.size>23_500_000)throw Error('이 시트의 그림 용량을 줄인 뒤 다시 시도하세요.');
        const bitmap=await createImageBitmap(file);
        const height=Math.max(1,Math.round(width*bitmap.height/bitmap.width));bitmap.close();
        if(height>10000)throw Error('세로 크기가 너무 큽니다. 너비를 줄여 주세요.');
        const data=await new Promise((resolve,reject)=>{
          const reader=new FileReader();
          reader.onload=()=>resolve(reader.result.split(',')[1]);reader.onerror=()=>reject(reader.error);reader.readAsDataURL(file);
        });
        if(!el.isConnected)return;
        const group=imageGroup({r,c,width,height,contentType:file.type,data,name:file.name});
        validateDrawings([...existing,group]);
        if(apply(group))el.remove();
      }catch(error){el.querySelector('[role=alert]').textContent=error.message;}
      finally{submit.disabled=false;}
    }}]);
  return dialog;
}

const ns='http://schemas.openxmlformats.org/spreadsheetml/2006/main';
export function changeBreaks(book,sheet,{r,c},op){
  if(book.nativeSource||sheet.kind==='chart')throw Error('XLSX 워크시트에서 페이지 나누기를 변경할 수 있습니다.');
  if(!r&&!c&&op!=='reset')throw Error('나눌 행의 아래쪽이나 열의 오른쪽 셀을 선택하세요.');
  // Excel ignores explicit breaks in fit-to-page mode. Keep any existing percentage.
  const features={...sheet.xlsxFeatures};
  for(const [tag,id,max] of [['rowBreaks',r,16383],['colBreaks',c,1048575]]){
    if(!id&&op!=='reset')continue;
    const doc=xml(features[tag]||'<'+tag+' xmlns="'+ns+'"/>'),root=doc.documentElement;
    for(const item of children(root,'brk')){
      if((op==='reset'||+attr(item,'id')===id)&&['1','true'].includes(attr(item,'man')))root.removeChild(item);
    }
    if(op==='insert'){
      const br=doc.createElementNS(ns,'brk');
      for(const [k,v] of Object.entries({id,min:0,max,man:1}))br.setAttribute(k,String(v));
      root.insertBefore(br,children(root,'brk').find(b=>+attr(b,'id')>id)||null);
    }
    const all=children(root,'brk');
    if(all.length){
      root.setAttribute('count',String(all.length));
      root.setAttribute('manualBreakCount',String(all.filter(b=>['1','true'].includes(attr(b,'man'))).length));
      features[tag]=stringify(root);
    }else delete features[tag];
  }
  if(op==='insert'){
    const plan=modifyPrint(book,sheet,{mode:'scale'});
    plan.features={...features,...plan.features,rowBreaks:features.rowBreaks,colBreaks:features.colBreaks};
    for(const tag of ['rowBreaks','colBreaks'])if(!plan.features[tag])delete plan.features[tag];
    return plan;
  }
  return {features,chartNames:book.chartNames};
}
