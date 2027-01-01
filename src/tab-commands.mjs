import {address,parseAddress} from './engine.mjs';
import {formulaReferences} from './formula-tools.mjs';
import {cellIsLocked, sheetIsProtected} from './cell-constraints.mjs';

export function noteCommand(name,{sheet,key,select,esc,modal,focusGrid,toast,permitOperation,checkpoint,changed}) {
  const current=sheet.cells[key];
  const go=ref=>{const {r,c}=parseAddress(ref);select(r,c,false,true);focusGrid();};
  if(name==='remove-note'){
    if(!current?.note)return toast('선택한 셀에 메모가 없습니다.');
    if(!permitOperation('objects'))return;
    checkpoint();delete current.note;changed();return;
  }
  if(name==='read-note'){
    if(!current?.note)return toast('선택한 셀에 메모가 없습니다.');
    return modal('메모 · '+key,'<p class="note-text">'+esc(current.note)+'</p>');
  }
  const index=ref=>{const p=parseAddress(ref);return p.r*16384+p.c;};
  const refs=Object.keys(sheet.cells).filter(k=>sheet.cells[k]?.note).sort((a,b)=>index(a)-index(b));
  if(!refs.length)return toast('이 시트에는 메모가 없습니다.');
  if(name==='all-notes')return choose('메모 모두 표시',refs.map(k=>[k,sheet.cells[k].note]),i=>go(refs[i]),{modal,esc});
  const pos=index(key);
  const ref=name==='prev-note'?refs.findLast(k=>index(k)<pos)??refs.at(-1):refs.find(k=>index(k)>pos)??refs[0];
  go(ref);modal('메모 · '+ref,'<p class="note-text">'+esc(sheet.cells[ref].note)+'</p>');
}

export function choose(title,items,apply,{modal,esc}){
  const dialog=modal(title,'<div class="ribbon-choices"></div>');
  const list=dialog.querySelector('.ribbon-choices');
  let start=0;
  function more(){
    const batch=items.slice(start,start+100);
    list.insertAdjacentHTML('beforeend',batch.map(([key,value],i)=>
      '<button data-choice="'+(i+start)+'"><strong>'+esc(key)+'</strong><span>'+esc(value)+'</span></button>').join(''));
    start+=batch.length;
    if(start<items.length)list.insertAdjacentHTML('beforeend','<button data-more>더 보기</button>');
  }
  more();
  list.addEventListener('click',e=>{
    if(e.target.closest('[data-more]')){e.target.remove();more();return;}
    const btn=e.target.closest('[data-choice]');if(!btn)return;
    dialog.remove();apply(+btn.dataset.choice);
  });
  list.querySelector('button')?.focus();
}

export function symbolPicker({modal,startEdit,raw}){
  const chars=Array.from('℃℉°±×÷≠≈≤≥∞√∑πΔΩαβγμθφ←↑→↓↔⇒■□●○◆◇★☆✓✔✕①②③④⑤⑥⑦⑧⑨⑩₩€£¥©®™※');
  const el=modal('기호','<div class="symbol-table">'+chars.map(ch=>'<button>'+ch+'</button>').join('')+'</div>');
  el.querySelector('.symbol-table').addEventListener('click',e=>{
    if(e.target.tagName!=='BUTTON')return;
    el.remove();startEdit(raw+e.target.textContent);
  });
}

export function linkDialog({key,cell,modal,esc,toast,apply}){
  if(cell?.raw?.startsWith('=')||cell?.xlsxValue?.value?.richText)return toast('빈 셀이나 일반 텍스트 셀을 선택하세요.');
  const previous=cell?.xlsxValue?.value?.hyperlink||'';
  modal('하이퍼링크 삽입 · '+key,
    '<label>표시할 텍스트<input id="link-label" maxlength="32767" value="'+esc(cell?.raw||'')+'"></label>'+
    '<label>주소<input id="link-url" maxlength="2048" placeholder="https://" value="'+esc(previous)+'"></label>'+
    '<p>Excel에서 열 수 있는 웹 링크를 저장합니다.</p><p class="worksheet-error" role="alert"></p>',
    [...(previous?[{label:'링크 제거',action:el=>{const next={...cell};delete next.xlsxValue;if(apply(next))el.remove();}}]:[]),
    {label:'확인',primary:true,action:el=>{
      const url=el.querySelector('#link-url').value.trim(),raw=el.querySelector('#link-label').value.trim()||url;
      if(!/^https?:\/\//i.test(url)||!URL.canParse(url)||raw.startsWith('=')||url.length>2048){
        el.querySelector('[role=alert]').textContent='웹 주소와 일반 텍스트를 입력하세요.';return;
      }
      const next={...cell,raw,xlsxValue:{raw,value:{text:raw,hyperlink:url}}};
      if(apply(next))el.remove();
    }}]);
}

export function splitColumn({sheet,range,modal,esc,toast,apply,editableCell}){
  const {r1,r2,c1,c2}=range;
  if(c1!==c2||r2-r1>=100000)return toast('한 열에서 최대 100,000개 셀을 선택하세요.');
  const options=[['쉼표',','],['탭','\t'],['공백',' '],['세미콜론',';'],['세로줄','|']];
  const el=modal('텍스트 나누기',
    '<label>구분 기호<select id="split-delimiter">'+options.map(([label],i)=>'<option value="'+i+'">'+label+'</option>').join('')+'</select></label>'+
    '<p>선택한 열의 일반 텍스트를 오른쪽의 빈 셀로 나눕니다. 따옴표도 문자로 처리합니다.</p><div class="split-preview"></div><p role="alert" class="worksheet-error"></p>',
    [{label:'마침',primary:true,action:()=>{
      const updates=[];
      try{
        for(let r=r1;r<=r2;r++){
          const key=address(r,c1),source=sheet.cells[key];
          if(!source?.raw)continue;
          if(source.raw.startsWith('=')||source.xlsxValue||!editableCell(r,c1))throw Error(key+' 셀의 내용을 나눌 수 없습니다.');
          const parts=source.raw.split(delimiter());
          if(parts.length<2)continue;
          if(c1+parts.length>16384||updates.length+parts.length>100000)throw Error('결과가 열 또는 편집 범위를 초과합니다.');
          for(const [i,text] of parts.entries()){
            const k=address(r,c1+i),cell=sheet.cells[k];
            if((i&&(cell?.raw||cell?.xlsxValue))||!editableCell(r,c1+i))throw Error(k+' 셀을 덮어쓸 수 없습니다. 오른쪽을 비워 주세요.');
            const raw=/^[=']/.test(text)?"'"+text:text;
            updates.push({key:k,cell:{...cell,raw}});
          }
        }
        if(!updates.length)throw Error('선택한 범위에 해당 구분 기호가 없습니다.');
        if(apply(updates))el.remove();
      }catch(error){el.querySelector('[role=alert]').textContent=error.message;}
    }}]);
  const select=el.querySelector('select'),delimiter=()=>options[+select.value][1];
  const preview=()=>{
    const example=sheet.cells[address(r1,c1)]?.raw||'';
    el.querySelector('.split-preview').innerHTML=(example.startsWith('=')?'':example).split(delimiter()).slice(0,12).map(v=>'<span>'+esc(v)+'</span>').join('');
  };
  select.addEventListener('change',preview);preview();
}

export function traceReferences({raw,book,sheet,switchSheet,select,focusGrid,toast,modal,esc}){
  const refs=raw.startsWith('=')?formulaReferences(raw):[];
  if(!refs.length)return toast('이 셀의 수식에 직접 참조된 셀이 없습니다.');
  choose('참조되는 셀 추적',refs.map(r=>[r.sheet||sheet.name,r.text]),i=>{
    const r=refs[i],target=book.sheets.find(s=>s.name.toLowerCase()===(r.sheet||sheet.name).toLowerCase());
    if(!target||target.state&&target.state!=='visible')return toast('참조 시트를 표시할 수 없습니다.');
    if(target!==sheet&&!switchSheet(target.id))return;
    select(r.r1,r.c1,false,true);select(r.r2,r.c2,true);focusGrid();
  },{modal,esc});
}

export function protectionInfo({book,sheet,key,modal,esc}){
  modal('시트 보호 상태','<p>'+esc(sheet.name)+' · '+(sheetIsProtected(sheet)?'보호됨':'보호되지 않음')+'</p><p>'+key+' 셀은 '+
    (cellIsLocked(book,sheet,key)?'잠겨 있습니다.':'편집 잠금이 적용되지 않았습니다.')+'</p><p>보호 설정과 암호는 원본 Excel에서 관리하세요.</p>');
}
