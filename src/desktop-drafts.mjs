// One journal per desktop window slot. Text is never applied to a workbook by
// loading the journal. Only an explicit user action may return it to the editor.
const key='sheet-studio.desktop-entry.v1';
const limit=8;
const valid=item=>item&&typeof item==='object'&&
  ['documentId','sheetId','book','sheet','ref','original','text'].every(k=>typeof item[k]==='string'&&item[k].length<=65536)&&
  /^[A-Z]{1,3}[1-9]\d{0,6}$/.test(item.ref)&&Number.isSafeInteger(item.time)&&item.time>0;

export function createDesktopDrafts(storage,onError=()=>{}){
  let previous=[],pending=[],current=null,failed=false;
  function report(){if(!failed)onError();failed=true;}
  try{
    const values=JSON.parse(storage.getItem(key)||'[]');
    if(Array.isArray(values))previous=values.filter(valid).slice(0,limit);
  }catch{report();}
  function persist(){
    // A queued edit is not protected by IndexedDB until its transaction completes.
    // Keep a bounded tail even when cells are typed faster than the recovery flush.
    const values=[...(current?[current]:[]),...pending,...previous].slice(0,limit);
    try{
      if(values.length||!storage.removeItem)storage.setItem(key,JSON.stringify(values));
      else storage.removeItem(key);
      failed=false;return true;
    }catch{report();return false;}
  }
  return {
    list:()=>previous.slice(),
    record(entry){
      if(entry.original===entry.text){if(current){current=null;persist();}return true;}
      const next={...entry,time:Date.now()};
      if(!valid(next)){report();return false;}
      current=next;return persist();
    },
    finish(committed){
      if(!current)return;
      if(committed)pending=[current,...pending].slice(0,limit);
      current=null;
      if(!committed)persist();
    },
    saved(){
      if(pending.length){pending=[];persist();}
    },
    forget(entry){
      const old=previous;
      previous=previous.filter(item=>item!==entry);
      if(persist())return true;
      previous=old;return false;
    }
  };
}

export function showDrafts({journal,modal,restore,esc,refresh}){
  const entries=journal.list();
  if(!entries.length)return;
  const options=entries.map((entry,i)=>'<option value="'+i+'">'+esc(entry.book+' · '+entry.sheet+'!'+entry.ref+' · '+new Date(entry.time).toLocaleString('ko-KR'))+'</option>').join('');
  const body='<label>중단된 입력<select id="draft-choice">'+options+'</select></label>'+
    '<label>입력 내용<textarea readonly rows="4" id="draft-text"></textarea></label>'+
    '<p id="draft-hint"></p>';
  const dialog=modal('셀 입력 복구',body,[
    {label:'목록에서 삭제',danger:true,action:()=>{
      if(journal.forget(entry())){dialog.remove();refresh();}
    }},
    {label:'편집 계속',primary:true,action:()=>{
      const selected=entry();
      if(!restore(selected,false))return update();
      dialog.remove();
      if(restore(selected,true))journal.forget(selected);
      refresh();
    }}
  ]);
  dialog.classList.add('entry-recovery');
  const select=dialog.querySelector('#draft-choice'),entry=()=>entries[+select.value];
  function update(){
    const available=restore(entry(),false);
    const text=dialog.querySelector('#draft-text');
    text.value=entry().text;
    text.placeholder='빈 내용으로 변경';
    dialog.querySelector('.primary').disabled=!available;
    dialog.querySelector('#draft-hint').textContent=available
      ?'편집을 계속한 뒤 Enter로 확정하거나 Esc로 취소하세요.'
      :'원래 문서와 셀 내용이 일치할 때만 편집을 계속할 수 있습니다. 파일 메뉴에서 이전 문서를 복구하거나 위 내용을 복사하세요.';
  }
  select.addEventListener('change',update);
  update();
}
