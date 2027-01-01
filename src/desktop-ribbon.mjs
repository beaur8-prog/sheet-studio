import './desktop-ribbon.css';

const sizes = [8,9,10,11,12,14,16,18,20,22,24,26,28,36,48,72];
export function stepSize(current, grow) {
  return grow ? sizes.find(n => n > current) ?? Math.min(current+1,4096)
    : sizes.findLast(n => n < current) ?? Math.max(current-1,1);
}

export function desktopHome({group,btn,ib,icon}) {
  const row = html => '<div class="row">'+html+'</div>';
  const stack = html => '<div class="stack">'+html+'</div>';
  const large = (id,label,img) => btn(id,label,img,'large-btn');
  const launch = (name,id,html) => group(name,stack(html)+ib('dialog-'+id,name+' 설정','expand').replace('icon-btn','icon-btn launcher'));
  const color = (id,label,img) => `<button class="color-input" id="${id}" data-action="${id}" aria-label="${label}" title="${label}">${img}</button>`;
  const letter = (id,label,char) => `<button class="icon-btn font-${id}" data-action="${id}" aria-label="${label}" title="${label}">${char}</button>`;
  const fonts = '<select id="font-family" class="font-select" aria-label="글꼴">'+['맑은 고딕','Aptos','Arial','Georgia','Consolas'].map(f=>'<option>'+f+'</option>').join('')+'</select>';
  const size = '<select id="font-size" class="font-size" aria-label="글꼴 크기">'+sizes.map(n=>'<option>'+n+'</option>').join('')+'</select>';
  const number = '<select id="number-format" class="format-select" aria-label="표시 형식"><option value="general">일반</option><option value="number">숫자</option><option value="currency">통화</option><option value="accounting">회계</option><option value="percent">백분율</option><option value="date">날짜</option></select>';
  return group('클립보드',
    '<div class="paste-split">'+large('paste','붙여넣기','paste')+ib('paste-special','선택하여 붙여넣기','chevron')+'</div>'+
    stack(btn('cut','잘라내기','cut')+btn('copy','복사','copy')+btn('format-painter','서식 복사','paint'))) +
    launch('글꼴','font',
      row(fonts+size+letter('grow','글꼴 크기 늘리기','A<sup>⌃</sup>')+letter('shrink','글꼴 크기 줄이기','A<sup>⌄</sup>'))+
      row(letter('bold','굵게 (Ctrl+B)','B')+letter('italic','기울임꼴 (Ctrl+I)','I')+letter('underline','밑줄 (Ctrl+U)','U')+
      '<i></i>'+ib('borders','테두리','grid')+'<i></i>'+color('fill-color','채우기 색',icon('fill'))+color('text-color','글꼴 색','A'))) +
    launch('맞춤','alignment',
      row(ib('vertical-top','위쪽 맞춤','top')+ib('vertical-middle','가운데 맞춤','middle')+ib('vertical-bottom','아래쪽 맞춤','bottom')+'<i></i>'+btn('wrap','자동 줄 바꿈','wrap'))+
      row(ib('align-left','왼쪽 맞춤','left')+ib('align-center','가로 가운데 맞춤','center')+ib('align-right','오른쪽 맞춤','right')+'<i></i>'+btn('merge','병합하고 가운데 맞춤','merge'))) +
    launch('표시 형식','number',number+row(letter('currency','통화','₩')+letter('percent','백분율','%')+letter('number','숫자',',')+'<i></i>'+letter('decimals','소수 두 자리','0.00'))) +
    group('스타일',large('conditional','조건부 서식','conditional')+large('table-style','표 서식','table')+
      large('styles-menu','셀 스타일','styles')+'<div class="style-gallery">'+
      [['style-good','좋음','green'],['style-bad','나쁨','red'],['style-note','보통','gold']].map(([id,label,cls])=>`<button class="style-chip ${cls}" data-action="${id}">${label}</button>`).join('')+'</div>','compact-commands')+
    group('셀',btn('insert-menu','삽입','insert','large-btn','셀 삽입 메뉴')+btn('delete-menu','삭제','delete','large-btn','셀 삭제 메뉴')+large('cell-format-menu','서식','format'),'compact-commands')+
    group('편집',stack(btn('autosum','자동 합계','sum')+btn('fill-menu','채우기','down')+btn('clear-menu','지우기','erase'))+
      large('sort-menu','정렬 및 필터','sort')+large('find','찾기 및 선택','search'));
}

export const menus = {
  'quick-menu': [['new','새 통합 문서','file','Ctrl+N'],['open','열기','open','Ctrl+O'],['save','저장','save','Ctrl+S'],['print','인쇄 / PDF','print'],'-',['theme','테마 전환','moon'],['shortcuts','키보드 단축키','grid']],
  'insert-menu': [['insert-row','시트 행 삽입','insert'],['insert-col','시트 열 삽입','insert'],['add-sheet','시트 삽입','plus']],
  'fill-menu': [['fill-down','아래쪽','down','Ctrl+D'],['fill-right','오른쪽','chevron','Ctrl+R']],
  'clear-menu': [['clear','내용 지우기','erase','Delete'],['clear-format','서식 지우기','paint']],
  'styles-menu': [['style-good','좋음'],['style-bad','나쁨'],['style-note','보통'],'-',['clear-format','직접 서식 초기화','erase']],
};

function ribbonScrollControls(ribbon,icon) {
  const track=document.createElement('div');
  track.className='ribbon-track';
  ribbon.before(track);
  const arrow=(dir,title)=>{
    const b=document.createElement('button');
    b.type='button';
    b.dataset.ribbonScroll=dir;
    b.title=title;
    b.hidden=true;
    b.setAttribute('aria-label',title);
    b.setAttribute('aria-controls','ribbon');
    b.innerHTML=icon('chevron');
    b.addEventListener('click',()=>{ribbon.scrollLeft+=dir*Math.max(120,ribbon.clientWidth-120);update();});
    return b;
  };
  const prev=arrow(-1,'리본 왼쪽으로 이동'),next=arrow(1,'리본 오른쪽으로 이동');
  track.append(prev,ribbon,next);
  function update(){
    const max=ribbon.scrollWidth-ribbon.clientWidth;
    prev.disabled=ribbon.scrollLeft<1;
    next.disabled=ribbon.scrollLeft>=max-1;
  }
  function measure(){
    // Compare the full content to the track, independent of the two arrows.
    const show=ribbon.offsetHeight>0 && ribbon.scrollWidth>track.clientWidth+1;
    prev.hidden=next.hidden=!show;
    update();
  }
  new ResizeObserver(measure).observe(track);
  new MutationObserver(measure).observe(ribbon,{childList:true,attributes:true,attributeFilter:['class']});
  ribbon.addEventListener('scroll',update,{passive:true});
  document.fonts.ready.then(measure);
}
export function desktopChrome({icon,ib,action,render,focusGrid}) {
  const get = s=>document.querySelector(s);
  document.body.classList.add('desktop-sheet');
  const search=get('.search-command');
  search.dataset.action='commands';
  search.innerHTML=icon('idea')+'<span>수행할 작업을 알려 주세요.</span>';
  search.title='명령 검색 (Alt+Q)';
  search.setAttribute('aria-label',search.title);
  const right=get('.tab-right'),quick=get('.quick'),brand=get('.brand');
  right.replaceChildren();
  right.before(search);
  quick.prepend(get('.brand-mark'));
  quick.insertAdjacentHTML('beforeend',ib('quick-menu','빠른 실행 도구 모음','more'));
  const caption=document.createElement('div');
  caption.className='window-caption';
  caption.append(get('#book-title'),document.createTextNode(' — '),brand);
  get('.titlebar').append(caption);
  const dot=get('.status-dot');
  dot.parentElement.replaceChildren(dot,get('#save-state'));
  get('.tab-right').insertAdjacentHTML('beforeend',ib('collapse','리본 메뉴 축소 (Ctrl+F1)','up'));
  get('#zoom').insertAdjacentHTML('afterend',ib('zoom-in','확대','plus'));
  get('.zoom [data-action="zoom-out"]').innerHTML=icon('minus');
  get('.sheet-hint').remove();
  get('.tabs').addEventListener('dblclick',e=>{
    if(e.target.closest('.tab:not(.tab-file)'))action('collapse');
  });
  ribbonScrollControls(get('#ribbon'),icon);
  get('#ribbon').addEventListener('wheel',e=>{
    const el=e.currentTarget;
    if(el.scrollWidth>el.clientWidth && !e.ctrlKey && !e.deltaX && e.deltaY) {
      el.scrollLeft+=e.deltaY;
      e.preventDefault();
    }
  },{passive:false});
  return () => {
    const collapsed=get('#ribbon').classList.toggle('collapsed');
    const toggle=get('.tab-right [data-action="collapse"]');
    toggle.title=(collapsed?'리본 메뉴 펼치기':'리본 메뉴 축소')+' (Ctrl+F1)';
    toggle.setAttribute('aria-label',toggle.title);
    render();
    focusGrid();
  };
}

export function fileScreen({book,esc,icon,focusGrid}) {
  const overlay=document.createElement('div');
  overlay.className='backdrop file-screen';
  const macro=!!book.nativeSource;
  const primary=macro?'Excel 매크로 사용 통합 문서 (*.xlsm)':'Excel 통합 문서 (*.xlsx)';
  const item=(id,label,img,key='')=>`<button data-action="${id}">${icon(img)}<span>${label}</span><kbd>${key}</kbd></button>`;
  overlay.innerHTML=`<section role="dialog" aria-modal="true" aria-label="파일">
    <nav aria-label="파일 작업"><button data-back title="돌아가기 (Esc)" aria-label="돌아가기">${icon('back')}</button>
    ${item('new','새로 만들기','file','Ctrl+N')}${item('open','열기','open','Ctrl+O')}${item('save','저장','save','Ctrl+S')}
    ${item('print','인쇄 / PDF','print')}${item('recover','이전 문서 복구','undo')}<hr>
    ${item('vba','Excel에서 VBA 실행','formula')}${item('demo','예제 통합 문서','table')}
    <div class="file-bottom">${item('shortcuts','키보드 단축키','grid')}${item('about','앱 정보','info')}</div></nav>
    <article><h1>다른 이름으로 저장</h1>
    <div class="file-title">${icon('table')}<strong>${esc(book.name)}</strong><span>시트 ${book.sheets.length}개</span></div>
    <h2>기본 형식</h2>
    ${item(macro?'save-xlsm':'save-xlsx',primary,'save','Ctrl+S')}
    <h2>다른 파일 형식</h2>
    ${macro?item('save-xlsx','Excel 통합 문서 (*.xlsx) · 매크로 제외','table'):''}
    ${item('save-csv','CSV UTF-8 (*.csv)','file')}${item('save-json','Sheet Studio 문서 (*.sheet.json)','file')}
    </article></section>`;
  const app=document.querySelector('#app');
  app.inert=true;
  function close(){overlay.remove();app.inert=false;focusGrid();}
  overlay.addEventListener('click',e=>{if(e.target.closest('button'))close();});
  overlay.addEventListener('keydown',e=>{
    if(e.key==='Escape'){e.preventDefault();close();}
    if(e.ctrlKey && ['s','n','o'].includes(e.key.toLowerCase())){
      e.preventDefault();overlay.querySelector('[data-action="'+({s:'save',n:'new',o:'open'})[e.key.toLowerCase()]+'"]').click();
    }
    if(e.key==='Tab'){
      const buttons=[...overlay.querySelectorAll('button')],index=buttons.indexOf(document.activeElement);
      e.preventDefault();buttons[(index+buttons.length+(e.shiftKey?-1:1))%buttons.length].focus();
    }
    e.stopPropagation();
  });
  document.body.append(overlay);
  overlay.querySelector('[data-back]').focus();
}

export function commandSearch({ribbonHTML,modal,esc,action,icon}) {
  const commands=new Map([['find','찾기 및 바꾸기'],['save','저장'],['open','열기'],['new','새 통합 문서'],['cell-format','셀 서식']]);
  const fragment=document.createElement('template');
  for(const t of document.querySelectorAll('.tab:not(.tab-file)')){
    fragment.innerHTML=ribbonHTML(t.dataset.tab);
    for(const b of fragment.content.querySelectorAll('[data-action]')){
      const id=b.dataset.action;
      if(!commands.has(id))commands.set(id,b.title||b.textContent);
    }
  }
  for(const rows of Object.values(menus))for(const row of rows)if(row!=='-')commands.set(row[0],row[1]);
  const box=modal('명령 검색','<input type="search" aria-label="명령 검색" placeholder="명령 이름 입력"><div class="command-results"></div>');
  box.classList.add('command-search');
  const input=box.querySelector('input'),results=box.querySelector('.command-results');
  function refresh(){
    const key=input.value.replaceAll(' ','').toLowerCase();
    results.innerHTML=[...commands].filter(([,label])=>label.replaceAll(' ','').toLowerCase().includes(key))
      .map(([id,label])=>`<button data-command="${id}">${icon('chevron')}${esc(label)}</button>`).join('')||'<p>일치하는 명령이 없습니다.</p>';
    results.scrollTop=0;
  }
  results.addEventListener('click',e=>{
    const b=e.target.closest('button');if(!b)return;
    const id=b.dataset.command;box.remove();
    action(id);
  });
  input.addEventListener('input',refresh);
  box.addEventListener('keydown',e=>{
    if(e.isComposing||e.keyCode===229)return;
    if(e.key==='Enter'&&e.target===input){e.preventDefault();results.querySelector('button')?.click();}
    if(e.key==='ArrowDown'||e.key==='ArrowUp'){
      e.preventDefault();
      (e.target===input?results.firstElementChild:e.key==='ArrowDown'?e.target.nextElementSibling:e.target.previousElementSibling||input)?.focus();
    }
  });
  refresh();
}
