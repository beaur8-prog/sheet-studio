// Android-only chrome. Keep the real controls mounted: paging and folding must
// not replace a focused input, change selection or enter the workbook history.
export function installAndroidAdaptiveMenu({root,getState,layoutChanged}){
 const body=document.body,tabs=root.querySelector('.tabs'),ribbon=root.querySelector('#ribbon');
 const choices={normal:{ribbon:true,tools:true},short:{ribbon:false,tools:false}};
 let short=false,desktop=false,viewer=false,temporary=false,frame=0,groups=[];
 const toggle=document.createElement('button');toggle.type='button';toggle.className='android-ribbon-toggle';toggle.setAttribute('aria-controls','ribbon');tabs.append(toggle);
 const pager=document.createElement('div');pager.className='android-ribbon-pager';pager.innerHTML='<button type="button" aria-label="이전 도구 그룹">‹</button><button type="button" aria-label="다음 도구 그룹">›</button>';
 const [previous,next]=pager.children;
 const active=()=>desktop||body.classList.contains('android-ribbon-open');
 const choice=()=>choices[short?'short':'normal'];
 function render(){
  const enabled=active()&&!viewer,opened=choice().ribbon||temporary;
  body.classList.toggle('android-short-window',short);
  body.classList.toggle('android-ribbon-collapsed',enabled&&!opened);
  body.classList.toggle('android-ribbon-temporary',enabled&&temporary);
  body.classList.toggle('android-quick-tools-collapsed',!choice().tools);
  toggle.hidden=!enabled;toggle.textContent=temporary?'⌖':opened?'⌃':'⌄';
  toggle.setAttribute('aria-label',temporary?'리본 메뉴 고정':opened?'리본 메뉴 접기':'리본 메뉴 펼치기');toggle.setAttribute('aria-expanded',String(opened));
  for(const button of root.querySelectorAll('[data-mobile=tools]')){
   button.setAttribute('aria-expanded',String(choice().tools));button.setAttribute('aria-label',choice().tools?'빠른 도구 접기':'빠른 도구 펼치기');
   button.setAttribute('aria-controls',button.classList.contains('android-entry-toggle')?'android-entry-tools':'android-quick-tools');
  }
  schedule();
 }
 function update(){
  frame=0;if(!ribbon.getClientRects().length)return;
  const rect=tabs.getBoundingClientRect();root.style.setProperty('--android-ribbon-top',rect.bottom-root.getBoundingClientRect().top+'px');
  const overflow=ribbon.scrollWidth>ribbon.clientWidth+1;pager.hidden=!overflow;
  previous.disabled=ribbon.scrollLeft<=1;next.disabled=ribbon.scrollLeft+ribbon.clientWidth>=ribbon.scrollWidth-1;
 }
 function schedule(){if(!frame)frame=requestAnimationFrame(update);}
 const observer=new ResizeObserver(schedule);observer.observe(ribbon);observer.observe(tabs);
 function mount(reset=false){
  const current=[...ribbon.querySelectorAll(':scope > .group')];
  if(current.length!==groups.length||current.some((group,i)=>group!==groups[i])){
   groups.forEach(group=>observer.unobserve(group));groups=current;groups.forEach(group=>observer.observe(group));reset=true;
  }
  if(pager.parentElement!==ribbon)ribbon.append(pager);
  if(reset)ribbon.scrollLeft=0;schedule();
 }
 const mutation=new MutationObserver(()=>mount());mutation.observe(ribbon,{childList:true});mount();
 function page(forward){
  const rect=ribbon.getBoundingClientRect(),start=rect.left+parseFloat(getComputedStyle(ribbon).paddingLeft),end=pager.getBoundingClientRect().left,width=Math.max(1,end-start);
  const boxes=groups.map(group=>group.getBoundingClientRect()),target=(forward?boxes:boxes.reverse()).find(group=>forward?group.right>end+1:group.left<start-1);
  let amount=forward?width:-width;
  if(target){const near=forward?target.left-start:target.right-end;amount=(forward?near>1:near< -1)?near:forward?target.right-end:target.left-start;}
  ribbon.scrollBy({left:Math.max(-width,Math.min(width,amount))});
 }
 pager.addEventListener('pointerdown',event=>event.preventDefault());pager.addEventListener('click',event=>{event.stopPropagation();const button=event.target.closest('button');if(button&&!button.disabled)page(button===next);});
 ribbon.addEventListener('scroll',schedule,{passive:true});
 ribbon.addEventListener('focusin',event=>{
  if(pager.contains(event.target))return;
  requestAnimationFrame(()=>{const rect=event.target.getBoundingClientRect(),start=ribbon.getBoundingClientRect().left,end=pager.hidden?ribbon.getBoundingClientRect().right:pager.getBoundingClientRect().left;if(rect.right>end)ribbon.scrollBy({left:rect.right-end+4});else if(rect.left<start)ribbon.scrollBy({left:rect.left-start-4});});
 });
 function toggleRibbon(){const opened=choice().ribbon||temporary;temporary=false;choice().ribbon=!opened;render();layoutChanged();}
 function toggleTools(){choice().tools=!choice().tools;render();layoutChanged();}
 toggle.addEventListener('pointerdown',event=>event.preventDefault());toggle.addEventListener('click',event=>{event.stopPropagation();if(temporary){temporary=false;choice().ribbon=true;render();layoutChanged();}else toggleRibbon();});
 root.addEventListener('pointerdown',event=>{if(event.target.closest('[data-mobile=tools]'))event.preventDefault();if(temporary&&!event.target.closest('.tabs,#ribbon')){temporary=false;render();}},true);
 window.addEventListener('blur',()=>{if(temporary){temporary=false;render();}});
 ribbon.addEventListener('click',event=>{const button=event.target.closest('button[data-action]');if(temporary&&button&&button.dataset.action!=='collapse'){temporary=false;render();}});
 document.addEventListener('keydown',event=>{
  if(viewer||event.defaultPrevented||event.isComposing||event.keyCode===229||getState().busy||getState().composing||document.querySelector('.backdrop,.menu,.filter-popup'))return;
  if(event.key==='F1'&&(event.ctrlKey||event.metaKey)&&!event.altKey){event.preventDefault();event.stopImmediatePropagation();if(active())toggleRibbon();else toggleTools();}
  else if(event.key==='Escape'&&temporary){event.preventDefault();event.stopImmediatePropagation();temporary=false;render();}
 },true);
 render();return {
  refresh(state){
   const next=state.height<480;
   if(next!==short||state.desktop!==desktop||state.viewer!==viewer){
    const focused=ribbon.contains(document.activeElement)&&document.activeElement.matches('input,select,textarea');
    temporary=next!==short&&focused;short=next;desktop=state.desktop;viewer=state.viewer;render();
   }else schedule();
  },
  tabChanged(){if(active()&&!choice().ribbon)temporary=true;render();mount(true);},
  toggleRibbon,toggleTools,
  touchRibbon(){body.classList.toggle('android-ribbon-open');temporary=false;render();layoutChanged();},
 };
}
