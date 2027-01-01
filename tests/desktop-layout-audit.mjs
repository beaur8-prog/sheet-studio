// node tests/desktop-layout-audit.mjs [--full]  (run after build)
import fs from 'node:fs/promises';
import path from 'node:path';
import assert from 'node:assert/strict';
import {desktopSession,results,settle} from './desktop-session.mjs';

const full=process.argv.includes('--full');
const session=await desktopSession();
const report={widths:[],tabs:0,controls:0,menus:0,dialogs:0,issues:[],errors:session.errors};
const tag=process.env.SHEET_STUDIO_AUDIT_NAME||'layout';
const artifact=name=>path.join(results,tag+'-'+name);
async function checkPage(page,size,theme) {
  const prefix={...size,theme};
  const issues=[];
  await page.setViewportSize(size);
  await page.evaluate(()=>new Promise(r=>requestAnimationFrame(()=>requestAnimationFrame(r))));
  const stat=await page.evaluate(()=>{
    const issues=[];
    let controls=0,tabs=0;
    const el=s=>document.querySelector(s);
    const rb=el('#ribbon');
    const canScroll=(n,axis)=>/scroll|auto/.test(getComputedStyle(n)[axis]);
    const label=b=>b.dataset?.action||b.id||b.getAttribute('aria-label')||b.textContent?.trim().slice(0,42);
    const hit=b=>{
      const {left,top,right,bottom}=b.getBoundingClientRect();
      const target=document.elementFromPoint((left+right)/2,(top+bottom)/2);
      return target===b||b.contains(target);
    };
    const check=(area,buttons)=>{
      for(const b of buttons){
        const r=b.getBoundingClientRect();
        if(!r.width||!r.height||getComputedStyle(b).visibility==='hidden')continue;
        controls++;
        if(!b.disabled&&!hit(b)){
          b.scrollIntoView({block:'nearest',inline:'nearest'});
          if(!hit(b))issues.push([area,'obscured',label(b)]);
        }
        if(b.tagName==='BUTTON'&&b.scrollHeight-b.clientHeight>2&&!canScroll(b,'overflowY'))
          issues.push([area,'label height',label(b),b.scrollHeight-b.clientHeight]);
        if(b.tagName==='BUTTON'&&b.scrollWidth-b.clientWidth>2&&!canScroll(b,'overflowX'))
          issues.push([area,'label width',label(b),b.scrollWidth-b.clientWidth]);
      }
    };
    check('chrome',document.querySelectorAll('.titlebar button,.tabs button,.titlebar input,.formula-bar button,footer button,footer input,.sheets button'));
    for(const tab of document.querySelectorAll('.tab:not(.tab-file)')){
      tab.click();tabs++;
      const name=tab.dataset.tab;
      if(!tab.classList.contains('active')||!rb.offsetHeight)issues.push([name,'inactive']);
      rb.scrollLeft=0;
      if(rb.scrollWidth-rb.clientWidth>1&&(innerWidth>=984||!canScroll(rb,'overflowX')))issues.push([name,'ribbon width',rb.scrollWidth-rb.clientWidth]);
      if(rb.scrollHeight-rb.clientHeight>1)issues.push([name,'ribbon height',rb.scrollHeight-rb.clientHeight]);
      check(name,rb.querySelectorAll('button,select,input'));
      for(const group of rb.querySelectorAll('.group-label')){
        if(group.scrollWidth-group.clientWidth>2||group.scrollHeight-group.clientHeight>2)
          issues.push([name,'group label',label(group)]);
      }
    }
    el('.tab-file').click();
    check('파일',document.querySelectorAll('.file-screen button'));
    el('[data-back]')?.click();
    if(el('#app').inert)issues.push(['파일','blocked after close']);
    el('[data-tab="홈"]').click();
    const offset=document.documentElement.getBoundingClientRect();
    if(Math.abs(offset.left)>1||Math.abs(offset.top)>1)issues.push(['chrome','page scrolled']);
    return {issues,controls,tabs};
  });
  report.tabs+=stat.tabs;report.controls+=stat.controls;
  report.widths.push(prefix);
  if(stat.issues.length)issues.push(...stat.issues);
  if([800,984,1000,1280,1536].includes(size.width)) {
    await page.screenshot({path:artifact(theme+'-'+size.width+'.png'),scale:'css'});
  }
  for(const issue of issues)report.issues.push({...prefix,issue});
}
async function overlayAudit(page,size) {
  await page.setViewportSize(size);
  const openers={
    '홈':['quick-menu','paste-special','borders','fill-color','text-color','conditional','styles-menu','insert-menu','delete-menu','cell-format-menu','fill-menu','clear-menu','sort-menu','find'],
    '삽입':['pivot','table-style','chart-insert','cell-link','note','print-headers','symbols'],
    '페이지 레이아웃':['print-margins','orientation-menu','paper-menu','area-menu','break-menu','print-titles','page-setup','print'],
    '수식':['function','aggregate-menu','recent-menu','category:재무','other-menu','name-manager','define-name'],
    '데이터':['sort-menu','split-column','remove-duplicates','validation','outline-menu'],
    '검토':['find','compatibility','protection-info','rename-book'],
    '보기':['zoom-dialog','freeze-menu','sheet-menu'],
    '개발 도구':['macro-help'],
    '도움말':['ribbon-help','commands','shortcuts','about']
  };
  const issue=(tab,id,items)=>{for(const item of items)report.issues.push({...size,issue:[tab,id,...item]});};
  const opened=async(tab,id)=>{
    const out=await page.evaluate(()=>{
      const m=document.querySelector('.backdrop .modal,.backdrop .function-library,.backdrop>[role=dialog],.menu,.filter-popup');
      if(!m)return;
      const issues=[];
      // A collapsed <details> can retain its last layout metrics in Chromium.
      // Open the disclosure first so the hit test checks the actual interactive state.
      for(const section of m.querySelectorAll('details'))section.open=true;
      const coords=b=>[b.left,b.top,b.right,b.bottom].map(Math.round);
      const r=m.getBoundingClientRect();
      if(r.left< -1||r.top< -1||r.right>innerWidth+1||r.bottom>innerHeight+1)issues.push(['outside',...coords(r)]);
      const name=n=>n.id||n.dataset.action||n.getAttribute('aria-label')||n.textContent.trim().slice(0,35);
      const hit=n=>{
        const a=n.getBoundingClientRect();
        const t=document.elementFromPoint((a.left+a.right)/2,(a.top+a.bottom)/2);
        return t&&(n===t||n.contains(t));
      };
      let controls=0;
      for(const b of m.querySelectorAll('button:not(:disabled),input:not(:disabled),select:not(:disabled),textarea:not(:disabled)')){
        if(!b.checkVisibility({visibilityProperty:true,contentVisibilityAuto:true,opacityProperty:true})||!b.getClientRects().length)continue;
        if(b.clientWidth<2||b.clientHeight<2)continue;
        controls++;
        if(!hit(b)){
          b.scrollIntoView({block:'nearest',inline:'nearest'});
          if(!hit(b))issues.push(['obscured',name(b)]);
        }
      }
      return {isMenu:m.classList.contains('menu'),issues:issues.slice(0,10),controls};
    });
    if(out){
      if(out.isMenu)report.menus++;else report.dialogs++;
      report.controls+=out.controls;
      if(out.issues.length){
        issue(tab,id,out.issues);
        await page.screenshot({path:artifact(size.width+'-'+id.replace(/:/g,'-')+'.png')});
      }
    }else if(id.endsWith('-menu')||['validation','page-setup','function','commands','about','context'].includes(id)){
      issue(tab,id,[['did not open']]);
    }
    await page.keyboard.press('Escape');
    const remains=await page.evaluate(()=>!!document.querySelector('.menu,.backdrop,#app[inert]'));
    if(remains){
      issue(tab,id,[['Escape failed']]);
      await page.evaluate(()=>{document.querySelector('[data-close],.menu button[data-action="dummy"]')?.click();document.querySelector('.menu')?.remove();document.querySelector('.backdrop')?.remove();});
    }
    return out;
  };
  for(const [tab,names] of Object.entries(openers)){
    await page.locator('[data-tab="'+tab+'"]').click();
    for(const id of names){
      const button=page.locator((id==='quick-menu'?'.quick':'#ribbon')+' [data-action="'+id+'"]').first();
      if(!await button.count()) {issue(tab,id,[['missing']]);continue;}
      if(await button.isDisabled())continue;
      await button.click({timeout:10000});
      await page.locator('.workbook-busy').waitFor({state:'detached'});
      await opened(tab,id);
    }
  }
  const bounds=await page.locator('#grid-shell').boundingBox();
  for(const x of [bounds.x+55,bounds.x+bounds.width-25]){
    for(const y of [bounds.y+38,bounds.y+bounds.height-30]){
      await page.mouse.click(x,y,{button:'right'});await opened('grid','context');
    }
  }
  await settle(page);
}
try{
  const page=await session.open();
  const widths=full?[640,720,768,800,849,850,851,900,959,960,961,980,984,992,999,1000,1024,1030,1031,1119,1120,1121,1152,1259,1260,1261,1279,1280,1281,1366,1419,1420,1421,1440,1536,1600,1920,2560]:[800,960,984,1000,1031,1121,1261,1280,1281,1421,1536];
  for(const theme of full?['light','dark']:['light']){
    if(theme==='dark'){
      await page.locator('[data-tab="보기"]').click();
      await page.locator('#ribbon [data-action="theme"]').click();
      assert.equal(await page.locator('body.light').count(),0);
    }
    for(const width of widths)await checkPage(page,{width,height:width<980?480:width<1152?610:768},theme);
    console.log(theme,report.tabs,'tabs,',report.controls,'controls,',report.issues.length,'findings');
  }
  for(const [width,height] of (full?[[800,480],[984,610],[1000,650],[1366,768],[1920,1080]]:[[984,610],[1280,720]])){
    await overlayAudit(page,{width,height});
    console.log(width,report.menus,'menus,',report.dialogs,'dialogs,',report.issues.length,'findings');
  }
  if(full)for(const deviceScaleFactor of [1.25,1.5,1.75,2]){
    const p=await session.open({deviceScaleFactor});
    for(const width of [984,1024,1121,1261,1366,1536])await checkPage(p,{width,height:650},deviceScaleFactor+'x');
    await p.context().close();
  }
}finally{
  await fs.writeFile(artifact('report.json'),JSON.stringify(report,null,2));
  await session.close();
}
console.log('TOTAL',report.tabs,report.menus,report.dialogs,report.controls,report.issues.length,report.errors.length);
console.log([...new Set(report.issues.map(i=>JSON.stringify(i.issue)))].slice(0,65));
assert.deepEqual(report.errors,[]);
assert.equal(report.issues.length,0);
