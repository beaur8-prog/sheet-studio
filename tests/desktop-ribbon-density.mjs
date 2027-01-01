// Measure what is discoverable before the user scrolls a ribbon.
import {desktopSession,results} from './desktop-session.mjs';
import path from 'node:path';
import fs from 'node:fs/promises';
const tag=process.env.SHEET_STUDIO_AUDIT_NAME||'density';
const session=await desktopSession(),data=[];
const full=process.argv.includes('--full');
try{
 const page=await session.open({viewport:{width:800,height:480}});
 const widths=full?[640,720,768,790,799,800,820,848,850,851,875,899,900,930,959,960,961,980,984,990,995,999,1000,1023,1024,1030,1031,1060,1099,1100,1119,1120,1121,1152,1199,1200,1259,1260,1261,1280,1366,1420,1421,1440,1536,1920]:[640,799,800,850,900,960,1000,1024,1031,1120,1121,1200,1261,1280,1421,1536];
 const failures=[];
 for(const width of widths){
  await page.setViewportSize({width,height:width<=850?480:650});
  const status=await page.evaluate(async width=>{
   const ribbon=document.querySelector('#ribbon'),track=ribbon.parentElement;
   const frame=()=>new Promise(r=>requestAnimationFrame(r));
   const result=[];
   for(const button of document.querySelectorAll('.tabs [data-tab]')){
    const tab=button.dataset.tab;if(tab==='파일')continue;
    button.click();await frame();await frame();
    const groups=[...ribbon.querySelectorAll('.group')].map(g=>[g.querySelector('.group-label').textContent.trim(),Math.round(g.getBoundingClientRect().width)]);
    const right=ribbon.getBoundingClientRect().right;
    const partial=[],unseen=[],small=[];
    for(const el of ribbon.querySelectorAll('input,select,button')){
      const r=el.getBoundingClientRect();if(!r.width||!r.height||getComputedStyle(el).visibility==='hidden')continue;
      const name=el.dataset.action||el.title||el.id;
      if(r.right>right+1)(r.left>=right?unseen:partial).push(name);
      if((r.width<19||r.height<18)&&!el.closest('.paste-split')&&!el.classList.contains('launcher'))small.push(name);
    }
    result.push({width,tab,groups,overflow:Math.max(0,ribbon.scrollWidth-track.clientWidth),partial,unseen,small});
   }
   document.querySelector('[data-tab="홈"]').click();await frame();
   return result;
  },width);
  data.push(...status);
  failures.push(...status.filter(s=>s.width>=640&&(s.overflow||s.partial.length||s.unseen.length)));
  console.log(width,status.map(v=>v.tab.slice(0,2)+'+'+v.overflow).join(' '),'partial',status.reduce((n,v)=>n+v.partial.length,0));
  if([799,800,1024,1280].includes(width))await page.screenshot({path:path.join(results,tag+'-'+width+'.png')});
 }
 if(failures.length||session.errors.length)throw Error(JSON.stringify({failures:failures.slice(0,3),errors:session.errors}));
}finally{
 await fs.writeFile(path.join(results,tag+'.json'),JSON.stringify({data,errors:session.errors},null,2));await session.close();
}
