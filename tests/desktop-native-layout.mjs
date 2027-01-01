// Check Windows non-client bounds and hit targets at actual Electron DPI scales.
import {_electron} from 'playwright';
import fs from 'node:fs/promises';
import path from 'node:path';
import {createRequire} from 'node:module';
import assert from 'node:assert/strict';
import {root,results,settle} from './desktop-session.mjs';

const native=process.env.SHEET_STUDIO_EXECUTABLE;
const executablePath=native||createRequire(import.meta.url)('electron');
const tag=process.env.SHEET_STUDIO_AUDIT_NAME||'native-layout';
const full=process.argv.includes('--full');
const scales=full?[1,1.25,1.5,1.75,2]:[1.25];
const report={views:[],errors:[],checks:0};
await fs.mkdir(path.join(root,'.package'),{recursive:true});
await fs.mkdir(results,{recursive:true});
for(const scale of scales){
  const profile=await fs.mkdtemp(path.join(root,'.package','dpi-'));
  const env={...process.env,SHEET_STUDIO_DATA:profile,STUDIO_DISABLE_UPDATES:'1'};
  delete env.ELECTRON_RUN_AS_NODE;
  let app;
  try{
    app=await _electron.launch({executablePath,args:['--force-device-scale-factor='+scale,...(native?[]:[root])],env,timeout:100000});
    const page=await app.firstWindow({timeout:90000});
    page.on('pageerror',e=>report.errors.push(e.message));
    page.setDefaultTimeout(30000);
    const state=await app.evaluate(({BrowserWindow,screen,app})=>{
      const w=BrowserWindow.getAllWindows()[0];
      w.webContents.setBackgroundThrottling(false);w.hide();
      return {version:app.getVersion(),profile:app.getPath('userData'),bounds:w.getBounds(),
        area:screen.getDisplayMatching(w.getBounds()).workArea,minimum:w.getMinimumSize()};
    });
    assert.equal(state.profile,profile);delete state.profile;
    report.version=state.version;console.log('DPI',scale,state.area.width,state.area.height,state.minimum);
    if(state.bounds.width>state.area.width+2||state.bounds.height>state.area.height+2||
      state.minimum[0]>state.area.width||state.minimum[1]>state.area.height)report.errors.push({scale,state});
    await page.waitForSelector('.cell');await settle(page);
    await page.fill('#book-title','긴 문서 이름 한글 보고서 '.repeat(14));await page.press('#book-title','Enter');
    const sizes=[[800,480],[995,610],[state.area.width,state.area.height]];
    for(const [width,height] of sizes){
      await app.evaluate(({BrowserWindow},size)=>{
        const w=BrowserWindow.getAllWindows()[0];
        w.setSize(...size);
      },[Math.min(state.area.width,width),Math.min(state.area.height,height)]);
      await settle(page);
      const metrics=await page.evaluate(async()=>{
        const query=selector=>document.querySelector(selector);
        const frame=()=>new Promise(resolve=>requestAnimationFrame(resolve));
        const round=rect=>[rect.x,rect.y,rect.width,rect.height].map(Math.round);
        const errors=[];
        let checks=0;
        const overlay=navigator.windowControlsOverlay;
        const reserved=overlay?.getTitlebarAreaRect();
        const right=reserved?.width?reserved.right:innerWidth-138;
        const caption=query('.window-caption').getBoundingClientRect(),tools=query('.quick').getBoundingClientRect();
        if(caption.left<tools.right-1||caption.right>right+1)errors.push(['caption',round(caption),round(tools),right]);
        if(getComputedStyle(query('.titlebar')).webkitAppRegion!=='drag')errors.push(['drag surface']);
        function check(b){
          const rect=b.getBoundingClientRect();
          if(!rect.width||!rect.height||getComputedStyle(b).visibility==='hidden')return;
          checks++;
          const hit=document.elementFromPoint(rect.x+rect.width/2,rect.y+rect.height/2);
          if(rect.left< -1||rect.right>innerWidth+1||rect.top< -1||rect.bottom>innerHeight+1||!b.contains(hit)){
            errors.push([b.id||b.title||b.dataset.tab||b.dataset.action||b.textContent.slice(0,24),round(rect),hit?.tagName]);
          }
          if(b.closest('.titlebar')&&(getComputedStyle(b).webkitAppRegion!=='no-drag'||rect.right>right+1))errors.push(['overlaid title control',b.id||b.title]);
        }
        for(const b of document.querySelectorAll('.titlebar :is(input,button),.tabs button,.formula-bar :is(input,button),.sheetbar button,.statusbar :is(input,button)'))check(b);
        const ribbon=query('#ribbon'),arrow=query('[data-ribbon-scroll="1"]'),back=query('[data-ribbon-scroll="-1"]');
        const tabs=Array.from(document.querySelectorAll('[data-tab]')).filter(b=>b.dataset.tab!=='파일');
        let scrolls=0;
        for(const tab of tabs){
          tab.click();await frame();await frame();
          if(!ribbon.offsetHeight||query('#grid').clientHeight<64)errors.push(['grid height',tab.dataset.tab]);
          if(ribbon.scrollWidth>ribbon.clientWidth+2){
            check(arrow);check(back);
            if(arrow.hidden||back.hidden)errors.push(['missing scroll',tab.dataset.tab]);
            for(let i=0;i<8&&!arrow.disabled;i++){arrow.click();scrolls++;}
            if(ribbon.scrollWidth-ribbon.clientWidth-ribbon.scrollLeft>2)errors.push(['last group',tab.dataset.tab]);
            for(let i=0;i<8&&!back.disabled;i++)back.click();
            if(ribbon.scrollLeft>1)errors.push(['first group',tab.dataset.tab]);
          }
        }
        query('[data-tab="홈"]').click();await frame();await frame();
        return {width:innerWidth,height:innerHeight,dpr:devicePixelRatio,overlay:reserved&&round(reserved),
          caption:round(caption),tabs:tabs.length,scrolls,checks,errors};
      });
      if(Math.abs(metrics.dpr-scale)>.02)report.errors.push(['scale',scale,metrics.dpr]);
      report.views.push({scale,...metrics});report.checks+=metrics.checks;
      if(metrics.errors.length)report.errors.push({scale,width,height,errors:metrics.errors});
      console.log('VIEW',metrics.width,metrics.height,metrics.overlay,metrics.checks,metrics.errors.length,JSON.stringify(metrics.errors.slice(0,3)));
      for(const edge of ['right','left']){
        const status=await page.evaluate(edge=>{
          const grid=document.querySelector('#grid').getBoundingClientRect();
          const x=edge==='right'?grid.right-45:grid.x+60,y=grid.bottom-35;
          const target=document.elementFromPoint(x,y);
          target.dispatchEvent(new MouseEvent('contextmenu',{clientX:x,clientY:y,bubbles:true,cancelable:true}));
          const menu=document.querySelector('.menu');
          if(!menu)return {missing:true};
          const area=navigator.windowControlsOverlay?.getTitlebarAreaRect();
          const panel=menu.getBoundingClientRect();
          const first=menu.querySelector('button').getBoundingClientRect();
          return {edge,top:panel.top,right:Math.ceil(panel.right),bottom:panel.bottom,
           overlap:!!area?.height&&first.top<area.bottom&&first.right>area.right,drag:!!area?.height&&first.top<area.bottom&&getComputedStyle(menu).webkitAppRegion!=='no-drag'};
        },edge);
        report.checks++;
        if(status.missing||status.overlap||status.drag||status.bottom>metrics.height+1)report.errors.push(['context',scale,width,height,status]);
        const first=page.locator('.menu button').first();
        if(await first.count()){
          await page.keyboard.press('End');
          const visible=await page.locator('.menu button').last().evaluate(button=>{
            const rect=button.getBoundingClientRect();
            return button===document.activeElement&&button.contains(document.elementFromPoint(rect.x+rect.width/2,rect.y+rect.height/2));
          });
          if(!visible)report.errors.push(['context last item',scale,width,height,edge]);
          report.checks++;await page.keyboard.press('Escape');
        }
      }
      await page.locator('.quick [data-action="quick-menu"]').click();
      await page.keyboard.press('End');await page.keyboard.press('Enter');
      const el=page.getByRole('dialog',{name:'키보드 단축키'});
      await el.waitFor();
      const okay=await el.evaluate(el=>{
        const b=el.querySelector('[data-close]'),rect=b.getBoundingClientRect();
        return rect.bottom<=innerHeight+1&&b.contains(document.elementFromPoint(rect.x+rect.width/2,rect.y+rect.height/2));
      });
      report.checks++;if(!okay)report.errors.push(['shortcuts close',scale,width,height]);
      if(width===800){
        const png=await app.evaluate(async({BrowserWindow})=>{
          const wc=BrowserWindow.getAllWindows()[0].webContents;
          return (await wc.capturePage(undefined,{stayHidden:true,stayAwake:true})).toPNG().toString('base64');
        });
        await fs.writeFile(path.join(results,tag+'-'+scale+'.png'),Buffer.from(png,'base64'));
      }
      await page.keyboard.press('Escape');
      await page.keyboard.press('Control+F1');await page.waitForSelector('#ribbon.collapsed',{state:'attached'});
      await page.keyboard.press('Control+F1');await page.waitForSelector('#ribbon',{state:'visible'});
      report.checks+=2;
    }
    await page.evaluate(()=>sheetStudio.flushRecovery());
  }finally{
    await fs.writeFile(path.join(results,tag+'.json'),JSON.stringify(report,null,2));
    if(app)await app.close().catch(()=>{});
    await fs.rm(profile,{recursive:true,force:true,maxRetries:6,retryDelay:200}).catch(e=>console.warn(e.message));
  }
}
console.log('NATIVE',report.views.length,'views',report.checks,'checks',report.errors.length,'errors');
assert.deepEqual(report.errors,[]);
