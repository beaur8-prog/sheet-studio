// Isolated desktop renderer for layout and durability checks. No user profile, downloads or external requests.
import {chromium} from 'playwright';
import {createServer} from 'node:http';
import fs from 'node:fs/promises';
import {existsSync} from 'node:fs';
import path from 'node:path';

export const root = path.resolve(import.meta.dirname, '..');
export const results = path.resolve(root, 'test-results', 'stability');
export async function desktopSession({dir = path.join(root,'dist'), ...options}={}) {
  await fs.mkdir(results,{recursive:true});
  await fs.access(path.join(dir,'index.html'));
  const mime = {'.html':'text/html','.css':'text/css','.js':'text/javascript','.mjs':'text/javascript','.json':'application/json','.png':'image/png','.svg':'image/svg+xml','.woff2':'font/woff2'};
  const server = createServer(async (req,res)=>{
    try {
      let pathname=decodeURIComponent(new URL(req.url,'http://127.0.0.1').pathname);
      if(pathname==='/') pathname='/index.html';
      const src=path.resolve(dir, '.'+pathname);
      if(!src.startsWith(path.resolve(dir)+path.sep)||req.headers.host!==address)throw Error();
      const bytes=await fs.readFile(src);
      res.writeHead(200,{'Content-Type':mime[path.extname(src)]||'application/octet-stream','Cache-Control':'no-store'});
      res.end(bytes);
    } catch {res.writeHead(404);res.end();}
  });
  await new Promise((resolve,reject)=>server.once('error',reject).listen(0,'127.0.0.1',resolve));
  const address='127.0.0.1:'+server.address().port;
  const url='http://'+address+'/';
  const executablePath=[process.env.SHEET_STUDIO_CHROMIUM,chromium.executablePath(),
    'C:/Program Files/Google/Chrome/Application/chrome.exe',
    'C:/Program Files (x86)/Microsoft/Edge/Application/msedge.exe'].find(p=>p&&existsSync(p));
  let browser;
  try {
    browser=await chromium.launch({executablePath,headless:true,args:['--disable-background-networking','--disable-component-update','--disable-sync','--no-first-run']});
    const errors=[];
    async function open({viewport={width:1280,height:720},initScript,...contextOptions}={}) {
      const context=await browser.newContext({viewport,locale:'ko-KR',...options,...contextOptions});
      await context.route('**/*',r=>r.request().url().startsWith(url)?r.continue():r.abort());
      if(initScript)await context.addInitScript(initScript);
      const page=await context.newPage();
      page.setDefaultTimeout(15000);
      page.on('pageerror',err=>errors.push(err.stack||err.message));
      page.on('crash',()=>errors.push('renderer crashed'));
      await page.goto(url);
      await page.waitForSelector('.cell',{timeout:60000});
      await page.evaluate(()=>document.fonts.ready);
      await settle(page);
      return page;
    }
    return {open,errors,browser,url,close:async()=>{try{await browser.close();}finally{server.close();}}};
  }catch(error){server.close();await browser?.close();throw error;}
}
export async function settle(page) {
  await page.locator('.workbook-busy').waitFor({state:'detached'});
  await page.evaluate(()=>sheetStudio.whenIdle());
}
export async function navigate(page,ref) {
  await page.fill('#name-box',ref);
  await page.press('#name-box','Enter');
}
export async function enter(page,ref,value) {
  await navigate(page,ref);
  await page.keyboard.press('F2');
  await page.fill('#editor',value);
  await page.press('#editor','Enter');
}
