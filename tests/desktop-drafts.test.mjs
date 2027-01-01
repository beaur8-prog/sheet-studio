import {test} from 'node:test';
import assert from 'node:assert/strict';
import {createDesktopDrafts} from '../src/desktop-drafts.mjs';

function storage(){
 const db=new Map();
 return {getItem:key=>db.get(key),setItem:(key,value)=>db.set(key,value),removeItem:key=>db.delete(key),db};
}
const entry=(text,ref='F5')=>({documentId:'doc',sheetId:'1',book:'서식',sheet:'메모',ref,original:'기존',text});

test('draft is explicit, isolated and removed when canceled or matching the original',()=>{
 const a=storage(),b=storage(),journal=createDesktopDrafts(a);
 assert.ok(journal.record(entry('한글 📌')));
 assert.equal(journal.list().length,0);
 assert.equal(createDesktopDrafts(a).list()[0].text,'한글 📌');
 assert.deepEqual(createDesktopDrafts(b).list(),[]);
 journal.record(entry('기존'));assert.equal(a.db.size,0);
 journal.record(entry(''));assert.equal(createDesktopDrafts(a).list()[0].text,'');
 journal.finish(false);assert.equal(a.db.size,0);
});
test('a flush protects the previous committed value without clearing active or unresolved inputs',()=>{
 const db=storage(),first=createDesktopDrafts(db);
 first.record(entry('중단'));
 const next=createDesktopDrafts(db);
 next.record(entry('확정','B3'));next.finish(true);
 next.record(entry('진행 중','B4'));
 assert.deepEqual(createDesktopDrafts(db).list().map(i=>i.text),['진행 중','확정','중단']);
 next.saved();
 assert.deepEqual(createDesktopDrafts(db).list().map(i=>i.text),['진행 중','중단']);
 next.finish(false);next.forget(next.list()[0]);assert.equal(db.db.size,0);
});
test('bounded input journal survives quota failures and ignores corrupt entries',()=>{
 const db=storage(),journal=createDesktopDrafts(db);
 for(let n=0;n<25;n++){journal.record(entry('값 '+n));journal.finish(true);}
 assert.equal(createDesktopDrafts(db).list().length,8);
 assert.equal(createDesktopDrafts(db).list()[0].text,'값 24');
 let errors=0;
 const broken=createDesktopDrafts({...db,getItem:()=>'{',setItem(){throw Error('Quota');}},()=>errors++);
 assert.deepEqual(broken.list(),[]);
 assert.equal(broken.record(entry('최신')),false);
 assert.equal(broken.record(entry('X'.repeat(70000))),false);
 assert.equal(errors,1);
 assert.equal(createDesktopDrafts(db).list()[0].text,'값 24');
});
