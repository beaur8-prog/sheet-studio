import {test} from 'node:test';
import assert from 'node:assert/strict';
import os from 'node:os';
import path from 'node:path';
import fs from 'node:fs/promises';
import {randomUUID} from 'node:crypto';
import {writeWorkbook,digest,checkExtension} from '../electron/workbook-save.cjs';
import {createFileLocations} from '../electron/file-locations.cjs';

async function scratch(t){
 const dir=await fs.mkdtemp(path.join(os.tmpdir(),'sheet-save-'));
 t.after(()=>fs.rm(dir,{force:true,recursive:true,maxRetries:3}));
 const file=path.join(dir,'한국어 · 2027.xlsx'),original=Buffer.from('original'),data=Buffer.from('new contents');
 await fs.writeFile(file,original);
 const params={file,data,extension:'xlsx',expected:digest(original)};
 return {dir,file,original,data,params};
}
test('a save never replaces a workbook with data belonging to a different format',async t=>{
 const {dir,file,original,params}=await scratch(t);
 for(const extension of ['csv','xlsm','json','tsv'])await assert.rejects(writeWorkbook({...params,extension}),/확장자/);
 for(const name of ['foo','foo.xlsx.csv','foo.xls','foo.xlsx.','foo.xlsx '])assert.throws(()=>checkExtension(name,'xlsx'),/확장자/);
 checkExtension('FOO.XLSX','xlsx');checkExtension('a.sheet.json','json');
 assert.deepEqual(await fs.readFile(file),original);
 assert.deepEqual(await fs.readdir(dir),[path.basename(file)]);
});
test('aborted, empty, oversized and failed writes leave original bytes intact and remove staging files',async t=>{
 const {dir,file,original,params}=await scratch(t);
 await assert.rejects(writeWorkbook({...params,data:Buffer.alloc(0)}),/한도/);
 await assert.rejects(writeWorkbook({...params,maxBytes:5}),/한도/);
 await assert.rejects(writeWorkbook({...params,beforeReplace:async temp=>{
    assert.deepEqual(await fs.readFile(temp),params.data);
    assert.deepEqual(await fs.readFile(file),original);
    throw Object.assign(Error('forced write failure'),{code:'ENOSPC'});
 }}),{code:'ENOSPC'});
 assert.deepEqual(await fs.readFile(file),original);
 assert.deepEqual(await fs.readdir(dir),[path.basename(file)]);
});
test('same-size external edit, delete and race during save preserve the newer file',async t=>{
 const {dir,file,original,params}=await scratch(t);
 const other=Buffer.from('external');
 const stat=await fs.stat(file);
 await fs.writeFile(file,other);await fs.utimes(file,stat.atime,stat.mtime);
 await assert.rejects(writeWorkbook(params),/다른 앱/);
 assert.deepEqual(await fs.readFile(file),other);
 await fs.unlink(file);
 await assert.rejects(writeWorkbook(params),/다른 앱/);
 await fs.writeFile(file,original);
 await assert.rejects(writeWorkbook({...params,beforeReplace:()=>fs.writeFile(file,'newer external content')}),/다른 앱/);
 assert.equal(await fs.readFile(file,'utf8'),'newer external content');
 await fs.unlink(file);
 await assert.rejects(writeWorkbook({...params,expected:undefined,beforeReplace:()=>fs.writeFile(file,'other writer')}),/다른 앱/);
 assert.equal(await fs.readFile(file,'utf8'),'other writer');
 assert.deepEqual(await fs.readdir(dir),[path.basename(file)]);
});
test('location records remember source and saved versions across recovery, independently of export folders',async t=>{
 const {dir,file,params}=await scratch(t);
 const config={stateFile:path.join(dir,'state.json'),documents:dir};
 const id=randomUUID();let loc=createFileLocations(config);
 await loc.confirm({token:loc.stage(file),documentId:id,digest:params.expected});
 loc=createFileLocations(config);
 assert.equal(await loc.fingerprint(id,file),params.expected);
 assert.equal(await loc.fingerprint(randomUUID(),file),undefined);
 const written=await writeWorkbook(params);
 await loc.remember(id,file,written);
 await loc.remember(id,path.join(dir,'copy.csv'));
 loc=createFileLocations(config);
 assert.equal(await loc.fingerprint(id,file),digest(params.data));
 assert.equal(await loc.fingerprint(id,path.join(dir,'copy.csv')),undefined);
 for(let i=0,expected=written;i<20;i++){
   const data=Buffer.from('수정 #'+i);
   expected=await writeWorkbook({...params,expected,data});
   assert.deepEqual(await fs.readFile(file),data);
 }
});
test('save as remembers both the original and the new path after a restart',async t=>{
 const {dir,file,params}=await scratch(t);
 const config={stateFile:path.join(dir,'state.json'),documents:dir};
 const id=randomUUID(),otherId=randomUUID(),copy=path.join(dir,'복사본.xlsx');
 let loc=createFileLocations(config);
 await loc.confirm({token:loc.stage(file),documentId:id,digest:params.expected});
 const newer=await writeWorkbook({...params,file:copy,expected:undefined});
 await loc.remember(id,copy,newer);
 await loc.remember(otherId,file,newer);
 loc=createFileLocations(config);
 assert.equal(await loc.fingerprint(id,copy),newer);
 assert.equal(await loc.fingerprint(otherId,file),newer);
 assert.equal(await loc.fingerprint(id,file),params.expected);
 await fs.writeFile(file,'third-party changes');
 await assert.rejects(writeWorkbook({...params,expected:await loc.fingerprint(id,file)}),/다른 앱/);
 assert.equal(await fs.readFile(file,'utf8'),'third-party changes');
});
test('write refuses special targets and retains the full filename near the filesystem component limit',async t=>{
 const {dir,params}=await scratch(t);
 const special=path.join(dir,'directory.xlsx');await fs.mkdir(special);
 await assert.rejects(writeWorkbook({...params,file:special}),/일반 파일/);
 const long=path.join(dir,'a'.repeat(213)+'.xlsx');
 await writeWorkbook({...params,file:long,expected:undefined});
 assert.deepEqual(await fs.readFile(long),params.data);
});
