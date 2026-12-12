import test from 'node:test';
import assert from 'node:assert/strict';
import fs from 'node:fs';
import os from 'node:os';
import path from 'node:path';
import {execFileSync} from 'node:child_process';
import {checkMainRelease} from '../scripts/check-main-release.cjs';

function fixture(t){
  const cwd=fs.mkdtempSync(path.join(os.tmpdir(),'studio-release-main-'));
  t.after(()=>fs.rmSync(cwd,{recursive:true,force:true}));
  const git=(...args)=>execFileSync('git',args,{cwd,encoding:'utf8',stdio:['ignore','pipe','pipe']}).trim();
  git('init','-b','main');git('config','user.name','Release test');git('config','user.email','release-test@example.invalid');
  git('commit','--allow-empty','-m','baseline');git('update-ref','refs/remotes/origin/main','HEAD');
  return {cwd,git,check:tag=>checkMainRelease({cwd,ref:'refs/heads/main',tag})};
}
test('release main accepts exact main and an annotated ancestor tag',t=>{
  const f=fixture(t);f.git('tag','-a','v0.7.51','-m','reviewed release');f.git('commit','--allow-empty','-m','later main');f.git('update-ref','refs/remotes/origin/main','HEAD');
  assert.equal(f.check().source,f.git('rev-parse','HEAD'));
  assert.equal(f.check('v0.7.51').source,f.git('rev-parse','v0.7.51^{commit}'));
});
test('release main rejects feature workflow refs and detached local tags',t=>{
  const f=fixture(t);assert.throws(()=>checkMainRelease({cwd:f.cwd,ref:'refs/heads/feature'}),/must run from main/);
  f.git('checkout','-b','feature');assert.throws(()=>f.check(),/must run from main/);
  f.git('checkout','--detach');assert.throws(()=>checkMainRelease({cwd:f.cwd,ref:''}));
});
test('release main rejects uncommitted tracked source changes',t=>{
  const f=fixture(t);fs.writeFileSync(path.join(f.cwd,'source.txt'),'not committed');f.git('add','source.txt');assert.throws(()=>f.check(),/Commit tracked changes/);
});
test('release main rejects a stale local main',t=>{
  const f=fixture(t);f.git('commit','--allow-empty','-m','unpublished main');assert.throws(()=>f.check(),/differs from origin\/main/);
});
test('release main rejects off-main release tags until merged',t=>{
  const f=fixture(t);f.git('checkout','-b','android-candidate');f.git('commit','--allow-empty','-m','android candidate');f.git('tag','android-v1.0.7');f.git('checkout','main');
  assert.throws(()=>f.check('android-v1.0.7'),/not included/);
  f.git('merge','--no-ff','android-candidate','-m','merge candidate');f.git('update-ref','refs/remotes/origin/main','HEAD');assert.ok(f.check('android-v1.0.7').source);
  assert.throws(()=>f.check('../untrusted'),/Invalid release tag/);
});
