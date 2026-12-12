'use strict';
const {execFileSync,spawnSync}=require('node:child_process');
const path=require('node:path');

function checkMainRelease({cwd=path.resolve(__dirname,'..'),ref=process.env.GITHUB_REF,tag}={}){
  const git=(...args)=>execFileSync('git',args,{cwd,encoding:'utf8',stdio:['ignore','pipe','pipe']}).trim();
  const branch=git('symbolic-ref','--quiet','HEAD');
  if(branch!=='refs/heads/main'||ref&&ref!=='refs/heads/main')throw Error('Releases must run from main. Merge the reviewed changes into main first.');
  if(git('status','--porcelain','--untracked-files=no'))throw Error('Commit tracked changes before releasing from main.');
  const head=git('rev-parse','HEAD'),main=git('rev-parse','refs/remotes/origin/main');
  if(head!==main)throw Error('The checkout differs from origin/main. Fetch and update main before releasing.');
  let source=head;
  if(tag){
    if(!/^(?:v|mac-v|android-v)\d+\.\d+\.\d+$/.test(tag))throw Error('Invalid release tag.');
    source=git('rev-parse','--verify',`refs/tags/${tag}^{commit}`);
    const result=spawnSync('git',['merge-base','--is-ancestor',source,main],{cwd});
    if(result.status!==0)throw Error('The release tag is not included in origin/main. Merge its source before releasing.');
  }
  return {branch,main,tag:tag||null,source};
}
module.exports={checkMainRelease};
if(require.main===module){
  try{console.log(JSON.stringify(checkMainRelease({tag:process.argv[2]})));}
  catch(error){console.error(error.message);process.exitCode=1;}
}
