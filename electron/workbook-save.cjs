'use strict';
const fs = require('node:fs/promises');
const path = require('node:path');
const {createHash, randomUUID} = require('node:crypto');

function digest(bytes) {
  return createHash('sha256').update(bytes).digest('hex');
}
function checkExtension(file, extension) {
  const suffix = path.extname(file).slice(1).toLowerCase();
  if (!['xlsx','xlsm','json','csv','tsv'].includes(extension) || suffix !== extension) {
    throw Error('파일 형식과 확장자가 다릅니다. .' + extension + ' 확장자로 저장하세요.');
  }
}
async function inspect(file) {
  try {
    const stat = await fs.lstat(file,{bigint:true});
    if (!stat.isFile()) throw Error('일반 파일에만 저장할 수 있습니다. 다른 이름이나 폴더를 선택하세요.');
    return [stat.dev,stat.ino,stat.size,stat.mtimeNs,stat.ctimeNs].join(':');
  } catch (error) {
    if (error.code === 'ENOENT') return null;
    throw error;
  }
}
const changed = () => Error('다른 앱에서 파일을 변경하거나 이동했습니다. 원본을 보호하려면 다른 이름으로 저장하세요.');

// Write only beside the destination. Finishing a write must not destroy a
// newer document that was edited during this session or while we were saving.
async function writeWorkbook({file, data, extension, expected, beforeReplace, maxBytes=100*1024*1024}) {
  checkExtension(file,extension);
  if (!data?.byteLength || data.byteLength>maxBytes) throw Error('파일 데이터가 비어 있거나 저장 한도를 넘었습니다.');
  const initial=await inspect(file);
  if (expected) {
    if (!initial || (await fs.stat(file)).size>maxBytes || digest(await fs.readFile(file))!==expected) throw changed();
  }
  const temp = path.join(path.dirname(file), '.sheet-studio-'+randomUUID()+'.tmp');
  let created=false;
  try {
    const handle=await fs.open(temp,'wx');
    created=true;
    try { await handle.writeFile(data); await handle.sync(); }
    finally { await handle.close(); }
    if (beforeReplace) await beforeReplace(temp);
    if (await inspect(file)!==initial) throw changed();
    await fs.rename(temp,file);
    created=false;
    return digest(data);
  } finally {
    if(created)await fs.unlink(temp).catch(()=>{});
  }
}

module.exports={digest,checkExtension,writeWorkbook};
