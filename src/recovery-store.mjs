export const RECOVERY_DB = 'sheet-studio-recovery';
const BUCKETS = 1024;
export function cellBucket(ref) {
  let hash = 2166136261;
  for (let i = 0; i < ref.length; i++) hash = Math.imul(hash ^ ref.charCodeAt(i), 16777619);
  return (hash >>> 0) % BUCKETS;
}
export const workbookMetadata = book => ({...book, sheets: book.sheets.map(({cells, ...sheet}) => sheet)});
const request = req => new Promise((resolve, reject) => { req.onsuccess = () => resolve(req.result); req.onerror = () => reject(req.error); });
const completed = tx => new Promise((resolve, reject) => { tx.oncomplete = resolve; tx.onabort = () => reject(tx.error || Error('자동 복구 저장이 취소되었습니다.')); tx.onerror = () => {}; });

export async function openRecoveryStore({databaseName = RECOVERY_DB, slot = 0, retainDocuments = false, maxDocuments = 20} = {}) {
  // Slot zero keeps the original desktop storage keys. Each window owns its
  // generation IDs, including when it restores a snapshot from another slot.
  const suffix = slot ? ':' + slot : '';
  const currentKey = 'current' + suffix, previousKey = 'previous' + suffix;
  const opening = indexedDB.open(databaseName, 1);
  opening.onupgradeneeded = () => {
    opening.result.createObjectStore('state');
    opening.result.createObjectStore('chunks');
  };
  const db = await request(opening);
  db.onversionchange = () => db.close();
  let saved = null, previous = null, fresh = false, documents = new Map();
  async function readState() {
    const tx = db.transaction('state', 'readonly'), done = completed(tx), state = tx.objectStore('state');
    [saved, previous] = await Promise.all([request(state.get(currentKey)), request(state.get(previousKey))]);
    if(retainDocuments){const all=await request(state.getAll());documents=new Map(all.filter(item=>item?.documentId).map(item=>[item.documentId,item]));if(saved?.documentId)documents.set(saved.documentId,saved);}
    await done;
  }
  async function read(snapshot, transaction) {
    if (!snapshot) return null;
    const tx = transaction || db.transaction('chunks', 'readonly'), done = completed(tx);
    const book = {...snapshot.metadata, sheets: snapshot.metadata.sheets.map(sheet => ({...sheet, cells: {}}))};
    const jobs = book.sheets.map(async sheet => {
      const generation = snapshot.generations[sheet.id];
      if (!generation) throw Error('자동 복구 시트 정보가 올바르지 않습니다.');
      const range = IDBKeyRange.bound([generation, 0], [generation, BUCKETS - 1]);
      await new Promise((resolve, reject) => {
        const cursor = tx.objectStore('chunks').openCursor(range);
        cursor.onerror = () => reject(cursor.error);
        cursor.onsuccess = () => {
          const current = cursor.result;
          if (!current) return resolve();
          Object.assign(sheet.cells, current.value); current.continue();
        };
      });
    });
    await Promise.all(jobs); await done; return book;
  }
  const desktopKey = key => typeof key === 'string' && /^(current|previous)(:\d+)?$/.test(key);
  async function windows() {
    const state = db.transaction('state').objectStore('state');
    const [keys,records] = await Promise.all([request(state.getAllKeys()),request(state.getAll())]);
    return keys.flatMap((key,i) => desktopKey(key) ? [{
      key, name: records[i].metadata.name, slot: Number(key.split(':')[1] || 0),
      previous: key.startsWith('previous'), updatedAt: records[i].updatedAt || 0
    }] : []).sort((a,b) => b.updatedAt-a.updatedAt);
  }
  async function recoverWindow(key) {
    if (!desktopKey(key)) throw Error('복구 문서가 올바르지 않습니다.');
    // Read metadata and chunks in a single snapshot while another window can save.
    const tx=db.transaction(['state','chunks']);
    const item=await request(tx.objectStore('state').get(key));
    if(!item)return null;
    return {book:await read(item,tx),documentId:key===currentKey||key===previousKey?item.documentId:undefined};
  }
  async function load() { await readState(); fresh = false; return read(saved); }
  // A cold launch reads only metadata. Keep the old chunks untouched until the
  // first edit is saved, then retain their snapshot as the previous document.
  async function startBlank(documentId) {
    await readState(); fresh = true;
    if (saved && !saved.documentId && documentId) {
      const next = {...saved, documentId}, tx = db.transaction('state', 'readwrite'), done = completed(tx);
      tx.objectStore('state').put(next, currentKey); await done; saved = next;
    }
    return !!(saved || previous);
  }
  async function recover(documentId) {
    if(retainDocuments)await readState();
    const snapshot = documentId ? documents.get(documentId) : fresh ? saved || previous : previous || saved;
    return snapshot ? {book: await read(snapshot), documentId: snapshot.documentId} : null;
  }
  async function save(book, dirty, replace, metadataChanged = true, documentId) {
    if(retainDocuments&&!documentId)throw Error('복구 문서 식별자가 없습니다. 편집본을 파일로 저장하세요.');
    if(retainDocuments&&!documents.has(documentId)&&documents.size>=maxDocuments)throw Error(`미저장 복구 문서가 ${maxDocuments}개입니다. 복구 목록에서 파일로 저장한 문서를 정리한 뒤 다시 시도하세요. 현재 편집본은 유지됩니다.`);
    const retained = fresh ? saved || previous : previous;
    const base = fresh ? null : saved;
    const publish = !base || metadataChanged || replace.size > 0 || base.documentId !== documentId;
    const metadata = publish ? workbookMetadata(book) : base.metadata, generations = {}, groups = [];
    const obsolete = new Set([...Object.values(saved?.generations || {}), ...Object.values(previous?.generations || {}),...Array.from(documents.values()).flatMap(item=>Object.values(item.generations||{}))]);
    if(retainDocuments)for(const [id,snapshot] of documents)if(id!==documentId)for(const generation of Object.values(snapshot.generations||{}))obsolete.delete(generation);
    for (const generation of Object.values(retained?.generations || {})) obsolete.delete(generation);
    for (const sheet of book.sheets) {
      const full = !base?.generations[sheet.id] || replace.has(sheet.id);
      const generation = full ? crypto.randomUUID() : base.generations[sheet.id];
      generations[sheet.id] = generation; obsolete.delete(generation);
      const chunks = new Map();
      if (full) {
        for (const ref in sheet.cells) {
          const bucket = cellBucket(ref);
          if (!chunks.has(bucket)) chunks.set(bucket, {});
          chunks.get(bucket)[ref] = sheet.cells[ref];
        }
      } else {
        for (const ref of dirty.get(sheet.id) || []) {
          const bucket = cellBucket(ref);
          if (!chunks.has(bucket)) chunks.set(bucket, []);
          chunks.get(bucket).push(ref);
        }
      }
      groups.push({sheet, generation, full, chunks});
    }
    const tx = db.transaction(['state', 'chunks'], 'readwrite'), done = completed(tx), store = tx.objectStore('chunks');
    try {
      const patches = [];
      for (const group of groups) for (const [bucket, value] of group.chunks) {
        const key = [group.generation, bucket];
        if (group.full) store.put(value, key);
        else patches.push(request(store.get(key)).then(chunk => {
          chunk ||= {};
          for (const ref of value) {
            if (Object.hasOwn(group.sheet.cells, ref)) chunk[ref] = group.sheet.cells[ref]; else delete chunk[ref];
          }
          if (Object.keys(chunk).length) store.put(chunk, key); else store.delete(key);
        }));
      }
      await Promise.all(patches);
      for (const generation of obsolete) store.delete(IDBKeyRange.bound([generation, 0], [generation, BUCKETS - 1]));
      const next = {metadata, generations, ...(documentId ? {documentId} : {}), updatedAt:Date.now()};
      if (publish) tx.objectStore('state').put(next, currentKey);
      if (fresh && retained) tx.objectStore('state').put(retained, previousKey);
      if(retainDocuments){if(saved?.documentId&&saved.documentId!==documentId)tx.objectStore('state').put(saved,'document:'+saved.documentId);tx.objectStore('state').put(next,'document:'+documentId);}
      await done; saved = next; previous = retained; fresh = false;
      if(retainDocuments)documents.set(documentId,next);
      return {chunksWritten: groups.reduce((n, group) => n + group.chunks.size, 0), fullSheets: groups.filter(group => group.full).length, metadataWritten: publish};
    } catch (error) {
      try { tx.abort(); } catch {}
      await done.catch(() => {}); throw error;
    }
  }
  async function list(){await readState();return [...documents.values()].map(item=>({documentId:item.documentId,name:item.metadata.name,updatedAt:item.updatedAt||0})).sort((a,b)=>b.updatedAt-a.updatedAt);}
  async function forget(documentId){
    if(!retainDocuments)throw Error('문서별 복구 목록을 사용할 수 없습니다.');
    await readState();const target=documents.get(documentId);if(!target)return;
    const tx=db.transaction(['state','chunks'],'readwrite'),done=completed(tx),state=tx.objectStore('state');
    state.delete('document:'+documentId);if(saved?.documentId===documentId)state.delete('current');if(previous?.documentId===documentId)state.delete('previous');
    const retained=new Set([...documents].filter(([id])=>id!==documentId).flatMap(([,item])=>Object.values(item.generations||{})));
    for(const generation of Object.values(target.generations||{}))if(!retained.has(generation))tx.objectStore('chunks').delete(IDBKeyRange.bound([generation,0],[generation,BUCKETS-1]));
    await done;await readState();
  }
  return {load, startBlank, windows, recoverWindow, recover, save, list, forget, get documentId() { return saved?.documentId; }, close: () => db.close()};
}
