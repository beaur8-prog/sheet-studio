import {decodeWorkbookWire} from './workbook-wire.mjs';
import {mobileAggregateSuggestion} from './android-aggregate.mjs';
import {openingSheetId} from './opening-sheet.mjs';
import {calculationDisplay} from './calculation-display.mjs';
import {buildChartPreview} from './chart-preview.mjs';
import {findWorkbook,replaceWorkbookPlan,replacementPatch} from './find-replace.mjs';
import {sourceData,buildPivot} from './pivot.mjs';
import {assertNativeCellTransfers} from './native-cell-features.mjs';
import {createTablePlan,updateTablePlan,calculatedColumnPlan,finalizeTablePlan} from './tables.mjs';
import {tableConversionPlan} from './table-conversion.mjs';
import {tableAt,tableBounds,filteredRowsForSheet} from './table-schema.mjs';
import {assertSortAllowed,validationChoices,reviewValidation,resetConstraintIndexes} from './cell-constraints.mjs';
import {autoSumPlan} from './formula-tools.mjs';
import {dataEdge} from './cell-navigation.mjs';
import {currentRegion,inferSortPlan} from './data-region.mjs';
import {createWorkbook, parseWorkbook, serializeWorkbook, validateWorkbook, validateWorkbookMetadata, validateCell, createEvaluator, parseAddress,formulaReference,setExternalEvaluator} from './engine.mjs';
import {buildSheetPrintDocument} from './sheet-print.mjs';
import {structuralWorkbookPlan} from './workbook-structure.mjs';
import {compactDuplicateRows,duplicateArea,duplicateRows} from './remove-duplicates.mjs';
import {createConditionalEvaluator} from './conditional.mjs';
import {cellDescription,describeWorkbook as describe} from './workbook-description.mjs';
import {readSpreadsheet, writeSpreadsheet} from './io.mjs';
import {openRecoveryStore, workbookMetadata} from './recovery-store.mjs';
import {applyFilters, filterOptions, filterPredicates, valueKey, sortFilterRange, sortRange, inferFilterRange} from './filters.mjs';

let book = createWorkbook(), revision = 0, store, prepared = null, evaluators = new Map(), conditionals = new Map(), arraysSent=false;
let documentId;const importPorts=new Map();
let dirty = new Map(), replacements = new Set(), needsSave = false, metadataDirty = false;
function changed() { resetConstraintIndexes();evaluators = new Map(); conditionals = new Map(); arraysSent=false; needsSave = true; }
const evaluator = id => {
  if (!evaluators.has(id)) evaluators.set(id, evaluators.size?evaluators.values().next().value.forSheet(id):createEvaluator(book,id));
  return evaluators.get(id);
};
async function handle(type, data) {
  if(type==='import-port'){
    const {token,port}=data;importPorts.set(token,port);
    port.onmessage=({data:candidate})=>{if(importPorts.get(token)!==port||candidate.token!==token)return;try{if(candidate.encoding!=='sheet-json-v1')throw Error('문서 전달 버전이 올바르지 않습니다.');const loaded=decodeWorkbookWire(candidate.bytes);prepared={token,book:loaded,description:candidate.description};port.postMessage({token,staged:true});}catch(error){if(prepared?.token===token)prepared=null;try{port.postMessage({token,error:'읽은 문서를 준비하지 못했습니다: '+error.message});}catch{}}finally{importPorts.delete(token);port.close();}};return true;
  }
  if(type==='import-discard'){const port=importPorts.get(data.token);if(port){port.close();importPorts.delete(data.token);}if(prepared?.token===data.token)prepared=null;return true;}
  if(type==='import-preview'){if(prepared?.token!==data.token)throw Error('파일 열기 작업이 만료되었습니다. 다시 여세요.');return {token:data.token,book:prepared.book,description:prepared.description};}

  if (type === 'load') {
    store = await openRecoveryStore(data.android ? {databaseName:'sheet-studio-android-recovery',retainDocuments:true} : {slot:data.slot||0});
    let recoveryAvailable, migrated = false;
    const previousId = typeof data.documentId==='string' && /^[0-9a-f]{8}(?:-[0-9a-f]{4}){3}-[0-9a-f]{12}$/i.test(data.documentId) ? data.documentId : undefined;
    if (data.fresh) {
      recoveryAvailable = await store.startBlank(previousId);
      if (!recoveryAvailable && data.legacy) {
        const legacy = parseWorkbook(data.legacy);
        await store.save(legacy, new Map(), new Set(legacy.sheets.map(sheet => sheet.id)), true, previousId);
        recoveryAvailable = await store.startBlank(previousId); migrated = true;
      }
      book = createWorkbook();
      if(data.slot)book.name='통합 문서'+(data.slot+1);
    } else {
      const recovered = await store.load();
      if (recovered) book = validateWorkbook(recovered);
      else if (data.legacy) {
        book = parseWorkbook(data.legacy);
        await store.save(book, new Map(), new Set(book.sheets.map(sheet => sheet.id)), true, previousId); migrated = true;
      }
      recoveryAvailable = !!(recovered || migrated);
    }
    documentId = data.fresh ? undefined : store.documentId || previousId;
    book.activeSheetId=openingSheetId(book);
    return {book, description: describe(book), migrated, recoveryAvailable, revision};
  }
  if(type==='window-recoveries')return store.windows();
  if (type === 'recover') {
    const recovered = data.key ? await store.recoverWindow(data.key) : await store.recover(data.documentId);
    if (!recovered) return null;
    const loaded = validateWorkbook(recovered.book);loaded.activeSheetId=openingSheetId(loaded);const token = crypto.randomUUID(); prepared = {token, book: loaded};
    return {book: loaded, description: describe(loaded), token, documentId: recovered.documentId};
  }
  if(type==='recovery-list')return store.list();
  if(type==='recovery-forget')return store.forget(data.documentId);
  if (type === 'import') {
    if (data.bytes.byteLength > 100 * 1024 * 1024) throw Error('100 MB 이하의 파일을 선택하세요.');
    const loaded = /\.json$/i.test(data.name) ? parseWorkbook(new TextDecoder().decode(data.bytes)) : validateWorkbook(await readSpreadsheet(data.bytes, data.name));
    const token = crypto.randomUUID(); prepared = {token, book: loaded};
    return {book: loaded, description: describe(loaded), token};
  }
  if (type === 'sync') {
    documentId = data.documentId;
    const metadata=data.metadata||workbookMetadata(book);
    metadataDirty ||= !!data.metadata;
    if(data.metadata)validateWorkbookMetadata(metadata);
    for(const update of data.sheets)for(const [ref,cell] of update.entries||[])if(cell!==null)validateCell(ref,cell);
    const old = new Map(book.sheets.map(sheet => [sheet.id, sheet.cells]));
    if (data.token) {
      if (prepared?.token !== data.token) throw Error('파일 가져오기 작업이 만료되었습니다. 다시 열어 주세요.');
      for (const sheet of prepared.book.sheets) { if (old.get(sheet.id) !== sheet.cells) replacements.add(sheet.id); old.set(sheet.id, sheet.cells); }
      prepared = null;
    }
    const updates = new Map(data.sheets.map(sheet => [sheet.id, sheet]));
    if(data.sheets.some(sheet=>sheet.cells))validateWorkbook({...metadata,sheets:metadata.sheets.map(sheet=>({...sheet,cells:updates.get(sheet.id)?.cells||old.get(sheet.id)||{}}))});
    const next = {...metadata, sheets: metadata.sheets.map(metadata => {
      const update = updates.get(metadata.id);
      const cells = update?.cells || old.get(metadata.id) || {};
      if (update?.cells) replacements.add(metadata.id);
      if (update?.entries) {
        if (!dirty.has(metadata.id)) dirty.set(metadata.id, new Set());
        for (const [ref, cell] of update.entries) {
          if (cell === null) delete cells[ref]; else cells[ref] = cell;
          dirty.get(metadata.id).add(ref);
        }
      }
      return {...metadata, cells};
    })};
    book=next;
    revision = data.revision; changed();
    if(data.persist===false){dirty=new Map();metadataDirty=false;needsSave=false;}
    return {revision};
  }
  if (type === 'flush') {
    if (!needsSave) return {revision, chunksWritten: 0, fullSheets: 0, metadataWritten: false};
    const result = await store.save(book, dirty, replacements, metadataDirty, documentId);
    dirty = new Map(); replacements = new Set(); needsSave = false; metadataDirty=false;
    return {...result, revision};
  }
  if (data.revision !== revision) throw Error('문서가 변경되었습니다. 작업을 다시 실행하세요.');
  if(type==='chart-preview'){
    const snapshot={...book},shared=(id,ref)=>evaluator(id)(ref);shared.result=(id,ref)=>evaluator(id).result(ref);shared.isComputed=(id,ref)=>evaluator(id).isComputed(ref);setExternalEvaluator(snapshot,shared);
    return buildChartPreview(snapshot,data.sheetId,data);
  }
  if(type==='pivot-source'){const {headers,records,source,range}=sourceData(book,data.sheetId,data.range,{evaluate:evaluator(data.sheetId)});return {headers,records,sourceSheetId:source.id,range};}
  if(type==='pivot-build'){const {matrix,matched,total,rows,columns,spec}=buildPivot(book,data.spec,{evaluate:evaluator(data.spec.sourceSheetId)});return {matrix,matched,total,rows,columns,spec};}
  if (type === 'recalculate') { evaluators=new Map();conditionals=new Map();arraysSent=false; }
  if (type === 'calculate' || type === 'recalculate') {const values=data.refs.map(([id, ref]) => {
    const sheet=book.sheets.find(sheet=>sheet.id===id),evaluate=evaluator(id),result=calculationDisplay(evaluate.result(ref)),value=result.value,position=parseAddress(ref);
    if(!conditionals.has(id))conditionals.set(id,sheet?createConditionalEvaluator(book,sheet,evaluate):()=>({}));
    return [id, ref, value, position?conditionals.get(id)(position.r,position.c,value):{},result.error,result.cached?{cached:true,stale:result.stale,cachedValue:result.cachedValue,cachedError:result.cachedError,cacheSource:result.cacheSource,calculationError:result.calculationError}:null];
  });const arrays=!data.includeArrays||arraysSent?undefined:book.sheets.map(sheet=>[sheet.id,evaluator(sheet.id).spills({includeBlocked:true})]);if(arrays)arraysSent=true;return {revision,values,arrays};}
  if(type==='print'){
    const snapshot={...book},shared=(id,ref)=>evaluator(id)(ref);shared.result=(id,ref)=>evaluator(id).result(ref);shared.isComputed=(id,ref)=>evaluator(id).isComputed(ref);setExternalEvaluator(snapshot,shared);
    return buildSheetPrintDocument(snapshot,data.sheetId,{...data.options,evaluate:evaluator(data.sheetId)});
  }
  if (type === 'export') {
    if (data.format === 'json') return {data: new TextEncoder().encode(serializeWorkbook(book)), mime: 'application/json', extension: 'sheet.json'};
    const snapshots=new WeakMap(),get=(snapshot,id)=>{
      if(snapshot===book)return evaluator(id);
      // Pivot export evaluates its refreshed snapshot rather than mixing those
      // cells with caches from the unrefreshed document.
      if(!snapshots.has(snapshot))snapshots.set(snapshot,new Map());
      const cache=snapshots.get(snapshot);if(!cache.has(id))cache.set(id,cache.size?cache.values().next().value.forSheet(id):createEvaluator(snapshot,id));
      return cache.get(id);
    };
    return writeSpreadsheet(book,data.format,{...data.options,evaluate:(snapshot,id,ref)=>get(snapshot,id)(ref),evaluateDetailed:(snapshot,id,ref)=>get(snapshot,id).result(ref),spills:(snapshot,id)=>get(snapshot,id).spills({includeBlocked:true})});
  }
  if(type==='find')return findWorkbook(book,data.options,evaluator);
  if(type==='replace-plan'){
    const plan=replaceWorkbookPlan(book,data.options);if(!plan.book)return {count:0};
    return {patch:replacementPatch(book,plan.book),count:plan.count};
  }
  const sheet = book.sheets.find(sheet => sheet.id === data.sheetId);
  if (!sheet) throw Error('시트를 찾을 수 없습니다.');
  evaluator(sheet.id).spills();
  if(type==='duplicate-preview'||type==='remove-duplicates'){
    const range=duplicateArea(sheet,data.selection);
    const rows=headers=>duplicateRows(sheet,range,headers,evaluator(sheet.id));
    if(type==='duplicate-preview')return {range,withHeader:rows(true).length,withoutHeader:rows(false).length};
    const remove=rows(data.headers);
    if(!remove.length||remove.length!==data.count)throw Error('데이터가 변경되었습니다. 선택 범위를 다시 확인하세요.');
    const target=structuredClone(sheet);
    const next={...book,xlsxStyles:[...(book.xlsxStyles||[])],sheets:book.sheets.map(s=>s===sheet?target:s)};
    compactDuplicateRows(next,target,range,data.headers,remove);
    if(book.nativeSource)assertNativeCellTransfers(book,sheet,Object.entries(target.cells).map(([key,cell])=>({key,cell})),{styles:next.xlsxStyles});
    validateWorkbook(next);
    const token=crypto.randomUUID();prepared={token,book:next};
    return {cells:target.cells,xlsxStyles:next.xlsxStyles,description:cellDescription(target.cells),token,removed:remove.length};
  }
  if(type==='structure'){
    const next=structuralWorkbookPlan(book,sheet.id,data.options),token=crypto.randomUUID();prepared={token,book:next};return {book:next,description:describe(next),token};
  }
  if(type==='table-plan'){const table=sheet.tables?.find(t=>t.id===data.tableId);if(data.operation!=='create'&&!table)throw Error('표를 찾을 수 없습니다.');if(data.operation==='convert')return tableConversionPlan(book,sheet,table);const plan=data.operation==='create'?createTablePlan(book,sheet,data.values):data.operation==='calculate'?calculatedColumnPlan(book,sheet,table,data.values):updateTablePlan(book,sheet,table,data.values);return finalizeTablePlan(book,sheet,plan,data.values);}
  if(type==='auto-sum')return autoSumPlan(sheet,data.selection,evaluator(sheet.id),data.functionName);
  if(type==='mobile-aggregate')return mobileAggregateSuggestion(sheet,data.selection,evaluator(sheet.id));
  if (type === 'name-range') return formulaReference(book,sheet.id,data.name);
  if (type === 'validation-review') return reviewValidation(book,sheet,data.range,{evaluate:evaluator(sheet.id)});
  if (type === 'validation-options') return validationChoices(book,sheet,data.ref);
  if(type==='data-edge'){const hidden=filteredRowsForSheet(sheet);return dataEdge(sheet,data.point,data.axis,data.direction,{hiddenRow:r=>hidden.has(r)||sheet.rowHeights?.[r]===0,hiddenCol:c=>sheet.columnWidths?.[c]===0});}
  if (type === 'infer-region'){const table=tableAt(sheet,data.selection.r1,data.selection.c1);if(table){const b=tableBounds(table.range);return {...b,r2:b.r2-(table.totalsRow?1:0)};}return currentRegion(sheet,data.selection);}
  if (type === 'sort-plan') return inferSortPlan(book,sheet,data.selection,data.column);
  if (type === 'infer-filter') return inferFilterRange(sheet, data.selection);
  if (type === 'filter-options') {
    const table=data.tableId?sheet.tables?.find(t=>t.id===data.tableId):null,view=table?{...sheet,autoFilter:table.filter}:sheet;
    if(!view.autoFilter)throw Error('필터를 찾을 수 없습니다.');
    const options = filterOptions(book,view,data.column),rule=view.autoFilter.columns[data.column];
    const own=rule?.type!=='color'&&filterPredicates(book,view,evaluator(sheet.id)).find(predicate=>predicate.column===data.column);
    const original=rule?.type==='values'?rule.values.map(valueKey):options.values.filter(value=>!own||own.test(value.value)).map(value=>value.key);
    return {options,original};
  }
  if (type === 'filter') {
    const table=data.tableId?sheet.tables?.find(t=>t.id===data.tableId):null,filter=structuredClone(table?.filter||sheet.autoFilter);if(!filter)throw Error('필터를 찾을 수 없습니다.');
    if(data.column!==undefined){if(data.rule)filter.columns[data.column]=data.rule;else delete filter.columns[data.column];}
    const target=table?{...sheet,tables:sheet.tables.map(t=>t.id===table.id?{...t,filter}:t)}:{...sheet,autoFilter:filter};
    applyFilters({...book,sheets:book.sheets.map(item=>item.id===sheet.id?target:item)},{...target,autoFilter:filter});return filter;
  }
  if (type === 'sort-filter' || type === 'sort') {
    const table=data.tableId?sheet.tables?.find(t=>t.id===data.tableId):null;
    const range=type==='sort-filter'?{...(table?.filter||sheet.autoFilter).range,r1:(table?.filter||sheet.autoFilter).range.r1+1}:data.range;assertSortAllowed(book,sheet,range);
    const target = structuredClone(sheet);
    const next = {...book,xlsxStyles:[...(book.xlsxStyles||[])], sheets: book.sheets.map(item => item.id === sheet.id ? target : item)};
    if(type==='sort-filter'){const filter=table?target.tables.find(t=>t.id===data.tableId).filter:target.autoFilter;sortFilterRange(next,{...target,autoFilter:filter},data.column,data.desc);}
    else sortRange(next, target, data.range, data.column, data.desc);
    if(book.nativeSource)assertNativeCellTransfers(book,sheet,Object.entries(target.cells).map(([key,cell])=>({key,cell})),{styles:next.xlsxStyles});
    validateWorkbook(next);
    const token=crypto.randomUUID();prepared={token,book:next};
    return {cells: target.cells,xlsxStyles:next.xlsxStyles, autoFilter: target.autoFilter,...(table?{tableId:table.id,tableFilter:target.tables.find(t=>t.id===table.id).filter}:{}), token, description:cellDescription(target.cells)};
  }
  throw Error('알 수 없는 문서 작업입니다.');
}

let queue = Promise.resolve();
self.onmessage = ({data: {id, type, payload}}) => {
  queue = queue.then(async () => {
    try {
      const value = await handle(type, payload || {});
      const transfers = value?.data instanceof Uint8Array ? [value.data.buffer] : [];
      self.postMessage({id, value}, transfers);
    } catch (error) { self.postMessage({id, error: error.message || String(error)}); }
  });
};
