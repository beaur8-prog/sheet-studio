import {androidPrintPayload} from './android-print.mjs';
import {fitNumberDisplay,createNumberMeasurer,numericDisplayFormat} from './number-display.mjs';
import {mobileAggregateNames,mobileAggregateEntry} from './android-aggregate.mjs';
import {isAndroidRuntime,createAndroidSession,androidCommandAllowed} from './android-mode.mjs';
import {installAndroidUI} from './android-ui.mjs';
import {openAndroidSources,androidHost,androidFile} from './android-files.mjs';
import {openingSheetId} from './opening-sheet.mjs';
import {abortable} from './import-task.mjs';
import {version as buildVersion} from '../package.json';
import {createUpdateUI} from './update-ui.mjs';
import {FUNCTION_CATALOG} from './function-catalog.mjs';
import {createEditTextBudget} from './edit-text-budget.mjs';
import {assertNativeCellTransfers} from './native-cell-features.mjs';
import {openTableUI,openCalculatedColumnUI} from './table-ui.mjs';
import {prepareTableHeaderEdits,applyTableHeaderEdits,renameTableReferences} from './tables.mjs';
import {prepareTableDataEdits} from './table-data-edits.mjs';
import {worksheetCellStyle} from './cell-style.mjs';
import {measureAutoFit} from './auto-fit.mjs';
import {resetCellFormat} from './cell-format-reset.mjs';
import {selectionStep} from './cell-navigation.mjs';
import {entryRaw,textEntryStyle,entryNumberStyle,longIntegerText} from './cell-values.mjs';
import {calendarEntry,dateOffsetStyle} from './calendar-entry.mjs';
import {captureClipboardStyles,adoptClipboardStyles} from './cell-clipboard.mjs';
import {printOrientation,setPrintOrientation} from './worksheet-extra.mjs';
import {openPrintSettingsUI} from './print-settings-ui.mjs';
import {readPrintSettings} from './print-layout.mjs';
import {drawingPreviews} from './xlsx-drawings.mjs';
import {transformAnchoredObjects,dimensionSnapshot} from './anchored-objects.mjs';
import {clearContentsPlan} from './clear-contents.mjs';
import {setCalculatedArrays,calculatedArrayRecords,spillExplanation} from './calculated-arrays.mjs';
import {storedArrayIndex,clearReplacedArrayDefinitions,normalizeArrayCopy} from './stored-arrays.mjs';
import {filteredRowsForSheet,tableAt,tableBounds,overlaps} from './table-schema.mjs';
import {openNamesUI} from './named-ranges.mjs';
import {refreshConstraintIndexes,arrayRegions,protectionAllows,sheetIsProtected,cellIsLocked,cellFormulaHidden,cellProtection,cellEditError,assertCellUpdates,validateCellUpdates,validationRules} from './cell-constraints.mjs';
import {createHistory} from './history.mjs';
import {createDocumentLocation} from './document-location.mjs';
import {installRequestedFileOpener} from './file-open-requests.mjs';
import {createWorkbookTasks} from './workbook-tasks.mjs';
import {setExternalEvaluator,formulaCanSpill,serializeWorkbook} from './engine.mjs';
import {cloneData} from './clone.mjs';
import './styles.css';
import './worksheet.css';
import {dataBarCSS} from './conditional-visual.mjs';
import {bordersCss,borderPatch,borderSummary} from './borders.mjs';
import {gridBordersHtml} from './grid-borders.mjs';
import {axisOffsets} from './grid-axis.mjs';
import {openCellFormatUI} from './cell-format-ui.mjs';
import {numberFormatStyle} from './number-formats.mjs';
import {visibleAxis,axisPoint,axisPick,paneRects,rowHeadingWidth} from './worksheet-view.mjs';
import {createVerticalScroll} from './virtual-scroll.mjs';
import {installZoomInteractions,rescaleLayout,zoomedScroll} from './zoom-interactions.mjs';
import {pastePlan,scalarRaw,formatCellRecord} from './cell-paste.mjs';
import {autoFillPlan} from './autofill.mjs';
import {copyTable,spreadsheetTable} from './table-exchange.mjs';
import {openConditionalUI,openPasteSpecial} from './worksheet-ui.mjs';
import {openValidationUI,createValidationPrompt} from './data-validation-ui.mjs';
import './filters.css';
import {filterActive} from './filters.mjs';
import {openFilterMenu,closeFilterMenu} from './filter-ui.mjs';
import {showFunctionLibrary,createFormulaAssistant} from './function-assist.mjs';
import {createWorkbook,rewriteWorkbookSheetReferences,rewriteSheetReferences,rewriteTableFormula,moveFormulaReferences,colName,colIndex,address,parseAddress,evaluateCell,createEvaluator,formatValue as formatWorkbookValue,shiftFormula,formulaHasExternalReferences} from './engine.mjs';
import {chartLayout,chartRangeError,chartSeriesBy,chartData} from './chart-model.mjs';
import {chartRect} from './chart-geometry.mjs';
import {renderChartSVG,layoutChartLegends,layoutChartCategories} from './chart-render.mjs';
import {chartDialog} from './chart-ui.mjs';
import {installChartInteractions} from './chart-interactions.mjs';
import {installDimensionInteractions} from './dimension-interactions.mjs';
import {createVbaUI} from './vba-ui.mjs';
import {createPivotUI} from './pivot-ui.mjs';
import {createFindUI} from './find-ui.mjs';
import {applyReplacementPatch} from './find-replace.mjs';
import './find-ui.css';
import {openCompatibilityUI,confirmCompatibilityExport} from './file-compatibility-ui.mjs';
import './file-compatibility.css';
import {desktopHome, desktopChrome, menus, fileScreen, commandSearch, stepSize} from './desktop-ribbon.mjs';
import {createDesktopDrafts,showDrafts} from './desktop-drafts.mjs';
import {desktopTab,tabMenus,syncPrintFields,modifyPrint} from './desktop-tabs.mjs';
import {noteCommand,choose,symbolPicker,linkDialog,splitColumn,traceReferences,protectionInfo} from './tab-commands.mjs';
import {chartTypes} from './chart-model.mjs';
import {insertPicture,changeBreaks} from './ribbon-objects.mjs';
import {ribbonIcon} from './ribbon-icons.mjs';
import {preservedPivots,preservedPivotTouches} from './native-pivots.mjs';
import {formulaReferences,referenceSlot,cycleReference,rangeReference,referenceColors,completeFormula} from './formula-tools.mjs';

async function start(){
const android=isAndroidRuntime({desktop:window.desktop,capacitor:window.Capacitor,navigator});
const androidSession=android?createAndroidSession():null;
const sessionEditedKey=android?'sheet-studio.android-session-edited':'sheet-studio.session-edited';
const desktopSlot=await window.desktop?.windowSlot?.()||0;
const locationStorage=desktopSlot?{
 getItem:key=>localStorage.getItem(key+'.window.'+desktopSlot),
 setItem:(key,value)=>localStorage.setItem(key+'.window.'+desktopSlot,value),
 removeItem:key=>localStorage.removeItem(key+'.window.'+desktopSlot)
}:android?{getItem:key=>localStorage.getItem('android.'+key),setItem:(key,value)=>localStorage.setItem('android.'+key,value)}:localStorage;
let androidUI=null,androidHardware=false,androidSource=null,androidSources=null,androidFileApproved=false,androidInputMode='text',androidEnterHandled=false;
if(android)document.body.classList.add('sheet-android','android-view');
const historyOptions=description=>({description,...(android?{canMutate:()=>androidSession.mode==='edit'}:{})});
function canEditAndroid(){if(!android||androidSession.mode==='edit')return true;toast('보기 모드입니다. 편집 버튼을 눌러 수정하세요.');return false;}

// Desktop reports the version of the running app; browser builds use their manifest.
const appVersion=await window.desktop?.getAppVersion?.()||buildVersion;
const $=s=>document.querySelector(s), esc=v=>String(v??'').replace(/[&<>"']/g,c=>({'&':'&amp;','<':'&lt;','>':'&gt;','"':'&quot;',"'":'&#39;'}[c]));
const paths={save:'M5 3h12l4 4v14H3V3h2 M7 3v6h10V3 M7 21v-8h10v8',undo:'M8 4 3 9l5 5 M3 9h11a6 6 0 0 1 0 12',redo:'m16 4 5 5-5 5 M21 9H10a6 6 0 0 0 0 12',copy:'M8 8h13v13H8z M16 8V3H3v13h5',cut:'m8 8 12 12 M8 16 20 4 M7 7a3 3 0 1 1-6 0 3 3 0 0 1 6 0 M7 17a3 3 0 1 1-6 0 3 3 0 0 1 6 0',paste:'M8 5H4v17h16V5h-4 M8 2h8v6H8z',search:'M17 17l5 5 M19 10a9 9 0 1 1-18 0 9 9 0 0 1 18 0',table:'M3 3h18v18H3z M3 9h18 M3 15h18 M9 3v18 M15 3v18',chart:'M4 3v18h18 M8 16v-6 M13 16V5 M18 16v-9',sum:'M19 3H5l8 9-8 9h14',filter:'M3 4h18l-7 8v8l-4-2v-6z',sort:'M6 3v18m-4-4 4 4 4-4 M14 4h7 M14 9h5 M14 14h3 M14 19h1',left:'M3 5h18 M3 10h12 M3 15h18 M3 20h12',center:'M3 5h18 M6 10h12 M3 15h18 M6 20h12',right:'M3 5h18 M9 10h12 M3 15h18 M9 20h12',wrap:'M3 5h18 M3 10h14a4 4 0 0 1 0 8h-5 m3-3-3 3 3 3 M3 15h4',merge:'M3 3h18v18H3z M7 8l4 4-4 4 M17 8l-4 4 4 4',plus:'M12 4v16 M4 12h16',open:'M3 20V5h7l2 3h9v12H3 M3 20l4-9h16l-4 9z',file:'M5 2h9l5 5v15H5z M14 2v6h5',download:'M12 3v13m-5-5 5 5 5-5 M4 16v5h16v-5',trash:'M3 6h18 M8 6V3h8v3 M5 6l1 16h12l1-16 M10 10v7 M14 10v7',chevron:'m9 5 7 7-7 7',check:'m4 12 5 5L20 6',close:'m5 5 14 14 M5 19 19 5',grid:'M3 3h18v18H3z M3 9h18 M3 15h18 M9 3v18 M15 3v18',moon:'M20 14A9 9 0 0 1 10 3a9 9 0 1 0 10 11',info:'M12 10v7 M12 6v1 M22 12a10 10 0 1 1-20 0 10 10 0 0 1 20 0',fill:'m4 12 8-8 8 8-8 8z M2 22h20 M8 2l5 5',formula:'M5 20h2L13 3h4 M6 10h11',freeze:'M3 3h18v18H3z M3 9h18 M9 3v18',expand:'M8 3H3v5 M16 3h5v5 M21 16v5h-5 M8 21H3v-5',paint:'M3 3h15v7H3z M18 6h3v8h-9v7'};
const outline=(name)=>`<svg viewBox="0 0 24 24" aria-hidden="true"><path d="${paths[name]||paths.table}"/></svg>`;
const icon=android?outline:name=>ribbonIcon(name,outline);
const btn=(action,label,ico,cls='small-btn',accessible=label)=>`<button class="${cls}" data-action="${action}" title="${esc(accessible)}" aria-label="${esc(accessible)}">${ico?icon(android?ico:({'chart-line':'line','pivot':'pivot','validation':'validation','note':'note','print':'print','zoom-out':'minus','page-setup':'format','table-style':'table','collapse':'up'})[action]||ico):''}<span>${label}</span></button>`;
const ib=(action,label,ico)=>`<button class="icon-btn" data-action="${action}" title="${label}" aria-label="${label}">${icon(ico)}</button>`;
const group=(label,content,layout='')=>`<section class="group"><div class="group-content${layout?' '+layout:''}">${content}</div><div class="group-label">${label}</div></section>`;
let initialized=false,busy=false,busyCancel=null,openingFile=false,pendingImportToken,arrayConstraintsPending=true;
function acceptCalculatedArrays(arrays){if(arrays){for(const [id,regions] of arrays){const owner=history.raw.sheets.find(s=>s.id===id);if(owner)setCalculatedArrays(owner,regions);}externalArrayIndexes.clear();}arrayConstraintsPending=false;if(initialized)render();}
let drafts=null;
const tasks=createWorkbookTasks({
 isComputed:(id,ref)=>!!computedArrayAt(id,ref),
 onSave:state=>{
  if(state==='saved')drafts?.saved();
  const el=$('#save-state');
  if(!el)return;
  el.dataset.state=state;
  el.textContent=state==='saved'?'자동 복구 저장됨':state==='saving'?'자동 복구 저장 중…':'자동 복구 저장 실패 · 파일로 저장하세요';
  el.title=el.textContent;
 },
 onCalculated:acceptCalculatedArrays,
 onFatal:error=>{if(!android)arrayConstraintsPending=false;busyCancel?.(error);},
 onError:error=>toast(error.message)
});
const resumingSession=performance.getEntriesByType('navigation')[0]?.type==='reload'||android&&androidHost()?.resumeSession===true;
const continuingSession=resumingSession&&sessionStorage.getItem(sessionEditedKey)==='1';
if(!continuingSession)sessionStorage.removeItem(sessionEditedKey);
$('#app').innerHTML='<p role="status" style="padding:32px">통합 문서를 준비하는 중…</p>';
const recovered=await tasks.load((android||desktopSlot?'':localStorage.getItem('sheet-studio.book'))||'',{slot:desktopSlot,fresh:!continuingSession,documentId:locationStorage.getItem('sheet-studio.document-location'),...(android?{android:true}:{})});
if(recovered.migrated)localStorage.removeItem('sheet-studio.book');
let history=createHistory(recovered.book,historyOptions(recovered.description));
if(android){androidSession.open(recovered.book.activeSheetId,{editing:continuingSession||!recovered.book.nativeSource,restored:continuingSession});androidSources=await openAndroidSources().catch(()=>null);}
const documentLocation=createDocumentLocation(()=>history.raw,locationStorage,{restore:continuingSession});
let book=history.book,externalArrayIndexes=new Map();
function formatValue(value,style,extra={}){return formatWorkbookValue(value,style,{...book,...extra});}
function computedArrayAt(id,ref){if(!externalArrayIndexes.has(id)){const owner=history.raw.sheets.find(s=>s.id===id);externalArrayIndexes.set(id,storedArrayIndex(owner,{regions:arrayRegions(owner)}));}const p=parseAddress(ref);return p?externalArrayIndexes.get(id).at(p):null;}
function bindEvaluator(){externalArrayIndexes.clear();arrayConstraintsPending=history.raw.sheets.some(s=>{if(calculatedArrayRecords(s).length)return true;for(const ref in s.cells)if(s.cells[ref].raw?.startsWith('=')&&formulaCanSpill(s.cells[ref].raw))return true;return false;});const evaluate=(id,ref)=>tasks.value(id,ref);evaluate.result=(id,ref)=>tasks.result(id,ref);evaluate.isComputed=(id,ref)=>!!computedArrayAt(id,ref);setExternalEvaluator(history.raw,evaluate);}
bindEvaluator();
async function runBusy(label,operation,{cancelable=false,cancelLabel='열기 취소',cancelMessage='파일 열기를 취소했습니다. 현재 문서를 유지합니다.'}={}){
 if(busy)return;busy=true;const origin=document.activeElement,controller=cancelable?new AbortController():null,overlay=document.createElement('div'),message=document.createElement('span');
 overlay.className='workbook-busy';overlay.setAttribute('role','status');overlay.setAttribute('aria-live','polite');overlay.innerHTML='<span class="workbook-spinner"></span>';message.textContent=label;overlay.append(message);
 let button;if(controller){button=document.createElement('button');button.type='button';button.dataset.busyCancel='';button.textContent=cancelLabel;const cancel=reason=>{if(!controller.signal.aborted){button.disabled=true;button.textContent='취소 중…';controller.abort(reason instanceof Error?reason:undefined);}};busyCancel=cancel;button.addEventListener('click',()=>cancel());overlay.append(button);}
 document.body.append(overlay);button?.focus();
 const controls={signal:controller?.signal,stage:progress=>{const labels={inspect:'파일 형식을 확인하는 중…',metadata:'파일의 서식·연결 정보를 읽는 중…',decode:'XLSX 셀 데이터를 해석하는 중…',features:'표·차트·피벗을 읽는 중…',validate:'문서와 편집 한도를 확인하는 중…',stage:'읽은 문서를 준비하는 중…'};message.textContent=progress.phase==='cells'?`셀·서식을 읽는 중… (${progress.completed+1}/${progress.total} 시트)`:progress.phase==='rows'?`셀을 읽는 중… ${progress.completed.toLocaleString()} / ${progress.total.toLocaleString()}행`:labels[progress.phase]||label;},lock:()=>{busyCancel=null;if(button){button.disabled=true;button.textContent='적용 중';}message.textContent='읽은 문서를 적용하는 중…';}};
 try{return await operation(controls);}catch(error){if(error.name==='AbortError'){toast(cancelMessage);return false;}history.rollback();book=history.book;bindEvaluator();if(initialized){makeLayout();syncToolbar();render();renderSheets();updateTitle();}toast(error.message);}finally{busyCancel=null;busy=false;overlay.remove();if(controller){if(origin?.isConnected&&origin.matches('input,textarea'))origin.focus({preventScroll:true});else if($('.backdrop'))$('.backdrop input,.backdrop select,.backdrop button')?.focus();else if(initialized)focusGrid();}}
}
async function afterArrayConstraints(continuation){
 let ready=false;await runBusy('배열 결과의 편집 가능 범위를 확인하는 중…',async()=>{
  const revision=tasks.revision,result=await tasks.run('calculate',{refs:[],includeArrays:true});if(revision!==tasks.revision)return;
  acceptCalculatedArrays(result.arrays);ready=true;
 });
 if(!ready)return false;
 if(editing){const owner=book.sheets.find(s=>s.id===editSession.sheetId),error=cellEditError(book,owner,address(editSession.r,editSession.c));if(error){cancelEdit();toast(error);return false;}}
 return continuation();
}

let selection={r:0,c:0,r2:0,c2:0},tab='홈',editing=false,dragging=false,fillStart=null,clipboard=null,dirty=!android&&continuingSession,zoom=100,showGrid=true,showFormulas=false,filteredRows=null,filterEnabled=false,layout,frame=0,menu=null,menuScrollOffsets=new WeakMap(),toastTimer;
let editSession=null,editInput=null,referenceDrag=null,keyboardReference=null,pointMode=false,entryRange=null,zoomInputs=null;
const selectionKey=()=>[sheet().id,selection.r,selection.c,selection.r2,selection.c2].join(':');
const MAX_ROWS=1048576,MAX_COLS=16384;let HEADER_H=25,HEADER_W=40;
const visibleSheets=()=>book.sheets.filter(s=>!s.state||s.state==='visible');
const sheet=()=>book.sheets.find(s=>s.id===(android?androidSession.activeSheetId:book.activeSheetId))||book.sheets[0];
const rawAt=(r,c)=>sheet().cells[address(r,c)]?.raw||'';
function formulaDisplay(r,c){const ref=address(r,c),array=computedArrayAt(sheet().id,ref),anchor=array?.ref||ref,hidden=cellFormulaHidden(book,sheet(),ref)||cellFormulaHidden(book,sheet(),anchor);return {raw:hidden?'':sheet().cells[anchor]?.raw||'',readOnly:!!sheet().pivot||preservedPivotTouches(book,sheet().id,address(r,c))||cellIsLocked(book,sheet(),ref)||!!array&&(array.ref!==ref||!!book.nativeSource),array,hidden};}
const valueAt=(r,c)=>evaluateCell(book,sheet().id,address(r,c));
const bounds=()=>entryRange?.key===selectionKey()?{...entryRange.range}:(entryRange=null,{r1:Math.min(selection.r,selection.r2),r2:Math.max(selection.r,selection.r2),c1:Math.min(selection.c,selection.c2),c2:Math.max(selection.c,selection.c2)});
const hiddenRow=r=>filteredRows?.has(r)||sheet().rowHeights?.[r]===0;
const hiddenCol=c=>sheet().columnWidths?.[c]===0;
function editableCell(r,c){return !hiddenRow(r)&&!hiddenCol(c)&&!mergeRanges().some(m=>r>=m.r1&&r<=m.r2&&c>=m.c1&&c<=m.c2&&(r!==m.r1||c!==m.c1));}
function forSelection(fn){const b=bounds();if((b.r2-b.r1+1)*(b.c2-b.c1+1)>100000){toast('한 번에 최대 100,000개 셀을 편집할 수 있습니다.');return false;}for(let r=b.r1;r<=b.r2;r++)for(let c=b.c1;c<=b.c2;c++)if(editableCell(r,c))fn(address(r,c),r,c);return true;}
function selectedFilterContext(){const table=tableAt(sheet(),selection.r,selection.c);return {table,filter:table?table.filter:sheet().autoFilter};}
function filterHeaderForCell(s,r,c){const table=tableAt(s,r,c),filter=table?table.filter:s.autoFilter;if(!filter||r!==filter.range.r1||c<filter.range.c1||c>filter.range.c2||table?.columns[c-filter.range.c1]?.filterButton===false)return null;return {filter,tableId:table?.id};}
function filterArrowHtml(info,c,display,addr){const {filter:f,tableId}=info;return `<button class="filter-arrow ${f.columns[c]?'is-filtered':''}" data-filter-column="${c}" data-filter-table="${esc(tableId||'')}" aria-label="${esc(display||addr)} 필터" aria-haspopup="dialog" title="${esc(display||addr)} 필터">${f.columns[c]?icon('filter'):'▾'}${f.sort?.column===c?(f.sort.desc?'↓':'↑'):''}</button>`;}
const effectiveCellStyle=(r,c)=>numberFormatStyle(valueAt(r,c),worksheetCellStyle(book,sheet(),r,c));
function prepareHeaders(updates,{auto=false}={}){try{const plan=prepareTableHeaderEdits(book,sheet(),updates);return auto?prepareTableDataEdits(book,sheet(),plan):plan;}catch(error){toast(error.message);return null;}}
function permitOperation(operation){if(!canEditAndroid())return false;if(sheet().kind==='chart'&&book.nativeSource){toast('XLSM의 차트 전용 시트 편집은 Excel에서 진행하세요. XLSX 사본에서는 차트 설정을 편집할 수 있습니다.');return false;}if(protectionAllows(sheet(),operation))return true;toast(sheet().kind==='chart'?'차트 전용 시트에서는 이 작업을 사용할 수 없습니다.':'보호된 시트에서 이 작업은 허용되지 않습니다.');return false;}
function permitUpdates(updates,options={}){if(!canEditAndroid())return false;if(arrayConstraintsPending&&!options.formatOnly){toast('배열 계산이 끝난 뒤 다시 시도하세요.');return false;}try{assertCellUpdates(book,sheet(),updates,options);if(!options.deferNativeStyles)assertNativeCellTransfers(book,sheet(),updates);if(!options.formatOnly)clearReplacedArrayDefinitions(sheet(),updates,options);return true;}catch(error){toast(error.message);return false;}}
function preserveProtectedFormatting(updates){if(!sheetIsProtected(sheet()))return;for(const update of updates){const old=sheet().cells[update.key];update.cell.xlsxProtection=cloneData(cellProtection(book,sheet(),update.key));if(!protectionAllows(sheet(),'formatCells')){update.cell.style=cloneData(old?.style||{});if(old?.xlsxStyle!==undefined)update.cell.xlsxStyle=old.xlsxStyle;else delete update.cell.xlsxStyle;if(old?.xlsxNormal)update.cell.xlsxNormal=true;else delete update.cell.xlsxNormal;if(update.cell.xlsxValue?.value?.richText)delete update.cell.xlsxValue;}}}

const savedPositions=new Map();
let writtenPosition;
function markFileSaved(written=false){
 if(written){writtenPosition=history.position;drafts?.saved();}
 const id=documentLocation.id();
 savedPositions.delete(id);savedPositions.set(id,history.position);
 if(savedPositions.size>64)savedPositions.delete(savedPositions.keys().next().value);
 dirty=false;
}
if(!android&&!continuingSession)markFileSaved();
function checkpoint(){history.begin();}
function changed({rebuild=false}={}){if(!canEditAndroid())return false;try{const result=history.commit();if(result.discarded)toast('큰 변경으로 실행 취소의 메모리 한도를 넘어 이전 기록을 비웠습니다.',true);}catch(error){book=history.book;bindEvaluator();makeLayout();syncToolbar();render();renderSheets();updateTitle();toast(error.message);return false;}
 const updates=history.takeDirty();
 if(rebuild==='metadata')rebuild=updates.metadataChanged;
 if(!android&&!updates.size&&!updates.metadataChanged&&!pendingImportToken){
  if(rebuild)makeLayout();syncToolbar();render();renderSheets();updateTitle();return true;
 }
 const locationId=documentLocation.id();
 dirty=android||savedPositions.get(locationId)!==history.position;
 if(android)androidSession.markEdited();
 try{sessionStorage.setItem(sessionEditedKey,'1');}catch{toast('현재 창의 상태를 기록하지 못했습니다. 문서를 파일로 저장하세요.');}
 if(book.sheets.some(s=>calculatedArrayRecords(s).length)||[...updates].some(([cells,refs])=>[...refs].some(ref=>cells[ref]?.raw?.startsWith('=')&&formulaCanSpill(cells[ref].raw))))arrayConstraintsPending=true;refreshConstraintIndexes(history.raw,updates);externalArrayIndexes.clear();refreshClipboard(updates);renderPivotBar();tasks.sync(history.raw,updates,pendingImportToken,locationId);pendingImportToken=undefined;if(rebuild)makeLayout();syncToolbar();render();renderSheets();updateTitle();return true;}
function toast(message,historyLimit=false){const previous=$('.toast');if(previous?.dataset.historyLimit==='true'&&!historyLimit)message+=' '+previous.textContent;previous?.remove();const el=document.createElement('div');el.className='toast';el.dataset.historyLimit=String(historyLimit);el.textContent=message;document.body.append(el);clearTimeout(toastTimer);toastTimer=setTimeout(()=>el.remove(),3200);}
function rangeLabel(){const b=bounds();return b.r1===b.r2&&b.c1===b.c2?address(b.r1,b.c1):`${address(b.r1,b.c1)}:${address(b.r2,b.c2)}`;}
let titlePending=false,titleComposing=false;
function commitTitle(){
 const input=$('#book-title');
 if(!canEditAndroid()){input.value=book.name;titlePending=false;return false;}
 if(titleComposing)return false;
 const name=input.value.trim()||'통합 문서';
 if(name.length>255){toast('문서 이름은 255자까지 입력할 수 있습니다.');input.focus();return false;}
 if(commitEdit()===false)return false;
 titlePending=false;
 if(name===book.name){input.value=name;return true;}
 checkpoint();book.name=name;return changed();
}
function updateTitle(){if(!titlePending)$('#book-title').value=book.name;
 if(!android){
   refreshRecoveryButtons();
   $('#book-title').toggleAttribute('data-unsaved',dirty);
   $('#book-title').title=book.name+(dirty?' · 파일에 저장되지 않은 변경 사항이 있습니다.':'');
  const format=book.nativeSource?'XLSM':'XLSX';
  if($('#save').dataset.format!==format){
   $('#save').dataset.format=format;
   $('#save').title=format+' 저장 (Ctrl+S)';
   $('#save').setAttribute('aria-label',format+' 저장');
  }
 }
 document.title=`${book.name} — Sheet Studio ${appVersion}`;window.desktop?.setTitle(document.title);$('#undo').disabled=!history.canUndo;$('#redo').disabled=!history.canRedo;if(android){$('#book-title').readOnly=androidSession.mode==='view';androidUI?.refresh();}}
document.querySelector('#app').innerHTML=`
 <div class="titlebar"><div class="brand"><div class="brand-mark">S</div><span>Sheet Studio</span><span id="app-version" class="app-version" aria-label="앱 버전">v${esc(appVersion)}</span></div><div class="quick"><button id="save" class="icon-btn" data-action="save" title="저장 (Ctrl+S)">${icon('save')}</button><button id="undo" class="icon-btn" data-action="undo" title="실행 취소 (Ctrl+Z)">${icon('undo')}</button><button id="redo" class="icon-btn" data-action="redo" title="다시 실행 (Ctrl+Y)">${icon('redo')}</button>${android?ib('viewer-toggle','전체화면 뷰어 모드','expand'):''}</div><input id="book-title" class="book-title" aria-label="통합 문서 이름"><span class="title-info" id="save-state">자동 복구 준비됨</span><button class="search-command" data-action="find">${icon('search')}<span>찾기 및 바꾸기</span><span style="margin-left:auto">Ctrl+F</span></button></div>
 <nav class="tabs" aria-label="리본 메뉴">${['파일','홈','삽입','페이지 레이아웃','수식','데이터','검토','보기','개발 도구','도움말'].map(t=>`<button class="tab ${t==='홈'?'active':''} ${t==='파일'?'tab-file':''}" data-tab="${t}">${t}</button>`).join('')}<div class="tab-right">${ib('theme','테마 전환','moon')}<button class="save-top" data-action="save">${icon('download')} 파일 저장</button></div></nav>
 <div class="ribbon" id="ribbon"></div>
 <div class="formula-bar"><input class="name-box" id="name-box" aria-label="이름 상자" value="A1"><span class="formula-divider"></span>${ib('cancel-edit','입력 취소','close')}${ib('commit-edit','입력 확인','check')}<button class="formula-fx" data-action="function">ƒx</button><input class="formula-input" id="formula" spellcheck="false" aria-label="수식 입력줄"></div>
 <div id="pivot-bar" class="pivot-bar" hidden></div>
 <div class="grid-shell" id="grid-shell"><div class="grid-scroll" id="grid" role="grid" aria-label="워크시트" tabindex="0" aria-rowcount="${MAX_ROWS}" aria-colcount="${MAX_COLS}"><div class="grid-surface" id="surface"><div class="grid-cells" id="cells"></div><div id="charts"></div></div></div><div class="grid-headings" id="headings"></div><div id="formula-ranges" aria-label="수식 참조 범위"></div><div id="selection-extras"></div><div id="copy-outlines" aria-label="복사 원본 범위"></div><div id="selection" class="selection"><div class="fill-handle" title="끌어서 채우기"></div></div><input class="cell-editor" id="editor" aria-label="셀 편집" hidden spellcheck="false"></div>
 <div class="sheetbar">${ib('sheet-prev','이전 시트','chevron').replace('class="icon-btn"','class="icon-btn" style="transform:rotate(180deg)"')}${ib('sheet-next','다음 시트','chevron')}<div class="sheet-list" id="sheet-list"></div>${ib('add-sheet','새 시트','plus')}<span class="sheet-hint">시트 이름을 두 번 클릭하면 변경할 수 있습니다</span></div>
 <footer class="statusbar"><span id="status">준비</span><span><i class="status-dot"></i>자동 복구</span><button id="update-status" data-action="updates-status" hidden><span></span><progress max="100" aria-label="업데이트 진행률"></progress></button><button id="compatibility-status" data-action="compatibility" hidden>파일 호환성 확인</button><div class="status-stats" id="stats"></div><div class="zoom">${ib('zoom-out','축소','left')}<input id="zoom" type="range" min="50" max="180" step="1" value="100" aria-label="확대 축소"><button id="zoom-label" data-action="zoom-reset" title="100% 복원 · 터치패드 핀치 / Ctrl+휠로 확대·축소">100%</button></div></footer><input type="file" id="file-input" hidden accept=".xlsx,.xlsm,.csv,.json,.sheet.json">`;
const updateUI=createUpdateUI({bridge:window.desktop,version:appVersion,modal,onClose:()=>focusGrid()});
const verticalScroll=createVerticalScroll($('#grid'),$('#surface'));
const functionAssistant=createFormulaAssistant({onChange:input=>syncFormulaInput(input)});
const theme=localStorage.getItem('sheet-studio.theme');
if(theme==='light'||(!android&&theme!=='dark'))document.body.classList.add('light');
const toggleRibbon=android?null:desktopChrome({icon,ib,action,render,focusGrid});
if(!android&&window.desktop){
 drafts=createDesktopDrafts(locationStorage,()=>toast('작성 중인 입력을 임시 보관하지 못했습니다. 입력을 확정하고 파일로 저장하세요.'));
 $('#save-state').parentElement.insertAdjacentHTML('afterend',
  '<button id="restore-previous" data-action="recover" hidden>이전 문서 복구</button><button id="restore-entry" data-action="drafts" hidden>셀 입력 복구</button>');
}
function freshBlank(){
 return !continuingSession&&!dirty&&!history.canUndo&&!history.canRedo&&!history.stats.cells&&book.sheets.length===1&&book.name==='통합 문서1';
}
function refreshRecoveryButtons(){
 if(!drafts)return;
 const available=recovered.recoveryAvailable&&freshBlank();
 $('#restore-previous').hidden=!available;
 $('#save-state').parentElement.hidden=!!available;
 $('#restore-entry').hidden=!drafts.list().length;
}
function persistEntry(text){
 if(!drafts||!editing)return;
 const {sheetId,r,c}=editSession,owner=book.sheets.find(s=>s.id===sheetId);
 if(!owner)return;
 const ref=address(r,c);
 return drafts.record({documentId:documentLocation.id(),sheetId,book:book.name,sheet:owner.name,ref,
  original:owner.cells[ref]?.raw||'',text,blank:freshBlank()});
}
function restoreEntry(entry,start){
 const blank=entry.blank===true&&freshBlank(),p=parseAddress(entry.ref);
 if(!p||p.r>=MAX_ROWS||p.c>=MAX_COLS||(!blank&&entry.documentId!==documentLocation.id()))return false;
 const target=blank?sheet():book.sheets.find(s=>s.id===entry.sheetId);
 if(!target||target.kind==='chart'||(target.state&&target.state!=='visible')||
   (target.cells[entry.ref]?.raw||'')!==entry.original||cellEditError(book,target,entry.ref))return false;
 if(!start)return true;
 if(target.id!==sheet().id&&!switchSheet(target.id))return false;
 select(p.r,p.c,false,true);
 startEdit(entry.text);
 return !!editing&&persistEntry(entry.text);
}
function ribbonHTML(tab){let html='';
 if(!android)return tab==='홈'?desktopHome({group,btn,ib,icon}):desktopTab(tab,{group,btn,ib,icon});
 if(tab==='홈') html=group('클립보드',`<div class="stack">${btn('paste','붙여넣기','paste')}${btn('paste-special','선택하여 붙여넣기','paste')}</div>`+`<div class="stack">${btn('cut','잘라내기','cut')}${btn('copy','복사','copy')}${btn('format-painter','서식 복사','paint')}</div>`)+group('글꼴',`<div class="stack"><div class="row"><select id="font-family" class="font-select" aria-label="글꼴"><option>맑은 고딕</option><option>Aptos</option><option>Arial</option><option>Georgia</option><option>Consolas</option></select><select id="font-size" class="font-size" aria-label="글꼴 크기">${[9,10,11,12,14,16,18,20,24,28,36].map(n=>`<option ${n===11?'selected':''}>${n}</option>`).join('')}</select></div><div class="row"><button class="icon-btn font-bold" data-action="bold" aria-label="굵게">B</button><button class="icon-btn font-italic" data-action="italic" aria-label="기울임꼴">I</button><button class="icon-btn font-underline" data-action="underline" aria-label="밑줄">U</button>${ib('borders','테두리','grid')}<button class="color-input" id="fill-color" data-action="fill-color" aria-label="채우기 색" title="채우기 색">▨</button><button class="color-input" id="text-color" data-action="text-color" aria-label="글꼴 색" title="글꼴 색">A</button></div></div>`)+group('맞춤',`<div class="stack"><div class="row">${ib('align-left','왼쪽 맞춤','left')}${ib('align-center','가운데 맞춤','center')}${ib('align-right','오른쪽 맞춤','right')}${btn('wrap','자동 줄 바꿈','wrap')}</div><div class="row">${btn('merge','병합하고 가운데 맞춤','merge')}</div></div>`)+group('표시 형식',`<div class="stack"><select id="number-format" class="format-select" aria-label="표시 형식"><option value="general">일반</option><option value="number">숫자</option><option value="currency">통화</option><option value="accounting">회계</option><option value="percent">백분율</option><option value="date">날짜</option></select><div class="row">${btn('currency','₩','')}${btn('percent','%','')}${btn('number',',','')}${btn('decimals','0.00','')}</div></div>`)+group('스타일',`<div class="stack"><div class="row">${btn('table-style','표 서식','table')}${btn('conditional','조건부 서식','grid')}</div><div class="row"><button class="style-chip green" data-action="style-good">좋음</button><button class="style-chip gold" data-action="style-note">보통</button><button class="style-chip red" data-action="style-bad">나쁨</button></div></div>`)+group('셀',`<div class="stack">${btn('insert-row','행 삽입','plus')}${btn('insert-col','열 삽입','plus')}${btn('delete-menu','삭제','trash')}</div>${btn('cell-format-menu','서식','grid','large-btn')}`)+group('편집',`<div class="stack">${btn('autosum','자동 합계','sum')}${btn('sort-menu','정렬 및 필터','sort')}${btn('find','찾기 및 선택','search')}</div>`);
 if(tab==='삽입')html=group('표',btn('pivot','피벗테이블','table','large-btn')+btn('table-style','표','table','large-btn'))+group('차트',btn('chart-bar','세로 막대형','chart','large-btn')+btn('chart-line','꺾은선형','chart','large-btn')+btn('chart-insert','모든 차트','chart','large-btn'))+group('워크시트',btn('add-sheet','새 시트','plus','large-btn')+btn('duplicate-sheet','시트 복제','copy','large-btn'));
 if(tab==='수식')html=group('함수 라이브러리',btn('function','함수 삽입','formula','large-btn')+btn('autosum','자동 합계','sum','large-btn')+`<div class="stack">${btn('func-average','평균 · AVERAGE','formula')}${btn('func-if','논리 · IF','formula')}${btn('func-count','개수 · COUNT','formula')}</div>`)+group('정의된 이름',btn('name-manager','이름 관리자','table','large-btn'))+group('수식 분석',btn('show-formulas','수식 표시','grid','large-btn')+btn('recalculate','지금 계산','check','large-btn'));
 if(tab==='데이터')html=group('데이터 가져오기',btn('open','파일에서 가져오기','open','large-btn')+btn('save-csv','CSV 내보내기','download','large-btn'))+group('정렬 및 필터',btn('sort-asc','오름차순','sort','large-btn')+btn('sort-desc','내림차순','sort','large-btn')+btn('filter','필터','filter','large-btn')+`<div class="stack">${btn('clear-filter','지우기','close')}${btn('reapply-filter','다시 적용','redo')}</div>`)+group('피벗테이블',btn('pivot','피벗테이블','table','large-btn')+btn('pivot-refresh-all','모두 새로 고침','redo','large-btn'))+group('데이터 도구',btn('validation','데이터 유효성 검사','check','large-btn')+btn('remove-duplicates','중복된 행 제거','table','large-btn'));
 if(tab==='보기')html=group('표시',btn('toggle-grid','눈금선','grid','large-btn')+btn('show-formulas','수식 표시','formula','large-btn')+btn('theme','화면 테마','moon','large-btn'))+group('확대/축소',btn('zoom-reset','100%','search','large-btn')+btn('zoom-in','확대','plus','large-btn')+btn('zoom-out','축소','left','large-btn'))+group('창',btn('freeze-menu','틀 고정','freeze','large-btn')+btn('collapse','리본 접기','expand','large-btn'));
 if(tab==='페이지 레이아웃')html=group('페이지 설정',btn('print','인쇄 / PDF','file','large-btn')+btn('page-setup','페이지 설정…','grid','large-btn')+btn('landscape','가로 방향','table','large-btn')+btn('portrait','세로 방향','file','large-btn'))+group('표시',btn('toggle-grid','눈금선','grid','large-btn'));
 if(tab==='검토')html=group('검토',btn('note','셀 메모','file','large-btn')+btn('find','내용 찾기','search','large-btn'))+group('문서',btn('rename-book','통합 문서 이름','file','large-btn'));
 if(tab==='개발 도구')html=group('VBA 호환 실행',btn('vba','Excel에서 매크로 실행','formula','large-btn')+btn('save-xlsm','XLSM 저장','save','large-btn'))+group('파일',btn('open','XLSM 열기','open','large-btn')+btn('save-xlsx','매크로 제외 XLSX','download','large-btn'));
 if(tab==='도움말')html=group('업데이트',btn('updates-check','업데이트 확인','redo','large-btn')+btn('updates-manual','수동 업데이트','download','large-btn')+btn('updates-status','업데이트 진행 상황','info','large-btn'))+group('Sheet Studio',btn('about','앱 정보','info','large-btn')+btn('shortcuts','키보드 단축키','grid','large-btn')+btn('demo','예제 통합 문서','table','large-btn')+btn('compatibility','파일 호환성','info','large-btn'));
 return html;
}
function renderRibbon(){
 const ribbon=$('#ribbon');
 ribbon.dataset.section=tab;
 ribbon.innerHTML=ribbonHTML(tab);
 ribbon.scrollLeft=0;
 if(!android){
  const toggle=$('.tab-right [data-action="collapse"]');
  toggle.title='리본 메뉴 축소 (Ctrl+F1)';
  toggle.setAttribute('aria-label',toggle.title);
  document.querySelectorAll('[data-tab]').forEach(t=>t.setAttribute('aria-pressed',String(t.dataset.tab===tab)));
 }
 syncToolbar();
}
function syncToolbar(){const activeFilter=selectedFilterContext().filter;document.querySelector('[data-action=filter]')?.setAttribute('aria-pressed',String(!!activeFilter));document.querySelector('[data-action=filter]')?.classList.toggle('active',!!activeFilter);const clear=document.querySelector('[data-action=clear-filter]');if(clear)clear.disabled=!filterActive({autoFilter:activeFilter});const reapply=document.querySelector('[data-action=reapply-filter]');if(reapply)reapply.disabled=!filterActive({autoFilter:activeFilter});const style=effectiveCellStyle(selection.r,selection.c);if(!android){
 if(tab==='페이지 레이아웃'&&$('#ribbon [data-scale]'))syncPrintFields($('#ribbon'),book,sheet());
 for(const el of document.querySelectorAll('#ribbon [data-action]')){
  const id=el.dataset.action;
  let state;
  if(id.startsWith('vertical-'))state=id==='vertical-'+(style.verticalAlign||'middle');
  if(id.startsWith('align-'))state=id==='align-'+style.align;
  if(['wrap','bold','italic','underline'].includes(id))state=!!style[id];
  if(id==='show-formulas')state=showFormulas;
  if(id==='toggle-grid')state=showGrid;
  if(id==='toggle-formula-bar')state=!$('.formula-bar').hidden;
  if(id==='toggle-headings')state=!!HEADER_H;
  if(id==='normal-view')state=!!HEADER_H&&showGrid&&!showFormulas&&!$('.formula-bar').hidden;
  if(id==='freeze-menu')state=!!(sheet().freeze?.rows||sheet().freeze?.cols);
  if(state!==undefined){el.classList.toggle('active',state);el.setAttribute('aria-pressed',String(state));}
 }
 for(const [id,v] of [['font-size',style.fontSize||11],['font-family',style.fontFamily||'맑은 고딕']]){
  const sel=$('#'+id);
  if(sel&&![...sel.options].some(o=>o.value===String(v)))sel.add(new Option(v,v));
 }
}
for(const k of ['bold','italic','underline'])document.querySelector(`[data-action="${k}"]`)?.classList.toggle('active',!!style[k]);if($('#font-size'))$('#font-size').value=style.fontSize||11;if($('#font-family'))$('#font-family').value=style.fontFamily||'맑은 고딕';if($('#number-format'))$('#number-format').value=style.format||'general';for(const [id,key,fallback] of [['fill-color','background','#ffffff'],['text-color','color','#222222']]){const input=$('#'+id),value=style[key]||fallback;if(input)input.style.borderBottomColor=/^#[\da-f]{6}$/i.test(value)?value:/^#[\da-f]{3}$/i.test(value)?'#'+[...value.slice(1)].map(c=>c+c).join(''):fallback;}}
function makeLayout(){
 const active=sheet().id,s=history.raw.sheets.find(s=>s.id===active),scale=zoom/100;
 filteredRows=filteredRowsForSheet(s);
 filterEnabled=filterActive(s)||(s.tables||[]).some(t=>filterActive({autoFilter:t.filter}));
 const cols=axisOffsets(MAX_COLS,s.columnWidths,s.defaultColumnWidth||90,26,scale);
 const rows=axisOffsets(MAX_ROWS,s.rowHeights,s.defaultRowHeight||25,18,scale,filteredRows);
 layout={cols,rows};
 $('#surface').style.width=(cols[MAX_COLS]+HEADER_W)+'px';
 verticalScroll.extent(rows[MAX_ROWS]+HEADER_H);
}
function searchOffset(arr,p){let l=0,h=arr.length-1;while(l<h){const m=Math.ceil((l+h)/2);if(arr[m]<=p)l=m;else h=m-1;}return Math.min(l,arr.length-2);}
function mergeRanges(){return (sheet().merges||[]).map(str=>{try{const [a,b]=str.split(':').map(parseAddress);return {r1:a.r,c1:a.c,r2:b.r,c2:b.c};}catch{return null;}}).filter(Boolean);}
function freeze(){return (android&&androidSession.getFreeze(sheet().id))||sheet().freeze||{rows:0,cols:0};}
function cellRect(r,c){const f=freeze(),g=$('#grid');return {x:HEADER_W+axisPoint(layout.cols,c,g.scrollLeft,f.cols),y:HEADER_H+axisPoint(layout.rows,r,verticalScroll.top(),f.rows),w:layout.cols[c+1]-layout.cols[c],h:layout.rows[r+1]-layout.rows[r]};}
function viewRects(range){const g=$('#grid');return paneRects(range,layout,freeze(),{left:g.scrollLeft,top:verticalScroll.top()},g.clientWidth-HEADER_W,g.clientHeight-HEADER_H);}
function pickCell(e){const g=$('#grid'),rect=g.getBoundingClientRect(),f=freeze();return {c:axisPick(layout.cols,e.clientX-rect.left-HEADER_W,g.scrollLeft,f.cols),r:axisPick(layout.rows,e.clientY-rect.top-HEADER_H,verticalScroll.top(),f.rows)};}
// A pending cut may remove cells only while its original document and source
// range are unchanged. Keep the snapshot as a copy after edits/replacements.
function refreshClipboard(updates=new Map()){
 if(!clipboard)return;
 const source=history.raw.sheets.find(s=>s.id===clipboard.sheetId);
 const replaced=clipboard.documentId!==documentLocation.id()||!source||clipboard.sourceCells?.deref()!==source.cells;
 const refs=source&&updates.get(source.cells),b=clipboard;
 const edited=refs&&[...refs].some(ref=>{const {r,c}=parseAddress(ref);return r>=b.r&&r<b.r+b.data.length&&c>=b.c&&c<b.c+b.data[0].length;});
 if(replaced||edited){clipboard.cut=false;clipboard.outline=false;clipboard.sourceCells=undefined;}
}
function renderCopyOutline(){const layer=$('#copy-outlines');if(!clipboard?.outline||clipboard.documentId!==documentLocation.id()||clipboard.sheetId!==sheet().id){layer.innerHTML='';return;}const range={r1:clipboard.r,c1:clipboard.c,r2:clipboard.sourceRows?.at(-1)??clipboard.r+clipboard.data.length-1,c2:clipboard.c+clipboard.data[0].length-1};layer.innerHTML=viewRects(range).map(q=>`<svg class="copy-outline" style="left:${HEADER_W+q.x}px;top:${HEADER_H+q.y}px;width:${q.w}px;height:${q.h}px" viewBox="0 0 ${q.w} ${q.h}"><rect x="1" y="1" width="${Math.max(0,q.w-2)}" height="${Math.max(0,q.h-2)}"/></svg>`).join('');}
function renderArrayOutline(array){let layer=$('#array-outlines');if(!layer){layer=document.createElement('div');layer.id='array-outlines';$('#grid-shell').append(layer);}layer.innerHTML=array?.dynamic?viewRects(array).map(q=>`<div class="array-outline" style="left:${HEADER_W+q.x}px;top:${HEADER_H+q.y}px;width:${q.w}px;height:${q.h}px"></div>`).join(''):'';}
function render(){cancelAnimationFrame(frame);frame=requestAnimationFrame(renderGrid);}
let numberMeasurer;
function renderGrid(){const chartOnly=sheet().kind==='chart';$('#grid-shell').classList.toggle('chart-sheet',chartOnly);if(chartOnly){renderArrayOutline(null);$('#cells').innerHTML='';$('#headings').innerHTML='';$('#editor').hidden=true;$('#formula').value='';$('#formula').readOnly=true;$('#surface').style.width=Math.max($('#grid').clientWidth,...(sheet().charts||[]).map(ch=>(ch.x+ch.width+20)*zoom/100))+'px';verticalScroll.extent(Math.max($('#grid').clientHeight,...(sheet().charts||[]).map(ch=>(ch.y+ch.height+20)*zoom/100)));renderTableBar();updateStats();renderCharts();androidUI?.refresh();return;}const grid=$('#grid'),left=grid.scrollLeft,top=verticalScroll.top(),scrollOffset=top,w=grid.clientWidth,h=grid.clientHeight,nextHeaderWidth=HEADER_H&&rowHeadingWidth(searchOffset(layout.rows,top+h-HEADER_H));if(HEADER_W!==nextHeaderWidth){HEADER_W=nextHeaderWidth;$('#surface').style.width=(layout.cols[MAX_COLS]+HEADER_W)+'px';}const f=freeze(),cs=visibleAxis(layout.cols,left,w-HEADER_W,f.cols),rs=visibleAxis(layout.rows,top,h-HEADER_H,f.rows),b=bounds(),s=sheet(),merges=mergeRanges(),evaluate=createEvaluator(book,s.id),conditionalStyle=s.conditionalRules?.length?(r,c)=>tasks.displayStyle(s.id,address(r,c)):()=>({});let cells='',headers='';const mergedDone=new Set(),borderCells=[];const numberFont=getComputedStyle(grid).fontFamily;if(!numberMeasurer)numberMeasurer=createNumberMeasurer(document.createElement('canvas').getContext('2d'));
 const arrayIssues=new Map(calculatedArrayRecords(s).filter(a=>a.blocked).map(a=>[a.ref,a]));
 const drawCell=(r,c,merge,borderOnly=false)=>{const addr=address(r,c),cell=s.cells[addr]||{},filter=filterHeaderForCell(s,r,c),formula=showFormulas?formulaDisplay(r,c):null,computedResult=formula?.raw?.startsWith('=')?{value:formula.raw,error:null}:tasks.displayResult(s.id,addr),computed=computedResult.value,cached=computedResult.cached&&!computedResult.stale?computedResult.cachedValue:undefined,value=cached??computed,style={...numberFormatStyle(value,worksheetCellStyle(book,s,r,c)),...conditionalStyle(r,c,showFormulas?evaluate(addr):value)};let display=formatValue(value,style,{error:cached!==undefined?computedResult.cachedError||null:computedResult.error});if(android&&editing&&editSession?.sheetId===s.id&&r===editSession.r&&c===editSession.c)display=$('#editor').value;const selected=r>=b.r1&&r<=b.r2&&c>=b.c1&&c<=b.c2&&!(r===selection.r&&c===selection.c);const x=HEADER_W+layout.cols[c]+(c<f.cols?left:0),y=HEADER_H+layout.rows[r]+(r<f.rows?top:0)-scrollOffset,cw=layout.cols[(merge?.c2??c)+1]-layout.cols[c],ch=layout.rows[(merge?.r2??r)+1]-layout.rows[r];borderCells.push({x,y,w:cw,h:ch,style,pane:`${r<f.rows}:${c<f.cols}`,z:r<f.rows||c<f.cols?3:1,order:r*MAX_COLS+c,originX:HEADER_W+(c<f.cols?left:0),originY:HEADER_H+(r<f.rows?top:0)-scrollOffset,minX:HEADER_W+left+(c<f.cols?0:layout.cols[f.cols]),minY:HEADER_H+top+(r<f.rows?0:layout.rows[f.rows])-scrollOffset});if(borderOnly)return;const fullDisplay=display,numericDisplay=typeof value==='number'&&numericDisplayFormat(value,style)!=='text'&&!(cached!==undefined?computedResult.cachedError:computedResult.error)&&!(android&&showFormulas)&&!(editing&&editSession?.sheetId===s.id&&r===editSession.r&&c===editSession.c);if(numericDisplay){const font=`${style.italic?'italic ':''}${style.bold?'bold ':''}${(style.fontSize||11)*4/3*zoom/100}px ${style.fontFamily||numberFont}`;display=fitNumberDisplay(value,display,style,Math.max(0,cw-(android?10:11)-(filter?18:0)),text=>numberMeasurer(text,font));}let css=`left:${x}px;top:${y}px;width:${cw}px;height:${ch}px;font-size:${(style.fontSize||11)*4/3*zoom/100}px;`;const clipX=c<f.cols?0:Math.max(0,layout.cols[f.cols]+left-layout.cols[c]),clipY=r<f.rows?0:Math.max(0,layout.rows[f.rows]+top-layout.rows[r]);css+=`clip-path:inset(${clipY}px 0 0 ${clipX}px);z-index:${r<f.rows||c<f.cols?2:0};`;if(style.background)css+=`background:${style.background};`;css+=dataBarCSS(style);if(style.color)css+=`color:${style.color};`;if(style.bold)css+='font-weight:bold;';if(style.italic)css+='font-style:italic;';if(style.underline)css+='text-decoration:underline;';if(style.fontFamily)css+=`font-family:${String(style.fontFamily)};`;css+=`justify-content:${({left:'flex-start',center:'center',right:'flex-end'})[style.align]||(typeof value==='number'?'flex-end':'flex-start')};`;if(style.wrap&&!numericDisplay)css+='white-space:normal;overflow-wrap:anywhere;';if(style.verticalAlign)css+=`align-items:${({top:'flex-start',middle:'center',bottom:'flex-end'})[style.verticalAlign]||'center'};`;if(filter)css+='padding-right:23px;';cells+=`<div class="cell ${selected?'range-selected':''}" role="gridcell" ${android?`id="android-cell-${r}-${c}" aria-busy="${!!computedResult.pending}" aria-readonly="${androidSession.mode==='view'}" aria-selected="${selected||r===selection.r&&c===selection.c}"`: ''} aria-label="${android?esc(addr+' · '+fullDisplay):addr}" ${!android&&numericDisplay&&fullDisplay!==display?`aria-description="${esc('전체 값: '+fullDisplay)}"`:''} aria-rowindex="${r+1}" aria-colindex="${c+1}" data-r="${r}" data-c="${c}" style="${esc(css)}" title="${esc((cell.note||'')+(fullDisplay!==display?' · 전체 값: '+fullDisplay+' · 열 경계를 넓히거나 두 번 클릭하여 자동 맞춤하세요.':'')+(spillExplanation(arrayIssues.get(addr))?' · '+spillExplanation(arrayIssues.get(addr)):'')+(cached!==undefined?' · 파일의 저장된 계산값입니다. 미지원 수식·외부 참조는 Excel에서 다시 계산하세요.':''))}">${esc(display)}${filter?filterArrowHtml(filter,c,display,addr):''}</div>`;};
 // Keep one preceding visible row/column for one-sided borders just outside
 // the viewport. They contribute edges without adding offscreen cell elements.
 const borderAxis=(visible,positions,frozen)=>{const first=visible.find(i=>i>=frozen);return first>frozen?[...visible,searchOffset(positions,positions[first]-.01)]:visible;};
 for(const r of borderAxis(rs,layout.rows,f.rows)){for(const c of borderAxis(cs,layout.cols,f.cols)){const borderOnly=!rs.includes(r)||!cs.includes(c),m=merges.find(m=>r>=m.r1&&r<=m.r2&&c>=m.c1&&c<=m.c2);if(m){if(hiddenRow(m.r1)||hiddenCol(m.c1))continue;const key=address(m.r1,m.c1);if(!mergedDone.has(key)){drawCell(m.r1,m.c1,m,borderOnly);mergedDone.add(key);}}else drawCell(r,c,undefined,borderOnly);}}
 cells+=gridBordersHtml(borderCells,{showGrid});
 let handles='';
 for(const c of cs){const x=HEADER_W+axisPoint(layout.cols,c,left,f.cols),width=layout.cols[c+1]-layout.cols[c],edge=x+width,min=HEADER_W+(c<f.cols?0:layout.cols[f.cols]);
  headers+=`<div class="cell-header ${c>=b.c1&&c<=b.c2?'selected':''}" data-col="${c}" style="left:${x}px;clip-path:inset(0 0 0 ${Math.max(0,min-x)}px);z-index:${c<f.cols?2:0};top:0;width:${width}px;height:${HEADER_H}px">${colName(c)}</div>`;
  if(edge>min&&edge<=w)handles+=`<span class="col-resize" data-resize-col="${c}" role="separator" aria-orientation="vertical" aria-label="${colName(c)}열 너비 조절" title="${colName(c)}열 너비 · 끌어서 조절 / 두 번 클릭하여 자동 맞춤" style="left:${Math.max(min,edge-5)}px;top:0;width:${Math.min(w,edge+5)-Math.max(min,edge-5)}px;height:${HEADER_H}px"></span>`;
 }
 for(const r of rs){const y=HEADER_H+axisPoint(layout.rows,r,top,f.rows),height=layout.rows[r+1]-layout.rows[r],edge=y+height,min=HEADER_H+(r<f.rows?0:layout.rows[f.rows]);
  headers+=`<div class="cell-header ${r>=b.r1&&r<=b.r2?'selected':''}" data-row="${r}" style="top:${y}px;clip-path:inset(${Math.max(0,min-y)}px 0 0);z-index:${r<f.rows?2:0};left:0;height:${height}px;width:${HEADER_W}px">${r+1}</div>`;
  if(edge>min&&edge<=h)handles+=`<span class="row-resize" data-resize-row="${r}" role="separator" aria-orientation="horizontal" aria-label="${r+1}행 높이 조절" title="${r+1}행 높이 · 끌어서 조절 / 두 번 클릭하여 자동 맞춤" style="top:${Math.max(min,edge-5)}px;left:0;height:${Math.min(h,edge+5)-Math.max(min,edge-5)}px;width:${HEADER_W}px"></span>`;
 }
 headers+=handles;
 if(f.cols)headers+=`<div class="freeze-line" style="left:${HEADER_W+layout.cols[f.cols]}px;top:${HEADER_H}px;width:1px;height:${h-HEADER_H}px"></div>`;if(f.rows)headers+=`<div class="freeze-line" style="left:${HEADER_W}px;top:${HEADER_H+layout.rows[f.rows]}px;width:${w-HEADER_W}px;height:1px"></div>`;headers+=`<div class="corner" data-action="select-all" style="width:${HEADER_W}px;height:${HEADER_H}px"></div>`;$('#cells').innerHTML=cells;$('#headings').innerHTML=headers;const activeMerge=merges.find(m=>b.r1===m.r1&&b.c1===m.c1&&b.r1===b.r2&&b.c1===b.c2);const rects=viewRects(activeMerge||b),q=rects.at(-1);Object.assign($('#selection').style,q?{left:`${q.x+HEADER_W}px`,top:`${q.y+HEADER_H}px`,width:`${q.w}px`,height:`${q.h}px`,display:'block'}:{display:'none'});$('#selection-extras').innerHTML=rects.slice(0,-1).map(q=>`<div class="selection-fragment" style="left:${q.x+HEADER_W}px;top:${q.y+HEADER_H}px;width:${q.w}px;height:${q.h}px"></div>`).join('');renderCopyOutline();
 positionEditor();renderTableBar();renderValidationButton();if(!editing){const info=formulaDisplay(selection.r,selection.c);if(android&&androidSession.mode==='view')info.readOnly=true;renderArrayOutline(info.array);$('#formula').value=info.raw;$('#formula').readOnly=info.readOnly;$('#formula').title=info.array?'배열 수식: '+address(info.array.r1,info.array.c1)+':'+address(info.array.r2,info.array.c2):'';if(document.activeElement!==$('#name-box'))$('#name-box').value=rangeLabel();}renderFormulaReferences();document.querySelector('.fill-handle').hidden=editing||!!sheet().pivot||preservedPivotTouches(book,sheet().id,bounds());updateStats();renderCharts();if(android){const active=document.getElementById(`android-cell-${selection.r}-${selection.c}`);if(active)grid.setAttribute('aria-activedescendant',active.id);else grid.removeAttribute('aria-activedescendant');grid.setAttribute('aria-readonly',String(androidSession.mode==='view'));grid.setAttribute('aria-label',sheet().name+' 워크시트');androidUI?.refresh();}
}
let validationMenu=null;
const validationPrompt=createValidationPrompt({container:()=>$('#grid-shell'),getSheet:sheet,getRect:()=>cellRect(selection.r,selection.c),getSelection:()=>({ref:address(selection.r,selection.c),key:selectionKey(),point:{r:selection.r,c:selection.c}})});
function renderValidationButton(){
 validationPrompt.render();
 let button=$('#validation-list-button');if(!button){button=document.createElement('button');button.id='validation-list-button';button.dataset.action='validation-list';button.className='validation-list-button';button.textContent='▾';button.setAttribute('aria-label','입력 목록');$('#grid-shell').append(button);}
 const b=bounds(),ref=address(selection.r,selection.c),p={r:selection.r,c:selection.c};
 const rule=!editing&&b.r1===b.r2&&b.c1===b.c2&&!cellIsLocked(book,sheet(),ref)&&validationRules(sheet()).find(r=>r.type==='list'&&r.showList&&r.ranges.some(b=>p.r>=b.r1&&p.r<=b.r2&&p.c>=b.c1&&p.c<=b.c2));
 const rect=cellRect(selection.r,selection.c);button.hidden=!rule||rect.x<HEADER_W||rect.y<HEADER_H||rect.x>$('#grid-shell').clientWidth||rect.y>$('#grid-shell').clientHeight;
 if(!button.hidden)Object.assign(button.style,{left:`${rect.x+rect.w-20}px`,top:`${rect.y}px`,height:`${rect.h}px`});
}
async function openValidationList(){
 const ref=address(selection.r,selection.c),id=sheet().id,rect=$('#validation-list-button').getBoundingClientRect();
 const result=await runBusy('입력 목록을 읽는 중…',()=>tasks.run('validation-options',{sheetId:id,ref}));if(!result)return;if(!result.values)return toast('이 목록의 참조 수식은 아직 지원하지 않습니다. Excel에서 목록을 확인하세요.');
 validationMenu={ref,sheetId:id,values:[...new Map(result.values.map(v=>[String(v).toLocaleLowerCase(),v])).values()].slice(0,1000)};
 if(!validationMenu.values.length)return toast('입력 목록이 비어 있습니다.');
 showMenu(rect.left,rect.bottom,validationMenu.values.map((value,i)=>['validation-value:'+i,esc(String(value))]));menu.classList.add('validation-menu');positionMenu(rect.left,rect.bottom);menu.setAttribute('role','listbox');menu.querySelectorAll('button').forEach((button,i)=>{button.setAttribute('role','option');button.setAttribute('aria-selected',String(String(validationMenu.values[i])===String(valueAt(selection.r,selection.c))));});menu.addEventListener('keydown',event=>{if(!['ArrowDown','ArrowUp','Home','End'].includes(event.key))return;event.preventDefault();event.stopPropagation();const options=[...menu.querySelectorAll('button')],index=options.indexOf(document.activeElement),next=event.key==='Home'?0:event.key==='End'?options.length-1:(index+(event.key==='ArrowDown'?1:options.length-1))%options.length;options[next]?.focus();});menu.querySelector('button')?.focus();
}
function chooseValidation(index){if(validationMenu?.sheetId!==sheet().id)return;const value=validationMenu.values[index],p=parseAddress(validationMenu.ref);if(value===undefined||!p)return;select(p.r,p.c);if(!beginEditing())return;$('#editor').value=scalarRaw(value);editInput=$('#editor');if(commitEdit()===false)return;validationMenu=null;}
function updateStats(){const vals=[];const b=bounds();if((b.r2-b.r1+1)*(b.c2-b.c1+1)<10000){for(let r=b.r1;r<=b.r2;r++)for(let c=b.c1;c<=b.c2;c++){if(!filteredRows?.has(r)&&sheet().rowHeights?.[r]!==0&&(rawAt(r,c)!==''||computedArrayAt(sheet().id,address(r,c))))vals.push(valueAt(r,c));}}const nums=vals.filter(v=>typeof v==='number'&&Number.isFinite(v));$('#stats').innerHTML=vals.length>1?`<span>개수: ${vals.length}</span>${nums.length?`<span>평균: ${formatValue(nums.reduce((a,b)=>a+b,0)/nums.length,{format:'general'})}</span><span>합계: ${formatValue(nums.reduce((a,b)=>a+b,0),{format:'general'})}</span>`:''}`:'';$('#status').textContent=editing?(pointMode&&$('#editor').value.startsWith('=')?'범위 지정 · Enter 확인 / Esc 취소'+(editSession.pending.length?' · '+(editSession.pending.length+1)+'개 합계 대기':''):'편집 · F2 범위 지정'):sheet().kind==='chart'?'차트 전용 시트':filterEnabled?'필터 모드':sheet().pivot?'피벗테이블 · 원본 수정 후 새로 고침':book.nativeSource?'XLSM · VBA와 사용자 함수는 Excel에서 계산':sheetIsProtected(sheet())?'보호된 시트 · 입력 허용 셀만 편집':'준비';}
function select(r,c,extend=false,scroll=false){closeMenu();entryRange=null;r=Math.max(0,Math.min(MAX_ROWS-1,r));c=Math.max(0,Math.min(MAX_COLS-1,c));selection=extend?{...selection,r2:r,c2:c}:{r,c,r2:r,c2:c};if(scroll)ensureVisible(r,c);if(!editing&&document.activeElement!==$('#name-box'))$('#name-box').value=rangeLabel();syncToolbar();render();}
function ensureVisible(r,c){
 const g=$('#grid'),f=freeze(),x=layout.cols[c],y=layout.rows[r],fw=layout.cols[f.cols],fh=layout.rows[f.rows],top=verticalScroll.top();
 if(c>=f.cols){if(x<g.scrollLeft+fw)g.scrollLeft=Math.max(0,x-fw);else if(layout.cols[c+1]>g.scrollLeft+g.clientWidth-HEADER_W)g.scrollLeft=layout.cols[c+1]-g.clientWidth+HEADER_W;}
 if(r>=f.rows){if(y<top+fh)verticalScroll.setTop(Math.max(0,y-fh));else if(layout.rows[r+1]>top+g.clientHeight-HEADER_H)verticalScroll.setTop(layout.rows[r+1]-g.clientHeight+HEADER_H);}
}
function advanceSelection(axis,direction){
 const range=bounds(),multi=range.r1!==range.r2||range.c1!==range.c2;
 if(multi){const next=selectionStep(range,selection,{axis,direction,hiddenRow,hiddenCol,merges:mergeRanges()});select(next.r,next.c,false,true);entryRange={key:selectionKey(),range};render();return;}
 const merge=mergeRanges().find(m=>selection.r>=m.r1&&selection.r<=m.r2&&selection.c>=m.c1&&selection.c<=m.c2),origin=merge||{r1:selection.r,r2:selection.r,c1:selection.c,c2:selection.c};select(axis==='r'?visibleRow((direction>0?origin.r2:origin.r1)+direction,direction):selection.r,axis==='c'?visibleCol((direction>0?origin.c2:origin.c1)+direction,direction):selection.c,false,true);
}
async function navigateDataEdge(axis,direction,extend){
 const id=sheet().id,point=extend?{r:selection.r2,c:selection.c2}:{r:selection.r,c:selection.c},next=await runBusy('데이터 구간의 끝으로 이동하는 중…',()=>tasks.run('data-edge',{sheetId:id,point,axis,direction}));if(next&&sheet().id===id)select(next.r,next.c,extend,true);
}
function beginEditing(){
 if(!canEditAndroid())return false;
 if(busy)return false;if(editing)return true;if(pivotLocked())return false;const error=cellEditError(book,sheet(),address(selection.r,selection.c));if(error){toast(error);return false;}
 editSession={sheetId:sheet().id,entryRange:entryRange?cloneData(entryRange):null,textFormat:textEntryStyle(effectiveCellStyle(selection.r,selection.c)),r:selection.r,c:selection.c,selection:{...selection},scrollLeft:$('#grid').scrollLeft,scrollTop:verticalScroll.top(),filteredRows,filterEnabled,inline:false,pending:[]};editing=true;keyboardReference=null;return true;
}
function gridInputFocused(){return document.activeElement===$('#grid')||!editing&&document.activeElement===$('#editor');}
function textControlFocused(){return !gridInputFocused()&&['INPUT','TEXTAREA','SELECT'].includes(document.activeElement?.tagName);}
function focusGrid(){positionEditor();(sheet().kind==='chart'||android&&(androidSession.mode==='view'||!androidHardware&&!editing)?$('#grid'):$('#editor')).focus({preventScroll:true});}
function positionEditor(){
 const el=$('#editor'),visible=(!android||androidSession.mode==='edit'&&(editing||androidHardware))&&(!editing||editSession?.sheetId===sheet().id&&editSession.inline);el.hidden=!visible;el.classList.toggle('entry-ready',!editing);el.readOnly=!editing&&(!!sheet().pivot||cellIsLocked(book,sheet(),address(selection.r,selection.c)));if(!visible)return;
 const {r,c}=editSession||selection,q=cellRect(r,c),merge=mergeRanges().find(m=>m.r1===r&&m.c1===c),style=worksheetCellStyle(book,sheet(),r,c);
 el.setAttribute('aria-label',editing?'셀 편집':rangeLabel()+' 셀 입력');
 if(merge){q.w=layout.cols[merge.c2+1]-layout.cols[c];q.h=layout.rows[merge.r2+1]-layout.rows[r];}
 const cell=document.querySelector(`#cells .cell[data-r="${r}"][data-c="${c}"]`),shown=cell?getComputedStyle(cell):null;
 Object.assign(el.style,{left:`${q.x}px`,top:`${q.y}px`,width:`${Math.max(q.w,30)}px`,height:`${q.h}px`,fontSize:shown?.fontSize||`${(style.fontSize||11)*4/3*zoom/100}px`,fontFamily:shown?.fontFamily||style.fontFamily||'Malgun Gothic, sans-serif',fontWeight:shown?.fontWeight||(style.bold?'bold':'normal'),fontStyle:shown?.fontStyle||(style.italic?'italic':'normal'),textDecoration:shown?.textDecorationLine||(style.underline?'underline':'none'),color:shown?.color||style.color||'#222222',background:shown?.backgroundColor||style.background||'#ffffff',clipPath:`inset(${Math.max(0,HEADER_H+(r<freeze().rows?0:layout.rows[freeze().rows])-q.y)}px 0 0 ${Math.max(0,HEADER_W+(c<freeze().cols?0:layout.cols[freeze().cols])-q.x)}px)`,textAlign:rawAt(r,c).startsWith('=')?'left':style.align||({center:'center','flex-end':'right'})[shown?.justifyContent]||'left'});
}
// A render can replace the cell between mouse-down and mouse-up. Enter edit
// mode on the second mouse-down, before the native dblclick target is lost.
function editCellAtPointer(e,cell){
 const r=+cell.dataset.r,c=+cell.dataset.c,raw=rawAt(r,c),caret=document.caretRangeFromPoint?.(e.clientX,e.clientY);
 const offset=caret?.startContainer===cell.firstChild&&cell.firstChild?.nodeValue===raw?caret.startOffset:null;
 e.preventDefault();dragging=false;select(r,c);startEdit();
 if(offset!==null&&editing){$('#editor').setSelectionRange(offset,offset);functionAssistant.update($('#editor'));}
}

function renderFormulaReferences(){
 const layer=$('#formula-ranges');if(!layer)return;if(!editing){layer.innerHTML='';return;}
 if(editSession.textFormat){layer.innerHTML='';return;}
 const owner=book.sheets.find(s=>s.id===editSession.sheetId),colors=new Map();
 layer.innerHTML=formulaReferences($('#editor').value).map(ref=>{
   const name=ref.sheet||owner.name,key=[name.toLowerCase(),ref.r1,ref.c1,ref.r2,ref.c2].join(':');if(!colors.has(key))colors.set(key,referenceColors[colors.size%referenceColors.length]);
   if(name.toLowerCase()!==sheet().name.toLowerCase())return '';
   const spill=ref.spill&&computedArrayAt(sheet().id,address(ref.r1,ref.c1)),color=colors.get(key);return viewRects(spill||ref).map(q=>`<svg class="formula-reference-box" data-reference="${esc(ref.text)}" aria-label="수식 참조 ${esc(ref.text)}" style="left:${q.x}px;top:${q.y}px;width:${q.w}px;height:${q.h}px;color:${color}" viewBox="0 0 ${q.w} ${q.h}"><rect x="1" y="1" width="${Math.max(0,q.w-2)}" height="${Math.max(0,q.h-2)}" class="reference-fill"/><rect x="1" y="1" width="${Math.max(0,q.w-2)}" height="${Math.max(0,q.h-2)}" class="reference-border"/></svg>`).join('');
 }).join('');
}
// Keep the same native text input focused while navigating. Starting an IME
// must not move focus or inject KeyboardEvent.key before composition begins.
function beginNativeEntry(){if(editing)return true;if(!beginEditing())return false;editSession.inline=true;editInput=$('#editor');pointMode=true;positionEditor();updateStats();return true;}
function syncFormulaInput(input){if(input===$('#editor')&&!editing&&!beginNativeEntry()){input.value='';return;}editInput=input;const other=input===$('#editor')?$('#formula'):$('#editor');other.value=input.value;keyboardReference=null;renderFormulaReferences();updateStats();functionAssistant.update(input);if(android){androidEnterHandled=false;androidPersistDraft();render();}else persistEntry(input.value);}
function startEdit(text,selectText=false){if(android&&!androidHardware)return androidStartTouchEntry(text,{selectText});if(!beginEditing())return;editSession.inline=true;const el=$('#editor');el.value=text??rawAt(selection.r,selection.c);$('#formula').value=el.value;editInput=el;pointMode=text!==undefined;positionEditor();el.focus();if(selectText)el.select();else el.setSelectionRange(el.value.length,el.value.length);renderFormulaReferences();updateStats();functionAssistant.update(el);if(!android&&text!==undefined)persistEntry(el.value);}
function restoreEditView(){
 if(!editSession)return;const cross=sheet().id!==editSession.sheetId;if(android)androidSession.activate(editSession.sheetId);else book.activeSheetId=editSession.sheetId;selection={...editSession.selection};entryRange=editSession.entryRange;
 if(cross||editSession.viewChanged){filteredRows=editSession.filteredRows;filterEnabled=editSession.filterEnabled;makeLayout();$('#grid').scrollLeft=editSession.scrollLeft;verticalScroll.setTop(editSession.scrollTop);renderSheets();renderPivotBar();}
}
function finishEditing({keepInputFocus=false,committed=false}={}){drafts?.finish(committed);if(android){localStorage.removeItem('sheet-studio.android-draft.'+documentLocation.id());if(!dirty)sessionStorage.removeItem(sessionEditedKey);}functionAssistant.hide();editing=false;editSession=null;referenceDrag=null;keyboardReference=null;$('#editor').hidden=true;$('#editor').value='';renderFormulaReferences();if(!keepInputFocus)focusGrid();render();}
function calendarKindAt(r,c){return validationRules(sheet()).find(rule=>['date','time'].includes(rule.type)&&rule.ranges.some(b=>r>=b.r1&&r<=b.r2&&c>=b.c1&&c<=b.c2))?.type;}
function calendarInput(value,r,c){return calendarEntry(value,effectiveCellStyle(r,c),{date1904:!!book.date1904,kind:calendarKindAt(r,c)});}
function commitEdit(move,fillSelection=false,allowInvalid=false,options={}){
 if(!editing)return true;if(android&&editSession.composing)return false;if(arrayConstraintsPending){afterArrayConstraints(()=>commitEdit(move,fillSelection,allowInvalid,options));return false;}
 const continueInput=android&&options.continueEntry&&!androidHardware&&editInput===$('#formula'),keepInputFocus=android&&(continueInput||options.keepInputFocus)&&editInput===$('#formula'),previousCell={r:editSession.r,c:editSession.c};
 // Calculation may have made this cell a spill follower after entry began.
 // Reject that obsolete edit just as the pending-calculation path does, so it
 // cannot leave the editor blocking the next open/save/navigation command.
 const owner=book.sheets.find(s=>s.id===editSession.sheetId),error=cellEditError(book,owner,address(editSession.r,editSession.c));if(error){cancelEdit();toast(error);return false;}
 const input=$('#editor').value;
 if(input.length>32768){toast('셀에는 32,768자까지 입력할 수 있습니다. 내용을 줄이거나 Esc로 취소하세요.');editInput?.focus();return false;}
 restoreEditView();const rawFor=(r,c)=>{if(!fillSelection&&input===rawAt(r,c)&&longIntegerText(input))return input;const raw=entryRaw(textEntryStyle(effectiveCellStyle(r,c))?input:completeFormula(input),effectiveCellStyle(r,c));return calendarInput(raw,r,c)?.raw??raw;},raw=rawFor(editSession.r,editSession.c),edits=[{r:editSession.r,c:editSession.c,raw},...editSession.pending];
 if(fillSelection){const b=bounds();if((b.r2-b.r1+1)*(b.c2-b.c1+1)>100000){toast('한 번에 최대 100,000개 셀을 편집할 수 있습니다.');return false;}edits.length=0;for(let r=b.r1;r<=b.r2;r++)for(let c=b.c1;c<=b.c2;c++)if(editableCell(r,c)){const value=rawFor(r,c);edits.push({r,c,raw:value.startsWith('=')?shiftFormula(value,r-editSession.r,c-editSession.c):value});}}
 const updates=edits.filter(e=>e.raw!==rawAt(e.r,e.c));
 if(updates.length){const headerPlan=prepareHeaders(updates.map(e=>{const key=address(e.r,e.c),cell={...sheet().cells[key],raw:e.raw},inferred=protectionAllows(sheet(),'formatCells')?(calendarInput(input,e.r,e.c)?.style||entryNumberStyle(input,effectiveCellStyle(e.r,e.c))||dateOffsetStyle(e.raw,effectiveCellStyle(e.r,e.c),ref=>sheet().cells[ref]?.style)):null;if(inferred)cell.style={...cell.style,...inferred};return {key,cell};}),{auto:true});if(!headerPlan)return false;const candidates=headerPlan.updates;if(!permitUpdates(candidates,{editAnchor:true}))return false;
  const invalid=!allowInvalid&&validateCellUpdates(book,sheet(),candidates);if(invalid){if(['warning','information'].includes(invalid.severity))modal(esc(invalid.title),`<p>${esc(invalid.ref)}: ${esc(invalid.message)}</p>`,[{label:'계속 입력',primary:true,action:el=>{el.remove();commitEdit(move,fillSelection,true,options);}}]);else{toast(`${invalid.ref}: ${invalid.message}`);editInput?.focus();}return false;}
  checkpoint();applyTableHeaderEdits(book,sheet(),headerPlan);for(const {key,cell} of candidates)sheet().cells[key]=cell;}
 if(updates.length&&!changed()){editInput?.focus();return false;}
 if(!android&&updates.length&&raw.startsWith("'")&&longIntegerText(raw.slice(1))&&!input.startsWith("'")&&!textEntryStyle(effectiveCellStyle(editSession.r,editSession.c)))
   toast('긴 정수는 자릿수를 유지하도록 텍스트로 입력했습니다. 계산에 쓰려면 숫자 서식을 지정한 뒤 다시 입력하세요.');
 finishEditing({keepInputFocus,committed:!!updates.length});if(move?.startsWith('step:')){const [,axis,direction]=move.split(':');advanceSelection(axis,+direction);}else if(move){
  const merged=mergeRanges().find(m=>selection.r>=m.r1&&selection.r<=m.r2&&selection.c>=m.c1&&selection.c<=m.c2),origin=merged||{r1:selection.r,r2:selection.r,c1:selection.c,c2:selection.c};
  const dr=move==='down'?1:move==='up'?-1:0,dc=move==='right'?1:move==='left'?-1:0;
  select(dr?visibleRow((dr>0?origin.r2:origin.r1)+dr,dr):selection.r,dc?visibleCol((dc>0?origin.c2:origin.c1)+dc,dc):selection.c,false,true);
 }
 if(continueInput){if(selection.r!==previousCell.r||selection.c!==previousCell.c){if(!androidStartTouchEntry(undefined,{selectText:true,keepInputMode:true})){androidUI?.refresh();focusGrid();}}else{androidUI?.refresh();focusGrid();}}
 return true;
}
function cancelEdit(){if(editing)restoreEditView();finishEditing();}
async function recalculate(){
 if(commitEdit()===false)return;return runBusy('수식을 다시 계산하는 중…',async()=>{const result=await tasks.recalculate();if(result?.values.length){dirty=true;savedPositions.delete(documentLocation.id());updateTitle();}render();toast('수식을 다시 계산했습니다.');});
}
async function startAutoSum(functionName='SUM'){
 if(pivotLocked())return;
 const insert=!android&&editing&&!editSession.textFormat&&editInput?.value.startsWith('=');
 const slot=insert&&currentReferenceSlot();
 if(insert&&(!slot||editSession.sheetId!==sheet().id)){
  editInput.focus();return toast('수식에서 합계를 넣을 위치를 선택하세요.');
 }
 const input=editInput,session=editSession;
 const origin=insert?{r:session.r,r2:session.r,c:session.c,c2:session.c}:{...selection};
 const plan=await runBusy((functionName==='AVERAGE'?'평균':'합계')+' 범위를 확인하는 중…',
  ()=>tasks.run('auto-sum',{sheetId:sheet().id,selection:origin,functionName}));
 if(!plan?.length)return;
 const first=plan[0];
 if(insert){
  if(!editing||session!==editSession)return;
  const addition=first.raw.slice(1);
  input.setRangeText(addition,slot.start,slot.end,'end');input.focus();
  input.setSelectionRange(slot.start+addition.indexOf('(')+1,slot.start+addition.length-1);
  pointMode=true;syncFormulaInput(input);return;
 }
 if(android&&document.body.classList.contains('android-desktop-input'))androidHardware=true;
 select(first.r,first.c,false,true);startEdit(first.raw);if(!editing)return;
 editSession.pending=plan.slice(1);editInput.setSelectionRange(first.raw.indexOf('(')+1,first.raw.length-1);
 pointMode=true;renderFormulaReferences();updateStats();
}
function currentReferenceSlot(){return editing&&!editSession.textFormat&&editInput?referenceSlot($('#editor').value,editInput.selectionStart,editInput.selectionEnd):null;}
function showReferenceSheet(id){
 const slot=currentReferenceSlot();if(!slot)return false;editSession.viewChanged=true;if(android)androidSession.activate(id);else book.activeSheetId=id;filteredRows=null;filterEnabled=false;selection={r:0,c:0,r2:0,c2:0};makeLayout();verticalScroll.setTop(0);$('#grid').scrollLeft=0;renderSheets();renderPivotBar();$('#formula').readOnly=false;editInput=$('#formula');editInput.focus();editInput.setSelectionRange(slot.start,slot.end);render();return true;
}
function pickReference(range,formula,slot){
 const owner=book.sheets.find(s=>s.id===editSession.sheetId),text=rangeReference(range,owner.name,sheet().name),value=formula.slice(0,slot.start)+text+formula.slice(slot.end);
 $('#editor').value=value;$('#formula').value=value;editInput.setSelectionRange(slot.start+text.length,slot.start+text.length);if(!android)persistEntry(value);keyboardReference={...range};pointMode=true;renderFormulaReferences();
}
function beginReferenceDrag(e,cell){
 const slot=currentReferenceSlot();if(!slot)return false;e.preventDefault();const r=+cell.dataset.r,c=+cell.dataset.c;
 referenceDrag={formula:$('#editor').value,slot,r,c};pickReference({r1:r,c1:c,r2:r,c2:c},referenceDrag.formula,slot);return true;
}
function formulaKeydown(e){
 if(e.isComposing||e.keyCode===229||!editing||editSession.composing)return;
 if(functionAssistant.keydown(e))return;
 if(e.key==='Enter'&&(e.ctrlKey||e.metaKey)){e.preventDefault();commitEdit(null,true);return;}
 if(e.key==='Enter'||e.key==='Tab'){e.preventDefault();if(android)androidEnterHandled=true;commitEdit('step:'+(e.key==='Enter'?'r':'c')+':'+(e.shiftKey?-1:1),false,false,{continueEntry:android});return;}
 if(e.key==='Escape'){e.preventDefault();cancelEdit();return;}
 if(e.key==='F2'){e.preventDefault();pointMode=!pointMode;updateStats();return;}
 if(e.key==='F4'||e.metaKey&&e.key.toLowerCase()==='t'){
   const result=cycleReference($('#editor').value,editInput.selectionStart,editInput.selectionEnd);if(result){e.preventDefault();$('#editor').value=result.formula;$('#formula').value=result.formula;editInput.setSelectionRange(result.start,result.end);if(!android)persistEntry(result.formula);renderFormulaReferences();}return;
 }
 const delta={ArrowUp:[-1,0],ArrowDown:[1,0],ArrowLeft:[0,-1],ArrowRight:[0,1]}[e.key],slot=currentReferenceSlot();
 if(delta&&pointMode&&slot&&!e.ctrlKey&&!e.metaKey&&!e.altKey){
   e.preventDefault();const base=keyboardReference||{r1:editSession.r,c1:editSession.c,r2:editSession.r,c2:editSession.c},r=Math.max(0,Math.min(MAX_ROWS-1,base.r2+delta[0])),c=Math.max(0,Math.min(MAX_COLS-1,base.c2+delta[1]));
   const range=e.shiftKey?{...base,r2:r,c2:c}:{r1:r,c1:c,r2:r,c2:c};pickReference(range,$('#editor').value,slot);ensureVisible(r,c);render();
   return;
 }
 // Typing into a selected cell is entry mode. F2, double-click and the formula
 // bar stay in text editing mode, where arrow keys move the caret instead.
 if(delta&&pointMode&&!e.shiftKey&&!e.ctrlKey&&!e.metaKey&&!e.altKey){e.preventDefault();commitEdit({ArrowUp:'up',ArrowDown:'down',ArrowLeft:'left',ArrowRight:'right'}[e.key]);}
}
function setRaw(raw){if(pivotLocked())return;let updates=[];try{if(raw===''&&!book.nativeSource&&!sheetIsProtected(sheet()))updates=clearContentsPlan(sheet(),bounds(),{editable:editableCell});else if(!forSelection(key=>updates.push({key,cell:{...sheet().cells[key],raw}})))return;}catch(error){toast(error.message);return;}const plan=prepareHeaders(updates);if(!plan||!plan.updates.length||!permitUpdates(plan.updates))return;preserveProtectedFormatting(plan.updates);checkpoint();applyTableHeaderEdits(book,sheet(),plan);for(const {key,cell} of plan.updates)sheet().cells[key]=cell;changed();}
function resetSelectionFormat(){
 if(book.nativeSource)return toast('XLSM의 전체 셀 서식 초기화는 Excel에서 진행하거나 XLSX 사본으로 저장하세요.');
 const updates=[];if(!forSelection(key=>updates.push({key,cell:resetCellFormat(sheet().cells[key],sheetIsProtected(sheet())?{protection:cellProtection(book,sheet(),key)}:{})})))return;
 if(!updates.length)return;checkpoint();for(const u of updates)sheet().cells[u.key]=u.cell;changed();
 if(sheet().conditionalRules?.length||sheet().unsupportedConditionalCount)toast('직접 셀 서식을 초기화했습니다. 조건부 서식은 조건부 서식 메뉴에서 관리하세요.');
}
function capturePaintFormat(){
 if(book.nativeSource)return toast('XLSM의 상세 서식 복사는 Excel에서 진행하거나 XLSX 사본으로 저장하세요.');
 const row=selection.r,col=selection.c,data=[[cloneData(sheet().cells[address(row,col)]||{raw:''})]],xlsxStyles=captureClipboardStyles(book,sheet(),data,[row],[col]);globalThis.pendingStyle={data,xlsxStyles,r:row,c:col};toast('서식을 적용할 셀 범위를 선택하세요. Esc로 취소합니다.');
}
function applyPaintFormat(clip){
 if(!clip||book.nativeSource||!permitOperation('formatCells'))return;try{const updates=[];if(!forSelection(key=>updates.push({key,cell:formatCellRecord(sheet().cells[key]||{raw:''},clip.data[0][0])})))return;preserveProtectedFormatting(updates);const added=adoptClipboardStyles(book,clip,updates,{mode:'formats'});checkpoint();if(added.length){book.xlsxStyles||=[];book.xlsxStyles.push(...added);}for(const u of updates)sheet().cells[u.key]=u.cell;changed();}catch(error){toast(error.message);}
}
function applyStyle(patch,{recordHistory=true}={}){if(commitEdit()===false||!permitOperation('formatCells'))return;if(patch.format&&!patch.numberFormat)patch={...patch,numberFormat:undefined,decimals:undefined};if(recordHistory)checkpoint();forSelection(k=>{const v=sheet().cells[k]||{raw:''};sheet().cells[k]={...v,style:{...v.style,...patch}};});changed();syncToolbar();}
function openCellFormat(initialTab='border'){
 if(commitEdit()===false||!permitOperation('formatCells'))return;dragging=false;fillStart=null;closeMenu();
 const target={...selection},sheetId=sheet().id,b=bounds();
 if((b.r2-b.r1+1)*(b.c2-b.c1+1)>100000)return toast('한 번에 최대 100,000개 셀을 편집할 수 있습니다.');
 const cell=sheet().cells[address(target.r,target.c)]||{},merges=mergeRanges(),targets=[];
 forSelection((key,r,c)=>targets.push({key,cell:sheet().cells[key]||{raw:''},rect:merges.find(m=>m.r1===r&&m.c1===c)||{r1:r,r2:r,c1:c,c2:c}}));
 if(!targets.length)return toast('표시된 셀을 선택하세요.');
 const range=targets.reduce((a,{rect:m})=>({r1:Math.min(a.r1,m.r1),r2:Math.max(a.r2,m.r2),c1:Math.min(a.c1,m.c1),c2:Math.max(a.c2,m.c2)}),{r1:Infinity,r2:-1,c1:Infinity,c2:-1});
 openCellFormatUI({modal,range:rangeLabel(),style:effectiveCellStyle(target.r,target.c),value:valueAt(target.r,target.c),workbook:{date1904:book.date1904},borderState:borderSummary(targets,range),initialTab,onClose:()=>focusGrid(),onApply:({patch,decisions,line,color})=>{
  if(sheet().id!==sheetId)return;selection={...target};
  const updates=targets.map(t=>{const style={...t.cell.style,...patch,...(Object.keys(decisions).length?borderPatch(t.cell.style,t.rect,range,decisions,line,color):{})};return {...t,style};}).filter(t=>JSON.stringify(t.cell.style||{})!==JSON.stringify(t.style));
  if(!updates.length)return;checkpoint();for(const t of updates)sheet().cells[t.key]={...t.cell,style:t.style};changed();
 }});
}
function openColorPalette(property){
 if(commitEdit()===false||!permitOperation('formatCells'))return;dragging=false;fillStart=null;
 const target={...selection},sheetId=sheet().id,b=bounds();
 if((b.r2-b.r1+1)*(b.c2-b.c1+1)>100000)return toast('한 번에 최대 100,000개 셀을 편집할 수 있습니다.');
 const title=property==='color'?'글꼴 색':'채우기 색';
 const current=effectiveCellStyle(target.r,target.c)[property]||(property==='color'?'#222222':'#ffffff');
 let chosen=/^#[0-9a-f]{6}$/i.test(current)?current:/^#[0-9a-f]{3}$/i.test(current)?'#'+[...current.slice(1)].map(c=>c+c).join(''): '#222222';
 const colors=['#222222','#ffffff','#ff0000','#c00000','#ffc000','#ffff00','#92d050','#00b050','#00b0f0','#0070c0','#7030a0','#808080'];
 const el=modal(title,`<p>적용 범위: <strong>${address(b.r1,b.c1)}:${address(b.r2,b.c2)}</strong></p><div class="color-swatches">${colors.map(color=>`<button type="button" data-swatch="${color}" aria-label="${color}" style="background:${color}"></button>`).join('')}</div><label>사용자 지정 색<input id="palette-color" type="color" value="${chosen}"></label><p id="color-preview">가나다 ABC 123</p>`,[{label:'적용',primary:true,action:dialog=>{
  if(sheet().id!==sheetId){dialog.remove();return;}
  selection={...target};applyStyle({[property]:chosen});dialog.remove();focusGrid();
 }}]);
 el.querySelector('[data-close]').textContent='취소';
 const preview=()=>{const sample=el.querySelector('#color-preview');sample.style.color=property==='color'?chosen:'#222222';sample.style.background=property==='background'?chosen:'#ffffff';el.querySelectorAll('[data-swatch]').forEach(button=>button.setAttribute('aria-pressed',String(button.dataset.swatch===chosen)));};
 el.querySelector('#palette-color').addEventListener('input',e=>{chosen=e.target.value;preview();});
 el.querySelectorAll('[data-swatch]').forEach(button=>button.addEventListener('click',()=>{chosen=button.dataset.swatch;el.querySelector('#palette-color').value=chosen;preview();}));
 preview();render();
}
function toggleStyle(k){applyStyle({[k]:!effectiveCellStyle(selection.r,selection.c)[k]});}
function renderSheets(){
 const list=$('#sheet-list'),existing=new Map([...list.children].map(el=>[el.dataset.sheet,el]));
 for(const [index,s] of visibleSheets().entries()){
  const el=existing.get(s.id)||document.createElement('button');existing.delete(s.id);
  el.className='sheet-tab'+(s.id===sheet().id?' active':'');el.dataset.sheet=s.id;
  if(el.textContent!==s.name)el.textContent=s.name;
  if(list.children[index]!==el)list.insertBefore(el,list.children[index]||null);
 }
 for(const el of existing.values())el.remove();
 if(!android)revealActiveSheet();
}
function revealActiveSheet(){
 const list=$('#sheet-list'),active=list.querySelector('.active');
 if(!active||!list.clientWidth)return;
 const bounds=list.getBoundingClientRect(),rect=active.getBoundingClientRect();
 if(rect.left<bounds.left)list.scrollLeft-=Math.ceil(bounds.left-rect.left);
 else if(rect.right>bounds.right)list.scrollLeft+=Math.ceil(rect.right-bounds.right);
}
function switchSheet(id){
 if(arrayConstraintsPending&&editing&&!busy)return afterArrayConstraints(()=>switchSheet(id));
 const next=book.sheets.find(s=>s.id===id);if(!next||next.state&&next.state!=='visible')return toast('숨겨진 시트입니다.');
 closeMenu();closeFilterMenu();if(commitEdit()===false)return false;
 if(android){
  const view=androidSession.activate(id,{selection:{...selection},left:$('#grid').scrollLeft,top:verticalScroll.top(),zoom,freeze:androidSession.getFreeze(sheet().id)});
  selection=view.selection;zoom=view.zoom;filteredRows=null;filterEnabled=false;makeLayout();$('#grid').scrollLeft=view.left;verticalScroll.setTop(view.top);
  renderSheets();renderPivotBar();render();updateTitle();if(history.pendingChanges)return changed();return true;
 }
 book.activeSheetId=id;selection={r:0,c:0,r2:0,c2:0};filteredRows=null;filterEnabled=false;verticalScroll.setTop(0);$('#grid').scrollLeft=0;makeLayout();renderSheets();render();return changed();
}
function addSheet(){checkpoint();let n=book.sheets.length+1;while(book.sheets.some(s=>s.name.toLowerCase()===`sheet${n}`))n++;const s={id:crypto.randomUUID(),name:`Sheet${n}`,cells:{},columnWidths:{},rowHeights:{},merges:[],charts:[]};book.sheets.push(s);switchSheet(s.id);}
function hideSheet(){if(book.nativeSource)return toast('XLSM의 시트 숨김 설정은 Excel에서 변경하세요.');const next=visibleSheets().find(s=>s.id!==sheet().id);if(!next)return toast('표시되는 시트가 하나 이상 있어야 합니다.');checkpoint();sheet().state='hidden';switchSheet(next.id);}
function unhideSheet(){if(book.nativeSource)return toast('XLSM의 시트 숨김 설정은 Excel에서 변경하세요.');const hidden=book.sheets.filter(s=>s.state==='hidden');if(!hidden.length)return toast(book.sheets.some(s=>s.state==='veryHidden')?'VBA로 숨겨진 시트는 Excel에서 표시 설정을 변경하세요.':'숨겨진 시트가 없습니다.');modal('시트 숨기기 취소',`<label>표시할 시트<select id="unhide-sheet">${hidden.map(s=>`<option value="${esc(s.id)}">${esc(s.name)}</option>`).join('')}</select></label>`,[{label:'표시',primary:true,action:el=>{const id=el.querySelector('#unhide-sheet').value,target=book.sheets.find(s=>s.id===id);if(target){checkpoint();target.state='visible';switchSheet(id);}el.remove();}}]);}
function closeMenu(){
 if(!menu)return;
 const restore=menu.contains(document.activeElement);
 menu.remove();menu=null;
 if(restore&&!android)(editing?editInput:$('#editor'))?.focus({preventScroll:true});
}
function menuKey(event){
 if(!menu||event.isComposing||event.keyCode===229)return;
 if(event.ctrlKey||event.metaKey||event.altKey)return;
 event.stopPropagation();
 if(['Escape','Tab','ArrowLeft','ArrowRight'].includes(event.key)){
  event.preventDefault();closeMenu();if(!editing)focusGrid();return;
 }
 if(event.key==='Enter'||event.key===' ')return;
 if(menu.classList.contains('validation-menu'))return;
 event.preventDefault();
 const buttons=[...menu.querySelectorAll('button:not(:disabled)')];
 const index=buttons.indexOf(document.activeElement);
 const to={Home:0,End:buttons.length-1,ArrowDown:(index+1)%buttons.length,
  ArrowUp:(index+buttons.length-1)%buttons.length};
 if(Object.hasOwn(to,event.key))buttons[to[event.key]]?.focus();
}
function showMenu(x,y,items){closeMenu();menu=document.createElement('div');menu.className='menu';menu.innerHTML=items.map(i=>i==='-'?'<hr>':`<button data-action="${i[0]}">${i[2]?icon(i[2]):''}<span>${i[1]}</span><span>${i[3]||''}</span></button>`).join('');document.body.append(menu);menuScrollOffsets=new WeakMap([document.scrollingElement,$('#ribbon'),$('#grid'),$('#grid-shell')].filter(Boolean).map(el=>[el,[el.scrollLeft,el.scrollTop]]));positionMenu(x,y);
 if(!android){
  menu.addEventListener('keydown',menuKey);
  menu.querySelector('button')?.focus({preventScroll:true});
 }
}
function positionMenu(x,y){
 if(!menu)return;
 menu.style.left=Math.max(8,Math.min(x,innerWidth-menu.offsetWidth-8))+'px';
 // A native caption can intercept pointer events even when the DOM reports
 // the button underneath as the hit target. Keep long menus below it.
 const top=android?8:8+$('.titlebar').offsetHeight;
 menu.style.top=Math.max(top,Math.min(y,innerHeight-menu.offsetHeight-8))+'px';
}
async function navigateName(name){const result=await runBusy('이름의 참조 범위를 확인하는 중…',()=>tasks.run('name-range',{sheetId:sheet().id,name}));if(!result)return toast('올바른 주소나 셀 범위를 참조하는 이름을 입력하세요. 일부 참조 형식은 아직 지원하지 않습니다.');if(result.sheetId!==sheet().id&&!switchSheet(result.sheetId))return;const b=result.range;selection={r:b.r1,c:b.c1,r2:b.r2,c2:b.c2};ensureVisible(b.r1,b.c1);syncToolbar();render();focusGrid();}
// A function can be inserted into the current formula without committing a
// half-typed expression as a separate, recoverable change.
function insertExpression(addition,target=editing?editInput:null,start=target?.selectionStart,end=target?.selectionEnd){
 if(!editing||!target?.value.startsWith('='))return startEdit('='+addition);
 target.setRangeText(addition,start,end,'end');target.focus();syncFormulaInput(target);
}
function functionLibrary(category=''){
 functionAssistant.hide();const target=editing?editInput:null,start=target?.selectionStart,end=target?.selectionEnd;
 return showFunctionLibrary({category,onClose:()=>{if(editing)editInput?.focus();else focusGrid();},onInsert:fn=>{
   rememberFunction(fn.name);
   const addition=fn.name+(fn.max===0?'()':'(');
   insertExpression(addition,target,start,end);
 }});
}
const editedDialog=()=>!android&&$('.backdrop[data-pending-input]');
if(!android){
 // A click in the shade is easy to miss on small screens. Text typed into
 // a modal isn't part of the workbook (or its recovery) until confirmed.
 document.addEventListener('input',event=>{
  const input=event.target;
  if(!input.matches?.('textarea,input:not([type]),input[type=text],input[type=number],input[type=url]')||
     input.matches('#find-text,#function-search,#command-query,[readonly]'))return;
  input.closest('.backdrop:not(.file-screen)')?.setAttribute('data-pending-input','');
 },true);
 document.addEventListener('click',event=>{
  if(event.target!==editedDialog())return;
  event.preventDefault();event.stopImmediatePropagation();
  toast('작성한 내용을 적용하거나 Esc로 취소하세요.');
 },true);
}
function modal(title,body,buttons=[]){
 const origin=document.activeElement;$('.backdrop')?.remove();const el=document.createElement('div');el.className='backdrop';
 el.innerHTML=`<section class="modal" role="dialog" aria-modal="true" aria-label="${esc(title)}"><h2>${title}</h2><div class="modal-body">${body}</div><div class="modal-actions"><button data-close>닫기</button>${buttons.map((b,i)=>`<button class="${b.primary?'primary':''} ${b.danger?'danger':''}" data-modal-button="${i}">${b.label}</button>`).join('')}</div></section>`;
 let composing=false;el.addEventListener('compositionstart',()=>{composing=true;});el.addEventListener('compositionend',()=>{composing=false;});el.addEventListener('focusout',()=>{composing=false;});
 el.addEventListener('click',e=>{if(e.target===el||e.target.closest('[data-close]'))el.remove();const b=e.target.closest('[data-modal-button]');if(b&&!b.disabled)buttons[+b.dataset.modalButton].action(el);});
 el.addEventListener('keydown',e=>{
  if(composing||e.isComposing||e.keyCode===229){e.stopImmediatePropagation();return;}
  if(e.defaultPrevented)return;
  if(e.key==='Escape'){e.preventDefault();el.remove();return;}
  if(e.key==='Tab'){
   const nodes=[...el.querySelectorAll('button:not([disabled]),input:not([disabled]),select:not([disabled]),textarea:not([disabled]),a[href],[tabindex]')].filter(node=>node.tabIndex>=0&&!node.closest('[hidden]')&&node.getClientRects().length),i=nodes.indexOf(document.activeElement);
   if(e.shiftKey&&i===0||!e.shiftKey&&i===nodes.length-1){e.preventDefault();nodes[e.shiftKey?nodes.length-1:0]?.focus();}
  }
  if(e.key==='Enter'&&e.target.tagName==='INPUT'&&!['checkbox','radio','file','range','color'].includes(e.target.type)){
   const index=buttons.findIndex(b=>b.primary&&!b.danger);
   const submit=index>=0?index:buttons.length===1&&!buttons[0].danger?0:-1;
   if(submit!==-1&&!el.querySelector('[data-modal-button="'+submit+'"]').disabled){
    e.preventDefault();buttons[submit].action(el);
   }
  }
 });
 const observer=new MutationObserver(()=>{if(el.isConnected)return;observer.disconnect();if($('.backdrop')||$('.vba-overlay'))return;if(android&&origin?.id==='formula'&&!editing){focusGrid();return;}if(origin?.isConnected&&origin.matches('input,textarea,[contenteditable=true]')&&origin.getClientRects().length)origin.focus({preventScroll:true});else focusGrid();});
 document.body.append(el);observer.observe(document.body,{childList:true});el.querySelector('input,select,textarea,button')?.focus();return el;
}
function editNote(){
 const key=address(selection.r,selection.c),owner=sheet(),original=owner.cells[key]?.note||'';
 function apply(note){
  if(note===original)return true;
  checkpoint();
  owner.cells[key]={raw:'',...owner.cells[key],note};
  return changed();
 }
 if(android)return promptText('셀 메모',key,original,apply);
 const dialog=modal('셀 메모','<label>'+key+'<textarea id="prompt-value" rows="5" aria-describedby="note-shortcut"></textarea></label><p id="note-shortcut">Enter로 줄 바꿈 · Ctrl+Enter로 확인</p>',[
  {label:'확인',primary:true,action:el=>{
    if(input.value===initial||apply(input.value))el.remove();
  }}
 ]);
 dialog.classList.add('note-editor');
 const input=dialog.querySelector('textarea');
 input.value=original;
 const initial=input.value;
 input.addEventListener('keydown',event=>{
  if((event.ctrlKey||event.metaKey)&&event.key==='Enter'&&!event.isComposing&&event.keyCode!==229){
   event.preventDefault();dialog.querySelector('.primary').click();
  }
 });
}
function promptText(title,label,value,onSubmit){modal(title,`<label>${label}<input id="prompt-value" value="${esc(value)}"></label>`,[{label:'확인',primary:true,action:el=>{if(onSubmit(el.querySelector('input').value)!==false)el.remove();}}]);}
async function copy(cut=false){
 if(cut&&pivotLocked())return;if(commitEdit()===false)return;return runBusy('선택한 셀을 복사하는 중…',async()=>{let b=bounds();
 for(const m of mergeRanges())if(m.r1<=b.r2&&m.r2>=b.r1&&m.c1<=b.c2&&m.c2>=b.c1)b={r1:Math.min(b.r1,m.r1),r2:Math.max(b.r2,m.r2),c1:Math.min(b.c1,m.c1),c2:Math.max(b.c2,m.c2)};
 if((b.r2-b.r1+1)*(b.c2-b.c1+1)>100000)return toast('선택 범위가 너무 큽니다.');
 const sourceRows=[],sourceCols=[];for(let r=b.r1;r<=b.r2;r++)if(!hiddenRow(r))sourceRows.push(r);for(let c=b.c1;c<=b.c2;c++)if(!hiddenCol(c))sourceCols.push(c);
 if(cut&&(sourceRows.length!==b.r2-b.r1+1||sourceCols.length!==b.c2-b.c1+1))return toast('잘라내기는 숨김 행·열이 없는 연속 범위에서 사용하세요.');
 if(!sourceRows.length||!sourceCols.length)return toast('표시된 셀을 선택하세요.');
 if(cut&&(sheet().tables||[]).some(t=>{const r=tableBounds(t.range);return overlaps(r,b)&&(t.headerRow&&b.r1<=r.r1&&b.r2>=r.r1||t.totalsRow&&b.r1<=r.r2&&b.r2>=r.r2);}))return toast('표의 머리글이나 요약 행을 잘라내어 옮길 수 없습니다. 표 데이터를 복사하거나 일반 범위로 변환하세요.');
 const merges=(sheet().merges||[]).filter(m=>{const [a,z]=m.split(':').map(parseAddress);return a.r>=b.r1&&z.r<=b.r2&&a.c>=b.c1&&z.c<=b.c2;});
 if(merges.length&&(sourceRows.length!==b.r2-b.r1+1||sourceCols.length!==b.c2-b.c1+1))return toast('숨김 셀이 있는 병합 범위는 복사할 수 없습니다.');
 if(cut&&!permitUpdates(sourceRows.flatMap(r=>sourceCols.map(c=>({key:address(r,c)})))))return;
 const data=sourceRows.map(r=>sourceCols.map(c=>cloneData(sheet().cells[address(r,c)]||{raw:''}))),calculated=await tasks.run('calculate',{refs:sourceRows.flatMap(r=>sourceCols.map(c=>[sheet().id,address(r,c)]))}),copyValues=new Map(calculated.values.map(([,ref,value])=>[ref,value])),values=sourceRows.map(r=>sourceCols.map(c=>copyValues.get(address(r,c)))),errorMap=new Map(calculated.values.map(([,ref,,,error])=>[ref,error])),errors=sourceRows.map(r=>sourceCols.map(c=>errorMap.get(address(r,c))||null));
 normalizeArrayCopy(sheet(),data,values,sourceRows,sourceCols,(value,r,c)=>scalarRaw(value,{error:errors[r][c]}));
 for(let r=0;r<sourceRows.length;r++)for(let c=0;c<sourceCols.length;c++)if(cellFormulaHidden(book,sheet(),address(sourceRows[r],sourceCols[c]))){data[r][c].raw=scalarRaw(values[r][c],{error:errors[r][c]});delete data[r][c].xlsxFormula;delete data[r][c].cachedValue;delete data[r][c].cachedFormula;}
 const xlsxStyles=captureClipboardStyles(book,sheet(),data,sourceRows,sourceCols),copied={data,values,errors,sourceRows,sourceCols,merges,r:b.r1,c:b.c1},displayStyles=new Map(calculated.values.map(([,ref,,style])=>[ref,style]));
 const rich=copyTable(copied,{date1904:book.date1904,columnWidths:sourceCols.map(c=>sheet().columnWidths[c]||90),rowHeights:sourceRows.map(r=>sheet().rowHeights?.[r]||sheet().defaultRowHeight||25),displayStyles:(r,c)=>({...effectiveCellStyle(sourceRows[r],sourceCols[c]),...displayStyles.get(address(sourceRows[r],sourceCols[c]))})}),text=rich.text,token=crypto.randomUUID();rich.html=rich.html.replace('<table ',`<table data-studio-copy="${token}" `);
 clipboard={text,token,html:rich.html,date1904:book.date1904===true,xlsxStyles,data,values,errors,sourceRows,sourceCols,merges,r:b.r1,c:b.c1,sheetId:sheet().id,documentId:documentLocation.id(),sourceCells:new WeakRef(history.raw.sheets.find(s=>s.id===sheet().id).cells),cut,outline:true};renderCopyOutline();try{if(android&&androidHost()?.writeClipboard)await androidHost().writeClipboard(rich);else if(window.desktop?.writeClipboard)await window.desktop.writeClipboard(rich);else if(globalThis.ClipboardItem&&navigator.clipboard.write)await navigator.clipboard.write([new ClipboardItem({'text/plain':new Blob([rich.text],{type:'text/plain'}),'text/html':new Blob([rich.html],{type:'text/html'})})]);else await navigator.clipboard.writeText(text);toast(cut?'잘라낼 셀을 선택했습니다.':'선택한 셀을 복사했습니다.');}catch{toast('앱 내부 클립보드에 복사했습니다.');}
});
}

function pasteTextContext(source,clip){
 const textChars=history.stats.textChars;if(!source)return {textChars};
 const keys=new Set(clip.data.flatMap((row,r)=>row.map((_,c)=>address(clip.sourceRows?.[r]??clip.r+r,clip.sourceCols?.[c]??clip.c+c))));
 const removed=[...keys].reduce((n,key)=>n+(source.cells[key]?.raw?.length||0),0);
 return {textChars:textChars-removed,...(source===sheet()?{removedKeys:keys}:{})};
}
function pasteText(text,options={}){if(busy||pivotLocked())return;refreshClipboard();const b=options.externalTable||(clipboard?.text===text?clipboard:null);if(b?.documentId&&b.documentId!==documentLocation.id()&&!['values','formats'].includes(options.mode)&&(!options.operation||options.operation==='none')&&b.data.some(row=>row.some(cell=>formulaHasExternalReferences(cell.raw))))throw Error('다른 문서의 외부 참조 수식은 값으로 붙여넣기를 사용하세요. 연결 번호가 다른 파일을 가리킬 수 있습니다.');const rows=b?b.data:text.replace(/\r/g,'').replace(/\n$/,'').split('\n').map(r=>r.split('\t').map(raw=>({raw})));const start={r:bounds().r1,c:bounds().c1},source=b?.cut?book.sheets.find(s=>s.id===b.sheetId):null;if(b?.cut&&source===sheet()&&start.r===b.r&&start.c===b.c)return;if(b?.cut&&(!source||source.pivot))throw Error('잘라내기 원본이 없거나 피벗 결과입니다. 다시 복사하세요.');const plan=pastePlan(sheet(),b||{data:rows,r:start.r,c:start.c,plainText:true},start,{...options,...pasteTextContext(source,b),styleAt:(r,c)=>effectiveCellStyle(r,c),date1904:book.date1904===true,calendarKindAt,selection:bounds(),hiddenRow,hiddenCol,evaluate:k=>evaluateCell(book,sheet().id,k)});const headerPlan=prepareHeaders(plan.updates,{auto:!b?.cut});if(!headerPlan)return;plan.updates=headerPlan.updates;if(plan.merges.some(m=>(sheet().tables||[]).some(t=>overlaps(tableBounds(m),tableBounds(t.range)))))return toast('표 안에는 병합 셀을 붙여넣을 수 없습니다.');if(!permitUpdates(plan.updates,{formatOnly:options.mode==='formats',deferNativeStyles:true}))return;preserveProtectedFormatting(plan.updates);if(sheetIsProtected(sheet())){if(!protectionAllows(sheet(),'formatRows'))plan.rowHeightUpdates=[];plan.merges=[...(sheet().merges||[])];}if(source){try{assertCellUpdates(book,source,b.data.flatMap((row,r)=>row.map((_,c)=>({key:address(b.sourceRows?.[r]??b.r+r,b.sourceCols?.[c]??b.c+c)}))));assertNativeCellTransfers(book,source,b.data.flatMap((row,r)=>row.map((_,c)=>({key:address(b.sourceRows?.[r]??b.r+r,b.sourceCols?.[c]??b.c+c),cell:{raw:''}}))));}catch(error){toast(error.message);return;}}const addedStyles=sheetIsProtected(sheet())&&!protectionAllows(sheet(),'formatCells')?[]:adoptClipboardStyles(book,b,plan.updates,options);assertNativeCellTransfers(book,sheet(),plan.updates,{styles:[...(book.xlsxStyles||[]),...addedStyles]});checkpoint();if(addedStyles.length){book.xlsxStyles||=[];book.xlsxStyles.push(...addedStyles);}applyTableHeaderEdits(book,sheet(),headerPlan);if(source){source.merges=(source.merges||[]).filter(m=>!b.merges?.includes(m));}if(source)b.data.forEach((row,r)=>row.forEach((_,c)=>delete source.cells[address(b.sourceRows?.[r]??b.r+r,(b.sourceCols?.[c]??b.c+c))]));for(const {key,cell} of plan.updates)sheet().cells[key]=cell;for(const {row,height} of plan.rowHeightUpdates)sheet().rowHeights[row]=height;sheet().merges=source===sheet()?plan.merges.filter(m=>!b.merges?.includes(m)):plan.merges;
 if(b?.cut){const range={r1:b.r,c1:b.c,r2:b.r+b.data.length-1,c2:b.c+b.data[0].length-1},dr=start.r-b.r,dc=start.c-b.c;
 for(const owner of book.sheets){const moved=new Set(plan.updates.map(u=>u.key));const rewrite=f=>moveFormulaReferences(f,{sourceSheet:source.name,targetSheet:sheet().name,ownerSheet:owner.name,range,dr,dc});for(const [key,cell] of Object.entries(owner.cells))if(cell.raw?.startsWith('='))cell.raw=owner===sheet()&&source!==sheet()&&moved.has(key)?moveFormulaReferences(cell.raw,{sourceSheet:source.name,targetSheet:sheet().name,ownerSheet:owner.name,range,dr,dc,originSheet:source.name}):rewrite(cell.raw);for(const rule of owner.conditionalRules||[])rule.formulae=rule.formulae.map(rewrite);}
 for(const named of book.chartNames||[])named.formula=moveFormulaReferences(named.formula,{sourceSheet:source.name,targetSheet:sheet().name,ownerSheet:source.name,range,dr,dc});clipboard=null;
 }selection={...selection,r:start.r,c:start.c};selection.r2=start.r+plan.height-1;selection.c2=start.c+plan.width-1;changed({rebuild:plan.rowHeightUpdates.length>0});}
function pasteSpecial(){if(commitEdit()===false)return;if(!clipboard)return toast('먼저 앱에서 셀 범위를 복사하세요.');if(clipboard.cut)return toast('선택하여 붙여넣기는 복사한 셀에 사용하세요.');openPasteSpecial({modal,onPaste:options=>pasteText(clipboard.text,options)});}
function pasteContent(text,html){if(arrayConstraintsPending)return afterArrayConstraints(()=>pasteContent(text,html));const own=clipboard&&html?.includes(`data-studio-copy="${clipboard.token}"`);const externalTable=html&&!own?spreadsheetTable(html):null;pasteText(text,externalTable?{externalTable}:{});}
async function paste(){if(!canEditAndroid()||commitEdit()===false)return;focusGrid();if(android&&androidHost()?.readClipboard){try{const content=await androidHost().readClipboard();pasteContent(content.text||'',content.html||'');}catch(error){toast(error.message);}return;}if(window.desktop?.pasteClipboard){try{await window.desktop.pasteClipboard();}catch(error){toast(error.message);}return;}try{if(navigator.clipboard.read){const items=await navigator.clipboard.read();let text='',html='';for(const item of items){if(item.types.includes('text/plain'))text=await(await item.getType('text/plain')).text();if(item.types.includes('text/html'))html=await(await item.getType('text/html')).text();}pasteContent(text,html);}else pasteText(await navigator.clipboard.readText());}catch(e){toast(e.message||'Ctrl+V로 붙여넣어 주세요.');}}
function fillDown(right=false){
 if(pivotLocked())return;const b=bounds(),origin=right?{...b,c2:b.c1}:{...b,r2:b.r1};
 if(arrayRegions(sheet()).some(a=>overlaps(a,origin)))return toast('배열 결과는 복사하여 붙여넣거나 값으로 붙여넣으세요.');
 if((b.r2-b.r1+1)*(b.c2-b.c1+1)>100000)return toast('한 번에 최대 100,000개 셀을 편집할 수 있습니다.');
 if(right?b.c2<=b.c1:b.r2<=b.r1)return;
 let firstRow=b.r1,firstCol=b.c1;while(firstRow<=b.r2&&hiddenRow(firstRow))firstRow++;while(firstCol<=b.c2&&hiddenCol(firstCol))firstCol++;
 if(firstRow>b.r2||firstCol>b.c2)return;
 const targets=[];let overwrittenChars=0;
 for(let r=b.r1;r<=b.r2;r++)for(let c=b.c1;c<=b.c2;c++){
  if(!editableCell(r,c)||(right?c===firstCol:r===firstRow))continue;
  const key=address(r,c);targets.push({key,r,c});overwrittenChars+=sheet().cells[key]?.raw?.length||0;
 }
 try{
  const updates=[],checkText=createEditTextBudget(history.stats.textChars,overwrittenChars);
  for(const {key,r,c} of targets){const sr=right?r:firstRow,sc=right?firstCol:c,source=sheet().cells[address(sr,sc)]||{raw:''};let raw=source.raw||'';if(raw.startsWith('='))raw=shiftFormula(raw,r-sr,c-sc);checkText(raw);updates.push({key,cell:{...cloneData(source),raw}});}
  const plan=prepareHeaders(updates);if(!plan||!plan.updates.length||!permitUpdates(plan.updates))return;preserveProtectedFormatting(plan.updates);checkpoint();applyTableHeaderEdits(book,sheet(),plan);for(const {key,cell} of plan.updates)sheet().cells[key]=cell;changed();
 }catch(error){toast(error.message);}
}
function startFill(){
 if(editing||pivotLocked())return;
 const b=bounds();if(arrayRegions(sheet()).some(a=>overlaps(a,b)))return toast('배열 결과는 복사하여 붙여넣거나 값으로 붙여넣으세요.');if((b.r2-b.r1+1)*(b.c2-b.c1+1)>100000)return toast('한 번에 최대 100,000개 셀을 채울 수 있습니다.');
 const data={};for(let r=b.r1;r<=b.r2;r++)for(let c=b.c1;c<=b.c2;c++){const key=address(r,c);if(sheet().cells[key])data[key]=cloneData(sheet().cells[key]);}
 fillStart={...selection,b,data,book,sheetId:sheet().id};dragging=true;
}
function cancelFill(){
 if(!fillStart)return;
 const start=fillStart;fillStart=null;dragging=false;
 if(start.book===book&&start.sheetId===sheet().id)selection={r:start.r,c:start.c,r2:start.r2,c2:start.c2};render();
}
function finishFill(){
 const start=fillStart;fillStart=null;
 if(start.book!==book||start.sheetId!==sheet().id){render();return;}
 try{
  const updates=autoFillPlan({sourceCells:start.data,currentCells:sheet().cells,textChars:history.stats.textChars,sourceRange:start.b,targetRange:bounds(),hiddenRow,hiddenCol,isEditable:editableCell});
  const plan=prepareHeaders(updates);if(!plan||!plan.updates.length||!permitUpdates(plan.updates))return;
  preserveProtectedFormatting(plan.updates);checkpoint();applyTableHeaderEdits(book,sheet(),plan);for(const {key,cell} of plan.updates)sheet().cells[key]=cell;changed();focusGrid();
 }catch(error){selection={r:start.r,c:start.c,r2:start.r2,c2:start.c2};render();toast(error.message);}
}
function merge(){
 if(pivotLocked())return;
 const b=bounds(),owner=sheet(),existing=owner.merges||[];
 if((owner.tables||[]).some(t=>overlaps(tableBounds(t.range),b)))return toast('표 안의 셀은 병합할 수 없습니다.');
 const label=rangeLabel();
 const found=existing.find(m=>{
  const [a,z]=m.split(':').map(parseAddress);
  return b.r1>=a.r&&b.r1<=z.r&&b.c1>=a.c&&b.c1<=z.c;
 });
 if(found){checkpoint();owner.merges=existing.filter(m=>m!==found);changed();return;}
 if(!label.includes(':'))return toast('병합할 셀 범위를 선택하세요.');
 if((b.r2-b.r1+1)*(b.c2-b.c1+1)>100000)return toast('한 번에 최대 100,000개 셀을 병합할 수 있습니다.');
 if(arrayRegions(owner).some(a=>overlaps(a,b)))return toast('배열 수식이 포함된 셀은 병합할 수 없습니다.');
 if(mergeRanges().some(m=>overlaps(m,b)))return toast('선택한 범위와 겹치는 기존 병합을 먼저 해제하세요.');
 for(let r=b.r1;r<=b.r2;r++)for(let c=b.c1;c<=b.c2;c++){
  if(r===b.r1&&c===b.c1)continue;
  const cell=owner.cells[address(r,c)];
  if(cell?.raw||cell?.note||cell?.xlsxValue)return toast('첫 셀 외의 셀에 값이나 메모가 있습니다. 내용을 옮긴 뒤 병합하세요.');
 }
 checkpoint();owner.merges=[...existing,label];const k=address(b.r1,b.c1);
 owner.cells[k]={...owner.cells[k],raw:owner.cells[k]?.raw||'',style:{...owner.cells[k]?.style,align:'center'}};
 select(b.r1,b.c1);changed();
}
function usedBounds(){let r=0,c=0;for(const k of Object.keys(sheet().cells)){const p=parseAddress(k);r=Math.max(r,p.r);c=Math.max(c,p.c);}for(const a of arrayRegions(sheet())){r=Math.max(r,a.r2);c=Math.max(c,a.c2);}return {r,c};}
function visibleRow(r,direction=1){while(r>=0&&r<MAX_ROWS&&(filteredRows?.has(r)||sheet().rowHeights?.[r]===0))r+=direction;return Math.max(0,Math.min(MAX_ROWS-1,r));}
async function toggleFilter(){
 if(pivotLocked())return;if(commitEdit()===false)return;closeFilterMenu();const s=sheet(),table=tableAt(s,selection.r,selection.c);if(table){if(book.nativeSource)return toast('XLSM의 표 필터 구성은 Excel에서 변경하세요.');if(!permitOperation('autoFilter'))return;if(!table.headerRow)return toast('머리글이 없는 표에는 필터를 표시할 수 없습니다.');checkpoint();if(table.filter)delete table.filter;else{const b=tableBounds(table.range);table.filter={range:{...b,r2:b.r2-(table.totalsRow?1:0)},columns:{},hiddenRows:[]};for(const column of table.columns)column.filterButton=true;}changed({rebuild:true});return;}
 return runBusy('필터 범위를 확인하는 중…',async()=>{const range=s.autoFilter?null:await tasks.run('infer-filter',{sheetId:s.id,selection:bounds()});if(range&&(s.tables||[]).some(t=>overlaps(tableBounds(t.range),range)))return toast('표 안의 셀을 선택해 표 필터를 사용하세요.');checkpoint();if(s.autoFilter)delete s.autoFilter;else s.autoFilter={range,columns:{},hiddenRows:[]};changed({rebuild:true});focusGrid();});
}
function clearFilters(){const {table,filter}=selectedFilterContext();if(!filterActive({autoFilter:filter}))return;if(table&&book.nativeSource)return toast('XLSM의 표 필터는 Excel에서 변경하세요.');if(!permitOperation('autoFilter'))return;checkpoint();filter.columns={};filter.hiddenRows=[];delete filter.unsupported;changed({rebuild:true});}
async function sortFiltered(c,desc,tableId){if(commitEdit()===false)return;return runBusy('필터 범위를 정렬하는 중…',async()=>{const result=await tasks.run('sort-filter',{sheetId:sheet().id,column:c,desc,tableId});checkpoint();book.xlsxStyles=result.xlsxStyles;sheet().cells=history.acceptCells(result.cells,result.description);sheet().autoFilter=result.autoFilter;if(result.tableId)sheet().tables.find(t=>t.id===result.tableId).filter=result.tableFilter;pendingImportToken=result.token;changed({rebuild:true});});}
async function applyFilterRule(column,rule,tableId){if(!permitOperation('autoFilter'))return;return runBusy('필터를 적용하는 중…',async()=>{const filter=await tasks.run('filter',{sheetId:sheet().id,column,rule,tableId});checkpoint();if(tableId)sheet().tables.find(t=>t.id===tableId).filter=filter;else sheet().autoFilter=filter;changed({rebuild:true});});}
async function openColumnFilter(column,anchor,tableId){
 if(commitEdit()===false)return;closeMenu();const s=sheet(),table=tableId===undefined?tableAt(s,selection.r,selection.c):tableId?s.tables?.find(t=>t.id===tableId):null,f=table?table.filter:s.autoFilter;if(!f)return;
 if(table&&book.nativeSource)return toast('XLSM의 표 필터는 Excel에서 편집하세요.');if(!permitOperation('autoFilter'))return;
 if(f.unsupported?.length)return toast('이 문서의 미지원 아이콘·색 또는 동적 날짜 필터는 Excel에서 편집하거나 지우기를 먼저 사용하세요.');
 if(!anchor){const b=f.range;ensureVisible(b.r1,column);const rect=cellRect(b.r1,column),grid=$('#grid-shell').getBoundingClientRect();anchor={left:grid.left+rect.x,bottom:grid.top+rect.y+rect.h};}
 const prepared=await runBusy('필터 항목을 읽는 중…',()=>tasks.run('filter-options',{sheetId:s.id,column,tableId:table?.id}));if(!prepared)return;
 openFilterMenu({book,sheet:table?{...s,autoFilter:f}:s,column,anchor,prepared,focusGrid:()=>focusGrid(),sort:desc=>sortFiltered(column,desc,table?.id),apply:rule=>applyFilterRule(column,rule,table?.id)});
}
const boundsLabel=b=>`${address(b.r1,b.c1)}:${address(b.r2,b.c2)}`;
async function performSort(range,column,desc,headers){
 const data={...range,r1:range.r1+(headers?1:0)};if(data.r2<=data.r1)return toast('정렬할 데이터 행이 두 개 이상 필요합니다.');
 return runBusy('선택 범위를 정렬하는 중…',async()=>{const result=await tasks.run('sort',{sheetId:sheet().id,range:data,column,desc});checkpoint();book.xlsxStyles=result.xlsxStyles;sheet().cells=history.acceptCells(result.cells,result.description);pendingImportToken=result.token;changed();toast(`${boundsLabel(range)} 범위를 정렬했습니다.`);});
}
async function sortData(desc){
 if(pivotLocked())return;if(commitEdit()===false)return;
 const selectedTable=tableAt(sheet(),selection.r,selection.c);if(selectedTable?.filter)return sortFiltered(selection.c,desc,selectedTable.id);
 if(sheet().autoFilter){const f=sheet().autoFilter,b=f.range;if(selection.r>=b.r1&&selection.r<=b.r2&&selection.c>=b.c1&&selection.c<=b.c2)return sortFiltered(selection.c,desc);}
 const plan=await runBusy('정렬할 데이터 영역을 확인하는 중…',()=>tasks.run('sort-plan',{sheetId:sheet().id,selection:bounds(),column:selection.c}));if(!plan)return;
 if(!plan.review)return performSort(plan.range,plan.column,desc,plan.headers);
 const range=()=>plan.expandedRange&&el.querySelector('#sort-expand').checked?plan.expandedRange:plan.range;
 const el=modal('정렬 범위 확인',`${plan.expandedRange?'<label><input id="sort-expand" type="checkbox" checked> 같은 행의 다른 열도 함께 정렬</label>':''}<p>정렬 범위: <strong id="sort-range"></strong></p><label><input id="sort-headers" type="checkbox"> 첫 행을 머리글로 사용</label>`,[{label:'정렬',primary:true,action:()=>{const selected=range(),headers=el.querySelector('#sort-headers').checked;el.remove();performSort(selected,plan.column,desc,headers);}}]);
 const update=()=>{el.querySelector('#sort-range').textContent=boundsLabel(range());el.querySelector('#sort-headers').checked=(range()===plan.expandedRange?plan.expandedGuess:plan).headers;};el.querySelector('#sort-expand')?.addEventListener('change',update);update();
}
async function removeDuplicates(){
 if(pivotLocked()||commitEdit()===false)return;
 const sheetId=sheet().id,selection=bounds(),revision=tasks.revision;
 const preview=await runBusy('중복된 행을 확인하는 중…',()=>tasks.run('duplicate-preview',{sheetId,selection}));
 if(!preview)return;
 const {range,withHeader,withoutHeader}=preview;
 if(!withHeader&&!withoutHeader)return toast('선택 범위에 중복된 행이 없습니다.');
 const el=modal('중복된 항목 제거',
  '<p><strong>'+boundsLabel(range)+'</strong> 범위의 모든 열을 비교합니다. 값과 수식이 같은 행은 첫 번째만 남깁니다.</p>'+
  '<label class="worksheet-check"><input type="checkbox" id="duplicates-header" checked> 내 데이터에 머리글 표시</label>'+
  '<p data-duplicate-count role="status"></p><p>선택한 범위 안에서만 셀을 위로 옮깁니다. 범위 밖의 셀은 이동하지 않습니다.</p>',
  [{label:'제거',primary:true,action:async dialog=>{
   if(revision!==tasks.revision||sheetId!==sheet().id){dialog.remove();toast('데이터가 변경되었습니다. 다시 선택하세요.');return;}
   const headers=dialog.querySelector('#duplicates-header').checked,count=headers?withHeader:withoutHeader;
   if(!count)return;
   dialog.remove();
   await runBusy('중복된 행을 제거하는 중…',async()=>{
    const result=await tasks.run('remove-duplicates',{sheetId,selection:range,headers,count});
    if(tasks.revision!==revision){await tasks.discardImport(result.token);throw Error('데이터가 변경되어 중복 제거를 취소했습니다.');}
    checkpoint();book.xlsxStyles=result.xlsxStyles;
    sheet().cells=history.acceptCells(result.cells,result.description);
    pendingImportToken=result.token;
    if(!changed()){pendingImportToken=undefined;await tasks.discardImport(result.token);return;}
    toast(result.removed.toLocaleString()+'개 중복 행을 제거했습니다. 실행 취소로 복원할 수 있습니다.');
   });
  }}]);
 const check=el.querySelector('#duplicates-header'),apply=el.querySelector('.primary');
 function refresh(){
  const count=check.checked?withHeader:withoutHeader;
  apply.disabled=!count;
  el.querySelector('[data-duplicate-count]').textContent='제거할 중복 행 '+count.toLocaleString()+'개';
 }
 check.addEventListener('change',refresh);refresh();
}
async function structural(axis,delta){
 if(pivotLocked()||commitEdit()===false)return;const b=bounds(),index=axis==='r'?b.r1:b.c1,count=axis==='r'?b.r2-b.r1+1:b.c2-b.c1+1,sheetId=sheet().id;
 if(count>10000)return toast('한 번에 최대 10,000개 행 또는 열을 변경할 수 있습니다.');
 return runBusy('행·열과 수식 참조를 변경하는 중…',async()=>{
  const result=await tasks.run('structure',{sheetId,options:{axis,index,count,delta}}),locationId=documentLocation.id();checkpoint();book=history.replace(result.book,result.description);documentLocation.carry(locationId);bindEvaluator();if(clipboard)clipboard.outline=false;pendingImportToken=result.token;
  selection=axis==='r'?{r:index,c:b.c1,r2:index,c2:b.c2}:{r:b.r1,c:index,r2:b.r2,c2:index};changed({rebuild:true});
 });
}
async function applyTableOperation(operation,values,tableId){return runBusy('표를 변경하는 중…',async()=>{try{
 const plan=await tasks.run('table-plan',{sheetId:sheet().id,operation,values,tableId});if(operation==='convert'){
  for(const owner of book.sheets)assertCellUpdates(book,owner,plan.updates.filter(u=>u.sheetId===owner.id));checkpoint();
  for(const {sheetId,key,cell} of plan.updates)book.sheets.find(s=>s.id===sheetId).cells[key]=cell;for(const {sheetId,...metadata} of plan.metadata)Object.assign(book.sheets.find(s=>s.id===sheetId),metadata);if(plan.chartNames)book.chartNames=plan.chartNames;book.referenceCachesValid=false;return {ok:changed({rebuild:true})};
 }if(!permitUpdates(plan.updates))return {ok:false,error:'선택 범위에 편집할 수 없는 셀이 있습니다.'};
 checkpoint();if(plan.rename){const old=sheet().tables.find(t=>t.id===tableId);renameTableReferences(book,sheet(),old,{name:plan.table.name});for(const column of plan.table.columns)for(const key of ['formula','totalsFormula'])if(column[key]!==undefined)column[key]=rewriteTableFormula(column[key],{tableName:plan.rename.from,newTableName:plan.rename.to,implicit:true});}
 if(plan.styleMetadata){book.xlsxDxfs=plan.styleMetadata.xlsxDxfs;book.xlsxTableStyles=plan.styleMetadata.xlsxTableStyles;}
 sheet().tables||=[];if(plan.create)sheet().tables.push(plan.table);else{const index=sheet().tables.findIndex(t=>t.id===tableId);if(index<0)throw Error('표가 변경되었습니다. 다시 선택하세요.');sheet().tables[index]=plan.table;}
 for(const {key,cell} of plan.updates)sheet().cells[key]=cell;book.referenceCachesValid=false;const ok=changed({rebuild:true});return {ok};
 }catch(error){history.rollback();book=history.book;bindEvaluator();return {ok:false,error:error.message};}});}
async function tableStyle(){if(commitEdit()===false||pivotLocked())return;const table=tableAt(sheet(),selection.r,selection.c),b=table?tableBounds(table.range):await chartSelectionRange();if(!b)return;
 openTableUI({book,sheet:sheet(),table,range:boundsLabel(b),modal,column:selection.c-b.c1,onApply:applyTableOperation,onCalculate:(id,values)=>applyTableOperation('calculate',values,id)});
}
function tableCalculate(){const table=tableAt(sheet(),selection.r,selection.c);if(!table)return toast('표 안의 셀을 선택하세요.');openCalculatedColumnUI({table,modal,column:selection.c-tableBounds(table.range).c1,onCalculate:(id,values)=>applyTableOperation('calculate',values,id)});}
function renderTableBar(){let bar=$('#table-bar');if(!bar){bar=document.createElement('div');bar.id='table-bar';bar.className='table-bar';$('#pivot-bar').after(bar);}const table=tableAt(sheet(),selection.r,selection.c);bar.hidden=!table;if(!table){bar.innerHTML='';delete bar.dataset.signature;return;}const b=tableBounds(table.range),text=`<strong>표: ${esc(table.name)}</strong><span>${esc(table.range)} · ${Math.max(0,b.r2-b.r1+1-(table.headerRow?1:0)-(table.totalsRow?1:0)).toLocaleString()}개 데이터 행</span>${btn('table-style','표 관리','table')}${btn('table-calc','계산 열','formula')}`;const signature=[table.id,table.name,table.range,table.headerRow,table.totalsRow].join('|');if(bar.dataset.signature!==signature){bar.dataset.signature=signature;bar.innerHTML=text;}}

function validation(){const owner=sheet(),current=book;openValidationUI({book,sheet:owner,range:rangeLabel(),modal,checkpoint,changed,toast,review:range=>runBusy('현재 입력을 검사하는 중…',()=>tasks.run('validation-review',{sheetId:owner.id,range})),isCurrent:()=>book===current&&sheet()===owner});}
function conditional(){if(commitEdit()===false)return;openConditionalUI({sheet:sheet(),range:rangeLabel(),modal,checkpoint,changed,toast,native:!!book.nativeSource});}
function setFreeze(mode){if(android&&androidSession.mode==='view'){const f=mode==='first-row'?{rows:1,cols:0}:mode==='first-col'?{rows:0,cols:1}:mode==='none'?{rows:0,cols:0}:{rows:selection.r,cols:selection.c};androidSession.setFreeze(sheet().id,f);makeLayout();render();return;}if(commitEdit()===false)return;const f=mode==='first-row'?{rows:1,cols:0}:mode==='first-col'?{rows:0,cols:1}:mode==='none'?{rows:0,cols:0}:{rows:selection.r,cols:selection.c};if(mode==='selection'&&!f.rows&&!f.cols)return toast('고정할 행 아래, 열 오른쪽의 셀을 선택하세요.');const g=$('#grid');if(f.rows&&layout.rows[f.rows]>g.clientHeight-HEADER_H-40||f.cols&&layout.cols[f.cols]>g.clientWidth-HEADER_W-60)return toast('고정 영역이 화면보다 큽니다. 더 위쪽/왼쪽 셀을 선택하세요.');if(mergeRanges().some(m=>m.r1<f.rows&&m.r2>=f.rows||m.c1<f.cols&&m.c2>=f.cols))return toast('병합 셀을 가로지르는 위치에는 틀을 고정할 수 없습니다.');checkpoint();sheet().freeze=f;g.scrollLeft=0;verticalScroll.setTop(0);changed();}
function sizeCells(axis,mode,onlyIndex){
 if(busy||openingFile)return;
 if(mode==='fit'&&arrayConstraintsPending)return afterArrayConstraints(()=>sizeCells(axis,mode,onlyIndex));
 if(commitEdit()===false||!permitOperation(axis==='c'?'formatColumns':'formatRows'))return;
 const b=bounds(),start=onlyIndex??(axis==='r'?b.r1:b.c1),end=onlyIndex??(axis==='r'?b.r2:b.c2),prop=axis==='r'?'rowHeights':'columnWidths',s=sheet();
 if(end-start>10000)return toast('한 번에 최대 10,000개 행/열을 변경할 수 있습니다.');
 if(mode!=='fit')return apply();
 const revision=tasks.revision,source=history.raw,owner=source.sheets.find(sh=>sh.id===s.id);
 return runBusy(axis==='c'?'열 너비를 계산하는 중…':'행 높이를 계산하는 중…',async({signal})=>{
  const sizes=await measureAutoFit({
   book:source,sheet:owner,axis,start,end,zoom,signal,ctx:document.createElement('canvas').getContext('2d'),
   defaultFont:android?'Arial':getComputedStyle($('#grid')).fontFamily,hasFilter:filterHeaderForCell,
   calculate:async refs=>(await tasks.run('calculate',{refs})).values
  });
  if(revision!==tasks.revision||history.raw!==source||sheet()!==s)return toast('문서가 변경되었습니다. 자동 맞춤을 다시 실행하세요.');
  signal.throwIfAborted();
  apply(sizes);
 },{cancelable:true,cancelLabel:'자동 맞춤 취소',cancelMessage:'자동 맞춤을 취소했습니다.'});
 function apply(sizes){
  const beforeDimensions=dimensionSnapshot(s);checkpoint();s.hiddenSizes||={rows:{},cols:{}};const saved=s.hiddenSizes[axis==='r'?'rows':'cols'],normal=axis==='r'?s.defaultRowHeight||25:s.defaultColumnWidth||90;
  for(let n=start;n<=end;n++){
   if(mode==='hide'){if(s[prop][n]!==0)saved[n]=s[prop][n]||normal;s[prop][n]=0;}
   else if(mode==='show'){if(s[prop][n]===0){s[prop][n]=saved[n]||normal;delete saved[n];}}
   else {s[prop][n]=Math.min(1000,Math.ceil(Math.max(axis==='c'?40:25,sizes.get(n)||0)));delete saved[n];}
  }
  transformAnchoredObjects(s,beforeDimensions);changed({rebuild:true});
 }
}
function visibleCol(c,direction=1){while(c>=0&&c<MAX_COLS&&sheet().columnWidths?.[c]===0)c+=direction;return Math.max(0,Math.min(MAX_COLS-1,c));}
function findDialog(){return findUI.open({readOnly:android&&androidSession.mode==='view'});}
async function importDesktopFile(file){
 if(!file)return;
 const loaded=await importFile(new Uint8Array(file.data),file.name,file.originToken);
 await window.desktop.confirmFile({token:file.locationToken,documentId:documentLocation.id(),failed:!loaded});
}
async function recoverBook(){
 if(android)return androidRecover();
 let choices='';
 if(window.desktop?.windowSlot){
  const entries=await tasks.run('window-recoveries');
  if(entries.length){
   const options=entries.map(item=>{
    const when=item.updatedAt?new Date(item.updatedAt).toLocaleString('ko-KR'):'';
    return '<option value="'+esc(item.key)+'">'+esc(item.name)+' · 창 '+(item.slot+1)+(item.previous?' · 이전':'')+' · '+esc(when)+'</option>';
   });
   choices='<label>복구할 문서<select id="restore-window" style="width:100%"><option value="">이 창의 이전 작업</option>'+options.join('')+'</select></label>';
  }
 }
 modal('이전 문서 복구',choices+'<p>현재 편집 중인 문서는 먼저 파일로 저장하세요.</p>',[{label:'복구',primary:true,action:el=>{
 const key=el.querySelector('#restore-window')?.value;
 el.remove();void runBusy('이전 문서를 복구하는 중…',async()=>{const result=await tasks.run('recover',{key});if(!result)return toast('복구할 이전 문서가 없습니다.');checkpoint();book=history.replace(result.book,result.description);if(result.documentId)documentLocation.carry(result.documentId);bindEvaluator();pendingImportToken=result.token;switchSheet(openingSheetId(book));toast('이전 문서를 복구했습니다. 파일로 저장하세요.');});}}]);}
async function openFile(kind='all'){
 if(android)return androidOpen();
 if(openingFile||commitEdit()===false)return;
 if(!window.desktop){$('#file-input').click();return;}
 openingFile=true;
 const waiting=document.createElement('div');waiting.className='workbook-busy file-dialog-wait';waiting.setAttribute('role','status');waiting.innerHTML='<span class="workbook-spinner"></span><span>파일 선택창에서 문서를 선택하거나 취소하세요.</span>';document.body.append(waiting);
 try{const file=await window.desktop.openFile(documentLocation.id(),dirty||history.canUndo||history.canRedo||continuingSession,kind);waiting.remove();await importDesktopFile(file);}
 catch(error){toast(error.message);}
 finally{openingFile=false;waiting.remove();}
}
async function importFile(data,name,originToken){if(android)return androidImport(data,name);if(commitEdit()===false)return;return runBusy('파일 데이터를 읽는 중…',async({signal,stage,lock})=>{let token;try{data=await abortable(data,signal);const result=await tasks.import(data,name,{signal,onProgress:stage,onReady:lock}),loaded=result.book;token=result.token;if(loaded.nativeSource&&originToken)loaded.nativeSource.originToken=originToken;loaded.name=loaded.name||name.replace(/\.[^.]+$/,'');$('.backdrop')?.remove();closeMenu();closeFilterMenu();checkpoint();book=history.replace(loaded,result.description);bindEvaluator();pendingImportToken=result.token;if(!switchSheet(openingSheetId(book)))throw Error('문서를 적용하지 못했습니다.');markFileSaved();updateTitle();toast('파일을 열었습니다.');return true;}catch(error){pendingImportToken=undefined;if(token)void tasks.discardImport(token);if(error.name==='AbortError')throw error;throw Error(`파일을 열 수 없습니다: ${error.message}`,{cause:error});}},{cancelable:true});}
async function save(format='xlsx',allowMacroLoss=false,allowFeatureLoss=false){
 if(android)return androidSave(format,allowFeatureLoss);
 if(commitEdit()===false)return;
 if(tasks.failed&&format!=='json'){
  return modal('작업 내용 보존','<p>계산 작업을 완료하지 못했습니다. 현재 편집 내용을 Sheet Studio 문서(.sheet.json)로 저장한 뒤 앱에서 다시 열 수 있습니다.</p>',
   [{label:'작업 문서 저장',primary:true,action:el=>{el.remove();void save('json');}}]);
 }
 if(book.nativeSource&&format==='xlsx'&&!allowMacroLoss)return vbaUI.save();
 if(book.nativeSource&&format!=='json'&&!allowMacroLoss)return confirmMacroExport(format);
 if(format==='xlsx'&&book.xlsxCompatibility?.risks.length&&!allowFeatureLoss)
  return confirmCompatibilityExport({book,modal,onProject:()=>save('json'),onCopy:()=>save('xlsx',allowMacroLoss,true)});
 const flat=format==='csv'||format==='tsv',copyOnly=allowFeatureLoss||allowMacroLoss;
 const revision=tasks.revision;
 return runBusy('파일을 저장하는 중…',async()=>{
  try{
   let out;
   try{out=await tasks.run('export',{format,options:{allowMacroLoss,allowFeatureLoss}});}
   catch(error){
    if(format!=='json')throw error;
    // The renderer still owns the journaled workbook after a worker failure.
    // Revalidate the serialized project before offering it as a rescue file.
    out={data:new TextEncoder().encode(serializeWorkbook(history.raw)),mime:'application/json',extension:'sheet.json'};
   }
   const base=book.name.replace(/\.(?:sheet\.json|xlsx|xlsm|csv|tsv|json)$/i,'').replace(/[<>:"/\\|?*]/g,'_').trim()||'통합 문서';
   const name=base+(copyOnly&&!flat?'-사본':'')+'.'+out.extension.replace(/^\./,'');
   let savedName=name;
   if(window.desktop){
    const path=await window.desktop.saveFile({name,data:out.data,documentId:documentLocation.id(),
     copyOnly:copyOnly&&!flat,protectedName:book.xlsxCompatibility?.sourceName||book.nativeSource?.filename});
    if(!path)return;
    savedName=path.split(/[\\/]/).pop();
   }else{
    const a=document.createElement('a'),url=URL.createObjectURL(new Blob([out.data],{type:out.mime}));
    a.href=url;a.download=name;a.click();setTimeout(()=>URL.revokeObjectURL(url),1000);
   }
   // A text export contains just the active sheet. An explicitly lossy copy
   // must also leave the original workbook's "not saved" state intact.
   if(!flat&&!copyOnly&&revision===tasks.revision){markFileSaved(!!window.desktop);updateTitle();}
   if(flat)toast(savedName+' 파일을 저장했습니다. 현재 시트의 값만 내보냈습니다. 서식과 수식은 통합 문서에 저장하세요.');
   else if(allowFeatureLoss)toast('기능을 제외한 XLSX 사본을 저장했습니다.');
   else if(allowMacroLoss)toast('매크로를 제외한 XLSX 사본을 저장했습니다.');
   else toast(savedName+' 파일을 저장했습니다.');
  }catch(error){toast('저장 실패: '+error.message.replace(/^Error invoking remote method '[^']+': (?:Error: )?/,''));}
 });
}
async function chart(type){if(sheet().kind==='chart')return toast('차트 전용 시트의 기존 차트에서 설정을 편집하세요.');if(commitEdit()===false||!permitOperation('objects'))return;const b=await chartSelectionRange();if(!b)return;const range=boundsLabel(b),candidate={type,range,seriesBy:chartSeriesBy({type,range},sheet(),book)},error=chartRangeError(candidate,sheet(),book);if(error)return toast(error);checkpoint();sheet().charts||=[];sheet().charts.push({id:crypto.randomUUID(),...candidate,...chartLayout(candidate,sheet(),book),title:'차트 제목',placement:'move-size',x:(Math.max(layout.cols[b.c2+1],layout.cols[Math.min(usedBounds().c+1,MAX_COLS)])+60)/(zoom/100),y:(layout.rows[b.r1]+35)/(zoom/100),width:500,height:300,legend:true,grouping:'clustered'});changed();}
function renderCharts(){
 const focused=document.activeElement?.closest('[data-chart-resize]');
 const focusedChart=focused?.closest('[data-chart]')?.dataset.chart;
 const review=$('#compatibility-status'),riskCount=book.xlsxCompatibility?.risks.length||0;review.hidden=!riskCount;review.textContent='파일 호환성 확인 '+riskCount;const previews=drawingPreviews(sheet()),scale=zoom/100,offsetX=sheet().kind==='chart'?0:HEADER_W,offsetY=sheet().kind==='chart'?0:HEADER_H;let note=$('#drawing-status');if(!note){note=document.createElement('span');note.id='drawing-status';$('#status').after(note);}note.hidden=!previews.other;note.textContent=previews.other?'이미지·도형 '+previews.other+'개 원본 보존':'';note.title='이 개체는 현재 화면 미리 보기를 지원하지 않습니다. XLSX에 원본을 유지합니다.';$('#charts').innerHTML=previews.images.map(image=>`<img class="xlsx-image" src="${image.src}" alt="${esc(image.name)}" title="${esc(image.name)} · Excel 원본 보존" style="clip-path:inset(${Math.max(0,layout.rows[freeze().rows]+verticalScroll.top()-image.y*scale)}px 0 0 ${Math.max(0,layout.cols[freeze().cols]+$('#grid').scrollLeft-image.x*scale)}px);left:${image.x*scale+offsetX}px;top:${image.y*scale+offsetY-verticalScroll.top()}px;width:${image.width*scale}px;height:${image.height*scale}px">`).join('')+(sheet().charts||[]).map(ch=>{
 const rect=chartRect(ch),f=freeze(),g=$('#grid'),clipX=Math.max(0,(layout.cols[f.cols]+g.scrollLeft-rect.x*scale)/scale),clipY=Math.max(0,(layout.rows[f.rows]+verticalScroll.top()-rect.y*scale)/scale),plot=renderChartSVG(ch,sheet(),book);
 const handles=Object.entries({nw:'왼쪽 위',n:'위',ne:'오른쪽 위',e:'오른쪽',se:'오른쪽 아래',s:'아래',sw:'왼쪽 아래',w:'왼쪽'}).map(([edge,label])=>'<button class="chart-resize chart-resize-'+edge+'" data-chart-resize="'+edge+'" aria-label="차트 '+label+' 크기 조절" title="끌어서 크기 조절 · 방향키 10px / Shift+방향키 1px"></button>').join('');
 return '<div class="chart-card" data-chart="'+esc(ch.id)+'" style="clip-path:inset('+clipY+'px 0 0 '+clipX+'px);left:'+(rect.x*scale+offsetX)+'px;top:'+(rect.y*scale+offsetY-verticalScroll.top())+'px;width:'+rect.width+'px;height:'+rect.height+'px;transform:scale('+zoom/100+');transform-origin:top left"><button class="chart-settings" data-edit-chart="'+esc(ch.id)+'" title="차트 설정" aria-label="차트 설정">설정</button><button class="chart-delete" data-remove-chart="'+esc(ch.id)+'" title="차트 삭제">×</button><h3 data-chart-title="'+esc(ch.id)+'">'+esc(ch.title||'차트')+'</h3>'+(ch.previewNote?'<span class="chart-note">'+esc(ch.previewNote)+'</span>':'')+'<svg viewBox="'+plot.viewBox+'" aria-label="'+esc(ch.title)+'">'+plot.svg+'</svg>'+handles+'</div>';
 }).join('');layoutChartLegends($('#charts'));layoutChartCategories($('#charts'));
 if(focusedChart)for(const handle of $('#charts').querySelectorAll('[data-chart-resize]')){
  if(handle.dataset.chartResize===focused.dataset.chartResize&&handle.closest('[data-chart]').dataset.chart===focusedChart){
   handle.focus({preventScroll:true});break;
  }
 }
}
async function chartSelectionRange(){const b=bounds();if(b.r1!==b.r2||b.c1!==b.c2)return b;return runBusy('차트 데이터 영역을 확인하는 중…',async()=>await tasks.run('infer-region',{sheetId:sheet().id,selection:b})||b);}
async function editChart(id){
 if(!id&&sheet().kind==='chart')return toast('차트 전용 시트의 기존 차트에서 설정을 편집하세요.');
 if(commitEdit()===false||!permitOperation('objects'))return;
 const owner=sheet(),documentId=documentLocation.id(),target=id?owner.charts.find(c=>c.id===id):null;let range=rangeLabel();
 if(!target){const b=await chartSelectionRange();if(!b)return;range=boundsLabel(b);}
 if(documentLocation.id()!==documentId)return;
 chartDialog({chart:target,range,sheet:owner,workbook:book,modal,preview:request=>tasks.run('chart-preview',{sheetId:owner.id,...request}),onApply:patch=>{
   const current=book.sheets.find(s=>s.id===owner.id),existing=target&&current?.charts.find(c=>c.id===target.id);
   if(documentLocation.id()!==documentId||!current||target&&!existing)throw Error('문서나 차트가 변경되었습니다. 설정 창을 다시 여세요.');
   checkpoint();if(existing)Object.assign(existing,patch);else current.charts.push({id:crypto.randomUUID(),x:($('#grid').scrollLeft+280)/(zoom/100),y:(verticalScroll.top()+35)/(zoom/100),width:600,height:360,...patch});changed();
 }});
}
function newBook(){if(android)return androidNew();if(window.desktop?.newWindow)return window.desktop.newWindow().catch(error=>toast(error.message));modal('새 통합 문서','<p>현재 문서는 파일로 저장할 수 있습니다. 새 문서를 만들면 작업 화면이 바뀝니다.</p>',[{label:'새로 만들기',primary:true,action:el=>{checkpoint();book=history.replace(createWorkbook());bindEvaluator();switchSheet(book.sheets[0].id);el.remove();}}]);}
function demo(confirmed=false){
 if(!android&&!confirmed&&dirty)return modal('예제 통합 문서 열기','<p>현재 문서에 파일로 저장하지 않은 변경 사항이 있습니다. 예제를 열면 현재 화면과 이 창의 자동 복구본이 바뀝니다.</p>',[
  {label:'저장',primary:true,action:el=>{el.remove();action('save');}},
  {label:'예제 열기',action:el=>{el.remove();demo(true);}}
 ]);
 checkpoint();book=history.replace(createWorkbook());bindEvaluator();book.name='월별 운영 현황';const s=book.sheets[0];s.name='매출 현황';s.columnWidths={0:145,1:120,2:120,3:120,4:110,5:160};const rows=[['2026 월별 운영 현황'],['월별 매출과 비용을 입력하면 이익과 이익률이 계산됩니다.'],[],['월','매출','비용','영업 이익','이익률','메모'],['1월',12800000,8200000,'=B5-C5','=D5/B5','신규 프로젝트'],['2월',15400000,9600000,'=B6-C6','=D6/B6',''],['3월',17200000,10300000,'=B7-C7','=D7/B7','분기 마감'],['4월',16900000,10100000,'=B8-C8','=D8/B8',''],['5월',19800000,11400000,'=B9-C9','=D9/B9','신제품 출시'],['6월',21400000,12600000,'=B10-C10','=D10/B10','상반기 마감'],[],['합계','=SUM(B5:B10)','=SUM(C5:C10)','=SUM(D5:D10)','=D12/B12',''],[],['평균 매출','=AVERAGE(B5:B10)'],['최고 매출','=MAX(B5:B10)'],[],['셀을 더블 클릭하거나 F2를 눌러 편집하세요.']];rows.forEach((row,r)=>row.forEach((raw,c)=>{s.cells[address(r,c)]={raw:String(raw),style:{}};}));s.merges=['A1:F1','A2:F2','A17:F17'];s.rowHeights={0:43,1:32,3:31,11:32};s.cells.A1.style={fontSize:20,bold:true,color:'#176f43'};s.cells.A2.style={color:'#707870',fontSize:10};s.cells.A17.style={color:'#808880',fontSize:10};for(let c=0;c<6;c++){s.cells[address(3,c)].style={background:'#107c41',color:'#fff',bold:true};s.cells[address(11,c)].style={background:'#e2efda',bold:true,format:c===4?'percent':c>0&&c<4?'number':'general'};}for(let r=4;r<=9;r++)for(let c=0;c<6;c++)s.cells[address(r,c)].style={background:r%2?'#f1f7f3':'#fff',format:c===4?'percent':c>0&&c<4?'number':'general',color:c===3?'#107c41':'#222',bold:c===3};s.cells.B14.style={format:'number'};s.cells.B15.style={format:'number'};switchSheet(s.id);select(11,3);toast('예제 문서를 열었습니다. 원래 문서는 실행 취소로 복원할 수 있습니다.');}
function doUndo(reverse=false){if(commitEdit()===false)return;if(!history.undo(reverse))return;book=history.book;bindEvaluator();changed({rebuild:'metadata'});}
const recentFunctions=[];
function rememberFunction(name){
 const index=recentFunctions.indexOf(name);
 if(index!==-1)recentFunctions.splice(index,1);
 recentFunctions.unshift(name);recentFunctions.splice(10);
}
function editPrintSettings(panel='page',field){
 try{
  const dialog=openPrintSettingsUI({book,sheet:sheet(),selection:rangeLabel(),modal,onApply:applyPrint});
  if(panel!=='page')dialog.querySelector('[data-print-tab="'+panel+'"]').click();
  if(field)dialog.querySelector('#ps-'+field)?.focus();
 }catch(error){toast(error.message);}
}
function applyPrint(plan){
 checkpoint();sheet().xlsxFeatures=plan.features;book.chartNames=plan.chartNames;
 return changed();
}
function changePrint(patch){
 try{return applyPrint(modifyPrint(book,sheet(),patch));}
 catch(error){toast(error.message);syncToolbar();}
}
function applyTabUpdates(updates){
 if(pivotLocked())return false;
 const plan=prepareHeaders(updates);
 if(!plan||!plan.updates.length||!permitUpdates(plan.updates))return false;
 preserveProtectedFormatting(plan.updates);checkpoint();applyTableHeaderEdits(book,sheet(),plan);
 for(const {key,cell} of plan.updates)sheet().cells[key]=cell;
 return changed();
}
function setHeadings(visible){
 HEADER_H=visible?25:0;HEADER_W=visible?40:0;
 $('#headings').hidden=!visible;makeLayout();syncToolbar();render();
}
function toggleViewDefaults(){
 $('#app .formula-bar').hidden=false;showGrid=true;$('#grid-shell').classList.remove('no-grid');
 setHeadings(true);showFormulas=false;setZoom(100);syncToolbar();render();
}
function ribbonCommand(name){
 const s=sheet(),key=address(selection.r,selection.c),cell=s.cells[key];
 const common={modal,esc,toast},pick=(title,items,fn)=>choose(title,items,fn,common);
 if(name.startsWith('chart-')&&Object.hasOwn(chartTypes,name.slice(6)))return chart(name.slice(6));
 if(name.startsWith('category:'))return functionLibrary(name.slice(9));
 if(name.startsWith('paper:'))return changePrint({paperId:+name.slice(6)});
 if(name.startsWith('fx:')){
  const fn=FUNCTION_CATALOG.find(f=>f.name===name.slice(3));
  if(fn){rememberFunction(fn.name);insertExpression(fn.name+(fn.max===0?'()':'('));}
  return;
 }
 if(['prev-note','next-note','all-notes','read-note','remove-note'].includes(name)){
  return noteCommand(name,{...common,sheet:s,key,select,focusGrid,permitOperation,checkpoint,changed});
 }
 switch(name){
  case 'picture':{
   if(book.nativeSource||s.kind==='chart')return toast('XLSX 워크시트에서 그림을 삽입하세요.');
   if(!permitOperation('objects'))return;
   return insertPicture({modal,selection,sheet:s,apply:group=>{
    if(sheet()!==s||!permitOperation('objects'))return false;
    checkpoint();s.xlsxDrawings=[...(s.xlsxDrawings||[]),group];return changed();
   }});
  }
  case 'break-insert':case 'break-remove':case 'break-reset':
   try{applyPrint(changeBreaks(book,s,selection,name.slice(6)));
    toast(name==='break-insert'?'페이지 나누기를 삽입하고 백분율 배율을 적용했습니다.':'페이지 나누기를 변경했습니다.');
   }catch(error){toast(error.message);}return;
  case 'symbols':return symbolPicker({modal,raw:formulaDisplay(selection.r,selection.c).raw,startEdit});
  case 'cell-link':
   if(!permitOperation('objects')||!permitOperation('formatCells'))return;
   if(book.nativeSource)return toast('XLSM의 링크는 Excel에서 편집하세요.');
   return linkDialog({...common,key,cell,apply:next=>applyTabUpdates([{key,cell:next}])});
  case 'print-margins':return editPrintSettings('margins','margin-top');
  case 'print-headers':return editPrintSettings('headers','header-center');
  case 'print-titles':return editPrintSettings('range','repeat-rows');
  case 'print-range':return editPrintSettings('range','areas');
  case 'set-area':if(changePrint({areas:boundsLabel(bounds())}))toast('인쇄 영역 설정 · '+rangeLabel());return;
  case 'clear-area':return changePrint({areas:''});
  case 'print-grid':return changePrint({gridLines:'toggle'});
  case 'chart-pane':case 'bring-front':case 'send-back':{
   const charts=s.charts||[];
   if(!charts.length)return toast('이 시트에 배치할 차트가 없습니다.');
   const title=name==='chart-pane'?'차트 선택':name==='bring-front'?'맨 앞으로 가져오기':'맨 뒤로 보내기';
   return pick(title,charts.map((c,i)=>[i+1,c.title||chartTypes[c.type]]),i=>{
    if(name==='chart-pane')return editChart(charts[i].id);
    if(!permitOperation('objects'))return;
    checkpoint();const item=charts.splice(i,1)[0];if(name==='bring-front')charts.push(item);else charts.unshift(item);changed();
   });
  }
  case 'define-name':return openNamesUI({getBook:()=>book,getSheet:sheet,range:rangeLabel(),modal,checkpoint,changed,navigate:navigateName,toast,create:true});
  case 'use-name':{
   const names=(book.chartNames||[]).filter(n=>!n.hidden&&!n.name.startsWith('_xlnm.')&&(!n.sheetId||n.sheetId===s.id));
   if(!names.length)return toast('먼저 이름을 정의하세요.');
   return pick('수식에 사용',names.map(n=>[n.name,n.formula]),i=>{
    const value=names[i].name;
    insertExpression(value);
   });
  }
  case 'precedents':return traceReferences({...common,raw:formulaDisplay(selection.r,selection.c).raw,book,sheet:s,switchSheet,select,focusGrid});
  case 'evaluate-formula':{
   const raw=formulaDisplay(selection.r,selection.c).raw;
   if(!raw.startsWith('='))return toast('수식이 표시되는 셀을 선택하세요.');
   return runBusy('수식을 계산하는 중…',async()=>{
    const result=await tasks.run('calculate',{refs:[[s.id,key]]});
    modal('수식 계산 · '+key,'<p class="formula-source">'+esc(raw)+'</p><strong>계산 결과</strong><p>'+esc(result.values[0][2])+'</p>');
   });
  }
  case 'open-text':return openFile('text');
  case 'split-column':return splitColumn({...common,sheet:s,range:bounds(),editableCell,apply:applyTabUpdates});
  case 'protection-info':return protectionInfo({book,sheet:s,key,modal,esc});
  case 'normal-view':return toggleViewDefaults();
  case 'toggle-formula-bar':{
   const bar=$('.formula-bar');bar.hidden=!bar.hidden;syncToolbar();render();return;
  }
  case 'toggle-headings':return setHeadings(!HEADER_H);
  case 'zoom-dialog':return promptText('확대/축소','배율 (50~180%)',String(zoom),v=>{
   const n=Number(v);if(!Number.isFinite(n)||n<50||n>180){toast('50~180 사이의 숫자를 입력하세요.');return false;}setZoom(n);
  });
  case 'zoom-selection':{
   const grid=$('#grid'),b=bounds(),width=layout.cols[b.c2+1]-layout.cols[b.c1],height=layout.rows[b.r2+1]-layout.rows[b.r1];
   if(!width||!height||s.kind==='chart')return;
   setZoom(Math.floor(zoom*Math.min((grid.clientWidth-HEADER_W-4)/width,(grid.clientHeight-HEADER_H-4)/height)));
   ensureVisible(b.r2,b.c2);ensureVisible(b.r1,b.c1);render();return;
  }
  case 'sheet-menu':{
   const sheets=visibleSheets();return pick('시트 전환',sheets.map((s,i)=>[i+1,s.name]),i=>switchSheet(sheets[i].id));
  }
  case 'macro-help':return modal('기존 매크로 실행','<p>Windows용 Excel이 설치된 PC에서 XLSM 파일을 열고 개발 도구 → 매크로를 선택하세요.</p><p>Excel에 연결해 실행 결과를 가져온 뒤 XLSM으로 저장하면 VBA 프로젝트가 유지됩니다. 신뢰하는 파일의 매크로만 실행하세요.</p>');
  case 'ribbon-help':return modal('리본 메뉴 사용법','<div class="about-list">삽입 · 셀 범위를 선택한 뒤 차트 아이콘을 누르세요.<br>페이지 레이아웃 · 인쇄 영역, 용지와 배율을 설정합니다.<br>수식 · 범주를 눌러 함수를 검색하고 삽입합니다.<br>데이터 · 표를 정렬하거나 구분 기호로 열을 나눕니다.<br>검토 · 셀 메모와 시트 보호 상태를 확인합니다.<br>보기 · 눈금선, 머리글과 수식 입력줄을 표시하거나 숨깁니다.<br><br>Alt+Q &nbsp; 명령 검색<br>Ctrl+F1 &nbsp; 리본 접기 및 펼치기</div>');
 }
}
function action(name,event){if(android&&name==='viewer-toggle')return androidUI?.setMode(androidUI?.isViewer()?'edit':'view');if(android){if(name==='autosum'&&!document.body.classList.contains('android-desktop-input'))return androidAggregate('SUM');if(name==='func-average'&&!document.body.classList.contains('android-desktop-input'))return androidAggregate('AVERAGE');if(['save','save-xlsx','save-json','save-csv'].includes(name))return androidSave(name==='save-json'?'json':name==='save-csv'?'csv':'xlsx');if(!androidCommandAllowed(name,androidSession.mode)){toast('이 기능은 편집 모드 또는 데스크톱 앱에서 사용할 수 있습니다.');return;}if(name==='new')return androidNew();if(name==='recover')return androidRecover();if(name==='open')return androidOpen();}if(busy||openingFile)return;if(book.xlsxPivotArchive&&['rename-sheet','duplicate-sheet','delete-sheet'].includes(name))return toast('원본 피벗의 시트 연결을 보존하기 위해 시트 구성은 Excel에서 변경하세요.');if(!android&&titlePending&&!commitTitle())return;if(arrayConstraintsPending&&name!=='cancel-edit'&&!(tasks.failed&&['save','save-json','save-xlsx'].includes(name)))return afterArrayConstraints(()=>action(name,event));if(sheet().kind==='chart'&&((book.nativeSource&&['rename-sheet','duplicate-sheet','delete-sheet'].includes(name))||['note','pivot','format-painter','freeze-menu','freeze-selection','freeze-first-row','freeze-first-col','freeze-none'].includes(name)))return toast('차트 전용 시트에서는 이 작업을 사용할 수 없습니다.');closeFilterMenu();closeMenu();
 const expression=['function','use-name','other-menu'].includes(name)||name.startsWith('category:')||
  !android&&(name==='autosum'||name==='recent-menu'||name.startsWith('fx:')||name.startsWith('func-'));
 if(!android&&expression&&editing){
  const original=book.sheets.find(s=>s.id===editSession.sheetId)?.cells[address(editSession.r,editSession.c)]?.raw||'';
  const input=$('#editor').value;
  if(editSession.composing){editInput?.focus();return;}
  if(input&&input!==original&&(editSession.textFormat||!input.startsWith('='))){
   if(commitEdit()!==false)toast('입력한 값을 확정했습니다. 함수를 넣을 셀을 선택하세요.');
   return;
  }
 }
 if(!['cancel-edit','commit-edit'].includes(name)&&!expression&&commitEdit()===false)return;
 if(['conditional','clear-format','merge'].includes(name)&&!permitOperation('formatCells'))return;if(name==='note'&&!permitOperation('objects'))return;if(['hide-row','unhide-row','autofit-row'].includes(name)&&!permitOperation('formatRows'))return;if(['hide-col','unhide-col','autofit-col'].includes(name)&&!permitOperation('formatColumns'))return;if(name==='validation-list'){if(android&&$('#validation-list-button').hidden)return toast('이 셀에는 입력 목록이 없습니다.');return openValidationList();}if(name.startsWith('validation-value:'))return chooseValidation(+name.split(':')[1]);if(!android){
 const rect=event?.target?.closest?.('#ribbon button,.quick button')?.getBoundingClientRect();
 const x=rect?.left??event?.clientX??360,y=rect?.bottom??event?.clientY??150;
 if(Object.hasOwn(tabMenus,name))return showMenu(x,y,tabMenus[name]);
 if(name==='recent-menu')return showMenu(x,y,[...recentFunctions.map(n=>['fx:'+n,n,'functionFx']),['function','함수 삽입…','functionFx']]);
 if(Object.hasOwn(menus,name))return showMenu(x,y,menus[name]);
 if(rect&&name.endsWith('-menu'))event={clientX:x,clientY:y};
 if(name==='commands')return commandSearch({ribbonHTML,modal,esc,action,icon});
 if(name==='collapse')return toggleRibbon();
 if(name.startsWith('dialog-'))return openCellFormat(name.slice(7));
 if(name.startsWith('vertical-'))return applyStyle({verticalAlign:name.slice(9)});
 if(name==='grow'||name==='shrink')return applyStyle({fontSize:stepSize(Number(effectiveCellStyle(selection.r,selection.c).fontSize)||11,name==='grow')});
}
switch(name){
 case 'updates-check':case 'updates-manual':case 'updates-status':return updateUI.open(name.slice(8));
 case 'pivot':return pivotUI.open();case 'pivot-refresh':return pivotUI.refresh();case 'pivot-refresh-all':return pivotUI.refresh(true);case 'pivot-source':return pivotUI.source();case 'pivot-convert':return pivotUI.convert();
 case 'vba':return vbaUI.open();case 'save-xlsm':return vbaUI.save();case 'save-xlsx':return book.nativeSource?confirmMacroExport('xlsx'):save();case 'save':return book.nativeSource?vbaUI.save():save('xlsx');case 'save-csv':return save('csv');case 'save-json':return save('json');case 'drafts':return drafts&&showDrafts({journal:drafts,modal,restore:restoreEntry,esc,refresh:refreshRecoveryButtons});case 'recover':return recoverBook();case 'open':return openFile();case 'new':return newBook();case 'undo':return doUndo();case 'redo':return doUndo(true);case 'copy':return copy();case 'cut':return copy(true);case 'paste':return paste();case 'paste-special':return pasteSpecial();case 'fill-right':return fillDown(true);case 'freeze-menu':return showMenu(event?.clientX||700,event?.clientY||150,[[sheet().freeze?.rows||sheet().freeze?.cols?'freeze-none':'freeze-selection',sheet().freeze?.rows||sheet().freeze?.cols?'틀 고정 취소':'틀 고정','freeze'],['freeze-first-row','첫 행 고정','freeze'],['freeze-first-col','첫 열 고정','freeze']]);case 'freeze-selection':case 'freeze-first-row':case 'freeze-first-col':case 'freeze-none':return setFreeze(name.slice(7));case 'cell-format':return openCellFormat();case 'cell-format-menu':return showMenu(event?.clientX||700,event?.clientY||150,[['cell-format','셀 서식…','grid'], '-',['autofit-col','열 너비 자동 맞춤','grid'],['autofit-row','행 높이 자동 맞춤','grid'],['hide-row','행 숨기기','grid'],['unhide-row','행 숨기기 취소','grid'],['hide-col','열 숨기기','grid'],['unhide-col','열 숨기기 취소','grid']]);case 'hide-row':case 'hide-col':case 'unhide-row':case 'unhide-col':case 'autofit-row':case 'autofit-col':return sizeCells(name.endsWith('row')?'r':'c',name.startsWith('unhide')?'show':name.startsWith('hide')?'hide':'fit');case 'text-color':return openColorPalette('color');case 'fill-color':return openColorPalette('background');case 'bold':case 'italic':case 'underline':return toggleStyle(name);case 'wrap':return toggleStyle('wrap');case 'borders':return openCellFormat('border');case 'merge':return merge();case 'align-left':case 'align-center':case 'align-right':return applyStyle({align:name.split('-')[1]});case 'currency':case 'percent':case 'number':return applyStyle({format:name});case 'decimals':return applyStyle({format:'number',numberFormat:'0.00',decimals:2});
 case 'style-good':return applyStyle({background:'#c6efce',color:'#006100'});case 'style-note':return applyStyle({background:'#ffeb9c',color:'#9c6500'});case 'style-bad':return applyStyle({background:'#ffc7ce',color:'#9c0006'});case 'table-style':return tableStyle();case 'table-calc':return tableCalculate();case 'conditional':return conditional();case 'validation':return validation();case 'clear':setRaw('');return;case 'clear-format':return resetSelectionFormat();
 case 'format-painter':return capturePaintFormat();
 case 'insert-row':return structural('r',1);case 'insert-col':return structural('c',1);case 'delete-row':return structural('r',-1);case 'delete-col':return structural('c',-1);case 'delete-menu':return showMenu(event?.clientX||700,event?.clientY||150,[['delete-row','행 삭제','trash'],['delete-col','열 삭제','trash'],['clear','내용 지우기','close'],['clear-format','직접 서식 초기화','close']]);
 case 'sort-menu':return showMenu(event?.clientX||900,event?.clientY||150,[['sort-asc','오름차순','sort'],['sort-desc','내림차순','sort'],['filter','필터','filter'],['clear-filter','지우기','close'],['reapply-filter','다시 적용','redo']]);case 'sort-asc':return sortData(false);case 'sort-desc':return sortData(true);
 case 'filter':return toggleFilter();case 'clear-filter':return clearFilters();case 'reapply-filter':{const {table,filter}=selectedFilterContext();if(filter)return applyFilterRule(undefined,undefined,table?.id);return;}
 case 'remove-duplicates':return removeDuplicates();
 case 'name-manager':return openNamesUI({getBook:()=>book,getSheet:sheet,range:rangeLabel(),modal,checkpoint,changed,navigate:navigateName,toast});case 'find':return findDialog();case 'function':return functionLibrary();case 'func-average':if(android)return startAutoSum('AVERAGE');return insertExpression('AVERAGE(');case 'func-if':return insertExpression('IF(');case 'func-count':return insertExpression('COUNT(');
 case 'autosum':return startAutoSum();
 case 'show-formulas':showFormulas=!showFormulas;syncToolbar();render();return;case 'recalculate':return recalculate();case 'add-sheet':return addSheet();case 'sheet-prev':case 'sheet-next':{const visible=visibleSheets(),i=visible.indexOf(sheet());switchSheet(visible[Math.max(0,Math.min(visible.length-1,i+(name==='sheet-next'?1:-1)))].id);return;}
 case 'hide-sheet':return hideSheet();case 'unhide-sheet':return unhideSheet();case 'rename-sheet':return promptText('시트 이름 바꾸기','이름',sheet().name,val=>{if(!val.trim()||val.length>31||/[\[\]:*?/\\]/.test(val)||book.sheets.some(s=>s.id!==sheet().id&&s.name.toLowerCase()===val.toLowerCase())){toast('중복되지 않는 1~31자의 유효한 이름을 입력하세요.');return false;}checkpoint();const old=sheet().name;sheet().name=val;rewriteWorkbookSheetReferences(book,old,val);changed();});
 case 'duplicate-sheet':{checkpoint();const oldId=sheet().id,s=cloneData(sheet());s.id=crypto.randomUUID();for(const ch of s.charts){ch.id=crypto.randomUUID();delete ch.nativeName;for(const series of ch.series||[])for(const key of ['nameRef','catRef','valRef','xRef','sizeRef'])if(series[key]?.sheetId===oldId)series[key].sheetId=s.id;for(const ref of ch.source?.formulas||[])if(ref.sheetId===oldId)ref.sheetId=s.id;}let n=2;const base=s.name.slice(0,25);while(book.sheets.some(x=>x.name.toLowerCase()===`${base} (${n})`.toLowerCase()))n++;s.name=`${base} (${n})`;for(const cell of Object.values(s.cells))if(cell.raw?.startsWith('='))cell.raw=rewriteSheetReferences(cell.raw,sheet().name,s.name);for(const rule of s.conditionalRules||[])rule.formulae=rule.formulae.map(f=>rewriteSheetReferences(f,sheet().name,s.name));book.sheets.push(s);switchSheet(s.id);return;}
 case 'delete-sheet':if(visibleSheets().length===1)return toast('통합 문서에는 표시되는 시트가 하나 이상 있어야 합니다.');return modal('시트 삭제',`<p>“${esc(sheet().name)}” 시트를 삭제할까요? 실행 취소로 복구할 수 있습니다.</p>`,[{label:'삭제',danger:true,action:el=>{checkpoint();rewriteWorkbookSheetReferences(book,sheet().name,null);book.sheets=book.sheets.filter(s=>s.id!==sheet().id);switchSheet(visibleSheets()[0].id);el.remove();}}]);
 case 'rename-book':return promptText('통합 문서 이름','이름',book.name,val=>{if(!val.trim()||val.trim().length>255){toast('문서 이름은 1~255자로 입력하세요.');return false;}checkpoint();book.name=val.trim();return changed();});case 'theme':document.body.classList.toggle('light');localStorage.setItem('sheet-studio.theme',document.body.classList.contains('light')?'light':'dark');return;case 'toggle-grid':showGrid=!showGrid;syncToolbar();$('#grid-shell').classList.toggle('no-grid',!showGrid);render();return;case 'collapse':if(android&&androidUI)return androidUI.toggleRibbon();$('#ribbon').classList.toggle('collapsed');render();return;case 'zoom-in':return setZoom(zoom+10);case 'zoom-out':return setZoom(zoom-10);case 'zoom-reset':return setZoom(100);
 case 'chart-insert':return editChart();case 'chart-bar':return chart('bar');case 'chart-line':return chart('line');case 'note':return editNote();case 'commit-edit':return commitEdit();case 'cancel-edit':return cancelEdit();case 'fill-down':return fillDown();case 'demo':return demo();case 'select-all':{const u=usedBounds();selection={r:0,c:0,r2:Math.max(30,u.r),c2:Math.max(10,u.c)};render();return;}
 case 'portrait':case 'landscape':if(book.nativeSource)return toast('XLSM 파일의 인쇄 방향 저장은 Excel에서 변경하세요. 인쇄창에서는 이번 출력의 방향을 선택할 수 있습니다.');checkpoint();setPrintOrientation(sheet(),name);changed();toast('인쇄 방향: '+(name==='portrait'?'세로':'가로'));return;case 'page-setup':return editPrintSettings();case 'print':return printSheet();
 case 'compatibility':return openCompatibilityUI({book,modal});case 'about':return modal('Sheet Studio <span class="pill">'+esc(appVersion)+'</span>','<p>Excel의 한국어 화면과 작업 방식을 참고한 독립적인 로컬 스프레드시트입니다.</p><div class="about-list">셀·범위 편집 / '+FUNCTION_CATALOG.length+'개 함수 / 함수 검색·자동 완성 / 서식<br>여러 시트 / 차트 / 피벗테이블 / XLSX·XLSM·CSV·JSON 파일<br>기존 XLSM의 VBA는 설치된 Windows Excel로 실행합니다.<br>일부 계산에 Formula.js 4.6.1 (MIT)을 사용합니다.<br><br>독립 VBA 엔진, Power Query, 공동 편집 및 Excel의 모든 함수는 지원하지 않습니다. XLSX에서 지원하지 않는 개체는 보존되지 않을 수 있습니다. 10종 차트와 누적형을 지원하며 XLSX 차트로 저장합니다. 고급 원본 차트는 미리 보기가 제한될 수 있습니다.</div>');
 case 'shortcuts':return modal('키보드 단축키','<div class="about-list">Alt+Q — 명령 검색<br>Ctrl+F1 — 리본 접기 및 펼치기<br>Ctrl+S — XLSX 저장<br>Ctrl+O — 파일 열기<br>Ctrl+Z / Ctrl+Y — 실행 취소 / 다시 실행<br>Ctrl+C / Ctrl+X / Ctrl+V — 복사 / 잘라내기 / 붙여넣기<br>Ctrl+B / I / U — 굵게 / 기울임꼴 / 밑줄<br>Ctrl+F — 찾기 및 바꾸기<br>Ctrl+마우스 휠 / 터치패드 핀치 — 시트 확대·축소<br>Ctrl+D / Ctrl+R — 아래 / 오른쪽으로 채우기<br>Ctrl+Enter (Mac Command+Enter) — 선택 범위 입력<br>Ctrl+Alt+V / Ctrl+Shift+V — 선택하여 붙여넣기<br>Esc — 복사 테두리 취소<br>F2 / 더블 클릭 — 셀 편집<br>Alt+= (Mac: Command+Shift+T) — 자동 합계<br>F4 (Mac: Command+T) — 상대·절대 참조 전환<br>수식 입력 중 셀 클릭·드래그 — 참조 지정<br>편집 중 F2 — 문자 이동 / 범위 지정 전환<br>함수 후보 표시 중 ↑↓ / Tab — 함수 선택 / 완성<br>함수 후보 표시 중 Esc — 후보 닫기 (다시 누르면 편집 취소)<br>Shift+방향키 — 범위 선택<br>Enter / Tab — 아래 / 오른쪽 이동<br>Delete — 선택 범위 내용 지우기<br>이름 상자 — 주소 또는 범위로 이동 (예: B5:D10)</div>');
 default:if(!android)return ribbonCommand(name);
 }}
function captureZoomAnchor(point){
 const g=$('#grid'),rect=g.getBoundingClientRect(),f=freeze(),chartOnly=sheet().kind==='chart',scale=zoom/100;
 const axis=(scroll,p,fixed)=>({scroll:scroll/scale,content:(scroll+p)/scale,fixed:p<Math.max(0,fixed)});
 return {...point,axes:{x:axis(g.scrollLeft,point.clientX-rect.left-(chartOnly?0:HEADER_W),chartOnly?0:layout.cols[f.cols]),y:axis(verticalScroll.top(),point.clientY-rect.top-(chartOnly?0:HEADER_H),chartOnly?0:layout.rows[f.rows])}};
}
function setZoom(n,anchor){
 if(!Number.isFinite(n))return;if(!anchor)zoomInputs?.cancel();if(!layout)makeLayout();
 const next=Math.max(50,Math.min(180,Math.round(n)));if(next===zoom){if(!anchor){ensureVisible(selection.r,selection.c);render();}return;}
 const g=$('#grid'),rect=g.getBoundingClientRect(),f=freeze(),chartOnly=sheet().kind==='chart',header=chartOnly?0:HEADER_H,ratio=next/zoom;
 zoom=next;$('#zoom').value=zoom;$('#zoom-label').textContent=zoom+'%';rescaleLayout(layout,ratio);
 if(chartOnly){$('#surface').style.width=Math.max(g.clientWidth,...(sheet().charts||[]).map(ch=>(ch.x+ch.width+20)*zoom/100))+'px';verticalScroll.extent(Math.max(g.clientHeight,...(sheet().charts||[]).map(ch=>(ch.y+ch.height+20)*zoom/100)));}
 else{$('#surface').style.width=(layout.cols[MAX_COLS]+HEADER_W)+'px';verticalScroll.extent(layout.rows[MAX_ROWS]+HEADER_H);}
 if(anchor){
  const y=anchor.clientY-rect.top-header;
  verticalScroll.setTop(zoomedScroll(anchor.axes.y,y,chartOnly?0:layout.rows[f.rows],zoom/100));
  if(!chartOnly){HEADER_W=HEADER_H&&rowHeadingWidth(searchOffset(layout.rows,verticalScroll.top()+g.clientHeight-HEADER_H));$('#surface').style.width=(layout.cols[MAX_COLS]+HEADER_W)+'px';}
  g.scrollLeft=zoomedScroll(anchor.axes.x,anchor.clientX-rect.left-(chartOnly?0:HEADER_W),chartOnly?0:layout.cols[f.cols],zoom/100);
 }else ensureVisible(selection.r,selection.c);
 render();
}
let androidPrintActive=false;
function printSheet(){
 if(android&&androidPrintActive)return toast('Android 인쇄 창을 마친 뒤 다시 시도하세요.');
 if(android&&commitEdit()===false)return;
 const chartOnly=sheet().kind==='chart',selected=bounds(),sheetId=sheet().id;
 const initialOrientation=printOrientation(sheet());
 let savedGridLines=false;try{savedGridLines=readPrintSettings(book,sheet(),{ignorePrintArea:true,ignorePrintTitles:true}).gridLines;}catch{}
 const el=modal('인쇄','<label>인쇄 대상<select id="print-scope"><option value="sheet" '+(chartOnly?'disabled':'selected')+'>현재 시트</option><option value="selection" '+(chartOnly?'disabled':'')+'>선택 영역 · '+esc(rangeLabel())+'</option><option value="charts" '+(chartOnly?'selected':'')+'>차트만</option></select></label><label>용지 방향<select id="print-orientation"><option value="portrait" '+(initialOrientation==='portrait'?'selected':'')+'>세로</option><option value="landscape" '+(initialOrientation==='landscape'?'selected':'')+'>가로</option></select></label><label class="worksheet-check"><input type="checkbox" id="print-grid-lines" '+(savedGridLines?'checked':'')+'>셀 눈금선</label><label class="worksheet-check"><input type="checkbox" id="print-use-area" checked>저장된 인쇄 영역 사용 (현재 시트 출력)</label><label>차트·이미지 배치<select id="print-object-layout"><option value="sheet">시트에 놓인 위치 그대로</option><option value="pages">셀 뒤에 개체별 페이지</option></select></label><label class="worksheet-check"><input type="checkbox" id="print-charts" checked>시트의 차트 포함</label><label class="worksheet-check"><input type="checkbox" id="print-images" checked>미리 보기 가능한 이미지 포함</label><p class="format-help">저장된 인쇄 영역·반복 제목·용지·여백·배율·페이지 나눔과 필터·수동 숨김을 적용합니다. 선택 영역 출력은 인쇄 영역과 반복 제목을 무시합니다. 시트 위치 출력은 인쇄 영역과 페이지 경계에서 개체를 나눠 표시합니다. 차트만 출력하거나 개체별 페이지를 선택하면 각 개체를 별도 페이지에 인쇄합니다. 머리글·바닥글은 페이지 설정에서 편집할 수 있습니다. 셀은 한 번에 20,000개까지 인쇄할 수 있습니다.</p>',[{label:'인쇄',primary:true,action:async dialog=>{
  if(android&&androidPrintActive)return;
  const printButton=dialog.querySelector('.primary');if(android){androidPrintActive=true;printButton.disabled=true;}
  try{
  const options={android,scope:dialog.querySelector('#print-scope').value,selection:selected,orientation:dialog.querySelector('#print-orientation').value,gridLines:dialog.querySelector('#print-grid-lines').checked,ignorePrintArea:!dialog.querySelector('#print-use-area').checked,includeCharts:dialog.querySelector('#print-charts').checked,includeImages:dialog.querySelector('#print-images').checked,objectLayout:dialog.querySelector('#print-object-layout').value};
  const result=await runBusy('인쇄 문서를 준비하는 중…',()=>tasks.run('print',{sheetId,options}));if(!result)return;dialog.remove();
  const frame=document.createElement('iframe');frame.className='sheet-print-frame';frame.title='인쇄 문서';frame.style.cssText='position:fixed;left:-20000px;top:0;width:'+(options.orientation==='landscape'?1123:794)+'px;height:1000px;border:0';document.body.append(frame);
  try{
   frame.contentDocument.open();frame.contentDocument.write(result.html);frame.contentDocument.close();await frame.contentDocument.fonts.ready;await Promise.allSettled([...frame.contentDocument.images].map(img=>img.decode()));await new Promise(resolve=>requestAnimationFrame(()=>requestAnimationFrame(resolve)));
   layoutChartLegends(frame.contentDocument);layoutChartCategories(frame.contentDocument);if([...frame.contentDocument.querySelectorAll('.print-header-cell')].some(cell=>cell.textContent&&(cell.scrollWidth>cell.clientWidth+1||cell.scrollHeight>cell.clientHeight+1)))throw Error('머리글·바닥글이 지정한 공간보다 큽니다. 페이지 설정에서 텍스트를 줄이거나 위·아래 여백을 늘리세요.');if(result.notes?.length)toast(result.notes.join(' '),true);
   if(android){
    const host=androidHost();if(!host?.printDocument)throw Error('이 설치본은 Android 인쇄 연결을 지원하지 않습니다. 최신 설치본으로 업데이트하세요.');
    if([...frame.contentDocument.images].some(img=>!img.complete||!img.naturalWidth))throw Error('인쇄할 이미지를 읽지 못했습니다. 이미지 포함을 끄고 다시 시도하세요.');
    const payload=androidPrintPayload(frame.contentDocument,result);
    try{await host.printDocument(payload);}finally{frame.remove();focusGrid();}
    return;
   }
   frame.contentWindow.addEventListener('afterprint',()=>{frame.remove();focusGrid();},{once:true});frame.contentWindow.focus();frame.contentWindow.print();setTimeout(()=>frame.remove(),60000);
  }catch(error){frame.remove();toast('인쇄 준비 실패: '+error.message);}
  }finally{if(android){androidPrintActive=false;if(printButton.isConnected)printButton.disabled=false;}}
 }}]);el.querySelector('[data-close]').textContent='취소';
 if(android){const help=document.createElement('p');help.className='format-help';help.textContent='Android 인쇄 창에서 프린터 또는 PDF로 저장을 선택하세요.';el.querySelector('.modal-body').prepend(help);}
 const updateScope=()=>{const scope=el.querySelector('#print-scope').value;for(const id of ['print-object-layout','print-grid-lines','print-images','print-charts'])el.querySelector('#'+id).disabled=scope==='charts';el.querySelector('#print-use-area').disabled=scope!=='sheet';};el.querySelector('#print-scope').addEventListener('change',updateScope);updateScope();
}

document.addEventListener('click',e=>{const arrow=e.target.closest('[data-filter-column]');if(arrow){openColumnFilter(+arrow.dataset.filterColumn,arrow.getBoundingClientRect(),arrow.dataset.filterTable||null);return;}const button=e.target.closest('[data-action]');if(button){action(button.dataset.action,e);return;}if(!e.target.closest('.menu'))closeMenu();const t=e.target.closest('[data-tab]');if(t){if(arrayConstraintsPending&&!(tasks.failed&&t.dataset.tab==='파일')){afterArrayConstraints(()=>{if(t.isConnected)t.click();});return;}if(commitEdit()===false)return;if(t.dataset.tab==='파일'){
 if(busy||openingFile||$('.backdrop'))return;
 if(!android)return fileScreen({book,esc,icon,focusGrid});
 showMenu(t.getBoundingClientRect().left,t.getBoundingClientRect().bottom,[['new','새 통합 문서','file','Ctrl+N'],['open','열기','open','Ctrl+O'],['recover','이전 문서 복구','undo'],['save',book.nativeSource?'XLSM 저장 (VBA 유지)':'XLSX 저장','save','Ctrl+S'],['vba','Excel에서 VBA 실행','formula'],['save-csv','CSV 저장','download'],['save-json','앱 문서 저장 (.sheet.json)','download'],'-',['demo','예제 통합 문서','table'],['print','인쇄 / PDF','file']]);return;}tab=t.dataset.tab;document.querySelectorAll('[data-tab]').forEach(el=>el.classList.toggle('active',el.dataset.tab===tab));$('#ribbon').classList.remove('collapsed');renderRibbon();androidUI?.tabChanged();render();}const s=e.target.closest('[data-sheet]');if(s&&!showReferenceSheet(s.dataset.sheet))switchSheet(s.dataset.sheet);const config=e.target.closest('[data-edit-chart]');if(config)editChart(config.dataset.editChart);const del=e.target.closest('[data-remove-chart]');if(del){if(sheet().kind==='chart')return toast('차트 전용 시트는 시트 탭에서 삭제하세요.');if(!permitOperation('objects'))return;checkpoint();sheet().charts=sheet().charts.filter(c=>c.id!==del.dataset.removeChart);changed();}});
document.addEventListener('mousedown',e=>{if(android&&androidSession.mode==='view')return;const cell=e.target.closest('.cell');if(e.button!==0||!cell||e.target.closest('[data-filter-column]'))return;e.preventDefault();if(e.detail===2&&!e.shiftKey&&!e.ctrlKey&&!e.metaKey&&!editing)editCellAtPointer(e,cell);});
document.addEventListener('dblclick',e=>{if(android&&androidSession.mode==='view'){if(e.target.closest('.cell'))androidUI?.detail();return;}if(e.target.closest('[data-filter-column]'))return;const s=e.target.closest('[data-sheet]');if(s)action('rename-sheet');const cell=e.target.closest('.cell');if(cell&&!editing)editCellAtPointer(e,cell);const col=e.target.closest('[data-resize-col]'),row=e.target.closest('[data-resize-row]');if(col||row){const axis=col?'c':'r',n=+(col?.dataset.resizeCol??row.dataset.resizeRow);sizeCells(axis,'fit',n);}const title=e.target.closest('[data-chart-title]');if(title&&permitOperation('objects')&&sheet().charts.find(c=>c.id===title.dataset.chartTitle)?.type!=='unsupported')promptText('차트 제목','제목',title.textContent,val=>{checkpoint();sheet().charts.find(c=>c.id===title.dataset.chartTitle).title=val;changed();});});
document.addEventListener('contextmenu',e=>{if(e.target.closest('.grid-shell')){e.preventDefault();if(commitEdit()===false)return;const ch=e.target.closest('[data-col]'),rh=e.target.closest('[data-row]'),selected=bounds();if(ch){const c=+ch.dataset.col;if(c<selected.c1||c>selected.c2)selection={r:0,c,r2:Math.max(usedBounds().r,99),c2:c};}if(rh){const r=+rh.dataset.row;if(r<selected.r1||r>selected.r2)selection={r,c:0,r2:r,c2:Math.max(usedBounds().c,25)};}render();const cell=e.target.closest('.cell');if(cell){const r=+cell.dataset.r,c=+cell.dataset.c,b=bounds();if(r<b.r1||r>b.r2||c<b.c1||c>b.c2)select(r,c);}showMenu(e.clientX,e.clientY,[['cell-format','셀 서식…','grid',navigator.platform.includes('Mac')?'⌘1':'Ctrl+1'],['text-color','글꼴 색','paint'],['fill-color','채우기 색','paint'],'-',['paste-special','선택하여 붙여넣기','paste','Ctrl+Alt+V'],'-',['hide-row','행 숨기기','grid'],['unhide-row','행 숨기기 취소','grid'],['hide-col','열 숨기기','grid'],['unhide-col','열 숨기기 취소','grid'],'-',['cut','잘라내기','cut','Ctrl+X'],['copy','복사','copy','Ctrl+C'],['paste','붙여넣기','paste','Ctrl+V'],'-',['insert-row','행 삽입','plus'],['insert-col','열 삽입','plus'],['delete-row','행 삭제','trash'],['delete-col','열 삭제','trash'],'-',['clear','내용 지우기','close','Del'],['note','메모','file']]);}const s=e.target.closest('[data-sheet]');if(s){e.preventDefault();switchSheet(s.dataset.sheet);showMenu(e.clientX,e.clientY,[['rename-sheet','이름 바꾸기','file'],['duplicate-sheet','복제','copy'],['hide-sheet','시트 숨기기','grid'],['unhide-sheet','숨기기 취소…','grid'],['delete-sheet','시트 삭제','trash']]);}});
installChartInteractions({grid:$('#grid'),getChart:id=>sheet().charts.find(c=>c.id===id),getZoom:()=>zoom,getScroll:()=>({left:$('#grid').scrollLeft,top:verticalScroll.top()}),canEdit:()=>(!android||document.body.classList.contains('android-desktop-input'))&&permitOperation('objects'),commitEdit,checkpoint,changed,render:renderCharts});
installDimensionInteractions({host:$('#grid-shell'),grid:$('#grid'),getSheet:sheet,deferResize:android,canResize:axis=>(!android||document.body.classList.contains('android-desktop-input'))&&permitOperation(axis==='c'?'formatColumns':'formatRows'),onDimensionsChanged:transformAnchoredObjects,getZoom:()=>zoom,getBoundary:(axis,index)=>{const columns=axis==='c',arr=columns?layout.cols:layout.rows,g=$('#grid');return (columns?HEADER_W:HEADER_H)+axisPoint(arr,index,columns?g.scrollLeft:verticalScroll.top(),columns?freeze().cols:freeze().rows)+arr[index+1]-arr[index];},commitEdit,checkpoint,preview:()=>{makeLayout();render();},changed});
zoomInputs=installZoomInteractions({root:document,host:$('#grid'),getZoom:()=>zoom,setZoom,captureAnchor:captureZoomAnchor,nativeAndroid:android,getViewport:()=>[$('#grid').scrollLeft,verticalScroll.top(),HEADER_W,$('#grid').clientWidth,$('#grid').clientHeight].join(':'),getContext:()=>documentLocation.id()+':'+sheet().id,canZoom:()=>initialized&&!busy&&!openingFile&&!androidPrintActive&&!dragging&&!referenceDrag&&!editSession?.composing&&!document.body.dataset.dimensionResize&&!document.querySelector('.backdrop,.menu,.filter-popup')});
document.addEventListener('pointerdown',e=>{if(!e.target.closest('.menu'))closeMenu();},true);
// Focus/scrollIntoView can queue a ribbon scroll before its click opens a menu.
// Dismiss only when the scroll position changes after the menu was opened.
document.addEventListener('scroll',e=>{if(!menu||e.target.closest?.('.menu'))return;const before=menuScrollOffsets.get(e.target);if(!before||before[0]!==e.target.scrollLeft||before[1]!==e.target.scrollTop)closeMenu();},true);
window.addEventListener('resize',closeMenu);
if(!android)new ResizeObserver(revealActiveSheet).observe($('#sheet-list'));
document.addEventListener('pointerdown',e=>{if(android&&e.pointerType==='touch')return;if(e.button!==0)return;if(e.target.closest('[data-filter-column]')){e.preventDefault();return;}if(e.target.closest('.fill-handle')){e.preventDefault();startFill();return;}const cell=e.target.closest('.cell');if(cell){if(beginReferenceDrag(e,cell))return;if(commitEdit()===false){e.preventDefault();return;}select(+cell.dataset.r,+cell.dataset.c,e.shiftKey);dragging=true;focusGrid();}const ch=e.target.closest('[data-col]'),rh=e.target.closest('[data-row]');if(ch){if(commitEdit()===false)return;const c=+ch.dataset.col;selection={r:0,c,r2:Math.max(usedBounds().r,99),c2:c};render();focusGrid();}if(rh){if(commitEdit()===false)return;const r=+rh.dataset.row;selection={r,c:0,r2:r,c2:Math.max(usedBounds().c,25)};render();focusGrid();}});
document.addEventListener('pointermove',e=>{if(referenceDrag){const g=$('#grid'),rect=g.getBoundingClientRect();if(e.clientY>rect.bottom-20)verticalScroll.setTop(verticalScroll.top()+25);if(e.clientY<rect.top+HEADER_H)verticalScroll.setTop(verticalScroll.top()-25);if(e.clientX>rect.right-20)g.scrollLeft+=30;if(e.clientX<rect.left+HEADER_W)g.scrollLeft-=30;const {r,c}=pickCell(e);pickReference({r1:Math.min(r,referenceDrag.r),r2:Math.max(r,referenceDrag.r),c1:Math.min(c,referenceDrag.c),c2:Math.max(c,referenceDrag.c)},referenceDrag.formula,referenceDrag.slot);render();return;}if(!dragging)return;if(!(e.buttons&1)){cancelFill();dragging=false;return;}const rect=$('#grid').getBoundingClientRect(),g=$('#grid');if(e.clientY>rect.bottom-20)verticalScroll.setTop(verticalScroll.top()+25);if(e.clientY<rect.top+HEADER_H)verticalScroll.setTop(verticalScroll.top()-25);if(e.clientX>rect.right-20)g.scrollLeft+=30;const {r,c}=pickCell(e);if(fillStart){const b=fillStart.b;selection={r:Math.min(b.r1,r),c:Math.min(b.c1,c),r2:Math.max(b.r2,r),c2:Math.max(b.c2,c)};}else{selection.r2=r;selection.c2=c;}render();});
document.addEventListener('pointerup',()=>{if(referenceDrag){referenceDrag=null;editInput.focus();return;}if(dragging){dragging=false;if(fillStart)finishFill();if(globalThis.pendingStyle){const format=globalThis.pendingStyle;globalThis.pendingStyle=null;applyPaintFormat(format);}}});
$('#grid').addEventListener('scroll',render);new ResizeObserver(render).observe($('#grid-shell'));
for(const input of [$('#editor'),$('#formula')]){input.addEventListener('input',()=>syncFormulaInput(input));input.addEventListener('keydown',formulaKeydown);input.addEventListener('focus',()=>{editInput=input;});input.addEventListener('click',()=>{if(editing)functionAssistant.update(input);});input.addEventListener('keyup',e=>{if(editing&&['ArrowLeft','ArrowRight','Home','End'].includes(e.key))functionAssistant.update(input);});input.addEventListener('compositionstart',()=>{if(input===$('#editor')&&!editing)beginNativeEntry();if(editSession)editSession.composing=true;functionAssistant.composition(true);});input.addEventListener('compositionend',()=>{if(editSession)editSession.composing=false;functionAssistant.composition(false);});}
$('#formula').addEventListener('keyup',e=>{if(android&&['Enter','Tab'].includes(e.key))androidEnterHandled=false;});
$('#formula').addEventListener('beforeinput',e=>{if(android&&['insertLineBreak','insertParagraph'].includes(e.inputType)){e.preventDefault();if(!e.isComposing&&!editSession?.composing){if(androidEnterHandled)androidEnterHandled=false;else androidNextCell();}}});
$('#formula').addEventListener('focus',()=>{if(android&&androidSession.mode==='view')return;if($('#formula').readOnly)return;if(!editing){if(!beginEditing())return;$('#editor').value=$('#formula').value;pointMode=false;}renderFormulaReferences();updateStats();});
$('#name-box').addEventListener('keydown',e=>{if(e.key==='Enter'){e.preventDefault();if(commitEdit()===false){e.target.value=editSession?address(editSession.r,editSession.c):rangeLabel();return;}const text=e.target.value.trim(),parts=text.toUpperCase().replace(/\$/g,'').split(':'),[a,b]=parts.map(parseAddress);if(!a||parts.length>2||parts.length>1&&!b){if(parts.length>2||parts.length===2&&parts.every(p=>/^[A-Z]+[1-9]\d*$/.test(p))&&(!a||!b))return toast('올바른 주소나 범위를 입력하세요.');if(text)return navigateName(text);return toast('주소, 범위 또는 정의된 이름을 입력하세요.');}select(a.r,a.c,false,true);if(b){selection.r2=b.r;selection.c2=b.c;render();}focusGrid();}});
const titleInput=$('#book-title');
titleInput.addEventListener('change',commitTitle);
if(!android){
 titleInput.addEventListener('input',()=>{titlePending=true;});
 titleInput.addEventListener('compositionstart',()=>{titleComposing=true;});
 titleInput.addEventListener('compositionend',()=>{titleComposing=false;});
 titleInput.addEventListener('keydown',event=>{
  if(titleComposing||event.isComposing||event.keyCode===229)return;
  if(event.key==='Enter'){event.preventDefault();if(commitTitle())focusGrid();}
  if(event.key==='Escape'){event.preventDefault();titlePending=false;titleInput.value=book.name;focusGrid();}
 });
}
$('#zoom').addEventListener('input',e=>setZoom(+e.target.value));
$('#ribbon').addEventListener('change',e=>{const id=e.target.id;
 const key=e.target.dataset.scale;
 if(key){
  if(commitEdit()===false){syncToolbar();return;}
  const value=e.target.value;
  const patch=key==='scale'?(value==='fit'?{mode:'fit'}:{mode:'scale',scale:+value}):{mode:'fit',[key]:+value};
  changePrint(patch);return;
 }
 if(id==='font-family')applyStyle({fontFamily:e.target.value});if(id==='font-size')applyStyle({fontSize:+e.target.value});if(id==='number-format')applyStyle({format:e.target.value});});
function windowBlur(){closeMenu();closeFilterMenu();cancelFill();dragging=false;referenceDrag=null;}
window.addEventListener('blur',windowBlur);window.desktop?.onWindowBlur?.(windowBlur);
document.addEventListener('pointercancel',()=>{cancelFill();dragging=false;referenceDrag=null;});
$('#file-input').addEventListener('change',async e=>{const file=e.target.files[0];if(file){if(android){const approved=androidFileApproved;androidFileApproved=false;await androidImport(file.arrayBuffer().then(buffer=>new Uint8Array(buffer)),file.name,file,{protected:approved});}else await importFile(file.arrayBuffer().then(buffer=>new Uint8Array(buffer)),file.name);}e.target.value='';});
document.addEventListener('paste',e=>{if(busy||openingFile){e.preventDefault();return;}if(!gridInputFocused())return;e.preventDefault();try{pasteContent(e.clipboardData.getData('text/plain'),e.clipboardData.getData('text/html'));}catch(err){toast(err.message);}});
window.desktop?.onMenuAction?.(name=>{
 if(busy||openingFile)return;
 const input=textControlFocused();
 if(input&&['undo','redo','cut','copy','paste','select-all'].includes(name)){window.desktop.editText(name);return;}
 if($('.backdrop')||$('.vba-overlay'))return;
 if(name==='paste'){focusGrid();window.desktop.editText('paste');return;}
 action(name);
});
document.addEventListener('keydown',e=>{if(busy||openingFile){if(busyCancel&&e.key==='Escape')busyCancel();else if(busyCancel&&e.target.closest?.('[data-busy-cancel]')&&['Enter',' '].includes(e.key))return;e.preventDefault();return;}if(e.key==='Escape'&&!editing&&!$('.backdrop')&&validationPrompt.dismiss()){e.preventDefault();return;}if(e.key==='Escape'&&fillStart){e.preventDefault();cancelFill();focusGrid();return;}if(busy||e.defaultPrevented||e.isComposing||e.keyCode===229||editSession?.composing||$('.backdrop')||$('.vba-overlay'))return;const input=textControlFocused();const ctrl=e.ctrlKey||e.metaKey;
 if(!android&&ctrl&&e.key==='F1'){e.preventDefault();action('collapse');return;}
 if(!android&&e.altKey&&e.code==='KeyQ'){e.preventDefault();action('commands');return;}
 if(android&&androidSession.mode==='view'&&!input&&((ctrl&&['x','v','z','y','b','i','u','d','r','t','1'].includes(e.key.toLowerCase()))||['Delete','Backspace','F2'].includes(e.key))){e.preventDefault();toast('보기 모드입니다. 편집으로 전환하세요.');return;}if(e.key==='Escape'&&globalThis.pendingStyle){e.preventDefault();globalThis.pendingStyle=null;toast('서식 복사를 취소했습니다.');focusGrid();return;}if(e.key==='Escape'&&menu){e.preventDefault();closeMenu();focusGrid();return;}if(android&&ctrl&&e.key.toLowerCase()==='p'){e.preventDefault();action('print');return;}if(ctrl&&e.key==='1'&&(!input||editing)){e.preventDefault();openCellFormat();return;}if(ctrl&&['s','o'].includes(e.key.toLowerCase())){e.preventDefault();action(e.key.toLowerCase()==='s'?'save':'open');return;}if(!input&&((e.altKey&&e.key==='=')||(e.metaKey&&e.shiftKey&&e.key.toLowerCase()==='t'))){e.preventDefault();action('autosum');return;}if(e.key==='F9'&&!input){e.preventDefault();action('recalculate');return;}if(input)return;if(e.key==='Escape'&&clipboard){clipboard=null;renderCopyOutline();return;}if(ctrl&&e.altKey&&e.key.toLowerCase()==='v'){e.preventDefault();pasteSpecial();return;}if(ctrl&&e.shiftKey&&e.key.toLowerCase()==='v'){e.preventDefault();pasteSpecial();return;}if(ctrl&&e.shiftKey&&e.key.toLowerCase()==='l'){e.preventDefault();action('filter');return;}if(e.altKey&&e.key==='ArrowDown'&&$('#validation-list-button')&&!$('#validation-list-button').hidden){e.preventDefault();openValidationList();return;}if(e.altKey&&e.key==='ArrowDown'&&selectedFilterContext().filter){const b=selectedFilterContext().filter.range;if(selection.c>=b.c1&&selection.c<=b.c2){e.preventDefault();openColumnFilter(selection.c);return;}}if(ctrl&&e.key.toLowerCase()==='t'){e.preventDefault();tableStyle();return;}if(ctrl){const key=e.key.toLowerCase(),map={z:e.shiftKey?'redo':'undo',y:'redo',c:'copy',x:'cut',b:'bold',i:'italic',u:'underline',f:'find',d:'fill-down',r:'fill-right',a:'select-all',n:'new'};if(map[key]){e.preventDefault();action(map[key]);return;}}
 if(!gridInputFocused())return;if(e.key==='Tab'||e.key==='Enter'){e.preventDefault();advanceSelection(e.key==='Tab'?'c':'r',e.shiftKey?-1:1);return;}const moves={ArrowDown:[1,0],ArrowUp:[-1,0],ArrowLeft:[0,-1],ArrowRight:[0,1],Enter:[e.shiftKey?-1:1,0],Tab:[0,e.shiftKey?-1:1],PageDown:[Math.floor($('#grid').clientHeight/(25*zoom/100))-1,0],PageUp:[-Math.floor($('#grid').clientHeight/(25*zoom/100))+1,0]};if(moves[e.key]){e.preventDefault();const [dr,dc]=moves[e.key],r=e.shiftKey&&e.key.startsWith('Arrow')?selection.r2:selection.r,c=e.shiftKey&&e.key.startsWith('Arrow')?selection.c2:selection.c;if(ctrl&&e.key.startsWith('Arrow')){navigateDataEdge(dr?'r':'c',dr||dc,e.shiftKey);}else select(dr?visibleRow(r+dr,Math.sign(dr)):r,dc?visibleCol(c+dc,Math.sign(dc)):c,e.shiftKey&&e.key.startsWith('Arrow'),true);}else if(e.key==='Home'){e.preventDefault();select(ctrl?0:selection.r,0,e.shiftKey,true);}else if(e.key==='End'){e.preventDefault();const u=usedBounds();select(u.r,u.c,e.shiftKey,true);}else if(e.key==='Delete'||e.key==='Backspace'){e.preventDefault();setRaw('');}else if(e.key==='F2'){e.preventDefault();startEdit();}});
$('#grid').addEventListener('focus',()=>{if(!editing&&(!android||androidSession.mode==='edit'&&androidHardware))focusGrid();});
$('#editor').addEventListener('beforeinput',e=>{if(!editing&&e.inputType.startsWith('insert')&&!beginNativeEntry())e.preventDefault();});
function confirmMacroExport(format){modal('매크로를 제외한 사본', '<p>이 형식에는 VBA 프로젝트와 Excel 전용 개체가 포함되지 않습니다. 매크로를 유지하려면 XLSM 저장을 사용하세요.</p>',[{label:'사본 내보내기',primary:true,action:el=>{el.remove();save(format,true);}}]);}

function pivotLocked(){if(!canEditAndroid())return true;if(sheet().kind==='chart'){toast('차트 전용 시트에서는 셀을 편집할 수 없습니다.');return true;}if(preservedPivotTouches(book,sheet().id,bounds())){toast('원본 피벗의 결과는 Excel에서 새로 고치세요. 직접 편집하려면 일반 범위로 변환하세요.');return true;}if(!sheet().pivot)return false;toast('피벗 결과는 원본을 수정하고 새로 고침하세요. 직접 편집하려면 일반 범위로 변환하세요.');return true;}
function renderPivotBar(){const bar=$('#pivot-bar');if(!bar)return;const preserved=preservedPivots(book,sheet().id);if(preserved.length){bar.hidden=false;const locked=preservedPivotTouches(book,sheet().id,bounds());$('#formula').readOnly=locked;document.querySelector('.fill-handle').hidden=locked;bar.innerHTML='<strong>Excel 피벗 원본 보존</strong><span>'+esc(sheet().pivotImportNotice||'현재 결과와 원본 개체를 유지합니다. 새로 고침은 Excel에서 진행하세요.')+'</span>'+btn('pivot-convert','일반 범위로 변환','grid');return;}bar.hidden=!sheet().pivot;$('#formula').readOnly=!!sheet().pivot;document.querySelector('.fill-handle').hidden=!!sheet().pivot;if(!sheet().pivot){bar.hidden=!sheet().pivotImportNotice;bar.innerHTML=sheet().pivotImportNotice?'<strong>정적 피벗 결과 유지</strong><span>'+esc(sheet().pivotImportNotice)+'</span>':'';return;}const spec=sheet().pivot,source=book.sheets.find(s=>s.id===spec.sourceSheetId);bar.innerHTML='<strong>피벗테이블</strong><span>'+esc(source?.name||'원본 없음')+' · '+esc(spec.sourceTableId?((source?.tables||[]).find(t=>t.id===spec.sourceTableId)?.name||spec.sourceTableName)+' (표 연결)':spec.sourceRange)+'</span>'+btn('pivot','필드 편집','table')+btn('pivot-refresh','새로 고침','redo')+btn('pivot-source','원본 보기','open')+btn('pivot-convert','일반 범위로 변환','grid');}
const pivotUI=createPivotUI({getWorkbook:()=>book,getSheet:sheet,getSelection:bounds,getRange:()=>{const b=bounds();if(b.r1!==b.r2||b.c1!==b.c2)return rangeLabel();const u=usedBounds();return 'A1:'+address(u.r,u.c);},checkpoint,changed,switchSheet,modal,toast,runBusy,loadSource:(sheetId,range)=>tasks.run('pivot-source',{sheetId,range}),calculate:spec=>tasks.run('pivot-build',{spec})});

const findUI=createFindUI({getWorkbook:()=>book,getSheet:sheet,getRange:bounds,getRevision:()=>tasks.revision,getDocumentId:()=>documentLocation.id(),modal,toast,runBusy,
 search:options=>tasks.run('find',{options}),
 navigate:async item=>{if(sheet().id!==item.sheetId&&!switchSheet(item.sheetId))return;const p=parseAddress(item.ref);select(p.r,p.c,false,true);},
 replace:async(options,isCurrent)=>{if(!canEditAndroid())throw Error('보기 모드에서는 바꾸기를 사용할 수 없습니다.');const revision=tasks.revision,result=await tasks.run('replace-plan',{options});if(!isCurrent())return;if(revision!==tasks.revision)throw Error('문서가 변경되었습니다. 미리 보기를 다시 확인하세요.');if(!result.patch)return {count:0};checkpoint();applyReplacementPatch(book,result.patch);if(!changed())throw Error('바꾸기 결과를 적용하지 못했습니다.');return {count:result.count};}
});
const vbaUI=createVbaUI({getWorkbook:()=>book,getDocumentId:documentLocation.id,commitEdit,toast,onSaved:()=>{markFileSaved(true);updateTitle();},replaceWorkbook:loaded=>{const id=documentLocation.id();checkpoint();book=history.replace(loaded);documentLocation.carry(id);bindEvaluator();switchSheet(openingSheetId(book));}});
// Android adapter: keep native capabilities optional and never treat a browser
// download request as proof that a file has been saved by the operating system.
function androidStartTouchEntry(text,{selectText=false,keepInputMode=false}={}){
 if(editSession?.composing||!canEditAndroid())return false;
 ensureVisible(selection.r,selection.c);if(!beginEditing())return false;
 editSession.inline=false;androidHardware=false;
 const input=$('#formula'),value=text??rawAt(editSession.r,editSession.c);
 if(value.startsWith('='))androidInputMode='text';
 else if(!keepInputMode&&value!=='')androidInputMode=typeof valueAt(editSession.r,editSession.c)==='number'?'decimal':'text';
 $('#editor').value=value;input.value=value;input.readOnly=false;input.inputMode=androidInputMode;editInput=input;pointMode=text!==undefined;
 // Reveal first, then focus synchronously in the tap's user gesture. The input
 // element is never replaced or blurred while continuing to the next cell.
 androidUI?.refresh();positionEditor();input.focus({preventScroll:true});
 if(selectText)input.select();else input.setSelectionRange(value.length,value.length);
 renderFormulaReferences();updateStats();functionAssistant.update(input);render();return true;
}
function androidNextCell(){
 if(!editing||editSession.composing)return false;
 return commitEdit('step:r:1',false,false,{continueEntry:true});
}
function androidToggleKeyboard(){
 androidHardware=false;androidInputMode=androidInputMode==='decimal'?'text':'decimal';
 $('#formula').inputMode=androidInputMode;if(editing)$('#formula').focus({preventScroll:true});androidUI?.refresh();
}
async function androidAggregate(name='SUM'){
 if(!canEditAndroid()||busy)return;
 if(sheet().kind==='chart'||sheet().pivot)return toast('일반 워크시트에서 계산할 셀을 선택하세요.');
 if(editSession?.composing)return toast('한글 조합을 마친 뒤 수식을 선택하세요.');
 if(editing&&$('#editor').value!==rawAt(editSession.r,editSession.c)&&!await androidResolveDraft())return;
 const sheetId=sheet().id,ticket=androidSession.ticket(documentLocation.id(),tasks.revision),selected={...selection};
 const suggestion=await runBusy('계산 범위를 찾는 중…',()=>tasks.run('mobile-aggregate',{sheetId,selection:selected}));
 if(!suggestion||!androidSession.current(ticket,documentLocation.id(),tasks.revision))return;
 let chosen=name;
 const el=modal('합계·평균 수식',`<div class="android-aggregate-functions" aria-label="자주 쓰는 함수">${Object.entries(mobileAggregateNames).map(([key,label])=>'<button type="button" data-aggregate="'+key+'" aria-pressed="'+(key===chosen)+'">'+esc(label)+'</button>').join('')}</div><label>계산할 범위<input id="android-aggregate-range" value="${esc(suggestion.range)}" autocapitalize="characters" spellcheck="false"></label><label>결과를 넣을 빈 셀<input id="android-aggregate-target" value="${esc(suggestion.target)}" autocapitalize="characters" spellcheck="false"></label><p class="android-help">선택한 범위 전체를 계산합니다. 빈 셀에서는 위쪽 또는 왼쪽 숫자 범위를 제안합니다. 수식을 넣은 뒤 Enter로 확인할 수 있습니다.</p><div id="android-aggregate-preview" class="android-aggregate-preview"></div><p id="android-aggregate-error" class="android-aggregate-error" role="alert"></p>`,[{label:'수식 넣기',primary:true,action:dialog=>{
  try{
   if(!androidSession.current(ticket,documentLocation.id(),tasks.revision)||androidSession.mode!=='edit')throw Error('문서가 변경되었습니다. 수식 메뉴를 다시 여세요.');
   const plan=mobileAggregateEntry(chosen,dialog.querySelector('#android-aggregate-range').value,dialog.querySelector('#android-aggregate-target').value),owner=sheet();
   if(owner.cells[plan.ref]?.raw||computedArrayAt(owner.id,plan.ref))throw Error('결과 셀에 내용이 있습니다. 기존 값을 보존하려면 빈 셀을 지정하세요.');
   const error=cellEditError(book,owner,plan.ref);if(error)throw Error(error);
   if(preservedPivotTouches(book,owner.id,plan.ref))throw Error('피벗 결과 밖의 빈 셀을 선택하세요.');
   if(editing){restoreEditView();finishEditing({keepInputFocus:true});}
   select(plan.point.r,plan.point.c,false,true);dialog.remove();androidHardware=false;
   if(androidStartTouchEntry(plan.raw)){const input=$('#formula'),start=plan.raw.indexOf('(')+1;input.setSelectionRange(start,plan.raw.length-1);pointMode=true;functionAssistant.update(input);}
  }catch(error){dialog.querySelector('#android-aggregate-error').textContent=error.message;}
 }}]);
 el.querySelector('[data-close]').textContent='취소';
 const update=()=>{try{const plan=mobileAggregateEntry(chosen,el.querySelector('#android-aggregate-range').value,el.querySelector('#android-aggregate-target').value);el.querySelector('#android-aggregate-preview').textContent=plan.ref+' ← '+plan.raw;el.querySelector('#android-aggregate-error').textContent='';}catch(error){el.querySelector('#android-aggregate-preview').textContent='';el.querySelector('#android-aggregate-error').textContent=error.message;}};
 el.addEventListener('click',event=>{const button=event.target.closest('[data-aggregate]');if(button){chosen=button.dataset.aggregate;el.querySelectorAll('[data-aggregate]').forEach(node=>node.setAttribute('aria-pressed',String(node===button)));update();}});
 el.querySelectorAll('input').forEach(input=>input.addEventListener('input',update));update();
}

function androidPersistDraft(){
 if(!editing||androidSession.mode!=='edit')return;
 const id=documentLocation.id();
 try{
  localStorage.setItem('sheet-studio.android-draft.'+id,JSON.stringify({sheetId:editSession.sheetId,r:editSession.r,c:editSession.c,value:$('#editor').value,pointMode,inputMode:androidInputMode,updatedAt:Date.now()}));
  sessionStorage.setItem(sessionEditedKey,'1');
  if(!editSession.recoveryReady){editSession.recoveryReady=true;const metadata=new Map();metadata.metadataChanged=true;tasks.sync(history.raw,metadata,undefined,id);}
 }catch{toast('입력 초안을 기기에 보관하지 못했습니다. 입력을 확인하고 사본으로 저장하세요.');}
}
function androidRestoreDraft(){
 let draft;try{draft=JSON.parse(localStorage.getItem('sheet-studio.android-draft.'+documentLocation.id())||'null');}catch{}
 if(!draft||typeof draft.value!=='string'||draft.value.length>32767||!book.sheets.some(s=>s.id===draft.sheetId))return;
 setTimeout(()=>{if(busy||editing||androidSession.mode!=='edit')return;switchSheet(draft.sheetId);select(draft.r,draft.c,false,true);if(['text','decimal'].includes(draft.inputMode))androidInputMode=draft.inputMode;startEdit(draft.value);pointMode=!!draft.pointMode;toast('마지막으로 보관한 셀 입력 초안을 복원했습니다. 확인하거나 취소할 수 있습니다.');},0);
}
function mobileNotice(){
 const result=tasks.result(sheet().id,address(selection.r,selection.c)),notices=[];
 if(result.cached&&!result.stale)notices.push('파일에 저장된 계산값입니다. 미지원 수식·외부 참조는 Excel에서 다시 계산하세요.');
 if(result.stale)notices.push('문서 변경으로 이전 계산값이 유효하지 않습니다. 현재 오류 또는 계산 결과를 확인하세요.');
 if(sheet().pivotImportNotice)notices.push(sheet().pivotImportNotice);
 if(preservedPivots(book,sheet().id).length)notices.push('Excel 피벗 원본과 현재 결과를 보존합니다. 새로 고침은 Excel에서 진행하세요.');
 if(sheet().pivot)notices.push('피벗 결과입니다. 편집에서 원본 변경 후 새로 고침할 수 있습니다.');
 if(book.nativeSource)notices.push('XLSM 보기 모드입니다. VBA 실행과 매크로 유지 편집은 PC의 Excel에서 지원합니다.');
 return notices.join(' ');
}
function mobileDisplay(){const result=tasks.displayResult(sheet().id,address(selection.r,selection.c)),cached=result.cached&&!result.stale;return formatValue(cached?result.cachedValue:result.value,effectiveCellStyle(selection.r,selection.c),{error:cached?result.cachedError:result.error});}
async function androidResolveDraft(){
 if(!editing)return true;
 if(editSession?.composing){toast('한글 조합을 마친 뒤 다시 시도하세요. 입력은 유지됩니다.');return false;}
 return new Promise(resolve=>{
  let resolved=false;
  const finish=(dialog,value)=>{resolved=true;dialog.remove();resolve(value);};
  const el=modal('입력 중인 내용', '<p>현재 셀 입력을 확인하거나 취소한 뒤 계속할 수 있습니다.</p>',[
   {label:'입력 확인 후 계속',primary:true,action:dialog=>{if(commitEdit()!==false)finish(dialog,true);}},
   {label:'입력 취소 후 계속',action:dialog=>{cancelEdit();finish(dialog,true);}},
  ]);
  const observer=new MutationObserver(()=>{if(!el.isConnected){observer.disconnect();if(!resolved)resolve(false);}});observer.observe(document.body,{childList:true});
 });
}
async function androidRequestExit(){
 if(busy||openingFile||!await androidResolveDraft())return;
 const host=androidHost();
 if(typeof host?.closeApp!=='function')return toast('Android 앱 종료 연결을 사용할 수 없습니다. 브라우저에서는 브라우저의 뒤로 가기 또는 탭 닫기를 사용하세요.');
 const el=modal('앱을 닫을까요?',dirty?'<p>변경 내용은 이 기기의 복구 목록에 보관한 뒤 닫습니다. 원본 파일에는 아직 저장되지 않았습니다.</p>':'<p>Sheet Studio를 닫습니다.</p>',[
  {label:'닫기',primary:true,action:async dialog=>{
   const buttons=[...dialog.querySelectorAll('button')];buttons.forEach(button=>button.disabled=true);
   try{if(dirty)await tasks.flush();await host.closeApp();}
   catch(error){toast('앱을 닫지 못했습니다. 문서와 입력은 유지됩니다. '+error.message);buttons.forEach(button=>button.disabled=false);}
  }},
  ...(dirty?[{label:'XLSX 사본 저장',action:()=>void androidSave()}]:[]),
 ]);
 el.querySelector('[data-close]').textContent='취소';
}
async function androidProtect(){
 if(!await androidResolveDraft())return false;
 if(!dirty)return true;
 try{await tasks.flush();}catch(error){toast('복구 저장에 실패했습니다. 사본으로 저장한 뒤 다시 시도하세요. '+error.message);return false;}
 return new Promise(resolve=>{
  let resolved=false;
  const el=modal('저장 전 변경이 있습니다','<p>현재 문서는 이 기기의 복구 목록에 보관했습니다. 다른 문서를 열어도 복구 목록에서 다시 편집할 수 있습니다. 원본 파일은 아직 바뀌지 않았습니다.</p>',[
   {label:'복구본 보관 후 계속',primary:true,action:dialog=>{resolved=true;dialog.remove();resolve(true);}},
   {label:'XLSX 사본 저장',action:()=>void androidSave()},
  ]);
  const observer=new MutationObserver(()=>{if(!el.isConnected){observer.disconnect();if(!resolved)resolve(false);}});observer.observe(document.body,{childList:true});
 });
}
async function androidOpen(){
 if(busy||openingFile||!await androidProtect())return;
 const host=androidHost();
 if(!host?.openFile){androidFileApproved=true;$('#file-input').click();return;}
 openingFile=true;
 try{const file=await androidFile(await host.openFile());if(file)await androidImport(new Uint8Array(await file.arrayBuffer()),file.name,file,{protected:true});}
 catch(error){toast('파일을 열 수 없습니다: '+error.message);}finally{openingFile=false;}
}
async function androidImport(data,name,source,{protected:protectedAlready=false,documentId:restoredId,viewOnly=false}={}){
 if(!protectedAlready&&!await androidProtect())return false;
 return runBusy('파일을 보기 모드로 여는 중…',async({signal,stage,lock})=>{
  let token;
  try{
   data=await abortable(data,signal);const result=await tasks.import(data,name,{signal,onProgress:stage,onReady:lock});token=result.token;
   const file=source||new File([data],name,{type:/\.json$/i.test(name)?'application/json':'application/octet-stream'});
   // Adoption itself is not an edit and must not replace a protected recovery.
   const nextHistory=createHistory(result.book,historyOptions(result.description));
   await tasks.sync(nextHistory.raw,new Map(),token,crypto.randomUUID(),{persist:false});
   $('.backdrop')?.remove();closeMenu();closeFilterMenu();androidUI?.cancelGesture();
   history=nextHistory;book=history.book;androidSession.open(openingSheetId(book),{editing:!viewOnly&&!book.nativeSource});androidSource=file;
   dirty=false;pendingImportToken=undefined;sessionStorage.removeItem(sessionEditedKey);androidHardware=false;selection={r:0,c:0,r2:0,c2:0};zoom=100;
   bindEvaluator();makeLayout();verticalScroll.setTop(0);$('#grid').scrollLeft=0;renderSheets();renderPivotBar();renderRibbon();updateTitle();render();focusGrid();
   if(restoredId)documentLocation.carry(restoredId);const id=documentLocation.id();if(androidSources)await androidSources.put(id,file).catch(()=>toast('원본의 재실행 후 공유용 보관에 실패했습니다. 현재 열람과 원본 파일은 유지됩니다.'));
   toast(androidSession.mode==='edit'?'셀을 탭하면 입력할 수 있습니다.':'보기 모드로 열었습니다.');return true;
  }catch(error){if(token)void tasks.discardImport(token);throw error;}
 },{cancelable:true});
}
async function androidColumnFilter(){
 if(!canEditAndroid())return;
 const filter=selectedFilterContext().filter;
 if(!filter){modal('필터 추가','<p>선택 영역 또는 현재 데이터 영역의 첫 행을 머리글로 사용합니다. 문서에 저장되는 필터를 추가한 뒤 값을 선택합니다.</p>',[{label:'추가하고 열기',primary:true,action:async dialog=>{dialog.remove();await toggleFilter();if(selectedFilterContext().filter)await openColumnFilter(selection.c);}}]);return;}
 if(selection.c<filter.range.c1||selection.c>filter.range.c2)return toast('필터 범위 안의 열을 선택하세요.');
 return openColumnFilter(selection.c);
}
async function androidNew({viewOnly=false}={}){
 if(!await androidProtect())return;
 const next=createWorkbook(),nextHistory=createHistory(next,historyOptions()),nextId=crypto.randomUUID();
 await tasks.sync(nextHistory.raw,new Map(),undefined,nextId,{persist:false});
 androidSession.open(next.activeSheetId,{editing:!viewOnly});history=nextHistory;book=history.book;documentLocation.carry(nextId);androidSource=null;dirty=false;androidHardware=false;selection={r:0,c:0,r2:0,c2:0};zoom=100;
 sessionStorage.removeItem(sessionEditedKey);bindEvaluator();
 makeLayout();verticalScroll.setTop(0);$('#grid').scrollLeft=0;renderSheets();renderPivotBar();renderRibbon();updateTitle();render();focusGrid();
}
async function androidRecover(){
 if(!await androidProtect())return;
 const entries=await tasks.run('recovery-list');
 if(!entries.length)return toast('복구할 문서가 없습니다.');
 const el=modal('미저장 문서 복구','<p>문서를 선택하면 마지막 완료된 복구 상태를 엽니다.</p><div class="android-list">'+entries.map((item,i)=>'<div><button data-recover-document="'+i+'">'+esc(item.name)+(item.updatedAt?' · '+esc(new Date(item.updatedAt).toLocaleString()):'')+'</button><button data-forget-document="'+i+'" aria-label="'+esc(item.name)+' 복구본 삭제">복구본 삭제</button></div>').join('')+'</div>');
 el.addEventListener('click',async event=>{
  const restore=event.target.closest('[data-recover-document]'),forget=event.target.closest('[data-forget-document]');
  if(forget){const item=entries[+forget.dataset.forgetDocument];if(dirty&&item.documentId===documentLocation.id())return toast('현재 편집 중인 복구본은 다른 문서로 이동한 뒤 정리하세요.');
   modal('복구본 삭제','<p>'+esc(item.name)+'의 기기 내 복구본을 삭제합니다. 먼저 파일로 저장했는지 확인하세요.</p>',[{label:'복구본 삭제',danger:true,action:async dialog=>{try{await tasks.run('recovery-forget',{documentId:item.documentId});await androidSources?.remove(item.documentId);dialog.remove();toast('선택한 복구본을 삭제했습니다. 원본 파일은 유지됩니다.');}catch(error){toast('복구본 정리를 완료하지 못했습니다: '+error.message);}}}]);return;
  }
  if(!restore)return;const item=entries[+restore.dataset.recoverDocument];el.remove();
  const restored=await runBusy('문서를 복구하는 중…',async()=>{
   const result=await tasks.run('recover',{documentId:item.documentId});if(!result)throw Error('복구본을 찾을 수 없습니다.');
   const restoredSource=androidSources?await androidSources.get(item.documentId).catch(()=>null):null,nextHistory=createHistory(result.book,historyOptions(result.description));
   await tasks.sync(nextHistory.raw,new Map(),result.token,item.documentId);
   androidSession.open(openingSheetId(result.book),{editing:true,restored:true});history=nextHistory;book=history.book;documentLocation.carry(item.documentId);
   androidSource=restoredSource;dirty=true;androidHardware=false;selection={r:0,c:0,r2:0,c2:0};zoom=100;sessionStorage.setItem(sessionEditedKey,'1');
   bindEvaluator();makeLayout();verticalScroll.setTop(0);$('#grid').scrollLeft=0;renderSheets();renderPivotBar();renderRibbon();updateTitle();render();return true;
  });if(restored)androidRestoreDraft();
 });
}
async function androidExport(format='xlsx',allowFeatureLoss=false,continuation=androidSave){
 if(book.nativeSource)throw Error('XLSM은 Android에서 보기와 원본 공유를 지원합니다. 매크로 유지 편집은 PC에서 진행하세요.');
 if(format==='xlsx'&&book.xlsxCompatibility?.risks.length&&!allowFeatureLoss){
  confirmCompatibilityExport({book,modal,onProject:()=>continuation('json'),onCopy:()=>continuation('xlsx',true)});return null;
 }
 const ticket=androidSession.ticket(documentLocation.id(),tasks.revision);
 const out=await tasks.run('export',{format,options:{allowFeatureLoss}});
 if(!androidSession.current(ticket,documentLocation.id(),tasks.revision))throw Error('문서 상태가 바뀌었습니다. 다시 시도하세요.');
 return new File([out.data],`${book.name.replace(/[<>:"/\\|?*]/g,'_')}-사본.${out.extension.replace(/^\./,'')}`,{type:out.mime});
}
async function androidSave(format='xlsx',allowFeatureLoss=false){
 if(!canEditAndroid()||busy||!await androidResolveDraft())return false;
 return runBusy('사본 파일을 준비하는 중…',async()=>{
  const file=await androidExport(format,allowFeatureLoss);if(!file)return false;
  const host=androidHost();
  if(host?.saveCopy){
   const result=await host.saveCopy({name:file.name,mime:file.type,data:new Uint8Array(await file.arrayBuffer())});
   if(result?.cancelled){toast('사본 저장을 취소했습니다. 편집본을 유지합니다.');return false;}
   if(result?.completed!==true)throw Error('파일 제공자의 저장 완료를 확인하지 못했습니다. 편집본을 유지합니다.');
   await tasks.flush();toast('사본을 저장했습니다. 원본 파일은 유지됩니다.');return true;
  }
  const url=URL.createObjectURL(file),a=document.createElement('a');a.href=url;a.download=file.name;a.click();setTimeout(()=>URL.revokeObjectURL(url),60000);
  toast('사본 다운로드를 요청했습니다. 다운로드 목록에서 완료를 확인하세요. 원본과 복구본은 유지됩니다.');return false;
 });
}
async function androidShare(format='xlsx',allowFeatureLoss=false){
 if(!await androidResolveDraft())return;
 const edited=androidSession.edited;
 let file=edited?await runBusy('편집본 공유 파일을 준비하는 중…',()=>androidExport(format,allowFeatureLoss,androidShare)):androidSource;
 if(!file){toast('공유할 원본이 없습니다. 편집 후 사본을 저장하거나 파일을 다시 열어 주세요.');return;}
 const currentId=documentLocation.id(),revision=tasks.revision;
 const title=edited?'편집본 공유':'열린 원본 공유';
 // A fresh button press keeps Web Share's user activation after async export.
 modal(title,'<p>'+esc(file.name)+'</p><p>공유는 원본 저장과 별개입니다. 화면에서 사용한 보기 설정은 원본에 반영되지 않습니다.</p>',[
  {label:'공유',primary:true,action:async dialog=>{
   if(documentLocation.id()!==currentId||tasks.revision!==revision)return toast('문서가 바뀌었습니다. 공유를 다시 준비하세요.');
   try{
    const host=androidHost();
    if(host?.shareFile)await host.shareFile({name:file.name,mime:file.type,data:new Uint8Array(await file.arrayBuffer())});
    else if(navigator.canShare?.({files:[file]}))await navigator.share({files:[file],title:book.name});
    else{const url=URL.createObjectURL(file),a=document.createElement('a');a.href=url;a.download=file.name;a.click();setTimeout(()=>URL.revokeObjectURL(url),60000);toast('이 환경은 파일 공유창을 지원하지 않아 파일 다운로드를 요청했습니다.');}
    dialog.remove();
   }catch(error){if(error.name!=='AbortError')toast('공유 실패: '+error.message);}
  }},
  ...(edited&&androidSource?[{label:'변경 전 원본 공유',action:dialog=>{file=androidSource;dialog.querySelector('h2').textContent='변경 전 원본 공유';dialog.querySelector('.modal-body').textContent=file.name+' · 편집 내용은 포함되지 않습니다.';}}]:[]),
 ]);
}
function initializeAndroid(){
 $('#file-input').accept+=',.tsv';
 if(continuingSession){dirty=true;androidSession.markEdited();androidSources?.get(documentLocation.id()).then(file=>{androidSource=file||null;});}
 androidUI=installAndroidUI({
  state:()=>({mode:androidSession.mode,canEditFile:!book.nativeSource,name:book.name,version:appVersion,nativeVersion:window.__studioHostConfig?.version,dirty,cellEditing:editing,composing:!!editSession?.composing,canUndo:history.canUndo,canRedo:history.canRedo,rangeLabel:rangeLabel(),editAddress:editing?address(editSession.r,editSession.c):'',inputMode:androidInputMode,display:mobileDisplay(),sheetId:sheet().id,chartSheet:sheet().kind==='chart',zoom,hardware:androidHardware,busy:busy||openingFile}),
  modal,toast,command:action,sourceName:()=>androidSource?.name,closeFilter:closeFilterMenu,columnFilter:androidColumnFilter,cancelBusy:()=>busyCancel?.(),closeDocument:()=>androidNew({viewOnly:true}),
  selection:()=>({...selection}),setSelection:value=>{selection={...value};render();},
  selectionRects:()=>viewRects(bounds()).map(q=>({...q,x:q.x+HEADER_W,y:q.y+HEADER_H})),pickCell,
  scrollAt:point=>{const rect=$('#grid').getBoundingClientRect(),g=$('#grid');if(point.clientY>rect.bottom-30)verticalScroll.setTop(verticalScroll.top()+25);if(point.clientY<rect.top+HEADER_H+30)verticalScroll.setTop(verticalScroll.top()-25);if(point.clientX>rect.right-30)g.scrollLeft+=25;if(point.clientX<rect.left+HEADER_W+30)g.scrollLeft=Math.max(0,g.scrollLeft-25);},
  tapCell:(p,{edit=false}={})=>{
   if(editSession?.composing)return false;
   const slot=pointMode&&currentReferenceSlot();
   if(slot){pickReference({r1:p.r,r2:p.r,c1:p.c,c2:p.c},$('#editor').value,slot);editInput.focus({preventScroll:true});return true;}
   if(commitEdit(null,false,false,{keepInputFocus:edit})===false)return false;
   androidHardware=document.body.classList.contains('android-desktop-input');androidEnterHandled=false;select(p.r,p.c);
   if(edit)return androidStartTouchEntry(undefined,{selectText:true});focusGrid();return true;
  },
  selectHeading:(axis,n)=>{if(commitEdit()===false)return;selection=axis==='c'?{r:0,c:n,r2:Math.max(usedBounds().r,99),c2:n}:{r:n,c:0,r2:n,c2:Math.max(usedBounds().c,25)};render();focusGrid();},
  cellDetail:()=>{const info=formulaDisplay(selection.r,selection.c),cell=sheet().cells[address(selection.r,selection.c)];return {display:mobileDisplay(),formula:!info.hidden&&info.raw.startsWith('=')?info.raw:'',note:cell?.note||'',notice:mobileNotice()};},
  editCell:()=>{if(document.body.classList.contains('android-desktop-input')){androidHardware=true;startEdit();}else{androidHardware=false;androidStartTouchEntry(undefined,{selectText:true});}},aggregate:androidAggregate,nextCell:androidNextCell,toggleKeyboard:androidToggleKeyboard,
  changeMode:async(mode)=>{if(!await androidResolveDraft())return;if(mode==='edit'&&book.nativeSource)return toast('XLSM은 Android에서 보기와 원본 공유만 지원합니다.');androidSession.setMode(mode|| (androidSession.mode==='view'?'edit':'view'));androidHardware=false;closeMenu();closeFilterMenu();updateTitle();render();focusGrid();},
  viewerChanged:value=>androidHost()?.setViewer?.({enabled:value}),
  layoutChanged:({focus=true}={})=>{render();if(focus&&!$('.backdrop')){if(editing)editInput?.focus({preventScroll:true});else focusGrid();}},
  cancelOrKeepDraft:()=>{void androidResolveDraft();},requestExit:androidRequestExit,
  hardware:(value,{focus=true}={})=>{androidHardware=value;positionEditor();if(focus&&!$('.backdrop')&&!editing)focusGrid();},
  sheets:()=>visibleSheets().map(s=>({id:s.id,name:s.name})),charts:()=>sheet().charts||[],switchSheet,
  goTo:async text=>{const parts=text.trim().toUpperCase().replace(/\$/g,'').split(':'),[a,b]=parts.map(parseAddress);if(!a||parts.length>2||parts.length===2&&!b){await navigateName(text);return false;}select(a.r,a.c,false,true);if(b){selection.r2=b.r;selection.c2=b.c;render();}return true;},
  fit:()=>{const b=bounds(),width=(layout.cols[b.c2+1]-layout.cols[b.c1])/(zoom/100);setZoom(Math.max(50,Math.min(180,Math.floor(($('#grid').clientWidth-HEADER_W-24)/Math.max(1,width)*100))));},
  share:androidShare,
  showChart:id=>{
   const chart=sheet().charts?.find(c=>c.id===id);if(!chart)return;
   const plot=renderChartSVG(chart,sheet(),book),series=chartData(chart,sheet(),book);
   const rows=series.flatMap(item=>item.values.slice(0,100).map((value,i)=>'<tr><td>'+esc(item.name)+'</td><td>'+esc(item.labels[i]??i+1)+'</td><td>'+esc(value??'')+'</td></tr>')).join('');
   modal(esc(chart.title||'차트')+' · 크게 보기','<div class="android-chart"><svg viewBox="'+plot.viewBox+'" role="img" aria-label="'+esc(chart.title||'차트')+'">'+plot.svg+'</svg></div><p class="android-help">'+esc([chart.previewNote,series.some(item=>item.usesCachedValues)?'일부 자료는 파일에 저장된 계산값입니다. Excel에서 최신 값을 확인하세요.':''].filter(Boolean).join(' '))+'</p><h3>차트 자료</h3><div class="android-chart-data"><table><thead><tr><th>계열</th><th>항목</th><th>값</th></tr></thead><tbody>'+rows+'</tbody></table></div><p>자료 표는 계열별 처음 100개 값을 표시합니다. 원래 차트 위치·크기는 바꾸지 않습니다.</p>');
  },
 });
 const received=new Set();let requests=Promise.resolve();
 const accept=file=>{if(!file?.requestId||received.has(file.requestId))return;received.add(file.requestId);if(received.size>100)received.delete(received.values().next().value);requests=requests.then(async()=>{while(busy||openingFile||$('.backdrop')||$('.filter-popup'))await new Promise(resolve=>setTimeout(resolve,100));const source=await androidFile(file);if(source)await androidImport(new Uint8Array(await source.arrayBuffer()),source.name,source);}).catch(error=>toast(error.message));};
 const host=androidHost();host?.onOpenFile?.(accept);if(host?.takeRequestedFile)void Promise.resolve().then(()=>host.takeRequestedFile()).then(accept).catch(error=>toast(error.message));
 const remember=()=>{try{sessionStorage.setItem('sheet-studio.android-view',JSON.stringify({id:documentLocation.id(),sheetId:sheet().id,selection:{...selection},left:$('#grid').scrollLeft,top:verticalScroll.top(),zoom,mode:androidSession.mode}));}catch{}if(editing)androidPersistDraft();};
 window.addEventListener('pagehide',remember);document.addEventListener('visibilitychange',()=>{if(document.visibilityState==='hidden')remember();});
 if(continuingSession)androidRestoreDraft();
 else if(resumingSession){
  let view;try{view=JSON.parse(sessionStorage.getItem('sheet-studio.android-view')||'null');}catch{}
  if(view?.id)void androidSources?.get(view.id).then(async file=>{if(!file)return;if(await androidImport(new Uint8Array(await file.arrayBuffer()),file.name,file,{protected:true,documentId:view.id,viewOnly:view.mode==='view'})){switchSheet(view.sheetId);selection=view.selection;setZoom(view.zoom);$('#grid').scrollLeft=view.left;verticalScroll.setTop(view.top);render();}}).catch(error=>toast('보기 세션 복원 실패: '+error.message));
 }
}

initialized=true;renderPivotBar();renderRibbon();makeLayout();renderSheets();
if(android)initializeAndroid();
updateTitle();render();focusGrid();
globalThis.sheetStudio={getSelection:()=>({...selection,range:bounds()}),getPlatform:()=>android?'android':'desktop',getMode:()=>android?androidSession.mode:'edit',isViewer:()=>!!androidUI?.isViewer(),isDirty:()=>dirty,evaluateAsync:async addr=>{const result=await tasks.run('calculate',{refs:[[sheet().id,addr]]});return result.values[0][2];},whenIdle:async()=>{do{await tasks.run('calculate',{refs:[]});await new Promise(resolve=>requestAnimationFrame(()=>requestAnimationFrame(resolve)));}while(!tasks.calculated);},flushRecovery:()=>tasks.flush(),historyStats:()=>history.stats,getCell:addr=>cloneData(sheet().cells[addr]),getWorkbook:()=>cloneData(history.raw),select:(r,c,r2=r,c2=c)=>{selection={r,c,r2,c2};ensureVisible(r,c);render();},evaluate:(addr)=>evaluateCell(book,sheet().id,addr)};

window.desktop?.onBeforeClose?.(async()=>{
 // A failed validation or an unfinished native save is not a successful
 // recovery flush. Keep both the window and the editor draft in that case.
 const blocked=()=>busy||openingFile||!!$('.vba-overlay')||!!editSession?.composing||titleComposing||!!editedDialog();
 if(editedDialog()){toast('열린 창에서 작성한 내용을 적용하거나 취소한 뒤 닫으세요.');return false;}
 if(blocked()){toast('진행 중인 작업이나 입력을 마친 뒤 다시 닫으세요.');return false;}
 if(arrayConstraintsPending&&!tasks.failed){
  const ready=await afterArrayConstraints(()=>true);
  if(!ready||arrayConstraintsPending)return false;
 }
 if((titlePending&&!commitTitle())||commitEdit()===false||editing)return false;
 const revision=tasks.revision;
 try{await tasks.flush();}
 catch(error){
  // Only a confirmed, lossless native write of this exact edit can substitute
  // for a failed recovery flush. Cancelling a dialog or exporting CSV cannot.
  if(!dirty&&writtenPosition===history.position&&!blocked()&&!editing&&!titlePending&&tasks.revision===revision)return true;
  throw error;
 }
 if(blocked()||editing||titlePending||tasks.saving||tasks.revision!==revision){
  toast('작업 내용이 변경되어 창을 유지했습니다. 다시 닫아 주세요.');return false;
 }
});
window.addEventListener('beforeunload',event=>{
 if(tasks.saving||(!android&&window.desktop&&(editing||titlePending||busy||openingFile||editedDialog()||$('.vba-overlay')))){
  event.preventDefault();event.returnValue='';
 }
});
if(window.desktop?.takeRequestedFile)installRequestedFileOpener({desktop:window.desktop,canOpen:()=>!busy&&!openingFile&&!$('.backdrop')&&!$('.vba-overlay'),openFile:importDesktopFile,onError:error=>toast('파일을 열 수 없습니다: '+error.message)});

}
start().catch(error=>{const el=document.querySelector('#app');el.textContent='자동 복구 문서를 열지 못했습니다. 저장된 자료는 유지됩니다. 앱을 다시 실행해 주세요. '+error.message;el.setAttribute('role','alert');});
