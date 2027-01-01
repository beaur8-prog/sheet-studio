import {readExternalLinks,addExternalLinks} from './external-xlsx.mjs';
import {tableBounds} from './table-schema.mjs';
import {restoreSheetKinds,addSheetKindParts} from './sheet-kinds.mjs';
import {storedArrayIndex} from './stored-arrays.mjs';
import {groupedNumber,longIntegerText,isErrorText,EXCEL_ERROR_VALUES} from './cell-values.mjs';
import {readDefaultStyleModel,applyDefaultStyleProbe,normalDigitWidth,normalizeXlsxFontOrder} from './xlsx-default-style.mjs';
import {inheritedStyles,worksheetCellStyle} from './cell-style.mjs';
import {xml,all,stringify,readRelationships,resolvePart} from './chart-xml.mjs';
import {documentProperties,DOCUMENT_PROPERTY_FIELDS} from './worksheet-extra.mjs';
import {numberFormatKind as formatKind,effectiveNumberFormat} from './number-formats.mjs';
import {restoreTables,restoreTableFilterVisibility,addTableParts} from './table-xlsx.mjs';
import {applyFilters} from './filters.mjs';
import {plainCopy,prepareWorksheetFeatures,addPreservedFeatures} from './xlsx-preservation.mjs';
import {readArrayMetadata,addArrayMetadata} from './array-xlsx.mjs';
import {cloneData} from './clone.mjs';
import {MAX_DOCUMENT_CELLS} from './limits.mjs';
import {cellBorders,borderSides,borderStyles} from './borders.mjs';
import {restoreWorksheetParts,addWorksheetParts} from './worksheet-xlsx.mjs';
import {importConditional,exportConditional,shiftWorksheetFeatures} from './conditional.mjs';
import {addFilterParts,restoreFilterParts} from './filter-xlsx.mjs';
import JSZip from 'jszip';
import {createColorResolver} from './spreadsheet-colors.mjs';
import ExcelJS from 'exceljs/dist/exceljs.min.js';
import { createEvaluator,transformFormulaReferences,formulaForXlsx,formulaForEditing,formulaHasDynamicArrays,formulaHasExternalReferences } from './engine.mjs';
import { attachNativeSource } from './native-plan.mjs';
import {addPivotParts,restorePivotParts} from './pivot-xlsx.mjs';
import {applyPivot,sourceData} from './pivot.mjs';
import {addNativePivotParts} from './native-pivots.mjs';
import {readCompatibilityRisks,assertCompatibleExport} from './file-compatibility.mjs';
import {restoreChartParts,addChartParts} from './chart-xlsx.mjs';

const XLSX_MIME = 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet';
const MAX_CELLS = MAX_DOCUMENT_CELLS;
const DAY = 86_400_000;
const errors=new Set(EXCEL_ERROR_VALUES);
const numeric = /^[+-]?(?:\d+(?:\.\d*)?|\.\d+)(?:[Ee][+-]?\d+)?$/;

const uniqueId = () => globalThis.crypto?.randomUUID?.() || `sheet-${Date.now().toString(36)}-${Math.random().toString(36).slice(2)}`;
function newSheet(name = 'Sheet1') {
  return { id: uniqueId(), name, cells: {}, columnWidths: {}, rowHeights: {}, merges: [], charts: [] };
}
function address(col, row) {
  let letters = '';
  for (let n = col + 1; n > 0; n = Math.floor((n - 1) / 26)) letters = String.fromCharCode(65 + (n - 1) % 26) + letters;
  return letters + (row + 1);
}
function coordinates(value) {
  const match = /^([A-Z]+)([1-9]\d*)$/i.exec(value);
  if (!match) return null;
  const col = [...match[1].toUpperCase()].reduce((sum, char) => sum * 26 + char.charCodeAt(0) - 64, 0) - 1;
  const row = Number(match[2]) - 1;
  return col < 16384 && row < 1048576 ? { col, row } : null;
}
function bytes(value) {
  if (value instanceof Uint8Array) return value;
  if (value instanceof ArrayBuffer) return new Uint8Array(value);
  if (ArrayBuffer.isView(value)) return new Uint8Array(value.buffer, value.byteOffset, value.byteLength);
  return new Uint8Array(value);
}
function fileName(value) { return String(value || '통합 문서').replace(/\.(xlsx|xlsm|csv|tsv|sheet\.json|json)$/i, ''); }
function stringRaw(value) {
  const text = String(value);
  // An explicitly stored empty string is text, unlike a physically blank cell.
  // Collapsing it to raw:'' changes ISBLANK/ISTEXT and array results on reopen.
  return text === '' || /^[=']/.test(text) || numeric.test(text.trim()) || /^[+-]?(?:\d+(?:\.\d*)?|\.\d+)%$/.test(text.trim()) ||
    /^(TRUE|FALSE)$/i.test(text) || isErrorText(text) ? "'" + text : text;
}
function argb(color) {
  if (typeof color !== 'string') return undefined;
  let hex = color.replace(/^#/, '');
  if (/^[0-9a-f]{3}$/i.test(hex)) hex = [...hex].map(char => char + char).join('');
  return /^[0-9a-f]{6}$/i.test(hex) ? 'FF' + hex.toUpperCase() : undefined;
}
function readStyle(cell,rgb) {
  const result = {};
  const { font = {}, alignment = {}, fill = {}, numFmt } = cell;
  if (font.bold) result.bold = true;
  if (font.italic) result.italic = true;
  if (font.underline) result.underline = true;
  if (font.size) result.fontSize = font.size;
  if (font.name) result.fontFamily = font.name;
  if (rgb(font.color)) result.color = rgb(font.color);
  if (fill.type === 'pattern' && fill.pattern === 'solid' && rgb(fill.fgColor)) result.background = rgb(fill.fgColor);
  if (alignment.horizontal) result.align = alignment.horizontal;
  if (alignment.vertical) result.verticalAlign = alignment.vertical;
  if (alignment.wrapText) result.wrap = true;
  if (borderSides.some(side => cell.border?.[side]?.style)) {
    result.borders=Object.fromEntries(borderSides.map(side=>{const edge=cell.border[side];return [side,edge?.style?{style:borderStyles.includes(edge.style)?edge.style:'thin',color:rgb(edge.color)||'#8a8a8a'}:null];}));
  }
  if (numFmt) {
    result.format = formatKind(numFmt);
    result.numberFormat = numFmt;
  }
  return result;
}

function decodeText(data) {
  const utf16=data[0]===0xff&&data[1]===0xfe?'utf-16le':data[0]===0xfe&&data[1]===0xff?'utf-16be':null;
  if(utf16){
    try{return new TextDecoder(utf16,{fatal:true}).decode(data);}
    catch{throw Error('UTF-16 문자 인코딩이 손상되었습니다. 원본을 확인한 뒤 다시 열어 주세요.');}
  }
  try { return new TextDecoder('utf-8',{fatal:true}).decode(data); }
  catch {
    // WHATWG euc-kr includes Windows-949. Never save replacement characters
    // after an unsuccessful decode or reinterpret a damaged UTF-8 BOM file.
    if(!(data[0]===0xef&&data[1]===0xbb&&data[2]===0xbf)){
      try { return new TextDecoder('euc-kr',{fatal:true}).decode(data); } catch {}
    }
    throw Error('문자 인코딩을 확인할 수 없습니다. UTF-8 형식으로 저장한 뒤 다시 열어 주세요.');
  }
}
function parseDelimited(text, delimiter) {
  const rows = [];
  let row = [], field = '', quoted = false, cellCount = 0;
  for (let i = 0; i < text.length; i++) {
    const char = text[i];
    if (char === '"') {
      if (quoted && text[i + 1] === '"') { field += '"'; i++; }
      else if (quoted || field === '') quoted = !quoted;
      else field += char;
    } else if (!quoted && (char === delimiter || char === '\n' || char === '\r')) {
      row.push(field); field = '';
      if (++cellCount > MAX_CELLS) throw new Error('1,000,000개 이하의 셀이 있는 파일을 선택하세요.');
      if (char !== delimiter) {
        rows.push(row); row = [];
        if (char === '\r' && text[i + 1] === '\n') i++;
      }
    } else field += char;
  }
  if (quoted) throw new Error('CSV의 따옴표가 닫히지 않았습니다.');
  if (field !== '' || row.length) {
    if (++cellCount > MAX_CELLS) throw new Error('1,000,000개 이하의 셀이 있는 파일을 선택하세요.');
    row.push(field); rows.push(row);
  }
  return rows;
}
function readDelimited(data, filename, {onProgress=()=>{}}={}) {
  const text = decodeText(data);
  const delimiter = /\.tsv$/i.test(filename) ? '\t' : ',';
  const sheet = newSheet(fileName(filename).slice(0, 31) || 'Sheet1');
  const rows = parseDelimited(text, delimiter);
  rows.forEach((row,r)=>{if(r%10000===0)onProgress({phase:'rows',completed:r,total:rows.length});row.forEach((value,c)=>{
    if (!value) return;
    if (c >= 16384 || r >= 1048576) throw new Error('Excel의 최대 행 또는 열 수를 초과했습니다.');
    value=groupedNumber(value);
    // CSV has no type metadata. Keep leading-zero IDs as text, ordinary numbers as numbers.
    const raw = value.startsWith("'") ? value : /^[=+@\t\r]/.test(value)||/^-/.test(value)&&!numeric.test(value)||/^0\d+/.test(value)||longIntegerText(value) ? "'"+value : value;
    sheet.cells[address(c, r)] = { raw, style: {} };
  });});
  return { name: fileName(filename), activeSheetId: sheet.id, sheets: [sheet] };
}

// ExcelJS looks up legacy notes by specific relative filenames. Create aliases
// only for its reader. Preservation and macro handling keep the original parts.
async function excelJsInput(bytes,original){
  if(!Object.keys(original.files).some(name=>/comments?[^/]*\.xml$/i.test(name)))return bytes;
  let copy,seq=0;
  const aliases=new Map();
  for(const relPath of Object.keys(original.files).filter(name=>/^xl\/worksheets\/_rels\/[^/]+\.rels$/.test(name))){
    const source=await original.file(relPath).async('string');
    if(!source.includes('/comments'))continue;
    const doc=xml(source),sheet=relPath.replace('/_rels/','/').slice(0,-5);
    let changed=false;
    for(const rel of all(doc,'Relationship')){
      const type=rel.getAttribute('Type')||'',target=rel.getAttribute('Target')||'';
      if(!/\/(comments|vmlDrawing)$/.test(type)||rel.getAttribute('TargetMode')==='External')continue;
      const note=type.endsWith('/comments');
      if(note?/^\.\.\/comments\d+\.xml$/.test(target):/^\.\.\/drawings\/vmlDrawing\d+\.vml$/.test(target))continue;
      const part=resolvePart(sheet,target),file=original.file(part);
      if(!file)throw Error('메모 파일을 찾을 수 없습니다.');
      copy??=await JSZip.loadAsync(bytes);
      let alias=aliases.get(part);
      if(!alias){
        do{seq++;alias=note?'comments'+seq+'.xml':'drawings/vmlDrawing'+seq+'.vml';}while(copy.file('xl/'+alias));
        if(note){
          // ExcelJS only consumes rich-text runs, even for plain note text.
          const comments=xml(await file.async('string'));
          for(const t of all(comments,'t'))if(t.parentNode.localName==='text'){
            const run=comments.createElementNS(t.namespaceURI,'r');
            t.parentNode.replaceChild(run,t);run.appendChild(t);
          }
          copy.file('xl/'+alias,stringify(comments));
        }else copy.file('xl/'+alias,await file.async('uint8array'));
        aliases.set(part,alias);
      }
      rel.setAttribute('Target','../'+alias);changed=true;
    }
    if(changed)copy.file(relPath,stringify(doc));
  }
  return copy?copy.generateAsync({type:'uint8array'}):bytes;
}

/** Read XLSX/CSV/TSV bytes into the app's sparse workbook model. */
export async function readSpreadsheet(arrayBuffer, filename = '통합 문서.xlsx', {onProgress=()=>{}}={}) {
  const data = bytes(arrayBuffer);
  if (data.byteLength > 100 * 1024 * 1024) throw new Error('100 MB 이하의 파일을 선택하세요.');
  if (/\.(csv|tsv)$/i.test(filename)) return readDelimited(data, filename,{onProgress});
  if (!/\.xls[xm]$/i.test(filename)) throw new Error('XLSX, XLSM, CSV 또는 TSV 파일을 선택하세요.');
  onProgress({phase:'inspect'});let colorZip;
  try{colorZip=await JSZip.loadAsync(data);}catch(error){throw new Error('XLSX 파일을 읽을 수 없습니다. 암호화되었거나 손상된 파일인지 확인하세요.',{cause:error});}
  let expanded=0;
  // JSZip 3.10.2 exposes the central-directory size on its pinned compressed
  // entry. Check before ExcelJS inflates cell XML into its in-memory model.
  for(const file of Object.values(colorZip.files))if(!file.dir){const size=file._data?.uncompressedSize;if(!Number.isSafeInteger(size)||size<0)throw Error('XLSX 압축 정보를 읽을 수 없습니다.');expanded+=size;if(expanded>512*1024*1024)throw Error('압축 해제 후 512 MB 이하인 XLSX 파일을 선택하세요.');}
  onProgress({phase:'metadata'});const externalLinks=await readExternalLinks(colorZip),arrayMetadata=await readArrayMetadata(colorZip),preserved=await prepareWorksheetFeatures(colorZip,{onMetadataCell:arrayMetadata.collect});
  const styleModels=[],styleIndexes=new Map(),styleObjects=new WeakMap();
  const rememberStyle=(cell,baseline)=>{if(!Object.keys(cell.style||{}).length)return undefined;let index=styleObjects.get(cell.style);if(index!==undefined)return index;const key=JSON.stringify(cell.style);index=styleIndexes.get(key);if(index===undefined){index=styleModels.length;styleIndexes.set(key,index);styleModels.push({style:plainCopy(cell.style),baseline:plainCopy(baseline)});}styleObjects.set(cell.style,index);return index;};
  const book = new ExcelJS.Workbook();
  onProgress({phase:'decode'});try { await book.xlsx.load(await excelJsInput(preserved.data||data,colorZip)); }
  catch (error) { throw new Error('XLSX 파일을 읽을 수 없습니다. 암호화되었거나 손상된 파일인지 확인하세요.', { cause: error }); }
  const themeRel=(await readRelationships(colorZip,'xl/workbook.xml')).find(r=>r.type.endsWith('/theme')&&r.mode!=='External'),themeXML=await colorZip.file(themeRel?resolvePart('xl/workbook.xml',themeRel.target):'xl/theme/theme1.xml')?.async('string'),stylesXML=await colorZip.file('xl/styles.xml')?.async('string'),resolveColor=createColorResolver(themeXML,stylesXML);
  const normalStyle=await readDefaultStyleModel(ExcelJS.Workbook,stylesXML,themeXML),normalVisible={verticalAlign:'bottom',...readStyle(normalStyle,resolveColor)},normalIndex=rememberStyle({style:normalStyle},normalVisible);
  const digitWidth=normalDigitWidth(normalStyle.font);
  const dateOffset=book.properties.date1904?1462:0;
  let cellCount = 0;
  const sheets = book.worksheets.map((source,sheetIndex)=>{onProgress({phase:'cells',completed:sheetIndex,total:book.worksheets.length});
    const sheet = newSheet(source.name);
    const defaultHeight=source.properties?.defaultRowHeight*4/3;
    if(Number.isFinite(defaultHeight)&&defaultHeight>=1&&defaultHeight<=10000)sheet.defaultRowHeight=defaultHeight;
    const importCell = cell => {
      if (cell.isMerged && cell.master.address !== cell.address) return;
      if (++cellCount > MAX_CELLS) throw new Error('1,000,000개 이하의 셀이 있는 파일을 선택하세요.');
      const style = readStyle(cell,resolveColor);
      let raw = '';
      const value = cell.value;
      if (cell.formula) raw = '='+formulaForEditing(cell.formula);
      else if (value instanceof Date) { raw = String(Math.round((value.getTime()/DAY+25569-(value.getTime()<Date.UTC(1900,2,1)?1:0)-dateOffset)*1e8)/1e8); style.format = 'date'; }
      else if (typeof value === 'number') raw = String(value);
      else if (typeof value === 'boolean') raw = String(value).toUpperCase();
      else if (typeof value === 'string') raw = stringRaw(value);
      else if (value?.richText) raw = stringRaw(value.richText.map(run => run.text).join(''));
      else if (value?.text !== undefined) raw = stringRaw(value.text);
      else if (value?.error) raw = value.error;
      else if(preserved.emptyTextCells.get(source.name)?.has(cell.address))raw="'";
      const entry = { raw, style };
      if(preserved.normalCells.get(source.name)?.has(cell.address))entry.xlsxNormal=true;
      const originalStyle=rememberStyle(cell,style);if(originalStyle!==undefined)entry.xlsxStyle=originalStyle;
      if(value?.richText||value?.hyperlink)entry.xlsxValue={raw,value:plainCopy(value)};
      if(cell.formula&&(value?.shareType==='array'||/_xlfn\.|_xlws\./i.test(cell.formula)))entry.xlsxFormula={raw,formula:cell.formula,...(value?.shareType==='array'?{shareType:'array',ref:value.ref}:{})};
      if(cell.formula&&formulaHasExternalReferences('='+cell.formula)){entry.xlsxExternal={raw};entry.xlsxFormula||={raw,formula:cell.formula};}
      const metadata=arrayMetadata.cells.get(source.name)?.get(cell.address);
      if(metadata){entry.xlsxMetadata={raw,...(metadata.cm!==undefined?{cm:metadata.cm}:{}),...(metadata.vm!==undefined?{vm:metadata.vm}:{})};if(metadata.dynamic&&cell.formula)entry.xlsxFormula={raw,formula:cell.formula,shareType:'array',ref:metadata.ref||value?.ref||cell.address,dynamic:true};}
      if (typeof cell.note === 'string') entry.note = cell.note;
      else if (cell.note?.texts) entry.note = cell.note.texts.map(run => run.text).join('');
      if (cell.formula && (cell.result !== undefined||preserved.emptyFormulaStrings.get(source.name)?.has(cell.address))) { const result=cell.result??'';entry.cachedValue = result instanceof Date ? Math.round((result.getTime()/DAY+25569-dateOffset)*1e8)/1e8 : result?.error || result; entry.cachedFormula = raw;if(typeof entry.cachedValue==='string'&&/^#/.test(entry.cachedValue))entry.cachedError=!!result?.error; }
      if(entry.xlsxMetadata?.vm!==undefined&&cell.formula&&entry.cachedValue!==undefined)entry.xlsxMetadata.result={value:entry.cachedValue,error:entry.cachedError===true};
      sheet.cells[cell.address] = entry;
    };
    source.eachRow({ includeEmpty: false }, (row, rowNumber) => {
      if (row.height) sheet.rowHeights[rowNumber - 1] = row.height * 4 / 3;
      row.eachCell({ includeEmpty: false }, importCell);
    });
    // ExcelJS skips null-valued styled cells (and rows containing only those
    // cells) in eachRow/eachCell. Walk the sparse model to retain empty borders
    // and fills without expanding a sheet's potentially million-row extent.
    const sparseRows=source.model.rows||[];
    for (const row of sparseRows) for (const model of row.cells || []) {
      if (!sheet.cells[model.address] && Object.keys(model.style || {}).length) importCell(source.getCell(model.address));
    }
    for(const ref of preserved.normalCells.get(source.name)||[])if(!sheet.cells[ref])importCell(source.getCell(ref));
    for(const ref of preserved.emptyTextCells.get(source.name)||[])if(!sheet.cells[ref])importCell(source.getCell(ref));
    // Rows with only a custom height can be omitted by eachRow(includeEmpty:false).
    for (const row of sparseRows) {
      const r=row.number-1;
      if(row.height)sheet.rowHeights[r]=row.height*4/3;
      if(row.hidden){sheet.hiddenSizes||={rows:{},cols:{}};sheet.hiddenSizes.rows[r]=sheet.rowHeights[r]||sheet.defaultRowHeight||25;sheet.rowHeights[r]=0;}
    }
    const defaults={rows:{},columns:{}},protectionDefaults={rows:{},columns:{}};
    for(const number of preserved.styleRows.get(source.name)||[]){const row=source.getRow(number),model=row.style||{},id=Object.keys(model).length?rememberStyle({style:model},readStyle(model,resolveColor)):normalIndex;if(id!==undefined)defaults.rows[number-1]=id;if(model.protection)protectionDefaults.rows[number-1]=plainCopy(model.protection);}
    for(const column of source.columns||[])if(Object.keys(column.style||{}).length){const model=column.style,id=rememberStyle({style:model},readStyle(model,resolveColor));defaults.columns[column.number-1]=id;if(model.protection)protectionDefaults.columns[column.number-1]=plainCopy(model.protection);}
    if(Object.keys(defaults.rows).length||Object.keys(defaults.columns).length)sheet.xlsxStyleDefaults=defaults;
    if(Object.keys(protectionDefaults.rows).length||Object.keys(protectionDefaults.columns).length)sheet.xlsxProtectionDefaults=protectionDefaults;
    for (const column of source.columns || []) if (column.width) sheet.columnWidths[column.number - 1] = Math.round(column.width * digitWidth + 5);
    for(const column of source.columns||[])if(column.hidden){sheet.hiddenSizes||={rows:{},cols:{}};sheet.hiddenSizes.cols[column.number-1]=sheet.columnWidths[column.number-1]||90;sheet.columnWidths[column.number-1]=0;}
    const view=source.views?.find(v=>v.state==='frozen');if(view)sheet.freeze={rows:view.ySplit||0,cols:view.xSplit||0};
    importConditional(source,sheet,resolveColor,preserved.features.get(source.name)?.conditionalFormatting);
    if(preserved.features.get(source.name)?.conditionalExtensions?.length)sheet.unsupportedConditionalCount||=preserved.features.get(source.name).conditionalExtensions.length;
    const features=preserved.features.get(source.name);if(features){for(const [ref,tip] of Object.entries(features.hyperlinkTips||{}))if(sheet.cells[ref]?.xlsxValue?.value?.hyperlink)sheet.cells[ref].xlsxValue.value.tooltip=tip;delete features.hyperlinkTips;sheet.xlsxFeatures=features;if(!sheet.unsupportedConditionalCount)delete features.conditionalFormatting;if(!Object.keys(features).length)delete sheet.xlsxFeatures;}
    sheet.merges = [...(source.model.merges || [])];
    return sheet;
  });
  if (!sheets.length) sheets.push(newSheet());
  const activeIndex = book.views?.[0]?.activeTab || 0;
  const result = { name: fileName(filename), activeSheetId: sheets[activeIndex]?.id || sheets[0].id, sheets };
  if(book.properties.date1904)result.date1904=true;
  if(styleModels.length)result.xlsxStyles=styleModels;
  if(normalIndex!==undefined)result.xlsxDefaultStyle=normalIndex;
  const properties=documentProperties(book);if(Object.keys(properties).length)result.xlsxProperties=properties;
  if(preserved.colors)result.xlsxColors=preserved.colors;
  if(arrayMetadata.preserved)result.xlsxMetadata=arrayMetadata.preserved;
  if(externalLinks)result.xlsxExternalLinks=externalLinks;
  if(arrayMetadata.stale)result.referenceCachesValid=false;
  if(sheets.some(s=>s.unsupportedConditionalCount)&&preserved.dxfs.length)result.xlsxDxfs=preserved.dxfs;
  onProgress({phase:'features'});await restoreSheetKinds(colorZip,result,newSheet);
  await restoreWorksheetParts(data,result);
  await restoreTables(colorZip,result);
  await restoreFilterParts(data,result);
  await restoreChartParts(data,result);
  // Excel stores cached spill followers as ordinary value cells. Their raw
  // values must not obstruct recalculation of the imported dynamic anchor.
  const importedArrays=new Map();
  for(const s of result.sheets){
    const regions=[];for(const ref in s.cells){const cell=s.cells[ref];if(cell.xlsxFormula?.dynamic)regions.push({ref,...tableBounds(cell.xlsxFormula.ref||ref)});}
    if(regions.length)importedArrays.set(s.id,regions);
    if(!regions.length)continue;const arrays=storedArrayIndex(s,{regions});
    for(const ref in s.cells){const cell=s.cells[ref],p=coordinates(ref),array=p&&arrays.at({r:p.row,c:p.col});if(!array||array.ref===ref||cell.raw?.startsWith('='))continue;const scalar=toScalar(cell.raw);cell.cachedValue=scalar&&typeof scalar==='object'?scalar.error||'':scalar??'';cell.cachedError=!!(scalar&&typeof scalar==='object'&&scalar.error);cell.cachedFormula='';if(cell.xlsxMetadata){cell.xlsxMetadata.array=array.ref;cell.xlsxMetadata.result={value:cell.cachedValue,error:cell.cachedError};}cell.raw='';}
  }
  restoreTableFilterVisibility(result);
  for(const s of result.sheets)if(s.autoFilter&&!s.autoFilter.unsupported?.length)applyFilters(result,s);
  await restorePivotParts(data,result,{refresh:!/\.xlsm$/i.test(filename)});
  if(!/\.xlsm$/i.test(filename)&&importedArrays.size){
    const evaluate=createEvaluator(result,result.activeSheetId);
    for(const s of result.sheets){
      const imported=importedArrays.get(s.id)||[];
      if(!imported.length)continue;
      const current=evaluate.forSheet(s.id),retained=new Set(current.spills({includeBlocked:true}).filter(a=>a.cached).map(a=>a.ref));
      // A missing cached range or unsupported formula is kept conservatively.
      for(const a of imported)if(current.result(a.ref).error==='#NAME?')retained.add(a.ref);
      const index=storedArrayIndex(s,{regions:imported.filter(a=>!retained.has(a.ref))});
      for(const ref in s.cells){const cell=s.cells[ref],p=coordinates(ref),a=p&&index.at({r:p.row,c:p.col});if(!a||a.ref===ref||cell.raw!=='')continue;
        delete cell.cachedValue;delete cell.cachedFormula;delete cell.cachedError;
        if(!Object.keys(cell.style||{}).length&&Object.keys(cell).every(key=>['raw','style'].includes(key)))delete s.cells[ref];
      }
    }
  }
  const review=await readCompatibilityRisks(colorZip,filename);if(review)result.xlsxCompatibility=review;
  return /\.xlsm$/i.test(filename) ? attachNativeSource(result, data, filename) : result;
}

async function evaluator() {
  const caches = new WeakMap();
  const get=(workbook,sheetId)=>{
    if (!caches.has(workbook)) caches.set(workbook,createEvaluator(workbook,sheetId));
    return caches.get(workbook).forSheet(sheetId);
  },evaluate=(workbook,sheetId,addr)=>get(workbook,sheetId)(addr);evaluate.result=(workbook,sheetId,addr)=>get(workbook,sheetId).result(addr);evaluate.spills=(workbook,sheetId)=>get(workbook,sheetId).spills({includeBlocked:true});return evaluate;
}
function toScalar(raw) {
  if (typeof raw !== 'string') return raw ?? null;
  if (raw.startsWith("'")) return raw.slice(1);
  if (raw === '') return null;
  if (numeric.test(raw.trim()) && Number.isFinite(Number(raw))) return Number(raw);
  if (/^[+-]?(?:\d+(?:\.\d*)?|\.\d+)%$/.test(raw.trim())) return Number(raw.trim().slice(0, -1)) / 100;
  if (/^(TRUE|FALSE)$/i.test(raw)) return raw.toUpperCase() === 'TRUE';
  if (errors.has(raw)) return { error: raw };
  return raw;
}
function applyStyle(target, style = {},tableStyled=false) {
  if(!tableStyled)return applyStyle(target,{...style,fontFamily:style.fontFamily||'Calibri',fontSize:Number(style.fontSize)||11,bold:!!style.bold,italic:!!style.italic,underline:!!style.underline,verticalAlign:style.verticalAlign||'middle',wrap:!!style.wrap,border:style.border??false,format:style.format||'general'},true);
  const font={};for(const [key,field] of Object.entries({fontFamily:'name',fontSize:'size',bold:'bold',italic:'italic',underline:'underline'}))if(style[key]!==undefined)font[field]=style[key];
  if(argb(style.color))font.color={argb:argb(style.color)};if(Object.keys(font).length)target.font={...target.font,...font};
  if(Object.hasOwn(style,'background'))target.fill=argb(style.background)?{type:'pattern',pattern:'solid',fgColor:{argb:argb(style.background)}}:{type:'pattern',pattern:'none'};
  const alignment={};if(style.align!==undefined)alignment.horizontal=['left','center','right','fill','justify','centerContinuous','distributed'].includes(style.align)?style.align:undefined;
  if(style.verticalAlign!==undefined)alignment.vertical=style.verticalAlign;if(style.wrap!==undefined)alignment.wrapText=style.wrap;if(Object.keys(alignment).length)target.alignment={...target.alignment,...alignment};
  if(style.borders!==undefined||style.border!==undefined)target.border=Object.fromEntries(Object.entries(cellBorders(style)).map(([side,edge])=>[side,edge?{style:edge.style,color:{argb:'FF'+edge.color.slice(1).toUpperCase()}}:{}]));
  if(style.format!==undefined||style.numberFormat!==undefined||style.decimals!==undefined)target.numFmt=effectiveNumberFormat(style);
}
const same=(a,b)=>JSON.stringify(a)===JSON.stringify(b);
const fontFields={fontFamily:'name',fontSize:'size',bold:'bold',italic:'italic',underline:'underline',color:'color'};
function fontChanges(style,baseline,font){const changes={};for(const [key,field] of Object.entries(fontFields))if(!same(style[key],baseline[key]))changes[field]=font?.[field];return changes;}
function restoreCellStyle(target,cell,original){
  if(!original)return;const style=cell.style||{},baseline=original.baseline,generated=target.style,base=plainCopy(original.style);
  const changes=fontChanges(style,baseline,generated.font);if(Object.keys(changes).length)base.font={...base.font,...changes};
  if(!same(style.background,baseline.background))base.fill=generated.fill||{type:'pattern',pattern:'none'};
  for(const [key,field] of Object.entries({align:'horizontal',verticalAlign:'vertical',wrap:'wrapText'}))if(!same(style[key],baseline[key])){base.alignment||={};base.alignment[field]=generated.alignment?.[field];}
  if(!same(style.border,baseline.border)||!same(style.borders,baseline.borders))base.border={...base.border,...generated.border};
  if(['format','numberFormat','decimals'].some(key=>!same(style[key],baseline[key])))base.numFmt=generated.numFmt;
  target.style=base;
}
function safeSheetName(name, used) {
  const base = String(name || 'Sheet').replace(/[\\/*?:\[\]]/g, '_').replace(/^'|'$/g, '').slice(0, 31) || 'Sheet';
  let value = base;
  for (let suffix = 2; used.has(value.toLowerCase()); suffix++) value = base.slice(0, 31 - String(suffix).length - 1) + ' ' + suffix;
  used.add(value.toLowerCase());
  return value;
}
function cachedResult(evaluate, workbook, sheet, addr, cell,detailed=evaluate?.result,preserveOriginal=false) {
  let value,error,result;
  try {if(detailed){result=detailed(workbook,sheet.id,addr);value=result.value;error=result.error;}else{value=evaluate?.(workbook,sheet.id,addr);error=errors.has(value)?value:null;}} catch { /* Excel can recalculate an unsupported formula. */ }
  if (value === undefined || ['#NAME?','#ERROR!'].includes(error)){const original=preserveOriginal&&(workbook.xlsxExternalLinks||cell.xlsxFormula?.raw===cell.raw),stored=(!detailed||result?.cached)&&(workbook.referenceCachesValid!==false||original)&&(!cell.cachedFormula||cell.cachedFormula===cell.raw)&&cell.cachedValue!==undefined;if(stored){value=cell.cachedValue;error=cell.cachedError===false?null:errors.has(value)?value:null;}else if(error){value=error;}else value=undefined;}
  if (value === undefined || value === null) return undefined;
  if (typeof value === 'number') return Number.isFinite(value) ? value : { error: '#NUM!' };
  if (typeof value === 'boolean') return value;
  if (error&&errors.has(error)) return { error };
  return String(value);
}
function originalCachedResult(cell){
  const value=cell?.cachedValue;if(value===undefined||value===null)return undefined;
  return cell.cachedError&&errors.has(value)?{error:value}:value;
}

/** Export XLSX (all sheets) or CSV/TSV (the active sheet). */
export async function writeSpreadsheet(workbook, format = 'xlsx', options = {}) {
  const kind = String(format).toLowerCase().replace(/^\./, '');
  if (!workbook?.sheets?.length) throw new Error('통합 문서에 시트가 없습니다.');
  if (workbook.nativeSource && !options.allowMacroLoss) throw new Error('VBA 보존을 위해 XLSM 저장을 사용하세요. 일반 형식 변환에는 매크로 제외 확인이 필요합니다.');
  if (!['xlsx', 'csv', 'tsv'].includes(kind)) throw new Error('지원되지 않는 저장 형식입니다.');
  assertCompatibleExport(workbook,kind,options);
  if(kind==='xlsx'&&workbook.xlsxPivotArchive?.blockReason)throw Error(workbook.xlsxPivotArchive.blockReason);
  const evaluate = typeof options.evaluate === 'function' ? options.evaluate : await evaluator(),styleCache=new Map(),inheritanceCache=new Map();
  const detailed=typeof options.evaluateDetailed==='function'?options.evaluateDetailed:evaluate.result;
  const spillSessions=new WeakMap(),getSpills=options.spills||evaluate.spills||((snapshot,id)=>{if(!spillSessions.has(snapshot))spillSessions.set(snapshot,createEvaluator(snapshot,id));return spillSessions.get(snapshot).forSheet(id).spills({includeBlocked:true});});
  if (kind === 'csv' || kind === 'tsv') {
    const sheet = workbook.sheets.find(item => item.id === workbook.activeSheetId) || workbook.sheets[0];
    if(sheet.kind==='chart')throw Error('차트 전용 시트는 XLSX로 저장하세요.');
    let maxRow = -1, maxCol = -1;
    const arrays=storedArrayIndex(sheet,{regions:[...storedArrayIndex(sheet).regions,...getSpills(workbook,sheet.id).filter(a=>!a.blocked)]});for(const array of arrays.regions){maxRow=Math.max(maxRow,array.r2);maxCol=Math.max(maxCol,array.c2);}
    for (const [addr, cell] of Object.entries(sheet.cells)) {
      if (cell.raw === '' || cell.raw === undefined) continue;
      const coordinate = coordinates(addr);
      if (!coordinate) continue;
      maxRow = Math.max(maxRow, coordinate.row); maxCol = Math.max(maxCol, coordinate.col);
    }
    if ((maxRow + 1) * (maxCol + 1) > 2_000_000) throw new Error('CSV 범위가 너무 큽니다. XLSX로 저장하세요.');
    const delimiter = kind === 'tsv' ? '\t' : ',';
    const rows = [];
    for (let r = 0; r <= maxRow; r++) {
      const row = [];
      for (let c = 0; c <= maxCol; c++) {
        const addr = address(c, r), cell = sheet.cells[addr];
        let value = cell?.raw?.startsWith?.('=') ? cachedResult(evaluate, workbook, sheet, addr, cell,detailed) : arrays.at({r,c})?cachedResult(evaluate,workbook,sheet,addr,cell||{raw:''},detailed):toScalar(cell?.raw);
        const error=value&&typeof value==='object'&&value.error;if (value && typeof value === 'object') value = value.error || '';
        let text = value === undefined || value === null ? '' : String(value);
        // Prevent plain text beginning with a formula marker from becoming a formula when opened elsewhere.
        if (typeof value === 'string' && (/^[=+@\-\t\r]/.test(text)||!error&&isErrorText(value))) text = "'" + text;
        if (text.includes(delimiter) || /["\r\n]/.test(text)) text = '"' + text.replace(/"/g, '""') + '"';
        row.push(text);
      }
      rows.push(row.join(delimiter));
    }
    return { data: new TextEncoder().encode('\uFEFF' + rows.join('\r\n')), mime: kind === 'csv' ? 'text/csv;charset=utf-8' : 'text/tab-separated-values;charset=utf-8', extension: kind };
  }
  // Export a consistent snapshot: cached result cells and native pivot cache use the same source.
  if(workbook.sheets.some(s=>s.pivot)){workbook=cloneData(workbook);for(const s of workbook.sheets)if(s.pivot){if(s.pivot.sourceTableId){applyPivot(workbook,s,s.pivot);continue;}try{sourceData(workbook,s.pivot.sourceSheetId,s.pivot.sourceRange);}catch{delete s.pivot;continue;}applyPivot(workbook,s,s.pivot);}}
  // Check the final record count before ExcelJS allocates a large output
  // model. Spill results remain sparse in the editor but are real XLSX cells.
  const spillsBySheet=new Map(workbook.sheets.map(sheet=>[sheet.id,getSpills(workbook,sheet.id)]));
  let projected=workbook.sheets.reduce((n,s)=>n+Object.keys(s.cells).length,0);
  for(const sheet of workbook.sheets){
    const regions=[...storedArrayIndex(sheet).regions,...spillsBySheet.get(sheet.id).filter(a=>!a.blocked&&!a.cached)];
    if(!regions.length)continue;
    const index=storedArrayIndex(sheet,{regions});
    for(const a of regions)projected+=(a.r2-a.r1+1)*(a.c2-a.c1+1);
    for(const ref in sheet.cells){const p=coordinates(ref);if(p&&index.at({r:p.row,c:p.col}))projected--;}
    if(projected>MAX_CELLS)throw Error('배열 결과를 포함한 XLSX의 셀 수가 1,000,000개를 초과합니다.');
  }
  const book = new ExcelJS.Workbook();
  book.properties.date1904=workbook.date1904===true;
  const exportResolve=createColorResolver(workbook.chartTheme||'',workbook.xlsxColors?'<styleSheet>'+workbook.xlsxColors+'</styleSheet>':undefined);
  const digitWidth=normalDigitWidth(workbook.xlsxStyles?.[workbook.xlsxDefaultStyle]?.style?.font);
  for(const key of DOCUMENT_PROPERTY_FIELDS)if(workbook.xlsxProperties?.[key]!==undefined)book[key]=workbook.xlsxProperties[key];
  book.creator = workbook.xlsxProperties?.creator||'Sheet Studio';book.lastModifiedBy='Sheet Studio';
  book.created = workbook.xlsxProperties?.created?new Date(workbook.xlsxProperties.created):new Date(); book.modified = new Date();
  book.calcProperties.fullCalcOnLoad = true;
  const visibleSheet=sheet=>!sheet.state||sheet.state==='visible',active=workbook.sheets.find(sheet=>sheet.id===workbook.activeSheetId&&visibleSheet(sheet))||workbook.sheets.find(visibleSheet);
  book.views = [{ activeTab: Math.max(0, workbook.sheets.indexOf(active)), visibility: 'visible' }];
  const names = new Set(), exportNames = new Map();
  let exportedCount=workbook.sheets.reduce((n,s)=>n+Object.keys(s.cells).length,0);const dynamicArrays=new Map();
  for (const sheet of workbook.sheets) {
    const spills=spillsBySheet.get(sheet.id),dynamicByRef=new Map(spills.map(a=>[a.ref,a]));
    for(const ref in sheet.cells)if(sheet.cells[ref].raw?.startsWith('=')&&(sheet.cells[ref].xlsxFormula?.dynamic||formulaHasDynamicArrays(sheet.cells[ref].raw))&&!dynamicByRef.has(ref)){const p=coordinates(ref);dynamicByRef.set(ref,{ref,r1:p.row,r2:p.row,c1:p.col,c2:p.col,dynamic:true,scalar:true});}
    dynamicArrays.set(sheet.id,[...dynamicByRef.values()]);
    const target = book.addWorksheet(safeSheetName(sheet.name, names));
    target.properties.defaultColWidth=((sheet.defaultColumnWidth||90)-5)/digitWidth;
    target.properties.defaultRowHeight=(sheet.defaultRowHeight||25)*3/4;
    if(sheet.freeze?.rows||sheet.freeze?.cols)target.views=[{state:'frozen',xSplit:sheet.freeze.cols,ySplit:sheet.freeze.rows,topLeftCell:address(sheet.freeze.cols,sheet.freeze.rows),activeCell:'A1'}];
    exportNames.set(sheet.id,target.name);
    for(const [r,protection] of Object.entries(sheet.xlsxProtectionDefaults?.rows||{}))target.getRow(+r+1).protection=plainCopy(protection);
    for(const [c,protection] of Object.entries(sheet.xlsxProtectionDefaults?.columns||{}))target.getColumn(+c+1).protection=plainCopy(protection);
    const pageFilters=sheet.pivot?.filters.filter(f=>!sheet.pivot.rows.includes(f.field)&&!sheet.pivot.columns.includes(f.field))||[];
    for(const [c,id] of Object.entries(sheet.xlsxStyleDefaults?.columns||{}))target.getColumn(+c+1).style=plainCopy(workbook.xlsxStyles[id].style);
    for(const [r,id] of Object.entries(sheet.xlsxStyleDefaults?.rows||{})){const row=target.getRow(+r+1+(pageFilters.length?pageFilters.length+1:0));row.style=plainCopy(workbook.xlsxStyles[id].style);row.height=(sheet.rowHeights?.[r]||sheet.defaultRowHeight||25)*3/4;}
    const conditionalSheet=pageFilters.length?cloneData(sheet):sheet;if(pageFilters.length)for(let i=0;i<pageFilters.length+1;i++)shiftWorksheetFeatures(conditionalSheet,'r',0,1);exportConditional(target,conditionalSheet);
    pageFilters.forEach((f,i)=>{target.getCell(i+1,1).value=f.field;target.getCell(i+1,2).value=f.values.length===1?String(f.values[0]):'(여러 항목)';});
    const tableRanges=(sheet.tables||[]).map(table=>({...tableBounds(table.range),table}));
    for (const [addr, cell] of Object.entries(sheet.cells || {})) {
      if (!coordinates(addr)) continue;
      const pos=coordinates(addr), offset=pageFilters.length?pageFilters.length+1:0;
      const targetCell = target.getCell(offset?address(pos.col,pos.row+offset):addr);
      const contextTable=tableRanges.find(b=>pos.row>=b.r1&&pos.row<=b.r2&&pos.col>=b.c1&&pos.col<=b.c2)?.table;
      if (typeof cell.raw === 'string' && cell.raw.startsWith('=')) {
        const result = dynamicByRef.get(addr)?.cached?originalCachedResult(cell):cachedResult(evaluate, workbook, sheet, addr, cell,detailed,true);
        let formula=cell.raw;
        for(const pivot of workbook.sheets.filter(s=>s.pivot)){const pages=pivot.pivot.filters.filter(f=>!pivot.pivot.rows.includes(f.field)&&!pivot.pivot.columns.includes(f.field)).length;for(let i=0;i<(pages?pages+1:0);i++)formula=transformFormulaReferences(formula,{axis:'r',index:0,delta:1,targetSheet:pivot.name,ownerSheet:sheet.name});}
        const original=cell.xlsxFormula,keepOriginal=original?.raw===formula;
        const dynamic=dynamicByRef.get(addr),arrayRef=dynamic?(dynamic.blocked?addr:address(dynamic.c1,dynamic.r1)+':'+address(dynamic.c2,dynamic.r2)):original?.shareType==='array'?original.ref:null;
        targetCell.value = { formula: formulaForXlsx(keepOriginal?'='+original.formula:formula,original?.formula,contextTable).slice(1),...(arrayRef?{shareType:'array',ref:arrayRef}:{}), ...(result === undefined ? {} : { result }) };
      } else {
        const original=cell.xlsxValue;targetCell.value=original?.raw===cell.raw?plainCopy(original.value):toScalar(cell.raw);
        if(original?.value?.hyperlink&&typeof targetCell.value==='string'&&targetCell.value)targetCell.value={...plainCopy(original.value),text:targetCell.value};
      }
      const tableStyled=!!contextTable;
      const defaults=sheet.xlsxStyleDefaults,inheritKey=cell.xlsxStyle!==undefined||cell.xlsxNormal?'':String(defaults?.columns?.[pos.col]??'')+'/'+String(defaults?.rows?.[pos.row]??''),visible=worksheetCellStyle(workbook,sheet,pos.row,pos.col,{table:false});
      const autoPercent=typeof cell.raw==='string'&&/^[+-]?(?:\d+(?:\.\d*)?|\.\d+)%$/.test(cell.raw.trim())&&cell.style?.format===undefined&&visible.format==='percent'?effectiveNumberFormat(visible):'';
      const key=(tableStyled?'T:':'N:')+String(cell.xlsxStyle??'')+':'+inheritKey+':'+!!cell.xlsxNormal+':'+JSON.stringify(targetCell.protection||{})+':'+JSON.stringify(cell.style||{})+autoPercent,cachedStyle=styleCache.get(key);
      if(cachedStyle)targetCell.style=cachedStyle;
      else{
        let original=workbook.xlsxStyles?.[cell.xlsxStyle],exportStyle=cell.style||{},templates=original||cell.xlsxNormal?[]:inheritedStyles(workbook,sheet,pos.row,pos.col);
        if(templates.length){const cacheKey=sheet.id+':'+inheritKey;if(!inheritanceCache.has(cacheKey)){const style=Object.assign({},...templates.map(t=>t.style));inheritanceCache.set(cacheKey,{style,baseline:readStyle(style,exportResolve)});}original=inheritanceCache.get(cacheKey);exportStyle=visible;}
        else if(!original&&(!tableStyled||cell.xlsxNormal)){original=workbook.xlsxStyles?.[workbook.xlsxDefaultStyle];exportStyle=visible;}
        const implicit=!!workbook.xlsxStyles?.[workbook.xlsxDefaultStyle]&&cell.xlsxStyle===undefined&&!cell.xlsxNormal&&!templates.length&&!Object.keys(cell.style||{}).length;
        if(implicit)targetCell.style={};else {applyStyle(targetCell,exportStyle,tableStyled);restoreCellStyle(targetCell,{...cell,style:exportStyle},original);}
        if(cell.xlsxNormal)targetCell.style={...targetCell.style,alignment:{...targetCell.alignment,vertical:targetCell.alignment?.vertical||'bottom'}};
        if(autoPercent)targetCell.numFmt=autoPercent;if(styleCache.size<10000)styleCache.set(key,targetCell.style);
      }
      if(cell.xlsxProtection)targetCell.style={...targetCell.style,protection:plainCopy(cell.xlsxProtection)};
      if(cell.xlsxValue?.value?.richText&&cell.xlsxValue.raw===cell.raw){const original=workbook.xlsxStyles?.[cell.xlsxStyle],delta=fontChanges(cell.style||{},original?.baseline||{},targetCell.font);if(Object.keys(delta).length)targetCell.value={richText:targetCell.value.richText.map(run=>({...run,font:{...run.font,...delta}}))};}
      if (typeof cell.note === 'string') targetCell.note = cell.note;
    }
    for(const array of [...storedArrayIndex(sheet).regions,...spills.filter(a=>!a.blocked)]){const anchor=sheet.cells[array.ref];
      if((array.r2-array.r1+1)*(array.c2-array.c1+1)>MAX_CELLS)throw Error('배열 수식 결과가 1,000,000셀 계산 한도를 초과합니다.');
      for(let r=array.r1;r<=array.r2;r++)for(let c=array.c1;c<=array.c2;c++){
        const key=address(c,r);if(key===array.ref)continue;
        if(array.cached&&sheet.cells[key]?.cachedValue===undefined)continue;
        if(!sheet.cells[key]&&++exportedCount>MAX_CELLS)throw Error('배열 결과를 포함한 XLSX의 셀 수가 1,000,000개를 초과합니다.');
        const result=array.cached?{value:sheet.cells[key].cachedValue,error:sheet.cells[key].cachedError?sheet.cells[key].cachedValue:null}:detailed?.(workbook,sheet.id,key),value=result?result.value:evaluate(workbook,sheet.id,key),error=result?result.error:errors.has(value)?value:null;if(error==='#NAME?'&&anchor.xlsxFormula?.raw===anchor.raw)continue;
        const offset=pageFilters.length?pageFilters.length+1:0,cell=target.getCell(offset?address(c,r+offset):key);cell.value=error&&errors.has(error)?{error}:value===undefined||value===null?'':value;
      }
    }
    for (const [index, width] of Object.entries(sheet.columnWidths || {})) {
      if (/^\d+$/.test(index) && Number(index) < 16384 && Number.isFinite(Number(width))) target.getColumn(Number(index) + 1).width = Math.max(1, ((width===0?sheet.hiddenSizes?.cols?.[index]||90:Number(width)) - 5) / digitWidth);
    }
    for (const [index, height] of Object.entries(sheet.rowHeights || {})) {
      if (/^\d+$/.test(index) && Number(index) < 1048576 && Number.isFinite(Number(height))) target.getRow(Number(index) + 1+(pageFilters.length?pageFilters.length+1:0)).height = Math.max(1, (height===0?sheet.hiddenSizes?.rows?.[index]||sheet.defaultRowHeight||25:Number(height)) * 3 / 4);
    }
    for(const [c,width] of Object.entries(sheet.columnWidths||{}))if(width===0)target.getColumn(+c+1).hidden=true;
    for(const r of new Set([...(sheet.autoFilter?.hiddenRows||[]),...(sheet.tables||[]).flatMap(t=>t.filter?.hiddenRows||[])]))target.getRow(r+1+(pageFilters.length?pageFilters.length+1:0)).hidden=true;
    for(const [r,height] of Object.entries(sheet.rowHeights||{}))if(height===0)target.getRow(+r+1+(pageFilters.length?pageFilters.length+1:0)).hidden=true;
    for (const merge of sheet.merges || []) {
      if (typeof merge !== 'string' || !/^[A-Z]+\d+:[A-Z]+\d+$/i.test(merge)) continue;
      let shifted=merge;for(let i=0;i<(pageFilters.length?pageFilters.length+1:0);i++)shifted=transformFormulaReferences(shifted,{axis:'r',index:0,delta:1,targetSheet:sheet.name,ownerSheet:sheet.name});target.mergeCells(shifted);
    }
  }
  let normalProbe;
  if(workbook.xlsxDefaultStyle!==undefined){normalProbe='_SheetStudio_Normal';for(let n=2;book.getWorksheet(normalProbe);n++)normalProbe='_SheetStudio_Normal_'+n;const probe=book.addWorksheet(normalProbe);probe.getCell('A1').value=0;probe.getCell('A1').style=plainCopy(workbook.xlsxStyles[workbook.xlsxDefaultStyle].style);}
  const baseBytes=await applyDefaultStyleProbe(new Uint8Array(await book.xlsx.writeBuffer()),normalProbe),pivotBytes = await addPivotParts(baseBytes,workbook,exportNames);
  const data = await addWorksheetParts(await addFilterParts(await addChartParts(pivotBytes,workbook,exportNames),workbook,exportNames),workbook,exportNames);
  const metadataResult=(sheet,ref,array)=>{const cell=sheet.cells[ref],result=detailed?.(workbook,sheet.id,ref),output=array?.cached?originalCachedResult(cell):cell?.raw?.startsWith('=')?cachedResult(evaluate,workbook,sheet,ref,cell,detailed,true):result?.error?{error:result.error}:result?result.value:evaluate(workbook,sheet.id,ref);return {value:output&&typeof output==='object'?output.error:output??'',error:!!(output&&typeof output==='object'&&output.error)};};
  const withMetadata=await addArrayMetadata(await addExternalLinks(await addSheetKindParts(await addTableParts(await addPreservedFeatures(data,workbook,exportNames),workbook,exportNames),workbook,exportNames),workbook),workbook,exportNames,dynamicArrays,metadataResult);
  return {data:await normalizeXlsxFontOrder(await addNativePivotParts(withMetadata,workbook,exportNames)),mime:XLSX_MIME,extension:'xlsx'};
}
