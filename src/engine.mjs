import {validateExternalLinks} from './external-xlsx.mjs';
import {isErrorText,readErrorToken} from './cell-values.mjs';
import {validateStoredParts} from './xlsx-part-store.mjs';
import {validateSheetKind} from './sheet-kinds.mjs';
import {validateDrawings} from './xlsx-drawings.mjs';
import {wholeNodeEndpoint,wholeReferences} from './whole-references.mjs';
import {sparseFunction} from './sparse-functions.mjs';
import {storedArrayIndex} from './stored-arrays.mjs';
import {arrayFunction} from './array-functions.mjs';
import {validateArrayMetadata} from './array-xlsx.mjs';
import {mayReturnArray,referenceDimensions,ARRAY_SCALAR_FUNCTIONS,setCalculatedArrays,calculatedArrayRegions} from './calculated-arrays.mjs';
import {validateTables,filteredRowsForSheet,tableBounds} from './table-schema.mjs';
import {readStructuredToken,resolveStructuredReference,rewriteStructuredSelector,structuredParts,escapeColumn} from './table-references.mjs';
import {transformPreservedFeatures} from './xlsx-feature-transforms.mjs';
import {validatePreservedData,validatePreservedXML} from './xlsx-preservation-schema.mjs';
import {validateExtraSheetFeatures,validateDocumentProperties} from './worksheet-extra.mjs';
import {MAX_DOCUMENT_CELLS, MAX_DOCUMENT_TEXT_CHARS, MAX_FORMULA_CELLS} from './limits.mjs';
import {unwrap} from './clone.mjs';
import {validateBorders} from './borders.mjs';
import {validateFreeze,validateConditionalRules} from './worksheet-schema.mjs';
import {validateAutoFilter} from './filter-schema.mjs';
import {validateChart} from './chart-schema.mjs';
import {validatePivot} from './pivot-schema.mjs';
import {validateNativePivotArchive} from './native-pivots.mjs';
import {validateCompatibilityReview} from './file-compatibility.mjs';
import {createFunctionRuntime} from './function-runtime.mjs';
import {normalizeFunctionName,XLSX_FUTURE_FUNCTIONS} from './function-catalog.mjs';
import {numberFormatKind,effectiveNumberFormat,selectNumberSection,formatTextSection,formatNumericSection} from './number-formats.mjs';
export {numberFormatKind,numberFormatColor} from './number-formats.mjs';
/** A small, original spreadsheet evaluator. No JavaScript evaluation is used. */
const MAX_ROWS = 1048576;
const MAX_COLS = 16384;
const MAX_RANGE_CELLS = MAX_FORMULA_CELLS;
const MAX_STEPS = 8_000_000;
const MAX_DEPTH = 160;
const BLANK = Symbol('blank');
const DAY_MS = 86400000;
const externalEvaluators = new WeakMap();
const CACHE_SOURCE=Symbol('unsupported calculation source');
export function setExternalEvaluator(workbook, evaluator) { externalEvaluators.set(unwrap(workbook), evaluator); }

class FormulaError extends Error {
  constructor(code,cacheSource) { super(code); this.code = code;if(cacheSource)this.cacheSource=cacheSource; }
}
// Internal scheduling signals are not formula errors: IFERROR/ISERROR must not
// swallow them while an unfinished dependency is being calculated.
class PendingCell {
  constructor(sheet,ref){this.sheet=sheet;this.ref=ref;this.key=sheet.id+'!'+ref;}
}
class CalculationLimit {}
const fail = (code,cacheSource) => { throw new FormulaError(code,cacheSource); };
const validPosition = (r, c) => Number.isInteger(r) && Number.isInteger(c) && r >= 0 && c >= 0 && r < MAX_ROWS && c < MAX_COLS;
const isRef = value => value && value.kind === 'reference';
const isRange = value => value && value.kind === 'range';
const scalar = value => {
  if (isRef(value)) return value.value;
  if (isRange(value)) return value.values.length === 1 ? value.values[0] : fail('#VALUE!');
  return value;
};
const checked = value => {
  value = scalar(value);
  if (value instanceof FormulaError) throw value;
  return value;
};
const numeric = value => {
  value = checked(value);
  if (value === BLANK) return 0;
  if (typeof value === 'boolean') return Number(value);
  if (typeof value === 'number') return finite(value);
  if (typeof value === 'string' && value.trim() !== '' && /^[+-]?(?:\d+(?:\.\d*)?|\.\d+)(?:e[+-]?\d+)?$/i.test(value.trim())) return finite(Number(value));
  return fail('#VALUE!');
};
const finite = value => Number.isFinite(value) ? value : fail('#NUM!');
const textual = value => {
  value = checked(value);
  if (value === BLANK) return '';
  if (typeof value === 'boolean') return value ? 'TRUE' : 'FALSE';
  return String(value);
};
const logical = value => {
  value = checked(value);
  if (value === BLANK) return false;
  if (typeof value === 'boolean') return value;
  if (typeof value === 'number') return value !== 0;
  if (/^true$/i.test(value)) return true;
  if (/^false$/i.test(value)) return false;
  return fail('#VALUE!');
};

export function colName(index) {
  if (!Number.isInteger(index) || index < 0 || index >= MAX_COLS) return '';
  let value = index + 1, name = '';
  while (value) { name = String.fromCharCode(65 + (value - 1) % 26) + name; value = Math.floor((value - 1) / 26); }
  return name;
}

export function colIndex(label) {
  if (typeof label !== 'string' || !/^[A-Za-z]{1,3}$/.test(label)) return -1;
  let result = 0;
  for (const char of label.toUpperCase()) result = result * 26 + char.charCodeAt(0) - 64;
  return result <= MAX_COLS ? result - 1 : -1;
}

export function parseAddress(value) {
  if (typeof value !== 'string') return null;
  const match = /^\$?([A-Za-z]{1,3})\$?([1-9]\d*)$/.exec(value);
  if (!match) return null;
  const r = Number(match[2]) - 1, c = colIndex(match[1]);
  return validPosition(r, c) ? { r, c } : null;
}

export function address(r, c) { return validPosition(r, c) ? `${colName(c)}${r + 1}` : '#REF!'; }

export function createWorkbook() {
  return {
    name: '통합 문서1', activeSheetId: 'sheet-1',
    sheets: [{ id: 'sheet-1', name: 'Sheet1', cells: {}, columnWidths: {}, rowHeights: {}, merges: [], charts: [] }],
  };
}

function tokenize(input) {
  if (input.length > 32768) fail('#VALUE!');
  const tokens = [];
  let at = 0;
  const push = (type, value, start, end) => {
    tokens.push({ type, value, start, end });
    if (tokens.length > 10000) fail('#VALUE!');
  };
  while (at < input.length) {
    const start = at, ch = input[at];
    if (/\s/.test(ch)) { at++; continue; }
    if (ch === '"' || ch === "'") {
      const quote = ch;
      let value = '', closed = false;
      at++;
      while (at < input.length) {
        if (input[at] === quote) {
          if (input[at + 1] === quote) { value += quote; at += 2; }
          else { at++; closed = true; break; }
        } else value += input[at++];
      }
      if (!closed) fail('#VALUE!');
      push(quote === '"' ? 'string' : 'sheet', value, start, at);
      continue;
    }
    if(ch==='['){const token=readStructuredToken(input,at);if(!token)fail('#VALUE!');push('structured',token.value,start,token.end);at=token.end;continue;}
    const rest = input.slice(at);
    const error=readErrorToken(rest);
    if(error){at+=error.length;push('error',error,start,at);continue;}
    const sheetName=/^[\p{L}\p{N}_.$\\]+(?=!)/u.exec(rest);
    if(sheetName){at+=sheetName[0].length;push('word',sheetName[0],start,at);continue;}
    const number = /^(?:\d+(?:\.\d*)?|\.\d+)(?:[eE][+-]?\d+)?/.exec(rest);
    if (number) { at += number[0].length; push('number', Number(number[0]), start, at); continue; }
    const word = /^[\p{L}_$\\][\p{L}\p{N}_.$\\]*/u.exec(rest);
    if (word) { at += word[0].length; push('word', word[0], start, at); continue; }
    const comparison = /^(<>|<=|>=)/.exec(rest);
    if (comparison) { at += 2; push('op', comparison[0], start, at); continue; }
    if ('+-*/^&%=<>():,;!{}#@'.includes(ch)) { at++; push('op', ch, start, at); continue; }
    fail('#VALUE!');
  }
  tokens.push({ type: 'end', value: '', start: at, end: at });
  return tokens;
}

class Parser {
  constructor(formula) { this.tokens = tokenize(formula.replace(/^=/, '')); this.at = 0; this.depth = 0; }
  peek(value) { return this.tokens[this.at].type === 'op' && this.tokens[this.at].value === value; }
  accept(value) { if (this.peek(value)) { this.at++; return true; } return false; }
  expect(value) { if (!this.accept(value)) fail('#VALUE!'); }
  parse() {
    const result = this.expression();
    if (this.tokens[this.at].type !== 'end') fail('#VALUE!');
    return result;
  }
  expression() {
    if (++this.depth > MAX_DEPTH) fail('#VALUE!');
    let node = this.concat();
    while (['=', '<>', '<', '>', '<=', '>='].includes(this.tokens[this.at].value)) {
      const op = this.tokens[this.at++].value;
      node = { type: 'binary', op, left: node, right: this.concat() };
    }
    this.depth--;
    return node;
  }
  concat() {
    let node = this.sum();
    while (this.accept('&')) node = { type: 'binary', op: '&', left: node, right: this.sum() };
    return node;
  }
  sum() {
    let node = this.product();
    while (['+', '-'].includes(this.tokens[this.at].value)) {
      const op = this.tokens[this.at++].value;
      node = { type: 'binary', op, left: node, right: this.product() };
    }
    return node;
  }
  product() {
    let node = this.power();
    while (['*', '/'].includes(this.tokens[this.at].value)) {
      const op = this.tokens[this.at++].value;
      node = { type: 'binary', op, left: node, right: this.power() };
    }
    return node;
  }
  power() {
    let node = this.unary();
    while (this.accept('^')) node = { type: 'binary', op: '^', left: node, right: this.unary() };
    return node;
  }
  unary() {
    const ops = [];
    while (this.peek('+') || this.peek('-') || this.peek('@')) {
      ops.push(this.tokens[this.at++]);
      if (ops.length > MAX_DEPTH) fail('#VALUE!');
    }
    let node = this.referenceExpression();
    while (this.accept('%')) node = { type: 'unary', op: '%', node };
    for (let i = ops.length - 1; i >= 0; i--) node = { type: ops[i].value==='@'?'implicit':'unary', op: ops[i].value, node,sourceStart:ops[i].start,sourceEnd:node.sourceEnd };
    return node;
  }
  referenceRange(){
    const atom=()=>{const start=this.tokens[this.at].start;let node=this.primary();node.sourceStart=start;node.sourceEnd=this.tokens[this.at-1].end;if(this.accept('#'))node={type:'spill',node,sourceStart:start,sourceEnd:this.tokens[this.at-1].end};return node;};
    let node=atom();
    while(this.accept(':')){const start=node.sourceStart,right=atom(),a=wholeNodeEndpoint(node),b=wholeNodeEndpoint(right);if(a?.axis&&a.axis===b?.axis){if(a.index>=a.limit||b.index>=b.limit)fail('#REF!');if(a.sheet&&b.sheet&&a.sheet.toLocaleLowerCase()!==b.sheet.toLocaleLowerCase())fail('#REF!');node={type:'whole',axis:a.axis,start:a.index,end:b.index,sheet:a.sheet||b.sheet};}else{if(node.sheet&&right.type==='ref'&&!right.sheet)right.sheet=node.sheet;node={type:'referenceOp',op:':',left:node,right};}node.sourceStart=start;node.sourceEnd=right.sourceEnd;}
    return node;
  }
  referenceExpression() {
    let node=this.referenceRange();
    while(true){
      const previous=this.tokens[this.at-1],next=this.tokens[this.at];
      if((['word','sheet','error','structured'].includes(next.type)||this.peek('('))&&next.start>previous.end){const right=this.referenceRange();node={type:'referenceOp',op:' ',left:node,right,sourceStart:node.sourceStart,sourceEnd:right.sourceEnd};continue;}
      return node;
    }
  }
  primary() {
    if (this.accept('(')) { let value=this.expression();while(this.accept(','))value={type:'referenceOp',op:',',left:value,right:this.expression()};this.expect(')');return value; }
    if (this.accept('{')) {
      const values=[],widths=[];let width=0;
      const constant=node=>node.type==='literal'||node.type==='error'||node.type==='unary'&&constant(node.node);
      do {
        const node=this.expression();if(!constant(node))fail('#VALUE!');values.push(node);width++;
        if(this.accept(','))continue;
        widths.push(width);width=0;
        if(this.accept(';'))continue;
        this.expect('}');break;
      } while(values.length<MAX_RANGE_CELLS);
      if(widths.some(n=>n!==widths[0])||!widths.length)fail('#VALUE!');
      return {type:'array',values,rows:widths.length,cols:widths[0]};
    }
    const token = this.tokens[this.at++];
    if (token.type === 'number' || token.type === 'string') return { type: 'literal', value: token.value };
    if (token.type === 'error') return { type: 'error', value: token.value };
    if(token.type==='structured')return {type:'structured',selector:token.value};
    if (token.type !== 'word' && token.type !== 'sheet') fail('#VALUE!');
    if (token.type === 'word' && this.accept('(')) {
      const args = [],argsStart=this.tokens[this.at-1].end;
      if (!this.accept(')')) {
        do {
          args.push(this.peek(',') || this.peek(';') || this.peek(')') ? { type: 'literal', value: 0, omitted:true } : this.expression());
        } while (this.accept(',') || this.accept(';'));
        this.expect(')');
      }
      return { type: 'call', name: token.value.toUpperCase(), args,argsStart,argsEnd:this.tokens[this.at-1].start };
    }
    let sheet = null, reference = token.value;
    if (this.accept('!')) {
      sheet = reference;
      const ref = this.tokens[this.at++];
      if (ref.type === 'error') return { type: 'error', value: ref.value };
      if(ref.type==='number')return {type:'axisEndpoint',value:ref.value,sheet};
      if (ref.type !== 'word') fail('#REF!');
      reference = ref.value;
    } else if (token.type === 'sheet') fail('#NAME?');
    if (!sheet && /^(true|false)$/i.test(reference)) return { type: 'literal', value: /^true$/i.test(reference) };
    if(this.tokens[this.at].type==='structured')return {type:'structured',tableName:reference,sheet,selector:this.tokens[this.at++].value};
    const pos = parseAddress(reference);
    if (!pos) {
      return {type:'name',name:reference,sheet};
    }
    const first = { type: 'ref', sheet, pos };
    return first;
  }
}

function context(workbook, sheetId) {
  const sheet = workbook?.sheets?.find(item => item.id === sheetId);
  if (!sheet) fail('#REF!');
  const dateOffset=workbook.date1904?1462:0;
  const calendar={dateSerial:(...args)=>dateSerial(...args)-dateOffset,serialParts:value=>serialParts(numeric(value)+dateOffset)};
  const runtime=dateOffset?createFunctionRuntime({...functionHelpers,...calendar,dateOffset,
    criterion:(value,options)=>criterion(value,{...options,dateOffset}),
    formatValue:(value,style)=>formatValue(value,style,workbook),
  }):extendedFunction;
  return { workbook, sheet, dateOffset, calendar, runtime, position:{r:0,c:0}, active: new Set(), cache: new Map(), steps: 0, depth: 0 };
}
function step(ctx) { if (++ctx.steps > MAX_STEPS) throw new CalculationLimit(); }
function resolveSheet(ctx, name) {
  if (!name) return ctx.sheet;
  return ctx.workbook.sheets.find(sheet => sheet.name.toLowerCase() === name.toLowerCase()) || fail('#REF!');
}
const localName=name=>String(name).replace(/^_xlpm\./i,'').toLocaleLowerCase();
function localBinding(node,ctx){if(node.sheet)return null;const key=localName(node.name);for(let scope=ctx.locals;scope;scope=scope.parent)if(scope.name===key)return scope;return null;}
function withNamedNode(node,ctx,callback){
  const binding=localBinding(node,ctx);if(binding){const previous=ctx.locals;ctx.locals=binding.parent;try{return callback(binding.node);}finally{ctx.locals=previous;}}
  const scope=resolveSheet(ctx,node.sheet),names=ctx.workbook.chartNames||[],key=node.name.toLocaleLowerCase();
  const named=names.find(n=>n.sheetId===scope.id&&n.name.toLocaleLowerCase()===key)||names.find(n=>!n.sheetId&&n.name.toLocaleLowerCase()===key);
  if(!named){if(ctx.workbook.sheets.some(s=>s.tables?.some(t=>t.name.toLocaleLowerCase()===key)))return callback({type:'structured',tableName:node.name,sheet:node.sheet,selector:'[#Data]'});fail(/^\$?[A-Za-z]+\$?\d+$/.test(node.name)?'#REF!':'#NAME?');}
  const id=(named.sheetId||'')+'!'+key,active=ctx.namedActive??=new Set();if(active.has(id))fail('#CYCLE!');if(active.size>=MAX_DEPTH)fail('#NUM!');
  const frame=ctx.frame??ctx,cache=frame.namedAsts??=new Map();let definition=cache.get(id);
  if(!definition){
    const formula=String(named.formula).replace(/^=/,''),tokens=tokenize(formula);
    // Imported relative names have no trustworthy definition origin in our
    // model. Preserve them, but do not silently calculate from the wrong cell.
    if(tokens.some((t,i)=>t.type==='word'&&parseAddress(t.value)&&!['(','!'].includes(tokens[i+1]?.value)&&!/^\$[A-Za-z]+\$\d+$/.test(t.value))||wholeReferences(tokens).some(r=>!r.first.locked||!r.last.locked))fail('#NAME?','unsupported');
    definition=new Parser(formula).parse();cache.set(id,definition);
  }
  active.add(id);const previous=ctx.sheet,locals=ctx.locals;ctx.locals=null;if(named.sheetId)ctx.sheet=scope;
  try{return callback(definition);}finally{ctx.sheet=previous;ctx.locals=locals;active.delete(id);}
}
function literal(raw) {
  if (raw === undefined || raw === null || raw === '') return BLANK;
  if (typeof raw !== 'string') raw = String(raw);
  if (raw.startsWith("'")) return raw.slice(1);
  if (/^true$/i.test(raw)) return true;
  if (/^false$/i.test(raw)) return false;
  if (/^[+-]?(?:\d+(?:\.\d*)?|\.\d+)(?:[eE][+-]?\d+)?$/.test(raw.trim())) return finite(Number(raw));
  if (/^[+-]?(?:\d+(?:\.\d*)?|\.\d+)%$/.test(raw.trim())) return finite(Number(raw.trim().slice(0, -1)) / 100);
  if(isErrorText(raw))return new FormulaError(raw);
  return raw;
}
function arraysFor(ctx,sheet){const indexes=ctx.storedArrays??=new Map();if(!indexes.has(sheet.id))indexes.set(sheet.id,storedArrayIndex(sheet));return indexes.get(sheet.id);}
function staticReferenceShape(ctx,node,sheet,position,active=new Set()){
  const known=referenceDimensions(node);if(known)return known;if(!node)return null;
  if(node.type==='structured'){
    const ref=resolveStructuredReference(ctx.workbook,sheet,position,node.tableName,node.selector,node.sheet);return ref.error?{rows:1,cols:1}:ref.areas?null:{rows:ref.rows,cols:ref.cols};
  }
  if(node.type==='name'){
    const owner=node.sheet?ctx.workbook.sheets.find(s=>s.name.toLocaleLowerCase()===node.sheet.toLocaleLowerCase()):sheet;if(!owner)return {rows:1,cols:1};
    const name=node.name.toLocaleLowerCase(),names=ctx.workbook.chartNames||[],definition=names.find(n=>n.sheetId===owner.id&&n.name.toLocaleLowerCase()===name)||names.find(n=>!n.sheetId&&n.name.toLocaleLowerCase()===name);
    if(!definition){const table=ctx.workbook.sheets.some(s=>s.tables?.some(t=>t.name.toLocaleLowerCase()===name));return table?staticReferenceShape(ctx,{type:'structured',tableName:node.name,selector:'[#Data]',sheet:node.sheet},sheet,position,active):{rows:1,cols:1};}
    const key=(definition.sheetId||'')+'!'+name;if(active.has(key))return null;active.add(key);
    try{const cache=ctx.staticNameAsts??=new Map();if(!cache.has(key))cache.set(key,new Parser(definition.formula).parse());const ast=cache.get(key),scope=definition.sheetId?owner:sheet,resolve=child=>staticReferenceShape(ctx,child,scope,position,active);return resolve(ast)||(!mayReturnArray(ast,resolve)?{rows:1,cols:1}:null);}catch{return null;}finally{active.delete(key);}
  }
  return null;
}
function spillState(ctx){
  if(ctx.spills)return ctx.spills;
  const state={anchors:new Map(),bySheet:new Map(),indices:new Map(),candidates:[],candidateByKey:new Map(),count:0};
  for(const sheet of ctx.workbook.sheets){
    const candidates=[];
    for(const ref in sheet.cells){
      const cell=sheet.cells[ref];if(!cell.raw?.startsWith('=')||cell.xlsxFormula?.shareType==='array'&&!cell.xlsxFormula.dynamic)continue;
      let node;try{node=new Parser(cell.raw).parse();}catch{continue;}
      if(cell.xlsxFormula?.dynamic||mayReturnArray(node,child=>staticReferenceShape(ctx,child,sheet,parseAddress(ref)))){const candidate={sheet,ref,pos:parseAddress(ref),node,key:sheet.id+'!'+ref};candidates.push(candidate);state.candidateByKey.set(candidate.key,candidate);}
    }
    candidates.sort((a,b)=>a.pos.r-b.pos.r||a.pos.c-b.pos.c);
    state.candidates.push(...candidates);
  }
  ctx.spills=state;return state;
}
function spillIndex(ctx,sheet){
  const state=spillState(ctx);if(!state.indices.has(sheet.id))state.indices.set(sheet.id,storedArrayIndex(sheet,{regions:state.bySheet.get(sheet.id)||[]}));return state.indices.get(sheet.id);
}
function currentSpill(ctx,sheet,position){
  let found=spillIndex(ctx,sheet).at(position);if(found||ctx.spillsPrepared)return found;
  // A dependency can read a spill's empty follower before its anchor has been
  // visited. Let the iterative cell scheduler calculate that anchor first.
  for(const candidate of spillState(ctx).candidates){
    if(candidate.sheet!==sheet||candidate.pos.r>position.r||candidate.pos.c>position.c||ctx.cache.has(candidate.key)||ctx.active.has(candidate.key)||ctx.waiting?.has(candidate.key))continue;
    readCell(ctx,sheet,candidate.ref);found=spillIndex(ctx,sheet).at(position);if(found)return found;
  }
  return null;
}
function rememberRead(ctx,sheet,top,left,rows=1,cols=1){
  if(!ctx.frame?.key)return;
  const areas=ctx.frame.readAreas??=new Map();areas.set([sheet.id,top,left,rows,cols].join(':'),{sheetId:sheet.id,r1:top,r2:top+rows-1,c1:left,c2:left+cols-1});
}
const intersects=(a,b)=>a.r1<=b.r2&&a.r2>=b.r1&&a.c1<=b.c2&&a.c2>=b.c1;
function readsOwnSpill(ctx,region){
  const pending=[ctx.frame],seen=new Set();
  while(pending.length){const frame=pending.pop();if(!frame)continue;
    if([...frame.readAreas?.values()||[]].some(a=>a.sheetId===region.sheetId&&intersects(a,region)))return true;
    for(const key of frame.dependencies||[]){if(seen.has(key))continue;seen.add(key);pending.push(ctx.dependencies?.get(key));}
  }
  return false;
}
function registerSpill(ctx,sheet,ref,position,result){
  const state=spillState(ctx),key=sheet.id+'!'+ref,region={ref,sheetId:sheet.id,raw:sheet.cells[ref].raw,dynamic:true,r1:position.r,r2:position.r+result.rows-1,c1:position.c,c2:position.c+result.cols-1};
  const reject=(code,reason,obstruction)=>{state.anchors.set(key,{...region,blocked:true,error:code,reason,...(obstruction?{obstruction}:{})});fail(code);};
  if(!validPosition(region.r2,region.c2))reject('#SPILL!','edge');
  if(state.count+result.values.length>MAX_FORMULA_CELLS)reject('#SPILL!','capacity');
  if((state.bySheet.get(sheet.id)||[]).length>=10000)reject('#SPILL!','anchors');
  if((sheet.merges||[]).some(m=>intersects(tableBounds(m),region)))reject('#SPILL!','merge');
  if(result.values.length>1&&(sheet.tables||[]).some(t=>intersects(tableBounds(t.range),region)))reject('#SPILL!','table');
  if(arraysFor(ctx,sheet).regions.some(a=>intersects(a,region)))reject('#SPILL!','array');
  if((state.bySheet.get(sheet.id)||[]).some(a=>intersects(a,region)))reject('#SPILL!','spill');
  for(let r=region.r1;r<=region.r2;r++)for(let c=region.c1;c<=region.c2;c++){
    const target=address(r,c);if(target!==ref&&sheet.cells[target]?.raw)reject('#SPILL!','occupied',target);
  }
  if(readsOwnSpill(ctx,region))reject('#CYCLE!','cycle');
  const stored={...region,result,...(result.cached?{cached:true,stale:ctx.workbook.referenceCachesValid===false}:{})};state.anchors.set(key,stored);state.count+=result.values.length;
  if(!state.bySheet.has(sheet.id))state.bySheet.set(sheet.id,[]);state.bySheet.get(sheet.id).push(stored);state.indices.delete(sheet.id);
  return result.values[0];
}
function preserveUnsupportedSpill(ctx,sheet,ref,position,error){
  const cell=sheet.cells[ref],definition=cell.xlsxFormula;
  if(error.code!=='#NAME?'||!error.cacheSource||!definition?.dynamic||definition.raw!==cell.raw)return;
  const bounds=tableBounds(definition.ref||ref);if(!bounds)return;
  const rows=bounds.r2-bounds.r1+1,cols=bounds.c2-bounds.c1+1;if(rows*cols>MAX_FORMULA_CELLS)return;
  const values=[];
  for(let r=bounds.r1;r<=bounds.r2;r++)for(let c=bounds.c1;c<=bounds.c2;c++){
    const saved=sheet.cells[address(r,c)],value=saved?.cachedValue;
    values.push(value===undefined?new FormulaError('#NAME?'):saved.cachedError?new FormulaError(value):value);
  }
  registerSpill(ctx,sheet,ref,position,{kind:'range',rows,cols,values,cached:true});
}
function prepareSpills(ctx){
  if(ctx.spillsPrepared||externalEvaluators.has(unwrap(ctx.workbook)))return;
  const state=spillState(ctx);ctx.steps=0;
  for(const candidate of state.candidates){ctx.steps=0;try{runCalculation(ctx,()=>readCell(ctx,candidate.sheet,candidate.ref));}catch(error){if(!(error instanceof CalculationLimit))throw error;ctx.cache.set(candidate.key,new FormulaError('#NUM!'));}}
  ctx.spillsPrepared=true;
  for(const sheet of ctx.workbook.sheets)setCalculatedArrays(sheet,[...state.anchors.values()].filter(a=>a.sheetId===sheet.id).map(({result,...region})=>region));
}
function spilledRange(ctx,node,evaluate){
  const ref=referenceMetadata(node,ctx,evaluate);if(!ref.sheet||ref.rows!==1||ref.cols!==1)fail('#REF!');
  const anchor=address(ref.top,ref.left),value=readCell(ctx,ref.sheet,anchor),external=externalEvaluators.get(unwrap(ctx.workbook));
  if(external){const region=calculatedArrayRegions(ref.sheet).find(a=>a.ref===anchor);if(!region){checked(value);fail('#REF!');}return getRange(ctx,ref.sheet,region.r1,region.c1,region.r2-region.r1+1,region.c2-region.c1+1);}
  const spill=spillState(ctx).anchors.get(ref.sheet.id+'!'+anchor);if(!spill||spill.blocked){checked(value);fail('#REF!');}
  if(spill.stale)fail('#NAME?');
  rememberRead(ctx,ref.sheet,spill.r1,spill.c1,spill.result.rows,spill.result.cols);
  return {...spill.result,sheet:ref.sheet,top:spill.r1,left:spill.c1};
}
const nestedSubtotal=raw=>/^\s*=\s*(?:_xlfn\.)?(?:SUBTOTAL|AGGREGATE)\s*\(/i.test(raw);
function readCell(ctx, sheet, ref) {
  step(ctx);
  const pos = parseAddress(ref);
  if (!pos) return new FormulaError('#REF!');
  ref = address(pos.r, pos.c);
  const external=externalEvaluators.get(unwrap(ctx.workbook));let array=null;
  if(external?.isComputed?.(sheet.id,ref)){const result=external.result?external.result(sheet.id,ref):{value:external(sheet.id,ref)};return result.error?new FormulaError(result.error):result.value;}
  if(!external){array=arraysFor(ctx,sheet).at(pos);
    if(array&&array.ref!==ref){const anchor=readCell(ctx,sheet,array.ref),result=ctx.arrayResults?.get(sheet.id+'!'+array.ref);if(!result)return anchor;const r=result.rows===1?0:pos.r-array.r1,c=result.cols===1?0:pos.c-array.c1,value=r>=result.rows||c>=result.cols?new FormulaError('#N/A'):result.values[r*result.cols+c];return value===BLANK?0:value;}
  }
  const raw = sheet.cells?.[ref]?.raw ?? '';
  if(!external&&!raw){const spill=currentSpill(ctx,sheet,pos);if(spill&&spill.ref!==ref){if(spill.stale)return new FormulaError('#NAME?');const value=spill.result.values[(pos.r-spill.r1)*spill.result.cols+pos.c-spill.c1];return value===BLANK?0:value;}}
  // Literal values are cheap; caching a million of them duplicates the model.
  if (typeof raw !== 'string' || !raw.startsWith('=')) return literal(raw);
  const key = `${sheet.id}!${ref}`;
  if(ctx.frame?.key&&ctx.frame.key!==key)(ctx.frame.dependencies??=new Set()).add(key);
  if (ctx.cache.has(key)) return ctx.cache.get(key);
  if (ctx.active.has(key)) return new FormulaError('#CYCLE!');
  if(ctx.scheduling&&ctx.frame.key!==key){
    if(ctx.waiting.has(key))return new FormulaError('#CYCLE!');
    throw new PendingCell(sheet,ref);
  }
  if (ctx.depth >= MAX_DEPTH) return new FormulaError('#NUM!');
  ctx.active.add(key);
  ctx.depth++;
  let value;
  const original = ctx.sheet, originalPosition=ctx.position,originalArrayMode=ctx.arrayMode,originalLocals=ctx.locals;
  try {
    ctx.sheet = sheet;ctx.position=pos;ctx.arrayMode=true;ctx.locals=null;
    const known=ctx.spills?.candidateByKey.get(key)?.node,externalFormula=sheet.cells[ref].xlsxExternal?.raw===raw||raw.includes('[')&&formulaHasExternalReferences(raw);
    const node=external||externalFormula?null:ctx.frame?.key===key?(ctx.frame.ast??=known||new Parser(raw).parse()):known||new Parser(raw).parse();
    const supplied=external?.result?.(sheet.id,ref),computed=external?(supplied?supplied.error?new FormulaError(supplied.error):supplied.value:external(sheet.id,ref)):externalFormula?fail('#NAME?','external'):evaluateNode(node,ctx,0);
    if(array){const result=asRange(computed);(ctx.arrayResults??=new Map()).set(key,result);value=checked(result.values[0]);}
    else if(!external&&isRange(computed)&&(computed.values.length>1||computed.dynamic||sheet.cells[ref].xlsxFormula?.dynamic))value=checked(registerSpill(ctx,sheet,ref,pos,computed));
    else value=checked(computed);
    if (value === BLANK && raw.startsWith('=')) value = 0;
  } catch (error) {
    if(error instanceof PendingCell||error instanceof CalculationLimit)throw error;
    value = error instanceof FormulaError ? error : new FormulaError('#VALUE!');
    if(!external)try{preserveUnsupportedSpill(ctx,sheet,ref,pos,value);}catch(fallback){if(!(fallback instanceof FormulaError))throw fallback;value=fallback;}
    if(!external&&ctx.spills?.candidateByKey.has(key)&&!ctx.spills.anchors.has(key))ctx.spills.anchors.set(key,{ref,sheetId:sheet.id,raw,dynamic:true,r1:pos.r,r2:pos.r,c1:pos.c,c2:pos.c,blocked:true,error:value.code});
  } finally { ctx.sheet = original;ctx.position=originalPosition;ctx.arrayMode=originalArrayMode;ctx.locals=originalLocals;ctx.depth--; ctx.active.delete(key); }
  ctx.cache.set(key, value);
  if(ctx.frame?.key===key)(ctx.dependencies??=new Map()).set(key,{readAreas:ctx.frame.readAreas,dependencies:ctx.frame.dependencies});
  return value;
}
function runCalculation(ctx,compute){
  const frames=[{key:null,compute,memo:new Map(),ranges:new Map()}];
  ctx.scheduling=true;ctx.waiting=new Set();
  try{
    while(frames.length){
      const frame=frames.at(-1);ctx.frame=frame;
      try{
        const value=frame.compute();frames.pop();if(frame.key)ctx.waiting.delete(frame.key);
        if(!frames.length)return value;
      }catch(error){
        if(!(error instanceof PendingCell))throw error;
        if(frames.length>MAX_FORMULA_CELLS)throw new CalculationLimit();
        const {sheet,ref,key}=error;
        ctx.waiting.add(key);
        frames.push({key,compute:()=>readCell(ctx,sheet,ref),memo:new Map(),ranges:new Map()});
      }
    }
  }finally{ctx.frame=null;ctx.waiting=null;ctx.scheduling=false;}
}
// Collapse only cancellation noise on the scale of the operands, never a
// fixed absolute epsilon (small nonzero amounts and integer IDs matter).
function sameNumber(a,b){
  if(a===b)return true;
  if(Number.isInteger(a)&&Number.isInteger(b))return false;
  return Number.isFinite(a)&&Number.isFinite(b)&&Math.abs(a-b)<=Number.EPSILON*Math.max(Math.abs(a),Math.abs(b));
}
function compare(left, right) {
  left = checked(left); right = checked(right);
  if (left === BLANK) left = typeof right === 'string' ? '' : typeof right === 'boolean' ? false : 0;
  if (right === BLANK) right = typeof left === 'string' ? '' : typeof left === 'boolean' ? false : 0;
  if (typeof left === 'string' && typeof right === 'string') {
    left = left.toLocaleLowerCase(); right = right.toLocaleLowerCase();
  }
  if (typeof left !== typeof right) {
    const rank = { number: 0, string: 1, boolean: 2 };
    return rank[typeof left] < rank[typeof right] ? -1 : 1;
  }
  if(typeof left==='number'&&sameNumber(left,right))return 0;
  return left === right ? 0 : left < right ? -1 : 1;
}
function evaluateNode(node, ctx, depth) {
  const memo=ctx.frame?.memo;
  if(memo?.has(node))return memo.get(node);
  const value=evaluateNodeUncached(node,ctx,depth);
  memo?.set(node,value);
  return value;
}
function evaluateNodeUncached(node, ctx, depth) {
  step(ctx);
  if (depth > MAX_DEPTH) fail('#NUM!');
  const evaluate = child => evaluateNode(child, ctx, depth + 1);
  if (node.type === 'literal') return node.value;
  if (node.type === 'error') fail(node.value);
  if(node.type==='axisEndpoint')fail('#REF!');
  if(node.type==='whole'){const ref=referenceMetadata(node,ctx,evaluate);return getRange(ctx,ref.sheet,ref.top,ref.left,ref.rows,ref.cols);}
  if(node.type==='name'){const local=localBinding(node,ctx);return withNamedNode(node,ctx,definition=>evaluateNode(definition,ctx,depth+(local?0:1)));}
  if(node.type==='structured'){const ref=resolveStructuredReference(ctx.workbook,ctx.sheet,ctx.position,node.tableName,node.selector,node.sheet);if(ref.error)fail(ref.error);if(ref.empty)return {...ref,kind:'range',values:[]};if(ref.areas){const values=[];for(const area of ref.areas)for(const value of getRange(ctx,area.sheet,area.top,area.left,area.rows,area.cols).values)values.push(value);return {kind:'range',rows:values.length,cols:1,values};}return getRange(ctx,ref.sheet,ref.top,ref.left,ref.rows,ref.cols);}
  if (node.type === 'ref') {
    const sheet=resolveSheet(ctx,node.sheet);
    rememberRead(ctx,sheet,node.pos.r,node.pos.c);
    return { kind:'reference',sheet,top:node.pos.r,left:node.pos.c,rows:1,cols:1,value:readCell(ctx,sheet,address(node.pos.r,node.pos.c)) };
  }
  if(node.type==='spill')return spilledRange(ctx,node.node,evaluate);
  if(node.type==='implicit'){
    const value=evaluate(node.node);if(!isRange(value))return checked(value);
    if(!value.sheet)return checked(value.values[0]);
    const row=value.rows===1?0:ctx.position.r-value.top,col=value.cols===1?0:ctx.position.c-value.left;
    if(value.rows>1&&value.cols>1||row<0||row>=value.rows||col<0||col>=value.cols)fail('#VALUE!');
    return checked(value.values[row*value.cols+col]);
  }
  if(node.type==='array')return {kind:'range',dynamic:true,rows:node.rows,cols:node.cols,values:node.values.map(child=>{try{return checked(evaluate(child));}catch(e){if(e instanceof FormulaError)return e;throw e;}})};
  if (node.type === 'range') {
    const sheet = resolveSheet(ctx, node.sheet);
    const top = Math.min(node.start.r, node.end.r), left = Math.min(node.start.c, node.end.c);
    const rows = Math.abs(node.start.r - node.end.r) + 1, cols = Math.abs(node.start.c - node.end.c) + 1;
    return getRange(ctx,sheet,top,left,rows,cols);
  }
  if(node.type==='referenceOp'){
    // Evaluate error endpoints first so malformed references preserve #REF!.
    const a=asRange(evaluate(node.left)),b=asRange(evaluate(node.right));
    if(node.op===',')return {kind:'range',rows:a.values.length+b.values.length,cols:1,values:[...a.values,...b.values]};
    if(!a.sheet||!b.sheet||a.sheet.id!==b.sheet.id)fail('#REF!');
    const intersection=node.op===' ',top=(intersection?Math.max:Math.min)(a.top,b.top),left=(intersection?Math.max:Math.min)(a.left,b.left);
    const bottom=(intersection?Math.min:Math.max)(a.top+a.rows-1,b.top+b.rows-1),right=(intersection?Math.min:Math.max)(a.left+a.cols-1,b.left+b.cols-1);
    if(bottom<top||right<left)fail('#NULL!');
    return getRange(ctx,a.sheet,top,left,bottom-top+1,right-left+1);
  }
  if (node.type === 'unary') {
    const source=evaluate(node.node),apply=v=>{if(node.op==='+')return checked(v);const value=numeric(v);return finite(node.op==='%'?value/100:node.op==='-'?-value:value);};
    if(isRange(source))return {...source,sheet:undefined,values:source.values.map(v=>{try{return apply(v);}catch(e){if(e instanceof FormulaError)return e;throw e;}})};
    return apply(source);
  }
  if (node.type === 'binary') {
    const left = evaluate(node.left), right = evaluate(node.right);
    const apply=(left,right)=>{
    if (node.op === '&') return textual(left) + textual(right);
    if (['=', '<>', '<', '>', '<=', '>='].includes(node.op)) {
      const order = compare(left, right);
      return ({ '=': order === 0, '<>': order !== 0, '<': order < 0, '>': order > 0, '<=': order <= 0, '>=': order >= 0 })[node.op];
    }
    const a = numeric(left), b = numeric(right);
    if ((node.op==='-'&&sameNumber(a,b))||(node.op==='+'&&sameNumber(a,-b)))return 0;
    if (node.op === '/' && b === 0) fail('#DIV/0!');
    return finite(({ '+': () => a + b, '-': () => a - b, '*': () => a * b, '/': () => a / b, '^': () => a ** b })[node.op]());
    };
    if(isRange(left)||isRange(right)){
      const a=asRange(left),b=asRange(right),rows=Math.max(a.rows,b.rows),cols=Math.max(a.cols,b.cols);
      if(rows*cols>MAX_RANGE_CELLS)fail('#NUM!');
      if(a.rows!==b.rows&&a.rows!==1&&b.rows!==1||a.cols!==b.cols&&a.cols!==1&&b.cols!==1)fail('#VALUE!');
      const values=[];for(let r=0;r<rows;r++)for(let c=0;c<cols;c++){
        try{values.push(apply(a.values[(a.rows===1?0:r)*a.cols+(a.cols===1?0:c)],b.values[(b.rows===1?0:r)*b.cols+(b.cols===1?0:c)]));}
        catch(e){if(e instanceof FormulaError)values.push(e);else throw e;}
      }
      return {kind:'range',dynamic:a.dynamic||b.dynamic,rows,cols,values};
    }
    return apply(left,right);
  }
  if(node.type==='call'&&normalizeFunctionName(node.name)==='LET')return evaluateLet(node,ctx,depth);
  if (node.type === 'call') return callFunction(normalizeFunctionName(node.name), node.args, evaluate,ctx);
  return fail('#VALUE!');
}

const flatten = args => args.flatMap(arg => isRange(arg) ? arg.values.map(value => ({ value, reference: true })) : [{ value: scalar(arg), reference: isRef(arg) }]);
const asRange = arg => isRange(arg) ? arg : { ...(isRef(arg)?arg:{}), kind: 'range', values: [scalar(arg)], rows: 1, cols: 1 };
function numericItems(args) {
  const numbers = [];
  for (const item of flatten(args)) {
    const value = checked(item.value);
    if (value === BLANK) continue;
    if (typeof value === 'number') numbers.push(value);
    else if (!item.reference) numbers.push(numeric(value));
  }
  return numbers;
}
function wildcardRegex(pattern) {
  let source = '^';
  for (let i = 0; i < pattern.length; i++) {
    let ch = pattern[i];
    if (ch === '~' && i + 1 < pattern.length) ch = pattern[++i];
    else if (ch === '*') { source += '.*'; continue; }
    else if (ch === '?') { source += '.'; continue; }
    source += ch.replace(/[.*+?^${}()|[\]\\]/g, '\\$&');
  }
  return new RegExp(source + '$', 'iu');
}
function criterion(test,{blankAsZero=false,booleanAsNumber=false,dateOffset=0}={}) {
  test = checked(test);
  if (test === BLANK) test = 0;
  let op = '=', target = test;
  if (typeof test === 'string') {
    const match = /^(<=|>=|<>|=|<|>)(.*)$/s.exec(test);
    if (match) { op = match[1]; target = match[2]; }
    if (/^[+-]?(?:\d+(?:\.\d*)?|\.\d+)(?:e[+-]?\d+)?$/i.test(target)) target = Number(target);
    else if (/^(true|false)$/i.test(target)) target = /^true$/i.test(target);
    else {
      const parsed=parseDateText(target);
      if(parsed!==null)target=parsed-dateOffset;
    }
  }
  if(booleanAsNumber&&typeof target==='boolean')target=Number(target);
  const wildcard = typeof target === 'string' && /[*?~]/.test(target) ? wildcardRegex(target) : null;
  return value => {
    value = scalar(value);
    if (value instanceof FormulaError) return typeof target === 'string' && op === '=' && value.code === target;
    if (wildcard && (op === '=' || op === '<>')) {
      const matches = typeof value === 'string' && wildcard.test(value);
      return op === '=' ? matches : !matches;
    }
    if(test==='=')return value===BLANK;
    if(test==='<>')return value!==BLANK;
    if(value===BLANK){if(blankAsZero&&typeof target==='number')value=0;else return target===''&&op==='=';}
    if(value==='')return target===''?(op==='='||op==='>='||op==='<='):op==='<>';
    if(booleanAsNumber&&typeof value==='boolean')value=Number(value);
    if(typeof target!==typeof value){
      if(typeof target==='number'&&typeof value==='string'&&['=','<>'].includes(op)&&value.trim()&&Number.isFinite(Number(value)))value=Number(value);
      else return op==='<>';
    }
    const order = compare(value, target);
    return ({ '=': order === 0, '<>': order !== 0, '<': order < 0, '>': order > 0, '<=': order <= 0, '>=': order >= 0 })[op];
  };
}

// Excel criteria accept date strings as serial values. Keep this parser
// explicit and deterministic instead of relying on Date.parse and OS locale.
function parseDateText(value){
  if(typeof value!=='string')return null;
  const text=value.trim();
  let match=/^(\d{4})[-/.](\d{1,2})[-/.](\d{1,2})$/.exec(text),year,month,day;
  if(match){year=+match[1];month=+match[2];day=+match[3];}
  else {match=/^(\d{1,2})\/(\d{1,2})\/(\d{4})$/.exec(text);if(!match)return null;month=+match[1];day=+match[2];year=+match[3];}
  if(year<1900||year>9999||month<1||month>12)return null;
  const days=year===1900&&month===2?29:new Date(Date.UTC(year,month,0)).getUTCDate();
  if(day<1||day>days)return null;
  return year===1900&&month===2&&day===29?60:dateSerial(year,month,day);
}

function dateSerial(year, month, day) {
  const date = new Date(0);
  date.setUTCHours(0,0,0,0);date.setUTCFullYear(year,month-1,1);
  const difference=Math.round((date.getTime()-Date.UTC(1899,11,31))/DAY_MS);
  const serial=difference+(difference>=60?1:0)+day-1;
  if (!Number.isFinite(serial) || serial < 0 || serial > 2958465) fail('#NUM!');
  return serial;
}
function serialParts(value) {
  const serial = Math.floor(numeric(value));
  if (serial < 0 || serial > 2958465) fail('#NUM!');
  if (serial === 60) return { year: 1900, month: 2, day: 29 };
  if (serial === 0) return { year: 1900, month: 1, day: 0 };
  const date = new Date(Date.UTC(1899, 11, 31) + (serial >= 60 ? serial - 1 : serial) * DAY_MS);
  return { year: date.getUTCFullYear(), month: date.getUTCMonth() + 1, day: date.getUTCDate() };
}
function rounded(value, digits, mode = 'nearest') {
  value = numeric(value); digits = Math.trunc(numeric(digits));
  if (digits > 308) return value;
  if (digits < -308) return 0;
  const abs = Math.abs(value), factor = 10 ** digits;
  const scaled = abs * factor;
  if (!Number.isFinite(scaled)) return value;
  let result;
  const epsilon = Math.min(1e-7, Math.max(1, scaled) * Number.EPSILON * 2);
  const nearest = Math.round(scaled);
  const corrected = nearest > 0 && Math.abs(scaled - nearest) < epsilon ? nearest : scaled;
  if (mode === 'up') result = Math.ceil(corrected);
  else if (mode === 'down') result = Math.floor(corrected);
  else result = Math.floor(scaled + 0.5 + epsilon);
  return finite(Math.sign(value) * result / factor);
}

function getRange(ctx,sheet,top,left,rows,cols) {
  if(!validPosition(top,left)||!validPosition(top+rows-1,left+cols-1)||rows<1||cols<1)fail('#REF!');
  if(rows*cols>MAX_RANGE_CELLS)fail('#NUM!');
  rememberRead(ctx,sheet,top,left,rows,cols);
  const key=[sheet.id,top,left,rows,cols].join(':'),ranges=ctx.frame?.ranges;
  let result=ranges?.get(key);
  if(!result){result={kind:'range',sheet,top,left,rows,cols,values:[]};ranges?.set(key,result);}
  // Resume a partially read range after a deferred formula completes. Restarting
  // at its first cell for every dependency makes large SUM ranges quadratic.
  for(let i=result.values.length;i<rows*cols;i++)result.values.push(readCell(ctx,sheet,address(top+Math.floor(i/cols),left+i%cols)));
  return result;
}
function getSparseRange(ctx,ref,{subtotalCode}={}){
  const {sheet,top,left,rows,cols}=ref;if(!sheet||!validPosition(top,left)||rows<1||cols<1||!validPosition(top+rows-1,left+cols-1))fail('#REF!');
  rememberRead(ctx,sheet,top,left,rows,cols);
  const stored=arraysFor(ctx,sheet),spills=ctx.spills?.bySheet.get(sheet.id)||[],arrays={regions:[...stored.regions,...spills],at:p=>stored.at(p)||spillIndex(ctx,sheet).at(p)};
  const indexes=ctx.sparseIndexes??=new Map();let cells=indexes.get(sheet.id);if(!cells){cells=[];const source=unwrap(sheet.cells);for(const key in source)if(source[key].raw){const p=parseAddress(key);cells.push({key,...p});}cells.sort((a,b)=>a.r-b.r||a.c-b.c);indexes.set(sheet.id,cells);}
  const key=['sparse',sheet.id,top,left,rows,cols,subtotalCode??''].join(':'),complete=ctx.sparseRanges??=new Map();if(complete.has(key))return complete.get(key);
  const cache=ctx.frame?.ranges;let result=cache?.get(key);if(!result){result={...ref,kind:'range',values:[],indices:[],next:0};cache?.set(key,result);}
  const hidden=subtotalCode===undefined?null:(result.hidden??=filteredRowsForSheet(sheet));
  for(;result.next<cells.length;result.next++){const cell=cells[result.next];if(cell.r<top||cell.r>=top+rows||cell.c<left||cell.c>=left+cols)continue;if(hidden&&(hidden.has(cell.r)||subtotalCode>100&&sheet.rowHeights?.[cell.r]===0||nestedSubtotal(sheet.cells[arrays.at(cell)?.ref||cell.key].raw)))continue;const value=readCell(ctx,sheet,cell.key);result.indices.push((cell.r-top)*cols+cell.c-left);result.values.push(value);}
  if(!result.extra){result.extra=[];for(const array of arrays.regions){const r1=Math.max(top,array.r1),r2=Math.min(top+rows-1,array.r2),c1=Math.max(left,array.c1),c2=Math.min(left+cols-1,array.c2);if(r1>r2||c1>c2)continue;if((r2-r1+1)*(c2-c1+1)+result.extra.length>MAX_RANGE_CELLS)fail('#NUM!');for(let r=r1;r<=r2;r++)for(let c=c1;c<=c2;c++){const key=address(r,c);if(!sheet.cells[key]?.raw)result.extra.push({key,r,c,anchor:array.ref});}}result.nextExtra=0;}
  for(;result.nextExtra<result.extra.length;result.nextExtra++){const cell=result.extra[result.nextExtra];if(hidden&&(hidden.has(cell.r)||subtotalCode>100&&sheet.rowHeights?.[cell.r]===0||nestedSubtotal(sheet.cells[cell.anchor].raw)))continue;const value=readCell(ctx,sheet,cell.key);result.indices.push((cell.r-top)*cols+cell.c-left);result.values.push(value);}
  if(result.extra.length&&!result.ordered){const indexes=result.indices.map((_,i)=>i).sort((a,b)=>result.indices[a]-result.indices[b]),values=result.values,positions=result.indices;result.values=indexes.map(i=>values[i]);result.indices=indexes.map(i=>positions[i]);result.ordered=true;}
  if(result.values.some(v=>v instanceof FormulaError&&v.code==='#CYCLE!'))return result;
  while(complete.size&&((ctx.sparseCount||0)+result.values.length>MAX_FORMULA_CELLS||complete.size>=50)){const oldest=complete.keys().next().value;ctx.sparseCount-=complete.get(oldest).values.length;complete.delete(oldest);}ctx.sparseCount=(ctx.sparseCount||0)+result.values.length;complete.set(key,result);return result;
}
function indirectNode(ctx,nodes,evaluate){
  if(nodes.length<1||nodes.length>2)fail('#VALUE!');let text=textual(evaluate(nodes[0]));const a1=nodes.length<2||logical(evaluate(nodes[1]));
  if(!a1){const convert=ref=>{const m=/^R(\[-?\d+\]|\d*)C(\[-?\d+\]|\d*)$/i.exec(ref);if(!m)fail('#REF!');const pos=(p,base)=>p.startsWith('[')?base+Number(p.slice(1,-1)):p?Number(p)-1:base;return address(pos(m[1],ctx.position.r),pos(m[2],ctx.position.c));};const split=text.lastIndexOf('!');text=text.slice(0,split+1)+text.slice(split+1).split(':').map(convert).join(':');}
  let node;try{node=new Parser(text).parse();}catch{fail('#REF!');}if(!['ref','range','whole','referenceOp','name','structured','spill'].includes(node.type))fail('#REF!');return node;
}
function referenceCallMetadata(node,ctx,evaluate){
  const name=normalizeFunctionName(node.name),nodes=node.args,metadata=child=>referenceMetadata(child,ctx,evaluate),integer=child=>Math.trunc(numeric(evaluate(child)));
  if(name==='INDIRECT'){try{return metadata(indirectNode(ctx,nodes,evaluate));}catch(error){if(error instanceof FormulaError&&['#NAME?','#VALUE!'].includes(error.code))fail('#REF!');throw error;}}
  if(name==='OFFSET'){
    if(nodes.length<3||nodes.length>5)fail('#VALUE!');const ref=metadata(nodes[0]);if(!ref.sheet)fail('#VALUE!');const args=nodes.slice(1).map((node,i)=>i>=2&&node.omitted?undefined:integer(node)),next={...ref,top:ref.top+args[0],left:ref.left+args[1],rows:args[2]??ref.rows,cols:args[3]??ref.cols};if(!validPosition(next.top,next.left)||next.rows<1||next.cols<1||!validPosition(next.top+next.rows-1,next.left+next.cols-1))fail('#REF!');return next;
  }
  if(name==='INDEX'){
    if(nodes.length<2||nodes.length>4)fail('#VALUE!');const areas=[],collect=node=>{if(node.type==='referenceOp'&&node.op===','){collect(node.left);collect(node.right);}else areas.push(metadata(node));};collect(nodes[0]);const area=nodes.length>3?integer(nodes[3]):1;if(area<1||area>areas.length)fail('#REF!');const ref=areas[area-1];if(!ref.sheet||areas.some(a=>a.sheet?.id!==ref.sheet.id))fail('#VALUE!');let row=integer(nodes[1]),col=nodes.length>2?integer(nodes[2]):ref.rows>1&&ref.cols>1?0:1;if(nodes.length===2&&ref.rows===1){col=row;row=1;}if(row<0||col<0||row>ref.rows||col>ref.cols)fail('#REF!');return {...ref,top:ref.top+(row?row-1:0),left:ref.left+(col?col-1:0),rows:row?1:ref.rows,cols:col?1:ref.cols};
  }
  return null;
}
function tryReferenceMetadata(node,ctx,evaluate){
  if(node.type==='name')return withNamedNode(node,ctx,definition=>tryReferenceMetadata(definition,ctx,evaluate));
  if(['ref','range','whole','structured','spill'].includes(node.type))return referenceMetadata(node,ctx,evaluate);
  if(node.type==='referenceOp'){if(node.op===','||!tryReferenceMetadata(node.left,ctx,evaluate)||!tryReferenceMetadata(node.right,ctx,evaluate))return null;return referenceMetadata(node,ctx,evaluate);}
  if(node.type==='call'&&['INDEX','OFFSET','INDIRECT'].includes(normalizeFunctionName(node.name))){if(normalizeFunctionName(node.name)==='INDEX'&&!(node.args[0]?.type==='referenceOp'&&node.args[0].op===',')&&!tryReferenceMetadata(node.args[0],ctx,evaluate)?.sheet)return null;return referenceCallMetadata(node,ctx,evaluate);}return null;
}
// Metadata functions must not read cells: ROW(A1) in A1 is not a cycle.
function referenceMetadata(node,ctx,evaluate){
    if(node.type==='spill'){const range=spilledRange(ctx,node.node,evaluate);return {sheet:range.sheet,top:range.top,left:range.left,rows:range.rows,cols:range.cols};}
    if(node.type==='call'&&['INDEX','OFFSET','INDIRECT'].includes(normalizeFunctionName(node.name))){const ref=tryReferenceMetadata(node,ctx,evaluate);if(ref)return ref;}
    if(node.type==='whole'){const column=node.axis==='c',low=Math.min(node.start,node.end),high=Math.max(node.start,node.end);return {sheet:resolveSheet(ctx,node.sheet),top:column?0:low,left:column?low:0,rows:column?MAX_ROWS:high-low+1,cols:column?high-low+1:MAX_COLS,entire:true};}
    if(node.type==='name')return withNamedNode(node,ctx,definition=>referenceMetadata(definition,ctx,evaluate));
    if(node.type==='structured'){const ref=resolveStructuredReference(ctx.workbook,ctx.sheet,ctx.position,node.tableName,node.selector,node.sheet);if(ref.error)fail(ref.error);if(ref.areas)fail('#VALUE!');return ref;}
    if(node.type==='ref')return {sheet:resolveSheet(ctx,node.sheet),top:node.pos.r,left:node.pos.c,rows:1,cols:1};
    if(node.type==='referenceOp'&&node.op!==','){const a=referenceMetadata(node.left,ctx,evaluate),b=referenceMetadata(node.right,ctx,evaluate);if(!a.sheet||a.sheet.id!==b.sheet?.id)fail('#REF!');const intersection=node.op===' ',top=(intersection?Math.max:Math.min)(a.top,b.top),left=(intersection?Math.max:Math.min)(a.left,b.left),bottom=(intersection?Math.min:Math.max)(a.top+a.rows-1,b.top+b.rows-1),right=(intersection?Math.min:Math.max)(a.left+a.cols-1,b.left+b.cols-1);if(bottom<top||right<left)fail('#NULL!');return {sheet:a.sheet,top,left,rows:bottom-top+1,cols:right-left+1,...(a.entire||b.entire?{entire:true}:{})};}
    if(node.type==='range')return {sheet:resolveSheet(ctx,node.sheet),top:Math.min(node.start.r,node.end.r),left:Math.min(node.start.c,node.end.c),rows:Math.abs(node.start.r-node.end.r)+1,cols:Math.abs(node.start.c-node.end.c)+1};
    const value=evaluate(node);if(isRef(value)||isRange(value))return value;return fail('#VALUE!');
}
function referenceFunction(ctx,name,nodes,evaluate) {
  const origin={sheet:ctx.sheet,top:ctx.position.r,left:ctx.position.c,rows:1,cols:1};
  const metadata=node=>referenceMetadata(node,ctx,evaluate);
  if(name==='ROW'||name==='COLUMN'){const ref=nodes.length?metadata(nodes[0]):origin;if(!ref.sheet)fail('#VALUE!');if(ctx.arrayMode&&nodes.length){const count=name==='ROW'?ref.rows:ref.cols;if(count>MAX_RANGE_CELLS)fail('#NUM!');if(count>1)return {kind:'range',rows:name==='ROW'?count:1,cols:name==='COLUMN'?count:1,values:Array.from({length:count},(_,i)=>(name==='ROW'?ref.top:ref.left)+i+1)};}return (name==='ROW'?ref.top:ref.left)+1;}
  if(name==='ROWS'||name==='COLUMNS'){const ref=metadata(nodes[0]);return name==='ROWS'?ref.rows:ref.cols;}
  if(name==='FORMULATEXT'||name==='ISFORMULA'){
    const ref=metadata(nodes[0]);if(!ref.sheet)return name==='ISFORMULA'?false:fail('#N/A');
    const raw=ref.sheet.cells?.[address(ref.top,ref.left)]?.raw??'',isFormula=raw.startsWith('=');
    return name==='ISFORMULA'?isFormula:isFormula?raw:fail('#N/A');
  }
  if(name==='SHEET'){
    let sheet=ctx.sheet;
    if(nodes.length){const ref=tryReferenceMetadata(nodes[0],ctx,evaluate);if(ref?.sheet)sheet=ref.sheet;else{const v=evaluate(nodes[0]);sheet=v?.sheet||ctx.workbook.sheets.find(s=>s.name.toLowerCase()===textual(v).toLowerCase());if(!sheet)fail('#N/A');}}
    return ctx.workbook.sheets.indexOf(sheet)+1;
  }
  if(name==='SHEETS'){if(!nodes.length)return ctx.workbook.sheets.length;const ref=metadata(nodes[0]);return ref.sheet?1:fail('#REF!');}
  if(name==='ADDRESS'){
    const args=nodes.map(evaluate),row=Math.trunc(numeric(args[0])),col=Math.trunc(numeric(args[1])),abs=args.length>2?Math.trunc(numeric(args[2])):1,a1=args.length>3?logical(args[3]):true;
    if(!validPosition(row-1,col-1)||![1,2,3,4].includes(abs))fail('#VALUE!');
    const rowAbs=abs===1||abs===2,colAbs=abs===1||abs===3;
    let result=a1?`${colAbs?'$':''}${colName(col-1)}${rowAbs?'$':''}${row}`:`R${rowAbs?row:'['+row+']'}C${colAbs?col:'['+col+']'}`;
    if(args.length>4){const sheet=textual(args[4]);result=(/^[\p{L}_][\p{L}\p{N}_]*$/u.test(sheet)&&!parseAddress(sheet)?sheet:`'${sheet.replace(/'/g,"''")}'`)+ '!'+result;}
    return result;
  }
  if(name==='INDIRECT'||name==='OFFSET'){const ref=referenceCallMetadata({name,args:nodes},ctx,evaluate);return getRange(ctx,ref.sheet,ref.top,ref.left,ref.rows,ref.cols);}
  if(name==='SUBTOTAL'){
    const code=Math.trunc(numeric(evaluate(nodes[0]))),index=code>100?code-100:code;
    const target=['','AVERAGE','COUNT','COUNTA','MAX','MIN','PRODUCT','STDEV.S','STDEV.P','SUM','VAR.S','VAR.P'][index];
    if(!target||code!==index&&code!==index+100)fail('#VALUE!');
    const values=[];for(const node of nodes.slice(1)){
      const ref=metadata(node);if(!ref.sheet)fail('#VALUE!');if(ref.rows*ref.cols>MAX_RANGE_CELLS)fail('#NUM!');
      const key=JSON.stringify([code,ref.sheet.id,ref.top,ref.left,ref.rows,ref.cols]);
      const cache=ctx.frame?(ctx.frame.subtotals??=new Map()):new Map();
      let progress=cache.get(key);
      if(!progress){progress={next:0,values:[],hidden:filteredRowsForSheet(ref.sheet)};cache.set(key,progress);}
      for(;progress.next<ref.rows*ref.cols;progress.next++){
        const r=ref.top+Math.floor(progress.next/ref.cols),c=ref.left+progress.next%ref.cols;
        const raw=ref.sheet.cells?.[arraysFor(ctx,ref.sheet).at({r,c})?.ref||address(r,c)]?.raw??'';
        if(nestedSubtotal(raw))continue;
        if(progress.hidden.has(r))continue;
        if(code>100&&ref.sheet.rowHeights?.[r]===0)continue;
        progress.values.push(readCell(ctx,ref.sheet,address(r,c)));
      }
      for(const value of progress.values)values.push(value);
    }
    return callFunction(target,[{type:'literal',value:{kind:'range',values,rows:values.length,cols:1}}],evaluate,ctx);
  }
  fail('#NAME?','unsupported');
}
const functionHelpers={BLANK,FormulaError,fail,scalar,checked,numeric,textual,logical,finite,isRange,isRef,asRange,flatten,numericItems,criterion,compare,wildcardRegex,dateSerial,serialParts,rounded,colName,parseAddress,address,formatValue};
const extendedFunction=createFunctionRuntime(functionHelpers);

// Lexical bindings capture the preceding scope, so nested LET may shadow an
// outer name without leaking variables into referenced cells or workbook names.
// Expressions remain lazy and use the calculation frame's AST memo: retries for
// unfinished cell dependencies do not reevaluate RAND or repeated expressions.
function evaluateLet(node,ctx,depth){
  const args=node.args;if(args.length<3||args.length>253||args.length%2!==1)fail('#VALUE!');
  let scope=ctx.locals;const names=new Set();
  for(let i=0;i<args.length-1;i+=2){
    const variable=args[i],name=variable.type==='name'&&!variable.sheet?localName(variable.name):'';
    if(!name||name.length>255||!/^[_\p{L}\\][_\p{L}\p{N}.\\]*$/u.test(name)||/^(?:r|c|r\d+c\d+|true|false)$/i.test(name)||parseAddress(name)||names.has(name))fail('#VALUE!');
    names.add(name);scope={parent:scope,name,node:args[i+1]};
  }
  const previous=ctx.locals;ctx.locals=scope;try{return evaluateNode(args.at(-1),ctx,depth+1);}finally{ctx.locals=previous;}
}
function callFunction(name, nodes, evaluate, ctx) {
  const arity = (min, max = min) => { if (nodes.length < min || nodes.length > max) fail('#VALUE!'); };
  if(name==='ANCHORARRAY'){arity(1);return spilledRange(ctx,nodes[0],evaluate);}
  if(name==='SINGLE'){arity(1);return evaluateNode({type:'implicit',node:nodes[0]},ctx,0);}
  if(ARRAY_SCALAR_FUNCTIONS.has(name)){
    const args=nodes.map(node=>{try{return evaluate(node);}catch(error){if(error instanceof FormulaError)return error;throw error;}});
    if(args.some(isRange)){
      const ranges=args.map(asRange),rows=ranges.reduce((n,a)=>Math.max(n,a.rows),1),cols=ranges.reduce((n,a)=>Math.max(n,a.cols),1);
      if(rows*cols>MAX_RANGE_CELLS)fail('#NUM!');
      if(ranges.some(a=>a.rows!==1&&a.rows!==rows||a.cols!==1&&a.cols!==cols))fail('#VALUE!');
      const values=[];
      for(let r=0;r<rows;r++)for(let c=0;c<cols;c++){
        const scalarNodes=ranges.map((a,i)=>({type:'literal',value:a.values[(a.rows===1?0:r)*a.cols+(a.cols===1?0:c)],omitted:nodes[i].omitted}));
        try{values.push(callFunction(name,scalarNodes,evaluate,ctx));}catch(error){if(error instanceof FormulaError)values.push(error);else throw error;}
      }
      return {kind:'range',dynamic:ranges.some(a=>a.dynamic),rows,cols,values};
    }
  }
  const array=arrayFunction(name,nodes,evaluate,functionHelpers);if(array)return array.value;
  if (name === 'IF') {
    arity(2, 3);
    const condition=evaluate(nodes[0]);if(!isRange(condition))return logical(condition)?evaluate(nodes[1]):nodes.length===3?evaluate(nodes[2]):false;
    const decisions=condition.values.map(v=>{try{return logical(v);}catch(error){if(error instanceof FormulaError)return error;throw error;}}),capture=node=>{try{return evaluate(node);}catch(error){if(error instanceof FormulaError)return error;throw error;}},yes=decisions.some(v=>v===true)?capture(nodes[1]):false,no=decisions.some(v=>v===false)?nodes.length===3?capture(nodes[2]):false:false,a=asRange(yes),b=asRange(no),rows=Math.max(condition.rows,a.rows,b.rows),cols=Math.max(condition.cols,a.cols,b.cols);
    if(rows*cols>MAX_RANGE_CELLS)fail('#NUM!');if([condition,a,b].some(r=>r.rows!==rows&&r.rows!==1||r.cols!==cols&&r.cols!==1))fail('#VALUE!');const values=[];
    for(let r=0;r<rows;r++)for(let c=0;c<cols;c++){const decision=decisions[(condition.rows===1?0:r)*condition.cols+(condition.cols===1?0:c)],chosen=decision===true?a:b;values.push(decision instanceof FormulaError?decision:chosen.values[(chosen.rows===1?0:r)*chosen.cols+(chosen.cols===1?0:c)]);}return {kind:'range',dynamic:condition.dynamic||a.dynamic||b.dynamic,rows,cols,values};
  }
  if (name === 'IFERROR'||name==='IFNA') {
    arity(2);
    const matches=error=>error instanceof FormulaError&&(name==='IFERROR'||error.code==='#N/A');
    let value;try {value=evaluate(nodes[0]);if(!isRange(value))return checked(value);} catch (error) {
      if (!matches(error)) throw error;
      return evaluate(nodes[1]);
    }
    if(!value.values.some(matches))return value;let replacement;try{replacement=asRange(evaluate(nodes[1]));}catch(error){if(!(error instanceof FormulaError))throw error;replacement=asRange(error);}if(replacement.rows!==1&&replacement.rows!==value.rows||replacement.cols!==1&&replacement.cols!==value.cols)fail('#VALUE!');return {...value,values:value.values.map((v,i)=>matches(v)?replacement.values[(replacement.rows===1?0:Math.floor(i/value.cols))*replacement.cols+(replacement.cols===1?0:i%value.cols)]:v)};
  }
  if(name==='ISREF'){arity(1);try{const ref=tryReferenceMetadata(nodes[0],ctx,evaluate);if(ref?.sheet)return true;}catch(error){if(!(error instanceof FormulaError))throw error;return false;}}
  if(name==='INDEX'){arity(2,4);const ref=tryReferenceMetadata(nodes[0],ctx,evaluate);if(ref?.sheet||nodes[0]?.type==='referenceOp'&&nodes[0].op===','){const selected=referenceCallMetadata({name,args:nodes},ctx,evaluate);return getRange(ctx,selected.sheet,selected.top,selected.left,selected.rows,selected.cols);}}
  const sparse=sparseFunction(name,nodes,evaluate,{BLANK,FormulaError,fail,checked,numeric,logical,finite,asRange,numericItems,criterion:(v,o)=>criterion(v,{...o,dateOffset:ctx.dateOffset}),compare,wildcardRegex,metadata:node=>tryReferenceMetadata(node,ctx,evaluate),readRange:(ref,options)=>getSparseRange(ctx,ref,options),readCell:(sheet,ref)=>readCell(ctx,sheet,ref),maxCells:MAX_RANGE_CELLS,aggregate:(name,args)=>callFunction(name,args.map(value=>({type:'literal',value})),evaluate,ctx),filteredRows:filteredRowsForSheet,address});if(sparse)return sparse.value;
  const known = new Set(['SUM', 'AVERAGE', 'MIN', 'MAX', 'COUNT', 'COUNTA', 'AND', 'OR', 'NOT', 'ROUND', 'ROUNDUP', 'ROUNDDOWN', 'ABS', 'SQRT', 'POWER', 'MOD', 'INT', 'LEN', 'LEFT', 'RIGHT', 'MID', 'CONCAT', 'CONCATENATE', 'TRIM', 'UPPER', 'LOWER', 'SUMIF', 'COUNTIF', 'VLOOKUP', 'XLOOKUP', 'TODAY', 'DATE', 'YEAR', 'MONTH', 'DAY']);
  if (!known.has(name)) return ctx.runtime(name,nodes,evaluate,{
    referenceFunction:(name,nodes,evaluate)=>referenceFunction(ctx,name,nodes,evaluate),
    getRange:(sheet,top,left,rows,cols)=>getRange(ctx,sheet,top,left,rows,cols),
  });
  const args = nodes.map((node, index) => {if(name==='XLOOKUP'&&index===3)return BLANK;try{return evaluate(node);}catch(error){if(['COUNT','COUNTA'].includes(name)&&error instanceof FormulaError)return error;throw error;}});
  const num = index => numeric(args[index]);
  const text = index => textual(args[index]);
  const bool = index => logical(args[index]);
  if (['SUM', 'AVERAGE', 'MIN', 'MAX', 'COUNT', 'COUNTA'].includes(name)) {
    arity(1, 255);
    if (name === 'COUNTA') return flatten(args).filter(({ value }) => value !== BLANK).length;
    if (name === 'COUNT') return flatten(args).filter(({ value, reference }) => {
      if (typeof value === 'number') return true;
      if (value === BLANK || value instanceof FormulaError || reference) return false;
      try { numeric(value); return true; } catch { return false; }
    }).length;
    const numbers = numericItems(args);
    if (name === 'AVERAGE' && numbers.length === 0) fail('#DIV/0!');
    if (!numbers.length) return 0;
    if (name === 'MIN') return numbers.reduce((a, b) => Math.min(a, b));
    if (name === 'MAX') return numbers.reduce((a, b) => Math.max(a, b));
    const total = numbers.reduce((a, b) => a + b, 0);
    return finite(name === 'AVERAGE' ? total / numbers.length : total);
  }
  if (name === 'AND' || name === 'OR') {
    arity(1, 255);
    const values = [];
    for (const { value, reference } of flatten(args)) {
      checked(value);
      if (value === BLANK || (reference && typeof value === 'string')) continue;
      values.push(logical(value));
    }
    if (!values.length) fail('#VALUE!');
    return name === 'AND' ? values.every(Boolean) : values.some(Boolean);
  }
  if (name === 'NOT') { arity(1); return !bool(0); }
  if (['ROUND', 'ROUNDUP', 'ROUNDDOWN'].includes(name)) {
    arity(2); return rounded(args[0], args[1], name === 'ROUNDUP' ? 'up' : name === 'ROUNDDOWN' ? 'down' : 'nearest');
  }
  if (name === 'ABS') { arity(1); return Math.abs(num(0)); }
  if (name === 'SQRT') { arity(1); return finite(Math.sqrt(num(0))); }
  if (name === 'POWER') { arity(2); return finite(num(0) ** num(1)); }
  if (name === 'MOD') { arity(2); const a = num(0), b = num(1); if (!b) fail('#DIV/0!'); return finite(a - b * Math.floor(a / b)); }
  if (name === 'INT') { arity(1); return Math.floor(num(0)); }
  if (name === 'LEN') { arity(1); return text(0).length; }
  if (name === 'LEFT' || name === 'RIGHT') {
    arity(1, 2);
    const value = text(0), count = nodes.length === 1 ? 1 : Math.trunc(num(1));
    if (count < 0) fail('#VALUE!');
    return name === 'LEFT' ? value.slice(0, count) : count === 0 ? '' : value.slice(-count);
  }
  if (name === 'MID') {
    arity(3); const start = Math.trunc(num(1)), count = Math.trunc(num(2));
    if (start < 1 || count < 0) fail('#VALUE!');
    return text(0).slice(start - 1, start - 1 + count);
  }
  if (name === 'CONCAT' || name === 'CONCATENATE') {
    arity(1, 255); return flatten(args).map(({ value }) => textual(value)).join('');
  }
  if (name === 'TRIM') { arity(1); return text(0).replace(/^ +| +$/g, '').replace(/ +/g, ' '); }
  if (name === 'UPPER') { arity(1); return text(0).toUpperCase(); }
  if (name === 'LOWER') { arity(1); return text(0).toLowerCase(); }
  if (name === 'COUNTIF' || name === 'SUMIF') {
    arity(2, name === 'SUMIF' ? 3 : 2);
    const range = asRange(args[0]), matches = criterion(args[1],{dateOffset:ctx.dateOffset});
    if (name === 'COUNTIF') return range.values.filter(matches).length;
    let sumRange = args.length > 2 ? asRange(args[2]) : range;
    if(sumRange.sheet)sumRange=getRange(ctx,sumRange.sheet,sumRange.top,sumRange.left,range.rows,range.cols);
    if (sumRange.rows !== range.rows || sumRange.cols !== range.cols) fail('#VALUE!');
    let total = 0;
    range.values.forEach((value, i) => {
      if (!matches(value)) return;
      const item = checked(sumRange.values[i]);
      if (typeof item === 'number') total += item;
    });
    return finite(total);
  }
  if (name === 'VLOOKUP') {
    arity(3, 4);
    const lookup = checked(args[0]), range = asRange(args[1]), column = Math.trunc(num(2));
    if (column < 1) fail('#VALUE!');
    if (column > range.cols) fail('#REF!');
    const approximate = args.length < 4 ? true : bool(3);
    const pattern = typeof lookup === 'string' ? wildcardRegex(lookup) : null;
    const exactMatch = value => pattern ? typeof value === 'string' && pattern.test(value) : compare(value, lookup) === 0;
    let selected = -1;
    for (let r = 0; r < range.rows; r++) {
      const value = range.values[r * range.cols];
      if (value instanceof FormulaError||value===BLANK||typeof value!==typeof lookup) continue;
      if (!approximate && exactMatch(value)) { selected = r; break; }
      if (approximate && compare(value, lookup) <= 0) selected = r;
    }
    if (selected < 0) fail('#N/A');
    const result = checked(range.values[selected * range.cols + column - 1]);
    return result === BLANK ? 0 : result;
  }
  if (name === 'XLOOKUP') {
    arity(3, 6);
    const lookup = checked(args[0]), range = asRange(args[1]), result = asRange(args[2]),vertical=range.cols===1;
    if ((range.rows > 1 && range.cols > 1) || (vertical?result.rows!==range.rows:result.cols!==range.cols)) fail('#VALUE!');
    const mode = args.length > 4 ? Math.trunc(num(4)) : 0;
    const search = args.length > 5 ? Math.trunc(num(5)) : 1;
    if (![0, -1, 1, 2].includes(mode) || ![1, -1, 2, -2].includes(search)) fail('#VALUE!');
    let selected = -1, best;
    const indexes = Array.from({ length: range.values.length }, (_, index) => index);
    if (search < 0) indexes.reverse();
    for (const i of indexes) {
      const value = range.values[i];
      if(nodes[0].omitted){if(value===BLANK){selected=i;break;}continue;}
      if (value instanceof FormulaError||value===BLANK||typeof value!==typeof lookup) continue;
      const order = compare(value, lookup);
      if (mode === 2 ? typeof lookup === 'string' && typeof value === 'string' && wildcardRegex(lookup).test(value) : order === 0) { selected = i; break; }
      if ((mode === -1 && order < 0) || (mode === 1 && order > 0)) {
        if (best === undefined || (mode === -1 ? compare(value, best) > 0 : compare(value, best) < 0)) { selected = i; best = value; }
      }
    }
    if (selected < 0) return args.length > 3&&!nodes[3].omitted ? evaluate(nodes[3]) : fail('#N/A');
    const rows=vertical?1:result.rows,cols=vertical?result.cols:1,values=[];
    for(let r=0;r<rows;r++)for(let c=0;c<cols;c++){const v=result.values[(vertical?selected:r)*result.cols+(vertical?c:selected)];values.push(v===BLANK?0:v);}
    return values.length===1?checked(values[0]):{kind:'range',dynamic:true,rows,cols,values};
  }
  if (name === 'TODAY') {
    arity(0); const now = new Date(); return ctx.calendar.dateSerial(now.getFullYear(), now.getMonth() + 1, now.getDate());
  }
  if (name === 'DATE') {
    arity(3); let year = Math.trunc(num(0));
    if (year >= 0 && year < 1900) year += 1900;
    if (year < 0 || year > 9999) fail('#NUM!');
    const month = Math.trunc(num(1)), day = Math.trunc(num(2));
    if (year === 1900 && month === 2 && day === 29) return 60-ctx.dateOffset;
    return ctx.calendar.dateSerial(year, month, day);
  }
  if (['YEAR', 'MONTH', 'DAY'].includes(name)) {
    arity(1); return ctx.calendar.serialParts(args[0])[name.toLowerCase()];
  }
  return fail('#NAME?','unsupported');
}

function publicValue(value) {
  value = checked(value);
  return value === BLANK ? '' : typeof value === 'number' ? finite(value) : value;
}
function guard(callback) {
  try { return publicValue(callback()); } catch (error) { return error instanceof CalculationLimit ? '#NUM!' : error instanceof FormulaError ? error.code : '#VALUE!'; }
}
function detailedGuard(callback){try{return {value:publicValue(callback()),error:null};}catch(error){const code=error instanceof CalculationLimit?'#NUM!':error instanceof FormulaError?error.code:'#VALUE!',result={value:code,error:code};if(error.cacheSource)Object.defineProperty(result,CACHE_SOURCE,{value:error.cacheSource});return result;}}

// The renderer may show literals without waiting for the calculation worker.
export function cellLiteralResult(raw){return detailedGuard(()=>literal(raw));}

export function evaluateCell(workbook, sheetId, ref) {
  return createEvaluator(workbook,sheetId)(ref);
}

export function evaluateFormula(workbook, sheetId, formula, options={}) {
  return guard(() => {
    const ctx = context(workbook, sheetId);
    if(options.position&&validPosition(options.position.r,options.position.c))ctx.position=options.position;
    prepareSpills(ctx);ctx.steps=0;
    const node=new Parser(String(formula)).parse();
    const result = checked(runCalculation(ctx,()=>evaluateNode(node, ctx, 0)));
    return result === BLANK ? 0 : result;
  });
}

/** Evaluate an array expression for range consumers such as validation lists. */
export function evaluateFormulaArray(workbook,sheetId,formula,options={}){
  try{const ctx=context(workbook,sheetId);ctx.arrayMode=true;if(options.position&&validPosition(options.position.r,options.position.c))ctx.position=options.position;
    prepareSpills(ctx);ctx.steps=0;
    const node=new Parser(String(formula)).parse(),result=asRange(runCalculation(ctx,()=>evaluateNode(node,ctx,0)));
    return {rows:result.rows,cols:result.cols,values:result.values.map(value=>guard(()=>value))};
  }catch(error){return {rows:1,cols:1,values:[error instanceof CalculationLimit?'#NUM!':error instanceof FormulaError?error.code:'#VALUE!'],error:true};}
}

export function formulaReference(workbook,sheetId,formula,options={}){
  try{const ctx=context(workbook,sheetId);if(options.position&&validPosition(options.position.r,options.position.c))ctx.position=options.position;const node=new Parser(String(formula)).parse();
    const result=runCalculation(ctx,()=>referenceMetadata(node,ctx,child=>evaluateNode(child,ctx,0)));if(!result.sheet)return null;
    return {sheetId:result.sheet.id,range:{r1:result.top,r2:result.top+result.rows-1,c1:result.left,c2:result.left+result.cols-1}};
  }catch{return null;}
}
export function rewriteTableFormula(formula,{tableName,newTableName=tableName,columns,implicit=false,materialize,allowBare=true}={}){
  const offset=formula.startsWith('=')?1:0;let tokens;try{tokens=tokenize(formula.slice(offset));}catch{return formula;}const patches=[];
  for(let i=0;i<tokens.length;i++){
    const token=tokens[i],named=token.type==='word'&&token.value.toLocaleLowerCase()===tableName?.toLocaleLowerCase()&&!['(','!'].includes(tokens[i+1]?.value),following=named&&tokens[i+1]?.type==='structured'?tokens[i+1]:null,local=token.type==='structured'&&implicit&&tokens[i-1]?.type!=='word';
    if(!following&&!local&&!(named&&allowBare))continue;const selector=following?.value||(local?token.value:'[#Data]'),changed=rewriteStructuredSelector(selector,columns);let value;
    const qualified=named&&tokens[i-1]?.value==='!'&&['word','sheet'].includes(tokens[i-2]?.type);
    if(changed===null||newTableName===null&&!materialize)value='#REF!';else if(materialize)value=materialize({selector,tableName:named?tableName:null,sheetName:qualified?tokens[i-2].value:undefined})||'#REF!';
    else value=(named?newTableName:'')+(following||local?changed:'');
    patches.push({start:(materialize&&qualified?tokens[i-2]:token).start+offset,end:(following||token).end+offset,value});if(following)i++;
  }
  for(const p of patches.reverse())formula=formula.slice(0,p.start)+p.value+formula.slice(p.end);return formula;
}

export function absoluteFormula(formula,ownerSheet){
  const offset=formula.startsWith('=')?1:0,tokens=tokenize(formula.slice(offset)),patches=[];let previous;
  for(const range of wholeReferences(tokens))for(const [i,point] of [range.first,range.last].entries()){const prefix=i===0&&!point.explicitSheet&&ownerSheet?"'"+ownerSheet.replace(/'/g,"''")+"'!":'';patches.push({start:point.token.start+offset,end:point.token.end+offset,value:prefix+'$'+(range.axis==='c'?colName(point.index):point.index+1)});}
  for(let i=0;i<tokens.length;i++){
    const token=tokens[i],pos=token.type==='word'&&parseAddress(token.value);if(!pos||['(','!'].includes(tokens[i+1]?.value))continue;
    const explicit=tokens[i-1]?.value==='!',inherited=tokens[i-1]?.value===':'&&previous?.index===i-2?previous.sheet:null;
    const sheet=explicit?tokens[i-2]?.value:inherited||ownerSheet,ref='$'+colName(pos.c)+'$'+(pos.r+1),prefix=!explicit&&!inherited&&sheet?"'"+sheet.replace(/'/g,"''")+"'!":'';
    patches.push({start:token.start+offset,end:token.end+offset,value:prefix+ref});previous={index:i,sheet};
  }
  for(const {start,end,value} of patches.sort((a,b)=>b.start-a.start))formula=formula.slice(0,start)+value+formula.slice(end);return formula;
}

/** Returns a recalculation session for rendering many cells with a shared cache. */
export function createEvaluator(workbook, sheetId) {
  let ctx;
  try { ctx = context(workbook, sheetId); } catch { const invalid=()=> '#REF!';invalid.result=()=>({value:'#REF!',error:'#REF!'});return invalid; }
  const views=new Map();
  const forSheet=id=>{
    if(views.has(id))return views.get(id);
    const target=workbook.sheets.find(s=>s.id===id);if(!target)fail('#REF!');
    const detailed=ref=>{
      const external=externalEvaluators.get(unwrap(workbook));if(external?.result)return external.result(id,ref);
      const result=detailedGuard(()=>{prepareSpills(ctx);ctx.steps=0;return runCalculation(ctx,()=>readCell(ctx,target,ref));});
      const p=parseAddress(ref),spill=p&&ctx.spills?.indices.get(id)?.at(p)||p&&ctx.spills&&spillIndex(ctx,target).at(p);
      if(spill?.cached){const saved=spill.result.values[(p.r-spill.r1)*spill.result.cols+p.c-spill.c1];result.cached=true;result.stale=!!spill.stale;result.cachedValue=guard(()=>saved);result.cachedError=saved instanceof FormulaError?saved.code:null;}
      const cell=target.cells[ref];
      if(!result.cached&&result.error==='#NAME?'&&result[CACHE_SOURCE]&&cell?.cachedValue!==undefined&&(!cell.cachedFormula||cell.cachedFormula===cell.raw)){
        result.cached=true;result.stale=workbook.referenceCachesValid===false;result.cachedValue=cell.cachedValue;result.cachedError=cell.cachedError?String(cell.cachedValue):null;result.cacheSource=result[CACHE_SOURCE];
      }
      return result;
    };
    const evaluate=ref=>detailed(ref).value;evaluate.result=detailed;evaluate.forSheet=forSheet;
    evaluate.spills=({includeBlocked=false}={})=>{
      prepareSpills(ctx);
      if(externalEvaluators.has(unwrap(workbook)))return calculatedArrayRegions(target);
      return [...spillState(ctx).anchors.values()].filter(a=>a.sheetId===id&&(includeBlocked||!a.blocked)).map(({result,...region})=>region);
    };
    evaluate.spillAt=ref=>{prepareSpills(ctx);const p=parseAddress(ref);if(!p)return null;const a=spillIndex(ctx,target).at(p);if(!a)return null;const {result,...region}=a;return region;};
    evaluate.isComputed=ref=>{const p=parseAddress(ref);if(!p)return false;const external=externalEvaluators.get(unwrap(workbook));if(external?.isComputed)return external.isComputed(id,ref);prepareSpills(ctx);return !!arraysFor(ctx,target).at(p)||!!spillIndex(ctx,target).at(p);};
    views.set(id,evaluate);return evaluate;
  };
  return forSheet(sheetId);
}

function arrayFormulaSyntax(formula,xlsx){
  const offset=formula.startsWith('=')?1:0,body=formula.slice(offset);let root;
  try{root=new Parser(body).parse();}catch{return formula;}
  const operators=[],visit=node=>{
    if(!node)return;
    if(xlsx?['spill','implicit'].includes(node.type):node.type==='call'&&node.args.length===1&&['SINGLE','ANCHORARRAY'].includes(normalizeFunctionName(node.name)))operators.push(node);
    for(const key of ['node','left','right'])if(node[key])visit(node[key]);for(const child of node.args||node.values||[])visit(child);
  };visit(root);
  if(!operators.length)return formula;
  const unparenthesize=text=>{
    while(text.startsWith('(')&&text.endsWith(')')){const inner=text.slice(1,-1);try{new Parser(inner).parse();}catch{break;}text=inner;}
    return text;
  };
  const render=(start,end)=>{
    let text='',cursor=start;
    for(const n of operators.filter(n=>n.sourceStart>=start&&n.sourceEnd<=end).sort((a,b)=>a.sourceStart-b.sourceStart||b.sourceEnd-a.sourceEnd)){
      if(n.sourceStart<cursor)continue;
      text+=body.slice(cursor,n.sourceStart);
      if(xlsx)text+='_xlfn.'+(n.type==='spill'?'ANCHORARRAY':'SINGLE')+'('+unparenthesize(render(n.node.sourceStart,n.node.sourceEnd))+')';
      else {const content=unparenthesize(render(n.argsStart,n.argsEnd)),plain=['ref','name','whole','structured','spill','call','referenceOp'].includes(n.args[0].type);text+=normalizeFunctionName(n.name)==='ANCHORARRAY'?(plain?content:'('+content+')')+'#':'@'+(plain?content:'('+content+')');}
      cursor=n.sourceEnd;
    }
    return text+body.slice(cursor,end);
  };
  return (offset?'=':'')+render(0,body.length);
}
export function formulaHasExternalReferences(formula){
  try{const tokens=tokenize(String(formula).replace(/^=/,''));return tokens.some((t,i)=>(['word','sheet'].includes(t.type)&&tokens[i+1]?.value==='!'&&/\[[^\]]+\]/.test(t.value))||(t.type==='structured'&&/^\[[^\]]+\]$/.test(t.value)&&(tokens[i+1]?.value==='!'||tokens[i+2]?.value==='!')));}catch{return false;}
}
export function formulaHasDynamicArrays(formula){
  try{const tokens=tokenize(String(formula).replace(/^=/,''));return tokens.some((t,i)=>t.value==='#'||t.type==='word'&&tokens[i+1]?.value==='('&&['FILTER','SORT','UNIQUE','SEQUENCE','ANCHORARRAY'].includes(normalizeFunctionName(t.value)));}catch{return false;}
}
// Conservative syntax-only check for pending edit constraints. No worksheet
// values are calculated on the renderer while waiting for worker spill bounds.
export function formulaCanSpill(formula){if(!String(formula).startsWith('='))return false;try{return mayReturnArray(new Parser(String(formula)).parse());}catch{return false;}}
export function formulaForXlsx(formula,originalFormula,contextTable) {
  formula=arrayFormulaSyntax(formula,true);
  const offset=formula.startsWith('=')?1:0;
  let tokens;try{tokens=tokenize(formula.slice(offset));}catch{return formula;}
  const prefixes=new Map();if(originalFormula){try{const original=tokenize(originalFormula.replace(/^=/,''));original.forEach((token,i)=>{if(token.type==='word'&&original[i+1]?.value==='('&&/_(?:xlfn|xlws)\./i.test(token.value))prefixes.set(normalizeFunctionName(token.value),token.value);});}catch{}}
  const patches=[];
  tokens.forEach((token,i)=>{
    if(token.type==='structured'){
      const parts=structuredParts(token.value),previous=tokens[i-1],qualified=previous?.type==='word'&&previous.end===token.start,external=['word','sheet'].includes(tokens[i+1]?.type)&&tokens[i+2]?.value==='!';
      if(!parts||external)return;
      const local=!qualified&&contextTable&&parts.columns.every(column=>contextTable.columns.some(c=>c.name.toLocaleLowerCase()===column.name.toLocaleLowerCase()));
      let selector=token.value;
      if(parts.flags.size===1&&parts.flags.has('#thisrow')){const names=parts.columns.map(column=>'['+escapeColumn(column.name)+']');selector=names.length?'[[#This Row],'+names.join(parts.span?':':',')+']':'[#This Row]';}
      const value=(local?contextTable.name:'')+selector;
      if(value!==token.value)patches.push({at:token.start+offset,end:token.end+offset,value});return;
    }
    if(token.type!=='word'||tokens[i+1]?.value!=='(')return;
    const original=prefixes.get(normalizeFunctionName(token.value));
    if(original&&!/_(?:xlfn|xlws)\./i.test(token.value))patches.push({at:token.start+offset,end:token.end+offset,value:original});
    else if(XLSX_FUTURE_FUNCTIONS.has(token.value.toUpperCase()))patches.push({at:token.start+offset,end:token.start+offset,value:['FILTER','SORT'].includes(token.value.toUpperCase())?'_xlfn._xlws.':'_xlfn.'});
  });
  for(const {at,end,value} of patches.reverse())formula=formula.slice(0,at)+value+formula.slice(end);
  return formula;
}

function formatDateValue(value, pattern, dateOffset=0) {
  const fraction = ((value % 1) + 1) % 1;
  const fractionCode=pattern.replace(/"[^"]*"|\\./g,'').match(/s{1,2}\]?\.([0#?]+)/i)?.[1],precision=Math.min(9,fractionCode?.length||0),scale=10**precision,ticks=Math.round(fraction*86400*scale),roundedSeconds=Math.floor(ticks/scale),seconds=roundedSeconds%86400,carry=roundedSeconds>=86400&&/[hs]/i.test(pattern.replace(/"[^"]*"|\\./g,''))?1:0;
  const { year, month, day } = serialParts(Math.floor(value)+carry+dateOffset);
  const hour = Math.floor(seconds / 3600), minute = Math.floor(seconds / 60) % 60, second = seconds % 60;
  const pad = number => String(number).padStart(2, '0');
  const date = new Date(Date.UTC(year,month-1,1));
  const weekday=['Sunday','Monday','Tuesday','Wednesday','Thursday','Friday','Saturday'][((Math.floor(value)+carry+dateOffset+6)%7+7)%7];
  const hasAmPm = /AM\/PM|A\/P/i.test(pattern);
  const tokens = [...pattern.matchAll(/"[^"]*"|\\.|_.|\*.|\[[^\]]*\]|AM\/PM|A\/P|yyyy|yy|mmmmm|mmmm|mmm|mm|m|dddd|ddd|dd|d|hh|h|ss|s|\.[0#?]+|./gi)];
  let previousTimeUnit = '';
  return tokens.map((match, index) => {
    const token = match[0], lower = token.toLowerCase();
    if (token.startsWith('"')) return token.slice(1, -1);
    if (token.startsWith('\\')) return token.slice(1);
    if(token.startsWith('_'))return ' ';if(token.startsWith('*'))return '';
    if (lower === '[h]' || lower === '[hh]') { previousTimeUnit = 'h'; return String(Math.floor((Math.floor(value)*86400+roundedSeconds)/3600)).padStart(lower === '[hh]' ? 2 : 1, '0'); }
    if (lower === '[m]' || lower === '[mm]') {previousTimeUnit='minute';return String(Math.floor((Math.floor(value)*86400+roundedSeconds)/60)).padStart(lower === '[mm]' ? 2 : 1, '0');}
    if (lower === '[s]' || lower === '[ss]') return String(Math.floor(value)*86400+roundedSeconds).padStart(lower === '[ss]' ? 2 : 1, '0');
    if (token.startsWith('[')) return '';
    if (lower === 'am/pm') return hour >= 12 ? token.slice(3) : token.slice(0,2);
    if (lower === 'a/p') return hour >= 12 ? token.slice(2) : token.slice(0,1);
    if (lower === 'yyyy') return String(year);
    if (lower === 'yy') return String(year).slice(-2);
    if (lower === 'mmmmm') return date.toLocaleString('en-US', { month: 'long', timeZone: 'UTC' }).slice(0,1);
    if (lower === 'mmmm') return date.toLocaleString('en-US', { month: 'long', timeZone: 'UTC' });
    if (lower === 'mmm') return date.toLocaleString('en-US', { month: 'short', timeZone: 'UTC' });
    if (lower === 'mm' || lower === 'm') {
      const nextUnit = tokens.slice(index + 1).map(item => item[0].toLowerCase()).find(item => /^(?:h{1,2}|m{1,4}|s{1,2}|d{1,4}|y{2,4})$/.test(item));
      const isMinute = previousTimeUnit === 'h' || nextUnit === 's' || nextUnit === 'ss';
      previousTimeUnit = isMinute ? 'minute' : 'month';
      return lower === 'mm' ? pad(isMinute ? minute : month) : String(isMinute ? minute : month);
    }
    if (lower === 'dddd' || lower === 'ddd') return lower==='dddd'?weekday:weekday.slice(0,3);
    if (lower === 'dd' || lower === 'd') { previousTimeUnit = 'd'; return lower === 'dd' ? pad(day) : String(day); }
    if (lower === 'hh' || lower === 'h') { previousTimeUnit = 'h'; const displayHour = hasAmPm ? hour % 12 || 12 : hour; return lower === 'hh' ? pad(displayHour) : String(displayHour); }
    if (lower === 'ss' || lower === 's') { previousTimeUnit = 's'; return lower === 'ss' ? pad(second) : String(second); }
    if(/^\.[0#?]+$/.test(token)&&fractionCode){let digits=String(ticks%scale).padStart(precision,'0');while(digits.endsWith('0')&&token[digits.length]==='#')digits=digits.slice(0,-1);return digits?'.'+digits:'';}
    return token;
  }).join('');
}

export function formatValue(value, style = {}, options = {}) {
  if (value === null || value === undefined || value === '') return '';
  if (typeof value === 'boolean') return value ? 'TRUE' : 'FALSE';
  if(options.error)return String(value);
  const format=effectiveNumberFormat(style),selected=selectNumberSection(format,value);
  if(typeof value!=='number')return formatTextSection(value,selected.section);
  if(!Number.isFinite(value))return String(value);
  const decimals = typeof style === 'object' && Number.isInteger(style.decimals) ? Math.max(0, Math.min(12, style.decimals)) : null;
  if(selected.section&&numberFormatKind(selected.section.code)==='date'){
    try {
      if(value<0)return '########';return formatDateValue(value,selected.section.code,options.date1904?1462:0);
    } catch { return '########'; }
  }
  return formatNumericSection(selected.value,selected.section,{negative:selected.negative,decimals});
}

/** Rewrite references after a contiguous row/column insertion or deletion.
 * Absolute locks affect copying, not structural edits. Sheet qualifiers and
 * original formula whitespace are retained. Deleted ranges contract in place.
 */
export function transformFormulaReferences(formula, { axis, index, delta, targetSheet, ownerSheet }) {
  if (typeof formula !== 'string' || !['r', 'c'].includes(axis) || !Number.isInteger(index) || index < 0 || !Number.isInteger(delta)||!delta||Math.abs(delta)>(axis==='r'?MAX_ROWS:MAX_COLS)) return formula;
  const offset = formula.startsWith('=') ? 1 : 0;
  let tokens;
  try { tokens = tokenize(formula.slice(offset)); } catch { return formula; }
  const patches = [];
  const target = String(targetSheet).toLowerCase();
  const count=Math.abs(delta),end=index+count-1,limit=axis==='r'?MAX_ROWS:MAX_COLS;
  const moved=n=>n<index?n:delta<0&&n<=end?-1:n+delta;
  const rangeCoordinates=(n1,n2)=>{
    const low=Math.min(n1,n2),high=Math.max(n1,n2);let lo,hi;
    if(delta>0){lo=moved(low);hi=low!==high&&high===limit-1?high:moved(high);if(lo>=limit||hi>=limit)return null;}
    else {if(low>=index&&high<=end)return null;lo=low<index?low:low>end?low-count:index;hi=high>end?high-count:high<index?high:index-1;}
    return n1<=n2?[lo,hi]:[hi,lo];
  };
  for(const range of wholeReferences(tokens))if(range.axis===axis&&String(range.first.sheet||ownerSheet).toLowerCase()===target&&String(range.last.sheet||ownerSheet).toLowerCase()===target){
    const {first,last,limit}=range,point=(p,n)=>{const replacement=(p.locked?'$':'')+(axis==='c'?colName(n):n+1);if(n<0||n>=limit)return false;if(replacement!==String(p.token.value))patches.push({start:p.token.start,end:p.token.end,replacement});return true;};
    const next=rangeCoordinates(first.index,last.index);if(!next)patches.push({start:first.start,end:last.token.end,replacement:'#REF!'});else {point(first,next[0]);point(last,next[1]);}
  }
  const readReference = (start, inheritedSheet) => {
    let at = start, token = tokens[at], explicitSheet = null;
    if (!token) return null;
    if ((token.type === 'word' || token.type === 'sheet') && tokens[at + 1]?.value === '!') {
      explicitSheet = token.value; at += 2; token = tokens[at];
    }
    if (token?.type !== 'word' || tokens[at + 1]?.value === '(' || tokens[at + 1]?.value === '!') return null;
    const position = parseAddress(token.value);
    if (!position) return null;
    const locks = /^(\$?)[A-Za-z]+(\$?)/.exec(token.value);
    return { position, token, start: tokens[start].start, end: token.end, next: at + 1, sheet: explicitSheet ?? inheritedSheet ?? ownerSheet, colLock: locks[1], rowLock: locks[2] };
  };
  const patchCoordinate = (ref, n) => {
    const r = axis === 'r' ? n : ref.position.r, c = axis === 'c' ? n : ref.position.c;
    const replacement = validPosition(r, c) ? `${ref.colLock}${colName(c)}${ref.rowLock}${r + 1}` : '#REF!';
    if (replacement !== ref.token.value) patches.push({ start: ref.token.start, end: replacement==='#REF!'&&tokens[ref.next]?.value==='#'?ref.token.end+1:ref.token.end, replacement });
  };
  const patchSingle = ref => {
    if (String(ref.sheet).toLowerCase() !== target) return;
    const n = ref.position[axis];
    if (n < index) return;
    patchCoordinate(ref,moved(n));
  };
  for (let at = 0; at < tokens.length;) {
    const first = readReference(at);
    if (!first) { at++; continue; }
    const last = tokens[first.next]?.value === ':' ? readReference(first.next + 1, first.sheet) : null;
    if (last && String(first.sheet).toLowerCase() === target && String(last.sheet).toLowerCase() === target) {
      const n1 = first.position[axis], n2 = last.position[axis];
      const next=rangeCoordinates(n1,n2);if(!next)patches.push({start:first.start,end:last.end,replacement:'#REF!'});else {patchCoordinate(first,next[0]);patchCoordinate(last,next[1]);}
    } else {
      patchSingle(first);
      if (last) patchSingle(last);
    }
    at = last ? last.next : first.next;
  }
  let result = formula;
  for (const patch of patches.sort((a, b) => b.start - a.start)) result = result.slice(0, patch.start + offset) + patch.replacement + result.slice(patch.end + offset);
  return result;
}

// Rewrite explicit sheet references, leaving strings (including INDIRECT text) untouched.
// A null newName permanently invalidates references to a deleted worksheet.
export function rewriteSheetReferences(formula, oldName, newName) {
  const offset = formula.startsWith('=') ? 1 : 0;
  let tokens;
  try { tokens = tokenize(formula.slice(offset)); } catch { return formula; }
  const patches = [], target = oldName.toLowerCase();
  for (let i = 0; i < tokens.length - 2; i++) {
    const token = tokens[i];
    if (!['word', 'sheet'].includes(token.type) || tokens[i + 1].value !== '!' || token.value.toLowerCase() !== target) continue;
    if (newName !== null) {
      patches.push({start: token.start, end: token.end, value: "'" + newName.replaceAll("'", "''") + "'"});
      continue;
    }
    let end = i + 2;
    // Consume an inherited range endpoint as part of the invalid reference.
    if (tokens[end + 1]?.value === ':') {
      if (tokens[end + 3]?.value === '!' && tokens[end + 2].value.toLowerCase() === target && parseAddress(tokens[end + 4]?.value)) end += 4;
      else if (parseAddress(tokens[end + 2]?.value) && tokens[end + 3]?.value !== '!') end += 2;
    }
    if(tokens[end+1]?.value==='#')end++;
    patches.push({start: token.start, end: tokens[end].end, value: '#REF!'});
    i = end;
  }
  for (const patch of patches.reverse()) formula = formula.slice(0, patch.start + offset) + patch.value + formula.slice(patch.end + offset);
  return formula;
}

export function rewriteWorkbookSheetReferences(workbook, oldName, newName) {
  for(const named of workbook.chartNames||[])named.formula=rewriteSheetReferences(named.formula,oldName,newName);
  for (const sheet of workbook.sheets) {
    transformPreservedFeatures(sheet,{formula:f=>rewriteSheetReferences(f,oldName,newName)});
    for (const cell of Object.values(sheet.cells)) {
      if (cell.raw?.startsWith('=')) cell.raw = rewriteSheetReferences(cell.raw, oldName, newName);
    }
    for (const rule of sheet.conditionalRules || []) {
      if (rule.formulae) rule.formulae = rule.formulae.map(formula => rewriteSheetReferences(formula, oldName, newName));
    }
  }
}

export function shiftFormula(formula, dr, dc) {
  if (typeof formula !== 'string' || !formula.startsWith('=') || (!dr && !dc)) return formula;
  if (!Number.isInteger(dr) || !Number.isInteger(dc)) return formula;
  let tokens;
  try { tokens = tokenize(formula.slice(1)); } catch { return formula; }
  const patches = [];
  for(const range of wholeReferences(tokens)){const invalid=[range.first,range.last].some(p=>{const n=p.index+(p.locked?0:range.axis==='c'?dc:dr);return n<0||n>=range.limit;});if(invalid){patches.push({start:range.first.start+1,end:range.last.token.end+1,replacement:'#REF!'});continue;}for(const p of [range.first,range.last]){const n=p.index+(p.locked?0:range.axis==='c'?dc:dr);patches.push({start:p.token.start+1,end:p.token.end+1,replacement:(p.locked?'$':'')+(range.axis==='c'?colName(n):n+1)});}}
  for (let index = 0; index < tokens.length; index++) {
    const token = tokens[index];
    if (token.type !== 'word' || tokens[index + 1]?.value === '!' || tokens[index + 1]?.value === '(') continue;
    const match = /^(\$?)([A-Za-z]{1,3})(\$?)([1-9]\d*)$/.exec(token.value);
    if (!match) continue;
    const pos = parseAddress(token.value);
    if (!pos) continue;
    const r = pos.r + (match[3] ? 0 : dr), c = pos.c + (match[1] ? 0 : dc);
    const replacement = validPosition(r, c) ? `${match[1]}${colName(c)}${match[3]}${r + 1}` : '#REF!';
    patches.push({ start: token.start + 1, end: token.end + 1+(replacement==='#REF!'&&tokens[index+1]?.value==='#'?1:0), replacement });
  }
  let result = formula;
  for (const patch of patches.sort((a,b)=>b.start-a.start)) result = result.slice(0, patch.start) + patch.replacement + result.slice(patch.end);
  return result;
}

export function formulaForEditing(formula){
  formula=arrayFormulaSyntax(formula,false);
  let tokens;try{tokens=tokenize(formula);}catch{return formula;}
  for(let i=tokens.length-2;i>=0;i--){const t=tokens[i];if(t.type==='word'&&tokens[i+1]?.value==='('){const name=t.value.replace(/_(?:xlfn|xlws)\./gi,'');if(name!==t.value)formula=formula.slice(0,t.start)+name+formula.slice(t.end);}}
  return formula;
}
export function transposeFormula(formula,source,destination){
  if(!formula?.startsWith('='))return formula;
  let tokens;try{tokens=tokenize(formula.slice(1));}catch{return formula;}
  const patches=[];
  for(const range of wholeReferences(tokens)){const toAxis=range.axis==='c'?'r':'c',limit=toAxis==='c'?MAX_COLS:MAX_ROWS,values=[range.first,range.last].map(p=>p.index+(p.locked?0:range.axis==='c'?destination.r-source.c:destination.c-source.r));if(values.some(n=>n<0||n>=limit)){patches.push({start:range.first.start+1,end:range.last.token.end+1,value:'#REF!'});continue;}for(const [i,p] of [range.first,range.last].entries())patches.push({start:p.token.start+1,end:p.token.end+1,value:(p.locked?'$':'')+(toAxis==='c'?colName(values[i]):values[i]+1)});}
  for(let i=0;i<tokens.length;i++){
    const t=tokens[i],m=/^(\$?)([A-Za-z]{1,3})(\$?)([1-9]\d*)$/.exec(t.value);
    if(t.type!=='word'||!m||['!','('].includes(tokens[i+1]?.value))continue;
    const p=parseAddress(t.value);if(!p)continue;
    if(m[1]&&m[3])continue;
    const r=m[1]?p.c:destination.r+p.c-source.c,c=m[3]?p.r:destination.c+p.r-source.r;
    patches.push({start:t.start+1,end:t.end+1+(!validPosition(r,c)&&tokens[i+1]?.value==='#'?1:0),value:validPosition(r,c)?`${m[3]}${colName(c)}${m[1]}${r+1}`:'#REF!'});
  }
  for(const p of patches.sort((a,b)=>b.start-a.start))formula=formula.slice(0,p.start)+p.value+formula.slice(p.end);
  return formula;
}
export function moveFormulaReferences(formula,{sourceSheet,targetSheet,ownerSheet,range,dr,dc,originSheet}){
  if(typeof formula!=='string')return formula;
  const offset=formula.startsWith('=')?1:0;let tokens;try{tokens=tokenize(formula.slice(offset));}catch{return formula;}
  const patches=[],quote=name=>"'"+name.replaceAll("'","''")+"'!";
  const read=(i,inherited)=>{
    const first=tokens[i];let token=first,explicit=null;
    if(['word','sheet'].includes(token?.type)&&tokens[i+1]?.value==='!'){explicit=token.value;token=tokens[i+2];i+=2;}
    const pos=token?.type==='word'&&tokens[i+1]?.value!=='('?parseAddress(token.value):null;if(!pos)return null;
    const m=/^(\$?)[A-Za-z]+(\$?)/.exec(token.value);
    return {pos,token,start:first.start,end:token.end,next:i+1,sheet:explicit||inherited||originSheet||ownerSheet,explicit,colLock:m[1],rowLock:m[2]};
  };
  const point=(r,c,ref)=>`${ref.colLock}${colName(c)}${ref.rowLock}${r+1}`;
  const inside=p=>p.r>=range.r1&&p.r<=range.r2&&p.c>=range.c1&&p.c<=range.c2;
  for(let i=0;i<tokens.length;){
    const a=read(i);if(!a){i++;continue;}const z=tokens[a.next]?.value===':'?read(a.next+1,a.sheet):null;
    const prefix=name=>name.toLowerCase()!==ownerSheet.toLowerCase()||a.explicit||originSheet?quote(name):'';
    let value;
    if(a.sheet.toLowerCase()===sourceSheet.toLowerCase()&&(!z||z.sheet.toLowerCase()===sourceSheet.toLowerCase())){
      if(!z&&inside(a.pos))value=prefix(targetSheet)+point(a.pos.r+dr,a.pos.c+dc,a);
      if(z){
        const box={r1:Math.min(a.pos.r,z.pos.r),c1:Math.min(a.pos.c,z.pos.c),r2:Math.max(a.pos.r,z.pos.r),c2:Math.max(a.pos.c,z.pos.c)};
        const cut={r1:Math.max(box.r1,range.r1),c1:Math.max(box.c1,range.c1),r2:Math.min(box.r2,range.r2),c2:Math.min(box.c2,range.c2)};
        if(cut.r1<=cut.r2&&cut.c1<=cut.c2){
          if(inside(a.pos)&&inside(z.pos))value=prefix(targetSheet)+point(a.pos.r+dr,a.pos.c+dc,a)+':'+point(z.pos.r+dr,z.pos.c+dc,z);
          else{
            const subtract=(box,cut)=>{
              const r1=Math.max(box.r1,cut.r1),r2=Math.min(box.r2,cut.r2),c1=Math.max(box.c1,cut.c1),c2=Math.min(box.c2,cut.c2);
              if(r1>r2||c1>c2)return [box];
              return [{...box,r2:r1-1},{...box,r1:r2+1},{r1,r2,c1:box.c1,c2:c1-1},{r1,r2,c1:c2+1,c2:box.c2}].filter(b=>b.r1<=b.r2&&b.c1<=b.c2);
            };
            const moved={r1:cut.r1+dr,r2:cut.r2+dr,c1:cut.c1+dc,c2:cut.c2+dc};
            let remaining=subtract(box,cut);if(sourceSheet.toLowerCase()===targetSheet.toLowerCase())remaining=remaining.flatMap(b=>subtract(b,moved));
            const rect=(b,name)=>prefix(name)+point(b.r1,b.c1,a)+':'+point(b.r2,b.c2,z);
            value='('+[...remaining.map(b=>rect(b,sourceSheet)),rect(moved,targetSheet)].join(',')+')';
          }
        }
      }
    }
    if(value===undefined&&originSheet&&!a.explicit)value=quote(a.sheet)+formula.slice(a.token.start+offset,(z?.end??a.end)+offset);
    if(value!==undefined)patches.push({start:a.start,end:z?.end??a.end,value});
    i=z?.next??a.next;
  }
  for(const p of patches.reverse())formula=formula.slice(0,p.start+offset)+p.value+formula.slice(p.end+offset);
  return formula;
}

export function parseCSV(text) {
  if (typeof text !== 'string') throw new TypeError('CSV 텍스트가 필요합니다.');
  text = text.replace(/^\uFEFF/, '');
  if (text.length === 0) return [];
  const rows = [];
  let row = [], field = '', quoted = false, afterQuote = false, atFieldStart = true;
  const pushField = () => { row.push(field); field = ''; atFieldStart = true; afterQuote = false; };
  for (let i = 0; i < text.length; i++) {
    const ch = text[i];
    if (quoted) {
      if (ch === '"') {
        if (text[i + 1] === '"') { field += '"'; i++; }
        else { quoted = false; afterQuote = true; }
      } else field += ch;
    } else if (ch === '"' && atFieldStart) { quoted = true; atFieldStart = false; }
    else if (ch === ',') pushField();
    else if (ch === '\r' || ch === '\n') {
      pushField(); rows.push(row); row = [];
      if (ch === '\r' && text[i + 1] === '\n') i++;
    } else {
      if (afterQuote && !/\s/.test(ch)) throw new Error('CSV 따옴표 뒤에 잘못된 문자가 있습니다.');
      if (!afterQuote) field += ch;
      atFieldStart = false;
    }
  }
  if (quoted) throw new Error('CSV 따옴표가 닫히지 않았습니다.');
  if (field !== '' || row.length > 0 || !/[\r\n]$/.test(text)) { pushField(); rows.push(row); }
  return rows;
}

export function toCSV(rows) {
  if (!Array.isArray(rows)) throw new TypeError('CSV 행 배열이 필요합니다.');
  return rows.map(row => row.map(value => {
    const text = value === null || value === undefined ? '' : String(value);
    return /[",\r\n]/.test(text) ? `"${text.replace(/"/g, '""')}"` : text;
  }).join(',')).join('\r\n');
}

export function validateCell(ref, cell) {
  if(cell?.xlsxNormal!==undefined&&typeof cell.xlsxNormal!=='boolean')throw Error('기본 셀 서식 상태가 올바르지 않습니다.');
  const object=value=>value!==null&&typeof value==='object'&&!Array.isArray(value);
  if (!parseAddress(ref) || ref.includes('$') || ref !== ref.toUpperCase() || !object(cell) || typeof cell.raw !== 'string' || cell.raw.length > 32768) throw new Error(`셀 데이터가 올바르지 않습니다: ${ref}`);
  if (cell.style !== undefined && !object(cell.style)) throw new Error(`셀 서식이 올바르지 않습니다: ${ref}`);
  if (cell.cachedFormula !== undefined && (typeof cell.cachedFormula !== 'string' || cell.cachedFormula.length > 32768)) throw new Error(`저장된 수식이 올바르지 않습니다: ${ref}`);
  if(cell.cachedError!==undefined&&typeof cell.cachedError!=='boolean')throw Error(`저장된 수식 결과 종류가 올바르지 않습니다: ${ref}`);
  if(cell.xlsxProtection!==undefined&&(!object(cell.xlsxProtection)||Object.entries(cell.xlsxProtection).some(([key,value])=>!['locked','hidden'].includes(key)||typeof value!=='boolean')))throw Error(`셀 잠금 설정이 올바르지 않습니다: ${ref}`);
  if(cell.xlsxStyle!==undefined&&(!Number.isInteger(cell.xlsxStyle)||cell.xlsxStyle<0||cell.xlsxStyle>=65536))throw Error(`보존된 셀 서식이 올바르지 않습니다: ${ref}`);
  if(cell.xlsxValue!==undefined){const v=cell.xlsxValue;if(!object(v)||typeof v.raw!=='string'||v.raw.length>32768||!object(v.value)||!v.value.richText&&!v.value.hyperlink)throw Error(`보존된 셀 값이 올바르지 않습니다: ${ref}`);validatePreservedData(v,1_000_000);}
  if(cell.xlsxFormula!==undefined){const f=cell.xlsxFormula;if(!object(f)||typeof f.raw!=='string'||f.raw.length>32768||typeof f.formula!=='string'||f.formula.length>32768||f.shareType!==undefined&&f.shareType!=='array'||f.ref!==undefined&&(typeof f.ref!=='string'||!/^\$?[A-Z]+\$?\d+(?::\$?[A-Z]+\$?\d+)?$/.test(f.ref)))throw Error(`보존된 배열 수식이 올바르지 않습니다: ${ref}`);if(f.shareType==='array'){const b=tableBounds(f.ref||ref),p=parseAddress(ref);if(!b||b.r1!==p.r||b.c1!==p.c)throw Error(`배열 범위의 첫 셀이 수식 위치와 다릅니다: ${ref}`);}}
  if(cell.xlsxFormula?.dynamic!==undefined&&typeof cell.xlsxFormula.dynamic!=='boolean')throw Error('동적 배열 표식이 올바르지 않습니다.');
  if(cell.xlsxExternal!==undefined&&(!object(cell.xlsxExternal)||typeof cell.xlsxExternal.raw!=='string'||cell.xlsxExternal.raw.length>32768))throw Error('외부 참조 수식 정보가 올바르지 않습니다.');
  if(cell.xlsxMetadata!==undefined){const m=cell.xlsxMetadata;if(!object(m)||typeof m.raw!=='string'||m.raw.length>32768||['cm','vm'].some(key=>m[key]!==undefined&&(!Number.isInteger(m[key])||m[key]<0||m[key]>1000000)))throw Error('보존된 셀 메타데이터가 올바르지 않습니다.');if(m.array!==undefined&&(typeof m.array!=='string'||!parseAddress(m.array)||m.array.includes('$')||m.array!==m.array.toUpperCase()))throw Error('배열 셀 메타데이터의 원본이 올바르지 않습니다.');if(m.result!==undefined&&(!object(m.result)||typeof m.result.error!=='boolean'||!(m.result.value===null||typeof m.result.value==='boolean'||typeof m.result.value==='number'&&Number.isFinite(m.result.value)||typeof m.result.value==='string'&&m.result.value.length<=32768)))throw Error('셀 메타데이터의 원래 계산값이 올바르지 않습니다.');}
  if (cell.style) {
    if (cell.style.borders !== undefined) validateBorders(cell.style.borders);
    for (const field of ['bold', 'italic', 'underline', 'wrap', 'border']) if (cell.style[field] !== undefined && typeof cell.style[field] !== 'boolean') throw new Error(`셀 서식이 올바르지 않습니다: ${ref}`);
    for (const field of ['fontFamily', 'color', 'background', 'align', 'verticalAlign', 'format', 'numberFormat']) if (cell.style[field] !== undefined && (typeof cell.style[field] !== 'string' || cell.style[field].length > 512)) throw new Error(`셀 서식이 올바르지 않습니다: ${ref}`);
    if (cell.style.fontSize !== undefined && (typeof cell.style.fontSize !== 'number' || !Number.isFinite(cell.style.fontSize) || cell.style.fontSize <= 0 || cell.style.fontSize > 4096)) throw new Error(`글꼴 크기가 올바르지 않습니다: ${ref}`);
    if (cell.style.decimals !== undefined && (!Number.isInteger(cell.style.decimals) || cell.style.decimals < 0 || cell.style.decimals > 12)) throw new Error(`소수점 자릿수가 올바르지 않습니다: ${ref}`);
    for (const field of ['color', 'background']) if (cell.style[field] && !/^(?:#[\da-f]{3,8}|[a-z]+|(?:rgb|hsl)a?\([\d.%+,\s/-]+\))$/i.test(cell.style[field])) throw new Error(`셀 색상이 올바르지 않습니다: ${ref}`);
    if (cell.style.fontFamily && /[;{}<>]/.test(cell.style.fontFamily)) throw new Error(`글꼴 이름이 올바르지 않습니다: ${ref}`);
  }
}

export function validateWorkbookMetadata(book) {
  return validateWorkbook({...book,sheets:book.sheets.map(sheet=>({...sheet,cells:{}}))});
}

export function validateWorkbook(data) {
  const object = value => value && typeof value === 'object' && !Array.isArray(value);
  const validRange = value => {
    if (typeof value !== 'string') return false;
    const parts = value.split(':');
    if (parts.length !== 2) return false;
    const [first, last] = parts.map(parseAddress);
    return first && last && first.r <= last.r && first.c <= last.c;
  };
  if (!object(data) || !Array.isArray(data.sheets) || data.sheets.length < 1 || data.sheets.length > 100) throw new Error('유효한 통합 문서가 아닙니다.');
  if (typeof data.name !== 'string' || data.name.length > 255) throw new Error('통합 문서 이름이 올바르지 않습니다.');
  if(data.referenceCachesValid!==undefined&&typeof data.referenceCachesValid!=='boolean')throw Error('이전 계산값 상태가 올바르지 않습니다.');
  if(data.date1904!==undefined&&typeof data.date1904!=='boolean')throw new Error('통합 문서의 날짜 체계가 올바르지 않습니다.');
  const ids = new Set(), names = new Set();
  let cellCount = 0, textCount = 0;
  for (const sheet of data.sheets) {
    if (!object(sheet) || typeof sheet.id !== 'string' || !sheet.id || ids.has(sheet.id)) throw new Error('시트 ID가 올바르지 않습니다.');
    if (typeof sheet.name !== 'string' || !sheet.name.trim() || sheet.name.length > 31 || /[:\\/?*\[\]]/.test(sheet.name) || names.has(sheet.name.toLowerCase())) throw new Error('시트 이름이 올바르지 않습니다.');
    ids.add(sheet.id); names.add(sheet.name.toLowerCase());
    for(const key of ['defaultColumnWidth','defaultRowHeight'])if(sheet[key]!==undefined&&(!Number.isFinite(sheet[key])||sheet[key]<1||sheet[key]>10000))throw new Error('시트 기본 크기가 올바르지 않습니다.');
    if(sheet.hiddenSizes!==undefined){if(!object(sheet.hiddenSizes))throw Error('숨김 크기가 올바르지 않습니다.');for(const k of ['rows','cols']){if(!object(sheet.hiddenSizes[k]))throw Error('숨김 크기가 올바르지 않습니다.');for(const [i,v] of Object.entries(sheet.hiddenSizes[k]))if(!/^\d+$/.test(i)||+i>=(k==='rows'?1048576:16384)||!Number.isFinite(v)||v<0||v>10000)throw Error('숨김 크기가 올바르지 않습니다.');}}
    if(sheet.xlsxProtectionDefaults!==undefined){if(!object(sheet.xlsxProtectionDefaults)||!object(sheet.xlsxProtectionDefaults.rows)||!object(sheet.xlsxProtectionDefaults.columns))throw Error('행·열 잠금 설정이 올바르지 않습니다.');validatePreservedData(sheet.xlsxProtectionDefaults,16_000_000);}
    if(sheet.xlsxFeatures!==undefined){if(!object(sheet.xlsxFeatures))throw Error('보존된 시트 정보가 올바르지 않습니다.');for(const key of ['dataValidations','sheetProtection'])if(sheet.xlsxFeatures[key]!==undefined)validatePreservedXML(sheet.xlsxFeatures[key],key);if(sheet.xlsxFeatures.conditionalFormatting!==undefined){const rules=sheet.xlsxFeatures.conditionalFormatting;if(!Array.isArray(rules)||rules.length>10000)throw Error('보존된 조건부 서식이 올바르지 않습니다.');for(const rule of rules)validatePreservedXML(rule,'conditionalFormatting');}if(sheet.xlsxFeatures.conditionalExtensions!==undefined){const rules=sheet.xlsxFeatures.conditionalExtensions;if(!Array.isArray(rules)||rules.length>10000)throw Error('보존된 조건부 서식 확장이 올바르지 않습니다.');for(const rule of rules)validatePreservedXML(rule,'ext');}}
    if(sheet.xlsxFeatures)validateExtraSheetFeatures(sheet.xlsxFeatures);
    if(sheet.xlsxStyleDefaults!==undefined){const d=sheet.xlsxStyleDefaults;if(!object(d)||!object(d.rows)||!object(d.columns))throw Error('행·열 기본 서식이 올바르지 않습니다.');for(const [axis,values] of Object.entries(d)){if(!['rows','columns'].includes(axis))throw Error('행·열 기본 서식 종류가 올바르지 않습니다.');for(const [key,id] of Object.entries(values))if(!/^(?:0|[1-9]\d*)$/.test(key)||+key>=(axis==='rows'?1048576:16384)||!Number.isInteger(id)||id<0||!data.xlsxStyles?.[id]?.style)throw Error('행·열 기본 서식 참조가 올바르지 않습니다.');}validatePreservedData(d,32_000_000);}
    if(sheet.tables!==undefined)validateTables(sheet.tables);
    if(sheet.freeze!==undefined)validateFreeze(sheet.freeze);
    if(sheet.conditionalRules!==undefined)validateConditionalRules(sheet.conditionalRules);
    if(sheet.unsupportedConditionalCount!==undefined&&(!Number.isInteger(sheet.unsupportedConditionalCount)||sheet.unsupportedConditionalCount<0||sheet.unsupportedConditionalCount>10000))throw Error('조건부 서식 개수가 올바르지 않습니다.');
    if (sheet.autoFilter !== undefined) validateAutoFilter(sheet.autoFilter);
    if (sheet.pivot !== undefined) { validatePivot(sheet.pivot); if (sheet.pivot.sourceSheetId === sheet.id) throw new Error('피벗 원본은 다른 시트여야 합니다.'); }
    if(sheet.pivotImportNotice!==undefined&&(typeof sheet.pivotImportNotice!=='string'||sheet.pivotImportNotice.length>1000))throw Error('피벗 가져오기 안내가 올바르지 않습니다.');
    if (!object(sheet.cells)) throw new Error('셀 데이터가 올바르지 않습니다.');
    validateSheetKind(sheet);
    if(sheet.xlsxDrawings!==undefined)validateDrawings(sheet.xlsxDrawings);
    let hasArrays=false;for (const ref in sheet.cells) {
      const cell=sheet.cells[ref];
      if (++cellCount > MAX_DOCUMENT_CELLS) throw new Error('통합 문서의 셀 수가 제한을 초과했습니다.');
      validateCell(ref, cell);
      hasArrays||=cell.xlsxFormula?.shareType==='array'&&cell.raw.startsWith('=');
      if((textCount+=cell.raw.length)>MAX_DOCUMENT_TEXT_CHARS)throw Error('문서의 셀 텍스트 총량이 제한을 초과했습니다.');
    }
    if(hasArrays)storedArrayIndex(sheet,{validate:true});
    for (const field of ['columnWidths', 'rowHeights']) {
      if (sheet[field] === undefined) sheet[field] = {};
      if (!object(sheet[field])) throw new Error('행 또는 열 크기가 올바르지 않습니다.');
      for (const size of Object.values(sheet[field])) if (typeof size !== 'number' || !Number.isFinite(size) || size < 0 || size > 10000) throw new Error('행 또는 열 크기가 올바르지 않습니다.');
    }
    for (const field of ['merges', 'charts']) {
      if (sheet[field] === undefined) sheet[field] = [];
      if (!Array.isArray(sheet[field]) || sheet[field].length > 10000) throw new Error('시트 개체가 올바르지 않습니다.');
    }
    if (sheet.merges.some(range => !validRange(range))) throw new Error('병합 범위가 올바르지 않습니다.');
    for (const chart of sheet.charts) {
      validateChart(chart);
      if (!object(chart) || !validRange(chart.range)) throw new Error('차트 데이터 범위가 올바르지 않습니다.');
      for (const field of ['id', 'title', 'type']) if (chart[field] !== undefined && typeof chart[field] !== 'string') throw new Error('차트 속성이 올바르지 않습니다.');
      for (const field of ['width', 'height']) if (chart[field] !== undefined && (typeof chart[field] !== 'number' || !Number.isFinite(chart[field]) || chart[field] < 100 || chart[field] > 10000)) throw new Error('차트 크기가 올바르지 않습니다.');
      for (const field of ['x', 'y']) if (chart[field] !== undefined && (typeof chart[field] !== 'number' || !Number.isFinite(chart[field]) || chart[field] < 0)) throw new Error('차트 위치가 올바르지 않습니다.');
    }
  }
  if (typeof data.activeSheetId !== 'string' || !ids.has(data.activeSheetId)) throw new Error('활성 시트가 없습니다.');
  if(!data.sheets.some(s=>!s.state||s.state==='visible'))throw Error('통합 문서에는 표시되는 시트가 하나 이상 있어야 합니다.');
  const tableNames=new Set();for(const sheet of data.sheets)for(const table of sheet.tables||[]){const name=table.name.toLocaleLowerCase();if(tableNames.has(name))throw Error('통합 문서의 표 이름은 중복될 수 없습니다.');tableNames.add(name);}
  if(data.xlsxConnections!==undefined){const c=data.xlsxConnections;if(!object(c)||typeof c.root!=='string'||typeof c.type!=='string'||!c.type.endsWith('/connections')||!c.parts?.[c.root])throw Error('원래 데이터 연결 정보가 올바르지 않습니다.');validateStoredParts(c.parts);}
  if(data.xlsxPivotArchive!==undefined)validateNativePivotArchive(data.xlsxPivotArchive);
  if(data.xlsxCompatibility!==undefined)validateCompatibilityReview(data.xlsxCompatibility);
  if(data.xlsxTableStyles!==undefined){if(!Array.isArray(data.xlsxTableStyles)||data.xlsxTableStyles.length>10000)throw Error('원래 표 스타일이 올바르지 않습니다.');for(const style of data.xlsxTableStyles)validatePreservedXML(style,'tableStyle');}
  if(data.xlsxColors!==undefined)validatePreservedXML(data.xlsxColors,'colors');
  if(data.xlsxMetadata!==undefined)validateArrayMetadata(data.xlsxMetadata);
  if(data.xlsxExternalLinks!==undefined)validateExternalLinks(data.xlsxExternalLinks);
  if(data.xlsxStyles!==undefined){if(!Array.isArray(data.xlsxStyles)||data.xlsxStyles.length>65536||data.xlsxStyles.some(s=>!object(s)||!object(s.style)||!object(s.baseline)))throw Error('보존된 Excel 서식 목록이 올바르지 않습니다.');validatePreservedData(data.xlsxStyles,32_000_000);}
  if(data.xlsxDefaultStyle!==undefined&&(!Number.isInteger(data.xlsxDefaultStyle)||data.xlsxDefaultStyle<0||!data.xlsxStyles?.[data.xlsxDefaultStyle]))throw Error('통합 문서의 기본 서식이 올바르지 않습니다.');
  if(data.xlsxProperties!==undefined)validateDocumentProperties(data.xlsxProperties);
  if(data.xlsxDxfs!==undefined){if(!Array.isArray(data.xlsxDxfs)||data.xlsxDxfs.length>65536)throw Error('보존된 Excel 조건부 서식이 올바르지 않습니다.');for(const rule of data.xlsxDxfs)validatePreservedXML(rule,'dxf');}
  if(data.chartTheme!==undefined&&(typeof data.chartTheme!=='string'||data.chartTheme.length>2000000||/<!DOCTYPE|<!ENTITY/i.test(data.chartTheme)))throw new Error('차트 테마가 올바르지 않습니다.');
  if(data.chartNames!==undefined&&(!Array.isArray(data.chartNames)||data.chartNames.length>10000||data.chartNames.some(n=>!object(n)||typeof n.name!=='string'||n.name.length>255||typeof n.formula!=='string'||n.formula.length>8192||n.sheetId!==undefined&&typeof n.sheetId!=='string'||n.hidden!==undefined&&typeof n.hidden!=='boolean')))throw new Error('차트 이름 참조가 올바르지 않습니다.');
  for(const named of data.chartNames||[])if(named.sourceXML!==undefined)validatePreservedXML(named.sourceXML,'definedName');
  if(data.chartNameSheets!==undefined&&(!Array.isArray(data.chartNameSheets)||data.chartNameSheets.length>100||data.chartNameSheets.some(s=>!object(s)||typeof s.id!=='string'||typeof s.name!=='string'||s.name.length>31)))throw new Error('차트 원본 시트가 올바르지 않습니다.');
  if (data.nativeSource !== undefined) {
    const source=data.nativeSource;
    if(!object(source)||source.format!=='xlsm'||typeof source.filename!=='string'||source.filename.length>255||typeof source.base64!=='string'||source.base64.length>20*1024*1024||!/^[A-Za-z0-9+/]*={0,2}$/.test(source.base64)||!Array.isArray(source.baseline)||!source.baseline.length||!Array.isArray(source.operations)||source.operations.length>10000)throw new Error('VBA 원본 데이터가 올바르지 않습니다.');
    if(source.originToken!==undefined&&(typeof source.originToken!=='string'||source.originToken.length>150))throw new Error('VBA 출처 정보가 올바르지 않습니다.');
    validateWorkbook({name:data.name,activeSheetId:source.baseline[0].id,sheets:source.baseline,xlsxStyles:data.xlsxStyles,xlsxDefaultStyle:data.xlsxDefaultStyle});
    for(const op of source.operations)if(!object(op)||typeof op.sheetId!=='string'||!['r','c'].includes(op.axis)||!Number.isInteger(op.index)||op.index<0||op.index>=(op.axis==='r'?1048576:16384)||![-1,1].includes(op.delta))throw new Error('VBA 구조 변경 정보가 올바르지 않습니다.');
  }
  return data;
}

export function parseWorkbook(text) {
  if (typeof text !== 'string' || text.length > 100000000) throw new Error('통합 문서 크기가 제한을 초과했습니다.');
  const data = JSON.parse(text, (key, value) => {
    if (key === '__proto__' || key === 'prototype' || key === 'constructor') throw new Error('안전하지 않은 통합 문서 키입니다.');
    return value;
  });
  return validateWorkbook(data);
}

export function serializeWorkbook(workbook) {
  const text = JSON.stringify(workbook);
  parseWorkbook(text);
  return text;
}
