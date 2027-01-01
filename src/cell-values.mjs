export const EXCEL_ERROR_VALUES=Object.freeze(['#N/A','#REF!','#VALUE!','#DIV/0!','#NUM!','#NAME?','#NULL!','#GETTING_DATA','#SPILL!','#CALC!','#FIELD!','#BLOCKED!','#UNKNOWN!','#CONNECT!','#BUSY!','#PYTHON!']);
const errorValues=new Set([...EXCEL_ERROR_VALUES,'#CYCLE!','#ERROR!']),tokens=[...errorValues].sort((a,b)=>b.length-a.length);
export const isErrorText=value=>typeof value==='string'&&errorValues.has(value);
export function readErrorToken(text){if(text[0]!=='#')return null;const upper=text.toUpperCase();return tokens.find(value=>upper.startsWith(value))||null;}

// Entry depends on the destination format. Changing a format alone never changes
// the type of an existing value, and values-only paste preserves its source type.
export const textEntryStyle=style=>style?.format==='text'||(!style?.format||style.format==='custom')&&/^@$/i.test(style?.numberFormat||'');
// Only convert well-formed thousands groups at the input boundary. Stored text
// from XLSX, quoted identifiers and formulas must keep their original types.
export function groupedNumber(raw){
  const text=raw.trim();
  if(!/^[+-]?[1-9]\d{0,2}(?:,\d{3})+(?:\.\d+)?%?$/.test(text))return raw;
  return text.replaceAll(',','');
}
// General entry must not irreversibly round an account number or other
// identifier. Keep explicitly numeric destinations and existing values numeric.
export const longIntegerText=value=>/^[+-]?\d{16,}$/.test(value.trim());
export function entryRaw(value,style){
  const raw=String(value??'');
  if(!textEntryStyle(style)){
    const normalized=groupedNumber(raw);
    const general=(!style?.format||style.format==='general')&&(!style?.numberFormat||/^General$/i.test(style.numberFormat));
    return general&&longIntegerText(normalized)?"'"+normalized:normalized;
  }
  if(!raw||raw.startsWith("'"))return raw;
  return /^[=]/.test(raw)||!Number.isNaN(Number(raw))||/^(TRUE|FALSE)$/i.test(raw)||isErrorText(raw)||/^[+-]?(?:\d+(?:\.\d*)?|\.\d+)(?:e[+-]?\d+)?%$/i.test(raw.trim())?"'"+raw:raw;
}
export function entryNumberStyle(raw,style={}){
  if(typeof raw!=='string'||style.format&&style.format!=='general'||style.numberFormat&&!/^General$/i.test(style.numberFormat))return null;
  if(!raw.trim().endsWith('%')){
    if(groupedNumber(raw)===raw||longIntegerText(groupedNumber(raw)))return null;
    const digits=raw.trim().split('.')[1]?.length||0;
    return {format:'number',numberFormat:undefined,decimals:Math.min(12,digits)};
  }
  raw=groupedNumber(raw);
  const match=/^[+-]?(?:\d+(?:\.(\d*))?|\.(\d+))%$/.exec(raw.trim());if(!match)return null;
  return {format:'percent',numberFormat:undefined,decimals:Math.min(12,(match[1]??match[2]??'').length)};
}
