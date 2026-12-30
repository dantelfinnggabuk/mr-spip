import createApp from './app.js';
const TZ='Asia/Makassar';
const parts=(d,o)=>Object.fromEntries(new Intl.DateTimeFormat('id-ID',{timeZone:TZ,...o}).formatToParts(d).map(p=>[p.type,p.value]));
const cell=v=>{if(v==null)return '';if(v instanceof Date){const p=parts(v,{day:'numeric',month:'numeric',year:'numeric'});return `${p.day}/${p.month}/${p.year}`;}return String(v);};
function fmt(d,_tz,f){const p=parts(d,{day:'2-digit',month:'2-digit',year:'numeric',hour:'2-digit',minute:'2-digit',second:'2-digit',hourCycle:'h23'});
  const M=new Intl.DateTimeFormat('id-ID',{timeZone:TZ,month:'long'}).format(d);
  return f.replace(/yyyy|MMMM|MM|dd|HH|mm|ss/g,k=>({yyyy:p.year,MMMM:M,MM:p.month,dd:p.day,HH:p.hour,mm:p.minute,ss:p.second})[k]);}

// Tiruan Google Sheet di memori. rows: [{id, cells, dirty}]
export function sheet(cols,rows){
  const s={rows,deleted:[],
    getLastRow:()=>rows.length+1, getLastColumn:()=>cols.length, setFrozenRows(){},
    appendRow(a){rows.push({id:null,cells:cols.map((_,i)=>cell(a[i]))});},
    deleteRow(n){const [r]=rows.splice(n-2,1);if(r?.id!=null)s.deleted.push(r.id);},
    getRange(r,c,nr=1,nc=1){const g={
      getValues:()=>rows.slice(r-2,r-2+nr).map(x=>x.cells.slice(c-1,c-1+nc)),
      getValue:()=>r===1?cols[c-1]:rows[r-2]?.cells[c-1]??'',
      setValues(v){if(r>1)v.forEach((line,i)=>{const x=rows[r-2+i]??(rows[r-2+i]={id:null,cells:cols.map(()=>'')});
        line.forEach((val,j)=>{if(c-1+j<cols.length)x.cells[c-1+j]=cell(val);});x.dirty=true;});return g;},
      setValue:v=>g.setValues([[v]]), setNumberFormat:()=>g};return g;}};
  return s;
}
// Tiruan DocumentApp: mencatat isi laporan, diubah ke .docx di index.ts
function fakeDoc(){
  const blocks=[];
  const text=t=>{const o={text:String(t),style:{}};const e={setBold:v=>(o.style.bold=v,e),setItalic:v=>(o.style.italics=v,e),setFontSize:v=>(o.style.size=Math.round(v*2),e),setForegroundColor:v=>(o.style.color=v.slice(1),e)};
    return Object.assign(o,{editAsText:()=>e,setAlignment:a=>(o.align=a,o),setSpacingAfter:()=>o,setBackgroundColor:v=>(o.fill=v.slice(1),o)});};
  const body={appendParagraph:t=>{const p=text(t);blocks.push(p);return p;},appendPageBreak:()=>blocks.push({pageBreak:true}),
    appendTable:data=>{const rows=data.map(r=>r.map(text));blocks.push({rows});return {getNumRows:()=>rows.length,getRow:i=>({getNumCells:()=>rows[i].length,getCell:j=>rows[i][j]})};}};
  for(const m of ['setMarginTop','setMarginBottom','setMarginLeft','setMarginRight','setPageWidth','setPageHeight'])body[m]=()=>body;
  return {blocks,getBody:()=>body,saveAndClose(){},getId:()=>'doc'};
}
export function run(sheets){
  const state={doc:null};
  const lock={waitLock(){},releaseLock(){}};
  const fns=createApp(
    {getActiveSpreadsheet:()=>({getSheetByName:n=>sheets[n]??null}),flush(){}},
    {getScriptLock:()=>lock},{getScriptCache:()=>({get:()=>null,put(){}})},
    {getScriptTimeZone:()=>TZ},{formatDate:fmt,base64Encode:()=>''},{log(){}},
    {create:()=>(state.doc=fakeDoc()),HorizontalAlignment:{CENTER:'center',RIGHT:'right'}},
    {getFileById:()=>({setTrashed(){}})},
    {fetch:()=>({getResponseCode:()=>200,getBlob:()=>({setName:()=>({getBytes:()=>[]})})})},
    {getOAuthToken:()=>''});
  return {fns,state};
}
