'use strict';
// DEMO_ASSETS
const EPA='https://www.epa.gov/system/files/documents/2025-06/finalma0100153permitmod-2022.pdf';
const PDFHASH='3d6bd394c97001b68a3423579f7231753fdf934c864433e1fd2c4801dde8cdb4';
const names=['August 2022','September 2022','October 2022'], periods=['2022-08','2022-09','2022-10'];
const $=id=>document.getElementById(id), arr=(x,n)=>Array.from(x.getElementsByTagNameNS('*',n));
const S='http://schemas.openxmlformats.org/spreadsheetml/2006/main', R='http://schemas.openxmlformats.org/officeDocument/2006/relationships';
const HEAD=['Facility','Permit','Outfall','Parameter','Statistic','Unit','Reading 1','Reading 2','Reading 3','Reported value'];
const KEY=['lee wastewater treatment plant','ma0100153','001','total aluminum','monthly average'];
const norm=x=>String(x??'').trim().toLowerCase().replace(/\s+/g,' ');
const asBytes=str=>Uint8Array.from(atob(str),c=>c.charCodeAt(0));
const tx=new TextDecoder(), enc=new TextEncoder(), parser=new DOMParser(), serializer=new XMLSerializer();
const demoBytes=asBytes(DEMO);
let input=demoBytes,inputName='lee-sample.xlsx', month=2, pdfOkay=true, busy=0, fileEpoch={pdf:0,xlsx:0}, approved={}, pending={}, returned={}, role='operator', model=null;

function xml(zip,path){
  if(!zip[path]) throw Error('The workbook is missing a required Excel component.');
  const doc=parser.parseFromString(tx.decode(zip[path]),'application/xml');
  if(doc.querySelector('parsererror') || doc.doctype) throw Error('The workbook contains unsupported XML.');
  return doc;
}
function findSheet(zip){
  const wb=xml(zip,'xl/workbook.xml'), rel=xml(zip,'xl/_rels/workbook.xml.rels');
  const sheets=arr(wb,'sheet'), match=sheets.filter(e=>e.getAttribute('name')==='Monthly Report');
  if(match.length!==1 || sheets.some(e=>e.getAttribute('name')==='Permit Change Log')) throw Error('Use the original Monthly Report template, not an exported copy.');
  const rid=match[0].getAttributeNS(R,'id'), link=arr(rel,'Relationship').find(x=>x.getAttribute('Id')===rid);
  if(!link || link.getAttribute('TargetMode')==='External') throw Error('Cannot resolve the Monthly Report sheet.');
  const target=link.getAttribute('Target')||'', path=target.startsWith('/')?target.slice(1):'xl/'+target;
  if(!/^xl\/worksheets\/[A-Za-z0-9_.-]+\.xml$/.test(path)) throw Error('The worksheet format is unsupported.');
  return {wb,rel,sheets,path,doc:xml(zip,path)};
}
function inspect(bytes){
  if(!bytes || bytes.length>5e6) throw Error('Upload an original .xlsx workbook under 5 MB.');
  let n=0,size=0,zip;
  try{zip=fflate.unzipSync(bytes,{filter(f){size+=f.originalSize;if(++n>225||size>2e7)throw Error('large');return true;}});}catch(e){throw Error('Cannot read this workbook. Use the original .xlsx template under 5 MB.');}
  if(Object.keys(zip).some(k=>/vbaproject|^xl\/externalLinks\//i.test(k))) throw Error('Macros and external workbook links are not supported.');
  const s=findSheet(zip), strings='xl/sharedStrings.xml' in zip?arr(xml(zip,'xl/sharedStrings.xml'),'si').map(node=>arr(node,'t').map(n=>n.textContent).join('')):[];
  const worksheet=arr(s.doc,'row');
  function value(c){
    if(!c) return '';
    if(c.getAttribute('t')==='inlineStr') return arr(c,'t').map(e=>e.textContent).join('');
    const v=arr(c,'v')[0]?.textContent??'';
    return c.getAttribute('t')==='s' ? strings[Number(v)]??'' : v;
  }
  function cells(row){return Object.fromEntries(arr(row,'c').map(c=>[(c.getAttribute('r')||'').match(/^[A-Z]+/)?.[0],c]));}
  const h=worksheet.find(r=>r.getAttribute('r')==='1');
  if(!h || HEAD.some((v,i)=>v!==value(cells(h)[String.fromCharCode(65+i)]))) throw Error('The Monthly Report headers do not match the sample template.');
  if(worksheet.length>500||worksheet.some(row=>Number(row.getAttribute('r'))>500||arr(row,'c').some(c=>!/^([A-J])[1-9]\d*$/.test(c.getAttribute('r')||'')))) throw Error('Only the sample 10-column layout with up to 500 rows is supported.');
  let matches=[],other=null;
  for(const row of worksheet){
    const cell=cells(row), vals='ABCDEFGHIJ'.split('').map(l=>value(cell[l]));
    const record={row:Number(row.getAttribute('r')),node:row,vals,cells:cell};
    if(vals.slice(0,5).map((x,i)=>i===2?norm(x).padStart(3,'0'):norm(x)).every((x,i)=>x===KEY[i])) matches.push(record);
    if(vals.slice(0,3).map((x,i)=>i===2?norm(x).padStart(3,'0'):norm(x)).every((x,i)=>x===KEY[i]) && norm(vals[3])==='total suspended solids' && !other) other=record;
  }
  return {zip,...s,matches,other};
}
function status(i){
  if(busy) return ['Checking inputs','Validating the uploaded file.','warn',false];
  if(!pdfOkay) return ['Source not verified','Restore the demo files or upload the exact signed EPA Lee PDF.','warn',false];
  if(!model) return ['Workbook needs review','Use the files section below to load a supported workbook.','warn',false];
  if(model.matches.length!==1) return [model.matches.length?'Multiple matches':'No matching row',model.matches.length?'More than one workbook entry matches the permit change. Resolve this before export.':'No row matches the facility, permit, outfall, parameter and statistic.','warn',false];
  if(i===1) return ['September needs a manual check','The permit changed on September 27, partway through the month. No workbook will be exported.','warn',false];
  if(i===2 && ['G','H','I'].some(l=>{const c=model.matches[0].cells[l];return c && (arr(c,'f').length || model.matches[0].vals['ABCDEFGHIJ'.indexOf(l)]!=='');})) return ['Readings present','The matched row contains readings or formulas in input cells. Upload a blank reporting template.','warn',false];
  if(approved[i]) return ['Excel copy ready','The downloaded copy includes a Permit Change Log.','done',true];
  return i===0?['August keeps the existing entry','The month ended before the permit changed.','',true]:['October can use the updated workbook','October is the first full month after the permit changed.','',true];
}
function render(){
  const [title,copy,tone,ok]=status(month);
  const hit=model?.matches?.length===1?model.matches[0]:null, other=model?.other;
  const sent=!!pending[month], done=!!approved[month], isOperator=role==='operator';
  $('operator').setAttribute('aria-pressed',String(isOperator));
  $('reviewer').setAttribute('aria-pressed',String(!isOperator));
  $('files').hidden=!isOperator;
  if(!isOperator) $('files').open=false;
  $('month').selectedIndex=month;
  $('workfile').textContent=inputName+' · Monthly Report';
  $('row').textContent=hit?String(hit.row):'—';
  $('proposed').textContent=!hit?'Not matched':month===1?'Not changed':month===0?'Kept':ok?'Removed':'Not changed';
  $('controlLabel').textContent=other?'Total suspended solids':'Other workbook entries';
  $('controlState').textContent=other?'Unchanged':'Outside this change';
  $('formula').textContent=other?.cells?.J && arr(other.cells.J,'f').length?'The formula in cell J'+other.row+' stays in place.':'Other rows stay in place.';
  $('action').className='action '+(tone==='warn'?'warn':'');
  let heading=title, details=copy;
  if(ok && done && isOperator){
    heading='Approved by the reviewer';
    details='Switch to Reviewer if you need the Excel copy again.';
  }else if(ok && !done && sent){
    heading=isOperator?'Sent for review':'Ready for review';
    details=isOperator?'Switch to Reviewer to check the change and export Excel.':'Check the evidence and workbook change. Then approve the revised Excel copy.';
  }else if(ok && !done){
    heading=isOperator?(returned[month]?'Returned to operator':'Ready to send for review'):'Waiting for the operator';
    if(!isOperator) details='The operator needs to send this month for review before you can approve.';
  }
  $('actionTitle').textContent=heading;
  $('actionCopy').textContent=details;
  $('submitReview').hidden=!ok||!isOperator||sent||done;
  $('openReviewer').hidden=!ok||!isOperator||(!sent&&!done);
  $('approve').hidden=!ok||isOperator||!sent||done;
  $('sendBack').hidden=!ok||isOperator||!sent||done;
  $('download').hidden=!ok||isOperator||!done;
}
const xlName='Permit Change Log';
function makeWorkbook(){
  const [,,,ok]=status(month);
  if(role!=='reviewer'||!pending[month]||!ok||!model||model.matches.length!==1) throw Error('The operator must send this month before the reviewer can approve.');
  const m=model.matches[0], zip={...model.zip}, parts=findSheet(zip);
  const write=(path,doc)=>zip[path]=enc.encode(serializer.serializeToString(doc));
  if(month===2){
    const match=arr(parts.doc,'row').find(r=>Number(r.getAttribute('r'))===m.row);
    for(const c of arr(match,'c')) c.remove();
    write(parts.path,parts.doc);
  }
  const ctype=xml(zip,'[Content_Types].xml');
  const set=(e,o)=>{for(const [k,v] of Object.entries(o))e.setAttribute(k,v);return e;};
  const unique=(prefix,used)=>{for(let i=1;;i++){const key=prefix+i;if(!used.has(key))return key;}};
  const rid=unique('rId',new Set(arr(parts.rel,'Relationship').map(x=>x.getAttribute('Id'))));
  const relRoot=parts.rel.documentElement, rb=parts.rel.createElementNS(relRoot.namespaceURI,'Relationship');
  const auditTarget='worksheets/permit-change-log.xml';
  const path='xl/'+auditTarget;if(zip[path])throw Error('An audit sheet already exists in this workbook.');
  relRoot.append(set(rb,{Id:rid,Type:R+'/worksheet',Target:auditTarget}));
  const sheet=parts.wb.createElementNS(S,'sheet');
  set(sheet,{name:xlName,sheetId:String(Math.max(0,...parts.sheets.map(s=>Number(s.getAttribute('sheetId'))))+1)});
  sheet.setAttributeNS(R,'r:id',rid);
  arr(parts.wb,'sheets')[0].append(sheet);
  const ct=ctype.documentElement;
  ct.append(set(ctype.createElementNS(ct.namespaceURI,'Override'),{PartName:'/'+path,ContentType:'application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml'}));
  const audit=parser.parseFromString('<worksheet xmlns="'+S+'"><cols><col min="1" max="1" width="24" customWidth="1"/><col min="2" max="2" width="105" customWidth="1"/></cols><sheetData/></worksheet>','application/xml');
  const lines=[['Field','Value'],['Reporting month',names[month]],['Permit','MA0100153'],['Outfall','001'],['Workbook entry','Monthly Report!A'+m.row+':J'+m.row],['Decision',month===2?'Omit monthly average total aluminum entry':'Keep original entry'],['Effective date','2022-09-27'],['Evidence','Signed final amendment, page 2, Part I.A.1'],['Source',EPA+'#page=2'],['Prepared by role','Operator'],['Sent for review at',pending[month]],['Approved by role','Reviewer'],['Approved at',new Date().toISOString()]];
  for(const [i,line] of lines.entries()){
    const row=set(audit.createElementNS(S,'row'),{r:String(i+1)});
    for(const [j,value] of line.entries()){const cell=set(audit.createElementNS(S,'c'),{r:'AB'[j]+(i+1),t:'inlineStr'}), t=audit.createElementNS(S,'t'), is=audit.createElementNS(S,'is');t.textContent=value;is.append(t);cell.append(is);row.append(cell);}
    arr(audit,'sheetData')[0].append(row);
  }
  write('xl/workbook.xml',parts.wb);write('xl/_rels/workbook.xml.rels',parts.rel);write('[Content_Types].xml',ctype);write(path,audit);
  return fflate.zipSync(zip,{level:3});
}
function notice(s,error=false){$('inputMessage').textContent=s;$('inputMessage').className='notice'+(error?' error':'');}
function stale(){approved={};pending={};returned={};}
async function upload(file,kind){
  const token=++fileEpoch[kind], bit=kind==='pdf'?1:2;stale();busy|=bit;
  if(kind==='pdf') {pdfOkay=false;$('permitName').textContent=file.name;} else {inputName=file.name;model=null;$('fileName').textContent=file.name;}
  render();notice('Checking '+file.name+'…');
  try{
    if(file.size>5e6)throw Error('Choose a file under 5 MB.');
    const bytes=new Uint8Array(await file.arrayBuffer());
    if(token!==fileEpoch[kind])return;
    if(kind==='pdf'){
      if(!globalThis.crypto?.subtle)throw Error('PDF verification needs a secure browser context. Use the verified demo amendment here.');
      const hash=Array.from(new Uint8Array(await crypto.subtle.digest('SHA-256',bytes)),b=>b.toString(16).padStart(2,'0')).join('');
      if(token!==fileEpoch[kind])return;
      if(hash!==PDFHASH)throw Error('This PDF does not match the verified signed EPA Lee amendment.');
      pdfOkay=true;
    }else{model=inspect(bytes);input=bytes;}
    notice('Verified '+file.name+'.');
  }catch(e){if(token===fileEpoch[kind]){notice(e.message||'Unable to verify file.',true);}}
  finally{if(token===fileEpoch[kind]){busy&=~bit;render();}}
}
$('snippet').src='data:image/jpeg;base64,'+EVIDENCE;
$('fullProof').src='data:image/jpeg;base64,'+FULL_EVIDENCE;
function switchRole(next){role=next;render();}
$('operator').onclick=()=>switchRole('operator');
$('reviewer').onclick=()=>switchRole('reviewer');
$('openReviewer').onclick=()=>{switchRole('reviewer'); const b=$('approve').hidden?$('download'):$('approve'); if(!b.hidden)b.focus();};
$('submitReview').onclick=()=>{
  if(role!=='operator'||!status(month)[3]||pending[month]||approved[month])return;
  pending[month]=new Date().toISOString();delete returned[month];render();$('openReviewer').focus();
};
$('sendBack').onclick=()=>{
  if(role!=='reviewer'||!pending[month]||approved[month])return;
  delete pending[month];returned[month]=true;switchRole('operator');$('submitReview').focus();
};
$('month').onchange=()=>{month=$('month').selectedIndex;render();};
$('zoom').onclick=()=>$('proof').showModal();
function download(){
  const bytes=approved[month];
  if(role!=='reviewer'||!bytes||!status(month)[3])return;
  const blob=new Blob([bytes],{type:'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet'});
  const url=URL.createObjectURL(blob), a=document.createElement('a');
  a.href=url;a.download='lee-'+periods[month]+'-reviewed.xlsx';document.body.append(a);a.click();a.remove();
  setTimeout(()=>URL.revokeObjectURL(url),15000);
}
$('approve').onclick=()=>{
  if(role!=='reviewer'||!pending[month]||!status(month)[3])return;
  try{approved[month]=makeWorkbook();download();render();}
  catch(e){$('actionCopy').textContent=e.message||'Could not create the workbook.';}
};
$('download').onclick=download;
$('pdf').onchange=()=>{const f=$('pdf').files[0];if(f)void upload(f,'pdf');};
$('xlsx').onchange=()=>{const f=$('xlsx').files[0];if(f)void upload(f,'xlsx');};
$('reset').onclick=()=>{++fileEpoch.pdf;++fileEpoch.xlsx;busy=0;stale();pdfOkay=true;input=demoBytes;model=inspect(input);inputName='lee-sample.xlsx';$('permitName').textContent='Verified EPA Lee amendment · demo source';$('fileName').textContent=inputName;$('pdf').value='';$('xlsx').value='';notice('Demo inputs restored.');render();};
try{model=inspect(input);}catch(e){notice(e.message,true);}render();
