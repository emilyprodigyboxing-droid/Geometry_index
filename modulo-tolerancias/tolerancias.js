(function(){
'use strict';
const $=id=>document.getElementById(id);
const state={zip:null,fileName:'',sheets:[],shared:[],cells:new Map(),rows:[],entries:[]};
const escHtml=s=>String(s??'').replace(/[&<>"]/g,c=>({'&':'&amp;','<':'&lt;','>':'&gt;','"':'&quot;'}[c]));
const NS_REL='http://schemas.openxmlformats.org/officeDocument/2006/relationships';

function colToNum(col){let n=0;for(const ch of String(col).toUpperCase().trim())n=n*26+ch.charCodeAt(0)-64;return n;}
function numToCol(n){let s='';while(n>0){const m=(n-1)%26;s=String.fromCharCode(65+m)+s;n=Math.floor((n-1)/26);}return s;}
function setStatus(text,error){const el=$('toleranceTableStatus');el.textContent=text;el.className=error?'note error':'note';}
function parseXml(text){return new DOMParser().parseFromString(text,'application/xml');}
function byLocal(node,name){return Array.from(node.getElementsByTagNameNS('*',name));}

async function loadWorkbook(file){
 const zip=await JSZip.loadAsync(await file.arrayBuffer());
 const wbFile=zip.file('xl/workbook.xml');
 if(!wbFile)throw new Error('Ficheiro Excel inválido.');
 const wb=parseXml(await wbFile.async('string'));
 const rels=parseXml(await zip.file('xl/_rels/workbook.xml.rels').async('string'));
 const relMap={};
 byLocal(rels,'Relationship').forEach(r=>{relMap[r.getAttribute('Id')]=r.getAttribute('Target');});
 const sheets=byLocal(wb,'sheet').map(s=>{
  let target=relMap[s.getAttributeNS(NS_REL,'id')]||'';
  target=target.startsWith('/')?target.slice(1):'xl/'+target.replace(/^\.\//,'');
  return {name:s.getAttribute('name'),path:target};
 }).filter(s=>zip.file(s.path));
 if(!sheets.length)throw new Error('Nenhuma folha encontrada.');
 let shared=[];
 const ss=zip.file('xl/sharedStrings.xml');
 if(ss)shared=byLocal(parseXml(await ss.async('string')),'si').map(si=>byLocal(si,'t').map(t=>t.textContent).join(''));
 state.zip=zip;state.sheets=sheets;state.shared=shared;
}

async function readSheet(path){
 const doc=parseXml(await state.zip.file(path).async('string'));
 const cells=new Map();let maxRow=0;
 byLocal(doc,'c').forEach(c=>{
  const ref=c.getAttribute('r');if(!ref)return;
  const t=c.getAttribute('t');
  const v=c.getElementsByTagNameNS('*','v')[0];
  let value='';
  if(t==='s'&&v)value=state.shared[Number(v.textContent)]??'';
  else if(t==='inlineStr')value=byLocal(c,'t').map(x=>x.textContent).join('');
  else if(v)value=v.textContent;
  cells.set(ref.toUpperCase(),value);
  maxRow=Math.max(maxRow,Number(ref.replace(/\D/g,'')));
 });
 state.cells=cells;state.maxRow=maxRow;state.sheetDoc=doc;state.sheetPath=path;
}

function cell(col,row){return state.cells.get(col+row)??'';}

function parseOperation(text){
 const t=String(text||'').toUpperCase();
 let type=null;
 if(/\bSTR\b|RECT|RETIT|STRAIGHT/.test(t))type='RECTITUD';
 else if(/\bREP\b|REPET|REPEAT/.test(t))type='REPETITIVIDADE';
 else if(/\bPOS\b|POSIC|POSIT|ACCURACY/.test(t))type='POSICIONAMENTO';
 if(!type)return null;
 const m=t.match(/(?:^|[^A-Z0-9])(V1|V2|X|Y|Z|A|B|C|U)(?![A-Z0-9])/);
 return {type,axis:m?m[1]:null};
}

function autoDetect(){
 let first=null;
 for(let r=1;r<=Math.min(state.maxRow,200)&&first===null;r++){
  for(const col of ['B','A','C']){
   if(parseOperation(cell(col,r))){first=r;if(col!=='B')$('toleranceOperationColumn').value=col;break;}
  }
 }
 if(first!==null)$('toleranceFirstRow').value=first;
}

function renderPreview(){
 const rows=Math.min(state.maxRow,40);let html='<table><thead><tr><th></th>';
 const cols=14;
 for(let c=1;c<=cols;c++)html+=`<th>${numToCol(c)}</th>`;
 html+='</tr></thead><tbody>';
 for(let r=1;r<=rows;r++){
  html+=`<tr><th>${r}</th>`;
  for(let c=1;c<=cols;c++)html+=`<td>${escHtml(cell(numToCol(c),r))}</td>`;
  html+='</tr>';
 }
 $('tolerancePreview').innerHTML=html+'</tbody></table>';
}

function evaluations(){return (typeof lastEvaluationResults!=='undefined'&&Array.isArray(lastEvaluationResults))?lastEvaluationResults:[];}

function metrics(result){
 const config=result.config;
 const unit=config.angular?'arcsec':'µm';
 let value=null;
 if(config.type==='REPETITIVIDADE'&&config.mode==='BIDIRECIONAL'&&typeof chartBidirectionalRepeatability==='function'){
  value=chartBidirectionalRepeatability(result,result.rows)?.value??null;
 }
 if(value===null&&typeof chartAccuracy==='function')value=chartAccuracy(result,result.rows)?.value??null;
 return {value,unit,status:result.failures?'FAIL':'PASS',name:typeof assessmentName==='function'?assessmentName(config):config.id};
}

function buildEntries(){
 const opCol=$('toleranceOperationColumn').value.trim().toUpperCase()||'B';
 const limCol=$('toleranceLimitColumn').value.trim().toUpperCase();
 const locCol=$('toleranceLocalColumn').value.trim().toUpperCase();
 const first=Math.max(1,parseInt($('toleranceFirstRow').value,10)||11);
 const results=evaluations();
 const used=new Set();
 const previous=new Map(state.entries.map(e=>[e.row,e.manualId]));
 const entries=[];
 let blanks=0;
 for(let r=first;r<=state.maxRow&&blanks<5;r++){
  const text=String(cell(opCol,r)).trim();
  if(!text){blanks++;continue;}
  blanks=0;
  const info=parseOperation(text);
  entries.push({row:r,text,info,limit:limCol?cell(limCol,r):'',local:locCol?cell(locCol,r):'',manualId:previous.get(r)||''});
 }
 entries.forEach(e=>{
  e.result=null;
  if(e.manualId){e.result=results.find(x=>x.config.id===e.manualId)||null;if(e.result)used.add(e.result.config.id);}
 });
 entries.forEach(e=>{
  if(e.result||!e.info)return;
  const candidates=results.filter(x=>x.config.type===e.info.type&&!used.has(x.config.id)&&(!e.info.axis||x.config.axis===e.info.axis||x.config.measuredColumn===e.info.axis));
  if(candidates.length){e.result=candidates[0];used.add(e.result.config.id);}
 });
 entries.forEach(e=>{e.metrics=e.result?metrics(e.result):null;});
 state.entries=entries;
}

function reasonFor(e){
 if(!e.info)return 'Operação não reconhecida (use POS/REP/STR + eixo)';
 if(!evaluations().length)return 'Calcule as avaliações primeiro';
 return 'Sem avaliação correspondente';
}

function renderMappings(){
 const term=$('toleranceSearch').value.trim().toLowerCase();
 const axis=$('toleranceAxisFilter').value,type=$('toleranceTypeFilter').value;
 const results=evaluations();
 let html='<table class="tolerance-mapping-table"><thead><tr><th>Linha</th><th>Operação</th><th>Tol. admissível</th><th>Avaliação</th><th>Resultado</th><th>Unidade</th><th>Validação</th></tr></thead><tbody>';
 state.entries.forEach(e=>{
  if(term&&!e.text.toLowerCase().includes(term))return;
  if(axis&&e.info?.axis!==axis)return;
  if(type&&e.info?.type!==type)return;
  const opts=['<option value="">Automático</option>',...results.map(x=>`<option value="${escHtml(x.config.id)}"${e.manualId===x.config.id?' selected':''}>${escHtml(metrics(x).name)}</option>`)].join('');
  const m=e.metrics;
  const cls=m?(m.status==='PASS'?'pass':'fail'):'';
  html+=`<tr><td>${e.row}</td><td class="tolerance-operation-name">${escHtml(e.text)}</td><td>${escHtml(e.limit)}${e.local?` <span class="tolerance-hint">(local: ${escHtml(e.local)})</span>`:''}</td>`
   +`<td>${e.result?escHtml(m.name):`<span class="tolerance-hint">${escHtml(reasonFor(e))}</span>`}<br><select data-tol-row="${e.row}">${opts}</select></td>`
   +`<td>${m&&m.value!==null?m.value.toFixed(3):'—'}</td><td>${m?escHtml(m.unit):'—'}</td><td class="${cls}"><strong>${m?m.status:'—'}</strong></td></tr>`;
 });
 $('toleranceOperations').innerHTML=html+'</tbody></table>';
 $('toleranceOperations').querySelectorAll('select[data-tol-row]').forEach(sel=>sel.addEventListener('change',()=>{
  const entry=state.entries.find(x=>x.row===Number(sel.dataset.tolRow));
  entry.manualId=sel.value;refresh();
 }));
}

function summary(){
 const matched=state.entries.filter(e=>e.result).length;
 const fails=state.entries.filter(e=>e.metrics?.status==='FAIL').length;
 return `${state.entries.length} operação(ões) lida(s); ${matched} ligada(s) automaticamente às avaliações; ${fails} FAIL.`;
}

function refresh(){
 if(!state.zip)return;
 buildEntries();
 renderMappings();
 const unmatched=state.entries.length-state.entries.filter(e=>e.result).length;
 let msg=summary();
 if(!state.entries.length)msg='Nenhuma operação encontrada. Verifique a coluna e a primeira linha.';
 else if(!evaluations().length)msg+=' Calcule as avaliações para obter PASS/FAIL.';
 else if(unmatched)msg+=` ${unmatched} sem avaliação correspondente.`;
 setStatus(msg,!state.entries.length);
}

async function chooseSheet(){
 const sheet=state.sheets[$('toleranceSheet').selectedIndex]||state.sheets[0];
 await readSheet(sheet.path);
 autoDetect();
 renderPreview();
 $('toleranceImport').hidden=false;
 $('toleranceMappings').hidden=false;
 state.entries=[];
 refresh();
}

function writeCell(doc,col,row,value,isText){
 const ns=doc.documentElement.namespaceURI;
 let sheetData=doc.getElementsByTagNameNS('*','sheetData')[0];
 let rowEl=Array.from(sheetData.getElementsByTagNameNS('*','row')).find(r=>Number(r.getAttribute('r'))===row);
 if(!rowEl){
  rowEl=doc.createElementNS(ns,'row');rowEl.setAttribute('r',row);
  const next=Array.from(sheetData.getElementsByTagNameNS('*','row')).find(r=>Number(r.getAttribute('r'))>row);
  sheetData.insertBefore(rowEl,next||null);
 }
 const ref=col+row;
 let c=Array.from(rowEl.getElementsByTagNameNS('*','c')).find(x=>x.getAttribute('r')===ref);
 if(!c){
  c=doc.createElementNS(ns,'c');c.setAttribute('r',ref);
  const next=Array.from(rowEl.getElementsByTagNameNS('*','c')).find(x=>colToNum(x.getAttribute('r').replace(/\d/g,''))>colToNum(col));
  rowEl.insertBefore(c,next||null);
 }
 while(c.firstChild)c.removeChild(c.firstChild);
 c.removeAttribute('t');
 if(isText){
  c.setAttribute('t','inlineStr');
  const is=doc.createElementNS(ns,'is'),t=doc.createElementNS(ns,'t');
  t.textContent=value;is.appendChild(t);c.appendChild(is);
 }else{
  const v=doc.createElementNS(ns,'v');v.textContent=String(value);c.appendChild(v);
 }
}

async function exportWorkbook(){
 if(!state.zip)return;
 refresh();
 const resCol=$('toleranceResultColumn').value.trim().toUpperCase()||'I';
 const stCol=$('toleranceStatusColumn').value.trim().toUpperCase()||'L';
 const unitCol=numToCol(colToNum(resCol)+1);
 const doc=state.sheetDoc.cloneNode(true);
 let written=0;
 state.entries.forEach(e=>{
  if(!e.metrics)return;
  if(e.metrics.value!==null)writeCell(doc,resCol,e.row,Number(e.metrics.value.toFixed(3)),false);
  if(unitCol!==stCol&&!cell(unitCol,e.row))writeCell(doc,unitCol,e.row,e.metrics.unit,true);
  writeCell(doc,stCol,e.row,e.metrics.status,true);
  written++;
 });
 state.zip.file(state.sheetPath,new XMLSerializer().serializeToString(doc));
 const blob=await state.zip.generateAsync({type:'blob',mimeType:'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',compression:'DEFLATE'});
 const a=document.createElement('a');
 a.href=URL.createObjectURL(blob);
 a.download=state.fileName.replace(/(\.[^.]+)$/,'_preenchido$1');
 document.body.appendChild(a);a.click();a.remove();
 setTimeout(()=>URL.revokeObjectURL(a.href),2000);
 setStatus(`Excel exportado: ${written} linha(s) preenchida(s) automaticamente.`);
}

window.toleranceTablePreparePrint=function(){
 const box=$('toleranceReportContent');
 if(!state.entries.length){box.innerHTML='';return;}
 refresh();
 box.innerHTML='<table><thead><tr><th>Operação</th><th>Tol. admissível</th><th>Avaliação</th><th>Resultado</th><th>Unidade</th><th>Validação</th></tr></thead><tbody>'
  +state.entries.map(e=>`<tr><td>${escHtml(e.text)}</td><td>${escHtml(e.limit)}</td><td>${e.metrics?escHtml(e.metrics.name):'—'}</td><td>${e.metrics&&e.metrics.value!==null?e.metrics.value.toFixed(3):'—'}</td><td>${e.metrics?escHtml(e.metrics.unit):'—'}</td><td>${e.metrics?e.metrics.status:'—'}</td></tr>`).join('')+'</tbody></table>';
};

async function onFile(){
 const file=$('toleranceFile').files[0];
 if(!file)return;
 if(typeof JSZip==='undefined'){setStatus('Biblioteca JSZip não carregada.',true);return;}
 try{
  setStatus('A ler o ficheiro…');
  state.fileName=file.name;state.entries=[];
  await loadWorkbook(file);
  $('toleranceSheet').innerHTML=state.sheets.map((s,i)=>`<option value="${i}">${escHtml(s.name)}</option>`).join('');
  $('toleranceOperationColumn').value=$('toleranceOperationColumn').value||'B';
  ['toleranceOperationColumn:B','toleranceLimitColumn:C','toleranceLocalColumn:D','toleranceResultColumn:I','toleranceStatusColumn:L'].forEach(p=>{const [id,v]=p.split(':');$(id).value=v;});
  await chooseSheet();
 }catch(err){
  setStatus('Não foi possível ler o ficheiro: '+err.message,true);
 }
}

function init(){
 if(!$('toleranceFile'))return;
 $('toleranceFile').addEventListener('change',onFile);
 $('toleranceSheet').addEventListener('change',()=>chooseSheet().catch(e=>setStatus(e.message,true)));
 $('toleranceConfirmImport').addEventListener('click',refresh);
 ['toleranceOperationColumn','toleranceLimitColumn','toleranceLocalColumn','toleranceResultColumn','toleranceStatusColumn','toleranceFirstRow'].forEach(id=>$(id).addEventListener('change',refresh));
 ['toleranceSearch','toleranceAxisFilter','toleranceTypeFilter'].forEach(id=>$(id).addEventListener('input',renderMappings));
 $('toleranceExport').addEventListener('click',()=>exportWorkbook().catch(e=>setStatus('Erro ao exportar: '+e.message,true)));
 document.addEventListener('metrakys-evaluations-calculated',refresh);
}
init();
})();
