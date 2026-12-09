import * as pdfjs from 'https://cdn.jsdelivr.net/npm/pdfjs-dist@4.10.38/build/pdf.mjs';
pdfjs.GlobalWorkerOptions.workerSrc='https://cdn.jsdelivr.net/npm/pdfjs-dist@4.10.38/build/pdf.worker.mjs';
const $=id=>document.getElementById(id); let data=null, ready=false, busy=false, integralBusy=false, role=null;
Office.onReady(info=>{ready=info.host===Office.HostType.Excel; $('apply').disabled=!ready||!data;});
function warnMissing(message){const el=$('missingAlert');el.textContent=message;el.hidden=false;}
function clearMissing(){const el=$('missingAlert');el.hidden=true;el.textContent='';}
const norm=v=>String(v??'').trim().toUpperCase();
// Normaliza solo separadores y el sufijo N24; nunca busca coincidencias parciales.
function pdfTerminal(name){
 const stem=norm(name).replace(/\.PDF$/i,'').replace(/[\s_\-]+/g,'');
 const m=stem.match(/^([A-Z]{3}\d{4}FO[A-Z0-9]{2})(?:N24)?$/);
 return m?m[1]:null;
}
// Revalida el nombre del archivo real antes de cualquier extracción.
function findPdf(terminal,index=files){
 const key=pdfTerminal(String(terminal)+'.pdf');
 if(!key)return {kind:'missing',matches:[]};
 const unique=new Map();
 for(const f of index.get(key)||[]){
  if(!/\.pdf$/i.test(f.name)||pdfTerminal(f.name)!==key)continue;
  const identity=JSON.stringify([pdfLabel(f),f.size,f.lastModified]);
  if(!unique.has(identity))unique.set(identity,f);
 }
 const exact=f=>norm(f.name)===key+'.PDF';
 const matches=[...unique.values()].sort((a,b)=>(Number(b.lastModified)||0)-(Number(a.lastModified)||0)||Number(exact(b))-Number(exact(a))|| (pdfLabel(a)<pdfLabel(b)?-1:pdfLabel(a)>pdfLabel(b)?1:0));
 return {kind:matches.length?'found':'missing',matches};
}
function pdfLabel(f){return f.webkitRelativePath||f.name;}
function selectionLabel(lookup){const f=lookup.matches[0];return pdfLabel(f)+' · modificación: '+(f.lastModified?new Date(f.lastModified).toLocaleString('es-MX'):'desconocida')+(lookup.matches.length>1?' · elegido entre '+lookup.matches.length+' PDF coincidentes':'');}
function markColor(kind){return ({missing:'#FF0000',unreadable:'#FF0000',primary:'#92D050',loading:'#FFFF00'})[kind];}
const mat=v=>norm(v).replace(/^0+(?=\d)/,'');
const unit=v=>{const u=norm(v);return ['M','MT','MTS','METRO','METROS'].includes(u)?'M': ['PZA','PZAS','TERMINAL','TERMINALES'].includes(u)?'PZA':u;};

// SACRE: las cuatro columnas finales son Pry, Normal, Nocturno y Festivo.
function parseSacre(text){
 const rows=[],excluded=[];
 const clean=v=>norm(v).normalize('NFD').replace(/[\u0300-\u036f]/g,'');
 for(const line of text.split('\n')){
  const l=line.trim(); const key=l.match(/^([A-Z][A-Z0-9]{5})\s+/i)?.[1];
  if(!key||(!/^(?:FA|FC)/i.test(key)&&!(/\b(?:\d{8,9}|X{6,12})\b/i.test(l)&&/\d\s+\d+(?:\.\d+)?\s*$/.test(l))))continue;
  if(/\bGA[ZS]AS?\b/i.test(clean(l))||norm(key)==='FAI019'){excluded.push(key+' (gaza)');continue;}
  const code=l.match(/\b(\d{8,9}|X{6,12})\b/i);
  if(!code)throw Error('SACRE '+key+': código SAP no reconocido.');
  if(/^X+$/i.test(code[1])||/^0+$/.test(code[1])){excluded.push(key+' (sin material)');continue;}
  const m=l.match(/\b(PZAS?|MTS|MT|METROS?|M|TERMINALES|TERMINAL)\s+(\d+(?:,\d{3})*(?:\.\d+)?)\s+(\d+(?:,\d{3})*(?:\.\d+)?)\s+(\d+(?:,\d{3})*(?:\.\d+)?)\s+(\d+(?:,\d{3})*(?:\.\d+)?)\s*$/i);
  if(!m)throw Error('SACRE '+key+': no se reconocieron las cuatro columnas Pry/Normal/Nocturno/Festivo.');
  const qty=Number(m[3].replace(/,/g,''));if(!Number.isFinite(qty)||qty<0)throw Error('SACRE '+key+': cantidad Normal inválida.');
  if(Number(m[4].replace(/,/g,''))||Number(m[5].replace(/,/g,'')))throw Error('SACRE '+key+': cantidades nocturnas/festivas; revisar antes de importar.');
  if(!qty)continue;
  const desc=clean(l.slice(0,code.index));
  const hint=/\b(?:SUBTERRAN\w*|SUBT)\b/.test(desc)?'FN24FS':/\bAERE\w*\b/.test(desc)?'FN24FA':null;
  rows.push({key:norm(key),material:mat(code[1]),unit:unit(m[1]),qty,hint});
 }
 if(!rows.length)throw Error('SACRE sin materiales positivos en Normal.');
 return {rows,excluded};
}
function resolveTargets(rows,values,sacre=false){
 const targets=new Map();
 for(const row of rows){let matches=[];
  values.forEach((v,i)=>{if(!/^FN24[A-Z0-9]{2}$/.test(norm(v[0])))return;if(mat(v[7])===row.material&&unit(v[12])===row.unit&&(sacre||norm(v[0])===row.key))matches.push(i);});
  if(sacre&&matches.length>1&&row.hint)matches=matches.filter(i=>norm(values[i][0])===row.hint);
  if(matches.length!==1)throw Error('No hay coincidencia única en GENERADOR FIBRA: '+row.key+' / '+row.material+' / '+row.unit);
  if(!sacre&&targets.has(matches[0]))throw Error('Fila duplicada en PDF: '+row.key);
  targets.set(matches[0],(targets.get(matches[0])||0)+row.qty);
 }
 return targets;
}

let readError='';
function parse(text, filenameTerminal=null){
 text=String(text).replace(/\u00a0/g,' ').replace(/\r/g,'');
 if(!text.trim())throw Error('PDF sin texto extraíble (posible escaneo).');
 let h=text.match(/\b([A-Z]{3}[A-Z0-9]{8})\s+FOLIO\s*[:_]?\s*([A-Z]*\d+)\b/i)||text.match(/(?:^|[^A-Z0-9])N24\s*_\s*([A-Z]{3}[A-Z0-9]{8})\s*_\s*([A-Z]*\d+)\b/i);
 if(!h){
 const header=text.split(/\bFN24[A-Z0-9]{2}\b/i)[0];
 const candidates=[...new Set((header.match(/\b[A-Z]{3}\d{4}FO[A-Z0-9]{2}\b/gi)||[]).map(norm))];
 if(candidates.length>1)throw Error('Encabezado: terminal ambigua.');
 if(filenameTerminal&&candidates.length&&candidates[0]!==filenameTerminal)throw Error('Terminal del encabezado no coincide con el nombre del PDF.');
 const terminal=filenameTerminal||candidates[0];
 if(!terminal)throw Error('Terminal ausente en encabezado y nombre del archivo.');
 const line=header.split('\n').find(l=>new RegExp('\\b'+terminal+'\\b','i').test(l))||'';
 const bare=line.match(new RegExp('\\b'+terminal+'[ \t]+([A-Z]*\\d{6,15})\\b','i'));
 h=[null,terminal,bare?.[1]??null];
 }
 if(filenameTerminal&&norm(h[1])!==filenameTerminal)throw Error('Terminal del encabezado no coincide con el nombre del PDF.');
 const id=text.match(/\bID\s*[:_]?\s*(\d+)\b/i);

 if(/LISTA\s+DE\s+UNIDADES\s+MONTADAS\s+EN\s+SUPERVISI[ÓO]N/i.test(text)){const result=parseSacre(text);return {obra:norm(h[1]),folio:h[2],id:id?.[1]??null,format:'SACRE',...result};}
 const rows=[]; for(const part of text.split(/(?=\bFN24[A-Z0-9]{2}\b)/i).slice(1)){
 const key=norm(part.slice(0,6));
 const m=part.match(/\b(\d{8,9}|X{8,12})\b[\s\S]*?\b(PZAS?|MTS|MT|METROS?|M|TERMINALES|TERMINAL)\s+(\d+(?:,\d{3})*(?:\.\d+)?)(?=\s|$)/i);
 if(!m)throw Error('Fila '+key+': código SAP, unidad o cantidad no reconocidos.');
 const noMat=/^X+$/i.test(m[1]);
 if(noMat&&!/^FN24(?:S[123]|P[123V])$/.test(key))throw Error('Fila '+key+': material sin código SAP; revisar.');
 const qty=Number(m[3].replace(/,/g,''));if(!Number.isFinite(qty)||qty<0)throw Error('Fila '+key+': cantidad inválida.');
 rows.push({key,material:noMat?'0':mat(m[1]),unit:unit(m[2]),qty});}
 if(!rows.length)throw Error('No se encontraron filas FN24.');return {obra:norm(h[1]),folio:h[2],id:id?.[1]??null,rows};
}
function folioValue(v){return /^\d+$/.test(v)&&Number.isSafeInteger(Number(v))&&!/^0\d/.test(v)?Number(v):v;}
async function load(file,expected=null){if(!file||busy){data=null;readError='Lectura no disponible';return;}busy=true;data=null;readError='';$('apply').disabled=true;$('status').textContent='Leyendo PDF…';let doc;
 try{if(expected&&pdfTerminal(file.name)!==expected)throw Error('El nombre del PDF no coincide con la terminal solicitada.');doc=await pdfjs.getDocument({data:await file.arrayBuffer(),isEvalSupported:false}).promise;let pages=[];for(let n=1;n<=doc.numPages;n++){const p=await doc.getPage(n), c=await p.getTextContent();const items=c.items.filter(x=>typeof x.str==='string'&&x.str.trim()).sort((a,b)=>b.transform[5]-a.transform[5]);let lines=[];for(const x of items){let l=lines.find(l=>Math.abs(l.y-x.transform[5])<2.5);if(!l){l={y:x.transform[5],items:[]};lines.push(l);}l.items.push(x);}pages.push(lines.map(l=>l.items.sort((a,b)=>a.transform[4]-b.transform[4]).map(x=>x.str).join(' ')).join('\n'));}const fileTerminal=pdfTerminal(file.name);if(expected&&fileTerminal!==expected)throw Error('El nombre del PDF no coincide con la terminal solicitada.');data=parse(pages.join('\n'),fileTerminal);if(expected&&norm(data.obra)!==expected){data=null;throw Error('La terminal del PDF no coincide con H9.');}$('status').textContent=`Obra: ${data.obra}\nFolio: ${data.folio??'No indicado'}\nID: ${data.id}\n\n`+data.rows.map(r=>`${r.key} · ${r.material} · ${r.qty} ${r.unit}`).join('\n')+(ready?'':'\n\nAbre el complemento desde Excel para aplicar.');$('apply').disabled=!ready;}catch(e){data=null;readError=e.message;$('status').textContent='Error: '+e.message;}finally{if(doc)await doc.destroy().catch(()=>{});busy=false;}}
$('choose').onclick=()=>$('file').click();$('file').onchange=e=>{load(e.target.files[0]);e.target.value='';};$('drop').ondragover=e=>e.preventDefault();$('drop').ondrop=e=>{e.preventDefault();load(e.dataTransfer.files[0]);};
let applyError="";
async function apply(expected=null,officialId=null){applyError="";if(!data||busy){applyError="Sin datos o generador ocupado";return false;}let stage="leer plantilla";busy=true;$('apply').disabled=true;try{await Excel.run(async ctx=>{const s=ctx.workbook.worksheets.getItem('GENERADOR FIBRA'), active=ctx.workbook.worksheets.getActiveWorksheet(), r=s.getRange('A16:O53');active.load('name');r.load(['values','formulas']);await ctx.sync();if(!integralBusy&&active.name!=='GENERADOR FIBRA')throw Error('Selecciona la hoja GENERADOR FIBRA.');if(expected){const current=s.getRange('H9');current.load('values');await ctx.sync();if(norm(current.values[0][0])!==expected)throw Error('La terminal cambió durante la lectura.');}const targets=resolveTargets(data.rows,r.values,data.format==='SACRE');for(let i=0;i<r.values.length;i++){if(/^FN24[A-Z0-9]{2}$/.test(norm(r.values[i][0]))){if(typeof r.formulas[i][14]==='string'&&r.formulas[i][14].startsWith('='))throw Error('La cantidad en O'+(i+16)+' contiene una fórmula. No se modificó nada.');}}const effectiveId=officialId??data.id; if(effectiveId!==null&& !/^\d+$/.test(String(effectiveId)))throw Error('ID inválido'); stage='escribir terminal H9 y folio J9:L9';if(!expected)s.getRange('H9').values=[[data.obra]];if(data.folio===null)s.getRange('J9:L9').clear(Excel.ClearApplyTo.contents);else s.getRange('J9').values=[[folioValue(data.folio)]];await ctx.sync();stage='escribir ID I10';if(effectiveId===null)s.getRange('I10').values=[['']];else s.getRange('I10').values=[[Number(effectiveId)]];await ctx.sync();stage='escribir cantidades O16:O53';for(let i=0;i<r.values.length;i++){if(/^FN24[A-Z0-9]{2}$/.test(norm(r.values[i][0]))){const cell=s.getRange('O'+(i+16));if(targets.has(i))cell.values=[[targets.get(i)]];else cell.clear(Excel.ClearApplyTo.contents);}}await ctx.sync();});$('status').textContent='PDF aplicado correctamente: '+data.obra+(data.format==='SACRE'?' · SACRE; excluidas: '+data.excluded.join(', '):'');clearMissing();data=null;return true;}catch(e){applyError=stage+': '+e.message+(e.code?' ['+e.code+']':'')+(e.debugInfo?.errorLocation?' / '+e.debugInfo.errorLocation:'');$('status').textContent='Error: '+applyError+'\nSi hubo un error de escritura, verifica las celdas antes de reintentar.';return false;}finally{busy=false;$('apply').disabled=!data||!ready;}}
$('apply').onclick=()=>apply();
let files=new Map(), last=null, checking=false, folderSelected=false;
$('folderChoose').onclick=()=>$('folder').click();
$('folder').onchange=async e=>{files=new Map();folderSelected=true;for(const f of e.target.files){if(!/\.pdf$/i.test(f.name))continue;const k=pdfTerminal(f.name);if(!k)continue;if(!files.has(k))files.set(k,[]);files.get(k).push(f);} $('folderStatus').textContent=`${Array.from(files.values()).reduce((n,a)=>n+a.length,0)} PDF disponibles. Selecciona otra vez la carpeta si agregas archivos.`;last=null;await check(true);};
async function check(force=false){if(!ready||role!=='generator'||integralBusy||busy||checking||!folderSelected||(!force&&!$('auto').checked))return;checking=true;try{const t=await Excel.run(async ctx=>{const s=ctx.workbook.worksheets.getItem('GENERADOR FIBRA');const a=ctx.workbook.worksheets.getActiveWorksheet();const r=s.getRange('H9');a.load('name');r.load('values');await ctx.sync();return a.name==='GENERADOR FIBRA'?norm(r.values[0][0]):null;});if(t===null||(!force&&t===last))return;last=t;data=null;$('apply').disabled=true;if(!t){$('status').textContent='Escribe una terminal en H9. Los datos anteriores permanecen.';warnMissing('TERMINAL VACÍA. Los datos anteriores siguen en Excel.');return;}const lookup=findPdf(t),found=lookup.matches;if(lookup.kind!=='found'){const message='PDF NO ENCONTRADO: '+t+'.pdf\nEl archivo no está en la carpeta seleccionada.'+'\nLos datos anteriores siguen en Excel. NO los uses para esta terminal.';warnMissing(message);$('status').textContent=message;return;}await load(found[0],t);if(data&&norm(data.obra)===t){if(await apply(t))$('status').textContent+='\nArchivo utilizado: '+selectionLabel(lookup);}}catch(e){$('status').textContent='Error de búsqueda: '+e.message;}finally{checking=false;}}
$('search').onclick=()=>check(true);
$('auto').onchange=()=>{if($('auto').checked){last=null;check(true);}};
setInterval(()=>{if(!document.hidden)check();},2500);

// Integración local: mensajes únicamente a la extensión instalada.
const channel='FIBRA_INTEGRAL_1';
const send=(type,payload={})=>window.postMessage({channel,from:'office',type,payload},location.origin);
const logJob=t=>{$('jobLog').textContent=t;};
const contractors={'CUADRILLAS PROPIAS XALAPA':'TLC500274C','ARTURO JULIAN':'TLC031397C','IICSA':'TLC005700C','CONSTRUCCIONES INTEGRALES':'TLC015647C'};
const cables=new Set(['01051363','01051364','01051366','01051361','01051362','01052544','01028270','01028269','01051352','01051368']);
// VALE es la fuente oficial de los códigos SAP y del metraje.
function validateDistance(distance,hasImportedCable){
 if(!Number.isFinite(distance)||distance<0)throw Error('Metraje VALE inválido.');
 if(hasImportedCable&&distance===0)throw Error('El PDF contiene cable, pero VALE tiene 0 m: revisar fórmulas de cable.');
 if(!hasImportedCable&&distance>0)throw Error('PDF sin cable, pero VALE contiene metraje: revisar cantidades anteriores o fijas.');
}
function importedCable(rows){return rows.some(r=>r.qty>0&&(cables.has(r.material.padStart(8,'0'))||/^FN24F[AS]$/.test(r.key)));}
function skipReason(job){
 if(!/^[A-Z0-9]{11}$/.test(job.terminal))return 'Terminal inválida';
 if(job.terminal.endsWith('1'))return 'Terminal terminada en 1 (omitida)';
 if(!/^\d+$/.test(job.id)||Number(job.id)<=0)return 'ID de Seguimiento inválido';
 if(norm(job.contractor).normalize('NFD').replace(/[\u0300-\u036f]/g,'')==='NO SE CONSTRUYO')return 'Obra no construida';
 if(!contractors[job.contractor])return 'Contratista sin almacén asignado';
 return null;
}
let bridge=false, recoverable=false, pending=false, markerQueue=Promise.resolve();
function queueMarks(marks){markerQueue=markerQueue.then(async()=>{if(!marks.length)return;await Excel.run(async ctx=>{const sh=ctx.workbook.worksheets.getItem("Detalle1");const refs=marks.map(m=>({m,r:sh.getRange(`A${m.row}:N${m.row}`)}));refs.forEach(x=>x.r.load("values"));await ctx.sync();const changed=[];for(const {m,r} of refs){if(String(r.values[0][0]??"").trim()!==m.id||norm(r.values[0][13])!==m.terminal){changed.push(m.terminal);continue;}const color=markColor(m.kind);if(color)sh.getRange("N"+m.row).format.fill.color=color;}await ctx.sync();if(changed.length)$("markLog").textContent="No se marcaron filas que cambiaron: "+changed.join(", ");});}).catch(e=>{$("markLog").textContent="No se pudieron marcar algunas terminales: "+e.message;});return markerQueue;}
Office.onReady(async info=>{if(info.host!==Office.HostType.Excel)return;try{role=await Excel.run(async ctx=>{const ss=ctx.workbook.worksheets;ss.load('items/name');await ctx.sync();const names=ss.items.map(s=>s.name);return names.includes('GENERADOR FIBRA')&&names.includes('VALE')?'generator':names.includes('Detalle1')?'source':null;});if(!role)throw Error('Libro no reconocido');$('sourceControls').hidden=role!=='source';$('generatorControls').hidden=role!=='generator';$('title').textContent=role==='source'?'SEGUIMIENTO DE OBRAS':'GENERADOR FIBRA';send('hello',{role});}catch(e){logJob(e.message);}});
function hello(){if(role)send('hello',{role});}setInterval(hello,3000);document.addEventListener('visibilitychange',hello);window.addEventListener('focus',hello);
function confirmInPanel(message){return new Promise(resolve=>{const parent=$('sourceControls'),box=document.createElement('div');box.style.cssText='border:1px solid #217346;border-radius:8px;padding:10px;margin-top:10px;background:#f4faf6';const p=document.createElement('p');p.textContent=message;box.append(p);const yes=document.createElement('button'),no=document.createElement('button');yes.textContent='Confirmar preparación';no.textContent='Cancelar';no.style.background='#526477';box.append(yes,no);parent.append(box);const finish=ok=>{box.remove();resolve(ok);};yes.onclick=()=>finish(true);no.onclick=()=>finish(false);});}
function refreshButton(){ $('startJob').disabled=pending||(!bridge&&!recoverable); }
$('startJob').onclick=async()=>{if(pending||(!bridge&&!recoverable))return;pending=true;$('startJob').disabled=true;try{if(!bridge){logJob('Reconectando GENERADOR FIBRA…');send('recover');const deadline=Date.now()+20000;while(!bridge&&Date.now()<deadline)await new Promise(r=>setTimeout(r,250));if(!bridge)throw Error('No se recuperó el generador. Abre su panel sin recargar y verifica la carpeta PDF.');}const jobs=await Excel.run(async ctx=>{const s=ctx.workbook.worksheets.getItem('Detalle1'),active=ctx.workbook.worksheets.getActiveWorksheet(),sel=ctx.workbook.getSelectedRange(),used=s.getUsedRange();active.load('name');sel.load('rowIndex');used.load('rowCount');await ctx.sync();if(active.name!=='Detalle1')throw Error('Selecciona una fila en Detalle1.');const start=Math.max(1,sel.rowIndex), end=used.rowCount;if(start>=end)throw Error('No hay filas desde la selección');const range=s.getRangeByIndexes(start,0,end-start,23),v=s.getRangeByIndexes(start,0,end-start,1).getVisibleView();range.load('values');v.load('cellAddresses');await ctx.sync();return v.cellAddresses.map(a=>{const row=Number(a[0].match(/\d+$/)?.[0]);const r=range.values[row-1-start];if(!r)throw Error('No se pudo identificar fila visible');return {id:String(r[0]??'').trim(),terminal:norm(r[13]),contractor:norm(r[17]),status:norm(r[22]),row};}).filter(r=>r.status==='PENDIENTE'&&r.terminal);});if(!jobs.length)throw Error('No hay pendientes visibles desde la selección.');if(!await confirmInPanel(`Buscar la primera obra apta entre ${jobs.length} pendientes visibles. No se guardará ni enviará. ¿Continuar?`)||!bridge){pending=false;refreshButton();logJob('Preparación cancelada o conexión interrumpida.');return;}pending=true;$('startJob').disabled=true;logJob('Buscando obra apta…');send('start',{jobs:jobs.slice(0,3000)});}catch(e){pending=false;refreshButton();logJob(e.message);}};
async function exportVale(job,hasImportedCable){return Excel.run(async ctx=>{const g=ctx.workbook.worksheets.getItem('GENERADOR FIBRA'),s=ctx.workbook.worksheets.getItem('VALE'),app=ctx.workbook.application;app.calculate(Excel.CalculationType.full);const terminal=g.getRange('H9'),head=s.getRange('C12:D12'),r=s.getRange('C13:G95');terminal.load('values');head.load('values');r.load(['values','text','formulas']);await ctx.sync();if(norm(terminal.values[0][0])!==job.terminal||norm(head.values[0][0])!==job.terminal)throw Error('VALE no corresponde a la terminal.');if(norm(head.values[0][1])!==job.contractor)throw Error('Contratista del VALE no coincide con Seguimiento: '+head.values[0][1]);const valid=[],seen=new Set(),fixed=[];let distance=0;for(let i=0;i<r.values.length;i++){const a=r.values[i],q=a[3];if(q===''||q===null||q===0||q==='0'||['#N/A','#N/D'].includes(norm(q)))continue;if(typeof q!=='number'||!Number.isFinite(q)||q<=0)throw Error('Cantidad inválida VALE F'+(i+13));const code=String(a[0]).trim().padStart(8,'0'),cat=norm(a[4]);if(!/^\d{8}$/.test(code)||!['M','X'].includes(cat))throw Error('Código/catálogo inválido VALE fila '+(i+13));if(seen.has(cat+code))throw Error('Código duplicado '+code);seen.add(cat+code);valid.push({code,n:q,cat});if(cables.has(code))distance+=q;if(typeof r.formulas[i][3]!=='string'||!r.formulas[i][3].startsWith('='))fixed.push(code);}
if(!valid.length)throw Error('VALE sin materiales válidos.');
validateDistance(distance,hasImportedCable);
const values=[...new Set(r.values.map((a,i)=>typeof a[3]==='number'&&a[3]>0?r.text[i][3]:null).filter(Boolean))];s.autoFilter.apply(s.getRange('B12:T98'),4,{filterOn:Excel.FilterOn.values,values});await ctx.sync();const visibleQuantities=s.getRange('F13:F95').getVisibleView();visibleQuantities.load('values');await ctx.sync();const actual=visibleQuantities.values.flat();if(actual.length!==valid.length||actual.some(q=>typeof q!=='number'||q<=0))throw Error('El filtro de VALE no coincide con las cantidades válidas. Revise otros filtros o filas ocultas.');return {...job,warehouse:contractors[job.contractor],distance,rows:valid,fixed};});}
async function prepare(jobs){if(role!=='generator'||integralBusy||!folderSelected)throw Error('Generador ocupado o sin carpeta PDF.');integralBusy=true;const skipped=[],marks=[];try{send('stage',{message:'Activando generador y esperando consulta anterior…'});const deadline=Date.now()+15000;while(busy||checking){if(Date.now()>deadline)throw Error('Generador sigue ocupado. Revisa el panel y vuelve a intentar.');await new Promise(r=>setTimeout(r,150));}for(const job of jobs){const reason=skipReason(job);if(reason){skipped.push(job.terminal+': '+reason);if(reason==='Terminal terminada en 1 (omitida)')marks.push({id:job.id,terminal:job.terminal,row:job.row,kind:'primary'});continue;}const lookup=findPdf(job.terminal),found=lookup.matches;if(lookup.kind!=='found'){skipped.push(job.terminal+': '+'PDF no encontrado en carpeta seleccionada');marks.push({id:job.id,terminal:job.terminal,row:job.row,kind:lookup.kind});continue;}if(marks.length)send('marks',{marks:marks.splice(0)});send('stage',{message:'Leyendo PDF: '+job.terminal+' · '+selectionLabel(lookup)});await load(found[0],job.terminal);if(!data){skipped.push(job.terminal+': PDF encontrado pero no procesable ['+pdfLabel(found[0])+']: '+(readError||'lectura no iniciada'));marks.push({id:job.id,terminal:job.terminal,row:job.row,kind:'unreadable'});continue;}if(String(data.id)!==job.id)send('stage',{message:'ID oficial de Seguimiento: '+job.id+' (ID PDF: '+(data.id??'ausente')+')'});send('marks',{marks:[{id:job.id,terminal:job.terminal,row:job.row,kind:'loading'}]});send('stage',{message:'Importando '+job.terminal+' en GENERADOR FIBRA…'});await Excel.run(async ctx=>{const s=ctx.workbook.worksheets.getItem('GENERADOR FIBRA');s.activate();s.getRange('H9').values=[[job.terminal]];await ctx.sync();});const hasImportedCable=importedCable(data.rows);last=job.terminal;if(!await apply(job.terminal,job.id))throw Error('Falló la importación de '+job.terminal+': '+applyError+'. Revisar Generador antes de continuar.');send('stage',{message:'Recalculando y filtrando VALE: '+job.terminal});const prepared=await exportVale(job,hasImportedCable);$('status').textContent+='\nArchivo utilizado: '+selectionLabel(lookup);logJob('VALE listo: '+job.terminal+' / '+prepared.distance+' m.\nArchivo utilizado: '+selectionLabel(lookup)+'\n'+skipped.join('\n'));send('prepared',{job:prepared,skipped});return;}if(marks.length)send('marks',{marks:marks.splice(0)});send('failed',{message:'No hay obras aptas.\n'+skipped.join('\n')});}finally{if(marks.length)send('marks',{marks:marks.splice(0)});integralBusy=false;}}
window.addEventListener('message',async ev=>{if(ev.source!==window||ev.origin!==location.origin||ev.data?.channel!==channel||ev.data.from!=='extension')return;const {type,payload}=ev.data;if(type==='bridge-ready')hello();if(type==='state'){bridge=payload.connected;recoverable=!!payload.recoverable;$('bridgeStatus').textContent=payload.message;if(!pending)refreshButton();}if(type==='prepare'&&role==='generator'){try{await prepare(payload.jobs);}catch(e){logJob(e.message);send('failed',{message:e.message});}}if(type==='marks'&&role==='source')queueMarks(payload.marks||[]);if(type==='progress')logJob(payload.message);if(type==='report'){logJob(payload.message);pending=false;refreshButton();}});
