// LegajosBienestar.gs — acceso restringido a usuarios con permiso en la planilla.
// Configurar LEGAJOS_DBE_ID. Agenda en K; finalización explícita modifica además H (Estado del caso).
function dbeNorm_(v){return String(v==null?'':v).trim().toLowerCase().normalize('NFD').replace(/[\u0300-\u036f]/g,'')}
function dbeHash_(v){return Utilities.base64EncodeWebSafe(Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256,String(v)))}
function dbeSource_(){
 const a=Session.getActiveUser().getEmail(),e=Session.getEffectiveUser().getEmail();
 if(!a||!e||a.toLowerCase()!==e.toLowerCase())throw new Error('Acceso restringido a usuarios autorizados.');
 const id=PropertiesService.getScriptProperties().getProperty('LEGAJOS_DBE_ID');
 if(!id)throw new Error('Falta configurar LEGAJOS_DBE_ID.');
 const ss=SpreadsheetApp.openById(id),sh=ss.getSheets().find(s=>s.getSheetId()===0);
 if(!sh||sh.getLastColumn()<10)throw new Error('No se encuentra la hoja de legajos esperada.');
 const h=sh.getRange(1,1,1,11).getDisplayValues()[0].map(dbeNorm_),expected=['matricula','apellido y nombre','fecha de apertura (cuando ingreso o se detecto el caso)','via de ingreso / deteccion','motivo principal','nivel de prioridad / riesgo','acciones del dbe','estado del caso','fecha de ultimo contacto','documentos adjuntos/ informe psico.'];
 if(expected.some((v,i)=>h[i]!==v))throw new Error('Cambió la estructura de la hoja de casos de Bienestar.');
 return {ss,sh,a,header:h[10]||''};
}
function dbeAgenda_(source){
 const {sh,header}=source;
 if(sh.getRange(1,11).getFormula())throw new Error('K1 contiene una fórmula. No se modificará.');
 if(header&&header!=='seguimiento dbe')throw new Error('La columna K tiene otro encabezado; no se modificará.');
 if(!header){
  if(sh.getLastColumn()>10)throw new Error('Hay datos en columnas posteriores a J. Revisá antes de crear Seguimiento DBE.');
  const n=sh.getLastRow()-1;if(n>0){const rg=sh.getRange(2,11,n,1);if(rg.getDisplayValues().some(r=>String(r[0]).trim())||rg.getFormulas().some(r=>r[0]))throw new Error('K contiene datos o fórmulas. No se sobrescribirá.')}
 }
 return true;
}
function dbeDateValid_(v){
 if(!/^\d{4}-\d{2}-\d{2}$/.test(v))return false;
 const dt=new Date(v+'T00:00:00Z');return !isNaN(dt.getTime())&&dt.toISOString().slice(0,10)===v&&v>='2000-01-01'&&v<='2100-12-31';
}
function dbeNext_(s){let m,re=/^\[DBE:PROXIMO:(\d{4}-\d{2}-\d{2}|SIN_FECHA)\]$/gm,last='';while((m=re.exec(String(s||'')))!==null)last=m[1];return dbeDateValid_(last)?last:''}
function dbePeriod_(s){let m,re=/^\[DBE:PERIODO:(\d+)\]$/gm,n=0;while((m=re.exec(String(s||'')))!==null)n=Number(m[1]);return Number.isInteger(n)&&n>=0&&n<=365?n:0}
function dbeNextRepeat_(days){let today=Utilities.formatDate(new Date(),'America/Argentina/Cordoba','yyyy-MM-dd'),dt=new Date(today+'T12:00:00Z');dt.setUTCDate(dt.getUTCDate()+days);return dt.toISOString().slice(0,10)}
function dbeClosed_(v){return /^cerrado\b/i.test(dbeNorm_(v))}
function dbeKey_(r){return dbeHash_(JSON.stringify(r.slice(0,10).map(v=>String(v||''))))}
function dbeRecords_(source,key){
 const {sh}=source,n=sh.getLastRow()-1;if(n<1)return [];
 const range=sh.getRange(2,1,n,11),values=range.getDisplayValues(),out=[];
 values.forEach((r,i)=>{const matricula=String(r[0]||'').trim();if(!matricula||(key!==null&&matricula!==key))return;
 const obs=source.header==='seguimiento dbe'?String(r[10]||''):'';
 out.push({matricula,row:i+2,token:dbeKey_(r),revision:dbeHash_(obs),name:String(r[1]||''),opened:String(r[2]||''),channel:String(r[3]||''),reason:String(r[4]||''),priority:String(r[5]||''),actions:String(r[6]||''),status:String(r[7]||''),lastContact:String(r[8]||''),documents:String(r[9]||''),history:obs,next:dbeClosed_(r[7])?'':dbeNext_(obs),period:dbeClosed_(r[7])?0:dbePeriod_(obs)});
 });
 const counts=new Map();out.forEach(r=>counts.set(r.token,(counts.get(r.token)||0)+1));out.forEach(r=>r.ambiguous=counts.get(r.token)>1);
 return out;
}
function bienestarLegajosDBE(matricula){
 const key=String(matricula||'').trim();if(!key||key.length>100)throw new Error('Matrícula inválida.');
 const source=dbeSource_(),rows=dbeRecords_(source,key);let writable=true,warning='';
 try{dbeAgenda_(source)}catch(e){writable=false;warning=String(e.message||e)}
 return {matricula:key,rows,writable,warning,today:Utilities.formatDate(new Date(),'America/Argentina/Cordoba','yyyy-MM-dd')};
}
function bienestarGuardarLegajoDBE(matricula,token,revision,fecha,observacion,period,completed){
 let next=String(fecha||'').trim();const key=String(matricula||'').trim(),caseToken=String(token||''),rev=String(revision||''),done=completed===true,note=String(observacion||'').trim().replace(/^\s*\[DBE:/gmi,'[NOTA:');
 if(!key||key.length>100||!caseToken||!rev||next&&!dbeDateValid_(next)||note.length>5000)throw new Error('Datos inválidos. La observación admite hasta 5.000 caracteres.');
 const lock=LockService.getScriptLock();lock.waitLock(15000);
 try{
 const source=dbeSource_();dbeAgenda_(source);const {sh,ss,a}=source,matches=dbeRecords_(source,key).filter(r=>r.token===caseToken);
 if(matches.length!==1)throw new Error('El caso cambió o está duplicado. Volvé a consultar el legajo.');
 const record=matches[0],cell=sh.getRange(record.row,11);if(dbeClosed_(record.status))throw new Error('El caso está cerrado. No se puede programar otro contacto.');
 if(cell.getFormula())throw new Error('K contiene una fórmula. No se modificará.');
 const original=cell.getDisplayValue();
 if(dbeHash_(original)!==rev)throw new Error('Otro usuario modificó el seguimiento. Actualizá antes de guardar.');
 let repeat=period===undefined||period===null?record.period:Number(period);if(!Number.isInteger(repeat)||repeat<0||repeat>365)throw new Error('Periodicidad inválida (0 a 365 días).');if(done){if(!note||!record.next)throw new Error('Ingresá una observación para gestionar un contacto programado.');next=repeat?dbeNextRepeat_(repeat):''}else if(!next)repeat=0;
 if(!note&&next===record.next&&repeat===record.period)throw new Error('Ingresá una observación o cambiá la fecha de seguimiento.');
 // Mantener siempre el historial previo, incluida la fecha anterior.
 const stamp=Utilities.formatDate(new Date(),'America/Argentina/Cordoba','dd/MM/yyyy HH:mm:ss'),entry='['+stamp+' | '+a+']\n[DBE:PROXIMO:'+(next||'SIN_FECHA')+']\n[DBE:PERIODO:'+repeat+']\n'+(done?'Contacto gestionado.\n':'')+'Próximo seguimiento: '+(next?next.split('-').reverse().join('/'):'Sin fecha')+(repeat?'\nPeriodicidad: cada '+repeat+' días':'')+(note?'\nObservación: '+note:'\nActualización de agenda.');
 const history=original?original+'\n\n'+entry:entry;
 if(history.length>49000)throw new Error('La celda llegó al límite de texto. No se sobrescribirá el historial.');
 // Segunda comprobación del caso y la revisión inmediatamente antes de escribir.
 const now=sh.getRange(record.row,1,1,11).getDisplayValues()[0];
 if(String(now[0]).trim()!==key||dbeKey_(now)!==caseToken||dbeHash_(now[10]||'')!==rev)throw new Error('La fila cambió. Volvé a consultar el legajo.');
 if(!source.header)sh.getRange(1,11).setValue('Seguimiento DBE');
 cell.setRichTextValue(SpreadsheetApp.newRichTextValue().setText(history).build());SpreadsheetApp.flush();
 return {matricula:key,token:caseToken,history,next,period:repeat,revision:dbeHash_(history)};
 }finally{lock.releaseLock()}
}

// Listado de Casos especiales: sólo resumen; el legajo completo se abre por matrícula.
function bienestarCasosEspeciales(){
 const source=dbeSource_(),rows=dbeRecords_(source,null),today=Utilities.formatDate(new Date(),'America/Argentina/Cordoba','yyyy-MM-dd');
 let writable=true,warning='';try{dbeAgenda_(source)}catch(e){writable=false;warning=String(e.message||e)}
 return {today,writable,warning,updated:new Date().toISOString(),rows:rows.map(r=>({matricula:r.matricula,token:r.token,name:r.name,opened:r.opened,channel:r.channel,reason:r.reason,priority:r.priority,status:r.status,lastContact:r.lastContact,next:r.next,period:r.period,hasHistory:!!r.history,ambiguous:r.ambiguous}))};
}

function bienestarGestionarLegajoRecurrente(matricula,token,revision,fecha,observacion,period,completed){return bienestarGuardarLegajoDBE(matricula,token,revision,fecha,observacion,period,completed)}

function bienestarFinalizarLegajoDBE(matricula,token,revision,observacion){
 const key=String(matricula||'').trim(),caseToken=String(token||''),rev=String(revision||''),note=String(observacion||'').trim().replace(/^\s*\[DBE:/gmi,'[NOTA:');
 if(!key||key.length>100||!caseToken||!rev||!note||note.length>5000)throw new Error('Ingresá una observación final (hasta 5.000 caracteres).');
 const lock=LockService.getScriptLock();lock.waitLock(15000);
 try{
  const source=dbeSource_();dbeAgenda_(source);const {sh,a}=source,matches=dbeRecords_(source,key).filter(r=>r.token===caseToken);
  if(matches.length!==1)throw new Error('El caso cambió o está duplicado. Actualizá la ficha.');
  const record=matches[0],cell=sh.getRange(record.row,11),state=sh.getRange(record.row,8),original=cell.getDisplayValue();
  if(dbeClosed_(record.status))throw new Error('El caso ya está cerrado.');
  if(cell.getFormula()||state.getFormula()||dbeHash_(original)!==rev)throw new Error('El estado o seguimiento cambió, o contiene fórmulas. No se modificará.');
  const stamp=Utilities.formatDate(new Date(),'America/Argentina/Cordoba','dd/MM/yyyy HH:mm:ss'),history=(original?original+'\n\n':'')+'['+stamp+' | '+a+']\n[DBE:PROXIMO:SIN_FECHA]\n[DBE:PERIODO:0]\nCaso finalizado.\nEstado anterior: '+record.status+'\nObservación final: '+note;
  if(history.length>49000)throw new Error('La celda llegó al límite de texto.');
  const now=sh.getRange(record.row,1,1,11).getDisplayValues()[0];
  if(String(now[0]).trim()!==key||dbeKey_(now)!==caseToken||dbeHash_(now[10]||'')!==rev)throw new Error('La fila cambió. Actualizá antes de finalizar.');
  if(!source.header)sh.getRange(1,11).setValue('Seguimiento DBE');
  const status='Cerrado (resuelto)',oldRich=cell.getRichTextValue(),oldValue=cell.getValue();
  cell.setRichTextValue(SpreadsheetApp.newRichTextValue().setText(history).build());
  try{state.setValue(status);SpreadsheetApp.flush()}catch(e){try{state.setValue(now[7]);if(oldRich)cell.setRichTextValue(oldRich);else cell.setValue(oldValue);SpreadsheetApp.flush()}catch(rollback){throw new Error('No se pudo confirmar el cierre ni restaurar completamente la fila. Revisá la planilla.')}throw e}
  const saved=sh.getRange(record.row,1,1,11).getDisplayValues()[0];
  return {matricula:key,previousToken:caseToken,token:dbeKey_(saved),status:saved[7],history,next:'',period:0,revision:dbeHash_(history),closed:true};
 }finally{lock.releaseLock()}
}
