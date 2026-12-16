/**
 * Gestión de casos en Gestiones. Reutiliza ID y bienestarAcceso_ de Fichas.gs.
 * No modifica padrones, base analítica, CRM externo ni filas de otros casos.
 */
const BG_STATES=['Esperando respuesta','Retenido','Baja definitiva'];
const BG_REASONS=['Económico','Académico','Personal / Salud','Falta de tiempo / Horarios','Laboral','Otro','Desconocido'];
const BG_TYPES=['','No inicio','No continua'];
function bgText_(v,max){let s=String(v==null?'':v).trim();if(s.length>max)throw new Error('El texto excede el límite de '+max+' caracteres.');return s}
function bgLiteral_(v){return typeof v==='string'&&/^[=+\-@]/.test(v)?"'"+v:v}
function bgHash_(v){return Utilities.base64EncodeWebSafe(Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256,JSON.stringify(v)))}
function bgSource_(){
 const ss=bienestarAcceso_(),sh=ss.getSheetByName('Gestiones'),actor=Session.getActiveUser().getEmail();
 if(!sh||sh.getSheetId()!==0)throw new Error('No se encuentra Gestiones.');
 const h=sh.getRange(1,1,1,19).getDisplayValues()[0],expected=['ID','Matrícula','Nombre','Carrera','Modalidad','Motivo de baja','Estado actual','Observación vigente','Creado por','Asignado a','Resuelto por','Fecha de resolución','Fecha de creación','Fecha de actualización','Baja cargada','NI / NC','Observ.','No cuenta','Semestre'];
 if(expected.some((v,i)=>bienestarNormal_(v)!==bienestarNormal_(h[i])))throw new Error('Cambió la estructura de Gestiones. No se realizará ninguna escritura.');
 return {ss,sh,actor};
}
function bgRows_(sh){return sh.getLastRow()>1?sh.getRange(2,1,sh.getLastRow()-1,19).getDisplayValues():[]}
function bgRecord_(r){return {id:String(r[0]).trim(),matricula:String(r[1]).trim(),nombre:r[2],carrera:r[3],modalidad:r[4],semestre:r[18],reason:r[5],state:r[6],observation:r[7],createdBy:r[8],assigned:r[9],resolvedBy:r[10],loaded:/^(true|verdadero|si|sí|1)$/i.test(r[14]),type:r[15],created:r[12],updated:r[13],revision:bgHash_(r)}}
function bgFind_(sh,id){let matches=[];bgRows_(sh).forEach((r,i)=>{if(String(r[0]).trim()===id)matches.push({row:i+2,r})});if(matches.length!==1)throw new Error('El ID no existe o está duplicado.');return matches[0]}
function bgLookup_(ss,key){
 const roster=ss.getSheetByName('Alumnos 2/26'),base=ss.getSheetByName('Base autocompletado');if(!roster||!base)throw new Error('No se encuentran las bases de autocompletado.');
 const data=roster.getRange(2,1,Math.max(1,roster.getLastRow()-1),5).getDisplayValues(),ref=base.getRange('A2:I100').getDisplayValues(),match=data.filter(r=>String(r[0]).trim()===key),fallback=ref.filter(r=>String(r[4]).trim()===key);
 if(match.length>1||!match.length&&fallback.length>1)throw new Error('Matrícula duplicada en el padrón. Revisá la planilla.');
 let r=match[0],b=fallback[0],code=r&&ref.filter(v=>v[0]&&v[0]===r[3]);
 if(code&&code.length>1)throw new Error('Código de carrera ambiguo.');
 let result=r?{nombre:r[1]+', '+r[2],carrera:code?.[0]?.[1]||b?.[6]||'',modalidad:code?.[0]?.[2]||b?.[7]||'',semestre:r[4]||b?.[8]||''}:b?{nombre:b[5],carrera:b[6],modalidad:b[7],semestre:b[8]}:null;
 if(!result||!result.nombre||!result.carrera||!result.modalidad||!result.semestre)throw new Error('No se encontró una matrícula con datos completos en las bases originales.');
 return {matricula:key,...result};
}
function bienestarBajaBuscarMatricula(matricula){
 const key=bgText_(matricula,30);if(!/^\d+$/.test(key))throw new Error('Ingresá una matrícula numérica.');
 const {ss,sh}=bgSource_();return {...bgLookup_(ss,key),cases:bgRows_(sh).filter(r=>r[0]&&String(r[1]).trim()===key).map(r=>({id:r[0],state:r[6],created:r[12]}))};
}
function bienestarBajaEditarDatos(id){
 const {sh}=bgSource_(),m=bgFind_(sh,bgText_(id,100));return bgRecord_(m.r);
}
function bgNextId_(rows){let max=0;for(const row of rows){const id=String(row[0]||'').trim();if(!/^\d+$/.test(id))continue;const n=Number(id);if(!Number.isSafeInteger(n))throw new Error('ID numérico fuera de rango.');max=Math.max(max,n)}if(max>=Number.MAX_SAFE_INTEGER)throw new Error('No se puede generar otro ID seguro.');return max+1}
function bgPayload_(p,old){
 p=p||{};const state=bgText_(p.state,80),reason=bgText_(p.reason,1000),createdBy=bgText_(p.createdBy,200),assigned=bgText_(p.assigned,200),resolvedBy=bgClosed_(state)?bgText_(p.resolvedBy,200):'',type=bgText_(p.type,30),note=bgText_(p.note,5000);
 if(!BG_STATES.includes(state)&&state!==old?.state)throw new Error('Estado no válido.');
 if(!BG_TYPES.includes(type)&&type!==old?.type)throw new Error('Clasificación no válida.');
 if(typeof p.loaded!=='boolean')throw new Error('Indicá si la baja fue cargada.');
 if(!old&&(!createdBy||!assigned))throw new Error('Ingresá los nombres de Creado por y Asignado a.');
 if(bgClosed_(state)&&!resolvedBy)throw new Error('Ingresá el nombre de quien resolvió el caso.');
 if(!old&&!note)throw new Error('Ingresá una observación inicial.');
 if(old&&state!==old.state&&!note)throw new Error('Ingresá una observación al cambiar el estado.');
 if(!reason&&state==='Baja definitiva')throw new Error('Indicá el motivo de baja.');
 if(p.loaded&&state!=='Baja definitiva')throw new Error('Sólo se puede marcar baja cargada cuando el estado es Baja definitiva.');
 return {state,reason,createdBy,assigned,resolvedBy,type,note,loaded:p.loaded};
}
function bgHistory_(old,p,actor,now,created){
 const changes=created?['Caso creado en Dashboard','Estado: '+p.state,'Creado por: '+p.createdBy,'Asignado a: '+p.assigned,...(p.resolvedBy?['Resuelto por: '+p.resolvedBy]:[])]:[];
 if(old){for(const [k,label] of [['state','Estado'],['reason','Motivo'],['createdBy','Creado por'],['assigned','Asignado a'],['resolvedBy','Resuelto por'],['type','NI / NC'],['loaded','Baja cargada']])if(old[k]!==p[k])changes.push(label+': '+(old[k]||'—')+' → '+(p[k]||'—'))}
 if(!changes.length&&!p.note)throw new Error('No hay cambios para guardar.');
 const entry='['+Utilities.formatDate(now,'America/Argentina/Cordoba','dd/MM/yyyy HH:mm:ss')+' | '+actor+']\n'+changes.join('\n')+(p.note?(changes.length?'\n':'')+'Observación: '+p.note:'');
 const history=(old?.observation?old.observation+'\n\n':'')+entry;if(history.length>49000)throw new Error('La observación alcanzó el límite de la celda.');return history;
}
function bgClosed_(s){return ['Retenido','Baja definitiva'].includes(s)}
function bienestarBajaGuardar(id,revision,payload){
 const lock=LockService.getScriptLock();lock.waitLock(15000);
 try{
  const {sh,actor}=bgSource_(),m=bgFind_(sh,bgText_(id,100)),old=bgRecord_(m.r),p=bgPayload_(payload,old),now=new Date();
  if(old.revision!==revision)throw new Error('El caso fue modificado. Volvé a abrir la edición.');
  const range=sh.getRange(m.row,6,1,11),raw=range.getValues()[0];
  if(range.getFormulas()[0].some(Boolean))throw new Error('Hay fórmulas en los campos de gestión. No se modificará la fila.');
  const history=bgHistory_(old,p,actor,now,false);
  raw[0]=bgLiteral_(p.reason);raw[1]=p.state;raw[2]=bgLiteral_(history);raw[3]=bgLiteral_(p.createdBy);raw[4]=bgLiteral_(p.assigned);raw[5]=bgLiteral_(p.resolvedBy);if(old.state!==p.state){raw[6]=bgClosed_(p.state)?now:''}raw[8]=now;raw[9]=p.loaded;raw[10]=p.type;
  if(bgHash_(sh.getRange(m.row,1,1,19).getDisplayValues()[0])!==revision)throw new Error('La fila cambió durante la gestión.');
  range.setValues([raw.map(v=>typeof v==='string'&&/^[=+\-@]/.test(v)?bgLiteral_(v):v)]);SpreadsheetApp.flush();return bgRecord_(sh.getRange(m.row,1,1,19).getDisplayValues()[0]);
 }finally{lock.releaseLock()}
}
function bienestarBajaCrear(matricula,payload){
 const key=bgText_(matricula,30);if(!/^\d+$/.test(key))throw new Error('Matrícula inválida.');
 const lock=LockService.getScriptLock();lock.waitLock(15000);
 try{
  const {ss,sh,actor}=bgSource_(),identity=bgLookup_(ss,key),p=bgPayload_(payload,null),rows=bgRows_(sh),now=new Date();
  if(rows.some(r=>r[0]&&String(r[1]).trim()===key&&!bgClosed_(r[6])))throw new Error('Ya existe un caso abierto para esta matrícula. Buscalo y actualizalo.');
  let last=1;rows.forEach((r,i)=>{if(r[0]||r[1])last=i+2});const target=last+1;
  if(target>sh.getMaxRows())throw new Error('No quedan filas preparadas en Gestiones. Ampliá la hoja conservando las fórmulas.');
  const full=sh.getRange(target,1,1,35),values=full.getValues()[0],formulas=full.getFormulas()[0];
  if(![2,3,4,18].every(i=>formulas[i])||values.some((v,i)=>!formulas[i]&&v!==''&&v!=null&&!(i===14&&v===false))||[0,1,5,6,7,8,9,10,11,12,13,14,15].some(i=>formulas[i]))throw new Error('La siguiente fila no está libre o no tiene las fórmulas de autocompletado. No se escribió.');
  const id=bgNextId_(rows),history=bgHistory_(null,p,actor,now,true),fields=[bgLiteral_(p.reason),p.state,bgLiteral_(history),bgLiteral_(p.createdBy),bgLiteral_(p.assigned),bgLiteral_(p.resolvedBy),bgClosed_(p.state)?now:'',now,now,p.loaded,p.type];
  const edit=sh.getRange(target,6,1,11),ids=sh.getRange(target,1,1,2),before=edit.getValues();
  if(ids.getDisplayValues()[0].some(Boolean)||bgNextId_(bgRows_(sh))!==id)throw new Error('La hoja cambió mientras se preparaba el caso. Volvé a intentar.');
  try{
   edit.setValues([fields]);ids.setValues([[id,Number(key)]]);SpreadsheetApp.flush();
   const saved=bgRecord_(sh.getRange(target,1,1,19).getDisplayValues()[0]);
   if(saved.id!==String(id)||saved.matricula!==key||!saved.nombre||!saved.carrera||!saved.modalidad||!saved.semestre||bienestarNormal_(saved.nombre)!==bienestarNormal_(identity.nombre)||bienestarNormal_(saved.carrera)!==bienestarNormal_(identity.carrera)||bienestarNormal_(saved.modalidad)!==bienestarNormal_(identity.modalidad)||String(saved.semestre)!==String(identity.semestre))throw new Error('No se pudo verificar el autocompletado.');
   return saved;
  }catch(e){if(String(ids.getDisplayValues()[0][0])===String(id)||!ids.getDisplayValues()[0].some(Boolean)){ids.clearContent();edit.setValues(before);SpreadsheetApp.flush()}throw e}
 }finally{lock.releaseLock()}
}

// Endpoints versionados: impiden que un frontend nuevo guarde con la implementación anterior.
function bienestarBajaCrearV2(matricula,payload){return bienestarBajaCrear(matricula,payload)}
function bienestarBajaGuardarV2(id,revision,payload){return bienestarBajaGuardar(id,revision,payload)}
