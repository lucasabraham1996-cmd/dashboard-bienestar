// Ingresantes.gs — requiere la propiedad de proyecto INGRESANTES_2027_ID.
// No publicar identificadores de planillas ni datos de alumnos en GitHub.
const ING_ETAPAS_ = ['nuevo','contactado','respuesta','problema','recontacto','no_inicia','confirmado'];
function ingHoja_(){
  const a=Session.getActiveUser().getEmail(),e=Session.getEffectiveUser().getEmail();
  if(!a||!e||a.toLowerCase()!==e.toLowerCase())throw new Error('Acceso restringido: ejecutar como usuario que accede, con permisos sobre la planilla.');
  const id=PropertiesService.getScriptProperties().getProperty('INGRESANTES_2027_ID');
  if(!id)throw new Error('Falta configurar la propiedad INGRESANTES_2027_ID en Apps Script.');
  const ss=SpreadsheetApp.openById(id),sh=ss.getSheetByName('Seguimiento 2027');
  if(!sh||sh.getLastColumn()<23)throw new Error('No se encuentra Seguimiento 2027 con columna W.');
  const h=sh.getRange(1,1,1,23).getDisplayValues()[0];
  if(h[0]!=='Matrícula'||h[7]!=='Carrera'||h[22]!=='Observaciones')throw new Error('Cambió la estructura de la hoja; no se guardará nada.');
  return {ss,sh,a};
}
function ingEstado_(obs,noInicio){
  const re=/^\[BIENESTAR:([a-z_]+)\]/gm;let m,last='';while((m=re.exec(obs))!==null){if(ING_ETAPAS_.includes(m[1]))last=m[1];}
  if(last)return last;
  return /^(true|sí|si|1|x|no inicio)$/i.test(String(noInicio||'').trim())?'no_inicia':'nuevo';
}
function ingRevision_(s){return Utilities.base64EncodeWebSafe(Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256,String(s||'')));}
function ingFecha_(v,zone){if(v instanceof Date&&!isNaN(v.getTime()))return Utilities.formatDate(v,zone,'yyyy-MM-dd');if(typeof v==='number'&&Number.isFinite(v))return Utilities.formatDate(new Date(Math.round((v-25569)*86400000)),'GMT','yyyy-MM-dd');return '';}
function bienestarIngresantes2027(){
  const {ss,sh}=ingHoja_(),n=sh.getLastRow()-1;if(n<1)return {rows:[],updated:new Date().toISOString()};
  const range=sh.getRange(2,1,n,23),disp=range.getDisplayValues(),rawDates=sh.getRange(2,5,n,1).getValues(),zone=ss.getSpreadsheetTimeZone(),counts=new Map();
  disp.forEach(r=>{let k=String(r[0]).trim();if(k)counts.set(k,(counts.get(k)||0)+1);});
  const rows=disp.flatMap((r,i)=>{let id=String(r[0]).trim();if(!id)return [];let obs=String(r[22]||'');return [{id,duplicada:counts.get(id)>1,nombre:[r[1],r[2]].filter(Boolean).join(', '),carrera:String(r[7]||''),modalidad:String(r[3]||''),fecha:ingFecha_(rawDates[i][0],zone),fechaTexto:String(r[4]||''),estado:ingEstado_(obs,r[16]),obs,revision:ingRevision_(obs)}];});
  return {rows,updated:new Date().toISOString()};
}
function bienestarMoverIngresante(id,estado,observacion,revision){
  id=String(id||'').trim();estado=String(estado||'');let nota=String(observacion||'').trim();
  if(!id||!ING_ETAPAS_.includes(estado)||!nota||nota.length>3000)throw new Error('Seleccioná una etapa y escribí una observación de 1 a 3000 caracteres.');
  // No permitir que la nota se interprete como un marcador de etapa.
  nota=nota.replace(/^\s*\[BIENESTAR:/gmi,'[NOTA:');
  const lock=LockService.getScriptLock();lock.waitLock(15000);
  try{
    const {ss,sh,a}=ingHoja_(),n=sh.getLastRow()-1;if(n<1)throw new Error('No hay matrículas.');
    const ids=sh.getRange(2,1,n,1).getDisplayValues(),matches=[];ids.forEach((r,i)=>{if(String(r[0]).trim()===id)matches.push(i+2)});
    if(matches.length!==1)throw new Error('La matrícula no existe o está duplicada. No se modificó la hoja.');
    const row=matches[0],cell=sh.getRange(row,23),prev=cell.getDisplayValue();
    if(cell.getFormula())throw new Error('W contiene una fórmula. No se sobrescribirá.');
    if(ingRevision_(prev)!==String(revision||''))throw new Error('La observación cambió desde la última lectura. Actualizá e intentá nuevamente.');
    const ts=Utilities.formatDate(new Date(),ss.getSpreadsheetTimeZone(),'dd/MM/yyyy HH:mm:ss'),labels={nuevo:'Nuevo',contactado:'Contactado',respuesta:'Brindó respuesta',problema:'Manifestó problema',recontacto:'Requiere nuevo contacto',no_inicia:'No iniciará',confirmado:'Confirmó su inicio'};
    const entry='[BIENESTAR:'+estado+'] '+ts+' | '+labels[estado]+' | '+a+'\n'+nota;
    const next=prev?prev+'\n\n'+entry:entry;
    if(next.length>49000)throw new Error('La observación alcanzó el límite de la celda. No se sobrescribió.');
    cell.setRichTextValue(SpreadsheetApp.newRichTextValue().setText(next).build());SpreadsheetApp.flush();
    return {id,estado,obs:next,revision:ingRevision_(next)};
  }finally{lock.releaseLock()}
}
