/**
 * MorososEstadoGestion.gs — Dashboard Bienestar.
 * Agregar a la misma implementación Apps Script que MorososObservaciones.gs.
 * Utiliza la propiedad MOROSOS_ID. No modifica Observaciones ni Estado académico.
 */
function beMorGestionNorm_(v) {
  return String(v == null ? '' : v).normalize('NFD').replace(/[\u0300-\u036f]/g,'').toLowerCase().replace(/[^a-z0-9]+/g,' ').trim();
}
function beMorGestionMat_(v) {
  return String(v == null ? '' : v).trim().replace(/^0+(?=\d+$)/,'');
}
function beMorGestionContext_(month) {
  const wanted=beMorGestionNorm_(month);
  if(!['enero','febrero','marzo','abril','mayo','junio','julio','agosto','septiembre','octubre','noviembre','diciembre'].includes(wanted))throw new Error('Mes del padrón inválido.');
  const id=PropertiesService.getScriptProperties().getProperty('MOROSOS_ID');
  if(!id)throw new Error('Configurá MOROSOS_ID en las propiedades del script.');
  const ss=SpreadsheetApp.openById(id);
  const sheet=ss.getSheets().find(s=>!s.isSheetHidden()&&beMorGestionNorm_(s.getName())===wanted);
  if(!sheet)throw new Error('No se encuentra la pestaña '+month+'.');
  const headers=sheet.getRange(1,1,1,sheet.getLastColumn()).getDisplayValues()[0].map(beMorGestionNorm_);
  const mats=headers.map((h,i)=>/^(matr|mat|matricula|matricula alumno|matricula del alumno|n matricula|numero de matricula)$/.test(h)?i+1:0).filter(Boolean);
  const states=headers.map((h,i)=>h==='estado de gestion'?i+1:0).filter(Boolean);
  if(mats.length!==1||states.length!==1)throw new Error('La pestaña debe tener exactamente una columna Matr y una columna Estado de gestión.');
  return {sheet,matCol:mats[0],stateCol:states[0],last:sheet.getLastRow()};
}
function beMorGestionRead_(ctx) {
  if(ctx.last<2)return [];
  const n=ctx.last-1;
  const mats=ctx.sheet.getRange(2,ctx.matCol,n,1).getDisplayValues();
  const vals=ctx.sheet.getRange(2,ctx.stateCol,n,1).getDisplayValues();
  const formulas=ctx.sheet.getRange(2,ctx.stateCol,n,1).getFormulas();
  return mats.map((m,i)=>({id:beMorGestionMat_(m[0]),state:String(vals[i][0]||''),formula:!!formulas[i][0],row:i+2})).filter(r=>r.id);
}
function beMorGestionUnique_(ctx,matricula) {
  const id=beMorGestionMat_(matricula);
  if(!id)throw new Error('Matrícula inválida.');
  const rows=beMorGestionRead_(ctx).filter(r=>r.id===id);
  if(rows.length!==1)throw new Error(rows.length?'Matrícula duplicada: revisá el padrón antes de editar.':'La matrícula ya no figura en el padrón.');
  return rows[0];
}
/** Lee el estado de gestión de cada matrícula. No realiza escrituras. */
function bienestarMorasEstadosGestion(month) {
  const ctx=beMorGestionContext_(month),map=new Map();
  for(const r of beMorGestionRead_(ctx)){
    if(map.has(r.id)){map.set(r.id,{id:r.id,state:'',ambiguous:true,writable:false});continue;}
    map.set(r.id,{id:r.id,state:r.state,ambiguous:false,writable:!r.formula});
  }
  return {ok:true,month:ctx.sheet.getName(),rows:Array.from(map.values())};
}
/** Lee la celda que se editará, consultando permisos efectivos. */
function bienestarMoraEstadoGestion(month,matricula) {
  const ctx=beMorGestionContext_(month),r=beMorGestionUnique_(ctx,matricula);
  const cell=ctx.sheet.getRange(r.row,ctx.stateCol);
  return {ok:true,id:r.id,state:r.state,writable:!r.formula&&cell.canEdit(),month:ctx.sheet.getName()};
}
/** Actualiza una sola celda (Estado de gestión, no Estado académico). */
function bienestarGuardarMoraEstadoGestion(month,matricula,expected,value) {
  if(typeof expected!=='string'||typeof value!=='string')throw new Error('Formato de estado inválido.');
  if(value.length>49000)throw new Error('El estado supera el límite de 49.000 caracteres.');
  const lock=LockService.getScriptLock();
  if(!lock.tryLock(15000))throw new Error('Otra edición está en curso. Volvé a intentar.');
  try{
    const ctx=beMorGestionContext_(month),r=beMorGestionUnique_(ctx,matricula);
    const cell=ctx.sheet.getRange(r.row,ctx.stateCol);
    if(beMorGestionMat_(ctx.sheet.getRange(r.row,ctx.matCol).getDisplayValue())!==r.id)throw new Error('La fila cambió. Volvé a abrir la ficha.');
    if(!cell.canEdit())throw new Error('La cuenta que ejecuta la app no tiene permiso de edición en Estado de gestión.');
    if(cell.getFormula())throw new Error('La celda contiene una fórmula y no se puede reemplazar desde la app.');
    const current=cell.getDisplayValue();
    if(current!==expected)return {ok:false,conflict:true,state:current,message:'La hoja cambió desde la última lectura. Revisá el estado actual antes de guardar.'};
    if(value!==current){
      if(value==='')cell.clearContent();
      else cell.setRichTextValue(SpreadsheetApp.newRichTextValue().setText(value).build());
      SpreadsheetApp.flush();
    }
    return {ok:true,id:r.id,state:cell.getDisplayValue(),month:ctx.sheet.getName(),writable:true};
  }finally{lock.releaseLock();}
}
