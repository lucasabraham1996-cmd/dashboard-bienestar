/**
 * MorososObservaciones.gs — Dashboard Bienestar.
 * Agregar este archivo al mismo proyecto Apps Script que contiene Morosos.gs.
 * Reutiliza la propiedad MOROSOS_ID y la implementación de acceso restringido.
 * No ejecuta escrituras al instalarse.
 */
function beMorObsNorm_(v) {
  return String(v == null ? '' : v).normalize('NFD').replace(/[\u0300-\u036f]/g,'').toLowerCase().replace(/[^a-z0-9]+/g,' ').trim();
}
function beMorObsMat_(v) {
  return String(v == null ? '' : v).trim().replace(/^0+(?=\d+$)/,'');
}
function beMorObsContext_(month) {
  const months=['enero','febrero','marzo','abril','mayo','junio','julio','agosto','septiembre','octubre','noviembre','diciembre'];
  const wanted=beMorObsNorm_(month);
  if (!months.includes(wanted)) throw new Error('Mes del padrón inválido.');
  const id=PropertiesService.getScriptProperties().getProperty('MOROSOS_ID');
  if (!id) throw new Error('Configurá la propiedad MOROSOS_ID del proyecto.');
  const ss=SpreadsheetApp.openById(id);
  const sheet=ss.getSheets().find(s=>!s.isSheetHidden()&&beMorObsNorm_(s.getName())===wanted);
  if (!sheet) throw new Error('No se encuentra la pestaña del padrón '+month+'.');
  const headers=sheet.getRange(1,1,1,sheet.getLastColumn()).getDisplayValues()[0].map(beMorObsNorm_);
  const mats=headers.map((h,i)=>/^(matr|mat|matricula|matricula alumno|matricula del alumno|n matricula|numero de matricula)$/.test(h)?i+1:0).filter(Boolean);
  const observations=headers.map((h,i)=>h==='observaciones'?i+1:0).filter(Boolean);
  if(mats.length!==1||observations.length!==1)throw new Error('La pestaña '+sheet.getName()+' debe tener exactamente una columna Matr y una columna Observaciones.');
  return {sheet,matCol:mats[0],obsCol:observations[0],last:sheet.getLastRow()};
}
function beMorObsRead_(ctx) {
  if(ctx.last<2)return [];
  const count=ctx.last-1;
  const mats=ctx.sheet.getRange(2,ctx.matCol,count,1).getDisplayValues();
  const obs=ctx.sheet.getRange(2,ctx.obsCol,count,1).getDisplayValues();
  const formulas=ctx.sheet.getRange(2,ctx.obsCol,count,1).getFormulas();
  return mats.map((m,i)=>({id:beMorObsMat_(m[0]),observation:String(obs[i][0]||''),formula:!!formulas[i][0],row:i+2})).filter(r=>r.id);
}
function beMorObsUnique_(ctx,matricula) {
  const id=beMorObsMat_(matricula);
  if(!id)throw new Error('Matrícula inválida.');
  const rows=beMorObsRead_(ctx).filter(r=>r.id===id);
  if(rows.length!==1)throw new Error(rows.length?'La matrícula está duplicada. Revisá el padrón antes de editar.':'La matrícula ya no figura en este padrón.');
  return rows[0];
}
/** Lee las observaciones del mes solicitado sin modificar ninguna celda. */
function bienestarMorasObservaciones(month) {
  const ctx=beMorObsContext_(month),map=new Map();
  for(const r of beMorObsRead_(ctx)){
    if(map.has(r.id)){map.set(r.id,{id:r.id,observation:'',ambiguous:true,writable:false});continue;}
    map.set(r.id,{id:r.id,observation:r.observation,ambiguous:false,writable:!r.formula});
  }
  return {ok:true,month:ctx.sheet.getName(),rows:Array.from(map.values())};
}
/** Consulta la celda actual antes de editar. */
function bienestarMoraObservacion(month,matricula) {
  const ctx=beMorObsContext_(month),r=beMorObsUnique_(ctx,matricula);
  return {ok:true,id:r.id,observation:r.observation,writable:!r.formula,month:ctx.sheet.getName()};
}
/** Guarda texto literal en la fila encontrada por matrícula. Rechaza cambios simultáneos. */
function bienestarGuardarMoraObservacion(month,matricula,expected,observation) {
  if(typeof expected!=='string'||typeof observation!=='string')throw new Error('Formato de observación inválido.');
  if(observation.length>49000)throw new Error('La observación supera el límite de 49.000 caracteres.');
  const lock=LockService.getScriptLock();
  if(!lock.tryLock(15000))throw new Error('Otra edición está en curso. Volvé a intentar.');
  try{
    const ctx=beMorObsContext_(month),r=beMorObsUnique_(ctx,matricula);
    const cell=ctx.sheet.getRange(r.row,ctx.obsCol);
    if(beMorObsMat_(ctx.sheet.getRange(r.row,ctx.matCol).getDisplayValue())!==r.id)throw new Error('La fila cambió. Volvé a abrir la ficha.');
    if(cell.getFormula())throw new Error('La celda contiene una fórmula y no se puede reemplazar desde la app.');
    const current=cell.getDisplayValue();
    if(current!==expected)return {ok:false,conflict:true,observation:current,message:'La hoja cambió desde la última lectura. Recargá y revisá el texto antes de guardar.'};
    if(observation!==current){
      if(observation==='')cell.clearContent();
      else cell.setRichTextValue(SpreadsheetApp.newRichTextValue().setText(observation).build());
      SpreadsheetApp.flush();
    }
    return {ok:true,id:r.id,observation:cell.getDisplayValue(),month:ctx.sheet.getName(),writable:true};
  }finally{lock.releaseLock();}
}
