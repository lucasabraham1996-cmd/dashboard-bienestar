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
  return {spreadsheetId:id,sheet,matCol:mats[0],stateCol:states[0],last:sheet.getLastRow()};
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
  const rows=beMorGestionRead_(ctx);
  // Una sola lectura de metadatos por padrón. El listado sigue disponible si falla el servicio.
  if(rows.some(r=>r.state)){try{beMorGestionTablas_(ctx);}catch(e){ctx.gestionTables=[];}}
  for(const r of rows){
    if(map.has(r.id)){map.set(r.id,{id:r.id,state:'',ambiguous:true,writable:false});continue;}
    const palette=r.state?beMorGestionOpcionesTabla_(ctx,r.row).colors||[]:[];
    const color=palette.find(c=>c.value===r.state)||null;
    map.set(r.id,{id:r.id,state:r.state,ambiguous:false,writable:!r.formula,color});
  }
  return {ok:true,month:ctx.sheet.getName(),rows:Array.from(map.values())};
}
/** Consulta las tablas nativas: sus desplegables no aparecen en Range.getDataValidation(). */
function beMorGestionTablas_(ctx) {
  if(Array.isArray(ctx.gestionTables))return ctx.gestionTables;
  const fields='properties(spreadsheetTheme(themeColors)),sheets(properties(sheetId),tables(range,columnProperties(columnIndex,columnName,columnType,dataValidationRule)))';
  let meta;
  if(typeof Sheets!=='undefined' && Sheets.Spreadsheets) {
    try{meta=Sheets.Spreadsheets.get(ctx.spreadsheetId,{fields,includeGridData:false});}
    catch(e){/* Intentar la API REST si el servicio avanzado no está disponible. */}
  }
  if(!meta) {
    try{
      const url='https://sheets.googleapis.com/v4/spreadsheets/'+encodeURIComponent(ctx.spreadsheetId)+'?fields='+encodeURIComponent(fields)+'&includeGridData=false';
      const response=UrlFetchApp.fetch(url,{headers:{Authorization:'Bearer '+ScriptApp.getOAuthToken()},muteHttpExceptions:true});
      if(response.getResponseCode()!==200)throw new Error('Sheets API HTTP '+response.getResponseCode());
      meta=JSON.parse(response.getContentText());
    }catch(e){
      throw new Error('No se pudo leer el desplegable de la tabla. En Apps Script, agregá Google Sheets API en Servicios (+), guardá y actualizá la implementación. Si el error continúa, revisá los permisos de la cuenta.');
    }
  }
  const sheet=(meta.sheets||[]).find(s=>s.properties&&Number(s.properties.sheetId||0)===Number(ctx.sheet.getSheetId()));
  if(!sheet)throw new Error('Sheets API no devolvió la pestaña del padrón.');
  ctx.gestionTheme=(meta.properties&&meta.properties.spreadsheetTheme&&meta.properties.spreadsheetTheme.themeColors)||[];
  ctx.gestionTables=sheet.tables||[];
  return ctx.gestionTables;
}
function beMorGestionHex_(style,theme) {
  if(!style)return null;
  if(style.themeColor){const match=(theme||[]).find(t=>t.colorType===style.themeColor);style=match&&match.color||style;}
  const rgb=style.rgbColor;
  if(!rgb||typeof rgb!=='object')return null;
  const values=['red','green','blue'].map(k=>rgb[k]==null?0:Number(rgb[k]));
  if(values.some(v=>!Number.isFinite(v)||v<0||v>1))return null;
  return '#'+values.map(v=>Math.round(255*v).toString(16).padStart(2,'0')).join('');
}
function beMorGestionColores_(condition,theme) {
  return (condition.values||[]).map(v=>{
    const style=v.dropdownStyle||{};
    return {value:String(v.userEnteredValue??''),background:beMorGestionHex_(style.backgroundColorStyle,theme),foreground:beMorGestionHex_(style.foregroundColorStyle,theme)};
  }).filter(c=>c.value&&c.background);
}
function beMorGestionOpcionesTabla_(ctx,row) {
  const col=ctx.stateCol-1,rowIndex=row-1;
  for(const table of beMorGestionTablas_(ctx)){
    const range=table.range||{},startRow=range.startRowIndex||0,startCol=range.startColumnIndex||0;
    if(rowIndex<=startRow||rowIndex>=range.endRowIndex||col<startCol||col>=range.endColumnIndex)continue;
    const column=(table.columnProperties||[]).find(c=>Number(c.columnIndex||0)===col-startCol&&beMorGestionNorm_(c.columnName)==='estado de gestion');
    if(!column||column.columnType!=='DROPDOWN')continue;
    const condition=column.dataValidationRule&&column.dataValidationRule.condition;
    if(!condition||condition.type!=='ONE_OF_LIST')continue;
    const values=(condition.values||[]).map(v=>v.userEnteredValue);
    return {configured:true,options:Array.from(new Set(values.map(v=>String(v==null?'':v)).filter(v=>v!==''))),colors:beMorGestionColores_(condition,ctx.gestionTheme),source:'table'};
  }
  return {configured:false,options:[]};
}
/** Lee opciones de una validación de celda o una columna desplegable de tabla nativa. */
function beMorGestionOpciones_(cell,ctx,row) {
  const rule=cell.getDataValidation();
  if(!rule)return beMorGestionOpcionesTabla_(ctx,row);
  const type=rule.getCriteriaType();
  const args=rule.getCriteriaValues();
  const criteria=SpreadsheetApp.DataValidationCriteria;
  let values;
  if(type===criteria.VALUE_IN_LIST)values=args[0];
  else if(type===criteria.VALUE_IN_RANGE)values=args[0].getDisplayValues().reduce((out,row)=>out.concat(row),[]);
  else return {configured:false,options:[]};
  return {configured:true,options:Array.from(new Set(values.map(v=>String(v==null?'':v)).filter(v=>v!=='')))};
}
/** Lee la celda que se editará y su desplegable actual, consultando permisos efectivos. */
function bienestarMoraEstadoGestion(month,matricula) {
  const ctx=beMorGestionContext_(month),r=beMorGestionUnique_(ctx,matricula);
  const cell=ctx.sheet.getRange(r.row,ctx.stateCol);
  const dropdown=beMorGestionOpciones_(cell,ctx,r.row);
  return {ok:true,id:r.id,state:r.state,writable:!r.formula&&cell.canEdit(),month:ctx.sheet.getName(),dropdown};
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
    const dropdown=beMorGestionOpciones_(cell,ctx,r.row);
    if(!dropdown.configured || (value!==''&&!dropdown.options.includes(value)))return {ok:false,invalidOption:true,state:current,dropdown,message:'Las opciones del Sheet cambiaron. Recargá la ficha y seleccioná una opción vigente.'};
    if(value!==current){
      if(value==='')cell.clearContent();
      else cell.setRichTextValue(SpreadsheetApp.newRichTextValue().setText(value).build());
      SpreadsheetApp.flush();
    }
    return {ok:true,id:r.id,state:cell.getDisplayValue(),month:ctx.sheet.getName(),writable:true,dropdown};
  }finally{lock.releaseLock();}
}
