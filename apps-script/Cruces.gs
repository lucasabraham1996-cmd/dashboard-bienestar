// Cruces.gs — requiere Fichas.gs, Ingresantes.gs y Morosos.gs activos.
// Todas las consultas respetan la identidad y permisos del usuario que accede.
function cruceMatricula_(v){return String(v==null?'':v).trim()}
function cruceRetencion_(key){
  const ss=bienestarAcceso_(),sh=ss.getSheetByName('Gestiones');
  if(!sh)throw new Error('No se encuentra Gestiones.');
  const d=bienestarDatos_(ss),norm=bienestarNormal_;
  if(norm(d.headers[0])!=='id'||norm(d.headers[1])!=='matricula'||norm(d.headers[7])!=='observacion vigente'||norm(d.headers[16])!=='observ.')throw new Error('Cambió la estructura de Gestiones.');
  const rows=[];
  d.values.forEach((r,i)=>{
    if(cruceMatricula_(r[1])!==key||!r[0])return;
    const notes=sh.getRange(i+2,8,1,10).getNotes()[0];
    rows.push({id:String(r[0]),estado:String(r[6]||''),motivo:String(r[5]||''),carrera:String(r[3]||''),creado:String(r[12]||''),actualizado:String(r[13]||''),resuelto:String(r[11]||''),observacion:String(r[7]||''),adicional:String(r[16]||''),notaH:String(notes[0]||''),notaQ:String(notes[9]||''),excluido:norm(r[17])==='x'});
  });
  const ids=new Set(rows.map(r=>r.id.trim())),changes=[],log=ss.getSheetByName('Cambios CRM');let logAvailable=false;
  if(log&&log.getLastColumn()>=8){
    const h=log.getRange(1,1,1,8).getDisplayValues()[0].map(norm);
    if(h[0]==='fecha de importacion'&&h[2]==='id'&&h[7]==='columnas modificadas'){
      logAvailable=true;
      if(log.getLastRow()>1)log.getRange(2,1,log.getLastRow()-1,8).getDisplayValues().forEach(r=>{if(ids.has(String(r[2]||'').trim()))changes.push({id:String(r[2]),fecha:String(r[0]),tipo:String(r[4]||''),anterior:String(r[5]||''),nuevo:String(r[6]||''),campos:String(r[7]||'')})});
    }
  }
  return {rows,changes,logAvailable};
}
function bienestarCruceMatricula(matricula){
  const a=Session.getActiveUser().getEmail(),e=Session.getEffectiveUser().getEmail();
  if(!a||!e||a.toLowerCase()!==e.toLowerCase())throw new Error('Acceso restringido a los usuarios autorizados.');
  const key=cruceMatricula_(matricula);
  if(!key||key.length>100)throw new Error('Matrícula inválida.');
  const safe=(fn)=>{try{return Object.assign({ok:true},fn())}catch(err){return {ok:false,error:String(err&&err.message||err)}}};
  const ret=safe(()=>cruceRetencion_(key));
  const ing=safe(()=>{const d=bienestarIngresantes2027();return {rows:d.rows.filter(r=>cruceMatricula_(r.id)===key).map(r=>({estado:r.estado,carrera:r.carrera,modalidad:r.modalidad,fecha:r.fecha,obs:r.obs,duplicada:r.duplicada}))}});
  const mor=safe(()=>{const d=bienestarMorosos();
    // El padrón general omite matrículas duplicadas. Verificar la matrícula concreta antes de presentar su deuda.
    const id=PropertiesService.getScriptProperties().getProperty('MOROSOS_ID'),sh=SpreadsheetApp.openById(id).getSheetByName(d.month),n=sh.getLastRow()-1;
    const matches=n>0?sh.getRange(2,1,n,1).getDisplayValues().filter(r=>cruceMatricula_(r[0])===key).length:0;
    if(matches>1)return {month:d.month,year:d.year,ambiguous:true,rows:[]};
    return {month:d.month,year:d.year,rows:d.rows.filter(r=>cruceMatricula_(r.id)===key).map(r=>({q:r.q,previous:r.previous,result:r.result,status:r.status,inactive:r.inactive,academic:r.academic,reason:r.reason,debt:r.debt,detail:r.detail}))}
  });
  return {matricula:key,ret,ing,mor,updated:new Date().toISOString()};
}
