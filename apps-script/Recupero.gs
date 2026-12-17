// Recupero y exportaciones de listados. Sólo lectura, con identidad del usuario.
// Configurar RECUPERO_ID en las propiedades del proyecto; no incluir IDs privados en GitHub.
function recAccess_(){
 const a=Session.getActiveUser().getEmail(),e=Session.getEffectiveUser().getEmail();
 if(!a||!e||a.toLowerCase()!==e.toLowerCase())throw new Error('Acceso restringido: ejecutar como usuario que accede.');
}
function recNorm_(x){return String(x??'').trim().toLowerCase().normalize('NFD').replace(/[\u0300-\u036f]/g,'')}
function recFlag_(x){let s=recNorm_(x);return ['si','true','verdadero','1','x','✓'].includes(s)?'si':['no','false','falso','0'].includes(s)?'no':'sin_dato'}
function recSource_(){
 recAccess_();const id=PropertiesService.getScriptProperties().getProperty('RECUPERO_ID');
 if(!id)throw new Error('Falta configurar RECUPERO_ID en Apps Script.');
 const ss=SpreadsheetApp.openById(id),sh=ss.getSheets().find(s=>s.getSheetId()===0&&s.getName()==='Hoja 1');
 if(!sh||sh.getLastColumn()<12)throw new Error('No se encuentra Hoja 1 con las columnas A:L.');
 const expected=['Carr','Matr','Alumno','Estado','Tel','Cel','Email','Ult Division','Debe Pagar Matricula','Adeuda Cuotas','Debería Cursar','Rematriculado'];
 const h=sh.getRange(1,1,1,12).getDisplayValues()[0];
 if(expected.some((v,i)=>recNorm_(h[i])!==recNorm_(v)))throw new Error('Cambió la estructura de Hoja 1. Revisá los encabezados A:L.');
 return sh;
}
function bienestarRecupero(){
 const sh=recSource_(),n=sh.getLastRow()-1,head=sh.getRange(1,1,1,12).getDisplayValues()[0],data=n>0?sh.getRange(2,1,n,12).getDisplayValues():[],counts=new Map();
 data.forEach(r=>{let k=String(r[1]).trim();if(k)counts.set(k,(counts.get(k)||0)+1)});
 const rows=data.flatMap((r,i)=>{let id=String(r[1]).trim();if(!id)return [];return [{row:i+2,id,division:r[0],name:r[2],state:r[3],phone:r[4],mobile:r[5],email:r[6],lastDivision:r[7],matricula:recFlag_(r[8]),debt:recFlag_(r[9]),subjects:r[10],remat:recFlag_(r[11]),duplicate:counts.get(id)>1,raw:r}]});
 return {headers:head,rows,updated:new Date().toISOString(),duplicates:[...counts.values()].filter(n=>n>1).length};
}

// Exportar las filas de las bases autorizadas, sin truncar a la página visible.
// Las claves se validan y no se acepta un ID de planilla, rango ni nombre de hoja del cliente.
function bienestarExportarListado(mod,selection){
 recAccess_();const p=selection||{};let sh,keyIndex=0,allowed,month='';
 const keys=Array.isArray(p.keys)?p.keys.map(x=>String(x??'').trim()):null;
 if(keys&&(keys.length>12000||keys.some(k=>!k||k.length>300)))throw new Error('Selección inválida.');
 if(mod==='ret'){
  const ss=bienestarAcceso_();sh=ss.getSheetByName('Gestiones');
  const f=p.filters||{};const d=bienestarListarAlumnos_(f,true);
  allowed=new Set(d.rows.map(r=>String(r.id).trim()));
  if(keys){const selected=new Set(keys);allowed=new Set([...allowed].filter(k=>selected.has(k)))}
 }else if(mod==='ing'){sh=ingHoja_().sh}
 else if(mod==='seg'){sh=segSource_().sh;keyIndex=1}
 else if(mod==='special'){sh=dbeSource_().sh}
 else if(mod==='mor'){
  const id=PropertiesService.getScriptProperties().getProperty('MOROSOS_ID');if(!id)throw new Error('MOROSOS_ID sin configurar.');
  month=['Enero','Febrero','Marzo','Abril','Mayo','Junio','Julio','Agosto','Septiembre','Octubre','Noviembre','Diciembre'][Number(Utilities.formatDate(new Date(),'America/Argentina/Cordoba','M'))-1];
  if(p.month!==month)throw new Error('Cambió el mes del padrón. Actualizá Morosos antes de exportar.');
  sh=SpreadsheetApp.openById(id).getSheets().find(s=>recNorm_(s.getName())===recNorm_(month));
 }else throw new Error('Módulo inválido.');
 if(!sh)throw new Error('No se encuentra la hoja original.');
 if(mod!=='ret'){if(!keys)throw new Error('Falta la selección del listado.');allowed=new Set(keys)}
 const n=sh.getLastRow(),w=sh.getLastColumn();if(n>20000||w>200)throw new Error('La base supera el límite de exportación.');
 const all=sh.getRange(1,1,Math.max(1,n),w).getDisplayValues(),head=all.shift(),rows=all.filter(r=>{if(!String(r[keyIndex]||'').trim())return false;return allowed.has(mod==='special'?dbeKey_(r):String(r[keyIndex]).trim())});
 return {headers:head.map((h,i)=>h||'Columna '+(i+1)),rows,source:sh.getName(),updated:new Date().toISOString()};
}
