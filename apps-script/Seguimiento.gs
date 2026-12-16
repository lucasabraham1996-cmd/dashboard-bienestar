// Seguimiento.gs. Configurar propiedad SEGUIMIENTO_ID.
// Sólo lectura. El padrón y las alertas permanecen dentro de Apps Script.
function segNorm_(v){return String(v==null?'':v).trim().toLowerCase().normalize('NFD').replace(/[\u0300-\u036f]/g,'')}
function segValidDate_(y,m,d){const dt=new Date(Date.UTC(y,m-1,d));return y>=2000&&y<=2100&&dt.getUTCFullYear()===y&&dt.getUTCMonth()===m-1&&dt.getUTCDate()===d?dt.toISOString().slice(0,10):''}
function segDate_(v,zone){
 if(v instanceof Date&&!isNaN(v.getTime()))return Utilities.formatDate(v,zone,'yyyy-MM-dd');
 if(typeof v==='number'&&Number.isFinite(v)&&v>36526&&v<73416)return new Date((Math.floor(v)-25569)*86400000).toISOString().slice(0,10);
 let s=String(v||'').trim(),m=s.match(/^(\d{1,2})\/(\d{1,2})\/(\d{2}|\d{4})(?=\s|$)/);
 if(m)return segValidDate_(+m[3]+(m[3].length===2?2000:0),+m[2],+m[1]);
 m=s.match(/^(\d{4})-(\d{2})-(\d{2})(?=T|\s|$)/);return m?segValidDate_(+m[1],+m[2],+m[3]):'';
}
function segAttendance_(v,zone){let m=String(v||'').match(/UltPresente\s*:\s*(\d{1,2}\/\d{1,2}\/(?:\d{4}|\d{2}))(?=\s|;|$)/i);return m?segDate_(m[1],zone):''}
function segDays_(date,today){if(!date)return null;let d=(Date.parse(today+'T00:00:00Z')-Date.parse(date+'T00:00:00Z'))/86400000;return Number.isInteger(d)&&d>=0?d:null}
function segRow_(r,d,zone,today){
 let id=String(d[1]||'').trim(),active=segNorm_(d[8])==='si',academic=active?'activo':segNorm_(d[8])==='no'?'inactivo':'revisar',division=String(d[0]||''),career=morDivision_(division),att=segAttendance_(d[12],zone),team=segDate_(r[14],zone),autog=segDate_(r[15],zone),dates=[att,team,autog],days=dates.map(x=>segDays_(x,today)),keys=['asistencia','teams','autog'],alerts=active?keys.filter((k,i)=>days[i]!=null&&days[i]>15):[];
 return {id,career:career.career,mode:career.mode,division,last:String(d[2]||''),first:String(d[3]||''),phone:String(d[4]||''),mobile:String(d[5]||''),email:String(d[6]||''),sem:String(d[7]||''),academic,active,inactivation:String(d[9]||''),reason:String(d[10]||''),payments:String(d[11]||''),attendance:String(d[12]||''),remaining:String(d[13]||''),dates,days,teamText:String(d[14]||''),autogText:String(d[15]||''),attendanceNA:/^distancia(?:;|$)/i.test(String(d[12]||'').trim()),alerts};
}
function segSource_(){
 const a=Session.getActiveUser().getEmail(),e=Session.getEffectiveUser().getEmail();
 if(!a||!e||a.toLowerCase()!==e.toLowerCase())throw new Error('Acceso restringido a usuarios autorizados con permisos en las planillas.');
 const id=PropertiesService.getScriptProperties().getProperty('SEGUIMIENTO_ID');if(!id)throw new Error('Falta configurar SEGUIMIENTO_ID.');
 const ss=SpreadsheetApp.openById(id),sh=ss.getSheets().find(s=>s.getSheetId()===0);
 if(!sh||sh.getLastColumn()<16)throw new Error('No se encuentra la hoja de Seguimiento esperada.');
 const expected=['carr','matr','apellido','nombres','telefono','celular','email','semestre','activo?','inactivacion','motivo inactivacion','pagos al dia?','asistencia','faltan','ult acceso teams','ult acceso autog'];
 const headers=sh.getRange(1,1,1,16).getDisplayValues()[0];if(expected.some((v,i)=>segNorm_(headers[i])!==v))throw new Error('Cambió la estructura de la hoja de Seguimiento.');
 return {ss,sh,headers};
}
function bienestarSeguimiento(){
 const {ss,sh,headers}=segSource_(),today=Utilities.formatDate(new Date(),'America/Argentina/Cordoba','yyyy-MM-dd'),zone=ss.getSpreadsheetTimeZone(),n=sh.getLastRow()-1;
 let rows=[],counts=new Map();
 if(n>0){const rg=sh.getRange(2,1,n,16),raw=rg.getValues(),disp=rg.getDisplayValues();disp.forEach((d,i)=>{let k=String(d[1]||'').trim();if(!k)return;let row=segRow_(raw[i],d,zone,today);row.row=i+2;rows.push(row);counts.set(k,(counts.get(k)||0)+1)})}
 let mor={ok:false,error:'Sin consulta'};
 try{
  const d=bienestarMorosos(),map=new Map(d.rows.map(r=>[String(r.id).trim(),r])),dupes=new Set();
  const mid=PropertiesService.getScriptProperties().getProperty('MOROSOS_ID'),ms=SpreadsheetApp.openById(mid).getSheets().find(s=>segNorm_(s.getName())===segNorm_(d.month)),seen=new Set();
  if(ms&&ms.getLastRow()>1)ms.getRange(2,1,ms.getLastRow()-1,1).getDisplayValues().forEach(r=>{let k=String(r[0]||'').trim();if(!k)return;if(seen.has(k))dupes.add(k);seen.add(k)});
  rows.forEach(r=>{const m=map.get(r.id);r.mora=dupes.has(r.id)?{state:'duplicada'}:!m?{state:'no_figura'}:{state:m.status,q:m.q,result:m.result,inactive:m.inactive,materias:m.materias||'sin_dato'}});
  mor={ok:true,month:d.month,year:d.year};
 }catch(e){mor={ok:false,error:String(e&&e.message||e)};rows.forEach(r=>r.mora={state:'no_disponible'})}
 rows.forEach(r=>{r.duplicada=counts.get(r.id)>1;if(r.duplicada){r.alerts=[];return}if(r.active&&r.mora.state!=='regularizado'&&r.mora.q>0)r.alerts.push('mora')});
 return {headers,rows,today,mor,updated:new Date().toISOString(),duplicates:[...counts.values()].filter(n=>n>1).length};
}
function bienestarSeguimientoFicha(matricula){
 const key=String(matricula||'').trim();if(!key||key.length>100)throw new Error('Matrícula inválida.');
 const {ss,sh}=segSource_(),today=Utilities.formatDate(new Date(),'America/Argentina/Cordoba','yyyy-MM-dd'),n=sh.getLastRow()-1,rows=[];
 if(n>0){const ids=sh.getRange(2,2,n,1).getDisplayValues();ids.forEach((r,i)=>{if(String(r[0]).trim()===key){const range=sh.getRange(i+2,1,1,16);rows.push(segRow_(range.getValues()[0],range.getDisplayValues()[0],ss.getSpreadsheetTimeZone(),today))}})}
 return {matricula:key,rows,today};
}
