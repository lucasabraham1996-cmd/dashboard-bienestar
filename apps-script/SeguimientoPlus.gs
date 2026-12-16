// SeguimientoPlus.gs — requiere Seguimiento.gs, Morosos.gs y Cruces.gs.
// La fecha de próximo seguimiento se guarda en Q, sin modificar A:P.
function segPlusDistance_(r){return r.mode===2||r.attendanceNA===true}
function segPlusFix_(r){if(segPlusDistance_(r)){r.attendanceNA=true;r.days[0]=null;r.dates[0]='';r.alerts=r.alerts.filter(a=>a!=='asistencia')}return r}
function segPlusAgenda_(sh){
 const head=sh.getRange(1,17),header=head.getDisplayValue().trim(),n=sh.getLastRow()-1;if(head.getFormula())throw new Error('Q1 contiene una fórmula; no se sobrescribirá.');
 if(header&&segNorm_(header)!=='proximo seguimiento')throw new Error('La columna Q tiene otro encabezado; no se sobrescribirá.');
 if(!header&&n>0){const cells=sh.getRange(2,17,n,1);if(cells.getDisplayValues().some(r=>String(r[0]).trim())||cells.getFormulas().some(r=>r[0]))throw new Error('Q contiene datos o fórmulas; no se sobrescribirá.')}
 return !!header;
}
function segPlusDate_(v,zone){return segDate_(v,zone)}
// Lectura independiente: la agenda no depende del cruce de morosos ni de la carga del padrón.
function bienestarAgendaSeguimiento(){
 const {ss,sh}=segSource_(),today=Utilities.formatDate(new Date(),'America/Argentina/Cordoba','yyyy-MM-dd'),has=segPlusAgenda_(sh),n=sh.getLastRow()-1,zone=ss.getSpreadsheetTimeZone(),entries=[],counts=new Map();
 if(n>0&&has){
  const ids=sh.getRange(2,2,n,1).getDisplayValues(),active=sh.getRange(2,9,n,1).getDisplayValues(),range=sh.getRange(2,17,n,1),raw=range.getValues(),disp=range.getDisplayValues(),formulas=range.getFormulas();
  ids.forEach((r,i)=>{let id=String(r[0]||'').trim();if(id)counts.set(id,(counts.get(id)||0)+1)});
  ids.forEach((r,i)=>{let id=String(r[0]||'').trim(),display=String(disp[i][0]||'').trim();if(!id||(!display&&!formulas[i][0]))return;
   // Priorizar la fecha visible en la hoja para evitar desfases de zona horaria.
   let followup=segPlusDate_(display,zone)||segPlusDate_(raw[i][0],zone),invalid=!!formulas[i][0]||!followup||counts.get(id)>1;
   entries.push({id,followup:followup||'',invalid,active:segNorm_(active[i][0])==='si'});
  });
 }
 return {ok:true,today,entries,updated:new Date().toISOString()};
}
function bienestarSeguimientoV2(){
 const d=bienestarSeguimiento();let agenda={ok:true};
 d.rows.forEach(r=>{segPlusFix_(r);r.followup='';r.followupInvalid=false});
 try{const a=bienestarAgendaSeguimiento(),map=new Map(a.entries.map(r=>[r.id,r]));d.today=a.today;d.rows.forEach(r=>{let v=map.get(r.id);if(v){r.followup=v.followup;r.followupInvalid=v.invalid||r.duplicada||v.active!==r.active}})}
 catch(e){agenda={ok:false,error:String(e&&e.message||e)}}
 d.agenda=agenda;return d;
}
function bienestarGuardarSeguimiento(matricula,date,expected){
 const key=String(matricula||'').trim(),value=String(date||'').trim(),before=String(expected||'').trim();
 if(!key||key.length>100||value&&(!/^\d{4}-\d{2}-\d{2}$/.test(value)||segDate_(value,'GMT')!==value))throw new Error('Matrícula o fecha inválida.');
 const lock=LockService.getScriptLock();lock.waitLock(15000);
 try{
  const {ss,sh}=segSource_(),has=segPlusAgenda_(sh),n=sh.getLastRow()-1;if(n<1)throw new Error('No hay alumnos.');
  const ids=sh.getRange(2,2,n,1).getDisplayValues(),matches=[];ids.forEach((r,i)=>{if(String(r[0]).trim()===key)matches.push(i+2)});
  if(matches.length!==1)throw new Error('Matrícula ausente o duplicada. No se modificó la hoja.');
  const row=matches[0],active=segNorm_(sh.getRange(row,9).getDisplayValue())==='si';
  if(value&&!active)throw new Error('Sólo se programan alertas para alumnos activos.');
  const cell=sh.getRange(row,17),zone=ss.getSpreadsheetTimeZone(),old=segPlusDate_(cell.getDisplayValue(),zone)||segPlusDate_(cell.getValue(),zone);
  if(cell.getFormula()||String(cell.getDisplayValue()).trim()&&!old)throw new Error('Q contiene un dato no reconocido o fórmula. Revisalo en la planilla.');
  if(old!==before)throw new Error('La fecha cambió en la planilla. Actualizá antes de guardar.');
  if(!has)sh.getRange(1,17).setValue('Próximo seguimiento');
  if(value)cell.setValue(Utilities.parseDate(value,zone,'yyyy-MM-dd')).setNumberFormat('dd/MM/yyyy');else cell.clearContent();
  SpreadsheetApp.flush();return {id:key,followup:value};
 }finally{lock.releaseLock()}
}
function segPlusContacts_(key){
 const contacts=[],warnings=[];
 const add=(source,row,p,c,mail)=>{if(!row)return;for(let [type,i] of [['Teléfono',p],['Celular',c],['Email',mail]]){let v=String(row[i]||'').trim();if(v&&v!=='0'&&v!=='-'&&v!=='N/D')contacts.push({source,type,value:v})}};
 const safe=(source,fn)=>{try{fn()}catch(e){warnings.push(source+': '+String(e&&e.message||e))}};
 safe('Seguimiento',()=>{const {sh}=segSource_(),n=sh.getLastRow()-1;if(n<1)return;const r=sh.getRange(2,1,n,7).getDisplayValues().filter(x=>String(x[1]).trim()===key);if(r.length===1)add('Seguimiento',r[0],4,5,6);else if(r.length>1)warnings.push('Seguimiento: matrícula duplicada')});
 safe('Morosos',()=>{const id=PropertiesService.getScriptProperties().getProperty('MOROSOS_ID');if(!id)throw new Error('Base no configurada');const ss=SpreadsheetApp.openById(id),month=Number(Utilities.formatDate(new Date(),'America/Argentina/Cordoba','M')),names=['Enero','Febrero','Marzo','Abril','Mayo','Junio','Julio','Agosto','Septiembre','Octubre','Noviembre','Diciembre'],sh=ss.getSheets().find(s=>segNorm_(s.getName())===segNorm_(names[month-1]));if(!sh)throw new Error('No existe la hoja del mes actual');const h=sh.getRange(1,1,1,8).getDisplayValues()[0].map(segNorm_);if(h[0]!=='matr'||h[5]!=='telefono'||h[6]!=='celular'||h[7]!=='email')throw new Error('Estructura no reconocida');const n=sh.getLastRow()-1;if(n<1)return;const r=sh.getRange(2,1,n,8).getDisplayValues().filter(x=>String(x[0]).trim()===key);if(r.length===1)add('Morosos',r[0],5,6,7);else if(r.length>1)warnings.push('Morosos: matrícula duplicada')});
 return {rows:contacts,warnings};
}
function bienestarCruceCompleto(matricula){
 const a=Session.getActiveUser().getEmail(),e=Session.getEffectiveUser().getEmail(),key=String(matricula||'').trim();
 if(!a||!e||a.toLowerCase()!==e.toLowerCase()||!key||key.length>100)throw new Error('Acceso restringido o matrícula inválida.');
 let d;try{d=bienestarCruceMatricula(key)}catch(e){d={matricula:key,ing:{ok:false,error:'Cruce no disponible'},ret:{ok:false,error:'Cruce no disponible'},mor:{ok:false,error:'Cruce no disponible'}}}
 try{const s=bienestarSeguimientoFicha(key);d.seg={ok:true,rows:s.rows.map(segPlusFix_),today:s.today,ambiguous:s.rows.length>1}}catch(e){d.seg={ok:false,error:String(e&&e.message||e)}}
 d.contacts=segPlusContacts_(key);return d;
}

// El origen determina si es necesario leer el padrón de Ingresantes.
function bienestarCruceSelectivo(matricula,origen){
 const key=String(matricula||'').trim(),origin=String(origen||'');
 const a=Session.getActiveUser().getEmail(),e=Session.getEffectiveUser().getEmail();
 if(!a||!e||a.toLowerCase()!==e.toLowerCase()||!key||key.length>100||!['ing','ret','mor','seg'].includes(origin))throw new Error('Acceso restringido o matrícula inválida.');
 if(origin==='ing')return bienestarCruceCompleto(key);
 const safe=fn=>{try{return {ok:true,...fn()}}catch(err){return {ok:false,error:String(err&&err.message||err)}}};
 const ret=safe(()=>cruceRetencion_(key));
 const mor=safe(()=>{const d=bienestarMorosos(),id=PropertiesService.getScriptProperties().getProperty('MOROSOS_ID'),sh=SpreadsheetApp.openById(id).getSheets().find(s=>segNorm_(s.getName())===segNorm_(d.month)),n=sh.getLastRow()-1;
 const count=n>0?sh.getRange(2,1,n,1).getDisplayValues().filter(r=>String(r[0]||'').trim()===key).length:0;
 if(count>1)return {month:d.month,year:d.year,ambiguous:true,rows:[]};
 return {month:d.month,year:d.year,rows:d.rows.filter(r=>String(r.id).trim()===key).map(r=>({q:r.q,previous:r.previous,result:r.result,status:r.status,inactive:r.inactive,academic:r.academic,reason:r.reason,debt:r.debt,detail:r.detail}))};
 });
 const seg=safe(()=>{const d=bienestarSeguimientoFicha(key);return {rows:d.rows.map(segPlusFix_),today:d.today,ambiguous:d.rows.length>1}});
 return {matricula:key,ret,mor,seg,contacts:segPlusContacts_(key),updated:new Date().toISOString()};
}
