/**
 * Agregar al Código.gs existente. No sustituir doGet ni getDashboard.
 * Implementar como usuario que accede, con acceso institucional restringido.
 */
function bienestarAcceso_() {
  const active = Session.getActiveUser().getEmail();
  const effective = Session.getEffectiveUser().getEmail();
  if (!active || !effective || active.toLowerCase() !== effective.toLowerCase())
    throw new Error('Acceso a fichas restringido: la aplicación debe ejecutarse como el usuario que accede y este debe tener permiso en la planilla.');
  return SpreadsheetApp.openById(ID);
}
function bienestarNormal_(v) {
  return String(v == null ? '' : v).trim().toLowerCase().normalize('NFD').replace(/[\u0300-\u036f]/g,'');
}
function bienestarDatos_(ss) {
  const g=ss.getSheetByName('Gestiones'), a=ss.getSheetByName('Base analítica');
  if(!g||!a) throw new Error('No se encuentran las hojas Gestiones y Base analítica.');
  const values=g.getDataRange().getDisplayValues(), headers=values.shift()||[];
  const rows=a.getLastRow()>1?a.getRange(2,1,a.getLastRow()-1,19).getDisplayValues():[];
  const analytics=new Map();
  rows.forEach(r=>{if(r[0]) analytics.set(String(r[0]).trim(),r);});
  return {values,headers,analytics};
}
function bienestarListarAlumnos(f) {return bienestarListarAlumnos_(f,false);}
function bienestarListarAlumnos_(f,all) {
  const ss=bienestarAcceso_(), d=bienestarDatos_(ss), norm=bienestarNormal_;
  f=f||{};const term=norm(f.query).slice(0,100), search=f.scope==='search';
  if(search&&term.length<2) return {total:0,rows:[],message:'Ingresá al menos dos caracteres.'};
  const matches=[], career=v=>{let n=norm(v),i=CAREERS.findIndex(x=>norm(x)===n);if(i>=0)return i;if(n.includes('analista de sistemas'))return 1;if(n.includes('ciencia de datos'))return 7;return 10;};
  const mode=v=>{let i=MODES.findIndex(x=>norm(x)===norm(v));return i<0?3:i;};
  const reason=v=>{let i=REASONS.findIndex(x=>norm(x)===norm(v));return i<0?7:i;};
  const filter=(k,v)=>f[k]==null||String(f[k])==='all'||String(f[k])===String(v);
  for(const r of d.values) {
    const id=String(r[0]||'').trim();if(!id||(!r[1]&&!r[2]))continue;
    if(term&&!norm(r[1]).includes(term)&&!norm(r[2]).includes(term))continue;
    const a=d.analytics.get(id), month=a?String(a[1]||''):'', state=String(a?a[5]:r[6]), excluded=a?String(a[11])!=='0':norm(r[17])==='x';
    const ci=career(a?a[2]:r[3]),mi=mode(a?a[3]:r[4]),ri=reason(a?a[4]:r[21]||r[5]),sem=/^\d+$/.test(String(r[18]).trim())?Number(r[18]):0;
    if(!search){
      if(!a||excluded||!/^20\d{2}-(0[1-9]|1[0-2])$/.test(month)||month<String(f.from||'')||month>String(f.to||'9999-99'))continue;
      if(!filter('career',ci)||!filter('mode',mi)||!filter('sem',sem)||!filter('reason',ri))continue;
      if(f.state==='loss'&&norm(state)!=='baja definitiva')continue;
      if(f.state==='retained'&&norm(state)!=='retenido')continue;
      if(f.state==='pending'&&['baja definitiva','retenido'].includes(norm(state)))continue;
    }
    matches.push({id,matricula:r[1],nombre:r[2],carrera:r[3],modalidad:r[4],estado:r[6],semestre:r[18],fecha:r[12],excluido:excluded});
  }
  matches.sort((a,b)=>a.nombre.localeCompare(b.nombre,'es')||a.matricula.localeCompare(b.matricula));
  const offset=Math.min(matches.length,Math.max(0,Math.floor(Number(f.offset)||0))), limit=30;
  return {total:matches.length,offset,limit,rows:all?matches:matches.slice(offset,offset+limit)};
}
function bienestarFichaAlumno(matricula,id) {
  const ss=bienestarAcceso_(),g=ss.getSheetByName('Gestiones');if(!g)throw new Error('No se encuentra Gestiones.');const headers=g.getRange(1,1,1,g.getLastColumn()).getDisplayValues()[0],n=g.getLastRow()-1;
  const key=String(matricula||'').trim(), target=String(id||'').trim();
  if(!key&&!target) throw new Error('Seleccioná una gestión.');
  const rows=[];if(n>0){const ids=g.getRange(2,1,n,2).getDisplayValues();ids.forEach((r,i)=>{if(key?String(r[1]).trim()===key:String(r[0]).trim()===target)rows.push(g.getRange(i+2,1,1,headers.length).getDisplayValues()[0])})}
  return {headers,rows};
}
function bienestarComparativoDiario() {
  const ss=bienestarAcceso_(),sh=ss.getSheetByName('Comparativo bajas 2025-2026');
  if(!sh) throw new Error('No existe el comparativo.');
  return sh.getLastRow()>=17?sh.getRange(17,1,sh.getLastRow()-16,7).getDisplayValues():[];
}

// Retenidos: cruce en bloque, no una consulta por alumno; sin datos de contacto ni observaciones.
function bienestarPostRetencion(f){
 const d=bienestarListarAlumnos_({...f,scope:'filtered',state:'retained',offset:0},true),ids=new Set(d.rows.map(r=>String(r.matricula||'').trim()));
 if(d.rows.length>5000)throw new Error('Acotá el período para consultar hasta 5.000 gestiones.');
 let seg={ok:false,error:'Sin consulta'},mor={ok:false,error:'Sin consulta'},map=new Map(),mm=new Map();
 try{const x=bienestarSeguimiento();seg={ok:true,today:x.today};mor=x.mor;for(const r of x.rows){if(!ids.has(r.id))continue;map.set(r.id,r.duplicada?{state:'duplicada'}:{state:'ok',active:r.active,academic:r.academic,days:r.days,dates:r.dates,attendanceNA:r.attendanceNA,alerts:r.alerts,mora:r.mora})}}
 catch(e){seg={ok:false,error:String(e.message||e)};}
 // Si el alumno no figura en Seguimiento, todavía puede figurar en Morosos.
 try{if([...ids].some(k=>map.get(k)?.state!=='ok')){const x=bienestarMorosos();mor={ok:true,month:x.month,year:x.year};for(const r of x.rows)if(ids.has(r.id))mm.set(r.id,{state:r.status,q:r.q,materias:r.materias||'sin_dato'});const sh=SpreadsheetApp.openById(PropertiesService.getScriptProperties().getProperty('MOROSOS_ID')).getSheets().find(s=>bienestarNormal_(s.getName())===bienestarNormal_(x.month)),seen=new Set();if(sh&&sh.getLastRow()>1)sh.getRange(2,1,sh.getLastRow()-1,1).getDisplayValues().forEach(r=>{let k=String(r[0]||'').trim();if(ids.has(k)&&seen.has(k))mm.set(k,{state:'duplicada'});seen.add(k)})}}catch(e){mor={ok:false,error:String(e.message||e)}}
 return {total:d.total,seg,mor,rows:d.rows.map(r=>{const key=String(r.matricula||'').trim(),s=map.get(key)||{state:seg.ok?'no_figura':'no_disponible'};return {...r,post:s,mora:s.state==='ok'?s.mora:mm.get(key)||{state:mor.ok?'no_figura':'no_disponible'}}})};
}
