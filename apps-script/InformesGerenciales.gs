// InformesGerenciales.gs — consulta de agregados, sin modificar las planillas.
// Requiere Fichas.gs, Ingresantes.gs y Morosos.gs ya configurados.
function infFecha_(v,zone){
  if(v instanceof Date&&!isNaN(v.getTime()))return Utilities.formatDate(v,zone,'yyyy-MM-dd');
  if(typeof v==='number'&&Number.isFinite(v)&&v>0)return Utilities.formatDate(new Date(Math.round((v-25569)*86400000)),'GMT','yyyy-MM-dd');
  if(/^\d{4}-\d{2}-\d{2}$/.test(String(v)))return String(v);
  return '';
}
function infShift_(s,days){const d=new Date(s+'T12:00:00Z');d.setUTCDate(d.getUTCDate()+days);return d.toISOString().slice(0,10)}
function infPeriodo_(start,today){
  if(!/^\d{4}-\d{2}-\d{2}$/.test(String(start))||isNaN(new Date(start+'T12:00:00Z').getTime())||infShift_(start,0)!==start||start>today)throw new Error('Elegí una fecha válida, no futura.');
  const day=new Date(start+'T12:00:00Z').getUTCDay(),from=infShift_(start,-((day+6)%7)),to=[infShift_(from,6),today].sort()[0];
  return {from,to,prevFrom:infShift_(from,-7),prevTo:infShift_(to,-7),today};
}
function infCount_(rows,fn){return rows.filter(fn).length}
function infUnique_(rows,fn){return new Set(rows.filter(fn).map(r=>r.id).filter(Boolean)).size}
function infBetween_(d,a,b){return !!d&&d>=a&&d<=b}
function infRetencion_(p){
  const ss=bienestarAcceso_(),sh=ss.getSheetByName('Base analítica'),d=bienestarDatos_(ss),norm=bienestarNormal_;
  if(!sh||sh.getLastColumn()<19)throw new Error('Base analítica no disponible.');
  const n=sh.getLastRow()-1,raw=n>0?sh.getRange(2,1,n,19).getValues():[],zone=ss.getSpreadsheetTimeZone(),mats=new Map(d.values.filter(r=>r[0]).map(r=>[String(r[0]).trim(),String(r[1]||'').trim()]));
  const rows=raw.filter(r=>r[0]&&String(r[11])==='0').map(r=>({id:String(r[0]).trim(),mat:mats.get(String(r[0]).trim())||'',career:String(r[2]||'Sin carrera'),reason:String(r[4]||'Sin motivo'),creation:infFecha_(r[8],zone),resolution:infFecha_(r[9],zone),retained:String(r[16])==='1',loss:String(r[17])==='1',type:norm(r[12])==='no inicio'?'no inicio':'no continúa'}));
  const period=(a,b)=>{
    const created=rows.filter(r=>infBetween_(r.creation,a,b)),closed=rows.filter(r=>(r.retained||r.loss)&&infBetween_(r.resolution,a,b)),ret=infCount_(closed,r=>r.retained),loss=infCount_(closed,r=>r.loss);
    const reasons=[...new Set(closed.filter(r=>r.loss).map(r=>r.reason))].map(x=>[x,infCount_(closed,r=>r.loss&&r.reason===x)]).sort((x,y)=>y[1]-x[1]);
    const careers=[...new Set([...created,...closed].map(r=>r.career))].map(x=>[x,infCount_(created,r=>r.career===x),infCount_(closed,r=>r.career===x&&r.retained),infCount_(closed,r=>r.career===x&&r.loss)]);
    return {created:created.length,retained:ret,loss,closed:closed.length,rate:ret+loss?ret/(ret+loss):null,noStart:infCount_(closed,r=>r.loss&&r.type==='no inicio'),noContinue:infCount_(closed,r=>r.loss&&r.type==='no continúa'),reasons,careers};
  };
  let pending=rows.filter(r=>!r.retained&&!r.loss);
  return {current:period(p.from,p.to),previous:period(p.prevFrom,p.prevTo),snapshot:{pending:pending.length,missingCreation:infCount_(rows,r=>!r.creation),missingResolution:infCount_(rows,r=>(r.retained||r.loss)&&!r.resolution)},pendingMats:[...new Set(pending.map(r=>r.mat).filter(Boolean))]};
}
function infIngresantes_(p){
  const d=bienestarIngresantes2027(),groups=new Map();let duplicate=0;
  d.rows.forEach(r=>{const id=String(r.id||'').trim();if(!id)return;if(groups.has(id)){duplicate++;return}groups.set(id,r)});
  const rows=[...groups.values()],events=[];
  rows.forEach(r=>{if(r.duplicada)return;let m,re=/^\[BIENESTAR:([a-z_]+)\]\s+(\d{2})\/(\d{2})\/(\d{4})\s+\d{2}:\d{2}:\d{2}\s+\|/gm;
    while((m=re.exec(String(r.obs||'')))!==null){if(['nuevo','contactado','respuesta','problema','recontacto','no_inicia','confirmado'].includes(m[1]))events.push({id:r.id,stage:m[1],date:m[4]+'-'+m[3]+'-'+m[2]})}
  });
  const period=(a,b)=>{
    let reg=rows.filter(r=>infBetween_(r.fecha,a,b)),ev=events.filter(r=>infBetween_(r.date,a,b));
    return {enrolled:reg.length,moved:infUnique_(ev,()=>true),contacted:infUnique_(ev,r=>r.stage==='contactado'),confirmed:infUnique_(ev,r=>r.stage==='confirmado'),careers:[...new Set(reg.map(r=>r.carrera||'Sin carrera'))].map(c=>[c,infCount_(reg,r=>(r.carrera||'Sin carrera')===c)])};
  };
  let stages={};['nuevo','contactado','respuesta','problema','recontacto','no_inicia','confirmado'].forEach(s=>stages[s]=infCount_(rows,r=>r.estado===s&&!r.duplicada));
  return {current:period(p.from,p.to),previous:period(p.prevFrom,p.prevTo),snapshot:{total:rows.length,stages,duplicates:duplicate,ambiguous:infCount_(rows,r=>r.duplicada),missingDate:infCount_(rows,r=>!r.fecha)}};
}
function infMorosos_(){
  const d=bienestarMorosos(),rows=d.rows,pending=rows.filter(r=>r.status!=='regularizado'&&r.q!=null&&r.q>0),levels=[...new Set([1,2,3,4,5,...pending.map(r=>r.q)])].sort((a,b)=>a-b);
  return {month:d.month,year:d.year,total:rows.length,pending:pending.length,regularized:infCount_(rows,r=>r.status==='regularizado'),partial:infCount_(rows,r=>r.status==='parcial'),unchanged:infCount_(rows,r=>r.status==='sin_cambios'),inactive:infCount_(rows,r=>r.inactive),review:infCount_(rows,r=>r.status==='revisar'),duplicates:d.duplicates||0,quotas:levels.map(q=>[q,infCount_(pending,r=>r.q===q)]),careers:[...new Set(rows.map(r=>r.c))].sort((a,b)=>a-b).map(c=>[c,infCount_(rows,r=>r.c===c),infCount_(pending,r=>r.c===c),infCount_(rows,r=>r.c===c&&r.status==='regularizado')]),pendingMats:pending.map(r=>String(r.id).trim())};
}
function bienestarInformeSemanal(start){
  const a=Session.getActiveUser().getEmail(),e=Session.getEffectiveUser().getEmail();
  if(!a||!e||a.toLowerCase()!==e.toLowerCase())throw new Error('Acceso restringido a usuarios autorizados.');
  const now=new Date(),p=infPeriodo_(String(start),Utilities.formatDate(now,'America/Argentina/Cordoba','yyyy-MM-dd')),safe=fn=>{try{return {ok:true,...fn()}}catch(err){return {ok:false,error:String(err&&err.message||err)}}};
  let ret=safe(()=>infRetencion_(p)),ing=safe(()=>infIngresantes_(p)),mor=safe(infMorosos_),cross=null;
  if(ret.ok&&mor.ok){let ids=new Set(mor.pendingMats);cross=ret.pendingMats.filter(id=>ids.has(id)).length}
  delete ret.pendingMats;delete mor.pendingMats;
  return {period:p,ret,ing,mor,cross,updated:now.toISOString()};
}
