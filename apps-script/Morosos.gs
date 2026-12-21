// Morosos.gs. Configurar MOROSOS_ID como propiedad del proyecto.
// Lectura exclusivamente bajo la identidad del usuario autorizado.
function morNorm_(v){return String(v==null?'':v).trim().toLowerCase().normalize('NFD').replace(/[\u0300-\u036f]/g,'')}
function morDivision_(v){
  const s=String(v||'').trim().toUpperCase(),m=s.match(/^(?:[A-Z]+-)(TSASC|TSIA|ASC|HYS|HS|RH|AE|MKT|DW|GI|IA|LOG|CO)(?=\/|\.|-|\s|$)/),map={RH:0,ASC:1,TSASC:1,HS:2,HYS:2,AE:3,MKT:4,DW:5,GI:6,IA:7,TSIA:7,LOG:8,CO:9};
  const mode=s.match(/\.-([PSD])(?=\s|$)/),sem=s.match(/\.-[PSD]\s*-\s*(\d+)\s*\//);
  return {career:m?map[m[1]]:10,mode:mode?({P:0,S:1,D:2})[mode[1]]:3,sem:sem?Number(sem[1]):null}
}
function morNumber_(v){if(v===''||v==null)return null;let n=typeof v==='number'?v:Number(String(v).replace(/\$/g,'').replace(/\s/g,'').replace(/\./g,'').replace(',','.'));return Number.isFinite(n)&&n>=0?n:null}
function morMaterias_(v){let n=morNorm_(v);return n==='si'?'si':n==='no'?'no':'sin_dato'}
function morRecord_(raw,disp,contactCol){
  let division=String(disp[15]||''),d=morDivision_(division),result=String(disp[21]||'').trim(),r=morNorm_(result),q=morNumber_(raw[4]),status=r==='regularizado (no figura)'?'regularizado':r==='regularizacion parcial'?'parcial':r==='sin cambios'?'sin_cambios':'revisar';
  // No inferir pagos por ausencia de una celda. El resultado de comparación es la fuente.
  let inactive=morNorm_(disp[12])==='inactivo',debt=morNumber_(raw[18]),previous=morNumber_(raw[22]),reduced=morNumber_(raw[23]);
  return {contactStatus:contactCol>=0?String(disp[contactCol]||'').trim():null,contactado:contactCol>=0?morNorm_(disp[contactCol])==='contactado':null,id:String(disp[0]).trim(),name:[disp[1],disp[2]].filter(Boolean).join(', '),division,c:d.career,m:d.mode,sem:d.sem,q,previous,reduced,status,result,inactive,academic:String(disp[12]||''),reason:String(disp[13]||''),debt:status==='regularizado'?null:debt,detail:String(disp[14]||''),installments:String(disp[16]||''),materias:status==='regularizado'?'no_figura':morMaterias_(disp[20])};
}
function bienestarMorosos(){
  const a=Session.getActiveUser().getEmail(),e=Session.getEffectiveUser().getEmail();
  if(!a||!e||a.toLowerCase()!==e.toLowerCase())throw new Error('Acceso restringido: ejecutar como usuario que accede con permisos sobre la planilla.');
  const id=PropertiesService.getScriptProperties().getProperty('MOROSOS_ID');
  if(!id)throw new Error('Falta configurar MOROSOS_ID en las propiedades del proyecto.');
  const ss=SpreadsheetApp.openById(id),now=new Date(),month=Number(Utilities.formatDate(now,'America/Argentina/Cordoba','M')),year=Utilities.formatDate(now,'America/Argentina/Cordoba','yyyy'),names=['Enero','Febrero','Marzo','Abril','Mayo','Junio','Julio','Agosto','Septiembre','Octubre','Noviembre','Diciembre'],name=names[month-1];
  const sh=ss.getSheets().find(s=>morNorm_(s.getName())===morNorm_(name));
  if(!sh)throw new Error('No existe la hoja del mes actual: '+name+'. No se usarán datos de otro mes.');
  if(sh.getLastColumn()<24)throw new Error('La hoja '+name+' no tiene las 24 columnas esperadas.');
  const width=sh.getLastColumn(),h=sh.getRange(1,1,1,width).getDisplayValues()[0].map(morNorm_),contactCol=h.indexOf('contacto');
  const expected={0:'matr',1:'apellido',2:'nombres',4:'cuotas adeudadas',12:'estado',13:'motivo',14:'detalle',15:'division',16:'cuotas',18:'deuda sin punitorios',20:'regularizo materias',21:'resultado comparacion',22:'cuotas anteriores',23:'cuotas reducidas'};
  for(const k in expected)if(h[k]!==expected[k])throw new Error('Cambió la estructura de '+name+' en la columna '+(Number(k)+1)+'.');
  const n=sh.getLastRow()-1;if(n<1)return {month:name,year,rows:[],duplicates:0,updated:now.toISOString()};
  const range=sh.getRange(2,1,n,width),raw=range.getValues(),disp=range.getDisplayValues(),seen=new Set(),rows=[];let duplicates=0;
  for(let i=0;i<disp.length;i++){let key=String(disp[i][0]||'').trim();if(!key)continue;if(seen.has(key)){duplicates++;continue}seen.add(key);rows.push(morRecord_(raw[i],disp[i],contactCol))}
  return {month:name,year,rows,duplicates,updated:now.toISOString()};
}
