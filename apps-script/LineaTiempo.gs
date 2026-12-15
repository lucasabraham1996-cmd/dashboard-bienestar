// LineaTiempo.gs — agregar al proyecto Apps Script actual.
function bienestarLineaTiempoDiaria(){
  const ss=bienestarAcceso_(),d=bienestarDatos_(ss),sh=ss.getSheetByName('Base analítica'),zone=ss.getSpreadsheetTimeZone(),norm=bienestarNormal_;
  const n=sh.getLastRow()-1;if(n<1)return {rows:[],missing:0};
  const raw=sh.getRange(2,1,n,9).getValues(),dates=new Map();
  raw.forEach(r=>{if(r[0])dates.set(String(r[0]).trim(),r[8])});
  const sem=new Map(d.values.filter(r=>r[0]).map(r=>[String(r[0]).trim(),/^\d+$/.test(String(r[18]).trim())?Number(r[18]):0]));
  const groups=new Map();let missing=0;
  for(const [id,r] of d.analytics){
    if(String(r[11])!=='0')continue;
    let state=String(r[17])==='1'?0:String(r[16])==='1'?1:-1;
    if(state<0)continue;
    let value=dates.get(id),date='';
    if(value instanceof Date&&!isNaN(value.getTime()))date=Utilities.formatDate(value,zone,'yyyy-MM-dd');
    else if(typeof value==='number'&&Number.isFinite(value))date=Utilities.formatDate(new Date(Math.round((value-25569)*86400000)),'GMT','yyyy-MM-dd');
    else if(/^\d{4}-\d{2}-\d{2}$/.test(String(value)))date=String(value);
    if(!date||date.slice(0,7)!==String(r[1])){missing++;continue}
    let c=CAREERS.findIndex(x=>norm(x)===norm(r[2]));if(c<0)c=norm(r[2]).includes('analista de sistemas')?1:norm(r[2]).includes('ciencia de datos')?7:10;
    let m=MODES.findIndex(x=>norm(x)===norm(r[3]));if(m<0)m=3;
    let reason=REASONS.findIndex(x=>norm(x)===norm(r[4]));if(reason<0)reason=7;
    let type=norm(r[12])==='no inicio'?0:1;
    const key=JSON.stringify([date,c,m,sem.get(id)||0,state,reason,type]);
    groups.set(key,(groups.get(key)||0)+1);
  }
  return {rows:Array.from(groups,([key,count])=>JSON.parse(key).concat(count)),missing};
}
