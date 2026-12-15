// Agregar como archivo Reportes.gs. Usa las funciones existentes de Fichas.gs.
function bienestarNoInicios() {
  const ss=bienestarAcceso_(),d=bienestarDatos_(ss),norm=bienestarNormal_;
  const sem=new Map(d.values.filter(r=>r[0]).map(r=>[String(r[0]).trim(),/^\d+$/.test(String(r[18]).trim())?Number(r[18]):0]));
  const groups=new Map();
  for (const [id,r] of d.analytics) {
    if(String(r[11])!=='0'||String(r[17])!=='1'||!/^20\d{2}-(0[1-9]|1[0-2])$/.test(String(r[1]))) continue;
    let c=CAREERS.findIndex(x=>norm(x)===norm(r[2]));if(c<0)c=norm(r[2]).includes('analista de sistemas')?1:norm(r[2]).includes('ciencia de datos')?7:10;
    let m=MODES.findIndex(x=>norm(x)===norm(r[3]));if(m<0)m=3;
    let reason=REASONS.findIndex(x=>norm(x)===norm(r[4]));if(reason<0)reason=7;
    let cls=norm(r[12]),type=cls==='no inicio'?0:cls==='no continua'?1:2;
    const values=[r[1],c,m,sem.get(id)||0,reason,type],key=JSON.stringify(values);
    groups.set(key,(groups.get(key)||0)+1);
  }
  return Array.from(groups,([key,count])=>JSON.parse(key).concat(count));
}
