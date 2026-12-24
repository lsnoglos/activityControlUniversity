// Pure business rules. Also executed by the Node tests.
const MONTH_NAMES = ['Enero','Febrero','Marzo','Abril','Mayo','Junio','Julio','Agosto','Septiembre','Octubre','Noviembre','Diciembre'];
const DAY_MS = 86400000;
const COUNT_ROLES = ['Estudiantes','Docentes','Administrativos','Servidores públicos','Familias','Directivos','Otros'];
const COUNT_KEYS = COUNT_ROLES.flatMap((_,i)=>['m'+i,'v'+i]);
const DEFAULT_CATALOGS = {
  area: ['Ingeniería e Informática','CCEEyJJ','Investigación','Posgrado y EC','Bienestar Estudiantil','Proyección Social','BE - Proy. Social','Biblioteca','Supervisión Metodológica','Dirección Académica','Comunicación Institucional','Recursos Humanos','Registro Académico','Ingeniería Agronómica','Diseño Gráfico y Arquitectura','Ingeniería Civil','Veterinaria','TIC','Gestión de Calidad','Administración','Marketing','Derecho','Desarrollo Curricular','Promotoría','Protocolo','TS CYTA'],
  conocimiento: ['Ingeniería y tecnología','Ciencias económicas y jurídicas','Ciencias sociales','Educación y humanidades','Ciencias agropecuarias y ambiente','Ciencias de la salud','Transversal / no aplica'],
  tipo: ['Curricular','Formación continua','Participación en programas institucionales','Tecnologías','Eventos institucionales de formación','Eventos nacionales','Creatividad, ciencias, investigación e innovación','Arte y cultura','Ambiente y naturaleza','Educación física y deportiva','Fortalecimiento institucional','Formación de maestros'],
  protagonista: ['Maestras y maestros','Estudiantes','Personal administrativo','Servidores públicos','Padres y madres de familia','Personal directivo','Población general'],
  eje: ['Educación para la Vida','Educación en Valores','Educación Creativa','Educación Artística y Cultural','Historia e Identidad Nacional','Ambiente y Naturaleza','Cambio Climático','Educación Física y Deportiva','Educación Especial Incluyente','Ciencias','Investigación e Innovación','Cobertura Amplia, con Calidad','Educación y Equidad','Formación Docente','Fortalecimiento Institucional','Infraestructura y Equipamiento']
};
function str_(v){return v == null ? '' : String(v).trim();}
function norm_(v){return str_(v).normalize('NFD').replace(/[\u0300-\u036f]/g,'').toLowerCase().replace(/\s+/g,' ');}
function check_(condition,message){if(!condition)throw new Error(message);}
function list_(v){return Array.isArray(v)?v.map(str_).filter(Boolean):str_(v).split('|').map(str_).filter(Boolean);}
function unique_(a){return [...new Set(a)];}
function email_(v){return str_(v).toLowerCase();}
function validEmail_(v){return /^[^\s@]+@[^\s@]+\.[^\s@]+$/.test(v);}
function required_(v,label,max=300){const s=str_(v);check_(s.length>0,label+' es obligatorio.');check_(s.length<=max,label+' supera el límite de '+max+' caracteres.');return s;}
function json_(v,fallback){try{return JSON.parse(v);}catch(_){return fallback;}}
function parseDate_(v){const m=/^(\d{4})-(\d{2})-(\d{2})$/.exec(str_(v));check_(m,'Fecha inválida.');const d=new Date(Date.UTC(+m[1],+m[2]-1,+m[3]));check_(d.toISOString().slice(0,10)===v,'Fecha inválida.');return d.getTime();}
function iso_(ms){return new Date(ms).toISOString().slice(0,10);}
function monday_(y,m){const t=Date.UTC(y,m-1,1), w=new Date(t).getUTCDay();return t-((w+6)%7)*DAY_MS;}
// Calendar follows the institutional 2027 PDFs, using Monday–Sunday operational weeks.
function calendar_(year){
  year=Number(year);check_(Number.isInteger(year)&&year>=2020&&year<=2100,'Año inválido.');
  if(year===2027){
    let start=Date.UTC(2027,0,4);
    return [4,4,4,5,4,4,5,4,5,4,4,5].map((n,i)=>{
      const weeks=Array.from({length:n},(_,j)=>{const a=start;start+=7*DAY_MS;return {week:j+1,start:iso_(a),end:iso_(start-DAY_MS)};});
      return {month:i+1,name:MONTH_NAMES[i],weeks};
    });
  }
  // Other years: each week belongs to the month containing its Thursday.
  const startOfMonth=(y,m)=>{const first=Date.UTC(y,m-1,1), a=monday_(y,m);return a+3*DAY_MS<first?a+7*DAY_MS:a;};
  return MONTH_NAMES.map((name,i)=>{const a=startOfMonth(year,i+1),b=startOfMonth(year,i+2),weeks=[];for(let t=a;t<b;t+=7*DAY_MS)weeks.push({week:weeks.length+1,start:iso_(t),end:iso_(t+6*DAY_MS)});return {month:i+1,name,weeks};});
}
function monthWeek_(year,month,week){const m=calendar_(year)[Number(month)-1],w=m&&m.weeks[Number(week)-1];check_(w,'Semana no válida para el mes.');return w;}
function plannedDate_(year,month,week,date){const w=monthWeek_(year,month,week);parseDate_(date);check_(date>=w.start&&date<=w.end,'La fecha debe pertenecer a la semana '+week+' ('+w.start+' – '+w.end+').');return date;}
function periodForDate_(year,date){parseDate_(date);for(const m of calendar_(year))for(const w of m.weeks)if(date>=w.start&&date<=w.end)return {month:m.month,week:w.week};throw new Error('La fecha no pertenece al calendario operativo '+year+'.');}
function quarters_(month){return Math.ceil(Number(month)/3);}
function isAllowedQuarter_(poa,month){return list_(poa.trimestres).includes(String(quarters_(month)));}
function activeUser_(u){return u&&['true','1','si','sí','activo'].includes(norm_(u.activo));}
function isAdmin_(u){return norm_(u.rol)==='admin';}
function canSee_(u,row){return isAdmin_(u)||norm_(u.coordinacion)===norm_(row.area)||list_(row.apoyos).some(a=>norm_(a)===norm_(u.coordinacion));}
function canOwn_(u,row){return isAdmin_(u)||norm_(u.coordinacion)===norm_(row.area);}
function hash_(s){let a=2166136261,b=5381;for(let i=0;i<s.length;i++){a=Math.imul(a^s.charCodeAt(i),16777619);b=Math.imul(b,33)^s.charCodeAt(i);}return (a>>>0).toString(36)+(b>>>0).toString(36);}
function poaId_(year,area,code,title){return 'P-'+year+'-'+hash_([norm_(area),norm_(code),norm_(title)].join('\x1f'));}
function copyDelimited_(input){
  input=String(input||'').replace(/^\uFEFF/,'');check_(input.length<=1000000,'Archivo de importación demasiado grande.');
  const delimiter=input.includes('\t')?'\t':',';
  const rows=[];let row=[],field='',quoted=false;
  for(let i=0;i<input.length;i++){const c=input[i];
    if(c==='"'&&quoted){if(input[i+1]==='"'){field+='"';i++;}else quoted=false;}
    else if(c==='"'&&!field.length)quoted=true;
    else if(c===delimiter&&!quoted){row.push(field);field='';}
    else if((c==='\n'||c==='\r')&&!quoted){if(c==='\r'&&input[i+1]==='\n')i++;row.push(field);rows.push(row);row=[];field='';}
    else field+=c;
  }
  check_(!quoted,'Hay un campo entre comillas sin cerrar.');row.push(field);if(row.some(v=>v!==''))rows.push(row);return rows;
}
function indicatorParts_(v){const s=str_(v).replace(/\s+/g,' ');const m=/^((?:[A-Z]{2}-E\s*\d+\s*-\s*I\s*\d+)|(?:[A-Z]{2,}\s*\d+\s*:\s*I\s*\d+)|(?:\d+\s*[·.]?)|(?:Interno))\s*(.*)$/i.exec(s);return m?{codigo:m[1].replace(/\s*[-:]\s*/g,x=>x.includes(':')?':':'-').replace(/I\s+/gi,'I').trim(),indicador:m[2].trim()}:null;}
function parsePoa_(text,year,area){
  const rows=copyDelimited_(text), result=[], errors=[];let objective='',strategy='',previous=null;const seen=new Set();
  rows.forEach((row,i)=>{
    const c=Array.from({length:10},(_,j)=>str_(row[j]));
    if(!c.some(Boolean))return;
    if(/^objetivo estrat/i.test(c[0])){objective=c[0]+' | '+c[3];previous=null;return;}
    if(/^estrategia\s/i.test(c[0])){strategy=c[0]+' | '+c[3];previous=null;return;}
    if(!c[3]||/^(actividad|actividad propuesta)$/i.test(c[3]))return;
    const marks=c.slice(4,8).map((s,j)=>/^(x|✓|1|si|sí)$/i.test(s)?String(j+1):'').filter(Boolean);
    if(!marks.length){if(indicatorParts_(c[0])||(!c[0]&&previous))errors.push('Fila '+(i+1)+': sin trimestre de ejecución.');return;}
    if(c[0]){const p=indicatorParts_(c[0]);if(!p||!p.indicador){errors.push('Fila '+(i+1)+': código o indicador no reconocido.');previous=null;return;}
      previous={codigo:p.codigo==='Interno'?'INT-'+hash_(norm_(p.indicador)):p.codigo,indicador:p.indicador,lineaBase:c[1],meta:c[2],responsableInstitucional:c[9]};}
    if(!previous){errors.push('Fila '+(i+1)+': indicador faltante.');return;}
    const item={...previous,id:poaId_(year,area,previous.codigo,c[3]),anio:String(year),area,objetivo:objective,estrategia:strategy,actividad:c[3],trimestres:marks.join('|'),verificacion:c[8],responsableInstitucional:c[9]||previous.responsableInstitucional,activo:'true'};
    if(seen.has(item.id)){errors.push('Fila '+(i+1)+': actividad duplicada.');return;}seen.add(item.id);result.push(item);
  });
  check_(result.length>0,'No se encontraron actividades. Copie columnas A:J del Excel institucional con las X trimestrales.');
  return {items:result,errors};
}
function validateCounts_(counts){const obj={};COUNT_KEYS.forEach(k=>{const raw=counts&&counts[k];const n=Number(raw===''||raw==null?0:raw);check_(Number.isInteger(n)&&n>=0&&n<=100000,'Cantidad de participantes inválida.');obj[k]=n;});obj.mujeres=COUNT_KEYS.filter(k=>k[0]==='m').reduce((a,k)=>a+obj[k],0);obj.varones=COUNT_KEYS.filter(k=>k[0]==='v').reduce((a,k)=>a+obj[k],0);obj.total=obj.mujeres+obj.varones;return obj;}
function validateOptions_(values,options,label,mandatory){const out=unique_(list_(values));check_(!mandatory||out.length,label+' es obligatorio.');check_(out.every(v=>options.includes(v)),label+' contiene una opción no autorizada.');return out;}
function canScheduleMonthly_(plan,month,week,year){return plan&&String(plan.anio)===String(year)&&Number(plan.mes)===Number(month)&&list_(plan.semanas).includes(String(week))&&plan.estado!=='Cancelada';}
function duplicateOccurrence_(rows,planId,week,date,id){return rows.some(r=>r.id!==id&&r.estado!=='Cancelada'&&r.mensualId===planId&&String(r.semana)===String(week)&&r.fecha===date);}
function safeDriveName_(s){return str_(s).replace(/[\\/:*?"<>|\x00-\x1f]/g,'-').slice(0,100)||'Sin nombre';}
function safeCell_(v){return typeof v==='string'&&/^[=+\-@]/.test(v)?"'"+v:v;}
