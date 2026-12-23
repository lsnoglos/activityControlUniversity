// Apps Script adapter. Existing legacy sheets are never rewritten.
const DB = {
  users:['Control_Usuarios',['correo','nombre','coordinacion','rol','activo']],
  lists:['Control_Listas',['tipo','valor']],
  poa:['Control_POA',['id','anio','area','codigo','indicador','lineaBase','meta','objetivo','estrategia','codigoEN','codigoENAplicado','actividad','trimestres','verificacion','responsableInstitucional','activo']],
  monthly:['Control_Mensual',['id','solicitud','anio','mes','semanas','poaId','codigo','indicador','meta','codigoEN','codigoENAplicado','actividadPOA','titulo','area','responsable','apoyos','conocimiento','fechaTentativa','orden','observaciones','creadoPor','creado','estado']],
  agenda:['Control_Agenda',['id','solicitud','anio','mes','semana','mensualId','poaId','codigo','indicador','meta','codigoEN','codigoENAplicado','actividadPOA','titulo','area','responsable','apoyos','conocimiento','origen','motivoAdicional','fecha','descripcion','tipo','protagonistas','eje','observaciones','creadoPor','creado','estado']],
  execution:['Control_Registros',['id','agendaId','anio','mes','semana','fecha','titulo','origen','codigo','indicador','area','responsable','apoyos','conocimiento','tipo','protagonistas','eje','horaInicio','horaFin','lugar','objetivo','resultados',...Array.from({length:7},(_,i)=>['m'+i,'v'+i]).flat(),'mujeres','varones','total','registradoPor','actualizado','estado','carpetaUrl','documentoUrl','pdfUrl']],
  evidence:['Control_Evidencias',['id','solicitud','agendaId','tipo','nombre','mime','fileId','url','subidoPor','fecha']],
  audit:['Control_Historial',['fecha','correo','accion','id','detalle']]
};
function doGet(){return HtmlService.createTemplateFromFile('Index').evaluate().setTitle('Control de Actividades | UCC').addMetaTag('viewport','width=device-width, initial-scale=1');}
function include_(name){return HtmlService.createHtmlOutputFromFile(name).getContent();}
function props_(){return PropertiesService.getScriptProperties();}
function spreadsheet_(){const id=props_().getProperty('CONTROL_SPREADSHEET_ID');check_(id,'El administrador debe inicializar la hoja de control.');return SpreadsheetApp.openById(id);}
function sheet_(key){const s=spreadsheet_().getSheetByName(DB[key][0]);check_(s,'Falta '+DB[key][0]+'. Ejecute setupControl_ desde el editor.');return s;}
function read_(key){const s=sheet_(key), headers=DB[key][1];check_(s.getRange(1,1,1,headers.length).getDisplayValues()[0].every((v,i)=>v===headers[i]),'Las cabeceras de '+DB[key][0]+' no coinciden.');if(s.getLastRow()<2)return[];return s.getRange(2,1,s.getLastRow()-1,headers.length).getDisplayValues().map((r,i)=>({...Object.fromEntries(headers.map((h,j)=>[h,r[j]])),_row:i+2})).filter(r=>str_(r[headers[0]]));}
function write_(key,obj,row){const s=sheet_(key),h=DB[key][1];const at=row||s.getLastRow()+1;const range=s.getRange(at,1,1,h.length);range.setNumberFormats([h.map(k=>COUNT_KEYS.includes(k)||['mujeres','varones','total','anio','mes','semana'].includes(k)?'0':'@')]);range.setValues([h.map(k=>safeCell_(obj[k]==null?'':obj[k]))]);}
function cleanRow_(r){const {_row,...obj}=r;return obj;}
function lock_(fn){const lock=LockService.getScriptLock();lock.waitLock(30000);try{const result=fn();SpreadsheetApp.flush();return result;}finally{lock.releaseLock();}}
function now_(){return Utilities.formatDate(new Date(),'America/Managua',"yyyy-MM-dd'T'HH:mm:ss");}
function id_(prefix){return prefix+'-'+Utilities.getUuid();}
function audit_(u,action,id,detail=''){write_('audit',{fecha:now_(),correo:u.correo,accion:action,id,detalle:detail});}
// Run ONLY from the bound Apps Script editor; functions ending in _ are not RPC endpoints.
// Set CONTROL_ADMIN_EMAIL in Script Properties first. Optional CONTROL_EVIDENCE_ROOT_ID.
function setupControl_(){
  const ss=SpreadsheetApp.getActiveSpreadsheet();check_(ss,'Abra Apps Script desde la hoja de cálculo institucional.');
  const admin=email_(props_().getProperty('CONTROL_ADMIN_EMAIL'));check_(validEmail_(admin),'Configure CONTROL_ADMIN_EMAIL en Propiedades del script.');
  props_().setProperty('CONTROL_SPREADSHEET_ID',ss.getId());
  Object.values(DB).forEach(([name,headers])=>{
    let sh=ss.getSheetByName(name);if(!sh)sh=ss.insertSheet(name);
    if(sh.getMaxColumns()<headers.length)sh.insertColumnsAfter(sh.getMaxColumns(),headers.length-sh.getMaxColumns());
    if(sh.getLastRow()===0){sh.getRange(1,1,1,headers.length).setValues([headers]).setFontWeight('bold').setBackground('#194e59').setFontColor('#ffffff');sh.setFrozenRows(1);sh.setColumnWidths(1,headers.length,150);}
    else check_(sh.getRange(1,1,1,headers.length).getDisplayValues()[0].every((v,i)=>v===headers[i]),'No se sobrescribirá '+name+': las cabeceras difieren.');
  });
  if(!read_('users').some(u=>email_(u.correo)===admin))write_('users',{correo:admin,nombre:'Administrador institucional',coordinacion:'Gestión de Calidad',rol:'admin',activo:'true'});
  if(!read_('lists').length){const data=Object.entries(DEFAULT_CATALOGS).flatMap(([tipo,values])=>values.map(v=>[tipo,v]));sheet_('lists').getRange(2,1,data.length,2).setValues(data);}
  // Copy legacy active coordinators only, never grant admin to them automatically.
  const legacy=ss.getSheetByName('Coordinadores');
  if(legacy&&legacy.getLastRow()>1){const data=legacy.getDataRange().getDisplayValues();const heads=data.shift(), known=new Set(read_('users').map(u=>email_(u.correo)));data.forEach(row=>{const get=k=>row[heads.indexOf(k)]||'';const correo=email_(get('correo'));if(validEmail_(correo)&&!known.has(correo)&&activeUser_({activo:get('activo')})){write_('users',{correo,nombre:get('nombre'),coordinacion:get('coordinacion'),rol:'coordinador',activo:'true'});known.add(correo);}});}
}
function context_(){const correo=email_(Session.getActiveUser().getEmail());check_(validEmail_(correo),'No se pudo identificar tu cuenta institucional. Accede con tu cuenta de Workspace.');
  const users=read_('users').filter(activeUser_).map(cleanRow_);const user=users.find(u=>email_(u.correo)===correo);check_(user,'Tu cuenta no está autorizada. Solicita acceso a Gestión de Calidad.');user.correo=correo;return {user,users};}
function catalogs_(users){const result={};Object.keys(DEFAULT_CATALOGS).forEach(k=>result[k]=[]);read_('lists').forEach(r=>{if(result[r.tipo]&&r.valor)result[r.tipo].push(r.valor);});result.area=unique_(result.area.concat(users.map(u=>u.coordinacion).filter(Boolean)));Object.keys(result).forEach(k=>result[k]=unique_(result[k]));return result;}
function getControlState(year){
  const {user,users}=context_();year=Number(year);const calendar=calendar_(year), catalogs=catalogs_(users);
  const poa=read_('poa').filter(r=>Number(r.anio)===year&&activeUser_(r)).map(cleanRow_);
  const monthly=read_('monthly').filter(r=>Number(r.anio)===year&&canSee_(user,r)).map(cleanRow_);
  const agenda=read_('agenda').filter(r=>Number(r.anio)===year&&canSee_(user,r)).map(cleanRow_);
  const ids=new Set(agenda.map(r=>r.id));
  const execution=read_('execution').filter(r=>ids.has(r.agendaId)).map(cleanRow_);
  const evidence=read_('evidence').filter(r=>ids.has(r.agendaId)).map(cleanRow_);
  // Visible users serve only as responsibility choices, not as authorization tokens.
  return {user,users:users.map(({correo,nombre,coordinacion})=>({correo,nombre,coordinacion})),catalogs,calendar,poa,monthly,agenda,execution,evidence,driveConfigured:!!props_().getProperty('CONTROL_EVIDENCE_ROOT_ID')};
}
function requestId_(p){return required_(p.solicitud,'Identificador de solicitud',100);}
function getPoa_(id,year){const poa=read_('poa').find(r=>r.id===id&&Number(r.anio)===Number(year)&&activeUser_(r));check_(poa,'Selecciona una actividad vigente del catálogo POA.');return poa;}
function validArea_(p,c,cat){const area=isAdmin_(c.user)?required_(p.area,'Área'):c.user.coordinacion;check_(cat.area.includes(area),'Área no válida.');return area;}
function ownershipFields_(p,c,cat,area){
  const responsable=email_(required_(p.responsable,'Responsable'));check_(c.users.some(u=>email_(u.correo)===responsable&&norm_(u.coordinacion)===norm_(area)),'Selecciona un responsable activo de la coordinación.');
  const apoyos=validateOptions_(p.apoyos,cat.area,'Áreas de apoyo',false).filter(a=>norm_(a)!==norm_(area));
  const conocimiento=validateOptions_([p.conocimiento],cat.conocimiento,'Área de conocimiento',true)[0];return {area,responsable,apoyos:apoyos.join('|'),conocimiento};
}
function previewPoaImport(p){const c=context_();check_(isAdmin_(c.user),'Solo administración puede importar el POA.');const cat=catalogs_(c.users),area=validArea_(p,c,cat);calendar_(p.anio);return parsePoa_(p.text,p.anio,area);}
function importPoa(p){return lock_(()=>{const c=context_();check_(isAdmin_(c.user),'Solo administración puede importar el POA.');const area=validArea_(p,c,catalogs_(c.users));calendar_(p.anio);const parsed=parsePoa_(p.text,p.anio,area);check_(!parsed.errors.length,parsed.errors.join('\n'));const existing=new Map(read_('poa').map(r=>[r.id,r]));let added=0,updated=0;parsed.items.forEach(item=>{const old=existing.get(item.id);write_('poa',{...old,...item},old&&old._row);old?updated++:added++;});audit_(c.user,'Importación POA',area,added+' nuevos, '+updated+' actualizados');return {added,updated};});}
function saveMonthly(p){return lock_(()=>{
  const c=context_(), cat=catalogs_(c.users), area=validArea_(p,c,cat), req=requestId_(p), year=Number(p.anio), month=Number(p.mes), cal=calendar_(year)[month-1];check_(cal,'Mes inválido.');
  const rows=read_('monthly'), retry=rows.find(r=>r.solicitud===req&&r.creadoPor===c.user.correo);if(retry)return cleanRow_(retry);
  const poa=getPoa_(p.poaId,year);check_(norm_(poa.area)===norm_(area),'Para la planificación mensual selecciona el POA de tu área.');check_(isAllowedQuarter_(poa,month),'El indicador/actividad no está programado para este trimestre.');
  const weeks=unique_(list_(p.semanas));check_(weeks.length&&weeks.every(w=>cal.weeks.some(x=>String(x.week)===w)),'Selecciona una o más semanas válidas.');
  const fechaTentativa=str_(p.fechaTentativa);if(fechaTentativa){const period=periodForDate_(year,fechaTentativa);check_(period.month===month&&weeks.includes(String(period.week)),'La fecha tentativa debe pertenecer a una de las semanas seleccionadas.');}
  const titulo=required_(p.titulo,'Nombre de actividad'), own=ownershipFields_(p,c,cat,area);
  const orden=str_(p.orden);if(orden)check_(isAdmin_(c.user)&&/^\d+$/.test(orden),'El orden es un número reservado a Gestión de Calidad.');
  check_(!rows.some(r=>r.estado!=='Cancelada'&&r.anio===String(year)&&r.mes===String(month)&&norm_(r.area)===norm_(area)&&r.poaId===poa.id&&norm_(r.titulo)===norm_(titulo)),'Ya existe esta actividad en la planificación mensual.');
  const row={id:id_('M'),solicitud:req,anio:year,mes:month,semanas:weeks.join('|'),poaId:poa.id,codigo:poa.codigo,indicador:poa.indicador,meta:poa.meta,codigoEN:poa.codigoEN,codigoENAplicado:poa.codigoENAplicado,actividadPOA:poa.actividad,titulo,...own,fechaTentativa,orden,observaciones:str_(p.observaciones).slice(0,2000),creadoPor:c.user.correo,creado:now_(),estado:'Planificada'};
  write_('monthly',row);audit_(c.user,'Plan mensual',row.id);return row;
});}
function cancelMonthly(id){return lock_(()=>{const {user}=context_(),r=read_('monthly').find(r=>r.id===id);check_(r&&canOwn_(user,r),'No puedes cancelar esta actividad.');check_(!read_('agenda').some(a=>a.mensualId===id&&a.estado!=='Cancelada'),'Cancela primero los registros semanales vinculados.');write_('monthly',{...r,estado:'Cancelada'},r._row);audit_(user,'Cancelación mensual',id);return {ok:true};});}
function saveAgenda(p){return lock_(()=>{
  const c=context_(),cat=catalogs_(c.users),req=requestId_(p),year=Number(p.anio),month=Number(p.mes),week=Number(p.semana),date=plannedDate_(year,month,week,str_(p.fecha));
  const agenda=read_('agenda'),retry=agenda.find(r=>r.solicitud===req&&r.creadoPor===c.user.correo);if(retry)return cleanRow_(retry);
  let source,own,title,origin,reason='',monthlyId='';
  if(p.mensualId){
    const plan=read_('monthly').find(r=>r.id===p.mensualId);
    check_(canScheduleMonthly_(plan,month,week,year)&&canOwn_(c.user,plan),'La actividad mensual no está disponible para esta semana o coordinación.');
    check_(!duplicateOccurrence_(agenda,plan.id,week,date,''),'Esta actividad mensual ya está agendada para esa fecha.');
    source=plan;own={area:plan.area,responsable:plan.responsable,apoyos:plan.apoyos,conocimiento:plan.conocimiento};title=plan.titulo;origin='Plan mensual';monthlyId=plan.id;
  }else{
    const area=validArea_(p,c,cat),poa=getPoa_(p.poaId,year);source={poaId:poa.id,codigo:poa.codigo,indicador:poa.indicador,meta:poa.meta,codigoEN:poa.codigoEN,codigoENAplicado:poa.codigoENAplicado,actividadPOA:poa.actividad};
    own=ownershipFields_(p,c,cat,area);title=required_(p.titulo,'Nombre de actividad adicional');reason=required_(p.motivoAdicional,'Motivo de actividad adicional',1000);origin='Adicional';
    check_(!agenda.some(a=>a.estado!=='Cancelada'&&a.anio===String(year)&&a.fecha===date&&norm_(a.area)===norm_(area)&&norm_(a.titulo)===norm_(title)),'Ya existe una actividad con este nombre y fecha.');
  }
  const tipo=validateOptions_([p.tipo],cat.tipo,'Tipo de actividad',true)[0],protagonistas=validateOptions_(p.protagonistas,cat.protagonista,'Tipo de protagonista',true).join('|'),eje=validateOptions_([p.eje],cat.eje,'Eje ENE',true)[0];
  const row={id:id_('A'),solicitud:req,anio:year,mes:month,semana:week,mensualId:monthlyId,poaId:source.poaId,codigo:source.codigo,indicador:source.indicador,meta:source.meta,codigoEN:source.codigoEN,codigoENAplicado:source.codigoENAplicado,actividadPOA:source.actividadPOA,titulo:title,...own,origen:origin,motivoAdicional:reason,fecha:date,descripcion:required_(p.descripcion,'Descripción',2000),tipo,protagonistas,eje,observaciones:str_(p.observaciones).slice(0,2000),creadoPor:c.user.correo,creado:now_(),estado:'Agendada'};
  write_('agenda',row);audit_(c.user,'Agenda semanal',row.id,origin);return row;
});}
function agendaFor_(id,user,owner){const a=read_('agenda').find(r=>r.id===id);check_(a&&(owner?canOwn_(user,a):canSee_(user,a)),'Actividad inexistente o sin permiso.');return a;}
function cancelAgenda(id){return lock_(()=>{const {user}=context_(),a=agendaFor_(id,user,true);check_(a.estado==='Agendada'&&!read_('evidence').some(e=>e.agendaId===id)&&!read_('execution').some(e=>e.agendaId===id),'No se puede cancelar una actividad con evidencias o ejecución.');write_('agenda',{...a,estado:'Cancelada'},a._row);audit_(user,'Cancelación semanal',id);return {ok:true};});}
function saveExecution(p){return lock_(()=>{
  const {user}=context_(),a=agendaFor_(p.agendaId,user,true);check_(['Agendada','Ejecutada'].includes(a.estado),'La actividad está cerrada o cancelada.');
  const fecha=plannedDate_(a.anio,a.mes,a.semana,str_(p.fecha)),hi=required_(p.horaInicio,'Hora de inicio'),hf=required_(p.horaFin,'Hora de fin');
  check_(/^([01]\d|2[0-3]):[0-5]\d$/.test(hi)&&/^([01]\d|2[0-3]):[0-5]\d$/.test(hf)&&hi<hf,'El rango de horas no es válido.');
  const counts=validateCounts_(p.counts),existing=read_('execution').find(r=>r.agendaId===a.id);
  const row={...existing,id:existing?existing.id:id_('R'),agendaId:a.id,anio:a.anio,mes:a.mes,semana:a.semana,fecha,titulo:a.titulo,origen:a.origen,codigo:a.codigo,indicador:a.indicador,area:a.area,responsable:a.responsable,apoyos:a.apoyos,conocimiento:a.conocimiento,tipo:a.tipo,protagonistas:a.protagonistas,eje:a.eje,horaInicio:hi,horaFin:hf,lugar:required_(p.lugar,'Lugar'),objetivo:required_(p.objetivo,'Objetivo',3000),resultados:required_(p.resultados,'Resultados',6000),...counts,registradoPor:user.correo,actualizado:now_(),estado:'Ejecutada'};
  write_('execution',row,existing&&existing._row);write_('agenda',{...a,estado:'Ejecutada'},a._row);audit_(user,'Registro de ejecución',a.id,'Participaciones: '+counts.total);return cleanRow_(row);
});}
function folder_(parent,name){const it=parent.getFoldersByName(name);return it.hasNext()?it.next():parent.createFolder(name);}
function activityFolder_(a,users){
  const rootId=props_().getProperty('CONTROL_EVIDENCE_ROOT_ID');check_(rootId,'La carpeta raíz de evidencias aún no está configurada. Contacta al administrador.');
  const root=DriveApp.getFolderById(rootId);
  const y=folder_(root,'EVIDENCIAS '+a.anio),area=folder_(y,safeDriveName_(a.area)),month=folder_(area,String(a.mes).padStart(2,'0')+' '+MONTH_NAMES[Number(a.mes)-1]),week=folder_(month,'Semana '+a.semana);
  const dest=folder_(week,a.id+' '+safeDriveName_(a.titulo).slice(0,65));
  const emails=unique_(users.filter(u=>canSee_(u,a)).map(u=>email_(u.correo))).filter(validEmail_);const effective=email_(Session.getEffectiveUser().getEmail());
  // Do not grant public/link-wide sharing. Errors are surfaced, not swallowed.
  emails.filter(e=>e!==effective).forEach(e=>dest.addViewer(e));
  return dest;
}
function validateFile_(p){check_(['Foto','Lista','Otro'].includes(p.tipo),'Tipo de evidencia no válido.');const name=required_(p.nombre,'Nombre del archivo',160);const mime=str_(p.mime), b64=str_(p.base64);check_(b64.length>0&&b64.length<=5600000,'Archivo vacío o mayor de 4 MB.');
  const allowed={'image/jpeg':['/9j/'],'image/png':['iVBORw0KGgo'],'application/pdf':['JVBERi0'],'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet':['UEsDB'],'application/vnd.openxmlformats-officedocument.wordprocessingml.document':['UEsDB']};
  check_(allowed[mime]&&allowed[mime].some(prefix=>b64.startsWith(prefix)),'Formato de archivo no permitido o contenido inválido.');
  check_(p.tipo!=='Foto'||mime.startsWith('image/'),'Las fotos deben ser JPEG o PNG.');check_(p.tipo!=='Lista'||!mime.startsWith('image/'),'Las listas deben ser PDF, DOCX o XLSX.');return {name:safeDriveName_(name),mime,b64};
}
function uploadEvidence(p){return lock_(()=>{
  const c=context_(),a=agendaFor_(p.agendaId,c.user,false);check_(['Agendada','Ejecutada'].includes(a.estado),'No se admiten evidencias en actividades cerradas o canceladas.');
  const req=requestId_(p),evidence=read_('evidence'),retry=evidence.find(e=>e.solicitud===req&&e.subidoPor===c.user.correo);if(retry)return cleanRow_(retry);
  check_(evidence.filter(e=>e.agendaId===a.id).length<50,'Máximo de 50 archivos por actividad.');
  const f=validateFile_(p),dest=activityFolder_(a,c.users),sub=folder_(dest,p.tipo==='Foto'?'Fotos':p.tipo==='Lista'?'Listas':'Otras evidencias');
  const file=sub.createFile(Utilities.newBlob(Utilities.base64Decode(f.b64),f.mime,f.name));
  const row={id:id_('E'),solicitud:req,agendaId:a.id,tipo:p.tipo,nombre:f.name,mime:f.mime,fileId:file.getId(),url:file.getUrl(),subidoPor:c.user.correo,fecha:now_()};
  try{write_('evidence',row);}catch(error){file.setTrashed(true);throw error;}audit_(c.user,'Evidencia adjunta',a.id,f.name);return row;
});}
function closeActivity(id){return lock_(()=>{
  const c=context_(),a=agendaFor_(id,c.user,true);const rec=read_('execution').find(r=>r.agendaId===a.id);
  if(a.estado==='Finalizada'&&rec&&rec.pdfUrl)return cleanRow_(rec);
  check_(a.estado==='Ejecutada'&&rec,'Registra la ejecución antes de generar el informe.');
  const evidence=read_('evidence').filter(e=>e.agendaId===a.id);
  const dest=activityFolder_(a,c.users),name='Informe '+a.id;
  // The stable name allows an interrupted generation to be retried without duplicate reports.
  let docs=dest.getFilesByName(name),docFile=docs.hasNext()?docs.next():null;
  if(!docFile){const doc=DocumentApp.create(name);docFile=DriveApp.getFileById(doc.getId());docFile.moveTo(dest);}
  const doc=DocumentApp.openById(docFile.getId()),body=doc.getBody();body.clear();
  body.appendParagraph('UNIVERSIDAD DE CIENCIAS COMERCIALES · CAMPUS LEÓN').setHeading(DocumentApp.ParagraphHeading.TITLE);
  const w=monthWeek_(a.anio,a.mes,a.semana);body.appendParagraph(MONTH_NAMES[Number(a.mes)-1]+' · Semana '+a.semana+' · '+w.start+' al '+w.end).setHeading(DocumentApp.ParagraphHeading.SUBTITLE);
  body.appendParagraph(a.titulo).setHeading(DocumentApp.ParagraphHeading.HEADING1);
  const responsible=c.users.find(u=>email_(u.correo)===email_(a.responsable));
  [['Código',a.id],['Origen',a.origen],['Motivo adicional',a.motivoAdicional],['Indicador',a.codigo+' '+a.indicador],['Actividad POA',a.actividadPOA],['Área responsable',a.area],['Responsable',responsible?responsible.nombre:a.responsable],['Áreas de apoyo',list_(a.apoyos).join(', ')],['Área de conocimiento',a.conocimiento],['Eje ENE',a.eje],['Fecha y horario',rec.fecha+' · '+rec.horaInicio+' a '+rec.horaFin],['Lugar',rec.lugar],['Tipo de actividad',a.tipo],['Protagonistas',list_(a.protagonistas).join(', ')]].filter(x=>x[1]).forEach(([k,v])=>body.appendParagraph(k+': '+v));
  body.appendParagraph('Objetivo').setHeading(DocumentApp.ParagraphHeading.HEADING2);body.appendParagraph(rec.objetivo);
  body.appendParagraph('Resultados').setHeading(DocumentApp.ParagraphHeading.HEADING2);body.appendParagraph(rec.resultados);
  body.appendParagraph('Participaciones').setHeading(DocumentApp.ParagraphHeading.HEADING2);
  body.appendTable([['Categoría','M','V','T'],...COUNT_ROLES.map((role,i)=>[role,String(rec['m'+i]||0),String(rec['v'+i]||0),String(Number(rec['m'+i]||0)+Number(rec['v'+i]||0))]),['Total',rec.mujeres,rec.varones,rec.total]]);
  body.appendParagraph('Evidencias y listas').setHeading(DocumentApp.ParagraphHeading.HEADING2);
  if(!evidence.length)body.appendParagraph('No se adjuntaron evidencias.');
  evidence.forEach(e=>{body.appendParagraph(e.tipo+' · '+e.nombre).editAsText().setLinkUrl(e.url);if(e.tipo==='Foto'){try{const image=body.appendImage(DriveApp.getFileById(e.fileId).getBlob()),width=image.getWidth(),height=image.getHeight(),scale=Math.min(1,440/width,320/height);image.setWidth(Math.round(width*scale)).setHeight(Math.round(height*scale));}catch(error){body.appendParagraph('Imagen disponible en el enlace.');}}});
  doc.saveAndClose();
  const pdfName=name+'.pdf',pdfs=dest.getFilesByName(pdfName);while(pdfs.hasNext())pdfs.next().setTrashed(true);
  const pdf=dest.createFile(docFile.getAs(MimeType.PDF).setName(pdfName));
  const row={...rec,estado:'Finalizada',carpetaUrl:dest.getUrl(),documentoUrl:docFile.getUrl(),pdfUrl:pdf.getUrl(),actualizado:now_()};
  write_('execution',row,rec._row);write_('agenda',{...a,estado:'Finalizada'},a._row);audit_(c.user,'Informe generado y actividad cerrada',id);return cleanRow_(row);
});}
