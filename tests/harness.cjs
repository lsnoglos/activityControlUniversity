const assert=require('node:assert/strict');
const fs=require('node:fs');
const vm=require('node:vm');
const path=require('node:path');
const base=path.resolve(__dirname,'..');
function createContext(){
  let current='admin@example.test', counter=0, lock=false;
  const map=new Map(),props=new Map([['CONTROL_ADMIN_EMAIL',current]]);
  class Range{
    constructor(sh,r,c,n,m){Object.assign(this,{sh,r,c,n,m});}
    getDisplayValues(){return Array.from({length:this.n},(_,i)=>Array.from({length:this.m},(_,j)=>String(this.sh.rows[this.r+i-1]?.[this.c+j-1]??'')));}
    setValues(v){v.forEach((row,i)=>row.forEach((value,j)=>{this.sh.rows[this.r+i-1]??=[];this.sh.rows[this.r+i-1][this.c+j-1]=typeof value==='string'&&value.startsWith("'")?value.slice(1):value;}));return this;}
    setNumberFormats(){return this;}setFontWeight(){return this;}setBackground(){return this;}setFontColor(){return this;}
  }
  class Sheet{
    constructor(){this.rows=[];}
    getLastRow(){return this.rows.length;}getMaxColumns(){return 50;}insertColumnsAfter(){}setFrozenRows(){}setColumnWidths(){}
    getRange(...args){return new Range(this,...args);}
    getDataRange(){return new Range(this,1,1,this.rows.length,this.rows[0]?.length||0);}
  }
  const ss={getId:()=> 'test-db',getSheetByName:n=>map.get(n)||null,insertSheet:n=>{const s=new Sheet();map.set(n,s);return s;}};
  const files=new Map(),folders=new Map();
  function iterator(items){let i=0;return {hasNext:()=>i<items.length,next:()=>items[i++]};}
  function newFolder(name,parent){const f={name,parent,children:[],files:[],viewers:new Set(),getUrl:()=> 'https://drive.google.com/drive/folders/'+f.id,addViewer:e=>f.viewers.add(e),getFoldersByName:n=>iterator(f.children.filter(a=>a.name===n)),createFolder:n=>newFolder(n,f),getFilesByName:n=>iterator(f.files.filter(a=>a.name===n&&!a.trashed)),createFile:blob=>newFile(blob.name||'file',f)};f.id='folder-'+(++counter);folders.set(f.id,f);if(parent)parent.children.push(f);return f;}
  function newFile(name,parent){const file={id:'file-'+(++counter),name,parent,trashed:false,getId(){return this.id;},getUrl(){return 'https://drive.google.com/file/d/'+this.id+'/view';},setTrashed(v){this.trashed=v;},getBlob(){return {name:this.name};},moveTo(dest){if(this.parent)this.parent.files=this.parent.files.filter(a=>a!==this);this.parent=dest;dest.files.push(this);return this;},getAs(){return {name:this.name,setName(n){this.name=n;return this;}};}};files.set(file.id,file);if(parent)parent.files.push(file);return file;}
  const root=newFolder('Evidencias',null);
  const chain={setHeading(){return this;},editAsText(){return this;},setLinkUrl(){return this;},setWidth(){return this;},setHeight(){return this;},getWidth(){return 800;},getHeight(){return 600;}};
  function docFor(file){return {getId:()=>file.id,getBody:()=>({clear(){},appendParagraph(){return chain;},appendImage(){return chain;},appendTable(){return chain;}}),saveAndClose(){}};}
  const ctx=vm.createContext({
    SpreadsheetApp:{getActiveSpreadsheet:()=>ss,openById:()=>ss,flush(){}},
    PropertiesService:{getScriptProperties:()=>({getProperty:k=>props.get(k)||'',setProperty:(k,v)=>props.set(k,v)})},
    Session:{getActiveUser:()=>({getEmail:()=>current}),getEffectiveUser:()=>({getEmail:()=> 'admin@example.test'})},
    LockService:{getScriptLock:()=>({waitLock(){assert.equal(lock,false);lock=true;},releaseLock(){lock=false;}})},
    Utilities:{getUuid:()=>String(++counter).padStart(5,'0'),formatDate:()=> '2027-01-04T09:00:00',base64Decode:()=>[],newBlob:(b,mime,name)=>({name,mime})},
    DriveApp:{getFolderById:id=>folders.get(id),getFileById:id=>files.get(id)},
    DocumentApp:{create:name=>docFor(newFile(name,null)),openById:id=>docFor(files.get(id)),ParagraphHeading:{TITLE:'title',SUBTITLE:'subtitle',HEADING1:'h1',HEADING2:'h2'}},
    MimeType:{PDF:'application/pdf'},
    console
  });
  vm.runInContext(fs.readFileSync(path.join(base,'Core.gs'),'utf8')+'\n'+fs.readFileSync(path.join(base,'Code.gs'),'utf8'),ctx);
  const call=(name,...args)=>ctx[name](...args);
  const setUser=e=>current=e;
  call('setupControl_');
  for(const [correo,nombre,coordinacion] of [['tic@example.test','Coordinador TIC','TIC'],['academica@example.test','Académica','Dirección Académica'],['rrhh@example.test','RRHH','Recursos Humanos'],['otra@example.test','Otra área','Biblioteca']])call('write_','users',{correo,nombre,coordinacion,rol:'coordinador',activo:'true'});
  return {call,setUser,ctx,props,map,root,files,folders};
}
const fixture='Indicador Nacional\tLínea Base\tMeta 2027\tActividad\tIT\tIIT\tIIIT\tIVT\tMedio de verificación\tResponsable\nObjetivo Estratégico 13\t\t\tInfraestructura digital\nEstrategia 27\t\t\tHerramientas digitales\nGI-E27-I99 Competencias digitales\t12%\t15%\tCapacitaciones\tX\tX\tX\tX\tInforme\tTIC\n\t\t\tCertificaciones\tX\tX\tX\tX\tCertificados\t';
function seed(t){let p={anio:2027,area:'TIC',text:fixture};const preview=t.call('previewPoaImport',p);assert.equal(preview.items.length,2);t.call('importPoa',p);return preview.items[0];}
function monthly(t,poa){t.setUser('tic@example.test');return t.call('saveMonthly',{anio:2027,mes:4,semanas:['1','5'],poaId:poa.id,titulo:'Taller de Aula Virtual',responsable:'tic@example.test',apoyos:['Dirección Académica'],conocimiento:'Ingeniería y tecnología',fechaTentativa:'2027-03-29',solicitud:'month-1'});}
function weekly(t,plan,overrides={}){return t.call('saveAgenda',{anio:2027,mes:4,semana:1,mensualId:plan.id,fecha:'2027-03-29',tipo:'Tecnologías',protagonistas:['Estudiantes'],eje:'Fortalecimiento Institucional',descripcion:'Taller para estudiantes.',solicitud:'week-1',...overrides});}

module.exports={createContext,seed,monthly,weekly,fixture};
