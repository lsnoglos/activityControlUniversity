// Local, disposable demo. Never deployed to Apps Script; uses the in-memory test adapter.
const http=require('node:http'),fs=require('node:fs'),path=require('node:path');
const {createContext,seed,monthly,weekly}=require('./tests/harness.cjs');
const t=createContext(),p=seed(t),m=monthly(t,p);weekly(t,m);
t.props.set('CONTROL_EVIDENCE_ROOT_ID',t.root.id);
const methods=new Set(['getControlState','previewPoaImport','importPoa','saveMonthly','cancelMonthly','saveAgenda','cancelAgenda','saveExecution','uploadEvidence','closeActivity']);
const read=n=>fs.readFileSync(path.join(__dirname,n),'utf8');
const html=read('Index.html').replace("<?!= include_('Styles'); ?>",read('Styles.html')).replace("<?!= include_('Client'); ?>",'<script>window.controlDemo=(method,...args)=>fetch("/api",{method:"POST",headers:{"Content-Type":"application/json"},body:JSON.stringify({method,args,admin:new URLSearchParams(location.search).get("perfil")==="admin"})}).then(async r=>{const x=await r.json();if(!r.ok)throw new Error(x.error);return x.result;});</script>'+read('Client.html'));
http.createServer((req,res)=>{
  if(req.method==='GET'&&req.url.split('?')[0]==='/'){res.writeHead(200,{'Content-Type':'text/html; charset=utf-8','Cache-Control':'no-store'});res.end(html);return;}
  if(req.method==='POST'&&req.url==='/api'){let data='';req.on('data',d=>{data+=d;if(data.length>6000000)req.destroy();});req.on('end',()=>{try{const p=JSON.parse(data);if(!methods.has(p.method))throw new Error('Método no permitido.');t.setUser(p.admin?'admin@example.test':'tic@example.test');const result=t.call(p.method,...p.args);res.writeHead(200,{'Content-Type':'application/json'});res.end(JSON.stringify({result}));}catch(e){res.writeHead(400,{'Content-Type':'application/json'});res.end(JSON.stringify({error:e.message}));}});return;}
  res.writeHead(404);res.end();
}).listen(8787,'127.0.0.1',()=>console.log('Demostración: http://127.0.0.1:8787/ (o ?perfil=admin). Datos ficticios y temporales.'));
