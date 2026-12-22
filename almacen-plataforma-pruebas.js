// Almacén de desarrollo: un proceso, loopback, escrituras atómicas y revisiones.
'use strict';
const fs=require('node:fs/promises'),path=require('node:path'),{randomUUID}=require('node:crypto');
const clone=x=>JSON.parse(JSON.stringify(x));
const permitidos=new Set(['sujetos','diagnosticos','solicitudes','config']);
function validarRuta(p){if(typeof p!=='string'||!/^([a-z]+)\/[A-Za-z0-9_-]{1,140}$/.test(p)||!permitidos.has(p.split('/')[0]))throw Object.assign(Error('Ruta no admitida'),{status:400});}
function limpio(v){if(!v||typeof v!=='object'||Array.isArray(v))throw Object.assign(Error('Documento inválido'),{status:400});return JSON.parse(JSON.stringify(v),(k,x)=>['__proto__','constructor','prototype'].includes(k)?undefined:x);}
function merge(a,b){for(const[k,v]of Object.entries(b)){if(v&&typeof v==='object'&&!Array.isArray(v)){a[k]=a[k]&&typeof a[k]==='object'&&!Array.isArray(a[k])?a[k]:{};merge(a[k],v);}else a[k]=v;}return a;}
async function crearAlmacen(dir){await fs.mkdir(dir,{recursive:true,mode:0o700});const file=path.join(dir,'plataforma-j1.json');let cola=Promise.resolve();
async function leer(){try{return JSON.parse(await fs.readFile(file,'utf8'));}catch(e){if(e.code==='ENOENT')return {version:1,docs:{},audit:[]};throw e;}}
async function transaccion(fn){const p=cola.then(async()=>{const db=await leer(),result=await fn(db);const temp=file+'.'+randomUUID();let handle;try{handle=await fs.open(temp,'wx',0o600);await handle.writeFile(JSON.stringify(db));await handle.sync();await handle.close();handle=null;await fs.rename(temp,file);}finally{await handle?.close();await fs.rm(temp,{force:true});}return result;});cola=p.catch(()=>{});return p;}
function put(db,p,data,accion){const old=db.docs[p];db.docs[p]={data:limpio(data),revision:(old?.revision||0)+1};db.audit.push({id:randomUUID(),fecha:new Date().toISOString(),actor:'consultor-local-desarrollo',accion,ruta:p,revision:db.docs[p].revision});return clone(db.docs[p]);}
return {async lista(){await cola;return clone((await leer()).docs);},async auditoria(){await cola;return clone((await leer()).audit);},
async escribir(p,data,revision,mezclar=false){validarRuta(p);data=limpio(data);if(!Number.isInteger(revision)||revision<0)throw Object.assign(Error('Revisión requerida'),{status:400});return transaccion(db=>{const old=db.docs[p];if((old?.revision||0)!==revision)throw Object.assign(Error('Conflicto: el expediente cambió en otra sesión. Conserve su borrador y vuelva a abrirlo antes de guardar.'),{status:409});const nuevo=mezclar?merge(clone(old?.data||{}),data):data;
if(p.startsWith('diagnosticos/')&&old?.data.j1){
 const a=old.data,b=nuevo;
 if(!b.j1||b.juridicoVersion!==a.juridicoVersion||b.rfc!==a.rfc||b.sujeto!==a.sujeto||b.solicitudKey!==a.solicitudKey||b.j1.cliente?.rfc!==a.j1.cliente.rfc||JSON.stringify(b.j1.origenIntake)!==JSON.stringify(a.j1.origenIntake))throw Object.assign(Error('La identidad, vínculo y declaración original del expediente no pueden sustituirse.'),{status:409});
}
return put(db,p,nuevo,'guardar');});},
async registrar(id,registro,borrador,C){return transaccion(db=>{const d=C.importar(borrador),key=C.key(d),diag='diagnosticos/'+key;validarRuta(diag);const previo=db.docs[diag];if(previo){if(previo.data.rfc!==d.cliente.rfc)throw Object.assign(Error('Folio incompatible'),{status:409});return {diagnostico:key,duplicado:true};}
const rfc=String(d.cliente.rfc||'').trim().toUpperCase();let sujeto=Object.keys(db.docs).find(p=>p.startsWith('sujetos/')&&rfc&&db.docs[p].data.rfc===rfc)?.split('/')[1];if(!sujeto){sujeto='suj-'+randomUUID();put(db,'sujetos/'+sujeto,{nombre:d.cliente.razon,rfc,kit:C.kit(d),creado:new Date().toISOString()},'alta-intake');}
put(db,'solicitudes/'+id,{registro:limpio(registro),diagnostico:key,sujeto,pdfUrl:'/api/flujo/'+id+'/pdf',recibido:new Date().toISOString()},'recibir-intake');put(db,diag,C.documento(key,d,sujeto),'crear-d4');return {diagnostico:key,duplicado:false};});}
};}
function montarAPI(app,store,express){app.get('/api/plataforma/documentos',async(req,res,next)=>{try{res.json({documentos:await store.lista(),modo:'servidor-desarrollo'});}catch(e){next(e);}});app.put('/api/plataforma/documento',express.json({limit:'2mb'}),async(req,res,next)=>{try{const b=req.body||{};res.json(await store.escribir(b.ruta,b.data,b.revision,b.merge===true));}catch(e){if(e.status)return res.status(e.status).json({error:e.message});next(e);}});app.get('/api/plataforma/auditoria',async(req,res,next)=>{try{res.json(await store.auditoria());}catch(e){next(e);}});}
module.exports={crearAlmacen,montarAPI};
