// Ruta nueva sin escritura en outputs/ ni enlaces públicos. Desactivada por defecto.
const {pathToFileURL}=require('node:url'),path=require('node:path');
module.exports=function registrarPDF(app,{entorno=process.env,generarPDF=require('./prediagnostico').generarPDF}={}){
app.post('/api/flujo-pdf',async(req,res)=>{
 if(entorno.CERTUS_PDF_HABILITADO!=='1')return res.sendStatus(503);
 if(typeof entorno.CERTUS_PDF_KEY!=='string'||entorno.CERTUS_PDF_KEY.length<32||entorno.CERTUS_PDF_KEY.startsWith('__')||req.get('X-Certus-PDF')!==entorno.CERTUS_PDF_KEY)return res.sendStatus(401);
 try{const{registro,folio}=req.body||{};if(!/^[0-9a-f]{8}-[0-9a-f]{4}-4[0-9a-f]{3}-[89ab][0-9a-f]{3}-[0-9a-f]{12}$/.test(folio||''))return res.sendStatus(400);
 const{validarRegistro}=await import(pathToFileURL(path.join(__dirname,'contrato-intake/intake-validacion.mjs')));if(!validarRegistro(registro).ok)return res.sendStatus(400);
 const{paraPDF}=await import(pathToFileURL(path.join(__dirname,'contrato-intake/cuestionario-actividad.mjs')));
 const datos={...JSON.parse(registro.prediagnosticoJSON),cliente:registro.cliente,esPrueba:entorno.CERTUS_ENTORNO!=='produccion',folio:'PRE-'+folio,cuestionarioActividad:paraPDF(registro.cuestionarioActividad)};
 const{buffer}=await generarPDF(datos);res.set({'Content-Type':'application/pdf','Cache-Control':'private, no-store','X-Content-Type-Options':'nosniff'}).send(buffer);
 }catch{return res.status(500).json({ok:false});}
});};
