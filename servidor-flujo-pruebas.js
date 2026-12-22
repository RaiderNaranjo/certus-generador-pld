// Ejecutar exclusivamente en loopback. No usa Make, Railway ni el servidor productivo.
const express = require('express');
const fs = require('node:fs/promises');
const path = require('node:path');
const { pathToFileURL } = require('node:url');
const { randomUUID } = require('node:crypto');
const { precargar } = require('./flujo-precarga');
const pd = require('./prediagnostico');
function contenidoRegistro(registro) {
  const r = JSON.parse(JSON.stringify(registro));
  delete r.cliente.FechaRegistro;
  const pd = JSON.parse(r.prediagnosticoJSON);
  if (pd.privacidad) delete pd.privacidad.fecha;
  r.prediagnosticoJSON = pd;
  return JSON.stringify(r);
}
const ID = /^[0-9a-f]{8}-[0-9a-f]{4}-4[0-9a-f]{3}-[89ab][0-9a-f]{3}-[0-9a-f]{12}$/;
async function crearApp({ sitio, datos, generarPDF = pd.generarPDF, persistencia = 'navegador' } = {}) {
  if (!sitio || !datos) throw new Error('Se requieren rutas de sitio y datos de prueba');
  const { validarRegistro } = await import(pathToFileURL(path.join(sitio, 'netlify/lib/intake-validacion.mjs')));
  const { paraPDF } = await import(pathToFileURL(path.join(sitio, 'netlify/lib/cuestionario-actividad.mjs')));
  await fs.mkdir(datos, { recursive: true, mode: 0o700 });
  const app = express(); app.disable('x-powered-by');
  app.use((req, res, next) => {
    res.set({ 'Cache-Control': 'no-store', 'X-Content-Type-Options': 'nosniff', 'Referrer-Policy': 'no-referrer' });
    const host = req.headers.host || '';
    if (!/^127\.0\.0\.1:\d+$/.test(host)) return res.sendStatus(403);
    if (req.headers.origin && req.headers.origin !== 'http://' + host) return res.sendStatus(403);
    if (req.headers['sec-fetch-site'] === 'cross-site') return res.sendStatus(403);
    next();
  });
  let plataforma=null, contrato=null;
  if(persistencia==='servidor'){
    const {crearAlmacen,montarAPI}=require('./almacen-plataforma-pruebas');
    plataforma=await crearAlmacen(path.join(datos,'.plataforma'));
    const modulo={exports:{}};require('node:vm').runInNewContext(await fs.readFile(path.join(sitio,'.herramientas/plataforma/contrato-j1.js'),'utf8'),{module:modulo,crypto:{randomUUID}});contrato=modulo.exports;
    montarAPI(app,plataforma,express);
  }
  app.use(express.json({ limit: '32kb' }));
  app.get('/', (req, res) => res.sendFile(path.join(sitio, '.herramientas/flujo/panel.html')));
  app.get('/intake/', async (req, res, next) => {
    try {
      let html = await fs.readFile(path.join(sitio, 'intake/index.html'), 'utf8');
      html = html.replace(/const INTAKE_URL = [^;]+;/, "const INTAKE_URL = '/api/flujo';")
        .replace(/const FICHA_URL = [^;]+;/, "const FICHA_URL = '/api/ficha-pruebas';")
        .replace("let ficha = '', fichaHora = 0;", "let ficha = '', fichaHora = 0; const envioPrueba = crypto.randomUUID();")
        .replace("headers: { 'Content-Type': 'application/json' },\n      body:", "headers: { 'Content-Type': 'application/json', 'X-Certus-Prueba': envioPrueba },\n      body:")
        .replace("    if (!res.ok) throw new Error('Error ' + res.status);", "    if (!res.ok) throw new Error('Error ' + res.status);\n    const resultadoFlujo = await res.json();\n    const enlaces = document.createElement('p');\n    for (const [texto, ruta] of [['Descargar PDF', resultadoFlujo.pdfUrl], ['Abrir diagnóstico precargado', resultadoFlujo.diagnosticoUrl]]) { const a = document.createElement('a'); a.href = ruta; a.textContent = texto; a.style.margin = '12px'; enlaces.append(a); }\n    $('success-screen').append(enlaces);")
        .replace('En unos minutos recibirá por correo su <strong>diagnóstico preliminar de exposición</strong>.', 'Prueba local completada. Puede descargar el PDF y abrir el diagnóstico precargado mediante los enlaces inferiores. No se enviaron correos.')
        .replace('Revise su correo: ahí encontrará su diagnóstico preliminar en PDF', 'Descargue el PDF con el enlace de esta página');
      res.type('html').send(html);
    } catch (e) { next(e); }
  });
  app.get('/api/ficha-pruebas', (req, res) => res.json({ ficha: 'prueba-local' }));
  app.get('/diagnostico/', (req, res) => res.sendFile(path.join(sitio, '.herramientas/flujo/diagnostico.html')));
  app.get('/plataforma/', async(req,res,next)=>{try{let html=await fs.readFile(path.join(sitio,'.herramientas/plataforma/index.html'),'utf8');if(plataforma)html=html.replace('almacen-local-j1.js','almacen-servidor-j1.js').replace('Solo datos sintéticos','Solo datos sintéticos · guardado en servidor de desarrollo');res.type('html').send(html);}catch(e){next(e);}});
  app.get('/assets/flujo.js',(req,res)=>res.sendFile(path.join(sitio,'.herramientas/plataforma/flujo-pruebas.js')));
  app.get('/assets/plataforma/:archivo',(req,res)=>{
    const permitidos=new Set(['almacen-local-j1.js','almacen-servidor-j1.js','compartido-base.js','contrato-j1.js','aplicacion-base.js','puente-d4-j1.js']);
    if(!permitidos.has(req.params.archivo))return res.sendStatus(404);
    res.sendFile(path.join(sitio,'.herramientas/plataforma',req.params.archivo));
  });

  app.get('/api/expedientes', async (req, res, next) => {
    try {
      const nombres = (await fs.readdir(datos)).filter(x => ID.test(x));
      const lista = await Promise.all(nombres.map(async id => { const r = JSON.parse(await fs.readFile(path.join(datos, id, 'registro.json'), 'utf8')); return { id, empresa: r.registro.cliente.La_Empresa, actividades: r.registro.cliente.Actividades, recibido: r.recibido }; }));
      res.json(lista);
    } catch (e) { next(e); }
  });
  const salida = id => ({ ok: true, prueba: true, expediente: id, pdfUrl: `/api/flujo/${id}/pdf`, diagnosticoUrl: `/plataforma/?expediente=${id}`, d4DirectoUrl: `/diagnostico/?expediente=${id}` });
  const pendientes = new Set();
  app.post('/api/flujo', async (req, res, next) => {
    const id = req.get('X-Certus-Prueba') || randomUUID();
    if (!ID.test(id)) return res.sendStatus(400);
    if (pendientes.has(id)) return res.status(409).json({ ok: false });
    pendientes.add(id);
    try {
      const { _control, ...registro } = req.body || {};
      const v = validarRegistro(registro);
      if (!v.ok) return res.status(400).json({ ok: false, campo: v.campo, motivo: v.motivo });
      const dir = path.join(datos, id);
      try {
        const anterior = JSON.parse(await fs.readFile(path.join(dir, 'registro.json'), 'utf8'));
        if (contenidoRegistro(anterior.registro) !== contenidoRegistro(registro)) return res.sendStatus(409);
        if(plataforma){const d=JSON.parse(await fs.readFile(path.join(dir,'diagnostico.json'),'utf8'));await plataforma.registrar(id,anterior.registro,d,contrato);}
        return res.json(salida(id));
      } catch (e) { if (e.code !== 'ENOENT') throw e; }
      const recibido = new Date().toISOString();
      const { buffer } = await generarPDF({ ...JSON.parse(registro.prediagnosticoJSON), cliente:{...registro.cliente}, esPrueba:true, folio: 'PRE-PRUEBA-' + id, cuestionarioActividad: paraPDF(registro.cuestionarioActividad) });
      if (!buffer || buffer.subarray(0, 5).toString() !== '%PDF-') throw new Error('PDF inválido');
      const borrador = precargar(registro, id);
      borrador.origenIntake.declaracionesActividad = paraPDF(registro.cuestionarioActividad);
      const temporal = path.join(datos, '.' + randomUUID());
      await fs.mkdir(temporal, { mode: 0o700 });
      try {
        await fs.writeFile(path.join(temporal, 'registro.json'), JSON.stringify({ registro, recibido }), { mode: 0o600 });
        await fs.writeFile(path.join(temporal, 'diagnostico.json'), JSON.stringify(borrador), { mode: 0o600 });
        await fs.writeFile(path.join(temporal, 'prediagnostico.pdf'), buffer, { mode: 0o600 });
        await fs.rename(temporal, dir);
      } finally { await fs.rm(temporal, { recursive: true, force: true }); }
      if(plataforma)await plataforma.registrar(id,registro,borrador,contrato);
      res.status(201).json(salida(id));
    } catch (e) { next(e); } finally { pendientes.delete(id); }
  });
  app.get('/api/flujo/:id/:archivo', async (req, res, next) => {
    if (!ID.test(req.params.id)) return res.sendStatus(404);
    const nombres = { pdf: 'prediagnostico.pdf', diagnostico: 'diagnostico.json' };
    const nombre = nombres[req.params.archivo]; if (!nombre) return res.sendStatus(404);
    try { const bytes = await fs.readFile(path.join(datos, req.params.id, nombre));
      res.type(nombre.endsWith('pdf') ? 'application/pdf' : 'application/json');
      if (nombre.endsWith('pdf')) res.attachment('Prediagnostico_prueba.pdf');
      res.send(bytes);
    } catch (e) { if (e.code === 'ENOENT') return res.sendStatus(404); next(e); }
  });
  app.use((err, req, res, next) => res.status(err.status === 413 ? 413 : 500).json({ ok: false, error: 'No se completó la prueba; los datos no se enviaron a producción.' }));
  return app;
}
if (require.main === module) {
  const sitio = path.resolve(process.env.CERTUS_SITIO_PRUEBAS || '../certus-sitio');
  const datos = path.resolve(process.env.CERTUS_DATOS_PRUEBAS || '.datos-flujo-pruebas');
  crearApp({ sitio, datos, persistencia:process.env.CERTUS_PERSISTENCIA_PRUEBAS || 'navegador' }).then(app => app.listen(Number(process.env.PUERTO_PRUEBAS || 4318), '127.0.0.1', () => console.log('Prueba local disponible en http://127.0.0.1:' + (process.env.PUERTO_PRUEBAS || 4318)))).catch(e => { console.error(e.message); process.exitCode = 1; });
}
module.exports = { crearApp };
