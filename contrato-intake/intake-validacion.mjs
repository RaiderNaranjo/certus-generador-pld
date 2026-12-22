import { validarCuestionario } from './cuestionario-actividad.mjs';
import { ACTIVIDADES } from './actividades.mjs';
// Reglas de validación del formulario de registro (/intake/).
//
// Reproducen en el servidor lo que hoy arma el formulario en buildPayload() y
// buildPrediagnostico(), para que sólo lleguen a Make registros con la forma exacta
// que el escenario espera. Si se modifica el formulario, deben actualizarse aquí.
//
// Nunca se devuelve ni se registra el VALOR de un campo: sólo su nombre y el motivo.

/* ───────── Catálogos (copiados de intake/index.html) ───────── */
export const TIPOS = ['inmobiliaria', 'notarial', 'profesionistas', 'corredores', 'actividades'];
const PERSONAS_POR_TIPO = { actividades: ['PF', 'PM'], inmobiliaria: ['PM', 'PF'], profesionistas: ['PM', 'PF'], notarial: ['PF'], corredores: ['PF'] };

const ACTIVIDADES_INMOBILIARIA = [
  'Compraventa de inmuebles', 'Arrendamiento de inmuebles', 'Desarrollo inmobiliario',
  'Gestión de proyectos', 'Intermediación inmobiliaria', 'Recepción de recursos para desarrollo inmobiliario', 'Preventa de unidades'
];
const INCISOS_TEXTO = {
  notarial: {
    a: 'a) Derechos reales sobre inmuebles', b: 'b) Poderes irrevocables', c: 'c) Personas morales',
    d: 'd) Fideicomisos', e: 'e) Mutuo o crédito'
  },
  corredores: {
    a: 'a) Avalúos con fe pública', b: 'b) Sociedades mercantiles', c: 'c) Fideicomisos',
    d: 'd) Mutuos o créditos mercantiles'
  },
  profesionistas: {
    a: 'a) Compraventa de inmuebles o cesión de derechos',
    b: 'b) Administración de recursos, valores o activos',
    c: 'c) Manejo de cuentas bancarias, de ahorro o de valores',
    d: 'd) Aportaciones de capital para sociedades',
    e: 'e) Constitución, fusión o administración de personas morales y fideicomisos'
  }
};
const ACTIVIDADES_NINGUNO = {
  notarial: 'Ninguno de los actos del art. 17, fr. XII, apartado A',
  corredores: 'Ninguno de los actos del art. 17, fr. XII, apartado B'
};
const CAT = {
  NumOperacionesMes: ['1-5', '6-20', '21-50', '51+'],
  MontoPromedio: ['Menos de 500 mil MXN', '500 mil a 2 millones MXN', '2 a 5 millones MXN', 'Más de 5 millones MXN'],
  EstaRegistradoSPPLD: ['Sí, ya estoy registrado', 'No, aún no me he registrado', 'No sé si aplica'],
  HistorialIncumplimiento: ['Sí', 'No', 'No lo sé'],
  NumEmpleados: ['1-5', '6-15', '16-50', '51+'],
  TieneRC: ['Sí, ya tengo RC designado', 'No, necesito designar uno', 'Será el propio Representante Legal'],
  ActuaEnRepresentacion: ['Sí, de forma habitual', 'Ocasionalmente', 'No, solo asesoría o preparación'],
  AceptaFinalidadesSecundarias: ['Sí', 'No']
};
const RESPUESTA_PD = ['si', 'par', 'no', 'ns'];

/* ───────── Límites de tamaño ───────── */
export const LIMITES = {
  cuerpoBytes: 32 * 1024,           // un registro real pesa 3–6 KB
  prediagnosticoBytes: 8 * 1024
};
const LARGO = {
  La_Empresa: 200, RFC: 13, Domicilio: 300, Ciudad: 120, NombreRepresentanteLegal: 150, Email: 254,
  TelefonoRL: 30, EstadosOperacion: 300, Comentarios: 2000, VersionAvisoPrivacidad: 20,
  NumeroNotaria: 150, NumeroCorreduria: 20, Plaza: 100, Profesion: 120, CedulaProfesional: 30,
  Fracciones: 120, LineasExcluidas: 300, Actividades: 600, Incisos: 20, IncisosTexto: 600, IncisosNoPrestados: 60,
  RepresentantePLD: 150, CargoRC: 120, EmailRC: 254, TelefonoRC: 30,
  EncargadoOperativo: 150, CargoEncargado: 120, EmailEncargado: 254
};

/* ───────── Campos esperados por variante ───────── */
const COMUNES = [
  'Tipo', 'TipoPersona', 'La_Empresa', 'RFC', 'Domicilio', 'Ciudad', 'NombreRepresentanteLegal', 'Email',
  'TelefonoRL', 'NumOperacionesMes', 'MontoPromedio', 'EstadosOperacion', 'EstaRegistradoSPPLD',
  'HistorialIncumplimiento', 'NumEmpleados', 'Comentarios', 'FechaRegistro', 'AceptaAvisoPrivacidad',
  'AceptaFinalidadesSecundarias', 'VersionAvisoPrivacidad'
];
const POR_TIPO = {
  actividades: ['Fracciones', 'Actividades'],
  inmobiliaria: ['Actividades'],
  notarial: ['Incisos', 'IncisosTexto', 'IncisosNoPrestados', 'NumeroNotaria', 'Actividades'],
  corredores: ['Incisos', 'IncisosTexto', 'IncisosNoPrestados', 'NumeroCorreduria', 'Plaza', 'Actividades'],
  profesionistas: ['Incisos', 'IncisosTexto', 'IncisosNoPrestados', 'Profesion', 'CedulaProfesional',
    'ActuaEnRepresentacion', 'LineasExcluidas', 'Actividades']
};
const POR_PERSONA = {
  PM: ['TieneRC', 'RepresentantePLD', 'CargoRC', 'EmailRC', 'TelefonoRC'],
  PF: ['RepresentantePLD', 'EncargadoOperativo', 'CargoEncargado', 'EmailEncargado']
};
const OPCIONALES = new Set([
  'TelefonoRL', 'Comentarios', 'CedulaProfesional', 'LineasExcluidas', 'TelefonoRC',
  'EncargadoOperativo', 'CargoEncargado', 'EmailEncargado'
]);
// Campos cuyo valor se calcula (se revisan por coherencia, no por obligatoriedad).
const DERIVADOS = new Set(['Incisos', 'IncisosTexto', 'IncisosNoPrestados', 'Actividades']);

/* ───────── Reglas de formato ───────── */
const RE_RFC = /^[A-ZÑ&]{3,4}\d{6}[A-Z0-9]{3}$/;                    // misma regla del formulario
const RE_EMAIL = /^[^\s@]+@[^\s@]+\.[^\s@]+$/;                       // misma regla del formulario
const RE_FECHA = /^\d{4}-\d{2}-\d{2}T\d{2}:\d{2}:\d{2}\.\d{3}Z$/;    // Date.prototype.toISOString()
const RE_VERSION = /^\d{4}-\d{2}-\d{2}[a-z]?$/;
// Caracteres de control (se permiten salto de línea y tabulador sólo en Comentarios).
const RE_CONTROL = /[\u0000-\u0008\u000B\u000C\u000E-\u001F\u007F]/;
const RE_CONTROL_LINEA = /[\u0000-\u001F\u007F]/;
// Apariencia de etiqueta HTML ("<a", "</", "<!", "<?"). "<5 operaciones" sí se permite.
// Make inserta varios campos sin escapar dentro de correos HTML.
const RE_ETIQUETA = /<\s*[a-zA-Z!\/?]/;

function fallo(motivo, campo) { return { ok: false, motivo, campo }; }
const esTexto = v => typeof v === 'string';
const exacto = (obj, claves) => {
  const k = Object.keys(obj);
  return k.length === claves.length && claves.every(c => Object.prototype.hasOwnProperty.call(obj, c));
};
const esObjeto = v => v !== null && typeof v === 'object' && !Array.isArray(v);

function lista(arr) {
  if (arr.length <= 1) return arr.join('');
  return arr.slice(0, -1).join(', ') + ' y ' + arr[arr.length - 1];
}

/**
 * Únicas reglas que el modo «observar» (INTAKE_VALIDACION=observar) puede flexibilizar: valores fuera de
 * catálogo y datos incoherentes entre sí. Todo lo demás se aplica siempre: estructura, campos permitidos,
 * tipo de dato, caracteres de control, HTML, longitudes, formatos, fechas, consentimiento y el contenido
 * seguro del pre-diagnóstico. Excepciones estrictas aun siendo de catálogo o coherencia:
 *   - Tipo y TipoPersona (definen la estructura esperada);
 *   - AceptaFinalidadesSecundarias y el bloque «privacidad» del pre-diagnóstico (consentimiento).
 */
export const MOTIVOS_FLEXIBLES = Object.freeze(['fuera_de_catalogo', 'incoherente']);

/**
 * Valida el objeto { cliente, prediagnosticoJSON } tal como lo produce buildPayload().
 * Con `flexibles`, un fallo de esos motivos se ANOTA y la validación CONTINÚA con todas las demás reglas,
 * de modo que una excepción nunca impide revisar el resto del registro.
 * @param {object} datos
 * @param {{ ahora?: number, flexibles?: string[] }} opciones
 * @returns {{ok:true, observaciones?: {motivo:string, campo:string}[]} | {ok:false, motivo:string, campo?:string}}
 */
export function validarRegistro(datos, { ahora = Date.now(), flexibles = [] } = {}) {
  const permitidas = new Set(flexibles.filter(m => MOTIVOS_FLEXIBLES.includes(m)));
  const observaciones = [];
  // Devuelve null si el fallo es flexible (queda anotado) o el fallo si es estricto.
  const blando = (motivo, campo) => {
    if (permitidas.has(motivo)) { observaciones.push({ motivo, campo }); return null; }
    return fallo(motivo, campo);
  };
  let r;

  if (!esObjeto(datos) || !(exacto(datos, ['cliente', 'prediagnosticoJSON']) || exacto(datos, ['cliente', 'prediagnosticoJSON', 'cuestionarioActividad']))) return fallo('estructura');
  const c = datos.cliente;
  if (!esObjeto(c)) return fallo('estructura', 'cliente');

  // 1. Tipo y forma de organización (estricto: definen la estructura esperada)
  if (!TIPOS.includes(c.Tipo)) return fallo('fuera_de_catalogo', 'Tipo');
  if (!PERSONAS_POR_TIPO[c.Tipo].includes(c.TipoPersona)) return fallo('fuera_de_catalogo', 'TipoPersona');
  const t = c.Tipo, p = c.TipoPersona;

  // 2. Lista cerrada de campos para esta variante
  const esperados = [...COMUNES, ...POR_TIPO[t], ...POR_PERSONA[p]];
  for (const k of Object.keys(c)) if (!esperados.includes(k)) return fallo('campo_no_esperado', k);
  for (const k of esperados) if (!(k in c)) return fallo('campo_faltante', k);

  // 3. Todos son texto, sin caracteres de control, sin etiquetas, dentro del largo máximo
  for (const k of esperados) {
    const v = c[k];
    if (!esTexto(v)) return fallo('tipo_de_dato', k);
    if ((k === 'Comentarios' ? RE_CONTROL : RE_CONTROL_LINEA).test(v)) return fallo('caracteres_no_permitidos', k);
    if (RE_ETIQUETA.test(v)) return fallo('caracteres_no_permitidos', k);
    if (LARGO[k] && v.length > LARGO[k]) return fallo('demasiado_largo', k);
    if (v !== v.trim()) return fallo('formato', k); // el formulario siempre recorta espacios
    if (!OPCIONALES.has(k) && !DERIVADOS.has(k) && v === '') return fallo('campo_vacio', k);
  }

  // 4. Formatos
  if (!RE_RFC.test(c.RFC)) return fallo('formato', 'RFC');
  if (!RE_EMAIL.test(c.Email)) return fallo('formato', 'Email');
  if (p === 'PM' && !RE_EMAIL.test(c.EmailRC)) return fallo('formato', 'EmailRC');
  if (p === 'PF' && c.EmailEncargado && !RE_EMAIL.test(c.EmailEncargado)) return fallo('formato', 'EmailEncargado');
  if (!RE_FECHA.test(c.FechaRegistro)) return fallo('formato', 'FechaRegistro');
  const fecha = Date.parse(c.FechaRegistro);
  if (!Number.isFinite(fecha) || Math.abs(fecha - ahora) > 48 * 3600 * 1000) return fallo('fecha_fuera_de_rango', 'FechaRegistro');
  if (!RE_VERSION.test(c.VersionAvisoPrivacidad)) return fallo('formato', 'VersionAvisoPrivacidad');

  // 5. Consentimiento: sin aceptación expresa no se procesa nada
  if (c.AceptaAvisoPrivacidad !== 'Sí') return fallo('sin_consentimiento', 'AceptaAvisoPrivacidad');

  // 6. Catálogos cerrados (la respuesta sobre finalidades secundarias es consentimiento: siempre estricta)
  for (const k of Object.keys(CAT)) {
    if (!(k in c) || CAT[k].includes(c[k])) continue;
    if (k === 'AceptaFinalidadesSecundarias') return fallo('fuera_de_catalogo', k);
    if ((r = blando('fuera_de_catalogo', k))) return r;
  }

  // 7. Coherencia de los datos que dependen del tipo
  if (t === 'actividades') {
    const ids = c.Fracciones.split('|');
    const seleccion = ACTIVIDADES.filter(a => ids.includes(a.id));
    if (!seleccion.length || seleccion.map(a => a.id).join('|') !== c.Fracciones || seleccion.map(a => a.corto).join('; ') !== c.Actividades) return fallo('incoherente', 'Fracciones');
    if (ids.some(id => ['XII-A', 'XII-B'].includes(id)) && p !== 'PF') return fallo('incoherente', 'TipoPersona');
  } else if (t === 'inmobiliaria') {
    const sel = c.Actividades.split(', ');
    const enOrden = ACTIVIDADES_INMOBILIARIA.filter(a => sel.includes(a));
    if (!c.Actividades || enOrden.join(', ') !== c.Actividades) { if ((r = blando('incoherente', 'Actividades'))) return r; }
  } else {
    const mapa = INCISOS_TEXTO[t];
    const universo = Object.keys(mapa);
    const letras = c.Incisos === '' ? [] : c.Incisos.split(',');
    const canonicas = universo.filter(l => letras.includes(l));
    if (canonicas.join(',') !== c.Incisos) { if ((r = blando('incoherente', 'Incisos'))) return r; }
    const texto = letras.map(l => mapa[l]).join('; ');
    if (c.IncisosTexto !== texto) { if ((r = blando('incoherente', 'IncisosTexto'))) return r; }
    const excl = universo.filter(l => !letras.includes(l)).map(l => l + ')');
    if (c.IncisosNoPrestados !== (excl.length ? lista(excl) : 'Ninguno')) { if ((r = blando('incoherente', 'IncisosNoPrestados'))) return r; }
    if (t === 'profesionistas') {
      if (c.Actividades !== c.Profesion) { if ((r = blando('incoherente', 'Actividades'))) return r; }
    } else if (c.Actividades !== (texto || ACTIVIDADES_NINGUNO[t])) {
      if ((r = blando('incoherente', 'Actividades'))) return r;
    }
  }
  if (p === 'PF' && c.RepresentantePLD !== c.NombreRepresentanteLegal) { if ((r = blando('incoherente', 'RepresentantePLD'))) return r; }

  if ('cuestionarioActividad' in datos && !validarCuestionario(c, datos.cuestionarioActividad)) return fallo('cuestionario_invalido', 'cuestionarioActividad');
  if (t === 'actividades' && !('cuestionarioActividad' in datos)) return fallo('campo_faltante', 'cuestionarioActividad');

  // 8. Pre-diagnóstico: SIEMPRE se valida completo, aunque antes hubiera observaciones
  if ((r = validarPrediagnostico(datos.prediagnosticoJSON, c, blando))) return r;
  return observaciones.length ? { ok: true, observaciones } : { ok: true };
}

const LARGO_HOJA_PD = 600; // el valor más largo del pre-diagnóstico es «Actividades» (600)

function validarPrediagnostico(texto, c, blando) {
  const k = 'prediagnosticoJSON';
  let r;
  // Estructura y contenido seguro: siempre estrictos.
  if (!esTexto(texto)) return fallo('tipo_de_dato', k);
  if (Buffer.byteLength(texto, 'utf8') > LIMITES.prediagnosticoBytes) return fallo('demasiado_largo', k);
  let pd;
  try { pd = JSON.parse(texto); } catch { return fallo('json_invalido', k); }
  // Debe ser exactamente lo que produce JSON.stringify (sin espacios extra ni claves duplicadas).
  if (JSON.stringify(pd) !== texto) return fallo('formato', k);
  if (!esObjeto(pd) || !exacto(pd, ['cliente', 'perfil', 'privacidad', 'respuestas'])) return fallo('estructura', k);

  const { cliente, perfil, privacidad, respuestas } = pd;
  const CLAVES_CLIENTE = ['La_Empresa', 'RFC', 'Tipo', 'TipoPersona', 'NombreRepresentanteLegal', 'Email', 'Actividades'];
  const CLAVES_PERFIL = ['operacionesMes', 'montoPromedio', 'efectivo', 'extranjeros', 'verificacion', 'historial'];
  const CLAVES_PRIV = ['acepta', 'secundarias', 'version', 'fecha'];
  const CLAVES_RESP = ['reg', 'rep', 'man', 'ebr', 'kyc', 'bc', 'cons', 'avi', 'a24', 'cap', 'mon', 'aud'];
  if (!esObjeto(cliente) || !exacto(cliente, CLAVES_CLIENTE)) return fallo('estructura', k + '.cliente');
  if (!esObjeto(perfil) || !exacto(perfil, CLAVES_PERFIL)) return fallo('estructura', k + '.perfil');
  if (!esObjeto(privacidad) || !exacto(privacidad, CLAVES_PRIV)) return fallo('estructura', k + '.privacidad');
  if (!esObjeto(respuestas) || !exacto(respuestas, CLAVES_RESP)) return fallo('estructura', k + '.respuestas');

  // Cada valor del pre-diagnóstico es texto acotado, sin caracteres de control ni etiquetas,
  // independientemente de que luego coincida con «cliente» (protege el modo «observar»).
  for (const [bloque, obj] of Object.entries(pd)) {
    for (const [campo, v] of Object.entries(obj)) {
      const nombre = k + '.' + bloque + '.' + campo;
      if (!esTexto(v)) return fallo('tipo_de_dato', nombre);
      if (RE_CONTROL_LINEA.test(v) || RE_ETIQUETA.test(v)) return fallo('caracteres_no_permitidos', nombre);
      if (v.length > LARGO_HOJA_PD) return fallo('demasiado_largo', nombre);
    }
  }

  // Coherencia y catálogos: flexibles en modo «observar».
  for (const x of CLAVES_CLIENTE) if (cliente[x] !== c[x]) { if ((r = blando('incoherente', k + '.cliente.' + x))) return r; }
  if (perfil.operacionesMes !== c.NumOperacionesMes) { if ((r = blando('incoherente', k + '.perfil.operacionesMes'))) return r; }
  if (perfil.montoPromedio !== c.MontoPromedio) { if ((r = blando('incoherente', k + '.perfil.montoPromedio'))) return r; }
  if (perfil.historial !== c.HistorialIncumplimiento) { if ((r = blando('incoherente', k + '.perfil.historial'))) return r; }
  if (!['0', '1', '2'].includes(perfil.efectivo)) { if ((r = blando('fuera_de_catalogo', k + '.perfil.efectivo'))) return r; }
  if (!['no', 'si', 'ns'].includes(perfil.extranjeros)) { if ((r = blando('fuera_de_catalogo', k + '.perfil.extranjeros'))) return r; }
  if (!['no', 'si', 'ns'].includes(perfil.verificacion)) { if ((r = blando('fuera_de_catalogo', k + '.perfil.verificacion'))) return r; }

  // Consentimiento en el pre-diagnóstico: siempre estricto.
  if (privacidad.acepta !== c.AceptaAvisoPrivacidad || privacidad.secundarias !== c.AceptaFinalidadesSecundarias ||
      privacidad.version !== c.VersionAvisoPrivacidad || privacidad.fecha !== c.FechaRegistro) {
    return fallo('incoherente', k + '.privacidad');
  }

  const reg = c.EstaRegistradoSPPLD.startsWith('Sí') ? 'si' : c.EstaRegistradoSPPLD.startsWith('No,') ? 'no' : 'ns';
  if (respuestas.reg !== reg) { if ((r = blando('incoherente', k + '.respuestas.reg'))) return r; }
  if (!['si', 'no'].includes(respuestas.rep)) { if ((r = blando('fuera_de_catalogo', k + '.respuestas.rep'))) return r; }
  if (c.TipoPersona === 'PM' && respuestas.rep !== (c.TieneRC.startsWith('Sí') ? 'si' : 'no')) {
    if ((r = blando('incoherente', k + '.respuestas.rep'))) return r;
  }
  for (const x of CLAVES_RESP.slice(2)) {
    if (!RESPUESTA_PD.includes(respuestas[x])) { if ((r = blando('fuera_de_catalogo', k + '.respuestas.' + x))) return r; }
  }
  return null;
}

