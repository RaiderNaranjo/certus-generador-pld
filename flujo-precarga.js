const TEMAS = { reg: 'Registro en el SPPLD', rep: 'Responsable de cumplimiento', man: 'Manual de políticas', kyc: 'Identificación de clientes', bc: 'Beneficiario controlador', ebr: 'Evaluación de riesgos', avi: 'Avisos', a24: 'Avisos por sospecha', cons: 'Conservación documental', cap: 'Capacitación', mon: 'Monitoreo', aud: 'Auditoría' };
const RESPUESTAS = {si:'Sí',par:'Parcialmente',no:'No',ns:'No sé'};
const MAPA = { reg: 'G01', rep: 'G02', man: 'G03', kyc: 'G04', bc: 'G05', ebr: 'G06', avi: 'G08', a24: 'G10', cons: 'G12', cap: 'G13', mon: 'G14', aud: 'G15' };
function fracciones(c) {
  if (c.Tipo === 'actividades') return c.Fracciones.split('|');
  if (c.Tipo === 'notarial') return c.Incisos ? ['XII-A'] : [];
  if (c.Tipo === 'corredores') return c.Incisos ? ['XII-B'] : [];
  if (c.Tipo === 'profesionistas') return c.Incisos ? ['XI'] : [];
  if (c.Tipo === 'inmobiliaria') {
    const a = c.Actividades.split(', ');
    return [...(a.some(x => !['Arrendamiento de inmuebles','Recepción de recursos para desarrollo inmobiliario'].includes(x)) ? ['V'] : []), ...(a.includes('Recepción de recursos para desarrollo inmobiliario') ? ['V Bis'] : []), ...(a.includes('Arrendamiento de inmuebles') ? ['XV'] : [])];
  }
  throw new Error('Actividad no admitida');
}
function precargar(registro, folio, ahora = new Date()) {
  const c = registro.cliente, pd = JSON.parse(registro.prediagnosticoJSON);
  const obs = {};
  for (const [id, valor] of Object.entries(pd.respuestas)) {
    if (id === 'rep' && c.TipoPersona === 'PF') continue;
    if (MAPA[id]) obs[MAPA[id]] = `Declaración del cliente en Intake (${c.FechaRegistro}): ${TEMAS[id]}: ${RESPUESTAS[valor] || valor}. Pendiente de revisión documental; no constituye evidencia de cumplimiento.`;
  }
  return {
    cliente: { razon: c.La_Empresa, rfc: c.RFC, tipo: c.TipoPersona, destinatario: c.NombreRepresentanteLegal,
      cargo: '', ciudad: c.Ciudad, correo: c.Email, tel: c.TelefonoRL, domicilio: c.Domicilio,
      fecha: ahora.toLocaleDateString('en-CA', {timeZone:'America/Mexico_City'}), evaluador: 'Lic. José Luis Naranjo Bobadilla', folio },
    fracs: fracciones(c), sujecion: {}, status: {}, obs,
    art55: { previo: 'nd', verificacion: 'nd' }, firmaAlfredo: false,
    juridicoVersion:'J1-2026-12-21', contexto:{periodoInicio:'',periodoFin:'',inicioOperaciones:'',fechaAlta:'',validacion:'',soporteValidacion:''},
    origenIntake: { version: 1, folio, recibido: ahora.toISOString(), estado: 'Declaraciones pendientes de validar',
      cliente: c, perfil: pd.perfil, respuestas: pd.respuestas, cuestionarioActividad: registro.cuestionarioActividad || null, privacidad: pd.privacidad,
      advertencias: c.Tipo === 'inmobiliaria' ? ['Confirmar en sesión la recepción de recursos para desarrollo (V Bis); no se infiere del giro.'] : [] }
  };
}
module.exports = { precargar, fracciones };
