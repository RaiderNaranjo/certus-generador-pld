import { ACTIVIDADES } from './actividades.mjs';
export function fraccionesRegistro(c) {
  if (c.Tipo === 'actividades') return c.Fracciones.split('|');
  if (c.Tipo === 'inmobiliaria') {
    const a = c.Actividades.split(', ');
    return [...(a.some(x => !['Arrendamiento de inmuebles','Recepción de recursos para desarrollo inmobiliario'].includes(x)) ? ['V'] : []), ...(a.includes('Recepción de recursos para desarrollo inmobiliario') ? ['V Bis'] : []), ...(a.includes('Arrendamiento de inmuebles') ? ['XV'] : [])];
  }
  return c.Incisos ? [{notarial:'XII-A',corredores:'XII-B',profesionistas:'XI'}[c.Tipo]].filter(Boolean) : [];
}
export function validarCuestionario(c, q) {
  const obj = v => v && typeof v === 'object' && !Array.isArray(v);
  if (!obj(q) || Object.keys(q).sort().join(',') !== 'fracciones,respuestas,version' || q.version !== 1) return false;
  const ids = fraccionesRegistro(c);
  if (!Array.isArray(q.fracciones) || JSON.stringify(q.fracciones) !== JSON.stringify(ids) || !obj(q.respuestas)) return false;
  const preguntas = ACTIVIDADES.filter(a => ids.includes(a.id)).flatMap(a => a.preguntas);
  return Object.keys(q.respuestas).length === preguntas.length && preguntas.every(p => ['si','par','no','ns'].includes(q.respuestas[p.id]));
}
export function paraPDF(q) {
  if (!q) return [];
  return ACTIVIDADES.filter(a => q.fracciones.includes(a.id)).map(a => ({ actividad: a.corto,
    preguntas: a.preguntas.map(p => ({ texto: p.texto, respuesta: q.respuestas[p.id] })) }));
}
