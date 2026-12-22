# Integración del flujo aprobado J1 · revisión final de preparación

Fecha de corte: 21 de diciembre de 2026, América/México. Estado: ramas de desarrollo; sin merge, sin despliegue productivo. La vista privada aprobada se conserva sin edición.

## Componentes y contrato

| Componente | Preparación |
|---|---|
| Sitio / intake | Catálogo aprobado: 15 opciones en otras actividades, con XII-C y sin V, V Bis, XI, XII-A ni XII-B. Cuatro entradas especializadas. Consentimiento real y funciones de validación/transporte Netlify conservados. |
| Generador | Motor PDF J1 equivalente al aprobado, envoltorio Node compatible `{resultado,buffer}`. Encabezado con identidad/contacto, anexo sectorial y leyendas correctas de prueba. |
| Precarga | `flujo-precarga.js`: identidad/contacto, originales completos, respuestas y datos sectoriales. `status` vacío, art. 55 desconocido, fecha de México, contexto de evaluación vacío y versión jurídica J1. |
| D4 desarrollo | Copia jurídica aprobada, leída desde `GET /api/flujo/:id/diagnostico`; almacenamiento independiente por expediente. Importación conservadora y bloqueo de emisión. |
| Plataforma Claude | Dirección confirma https://claude.ai/artifact/8VHz7NoLc6KxUbhspgD7Ky. El navegador muestra «Sign in to view this page». Sin acceso a código/copia editable todavía; NO integrada ni modificada. |

El servidor `servidor-flujo-pruebas.js` integra ambos repositorios únicamente en loopback:

- `POST /api/flujo`: valida y genera PDF/expediente de forma idempotente.
- `GET /api/flujo/:id/pdf`: PDF de prueba.
- `GET /api/flujo/:id/diagnostico`: JSON del D4 J1, exportable desde el panel y consumido por el D4 de desarrollo.
- `GET /diagnostico/?expediente=:id`: aplicación D4; no habilitada como página pública de Netlify.

No se cambian `server.js`, `Procfile`, scripts de inicio, escenario Make, Netlify Blobs ni configuración de despliegue. El HTML del intake mantiene sus endpoints y constancia de consentimiento; el servidor local sustituye el transporte solo al servirlo en desarrollo. No basta fusionar estos PR para conectar la plataforma Claude.

## Verificación efectuada

- 80 pruebas existentes de formulario, validación, manejador, simulación y flujo: aprobadas.
- 4 pruebas adicionales de catálogo, consentimiento, PDF/contrato de salida y fecha/precarga: aprobadas.
- 139 comprobaciones jurídicas sobre el D4 integrado: aprobadas, incluido control negativo de seis defectos originales.
- 41 casos entre ambos repositorios por HTTP real: PDF real, datos básicos y complementarios, respuestas originales, actividades, bloqueo y matriz sin calificar. Nueve rutas especializadas, treinta combinaciones de otras actividades/persona y dos casos multiactividad.
- Verificación de bytes: entradas y configuración de servicios productivos conservados. No se efectuaron llamadas a Make, envíos de correo ni publicación productiva.

Los casos heredados de las cinco fracciones ya retiradas de otras actividades se prueban como compatibilidad del contrato anterior, no como opciones que siga mostrando la interfaz. Las entradas visibles actuales se comprueban además en los 41 casos.

## Revisión jurídica e impacto documental

Se conserva la versión J1 revisada: sujeción por hecho/fecha, recomendaciones separadas de infracciones, periodos transitorios y anuales, reserva penal, documentos de BC y art. 55 con antecedentes pendientes. No hay suma económica de multas. Las respuestas siguen siendo declaraciones.

Doble filtro: congruencia del contrato y de las salidas con J1; pruebas de regresión contra los casos jurídicos y fuentes oficiales de la revisión del 21-12-2026. Esta integración no incorpora criterios jurídicos nuevos. Reservas: remisión de 53-III, requisitos individuales de 55, atribuciones/localidad notarial, medidas FT concretas y regímenes históricos. No se afirman hechos de clientes reales.

Ficha de impacto para revisión editorial: D4/D0; por concordancia D3, D5–D13 en registro, manual, EBR, KYC/BC, PEP, avisos, conservación, capacitación y auditoría. No se editaron plantillas ni se enviaron comunicaciones a terceros.

## Pendientes concretos de la plataforma

1. Acceder al artefacto confirmado y obtener su código o una copia editable de desarrollo, conservando la publicación actual.
2. Identificar el modelo real de clientes, solicitudes, D4/D0 y persistencia. Adaptar el JSON existente al modelo comprobado; no inventar nombres de campos ni rutas de la plataforma.
3. Incorporar a esa copia el importador y las reglas J1. Comprobar permisos, separación de clientes, duplicados, persistencia y conservación de observaciones/calificaciones previas.
4. Probar el recorrido de extremo a extremo dentro de esa plataforma. Revisar acceso y almacenamiento de datos reales antes de cualquier activación compartida.
5. Presentar resultado final para decisión de liberación. No hacer merge ni desplegar por esta preparación.

**Conclusión:** preparación y revisión de repositorios comprobadas; integración en el artefacto pendiente de acceso. Confianza alta en la parte probada; no se declara completado el flujo productivo o la integración de la plataforma. Los PR permanecen borrador y no deben fusionarse por separado como si la cadena ya estuviera habilitada.
