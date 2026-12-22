# Integración J1 del intake, PDF y plataforma · 21-12-2026

Estado: integración de desarrollo comprobada. PR en borrador; sin merge ni despliegue productivo. Se conserva el artefacto original de Claude y las dos vistas privadas anteriores.

## Resultado

Se obtuvo acceso al artefacto confirmado https://claude.ai/artifact/8VHz7NoLc6KxUbhspgD7Ky y se exportó su HTML mediante su control nativo, sin modificarlo ni copiar registros de clientes. La copia aislada conserva su interfaz y modelo de sujetos/diagnósticos; incorpora el D4 jurídico J1 aprobado. Su almacenamiento es local al navegador y separado: no es la base compartida de Claude ni una nueva autorización de producción.

Vista privada de revisión: https://certus-plataforma-integrada-j1.singlecoast129.chatgpt.site

Flujo: llenar intake de prueba → descargar PDF → abrir D4 dentro de la plataforma → guardar observaciones → volver al cliente. Se admiten importación JSON y reapertura por folio. El mismo folio conserva revisión previa; solicitudes nuevas pueden compartir cliente por RFC. Un RFC incompatible no sobrescribe el expediente. Históricos anteriores permanecen en lectura, sin recalcularlos ni sustituirlos.

Catálogo aprobado: XII-C presente; V, V Bis, XI, XII-A y XII-B fuera de otras actividades. Las entradas especializadas se conservan. El intake precarga identidad, contacto, actividades, originales y declaraciones; no asigna C/P/N ni acredita cumplimiento. Artículo 55 desconocido por defecto; contexto de evaluación pendiente. No hay suma automática de multas.

## Arquitectura de desarrollo

El servidor `servidor-flujo-pruebas.js` solo escucha loopback. Mantiene POST `/api/flujo` y GET `/api/flujo/:id/pdf`, `/api/flujo/:id/diagnostico`. La salida `diagnosticoUrl` abre `/plataforma/?expediente=:id`; `d4DirectoUrl` conserva el acceso directo `/diagnostico/?expediente=:id`.

`.herramientas/plataforma/` contiene la interfaz exportada saneada, adaptador local de almacenamiento, contrato J1 y puente con el D4. El SDK de desarrollo impide acceso a Make/MCP. Las actividades generales no obtienen una metodología EBR ni plantillas ficticias: quedan pendientes de su desarrollo sectorial.

No se cambian server.js, Procfile, scripts productivos, configuración Netlify ni Make. La vista privada usa datos sintéticos y persistencia de navegador; la activación de autenticación/base compartida y transporte productivo queda pendiente de un cambio de liberación expresamente autorizado.

## Verificación

- 84 pruebas de formulario/validación/transporte/flujo/paridad aprobadas.
- 139 comprobaciones jurídicas J1 aprobadas, con control negativo de seis defectos originales.
- 41 casos HTTP entre ambos repositorios aprobados: PDF real, precarga y carga de plataforma. Incluyen rutas especializadas, otras actividades/persona y multiactividad.
- 35 comprobaciones nuevas de plataforma aprobadas: contrato, 20 perfiles, duplicados, separación, persistencia, históricos, rechazo de identificadores incompatibles y ausencia de MCP.
- Navegador: intake sintético XIII + XVI, PDF de cuatro páginas descargado, D4 incrustado con precarga, observación guardada y conservada tras recargar; diagnóstico visible en el cliente.

## Doble filtro jurídico e impacto documental

Verificados: congruencia del contrato/salidas con J1, conservación de declaraciones, sujeción por hecho/fecha y bloqueo de emisión sin revisión. Se conserva la revisión jurídica del 21-12-2026, sus reservas y pruebas. No se atribuye valor probatorio a declaraciones ni se afirman hechos de clientes reales.

Observaciones de la interfaz heredada, corregidas únicamente en la copia: el criterio de participación de BC exige derechos de voto sobre más del 25%, no 25% o más; se explicita que no sustituye los demás supuestos. Se elimina la afirmación absoluta de inexistencia de lista oficial PEP y se exige verificar mecanismo/calendario aplicable. Fuente BC: LFPIORPI art. 3-III, texto oficial Cámara de Diputados, última reforma 16-07-2025; verificación 21-12-2026: https://www.diputados.gob.mx/LeyesBiblio/pdf/LFPIORPI.pdf . La disponibilidad operativa de una lista PEP no se presenta como verificada.

Impacto: D4/D0 y ayudas KYC/BC/PEP; concordancia editorial pendiente con D3 y D5–D13. No se editaron plantillas ni se enviaron mensajes a terceros. KYC/EBR heredados no han recibido una nueva auditoría integral; esta entrega no autoriza su uso ampliado ni declara lista la operación productiva.

Conclusión: confianza alta en el recorrido y persistencia sintéticos probados. Preparado para revisión de la copia integrada. Pendiente: decidir liberación y preparar integración del almacenamiento/autenticación compartidos antes de cualquier uso real. PR de sitio #21 y generador #15 permanecen borrador, sin fusión.


## Preparación adicional de persistencia

Modo optativo `CERTUS_PERSISTENCIA_PRUEBAS=servidor`: guarda intake, PDF y D4 en servidor local independiente del navegador, con revisión y bitácora. La vista privada publicada sigue usando su versión anterior. Consulte `PERSISTENCIA_SERVIDOR_J1.md` (en el sitio, `.herramientas/plataforma/`) para pruebas, ejecución y condiciones pendientes de alojamiento/acceso remoto. Sin despliegue ni cambio productivo.
