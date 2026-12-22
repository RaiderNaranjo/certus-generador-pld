# Guardado de intake y D4 en servidor · preparación aislada

21-12-2026 · Estado: preparado y probado en servidor local de desarrollo. No habilitado en la vista privada anterior, Claude compartido, Netlify ni Railway. Sin Make/correos/producción.

## Qué ya hace

El servidor recibe el intake validado, conserva su registro y PDF, y crea en una transacción de plataforma la solicitud, el cliente por RFC y el diagnóstico J1. Abrir el D4 recupera ese registro; guardar observaciones confirma la escritura del servidor. Las respuestas originales no se sustituyen por evaluación del consultor.

Los documentos residen en `.plataforma/plataforma-j1.json` dentro de CERTUS_DATOS_PRUEBAS; PDF y registro original siguen en su carpeta de expediente. El archivo se escribe mediante temporal, sincronización y reemplazo atómico. Los datos persisten al cerrar los navegadores y reiniciar el servidor. Un fallo entre crear los archivos del intake y registrar la plataforma se recupera reenviando el mismo identificador: no se declara éxito antes de ambas operaciones, ni se duplica o borra un D4 revisado.

Cada documento tiene revisión numérica. Una escritura desactualizada recibe 409 y no sobrescribe. Conserve el borrador local antes de volver a abrir para conciliar manualmente los cambios: no hay combinación automática. La declaración original, identidad y vínculo de un D4 recibido no pueden reemplazarse mediante la API. Una bitácora registra actor local, fecha, ruta, acción y revisión sin copiar el contenido sensible.

El navegador solo conserva un borrador de trabajo del editor y preferencias. La fuente persistente es el servidor. No se migran automáticamente los datos ya guardados en el navegador: importarlos requerirá una operación explícita de desarrollo con revisión.

## Ejecución de prueba

Con ambos repositorios como carpetas hermanas, desde `certus-generador-pld`:

```bash
CERTUS_PERSISTENCIA_PRUEBAS=servidor CERTUS_SITIO_PRUEBAS=../certus-sitio CERTUS_DATOS_PRUEBAS=.datos-plataforma-servidor PUERTO_PRUEBAS=4319 node servidor-flujo-pruebas.js
```

Abrir `http://127.0.0.1:4319/intake/`; tras enviar, descargar PDF y abrir diagnóstico. La plataforma también está en `/plataforma/`. Probar otra sesión de navegador en ese mismo servidor: verá los registros guardados. El mensaje «Guardado confirmado en servidor de desarrollo» aparece tras la respuesta de escritura. «Guardando cambios…», error o conflicto no significan guardado confirmado.

El modo por defecto continúa siendo navegador para no cambiar la vista existente. No copiar el adaptador de servidor a un alojamiento estático: requiere sus endpoints. El servidor solo escucha 127.0.0.1, verifica Host/Origin y bloquea llamadas de otro origen. El adaptador no admite eliminaciones y no concede acceso a Make/MCP. Las rutas permiten documentos sujetos/diagnósticos/solicitudes/config; no activan una nueva operación EBR.

Prueba reproducible, desde el sitio: `node pruebas/persistencia-servidor-j1.mjs`. Datos sintéticos temporales y eliminados al terminar. Comprueba recepción, PDF, declaración original, dos sesiones sin datos locales, edición desde la plataforma, conflictos, idempotencia, bitácora, reinicio y restricciones de origen/ruta/revisión.

## Qué falta para un entorno remoto compartido

1. Habilitar un servidor de desarrollo privado con almacenamiento durable y respaldo/restauración. Este almacén es de un solo proceso: no sirve para réplicas simultáneas ni para una carpeta efímera. Para operación distribuida debe sustituirse por una base transaccional y objetos PDF, conservando el contrato y revisiones.
2. Autenticación y autorización del consultor verificadas en servidor. El actor actual es exclusivamente local de prueba; no representa identidad autenticada ni bitácora probatoria. Separar recepción externa de intake del acceso interno del consultor y de sus expedientes. No ampliar el bind de red de este servidor para hacerlo público.
3. Definir el puente autorizado de la plataforma Claude o alojar la copia bajo el mismo backend. Su SDK interno `claude.use('db')` no acredita que admita escrituras externas desde el intake ni que comparta base entre artefactos. No se usaron credenciales o clientes de producción para inferirlo.
4. Probar desde dispositivos distintos, permisos, recuperación de respaldo y fallos de red en ese entorno. Conservar una aprobación de liberación antes de cambiar enlaces, transporte o servicios productivos.

## Alcance jurídico y de seguridad

Esta preparación no cambia cuestionarios, reglas J1, C/P/N, criterios, multas ni plantillas; conserva las declaraciones como tales. La bitácora técnica no prueba veracidad o cumplimiento. No constituye aprobación del tratamiento de datos reales, aviso de privacidad, retención, medidas de seguridad o encargo con proveedores: esas condiciones deben validarse para el alojamiento finalmente elegido. No hay datos de clientes reales en las pruebas.

Conclusión: persistencia de servidor comprobada en un entorno local aislado. Pendiente la infraestructura y el acceso del entorno remoto compartido; producción y la vista aprobada permanecen intactas.
