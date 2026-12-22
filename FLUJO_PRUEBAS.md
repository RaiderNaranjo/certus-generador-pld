# Flujo de pruebas: Intake → PDF → diagnóstico

Estado J1: integración preparada en desarrollo; sin merge ni despliegue productivo. Datos sintéticos exclusivamente. Plataforma de Claude confirmada por Dirección; incorporación al artefacto pendiente de acceso a una copia editable.

## Preparar y abrir

1. Descargar las ramas `desarrollo/intake-diagnostico` de `certus-sitio` y `certus-generador-pld`, como carpetas hermanas.
2. En `certus-generador-pld`, ejecutar `npm ci` y `node servidor-flujo-pruebas.js`.
3. Abrir `http://127.0.0.1:4318/`. Entrar al Intake, completar datos y preguntas. Al enviar aparecen enlaces al PDF y al diagnóstico precargado.
4. El panel permite recuperar expedientes. El diagnóstico conserva las ediciones por expediente en el navegador y permite guardar/abrir su JSON.

Si las carpetas no son hermanas, definir `CERTUS_SITIO_PRUEBAS` con la ruta absoluta de `certus-sitio`. `CERTUS_DATOS_PRUEBAS` cambia la carpeta de expedientes sintéticos; `PUERTO_PRUEBAS` cambia el puerto.

El servidor escucha únicamente en 127.0.0.1. No llama a Make, no envía correos, no llama a Railway, no usa Netlify Blobs y no depende de plantillas de actividades. Los expedientes se guardan fuera del sitio estático. La ruta `.herramientas` está bloqueada en Netlify. No publicar este servidor en Internet.

## Comportamiento

- Se conservan las cuatro entradas especializadas. Otras actividades ofrece 15 opciones: excluye V, V Bis, XI, XII-A y XII-B; incluye XII-C. El catálogo del D4 y la compatibilidad del contrato conservan los 20 perfiles.
- Se mantienen las preguntas comunes y se añaden tres preguntas operativas por actividad, con Sí / Parcialmente / No / No sé. Cambiar de actividad conserva las respuestas en memoria pero envía sólo las preguntas activas.
- El PDF conserva el cálculo preliminar existente y añade las declaraciones sectoriales en un anexo, sin asignarles puntuación automática.
- El D4 recibe identificación, contacto, actividades y observaciones declaradas, conservando todas las respuestas originales. No se rellenan calificaciones C/P/N ni montos o habitualidad por inferencia. Los antecedentes del artículo 55 quedan pendientes.
- V Bis sólo se selecciona expresamente; no se infiere de desarrollar o vender inmuebles.
- XII-C requiere determinar individualmente atribuciones y régimen; no se inventan umbrales ni conclusiones sectoriales automáticas.
- Un reintento con el mismo identificador y contenido recupera el expediente creado. Cada expediente tiene su PDF y borrador propios. No se reutiliza el almacenamiento local del D4 original.

## Validación y límites

Ejecutar desde `certus-sitio`:

```sh
cd pruebas
npm install
cd ..
node --test pruebas/flujo.test.mjs pruebas/validacion.test.mjs pruebas/manejador.test.mjs pruebas/observar.test.mjs pruebas/formulario.test.mjs
```

Si el generador no está como carpeta hermana, definir `CERTUS_GENERADOR_PRUEBAS` con su ruta absoluta.

Pruebas: recorridos PF/PM admitidos de cada perfil; PDF real; persistencia; aislamiento; importación del D4; preguntas y consentimiento; rechazo de datos inválidos; compatibilidad con variantes anteriores. Prueba DOM automatizada; no certifica revisión visual en navegador real.

La conexión con producción, distribución por correo y publicación del D4 en una plataforma compartida requieren otra liberación y configurar un entorno con acceso de consultores, almacenamiento e integración del escenario Make. No fusionar estas ramas como si esa integración ya estuviera operativa.

## Revisión jurídica acotada · 21 de diciembre de 2026

**Verificado:** texto del artículo 17 y existencia de V Bis y XII-C/D en el texto vigente de la LFPIORPI de Cámara de Diputados, última reforma publicada 16-07-2025. Fuente: https://www.diputados.gob.mx/LeyesBiblio/pdf/LFPIORPI.pdf

**Interpretación de diseño:** las preguntas sectoriales son un levantamiento operativo de declaraciones, no afirmaciones de que todo cliente está sujeto a las mismas obligaciones. La selección comercial no determina la sujeción jurídica.

**Observación:** el D4 de origen omitía XII-C. Se añadió captura y revisión manual de ese perfil. Las preguntas sectoriales no sustituyen la matriz ni la revisión documental.

**Revisión J1 incorporada:** determinación por subtipos y fechas, reservas de sujeción, controles de emisión y evidencia, correcciones del PDF y eliminación de suma automática de multas. Se mantienen las cuestiones de interpretación y las determinaciones individuales descritas en INTEGRACION_J1.md. La precarga no acredita cumplimiento ni constituye dictamen.

Confianza alta en los casos focalizados. La plataforma compartida y su autorización/almacenamiento permanecen pendientes; no presentar la integración como operativa en producción. Resultados J1: 80 pruebas existentes, 4 de paridad, 139 comprobaciones jurídicas y 41 casos HTTP con PDF real.


## Actualización: plataforma integrada J1

El acceso Claude ya fue obtenido y la copia aislada de su interfaz está integrada en `/plataforma/`. `diagnosticoUrl` abre la plataforma; `d4DirectoUrl` conserva el D4 directo. El artefacto original sigue sin cambios. Consulte INTEGRACION_J1.md para alcance, pruebas y límites de persistencia.


## Preparación adicional de persistencia

Modo optativo `CERTUS_PERSISTENCIA_PRUEBAS=servidor`: guarda intake, PDF y D4 en servidor local independiente del navegador, con revisión y bitácora. La vista privada publicada sigue usando su versión anterior. Consulte `PERSISTENCIA_SERVIDOR_J1.md` (en el sitio, `.herramientas/plataforma/`) para pruebas, ejecución y condiciones pendientes de alojamiento/acceso remoto. Sin despliegue ni cambio productivo.
