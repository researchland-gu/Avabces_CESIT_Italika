# AVANCES CESIT — Operación web
Researchland | ITALIKA — by Noel Guerrero

## Alcance de esta entrega
La aplicación abre directamente el flujo de trabajo operativo desde la liga existente de Posit Connect Cloud. No hay entorno de demostración, selector de escenarios, datos de ejemplo, ni formulario de subida al servidor. La portada Shiny redirige automáticamente a la interfaz estática dentro del mismo dominio. El motor validado de reportes se ejecuta en el navegador, en un Web Worker con Pyodide 0.28.3 (Python 3.13.2), openpyxl 3.1.5 y et_xmlfile 2.0.0. El runtime se incluye completo en este paquete: no necesita un CDN ni paquetes externos al usar la aplicación. El operador puede mantener Internet conectado.

El plan Free **mantiene pública la liga** y el repositorio; no añade autenticación, roles, control de acceso corporativo ni auditoría central. Se ha autorizado, según confirmación del responsable comunicada por el usuario, el procesamiento local sin envío de bases a la nube. No guardar datos, credenciales o metas de negocio en el repositorio. La organización debe aprobar la revisión concreta publicada y sus condiciones de uso; la privacidad no es equivalente a un servidor privado.

La interfaz separada no incluye Shiny JS, formularios de envío, telemetría o handlers de subida de Excel. Solo se descargan archivos públicos del programa al preparar el motor. El trabajador deshabilita APIs de red comunes después de su inicialización. En las pruebas de navegador conectado no se observaron solicitudes HTTP durante el procesamiento ni descarga. No es una auditoría integral de seguridad: usar equipos y navegadores autorizados y controlar las revisiones publicadas. La memoria del navegador no garantiza borrado seguro. Los resultados guardados en el equipo pueden sincronizarse por configuraciones ajenas a CESIT.

## Actualización del contenido existente — no crear otra liga
1. Descarga y descomprime el ZIP de la aplicación.
2. Abre el repositorio existente de GitHub. En la rama **main**, selecciona **Add file → Upload files**.
3. Arrastra el **contenido interior** de la carpeta `Avances_CESIT_Operacion_Web` (no el ZIP exterior), conservando estructura y sobrescribiendo las versiones anteriores.
4. Comprueba que se cargaron `app.py`, `requirements.txt`, `motor/`, `www/` y especialmente ambos ZIP **internos**: `www/local/motor_local.zip` y `www/local/runtime/python_stdlib.zip`, además de `www/local/runtime/pyodide.asm.wasm`. No descomprimas esos archivos internos. Cada archivo es menor de 25 MB.
5. Haz **Commit changes**, mensaje sugerido: `Avances CESIT - operacion web local`. Los archivos antiguos de la demo en GitHub no son usados por la nueva aplicación y pueden quedarse sin afectar su ejecución. No agregues bases reales al repositorio.
6. En la administración de la **misma aplicación** de Posit Connect Cloud, pulsa **Republish**. Mantén Shiny, repositorio existente, main, archivo app.py, Python 3.13. No cambies la URL, plan ni visibilidad.
7. Abre la liga que compartes con los operadores. Debe aparecer directamente «Preparar corte en este equipo». El motor se inicializa solo; selecciona Excel cuando indique MOTOR LOCAL LISTO. Si no se carga, revisa el despliegue y que los archivos del runtime estén presentes, no trabajes con una versión incompleta.

## Operación semanal
- Selecciona una BDD con estatus, BDD de entrevistas, COD BDD IPN, consolidado Dashboard histórico, y base de clientes con BASE ACTUALIZADA. Conserva los nombres originales; no uses el consolidado formulado ni uno posterior.
- Las tres bases se identifican por mes, ola, semana en el nombre, y año conforme a nombre/fechacap. El corte es acumulado; si el consolidado contiene FUNICO del mes que faltan en el acumulado, el motor detiene la generación.
- Pulsa **Detectar corte** para ver el periodo (opcional); **Generar corte completo** hace la validación y detecta nuevamente.
- Captura las metas mensuales ITALIKA, HERO, BENELLI y MORBIDELLI si quieres que aparezcan en Reporte General. Las cuatro o ninguna; si quedan vacías, no se inventan metas. La herramienta no almacena metas en el servidor.
- Descarga el ZIP (incluye únicamente los Excel). Conserva el nombre con fecha y hora para distinguir ejecuciones. El navegador gestiona la carpeta de descarga; respeta los cortes anteriores. El histórico original no se modifica ni se sustituye automáticamente. **Usa el nuevo Consolidado Dashboard del corte anterior siguiente semana**.
- Si falta C.P., no se genera Mapa ITALIKA, quedan cuatro reportes y se indica el motivo. Los cruces de C.P. conservan primera coincidencia tipo BUSCARV. Pilar_2 conserva las filas históricas y clasifica solo filas nuevas.
- La BDD codificada es vista previa; Carga Portal se genera como archivo; **no hay envíos reales ni se carga ningún portal externo**.
- Cerrar la pestaña o Limpiar/cancelar termina el worker; los resultados descargados permanecen en tu equipo.

## Restricciones técnicas
- Solo XLSX no cifrados ni macros. Por protección y compatibilidad no admite objetos incrustados, ActiveX, vínculos externos o XML DTD/ENTITY. Si un Excel corporativo los contiene, utiliza una copia autorizada que no tenga esos componentes o conserva el motor de escritorio.
- Límites conservadores: 96 MiB por libro, 200 MiB comprimidos en total, 1 GiB agregado descomprimido y 512 MiB por parte. La duración depende de RAM, estructura y navegador. Recomendado Chrome/Edge actualizado en equipo corporativo.
- Cálculo ejecutado dentro del navegador; la primera carga descarga unos 12 MiB de código público desde la propia liga. Al preparar no se leen archivos del usuario.
- No hay cuentas ni almacenamiento central, ni programación automática fuera de una sesión abierta. Esas funciones requieren infraestructura autorizada. El plan Free no hace privada la liga.
- Se verificaron la aplicación y descargas en Chromium local mediante Shiny 1.10.1; falta republicar y revisar la URL real de Posit. La prueba de volumen con histórico sintético no sustituye una comprobación de los libros reales de la organización.
- Las dependencias y procedencia del runtime están en `www/local/runtime/`; el paquete del motor incluye las licencias de openpyxl y et_xmlfile.
