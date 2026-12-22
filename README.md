# Avances CESIT — Fase 4, beta local en navegador
**Researchland | ITALIKA — by Noel Guerrero**

## Alcance
Misma aplicación pública Shiny para Python (Posit Connect Cloud Free), con su flujo de demostración sin cambios. El botón **Procesamiento en este equipo (beta)** abre una página estática separada, con controles HTML nativos para cinco archivos. No usa `ui.input_file`, no hay un endpoint de carga de libros, no envía archivos ni respuestas a Shiny. El motor original de v1.8.2 se ejecuta dentro de un Web Worker con Pyodide 0.28.3 (Python en WebAssembly), openpyxl 3.1.5 y et_xmlfile 2.0.0. Se utiliza memoria virtual MEMFS; no se utiliza almacenamiento persistente del navegador.

**No es un sitio privado ni dispone de autenticación.** Free no permite desactivar el acceso público y el código es público; sirve únicamente para validar el procesamiento local con información ficticia. No utilices datos reales hasta verificar el funcionamiento de la versión desplegada, la ausencia de tráfico de archivos (con TI) y la autorización corporativa. No se modifica la liga ni se contrata ningún servicio. No se realizan envíos reales. No subir archivos reales o configuraciones privadas al repositorio.

## Actualizar la misma liga (GitHub / Posit)
1. Descomprime este paquete. Verifica que sus archivos estén dentro de la carpeta del proyecto.
2. En el repositorio que alimenta tu Posit, conserva la rama `main`. Usa **Add file → Upload files**. Arrastra el **contenido** del directorio de este paquete, no el ZIP ni el directorio exterior. Conserva las subcarpetas. Se actualizará `app.py`; el nuevo directorio `www/local` contiene la página, sus scripts y `motor_local.zip` (paquete de código y dependencias, indispensable; no se descomprime). El motor incluye el adaptador nuevo y la plantilla pública de demostración, no metas reales anteriores.
3. Revisa los archivos antes del commit y escribe `Fase 4 - beta de procesamiento en navegador`. Asegúrate de que `www/local/motor_local.zip` sí se encuentre en GitHub (exceptuado en .gitignore). No agregues las bases ficticias o reales al repositorio.
4. En Posit Connect Cloud abre **la aplicación existente**, no crees una nueva. Desde la administración, revisa la fuente/versión y publica de nuevo desde la última revisión de main. Mantén Shiny, `app.py`, Python 3.13 y requirements.txt. Si usas publicación automática al hacer push, espera al despliegue. Confirma el enlace de acceso de la aplicación existente.
5. Abre la misma liga y verifica que la demo continúe funcionando. Pulsa **Procesamiento en este equipo (beta)**.

## Prueba del nuevo modo
- En Chrome/Edge actualizado, pulsa **Preparar motor**. Este paso descarga el runtime público Pyodide de una URL CDN versionada y el paquete local del repositorio. No se habilita la selección de archivos hasta que inicializa.
- Una vez preparado, puedes **desconectar la red o poner el navegador sin conexión** antes de seleccionar Excel; no cierres ni recargues esa pestaña. Es una forma adicional de verificar que la operación no necesita servidor. Si la conexión se restablece, la aplicación no debe efectuar solicitudes de archivos.
- Confirma la prueba ficticia, selecciona cinco Excel conservando los nombres originales (estatus, entrevistas, codificación, consolidado Dashboard anterior y base de clientes).
- Para crear los ejemplos en PyCharm: `python -m pip install openpyxl==3.1.5`, después `python generar_bases_prueba.py` (crea datos_demo_local). Para la excepción: `python generar_bases_prueba.py --salida datos_demo_sin_cp --sin-cp`. Usa carpetas nuevas; no sobrescribe las anteriores.
- Pulsa Detectar corte; debe mostrar marzo 2030, ola 999, semana 1.
- Opcional: captura las cuatro metas mensuales (todas o ninguna; para demo, 20, 5, 3, 2). Si se dejan vacías, las celdas de metas quedan en blanco. No se aplican metas antiguas implícitamente.
- Genera el corte. Esperado completo: 6 entrevistas, 2 históricas + 6 nuevas = 8, 5 archivos; Mapa con 6 CP válidos. Esperado sin CP: 4 de 5, Mapa no generado, 2 entrevistas sin CP.
- Descarga ZIP. Su nombre tiene fecha/hora y periodo; descarga local del navegador, sin enviar a Posit. El ZIP contiene solo XLSX, no validacion.json. La codificada sigue como vista previa. Conserva cortes y archivos originales; el navegador decide la carpeta de descarga y posibles nombres repetidos.
- Limpiar sesión/cancelar termina el worker, libera sus archivos virtuales y descarta selección/resultados. Cerrar la pestaña también termina la sesión. Una descarga ya guardada no se elimina; el navegador/OS puede utilizar memoria virtual, caché o mecanismos de recuperación, por lo que no se promete borrado seguro.

## Pruebas y limitaciones
- Ejecutar `python -m unittest discover -s tests -v` con openpyxl instalado. 19 pruebas aprobadas en CPython local; el entorno de desarrollo no tiene runtime Pyodide disponible ni acceso a su CDN, por lo que la nueva ruta aún **no está probada en WebAssembly ni desplegada**.
- La página no contiene formulario de envío ni llamadas de red de su propio script. CSP bloquea el tráfico directo de la página y formularios. El worker necesita la red durante el arranque, luego bloquea APIs de red comunes. Esto no equivale a una auditoría de ciberseguridad ni garantiza la integridad de scripts de terceros. La revisión de TI, la prueba desconectada y la inspección del tráfico son necesarias; se recomienda runtime autoalojado y aprobado en producción.
- Límite beta: 96 MiB por libro, 200 MiB en total, 1 GiB descomprimido agregado y 512 MiB por componente XML/ZIP. Son límites conservadores y no garantizan que el proceso termine: depende de RAM, navegador y forma de los archivos. Consolidado histórico de ~98 mil filas, velocidad, memoria y cortes con archivos reales requieren prueba representativa con datos sintéticos de tamaño similar.
- Solo XLSX, sin cifrado, macros, ActiveX, objetos embebidos, vínculos externos o declaraciones XML DTD/ENTITY. Si alguno de los libros corporativos contiene estos componentes, se recomienda usar copia aprobada sin ellos o mantener el motor escritorio. No modifica los archivos originales.
- El motor conserva validaciones FUNICO, selección por semana en nombre, actualización solo filas nuevas, códigos postales primera coincidencia, formatos, y mes actual de Mapa. El usuario debe seleccionar el consolidado correcto; el motor valida que no sea posterior al corte.
- No cuentas, roles, auditoría central, almacenamiento histórico central, ni control de accesos: requieren infraestructura privada autorizada. Con Free no se recomienda enviar datos al backend, ni poner contraseñas simuladas que solo oculten la interfaz.
- Las dependencias vendorizadas en el paquete de código público incluyen sus licencias. El runtime externo está fijado a 0.28.3; revisar sus actualizaciones según política corporativa. No subir datos reales a GitHub.

## Pruebas manuales pendientes
1. Confirmar inicio del motor en Posit (sin selección de archivos).
2. Desconectar red y ejecutar ambos casos ficticios; verificar los XLSX, no solo mensajes.
3. En una prueba conectada con datos ficticios, en DevTools → Network, inspeccionar Fetch/XHR, WS y demás solicitudes desde el arranque hasta el ZIP; no debe haber cargas con contenido de libros.
4. Probar 4 cortes acumulados y transición mensual con consolidado grande sintético; medir tiempo, RAM y verificar duplicados.
5. Aprobación de TI y de responsables de datos antes de habilitar cualquier proceso real.
