# Registro interno de validación de la entrega

No se incorpora una modalidad de prueba en la interfaz operativa. Para validar el código se usaron archivos sintéticos exclusivamente en el entorno de desarrollo.

- 19 pruebas unitarias/integración en CPython: aprobadas (detección, formatos, Pilar_2, FUNICO, C.P. primera coincidencia, corte parcial, ZIP, protección de destino, límites/estructura XLSX y metas).
- Motor real Pyodide 0.28.3, openpyxl 3.1.5: caso completo (5 XLSX, 8 filas totales), parcial (4 XLSX, 2 C.P. faltantes): aprobados.
- Shiny 1.10.1 + Chromium 158 local: redirección automática desde la raíz, inicialización WebAssembly, detección, generación, descarga de ZIP, inspección de Excel y pilares, repetición sin duplicar histórico y caso parcial: aprobados.
- Durante la prueba completa y parcial conectada no se observó ninguna solicitud HTTP después de preparar el motor. Se sirvieron los archivos del runtime desde la misma aplicación.
- Volumen: ensayo de WebAssembly en Node con 98,000 registros sintéticos históricos, 6 nuevas entrevistas y 5 XLSX de salida. 98,006 registros totales; ~55 segundos en el entorno de desarrollo. No es una garantía de tiempo para equipos o históricos reales.
- Se conservó la salida local exclusivamente XLSX. No se descargó validacion.json.
- Pendiente publicar en la URL operativa existente de Posit y confirmar la revisión. No se ha subido código ni bases reales a GitHub desde este entorno.
- **Prueba de volumen en Chromium conectado (Shiny + Web Worker):** 98,000 filas históricas sintéticas + 6 entrevistas nuevas; 98,006 filas en total. Los cinco XLSX del ZIP se verificaron; 55.4 segundos en la máquina de desarrollo (4,983,374 bytes el ZIP). No se observaron solicitudes HTTP ni frames WebSocket enviados desde que el motor quedó listo hasta la descarga. Esta prueba mide una estructura sintética, no garantiza el rendimiento ni valida el contenido de libros reales.


## Modificación v2
- 19 pruebas de regresión en CPython aprobadas. Prueba adicional de selección de corte y rechazo de semana más reciente incompleta aprobada.
- Browser Chromium + WebAssembly real: carpeta con las cinco bases, un histórico anterior, archivo no pertinente y subcarpeta: seleccionó automáticamente los cinco archivos correctos y no leyó subcarpetas. Se detectó y generó el corte completo.
- Escritura de cinco XLSX en subcarpeta nueva con FileSystemDirectoryHandle real (directorio OPFS de Chromium utilizado para simular el permiso de selección de carpeta externa); también se descargó el ZIP. Caso de carpeta con tres bases y archivos manuales externos: resultado parcial de cuatro XLSX, conservó el corte previo.
- No se observaron solicitudes HTTP durante la selección, detección, cálculo y escritura. Se verificó visualmente la interfaz de cuatro tarjetas sin aviso superior ni badge de motor.
- El diálogo nativo de selección de resultados depende de navegador, permisos y política de empresa; no se probó el diálogo nativo en Posit. Sigue disponible ZIP en todos los casos. No se ha republicado aún.
