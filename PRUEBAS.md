# Pruebas de la demo

Entorno Linux, Python 3.12.16 y openpyxl 3.1.5.
Resultado: **9 pruebas de servicio/motor aprobadas**.

- Detección del corte ficticio 2030-03, ola 999, semana 1.
- Cinco reportes, seis entrevistas, dos filas previas y ocho filas finales.
- Caso parcial: cuatro reportes y dos entrevistas sin C.P.
- ZIP de resultado: únicamente los Excel generados, no JSON ni bases de entrada.
- Pilar_2: ≤249, 250–299, ≥300, HUNK/Hunk y vacío.
- Conservación de las dos filas anteriores, sin duplicados.
- Mapa de 13 columnas, una sola fila de encabezados, seis registros y
  primera coincidencia válida del C.P.
- Formato en Reporte General y Hoja1, con celdas combinadas y autofiltro.
- Ejecuciones repetidas, independientes de otras sesiones.
- Ausencia de controles de subida de archivos.

Los seis archivos del motor de Python y encabezados se compararon con el
ZIP v1.8.2 original. Se creó una configuración de demostración sin conteos,
metas ni rutas de archivos reales. No se distribuye ninguna base real.

**Pendiente:** Shiny no pudo instalarse en este entorno de prueba.
Se comprobó la sintaxis de app.py y se utilizaron las APIs documentadas
de Shiny; todavía no se ha ejecutado la interfaz en un servidor Shiny ni
publicado en GitHub/Connect Cloud. Valida los pasos de README.md tras el
despliegue. Las nueve pruebas no certifican el funcionamiento visual.
