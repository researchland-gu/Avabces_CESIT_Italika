# Avances CESIT Web — Demo 1.8.2
Researchland | ITALIKA · by Noel Guerrero

Demostración pública de la interfaz de Avances CESIT en Shiny para Python.
Todos los archivos de trabajo se generan desde cero con datos ficticios.
**No admite archivos de usuarios, rutas locales, credenciales, datos reales,
ni envíos al portal. No es una versión de producción.**

## Publicar mediante GitHub y Posit Connect Cloud

### 1. GitHub
Verifica antes de publicar que tienes permiso de tu organización para distribuir
el código, la estructura y el logo. No subas bases reales, históricos, reportes,
credenciales, instalación de Windows, ejecutables ni .venv. Este paquete contiene
solo fuente de la demo y el logo proporcionado para la interfaz. Los nombres,
fechas, metas, entrevistas y centros usados como datos de ejemplo son ficticios.

Extrae el ZIP. Si tu repositorio ya tiene otros proyectos, conserva el directorio
`Avances_CESIT_Connect_Demo` como subcarpeta para no sustituir archivos previos.
En GitHub: **Add file > Upload files**; arrastra el directorio completo (no el ZIP),
revisa la lista y pulsa **Commit changes**. Si el repositorio está vacío, también
puedes subir su contenido directamente a la raíz. Comprueba que quedaron
`app.py`, `requirements.txt`, `motor/`, `www/` y los demás módulos.

Alternativa mediante Git local, para un repositorio que ya existe:
clona el repositorio en una carpeta nueva y copia allí el directorio extraído.
Desde la raíz del repositorio:

```powershell
git status --short
git add -- Avances_CESIT_Connect_Demo
git diff --cached --stat
git commit -m "Agregar demostracion Avances CESIT Web"
git push origin HEAD
```

No uses force push. Confirma la rama en GitHub tras publicar. El plan Free de
Connect Cloud requiere **repositorio público** y la aplicación desplegada también
es pública. Si tu organización no autoriza publicar el fuente y el logo,
no cambies la visibilidad: necesitarás un plan apropiado o un alojamiento privado.

### 2. Connect Cloud
1. Entra a https://connect.posit.cloud e inicia sesión.
2. Selecciona **Publish**. La primera vez, autoriza la aplicación GitHub de Posit
   exclusivamente para el repositorio que quieres publicar.
3. Framework: **Shiny (Python)**.
4. Repository: el enlace de tu repo GitHub público.
5. Branch: `main` (o la rama a la que hayas subido el proyecto).
6. Primary file: `Avances_CESIT_Connect_Demo/app.py` si subiste la carpeta
   completa, o `app.py` si subiste los archivos a la raíz.
7. Python: **3.13** (también se espera compatibilidad con 3.12; motor probado
   con 3.12.16). El archivo requirements.txt está junto al entrypoint.
8. Para la primera prueba, puedes desactivar **Automatically publish on push**
   y actualizar manualmente.
9. Haz clic en **Publish** y revisa el registro de construcción. Cuando termine,
   abre el enlace de la aplicación publicado por Posit.

Referencia oficial:
https://docs.posit.co/connect-cloud/how-to/python/shiny-python.html
https://docs.posit.co/connect-cloud/user/share/index.html

### 3. Validar la aplicación
- Abre la URL pública; confirma el encabezado, el logo, tema oscuro y la
  advertencia de datos ficticios.
- Pulsa Detectar corte: marzo 2030, ola 999, semana 1.
- Selecciona "Corte completo (5 reportes)" y Generar corte completo.
- Debe indicar 6 entrevistas, 5/5 reportes, 2 históricos + 6 nuevos = 8
  registros de Dashboard y 6 entrevistas con C.P. válido.
- Descarga el ZIP: contiene 5 Excel, sin validacion.json.
- Selecciona "Códigos postales faltantes (4 reportes)" y vuelve a generar.
  Debe indicar parcial, progreso 80% y descargar los otros cuatro Excel.
- Prueba modo claro y el regreso al modo oscuro.
- No hay campos de subida de archivos, almacenamiento de datos de cliente
  ni carpeta de resultados persistente en el servidor.

## Ejecutar localmente en PyCharm (opcional)
Con Python 3.13 y tu entorno virtual activo, abre la carpeta del proyecto:

```powershell
python -m pip install -r requirements.txt
python -m unittest discover -s tests -v
python -m shiny run --reload --port 8000 app.py
```

Abre http://localhost:8000 cuando la terminal indique arranque correcto.
Las pruebas del motor funcionan con openpyxl instalado, sin necesitar Shiny.

## Arquitectura
- app.py: interfaz Shiny, estilo y estado reactivo por sesión.
- servicio.py: detección y ejecución de la demo en un subprocess aislado.
- demo.py: genera cinco entradas ficticias en un directorio temporal.
- motor/: seis archivos de Python/encabezados del motor validado v1.8.2
  sin cambios; configuraciones de ejemplo sustituyen metas/fechas/controles
  de producción.
- www/: estilo local y logo proporcionado.
- tests/: pruebas automatizadas.

No se incluyen archivos .xlsx; se crean en tiempo de ejecución. Los archivos
temporales se eliminan al terminar cada ejecución. El pequeño ZIP generado
vive en el estado de la sesión, no en el repositorio. Un nuevo corte de ejemplo
no altera el consolidado de ningún usuario.

## Alcance y limitaciones
Este proyecto es solo para visualización pública. La versión de producción
requiere publicación privada autorizada, revisión de seguridad y privacidad,
evaluación de memoria y tamaño de archivo y un mecanismo de almacenamiento
apropiado. No debe habilitarse carga de archivos reales en la demo Free.
No hay agente de IA conectado ni envío automático de correos.
