/* La única red se usa ANTES de aceptar libros: runtime y código público.
   No hay endpoint de archivos, Shiny ni fetch durante el procesamiento de bases. */
"use strict";
const RUNTIME = new URL("runtime/", self.location.href).href;
const MAX_FILE = 96 * 1024 * 1024, MAX_TOTAL = 200 * 1024 * 1024;
let python, listo = false, ocupado = false;

function comunicar(data, transfer=[]) { self.postMessage(data, transfer); }
function bloquearRed() {
  const bloqueado = () => { throw new Error("Red deshabilitada para procesamiento local"); };
  // Defensa adicional, no sustituye la desconexión de red ni revisiones de TI.
  for (const n of ["fetch","XMLHttpRequest","WebSocket","EventSource","WebTransport","importScripts"]) {
    try { Object.defineProperty(self, n, {value:bloqueado,writable:false,configurable:false}); } catch (_) {}
  }
}
async function preparar() {
  comunicar({tipo:"progreso", texto:"Preparando Python WebAssembly…"});
  const {loadPyodide}=await import(RUNTIME+"pyodide.mjs");
  python = await loadPyodide({indexURL:RUNTIME, stdout:()=>{}, stderr:()=>{}});
  comunicar({tipo:"progreso", texto:"Cargando motor CESIT y Openpyxl…"});
  const response = await fetch(new URL("motor_local.zip", self.location.href), {credentials:"omit",cache:"no-store"});
  if(!response.ok) throw new Error("No se pudo cargar el motor público de la aplicación.");
  python.FS.writeFile("/motor_local.zip", new Uint8Array(await response.arrayBuffer()));
  const version = python.runPython(`
import sys, zipfile
from pathlib import Path
with zipfile.ZipFile('/motor_local.zip') as z:
    z.extractall('/cesit')
Path('/motor_local.zip').unlink()
sys.path.insert(0, '/cesit')
sys.path.insert(0, '/cesit/motor')
import navegador, openpyxl
openpyxl.__version__
`);
  if(version !== "3.1.5") throw new Error("Versión inesperada de openpyxl.");
  bloquearRed();
  listo=true;
  comunicar({tipo:"listo", version});
}
async function ejecutar(msg) {
  if(!listo || ocupado) return;
  ocupado=true;
  let mounted=false;
  try {
    if(!["detectar","generar"].includes(msg.accion)) throw new Error("Acción no válida.");
    if(!Array.isArray(msg.archivos) || msg.archivos.length!==5) throw new Error("Selecciona las cinco bases.");
    const registros = {};
    const archivosLocales = [];
    const vistos = new Set();
    let total=0;
    python.runPython("import shutil\nshutil.rmtree('/trabajo', ignore_errors=True)\nPath('/trabajo/entrada').mkdir(parents=True)");
    for(const {rol,file} of msg.archivos) {
      if(!(file instanceof File) || !/^[^<>:"/\\|?*\x00-\x1f\x7f]{1,195}\.xlsx$/i.test(file.name) ||
            file.name.startsWith(".") || file.name.startsWith("~$") || vistos.has(file.name.toLowerCase()))
        throw new Error("Revisa extensiones y nombres. No se admiten rutas ni archivos repetidos.");
      vistos.add(file.name.toLowerCase()); total+=file.size;
      if(file.size===0 || file.size>MAX_FILE || total>MAX_TOTAL) throw new Error("Excede 96 MiB por archivo o 200 MiB en total.");
      if(!["estatus","entrevistas","codificacion","dashboard","clientes"].includes(rol) || Object.hasOwn(registros,rol))
        throw new Error("Tipo de archivo no válido.");
      registros[rol]=file.name;
      archivosLocales.push(file);
    }
    // WORKERFS da acceso de solo lectura a los File del dispositivo sin copiar
    // todos los XLSX comprimidos a la memoria WASM. Usa MEMFS si no está disponible.
    if(python.FS.filesystems.WORKERFS && typeof FileReaderSync==="function"){
      try {
        python.FS.mount(python.FS.filesystems.WORKERFS,{files:archivosLocales},"/trabajo/entrada");
        mounted=true;
      } catch (_) {
        try {python.FS.unmount("/trabajo/entrada");}catch(_){}
      }
    }
    if(!mounted){
      for(const file of archivosLocales){
        const bytes=new Uint8Array(await file.arrayBuffer());
        python.FS.writeFile("/trabajo/entrada/"+file.name,bytes);
      }
    }
    comunicar({tipo:"progreso",texto:msg.accion==="detectar"?"Validando libros y detectando corte…":"Validando FUNICO y generando Excel en tu equipo…"});
    python.globals.set("argumentos_json", JSON.stringify({accion:msg.accion,nombres:registros,metas:msg.metas||{}}));
    const raw=python.runPython(`
import json
args = json.loads(argumentos_json)
try:
    if args['accion'] == 'detectar':
        r=navegador.detectar('/trabajo/entrada',args['nombres'])
    else:
        r=navegador.generar('/trabajo/entrada','/trabajo/salida',args['nombres'],args['metas'])
except Exception as exc:
    r={'estado':'error','mensaje':str(exc)[:500]}
json.dumps(r,ensure_ascii=False)
`);
    const resultado=JSON.parse(raw);
    if(resultado.estado==="completado" || resultado.estado==="parcial"){
      const datos=python.FS.readFile("/trabajo/salida/resultado.zip");
      const buffer=datos.buffer.slice(datos.byteOffset,datos.byteOffset+datos.byteLength);
      comunicar({tipo:"resultado",resultado,buffer},[buffer]);
    } else comunicar({tipo:"resultado",resultado});
  } catch(error) {
    comunicar({tipo:"resultado",resultado:{estado:"error",mensaje:String(error.message||error).slice(0,500)}});
  } finally {
    if(mounted){try{python.FS.unmount("/trabajo/entrada");}catch(_) {}}
    try {python.runPython("shutil.rmtree('/trabajo', ignore_errors=True)\nimport gc; gc.collect()");} catch(_) {}
    ocupado=false;
  }
}
self.onmessage = async (event) => {
  if(event.data.tipo==="iniciar") {
    if(python || ocupado) return;
    ocupado=true;
    try {await preparar();} catch(e){comunicar({tipo:"fallo_inicio",texto:"No se pudo preparar el motor del navegador. Recarga la aplicación o vuelve a intentar. No se han leído bases."});}
    finally {ocupado=false;}
  } else if(event.data.tipo==="procesar") await ejecutar(event.data);
};
