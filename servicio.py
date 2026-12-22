"""Servicio de demostración: motor original, datos 100% sintéticos.
No acepta archivos, ni rutas, ni datos aportados por visitantes.
El resultado dura únicamente en memoria de la sesión Shiny."""
from io import BytesIO
import json
from pathlib import Path
import subprocess
import sys
from tempfile import TemporaryDirectory
from zipfile import ZipFile, ZIP_DEFLATED

from demo import crear_bases, MOTOR
from main import configurar_corte_automatico

REPORTES = ("BDD CESIT Acumulada", "Carga Portal ITALIKA",
            "BDD CESIT Codificada", "Consolidado Dashboard", "Mapa ITALIKA")


def detectar_demo():
    with TemporaryDirectory(prefix="cesit_demo_") as carpeta:
        entrada = Path(carpeta) / "entrada"
        archivos = crear_bases(entrada)
        datos = {}
        cfg = configurar_corte_automatico(
            json.loads((MOTOR / "config.automatico.json").read_text(encoding="utf-8")),
            MOTOR, datos, entrada)
        return {"estado": "detectado", "corte": cfg["corte"],
                "insumos": len(archivos),
                "mensaje": "Corte ficticio detectado. Pulsa Generar corte completo."}


def clasificar_archivo(nombre):
    n = nombre.casefold()
    if n.startswith("bdd cesit acumulada"):
        return REPORTES[0]
    if "carga portal italika" in n:
        return REPORTES[1]
    if "codificada" in n:
        return REPORTES[2]
    if n.startswith("consolidado cesit dashboard"):
        return REPORTES[3]
    if n.startswith("mapa italika"):
        return REPORTES[4]
    raise RuntimeError("Tipo de reporte inesperado.")


def generar_demo(cp_faltante=False):
    with TemporaryDirectory(prefix="cesit_demo_") as carpeta:
        entrada = Path(carpeta) / "entrada"
        salida = Path(carpeta) / "salida"
        crear_bases(entrada, cp_faltante=cp_faltante)
        # Ejecuta motor como proceso aislado, no reenvía nada al portal.
        proceso = subprocess.run(
            [sys.executable, "-B", "-X", "utf8", str(MOTOR / "dashboard.py"),
             "--entrada", str(entrada), "--salida", str(salida), "--estado-interno"],
            cwd=MOTOR, capture_output=True, encoding="utf-8", timeout=120)
        datos = None
        for linea in proceso.stdout.splitlines():
            if linea.startswith("ESTADO_CESIT: "):
                datos = json.loads(linea.removeprefix("ESTADO_CESIT: "))
        if proceso.returncode or not datos:
            # Solo se maneja un diagnóstico de archivos sintéticos.
            raise RuntimeError((datos or {}).get("error", "El motor no completó el ejemplo."))
        estados = {"validado_localmente": "completado", "validado_localmente_parcial": "parcial"}
        estado = estados.get(datos["estado"])
        if not estado:
            raise RuntimeError("Estado de generación inesperado.")
        carpetas = list(salida.glob("DASHBOARD_*"))
        if len(carpetas) != 1:
            raise RuntimeError("No se identificó la salida única del ejemplo.")
        destino = carpetas[0]
        nombres = datos["archivos"]
        esperado = 5 if estado == "completado" else 4
        if len(nombres) != esperado or len(set(nombres)) != esperado:
            raise RuntimeError("Cantidad de reportes inesperada.")
        reportes = {}
        with BytesIO() as buf:
            with ZipFile(buf, "w", compression=ZIP_DEFLATED) as z:
                for nombre in nombres:
                    if Path(nombre).name != nombre or not nombre.endswith(".xlsx"):
                        raise RuntimeError("Nombre inesperado en salida.")
                    ruta = destino / nombre
                    with ZipFile(ruta) as libro:
                        if libro.testzip() is not None:
                            raise RuntimeError("Excel inválido.")
                    etiqueta = clasificar_archivo(nombre)
                    if etiqueta in reportes:
                        raise RuntimeError("Reporte duplicado.")
                    reportes[etiqueta] = nombre
                    z.write(ruta, nombre)
            paquete = buf.getvalue()
        d = datos["dashboard"]
        m = datos.get("mapa_italika", {})
        c = datos["conteos"]
        return {"estado": estado, "corte": datos["corte"], "reportes": reportes,
                "entrevistas": c["entrevistas_acumuladas"], "semanales": c["entrevistas_semanales"],
                "historicas": d["filas_historicas"], "nuevas": d["filas_agregadas"], "total": d["total_registros"],
                "mapa": m.get("filas_mapa", 0), "sin_cp": m.get("filas_sin_cp", 0),
                "mensaje": "Corte ficticio generado correctamente." if estado == "completado" else
                          "Corte parcial: faltan códigos postales ficticios. No se generó el mapa.",
                "zip": paquete}
