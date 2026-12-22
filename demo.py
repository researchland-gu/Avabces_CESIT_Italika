"""Crea cinco XLSX de ejemplo desde cero. No lee datos de terceros."""
from datetime import datetime
from pathlib import Path
import json
import sys

from openpyxl import Workbook
from openpyxl.utils import column_index_from_string

MOTOR = Path(__file__).resolve().parent / "motor"
sys.path.insert(0, str(MOTOR))
from dashboard import COLUMNAS, DIRECTAS, PUNTAJES, CATALOGOS

CONFIG = json.loads((MOTOR / "config.demo.json").read_text(encoding="utf-8"))
CORTE = CONFIG["corte"].copy()
NOMBRES = {
    "estatus": "BDD con estatus DEMO ola 999 marzo semana 1 2030.xlsx",
    "entrevistas": "BDD de entrevistas DEMO ola 999 marzo semana 1 2030.xlsx",
    "codificacion": "COD BDD_IPN DEMO ola 999 marzo semana 1 2030.xlsx",
    "dashboard": "Consolidado Cesit Dashboard_Febrero_2030_Semana 4_DEMO.xlsx",
    "clientes": "Base de Clientes DEMO marzo 2030 semana 1.xlsx",
}


def crear_tabla(ruta, tipo, hoja, filas):
    spec = CONFIG["insumos"][tipo]
    reservadas = dict(spec["columnas"])
    if tipo == "entrevistas":
        reservadas["Marca"] = "Marca"
    if tipo == "codificacion":
        reservadas.update({campo: campo for campo in DIRECTAS + PUNTAJES + ("USO", "tserv")})
    if "control_funico" in spec:
        reservadas["Control FUNICO"] = spec["control_funico"]
    posiciones, columnas = {}, {}
    for campo, origen in reservadas.items():
        if isinstance(origen, dict):
            n = column_index_from_string(origen["columna"])
            posiciones[n], columnas[campo] = origen["encabezado"], n
    n = 0
    for campo, origen in reservadas.items():
        if isinstance(origen, str):
            n += 1
            while n in posiciones:
                n += 1
            posiciones[n], columnas[campo] = origen, n
    ancho = max(posiciones)
    w = Workbook()
    s = w.active
    s.title = hoja
    for _ in range(spec["fila_encabezado"] - 1):
        s.append(["DATOS FICTICIOS PARA DEMOSTRACIÓN"])
    s.append([posiciones.get(i) for i in range(1, ancho + 1)])
    for fila in filas:
        valores = [None] * ancho
        for k, v in fila.items():
            if k in columnas:
                valores[columnas[k] - 1] = v
        s.append(valores)
    w.save(ruta)
    w.close()


def crear_bases(carpeta, cp_faltante=False):
    carpeta = Path(carpeta)
    carpeta.mkdir(parents=True, exist_ok=False)
    estatus, entrevistas, codigos = [], [], []
    marcas = ["ITALIKA", "ITALIKA", "ITALIKA", "HERO", "HERO", "ITALIKA"]
    modelos = ["DEMO 249", "DEMO 250", "DEMO 300", "Hunk 160", "HUNK 200", None]
    puntos = [10, 9, 8, 6, 9, 7]
    cesits = [990001, 990001, 990002, 990002, 990003, 990003]
    for i, (marca, modelo, ipn, cesit) in enumerate(zip(marcas, modelos, puntos, cesits), 1):
        id_ = f"FICTICIO-{i:03d}"
        ciudad = "Ciudad de ejemplo"
        servicio = ("SERVICIOS", "GARANTIAS", "REPARACIONES")[(i - 1) % 3]
        inicio = datetime(2030, 3, 1)
        fin = datetime(2030, 3, 2)
        zona = "ZONA DEMO 1"
        region = "REGION DEMO"
        estatus.append({
            "FUNICO": id_, "Estatus Tel 1": "Entrevista completa", "Semana de contacto": 1,
            "Marca": marca, "Tipo servicio": servicio, "Región": region, "Zona": zona,
            "Fecha de registro": inicio, "Fecha de cierre": fin,
            "Tipo servicio detallado": "Servicio ficticio", "NO_CESIT": cesit,
            "FOLIO": f"DEMO-{i:03d}", "SERIE": f"SERIE-DEMO-{i:03d}", "Modelo": modelo,
            "ESTATUS": "ACTIVO", "NOMCESIT": f"Centro ficticio {cesit - 990000}",
            "CIUDAD": ciudad, "ESTADO": "Estado demo", "C_P": "00001",
            "NOM1": "CLIENTE FICTICIO", "APE1": "DEMO", "APE2": None,
            "TELEFONO": 0, "TEL_2": 0,
        })
        entrevistas.append({
            "FUNICO": id_, "CESIT": cesit, "IPN": ipn, "Marca": marca,
            "Fecha de captura": "20300302", "Motivo": "Comentario ficticio.",
            "Mejoras": "Sugerencia ficticia.", "Edad": 30, "Ocupación": "Demo",
            "Escolaridad": "Demo", "Primera moto": "Sí",
            "Te repararon correctamente tu italika": 8,
            "El servicio es rápido": 9, "El precio es adecuado": 8,
            "El personal es amable": 10, "La información otorgada acerca del servicio es clara": 9,
            "Sí cumplieron con todo lo que dijeron que iban hacer en mi moto": 8,
        })
        codigos.append({
            "FUNICO": id_, "Control FUNICO": id_, "p1": ipn, "p2": "Comentario ficticio.",
            "P6": "Sugerencia ficticia.", "Género": "Demo", "Edad": 30,
            "Ocupación": "Demo", "Escolaridad": "Demo", "folio": f"DEMO-{i:03d}",
            "fechareg": inicio, "fechaoff": fin, "modelo": modelo, "p7": "Sí", "USO": "Demo",
            "no_cesit": cesit, "estatus_": "ACTIVO", "nomcesit": f"Centro ficticio {cesit - 990000}",
            "ciudad": ciudad, "Estado": "Estado demo", "Zona": zona, "Región": region,
            "txtbase": servicio, "tserv": "Servicio ficticio",
            "p5_1": 8, "p5_2": 9, "p5_4": 10, "p5_5": 9, "p5_6": 8,
        })
    # Un contacto ficticio sin entrevista completa, para comprobar la conciliación.
    estatus.append({**estatus[0], "FUNICO": "FICTICIO-007", "Estatus Tel 1": "Fuera de servicio"})
    crear_tabla(carpeta / NOMBRES["estatus"], "estatus", "BASE", estatus)
    crear_tabla(carpeta / NOMBRES["entrevistas"], "entrevistas", "Entrevistas DEMO", entrevistas)
    crear_tabla(carpeta / NOMBRES["codificacion"], "codificacion", "ITALIKA OLA999 SEMANA 1", codigos)

    w = Workbook()
    s = w.active
    s.title = "Hoja1"
    s.append(COLUMNAS)
    for i in (1, 2):
        fila = {"funico": f"FICTICIO-HIST-{i}", "p1": 9, "IPN": "Promotor",
                "modelo": "DEMO 150", "Pilar_2": 1, "MES": "febrero_2030",
                "Ano": 2030, "Mes": 2, "no_cesit": 990001, "nomcesit": "Centro ficticio 1"}
        s.append([fila.get(k) for k in COLUMNAS])
    h = w.create_sheet("Hoja2")
    h.append([f"Catálogo DEMO {i}" for i in range(1, 28)])
    fila = [None] * 27
    for campo, valor in {"Ocupación":"Demo", "Escolaridad":"Demo", "Estado":"Estado demo",
                         "Zona":"ZONA DEMO 1", "Región":"REGION DEMO", "Pilar_2":"DEMO 150"}.items():
        a, b = CATALOGOS[campo]
        fila[a-1] = valor
        fila[b-1] = 1 if campo == "Pilar_2" else valor
    h.append(fila)
    w.save(carpeta / NOMBRES["dashboard"])
    w.close()

    w = Workbook()
    s = w.active
    s.title = "BASE ACTUALIZADA"
    s.append(["NO_CESIT", "C.P."])
    s.append([990001, "00001"])
    s.append([990001, "00009"])  # Comprueba primera coincidencia válida.
    s.append([990002, "00002"])
    if not cp_faltante:
        s.append([990003, "00003"])
    w.save(carpeta / NOMBRES["clientes"])
    w.close()
    return {k: carpeta / n for k, n in NOMBRES.items()}
