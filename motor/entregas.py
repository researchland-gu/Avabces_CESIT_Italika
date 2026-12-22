"""Layouts del acumulado CESIT y del archivo de carga Italika."""

from collections import Counter
from datetime import date, datetime, time
from itertools import chain
import json
from pathlib import Path

from formato_reporte import escribir_reporte_general, escribir_resumen_estatus


MESES = (
    "Enero", "Febrero", "Marzo", "Abril", "Mayo", "Junio",
    "Julio", "Agosto", "Septiembre", "Octubre", "Noviembre", "Diciembre",
)
ESTATUS = (
    ("FUNICO", "FUNICO"), ("TBASE", "TBASE"), ("TXTBASE", "Tipo servicio"),
    ("FECHAREG", "Fecha de registro"), ("FECHAOFF", "Fecha de cierre"),
    ("MODELO", "Modelo"), ("FOLIO", "FOLIO"), ("TSERV", "Tipo servicio detallado"),
    ("SERIE", "SERIE"), ("NO_CESIT", "NO_CESIT"), ("ESTATUS", "ESTATUS"),
    ("NOMCESIT", "NOMCESIT"), ("ZONA", "Zona"), ("REGION", "Región"),
    ("CIUDAD", "CIUDAD"), ("ESTADO", "ESTADO"), ("C_P", "C_P"), ("NOMBRE", "NOMBRE"),
    ("NOM1", "NOM1"), ("APE1", "APE1"), ("APE2", "APE2"), ("TELEFONO", "TELEFONO"),
    ("Estatus Tel 1", "Estatus Tel 1"), ("# Semana de contactacion", "Semana de contacto"),
    ("TEL_2", "TEL_2"), ("Estatus Tel 2", "Estatus Tel 2"),
    ("# Semana de contactacion", "Semana de contacto Tel 2"),
    ("Diferente cliente, mismo numero, mismo cesit", "Diferente cliente, mismo numero, mismo cesit"),
    ("# Semana base cliente", "# Semana base cliente"), ("fecha", "Fecha de estatus"),
    ("Marca", "Marca"),
)
PREGUNTAS_PORTAL = (
    "Te repararon correctamente tu italika",
    "El servicio es rápido",
    "El personal es amable",
    "La información otorgada acerca del servicio es clara",
    "Sí cumplieron con todo lo que dijeron que iban hacer en mi moto",
)
PORTAL = ("FECHA CIERRE", "TIPO SERVICIO", "CESIT", "IPN", "Motivo", "Mejoras", *PREGUNTAS_PORTAL, "Mes", "Año")
IPN_EXTRA = ("IPN", "Tipologia de Cliente", "Motivo", "Mejoras", "Edad", "Ocupación", "Escolaridad", "Mes")


def tipologia(ipn):
    if ipn >= 9:
        return "Promotor"
    if ipn >= 7:
        return "Pasivo"
    return "Detractor"


def fecha_captura(valor):
    if isinstance(valor, datetime):
        return valor
    if isinstance(valor, date):
        return datetime.combine(valor, time.min)
    texto = str(valor).strip()
    if len(texto) == 8 and texto.isascii() and texto.isdigit():
        return datetime.strptime(texto, "%Y%m%d")
    return datetime.combine(date.fromisoformat(texto), time.min)


def armar_reporte(mes, anio, metas, acumulado, estatus, entrevistas, ids_semana, invalidos, servicios):
    encabezados = [h for h, _ in ESTATUS]
    campos = [c for _, c in ESTATUS]
    conteos = Counter((f["Marca"], f["Tipo servicio"]) for f in acumulado)
    por_semana = Counter(f["Semana"] for f in acumulado)
    por_region = Counter(f["Región"] for f in acumulado)
    por_zona = Counter((f["Zona"], f["Región"]) for f in acumulado)
    total = len(acumulado)
    marcas = dict.fromkeys([*metas, *sorted({f["Marca"] for f in acumulado})])
    general = [
        [],
        [None, None, None, mes],
        [None, "Marca", "Meta\nMensual", *servicios, "Total"],
    ]
    for marca in marcas:
        casos = [conteos[marca, servicio] for servicio in servicios]
        general.append([None, marca, metas.get(marca), *casos, sum(casos)])
    general.append([None, "Total general", sum(metas.values()) if metas else None,
                    *(sum(conteos[marca, s] for marca in marcas) for s in servicios), total])
    general.extend([[], [], [None, "Semana del mes", "Entrevistas efectivas"]])
    for semana in range(1, 6):
        complemento = [datetime(anio, MESES.index(mes) + 1, 1), total] if semana == 1 else []
        general.append([None, semana, por_semana[semana], *complemento])
    general.extend([[], [], [None, "ENTREVISTAS POR REGION", mes]])
    general.extend([None, region, n] for region, n in sorted(por_region.items()))
    general.extend([[None, None, total], [], [], ["ZONA", "ENTREVISTAS POR ZONA", mes]])
    general.extend([region, zona, n] for (zona, region), n in sorted(por_zona.items()))
    general.append([None, "Avance ", total])

    estados = Counter(f["Estatus Tel 1"] for f in estatus.values())
    hoja_estatus = [[], [], [None, "Estatus", "Registros", "%"]]
    hoja_estatus.extend([None, nombre, n, n / len(estatus)] for nombre, n in estados.most_common())
    hoja_estatus.append([None, "Total general", len(estatus), 1])

    def seleccionar(fila):
        return tuple(fila[c] for c in campos)

    filas_semana = [fila for i, fila in estatus.items() if i in ids_semana]
    filas_ipn = []
    for fila in filas_semana:
        entrevista = entrevistas[fila["FUNICO"]]
        ipn = entrevista["IPN"]
        campos_ipn = [entrevista[c] for c in IPN_EXTRA[2:-1]]
        filas_ipn.append((*seleccionar(fila), ipn, tipologia(ipn), *campos_ipn, mes))

    return [
        ("Reporte General", None, general, escribir_reporte_general),
        ("Estatus", encabezados, (seleccionar(f) for f in estatus.values())),
        ("Tel Invalido", encabezados, (seleccionar(f) for f in invalidos)),
        ("E-Completas", encabezados, (seleccionar(f) for f in filas_semana)),
        ("IPN", ("funico", *encabezados[1:], *IPN_EXTRA), filas_ipn),
        ("Hoja1", None, hoja_estatus, escribir_resumen_estatus),
    ]


def armar_portal(mes, anio, estatus, entrevistas, ids_semana, puntaje):
    filas = []
    for funico, entrevista in entrevistas.items():
        if funico not in ids_semana:
            continue
        origen = estatus[funico]
        fecha = origen["Fecha de cierre"]
        if isinstance(fecha, str):
            fecha = datetime.fromisoformat(fecha.strip())
        if not isinstance(fecha, datetime):
            raise ValueError("FECHAOFF debe contener una fecha de cierre.")
        cesit = int(str(origen["NO_CESIT"]).strip())
        valores = [puntaje(entrevista[c], c) for c in PREGUNTAS_PORTAL]
        filas.append([fecha, origen["Tipo servicio detallado"], cesit, entrevista["IPN"],
                      entrevista["Motivo"], entrevista["Mejoras"], *valores, mes, anio])
    return [("Hoja1", PORTAL, filas, {1: "mm-dd-yy"})]


def armar_codificada(mes, anio, acumulado, estatus, entrevistas, codificacion, puntaje, clave):
    ruta_cabecera = Path(__file__).with_name("cabeceras_codificada.json")
    cabeceras = json.loads(ruta_cabecera.read_text(encoding="utf-8"))
    por_id = {fila["FUNICO"]: fila for fila in acumulado}
    columnas_motivo = [(h, clave(h)) for h in cabeceras[2][35:80]]

    def registros():
        for i, codigos in codificacion.items():
            fila = por_id[i]
            origen = estatus[i]
            entrevista = entrevistas[i]
            ipn = entrevista["IPN"]
            semana = fila["Semana"]
            modelo = "".join(str(origen["Modelo"] or "").upper().split()) or None
            grupo = (
                i, str(origen["FOLIO"]), fila["Tipo servicio"],
                datetime.fromisoformat(str(origen["Fecha de registro"])),
                datetime.fromisoformat(str(origen["Fecha de cierre"])),
                str(origen["FOLIO"]), origen["SERIE"], modelo, None,
                origen["SERIE"], str(origen["Tipo servicio detallado"]).title(), int(origen["NO_CESIT"]),
                origen["ESTATUS"], origen["NOMCESIT"], origen["CIUDAD"],
                origen["ESTADO"], origen["C_P"], origen["Zona"], origen["Región"],
                origen["NOM1"], origen["APE1"], origen["APE2"] or 0,
                int(origen["TELEFONO"] or 0), int(origen["TEL_2"] or 0),
                origen["ESTATUS"], semana, ipn, tipologia(ipn), entrevista["Motivo"],
                entrevista["Mejoras"], entrevista["Edad"], entrevista["Ocupación"],
                entrevista["Escolaridad"],
                fecha_captura(entrevista["Fecha de captura"]),
                f"{mes.lower()}_{anio}",
            )
            subnetos = {clave(codigos[f"P2_SUBNETO{n}"]) for n in range(1, 5) if codigos[f"P2_SUBNETO{n}"]}
            motivos = [h if etiqueta in subnetos else "-" for h, etiqueta in columnas_motivo]
            mejoras = [codigos[f"P6_{campo}{n}"] or 0 for n in range(1, 4) for campo in ("NETO", "SUBNETO")]
            puntajes = [puntaje(entrevista[campo], campo) for campo in PREGUNTAS_PORTAL]
            atributos = [codigos[f"STATUS DE P2_NETO{n}"] if codigos[f"P2_NETO{n}"] else None for n in range(1, 5)]
            respuesta_precio = entrevista.get("El precio es adecuado")
            precio = puntaje(respuesta_precio, "El precio es adecuado") if respuesta_precio not in (None, "") else None
            yield (*grupo, *motivos, *mejoras, *puntajes[:2], precio, *puntajes[2:], entrevista["Primera moto"],
                   fila.get("Tipo CESIT"), origen["Marca"], semana, *atributos)

    fecha_hora = "yyyy-mm-dd hh:mm:ss"
    formatos = {4: fecha_hora, 5: fecha_hora, 34: "yyyy-mm-dd"}
    return [("Hoja1", None, chain(cabeceras, registros()), formatos)]
