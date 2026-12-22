from __future__ import annotations

import argparse
from collections import Counter
from datetime import datetime
import json
from pathlib import Path
import re
import sys
from tempfile import TemporaryDirectory
import unicodedata
from uuid import uuid4
from zipfile import BadZipFile

from openpyxl import Workbook, load_workbook
from openpyxl.cell import WriteOnlyCell
from openpyxl.styles import Font, PatternFill
from openpyxl.utils import column_index_from_string, get_column_letter

from entregas import MESES, armar_codificada, armar_portal, armar_reporte, fecha_captura
from periodos import seleccionar_corte


SERVICIOS = {"REPARACIONES": "Reparaciones", "GARANTIAS": "Garantías", "SERVICIOS": "Servicios"}
CAMPOS = {
    "estatus": ("FUNICO", "Estatus Tel 1", "Marca", "Tipo servicio", "Región", "Zona"),
    "entrevistas": ("FUNICO", "CESIT", "IPN"),
    "codificacion": ("FUNICO",),
    "historico": ("FUNICO", "Semana"),
    "catalogo_cesit": ("CESIT", "Tipo CESIT"),
}
CAMPOS_GENERADOS = {"SEMANA", "TIPO CESIT"}


class ErrorCorte(Exception):
    """Error de datos o de configuración que impide exportar el corte."""


def clave(valor):
    texto = " ".join(str(valor).upper().split())
    return "".join(c for c in unicodedata.normalize("NFD", texto) if not unicodedata.combining(c))


def vacio(valor):
    return valor is None or (isinstance(valor, str) and not valor.strip())


def identificador(valor, campo, contexto):
    if vacio(valor) or isinstance(valor, bool) or not isinstance(valor, (str, int, float)):
        raise ErrorCorte(f"{contexto}: {campo} debe contener un identificador.")
    if isinstance(valor, float):
        if not valor.is_integer():
            raise ErrorCorte(f"{contexto}: identificador {campo} inválido.")
        valor = int(valor)
    if isinstance(valor, int) and abs(valor) >= 10**15:
        raise ErrorCorte(f"{contexto}: guarda {campo} como texto para conservar su precisión.")
    return str(valor).strip().upper()


def entero(valor, minimo, maximo, contexto):
    if isinstance(valor, str) and re.fullmatch(r"[0-9]+", valor.strip()):
        valor = int(valor.strip())
    if isinstance(valor, float) and valor.is_integer():
        valor = int(valor)
    if type(valor) is not int or not minimo <= valor <= maximo:
        raise ErrorCorte(f"{contexto}: se esperaba un entero entre {minimo} y {maximo}.")
    return valor


def puntaje_ipn(valor, contexto):
    if isinstance(valor, str):
        respuesta = re.fullmatch(r"(10|[0-9])\s+[^\W\d_].*", valor.strip(), flags=re.DOTALL)
        if respuesta:
            valor = respuesta[1]
    return entero(valor, 0, 10, f"{contexto}, IPN")


def indice_columna(encabezados, origen, contexto):
    if isinstance(origen, dict):
        letra = origen["columna"]
        indice = column_index_from_string(letra) - 1
        if indice >= len(encabezados) or encabezados[indice] != clave(origen["encabezado"]):
            raise ErrorCorte(f"{contexto}: se esperaba {origen['encabezado']!r} en la columna {letra}.")
        return indice
    esperado = clave(origen)
    if encabezados.count(esperado) != 1:
        raise ErrorCorte(f"{contexto}: el encabezado {origen!r} debe aparecer una vez.")
    return encabezados.index(esperado)


def abrir_insumo(ruta, nombre):
    try:
        return load_workbook(ruta, read_only=True, data_only=True)
    except (OSError, BadZipFile, ValueError) as exc:
        raise ErrorCorte(f"{nombre}: no se pudo abrir {ruta.name}. {exc}") from exc


def inspeccionar_base(ruta, nombre, mes, spec):
    libro = abrir_insumo(ruta, nombre)
    try:
        candidatas = {}
        fila_encabezado = spec.get("fila_encabezado", 1)
        for hoja in libro.worksheets:
            filas = hoja.iter_rows(min_row=fila_encabezado, values_only=True)
            encabezado = [clave(celda) if not vacio(celda) else "" for celda in next(filas, ())]
            try:
                columnas = {
                    campo: indice_columna(encabezado, origen, hoja.title)
                    for campo, origen in spec["columnas"].items()
                }
                if "control_funico" in spec:
                    indice_columna(encabezado, spec["control_funico"], hoja.title)
            except ErrorCorte:
                continue
            if any(any(not vacio(fila[i]) for i in columnas.values()) for fila in filas):
                candidatas[hoja.title] = columnas

        preferida = spec["hoja"]
        if preferida in candidatas:
            seleccion = preferida
        elif len(candidatas) == 1:
            seleccion = next(iter(candidatas))
        else:
            motivo = "varias hojas coinciden con el formato" if candidatas else "no se encontró una hoja con datos y encabezados esperados"
            raise ErrorCorte(f"{ruta.name}: {motivo} para {nombre}.")

        anios = set()
        if nombre == "entrevistas":
            columna = candidatas[seleccion]["Fecha de captura"] + 1
            for fila, (valor,) in enumerate(libro[seleccion].iter_rows(
                min_row=fila_encabezado + 1, min_col=columna, max_col=columna, values_only=True
            ), start=fila_encabezado + 1):
                if vacio(valor):
                    continue
                try:
                    fecha = fecha_captura(valor)
                except ValueError as exc:
                    raise ErrorCorte(f"{ruta.name}, fila {fila}: fechacap no es una fecha válida.") from exc
                if fecha.month == mes:
                    anios.add(fecha.year)
        return seleccion, anios
    finally:
        libro.close()


def configurar_corte_automatico(opciones, raiz, bitacora, carpeta_entrada=None):
    bitacora["deteccion_automatica"] = True
    bitacora["fuente_semana_corte"] = "nombre_archivo"
    plantilla = raiz / opciones["plantilla"]
    config = json.loads(plantilla.read_text(encoding="utf-8-sig"))
    insumos = config["insumos"]

    def inspeccionar(ruta, nombre, mes):
        return inspeccionar_base(ruta, nombre, mes, insumos[nombre])

    entrada = carpeta_entrada if carpeta_entrada is not None else raiz / opciones["carpeta_entrada"]
    corte, archivos = seleccionar_corte(entrada, inspeccionar)
    original = config["corte"]
    periodo = f"{corte['anio']:04d}-{corte['mes']:02d}"
    mismo_mes = (corte["anio"], corte["mes"]) == (original["anio"], original["mes"])
    metas = config.get("metas_mensuales", {}) if mismo_mes else {}
    config["metas_mensuales"] = opciones.get("metas_por_periodo", {}).get(periodo, metas)
    config["corte"] = corte
    config.pop("validacion_esperada", None)
    for nombre, spec in insumos.items():
        if nombre in archivos:
            base = archivos[nombre]
            spec.update(archivo=str(base.ruta.resolve()), hoja=base.hoja)
        else:
            spec["archivo"] = str((plantilla.parent / spec["archivo"]).resolve())
    bitacora["insumos_detectados"] = {
        nombre: {"archivo": base.ruta.name, "hoja": base.hoja}
        for nombre, base in archivos.items()
    }
    bitacora["semana_anterior"] = corte["semana"] - 1 if corte["semana"] > 1 else None
    return config


def leer_tabla(raiz, nombre, spec):
    ruta = (raiz / spec["archivo"]).resolve()
    if ruta.suffix.lower() != ".xlsx":
        raise ErrorCorte(f"{nombre}: se esperaba un archivo .xlsx.")
    hoja = spec["hoja"]
    fila_encabezado = entero(spec.get("fila_encabezado", 1), 1, 1048576, f"{nombre}, fila de encabezado")
    mapeo = spec["columnas"]
    faltan = [campo for campo in CAMPOS[nombre] if campo not in mapeo]
    if faltan:
        raise ErrorCorte(f"{nombre}: faltan columnas en la configuración: {', '.join(faltan)}.")
    if nombre == "codificacion" and len(mapeo) < 2:
        raise ErrorCorte("codificacion: mapea al menos un campo además de FUNICO.")
    if len(set(map(clave, mapeo))) != len(mapeo):
        raise ErrorCorte(f"{nombre}: los nombres de salida del mapeo deben ser únicos.")

    libro = abrir_insumo(ruta, nombre)
    try:
        if hoja not in libro:
            raise ErrorCorte(f"{nombre}: hoja {hoja!r} ausente en {ruta.name}.")
        filas = libro[hoja].iter_rows(min_row=fila_encabezado, values_only=True)
        encabezados = [clave(celda) if not vacio(celda) else "" for celda in next(filas, ())]
        contexto = f"{nombre}, fila de encabezado {fila_encabezado}"
        indices = {destino: indice_columna(encabezados, origen, contexto) for destino, origen in mapeo.items()}
        if len(set(indices.values())) != len(indices):
            raise ErrorCorte(f"{nombre}: asigna una columna de origen distinta a cada campo.")
        llave = "CESIT" if nombre == "catalogo_cesit" else "FUNICO"
        control = None
        if "control_funico" in spec:
            if llave != "FUNICO":
                raise ErrorCorte(f"{nombre}: control_funico requiere una llave FUNICO.")
            control = indice_columna(encabezados, spec["control_funico"], contexto)
            if control == indices[llave]:
                raise ErrorCorte(f"{nombre}: control_funico debe referirse a otra columna.")
        registros = {}
        for num_fila, fila in enumerate(filas, start=fila_encabezado + 1):
            registro = {campo: fila[i] for campo, i in indices.items()}
            if all(vacio(valor) for valor in registro.values()):
                continue
            contexto = f"{nombre}, fila {num_fila}"
            registro[llave] = identificador(registro[llave], llave, contexto)
            if control is not None and registro[llave] != identificador(fila[control], llave, contexto):
                raise ErrorCorte(f"{contexto}: las columnas FUNICO difieren.")
            if registro[llave] in registros:
                raise ErrorCorte(f"{contexto}: {llave} duplicado.")
            for campo in CAMPOS[nombre]:
                if vacio(registro[campo]):
                    raise ErrorCorte(f"{contexto}: falta {campo}.")
            if nombre == "entrevistas":
                registro["CESIT"] = identificador(registro["CESIT"], "CESIT", contexto)
                registro["IPN"] = puntaje_ipn(registro["IPN"], contexto)
            registros[registro[llave]] = registro
        return registros
    finally:
        libro.close()


def mismas_llaves(esperadas, recibidas, contexto):
    faltantes = len(esperadas - recibidas)
    adicionales = len(recibidas - esperadas)
    if faltantes or adicionales:
        raise ErrorCorte(f"{contexto}: {faltantes} FUNICO faltantes y {adicionales} adicionales.")


def combinar(columnas, tabla, existentes):
    ocupados = {clave(campo) for campo in existentes}
    for campo in columnas:
        if campo == "FUNICO":
            continue
        encabezado = campo if clave(campo) not in ocupados else f"{tabla} - {campo}"
        if clave(encabezado) in ocupados:
            raise ErrorCorte(f"{tabla}: nombre de salida ambiguo para {campo!r}.")
        ocupados.add(clave(encabezado))
        yield campo, encabezado


def preparar(config, raiz, bitacora):
    corte = config["corte"]
    anio = entero(corte["anio"], 1900, 9999, "Año")
    mes = entero(corte["mes"], 1, 12, "Mes")
    ola = entero(corte["ola"], 1, 9999, "Ola")
    semana = entero(corte["semana"], 1, 5, "Semana")
    bitacora["corte"] = dict(anio=anio, mes=mes, ola=ola, semana=semana)
    fuente_semana = config.get("fuente_semana", "historico")
    if fuente_semana not in ("historico", "estatus"):
        raise ErrorCorte("fuente_semana debe ser historico o estatus.")
    bitacora["fuente_semana"] = fuente_semana
    specs = config["insumos"]
    obligatorios = ["estatus", "entrevistas", "codificacion"]
    if (semana > 1 and fuente_semana == "historico") or "historico" in specs:
        obligatorios.append("historico")
    if "catalogo_cesit" in specs:
        obligatorios.append("catalogo_cesit")
    tablas = {}
    for nombre in obligatorios:
        tablas[nombre] = leer_tabla(raiz, nombre, specs[nombre])
    estatus = tablas["estatus"]
    entrevistas = tablas["entrevistas"]
    codificacion = tablas["codificacion"]
    historico = tablas.get("historico", {})
    catalogo = tablas.get("catalogo_cesit")
    completas = {i for i, fila in estatus.items() if clave(fila["Estatus Tel 1"]) == "ENTREVISTA COMPLETA"}
    ids = set(entrevistas)
    bitacora["conteos"] = {
        "estatus": len(estatus),
        "completas_en_estatus": len(completas),
        "entrevistas_acumuladas": len(ids),
        "historico": len(historico),
        "codificacion_recibida": len(codificacion),
    }
    if not ids:
        raise ErrorCorte("El corte recibido contiene cero entrevistas completas.")
    mismas_llaves(ids, completas, "Entrevistas contra estatus de completa")
    perdidas = len(set(historico) - ids)
    if perdidas:
        raise ErrorCorte(f"El corte actual perdió {perdidas} FUNICO previamente reportados.")

    semanas = {
        i: entero(fila["Semana"], 1, semana - 1, "Semana en el histórico")
        for i, fila in historico.items()
    }
    if fuente_semana == "estatus":
        if "Semana de contacto" not in specs["estatus"]["columnas"]:
            raise ErrorCorte("estatus: mapea Semana de contacto para usarla como fuente de semana.")
        semanas_estatus = {
            i: entero(estatus[i]["Semana de contacto"], 1, semana, "Semana de contacto de una entrevista completa")
            for i in entrevistas
        }
        if "historico" in tablas and {i: s for i, s in semanas_estatus.items() if s < semana} != semanas:
            raise ErrorCorte("La semana de contacto discrepa del histórico de entrevistas ya reportadas.")
        semanas = semanas_estatus
    ids_semana = {i for i in ids if semanas.get(i, semana) == semana}
    bitacora["conteos"]["entrevistas_semanales"] = len(ids_semana)
    bitacora["conteos"]["entrevistas_semanas_previas"] = len(ids) - len(ids_semana)
    alcance = config.get("alcance_codificacion", "semanal")
    if alcance not in ("semanal", "acumulado"):
        raise ErrorCorte("alcance_codificacion debe ser semanal o acumulado.")
    ids_codificados = ids_semana if alcance == "semanal" else ids
    mismas_llaves(ids_codificados, set(codificacion), "Cobertura de la codificación")

    if catalogo is not None:
        sin_tipo = {fila["CESIT"] for fila in entrevistas.values()} - set(catalogo)
        if sin_tipo:
            raise ErrorCorte(f"Faltan {len(sin_tipo)} códigos CESIT distintos en el catálogo.")

    columnas_estatus = list(specs["estatus"]["columnas"])
    columnas_datos = list(combinar(specs["entrevistas"]["columnas"], "Entrevistas", columnas_estatus + ["Semana", "Tipo CESIT"]))
    campos_datos = columnas_estatus + ["Semana"] + [destino for _, destino in columnas_datos]
    if catalogo is not None:
        campos_datos.append("Tipo CESIT")
    columnas_codigos = list(combinar(specs["codificacion"]["columnas"], "Codificación", campos_datos))
    for campo in columnas_estatus:
        if clave(campo) in CAMPOS_GENERADOS:
            raise ErrorCorte(f"estatus: el campo {campo!r} se genera durante el proceso.")
    if any(origen != destino for origen, destino in columnas_datos if origen in {"CESIT", "IPN"}):
        raise ErrorCorte("Mapea CESIT e IPN en entrevistas para que sus columnas queden definidas una sola vez.")

    acumulado = []
    semanales = []
    codificadas = []
    por_marca_servicio = Counter()
    por_region = Counter()
    por_zona = Counter()
    por_semana = Counter()
    for i, entrevista in entrevistas.items():
        fila = dict(estatus[i])
        tipo = clave(fila["Tipo servicio"])
        if tipo not in SERVICIOS:
            raise ErrorCorte(f"Tipo de servicio fuera del catálogo de resumen: {fila['Tipo servicio']!r}.")
        fila["Tipo servicio"] = SERVICIOS[tipo]
        for campo in ("Marca", "Región", "Zona"):
            fila[campo] = clave(fila[campo])
        fila["Semana"] = semanas.get(i, semana)
        fila.update({destino: entrevista[origen] for origen, destino in columnas_datos})
        if catalogo is not None:
            fila["Tipo CESIT"] = catalogo[fila["CESIT"]]["Tipo CESIT"]
        acumulado.append(fila)
        if i in ids_semana:
            semanales.append(fila)
        if i in ids_codificados:
            codificadas.append(fila | {destino: codificacion[i][origen] for origen, destino in columnas_codigos})
        por_marca_servicio[fila["Marca"], fila["Tipo servicio"]] += 1
        por_region[fila["Región"]] += 1
        por_zona[fila["Zona"]] += 1
        por_semana[fila["Semana"]] += 1
    invalidos = [
        fila for fila in estatus.values()
        if clave(fila["Estatus Tel 1"]) in {"FUERA DE SERVICIO", "TELEFONO EQUIVOCADO"}
    ]
    bitacora["conteos"]["tel_invalidos"] = len(invalidos)
    bitacora["conteos"]["codificadas"] = len(codificadas)
    bitacora["entrevistas_por_semana"] = dict(sorted(por_semana.items()))
    bitacora["entrevistas_por_tipo_servicio"] = {
        s: sum(n for (_, servicio), n in por_marca_servicio.items() if servicio == s)
        for s in SERVICIOS.values()
    }
    esperados = config.get("validacion_esperada", {})
    for campo in ("entrevistas_acumuladas", "entrevistas_semanales"):
        if campo in esperados:
            esperado = entero(esperados[campo], 0, 1048575, f"Validación esperada, {campo}")
            if bitacora["conteos"][campo] != esperado:
                raise ErrorCorte(f"{campo}: se esperaban {esperado} y se obtuvieron {bitacora['conteos'][campo]}.")

    marcas = sorted({marca for marca, _ in por_marca_servicio})
    campos_codificados = campos_datos + [destino for _, destino in columnas_codigos]
    if config.get("formato_entregas", False):
        mes_nombre = MESES[mes - 1]
        metas = {
            clave(marca): entero(meta, 0, 1048575, f"Meta mensual, {marca}")
            for marca, meta in config.get("metas_mensuales", {}).items()
        }
        bitacora["codificada_formato"] = "previa del mes con los encabezados del entregable"
        bitacora["codificada_pendientes"] = ["histórico anual", "PILAR", "homologaciones"]
        if catalogo is None:
            bitacora["codificada_pendientes"].append("TIPO CESIT")
        bitacora["fuente_archivo_semanal"] = fuente_semana
        return {
            f"BDD CESIT Acumulada Sem {semana} {mes_nombre} {anio}.xlsx": armar_reporte(
                mes_nombre, anio, metas, acumulado, estatus, entrevistas, ids_semana, invalidos, list(SERVICIOS.values())
            ),
            f"{semana:02d} Carga Portal ITALIKA {mes_nombre.lower()} {anio}.xlsx": armar_portal(
                mes_nombre, anio, estatus, entrevistas, ids_semana, puntaje_ipn
            ),
            "BDD_CESIT_Codificada_PREVIA.xlsx": armar_codificada(
                mes_nombre, anio, acumulado, estatus, entrevistas, codificacion, puntaje_ipn, clave
            ),
        }
    columnas_portal = ["FUNICO", "CESIT", "IPN", "Marca", "Tipo servicio", "Semana"]
    return {
        "01_Reporte_acumulado.xlsx": [
            ("Por marca y servicio", ["Marca", *SERVICIOS.values(), "Total"], [
                [marca, *(por_marca_servicio[marca, servicio] for servicio in SERVICIOS.values()),
                 sum(por_marca_servicio[marca, servicio] for servicio in SERVICIOS.values())]
                for marca in marcas
            ] + [["Total", *bitacora["entrevistas_por_tipo_servicio"].values(), len(ids)]]),
            ("Por semana", ["Semana", "Entrevistas"], list(sorted(por_semana.items()))),
            ("Por región", ["Región", "Entrevistas"], list(sorted(por_region.items()))),
            ("Por zona", ["Zona", "Entrevistas"], list(sorted(por_zona.items()))),
            ("Estatus", columnas_estatus, estatus.values()),
            ("Tel Inválido", columnas_estatus, invalidos),
            ("E-Completas", campos_datos, semanales),
            ("IPN", ["FUNICO", "IPN"], semanales),
        ],
        "02_Portal_PREVIA.xlsx": [("Previa semanal", columnas_portal, semanales)],
        "03_Consolidado.xlsx": [("Corte acumulado", campos_datos, acumulado)],
        "04_Base_codificada.xlsx": [
            ("Entrevistas codificadas", campos_codificados, codificadas)
        ],
    }


def guardar_excel(ruta, hojas):
    libro = Workbook(write_only=True)
    for nombre, encabezados, filas, *formato in hojas:
        hoja = libro.create_sheet(nombre)
        formatos = formato[0] if formato else {}
        if callable(formatos):
            formatos(hoja, filas)
            continue
        if encabezados:
            hoja.freeze_panes = "A2"
            cabecera = []
            for indice, encabezado in enumerate(encabezados, start=1):
                hoja.column_dimensions[get_column_letter(indice)].width = max(18, min(len(encabezado) + 4, 42))
                celda = WriteOnlyCell(hoja, value=encabezado)
                celda.data_type = "s"
                celda.font = Font(color="FFFFFF", bold=True)
                celda.fill = PatternFill("solid", fgColor="243B55")
                cabecera.append(celda)
            hoja.append(cabecera)
        else:
            for columna, ancho in zip("ABCDEFG", (20, 48, 25, 20, 16, 16, 16)):
                hoja.column_dimensions[columna].width = ancho
        for fila in filas:
            valores = [fila.get(campo) for campo in encabezados] if isinstance(fila, dict) else fila
            celdas = []
            for i, valor in enumerate(valores, start=1):
                if isinstance(valor, str):
                    celda = WriteOnlyCell(hoja, value=valor)
                    celda.data_type = "s"
                    celdas.append(celda)
                elif i in formatos and valor is not None:
                    celda = WriteOnlyCell(hoja, value=valor)
                    celda.number_format = formatos[i]
                    celdas.append(celda)
                else:
                    celdas.append(valor)
            hoja.append(celdas)
    libro.save(ruta)


def procesar(config_path, carpeta_salida, carpeta_entrada=None):
    raiz = config_path.resolve().parent
    bitacora = {"modo": "simulacion", "configuracion": config_path.name, "estado": "error"}
    carpeta_salida.mkdir(parents=True, exist_ok=True)
    sufijo = f"{datetime.now():%Y%m%d_%H%M%S}_{uuid4().hex}"
    try:
        config = json.loads(config_path.read_text(encoding="utf-8-sig"))
        if "plantilla" in config:
            config = configurar_corte_automatico(config, raiz, bitacora, carpeta_entrada)
        elif carpeta_entrada is not None:
            raise ErrorCorte("--entrada se usa con la configuración automática.")
        archivos = preparar(config, raiz, bitacora)
        corte = bitacora["corte"]
        destino = carpeta_salida / f"SIMULACION_{corte['anio']:04d}-{corte['mes']:02d}_O{corte['ola']}_S{corte['semana']}_{sufijo}"
        with TemporaryDirectory(dir=carpeta_salida) as temporal:
            carpeta = Path(temporal) / "corte"
            carpeta.mkdir()
            for nombre, hojas in archivos.items():
                guardar_excel(carpeta / nombre, hojas)
            bitacora.update(estado="validado_localmente", archivos=list(archivos))
            (carpeta / "validacion.json").write_text(json.dumps(bitacora, indent=2, ensure_ascii=False), encoding="utf-8")
            carpeta.rename(destino)
    except (ErrorCorte, OSError, KeyError, ValueError, TypeError, AttributeError) as exc:
        mensaje = f"Falta una clave de configuración o de mapa: {exc}." if isinstance(exc, KeyError) else str(exc)
        bitacora.update(estado="error", error=mensaje)
        ruta_error = carpeta_salida / f"ERROR_{sufijo}.json"
        ruta_error.write_text(json.dumps(bitacora, indent=2, ensure_ascii=False), encoding="utf-8")
        print(f"Error: {mensaje}\nBitácora: {ruta_error}", file=sys.stderr)
        return 1
    conteos = bitacora["conteos"]
    print(f"Simulación validada: {conteos['entrevistas_acumuladas']} acumuladas, {conteos['entrevistas_semanales']} semanales.")
    print(f"Archivos: {destino}")
    return 0


def main():
    parser = argparse.ArgumentParser(description="Generador local de avances CESIT en modo simulación.")
    parser.add_argument("--config", type=Path, help="Ruta de una configuración alternativa.")
    parser.add_argument("--entrada", type=Path, help="Carpeta con las bases para la detección automática.")
    parser.add_argument("--salida", type=Path, help="Carpeta para los archivos generados.")
    args = parser.parse_args()
    proyecto = Path(__file__).resolve().parent
    config = args.config if args.config is not None else proyecto / "config.automatico.json"
    salida = args.salida if args.salida is not None else (
        proyecto / "salida_real" if args.config is None else Path("salida")
    )
    return procesar(config, salida, args.entrada)


if __name__ == "__main__":
    sys.exit(main())
