"""Genera el corte CESIT y actualiza el consolidado Dashboard por FUNICO."""
from __future__ import annotations

import argparse
from collections import Counter
from copy import deepcopy
from datetime import datetime
from hashlib import file_digest
from math import floor
import json
from pathlib import Path
import posixpath
import re
import shutil
import sys
import unicodedata
from textwrap import wrap
from tempfile import TemporaryDirectory
from uuid import uuid4
from xml.etree import ElementTree as ET
from xml.sax.saxutils import escape
from zipfile import ZipFile

from openpyxl import Workbook, load_workbook
from openpyxl.cell import WriteOnlyCell
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.workbook.properties import CalcProperties
from openpyxl.utils import get_column_letter
from openpyxl.utils.datetime import from_excel, to_excel
from main import (ErrorCorte, clave, configurar_corte_automatico, identificador,
                  guardar_excel, leer_tabla, puntaje_ipn, preparar, vacio)
from entregas import MESES
from periodos import MESES_NOMBRE

PROYECTO = Path(__file__).resolve().parent
COLUMNAS = (
    "funico", "p1", "p2", "P2_NETO1", "P2_SUBNETO1", "P2_NETO2",
    "P2_SUBNETO2", "P2_NETO3", "P2_SUBNETO3", "P2_NETO4", "P2_SUBNETO4",
    "IPN", None, "p5_1", "p5_2", "p5_3", "p5_4", "p5_5", "p5_6", "P6",
    "P6_NETO1", "P6_SUBNETO1", "P6_NETO2", "P6_SUBNETO2", "P6_NETO3",
    "P6_SUBNETO3", "Género", "Edad", "Ocupación", "Escolaridad",
    "txtbase", "folio", "fechareg", "fechaoff", "tiempo de entrega",
    "Tipo de Entrega", "modelo", "Pilar_2", "Servicios", "p7", "Uso",
    "Marca ", "no_cesit", "estatus_", "nomcesit", "ciudad", "Estado",
    "Zona", "Región", "MES", "Ano", "Mes",
)
MOTIVOS = tuple(c for c in COLUMNAS if c and ("_NETO" in c or "_SUBNETO" in c))
PUNTAJES = ("p1", "p5_1", "p5_2", "p5_4", "p5_5", "p5_6")
DIRECTAS = ("p2", "P6", "Género", "Edad", "Ocupación", "Escolaridad",
            "folio", "fechareg", "fechaoff", "modelo", "p7", "no_cesit",
            "estatus_", "nomcesit", "ciudad", "Estado", "Zona", "Región", "txtbase")
CATALOGOS = {"Ocupación": (2, 3), "Escolaridad": (6, 7), "Estado": (15, 16),
             "Zona": (18, 19), "Región": (22, 23), "Pilar_2": (26, 27)}
MAPA_CAMPOS = ("no_cesit", "nomcesit", "estatus_", "ciudad", "Estado", None,
               "Zona", "Región", "p1", "IPN", "txtbase", "p2", "MES")
MAPA_ENCABEZADOS = ("CESIT:", "NOMBRE CESIT:", "ESTATUS:", "CIUDAD:", "ESTADO:",
                   "C.P:", "ZONA:", "REGIÓN:", "Calificación", "Tipologia de Cliente",
                   "tipo de servicio", "verbalización", "MES")
MAPA_ANCHOS = (11, 43, 13, 26, 20, 12, 38, 22, 14, 22, 17, 76, 19)
NS = {"m": "http://schemas.openxmlformats.org/spreadsheetml/2006/main",
      "r": "http://schemas.openxmlformats.org/officeDocument/2006/relationships"}


def modelo_clave(valor):
    return "".join(str(valor).upper().split()) if not vacio(valor) else ""


def clasificar_pilar(modelo):
    """Clasifica HUNK, modelos vacíos y el primer número de los demás modelos."""
    if vacio(modelo):
        return "No encontrado"
    if isinstance(modelo, bool):
        return None
    if "HUNK" in str(modelo).upper():
        return "Hero"
    numero = re.search(r"[0-9]+", str(modelo))
    if numero is None:
        return None
    cilindrada = int(numero.group())
    if cilindrada <= 249:
        return 1
    if cilindrada <= 299:
        return 2
    return 3


def periodo(corte):
    return corte["anio"], corte["mes"]


def nombre_normalizado(ruta):
    return " ".join(re.sub(r"[_-]+", " ", clave(ruta.stem).casefold()).split())


def periodo_consolidado(ruta):
    nombre = nombre_normalizado(ruta)
    meses = {MESES_NOMBRE[p] for p in re.findall(r"[a-z]+", nombre) if p in MESES_NOMBRE}
    anios = {int(n) for n in re.findall(r"\b((?:19|20|21)\d{2})\b", nombre)}
    semanas = {int(n) for n in re.findall(r"\bsem(?:ana)?\.?\s*(\d{1,2})\b", nombre)}
    if len(meses) != 1 or len(anios) != 1 or len(semanas) > 1:
        return None
    semana = next(iter(semanas), 0)
    if semana not in range(6):
        return None
    return next(iter(anios)), next(iter(meses)), semana


def detectar_consolidado(entrada, corte):
    """Selecciona el histórico más reciente compatible con el corte detectado."""
    carpetas = tuple(dict.fromkeys((entrada.resolve(), PROYECTO.resolve())))
    candidatos = {}
    for carpeta in carpetas:
        for ruta in carpeta.glob("*"):
            nombre = nombre_normalizado(ruta)
            if (ruta.is_file() and ruta.suffix.casefold() == ".xlsx"
                    and not ruta.name.startswith("~$")
                    and nombre.startswith(("consolidado cesit dashboard", "consolidado dashboard"))
                    and "formulado" not in nombre):
                candidatos.setdefault(ruta.resolve(), ruta)
    if not candidatos:
        ubicaciones = "\n".join(f"  {c}" for c in carpetas)
        raise ErrorCorte(
            "No se encontró el consolidado histórico del Dashboard. Carpetas revisadas:\n"
            f"{ubicaciones}\n"
            "Coloca allí el archivo Consolidado Cesit Dashboard del corte anterior, "
            "o indica su ubicación con --consolidado."
        )

    limite = (corte["anio"], corte["mes"], corte["semana"])
    fechados = []
    sin_periodo = []
    for ruta in candidatos.values():
        fecha = periodo_consolidado(ruta)
        if fecha is None:
            sin_periodo.append(ruta)
        elif fecha <= limite:
            fechados.append((fecha, ruta))

    if fechados:
        ultima_fecha = max(fecha for fecha, _ in fechados)
        finalistas = [ruta for fecha, ruta in fechados if fecha == ultima_fecha]
    else:
        finalistas = sin_periodo
    if not finalistas:
        nombres = "\n".join(f"  {ruta.name}" for ruta in candidatos.values())
        raise ErrorCorte(f"Los consolidados encontrados son posteriores al corte:\n{nombres}")
    if len(finalistas) == 1:
        return finalistas[0].resolve()

    # Una copia idéntica del mismo consolidado puede existir en ambas carpetas.
    # Si las versiones difieren, el usuario debe indicar cuál es la definitiva.
    huellas = set()
    for ruta in finalistas:
        with ruta.open("rb") as archivo:
            huellas.add(file_digest(archivo, "sha256").digest())
    if len(huellas) == 1:
        return finalistas[0].resolve()
    nombres = "\n".join(f"  {ruta}" for ruta in finalistas)
    raise ErrorCorte(
        f"Hay consolidaciones distintas para el mismo corte histórico:\n{nombres}\n"
        "Selecciona el archivo definitivo con --consolidado."
    )


def leer_consolidado(ruta):
    libro = load_workbook(ruta, read_only=True, data_only=False)
    try:
        if "Hoja1" not in libro or "Hoja2" not in libro:
            raise ErrorCorte("El consolidado requiere Hoja1 y Hoja2.")
        filas = libro["Hoja1"].iter_rows(values_only=True)
        encabezados = next(filas, ())
        if tuple(clave(x) if x is not None else None for x in encabezados[:52]) != tuple(
                clave(x) if x is not None else None for x in COLUMNAS):
            raise ErrorCorte("Hoja1 no tiene los 52 encabezados del consolidado Dashboard.")
        historico = {}
        modelos_previos = {}
        ultima = 1
        for num, fila in enumerate(filas, 2):
            if all(vacio(x) for x in fila):
                continue
            if any(not vacio(x) for x in fila[52:]):
                raise ErrorCorte(f"Hoja1 fila {num}: hay datos adicionales fuera de A:AZ.")
            id_ = identificador(fila[0], "FUNICO", f"Consolidado fila {num}")
            if id_ in historico:
                raise ErrorCorte(f"Consolidado fila {num}: FUNICO duplicado.")
            try:
                historico[id_] = (int(fila[50]), int(fila[51]))
            except (TypeError, ValueError) as exc:
                raise ErrorCorte(f"Consolidado fila {num}: año o mes inválido.") from exc
            ultima = num
            modelo, pilar = modelo_clave(fila[36]), fila[37]
            if modelo and pilar in (1, 2, 3, "1", "2", "3", "Hero"):
                modelos_previos.setdefault(modelo, set()).add(pilar)
        catalogos = {campo: {} for campo in CATALOGOS}
        for fila in libro["Hoja2"].iter_rows(min_row=2, max_col=27, values_only=True):
            for campo, (a, b) in CATALOGOS.items():
                llave, valor = fila[a - 1], fila[b - 1]
                if not vacio(llave) and not vacio(valor):
                    k = modelo_clave(llave) if campo == "Pilar_2" else clave(llave)
                    catalogos[campo].setdefault(k, valor)
        # Las correcciones previas de un modelo sin entrada en Hoja2 también
        # son utilizables cuando todas las filas históricas coinciden.
        for modelo, pilares in modelos_previos.items():
            if len(pilares) == 1:
                catalogos["Pilar_2"].setdefault(modelo, next(iter(pilares)))
        return historico, ultima, catalogos, libro.epoch
    finally:
        libro.close()


def convertir_fecha(valor, epoch, contexto):
    if isinstance(valor, (int, float)) and not isinstance(valor, bool):
        valor = from_excel(valor, epoch)
    if not isinstance(valor, datetime):
        raise ErrorCorte(f"{contexto}: fecha de registro o cierre inválida.")
    return valor


def producir_fila(id_, cod, ent, corte, catalogos, epoch, fila, alertas):
    contexto = f"Codificación, FUNICO en fila de salida {fila}"
    datos = {campo: cod[campo] for campo in DIRECTAS}
    datos["funico"] = id_
    for campo in MOTIVOS:
        datos[campo] = 0 if vacio(cod[campo]) else cod[campo]
    for campo in PUNTAJES:
        datos[campo] = puntaje_ipn(cod[campo], f"{contexto}, {campo}")
    if datos["p1"] != ent["IPN"]:
        raise ErrorCorte(f"{contexto}: el IPN de la entrevista y la codificación difieren.")
    if identificador(cod["no_cesit"], "CESIT", contexto) != ent["CESIT"]:
        raise ErrorCorte(f"{contexto}: el CESIT de la entrevista y la codificación difieren.")
    p1 = datos["p1"]
    datos["IPN"] = "Detractor" if p1 <= 6 else "Pasivo" if p1 <= 8 else "Promotor"
    datos["Marca "] = clave(ent["Marca"])
    datos["Uso"] = cod["USO"]
    datos["Servicios"] = str(cod["tserv"]).title() if not vacio(cod["tserv"]) else None
    cesit = ent["CESIT"]
    datos["no_cesit"] = int(cesit) if cesit.isdecimal() and not cesit.startswith("0") else cesit
    tipos = {"GARANTIAS": "Garantías", "REPARACIONES": "Reparaciones", "SERVICIOS": "Servicios"}
    tipo = clave(cod["txtbase"])
    if tipo not in tipos:
        raise ErrorCorte(f"{contexto}: tipo de servicio no reconocido.")
    datos["txtbase"] = tipos[tipo]
    for campo in ("fechareg", "fechaoff"):
        datos[campo] = convertir_fecha(cod[campo], epoch, contexto)
    delta = (datos["fechaoff"] - datos["fechareg"]).total_seconds() / 86400
    datos["tiempo de entrega"] = delta
    dias = floor(delta + 0.5)
    datos["Tipo de Entrega"] = ("Entrega el mismo día" if dias < 1 else
                               "Entrega de 1 a 3 días" if dias <= 3 else "Entrega más de 3 días")
    if delta < 0:
        alertas.append({"fila": fila, "campo": "tiempo de entrega", "valor": delta})
    datos["modelo"] = modelo_clave(cod["modelo"])
    modelo = datos["modelo"]
    pilar = clasificar_pilar(cod["modelo"])
    # HUNK y los modelos vacíos tienen prioridad sobre la regla numérica.
    # Los otros modelos sin número conservan su tratamiento de catálogo.
    if pilar is None:
        pilar = catalogos["Pilar_2"].get(modelo, "No encontrado")
    datos["Pilar_2"] = pilar
    if datos["Pilar_2"] in ("No encontrado", "Sin información"):
        alertas.append({"fila": fila, "campo": "Pilar_2", "valor": modelo or "(vacío)"})
    for campo in ("Ocupación", "Escolaridad", "Estado", "Zona", "Región"):
        valor = datos[campo]
        if vacio(valor):
            continue
        normalizado = catalogos[campo].get(clave(valor))
        if normalizado is None:
            alertas.append({"fila": fila, "campo": campo, "valor": str(valor)})
        else:
            datos[campo] = normalizado
    datos.update(MES=f"{MESES[corte['mes'] - 1].lower()}_{corte['anio']}",
                 Ano=corte["anio"], Mes=corte["mes"])
    return tuple(datos.get(campo) for campo in COLUMNAS)


def ruta_hoja(zip_):
    libro = ET.fromstring(zip_.read("xl/workbook.xml"))
    hojas = libro.find("m:sheets", NS)
    id_ = next(h.attrib[f"{{{NS['r']}}}id"] for h in hojas if h.get("name") == "Hoja1")
    relaciones = ET.fromstring(zip_.read("xl/_rels/workbook.xml.rels"))
    objetivo = next(e.get("Target") for e in relaciones if e.get("Id") == id_)
    return objetivo.lstrip("/") if objetivo.startswith("/") else posixpath.normpath(posixpath.join("xl", objetivo))


def estilos_fila(xml, numero):
    estilos = {}
    for match in re.finditer(rb'<c\b([^>]*)>', xml):
        coord = re.search(rb'\br="([A-Z]+)(\d+)"', match[1])
        estilo = re.search(rb'\bs="(\d+)"', match[1])
        if coord and estilo and int(coord[2]) == numero:
            estilos[coord[1].decode()] = estilo[1].decode()
    return estilos


def xml_filas(filas, inicio, estilos, epoch):
    partes = []
    for num, fila in enumerate(filas, inicio):
        partes.append(f'<row r="{num}" spans="1:52">')
        for j, valor in enumerate(fila, 1):
            if valor is None:
                continue
            letra = get_column_letter(j)
            estilo = estilos.get(letra)
            attrs = f'r="{letra}{num}"' + (f' s="{estilo}"' if estilo else "")
            if isinstance(valor, datetime):
                # El estilo de fecha del consolidado conserva su visualización.
                if estilo:
                    partes.append(f'<c {attrs}><v>{to_excel(valor, epoch):.15g}</v></c>')
                else:
                    partes.append(f'<c {attrs} t="d"><v>{valor.isoformat()}</v></c>')
            elif isinstance(valor, bool):
                partes.append(f'<c {attrs} t="b"><v>{int(valor)}</v></c>')
            elif isinstance(valor, (int, float)):
                partes.append(f'<c {attrs}><v>{valor}</v></c>')
            else:
                texto = escape(str(valor))
                partes.append(f'<c {attrs} t="inlineStr"><is><t xml:space="preserve">{texto}</t></is></c>')
        partes.append("</row>")
    return "".join(partes).encode("utf-8")


def ampliar_ref(xml, etiqueta, anterior, nueva):
    def cambiar(match):
        inicio, fin_col, fin_fila = match[1], match[2], int(match[3])
        return inicio + fin_col + str(max(fin_fila, nueva)).encode() + b'"' if fin_fila >= anterior else match[0]
    return re.sub(rb'(<'+etiqueta+rb'\b[^>]*\bref="A1:)([A-Z]+)(\d+)"', cambiar, xml)


def escribir_consolidado(origen, destino, ultima, filas, epoch):
    if not filas:
        shutil.copyfile(origen, destino)
        return
    nueva = ultima + len(filas)
    if nueva > 1048576:
        raise ErrorCorte("Hoja1 superaría el límite de filas de Excel.")
    with ZipFile(origen) as fuente, ZipFile(destino, "w") as salida:
        nombre = ruta_hoja(fuente)
        xml = fuente.read(nombre)
        if b"</sheetData>" not in xml:
            raise ErrorCorte("Hoja1 tiene un formato XML no compatible.")
        cabecera, resto = xml.split(b"</sheetData>", 1)
        patron = rb'<row\b[^>]*\br="(\d+)"[^>]*(?:/>|>.*?</row>)'
        # Solo se inspecciona la última fila y las filas vacías posteriores.
        m = re.search(rb'<row\b[^>]*\br="'+str(ultima).encode()+rb'"(?=\s|>)[^>]*>.*?</row>', cabecera, re.DOTALL)
        if not m:
            raise ErrorCorte("No se encontró la última fila del consolidado.")
        estilos = estilos_fila(m[0], ultima) if ultima > 1 else {}
        for col, alternativa in (("G", "E"), ("I", "E"), ("K", "E")):
            if col not in estilos and alternativa in estilos:
                estilos[col] = estilos[alternativa]
        posteriores = cabecera[m.end():]
        # Las filas preformateadas que queden debajo se conservan.
        posteriores = re.sub(patron, lambda r: b"" if ultima < int(r[1]) <= nueva else r[0],
                             posteriores, flags=re.DOTALL)
        if b"<tableParts" in resto:
            raise ErrorCorte("Hoja1 contiene una tabla de Excel. Se requiere el formato de rango del consolidado suministrado.")
        xml = (cabecera[:m.end()] + xml_filas(filas, ultima + 1, estilos, epoch)
               + posteriores + b"</sheetData>" + resto)
        xml = ampliar_ref(xml, b"dimension", ultima, nueva)
        xml = ampliar_ref(xml, b"autoFilter", ultima, nueva)
        # Se conserva sin transformación el resto del paquete: hojas de catálogo,
        # etiquetas, estilos, propiedades y cachés de fórmulas existentes.
        for info in fuente.infolist():
            if info.filename == nombre:
                salida.writestr(info, xml)
            else:
                with fuente.open(info) as lectura, salida.open(info, "w") as escritura:
                    shutil.copyfileobj(lectura, escritura)


def detectar_base_clientes(entrada):
    """El catálogo de CESIT es independiente del mes de las entrevistas."""
    candidatos = {}
    for carpeta in dict.fromkeys((entrada.resolve(), PROYECTO.resolve())):
        for ruta in carpeta.glob("*"):
            if (ruta.is_file() and ruta.suffix.lower() == ".xlsx"
                    and not ruta.name.startswith("~$")
                    and nombre_normalizado(ruta).startswith("base de clientes")):
                candidatos.setdefault(ruta.resolve(), ruta)
    if not candidatos:
        raise ErrorCorte("No se encontró la Base de Clientes para Mapa ITALIKA. "
                         "Colócala en datos_reales o indica su ruta mediante --base-clientes. "
                         "Usa --sin-mapa si hoy solo necesitas los otros cuatro reportes.")
    rutas = list(candidatos.values())
    if len(rutas) == 1:
        return rutas[0].resolve()
    fechadas = [(periodo_consolidado(ruta), ruta) for ruta in rutas]
    # No se presupone que un catálogo sin fecha sea anterior o posterior a los demás.
    if all(fecha is not None for fecha, _ in fechadas):
        ultima = max(fecha for fecha, _ in fechadas)
        rutas = [ruta for fecha, ruta in fechadas if fecha == ultima]
    if len(rutas) == 1:
        return rutas[0].resolve()
    huellas = set()
    for ruta in rutas:
        with ruta.open("rb") as archivo:
            huellas.add(file_digest(archivo, "sha256").digest())
    if len(huellas) == 1:
        return rutas[0].resolve()
    raise ErrorCorte("Hay varias Bases de Clientes posibles. Selecciona la definitiva con "
                     "--base-clientes:\n" + "\n".join(str(ruta) for ruta in rutas))


def texto_cruce(valor):
    """Limpia marcas invisibles y variantes de caracteres de archivos Excel."""
    texto = unicodedata.normalize("NFKC", str(valor))
    return re.sub(r"[\u200b\u200c\u200d\u2060\ufeff]", "", texto).strip()


def entero_texto(valor):
    """Acepta únicamente representaciones inequívocas de enteros no negativos."""
    texto = texto_cruce(valor)
    # Un apóstrofo literal puede llegar desde una exportación de Excel. El
    # propio formato de texto de Excel no lo incluye en el valor de la celda.
    if texto.startswith("'"):
        texto = texto[1:].strip()
    m = re.fullmatch(r"([0-9]+)(?:[.,]0{1,2})?", texto)
    return int(m[1]) if m else None


def llave_cesit(valor):
    """Normaliza CESIT numérico o texto sin cambiar el valor de salida de Dashboard."""
    if vacio(valor):
        return None
    try:
        texto = identificador(valor, "CESIT", "Mapa ITALIKA")
    except ErrorCorte:
        return None
    texto = texto_cruce(texto)
    if not texto:
        return None
    numero = entero_texto(texto)
    return str(numero) if numero is not None else texto


def codigo_postal(valor):
    """Entrega cinco dígitos como texto, incluidos ceros a la izquierda."""
    if vacio(valor) or isinstance(valor, bool):
        return None
    if isinstance(valor, float):
        if not valor.is_integer():
            return None
        valor = int(valor)
    numero = entero_texto(valor)
    if numero is None or not 1 <= numero <= 99999:
        return None
    return f"{numero:05d}"


def leer_catalogo_cp(ruta, *, detalles=None):
    if not ruta.is_file() or ruta.suffix.casefold() != ".xlsx":
        raise ErrorCorte("La Base de Clientes debe ser un archivo .xlsx existente.")
    libro = load_workbook(ruta, read_only=True, data_only=True)
    try:
        nombres = [nombre for nombre in libro.sheetnames if clave(nombre) == "BASE ACTUALIZADA"]
        if len(nombres) != 1:
            raise ErrorCorte(f"{ruta.name}: requiere una hoja BASE ACTUALIZADA.")
        filas = libro[nombres[0]].iter_rows(values_only=True)
        titulos = [re.sub(r"[^A-Z0-9]", "", clave(v)) if not vacio(v) else ""
                   for v in next(filas, ())]
        indices_cesit = [i for i, h in enumerate(titulos) if h in ("CESIT", "NOCESIT")]
        indices_cp = [i for i, h in enumerate(titulos) if h in ("CP", "CODIGOPOSTAL")]
        if len(indices_cesit) != 1 or len(indices_cp) != 1:
            raise ErrorCorte("BASE ACTUALIZADA requiere una columna CESIT y una columna CP inequívocas.")
        i_cesit, i_cp = indices_cesit[0], indices_cp[0]
        cp_por_cesit = {}
        primera_coincidencia = {}
        filas_catalogo = 0
        sin_cesit = 0
        cp_invalidos = 0
        for num_fila, fila in enumerate(filas, 2):
            if all(vacio(v) for v in fila):
                continue
            filas_catalogo += 1
            cesit = llave_cesit(fila[i_cesit])
            if cesit is None:
                sin_cesit += 1
                continue
            cp = codigo_postal(fila[i_cp])
            if detalles is not None:
                detalles.setdefault(cesit, []).append({
                    "fila_catalogo": num_fila,
                    "cesit_original": str(fila[i_cesit]),
                    "cp_original": None if vacio(fila[i_cp]) else str(fila[i_cp]),
                    "cp_normalizado": cp,
                })
            valores = cp_por_cesit.setdefault(cesit, set())
            if cp is not None:
                valores.add(cp)
                # Equivale a BUSCARV para coincidencias con CP válido: respeta
                # el orden físico del catálogo y nunca sustituye el primero.
                primera_coincidencia.setdefault(cesit, {"cp": cp, "fila_catalogo": num_fila})
            elif not vacio(fila[i_cp]):
                cp_invalidos += 1
        catalogo = {cesit: dato["cp"] for cesit, dato in primera_coincidencia.items()}
        conflictos = {cesit: sorted(valores) for cesit, valores in cp_por_cesit.items()
                      if len(valores) > 1}
        resumen = {"archivo": ruta.name, "hoja": nombres[0], "filas_catalogo": filas_catalogo,
                   "cesit_catalogo": len(cp_por_cesit), "cesit_cp_validos": len(catalogo),
                   "filas_catalogo_sin_cesit": sin_cesit, "cp_invalidos": cp_invalidos,
                   "cesit_cp_en_conflicto": conflictos,
                   "regla_cp_duplicado": "primera_coincidencia_valida_en_orden_de_hoja",
                   "cesit_cp_resueltos_primera_coincidencia": {
                       cesit: primera_coincidencia[cesit] for cesit in conflictos}}
        return catalogo, resumen
    finally:
        libro.close()


def nombre_mapa(corte):
    return f"Mapa ITALIKA {MESES[corte['mes']-1].lower()} {corte['anio']} semana {corte['semana']}.xlsx"


def crear_hoja_mapa(corte):
    """Conserva únicamente el encabezado verde, como primera fila."""
    libro = Workbook(write_only=True)
    libro.calculation = CalcProperties(calcMode="autoNoTable", iterate=True, iterateCount=100, iterateDelta=0.001)
    hoja = libro.create_sheet(f"semana {corte['semana']} {MESES[corte['mes']-1][:3].lower()} {corte['anio']}")
    hoja.freeze_panes = "A2"
    for indice, ancho in enumerate(MAPA_ANCHOS, 1):
        hoja.column_dimensions[get_column_letter(indice)].width = ancho
    hoja.row_dimensions[1].height = 24
    verde = PatternFill("solid", fgColor="00B050")
    celdas = []
    for valor in MAPA_ENCABEZADOS:
        celda = WriteOnlyCell(hoja, value=valor)
        celda.fill = verde
        celda.font = Font(name="Calibri", size=9, bold=True, color="FFFFFF")
        celda.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        celdas.append(celda)
    hoja.append(celdas)
    return libro, hoja


def altura_fila_mapa(valores):
    """Estima las líneas visibles de cada celda con ajuste de texto.

    Excel limita la altura de una fila a 409 puntos. Se consideran todas
    las columnas y los saltos de línea, no solamente la verbalización.
    """
    lineas = 1
    for valor, ancho in zip(valores, MAPA_ANCHOS):
        if vacio(valor):
            continue
        capacidad = max(1, ancho - 2)
        texto = str(valor).replace("\r\n", "\n").replace("\r", "\n")
        cantidad = sum(max(1, len(wrap(parte, width=capacidad))) for parte in texto.split("\n"))
        lineas = max(lineas, cantidad)
    return min(409, max(15, 12 * lineas + 3))


def generar_mapa_italika(consolidado, base_clientes, salida, corte):
    """Extrae el mes del corte; no exporta el mapa si algún CESIT carece de CP válido."""
    detalles_catalogo = {}
    catalogo, control = leer_catalogo_cp(base_clientes, detalles=detalles_catalogo)
    fuente = load_workbook(consolidado, read_only=True, data_only=True)
    faltantes = Counter()
    conflictos_usados = Counter()
    detalles_faltantes = []
    sin_cesit = 0
    con_cp = 0
    ids = set()
    fuente_filas = 0
    registros = []
    indices = [COLUMNAS.index(campo) if campo is not None else None for campo in MAPA_CAMPOS]
    try:
        filas = fuente["Hoja1"].iter_rows(values_only=True)
        encabezado = next(filas, ())
        if tuple(clave(v) if v is not None else None for v in encabezado[:52]) != tuple(
                clave(v) if v is not None else None for v in COLUMNAS):
            raise ErrorCorte("El Dashboard generado no tiene las columnas de Hoja1 requeridas por Mapa ITALIKA.")
        for n, fila in enumerate(filas, 2):
            if all(vacio(v) for v in fila):
                continue
            fuente_filas += 1
            funico = identificador(fila[0], "FUNICO", f"Mapa ITALIKA, fila Dashboard {n}")
            if funico in ids:
                raise ErrorCorte(f"Mapa ITALIKA: FUNICO duplicado en fila Dashboard {n}.")
            ids.add(funico)
            anio, mes = int(fila[50]), int(fila[51])
            if not 1 <= mes <= 12:
                raise ErrorCorte(f"Mapa ITALIKA: mes inválido en fila Dashboard {n}.")
            if (anio, mes) != periodo(corte):
                continue
            valores = [fila[indice] if indice is not None else None for indice in indices]
            cesit = llave_cesit(valores[0])
            cp = catalogo.get(cesit)
            if cp is None:
                if cesit is None:
                    sin_cesit += 1
                else:
                    faltantes[cesit] += 1
                coincidencias = detalles_catalogo.get(cesit, [])
                if cesit is None:
                    motivo = "CESIT vacío o inválido en Dashboard"
                elif not coincidencias:
                    motivo = "CESIT no aparece en BASE ACTUALIZADA"
                elif any(c["cp_original"] is not None for c in coincidencias):
                    motivo = "CP presente pero inválido en BASE ACTUALIZADA"
                else:
                    motivo = "CP vacío o fórmula sin resultado guardado en BASE ACTUALIZADA"
                detalles_faltantes.append({
                    "fila_dashboard": n, "cesit": cesit,
                    "cesit_original": None if vacio(valores[0]) else str(valores[0]),
                    "motivo": motivo, "coincidencias_catalogo": coincidencias,
                })
            else:
                con_cp += 1
                if cesit in control["cesit_cp_en_conflicto"]:
                    conflictos_usados[cesit] += 1
            valores[5] = cp
            registros.append(valores)
            if len(registros) > 1048575:
                raise ErrorCorte("Mapa ITALIKA superaría el límite de filas de Excel.")
    finally:
        fuente.close()

    total = len(registros)
    resumen = {**control, "alcance": "mes del corte", "periodo": f"{corte['anio']:04d}-{corte['mes']:02d}",
               "filas_dashboard": fuente_filas, "filas_mapa": total,
               "filas_con_cp": con_cp, "filas_sin_cp": total - con_cp,
               "filas_sin_cesit": sin_cesit, "cesit_sin_cp": dict(sorted(faltantes.items())),
               "detalle_cp_faltante": detalles_faltantes,
               "cesit_cp_conflictos_usados": {
                   cesit: {**control["cesit_cp_resueltos_primera_coincidencia"][cesit],
                           "entrevistas": cantidad}
                   for cesit, cantidad in conflictos_usados.items()},
               "archivo_mapa": None}
    if total != con_cp:
        resumen.update(estado="no_generado", motivo="Existen entrevistas sin un código postal válido.")
        return resumen
    if total == 0:
        resumen.update(estado="no_generado", motivo="El Dashboard no contiene entrevistas del mes del corte.")
        return resumen

    libro, hoja = crear_hoja_mapa(corte)
    cuerpo = Font(name="Calibri", size=9, color="000000")
    izquierda = Alignment(horizontal="left", vertical="center", wrap_text=True)
    centro = Alignment(horizontal="center", vertical="center", wrap_text=True)
    for num, valores in enumerate(registros, 2):
        celdas = []
        for j, valor in enumerate(valores, 1):
            celda = WriteOnlyCell(hoja, value=valor)
            if isinstance(valor, str):
                celda.data_type = "s"  # Incluso una verbalización que empiece con = es texto.
            celda.font = cuerpo
            celda.alignment = centro if j in (1, 3, 6, 9, 13) else izquierda
            if j == 6:
                celda.number_format = "@"
            celdas.append(celda)
        hoja.row_dimensions[num].height = altura_fila_mapa(valores)
        hoja.append(celdas)
    nombre = nombre_mapa(corte)
    # Exportación atómica: no deja un archivo incompleto en la carpeta del corte.
    with TemporaryDirectory(dir=salida) as temporal:
        destino = Path(temporal) / nombre
        libro.save(destino)
        libro.close()
        destino.replace(salida / nombre)
    resumen.update(estado="generado", archivo_mapa=nombre)
    return resumen


def actualizar_dashboard(entrada, consolidado, salida, datos, *, generar_reportes=False,
                         incluir_mapa=False, base_clientes=None):
    config = configurar_corte_automatico(
        json.loads((PROYECTO / "config.automatico.json").read_text(encoding="utf-8-sig")),
        PROYECTO, datos, entrada)
    corte = config["corte"]
    automatico = consolidado is None
    if automatico:
        consolidado = detectar_consolidado(entrada, corte)
    datos["consolidado_detectado"] = str(consolidado)
    print(f"Consolidado seleccionado: {consolidado}")
    archivos = preparar(config, PROYECTO, datos)
    documentos = []
    if generar_reportes:
        for nombre, hojas in archivos.items():
            print(f"Generando: {nombre}", flush=True)
            guardar_excel(salida / nombre, hojas)
            documentos.append(nombre)
    del archivos
    specs = config["insumos"]
    spec_cod = deepcopy(specs["codificacion"])
    spec_cod["columnas"].update({campo: campo for campo in DIRECTAS + PUNTAJES + ("USO", "tserv")})
    codigos = leer_tabla(PROYECTO, "codificacion", spec_cod)
    spec_ent = deepcopy(specs["entrevistas"])
    spec_ent["columnas"]["Marca"] = "Marca"
    entrevistas = leer_tabla(PROYECTO, "entrevistas", spec_ent)
    libro = load_workbook(spec_cod["archivo"], read_only=True, data_only=True)
    try:
        epoch_cod = libro.epoch
    finally:
        libro.close()
    historico, ultima, catalogos, epoch = leer_consolidado(consolidado)
    if automatico and any(p > periodo(corte) for p in historico.values()):
        raise ErrorCorte("El consolidado seleccionado contiene registros de un mes posterior al corte.")
    coincidencias = set(codigos) & set(historico)
    if any(historico[i] != periodo(corte) for i in coincidencias):
        raise ErrorCorte("Hay FUNICO del corte que ya pertenecen a otro periodo del consolidado.")
    perdidas = set(i for i, p in historico.items() if p == periodo(corte)) - set(codigos)
    if config.get("alcance_codificacion") == "acumulado" and perdidas:
        raise ErrorCorte(f"El corte acumulado no incluye {len(perdidas)} FUNICO de ese mes que ya estaban en el consolidado.")
    alertas = []
    filas = [producir_fila(i, cod, entrevistas[i], corte, catalogos, epoch_cod,
                          ultima + n, alertas)
             for n, (i, cod) in enumerate(((i, c) for i, c in codigos.items() if i not in historico), 1)]
    datos["dashboard"] = {"consolidado": consolidado.name,
                          "filas_historicas": len(historico), "ultima_fila_anterior": ultima,
                          "filas_existentes_en_corte": len(coincidencias), "filas_agregadas": len(filas),
                          "primera_fila_nueva": ultima + 1 if filas else None,
                          "ultima_fila_final": ultima + len(filas),
                          "total_registros": len(historico) + len(filas),
                          "alertas_revision": alertas,
                          "resumen_alertas": dict(Counter(a["campo"] for a in alertas))}
    nombre = (f"Consolidado Cesit Dashboard_{MESES[corte['mes']-1]}_"
              f"{corte['anio']}_Semana {corte['semana']}.xlsx")
    print(f"Generando: {nombre}", flush=True)
    escribir_consolidado(consolidado, salida / nombre, ultima, filas, epoch)
    datos["dashboard"]["archivo"] = nombre
    datos["archivos"] = documentos + [nombre]
    if incluir_mapa:
        print("Validando: Mapa ITALIKA", flush=True)
        try:
            base_clientes = base_clientes or detectar_base_clientes(entrada)
            datos["base_clientes_detectada"] = str(base_clientes)
            print(f"Base de Clientes seleccionada: {base_clientes}", flush=True)
            mapa = generar_mapa_italika(salida / nombre, base_clientes, salida, corte)
        except Exception as exc:
            mapa = {"estado": "no_generado", "archivo_mapa": None, "motivo": str(exc)}
        datos["mapa_italika"] = mapa
        if mapa["estado"] == "generado":
            datos["archivos"].append(mapa["archivo_mapa"])


def procesar_dashboard(entrada, consolidado, salida, *, generar_reportes=False,
                       incluir_mapa=False, base_clientes=None, estado_interno=False):
    operacion = "corte_integral" if generar_reportes else "dashboard"
    datos = {"modo": "simulacion", "estado": "error", "operacion": operacion}
    salida.mkdir(parents=True, exist_ok=True)
    sufijo = f"{datetime.now():%Y%m%d_%H%M%S}_{uuid4().hex}"
    try:
        if consolidado is not None and (not consolidado.is_file() or consolidado.suffix.lower() != ".xlsx"):
            raise ErrorCorte("Selecciona el consolidado histórico .xlsx.")
        with TemporaryDirectory(dir=salida) as temporal:
            carpeta = Path(temporal) / "dashboard"
            carpeta.mkdir()
            actualizar_dashboard(entrada, consolidado, carpeta, datos,
                                 generar_reportes=generar_reportes, incluir_mapa=incluir_mapa,
                                 base_clientes=base_clientes)
            corte = datos["corte"]
            destino = salida / f"DASHBOARD_{corte['anio']}-{corte['mes']:02d}_S{corte['semana']}_{sufijo}"
            datos["estado"] = ("validado_localmente_parcial" if incluir_mapa and
                               datos["mapa_italika"]["estado"] != "generado" else "validado_localmente")
            if not estado_interno:
                (carpeta / "validacion.json").write_text(json.dumps(datos, ensure_ascii=False, indent=2), encoding="utf-8")
            carpeta.rename(destino)
    except Exception as exc:
        datos.update(estado="error", error=str(exc))
        if estado_interno:
            print(f"Error: {exc}", file=sys.stderr)
            print("ESTADO_CESIT: " + json.dumps(datos, ensure_ascii=False), flush=True)
        else:
            error = salida / f"ERROR_DASHBOARD_{sufijo}.json"
            error.write_text(json.dumps(datos, ensure_ascii=False, indent=2), encoding="utf-8")
            print(f"Error: {exc}\nBitácora: {error}", file=sys.stderr)
        return 1
    d = datos["dashboard"]
    print(f"Dashboard: {d['filas_historicas']} anteriores, {d['filas_agregadas']} nuevas, {d['total_registros']} totales.")
    print(f"Revisión de catálogos y fechas: {len(d['alertas_revision'])} alertas.")
    if "mapa_italika" in datos:
        m = datos["mapa_italika"]
        if m["estado"] == "generado":
            print(f"Mapa ITALIKA: {m['filas_mapa']} entrevistas con CP válido.")
            for cesit, dato in m.get("cesit_cp_conflictos_usados", {}).items():
                print(f"  CESIT {cesit}: CP {dato['cp']} de la primera coincidencia válida "
                      f"(BASE ACTUALIZADA, fila {dato['fila_catalogo']}).")
        else:
            print(f"Mapa ITALIKA NO GENERADO: {m['motivo']}")
            if "filas_sin_cp" in m:
                print(f"Faltan CP en {m['filas_sin_cp']} de {m['filas_mapa']} entrevistas. "
                      + ("Revisa el detalle de la operación. " if estado_interno else "Revisa validacion.json. ")
                      + "Los otros reportes están disponibles.")
                for detalle in m.get("detalle_cp_faltante", [])[:20]:
                    print(f"  CESIT {detalle['cesit_original'] or '(vacío)'}, fila Dashboard "
                          f"{detalle['fila_dashboard']}: {detalle['motivo']}.")
                    for c in detalle['coincidencias_catalogo'][:20]:
                        print(f"    BASE ACTUALIZADA fila {c['fila_catalogo']}: "
                              f"CP {c['cp_original']!r}.")
    print(f"Documentos Excel generados: {len(datos['archivos'])}")
    print(f"Archivos: {destino}")
    if estado_interno:
        print("ESTADO_CESIT: " + json.dumps(datos, ensure_ascii=False), flush=True)
    return 0


def main():
    parser = argparse.ArgumentParser(description="Genera el corte completo CESIT y actualiza el Dashboard.")
    parser.add_argument("--entrada", type=Path, default=PROYECTO / "datos_reales",
                        help="Carpeta de las tres bases del corte, el consolidado y la Base de Clientes.")
    parser.add_argument("--consolidado", type=Path,
                        help="Consolidado histórico .xlsx. Si se omite, se elige el más reciente compatible con el corte.")
    parser.add_argument("--salida", type=Path, default=PROYECTO / "salida_real",
                        help="Carpeta de resultados.")
    parser.add_argument("--solo-dashboard", action="store_true",
                        help="Genera únicamente el consolidado Dashboard.")
    parser.add_argument("--base-clientes", type=Path,
                        help="Archivo .xlsx con BASE ACTUALIZADA (CESIT y CP). Si se omite, se detecta automáticamente.")
    parser.add_argument("--sin-mapa", action="store_true",
                        help="Genera los cuatro reportes anteriores, sin Mapa ITALIKA.")
    parser.add_argument("--estado-interno", action="store_true", help=argparse.SUPPRESS)
    args = parser.parse_args()
    consolidado = args.consolidado.resolve() if args.consolidado is not None else None
    base_clientes = args.base_clientes.resolve() if args.base_clientes is not None else None
    return procesar_dashboard(args.entrada.resolve(), consolidado, args.salida.resolve(),
                              generar_reportes=not args.solo_dashboard,
                              incluir_mapa=not (args.solo_dashboard or args.sin_mapa),
                              base_clientes=base_clientes, estado_interno=args.estado_interno)


if __name__ == "__main__":
    sys.exit(main())
