"""Adaptador para Python ejecutado dentro de un Web Worker (sin red ni subprocess).
No se importa desde el servidor Shiny. El motor original conserva sus reglas.
"""
from contextlib import redirect_stdout, redirect_stderr
from pathlib import Path, PurePosixPath
import json
import re
from zipfile import ZipFile, ZIP_STORED, BadZipFile
from main import configurar_corte_automatico
from dashboard import procesar_dashboard, detectar_consolidado, periodo_consolidado, detectar_base_clientes

MOTOR = Path(__file__).resolve().parent
REPORTES = ("BDD CESIT Acumulada", "Carga Portal ITALIKA", "BDD CESIT Codificada",
            "Consolidado Dashboard", "Mapa ITALIKA")
ROLES = {"estatus":"bdd con estatus", "entrevistas":"bdd de entrevistas", "codificacion":"cod bdd ipn",
         "dashboard":"consolidado", "clientes":"base de clientes"}
MAX_FILE = 96 * 1024**2
MAX_TOTAL = 200 * 1024**2
MAX_EXPANDED = 1024**3
MAX_MEMBER = 512 * 1024**2
MARCAS = ("ITALIKA", "HERO", "BENELLI", "MORBIDELLI")

class EntradaInvalida(ValueError):
    pass

class Captura:
    """Solo captura estado JSON del motor; descarta impresión de filas, nombres, rutas."""
    def __init__(self):
        self.buffer = ""
        self.estado = None
    def write(self, s):
        self.buffer += s
        while "\n" in self.buffer:
            linea, self.buffer = self.buffer.split("\n",1)
            if linea.startswith("ESTADO_CESIT: "):
                self.estado = json.loads(linea[len("ESTADO_CESIT: "):])
        return len(s)
    def flush(self):
        pass

def nombre_valido(nombre):
    if not isinstance(nombre,str) or len(nombre) > 200 or not nombre.lower().endswith(".xlsx"):
        raise EntradaInvalida("Selecciona únicamente archivos .xlsx (máximo 200 caracteres por nombre).")
    if nombre.startswith(("~$", ".")) or re.search(r'[<>:"/\\|?*\x00-\x1f\x7f]',nombre) or Path(nombre).name != nombre:
        raise EntradaInvalida("El nombre de un archivo no es válido; conserva su nombre original, sin rutas.")
    return nombre

def normalizar(nombre):
    return " ".join(re.sub(r"[_-]+", " ", Path(nombre).stem.casefold()).split())

def validar_archivos(entrada, nombres, *, prevalidado=False):
    if not isinstance(nombres,dict) or set(nombres)!=set(ROLES):
        raise EntradaInvalida("Selecciona las cinco bases requeridas.")
    for rol,prefijo in ROLES.items():
        n=nombre_valido(nombres[rol]); normal=normalizar(n)
        if not (normal==prefijo or normal.startswith(prefijo+" ")) or (rol=="dashboard" and "formulado" in normal):
            raise EntradaInvalida(f"Archivo de {rol}: revisa el prefijo del nombre, conserva mes, ola y semana.")
    if not prevalidado:
        return validar_libros(entrada, list(nombres.values()))

def validar_libros(entrada, nombres):
    """Valida todos los candidatos antes de que openpyxl lea el contenido."""
    if not nombres or len(nombres)>250:
        raise EntradaInvalida("Selecciona una carpeta con hasta 250 candidatos XLSX.")
    usados=set()
    tam=0
    expandido=0
    for nombre in nombres:
        n=nombre_valido(nombre)
        if n.casefold() in usados:
            raise EntradaInvalida("No reutilices el mismo archivo en dos campos.")
        usados.add(n.casefold())
        ruta=entrada/n
        if not ruta.is_file():
            raise EntradaInvalida("No se encontró una de las bases.")
        size=ruta.stat().st_size
        tam+=size
        if size==0 or size>MAX_FILE or tam>MAX_TOTAL:
            raise EntradaInvalida("Archivos fuera del límite de esta versión: 96 MiB por archivo y 200 MiB total.")
        try:
            with ZipFile(ruta) as z:
                infos=z.infolist()
                if len(infos)>10000 or len({i.filename for i in infos})!=len(infos):
                    raise EntradaInvalida("El libro contiene demasiadas partes o entradas repetidas.")
                if not {"[Content_Types].xml","xl/workbook.xml"} <= set(z.namelist()):
                    raise EntradaInvalida("El archivo no es un libro XLSX válido.")
                for i in infos:
                    p=PurePosixPath(i.filename)
                    lower=i.filename.lower()
                    if p.is_absolute() or ".." in p.parts or "\\" in i.filename or i.flag_bits & 1:
                        raise EntradaInvalida("Libro cifrado o estructura interna no admitida.")
                    if any(x in lower for x in ("vbaproject","xl/embeddings/","xl/externallinks/","xl/activex/","xl/macrosheets/")):
                        raise EntradaInvalida("No se admiten macros, vínculos externos ni objetos incrustados en esta versión.")
                    expandido+=i.file_size
                    if i.file_size>MAX_MEMBER or expandido>MAX_EXPANDED:
                        raise EntradaInvalida("El tamaño descomprimido excede el límite de memoria de esta versión.")
                    if lower.endswith((".xml",".rels")):
                        # Leer de forma incremental, sin extraer al sistema operativo.
                        with z.open(i) as stream:
                            cola=b""
                            while True:
                                bloque=stream.read(1024*1024)
                                if not bloque: break
                                # OOXML XML válido no necesita declaraciones DTD ni entidades.
                                datos=(cola+bloque).replace(b"\x00",b"").lower()
                                if b"<!doctype" in datos or b"<!entity" in datos:
                                    raise EntradaInvalida("El libro contiene XML con DTD o entidades no admitidas.")
                                cola=(cola+bloque)[-40:]
        except (BadZipFile, OSError, RuntimeError) as e:
            raise EntradaInvalida("Uno de los libros está dañado, cifrado o no es XLSX.") from e
    return tam

def valores_metas(metas):
    if metas is None or metas=={}:
        return {}
    if set(metas)!=set(MARCAS) or any(type(v) is not int or not 0<=v<=1048575 for v in metas.values()):
        raise EntradaInvalida("Completa las cuatro metas con enteros válidos, o déjalas todas vacías.")
    return metas

def detectar(entrada, nombres, *, prevalidado=False):
    entrada=Path(entrada)
    validar_archivos(entrada,nombres,prevalidado=prevalidado)
    opciones=json.loads((MOTOR/"config.automatico.json").read_text(encoding="utf-8"))
    d={}
    cfg=configurar_corte_automatico(opciones,MOTOR,d,entrada)
    corte=cfg["corte"]
    limite=(corte["anio"],corte["mes"],corte["semana"])
    historico=entrada/nombres["dashboard"]
    fecha=periodo_consolidado(historico)
    if fecha is None or fecha>limite or detectar_consolidado(entrada,corte).resolve()!=historico.resolve():
        raise EntradaInvalida("Usa el consolidado histórico definitivo de un periodo igual o anterior, con mes, año y semana en su nombre.")
    return {"estado":"detectado","corte":corte,"insumos":5,"mensaje":"Corte detectado. Las validaciones completas se ejecutan al generar."}

def procesar_carpeta(entrada, salida, accion, metas=None):
    """Selecciona el corte más reciente compatible usando el motor original.

    El worker solo monta candidatos con prefijo conocido. Las selecciones
    manuales de histórico o catálogo sustituyen los candidatos de ese rol.
    """
    entrada=Path(entrada)
    candidatos=[p.name for p in entrada.iterdir() if p.is_file()]
    validar_libros(entrada,candidatos)
    opciones=json.loads((MOTOR/"config.automatico.json").read_text(encoding="utf-8"))
    d={}
    cfg=configurar_corte_automatico(opciones,MOTOR,d,entrada)
    corte=cfg["corte"]
    nombres={rol:d["insumos_detectados"][rol]["archivo"] for rol in ("estatus","entrevistas","codificacion")}
    try:
        nombres["dashboard"]=detectar_consolidado(entrada,corte).name
        nombres["clientes"]=detectar_base_clientes(entrada).name
    except Exception as exc:
        mensaje=str(exc).replace("--consolidado","la tarjeta Consolidado Dashboard").replace("--base-clientes","la tarjeta Base de clientes")
        raise EntradaInvalida(mensaje) from exc
    if accion=="detectar":
        r=detectar(entrada,nombres,prevalidado=True)
    elif accion=="generar":
        r=generar(entrada,salida,nombres,metas,prevalidado=True)
    else:
        raise EntradaInvalida("Acción no válida.")
    r["archivos_seleccionados"]=nombres
    return r

def etiqueta(nombre):
    n=nombre.casefold()
    if n.startswith("bdd cesit acumulada"): return REPORTES[0]
    if "carga portal italika" in n: return REPORTES[1]
    if "codificada" in n: return REPORTES[2]
    if n.startswith("consolidado cesit dashboard"): return REPORTES[3]
    if n.startswith("mapa italika"): return REPORTES[4]
    raise EntradaInvalida("Nombre de reporte inesperado.")

def generar(entrada, salida, nombres, metas=None, *, prevalidado=False):
    entrada, salida=Path(entrada),Path(salida)
    pre=detectar(entrada,nombres,prevalidado=prevalidado)
    corte=pre["corte"]
    metas=valores_metas(metas)
    config=MOTOR/"config.automatico.json"
    original=config.read_bytes()
    opciones=json.loads(original)
    opciones["metas_por_periodo"]={f"{corte['anio']}-{corte['mes']:02d}":metas}
    salida.mkdir(parents=True, exist_ok=False)
    captura=Captura()
    try:
        # El archivo de configuración y los datos viven solo en MEMFS en el navegador.
        config.write_text(json.dumps(opciones),encoding="utf-8")
        with redirect_stdout(captura), redirect_stderr(captura):
            rc=procesar_dashboard(entrada,None,salida,generar_reportes=True,incluir_mapa=True,
                                      base_clientes=entrada/nombres["clientes"],estado_interno=True)
    finally:
        config.write_bytes(original)
    d=captura.estado or {}
    if rc!=0 or d.get("estado") not in ("validado_localmente","validado_localmente_parcial"):
        # Este mensaje solo se muestra localmente (textContent); puede mencionar datos del libro.
        raise EntradaInvalida(str(d.get("error","El motor no completó el corte."))[:500])
    completo=d["estado"]=="validado_localmente"
    n=5 if completo else 4
    carpetas=list(salida.glob("DASHBOARD_*"))
    if len(carpetas)!=1 or len(d["archivos"])!=n or len(set(d["archivos"]))!=n:
        raise EntradaInvalida("La cantidad de reportes no coincide con el estado de validación.")
    reportes={}
    paquete=salida/"resultado.zip"
    with ZipFile(paquete,"w",ZIP_STORED) as z:
        for archivo in d["archivos"]:
            nombre_valido(archivo)
            tipo=etiqueta(archivo)
            if tipo in reportes: raise EntradaInvalida("Reportes duplicados.")
            ruta=carpetas[0]/archivo
            with ZipFile(ruta) as libro:
                if libro.testzip() is not None: raise EntradaInvalida("Se generó un Excel no válido.")
            z.write(ruta,archivo)
            reportes[tipo]=archivo
    dash=d["dashboard"]; mapa=d.get("mapa_italika",{}); c=d["conteos"]
    estado="completado" if completo else "parcial"
    return {"estado":estado,"corte":corte,"reportes":reportes,"entrevistas":c["entrevistas_acumuladas"],
            "semanales":c["entrevistas_semanales"],"historicas":dash["filas_historicas"],
            "nuevas":dash["filas_agregadas"],"total":dash["total_registros"],
            "mapa":mapa.get("filas_mapa",0),"sin_cp":mapa.get("filas_sin_cp",0),
            "mensaje":"Corte generado correctamente." if completo else "Corte parcial: Mapa ITALIKA no generado.",
            "motivo_mapa":str(mapa.get("motivo",""))[:500] if not completo else "",
            "metas_proporcionadas":bool(metas)}
