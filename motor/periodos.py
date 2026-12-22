"""Detección del corte a partir de los tres archivos de entrada CESIT."""

from collections import defaultdict
from dataclasses import dataclass
from pathlib import Path
import re

from entregas import MESES


PREFIJOS = {
    "estatus": "bdd con estatus",
    "entrevistas": "bdd de entrevistas",
    "codificacion": "cod bdd ipn",
}
MESES_NOMBRE = {nombre.casefold(): numero for numero, nombre in enumerate(MESES, 1)}
MESES_NOMBRE["setiembre"] = 9


@dataclass(frozen=True)
class Base:
    ruta: Path
    tipo: str
    hoja: str
    mes: int
    ola: int
    semana: int
    anio: int | None


def extraer(texto, patron, nombre, contexto):
    valores = {int(valor) for valor in re.findall(patron, texto, re.IGNORECASE)}
    if len(valores) > 1:
        raise ValueError(f"{contexto}: {nombre} ambiguo.")
    return next(iter(valores), None)


def leer_base(ruta, tipo, inspeccionar):
    nombre = re.sub(r"[_-]+", " ", ruta.stem).casefold()
    meses = {MESES_NOMBRE[palabra] for palabra in re.findall(r"[a-z]+", nombre) if palabra in MESES_NOMBRE}
    if len(meses) != 1:
        raise ValueError(f"{ruta.name}: indica un mes en el nombre.")
    mes = meses.pop()
    patron_ola = r"\bola\s*(\d{1,4})\b"
    patron_semana = r"\bsem(?:ana)?\.?\s*(\d{1,2})\b"
    ola_nombre = extraer(nombre, patron_ola, "ola", ruta.name)
    semana = extraer(nombre, patron_semana, "semana", ruta.name)
    if semana not in range(1, 6):
        raise ValueError(f"{ruta.name}: el nombre del archivo debe indicar una semana del 1 al 5.")
    anio = extraer(nombre, r"\b((?:19|20|21)\d{2})\b", "año", ruta.name)
    hoja, anios_captura = inspeccionar(ruta, tipo, mes)
    titulo = re.sub(r"[_-]+", " ", hoja)
    ola_hoja = extraer(titulo, patron_ola, "ola", ruta.name)
    if ola_nombre is not None and ola_hoja is not None and ola_nombre != ola_hoja:
        raise ValueError(f"{ruta.name}: la ola del nombre y de la hoja {hoja!r} discrepan.")
    ola = ola_nombre if ola_nombre is not None else ola_hoja
    if not ola:
        raise ValueError(f"{ruta.name}: indica la ola en el nombre del archivo o de la hoja.")

    if tipo == "entrevistas":
        if len(anios_captura) > 1 or (anio is not None and anios_captura and anio not in anios_captura):
            raise ValueError(f"{ruta.name}: los años de fechacap para {MESES[mes - 1]} no coinciden con el corte.")
        anio = anio or next(iter(anios_captura), None)
        if anio is None:
            raise ValueError(f"{ruta.name}: no hay fechacap de {MESES[mes - 1]}; indica el año en el nombre.")

    return Base(ruta, tipo, hoja, mes, ola, semana, anio)


def seleccionar_corte(carpeta, inspeccionar):
    grupos = defaultdict(list)
    for ruta in sorted(carpeta.glob("*"), key=lambda p: p.name.casefold()):
        if not ruta.is_file() or ruta.suffix.casefold() != ".xlsx" or ruta.name.startswith("~$"):
            continue
        nombre = " ".join(re.sub(r"[_-]+", " ", ruta.stem.casefold()).split())
        for tipo, prefijo in PREFIJOS.items():
            if nombre == prefijo or nombre.startswith(prefijo + " "):
                base = leer_base(ruta, tipo, inspeccionar)
                grupos[base.mes, base.ola, base.semana].append(base)
                break
    if not grupos:
        raise ValueError(f"No se encontraron bases CESIT en {carpeta}. Coloca estatus, entrevistas y codificación.")

    cortes = []
    for (mes, ola, semana), bases in grupos.items():
        anios = {base.anio for base in bases if base.anio is not None}
        if len(anios) > 1 and any(base.anio is None for base in bases):
            raise ValueError(
                f"Ola {ola}, {MESES[mes - 1]}, semana {semana}: hay archivos de varios años. "
                "Indica el año en sus nombres para asociarlos."
            )
        for anio in sorted(anios) if anios else [None]:
            por_tipo = defaultdict(list)
            for base in bases:
                if base.anio is None or base.anio == anio:
                    por_tipo[base.tipo].append(base)
            cortes.append(((anio, mes, ola, semana), por_tipo))

    completos = [corte for corte, bases in cortes if bases.keys() == PREFIJOS.keys()]
    if not completos:
        detalle = " | ".join(describir_pendiente(corte, bases) for corte, bases in cortes)
        raise ValueError(f"No hay un corte con las tres bases. {detalle}")
    def orden(corte):
        anio, mes, ola, semana = corte
        return anio, mes, semana, ola

    reciente = max(completos, key=orden)
    for corte, bases in cortes:
        anio, mes, ola, semana = corte
        if anio is None:
            # Una semana anterior de la misma ola y mes puede quedar en la carpeta.
            anterior = (mes, ola) == reciente[1:3] and semana < reciente[3]
            if not anterior:
                raise ValueError(f"{describir_pendiente(corte, bases)} No se puede establecer si es anterior al corte completo.")
        elif orden(corte) > orden(reciente):
            raise ValueError(f"El corte más reciente está incompleto. {describir_pendiente(corte, bases)}")

    elegidas = next(bases for corte, bases in cortes if corte == reciente)
    for tipo, bases in elegidas.items():
        if len(bases) != 1:
            archivos = ", ".join(base.ruta.name for base in bases)
            raise ValueError(f"Hay más de una base de {tipo} para el corte seleccionado: {archivos}.")
    return dict(zip(("anio", "mes", "ola", "semana"), reciente)), {
        tipo: bases[0] for tipo, bases in elegidas.items()
    }


def describir_pendiente(corte, bases):
    anio, mes, ola, semana = corte
    faltan = ", ".join(tipo for tipo in PREFIJOS if tipo not in bases)
    return f"{MESES[mes - 1]} {anio or '(año sin identificar)'}, ola {ola}, semana {semana}: faltan {faltan}."
