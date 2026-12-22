"""Formatos de las tablas del acumulado CESIT."""

from openpyxl.cell import WriteOnlyCell
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter
from openpyxl.worksheet.filters import FilterColumn


AZUL = "405066"
AZUL_CLARO = "ACB9CA"
ROSA = "D7497F"
GRIS = "808080"
GRIS_CLARO = "F2F2F2"
NEGRO = "000000"
BLANCO = "FFFFFF"
BORDE = Side(style="thin", color=NEGRO)


def escribir_reporte_general(hoja, filas):
    hoja.sheet_view.showGridLines = False
    hoja.sheet_format.defaultRowHeight = 14.25
    for columna, ancho in zip("ABCDEFG", (15.7, 33.3, 15.7, 13.3, 12.0, 12.0, 12.0)):
        hoja.column_dimensions[columna].width = ancho

    posiciones = {fila[1]: i for i, fila in enumerate(filas, start=1) if len(fila) > 1}
    total_marcas = posiciones["Total general"]
    semana = posiciones["Semana del mes"]
    region = posiciones["ENTREVISTAS POR REGION"]
    zona = posiciones["ENTREVISTAS POR ZONA"]
    total_region = zona - 3
    total_zona = len(filas)
    for n in (3, semana):
        hoja.row_dimensions[n].height = 29.25

    estilos = {}

    def pintar(inicio, fin, izquierda, derecha, color, *, texto=NEGRO, negrita=False,
               centrado=True, ajustar=False, formato=None, combinar=False):
        relleno = PatternFill("solid", fgColor=color)
        letra = Font(name="Calibri", size=11, color=texto, bold=negrita)
        alineacion = Alignment(horizontal="center" if centrado else "left", vertical="center", wrap_text=ajustar)
        for fila in range(inicio, fin + 1):
            for col in range(izquierda, derecha + 1):
                bordes = Border(
                    left=BORDE if not combinar or col == izquierda else None,
                    right=BORDE if not combinar or col == derecha else None,
                    top=BORDE if not combinar or fila == inicio else None,
                    bottom=BORDE if not combinar or fila == fin else None,
                )
                estilos[fila, col] = relleno, letra, alineacion, bordes, formato
        if combinar:
            hoja.merged_cells.add(
                f"{get_column_letter(izquierda)}{inicio}:{get_column_letter(derecha)}{fin}"
            )

    numero = "#,##0"
    pintar(2, 2, 4, 7, ROSA, texto=BLANCO, negrita=True, combinar=True)
    pintar(3, 3, 2, 3, AZUL, texto=BLANCO, negrita=True, ajustar=True)
    pintar(3, 3, 4, 6, AZUL, texto=BLANCO)
    pintar(3, 3, 7, 7, AZUL, texto=BLANCO, negrita=True)
    pintar(4, total_marcas - 1, 2, 2, AZUL_CLARO, centrado=False)
    pintar(4, total_marcas - 1, 3, 3, GRIS_CLARO, formato=numero)
    pintar(4, total_marcas - 1, 4, 7, BLANCO, formato=numero)
    pintar(total_marcas, total_marcas, 2, 7, GRIS, texto=BLANCO, negrita=True, formato=numero)

    pintar(semana, semana, 2, 2, AZUL, texto=BLANCO, centrado=False)
    pintar(semana, semana, 3, 3, AZUL, texto=BLANCO, ajustar=True)
    pintar(semana + 1, semana + 5, 2, 2, AZUL_CLARO, centrado=False)
    pintar(semana + 1, semana + 5, 3, 3, BLANCO, formato=numero)
    pintar(semana + 1, semana + 5, 4, 4, ROSA, texto=BLANCO, negrita=True,
           formato="[$-080A]mmm-yy", combinar=True)
    pintar(semana + 1, semana + 5, 5, 5, GRIS, texto=BLANCO, negrita=True, formato=numero, combinar=True)

    pintar(region, region, 2, 2, NEGRO, texto=BLANCO, centrado=False)
    pintar(region, region, 3, 3, ROSA, texto=BLANCO)
    pintar(region + 1, total_region - 1, 2, 2, BLANCO, centrado=False)
    pintar(region + 1, total_region - 1, 3, 3, BLANCO, formato=numero)
    pintar(total_region, total_region, 3, 3, AZUL, texto=BLANCO, negrita=True, formato=numero)

    pintar(zona, zona, 1, 2, NEGRO, texto=BLANCO, centrado=False)
    pintar(zona, zona, 3, 3, ROSA, texto=BLANCO)
    pintar(zona + 1, total_zona - 1, 1, 2, BLANCO, centrado=False)
    pintar(zona + 1, total_zona - 1, 3, 3, BLANCO, formato=numero)
    pintar(total_zona, total_zona, 2, 3, AZUL, texto=BLANCO, negrita=True, formato=numero)
    hoja.auto_filter.ref = f"A{zona}:C{total_zona - 1}"

    for n, valores in enumerate(filas, start=1):
        celdas = []
        for col in range(1, 8):
            valor = valores[col - 1] if col <= len(valores) else None
            estilo = estilos.get((n, col))
            if estilo is None:
                celdas.append(valor)
                continue
            celda = WriteOnlyCell(hoja, value=valor)
            if isinstance(valor, str):
                celda.data_type = "s"
            celda.fill, celda.font, celda.alignment, celda.border, formato = estilo
            if formato is not None and not isinstance(valor, str):
                celda.number_format = formato
            celdas.append(celda)
        hoja.append(celdas)


def escribir_resumen_estatus(hoja, filas):
    hoja.sheet_view.showGridLines = False
    hoja.sheet_format.defaultRowHeight = 14.25
    for columna, ancho in zip("ABCD", (3.0, 30.0, 12.8, 12.0)):
        hoja.column_dimensions[columna].width = ancho

    encabezado = 3
    total = len(filas)
    if total > encabezado + 1:
        hoja.auto_filter.ref = f"B{encabezado}:D{total - 1}"
        # La referencia muestra el botón de filtro solo en Estatus.
        hoja.auto_filter.filterColumn = [
            FilterColumn(colId=i, hiddenButton=True, showButton=False) for i in (1, 2)
        ]

    azul_marino = PatternFill("solid", fgColor="002060")
    verde_claro = PatternFill("solid", fgColor="C6E0B4")
    fondo_blanco = PatternFill("solid", fgColor=BLANCO)
    letra_banda = Font(name="Calibri", size=11, color=BLANCO, bold=True)
    letra_datos = Font(name="Calibri", size=11, color=NEGRO)
    linea_azul = Side(style="thin", color="9BC2E6")
    bordes = {encabezado: Border(bottom=linea_azul), total: Border(top=linea_azul)}
    izquierda = Alignment(horizontal="left", vertical="center")
    centro = Alignment(horizontal="center", vertical="center")

    for n, fila in enumerate(filas, start=1):
        if n < encabezado:
            hoja.append(fila)
            continue
        banda = n in bordes
        completa = " ".join(str(fila[1]).split()).casefold() == "entrevista completa"
        fondo = azul_marino if banda else verde_claro if completa else fondo_blanco
        celdas = [None]
        for col, valor in enumerate(fila[1:], start=2):
            celda = WriteOnlyCell(hoja, value=valor)
            if isinstance(valor, str):
                celda.data_type = "s"
            celda.fill = fondo
            celda.font = letra_banda if banda else letra_datos
            celda.alignment = izquierda if col == 2 and not banda else centro
            if banda:
                celda.border = bordes[n]
            if n > encabezado and col in (3, 4):
                celda.number_format = "0" if col == 3 else "0.0%"
            celdas.append(celda)
        hoja.append(celdas)
