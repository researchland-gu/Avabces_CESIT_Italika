"""Avances CESIT — entrada operativa para Connect Cloud.
El servidor solo entrega archivos públicos del programa. No acepta Excel,
no importa el motor y no registra cortes. La interfaz estática evita que
Shiny enlace automáticamente los controles HTML type=file a una subida.
"""
from pathlib import Path

from shiny import App, ui

ROOT = Path(__file__).resolve().parent

app_ui = ui.page_fluid(
    ui.tags.head(
        ui.tags.meta(http_equiv="refresh", content="0; url=local/index.html"),
    ),
    ui.h1("AVANCES CESIT"),
    ui.p("Abriendo el generador de reportes…"),
    ui.tags.a("Abrir Avances CESIT", href="local/index.html"),
    title="Avances CESIT | Researchland",
)

def server(input, output, session):
    # No registra manejadores de archivos, ejecución, descargas ni datos.
    pass

app = App(app_ui, server, static_assets=ROOT / "www", debug=False, test_mode=False)
