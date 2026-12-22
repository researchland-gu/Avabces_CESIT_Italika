"""Avances CESIT Web — demostración pública para Posit Connect Cloud.
No existe ningún control de carga de archivos ni modo de producción."""
from __future__ import annotations
import asyncio
import base64
import sys
from pathlib import Path

from shiny import App, reactive, render, ui

RAIZ = Path(__file__).resolve().parent
sys.path.insert(0, str(RAIZ))
from servicio import REPORTES, detectar_demo, generar_demo
CSS = (RAIZ / "www" / "style.css").read_text(encoding="utf-8")
LOGO = "data:image/png;base64," + base64.b64encode((RAIZ / "www" / "logo_rl.png").read_bytes()).decode("ascii")


def tarjeta(titulo, detalle, nota, tipo="folder"):
    return ui.div(
        ui.span(class_=f"source-icon {tipo}", aria_hidden="true"),
        ui.div(ui.h3(titulo), ui.div(detalle, class_="source-detail"),
               ui.span(nota, class_="source-note"), class_="source-copy"),
        class_="source-card",
    )


def indicador(etiqueta, valor):
    return ui.div(ui.span(etiqueta, class_="metric-label"),
                  ui.strong(str(valor), class_="metric-value"), class_="metric")


app_ui = ui.page_fluid(
    ui.tags.head(
        ui.tags.meta(name="viewport", content="width=device-width, initial-scale=1"),
        ui.tags.style(CSS),
    ),
    ui.div(
        ui.tags.header(
            ui.div(ui.div(ui.span(class_="layer-mark", aria_hidden="true"),
                          ui.div(ui.h1("AVANCES CESIT"), ui.p("Researchland | ITALIKA"), class_="brand-text"),
                          class_="brand"),
                   ui.div(ui.tags.button("Modo claro", id="tema_local", type="button",
                                         class_="theme-toggle",
                                         onclick="const t=document.getElementById('cesit-root');const l=t.dataset.theme==='light';t.dataset.theme=l?'dark':'light';this.textContent=l?'Modo claro':'Modo oscuro';",
                                         aria_label="Cambiar tema"),
                          ui.tags.img(src=LOGO, alt="Researchland", class_="rl-logo"),
                          class_="brand-actions"),
                   class_="header-inner"),
            class_="topbar",
        ),
        ui.tags.main(
            ui.div(ui.div(ui.h2("Preparar corte"), ui.p("Demostración del proceso semanal", class_="section-sub")),
                   ui.div(ui.tags.a("Procesamiento en este equipo (beta)", href="local/index.html", target="_blank", rel="noopener noreferrer", class_="theme-toggle"), ui.span("ENTORNO DEMO", class_="demo-badge"), style="display:flex;align-items:center;gap:10px;flex-wrap:wrap"),
                   class_="section-title"),
            ui.div(
                ui.span("Datos ficticios", class_="demo-label"),
                ui.span("Esta versión pública no permite subir archivos ni procesa información real de clientes."),
                class_="demo-banner", role="note",
            ),
            ui.div(
                tarjeta("Bases del corte", "Estatus · Entrevistas · Codificación", "3 archivos ficticios"),
                tarjeta("Resultados", "Descarga de reportes", "ZIP disponible al completar", "download"),
                tarjeta("Consolidado Dashboard", "Histórico de ejemplo", "Febrero 2030 · Semana 4"),
                tarjeta("Base de clientes", "Catálogo CESIT y C.P.", "Registros ficticios"),
                class_="source-grid",
            ),
            ui.div(
                ui.output_ui("periodo"),
                ui.div(ui.input_action_button("detectar", "Detectar corte", class_="btn-secondary-cesit"),
                       ui.input_action_button("generar", "Generar corte completo", class_="btn-primary-cesit"),
                       class_="button-row"),
                ui.div(ui.input_select("escenario", "Escenario de prueba",
                                       choices={"completo": "Corte completo (5 reportes)",
                                                "parcial": "Códigos postales faltantes (4 reportes)"},
                                       selected="completo", width="100%"),
                       class_="scenario"),
                class_="panel period-panel",
            ),
            ui.output_ui("seguimiento"),
            ui.div(
                ui.div(ui.h2("Ejecución"), ui.output_ui("detalle"), class_="panel details-panel"),
                ui.div(ui.div(ui.h2("Reportes"), ui.output_ui("cantidad"), class_="report-heading"),
                       ui.output_ui("lista_reportes"),
                       ui.output_ui("descarga_disponible"), class_="panel reports-panel"),
                class_="lower-grid",
            ),
            class_="main-wrap",
        ),
        ui.tags.footer("by Noel Guerrero", class_="footer"),
        id="cesit-root",
        **{"data-theme": "dark"},
    ),
    title="Avances CESIT | Researchland",
)


def server(input, output, session):
    # reactive.extended_task ejecuta el trabajo fuera del flujo reactivo.
    # Cada sesión conserva solo sus pequeños ZIP ficticios en memoria.
    resultado = reactive.value({"estado": "espera", "mensaje": "Listo para detectar el corte de demostración."})

    @reactive.extended_task
    async def trabajo(accion, escenario):
        try:
            if accion == "detectar":
                return await asyncio.to_thread(detectar_demo)
            datos = await asyncio.to_thread(generar_demo, escenario == "parcial")
            datos["escenario"] = escenario
            return datos
        except Exception:
            # El servidor nunca imprime resultados, filas ni contenido de archivos.
            return {"estado": "error", "mensaje": "No se pudo completar el ejemplo. Reintenta o consulta al responsable."}

    @reactive.effect
    @reactive.event(input.detectar)
    def iniciar_deteccion():
        if trabajo.status() != "running" and resultado()["estado"] != "procesando":
            resultado.set({"estado": "procesando", "mensaje": "Detectando los archivos ficticios…"})
            trabajo.invoke("detectar", "completo")

    @reactive.effect
    @reactive.event(input.generar)
    def iniciar_generacion():
        if trabajo.status() != "running" and resultado()["estado"] != "procesando":
            escenario = input.escenario()
            resultado.set({"estado": "procesando", "mensaje": "Generando reportes ficticios…"})
            trabajo.invoke("generar", escenario)

    @reactive.effect
    def observar():
        status = trabajo.status()
        if status == "success":
            resultado.set(trabajo.result())
        elif status == "error":
            resultado.set({"estado": "error", "mensaje": "Error al ejecutar la demostración."})
        elif status == "cancelled":
            resultado.set({"estado": "espera", "mensaje": "Ejecución cancelada."})
        ui.update_action_button("detectar", disabled=status == "running")
        ui.update_action_button("generar", disabled=status == "running")

    @render.ui
    def periodo():
        r = resultado()
        c = r.get("corte")
        if c:
            meses = ("Enero", "Febrero", "Marzo", "Abril", "Mayo", "Junio", "Julio",
                     "Agosto", "Septiembre", "Octubre", "Noviembre", "Diciembre")
            titulo = f"{meses[c['mes']-1]} {c['anio']}"
        else:
            titulo = "Periodo del corte"
        e = r["estado"]
        rotulo = {"espera": "Sin detectar", "procesando": "Procesando", "detectado": "Detectado",
                  "completado": "Validado", "parcial": "Parcial", "error": "Error"}.get(e, "")
        cls = "ok" if e in ("completado", "detectado") else ("warn" if e in ("parcial", "error") else "idle")
        return ui.TagList(
            ui.div(ui.h2(titulo), ui.span(rotulo, class_=f"status-pill {cls}"), class_="period-head"),
            ui.div(indicador("Ola", c["ola"] if c else "—"),
                   indicador("Semana", c["semana"] if c else "—"),
                   indicador("Entrevistas", r.get("entrevistas", "—")), class_="metrics"),
        )

    @render.ui
    def seguimiento():
        r = resultado()
        e = r["estado"]
        n = len(r.get("reportes", {}))
        texto = {"espera": "En espera", "detectado": "Corte detectado", "procesando": "Procesando…",
                 "completado": "Procesamiento finalizado", "parcial": "Procesamiento parcial",
                 "error": "Error de procesamiento"}.get(e, "")
        color = "success" if e == "completado" else ("warning" if e in ("parcial","error") else "")
        barra = ui.div(ui.div(class_="progress-fill busy" if e == "procesando" else "progress-fill",
                              style="" if e == "procesando" else f"width:{20*n}%"),
                       class_=f"progress-track {color}", role="progressbar",
                       aria_label="Progreso de reportes",
                       **({"aria-valuenow": 20*n,"aria-valuemin":0,"aria-valuemax":100} if e != "procesando" else {}))
        return ui.div(ui.div(ui.span(texto), ui.strong("En curso" if e=="procesando" else f"{20*n}%"),
                             class_=f"progress-label {color}"),
                      barra, class_="progress-wrap")

    @render.ui
    def detalle():
        r = resultado()
        e = r["estado"]
        lineas = [r.get("mensaje", "")]
        if e in ("completado", "parcial"):
            lineas.extend([f"Entrevistas acumuladas: {r['entrevistas']} · Semanales: {r['semanales']}",
                           f"Dashboard: {r['historicas']} anteriores + {r['nuevas']} nuevas = {r['total']} totales",
                           f"Mapa ITALIKA: {r['mapa']} entrevistas con CP válido." if e=="completado" else
                           f"Mapa ITALIKA omitido: {r['sin_cp']} entrevistas ficticias sin C.P.",
                           f"Documentos generados: {len(r['reportes'])} de 5.",
                           "Codificada: vista previa. Sin envíos reales."])
        elif e == "detectado":
            lineas.append(f"Insumos ficticios identificados: {r['insumos']} de 5.")
        return ui.div(*(ui.p(x) for x in lineas), class_=f"execution-box {e}", aria_live="polite")

    @render.ui
    def cantidad():
        n = len(resultado().get("reportes", {}))
        return ui.span(f"{n} de 5", class_="report-count")

    @render.ui
    def lista_reportes():
        r = resultado()
        generados = r.get("reportes", {})
        e = r["estado"]
        filas = []
        for nombre in REPORTES:
            etiqueta = "Generado" if nombre in generados else ("No generado" if e == "parcial" else "Pendiente")
            cls = "ok" if nombre in generados else ("warn" if e=="parcial" else "idle")
            descripcion = " (previa)" if nombre == "BDD CESIT Codificada" else ""
            filas.append(ui.div(ui.span(nombre + descripcion), ui.span(etiqueta, class_=f"report-state {cls}"),
                               class_="report-row"))
        return ui.div(*filas, class_="reports-list")

    @render.ui
    def descarga_disponible():
        r = resultado()
        if not r.get("zip"):
            return ui.div("Los archivos estarán disponibles al finalizar.", class_="download-placeholder")
        return ui.download_button("descargar", f"Descargar {len(r['reportes'])} reportes ZIP",
                                  class_="btn-download-cesit")

    @render.download(filename="Avances_CESIT_DEMO_Marzo_2030_S1.zip")
    def descargar():
        r = resultado()
        paquete = r.get("zip")
        if not paquete:
            raise RuntimeError("Genera primero el ejemplo.")
        yield paquete


app = App(app_ui, server, static_assets=RAIZ / "www")
