import base64
import os
import sys

# El código vive en src/: se agrega al path para importar `procesador` y `envios`
# como paquetes de primer nivel (así ambos comparten UNA sola copia de cada módulo).
sys.path.insert(0, os.path.join(os.path.dirname(os.path.abspath(__file__)), "src"))

import pandas as pd
import streamlit as st

from src.envios import (
    ClienteACS,
    ClienteSimulado,
    ConfigEnvio,
    PipelineEnvio,
    Plantilla,
    campos_desconocidos,
    reencolar,
)
from src.envios import repositorio as repo
from src.envios.plantilla import renderizar
from src.procesador import (
    cargar_excel,
    conectar,
    generar_reporte_control,
    listar_hojas,
    paginas_por_estado,
    reiniciar_campana,
    verificar_completitud,
    verificar_dependencias,
)

CFG = ConfigEnvio()
CARPETA_ENTRADA = (
    "entrada_pdfs"  # los PDFs subidos deben persistir mientras corre el hilo
)

st.set_page_config(
    page_title="Gestión Documental PGN - Cartas PDF", page_icon="📄", layout="wide"
)

# --- ESTILOS CSS PERSONALIZADOS (Banner Institucional) ---
st.markdown(
    """
    <style>
        .titulo-banner {
            background-color: #ffe605; padding: 15px 20px; border-radius: 8px;
            color: #000000; margin-bottom: 25px; box-shadow: 0 2px 4px rgba(0,0,0,0.05);
        }
        .titulo-banner h1 {
            color: #000000 !important; font-size: 1.8rem !important; margin: 0 !important;
            padding: 0 !important; background: transparent !important;
        }
    </style>
""",
    unsafe_allow_html=True,
)


def con_logo_embebido(contenido):
    """SOLO vista previa: el navegador no resuelve cid:, así que se sustituye por el
    archivo local en base64. El correo real usa un adjunto en línea (ver envios/)."""
    for _, datos, tipo, cid in CFG.cargar_inline(contenido):
        uri = f"data:{tipo};base64,{base64.b64encode(datos).decode()}"
        contenido = contenido.replace(f"cid:{cid}", uri)
    return contenido


def mostrar_html(contenido, alto):
    """Vista previa fiel del correo. Solo recibe HTML propio: el texto del usuario y los
    datos del Excel ya vienen escapados por renderizar(); el pie es de la empresa."""
    st.iframe(contenido, height=alto)


def banner(titulo):
    st.markdown(
        f'<div class="titulo-banner"><h1>{titulo}</h1></div>', unsafe_allow_html=True
    )


# --- Estado de sesión ---
# La plantilla vive en variables PROPIAS (no en la key del widget): Streamlit borra el
# estado de los widgets que no se dibujan, y la plantilla se usa desde dos páginas.
_DEFAULTS = {
    "metricas_carga": {"nuevos": 0, "ya_existian": 0, "total_db": 0},
    "modo_prueba": True,
    "plantilla_asunto": "Comunicación Oficial - Trámite PGN",
    "plantilla_cuerpo": (
        "Estimado(a) {nombre},\n\n"
        "De manera atenta, me dirijo a usted con el fin de remitirle la comunicación oficial "
        "correspondiente al proceso o trámite radicado bajo el número {radicado}.\n\n"
        "Para su conocimiento y los fines legales pertinentes, se adjunta a este mensaje el "
        "documento formal en formato PDF emitido por el despacho.\n\n"
        "Agradecemos de antemano su atención a la presente comunicación y quedamos atentos a "
        "cualquier requerimiento adicional."
    ),
    "pipeline_activo": False,
}
for k, v in _DEFAULTS.items():
    st.session_state.setdefault(k, v)


# Un único pipeline por servidor: sobrevive a los reruns de Streamlit (cada clic
# re-ejecuta este script) y a recargas de página. Los hilos viven aquí, no en la sesión.
@st.cache_resource
def obtener_pipeline() -> PipelineEnvio:
    return PipelineEnvio(CFG)


pipe = obtener_pipeline()


def plantilla_actual():
    return Plantilla(
        st.session_state.plantilla_asunto, st.session_state.plantilla_cuerpo
    )


def crear_cliente():
    return ClienteSimulado() if st.session_state.modo_prueba else ClienteACS(CFG)


def confirmar_envio_real(clave):
    """En modo real exige un check explícito. Devuelve True si se puede enviar."""
    if st.session_state.modo_prueba:
        return True
    return st.checkbox(
        "Revisé la vista previa y autorizo enviar correos REALES", key=clave
    )


def vigilar_fin(estado):
    """Cuando el pipeline termina, refresca TODA la página (botones y métricas)."""
    antes = st.session_state.pipeline_activo
    st.session_state.pipeline_activo = estado["activo"]
    if antes and not estado["activo"]:
        st.rerun()


def metricas_envio(e):
    env = e["envios"]
    problemas = sum(env.get(k, 0) for k in ("FALLIDO", "SIN_CORREO", "INCIERTO"))
    enviados = env.get("ENVIADO", 0)
    total = sum(env.values())
    c1, c2, c3, c4 = st.columns(4)
    c1.metric("Cartas OK (listas para salir)", e["ok_total"])
    c2.metric("En cola de salida", env.get("PENDIENTE", 0) + env.get("ENVIANDO", 0))
    c3.metric("Enviados", enviados)
    c4.metric(
        "Con problemas",
        problemas,
        help="FALLIDO + SIN_CORREO + INCIERTO. Detalle en Monitoreo y Reportes.",
    )
    return enviados, problemas, total


# --- NAVEGACIÓN LATERAL ---
with st.sidebar:
    logo_path = "logo_procuraduria.jpg"
    if os.path.exists(logo_path):
        st.image(logo_path, width="stretch")
    else:
        st.markdown("### 🛡️ PGN")
    st.markdown("Automatización de Cartas PGN")

    menu = st.radio(
        "Navegación",
        [
            "Procesamiento de archivos",
            "Envío Masivo de Correos",
            "Monitoreo y Reportes",
        ],
    )
    st.divider()

    st.toggle(
        "Modo prueba (NO envía correos reales)", key="modo_prueba", disabled=pipe.activo
    )
    if not st.session_state.modo_prueba:
        st.warning(
            "⚠️ Modo REAL: los correos saldrán por Azure Communication Services."
        )

    if st.button("🔍 Verificar Dependencias", width="stretch"):
        with st.spinner("Comprobando Tesseract y Poppler..."):
            problemas = verificar_dependencias()
            if problemas:
                for p in problemas:
                    st.error(p)
            else:
                st.success("¡Tesseract y Poppler operativos!")

    if st.button(
        "🔄 Reiniciar Campaña",
        type="secondary",
        width="stretch",
        disabled=pipe.activo,
        help="Se bloquea mientras hay un proceso en marcha.",
    ):
        if reiniciar_campana(log=st.warning):
            st.success("Campaña reiniciada.")
            st.session_state.metricas_carga = _DEFAULTS["metricas_carga"].copy()
            st.rerun()

# ==========================================
# SECCIÓN 1: PROCESAMIENTO DE ARCHIVOS
# ==========================================
if menu == "Procesamiento de archivos":
    banner("📂 Procesamiento de Archivos (Excel & PDFs)")
    sub_tab1, sub_tab2 = st.tabs(
        ["1. Carga de Excel Maestros", "2. Procesar Lotes PDF"]
    )

    with sub_tab1:
        st.subheader("Importación de Bases de Datos de Destinatarios")
        excel_files = st.file_uploader(
            "Sube uno o varios archivos Excel maestro (.xlsx)",
            type=["xlsx", "xls"],
            accept_multiple_files=True,
        )
        if excel_files:
            hojas_por_archivo = {}
            for excel_file in excel_files:
                temp_excel = f"temp_{excel_file.name}"
                with open(temp_excel, "wb") as f:
                    f.write(excel_file.getbuffer())
                try:
                    hojas_por_archivo[excel_file.name] = listar_hojas(temp_excel)
                except Exception as e:
                    st.error(f"Error leyendo pestañas de {excel_file.name}: {e}")

            hojas_sel = {}
            st.markdown("#### Selección de Pestañas a Importar")
            for nombre_archivo, hojas in hojas_por_archivo.items():
                hojas_sel[nombre_archivo] = st.multiselect(
                    f"Pestañas a procesar de '{nombre_archivo}':",
                    options=hojas,
                    default=hojas,
                    key=f"select_{nombre_archivo}",
                )
            st.divider()

            if st.button("📥 Procesar e Importar Excels", type="primary"):
                total_nuevos = total_existian = 0
                with st.spinner("Importando bases de datos..."):
                    for excel_file in excel_files:
                        nombre_archivo = excel_file.name
                        temp_excel = f"temp_{nombre_archivo}"
                        hojas_a_cargar = hojas_sel.get(nombre_archivo, [])
                        if not hojas_a_cargar:
                            st.warning(
                                f"Se omitió '{nombre_archivo}' por falta de selección de pestañas."
                            )
                            continue
                        try:
                            res = cargar_excel(
                                temp_excel, hojas_a_cargar, log=lambda m: None
                            )
                            total_nuevos += res["nuevos"]
                            total_existian += res["ya_existian"]
                            for h in res["hojas_con_error"]:
                                st.warning(
                                    f"Pestaña '{h}' de '{nombre_archivo}' NO se cargó (revisa ID/Nombre)."
                                )
                        finally:
                            if os.path.exists(temp_excel):
                                try:
                                    os.remove(temp_excel)
                                except PermissionError:
                                    pass
                st.session_state.metricas_carga = {
                    "nuevos": total_nuevos,
                    "ya_existian": total_existian,
                    "total_db": verificar_completitud()["total_lista"],
                }

        st.markdown("### Resumen de Carga Actual")
        m1, m2, m3 = st.columns(3)
        m1.metric(
            "Total en Lista de Destinatarios", verificar_completitud()["total_lista"]
        )
        m2.metric(
            "Registros Nuevos Agregados", st.session_state.metricas_carga["nuevos"]
        )
        m3.metric(
            "Registros que ya Existían", st.session_state.metricas_carga["ya_existian"]
        )

    with sub_tab2:
        st.subheader("División y Reconocimiento Óptico (OCR)")
        pdf_file = st.file_uploader(
            "Sube el lote de cartas escaneadas (.pdf)", type=["pdf"]
        )

        enviar_auto = st.checkbox(
            f"✉️ Enviar correos automáticamente, en lotes de {CFG.tam_lote}, mientras se procesa",
            help="Solo se envían las páginas con coincidencia segura (OK). "
            "Usa la plantilla de la página «Envío Masivo de Correos».",
        )
        autorizado = confirmar_envio_real("conf_real_proceso") if enviar_auto else True
        if enviar_auto:
            st.caption(
                f"Asunto actual: **{st.session_state.plantilla_asunto}** "
                "(edítalo en «Envío Masivo de Correos»)"
            )

        b1, b2 = st.columns([1, 1])
        iniciar = b1.button(
            "🚀 Iniciar OCR y División",
            type="primary",
            disabled=pipe.activo or pdf_file is None or not autorizado,
        )
        if b2.button("⏹ Cancelar", disabled=not pipe.activo, key="cancel_proc"):
            pipe.cancelar()

        if iniciar:
            # Se guarda UNA vez, al pulsar (no en cada rerun), y NO se borra: el hilo
            # sigue leyendo este archivo después de que termine este script.
            os.makedirs(CARPETA_ENTRADA, exist_ok=True)
            ruta_pdf = os.path.join(CARPETA_ENTRADA, pdf_file.name)
            with open(ruta_pdf, "wb") as f:
                f.write(pdf_file.getbuffer())
            try:
                pipe.iniciar(
                    plantilla_actual(),
                    pdf_path=ruta_pdf,
                    enviar=enviar_auto,
                    cliente=crear_cliente() if enviar_auto else None,
                )
                st.rerun()
            except Exception as e:
                st.error(f"No se pudo iniciar: {e}")

        @st.fragment(run_every=2)
        def panel_proceso():
            e = pipe.estado()
            vigilar_fin(e)
            actual, total = e["progreso"]
            st.progress(
                actual / total if total else 0.0,
                text=(
                    f"⏳ Página {actual} de {total}"
                    if total
                    else "Sin proceso en curso"
                ),
            )
            st.write(
                f"**Procesamiento:** {e['fases']['proceso']}  |  **Envío:** {e['fases']['envio']}"
            )
            r = e["resumen"]
            if isinstance(r, dict):
                c1, c2, c3, c4 = st.columns(4)
                c1.metric("Páginas", r["total_paginas"])
                c2.metric("OK", r["OK"])
                c3.metric("Para Revisar", r["REVISAR"] + r["DUPLICADO_REVISAR"])
                c4.metric("Sin Match", r["SIN_MATCH"])
            if enviar_auto or e["envios"]:
                metricas_envio(e)
            with st.expander("Registro de actividad", expanded=True):
                st.code("\n".join(e["logs"]) or "—", language=None)

        panel_proceso()

# ==========================================
# SECCIÓN 2: ENVÍO MASIVO DE CORREOS
# ==========================================
elif menu == "Envío Masivo de Correos":
    banner("✉️ Envío Masivo de Correos (Azure Communication Services)")
    st.markdown(
        "Configura la plantilla, revisa la vista previa y despacha en segundo plano. "
        "Los correos también pueden salir automáticamente mientras se procesan PDFs "
        "(opción en la pestaña de procesamiento)."
    )

    st.subheader("📝 Configuración de la Plantilla de Correo")
    asunto = st.text_input(
        "Asunto del Correo:", value=st.session_state.plantilla_asunto
    )
    cuerpo = st.text_area(
        "Cuerpo del Mensaje (Usa {nombre} y {radicado} como campos dinámicos):",
        value=st.session_state.plantilla_cuerpo,
        height=200,
    )
    st.session_state.plantilla_asunto, st.session_state.plantilla_cuerpo = (
        asunto,
        cuerpo,
    )

    malos = campos_desconocidos(asunto) + campos_desconocidos(cuerpo)
    if malos:
        st.error(
            f"Campos dinámicos desconocidos: {', '.join(malos)}. "
            "Disponibles: {nombre}, {cargo}, {entidad}, {id} y {radicado}."
        )
    st.info(
        "💡 `{nombre}`, `{cargo}`, `{entidad}` y `{radicado}` (= columna ID del Excel) "
        "se personalizan por destinatario."
    )
    st.divider()

    st.subheader("👁️ Vista Previa del Mensaje Final")
    con = conectar()
    try:
        datos = repo.ejemplo_destinatario(con)
    finally:
        con.close()
    if datos is None:
        datos = {"nombre": "NOMBRE DE EJEMPLO", "cargo": "", "entidad": "", "id": "0"}
        st.caption("Aún no hay destinatarios cargados: se muestran datos de ejemplo.")
    else:
        st.caption(
            f"Vista previa con datos reales del primer destinatario "
            f"(nombre: {datos['nombre']}, radicado/ID: {datos['id']}). Verifica que sean correctos."
        )
    try:
        asunto_v, _, html_v = renderizar(
            plantilla_actual(), datos, CFG.pie_html(), CFG.pie_texto()
        )
        with st.container(border=True):
            st.markdown(f"**Asunto:** {asunto_v}")
            st.caption(
                "El adjunto será el PDF de cada persona. El pie de página es fijo (corporativo)."
            )
            mostrar_html(con_logo_embebido(html_v), 480)
        pie_ok = True
    except FileNotFoundError as e:
        st.error(str(e))
        pie_ok = False
    st.divider()

    autorizado = confirmar_envio_real("conf_real_envio")
    if st.button(
        "🚀 Enviar las cartas ya procesadas",
        type="primary",
        disabled=pipe.activo or bool(malos) or not pie_ok or not autorizado,
    ):
        try:
            pipe.iniciar(plantilla_actual(), cliente=crear_cliente())  # solo envío
            st.rerun()
        except Exception as e:
            st.error(f"No se pudo iniciar el envío: {e}")
    if st.button("⏹ Cancelar envío", disabled=not pipe.activo, key="cancel_envio"):
        pipe.cancelar()

    @st.fragment(run_every=2)
    def panel_envio():
        e = pipe.estado()
        vigilar_fin(e)
        st.write(
            f"**Procesamiento:** {e['fases']['proceso']}  |  **Envío:** {e['fases']['envio']}"
        )
        metricas_envio(e)
        with st.expander("Registro de actividad", expanded=False):
            st.code("\n".join(e["logs"]) or "—", language=None)

    panel_envio()

# ==========================================
# SECCIÓN 3: MONITOREO Y REPORTES
# ==========================================
elif menu == "Monitoreo y Reportes":
    banner("📊 Monitoreo General y Reportes")
    tab1, tab2 = st.tabs(["📊 Procesamiento y OCR", "✉️ Envío Masivo de Correos"])

    with tab1:
        st.subheader("Indicadores del Motor OCR y Base de Datos")
        v = verificar_completitud()
        pag = paginas_por_estado()
        st.markdown("---")
        k1, k2, k3, k4 = st.columns(4)
        k1.metric("Destinatarios en Lista", v["total_lista"])
        k2.metric("Páginas Procesadas", v["paginas_procesadas"])
        k3.metric("Total SIN_MATCH", pag.get("SIN_MATCH", 0))
        k4.metric(
            "Por revisar (REVISAR + DUPLICADO + ERROR)",
            v["paginas_por_revisar"] - pag.get("SIN_MATCH", 0),
            help=f"Destinatarios aún sin carta: {v['destinatarios_pendientes']}",
        )
        st.markdown("---")

        st.subheader("🔍 Auditoría de Registros en SQLite (DataFrame)")
        con = conectar()
        try:
            df = pd.read_sql_query("SELECT * FROM destinatarios", con)
        finally:
            con.close()
        if df.empty:
            st.info("📭 No hay registros en la base de datos local actualmente.")
        else:
            filtro = st.selectbox(
                "Filtrar registros por estado:",
                ["Todos"] + sorted(df["estado"].dropna().unique()),
                key="filtro_estado_db",
            )
            st.dataframe(
                df if filtro == "Todos" else df[df["estado"] == filtro],
                width="stretch",
                hide_index=True,
            )

    with tab2:
        st.subheader("Indicadores de Despacho (Azure Communication Services)")

        @st.fragment(run_every=2)
        def panel_monitoreo_envio():
            e = pipe.estado()
            vigilar_fin(e)
            st.markdown("---")
            enviados, problemas, total = metricas_envio(e)
            st.progress(
                enviados / total if total else 0.0,
                text=f"Progreso de la campaña: {enviados} / {total} enviados"
                + (f"  ·  tasa de problemas: {problemas / total:.0%}" if total else ""),
            )
            st.markdown("---")
            con = conectar()
            try:
                filas = repo.listar_envios(con)
            finally:
                con.close()
            if filas:
                dfe = pd.DataFrame([dict(f) for f in filas])
                filtro = st.selectbox(
                    "Filtrar por estado de envío:",
                    ["Todos"] + sorted(dfe["Estado"].unique()),
                    key="f_env",
                )
                st.dataframe(
                    dfe if filtro == "Todos" else dfe[dfe["Estado"] == filtro],
                    width="stretch",
                    hide_index=True,
                )
            else:
                st.info("Aún no hay envíos registrados.")

        panel_monitoreo_envio()

        st.caption(
            "**ENVIADO** = ACS aceptó el correo (no garantiza entrega al buzón). "
            "**INCIERTO** = hubo un corte y no se sabe si salió: verifica en ACS antes de reintentar."
        )
        r1, r2 = st.columns(2)
        if r1.button("🔁 Reintentar FALLIDOS", disabled=pipe.activo):
            con = conectar()
            n = reencolar(con, ("FALLIDO",))
            con.close()
            st.success(
                f"{n} envío(s) devueltos a la cola. Pulsa «Enviar las cartas ya procesadas»."
            )
        if r2.button("⚠️ Reintentar INCIERTOS (puede duplicar)", disabled=pipe.activo):
            con = conectar()
            n = reencolar(con, ("INCIERTO",))
            con.close()
            st.warning(f"{n} envío(s) devueltos a la cola.")
        st.caption(
            "Los SIN_CORREO se corrigen en el Excel y se recargan; luego se reencolan manualmente."
        )

    st.divider()
    st.subheader("📥 Exportación de Auditoría General")
    if st.button("Generar y Descargar Excel de Control", type="primary"):
        with st.spinner("Construyendo reporte analítico..."):
            ruta_rep = generar_reporte_control(log=lambda m: None)
        if ruta_rep and os.path.exists(ruta_rep):
            st.success("¡Reporte generado con éxito!")
            with open(ruta_rep, "rb") as f:
                st.download_button(
                    label="📥 Descargar reporte_control.xlsx",
                    data=f.read(),
                    file_name="reporte_control.xlsx",
                    mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                )
        else:
            st.error(
                "No se pudo generar el reporte (verifica que no esté abierto en Excel)."
            )
