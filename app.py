import os

# Variables de configuración desde .env (si existe). Debe ir ANTES de importar
# src.procesador, que lee el entorno al cargarse. Lo que ya esté definido en el
# entorno del sistema tiene prioridad sobre el .env.
from dotenv import load_dotenv

from src.entorno import DIR_APP, ruta_recurso

load_dotenv(os.path.join(DIR_APP, ".env"), override=False)  # en el ejecutable: junto al .exe

import streamlit as st
from pypdf import PdfReader

from src.procesador.config import (CARPETA_ENTRADA, CARPETA_ENTRADA_EXCEL,  # los PDFs subidos deben persistir mientras corre el hilo
                                   MAX_PAGINAS_POR_CARTA)
from src.procesador import (TareaProceso, cargar_excel, consultar_por_revisar,
                            consultar_seguimiento, excel_a_bytes, generar_reporte_control,
                            listar_hojas, listar_lotes, nombre_zip, paginas_por_estado,
                            reintentar_sin_match, reiniciar_campana, verificar_completitud,
                            verificar_dependencias, zip_de_lote)

MIME_XLSX = "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"

st.set_page_config(page_title="Gestión Documental PGN - Cartas PDF", page_icon="📄",
                   layout="wide")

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


def banner(titulo):
    st.markdown(f'<div class="titulo-banner"><h1>{titulo}</h1></div>', unsafe_allow_html=True)


# --- Estado de sesión ---
_DEFAULTS = {
    "metricas_carga": {"nuevos": 0, "ya_existian": 0, "total_db": 0},
    "proceso_activo": False,
    "conflictos_carga": [],
}
for k, v in _DEFAULTS.items():
    st.session_state.setdefault(k, v)


# Una única tarea de procesamiento por servidor: sobrevive a los reruns de Streamlit
# (cada clic re-ejecuta este script) y a recargas de página. El hilo vive aquí.
@st.cache_resource
def obtener_tarea() -> TareaProceso:
    return TareaProceso()


tarea = obtener_tarea()


def vigilar_fin(estado):
    """Cuando el procesamiento termina, refresca TODA la página (botones y métricas)."""
    antes = st.session_state.proceso_activo
    st.session_state.proceso_activo = estado["activo"]
    if antes and not estado["activo"]:
        st.rerun()


def contar_paginas_pdf(archivo):
    """Páginas del PDF subido (se cuenta una sola vez por archivo), o None si no se puede leer."""
    cache = st.session_state.setdefault("paginas_pdf_subido", {})
    if archivo.file_id not in cache:
        try:
            cache[archivo.file_id] = len(PdfReader(archivo).pages)
        except Exception:
            cache[archivo.file_id] = None
        archivo.seek(0)
    return cache[archivo.file_id]


def guardar_excel_subido(archivo):
    """Guarda el Excel subido en DIR_DATOS/entrada_excel (se conserva) y devuelve su ruta."""
    os.makedirs(CARPETA_ENTRADA_EXCEL, exist_ok=True)
    ruta = os.path.join(CARPETA_ENTRADA_EXCEL, os.path.basename(archivo.name))
    with open(ruta, "wb") as f:
        f.write(archivo.getbuffer())
    return ruta


@st.dialog("¿Reiniciar la campaña?")
def dialogo_reinicio(guardar_copia):
    """Confirmación del reinicio. Tras confirmar, ofrece el reporte FINAL para descargar."""
    resultado = st.session_state.get("reinicio_resultado")
    if resultado:  # ya se reinició: no queda ningún botón que repita la acción
        st.success("Campaña reiniciada.")
        if resultado["reporte_bytes"]:
            st.markdown("**Descarga el reporte final antes de cerrar esta ventana.** "
                        f"También queda guardado en `{resultado['reporte_ruta']}`.")
            st.download_button("📥 Descargar reporte final", data=resultado["reporte_bytes"],
                               file_name=os.path.basename(resultado["reporte_ruta"]),
                               mime=MIME_XLSX, type="primary", width="stretch")
        if st.button("Cerrar", width="stretch"):
            st.session_state.pop("reinicio_resultado", None)
            st.rerun()
        return

    v = verificar_completitud()
    st.warning("Esta acción **borra todo**: destinatarios y páginas, más los PDFs divididos "
               "y los archivos subidos (PDF y Excel). No se puede deshacer.")
    st.markdown(f"- Destinatarios en la lista: **{v['total_lista']}**\n"
                f"- Reporte final: **se genera siempre** antes de borrar (si falla, no se borra nada)\n"
                f"- Copia de la base de datos: **{'sí' if guardar_copia else 'no'}**")
    c1, c2 = st.columns(2)
    if c2.button("Cancelar", width="stretch"):
        st.rerun()
    if c1.button("Sí, reiniciar", type="primary", width="stretch"):
        info, avisos = {}, []
        if reiniciar_campana(respaldar=guardar_copia, info=info, log=avisos.append):
            ruta = info.get("reporte")
            datos = None
            if ruta and os.path.exists(ruta):
                with open(ruta, "rb") as f:
                    datos = f.read()
            st.session_state.reinicio_resultado = {"reporte_bytes": datos, "reporte_ruta": ruta}
            st.session_state.metricas_carga = _DEFAULTS["metricas_carga"].copy()
            st.session_state.conflictos_carga = []
            st.session_state.pop("zip_lote", None)
            tarea.limpiar()  # registro de actividad, progreso y resumen de la campaña anterior
            st.rerun(scope="fragment")
        else:
            for a in avisos:
                st.error(a)


# --- NAVEGACIÓN LATERAL ---
with st.sidebar:
    logo_path = ruta_recurso("logo_procuraduria.jpg")
    if os.path.exists(logo_path):
        st.image(logo_path, width="stretch")
    else:
        st.markdown("### 🛡️ PGN")
    st.markdown("Automatización de Cartas PGN")

    menu = st.radio("Navegación", ["Procesamiento de archivos", "Reportes"])
    st.divider()

    guardar_copia = st.checkbox(
        "Guardar copia de la base de datos al reiniciar", value=False,
        help="El reporte final se genera siempre. La copia contiene datos personales: "
             "Marcar solo si se requiere.")
    if st.button("🔄 Reiniciar Campaña", type="secondary", width="stretch",
                 disabled=tarea.activo, help="Se bloquea mientras hay un proceso en marcha."):
        st.session_state.pop("reinicio_resultado", None)
        dialogo_reinicio(guardar_copia)

    if st.button("🔍 Verificar Dependencias", width="stretch"):
            with st.spinner("Comprobando Tesseract y Poppler..."):
                problemas = verificar_dependencias()
                if problemas:
                    for p in problemas:
                        st.error(p)
                else:
                    st.success("¡Tesseract y Poppler operativos!")
    

# ==========================================
# SECCIÓN 1: PROCESAMIENTO DE ARCHIVOS
# ==========================================
if menu == "Procesamiento de archivos":
    banner("📂 Procesamiento de Archivos (Excel & PDFs)")
    sub_tab1, sub_tab2 = st.tabs(["1. Carga de Excel Maestros", "2. Procesar Lotes PDF"])

    with sub_tab1:
        st.subheader("Importación de Bases de Datos de Destinatarios")

        # Las KPIs se ven aquí arriba, pero se dibujan al FINAL de la pestaña: así, tras
        # pulsar «Procesar e Importar», ya muestran lo recién importado (Streamlit dibuja
        # de arriba hacia abajo en cada clic).
        zona_kpis = st.container()

        excel_files = st.file_uploader("Sube uno o varios archivos Excel maestro (.xlsx o .xlsm)",
                                       type=["xlsx", "xlsm"], accept_multiple_files=True)
        if excel_files:
            hojas_por_archivo = {}
            for excel_file in excel_files:
                ruta_excel = guardar_excel_subido(excel_file)
                try:
                    hojas_por_archivo[excel_file.name] = listar_hojas(ruta_excel)
                except Exception as e:
                    st.error(f"Error leyendo pestañas de {excel_file.name}: {e}")

            hojas_sel = {}
            st.markdown("#### Selección de Pestañas a Importar")
            for nombre_archivo, hojas in hojas_por_archivo.items():
                hojas_sel[nombre_archivo] = st.multiselect(
                    f"Pestañas a procesar de '{nombre_archivo}':", options=hojas,
                    default=hojas, key=f"select_{nombre_archivo}")
            st.divider()

            if st.button("📥 Procesar e Importar Excels", type="primary"):
                total_nuevos = total_existian = 0
                conflictos = []
                with st.spinner("Importando bases de datos..."):
                    for excel_file in excel_files:
                        nombre_archivo = excel_file.name
                        ruta_excel = os.path.join(CARPETA_ENTRADA_EXCEL, os.path.basename(nombre_archivo))
                        hojas_a_cargar = hojas_sel.get(nombre_archivo, [])
                        if not hojas_a_cargar:
                            st.warning(f"Se omitió '{nombre_archivo}' por falta de selección de pestañas.")
                            continue
                        try:
                            res = cargar_excel(ruta_excel, hojas_a_cargar, log=lambda m: None)
                            total_nuevos += res["nuevos"]
                            total_existian += res["ya_existian"]
                            conflictos += res["conflictos_detalle"]
                            for h in res["hojas_con_error"]:
                                st.warning(f"Pestaña '{h}' de '{nombre_archivo}' NO se cargó (revisa ID/Nombre).")
                        except Exception as e:
                            st.error(f"No se pudo importar '{nombre_archivo}': {e}")
                st.session_state.metricas_carga = {
                    "nuevos": total_nuevos, "ya_existian": total_existian,
                    "total_db": verificar_completitud()["total_lista"]}
                st.session_state.conflictos_carga = conflictos

        conflictos = st.session_state.conflictos_carga
        if conflictos:
            st.warning(f"{len(conflictos)} persona(s) NO se cargaron porque su nombre ya existe "
                       "en la base con otro archivo, pestaña o ID.")
            with st.expander("Ver detalle de los conflictos"):
                st.write("\n".join(f"- {x}" for x in conflictos))
        if st.session_state.metricas_carga["ya_existian"]:
            st.info("Al volver a cargar un Excel, las personas que ya existían **no se modifican**.")

        with zona_kpis:
            m1, m2, m3 = st.columns(3)
            m1.metric("Total en Lista de Destinatarios", verificar_completitud()["total_lista"])
            m2.metric("Registros Nuevos Agregados", st.session_state.metricas_carga["nuevos"])
            m3.metric("Registros que ya Existían", st.session_state.metricas_carga["ya_existian"])

    with sub_tab2:
        st.subheader("División y Reconocimiento Óptico (OCR)")
        pdf_file = st.file_uploader("Sube el lote de cartas escaneadas (.pdf)", type=["pdf"])
        paginas_por_carta = int(st.number_input(
            "Páginas por carta", min_value=1, max_value=MAX_PAGINAS_POR_CARTA, value=1, step=1,
            key="paginas_por_carta", disabled=tarea.activo,
            help="Todas las cartas del PDF deben tener esta misma cantidad de páginas, con el "
                 "encabezado (nombre del destinatario) en la primera. Con escaneo a doble cara, "
                 "cuenta también los reversos."))
        if pdf_file is not None:
            n_pag = contar_paginas_pdf(pdf_file)
            if n_pag is None:
                st.warning("No se pudo leer el número de páginas de este PDF.")
            elif paginas_por_carta == 1:
                st.caption(f"El PDF tiene **{n_pag}** página(s): una carta por página.")
            else:
                cartas, sobran = -(-n_pag // paginas_por_carta), n_pag % paginas_por_carta
                st.caption(f"El PDF tiene **{n_pag}** páginas → **{cartas}** cartas de "
                           f"{paginas_por_carta} páginas.")
                if sobran:
                    st.warning(f"{n_pag} páginas no se reparten exacto en cartas de {paginas_por_carta}: "
                               f"la última carta tendrá solo {sobran} página(s). Puedes procesarlo igual, "
                               "pero revisa que no falte ni sobre ninguna hoja: si a una carta le falta una "
                               "página, las siguientes quedan corridas.")

        b1, b2 = st.columns([1, 1])
        iniciar = b1.button("🚀 Iniciar OCR y División", type="primary",
                            disabled=tarea.activo or pdf_file is None)
        if b2.button("⏹ Cancelar", disabled=not tarea.activo, key="cancel_proc"):
            tarea.cancelar()

        if iniciar:
            # Se guarda UNA vez, al pulsar (no en cada rerun), y NO se borra: el hilo
            # sigue leyendo este archivo después de que termine este script.
            os.makedirs(CARPETA_ENTRADA, exist_ok=True)
            ruta_pdf = os.path.join(CARPETA_ENTRADA, pdf_file.name)
            with open(ruta_pdf, "wb") as f:
                f.write(pdf_file.getbuffer())
            try:
                tarea.iniciar(pdf_path=ruta_pdf, paginas_por_carta=paginas_por_carta)
                st.rerun()
            except Exception as e:
                st.error(f"No se pudo iniciar: {e}")

        @st.fragment(run_every=2)
        def panel_proceso():
            e = tarea.estado()
            vigilar_fin(e)
            actual, total = e["progreso"]
            st.progress(actual / total if total else 0.0,
                        text=f"⏳ Página {actual} de {total}" if total else "Sin proceso en curso")
            st.write(f"**Procesamiento:** {e['fase']}")
            r = e["resumen"]
            if isinstance(r, dict) and r.get("otra_longitud"):
                st.error(f"Este PDF ya se procesó con {r['otra_longitud']} página(s) por carta y no se "
                         "puede procesar con otra cantidad: las personas ya asignadas quedarían duplicadas. "
                         "Si la cantidad anterior era incorrecta, reinicia la campaña y vuelve a empezar.")
            elif isinstance(r, dict) and r.get("ya_procesado"):
                st.warning("Este PDF ya se había procesado por completo: no se hizo nada. "
                           "Si agregaste personas después, usa «Reintentar páginas sin coincidencia» (abajo).")
            elif isinstance(r, dict):
                c1, c2, c3, c4 = st.columns(4)
                if r.get("paginas_por_carta", 1) > 1:
                    c1.metric("Cartas", r["total_cartas"],
                              help=f"{r['total_paginas']} páginas, {r['paginas_por_carta']} por carta")
                else:
                    c1.metric("Páginas", r["total_paginas"])
                c2.metric("OK", r["OK"])
                c3.metric("Para Revisar", r["REVISAR"] + r["DUPLICADO_REVISAR"])
                c4.metric("Sin Match", r["SIN_MATCH"])
                if r.get("posible_desalineado"):
                    st.warning(f"Hubo varias cartas seguidas sin coincidencia. Revisa que todas las cartas "
                               f"tengan {r['paginas_por_carta']} páginas: si a una le falta o le sobra una, "
                               "las siguientes quedan corridas. Revisa también la carta **anterior** a la "
                               "primera sin coincidencia (en el registro de actividad): puede haber quedado "
                               "con una página de otra persona.")
            with st.expander("Registro de actividad", expanded=True):
                st.code("\n".join(e["logs"]) or "—", language=None)

        panel_proceso()

        st.divider()
        st.markdown("**¿Agregaste personas después de procesar el PDF?**")
        st.caption("Vuelve a comparar las páginas «sin coincidencia» contra la lista actual, sin repetir "
                   "el OCR. Las que ahora coinciden se renombran con el nombre de la persona.")
        n_sin_match = paginas_por_estado().get("SIN_MATCH", 0)
        if st.button(f"🔁 Reintentar páginas sin coincidencia ({n_sin_match})", key="btn_rematch",
                     disabled=tarea.activo or n_sin_match == 0):
            with st.spinner("Comparando contra la lista actual..."):
                rr = reintentar_sin_match(log=lambda m: None)
            st.session_state.pop("zip_lote", None)  # los PDFs cambiaron: el ZIP preparado ya no vale
            asignadas = rr["OK"] + rr["REVISAR"] + rr["DUPLICADO_REVISAR"]
            if asignadas:
                st.success(f"{asignadas} página(s) asignadas: {rr['OK']} OK, {rr['REVISAR']} por revisar, "
                           f"{rr['DUPLICADO_REVISAR']} duplicadas. Siguen sin coincidencia: {rr['siguen_sin_match']}.")
            else:
                st.info(f"Ninguna página coincide todavía ({rr['siguen_sin_match']} siguen sin coincidencia).")
            if rr["con_problema"]:
                st.warning(f"{rr['con_problema']} página(s) no se pudieron mover (falta el PDF o está en uso).")

        st.divider()
        st.markdown("**Descargar los PDFs divididos (un ZIP por lote)**")
        st.caption("Incluye solo las cartas con coincidencia segura (OK), con el nombre de cada persona. "
                   "Pulsa «Preparar ZIP» y, cuando termine, aparece el botón de descarga. "
                   "Se descarga por lote para que los archivos no sean enormes.")
        lotes = listar_lotes()
        if not lotes:
            st.info("Aún no hay lotes procesados.")
        for lt in lotes:
            c1, c2, c3 = st.columns([5, 2, 3])
            c1.write(f"**Lote {lt['id']}** · {lt['pdf_origen']} · {lt['fecha']}")
            if (lt["paginas_por_carta"] or 1) > 1:
                c2.write(f"{int(lt['ok'])} OK de {lt['total_cartas']} cartas "
                         f"({lt['paginas_por_carta']} págs. c/u)")
            else:
                c2.write(f"{int(lt['ok'])} OK de {lt['total_paginas'] or 0} págs.")
            listo = st.session_state.get("zip_lote")
            if listo and listo["id"] == lt["id"]:
                c3.download_button(f"⬇️ Descargar ({listo['n']} PDF)", data=listo["datos"],
                                   file_name=nombre_zip(lt), mime="application/zip",
                                   key=f"dl_zip_{lt['id']}", width="stretch")
                if listo["faltantes"]:
                    st.warning(f"Lote {lt['id']}: {len(listo['faltantes'])} PDF no se encontraron en disco "
                               "y no se incluyeron.")
            elif c3.button("📦 Preparar ZIP", key=f"prep_zip_{lt['id']}", width="stretch",
                           disabled=tarea.activo or int(lt["ok"]) == 0):
                with st.spinner("Empaquetando..."):
                    datos, n, faltantes = zip_de_lote(lt["id"])
                st.session_state.zip_lote = {"id": lt["id"], "datos": datos, "n": n,
                                             "faltantes": faltantes}
                st.rerun()

# ==========================================
# SECCIÓN 2: REPORTES
# ==========================================
elif menu == "Reportes":
    banner("📊 Reportes del Procesamiento")

    st.subheader("Indicadores del Motor OCR y Base de Datos")
    v = verificar_completitud()
    pag = paginas_por_estado()
    k1, k2, k3, k4 = st.columns(4)
    k1.metric("Destinatarios en Lista", v["total_lista"])
    k2.metric("Cartas Procesadas", v["paginas_procesadas"],
              help="Con una página por carta, coincide con las páginas procesadas.")
    k3.metric("Total SIN_MATCH", pag.get("SIN_MATCH", 0))
    k4.metric("Por revisar (REVISAR + DUPLICADO + ERROR)",
              v["paginas_por_revisar"] - pag.get("SIN_MATCH", 0),
              help=f"Destinatarios aún sin carta: {v['destinatarios_pendientes']}")
    st.markdown("---")

    st.subheader("🔍 Seguimiento por persona")
    seg = consultar_seguimiento()
    if seg.empty:
        st.info("📭 No hay registros en la base de datos local actualmente.")
    else:
        f_estado = st.selectbox("Estado final:", ["Todos"] + sorted(seg["Estado final"].unique()),
                                key="f_estado_final")
        vista = seg if f_estado == "Todos" else seg[seg["Estado final"] == f_estado]
        st.dataframe(vista, width="stretch", hide_index=True)
        st.download_button("📥 Descargar esta tabla (Excel)",
                           data=excel_a_bytes({"Seguimiento": vista}),
                           file_name="seguimiento.xlsx", mime=MIME_XLSX, key="dl_seguimiento")

    rev = consultar_por_revisar()
    if not rev.empty:
        with st.expander(f"⚠️ Cartas por revisar manualmente: {len(rev)}"):
            st.caption("Estas cartas no se asignaron a nadie con certeza, por eso no figuran como "
                       "«Carta lista» en la tabla de seguimiento.")
            st.dataframe(rev, width="stretch", hide_index=True)

    st.divider()
    st.subheader("📥 Reporte final (Excel de control)")
    st.caption("Resumen, seguimiento por persona con el estado de su carta y las cartas por revisar.")
    if st.button("Generar y Descargar Excel de Control", type="primary", key="btn_reporte"):
        with st.spinner("Construyendo reporte analítico..."):
            ruta_rep = generar_reporte_control(log=lambda m: None)
        if ruta_rep and os.path.exists(ruta_rep):
            st.success("¡Reporte generado con éxito!")
            with open(ruta_rep, "rb") as f:
                st.download_button(
                    label="📥 Descargar reporte_control.xlsx", data=f.read(),
                    file_name="reporte_control.xlsx", mime=MIME_XLSX)
        else:
            st.error("No se pudo generar el reporte (verifica que no esté abierto en Excel).")
