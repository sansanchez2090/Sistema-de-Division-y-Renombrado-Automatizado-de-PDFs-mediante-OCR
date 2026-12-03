import base64
import os
import sys

# El código vive en src/: se agrega al path para importar `procesador` y `envios`
# como paquetes de primer nivel (así ambos comparten UNA sola copia de cada módulo).
RAIZ = os.path.dirname(os.path.abspath(__file__))
sys.path.insert(0, os.path.join(RAIZ, "src"))

# Variables de configuración desde .env (si existe). Debe ir ANTES de importar
# procesador/envios, que leen el entorno al cargarse. Lo que ya esté definido en el
# entorno del sistema tiene prioridad sobre el .env.
from dotenv import load_dotenv

load_dotenv(os.path.join(RAIZ, ".env"), override=False)

import pandas as pd
import streamlit as st

from src.envios import (ClienteACS, ClienteAzureMonitor, ConfigEnvio, PipelineEnvio,
                    Plantilla, campos_desconocidos, monitor_configurado, reencolar,
                    sincronizar_entregas, sincronizar_si_corresponde, ultima_sincronizacion,
                    ultimo_error_sincronizacion)
from src.envios import repositorio as repo
from src.envios.plantilla import renderizar
from src.procesador.config import CARPETA_ENTRADA, CARPETA_ENTRADA_EXCEL  # los PDFs subidos deben persistir mientras corre el hilo
from src.procesador.reporte import ESTADOS_PROBLEMA_ENTREGA
from src.procesador import (aplicar_actualizacion_correos, cargar_excel, conectar,
                        consultar_detalle_entregas, consultar_indicadores, consultar_por_revisar,
                        consultar_seguimiento, planificar_reenvio_rebotados,
                        aplicar_reenvio_rebotados,
                        excel_a_bytes,
                        generar_reporte_control, listar_hojas, listar_lotes, nombre_zip,
                        paginas_por_estado,
                        planificar_actualizacion_correos, reintentar_sin_match, reiniciar_campana,
                        verificar_completitud, verificar_dependencias, zip_de_lote)

CFG = ConfigEnvio()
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
    st.markdown(f'<div class="titulo-banner"><h1>{titulo}</h1></div>', unsafe_allow_html=True)


# --- Estado de sesión ---
# La plantilla vive en variables PROPIAS (no en la key del widget): Streamlit borra el
# estado de los widgets que no se dibujan, y la plantilla se usa desde dos páginas.
_DEFAULTS = {
    "metricas_carga": {"nuevos": 0, "ya_existian": 0, "total_db": 0},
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
    "avisos_carga": {"sin_correo": [], "hojas_sin_correo": [], "conflictos": []},
    "plan_correos": None,
}
for k, v in _DEFAULTS.items():
    st.session_state.setdefault(k, v)


# Un único pipeline por servidor: sobrevive a los reruns de Streamlit (cada clic
# re-ejecuta este script) y a recargas de página. Los hilos viven aquí, no en la sesión.
@st.cache_resource
def obtener_pipeline() -> PipelineEnvio:
    return PipelineEnvio(CFG)


pipe = obtener_pipeline()


@st.cache_resource
def obtener_monitor():
    """(cliente, error): cliente de Azure Monitor, None si no está configurado, o el error."""
    if not monitor_configurado():
        return None, None
    try:
        return ClienteAzureMonitor(), None
    except Exception as e:
        return None, str(e)


def plantilla_actual():
    return Plantilla(st.session_state.plantilla_asunto, st.session_state.plantilla_cuerpo)


def crear_cliente():
    return ClienteACS(CFG)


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
    c1.metric("Cartas listas por enviar", e["por_enviar"])
    c2.metric("Enviándose ahora", env.get("ENVIANDO", 0))
    c3.metric("Enviados", enviados)
    c4.metric("Con problemas", problemas,
              help="FALLIDO + SIN_CORREO + INCIERTO. Detalle en Monitoreo y Reportes.")
    return enviados, problemas, total


def guardar_excel_subido(archivo, prefijo=""):
    """Guarda el Excel subido en DIR_DATOS/entrada_excel (se conserva) y devuelve su ruta."""
    os.makedirs(CARPETA_ENTRADA_EXCEL, exist_ok=True)
    ruta = os.path.join(CARPETA_ENTRADA_EXCEL, prefijo + os.path.basename(archivo.name))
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
    st.warning("Esta acción **borra todo**: destinatarios, páginas, envíos y estados de entrega, "
               "más los PDFs divididos y los archivos subidos (PDF y Excel). No se puede deshacer.")
    st.markdown(f"- Destinatarios en la lista: **{v['total_lista']}**\n"
                f"- Reporte final: **se genera siempre** antes de borrar (si falla, no se borra nada)\n"
                f"- Copia de la base de datos: **{'sí' if guardar_copia else 'no'}**")
    c1, c2 = st.columns(2)
    if c2.button("Cancelar", width="stretch"):
        st.rerun()
    if c1.button("Sí, reiniciar", type="primary", width="stretch"):
        cliente_monitor, _ = obtener_monitor()
        if cliente_monitor is not None:  # que el reporte final incluya los últimos rebotes
            sincronizar_entregas(cliente_monitor)
        info, avisos = {}, []
        if reiniciar_campana(respaldar=guardar_copia, info=info, log=avisos.append):
            ruta = info.get("reporte")
            datos = None
            if ruta and os.path.exists(ruta):
                with open(ruta, "rb") as f:
                    datos = f.read()
            st.session_state.reinicio_resultado = {"reporte_bytes": datos, "reporte_ruta": ruta}
            st.session_state.metricas_carga = _DEFAULTS["metricas_carga"].copy()
            st.session_state.avisos_carga = {"sin_correo": [], "hojas_sin_correo": [], "conflictos": []}
            st.session_state.plan_correos = None
            st.session_state.pop("zip_lote", None)
            pipe.limpiar()  # registro de actividad, progreso y resumen de la campaña anterior
            st.rerun(scope="fragment")
        else:
            for a in avisos:
                st.error(a)


# --- NAVEGACIÓN LATERAL ---
with st.sidebar:
    logo_path = "logo_procuraduria.jpg"
    if os.path.exists(logo_path):
        st.image(logo_path, width="stretch")
    else:
        st.markdown("### 🛡️ PGN")
    st.markdown("Automatización de Cartas PGN")

    menu = st.radio("Navegación", ["Procesamiento de archivos", "Envío Masivo de Correos",
                                   "Monitoreo y Reportes"])
    st.divider()

    guardar_copia = st.checkbox(
        "Guardar copia de la base de datos al reiniciar", value=False,
        help="El reporte final se genera siempre. La copia contiene datos personales: "
             "Marcar solo si se requiere.")
    if st.button("🔄 Reiniciar Campaña", type="secondary", width="stretch",
                 disabled=pipe.activo, help="Se bloquea mientras hay un proceso en marcha."):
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
                sin_correo, hojas_sin_correo, conflictos = [], [], []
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
                            sin_correo += res["sin_correo"]
                            conflictos += res["conflictos_detalle"]
                            hojas_sin_correo += [f"'{h}' de '{nombre_archivo}'" for h in res["hojas_sin_correo"]]
                            for h in res["hojas_con_error"]:
                                st.warning(f"Pestaña '{h}' de '{nombre_archivo}' NO se cargó (revisa ID/Nombre).")
                        except Exception as e:
                            st.error(f"No se pudo importar '{nombre_archivo}': {e}")
                st.session_state.metricas_carga = {
                    "nuevos": total_nuevos, "ya_existian": total_existian,
                    "total_db": verificar_completitud()["total_lista"]}
                st.session_state.avisos_carga = {"sin_correo": sin_correo,
                                                 "hojas_sin_correo": hojas_sin_correo,
                                                 "conflictos": conflictos}

        av = st.session_state.avisos_carga
        for h in av["hojas_sin_correo"]:
            st.warning(f"La pestaña {h} no tiene ningún correo válido. ¿La columna se llama "
                       "«Correo» o «Correo electrónico»?")
        if av["sin_correo"]:
            st.warning(f"{len(av['sin_correo'])} persona(s) sin correo válido en el Excel cargado. "
                       "Corrígelas y usa «Actualizar correos» (abajo).")
            with st.expander("Ver quiénes"):
                st.write(", ".join(av["sin_correo"]))

        if av["conflictos"]:
            st.warning(f"{len(av['conflictos'])} persona(s) NO se cargaron porque su nombre ya existe "
                       "en la base con otro archivo, pestaña o ID.")
            with st.expander("Ver detalle de los conflictos"):
                st.write("\n".join(f"- {x}" for x in av["conflictos"]))
        if st.session_state.metricas_carga["ya_existian"]:
            st.info("Al volver a cargar un Excel, las personas que ya existían **no se modifican**. "
                    "Para corregir correos usa «Actualizar correos».")

        st.divider()
        with st.expander("✏️ Actualizar correos de personas ya cargadas"):
            st.caption("Solo cambia el correo: no agrega personas, no cambia nombres y no borra nada. "
                       "Las personas con envío «sin correo» o «fallido» vuelven a la cola; "
                       "a quienes ya se les envió NO se les reenvía.")
            f_cor = st.file_uploader("Excel con los correos corregidos", type=["xlsx", "xlsm"],
                                     key="excel_correos")
            if f_cor:
                temp_cor = guardar_excel_subido(f_cor, prefijo="correos_")
                try:
                    hojas_cor = listar_hojas(temp_cor)
                    sel_cor = st.multiselect("Pestañas a revisar:", hojas_cor, default=hojas_cor,
                                             key="hojas_correos")
                    if st.button("🔍 Revisar cambios", key="btn_revisar_correos"):
                        st.session_state.plan_correos = planificar_actualizacion_correos(temp_cor, sel_cor)
                except Exception as e:
                    st.error(f"No se pudo leer el Excel: {e}")

            plan = st.session_state.plan_correos
            if plan:
                if plan["cambios"]:
                    st.dataframe(pd.DataFrame([{
                        "Nombre": c["nombre"], "Correo actual": c["correo_anterior"] or "(vacío)",
                        "Correo nuevo": c["correo_nuevo"], "Estado del envío": c["estado_envio"],
                        "Qué pasará": c["accion"]} for c in plan["cambios"]]),
                        width="stretch", hide_index=True)
                else:
                    st.info("No hay correos para actualizar.")
                st.caption(f"Sin cambios: {plan['sin_cambio']} · Correos vacíos en el Excel "
                           f"(no se borra nada): {plan['sin_correo_en_excel']}")
                for titulo, clave in (("No están en la base (se ignoran)", "no_encontrados"),
                                      ("El ID no coincide con la base (se ignoran)", "id_distinto"),
                                      ("Correo inválido o nombre repetido (se ignoran)", "invalidos"),
                                      ("Pestañas con problemas", "hojas_con_error")):
                    if plan[clave]:
                        with st.expander(f"⚠️ {titulo}: {len(plan[clave])}"):
                            st.write("\n".join(f"- {x}" for x in plan[clave]))
                if st.button("✅ Aplicar actualización", type="primary", key="btn_aplicar_correos",
                             disabled=pipe.activo or not plan["cambios"]):
                    try:
                        r = aplicar_actualizacion_correos(plan, log=lambda m: None)
                        st.session_state.plan_correos = None
                        st.success(f"{r['actualizados']} correo(s) actualizados; "
                                   f"{r['reencolados']} envío(s) vuelven a la cola.")
                    except Exception as e:
                        st.error(str(e))

        with zona_kpis:
            m1, m2, m3 = st.columns(3)
            m1.metric("Total en Lista de Destinatarios", verificar_completitud()["total_lista"])
            m2.metric("Registros Nuevos Agregados", st.session_state.metricas_carga["nuevos"])
            m3.metric("Registros que ya Existían", st.session_state.metricas_carga["ya_existian"])

    with sub_tab2:
        st.subheader("División y Reconocimiento Óptico (OCR)")
        pdf_file = st.file_uploader("Sube el lote de cartas escaneadas (.pdf)", type=["pdf"])

        b1, b2 = st.columns([1, 1])
        iniciar = b1.button("🚀 Iniciar OCR y División", type="primary",
                            disabled=pipe.activo or pdf_file is None)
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
                pipe.iniciar(pdf_path=ruta_pdf, enviar=False)  # solo procesar
                st.rerun()
            except Exception as e:
                st.error(f"No se pudo iniciar: {e}")

        @st.fragment(run_every=2)
        def panel_proceso():
            e = pipe.estado()
            vigilar_fin(e)
            actual, total = e["progreso"]
            st.progress(actual / total if total else 0.0,
                        text=f"⏳ Página {actual} de {total}" if total else "Sin proceso en curso")
            st.write(f"**Procesamiento:** {e['fases']['proceso']}")
            r = e["resumen"]
            if isinstance(r, dict) and r.get("ya_procesado"):
                st.warning("Este PDF ya se había procesado por completo: no se hizo nada. "
                           "Si agregaste personas después, usa «Reintentar páginas sin coincidencia» (abajo).")
            elif isinstance(r, dict):
                c1, c2, c3, c4 = st.columns(4)
                c1.metric("Páginas", r["total_paginas"]); c2.metric("OK", r["OK"])
                c3.metric("Para Revisar", r["REVISAR"] + r["DUPLICADO_REVISAR"])
                c4.metric("Sin Match", r["SIN_MATCH"])
            with st.expander("Registro de actividad", expanded=True):
                st.code("\n".join(e["logs"]) or "—", language=None)

        panel_proceso()

        st.divider()
        st.markdown("**¿Agregaste personas después de procesar el PDF?**")
        st.caption("Vuelve a comparar las páginas «sin coincidencia» contra la lista actual, sin repetir "
                   "el OCR. Las que ahora coinciden se renombran con el nombre de la persona.")
        n_sin_match = paginas_por_estado().get("SIN_MATCH", 0)
        if st.button(f"🔁 Reintentar páginas sin coincidencia ({n_sin_match})", key="btn_rematch",
                     disabled=pipe.activo or n_sin_match == 0):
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
                           disabled=pipe.activo or int(lt["ok"]) == 0):
                with st.spinner("Empaquetando..."):
                    datos, n, faltantes = zip_de_lote(lt["id"])
                st.session_state.zip_lote = {"id": lt["id"], "datos": datos, "n": n,
                                             "faltantes": faltantes}
                st.rerun()

# ==========================================
# SECCIÓN 2: ENVÍO MASIVO DE CORREOS
# ==========================================
elif menu == "Envío Masivo de Correos":
    banner("✉️ Envío Masivo de Correos (Azure Communication Services)")
    st.markdown("Configura la plantilla, revisa la vista previa e inicia el envío. "
                "Solo se envían las cartas con coincidencia segura (OK).")

    st.subheader("📝 Configuración de la Plantilla de Correo")
    asunto = st.text_input("Asunto del Correo:", value=st.session_state.plantilla_asunto)
    cuerpo = st.text_area("Cuerpo del Mensaje (Usa {nombre} y {radicado} como campos dinámicos):",
                          value=st.session_state.plantilla_cuerpo, height=200)
    st.session_state.plantilla_asunto, st.session_state.plantilla_cuerpo = asunto, cuerpo

    malos = campos_desconocidos(asunto) + campos_desconocidos(cuerpo)
    if malos:
        st.error(f"Campos dinámicos desconocidos: {', '.join(malos)}. "
                 "Disponibles: {nombre}, {cargo}, {entidad}, {id} y {radicado}.")
    st.info("💡 `{nombre}`, `{cargo}`, `{entidad}` y `{radicado}` (= columna ID del Excel) "
            "se personalizan por destinatario.")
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
        st.caption(f"Vista previa con datos reales del primer destinatario "
                   f"(nombre: {datos['nombre']}, radicado/ID: {datos['id']}). Verifica que sean correctos.")
    try:
        asunto_v, _, html_v = renderizar(plantilla_actual(), datos, CFG.pie_html(), CFG.pie_texto())
        with st.container(border=True):
            st.markdown(f"**Asunto:** {asunto_v}")
            st.caption("El adjunto será el PDF de cada persona. El pie de página es fijo (corporativo).")
            mostrar_html(con_logo_embebido(html_v), 480)
        pie_ok = True
    except FileNotFoundError as e:
        st.error(str(e))
        pie_ok = False
    st.divider()

    por_enviar = pipe.estado()["por_enviar"]
    cupo = pipe.cupo_hora()
    tope = st.number_input(
        "Tope de envíos en esta ejecución", min_value=1, step=1, value=CFG.tope_envios,
        help="Limita cuántos correos salen cada vez. Lo que no alcance queda pendiente y "
             "sale en la siguiente ejecución.")
    sin_cupo = cupo["limite"] > 0 and cupo["disponibles"] == 0
    saldran = min(int(tope), por_enviar, cupo["disponibles"] if cupo["limite"] else por_enviar)
    st.caption(f"Cartas listas por enviar: **{por_enviar}**. Ahora se enviarán **{saldran}**"
               + (f"; las otras {por_enviar - saldran} quedarán pendientes." if por_enviar > saldran else "."))
    if cupo["limite"]:
        st.caption(f"Cuota por hora: **{cupo['usados']} de {cupo['limite']}** usados en la última hora "
                   f"(ritmo máximo: {CFG.max_por_minuto} por minuto)."
                   + (f" Se libera un cupo a las **{cupo['libre_a']:%H:%M}**." if sin_cupo else ""))
    if st.button("🚀 Iniciar envío masivo", type="primary",
                 disabled=pipe.activo or bool(malos) or not pie_ok or por_enviar == 0 or sin_cupo):
        try:
            pipe.iniciar(plantilla_actual(), cliente=crear_cliente(), tope=int(tope))
            st.rerun()
        except Exception as e:
            st.error(f"No se pudo iniciar el envío: {e}")
    if st.button("⏹ Cancelar envío", disabled=not pipe.activo, key="cancel_envio"):
        pipe.cancelar()

    @st.fragment(run_every=2)
    def panel_envio():
        e = pipe.estado()
        vigilar_fin(e)
        st.write(f"**Envío:** {e['fases']['envio']}")
        metricas_envio(e)
        with st.expander("Registro de actividad", expanded=False):
            st.code("\n".join(e["logs"]) or "—", language=None)

    panel_envio()

# ==========================================
# SECCIÓN 3: MONITOREO Y REPORTES
# ==========================================
elif menu == "Monitoreo y Reportes":
    banner("📊 Monitoreo General y Reportes")
    tab1, tab2, tab3 = st.tabs(["📊 Procesamiento y OCR", "✉️ Envío Masivo de Correos",
                                "📬 Rebotes y Reporte final"])

    with tab1:
        st.subheader("Indicadores del Motor OCR y Base de Datos")
        v = verificar_completitud()
        pag = paginas_por_estado()
        st.markdown("---")
        k1, k2, k3, k4 = st.columns(4)
        k1.metric("Destinatarios en Lista", v["total_lista"])
        k2.metric("Páginas Procesadas", v["paginas_procesadas"])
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
            with st.expander(f"⚠️ Páginas por revisar manualmente: {len(rev)}"):
                st.caption("Estas páginas no se asignaron a nadie con certeza, por eso no aparecen "
                           "en la tabla de seguimiento.")
                st.dataframe(rev, width="stretch", hide_index=True)

    with tab2:
        st.subheader("Indicadores de Despacho (Azure Communication Services)")

        @st.fragment(run_every=2)
        def panel_monitoreo_envio():
            e = pipe.estado()
            vigilar_fin(e)
            st.markdown("---")
            enviados, problemas, total = metricas_envio(e)
            st.progress(enviados / total if total else 0.0,
                        text=f"Progreso de la campaña: {enviados} / {total} enviados"
                             + (f"  ·  tasa de problemas: {problemas / total:.0%}" if total else ""))
            st.markdown("---")
            con = conectar()
            try:
                filas = repo.listar_envios(con)
            finally:
                con.close()
            if filas:
                dfe = pd.DataFrame([dict(f) for f in filas])
                filtro = st.selectbox("Filtrar por estado de envío:",
                                      ["Todos"] + sorted(dfe["Estado"].unique()), key="f_env")
                st.dataframe(dfe if filtro == "Todos" else dfe[dfe["Estado"] == filtro],
                             width="stretch", hide_index=True)
            else:
                st.info("Aún no hay envíos registrados.")

        panel_monitoreo_envio()

        st.caption("**ENVIADO** = ACS aceptó el correo (no garantiza que llegó: mira rebotes y entrega en la "
                   "pestaña «Rebotes y Reporte final»). **INCIERTO** = hubo un corte y no se sabe si salió: "
                   "verifica en ACS antes de reintentar.")
        r1, r2 = st.columns(2)
        if r1.button("🔁 Reintentar FALLIDOS", disabled=pipe.activo):
            con = conectar()
            n = reencolar(con, ("FALLIDO",)); con.close()
            st.success(f"{n} envío(s) devueltos a la cola. Ve a «Envío Masivo de Correos» y pulsa «Iniciar envío masivo».")
        if r2.button("⚠️ Reintentar INCIERTOS (puede duplicar)", disabled=pipe.activo):
            con = conectar()
            n = reencolar(con, ("INCIERTO",)); con.close()
            st.warning(f"{n} envío(s) devueltos a la cola.")
        st.caption("Los SIN_CORREO se corrigen con «Actualizar correos» (en Procesamiento de archivos): "
                   "al aplicar la actualización vuelven solos a la cola.")

    with tab3:
        st.subheader("Rebotes y estado de entrega (Azure Monitor)")
        cliente_monitor, error_monitor = obtener_monitor()
        if error_monitor:
            st.error(f"No se pudo iniciar la conexión con Azure Monitor: {error_monitor}")
        elif cliente_monitor is None:
            st.info("El monitor de ACS aún no está configurado: define `LOG_ANALYTICS_WORKSPACE_ID` en el "
                    "`.env` (ver el README). Mientras tanto, los correos enviados figuran como "
                    "«Enviado (sin confirmar)».")

        b_sync, b_info = st.columns([1, 3])
        forzar = b_sync.button("🔄 Sincronizar ahora", key="btn_sync", disabled=cliente_monitor is None)
        resultado_sync = None
        if cliente_monitor is not None:
            with st.spinner("Consultando Azure Monitor..."):
                resultado_sync = (sincronizar_entregas(cliente_monitor) if forzar
                                  else sincronizar_si_corresponde(cliente_monitor))
        ultima = ultima_sincronizacion()
        b_info.caption(f"Última sincronización: **{ultima:%Y-%m-%d %H:%M:%S}**" if ultima
                       else "Todavía no se ha sincronizado con ACS.")
        if resultado_sync and resultado_sync["error"]:
            st.warning(f"No se pudo sincronizar con ACS: {resultado_sync['error']} "
                       "Se muestran los últimos datos guardados.")
        elif forzar and resultado_sync:
            st.success(f"Sincronizado: {resultado_sync['nuevos']} informe(s) nuevo(s), "
                       f"{resultado_sync['actualizados']} actualizado(s).")

        ind = consultar_indicadores()
        st.markdown("**Personas**")
        p1, p2, p3, p4 = st.columns(4)
        p1.metric("Destinatarios en la lista", ind["personas"])
        p2.metric("Personas alcanzadas", ind["personas_alcanzadas"],
                  help="Al menos uno de sus correos fue entregado. Es la cifra que da certeza de que "
                       "la carta llegó a la persona.")
        p3.metric("Personas sin alcanzar", ind["personas_sin_alcanzar"],
                  help="Se les envió, pero ninguno de sus correos llegó (rebotaron, se suprimieron o "
                       "cayeron en spam).")
        p4.metric("Personas sin enviar", ind["personas_sin_enviar"],
                  help="Aún sin envío: sin carta, sin correo, fallidas o en cola.")
        st.markdown("---")
        st.markdown("**Correos** (una persona puede tener más de uno)")
        m0, m1, m2, m3, m4 = st.columns(5)
        m0.metric("Correos enviados", ind["correos_enviados"])
        m1.metric("Entregados", ind["entregados"])
        m2.metric("Sin confirmar", ind["sin_confirmar"],
                  help="ACS aceptó el correo, pero aún no informó el resultado de la entrega.")
        m3.metric("Rebotados / no entregados", ind["rebotados"],
                  help="Incluye los suprimidos por ACS.")
        m4.metric("Spam / cuarentena", ind["spam"])
        st.caption("«Entregado» significa que el servidor de correo del destinatario recibió el mensaje; "
                   "no garantiza que esté en su bandeja principal ni que lo haya leído.")
        st.markdown("---")

        st.markdown("**Informes de entrega recibidos de ACS**")
        det = consultar_detalle_entregas()
        if det.empty:
            st.info("Aún no hay informes de entrega. Llegan después del envío; pulsa «Sincronizar ahora» "
                    "pasados unos minutos.")
        else:
            vista_det = st.selectbox("Mostrar:", ["Solo problemas", "Todos", "Entregados"], key="f_entrega")
            if vista_det == "Solo problemas":
                det = det[det["Entrega"].isin(ESTADOS_PROBLEMA_ENTREGA)]
            elif vista_det == "Entregados":
                det = det[det["Entrega"] == "Entregado"]
            if det.empty:
                st.success("No hay rebotes ni problemas de entrega en esta vista.")
            else:
                st.dataframe(det, width="stretch", hide_index=True)
                st.download_button("📥 Descargar esta tabla (Excel)", data=excel_a_bytes({"Entregas": det}),
                                   file_name="entregas.xlsx", mime=MIME_XLSX, key="dl_entregas")

        st.divider()
        st.subheader("🔁 Reenviar a quienes no recibieron su carta")
        candidatos, sin_nuevo = planificar_reenvio_rebotados()
        if candidatos:
            st.caption("Personas a las que se envió pero **ningún correo llegó**, y que ya tienen un correo "
                       "nuevo (se cargó con «Actualizar correos»). Al reenviar se quitan las direcciones que "
                       "rebotaron y la carta vuelve a la cola; luego pulsa «Iniciar envío masivo».")
            st.dataframe(pd.DataFrame([{"Nombre": c["nombre"], "No llegó a": c["no_llego"],
                                        "Se enviará a": c["correo_resultante"]} for c in candidatos]),
                         width="stretch", hide_index=True)
            if st.button(f"🔁 Reenviar a {len(candidatos)} persona(s)", key="btn_reenviar",
                         disabled=pipe.activo):
                try:
                    n = aplicar_reenvio_rebotados(candidatos, log=lambda m: None)
                    st.success(f"{n} envío(s) devueltos a la cola. Ve a «Envío Masivo de Correos» y "
                               "pulsa «Iniciar envío masivo».")
                except Exception as e:
                    st.error(str(e))
        else:
            st.info("No hay personas con correo nuevo pendientes de reenviar.")
        if sin_nuevo:
            st.warning(f"{sin_nuevo} persona(s) no recibieron su carta y aún no tienen un correo nuevo. "
                       "Cárgalo en «Procesamiento de archivos → Actualizar correos».")

        st.divider()
        st.subheader("📥 Reporte final (Excel de control)")
        st.caption("Resumen, seguimiento por persona con su **estado final** y las páginas por revisar. "
                   "Antes de generarlo se sincroniza con ACS para incluir los últimos rebotes.")
        if st.button("Generar y Descargar Excel de Control", type="primary", key="btn_reporte"):
            with st.spinner("Construyendo reporte analítico..."):
                if cliente_monitor is not None:
                    previo = sincronizar_entregas(cliente_monitor)
                    if previo["error"]:
                        st.warning(f"No se pudo sincronizar con ACS ({previo['error']}). "
                                   "El reporte usa los últimos datos guardados.")
                ruta_rep = generar_reporte_control(log=lambda m: None)
            if ruta_rep and os.path.exists(ruta_rep):
                st.success("¡Reporte generado con éxito!")
                with open(ruta_rep, "rb") as f:
                    st.download_button(
                        label="📥 Descargar reporte_control.xlsx", data=f.read(),
                        file_name="reporte_control.xlsx", mime=MIME_XLSX)
            else:
                st.error("No se pudo generar el reporte (verifica que no esté abierto en Excel).")