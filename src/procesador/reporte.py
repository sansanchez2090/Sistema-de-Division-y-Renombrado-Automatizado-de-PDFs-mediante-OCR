"""Tablas de seguimiento y Excel de control (con formato legible)."""

import io
import os
from datetime import datetime

import pandas as pd
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter

from .config import CARPETA_REPORTES, RUTA_DB
from .db import conectar, leer_meta
from .verificacion import mostrar_verificacion, verificar_completitud

AMARILLO = "FFE605"  # color institucional (el mismo del banner de la app)

# ----------------------------------------------------------------------
# Vocabulario del "Estado final" (una sola columna para todo el recorrido)
# ----------------------------------------------------------------------
# Estado de ENTREGA que informa ACS -> (etiqueta, gravedad). Con varios correos por persona
# se muestra el peor resultado (mayor gravedad).
ENTREGA_ACS = {
    "Expanded": ("Enviado (sin confirmar)", 0),  # lista de distribución: aún sin resultado final
    "Delivered": ("Entregado", 1),
    "FilteredSpam": ("Spam", 2),
    "Quarantined": ("Cuarentena", 3),
    "Suppressed": ("Suprimido", 4),
    "Failed": ("No entregado", 5),
    "Bounced": ("Rebotado", 6),
}
_ESTADO_ENVIO = {
    "SIN_CORREO": "Sin correo", "FALLIDO": "Falló el envío", "INCIERTO": "Envío incierto",
    "ENVIANDO": "Enviando", "PENDIENTE": "Lista para enviar",
}
ESTADOS_PROBLEMA_ENTREGA = ("Rebotado", "No entregado", "Suprimido", "Spam", "Cuarentena")

_VERDE, _AMBAR, _ROJO = ("C6EFCE", "006100"), ("FFEB9C", "9C5700"), ("FFC7CE", "9C0006")
_COLOR_ESTADO = {
    "Entregado": _VERDE,
    "Lista para enviar": _AMBAR, "Enviando": _AMBAR, "Enviado (sin confirmar)": _AMBAR,
    "Carta por revisar": _AMBAR, "Sin carta": _AMBAR, "Envío incierto": _AMBAR,
    "Rebotado": _ROJO, "No entregado": _ROJO, "Suprimido": _ROJO, "Spam": _ROJO,
    "Cuarentena": _ROJO, "Sin correo": _ROJO, "Falló el envío": _ROJO,
    # estados de página (hoja "Por revisar")
    "REVISAR": _AMBAR, "DUPLICADO_REVISAR": _AMBAR, "SIN_MATCH": _ROJO, "ERROR": _ROJO,
}
_COL_ESTADO = {"Estado final", "Entrega", "Estado"}  # columnas que se colorean
_COL_LARGAS = {"Observación", "Texto leído (OCR)", "Indicador", "Motivo"}  # ajuste de línea

_SQL_BASE = """
SELECT d.id AS x_did, d.id_excel AS "ID", d.nombre AS "Nombre", d.cargo AS "Cargo",
       d.entidad AS "Entidad", d.correo AS "Correo",
       p.estado AS x_carta, e.estado AS x_envio, e.message_id AS x_mid, e.error AS x_error,
       e.enviado_en AS "Enviado el", e.correo AS "Enviado a"
FROM destinatarios d
LEFT JOIN paginas p ON p.destinatario_id = d.id AND p.archivo = d.archivo
LEFT JOIN envios e ON e.destinatario_id = d.id
ORDER BY d.excel_origen, d.pestana, CAST(d.id_excel AS INTEGER), d.id_excel
"""

_SQL_ENTREGAS = """
SELECT LOWER(message_id) AS mid, destinatario, estado, detalle, smtp, rebote_permanente
FROM entregas
"""

_SQL_DETALLE_ENTREGAS = """
SELECT en.fecha_evento AS "Hora", d.nombre AS "Nombre", en.destinatario AS "Correo",
       en.estado AS _estado, en.detalle AS _detalle, en.smtp AS "Código SMTP",
       en.rebote_permanente AS _permanente
FROM entregas en
LEFT JOIN envios e ON LOWER(e.message_id) = en.message_id
LEFT JOIN destinatarios d ON d.id = e.destinatario_id
ORDER BY en.fecha_evento DESC
"""

_SQL_POR_REVISAR = """
SELECT p.lote_id AS "Lote", p.num_pagina AS "Página", p.estado AS "Estado",
       d.nombre AS "Posible destinatario", ROUND(p.puntaje, 0) AS "Puntaje",
       p.archivo AS "Archivo", SUBSTR(COALESCE(p.texto_ocr, ''), 1, 200) AS "Texto leído (OCR)"
FROM paginas p LEFT JOIN destinatarios d ON d.id = p.destinatario_id
WHERE p.estado <> 'OK'
ORDER BY p.lote_id, p.num_pagina
"""


# ----------------------------------------------------------------------
# Consultas (las mismas tablas que se ven en pantalla y se descargan)
# ----------------------------------------------------------------------
def _consultar(sql, ruta_db):
    con = conectar(ruta_db)
    try:
        return pd.read_sql_query(sql, con)
    finally:
        con.close()


def _etiqueta_entrega(estado):
    return ENTREGA_ACS.get(estado, (f"Entrega: {estado}", 0))


def _texto_entrega(detalle, smtp, permanente):
    partes = [p for p in ((detalle or "").strip(), f"SMTP {smtp}" if smtp else "") if p]
    texto = " · ".join(partes)
    if permanente == 1:
        texto += " (rebote permanente)" if texto else "Rebote permanente"
    return texto


def _peor_entrega_por_mensaje(entregas):
    """{message_id: (etiqueta, gravedad, texto)} con el peor resultado entre sus destinatarios."""
    peor = {}
    for f in entregas.itertuples(index=False):
        etiqueta, gravedad = _etiqueta_entrega(f.estado)
        actual = peor.get(f.mid)
        if actual is None or gravedad > actual[1]:
            peor[f.mid] = (etiqueta, gravedad, _texto_entrega(f.detalle, f.smtp, f.rebote_permanente))
    return peor


def _estado_final(carta, envio, entrega):
    if envio == "ENVIADO":
        return entrega[0] if entrega else "Enviado (sin confirmar)"
    if envio in _ESTADO_ENVIO:
        return _ESTADO_ENVIO[envio]
    return {"OK": "Lista para enviar", "REVISAR": "Carta por revisar"}.get(carta, "Sin carta")


def consultar_seguimiento(ruta_db=RUTA_DB):
    """
    Una fila por persona con UNA sola columna de estado ("Estado final") que cubre todo el
    recorrido: sin carta → lista para enviar → enviado → entregado / rebotado / etc.
    """
    base = _consultar(_SQL_BASE, ruta_db)
    peor = _peor_entrega_por_mensaje(_consultar(_SQL_ENTREGAS, ruta_db))

    estados, observaciones = [], []
    for f in base.itertuples(index=False):
        entrega = peor.get((f.x_mid or "").lower()) if f.x_envio == "ENVIADO" else None
        estados.append(_estado_final(f.x_carta, f.x_envio, entrega))
        observaciones.append((entrega[2] if entrega and entrega[2] else f.x_error) or "")

    base["Estado final"] = estados
    base["Observación"] = observaciones
    base["Enviado el"] = base["Enviado el"].str.replace("T", " ", regex=False)
    columnas = ["ID", "Nombre", "Cargo", "Entidad", "Correo", "Estado final",
                "Enviado el", "Enviado a", "Observación"]
    return base[columnas].fillna("")


def consultar_detalle_entregas(ruta_db=RUTA_DB):
    """Un evento de entrega por fila (lo último que ACS informó de cada correo)."""
    df = _consultar(_SQL_DETALLE_ENTREGAS, ruta_db)
    df["Entrega"] = [_etiqueta_entrega(e)[0] for e in df["_estado"]]
    df["Motivo"] = [_texto_entrega(d, s, p) for d, s, p in
                    zip(df["_detalle"], df["Código SMTP"], df["_permanente"])]
    df["Hora"] = df["Hora"].str.replace("T", " ", regex=False)
    return df[["Hora", "Nombre", "Correo", "Entrega", "Motivo", "Código SMTP"]].fillna("")


def consultar_por_revisar(ruta_db=RUTA_DB):
    """Páginas que NO se asignaron con certeza (no aparecen en el seguimiento por persona)."""
    return _consultar(_SQL_POR_REVISAR, ruta_db).fillna("")


# ----------------------------------------------------------------------
# Formato de Excel
# ----------------------------------------------------------------------
def _formatear_hoja(ws, filtro=True):
    fino = Side(style="thin", color="D9D9D9")
    bordes = Border(left=fino, right=fino, top=fino, bottom=fino)

    encabezados = [c.value for c in ws[1]]
    for c in ws[1]:
        c.font = Font(bold=True, color="000000")
        c.fill = PatternFill("solid", fgColor=AMARILLO)
        c.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        c.border = Border(bottom=Side(style="medium", color="000000"))
    ws.row_dimensions[1].height = 26

    for fila in ws.iter_rows(min_row=2):
        for c in fila:
            enc = encabezados[c.column - 1]
            c.border = bordes
            c.alignment = Alignment(horizontal="left" if enc == "Valor" else None,
                                    vertical="top", wrap_text=enc in _COL_LARGAS)
            if enc in _COL_ESTADO and c.value in _COLOR_ESTADO:
                relleno, texto = _COLOR_ESTADO[c.value]
                c.fill = PatternFill("solid", fgColor=relleno)
                c.font = Font(color=texto, bold=True)
                c.alignment = Alignment(horizontal="center", vertical="top")

    for i, enc in enumerate(encabezados, 1):
        letra = get_column_letter(i)
        largos = [len(str(c.value)) for c in ws[letra][1:] if c.value is not None]
        ancho = max([len(str(enc))] + largos) + 3
        ws.column_dimensions[letra].width = (
            min(max(ancho, 30), 60) if enc in _COL_LARGAS else min(max(ancho, 10), 36))

    if filtro:
        ws.freeze_panes = "A2"
        ws.auto_filter.ref = ws.dimensions

    # Al imprimir o exportar a PDF: horizontal y todas las columnas en una página de ancho
    ws.page_setup.orientation = "landscape"
    ws.page_setup.fitToWidth = 1
    ws.page_setup.fitToHeight = 0
    ws.sheet_properties.pageSetUpPr.fitToPage = True


def _escribir_excel(destino, hojas):
    with pd.ExcelWriter(destino, engine="openpyxl") as escritor:
        for nombre, df in hojas.items():
            df.to_excel(escritor, sheet_name=nombre, index=False)
            _formatear_hoja(escritor.sheets[nombre], filtro=(nombre != "Resumen"))


def excel_a_bytes(hojas):
    """{nombre_hoja: DataFrame} -> bytes de un .xlsx con el mismo formato del reporte."""
    buffer = io.BytesIO()
    _escribir_excel(buffer, hojas)
    return buffer.getvalue()


# ----------------------------------------------------------------------
# Excel de control
# ----------------------------------------------------------------------
def _construir_resumen(v, seguimiento, por_revisar, ultima_sync):
    n = seguimiento["Estado final"].value_counts()

    def cuenta(*estados):
        return int(sum(n.get(e, 0) for e in estados))

    return pd.DataFrame(
        [
            ("Generado el", datetime.now().strftime("%Y-%m-%d %H:%M:%S")),
            ("Última sincronización con ACS", ultima_sync or "Nunca"),
            ("Estado del proceso", v["estado"]),
            ("Destinatarios en la lista", v["total_lista"]),
            ("Entregados", cuenta("Entregado")),
            ("Enviados, sin confirmar la entrega", cuenta("Enviado (sin confirmar)")),
            ("Rebotados, suprimidos o no entregados", cuenta("Rebotado", "Suprimido", "No entregado")),
            ("Spam o cuarentena", cuenta("Spam", "Cuarentena")),
            ("Pendientes de envío", cuenta("Lista para enviar", "Enviando")),
            ("Con problema de envío (sin correo, fallido o incierto)",
             cuenta("Sin correo", "Falló el envío", "Envío incierto")),
            ("Sin carta asignada o por revisar", cuenta("Sin carta", "Carta por revisar")),
            ("Páginas por revisar manualmente", len(por_revisar)),
        ],
        columns=["Indicador", "Valor"],
    )


def generar_reporte_control(
    ruta_db=RUTA_DB,
    carpeta_reportes=CARPETA_REPORTES,
    nombre="reporte_control.xlsx",
    log=print,
):
    """
    Genera el Excel de control con tres hojas: Resumen, Seguimiento (una fila por
    persona, con su estado final) y Por revisar (páginas no asignadas). Es una vista de la
    BD: se puede regenerar siempre. Devuelve la ruta, o None si el archivo está abierto.
    """
    os.makedirs(carpeta_reportes, exist_ok=True)
    v = verificar_completitud(ruta_db)
    seguimiento = consultar_seguimiento(ruta_db)
    por_revisar = consultar_por_revisar(ruta_db)
    ultima_sync = (leer_meta("ultima_sync", ruta_db) or "").replace("T", " ")

    para_anotar = por_revisar.copy()  # columnas para anotar a mano
    para_anotar["Resuelto (Sí/No)"] = ""
    para_anotar["Observación"] = ""

    ruta = os.path.join(carpeta_reportes, nombre)
    try:
        _escribir_excel(ruta, {
            "Resumen": _construir_resumen(v, seguimiento, por_revisar, ultima_sync),
            "Seguimiento": seguimiento,
            "Por revisar": para_anotar,
        })
    except PermissionError:
        log(f"[ERROR] No se pudo guardar '{ruta}'. Si está abierto en Excel, ciérralo y reintenta.")
        return None

    log(f"[REPORTE] Excel de control -> {ruta}")
    mostrar_verificacion(v, log)
    return ruta