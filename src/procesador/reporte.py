"""Tablas de seguimiento y Excel de control (con formato legible)."""

import io
import os
from datetime import datetime

import pandas as pd
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter

from .config import CARPETA_REPORTES, RUTA_DB
from .db import conectar
from .verificacion import mostrar_verificacion, verificar_completitud

AMARILLO = "FFE605"  # color institucional (el mismo del banner de la app)

# Colores por estado: (relleno, texto)
_VERDE, _AMBAR, _ROJO = ("C6EFCE", "006100"), ("FFEB9C", "9C5700"), ("FFC7CE", "9C0006")
_COLOR_ESTADO = {
    "OK": _VERDE, "ENVIADO": _VERDE,
    "REVISAR": _AMBAR, "DUPLICADO_REVISAR": _AMBAR, "PENDIENTE": _AMBAR,
    "ENVIANDO": _AMBAR, "INCIERTO": _AMBAR, "SIN CARTA": _AMBAR,
    "SIN_MATCH": _ROJO, "ERROR": _ROJO, "FALLIDO": _ROJO, "SIN_CORREO": _ROJO,
}
_COL_ESTADO = {"Carta", "Envío", "Estado"}  # columnas que se colorean
_COL_LARGAS = {"Observación", "Texto leído (OCR)", "Indicador"}  # columnas con texto largo: ajuste de línea

_SQL_SEGUIMIENTO = """
SELECT d.id_excel AS "ID", d.nombre AS "Nombre", d.cargo AS "Cargo",
       d.entidad AS "Entidad", d.correo AS "Correo",
       COALESCE(p.estado, 'SIN CARTA') AS "Carta",
       COALESCE(e.estado, '—') AS "Envío",
       e.enviado_en AS "Enviado el", e.correo AS "Enviado a", e.error AS "Observación"
FROM destinatarios d
LEFT JOIN paginas p ON p.destinatario_id = d.id AND p.archivo = d.archivo
LEFT JOIN envios e ON e.destinatario_id = d.id
ORDER BY d.excel_origen, d.pestana, CAST(d.id_excel AS INTEGER), d.id_excel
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


def consultar_seguimiento(ruta_db=RUTA_DB):
    """Una fila por persona: sus datos, estado de la carta y estado del envío."""
    df = _consultar(_SQL_SEGUIMIENTO, ruta_db)
    df["Enviado el"] = df["Enviado el"].str.replace("T", " ", regex=False)
    return df.fillna("")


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
def _construir_resumen(v, seguimiento, por_revisar):
    envio = seguimiento["Envío"].value_counts()
    problemas = sum(envio.get(k, 0) for k in ("FALLIDO", "SIN_CORREO", "INCIERTO"))
    return pd.DataFrame(
        [
            ("Generado el", datetime.now().strftime("%Y-%m-%d %H:%M:%S")),
            ("Estado del proceso", v["estado"]),
            ("Destinatarios en la lista", v["total_lista"]),
            ("Cartas asignadas con certeza (OK)", int((seguimiento["Carta"] == "OK").sum())),
            ("Páginas por revisar manualmente", len(por_revisar)),
            ("Destinatarios sin carta asignada", int((seguimiento["Carta"] == "SIN CARTA").sum())),
            ("Correos enviados", int(envio.get("ENVIADO", 0))),
            ("Pendientes de envío", int(envio.get("PENDIENTE", 0))),
            ("Con problema de envío (fallido, sin correo o incierto)", int(problemas)),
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
    persona) y Por revisar (páginas no asignadas). Es una vista de la BD: se puede
    regenerar siempre. Devuelve la ruta, o None si el archivo está abierto en Excel.
    """
    os.makedirs(carpeta_reportes, exist_ok=True)
    v = verificar_completitud(ruta_db)
    seguimiento = consultar_seguimiento(ruta_db)
    por_revisar = consultar_por_revisar(ruta_db)

    para_anotar = por_revisar.copy()  # columnas para anotar a mano
    para_anotar["Resuelto (Sí/No)"] = ""
    para_anotar["Observación"] = ""

    ruta = os.path.join(carpeta_reportes, nombre)
    try:
        _escribir_excel(ruta, {
            "Resumen": _construir_resumen(v, seguimiento, por_revisar),
            "Seguimiento": seguimiento,
            "Por revisar": para_anotar,
        })
    except PermissionError:
        log(f"[ERROR] No se pudo guardar '{ruta}'. Si está abierto en Excel, ciérralo y reintenta.")
        return None

    log(f"[REPORTE] Excel de control -> {ruta}")
    mostrar_verificacion(v, log)
    return ruta