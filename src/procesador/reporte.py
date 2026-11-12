"""Excel de control (único, generado desde la BD)."""

import os
from datetime import datetime

import pandas as pd
from openpyxl.styles import Font

from .config import CARPETA_REPORTES, RUTA_DB
from .db import conectar
from .verificacion import mostrar_verificacion, verificar_completitud

_CONSULTAS = {
    "destinatarios": (
        "SELECT d.id_excel AS ID, d.nombre AS Nombre, d.cargo AS Cargo, d.entidad AS Entidad,"
        " d.correo AS Correo, d.excel_origen AS Excel, d.pestana AS Pestaña, d.estado AS Estado,"
        " d.archivo AS Archivo_PDF, d.lote_id AS Lote, e.estado AS Envio,"
        " e.enviado_en AS Enviado_el, e.error AS Error_envio"
        " FROM destinatarios d LEFT JOIN envios e ON e.destinatario_id = d.id"
        " ORDER BY d.excel_origen, d.pestana, CAST(d.id_excel AS INTEGER), d.id_excel"
    ),
    "paginas": (
        "SELECT p.lote_id AS Lote, p.num_pagina AS Pagina, d.nombre AS Destinatario,"
        " d.cargo AS Cargo, d.entidad AS Entidad, p.puntaje AS Puntaje,"
        " p.estado AS Estado, p.archivo AS Archivo, p.texto_ocr AS Texto_OCR"
        " FROM paginas p LEFT JOIN destinatarios d ON d.id = p.destinatario_id"
        " ORDER BY p.lote_id, p.num_pagina"
    ),
    "por_estado": (
        "SELECT estado AS Estado, COUNT(*) AS Paginas FROM paginas GROUP BY estado"
    ),
    "por_lote": (
        "SELECT l.id AS Lote, l.fecha AS Fecha, l.pdf_origen AS PDF,"
        " l.total_paginas AS Paginas, l.estado AS Estado_lote,"
        " COALESCE(SUM(p.estado='OK'),0) AS OK,"
        " COALESCE(SUM(p.estado='REVISAR'),0) AS REVISAR,"
        " COALESCE(SUM(p.estado='DUPLICADO_REVISAR'),0) AS DUPLICADO_REVISAR,"
        " COALESCE(SUM(p.estado='SIN_MATCH'),0) AS SIN_MATCH,"
        " COALESCE(SUM(p.estado='ERROR'),0) AS ERROR,"
        " ROUND(l.duracion_seg,0) AS Duracion_seg"
        " FROM lotes l LEFT JOIN paginas p ON p.lote_id = l.id"
        " GROUP BY l.id ORDER BY l.id"
    ),
}


def _ajustar_hoja(ws, filtro=True):
    if filtro:
        ws.auto_filter.ref = ws.dimensions
        ws.freeze_panes = "A2"
    for col in ws.columns:
        largo = max((len(str(c.value)) for c in col if c.value is not None), default=8)
        ws.column_dimensions[col[0].column_letter].width = min(largo + 2, 60)


def _guardar_excel_control(
    ruta, indicadores, por_estado, por_lote, destinatarios, paginas, por_revisar
):
    with pd.ExcelWriter(ruta, engine="openpyxl") as escritor:
        # --- Pestaña Resumen: tres bloques apilados ---
        fila = 1
        for titulo, df in (
            ("INDICADORES", indicadores),
            ("PÁGINAS POR ESTADO", por_estado),
            ("DETALLE POR LOTE", por_lote),
        ):
            df.to_excel(escritor, sheet_name="Resumen", startrow=fila, index=False)
            ws = escritor.sheets["Resumen"]
            ws.cell(row=fila, column=1, value=titulo).font = Font(bold=True)
            fila += len(df) + 3
        _ajustar_hoja(escritor.sheets["Resumen"], filtro=False)

        # --- Resto de pestañas ---
        for nombre, df in (
            ("Destinatarios", destinatarios),
            ("Páginas", paginas),
            ("Por revisar", por_revisar),
        ):
            df.to_excel(escritor, sheet_name=nombre, index=False)
            _ajustar_hoja(escritor.sheets[nombre])


def _construir_indicadores(v):
    return pd.DataFrame(
        [
            ("Generado el", datetime.now().strftime("%Y-%m-%d %H:%M:%S")),
            ("Estado del proceso", v["estado"]),
            ("Destinatarios en la lista maestra", v["total_lista"]),
            ("Páginas procesadas (cualquier estado)", v["paginas_procesadas"]),
            ("Diferencia (procesadas - lista)", v["diferencia"]),
            ("Páginas por revisar manualmente", v["paginas_por_revisar"]),
            ("Destinatarios sin carta asignada", v["destinatarios_pendientes"]),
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
    Genera el Excel de control con las pestañas Resumen, Destinatarios,
    Páginas y Por revisar. Es una vista de la BD: se puede regenerar siempre.
    Devuelve la ruta, o None si el archivo está abierto en Excel.
    """
    os.makedirs(carpeta_reportes, exist_ok=True)
    v = verificar_completitud(ruta_db)

    con = conectar(ruta_db)
    try:
        df = {k: pd.read_sql_query(sql, con) for k, sql in _CONSULTAS.items()}
    finally:
        con.close()

    por_revisar = df["paginas"][df["paginas"]["Estado"] != "OK"].copy()
    por_revisar["Resuelto (Sí/No)"] = ""
    por_revisar["Observación"] = ""

    ruta = os.path.join(carpeta_reportes, nombre)
    try:
        _guardar_excel_control(
            ruta,
            _construir_indicadores(v),
            df["por_estado"],
            df["por_lote"],
            df["destinatarios"],
            df["paginas"],
            por_revisar,
        )
    except PermissionError:
        log(
            f"[ERROR] No se pudo guardar '{ruta}'. Si está abierto en Excel, ciérralo y reintenta."
        )
        return None

    log(f"[REPORTE] Excel de control -> {ruta}")
    mostrar_verificacion(v, log)
    return ruta
