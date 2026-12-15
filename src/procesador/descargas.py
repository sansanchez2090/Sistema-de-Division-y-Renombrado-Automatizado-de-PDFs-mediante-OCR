"""Descarga de los PDFs divididos, lote por lote (solo las páginas OK)."""

import io
import os
import re
import zipfile

from .config import CARPETA_SALIDA, RUTA_DB
from .db import conectar


def listar_lotes(ruta_db=RUTA_DB):
    """Lotes con su cantidad de cartas (total y OK), del más reciente al más antiguo."""
    con = conectar(ruta_db)
    try:
        filas = con.execute(
            "SELECT l.id, l.fecha, l.pdf_origen, l.total_paginas, l.estado, l.paginas_por_carta, "
            "       COALESCE(SUM(p.estado = 'OK'), 0) AS ok "
            "FROM lotes l LEFT JOIN paginas p ON p.lote_id = l.id "
            "GROUP BY l.id ORDER BY l.id DESC"
        ).fetchall()
        lotes = [dict(f) for f in filas]
        for lt in lotes:  # la última carta puede quedar incompleta: se redondea hacia arriba
            n = lt["paginas_por_carta"] or 1
            lt["total_cartas"] = -(-(lt["total_paginas"] or 0) // n)
        return lotes
    finally:
        con.close()


def nombre_zip(lote):
    base = os.path.splitext(os.path.basename(lote["pdf_origen"] or "lote"))[0]
    base = re.sub(r"[^\w\-]+", "_", base).strip("_") or "lote"
    return f"lote_{lote['id']}_{base}.zip"


def zip_de_lote(lote_id, ruta_db=RUTA_DB, carpeta_salida=CARPETA_SALIDA):
    """
    ZIP en memoria con los PDFs de las páginas OK del lote.
    Devuelve (bytes, cantidad_incluida, nombres_faltantes). Los PDF ya van comprimidos,
    así que el ZIP solo los empaqueta (rápido, sin gastar CPU).
    """
    con = conectar(ruta_db)
    try:
        archivos = [f["archivo"] for f in con.execute(
            "SELECT archivo FROM paginas WHERE lote_id = ? AND estado = 'OK' "
            "AND archivo IS NOT NULL ORDER BY num_pagina", (lote_id,))]
    finally:
        con.close()

    buffer, incluidos, faltantes = io.BytesIO(), 0, []
    with zipfile.ZipFile(buffer, "w", zipfile.ZIP_STORED) as z:
        for nombre in archivos:
            ruta = os.path.join(carpeta_salida, nombre)
            if os.path.isfile(ruta):
                z.write(ruta, arcname=nombre)
                incluidos += 1
            else:
                faltantes.append(nombre)
    return buffer.getvalue(), incluidos, faltantes