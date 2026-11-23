"""Reintento de páginas SIN_MATCH contra la lista de destinatarios actual (sin repetir el OCR)."""

import os

from .archivos import ruta_disponible
from .config import CARPETA_SALIDA, RUTA_DB
from .db import conectar
from .lotes import _cargar_maestra, _clasificar
from .matching import buscar_destinatario


def reintentar_sin_match(ruta_db=RUTA_DB, carpeta_salida=CARPETA_SALIDA, log=print):
    """
    Cada página guardó el texto leído por el OCR, así que se vuelve a comparar contra la
    lista ACTUAL (útil cuando se agregó a una persona después de procesar el PDF).
    Las que ahora coinciden pasan a OK / REVISAR / DUPLICADO_REVISAR con las mismas reglas
    de siempre, y su PDF se renombra con el nombre de la persona. No se repite el OCR.
    """
    res = {"revisadas": 0, "OK": 0, "REVISAR": 0, "DUPLICADO_REVISAR": 0,
           "siguen_sin_match": 0, "con_problema": 0}
    con = conectar(ruta_db)
    try:
        filas = con.execute(
            "SELECT id, lote_id, num_pagina, archivo, texto_ocr FROM paginas"
            " WHERE estado='SIN_MATCH' ORDER BY lote_id, num_pagina"
        ).fetchall()
        res["revisadas"] = len(filas)
        maestra = _cargar_maestra(con)
        if maestra is None or not filas:
            return res
        nombres, normalizados, estados = maestra

        for f in filas:
            candidatos = [(i, normalizados[i], estados[i]) for i in normalizados]
            dest_id, estado_dest, puntaje, ambiguo = buscar_destinatario(
                f["texto_ocr"] or "", candidatos)
            if dest_id is None:
                res["siguen_sin_match"] += 1
                continue

            estado_pag, base = _clasificar(dest_id, estado_dest, ambiguo, nombres,
                                           f["lote_id"], f["num_pagina"])
            origen = os.path.join(carpeta_salida, f["archivo"] or "")
            if not f["archivo"] or not os.path.isfile(origen):
                res["con_problema"] += 1
                log(f"[AVISO] Lote {f['lote_id']} página {f['num_pagina']}: no se encontró el "
                    f"PDF '{f['archivo']}'. Se omite.")
                continue
            try:
                destino = ruta_disponible(carpeta_salida, base)
                os.rename(origen, destino)
            except OSError as e:
                res["con_problema"] += 1
                log(f"[AVISO] No se pudo renombrar '{f['archivo']}': {e}")
                continue

            archivo = os.path.basename(destino)
            con.execute(
                "UPDATE paginas SET destinatario_id=?, puntaje=?, estado=?, archivo=? WHERE id=?",
                (dest_id, puntaje, estado_pag, archivo, f["id"]))
            if estado_pag in ("OK", "REVISAR"):
                con.execute(
                    "UPDATE destinatarios SET estado='Procesado', archivo=?, lote_id=? WHERE id=?",
                    (archivo, f["lote_id"], dest_id))
                estados[dest_id] = "Procesado"  # una 2.ª página de la misma persona = duplicado
            con.commit()
            res[estado_pag] += 1
            log(f"[REINTENTO] Lote {f['lote_id']} página {f['num_pagina']}: {estado_pag} "
                f"({puntaje:.0f}%) -> {archivo}")
    finally:
        con.close()
    return res