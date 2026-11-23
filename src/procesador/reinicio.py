"""Reinicio de la campaña (fin de campaña)."""

import os
from datetime import datetime

from .config import CARPETA_REPORTES, CARPETA_SALIDA, RUTA_DB
from .db import respaldar_db, vaciar_tablas
from .reporte import generar_reporte_control
from .verificacion import verificar_completitud


def _borrar_pdfs(carpeta, log):
    for f in os.listdir(carpeta):
        if f.lower().endswith(".pdf"):
            os.remove(os.path.join(carpeta, f))
    log(f"[OK] PDFs de '{carpeta}' eliminados.")


def reiniciar_campana(
    ruta_db=RUTA_DB,
    carpeta_salida=CARPETA_SALIDA,
    carpeta_reportes=CARPETA_REPORTES,
    borrar_pdfs=True,
    respaldar=True,
    log=print,
):
    """
    Cierra la campaña: genera un reporte de control FINAL, (opcionalmente) hace un
    respaldo de la BD, y vacía TODO (incluida la lista de destinatarios).
    El reporte final se genera siempre. Si no se puede generar, NO borra nada.
    respaldar=False omite la copia de la base de datos (que contiene datos personales).
    """
    if not os.path.exists(ruta_db):
        log("[AVISO] No hay base de datos que reiniciar.")
        return False

    sello = datetime.now().strftime("%Y%m%d_%H%M%S")

    if verificar_completitud(ruta_db)["total_lista"] > 0:
        reporte = generar_reporte_control(
            ruta_db, carpeta_reportes, f"reporte_control_FINAL_{sello}.xlsx", log
        )
        if reporte is None:
            log("[ERROR] No se pudo generar el reporte final. Reinicio cancelado.")
            return False

    if respaldar:
        respaldo = f"{os.path.splitext(ruta_db)[0]}_respaldo_{sello}.db"
        respaldar_db(ruta_db, respaldo)
        log(f"[RESPALDO] {respaldo}")
    else:
        log("[AVISO] No se guardó copia de la base de datos (opción desactivada).")

    vaciar_tablas(ruta_db)

    if borrar_pdfs and os.path.isdir(carpeta_salida):
        _borrar_pdfs(carpeta_salida, log)

    log("[OK] Campaña reiniciada. La base de datos quedó vacía.")
    return True