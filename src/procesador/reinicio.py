"""Reinicio de la campaña (fin de campaña)."""

import os
import shutil
from datetime import datetime

from .config import CARPETA_REPORTES, CARPETA_SALIDA, RUTA_DB
from .db import respaldar_db, vaciar_tablas
from .reporte import generar_reporte_control
from .verificacion import verificar_completitud


def _vaciar_carpeta(carpeta, log):
    """Borra todo el contenido de la carpeta (no la carpeta). Un archivo en uso no frena el resto."""
    if not os.path.isdir(carpeta):
        return
    fallos = 0
    for entrada in os.scandir(carpeta):
        try:
            if entrada.is_dir(follow_symlinks=False):
                shutil.rmtree(entrada.path)
            else:
                os.remove(entrada.path)
        except OSError as e:
            fallos += 1
            log(f"[AVISO] No se pudo borrar '{entrada.path}': {e}")
    log(f"[OK] Carpeta '{carpeta}' vaciada." if not fallos
        else f"[AVISO] Carpeta '{carpeta}' vaciada con {fallos} archivo(s) que no se pudieron borrar.")


def reiniciar_campana(
    ruta_db=RUTA_DB,
    carpeta_salida=CARPETA_SALIDA,
    carpeta_reportes=CARPETA_REPORTES,
    borrar_pdfs=True,
    respaldar=True,
    carpetas_entrada=None,
    info=None,
    log=print,
):
    """
    Cierra la campaña: genera un reporte de control FINAL, (opcionalmente) hace un
    respaldo de la BD, y vacía TODO (incluida la lista de destinatarios).
    El reporte final se genera siempre. Si no se puede generar, NO borra nada.
    respaldar=False omite la copia de la base de datos (que contiene datos personales).
    Con borrar_pdfs=True también vacía los PDFs divididos y las carpetas de archivos subidos
    (`entrada_pdfs`, `entrada_excel`, junto a la base de datos). Los reportes NO se borran.
    `info` (dict opcional) recibe la ruta del reporte final en info["reporte"].
    """
    if info is None:
        info = {}
    if carpetas_entrada is None:
        base = os.path.dirname(os.path.abspath(ruta_db))
        carpetas_entrada = (os.path.join(base, "entrada_pdfs"), os.path.join(base, "entrada_excel"))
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
        info["reporte"] = reporte

    if respaldar:
        respaldo = f"{os.path.splitext(ruta_db)[0]}_respaldo_{sello}.db"
        respaldar_db(ruta_db, respaldo)
        log(f"[RESPALDO] {respaldo}")
    else:
        log("[AVISO] No se guardó copia de la base de datos (opción desactivada).")

    vaciar_tablas(ruta_db)

    if borrar_pdfs:
        for carpeta in (carpeta_salida, *carpetas_entrada):
            _vaciar_carpeta(carpeta, log)

    log("[OK] Campaña reiniciada. La base de datos quedó vacía.")
    return True