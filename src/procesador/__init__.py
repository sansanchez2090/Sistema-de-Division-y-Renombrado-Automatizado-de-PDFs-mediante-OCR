"""
Paquete procesador: división de PDFs de cartas por destinatario.

Se reexporta la API pública para que `from procesador import X` funcione directamente.
"""

from .config import CARPETA_REPORTES, CARPETA_SALIDA, RUTA_DB
from .db import conectar, resumen_estado
from .descargas import listar_lotes, nombre_zip, zip_de_lote
from .destinatarios import aplicar_recarga, cargar_excel, planificar_recarga
from .excel import leer_destinatarios_hoja, listar_hojas
from .lotes import procesar_carpeta, procesar_lote
from .ocr import verificar_dependencias
from .reinicio import reiniciar_campana
from .rematch import reintentar_sin_match
from .reporte import (consultar_por_revisar, consultar_seguimiento, excel_a_bytes,
                      generar_reporte_control)
from .tarea import TareaProceso
from .verificacion import mostrar_verificacion, paginas_por_estado, verificar_completitud

__all__ = [
    "CARPETA_REPORTES", "CARPETA_SALIDA", "RUTA_DB",
    "conectar", "resumen_estado",
    "listar_lotes", "nombre_zip", "zip_de_lote",
    "aplicar_recarga", "cargar_excel", "planificar_recarga",
    "leer_destinatarios_hoja", "listar_hojas",
    "procesar_carpeta", "procesar_lote",
    "verificar_dependencias", "reiniciar_campana", "reintentar_sin_match",
    "consultar_por_revisar", "consultar_seguimiento", "excel_a_bytes",
    "generar_reporte_control", "TareaProceso",
    "mostrar_verificacion", "paginas_por_estado", "verificar_completitud",
]
