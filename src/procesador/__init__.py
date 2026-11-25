"""
Paquete procesador: división de PDFs de cartas por destinatario.

Se reexporta la API pública para que `from procesador import X` siga
funcionando igual que con el antiguo procesador.py.
"""

from .config import CARPETA_REPORTES, CARPETA_SALIDA, RUTA_DB
from .db import conectar, resumen_estado
from .descargas import listar_lotes, nombre_zip, zip_de_lote
from .destinatarios import (aplicar_actualizacion_correos, aplicar_recarga, cargar_excel,
                            planificar_actualizacion_correos, planificar_recarga)
from .excel import leer_destinatarios_hoja, listar_hojas
from .lotes import procesar_carpeta, procesar_lote
from .ocr import verificar_dependencias
from .reenvio import aplicar_reenvio_rebotados, planificar_reenvio_rebotados
from .reinicio import reiniciar_campana
from .rematch import reintentar_sin_match
from .reporte import (consultar_detalle_entregas, consultar_indicadores, consultar_por_revisar, consultar_seguimiento,
                      excel_a_bytes, generar_reporte_control)
from .verificacion import mostrar_verificacion, paginas_por_estado, verificar_completitud

__all__ = [
    "aplicar_reenvio_rebotados", "planificar_reenvio_rebotados",
    "listar_lotes", "nombre_zip", "zip_de_lote",
    "CARPETA_REPORTES", "CARPETA_SALIDA", "RUTA_DB",
    "aplicar_actualizacion_correos", "aplicar_recarga", "consultar_detalle_entregas", "consultar_indicadores", "consultar_por_revisar", "reintentar_sin_match",
    "consultar_seguimiento", "excel_a_bytes", "planificar_actualizacion_correos", "cargar_excel", "conectar", "generar_reporte_control",
    "leer_destinatarios_hoja", "listar_hojas", "mostrar_verificacion", "paginas_por_estado",
    "planificar_recarga", "procesar_carpeta", "procesar_lote",
    "reiniciar_campana", "resumen_estado", "verificar_completitud",
    "verificar_dependencias",
]