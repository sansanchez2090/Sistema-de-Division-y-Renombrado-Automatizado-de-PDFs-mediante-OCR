"""
Paquete procesador: división de PDFs de cartas por destinatario.

Se reexporta la API pública para que `from procesador import X` siga
funcionando igual que con el antiguo procesador.py.
"""

from .config import CARPETA_REPORTES, CARPETA_SALIDA, RUTA_DB
from .db import conectar, resumen_estado
from .destinatarios import aplicar_recarga, cargar_excel, planificar_recarga
from .excel import leer_destinatarios_hoja, listar_hojas
from .lotes import procesar_carpeta, procesar_lote
from .ocr import verificar_dependencias
from .reinicio import reiniciar_campana
from .reporte import generar_reporte_control
from .verificacion import (
    mostrar_verificacion,
    paginas_por_estado,
    verificar_completitud,
)

__all__ = [
    "CARPETA_REPORTES",
    "CARPETA_SALIDA",
    "RUTA_DB",
    "aplicar_recarga",
    "cargar_excel",
    "conectar",
    "generar_reporte_control",
    "leer_destinatarios_hoja",
    "listar_hojas",
    "mostrar_verificacion",
    "paginas_por_estado",
    "planificar_recarga",
    "procesar_carpeta",
    "procesar_lote",
    "reiniciar_campana",
    "resumen_estado",
    "verificar_completitud",
    "verificar_dependencias",
]
