"""Constantes y configuración del procesador."""

import os

from .. import entorno

# --- Rutas ---
# Todo lo que la app GENERA (BD, PDFs divididos, reportes, PDFs subidos) vive bajo
# DIR_DATOS. Por defecto es la carpeta actual; en Docker es el volumen /data; en el
# ejecutable, %LOCALAPPDATA%\CartasPGN\datos.
DIR_DATOS = os.environ.get("DIR_DATOS") or entorno.dir_datos_defecto()
RUTA_DB = os.path.join(DIR_DATOS, "proyecto.db")
CARPETA_SALIDA = os.path.join(DIR_DATOS, "pdfs_divididos")
CARPETA_REPORTES = os.path.join(DIR_DATOS, "reportes")
CARPETA_ENTRADA = os.path.join(DIR_DATOS, "entrada_pdfs")  # PDFs subidos desde la UI
CARPETA_ENTRADA_EXCEL = os.path.join(DIR_DATOS, "entrada_excel")  # Excels subidos desde la UI

# Modo de journal de SQLite. WAL es lo mejor en disco local, pero NO funciona sobre
# sistemas de archivos de red (Azure Files / SMB): allí usa DELETE.
MODO_JOURNAL = os.environ.get("SQLITE_JOURNAL_MODE", "WAL").upper()

# Si Tesseract o Poppler no están en el PATH (Windows), define las variables de
# entorno RUTA_TESSERACT / RUTA_POPPLER o asigna aquí la ruta directamente.
# Ej.: r"C:\Program Files\Tesseract-OCR\tesseract.exe" | r"C:\poppler\Library\bin"
# En el ejecutable se usan, si no se indica otra cosa, los que vienen incluidos.
RUTA_TESSERACT = os.environ.get("RUTA_TESSERACT") or entorno.tesseract_incluido()
RUTA_POPPLER = os.environ.get("RUTA_POPPLER") or entorno.poppler_incluido()

# --- Excel ---
COLUMNAS = ("id", "nombre", "cargo", "entidad", "correo")
# Encabezados aceptados por campo, YA normalizados (el encabezado del Excel pasa por
# normalizar_texto, así que "Correo Electrónico" llega como "correo electronico").
# El orden manda: si una hoja trae varios, se usa el primero de la lista.
ALIAS_COLUMNAS = {
    "id": ("id",),
    "nombre": ("nombre completo", "nombre"),
    "cargo": ("cargo",),
    "entidad": ("entidad",),
    "correo": ("correo electronico", "correo"),
}
CAMPOS_EDITABLES = ("nombre", "cargo", "entidad", "correo")
MAX_FILAS_ENCABEZADO = 30  # Filas donde se busca el encabezado "Nombre"

# --- OCR y cruce de nombres ---
DPI_OCR = 300
FRACCION_SUPERIOR = 0.45  # OCR solo al 45% superior de la página
UMBRAL_ZONA = 90  # Puntaje mínimo buscando en la zona del destinatario
UMBRAL_PAGINA = 96  # Puntaje mínimo buscando en todo el texto (más estricto)
DIF_AMBIGUO = 3  # Si los 2 mejores difieren menos de esto -> REVISAR
MIN_CARACTERES_OCR = 20  # Menos que esto: la página se considera vacía
FACTOR_LONGITUD = 0.8  # La zona debe medir al menos 80% del nombre para compararlo

# Palabras que anteceden al nombre del destinatario (normalizadas, sin tildes).
# Si aparece otro tratamiento ("Ingeniero", "General"...), agrégalo aquí.
TRATAMIENTOS = (
    r"(?:senor(?:es|a|as)?|doctor(?:a|es|as)?|dr|dra|honorable|magistrado|magistrada)"
)

# --- OCR en paralelo ---
# Cuántas cartas se leen (OCR) a la vez. Tesseract casi no aprovecha varios núcleos con una
# sola imagen, así que leer varias a la vez acelera el lote (~2x con 4 en un equipo de 8 hilos).
# El resto (cruce, duplicados, escritura y BD) sigue siendo secuencial y en orden.
# OCR_PROCESOS=1 en el .env vuelve al modo de una en una.
def _ocr_procesos_defecto():
    return max(1, min(6, (os.cpu_count() or 2) // 2))


try:
    OCR_PROCESOS = max(1, int(os.environ.get("OCR_PROCESOS") or _ocr_procesos_defecto()))
except ValueError:
    OCR_PROCESOS = _ocr_procesos_defecto()

# --- Lotes ---
MAX_ERRORES_SEGUIDOS = 5  # Tras N cartas con ERROR seguidas, el lote se detiene
MAX_PAGINAS_POR_CARTA = 10  # Longitud máxima (en páginas) que se puede indicar por carta
# Con cartas de varias páginas, tantas SIN_MATCH seguidas sugieren que el PDF está
# desalineado (a una carta le falta o le sobra una página y las siguientes quedan corridas).
AVISO_SIN_MATCH_SEGUIDOS = 3
ESTADOS_PAGINA = ("OK", "REVISAR", "DUPLICADO_REVISAR", "SIN_MATCH", "ERROR")