"""
Dónde está cada cosa, tanto en desarrollo (`streamlit run app.py`) como en el
ejecutable empaquetado con PyInstaller.

- DIR_RECURSOS: archivos de solo lectura que viajan con la app (app.py, logo, Tesseract,
  Poppler). En el ejecutable es la carpeta `_internal` (sys._MEIPASS).
- DIR_APP: carpeta donde el usuario puede dejar su `.env`. En el ejecutable es la carpeta
  del .exe; en desarrollo, la raíz del proyecto.
- dir_datos_defecto(): dónde se guardan los datos si no se define DIR_DATOS. En el
  ejecutable, una carpeta escribible del usuario (la carpeta de instalación puede no serlo).

Este módulo NO importa nada del procesador: se usa antes de cargar el .env.
"""

import os
import sys

CONGELADO = getattr(sys, "frozen", False)
RAIZ_PROYECTO = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
DIR_RECURSOS = getattr(sys, "_MEIPASS", RAIZ_PROYECTO)
DIR_APP = os.path.dirname(sys.executable) if CONGELADO else RAIZ_PROYECTO
NOMBRE_APP = "CartasPGN"


def ruta_recurso(*partes):
    """Ruta a un archivo que viaja con la app (logo, binarios de OCR...)."""
    return os.path.join(DIR_RECURSOS, *partes)


def dir_datos_defecto():
    if not CONGELADO:
        return "."
    base = os.environ.get("LOCALAPPDATA") or os.path.expanduser("~")
    return os.path.join(base, NOMBRE_APP, "datos")


def tesseract_incluido():
    """tesseract.exe empaquetado con la app, o None si no viene incluido."""
    ruta = ruta_recurso("vendor", "tesseract", "tesseract.exe")
    return ruta if os.path.isfile(ruta) else None


def poppler_incluido():
    """Carpeta bin de Poppler empaquetada con la app, o None si no viene incluida."""
    ruta = ruta_recurso("vendor", "poppler", "bin")
    return ruta if os.path.isfile(os.path.join(ruta, "pdftoppm.exe")) else None
