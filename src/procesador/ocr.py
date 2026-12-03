"""OCR (Tesseract) y rasterización de PDF (Poppler)."""

import os
import shutil
import subprocess

import pytesseract
from pdf2image import convert_from_path, pdfinfo_from_path
from pdf2image.exceptions import PDFInfoNotInstalledError

from .. import entorno
from . import config

if config.RUTA_TESSERACT:
    pytesseract.pytesseract.tesseract_cmd = config.RUTA_TESSERACT
    if config.RUTA_TESSERACT == entorno.tesseract_incluido():
        # El Tesseract incluido usa SUS idiomas, aunque el equipo tenga otra instalación.
        os.environ["TESSDATA_PREFIX"] = os.path.join(os.path.dirname(config.RUTA_TESSERACT),
                                                     "tessdata")


def ocr_pagina(pdf_path, num_pagina):
    """Rasteriza SOLO una página del PDF y le hace OCR a su parte superior."""
    kwargs = {"dpi": config.DPI_OCR, "first_page": num_pagina, "last_page": num_pagina}
    if config.RUTA_POPPLER:
        kwargs["poppler_path"] = config.RUTA_POPPLER
    imagen = convert_from_path(pdf_path, **kwargs)[0]
    ancho, alto = imagen.size
    zona_sup = imagen.crop((0, 0, ancho, int(alto * config.FRACCION_SUPERIOR)))
    return pytesseract.image_to_string(zona_sup, lang="spa")


_SIN_POPPLER = ("No se encontró Poppler. Verifica que esté instalado y que el programa"
                " conozca su ubicación.")


def _programa_responde(nombre):
    """True si `<nombre> -v` se ejecuta desde la ruta de Poppler que usa la app (o el PATH)."""
    exe = nombre + (".exe" if os.name == "nt" else "")
    ruta = os.path.join(config.RUTA_POPPLER, exe) if config.RUTA_POPPLER else shutil.which(nombre)
    if not ruta or not os.path.isfile(ruta):
        return False
    try:
        r = subprocess.run([ruta, "-v"], capture_output=True, timeout=20)
    except (OSError, subprocess.SubprocessError):
        return False
    # 0 en versiones nuevas, 99 en antiguas; otro código (p. ej. falta una DLL) = no funciona
    return r.returncode in (0, 99)


def _poppler_responde():
    """pdf2image usa pdfinfo (contar páginas) y pdftoppm (convertir a imagen)."""
    return all(_programa_responde(p) for p in ("pdfinfo", "pdftoppm"))


def verificar_dependencias(pdf_path=None):
    """
    Revisa que Tesseract (con idioma español) y Poppler funcionen.
    Devuelve una lista de problemas en lenguaje claro (vacía si todo está bien).
    Con `pdf_path`, además intenta leer ese PDF con Poppler (prueba más completa).
    """
    problemas = []
    try:
        pytesseract.get_tesseract_version()
    except Exception:
        problemas.append(
            "No se encontró Tesseract OCR. Verifica que esté instalado y que el programa"
            " conozca su ubicación."
        )
    else:
        try:
            if "spa" not in pytesseract.get_languages(config=""):
                problemas.append(
                    "Tesseract está instalado, pero le falta el idioma español (spa)."
                )
        except Exception:
            pass

    if not _poppler_responde():
        problemas.append(_SIN_POPPLER)
    elif pdf_path:
        try:
            pdfinfo_from_path(pdf_path, poppler_path=config.RUTA_POPPLER)
        except PDFInfoNotInstalledError:
            problemas.append(_SIN_POPPLER)
        except Exception:
            pass  # PDF dañado u otro problema: lo reporta el procesamiento
    return problemas
