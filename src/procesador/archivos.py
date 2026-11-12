"""Utilidades de archivos."""

import hashlib
import os


def nombre_archivo_seguro(nombre):
    return "".join(
        c for c in nombre if c.isalnum() or c in (" ", "_", "-", ".")
    ).strip()


def ruta_disponible(carpeta, base, extension=".pdf"):
    """Devuelve una ruta que no exista, agregando _2, _3... si hace falta."""
    ruta = os.path.join(carpeta, f"{base}{extension}")
    contador = 2
    while os.path.exists(ruta):
        ruta = os.path.join(carpeta, f"{base}_{contador}{extension}")
        contador += 1
    return ruta


def calcular_hash(ruta, bloque=1024 * 1024):
    """Huella SHA-256 del archivo: identifica un PDF aunque cambie de nombre."""
    h = hashlib.sha256()
    with open(ruta, "rb") as f:
        for trozo in iter(lambda: f.read(bloque), b""):
            h.update(trozo)
    return h.hexdigest()
