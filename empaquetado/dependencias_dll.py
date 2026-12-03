"""
Copia un programa nativo (tesseract.exe, pdftoppm.exe...) con SOLO las DLL que necesita.

    python dependencias_dll.py <carpeta_origen> <carpeta_destino> <exe> [<exe> ...]

Recorre las dependencias de cada .exe (y de cada DLL encontrada) con el analizador de
PyInstaller y copia únicamente las que están en la carpeta de origen. Las DLL del sistema
(kernel32, etc.) no se copian. Lo usa empaquetado\\construir.ps1.
"""

import os
import shutil
import sys

from PyInstaller.depend import bindepend


def dependencias(carpeta, exes):
    disponibles = {f.lower(): f for f in os.listdir(carpeta) if f.lower().endswith(".dll")}
    pendientes, vistos = list(exes), set()
    while pendientes:
        archivo = pendientes.pop()
        if archivo.lower() in vistos:
            continue
        vistos.add(archivo.lower())
        for dep in bindepend.get_imports(os.path.join(carpeta, archivo)):
            nombre = os.path.basename(dep[0] if isinstance(dep, tuple) else dep).lower()
            if nombre in disponibles and nombre not in vistos:
                pendientes.append(disponibles[nombre])
    return sorted(disponibles[v] for v in vistos if v in disponibles)


def main():
    origen, destino, *exes = sys.argv[1:]
    if not exes:
        sys.exit(__doc__)
    os.makedirs(destino, exist_ok=True)
    dlls = dependencias(origen, exes)
    for archivo in exes + dlls:
        shutil.copy2(os.path.join(origen, archivo), destino)
    mb = sum(os.path.getsize(os.path.join(destino, a)) for a in exes + dlls) / 2**20
    print(f"{', '.join(exes)}: {len(dlls)} DLL copiadas ({mb:.0f} MB) -> {destino}")


if __name__ == "__main__":
    main()
