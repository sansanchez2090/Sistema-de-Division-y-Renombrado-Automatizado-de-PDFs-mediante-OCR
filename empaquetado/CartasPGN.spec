# -*- mode: python ; coding: utf-8 -*-
# Receta de PyInstaller para CartasPGN.exe (modo carpeta / onedir).
# Úsala con empaquetado\construir.ps1: define CARTAS_ICONO y, DESPUÉS de compilar,
# copia Tesseract y Poppler a _internal\vendor. No se pasan por PyInstaller porque
# este analizaría sus DLL y las duplicaría en la raíz de _internal (~170 MB de más).

import os

from PyInstaller.utils.hooks import collect_all, collect_submodules, copy_metadata

raiz = os.path.dirname(SPECPATH)  # noqa: F821  (SPECPATH lo define PyInstaller)
icono = os.environ.get("CARTAS_ICONO")

datas = [
    (os.path.join(raiz, "app.py"), "."),  # Streamlit lo ejecuta como archivo
    (os.path.join(raiz, "logo_procuraduria.jpg"), "."),
]
binaries = []
# app.py no se analiza (es un dato): sus importaciones se declaran aquí.
hiddenimports = collect_submodules("src") + ["dotenv"]

d, b, h = collect_all("streamlit")  # frontend estático, plantillas y submódulos
datas += d
binaries += b
hiddenimports += h
datas += copy_metadata("streamlit")  # Streamlit consulta su versión con importlib.metadata

a = Analysis(  # noqa: F821
    [os.path.join(raiz, "lanzador.py")],
    pathex=[raiz],
    binaries=binaries,
    datas=datas,
    hiddenimports=hiddenimports,
    excludes=["tkinter", "matplotlib", "IPython", "pytest", "notebook"],
    noarchive=False,
)
pyz = PYZ(a.pure)  # noqa: F821

exe = EXE(  # noqa: F821
    pyz,
    a.scripts,
    [],
    exclude_binaries=True,
    name="CartasPGN",
    console=True,  # la consola muestra la dirección de la app; cerrarla detiene la app
    icon=icono if icono and os.path.isfile(icono) else None,
    upx=False,  # UPX aumenta los falsos positivos de antivirus
)
coll = COLLECT(  # noqa: F821
    exe,
    a.binaries,
    a.datas,
    name="CartasPGN",
    upx=False,
)
