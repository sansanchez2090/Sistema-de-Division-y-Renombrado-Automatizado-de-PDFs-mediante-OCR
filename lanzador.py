"""
Punto de entrada del ejecutable (CartasPGN.exe). También sirve en desarrollo:

    python lanzador.py                     abre la app en el navegador
    python lanzador.py --diagnostico [PDF] comprueba OCR y rutas sin abrir la interfaz

Arranca el servidor de Streamlit SOLO en 127.0.0.1 (la app no tiene inicio de sesión),
elige un puerto libre, evita que se abran dos copias a la vez y abre el navegador
cuando el servidor responde. Cerrar la ventana de consola detiene la app.
"""

import os
import socket
import sys
import threading
import time
import urllib.request
import webbrowser

from dotenv import load_dotenv

from src import entorno

# Igual que app.py: el .env (junto al .exe) se carga ANTES de importar el procesador.
load_dotenv(os.path.join(entorno.DIR_APP, ".env"), override=False)

from src.procesador import config  # noqa: E402  (después del .env, a propósito)

PUERTOS = range(8501, 8551)
_mutex = None  # se guarda para que el bloqueo dure lo que dure el proceso


def _puerto_libre():
    for puerto in PUERTOS:
        with socket.socket(socket.AF_INET, socket.SOCK_STREAM) as s:
            try:
                s.bind(("127.0.0.1", puerto))
                return puerto
            except OSError:
                continue
    raise RuntimeError(f"No hay ningún puerto libre entre {PUERTOS.start} y {PUERTOS.stop - 1}.")


def _archivo_instancia():
    return os.path.join(config.DIR_DATOS, ".instancia")


def _otra_instancia_abierta():
    """True si ya hay una copia de la app corriendo para este usuario (solo Windows)."""
    global _mutex
    if os.name != "nt":
        return False
    import ctypes

    kernel32 = ctypes.WinDLL("kernel32", use_last_error=True)
    _mutex = kernel32.CreateMutexW(None, False, f"Local\\{entorno.NOMBRE_APP}_instancia")
    return ctypes.get_last_error() == 183  # ERROR_ALREADY_EXISTS


def _abrir_cuando_responda(url, limite_seg=90):
    fin = time.monotonic() + limite_seg
    while time.monotonic() < fin:
        try:
            with urllib.request.urlopen(f"{url}/_stcore/health", timeout=2) as r:
                if r.status == 200:
                    webbrowser.open(url)
                    return
        except OSError:
            time.sleep(0.5)
    print(f"[AVISO] La app tarda en responder. Ábrela manualmente: {url}")


def diagnostico(pdf=None):
    """Imprime rutas y el estado de Tesseract/Poppler. Devuelve 0 si todo está bien."""
    from src.procesador.ocr import ocr_pagina, verificar_dependencias

    print(f"Ejecutable empaquetado : {'sí' if entorno.CONGELADO else 'no'}")
    print(f"Carpeta de la app      : {entorno.DIR_APP}")
    print(f"Carpeta de datos       : {os.path.abspath(config.DIR_DATOS)}")
    print(f"Tesseract              : {config.RUTA_TESSERACT or '(el del PATH)'}")
    print(f"Poppler                : {config.RUTA_POPPLER or '(el del PATH)'}")
    print(f"TESSDATA_PREFIX        : {os.environ.get('TESSDATA_PREFIX', '(no definido)')}")
    problemas = verificar_dependencias(pdf)
    for p in problemas:
        print(f"[ERROR] {p}")
    if pdf and not problemas:
        inicio = time.monotonic()
        texto = ocr_pagina(pdf, 1)
        print(f"OCR de la página 1     : {len(texto.strip())} caracteres leídos "
              f"en {time.monotonic() - inicio:.1f} s")
    if not problemas:
        print("[OK] Tesseract (español) y Poppler operativos.")
    return 1 if problemas else 0


def main():
    args = sys.argv[1:]
    if args and args[0] == "--diagnostico":
        sys.exit(diagnostico(args[1] if len(args) > 1 else None))

    os.makedirs(config.DIR_DATOS, exist_ok=True)
    if _otra_instancia_abierta():
        try:
            with open(_archivo_instancia(), encoding="utf-8") as f:
                url = f.read().strip()
            print(f"La app ya está abierta: {url}")
            webbrowser.open(url)
        except OSError:
            print("La app ya está abierta en otra ventana.")
        time.sleep(3)
        return

    puerto = _puerto_libre()
    url = f"http://127.0.0.1:{puerto}"
    with open(_archivo_instancia(), "w", encoding="utf-8") as f:
        f.write(url)

    print("=" * 64)
    print(f"  Cartas PGN  ->  {url}")
    print(f"  Datos en: {os.path.abspath(config.DIR_DATOS)}")
    print("  NO cierres esta ventana mientras uses la app.")
    print("  Para salir, ciérrala (o pulsa Ctrl+C).")
    print("=" * 64)

    from streamlit.web import bootstrap

    opciones = {
        "global.developmentMode": False,
        "server.headless": True,  # el navegador lo abre este lanzador
        "server.address": "127.0.0.1",
        "server.port": puerto,
        "server.fileWatcherType": "none",
        "browser.gatherUsageStats": False,
        "client.toolbarMode": "minimal",
    }
    bootstrap.load_config_options(opciones)
    threading.Thread(target=_abrir_cuando_responda, args=(url,), daemon=True).start()
    bootstrap.run(entorno.ruta_recurso("app.py"), False, [], opciones)


if __name__ == "__main__":
    main()
