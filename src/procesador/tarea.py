"""
Coordinador del procesamiento en segundo plano: un hilo divide el PDF (OCR) mientras
la interfaz solo lee el estado (progreso, registro de actividad, resumen).
"""

import threading
from collections import deque

from .config import CARPETA_SALIDA, RUTA_DB
from .lotes import procesar_carpeta, procesar_lote, validar_paginas_por_carta


class TareaProceso:
    def __init__(self, ruta_db=RUTA_DB, carpeta_salida=CARPETA_SALIDA):
        self._ruta_db, self._carpeta_salida = ruta_db, carpeta_salida
        self._logs = deque(maxlen=500)  # thread-safe para append/lectura simple
        self._fase = "INACTIVO"
        self._progreso = (0, 0)
        self._resumen = None
        self._hilo = None
        self._parar = threading.Event()

    # -- estado para la UI (la UI SOLO lee; nunca la llaman los hilos) ---------
    def log(self, mensaje):
        self._logs.append(mensaje)

    def limpiar(self):
        """Deja en blanco registro, progreso y resumen. No hace nada si hay un proceso en marcha."""
        if self.activo:
            return False
        self._logs.clear()
        self._progreso = (0, 0)
        self._resumen = None
        self._fase = "INACTIVO"
        return True

    def _set_progreso(self, actual, total):
        self._progreso = (actual, total)

    @property
    def activo(self):
        return self._hilo is not None and self._hilo.is_alive()

    def estado(self):
        return {
            "activo": self.activo,
            "fase": self._fase,
            "progreso": self._progreso,
            "resumen": self._resumen,
            "logs": list(self._logs)[-100:],
        }

    # -- control ----------------------------------------------------------------
    def iniciar(self, *, pdf_path=None, carpeta_pdfs=None, tarea=None, paginas_por_carta=1):
        """
        pdf_path / carpeta_pdfs: qué procesar.
        paginas_por_carta: longitud fija de cada carta del PDF (1 por defecto).
        tarea: callable(detener_event) para sustituir el procesamiento (pruebas).
        """
        if self.activo:
            raise RuntimeError("Ya hay un proceso en marcha.")
        validar_paginas_por_carta(paginas_por_carta)
        if tarea is None and pdf_path:
            tarea = lambda detener: procesar_lote(  # noqa: E731
                pdf_path, self._ruta_db, self._carpeta_salida,
                log=self.log, progreso=self._set_progreso, detener=detener,
                paginas_por_carta=paginas_por_carta,
            )
        elif tarea is None and carpeta_pdfs:
            tarea = lambda detener: procesar_carpeta(  # noqa: E731
                carpeta_pdfs, self._ruta_db, self._carpeta_salida,
                log=self.log, progreso=self._set_progreso, detener=detener,
                paginas_por_carta=paginas_por_carta,
            )
        if tarea is None:
            raise ValueError("No hay nada que procesar.")

        self._parar.clear()
        self._progreso, self._resumen = (0, 0), None
        self._hilo = threading.Thread(target=self._run, args=(tarea,), name="proceso",
                                      daemon=True)
        self._hilo.start()

    def cancelar(self):
        self._parar.set()

    # -- hilo -----------------------------------------------------------------------
    def _run(self, tarea):
        self._fase = "CORRIENDO"
        try:
            self._resumen = tarea(self._parar)
            self._fase = "CANCELADO" if self._parar.is_set() else "TERMINADO"
        except Exception as e:
            self._fase = "ERROR"
            self.log(f"[ERROR] El procesamiento falló: {e!r}")
