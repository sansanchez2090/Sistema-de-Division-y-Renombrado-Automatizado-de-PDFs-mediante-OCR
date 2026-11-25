"""
Coordinador: un hilo procesa/divide los PDFs y otro envía en lotes de N cartas
mientras el primero sigue trabajando. La BD (tabla `envios`) hace de cola.
"""

import threading
from collections import deque
from datetime import datetime, timedelta

from procesador.config import CARPETA_SALIDA, RUTA_DB
from procesador.db import conectar
from procesador.lotes import procesar_carpeta, procesar_lote

from . import repositorio as repo
from .config import ConfigEnvio
from .enviador import Enviador
from .plantilla import Plantilla


class PipelineEnvio:
    def __init__(self, cfg: ConfigEnvio, cliente=None, ruta_db=RUTA_DB,
                 carpeta_salida=CARPETA_SALIDA):
        self._cfg, self._ruta_db, self._carpeta_salida = cfg, ruta_db, carpeta_salida
        self._cliente = cliente
        self._enviador = None
        self._logs = deque(maxlen=500)  # thread-safe para append/lectura simple
        self._fases = {"proceso": "INACTIVO", "envio": "INACTIVO"}
        self._progreso = (0, 0)
        self._resumen = None
        self._hilos = []
        self._parar_proceso = threading.Event()
        self._parar_envio = threading.Event()
        self._proceso_terminado = threading.Event()

    # -- estado para la UI (la UI SOLO lee; nunca la llaman los hilos) ---------
    def log(self, mensaje):
        self._logs.append(mensaje)

    def limpiar(self):
        """
        Deja la pantalla de actividad en blanco (registro, progreso y resumen) para una
        campaña nueva. No hace nada si hay un proceso o envío en marcha.
        """
        if self.activo:
            return False
        self._logs.clear()
        self._progreso = (0, 0)
        self._resumen = None
        self._fases = {"proceso": "INACTIVO", "envio": "INACTIVO"}
        return True

    def _set_progreso(self, actual, total):
        self._progreso = (actual, total)

    @property
    def activo(self):
        return any(h.is_alive() for h in self._hilos)

    def estado(self):
        con = conectar(self._ruta_db)
        try:
            envios = repo.contar_por_estado(con)
            ok_total = repo.contar_ok(con)
            por_enviar = repo.contar_por_enviar(con)
        finally:
            con.close()
        return {
            "activo": self.activo,
            "fases": dict(self._fases),
            "progreso": self._progreso,
            "resumen": self._resumen,
            "ok_total": ok_total,
            "por_enviar": por_enviar,
            "envios": envios,
            "logs": list(self._logs)[-100:],
        }

    def cupo_hora(self):
        """
        Cuota horaria (ventana móvil de 60 min, contando correos ENVIADO).
        Devuelve {limite, usados, disponibles, libre_a}; limite 0 = sin control.
        `libre_a` es cuándo se libera un cupo, si hoy no queda ninguno.
        """
        limite = self._cfg.max_por_hora
        if limite <= 0:
            return {"limite": 0, "usados": 0, "disponibles": None, "libre_a": None}
        desde = (datetime.now() - timedelta(hours=1)).isoformat(timespec="seconds")
        con = conectar(self._ruta_db)
        try:
            usados, mas_antiguo = repo.enviados_desde(con, desde)
        finally:
            con.close()
        disponibles = max(0, limite - usados)
        libre_a = None
        if disponibles == 0 and mas_antiguo:
            libre_a = datetime.fromisoformat(mas_antiguo) + timedelta(hours=1)
        return {"limite": limite, "usados": usados, "disponibles": disponibles,
                "libre_a": libre_a}

    # -- control ----------------------------------------------------------------
    def iniciar(self, plantilla: Plantilla = None, carpeta_pdfs=None, tarea_proceso=None,
                *, pdf_path=None, enviar=True, cliente=None, tope=None):
        """
        pdf_path / carpeta_pdfs: qué procesar (si ambos son None, solo se envía lo ya listo).
        enviar=True: envía en lotes mientras procesa; False: solo procesa.
        cliente: cliente de correo para ESTA ejecución (ACS real o simulado).
        tope: máximo de correos a enviar en esta ejecución (None = sin tope). Lo que no
              alcance queda PENDIENTE y sale en la siguiente ejecución.
        tarea_proceso: callable(detener_event) para sustituir el procesamiento (tests).
        """
        if self.activo:
            raise RuntimeError("Ya hay un proceso en marcha.")
        if enviar:
            if plantilla is None:
                raise ValueError("Falta la plantilla del correo.")
            cliente = cliente or self._cliente
            if cliente is None:
                raise ValueError("Falta el cliente de correo.")
            self._cfg.cargar_inline(self._cfg.pie_html())  # falla ya si falta el pie o el logo
            self._cfg.pie_texto()
            self._enviador = Enviador(cliente, self._cfg, self._carpeta_salida, self.log)

            cupo = self.cupo_hora()  # respeta la cuota por hora aunque se pulse varias veces
            if cupo["limite"] > 0:
                if cupo["disponibles"] <= 0:
                    raise ValueError(
                        f"Cupo por hora agotado ({cupo['usados']} de {cupo['limite']} en la "
                        f"última hora). Podrás enviar de nuevo a las {cupo['libre_a']:%H:%M}."
                    )
                tope = cupo["disponibles"] if tope is None else min(tope, cupo["disponibles"])
                self.log(f"[ENVÍO] Cupo por hora: {cupo['usados']}/{cupo['limite']} usados; "
                         f"se enviarán hasta {tope}.")

        if tarea_proceso is None and pdf_path:
            tarea_proceso = lambda detener: procesar_lote(  # noqa: E731
                pdf_path, self._ruta_db, self._carpeta_salida,
                log=self.log, progreso=self._set_progreso, detener=detener,
            )
        elif tarea_proceso is None and carpeta_pdfs:
            tarea_proceso = lambda detener: procesar_carpeta(  # noqa: E731
                carpeta_pdfs, self._ruta_db, self._carpeta_salida,
                log=self.log, progreso=self._set_progreso, detener=detener,
            )
        if tarea_proceso is None and not enviar:
            raise ValueError("No hay nada que hacer: sin PDF y sin envío.")

        self._parar_proceso.clear()
        self._parar_envio.clear()
        self._proceso_terminado.clear()
        self._progreso, self._resumen = (0, 0), None

        con = conectar(self._ruta_db)
        try:
            n = repo.recuperar_colgados(con)  # seguro: no hay hilos activos
        finally:
            con.close()
        if n:
            self.log(f"[AVISO] {n} envío(s) quedaron INCIERTOS por una interrupción previa.")

        self._hilos = [
            threading.Thread(target=self._run_proceso, args=(tarea_proceso,),
                             name="proceso", daemon=True)
        ]
        if enviar:
            self._hilos.append(
                threading.Thread(target=self._run_envio, args=(plantilla, tope),
                                 name="envio", daemon=True)
            )
        else:
            self._fases["envio"] = "OMITIDO"
        for h in self._hilos:
            h.start()

    def cancelar(self):
        """Detiene ambos hilos. Lo ya enviado queda registrado; lo demás sigue PENDIENTE."""
        self._parar_proceso.set()
        self._parar_envio.set()

    # -- hilos --------------------------------------------------------------------
    def _run_proceso(self, tarea):
        self._fases["proceso"] = "CORRIENDO" if tarea else "OMITIDO"
        try:
            if tarea:
                self._resumen = tarea(self._parar_proceso)
            self._fases["proceso"] = (
                "CANCELADO" if self._parar_proceso.is_set() else
                ("TERMINADO" if tarea else "OMITIDO")
            )
        except Exception as e:
            self._fases["proceso"] = "ERROR"
            self.log(f"[ERROR] El procesamiento falló: {e!r}")
        finally:
            self._proceso_terminado.set()  # pase lo que pase, el envío vacía lo que haya

    def _run_envio(self, plantilla, tope=None):
        cfg = self._cfg
        restantes = tope  # None = sin tope
        self._fases["envio"] = "CORRIENDO"
        try:
            while not self._parar_envio.is_set():
                if restantes is not None and restantes <= 0:
                    self.log(f"[ENVÍO] Tope de {tope} envío(s) alcanzado. Lo que falte queda "
                             "PENDIENTE para la próxima ejecución.")
                    break
                # Se lee el flag ANTES de consultar la BD: si el proceso termina justo
                # después, la siguiente vuelta aún recoge lo último que escribió.
                terminado = self._proceso_terminado.is_set()

                con = conectar(self._ruta_db)
                try:
                    repo.encolar_listos(con)
                    pendientes = repo.contar_pendientes(con)
                    tam = cfg.tam_lote if restantes is None else min(cfg.tam_lote, restantes)
                    listo = pendientes >= tam or (terminado and pendientes > 0)
                    filas = repo.tomar_lote(con, tam) if listo else []
                finally:
                    con.close()

                if filas:
                    self.log(f"[ENVÍO] Enviando lote de {len(filas)} carta(s)...")
                    r = self._enviador.enviar_lote(
                        filas, plantilla, self._ruta_db, self._parar_envio
                    )
                    self.log(f"[ENVÍO] Lote terminado: {r}")
                    if restantes is not None:  # los SIN_CORREO no gastan cuota de envío
                        restantes -= r["ENVIADO"] + r["FALLIDO"] + r["INCIERTO"]
                    continue
                if terminado and pendientes == 0:
                    break
                self._parar_envio.wait(cfg.intervalo_espera)
            self._fases["envio"] = (
                "CANCELADO" if self._parar_envio.is_set() else "TERMINADO"
            )
        except Exception as e:
            self._fases["envio"] = "ERROR"
            self.log(f"[ERROR] El envío falló: {e!r}")