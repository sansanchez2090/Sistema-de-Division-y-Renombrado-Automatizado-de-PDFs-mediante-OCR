"""Envío de un lote: arma mensajes, respeta cuota, reintenta y registra resultados."""

import os
import re
import threading
import time
from concurrent.futures import ThreadPoolExecutor, as_completed

from procesador.db import conectar

from . import repositorio as repo
from .cliente import Mensaje
from .config import ConfigEnvio
from .errores import Cancelado, ErrorIncierto, ErrorPermanente, ErrorTransitorio
from .plantilla import Plantilla, renderizar

_CORREO = re.compile(r"^[^@\s,;]+@[^@\s,;]+\.[^@\s,;]+$")


class LimitadorTasa:
    """Espacia las salidas para no pasar de N correos por minuto (seguro entre hilos)."""

    def __init__(self, max_por_minuto):
        self._intervalo = 60.0 / max_por_minuto if max_por_minuto > 0 else 0.0
        self._proximo = 0.0
        self._lock = threading.Lock()

    def esperar(self, detener):
        with self._lock:
            ahora = time.monotonic()
            espera = max(0.0, self._proximo - ahora)
            self._proximo = max(ahora, self._proximo) + self._intervalo
        if espera and detener.wait(espera):
            raise Cancelado()


def parsear_correos(texto):
    """'a@x.com; b@y.com' -> ['a@x.com', 'b@y.com']; lanza ErrorPermanente si falla."""
    partes = [p.strip() for p in re.split(r"[;,]", texto or "") if p.strip()]
    if not partes:
        raise ErrorPermanente("El destinatario no tiene correo.", "SIN_CORREO")
    malos = [p for p in partes if not _CORREO.match(p)]
    if malos:
        raise ErrorPermanente(f"Correo inválido: {malos[0]}", "SIN_CORREO")
    return partes


class Enviador:
    def __init__(self, cliente, cfg: ConfigEnvio, carpeta_salida, log=print):
        self._cliente, self._cfg = cliente, cfg
        self._carpeta, self._log = carpeta_salida, log
        self._limitador = LimitadorTasa(cfg.max_por_minuto)

    # -- armado -----------------------------------------------------------
    def _armar(self, fila, plantilla, pie_html, pie_texto, inline):
        para = parsear_correos(fila["correo"])
        ruta = os.path.join(self._carpeta, fila["archivo"] or "")
        if not fila["archivo"] or not os.path.isfile(ruta):
            raise ErrorPermanente(f"No se encontró el PDF '{fila['archivo']}'.")
        with open(ruta, "rb") as f:
            datos_pdf = f.read()

        asunto, texto, pagina = renderizar(plantilla, fila, pie_html, pie_texto)
        bytes_inline = sum(len(i[1]) for i in inline)
        tam_estimado = (
            (len(datos_pdf) + bytes_inline) * 4 // 3 + len(texto) + len(pagina)
        )  # base64 + cuerpo
        if tam_estimado > self._cfg.max_bytes_mensaje:
            raise ErrorPermanente(
                f"El mensaje pesa ~{tam_estimado / 1e6:.1f} MB y excede el límite."
            )
        return Mensaje(
            para, asunto, texto, pagina, fila["archivo"], datos_pdf, inline=inline
        )

    # -- envío de uno (corre en un hilo del pool) ---------------------------
    def _enviar_uno(self, fila, plantilla, pie_html, pie_texto, inline, detener):
        mensaje = self._armar(fila, plantilla, pie_html, pie_texto, inline)
        for intento in range(self._cfg.max_reintentos + 1):
            self._limitador.esperar(detener)
            if detener.is_set():
                raise Cancelado()
            try:
                return ", ".join(mensaje.para), self._cliente.enviar(mensaje)
            except ErrorTransitorio as e:
                if intento == self._cfg.max_reintentos:
                    raise
                espera = e.retry_after or min(2 ** (intento + 1), 30)
                self._log(f"[ENVÍO] {fila['nombre']}: reintento en {espera:.0f}s ({e})")
                if detener.wait(espera):
                    raise Cancelado()

    # -- lote -----------------------------------------------------------------
    def enviar_lote(self, filas, plantilla: Plantilla, ruta_db, detener):
        resumen = dict.fromkeys(
            ("ENVIADO", "FALLIDO", "SIN_CORREO", "INCIERTO", "PENDIENTE"), 0
        )
        if not filas:
            return resumen

        pie_html, pie_texto = self._cfg.pie_html(), self._cfg.pie_texto()
        inline = self._cfg.cargar_inline(pie_html)  # el logo se lee UNA vez por lote
        con = conectar(
            ruta_db
        )  # ÚNICO escritor del lote: los hilos del pool no tocan la BD
        try:
            with ThreadPoolExecutor(max_workers=self._cfg.concurrencia) as pool:
                futuros = {
                    pool.submit(
                        self._enviar_uno,
                        f,
                        plantilla,
                        pie_html,
                        pie_texto,
                        inline,
                        detener,
                    ): f
                    for f in filas
                }
                for fut in as_completed(futuros):
                    fila = futuros[fut]
                    estado, mid, error, correo = self._resolver(fut)
                    repo.registrar_resultado(
                        con,
                        fila["envio_id"],
                        estado,
                        mid,
                        error,
                        correo,
                        fila["archivo"],
                    )
                    resumen[estado] += 1
                    self._log(
                        f"[ENVÍO] {estado}: {fila['nombre']}"
                        + (f" ({error})" if error else "")
                    )
        finally:
            con.close()
        return resumen

    @staticmethod
    def _resolver(fut):
        """Traduce el resultado/excepción de un envío a (estado, message_id, error, correo)."""
        try:
            correo, mid = fut.result()
            return "ENVIADO", mid, None, correo
        except Cancelado:
            return "PENDIENTE", None, None, None
        except ErrorPermanente as e:
            return e.estado_final, None, str(e), None
        except ErrorIncierto as e:
            return "INCIERTO", None, str(e), None
        except ErrorTransitorio as e:
            return "FALLIDO", None, f"Reintentos agotados: {e}", None
        except Exception as e:  # bug inesperado: no lo escondemos
            return "FALLIDO", None, f"Error inesperado: {e!r}", None
