"""Configuración del envío de correos (todo lo sensible viene del entorno)."""

import mimetypes
import os
from dataclasses import dataclass, field


def _leer_pie(ruta):
    """El pie de página de la empresa es obligatorio: si falta, mejor no enviar."""
    if not os.path.isfile(ruta):
        raise FileNotFoundError(
            f"No se encontró el pie de página corporativo '{ruta}'. "
            "No se enviarán correos sin él."
        )
    with open(ruta, encoding="utf-8") as f:
        return f.read()


@dataclass(frozen=True)
class ConfigEnvio:
    # --- Azure Communication Services (NUNCA en el código ni en git) ---
    connection_string: str = field(
        default_factory=lambda: os.environ.get("ACS_CONNECTION_STRING", "")
    )
    remitente: str = field(  # debe ser una dirección MailFrom de un dominio verificado
        default_factory=lambda: os.environ.get("ACS_REMITENTE", "")
    )
    # --- Pie de página corporativo (no editable por el usuario) ---
    ruta_pie_html: str = field(
        default_factory=lambda: os.environ.get("RUTA_PIE_HTML", "pie_pagina.html")
    )
    ruta_pie_texto: str = field(
        default_factory=lambda: os.environ.get("RUTA_PIE_TXT", "pie_pagina.txt")
    )
    # --- Logo del pie: archivo LOCAL que se adjunta "en línea" (cid) ---
    ruta_logo: str = field(
        default_factory=lambda: os.environ.get("RUTA_LOGO", "logo_procuraduria.jpg")
    )
    logo_cid: str = "logo_pgn"  # debe coincidir con src="cid:logo_pgn" en pie_pagina.html

    # --- Pipeline ---
    tam_lote: int = 50  # cartas que se acumulan antes de enviar
    concurrencia: int = 4  # correos en vuelo a la vez dentro de un lote
    max_por_minuto: int = field(  # ritmo de salida; ajústalo a TU cuota de ACS
        default_factory=lambda: int(os.environ.get("MAX_POR_MINUTO", "30"))
    )
    max_por_hora: int = field(  # cuota horaria de ACS; 0 = sin control por hora
        default_factory=lambda: int(os.environ.get("MAX_POR_HORA", "0"))
    )
    tope_envios: int = field(  # tope por defecto de correos en cada ejecución
        default_factory=lambda: int(os.environ.get("TOPE_ENVIOS", "100"))
    )
    max_reintentos: int = 3  # solo para errores transitorios (429 / 5xx)
    intervalo_espera: float = 3.0  # cada cuánto revisa si hay cartas nuevas
    max_bytes_mensaje: int = 10 * 1024 * 1024  # verifica el límite vigente en tu suscripción

    def pie_html(self):
        return _leer_pie(self.ruta_pie_html)

    def pie_texto(self):
        return _leer_pie(self.ruta_pie_texto)

    def cargar_inline(self, pie_html):
        """
        Imágenes en línea que el pie referencia con cid:. Devuelve una lista de
        (nombre, bytes, tipo_mime, content_id). Si el pie usa el logo y el archivo
        no existe, falla (mejor no enviar que enviar con una imagen rota).
        """
        if f"cid:{self.logo_cid}" not in pie_html:
            return []
        if not os.path.isfile(self.ruta_logo):
            raise FileNotFoundError(
                f"El pie usa el logo pero no se encontró '{self.ruta_logo}'."
            )
        tipo = mimetypes.guess_type(self.ruta_logo)[0] or "image/png"
        with open(self.ruta_logo, "rb") as f:
            return [(os.path.basename(self.ruta_logo), f.read(), tipo, self.logo_cid)]