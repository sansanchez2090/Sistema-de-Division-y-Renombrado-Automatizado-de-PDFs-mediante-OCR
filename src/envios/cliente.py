"""Clientes de correo: ACS real y uno simulado (pruebas / modo ensayo)."""

import base64
import threading
from dataclasses import dataclass, field
from typing import Protocol

from .config import ConfigEnvio
from .errores import ErrorIncierto, ErrorPermanente, ErrorTransitorio


@dataclass
class Mensaje:
    para: list
    asunto: str
    texto: str
    html: str
    adjunto_nombre: str
    adjunto_bytes: bytes
    adjunto_tipo: str = "application/pdf"
    inline: list = field(default_factory=list)  # [(nombre, bytes, tipo, content_id)]


class ClienteCorreo(Protocol):
    def enviar(self, mensaje: Mensaje) -> str:
        """Devuelve un id de mensaje o lanza ErrorPermanente/Transitorio/Incierto."""


class ClienteACS:
    def __init__(self, cfg: ConfigEnvio):
        from azure.communication.email import EmailClient  # import tardío

        if not cfg.connection_string or not cfg.remitente:
            raise ValueError("Faltan ACS_CONNECTION_STRING y/o ACS_REMITENTE.")
        self._client = EmailClient.from_connection_string(cfg.connection_string)
        self._remitente = cfg.remitente

    def enviar(self, m: Mensaje) -> str:
        from azure.core.exceptions import HttpResponseError

        payload = {
            "senderAddress": self._remitente,
            "recipients": {"to": [{"address": a} for a in m.para]},
            "content": {"subject": m.asunto, "plainText": m.texto, "html": m.html},
            "attachments": [
                {
                    "name": m.adjunto_nombre,
                    "contentType": m.adjunto_tipo,
                    "contentInBase64": base64.b64encode(m.adjunto_bytes).decode(),
                }
            ],
        }
        for (
            nombre,
            datos,
            tipo,
            cid,
        ) in m.inline:  # imágenes referenciadas con cid: en el HTML
            payload["attachments"].append(
                {
                    "name": nombre,
                    "contentType": tipo,
                    "contentInBase64": base64.b64encode(datos).decode(),
                    "contentId": cid,
                }
            )
        try:
            poller = self._client.begin_send(payload)
        except HttpResponseError as e:
            raise self._clasificar(e) from e
        except Exception as e:  # red caída, timeout: ¿llegó o no? no lo sabemos
            raise ErrorIncierto(str(e)) from e

        try:
            resultado = poller.result()
        except HttpResponseError as e:
            raise self._clasificar(e) from e
        except Exception as e:
            raise ErrorIncierto(str(e)) from e

        if resultado.get("status") != "Succeeded":
            raise ErrorPermanente(f"ACS reportó: {resultado.get('error') or resultado}")
        return resultado["id"]

    @staticmethod
    def _clasificar(e):
        codigo = getattr(e, "status_code", None)
        if codigo == 429 or (codigo and codigo >= 500):
            retry = None
            try:
                retry = float(e.response.headers.get("Retry-After"))
            except Exception:
                pass
            return ErrorTransitorio(f"HTTP {codigo}: {e.message}", retry_after=retry)
        return ErrorPermanente(f"HTTP {codigo}: {e.message}")


class ClienteSimulado:
    """No toca la red. Útil para ensayar la interfaz y para tests."""

    def __init__(self, fallar_para=()):
        self.enviados = []
        self._fallar_para = set(fallar_para)
        self._lock = threading.Lock()

    def enviar(self, m: Mensaje) -> str:
        if any(a in self._fallar_para for a in m.para):
            raise ErrorPermanente("fallo simulado")
        with self._lock:
            self.enviados.append(m)
            return f"sim-{len(self.enviados)}"
