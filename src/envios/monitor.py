"""Consulta a Azure Monitor (Log Analytics) del estado de ENTREGA de los correos de ACS."""

import os
from datetime import datetime, timezone
from typing import Protocol

# Registros "Email Status Update" de ACS: un estado terminal por mensaje y destinatario.
# CorrelationId es el MessageId que devolvió el envío (el que guardamos en envios.message_id).
# column_ifexists evita que la consulta falle si Azure agrega o quita columnas opcionales.
CONSULTA_ENTREGAS = """
ACSEmailStatusUpdateOperational
| where isnotempty(RecipientId)
| extend Razon = tostring(column_ifexists("FailureReason", "")),
         Mensaje = tostring(column_ifexists("FailureMessage", "")),
         Smtp = trim(" ", strcat(tostring(column_ifexists("SmtpStatusCode", "")), " ",
                                 tostring(column_ifexists("EnhancedSmtpStatusCode", "")))),
         Permanente = tostring(column_ifexists("IsHardBounce", ""))
| project Fecha = TimeGenerated, MessageId = tostring(CorrelationId),
          Destinatario = tostring(RecipientId), Estado = tostring(DeliveryStatus),
          Razon, Mensaje, Smtp, Permanente
| order by Fecha asc
"""


class ErrorMonitor(Exception):
    pass


class ClienteMonitor(Protocol):
    def consultar_entregas(self, desde: datetime) -> list:
        """
        Devuelve una lista de dicts con las claves: message_id, destinatario, estado
        (el de ACS: Delivered, Bounced...), detalle, smtp, rebote_permanente (bool o None)
        y fecha (ISO, hora local). Solo eventos desde `desde`.
        """


def monitor_configurado():
    return bool(os.environ.get("LOG_ANALYTICS_WORKSPACE_ID", "").strip())


def _a_utc(fecha):
    if fecha.tzinfo is None:  # las fechas guardadas en la base son hora local sin zona
        fecha = fecha.astimezone()
    return fecha.astimezone(timezone.utc)


def _a_local_iso(fecha):
    if isinstance(fecha, str):
        fecha = datetime.fromisoformat(fecha.replace("Z", "+00:00"))
    if fecha.tzinfo is not None:
        fecha = fecha.astimezone().replace(tzinfo=None)
    return fecha.isoformat(timespec="seconds")


def _fila_a_dict(r):
    razon, mensaje = (r["Razon"] or "").strip(), (r["Mensaje"] or "").strip()
    detalle = f"{razon}: {mensaje}" if razon and mensaje else (razon or mensaje)
    permanente = str(r["Permanente"] or "").strip().lower()
    return {
        "message_id": r["MessageId"],
        "destinatario": r["Destinatario"],
        "estado": r["Estado"],
        "detalle": detalle[:300],
        "smtp": (r["Smtp"] or "").strip(),
        "rebote_permanente": True if permanente == "true" else False if permanente == "false" else None,
        "fecha": _a_local_iso(r["Fecha"]),
    }


class ClienteAzureMonitor:
    """
    Consulta el workspace de Log Analytics. Se autentica con Microsoft Entra ID mediante
    DefaultAzureCredential: en la VM usa su identidad administrada (que necesita el rol
    "Log Analytics Reader" sobre el workspace); en un equipo de desarrollo usa `az login`.
    """

    def __init__(self, workspace_id=None, credencial=None):
        from azure.identity import DefaultAzureCredential
        from azure.monitor.query import LogsQueryClient

        self._workspace = (workspace_id or os.environ.get("LOG_ANALYTICS_WORKSPACE_ID", "")).strip()
        if not self._workspace:
            raise ValueError("Falta LOG_ANALYTICS_WORKSPACE_ID.")
        self._client = LogsQueryClient(credencial or DefaultAzureCredential())

    def consultar_entregas(self, desde):
        from azure.monitor.query import LogsQueryStatus

        respuesta = self._client.query_workspace(
            self._workspace, CONSULTA_ENTREGAS,
            timespan=(_a_utc(desde), datetime.now(timezone.utc)),
        )
        if respuesta.status != LogsQueryStatus.SUCCESS:
            raise ErrorMonitor("Azure Monitor devolvió una respuesta incompleta; "
                               "vuelve a intentarlo en un momento.")
        return [_fila_a_dict(fila) for tabla in respuesta.tables for fila in tabla.rows]


class ClienteMonitorSimulado:
    """Sin red: devuelve las filas indicadas (pruebas) o lanza el error indicado."""

    def __init__(self, filas=(), error=None):
        self.filas, self.error, self.llamadas = list(filas), error, []

    def consultar_entregas(self, desde):
        self.llamadas.append(desde)
        if self.error:
            raise self.error
        return [f for f in self.filas if f["fecha"] >= desde.isoformat(timespec="seconds")]