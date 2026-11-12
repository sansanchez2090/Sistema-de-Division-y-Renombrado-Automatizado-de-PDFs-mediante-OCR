"""Errores de envío, clasificados por lo que implican para el reintento."""


class ErrorEnvio(Exception):
    pass


class ErrorPermanente(ErrorEnvio):
    """No tiene sentido reintentar (correo inválido, adjunto muy grande, ACS rechazó)."""

    def __init__(self, mensaje, estado_final="FALLIDO"):
        super().__init__(mensaje)
        self.estado_final = estado_final


class ErrorTransitorio(ErrorEnvio):
    """ACS NO aceptó el correo (429 / 5xx): es seguro reintentar."""

    def __init__(self, mensaje, retry_after=None):
        super().__init__(mensaje)
        self.retry_after = retry_after


class ErrorIncierto(ErrorEnvio):
    """No sabemos si ACS lo aceptó (corte de red, timeout). NO se reintenta solo:
    podría salir duplicado. Queda como INCIERTO para decisión humana."""


class Cancelado(Exception):
    pass
