"""Envío automatizado de cartas por Azure Communication Services."""

from .cliente import ClienteACS, ClienteSimulado
from .config import ConfigEnvio
from .pipeline import PipelineEnvio
from .plantilla import Plantilla, campos_desconocidos
from .repositorio import reencolar

__all__ = [
    "ClienteACS",
    "ClienteSimulado",
    "ConfigEnvio",
    "PipelineEnvio",
    "Plantilla",
    "campos_desconocidos",
    "reencolar",
]
