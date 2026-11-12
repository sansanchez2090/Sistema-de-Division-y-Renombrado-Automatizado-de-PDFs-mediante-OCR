"""Asunto + cuerpo editables por el usuario, más el pie corporativo fijo."""

import html
import re
from dataclasses import dataclass

CAMPOS_PERMITIDOS = ("nombre", "cargo", "entidad", "id")
ALIAS_CAMPOS = {"radicado": "id"}
_PLACEHOLDER = re.compile(r"\{(\w+)\}")


@dataclass(frozen=True)
class Plantilla:
    asunto: str
    cuerpo: str


def _canonico(campo):
    return ALIAS_CAMPOS.get(campo, campo)


def campos_desconocidos(texto):
    """Placeholders como {nmbre} (typos) para avisar al usuario antes de enviar."""
    return sorted(
        {
            c
            for c in _PLACEHOLDER.findall(texto)
            if _canonico(c) not in CAMPOS_PERMITIDOS
        }
    )


def _sustituir(texto, datos, escapar):
    def reemplazo(m):
        clave = _canonico(m.group(1))
        valor = datos.get(clave) if clave in CAMPOS_PERMITIDOS else None
        if valor is None:
            return m.group(0)  # se deja tal cual; la UI ya avisó
        return html.escape(str(valor)) if escapar else str(valor)

    return _PLACEHOLDER.sub(reemplazo, texto)


def renderizar(plantilla, datos, pie_html, pie_texto):
    """
    Devuelve (asunto, texto_plano, html) para un destinatario.
    El texto del usuario se ESCAPA: no puede inyectar HTML. El pie corporativo sí
    se inserta tal cual porque es contenido de confianza de la empresa.
    """
    asunto = _sustituir(plantilla.asunto, datos, escapar=False)
    asunto = re.sub(r"[\r\n]+", " ", asunto).strip()  # un asunto no lleva saltos

    texto = _sustituir(plantilla.cuerpo, datos, escapar=False)
    texto = f"{texto.rstrip()}\n\n{pie_texto.strip()}"

    cuerpo_html = _sustituir(html.escape(plantilla.cuerpo), datos, escapar=True)
    cuerpo_html = cuerpo_html.replace("\r\n", "\n").replace("\n", "<br>\n")
    pagina = f"<html><body>\n<div>{cuerpo_html}</div>\n<br>\n{pie_html}\n</body></html>"
    return asunto, texto, pagina
