"""Utilidades de texto."""

import re
import unicodedata


def normalizar_texto(texto):
    """Minúsculas, sin tildes, sin puntuación y con espacios colapsados."""
    if not isinstance(texto, str):
        return ""
    texto = unicodedata.normalize("NFD", texto.lower())
    texto = "".join(c for c in texto if unicodedata.category(c) != "Mn")
    texto = re.sub(r"[^a-z0-9\s]", " ", texto)
    return re.sub(r"\s+", " ", texto).strip()


def normalizar_id(valor):
    """'12', ' 12 ' y '12.0' se tratan como el mismo ID."""
    valor = (valor or "").strip()
    return re.sub(r"\.0+$", "", valor)


_CORREO = re.compile(r"^[^@\s,;]+@[^@\s,;]+\.[^@\s,;]+$")


def separar_correos(texto):
    """
    'a@x.com; b@y.com' -> (['a@x.com', 'b@y.com'], []).
    Devuelve (válidos, inválidos). Se separa por ';' o ','.
    """
    partes = [p.strip() for p in re.split(r"[;,]", texto or "") if p.strip()]
    return ([p for p in partes if _CORREO.match(p)],
            [p for p in partes if not _CORREO.match(p)])


def correo_valido(texto):
    """True si hay al menos un correo y todos tienen formato válido."""
    validos, malos = separar_correos(texto)
    return bool(validos) and not malos