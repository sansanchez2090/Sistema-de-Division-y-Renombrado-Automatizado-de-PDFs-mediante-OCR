"""Cruce de nombres: texto OCR contra la lista maestra."""

import re

from rapidfuzz import fuzz

from .config import (
    DIF_AMBIGUO,
    FACTOR_LONGITUD,
    MIN_CARACTERES_OCR,
    TRATAMIENTOS,
    UMBRAL_PAGINA,
    UMBRAL_ZONA,
)


def extraer_zona_destinatario(texto_norm):
    """Devuelve la zona donde debería estar el nombre del destinatario."""
    m = re.search(rf"\b{TRATAMIENTOS}\b", texto_norm)
    if m:
        return texto_norm[m.end() : m.end() + 200]
    return texto_norm[:500]  # Plan B: encabezado de la página


def puntuar(nombre_norm, zona):
    if re.search(rf"\b{re.escape(nombre_norm)}\b", zona):
        return 100
    # partial_ratio compara la cadena MÁS CORTA contra trozos de la larga. Si la zona
    # es más corta que el nombre, un fragmento ("carlos" o hasta una letra suelta)
    # puntuaría 100. En ese caso se compara la cadena completa, que da puntaje bajo.
    if len(zona) < len(nombre_norm) * FACTOR_LONGITUD:
        return fuzz.ratio(nombre_norm, zona)
    return fuzz.partial_ratio(nombre_norm, zona)


def _ranking(candidatos, zona):
    """Ordena (puntaje, largo_nombre, id, estado) de mayor a menor."""
    return sorted(
        (
            (puntuar(nn, zona), len(nn), id_, estado)
            for id_, nn, estado in candidatos
            if nn
        ),
        reverse=True,
    )


def buscar_destinatario(texto_norm, candidatos):
    """
    candidatos: lista de tuplas (id, nombre_norm, estado), con TODOS los
    destinatarios (pendientes y procesados).

    Devuelve (id, estado, puntaje, ambiguo). Si no hay match: (None, None, mejor_puntaje, False).

    Se puntúa a todos juntos. Así, si la carta pertenece a alguien ya procesado,
    gana él (duplicado) en lugar de que se la asignen a un pendiente parecido.
    En empates de puntaje gana el nombre más largo (más específico).
    """
    if len(texto_norm) < MIN_CARACTERES_OCR:  # página en blanco, mancha o reverso
        return None, None, 0, False

    ranking = []
    for zona, umbral in (
        (extraer_zona_destinatario(texto_norm), UMBRAL_ZONA),
        (texto_norm, UMBRAL_PAGINA),  # respaldo: todo el texto leído, más estricto
    ):
        ranking = _ranking(candidatos, zona)
        if ranking and ranking[0][0] >= umbral:
            ambiguo = len(ranking) > 1 and ranking[0][0] - ranking[1][0] < DIF_AMBIGUO
            return ranking[0][2], ranking[0][3], ranking[0][0], ambiguo

    mejor = ranking[0][0] if ranking else 0
    return None, None, mejor, False
