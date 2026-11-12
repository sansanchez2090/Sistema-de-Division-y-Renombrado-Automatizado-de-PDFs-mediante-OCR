"""Lectura y validación de los Excel de destinatarios."""

import pandas as pd

from .config import ALIAS_COLUMNAS, COLUMNAS, MAX_FILAS_ENCABEZADO
from .texto import normalizar_id, normalizar_texto


def listar_hojas(excel_path):
    return pd.ExcelFile(excel_path).sheet_names


def _valor_celda(fila, posicion):
    if posicion is None:
        return ""
    v = fila.iloc[posicion]
    return v.strip() if isinstance(v, str) else ""


def _posiciones_columnas(encabezados):
    """{campo: índice de columna}, buscando cada campo por sus alias (en orden)."""
    posiciones = {}
    for campo, alias in ALIAS_COLUMNAS.items():
        for a in alias:
            if a in encabezados:
                posiciones[campo] = encabezados.index(a)
                break
    return posiciones


def leer_destinatarios_hoja(excel_path, hoja):
    """
    Busca la fila de encabezado (la que contiene 'Nombre' o 'Nombre completo') en las primeras
    filas y devuelve una lista de dicts con id, nombre, cargo, entidad y correo.
    Devuelve None si no encuentra la columna Nombre.
    """
    crudo = pd.read_excel(excel_path, sheet_name=hoja, header=None, dtype=str)

    for fila in range(min(MAX_FILAS_ENCABEZADO, len(crudo))):
        encabezados = [normalizar_texto(v) for v in crudo.iloc[fila]]
        posiciones = _posiciones_columnas(encabezados)
        if "nombre" not in posiciones:
            continue

        registros = []
        for _, datos in crudo.iloc[fila + 1 :].iterrows():
            registro = {c: _valor_celda(datos, posiciones.get(c)) for c in COLUMNAS}
            registro["id"] = normalizar_id(registro["id"])
            if registro["nombre"]:
                registros.append(registro)
        return registros

    return None


def validar_registros(registros):
    """Devuelve una lista de errores (vacía si todo está bien)."""
    errores = []
    if all(not r["id"] for r in registros):
        return ["No se encontró la columna 'ID' o está vacía."]

    sin_id = [r["nombre"] for r in registros if not r["id"]]
    if sin_id:
        errores.append(f"{len(sin_id)} destinatario(s) sin ID (ej.: {sin_id[0]}).")

    por_id = {}
    for r in registros:
        if r["id"]:
            por_id.setdefault(r["id"], []).append(r["nombre"])
    for id_, nombres in por_id.items():
        if len(nombres) > 1:
            errores.append(f"ID {id_} repetido: {' / '.join(nombres)}")
    return errores
