"""Acceso a la base de datos SQLite."""

import os
import sqlite3

from .config import MODO_JOURNAL, RUTA_DB

ESQUEMA = """
CREATE TABLE IF NOT EXISTS destinatarios (
    id            INTEGER PRIMARY KEY AUTOINCREMENT,
    excel_origen  TEXT NOT NULL,
    pestana       TEXT NOT NULL,
    id_excel      TEXT NOT NULL,
    nombre        TEXT NOT NULL,
    nombre_norm   TEXT NOT NULL UNIQUE,
    cargo         TEXT,
    entidad       TEXT,
    correo        TEXT,
    estado        TEXT NOT NULL DEFAULT 'Pendiente',
    archivo       TEXT,
    lote_id       INTEGER,
    UNIQUE (excel_origen, pestana, id_excel)
);

CREATE TABLE IF NOT EXISTS lotes (
    id             INTEGER PRIMARY KEY AUTOINCREMENT,
    fecha          TEXT,
    pdf_origen     TEXT,
    hash_pdf       TEXT,
    total_paginas  INTEGER,
    estado         TEXT NOT NULL DEFAULT 'EN_PROCESO',
    duracion_seg   REAL DEFAULT 0,
    paginas_por_carta  INTEGER NOT NULL DEFAULT 1
);

CREATE TABLE IF NOT EXISTS paginas (
    id               INTEGER PRIMARY KEY AUTOINCREMENT,
    lote_id          INTEGER NOT NULL REFERENCES lotes(id),
    num_pagina       INTEGER NOT NULL,
    destinatario_id  INTEGER REFERENCES destinatarios(id),
    puntaje          REAL,
    estado           TEXT NOT NULL,
    archivo          TEXT,
    texto_ocr        TEXT,
    num_paginas      INTEGER NOT NULL DEFAULT 1   -- páginas de la carta (desde num_pagina)
);
"""

# Columnas agregadas después de la primera versión: (tabla, columna, definición).
# conectar() las crea en bases de datos antiguas sin tocar sus datos.
_COLUMNAS_NUEVAS = (
    ("lotes", "paginas_por_carta", "INTEGER NOT NULL DEFAULT 1"),
    ("paginas", "num_paginas", "INTEGER NOT NULL DEFAULT 1"),
)


def _migrar(con):
    for tabla, columna, definicion in _COLUMNAS_NUEVAS:
        existentes = {r["name"] for r in con.execute(f"PRAGMA table_info({tabla})")}
        if columna not in existentes:
            con.execute(f"ALTER TABLE {tabla} ADD COLUMN {columna} {definicion}")
    con.commit()


def conectar(ruta_db=RUTA_DB):
    """Abre (o crea) la base de datos y garantiza que las tablas existan."""
    os.makedirs(os.path.dirname(os.path.abspath(ruta_db)), exist_ok=True)  # DIR_DATOS nuevo
    con = sqlite3.connect(ruta_db, timeout=30)  # espera si otro hilo está escribiendo
    con.row_factory = sqlite3.Row  # permite fila["nombre"] en vez de fila[0]
    modo = MODO_JOURNAL if MODO_JOURNAL in ("WAL", "DELETE", "TRUNCATE") else "WAL"
    con.execute(f"PRAGMA journal_mode={modo}")  # WAL: lectores y escritor no se bloquean
    columnas = [r["name"] for r in con.execute("PRAGMA table_info(destinatarios)")]
    if columnas and "id_excel" not in columnas:
        con.close()
        raise RuntimeError(
            f"'{ruta_db}' es de una versión anterior del programa. "
            "Muévela o bórrala y vuelve a cargar el Excel."
        )
    con.executescript(ESQUEMA)
    _migrar(con)
    return con


def resumen_estado(ruta_db=RUTA_DB):
    """Devuelve {'Pendiente': n, 'Procesado': m} con el estado actual."""
    con = conectar(ruta_db)
    try:
        filas = con.execute(
            "SELECT estado, COUNT(*) AS n FROM destinatarios GROUP BY estado"
        ).fetchall()
        return {f["estado"]: f["n"] for f in filas}
    finally:
        con.close()


def respaldar_db(ruta_db, ruta_respaldo):
    """Copia consistente de la BD (usa la API de backup de SQLite)."""
    origen = sqlite3.connect(ruta_db)
    destino = sqlite3.connect(ruta_respaldo)
    try:
        origen.backup(destino)
    finally:
        destino.close()
        origen.close()


# Tablas del antiguo módulo de correo: en bases de datos viejas pueden existir todavía.
_TABLAS_OBSOLETAS = ("entregas", "envios", "meta")


def vaciar_tablas(ruta_db=RUTA_DB):
    """Borra TODO el contenido y reinicia los autoincrementales."""
    con = conectar(ruta_db)
    try:
        for tabla in _TABLAS_OBSOLETAS:  # datos personales del módulo de correo retirado
            con.execute(f"DROP TABLE IF EXISTS {tabla}")
        con.execute("DELETE FROM paginas")
        con.execute("DELETE FROM lotes")
        con.execute("DELETE FROM destinatarios")
        con.execute(
            "DELETE FROM sqlite_sequence WHERE name IN ('paginas','lotes','destinatarios')"
        )
        con.commit()
    finally:
        con.close()
