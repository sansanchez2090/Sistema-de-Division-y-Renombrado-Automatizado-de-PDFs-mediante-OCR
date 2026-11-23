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
    duracion_seg   REAL DEFAULT 0
);

CREATE TABLE IF NOT EXISTS paginas (
    id               INTEGER PRIMARY KEY AUTOINCREMENT,
    lote_id          INTEGER NOT NULL REFERENCES lotes(id),
    num_pagina       INTEGER NOT NULL,
    destinatario_id  INTEGER REFERENCES destinatarios(id),
    puntaje          REAL,
    estado           TEXT NOT NULL,
    archivo          TEXT,
    texto_ocr        TEXT
);

CREATE TABLE IF NOT EXISTS envios (
    id               INTEGER PRIMARY KEY AUTOINCREMENT,
    destinatario_id  INTEGER NOT NULL UNIQUE REFERENCES destinatarios(id),
    estado           TEXT NOT NULL DEFAULT 'PENDIENTE',
    correo           TEXT,
    archivo          TEXT,
    intentos         INTEGER NOT NULL DEFAULT 0,
    message_id       TEXT,
    error            TEXT,
    creado_en        TEXT,
    enviado_en       TEXT
);
CREATE INDEX IF NOT EXISTS idx_envios_estado ON envios(estado);

-- Estado de ENTREGA informado por ACS (rebotes, spam...), sincronizado desde Azure Monitor.
-- Una fila por mensaje y destinatario (un mismo mensaje puede llevar varios correos).
CREATE TABLE IF NOT EXISTS entregas (
    id                 INTEGER PRIMARY KEY AUTOINCREMENT,
    message_id         TEXT NOT NULL,
    destinatario       TEXT NOT NULL,
    estado             TEXT NOT NULL,
    detalle            TEXT,
    smtp               TEXT,
    rebote_permanente  INTEGER,
    fecha_evento       TEXT,
    sincronizado_en    TEXT,
    UNIQUE (message_id, destinatario)
);
CREATE INDEX IF NOT EXISTS idx_entregas_mensaje ON entregas(message_id);

-- Datos sueltos de la aplicación (por ejemplo, la hora de la última sincronización).
CREATE TABLE IF NOT EXISTS meta (
    clave  TEXT PRIMARY KEY,
    valor  TEXT
);
"""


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


def vaciar_tablas(ruta_db=RUTA_DB):
    """Borra TODO el contenido y reinicia los autoincrementales."""
    con = conectar(ruta_db)
    try:
        con.execute("DELETE FROM entregas")
        con.execute("DELETE FROM meta")
        con.execute("DELETE FROM envios")
        con.execute("DELETE FROM paginas")
        con.execute("DELETE FROM lotes")
        con.execute("DELETE FROM destinatarios")
        con.execute(
            "DELETE FROM sqlite_sequence WHERE name IN ('entregas','envios','paginas','lotes','destinatarios')"
        )
        con.commit()
    finally:
        con.close()


def leer_meta(clave, ruta_db=RUTA_DB):
    """Valor guardado en la tabla meta (o None)."""
    con = conectar(ruta_db)
    try:
        f = con.execute("SELECT valor FROM meta WHERE clave=?", (clave,)).fetchone()
        return f[0] if f else None
    finally:
        con.close()


def guardar_meta(clave, valor, ruta_db=RUTA_DB):
    con = conectar(ruta_db)
    try:
        con.execute(
            "INSERT INTO meta (clave, valor) VALUES (?, ?)"
            " ON CONFLICT(clave) DO UPDATE SET valor=excluded.valor", (clave, valor))
        con.commit()
    finally:
        con.close()