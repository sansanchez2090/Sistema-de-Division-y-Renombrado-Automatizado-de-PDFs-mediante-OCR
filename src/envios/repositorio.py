"""Consultas SQL de la tabla `envios` (la BD es la cola de trabajo)."""

from datetime import datetime


def encolar_listos(con):
    """Mete en la cola a quien ya tiene carta con página OK. Idempotente (UNIQUE)."""
    cur = con.execute(
        "INSERT OR IGNORE INTO envios (destinatario_id, estado, creado_en)"
        " SELECT d.id, 'PENDIENTE', ?"
        " FROM destinatarios d"
        " JOIN paginas p ON p.destinatario_id = d.id AND p.archivo = d.archivo"
        "                AND p.estado = 'OK'"
        " WHERE d.estado = 'Procesado'",
        (datetime.now().isoformat(timespec="seconds"),),
    )
    con.commit()
    return cur.rowcount


def contar_pendientes(con):
    return con.execute("SELECT COUNT(*) FROM envios WHERE estado='PENDIENTE'").fetchone()[0]


def contar_por_estado(con):
    filas = con.execute("SELECT estado, COUNT(*) AS n FROM envios GROUP BY estado")
    return {f["estado"]: f["n"] for f in filas}


def tomar_lote(con, n):
    """Reclama hasta n envíos PENDIENTE y los marca ENVIANDO."""
    filas = con.execute(
        "SELECT e.id AS envio_id, d.id AS destinatario_id, d.nombre, d.cargo,"
        " d.entidad, d.correo, d.archivo, d.id_excel AS id"
        " FROM envios e JOIN destinatarios d ON d.id = e.destinatario_id"
        " WHERE e.estado='PENDIENTE' ORDER BY e.id LIMIT ?",
        (n,),
    ).fetchall()
    con.executemany(
        "UPDATE envios SET estado='ENVIANDO', intentos=intentos+1"
        " WHERE id=? AND estado='PENDIENTE'",
        [(f["envio_id"],) for f in filas],
    )
    con.commit()
    return [dict(f) for f in filas]


def registrar_resultado(con, envio_id, estado, message_id=None, error=None,
                        correo=None, archivo=None):
    ahora = datetime.now().isoformat(timespec="seconds")
    if estado == "PENDIENTE":  # cancelado antes de enviarse: no cuenta como intento
        con.execute(
            "UPDATE envios SET estado='PENDIENTE', intentos=MAX(intentos-1,0) WHERE id=?",
            (envio_id,),
        )
    else:
        con.execute(
            "UPDATE envios SET estado=?, message_id=?, error=?, correo=?, archivo=?,"
            " enviado_en=? WHERE id=?",
            (estado, message_id, error, correo, archivo,
             ahora if estado == "ENVIADO" else None, envio_id),
        )
    con.commit()


def recuperar_colgados(con):
    """Al arrancar: lo que quedó ENVIANDO (caída de la app) pasa a INCIERTO."""
    cur = con.execute(
        "UPDATE envios SET estado='INCIERTO',"
        " error='La aplicación se interrumpió durante el envío; verifica en ACS.'"
        " WHERE estado='ENVIANDO'"
    )
    con.commit()
    return cur.rowcount


def reencolar(con, estados=("FALLIDO",)):
    """Devuelve a PENDIENTE los envíos indicados (decisión humana explícita)."""
    marcas = ",".join("?" * len(estados))
    cur = con.execute(
        f"UPDATE envios SET estado='PENDIENTE', error=NULL WHERE estado IN ({marcas})",
        tuple(estados),
    )
    con.commit()
    return cur.rowcount


def contar_ok(con):
    """Páginas asignadas con certeza (estado OK): las únicas que pueden enviarse solas."""
    return con.execute("SELECT COUNT(*) FROM paginas WHERE estado='OK'").fetchone()[0]


def listar_envios(con):
    return con.execute(
        "SELECT d.nombre AS Nombre, d.correo AS Correo, e.estado AS Estado,"
        " e.intentos AS Intentos, e.enviado_en AS Enviado_el, e.error AS Error,"
        " e.archivo AS Archivo FROM envios e"
        " JOIN destinatarios d ON d.id = e.destinatario_id ORDER BY e.id"
    ).fetchall()


def ejemplo_destinatario(con):
    """Datos reales del primer destinatario, para que la vista previa sea fiel."""
    f = con.execute(
        "SELECT nombre, cargo, entidad, id_excel AS id FROM destinatarios ORDER BY id LIMIT 1"
    ).fetchone()
    return dict(f) if f else None


def contar_por_enviar(con):
    """Cartas OK que aún no salieron: sin fila en `envios` o con envío PENDIENTE."""
    return con.execute(
        "SELECT COUNT(*) FROM destinatarios d"
        " JOIN paginas p ON p.destinatario_id = d.id AND p.archivo = d.archivo AND p.estado='OK'"
        " LEFT JOIN envios e ON e.destinatario_id = d.id"
        " WHERE d.estado='Procesado' AND (e.id IS NULL OR e.estado='PENDIENTE')"
    ).fetchone()[0]


def enviados_desde(con, desde_iso):
    """(cantidad de ENVIADO desde esa fecha, fecha del más antiguo de ellos)."""
    f = con.execute(
        "SELECT COUNT(*), MIN(enviado_en) FROM envios"
        " WHERE estado='ENVIADO' AND enviado_en >= ?", (desde_iso,),
    ).fetchone()
    return f[0], f[1]