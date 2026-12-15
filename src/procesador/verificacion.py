"""Verificación de completitud del proceso."""

from .config import RUTA_DB
from .db import conectar


def verificar_completitud(ruta_db=RUTA_DB):
    """
    Compara cartas procesadas (filas de `paginas`, en cualquier estado) con el tamaño de la lista.
      procesadas < lista  -> EN CURSO
      procesadas = lista  -> COMPLETO
      procesadas > lista  -> INCONSISTENTE
    Además cuenta páginas por revisar y destinatarios sin carta.
    """
    con = conectar(ruta_db)
    try:

        def uno(sql):
            return con.execute(sql).fetchone()[0]

        total_lista = uno("SELECT COUNT(*) FROM destinatarios")
        procesadas = uno("SELECT COUNT(*) FROM paginas")
        por_revisar = uno("SELECT COUNT(*) FROM paginas WHERE estado <> 'OK'")
        pendientes = uno("SELECT COUNT(*) FROM destinatarios WHERE estado='Pendiente'")
    finally:
        con.close()

    if procesadas < total_lista:
        estado = "EN CURSO"
    elif procesadas == total_lista:
        estado = "COMPLETO"
    else:
        estado = "INCONSISTENTE"

    return {
        "total_lista": total_lista,
        "paginas_procesadas": procesadas,
        "diferencia": procesadas - total_lista,
        "estado": estado,
        "paginas_por_revisar": por_revisar,
        "destinatarios_pendientes": pendientes,
    }


def mostrar_verificacion(v, log=print):
    log("\n" + "-" * 50)
    log("VERIFICACIÓN")
    log(
        f"Lista maestra: {v['total_lista']} | Cartas procesadas: {v['paginas_procesadas']}"
    )
    log(f"Estado del proceso: {v['estado']}")

    if v["estado"] == "EN CURSO":
        log(f"Faltan {-v['diferencia']} carta(s) por procesar.")
        log(f"Cartas por revisar hasta ahora: {v['paginas_por_revisar']}")
        log(f"Destinatarios sin carta aún: {v['destinatarios_pendientes']}")
    else:
        if v["estado"] == "INCONSISTENTE":
            log(
                f"⚠️ Hay {v['diferencia']} carta(s) de más que destinatarios."
                " ¿Se repitió un PDF o hay cartas de más?"
            )
        avisos = []
        if v["paginas_por_revisar"]:
            avisos.append(
                f"⚠️ WARNING: {v['paginas_por_revisar']} carta(s) requieren revisión manual"
                " (SIN_MATCH, REVISAR, DUPLICADO_REVISAR o ERROR)."
            )
        if v["destinatarios_pendientes"]:
            avisos.append(
                f"⚠️ WARNING: {v['destinatarios_pendientes']} destinatario(s) siguen sin carta asignada."
            )
        if avisos:
            for a in avisos:
                log(a)
        elif v["estado"] == "COMPLETO":
            log(
                "✅ Todo en orden: cada destinatario tiene su carta y no hay nada por revisar."
            )
    log("-" * 50)


def paginas_por_estado(ruta_db=RUTA_DB):
    """{'OK': n, 'SIN_MATCH': m, ...} contando páginas (no destinatarios)."""
    con = conectar(ruta_db)
    try:
        filas = con.execute("SELECT estado, COUNT(*) AS n FROM paginas GROUP BY estado")
        return {f["estado"]: f["n"] for f in filas}
    finally:
        con.close()
