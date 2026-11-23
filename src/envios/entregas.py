"""Sincroniza el estado de ENTREGA (rebotes, spam...) desde Azure Monitor hacia SQLite."""

from datetime import datetime, timedelta

from procesador.config import RUTA_DB
from procesador.db import conectar, guardar_meta, leer_meta
from procesador.texto import separar_correos

MAX_DIAS = 30  # no se buscan correos más antiguos (el workspace también tiene retención)
MIN_SEGUNDOS_ENTRE_SYNC = 120  # para no consultar Azure en cada clic de la interfaz


def _iso(fecha):
    return fecha.isoformat(timespec="seconds")


def _mensaje_error(e):
    texto = str(e).strip() or e.__class__.__name__
    if "Authentication" in e.__class__.__name__ or "credential" in texto.lower():
        return ("No se pudo autenticar con Azure. Revisa que la identidad administrada de la VM "
                "esté activada y tenga el rol «Log Analytics Reader» sobre el workspace. "
                f"Detalle: {texto[:200]}")
    return texto[:300]


def ultima_sincronizacion(ruta_db=RUTA_DB):
    """Fecha de la última sincronización EXITOSA (o None)."""
    valor = leer_meta("ultima_sync", ruta_db)
    return datetime.fromisoformat(valor) if valor else None


def ultimo_error_sincronizacion(ruta_db=RUTA_DB):
    return leer_meta("ultimo_error_sync", ruta_db) or None


def sincronizar_entregas(cliente, ruta_db=RUTA_DB, ahora=None):
    """
    Trae de Azure Monitor el estado de entrega de los correos ENVIADOS y lo guarda en la
    tabla `entregas`. Solo consulta desde el envío más antiguo que aún no está confirmado
    (un mensaje con varios correos se confirma cuando llegó el informe de todos).
    Nunca lanza excepciones: devuelve un dict con "error" (texto) si algo falló, y en ese
    caso los datos ya guardados quedan intactos.
    """
    ahora = ahora or datetime.now()
    res = {"pendientes": 0, "recibidos": 0, "nuevos": 0, "actualizados": 0, "error": None}
    guardar_meta("ultimo_intento_sync", _iso(ahora), ruta_db)

    con = conectar(ruta_db)
    try:
        enviados = con.execute(
            "SELECT message_id, correo, enviado_en FROM envios"
            " WHERE estado='ENVIADO' AND message_id IS NOT NULL").fetchall()
        nuestros = {e["message_id"].lower() for e in enviados}
        confirmados = {r[0]: r[1] for r in con.execute(
            "SELECT message_id, COUNT(*) FROM entregas GROUP BY message_id")}

        limite = ahora - timedelta(days=MAX_DIAS)
        sin_confirmar = []
        for e in enviados:
            esperados = max(1, len(separar_correos(e["correo"])[0]))
            if confirmados.get(e["message_id"].lower(), 0) < esperados and e["enviado_en"]:
                fecha = datetime.fromisoformat(e["enviado_en"])
                if fecha >= limite:
                    sin_confirmar.append(fecha)
        res["pendientes"] = len(sin_confirmar)

        if sin_confirmar:
            desde = min(sin_confirmar) - timedelta(hours=1)
            try:
                filas = cliente.consultar_entregas(desde)
            except Exception as ex:  # red caída, permisos, workspace mal configurado...
                res["error"] = _mensaje_error(ex)
                guardar_meta("ultimo_error_sync", res["error"], ruta_db)
                return res
            res["recibidos"] = len(filas)

            for f in filas:
                mid = (f["message_id"] or "").lower()
                if mid not in nuestros:  # correos de otras aplicaciones del mismo recurso
                    continue
                dest = (f["destinatario"] or "").strip().lower()
                previo = con.execute(
                    "SELECT fecha_evento FROM entregas WHERE message_id=? AND destinatario=?",
                    (mid, dest)).fetchone()
                valores = (f["estado"], f["detalle"], f["smtp"],
                           None if f["rebote_permanente"] is None else int(f["rebote_permanente"]),
                           f["fecha"], _iso(ahora))
                if previo is None:
                    con.execute(
                        "INSERT INTO entregas (estado, detalle, smtp, rebote_permanente,"
                        " fecha_evento, sincronizado_en, message_id, destinatario)"
                        " VALUES (?,?,?,?,?,?,?,?)", (*valores, mid, dest))
                    res["nuevos"] += 1
                elif f["fecha"] >= (previo[0] or ""):  # gana el evento más reciente
                    con.execute(
                        "UPDATE entregas SET estado=?, detalle=?, smtp=?, rebote_permanente=?,"
                        " fecha_evento=?, sincronizado_en=? WHERE message_id=? AND destinatario=?",
                        (*valores, mid, dest))
                    res["actualizados"] += 1
            con.commit()
    finally:
        con.close()

    guardar_meta("ultima_sync", _iso(ahora), ruta_db)
    guardar_meta("ultimo_error_sync", "", ruta_db)
    return res


def sincronizar_si_corresponde(cliente, ruta_db=RUTA_DB, min_segundos=MIN_SEGUNDOS_ENTRE_SYNC,
                               ahora=None):
    """Sincroniza solo si el último intento (exitoso o no) fue hace más de `min_segundos`."""
    ahora = ahora or datetime.now()
    ultimo = leer_meta("ultimo_intento_sync", ruta_db)
    if ultimo and (ahora - datetime.fromisoformat(ultimo)).total_seconds() < min_segundos:
        return None
    return sincronizar_entregas(cliente, ruta_db, ahora)