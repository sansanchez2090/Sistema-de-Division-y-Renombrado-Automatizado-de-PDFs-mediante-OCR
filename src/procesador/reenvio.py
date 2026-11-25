"""Reenvío a quienes no recibieron su carta (rebote) y ya tienen un correo nuevo."""

import re

from .config import RUTA_DB
from .db import conectar
from .reporte import _ESTADOS_ENVIADO, _filas_seguimiento
from .texto import separar_correos

_MALOS = {"Rebotado", "No entregado", "Suprimido"}  # direcciones que NO deben repetirse


def _direcciones(texto):
    """Todas las partes separadas por ; o , (incluye las inválidas, para no perder datos)."""
    return [p.strip() for p in re.split(r"[;,]", texto or "") if p.strip()]


def planificar_reenvio_rebotados(ruta_db=RUTA_DB):
    """
    Candidatos: personas a las que SE ENVIÓ pero ningún correo llegó ni está por confirmar,
    y cuyo correo actual tiene al menos una dirección distinta a las ya usadas.
    Devuelve (candidatos, sin_correo_nuevo): lista de dicts y cantidad de personas que
    siguen sin alcanzar y todavía no tienen un correo nuevo.
    """
    df = _filas_seguimiento(ruta_db)
    df = df[df["Estado final"].isin(_ESTADOS_ENVIADO)]
    con = conectar(ruta_db)
    try:
        actuales = {f["id"]: f for f in con.execute("SELECT id, nombre, correo FROM destinatarios")}
    finally:
        con.close()

    candidatos, sin_nuevo = [], 0
    for persona, grupo in df.groupby("_persona"):
        estados = set(grupo["Estado final"])
        if estados & {"Entregado", "Enviado (sin confirmar)"}:
            continue  # ya llegó (o falta confirmar): no se reenvía
        usadas = {c.lower() for c in grupo["Correo"]}
        malas = {c.lower() for c, e in zip(grupo["Correo"], grupo["Estado final"]) if e in _MALOS}
        actual = actuales[persona]
        direcciones = _direcciones(actual["correo"])
        nuevas = [d for d in separar_correos(actual["correo"])[0] if d.lower() not in usadas]
        if not nuevas:
            sin_nuevo += 1
            continue
        conservar = [d for d in direcciones if d.lower() not in malas]
        candidatos.append({
            "id": persona, "nombre": actual["nombre"],
            "no_llego": ", ".join(sorted(usadas)), "nuevo": "; ".join(nuevas),
            "correo_resultante": "; ".join(conservar),
        })
    return candidatos, sin_nuevo


def aplicar_reenvio_rebotados(candidatos, ruta_db=RUTA_DB, log=print):
    """
    Deja el correo solo con las direcciones que no rebotaron y devuelve el envío a la cola.
    El envío en sí lo hace después «Iniciar envío masivo». Devuelve la cantidad reencolada.
    """
    con = conectar(ruta_db)
    try:
        if con.execute("SELECT 1 FROM envios WHERE estado='ENVIANDO' LIMIT 1").fetchone():
            raise RuntimeError("Hay un envío en curso. Espera a que termine.")
        n = 0
        for c in candidatos:
            con.execute("UPDATE destinatarios SET correo=? WHERE id=?",
                        (c["correo_resultante"], c["id"]))
            cur = con.execute(
                "UPDATE envios SET estado='PENDIENTE', error=NULL"
                " WHERE destinatario_id=? AND estado='ENVIADO'", (c["id"],))
            n += cur.rowcount
        con.commit()
    finally:
        con.close()
    log(f"[OK] {n} envío(s) devueltos a la cola para reenviar con el correo nuevo.")
    return n