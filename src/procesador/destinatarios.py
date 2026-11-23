"""Carga inicial y recarga (upsert) de destinatarios desde Excel."""

import os
import sqlite3

from .config import CAMPOS_EDITABLES, RUTA_DB
from .db import conectar
from .excel import leer_destinatarios_hoja, validar_registros
from .texto import correo_valido, normalizar_texto, separar_correos

_SQL_INSERT = (
    "INSERT INTO destinatarios (excel_origen, pestana, id_excel, nombre,"
    " nombre_norm, cargo, entidad, correo) VALUES (?,?,?,?,?,?,?,?)"
)


def _insertar(con, excel, pestana, reg, nombre_norm):
    con.execute(
        _SQL_INSERT,
        (
            excel,
            pestana,
            reg["id"],
            reg["nombre"],
            nombre_norm,
            reg["cargo"],
            reg["entidad"],
            reg["correo"],
        ),
    )


# ----------------------------------------------------------------------
# Carga inicial
# ----------------------------------------------------------------------
def cargar_excel(excel_path, hojas, ruta_db=RUTA_DB, log=print):
    """
    Inserta en la BD los destinatarios de las pestañas indicadas.
    Clave de cada persona: (nombre del archivo Excel, pestaña, ID).
    - Los nuevos quedan como 'Pendiente'.
    - Los que ya existen se ignoran (no se modifica nada).
    - Si una pestaña tiene IDs repetidos o vacíos, NO se carga y se avisa.
    - Si un nombre ya existe bajo otro ID, se avisa y no se inserta.
    - Devuelve además "sin_correo" (nombres sin correo válido) y "hojas_sin_correo"
      (pestañas donde NINGUNA fila tiene correo válido: casi seguro un encabezado no reconocido).
    """
    excel = os.path.basename(excel_path)
    resultado = {"nuevos": 0, "ya_existian": 0, "conflictos": 0, "hojas_con_error": [],
                 "sin_correo": [], "hojas_sin_correo": [], "conflictos_detalle": []}
    con = conectar(ruta_db)
    try:
        for hoja in hojas:
            registros = leer_destinatarios_hoja(excel_path, hoja)
            if registros is None:
                log(
                    f"[AVISO] No se encontró la columna 'Nombre' en '{hoja}'. Pestaña omitida."
                )
                resultado["hojas_con_error"].append(hoja)
                continue

            errores = validar_registros(registros)
            if errores:
                log(f"[ERROR] Pestaña '{hoja}' NO cargada:")
                for e in errores:
                    log(f"   - {e}")
                resultado["hojas_con_error"].append(hoja)
                continue

            sin = [r["nombre"] for r in registros if not correo_valido(r["correo"])]
            if sin and len(sin) == len(registros):
                resultado["hojas_sin_correo"].append(hoja)  # ninguna fila tiene correo válido
                log(f"[AVISO] Pestaña '{hoja}': ninguna fila tiene correo válido. "
                    "¿La columna se llama 'Correo' o 'Correo electrónico'?")
            elif sin:
                resultado["sin_correo"].extend(sin)
                log(f"[AVISO] Pestaña '{hoja}': {len(sin)} persona(s) sin correo válido.")

            nuevos_hoja = _cargar_hoja(con, excel, hoja, registros, resultado, log)
            con.commit()
            resultado["nuevos"] += nuevos_hoja
            log(f"  - '{hoja}': {nuevos_hoja} destinatarios nuevos")
    finally:
        con.close()
    return resultado


def _cargar_hoja(con, excel, hoja, registros, resultado, log):
    nuevos = 0
    for reg in registros:
        nombre_norm = normalizar_texto(reg["nombre"])
        if not nombre_norm:
            continue

        existe = con.execute(
            "SELECT id FROM destinatarios"
            " WHERE excel_origen=? AND pestana=? AND id_excel=?",
            (excel, hoja, reg["id"]),
        ).fetchone()
        if existe:
            resultado["ya_existian"] += 1
            continue

        otro = con.execute(
            "SELECT excel_origen, pestana, id_excel FROM destinatarios"
            " WHERE nombre_norm=?",
            (nombre_norm,),
        ).fetchone()
        if otro:
            resultado["conflictos"] += 1
            resultado["conflictos_detalle"].append(
                f"{reg['nombre']} (ID {reg['id']}, '{hoja}'): ya existe en "
                f"{otro['excel_origen']} / {otro['pestana']} / ID {otro['id_excel']}")
            log(
                f"   [AVISO] '{reg['nombre']}' (ID {reg['id']}, '{hoja}') ya existe en"
                f" {otro['excel_origen']} / {otro['pestana']} / ID {otro['id_excel']}."
                " No se insertó: revisa los Excel."
            )
            continue

        _insertar(con, excel, hoja, reg, nombre_norm)
        nuevos += 1
    return nuevos


# ----------------------------------------------------------------------
# Recarga de emergencia (upsert con vista previa)
# ----------------------------------------------------------------------
def planificar_recarga(excel_path, hojas, ruta_db=RUTA_DB):
    """
    Compara el Excel con la BD SIN escribir nada. Devuelve un 'plan':
      nuevos, actualizar, sin_cambio, ausentes, conflictos, hojas_con_error,
      archivo_desconocido (True si ese Excel no está en la BD: posible renombrado).
    """
    excel = os.path.basename(excel_path)
    plan = {
        "excel": excel,
        "nuevos": [],
        "actualizar": [],
        "sin_cambio": 0,
        "ausentes": [],
        "conflictos": [],
        "hojas_con_error": [],
        "archivo_desconocido": False,
    }
    vistos_nuevos = set()
    con = conectar(ruta_db)
    try:
        total_bd = con.execute("SELECT COUNT(*) FROM destinatarios").fetchone()[0]
        en_archivo = con.execute(
            "SELECT COUNT(*) FROM destinatarios WHERE excel_origen=?", (excel,)
        ).fetchone()[0]
        plan["archivo_desconocido"] = total_bd > 0 and en_archivo == 0

        for hoja in hojas:
            registros = leer_destinatarios_hoja(excel_path, hoja)
            if registros is None:
                plan["hojas_con_error"].append(f"{hoja}: sin columna Nombre")
                continue
            errores = validar_registros(registros)
            if errores:
                plan["hojas_con_error"].extend(f"{hoja}: {e}" for e in errores)
                continue
            _planificar_hoja(con, excel, hoja, registros, plan, vistos_nuevos)
    finally:
        con.close()
    return plan


def _planificar_hoja(con, excel, hoja, registros, plan, vistos_nuevos):
    ids_excel = set()
    for reg in registros:
        nn = normalizar_texto(reg["nombre"])
        if not nn:
            continue
        ids_excel.add(reg["id"])
        fila = con.execute(
            "SELECT * FROM destinatarios"
            " WHERE excel_origen=? AND pestana=? AND id_excel=?",
            (excel, hoja, reg["id"]),
        ).fetchone()

        if fila is None:
            _planificar_nuevo(con, reg, hoja, nn, plan, vistos_nuevos)
        else:
            _planificar_existente(con, reg, hoja, nn, fila, plan)

    en_bd = con.execute(
        "SELECT id_excel, nombre FROM destinatarios WHERE excel_origen=? AND pestana=?",
        (excel, hoja),
    ).fetchall()
    for a in en_bd:
        if a["id_excel"] not in ids_excel:
            plan["ausentes"].append(f"{a['nombre']} (ID {a['id_excel']}, '{hoja}')")


def _planificar_nuevo(con, reg, hoja, nn, plan, vistos_nuevos):
    otro = con.execute(
        "SELECT id FROM destinatarios WHERE nombre_norm=?", (nn,)
    ).fetchone()
    if otro or nn in vistos_nuevos:
        plan["conflictos"].append(
            f"{reg['nombre']} (ID {reg['id']}, '{hoja}'): nombre ya existe"
        )
        return
    vistos_nuevos.add(nn)
    plan["nuevos"].append({**reg, "pestana": hoja, "nombre_norm": nn})


def _planificar_existente(con, reg, hoja, nn, fila, plan):
    cambios = {c: reg[c] for c in CAMPOS_EDITABLES if (fila[c] or "") != reg[c]}
    if not cambios:
        plan["sin_cambio"] += 1
        return
    if "nombre" in cambios:
        otro = con.execute(
            "SELECT id FROM destinatarios WHERE nombre_norm=? AND id<>?",
            (nn, fila["id"]),
        ).fetchone()
        if otro:
            plan["conflictos"].append(
                f"{reg['nombre']} (ID {reg['id']}, '{hoja}'): el nuevo nombre ya existe"
            )
            return
    plan["actualizar"].append(
        {
            "db_id": fila["id"],
            "nombre_actual": fila["nombre"],
            "pestana": hoja,
            "cambios": cambios,
            "nombre_norm": nn,
        }
    )


def aplicar_recarga(plan, ruta_db=RUTA_DB, log=print):
    """
    Aplica un plan de planificar_recarga(). NUNCA borra destinatarios y
    NUNCA toca estado, archivo ni lote de los existentes.
    """
    excel = plan["excel"]
    insertados = actualizados = 0
    con = conectar(ruta_db)
    try:
        for reg in plan["nuevos"]:
            try:
                _insertar(con, excel, reg["pestana"], reg, reg["nombre_norm"])
                insertados += 1
            except sqlite3.IntegrityError as e:
                log(f"[AVISO] No se pudo insertar '{reg['nombre']}': {e}")

        for item in plan["actualizar"]:
            cambios = dict(item["cambios"])
            if "nombre" in cambios:
                cambios["nombre_norm"] = item["nombre_norm"]
            sets = ", ".join(f"{campo}=?" for campo in cambios)  # campos fijos
            try:
                con.execute(
                    f"UPDATE destinatarios SET {sets} WHERE id=?",
                    (*cambios.values(), item["db_id"]),
                )
                actualizados += 1
            except sqlite3.IntegrityError as e:
                log(f"[AVISO] No se pudo actualizar '{item['nombre_actual']}': {e}")
        con.commit()
    finally:
        con.close()
    log(f"[OK] Recarga aplicada: {insertados} nuevos, {actualizados} actualizados.")
    return {"insertados": insertados, "actualizados": actualizados}


# ----------------------------------------------------------------------
# Actualización de correos (solo el campo correo, de personas ya cargadas)
# ----------------------------------------------------------------------
def _accion_segun_envio(estado_envio):
    if estado_envio in ("SIN_CORREO", "FALLIDO"):
        return "Se reencola: saldrá en el próximo envío"
    if estado_envio == "ENVIADO":
        return "Ya enviado: solo se actualiza el dato, NO se reenvía"
    if estado_envio == "INCIERTO":
        return "Envío incierto: solo se actualiza el dato; tú decides si reintentar"
    return "Se usará en el próximo envío"  # sin envío aún, o PENDIENTE


def planificar_actualizacion_correos(excel_path, hojas, ruta_db=RUTA_DB):
    """
    Compara los correos del Excel con la BD SIN escribir nada. Solo toca el CORREO.
    La persona se identifica por su nombre (único en la BD); además el ID del Excel
    debe coincidir con el de la BD, para no asignar un correo a otra persona si el
    Excel cambió. No agrega personas, no cambia nombres, no borra ni vacía correos.
    """
    plan = {"cambios": [], "sin_cambio": 0, "sin_correo_en_excel": 0,
            "no_encontrados": [], "id_distinto": [], "invalidos": [], "hojas_con_error": []}
    vistos = set()
    con = conectar(ruta_db)
    try:
        for hoja in hojas:
            registros = leer_destinatarios_hoja(excel_path, hoja)
            if registros is None:
                plan["hojas_con_error"].append(f"{hoja}: sin columna Nombre")
                continue
            errores = validar_registros(registros)
            if errores:
                plan["hojas_con_error"].extend(f"{hoja}: {e}" for e in errores)
                continue

            for reg in registros:
                nn = normalizar_texto(reg["nombre"])
                fila = con.execute(
                    "SELECT d.id, d.nombre, d.id_excel, d.correo, e.estado AS estado_envio"
                    " FROM destinatarios d LEFT JOIN envios e ON e.destinatario_id = d.id"
                    " WHERE d.nombre_norm = ?", (nn,),
                ).fetchone()
                if fila is None:
                    plan["no_encontrados"].append(f"{reg['nombre']} (ID {reg['id']}, '{hoja}')")
                    continue
                if fila["id_excel"] != reg["id"]:
                    plan["id_distinto"].append(
                        f"{reg['nombre']}: ID {reg['id']} en el Excel, {fila['id_excel']} en la base")
                    continue
                if fila["id"] in vistos:
                    plan["invalidos"].append(f"{reg['nombre']}: aparece repetido en el Excel")
                    continue
                vistos.add(fila["id"])

                nuevo = reg["correo"].strip()
                if not nuevo:  # un Excel con la celda vacía NO borra un correo existente
                    plan["sin_correo_en_excel"] += 1
                    continue
                if not correo_valido(nuevo):
                    plan["invalidos"].append(f"{reg['nombre']}: «{nuevo}»")
                    continue
                if (fila["correo"] or "").strip() == nuevo:
                    plan["sin_cambio"] += 1
                    continue
                plan["cambios"].append({
                    "db_id": fila["id"], "nombre": fila["nombre"],
                    "correo_anterior": fila["correo"] or "", "correo_nuevo": nuevo,
                    "estado_envio": fila["estado_envio"] or "—",
                    "accion": _accion_segun_envio(fila["estado_envio"]),
                })
    finally:
        con.close()
    return plan


def aplicar_actualizacion_correos(plan, ruta_db=RUTA_DB, log=print):
    """
    Aplica un plan de planificar_actualizacion_correos().
    - Actualiza destinatarios.correo (lo que se usará en los envíos siguientes).
    - Los envíos SIN_CORREO o FALLIDO de esas personas vuelven a PENDIENTE.
    - Los ENVIADO / INCIERTO NO se tocan: no se reenvía nada automáticamente.
    El historial de a qué dirección salió cada correo queda en envios.correo.
    """
    con = conectar(ruta_db)
    try:
        if con.execute("SELECT 1 FROM envios WHERE estado='ENVIANDO' LIMIT 1").fetchone():
            raise RuntimeError("Hay un envío en curso: espera a que termine para actualizar correos.")
        actualizados = reencolados = 0
        for c in plan["cambios"]:
            con.execute("UPDATE destinatarios SET correo=? WHERE id=?", (c["correo_nuevo"], c["db_id"]))
            actualizados += 1
            cur = con.execute(
                "UPDATE envios SET estado='PENDIENTE', error=NULL"
                " WHERE destinatario_id=? AND estado IN ('SIN_CORREO','FALLIDO')", (c["db_id"],))
            reencolados += cur.rowcount
        con.commit()
    finally:
        con.close()
    log(f"[OK] Correos actualizados: {actualizados}; envíos reencolados: {reencolados}.")
    return {"actualizados": actualizados, "reencolados": reencolados}