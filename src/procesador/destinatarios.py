"""Carga inicial y recarga (upsert) de destinatarios desde Excel."""

import os
import sqlite3

from .config import CAMPOS_EDITABLES, RUTA_DB
from .db import conectar
from .excel import leer_destinatarios_hoja, validar_registros
from .texto import normalizar_texto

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
    El correo se guarda solo como dato informativo (no se valida).
    """
    excel = os.path.basename(excel_path)
    resultado = {"nuevos": 0, "ya_existian": 0, "conflictos": 0, "hojas_con_error": [],
                 "conflictos_detalle": []}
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

