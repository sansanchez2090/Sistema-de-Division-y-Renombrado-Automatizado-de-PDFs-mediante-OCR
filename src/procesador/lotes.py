"""Procesamiento de lotes: PDF de N cartas -> un PDF por destinatario."""

import os
import time
from datetime import datetime

from pypdf import PdfReader, PdfWriter

from .archivos import calcular_hash, nombre_archivo_seguro, ruta_disponible
from .config import (
    CARPETA_SALIDA,
    ESTADOS_PAGINA,
    MAX_ERRORES_SEGUIDOS,
    MIN_CARACTERES_OCR,
    RUTA_DB,
)
from .db import conectar
from .matching import buscar_destinatario
from .ocr import ocr_pagina
from .texto import normalizar_texto


# ----------------------------------------------------------------------
# Helpers de preparación
# ----------------------------------------------------------------------
def _cargar_maestra(con):
    """Devuelve (nombres, normalizados, estados) indexados por id, o None si está vacía."""
    filas = con.execute(
        "SELECT id, nombre, nombre_norm, estado FROM destinatarios"
    ).fetchall()
    if not filas:
        return None
    return (
        {f["id"]: f["nombre"] for f in filas},
        {f["id"]: f["nombre_norm"] for f in filas},
        {f["id"]: f["estado"] for f in filas},
    )


def _abrir_lote(con, pdf_path, hash_pdf, total, log):
    """
    Reanuda el lote del mismo PDF o crea uno nuevo.
    Devuelve (lote_id, previas, duracion_previa) o None si ya estaba completo.
    """
    previo = con.execute(
        "SELECT id, estado, duracion_seg FROM lotes WHERE hash_pdf=? ORDER BY id DESC LIMIT 1",
        (hash_pdf,),
    ).fetchone()

    if previo is None:
        lote_id = con.execute(
            "INSERT INTO lotes (fecha, pdf_origen, hash_pdf, total_paginas)"
            " VALUES (?, ?, ?, ?)",
            (datetime.now().isoformat(timespec="seconds"), pdf_path, hash_pdf, total),
        ).lastrowid
        con.commit()
        return lote_id, {}, 0.0

    lote_id = previo["id"]
    previas = {
        r["num_pagina"]: r["estado"]
        for r in con.execute(
            "SELECT num_pagina, estado FROM paginas WHERE lote_id=?", (lote_id,)
        )
    }
    con_error = sum(1 for e in previas.values() if e == "ERROR")
    if previo["estado"] == "COMPLETO" and con_error == 0:
        log(
            f"[AVISO] Este PDF ya se procesó por completo en el lote {lote_id}."
            " No se hace nada."
        )
        return None

    hechas = sum(1 for e in previas.values() if e != "ERROR")
    log(
        f"[REANUDAR] Este PDF corresponde al lote {lote_id}: {hechas} páginas ya"
        f" procesadas, {con_error} con ERROR se reintentarán."
    )
    con.execute("UPDATE lotes SET estado='EN_PROCESO' WHERE id=?", (lote_id,))
    con.commit()
    return lote_id, previas, previo["duracion_seg"] or 0.0


# ----------------------------------------------------------------------
# Helpers por página
# ----------------------------------------------------------------------
def _escribir_pagina(lector, indice, ruta_destino):
    escritor = PdfWriter()
    escritor.add_page(lector.pages[indice])
    with open(ruta_destino, "wb") as salida:
        escritor.write(salida)


def _clasificar(dest_id, estado_dest, ambiguo, nombres, lote_id, num):
    """Devuelve (estado_pagina, nombre_base_del_archivo)."""
    if dest_id is None:
        return "SIN_MATCH", f"SIN_MATCH_lote{lote_id}_pagina_{num}"
    seguro = nombre_archivo_seguro(nombres[dest_id])
    if estado_dest == "Pendiente":
        return ("REVISAR" if ambiguo else "OK"), seguro
    # ya estaba procesado: segunda carta para la misma persona
    return "DUPLICADO_REVISAR", f"DUPLICADO_{seguro}"


def _borrar_error_previo(con, lote_id, num):
    con.execute(
        "DELETE FROM paginas WHERE lote_id=? AND num_pagina=? AND estado='ERROR'",
        (lote_id, num),
    )


def _guardar_resultado(
    con, lote_id, num, dest_id, puntaje, estado_pag, archivo, texto_norm
):
    _borrar_error_previo(con, lote_id, num)
    con.execute(
        "INSERT INTO paginas (lote_id, num_pagina, destinatario_id,"
        " puntaje, estado, archivo, texto_ocr) VALUES (?,?,?,?,?,?,?)",
        (lote_id, num, dest_id, puntaje, estado_pag, archivo, texto_norm),
    )
    if estado_pag in ("OK", "REVISAR"):
        con.execute(
            "UPDATE destinatarios SET estado='Procesado', archivo=?, lote_id=? WHERE id=?",
            (archivo, lote_id, dest_id),
        )
    con.commit()  # <- guardado página por página


def _registrar_error(con, lote_id, num, error):
    con.rollback()
    _borrar_error_previo(con, lote_id, num)
    con.execute(
        "INSERT INTO paginas (lote_id, num_pagina, estado, texto_ocr)"
        " VALUES (?, ?, 'ERROR', ?)",
        (lote_id, num, str(error)),
    )
    con.commit()


def _log_pagina(log, prefijo, estado_pag, puntaje, archivo, texto_norm):
    if estado_pag == "OK":
        log(f"{prefijo} OK ({puntaje:.0f}%) -> {archivo}")
    elif estado_pag == "REVISAR":
        log(f"{prefijo} REVISAR (posible empate, {puntaje:.0f}%) -> {archivo}")
    elif estado_pag == "DUPLICADO_REVISAR":
        log(f"{prefijo} DUPLICADO: ya existía carta de esta persona -> {archivo}")
    else:
        log(f"{prefijo} SIN_MATCH (mejor: {puntaje:.0f}%) -> {archivo}")
        if len(texto_norm) < MIN_CARACTERES_OCR:
            log("   (página casi vacía: ¿hoja en blanco o reverso?)")
        log(f"   OCR leído: {texto_norm[:200]}")


def _procesar_pagina(
    con, pdf_path, lector, num, total, lote_id, maestra, carpeta_salida, log
):
    """OCR + cruce + escritura del PDF + registro en BD. Devuelve el estado de la página."""
    nombres, normalizados, estados = maestra

    texto_norm = normalizar_texto(ocr_pagina(pdf_path, num))
    candidatos = [(i, normalizados[i], estados[i]) for i in normalizados]
    dest_id, estado_dest, puntaje, ambiguo = buscar_destinatario(texto_norm, candidatos)

    estado_pag, base = _clasificar(dest_id, estado_dest, ambiguo, nombres, lote_id, num)
    ruta = ruta_disponible(carpeta_salida, base)
    _escribir_pagina(lector, num - 1, ruta)
    archivo = os.path.basename(ruta)

    _guardar_resultado(
        con, lote_id, num, dest_id, puntaje, estado_pag, archivo, texto_norm
    )
    if estado_pag in ("OK", "REVISAR"):
        estados[dest_id] = "Procesado"

    _log_pagina(log, f"[{num}/{total}]", estado_pag, puntaje, archivo, texto_norm)
    return estado_pag


def _log_resumen(log, resumen):
    seg = resumen["segundos"]
    log("\n" + "=" * 50)
    log("¡LOTE FINALIZADO!" if not resumen["cancelado"] else "LOTE INTERRUMPIDO")
    log(f"📄 Páginas del PDF: {resumen['total_paginas']}")
    log(f"✅ OK: {resumen['OK']}")
    log(f"🔎 Para REVISAR (empate): {resumen['REVISAR']}")
    log(f"♻️ Duplicados para revisar: {resumen['DUPLICADO_REVISAR']}")
    log(f"⚠️ Sin coincidencia: {resumen['SIN_MATCH']}")
    log(f"❌ Con error: {resumen['ERROR']}")
    log(f"👥 Destinatarios aún pendientes: {resumen['pendientes_despues']}")
    log(f"⏱️ Tiempo de esta ejecución: {int(seg // 60)} min {int(seg % 60)} s")
    log("=" * 50)


# ----------------------------------------------------------------------
# API pública
# ----------------------------------------------------------------------
def procesar_lote(
    pdf_path,
    ruta_db=RUTA_DB,
    carpeta_salida=CARPETA_SALIDA,
    log=print,
    progreso=None,
    detener=None,
):
    """
    Procesa un PDF de N cartas contra la lista maestra guardada en la BD.

    - Si el mismo PDF (por huella SHA-256) ya se procesó por completo, no hace nada.
    - Si quedó a medias (corte de luz, cancelado) o con páginas en ERROR, REANUDA
      el mismo lote: salta las páginas ya hechas y reintenta las que dieron ERROR.
    - Commit tras CADA página.

    Estados de página: OK, REVISAR (ambiguo), DUPLICADO_REVISAR, SIN_MATCH, ERROR.
    Devuelve un dict con el resumen de esta ejecución (o None si no hizo nada).
    """
    inicio = time.time()
    os.makedirs(carpeta_salida, exist_ok=True)
    con = conectar(ruta_db)

    try:
        maestra = _cargar_maestra(con)
        if maestra is None:
            log("[ERROR] La lista maestra está vacía. Carga primero el Excel.")
            return None

        lector = PdfReader(pdf_path)
        total = len(lector.pages)
        lote = _abrir_lote(con, pdf_path, calcular_hash(pdf_path), total, log)
        if lote is None:
            return None
        lote_id, previas, duracion_previa = lote

        pendientes_antes = sum(1 for e in maestra[2].values() if e == "Pendiente")
        log(
            f"\nLote {lote_id}: {total} páginas en '{pdf_path}'."
            f" Destinatarios pendientes: {pendientes_antes}\n"
        )

        cont = dict.fromkeys(ESTADOS_PAGINA, 0)
        cancelado = False
        errores_seguidos = 0

        for num in range(1, total + 1):
            if detener is not None and detener.is_set():
                log("\n[CANCELADO] Proceso detenido por el usuario.")
                cancelado = True
                break

            if num in previas and previas[num] != "ERROR":
                if progreso is not None:
                    progreso(num, total)
                continue

            try:
                estado_pag = _procesar_pagina(
                    con,
                    pdf_path,
                    lector,
                    num,
                    total,
                    lote_id,
                    maestra,
                    carpeta_salida,
                    log,
                )
                cont[estado_pag] += 1
                errores_seguidos = 0
            except Exception as e:
                _registrar_error(con, lote_id, num, e)
                cont["ERROR"] += 1
                log(f"[{num}/{total}] ERROR procesando página: {e}")
                errores_seguidos += 1
                if errores_seguidos >= MAX_ERRORES_SEGUIDOS:
                    log(
                        f"\n[DETENIDO] {MAX_ERRORES_SEGUIDOS} errores seguidos. Revisa que Tesseract"
                        " y Poppler estén instalados y que el PDF sea legible. Al corregirlo, vuelve"
                        " a procesar el mismo PDF: continuará donde quedó."
                    )
                    cancelado = True
                    break

            if progreso is not None:
                progreso(num, total)

        segundos = time.time() - inicio
        con.execute(
            "UPDATE lotes SET estado=?, duracion_seg=? WHERE id=?",
            (
                "CANCELADO" if cancelado else "COMPLETO",
                duracion_previa + segundos,
                lote_id,
            ),
        )
        con.commit()
        pendientes_despues = con.execute(
            "SELECT COUNT(*) FROM destinatarios WHERE estado='Pendiente'"
        ).fetchone()[0]
    finally:
        con.close()

    resumen = {
        "lote_id": lote_id,
        "total_paginas": total,
        "cancelado": cancelado,
        "pendientes_despues": pendientes_despues,
        "segundos": segundos,
        **cont,
    }
    _log_resumen(log, resumen)
    return resumen


def procesar_carpeta(
    carpeta,
    ruta_db=RUTA_DB,
    carpeta_salida=CARPETA_SALIDA,
    log=print,
    progreso=None,
    detener=None,
):
    """Procesa, en orden alfabético, todos los PDFs de una carpeta (un lote por PDF)."""
    pdfs = sorted(f for f in os.listdir(carpeta) if f.lower().endswith(".pdf"))
    if not pdfs:
        log(f"[AVISO] No se encontraron PDFs en '{carpeta}'.")
        return []

    log(f"Se procesarán {len(pdfs)} PDF(s) de '{carpeta}'.")
    resumenes = []
    for i, nombre in enumerate(pdfs, 1):
        if detener is not None and detener.is_set():
            log("[CANCELADO] Se detuvo el procesamiento de la carpeta.")
            break
        log(f"\n######## PDF {i}/{len(pdfs)}: {nombre} ########")
        try:
            r = procesar_lote(
                os.path.join(carpeta, nombre),
                ruta_db,
                carpeta_salida,
                log,
                progreso,
                detener,
            )
            if r:
                resumenes.append(r)
        except Exception as e:
            log(f"[ERROR] No se pudo procesar '{nombre}': {e}")
    return resumenes
