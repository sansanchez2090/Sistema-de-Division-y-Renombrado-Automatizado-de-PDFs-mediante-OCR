"""Procesamiento de lotes: PDF de N cartas -> un PDF por destinatario.

Cada carta es un bloque de `paginas_por_carta` páginas consecutivas (1 por defecto). El OCR
se hace solo en la PRIMERA página de cada bloque (donde está el encabezado) y el bloque
completo se guarda como un único PDF con el nombre del destinatario. En la tabla `paginas`
cada fila es una carta: `num_pagina` es su primera página y `num_paginas` su longitud.

El OCR (lo lento) se hace en paralelo, OCR_PROCESOS cartas a la vez, adelantándose a las
siguientes. Todo lo demás (cruce, duplicados, escritura del PDF y BD) se hace en el hilo
principal, carta por carta y en el orden del PDF: el resultado es idéntico al secuencial.
"""

import os
import time
from concurrent.futures import ThreadPoolExecutor
from datetime import datetime

from pypdf import PdfReader, PdfWriter

from .archivos import calcular_hash, nombre_archivo_seguro, ruta_disponible
from .config import (
    AVISO_SIN_MATCH_SEGUIDOS,
    CARPETA_SALIDA,
    ESTADOS_PAGINA,
    MAX_ERRORES_SEGUIDOS,
    MAX_PAGINAS_POR_CARTA,
    MIN_CARACTERES_OCR,
    OCR_PROCESOS,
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


def bloques_de_cartas(total_paginas, paginas_por_carta=1):
    """
    [(primera, ultima), ...] de cada carta, numerando las páginas desde 1.
    Si el total no es múltiplo, la última carta queda con las páginas que sobran.
    """
    n = paginas_por_carta
    return [(i, min(i + n - 1, total_paginas)) for i in range(1, total_paginas + 1, n)]


def validar_paginas_por_carta(paginas_por_carta):
    if not isinstance(paginas_por_carta, int) or not 1 <= paginas_por_carta <= MAX_PAGINAS_POR_CARTA:
        raise ValueError(
            f"Las páginas por carta deben ser un número entre 1 y {MAX_PAGINAS_POR_CARTA}."
        )


def _abrir_lote(con, pdf_path, hash_pdf, total, paginas_por_carta, log):
    """
    Reanuda el lote del mismo PDF o crea uno nuevo.
    Devuelve (lote_id, previas, duracion_previa); {"ya_procesado": True} si ya estaba
    completo; o {"otra_longitud": n} si ese PDF ya se procesó con otra cantidad de
    páginas por carta (mezclarlas duplicaría a las personas ya asignadas).
    """
    previo = con.execute(
        "SELECT id, estado, duracion_seg, paginas_por_carta FROM lotes"
        " WHERE hash_pdf=? ORDER BY id DESC LIMIT 1",
        (hash_pdf,),
    ).fetchone()

    if previo is None:
        lote_id = con.execute(
            "INSERT INTO lotes (fecha, pdf_origen, hash_pdf, total_paginas, paginas_por_carta)"
            " VALUES (?, ?, ?, ?, ?)",
            (datetime.now().isoformat(timespec="seconds"), pdf_path, hash_pdf, total,
             paginas_por_carta),
        ).lastrowid
        con.commit()
        return lote_id, {}, 0.0

    lote_id = previo["id"]
    if previo["paginas_por_carta"] != paginas_por_carta:
        log(
            f"[ERROR] Este PDF ya se procesó en el lote {lote_id} con"
            f" {previo['paginas_por_carta']} página(s) por carta. No se puede procesar con"
            f" {paginas_por_carta}: las personas ya asignadas quedarían duplicadas. Si la"
            " longitud indicada antes era incorrecta, reinicia la campaña y vuelve a empezar."
        )
        return {"otra_longitud": previo["paginas_por_carta"]}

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
        return {"ya_procesado": True}

    hechas = sum(1 for e in previas.values() if e != "ERROR")
    unidad = "páginas" if paginas_por_carta == 1 else "cartas"
    log(
        f"[REANUDAR] Este PDF corresponde al lote {lote_id}: {hechas} {unidad} ya"
        f" procesadas, {con_error} con ERROR se reintentarán."
    )
    con.execute("UPDATE lotes SET estado='EN_PROCESO' WHERE id=?", (lote_id,))
    con.commit()
    return lote_id, previas, previo["duracion_seg"] or 0.0


# ----------------------------------------------------------------------
# Helpers por carta
# ----------------------------------------------------------------------
def _escribir_carta(lector, primera, ultima, ruta_destino):
    """Guarda las páginas primera..ultima (numeradas desde 1) en un PDF nuevo."""
    escritor = PdfWriter()
    for indice in range(primera - 1, ultima):
        escritor.add_page(lector.pages[indice])
    with open(ruta_destino, "wb") as salida:
        escritor.write(salida)


def _clasificar(dest_id, estado_dest, ambiguo, nombres, lote_id, num, ultima=None):
    """Devuelve (estado_pagina, nombre_base_del_archivo)."""
    if dest_id is None:
        if ultima is not None and ultima != num:
            return "SIN_MATCH", f"SIN_MATCH_lote{lote_id}_paginas_{num}-{ultima}"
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
    con, lote_id, num, num_paginas, dest_id, puntaje, estado_pag, archivo, texto_norm
):
    _borrar_error_previo(con, lote_id, num)
    con.execute(
        "INSERT INTO paginas (lote_id, num_pagina, num_paginas, destinatario_id,"
        " puntaje, estado, archivo, texto_ocr) VALUES (?,?,?,?,?,?,?,?)",
        (lote_id, num, num_paginas, dest_id, puntaje, estado_pag, archivo, texto_norm),
    )
    if estado_pag in ("OK", "REVISAR"):
        con.execute(
            "UPDATE destinatarios SET estado='Procesado', archivo=?, lote_id=? WHERE id=?",
            (archivo, lote_id, dest_id),
        )
    con.commit()  # <- guardado carta por carta


def _registrar_error(con, lote_id, num, num_paginas, error):
    con.rollback()
    _borrar_error_previo(con, lote_id, num)
    con.execute(
        "INSERT INTO paginas (lote_id, num_pagina, num_paginas, estado, texto_ocr)"
        " VALUES (?, ?, ?, 'ERROR', ?)",
        (lote_id, num, num_paginas, str(error)),
    )
    con.commit()


def _log_carta(log, prefijo, estado_pag, puntaje, archivo, texto_norm):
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


def _prefijo(indice, total_cartas, primera, ultima, total_paginas, paginas_por_carta):
    if paginas_por_carta == 1:
        return f"[{primera}/{total_paginas}]"
    paginas = f"pág. {primera}" if primera == ultima else f"págs. {primera}-{ultima}"
    return f"[Carta {indice}/{total_cartas} · {paginas}]"


def _procesar_carta(
    con, texto_ocr, lector, primera, ultima, prefijo, lote_id, maestra, carpeta_salida, log
):
    """Cruce del texto ya leído + escritura del PDF + registro en BD. Devuelve el estado."""
    nombres, normalizados, estados = maestra

    texto_norm = normalizar_texto(texto_ocr)
    candidatos = [(i, normalizados[i], estados[i]) for i in normalizados]
    dest_id, estado_dest, puntaje, ambiguo = buscar_destinatario(
        texto_norm, candidatos
    )

    estado_pag, base = _clasificar(dest_id, estado_dest, ambiguo, nombres, lote_id,
                                   primera, ultima)
    ruta = ruta_disponible(carpeta_salida, base)
    _escribir_carta(lector, primera, ultima, ruta)
    archivo = os.path.basename(ruta)

    _guardar_resultado(
        con, lote_id, primera, ultima - primera + 1, dest_id, puntaje, estado_pag,
        archivo, texto_norm,
    )
    if estado_pag in ("OK", "REVISAR"):
        estados[dest_id] = "Procesado"

    _log_carta(log, prefijo, estado_pag, puntaje, archivo, texto_norm)
    return estado_pag


def _log_resumen(log, resumen):
    seg = resumen["segundos"]
    log("\n" + "=" * 50)
    log("¡LOTE FINALIZADO!" if not resumen["cancelado"] else "LOTE INTERRUMPIDO")
    log(f"📄 Páginas del PDF: {resumen['total_paginas']}")
    if resumen["paginas_por_carta"] > 1:
        log(f"✉️ Cartas de {resumen['paginas_por_carta']} páginas: {resumen['total_cartas']}")
    log(f"✅ OK: {resumen['OK']}")
    log(f"🔎 Para REVISAR (empate): {resumen['REVISAR']}")
    log(f"♻️ Duplicados para revisar: {resumen['DUPLICADO_REVISAR']}")
    log(f"⚠️ Sin coincidencia: {resumen['SIN_MATCH']}")
    log(f"❌ Con error: {resumen['ERROR']}")
    log(f"👥 Destinatarios aún pendientes: {resumen['pendientes_despues']}")
    log(f"⏱️ Tiempo de esta ejecución: {int(seg // 60)} min {int(seg % 60)} s")
    if resumen["posible_desalineado"]:
        log("⚠️ Hubo varias cartas seguidas sin coincidencia: revisa que todas las cartas"
            f" tengan {resumen['paginas_por_carta']} páginas, y la carta anterior a la primera"
            " sin coincidencia.")
    log("=" * 50)


def _recorrer(bloques, previas, lecturas, adelantar, detener, progreso, total, paginas_por_carta,
              con, lector, lote_id, maestra, carpeta_salida, cont, log):
    """
    Registra las cartas EN ORDEN, tomando el texto de su OCR ya adelantado (`lecturas`).
    Actualiza `cont` y devuelve (cancelado, posible_desalineado).
    """
    errores_seguidos = 0
    sin_match_seguidos = 0
    posible_desalineado = False
    for indice, (primera, ultima) in enumerate(bloques, 1):
        if detener is not None and detener.is_set():
            log("\n[CANCELADO] Proceso detenido por el usuario.")
            return True, posible_desalineado

        if primera in previas and previas[primera] != "ERROR":
            if progreso is not None:
                progreso(ultima, total)
            continue

        prefijo = _prefijo(indice, len(bloques), primera, ultima, total, paginas_por_carta)
        lectura = lecturas.pop(primera)
        adelantar()  # mientras se registra esta carta, se empieza a leer otra
        try:
            estado_pag = _procesar_carta(
                con, lectura.result(), lector, primera, ultima, prefijo, lote_id,
                maestra, carpeta_salida, log,
            )
            cont[estado_pag] += 1
            errores_seguidos = 0
            sin_match_seguidos = sin_match_seguidos + 1 if estado_pag == "SIN_MATCH" else 0
            if paginas_por_carta > 1 and sin_match_seguidos == AVISO_SIN_MATCH_SEGUIDOS:
                posible_desalineado = True
                log(
                    f"[AVISO] {AVISO_SIN_MATCH_SEGUIDOS} cartas seguidas sin coincidencia."
                    f" Si a alguna carta le falta o le sobra una página, las siguientes"
                    f" quedan corridas: revisa que todas tengan {paginas_por_carta} páginas."
                    " Revisa también la carta ANTERIOR a la primera sin coincidencia: puede"
                    " haber quedado con una página de otra persona."
                )
        except Exception as e:
            _registrar_error(con, lote_id, primera, ultima - primera + 1, e)
            cont["ERROR"] += 1
            log(f"{prefijo} ERROR procesando: {e}")
            errores_seguidos += 1
            if errores_seguidos >= MAX_ERRORES_SEGUIDOS:
                log(
                    f"\n[DETENIDO] {MAX_ERRORES_SEGUIDOS} errores seguidos. Revisa que Tesseract"
                    " y Poppler estén instalados y que el PDF sea legible. Al corregirlo, vuelve"
                    " a procesar el mismo PDF: continuará donde quedó."
                )
                return True, posible_desalineado

        if progreso is not None:
            progreso(ultima, total)
    return False, posible_desalineado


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
    paginas_por_carta=1,
):
    """
    Procesa un PDF de cartas contra la lista maestra guardada en la BD.

    - Cada carta son `paginas_por_carta` páginas consecutivas (1 a MAX_PAGINAS_POR_CARTA).
      Si el total no es múltiplo, la última carta queda con las páginas que sobran y se avisa.
    - Si el mismo PDF (por huella SHA-256) ya se procesó por completo, no hace nada.
    - Si quedó a medias (corte de luz, cancelado) o con cartas en ERROR, REANUDA el mismo
      lote: salta las cartas ya hechas y reintenta las que dieron ERROR. Debe usarse la
      misma cantidad de páginas por carta; si no, no se procesa.
    - Commit tras CADA carta.

    Estados: OK, REVISAR (ambiguo), DUPLICADO_REVISAR, SIN_MATCH, ERROR.
    Devuelve un dict con el resumen de esta ejecución; {'ya_procesado': True, ...} si el
    PDF ya estaba completo; {'otra_longitud': n, ...} si ya se procesó con otra longitud;
    o None si no se pudo hacer nada (por ejemplo, lista vacía).
    """
    validar_paginas_por_carta(paginas_por_carta)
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
        bloques = bloques_de_cartas(total, paginas_por_carta)
        lote = _abrir_lote(con, pdf_path, calcular_hash(pdf_path), total, paginas_por_carta, log)
        if isinstance(lote, dict):  # ya procesado u otra longitud: se avisa a la interfaz
            return {**lote, "total_paginas": total}
        lote_id, previas, duracion_previa = lote

        pendientes_antes = sum(1 for e in maestra[2].values() if e == "Pendiente")
        detalle = ("" if paginas_por_carta == 1 else
                   f" ({len(bloques)} cartas de {paginas_por_carta} páginas)")
        log(
            f"\nLote {lote_id}: {total} páginas{detalle} en '{pdf_path}'."
            f" Destinatarios pendientes: {pendientes_antes}\n"
        )
        sobrantes = total % paginas_por_carta
        if sobrantes:
            log(
                f"[AVISO] {total} páginas no se reparten en cartas de {paginas_por_carta}:"
                f" la última carta (págs. {bloques[-1][0]}-{bloques[-1][1]}) tiene solo"
                f" {sobrantes} página(s). Revisa que no falte ni sobre ninguna hoja.\n"
            )

        cont = dict.fromkeys(ESTADOS_PAGINA, 0)

        # OCR adelantado: hasta 2×OCR_PROCESOS cartas leyéndose o leídas, a la espera de su turno.
        pendientes = iter([b for b in bloques if not (b[0] in previas and previas[b[0]] != "ERROR")])
        lecturas = {}  # primera página -> Future con el texto del OCR
        procesos = OCR_PROCESOS
        if procesos > 1:
            # Tesseract casi no gana con varios hilos por imagen; con varias imágenes a la vez,
            # limitarlo a 1 evita que compitan entre sí.
            os.environ.setdefault("OMP_THREAD_LIMIT", "1")
            log(f"OCR en paralelo: {procesos} cartas a la vez.\n")
        ejecutor = ThreadPoolExecutor(max_workers=procesos, thread_name_prefix="ocr")

        def adelantar():
            while len(lecturas) < 2 * procesos:
                siguiente = next(pendientes, None)
                if siguiente is None:
                    return
                lecturas[siguiente[0]] = ejecutor.submit(ocr_pagina, pdf_path, siguiente[0])

        try:
            adelantar()
            cancelado, posible_desalineado = _recorrer(
                bloques, previas, lecturas, adelantar, detener, progreso, total, paginas_por_carta,
                con, lector, lote_id, maestra, carpeta_salida, cont, log,
            )
        finally:
            ejecutor.shutdown(wait=True, cancel_futures=True)  # al cancelar, no sigue leyendo

        segundos = time.time() - inicio
        con.execute(
            "UPDATE lotes SET estado=?, duracion_seg=? WHERE id=?",
            ("CANCELADO" if cancelado else "COMPLETO", duracion_previa + segundos, lote_id),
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
        "total_cartas": len(bloques),
        "paginas_por_carta": paginas_por_carta,
        "paginas_sobrantes": sobrantes,
        "posible_desalineado": posible_desalineado,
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
    paginas_por_carta=1,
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
                ruta_db, carpeta_salida, log, progreso, detener, paginas_por_carta,
            )
            if r and not r.get("ya_procesado") and not r.get("otra_longitud"):
                resumenes.append(r)
        except Exception as e:
            log(f"[ERROR] No se pudo procesar '{nombre}': {e}")
    return resumenes
