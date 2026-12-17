# -*- coding: utf-8 -*-
"""
================================================================================
UTILIDADES COMPARTIDAS DE LECTURA Y NORMALIZACIÓN DE LIBROS DIARIOS (RA-01)
Cliente: Verum Auditores S.L. | Desarrollado por: SeviAI (Rocío Cano)
================================================================================
POR QUÉ EXISTE ESTE MÓDULO:
En auditoría cada cliente exporta su Libro Diario desde un ERP distinto
(Navision, Sage, A3, Contasol, SAP...) e incluso el mismo cliente cambia el
orden o el nombre de las columnas de un año a otro (como ocurrió en Adymar).

Este módulo:
1. Acepta archivos Excel directamente desde memoria (bytes) o desde disco.
2. Detecta automáticamente la fila de cabeceras (por si el ERP mete títulos en
   las filas 1-5 antes de la tabla real) y mapea cada columna por semántica.
3. Soporta tanto diarios con columnas separadas (Debe / Haber) como diarios con
   una única columna de Importe con signo.
4. Detecta automáticamente el ejercicio (año mayoritario) de cada diario para
   que el auditor NO tenga que preocuparse por el orden o el nombre del archivo.
================================================================================
"""

import io
import os
import datetime
from collections import Counter
import openpyxl


def _normalizar_numero(valor):
    """Convierte cualquier representación numérica (float, int, string español/inglés) a float."""
    if valor is None or valor == "":
        return 0.0
    if isinstance(valor, (int, float)):
        return float(valor)
    txt = str(valor).strip().replace("€", "").replace(" ", "")
    if not txt:
        return 0.0
    try:
        # Formato español con miles en punto y decimal en coma: 1.234,56
        if "," in txt and "." in txt:
            if txt.rfind(",") > txt.rfind("."):
                txt = txt.replace(".", "").replace(",", ".")
            else:
                txt = txt.replace(",", "")
        elif "," in txt:
            txt = txt.replace(",", ".")
        return float(txt)
    except Exception:
        return 0.0


def _parsear_fecha(valor):
    """Convierte distintos formatos de fecha de Excel o texto a datetime.date."""
    if isinstance(valor, datetime.datetime):
        return valor.date()
    if isinstance(valor, datetime.date):
        return valor
    if valor is None:
        return None
    s = str(valor).strip()
    if not s:
        return None
    for fmt in ("%Y-%m-%d", "%d/%m/%Y", "%d-%m-%Y", "%Y/%m/%d", "%d.%m.%Y"):
        try:
            return datetime.datetime.strptime(s[:10], fmt).date()
        except Exception:
            continue
    return None


def _detectar_mapa_columnas(cabeceras):
    """
    Mapea las columnas del Libro Diario buscando coincidencias semánticas en
    español e inglés para funcionar con cualquier ERP de los clientes de Verum.
    Soporta también exportaciones 'DIARIO GENERAL' con columnas (Asiento,
    Comentario, Descripción, Cuenta, Debe, Haber) y filas intercaladas 'Fecha: ...'.
    """
    mapa = {}
    tiene_comentario = any("comentario" in str(raw or "").strip().lower() for raw in cabeceras)
    for idx, raw in enumerate(cabeceras):
        hl = str(raw or "").strip().lower()
        if not hl:
            continue
        if "fecha" in hl or hl == "date":
            if "fecha" not in mapa:
                mapa["fecha"] = idx
        elif "asiento" in hl or "entry" in hl or "nº as" in hl:
            if "asiento" not in mapa:
                mapa["asiento"] = idx
        elif any(w in hl for w in ("nombre", "título", "titulo", "denominaci")) or (
            "descripci" in hl and (any(c in hl for c in ("cuenta", "subcuenta", "cta")) or tiene_comentario)
        ):
            if "nom" not in mapa:
                mapa["nom"] = idx
        elif "comentario" in hl or "descripci" in hl or "concepto" in hl or "glosa" in hl or "detalle" in hl:
            if "desc" not in mapa:
                mapa["desc"] = idx
        elif "documento" in hl or "referencia" in hl or "factura" in hl or "doc" == hl:
            if "doc" not in mapa:
                mapa["doc"] = idx
        elif ("cuenta" in hl or "subcuenta" in hl or "account" in hl) and not any(
            w in hl for w in ("nombre", "descrip", "titulo", "título", "denominac")
        ):
            if "cta" not in mapa:
                mapa["cta"] = idx
        elif "debe" in hl or "cargo" in hl or "debit" in hl:
            if "debe" not in mapa:
                mapa["debe"] = idx
        elif "haber" in hl or "abono" in hl or "credit" in hl:
            if "haber" not in mapa:
                mapa["haber"] = idx
        elif ("importe" in hl or "saldo" in hl or "amount" in hl) and "debe" not in hl and "haber" not in hl:
            if "importe" not in mapa:
                mapa["importe"] = idx
    return mapa


def _extraer_fecha_cabecera_bloque(fila):
    """Detecta filas separadoras tipo 'Fecha: 01/10/2025' en diarios sin columna Fecha."""
    for v in fila[:4]:
        if v is None:
            continue
        s = str(v).strip()
        if not s:
            continue
        sl = s.lower()
        if sl.startswith("fecha"):
            # Extraemos la fecha tras 'Fecha:' o 'Fecha '
            resto = s.split(":", 1)[1].strip() if ":" in s else s[5:].strip()
            dt = _parsear_fecha(resto)
            if dt is not None:
                return dt
    return None


def cargar_diario_desde_fuente(fuente, nombre_archivo="diario.xlsx"):
    """
    Lee un Libro Diario Excel desde ruta de archivo (str) o desde bytes (bytes/BytesIO).
    Retorna:
      - apuntes: lista de diccionarios normalizados con fila exacta de origen.
      - meta: metadatos de calidad, equilibrio, fechas y ejercicio detectado automáticamente.
    """
    if isinstance(fuente, (bytes, bytearray)):
        stream = io.BytesIO(fuente)
        wb = openpyxl.load_workbook(stream, read_only=True, data_only=True)
    else:
        nombre_archivo = os.path.basename(str(fuente))
        wb = openpyxl.load_workbook(fuente, read_only=True, data_only=True)

    nombre_hoja = wb.sheetnames[0]
    ws = wb[nombre_hoja]
    it = ws.iter_rows(values_only=True)

    # Buscamos la fila real de cabeceras entre las primeras 15 filas (por si el ERP añade logo/título arriba)
    cabeceras = []
    mapa = {}
    fila_header = 1
    for idx_fila in range(1, 16):
        try:
            fila_raw = next(it)
        except StopIteration:
            break
        candidato = [str(c or "").strip() for c in fila_raw]
        mapa_cand = _detectar_mapa_columnas(candidato)
        tiene_importes = ("debe" in mapa_cand and "haber" in mapa_cand) or ("importe" in mapa_cand)
        if "cta" in mapa_cand and tiene_importes:
            cabeceras = candidato
            mapa = mapa_cand
            fila_header = idx_fila
            break

    if not mapa or "cta" not in mapa:
        wb.close()
        raise ValueError(
            f"No se pudieron identificar las columnas mínimas (Cuenta y Debe/Haber) en '{nombre_archivo}'. "
            f"Revise que la primera pestaña contenga el Libro Diario."
        )

    apuntes = []
    anios_counter = Counter()
    lineas_vacias = 0
    ambos_debe_haber = 0
    importes_negativos = 0
    tiene_asiento = "asiento" in mapa
    tiene_doc = "doc" in mapa
    tiene_desc = "desc" in mapa
    tiene_nom = "nom" in mapa
    tiene_fecha = "fecha" in mapa
    fecha_bloque = None

    for fila_excel, r in enumerate(it, start=fila_header + 1):
        if not r or all(v is None or str(v).strip() == "" for v in r):
            lineas_vacias += 1
            continue

        # En Diarios Generales sin columna Fecha, las fechas vienen en filas separadoras 'Fecha: DD/MM/YYYY'
        if not tiene_fecha:
            dt_blk = _extraer_fecha_cabecera_bloque(r)
            if dt_blk is not None:
                fecha_bloque = dt_blk
                continue

        cta_idx = mapa["cta"]
        if cta_idx >= len(r) or r[cta_idx] is None or str(r[cta_idx]).strip() == "":
            lineas_vacias += 1
            continue

        cta_val = r[cta_idx]
        if isinstance(cta_val, float) and cta_val.is_integer():
            cta = str(int(cta_val))
        else:
            cta = str(cta_val).strip()

        # Ignoramos posibles filas de totales al final del diario
        if not cta or not cta[0].isdigit():
            continue

        nom = str(r[mapa["nom"]] or "").strip().strip("\t") if (tiene_nom and mapa["nom"] < len(r)) else ""
        desc = str(r[mapa["desc"]] or "").strip().strip("\t") if (tiene_desc and mapa["desc"] < len(r)) else ""
        doc = str(r[mapa["doc"]] or "").strip() if (tiene_doc and mapa["doc"] < len(r)) else ""

        if tiene_asiento and mapa["asiento"] < len(r):
            as_raw = r[mapa["asiento"]]
            if isinstance(as_raw, (int, float)) and float(as_raw).is_integer():
                asiento = int(as_raw)
            else:
                asiento = str(as_raw or "").strip()
        else:
            asiento = fila_excel

        fecha = _parsear_fecha(r[mapa["fecha"]]) if (tiene_fecha and mapa["fecha"] < len(r)) else fecha_bloque
        if fecha:
            anios_counter[fecha.year] += 1

        if "debe" in mapa and "haber" in mapa:
            debe = round(_normalizar_numero(r[mapa["debe"]] if mapa["debe"] < len(r) else 0.0), 2)
            haber = round(_normalizar_numero(r[mapa["haber"]] if mapa["haber"] < len(r) else 0.0), 2)
        else:
            imp = round(_normalizar_numero(r[mapa["importe"]] if mapa["importe"] < len(r) else 0.0), 2)
            debe = imp if imp >= 0 else 0.0
            haber = abs(imp) if imp < 0 else 0.0

        if abs(debe) > 0.001 and abs(haber) > 0.001:
            ambos_debe_haber += 1
        if debe < -0.001 or haber < -0.001:
            importes_negativos += 1

        es_apertura = (
            (str(asiento).strip() == "1" and (fecha is None or fecha.day == 1))
            or ("apertura" in desc.lower())
        )

        apuntes.append({
            "archivo": nombre_archivo,
            "hoja": nombre_hoja,
            "fila": fila_excel,
            "fecha": fecha,
            "mes": fecha.month if fecha else 1,
            "asiento": asiento,
            "doc": doc,
            "desc": desc,
            "cta": cta,
            "nom": nom,
            "debe": debe,
            "haber": haber,
            "neto": round(debe - haber, 2),
            "es_apertura": es_apertura,
        })

    wb.close()

    if not apuntes:
        raise ValueError(f"El archivo '{nombre_archivo}' no contiene apuntes contables válidos.")

    fechas_validas = [x["fecha"] for x in apuntes if x["fecha"] is not None]
    fecha_min = min(fechas_validas) if fechas_validas else datetime.date(datetime.date.today().year, 1, 1)
    fecha_max = max(fechas_validas) if fechas_validas else datetime.date(datetime.date.today().year, 12, 31)
    es_partido = (fecha_min.year != fecha_max.year) or not (fecha_min.month == 1 and fecha_max.month == 12)
    # En ejercicios partidos (ej. 01/10/2025 a 30/09/2026) el ejercicio contable es el año de cierre (2026)
    anio_detectado = fecha_max.year if fechas_validas else (
        anios_counter.most_common(1)[0][0] if anios_counter else datetime.date.today().year
    )
    fechas_fuera_rango = sum(1 for f in fechas_validas if f < fecha_min or f > fecha_max)

    # Rellenamos año real de cada apunte y fecha por defecto si algún apunte vino sin fecha
    for x in apuntes:
        if x["fecha"] is None:
            x["fecha"] = fecha_min
            x["mes"] = fecha_min.month
        x["anio"] = x["fecha"].year

    meta = {
        "archivo": nombre_archivo,
        "hoja": nombre_hoja,
        "anio": anio_detectado,
        "es_partido": es_partido,
        "cabeceras": cabeceras,
        "total_lineas": len(apuntes),
        "lineas_vacias": lineas_vacias,
        "ambos_debe_haber": ambos_debe_haber,
        "importes_negativos": importes_negativos,
        "fechas_fuera_rango": fechas_fuera_rango,
        "total_debe": round(sum(x["debe"] for x in apuntes), 2),
        "total_haber": round(sum(x["haber"] for x in apuntes), 2),
        "fecha_min": fecha_min,
        "fecha_max": fecha_max,
    }
    return apuntes, meta
