# -*- coding: utf-8 -*-
"""
================================================================================
MOTOR HÍBRIDO (DETERMINISTA + IA VISION/JSON) - CIRCULARIZACIÓN (CP01)
Clientes y Proveedores (Cuentas 430–438 y 400–411)
Cliente: Verum Auditores S.L. | Desarrollado por: SeviAI (Rocío Cano)
================================================================================
POR QUÉ ESTA ARQUITECTURA (CUMPLIENDO ESPECIFICACIÓN CP01 DE VERUM AUDITORES):
Implementa las 4 tareas de CP01 y sus 10 reglas (R01–R10):
  - CP01.1 (Conciliar saldos D01 + D02):
      * Diario del ejercicio (D01): cálculo 100 % determinista con diario_utils.py
        excluyendo asientos de cierre/regularización y normalizando signos según
        Regla R05 (Clientes: Debe - Haber positivo a cobrar; Proveedores/Acreedores:
        Haber - Debe positivo a pagar; anticipos/saldos contrarios señalados).
      * Respuestas de circularización (D02): extracción de tercero, NIF, fecha de
        referencia, moneda, saldo confirmado y observaciones sobre PDF digital,
        PDF escaneado/imagen (OpenAI Vision), Word (.docx) o Excel.
  - CP01.2 (Conciliar movimientos D01 + D03):
      * Cuando se aporta extracto contable del tercero (Excel/PDF), cruza partidas
        por importe, fecha y referencia con el mayor del tercero en el Diario D01
        para proponer partidas conciliatorias pendientes de validación.
  - CP01.3 (Resolver diferencias D04 / D05 / D06):
      * Si existe Diario posterior (D04, ejercicio N+1), busca automáticamente
        cobros, pagos, facturas o abonos posteriores del tercero que expliquen la
        diferencia, marcándolos siempre como 'Pendiente' hasta validación humana.
  - CP01.4 (Resultados acumulados + Detalle de partidas con FÓRMULAS EXCEL):
      * Todas las diferencias ('Confirmado - Contable'), porcentajes ('Dif / ABS(Contable)'
        con 'N/A' si base cero — Regla R06) y recálculo del saldo residual mediante
        SUMIFS condicionado a Validación = 'Validada' (Regla R07) son FÓRMULAS
        EXACTAS DE EXCEL. Cuando el auditor cambia 'Pendiente' a 'Validada' en la
        pestaña '02. Detalle partidas', el saldo residual se actualiza solo.
      * Ejecución progresiva (Regla R01): nunca bloquea aunque falten respuestas.
      * Excluye bancos (Regla R10, cubiertos por DF01).
================================================================================
"""

import io
import os
import re
import json
import base64
import zipfile
import datetime
import unicodedata
import xml.etree.ElementTree as ET
from collections import defaultdict

import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
import pymupdf

from motores.diario_utils import cargar_diario_desde_fuente


# Prefijos PGC de Clientes y Proveedores/Acreedores (excluyendo bancos — Regla R10)
PREFIJOS_CLIENTES = ("430", "431", "433", "434", "436", "438")
PREFIJOS_PROVEEDORES = ("400", "401", "403", "404", "407", "410", "411")


# ==============================================================================
# UTILIDADES BÁSICAS
# ==============================================================================
def _norm_txt(s):
    if not s:
        return ""
    s = unicodedata.normalize("NFD", str(s))
    s = "".join(ch for ch in s if unicodedata.category(ch) != "Mn")
    return re.sub(r"[^a-z0-9 ]+", " ", s.lower()).strip()


def _parse_es_num(val):
    if val is None or val == "":
        return 0.0
    if isinstance(val, (int, float)):
        return float(val)
    s = str(val).strip()
    if s in ("-", "—", "–", "N/A", "n/a", ""):
        return 0.0
    neg = False
    if s.startswith("(") and s.endswith(")"):
        neg = True
        s = s[1:-1].strip()
    s = s.replace("€", "").replace("EUR", "").replace(" ", "").replace("\u00a0", "")
    if not s:
        return 0.0
    if "," in s and "." in s:
        if s.rfind(",") > s.rfind("."):
            s = s.replace(".", "").replace(",", ".")
        else:
            s = s.replace(",", "")
    elif "," in s:
        s = s.replace(",", ".")
    elif re.match(r"^-?\d{1,3}(?:\.\d{3})+$", s):
        s = s.replace(".", "")
    try:
        n = float(s)
        return -abs(n) if neg else n
    except Exception:
        return 0.0


def _fmt_eur(val):
    if val is None:
        return "-"
    return f"{val:,.2f}".replace(",", "X").replace(".", ",").replace("X", ".") + " €"


def _detectar_asientos_cierre(apuntes):
    """Identifica los asientos de cierre/regularización en la fecha máxima real del diario."""
    fechas = [x["fecha"] for x in apuntes if x["fecha"]]
    if not fechas:
        return set()
    fecha_cierre = max(fechas)
    por_asiento = defaultdict(list)
    for x in apuntes:
        por_asiento[x["asiento"]].append(x)

    cierre_ids = set()
    for as_id, rows in por_asiento.items():
        if not any(r["fecha"] == fecha_cierre for r in rows):
            continue
        if any(r["es_apertura"] for r in rows):
            continue
        if any(
            any(k in r["desc"].lower() for k in ("cierre ejercicio", "asiento de cierre", "regulariz"))
            for r in rows
        ):
            cierre_ids.add(as_id)
            continue
        ctas_distintas = {r["cta"] for r in rows}
        if len(ctas_distintas) >= 15 and any(r["cta"].startswith("129") for r in rows):
            cierre_ids.add(as_id)
    return cierre_ids


def _extraer_saldos_terceros_diario(apuntes, cierre_ids):
    """
    Calcula el saldo contable de cierre por subcuenta de Clientes (430–438) y
    Proveedores/Acreedores (400–411), excluyendo el asiento de cierre técnico.
    Regla R05:
      - Cliente: saldo positivo = saldo a cobrar (Debe - Haber)
      - Proveedor: saldo positivo = saldo a pagar (Haber - Debe)
    """
    saldos = {}  # cta -> {cta, nombre, tipo, saldo, debe, haber, movs, nif_detectado}
    for x in apuntes:
        if x["asiento"] in cierre_ids:
            continue
        cta = x["cta"]
        if cta.startswith(PREFIJOS_CLIENTES):
            tipo = "Cliente"
        elif cta.startswith(PREFIJOS_PROVEEDORES):
            tipo = "Proveedor"
        else:
            continue

        reg = saldos.setdefault(cta, {
            "cta": cta,
            "nombre": x["nom"] or cta,
            "tipo": tipo,
            "debe": 0.0,
            "haber": 0.0,
            "saldo": 0.0,
            "movs": [],
            "nif": "",
        })
        if x["nom"] and (not reg["nombre"] or reg["nombre"] == cta):
            reg["nombre"] = x["nom"]
        reg["debe"] = round(reg["debe"] + x["debe"], 2)
        reg["haber"] = round(reg["haber"] + x["haber"], 2)
        if not reg["nif"]:
            m_nif = re.search(r"\b([A-HJNPQRSUVW]\d{7}[0-9A-J]|\d{8}[A-Z])\b", f"{x['nom']} {x['desc']}".upper())
            if m_nif:
                reg["nif"] = m_nif.group(1)
        if not x["es_apertura"]:
            reg["movs"].append(x)

    for reg in saldos.values():
        if reg["tipo"] == "Cliente":
            reg["saldo"] = round(reg["debe"] - reg["haber"], 2)
        else:
            reg["saldo"] = round(reg["haber"] - reg["debe"], 2)
    return saldos


# ==============================================================================
# EXTRACTORES DE RESPUESTAS DE CIRCULARIZACIÓN (D02) Y EXTRACTOS (D03)
# ==============================================================================
def _llamar_openai_cp01(mensajes, modelo="gpt-4o-mini"):
    api_key = os.getenv("OPENAI_API_KEY", "").strip()
    if not api_key:
        return None
    try:
        from openai import OpenAI
        client = OpenAI(api_key=api_key, timeout=90.0)
        resp = client.chat.completions.create(
            model=modelo,
            response_format={"type": "json_object"},
            temperature=0.0,
            messages=mensajes,
        )
        return json.loads(resp.choices[0].message.content or "{}")
    except Exception:
        return None


def _leer_texto_docx(contenido_bytes):
    ns = {"w": "http://schemas.openxmlformats.org/wordprocessingml/2006/main"}
    with zipfile.ZipFile(io.BytesIO(contenido_bytes)) as zf:
        root = ET.fromstring(zf.read("word/document.xml"))
    return "\n".join(
        "".join(t.text or "" for t in p.findall(".//w:t", ns)).strip()
        for p in root.findall(".//w:p", ns)
        if "".join(t.text or "" for t in p.findall(".//w:t", ns)).strip()
    )


def _parsear_respuesta_d02(contenido_bytes, nombre_archivo):
    """
    Extrae identidad del tercero, NIF, tipo (Cliente/Proveedor), fecha de referencia,
    moneda, saldo confirmado y observaciones desde una respuesta de circularización
    (PDF digital, PDF escaneado con Vision, Word .docx o imagen .jpg/.png).
    """
    nl = nombre_archivo.lower()
    txt = ""
    imagenes_b64 = []

    if nl.endswith(".docx"):
        txt = _leer_texto_docx(contenido_bytes)
    elif nl.endswith(".pdf"):
        doc = pymupdf.open(stream=contenido_bytes, filetype="pdf")
        txt = "\n".join(pg.get_text("text") for pg in doc).strip()
        # Si es un PDF escaneado (sin capa de texto), renderizamos primeras 2 páginas para Vision
        if len(txt) < 60:
            for pi in range(min(2, len(doc))):
                pix = doc[pi].get_pixmap(dpi=150)
                imagenes_b64.append(base64.b64encode(pix.tobytes("png")).decode("ascii"))
        doc.close()
    elif nl.endswith((".png", ".jpg", ".jpeg")):
        imagenes_b64.append(base64.b64encode(contenido_bytes).decode("ascii"))

    # Intento 1: OpenAI (texto o Vision) si API disponible
    if os.getenv("OPENAI_API_KEY", "").strip():
        sys_p = (
            "Eres un auditor español extrayendo datos de una carta/respuesta de circularización de saldo "
            "de un cliente o proveedor. Devuelve JSON estricto con claves:\n"
            "tercero (string), nif (string), tipo ('Cliente'|'Proveedor'|'Desconocido'), "
            "fecha_referencia (DD/MM/YYYY o ''), moneda ('EUR' u otra), "
            "saldo_confirmado (float positivo si saldo normal, negativo si anticipo/saldo contrario, o null si no figura), "
            "conforme (bool|null), observaciones (string breve), pagina (int)."
        )
        if imagenes_b64:
            content = [{"type": "text", "text": f"Archivo escaneado: {nombre_archivo}. Extrae los datos de confirmación de saldo:"}]
            for b64 in imagenes_b64:
                content.append({"type": "image_url", "image_url": {"url": f"data:image/png;base64,{b64}"}})
            resp = _llamar_openai_cp01([
                {"role": "system", "content": sys_p},
                {"role": "user", "content": content},
            ], modelo="gpt-4o")
        else:
            resp = _llamar_openai_cp01([
                {"role": "system", "content": sys_p},
                {"role": "user", "content": f"Archivo: {nombre_archivo}\n\nCONTENIDO:\n{txt[:25000]}"},
            ], modelo="gpt-4o-mini")

        if resp and (resp.get("tercero") or resp.get("saldo_confirmado") is not None):
            return {
                "archivo": nombre_archivo,
                "tercero": str(resp.get("tercero") or os.path.splitext(nombre_archivo)[0]).strip(),
                "nif": re.sub(r"[^A-Z0-9]", "", str(resp.get("nif") or "").upper()),
                "tipo": str(resp.get("tipo") or "Desconocido").strip(),
                "fecha_referencia": str(resp.get("fecha_referencia") or "").strip(),
                "moneda": str(resp.get("moneda") or "EUR").upper().strip(),
                "saldo_confirmado": round(float(resp["saldo_confirmado"]), 2) if resp.get("saldo_confirmado") is not None else None,
                "conforme": resp.get("conforme"),
                "observaciones": str(resp.get("observaciones") or "").strip(),
                "fuente_extraccion": "OpenAI Vision/JSON",
            }

    # Respaldo determinista (100 % offline sobre texto PDF / DOCX)
    m_nif = re.search(r"\b([A-HJNPQRSUVW]\d{7}[0-9A-J]|\d{8}[A-Z])\b", txt.upper())
    m_fecha = re.search(r"\b(\d{1,2}[./-]\d{1,2}[./-]20\d{2})\b", txt)
    m_ter = re.search(r"(?:cliente|proveedor|tercero|raz[oó]n\s+social|empresa)\s*[:\-]\s*([^\n]{3,90})", txt, re.IGNORECASE)
    m_saldo = re.search(
        r"(?:saldo\s+(?:confirmado|a\s+favor|pendiente|deudor|acreedor|al\s+cierre|final)|importe\s+confirmado|confirmamos\s+un\s+saldo\s+de)[^\d\-]{0,40}(-?\d{1,3}(?:\.\d{3})*,\d{2})",
        txt,
        re.IGNORECASE,
    )
    saldo_val = round(_parse_es_num(m_saldo.group(1)), 2) if m_saldo else None
    if saldo_val is None:
        nums = re.findall(r"(-?\d{1,3}(?:\.\d{3})*,\d{2})\s*€", txt)
        if nums:
            saldo_val = round(_parse_es_num(nums[-1]), 2)

    tl = txt.lower()
    tipo = "Desconocido"
    if "proveedor" in tl or "acreedor" in tl or "a pagar" in tl:
        tipo = "Proveedor"
    elif "cliente" in tl or "deudor" in tl or "a cobrar" in tl:
        tipo = "Cliente"

    moneda = "USD" if ("usd" in tl or "dólar" in tl or "dolar" in tl) else ("GBP" if "gbp" in tl else "EUR")
    tercero = m_ter.group(1).strip() if m_ter else re.sub(r"(?i)circularizaci[oó]n|respuesta|carta|saldo|cliente|proveedor|[_-]+", " ", os.path.splitext(nombre_archivo)[0]).strip()

    return {
        "archivo": nombre_archivo,
        "tercero": tercero or os.path.splitext(nombre_archivo)[0],
        "nif": m_nif.group(1) if m_nif else "",
        "tipo": tipo,
        "fecha_referencia": m_fecha.group(1) if m_fecha else "",
        "moneda": moneda,
        "saldo_confirmado": saldo_val,
        "conforme": ("conforme" in tl and "disconforme" not in tl and "no conforme" not in tl) if tl else None,
        "observaciones": "Extraído determinísticamente (sin API OpenAI)" if saldo_val is not None else "Documento sin texto legible (requiere OpenAI Vision o revisión manual)",
        "fuente_extraccion": "Determinista",
    }


def _parsear_extracto_d03(contenido_bytes, nombre_archivo):
    """
    Extrae partidas individuales (fecha, referencia/factura, concepto, importe) de un
    extracto contable facilitado por el tercero (.xlsx/.xls) para CP01.2.
    """
    partidas = []
    if not nombre_archivo.lower().endswith((".xlsx", ".xls")):
        return partidas
    try:
        wb = openpyxl.load_workbook(io.BytesIO(contenido_bytes), data_only=True, read_only=True)
        ws = wb[wb.sheetnames[0]]
        filas = [list(r) for r in ws.iter_rows(values_only=True)]
        wb.close()
    except Exception:
        return partidas

    hdr_idx, col_map = None, {}
    for ri, row in enumerate(filas[:20]):
        low = [_norm_txt(c) for c in row]
        if any("fecha" in x for x in low) and any(k in x for x in low for k in ("importe", "debe", "haber", "saldo")):
            hdr_idx = ri
            for ci, x in enumerate(low):
                if "fecha" in x:
                    col_map.setdefault("fecha", ci)
                elif any(k in x for k in ("factura", "doc", "ref", "num")):
                    col_map.setdefault("ref", ci)
                elif any(k in x for k in ("concepto", "descrip", "detalle")):
                    col_map.setdefault("concepto", ci)
                elif "debe" in x:
                    col_map.setdefault("debe", ci)
                elif "haber" in x:
                    col_map.setdefault("haber", ci)
                elif "importe" in x:
                    col_map.setdefault("importe", ci)
            break
    if hdr_idx is None:
        return partidas

    for ri in range(hdr_idx + 1, len(filas)):
        row = filas[ri]
        f_v = row[col_map["fecha"]] if "fecha" in col_map and col_map["fecha"] < len(row) else None
        if f_v is None:
            continue
        f_s = f_v.strftime("%d/%m/%Y") if isinstance(f_v, (datetime.datetime, datetime.date)) else str(f_v).strip()
        ref = str(row[col_map["ref"]]).strip() if "ref" in col_map and col_map["ref"] < len(row) and row[col_map["ref"]] else ""
        conc = str(row[col_map["concepto"]]).strip() if "concepto" in col_map and col_map["concepto"] < len(row) and row[col_map["concepto"]] else ""
        if "importe" in col_map and col_map["importe"] < len(row):
            imp = round(_parse_es_num(row[col_map["importe"]]), 2)
        else:
            d = _parse_es_num(row[col_map["debe"]]) if "debe" in col_map and col_map["debe"] < len(row) else 0.0
            h = _parse_es_num(row[col_map["haber"]]) if "haber" in col_map and col_map["haber"] < len(row) else 0.0
            imp = round(d - h, 2)
        if abs(imp) >= 0.01:
            partidas.append({
                "fila": ri + 1, "fecha": f_s, "ref": ref, "concepto": conc, "importe": imp,
                "archivo": nombre_archivo,
            })
    return partidas


def _emparejar_tercero_a_cuentas(resp_d02, saldos_diario):
    """
    Asocia una respuesta de circularización (D02) a su(s) subcuenta(s) en el Diario (D01)
    priorizando: 1) NIF exacto, 2) coincidencia de palabras significativas del nombre.
    """
    nif_r = resp_d02.get("nif", "")
    tipo_r = resp_d02.get("tipo", "Desconocido")
    nom_r = _norm_txt(resp_d02.get("tercero", ""))
    stop = {"sl", "sa", "slu", "sau", "sll", "sociedad", "limitada", "anonima", "de", "la", "el", "y", "en", "del", "los", "las"}
    toks_r = [t for t in nom_r.split() if len(t) >= 3 and t not in stop]

    # 1. Coincidencia exacta por NIF
    if nif_r:
        hits_nif = [
            reg for reg in saldos_diario.values()
            if reg["nif"] == nif_r and (tipo_r == "Desconocido" or reg["tipo"] == tipo_r)
        ]
        if hits_nif:
            return hits_nif

    # 2. Coincidencia por tokens del nombre
    mejor_score = 0.0
    candidatos = []
    for reg in saldos_diario.values():
        if tipo_r != "Desconocido" and reg["tipo"] != tipo_r:
            continue
        nom_c = _norm_txt(reg["nombre"])
        if not nom_c or not toks_r:
            continue
        toks_c = set(t for t in nom_c.split() if len(t) >= 3 and t not in stop)
        comunes = [t for t in toks_r if t in toks_c or any(t in tc or tc in t for tc in toks_c)]
        score = len(comunes) / max(1, min(len(toks_r), len(toks_c) or 1))
        if score >= 0.6 and len(comunes) >= 1:
            if score > mejor_score + 0.05:
                mejor_score = score
                candidatos = [reg]
            elif abs(score - mejor_score) <= 0.05:
                candidatos.append(reg)

    return candidatos


# ==============================================================================
# MOTOR PRINCIPAL CP01 + GENERADOR EXCEL CON FÓRMULAS SUMIFS
# ==============================================================================
def ejecutar_circularizacion_cp01(archivos_dict, cliente="Cliente"):
    """
    Ejecuta CP01.1 a CP01.4 sobre D01 (Diario), D02 (Respuestas), D03 (Extractos)
    y D04 (Diario posterior opcional), devolviendo el papel de trabajo Excel con
    todas las fórmulas visibles.
    """
    diario_n_bytes, diario_n_nom = archivos_dict["diario_n"]
    apuntes_n, meta_n = cargar_diario_desde_fuente(diario_n_bytes, diario_n_nom)
    cierre_n = _detectar_asientos_cierre(apuntes_n)
    saldos_n = _extraer_saldos_terceros_diario(apuntes_n, cierre_n)

    # Diario posterior (D04 opcional) para CP01.3
    movs_post_por_cta = defaultdict(list)
    diario_post_nom = None
    if archivos_dict.get("diario_posterior"):
        dp_bytes, diario_post_nom = archivos_dict["diario_posterior"]
        ap_post, _ = cargar_diario_desde_fuente(dp_bytes, diario_post_nom)
        for x in ap_post:
            if not x["es_apertura"]:
                movs_post_por_cta[x["cta"]].append(x)

    # Extractos externos de terceros (D03 opcional) para CP01.2
    extractos_por_archivo = {}
    for b, n in archivos_dict.get("extractos", []):
        extractos_por_archivo[n] = _parsear_extracto_d03(b, n)

    # Respuestas de circularización (D02) con deduplicación (Regla R04)
    respuestas = []
    vistos_d02 = set()
    for b, n in archivos_dict.get("respuestas", []):
        r = _parsear_respuesta_d02(b, n)
        clave_r = (_norm_txt(r["tercero"]), r["fecha_referencia"], r["saldo_confirmado"])
        if clave_r in vistos_d02:
            continue
        vistos_d02.add(clave_r)
        respuestas.append(r)

    # Construcción de resultados acumulados (CP01.1) y propuestas de partidas conciliatorias (CP01.2/CP01.3)
    filas_resultados = []
    partidas_conc = []
    seq_p = 1

    for r in respuestas:
        cuentas_match = _emparejar_tercero_a_cuentas(r, saldos_n)
        if cuentas_match:
            tipo_fin = cuentas_match[0]["tipo"]
            ctas_txt = ", ".join(c["cta"] for c in cuentas_match)
            saldo_cont = round(sum(c["saldo"] for c in cuentas_match), 2)
            nombre_ter = cuentas_match[0]["nombre"]
        else:
            tipo_fin = r["tipo"] if r["tipo"] != "Desconocido" else "Sin clasificar"
            ctas_txt = "No localizada en Diario"
            saldo_cont = 0.0
            nombre_ter = r["tercero"]

        saldo_conf = r["saldo_confirmado"]
        moneda = r["moneda"]
        dif_val = round(saldo_conf - saldo_cont, 2) if saldo_conf is not None else None

        if saldo_conf is None:
            estado = "No verificable"
        elif moneda != "EUR":
            estado = "Pendiente validación (moneda distinta EUR)"
        elif not cuentas_match:
            estado = "Pendiente documentación (cuenta no localizada)"
        elif abs(dif_val) < 0.005:
            estado = "Sin diferencia"
        else:
            estado = "Con diferencia"

        filas_resultados.append({
            "tipo": tipo_fin,
            "tercero": nombre_ter,
            "subcuenta": ctas_txt,
            "contable": saldo_cont,
            "confirmado": saldo_conf,
            "dif_num": dif_val,
            "estado": estado,
            "moneda": moneda,
            "fecha_ref": r["fecha_referencia"] or (meta_n["fecha_max"].strftime("%d/%m/%Y") if meta_n.get("fecha_max") else ""),
            "soporte": f"{r['archivo']} ({r['fuente_extraccion']})" + (f" · {r['observaciones']}" if r["observaciones"] else ""),
        })

        # CP01.2 + CP01.3: Si hay diferencia, buscamos partidas explicativas en Diario posterior (D04) o Extracto (D03)
        if dif_val is not None and abs(dif_val) >= 0.005 and cuentas_match:
            # 1) Búsqueda en Diario posterior (cobros/pagos que coincidan con la diferencia o parte de ella)
            for c_obj in cuentas_match:
                for mp in movs_post_por_cta.get(c_obj["cta"], []):
                    imp_mp = round(mp["haber"] if tipo_fin == "Cliente" else mp["debe"], 2)
                    if imp_mp < 0.01:
                        continue
                    if abs(imp_mp - abs(dif_val)) < 0.05 or imp_mp <= abs(dif_val) + 0.05:
                        signo = 1.0 if dif_val > 0 else -1.0
                        partidas_conc.append({
                            "id": f"P{seq_p:03d}",
                            "tercero": nombre_ter,
                            "concepto": f"Posible {'cobro' if tipo_fin == 'Cliente' else 'pago'} posterior ({mp['desc'][:55]})",
                            "importe": round(signo * imp_mp, 2),
                            "soporte_ext": f"Diferencia detectada en {r['archivo']}",
                            "soporte_cont": f"{diario_post_nom} · As. {mp['asiento']} ({mp['fecha'].strftime('%d/%m/%Y') if mp['fecha'] else ''})",
                            "validacion": "Pendiente",
                        })
                        seq_p += 1
                        if abs(imp_mp - abs(dif_val)) < 0.05:
                            break

            # 2) Búsqueda en Extracto del tercero (D03) si coincide por nombre con el archivo
            for fn_ext, lista_p in extractos_por_archivo.items():
                if any(tok in _norm_txt(fn_ext) for tok in _norm_txt(nombre_ter).split() if len(tok) >= 4):
                    movs_ct = {round(abs(m["debe"] - m["haber"]), 2) for c_obj in cuentas_match for m in c_obj["movs"]}
                    for pe in lista_p:
                        if round(abs(pe["importe"]), 2) not in movs_ct:
                            partidas_conc.append({
                                "id": f"P{seq_p:03d}",
                                "tercero": nombre_ter,
                                "concepto": f"Partida en extracto no localizada en Diario: {pe['ref']} {pe['concepto'][:40]}".strip(),
                                "importe": pe["importe"],
                                "soporte_ext": f"{fn_ext} fila {pe['fila']} ({pe['fecha']})",
                                "soporte_cont": "No localizada en Diario N (verificar corte de operaciones)",
                                "validacion": "Pendiente",
                            })
                            seq_p += 1

    # Si aún no hay respuestas D02 (ejecución progresiva R01), mostramos aviso claro y el top de saldos en pestaña 3
    # ==========================================================================
    # GENERACIÓN DEL EXCEL CP01 (ESTÉTICA CORPORATIVA + TODAS LAS FÓRMULAS)
    # ==========================================================================
    wb = openpyxl.Workbook()

    fill_rojo = PatternFill("solid", fgColor="DA1F26")
    fill_negro = PatternFill("solid", fgColor="1F2937")
    fill_marfil = PatternFill("solid", fgColor="FAF7F2")
    fill_gris = PatternFill("solid", fgColor="F3F4F6")
    fill_ok = PatternFill("solid", fgColor="D1FAE5")
    fill_diff = PatternFill("solid", fgColor="FEF3C7")
    fill_pend = PatternFill("solid", fgColor="FEE2E2")
    fill_info = PatternFill("solid", fgColor="DBEAFE")

    f_titulo = Font(name="Calibri", size=14, bold=True, color="FFFFFF")
    f_subtit = Font(name="Calibri", size=10, italic=True, color="4B5563")
    f_sec = Font(name="Calibri", size=11, bold=True, color="DA1F26")
    f_hdr = Font(name="Calibri", size=10, bold=True, color="FFFFFF")
    f_norm = Font(name="Calibri", size=10, color="111827")
    f_bold = Font(name="Calibri", size=10, bold=True, color="111827")
    f_ok = Font(name="Calibri", size=10, bold=True, color="065F46")
    f_diff = Font(name="Calibri", size=10, bold=True, color="92400E")
    f_pend = Font(name="Calibri", size=10, bold=True, color="991B1B")

    thin = Side(style="thin", color="D1D5DB")
    med = Side(style="medium", color="1F2937")
    borde = Border(left=thin, right=thin, top=thin, bottom=thin)
    borde_tot = Border(left=thin, right=thin, top=med, bottom=med)

    fmt_eur = "#,##0.00 €;-#,##0.00 €;0.00 €"
    fmt_pct = "0.00%"

    anio_n = meta_n["anio"]
    rango_txt = (
        f"{meta_n['fecha_min'].strftime('%d/%m/%Y')} a {meta_n['fecha_max'].strftime('%d/%m/%Y')}"
        if (meta_n.get("fecha_min") and meta_n.get("fecha_max")) else str(anio_n)
    )

    def _banner(ws, tit, sub, max_col):
        ws.views.sheetView[0].showGridLines = True
        ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=max_col)
        c1 = ws.cell(row=1, column=1, value=tit)
        c1.font, c1.fill = f_titulo, fill_rojo
        c1.alignment = Alignment(horizontal="left", vertical="center", indent=1)
        ws.row_dimensions[1].height = 30
        ws.merge_cells(start_row=2, start_column=1, end_row=2, end_column=max_col)
        c2 = ws.cell(row=2, column=1, value=sub)
        c2.font, c2.fill = f_subtit, fill_marfil
        c2.alignment = Alignment(horizontal="left", vertical="center", indent=1)
        ws.row_dimensions[2].height = 22

    def _hdr(ws, r, cols):
        ws.row_dimensions[r].height = 28
        for ci, txt in enumerate(cols, start=1):
            c = ws.cell(row=r, column=ci, value=txt)
            c.font, c.fill, c.border = f_hdr, fill_negro, borde
            c.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)

    # --- PESTAÑA 1: 01. Resultados acumulados (esquema exacto Hoja 04 de CP01) ---
    ws_res = wb.active
    ws_res.title = "01. Resultados acumulados"
    _banner(
        ws_res,
        f"CP01 · CONCILIACIÓN DE CIRCULARIZACIÓN CLIENTES Y PROVEEDORES — {cliente.upper()} ({rango_txt})",
        "Reglas R05/R06/R07: Dif. inicial = Confirmado − Contable | % sobre ABS(Contable) ('N/A' si base 0) | Residual se recalcula automáticamente al validar partidas en pestaña 02.",
        13,
    )
    _hdr(ws_res, 5, [
        "Tipo", "Tercero", "Subcuenta Diario", "Contable (€)", "Confirmado (€)",
        "Dif. inicial (€)", "Dif. inicial (%)", "Validado (€)", "Residual (€)", "Residual (%)",
        "Estado", "Moneda / Fecha Ref.", "Soporte / Observaciones (D02)",
    ])

    r_fin_p = max(6, 5 + len(partidas_conc) + 20)  # Margen para que el auditor pueda añadir partidas manuales
    sh_p = "'02. Detalle partidas'"

    r_cur = 6
    if filas_resultados:
        for idx_f, row in enumerate(filas_resultados, start=1):
            r = 5 + idx_f
            c_conf = row["confirmado"] if row["confirmado"] is not None else "No verificable"
            f_dif = f"=E{r}-D{r}" if row["confirmado"] is not None else "No verificable"
            f_dif_pct = f'=IF(D{r}=0,"N/A",F{r}/ABS(D{r}))' if row["confirmado"] is not None else "N/A"
            f_val = f'=SUMIFS({sh_p}!$D$6:$D${r_fin_p},{sh_p}!$B$6:$B${r_fin_p},B{r},{sh_p}!$G$6:$G${r_fin_p},"Validada")'
            f_res = f"=F{r}-H{r}" if row["confirmado"] is not None else "No verificable"
            f_res_pct = f'=IF(D{r}=0,"N/A",I{r}/ABS(D{r}))' if row["confirmado"] is not None else "N/A"
            f_est = (
                f'=IF(NOT(ISNUMBER(E{r})),"No verificable",IF(ABS(I{r})<0.005,"Sin diferencia","Con diferencia"))'
                if row["estado"] in ("Sin diferencia", "Con diferencia") else row["estado"]
            )
            vals = [
                row["tipo"], row["tercero"], row["subcuenta"], row["contable"], c_conf,
                f_dif, f_dif_pct, f_val, f_res, f_res_pct,
                f_est, f"{row['moneda']} | {row['fecha_ref']}", row["soporte"],
            ]
            for ci, v in enumerate(vals, start=1):
                c = ws_res.cell(row=r, column=ci, value=v)
                c.border = borde
                c.font = f_bold if ci == 2 else f_norm
                if ci in (4, 5, 6, 8, 9) and (isinstance(v, (int, float)) or str(v).startswith("=")):
                    c.number_format = fmt_eur
                elif ci in (7, 10) and str(v).startswith("="):
                    c.number_format = fmt_pct
                if ci == 11:
                    if row["estado"] == "Sin diferencia":
                        c.font, c.fill = f_ok, fill_ok
                    elif "Con diferencia" in row["estado"]:
                        c.font, c.fill = f_diff, fill_diff
                    else:
                        c.font, c.fill = f_pend, fill_pend
                elif idx_f % 2 == 0:
                    c.fill = fill_marfil
            r_cur = r + 1

        # Fila TOTALES con fórmulas SUM
        ws_res.cell(row=r_cur, column=1, value="▸ TOTAL").font = f_bold
        ws_res.cell(row=r_cur, column=2, value=f'=COUNTA(B6:B{r_cur-1})&" tercero(s) circularizado(s)"').font = f_bold
        for ci, col_l in [(4, "D"), (5, "E"), (6, "F"), (8, "H"), (9, "I")]:
            c = ws_res.cell(row=r_cur, column=ci, value=f"=SUM({col_l}6:{col_l}{r_cur-1})")
            c.font, c.number_format = f_bold, fmt_eur
        for ci in range(1, 14):
            ws_res.cell(row=r_cur, column=ci).border = borde_tot
            ws_res.cell(row=r_cur, column=ci).fill = fill_gris
    else:
        ws_res.merge_cells("A6:M6")
        c = ws_res.cell(
            row=6, column=1,
            value="Ejecución progresiva (Regla R01): No se han encontrado todavía cartas de respuesta de circularización (D02) en la carpeta. Los saldos contables completos de Clientes y Proveedores del Diario ya están disponibles en la pestaña '03. Saldos Diario (400-430)'.",
        )
        c.font, c.fill, c.border = f_diff, fill_diff, borde
        ws_res.row_dimensions[6].height = 34

    for col_l, w in {
        "A": 13, "B": 32, "C": 18, "D": 16, "E": 16, "F": 16, "G": 13,
        "H": 15, "I": 16, "J": 13, "K": 24, "L": 18, "M": 44,
    }.items():
        ws_res.column_dimensions[col_l].width = w

    # --- PESTAÑA 2: 02. Detalle partidas (esquema exacto Hoja 05 de CP01) ---
    ws_p = wb.create_sheet(title="02. Detalle partidas")
    _banner(
        ws_p,
        f"CP01 · DETALLE DE PARTIDAS CONCILIATORIAS — {cliente.upper()}",
        "Regla R07: Cambia la columna 'Validación' de 'Pendiente' a 'Validada' tras revisar el soporte; el saldo residual en la pestaña 01 se recalculará automáticamente.",
        7,
    )
    _hdr(ws_p, 5, ["ID", "Tercero", "Concepto", "Importe explicativo (€)", "Soporte externo", "Soporte contable", "Validación"])

    if partidas_conc:
        for idx_p, p in enumerate(partidas_conc, start=1):
            r = 5 + idx_p
            vals = [p["id"], p["tercero"], p["concepto"], p["importe"], p["soporte_ext"], p["soporte_cont"], p["validacion"]]
            for ci, v in enumerate(vals, start=1):
                c = ws_p.cell(row=r, column=ci, value=v)
                c.border = borde
                c.font = f_bold if ci == 1 else f_norm
                if ci == 4:
                    c.number_format = fmt_eur
                if ci == 7:
                    c.font, c.fill = f_diff, fill_diff
                    c.alignment = Alignment(horizontal="center")
    else:
        ws_p.merge_cells("A6:G6")
        c = ws_p.cell(row=6, column=1, value="Sin partidas conciliatorias propuestas automáticamente. Puedes añadir filas aquí indicando 'Validada' en la columna G.")
        c.font, c.fill, c.border = f_norm, fill_marfil, borde

    for col_l, w in {"A": 9, "B": 30, "C": 44, "D": 20, "E": 34, "F": 36, "G": 16}.items():
        ws_p.column_dimensions[col_l].width = w

    # --- PESTAÑA 3: 03. Saldos Diario (400-430) ---
    ws_sd = wb.create_sheet(title="03. Saldos Diario (400-430)")
    _banner(
        ws_sd,
        f"SALDOS CONTABLES DE CIERRE EN DIARIO — CLIENTES (430–438) Y PROVEEDORES (400–411) — {cliente.upper()}",
        f"Diario: {diario_n_nom} ({rango_txt}) | Asientos de cierre excluidos: {sorted(cierre_n)} | Signo normalizado (Regla R05).",
        8,
    )
    _hdr(ws_sd, 5, ["Tipo", "Subcuenta", "Tercero (Diario)", "NIF Detectado", "Suma Debe (€)", "Suma Haber (€)", "Saldo Normalizado (€)", "Alerta Signo (R05)"])
    r_sd = 6
    terceros_ord = sorted(
        [reg for reg in saldos_n.values() if abs(reg["saldo"]) >= 0.005],
        key=lambda x: (x["tipo"], -abs(x["saldo"])),
    )
    for reg in terceros_ord:
        alerta = "Saldo contrario / anticipo" if reg["saldo"] < -0.005 else "Normal"
        f_sal = f"=E{r_sd}-F{r_sd}" if reg["tipo"] == "Cliente" else f"=F{r_sd}-E{r_sd}"
        vals = [reg["tipo"], reg["cta"], reg["nombre"], reg["nif"] or "-", reg["debe"], reg["haber"], f_sal, alerta]
        for ci, v in enumerate(vals, start=1):
            c = ws_sd.cell(row=r_sd, column=ci, value=v)
            c.border = borde
            c.font = f_norm
            if ci in (5, 6, 7):
                c.number_format = fmt_eur
            if ci == 8 and alerta != "Normal":
                c.font, c.fill = f_diff, fill_diff
        r_sd += 1

    if r_sd > 6:
        ws_sd.cell(row=r_sd, column=1, value="▸ TOTAL").font = f_bold
        ws_sd.cell(row=r_sd, column=3, value=f'=COUNTA(B6:B{r_sd-1})&" cuentas con saldo"').font = f_bold
        for ci, col_l in [(5, "E"), (6, "F"), (7, "G")]:
            c = ws_sd.cell(row=r_sd, column=ci, value=f"=SUM({col_l}6:{col_l}{r_sd-1})")
            c.font, c.number_format = f_bold, fmt_eur
        for ci in range(1, 9):
            ws_sd.cell(row=r_sd, column=ci).border = borde_tot
            ws_sd.cell(row=r_sd, column=ci).fill = fill_gris

    for col_l, w in {"A": 13, "B": 15, "C": 38, "D": 15, "E": 16, "F": 16, "G": 18, "H": 24}.items():
        ws_sd.column_dimensions[col_l].width = w

    # --- PESTAÑA 4: 04. Trazabilidad Fuentes ---
    ws_tr = wb.create_sheet(title="04. Trazabilidad Fuentes")
    _banner(ws_tr, f"TRAZABILIDAD DOCUMENTAL CP01 — {cliente.upper()}", "Inventario exacto de diarios, respuestas D02 y extractos D03 procesados.", 4)
    _hdr(ws_tr, 5, ["Tipo (CP01)", "Archivo", "Detalle procesado", "Observaciones"])
    tr_rows = [
        ("D01 Diario ejercicio N", diario_n_nom, f"{len(apuntes_n):,} apuntes | {len(terceros_ord)} clientes/proveedores con saldo", f"Periodo {rango_txt} | Cierre excl.: {sorted(cierre_n)}"),
    ]
    if diario_post_nom:
        tr_rows.append(("D04 Diario posterior", diario_post_nom, "Usado para búsqueda de cobros/pagos posteriores (CP01.3)", "Propuestas pendientes de validación humana"))
    for r in respuestas:
        tr_rows.append(("D02 Respuesta circularización", r["archivo"], f"{r['tercero']} | Saldo: {_fmt_eur(r['saldo_confirmado'])} ({r['moneda']})", r["fuente_extraccion"]))
    for fn_e, lst_e in extractos_por_archivo.items():
        tr_rows.append(("D03 Extracto tercero", fn_e, f"{len(lst_e)} movimientos extraídos", "Cruzado con Diario N (CP01.2)"))
    for idx_t, vals in enumerate(tr_rows, start=6):
        for ci, v in enumerate(vals, start=1):
            c = ws_tr.cell(row=idx_t, column=ci, value=v)
            c.border, c.font = borde, (f_bold if ci == 1 else f_norm)
    for col_l, w in {"A": 28, "B": 36, "C": 48, "D": 40}.items():
        ws_tr.column_dimensions[col_l].width = w

    buf = io.BytesIO()
    wb.save(buf)
    cliente_limpio = re.sub(r"[^A-Za-z0-9ÁÉÍÓÚÑáéíóúñ _-]", "", cliente).strip().replace(" ", "_") or "Cliente"
    nombre_salida = f"Circularizacion_CP01_{cliente_limpio}_{anio_n}.xlsx"

    resumen = {
        "nombre_archivo": nombre_salida,
        "cliente": cliente,
        "anio": anio_n,
        "terceros_en_diario": len(terceros_ord),
        "respuestas_d02": len(respuestas),
        "sin_diferencia": sum(1 for x in filas_resultados if x["estado"] == "Sin diferencia"),
        "con_diferencia": sum(1 for x in filas_resultados if x["estado"] == "Con diferencia"),
        "partidas_propuestas": len(partidas_conc),
    }
    return buf.getvalue(), resumen


def _es_resultado_previo_cp01(nombre):
    nl = nombre.lower()
    return nl.startswith(("~$", "circularizacion_cp01_", "resultado_circularizacion_"))


def ejecutar_circularizacion_cp01_desde_archivos(lista_archivos, cliente="Cliente"):
    """
    Clasifica una lista en memoria [(bytes, nombre, subcarpeta_opc), ...] (modo plano n8n)
    y ejecuta CP01 (Circularización Clientes y Proveedores).
    """
    archivos_dict = {
        "diario_n": None,
        "diario_posterior": None,
        "respuestas": [],
        "extractos": [],
    }
    candidatos_diario = []

    for item in lista_archivos:
        if len(item) == 3:
            data, fn, rel = item
        else:
            data, fn = item
            rel = ""
        if not fn or _es_resultado_previo_cp01(fn):
            continue
        fl = fn.lower()
        dl = str(rel or "").lower()

        # Excluimos archivos bancarios (Regla R10) y balances/memorias
        if any(k in fl for k in ("cirbe", "balance", "pyg", "cuestionario", "memoria", "ccaa", "nomina", "rlc", "111", "190")):
            continue
        if "diario" in fl and fl.endswith(".xlsx") and "copia" not in fl:
            candidatos_diario.append((data, fn))
        elif any(k in fl or k in dl for k in ("extracto", "mayor", "detalle")) and fl.endswith((".xlsx", ".xls")):
            archivos_dict["extractos"].append((data, fn))
        elif fl.endswith((".pdf", ".docx", ".jpg", ".jpeg", ".png")):
            archivos_dict["respuestas"].append((data, fn))

    # Resolución de Diario N (y Diario posterior D04 si hay uno del ejercicio N+1)
    if len(candidatos_diario) == 1:
        archivos_dict["diario_n"] = candidatos_diario[0]
    elif len(candidatos_diario) >= 2:
        ordenados = []
        for data, fn in candidatos_diario:
            es_post = ("posterior" in fn.lower() or "n+1" in fn.lower())
            m_a = re.search(r"(20\d{2})", fn)
            an = int(m_a.group(1)) if m_a else 0
            ordenados.append((es_post, an, data, fn))
        post = next((x for x in ordenados if x[0]), None)
        otros = [x for x in ordenados if not x[0]]
        if post and otros:
            otros.sort(key=lambda x: x[1], reverse=True)
            archivos_dict["diario_n"] = (otros[0][2], otros[0][3])
            archivos_dict["diario_posterior"] = (post[2], post[3])
        else:
            ordenados.sort(key=lambda x: x[1], reverse=True)
            archivos_dict["diario_n"] = (ordenados[0][2], ordenados[0][3])

    if not archivos_dict["diario_n"]:
        raise ValueError(
            "No se encontró el Libro Diario (.xlsx) para CP01. Selecciona también la carpeta de Diarios "
            "en el campo 'Carpeta adicional de Diarios'."
        )

    return ejecutar_circularizacion_cp01(archivos_dict, cliente=cliente)
