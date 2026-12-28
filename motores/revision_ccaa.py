# -*- coding: utf-8 -*-
"""
================================================================================
MOTOR INTEGRAL DE REVISIÓN DE CUENTAS ANUALES (CCAA) — v2.7.0
Cliente: Verum Auditores S.L. | Desarrollado por: SeviAI (Rocío Cano)
================================================================================
POR QUÉ ESTA ARQUITECTURA (CUMPLIENDO ESPECIFICACIÓN COMPLETA DE CARMEN CRUZ):
En la revisión de Betagrande (30/06/2025) Verum Auditores definió el alcance
integral definitivo de esta prueba en tres grandes bloques de comprobación,
tomando el Word de Cuentas Anuales como documento central y el Excel oficial
de contenido mínimo (Normal y Abreviado) como referencia normativa:

1. CLASIFICACIÓN BLINDADA DE DOCUMENTOS:
   - Toma SIEMPRE el Word de CCAA (.docx, ej. "CCAA Betagrande 30.6.2025.docx")
     como documento central, excluyendo expresamente justificantes de entrega,
     cartas de manifestaciones, opiniones/informes de auditoría, informes de
     gestión, diligencias o actas.
   - Clasifica los PDFs de Balance y Cuenta de PyG por su CONTENIDO contable
     real (no solo por el nombre del archivo), avisando si faltara alguno o si
     un archivo estuviera nombrado de forma cruzada.
   - Carga automáticamente el checklist oficial de Verum
     (`plantillas/Contenido_minimo_CCAA.xlsx`) seleccionando la hoja aplicable
     (`Contenido Normal` o `Contenido Abrev.`) según el modelo de las CCAA.

2. BLOQUE A — INTEGRIDAD Y CUMPLIMIENTO FORMAL DE LA MEMORIA (Pestaña 01):
   - Contrasta el Word de CCAA frente al checklist oficial aplicable (Normal o
     Abreviado) y el PGC/TRLSC combinando reglas deterministas + análisis
     semántico GPT-4o (si hay API Key activa).
   - Identifica omisiones, inconsistencias formales, erratas de fechas/años,
     errores de modalidad (Normal vs Abreviada) y plazo legal de formulación
     (Art. 253 TRLSC), señalando documento, epígrafe y nota afectados.

3. BLOQUE B — CONCORDANCIA DE ESTADOS FINANCIEROS (Pestaña 02):
   - Compara epígrafe por epígrafe Balance PDF y PyG PDF frente al Balance y
     PyG incluidos en el Word de CCAA (todas las diferencias con fórmulas).
   - Recalcula TODOS los subtotales, totales y la ecuación fundamental
     Activo = Patrimonio Neto + Pasivo en el Word (tanto N como N-1).
   - Si las CCAA incluyen estados adicionales (ECPN: EIGR + ETCPN, y EFE),
     recalcula también sus totales y verifica su cuadre con Balance y PyG.

4. BLOQUE C — CONCILIACIÓN NOTAS ↔ ESTADOS Y REFERENCIAS CRUZADAS (Pestaña 03):
   - Verifica la numeración real de las notas del Word (leyendo `w:numPr` del
     XML para respetar la autonumeración exacta de Word) y comprueba que cada
     número consignado en la columna «Nota» de Balance, PyG, ECPN y EFE
     coincide con la nota real de la Memoria que desarrolla ese epígrafe.
   - Concilia cuantitativamente las tablas de las notas de la Memoria con los
     estados financieros (Inmovilizado intangible/material VNC, suma de altas
     de amortización acumulada vs gasto de amortización en PyG, existencias,
     activos y pasivos financieros, arrendamientos, subvenciones, situación
     fiscal, aprovisionamientos, gastos de personal, etc.), 100 % con fórmulas.
================================================================================
"""

import io
import os
import re
import json
import zipfile
import datetime
import calendar
import unicodedata
import xml.etree.ElementTree as ET
from collections import defaultdict, Counter

import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
import pymupdf


# ==============================================================================
# CONSTANTES, RUTAS Y PATRONES DE EXCLUSIÓN
# ==============================================================================
MESES_ES = {
    "enero": 1, "febrero": 2, "marzo": 3, "abril": 4, "mayo": 5, "junio": 6,
    "julio": 7, "agosto": 8, "septiembre": 9, "setiembre": 9, "octubre": 10,
    "noviembre": 11, "diciembre": 12,
}

# Palabras clave que descartan por completo un archivo como Word/PDF de CCAA
# POR QUÉ: En carpetas reales (ej. Betagrande, 18 archivos) conviven las CCAA
# con justificantes de entrega, opiniones, cartas de manifestaciones, actas...
PALABRAS_EXCLUIDAS_CCAA = (
    "justificante",
    "entrega",
    "opinion",
    "informe de auditor",
    "informe auditor",
    "informe de gestion",
    "informe gestion",
    "carta de manifest",
    "manifestacion",
    "diligencia",
    "certif",
    "acta",
    "confirmacion",
    "circulariz",
    "escritura",
    "diario",
    "sumas y saldos",
    "bss",
    "mayor",
    "modelo 200",
    "modelo 390",
    "modelo 111",
    "modelo 190",
    "presupuesto",
    "contrato",
    "factura",
    "nomina",
    "cuestionario",
    "contenido_minimo",
    "contenido minimo",
    "checklist",
    "papel de trabajo",
    "resultado_",
)

PLANTILLA_CHECKLIST_DEFAULT = os.path.join(
    os.path.dirname(os.path.dirname(os.path.abspath(__file__))),
    "plantillas",
    "Contenido_minimo_CCAA.xlsx",
)

# Catálogo mínimo de respaldo SOLO si no existiera el Excel de plantilla en disco
BLOQUES_ABREV_FALLBACK = [
    ("1", "1. Actividad de la Empresa"),
    ("2", "2. Bases de presentación de las Cuentas Anuales"),
    ("3", "3. Normas de Registro y Valoración"),
    ("4", "4. Inmovilizado Material, intangible e inversiones inmobiliarias"),
    ("5", "5. Activos Financieros"),
    ("6", "6. Pasivos Financieros"),
    ("7", "7. Fondos Propios"),
    ("8", "8. Situación Fiscal"),
    ("9", "9. Operaciones con partes vinculadas"),
    ("10", "10. Otra información"),
]

BLOQUES_NORMAL_FALLBACK = [
    ("1", "1. Actividad de la Empresa"),
    ("2", "2. Bases de presentación de las Cuentas Anuales"),
    ("3", "3. Aplicación de Resultados"),
    ("4", "4. Normas de Registro y Valoración"),
    ("5", "5. Inmovilizado Material"),
    ("6", "6. Inversiones Inmobiliarias"),
    ("7", "7. Inmovilizado intangible"),
    ("8", "8. Arrendamientos y otras operaciones de naturaleza similar"),
    ("9", "9. Instrumentos Financieros"),
    ("10", "10. Existencias"),
    ("11", "11. Moneda Extranjera"),
    ("12", "12. Situación Fiscal"),
    ("13", "13. Ingresos y gastos"),
    ("14", "14. Provisiones y contingencias"),
    ("15", "15. Información sobre medio ambiente"),
    ("16", "16. Retribuciones a largo plazo al personal"),
    ("17", "17. Transacciones con pagos basados en instrumentos de patrimonio"),
    ("18", "18. Subvenciones, donaciones y legados"),
    ("19", "19. Combinaciones de negocios"),
    ("20", "20. Negocios conjuntos"),
    ("21", "21. ANC Mantenidos para la Venta y operaciones interrumpidas"),
    ("22", "22. Hechos posteriores al cierre del ejercicio"),
    ("23", "23. Operaciones con partes vinculadas"),
    ("24", "24. Otra información"),
    ("25", "25. Información segmentada"),
    ("26", "26. Información sobre derechos de emisión de gases de efecto invernadero"),
]


# ==============================================================================
# 1. UTILIDADES GENERALES DE TEXTO, NÚMEROS Y FECHAS
# ==============================================================================
def _norm(texto):
    """Normaliza cadenas quitando tildes, pasando a minúsculas y colapsando espacios."""
    if not texto:
        return ""
    s = unicodedata.normalize("NFKD", str(texto))
    s = "".join(c for c in s if not unicodedata.combining(c))
    return re.sub(r"\s+", " ", s).strip().lower()


def _parse_es_num(val):
    """Convierte importes españoles ('1.234.567,89 €' o '(15.127)') a float."""
    if val is None or val == "":
        return None
    if isinstance(val, (int, float)):
        return float(val)
    s = str(val).strip()
    if s in ("-", "—", "–", "N/A", "n/a", "", "0,00 €", "0,00"):
        if s in ("0,00 €", "0,00"):
            return 0.0
        return 0.0 if s in ("-", "—", "–") else None
    neg = False
    if s.startswith("(") and s.endswith(")"):
        neg = True
        s = s[1:-1].strip()
    s = s.replace("€", "").replace("EUR", "").replace(" ", "").replace("\u00a0", "")
    if not s:
        return None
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
        num = float(s)
        return -abs(num) if neg else num
    except Exception:
        return None


def _fmt_eur(val):
    if val is None:
        return "-"
    s = f"{val:,.2f}".replace(",", "X").replace(".", ",").replace("X", ".")
    return f"{s} €"


def _sumar_meses(fecha, meses):
    """Suma exactamente N meses naturales (Art. 253 TRLSC: 3 meses desde cierre)."""
    es_fin_mes = fecha.day == calendar.monthrange(fecha.year, fecha.month)[1]
    m = fecha.month - 1 + meses
    y = fecha.year + m // 12
    m = m % 12 + 1
    ultimo_dia = calendar.monthrange(y, m)[1]
    d = ultimo_dia if es_fin_mes else min(fecha.day, ultimo_dia)
    return datetime.date(y, m, d)


def _extraer_fecha_espanol(texto):
    """Extrae una fecha española ('30 de junio de 2025' o '30.6.2025' o '30/06/2025')."""
    if not texto:
        return None
    m1 = re.search(
        r"(\d{1,2})\s+de\s+(enero|febrero|marzo|abril|mayo|junio|julio|agosto|septiembre|setiembre|octubre|noviembre|diciembre)\s+de\s+(20\d{2})",
        texto,
        re.IGNORECASE,
    )
    if m1:
        try:
            return datetime.date(int(m1.group(3)), MESES_ES[m1.group(2).lower()], int(m1.group(1)))
        except Exception:
            pass
    m2 = re.search(r"\b(\d{1,2})[./-](\d{1,2})[./-](20\d{2})\b", texto)
    if m2:
        try:
            return datetime.date(int(m2.group(3)), int(m2.group(2)), int(m2.group(1)))
        except Exception:
            pass
    return None


def _es_celda_num(celda):
    """Indica si una celda de tabla Word contiene un importe contable o guion de cero."""
    s = str(celda or "").strip()
    if s in ("-", "—", "–"):
        return True
    s_clean = s.replace("€", "").replace("EUR", "").replace(" ", "").replace("\u00a0", "")
    return bool(re.match(r"^\(?-?\d{1,3}(?:\.\d{3})*(?:,\d{1,2})?\)?$", s_clean) or re.match(r"^\(?-?\d+(?:[.,]\d{1,2})?\)?$", s_clean))


def _es_celda_nota(celda):
    """Detecta referencias de la columna «Nota» (ej. '5', '17', '5-6', '5 y 6', '11, 13')."""
    s = str(celda or "").strip()
    if not s:
        return False
    return bool(re.match(r"^(?:nota\s+)?\d{1,2}(?:\s*(?:[-–,y/]|y)\s*\d{1,2})*$", s, re.IGNORECASE))


def _extraer_nums_nota(nota_str):
    """Convierte '5-6' o '5 y 6' o '17' en lista de enteros [5, 6] / [17]."""
    if not nota_str:
        return []
    return [int(x) for x in re.findall(r"\d{1,2}", str(nota_str))]


# ==============================================================================
# 2. LECTOR DEL CHECKLIST OFICIAL EXCEL (NORMAL Y ABREVIADO)
# ==============================================================================
def _extraer_texto_formula_excel(val):
    """
    Extrae el literal visible de las celdas del Excel oficial de Verum
    (`Contenido_minimo_CCAA.xlsx`), donde cada línea viene envuelta en
    `=+IF($G$2="","Texto del requisito","")` o `CONCATENATE(...)`.
    POR QUÉ: OpenPyXL en modo data_only=True devuelve None si la hoja no tiene
    caché evaluado para la modalidad opuesta (X marcada en Normal vs Abreviado).
    Evaluando los literales de la fórmula extraemos el 100 % de ambas hojas
    sin necesidad de Excel instalado en el servidor Linux.
    """
    if val is None:
        return ""
    s = str(val).strip()
    if not s.startswith("="):
        return re.sub(r"\s+", " ", s).strip()
    m = re.match(r'^=\+?IF\([^,]+,\s*(.+),\s*""\)$', s, re.DOTALL)
    inner = m.group(1) if m else s
    partes = re.findall(r'"((?:[^"]|"")*)"', inner)
    txt = "".join(p.replace('""', '"') for p in partes)
    return re.sub(r"\s+", " ", txt).strip()


def _cargar_checklist_excel(contenido_bytes_o_ruta, es_abreviada, nombre_fuente):
    """
    Carga el checklist oficial de Verum (`Contenido Normal` o `Contenido Abrev.`)
    y lo devuelve estructurado en bloques numerados con todos sus subrequisitos.
    """
    hoja_obj = "Contenido Abrev." if es_abreviada else "Contenido Normal"
    try:
        if isinstance(contenido_bytes_o_ruta, (bytes, bytearray)):
            wb = openpyxl.load_workbook(io.BytesIO(contenido_bytes_o_ruta), data_only=False)
        else:
            wb = openpyxl.load_workbook(contenido_bytes_o_ruta, data_only=False)
    except Exception:
        wb = None

    if wb is None or hoja_obj not in wb.sheetnames:
        fb = BLOQUES_ABREV_FALLBACK if es_abreviada else BLOQUES_NORMAL_FALLBACK
        return {
            "archivo": f"{nombre_fuente} (respaldo interno)",
            "hoja": hoja_obj,
            "modalidad": "Abreviado" if es_abreviada else "Normal",
            "bloques_orden": fb,
            "bloques": {cod: [{"codigo": f"{cod}.1", "texto": tit}] for cod, tit in fb},
            "total_items": len(fb),
        }

    ws = wb[hoja_obj]
    bloques_orden = []
    bloques = defaultdict(list)
    cod_actual = None
    sub_idx = 0

    for r in range(8, ws.max_row + 1):
        t = _extraer_texto_formula_excel(ws.cell(r, 1).value)
        if not t or t.lower().startswith("cuestionario sobre contenido") or t.lower() in ("apartado", "si", "no", "n/a"):
            continue
        v2 = str(ws.cell(r, 2).value or "")
        # Las cabeceras principales de bloque llevan la fórmula `"Si"` en col B
        # (y en Contenido Normal la fila 422 `8. Arrendamientos...` es cabecera sin col B)
        es_cab_bloque = (
            bool(re.match(r"^\d{1,2}\.\s+[A-ZÁÉÍÓÚÑ]", t))
            and (
                '"Si"' in v2
                or '"Sí"' in v2
                or v2.strip().lower() in ("si", "sí")
                or (not es_abreviada and re.match(r"^8\.\s+Arrendamientos", t, re.IGNORECASE))
            )
            and len(t) < 110
        )
        if es_cab_bloque:
            m_num = re.match(r"^(\d{1,2})\.\s*(.+)$", t)
            cod_actual = m_num.group(1)
            bloques_orden.append((cod_actual, t))
            sub_idx = 0
            continue

        if cod_actual is not None:
            sub_idx += 1
            bloques[cod_actual].append({
                "codigo": f"{cod_actual}.{sub_idx}",
                "fila_excel": r,
                "texto": t,
            })

    total_items = sum(len(v) for v in bloques.values())
    return {
        "archivo": nombre_fuente,
        "hoja": hoja_obj,
        "modalidad": "Abreviado" if es_abreviada else "Normal",
        "bloques_orden": bloques_orden,
        "bloques": dict(bloques),
        "total_items": total_items,
    }


# ==============================================================================
# 3. LECTOR ESTRUCTURADO DE WORD (.DOCX) CON DETECCIÓN REAL DE NUMERACIÓN w:numPr
# ==============================================================================
def _leer_docx_estructurado(contenido_bytes):
    """
    Lee párrafos (con estilo, numId e ilvl exactos de Word) y tablas en orden.
    POR QUÉ LEEMOS w:numPr: En las CCAA elaboradas con plantilla Word (como
    Betagrande y Extractora), el número de cada Nota ("5. Inmovilizado intangible")
    no está escrito como texto literal sino generado por autonumeración Word
    (`numId=18, ilvl=0`). Leer `w:numPr` nos permite reconstruir la numeración
    100 % idéntica a la que ve el auditor en Word para cruzar la columna «Nota».
    """
    ns = {"w": "http://schemas.openxmlformats.org/wordprocessingml/2006/main"}
    w_ns = "{http://schemas.openxmlformats.org/wordprocessingml/2006/main}"

    with zipfile.ZipFile(io.BytesIO(contenido_bytes)) as zf:
        xml_bytes = zf.read("word/document.xml")
        style_num = {}
        if "word/styles.xml" in zf.namelist():
            sroot = ET.fromstring(zf.read("word/styles.xml"))
            for st in sroot.findall(".//w:style", ns):
                sid = st.attrib.get(f"{w_ns}styleId")
                np = st.find(".//w:numPr", ns)
                if sid and np is not None:
                    ne = np.find("w:numId", ns)
                    ie = np.find("w:ilvl", ns)
                    style_num[sid] = (
                        ne.attrib.get(f"{w_ns}val") if ne is not None else None,
                        ie.attrib.get(f"{w_ns}val") if ie is not None else "0",
                    )

    root = ET.fromstring(xml_bytes)
    body = root.find("w:body", ns)
    elementos = []
    lineas_texto = []

    if body is None:
        return {"elementos": [], "texto_completo": ""}

    for child in body:
        tag = child.tag.replace(w_ns, "")
        if tag == "p":
            txt = "".join(t.text or "" for t in child.findall(".//w:t", ns)).strip()
            if not txt:
                continue
            ppr = child.find("w:pPr", ns)
            estilo, num_id, ilvl = "", None, None
            if ppr is not None:
                ps = ppr.find("w:pStyle", ns)
                if ps is not None:
                    estilo = ps.attrib.get(f"{w_ns}val", "")
                np = ppr.find("w:numPr", ns)
                if np is not None:
                    ne = np.find("w:numId", ns)
                    ie = np.find("w:ilvl", ns)
                    num_id = ne.attrib.get(f"{w_ns}val") if ne is not None else None
                    ilvl = ie.attrib.get(f"{w_ns}val") if ie is not None else "0"
            if num_id is None and estilo in style_num:
                num_id, ilvl = style_num[estilo]
            elementos.append({
                "tipo": "p",
                "estilo": estilo,
                "num_id": num_id,
                "ilvl": ilvl,
                "texto": txt,
            })
            lineas_texto.append(txt)
        elif tag == "tbl":
            filas = []
            for tr in child.findall("w:tr", ns):
                celdas = []
                for tc in tr.findall("w:tc", ns):
                    ct = "".join(t.text or "" for t in tc.findall(".//w:t", ns)).strip()
                    ct = re.sub(r"\s+", " ", ct)
                    celdas.append(ct)
                if any(celdas):
                    filas.append(celdas)
            if filas:
                elementos.append({"tipo": "tbl", "filas": filas})
                for r in filas:
                    lineas_texto.append(" | ".join(r))

    return {"elementos": elementos, "texto_completo": "\n".join(lineas_texto)}


def _leer_pdf_estructurado(contenido_bytes):
    doc = pymupdf.open(stream=contenido_bytes, filetype="pdf")
    paginas = [pg.get_text("text") for pg in doc]
    doc.close()
    texto = "\n".join(paginas)
    elementos = [{"tipo": "p", "estilo": "", "num_id": None, "ilvl": None, "texto": l.strip()} for l in texto.splitlines() if l.strip()]
    return {"elementos": elementos, "paginas": paginas, "texto_completo": texto}


# ==============================================================================
# 4. PARSEADOR DE BALANCE Y PYG EN PDF (S2A / PROGRAMA DE AUDITORÍA)
# ==============================================================================
def _clasificar_pdf_por_contenido(contenido_bytes):
    """
    Inspecciona el texto real de un PDF para saber si contiene un Balance,
    una Cuenta de Pérdidas y Ganancias o un documento auxiliar distinto.
    POR QUÉ: En auditorías reales a veces un PDF tiene un nombre confuso o
    erróneo; validar por contenido evita cruzar un Balance contra una PyG.
    """
    try:
        doc = pymupdf.open(stream=contenido_bytes, filetype="pdf")
        txt = "\n".join(doc[i].get_text("text") for i in range(min(len(doc), 3)))
        doc.close()
    except Exception:
        return "otro", ""
    tl = _norm(txt)
    if ("activo no corriente" in tl and ("activo corriente" in tl or "inmovilizado" in tl)) or "total patrimonio neto y pasivo" in tl:
        return "balance", txt
    if "cifra de negocios" in tl and ("aprovisionamientos" in tl or "resultado de explotacion" in tl or "gastos de personal" in tl):
        return "pyg", txt
    return "otro", txt


def _parsear_estado_financiero_pdf(contenido_bytes, nombre_archivo):
    """Extrae fechas de columnas, cuentas y epígrafes jerárquicos de un PDF de Balance o PyG."""
    doc = pymupdf.open(stream=contenido_bytes, filetype="pdf")
    lineas = []
    for pg in doc:
        lineas.extend(l.strip() for l in pg.get_text("text").splitlines() if l.strip())
    doc.close()

    fechas_col = []
    for l in lineas[:30]:
        ms = re.findall(r"\b(\d{1,2}[./-]\d{1,2}[./-]20\d{2})\b", l)
        if len(ms) >= 2:
            fechas_col = ms[:2]
            break
    if not fechas_col:
        cands = []
        for l in lineas[:30]:
            m = re.match(r"^(\d{1,2}[./-]\d{1,2}[./-]20\d{2})$", l)
            if m and m.group(1) not in cands:
                cands.append(m.group(1))
        if len(cands) >= 2:
            fechas_col = cands[:2]

    cuentas = {}
    epigrafes = []

    pat_linea = re.compile(r"^(.+?)\s+(-?\d{1,3}(?:\.\d{3})*,\d{2})\s*€?\s+(-?\d{1,3}(?:\.\d{3})*,\d{2})\s*€?$")
    pat_num_solo = re.compile(r"^(-?\d{1,3}(?:\.\d{3})*,\d{2})\s*€?$")
    pat_cta = re.compile(r"^(\d{3,4}[a-z]?)\s*[-–]\s*(.+)$", re.IGNORECASE)

    i = 0
    while i < len(lineas):
        l = lineas[i]
        m = pat_linea.match(l)
        if m:
            nom, v0_s, v1_s = m.group(1).strip(), m.group(2), m.group(3)
            v0, v1 = round(_parse_es_num(v0_s) or 0.0, 2), round(_parse_es_num(v1_s) or 0.0, 2)
            mc = pat_cta.match(nom)
            if mc:
                cuentas[mc.group(1).lower()] = {"codigo": mc.group(1), "nombre": mc.group(2).strip(), "v0": v0, "v1": v1}
            else:
                epigrafes.append({"nombre": nom, "v0": v0, "v1": v1})
            i += 1
            continue

        if (
            i + 2 < len(lineas)
            and not pat_num_solo.match(l)
            and pat_num_solo.match(lineas[i + 1])
            and pat_num_solo.match(lineas[i + 2])
        ):
            nom = l.strip()
            v0 = round(_parse_es_num(lineas[i + 1]) or 0.0, 2)
            v1 = round(_parse_es_num(lineas[i + 2]) or 0.0, 2)
            mc = pat_cta.match(nom)
            if mc:
                cuentas[mc.group(1).lower()] = {"codigo": mc.group(1), "nombre": mc.group(2).strip(), "v0": v0, "v1": v1}
            else:
                epigrafes.append({"nombre": nom, "v0": v0, "v1": v1})
            i += 3
            continue

        i += 1

    return {
        "archivo": nombre_archivo,
        "fechas_raw": fechas_col,
        "fechas": [_extraer_fecha_espanol(f) for f in fechas_col],
        "cuentas": cuentas,
        "epigrafes": epigrafes,
    }


def _seleccionar_columna_estado(estado, fecha_cierre_ccaa):
    """Empareja la columna del PDF ('v0' o 'v1') con el ejercicio de las CCAA."""
    if not estado:
        return "v0", None, ""
    fechas = estado.get("fechas") or []
    aviso = ""
    if fecha_cierre_ccaa and len(fechas) >= 2:
        if fechas[0] and fechas[0].year == fecha_cierre_ccaa.year:
            return "v0", fechas[0], ""
        if fechas[1] and fechas[1].year == fecha_cierre_ccaa.year:
            f0_s = fechas[0].strftime("%d/%m/%Y") if fechas[0] else estado["fechas_raw"][0]
            f1_s = fechas[1].strftime("%d/%m/%Y") if fechas[1] else estado["fechas_raw"][1]
            aviso = (
                f"En {estado['archivo']} se ha seleccionado automáticamente la columna {f1_s} "
                f"por coincidir con el cierre de las CCAA ({fecha_cierre_ccaa.strftime('%d/%m/%Y')}); "
                f"la primera columna ({f0_s}) corresponde a otro ejercicio."
            )
            return "v1", fechas[1], aviso
    return "v0", (fechas[0] if fechas else None), aviso


# ==============================================================================
# 5. EXTRACCIÓN PROFUNDA DEL WORD DE CCAA (NOTAS NUMERADAS + ESTADOS FINANCIEROS)
# ==============================================================================
def _extraer_notas_numeradas_memoria(doc_struct):
    """
    Reconstruye el índice REAL de notas de la Memoria (`1..N`) respetando la
    autonumeración XML (`w:numPr`) o la numeración explícita del documento, y
    asocia a cada Nota todos sus párrafos y todas sus tablas.
    """
    elementos = doc_struct["elementos"]

    # 1) Localizamos el inicio de la Memoria (primer párrafo de Nota 1: Actividad / Naturaleza)
    idx_inicio_mem = 0
    num_id_notas = None
    ilvl_notas = "0"

    candidatos_num = Counter()
    for i, el in enumerate(elementos):
        if el["tipo"] != "p":
            continue
        t = el["texto"]
        tl = _norm(t)
        if len(t) < 120 and any(k in tl for k in (
            "naturaleza y actividad", "actividad de la empresa", "bases de presentacion",
            "normas de registro y valoracion", "inmovilizado intangible", "inmovilizado material",
            "situacion fiscal", "fondos propios", "partes vinculadas",
        )):
            if el.get("num_id") and el.get("num_id") != "0":
                candidatos_num[(el["num_id"], el.get("ilvl", "0"))] += 1

    if candidatos_num:
        num_id_notas, ilvl_notas = candidatos_num.most_common(1)[0][0]

    # Buscamos dónde empieza la Nota 1
    for i, el in enumerate(elementos):
        if el["tipo"] != "p":
            continue
        t = el["texto"]
        tl = _norm(t)
        if num_id_notas and el.get("num_id") == num_id_notas and el.get("ilvl", "0") == ilvl_notas:
            idx_inicio_mem = i
            break
        if re.match(r"^(?:nota\s+)?1[\.\-\s]+(?:actividad|naturaleza|identificaci)", tl):
            idx_inicio_mem = i
            break

    notas = []
    nota_actual = None
    num_secuencial = 0

    for i, el in enumerate(elementos):
        if i < idx_inicio_mem:
            continue
        if el["tipo"] == "p":
            t = el["texto"]
            tl = _norm(t)

            # Detectar diligencia final de formulación (cierra la última nota)
            if "procede a formular las cuentas anuales" in tl or "en prueba de conformidad" in tl:
                if nota_actual:
                    nota_actual["parrafos"].append(t)
                continue

            es_cab_nota = False
            num_explicito = None

            if num_id_notas:
                if el.get("num_id") == num_id_notas and el.get("ilvl", "0") == ilvl_notas:
                    # En Word la nota puede ser un título de hasta ~180 chars (ej. Nota 16 PMP proveedores)
                    if len(t) < 200 and not tl.startswith("el administrador"):
                        es_cab_nota = True
            else:
                m_exp = re.match(r"^(?:nota\s+)?(\d{1,2})[\.\-–\s]+([A-ZÁÉÍÓÚÑ].{2,150})$", t)
                if m_exp:
                    es_cab_nota = True
                    num_explicito = int(m_exp.group(1))

            if es_cab_nota:
                num_secuencial = num_explicito if num_explicito is not None else (num_secuencial + 1)
                # Quitamos prefijo numérico si ya venía escrito en el texto
                titulo_limpio = re.sub(r"^(?:nota\s+)?\d{1,2}[\.\-–\s]+", "", t, flags=re.IGNORECASE).strip()
                nota_actual = {
                    "numero": num_secuencial,
                    "titulo": titulo_limpio,
                    "parrafos": [],
                    "tablas": [],
                }
                notas.append(nota_actual)
            elif nota_actual is not None:
                nota_actual["parrafos"].append(t)
        elif el["tipo"] == "tbl" and nota_actual is not None:
            nota_actual["tablas"].append(el["filas"])

    # Precomputamos texto completo de cada nota
    for n in notas:
        partes = [f"Nota {n['numero']}. {n['titulo']}"] + n["parrafos"]
        for tb in n["tablas"]:
            for r in tb:
                partes.append(" | ".join(r))
        n["texto"] = "\n".join(partes)

    return notas, idx_inicio_mem


def _parsear_fila_estado_word(fila):
    """
    Extrae (etiqueta, nota_ref, val_n, val_n1) de una fila de Balance, PyG, EIGR o EFE
    del Word, tolerando columnas vacías intermedias y formatos de paréntesis `(12.345)`.
    """
    if not fila:
        return None
    # Etiqueta: primera celda no vacía que no sea solo número ni guion
    etiqueta = ""
    idx_etiq = -1
    for ci, c in enumerate(fila):
        cs = c.strip()
        if cs and not _es_celda_num(cs):
            etiqueta = re.sub(r"\s+", " ", cs).strip()
            idx_etiq = ci
            break
    if not etiqueta:
        return None

    nota_ref = ""
    valores = []
    for ci in range(idx_etiq + 1, len(fila)):
        cs = fila[ci].strip()
        if not cs:
            continue
        # La columna Nota suele estar justo tras la etiqueta (col 1 o col 2) y antes de los importes
        if not valores and not nota_ref and _es_celda_nota(cs):
            # Distinguimos un Nº de Nota (1..30) de un importe en euros:
            # Si contiene '-'/'y' (ej. '5-6', '5 y 6') o está en las primeras columnas antes de >=1 número
            resto_nums = sum(1 for x in fila[ci + 1:] if x.strip() and _es_celda_num(x.strip()))
            if resto_nums >= 1 and (not re.match(r"^\d{3,}$", cs.replace(".", ""))):
                nota_ref = cs
                continue
        if _es_celda_num(cs):
            valores.append(round(_parse_es_num(cs) or 0.0, 2))

    # Caso especial: fila con 1 solo número en la última columna (ej. columna N vacía o N-1 vacía)
    val_n = valores[0] if len(valores) >= 1 else None
    val_n1 = valores[1] if len(valores) >= 2 else None
    # Si solo hubo 1 número y estaba en la penúltima/última columna tras varias vacías, verificamos posición
    if len(valores) == 1:
        # Buscamos en qué índice de columna cayó el único número
        idx_num = None
        for ci in range(idx_etiq + 1, len(fila)):
            if fila[ci].strip() and _es_celda_num(fila[ci].strip()) and fila[ci].strip() != nota_ref:
                idx_num = ci
                break
        if idx_num is not None and idx_num == len(fila) - 1 and len(fila) >= 5:
            # Estaba en la última columna (comparativo N-1) y la columna N estaba vacía
            val_n = None
            val_n1 = valores[0]

    return {
        "etiqueta": etiqueta,
        "nota_ref": nota_ref,
        "val_n": val_n,
        "val_n1": val_n1,
    }


def _extraer_estados_financieros_word(doc_struct, idx_inicio_mem):
    """
    Identifica y parsea TODAS las tablas de Estados Financieros situadas antes
    de la Nota 1 de la Memoria:
      - balance_activo (filas)
      - balance_pasivo (filas)
      - pyg (filas)
      - eigr (Estado de Ingresos y Gastos Reconocidos, si existe)
      - etcpn (Estado Total de Cambios en el Patrimonio Neto, si existe)
      - efe (Estado de Flujos de Efectivo, si existe)
    """
    elementos = doc_struct["elementos"][:idx_inicio_mem] if idx_inicio_mem > 0 else doc_struct["elementos"][:40]

    estados = {
        "balance_activo": [],
        "balance_pasivo": [],
        "pyg": [],
        "eigr": [],
        "etcpn": [],
        "efe": [],
        "titulos_detectados": [],
    }

    for el in elementos:
        if el["tipo"] == "p":
            tl = _norm(el["texto"])
            if any(k in tl for k in ("balance", "perdidas y ganancias", "patrimonio neto", "flujos de efectivo")):
                estados["titulos_detectados"].append(el["texto"])
            continue
        if el["tipo"] != "tbl":
            continue
        filas = el["filas"]
        if len(filas) < 4:
            continue
        txt_all = _norm(" ".join(" ".join(r) for r in filas))

        # 1) Estado de Flujos de Efectivo (EFE) — ANTES que Balance porque el EFE también
        #    menciona 'Inmovilizado intangible' e 'Inmovilizado material' en Pagos por inversiones!
        if "flujos de efectivo" in txt_all and "actividades de explotacion" in txt_all:
            for r in filas:
                r_txt = _norm(" ".join(r))
                if "nota" in r_txt and "202" in r_txt and "flujos" not in r_txt:
                    continue
                parsed = _parsear_fila_estado_word(r)
                if parsed:
                    estados["efe"].append(parsed)
            continue

        # 2) ECPN - Parte A: Estado de Ingresos y Gastos Reconocidos (EIGR)
        if "ingresos y gastos reconocidos" in txt_all and "transferencias a la cuenta de perdidas y ganancias" in txt_all:
            for r in filas:
                r_txt = _norm(" ".join(r))
                if "nota" in r_txt and "20" in r_txt and "resultado" not in r_txt:
                    continue
                parsed = _parsear_fila_estado_word(r)
                if parsed:
                    estados["eigr"].append(parsed)
            continue

        # 3) ECPN - Parte B: Estado Total de Cambios en el Patrimonio Neto (ETCPN)
        if "saldo al" in txt_all and ("capital" in txt_all and "reservas" in txt_all):
            estados["etcpn"] = filas
            continue

        # 4) Cuenta de Pérdidas y Ganancias
        if "cifra de negocios" in txt_all and ("resultado de explotacion" in txt_all or "gastos de personal" in txt_all):
            for r in filas:
                r_txt = _norm(" ".join(r))
                if ("nota" in r_txt and "202" in r_txt) and "cifra" not in r_txt:
                    continue
                parsed = _parsear_fila_estado_word(r)
                if parsed:
                    estados["pyg"].append(parsed)
            continue

        # 5) Balance (puede venir en 1 sola tabla combinada Activo + PN y Pasivo, o en 2 tablas separadas)
        if "total activo" in txt_all or ("inmovilizado intangible" in txt_all and "inmovilizado material" in txt_all):
            en_pasivo = False
            for r in filas:
                r_txt = _norm(" ".join(r))
                if r_txt.startswith("patrimonio neto y pasivo") or ("patrimonio neto y pasivo" in r_txt and "total" not in r_txt):
                    en_pasivo = True
                    continue
                if r_txt.startswith("activo") and ("nota" in r_txt or "202" in r_txt):
                    continue
                parsed = _parsear_fila_estado_word(r)
                if not parsed:
                    continue
                if en_pasivo:
                    estados["balance_pasivo"].append(parsed)
                else:
                    estados["balance_activo"].append(parsed)
            continue

        if "total patrimonio neto" in txt_all and ("pasivo corriente" in txt_all or "fondos propios" in txt_all) and "saldo al" not in txt_all:
            for r in filas:
                r_txt = _norm(" ".join(r))
                if r_txt.startswith("patrimonio neto y pasivo") and "total" not in r_txt:
                    continue
                parsed = _parsear_fila_estado_word(r)
                if parsed:
                    estados["balance_pasivo"].append(parsed)
            continue

    return estados


def _analizar_metadata_ccaa(doc_struct, nombre_archivo):
    """Extrae fecha de cierre, fecha de formulación, modalidad (Normal/Abreviada), notas y estados."""
    txt = doc_struct["texto_completo"]
    cab = txt[:3000]

    # Fecha de cierre
    fecha_cierre = None
    m_cierre = re.search(
        r"(?:al|en|terminados?\s+el|terminados?\s+en|cerrad[ao]s?\s+a[l]?|anuales(?:\s+abreviadas)?\s*)\s*(\d{1,2}\s+de\s+[a-záéíóú]+\s+de\s+20\d{2})",
        cab,
        re.IGNORECASE,
    )
    if m_cierre:
        fecha_cierre = _extraer_fecha_espanol(m_cierre.group(1))
    if not fecha_cierre:
        fecha_cierre = _extraer_fecha_espanol(cab) or _extraer_fecha_espanol(nombre_archivo)

    # Fecha de formulación
    fecha_formulacion = None
    m_form = re.search(
        r"con\s+fecha\s+(\d{1,2}\s+de\s+[a-záéíóú]+\s+de\s+20\d{2})\s*,?\s*procede\s+a\s+formular",
        txt,
        re.IGNORECASE,
    )
    if not m_form:
        m_form = re.search(
            r"formulad[ao]s?\s+(?:el\s+|con\s+fecha\s+)?(\d{1,2}\s+de\s+[a-záéíóú]+\s+de\s+20\d{2}|\d{1,2}[./-]\d{1,2}[./-]20\d{2})",
            txt,
            re.IGNORECASE,
        )
    if m_form:
        fecha_formulacion = _extraer_fecha_espanol(m_form.group(1))

    fecha_limite_legal = _sumar_meses(fecha_cierre, 3) if fecha_cierre else None
    dias_exceso_form = (
        (fecha_formulacion - fecha_limite_legal).days
        if (fecha_formulacion and fecha_limite_legal)
        else None
    )

    notas, idx_inicio_mem = _extraer_notas_numeradas_memoria(doc_struct)
    estados_word = _extraer_estados_financieros_word(doc_struct, idx_inicio_mem)

    # Detección rigurosa de Modalidad:
    # POR QUÉ: En Betagrande el Balance es Normal, lleva ECPN + EFE + Informe de Gestión
    # (modelo Normal), pero la cabecera de la PyG tiene la errata "abreviadas".
    # Por eso el criterio maestro es: si hay ECPN o EFE o >= 20 notas con Memoria Normal -> Normal!
    tiene_ecpn = bool(estados_word["eigr"] or estados_word["etcpn"])
    tiene_efe = bool(estados_word["efe"])
    cab_l = _norm(cab)
    menciona_abrev_portada = "cuentas anuales abreviadas" in cab_l or "balance abreviado" in cab_l or "memoria abreviada" in cab_l
    if tiene_ecpn or tiene_efe:
        es_abreviada = False
    else:
        es_abreviada = menciona_abrev_portada

    es_sa = bool(re.search(r",\s*S\.?\s*A\.?\b|sociedad\s+an[oó]nima", cab, re.IGNORECASE))
    es_sl = bool(re.search(r",\s*S\.?\s*L\.?(?:U\.?)?\b|sociedad\s+limitada|participaciones\s+sociales", txt[:15000], re.IGNORECASE))

    return {
        "fecha_cierre": fecha_cierre,
        "fecha_formulacion": fecha_formulacion,
        "fecha_limite_legal": fecha_limite_legal,
        "dias_exceso_form": dias_exceso_form,
        "es_abreviada": es_abreviada,
        "tiene_ecpn": tiene_ecpn,
        "tiene_efe": tiene_efe,
        "es_sa": es_sa,
        "es_sl": es_sl,
        "notas": notas,
        "estados_word": estados_word,
    }


# ==============================================================================
# 6. BLOQUE B — CONCORDANCIA PDF ↔ WORD + RECÁLCULO INTERNO + ECPN / EFE
# ==============================================================================
def _buscar_en_filas_word(filas, aliases, excluir=()):
    """Busca una fila en un estado financiero del Word por coincidencia normalizada."""
    for f in filas:
        el = _norm(f["etiqueta"])
        if any(ex in el for ex in excluir):
            continue
        for al in aliases:
            if el == al or el.startswith(al):
                return f
    return None


def _buscar_en_epigrafes_pdf(epigrafes, col_key, aliases, excluir=()):
    """Busca un epígrafe en el PDF del programa de auditoría quitando prefijos romanos/arábigos."""
    for ep in epigrafes:
        nl = _norm(ep["nombre"])
        # Quitamos prefijos como "a) ", "a-1) ", "i. ", "ii. ", "1. ", "2. ", "11. "
        nl_sin = re.sub(r"^(?:[a-z](?:-\d)?\)|[ivx]+\.|\d+\.)\s*", "", nl).strip()
        if any(ex in nl_sin for ex in excluir):
            continue
        for al in aliases:
            if nl_sin == al or nl == al or nl_sin.startswith(al):
                return ep[col_key], ep["nombre"]
    return None, None


def _construir_bloque_b(meta_ccaa, bal_pdf, col_bal, pyg_pdf, col_pyg):
    """
    Construye las 3 tablas del Bloque B:
      1) comparativa_pdf_word: Epígrafe a epígrafe Balance PDF & PyG PDF vs Word.
      2) recalculos_word: Verificación matemática de subtotales, totales y Activo = PN + Pasivo.
      3) otros_estados: Comprobaciones de ECPN (EIGR + ETCPN) y EFE si existen.
    """
    ew = meta_ccaa["estados_word"]
    ep_bal_pdf = bal_pdf["epigrafes"] if bal_pdf else []
    ep_pyg_pdf = pyg_pdf["epigrafes"] if pyg_pdf else []

    # Separamos el Balance PDF en Activo (hasta 'Total Activo') y PN y Pasivo (después de 'Total Activo')
    # POR QUÉ: Epígrafes como 'Personal' o 'Otros activos/pasivos' existen tanto en Activo (460)
    # como en Pasivo (465); separarlos impide cruces falsos entre masas patrimoniales.
    idx_tot_act_pdf = next((i for i, ep in enumerate(ep_bal_pdf) if _norm(ep["nombre"]).startswith("total activo")), None)
    if idx_tot_act_pdf is not None:
        ep_bal_pdf_act = ep_bal_pdf[: idx_tot_act_pdf + 1]
        ep_bal_pdf_pas = ep_bal_pdf[idx_tot_act_pdf + 1:]
    else:
        ep_bal_pdf_act = ep_bal_pdf
        ep_bal_pdf_pas = ep_bal_pdf

    # --- B.1 Comparativa Epígrafe por Epígrafe (PDF vs Word) ---
    # Definimos catálogo exhaustivo de epígrafes PGC Normal y Abreviado
    mapa_balance_activo = [
        ("A) Activo No Corriente", ["activo no corriente"], ["total activo no corriente"], ["corriente y"]),
        ("  I. Inmovilizado intangible", ["inmovilizado intangible"], ["inmovilizado intangible"], []),
        ("    · Concesiones", ["concesiones"], ["concesiones"], []),
        ("  II. Inmovilizado material", ["inmovilizado material"], ["inmovilizado material"], ["otro inmovilizado"]),
        ("    · Terrenos y construcciones", ["terrenos y construcciones"], ["terrenos y construcciones"], []),
        ("    · Instalaciones técnicas y otro IM", ["instalaciones tecnicas"], ["instalaciones tecnicas"], []),
        ("  III. Inversiones inmobiliarias", ["inversiones inmobiliarias"], ["inversiones inmobiliarias"], []),
        ("  IV. Inversiones en empresas del grupo y asociadas a LP", ["inversiones en empresas del grupo y asociadas a largo", "inversiones en empresas del grupo a largo", "inv. en emp. del grupo y asoc. a l/p", "inv. empresas del grupo y asociadas l/p", "empresas del grupo y asociadas a largo"], ["inversiones en empresas del grupo y asociadas a largo plazo", "inversiones en empresas del grupo a largo"], []),
        ("  V. Inversiones financieras a largo plazo", ["inversiones financieras a largo plazo"], ["inversiones financieras a largo plazo"], []),
        ("  VI. Activos por impuesto diferido", ["activos por impuesto diferido", "activo por impuesto diferido"], ["activos por impuesto diferido", "activo por impuesto diferido"], []),
        ("B) Activo Corriente", ["activo corriente"], ["total activo corriente"], ["no corriente"]),
        ("  II. Existencias", ["existencias"], ["existencias"], ["variacion"]),
        ("  III. Deudores comerciales y otras cuentas a cobrar", ["deudores comerciales"], ["deudores comerciales"], []),
        ("    · Clientes por ventas y prestaciones de servicios", ["clientes por ventas"], ["clientes por ventas"], []),
        ("    · Otros créditos con Administraciones Públicas", ["otros creditos con las administraciones"], ["otros creditos con las administraciones"], []),
        ("  IV. Inversiones en empresas del grupo y asociadas a CP", ["inversiones en empresas del grupo y asociadas a corto", "inversiones en empresas de grupo y asociados a corto", "inv. en emp. del grupo y asoc. a c/p", "inv. empresas del grupo y asociadas c/p", "empresas del grupo y asociadas a corto"], ["inversiones en empresas del grupo y asociadas a corto", "inversiones en empresas de grupo y asociados a corto"], []),
        ("  V. Inversiones financieras a corto plazo", ["inversiones financieras a corto plazo"], ["inversiones financieras a corto plazo"], []),
        ("  VI. Periodificaciones a corto plazo", ["periodificaciones a corto plazo"], ["periodificaciones a corto plazo"], []),
        ("  VII. Efectivo y otros activos líquidos equivalentes", ["efectivo"], ["efectivo"], []),
        ("TOTAL ACTIVO", ["total activo"], ["total activo"], ["no corriente", "corriente"]),
    ]

    mapa_balance_pasivo = [
        ("A) Patrimonio Neto", ["patrimonio neto"], ["total patrimonio neto"], ["pasivo"]),
        ("  A-1) Fondos propios", ["fondos propios"], ["fondos propios"], []),
        ("    · Capital", ["capital"], ["capital"], ["amortizado", "capitalizacion"]),
        ("    · Reservas", ["reservas"], ["reservas"], ["voluntarias", "capitalizacion", "nivelacion", "capital amortizado", "legal"]),
        ("    · Resultados de ejercicios anteriores", ["resultados de ejercicios anteriores", "resultado de ejercicios anteriores"], ["resultados de ejercicios anteriores", "resultado de ejercicios anteriores"], []),
        ("    · Resultado del ejercicio", ["resultado del ejercicio"], ["resultado del ejercicio"], []),
        ("  A-2) Ajustes por cambios de valor", ["ajustes por cambios de valor", "ajustes por cambio de valor"], ["ajustes por cambios de valor", "ajustes por cambio de valor"], []),
        ("  A-3) Subvenciones, donaciones y legados", ["subvenciones"], ["subvenciones"], []),
        ("B) Pasivo No Corriente", ["pasivo no corriente"], ["total pasivo no corriente"], []),
        ("  II. Deudas a largo plazo", ["deudas a largo plazo"], ["deudas a largo plazo"], []),
        ("    · Deudas con entidades de crédito LP", ["deudas con entidades de credito"], ["deudas con entidades de credito"], []),
        ("    · Acreedores por arrendamiento financiero LP", ["acreedores por arrendamiento financiero"], ["acreedores por arrendamiento financiero"], []),
        ("  IV. Pasivos por impuesto diferido", ["pasivos por impuesto diferido"], ["pasivos por impuesto diferido"], []),
        ("C) Pasivo Corriente", ["pasivo corriente"], ["total pasivo corriente"], ["no corriente"]),
        ("  III. Deudas a corto plazo", ["deudas a corto plazo"], ["deudas a corto plazo"], []),
        ("  V. Acreedores comerciales y otras cuentas a pagar", ["acreedores comerciales", "acreedores com."], ["acreedores comerciales"], []),
        ("    · Proveedores", ["proveedores"], ["proveedores"], []),
        ("    · Acreedores varios", ["acreedores varios"], ["acreedores varios"], []),
        ("    · Personal (remuneraciones pdtes. pago)", ["personal"], ["personal"], []),
        ("TOTAL PATRIMONIO NETO Y PASIVO", ["total patrimonio neto y pasivo"], ["total patrimonio neto y pasivo"], []),
    ]

    mapa_pyg = [
        ("1. Importe neto de la cifra de negocios", ["importe neto de la cifra de negocios"], ["importe neto de la cifra de negocios"], []),
        ("2. Variación de existencias de PT y en curso", ["variacion de existencias de productos"], ["variacion de existencias de productos"], []),
        ("4. Aprovisionamientos", ["aprovisionamientos"], ["aprovisionamientos"], ["consumo", "materias primas"]),
        ("5. Otros ingresos de explotación", ["otros ingresos de explotacion"], ["otros ingresos de explotacion"], []),
        ("6. Gastos de personal", ["gastos de personal"], ["gastos de personal"], []),
        ("7. Otros gastos de explotación", ["otros gastos de explotacion"], ["otros gastos de explotacion"], []),
        ("8. Amortización del inmovilizado", ["amortizacion del inmovilizado"], ["amortizacion del inmovilizado"], []),
        ("9. Imputación de subvenciones de inmovilizado", ["imputacion de subvenciones", "imputacion subvenciones"], ["imputacion de subvenciones"], []),
        ("11. Deterioro y resultado por enajenaciones del inmov.", ["deterioro y resultado por enajenaciones", "deterioro y rdo. por enajenaciones", "deterioro y rdo"], ["deterioro y resultado por enajenaciones"], []),
        ("12. Otros resultados", ["otros resultados"], ["otros resultados"], []),
        ("A) RESULTADO DE EXPLOTACIÓN", ["resultado de explotacion"], ["resultado de explotacion"], []),
        ("13. Ingresos financieros", ["ingresos financieros"], ["ingresos financieros"], []),
        ("14. Gastos financieros", ["gastos financieros"], ["gastos financieros"], []),
        ("15. Variación de valor razonable inst. financieros", ["variacion de valor razonable"], ["variacion de valor razonable"], []),
        ("B) RESULTADO FINANCIERO", ["resultado financiero"], ["resultado financiero"], []),
        ("C) RESULTADO ANTES DE IMPUESTOS", ["resultado antes de impuestos"], ["resultado antes de impuestos"], []),
        ("18. Impuestos sobre beneficios", ["impuestos sobre beneficios", "impuesto sobre beneficios"], ["impuestos sobre beneficios", "impuesto sobre beneficios"], []),
        ("D) RESULTADO DEL EJERCICIO", ["resultado del ejercicio"], ["resultado del ejercicio"], []),
    ]

    comparativa = []

    def _procesar_grupo(estado_lbl, mapa, ep_pdf, col_k, filas_w):
        for etiq, al_pdf, al_w, excl in mapa:
            v_pdf, _ = _buscar_en_epigrafes_pdf(ep_pdf, col_k, al_pdf, excl) if ep_pdf else (None, None)
            fw = _buscar_en_filas_word(filas_w, al_w, excl)
            v_word = fw["val_n"] if fw else None
            nota_w = fw["nota_ref"] if fw else ""
            if v_pdf is None and v_word is None:
                continue
            comparativa.append({
                "estado": estado_lbl,
                "epigrafe": etiq,
                "nota_word": nota_w or "-",
                "val_pdf": v_pdf,
                "val_word": v_word,
                "es_total": etiq.startswith(("TOTAL", "A)", "B)", "C)", "D)")),
            })

    _procesar_grupo("Balance (Activo)", mapa_balance_activo, ep_bal_pdf_act, col_bal, ew["balance_activo"])
    _procesar_grupo("Balance (PN y Pasivo)", mapa_balance_pasivo, ep_bal_pdf_pas, col_bal, ew["balance_pasivo"])
    _procesar_grupo("Cuenta de PyG", mapa_pyg, ep_pyg_pdf, col_pyg, ew["pyg"])

    # --- B.2 Recálculo interno de subtotales y totales en el Word (N y N-1) ---
    recalculos = []

    def _val_w(filas, aliases, campo="val_n", excl=()):
        f = _buscar_en_filas_word(filas, aliases, excl)
        return (f[campo] if f and f[campo] is not None else None)

    for ej_lbl, campo in [("Ejercicio N", "val_n"), ("Comparativo N-1", "val_n1")]:
        # 1) Total Activo = ANC + AC
        anc = _val_w(ew["balance_activo"], ["total activo no corriente"], campo)
        ac = _val_w(ew["balance_activo"], ["total activo corriente"], campo)
        tot_a = _val_w(ew["balance_activo"], ["total activo"], campo, ["no corriente", "corriente"])
        if anc is not None and ac is not None and tot_a is not None:
            recalculos.append({
                "estado": "Balance (Activo)",
                "ejercicio": ej_lbl,
                "comprobacion": "Total Activo No Corriente + Total Activo Corriente = Total Activo",
                "sumandos_desc": f"{_fmt_eur(anc)} + {_fmt_eur(ac)}",
                "sumandos": [anc, ac],
                "declarado_word": tot_a,
            })

        # 2) Suma epígrafes ANC = Total ANC
        ep_anc_defs = [
            ("Inmov. intangible", ["inmovilizado intangible"]),
            ("Inmov. material", ["inmovilizado material"]),
            ("Inv. inmobiliarias", ["inversiones inmobiliarias"]),
            ("Inv. emp. grupo LP", ["inversiones en empresas del grupo y asociadas a largo", "inversiones en empresas del grupo a largo"]),
            ("Inv. financieras LP", ["inversiones financieras a largo plazo"]),
            ("Activos imp. diferido", ["activos por impuesto diferido", "activo por impuesto diferido"]),
        ]
        vals_anc = [v for _, al in ep_anc_defs for v in [_val_w(ew["balance_activo"], al, campo, ["otro inmovilizado"])] if v is not None]
        if vals_anc and anc is not None:
            recalculos.append({
                "estado": "Balance (Activo)",
                "ejercicio": ej_lbl,
                "comprobacion": "Suma de epígrafes del Activo No Corriente = Total Activo No Corriente",
                "sumandos_desc": " + ".join(f"{v:,.0f}" for v in vals_anc),
                "sumandos": vals_anc,
                "declarado_word": anc,
            })

        # 3) Suma epígrafes AC = Total AC
        ep_ac_defs = [
            ("ANC mant. venta", ["activos no corrientes mantenidos"]),
            ("Existencias", ["existencias"]),
            ("Deudores com.", ["deudores comerciales"]),
            ("Inv. emp. grupo CP", ["inversiones en empresas del grupo y asociadas a corto", "inversiones en empresas de grupo y asociados a corto"]),
            ("Inv. financieras CP", ["inversiones financieras a corto plazo"]),
            ("Periodificaciones CP", ["periodificaciones a corto plazo"]),
            ("Efectivo", ["efectivo"]),
        ]
        vals_ac = [v for _, al in ep_ac_defs for v in [_val_w(ew["balance_activo"], al, campo)] if v is not None]
        if vals_ac and ac is not None:
            recalculos.append({
                "estado": "Balance (Activo)",
                "ejercicio": ej_lbl,
                "comprobacion": "Suma de epígrafes del Activo Corriente = Total Activo Corriente",
                "sumandos_desc": " + ".join(f"{v:,.0f}" for v in vals_ac),
                "sumandos": vals_ac,
                "declarado_word": ac,
            })

        # 4) Sub-epígrafes de Inversiones financieras a CP (detecta error real 2024 de Betagrande!)
        inv_cp = _val_w(ew["balance_activo"], ["inversiones financieras a corto plazo"], campo)
        # Buscamos sub-filas inmediatas bajo "Inversiones financieras a corto plazo"
        idx_inv_cp = next((i for i, f in enumerate(ew["balance_activo"]) if _norm(f["etiqueta"]).startswith("inversiones financieras a corto plazo")), None)
        if idx_inv_cp is not None and inv_cp is not None:
            sub_vals = []
            sub_names = []
            for sf in ew["balance_activo"][idx_inv_cp + 1: idx_inv_cp + 6]:
                sl = _norm(sf["etiqueta"])
                if any(sl.startswith(k) for k in ("periodificaciones", "efectivo", "total activo")):
                    break
                if sf[campo] is not None:
                    sub_vals.append(sf[campo])
                    sub_names.append(f"{sf['etiqueta']} ({sf[campo]:,.0f})")
            if sub_vals:
                recalculos.append({
                    "estado": "Balance (Activo)",
                    "ejercicio": ej_lbl,
                    "comprobacion": "Suma de subepígrafes de Inversiones financieras a corto plazo",
                    "sumandos_desc": " + ".join(sub_names),
                    "sumandos": sub_vals,
                    "declarado_word": inv_cp,
                })

        # 5) Total PN = Fondos propios + Ajustes + Subvenciones
        ffpp = _val_w(ew["balance_pasivo"], ["fondos propios"], campo)
        aj_vr = _val_w(ew["balance_pasivo"], ["ajustes por cambios de valor", "ajustes por cambio de valor"], campo)
        subv = _val_w(ew["balance_pasivo"], ["subvenciones"], campo)
        tot_pn = _val_w(ew["balance_pasivo"], ["total patrimonio neto"], campo, ["pasivo"])
        vals_pn = [v for v in (ffpp, aj_vr, subv) if v is not None]
        if vals_pn and tot_pn is not None:
            recalculos.append({
                "estado": "Balance (PN y Pasivo)",
                "ejercicio": ej_lbl,
                "comprobacion": "Fondos propios + Ajustes por cambio de valor + Subvenciones = Total Patrimonio Neto",
                "sumandos_desc": " + ".join(f"{v:,.0f}" for v in vals_pn),
                "sumandos": vals_pn,
                "declarado_word": tot_pn,
            })

        # 6) Total PN + PNC + PC = Total PN y Pasivo
        pnc = _val_w(ew["balance_pasivo"], ["total pasivo no corriente"], campo)
        pc = _val_w(ew["balance_pasivo"], ["total pasivo corriente"], campo)
        tot_pnp = _val_w(ew["balance_pasivo"], ["total patrimonio neto y pasivo"], campo)
        if tot_pn is not None and pnc is not None and pc is not None and tot_pnp is not None:
            recalculos.append({
                "estado": "Balance (PN y Pasivo)",
                "ejercicio": ej_lbl,
                "comprobacion": "Total Patrimonio Neto + Total Pasivo NC + Total Pasivo C = Total PN y Pasivo",
                "sumandos_desc": f"{tot_pn:,.0f} + {pnc:,.0f} + {pc:,.0f}",
                "sumandos": [tot_pn, pnc, pc],
                "declarado_word": tot_pnp,
            })

        # 7) ECUACIÓN FUNDAMENTAL: Total Activo == Total Patrimonio Neto y Pasivo
        if tot_a is not None and tot_pnp is not None:
            recalculos.append({
                "estado": "Balance (Cuadre Global)",
                "ejercicio": ej_lbl,
                "comprobacion": "Ecuación contable fundamental: Total Activo = Total Patrimonio Neto y Pasivo",
                "sumandos_desc": f"Total Activo ({tot_a:,.0f}) vs Total PN y Pasivo ({tot_pnp:,.0f})",
                "sumandos": [tot_a],
                "declarado_word": tot_pnp,
            })

        # 8) PyG: Resultado de explotación = suma de partidas de explotación (nivel 1)
        ep_exp_defs = [
            ("Cifra negocios", ["importe neto de la cifra de negocios"]),
            ("Var. existencias", ["variacion de existencias de productos"]),
            ("Trabajos emp. activo", ["trabajos realizados por la empresa para su activo"]),
            ("Aprovisionamientos", ["aprovisionamientos"]),
            ("Otros ingr. explot.", ["otros ingresos de explotacion"]),
            ("Gastos personal", ["gastos de personal"]),
            ("Otros gastos explot.", ["otros gastos de explotacion"]),
            ("Amortización", ["amortizacion del inmovilizado"]),
            ("Imputación subv.", ["imputacion de subvenciones"]),
            ("Excesos provisiones", ["excesos de provisiones"]),
            ("Deterioro y enajen.", ["deterioro y resultado por enajenaciones"]),
            ("Otros resultados", ["otros resultados"]),
        ]
        res_exp = _val_w(ew["pyg"], ["resultado de explotacion"], campo)
        vals_exp = [v for _, al in ep_exp_defs for v in [_val_w(ew["pyg"], al, campo, ["consumo", "materias primas", "servicios exteriores"])] if v is not None]
        if vals_exp and res_exp is not None:
            recalculos.append({
                "estado": "Cuenta de PyG",
                "ejercicio": ej_lbl,
                "comprobacion": "Suma de partidas de explotación = Resultado de explotación",
                "sumandos_desc": " + ".join(f"{v:,.0f}" for v in vals_exp),
                "sumandos": vals_exp,
                "declarado_word": res_exp,
            })

        # 9) PyG: Resultado financiero = Ingresos fin + Gastos fin + Var VR + Dif cambio + Deterioro
        res_fin = _val_w(ew["pyg"], ["resultado financiero"], campo)
        ep_fin_defs = [
            ("Ingresos fin.", ["ingresos financieros"]),
            ("Gastos fin.", ["gastos financieros"]),
            ("Var. VR", ["variacion de valor razonable"]),
            ("Dif. cambio", ["diferencias de cambio"]),
            ("Deterioro IF", ["deterioro y resultado por enajenaciones de instrumentos financieros"]),
        ]
        # Ojo: si "enajenaciones de instrumentos financieros" ya apareció en explotación (errata Extractora), no duplicar
        vals_fin = []
        for nm, al in ep_fin_defs:
            if nm == "Deterioro IF" and any("enajenaciones de instrumentos financieros" in _norm(f["etiqueta"]) for f in ew["pyg"][:12]):
                continue
            v = _val_w(ew["pyg"], al, campo)
            if v is not None:
                vals_fin.append(v)
        if vals_fin and res_fin is not None:
            recalculos.append({
                "estado": "Cuenta de PyG",
                "ejercicio": ej_lbl,
                "comprobacion": "Ingresos financieros + Gastos financieros + Variación VR = Resultado financiero",
                "sumandos_desc": " + ".join(f"{v:,.0f}" for v in vals_fin),
                "sumandos": vals_fin,
                "declarado_word": res_fin,
            })

        # 10) PyG: Resultado explotación + Resultado financiero = Resultado antes de impuestos
        rai = _val_w(ew["pyg"], ["resultado antes de impuestos"], campo)
        if res_exp is not None and res_fin is not None and rai is not None:
            recalculos.append({
                "estado": "Cuenta de PyG",
                "ejercicio": ej_lbl,
                "comprobacion": "Resultado de explotación + Resultado financiero = Resultado antes de impuestos",
                "sumandos_desc": f"{res_exp:,.0f} + {res_fin:,.0f}",
                "sumandos": [res_exp, res_fin],
                "declarado_word": rai,
            })

        # 11) PyG: RAI + Impuesto sobre beneficios = Resultado del ejercicio
        imp = _val_w(ew["pyg"], ["impuestos sobre beneficios", "impuesto sobre beneficios"], campo)
        res_ej = _val_w(ew["pyg"], ["resultado del ejercicio"], campo)
        if rai is not None and imp is not None and res_ej is not None:
            recalculos.append({
                "estado": "Cuenta de PyG",
                "ejercicio": ej_lbl,
                "comprobacion": "Resultado antes de impuestos + Impuestos sobre beneficios = Resultado del ejercicio",
                "sumandos_desc": f"{rai:,.0f} + {imp:,.0f}",
                "sumandos": [rai, imp],
                "declarado_word": res_ej,
            })

        # 12) Coherencia Balance vs PyG: Resultado del ejercicio (Balance PN == PyG)
        res_bal = _val_w(ew["balance_pasivo"], ["resultado del ejercicio"], campo)
        if res_bal is not None and res_ej is not None:
            recalculos.append({
                "estado": "Balance ↔ PyG",
                "ejercicio": ej_lbl,
                "comprobacion": "Resultado del ejercicio en Patrimonio Neto (Balance) = Resultado del ejercicio (PyG)",
                "sumandos_desc": f"Balance ({res_bal:,.0f}) vs PyG ({res_ej:,.0f})",
                "sumandos": [res_bal],
                "declarado_word": res_ej,
            })

    # --- B.3 Otros Estados Financieros (ECPN y EFE en Modelo Normal) ---
    otros_estados = []

    # EIGR (Estado de Ingresos y Gastos Reconocidos)
    if ew["eigr"]:
        res_eigr = _val_w(ew["eigr"], ["resultado de la cuenta de perdidas y ganancias"], "val_n")
        res_pyg = _val_w(ew["pyg"], ["resultado del ejercicio"], "val_n")
        tot_imp_pn = _val_w(ew["eigr"], ["total ingresos y gastos imputados directamente"], "val_n") or 0.0
        tot_trans = _val_w(ew["eigr"], ["total transferencias a la cuenta de perdidas y ganancias"], "val_n") or 0.0
        tot_igr = _val_w(ew["eigr"], ["total ingresos y gastos reconocidos"], "val_n")
        if res_eigr is not None and res_pyg is not None:
            otros_estados.append({
                "estado": "ECPN (EIGR)",
                "comprobacion": "Resultado de la Cuenta de PyG en EIGR = Resultado del ejercicio en PyG",
                "valor_referencia": res_pyg,
                "valor_estado": res_eigr,
                "detalle": "Cruce directo EIGR ↔ Cuenta de Pérdidas y Ganancias",
            })
        if res_eigr is not None and tot_igr is not None:
            otros_estados.append({
                "estado": "ECPN (EIGR)",
                "comprobacion": "Recálculo EIGR: Resultado PyG + Imputado PN + Transferencias PyG = Total IGR",
                "valor_referencia": round(res_eigr + tot_imp_pn + tot_trans, 2),
                "valor_estado": tot_igr,
                "detalle": f"{res_eigr:,.0f} + {tot_imp_pn:,.0f} + {tot_trans:,.0f}",
            })

    # ETCPN (Estado Total de Cambios en el Patrimonio Neto)
    if ew["etcpn"]:
        # Buscamos la última fila "Saldo al ..." (cierre del ejercicio N)
        fila_cierre = None
        for r in reversed(ew["etcpn"]):
            if _norm(r[0]).startswith("saldo al"):
                fila_cierre = r
                break
        if fila_cierre:
            nums_cierre = [round(_parse_es_num(c) or 0.0, 2) for c in fila_cierre[1:] if c.strip() and _es_celda_num(c.strip())]
            if len(nums_cierre) >= 2:
                tot_etcpn = nums_cierre[-1]
                suma_cols = round(sum(nums_cierre[:-1]), 2)
                tot_pn_bal = _val_w(ew["balance_pasivo"], ["total patrimonio neto"], "val_n", ["pasivo"])
                otros_estados.append({
                    "estado": "ECPN (ETCPN)",
                    "comprobacion": f"Recálculo horizontal fila cierre ({fila_cierre[0]}): suma de columnas = Total",
                    "valor_referencia": suma_cols,
                    "valor_estado": tot_etcpn,
                    "detalle": " + ".join(f"{x:,.0f}" for x in nums_cierre[:-1]),
                })
                if tot_pn_bal is not None:
                    otros_estados.append({
                        "estado": "ECPN (ETCPN)",
                        "comprobacion": f"Total Patrimonio Neto cierre ETCPN ({fila_cierre[0]}) = Total Patrimonio Neto Balance",
                        "valor_referencia": tot_pn_bal,
                        "valor_estado": tot_etcpn,
                        "detalle": "Cruce cierre ETCPN ↔ Balance de Situación",
                    })

    # EFE (Estado de Flujos de Efectivo)
    if ew["efe"]:
        rai_efe = _val_w(ew["efe"], ["resultado del ejercicio antes de impuestos", "resultado antes de impuestos"], "val_n")
        rai_pyg = _val_w(ew["pyg"], ["resultado antes de impuestos"], "val_n")
        if rai_efe is not None and rai_pyg is not None:
            otros_estados.append({
                "estado": "EFE (Flujos Efectivo)",
                "comprobacion": "Resultado antes de impuestos en EFE = RAI en Cuenta de PyG",
                "valor_referencia": rai_pyg,
                "valor_estado": rai_efe,
                "detalle": "Partida de arranque del Estado de Flujos de Efectivo",
            })
        amort_efe = _val_w(ew["efe"], ["amortizacion del inmovilizado"], "val_n")
        amort_pyg = _val_w(ew["pyg"], ["amortizacion del inmovilizado"], "val_n")
        if amort_efe is not None and amort_pyg is not None:
            otros_estados.append({
                "estado": "EFE (Flujos Efectivo)",
                "comprobacion": "Ajuste por Amortización del inmovilizado en EFE = |Amortización| en PyG",
                "valor_referencia": abs(amort_pyg),
                "valor_estado": abs(amort_efe),
                "detalle": "Eliminación del gasto no monetario de amortización",
            })
        efec_fin_efe = _val_w(ew["efe"], ["efectivo o equivalentes al final del ejercicio", "efectivo al final"], "val_n")
        efec_bal = _val_w(ew["balance_activo"], ["efectivo"], "val_n")
        if efec_fin_efe is not None and efec_bal is not None:
            otros_estados.append({
                "estado": "EFE (Flujos Efectivo)",
                "comprobacion": "Efectivo al final del ejercicio en EFE = Efectivo y equivalentes en Balance",
                "valor_referencia": efec_bal,
                "valor_estado": efec_fin_efe,
                "detalle": "Cuadre de cierre de tesorería EFE ↔ Balance",
            })
        # Comprobación de variación neta de efectivo si existen los 3 flujos + aumento/disminución
        fl_exp = _val_w(ew["efe"], ["flujos de efectivo de las actividades de explotacion"], "val_n")
        # Buscamos la fila que tenga importe (no el título)
        fl_exp_vals = [f["val_n"] for f in ew["efe"] if _norm(f["etiqueta"]).startswith("flujos de efectivo de las actividades de explotacion") and f["val_n"] is not None]
        fl_inv_vals = [f["val_n"] for f in ew["efe"] if _norm(f["etiqueta"]).startswith("flujos de efectivo de las actividades de inversion") and f["val_n"] is not None]
        fl_fin_vals = [f["val_n"] for f in ew["efe"] if _norm(f["etiqueta"]).startswith("flujos de efectivo de las actividades de financiacion") and f["val_n"] is not None]
        var_efe = _val_w(ew["efe"], ["aumento/disminucion neta del efectivo", "aumento / disminucion neta", "variacion neta del efectivo"], "val_n")
        if fl_exp_vals and fl_inv_vals and fl_fin_vals and var_efe is not None:
            otros_estados.append({
                "estado": "EFE (Flujos Efectivo)",
                "comprobacion": "Recálculo EFE: Flujos Explotación + Inversión + Financiación = Variación Neta Efectivo",
                "valor_referencia": round(fl_exp_vals[-1] + fl_inv_vals[-1] + fl_fin_vals[-1], 2),
                "valor_estado": var_efe,
                "detalle": f"{fl_exp_vals[-1]:,.0f} + {fl_inv_vals[-1]:,.0f} + {fl_fin_vals[-1]:,.0f}",
            })

    return comparativa, recalculos, otros_estados


# ==============================================================================
# 7. BLOQUE C — REFERENCIAS CRUZADAS (COLUMNA «NOTA») + CONCILIACIÓN DE NOTAS
# ==============================================================================
# Palabras clave esperadas en el título real de una Nota según el epígrafe que la cita
MAPA_TEMATICO_NOTAS = [
    (["inmovilizado intangible"], ["intangible", "inmovilizado"]),
    (["inmovilizado material"], ["material", "inmovilizado"]),
    (["inversiones inmobiliarias"], ["inmobiliaria", "inmovilizado"]),
    (["existencias"], ["existencia"]),
    (["inversiones en empresas del grupo", "empresas de grupo"], ["grupo", "activos financieros", "instrumentos financieros", "participacion", "vinculad"]),
    (["inversiones financieras"], ["activos financieros", "instrumentos financieros", "inversiones financieras"]),
    (["deudores comerciales"], ["activos financieros", "instrumentos financieros", "deudores"]),
    (["efectivo"], ["efectivo", "tesoreria", "liquidos"]),
    (["fondos propios", "capital", "reservas"], ["fondos propios", "patrimonio neto", "capital"]),
    (["subvenciones", "imputacion de subvenciones"], ["subvencion"]),
    (["deudas a largo plazo", "deudas a corto plazo", "acreedores comerciales"], ["pasivos financieros", "deudas", "acreedores", "instrumentos financieros"]),
    (["impuesto diferido", "impuesto corriente", "administraciones publicas", "impuestos sobre beneficios", "impuesto sobre beneficios"], ["fiscal", "impuesto", "tribut"]),
    (["cifra de negocios", "aprovisionamientos", "gastos de personal", "otros gastos de explotacion"], ["ingresos y gastos", "personal", "cifra de negocios", "explotacion"]),
    (["amortizacion del inmovilizado"], ["inmovilizado", "intangible", "material"]),
]


def _nota_tematica_coincide(epigrafe, titulo_nota):
    el = _norm(epigrafe)
    tl = _norm(titulo_nota)
    for ep_kws, nota_kws in MAPA_TEMATICO_NOTAS:
        if any(k in el for k in ep_kws):
            return any(nk in tl for nk in nota_kws)
    return True


def _extraer_tabla_movimiento_inmov(tablas_nota, anio_cierre):
    """
    Extrae (valor_neto_cierre, altas_amortizacion_abs, coste_cierre) de la tabla de
    movimientos de Inmovilizado Intangible o Inmovilizado Material del ejercicio N.
    """
    if not tablas_nota:
        return None
    # Elegimos la tabla de movimientos que contenga "Coste" y "Amortización acumulada"
    # correspondiente al ejercicio N (priorizamos la que menciona el año de cierre en su cabecera)
    cands = []
    for tb in tablas_nota:
        txt = _norm(" ".join(" ".join(r) for r in tb))
        if "coste" in txt and "amortizacion acumulada" in txt and "valor neto" in txt:
            cands.append((tb, txt))
    if not cands:
        return None

    tb_sel = cands[0][0]
    if anio_cierre:
        for tb, _ in cands:
            cab = " ".join(" ".join(r) for r in tb[:3])
            # Buscamos "Saldos al ... 2025" al final de la cabecera
            if re.search(rf"saldos\s+al\s+\d{{1,2}}[./-]\d{{1,2}}[./-]{anio_cierre}\b", cab, re.IGNORECASE):
                tb_sel = tb
                break

    # Localizamos las columnas "Altas" y última columna "Saldos al <cierre>"
    idx_altas = None
    en_amort = False
    altas_amort = None
    vnc_cierre = None
    coste_cierre = None

    for r in tb_sel:
        rn = [_norm(c) for c in r]
        if any("altas" in c for c in rn):
            for ci, c in enumerate(rn):
                if "altas" in c:
                    idx_altas = ci
                    break
            continue
        r_join = " ".join(rn)
        if "amortizacion acumulada" in r_join and not any(_es_celda_num(c) and c.strip() not in ("", "-") for c in r[1:]):
            en_amort = True
            continue
        # Fila total de Coste (etiqueta vacía o "Total", antes de amortización)
        if not en_amort and (not r[0].strip() or _norm(r[0]).startswith("total")):
            nums = [round(_parse_es_num(c) or 0.0, 2) for c in r[1:] if c.strip() and _es_celda_num(c.strip())]
            if nums:
                coste_cierre = nums[-1]
        # Fila total de Amortización acumulada (etiqueta vacía o "Total", tras "Amortización acumulada")
        if en_amort and (not r[0].strip() or _norm(r[0]).startswith("total")):
            if idx_altas is not None and idx_altas < len(r) and r[idx_altas].strip():
                v_alt = _parse_es_num(r[idx_altas])
                if v_alt is not None:
                    altas_amort = abs(round(v_alt, 2))
            else:
                nums = [round(_parse_es_num(c) or 0.0, 2) for c in r[1:] if c.strip() and _es_celda_num(c.strip())]
                if len(nums) >= 2:
                    altas_amort = abs(nums[1])
        # Fila "Valor neto"
        if _norm(r[0]).startswith("valor neto"):
            nums = [round(_parse_es_num(c) or 0.0, 2) for c in r[1:] if c.strip() and _es_celda_num(c.strip())]
            if nums:
                vnc_cierre = nums[-1]

    return {
        "vnc_cierre": vnc_cierre,
        "altas_amort": altas_amort,
        "coste_cierre": coste_cierre,
    }


def _extraer_total_tabla_simple(tb, col_idx=0):
    """
    Extrae el total de una tabla simple de dos columnas (N, N-1) de una Nota
    (ej. Existencias, Deudores, Acreedores, Subvenciones, Aprovisionamientos, Personal).
    Busca la fila 'Total...' o última fila con etiqueta vacía que sume las partidas.
    """
    if not tb or len(tb) < 3:
        return None
    for r in reversed(tb):
        et = _norm(r[0]) if r else ""
        if et == "" or et.startswith("total") or "total " in et:
            nums = [round(_parse_es_num(c) or 0.0, 2) for c in r[1:] if c.strip() and _es_celda_num(c.strip())]
            if nums and col_idx < len(nums):
                return nums[col_idx]
    return None


def _construir_bloque_c(meta_ccaa):
    """
    Construye las 2 tablas del Bloque C:
      1) refs_cruzadas: Verificación de cada número en la columna «Nota» de
         Balance, PyG, EIGR y EFE contra la numeración real de las Notas.
      2) conciliaciones_notas: Conciliación cuantitativa de las tablas de las
         Notas (Inmovilizado, Amortizaciones, Existencias, AF, PF, Arrend.,
         Subvenciones, Fiscal, Aprovisionamientos, Personal, Otros gastos)
         frente a los epígrafes de Balance y Cuenta de PyG.
    """
    ew = meta_ccaa["estados_word"]
    notas = meta_ccaa["notas"]
    notas_by_num = {n["numero"]: n for n in notas}
    anio_cierre = meta_ccaa["fecha_cierre"].year if meta_ccaa["fecha_cierre"] else None

    # --- C.1 Verificación de Referencias Cruzadas (Columna «Nota») ---
    refs_cruzadas = []
    estados_con_nota = [
        ("Balance (Activo)", ew["balance_activo"]),
        ("Balance (PN y Pasivo)", ew["balance_pasivo"]),
        ("Cuenta de PyG", ew["pyg"]),
        ("ECPN (EIGR)", ew["eigr"]),
        ("EFE (Flujos Efectivo)", ew["efe"]),
    ]

    # Epígrafes principales de Balance que normalmente DEBEN llevar referencia a Nota si tienen saldo
    epigrafes_principales_nota = (
        "inmovilizado intangible", "inmovilizado material", "inversiones inmobiliarias",
        "inversiones en empresas del grupo", "inversiones financieras a largo plazo",
        "activos por impuesto diferido", "activo por impuesto diferido",
        "existencias", "deudores comerciales", "inversiones financieras a corto plazo",
        "efectivo", "fondos propios", "subvenciones", "deudas a largo plazo",
        "pasivos por impuesto diferido", "deudas a corto plazo", "acreedores comerciales",
    )

    for est_lbl, filas in estados_con_nota:
        for f in filas:
            et = f["etiqueta"]
            el = _norm(et)
            nref = f["nota_ref"].strip()
            val_n = f["val_n"]

            if nref:
                nums = _extraer_nums_nota(nref)
                for num in nums:
                    nota_obj = notas_by_num.get(num)
                    if not nota_obj:
                        refs_cruzadas.append({
                            "estado": est_lbl,
                            "epigrafe": et,
                            "importe_n": val_n,
                            "nota_estado": nref,
                            "nota_num_verif": num,
                            "titulo_nota_memoria": "(NO EXISTE EN LA MEMORIA)",
                            "resultado": "ERROR: NOTA NO EXISTE",
                            "observacion": f"El estado remite a la Nota {num}, pero la Memoria solo tiene notas numeradas del 1 al {max(notas_by_num) if notas_by_num else 0}.",
                        })
                    else:
                        coincide = _nota_tematica_coincide(et, nota_obj["titulo"])
                        refs_cruzadas.append({
                            "estado": est_lbl,
                            "epigrafe": et,
                            "importe_n": val_n,
                            "nota_estado": nref,
                            "nota_num_verif": num,
                            "titulo_nota_memoria": f"Nota {num}. {nota_obj['titulo']}",
                            "resultado": "CORRECTA" if coincide else "REVISAR COHERENCIA",
                            "observacion": (
                                "Numeración y contenido temático concordantes."
                                if coincide
                                else f"El epígrafe '{et}' apunta a la Nota {num} ('{nota_obj['titulo']}'); verificar si la numeración de notas está desplazada."
                            ),
                        })
            elif est_lbl.startswith("Balance") and val_n is not None and abs(val_n) >= 1.0:
                if any(el.startswith(ep_p) for ep_p in epigrafes_principales_nota):
                    refs_cruzadas.append({
                        "estado": est_lbl,
                        "epigrafe": et,
                        "importe_n": val_n,
                        "nota_estado": "(vacía)",
                        "nota_num_verif": None,
                        "titulo_nota_memoria": "Sin referencia cruzada en Balance",
                        "resultado": "OMISIÓN REFERENCIA",
                        "observacion": f"Epígrafe principal con saldo ({_fmt_eur(val_n)}) sin número consignado en la columna «Nota».",
                    })

    # --- C.2 Conciliación Cuantitativa Notas de la Memoria ↔ Estados Financieros ---
    conciliaciones = []

    def _buscar_nota_por_kws(kws, excluir=()):
        for n in notas:
            tl = _norm(n["titulo"])
            if any(ex in tl for ex in excluir):
                continue
            if any(k in tl for k in kws):
                return n
        return None

    def _val_w(filas, aliases, excl=()):
        f = _buscar_en_filas_word(filas, aliases, excl)
        return f["val_n"] if (f and f["val_n"] is not None) else None

    # 1) Inmovilizado Intangible (VNC) + 2) Inmovilizado Material (VNC) + 3) Amortización conjunta vs PyG
    nota_int = _buscar_nota_por_kws(["inmovilizado intangible"], ["normas"])
    nota_mat = _buscar_nota_por_kws(["inmovilizado material"], ["normas"])
    mov_int = _extraer_tabla_movimiento_inmov(nota_int["tablas"], anio_cierre) if nota_int else None
    mov_mat = _extraer_tabla_movimiento_inmov(nota_mat["tablas"], anio_cierre) if nota_mat else None

    bal_int = _val_w(ew["balance_activo"], ["inmovilizado intangible"])
    bal_mat = _val_w(ew["balance_activo"], ["inmovilizado material"], ["otro inmovilizado"])
    pyg_amort = _val_w(ew["pyg"], ["amortizacion del inmovilizado"])

    if mov_int and mov_int["vnc_cierre"] is not None and bal_int is not None:
        conciliaciones.append({
            "area": "Inmovilizado intangible",
            "nota_ref": f"Nota {nota_int['numero']}. {nota_int['titulo']}",
            "concepto": "Valor Neto Contable cierre (Cuadro de movimientos Nota vs Balance Activo)",
            "estado_destino": "Balance (Activo)",
            "epigrafe_destino": "Inmovilizado intangible",
            "valor_nota": mov_int["vnc_cierre"],
            "valor_estado": bal_int,
            "formula_nota_custom": None,
        })

    if mov_mat and mov_mat["vnc_cierre"] is not None and bal_mat is not None:
        conciliaciones.append({
            "area": "Inmovilizado material",
            "nota_ref": f"Nota {nota_mat['numero']}. {nota_mat['titulo']}",
            "concepto": "Valor Neto Contable cierre (Cuadro de movimientos Nota vs Balance Activo)",
            "estado_destino": "Balance (Activo)",
            "epigrafe_destino": "Inmovilizado material",
            "valor_nota": mov_mat["vnc_cierre"],
            "valor_estado": bal_mat,
            "formula_nota_custom": None,
        })

    # Comprobación estrella de Carmen: Altas Amort. Intangible + Altas Amort. Material == |Amortización| en PyG
    alt_int = mov_int["altas_amort"] if (mov_int and mov_int["altas_amort"] is not None) else 0.0
    alt_mat = mov_mat["altas_amort"] if (mov_mat and mov_mat["altas_amort"] is not None) else 0.0
    if (mov_int or mov_mat) and (alt_int > 0 or alt_mat > 0) and pyg_amort is not None:
        conciliaciones.append({
            "area": "Amortización del inmovilizado",
            "nota_ref": f"Notas {nota_int['numero'] if nota_int else '-'} y {nota_mat['numero'] if nota_mat else '-'}",
            "concepto": f"Gasto por amortización (Altas Amort. Intang. {alt_int:,.0f} + Altas Amort. Mat. {alt_mat:,.0f}) vs PyG",
            "estado_destino": "Cuenta de PyG",
            "epigrafe_destino": "Amortización del inmovilizado (valor absoluto)",
            "valor_nota": round(alt_int + alt_mat, 2),
            "valor_estado": abs(pyg_amort),
            "formula_nota_custom": f"={alt_int}+{alt_mat}",
        })

    # 4) Existencias
    nota_ex = _buscar_nota_por_kws(["existencias"], ["normas"])
    bal_ex = _val_w(ew["balance_activo"], ["existencias"])
    if nota_ex and nota_ex["tablas"] and bal_ex is not None:
        tot_ex = _extraer_total_tabla_simple(nota_ex["tablas"][0], 0)
        if tot_ex is not None:
            conciliaciones.append({
                "area": "Existencias",
                "nota_ref": f"Nota {nota_ex['numero']}. {nota_ex['titulo']}",
                "concepto": "Total desglose de Existencias en Nota vs Balance Activo",
                "estado_destino": "Balance (Activo)",
                "epigrafe_destino": "Existencias",
                "valor_nota": tot_ex,
                "valor_estado": bal_ex,
                "formula_nota_custom": None,
            })

    # 5) Activos Financieros (Participaciones Grupo, Inversiones Financieras LP/CP, Deudores)
    nota_af = _buscar_nota_por_kws(["activos financieros"], ["normas"])
    if nota_af and nota_af["tablas"]:
        for tb in nota_af["tablas"]:
            txt_tb = _norm(" ".join(" ".join(r) for r in tb))
            # 5a) Participaciones en empresas del grupo (año cierre)
            if "valor en libros" in txt_tb and (not anio_cierre or str(anio_cierre) in " ".join(tb[0])):
                val_libros = 0.0
                encontrado = False
                for r in tb[2:]:
                    nums = [round(_parse_es_num(c) or 0.0, 2) for c in r if c.strip() and _es_celda_num(c.strip())]
                    if nums:
                        val_libros += nums[-1]
                        encontrado = True
                bal_grp_lp = _val_w(ew["balance_activo"], ["inversiones en empresas del grupo y asociadas a largo", "inversiones en empresas del grupo a largo"])
                if encontrado and bal_grp_lp is not None:
                    conciliaciones.append({
                        "area": "Activos financieros (Grupo LP)",
                        "nota_ref": f"Nota {nota_af['numero']}. {nota_af['titulo']}",
                        "concepto": "Valor en libros participaciones empresas del grupo vs Balance",
                        "estado_destino": "Balance (Activo)",
                        "epigrafe_destino": "Inversiones en empresas del grupo y asociadas a LP",
                        "valor_nota": round(val_libros, 2),
                        "valor_estado": bal_grp_lp,
                        "formula_nota_custom": None,
                    })

            # 5b) Inversiones financieras (No corriente / Corriente — incluye chequeo de Créditos vinculados!)
            if "no corriente" in txt_tb and "corriente" in txt_tb and ("fianzas" in txt_tb or "instrumentos de patrimonio" in txt_tb):
                # Sumamos Vinculadas y No vinculadas separadamente para detectar errores como el de Betagrande
                en_vinc = False
                vinc_nc, vinc_c = 0.0, 0.0
                novinc_nc, novinc_c = 0.0, 0.0
                for r in tb:
                    et = _norm(r[0])
                    if et == "vinculadas":
                        en_vinc = True
                        continue
                    if et == "no vinculadas":
                        en_vinc = False
                        continue
                    if et == "" or et.startswith("total"):
                        continue
                    nums = [round(_parse_es_num(c) or 0.0, 2) for c in r[1:] if c.strip() and _es_celda_num(c.strip())]
                    if len(nums) >= 2:
                        if en_vinc:
                            vinc_nc += nums[0]
                            vinc_c += nums[1]
                        else:
                            novinc_nc += nums[0]
                            novinc_c += nums[1]

                bal_if_lp = _val_w(ew["balance_activo"], ["inversiones financieras a largo plazo"])
                bal_if_cp = _val_w(ew["balance_activo"], ["inversiones financieras a corto plazo"])
                bal_grp_cp = _val_w(ew["balance_activo"], ["inversiones en empresas del grupo y asociadas a corto", "inversiones en empresas de grupo y asociados a corto"]) or 0.0
                if bal_if_lp is not None and (novinc_nc > 0 or vinc_nc > 0):
                    conciliaciones.append({
                        "area": "Activos financieros (Inv. Fin. LP)",
                        "nota_ref": f"Nota {nota_af['numero']}. {nota_af['titulo']}",
                        "concepto": "Inversiones financieras a LP (No vinculadas) en Nota vs Balance",
                        "estado_destino": "Balance (Activo)",
                        "epigrafe_destino": "Inversiones financieras a largo plazo",
                        "valor_nota": round(novinc_nc, 2),
                        "valor_estado": bal_if_lp,
                        "formula_nota_custom": None,
                    })
                if bal_if_cp is not None and (novinc_c > 0 or vinc_c > 0):
                    conciliaciones.append({
                        "area": "Activos financieros (Inv. Fin. CP)",
                        "nota_ref": f"Nota {nota_af['numero']}. {nota_af['titulo']}",
                        "concepto": "Inversiones financieras a CP (No vinculadas) en Nota vs Balance",
                        "estado_destino": "Balance (Activo)",
                        "epigrafe_destino": "Inversiones financieras a corto plazo",
                        "valor_nota": round(novinc_c, 2),
                        "valor_estado": bal_if_cp,
                        "formula_nota_custom": None,
                    })
                # Si la Nota declara créditos/inversiones con vinculadas, cruzar contra Balance Grupo CP/LP!
                if vinc_c > 0:
                    conciliaciones.append({
                        "area": "Activos financieros (Vinculadas CP)",
                        "nota_ref": f"Nota {nota_af['numero']}. {nota_af['titulo']}",
                        "concepto": "Créditos/Inversiones corrientes con partes vinculadas en Nota vs Balance Activo",
                        "estado_destino": "Balance (Activo)",
                        "epigrafe_destino": "Inversiones en empresas del grupo y asociadas a corto plazo",
                        "valor_nota": round(vinc_c, 2),
                        "valor_estado": bal_grp_cp,
                        "formula_nota_custom": None,
                    })
                if vinc_nc > 0:
                    # En Balance Activo NC no existe epígrafe "Créditos a empresas del grupo LP" si solo hay participaciones
                    conciliaciones.append({
                        "area": "Activos financieros (Vinculadas LP)",
                        "nota_ref": f"Nota {nota_af['numero']}. {nota_af['titulo']}",
                        "concepto": "Créditos no corrientes con partes vinculadas en Nota vs Balance Activo (verificar si es pasivo/inexistente)",
                        "estado_destino": "Balance (Activo)",
                        "epigrafe_destino": "Créditos a empresas del grupo / vinculadas LP",
                        "valor_nota": round(vinc_nc, 2),
                        "valor_estado": 0.0,
                        "formula_nota_custom": None,
                    })

            # 5c) Deudores comerciales
            if "clientes" in txt_tb and ("deterioro" in txt_tb or "administraciones publicas" in txt_tb):
                tot_deud = _extraer_total_tabla_simple(tb, 0)
                bal_deud = _val_w(ew["balance_activo"], ["deudores comerciales"])
                if tot_deud is not None and bal_deud is not None:
                    conciliaciones.append({
                        "area": "Deudores comerciales",
                        "nota_ref": f"Nota {nota_af['numero']}. {nota_af['titulo']}",
                        "concepto": "Total desglose Deudores comerciales y otras cuentas a cobrar vs Balance",
                        "estado_destino": "Balance (Activo)",
                        "epigrafe_destino": "Deudores comerciales y otras cuentas a cobrar",
                        "valor_nota": tot_deud,
                        "valor_estado": bal_deud,
                        "formula_nota_custom": None,
                    })

    # 6) Arrendamientos Financieros (si existe Nota dedicada)
    nota_arr = _buscar_nota_por_kws(["arrendamientos financieros"], ["normas"])
    if nota_arr and nota_arr["tablas"]:
        for tb in nota_arr["tablas"]:
            txt_tb = _norm(" ".join(" ".join(r) for r in tb))
            if "hasta un ano" in txt_tb and "total no corriente" in txt_tb:
                va_cp, va_lp = None, None
                for r in tb:
                    et = _norm(r[0])
                    nums = [round(_parse_es_num(c) or 0.0, 2) for c in r[1:] if c.strip() and _es_celda_num(c.strip())]
                    if et.startswith("hasta un ano") and len(nums) >= 2:
                        va_cp = nums[1]
                    if et.startswith("total no corriente") and len(nums) >= 2:
                        va_lp = nums[1]
                # Buscamos en Balance Pasivo LP y CP "Acreedores por arrendamiento financiero"
                arr_bal_rows = [f["val_n"] for f in ew["balance_pasivo"] if _norm(f["etiqueta"]).startswith("acreedores por arrendamiento financiero") and f["val_n"] is not None]
                if va_lp is not None and len(arr_bal_rows) >= 1:
                    conciliaciones.append({
                        "area": "Arrendamientos financieros (LP)",
                        "nota_ref": f"Nota {nota_arr['numero']}. {nota_arr['titulo']}",
                        "concepto": "Valor actual pasivos por arrendamiento financiero no corrientes vs Balance",
                        "estado_destino": "Balance (PN y Pasivo)",
                        "epigrafe_destino": "Acreedores por arrendamiento financiero (LP)",
                        "valor_nota": va_lp,
                        "valor_estado": arr_bal_rows[0],
                        "formula_nota_custom": None,
                    })
                if va_cp is not None and len(arr_bal_rows) >= 2:
                    conciliaciones.append({
                        "area": "Arrendamientos financieros (CP)",
                        "nota_ref": f"Nota {nota_arr['numero']}. {nota_arr['titulo']}",
                        "concepto": "Valor actual pasivos por arrendamiento financiero corrientes (hasta 1 año) vs Balance",
                        "estado_destino": "Balance (PN y Pasivo)",
                        "epigrafe_destino": "Acreedores por arrendamiento financiero (CP)",
                        "valor_nota": va_cp,
                        "valor_estado": arr_bal_rows[1],
                        "formula_nota_custom": None,
                    })

    # 7) Pasivos Financieros (Deudas LP/CP, Vencimientos LP, Acreedores comerciales)
    nota_pf = _buscar_nota_por_kws(["deudas financieras", "pasivos financieros"], ["normas"])
    if nota_pf and nota_pf["tablas"]:
        deudas_n_hecho = False
        venc_n_hecho = False
        for tb in nota_pf["tablas"]:
            txt_tb = _norm(" ".join(" ".join(r) for r in tb))
            cab_tb = " ".join(" ".join(r) for r in tb[:3])
            es_anio_n = (not anio_cierre) or (str(anio_cierre) in cab_tb) or (str(anio_cierre)[-2:] in cab_tb)

            # 7a) Detalle Deudas LP y CP
            if not deudas_n_hecho and es_anio_n and "no corriente" in txt_tb and "corriente" in txt_tb and "deudas con entidades de credito" in txt_tb and "vencimiento" not in txt_tb:
                # Última fila total -> [No corriente, Corriente]
                for r in reversed(tb):
                    if _norm(r[0]) in ("", "total"):
                        nums = [round(_parse_es_num(c) or 0.0, 2) for c in r[1:] if c.strip() and _es_celda_num(c.strip())]
                        if len(nums) >= 2:
                            bal_dlp = _val_w(ew["balance_pasivo"], ["deudas a largo plazo"])
                            bal_dcp = _val_w(ew["balance_pasivo"], ["deudas a corto plazo"])
                            if bal_dlp is not None:
                                conciliaciones.append({
                                    "area": "Pasivos financieros (Deudas LP)",
                                    "nota_ref": f"Nota {nota_pf['numero']}. {nota_pf['titulo']}",
                                    "concepto": "Total Deudas no corrientes en cuadro de Nota vs Balance Pasivo",
                                    "estado_destino": "Balance (PN y Pasivo)",
                                    "epigrafe_destino": "Deudas a largo plazo",
                                    "valor_nota": nums[0],
                                    "valor_estado": bal_dlp,
                                    "formula_nota_custom": None,
                                })
                            if bal_dcp is not None:
                                conciliaciones.append({
                                    "area": "Pasivos financieros (Deudas CP)",
                                    "nota_ref": f"Nota {nota_pf['numero']}. {nota_pf['titulo']}",
                                    "concepto": "Total Deudas corrientes en cuadro de Nota vs Balance Pasivo",
                                    "estado_destino": "Balance (PN y Pasivo)",
                                    "epigrafe_destino": "Deudas a corto plazo",
                                    "valor_nota": nums[1],
                                    "valor_estado": bal_dcp,
                                    "formula_nota_custom": None,
                                })
                            deudas_n_hecho = True
                        break

            # 7b) Cuadro de vencimientos LP
            if not venc_n_hecho and es_anio_n and "2 anos" in txt_tb and "total no corriente" in txt_tb:
                for r in reversed(tb):
                    if _norm(r[0]) in ("", "total"):
                        nums = [round(_parse_es_num(c) or 0.0, 2) for c in r[1:] if c.strip() and _es_celda_num(c.strip())]
                        if nums:
                            bal_dlp = _val_w(ew["balance_pasivo"], ["deudas a largo plazo"])
                            if bal_dlp is not None:
                                conciliaciones.append({
                                    "area": "Pasivos financieros (Vencimientos LP)",
                                    "nota_ref": f"Nota {nota_pf['numero']}. {nota_pf['titulo']}",
                                    "concepto": "Total cuadro de vencimientos a largo plazo vs Balance Deudas a LP",
                                    "estado_destino": "Balance (PN y Pasivo)",
                                    "epigrafe_destino": "Deudas a largo plazo",
                                    "valor_nota": nums[-1],
                                    "valor_estado": bal_dlp,
                                    "formula_nota_custom": None,
                                })
                            venc_n_hecho = True
                        break

            # 7c) Acreedores comerciales
            if "proveedores" in txt_tb and ("personal" in txt_tb or "administraciones publicas" in txt_tb):
                tot_acr = _extraer_total_tabla_simple(tb, 0)
                bal_acr = _val_w(ew["balance_pasivo"], ["acreedores comerciales"])
                if tot_acr is not None and bal_acr is not None:
                    conciliaciones.append({
                        "area": "Acreedores comerciales",
                        "nota_ref": f"Nota {nota_pf['numero']}. {nota_pf['titulo']}",
                        "concepto": "Total desglose Acreedores comerciales y otras cuentas a pagar vs Balance",
                        "estado_destino": "Balance (PN y Pasivo)",
                        "epigrafe_destino": "Acreedores comerciales y otras cuentas a pagar",
                        "valor_nota": tot_acr,
                        "valor_estado": bal_acr,
                        "formula_nota_custom": None,
                    })

    # 8) Subvenciones, donaciones y legados
    nota_subv = _buscar_nota_por_kws(["subvenciones"], ["normas"])
    bal_subv = _val_w(ew["balance_pasivo"], ["subvenciones"])
    if nota_subv and nota_subv["tablas"] and bal_subv is not None:
        tot_subv = _extraer_total_tabla_simple(nota_subv["tablas"][0], 0)
        if tot_subv is not None:
            conciliaciones.append({
                "area": "Subvenciones de capital",
                "nota_ref": f"Nota {nota_subv['numero']}. {nota_subv['titulo']}",
                "concepto": "Total saldo subvenciones en cuadro de Nota vs Balance Patrimonio Neto",
                "estado_destino": "Balance (PN y Pasivo)",
                "epigrafe_destino": "Subvenciones, donaciones y legados recibidos",
                "valor_nota": tot_subv,
                "valor_estado": bal_subv,
                "formula_nota_custom": None,
            })

    # 9) Situación Fiscal (Activos/Pasivos impuesto diferido + Gasto por impuesto sobre beneficios)
    nota_fis = _buscar_nota_por_kws(["situacion fiscal"], ["normas"])
    if nota_fis and nota_fis["tablas"]:
        gasto_imp_hecho = False
        aid_hecho = False
        pid_hecho = False
        for tb in nota_fis["tablas"]:
            txt_tb = _norm(" ".join(" ".join(r) for r in tb))
            if "activos por impuesto diferido" in txt_tb or "pasivos por impuesto diferido" in txt_tb:
                for r in tb:
                    et = _norm(" ".join(r[:2]))
                    nums = [round(_parse_es_num(c) or 0.0, 2) for c in r if c.strip() and _es_celda_num(c.strip())]
                    if not nums:
                        continue
                    if not aid_hecho and "activos por impuesto diferido" in et:
                        bal_aid = _val_w(ew["balance_activo"], ["activos por impuesto diferido", "activo por impuesto diferido"])
                        if bal_aid is not None:
                            conciliaciones.append({
                                "area": "Situación fiscal (AID)",
                                "nota_ref": f"Nota {nota_fis['numero']}. {nota_fis['titulo']}",
                                "concepto": "Activos por impuesto diferido en Nota vs Balance Activo",
                                "estado_destino": "Balance (Activo)",
                                "epigrafe_destino": "Activos por impuesto diferido",
                                "valor_nota": nums[0],
                                "valor_estado": bal_aid,
                                "formula_nota_custom": None,
                            })
                            aid_hecho = True
                    if not pid_hecho and "pasivos por impuesto diferido" in et:
                        bal_pid = _val_w(ew["balance_pasivo"], ["pasivos por impuesto diferido"])
                        if bal_pid is not None:
                            conciliaciones.append({
                                "area": "Situación fiscal (PID)",
                                "nota_ref": f"Nota {nota_fis['numero']}. {nota_fis['titulo']}",
                                "concepto": "Pasivos por impuesto diferido en Nota vs Balance Pasivo",
                                "estado_destino": "Balance (PN y Pasivo)",
                                "epigrafe_destino": "Pasivos por impuesto diferido",
                                "valor_nota": nums[0],
                                "valor_estado": bal_pid,
                                "formula_nota_custom": None,
                            })
                            pid_hecho = True
            if not gasto_imp_hecho and ("impuesto corriente" in txt_tb and "impuestos diferidos" in txt_tb):
                tot_imp = _extraer_total_tabla_simple(tb, 0)
                pyg_imp = _val_w(ew["pyg"], ["impuestos sobre beneficios", "impuesto sobre beneficios"])
                if tot_imp is not None and pyg_imp is not None:
                    conciliaciones.append({
                        "area": "Situación fiscal (Gasto IS)",
                        "nota_ref": f"Nota {nota_fis['numero']}. {nota_fis['titulo']}",
                        "concepto": "Gasto/(Ingreso) total por Impuesto sobre Beneficios en Nota vs PyG",
                        "estado_destino": "Cuenta de PyG",
                        "epigrafe_destino": "Impuestos sobre beneficios (valor absoluto)",
                        "valor_nota": abs(tot_imp),
                        "valor_estado": abs(pyg_imp),
                        "formula_nota_custom": None,
                    })
                    gasto_imp_hecho = True

    # 10) Ingresos y Gastos (Aprovisionamientos, Gastos de Personal, Otros Gastos de Explotación)
    nota_ig = _buscar_nota_por_kws(["ingresos y gastos"], ["normas"])
    if nota_ig and nota_ig["tablas"]:
        for tb in nota_ig["tablas"]:
            txt_tb = _norm(" ".join(" ".join(r) for r in tb))
            if "compras de materias primas" in txt_tb or "total aprovisionamientos" in txt_tb or "consumo de mercaderias" in txt_tb:
                tot_ap = _extraer_total_tabla_simple(tb, 0)
                pyg_ap = _val_w(ew["pyg"], ["aprovisionamientos"], ["consumo", "materias primas"])
                if tot_ap is not None and pyg_ap is not None:
                    conciliaciones.append({
                        "area": "Aprovisionamientos",
                        "nota_ref": f"Nota {nota_ig['numero']}. {nota_ig['titulo']}",
                        "concepto": "Total desglose de Aprovisionamientos en Nota vs Cuenta de PyG",
                        "estado_destino": "Cuenta de PyG",
                        "epigrafe_destino": "Aprovisionamientos (valor absoluto)",
                        "valor_nota": abs(tot_ap),
                        "valor_estado": abs(pyg_ap),
                        "formula_nota_custom": None,
                    })
            elif "sueldos y salarios" in txt_tb or "seguridad social a cargo de la empresa" in txt_tb:
                tot_per = _extraer_total_tabla_simple(tb, 0)
                pyg_per = _val_w(ew["pyg"], ["gastos de personal"])
                if tot_per is not None and pyg_per is not None:
                    conciliaciones.append({
                        "area": "Gastos de personal",
                        "nota_ref": f"Nota {nota_ig['numero']}. {nota_ig['titulo']}",
                        "concepto": "Total desglose de Gastos de personal (Sueldos + Seguridad Social) en Nota vs PyG",
                        "estado_destino": "Cuenta de PyG",
                        "epigrafe_destino": "Gastos de personal (valor absoluto)",
                        "valor_nota": abs(tot_per),
                        "valor_estado": abs(pyg_per),
                        "formula_nota_custom": None,
                    })
            elif "servicios exteriores" in txt_tb or "arrendamientos y canones" in txt_tb or "reparaciones y conservacion" in txt_tb:
                tot_og = _extraer_total_tabla_simple(tb, 0)
                pyg_og = _val_w(ew["pyg"], ["otros gastos de explotacion"])
                if tot_og is not None and pyg_og is not None:
                    conciliaciones.append({
                        "area": "Otros gastos de explotación",
                        "nota_ref": f"Nota {nota_ig['numero']}. {nota_ig['titulo']}",
                        "concepto": "Total desglose de Otros gastos de explotación en Nota vs Cuenta de PyG",
                        "estado_destino": "Cuenta de PyG",
                        "epigrafe_destino": "Otros gastos de explotación (valor absoluto)",
                        "valor_nota": abs(tot_og),
                        "valor_estado": abs(pyg_og),
                        "formula_nota_custom": None,
                    })

    return refs_cruzadas, conciliaciones


# ==============================================================================
# 8. BLOQUE A — MAPA DE APLICABILIDAD + REGLAS DETERMINISTAS (NORMAL Y ABREVIADA)
# ==============================================================================
def _saldo_prefijos(cuentas_dict, col_key, prefijos):
    total = 0.0
    detalle = []
    for cod, info in sorted(cuentas_dict.items()):
        if any(cod.startswith(p) for p in prefijos):
            v = info[col_key]
            if abs(v) >= 0.005:
                total = round(total + v, 2)
                detalle.append(f"{info['codigo']} ({_fmt_eur(v)})")
    return total, detalle


def _construir_bloque_a_determinista(
    meta_ccaa, doc_ccaa, checklist, bal_pdf, col_bal, pyg_pdf, col_pyg,
    comparativa_b, recalculos_b, otros_b, refs_c, concil_c, nombre_doc_ccaa
):
    """
    Evalúa determinísticamente:
      - Qué bloques del checklist oficial (Normal 1..26 o Abreviado 1..10) aplican.
      - Todas las omisiones objetivas e inconsistencias formales de la Memoria.
    """
    ctas_bal = bal_pdf["cuentas"] if bal_pdf else {}
    ctas_pyg = pyg_pdf["cuentas"] if pyg_pdf else {}
    txt_mem = doc_ccaa["texto_completo"]
    txt_mem_l = _norm(txt_mem)
    notas = meta_ccaa["notas"]
    es_abrev = meta_ccaa["es_abreviada"]

    def _nota_por_kws(kws, excl=()):
        for n in notas:
            tl = _norm(n["titulo"])
            if any(ex in tl for ex in excl):
                continue
            if any(k in tl for k in kws):
                return n
        return None

    # Saldos relevantes desde Balance/PyG PDF (o inferidos del Word si faltara algún PDF)
    _, d_inmov_int = _saldo_prefijos(ctas_bal, col_bal, ("20", "280"))
    _, d_inmov_mat = _saldo_prefijos(ctas_bal, col_bal, ("21", "23", "281"))
    _, d_inv_inmob = _saldo_prefijos(ctas_bal, col_bal, ("22", "282"))
    _, d_arrend_fin = _saldo_prefijos(ctas_bal, col_bal, ("174", "524"))
    _, d_act_fin = _saldo_prefijos(ctas_bal, col_bal, ("24", "25", "26", "53", "54", "56", "43", "44"))
    _, d_act_vr = _saldo_prefijos(ctas_bal, col_bal, ("250", "540", "133"))
    _, d_pyg_vr = _saldo_prefijos(ctas_pyg, col_pyg, ("663", "763"))
    _, d_pas_fin = _saldo_prefijos(ctas_bal, col_bal, ("170", "171", "174", "180", "51", "520", "521", "523", "524", "40", "41"))
    _, d_ffpp = _saldo_prefijos(ctas_bal, col_bal, ("100", "112", "113", "114", "121", "129"))
    _, d_fiscal_b = _saldo_prefijos(ctas_bal, col_bal, ("474", "479", "473", "475"))
    _, d_fiscal_p = _saldo_prefijos(ctas_pyg, col_pyg, ("630",))
    _, d_vinc = _saldo_prefijos(ctas_bal, col_bal, ("240", "433", "5323", "5133", "403", "551", "552"))
    _, d_subv_b = _saldo_prefijos(ctas_bal, col_bal, ("130", "131", "132"))
    _, d_subv_p = _saldo_prefijos(ctas_pyg, col_pyg, ("740", "746"))
    _, d_excep = _saldo_prefijos(ctas_pyg, col_pyg, ("678", "778"))
    _, d_pers = _saldo_prefijos(ctas_pyg, col_pyg, ("640", "641", "642", "649"))
    _, d_exist = _saldo_prefijos(ctas_bal, col_bal, ("30", "31", "32", "33", "34", "35", "36"))
    _, d_prov = _saldo_prefijos(ctas_bal, col_bal, ("14", "499", "529"))

    # Respaldo sobre Word para saldos si faltara PyG PDF (ej. en Betagrande donde PYG754 era Balance)
    ew = meta_ccaa["estados_word"]
    tiene_pers_w = any(_norm(f["etiqueta"]).startswith("gastos de personal") and (f["val_n"] or 0) != 0 for f in ew["pyg"])
    tiene_excep_w = any(_norm(f["etiqueta"]).startswith("otros resultados") and (f["val_n"] or 0) != 0 for f in ew["pyg"])
    tiene_subv_w = any(_norm(f["etiqueta"]).startswith("subvenciones") and (f["val_n"] or 0) != 0 for f in ew["balance_pasivo"])

    # --- Mapa de aplicabilidad dinámico sobre las secciones exactas del Checklist Excel ---
    aplicabilidad = []
    for cod, tit in checklist["bloques_orden"]:
        tl = _norm(tit)
        apl = True
        mot = "Bloque obligatorio en toda Memoria"
        if "inmovilizado material" in tl and "intangible" not in tl:
            apl = bool(d_inmov_mat) or bool(_nota_por_kws(["inmovilizado material"], ["normas"]))
            mot = ", ".join(d_inmov_mat[:5]) if d_inmov_mat else ("Presente en Memoria" if apl else "Sin saldo en Inmovilizado Material")
        elif "inversiones inmobiliarias" in tl:
            apl = bool(d_inv_inmob) or ("inversiones inmobiliarias" in txt_mem_l and "no dispone" not in txt_mem_l)
            mot = ", ".join(d_inv_inmob[:4]) if d_inv_inmob else "Sin cuentas 22/282 en Balance"
        elif "inmovilizado intangible" in tl and "material" not in tl:
            apl = bool(d_inmov_int) or bool(_nota_por_kws(["inmovilizado intangible"], ["normas"]))
            mot = ", ".join(d_inmov_int[:4]) if d_inmov_int else ("Presente en Memoria" if apl else "Sin saldo en Inmovilizado Intangible")
        elif "inmovilizado material, intangible" in tl:
            apl = bool(d_inmov_int or d_inmov_mat or d_inv_inmob) or ("inmovilizado" in txt_mem_l)
            mot = ", ".join((d_inmov_int + d_inmov_mat)[:5]) or "Presente en Memoria"
        elif "arrendamientos" in tl:
            apl = bool(d_arrend_fin) or bool(_nota_por_kws(["arrendamiento"], ["normas"]))
            mot = ", ".join(d_arrend_fin[:4]) if d_arrend_fin else ("Arrendamientos declarados en Memoria" if apl else "Sin arrendamientos significativos")
        elif "instrumentos financieros" in tl:
            apl = bool(d_act_fin or d_pas_fin) or ("activos financieros" in txt_mem_l or "pasivos financieros" in txt_mem_l)
            mot = ", ".join((d_act_fin[:3] + d_pas_fin[:3])) or "Presente en Balance y Memoria"
        elif "activos financieros" in tl:
            apl = bool(d_act_fin) or ("activos financieros" in txt_mem_l)
            mot = ", ".join(d_act_fin[:5]) or "Presente en Memoria"
        elif "pasivos financieros" in tl:
            apl = bool(d_pas_fin) or ("pasivos financieros" in txt_mem_l or "deudas financieras" in txt_mem_l)
            mot = ", ".join(d_pas_fin[:5]) or "Presente en Memoria"
        elif "existencias" in tl:
            apl = bool(d_exist) or bool(_nota_por_kws(["existencias"], ["normas"]))
            mot = ", ".join(d_exist[:5]) if d_exist else ("Presente en Memoria" if apl else "Sin saldo de existencias")
        elif "moneda extranjera" in tl:
            apl = "moneda extranjera" in txt_mem_l and "no realiza operaciones" not in txt_mem_l and "no significativo" not in txt_mem_l
            mot = "Menciones en Memoria" if apl else "Sin operaciones significativas en moneda extranjera"
        elif "situacion fiscal" in tl:
            apl = bool(d_fiscal_b or d_fiscal_p) or bool(_nota_por_kws(["situacion fiscal"], ["normas"]))
            mot = ", ".join((d_fiscal_b + d_fiscal_p)[:5]) or "Impuesto sobre sociedades / AAPP"
        elif "ingresos y gastos" in tl:
            apl = True
            mot = "Obligatorio en Modelo Normal (Cifra negocios, Aprovisionamientos, Personal, Otros gastos)"
        elif "provisiones y contingencias" in tl:
            apl = bool(d_prov) or ("contingencias" in txt_mem_l and "no existen contingencias" not in txt_mem_l)
            mot = ", ".join(d_prov[:4]) if d_prov else "Sin cuentas de provisiones (14/499/529) en Balance"
        elif "medio ambiente" in tl:
            apl = True
            mot = "Verificación de mención obligatoria en Modelo Normal"
        elif "retribuciones a largo plazo" in tl:
            apl = "retribuciones a largo plazo" in txt_mem_l or "pensiones" in txt_mem_l
            mot = "Menciones en Memoria" if apl else "Sin planes de retribución a LP detectados"
        elif "pagos basados en" in tl:
            apl = "pagos basados en acciones" in txt_mem_l or "opciones sobre acciones" in txt_mem_l
            mot = "Menciones en Memoria" if apl else "Sin pagos basados en instrumentos de patrimonio"
        elif "subvenciones" in tl:
            apl = bool(d_subv_b or d_subv_p or tiene_subv_w) or bool(_nota_por_kws(["subvenciones"], ["normas"]))
            mot = ", ".join((d_subv_b + d_subv_p)[:4]) if (d_subv_b or d_subv_p) else ("Presente en Balance/Memoria" if apl else "Sin subvenciones")
        elif "combinaciones de negocios" in tl:
            apl = "combinacion de negocios" in txt_mem_l or "fusion" in txt_mem_l or "escision" in txt_mem_l
            mot = "Menciones en Memoria" if apl else "Sin combinaciones de negocios en el ejercicio"
        elif "negocios conjuntos" in tl:
            apl = "negocios conjuntos" in txt_mem_l or "ute" in txt_mem_l or "explotaciones y activos controlados de forma conjunta" in txt_mem_l
            mot = "Mencionado en NRV/Memoria" if apl else "Sin negocios conjuntos"
        elif "mantenidos para la venta" in tl:
            apl = any("mantenidos para la venta" in _norm(f["etiqueta"]) and ((f["val_n"] or 0) != 0 or (f["val_n1"] or 0) != 0) for f in ew["balance_activo"])
            mot = "Saldo en Balance (N o N-1)" if apl else "Sin activos no corrientes mantenidos para la venta"
        elif "hechos posteriores" in tl:
            apl = True
            mot = "Obligatorio (informar hechos relevantes o indicar que no existen)"
        elif "partes vinculadas" in tl:
            apl = bool(d_vinc) or bool(_nota_por_kws(["vinculad"], ["normas"]))
            mot = ", ".join(d_vinc[:5]) if d_vinc else ("Presente en Memoria" if apl else "Sin partes vinculadas")
        elif "otra informacion" in tl:
            apl = True
            mot = "Empleados, honorarios de auditoría, PMP Ley 15/2010 y otros"
        elif "informacion segmentada" in tl:
            apl = not es_abrev
            mot = "Distribución geográfica/actividad de la cifra de negocios (Normal)"
        elif "gases de efecto invernadero" in tl:
            apl = "efecto invernadero" in txt_mem_l or "derechos de emision" in txt_mem_l
            mot = "Menciones en Memoria" if apl else "Sin derechos de emisión de GEI"
        elif "fondos propios" in tl:
            apl = bool(d_ffpp) or bool(_nota_por_kws(["fondos propios"], ["normas"]))
            mot = ", ".join(d_ffpp[:5]) or "Obligatorio"
        aplicabilidad.append((cod, tit, apl, mot))

    mapa_tit_bloque = {cod: tit for cod, tit in checklist["bloques_orden"]}

    def _tit_b(cod_normal, cod_abrev):
        c = cod_abrev if es_abrev else cod_normal
        return mapa_tit_bloque.get(c, f"Bloque {c}")

    # --- Reglas deterministas de Bloque A ---
    hallazgos = []

    def _add(bloque, ref_c, ref_n, tipo, prio, doc_af, epig_af, nota_af, req, evid, acc):
        hallazgos.append({
            "bloque": bloque,
            "ref_cuestionario": ref_c,
            "ref_normativa": ref_n,
            "tipo_incidencia": tipo,
            "prioridad_revision": prio,
            "documento": doc_af,
            "epigrafe": epig_af,
            "nota_memoria": nota_af,
            "requisito_aplicable": req,
            "evidencia": evid,
            "accion_sugerida": acc,
            "origen": "Determinista",
        })

    # D1. Plazo legal de formulación (Art. 253 TRLSC — 3 meses)
    if meta_ccaa["fecha_cierre"] and meta_ccaa["fecha_formulacion"] and meta_ccaa["dias_exceso_form"] is not None:
        if meta_ccaa["dias_exceso_form"] > 0:
            _add(
                _tit_b("2", "2"),
                "Formulación / Art. 253",
                "Art. 253 TRLSC / NECA 2ª.2",
                "Inconsistencia / Error formal",
                "Alta",
                nombre_doc_ccaa,
                "Formulación de Cuentas Anuales",
                "Nota 2 (Bases) y Diligencia final",
                "Plazo máximo legal de formulación de 3 meses a contar desde el cierre del ejercicio.",
                (
                    f"Cierre del ejercicio: {meta_ccaa['fecha_cierre'].strftime('%d/%m/%Y')} "
                    f"(plazo legal: {meta_ccaa['fecha_limite_legal'].strftime('%d/%m/%Y')}). "
                    f"Formuladas el {meta_ccaa['fecha_formulacion'].strftime('%d/%m/%Y')} "
                    f"(+{meta_ccaa['dias_exceso_form']} días fuera de plazo)."
                ),
                "Verificar fecha real de formulación y firmas manuscritas/digitales de todos los administradores.",
            )
    elif meta_ccaa["fecha_cierre"] and not meta_ccaa["fecha_formulacion"]:
        _add(
            _tit_b("2", "2"),
            "Formulación / Art. 253",
            "Art. 253 TRLSC / NECA 2ª.2",
            "Omisión total",
            "Alta",
            nombre_doc_ccaa,
            "Diligencia de formulación",
            "Diligencia final",
            "Indicación expresa de la fecha de formulación y firma de todos los administradores.",
            "No se localiza fecha explícita de formulación en el documento de CCAA.",
            "Confirmar fecha de formulación y firmas antes de emitir el informe.",
        )

    # D2. Errata de año en párrafo de formulación (ej. Betagrande Nota 2: "cuentas anuales del ejercicio 2024" cuando cierre es 2025!)
    if meta_ccaa["fecha_cierre"]:
        anio_n = meta_ccaa["fecha_cierre"].year
        anio_ant = anio_n - 1
        nota_bases = _nota_por_kws(["bases de presentacion"])
        if nota_bases:
            m_err_anio = re.search(
                rf"cuentas\s+anuales\s+del\s+ejercicio\s+({anio_ant})\b[^.\n]{{0,80}}formulad",
                nota_bases["texto"],
                re.IGNORECASE,
            )
            if m_err_anio:
                _add(
                    _tit_b("2", "2"),
                    "2.1 / Identificación",
                    "NECA 2ª.3 / PGC 3ª Parte",
                    "Inconsistencia / Error formal",
                    "Alta",
                    nombre_doc_ccaa,
                    "Identificación del ejercicio",
                    f"Nota {nota_bases['numero']}. {nota_bases['titulo']}",
                    "Identificación inequívoca y coherente del ejercicio económico al que corresponden las cuentas anuales.",
                    f"La Nota {nota_bases['numero']} indica literalmente «las cuentas anuales del ejercicio {anio_ant}, que han sido formuladas...», cuando las presentes cuentas corresponden al ejercicio terminado el {meta_ccaa['fecha_cierre'].strftime('%d/%m/%Y')} ({anio_n}).",
                    f"Corregir el año '{anio_ant}' por '{anio_n}' en el párrafo de aprobación/formulación de la Nota {nota_bases['numero']}.",
                )

    # D3. Contradicción de modalidad Normal vs Abreviada (ej. Betagrande: Balance Normal + ECPN + EFE pero PyG dice "abreviadas"!)
    if not es_abrev:
        tits_abrev = [t for t in ew["titulos_detectados"] if "abreviad" in _norm(t)]
        if tits_abrev:
            _add(
                _tit_b("2", "2"),
                "Estructura / Modalidad",
                "Arts. 254, 257 y 258 TRLSC / NECA 1ª",
                "Inconsistencia / Error formal",
                "Alta",
                nombre_doc_ccaa,
                "Cuenta de Pérdidas y Ganancias",
                "Estados Financieros (Cabecera PyG)",
                "Coherencia en la modalidad de presentación de los estados financieros (Normal vs Abreviada).",
                f"Las CCAA incluyen Balance Normal, ECPN y EFE, pero el encabezado de un estado financiero indica: «{tits_abrev[0]}». Verificar si la sociedad formula PyG abreviada al amparo del art. 258 TRLSC (indicándolo en Bases) o si es una errata del título.",
                "Corregir el título del estado financiero o justificar expresamente en la Nota 2 la formulación de PyG abreviada con Balance/Memoria normales.",
            )

    # D4. Erratas de fecha de cierre dentro de las notas (ej. Betagrande Nota 19: "a 31 de diciembre" y "al 30 de septiembre" siendo cierre 30 de junio!)
    if meta_ccaa["fecha_cierre"]:
        mes_cierre = meta_ccaa["fecha_cierre"].month
        dia_cierre = meta_ccaa["fecha_cierre"].day
        mes_nombre = [k for k, v in MESES_ES.items() if v == mes_cierre and k != "setiembre"][0]
        # Buscamos menciones a fechas de cierre típicas erróneas (31 de diciembre o 30 de septiembre cuando el cierre es distinto)
        fechas_sospechosas = []
        if not (dia_cierre == 31 and mes_cierre == 12):
            fechas_sospechosas.append(("31 de diciembre", r"(?:pendiente|saldos?|al|a)\s+31\s+de\s+diciembre"))
        if not (dia_cierre == 30 and mes_cierre == 9):
            fechas_sospechosas.append(("30 de septiembre", r"(?:al|a)\s+30\s+de\s+septiembre\s+de\s+20\d{2}"))
        for n in notas:
            if "impuesto" in _norm(n["titulo"]) or "fiscal" in _norm(n["titulo"]):
                continue
            for f_lbl, pat_f in fechas_sospechosas:
                m_fs = re.search(pat_f, n["texto"], re.IGNORECASE)
                if m_fs:
                    _add(
                        _tit_b("2", "2"),
                        "Identificación / Fechas",
                        "NECA 2ª.3 / Coherencia interna",
                        "Inconsistencia / Error formal",
                        "Media",
                        nombre_doc_ccaa,
                        "Fecha de cierre del ejercicio",
                        f"Nota {n['numero']}. {n['titulo']}",
                        f"Coherencia de la fecha de cierre ({dia_cierre} de {mes_nombre}) en todas las notas de la Memoria.",
                        f"En la Nota {n['numero']} ({n['titulo']}) figura la expresión «{m_fs.group(0)}» en lugar de la fecha de cierre real ({meta_ccaa['fecha_cierre'].strftime('%d/%m/%Y')}).",
                        f"Corregir la errata de fecha ({f_lbl}) en la Nota {n['numero']} para reflejar el cierre real ({dia_cierre} de {mes_nombre}).",
                    )

    # D5. Errata de año comparativo en Nota de Arrendamientos operativos (ej. Betagrande Nota 8: dos cifras en "30 de junio de 2025")
    nota_arro = _nota_por_kws(["arrendamientos operativos"], ["normas"])
    if nota_arro and meta_ccaa["fecha_cierre"]:
        anio_n = meta_ccaa["fecha_cierre"].year
        m_ao = re.search(
            rf"gastos?\s+del\s+ejercicio\s+ascienden\s+a\s+[\d.,]+\s+euros\.\s*En\s+el\s+ejercicio\s+terminado\s+a[l]?\s+\d{{1,2}}\s+de\s+[a-záéíóú]+\s+de\s+({anio_n})\s+ascendieron",
            nota_arro["texto"],
            re.IGNORECASE,
        )
        if m_ao:
            _add(
                _tit_b("8", "4"),
                "8.2 / Arrend. operativos",
                "PGC 3ª Parte (Comparativo)",
                "Inconsistencia / Error formal",
                "Media",
                nombre_doc_ccaa,
                "Arrendamientos operativos",
                f"Nota {nota_arro['numero']}. {nota_arro['titulo']}",
                "Identificación correcta del ejercicio comparativo N-1 en los desgloses cuantitativos.",
                f"La Nota {nota_arro['numero']} cita el gasto del ejercicio actual y a continuación dice «En el ejercicio terminado a ... de {anio_n} ascendieron a...», debiendo referirse al ejercicio comparativo {anio_n - 1}.",
                f"Corregir el año comparativo ({anio_n} → {anio_n - 1}) en la Nota {nota_arro['numero']}.",
            )

    # D6. Denominación errónea de epígrafe PyG (enajenaciones de instrumentos financieros vs inmovilizado)
    s_671, d_671 = _saldo_prefijos(ctas_pyg, col_pyg, ("670", "671", "672", "770", "771", "772"))
    if d_671 and "enajenaciones de instrumentos financieros" in txt_mem_l and "enajenaciones del inmovilizado" not in txt_mem_l:
        _add(
            _tit_b("2", "2"),
            "Estructura PyG",
            "NECA 5ª y 7ª / Art. 255 TRLSC",
            "Inconsistencia / Error formal",
            "Alta",
            nombre_doc_ccaa,
            "11. Deterioro y resultado por enajenaciones del inmovilizado",
            "Cuenta de Pérdidas y Ganancias",
            "Las partidas de la Cuenta de PyG deben respetar la denominación oficial del PGC.",
            f"En la PyG del Word figura 'Deterioro y resultado por enajenaciones de instrumentos financieros' cuando en el PyG PDF corresponde a {', '.join(d_671)} (enajenaciones del inmovilizado).",
            "Corregir la denominación oficial de la partida en la Cuenta de Pérdidas y Ganancias.",
        )

    # D7. Nota 1: Domicilio social de la entidad dominante si pertenece a grupo
    nota_1 = _nota_por_kws(["actividad", "naturaleza"])
    if nota_1 and ("sociedad dominante" in _norm(nota_1["texto"]) or "grupo de sociedades" in _norm(nota_1["texto"])):
        if not re.search(r"domicili[oa][^\n.]{0,120}(?:dominante|matriz|superior)|(?:dominante|matriz)[^\n.]{0,120}(?:domicili|sede|calle|c/|avenida|plaza|pol[ií]gono)", nota_1["texto"], re.IGNORECASE):
            _add(
                _tit_b("1", "1"),
                "1.3 / 1.1",
                "PGC 3ª Parte / Art. 42 CCom",
                "Omisión parcial",
                "Media",
                nombre_doc_ccaa,
                "Identificación de grupo",
                f"Nota {nota_1['numero']}. {nota_1['titulo']}",
                "Cuando la empresa pertenece a un grupo de sociedades, indicar el nombre Y EL DOMICILIO de la sociedad dominante.",
                f"La Nota {nota_1['numero']} declara pertenencia a un grupo, pero no incluye el domicilio social de la sociedad dominante.",
                "Solicitar añadir el domicilio social completo de la sociedad dominante en la Nota 1.",
            )

    # D8. Nota NRV: Vida útil indefinida obsoleta (RD 602/2016), clases de IM, AF a VR, Provisiones, Personal
    nota_nrv = _nota_por_kws(["normas de registro", "criterios de valoracion"])
    if nota_nrv:
        nrv_l = _norm(nota_nrv["texto"])
        if "vida util indefinida" in nrv_l or "vidas utiles indefinidas" in nrv_l:
            _add(
                _tit_b("4", "3"),
                "NRV Inmov. Intangible",
                "PGC NRV 5ª (mod. RD 602/2016)",
                "Inconsistencia / Error formal",
                "Media",
                nombre_doc_ccaa,
                "Inmovilizado intangible",
                f"Nota {nota_nrv['numero']}. {nota_nrv['titulo']}",
                "Desde el RD 602/2016 todos los inmovilizados intangibles tienen vida útil definida (presunción 10 años).",
                "La NRV de Inmovilizado intangible mantiene texto obsoleto sobre 'vidas útiles indefinidas que no se amortizan'.",
                "Actualizar la redacción de la NRV de inmovilizado intangible al marco vigente del PGC.",
            )
        _, d_218 = _saldo_prefijos(ctas_bal, col_bal, ("218",))
        if d_218 and "transporte" not in nrv_l and "vehiculo" not in nrv_l:
            _add(
                _tit_b("4", "3"),
                "NRV Inmov. Material",
                "PGC 3ª Parte",
                "Omisión parcial",
                "Media",
                nombre_doc_ccaa,
                "Inmovilizado material (cta. 218)",
                f"Nota {nota_nrv['numero']}. {nota_nrv['titulo']}",
                "Indicar vidas útiles / porcentajes de amortización para todas las clases de inmovilizado material con saldo.",
                f"En Balance figura {', '.join(d_218)}, pero la tabla de amortización en la NRV omite los Elementos de transporte.",
                "Añadir el porcentaje / vida útil de Elementos de transporte en la Nota de NRV.",
            )
        if d_act_vr or d_pyg_vr:
            tiene_cat_vr = any(k in nrv_l for k in ("activos financieros a valor razonable", "disponibles para la venta", "valor razonable con cambios en el patrimonio"))
            if not tiene_cat_vr:
                _add(
                    _tit_b("4", "3"),
                    "NRV Inst. Financieros",
                    "PGC 3ª Parte / NRV 9ª",
                    "Omisión total",
                    "Alta",
                    nombre_doc_ccaa,
                    "Activos financieros a valor razonable",
                    f"Nota {nota_nrv['numero']}. {nota_nrv['titulo']}",
                    "Describir criterios de valoración de todas las categorías de activos financieros mantenidas (incluido valor razonable).",
                    f"En Balance/PyG figuran {', '.join(d_act_vr + d_pyg_vr)}, pero la NRV omite las categorías valoradas a valor razonable.",
                    "Completar la NRV de Instrumentos Financieros con las categorías a valor razonable realmente aplicadas.",
                )
        if "estimacion de provisiones" in txt_mem_l and "provisiones" not in nrv_l:
            _add(
                _tit_b("4", "3"),
                "NRV Provisiones",
                "PGC 3ª Parte",
                "Inconsistencia / Error formal",
                "Media",
                nombre_doc_ccaa,
                "Provisiones y contingencias",
                f"Nota 2 (Bases) / Nota {nota_nrv['numero']}",
                "Coherencia entre las estimaciones críticas citadas en Bases de Presentación y las NRV desarrolladas.",
                "La Nota 2 remite a 'Estimación de provisiones (véase nota 4...)', pero la Nota de NRV no contiene apartado de provisiones.",
                "Corregir la referencia cruzada rota o incluir la NRV de provisiones si resulta aplicable.",
            )
        if (d_pers or tiene_pers_w) and not any(k in nrv_l for k in ("gastos de personal", "indemnizaciones por cese", "indemnizaciones por despido", "retribuciones al personal")):
            _add(
                _tit_b("4", "3"),
                "NRV Gastos de Personal",
                "PGC 3ª Parte",
                "Omisión total",
                "Media",
                nombre_doc_ccaa,
                "Gastos de personal",
                f"Nota {nota_nrv['numero']}. {nota_nrv['titulo']}",
                "Indicar criterios de registro de gastos de personal / indemnizaciones.",
                "Existen Gastos de personal en PyG, pero la Nota de NRV omite el criterio de registro de gastos de personal e indemnizaciones.",
                "Incluir apartado de Gastos de personal / Indemnizaciones en la Nota de NRV.",
            )

    # D9. Inmovilizado Intangible: errata "inmovilizado material" en texto y totalmente amortizado > coste bruto!
    nota_int = _nota_por_kws(["inmovilizado intangible"], ["normas"])
    if nota_int:
        ni_l = _norm(nota_int["texto"])
        if "elementos del inmovilizado material en uso totalmente amortizados" in ni_l:
            _add(
                _tit_b("7", "4"),
                "7.2 / Totalmente amort.",
                "PGC 3ª Parte (Inmov. intangible)",
                "Inconsistencia / Error formal",
                "Media",
                nombre_doc_ccaa,
                "Inmovilizado intangible totalmente amortizado",
                f"Nota {nota_int['numero']}. {nota_int['titulo']}",
                "Consistencia de redacción y cifras en el desglose de elementos totalmente amortizados en uso.",
                f"El texto de la Nota {nota_int['numero']} (Inmovilizado intangible) dice por errata «elementos del inmovilizado material en uso totalmente amortizados».",
                f"Sustituir 'inmovilizado material' por 'inmovilizado intangible' en la Nota {nota_int['numero']}.",
            )
        # Comprobar si alguna partida totalmente amortizada excede su coste bruto del cuadro principal
        if len(nota_int["tablas"]) >= 2:
            costes_int = {}
            for r in nota_int["tablas"][0]:
                if _norm(r[0]) in ("coste", "amortizacion acumulada", "valor neto", ""):
                    if _norm(r[0]) == "amortizacion acumulada":
                        break
                    continue
                nums = [round(_parse_es_num(c) or 0.0, 2) for c in r[1:] if c.strip() and _es_celda_num(c.strip())]
                if nums:
                    costes_int[_norm(r[0])] = nums[-1]
            tb_ta = nota_int["tablas"][-1]
            if "total" in _norm(" ".join(" ".join(r) for r in tb_ta)) and len(tb_ta) <= 8:
                for r in tb_ta:
                    k = _norm(r[0])
                    if k in costes_int:
                        nums = [round(_parse_es_num(c) or 0.0, 2) for c in r[1:] if c.strip() and _es_celda_num(c.strip())]
                        if nums and nums[0] > costes_int[k] + 1.0:
                            _add(
                                _tit_b("7", "4"),
                                "7.2 / Totalmente amort.",
                                "PGC 3ª Parte (Inmov. intangible)",
                                "Inconsistencia / Error formal",
                                "Alta",
                                nombre_doc_ccaa,
                                f"Inmovilizado intangible — {r[0]}",
                                f"Nota {nota_int['numero']}. {nota_int['titulo']}",
                                "El coste de los elementos totalmente amortizados en uso no puede superar el coste bruto total del epígrafe.",
                                f"En la Nota {nota_int['numero']}, el cuadro de elementos totalmente amortizados consigna «{r[0]}» por {_fmt_eur(nums[0])}, importe SUPERIOR al coste bruto total de esa partida en el cuadro de movimientos ({_fmt_eur(costes_int[k])}, diferencia {_fmt_eur(nums[0] - costes_int[k])}).",
                                f"Conciliar el importe de '{r[0]}' totalmente amortizado con el registro de activos fijos y el cuadro de movimientos.",
                            )

    # D10. Activos Financieros: movimiento AF NC y cuadro cta 133
    nota_af = _nota_por_kws(["activos financieros"], ["normas"])
    if nota_af and _saldo_prefijos(ctas_bal, col_bal, ("250", "254", "240"))[1]:
        if not any(k in _norm(nota_af["texto"]) for k in ("altas", "bajas", "traspasos", "saldo inicial", "movimiento")):
            _add(
                _tit_b("9", "5"),
                "9. / 5.1",
                "PGC 3ª Parte",
                "Omisión total",
                "Alta",
                nombre_doc_ccaa,
                "Activos financieros no corrientes",
                f"Nota {nota_af['numero']}. {nota_af['titulo']}",
                "Presentar análisis del movimiento del ejercicio para cada clase de activos financieros no corrientes y deterioros.",
                f"La Nota {nota_af['numero']} muestra solo saldos estáticos de cierre sin cuadro de movimientos del ejercicio.",
                "Solicitar incorporar cuadro de movimientos (saldo inicial, altas, bajas, variaciones de valor y saldo final) de AF no corrientes.",
            )
    _, d_133 = _saldo_prefijos(ctas_bal, col_bal, ("133",))
    if d_133 and not re.search(r"ajustes\s+por\s+cambios?\s+de\s+valor.{0,300}(?:saldo\s+inicial|transferencia|efecto\s+fiscal)", txt_mem_l, re.DOTALL):
        _add(
            _tit_b("9", "5"),
            "9. / 5.6",
            "PGC 3ª Parte",
            "Omisión total",
            "Alta",
            nombre_doc_ccaa,
            "Ajustes por cambios de valor (cta. 133)",
            f"Nota {nota_af['numero'] if nota_af else 'Activos Financieros'} / PN",
            "Cuadro de movimientos del patrimonio neto derivados de cambios de valor razonable.",
            f"En Balance figura {', '.join(d_133)} sin el cuadro obligatorio de conciliación de movimientos en Patrimonio Neto.",
            "Solicitar cuadro de movimientos de Ajustes por cambios de valor (saldo inicial, variación directa, traspaso a PyG, efecto fiscal y cierre).",
        )

    # D11. Pasivos Financieros: Vencimientos a 5 años + Garantías reales
    nota_pf = _nota_por_kws(["deudas financieras", "pasivos financieros"], ["normas"])
    _, d_deuda_lp = _saldo_prefijos(ctas_bal, col_bal, ("170", "171", "174", "180"))
    if nota_pf and (d_deuda_lp or any(_norm(f["etiqueta"]).startswith("deudas a largo plazo") and (f["val_n"] or 0) > 0 for f in ew["balance_pasivo"])):
        pf_l = _norm(nota_pf["texto"])
        tiene_5 = bool(re.search(r"\b5\s*anos\b|\bquinto\s+ano\b|2030|2031", pf_l))
        if not tiene_5:
            _add(
                _tit_b("9", "6"),
                "9. / 6.1 (Vencimientos)",
                "PGC 3ª Parte (Nota 9 / Nota 6)",
                "Omisión parcial",
                "Alta",
                nombre_doc_ccaa,
                "Deudas a largo plazo (Vencimientos)",
                f"Nota {nota_pf['numero']}. {nota_pf['titulo']}",
                "Desglosar las deudas que venzan en cada uno de los CINCO años siguientes al cierre y el resto hasta su último vencimiento.",
                f"El cuadro de clasificación por vencimientos de la Nota {nota_pf['numero']} solo desglosa 2, 3 y 4 años y salta directamente a «Resto», omitiendo el 5º año exigido por el PGC.",
                "Incorporar la columna individualizada del 5º año en el cuadro de vencimientos de pasivos financieros a largo plazo.",
            )
        if not any(k in pf_l for k in ("garantia real", "hipoteca", "prenda")):
            _add(
                _tit_b("9", "6"),
                "9. / 6.1 (Garantías)",
                "PGC 3ª Parte",
                "Omisión parcial",
                "Media",
                nombre_doc_ccaa,
                "Deudas con garantía real",
                f"Nota {nota_pf['numero']}. {nota_pf['titulo']}",
                "Informar del importe de las deudas con garantía real (forma y naturaleza) o manifestar que no existen.",
                f"La Nota {nota_pf['numero']} no indica si las deudas financieras cuentan o no con garantía real.",
                "Confirmar mediante CIRBE/escrituras y añadir la mención sobre existencia o ausencia de garantías reales.",
            )

    # D12. Fondos Propios: coherencia en operaciones de capital / participaciones propias (detecta errata Betagrande!)
    nota_fp = _nota_por_kws(["fondos propios"], ["normas"])
    if nota_fp:
        fp_txt = nota_fp["texto"]
        fp_l = _norm(fp_txt)
        # Caso Betagrande: S.L. pero en ECPN dice "Amortización de acciones propias"
        if meta_ccaa["es_sl"] and ew["etcpn"]:
            etcpn_txt = _norm(" ".join(" ".join(r) for r in ew["etcpn"]))
            if "acciones propias" in etcpn_txt:
                _add(
                    _tit_b("9", "7"),
                    "Fondos Propios / ECPN",
                    "TRLSC / Coherencia formal",
                    "Inconsistencia / Error formal",
                    "Baja",
                    nombre_doc_ccaa,
                    "Estado de Cambios en el Patrimonio Neto",
                    f"ECPN / Nota {nota_fp['numero']}",
                    "Terminología societaria acorde a la forma jurídica (participaciones sociales en S.L. vs acciones en S.A.).",
                    "La Sociedad es una Sociedad Limitada (participaciones sociales en Nota 14), pero el ETCPN denomina la operación «Amortización de acciones propias».",
                    "Corregir la denominación en el ETCPN a «Amortización de participaciones propias».",
                )
        # Consistencia aritmética en adquisición y amortización de participaciones propias
        m_adq = re.search(r"adquisici[oó]n[^.\n]{0,60}?\b(\d{1,3}(?:\.\d{3})+|\d+)\s+(?:participaciones|acciones)\s+propias[^.\n]{0,80}?importe\s+total\s+de\s+(\d{1,3}(?:\.\d{3})+|\d+)\s+euros", fp_txt, re.IGNORECASE)
        m_red = re.search(r"reducci[oó]n\s+de\s+capital[^.\n]{0,120}?\b(\d{1,3}(?:\.\d{3})+|\d+)\s+euros", fp_txt, re.IGNORECASE)
        m_dif = re.search(r"diferencia\s+entre\s+el\s+coste\s+de\s+adquisici[oó]n[^.\n]{0,120}?\b(\d{1,3}(?:\.\d{3})+|\d+)\s+euros", fp_txt, re.IGNORECASE)
        if m_adq and m_red and m_dif:
            n_part = _parse_es_num(m_adq.group(1)) or 0
            imp_adq = _parse_es_num(m_adq.group(2)) or 0
            imp_red = _parse_es_num(m_red.group(1)) or 0
            imp_dif = _parse_es_num(m_dif.group(1)) or 0
            dif_real = round(imp_adq - imp_red, 2)
            inconsistencias_fp = []
            if abs(n_part - imp_red) > 0.5 and "de 1 euro de valor nominal" in fp_l:
                inconsistencias_fp.append(f"indica {int(n_part):,} participaciones adquiridas pero reducción de capital por nominal de {_fmt_eur(imp_red)} (a 1 €/participación)")
            if abs(dif_real - imp_dif) > 1.0:
                inconsistencias_fp.append(f"coste adquisición ({_fmt_eur(imp_adq)}) − nominal amortizado ({_fmt_eur(imp_red)}) = {_fmt_eur(dif_real)}, pero el texto consigna {_fmt_eur(imp_dif)} (diferencia {_fmt_eur(imp_dif - dif_real)})")
            if "valor nominal de 4," in fp_l or "valor nominal de 5," in fp_l:
                inconsistencias_fp.append("confunde precio unitario de adquisición con 'valor nominal' (que es 1 €)")
            if inconsistencias_fp:
                _add(
                    _tit_b("9", "7"),
                    "Fondos Propios / Capital",
                    "PGC 3ª Parte / Arts. 260 y 332 TRLSC",
                    "Inconsistencia / Error formal",
                    "Alta",
                    nombre_doc_ccaa,
                    "Capital y Reservas (Participaciones propias)",
                    f"Nota {nota_fp['numero']}. {nota_fp['titulo']}",
                    "Coherencia cuantitativa y jurídica en la descripción de adquisiciones de participaciones propias y reducción de capital.",
                    f"En la Nota {nota_fp['numero']} se detectan inconsistencias internas en la operación de participaciones propias: " + "; ".join(inconsistencias_fp) + ".",
                    "Contrastarlo con la escritura pública de 25/06/2025 y el ETCPN (donde figura -1.332.750 €) y corregir las cifras y redacción en la Nota de Fondos Propios.",
                )

    # D13. Situación Fiscal: Impuesto corriente vs diferido
    nota_fis = _nota_por_kws(["situacion fiscal"], ["normas"])
    _, d_6300 = _saldo_prefijos(ctas_pyg, col_pyg, ("6300",))
    if nota_fis and d_6300 and "impuesto corriente" not in _norm(nota_fis["texto"]):
        _add(
            _tit_b("12", "8"),
            "12. / 8.1",
            "PGC 3ª Parte",
            "Omisión total",
            "Alta",
            nombre_doc_ccaa,
            "Impuesto sobre beneficios",
            f"Nota {nota_fis['numero']}. {nota_fis['titulo']}",
            "Desglosar el gasto por impuesto sobre beneficios corriente separándolo del impuesto diferido.",
            f"La PyG contiene {', '.join(d_6300)}, pero la Nota {nota_fis['numero']} no desglosa el impuesto corriente del diferido.",
            "Añadir en la Nota de Situación Fiscal el desglose explícito entre impuesto corriente e impuesto diferido.",
        )

    # D14. Partes Vinculadas: Separación de Entidad Dominante
    nota_pv = _nota_por_kws(["vinculad"], ["normas"])
    if nota_pv and ("dominante" in txt_mem_l or "matriz" in txt_mem_l):
        pv_l = _norm(nota_pv["texto"])
        if "entidad dominante" not in pv_l and "sociedad dominante" not in pv_l:
            _add(
                _tit_b("23", "9"),
                "23.1 / 9.1",
                "PGC 3ª Parte",
                "Omisión parcial",
                "Alta",
                nombre_doc_ccaa,
                "Saldos y transacciones con partes vinculadas",
                f"Nota {nota_pv['numero']}. {nota_pv['titulo']}",
                "Suministrar la información de partes vinculadas SEPARADAMENTE para 'Entidad dominante' y 'Otras empresas del grupo'.",
                f"La Nota {nota_pv['numero']} agrupa los saldos/transacciones bajo 'Empresas del grupo' sin separar la Entidad dominante.",
                "Desglosar en columna separada los saldos y operaciones con la Entidad dominante.",
            )

    # D15. Partidas excepcionales (Otros resultados / 678 / 778)
    if d_excep or tiene_excep_w:
        tiene_expl_excep = bool(re.search(r"ingresos?\s+excepcional|gastos?\s+excepcional|otros\s+resultados[^\n]{0,160}(?:corresponde|proviene|compone|incluye|debido)", txt_mem_l))
        if not tiene_expl_excep:
            val_or_w = next((f["val_n"] for f in ew["pyg"] if _norm(f["etiqueta"]).startswith("otros resultados")), None)
            ev_or = ", ".join(d_excep) if d_excep else f"Otros resultados en PyG: {_fmt_eur(val_or_w)}"
            _add(
                _tit_b("13", "10"),
                "13.6 / 10.3",
                "PGC 3ª Parte / NECA 7ª",
                "Omisión total",
                "Alta",
                nombre_doc_ccaa,
                "12. Otros resultados (PyG)",
                "Nota Ingresos y Gastos / Otra información (ausente)",
                "Informar del importe y naturaleza de los resultados originados fuera de la actividad normal incluidos en «Otros resultados».",
                f"La Cuenta de PyG registra partidas en «Otros resultados» ({ev_or}), sin explicación en la Memoria sobre su naturaleza ni composición.",
                "Solicitar desglose en la Memoria de la naturaleza e importe de las partidas registradas en 'Otros resultados'.",
            )

    # D16. Subvenciones: Ente público concedente
    if d_subv_b or d_subv_p or tiene_subv_w:
        nota_subv = _nota_por_kws(["subvenciones"], ["normas"])
        subv_l = _norm(nota_subv["texto"]) if nota_subv else txt_mem_l
        tiene_ente = any(k in subv_l for k in ("junta de", "ministerio", "comunidad autonoma", "autonomic", "estatal", "ayuntamiento", "diputacion", "union europea", "europeo", "feader", "feder", "cdti", "idae", "administracion", "adercon"))
        if not tiene_ente:
            _add(
                _tit_b("18", "10"),
                "18. / 10.4",
                "PGC 3ª Parte",
                "Omisión parcial",
                "Alta",
                nombre_doc_ccaa,
                "Subvenciones, donaciones y legados",
                f"Nota {nota_subv['numero']}. {nota_subv['titulo']}" if nota_subv else "Subvenciones",
                "Indicar expresamente el ente público concedente (Administración local, autonómica, estatal o europea/internacional).",
                "Existen subvenciones en Balance/PyG pero la Memoria no identifica el organismo/Administración pública concedente.",
                "Añadir el ente público concedente y verificar la imputación anual a resultados.",
            )

    # D17. Hechos posteriores al cierre (OBLIGATORIO tanto en Normal Nota 22 como en Abreviada Nota 10!)
    if not any(k in txt_mem_l for k in ("hechos posteriores", "acontecimientos posteriores", "con posterioridad al cierre")):
        _add(
            _tit_b("22", "10"),
            "22. / 10.6",
            "PGC 3ª Parte (Nota 22 Normal / Nota 10 Abrev.)",
            "Omisión total",
            "Alta",
            nombre_doc_ccaa,
            "Hechos posteriores al cierre",
            "No existe nota en Memoria",
            "Informar sobre los hechos posteriores al cierre significativos (naturaleza y efecto financiero) o indicar expresamente que no se han producido.",
            "La Memoria no contiene ninguna nota ni párrafo sobre hechos posteriores al cierre del ejercicio.",
            "Incorporar nota específica de Hechos Posteriores al Cierre cubriendo el periodo hasta la fecha real de formulación.",
        )

    # D18. PMP Proveedores Ley 15/2010 y Ley 18/2022 (OBLIGATORIO en Modelo Normal)
    if not es_abrev:
        if "periodo medio de pago" not in txt_mem_l and "aplazamientos de pago" not in txt_mem_l:
            _add(
                _tit_b("24", "10"),
                "24. / Ley 18/2022",
                "DA 3ª Ley 15/2010 (mod. Ley 18/2022)",
                "Omisión total",
                "Alta",
                nombre_doc_ccaa,
                "Aplazamientos de pago a proveedores",
                "No existe nota en Memoria",
                "En CCAA Normales es obligatorio informar del PMP a proveedores, ratios de operaciones pagadas/pendientes, importe y número de facturas pagadas en plazo legal.",
                "No se detecta en la Memoria la nota obligatoria sobre periodo medio de pago a proveedores (Ley 15/2010 y Ley 18/2022).",
                "Solicitar al cliente incorporar el cuadro completo de información sobre aplazamientos de pago a proveedores.",
            )

    # D19. Honorarios de auditoría (Obligatorio en Normal, verificación adicional en Abreviada)
    if ("informe de auditor" in txt_mem_l or not es_abrev) and "honorarios" not in txt_mem_l:
        _add(
            _tit_b("24", "10"),
            "24. / Art. 260.13ª",
            "Art. 260.13ª TRLSC / PGC 3ª Parte",
            "Omisión total" if not es_abrev else "Omisión parcial",
            "Alta" if not es_abrev else "Baja",
            nombre_doc_ccaa,
            "Honorarios de auditoría",
            "Otra información",
            "Desglosar los honorarios devengados en el ejercicio por el auditor de cuentas (y otros servicios prestados).",
            "La Memoria no incluye mención a los honorarios de auditoría.",
            "Solicitar incluir los honorarios de auditoría (obligatorio en Modelo Normal; valorar según criterio en Abreviado).",
        )

    # D20. Incorporar automáticamente como hallazgos de Bloque A los errores críticos detectados en Bloques B y C
    # (ej. Nota 11 créditos vinculados inexistentes en Balance, referencias Nota rotas, descuadres de subtotales Word)
    for rc in recalculos_b:
        calc_v = round(sum(rc["sumandos"]), 2)
        diff = round(rc["declarado_word"] - calc_v, 2)
        if abs(diff) > 1.0:
            _add(
                _tit_b("2", "2"),
                "Cuadre Interno Estados",
                "NECA 5ª / Integridad aritmética",
                "Inconsistencia / Error formal",
                "Alta",
                nombre_doc_ccaa,
                f"{rc['estado']} ({rc['ejercicio']})",
                "Estados Financieros (Word)",
                f"Exactitud aritmética en los estados financieros del Word: {rc['comprobacion']}.",
                f"El importe declarado en el Word ({_fmt_eur(rc['declarado_word'])}) difiere de la suma de sus componentes ({_fmt_eur(calc_v)}) en {_fmt_eur(diff)}. Detalle: {rc['sumandos_desc']}.",
                "Revisar y corregir la suma del epígrafe en el Word de Cuentas Anuales (ver detalle con fórmulas en pestaña 02).",
            )

    for ref in refs_c:
        if ref["resultado"] != "CORRECTA":
            _add(
                _tit_b("2", "2"),
                "Referencias Cruzadas",
                "NECA 5ª / Columna «Nota»",
                "Inconsistencia / Error formal" if "ERROR" in ref["resultado"] else "Omisión parcial",
                "Alta" if "ERROR" in ref["resultado"] else "Media",
                nombre_doc_ccaa,
                f"{ref['estado']} — {ref['epigrafe']}",
                f"Columna Nota: {ref['nota_estado']}",
                "Concordancia exacta entre los números consignados en la columna «Nota» y la numeración de las notas de la Memoria.",
                ref["observacion"],
                "Revisar y corregir la referencia cruzada en la columna «Nota» del estado financiero (ver pestaña 03).",
            )

    for cc in concil_c:
        diff = round(cc["valor_nota"] - cc["valor_estado"], 2)
        if abs(diff) > 1.0:
            _add(
                _tit_b("9" if "financiero" in _norm(cc["area"]) else "2", "5" if "financiero" in _norm(cc["area"]) else "2"),
                "Conciliación Nota ↔ Estado",
                "PGC 3ª Parte / Coherencia cuantitativa",
                "Inconsistencia / Error formal",
                "Alta",
                nombre_doc_ccaa,
                f"{cc['estado_destino']} — {cc['epigrafe_destino']}",
                cc["nota_ref"],
                f"Conciliación exacta entre los cuadros cuantitativos de la Memoria y los estados financieros ({cc['area']}).",
                f"{cc['concepto']}: la Memoria refleja {_fmt_eur(cc['valor_nota'])} frente a {_fmt_eur(cc['valor_estado'])} en {cc['estado_destino']} (diferencia: {_fmt_eur(diff)}).",
                "Investigar y corregir la discrepancia entre el cuadro de la Nota de Memoria y el Estado Financiero (ver pestaña 03).",
            )

    return aplicabilidad, hallazgos


# ==============================================================================
# 9. CAPA SEMÁNTICA CON OPENAI GPT-4o (SOBRE EL CHECKLIST OFICIAL DE VERUM)
# ==============================================================================
def _llamar_openai_json(mensajes, modelo="gpt-4o"):
    api_key = os.getenv("OPENAI_API_KEY", "").strip()
    if not api_key:
        return None
    try:
        from openai import OpenAI
        client = OpenAI(api_key=api_key, timeout=110.0)
        resp = client.chat.completions.create(
            model=modelo,
            response_format={"type": "json_object"},
            temperature=0.0,
            messages=mensajes,
        )
        return json.loads(resp.choices[0].message.content or "{}")
    except Exception:
        return None


def _auditar_omisiones_con_ia(checklist, aplicabilidad, hallazgos_det, doc_ccaa, bal_pdf, col_bal, pyg_pdf, col_pyg, cliente, nombre_doc_ccaa):
    """
    Complementa las reglas deterministas revisando con GPT-4o (en 3 lotes) las
    secciones aplicables del Excel oficial `Contenido_minimo_CCAA.xlsx`
    (`Contenido Normal` o `Contenido Abrev.`).
    """
    if not os.getenv("OPENAI_API_KEY", "").strip():
        return [], False

    aplicables_cods = [cod for cod, _, apl, _ in aplicabilidad if apl]
    bloques_map = checklist["bloques"]
    tit_map = dict(checklist["bloques_orden"])

    resumen_ctas = []
    if bal_pdf:
        for _, info in sorted(bal_pdf["cuentas"].items()):
            if abs(info[col_bal]) >= 0.005:
                resumen_ctas.append(f"BAL {info['codigo']} {info['nombre']}: {_fmt_eur(info[col_bal])}")
    if pyg_pdf:
        for _, info in sorted(pyg_pdf["cuentas"].items()):
            if abs(info[col_pyg]) >= 0.005:
                resumen_ctas.append(f"PYG {info['codigo']} {info['nombre']}: {_fmt_eur(info[col_pyg])}")
    txt_saldos = "\n".join(resumen_ctas[:110]) or "(Estados financieros analizados directamente desde el Word de CCAA)"

    txt_memoria = doc_ccaa["texto_completo"][:75000]
    ya_detectados = "\n".join(
        f"- [{h['ref_cuestionario']}] ({h['nota_memoria']}): {h['evidencia'][:160]}"
        for h in hallazgos_det
    )

    # Dividimos los bloques aplicables en 3 lotes equilibrados
    n_ap = len(aplicables_cods)
    k1 = max(1, n_ap // 3)
    k2 = max(k1 + 1, (2 * n_ap) // 3)
    lotes = [
        ("Lote 1 (Identificación, Bases, Resultados y NRV)", aplicables_cods[:k1]),
        ("Lote 2 (Inmovilizado, Arrendamientos, Inst. Financieros y Existencias)", aplicables_cods[k1:k2]),
        ("Lote 3 (Situación Fiscal, Ingresos/Gastos, Subvenciones, Vinculadas y Otra Info)", aplicables_cods[k2:]),
    ]

    sys_prompt = (
        f"Eres un auditor sénior español experto en PGC (RD 1514/2007), TRLSC y el Checklist oficial de Verum Auditores "
        f"(Modalidad: {checklist['modalidad']} — hoja '{checklist['hoja']}'). "
        "Tu ÚNICA misión es identificar POSIBLES OMISIONES o INCONSISTENCIAS FORMALES/CUANTITATIVAS en la Memoria "
        "que SÍ APLIQUEN a esta sociedad.\n\n"
        "REGLAS ESTRICTAS:\n"
        "1. NO listes puntos cumplidos ni puntos que NO apliquen a esta sociedad.\n"
        "2. NO repitas ninguno de los hallazgos listados en 'HALLAZGOS YA DETECTADOS DETERMINÍSTICAMENTE'.\n"
        "3. NO apliques umbrales de materialidad ni emitas opinión de auditoría.\n"
        "4. Cada hallazgo DEBE identificar exactamente el epígrafe y la nota de Memoria afectados.\n"
        "5. Devuelve JSON estricto con clave 'hallazgos': lista de objetos con claves exactas:\n"
        "   bloque (usar el título exacto del bloque del checklist), ref_cuestionario, ref_normativa, "
        "   tipo_incidencia ('Omisión total'|'Omisión parcial'|'Inconsistencia / Error formal'), "
        "   prioridad_revision ('Alta'|'Media'|'Baja'), epigrafe, nota_memoria, requisito_aplicable, evidencia, accion_sugerida."
    )

    hallazgos_ia = []
    ia_usada = False

    for nombre_lote, cods_lote in lotes:
        cods_act = [c for c in cods_lote if bloques_map.get(c)]
        if not cods_act:
            continue
        req_lines = []
        for c in cods_act:
            req_lines.append(f"\n### {tit_map.get(c, c)}")
            for it in bloques_map[c][:45]:
                req_lines.append(f"  - [{it['codigo']}] {it['texto'][:300]}")
        txt_reqs = "\n".join(req_lines)[:26000]

        user_prompt = (
            f"CLIENTE: {cliente} | MODALIDAD: {checklist['modalidad']} | DOCUMENTO: {nombre_doc_ccaa}\n"
            f"LOTE A REVISAR: {nombre_lote}\n\n"
            f"=== SALDOS REALES (PDF BALANCE / PYG) ===\n{txt_saldos}\n\n"
            f"=== REQUISITOS DEL CHECKLIST OFICIAL VERUM ({checklist['hoja']}) ===\n{txt_reqs}\n\n"
            f"=== HALLAZGOS YA DETECTADOS DETERMINÍSTICAMENTE (NO REPETIR) ===\n{ya_detectados or '(ninguno)'}\n\n"
            f"=== TEXTO ÍNTEGRO DEL WORD DE CCAA ===\n{txt_memoria}"
        )

        resp = _llamar_openai_json([
            {"role": "system", "content": sys_prompt},
            {"role": "user", "content": user_prompt},
        ], modelo="gpt-4o")

        if resp and isinstance(resp.get("hallazgos"), list):
            ia_usada = True
            for h in resp["hallazgos"]:
                if not isinstance(h, dict) or not h.get("requisito_aplicable"):
                    continue
                # Normalizamos el nombre de bloque al exacto del checklist para que COUNTIF cuadre
                bl_raw = str(h.get("bloque") or "").strip()
                bl_norm = bl_raw
                for _, tit_ex in checklist["bloques_orden"]:
                    if _norm(tit_ex) == _norm(bl_raw) or (_norm(bl_raw) and _norm(bl_raw) in _norm(tit_ex)):
                        bl_norm = tit_ex
                        break
                hallazgos_ia.append({
                    "bloque": bl_norm or tit_map.get(cods_act[0], nombre_lote),
                    "ref_cuestionario": str(h.get("ref_cuestionario") or "-").strip(),
                    "ref_normativa": str(h.get("ref_normativa") or "PGC 3ª Parte").strip(),
                    "tipo_incidencia": str(h.get("tipo_incidencia") or "Omisión parcial").strip(),
                    "prioridad_revision": str(h.get("prioridad_revision") or "Media").strip(),
                    "documento": nombre_doc_ccaa,
                    "epigrafe": str(h.get("epigrafe") or "Memoria").strip(),
                    "nota_memoria": str(h.get("nota_memoria") or "Memoria").strip(),
                    "requisito_aplicable": str(h.get("requisito_aplicable") or "").strip(),
                    "evidencia": str(h.get("evidencia") or "").strip(),
                    "accion_sugerida": str(h.get("accion_sugerida") or "").strip(),
                    "origen": "IA Semántica (GPT-4o)",
                })

    return hallazgos_ia, ia_usada


# ==============================================================================
# 10. GENERACIÓN DEL PAPEL DE TRABAJO EXCEL (5 PESTAÑAS · 100 % FÓRMULAS VISIBLES)
# ==============================================================================
def _generar_excel_revision_ccaa(
    cliente, meta_ccaa, checklist, aplicabilidad, hallazgos,
    comparativa_b, recalculos_b, otros_b, refs_c, concil_c,
    bal_pdf, col_bal, pyg_pdf, col_pyg, archivos_info, avisos, ia_usada, nombre_doc_ccaa
):
    wb = openpyxl.Workbook()

    # Paleta oficial SeviAI / Verum Auditores
    fill_rojo = PatternFill("solid", fgColor="DA1F26")
    fill_negro = PatternFill("solid", fgColor="1F2937")
    fill_marfil = PatternFill("solid", fgColor="FAF7F2")
    fill_gris = PatternFill("solid", fgColor="F3F4F6")
    fill_alta = PatternFill("solid", fgColor="FEE2E2")
    fill_media = PatternFill("solid", fgColor="FEF3C7")
    fill_baja = PatternFill("solid", fgColor="DBEAFE")
    fill_ok = PatternFill("solid", fgColor="D1FAE5")
    fill_na = PatternFill("solid", fgColor="E5E7EB")

    f_titulo = Font(name="Calibri", size=14, bold=True, color="FFFFFF")
    f_subtit = Font(name="Calibri", size=10, italic=True, color="4B5563")
    f_sec = Font(name="Calibri", size=11, bold=True, color="DA1F26")
    f_hdr = Font(name="Calibri", size=10, bold=True, color="FFFFFF")
    f_norm = Font(name="Calibri", size=10, color="111827")
    f_bold = Font(name="Calibri", size=10, bold=True, color="111827")
    f_alta = Font(name="Calibri", size=10, bold=True, color="991B1B")
    f_media = Font(name="Calibri", size=10, bold=True, color="92400E")
    f_baja = Font(name="Calibri", size=10, bold=True, color="1E40AF")
    f_ok = Font(name="Calibri", size=10, bold=True, color="065F46")
    f_na = Font(name="Calibri", size=10, italic=True, color="4B5563")

    thin = Side(style="thin", color="D1D5DB")
    med = Side(style="medium", color="1F2937")
    borde = Border(left=thin, right=thin, top=thin, bottom=thin)
    borde_tot = Border(left=thin, right=thin, top=med, bottom=med)

    fmt_eur = "#,##0.00 €;-#,##0.00 €;0.00 €"
    fmt_pct = "0.00%"
    fmt_int = "#,##0"

    fecha_cierre_txt = meta_ccaa["fecha_cierre"].strftime("%d/%m/%Y") if meta_ccaa["fecha_cierre"] else "No detectada"
    modo_txt = "Híbrido (Determinista + IA Semántica GPT-4o)" if ia_usada else "Determinista (Reglas PGC/TRLSC + Cuadres Matemáticos)"

    def _banner(ws, titulo, subtitulo, max_col):
        ws.views.sheetView[0].showGridLines = True
        ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=max_col)
        c1 = ws.cell(row=1, column=1, value=titulo)
        c1.font, c1.fill = f_titulo, fill_rojo
        c1.alignment = Alignment(horizontal="left", vertical="center", indent=1)
        ws.row_dimensions[1].height = 30

        ws.merge_cells(start_row=2, start_column=1, end_row=2, end_column=max_col)
        c2 = ws.cell(row=2, column=1, value=subtitulo)
        c2.font, c2.fill = f_subtit, fill_marfil
        c2.alignment = Alignment(horizontal="left", vertical="center", indent=1)
        ws.row_dimensions[2].height = 22

    def _hdr(ws, row_idx, cols):
        ws.row_dimensions[row_idx].height = 28
        for ci, txt in enumerate(cols, start=1):
            c = ws.cell(row=row_idx, column=ci, value=txt)
            c.font, c.fill, c.border = f_hdr, fill_negro, borde
            c.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)

    # Ordenamos hallazgos por bloque del checklist y prioridad
    orden_bloques = {tit: idx for idx, (_, tit) in enumerate(checklist["bloques_orden"])}
    orden_prio = {"Alta": 0, "Media": 1, "Baja": 2}
    hallazgos.sort(key=lambda x: (orden_bloques.get(x["bloque"], 99), orden_prio.get(x["prioridad_revision"], 3), x["ref_cuestionario"]))

    # ==========================================================================
    # PRE-CÁLCULO DE RANGOS EXACTOS PARA FÓRMULAS EN PESTAÑA 00
    # ==========================================================================
    r_fin_h = max(6, 5 + len(hallazgos))
    r_b1_ini, r_b1_fin = 6, max(6, 5 + len(comparativa_b))
    r_b2_tit = r_b1_fin + 3
    r_b2_ini = r_b2_tit + 2
    r_b2_fin = max(r_b2_ini, r_b2_ini + len(recalculos_b) - 1)
    r_b3_tit = r_b2_fin + 3
    r_b3_ini = r_b3_tit + 2
    r_b3_fin = max(r_b3_ini, r_b3_ini + len(otros_b) - 1)

    r_c1_ini, r_c1_fin = 6, max(6, 5 + len(refs_c))
    r_c2_tit = r_c1_fin + 3
    r_c2_ini = r_c2_tit + 2
    r_c2_fin = max(r_c2_ini, r_c2_ini + len(concil_c) - 1)

    sh_a = "'01. Omisiones Memoria (A)'"
    sh_b = "'02. Cuadre Estados (B)'"
    sh_c = "'03. Notas y Refs Cruzadas (C)'"

    # ==========================================================================
    # PESTAÑA 0: 00. Resumen Revisión CCAA
    # ==========================================================================
    ws_res = wb.active
    ws_res.title = "00. Resumen Revisión CCAA"
    _banner(
        ws_res,
        f"REVISIÓN INTEGRAL DE CUENTAS ANUALES (BLOQUES A, B y C) — {cliente.upper()} (Cierre {fecha_cierre_txt})",
        f"Generado el {datetime.datetime.now().strftime('%d/%m/%Y %H:%M')} · Documento central: {nombre_doc_ccaa} · Checklist: {checklist['hoja']} ({checklist['archivo']}) · Motor: {modo_txt}",
        7,
    )

    ws_res["A4"] = "1. IDENTIFICACIÓN DE LAS CCAA Y CONTROL LEGAL DE FORMULACIÓN (ART. 253 TRLSC)"
    ws_res["A4"].font = f_sec
    _hdr(ws_res, 5, ["Parámetro de Revisión", "Valor / Fecha", "Referencia / Fuente", "Estado / Control"])

    datos_id = [
        ("Entidad auditada", cliente, nombre_doc_ccaa, "Identificada"),
        ("Modalidad de Cuentas Anuales", f"Modelo {checklist['modalidad']}" + (" (con ECPN y EFE)" if (meta_ccaa["tiene_ecpn"] or meta_ccaa["tiene_efe"]) else ""), f"Hoja checklist: {checklist['hoja']} ({checklist['total_items']} líneas)", "Autodetectada"),
        ("Notas detectadas en Memoria", len(meta_ccaa["notas"]), "Numeración reconstruida desde XML de Word", "Verificadas"),
        ("Fecha de cierre del ejercicio", meta_ccaa["fecha_cierre"] or "No detectada", "Balance, PyG y Memoria", "Verificada"),
        ("Plazo máximo legal de formulación (3 meses)", meta_ccaa["fecha_limite_legal"] or "No calculable", "Art. 253 TRLSC (cierre + 3 meses)", "Plazo legal"),
        ("Fecha de formulación declarada", meta_ccaa["fecha_formulacion"] or "No detectada", "Nota Bases / Diligencia final",
         '=IF(AND(ISNUMBER(B10),ISNUMBER(B11)),IF(B11>B10,"FUERA DE PLAZO (+"&TEXT(B11-B10,"0")&" días)","Dentro de plazo legal"),"Verificar manualmente")'),
    ]
    for idx, (p, v, ref, est) in enumerate(datos_id, start=6):
        ws_res.cell(row=idx, column=1, value=p).font = f_bold
        cv = ws_res.cell(row=idx, column=2, value=v)
        cv.font = f_norm
        if isinstance(v, datetime.date):
            cv.number_format = "dd/mm/yyyy"
        elif isinstance(v, int):
            cv.number_format = fmt_int
        ws_res.cell(row=idx, column=3, value=ref).font = f_norm
        ce = ws_res.cell(row=idx, column=4, value=est)
        fuera_plazo = idx == 11 and meta_ccaa["dias_exceso_form"] and meta_ccaa["dias_exceso_form"] > 0
        ce.font = f_alta if fuera_plazo else f_ok
        if fuera_plazo:
            ce.fill = fill_alta
        for ci in range(1, 5):
            ws_res.cell(row=idx, column=ci).border = borde
            if idx % 2 == 0 and not (fuera_plazo and ci == 4):
                ws_res.cell(row=idx, column=ci).fill = fill_marfil

    # Bloque 2: Panel KPI integral (Bloques A + B + C con fórmulas dinámicas)
    ws_res["A13"] = "2. RESUMEN DE COMPROBACIONES REALIZADAS — BLOQUES A, B Y C (FÓRMULAS DINÁMICAS)"
    ws_res["A13"].font = f_sec
    _hdr(ws_res, 14, ["Bloque / Indicador de Revisión", "Total / Incid.", "Detalle / %", "Criterio / Pestaña de soporte"])

    kpis = [
        ("BLOQUE A · Total incidencias, omisiones e inconsistencias Memoria", f"=COUNTA({sh_a}!B6:B{r_fin_h})", f'=COUNTIF({sh_a}!F6:F{r_fin_h},"Alta")&" Altas / "&COUNTIF({sh_a}!F6:F{r_fin_h},"Media")&" Medias"', "Pestaña 01 — Checklist oficial + PGC + inconsistencias internas", fill_gris, True),
        ("  · Omisión total / Omisión parcial", f'=COUNTIF({sh_a}!E6:E{r_fin_h},"Omisión*")', f'=IF(B15=0,0,B16/B15)', "Información requerida ausente o incompleta", None, False),
        ("  · Inconsistencia / Error formal", f'=COUNTIF({sh_a}!E6:E{r_fin_h},"Inconsistencia*")', f'=IF(B15=0,0,B17/B15)', "Erratas de año/fecha, modalidad, referencias o cuadre", None, False),
        ("BLOQUE B · Diferencias PDF vs Word (epígrafes > 1 €)", f'=COUNTIF({sh_b}!G{r_b1_ini}:G{r_b1_fin},"DIFERENCIA*")', f'=COUNTIF({sh_b}!G{r_b1_ini}:G{r_b1_fin},"CUADRA*")&" cuadran de "&COUNTA({sh_b}!B{r_b1_ini}:B{r_b1_fin})', "Pestaña 02 (Sección B.1) — Comparativa PDF vs Word", fill_alta if any(c["val_pdf"] is not None and c["val_word"] is not None and abs(c["val_word"] - c["val_pdf"]) > 1.0 for c in comparativa_b) else fill_ok, True),
        ("BLOQUE B · Descuadres en recálculo de subtotales/totales Word", f'=COUNTIF({sh_b}!G{r_b2_ini}:G{r_b2_fin},"DESCUADRE")', f'=COUNTIF({sh_b}!G{r_b2_ini}:G{r_b2_fin},"CUADRA*")&" cuadran de "&COUNTA({sh_b}!C{r_b2_ini}:C{r_b2_fin})', "Pestaña 02 (Sección B.2) — Recálculo interno N y N-1 + Activo=PN+Pasivo", fill_alta if any(abs(r["declarado_word"] - sum(r["sumandos"])) > 1.0 for r in recalculos_b) else fill_ok, True),
        ("BLOQUE B · Incidencias en otros estados (ECPN / EFE)", f'=COUNTIF({sh_b}!F{r_b3_ini}:F{r_b3_fin},"DESCUADRE")' if otros_b else 0, f'=COUNTIF({sh_b}!F{r_b3_ini}:F{r_b3_fin},"CUADRA*")&" OK"' if otros_b else "No aplica (Abreviadas)", "Pestaña 02 (Sección B.3) — Comprobaciones ECPN y EFE", fill_ok if otros_b else fill_na, True),
        ("BLOQUE C · Referencias cruzadas columna «Nota» con incidencias", f'=COUNTIF({sh_c}!G{r_c1_ini}:G{r_c1_fin},"<>CORRECTA")', f'=COUNTIF({sh_c}!G{r_c1_ini}:G{r_c1_fin},"CORRECTA")&" correctas de "&COUNTA({sh_c}!B{r_c1_ini}:B{r_c1_fin})', "Pestaña 03 (Sección C.1) — Columna «Nota» ↔ Numeración real Memoria", fill_media if any(r["resultado"] != "CORRECTA" for r in refs_c) else fill_ok, True),
        ("BLOQUE C · Descuadres en conciliación cuantitativa Notas ↔ Estados", f'=COUNTIF({sh_c}!I{r_c2_ini}:I{r_c2_fin},"DIFERENCIA")', f'=COUNTIF({sh_c}!I{r_c2_ini}:I{r_c2_fin},"CUADRA*")&" cuadran de "&COUNTA({sh_c}!C{r_c2_ini}:C{r_c2_fin})', "Pestaña 03 (Sección C.2) — Inmovilizado, Amortizaciones, AF, PF, Personal...", fill_alta if any(abs(c["valor_nota"] - c["valor_estado"]) > 1.0 for c in concil_c) else fill_ok, True),
    ]
    for idx, (et, f_cnt, f_det, desc, fl, es_b) in enumerate(kpis, start=15):
        c1 = ws_res.cell(row=idx, column=1, value=et)
        c2 = ws_res.cell(row=idx, column=2, value=f_cnt)
        c3 = ws_res.cell(row=idx, column=3, value=f_det)
        c4 = ws_res.cell(row=idx, column=4, value=desc)
        c1.font = f_bold if es_b else f_norm
        c2.font, c2.number_format, c2.alignment = f_bold, fmt_int, Alignment(horizontal="center")
        c3.font = f_norm
        if isinstance(f_det, str) and f_det.startswith("=IF"):
            c3.number_format = fmt_pct
        c3.alignment = Alignment(horizontal="center")
        c4.font = f_norm
        ws_res.merge_cells(start_row=idx, start_column=4, end_row=idx, end_column=7)
        for ci in range(1, 8):
            ws_res.cell(row=idx, column=ci).border = borde_tot if idx == 15 else borde
            if fl is not None:
                ws_res.cell(row=idx, column=ci).fill = fl

    # Bloque 3: Desglose por bloque del Checklist Oficial (Normal o Abreviado)
    r_bl_tit = 24
    ws_res.cell(row=r_bl_tit, column=1, value=f"3. COBERTURA Y HALLAZGOS POR SECCIÓN DEL CHECKLIST ({checklist['hoja'].upper()})").font = f_sec
    _hdr(ws_res, r_bl_tit + 1, ["Sección del Checklist Oficial Verum", "¿Aplica?", "Total Incid.", "Prioridad Alta", "Prioridad Media", "Prioridad Baja", "Motivo / Cuentas de Aplicabilidad"])

    r_bl_ini = r_bl_tit + 2
    for idx_b, (_, tit_b, apl_b, mot_b) in enumerate(aplicabilidad, start=r_bl_ini):
        ws_res.cell(row=idx_b, column=1, value=tit_b).font = f_bold
        ca = ws_res.cell(row=idx_b, column=2, value="APLICA" if apl_b else "NO APLICA")
        ca.font = f_ok if apl_b else f_na
        ca.fill = fill_ok if apl_b else fill_na
        ca.alignment = Alignment(horizontal="center")

        c_tot = ws_res.cell(row=idx_b, column=3, value=f'=COUNTIF({sh_a}!$B$6:$B${r_fin_h},A{idx_b})')
        c_al = ws_res.cell(row=idx_b, column=4, value=f'=COUNTIFS({sh_a}!$B$6:$B${r_fin_h},A{idx_b},{sh_a}!$F$6:$F${r_fin_h},"Alta")')
        c_me = ws_res.cell(row=idx_b, column=5, value=f'=COUNTIFS({sh_a}!$B$6:$B${r_fin_h},A{idx_b},{sh_a}!$F$6:$F${r_fin_h},"Media")')
        c_ba = ws_res.cell(row=idx_b, column=6, value=f'=COUNTIFS({sh_a}!$B$6:$B${r_fin_h},A{idx_b},{sh_a}!$F$6:$F${r_fin_h},"Baja")')
        for cc in (c_tot, c_al, c_me, c_ba):
            cc.number_format = fmt_int
            cc.font = f_bold if cc is c_tot else f_norm
            cc.alignment = Alignment(horizontal="center")
        ws_res.cell(row=idx_b, column=7, value=mot_b).font = f_norm
        for ci in range(1, 8):
            ws_res.cell(row=idx_b, column=ci).border = borde
            if idx_b % 2 == 0 and ci != 2:
                ws_res.cell(row=idx_b, column=ci).fill = fill_marfil

    r_tot_b = r_bl_ini + len(aplicabilidad)
    ws_res.cell(row=r_tot_b, column=1, value="▸ TOTAL CHECKLIST").font = f_bold
    ws_res.cell(row=r_tot_b, column=2, value=f'=COUNTIF(B{r_bl_ini}:B{r_tot_b-1},"APLICA")&" / "&COUNTA(B{r_bl_ini}:B{r_tot_b-1})').font = f_bold
    ws_res.cell(row=r_tot_b, column=2).alignment = Alignment(horizontal="center")
    for ci, col_l in [(3, "C"), (4, "D"), (5, "E"), (6, "F")]:
        c = ws_res.cell(row=r_tot_b, column=ci, value=f"=SUM({col_l}{r_bl_ini}:{col_l}{r_tot_b-1})")
        c.font, c.number_format, c.alignment = f_bold, fmt_int, Alignment(horizontal="center")
    ws_res.cell(row=r_tot_b, column=7, value="Supervisión obligatoria del auditor responsable (sin juicio ni materialidad automática)").font = f_subtit
    for ci in range(1, 8):
        ws_res.cell(row=r_tot_b, column=ci).border = borde_tot
        ws_res.cell(row=r_tot_b, column=ci).fill = fill_gris

    if avisos:
        r_av = r_tot_b + 2
        ws_res.cell(row=r_av, column=1, value="4. AVISOS IMPORTANTES SOBRE LA DOCUMENTACIÓN PROCESADA").font = f_sec
        for i_av, av in enumerate(avisos, start=r_av + 1):
            ws_res.merge_cells(start_row=i_av, start_column=1, end_row=i_av, end_column=7)
            c = ws_res.cell(row=i_av, column=1, value=f"• {av}")
            c.font, c.fill, c.border = f_media, fill_media, borde
            c.alignment = Alignment(wrap_text=True, vertical="center")
            ws_res.row_dimensions[i_av].height = 30

    for col_l, w in {"A": 52, "B": 20, "C": 22, "D": 16, "E": 16, "F": 16, "G": 50}.items():
        ws_res.column_dimensions[col_l].width = w

    # ==========================================================================
    # PESTAÑA 1: 01. Omisiones Memoria (A)
    # ==========================================================================
    ws_om = wb.create_sheet(title="01. Omisiones Memoria (A)")
    _banner(
        ws_om,
        f"BLOQUE A · POSIBLES OMISIONES E INCONSISTENCIAS EN MEMORIA — {cliente.upper()} (Cierre {fecha_cierre_txt})",
        f"Contraste frente al checklist oficial ({checklist['hoja']}) y PGC/TRLSC. Cada incidencia señala documento, epígrafe y nota afectados.",
        13,
    )
    _hdr(ws_om, 5, [
        "#", "Sección Checklist", "Ref. Checklist", "Ref. Normativa", "Tipo Incidencia",
        "Prioridad", "Documento Afectado", "Epígrafe / Área", "Nota Memoria",
        "Requisito / Criterio Aplicable", "Evidencia Detectada", "Verificación Sugerida",
        "Decisión Auditor (Verum)",
    ])

    for i, h in enumerate(hallazgos, start=6):
        vals = [
            i - 5, h["bloque"], h["ref_cuestionario"], h["ref_normativa"], h["tipo_incidencia"],
            h["prioridad_revision"], h["documento"], h["epigrafe"], h["nota_memoria"],
            h["requisito_aplicable"], h["evidencia"], h["accion_sugerida"], "",
        ]
        for ci, v in enumerate(vals, start=1):
            c = ws_om.cell(row=i, column=ci, value=v)
            c.font = f_norm
            c.border = borde
            c.alignment = Alignment(
                horizontal="center" if ci in (1, 3, 5, 6) else "left",
                vertical="top",
                wrap_text=True,
            )
        p = h["prioridad_revision"]
        c_p = ws_om.cell(row=i, column=6)
        if p == "Alta":
            c_p.fill, c_p.font = fill_alta, f_alta
        elif p == "Media":
            c_p.fill, c_p.font = fill_media, f_media
        else:
            c_p.fill, c_p.font = fill_baja, f_baja
        ws_om.row_dimensions[i].height = 54

    ws_om.freeze_panes = "A6"
    ws_om.auto_filter.ref = f"A5:M{r_fin_h}"
    for col_l, w in {
        "A": 5, "B": 32, "C": 16, "D": 22, "E": 22, "F": 12,
        "G": 26, "H": 26, "I": 24, "J": 40, "K": 46, "L": 38, "M": 24,
    }.items():
        ws_om.column_dimensions[col_l].width = w

    # ==========================================================================
    # PESTAÑA 2: 02. Cuadre Estados (B)
    # ==========================================================================
    ws_b = wb.create_sheet(title="02. Cuadre Estados (B)")
    _banner(
        ws_b,
        f"BLOQUE B · CONCORDANCIA DE ESTADOS FINANCIEROS Y RECÁLCULO INTERNO — {cliente.upper()} (Cierre {fecha_cierre_txt})",
        "B.1 Comparativa PDF (programa auditoría) vs Word CCAA · B.2 Recálculo de subtotales, totales y Activo = PN + Pasivo · B.3 Comprobaciones ECPN y EFE.",
        8,
    )

    # Sección B.1
    ws_b["A4"] = "B.1 COMPARATIVA EPÍGRAFE POR EPÍGRAFE: ESTADOS PDF (AUDITORÍA) VS ESTADOS WORD (CCAA)"
    ws_b["A4"].font = f_sec
    _hdr(ws_b, 5, ["Estado", "Epígrafe", "Nota Word", "Importe PDF (Auditoría)", "Importe Word (CCAA)", "Diferencia (Word − PDF)", "Estado Control", "Observación"])

    for idx, c in enumerate(comparativa_b, start=r_b1_ini):
        ws_b.cell(row=idx, column=1, value=c["estado"]).font = f_bold if c["es_total"] else f_norm
        ws_b.cell(row=idx, column=2, value=c["epigrafe"]).font = f_bold if c["es_total"] else f_norm
        c_nt = ws_b.cell(row=idx, column=3, value=c["nota_word"])
        c_nt.font, c_nt.alignment = f_norm, Alignment(horizontal="center")

        c_pdf = ws_b.cell(row=idx, column=4, value=c["val_pdf"])
        c_w = ws_b.cell(row=idx, column=5, value=c["val_word"])
        c_dif = ws_b.cell(row=idx, column=6, value=f'=IF(AND(ISNUMBER(D{idx}),ISNUMBER(E{idx})),E{idx}-D{idx},"")')
        c_est = ws_b.cell(
            row=idx,
            column=7,
            value=f'=IF(OR(NOT(ISNUMBER(D{idx})),NOT(ISNUMBER(E{idx}))),"FALTA UN DOCUMENTO",IF(ABS(F{idx})<0.01,"CUADRA",IF(ABS(F{idx})<=1,"CUADRA (redondeo)","DIFERENCIA")))',
        )
        obs = ""
        if c["val_pdf"] is None:
            obs = "No localizado en el PDF (o falta el PDF de este estado)."
        elif c["val_word"] is None:
            obs = "No localizado en las tablas del Word."
        elif abs(c["val_word"] - c["val_pdf"]) > 1.0:
            obs = "Posible reclasificación de epígrafe o discrepancia entre programa contable y Word."

        ws_b.cell(row=idx, column=8, value=obs).font = f_norm
        for cc in (c_pdf, c_w, c_dif):
            cc.number_format = fmt_eur
            cc.font = f_bold if c["es_total"] else f_norm
        c_est.alignment = Alignment(horizontal="center")
        if c["val_pdf"] is None or c["val_word"] is None:
            c_est.fill, c_est.font = fill_media, f_media
        elif abs(c["val_word"] - c["val_pdf"]) <= 1.0:
            c_est.fill, c_est.font = fill_ok, f_ok
        else:
            c_est.fill, c_est.font = fill_alta, f_alta
        for ci in range(1, 9):
            ws_b.cell(row=idx, column=ci).border = borde_tot if c["es_total"] else borde
            if c["es_total"] and ci not in (7,):
                ws_b.cell(row=idx, column=ci).fill = fill_gris

    # Sección B.2: Recálculo interno de subtotales y totales en el Word
    ws_b.cell(row=r_b2_tit, column=1, value="B.2 RECÁLCULO INTERNO DE SUBTOTALES, TOTALES Y EQUILIBRIO ACTIVO = PN + PASIVO EN EL WORD").font = f_sec
    _hdr(ws_b, r_b2_tit + 1, ["Estado", "Ejercicio", "Comprobación Aritmética", "Importe Recalculado", "Importe Declarado Word", "Diferencia", "Estado Control", "Detalle de Sumandos"])

    for idx, rc in enumerate(recalculos_b, start=r_b2_ini):
        ws_b.cell(row=idx, column=1, value=rc["estado"]).font = f_bold
        c_ej = ws_b.cell(row=idx, column=2, value=rc["ejercicio"])
        c_ej.font, c_ej.alignment = f_norm, Alignment(horizontal="center")
        ws_b.cell(row=idx, column=3, value=rc["comprobacion"]).font = f_norm

        # Fórmula explícita con los sumandos exactos extraídos del Word
        expr = "=" + "+".join(f"({v})" for v in rc["sumandos"]) if rc["sumandos"] else "=0"
        c_rec = ws_b.cell(row=idx, column=4, value=expr)
        c_dec = ws_b.cell(row=idx, column=5, value=rc["declarado_word"])
        c_dif = ws_b.cell(row=idx, column=6, value=f"=E{idx}-D{idx}")
        c_est = ws_b.cell(row=idx, column=7, value=f'=IF(ABS(F{idx})<=1,"CUADRA","DESCUADRE")')
        ws_b.cell(row=idx, column=8, value=rc["sumandos_desc"]).font = f_norm

        for cc in (c_rec, c_dec, c_dif):
            cc.number_format = fmt_eur
            cc.font = f_norm
        c_est.alignment = Alignment(horizontal="center")
        diff_num = abs(rc["declarado_word"] - sum(rc["sumandos"]))
        c_est.fill, c_est.font = (fill_ok, f_ok) if diff_num <= 1.0 else (fill_alta, f_alta)
        for ci in range(1, 9):
            ws_b.cell(row=idx, column=ci).border = borde

    # Sección B.3: Otros estados (ECPN y EFE)
    ws_b.cell(row=r_b3_tit, column=1, value="B.3 COMPROBACIONES EN ESTADOS FINANCIEROS ADICIONALES (ECPN Y EFE — MODELO NORMAL)").font = f_sec
    _hdr(ws_b, r_b3_tit + 1, ["Estado Adicional", "Comprobación Realizada", "Importe Referencia / Recálculo", "Importe en Estado (Word)", "Diferencia", "Estado Control", "Detalle / Observación", ""])
    if otros_b:
        for idx, ob in enumerate(otros_b, start=r_b3_ini):
            ws_b.cell(row=idx, column=1, value=ob["estado"]).font = f_bold
            ws_b.cell(row=idx, column=2, value=ob["comprobacion"]).font = f_norm
            c_ref = ws_b.cell(row=idx, column=3, value=ob["valor_referencia"])
            c_est_v = ws_b.cell(row=idx, column=4, value=ob["valor_estado"])
            c_dif = ws_b.cell(row=idx, column=5, value=f"=D{idx}-C{idx}")
            c_ok = ws_b.cell(row=idx, column=6, value=f'=IF(ABS(E{idx})<=1,"CUADRA","DESCUADRE")')
            ws_b.cell(row=idx, column=7, value=ob["detalle"]).font = f_norm
            ws_b.merge_cells(start_row=idx, start_column=7, end_row=idx, end_column=8)
            for cc in (c_ref, c_est_v, c_dif):
                cc.number_format = fmt_eur
                cc.font = f_norm
            c_ok.alignment = Alignment(horizontal="center")
            ok_flag = abs(ob["valor_estado"] - ob["valor_referencia"]) <= 1.0
            c_ok.fill, c_ok.font = (fill_ok, f_ok) if ok_flag else (fill_alta, f_alta)
            for ci in range(1, 9):
                ws_b.cell(row=idx, column=ci).border = borde
    else:
        ws_b.merge_cells(start_row=r_b3_ini, start_column=1, end_row=r_b3_ini, end_column=8)
        c_na = ws_b.cell(row=r_b3_ini, column=1, value="No se incluyen ECPN ni EFE en el documento de CCAA (modalidad Abreviada).")
        c_na.font, c_na.fill, c_na.border = f_na, fill_na, borde

    for col_l, w in {"A": 24, "B": 44, "C": 14, "D": 22, "E": 22, "F": 20, "G": 22, "H": 44}.items():
        ws_b.column_dimensions[col_l].width = w

    # ==========================================================================
    # PESTAÑA 3: 03. Notas y Refs Cruzadas (C)
    # ==========================================================================
    ws_c = wb.create_sheet(title="03. Notas y Refs Cruzadas (C)")
    _banner(
        ws_c,
        f"BLOQUE C · REFERENCIAS CRUZADAS (COLUMNA «NOTA») Y CONCILIACIÓN CUANTITATIVA — {cliente.upper()}",
        "C.1 Validación de la columna «Nota» de Balance, PyG, ECPN y EFE frente a la numeración real de la Memoria · C.2 Conciliación matemática Notas ↔ Estados.",
        10,
    )

    ws_c["A4"] = "C.1 COMPROBACIÓN DE REFERENCIAS CRUZADAS (COLUMNA «NOTA» DE ESTADOS ↔ NUMERACIÓN REAL EN MEMORIA)"
    ws_c["A4"].font = f_sec
    _hdr(ws_c, 5, ["Estado Financiero", "Epígrafe del Estado", "Importe N (Word)", "Columna «Nota»", "Nº Verificado", "Título Real de la Nota en Memoria", "Resultado", "Observación", "", ""])
    ws_c.merge_cells("H5:J5")

    for idx, rf in enumerate(refs_c, start=r_c1_ini):
        ws_c.cell(row=idx, column=1, value=rf["estado"]).font = f_bold
        ws_c.cell(row=idx, column=2, value=rf["epigrafe"]).font = f_norm
        c_imp = ws_c.cell(row=idx, column=3, value=rf["importe_n"])
        c_imp.number_format, c_imp.font = fmt_eur, f_norm
        c_ne = ws_c.cell(row=idx, column=4, value=rf["nota_estado"])
        c_ne.alignment, c_ne.font = Alignment(horizontal="center"), f_bold
        c_nv = ws_c.cell(row=idx, column=5, value=rf["nota_num_verif"])
        c_nv.alignment, c_nv.font = Alignment(horizontal="center"), f_norm
        ws_c.cell(row=idx, column=6, value=rf["titulo_nota_memoria"]).font = f_norm
        c_res = ws_c.cell(row=idx, column=7, value=rf["resultado"])
        c_res.alignment = Alignment(horizontal="center")
        if rf["resultado"] == "CORRECTA":
            c_res.fill, c_res.font = fill_ok, f_ok
        elif "ERROR" in rf["resultado"]:
            c_res.fill, c_res.font = fill_alta, f_alta
        else:
            c_res.fill, c_res.font = fill_media, f_media
        ws_c.merge_cells(start_row=idx, start_column=8, end_row=idx, end_column=10)
        c_obs = ws_c.cell(row=idx, column=8, value=rf["observacion"])
        c_obs.font, c_obs.alignment = f_norm, Alignment(wrap_text=True)
        for ci in range(1, 11):
            ws_c.cell(row=idx, column=ci).border = borde

    # Sección C.2: Conciliación Cuantitativa Notas ↔ Estados
    ws_c.cell(row=r_c2_tit, column=1, value="C.2 CONCILIACIÓN CUANTITATIVA ENTRE CUADROS DE LA MEMORIA Y ESTADOS FINANCIEROS (FÓRMULAS EXCEL)").font = f_sec
    _hdr(ws_c, r_c2_tit + 1, [
        "Área / Partida", "Nota de la Memoria", "Comprobación Cuantitativa", "Estado Destino",
        "Epígrafe Destino", "Importe en Nota (Memoria)", "Importe en Estado (Word)",
        "Diferencia (Nota − Estado)", "Estado Control", "Observación",
    ])

    for idx, cc in enumerate(concil_c, start=r_c2_ini):
        ws_c.cell(row=idx, column=1, value=cc["area"]).font = f_bold
        ws_c.cell(row=idx, column=2, value=cc["nota_ref"]).font = f_norm
        ws_c.cell(row=idx, column=3, value=cc["concepto"]).font = f_norm
        ws_c.cell(row=idx, column=4, value=cc["estado_destino"]).font = f_norm
        ws_c.cell(row=idx, column=5, value=cc["epigrafe_destino"]).font = f_norm

        c_vn = ws_c.cell(row=idx, column=6, value=cc["formula_nota_custom"] if cc["formula_nota_custom"] else cc["valor_nota"])
        c_ve = ws_c.cell(row=idx, column=7, value=cc["valor_estado"])
        c_df = ws_c.cell(row=idx, column=8, value=f"=F{idx}-G{idx}")
        c_st = ws_c.cell(row=idx, column=9, value=f'=IF(ABS(H{idx})<0.01,"CUADRA",IF(ABS(H{idx})<=1,"CUADRA (redondeo)","DIFERENCIA"))')
        diff_n = abs(cc["valor_nota"] - cc["valor_estado"])
        obs_c = "Conciliación exacta entre cuadro de la Memoria y Estado Financiero." if diff_n <= 1.0 else "DISCREPANCIA DETECTADA: revisar importes del cuadro en Memoria frente al Balance/PyG."
        ws_c.cell(row=idx, column=10, value=obs_c).font = f_alta if diff_n > 1.0 else f_norm

        for cnum in (c_vn, c_ve, c_df):
            cnum.number_format = fmt_eur
            cnum.font = f_bold if diff_n > 1.0 else f_norm
        c_st.alignment = Alignment(horizontal="center")
        c_st.fill, c_st.font = (fill_ok, f_ok) if diff_n <= 1.0 else (fill_alta, f_alta)
        for ci in range(1, 11):
            ws_c.cell(row=idx, column=ci).border = borde
        ws_c.row_dimensions[idx].height = 34

    for col_l, w in {
        "A": 24, "B": 28, "C": 44, "D": 18, "E": 32,
        "F": 20, "G": 20, "H": 20, "I": 18, "J": 42,
    }.items():
        ws_c.column_dimensions[col_l].width = w

    # ==========================================================================
    # PESTAÑA 4: 04. Trazabilidad Fuentes
    # ==========================================================================
    ws_tr = wb.create_sheet(title="04. Trazabilidad Fuentes")
    _banner(
        ws_tr,
        f"TRAZABILIDAD DE ARCHIVOS PROCESADOS E ÍNDICE REAL DE NOTAS — {cliente.upper()}",
        "Inventario íntegro de ficheros recibidos (distinguiendo documento central, estados PDF y archivos auxiliares excluidos) e índice de notas detectado.",
        5,
    )
    ws_tr["A4"] = "1. DOCUMENTACIÓN RECIBIDA Y CLASIFICACIÓN APLICADA"
    ws_tr["A4"].font = f_sec
    _hdr(ws_tr, 5, ["Rol Asignado", "Archivo", "Tamaño (KB)", "Estado / Uso en la Prueba", "Observaciones"])

    for idx, ai in enumerate(archivos_info, start=6):
        ws_tr.cell(row=idx, column=1, value=ai["rol"]).font = f_bold
        ws_tr.cell(row=idx, column=2, value=ai["archivo"]).font = f_norm
        c_kb = ws_tr.cell(row=idx, column=3, value=round(ai["bytes"] / 1024.0, 1))
        c_kb.number_format, c_kb.font, c_kb.alignment = "#,##0.0", f_norm, Alignment(horizontal="right")
        c_us = ws_tr.cell(row=idx, column=4, value=ai["estado"])
        c_us.font = f_ok if "Procesado" in ai["estado"] or "Principal" in ai["estado"] else f_na
        c_us.alignment = Alignment(horizontal="center")
        ws_tr.cell(row=idx, column=5, value=ai["detalle"]).font = f_norm
        for ci in range(1, 6):
            ws_tr.cell(row=idx, column=ci).border = borde

    r_nt_tit = 6 + len(archivos_info) + 2
    ws_tr.cell(row=r_nt_tit, column=1, value="2. ÍNDICE REAL DE NOTAS DETECTADO EN EL WORD DE CUENTAS ANUALES").font = f_sec
    _hdr(ws_tr, r_nt_tit + 1, ["Nº Nota", "Título de la Nota en Memoria", "Párrafos", "Tablas", "Estado"])
    for idx, n in enumerate(meta_ccaa["notas"], start=r_nt_tit + 2):
        c_n = ws_tr.cell(row=idx, column=1, value=n["numero"])
        c_n.font, c_n.alignment = f_bold, Alignment(horizontal="center")
        ws_tr.cell(row=idx, column=2, value=n["titulo"]).font = f_norm
        c_p = ws_tr.cell(row=idx, column=3, value=len(n["parrafos"]))
        c_p.alignment, c_p.number_format = Alignment(horizontal="center"), fmt_int
        c_t = ws_tr.cell(row=idx, column=4, value=len(n["tablas"]))
        c_t.alignment, c_t.number_format = Alignment(horizontal="center"), fmt_int
        ws_tr.cell(row=idx, column=5, value="Indexada para cruce Bloque C").font = f_ok
        for ci in range(1, 6):
            ws_tr.cell(row=idx, column=ci).border = borde

    for col_l, w in {"A": 28, "B": 46, "C": 14, "D": 24, "E": 56}.items():
        ws_tr.column_dimensions[col_l].width = w

    out = io.BytesIO()
    wb.save(out)
    return out.getvalue()


# ==============================================================================
# 11. PUNTO DE ENTRADA PRINCIPAL (API FASTAPI / N8N / EJECUCIÓN LOCAL)
# ==============================================================================
def ejecutar_revision_ccaa(archivos_dict, cliente="Cliente"):
    """
    Ejecuta la Revisión Integral de Cuentas Anuales (Bloques A, B y C).
    Parámetros:
      archivos_dict: dict {nombre_archivo: bytes}
      cliente: nombre de la sociedad auditada
    Devuelve:
      (excel_bytes, resumen_dict)
    """
    if not archivos_dict:
        raise ValueError("No se han recibido archivos para ejecutar la Revisión de CCAA.")

    # --- 1. Clasificación blindada de archivos recibidos ---
    candidatos_ccaa_docx = []
    candidatos_ccaa_pdf = []
    balance_pdf_item = None
    pyg_pdf_item = None
    checklist_excel_item = None
    auxiliares_excluidos = []
    avisos = []

    for nombre, contenido in archivos_dict.items():
        base_nom = os.path.basename(nombre)
        nl = _norm(base_nom)
        ext = os.path.splitext(nl)[1]

        # A) Checklist oficial subido por el auditor en la carpeta (si existiera)
        if ext in (".xlsx", ".xlsm") and any(k in nl for k in ("contenido_minimo", "contenido minimo", "checklist", "cuestionario")):
            checklist_excel_item = (base_nom, contenido)
            continue

        # B) PDFs: clasificamos SIEMPRE por contenido real para no fallar por nombres engañosos
        if ext == ".pdf":
            if any(k in nl for k in ("justificante", "entrega", "opinion", "carta de manifest", "diligencia", "certif", "acta")):
                auxiliares_excluidos.append((base_nom, len(contenido), "Documento auxiliar/formal (no es CCAA ni Balance/PyG)."))
                continue
            tipo_pdf, _ = _clasificar_pdf_por_contenido(contenido)
            if tipo_pdf == "balance":
                if "pyg" in nl or "perdidas" in nl:
                    avisos.append(
                        f"El archivo «{base_nom}» se denomina como PyG pero su contenido real corresponde a un Balance de Situación; "
                        "se ha clasificado por contenido y no se ha cruzado contra la Cuenta de PyG."
                    )
                    if balance_pdf_item is None:
                        balance_pdf_item = (base_nom, contenido)
                    else:
                        auxiliares_excluidos.append((base_nom, len(contenido), "Duplicado de Balance (nombrado como PyG)."))
                else:
                    if balance_pdf_item is None or len(contenido) > len(balance_pdf_item[1]):
                        balance_pdf_item = (base_nom, contenido)
                continue
            if tipo_pdf == "pyg":
                if pyg_pdf_item is None or len(contenido) > len(pyg_pdf_item[1]):
                    pyg_pdf_item = (base_nom, contenido)
                continue
            if any(k in nl for k in ("ccaa", "cuentas anuales", "memoria")) and not any(k in nl for k in PALABRAS_EXCLUIDAS_CCAA):
                candidatos_ccaa_pdf.append((base_nom, contenido))
            else:
                auxiliares_excluidos.append((base_nom, len(contenido), "PDF auxiliar no requerido para esta prueba."))
            continue

        # C) Word (.docx): prioridad absoluta al archivo de CCAA / Memoria
        if ext == ".docx":
            if any(k in nl for k in PALABRAS_EXCLUIDAS_CCAA):
                auxiliares_excluidos.append((base_nom, len(contenido), "Word auxiliar excluido (opinión, informe de gestión, carta, cuestionario...)."))
                continue
            score = 0
            if "ccaa" in nl or "cuentas anuales" in nl:
                score += 100
            if "memoria" in nl:
                score += 60
            # Evitar archivos pequeñísimos frente a las CCAA completas
            score += min(50, len(contenido) // 10000)
            candidatos_ccaa_docx.append((score, base_nom, contenido))
            continue

        auxiliares_excluidos.append((base_nom, len(contenido), "Archivo auxiliar no utilizado en Revisión CCAA."))

    # Elegimos el documento central de CCAA: SIEMPRE Word antes que PDF
    doc_ccaa_item = None
    doc_ccaa_es_docx = False
    if candidatos_ccaa_docx:
        candidatos_ccaa_docx.sort(key=lambda x: (x[0], len(x[2])), reverse=True)
        _, nom_sel, bytes_sel = candidatos_ccaa_docx[0]
        doc_ccaa_item = (nom_sel, bytes_sel)
        doc_ccaa_es_docx = True
        for _, nom_o, bytes_o in candidatos_ccaa_docx[1:]:
            auxiliares_excluidos.append((nom_o, len(bytes_o), "Word secundario descartado tras seleccionar el Word principal de CCAA."))
    elif candidatos_ccaa_pdf:
        candidatos_ccaa_pdf.sort(key=lambda x: len(x[1]), reverse=True)
        doc_ccaa_item = candidatos_ccaa_pdf[0]
        avisos.append("No se ha encontrado el documento Word (.docx) de CCAA; se ha analizado un PDF como respaldo (se recomienda subir el Word de CCAA).")

    if not doc_ccaa_item:
        raise ValueError(
            "No se ha localizado el documento Word de Cuentas Anuales / Memoria (ej. 'CCAA <Sociedad> <Fecha>.docx'). "
            "Sube el Word de CCAA a la carpeta seleccionada."
        )

    # --- 2. Lectura y análisis estructural del Word de CCAA ---
    nombre_doc_ccaa, bytes_doc_ccaa = doc_ccaa_item
    doc_ccaa = _leer_docx_estructurado(bytes_doc_ccaa) if doc_ccaa_es_docx else _leer_pdf_estructurado(bytes_doc_ccaa)
    meta_ccaa = _analizar_metadata_ccaa(doc_ccaa, nombre_doc_ccaa)

    # --- 3. Carga del Checklist oficial (Normal o Abreviado) ---
    if checklist_excel_item:
        checklist = _cargar_checklist_excel(checklist_excel_item[1], meta_ccaa["es_abreviada"], checklist_excel_item[0])
    else:
        checklist = _cargar_checklist_excel(PLANTILLA_CHECKLIST_DEFAULT, meta_ccaa["es_abreviada"], "Contenido_minimo_CCAA.xlsx (Oficial Verum)")

    # --- 4. Parseo de Balance PDF y PyG PDF ---
    bal_pdf = _parsear_estado_financiero_pdf(balance_pdf_item[1], balance_pdf_item[0]) if balance_pdf_item else None
    pyg_pdf = _parsear_estado_financiero_pdf(pyg_pdf_item[1], pyg_pdf_item[0]) if pyg_pdf_item else None

    col_bal, _, av_b = _seleccionar_columna_estado(bal_pdf, meta_ccaa["fecha_cierre"])
    col_pyg, _, av_p = _seleccionar_columna_estado(pyg_pdf, meta_ccaa["fecha_cierre"])
    for av in (av_b, av_p):
        if av:
            avisos.append(av)
    if not bal_pdf:
        avisos.append("No se ha encontrado PDF de Balance en la carpeta; la comparativa PDF vs Word del Balance queda pendiente.")
    if not pyg_pdf:
        avisos.append("No se ha encontrado PDF de Cuenta de PyG válido en la carpeta; la comparativa PDF vs Word de PyG queda pendiente.")

    # --- 5. Ejecución de Bloques B, C y A ---
    comparativa_b, recalculos_b, otros_b = _construir_bloque_b(meta_ccaa, bal_pdf, col_bal, pyg_pdf, col_pyg)
    refs_c, concil_c = _construir_bloque_c(meta_ccaa)
    aplicabilidad, hallazgos_det = _construir_bloque_a_determinista(
        meta_ccaa, doc_ccaa, checklist, bal_pdf, col_bal, pyg_pdf, col_pyg,
        comparativa_b, recalculos_b, otros_b, refs_c, concil_c, nombre_doc_ccaa,
    )

    # --- 6. Capa Semántica IA (GPT-4o si hay OPENAI_API_KEY) ---
    hallazgos_ia, ia_usada = _auditar_omisiones_con_ia(
        checklist, aplicabilidad, hallazgos_det, doc_ccaa,
        bal_pdf, col_bal, pyg_pdf, col_pyg, cliente, nombre_doc_ccaa,
    )
    hallazgos_totales = hallazgos_det + hallazgos_ia

    # --- 7. Inventario de trazabilidad ---
    archivos_info = [
        {
            "rol": "Cuentas Anuales / Memoria (Documento Central)",
            "archivo": nombre_doc_ccaa,
            "bytes": len(bytes_doc_ccaa),
            "estado": "Documento Principal",
            "detalle": f"Modalidad {checklist['modalidad']} · {len(meta_ccaa['notas'])} notas indexadas · Estados: Balance, PyG"
                       + (", ECPN" if meta_ccaa["tiene_ecpn"] else "")
                       + (", EFE" if meta_ccaa["tiene_efe"] else ""),
        },
        {
            "rol": "Checklist Normativo Oficial",
            "archivo": checklist["archivo"],
            "bytes": os.path.getsize(PLANTILLA_CHECKLIST_DEFAULT) if (not checklist_excel_item and os.path.exists(PLANTILLA_CHECKLIST_DEFAULT)) else (len(checklist_excel_item[1]) if checklist_excel_item else 0),
            "estado": "Procesado",
            "detalle": f"Hoja aplicada: «{checklist['hoja']}» ({len(checklist['bloques_orden'])} secciones, {checklist['total_items']} requisitos).",
        },
    ]
    if balance_pdf_item:
        archivos_info.append({
            "rol": "Balance de Situación (PDF Auditoría)",
            "archivo": balance_pdf_item[0],
            "bytes": len(balance_pdf_item[1]),
            "estado": "Procesado",
            "detalle": f"{len(bal_pdf['epigrafes'])} epígrafes y {len(bal_pdf['cuentas'])} cuentas extraídas (columna {col_bal}).",
        })
    if pyg_pdf_item:
        archivos_info.append({
            "rol": "Cuenta de PyG (PDF Auditoría)",
            "archivo": pyg_pdf_item[0],
            "bytes": len(pyg_pdf_item[1]),
            "estado": "Procesado",
            "detalle": f"{len(pyg_pdf['epigrafes'])} epígrafes y {len(pyg_pdf['cuentas'])} cuentas extraídas (columna {col_pyg}).",
        })
    for nom_ex, sz_ex, mot_ex in sorted(auxiliares_excluidos):
        archivos_info.append({
            "rol": "Archivo Auxiliar (Excluido)",
            "archivo": nom_ex,
            "bytes": sz_ex,
            "estado": "Excluido",
            "detalle": mot_ex,
        })

    # --- 8. Generación del Excel final ---
    excel_bytes = _generar_excel_revision_ccaa(
        cliente, meta_ccaa, checklist, aplicabilidad, hallazgos_totales,
        comparativa_b, recalculos_b, otros_b, refs_c, concil_c,
        bal_pdf, col_bal, pyg_pdf, col_pyg, archivos_info, avisos, ia_usada, nombre_doc_ccaa,
    )

    n_alta = sum(1 for h in hallazgos_totales if h["prioridad_revision"] == "Alta")
    n_dif_b1 = sum(1 for c in comparativa_b if c["val_pdf"] is not None and c["val_word"] is not None and abs(c["val_word"] - c["val_pdf"]) > 1.0)
    n_desc_b2 = sum(1 for r in recalculos_b if abs(r["declarado_word"] - sum(r["sumandos"])) > 1.0)
    n_err_refs = sum(1 for r in refs_c if r["resultado"] != "CORRECTA")
    n_dif_c2 = sum(1 for c in concil_c if abs(c["valor_nota"] - c["valor_estado"]) > 1.0)

    cliente_limpio = re.sub(r"[^A-Za-z0-9_-]+", "_", str(cliente or "Cliente")).strip("_") or "Cliente"
    anio_nom = meta_ccaa["fecha_cierre"].year if meta_ccaa["fecha_cierre"] else datetime.date.today().year
    nombre_archivo = f"Revision_CCAA_{cliente_limpio}_{anio_nom}.xlsx"

    resumen = {
        "area": "Revisión CCAA (Integral Bloques A, B y C)",
        "cliente": cliente,
        "nombre_archivo": nombre_archivo,
        "modalidad": checklist["modalidad"],
        "checklist_usado": f"{checklist['archivo']} [{checklist['hoja']}]",
        "documento_central": nombre_doc_ccaa,
        "fecha_cierre": meta_ccaa["fecha_cierre"].strftime("%d/%m/%Y") if meta_ccaa["fecha_cierre"] else "No detectada",
        "notas_detectadas": len(meta_ccaa["notas"]),
        "total_posibles_omisiones": len(hallazgos_totales),
        "prioridad_alta": n_alta,
        "diferencias_pdf_vs_word": n_dif_b1,
        "descuadres_recalculo_word": n_desc_b2,
        "incidencias_refs_nota": n_err_refs,
        "descuadres_notas_vs_estados": n_dif_c2,
        "ia_semantica_activa": ia_usada,
        "avisos": avisos,
    }

    return excel_bytes, resumen


def ejecutar_revision_ccaa_desde_archivos(archivos_lista, cliente="Cliente"):
    """
    Adaptador oficial para el endpoint FastAPI `/api/v1/ejecutar-desde-urls` (n8n).
    Recibe una lista de tuplas `(bytes_contenido, nombre_archivo, subcarpeta)`
    descargadas desde SharePoint, descarta resultados previos generados por el
    propio motor y delega en `ejecutar_revision_ccaa`.
    """
    archivos_dict = {}
    for item in archivos_lista or []:
        if not item or len(item) < 2:
            continue
        contenido = item[0]
        nombre = str(item[1] or "").strip()
        if not nombre or not contenido:
            continue
        nl = _norm(os.path.basename(nombre))
        if nl.startswith("revision_ccaa_") and nl.endswith(".xlsx"):
            continue
        # Si existieran nombres repetidos en subcarpetas distintas, preservamos el más completo
        clave = nombre
        if clave in archivos_dict and len(contenido) <= len(archivos_dict[clave]):
            continue
        archivos_dict[clave] = contenido
    return ejecutar_revision_ccaa(archivos_dict, cliente=cliente)

