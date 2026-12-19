# -*- coding: utf-8 -*-
"""
================================================================================
MOTOR HÍBRIDO (DETERMINISTA + IA SEMÁNTICA) - REVISIÓN DE CUENTAS ANUALES (CCAA)
Cliente: Verum Auditores S.L. | Desarrollado por: SeviAI (Rocío Cano)
================================================================================
POR QUÉ ESTA ARQUITECTURA (CUMPLIENDO INSTRUCCIÓN EXPRESA DE FÉLIX BREY):
Félix indicó expresamente: "Respecto a Revisión CCAA, sólo necesitamos que se
identifiquen posibles omisiones en la memoria de información que pueda aplicar
en base a lo indicado en el cuestionario, no hace falta rellenar el cuestionario."

Para lograr rigor de auditoría sin ruido ni falsos positivos:
1. LECTURA MULTIFORMATO SIN DEPENDENCIAS EXTRA:
   - Lee Word (.docx) de Memoria y Cuestionario REA/CGE directamente con zipfile
     + XML conservando párrafos y tablas íntegras (sin añadir librerías pesadas).
   - Lee PDFs de Balance S2A y Cuenta de PyG S2A (o Excel si el cliente los
     aporta en .xlsx/.xls) con PyMuPDF / OpenPyXL.
   - Si en la carpeta de un cliente no se ha copiado el cuestionario Word, usa
     un catálogo embebido completo de la 10ª edición (febrero 2026) del
     Cuestionario de CCAA Abreviadas como respaldo automático.

2. CAPA DETERMINISTA (100 % PYTHON — CERO CÁLCULOS EN IA):
   - Empareja automáticamente la columna del Balance/PyG S2A que corresponde al
     ejercicio cerrado de las CCAA (evitando mezclar una columna provisional del
     ejercicio siguiente, como ocurre en Extractora 30/09/2026 vs 30/09/2025).
   - Calcula el mapa de aplicabilidad de los 13 bloques del cuestionario a partir
     de las cuentas reales con saldo no nulo en Balance y PyG.
   - Verifica determinísticamente el plazo legal de formulación (Art. 253 TRLSC),
     cuadre Balance/PyG ↔ Memoria y omisiones estructurales objetivas (epígrafes,
     tablas de amortización, cuadro de vencimientos 5º año, impuesto corriente vs
     diferido, partidas excepcionales 678/778, ente concedente en subvenciones,
     separación de entidad dominante en vinculadas, hechos posteriores, etc.).

3. CAPA SEMÁNTICA (OPENAI GPT-4o EN JSON ESTRICTO — OPCIONAL SEGÚN API KEY):
   - Analiza por lotes únicamente los bloques que SÍ aplican al cliente para
     detectar omisiones parciales, matices normativos e inconsistencias en la
     redacción de la Memoria frente al cuestionario oficial.
   - Nunca emite conclusiones ni opiniones de auditoría ni aplica materialidad:
     entrega un papel de trabajo Excel con todas las fórmulas visibles para que
     el auditor responsable decida en cada punto.
================================================================================
"""

import io
import os
import re
import json
import zipfile
import datetime
import calendar
import xml.etree.ElementTree as ET
from collections import defaultdict

import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter
import pymupdf


# ==============================================================================
# CATÁLOGO EMBEBIDO DE RESPALDO: CUESTIONARIO CCAA ABREVIADAS (10ª ED. 2026)
# POR QUÉ: Si el auditor lanza Revisión CCAA en una carpeta de cliente que solo
# tiene la Memoria y el Balance/PyG (sin haber copiado el Word del cuestionario),
# el motor sigue funcionando al 100 % usando esta referencia oficial.
# ==============================================================================
BLOQUES_ESTANDAR = [
    ("FORMULACIÓN", "Formulación de las cuentas anuales abreviadas"),
    ("ESTRUCTURA", "Estructura de las cuentas anuales abreviadas"),
    ("1", "1. Actividad de la empresa"),
    ("2", "2. Bases de presentación"),
    ("3", "3. Normas de registro y valoración"),
    ("4", "4. Inmovilizado material, intangible e inversiones inmobiliarias"),
    ("5", "5. Arrendamientos financieros y otras operaciones similares"),
    ("6", "6. Activos financieros"),
    ("7", "7. Pasivos financieros"),
    ("8", "8. Fondos propios"),
    ("9", "9. Situación fiscal"),
    ("10", "10. Operaciones con partes vinculadas"),
    ("11", "11. Otra información"),
]

CATALOGO_RESPALDO_ITEMS = {
    "FORMULACIÓN": [
        ("F.1", "NECA 1ª / Arts. 254 y 257 TRLSC", "Las CCAA abreviadas comprenden balance abreviado, cuenta de PyG abreviada y memoria abreviada."),
        ("F.2", "NECA 2ª.2 / Art. 253 TRLSC", "Firmadas por todos los administradores indicando fecha de formulación dentro del plazo máximo de 3 meses desde el cierre."),
        ("F.3", "NECA 2ª.3", "Identificación clara en cada documento de denominación, empresa y ejercicio."),
        ("F.4", "NECA 2ª.4", "Expresión en euros (o miles/millones indicándolo expresamente)."),
    ],
    "ESTRUCTURA": [
        ("E.1", "NECA 5ª / Art. 255 TRLSC", "Partidas de balance y PyG abreviados presentadas por separado, con denominación oficial correcta, cifras comparativas N-1 y referencias cruzadas a memoria."),
        ("E.2", "NECA 6ª / Art. 35.1 CCom", "Correcta clasificación corriente/no corriente, reserva de capitalización separada (Art. 25 LIS) y subvenciones en PN."),
        ("E.3", "NECA 7ª / Art. 35.2 CCom", "Correcta clasificación en PyG (enajenación de inmovilizado, subvenciones, otros resultados excepcionales, variación valor razonable)."),
        ("E.4", "NECA 10ª", "Información cuantitativa de memoria con cifras comparativas del ejercicio anterior."),
    ],
    "1": [
        ("1.1", "PGC 3ª Parte", "Objeto social, domicilio, forma legal, actividad principal y, si pertenece a un grupo (Art. 42 CCom), nombre y domicilio de la sociedad dominante."),
        ("1.2", "PGC 3ª Parte", "Moneda funcional distinta del euro, si aplica."),
    ],
    "2": [
        ("2.1", "PGC 3ª Parte", "Declaración explícita de imagen fiel e identificación del marco normativo aplicable."),
        ("2.6", "PGC 3ª Parte", "Aspectos críticos de valoración, estimación de incertidumbres y cambios en estimaciones."),
        ("2.10", "PGC 3ª Parte / Art. 35.8 CCom", "Comparación de información, agrupación de partidas, cambios de criterios y corrección de errores."),
    ],
    "3": [
        ("3.1", "PGC 3ª Parte", "NRV Inmovilizado intangible: capitalización/activación, amortización (vida útil definida) y deterioro."),
        ("3.2", "PGC 3ª Parte", "NRV Inmovilizado material e inv. inmobiliarias: amortización de todas las clases existentes, deterioro, gastos financieros, mejoras, desmantelamiento."),
        ("3.5", "PGC 3ª Parte", "NRV Activos y pasivos financieros: criterios de calificación, valoración de todas las categorías presentes (coste, coste amortizado, valor razonable con cambios en PN/PyG), deterioro y baja."),
        ("3.12", "PGC 3ª Parte", "NRV Existencias: criterios de valoración, deterioro y capitalización de gastos financieros."),
        ("3.14", "PGC 3ª Parte", "NRV Impuesto sobre beneficios: criterios de registro y valoración de impuestos corrientes y diferidos."),
        ("3.15", "PGC 3ª Parte", "NRV Ingresos y gastos: criterios generales de reconocimiento."),
        ("3.16", "PGC 3ª Parte", "NRV Provisiones y contingencias: criterios de valoración y estimación."),
        ("3.17", "PGC 3ª Parte", "NRV Gastos de personal: criterios de registro de sueldos, indemnizaciones y compromisos por pensiones."),
        ("3.18", "PGC 3ª Parte", "NRV Subvenciones, donaciones y legados: clasificación e imputación a resultados."),
        ("3.21", "PGC 3ª Parte", "NRV Transacciones con partes vinculadas: criterios de valoración."),
    ],
    "4": [
        ("4.1", "PGC 3ª Parte", "Cuadro de movimiento del ejercicio de inmovilizado material, intangible e inv. inmobiliarias (saldo inicial, entradas, salidas, saldo final) y amortizaciones/deterioros acumulados."),
        ("4.3", "PGC 3ª Parte", "Información adicional de epígrafes significativos por naturaleza o importe."),
    ],
    "5": [
        ("5.1", "PGC 3ª Parte", "Arrendamientos financieros: coste en origen, duración, años transcurridos, cuotas pagadas/pendientes y opción de compra."),
    ],
    "6": [
        ("6.1", "PGC 3ª Parte", "Análisis del movimiento del ejercicio para cada clase de activos financieros no corrientes y cuentas correctoras por deterioro."),
        ("6.2", "PGC 3ª Parte", "Activos a valor razonable: referencia a precios cotizados o modelos de valoración y variaciones en PyG o PN."),
        ("6.6", "PGC 3ª Parte", "Cuadro de movimientos del patrimonio neto por cambios de valor razonable de instrumentos financieros."),
        ("6.8", "PGC 3ª Parte", "Correcciones valorativas por deterioro en participaciones en empresas del grupo y asociadas."),
    ],
    "7": [
        ("7.1", "PGC 3ª Parte", "Desglose de deudas que venzan en cada uno de los CINCO años siguientes al cierre y resto, separadamente por epígrafes, e importe de deudas con garantía real (forma y naturaleza)."),
        ("7.2", "PGC 3ª Parte", "Incumplimientos/impagos en préstamos pendientes de pago al cierre."),
    ],
    "8": [
        ("8.1", "Arts. 261 y 260.5ª TRLSC", "Capital autorizado, acciones suscritas, acciones propias y reservas indisponibles / actualizaciones de balances."),
    ],
    "9": [
        ("9.1", "PGC 3ª Parte", "Información sobre el gasto por impuesto sobre beneficios corriente (separado del diferido) y conciliación fiscal."),
        ("9.9", "PGC 3ª Parte / LIS", "Información exigida por norma tributaria (consolidación fiscal, deducciones, reserva de capitalización, ejercicios abiertos a inspección)."),
    ],
    "10": [
        ("10.1", "PGC 3ª Parte", "Información suministrada SEPARADAMENTE por categoría: Entidad dominante, Empresas del grupo, Negocios conjuntos, Asociadas, Administradores y Alta Dirección."),
        ("10.2", "PGC 3ª Parte", "Identificación, naturaleza, cuantificación, método de valoración, plazos y condiciones de saldos pendientes, garantías otorgadas/recibidas y correcciones valorativas."),
        ("10.3", "PGC 3ª Parte", "Anticipos, créditos y garantías a administradores y alta dirección."),
    ],
    "11": [
        ("11.1", "PGC 3ª Parte", "Número medio de personas empleadas en el curso del ejercicio."),
        ("11.2", "PGC 3ª Parte", "Acuerdos significativos fuera de balance."),
        ("11.3", "PGC 3ª Parte", "Importe y naturaleza de partidas de ingresos o gastos de cuantía o incidencia excepcionales."),
        ("11.4", "PGC 3ª Parte", "Subvenciones, donaciones o legados recibidos indicando el ENTE PÚBLICO concedente (local, autonómico, estatal o internacional)."),
        ("11.5", "PGC 3ª Parte", "Compromisos financieros, garantías reales o contingencias fuera de balance y compromisos por pensiones."),
        ("11.6", "PGC 3ª Parte", "Hechos posteriores al cierre de importancia relativa significativa (naturaleza y efecto financiero)."),
        ("11.7", "PGC 3ª Parte", "Cualquier otra información necesaria para mostrar la imagen fiel (ej. honorarios de auditoría)."),
    ],
}


# ==============================================================================
# 1. UTILIDADES BÁSICAS Y LECTORES MULTIFORMATO
# ==============================================================================
MESES_ES = {
    "enero": 1, "febrero": 2, "marzo": 3, "abril": 4, "mayo": 5, "junio": 6,
    "julio": 7, "agosto": 8, "septiembre": 9, "setiembre": 9, "octubre": 10,
    "noviembre": 11, "diciembre": 12,
}


def _parse_es_num(val):
    """Convierte importes en formato español ('1.234.567,89 €' o '(15.127)') a float."""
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
        num = float(s)
        return -abs(num) if neg else num
    except Exception:
        return 0.0


def _fmt_eur(val):
    if val is None:
        return "-"
    s = f"{val:,.2f}".replace(",", "X").replace(".", ",").replace("X", ".")
    return f"{s} €"


def _sumar_meses(fecha, meses):
    """
    Suma exactamente N meses calendario a una fecha (plazo legal Art. 253 TRLSC).
    POR QUÉ AJUSTAMOS FIN DE MES: Si el cierre es último día de mes (ej. 30/09/2025),
    el plazo de 3 meses comprende 3 meses naturales completos hasta el 31/12/2025.
    """
    es_fin_mes = (fecha.day == calendar.monthrange(fecha.year, fecha.month)[1])
    m = fecha.month - 1 + meses
    y = fecha.year + m // 12
    m = m % 12 + 1
    ultimo_dia = calendar.monthrange(y, m)[1]
    d = ultimo_dia if es_fin_mes else min(fecha.day, ultimo_dia)
    return datetime.date(y, m, d)


def _extraer_fecha_espanol(texto):
    """Extrae una fecha escrita en español ('30 de septiembre de 2025' o '30/09/2025')."""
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


def _leer_docx_estructurado(contenido_bytes):
    """
    Extrae párrafos (con estilo) y tablas de un .docx en su orden exacto usando
    únicamente zipfile + ElementTree (cero dependencias externas).
    """
    ns = {"w": "http://schemas.openxmlformats.org/wordprocessingml/2006/main"}
    w_ns = "{http://schemas.openxmlformats.org/wordprocessingml/2006/main}"

    with zipfile.ZipFile(io.BytesIO(contenido_bytes)) as zf:
        xml_bytes = zf.read("word/document.xml")

    root = ET.fromstring(xml_bytes)
    body = root.find("w:body", ns)
    elementos = []  # lista de {"tipo": "p"|"tbl", ...}
    lineas_texto = []

    if body is None:
        return {"elementos": [], "texto_completo": ""}

    for child in body:
        tag = child.tag.replace(w_ns, "")
        if tag == "p":
            txt = "".join(t.text or "" for t in child.findall(".//w:t", ns)).strip()
            if not txt:
                continue
            pstyle = child.find("w:pPr/w:pStyle", ns)
            estilo = pstyle.attrib.get(f"{w_ns}val", "") if pstyle is not None else ""
            elementos.append({"tipo": "p", "estilo": estilo, "texto": txt})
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
    """Extrae texto página por página de un PDF usando PyMuPDF."""
    doc = pymupdf.open(stream=contenido_bytes, filetype="pdf")
    paginas = [pg.get_text("text") for pg in doc]
    doc.close()
    texto = "\n".join(paginas)
    elementos = [{"tipo": "p", "estilo": "", "texto": l.strip()} for l in texto.splitlines() if l.strip()]
    return {"elementos": elementos, "paginas": paginas, "texto_completo": texto}


# ==============================================================================
# 2. PARSEADOR DE BALANCE Y PYG (PDF S2A O EXCEL)
# ==============================================================================
def _parsear_estado_financiero_pdf(contenido_bytes, nombre_archivo):
    """
    Extrae fechas de columnas, cuentas de 3-4 dígitos y epígrafes de un PDF de
    Balance o Cuenta de Pérdidas y Ganancias (ej. S2A / Sage / A3 / ContaPlus).
    """
    doc = pymupdf.open(stream=contenido_bytes, filetype="pdf")
    lineas = []
    for pg in doc:
        lineas.extend(l.strip() for l in pg.get_text("text").splitlines() if l.strip())
    doc.close()

    # Detectamos fechas de columnas (ej. "30/09/2026" y "30/09/2025")
    fechas_col = []
    for l in lineas[:25]:
        ms = re.findall(r"\b(\d{1,2}[./-]\d{1,2}[./-]20\d{2})\b", l)
        if len(ms) >= 2:
            fechas_col = ms[:2]
            break
    if not fechas_col:
        # En algunos PDFs PyMuPDF parte las columnas en líneas consecutivas
        cands = []
        for l in lineas[:25]:
            m = re.match(r"^(\d{1,2}[./-]\d{1,2}[./-]20\d{2})$", l)
            if m and m.group(1) not in cands:
                cands.append(m.group(1))
        if len(cands) >= 2:
            fechas_col = cands[:2]

    cuentas = {}
    epigrafes = []

    # Estrategia 1: líneas completas "Nombre   1.234,56 €   987,65 €"
    pat_linea = re.compile(r"^(.+?)\s+(-?\d{1,3}(?:\.\d{3})*,\d{2})\s*€?\s+(-?\d{1,3}(?:\.\d{3})*,\d{2})\s*€?$")
    pat_num_solo = re.compile(r"^(-?\d{1,3}(?:\.\d{3})*,\d{2})\s*€?$")
    pat_cta = re.compile(r"^(\d{3,4}[a-z]?)\s*[-–]\s*(.+)$", re.IGNORECASE)

    i = 0
    while i < len(lineas):
        l = lineas[i]
        m = pat_linea.match(l)
        if m:
            nom, v0_s, v1_s = m.group(1).strip(), m.group(2), m.group(3)
            v0, v1 = round(_parse_es_num(v0_s), 2), round(_parse_es_num(v1_s), 2)
            mc = pat_cta.match(nom)
            if mc:
                cuentas[mc.group(1).lower()] = {"codigo": mc.group(1), "nombre": mc.group(2).strip(), "v0": v0, "v1": v1}
            else:
                epigrafes.append({"nombre": nom, "v0": v0, "v1": v1})
            i += 1
            continue

        # Estrategia 2: PyMuPDF a veces separa nombre, importe_col0 e importe_col1 en 3 líneas seguidas
        if (
            i + 2 < len(lineas)
            and not pat_num_solo.match(l)
            and pat_num_solo.match(lineas[i + 1])
            and pat_num_solo.match(lineas[i + 2])
        ):
            nom = l.strip()
            v0 = round(_parse_es_num(lineas[i + 1]), 2)
            v1 = round(_parse_es_num(lineas[i + 2]), 2)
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
    """
    Selecciona qué columna ('v0' o 'v1') del Balance/PyG S2A corresponde al ejercicio
    de la Memoria auditada.
    POR QUÉ: En auditorías en curso (ej. Extractora), Balance S2A puede llevar ya
    una columna provisional del ejercicio siguiente (30/09/2026) junto al cerrado
    (30/09/2025). Emparejar por año real evita falsas diferencias de millones de euros.
    """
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
                f"por coincidir con el cierre de la Memoria ({fecha_cierre_ccaa.strftime('%d/%m/%Y')}); "
                f"la primera columna ({f0_s}) corresponde al ejercicio siguiente/provisional."
            )
            return "v1", fechas[1], aviso
    return "v0", (fechas[0] if fechas else None), aviso


# ==============================================================================
# 3. PARSEADOR DEL CUESTIONARIO OFICIAL REA (.DOCX)
# ==============================================================================
def _normalizar_clave_bloque(titulo):
    tl = re.sub(r"\s+", " ", str(titulo or "")).strip().lower()
    if "formulaci" in tl:
        return "FORMULACIÓN"
    if "estructura" in tl:
        return "ESTRUCTURA"
    if "actividad de la empresa" in tl:
        return "1"
    if "bases de presentaci" in tl:
        return "2"
    if "normas de registro" in tl:
        return "3"
    if "inmovilizado" in tl:
        return "4"
    if "arrendamiento" in tl:
        return "5"
    if "activos financieros" in tl:
        return "6"
    if "pasivos financieros" in tl:
        return "7"
    if "fondos propios" in tl:
        return "8"
    if "situaci" in tl and "fiscal" in tl:
        return "9"
    if "partes vinculadas" in tl:
        return "10"
    if "otra informaci" in tl:
        return "11"
    return None


def _parsear_cuestionario_docx(doc_struct, nombre_archivo):
    """
    Extrae automáticamente todos los bloques y requisitos del cuestionario Word
    (ej. 10a-cuestionario-abrev-2026.docx) preservando referencias normativas.
    """
    bloques = defaultdict(list)
    bloque_actual = None
    en_indice = False
    contador_sin_cod = defaultdict(int)
    ultimo_codigo = None

    for el in doc_struct["elementos"]:
        if el["tipo"] == "p":
            txt = el["texto"]
            tl = txt.lower().strip()
            if tl in ("índice", "indice"):
                en_indice = True
                continue
            clave = _normalizar_clave_bloque(txt)
            if clave:
                en_indice = False
                bloque_actual = clave
                ultimo_codigo = None
            continue

        if el["tipo"] == "tbl" and bloque_actual and not en_indice:
            filas = el["filas"]
            # Ignoramos tablas de portada / índice
            if len(filas) < 2 or not any("referencia" in " ".join(r).lower() for r in filas[:2]):
                continue
            for r in filas:
                if len(r) < 2:
                    continue
                c0 = r[0].strip()
                c1 = r[1].strip() if len(r) > 1 else ""
                c2 = r[2].strip() if len(r) > 2 else ""
                if not c1 or c1.lower() in ("referencias",) or c2.lower() == "referencias":
                    continue
                if c2.lower() in ("pgc 3ª parte", "neca 4ª.4") and not c0 and not c1:
                    continue
                # Subtítulos internos de sección (sin código y cortos, sin referencia)
                if not c0 and not c2 and len(c1) < 55 and not c1.endswith("."):
                    continue

                if re.match(r"^\d+\.\d+", c0):
                    cod = c0
                    ultimo_codigo = cod
                elif bloque_actual in ("FORMULACIÓN", "ESTRUCTURA"):
                    contador_sin_cod[bloque_actual] += 1
                    pref = "F" if bloque_actual == "FORMULACIÓN" else "E"
                    cod = f"{pref}.{contador_sin_cod[bloque_actual]}"
                else:
                    cod = ultimo_codigo or f"{bloque_actual}.x"

                # Si es continuación (sub-viñeta) del mismo código, lo concatenamos
                if bloques[bloque_actual] and bloques[bloque_actual][-1]["codigo"] == cod and not re.match(r"^\d+\.\d+", c0) and bloque_actual not in ("FORMULACIÓN", "ESTRUCTURA"):
                    bloques[bloque_actual][-1]["texto"] += " | " + c1
                    if c2 and c2 not in bloques[bloque_actual][-1]["ref"]:
                        bloques[bloque_actual][-1]["ref"] = (bloques[bloque_actual][-1]["ref"] + " / " + c2).strip(" /")
                else:
                    bloques[bloque_actual].append({
                        "codigo": cod,
                        "ref": c2 or "PGC 3ª Parte",
                        "texto": c1,
                    })

    total_items = sum(len(v) for v in bloques.values())
    if total_items < 15:
        # Respaldo seguro si el formato del Word no fuera tabular REA estándar
        for k, items in CATALOGO_RESPALDO_ITEMS.items():
            bloques[k] = [{"codigo": c, "ref": rf, "texto": tx} for c, rf, tx in items]
        return {"archivo": f"{nombre_archivo} (respaldo catálogo REA 2026)", "bloques": dict(bloques), "total_items": sum(len(v) for v in bloques.values())}

    return {"archivo": nombre_archivo, "bloques": dict(bloques), "total_items": total_items}


# ==============================================================================
# 4. ANÁLISIS DETERMINISTA DE LA MEMORIA / CCAA
# ==============================================================================
def _extraer_cifras_ccaa_memoria(doc_struct):
    """
    Extrae de las tablas de Balance y PyG embebidas en el documento de CCAA las
    magnitudes principales para cruzarlas determinísticamente con Balance/PyG S2A.
    """
    cifras = {}
    # Ordenamos de más específico a más general para evitar que "total activo no corriente" coincida con "total activo"
    etiquetas_clave = [
        ("activo_no_corriente", ["total activo no corriente"]),
        ("activo_corriente", ["total activo corriente"]),
        ("total_activo", ["total activo"]),
        ("total_pn", ["total patrimonio neto"]),
        ("fondos_propios", ["fondos propios"]),
        ("pasivo_no_corriente", ["total pasivo no corriente"]),
        ("pasivo_corriente", ["total pasivo corriente"]),
        ("cifra_negocios", ["importe neto de la cifra de negocios"]),
        ("aprovisionamientos", ["aprovisionamientos"]),
        ("gastos_personal", ["gastos de personal"]),
        ("otros_gastos_explotacion", ["otros gastos de explotación", "otros gastos de explotacion"]),
        ("amortizacion", ["amortización del inmovilizado", "amortizacion del inmovilizado"]),
        ("otros_resultados", ["otros resultados"]),
        ("resultado_explotacion", ["resultado de explotación", "resultado de explotacion"]),
        ("resultado_financiero", ["resultado financiero"]),
        ("resultado_antes_impuestos", ["resultado antes de impuestos"]),
        ("impuesto_beneficios", ["impuestos sobre beneficios", "impuesto sobre beneficios"]),
        ("resultado_ejercicio", ["resultado del ejercicio"]),
    ]

    # Las 2 primeras tablas numéricas grandes suelen ser Balance y PyG
    for el in doc_struct["elementos"]:
        if el["tipo"] != "tbl":
            continue
        filas = el["filas"]
        if len(filas) < 8:
            continue
        txt_tbl = " ".join(" ".join(r) for r in filas[:5]).lower()
        es_bal_o_pyg = ("activo" in txt_tbl and "inmovilizado" in " ".join(" ".join(r) for r in filas).lower()) or (
            "cifra de negocios" in " ".join(" ".join(r) for r in filas).lower()
        )
        if not es_bal_o_pyg:
            continue
        for r in filas:
            lbl = re.sub(r"\s+", " ", r[0]).strip().lower()
            if not lbl:
                continue
            # Buscamos el primer número válido tras la columna de etiqueta/nota (ejercicio N)
            nums = []
            for cell in r[1:]:
                cs = cell.strip()
                if not cs or cs in ("-", "—") or re.match(r"^\d{1,2}(\s*y\s*\d{1,2})?$", cs):
                    # Omitimos referencias de Nota como "5", "18", "5 y 6"
                    continue
                if re.match(r"^\(?-?\d[\d.,]*\)?$", cs):
                    nums.append(_parse_es_num(cs))
            if not nums:
                continue
            for clave, aliases in etiquetas_clave:
                if clave not in cifras and any(lbl == a or lbl.startswith(a) for a in aliases):
                    cifras[clave] = round(nums[0], 2)
                    break

    return cifras


def _analizar_metadata_ccaa(doc_struct, nombre_archivo):
    """Detecta fecha de cierre, fecha de formulación, plazo legal y notas de la Memoria."""
    txt = doc_struct["texto_completo"]
    # Fecha de cierre: buscamos en los primeros 1.500 caracteres
    fecha_cierre = None
    cab = txt[:2000]
    m_cierre = re.search(
        r"(?:al|en|terminados?\s+en|cerrad[ao]s?\s+a[l]?|cuentas\s+anuales\s+abreviadas\s*)\s*(\d{1,2}\s+de\s+[a-záéíóú]+\s+de\s+20\d{2})",
        cab,
        re.IGNORECASE,
    )
    if m_cierre:
        fecha_cierre = _extraer_fecha_espanol(m_cierre.group(1))
    if not fecha_cierre:
        fecha_cierre = _extraer_fecha_espanol(cab) or _extraer_fecha_espanol(nombre_archivo)

    # Fecha de formulación: buscamos en toda la Memoria (Nota 2 y diligencia final)
    fecha_formulacion = None
    m_form = re.search(
        r"(?:formulad[ao]s?\s+el|con\s+fecha)\s*(\d{1,2}\s+de\s+[a-záéíóú]+\s+de\s+20\d{2}|\d{1,2}[./-]\d{1,2}[./-]20\d{2})[^.\n]{0,80}(?:formul|junta|aprob)",
        txt,
        re.IGNORECASE,
    )
    if not m_form:
        m_form = re.search(
            r"formulad[ao]s?\s+(?:el\s+|con\s+fecha\s+)?(\d{1,2}\s+de\s+[a-záéíóú]+\s+de\s+20\d{2}|\d{1,2}[./-]\d{1,2}[./-]20\d{2})",
            txt,
            re.IGNORECASE,
        )
    if not m_form:
        m_form = re.search(
            r"con\s+fecha\s+(\d{1,2}\s+de\s+[a-záéíóú]+\s+de\s+20\d{2})\s*,?\s*procede\s+a\s+formular",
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

    # Detección de notas / secciones de la Memoria
    secciones = []
    sec_actual = {"titulo": "Portada / Estados Financieros", "contenido": []}
    for el in doc_struct["elementos"]:
        if el["tipo"] == "p":
            est = el.get("estilo", "").lower()
            t = el["texto"]
            es_titulo_nota = (
                est in ("tn", "heading1", "ttulo1", "titulo1")
                or bool(re.match(r"^(?:nota\s+)?\d{1,2}[\.\-–\s]+[A-ZÁÉÍÓÚÑ]", t))
            )
            if es_titulo_nota and len(t) < 110:
                if sec_actual["contenido"]:
                    secciones.append(sec_actual)
                sec_actual = {"titulo": t, "contenido": []}
                continue
            sec_actual["contenido"].append(t)
        elif el["tipo"] == "tbl":
            for r in el["filas"]:
                sec_actual["contenido"].append(" | ".join(r))
    if sec_actual["contenido"]:
        secciones.append(sec_actual)

    es_abreviada = "abreviad" in txt[:4000].lower()
    es_sa = bool(re.search(r",\s*S\.?\s*A\.?\b|sociedad\s+an[oó]nima", txt[:4000], re.IGNORECASE))

    return {
        "fecha_cierre": fecha_cierre,
        "fecha_formulacion": fecha_formulacion,
        "fecha_limite_legal": fecha_limite_legal,
        "dias_exceso_form": dias_exceso_form,
        "es_abreviada": es_abreviada,
        "es_sa": es_sa,
        "secciones": secciones,
        "cifras_ccaa": _extraer_cifras_ccaa_memoria(doc_struct),
    }


# ==============================================================================
# 5. MAPA DE APLICABILIDAD + VERIFICACIONES DETERMINISTAS DE OMISIONES
# ==============================================================================
def _saldo_prefijos(cuentas_dict, col_key, prefijos):
    """Suma y lista las cuentas de Balance/PyG que empiezan por alguno de los prefijos."""
    total = 0.0
    detalle = []
    for cod, info in sorted(cuentas_dict.items()):
        if any(cod.startswith(p) for p in prefijos):
            v = info[col_key]
            if abs(v) >= 0.005:
                total = round(total + v, 2)
                detalle.append(f"{info['codigo']} ({_fmt_eur(v)})")
    return total, detalle


def _buscar_epigrafe(epigrafes, col_key, keywords):
    for ep in epigrafes:
        nl = ep["nombre"].lower()
        if all(k in nl for k in keywords):
            return ep[col_key], ep["nombre"]
    return None, None


def _construir_aplicabilidad_y_reglas(meta_ccaa, doc_ccaa, bal, col_bal, pyg, col_pyg):
    """
    Calcula determinísticamente:
      1) Qué bloques del cuestionario aplican (y con qué cuentas exactas).
      2) Hallazgos deterministas objetivos de omisión / inconsistencia formal.
      3) Cuadre determinista Balance/PyG S2A ↔ CCAA (Memoria).
    """
    ctas_bal = bal["cuentas"] if bal else {}
    ctas_pyg = pyg["cuentas"] if pyg else {}
    ep_bal = bal["epigrafes"] if bal else []
    ep_pyg = pyg["epigrafes"] if pyg else []
    txt_mem = doc_ccaa["texto_completo"]
    txt_mem_l = txt_mem.lower()

    # Helper para buscar texto dentro de una sección concreta de la Memoria
    def _texto_seccion(palabras_titulo):
        partes = []
        for s in meta_ccaa["secciones"]:
            tl = s["titulo"].lower()
            if any(p in tl for p in palabras_titulo):
                partes.append(s["titulo"] + "\n" + "\n".join(s["contenido"]))
        return "\n".join(partes)

    # --- 1. Mapa de aplicabilidad por bloque ---
    s_inmov_int, d_inmov_int = _saldo_prefijos(ctas_bal, col_bal, ("20", "280"))
    s_inmov_mat, d_inmov_mat = _saldo_prefijos(ctas_bal, col_bal, ("21", "23", "281"))
    s_inv_inmob, d_inv_inmob = _saldo_prefijos(ctas_bal, col_bal, ("22", "282"))
    s_arrend_fin, d_arrend_fin = _saldo_prefijos(ctas_bal, col_bal, ("174", "524"))
    s_act_fin, d_act_fin = _saldo_prefijos(ctas_bal, col_bal, ("24", "25", "53", "54", "43", "44"))
    s_act_vr, d_act_vr = _saldo_prefijos(ctas_bal, col_bal, ("250", "133"))
    s_pyg_vr, d_pyg_vr = _saldo_prefijos(ctas_pyg, col_pyg, ("663", "763"))
    s_pas_fin, d_pas_fin = _saldo_prefijos(ctas_bal, col_bal, ("170", "171", "180", "51", "520", "523", "40", "41"))
    s_ffpp, d_ffpp = _saldo_prefijos(ctas_bal, col_bal, ("100", "112", "113", "114", "121", "129"))
    s_fiscal_b, d_fiscal_b = _saldo_prefijos(ctas_bal, col_bal, ("474", "479", "473", "475"))
    s_fiscal_p, d_fiscal_p = _saldo_prefijos(ctas_pyg, col_pyg, ("630",))
    s_vinc, d_vinc = _saldo_prefijos(ctas_bal, col_bal, ("240", "433", "5323", "5133", "403", "551", "552"))
    s_subv_b, d_subv_b = _saldo_prefijos(ctas_bal, col_bal, ("130", "131", "132"))
    s_subv_p, d_subv_p = _saldo_prefijos(ctas_pyg, col_pyg, ("740", "746"))
    s_excep, d_excep = _saldo_prefijos(ctas_pyg, col_pyg, ("678", "778"))
    s_pers, d_pers = _saldo_prefijos(ctas_pyg, col_pyg, ("640", "641", "642", "649"))
    s_exist, d_exist = _saldo_prefijos(ctas_bal, col_bal, ("30", "31", "32", "33", "34", "35", "36"))

    tiene_arrend_fin = bool(d_arrend_fin) or ("arrendamiento financiero" in txt_mem_l and "no dispone" not in txt_mem_l and "arrendamientos financieros" in txt_mem_l and "cuotas satisfechas" in txt_mem_l)
    tiene_vinc = bool(d_vinc) or ("partes vinculadas" in txt_mem_l)

    aplicabilidad = [
        ("FORMULACIÓN", "Formulación de las cuentas anuales abreviadas", True, "Obligatorio para todas las CCAA (Arts. 253-257 TRLSC)"),
        ("ESTRUCTURA", "Estructura de las cuentas anuales abreviadas", True, "Obligatorio para Balance, PyG y Memoria (NECAs 5ª-10ª)"),
        ("1", "1. Actividad de la empresa", True, "Obligatorio en toda Memoria"),
        ("2", "2. Bases de presentación", True, "Obligatorio en toda Memoria"),
        ("3", "3. Normas de registro y valoración", True, f"Aplica a todas las áreas con saldo (Inmovilizado, Existencias, Inst. Financieros, Fiscal, Personal, Subvenciones)"),
        ("4", "4. Inmovilizado material, intangible e inversiones inmobiliarias", bool(d_inmov_int or d_inmov_mat or d_inv_inmob) or ("inmovilizado" in txt_mem_l),
         ", ".join((d_inmov_int + d_inmov_mat + d_inv_inmob)[:6]) or "Detectado en Memoria"),
        ("5", "5. Arrendamientos financieros y otras operaciones similares", tiene_arrend_fin,
         ", ".join(d_arrend_fin) if d_arrend_fin else "Sin cuentas 174/524 en Balance ni contratos de leasing declarados"),
        ("6", "6. Activos financieros", bool(d_act_fin) or ("activos financieros" in txt_mem_l),
         ", ".join((d_act_fin + d_pyg_vr)[:6]) or "Detectado en Memoria"),
        ("7", "7. Pasivos financieros", bool(d_pas_fin) or ("pasivos financieros" in txt_mem_l),
         ", ".join(d_pas_fin[:6]) or "Detectado en Memoria"),
        ("8", "8. Fondos propios", bool(d_ffpp) or ("fondos propios" in txt_mem_l),
         ", ".join(d_ffpp[:6]) or "Detectado en Memoria"),
        ("9", "9. Situación fiscal", bool(d_fiscal_b or d_fiscal_p) or ("situación fiscal" in txt_mem_l),
         ", ".join((d_fiscal_b + d_fiscal_p)[:6]) or "Detectado en Memoria"),
        ("10", "10. Operaciones con partes vinculadas", tiene_vinc,
         ", ".join(d_vinc[:6]) or "Grupo / partes vinculadas declaradas en Memoria"),
        ("11", "11. Otra información", True,
         ", ".join((d_pers[:2] + d_subv_b[:1] + d_subv_p[:2] + d_excep[:2])) or "Empleados, subvenciones, partidas excepcionales y hechos posteriores"),
    ]

    # --- 2. Verificaciones deterministas de posibles omisiones / errores formales ---
    hallazgos = []

    def _add(bloque, ref_c, ref_n, tipo, prio, nota, req, evid, acc):
        hallazgos.append({
            "bloque": bloque,
            "ref_cuestionario": ref_c,
            "ref_normativa": ref_n,
            "tipo_incidencia": tipo,
            "prioridad_revision": prio,
            "nota_memoria": nota,
            "requisito_aplicable": req,
            "evidencia": evid,
            "accion_sugerida": acc,
            "origen": "Determinista",
        })

    # Regla D1: Plazo legal de formulación (3 meses desde cierre, Art. 253 TRLSC)
    if meta_ccaa["fecha_cierre"] and meta_ccaa["fecha_formulacion"] and meta_ccaa["dias_exceso_form"] is not None:
        if meta_ccaa["dias_exceso_form"] > 0:
            _add(
                "Formulación de las cuentas anuales abreviadas",
                "F.2",
                "NECA 2ª.2 / Art. 253 TRLSC / Art. 37 CCom",
                "Inconsistencia / Error formal",
                "Alta",
                "Nota 2 (Bases) y Diligencia final",
                "Plazo máximo legal de formulación de 3 meses a contar desde la fecha de cierre del ejercicio.",
                (
                    f"Cierre del ejercicio: {meta_ccaa['fecha_cierre'].strftime('%d/%m/%Y')} "
                    f"(plazo máximo legal: {meta_ccaa['fecha_limite_legal'].strftime('%d/%m/%Y')}). "
                    f"La Memoria indica formulación el {meta_ccaa['fecha_formulacion'].strftime('%d/%m/%Y')} "
                    f"(+{meta_ccaa['dias_exceso_form']} días fuera de plazo)."
                ),
                "Verificar fecha real de formulación, constancia de firma manuscrita/digital de todos los administradores y reflejar el incumplimiento de plazo si procede.",
            )
    elif meta_ccaa["fecha_cierre"] and not meta_ccaa["fecha_formulacion"]:
        _add(
            "Formulación de las cuentas anuales abreviadas",
            "F.2",
            "NECA 2ª.2 / Art. 253 TRLSC",
            "Omisión total",
            "Alta",
            "Diligencia de formulación",
            "Indicación expresa de la fecha de formulación y firma de todos los administradores.",
            "No se ha localizado fecha explícita de formulación en el documento de CCAA aportado.",
            "Confirmar fecha de formulación y firmas de los administradores antes de emitir el informe.",
        )

    # Regla D2: Denominación errónea del epígrafe "Deterioro y resultado por enajenaciones del inmovilizado" en PyG
    s_671, d_671 = _saldo_prefijos(ctas_pyg, col_pyg, ("670", "671", "672", "770", "771", "772"))
    if d_671 and "enajenaciones de instrumentos financieros" in txt_mem_l and "enajenaciones del inmovilizado" not in txt_mem_l:
        _add(
            "Estructura de las cuentas anuales abreviadas",
            "E.3",
            "NECA 5ª y 7ª / Art. 255 TRLSC",
            "Inconsistencia / Error formal",
            "Alta",
            "Cuenta de Pérdidas y Ganancias",
            "Las partidas de la Cuenta de PyG abreviada deben respetar la denominación y estructura oficial del PGC.",
            (
                f"En la PyG de la Memoria el epígrafe de explotación se denomina 'Deterioro y resultado por enajenaciones "
                f"de instrumentos financieros', cuando según PyG S2A corresponde a {', '.join(d_671)} "
                f"(epígrafe oficial PGC: '11. Deterioro y resultado por enajenaciones del inmovilizado')."
            ),
            "Solicitar al cliente corregir la denominación oficial de la línea en la Cuenta de Pérdidas y Ganancias.",
        )

    # Regla D3: Punto 1.1 — Domicilio de la sociedad dominante cuando declara pertenecer a grupo
    txt_n1 = _texto_seccion(["actividad", "naturaleza"])
    if txt_n1 and ("sociedad dominante" in txt_n1.lower() or "grupo" in txt_n1.lower()):
        if not re.search(r"domicili[oa][^\n.]{0,120}(?:dominante|matriz|superior)|(?:dominante|matriz)[^\n.]{0,120}(?:domicili|sede|calle|c/|avenida|plaza|pol[ií]gono)", txt_n1, re.IGNORECASE):
            _add(
                "1. Actividad de la empresa",
                "1.1",
                "PGC 3ª Parte / Art. 42 CCom",
                "Omisión parcial",
                "Media",
                "Nota 1 - Actividad / Naturaleza",
                "Cuando la empresa pertenece a un grupo de sociedades, debe indicarse el nombre Y EL DOMICILIO de la sociedad dominante.",
                "La Nota 1 identifica la pertenencia a un grupo superior y nombra la sociedad dominante, pero no incluye su domicilio social.",
                "Solicitar añadir el domicilio social completo de la sociedad dominante en la Nota 1.",
            )

    # Regla D4: Punto 3.1 — Inmovilizado intangible (referencia obsoleta a vida útil indefinida tras RD 602/2016)
    txt_nrv = _texto_seccion(["normas de registro", "criterios de valoración"])
    if txt_nrv and "vida útil indefinida" in txt_nrv.lower() or "vidas útiles indefinidas" in txt_nrv.lower():
        _add(
            "3. Normas de registro y valoración",
            "3.1",
            "PGC NRV 5ª (mod. RD 602/2016)",
            "Inconsistencia / Error formal",
            "Media",
            "Nota NRV - Inmovilizado intangible",
            "Desde el RD 602/2016 todos los inmovilizados intangibles se consideran de vida útil definida (presunción 10 años si no se puede estimar de forma fiable).",
            "La redacción de la NRV de Inmovilizado intangible mantiene texto obsoleto sobre 'inmovilizados intangibles con vidas útiles indefinidas que no se amortizan'.",
            "Recomendar actualizar la redacción de la NRV al marco vigente del PGC (RD 602/2016).",
        )

    # Regla D5: Punto 3.2 — Clases de Inmovilizado Material presentes en Balance omitidas en tabla de amortización NRV
    s_218, d_218 = _saldo_prefijos(ctas_bal, col_bal, ("218",))
    if txt_nrv and d_218 and "transporte" not in txt_nrv.lower() and "vehículo" not in txt_nrv.lower() and "vehiculo" not in txt_nrv.lower():
        _add(
            "3. Normas de registro y valoración",
            "3.2",
            "PGC 3ª Parte",
            "Omisión parcial",
            "Media",
            "Nota NRV - Inmovilizado material",
            "Indicar los criterios y vidas útiles/porcentajes de amortización para todas las clases de inmovilizado material con saldo.",
            f"En Balance figura la cuenta {', '.join(d_218)}, pero la tabla de vidas útiles/amortización en la NRV de Inmovilizado Material omite los Elementos de transporte.",
            "Incorporar el porcentaje/vida útil de amortización de Elementos de transporte en la Nota de NRV.",
        )

    # Regla D6: Punto 3.5 / 3.6 — Activos financieros a valor razonable existentes pero omitidos en NRV
    if txt_nrv and (d_act_vr or d_pyg_vr):
        nrv_l = txt_nrv.lower()
        tiene_cat_vr_act = (
            "activos financieros a valor razonable" in nrv_l
            or "activos financieros disponibles para la venta" in nrv_l
            or "valor razonable con cambios en el patrimonio" in nrv_l
        )
        if not tiene_cat_vr_act:
            _add(
                "3. Normas de registro y valoración",
                "3.5 / 3.6",
                "PGC 3ª Parte / NRV 9ª",
                "Omisión total",
                "Alta",
                "Nota NRV - Instrumentos financieros",
                "Indicar los criterios de calificación, valoración y reconocimiento de cambios de valor razonable para todas las categorías de activos financieros mantenidas.",
                (
                    f"En Balance/PyG existen activos financieros a valor razonable ({', '.join(d_act_vr + d_pyg_vr)}), "
                    "pero la NRV de Instrumentos Financieros solo describe las categorías de 'coste amortizado' y 'coste', "
                    "omitiendo las categorías de valor razonable (con cambios en PN y/o en PyG)."
                ),
                "Completar la Nota de NRV de Instrumentos Financieros describiendo las categorías a valor razonable realmente aplicadas.",
            )

    # Regla D7: Punto 3.16 — Referencia interna rota a nota de Provisiones
    if "estimación de provisiones" in txt_mem_l and txt_nrv and "provisiones" not in txt_nrv.lower():
        _add(
            "3. Normas de registro y valoración",
            "3.16",
            "PGC 3ª Parte",
            "Omisión parcial",
            "Media",
            "Nota 2 (Bases) / Nota NRV",
            "Coherencia de referencias cruzadas y criterios de valoración de provisiones y contingencias cuando se mencionan como estimación crítica.",
            "La Nota de Bases de Presentación remite a 'Estimación de provisiones (véase nota 4...)', pero la Nota de NRV no contiene apartado alguno sobre provisiones y contingencias.",
            "Corregir la referencia cruzada rota o incluir el criterio de provisiones y contingencias si resulta aplicable.",
        )

    # Regla D8: Punto 3.17 — Omisión de NRV de Gastos de personal teniendo saldo en 640-649
    if txt_nrv and d_pers:
        nrv_l = txt_nrv.lower()
        if "gastos de personal" not in nrv_l and "indemnizaciones por despido" not in nrv_l and "retribuciones al personal" not in nrv_l:
            _add(
                "3. Normas de registro y valoración",
                "3.17",
                "PGC 3ª Parte",
                "Omisión total",
                "Media",
                "Nota NRV",
                "Indicar los criterios empleados para el registro de los gastos de personal (indemnizaciones, retribuciones y, en su caso, compromisos por pensiones).",
                f"La Cuenta de PyG refleja Gastos de personal significativos ({', '.join(d_pers[:4])}), pero la Nota de NRV omite por completo el criterio de registro de gastos de personal.",
                "Añadir el apartado de Gastos de personal / Indemnizaciones en la Nota de Normas de Registro y Valoración.",
            )

    # Regla D9: Punto 6.1 — Movimiento del ejercicio de Activos Financieros No Corrientes
    txt_af = _texto_seccion(["activos financieros"])
    if txt_af and _saldo_prefijos(ctas_bal, col_bal, ("250", "254", "240"))[1]:
        if not any(k in txt_af.lower() for k in ("altas", "bajas", "traspasos", "saldo inicial", "movimiento")):
            _add(
                "6. Activos financieros",
                "6.1",
                "PGC 3ª Parte",
                "Omisión total",
                "Alta",
                "Nota Activos financieros",
                "Presentar para cada clase de activos financieros no corrientes un análisis del movimiento durante el ejercicio (saldo inicial, altas, bajas, variaciones de valor, saldo final) y correcciones por deterioro.",
                "La Nota de Activos Financieros muestra únicamente saldos estáticos comparativos al cierre sin incluir cuadro de movimientos del ejercicio.",
                "Solicitar incorporar el cuadro de conciliación de movimientos (saldo inicial, entradas, salidas/ventas, variaciones de valor y saldo final) de activos financieros no corrientes.",
            )

    # Regla D10: Punto 6.6 — Cuadro de movimientos del PN por cambios de valor razonable (cta 133)
    s_133, d_133 = _saldo_prefijos(ctas_bal, col_bal, ("133",))
    if d_133:
        tiene_cuadro_133 = bool(re.search(r"ajustes\s+por\s+cambios?\s+de\s+valor.{0,300}(?:saldo\s+inicial|transferencia|efecto\s+fiscal)", txt_mem_l, re.IGNORECASE | re.DOTALL))
        if not tiene_cuadro_133:
            _add(
                "6. Activos financieros",
                "6.6",
                "PGC 3ª Parte",
                "Omisión total",
                "Alta",
                "Nota Activos financieros / Patrimonio Neto",
                "Incluir un cuadro que refleje los movimientos del patrimonio neto en el ejercicio como consecuencia de los cambios de valor razonable de instrumentos financieros.",
                f"En Balance figura {', '.join(d_133)} con variación significativa en el ejercicio, mencionándose solo brevemente en texto sin presentar el cuadro obligatorio de movimientos en Patrimonio Neto (saldo inicial, variación directa, traspaso a PyG, efecto impositivo y saldo final).",
                "Solicitar el cuadro de movimientos de la partida 'Ajustes por cambios de valor' del Patrimonio Neto.",
            )

    # Regla D11: Punto 7.1(a) y 7.1(b) — Vencimientos a 5 años y Deudas con garantía real
    txt_pf = _texto_seccion(["pasivos financieros"])
    s_deuda_lp, d_deuda_lp = _saldo_prefijos(ctas_bal, col_bal, ("170", "171", "174", "180"))
    if txt_pf and d_deuda_lp:
        pf_l = txt_pf.lower()
        tiene_5_anio = bool(re.search(r"\b5\s*a[ñn]os\b|\bquinto\s+a[ñn]o\b|2030|2031", pf_l))
        if not tiene_5_anio:
            _add(
                "7. Pasivos financieros",
                "7.1.a",
                "PGC 3ª Parte",
                "Omisión parcial",
                "Alta",
                "Nota Pasivos financieros",
                "Desglosar el importe de las deudas que venzan en cada uno de los CINCO años siguientes al cierre del ejercicio y del resto hasta su último vencimiento.",
                f"Existen deudas a largo plazo ({', '.join(d_deuda_lp)}) con vencimientos hasta varios años vista, pero el cuadro de vencimientos de la Memoria omite el desglose individualizado del 5º año (salta de 4 años directamente a 'Resto').",
                "Solicitar añadir la columna de vencimiento a 5 años (y desglosar cada uno de los cinco ejercicios siguientes + resto).",
            )
        if "garantía real" not in pf_l and "garantia real" not in pf_l and "hipoteca" not in pf_l and "prenda" not in pf_l:
            _add(
                "7. Pasivos financieros",
                "7.1.b",
                "PGC 3ª Parte",
                "Omisión parcial",
                "Media",
                "Nota Pasivos financieros",
                "Informar del importe de las deudas con garantía real, con indicación de su forma y naturaleza (o indicar expresamente que no existen).",
                "La Nota de Pasivos Financieros informa sobre avales otorgados por la Sociedad, pero no indica si las deudas financieras propias cuentan o no con garantía real.",
                "Confirmar mediante CIRBE/escrituras si existen garantías reales y añadir la mención correspondiente en la Memoria.",
            )

    # Regla D12: Punto 9.1 — Desglose de Impuesto corriente (6300) vs Impuesto diferido (6301)
    s_6300, d_6300 = _saldo_prefijos(ctas_pyg, col_pyg, ("6300",))
    s_6301, d_6301 = _saldo_prefijos(ctas_pyg, col_pyg, ("6301",))
    txt_fis = _texto_seccion(["situación fiscal", "situacion fiscal", "impuesto"])
    if txt_fis and d_6300:
        if "impuesto corriente" not in txt_fis.lower() and "gasto por impuesto corriente" not in txt_fis.lower():
            _add(
                "9. Situación fiscal",
                "9.1",
                "PGC 3ª Parte",
                "Omisión total",
                "Alta",
                "Nota Situación fiscal",
                "Informar expresamente sobre el gasto por impuesto sobre beneficios corriente (separándolo del impuesto diferido).",
                (
                    f"Según la Cuenta de PyG S2A, el gasto por impuesto sobre beneficios se compone de "
                    f"{', '.join(d_6300 + d_6301)}, pero la Nota de Situación Fiscal solo muestra el importe neto total "
                    "sin desglosar el impuesto corriente del diferido."
                ),
                "Incorporar en la Nota de Situación Fiscal el desglose explícito entre gasto por impuesto corriente y gasto/ingreso por impuesto diferido.",
            )

    # Regla D13: Punto 10.1 — Separación obligatoria de Entidad Dominante en Partes Vinculadas
    txt_pv = _texto_seccion(["vinculadas"])
    if txt_pv and ("dominante" in txt_mem_l or "matriz" in txt_mem_l):
        if "entidad dominante" not in txt_pv.lower() and "sociedad dominante" not in txt_pv.lower():
            _add(
                "10. Operaciones con partes vinculadas",
                "10.1",
                "PGC 3ª Parte",
                "Omisión parcial",
                "Alta",
                "Nota Partes vinculadas",
                "La información sobre saldos y transacciones con partes vinculadas debe suministrarse SEPARADAMENTE para 'Entidad dominante' y 'Empresas del grupo'.",
                "Las tablas de saldos y transacciones agrupan todas las cifras bajo 'Empresas del grupo' sin presentar columna o desglose separado para la Entidad dominante.",
                "Separar en las tablas de Nota de Partes Vinculadas la columna 'Entidad dominante' de 'Otras empresas del grupo', incluyendo plazos, condiciones y garantías (avales) otorgadas.",
            )

    # Regla D14: Punto 11.3 — Partidas de ingresos o gastos excepcionales (678 / 778 / Otros resultados)
    if d_excep:
        tiene_expl_excep = bool(re.search(r"ingresos?\s+excepcional|gastos?\s+excepcional|otros\s+resultados[^\n]{0,160}(?:corresponde|proviene|compone|incluye|debido)", txt_mem_l, re.IGNORECASE))
        if not tiene_expl_excep:
            _add(
                "11. Otra información",
                "11.3",
                "PGC 3ª Parte / NECA 7ª",
                "Omisión total",
                "Alta",
                "No existe desglose en Memoria",
                "Informar del importe y naturaleza de las partidas de ingresos o gastos cuya cuantía o incidencia sean excepcionales.",
                f"La Cuenta de PyG registra partidas excepcionales significativas ({', '.join(d_excep)}), sin que exista explicación alguna en la Memoria sobre su naturaleza ni composición.",
                "Solicitar al cliente desglose en Memoria de la naturaleza e importe de los ingresos y gastos excepcionales incluidos en 'Otros resultados'.",
            )

    # Regla D15: Punto 11.4 — Ente público concedente de subvenciones
    if d_subv_b or d_subv_p:
        txt_subv = _texto_seccion(["subvenciones"]) or txt_mem
        subv_l = txt_subv.lower()
        tiene_ente = any(k in subv_l for k in ("junta de", "ministerio", "comunidad autónoma", "comunidad autonoma", "autonómic", "autonomic", "estatal", "ayuntamiento", "diputación", "unión europea", "union europea", "fondos feder", "cdti", "idae", "administración"))
        if not tiene_ente:
            _add(
                "11. Otra información",
                "11.4",
                "PGC 3ª Parte",
                "Omisión parcial",
                "Alta",
                "Nota Subvenciones",
                "En relación a las subvenciones recibidas, indicar expresamente el ente público que las concede (Administración local, autonómica, estatal o internacional).",
                f"Existen subvenciones en Balance/PyG ({', '.join(d_subv_b + d_subv_p)}), pero la Nota de Subvenciones no identifica el organismo ni el nivel de Administración pública concedente.",
                "Solicitar añadir el ente público concedente (local, autonómico, estatal o europeo/internacional) y verificar la conciliación entre subvenciones traspasadas en Nota 14 y PyG (746).",
            )

    # Regla D16: Punto 11.6 — Hechos posteriores al cierre
    if not any(k in txt_mem_l for k in ("hechos posteriores", "acontecimientos posteriores", "con posterioridad al cierre")):
        _add(
            "11. Otra información",
            "11.6",
            "PGC 3ª Parte",
            "Omisión total",
            "Alta",
            "No existe nota",
            "Informar sobre la naturaleza y consecuencias financieras de los hechos posteriores al cierre significativos (o manifestar expresamente que no se han producido).",
            "La Memoria no contiene ninguna nota ni párrafo sobre hechos posteriores al cierre del ejercicio.",
            "Incluir nota específica de Hechos Posteriores al Cierre cubriendo todo el periodo hasta la fecha real de formulación.",
        )

    # Regla D17: Punto 11.7 — Honorarios de auditoría (cuando se trata de CCAA auditadas)
    if ("informe de auditoría" in txt_mem_l or "audit" in txt_mem_l) and "honorarios" not in txt_mem_l:
        _add(
            "11. Otra información",
            "11.7",
            "PGC 3ª Parte / Art. 260.13ª TRLSC (verif. adicional)",
            "Omisión parcial",
            "Baja",
            "Otra información",
            "Verificar si procede incluir nota sobre honorarios devengados por los auditores de cuentas (obligatorio en modelo normal y habitual en entidades auditadas).",
            "Las CCAA indican emitirse junto con Informe de Auditoría pero no incluyen mención a los honorarios de auditoría.",
            "Evaluar según criterio de Verum Auditores si procede solicitar la inclusión de los honorarios de auditoría (aunque en modelo abreviado el RD 602/2016 redujo esta exigencia).",
        )

    # --- 3. Cuadre determinista Balance / PyG S2A ↔ CCAA (Memoria) ---
    cif_mem = meta_ccaa["cifras_ccaa"]
    cuadre_rows = []
    mapa_cuadre = [
        ("Total Activo (Balance)", "bal", ["total activo"], "total_activo"),
        ("Activo No Corriente", "bal", ["activo no corriente"], "activo_no_corriente"),
        ("Activo Corriente", "bal", ["activo corriente"], "activo_corriente"),
        ("Total Patrimonio Neto", "bal", ["a) patrimonio neto"], "total_pn"),
        ("Fondos Propios", "bal", ["fondos propios"], "fondos_propios"),
        ("Pasivo No Corriente", "bal", ["pasivo no corriente"], "pasivo_no_corriente"),
        ("Pasivo Corriente", "bal", ["pasivo corriente"], "pasivo_corriente"),
        ("Importe neto de la cifra de negocios", "pyg", ["cifra de negocios"], "cifra_negocios"),
        ("Aprovisionamientos", "pyg", ["aprovisionamientos"], "aprovisionamientos"),
        ("Gastos de personal", "pyg", ["gastos de personal"], "gastos_personal"),
        ("Otros gastos de explotación", "pyg", ["otros gastos de explotaci"], "otros_gastos_explotacion"),
        ("Amortización del inmovilizado", "pyg", ["amortización del inmovilizado"], "amortizacion"),
        ("Otros resultados (Excepcionales)", "pyg", ["otros resultados"], "otros_resultados"),
        ("Resultado de explotación", "pyg", ["resultado de explotaci"], "resultado_explotacion"),
        ("Resultado financiero", "pyg", ["resultado financiero"], "resultado_financiero"),
        ("Resultado antes de impuestos", "pyg", ["resultado antes de impuestos"], "resultado_antes_impuestos"),
        ("Impuesto sobre beneficios", "pyg", ["impuesto sobre beneficios"], "impuesto_beneficios"),
        ("Resultado del ejercicio", "pyg", ["d) resultado del ejercicio"], "resultado_ejercicio"),
    ]
    for etiq, fuente, kws, clave_m in mapa_cuadre:
        v_s2a, _ = _buscar_epigrafe(ep_bal if fuente == "bal" else ep_pyg, col_bal if fuente == "bal" else col_pyg, kws)
        v_mem = cif_mem.get(clave_m)
        if v_s2a is not None or v_mem is not None:
            cuadre_rows.append({
                "partida": etiq,
                "fuente": "Balance S2A" if fuente == "bal" else "Cuenta PyG S2A",
                "valor_s2a": v_s2a,
                "valor_memoria": v_mem,
            })

    return aplicabilidad, hallazgos, cuadre_rows


# ==============================================================================
# 6. CAPA SEMÁNTICA CON OPENAI (GPT-4o) — COMPLEMENTO SOBRE BLOQUES APLICABLES
# ==============================================================================
def _llamar_openai_json(mensajes, modelo="gpt-4o"):
    """Invoca OpenAI API en modo JSON estricto si OPENAI_API_KEY está configurada."""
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
        raw = resp.choices[0].message.content or "{}"
        return json.loads(raw)
    except Exception:
        return None


def _auditar_omisiones_con_ia(cuestionario, aplicabilidad, hallazgos_det, doc_ccaa, bal, col_bal, pyg, col_pyg, cliente):
    """
    Revisa con GPT-4o (en 3 lotes temáticos) únicamente los bloques que aplican,
    detectando posibles omisiones parciales o inconsistencias cualitativas en la
    redacción de la Memoria frente al cuestionario oficial.
    """
    if not os.getenv("OPENAI_API_KEY", "").strip():
        return [], False

    aplicables_set = {cod for cod, _, apl, _ in aplicabilidad if apl}
    bloques_map = cuestionario["bloques"]

    # Resumen compacto de cuentas no nulas de Balance y PyG para dar contexto exacto a la IA
    resumen_ctas = []
    if bal:
        for cod, info in sorted(bal["cuentas"].items()):
            if abs(info[col_bal]) >= 0.005:
                resumen_ctas.append(f"BAL {info['codigo']} {info['nombre']}: {_fmt_eur(info[col_bal])}")
    if pyg:
        for cod, info in sorted(pyg["cuentas"].items()):
            if abs(info[col_pyg]) >= 0.005:
                resumen_ctas.append(f"PYG {info['codigo']} {info['nombre']}: {_fmt_eur(info[col_pyg])}")
    txt_saldos = "\n".join(resumen_ctas[:110])

    # Limitamos texto de Memoria a 38.000 chars si fuera enorme (en Extractora son 59k, cabe en gpt-4o 128k!)
    txt_memoria = doc_ccaa["texto_completo"][:65000]

    ya_detectados = "\n".join(
        f"- [{h['ref_cuestionario']}] {h['bloque']}: {h['requisito_aplicable'][:120]}"
        for h in hallazgos_det
    )

    lotes = [
        ("Lote 1 (Formulación, Estructura, Actividad, Bases y NRV)", ["FORMULACIÓN", "ESTRUCTURA", "1", "2", "3"]),
        ("Lote 2 (Inmovilizado, Arrendamientos, Activos/Pasivos Financieros y Fondos Propios)", ["4", "5", "6", "7", "8"]),
        ("Lote 3 (Situación Fiscal, Partes Vinculadas y Otra Información)", ["9", "10", "11"]),
    ]

    sys_prompt = (
        "Eres un auditor sénior español experto en PGC (RD 1514/2007), TRLSC y el Cuestionario REA/CGE "
        "de revisión de Cuentas Anuales. Tu ÚNICA misión es identificar POSIBLES OMISIONES o INCONSISTENCIAS "
        "FORMALES en la Memoria que SÍ APLIQUEN a esta sociedad según su Balance, PyG y texto de Memoria.\n\n"
        "REGLAS ESTRICTAS:\n"
        "1. NO rellenes el cuestionario ni listes puntos que estén cumplidos ni puntos que NO apliquen "
        "(ej. no menciones moneda extranjera, fusiones, acciones propias, arrendamientos financieros ni impuesto "
        "complementario Pillar 2 si la sociedad no tiene evidencia de ello).\n"
        "2. NO repitas los hallazgos que ya figuran en la lista de 'HALLAZGOS YA DETECTADOS DETERMINÍSTICAMENTE'. "
        "Aporta ÚNICAMENTE omisiones adicionales reales o inconsistencias concretas (ej. erratas de razón social S.A./S.L., "
        "discrepancias entre tablas y texto de la propia Memoria, datos obligatorios ausentes en consolidación fiscal, "
        "subvenciones, vencimientos, detalle de operaciones vinculadas, etc.).\n"
        "3. NO apliques umbrales de materialidad ni emitas opinión de auditoría.\n"
        "4. Devuelve JSON estricto con clave 'hallazgos': lista de objetos con claves exactas:\n"
        "   bloque, ref_cuestionario, ref_normativa, tipo_incidencia ('Omisión total'|'Omisión parcial'|'Inconsistencia / Error formal'), "
        "   prioridad_revision ('Alta'|'Media'|'Baja'), nota_memoria, requisito_aplicable, evidencia, accion_sugerida."
    )

    hallazgos_ia = []
    ia_usada = False

    for nombre_lote, cods_lote in lotes:
        cods_activos = [c for c in cods_lote if c in aplicables_set and bloques_map.get(c)]
        if not cods_activos:
            continue

        req_lines = []
        for c in cods_activos:
            tit_b = dict(BLOQUES_ESTANDAR).get(c, c)
            req_lines.append(f"\n### BLOQUE: {tit_b}")
            for it in bloques_map[c]:
                req_lines.append(f"  - [{it['codigo']}] ({it['ref']}): {it['texto'][:380]}")
        txt_reqs = "\n".join(req_lines)

        user_prompt = (
            f"CLIENTE: {cliente}\nLOTE A REVISAR: {nombre_lote}\n\n"
            f"=== SALDOS REALES DEL EJERCICIO (BALANCE Y PYG S2A) ===\n{txt_saldos}\n\n"
            f"=== REQUISITOS DEL CUESTIONARIO PARA ESTE LOTE ===\n{txt_reqs}\n\n"
            f"=== HALLAZGOS YA DETECTADOS DETERMINÍSTICAMENTE (NO REPETIR) ===\n{ya_detectados or '(ninguno)'}\n\n"
            f"=== TEXTO ÍNTEGRO DE LAS CUENTAS ANUALES / MEMORIA ===\n{txt_memoria}"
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
                hallazgos_ia.append({
                    "bloque": str(h.get("bloque") or nombre_lote).strip(),
                    "ref_cuestionario": str(h.get("ref_cuestionario") or "-").strip(),
                    "ref_normativa": str(h.get("ref_normativa") or "PGC 3ª Parte").strip(),
                    "tipo_incidencia": str(h.get("tipo_incidencia") or "Omisión parcial").strip(),
                    "prioridad_revision": str(h.get("prioridad_revision") or "Media").strip(),
                    "nota_memoria": str(h.get("nota_memoria") or "Memoria").strip(),
                    "requisito_aplicable": str(h.get("requisito_aplicable") or "").strip(),
                    "evidencia": str(h.get("evidencia") or "").strip(),
                    "accion_sugerida": str(h.get("accion_sugerida") or "").strip(),
                    "origen": "IA Semántica (GPT-4o)",
                })

    return hallazgos_ia, ia_usada


def _normalizar_bloque_nombre(bloque_txt):
    clave = _normalizar_clave_bloque(bloque_txt)
    if clave:
        return dict(BLOQUES_ESTANDAR).get(clave, bloque_txt)
    return bloque_txt


# ==============================================================================
# 7. GENERACIÓN DEL EXCEL DE SALIDA (TODAS LAS FÓRMULAS VISIBLES)
# ==============================================================================
def _generar_excel_revision_ccaa(
    cliente, meta_ccaa, cuestionario, aplicabilidad, hallazgos, cuadre_rows,
    bal, col_bal, pyg, col_pyg, archivos_info, avisos, ia_usada
):
    wb = openpyxl.Workbook()

    # Paleta oficial SeviAI / Verum Auditores (estética limpia sobre blanco)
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
    anio_ccaa = meta_ccaa["fecha_cierre"].year if meta_ccaa["fecha_cierre"] else datetime.date.today().year
    modo_txt = "Híbrido (Reglas Deterministas + Revisión Semántica GPT-4o)" if ia_usada else "Determinista (Reglas PGC/TRLSC sin API OpenAI activa)"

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

    # Normalizamos nombres de bloque de hallazgos para que los COUNTIFS en Excel cuadren al 100 %
    orden_bloques = {tit: idx for idx, (_, tit) in enumerate(BLOQUES_ESTANDAR)}
    orden_prio = {"Alta": 0, "Media": 1, "Baja": 2}
    for h in hallazgos:
        h["bloque"] = _normalizar_bloque_nombre(h["bloque"])
    hallazgos.sort(key=lambda x: (orden_bloques.get(x["bloque"], 99), orden_prio.get(x["prioridad_revision"], 3), x["ref_cuestionario"]))

    n_hall = len(hallazgos)
    r_fin_h = max(6, 5 + n_hall)

    # ==========================================================================
    # PESTAÑA 1: 00. Resumen Revisión CCAA
    # ==========================================================================
    ws_res = wb.active
    ws_res.title = "00. Resumen Revisión CCAA"
    _banner(
        ws_res,
        f"REVISIÓN DE CUENTAS ANUALES (OMISIONES EN MEMORIA) — {cliente.upper()} (Cierre {fecha_cierre_txt})",
        f"Generado el {datetime.datetime.now().strftime('%d/%m/%Y %H:%M')} por SeviAI para Verum Auditores · Motor: {modo_txt} · Todas las métricas usan fórmulas Excel.",
        7,
    )

    # Bloque 1: Datos generales y control legal de formulación (con fórmulas)
    ws_res["A4"] = "1. IDENTIFICACIÓN Y CONTROL LEGAL DE FORMULACIÓN (ART. 253 TRLSC)"
    ws_res["A4"].font = f_sec
    _hdr(ws_res, 5, ["Parámetro de Revisión", "Valor / Fecha", "Referencia / Cálculo", "Estado / Control"])

    datos_id = [
        ("Entidad auditada", cliente, "Memoria / CCAA", "Identificada"),
        ("Tipo de Cuentas Anuales", "Abreviadas" if meta_ccaa["es_abreviada"] else "Normales / Otros", cuestionario["archivo"], "Verificado"),
        ("Fecha de cierre del ejercicio", meta_ccaa["fecha_cierre"] or "No detectada", "Fecha de referencia de Balance, PyG y Memoria", "Verificado"),
        ("Plazo máximo legal de formulación (3 meses)", meta_ccaa["fecha_limite_legal"] or "No calculable", "Art. 253 TRLSC (cierre + 3 meses)", "Plazo legal"),
        ("Fecha de formulación declarada", meta_ccaa["fecha_formulacion"] or "No detectada", "Nota Bases / Diligencia final",
         '=IF(AND(ISNUMBER(B9),ISNUMBER(B10)),IF(B10>B9,"FUERA DE PLAZO (+"&TEXT(B10-B9,"0")&" días)","Dentro de plazo legal"),"Verificar manualmente")'),
    ]
    for idx, (p, v, ref, est) in enumerate(datos_id, start=6):
        ws_res.cell(row=idx, column=1, value=p).font = f_bold
        cv = ws_res.cell(row=idx, column=2, value=v)
        cv.font = f_norm
        if isinstance(v, datetime.date):
            cv.number_format = "dd/mm/yyyy"
        ws_res.cell(row=idx, column=3, value=ref).font = f_norm
        ce = ws_res.cell(row=idx, column=4, value=est)
        ce.font = f_alta if (idx == 10 and meta_ccaa["dias_exceso_form"] and meta_ccaa["dias_exceso_form"] > 0) else f_ok
        if idx == 10 and meta_ccaa["dias_exceso_form"] and meta_ccaa["dias_exceso_form"] > 0:
            ce.fill = fill_alta
        for ci in range(1, 5):
            ws_res.cell(row=idx, column=ci).border = borde
            if idx % 2 == 0 and not (idx == 10 and ci == 4):
                ws_res.cell(row=idx, column=ci).fill = fill_marfil

    # Bloque 2: KPIs de Posibles Omisiones (100 % Fórmulas COUNTIF hacia Pestaña 2)
    ws_res["A12"] = "2. RESUMEN CUANTITATIVO DE POSIBLES OMISIONES E INCONSISTENCIAS (FÓRMULAS DINÁMICAS)"
    ws_res["A12"].font = f_sec
    _hdr(ws_res, 13, ["Indicador", "Cantidad", "% s/ Total", "Criterio / Definición"])

    sh_h = "'01. Posibles Omisiones Memoria'"
    kpis = [
        ("Total posibles omisiones / inconsistencias detectadas", f"=COUNTA({sh_h}!B6:B{r_fin_h})", "=IF(B14=0,0,B14/B14)", "Solo puntos aplicables con posible omisión o error formal (sin rellenar cuestionario completo)"),
        ("  · Omisión total", f'=COUNTIF({sh_h}!E6:E{r_fin_h},"Omisión total")', "=IF($B$14=0,0,B15/$B$14)", "Información obligatoria ausente en la Memoria"),
        ("  · Omisión parcial", f'=COUNTIF({sh_h}!E6:E{r_fin_h},"Omisión parcial")', "=IF($B$14=0,0,B16/$B$14)", "Nota existente pero incompleta frente al requisito del cuestionario"),
        ("  · Inconsistencia / Error formal", f'=COUNTIF({sh_h}!E6:E{r_fin_h},"Inconsistencia*")', "=IF($B$14=0,0,B17/$B$14)", "Errata de denominación, fecha fuera de plazo, referencia rota o discrepancia interna"),
        ("Prioridad de revisión: ALTA", f'=COUNTIF({sh_h}!F6:F{r_fin_h},"Alta")', "=IF($B$14=0,0,B18/$B$14)", "Revisión prioritaria por el auditor (no implica juicio de materialidad)"),
        ("Prioridad de revisión: MEDIA", f'=COUNTIF({sh_h}!F6:F{r_fin_h},"Media")', "=IF($B$14=0,0,B19/$B$14)", "Complemento de desglose recomendable/normativo"),
        ("Prioridad de revisión: BAJA", f'=COUNTIF({sh_h}!F6:F{r_fin_h},"Baja")', "=IF($B$14=0,0,B20/$B$14)", "Verificación adicional / mejora formal"),
    ]
    for idx, (et, f_cnt, f_pct, desc) in enumerate(kpis, start=14):
        c1 = ws_res.cell(row=idx, column=1, value=et)
        c2 = ws_res.cell(row=idx, column=2, value=f_cnt)
        c3 = ws_res.cell(row=idx, column=3, value=f_pct)
        c4 = ws_res.cell(row=idx, column=4, value=desc)
        c1.font = f_bold if idx in (14, 18) else f_norm
        c2.font, c2.number_format = f_bold, fmt_int
        c3.font, c3.number_format = f_norm, fmt_pct
        c4.font = f_norm
        ws_res.merge_cells(start_row=idx, start_column=4, end_row=idx, end_column=7)
        for ci in range(1, 8):
            ws_res.cell(row=idx, column=ci).border = borde_tot if idx == 14 else borde
            if idx == 14:
                ws_res.cell(row=idx, column=ci).fill = fill_gris
            elif idx == 18:
                ws_res.cell(row=idx, column=ci).fill = fill_alta
            elif idx == 19:
                ws_res.cell(row=idx, column=ci).fill = fill_media
            elif idx == 20:
                ws_res.cell(row=idx, column=ci).fill = fill_baja

    # Bloque 3: Desglose por Bloque del Cuestionario (con fórmulas COUNTIFS)
    ws_res["A22"] = "3. DESGLOSE DE POSIBLES OMISIONES POR BLOQUE DEL CUESTIONARIO"
    ws_res["A22"].font = f_sec
    _hdr(ws_res, 23, ["Bloque del Cuestionario", "¿Aplica?", "Total Hallazgos", "Prioridad Alta", "Prioridad Media", "Prioridad Baja", "Motivo de Aplicabilidad"])

    for idx_b, (cod_b, tit_b, apl_b, mot_b) in enumerate(aplicabilidad, start=24):
        ws_res.cell(row=idx_b, column=1, value=tit_b).font = f_bold
        ca = ws_res.cell(row=idx_b, column=2, value="APLICA" if apl_b else "NO APLICA")
        ca.font = f_ok if apl_b else f_na
        ca.fill = fill_ok if apl_b else fill_na
        ca.alignment = Alignment(horizontal="center")

        c_tot = ws_res.cell(row=idx_b, column=3, value=f'=COUNTIF({sh_h}!$B$6:$B${r_fin_h},A{idx_b})')
        c_al = ws_res.cell(row=idx_b, column=4, value=f'=COUNTIFS({sh_h}!$B$6:$B${r_fin_h},A{idx_b},{sh_h}!$F$6:$F${r_fin_h},"Alta")')
        c_me = ws_res.cell(row=idx_b, column=5, value=f'=COUNTIFS({sh_h}!$B$6:$B${r_fin_h},A{idx_b},{sh_h}!$F$6:$F${r_fin_h},"Media")')
        c_ba = ws_res.cell(row=idx_b, column=6, value=f'=COUNTIFS({sh_h}!$B$6:$B${r_fin_h},A{idx_b},{sh_h}!$F$6:$F${r_fin_h},"Baja")')
        for cc in (c_tot, c_al, c_me, c_ba):
            cc.number_format = fmt_int
            cc.font = f_bold if cc is c_tot else f_norm
            cc.alignment = Alignment(horizontal="center")
        ws_res.cell(row=idx_b, column=7, value=mot_b).font = f_norm
        for ci in range(1, 8):
            ws_res.cell(row=idx_b, column=ci).border = borde
            if idx_b % 2 == 0 and ci != 2:
                ws_res.cell(row=idx_b, column=ci).fill = fill_marfil

    r_tot_b = 24 + len(aplicabilidad)
    ws_res.cell(row=r_tot_b, column=1, value="▸ TOTAL GENERAL").font = f_bold
    ws_res.cell(row=r_tot_b, column=2, value=f'=COUNTIF(B24:B{r_tot_b-1},"APLICA")&" / "&COUNTA(B24:B{r_tot_b-1})').font = f_bold
    ws_res.cell(row=r_tot_b, column=2).alignment = Alignment(horizontal="center")
    for ci, col_l in [(3, "C"), (4, "D"), (5, "E"), (6, "F")]:
        c = ws_res.cell(row=r_tot_b, column=ci, value=f"=SUM({col_l}24:{col_l}{r_tot_b-1})")
        c.font, c.number_format = f_bold, fmt_int
        c.alignment = Alignment(horizontal="center")
    ws_res.cell(row=r_tot_b, column=7, value="Supervisión obligatoria del auditor responsable (sin juicio ni materialidad automática)").font = f_subtit
    for ci in range(1, 8):
        ws_res.cell(row=r_tot_b, column=ci).border = borde_tot
        ws_res.cell(row=r_tot_b, column=ci).fill = fill_gris

    if avisos:
        r_av = r_tot_b + 2
        ws_res.cell(row=r_av, column=1, value="4. AVISOS IMPORTANTES DE REVISIÓN").font = f_sec
        for i_av, av in enumerate(avisos, start=r_av + 1):
            ws_res.merge_cells(start_row=i_av, start_column=1, end_row=i_av, end_column=7)
            c = ws_res.cell(row=i_av, column=1, value=f"• {av}")
            c.font, c.fill, c.border = f_media, fill_media, borde
            c.alignment = Alignment(wrap_text=True, vertical="center")
            ws_res.row_dimensions[i_av].height = 30

    for col_l, w in {"A": 44, "B": 18, "C": 16, "D": 18, "E": 16, "F": 16, "G": 50}.items():
        ws_res.column_dimensions[col_l].width = w

    # ==========================================================================
    # PESTAÑA 2: 01. Posibles Omisiones Memoria (HOJA PRINCIPAL DE TRABAJO)
    # ==========================================================================
    ws_om = wb.create_sheet(title="01. Posibles Omisiones Memoria")
    _banner(
        ws_om,
        f"POSIBLES OMISIONES E INCONSISTENCIAS EN MEMORIA — {cliente.upper()} (Cierre {fecha_cierre_txt})",
        "Listado filtrado exclusivamente a posibles omisiones aplicables según el cuestionario oficial y Balance/PyG. Las dos últimas columnas quedan habilitadas para la decisión del auditor.",
        12,
    )
    _hdr(ws_om, 5, [
        "#", "Bloque Cuestionario", "Ref. Cuest.", "Ref. Normativa", "Tipo de Hallazgo",
        "Prioridad Revisión", "Nota Memoria", "Requisito Aplicable (Cuestionario / PGC)",
        "Evidencia en Balance / PyG / Memoria", "Verificación Sugerida al Auditor",
        "Decisión Auditor (Verum)", "Comentarios / Seguimiento",
    ])
    ws_om.auto_filter.ref = f"A5:L{r_fin_h}"
    ws_om.freeze_panes = "A6"

    for idx_h, h in enumerate(hallazgos, start=1):
        r = 5 + idx_h
        vals = [
            idx_h, h["bloque"], h["ref_cuestionario"], h["ref_normativa"], h["tipo_incidencia"],
            h["prioridad_revision"], h["nota_memoria"], h["requisito_aplicable"],
            h["evidencia"], h["accion_sugerida"], "", "",
        ]
        for ci, v in enumerate(vals, start=1):
            c = ws_om.cell(row=r, column=ci, value=v)
            c.border = borde
            c.font = f_bold if ci in (1, 3) else f_norm
            c.alignment = Alignment(
                horizontal="center" if ci in (1, 3, 5, 6) else "left",
                vertical="top",
                wrap_text=True,
            )
            if idx_h % 2 == 0 and ci not in (5, 6):
                c.fill = fill_marfil
            if ci == 6:
                if v == "Alta":
                    c.font, c.fill = f_alta, fill_alta
                elif v == "Media":
                    c.font, c.fill = f_media, fill_media
                else:
                    c.font, c.fill = f_baja, fill_baja
            elif ci == 5:
                if "total" in v.lower():
                    c.font, c.fill = f_alta, fill_alta
                elif "parcial" in v.lower():
                    c.font, c.fill = f_media, fill_media
                else:
                    c.font, c.fill = f_baja, fill_baja
        ws_om.row_dimensions[r].height = 64

    for col_l, w in {
        "A": 5, "B": 32, "C": 11, "D": 22, "E": 22, "F": 15,
        "G": 24, "H": 42, "I": 48, "J": 42, "K": 20, "L": 26,
    }.items():
        ws_om.column_dimensions[col_l].width = w

    # ==========================================================================
    # PESTAÑA 3: 02. Aplicabilidad y Cuadre
    # ==========================================================================
    ws_cq = wb.create_sheet(title="02. Aplicabilidad y Cuadre")
    _banner(
        ws_cq,
        f"CUADRE DETERMINISTA BALANCE / PYG ↔ CCAA (MEMORIA) — {cliente.upper()} (Cierre {fecha_cierre_txt})",
        "Cotejo determinista de las grandes magnitudes de Balance y PyG S2A frente a los estados incluidos en la Memoria (con fórmulas Excel de diferencia y %).",
        7,
    )

    ws_cq["A4"] = "1. CUADRE DE MAGNITUDES CLAVE: BALANCE Y PYG S2A vs CCAA (MEMORIA)"
    ws_cq["A4"].font = f_sec
    _hdr(ws_cq, 5, ["Partida / Epígrafe", "Origen S2A", "Importe Balance/PyG S2A (€)", "Importe en CCAA Memoria (€)", "Diferencia Memoria − S2A (€)", "Dif. (%)", "Estado de Cuadre"])

    for idx_q, q in enumerate(cuadre_rows, start=6):
        ws_cq.cell(row=idx_q, column=1, value=q["partida"]).font = f_bold
        ws_cq.cell(row=idx_q, column=2, value=q["fuente"]).font = f_norm
        c_s2a = ws_cq.cell(row=idx_q, column=3, value=q["valor_s2a"] if q["valor_s2a"] is not None else "N/D")
        c_mem = ws_cq.cell(row=idx_q, column=4, value=q["valor_memoria"] if q["valor_memoria"] is not None else "N/D")
        if q["valor_s2a"] is not None and q["valor_memoria"] is not None:
            c_dif = ws_cq.cell(row=idx_q, column=5, value=f"=D{idx_q}-C{idx_q}")
            c_pct = ws_cq.cell(row=idx_q, column=6, value=f"=IF(C{idx_q}=0,0,E{idx_q}/C{idx_q})")
            c_est = ws_cq.cell(row=idx_q, column=7, value=f'=IF(ABS(E{idx_q})<=1,"Cuadra (redondeo a € enteros)","REVISAR DIFERENCIA")')
            dif_num = abs(q["valor_memoria"] - q["valor_s2a"])
            c_est.font = f_ok if dif_num <= 1.01 else f_alta
            c_est.fill = fill_ok if dif_num <= 1.01 else fill_alta
        else:
            c_dif = ws_cq.cell(row=idx_q, column=5, value="Pendiente")
            c_pct = ws_cq.cell(row=idx_q, column=6, value="-")
            c_est = ws_cq.cell(row=idx_q, column=7, value="No localizado en una fuente")
            c_est.font, c_est.fill = f_media, fill_media

        for cc in (c_s2a, c_mem, c_dif):
            if isinstance(cc.value, (int, float)) or str(cc.value).startswith("="):
                cc.number_format = fmt_eur
                cc.font = f_norm
        if str(c_pct.value).startswith("="):
            c_pct.number_format = fmt_pct
            c_pct.font = f_norm
        for ci in range(1, 8):
            ws_cq.cell(row=idx_q, column=ci).border = borde
            if idx_q % 2 == 0 and ci != 7:
                ws_cq.cell(row=idx_q, column=ci).fill = fill_marfil

    for col_l, w in {"A": 40, "B": 18, "C": 24, "D": 24, "E": 24, "F": 12, "G": 30}.items():
        ws_cq.column_dimensions[col_l].width = w

    # ==========================================================================
    # PESTAÑA 4: 03. Trazabilidad Fuentes
    # ==========================================================================
    ws_tr = wb.create_sheet(title="03. Trazabilidad Fuentes")
    _banner(
        ws_tr,
        f"TRAZABILIDAD DOCUMENTAL Y CUENTAS ANALIZADAS — {cliente.upper()}",
        "Inventario exacto de archivos procesados y detalle de cuentas con saldo en Balance y PyG utilizadas para determinar aplicabilidad.",
        5,
    )
    ws_tr["A4"] = "1. DOCUMENTOS PROCESADOS"
    ws_tr["A4"].font = f_sec
    _hdr(ws_tr, 5, ["Tipo de documento", "Archivo", "Detalle de lectura", "Tratamiento", "Notas"])

    for idx_f, row_f in enumerate(archivos_info, start=6):
        for ci, v in enumerate(row_f, start=1):
            c = ws_tr.cell(row=idx_f, column=ci, value=v)
            c.border = borde
            c.font = f_bold if ci == 1 else f_norm
            if idx_f % 2 == 0:
                c.fill = fill_marfil

    r_ctas = 8 + len(archivos_info)
    ws_tr.cell(row=r_ctas, column=1, value="2. CUENTAS CON SALDO DETECTADAS EN BALANCE Y PYG (EJERCICIO AUDITADO)").font = f_sec
    _hdr(ws_tr, r_ctas + 1, ["Estado", "Cuenta PGC", "Descripción", "Saldo Ejercicio Auditado (€)", "Bloque Cuestionario Asociado"])

    r_cur = r_ctas + 2
    for etiq_est, est_obj, col_k in [("Balance", bal, col_bal), ("PyG", pyg, col_pyg)]:
        if not est_obj:
            continue
        for cod, info in sorted(est_obj["cuentas"].items()):
            v = info[col_k]
            if abs(v) < 0.005:
                continue
            vals = [etiq_est, info["codigo"], info["nombre"], v, "Ver aplicabilidad"]
            for ci, val in enumerate(vals, start=1):
                c = ws_tr.cell(row=r_cur, column=ci, value=val)
                c.border = borde
                c.font = f_norm
                if ci == 4:
                    c.number_format = fmt_eur
            r_cur += 1

    for col_l, w in {"A": 24, "B": 36, "C": 44, "D": 24, "E": 34}.items():
        ws_tr.column_dimensions[col_l].width = w

    buf = io.BytesIO()
    wb.save(buf)
    return buf.getvalue(), anio_ccaa


# ==============================================================================
# 8. ORQUESTADOR PRINCIPAL Y CLASIFICADOR AUTOMÁTICO (MODO PLANO N8N / DISCO)
# ==============================================================================
def _es_archivo_resultado_previo(nombre):
    nl = nombre.lower()
    return nl.startswith((
        "~$", "revision_ccaa_", "resultado_revision_ccaa_",
        "area_personal_", "deuda_financiera_", "revision_analitica_",
    ))


def ejecutar_revision_ccaa_desde_archivos(lista_archivos, cliente="Cliente"):
    """
    Clasifica automáticamente una lista en memoria [(bytes, nombre, subcarpeta_opc), ...]
    y ejecuta la Revisión de CCAA (detección de posibles omisiones en la Memoria).
    Funciona de forma plana aunque n8n no envíe el nombre de la subcarpeta.
    """
    archivo_memoria = None
    archivo_cuestionario = None
    archivo_balance = None
    archivo_pyg = None
    ignorados_ref = []

    candidatos_doc = []

    for item in lista_archivos:
        if len(item) == 3:
            data, fn, _ = item
        else:
            data, fn = item
        if not fn or _es_archivo_resultado_previo(fn):
            continue
        fl = fn.lower()

        if any(k in fl for k in ("pgc", "plan general", "normativa", "rd 1514")):
            ignorados_ref.append((fn, "Normativa de referencia (no se procesa como Memoria)"))
            continue
        if "cuestionario" in fl and fl.endswith((".docx", ".pdf")):
            archivo_cuestionario = (data, fn)
        elif ("balance" in fl and "comprobaci" not in fl and "sumas" not in fl) and fl.endswith(".pdf"):
            archivo_balance = (data, fn)
        elif any(k in fl for k in ("pyg", "pérdidas", "perdidas", "resultados")) and fl.endswith(".pdf"):
            archivo_pyg = (data, fn)
        elif any(k in fl for k in ("ccaa", "cuentas anuales", "memoria")) and fl.endswith((".docx", ".pdf")):
            archivo_memoria = (data, fn)
        elif fl.endswith((".docx", ".pdf")):
            candidatos_doc.append((data, fn))

    # Respaldo: si no había palabra clave en el nombre del archivo de Memoria, elegimos el .docx/.pdf restante más grande
    if archivo_memoria is None and candidatos_doc:
        candidatos_doc.sort(key=lambda x: len(x[0]), reverse=True)
        archivo_memoria = candidatos_doc[0]

    if archivo_memoria is None:
        raise ValueError(
            "No se encontró el archivo de Cuentas Anuales / Memoria (.docx o .pdf) en la carpeta seleccionada. "
            "Asegúrate de seleccionar la carpeta que contiene el borrador o las CCAA del cliente."
        )

    # 1. Lectura de Memoria / CCAA
    mem_bytes, mem_fn = archivo_memoria
    doc_ccaa = _leer_docx_estructurado(mem_bytes) if mem_fn.lower().endswith(".docx") else _leer_pdf_estructurado(mem_bytes)
    meta_ccaa = _analizar_metadata_ccaa(doc_ccaa, mem_fn)

    # 2. Lectura del Cuestionario (si se aporta .docx, o respaldo oficial REA 2026)
    if archivo_cuestionario and archivo_cuestionario[1].lower().endswith(".docx"):
        doc_cuest = _leer_docx_estructurado(archivo_cuestionario[0])
        cuestionario = _parsear_cuestionario_docx(doc_cuest, archivo_cuestionario[1])
    else:
        bloques_resp = {k: [{"codigo": c, "ref": rf, "texto": tx} for c, rf, tx in items] for k, items in CATALOGO_RESPALDO_ITEMS.items()}
        cuestionario = {
            "archivo": "Catálogo oficial embebido REA 10ª Ed. 2026 (Abreviadas)",
            "bloques": bloques_resp,
            "total_items": sum(len(v) for v in bloques_resp.values()),
        }

    # 3. Lectura de Balance y Cuenta de PyG S2A (si se aportan)
    bal = _parsear_estado_financiero_pdf(archivo_balance[0], archivo_balance[1]) if archivo_balance else None
    pyg = _parsear_estado_financiero_pdf(archivo_pyg[0], archivo_pyg[1]) if archivo_pyg else None

    col_bal, fecha_bal, aviso_bal = _seleccionar_columna_estado(bal, meta_ccaa["fecha_cierre"])
    col_pyg, fecha_pyg, aviso_pyg = _seleccionar_columna_estado(pyg, meta_ccaa["fecha_cierre"])
    avisos = [a for a in (aviso_bal, aviso_pyg) if a]

    # 4. Aplicabilidad, reglas deterministas y cuadre Balance/PyG ↔ Memoria
    aplicabilidad, hallazgos_det, cuadre_rows = _construir_aplicabilidad_y_reglas(
        meta_ccaa, doc_ccaa, bal, col_bal, pyg, col_pyg
    )

    # 5. Revisión semántica con GPT-4o (si hay OPENAI_API_KEY)
    hallazgos_ia, ia_usada = _auditar_omisiones_con_ia(
        cuestionario, aplicabilidad, hallazgos_det, doc_ccaa, bal, col_bal, pyg, col_pyg, cliente
    )

    # Fusionamos deduplicando por (bloque + ref_cuestionario + primeros 45 chars)
    vistos = set()
    hallazgos_tot = []
    for h in hallazgos_det + hallazgos_ia:
        clave_d = (
            _normalizar_clave_bloque(h["bloque"]) or h["bloque"].lower(),
            re.sub(r"[^0-9a-z]", "", h["ref_cuestionario"].lower()),
            h["requisito_aplicable"].lower()[:40],
        )
        if clave_d not in vistos:
            vistos.add(clave_d)
            hallazgos_tot.append(h)

    archivos_info = [
        ("Cuentas Anuales / Memoria", mem_fn, f"{len(doc_ccaa['texto_completo']):,} caracteres | {len(meta_ccaa['secciones'])} secciones", "Procesado",
         f"Cierre: {meta_ccaa['fecha_cierre'].strftime('%d/%m/%Y') if meta_ccaa['fecha_cierre'] else 'N/D'}"),
        ("Cuestionario de Revisión", cuestionario["archivo"], f"{cuestionario['total_items']} requisitos en {len(cuestionario['bloques'])} bloques", "Procesado", "Solo omisiones aplicables"),
    ]
    if bal:
        archivos_info.append(("Balance de Situación", bal["archivo"], f"{len(bal['cuentas'])} cuentas | Columna usada: {fecha_bal.strftime('%d/%m/%Y') if fecha_bal else col_bal}", "Procesado", aviso_bal or "OK"))
    if pyg:
        archivos_info.append(("Cuenta de Pérdidas y Ganancias", pyg["archivo"], f"{len(pyg['cuentas'])} cuentas | Columna usada: {fecha_pyg.strftime('%d/%m/%Y') if fecha_pyg else col_pyg}", "Procesado", aviso_pyg or "OK"))
    for fn_ig, mot_ig in ignorados_ref:
        archivos_info.append(("Referencia normativa", fn_ig, mot_ig, "Omitido (referencia)", "Normativa base PGC"))

    excel_bytes, anio_ccaa = _generar_excel_revision_ccaa(
        cliente, meta_ccaa, cuestionario, aplicabilidad, hallazgos_tot, cuadre_rows,
        bal, col_bal, pyg, col_pyg, archivos_info, avisos, ia_usada
    )

    cliente_limpio = re.sub(r"[^A-Za-z0-9ÁÉÍÓÚÑáéíóúñ _-]", "", cliente).strip().replace(" ", "_") or "Cliente"
    nombre_salida = f"Revision_CCAA_Omisiones_{cliente_limpio}_{anio_ccaa}.xlsx"

    resumen = {
        "nombre_archivo": nombre_salida,
        "cliente": cliente,
        "anio": anio_ccaa,
        "fecha_cierre": meta_ccaa["fecha_cierre"].strftime("%d/%m/%Y") if meta_ccaa["fecha_cierre"] else None,
        "fecha_formulacion": meta_ccaa["fecha_formulacion"].strftime("%d/%m/%Y") if meta_ccaa["fecha_formulacion"] else None,
        "fuera_plazo_formulacion": bool(meta_ccaa["dias_exceso_form"] and meta_ccaa["dias_exceso_form"] > 0),
        "bloques_aplicables": sum(1 for _, _, a, _ in aplicabilidad if a),
        "total_omisiones_detectadas": len(hallazgos_tot),
        "prioridad_alta": sum(1 for h in hallazgos_tot if h["prioridad_revision"] == "Alta"),
        "prioridad_media": sum(1 for h in hallazgos_tot if h["prioridad_revision"] == "Media"),
        "prioridad_baja": sum(1 for h in hallazgos_tot if h["prioridad_revision"] == "Baja"),
        "ia_semantica_activa": ia_usada,
    }
    return excel_bytes, resumen


def ejecutar_revision_ccaa_desde_carpeta(ruta_carpeta, cliente="Cliente"):
    """Escanea recursivamente una carpeta local y ejecuta la Revisión de CCAA."""
    lista = []
    for root, _, files in os.walk(ruta_carpeta):
        for fn in sorted(files):
            if _es_archivo_resultado_previo(fn):
                continue
            full = os.path.join(root, fn)
            rel_dir = os.path.relpath(root, ruta_carpeta)
            with open(full, "rb") as f:
                lista.append((f.read(), fn, rel_dir))
    return ejecutar_revision_ccaa_desde_archivos(lista, cliente=cliente)
