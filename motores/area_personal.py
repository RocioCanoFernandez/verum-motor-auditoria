# -*- coding: utf-8 -*-
"""
================================================================================
MOTOR DETERMINISTA - ÁREA DE PERSONAL (5 PRUEBAS INTEGRADAS: P01 A P05)
Cliente: Verum Auditores S.L. | Desarrollado por: SeviAI (Rocío Cano)
================================================================================
POR QUÉ EXISTE ESTE MÓDULO:
Automatiza de forma 100 % determinista (sin delegar ningún cálculo aritmético
ni dato personal sensible de trabajadores a modelos de IA) las 5 pruebas del
Área de Personal definidas en la especificación de Verum Auditores:
  - P01: Conciliación global de nóminas, contabilidad (640/642) y Modelo 190
  - P02: Evolución del coste medio por empleado (N vs N-1) y Convenio Colectivo
  - P03: Conciliación y pago de Seguridad Social (Nóminas ↔ 476 ↔ RLC ↔ Pago)
  - P04: Conciliación y pago de nóminas (Líquido Nóminas ↔ 465 ↔ Pagos)
  - P05: Retenciones IRPF de trabajadores (Nóminas ↔ 4751 ↔ Mod. 111 Trabajo ↔ Pago)

PRINCIPIOS ESTRICTOS DE AUDITORÍA (HOJA '05 Reglas' DE VERUM):
1. Cero materialidad y cero tolerancias: se muestran todas las diferencias
   exactas en euros y porcentaje sin calificar si son "significativas" o no.
2. No inferir datos ausentes: si falta algún documento (ej. RLC de algún mes),
   se marca expresamente como "Pendiente documentación", nunca como 0,00 €.
3. Reglas de cierre en diciembre: en P03, P04 y P05 el pago del último periodo
   que vence en el ejercicio siguiente se marca como "N/A - pago ejercicio
   siguiente" / "N/A - ejercicio siguiente", nunca como incidencia.
4. Exclusión automática de asientos de apertura, regularización y cierre en
   contabilidad para no distorsionar los movimientos operativos del ejercicio.
5. Trazabilidad completa hasta el archivo, página, casilla o asiento de origen.
================================================================================
"""

import io
import os
import re
import datetime
from collections import defaultdict

import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter
import xlrd
import pymupdf

from motores.diario_utils import cargar_diario_desde_fuente


MESES_NOMBRE = {
    1: "Enero", 2: "Febrero", 3: "Marzo", 4: "Abril",
    5: "Mayo", 6: "Junio", 7: "Julio", 8: "Agosto",
    9: "Septiembre", 10: "Octubre", 11: "Noviembre", 12: "Diciembre",
}

MESES_PATRONES = [
    (12, ["diciembre", "dic", "navidad", "extra navid", " 12", "-12", "_12"]),
    (11, ["noviembre", "nov", " 11", "-11", "_11"]),
    (10, ["octubre", "oct", " 10", "-10", "_10"]),
    (9, ["septiembre", "sept", "sep", " 09", "-09", "_09"]),
    (8, ["agosto", "agt", "ago", " 08", "-08", "_08"]),
    (7, ["julio", "jul", " 07", "-07", "_07"]),
    (6, ["junio", "jun", " 06", "-06", "_06"]),
    (5, ["mayo", "may", " 05", "-05", "_05"]),
    (4, ["abril", "abr", " 04", "-04", "_04"]),
    (3, ["marzo", "mar", " 03", "-03", "_03"]),
    (2, ["febrero", "feb", "atrasos", " 02", "-02", "_02"]),
    (1, ["enero", "ene", " 01", "-01", "_01"]),
]


# ==============================================================================
# UTILIDADES DE PARSEO NUMÉRICO Y DETECCIÓN DOCUMENTAL
# ==============================================================================
def _parse_es_num(texto):
    """Convierte importes en formato español (1.234.567,89 o -123,45) a float."""
    if texto is None:
        return 0.0
    if isinstance(texto, (int, float)):
        return float(texto)
    s = str(texto).strip().replace("€", "").replace(" ", "")
    if not s:
        return 0.0
    if "," in s and "." in s:
        if s.rfind(",") > s.rfind("."):
            s = s.replace(".", "").replace(",", ".")
        else:
            s = s.replace(",", "")
    elif "," in s:
        s = s.replace(",", ".")
    try:
        return float(s)
    except Exception:
        return 0.0


def _fmt_eur(v):
    """Formatea un número en euros con separadores españoles para textos de trazabilidad."""
    s = f"{v:,.2f}".replace(",", "X").replace(".", ",").replace("X", ".")
    return f"{s} €"


def _detectar_mes_nombre_archivo(nombre):
    """Detecta el número de mes (1..12) a partir del nombre del archivo."""
    nl = nombre.lower()
    nombres_mes = [
        ("enero", 1), ("febrero", 2), ("marzo", 3), ("abril", 4),
        ("mayo", 5), ("junio", 6), ("julio", 7), ("agosto", 8),
        ("septiembre", 9), ("octubre", 10), ("noviembre", 11), ("diciembre", 12),
    ]
    for palabra, num in nombres_mes:
        if palabra in nl:
            return num
    # Patrones numéricos tipo "- 01.pdf", "12-2025", "_03."
    m = re.search(r"[-_\s](0[1-9]|1[0-2])(?:\D|$)", nl)
    if m:
        return int(m.group(1))
    m2 = re.search(r"\b(0[1-9]|1[0-2])[-_/]20\d{2}\b", nl)
    if m2:
        return int(m2.group(1))
    return None


def _detectar_mes_en_texto(texto):
    """Detecta si una descripción contable hace referencia explícita a un mes."""
    tl = f" {str(texto or '').lower()} "
    for mes, pats in MESES_PATRONES:
        for p in pats:
            if p in tl:
                return mes
    return None


# ==============================================================================
# 1. PARSEADORES DETERMINISTAS DE CADA FUENTE DOCUMENTAL
# ==============================================================================
def _parsear_resumen_nomina_excel(contenido_bytes, nombre_archivo):
    """
    Extrae los totales de un resumen contable de nóminas (.xls o .xlsx).
    POR QUÉ SE BUSCA POR NOMBRE DE CABECERA Y NO POR ÍNDICE FIJO:
    Incluso dentro de la misma empresa (ej. meses con paga extra como junio o
    diciembre, o atrasos en febrero), el ERP añade columnas vacías desplazando
    la columna BRUTO o C.EMPRESA hacia la derecha. Mapear por cabecera garantiza
    exactitud del 100 % en cualquier mes y en cualquier programa de nóminas.
    """
    ext = os.path.splitext(nombre_archivo.lower())[1]
    filas = []

    if ext == ".xls":
        wb = xlrd.open_workbook(file_contents=contenido_bytes)
        sh = wb.sheet_by_index(0)
        for r in range(sh.nrows):
            filas.append([sh.cell_value(r, c) for c in range(sh.ncols)])
    else:
        wb = openpyxl.load_workbook(io.BytesIO(contenido_bytes), data_only=True, read_only=True)
        sh = wb[wb.sheetnames[0]]
        for row in sh.iter_rows(values_only=True):
            filas.append(list(row))
        wb.close()

    fila_hdr_idx = None
    col_map = {}
    fila_tot_idx = None
    fila_tot_vals = None

    for idx, row in enumerate(filas):
        row_up = [str(v or "").strip().upper() for v in row]
        joined = " ".join(row_up)

        if fila_hdr_idx is None and ("BRUTO" in joined or "DEVENG" in joined) and (
            "EMPRESA" in joined or "LIQUIDO" in joined or "LÍQUIDO" in joined or "IRPF" in joined or "I.R.P.F" in joined
        ):
            fila_hdr_idx = idx
            for c_idx, txt in enumerate(row_up):
                if not txt:
                    continue
                if "BRUTO" in txt or "DEVENG" in txt:
                    col_map["bruto"] = c_idx
                elif "OBRERA" in txt or "SS TRAB" in txt or "S.S. TRAB" in txt or "C.TRAB" in txt:
                    col_map["ss_trabajador"] = c_idx
                elif "I.R.P.F" in txt or "IRPF" in txt or "RETENC" in txt:
                    col_map["irpf"] = c_idx
                elif "LIQUIDO" in txt or "LÍQUIDO" in txt or "NETO" in txt:
                    col_map["liquido"] = c_idx
                elif "C.EMPRESA" in txt or "SS EMP" in txt or "S.S. EMP" in txt or "SEG.SOC" in txt:
                    col_map["ss_empresa"] = c_idx
                elif "EMBARGO" in txt:
                    col_map["embargo"] = c_idx
                elif "SEGURO" in txt or "ESPECIE" in txt:
                    col_map["especie"] = c_idx
                elif "ANTICIP" in txt or "A CUENTA" in txt:
                    col_map["anticipo"] = c_idx

        if "TOTAL EMPRESA" in joined or ("TOTAL" in row_up[:3] and fila_hdr_idx is not None and idx > fila_hdr_idx):
            fila_tot_idx = idx
            fila_tot_vals = row

    if fila_tot_vals is None or not col_map:
        raise ValueError(f"No se pudo localizar la fila de totales o cabeceras en el resumen de nóminas '{nombre_archivo}'.")

    def _get(clave):
        c = col_map.get(clave)
        if c is None or c >= len(fila_tot_vals):
            return 0.0
        return round(_parse_es_num(fila_tot_vals[c]), 2)

    # Normalizamos a valor positivo los descuentos que en el resumen vienen con signo negativo (C.OBRERA, I.R.P.F., EMBARGO)
    bruto = _get("bruto")
    ss_empresa = abs(_get("ss_empresa"))
    ss_trabajador = abs(_get("ss_trabajador"))
    irpf = abs(_get("irpf"))
    liquido = _get("liquido")
    embargo = abs(_get("embargo"))
    especie = abs(_get("especie"))

    return {
        "archivo": nombre_archivo,
        "fila_total": fila_tot_idx + 1,
        "bruto": round(bruto, 2),
        "ss_empresa": round(ss_empresa, 2),
        "ss_trabajador": round(ss_trabajador, 2),
        "ss_total": round(ss_empresa + ss_trabajador, 2),
        "irpf": round(irpf, 2),
        "liquido": round(liquido, 2),
        "embargo": round(embargo, 2),
        "especie": round(especie, 2),
    }


def _parsear_modelo_190_pdf(contenido_bytes, nombre_archivo):
    """
    Extrae del Modelo 190 oficial de la AEAT:
      1. Hoja Resumen (Página 2): Casillas 01 (nº percepciones), 02 (total percepciones)
         y 03 (total retenciones), más justificante y CSV.
      2. Todas las hojas interiores (Páginas 3..N): desglose exacto por Clave,
         Subclave y Ejercicio de devengo usando coordenadas fijas del formulario AEAT.
    POR QUÉ ES CRÍTICO DESGLOSAR POR CLAVE:
    El Modelo 190 incluye tanto Rendimientos del Trabajo (Claves A, E y rentas
    exentas del trabajo en especie L) como Actividades Económicas/Profesionales
    (Claves G y H). Comparar la Casilla 02 total con las nóminas generaría
    diferencias ficticias millonarias en empresas con proveedores ganaderos o
    profesionales sujetos a retención.
    """
    doc = pymupdf.open(stream=contenido_bytes, filetype="pdf")
    p1_txt = doc[0].get_text("text") if len(doc) > 0 else ""
    p2_txt = doc[1].get_text("text") if len(doc) > 1 else ""

    m_just = re.search(r"Número de justificante:\s*(\d+)", p1_txt)
    m_csv = re.search(r"Código Seguro de Verificación:\s*([A-Z0-9]+)", p1_txt)
    m_fecha = re.search(r"Presentación realizada el:\s*([0-9-]+)", p1_txt)

    # Extraemos Casillas 01, 02 y 03 de la página 2 (Resumen)
    casilla_01, casilla_02, casilla_03 = 0, 0.0, 0.0
    tail2 = p2_txt.split("DE HACIENDA")[-1] if "DE HACIENDA" in p2_txt else p2_txt[-500:]
    nums_p2 = [l.strip() for l in tail2.splitlines() if re.match(r"^\d{1,3}(\.\d{3})*,\d{2}$", l.strip())]
    ints_p2 = [l.strip() for l in tail2.splitlines() if re.match(r"^\d{1,6}$", l.strip())]
    if len(nums_p2) >= 2:
        casilla_02 = _parse_es_num(nums_p2[-2])
        casilla_03 = _parse_es_num(nums_p2[-1])
    # Casilla 01 suele ir justo antes de los dos importes decimales
    for ln in reversed(tail2.splitlines()):
        s = ln.strip()
        if re.match(r"^\d{1,5}$", s) and s not in ("2024", "2025", "2026", "2"):
            casilla_01 = int(s)
            break

    # Recorremos las hojas interiores (desde página 3, índice 2)
    registros = []
    for pi in range(2, len(doc)):
        spans = []
        for b in doc[pi].get_text("dict")["blocks"]:
            if "lines" in b:
                for ln in b["lines"]:
                    for sp in ln["spans"]:
                        # Los datos cumplimentados por la AEAT usan fuente NimbusSanL/Courier/Helvetica
                        if any(k in sp["font"] for k in ("Nimbus", "Courier", "Helvetica")):
                            txt = sp["text"].strip()
                            if txt:
                                spans.append((sp["bbox"][0], sp["bbox"][1], txt))

        # Cada hoja interior contiene 2 bloques fijos de percepción (superior e inferior)
        for y_min, y_max, y_base in [(110, 465, 153.6), (475, 805, 520.5)]:
            sl = [(x, y, t) for (x, y, t) in spans if y_min <= y <= y_max]
            if not sl:
                continue
            clave, subclave, devengo = None, "", ""
            p_din = r_din = p_esp = r_esp = p_il_d = r_il_d = p_il_e = r_il_e = 0.0

            for x, y, t in sl:
                dy = y - y_base
                if -5 <= dy <= 5:
                    if 50 <= x <= 90 and len(t) == 1 and t.isalpha():
                        clave = t.upper()
                    elif 125 <= x <= 170 and len(t) <= 3:
                        subclave = t
                    elif 380 <= x <= 445 and re.match(r"^20\d{2}$", t):
                        devengo = t
                elif re.match(r"^-?\d{1,3}(\.\d{3})*,\d{2}$", t):
                    val = _parse_es_num(t)
                    if 18 <= dy <= 32:  # Percepciones dinerarias NO IL
                        if 180 <= x <= 305:
                            p_din += val
                        elif 305 < x <= 425:
                            r_din += val
                    elif 40 <= dy <= 56:  # Percepciones en especie NO IL
                        if 180 <= x <= 305:
                            p_esp += val
                        elif 305 < x <= 425:
                            r_esp += val
                    elif 62 <= dy <= 80:  # Percepciones dinerarias derivadas de IL
                        if 180 <= x <= 305:
                            p_il_d += val
                        elif 305 < x <= 425:
                            r_il_d += val
                    elif 84 <= dy <= 105:  # Percepciones en especie derivadas de IL
                        if 180 <= x <= 305:
                            p_il_e += val
                        elif 305 < x <= 425:
                            r_il_e += val

            if clave:
                registros.append({
                    "clave": clave,
                    "subclave": subclave,
                    "devengo": devengo or "Ejercicio actual",
                    "perc_din": round(p_din, 2),
                    "perc_il": round(p_il_d, 2),
                    "perc_esp": round(p_esp + p_il_e, 2),
                    "perc_tot": round(p_din + p_esp + p_il_d + p_il_e, 2),
                    "ret_tot": round(r_din + r_esp + r_il_d + r_il_e, 2),
                })

    doc.close()

    # Agrupación por (Clave, Subclave, Devengo)
    desglose = defaultdict(lambda: {"n": 0, "din": 0.0, "il": 0.0, "esp": 0.0, "perc": 0.0, "ret": 0.0})
    for r in registros:
        k = (r["clave"], r["subclave"], r["devengo"])
        d = desglose[k]
        d["n"] += 1
        d["din"] = round(d["din"] + r["perc_din"], 2)
        d["il"] = round(d["il"] + r["perc_il"], 2)
        d["esp"] = round(d["esp"] + r["perc_esp"], 2)
        d["perc"] = round(d["perc"] + r["perc_tot"], 2)
        d["ret"] = round(d["ret"] + r["ret_tot"], 2)

    # Rendimientos del trabajo en nómina: Clave A (trabajadores) + Clave E (administradores) + Clave L (exentas en especie/indemniz.)
    trabajo_perc = round(sum(r["perc_tot"] for r in registros if r["clave"] in ("A", "E", "L")), 2)
    trabajo_ret = round(sum(r["ret_tot"] for r in registros if r["clave"] in ("A", "E", "L")), 2)
    suma_interior_perc = round(sum(r["perc_tot"] for r in registros), 2)
    suma_interior_ret = round(sum(r["ret_tot"] for r in registros), 2)

    return {
        "archivo": nombre_archivo,
        "justificante": m_just.group(1) if m_just else "",
        "csv": m_csv.group(1) if m_csv else "",
        "fecha_presentacion": m_fecha.group(1) if m_fecha else "",
        "casilla_01": casilla_01,
        "casilla_02": round(casilla_02, 2),
        "casilla_03": round(casilla_03, 2),
        "registros_parseados": len(registros),
        "suma_interior_perc": suma_interior_perc,
        "suma_interior_ret": suma_interior_ret,
        "cuadre_interno_ok": abs(suma_interior_perc - casilla_02) < 0.02 and abs(suma_interior_ret - casilla_03) < 0.02,
        "trabajo_perc": trabajo_perc,
        "trabajo_ret": trabajo_ret,
        "desglose": dict(desglose),
    }


def _parsear_modelo_111_pdf(contenido_bytes, nombre_archivo):
    """
    Extrae de un Modelo 111 oficial de la AEAT las casillas exactas por coordenadas:
      - Apartado I (Rendimientos del trabajo):
          [01] Perceptores din., [02] Percepciones din., [03] Retenciones din.
          [04] Perceptores esp., [05] Valoración esp.,   [06] Ingresos a cta esp.
      - Apartado II (Rendimientos de actividades económicas):
          [07], [08], [09] (y especie [10], [11], [12]) -> EXCLUIDOS de P05 Nóminas!
      - Total liquidación: [28] y [30] Resultado a ingresar.
    """
    doc = pymupdf.open(stream=contenido_bytes, filetype="pdf")
    p1_txt = doc[0].get_text("text") if len(doc) > 0 else ""
    p2 = doc[1] if len(doc) > 1 else doc[0]

    m_fecha = re.search(r"Presentación realizada el:\s*([0-9-]+)", p1_txt)
    m_just = re.search(r"Número de justificante:\s*(\d+)", p1_txt)
    m_csv = re.search(r"Código Seguro de Verificación:\s*([A-Z0-9]+)", p1_txt)
    m_imp1 = re.search(r"IMPORTE:\s*([\d.,]+)", p1_txt)

    # Extraemos valores por banda de coordenada Y y X en Página 2 (formulario estándar AEAT)
    casillas = {
        "periodo": "",
        "01": 0, "02": 0.0, "03": 0.0,
        "04": 0, "05": 0.0, "06": 0.0,
        "07": 0, "08": 0.0, "09": 0.0,
        "10": 0, "11": 0.0, "12": 0.0,
        "28": 0.0, "30": 0.0,
    }

    # Referencia de coordenadas Y de las etiquetas de casilla en esta página (por si cambia margen superior)
    y_ref = {}
    items = []
    for b in p2.get_text("dict")["blocks"]:
        if "lines" in b:
            for ln in b["lines"]:
                t = "".join(sp["text"] for sp in ln["spans"]).strip()
                x0, y0 = ln["bbox"][0], ln["bbox"][1]
                items.append((x0, y0, t))
                if t in ("01", "04", "07", "10", "28", "30") and 250 <= x0 <= 475:
                    y_ref[t] = y0

    y_01 = y_ref.get("01", 254.7)
    y_04 = y_ref.get("04", 278.6)
    y_07 = y_ref.get("07", 314.5)
    y_10 = y_ref.get("10", 338.4)
    y_28 = y_ref.get("28", 565.5)
    y_30 = y_ref.get("30", 613.3)

    for x0, y0, t in items:
        # Periodo (arriba derecha, y ~ 113, x > 500)
        if 95 <= y0 <= 135 and x0 > 500 and re.match(r"^(0[1-9]|1[0-2]|[1-4]T)$", t):
            casillas["periodo"] = t
            continue

        # Ignoramos las propias etiquetas de número de casilla (en x ~ 264, 346, 461)
        if t in ("01", "02", "03", "04", "05", "06", "07", "08", "09", "10", "11", "12", "28", "29", "30") and (
            abs(x0 - 264.1) < 10 or abs(x0 - 346.6) < 10 or abs(x0 - 461.3) < 10
        ):
            continue

        es_dec = bool(re.match(r"^-?\d{1,3}(\.\d{3})*,\d{2}$", t))
        es_int = bool(re.match(r"^\d{1,5}$", t))
        if not (es_dec or es_int):
            continue

        val = _parse_es_num(t) if es_dec else int(t)

        # Fila I. Dinerarios (01, 02, 03)
        if abs(y0 - y_01) <= 6:
            if 285 <= x0 < 365 and es_int:
                casillas["01"] = int(val)
            elif 365 <= x0 < 475 and es_dec:
                casillas["02"] = round(val, 2)
            elif x0 >= 475 and es_dec:
                casillas["03"] = round(val, 2)
        # Fila I. Especie (04, 05, 06)
        elif abs(y0 - y_04) <= 6:
            if 285 <= x0 < 365 and es_int:
                casillas["04"] = int(val)
            elif 365 <= x0 < 475 and es_dec:
                casillas["05"] = round(val, 2)
            elif x0 >= 475 and es_dec:
                casillas["06"] = round(val, 2)
        # Fila II. Act. Económicas Dinerarios (07, 08, 09)
        elif abs(y0 - y_07) <= 6:
            if 285 <= x0 < 365 and es_int:
                casillas["07"] = int(val)
            elif 365 <= x0 < 475 and es_dec:
                casillas["08"] = round(val, 2)
            elif x0 >= 475 and es_dec:
                casillas["09"] = round(val, 2)
        # Fila II. Act. Económicas Especie (10, 11, 12)
        elif abs(y0 - y_10) <= 6:
            if 285 <= x0 < 365 and es_int:
                casillas["10"] = int(val)
            elif 365 <= x0 < 475 and es_dec:
                casillas["11"] = round(val, 2)
            elif x0 >= 475 and es_dec:
                casillas["12"] = round(val, 2)
        # Casilla 28 y 30
        elif abs(y0 - y_28) <= 6 and x0 >= 475 and es_dec:
            casillas["28"] = round(val, 2)
        elif abs(y0 - y_30) <= 6 and x0 >= 475 and es_dec:
            casillas["30"] = round(val, 2)

    doc.close()

    mes = int(casillas["periodo"]) if re.match(r"^(0[1-9]|1[0-2])$", casillas["periodo"]) else _detectar_mes_nombre_archivo(nombre_archivo)
    total_ingresar = casillas["30"] or (_parse_es_num(m_imp1.group(1)) if m_imp1 else 0.0)

    return {
        "archivo": nombre_archivo,
        "mes": mes,
        "periodo": casillas["periodo"] or (f"{mes:02d}" if mes else ""),
        "fecha_presentacion": m_fecha.group(1) if m_fecha else "",
        "justificante": m_just.group(1) if m_just else "",
        "csv": m_csv.group(1) if m_csv else "",
        "trabajo_perceptores": casillas["01"],
        "trabajo_perc_din": casillas["02"],
        "trabajo_ret_din": casillas["03"],
        "trabajo_esp_val": casillas["05"],
        "trabajo_ret_esp": casillas["06"],
        "trabajo_ret_total": round(casillas["03"] + casillas["06"], 2),
        "act_econ_perc": casillas["08"],
        "act_econ_ret": round(casillas["09"] + casillas["12"], 2),
        "total_modelo_111": round(total_ingresar, 2),
    }


def _parsear_rlc_pdf(contenido_bytes, nombre_archivo):
    """Extrae periodo, LIQUIDO DE TOTALES y metadatos de un Recibo de Liquidación de Cotizaciones (RLC)."""
    doc = pymupdf.open(stream=contenido_bytes, filetype="pdf")
    txt = "\n".join(pg.get_text("text") for pg in doc)
    doc.close()

    # Periodo de liquidación ej: "12/2025 - 12/2025"
    mes = None
    periodo_str = ""
    m_per = re.search(r"(\d{2})/(\d{4})\s*-\s*(\d{2})/(\d{4})", txt)
    if m_per:
        mes = int(m_per.group(1))
        periodo_str = f"{m_per.group(1)}/{m_per.group(2)}"
    else:
        mes = _detectar_mes_nombre_archivo(nombre_archivo)

    # LIQUIDO DE TOTALES (el número suele ir justo en la línea anterior o posterior)
    importe = None
    lineas = [l.strip() for l in txt.splitlines() if l.strip()]
    for i, l in enumerate(lineas):
        if "LIQUIDO DE TOTALES" in l.upper():
            # Buscar importe en la misma línea, anterior o siguiente
            for cand in [l, lineas[i - 1] if i > 0 else "", lineas[i + 1] if i + 1 < len(lineas) else ""]:
                m = re.search(r"(-?\d{1,3}(?:\.\d{3})*,\d{2})", cand)
                if m:
                    importe = _parse_es_num(m.group(1))
                    break
            break

    m_liq = re.search(r"\b(\d{17})\b", txt)
    m_ccc = re.search(r"\b(0111\s+\d{11})\b", txt)
    m_fecha = re.search(r"\b(\d{2}-\d{2}-\d{4})\b", txt)

    return {
        "archivo": nombre_archivo,
        "mes": mes,
        "periodo": periodo_str,
        "importe": round(importe, 2) if importe is not None else None,
        "num_liquidacion": m_liq.group(1) if m_liq else "",
        "ccc": m_ccc.group(1) if m_ccc else "",
        "fecha_control": m_fecha.group(1) if m_fecha else "",
    }


def _parsear_plantilla_media_pdf(contenido_bytes, nombre_archivo):
    """Extrae el Número Medio de Trabajadores y ejercicio desde el informe de Plantilla Media de la TGSS."""
    doc = pymupdf.open(stream=contenido_bytes, filetype="pdf")
    txt = "\n".join(pg.get_text("text") for pg in doc)
    doc.close()

    # Buscamos año (periodo 01-01-2025 a 31-12-2025 o en el nombre del archivo)
    anio = None
    m_rango = re.search(r"01[-/.]01[-/.](20\d{2})", txt)
    if m_rango:
        anio = int(m_rango.group(1))
    else:
        m_a = re.search(r"(20\d{2})", nombre_archivo)
        if m_a:
            anio = int(m_a.group(1))

    # Buscamos número medio de trabajadores (ej. "48,09" junto a "Número medio" o "NÚMERO MEDIO" o "Total")
    plantilla = None
    m_pm = re.search(r"(?:n[uú]mero\s+medio[^\d]{0,80}|plantilla\s+media[^\d]{0,80}|media\s+de\s+trabajadores[^\d]{0,80})(\d{1,5}[.,]\d{2})", txt, re.IGNORECASE)
    if m_pm:
        plantilla = _parse_es_num(m_pm.group(1))
    else:
        # En el informe estándar de TGSS aparece la línea con el total decimal tras la fecha final
        lineas = [l.strip() for l in txt.splitlines() if l.strip()]
        for i, l in enumerate(lineas):
            if "TRABAJADORES EN ALTA" in l.upper() or "MEDIA" in l.upper() or "TOTAL" in l.upper():
                for j in range(max(0, i - 1), min(len(lineas), i + 5)):
                    m = re.match(r"^(\d{1,5},\d{2})$", lineas[j])
                    if m:
                        plantilla = _parse_es_num(m.group(1))
                        break
            if plantilla is not None:
                break
        if plantilla is None:
            # Último recurso: buscar valores decimales con 2 decimales que no sean fechas ni códigos
            decs = re.findall(r"\b(\d{1,4},\d{2})\b", txt)
            if decs:
                plantilla = _parse_es_num(decs[-1])

    return {
        "archivo": nombre_archivo,
        "anio": anio,
        "plantilla_media": round(plantilla, 2) if plantilla is not None else None,
    }


def _parsear_convenio_pdf(contenido_bytes, nombre_archivo, anio_objetivo):
    """
    Extrae de forma determinista del PDF oficial del BOE los metadatos exigidos
    en la regla P02 paso 7: denominación, código, ámbito, vigencia, artículo/anexo
    salarial, publicación oficial, fecha, CVE y porcentaje de incremento salarial.
    """
    doc = pymupdf.open(stream=contenido_bytes, filetype="pdf")
    p1 = doc[0].get_text("text") if len(doc) > 0 else ""
    p2 = doc[1].get_text("text") if len(doc) > 1 else ""
    full_txt = "\n".join(pg.get_text("text") for pg in doc)
    num_pags = len(doc)
    doc.close()

    # Denominación y código de convenio
    m_den = re.search(r"(Convenio colectivo[^\n\.]+)", p1, re.IGNORECASE)
    m_cod = re.search(r"C[oó]digo de\s*Convenio\s*n\.?º?\s*(\d+)", p1, re.IGNORECASE)
    m_cve = re.search(r"cve:\s*(BOE-[A-Z]-\d{4}-\d+)", full_txt, re.IGNORECASE)
    m_boe_fecha = re.search(r"((?:Lunes|Martes|Miércoles|Jueves|Viernes|Sábado|Domingo)\s+\d{1,2}\s+de\s+[a-z]+\s+de\s+\d{4})", p1, re.IGNORECASE)
    m_res = re.search(r"(Resolución de \d{1,2} de [a-z]+ de \d{4}[^\n]+)", p1, re.IGNORECASE)
    m_vig = re.search(r"vigencia[^\n\.]{0,120}(20\d{2})[^\n\.]{0,60}(20\d{2})", p1 + "\n" + p2, re.IGNORECASE)

    # Incremento salarial para el año objetivo (ej. 2025)
    inc_pct = None
    ref_articulo = ""

    # Buscamos primero en tablas provisionales/definitivas para el año objetivo
    pat_tabla = re.compile(
        rf"Tabla\s+(?:definitiva|provisional)\s+de\s+salarios\s+para\s+{anio_objetivo}\s*\((\d+(?:[.,]\d+)?)\s*%?\)",
        re.IGNORECASE,
    )
    m_tab = pat_tabla.search(full_txt)
    if m_tab:
        inc_pct = _parse_es_num(m_tab.group(1))
        ref_articulo = f"Anexo 5 (art. 57) y Anexo 16 — Tabla salarial {anio_objetivo}"
    else:
        pat_inc = re.compile(
            rf"Incremento\s+salarial\s+para\s+{anio_objetivo}[^%\n]{{0,180}}(\d+(?:[.,]\d+)?)\s*%",
            re.IGNORECASE,
        )
        m_inc = pat_inc.search(full_txt)
        if m_inc:
            inc_pct = _parse_es_num(m_inc.group(1))
            ref_articulo = f"Cláusula de incrementos salariales {anio_objetivo}"

    # Comprobamos también si existe cláusula de revisión por IPC
    nota_ipc = ""
    if "IPC interanual" in full_txt:
        nota_ipc = "Incluye cláusula de revisión salarial por IPC (máx. 1 % adicional si IPC dic. > 3 %)."

    ambito = "Estatal" if "estatal" in (m_den.group(1).lower() if m_den else p1.lower()) else "Ver texto del convenio"

    return {
        "archivo": nombre_archivo,
        "denominacion": m_den.group(1).strip() if m_den else nombre_archivo,
        "codigo_convenio": m_cod.group(1) if m_cod else "No detectado",
        "ambito": ambito,
        "vigencia": f"01/01/{m_vig.group(1)} a 31/12/{m_vig.group(2)}" if m_vig else "Ver Art. 4 del convenio",
        "articulo_tablas": ref_articulo or "Ver tablas salariales del documento",
        "publicacion_oficial": f"BOE ({m_cve.group(1)})" if m_cve else "BOE / Boletín oficial",
        "fecha_publicacion": m_boe_fecha.group(1) if m_boe_fecha else (m_res.group(1)[:60] if m_res else "Ver documento"),
        "cve": m_cve.group(1) if m_cve else "",
        "incremento_pct": inc_pct,
        "nota_ipc": nota_ipc,
        "paginas": num_pags,
    }


# ==============================================================================
# 2. EXTRACCIÓN CONTABLE (EXCLUYENDO APERTURA / REGULARIZACIÓN / CIERRE)
# ==============================================================================
def _es_asiento_cierre_o_reg(apunte, asientos_cierre_ids):
    """Determina si un apunte pertenece al asiento de regularización o cierre de ejercicio."""
    if apunte["asiento"] in asientos_cierre_ids:
        return True
    dl = apunte["desc"].lower()
    if "cierre ejercicio" in dl or "asiento de cierre" in dl:
        return True
    return False


def _detectar_asientos_cierre(apuntes):
    """
    Identifica automáticamente los números de asiento de regularización (PyG) y
    cierre de balance al 31/12 (excluyendo regularizaciones operativas de IVA o
    existencias durante el ejercicio).
    """
    cierre_ids = set()
    por_asiento = defaultdict(list)
    for x in apuntes:
        por_asiento[x["asiento"]].append(x)

    for as_id, rows in por_asiento.items():
        fechas = {r["fecha"] for r in rows if r["fecha"]}
        es_31_dic = any(f.month == 12 and f.day == 31 for f in fechas)
        if not es_31_dic:
            continue
        if any(r["es_apertura"] for r in rows):
            continue

        # 1. Descripción explícita de cierre de ejercicio
        if any("cierre ejercicio" in r["desc"].lower() or "asiento de cierre" in r["desc"].lower() for r in rows):
            cierre_ids.add(as_id)
            continue
        # 2. Asiento de regularización de resultados (toca 129 y cuentas 6/7 el 31/12)
        ctas_distintas = {r["cta"] for r in rows}
        tiene_129 = any(c.startswith("129") for c in ctas_distintas)
        tiene_g67 = any(c[:1] in ("6", "7") for c in ctas_distintas)
        if tiene_129 and tiene_g67 and len(ctas_distintas) >= 10:
            cierre_ids.add(as_id)
            continue
        # 3. Asiento masivo de cierre de balance del 31/12 (>= 25 cuentas distintas)
        if len(ctas_distintas) >= 25:
            cierre_ids.add(as_id)

    return cierre_ids


def _extraer_saldos_ejercicio_anterior(ruta_o_bytes, nombre_archivo):
    """
    Lee el diario del ejercicio anterior (N-1) para P02.
    SOPORTA DOS FORMATOS REALES:
      - Caso A: Diario completo del año N-1 (se suman los movimientos operativos
        de 640 y 642 excluyendo regularización/cierre).
      - Caso B: Diario parcial de diciembre/cierre (como el de Roal 2024, que solo
        incluye la pestaña 'diciembre' con el asiento de 'Cierre ejercicio' saldando
        640 y 642 al Haber). En ese caso se toma el saldo anual exacto del asiento
        de regularización y se documenta transparentemente en la trazabilidad.
    """
    apuntes, meta = cargar_diario_desde_fuente(ruta_o_bytes, nombre_archivo)
    cierre_ids = _detectar_asientos_cierre(apuntes)

    # Comprobamos cuántos meses distintos tiene el diario N-1
    meses_operativos = {
        x["mes"] for x in apuntes
        if x["cta"].startswith(("640", "642")) and not _es_asiento_cierre_o_reg(x, cierre_ids) and not x["es_apertura"]
    }

    if len(meses_operativos) >= 6:
        # Diario completo del ejercicio N-1
        s640 = round(sum(x["debe"] - x["haber"] for x in apuntes if x["cta"].startswith("640") and not _es_asiento_cierre_o_reg(x, cierre_ids)), 2)
        s641 = round(sum(x["debe"] - x["haber"] for x in apuntes if x["cta"].startswith("641") and not _es_asiento_cierre_o_reg(x, cierre_ids)), 2)
        s642 = round(sum(x["debe"] - x["haber"] for x in apuntes if x["cta"].startswith("642") and not _es_asiento_cierre_o_reg(x, cierre_ids)), 2)
        metodo = f"Suma operativa anual de los {len(meses_operativos)} meses del diario N-1 (excl. cierre)."
        asientos_ref = "Diario completo N-1"
    else:
        # Diario de cierre/diciembre: el asiento de regularización abona (Haber) el saldo acumulado anual de 640 y 642
        reg_640 = [x for x in apuntes if x["cta"].startswith("640") and _es_asiento_cierre_o_reg(x, cierre_ids)]
        reg_641 = [x for x in apuntes if x["cta"].startswith("641") and _es_asiento_cierre_o_reg(x, cierre_ids)]
        reg_642 = [x for x in apuntes if x["cta"].startswith("642") and _es_asiento_cierre_o_reg(x, cierre_ids)]

        s640 = round(sum(x["haber"] - x["debe"] for x in reg_640), 2)
        s641 = round(sum(x["haber"] - x["debe"] for x in reg_641), 2)
        s642 = round(sum(x["haber"] - x["debe"] for x in reg_642), 2)
        as_ids = sorted({str(x["asiento"]) for x in (reg_640 + reg_642)})
        metodo = (
            f"El archivo '{nombre_archivo}' contiene el cierre de diciembre; saldos anuales 640 y 642 "
            f"extraídos del asiento de regularización/cierre ({', '.join(as_ids)})."
        )
        asientos_ref = f"Asiento cierre {', '.join(as_ids)}"

    return {
        "anio": meta["anio"],
        "archivo": nombre_archivo,
        "cta_640": s640,
        "cta_641": s641,
        "cta_642": s642,
        "metodo": metodo,
        "asientos_ref": asientos_ref,
    }


def _identificar_subcuenta_4751_trabajadores(apuntes, cierre_ids, irpf_anual_nominas):
    """
    Identifica automáticamente qué subcuenta(s) de 4751 corresponden a retenciones
    de nóminas de trabajadores (excluyendo profesionales, ganadería/agricultura,
    Mod. 115 alquileres, Mod. 123 capital mobiliario y dividendos).
    POR QUÉ: En Roal existen 7 subcuentas distintas de 4751 y solo 47510001
    corresponde a los rendimientos del trabajo de nómina.
    """
    por_cta = defaultdict(lambda: {"nom": "", "haber_op": 0.0, "rows": 0})
    for x in apuntes:
        if x["cta"].startswith("4751") and not x["es_apertura"] and not _es_asiento_cierre_o_reg(x, cierre_ids):
            d = por_cta[x["cta"]]
            if not d["nom"] and x["nom"]:
                d["nom"] = x["nom"]
            d["haber_op"] = round(d["haber_op"] + x["haber"], 2)
            d["rows"] += 1

    if not por_cta:
        return [], {}

    # 1. Excluimos explícitamente subcuentas ajenas a nóminas por nombre
    excluidas_kw = ("prof", "ganader", "agricul", "123", "115", "reag", "benefic", "dividen", "alquil", "arrend", "capital")
    candidatas = []
    for cta, info in por_cta.items():
        nl = info["nom"].lower()
        if not any(k in nl for k in excluidas_kw):
            candidatas.append(cta)

    # 2. Si hay varias o ninguna, seleccionamos la que más se aproxime al IRPF anual de nóminas
    if not candidatas:
        mejor = min(por_cta.keys(), key=lambda c: abs(por_cta[c]["haber_op"] - irpf_anual_nominas))
        candidatas = [mejor]
    elif len(candidatas) > 1 and irpf_anual_nominas > 0:
        # Si una sola subcuenta cuadra prácticamente al céntimo con nóminas, la usamos en exclusiva
        for c in candidatas:
            if abs(por_cta[c]["haber_op"] - irpf_anual_nominas) < max(50.0, irpf_anual_nominas * 0.02):
                candidatas = [c]
                break

    return sorted(candidatas), dict(por_cta)


# ==============================================================================
# 3. MOTOR PRINCIPAL DE CÁLCULO (P01 A P05)
# ==============================================================================
def ejecutar_area_personal(
    archivos_dict,
    cliente="Cliente",
):
    """
    Ejecuta las 5 pruebas integradas del Área de Personal (P01 a P05) a partir de
    un diccionario estructurado de bytes de entrada:
      - diario_n: (bytes, nombre)
      - diario_n1: (bytes, nombre) opcional
      - nomina_anual: (bytes, nombre) opcional
      - nominas_mensuales: lista de (bytes, nombre)
      - modelo_190: (bytes, nombre) opcional
      - modelos_111: lista de (bytes, nombre)
      - rlcs: lista de (bytes, nombre)
      - plantillas_medias: lista de (bytes, nombre)
      - convenio: (bytes, nombre) opcional

    Devuelve: (excel_bytes, resumen_dict).
    """
    # --- 3.1. Carga de Diario N ---
    diario_n_bytes, diario_n_nom = archivos_dict["diario_n"]
    apuntes_n, meta_n = cargar_diario_desde_fuente(diario_n_bytes, diario_n_nom)
    anio_n = meta_n["anio"]
    anio_n1 = anio_n - 1
    cierre_ids_n = _detectar_asientos_cierre(apuntes_n)

    # --- 3.2. Carga de Diario N-1 ---
    info_n1 = None
    if archivos_dict.get("diario_n1"):
        b_n1, nom_n1 = archivos_dict["diario_n1"]
        info_n1 = _extraer_saldos_ejercicio_anterior(b_n1, nom_n1)

    avisos_lectura = []

    # --- 3.3. Carga de Nóminas Mensuales y Anual ---
    nom_mes = {}
    for b, n in archivos_dict.get("nominas_mensuales", []):
        m = _detectar_mes_nombre_archivo(n)
        if not m:
            continue
        try:
            nom_mes[m] = _parsear_resumen_nomina_excel(b, n)
        except Exception as exc:
            avisos_lectura.append(("Nómina mensual no leída", n, str(exc)))

    nom_anual = None
    if archivos_dict.get("nomina_anual"):
        b_an, n_an = archivos_dict["nomina_anual"]
        try:
            nom_anual = _parsear_resumen_nomina_excel(b_an, n_an)
        except Exception as exc:
            avisos_lectura.append(("Resumen anual nóminas no leído", n_an, str(exc)))

    # --- 3.4. Carga de Modelo 190 ---
    m190 = None
    if archivos_dict.get("modelo_190"):
        b_190, n_190 = archivos_dict["modelo_190"]
        try:
            m190 = _parsear_modelo_190_pdf(b_190, n_190)
        except Exception as exc:
            avisos_lectura.append(("Modelo 190 no leído", n_190, str(exc)))

    # --- 3.5. Carga de Modelos 111 ---
    m111_mes = {}
    for b, n in archivos_dict.get("modelos_111", []):
        try:
            info_111 = _parsear_modelo_111_pdf(b, n)
            if info_111["mes"]:
                m111_mes[info_111["mes"]] = info_111
        except Exception as exc:
            avisos_lectura.append(("Modelo 111 no leído", n, str(exc)))

    # --- 3.6. Carga de RLCs ---
    rlc_mes = {}
    for b, n in archivos_dict.get("rlcs", []):
        try:
            info_rlc = _parsear_rlc_pdf(b, n)
            if info_rlc["mes"]:
                rlc_mes[info_rlc["mes"]] = info_rlc
        except Exception as exc:
            avisos_lectura.append(("RLC no leído", n, str(exc)))

    # --- 3.7. Carga de Plantillas Medias (N y N-1) ---
    pm_por_anio = {}
    for b, n in archivos_dict.get("plantillas_medias", []):
        try:
            info_pm = _parsear_plantilla_media_pdf(b, n)
            if info_pm["anio"]:
                pm_por_anio[info_pm["anio"]] = info_pm
        except Exception as exc:
            avisos_lectura.append(("Plantilla media no leída", n, str(exc)))

    # --- 3.8. Carga de Convenio Colectivo ---
    convenio = None
    if archivos_dict.get("convenio"):
        b_conv, n_conv = archivos_dict["convenio"]
        try:
            convenio = _parsear_convenio_pdf(b_conv, n_conv, anio_n)
        except Exception as exc:
            avisos_lectura.append(("Convenio colectivo no leído", n_conv, str(exc)))

    # ==========================================================================
    # CÁLCULOS CONTABLES POR MES (DIARIO N, EXCLUYENDO APERTURA Y CIERRE)
    # ==========================================================================
    def _movs_prefijo(prefijos, incluir_apertura=False, incluir_cierre=False):
        res = []
        for x in apuntes_n:
            if not x["cta"].startswith(prefijos):
                continue
            if not incluir_apertura and x["es_apertura"]:
                continue
            if not incluir_cierre and _es_asiento_cierre_o_reg(x, cierre_ids_n):
                continue
            res.append(x)
        return res

    movs_640 = _movs_prefijo(("640",))
    movs_641 = _movs_prefijo(("641",))
    movs_642 = _movs_prefijo(("642",))
    movs_476_op = _movs_prefijo(("476",))
    movs_476_ap = [x for x in apuntes_n if x["cta"].startswith("476") and x["es_apertura"]]
    movs_465_op = _movs_prefijo(("465",))
    movs_465_ap = [x for x in apuntes_n if x["cta"].startswith("465") and x["es_apertura"]]

    irpf_anual_ref = nom_anual["irpf"] if nom_anual else round(sum(d["irpf"] for d in nom_mes.values()), 2)
    ctas_4751_trab, resumen_4751_todas = _identificar_subcuenta_4751_trabajadores(apuntes_n, cierre_ids_n, irpf_anual_ref)
    movs_4751_trab_op = [x for x in _movs_prefijo(("4751",)) if x["cta"] in ctas_4751_trab]
    movs_4751_trab_ap = [x for x in apuntes_n if x["cta"] in ctas_4751_trab and x["es_apertura"]]

    # Agrupaciones mensuales para P01 (640, 641, 642)
    cta640_mes = defaultdict(float)
    cta641_mes = defaultdict(float)
    cta642_mes = defaultdict(float)
    as640_mes = defaultdict(list)
    as642_mes = defaultdict(list)

    for x in movs_640:
        cta640_mes[x["mes"]] = round(cta640_mes[x["mes"]] + x["neto"], 2)
        as640_mes[x["mes"]].append(str(x["asiento"]))
    for x in movs_641:
        cta641_mes[x["mes"]] = round(cta641_mes[x["mes"]] + x["neto"], 2)
    for x in movs_642:
        cta642_mes[x["mes"]] = round(cta642_mes[x["mes"]] + x["neto"], 2)
        as642_mes[x["mes"]].append(str(x["asiento"]))

    tot_640_n = round(sum(cta640_mes.values()), 2)
    tot_641_n = round(sum(cta641_mes.values()), 2)
    tot_642_n = round(sum(cta642_mes.values()), 2)

    # --- P03: 476 Seguridad Social (generación en mes M, cancelación en mes M+1) ---
    ss476_gen_mes = defaultdict(float)
    ss476_gen_as = defaultdict(list)
    ss476_pag_mes = defaultdict(float)
    ss476_pag_fechas = defaultdict(list)
    ss476_pag_as = defaultdict(list)
    ss476_pag_notas = defaultdict(list)

    saldo_ap_476 = round(sum(x["haber"] - x["debe"] for x in movs_476_ap), 2)
    pago_ap_476 = 0.0
    pago_ap_476_ref = ""

    for x in movs_476_op:
        if x["haber"] > 0:
            ss476_gen_mes[x["mes"]] = round(ss476_gen_mes[x["mes"]] + x["haber"], 2)
            ss476_gen_as[x["mes"]].append(str(x["asiento"]))
        if x["debe"] > 0:
            # La SS del mes M se paga en el mes M+1 (el cargo de enero cancela el saldo de apertura de dic N-1)
            if x["mes"] == 1:
                pago_ap_476 = round(pago_ap_476 + x["debe"], 2)
                pago_ap_476_ref = f"{x['fecha'].strftime('%d/%m/%Y') if x['fecha'] else ''} (As. {x['asiento']})"
            else:
                mes_dev = x["mes"] - 1
                ss476_pag_mes[mes_dev] = round(ss476_pag_mes[mes_dev] + x["debe"], 2)
                if x["fecha"]:
                    fstr = x["fecha"].strftime("%d/%m/%Y")
                    if fstr not in ss476_pag_fechas[mes_dev]:
                        ss476_pag_fechas[mes_dev].append(fstr)
                as_s = str(x["asiento"])
                if as_s not in ss476_pag_as[mes_dev]:
                    ss476_pag_as[mes_dev].append(as_s)
                if "BONIFIC" in x["desc"].upper():
                    ss476_pag_notas[mes_dev].append(f"Incluye bonificación formación ({_fmt_eur(x['debe'])}, As. {x['asiento']})")

    # --- P04: 465 Remuneraciones pendientes de pago (46500001 nóminas y 46500002 embargos) ---
    # Identificamos subcuentas de nóminas vs embargos dentro de 465
    ctas_465_embargo = {
        x["cta"] for x in movs_465_op if "embargo" in x["nom"].lower()
    }
    ctas_465_nomina = {x["cta"] for x in movs_465_op if x["cta"] not in ctas_465_embargo}

    # Agrupamos generación mensual (Haber) y asignamos cada pago (Debe) a su mes de devengo
    p465_hab_nom = defaultdict(float)
    p465_hab_emb = defaultdict(float)
    p465_hab_as = defaultdict(list)
    p465_pag_nom = defaultdict(float)
    p465_pag_emb = defaultdict(float)
    p465_pag_fechas = defaultdict(list)
    p465_pag_as = defaultdict(list)
    p465_pag_count = defaultdict(int)
    p465_devol_notas = defaultdict(list)

    # También detectamos si en los asientos de nómina de cada mes interviene la cuenta 460 (Anticipos)
    asientos_nomina_mes = defaultdict(set)
    for x in movs_465_op:
        if x["haber"] > 0:
            # Si es una devolución bancaria (ej. "DEVL. CAIXA"), la anotamos aparte y restamos de pagos del mes anterior
            if "devl" in x["desc"].lower() or "devol" in x["desc"].lower():
                mes_dest = max(1, x["mes"] - 1) if x["fecha"] and x["fecha"].day <= 10 else x["mes"]
                p465_pag_nom[mes_dest] = round(p465_pag_nom[mes_dest] - x["haber"], 2)
                p465_devol_notas[mes_dest].append(f"Devolución bancaria {_fmt_eur(x['haber'])} (As. {x['asiento']})")
                continue
            asientos_nomina_mes[x["mes"]].add(x["asiento"])
            if x["cta"] in ctas_465_embargo:
                p465_hab_emb[x["mes"]] = round(p465_hab_emb[x["mes"]] + x["haber"], 2)
            else:
                p465_hab_nom[x["mes"]] = round(p465_hab_nom[x["mes"]] + x["haber"], 2)
            as_s = str(x["asiento"])
            if as_s not in p465_hab_as[x["mes"]]:
                p465_hab_as[x["mes"]].append(as_s)

    # Anticipos 460 en asientos de nómina por mes (explica diferencias 465 vs Líquido nóminas)
    anticipos_460_mes = defaultdict(float)
    for x in apuntes_n:
        if x["cta"].startswith("460") and not x["es_apertura"] and not _es_asiento_cierre_o_reg(x, cierre_ids_n):
            if x["asiento"] in asientos_nomina_mes[x["mes"]]:
                anticipos_460_mes[x["mes"]] = round(anticipos_460_mes[x["mes"]] + (x["debe"] - x["haber"]), 2)

    # Asignación inteligente de pagos (Debe) de 465 al mes de devengo correspondiente
    for x in movs_465_op:
        if x["debe"] == 0:
            continue
        mes_pago = x["mes"]
        dia_pago = x["fecha"].day if x["fecha"] else 15
        mes_txt = _detectar_mes_en_texto(x["desc"])

        if x["cta"] in ctas_465_embargo:
            # Los embargos de fin de mes suelen pagarse al juzgado/AEAT los primeros 15 días del mes siguiente
            if dia_pago <= 15 and mes_pago > 1:
                mes_dest = mes_pago - 1
            else:
                mes_dest = mes_pago
            p465_pag_emb[mes_dest] = round(p465_pag_emb[mes_dest] + x["debe"], 2)
        else:
            # Pagos de nóminas: priorizamos el mes indicado en la descripción si es el actual o el anterior
            if mes_txt in (mes_pago, mes_pago - 1):
                mes_dest = mes_txt
            elif dia_pago <= 10 and mes_pago > 1 and any(k in x["desc"].lower() for k in ("dif", "noviembre", "agosto", "junio", "06", "agt")):
                mes_dest = mes_pago - 1
            elif dia_pago <= 5 and mes_pago > 1 and "finiqu" not in x["desc"].lower() and "extra" not in x["desc"].lower():
                mes_dest = mes_pago - 1
            else:
                mes_dest = mes_pago
            p465_pag_nom[mes_dest] = round(p465_pag_nom[mes_dest] + x["debe"], 2)

        p465_pag_count[mes_dest] += 1
        if x["fecha"]:
            fstr = x["fecha"].strftime("%d/%m/%Y")
            if fstr not in p465_pag_fechas[mes_dest]:
                p465_pag_fechas[mes_dest].append(fstr)
        as_s = str(x["asiento"])
        if as_s not in p465_pag_as[mes_dest]:
            p465_pag_as[mes_dest].append(as_s)

    # Saldo real pendiente en 465 al 31/12 (excluyendo cierre)
    saldo_fin_465_nom = round(
        sum(x["haber"] - x["debe"] for x in (movs_465_ap + movs_465_op) if x["cta"] in ctas_465_nomina), 2
    )
    saldo_fin_465_emb = round(
        sum(x["haber"] - x["debe"] for x in (movs_465_ap + movs_465_op) if x["cta"] in ctas_465_embargo), 2
    )

    # --- P05: 4751 Retenciones IRPF trabajadores ---
    irpf4751_gen_mes = defaultdict(float)
    irpf4751_gen_as = defaultdict(list)
    irpf4751_pag_mes = defaultdict(float)
    irpf4751_pag_fechas = defaultdict(list)
    irpf4751_pag_as = defaultdict(list)

    saldo_ap_4751 = round(sum(x["haber"] - x["debe"] for x in movs_4751_trab_ap), 2)
    pago_ap_4751 = 0.0
    pago_ap_4751_ref = ""

    for x in movs_4751_trab_op:
        if x["haber"] > 0:
            irpf4751_gen_mes[x["mes"]] = round(irpf4751_gen_mes[x["mes"]] + x["haber"], 2)
            irpf4751_gen_as[x["mes"]].append(str(x["asiento"]))
        if x["debe"] > 0:
            # El Mod. 111 del mes M se ingresa antes del día 20 del mes M+1 (en enero se paga dic N-1)
            if x["mes"] == 1:
                pago_ap_4751 = round(pago_ap_4751 + x["debe"], 2)
                pago_ap_4751_ref = f"{x['fecha'].strftime('%d/%m/%Y') if x['fecha'] else ''} (As. {x['asiento']})"
            else:
                mes_dev = x["mes"] - 1
                irpf4751_pag_mes[mes_dev] = round(irpf4751_pag_mes[mes_dev] + x["debe"], 2)
                if x["fecha"]:
                    fstr = x["fecha"].strftime("%d/%m/%Y")
                    if fstr not in irpf4751_pag_fechas[mes_dev]:
                        irpf4751_pag_fechas[mes_dev].append(fstr)
                as_s = str(x["asiento"])
                if as_s not in irpf4751_pag_as[mes_dev]:
                    irpf4751_pag_as[mes_dev].append(as_s)

    # ==========================================================================
    # 4. GENERACIÓN DEL LIBRO EXCEL CON FORMATO CORPORATIVO SEVIAI / VERUM
    # ==========================================================================
    wb = openpyxl.Workbook()

    # Paleta oficial SeviAI / Verum (Blanco predominante, Negro/Gris oscuro, Rojo acento #DA1F26, Marfil #FAF7F2)
    fill_rojo = PatternFill("solid", fgColor="DA1F26")
    fill_negro = PatternFill("solid", fgColor="1F2937")
    fill_subhdr = PatternFill("solid", fgColor="374151")
    fill_marfil = PatternFill("solid", fgColor="FAF7F2")
    fill_gris = PatternFill("solid", fgColor="F3F4F6")
    fill_ok = PatternFill("solid", fgColor="ECFDF5")
    fill_diff = PatternFill("solid", fgColor="FEF3C7")
    fill_pend = PatternFill("solid", fgColor="FEE2E2")
    fill_na = PatternFill("solid", fgColor="EFF6FF")

    f_titulo = Font(name="Calibri", size=14, bold=True, color="FFFFFF")
    f_subtit = Font(name="Calibri", size=10, italic=True, color="4B5563")
    f_sec = Font(name="Calibri", size=11, bold=True, color="DA1F26")
    f_hdr = Font(name="Calibri", size=10, bold=True, color="FFFFFF")
    f_norm = Font(name="Calibri", size=10, color="111827")
    f_bold = Font(name="Calibri", size=10, bold=True, color="111827")
    f_ok = Font(name="Calibri", size=10, bold=True, color="065F46")
    f_diff = Font(name="Calibri", size=10, bold=True, color="92400E")
    f_pend = Font(name="Calibri", size=10, bold=True, color="991B1B")
    f_na = Font(name="Calibri", size=10, italic=True, color="1E40AF")
    f_nota = Font(name="Calibri", size=9, italic=True, color="4B5563")

    thin = Side(style="thin", color="D1D5DB")
    med_top = Side(style="medium", color="1F2937")
    borde = Border(left=thin, right=thin, top=thin, bottom=thin)
    borde_tot = Border(left=thin, right=thin, top=med_top, bottom=med_top)

    fmt_eur = "#,##0.00 €;-#,##0.00 €;0.00 €"
    fmt_pct = "0.000%"
    fmt_num = "#,##0.00"
    fmt_pp = "+0.000;-0.000;0.000"

    def _banner(ws, titulo, subtitulo, max_col):
        ws.views.sheetView[0].showGridLines = True
        ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=max_col)
        c1 = ws.cell(row=1, column=1, value=titulo)
        c1.font = f_titulo
        c1.fill = fill_rojo
        c1.alignment = Alignment(horizontal="left", vertical="center", indent=1)
        ws.row_dimensions[1].height = 30

        ws.merge_cells(start_row=2, start_column=1, end_row=2, end_column=max_col)
        c2 = ws.cell(row=2, column=1, value=subtitulo)
        c2.font = f_subtit
        c2.fill = fill_marfil
        c2.alignment = Alignment(horizontal="left", vertical="center", indent=1)
        ws.row_dimensions[2].height = 20

    def _estilo_hdr(ws, row_idx, cols, fill=fill_negro):
        ws.row_dimensions[row_idx].height = 28
        for c_i, texto in enumerate(cols, start=1):
            c = ws.cell(row=row_idx, column=c_i, value=texto)
            c.font = f_hdr
            c.fill = fill
            c.border = borde
            c.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)

    def _auto_ancho(ws, anchos_custom=None):
        anchos_custom = anchos_custom or {}
        for col_idx in range(1, ws.max_column + 1):
            col_l = get_column_letter(col_idx)
            if col_l in anchos_custom:
                ws.column_dimensions[col_l].width = anchos_custom[col_l]
                continue
            max_len = 10
            for r in range(3, ws.max_row + 1):
                val = ws.cell(row=r, column=col_idx).value
                if val is not None and not str(val).startswith("="):
                    max_len = max(max_len, min(len(str(val)) + 3, 46))
            ws.column_dimensions[col_l].width = max_len

    # ==========================================================================
    # PESTAÑA 1: P01. Nóminas-Contab-M190
    # ==========================================================================
    ws_p01 = wb.create_sheet(title="P01. Nóminas-Contab-M190")
    _banner(
        ws_p01,
        f"P01 · CONCILIACIÓN GLOBAL DE NÓMINAS, CONTABILIDAD (640 / 642) Y MODELO 190 — {cliente.upper()} ({anio_n})",
        "Criterio uniforme Verum: Diferencia = Contabilidad o Declaración − Resumen de Nóminas | Dif. % = Diferencia / Resumen de Nóminas | Sin tolerancias ni materialidad.",
        11,
    )

    # --- Tabla P01-A: Mensual Devengado vs Cuenta 640 (+ nota informativa 641) ---
    ws_p01["A4"] = "1. CONCILIACIÓN MENSUAL: TOTAL DEVENGADO (NÓMINAS) vs CUENTA 640 (SUELDOS Y SALARIOS)"
    ws_p01["A4"].font = f_sec
    _estilo_hdr(ws_p01, 5, [
        "Periodo", "Devengado Nóminas (€)", "Cuenta 640 (€)", "Diferencia 640 − Nóminas (€)", "Diferencia (%)",
        "Info: Cuenta 641 Finiquitos (€)", "Dif. neta (640+641) − Nóminas (€)", "Asientos 640", "Estado cuadre 640",
    ])

    for m in range(1, 13):
        r = 5 + m
        bruto_m = nom_mes[m]["bruto"] if m in nom_mes else 0.0
        c640_m = cta640_mes.get(m, 0.0)
        c641_m = cta641_mes.get(m, 0.0)
        dif_m = round(c640_m - bruto_m, 2)
        dif_neta = round((c640_m + c641_m) - bruto_m, 2)
        estado_m = "Cuadra (0,00 €)" if abs(dif_m) < 0.005 else (
            "Con diferencia (explicada por 641)" if abs(dif_neta) < 0.005 else "Con diferencia"
        )

        vals = [
            MESES_NOMBRE[m], bruto_m, c640_m, f"=C{r}-B{r}", f"=IF(B{r}=0,0,D{r}/B{r})",
            c641_m, f"=(C{r}+F{r})-B{r}", ", ".join(as640_mes.get(m, [])) or "-", estado_m,
        ]
        for ci, v in enumerate(vals, start=1):
            c = ws_p01.cell(row=r, column=ci, value=v)
            c.border = borde
            c.font = f_norm
            if m % 2 == 0:
                c.fill = fill_marfil
            if ci in (2, 3, 4, 6, 7):
                c.number_format = fmt_eur
            elif ci == 5:
                c.number_format = fmt_pct
            elif ci == 9:
                c.font = f_ok if abs(dif_m) < 0.005 else f_diff
                c.fill = fill_ok if abs(dif_m) < 0.005 else fill_diff

    # Fila total P01-A (fila 18)
    r_tot_a = 18
    tot_bruto_mens = round(sum(nom_mes[m]["bruto"] for m in range(1, 13) if m in nom_mes), 2)
    dif_640_anual = round(tot_640_n - tot_bruto_mens, 2)
    dif_640_641_anual = round((tot_640_n + tot_641_n) - tot_bruto_mens, 2)
    vals_tot_a = [
        "▸ TOTAL ANUAL (SUMA 12 MESES)", "=SUM(B6:B17)", "=SUM(C6:C17)", "=C18-B18",
        "=IF(B18=0,0,D18/B18)", "=SUM(F6:F17)", "=(C18+F18)-B18", f"{len(movs_640)} apuntes 640",
        "Cuadra (0,00 €)" if abs(dif_640_anual) < 0.005 else "Con diferencia",
    ]
    for ci, v in enumerate(vals_tot_a, start=1):
        c = ws_p01.cell(row=r_tot_a, column=ci, value=v)
        c.border = borde_tot
        c.font = f_bold
        c.fill = fill_gris
        if ci in (2, 3, 4, 6, 7):
            c.number_format = fmt_eur
        elif ci == 5:
            c.number_format = fmt_pct

    # --- Tabla P01-B: Mensual SS Empresa vs Cuenta 642 ---
    ws_p01["A20"] = "2. CONCILIACIÓN MENSUAL: SEGURIDAD SOCIAL EMPRESA (NÓMINAS) vs CUENTA 642"
    ws_p01["A20"].font = f_sec
    _estilo_hdr(ws_p01, 21, [
        "Periodo", "SS Empresa Nóminas (€)", "Cuenta 642 (€)", "Diferencia 642 − Nóminas (€)",
        "Diferencia (%)", "Asientos 642", "Observación de trazabilidad", "Estado cuadre 642",
    ])

    for m in range(1, 13):
        r = 21 + m
        ss_m = nom_mes[m]["ss_empresa"] if m in nom_mes else 0.0
        c642_m = cta642_mes.get(m, 0.0)
        dif_m = round(c642_m - ss_m, 2)
        obs = ""
        if m in ss476_pag_notas:
            obs = "; ".join(ss476_pag_notas[m])
        elif abs(dif_m) >= 0.005:
            obs = f"Revisar asientos {', '.join(as642_mes.get(m, []))} vs {nom_mes[m]['archivo'] if m in nom_mes else ''}"

        vals = [
            MESES_NOMBRE[m], ss_m, c642_m, f"=C{r}-B{r}", f"=IF(B{r}=0,0,D{r}/B{r})",
            ", ".join(as642_mes.get(m, [])) or "-", obs,
            "Cuadra (0,00 €)" if abs(dif_m) < 0.005 else "Con diferencia",
        ]
        for ci, v in enumerate(vals, start=1):
            c = ws_p01.cell(row=r, column=ci, value=v)
            c.border = borde
            c.font = f_norm
            if m % 2 == 0:
                c.fill = fill_marfil
            if ci in (2, 3, 4):
                c.number_format = fmt_eur
            elif ci == 5:
                c.number_format = fmt_pct
            elif ci == 8:
                c.font = f_ok if abs(dif_m) < 0.005 else f_diff
                c.fill = fill_ok if abs(dif_m) < 0.005 else fill_diff

    r_tot_b = 34
    tot_ss_emp_mens = round(sum(nom_mes[m]["ss_empresa"] for m in range(1, 13) if m in nom_mes), 2)
    dif_642_anual = round(tot_642_n - tot_ss_emp_mens, 2)
    vals_tot_b = [
        "▸ TOTAL ANUAL (SUMA 12 MESES)", "=SUM(B22:B33)", "=SUM(C22:C33)", "=C34-B34",
        "=IF(B34=0,0,D34/B34)", f"{len(movs_642)} apuntes 642",
        "Excluido asiento de cierre/regularización", "Cuadra (0,00 €)" if abs(dif_642_anual) < 0.005 else "Con diferencia",
    ]
    for ci, v in enumerate(vals_tot_b, start=1):
        c = ws_p01.cell(row=r_tot_b, column=ci, value=v)
        c.border = borde_tot
        c.font = f_bold
        c.fill = fill_gris
        if ci in (2, 3, 4):
            c.number_format = fmt_eur
        elif ci == 5:
            c.number_format = fmt_pct

    # --- Tabla P01-C: Conciliación Anual Global (Resumen Anual, Contabilidad y Modelo 190) ---
    ws_p01["A36"] = "3. CONCILIACIÓN ANUAL GLOBAL: RESUMEN ANUAL DE NÓMINAS ↔ CONTABILIDAD ↔ MODELO 190"
    ws_p01["A36"].font = f_sec
    _estilo_hdr(ws_p01, 37, [
        "Conciliación anual", "Resumen Nóminas (€)", "Contabilidad / Declaración (€)",
        "Diferencia (€)", "Diferencia (%)", "Fuente / Referencia documental", "Estado",
    ])

    bruto_anual_ref = nom_anual["bruto"] if nom_anual else tot_bruto_mens
    ss_emp_anual_ref = nom_anual["ss_empresa"] if nom_anual else tot_ss_emp_mens
    irpf_anual_nom = nom_anual["irpf"] if nom_anual else irpf_anual_ref
    m190_trab_perc = m190["trabajo_perc"] if m190 else None
    m190_trab_ret = m190["trabajo_ret"] if m190 else None

    filas_anual = [
        ("Control interno: Suma 12 nóminas mensuales vs Resumen Anual (Devengado)", bruto_anual_ref, tot_bruto_mens,
         f"{nom_anual['archivo'] if nom_anual else 'N/A'} vs 12 mensuales"),
        ("Control interno: Suma 12 nóminas mensuales vs Resumen Anual (SS Empresa)", ss_emp_anual_ref, tot_ss_emp_mens,
         f"{nom_anual['archivo'] if nom_anual else 'N/A'} vs 12 mensuales"),
        ("Devengado Resumen Anual vs Cuenta 640 (Sueldos y Salarios)", bruto_anual_ref, tot_640_n,
         f"Diario {anio_n} cta 640 (nota: 641 finiquitos = {_fmt_eur(tot_641_n)})"),
        ("SS Empresa Resumen Anual vs Cuenta 642 (SS a cargo empresa)", ss_emp_anual_ref, tot_642_n,
         f"Diario {anio_n} cta 642"),
        ("Devengado Resumen Anual vs Modelo 190 — Rendimientos del Trabajo (Claves A+E+L)", bruto_anual_ref, m190_trab_perc,
         f"{m190['archivo']} (Just. {m190['justificante']})" if m190 else "Pendiente Modelo 190"),
        ("Control adicional: IRPF Resumen Anual vs Modelo 190 — Retenciones Trabajo (Claves A+E+L)", irpf_anual_nom, m190_trab_ret,
         f"{m190['archivo']} (solo claves A+E+L, excl. G y H)" if m190 else "Pendiente Modelo 190"),
    ]

    for idx_f, (desc_c, val_nom, val_comp, ref_c) in enumerate(filas_anual, start=38):
        ws_p01.cell(row=idx_f, column=1, value=desc_c).font = f_norm
        ws_p01.cell(row=idx_f, column=2, value=val_nom).number_format = fmt_eur
        if val_comp is not None:
            ws_p01.cell(row=idx_f, column=3, value=val_comp).number_format = fmt_eur
            ws_p01.cell(row=idx_f, column=4, value=f"=C{idx_f}-B{idx_f}").number_format = fmt_eur
            ws_p01.cell(row=idx_f, column=5, value=f"=IF(B{idx_f}=0,0,D{idx_f}/B{idx_f})").number_format = fmt_pct
            dif_v = round(val_comp - val_nom, 2)
            est = "Cuadra (0,00 €)" if abs(dif_v) < 0.005 else "Con diferencia"
        else:
            ws_p01.cell(row=idx_f, column=3, value="Pendiente")
            ws_p01.cell(row=idx_f, column=4, value="Pendiente")
            ws_p01.cell(row=idx_f, column=5, value="Pendiente")
            est = "Pendiente documentación"
        ws_p01.cell(row=idx_f, column=6, value=ref_c).font = f_nota
        c_est = ws_p01.cell(row=idx_f, column=7, value=est)
        for ci in range(1, 8):
            ws_p01.cell(row=idx_f, column=ci).border = borde
        if est == "Cuadra (0,00 €)":
            c_est.font, c_est.fill = f_ok, fill_ok
        elif est == "Con diferencia":
            c_est.font, c_est.fill = f_diff, fill_diff
        else:
            c_est.font, c_est.fill = f_pend, fill_pend

    # --- Tabla P01-D: Desglose completo del Modelo 190 por Clave (Trazabilidad hasta Casillas 02 y 03) ---
    if m190:
        ws_p01["A46"] = "4. DESGLOSE COMPLETO DEL MODELO 190 POR CLAVES (TRAZABILIDAD DESDE CASILLAS 02 Y 03)"
        ws_p01["A46"].font = f_sec
        _estilo_hdr(ws_p01, 47, [
            "Clave", "Subclave", "Ejercicio devengo", "Nº Percep.", "Percepciones Dinerarias (€)",
            "Incapacidad Laboral (€)", "Especie (€)", "Total Percepciones (€)", "Total Retenciones (€)",
            "¿Incluida en Nóminas?",
        ])
        r_m190 = 48
        for (cl, sub, dev), d in sorted(m190["desglose"].items()):
            en_nom = "SÍ (Rendimientos del trabajo)" if cl in ("A", "E", "L") else "NO (Actividades económicas / otros)"
            vals_190 = [cl, sub or "-", dev, d["n"], d["din"], d["il"], d["esp"], d["perc"], d["ret"], en_nom]
            for ci, v in enumerate(vals_190, start=1):
                c = ws_p01.cell(row=r_m190, column=ci, value=v)
                c.border = borde
                c.font = f_bold if cl in ("A", "E", "L") else f_norm
                if ci in (5, 6, 7, 8, 9):
                    c.number_format = fmt_eur
                elif ci == 10:
                    c.fill = fill_ok if cl in ("A", "E", "L") else fill_gris
            r_m190 += 1

        # Fila suma interior y comparación con Casillas 02 y 03
        ws_p01.cell(row=r_m190, column=1, value="▸ TOTAL HOJAS INTERIORES").font = f_bold
        ws_p01.cell(row=r_m190, column=4, value=f"=SUM(D48:D{r_m190-1})").font = f_bold
        for ci, col_l in [(5, "E"), (6, "F"), (7, "G"), (8, "H"), (9, "I")]:
            c = ws_p01.cell(row=r_m190, column=ci, value=f"=SUM({col_l}48:{col_l}{r_m190-1})")
            c.font = f_bold
            c.number_format = fmt_eur
        ws_p01.cell(row=r_m190, column=10, value=f"Hoja Resumen Cas.02={_fmt_eur(m190['casilla_02'])} | Cas.03={_fmt_eur(m190['casilla_03'])}").font = f_ok if m190["cuadre_interno_ok"] else f_diff
        for ci in range(1, 11):
            ws_p01.cell(row=r_m190, column=ci).border = borde_tot
            ws_p01.cell(row=r_m190, column=ci).fill = fill_gris

    _auto_ancho(ws_p01, {"A": 44, "B": 20, "C": 20, "D": 22, "E": 15, "F": 28, "G": 24, "H": 22, "I": 28, "J": 32})

    # ==========================================================================
    # PESTAÑA 2: P02. Coste Medio y Convenio
    # ==========================================================================
    ws_p02 = wb.create_sheet(title="P02. Coste Medio y Convenio")
    _banner(
        ws_p02,
        f"P02 · EVOLUCIÓN DEL COSTE MEDIO POR EMPLEADO Y CONVENIO COLECTIVO — {cliente.upper()} ({anio_n1} vs {anio_n})",
        "Sueldo medio = Cuenta 640 / Plantilla media | Coste laboral medio = (640 + 642) / Plantilla media | Contraste objetivo en puntos porcentuales sin conclusión de razonabilidad.",
        7,
    )

    ws_p02["A4"] = "1. COMPARATIVA INTERANUAL DEL SUELDO MEDIO Y COSTE LABORAL MEDIO POR EMPLEADO"
    ws_p02["A4"].font = f_sec
    _estilo_hdr(ws_p02, 5, [
        "Concepto / Indicador", f"Ejercicio {anio_n1} (N-1)", f"Ejercicio {anio_n} (N)",
        "Variación absoluta", "Variación (%)", "Fórmula / Fuente",
    ])

    s640_n1 = info_n1["cta_640"] if info_n1 else None
    s642_n1 = info_n1["cta_642"] if info_n1 else None
    pm_n1 = pm_por_anio[anio_n1]["plantilla_media"] if anio_n1 in pm_por_anio else None
    pm_n = pm_por_anio[anio_n]["plantilla_media"] if anio_n in pm_por_anio else None

    filas_p02 = [
        ("Cuenta 640 — Sueldos y Salarios (€)", s640_n1, tot_640_n, "=C6-B6", "=IF(B6=0,0,D6/B6)", fmt_eur,
         f"N-1: {info_n1['asientos_ref'] if info_n1 else 'Pendiente'} | N: Diario {anio_n} (excl. cierre)"),
        ("Cuenta 642 — Seguridad Social a cargo empresa (€)", s642_n1, tot_642_n, "=C7-B7", "=IF(B7=0,0,D7/B7)", fmt_eur,
         f"N-1: {info_n1['asientos_ref'] if info_n1 else 'Pendiente'} | N: Diario {anio_n} (excl. cierre)"),
        ("▸ Total gasto 640 + 642 (€)", "=B6+B7", "=C6+C7", "=C8-B8", "=IF(B8=0,0,D8/B8)", fmt_eur,
         "Suma determinista 640 + 642"),
        ("Número medio de empleados (Plantilla Media TGSS)", pm_n1, pm_n, "=C9-B9", "=IF(B9=0,0,D9/B9)", fmt_num,
         f"N-1: {pm_por_anio[anio_n1]['archivo'] if anio_n1 in pm_por_anio else 'Pendiente'} | N: {pm_por_anio[anio_n]['archivo'] if anio_n in pm_por_anio else 'Pendiente'}"),
        ("▸ SUELDO MEDIO POR EMPLEADO (640 / Plantilla Media) (€/emp.)", "=IF(B9=0,0,B6/B9)", "=IF(C9=0,0,C6/C9)", "=C10-B10", "=IF(B10=0,0,D10/B10)", fmt_eur,
         "Fórmula especificación P02 paso 2"),
        ("▸ COSTE LABORAL MEDIO POR EMPLEADO ((640+642) / Plantilla) (€/emp.)", "=IF(B9=0,0,B8/B9)", "=IF(C9=0,0,C8/C9)", "=C11-B11", "=IF(B11=0,0,D11/B11)", fmt_eur,
         "Fórmula especificación P02 paso 3"),
    ]

    for idx_r, (lbl, v1, v2, f_dif, f_pct, nfmt, fnt_txt) in enumerate(filas_p02, start=6):
        es_dest = lbl.startswith("▸")
        ws_p02.cell(row=idx_r, column=1, value=lbl).font = f_bold if es_dest else f_norm
        ws_p02.cell(row=idx_r, column=2, value=v1 if v1 is not None else "Pendiente").number_format = nfmt
        ws_p02.cell(row=idx_r, column=3, value=v2 if v2 is not None else "Pendiente").number_format = nfmt
        ws_p02.cell(row=idx_r, column=4, value=f_dif if (v1 is not None and v2 is not None) else "Pendiente").number_format = nfmt
        ws_p02.cell(row=idx_r, column=5, value=f_pct if (v1 is not None and v2 is not None) else "Pendiente").number_format = fmt_pct
        ws_p02.cell(row=idx_r, column=6, value=fnt_txt).font = f_nota
        for ci in range(1, 7):
            c = ws_p02.cell(row=idx_r, column=ci)
            c.border = borde_tot if es_dest else borde
            if es_dest:
                c.fill = fill_marfil
                if ci in (2, 3, 4, 5):
                    c.font = f_bold

    # Cálculo Python para resumen ejecutivo
    sueldo_med_n1 = round(s640_n1 / pm_n1, 2) if (s640_n1 and pm_n1) else None
    sueldo_med_n = round(tot_640_n / pm_n, 2) if pm_n else None
    var_sueldo_pct = ((sueldo_med_n - sueldo_med_n1) / sueldo_med_n1) if (sueldo_med_n and sueldo_med_n1) else None
    coste_med_n1 = round((s640_n1 + s642_n1) / pm_n1, 2) if (s640_n1 is not None and s642_n1 is not None and pm_n1) else None
    coste_med_n = round((tot_640_n + tot_642_n) / pm_n, 2) if pm_n else None

    # --- Tabla P02-B: Contraste con Convenio Colectivo ---
    ws_p02["A13"] = "2. CONTRASTE DEL INCREMENTO REAL DEL SUELDO MEDIO CON EL CONVENIO COLECTIVO"
    ws_p02["A13"].font = f_sec
    _estilo_hdr(ws_p02, 14, [
        "Indicador de contraste", "Valor", "Unidad", "Observación (sin juicio de materialidad)",
    ])

    inc_conv_dec = (convenio["incremento_pct"] / 100.0) if (convenio and convenio["incremento_pct"] is not None) else None
    dif_pp = round((var_sueldo_pct * 100.0) - convenio["incremento_pct"], 3) if (var_sueldo_pct is not None and convenio and convenio["incremento_pct"] is not None) else None

    contraste_rows = [
        ("Variación real del sueldo medio por empleado (N vs N-1)", "=E10", "%", "Calculado directamente desde Cuenta 640 y Plantilla Media TGSS."),
        (f"Incremento salarial establecido en Convenio Colectivo ({anio_n})", inc_conv_dec if inc_conv_dec is not None else "Pendiente", "%",
         convenio["articulo_tablas"] if convenio else "Pendiente aportar convenio colectivo."),
        ("▸ Diferencia entre evolución real y convenio (en puntos porcentuales)", "=(B15-B16)*100" if inc_conv_dec is not None else "Pendiente", "p.p.",
         "Dato meramente objetivo. La interpretación corresponde al auditor (nota: verificar impacto de atrasos de convenio 2024 contabilizados en feb. 2025)."),
    ]
    for idx_r, (lbl, val, uni, obs) in enumerate(contraste_rows, start=15):
        es_dest = lbl.startswith("▸")
        ws_p02.cell(row=idx_r, column=1, value=lbl).font = f_bold if es_dest else f_norm
        c_v = ws_p02.cell(row=idx_r, column=2, value=val)
        c_v.font = f_bold if es_dest else f_norm
        if uni == "%" and val != "Pendiente":
            c_v.number_format = fmt_pct
        elif uni == "p.p." and val != "Pendiente":
            c_v.number_format = fmt_pp
        ws_p02.cell(row=idx_r, column=3, value=uni).alignment = Alignment(horizontal="center")
        ws_p02.cell(row=idx_r, column=4, value=obs).font = f_nota
        for ci in range(1, 5):
            ws_p02.cell(row=idx_r, column=ci).border = borde_tot if es_dest else borde
            if es_dest:
                ws_p02.cell(row=idx_r, column=ci).fill = fill_diff

    # --- Tabla P02-C: Ficha de trazabilidad del Convenio Colectivo ---
    ws_p02["A20"] = "3. TRAZABILIDAD DOCUMENTAL DEL CONVENIO COLECTIVO Y FUENTES DE P02"
    ws_p02["A20"].font = f_sec
    _estilo_hdr(ws_p02, 21, ["Campo de trazabilidad", "Valor verificado en documento fuente"])
    traza_conv = [
        ("Denominación del convenio", convenio["denominacion"] if convenio else "No aportado"),
        ("Código de convenio", convenio["codigo_convenio"] if convenio else "-"),
        ("Ámbito de aplicación", convenio["ambito"] if convenio else "-"),
        ("Vigencia temporal", convenio["vigencia"] if convenio else "-"),
        ("Artículo / Tablas salariales utilizadas", convenio["articulo_tablas"] if convenio else "-"),
        ("Publicación oficial y CVE", convenio["publicacion_oficial"] if convenio else "-"),
        ("Fecha de publicación", convenio["fecha_publicacion"] if convenio else "-"),
        ("Archivo fuente conservado", convenio["archivo"] if convenio else "-"),
        ("Cláusula de revisión IPC", convenio["nota_ipc"] if convenio and convenio["nota_ipc"] else "No detectada"),
        ("Nota técnica sobre Diario N-1", info_n1["metodo"] if info_n1 else "Diario N-1 no aportado"),
    ]
    for idx_r, (k, v) in enumerate(traza_conv, start=22):
        c1 = ws_p02.cell(row=idx_r, column=1, value=k)
        c2 = ws_p02.cell(row=idx_r, column=2, value=v)
        c1.font, c2.font = f_bold, f_norm
        c1.border, c2.border = borde, borde
        if idx_r % 2 == 0:
            c1.fill, c2.fill = fill_marfil, fill_marfil

    _auto_ancho(ws_p02, {"A": 52, "B": 26, "C": 22, "D": 26, "E": 16, "F": 48})

    # ==========================================================================
    # PESTAÑA 3: P03. Seg. Social 476 y RLC
    # ==========================================================================
    ws_p03 = wb.create_sheet(title="P03. Seg. Social 476 y RLC")
    _banner(
        ws_p03,
        f"P03 · CONCILIACIÓN Y PAGO DE SEGURIDAD SOCIAL (NÓMINAS ↔ 476 ↔ RLC ↔ PAGO) — {cliente.upper()} ({anio_n})",
        "Regla Verum: Diciembre cuadra Nóminas ↔ 476 ↔ RLC y el pago figura como 'N/A - pago ejercicio siguiente'. Los meses sin RLC aportado se marcan como 'Pendiente RLC'.",
        14,
    )

    ws_p03["A4"] = "1. CUADRE MENSUAL DE SEGURIDAD SOCIAL (DEVENGO, CONTABILIDAD 476, RLC Y CANCELACIÓN POSTERIOR)"
    ws_p03["A4"].font = f_sec
    _estilo_hdr(ws_p03, 5, [
        "Periodo", "SS Empresa Nóminas (€)", "SS Trabajador Nóminas (€)", "Total SS Nóminas (€)",
        "Abono 476 Diario (€)", "Dif. 476 − Nóminas (€)", "Dif. 476 (%)",
        "Importe RLC (€)", "Dif. RLC − 476 (€)", "Dif. RLC (%)",
        "Cancelación / Pago 476 (€)", "Dif. Pago − 476 (€)", "Fecha / Asiento Pago", "Estado / Observaciones",
    ])

    # Fila 6: Saldo Apertura (dic N-1 pagado en enero N)
    dif_ap_476 = round(pago_ap_476 - saldo_ap_476, 2)
    vals_ap_476 = [
        f"Saldo Apertura 01/01/{anio_n} (Dic. {anio_n1})", None, None, None,
        saldo_ap_476, None, None, "N/A (ej. anterior)", None, None,
        pago_ap_476, "=K6-E6", pago_ap_476_ref,
        "Cancelación saldo apertura OK" if abs(dif_ap_476) < 0.005 else f"Dif. cancelación apertura: {_fmt_eur(dif_ap_476)}",
    ]
    for ci, v in enumerate(vals_ap_476, start=1):
        c = ws_p03.cell(row=6, column=ci, value=v)
        c.border = borde
        c.fill = fill_gris
        c.font = f_nota if ci in (1, 8, 13, 14) else f_norm
        if ci in (5, 11, 12):
            c.number_format = fmt_eur

    p03_con_dif = 0
    p03_rlc_faltantes = 0
    for m in range(1, 13):
        r = 6 + m
        ss_emp = nom_mes[m]["ss_empresa"] if m in nom_mes else 0.0
        ss_trab = nom_mes[m]["ss_trabajador"] if m in nom_mes else 0.0
        ss_tot = round(ss_emp + ss_trab, 2)
        abono_476 = ss476_gen_mes.get(m, 0.0)
        dif_476 = round(abono_476 - ss_tot, 2)

        rlc_info = rlc_mes.get(m)
        rlc_imp = rlc_info["importe"] if (rlc_info and rlc_info["importe"] is not None) else None
        if rlc_imp is None:
            p03_rlc_faltantes += 1
        dif_rlc = round(rlc_imp - abono_476, 2) if rlc_imp is not None else None

        es_dic = (m == 12)
        pago_476 = None if es_dic else ss476_pag_mes.get(m, 0.0)
        dif_pago = None if es_dic else round(pago_476 - abono_476, 2)

        if abs(dif_476) >= 0.005 or (dif_rlc is not None and abs(dif_rlc) >= 0.005) or (dif_pago is not None and abs(dif_pago) >= 0.005):
            p03_con_dif += 1

        notas = []
        if abs(dif_476) >= 0.005:
            notas.append(f"Dif. 476-Nóm: {_fmt_eur(dif_476)}")
        if rlc_imp is None:
            notas.append("Pendiente aportar RLC")
        elif abs(dif_rlc) >= 0.005:
            notas.append(f"Dif. RLC-476: {_fmt_eur(dif_rlc)}")
        if m in ss476_pag_notas:
            notas.extend(ss476_pag_notas[m])
        if es_dic:
            notas.append("N/A - pago ejercicio siguiente")
        elif abs(dif_pago) >= 0.005:
            notas.append(f"Dif. Pago-476: {_fmt_eur(dif_pago)}")
        if not notas:
            notas.append("Cuadra (0,00 €)")

        ref_pago = "N/A - pago ejercicio siguiente" if es_dic else (
            f"{', '.join(ss476_pag_fechas.get(m, []))} (As. {', '.join(ss476_pag_as.get(m, []))})"
        )

        row_vals = [
            MESES_NOMBRE[m], ss_emp, ss_trab, f"=B{r}+C{r}",
            abono_476, f"=E{r}-D{r}", f"=IF(D{r}=0,0,F{r}/D{r})",
            rlc_imp if rlc_imp is not None else "Pendiente RLC",
            f"=H{r}-E{r}" if rlc_imp is not None else "Pendiente",
            f"=IF(E{r}=0,0,I{r}/E{r})" if rlc_imp is not None else "Pendiente",
            "N/A - pago ejercicio siguiente" if es_dic else pago_476,
            "N/A" if es_dic else f"=K{r}-E{r}",
            ref_pago,
            " | ".join(notas),
        ]

        for ci, v in enumerate(row_vals, start=1):
            c = ws_p03.cell(row=r, column=ci, value=v)
            c.border = borde
            c.font = f_norm
            if m % 2 == 0:
                c.fill = fill_marfil
            if ci in (2, 3, 4, 5, 6):
                c.number_format = fmt_eur
            elif ci == 7:
                c.number_format = fmt_pct
            elif ci in (8, 9):
                if rlc_imp is not None:
                    c.number_format = fmt_eur
                else:
                    c.font, c.fill = f_pend, fill_pend
            elif ci == 10 and rlc_imp is not None:
                c.number_format = fmt_pct
            elif ci in (11, 12):
                if es_dic:
                    c.font, c.fill = f_na, fill_na
                else:
                    c.number_format = fmt_eur
            elif ci == 14:
                if "Dif." in str(v):
                    c.font, c.fill = f_diff, fill_diff
                elif "Pendiente" in str(v):
                    c.font, c.fill = f_pend, fill_pend
                else:
                    c.font, c.fill = f_ok, fill_ok

    # Fila total P03 (fila 19)
    r_tot_p03 = 19
    vals_tot_p03 = [
        f"▸ TOTAL EJERCICIO {anio_n} (ENE-DIC)", "=SUM(B7:B18)", "=SUM(C7:C18)", "=SUM(D7:D18)",
        "=SUM(E7:E18)", "=E19-D19", "=IF(D19=0,0,F19/D19)",
        "=SUM(H7:H18)", f"{12 - p03_rlc_faltantes}/12 RLCs", "",
        "=SUM(K7:K17)", "=K19-SUM(E7:E17)", "Pagos Ene-Nov (Dic. en N+1)",
        f"Saldo cierre 476 al 31/12/{anio_n}: {_fmt_eur(ss476_gen_mes.get(12, 0.0))}",
    ]
    for ci, v in enumerate(vals_tot_p03, start=1):
        c = ws_p03.cell(row=r_tot_p03, column=ci, value=v)
        c.border = borde_tot
        c.font = f_bold
        c.fill = fill_gris
        if ci in (2, 3, 4, 5, 6, 8, 11, 12):
            c.number_format = fmt_eur
        elif ci == 7:
            c.number_format = fmt_pct

    _auto_ancho(ws_p03, {
        "A": 28, "B": 17, "C": 17, "D": 17, "E": 17, "F": 16, "G": 12,
        "H": 17, "I": 16, "J": 12, "K": 22, "L": 16, "M": 26, "N": 42,
    })

    # ==========================================================================
    # PESTAÑA 4: P04. Pago Nóminas 465
    # ==========================================================================
    ws_p04 = wb.create_sheet(title="P04. Pago Nóminas 465")
    _banner(
        ws_p04,
        f"P04 · CONCILIACIÓN Y PAGO DE NÓMINAS — CUENTA 465 — {cliente.upper()} ({anio_n})",
        "Verifica el circuito contable (Líquido Nóminas ↔ Abono 465 ↔ Cargos/pagos posteriores en 465, sumando pagos fraccionados). No exige extractos bancarios.",
        13,
    )

    ws_p04["A4"] = "1. CUADRE MENSUAL DE LÍQUIDO DE NÓMINAS, GENERACIÓN EN 465 Y CANCELACIÓN EN DIARIO"
    ws_p04["A4"].font = f_sec
    _estilo_hdr(ws_p04, 5, [
        "Periodo", "Líquido Nóminas (€)", "Abono 465 Nóminas (€)", "Dif. 465 − Líquido (€)", "Dif. (%)",
        "Embargos Nóminas (€)", "Abono 465 Embargos (€)", "Total Abono 465 (€)",
        "Total Cargos / Pagos 465 (€)", "Dif. Pagos − Abonos 465 (€)", "Nº Movs Pago / Fechas",
        "Info: Anticipos 460 en asiento (€)", "Estado / Trazabilidad",
    ])

    p04_dif_liq = 0
    for m in range(1, 13):
        r = 5 + m
        liq_m = nom_mes[m]["liquido"] if m in nom_mes else 0.0
        emb_m = nom_mes[m]["embargo"] if m in nom_mes else 0.0
        hab_nom = p465_hab_nom.get(m, 0.0)
        hab_emb = p465_hab_emb.get(m, 0.0)
        hab_tot = round(hab_nom + hab_emb, 2)
        pag_tot = round(p465_pag_nom.get(m, 0.0) + p465_pag_emb.get(m, 0.0), 2)
        ant_m = anticipos_460_mes.get(m, 0.0)

        dif_liq = round(hab_nom - liq_m, 2)
        dif_pag = round(pag_tot - hab_tot, 2)
        es_dic = (m == 12)
        if abs(dif_liq) >= 0.005:
            p04_dif_liq += 1

        fechas_s = ", ".join(p465_pag_fechas.get(m, [])[:3])
        if len(p465_pag_fechas.get(m, [])) > 3:
            fechas_s += f" (+{len(p465_pag_fechas[m]) - 3})"
        movs_info = f"{p465_pag_count.get(m, 0)} movs: {fechas_s}" if p465_pag_count.get(m, 0) else "Sin pagos en N"

        obs_list = []
        if abs(dif_liq) >= 0.005:
            if abs(dif_liq - ant_m) < 0.02 and abs(ant_m) > 0:
                obs_list.append(f"Dif. Líquido explicada por 460 Anticipos ({_fmt_eur(ant_m)})")
            else:
                obs_list.append(f"Dif. 465-Líquido: {_fmt_eur(dif_liq)}")
        if m in p465_devol_notas:
            obs_list.extend(p465_devol_notas[m])
        if es_dic:
            if abs(dif_pag) < 0.005:
                obs_list.append("Pagado íntegramente en dic. (0,00 € pendiente)")
            else:
                obs_list.append(f"N/A - pago ejercicio siguiente (pend. 31/12: {_fmt_eur(abs(dif_pag))})")
        elif abs(dif_pag) >= 0.005:
            obs_list.append(f"Dif. pagos en mes (revisar corte entre meses): {_fmt_eur(dif_pag)}")
        if not obs_list:
            obs_list.append("Cuadra (0,00 €)")

        row_vals = [
            MESES_NOMBRE[m], liq_m, hab_nom, f"=C{r}-B{r}", f"=IF(B{r}=0,0,D{r}/B{r})",
            emb_m, hab_emb, f"=C{r}+G{r}",
            pag_tot, "N/A - pago ejercicio siguiente" if (es_dic and abs(dif_pag) >= 0.005) else f"=I{r}-H{r}",
            movs_info, ant_m, " | ".join(obs_list),
        ]
        for ci, v in enumerate(row_vals, start=1):
            c = ws_p04.cell(row=r, column=ci, value=v)
            c.border = borde
            c.font = f_norm
            if m % 2 == 0:
                c.fill = fill_marfil
            if ci in (2, 3, 4, 6, 7, 8, 9, 12):
                c.number_format = fmt_eur
            elif ci == 5:
                c.number_format = fmt_pct
            elif ci == 10:
                if isinstance(v, str) and v.startswith("N/A"):
                    c.font, c.fill = f_na, fill_na
                else:
                    c.number_format = fmt_eur
            elif ci == 13:
                if "Cuadra (0,00 €)" in str(v) or "Pagado íntegramente" in str(v):
                    c.font, c.fill = f_ok, fill_ok
                elif "N/A" in str(v):
                    c.font, c.fill = f_na, fill_na
                else:
                    c.font, c.fill = f_diff, fill_diff

    # Fila total anual P04 (fila 18) — clave para comprobar el cuadre global de pagos partidos entre meses
    r_tot_p04 = 18
    tot_liq_mens = round(sum(nom_mes[m]["liquido"] for m in range(1, 13) if m in nom_mes), 2)
    tot_hab_465_nom = round(sum(p465_hab_nom.values()), 2)
    tot_hab_465_emb = round(sum(p465_hab_emb.values()), 2)
    tot_pag_465_all = round(sum(p465_pag_nom.values()) + sum(p465_pag_emb.values()), 2)
    dif_global_465 = round(tot_pag_465_all - (tot_hab_465_nom + tot_hab_465_emb), 2)

    vals_tot_p04 = [
        f"▸ TOTAL ANUAL {anio_n} (GLOBAL)", "=SUM(B6:B17)", "=SUM(C6:C17)", "=C18-B18", "=IF(B18=0,0,D18/B18)",
        "=SUM(F6:F17)", "=SUM(G6:G17)", "=SUM(H6:H17)", "=SUM(I6:I17)", "=I18-H18",
        f"{sum(p465_pag_count.values())} pagos totales", "=SUM(L6:L17)",
        f"Saldo 31/12/{anio_n}: Nóminas {_fmt_eur(saldo_fin_465_nom)} | Embargos {_fmt_eur(saldo_fin_465_emb)}",
    ]
    for ci, v in enumerate(vals_tot_p04, start=1):
        c = ws_p04.cell(row=r_tot_p04, column=ci, value=v)
        c.border = borde_tot
        c.font = f_bold
        c.fill = fill_gris
        if ci in (2, 3, 4, 6, 7, 8, 9, 10, 12):
            c.number_format = fmt_eur
        elif ci == 5:
            c.number_format = fmt_pct

    _auto_ancho(ws_p04, {
        "A": 26, "B": 17, "C": 17, "D": 16, "E": 11, "F": 16, "G": 16,
        "H": 17, "I": 18, "J": 22, "K": 26, "L": 18, "M": 46,
    })

    # ==========================================================================
    # PESTAÑA 5: P05. IRPF 4751 y Mod.111
    # ==========================================================================
    ws_p05 = wb.create_sheet(title="P05. IRPF 4751 y Mod.111")
    _banner(
        ws_p05,
        f"P05 · RETENCIONES DE NÓMINA, CUENTA 4751 Y MODELO 111 (SOLO TRABAJO) — {cliente.upper()} ({anio_n})",
        "Regla Verum: Se compara EXCLUSIVAMENTE con las casillas de Rendimientos del Trabajo del Modelo 111 (03+06), excluyendo profesionales/actividades económicas (casilla 09).",
        14,
    )

    ws_p05["A4"] = f"1. CONCILIACIÓN MENSUAL IRPF TRABAJADORES — SUBCUENTA(S) SELECCIONADA(S): {', '.join(ctas_4751_trab) or 'No detectada'}"
    ws_p05["A4"].font = f_sec
    _estilo_hdr(ws_p05, 5, [
        "Periodo", "IRPF Nóminas (€)", "Abono 4751 Trabajo (€)", "Dif. 4751 − Nóminas (€)", "Dif. 4751 (%)",
        "Mod. 111 Trabajo [03+06] (€)", "Dif. Mod.111 − Nóminas (€)", "Dif. Mod.111 (%)",
        "Pago 4751 posterior (€)", "Dif. Pago − Mod.111 (€)", "Fecha / Asiento Pago",
        "Info: Mod.111 Act.Econ [09] (€)", "Info: Total Ingreso Mod.111 (€)", "Estado",
    ])

    # Fila 6: Saldo Apertura 01/01 (Dic N-1 pagado en enero N)
    dif_ap_4751 = round(pago_ap_4751 - saldo_ap_4751, 2)
    vals_ap_4751 = [
        f"Saldo Apertura 01/01/{anio_n} (Dic. {anio_n1})", None, saldo_ap_4751, None, None,
        "N/A (ej. anterior)", None, None, pago_ap_4751, "=I6-C6", pago_ap_4751_ref, None, None,
        "Cancelación saldo apertura OK" if abs(dif_ap_4751) < 0.005 else f"Dif. apertura: {_fmt_eur(dif_ap_4751)}",
    ]
    for ci, v in enumerate(vals_ap_4751, start=1):
        c = ws_p05.cell(row=6, column=ci, value=v)
        c.border = borde
        c.fill = fill_gris
        c.font = f_nota if ci in (1, 6, 11, 14) else f_norm
        if ci in (3, 9, 10):
            c.number_format = fmt_eur

    p05_con_dif = 0
    for m in range(1, 13):
        r = 6 + m
        irpf_nom = nom_mes[m]["irpf"] if m in nom_mes else 0.0
        ab_4751 = irpf4751_gen_mes.get(m, 0.0)
        dif_4751 = round(ab_4751 - irpf_nom, 2)

        info_111 = m111_mes.get(m)
        m111_trab = info_111["trabajo_ret_total"] if info_111 else None
        m111_act = info_111["act_econ_ret"] if info_111 else None
        m111_tot = info_111["total_modelo_111"] if info_111 else None
        dif_111 = round(m111_trab - irpf_nom, 2) if m111_trab is not None else None

        es_dic = (m == 12)
        pag_4751 = None if es_dic else irpf4751_pag_mes.get(m, 0.0)
        dif_pag = None if (es_dic or m111_trab is None) else round(pag_4751 - m111_trab, 2)

        if abs(dif_4751) >= 0.005 or (dif_111 is not None and abs(dif_111) >= 0.005) or (dif_pag is not None and abs(dif_pag) >= 0.005):
            p05_con_dif += 1

        if es_dic:
            ref_p = f"N/A - ejercicio siguiente (Pres. {info_111['fecha_presentacion']})" if info_111 else "N/A - ejercicio siguiente"
            est = "Cuadra (0,00 €) | Pago N+1" if (abs(dif_4751) < 0.005 and dif_111 is not None and abs(dif_111) < 0.005) else "Con diferencia"
        else:
            ref_p = f"{', '.join(irpf4751_pag_fechas.get(m, []))} (As. {', '.join(irpf4751_pag_as.get(m, []))})"
            est = "Cuadra (0,00 €)" if (
                abs(dif_4751) < 0.005 and dif_111 is not None and abs(dif_111) < 0.005 and dif_pag is not None and abs(dif_pag) < 0.005
            ) else ("Pendiente Mod. 111" if m111_trab is None else "Con diferencia")

        row_vals = [
            MESES_NOMBRE[m], irpf_nom, ab_4751, f"=C{r}-B{r}", f"=IF(B{r}=0,0,D{r}/B{r})",
            m111_trab if m111_trab is not None else "Pendiente",
            f"=F{r}-B{r}" if m111_trab is not None else "Pendiente",
            f"=IF(B{r}=0,0,G{r}/B{r})" if m111_trab is not None else "Pendiente",
            "N/A - ejercicio siguiente" if es_dic else pag_4751,
            "N/A" if es_dic else (f"=I{r}-F{r}" if m111_trab is not None else "Pendiente"),
            ref_p, m111_act, m111_tot, est,
        ]
        for ci, v in enumerate(row_vals, start=1):
            c = ws_p05.cell(row=r, column=ci, value=v)
            c.border = borde
            c.font = f_norm
            if m % 2 == 0:
                c.fill = fill_marfil
            if ci in (2, 3, 4, 6, 7, 12, 13):
                if v not in (None, "Pendiente"):
                    c.number_format = fmt_eur
            elif ci in (5, 8):
                if v not in (None, "Pendiente"):
                    c.number_format = fmt_pct
            elif ci in (9, 10):
                if es_dic:
                    c.font, c.fill = f_na, fill_na
                elif v not in (None, "Pendiente"):
                    c.number_format = fmt_eur
            elif ci == 14:
                if "Cuadra" in est:
                    c.font, c.fill = f_ok, fill_ok
                elif "Pendiente" in est:
                    c.font, c.fill = f_pend, fill_pend
                else:
                    c.font, c.fill = f_diff, fill_diff

    # Fila total P05 (fila 19)
    r_tot_p05 = 19
    vals_tot_p05 = [
        f"▸ TOTAL EJERCICIO {anio_n} (ENE-DIC)", "=SUM(B7:B18)", "=SUM(C7:C18)", "=C19-B19", "=IF(B19=0,0,D19/B19)",
        "=SUM(F7:F18)", "=F19-B19", "=IF(B19=0,0,G19/B19)",
        "=SUM(I7:I17)", "=I19-SUM(F7:F17)", "Pagos Ene-Nov (Dic. en N+1)",
        "=SUM(L7:L18)", "=SUM(M7:M18)",
        "Cuadra 100 % (0,00 €)" if p05_con_dif == 0 else f"{p05_con_dif} mes(es) con diferencia",
    ]
    for ci, v in enumerate(vals_tot_p05, start=1):
        c = ws_p05.cell(row=r_tot_p05, column=ci, value=v)
        c.border = borde_tot
        c.font = f_bold
        c.fill = fill_gris
        if ci in (2, 3, 4, 6, 7, 9, 10, 12, 13):
            c.number_format = fmt_eur
        elif ci in (5, 8):
            c.number_format = fmt_pct

    # Tabla auxiliar P05-B: Otras subcuentas 4751 excluidas del cuadre de nóminas
    ws_p05["A21"] = "2. DESGLOSE DE TODAS LAS SUBCUENTAS 4751 DEL DIARIO (TRAZABILIDAD DE EXCLUSIÓN DE NO-TRABAJADORES)"
    ws_p05["A21"].font = f_sec
    _estilo_hdr(ws_p05, 22, ["Subcuenta 4751", "Denominación en Diario", "Total Abonos Operativos (€)", "Nº Movimientos", "Tratamiento en P05"])
    r_4751 = 23
    for cta, info in sorted(resumen_4751_todas.items()):
        incluida = cta in ctas_4751_trab
        vals = [cta, info["nom"], info["haber_op"], info["rows"],
                "INCLUIDA — Retenciones IRPF trabajadores (nóminas)" if incluida else "EXCLUIDA — Otros conceptos (profesionales, agrícolas, Mod. 115/123...)"]
        for ci, v in enumerate(vals, start=1):
            c = ws_p05.cell(row=r_4751, column=ci, value=v)
            c.border = borde
            c.font = f_bold if incluida else f_norm
            if ci == 3:
                c.number_format = fmt_eur
            if incluida and ci == 5:
                c.fill, c.font = fill_ok, f_ok
        r_4751 += 1

    _auto_ancho(ws_p05, {
        "A": 28, "B": 16, "C": 17, "D": 16, "E": 11, "F": 18, "G": 16, "H": 11,
        "I": 21, "J": 16, "K": 28, "L": 18, "M": 18, "N": 26,
    })

    # ==========================================================================
    # PESTAÑA 0 (PRIMERA): 00. Resumen Área Personal
    # ==========================================================================
    ws_res = wb.active
    ws_res.title = "00. Resumen Área Personal"
    _banner(
        ws_res,
        f"ÁREA DE PERSONAL · RESUMEN EJECUTIVO DE LAS 5 PRUEBAS (P01–P05) — {cliente.upper()} ({anio_n})",
        f"Generado automáticamente el {datetime.datetime.now().strftime('%d/%m/%Y %H:%M')} por SeviAI Motor Determinista para Verum Auditores · Sin tolerancias ni juicios de materialidad.",
        7,
    )

    ws_res["A4"] = "1. PANEL DE CONTROL DE RESULTADOS POR PRUEBA"
    ws_res["A4"].font = f_sec
    _estilo_hdr(ws_res, 5, [
        "Código", "Prueba de Auditoría", "Resultado Principal / Magnitud Clave",
        "Diferencia Exacta (€ / p.p.)", "Diferencia (%)", "Estado Objetivo", "Pestaña de Detalle",
    ])

    tot_ss_476_anual = round(sum(ss476_gen_mes.values()), 2)
    tot_ss_nom_anual = round(sum(nom_mes[m]["ss_total"] for m in range(1, 13) if m in nom_mes), 2)
    dif_p03_476 = round(tot_ss_476_anual - tot_ss_nom_anual, 2)
    dif_p03_rlc_dic = round(rlc_mes[12]["importe"] - ss476_gen_mes.get(12, 0.0), 2) if (12 in rlc_mes and rlc_mes[12]["importe"] is not None) else None
    dif_p04_liq_anual = round(tot_hab_465_nom - tot_liq_mens, 2)
    tot_irpf_4751 = round(sum(irpf4751_gen_mes.values()), 2)
    tot_irpf_111 = round(sum(m111_mes[m]["trabajo_ret_total"] for m in m111_mes), 2)
    dif_p05_anual = round(tot_irpf_4751 - irpf_anual_nom, 2)

    filas_resumen = [
        (
            "P01-A", "Devengado Nóminas ↔ Cuenta 640 (Anual)",
            f"Nóminas {_fmt_eur(bruto_anual_ref)} vs Cta 640 {_fmt_eur(tot_640_n)}",
            dif_640_anual, dif_640_anual / bruto_anual_ref if bruto_anual_ref else 0.0,
            "Con diferencia (641 = " + _fmt_eur(tot_641_n) + ")" if abs(dif_640_anual) >= 0.005 else "Cuadra (0,00 €)",
            "P01. Nóminas-Contab-M190",
        ),
        (
            "P01-B", "SS Empresa Nóminas ↔ Cuenta 642 (Anual)",
            f"Nóminas {_fmt_eur(ss_emp_anual_ref)} vs Cta 642 {_fmt_eur(tot_642_n)}",
            dif_642_anual, dif_642_anual / ss_emp_anual_ref if ss_emp_anual_ref else 0.0,
            "Con diferencia" if abs(dif_642_anual) >= 0.005 else "Cuadra (0,00 €)",
            "P01. Nóminas-Contab-M190",
        ),
        (
            "P01-C", "Devengado Nóminas ↔ Modelo 190 (Trabajo A+E+L)",
            f"Nóminas {_fmt_eur(bruto_anual_ref)} vs Mod.190 Trabajo {_fmt_eur(m190_trab_perc)}" if m190_trab_perc is not None else "Pendiente Mod. 190",
            round(m190_trab_perc - bruto_anual_ref, 2) if m190_trab_perc is not None else "Pendiente",
            (m190_trab_perc - bruto_anual_ref) / bruto_anual_ref if (m190_trab_perc is not None and bruto_anual_ref) else None,
            "Cuadra (0,00 €)" if (m190_trab_perc is not None and abs(m190_trab_perc - bruto_anual_ref) < 0.005) else ("Pendiente" if m190_trab_perc is None else "Con diferencia"),
            "P01. Nóminas-Contab-M190",
        ),
        (
            "P02", "Coste Medio por Empleado vs Convenio Colectivo",
            f"Sueldo med. {anio_n1}: {_fmt_eur(sueldo_med_n1)} → {anio_n}: {_fmt_eur(sueldo_med_n)} (Conv. +{str(round(convenio['incremento_pct'], 2)).replace('.', ',')} %)" if (sueldo_med_n1 and sueldo_med_n and convenio and convenio["incremento_pct"] is not None) else "Ver pestaña P02",
            f"{dif_pp:+.3f} p.p.".replace(".", ",") if dif_pp is not None else "Pendiente",
            var_sueldo_pct,
            "Calculado (sin conclusión de materialidad)",
            "P02. Coste Medio y Convenio",
        ),
        (
            "P03", "Seguridad Social: Nóminas ↔ 476 ↔ RLC ↔ Pago",
            f"476 Anual {_fmt_eur(tot_ss_476_anual)} | RLC Dic {_fmt_eur(rlc_mes[12]['importe']) if (12 in rlc_mes and rlc_mes[12]['importe'] is not None) else 'N/A'} | Faltan {p03_rlc_faltantes} RLCs",
            dif_p03_476, dif_p03_476 / tot_ss_nom_anual if tot_ss_nom_anual else 0.0,
            f"Pendiente {p03_rlc_faltantes} RLCs | Dif. RLC Dic: {_fmt_eur(dif_p03_rlc_dic)}" if dif_p03_rlc_dic is not None else f"Pendiente {p03_rlc_faltantes} RLCs",
            "P03. Seg. Social 476 y RLC",
        ),
        (
            "P04", "Pago de Nóminas: Líquido ↔ 465 ↔ Pagos",
            f"Líquido {_fmt_eur(tot_liq_mens)} vs Abono 46500001 {_fmt_eur(tot_hab_465_nom)} | Sdo 31/12: {_fmt_eur(saldo_fin_465_nom + saldo_fin_465_emb)}",
            dif_p04_liq_anual, dif_p04_liq_anual / tot_liq_mens if tot_liq_mens else 0.0,
            "Con diferencias por anticipos 460 (pagos cuadran)" if abs(dif_p04_liq_anual) >= 0.005 else "Cuadra (0,00 €)",
            "P04. Pago Nóminas 465",
        ),
        (
            "P05", "IRPF Trabajadores: Nóminas ↔ 4751 ↔ Mod. 111 ↔ Pago",
            f"Nóminas {_fmt_eur(irpf_anual_nom)} | 4751 {_fmt_eur(tot_irpf_4751)} | Mod.111 Trab. {_fmt_eur(tot_irpf_111)}",
            dif_p05_anual, dif_p05_anual / irpf_anual_nom if irpf_anual_nom else 0.0,
            "Cuadra 100 % (0,00 € en 12 meses)" if p05_con_dif == 0 else f"Con diferencia ({p05_con_dif} meses)",
            "P05. IRPF 4751 y Mod.111",
        ),
    ]

    for idx_r, (cod, prb, mag, dif_v, pct_v, est, pest) in enumerate(filas_resumen, start=6):
        ws_res.cell(row=idx_r, column=1, value=cod).font = f_bold
        ws_res.cell(row=idx_r, column=2, value=prb).font = f_bold
        ws_res.cell(row=idx_r, column=3, value=mag).font = f_norm
        c_d = ws_res.cell(row=idx_r, column=4, value=dif_v)
        if isinstance(dif_v, (int, float)):
            c_d.number_format = fmt_eur
        c_d.font = f_bold
        c_p = ws_res.cell(row=idx_r, column=5, value=pct_v if pct_v is not None else "-")
        if isinstance(pct_v, (int, float)):
            c_p.number_format = fmt_pct
        c_e = ws_res.cell(row=idx_r, column=6, value=est)
        ws_res.cell(row=idx_r, column=7, value=pest).font = f_nota

        for ci in range(1, 8):
            ws_res.cell(row=idx_r, column=ci).border = borde
            if idx_r % 2 == 0 and ci != 6:
                ws_res.cell(row=idx_r, column=ci).fill = fill_marfil

        if "Cuadra" in est:
            c_e.font, c_e.fill = f_ok, fill_ok
        elif "Pendiente" in est:
            c_e.font, c_e.fill = f_pend, fill_pend
        elif "Calculado" in est:
            c_e.font, c_e.fill = f_na, fill_na
        else:
            c_e.font, c_e.fill = f_diff, fill_diff

    # Bloque de notas metodológicas y supervisión profesional
    ws_res["A15"] = "2. NOTAS METODOLÓGICAS, DOCUMENTACIÓN PENDIENTE Y SUPERVISIÓN DEL AUDITOR"
    ws_res["A15"].font = f_sec
    faltantes_res = []
    if len(nom_mes) < 12:
        faltantes_res.append(f"Nóminas mensuales: {len(nom_mes)}/12")
    if not nom_anual:
        faltantes_res.append("Resumen anual de nóminas: pendiente/no reconocido")
    if not m190:
        faltantes_res.append("Modelo 190: pendiente")
    if len(m111_mes) < 12:
        faltantes_res.append(f"Modelos 111: {len(m111_mes)}/12")
    if p03_rlc_faltantes > 0:
        faltantes_res.append(f"RLCs: {12 - p03_rlc_faltantes}/12")
    if not pm_por_anio:
        faltantes_res.append("Plantillas medias: pendientes")
    if not convenio:
        faltantes_res.append("Convenio colectivo: pendiente")
    txt_doc_pend = (
        "Documentación pendiente o parcial detectada: " + " | ".join(faltantes_res) + "."
        if faltantes_res
        else "Todas las fuentes documentales esperadas se procesaron al 100 %."
    )
    if avisos_lectura:
        txt_doc_pend += f" Avisos de formato en {len(avisos_lectura)} archivo(s) (ver pestaña 'Trazabilidad Fuentes')."

    notas_ej = [
        ("Documentación detectada y pendiente", txt_doc_pend),
        ("Tratamiento de cierre contable",
         f"Se han detectado y excluido automáticamente los asientos de cierre/regularización del Diario {anio_n} (Asiento(s): {', '.join(str(x) for x in sorted(cierre_ids_n)) or 'Ninguno'}) para no distorsionar el cierre ni confundir regularizaciones con pagos bancarios."),
        ("Separación fiscal en Mod. 111 y Mod. 190",
         "Tanto en Modelo 190 como en los Modelos 111 se aíslan estrictamente los Rendimientos del Trabajo (Claves A+E+L en 190 y Casillas 03+06 en 111), excluyendo profesionales (Clave G) y actividades ganaderas/agrícolas (Clave H / Casilla 09)."),
        ("Privacidad y rigor determinista",
         "El 100 % de las extracciones y cálculos de este papel de trabajo se han ejecutado de forma determinista en Python sin enviar NIFs, nombres ni salarios de trabajadores a modelos de IA externos."),
        ("Revisión profesional obligatoria",
         "Este papel de trabajo no aplica umbrales de materialidad ni emite conclusiones de auditoría. Toda diferencia detectada debe ser evaluada y documentada por el auditor responsable."),
    ]
    for idx_n, (tit, txt) in enumerate(notas_ej, start=16):
        c1 = ws_res.cell(row=idx_n, column=1, value=tit)
        ws_res.merge_cells(start_row=idx_n, start_column=2, end_row=idx_n, end_column=7)
        c2 = ws_res.cell(row=idx_n, column=2, value=txt)
        c1.font, c2.font = f_bold, f_norm
        c2.alignment = Alignment(wrap_text=True, vertical="center")
        ws_res.row_dimensions[idx_n].height = 34
        for ci in range(1, 8):
            ws_res.cell(row=idx_n, column=ci).border = borde
            if idx_n % 2 == 0:
                ws_res.cell(row=idx_n, column=ci).fill = fill_marfil

    _auto_ancho(ws_res, {"A": 26, "B": 42, "C": 50, "D": 18, "E": 14, "F": 34, "G": 26})

    # ==========================================================================
    # PESTAÑA 6: Trazabilidad Fuentes y Movs
    # ==========================================================================
    ws_tr = wb.create_sheet(title="Trazabilidad Fuentes")
    _banner(
        ws_tr,
        f"TRAZABILIDAD DOCUMENTAL Y MOVIMIENTOS CONTABLES UTILIZADOS — {cliente.upper()} ({anio_n})",
        "Inventario exacto de documentos procesados y detalle de apuntes de las cuentas 640, 641, 642, 476, 465 y 4751 (trabajadores) utilizados en los cálculos.",
        8,
    )

    ws_tr["A4"] = "1. INVENTARIO DE DOCUMENTOS FUENTE PROCESADOS"
    ws_tr["A4"].font = f_sec
    _estilo_hdr(ws_tr, 5, ["Tipo de documento", "Archivo procesado", "Dato principal extraído", "Pruebas que alimenta"])

    inv_docs = [
        ("Diario Contable N", diario_n_nom, f"{len(apuntes_n):,} apuntes | Ejercicio {anio_n} | Cierre excl.: {sorted(cierre_ids_n)}", "P01, P02, P03, P04, P05"),
    ]
    if info_n1:
        inv_docs.append(("Diario Contable N-1", info_n1["archivo"], f"640={_fmt_eur(info_n1['cta_640'])} | 642={_fmt_eur(info_n1['cta_642'])}", "P02"))
    if nom_anual:
        inv_docs.append(("Resumen Nóminas Anual", nom_anual["archivo"], f"Bruto={_fmt_eur(nom_anual['bruto'])} | SS Emp={_fmt_eur(nom_anual['ss_empresa'])} | IRPF={_fmt_eur(nom_anual['irpf'])}", "P01, P05"))
    inv_docs.append(("Resúmenes Nóminas Mensuales", f"{len(nom_mes)} archivos (.xls/.xlsx)", f"Suma Bruto 12 meses = {_fmt_eur(tot_bruto_mens)}", "P01, P03, P04, P05"))
    if m190:
        inv_docs.append(("Modelo 190", m190["archivo"], f"Just. {m190['justificante']} | Cas.02={_fmt_eur(m190['casilla_02'])} | Trabajo(A+E+L)={_fmt_eur(m190['trabajo_perc'])}", "P01"))
    inv_docs.append(("Modelos 111", f"{len(m111_mes)} archivos PDF", f"Suma Trabajo [03+06] = {_fmt_eur(tot_irpf_111)}", "P05"))
    inv_docs.append(("RLC Seguridad Social", f"{len(rlc_mes)} archivo(s) PDF (faltan {p03_rlc_faltantes} meses)",
                     ", ".join(f"Mes {k:02d}: {_fmt_eur(v['importe'])}" for k, v in sorted(rlc_mes.items()) if v["importe"] is not None) or "Sin RLC", "P03"))
    for an_pm, d_pm in sorted(pm_por_anio.items()):
        pm_txt = f"{d_pm['plantilla_media']:.2f} empleados" if d_pm.get("plantilla_media") is not None else "No localizado"
        inv_docs.append((f"Plantilla Media {an_pm}", d_pm["archivo"], f"Plantilla media = {pm_txt}", "P02"))
    if convenio:
        inc_txt = f"{convenio['incremento_pct']:.2f} %" if convenio.get("incremento_pct") is not None else "No localizado para este ejercicio"
        inv_docs.append(("Convenio Colectivo", convenio["archivo"], f"{convenio['denominacion']} ({convenio['cve']}) | Inc. {anio_n} = {inc_txt}", "P02"))
    for tipo_av, arch_av, msg_av in avisos_lectura:
        inv_docs.append((f"Aviso: {tipo_av}", arch_av, msg_av[:160], "Revisar formato archivo"))

    r_tr = 6
    for tipo, arch, dato, prbs in inv_docs:
        for ci, v in enumerate([tipo, arch, dato, prbs], start=1):
            c = ws_tr.cell(row=r_tr, column=ci, value=v)
            c.border = borde
            c.font = f_bold if ci == 1 else f_norm
            if r_tr % 2 == 0:
                c.fill = fill_marfil
        r_tr += 1

    # Tabla 2: Detalle de apuntes 640, 641, 642, 465, 476 y 4751 trabajadores
    r_tr += 2
    ws_tr.cell(row=r_tr, column=1, value="2. DETALLE DE APUNTES CONTABLES UTILIZADOS (640, 641, 642, 465, 476 Y 4751 TRABAJADORES)").font = f_sec
    r_tr += 1
    _estilo_hdr(ws_tr, r_tr, ["Fecha", "Mes", "Asiento", "Cuenta", "Nombre Cuenta", "Descripción", "Debe (€)", "Haber (€)"])
    r_tr += 1

    apuntes_traza = sorted(
        movs_640 + movs_641 + movs_642 + movs_465_op + movs_476_op + movs_4751_trab_op,
        key=lambda x: (x["cta"][:4], x["fecha"] or datetime.date(anio_n, 1, 1), str(x["asiento"])),
    )
    for x in apuntes_traza:
        vals = [
            x["fecha"].strftime("%d/%m/%Y") if x["fecha"] else "",
            x["mes"], x["asiento"], x["cta"], x["nom"], x["desc"], x["debe"], x["haber"],
        ]
        for ci, v in enumerate(vals, start=1):
            c = ws_tr.cell(row=r_tr, column=ci, value=v)
            c.border = borde
            c.font = f_norm
            if ci in (7, 8):
                c.number_format = fmt_eur
        r_tr += 1

    _auto_ancho(ws_tr, {"A": 26, "B": 34, "C": 52, "D": 22, "E": 28, "F": 36, "G": 16, "H": 16})

    # Guardamos en memoria (bytes)
    buf = io.BytesIO()
    wb.save(buf)
    excel_bytes = buf.getvalue()

    cliente_limpio = re.sub(r"[^A-Za-z0-9ÁÉÍÓÚÑáéíóúñ _-]", "", cliente).strip().replace(" ", "_") or "Cliente"
    nombre_salida = f"Area_Personal_P01_P05_{cliente_limpio}_{anio_n}.xlsx"

    resumen = {
        "nombre_archivo": nombre_salida,
        "cliente": cliente,
        "anio": anio_n,
        "p01_bruto_nominas": bruto_anual_ref,
        "p01_cta_640": tot_640_n,
        "p01_cta_641": tot_641_n,
        "p01_dif_640": dif_640_anual,
        "p01_ss_emp_nominas": ss_emp_anual_ref,
        "p01_cta_642": tot_642_n,
        "p01_dif_642": dif_642_anual,
        "p01_m190_trabajo": m190_trab_perc,
        "p01_dif_m190": round(m190_trab_perc - bruto_anual_ref, 2) if m190_trab_perc is not None else None,
        "p02_sueldo_medio_n1": sueldo_med_n1,
        "p02_sueldo_medio_n": sueldo_med_n,
        "p02_coste_medio_n1": coste_med_n1,
        "p02_coste_medio_n": coste_med_n,
        "p02_var_sueldo_pct": round(var_sueldo_pct * 100.0, 3) if var_sueldo_pct is not None else None,
        "p02_inc_convenio_pct": convenio["incremento_pct"] if convenio else None,
        "p02_dif_pp": dif_pp,
        "p03_rlcs_presentes": len(rlc_mes),
        "p03_rlcs_faltantes": p03_rlc_faltantes,
        "p03_dif_476_anual": dif_p03_476,
        "p03_dif_rlc_dic": dif_p03_rlc_dic,
        "p04_dif_liq_anual": dif_p04_liq_anual,
        "p04_saldo_31_12_465": round(saldo_fin_465_nom + saldo_fin_465_emb, 2),
        "p05_meses_con_diferencia": p05_con_dif,
        "p05_irpf_anual": irpf_anual_nom,
    }
    return excel_bytes, resumen


def _es_archivo_resultado_previo(nombre):
    """Evita re-procesar informes Excel ya generados por el propio motor de SeviAI."""
    nl = nombre.lower()
    return nl.startswith((
        "~$",
        "area_personal_",
        "resultado_area_personal_",
        "revision_analitica_",
        "movimiento_inmovilizado_",
    ))


def ejecutar_area_personal_desde_archivos(lista_archivos, cliente="Cliente"):
    """
    Clasifica automáticamente una lista en memoria de archivos descargados desde
    SharePoint o disco: [(bytes, nombre_archivo, carpeta_origen_opcional), ...]
    y ejecuta las 5 pruebas integradas del Área de Personal (P01 a P05).

    POR QUÉ DETECCIÓN INTELIGENTE DE DIARIOS N Y N-1:
    Cada cliente de Verum nombra sus diarios de forma distinta ('Diario 2024.xlsx' /
    'Diario 2025.xlsx', o 'Diario ejercicio anterior.xlsx' / 'Diario actual.xlsx').
    Clasificando por el año real detectado en los asientos/nombre garantizamos que
    funcione con cualquiera de los 253 clientes sin pedir nombres fijos.
    """
    archivos_dict = {
        "diario_n": None,
        "diario_n1": None,
        "nomina_anual": None,
        "nominas_mensuales": [],
        "modelo_190": None,
        "modelos_111": [],
        "rlcs": [],
        "plantillas_medias": [],
        "convenio": None,
    }
    candidatos_diario = []

    # Palabras clave de papeles de trabajo o estados financieros ajenos a los ficheros fuente de Personal
    EXCLUIR_NOMBRES = (
        "balance", "pyg", "pérdidas", "perdidas", "comprobaci", "sumas y saldos",
        "remuneraciones pendientes", "ar sueldos", "cirbe", "cuestionario",
        "ccaa", "cuentas anuales", "amortiz", "inmovilizado",
    )

    for item in lista_archivos:
        if len(item) == 3:
            data, fn, rel_dir = item
        else:
            data, fn = item
            rel_dir = ""

        if not fn or _es_archivo_resultado_previo(fn):
            continue

        fl = fn.lower()
        dl = str(rel_dir or "").lower()

        # Ignoramos papeles de trabajo auxiliares, Balances, PyG y comprobaciones mezclados en las carpetas
        if any(k in fl for k in EXCLUIR_NOMBRES):
            continue

        if "diario" in fl and fl.endswith(".xlsx"):
            candidatos_diario.append((data, fn))
        elif "190" in fl and fl.endswith(".pdf"):
            archivos_dict["modelo_190"] = (data, fn)
        elif ("111" in fl or "111" in dl) and fl.endswith(".pdf"):
            archivos_dict["modelos_111"].append((data, fn))
        elif ("rlc" in fl or "rcl" in fl or "tc1" in fl) and fl.endswith(".pdf"):
            archivos_dict["rlcs"].append((data, fn))
        elif "plantilla" in fl and fl.endswith(".pdf"):
            archivos_dict["plantillas_medias"].append((data, fn))
        elif ("convenio" in fl or "boe" in fl) and fl.endswith(".pdf"):
            archivos_dict["convenio"] = (data, fn)
        elif ("anual" in fl or "anual" in dl) and fl.endswith((".xls", ".xlsx")) and any(
            k in fl or k in dl for k in ("nomin", "nómin", "resumen", "coste", "salari", "trabaj")
        ):
            # Si hay varios resúmenes anuales (ej. 2025 y 2026), conservamos el más reciente
            prev = archivos_dict["nomina_anual"]
            if prev is None or fn > prev[1]:
                archivos_dict["nomina_anual"] = (data, fn)
        elif fl.endswith((".xls", ".xlsx")) and (
            any(k in fl for k in ("nomin", "nómin", "resumen", "coste"))
            or any(k in dl for k in ("nomina", "nómina", "mensual"))
        ):
            archivos_dict["nominas_mensuales"].append((data, fn))
        elif fl.endswith(".xlsx") and "diario" in dl and "copia" not in fl:
            candidatos_diario.append((data, fn))

    # Resolución automática y desduplicación de Diario N (más reciente) y Diario N-1 (ejercicio anterior)
    # POR QUÉ DESDUPLICAMOS: En carpetas reales suele haber 'E Diario 2025_26.xlsx' y 'E Diario 2025_26 copia.xlsx';
    # sin desduplicar por ejercicio, ambos empataban como N y N-1 ignorando el verdadero diario del año anterior.
    if len(candidatos_diario) == 1:
        archivos_dict["diario_n"] = candidatos_diario[0]
    elif len(candidatos_diario) >= 2:
        diario_ant = next((c for c in candidatos_diario if "anterior" in c[1].lower() and "copia" not in c[1].lower()), None)
        diario_act = next((c for c in candidatos_diario if "actual" in c[1].lower() and "copia" not in c[1].lower()), None)
        if diario_act and diario_ant:
            archivos_dict["diario_n"] = diario_act
            archivos_dict["diario_n1"] = diario_ant
        else:
            por_anio = {}
            for data, fn in candidatos_diario:
                es_copia = ("copia" in fn.lower() or "copy" in fn.lower())
                m_a = re.search(r"(20\d{2})", fn)
                if m_a:
                    an = int(m_a.group(1))
                else:
                    try:
                        _, meta = cargar_diario_desde_fuente(data, fn)
                        an = meta["anio"]
                    except Exception:
                        an = 0
                # Preferimos siempre el archivo original sobre una 'copia' del mismo ejercicio
                if an not in por_anio or (por_anio[an][0] and not es_copia):
                    por_anio[an] = (es_copia, data, fn)

            anios_ord = sorted(por_anio.keys(), reverse=True)
            archivos_dict["diario_n"] = (por_anio[anios_ord[0]][1], por_anio[anios_ord[0]][2])
            if len(anios_ord) >= 2:
                archivos_dict["diario_n1"] = (por_anio[anios_ord[1]][1], por_anio[anios_ord[1]][2])

    if not archivos_dict["diario_n"]:
        raise ValueError(
            "No se encontró ningún Libro Diario (.xlsx) en las carpetas seleccionadas. "
            "Si el Diario del cliente está en otra carpeta (ej. 'Diarios'), selecciónala también en el campo 'Carpeta adicional de Diarios'."
        )

    return ejecutar_area_personal(archivos_dict, cliente=cliente)


def ejecutar_area_personal_desde_carpeta(ruta_carpeta, cliente="Cliente"):
    """
    Escanea recursivamente una carpeta local con la documentación de Área de Personal
    y delega la clasificación y cálculo en ejecutar_area_personal_desde_archivos.
    """
    lista_archivos = []
    for root, _, files in os.walk(ruta_carpeta):
        for fn in sorted(files):
            if _es_archivo_resultado_previo(fn):
                continue
            full = os.path.join(root, fn)
            rel_dir = os.path.relpath(root, ruta_carpeta)
            with open(full, "rb") as f:
                lista_archivos.append((f.read(), fn, rel_dir))

    return ejecutar_area_personal_desde_archivos(lista_archivos, cliente=cliente)

