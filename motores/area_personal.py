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
def _leer_hoja_excel_matriz(contenido_bytes, nombre_archivo, hoja_preferida=None):
    """Lee una hoja de .xls/.xlt/.xlsx en memoria devolviendo (nombre_hoja, matriz_filas, lista_hojas)."""
    ext = os.path.splitext(nombre_archivo.lower())[1]
    if ext in (".xls", ".xlt"):
        wb = xlrd.open_workbook(file_contents=contenido_bytes)
        nombres = wb.sheet_names()
        sh_name = nombres[0]
        if hoja_preferida:
            for nm in nombres:
                if hoja_preferida.lower() in nm.lower():
                    sh_name = nm
                    break
        sh = wb.sheet_by_name(sh_name)
        filas = [[sh.cell_value(r, c) for c in range(sh.ncols)] for r in range(sh.nrows)]
        return sh_name, filas, nombres
    wb = openpyxl.load_workbook(io.BytesIO(contenido_bytes), data_only=True, read_only=True)
    nombres = list(wb.sheetnames)
    sh_name = nombres[0]
    if hoja_preferida:
        for nm in nombres:
            if hoja_preferida.lower() in nm.lower():
                sh_name = nm
                break
    sh = wb[sh_name]
    filas = [list(row) for row in sh.iter_rows(values_only=True)]
    wb.close()
    return sh_name, filas, nombres


def _parsear_resumen_nomina_totales_vertical(filas, nombre_archivo, nombre_hoja):
    """
    Lee el formato de Resumen Contable y de Costes multipestaña (pestaña 'Totales',
    bloque 'TOTALES EMPRESA') donde cada concepto viene en fila vertical y su
    importe total en la columna 2 (ej. A3Nom / Sage Despachos).
    """
    periodo_txt = ""
    en_empresa = False
    bruto = 0.0
    irpf = 0.0
    liquido = 0.0
    ss_trabajador = 0.0
    ss_emp_bruta = 0.0
    ss_acc_emp = 0.0
    prestaciones = 0.0
    total_coste_ss = None
    embargo = 0.0
    anticipo = 0.0
    indemniz = 0.0
    encontrado_dev = False

    for idx, row in enumerate(filas):
        c0 = str(row[0] or "").strip() if len(row) > 0 else ""
        c1_raw = row[1] if len(row) > 1 else None
        c0u = c0.upper()

        if c0u == "PROCESO" and c1_raw:
            periodo_txt = str(c1_raw).strip()
            continue
        if "TOTALES EMPRESA" in c0u:
            en_empresa = True
            continue
        if "TOTALES DELEGACIONES" in c0u or "TOTALES CENTROS" in c0u:
            if encontrado_dev:
                break
            en_empresa = False
            continue

        # Si el archivo no trae literal 'TOTALES EMPRESA' pero sí 'TOTAL DEVENGOS', también lo leemos
        if not en_empresa and "TOTAL DEVENGOS" not in c0u:
            continue

        val = round(_parse_es_num(c1_raw), 2)
        if "TOTAL DEVENGOS" in c0u:
            bruto = val
            encontrado_dev = True
            en_empresa = True
        elif "TOTAL LIQUIDO" in c0u or "TOTAL LÍQUIDO" in c0u:
            liquido = val
        elif "RETEN.IRPF" in c0u or "RETENCION IRPF" in c0u or "I.R.P.F" in c0u:
            irpf = round(irpf + abs(val), 2)
        elif any(k in c0u for k in ("DTO.C.COM", "DTO.ACC", "DTO.MEI", "DTO.DESE", "DTO.FOR", "SEG.SOC.TRAB", "CUOTA OBRERA")):
            ss_trabajador = round(ss_trabajador + abs(val), 2)
        elif "COSTE S.S. EMPR" in c0u or "COSTE SS EMPR" in c0u:
            ss_emp_bruta = round(ss_emp_bruta + abs(val), 2)
        elif "COSTE ACC. EMPR" in c0u:
            ss_acc_emp = round(ss_acc_emp + abs(val), 2)
        elif "PRESTACIONES" in c0u and "TOTAL" not in c0u:
            prestaciones = round(prestaciones + abs(val), 2)
        elif "TOTAL COSTE S.S" in c0u or "TOTAL COSTE SS" in c0u:
            total_coste_ss = val
        elif "EMB.SALAR" in c0u or "EMBARGO" in c0u:
            embargo = round(embargo + abs(val), 2)
        elif "ANTICIPO" in c0u:
            anticipo = round(anticipo + abs(val), 2)
        elif "INDEMNIZ" in c0u:
            indemniz = round(indemniz + abs(val), 2)

    if not encontrado_dev:
        return None

    ss_empresa = round(total_coste_ss, 2) if total_coste_ss is not None else round(ss_emp_bruta + ss_acc_emp - prestaciones, 2)
    return {
        "archivo": nombre_archivo,
        "hoja": nombre_hoja,
        "periodo": periodo_txt,
        "fila_total": 0,
        "bruto": round(bruto, 2),
        "ss_empresa": round(ss_empresa, 2),
        "ss_trabajador": round(ss_trabajador, 2),
        "ss_total": round(ss_empresa + ss_trabajador, 2),
        "irpf": round(irpf, 2),
        "liquido": round(liquido, 2),
        "embargo": round(embargo, 2),
        "anticipo": round(anticipo, 2),
        "indemniz": round(indemniz, 2),
        "especie": 0.0,
    }


def _parsear_resumen_nomina_excel(contenido_bytes, nombre_archivo):
    """
    Extrae los totales de un resumen contable de nóminas (.xls o .xlsx).
    Soporta los dos grandes formatos reales de los ERP de nóminas en España:
      1. Formato vertical multipestaña con pestaña 'Totales' ('TOTALES EMPRESA'
         con TOTAL DEVENGOS, TOTAL COSTE S.S., TOTAL LIQUIDO, RETEN.IRPF...).
      2. Formato horizontal por columnas (BRUTO, C.OBRERA, I.R.P.F., LÍQUIDO,
         C.EMPRESA) con fila final 'TOTAL EMPRESA'.
    """
    # 1. Intentamos primero la pestaña 'Totales' si existe (formato A3Nom / Sage multipestaña)
    sh_tot, filas_tot, hojas = _leer_hoja_excel_matriz(contenido_bytes, nombre_archivo, hoja_preferida="Totales")
    res_vert = _parsear_resumen_nomina_totales_vertical(filas_tot, nombre_archivo, sh_tot)
    if res_vert is not None:
        return res_vert

    # 2. Si no es formato vertical, leemos la primera hoja en formato horizontal por cabeceras
    _, filas, _ = _leer_hoja_excel_matriz(contenido_bytes, nombre_archivo, hoja_preferida=None)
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

    bruto = _get("bruto")
    ss_empresa = abs(_get("ss_empresa"))
    ss_trabajador = abs(_get("ss_trabajador"))
    irpf = abs(_get("irpf"))
    liquido = _get("liquido")
    embargo = abs(_get("embargo"))
    especie = abs(_get("especie"))
    anticipo = abs(_get("anticipo"))

    return {
        "archivo": nombre_archivo,
        "hoja": hojas[0] if hojas else "",
        "periodo": "",
        "fila_total": fila_tot_idx + 1,
        "bruto": round(bruto, 2),
        "ss_empresa": round(ss_empresa, 2),
        "ss_trabajador": round(ss_trabajador, 2),
        "ss_total": round(ss_empresa + ss_trabajador, 2),
        "irpf": round(irpf, 2),
        "liquido": round(liquido, 2),
        "embargo": round(embargo, 2),
        "anticipo": round(anticipo, 2),
        "indemniz": 0.0,
        "especie": round(especie, 2),
    }


def _parsear_ficha_historica_excel(contenido_bytes, nombre_archivo):
    """
    Lee una 'Ficha Histórica' de acumulados mensuales por trabajador (.xlt/.xls/.xlsx)
    donde cada trabajador tiene bloque de filas (DEVENGOS, RETEN.IRPF, DTO.*,
    TOTAL LIQUI, COSTE, ANTICIPO, EMB.SALAR.) y columnas de Enero a Diciembre.
    Devuelve: (anio_ficha, {mes_int: {bruto, ss_empresa, ss_trabajador, ss_total, irpf, liquido, embargo, anticipo, archivo}}).
    """
    _, filas, _ = _leer_hoja_excel_matriz(contenido_bytes, nombre_archivo, hoja_preferida=None)
    anio_ficha = None
    col_mes = {}  # col_idx -> mes 1..12
    meses_hdr = {
        "enero": 1, "febrero": 2, "marzo": 3, "abril": 4, "mayo": 5, "junio": 6,
        "julio": 7, "agosto": 8, "sept": 9, "octub": 10, "noviem": 11, "diciem": 12,
    }
    acum = defaultdict(lambda: {
        "archivo": nombre_archivo, "bruto": 0.0, "ss_empresa": 0.0, "coste_total": 0.0, "ss_trabajador": 0.0,
        "ss_total": 0.0, "irpf": 0.0, "liquido": 0.0, "embargo": 0.0, "anticipo": 0.0, "especie": 0.0,
    })

    for row in filas:
        c0 = str(row[0] or "").strip() if len(row) > 0 else ""
        c0u = c0.upper()
        if anio_ficha is None and "FICHA DE ACUMULADOS" in c0u:
            m_a = re.search(r"(2[.\s]?\d{3})", c0)
            if m_a:
                anio_ficha = int(re.sub(r"\D", "", m_a.group(1)))
        if c0u == "CONCEPTO":
            col_mes = {}
            for ci, v in enumerate(row):
                vl = str(v or "").strip().lower()
                for kw, num_m in meses_hdr.items():
                    if vl.startswith(kw):
                        col_mes[ci] = num_m
                        break
            continue
        if not col_mes:
            continue

        campo = None
        if c0u == "DEVENGOS":
            campo = "bruto"
        elif "RETEN.IRPF" in c0u:
            campo = "irpf"
        elif c0u in ("DTO.C.COM", "DTO.ACC.", "DTO.MEI", "DTO.DESE", "DTO.FOR"):
            campo = "ss_trabajador"
        elif c0u == "TOTAL LIQUI":
            campo = "liquido"
        elif c0u == "COSTE":
            campo = "ss_empresa"
        elif c0u == "COSTE TOTAL":
            campo = "coste_total"
        elif "EMB.SALAR" in c0u:
            campo = "embargo"
        elif "ANTICIPO" in c0u:
            campo = "anticipo"

        if not campo:
            continue

        for ci, num_m in col_mes.items():
            if ci < len(row):
                v = round(_parse_es_num(row[ci]), 2)
                if abs(v) > 0.0001:
                    acum[num_m][campo] = round(acum[num_m][campo] + v, 2)

    if anio_ficha is None:
        m_fn = re.search(r"(20\d{2})", nombre_archivo)
        anio_ficha = int(m_fn.group(1)) if m_fn else None

    res = {}
    for m, d in acum.items():
        if abs(d["bruto"]) > 0.005 or abs(d["ss_empresa"]) > 0.005 or abs(d["liquido"]) > 0.005:
            # POR QUÉ USAMOS (COSTE TOTAL - DEVENGOS) CUANDO EXISTE:
            # En las fichas históricas (A3Nom/Sage), 'COSTE' recoge la SS empresa bruta
            # antes de descontar las prestaciones delegadas por IT/Accidente a cargo de la TGSS,
            # mientras que 'COSTE TOTAL' = DEVENGOS + SS empresa neta (coincide al céntimo con
            # el 'TOTAL COSTE S.S.' del Resumen Contable y de Costes y con las cuentas 642 y 476).
            if abs(d["coste_total"]) > 0.005:
                d["ss_empresa"] = round(d["coste_total"] - d["bruto"], 2)
            d["ss_total"] = round(d["ss_empresa"] + d["ss_trabajador"], 2)
            res[m] = d
    return anio_ficha, res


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

    anio_111 = None
    for x0, y0, t in items:
        # Ejercicio (arriba derecha, y ~ 95..135, x > 430)
        if 85 <= y0 <= 138 and x0 > 430 and re.match(r"^(20\d{2})$", t):
            anio_111 = int(t)
            continue
        # Periodo (arriba derecha, y ~ 95..135, x > 495)
        if 85 <= y0 <= 138 and x0 > 495 and re.match(r"^(0[1-9]|1[0-2]|[1-4]T)$", t):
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

    p2_txt = p2.get_text("text")
    doc.close()

    # Fallback para ejercicio y periodo si no coincidió por coordenada exacta (ej. '2025\n4T' tras MINISTERIO DE HACIENDA)
    if not casillas["periodo"] or anio_111 is None:
        m_ap = re.search(r"\b(20\d{2})\s*\n\s*(0[1-9]|1[0-2]|[1-4]T)\b", p2_txt)
        if m_ap:
            if anio_111 is None:
                anio_111 = int(m_ap.group(1))
            if not casillas["periodo"]:
                casillas["periodo"] = m_ap.group(2)
    if not casillas["periodo"]:
        m_fn_t = re.search(r"\b([1-4]T)\b", nombre_archivo, re.IGNORECASE)
        if m_fn_t:
            casillas["periodo"] = m_fn_t.group(1).upper()

    periodo_final = casillas["periodo"]
    es_trimestral = bool(re.match(r"^[1-4]T$", periodo_final))
    mes = int(periodo_final) if re.match(r"^(0[1-9]|1[0-2])$", periodo_final) else (
        None if es_trimestral else _detectar_mes_nombre_archivo(nombre_archivo)
    )
    trimestre = int(periodo_final[0]) if es_trimestral else None
    if not periodo_final and mes:
        periodo_final = f"{mes:02d}"
    total_ingresar = casillas["30"] or (_parse_es_num(m_imp1.group(1)) if m_imp1 else 0.0)

    return {
        "archivo": nombre_archivo,
        "anio": anio_111,
        "mes": mes,
        "trimestre": trimestre,
        "es_trimestral": es_trimestral,
        "periodo": periodo_final,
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

    # Periodo de liquidación ej: "12/2025 - 12/2025" o "09/2026 - 09/2026"
    mes = None
    anio = None
    periodo_str = ""
    m_per = re.search(r"(\d{2})/(\d{4})\s*-\s*(\d{2})/(\d{4})", txt)
    if m_per:
        mes = int(m_per.group(1))
        anio = int(m_per.group(2))
        periodo_str = f"{m_per.group(1)}/{m_per.group(2)}"
    else:
        mes = _detectar_mes_nombre_archivo(nombre_archivo)
        m_a = re.search(r"(20\d{2})", nombre_archivo)
        anio = int(m_a.group(1)) if m_a else None

    # LIQUIDO DE TOTALES (el número suele ir justo en la línea anterior o posterior)
    importe = None
    lineas = [l.strip() for l in txt.splitlines() if l.strip()]
    for i, l in enumerate(lineas):
        if "LIQUIDO DE TOTALES" in l.upper():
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
        "anio": anio,
        "mes": mes,
        "periodo": periodo_str,
        "importe": round(importe, 2) if importe is not None else None,
        "num_liquidacion": m_liq.group(1) if m_liq else "",
        "ccc": m_ccc.group(1) if m_ccc else "",
        "fecha_control": m_fecha.group(1) if m_fecha else "",
    }


def _parsear_plantilla_media_pdf(contenido_bytes, nombre_archivo):
    """
    Extrae el Número Medio de Trabajadores y ejercicio desde el informe de Plantilla Media de la TGSS.
    POR QUÉ USAMOS EL AÑO DE LA FECHA FINAL DEL PERIODO:
    En ejercicios naturales (01-01-2025 y 31-12-2025) ambos años coinciden (2025);
    en ejercicios partidos (01-10-2024 y 30-09-2025 -> ejercicio 2025; 01-10-2025 y
    30-09-2026 -> ejercicio 2026), el ejercicio contable es siempre el año de cierre.
    """
    doc = pymupdf.open(stream=contenido_bytes, filetype="pdf")
    txt = "\n".join(pg.get_text("text") for pg in doc)
    doc.close()

    anio = None
    periodo_txt = ""
    m_rango = re.search(
        r"(\d{2}[-/.]\d{2}[-/.](20\d{2}))\s+(?:y|a|al|-)\s+(\d{2}[-/.]\d{2}[-/.](20\d{2}))",
        txt,
        re.IGNORECASE,
    )
    if m_rango:
        anio = int(m_rango.group(4))
        periodo_txt = f"{m_rango.group(1)} a {m_rango.group(3)}"
    else:
        m_a = re.findall(r"(20\d{2})", nombre_archivo)
        if m_a:
            anio = int(m_a[-1])

    plantilla = None
    m_pm = re.search(
        r"(?:es\s*:\s*|n[uú]mero\s+medio[^\d]{0,80}|plantilla\s+media[^\d]{0,160}es\s*:\s*)(\d{1,5}[.,]\d{2})",
        txt,
        re.IGNORECASE,
    )
    if m_pm:
        plantilla = _parse_es_num(m_pm.group(1))
    else:
        lineas = [l.strip() for l in txt.splitlines() if l.strip()]
        for i, l in enumerate(lineas):
            if "TRABAJADORES EN ALTA" in l.upper() or "MEDIA" in l.upper() or "TOTAL" in l.upper():
                for j in range(max(0, i - 1), min(len(lineas), i + 5)):
                    m = re.match(r"^(\d{1,5},\d{2})\.?$", lineas[j])
                    if m:
                        plantilla = _parse_es_num(m.group(1))
                        break
            if plantilla is not None:
                break
        if plantilla is None:
            decs = re.findall(r"\b(\d{1,4},\d{2})\b", txt)
            if decs:
                plantilla = _parse_es_num(decs[-1])

    return {
        "archivo": nombre_archivo,
        "anio": anio,
        "periodo": periodo_txt,
        "plantilla_media": round(plantilla, 2) if plantilla is not None else None,
    }


def _parsear_convenio_pdf(contenido_bytes, nombre_archivo, anio_objetivo):
    """
    Extrae de forma determinista del PDF oficial del BOE/BOP los metadatos y
    porcentaje de incremento salarial aplicable al ejercicio auditado.
    """
    doc = pymupdf.open(stream=contenido_bytes, filetype="pdf")
    p1 = doc[0].get_text("text") if len(doc) > 0 else ""
    p2 = doc[1].get_text("text") if len(doc) > 1 else ""
    full_txt = "\n".join(pg.get_text("text") for pg in doc)
    num_pags = len(doc)
    doc.close()

    m_den = re.search(r"(Convenio colectivo[^\n\.”\"]+)", p1, re.IGNORECASE)
    m_cod = re.search(r"(?:c[oó]digo|n[uú]mero)\s+de\s+convenio(?:\s+colectivo)?\s*(?:n\.?º?)?\s*(\d{8,})", p1, re.IGNORECASE)
    m_cve = re.search(r"cve:\s*(BOE-[A-Z]-\d{4}-\d+)", full_txt, re.IGNORECASE)
    m_boe_fecha = re.search(r"((?:Lunes|Martes|Miércoles|Jueves|Viernes|Sábado|Domingo)[,\s]+\d{1,2}\s+de\s+[a-z]+\s+de\s+\d{4})", p1, re.IGNORECASE)
    m_res = re.search(r"(Resolución de \d{1,2} de [a-z]+ de \d{4}[^\n]+)", p1, re.IGNORECASE)
    m_vig = re.search(r"(?:vigencia[^\n\.]{0,120}|convenio[^\n]{0,80})(20\d{2})\s*[-–a]\s*(20\d{2})", p1 + "\n" + p2, re.IGNORECASE)

    inc_pct = None
    ref_articulo = ""

    def _buscar_inc_anio(an):
        pats = [
            (rf"Tabla\s+(?:definitiva|provisional|salarial)[^\n]{{0,40}}{an}\s*\((\d+(?:[.,]\d+)?)\s*%?\)", f"Tabla salarial {an}"),
            (rf"Para\s+el\s+(?:año\s+)?{an}[^%\n]{{0,120}}increment[a-záéíóú]*[^%\n]{{0,80}}(\d+(?:[.,]\d+)?)\s*%", f"Cláusula incremento salarial {an}"),
            (rf"Incremento\s+salarial\s+para\s+(?:el\s+)?{an}[^%\n]{{0,180}}(\d+(?:[.,]\d+)?)\s*%", f"Cláusula incremento salarial {an}"),
        ]
        for pat, etiq in pats:
            m = re.search(pat, full_txt, re.IGNORECASE)
            if m:
                return _parse_es_num(m.group(1)), etiq
        return None, ""

    inc_pct, ref_articulo = _buscar_inc_anio(anio_objetivo)
    if inc_pct is None:
        # En ejercicios partidos (ej. Oct 2025 – Sep 2026) o convenios en ultraactividad, probamos año anterior
        inc_prev, ref_prev = _buscar_inc_anio(anio_objetivo - 1)
        if inc_prev is not None:
            inc_pct = inc_prev
            ref_articulo = f"{ref_prev} (última tabla publicada en el convenio aportado; verificar actualización {anio_objetivo})"

    nota_ipc = ""
    if re.search(r"\bIPC\b", full_txt):
        m_ipc = re.search(r"(?:revisi[oó]n\s+salarial[^\n]*|\bIPC\b)[^\n]{0,180}(?:\n[^\n]{0,180})?", full_txt, re.IGNORECASE)
        nota_ipc = re.sub(r"\s+", " ", m_ipc.group(0)).strip()[:190] if m_ipc else "Incluye cláusula de revisión salarial por IPC."

    ambito = "Estatal" if "estatal" in (m_den.group(1).lower() if m_den else p1.lower()) else (
        "Provincial" if "provincia" in p1.lower() else "Ver texto del convenio"
    )
    pub = f"BOE ({m_cve.group(1)})" if m_cve else ("BOP / Boletín Oficial Provincial" if "boletín oficial" in p1.lower() else "Boletín oficial")

    return {
        "archivo": nombre_archivo,
        "denominacion": m_den.group(1).strip() if m_den else nombre_archivo,
        "codigo_convenio": m_cod.group(1) if m_cod else "No detectado",
        "ambito": ambito,
        "vigencia": f"{m_vig.group(1)}-{m_vig.group(2)}" if m_vig else "Ver vigencia del convenio",
        "articulo_tablas": ref_articulo or "Ver tablas salariales del documento",
        "publicacion_oficial": pub,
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
    cierre de balance en la fecha real de cierre del ejercicio (31/12 en ejercicios
    naturales o 30/09 / fecha_max en ejercicios partidos).
    """
    fechas_todas = [x["fecha"] for x in apuntes if x["fecha"]]
    if not fechas_todas:
        return set()
    fecha_cierre = max(fechas_todas)

    cierre_ids = set()
    por_asiento = defaultdict(list)
    for x in apuntes:
        por_asiento[x["asiento"]].append(x)

    for as_id, rows in por_asiento.items():
        en_fecha_cierre = any(r["fecha"] == fecha_cierre for r in rows)
        if not en_fecha_cierre:
            continue
        if any(r["es_apertura"] for r in rows):
            continue

        if any("cierre ejercicio" in r["desc"].lower() or "asiento de cierre" in r["desc"].lower() or "regulariz" in r["desc"].lower() for r in rows):
            cierre_ids.add(as_id)
            continue
        ctas_distintas = {r["cta"] for r in rows}
        tiene_129 = any(c.startswith("129") for c in ctas_distintas)
        tiene_g67 = any(c[:1] in ("6", "7") for c in ctas_distintas)
        if tiene_129 and tiene_g67 and len(ctas_distintas) >= 10:
            cierre_ids.add(as_id)
            continue
        if len(ctas_distintas) >= 25:
            cierre_ids.add(as_id)

    return cierre_ids


def _extraer_saldos_ejercicio_anterior(ruta_o_bytes, nombre_archivo):
    """
    Lee el diario del ejercicio anterior (N-1) para P02 (Recálculo SyS).
    Extrae 640, 641, 642 y 649 tanto de diarios completos (naturales o partidos)
    como de diarios parciales de cierre (como Roal 2024).
    """
    apuntes, meta = cargar_diario_desde_fuente(ruta_o_bytes, nombre_archivo)
    cierre_ids = _detectar_asientos_cierre(apuntes)

    meses_operativos = {
        (x["fecha"].year, x["fecha"].month) for x in apuntes
        if x["fecha"] and x["cta"].startswith(("640", "642")) and not _es_asiento_cierre_o_reg(x, cierre_ids) and not x["es_apertura"]
    }

    if len(meses_operativos) >= 6:
        s640 = round(sum(x["debe"] - x["haber"] for x in apuntes if x["cta"].startswith("640") and not _es_asiento_cierre_o_reg(x, cierre_ids)), 2)
        s641 = round(sum(x["debe"] - x["haber"] for x in apuntes if x["cta"].startswith("641") and not _es_asiento_cierre_o_reg(x, cierre_ids)), 2)
        s642 = round(sum(x["debe"] - x["haber"] for x in apuntes if x["cta"].startswith("642") and not _es_asiento_cierre_o_reg(x, cierre_ids)), 2)
        s649 = round(sum(x["debe"] - x["haber"] for x in apuntes if x["cta"].startswith("649") and not _es_asiento_cierre_o_reg(x, cierre_ids)), 2)
        metodo = f"Suma operativa anual de los {len(meses_operativos)} meses del diario N-1 (excl. cierre {sorted(cierre_ids)})."
        asientos_ref = "Diario completo N-1"
    else:
        reg_640 = [x for x in apuntes if x["cta"].startswith("640") and _es_asiento_cierre_o_reg(x, cierre_ids)]
        reg_641 = [x for x in apuntes if x["cta"].startswith("641") and _es_asiento_cierre_o_reg(x, cierre_ids)]
        reg_642 = [x for x in apuntes if x["cta"].startswith("642") and _es_asiento_cierre_o_reg(x, cierre_ids)]
        reg_649 = [x for x in apuntes if x["cta"].startswith("649") and _es_asiento_cierre_o_reg(x, cierre_ids)]

        s640 = round(sum(x["haber"] - x["debe"] for x in reg_640), 2)
        s641 = round(sum(x["haber"] - x["debe"] for x in reg_641), 2)
        s642 = round(sum(x["haber"] - x["debe"] for x in reg_642), 2)
        s649 = round(sum(x["haber"] - x["debe"] for x in reg_649), 2)
        as_ids = sorted({str(x["asiento"]) for x in (reg_640 + reg_642)})
        metodo = (
            f"El archivo '{nombre_archivo}' contiene solo el cierre; saldos anuales 640/641/642/649 "
            f"extraídos del asiento de regularización/cierre ({', '.join(as_ids)})."
        )
        asientos_ref = f"Asiento cierre {', '.join(as_ids)}"

    return {
        "anio": meta["anio"],
        "fecha_cierre": meta["fecha_max"],
        "archivo": nombre_archivo,
        "cta_640": s640,
        "cta_641": s641,
        "cta_642": s642,
        "cta_649": s649,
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
    # --- 3.1. Carga de Diario N y calendario dinámico del ejercicio ---
    diario_n_bytes, diario_n_nom = archivos_dict["diario_n"]
    apuntes_n, meta_n = cargar_diario_desde_fuente(diario_n_bytes, diario_n_nom)
    anio_n = meta_n["anio"]
    anio_n1 = anio_n - 1
    fecha_ini_n = meta_n["fecha_min"]
    fecha_fin_n = meta_n["fecha_max"]
    es_partido = meta_n.get("es_partido", not (fecha_ini_n.month == 1 and fecha_fin_n.month == 12))
    cierre_ids_n = _detectar_asientos_cierre(apuntes_n)

    # Construimos la secuencia cronológica real de los 12 meses del ejercicio (ej. Oct 2025..Sep 2026 o Ene..Dic 2025)
    mes_ini = fecha_ini_n.month
    meses_orden = [((mes_ini - 1 + i) % 12) + 1 for i in range(12)]
    mes_primero = meses_orden[0]
    mes_ultimo = meses_orden[-1]
    mes_anterior = {meses_orden[i]: meses_orden[i - 1] for i in range(1, 12)}
    mes_etiqueta = {}
    mes_anio = {}
    for i, m_num in enumerate(meses_orden):
        an_m = fecha_ini_n.year + ((mes_ini - 1 + i) // 12)
        mes_anio[m_num] = an_m
        mes_etiqueta[m_num] = f"{MESES_NOMBRE[m_num]} {an_m}" if es_partido else MESES_NOMBRE[m_num]
    rango_ej_txt = f"{fecha_ini_n.strftime('%d/%m/%Y')} a {fecha_fin_n.strftime('%d/%m/%Y')}"

    # --- 3.2. Carga de Diario N-1 ---
    info_n1 = None
    if archivos_dict.get("diario_n1"):
        b_n1, nom_n1 = archivos_dict["diario_n1"]
        info_n1 = _extraer_saldos_ejercicio_anterior(b_n1, nom_n1)

    avisos_lectura = []

    # --- 3.3. Carga de Nóminas Mensuales, Fichas Históricas y Resúmenes Anuales ---
    nom_mes = {}
    for b, n in archivos_dict.get("nominas_mensuales", []):
        m = _detectar_mes_nombre_archivo(n)
        if not m:
            continue
        try:
            nom_mes[m] = _parsear_resumen_nomina_excel(b, n)
        except Exception as exc:
            avisos_lectura.append(("Nómina mensual no leída", n, str(exc)))

    # Fichas Históricas mensuales (.xlt/.xls/.xlsx con desglose por trabajador Ene-Dic)
    fichas_procesadas = []
    for b, n in archivos_dict.get("fichas_historicas", []):
        try:
            an_f, meses_f = _parsear_ficha_historica_excel(b, n)
            if meses_f:
                fichas_procesadas.append((n, an_f, len(meses_f)))
                for m_f, datos_f in meses_f.items():
                    # Solo rellenamos el mes si corresponde al año de ese mes en el ejercicio (evita solapes)
                    if (an_f is None or mes_anio.get(m_f) == an_f) and m_f not in nom_mes:
                        nom_mes[m_f] = datos_f
        except Exception as exc:
            avisos_lectura.append(("Ficha histórica mensual no leída", n, str(exc)))

    # Resúmenes anuales (soporta 1 archivo en año natural o 2 archivos combinados en ejercicio partido)
    lista_anuales_raw = list(archivos_dict.get("nominas_anuales") or [])
    if archivos_dict.get("nomina_anual") and archivos_dict["nomina_anual"] not in lista_anuales_raw:
        lista_anuales_raw.append(archivos_dict["nomina_anual"])

    resumenes_anuales_ok = []
    for b_an, n_an in lista_anuales_raw:
        try:
            resumenes_anuales_ok.append(_parsear_resumen_nomina_excel(b_an, n_an))
        except Exception as exc:
            avisos_lectura.append(("Resumen anual nóminas no leído", n_an, str(exc)))

    nom_anual = None
    if len(resumenes_anuales_ok) == 1:
        nom_anual = resumenes_anuales_ok[0]
    elif len(resumenes_anuales_ok) >= 2:
        nom_anual = {
            "archivo": " + ".join(r["archivo"] for r in resumenes_anuales_ok),
            "hoja": resumenes_anuales_ok[0].get("hoja", ""),
            "periodo": " + ".join(r["periodo"] for r in resumenes_anuales_ok if r.get("periodo")),
            "fila_total": 0,
            "bruto": round(sum(r["bruto"] for r in resumenes_anuales_ok), 2),
            "ss_empresa": round(sum(r["ss_empresa"] for r in resumenes_anuales_ok), 2),
            "ss_trabajador": round(sum(r["ss_trabajador"] for r in resumenes_anuales_ok), 2),
            "ss_total": round(sum(r["ss_total"] for r in resumenes_anuales_ok), 2),
            "irpf": round(sum(r["irpf"] for r in resumenes_anuales_ok), 2),
            "liquido": round(sum(r["liquido"] for r in resumenes_anuales_ok), 2),
            "embargo": round(sum(r["embargo"] for r in resumenes_anuales_ok), 2),
            "anticipo": round(sum(r.get("anticipo", 0.0) for r in resumenes_anuales_ok), 2),
            "indemniz": round(sum(r.get("indemniz", 0.0) for r in resumenes_anuales_ok), 2),
            "especie": round(sum(r["especie"] for r in resumenes_anuales_ok), 2),
        }

    # --- 3.4. Carga de Modelo 190 ---
    m190 = None
    if archivos_dict.get("modelo_190"):
        b_190, n_190 = archivos_dict["modelo_190"]
        try:
            m190 = _parsear_modelo_190_pdf(b_190, n_190)
        except Exception as exc:
            avisos_lectura.append(("Modelo 190 no leído", n_190, str(exc)))

    # --- 3.5. Carga de Modelos 111 (Mensuales o Trimestrales) ---
    m111_mes = {}
    m111_trim = {}  # clave: numero trimestre 1..4
    for b, n in archivos_dict.get("modelos_111", []):
        try:
            info_111 = _parsear_modelo_111_pdf(b, n)
            if info_111.get("es_trimestral") and info_111.get("trimestre"):
                m111_trim[info_111["trimestre"]] = info_111
            elif info_111.get("mes"):
                m111_mes[info_111["mes"]] = info_111
        except Exception as exc:
            avisos_lectura.append(("Modelo 111 no leído", n, str(exc)))
    es_mod111_trimestral = bool(m111_trim) and not bool(m111_mes)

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
    movs_649 = _movs_prefijo(("649",))
    movs_476_op = _movs_prefijo(("476",))
    movs_476_ap = [x for x in apuntes_n if x["cta"].startswith("476") and x["es_apertura"]]
    movs_465_op = _movs_prefijo(("465",))
    movs_465_ap = [x for x in apuntes_n if x["cta"].startswith("465") and x["es_apertura"]]

    irpf_anual_ref = nom_anual["irpf"] if nom_anual else round(sum(d["irpf"] for d in nom_mes.values()), 2)
    ctas_4751_trab, resumen_4751_todas = _identificar_subcuenta_4751_trabajadores(apuntes_n, cierre_ids_n, irpf_anual_ref)
    movs_4751_trab_op = [x for x in _movs_prefijo(("4751",)) if x["cta"] in ctas_4751_trab]
    movs_4751_trab_ap = [x for x in apuntes_n if x["cta"] in ctas_4751_trab and x["es_apertura"]]

    # Agrupaciones mensuales para P01 y P02 (640, 641, 642, 649)
    cta640_mes = defaultdict(float)
    cta641_mes = defaultdict(float)
    cta642_mes = defaultdict(float)
    cta649_mes = defaultdict(float)
    as640_mes = defaultdict(list)
    as642_mes = defaultdict(list)

    for x in movs_640:
        cta640_mes[x["mes"]] = round(cta640_mes[x["mes"]] + x["neto"], 2)
        as_s = str(x["asiento"])
        if as_s not in as640_mes[x["mes"]]:
            as640_mes[x["mes"]].append(as_s)
    for x in movs_641:
        cta641_mes[x["mes"]] = round(cta641_mes[x["mes"]] + x["neto"], 2)
    for x in movs_642:
        cta642_mes[x["mes"]] = round(cta642_mes[x["mes"]] + x["neto"], 2)
        as_s = str(x["asiento"])
        if as_s not in as642_mes[x["mes"]]:
            as642_mes[x["mes"]].append(as_s)
    for x in movs_649:
        cta649_mes[x["mes"]] = round(cta649_mes[x["mes"]] + x["neto"], 2)

    tot_640_n = round(sum(cta640_mes.values()), 2)
    tot_641_n = round(sum(cta641_mes.values()), 2)
    tot_642_n = round(sum(cta642_mes.values()), 2)
    tot_649_n = round(sum(cta649_mes.values()), 2)

    # --- P03: 476 Seguridad Social (generación en mes M, cancelación en mes M+1 del ejercicio) ---
    ss476_gen_mes = defaultdict(float)
    ss476_gen_as = defaultdict(list)
    ss476_pag_mes = defaultdict(float)
    ss476_pag_fechas = defaultdict(list)
    ss476_pag_as = defaultdict(list)
    ss476_pag_notas = defaultdict(list)

    saldo_ap_476 = round(sum(x["haber"] - x["debe"] for x in movs_476_ap), 2)
    pago_ap_476 = 0.0
    pago_ap_476_refs = []

    for x in movs_476_op:
        if x["haber"] > 0:
            ss476_gen_mes[x["mes"]] = round(ss476_gen_mes[x["mes"]] + x["haber"], 2)
            as_s = str(x["asiento"])
            if as_s not in ss476_gen_as[x["mes"]]:
                ss476_gen_as[x["mes"]].append(as_s)
        if x["debe"] > 0:
            # El pago del primer mes del ejercicio cancela el saldo de apertura del último mes de N-1
            if x["mes"] == mes_primero:
                pago_ap_476 = round(pago_ap_476 + x["debe"], 2)
                pago_ap_476_refs.append(f"{x['fecha'].strftime('%d/%m/%Y') if x['fecha'] else ''} (As. {x['asiento']})")
            else:
                mes_dev = mes_anterior.get(x["mes"], x["mes"])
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
    pago_ap_476_ref = ", ".join(pago_ap_476_refs[:3])

    # --- P04: 465 Remuneraciones pendientes de pago (nóminas y embargos) ---
    ctas_465_embargo = {
        x["cta"] for x in movs_465_op if "embargo" in x["nom"].lower()
    }
    ctas_465_nomina = {x["cta"] for x in movs_465_op if x["cta"] not in ctas_465_embargo}

    p465_hab_nom = defaultdict(float)
    p465_hab_emb = defaultdict(float)
    p465_hab_as = defaultdict(list)
    p465_pag_nom = defaultdict(float)
    p465_pag_emb = defaultdict(float)
    p465_pag_fechas = defaultdict(list)
    p465_pag_as = defaultdict(list)
    p465_pag_count = defaultdict(int)
    p465_devol_notas = defaultdict(list)

    asientos_nomina_mes = defaultdict(set)
    for x in movs_465_op:
        if x["haber"] > 0:
            if "devl" in x["desc"].lower() or "devol" in x["desc"].lower():
                mes_dest = mes_anterior.get(x["mes"], x["mes"]) if (x["fecha"] and x["fecha"].day <= 10 and x["mes"] != mes_primero) else x["mes"]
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

    anticipos_460_mes = defaultdict(float)
    for x in apuntes_n:
        if x["cta"].startswith("460") and not x["es_apertura"] and not _es_asiento_cierre_o_reg(x, cierre_ids_n):
            if x["asiento"] in asientos_nomina_mes[x["mes"]]:
                anticipos_460_mes[x["mes"]] = round(anticipos_460_mes[x["mes"]] + (x["debe"] - x["haber"]), 2)

    for x in movs_465_op:
        if x["debe"] == 0:
            continue
        mes_pago = x["mes"]
        dia_pago = x["fecha"].day if x["fecha"] else 15
        mes_txt = _detectar_mes_en_texto(x["desc"])
        m_prev = mes_anterior.get(mes_pago)

        if x["cta"] in ctas_465_embargo:
            mes_dest = m_prev if (dia_pago <= 15 and m_prev is not None) else mes_pago
            p465_pag_emb[mes_dest] = round(p465_pag_emb[mes_dest] + x["debe"], 2)
        else:
            if mes_txt in (mes_pago, m_prev):
                mes_dest = mes_txt
            elif dia_pago <= 10 and m_prev is not None and any(k in x["desc"].lower() for k in ("dif", "noviembre", "agosto", "junio", "06", "agt")):
                mes_dest = m_prev
            elif dia_pago <= 5 and m_prev is not None and "finiqu" not in x["desc"].lower() and "extra" not in x["desc"].lower():
                mes_dest = m_prev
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

    saldo_fin_465_nom = round(
        sum(x["haber"] - x["debe"] for x in (movs_465_ap + movs_465_op) if x["cta"] in ctas_465_nomina), 2
    )
    saldo_fin_465_emb = round(
        sum(x["haber"] - x["debe"] for x in (movs_465_ap + movs_465_op) if x["cta"] in ctas_465_embargo), 2
    )

    # --- P05: 4751 Retenciones IRPF trabajadores (mensual y trimestral) ---
    irpf4751_gen_mes = defaultdict(float)
    irpf4751_gen_as = defaultdict(list)
    irpf4751_pag_mes = defaultdict(float)
    irpf4751_pag_fechas = defaultdict(list)
    irpf4751_pag_as = defaultdict(list)
    irpf4751_pag_trim = defaultdict(float)
    irpf4751_pag_trim_fechas = defaultdict(list)
    irpf4751_pag_trim_as = defaultdict(list)

    saldo_ap_4751 = round(sum(x["haber"] - x["debe"] for x in movs_4751_trab_ap), 2)
    pago_ap_4751 = 0.0
    pago_ap_4751_refs = []

    # Mapa mes de pago trimestral (Ene->4T, Abr->1T, Jul->2T, Oct->3T)
    mes_pago_a_trim = {1: 4, 4: 1, 7: 2, 10: 3}

    for x in movs_4751_trab_op:
        if x["haber"] > 0:
            irpf4751_gen_mes[x["mes"]] = round(irpf4751_gen_mes[x["mes"]] + x["haber"], 2)
            irpf4751_gen_as[x["mes"]].append(str(x["asiento"]))
        if x["debe"] > 0:
            if x["mes"] == mes_primero:
                pago_ap_4751 = round(pago_ap_4751 + x["debe"], 2)
                pago_ap_4751_refs.append(f"{x['fecha'].strftime('%d/%m/%Y') if x['fecha'] else ''} (As. {x['asiento']})")
            else:
                mes_dev = mes_anterior.get(x["mes"], x["mes"])
                irpf4751_pag_mes[mes_dev] = round(irpf4751_pag_mes[mes_dev] + x["debe"], 2)
                if x["fecha"]:
                    fstr = x["fecha"].strftime("%d/%m/%Y")
                    if fstr not in irpf4751_pag_fechas[mes_dev]:
                        irpf4751_pag_fechas[mes_dev].append(fstr)
                as_s = str(x["asiento"])
                if as_s not in irpf4751_pag_as[mes_dev]:
                    irpf4751_pag_as[mes_dev].append(as_s)

                # Asignación trimestral (si el pago cae en Ene/Abr/Jul/Oct, corresponde al trimestre recién cerrado)
                tr_dest = mes_pago_a_trim.get(x["mes"])
                if tr_dest is None:
                    tr_dest = ((mes_dev - 1) // 3) + 1
                irpf4751_pag_trim[tr_dest] = round(irpf4751_pag_trim[tr_dest] + x["debe"], 2)
                if x["fecha"]:
                    fstr = x["fecha"].strftime("%d/%m/%Y")
                    if fstr not in irpf4751_pag_trim_fechas[tr_dest]:
                        irpf4751_pag_trim_fechas[tr_dest].append(fstr)
                if as_s not in irpf4751_pag_trim_as[tr_dest]:
                    irpf4751_pag_trim_as[tr_dest].append(as_s)
    pago_ap_4751_ref = ", ".join(pago_ap_4751_refs[:3])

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
        f"P01 · CONCILIACIÓN GLOBAL DE NÓMINAS, CONTABILIDAD (640 / 642) Y MODELO 190 — {cliente.upper()} ({rango_ej_txt})",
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

    for pos_i, m in enumerate(meses_orden, start=1):
        r = 5 + pos_i
        bruto_m = nom_mes[m]["bruto"] if m in nom_mes else 0.0
        c640_m = cta640_mes.get(m, 0.0)
        c641_m = cta641_mes.get(m, 0.0)
        dif_m = round(c640_m - bruto_m, 2)
        dif_neta = round((c640_m + c641_m) - bruto_m, 2)
        estado_m = "Cuadra (0,00 €)" if abs(dif_m) < 0.005 else (
            "Con diferencia (explicada por 641)" if abs(dif_neta) < 0.005 else "Con diferencia"
        )

        vals = [
            mes_etiqueta[m], bruto_m, c640_m, f"=C{r}-B{r}", f"=IF(B{r}=0,0,D{r}/B{r})",
            c641_m, f"=(C{r}+F{r})-B{r}", ", ".join(as640_mes.get(m, [])) or "-", estado_m,
        ]
        for ci, v in enumerate(vals, start=1):
            c = ws_p01.cell(row=r, column=ci, value=v)
            c.border = borde
            c.font = f_norm
            if pos_i % 2 == 0:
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
    tot_bruto_mens = round(sum(nom_mes[m]["bruto"] for m in meses_orden if m in nom_mes), 2)
    bruto_anual_ref = nom_anual["bruto"] if nom_anual else tot_bruto_mens
    dif_640_anual = round(tot_640_n - bruto_anual_ref, 2)
    dif_640_mens = round(tot_640_n - tot_bruto_mens, 2)
    dif_640_641_anual = round((tot_640_n + tot_641_n) - bruto_anual_ref, 2)
    vals_tot_a = [
        "▸ TOTAL ANUAL (SUMA 12 MESES)", "=SUM(B6:B17)", "=SUM(C6:C17)", "=C18-B18",
        "=IF(B18=0,0,D18/B18)", "=SUM(F6:F17)", "=(C18+F18)-B18", f"{len(movs_640)} apuntes 640",
        "Cuadra (0,00 €)" if abs(dif_640_mens) < 0.005 else "Con diferencia",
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

    for pos_i, m in enumerate(meses_orden, start=1):
        r = 21 + pos_i
        ss_m = nom_mes[m]["ss_empresa"] if m in nom_mes else 0.0
        c642_m = cta642_mes.get(m, 0.0)
        dif_m = round(c642_m - ss_m, 2)
        obs = ""
        if m in ss476_pag_notas:
            obs = "; ".join(ss476_pag_notas[m])
        elif abs(dif_m) >= 0.005:
            obs = f"Revisar asientos {', '.join(as642_mes.get(m, []))} vs {nom_mes[m]['archivo'] if m in nom_mes else ''}"

        vals = [
            mes_etiqueta[m], ss_m, c642_m, f"=C{r}-B{r}", f"=IF(B{r}=0,0,D{r}/B{r})",
            ", ".join(as642_mes.get(m, [])) or "-", obs,
            "Cuadra (0,00 €)" if abs(dif_m) < 0.005 else "Con diferencia",
        ]
        for ci, v in enumerate(vals, start=1):
            c = ws_p01.cell(row=r, column=ci, value=v)
            c.border = borde
            c.font = f_norm
            if pos_i % 2 == 0:
                c.fill = fill_marfil
            if ci in (2, 3, 4):
                c.number_format = fmt_eur
            elif ci == 5:
                c.number_format = fmt_pct
            elif ci == 8:
                c.font = f_ok if abs(dif_m) < 0.005 else f_diff
                c.fill = fill_ok if abs(dif_m) < 0.005 else fill_diff

    r_tot_b = 34
    tot_ss_emp_mens = round(sum(nom_mes[m]["ss_empresa"] for m in meses_orden if m in nom_mes), 2)
    ss_emp_anual_ref = nom_anual["ss_empresa"] if nom_anual else tot_ss_emp_mens
    dif_642_anual = round(tot_642_n - ss_emp_anual_ref, 2)
    dif_642_mens = round(tot_642_n - tot_ss_emp_mens, 2)
    vals_tot_b = [
        "▸ TOTAL ANUAL (SUMA 12 MESES)", "=SUM(B22:B33)", "=SUM(C22:C33)", "=C34-B34",
        "=IF(B34=0,0,D34/B34)", f"{len(movs_642)} apuntes 642",
        "Excluido asiento de cierre/regularización", "Cuadra (0,00 €)" if abs(dif_642_mens) < 0.005 else "Con diferencia",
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

    irpf_anual_nom = nom_anual["irpf"] if nom_anual else irpf_anual_ref
    m190_trab_perc = m190["trabajo_perc"] if m190 else None
    m190_trab_ret = m190["trabajo_ret"] if m190 else None
    m190_no_aplica = (m190 is None and es_partido)

    filas_anual = [
        ("Control interno: Suma 12 nóminas mensuales vs Resumen Anual (Devengado)", bruto_anual_ref, "=B18", tot_bruto_mens,
         f"{nom_anual['archivo'] if nom_anual else 'N/A'} vs mensuales/fichas"),
        ("Control interno: Suma 12 nóminas mensuales vs Resumen Anual (SS Empresa)", ss_emp_anual_ref, "=B34", tot_ss_emp_mens,
         f"{nom_anual['archivo'] if nom_anual else 'N/A'} vs mensuales/fichas"),
        ("Devengado Resumen Anual vs Cuenta 640 (Sueldos y Salarios)", bruto_anual_ref, "=C18", tot_640_n,
         f"Diario {anio_n} cta 640 (nota: 641 finiquitos = {_fmt_eur(tot_641_n)})"),
        ("SS Empresa Resumen Anual vs Cuenta 642 (SS a cargo empresa)", ss_emp_anual_ref, "=C34", tot_642_n,
         f"Diario {anio_n} cta 642"),
        ("Devengado Resumen Anual vs Modelo 190 — Rendimientos del Trabajo (Claves A+E+L)", bruto_anual_ref, m190_trab_perc, m190_trab_perc,
         f"{m190['archivo']} (Just. {m190['justificante']})" if m190 else ("N/A — ejercicio partido no coincide con año natural (01/01–31/12)" if m190_no_aplica else "Pendiente Modelo 190")),
        ("Control adicional: IRPF Resumen Anual vs Modelo 190 — Retenciones Trabajo (Claves A+E+L)", irpf_anual_nom, m190_trab_ret, m190_trab_ret,
         f"{m190['archivo']} (solo claves A+E+L, excl. G y H)" if m190 else ("N/A — ejercicio partido no coincide con año natural (01/01–31/12)" if m190_no_aplica else "Pendiente Modelo 190")),
    ]

    for idx_f, (desc_c, val_nom, val_cell_c, val_comp_num, ref_c) in enumerate(filas_anual, start=38):
        ws_p01.cell(row=idx_f, column=1, value=desc_c).font = f_norm
        ws_p01.cell(row=idx_f, column=2, value=val_nom).number_format = fmt_eur
        if val_comp_num is not None:
            ws_p01.cell(row=idx_f, column=3, value=val_cell_c).number_format = fmt_eur
            ws_p01.cell(row=idx_f, column=4, value=f"=C{idx_f}-B{idx_f}").number_format = fmt_eur
            ws_p01.cell(row=idx_f, column=5, value=f"=IF(B{idx_f}=0,0,D{idx_f}/B{idx_f})").number_format = fmt_pct
            dif_v = round(val_comp_num - val_nom, 2)
            est = "Cuadra (0,00 €)" if abs(dif_v) < 0.005 else "Con diferencia"
        elif m190_no_aplica and "Modelo 190" in desc_c:
            ws_p01.cell(row=idx_f, column=3, value="N/A")
            ws_p01.cell(row=idx_f, column=4, value="N/A")
            ws_p01.cell(row=idx_f, column=5, value="N/A")
            est = "N/A (ejercicio partido)"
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
        elif est.startswith("N/A"):
            c_est.font, c_est.fill = f_na, fill_na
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
    # PESTAÑA 2: P02. Recálculo SyS (HOJA MODELO OFICIAL VERUM — AR Sueldos y Salarios)
    # ==========================================================================
    ws_p02 = wb.create_sheet(title="P02. Recálculo SyS")
    ws_p02.views.sheetView[0].showGridLines = True

    s640_n1 = info_n1["cta_640"] if info_n1 else 0.0
    s641_n1 = info_n1["cta_641"] if info_n1 else 0.0
    s642_n1 = info_n1["cta_642"] if info_n1 else 0.0
    s649_n1 = info_n1.get("cta_649", 0.0) if info_n1 else 0.0
    fecha_fin_n1 = info_n1["fecha_cierre"] if (info_n1 and info_n1.get("fecha_cierre")) else datetime.date(anio_n1, fecha_fin_n.month, min(fecha_fin_n.day, 28 if fecha_fin_n.month == 2 else fecha_fin_n.day))
    pm_n1 = pm_por_anio[anio_n1]["plantilla_media"] if anio_n1 in pm_por_anio else None
    pm_n = pm_por_anio[anio_n]["plantilla_media"] if anio_n in pm_por_anio else None
    inc_conv_dec = (convenio["incremento_pct"] / 100.0) if (convenio and convenio["incremento_pct"] is not None) else None

    # Cálculos Python de apoyo para resumen ejecutivo (todas las celdas Excel llevan fórmulas reales)
    sueldo_med_n1 = round(s640_n1 / pm_n1, 2) if (s640_n1 and pm_n1) else None
    sueldo_med_n = round(tot_640_n / pm_n, 2) if pm_n else None
    var_sueldo_pct = ((sueldo_med_n - sueldo_med_n1) / sueldo_med_n1) if (sueldo_med_n and sueldo_med_n1) else None
    coste_med_n1 = round((s640_n1 + s642_n1) / pm_n1, 2) if (s640_n1 is not None and s642_n1 is not None and pm_n1) else None
    coste_med_n = round((tot_640_n + tot_642_n) / pm_n, 2) if pm_n else None
    dif_pp = round((var_sueldo_pct * 100.0) - convenio["incremento_pct"], 3) if (var_sueldo_pct is not None and convenio and convenio["incremento_pct"] is not None) else None
    gasto_teorico_p02 = round(sueldo_med_n1 * (1.0 + inc_conv_dec) * pm_n, 2) if (sueldo_med_n1 and inc_conv_dec is not None and pm_n) else None
    dif_recalculo_p02 = round(gasto_teorico_p02 - tot_640_n, 2) if gasto_teorico_p02 is not None else None

    # Cabecera idéntica a la hoja modelo 'AR Sueldos y Salarios.xlsx' de Verum
    ws_p02["A1"] = cliente.upper()
    ws_p02["A1"].font = Font(name="Calibri", size=12, bold=True, color="111827")
    ws_p02["A3"] = fecha_fin_n
    ws_p02["A3"].number_format = "dd/mm/yyyy"
    ws_p02["A3"].font = f_bold

    ws_p02.merge_cells("A5:H5")
    ws_p02["A5"] = "Recálculo gasto personal"
    ws_p02["A5"].font = f_titulo
    ws_p02["A5"].fill = fill_rojo
    ws_p02["A5"].alignment = Alignment(horizontal="left", vertical="center", indent=1)
    ws_p02.row_dimensions[5].height = 28

    ws_p02["A7"] = "Objetivo:"
    ws_p02["A7"].font = f_bold
    ws_p02["B7"] = "Vº la razonabilidad de los gastos de personal durante el ejercicio"
    ws_p02["B7"].font = f_norm
    ws_p02["B8"] = "Analizar las variaciones significativas.-"
    ws_p02["B8"].font = f_norm
    ws_p02["A10"] = "Trabajo realizado:"
    ws_p02["A10"].font = f_bold

    ws_p02.merge_cells("C11:E11")
    ws_p02["C11"] = "Saldo"
    ws_p02["C11"].font = f_hdr
    ws_p02["C11"].fill = fill_negro
    ws_p02["C11"].alignment = Alignment(horizontal="center", vertical="center")
    for ci in (3, 4, 5):
        ws_p02.cell(11, ci).border = borde
        ws_p02.cell(11, ci).fill = fill_negro

    hdr_p02_map = {
        2: "Descripción",
        3: fecha_fin_n,
        5: fecha_fin_n1,
        7: "Dif - €",
        8: "Dif - %",
    }
    ws_p02.row_dimensions[12].height = 24
    for ci in range(2, 9):
        c = ws_p02.cell(12, ci, value=hdr_p02_map.get(ci))
        c.font = f_hdr
        c.fill = fill_negro
        c.border = borde
        c.alignment = Alignment(horizontal="center", vertical="center")
        if ci in (3, 5):
            c.number_format = "dd/mm/yyyy"

    # Filas 14, 15, 17, 19, 20, 22 exactamente en la misma disposición y con fórmulas reales
    p02_tabla1 = [
        (14, "640 Sueldos y salarios", tot_640_n, s640_n1 if info_n1 else None, "a", "=+C14-E14", "=IFERROR(G14/E14,0)", fmt_eur),
        (15, "642 Seg Soc a cargo de la empresa", tot_642_n, s642_n1 if info_n1 else None, "a", "=+C15-E15", "=IFERROR(G15/E15,0)", fmt_eur),
        (17, "% Seg. Social s/Sueldos y Salarios", "=IFERROR(C15/C14,0)", "=IFERROR(E15/E14,0)", None, None, None, "0.00%"),
        (19, "641 Indemnizaciones", tot_641_n, s641_n1 if info_n1 else None, "a", "=+C19-E19", '=IFERROR(G19/E19," ")', fmt_eur),
        (20, "649 Otros gastos sociales", tot_649_n, s649_n1 if info_n1 else None, "a", "=+C20-E20", '=IFERROR(G20/E20," ")', fmt_eur),
        (22, "GASTOS DE PERSONAL", "=+C14+C15+C19+C20", "=+E14+E15+E19+E20", None, "=+C22-E22", "=IFERROR(G22/E22,0)", fmt_eur),
    ]
    for r_idx, desc_p, val_c, val_e, marca_f, f_g, f_h, nfmt in p02_tabla1:
        es_tot_p = r_idx == 22
        es_pct_p = r_idx == 17
        ws_p02.cell(r_idx, 2, value=desc_p).font = f_bold if (es_tot_p or es_pct_p) else f_norm
        c_c = ws_p02.cell(r_idx, 3, value=val_c)
        c_e = ws_p02.cell(r_idx, 5, value=val_e if val_e is not None else 0.0)
        if marca_f:
            c_f = ws_p02.cell(r_idx, 6, value=marca_f)
            c_f.font = Font(name="Calibri", size=10, bold=True, color="DA1F26")
            c_f.alignment = Alignment(horizontal="center")
        c_g = ws_p02.cell(r_idx, 7, value=f_g)
        c_h = ws_p02.cell(r_idx, 8, value=f_h)
        for cell_num in (c_c, c_e, c_g):
            if cell_num.value is not None:
                cell_num.number_format = nfmt
                cell_num.font = f_bold if (es_tot_p or es_pct_p) else f_norm
        if c_h.value is not None:
            c_h.number_format = "0.00%"
            c_h.font = f_bold if es_tot_p else f_norm
        for ci in range(2, 9):
            cell_b = ws_p02.cell(r_idx, ci)
            cell_b.border = borde_tot if es_tot_p else borde
            if es_tot_p:
                cell_b.fill = fill_marfil
            elif es_pct_p:
                cell_b.fill = fill_gris

    # Bloque 2 (Filas 24–42): Recálculo Gastos de Personal (fórmulas idénticas a AR Sueldos y Salarios.xlsx)
    ws_p02["B24"] = "Recálculo Gastos de Personal:"
    ws_p02["B24"].font = f_sec
    ws_p02["E24"] = anio_n
    ws_p02["E24"].font = f_bold
    ws_p02["E24"].alignment = Alignment(horizontal="center")

    recalc_rows = [
        (26, "Gto personal ej. Anterior", "=+E14", "a", fmt_eur, False),
        (27, "Nº medio empleados ej. Anterior", pm_n1 if pm_n1 is not None else "Pendiente", "a", fmt_num, False),
        (29, "Salario anual medio ej. Anterior", "=IFERROR(E26/E27,0)", None, fmt_eur, True),
        (31, "Incremento salario", inc_conv_dec if inc_conv_dec is not None else 0.0,
         f"Ok s/Convenio Colectivo ({convenio['articulo_tablas']})" if (convenio and inc_conv_dec is not None) else "Pendiente % convenio (introducir manual)", "0.00%", False),
        (33, "Salario anual medio ej. Actual", "=+E29*(1+E31)", None, fmt_eur, True),
        (35, "Nº medio empleados ej. Actual", pm_n if pm_n is not None else "Pendiente",
         pm_por_anio[anio_n]["archivo"] if anio_n in pm_por_anio else "Pendiente plantilla media", fmt_num, False),
        (37, "Gto personal teórico", "=IFERROR(E33*E35,0)", None, fmt_eur, True),
        (39, "Gto personal ejercicio s/Cía.", "=+C14", None, fmt_eur, False),
        (41, "Dif.", "=E37-E39", None, fmt_eur, True),
        (42, "%", "=IFERROR(E41/E39,0)", None, "0.00%", True),
    ]
    for r_idx, lbl_d, val_e, nota_f, nfmt, es_dest in recalc_rows:
        cd = ws_p02.cell(r_idx, 4, value=lbl_d)
        cd.font = f_bold if es_dest else f_norm
        cd.border = borde_tot if r_idx in (37, 41, 42) else borde
        ce = ws_p02.cell(r_idx, 5, value=val_e)
        ce.font = f_bold if es_dest else f_norm
        ce.border = borde_tot if r_idx in (37, 41, 42) else borde
        if val_e != "Pendiente":
            ce.number_format = nfmt
        else:
            ce.font, ce.fill = f_pend, fill_pend
        if es_dest:
            cd.fill = fill_diff if r_idx in (41, 42) else fill_marfil
            ce.fill = fill_diff if r_idx in (41, 42) else fill_marfil
        if nota_f:
            cf = ws_p02.cell(r_idx, 6, value=nota_f)
            cf.font = Font(name="Calibri", size=10, bold=True, color="DA1F26") if nota_f == "a" else f_nota
            if nota_f == "a":
                cf.alignment = Alignment(horizontal="center")

    ws_p02["A44"] = "a"
    ws_p02["A44"].font = Font(name="Calibri", size=10, bold=True, color="DA1F26")
    ws_p02["A44"].alignment = Alignment(horizontal="center")
    ws_p02["B44"] = "Ok CCAA año anterior"
    ws_p02["B44"].font = f_nota
    ws_p02["A46"] = "Conclusión:"
    ws_p02["A46"].font = f_bold

    # Bloque 3 (Filas 49+): Trazabilidad documental compacta del Convenio y Plantillas Medias
    ws_p02["B49"] = "TRAZABILIDAD DOCUMENTAL DE CONVENIO COLECTIVO Y FUENTES DE P02"
    ws_p02["B49"].font = f_sec
    _estilo_hdr(ws_p02, 50, ["", "Campo de trazabilidad", "Valor verificado en documento fuente", "", "", "", "", ""])
    traza_conv = [
        ("Denominación del convenio", convenio["denominacion"] if convenio else "No aportado"),
        ("Código y vigencia", f"{convenio['codigo_convenio']} | Vigencia: {convenio['vigencia']}" if convenio else "-"),
        ("Artículo / Tablas salariales", convenio["articulo_tablas"] if convenio else "-"),
        ("Publicación oficial / Archivo", f"{convenio['publicacion_oficial']} ({convenio['archivo']})" if convenio else "-"),
        ("Cláusula de revisión IPC", convenio["nota_ipc"] if convenio and convenio["nota_ipc"] else "No detectada"),
        ("Plantilla Media N-1 / N",
         f"N-1 ({anio_n1}): {pm_por_anio[anio_n1]['archivo']} ({pm_n1}) | N ({anio_n}): {pm_por_anio[anio_n]['archivo']} ({pm_n})"
         if (anio_n1 in pm_por_anio and anio_n in pm_por_anio) else
         f"N-1 ({anio_n1}): {pm_n1 or 'Pendiente'} | N ({anio_n}): {pm_n or 'Pendiente'}"),
        ("Origen saldos Diario N-1", info_n1["metodo"] if info_n1 else "Diario N-1 no aportado"),
    ]
    for idx_r, (k, v) in enumerate(traza_conv, start=51):
        ws_p02.merge_cells(start_row=idx_r, start_column=3, end_row=idx_r, end_column=8)
        c1 = ws_p02.cell(row=idx_r, column=2, value=k)
        c2 = ws_p02.cell(row=idx_r, column=3, value=v)
        c1.font, c2.font = f_bold, f_norm
        for ci in range(2, 9):
            ws_p02.cell(idx_r, ci).border = borde
            if idx_r % 2 == 0:
                ws_p02.cell(idx_r, ci).fill = fill_marfil

    _auto_ancho(ws_p02, {"A": 16, "B": 36, "C": 18, "D": 32, "E": 18, "F": 34, "G": 16, "H": 12})

    # ==========================================================================
    # PESTAÑA 3: P03. Seg. Social 476 y RLC
    # ==========================================================================
    ws_p03 = wb.create_sheet(title="P03. Seg. Social 476 y RLC")
    _banner(
        ws_p03,
        f"P03 · CONCILIACIÓN Y PAGO DE SEGURIDAD SOCIAL (NÓMINAS ↔ 476 ↔ RLC ↔ PAGO) — {cliente.upper()} ({rango_ej_txt})",
        f"Regla Verum: El último mes del ejercicio ({mes_etiqueta[mes_ultimo]}) cuadra Nóminas ↔ 476 ↔ RLC y su pago figura como 'N/A - pago ejercicio siguiente'. Los meses sin RLC se marcan 'Pendiente RLC'.",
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

    # Fila 6: Saldo Apertura (último mes N-1 pagado en primer mes N)
    dif_ap_476 = round(pago_ap_476 - saldo_ap_476, 2)
    vals_ap_476 = [
        f"Saldo Apertura {fecha_ini_n.strftime('%d/%m/%Y')} (cierre ej. ant.)", None, None, None,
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
    for pos_i, m in enumerate(meses_orden, start=1):
        r = 6 + pos_i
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

        es_ultimo = (m == mes_ultimo)
        pago_476 = None if es_ultimo else ss476_pag_mes.get(m, 0.0)
        dif_pago = None if es_ultimo else round(pago_476 - abono_476, 2)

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
        if es_ultimo:
            notas.append("N/A - pago ejercicio siguiente")
        elif abs(dif_pago) >= 0.005:
            notas.append(f"Dif. Pago-476: {_fmt_eur(dif_pago)}")
        if not notas:
            notas.append("Cuadra (0,00 €)")

        ref_pago = "N/A - pago ejercicio siguiente" if es_ultimo else (
            f"{', '.join(ss476_pag_fechas.get(m, []))} (As. {', '.join(ss476_pag_as.get(m, []))})"
        )

        row_vals = [
            mes_etiqueta[m], ss_emp, ss_trab, f"=B{r}+C{r}",
            abono_476, f"=E{r}-D{r}", f"=IF(D{r}=0,0,F{r}/D{r})",
            rlc_imp if rlc_imp is not None else "Pendiente RLC",
            f"=H{r}-E{r}" if rlc_imp is not None else "Pendiente",
            f"=IF(E{r}=0,0,I{r}/E{r})" if rlc_imp is not None else "Pendiente",
            "N/A - pago ejercicio siguiente" if es_ultimo else pago_476,
            "N/A" if es_ultimo else f"=K{r}-E{r}",
            ref_pago,
            " | ".join(notas),
        ]

        for ci, v in enumerate(row_vals, start=1):
            c = ws_p03.cell(row=r, column=ci, value=v)
            c.border = borde
            c.font = f_norm
            if pos_i % 2 == 0:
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
                if es_ultimo:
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
        f"▸ TOTAL EJERCICIO {anio_n}", "=SUM(B7:B18)", "=SUM(C7:C18)", "=SUM(D7:D18)",
        "=SUM(E7:E18)", "=E19-D19", "=IF(D19=0,0,F19/D19)",
        "=SUM(H7:H18)", f"{12 - p03_rlc_faltantes}/12 RLCs", "",
        "=SUM(K7:K17)", "=K19-SUM(E7:E17)", f"Pagos 11 primeros meses ({MESES_NOMBRE[mes_ultimo]} en N+1)",
        f"Saldo cierre 476 al {fecha_fin_n.strftime('%d/%m/%Y')}: {_fmt_eur(ss476_gen_mes.get(mes_ultimo, 0.0))}",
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
        "A": 30, "B": 17, "C": 17, "D": 17, "E": 17, "F": 16, "G": 12,
        "H": 17, "I": 16, "J": 12, "K": 22, "L": 16, "M": 28, "N": 44,
    })

    # ==========================================================================
    # PESTAÑA 4: P04. Pago Nóminas 465
    # ==========================================================================
    ws_p04 = wb.create_sheet(title="P04. Pago Nóminas 465")
    _banner(
        ws_p04,
        f"P04 · CONCILIACIÓN Y PAGO DE NÓMINAS — CUENTA 465 — {cliente.upper()} ({rango_ej_txt})",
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
    for pos_i, m in enumerate(meses_orden, start=1):
        r = 5 + pos_i
        liq_m = nom_mes[m]["liquido"] if m in nom_mes else 0.0
        emb_m = nom_mes[m]["embargo"] if m in nom_mes else 0.0
        hab_nom = p465_hab_nom.get(m, 0.0)
        hab_emb = p465_hab_emb.get(m, 0.0)
        hab_tot = round(hab_nom + hab_emb, 2)
        pag_tot = round(p465_pag_nom.get(m, 0.0) + p465_pag_emb.get(m, 0.0), 2)
        ant_m = anticipos_460_mes.get(m, 0.0)

        dif_liq = round(hab_nom - liq_m, 2)
        dif_pag = round(pag_tot - hab_tot, 2)
        es_ultimo = (m == mes_ultimo)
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
        if es_ultimo:
            if abs(dif_pag) < 0.005:
                obs_list.append(f"Pagado íntegramente en {MESES_NOMBRE[m].lower()} (0,00 € pendiente)")
            else:
                obs_list.append(f"N/A - pago ejercicio siguiente (pend. cierre: {_fmt_eur(abs(dif_pag))})")
        elif abs(dif_pag) >= 0.005:
            obs_list.append(f"Dif. pagos en mes (revisar corte entre meses): {_fmt_eur(dif_pag)}")
        if not obs_list:
            obs_list.append("Cuadra (0,00 €)")

        row_vals = [
            mes_etiqueta[m], liq_m, hab_nom, f"=C{r}-B{r}", f"=IF(B{r}=0,0,D{r}/B{r})",
            emb_m, hab_emb, f"=C{r}+G{r}",
            pag_tot, "N/A - pago ejercicio siguiente" if (es_ultimo and abs(dif_pag) >= 0.005) else f"=I{r}-H{r}",
            movs_info, ant_m, " | ".join(obs_list),
        ]
        for ci, v in enumerate(row_vals, start=1):
            c = ws_p04.cell(row=r, column=ci, value=v)
            c.border = borde
            c.font = f_norm
            if pos_i % 2 == 0:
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

    # Fila total anual P04 (fila 18)
    r_tot_p04 = 18
    tot_liq_mens = round(sum(nom_mes[m]["liquido"] for m in meses_orden if m in nom_mes), 2)
    tot_liq_ref = nom_anual["liquido"] if (nom_anual and not nom_mes) else tot_liq_mens
    tot_hab_465_nom = round(sum(p465_hab_nom.values()), 2)
    tot_hab_465_emb = round(sum(p465_hab_emb.values()), 2)
    tot_pag_465_all = round(sum(p465_pag_nom.values()) + sum(p465_pag_emb.values()), 2)
    dif_global_465 = round(tot_pag_465_all - (tot_hab_465_nom + tot_hab_465_emb), 2)

    vals_tot_p04 = [
        f"▸ TOTAL EJERCICIO {anio_n} (GLOBAL)", "=SUM(B6:B17)", "=SUM(C6:C17)", "=C18-B18", "=IF(B18=0,0,D18/B18)",
        "=SUM(F6:F17)", "=SUM(G6:G17)", "=SUM(H6:H17)", "=SUM(I6:I17)", "=I18-H18",
        f"{sum(p465_pag_count.values())} pagos totales", "=SUM(L6:L17)",
        f"Saldo cierre {fecha_fin_n.strftime('%d/%m/%Y')}: Nóminas {_fmt_eur(saldo_fin_465_nom)} | Embargos {_fmt_eur(saldo_fin_465_emb)}",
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
    # PESTAÑA 5: P05. IRPF 4751 y Mod.111 (SOPORTA MENSUAL Y TRIMESTRAL)
    # ==========================================================================
    ws_p05 = wb.create_sheet(title="P05. IRPF 4751 y Mod.111")
    modo_111_lbl = "TRIMESTRAL (1T–4T)" if es_mod111_trimestral else "MENSUAL (12 MESES)"
    _banner(
        ws_p05,
        f"P05 · RETENCIONES DE NÓMINA, CUENTA 4751 Y MODELO 111 ({modo_111_lbl}) — {cliente.upper()} ({rango_ej_txt})",
        "Regla Verum: Se compara EXCLUSIVAMENTE con las casillas de Rendimientos del Trabajo del Modelo 111 (03+06), excluyendo profesionales/actividades económicas (casilla 09).",
        14,
    )

    ws_p05["A4"] = f"1. CONCILIACIÓN {modo_111_lbl} IRPF TRABAJADORES — SUBCUENTA(S): {', '.join(ctas_4751_trab) or 'No detectada'}"
    ws_p05["A4"].font = f_sec
    _estilo_hdr(ws_p05, 5, [
        "Periodo", "IRPF Nóminas (€)", "Abono 4751 Trabajo (€)", "Dif. 4751 − Nóminas (€)", "Dif. 4751 (%)",
        "Mod. 111 Trabajo [03+06] (€)", "Dif. Mod.111 − Nóminas (€)", "Dif. Mod.111 (%)",
        "Pago 4751 posterior (€)", "Dif. Pago − Mod.111 (€)", "Fecha / Asiento Pago",
        "Info: Mod.111 Act.Econ [09] (€)", "Info: Total Ingreso Mod.111 (€)", "Estado",
    ])

    # Fila 6: Saldo Apertura (último periodo N-1 pagado en el primer mes del ejercicio N)
    dif_ap_4751 = round(pago_ap_4751 - saldo_ap_4751, 2)
    vals_ap_4751 = [
        f"Saldo Apertura {fecha_ini_n.strftime('%d/%m/%Y')} (periodo ant.)", None, saldo_ap_4751, None, None,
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
    if es_mod111_trimestral:
        # Construimos los 4 trimestres en el orden cronológico real del ejercicio
        # Ej. Oct-Dic 2025 -> 4T, Ene-Mar 2026 -> 1T, Abr-Jun 2026 -> 2T, Jul-Sep 2026 -> 3T
        trims_orden = []
        for idx_t in range(4):
            bloque_m = meses_orden[idx_t * 3 : (idx_t + 1) * 3]
            num_t = ((bloque_m[0] - 1) // 3) + 1
            an_t = mes_anio[bloque_m[0]]
            lbl_t = f"{num_t}T {an_t} ({MESES_NOMBRE[bloque_m[0]][:3]}-{MESES_NOMBRE[bloque_m[-1]][:3]})"
            trims_orden.append((num_t, an_t, lbl_t, bloque_m))

        for pos_t, (num_t, an_t, lbl_t, bloque_m) in enumerate(trims_orden, start=1):
            r = 6 + pos_t
            irpf_nom_t = round(sum(nom_mes[m]["irpf"] for m in bloque_m if m in nom_mes), 2)
            ab_4751_t = round(sum(irpf4751_gen_mes.get(m, 0.0) for m in bloque_m), 2)
            dif_4751_t = round(ab_4751_t - irpf_nom_t, 2)

            info_111 = m111_trim.get(num_t)
            m111_trab = info_111["trabajo_ret_total"] if info_111 else None
            m111_act = info_111["act_econ_ret"] if info_111 else None
            m111_tot = info_111["total_modelo_111"] if info_111 else None
            dif_111 = round(m111_trab - irpf_nom_t, 2) if m111_trab is not None else None

            es_ultimo_t = (pos_t == 4)
            pag_4751_t = None if es_ultimo_t else irpf4751_pag_trim.get(num_t, 0.0)
            dif_pag_t = None if (es_ultimo_t or m111_trab is None) else round(pag_4751_t - m111_trab, 2)

            if abs(dif_4751_t) >= 0.005 or (dif_111 is not None and abs(dif_111) >= 0.005) or (dif_pag_t is not None and abs(dif_pag_t) >= 0.005):
                p05_con_dif += 1

            if es_ultimo_t:
                ref_p = f"N/A - ejercicio siguiente (Pres. {info_111['fecha_presentacion']})" if info_111 else "N/A - ejercicio siguiente"
                est = "Cuadra (0,00 €) | Pago N+1" if (abs(dif_4751_t) < 0.005 and dif_111 is not None and abs(dif_111) < 0.005) else (
                    "Mod. 111 cuadra (revisar 4751)" if (dif_111 is not None and abs(dif_111) < 0.005) else "Con diferencia"
                )
            else:
                ref_p = f"{', '.join(irpf4751_pag_trim_fechas.get(num_t, []))} (As. {', '.join(irpf4751_pag_trim_as.get(num_t, []))})"
                est = "Cuadra (0,00 €)" if (
                    abs(dif_4751_t) < 0.005 and dif_111 is not None and abs(dif_111) < 0.005 and dif_pag_t is not None and abs(dif_pag_t) < 0.005
                ) else ("Pendiente Mod. 111" if m111_trab is None else "Con diferencia")

            row_vals = [
                lbl_t, irpf_nom_t, ab_4751_t, f"=C{r}-B{r}", f"=IF(B{r}=0,0,D{r}/B{r})",
                m111_trab if m111_trab is not None else "Pendiente",
                f"=F{r}-B{r}" if m111_trab is not None else "Pendiente",
                f"=IF(B{r}=0,0,G{r}/B{r})" if m111_trab is not None else "Pendiente",
                "N/A - ejercicio siguiente" if es_ultimo_t else pag_4751_t,
                "N/A" if es_ultimo_t else (f"=I{r}-F{r}" if m111_trab is not None else "Pendiente"),
                ref_p, m111_act, m111_tot, est,
            ]
            for ci, v in enumerate(row_vals, start=1):
                c = ws_p05.cell(row=r, column=ci, value=v)
                c.border = borde
                c.font = f_norm
                if pos_t % 2 == 0:
                    c.fill = fill_marfil
                if ci in (2, 3, 4, 6, 7, 12, 13) and v not in (None, "Pendiente"):
                    c.number_format = fmt_eur
                elif ci in (5, 8) and v not in (None, "Pendiente"):
                    c.number_format = fmt_pct
                elif ci in (9, 10):
                    if es_ultimo_t:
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

        r_tot_p05 = 11
        vals_tot_p05 = [
            f"▸ TOTAL EJERCICIO {anio_n} (4 TRIM.)", "=SUM(B7:B10)", "=SUM(C7:C10)", "=C11-B11", "=IF(B11=0,0,D11/B11)",
            "=SUM(F7:F10)", "=F11-B11", "=IF(B11=0,0,G11/B11)",
            "=SUM(I7:I9)", "=I11-SUM(F7:F9)", "Pagos 3 primeros trim. (4º en N+1)",
            "=SUM(L7:L10)", "=SUM(M7:M10)",
            "Cuadra 100 % (0,00 €)" if p05_con_dif == 0 else f"{p05_con_dif} trim. con diferencia",
        ]
    else:
        for pos_i, m in enumerate(meses_orden, start=1):
            r = 6 + pos_i
            irpf_nom = nom_mes[m]["irpf"] if m in nom_mes else 0.0
            ab_4751 = irpf4751_gen_mes.get(m, 0.0)
            dif_4751 = round(ab_4751 - irpf_nom, 2)

            info_111 = m111_mes.get(m)
            m111_trab = info_111["trabajo_ret_total"] if info_111 else None
            m111_act = info_111["act_econ_ret"] if info_111 else None
            m111_tot = info_111["total_modelo_111"] if info_111 else None
            dif_111 = round(m111_trab - irpf_nom, 2) if m111_trab is not None else None

            es_ultimo = (m == mes_ultimo)
            pag_4751 = None if es_ultimo else irpf4751_pag_mes.get(m, 0.0)
            dif_pag = None if (es_ultimo or m111_trab is None) else round(pag_4751 - m111_trab, 2)

            if abs(dif_4751) >= 0.005 or (dif_111 is not None and abs(dif_111) >= 0.005) or (dif_pag is not None and abs(dif_pag) >= 0.005):
                p05_con_dif += 1

            if es_ultimo:
                ref_p = f"N/A - ejercicio siguiente (Pres. {info_111['fecha_presentacion']})" if info_111 else "N/A - ejercicio siguiente"
                est = "Cuadra (0,00 €) | Pago N+1" if (abs(dif_4751) < 0.005 and dif_111 is not None and abs(dif_111) < 0.005) else "Con diferencia"
            else:
                ref_p = f"{', '.join(irpf4751_pag_fechas.get(m, []))} (As. {', '.join(irpf4751_pag_as.get(m, []))})"
                est = "Cuadra (0,00 €)" if (
                    abs(dif_4751) < 0.005 and dif_111 is not None and abs(dif_111) < 0.005 and dif_pag is not None and abs(dif_pag) < 0.005
                ) else ("Pendiente Mod. 111" if m111_trab is None else "Con diferencia")

            row_vals = [
                mes_etiqueta[m], irpf_nom, ab_4751, f"=C{r}-B{r}", f"=IF(B{r}=0,0,D{r}/B{r})",
                m111_trab if m111_trab is not None else "Pendiente",
                f"=F{r}-B{r}" if m111_trab is not None else "Pendiente",
                f"=IF(B{r}=0,0,G{r}/B{r})" if m111_trab is not None else "Pendiente",
                "N/A - ejercicio siguiente" if es_ultimo else pag_4751,
                "N/A" if es_ultimo else (f"=I{r}-F{r}" if m111_trab is not None else "Pendiente"),
                ref_p, m111_act, m111_tot, est,
            ]
            for ci, v in enumerate(row_vals, start=1):
                c = ws_p05.cell(row=r, column=ci, value=v)
                c.border = borde
                c.font = f_norm
                if pos_i % 2 == 0:
                    c.fill = fill_marfil
                if ci in (2, 3, 4, 6, 7, 12, 13) and v not in (None, "Pendiente"):
                    c.number_format = fmt_eur
                elif ci in (5, 8) and v not in (None, "Pendiente"):
                    c.number_format = fmt_pct
                elif ci in (9, 10):
                    if es_ultimo:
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

        r_tot_p05 = 19
        vals_tot_p05 = [
            f"▸ TOTAL EJERCICIO {anio_n}", "=SUM(B7:B18)", "=SUM(C7:C18)", "=C19-B19", "=IF(B19=0,0,D19/B19)",
            "=SUM(F7:F18)", "=F19-B19", "=IF(B19=0,0,G19/B19)",
            "=SUM(I7:I17)", "=I19-SUM(F7:F17)", f"Pagos 11 primeros meses ({MESES_NOMBRE[mes_ultimo]} en N+1)",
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
    r_sec_4751 = r_tot_p05 + 2
    ws_p05[f"A{r_sec_4751}"] = "2. DESGLOSE DE TODAS LAS SUBCUENTAS 4751 DEL DIARIO (TRAZABILIDAD DE EXCLUSIÓN DE NO-TRABAJADORES)"
    ws_p05[f"A{r_sec_4751}"].font = f_sec
    _estilo_hdr(ws_p05, r_sec_4751 + 1, ["Subcuenta 4751", "Denominación en Diario", "Total Abonos Operativos (€)", "Nº Movimientos", "Tratamiento en P05"])
    r_4751 = r_sec_4751 + 2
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
        "I": 21, "J": 16, "K": 28, "L": 18, "M": 18, "N": 28,
    })

    # ==========================================================================
    # PESTAÑA 0 (PRIMERA): 00. Resumen Área Personal (CON FÓRMULAS ENLAZADAS)
    # ==========================================================================
    ws_res = wb.active
    ws_res.title = "00. Resumen Área Personal"
    _banner(
        ws_res,
        f"ÁREA DE PERSONAL · RESUMEN EJECUTIVO DE LAS 5 PRUEBAS (P01–P05) — {cliente.upper()} ({rango_ej_txt})",
        f"Generado automáticamente el {datetime.datetime.now().strftime('%d/%m/%Y %H:%M')} por SeviAI Motor Determinista para Verum Auditores · Todas las celdas calculadas muestran su fórmula.",
        7,
    )

    ws_res["A4"] = "1. PANEL DE CONTROL DE RESULTADOS POR PRUEBA"
    ws_res["A4"].font = f_sec
    _estilo_hdr(ws_res, 5, [
        "Código", "Prueba de Auditoría", "Resultado Principal / Magnitud Clave",
        "Diferencia Exacta (€)", "Diferencia (%)", "Estado Objetivo", "Pestaña de Detalle",
    ])

    tot_ss_476_anual = round(sum(ss476_gen_mes.values()), 2)
    tot_ss_nom_anual = round(sum(nom_mes[m]["ss_total"] for m in meses_orden if m in nom_mes), 2)
    if tot_ss_nom_anual == 0 and nom_anual:
        tot_ss_nom_anual = nom_anual["ss_total"]
    dif_p03_476 = round(tot_ss_476_anual - tot_ss_nom_anual, 2)
    dif_p03_rlc_ult = round(rlc_mes[mes_ultimo]["importe"] - ss476_gen_mes.get(mes_ultimo, 0.0), 2) if (mes_ultimo in rlc_mes and rlc_mes[mes_ultimo]["importe"] is not None) else None
    dif_p04_liq_anual = round(tot_hab_465_nom - tot_liq_ref, 2)
    tot_irpf_4751 = round(sum(irpf4751_gen_mes.values()), 2)
    tot_irpf_111 = round(
        sum(d["trabajo_ret_total"] for d in (m111_trim.values() if es_mod111_trimestral else m111_mes.values())), 2
    )
    dif_p05_anual = round(tot_irpf_4751 - irpf_anual_nom, 2)
    dif_p05_111 = round(tot_irpf_111 - irpf_anual_nom, 2)

    filas_resumen = [
        (
            "P01-A", "Devengado Nóminas ↔ Cuenta 640 (Anual)",
            f"Nóminas {_fmt_eur(bruto_anual_ref)} vs Cta 640 {_fmt_eur(tot_640_n)}",
            "='P01. Nóminas-Contab-M190'!D40", "='P01. Nóminas-Contab-M190'!E40",
            "Con diferencia (641 = " + _fmt_eur(tot_641_n) + ")" if abs(dif_640_anual) >= 0.005 else "Cuadra (0,00 €)",
            "P01. Nóminas-Contab-M190",
        ),
        (
            "P01-B", "SS Empresa Nóminas ↔ Cuenta 642 (Anual)",
            f"Nóminas {_fmt_eur(ss_emp_anual_ref)} vs Cta 642 {_fmt_eur(tot_642_n)}",
            "='P01. Nóminas-Contab-M190'!D41", "='P01. Nóminas-Contab-M190'!E41",
            "Con diferencia" if abs(dif_642_anual) >= 0.005 else "Cuadra (0,00 €)",
            "P01. Nóminas-Contab-M190",
        ),
        (
            "P01-C", "Devengado Nóminas ↔ Modelo 190 (Trabajo A+E+L)",
            f"Nóminas {_fmt_eur(bruto_anual_ref)} vs Mod.190 Trabajo {_fmt_eur(m190_trab_perc)}" if m190_trab_perc is not None else ("N/A — ejercicio partido" if m190_no_aplica else "Pendiente Mod. 190"),
            "='P01. Nóminas-Contab-M190'!D42" if m190_trab_perc is not None else ("N/A" if m190_no_aplica else "Pendiente"),
            "='P01. Nóminas-Contab-M190'!E42" if m190_trab_perc is not None else ("N/A" if m190_no_aplica else "-"),
            "Cuadra (0,00 €)" if (m190_trab_perc is not None and abs(m190_trab_perc - bruto_anual_ref) < 0.005) else ("N/A (ejercicio partido)" if m190_no_aplica else ("Pendiente" if m190_trab_perc is None else "Con diferencia")),
            "P01. Nóminas-Contab-M190",
        ),
        (
            "P02", "Recálculo Analítico Gasto Personal vs Convenio",
            f"Teórico {_fmt_eur(gasto_teorico_p02)} vs Cía {_fmt_eur(tot_640_n)} (Plantilla {pm_n1}→{pm_n})" if gasto_teorico_p02 is not None else "Ver pestaña P02. Recálculo SyS",
            "='P02. Recálculo SyS'!E41", "='P02. Recálculo SyS'!E42",
            "Calculado (hoja modelo Verum)",
            "P02. Recálculo SyS",
        ),
        (
            "P03", "Seguridad Social: Nóminas ↔ 476 ↔ RLC ↔ Pago",
            f"476 Anual {_fmt_eur(tot_ss_476_anual)} | RLC {MESES_NOMBRE[mes_ultimo][:3]} {_fmt_eur(rlc_mes[mes_ultimo]['importe']) if (mes_ultimo in rlc_mes and rlc_mes[mes_ultimo]['importe'] is not None) else 'N/A'} | Faltan {p03_rlc_faltantes} RLCs",
            "='P03. Seg. Social 476 y RLC'!F19", "='P03. Seg. Social 476 y RLC'!G19",
            f"Pendiente {p03_rlc_faltantes} RLCs | Dif. RLC {MESES_NOMBRE[mes_ultimo][:3]}: {_fmt_eur(dif_p03_rlc_ult)}" if dif_p03_rlc_ult is not None else f"Pendiente {p03_rlc_faltantes} RLCs",
            "P03. Seg. Social 476 y RLC",
        ),
        (
            "P04", "Pago de Nóminas: Líquido ↔ 465 ↔ Pagos",
            f"Líquido {_fmt_eur(tot_liq_ref)} vs Abono 465 {_fmt_eur(tot_hab_465_nom)} | Sdo cierre: {_fmt_eur(saldo_fin_465_nom + saldo_fin_465_emb)}",
            "='P04. Pago Nóminas 465'!D18", "='P04. Pago Nóminas 465'!E18",
            "Con diferencia (revisar anticipos 460)" if abs(dif_p04_liq_anual) >= 0.005 else "Cuadra (0,00 €)",
            "P04. Pago Nóminas 465",
        ),
        (
            "P05", f"IRPF Trabajadores: Nóminas ↔ 4751 ↔ Mod. 111 ({'Trim.' if es_mod111_trimestral else 'Mens.'})",
            f"Nóminas {_fmt_eur(irpf_anual_nom)} | 4751 {_fmt_eur(tot_irpf_4751)} | Mod.111 Trab. {_fmt_eur(tot_irpf_111)}",
            f"='P05. IRPF 4751 y Mod.111'!D{r_tot_p05}", f"='P05. IRPF 4751 y Mod.111'!E{r_tot_p05}",
            "Cuadra 100 % (0,00 €)" if p05_con_dif == 0 else (f"Mod. 111 cuadra (0,00 €) | Revisar 4751" if abs(dif_p05_111) < 0.005 else f"Con diferencia ({p05_con_dif} periodos)"),
            "P05. IRPF 4751 y Mod.111",
        ),
    ]

    for idx_r, (cod, prb, mag, dif_v, pct_v, est, pest) in enumerate(filas_resumen, start=6):
        ws_res.cell(row=idx_r, column=1, value=cod).font = f_bold
        ws_res.cell(row=idx_r, column=2, value=prb).font = f_bold
        ws_res.cell(row=idx_r, column=3, value=mag).font = f_norm
        c_d = ws_res.cell(row=idx_r, column=4, value=dif_v)
        if isinstance(dif_v, (int, float)) or str(dif_v).startswith("="):
            c_d.number_format = fmt_eur
        c_d.font = f_bold
        c_p = ws_res.cell(row=idx_r, column=5, value=pct_v if pct_v is not None else "-")
        if isinstance(pct_v, (int, float)) or str(pct_v).startswith("="):
            c_p.number_format = fmt_pct
        c_e = ws_res.cell(row=idx_r, column=6, value=est)
        ws_res.cell(row=idx_r, column=7, value=pest).font = f_nota

        for ci in range(1, 8):
            ws_res.cell(row=idx_r, column=ci).border = borde
            if idx_r % 2 == 0 and ci != 6:
                ws_res.cell(row=idx_r, column=ci).fill = fill_marfil

        if "Cuadra" in est:
            c_e.font, c_e.fill = f_ok, fill_ok
        elif "N/A" in est or "Calculado" in est:
            c_e.font, c_e.fill = f_na, fill_na
        elif "Pendiente" in est:
            c_e.font, c_e.fill = f_pend, fill_pend
        else:
            c_e.font, c_e.fill = f_diff, fill_diff

    # Bloque de notas metodológicas y supervisión profesional
    ws_res["A15"] = "2. NOTAS METODOLÓGICAS, DOCUMENTACIÓN PENDIENTE Y SUPERVISIÓN DEL AUDITOR"
    ws_res["A15"].font = f_sec
    faltantes_res = []
    if len(nom_mes) < 12:
        faltantes_res.append(f"Nóminas mensuales / fichas: {len(nom_mes)}/12")
    if not nom_anual:
        faltantes_res.append("Resumen anual de nóminas: pendiente/no reconocido")
    if not m190 and not es_partido:
        faltantes_res.append("Modelo 190: pendiente")
    if es_mod111_trimestral:
        if len(m111_trim) < 4:
            faltantes_res.append(f"Modelos 111 trimestrales: {len(m111_trim)}/4")
    elif len(m111_mes) < 12:
        faltantes_res.append(f"Modelos 111 mensuales: {len(m111_mes)}/12")
    if p03_rlc_faltantes > 0:
        faltantes_res.append(f"RLCs: {12 - p03_rlc_faltantes}/12")
    if anio_n not in pm_por_anio or anio_n1 not in pm_por_anio:
        faltantes_res.append(f"Plantillas medias detectadas: {sorted(pm_por_anio.keys())}")
    if not convenio:
        faltantes_res.append("Convenio colectivo: pendiente")
    txt_doc_pend = (
        "Documentación pendiente o parcial detectada: " + " | ".join(faltantes_res) + "."
        if faltantes_res
        else "Todas las fuentes documentales aplicables al ejercicio se procesaron al 100 %."
    )
    if es_partido:
        txt_doc_pend += f" Ejercicio partido ({rango_ej_txt}): Modelo 190 marcado como N/A."
    if avisos_lectura:
        txt_doc_pend += f" Avisos de formato en {len(avisos_lectura)} archivo(s) (ver 'Trazabilidad Fuentes')."

    notas_ej = [
        ("Documentación detectada y pendiente", txt_doc_pend),
        ("Tratamiento de cierre contable",
         f"Se han detectado y excluido automáticamente los asientos de cierre/regularización del Diario {anio_n} (Asiento(s): {', '.join(str(x) for x in sorted(cierre_ids_n)) or 'Ninguno'}) para no distorsionar el cierre ni confundir regularizaciones con pagos bancarios."),
        ("Separación fiscal en Mod. 111 y Mod. 190",
         "Tanto en Modelo 190 como en los Modelos 111 (mensuales o trimestrales) se aíslan estrictamente los Rendimientos del Trabajo (Claves A+E+L en 190 y Casillas 03+06 en 111), excluyendo profesionales (Clave G / Casilla 09)."),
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
        ws_res.row_dimensions[idx_n].height = 36
        for ci in range(1, 8):
            ws_res.cell(row=idx_n, column=ci).border = borde
            if idx_n % 2 == 0:
                ws_res.cell(row=idx_n, column=ci).fill = fill_marfil

    _auto_ancho(ws_res, {"A": 26, "B": 42, "C": 52, "D": 18, "E": 14, "F": 36, "G": 26})

    # ==========================================================================
    # PESTAÑA 6: Trazabilidad Fuentes y Movs
    # ==========================================================================
    ws_tr = wb.create_sheet(title="Trazabilidad Fuentes")
    _banner(
        ws_tr,
        f"TRAZABILIDAD DOCUMENTAL Y MOVIMIENTOS CONTABLES UTILIZADOS — {cliente.upper()} ({rango_ej_txt})",
        "Inventario exacto de documentos procesados y detalle de apuntes de las cuentas 640, 641, 642, 476, 465 y 4751 (trabajadores) utilizados en los cálculos.",
        8,
    )

    ws_tr["A4"] = "1. INVENTARIO DE DOCUMENTOS FUENTE PROCESADOS"
    ws_tr["A4"].font = f_sec
    _estilo_hdr(ws_tr, 5, ["Tipo de documento", "Archivo procesado", "Dato principal extraído", "Pruebas que alimenta"])

    inv_docs = [
        ("Diario Contable N", diario_n_nom, f"{len(apuntes_n):,} apuntes | {rango_ej_txt} | Cierre excl.: {sorted(cierre_ids_n)}", "P01, P02, P03, P04, P05"),
    ]
    if info_n1:
        inv_docs.append(("Diario Contable N-1", info_n1["archivo"], f"640={_fmt_eur(info_n1['cta_640'])} | 642={_fmt_eur(info_n1['cta_642'])} | 641={_fmt_eur(info_n1['cta_641'])} | 649={_fmt_eur(info_n1.get('cta_649', 0.0))}", "P02"))
    for res_an in resumenes_anuales_ok:
        per_s = f" [{res_an['periodo']}]" if res_an.get("periodo") else ""
        inv_docs.append(("Resumen Nóminas Anual", f"{res_an['archivo']} (hoja '{res_an.get('hoja','')}')", f"Bruto={_fmt_eur(res_an['bruto'])} | SS Emp={_fmt_eur(res_an['ss_empresa'])} | IRPF={_fmt_eur(res_an['irpf'])}{per_s}", "P01, P05"))
    if fichas_procesadas:
        inv_docs.append(("Fichas Históricas Mensuales", ", ".join(f"{n} ({m}m)" for n, _, m in fichas_procesadas), f"Desglose mensual 12 meses = {_fmt_eur(tot_bruto_mens)}", "P01, P03, P04, P05"))
    else:
        inv_docs.append(("Resúmenes Nóminas Mensuales", f"{len(nom_mes)} archivos (.xls/.xlsx)", f"Suma Bruto 12 meses = {_fmt_eur(tot_bruto_mens)}", "P01, P03, P04, P05"))
    if m190:
        inv_docs.append(("Modelo 190", m190["archivo"], f"Just. {m190['justificante']} | Cas.02={_fmt_eur(m190['casilla_02'])} | Trabajo(A+E+L)={_fmt_eur(m190['trabajo_perc'])}", "P01"))
    elif es_partido:
        inv_docs.append(("Modelo 190", "No aplica (ejercicio partido)", "Ejercicio distinto de año natural (01/01–31/12)", "P01 (N/A)"))
    n_111_ok = len(m111_trim) if es_mod111_trimestral else len(m111_mes)
    inv_docs.append((f"Modelos 111 ({'Trimestrales' if es_mod111_trimestral else 'Mensuales'})", f"{n_111_ok} archivos PDF", f"Suma Trabajo [03+06] = {_fmt_eur(tot_irpf_111)}", "P05"))
    inv_docs.append(("RLC Seguridad Social", f"{len(rlc_mes)} archivo(s) PDF (faltan {p03_rlc_faltantes} meses)",
                     ", ".join(f"Mes {k:02d}: {_fmt_eur(v['importe'])}" for k, v in sorted(rlc_mes.items()) if v["importe"] is not None) or "Sin RLC", "P03"))
    for an_pm, d_pm in sorted(pm_por_anio.items()):
        pm_txt = f"{d_pm['plantilla_media']:.2f} empleados" if d_pm.get("plantilla_media") is not None else "No localizado"
        per_pm = f" ({d_pm['periodo']})" if d_pm.get("periodo") else ""
        inv_docs.append((f"Plantilla Media {an_pm}", d_pm["archivo"], f"Plantilla media = {pm_txt}{per_pm}", "P02"))
    if convenio:
        inc_txt = f"{convenio['incremento_pct']:.2f} %" if convenio.get("incremento_pct") is not None else "No localizado para este ejercicio"
        inv_docs.append(("Convenio Colectivo", convenio["archivo"], f"{convenio['denominacion']} | Inc. = {inc_txt}", "P02"))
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
        "es_ejercicio_partido": es_partido,
        "rango_ejercicio": rango_ej_txt,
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
        "p03_dif_rlc_dic": dif_p03_rlc_ult,
        "p03_dif_rlc_ult": dif_p03_rlc_ult,
        "p04_dif_liq_anual": dif_p04_liq_anual,
        "p04_saldo_31_12_465": round(saldo_fin_465_nom + saldo_fin_465_emb, 2),
        "p05_modo_111": "trimestral" if es_mod111_trimestral else "mensual",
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

    POR QUÉ CLASIFICACIÓN INDEPENDIENTE DE LA SUBCARPETA:
    En producción el flujo de n8n empaqueta los archivos de SharePoint de forma plana
    (sin enviar el nombre de la subcarpeta). Por ello toda clasificación (diarios,
    resúmenes anuales, fichas históricas .xlt, mensuales, Mod. 111 trimestral/mensual,
    Mod. 190, RLCs, plantillas medias y convenio) se resuelve desde el propio nombre
    del archivo y su contenido, y desduplica copias .xls/.xlsx con el mismo nombre base
    (ej. 'RESUMEN ... 2025.xls' y 'RESUMEN ... 2025.xlsx') para no duplicar importes.
    """
    archivos_dict = {
        "diario_n": None,
        "diario_n1": None,
        "nomina_anual": None,
        "nominas_anuales": [],
        "nominas_mensuales": [],
        "fichas_historicas": [],
        "modelo_190": None,
        "modelos_111": [],
        "rlcs": [],
        "plantillas_medias": [],
        "convenio": None,
    }
    candidatos_diario = []
    # Deduplicación por nombre base sin extensión (evita sumar 2025.xls + 2025.xlsx dos veces)
    anuales_por_stem = {}
    fichas_por_stem = {}
    mensuales_por_stem = {}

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
        stem = os.path.splitext(fl)[0].strip()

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
        elif fl.endswith(".xlt") or (
            fl.endswith((".xls", ".xlsx")) and ("ficha" in fl or "histor" in fl)
        ):
            # Fichas históricas mensuales acumuladas (ej. FichaHistorica 2025.xlt y 2026.xlt)
            if stem not in fichas_por_stem or fl.endswith(".xlsx"):
                fichas_por_stem[stem] = (data, fn)
        elif fl.endswith((".xls", ".xlsx")) and (
            any(k in fl or k in dl for k in ("nomin", "nómin", "resumen", "coste", "salari", "trabaj"))
            or "mensual" in dl
            or _detectar_mes_nombre_archivo(fn) is not None
        ):
            mes_en_nombre = _detectar_mes_nombre_archivo(fn)
            es_anual_explicito = ("anual" in fl or "anual" in dl)
            if mes_en_nombre is not None and not es_anual_explicito:
                if stem not in mensuales_por_stem or fl.endswith(".xlsx"):
                    mensuales_por_stem[stem] = (data, fn)
            elif es_anual_explicito or any(k in fl for k in ("resumen", "nomin", "nómin", "coste")):
                # Resumen anual o parcial de año natural (ej. 2025.xls + 2026.xls en ejercicios partidos)
                if stem not in anuales_por_stem or fl.endswith(".xlsx"):
                    anuales_por_stem[stem] = (data, fn)
            else:
                if stem not in mensuales_por_stem or fl.endswith(".xlsx"):
                    mensuales_por_stem[stem] = (data, fn)
        elif fl.endswith(".xlsx") and "diario" in dl and "copia" not in fl:
            candidatos_diario.append((data, fn))

    # Consolidamos listas ordenadas y desduplicadas
    archivos_dict["nominas_anuales"] = [anuales_por_stem[k] for k in sorted(anuales_por_stem.keys())]
    if len(archivos_dict["nominas_anuales"]) == 1:
        archivos_dict["nomina_anual"] = archivos_dict["nominas_anuales"][0]
    archivos_dict["fichas_historicas"] = [fichas_por_stem[k] for k in sorted(fichas_por_stem.keys())]
    archivos_dict["nominas_mensuales"] = [mensuales_por_stem[k] for k in sorted(mensuales_por_stem.keys())]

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

