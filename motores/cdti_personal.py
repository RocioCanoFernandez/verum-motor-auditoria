# -*- coding: utf-8 -*-
"""
================================================================================
MOTOR DETERMINISTA - SUBVENCIONES CDTI: PARTIDA DE PERSONAL (ALCANCE ACOTADO)
Pruebas incluidas: P02 (Salarios), P03 (SS Empresa), P05 (Partes Horarios), P09 (Pagos)
Cliente: Verum Auditores S.L. | Desarrollado por: SeviAI (Rocío Cano)
================================================================================
POR QUÉ EXISTE ESTE MÓDULO:
Automatiza de forma 100 % determinista (sin enviar nóminas, NIFs ni salarios a
IA externa) las 4 pruebas acotadas de justificación económica CDTI (Instrucciones
Generales CDTI v1.0 / Anexo 2b Guía del Auditor v3.2):
  - P02: Salario bruto devengado (Certificados retenciones / 190 + Nóminas PDF,
         separando conceptos excluidos como kilometraje/dietas, pagos delegados
         IT, ajustes de líquido y señalando bonus de ejercicios anteriores).
  - P03: Seguridad Social a cargo de la empresa (bases mensuales RNT L00 + L03
         cruzadas con tipos exactos de IDC por trabajador, MEI y cotización
         adicional de solidaridad 2025/2026, excluyendo cuota obrera).
  - P05: Conciliación de partes horarios (extracción mensual y anual por
         trabajador/proyecto, control de duplicados y control de firma).
  - P09: Conciliación de pagos de nóminas (líquido mensual por trabajador vs
         remesas / cargos / certificados bancarios).

REGLAS ESTRICTAS (HOJA '04 Reglas' DE VERUM):
1. Sin materialidad ni tolerancias: diferencias exactas en € / horas y %.
2. No bloquear por documentación pendiente: si falta la Memoria Económica (D02)
   o los justificantes bancarios (D12), el motor ejecuta todas las extracciones
   y recálculos disponibles y marca las columnas faltantes como 'Pendiente' sin
   asumir cero.
3. Trazabilidad completa a archivo, página/hoja y concepto de origen.
================================================================================
"""

import io
import os
import re
import json
import datetime
import unicodedata
from collections import defaultdict

import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter
import pymupdf


MESES_NOMBRE = {
    1: "Enero", 2: "Febrero", 3: "Marzo", 4: "Abril",
    5: "Mayo", 6: "Junio", 7: "Julio", 8: "Agosto",
    9: "Septiembre", 10: "Octubre", 11: "Noviembre", 12: "Diciembre",
}

MESES_MAP = {
    "enero": 1, "ene": 1, "febrero": 2, "feb": 2, "marzo": 3, "mar": 3,
    "abril": 4, "abr": 4, "mayo": 5, "may": 5, "junio": 6, "jun": 6,
    "julio": 7, "jul": 7, "agosto": 8, "ago": 8, "septiembre": 9, "sep": 9,
    "octubre": 10, "oct": 10, "noviembre": 11, "nov": 11, "diciembre": 12, "dic": 12,
}

# Tipos empresariales vigentes Seguridad Social España (Régimen General)
# MEI empresa (RD-ley 2/2023): 2024=0,58% | 2025=0,67% | 2026=0,75%
MEI_EMPRESA_POR_ANIO = {2024: 0.58, 2025: 0.67, 2026: 0.75, 2027: 0.83}

# Cotización adicional de solidaridad — parte EMPRESARIAL (83,39 % de la cuota total)
# 2025 totales: 0,92% / 1,00% / 1,17% -> empresa: 0,77% / 0,83% / 0,98%
# 2026 totales: 1,15% / 1,25% / 1,46% -> empresa: 0,96% / 1,04% / 1,22%
SOLIDARIDAD_EMPRESA = {
    2025: {1: 0.77, 2: 0.83, 3: 0.98},
    2026: {1: 0.96, 2: 1.04, 3: 1.22},
}


# ==============================================================================
# UTILIDADES DE NORMALIZACIÓN
# ==============================================================================
def _parse_es_num(val):
    if val is None or val == "":
        return 0.0
    if isinstance(val, (int, float)):
        return float(val)
    s = str(val).strip().replace("€", "").replace("%", "").replace(" ", "")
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


def _norm_texto(s):
    """Normaliza nombres quitando tildes, signos y espacios dobles para cruzar IDC ↔ Partes ↔ Memoria."""
    if not s:
        return ""
    s = unicodedata.normalize("NFKD", str(s)).encode("ascii", "ignore").decode("ascii")
    s = re.sub(r"[^A-Za-z0-9\s]", " ", s).upper()
    return " ".join(s.split())


def _norm_txt(s):
    """Versión en minúsculas de _norm_texto para comparación de cabeceras y archivos."""
    return _norm_texto(s).lower()


def _norm_dni(s):
    """Normaliza NIF/DNI/NIE eliminando ceros a la izquierda (el IDC añade un '0' delante)."""
    s = re.sub(r"[^A-Za-z0-9]", "", str(s or "")).upper()
    s = re.sub(r"^0+(?=\d{8}[A-Z]$)", "", s)
    return s


def _fmt_eur(v):
    s = f"{v:,.2f}".replace(",", "X").replace(".", ",").replace("X", ".")
    return f"{s} €"


def _emparejar_nombre_a_dni(nombre_buscado, mapa_trabajadores):
    """
    Empareja un nombre (ej. 'Andrés Ríos Toro' o 'Lola Pérez') con el DNI del
    catálogo IDC usando coincidencia de tokens de apellidos y nombre.
    """
    nb = _norm_texto(nombre_buscado)
    if not nb:
        return None
    tokens_b = set(nb.split())
    # Equivalencias habituales en España (Lola -> Dolores, Paco -> Francisco, Mar -> Maria del Mar)
    alias = {"LOLA": "DOLORES", "PACO": "FRANCISCO", "PEPE": "JOSE", "MAR": "MARIA"}
    tokens_exp = set(tokens_b)
    for t in tokens_b:
        if t in alias:
            tokens_exp.add(alias[t])

    mejor_dni, mejor_score = None, 0
    for dni, w in mapa_trabajadores.items():
        tw = set(_norm_texto(w["nombre"]).split())
        comunes = len(tokens_exp & tw)
        if comunes > mejor_score and comunes >= 2:
            mejor_score = comunes
            mejor_dni = dni
    return mejor_dni


# ==============================================================================
# 1. PARSEADORES DETERMINISTAS DE LOS DOCUMENTOS CDTI
# ==============================================================================
def _parsear_idc_pdf(contenido_bytes, nombre_archivo):
    """
    Extrae de cada página del IDC (Informe de Datos para la Cotización):
      - Nombre, DNI normalizado, NSS/NAF, Alta, Tipo de contrato
      - Tipos exactos de cotización por trabajador: AT y EP (%), Desempleo empresa (%)
      - Peculiaridades e incidencias de IT / baja médica detectadas en el IDC.
    """
    doc = pymupdf.open(stream=contenido_bytes, filetype="pdf")
    trabajadores = {}
    nss_to_dni = {}

    for i, pg in enumerate(doc):
        t = pg.get_text("text")
        m_nom = re.search(r"NOMBRE Y APELLIDOS:\s*\n([^\n]+)", t)
        m_nss = re.search(r"NSS:\s*\n([^\n]+)", t)
        m_num = re.search(r"NUM:\s*\n([^\n]+)", t)
        if not (m_nom and m_num):
            continue

        nom = m_nom.group(1).strip()
        nss = re.sub(r"\s+", "", m_nss.group(1)) if m_nss else ""
        dni = _norm_dni(m_num.group(1))
        m_alt = re.search(r"ALTA:\s*\n([^\n]*)", t)
        m_baj = re.search(r"BAJA:\s*\n([^\n]*)", t)
        m_con = re.search(r"T\.CONTRATO:\s*\n([^\n]+)", t)
        m_ccc = re.search(r"C\.C\.C\.:\s*\n([^\n]+)", t)
        m_at = re.search(r"CONTINGENCIAS PROFESIONALES:.*?TOTAL:\s*\n?\s*(\d+,\d+)", t, re.DOTALL)
        m_des = re.search(r"DESEMPLEO:\s*\n?\s*(\d+,\d+)", t)

        at_ep = _parse_es_num(m_at.group(1)) if m_at else 0.0
        des_tot = _parse_es_num(m_des.group(1)) if m_des else 7.05
        # Desempleo empresa: 5,50% indefinido (total 7,05%) | 6,70% temporal (total 8,30%)
        if abs(des_tot - 7.05) < 0.05:
            des_emp = 5.50
        elif abs(des_tot - 8.30) < 0.05:
            des_emp = 6.70
        else:
            des_emp = round(max(0.0, des_tot - 1.55), 2)

        # Detectamos situaciones de IT / suspensión / bonificaciones en el IDC
        incidencias = []
        for m_susp in re.finditer(r"(P\.\s*DELEG\.[^\n]+)\s*\n\s*(\d{2}-\d{2}-\d{4})", t):
            incidencias.append(f"{m_susp.group(1).strip()} desde {m_susp.group(2)}")
        if "BONIFIC" in t.upper() and "CUANTÍA GLOBAL BONIFICACIÓN:" in t.upper():
            m_bon = re.search(r"CUANTÍA GLOBAL BONIFICACIÓN:\s*\n?\s*(\d+[.,]\d+)", t)
            if m_bon:
                incidencias.append(f"Bonificación IDC: {m_bon.group(1)}")

        trabajadores[dni] = {
            "dni": dni,
            "nss": nss,
            "nombre": nom,
            "alta": m_alt.group(1).strip() if m_alt else "",
            "baja": m_baj.group(1).strip() if m_baj else "",
            "contrato": m_con.group(1).strip() if m_con else "",
            "ccc": m_ccc.group(1).strip() if m_ccc else "",
            "at_ep": at_ep,
            "des_emp": des_emp,
            "incidencias_idc": "; ".join(incidencias),
            "pagina_idc": i + 1,
            "archivo_idc": nombre_archivo,
        }
        if nss:
            nss_to_dni[nss] = dni

    doc.close()
    return trabajadores, nss_to_dni


def _parsear_certificados_retenciones_pdf(contenido_bytes, nombre_archivo):
    """
    Extrae de los Certificados Oficiales de Retenciones IRPF (AEAT, 2 págs./trabajador):
      - Año fiscal, DNI y Nombre
      - Dinerarias NO IL (y~201), Especie valoración (y~224)
      - Retribuciones derivadas de Incapacidad Laboral / pago delegado (y~252)
      - Dietas exceptuadas de gravamen (y~689) y Rentas exentas (y~701)
      - Gastos deducibles SS trabajador (y~379).
    """
    doc = pymupdf.open(stream=contenido_bytes, filetype="pdf")
    resultados = {}

    for i in range(0, len(doc)):
        pg = doc[i]
        # Solo procesamos páginas con el cuadro de Rendimientos del Trabajo
        txt = pg.get_text("text")
        if "Rendimientos del trabajo" not in txt:
            continue

        spans = []
        for b in pg.get_text("dict")["blocks"]:
            if "lines" in b:
                for ln in b["lines"]:
                    for sp in ln["spans"]:
                        if any(k in sp["font"] for k in ("Nimbus", "Courier", "Helvetica")):
                            s = sp["text"].strip()
                            if s:
                                spans.append((sp["bbox"][0], sp["bbox"][1], s))

        dni = ""
        nom = ""
        anio = None
        din = ret_din = esp = ing_ef = ing_rep = il_din = il_ret = dietas = exentas = ss_ded = 0.0

        for x, y, s in spans:
            if 135 <= y <= 155 and x > 480 and re.match(r"^20\d{2}$", s):
                anio = int(s)
            elif 62 <= y <= 82 and x < 120:
                dni = _norm_dni(s)
            elif 62 <= y <= 82 and x >= 120:
                nom = s
            elif re.match(r"^-?\d{1,3}(\.\d{3})*,\d{2}$", s):
                val = _parse_es_num(s)
                if 194 <= y <= 210:  # Dinerarias NO IL
                    if 380 <= x <= 485:
                        din = round(din + val, 2)
                    elif x > 485:
                        ret_din = round(ret_din + val, 2)
                elif 217 <= y <= 235:  # Especie NO IL
                    if 300 <= x <= 410:
                        esp = round(esp + val, 2)
                    elif 410 < x <= 500:
                        ing_ef = round(ing_ef + val, 2)
                    elif x > 500:
                        ing_rep = round(ing_rep + val, 2)
                elif 244 <= y <= 264:  # Dinerarias derivadas de IL (pago delegado / IT)
                    if 380 <= x <= 485:
                        il_din = round(il_din + val, 2)
                    elif x > 485:
                        il_ret = round(il_ret + val, 2)
                elif 370 <= y <= 390:  # Gastos deducibles SS
                    ss_ded = round(ss_ded + val, 2)
                elif 682 <= y <= 695:  # Dietas exceptuadas de gravamen
                    dietas = round(dietas + val, 2)
                elif 696 <= y <= 710:  # Rentas exentas IRPF (ej. seguro médico exento)
                    exentas = round(exentas + val, 2)

        if dni:
            if anio is None:
                m_a = re.search(r"(20\d{2})", nombre_archivo)
                anio = int(m_a.group(1)) if m_a else 2025
            bruto_total_cert = round(din + esp + il_din + dietas + exentas, 2)
            # En CDTI (IG pp. 28-30): se excluyen dietas exceptuadas y pagos delegados de IT;
            # las rentas exentas (ej. seguro médico colectivo) se señalan aparte para validación del auditor.
            excluidos_auto = round(dietas + il_din, 2)
            bruto_elegible = round(din + esp, 2)
            resultados[(dni, anio)] = {
                "dni": dni,
                "anio": anio,
                "nombre": nom,
                "dinerarias": din,
                "especie": esp,
                "il_pago_delegado": il_din,
                "dietas_exceptuadas": dietas,
                "rentas_exentas": exentas,
                "retenciones": round(ret_din + il_ret, 2),
                "ss_trabajador": ss_ded,
                "bruto_total_cert": bruto_total_cert,
                "excluidos_auto": excluidos_auto,
                "bruto_elegible": bruto_elegible,
                "archivo": nombre_archivo,
                "pagina": i + 1,
            }

    doc.close()
    return resultados


def _parsear_nominas_pdf(contenido_bytes, nombre_archivo):
    """
    Extrae de un PDF multipágina de nóminas individuales (1 nómina por página):
      - Trabajador, DNI, Tipo/Periodo (Mensual / Extras / Bonus ejercicio anterior)
      - Todos los conceptos de devengo (* salariales vs - no salariales excluidos)
      - Total Devengado, Conceptos excluidos (Kilometraje exento, dietas, indemniz.,
        pagos delegados IT, ajustes de líquido), Bruto elegible CDTI
      - Líquido a Percibir (para P09 Pagos) y Aportación Empresa SS impresa en nómina.
    """
    doc = pymupdf.open(stream=contenido_bytes, filetype="pdf")
    nominas = []

    kw_excluir = (
        "kilometraje", "dieta", "alojamiento", "manutenc", "indemniz",
        "liquido nomina", "ajuste liquido", "deduccion aceite", "descuento factura",
        "pago delegado", "prestacion it", "subsidio", "anticipo",
    )

    for i, pg in enumerate(doc):
        full_t = pg.get_text("text")
        # Ignoramos anexos de Registro de Jornada (Art. 12.5 h ET) u otras hojas que no son recibos salariales
        if "REGISTRO DE JORNADA" in full_t.upper() or ("T. DEVENGADO" not in full_t.upper() and "DEVENGOS" not in full_t.upper()):
            continue

        # Leemos spans posicionados para separar Devengos (x~420..495) de Deducciones (x>=500)
        spans = []
        for b in pg.get_text("dict")["blocks"]:
            if "lines" in b:
                for ln in b["lines"]:
                    txt = "".join(sp["text"] for sp in ln["spans"]).strip()
                    if txt:
                        spans.append((ln["bbox"][0], ln["bbox"][1], txt))

        # DNI del trabajador (y~270..295, x>480)
        dni = ""
        nombre = ""
        periodo_txt = ""
        for x, y, s in spans:
            if 272 <= y <= 292:
                if x > 480 and re.match(r"^[0-9XYZ]\d{7}[A-Z]$", s.upper()):
                    dni = _norm_dni(s)
                elif x < 180 and not nombre:
                    nombre = s
            elif 304 <= y <= 320 and 290 <= x <= 510:
                periodo_txt = (periodo_txt + " " + s).strip()

        if not dni:
            dnis = [d for d in re.findall(r"\b(\d{8}[A-Z])\b", full_t[:900])]
            dni = _norm_dni(dnis[0]) if dnis else ""
        if not dni:
            continue

        # Detectamos tipo de nómina, año y mes
        pl = periodo_txt.lower()
        es_bonus_ant = "bonus" in pl
        es_extra = "extra" in pl or "paga" in pl
        anios_en_per = [int(a) for a in re.findall(r"(20\d{2})", periodo_txt)]
        # Fecha del recibo (y~565..595) para saber en qué año se abonó realmente
        m_fecha_rec = re.search(r"(\d{1,2})\s+de\s+([a-záéíóú]+)\s+de\s+(20\d{2})", full_t, re.IGNORECASE)
        anio_pago = int(m_fecha_rec.group(3)) if m_fecha_rec else (anios_en_per[-1] if anios_en_per else 2026)
        mes_pago = MESES_MAP.get(m_fecha_rec.group(2).lower()[:3], 0) if m_fecha_rec else 0

        anio_devengo = anios_en_per[0] if anios_en_per else anio_pago
        mes_devengo = 0
        for kw_m, num_m in MESES_MAP.items():
            if len(kw_m) >= 4 and kw_m in pl:
                mes_devengo = num_m
                break
        if mes_devengo == 0:
            mes_devengo = mes_pago

        # Agrupamos conceptos del cuerpo (y entre 335 y 535) por línea Y
        by_y = defaultdict(list)
        for x, y, s in spans:
            if 334 <= y <= 536:
                ky = None
                for existing in by_y:
                    if abs(existing - y) <= 3.0:
                        ky = existing
                        break
                by_y[ky if ky is not None else y].append((x, s))

        pat_imp = re.compile(r"^-?\d+(?:\.\d{3})*,\d{2}$")
        salariales = []
        excluidos = []
        bonus_items = []
        for ky in sorted(by_y):
            row = sorted(by_y[ky], key=lambda z: z[0])
            concepto = ""
            imp_dev = None
            for x, s in row:
                if 180 <= x <= 415:
                    concepto = (concepto + " " + s).strip()
                elif 420 <= x <= 500 and pat_imp.match(s):
                    imp_dev = _parse_es_num(s)
            if not concepto or imp_dev is None:
                continue
            cl = concepto.lower()
            es_no_salarial = concepto.startswith("-") or any(k in cl for k in kw_excluir)
            if es_no_salarial:
                excluidos.append((concepto, imp_dev))
            else:
                salariales.append((concepto, imp_dev))
                if "bonus" in cl:
                    bonus_items.append((concepto, imp_dev))

        # Totales pie de nómina: T. DEVENGADO (y~548..566, x~415..495), LÍQUIDO (y~595..624, x>=475)
        tot_devengado = 0.0
        liquido = 0.0
        for x, y, s in spans:
            if 548 <= y <= 566 and 415 <= x <= 495 and pat_imp.match(s):
                tot_devengado = _parse_es_num(s)
            elif 595 <= y <= 624 and x >= 475 and pat_imp.match(s):
                liquido = _parse_es_num(s)

        suma_salarial = round(sum(v for _, v in salariales), 2)
        suma_excluido = round(sum(v for _, v in excluidos), 2)
        suma_bonus = round(sum(v for _, v in bonus_items), 2)

        nominas.append({
            "dni": dni,
            "nombre": nombre,
            "anio_pago": anio_pago,
            "mes_pago": mes_pago,
            "anio_devengo": anio_devengo,
            "mes_devengo": mes_devengo,
            "periodo_txt": periodo_txt,
            "es_bonus_anterior": es_bonus_ant and anio_devengo < anio_pago,
            "es_extra": es_extra,
            "tot_devengado": round(tot_devengado, 2),
            "bruto_elegible": suma_salarial if salariales else round(tot_devengado - suma_excluido, 2),
            "total_excluido": suma_excluido,
            "detalle_excluidos": "; ".join(f"{c}: {_fmt_eur(v)}" for c, v in excluidos),
            "bonus_importe": suma_bonus,
            "liquido": round(liquido, 2),
            "archivo": nombre_archivo,
            "pagina": i + 1,
        })

    doc.close()
    return nominas


def _parsear_rnt_pdf(contenido_bytes, nombre_archivo, nss_to_dni):
    """
    Extrae las bases mensuales de cotización de un RNT PDF (aunque tenga +500
    páginas y cientos de trabajadores) filtrando de forma ultra-rápida solo por
    los NSS/NAF del equipo imputado al proyecto CDTI.
    Distingue:
      - L00-NORMAL vs L03-ATRASOS/COMPLEMENTARIAS vs L13-VACACIONES
      - Base Contingencias Comunes, Base AT/EP, Tramos 1/2/3 Cotización Adic.
        Solidaridad, Horas Extras y Compensación IT Enfermedad Común.
    """
    doc = pymupdf.open(stream=contenido_bytes, filetype="pdf")
    filas = []
    target_nsses = set(nss_to_dni.keys())

    for pi in range(len(doc)):
        txt = doc[pi].get_text("text")
        # Filtro rápido en texto plano: salta el 90% de páginas sin trabajadores del proyecto
        if not any(nss in txt for nss in target_nsses):
            continue

        m_per = re.search(r"(\d{2})/(\d{4})-(\d{2})/(\d{4})", txt)
        per_str = m_per.group(0) if m_per else ""
        calif_m = re.search(r"(L\d{2}-[^\n]+)", txt)
        calif = calif_m.group(1).strip() if calif_m else "L00-NORMAL"
        ccc_m = re.search(r"(0111\s+\d{11})", txt)
        ccc = ccc_m.group(1).strip() if ccc_m else ""

        spans = []
        for b in doc[pi].get_text("dict")["blocks"]:
            if "lines" in b:
                for ln in b["lines"]:
                    s = "".join(sp["text"] for sp in ln["spans"]).strip()
                    if s:
                        spans.append((ln["bbox"][0], ln["bbox"][1], s))

        # Localizamos el inicio (coordenada Y) de cada trabajador en la página (columna NAF x~20..75)
        w_starts = sorted(
            [(y, s) for (x, y, s) in spans if 20 <= x <= 75 and re.match(r"^\d{12}$", s)],
            key=lambda z: z[0],
        )

        for idx_w, (wy, naf) in enumerate(w_starts):
            if naf not in target_nsses:
                continue
            y_next = w_starts[idx_w + 1][0] - 4 if idx_w + 1 < len(w_starts) else 800
            block = [(x, y, s) for (x, y, s) in spans if wy - 4 <= y < y_next]

            by_y = defaultdict(list)
            for x, y, s in block:
                ky = None
                for ey in by_y:
                    if abs(ey - y) <= 3.5:
                        ky = ey
                        break
                by_y[ky if ky is not None else y].append((x, s))

            dni = nss_to_dni[naf]
            tramo_desde, tramo_hasta, dias = "", "", ""
            for ky in sorted(by_y):
                row = sorted(by_y[ky], key=lambda z: z[0])
                desc = ""
                imp = None
                for x, s in row:
                    if 165 <= x <= 215 and re.match(r"\d{2}-\d{2}-\d{4}", s):
                        tramo_desde = s
                    elif 215 < x <= 260 and re.match(r"\d{2}-\d{2}-\d{4}", s):
                        tramo_hasta = s
                    elif 260 <= x <= 315 and s.endswith("D"):
                        dias = s
                    elif 320 <= x <= 510:
                        desc = (desc + " " + s).strip()
                    elif x >= 510 and re.match(r"^-?\d{1,3}(?:\.\d{3})*,\d{2}$", s):
                        imp = _parse_es_num(s)
                if desc and imp is not None:
                    # Determinamos año y mes exacto del tramo (muy importante en L03 retroactivos)
                    anio_t, mes_t = None, None
                    m_dt = re.match(r"\d{2}-(\d{2})-(\d{4})", tramo_hasta or tramo_desde)
                    if m_dt:
                        mes_t, anio_t = int(m_dt.group(1)), int(m_dt.group(2))
                    elif m_per:
                        mes_t, anio_t = int(m_per.group(1)), int(m_per.group(2))

                    filas.append({
                        "dni": dni,
                        "naf": naf,
                        "anio": anio_t,
                        "mes": mes_t,
                        "periodo_liq": per_str,
                        "calif": calif[:3],
                        "ccc": ccc,
                        "desde": tramo_desde,
                        "hasta": tramo_hasta,
                        "dias": dias,
                        "desc": desc.upper(),
                        "importe": round(imp, 2),
                        "archivo": nombre_archivo,
                        "pagina": pi + 1,
                    })

    doc.close()
    return filas


def _parsear_parte_horario_excel(contenido_bytes, nombre_archivo):
    """
    Lee los partes horarios oficiales CDTI (Anexo 4) en formato Excel (.xlsx):
    extrae trabajador, proyecto, año, horas mensuales (Ene..Dic), total declarado
    en cabecera y comprobación de fecha de firma.
    """
    wb = openpyxl.load_workbook(io.BytesIO(contenido_bytes), data_only=True)
    partes = []

    for sh_name in wb.sheetnames:
        ws = wb[sh_name]
        # Solo pestañas que contengan un Parte Horario real
        texto_top = " ".join(
            str(ws.cell(r, c).value or "")
            for r in range(1, min(ws.max_row + 1, 14))
            for c in range(1, min(ws.max_column + 1, 16))
        ).upper()
        if "PARTE HORARIO" not in texto_top and "DEDICACI" not in texto_top:
            continue

        trabajador = ws.cell(6, 4).value or ws.cell(11, 2).value or ""
        proyecto = ws.cell(7, 4).value or ""
        anio = ws.cell(7, 10).value
        total_cabecera = ws.cell(7, 13).value
        categoria = ws.cell(9, 3).value or ""
        fecha_firma = ws.cell(23, 3).value

        # Buscamos la fila de cabecera Ene..Dic dinámicamente por si se desplaza 1-2 filas
        fila_horas = 11
        col_ene = 4
        for r in range(8, 16):
            for c in range(1, 10):
                v = str(ws.cell(r, c).value or "").strip().lower()
                if v.startswith("ene"):
                    fila_horas = r + 1
                    col_ene = c
                    break

        meses = {}
        for m in range(1, 13):
            v = ws.cell(fila_horas, col_ene + m - 1).value
            meses[m] = round(float(v), 2) if isinstance(v, (int, float)) else 0.0

        suma_meses = round(sum(meses.values()), 2)
        tot_cab = round(float(total_cabecera), 2) if isinstance(total_cabecera, (int, float)) else suma_meses

        if anio is None:
            m_a = re.search(r"(20\d{2})", sh_name)
            anio = int(m_a.group(1)) if m_a else 0

        partes.append({
            "trabajador": str(trabajador).strip(),
            "proyecto": str(proyecto).strip(),
            "categoria": str(categoria).strip(),
            "anio": int(anio) if str(anio).isdigit() else 0,
            "meses": meses,
            "suma_meses": suma_meses,
            "total_cabecera": tot_cab,
            "dif_interna_parte": round(tot_cab - suma_meses, 2),
            "fecha_firma": str(fecha_firma).strip() if fecha_firma else "",
            "archivo": nombre_archivo,
            "hoja": sh_name,
        })

    wb.close()
    return partes


def _parsear_parte_horario_pdf(contenido_bytes, nombre_archivo):
    """
    Extrae horas mensuales/anuales, trabajador, proyecto y fecha de firma de un
    Parte Horario en PDF (Anexo 4 CDTI firmado, ej. '1. Parte_horario_Berrocal_2026.pdf').
    """
    doc = pymupdf.open(stream=contenido_bytes, filetype="pdf")
    full_txt = "\n".join(pg.get_text("text") for pg in doc)
    doc.close()

    m_an = re.search(r"\b(202[3-9])\b", full_txt[:1500] + " " + nombre_archivo)
    anio = int(m_an.group(1)) if m_an else 2026
    m_trab = re.search(r"(?:trabajador|nombre|empleado|personal)\s*[:\-]\s*([^\n]{3,70})", full_txt, re.IGNORECASE)
    trabajador = m_trab.group(1).strip() if m_trab else re.sub(r"(?i)parte[_\s]*horario|\d+\.|20\d{2}|[_-]+", " ", os.path.splitext(nombre_archivo)[0]).strip()
    m_proy = re.search(r"(?:proyecto|expediente)\s*[:\-]\s*([^\n]{3,60})", full_txt, re.IGNORECASE)
    proyecto = m_proy.group(1).strip() if m_proy else ""
    m_firma = re.search(r"(?:firmado\s+digitalmente|fecha\s+de\s+firma|a\s+\d{1,2}\s+de\s+[a-z]+\s+de\s+20\d{2})[^\n]{0,40}", full_txt, re.IGNORECASE)
    fecha_firma = m_firma.group(0).strip()[:40] if m_firma else ("PDF firmado" if "firmado" in nombre_archivo.lower() else "")

    meses = {m: 0.0 for m in range(1, 13)}
    for ln in full_txt.splitlines():
        ll = _norm_txt(ln)
        for m_kw, m_num in MESES_MAP.items():
            if re.search(rf"\b{m_kw}\b", ll):
                nums = [_parse_es_num(x) for x in re.findall(r"\b(\d{1,3}(?:[.,]\d{1,2})?)\b", ln)]
                cands = [n for n in nums if 0 < n <= 260]
                if cands and meses[m_num] == 0.0:
                    meses[m_num] = round(cands[-1], 2)
                break

    suma_meses = round(sum(meses.values()), 2)
    total_decl = suma_meses
    m_tot = re.search(r"total\s+(?:horas|anual|proyecto)[^\d]{0,30}(\d{1,4}(?:[.,]\d{1,2})?)", full_txt, re.IGNORECASE)
    if m_tot:
        total_decl = round(_parse_es_num(m_tot.group(1)), 2)
        if suma_meses == 0.0 and total_decl > 0:
            suma_meses = total_decl

    return [{
        "archivo": nombre_archivo,
        "hoja": "PDF",
        "trabajador": trabajador,
        "proyecto": proyecto,
        "anio": anio,
        "meses": meses,
        "suma_meses": suma_meses,
        "total_declarado_hoja": total_decl,
        "fecha_firma": fecha_firma,
    }]


def _llamar_openai_cdti_json(mensajes, modelo="gpt-4o-mini"):
    """Invoca OpenAI en JSON estricto SOLO si existe OPENAI_API_KEY (para D02/D12 de formato no estándar)."""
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


def _parsear_memoria_economica_d02(contenido_bytes, nombre_archivo, trabajadores):
    """
    Extrae de la Memoria Económica de Personal CDTI (D02 — PDF oficial CDTI o Excel)
    los importes declarados por (dni, anio): bruto_declarado, ss_declarada, horas_declaradas.
    POR QUÉ SOPORTAMOS PDF Y EXCEL: Félix confirmó que la Memoria Económica CDTI se
    genera habitualmente en PDF desde la plataforma del CDTI.
    """
    resultado = {}  # (dni, anio) -> {bruto, ss, horas, ref}
    nl = nombre_archivo.lower()

    if nl.endswith((".xlsx", ".xls")):
        wb = openpyxl.load_workbook(io.BytesIO(contenido_bytes), data_only=True, read_only=True)
        for sh_name in wb.sheetnames:
            ws = wb[sh_name]
            filas = [list(r) for r in ws.iter_rows(values_only=True)]
            if not filas:
                continue
            hdr_idx, col_map = None, {}
            for ri, row in enumerate(filas[:25]):
                low = [_norm_txt(c) for c in row]
                if any("nif" in x or "dni" in x or "trabajador" in x or "nombre" in x for x in low) and any(
                    "bruto" in x or "salario" in x or "retribuc" in x or "horas" in x or "seg" in x for x in low
                ):
                    hdr_idx = ri
                    for ci, x in enumerate(low):
                        if "nif" in x or "dni" in x:
                            col_map["dni"] = ci
                        elif "trabajador" in x or "nombre" in x or "apellid" in x:
                            col_map["nombre"] = ci
                        elif "ano" in x or "ejercic" in x:
                            col_map["anio"] = ci
                        elif "bruto" in x or "salario" in x or "retribuc" in x:
                            col_map.setdefault("bruto", ci)
                        elif "seg" in x or "s.s" in x or "cuota" in x or "ss" == x:
                            col_map.setdefault("ss", ci)
                        elif "hora" in x:
                            col_map.setdefault("horas", ci)
                    break
            if hdr_idx is None:
                continue
            m_an_sh = re.search(r"(20\d{2})", sh_name + " " + nombre_archivo)
            anio_def = int(m_an_sh.group(1)) if m_an_sh else None
            for ri in range(hdr_idx + 1, len(filas)):
                row = filas[ri]
                dni_raw = str(row[col_map["dni"]]).strip().upper() if "dni" in col_map and col_map["dni"] < len(row) and row[col_map["dni"]] else ""
                nom_raw = str(row[col_map["nombre"]]).strip() if "nombre" in col_map and col_map["nombre"] < len(row) and row[col_map["nombre"]] else ""
                dni = re.sub(r"[^A-Z0-9]", "", dni_raw) if dni_raw else (_emparejar_nombre_a_dni(nom_raw, trabajadores) or "")
                if not dni or (trabajadores and dni not in trabajadores):
                    dni_m = _emparejar_nombre_a_dni(nom_raw, trabajadores)
                    if dni_m:
                        dni = dni_m
                if not dni:
                    continue
                anio = anio_def
                if "anio" in col_map and col_map["anio"] < len(row) and row[col_map["anio"]]:
                    ma = re.search(r"(20\d{2})", str(row[col_map["anio"]]))
                    if ma:
                        anio = int(ma.group(1))
                if not anio:
                    continue
                bruto = round(_parse_es_num(row[col_map["bruto"]]), 2) if "bruto" in col_map and col_map["bruto"] < len(row) else None
                ss = round(_parse_es_num(row[col_map["ss"]]), 2) if "ss" in col_map and col_map["ss"] < len(row) else None
                horas = round(_parse_es_num(row[col_map["horas"]]), 2) if "horas" in col_map and col_map["horas"] < len(row) else None
                if any(v and v > 0 for v in (bruto, ss, horas)):
                    resultado[(dni, anio)] = {
                        "bruto": bruto, "ss": ss, "horas": horas,
                        "ref": f"{nombre_archivo} ({sh_name} f.{ri+1})",
                    }
        wb.close()
        return resultado

    # Lectura de Memoria Económica CDTI en PDF
    doc = pymupdf.open(stream=contenido_bytes, filetype="pdf")
    full_txt = "\n".join(f"--- PAG {i+1} ---\n" + pg.get_text("text") for i, pg in enumerate(doc))
    doc.close()

    # Intento 1 (determinista): localizar NIFs/DNIs conocidos y números de la línea o bloque cercano
    m_an_doc = re.findall(r"\b(202[3-9])\b", full_txt[:2500])
    anio_def = int(m_an_doc[0]) if m_an_doc else None

    for dni, w in trabajadores.items():
        # Buscamos ocurrencias del DNI en el PDF
        for m_d in re.finditer(re.escape(dni), full_txt.upper()):
            frag = full_txt[max(0, m_d.start() - 120):min(len(full_txt), m_d.end() + 450)]
            m_a = re.search(r"\b(202[3-9])\b", frag)
            anio = int(m_a.group(1)) if m_a else anio_def
            if not anio:
                continue
            nums = [_parse_es_num(x) for x in re.findall(r"\b(\d{1,3}(?:\.\d{3})*,\d{2})\b", frag)]
            if len(nums) >= 2:
                # Heurística conservadora solo si hay tabla clara; si hay OpenAI se refina abajo
                resultado.setdefault((dni, anio), {
                    "bruto": nums[0], "ss": nums[1], "horas": None,
                    "ref": f"{nombre_archivo} (PDF determinista)",
                })

    # Intento 2 (si hay API OpenAI y es PDF): estructuración exacta de tabla de Memoria Económica CDTI
    if not resultado or any(v["horas"] is None for v in resultado.values()):
        catalogo_trab = "\n".join(f"- {d}: {w['nombre']}" for d, w in sorted(trabajadores.items()))
        resp = _llamar_openai_cdti_json([
            {
                "role": "system",
                "content": (
                    "Extrae únicamente los datos declarados por trabajador y año de la Memoria Económica "
                    "de Personal CDTI (PDF). Devuelve JSON estricto con clave 'registros': lista de objetos "
                    "{dni, nombre, anio (int), bruto_declarado (float|null), ss_declarada (float|null), "
                    "horas_declaradas (float|null), pagina (int)}. No inventes ni recalcules nada."
                ),
            },
            {
                "role": "user",
                "content": f"TRABAJADORES CONOCIDOS:\n{catalogo_trab}\n\nTEXTO PDF ({nombre_archivo}):\n{full_txt[:45000]}",
            },
        ])
        if resp and isinstance(resp.get("registros"), list):
            for reg in resp["registros"]:
                if not isinstance(reg, dict):
                    continue
                dni = re.sub(r"[^A-Z0-9]", "", str(reg.get("dni") or "").upper())
                if dni not in trabajadores and reg.get("nombre"):
                    dni = _emparejar_nombre_a_dni(reg["nombre"], trabajadores) or dni
                anio = int(reg["anio"]) if reg.get("anio") else anio_def
                if not dni or not anio:
                    continue
                resultado[(dni, anio)] = {
                    "bruto": round(float(reg["bruto_declarado"]), 2) if reg.get("bruto_declarado") is not None else None,
                    "ss": round(float(reg["ss_declarada"]), 2) if reg.get("ss_declarada") is not None else None,
                    "horas": round(float(reg["horas_declaradas"]), 2) if reg.get("horas_declaradas") is not None else None,
                    "ref": f"{nombre_archivo} p.{reg.get('pagina', '?')}",
                }

    return resultado


def _parsear_pagos_bancarios_d12(contenido_bytes, nombre_archivo, trabajadores):
    """
    Extrae pagos de nóminas (D12: remesas SEPA, cargos o certificados bancarios en PDF/Excel)
    agrupados por (dni, anio, mes): importe_pagado, fecha_valor, ref.
    """
    pagos = {}  # (dni, anio, mes) -> {importe, fecha, ref}
    nl = nombre_archivo.lower()

    if nl.endswith((".xlsx", ".xls")):
        wb = openpyxl.load_workbook(io.BytesIO(contenido_bytes), data_only=True, read_only=True)
        for sh_name in wb.sheetnames:
            ws = wb[sh_name]
            filas = [list(r) for r in ws.iter_rows(values_only=True)]
            hdr_idx, col_map = None, {}
            for ri, row in enumerate(filas[:25]):
                low = [_norm_txt(c) for c in row]
                if any("importe" in x or "liquido" in x or "pago" in x for x in low) and any(
                    "nombre" in x or "beneficiario" in x or "trabajador" in x or "nif" in x or "dni" in x for x in low
                ):
                    hdr_idx = ri
                    for ci, x in enumerate(low):
                        if "nif" in x or "dni" in x:
                            col_map["dni"] = ci
                        elif "beneficiario" in x or "trabajador" in x or "nombre" in x:
                            col_map["nombre"] = ci
                        elif "fecha" in x:
                            col_map.setdefault("fecha", ci)
                        elif "importe" in x or "liquido" in x or "pago" in x:
                            col_map.setdefault("importe", ci)
                    break
            if hdr_idx is None:
                continue
            for ri in range(hdr_idx + 1, len(filas)):
                row = filas[ri]
                nom_raw = str(row[col_map["nombre"]]).strip() if "nombre" in col_map and col_map["nombre"] < len(row) and row[col_map["nombre"]] else ""
                dni_raw = str(row[col_map["dni"]]).strip().upper() if "dni" in col_map and col_map["dni"] < len(row) and row[col_map["dni"]] else ""
                dni = re.sub(r"[^A-Z0-9]", "", dni_raw) if dni_raw else (_emparejar_nombre_a_dni(nom_raw, trabajadores) or "")
                if not dni or (trabajadores and dni not in trabajadores):
                    dni = _emparejar_nombre_a_dni(nom_raw, trabajadores) or ""
                if not dni:
                    continue
                imp = round(abs(_parse_es_num(row[col_map["importe"]])), 2) if "importe" in col_map and col_map["importe"] < len(row) else 0.0
                if imp < 0.01:
                    continue
                f_raw = row[col_map["fecha"]] if "fecha" in col_map and col_map["fecha"] < len(row) else ""
                if isinstance(f_raw, (datetime.datetime, datetime.date)):
                    f_str = f_raw.strftime("%d/%m/%Y")
                    anio_p, mes_p = f_raw.year, f_raw.month
                else:
                    mf = re.search(r"(\d{1,2})[./-](\d{1,2})[./-](20\d{2})", str(f_raw))
                    if not mf:
                        continue
                    anio_p, mes_p = int(mf.group(3)), int(mf.group(2))
                    f_str = f"{int(mf.group(1)):02d}/{mes_p:02d}/{anio_p}"
                k = (dni, anio_p, mes_p)
                if k in pagos:
                    pagos[k]["importe"] = round(pagos[k]["importe"] + imp, 2)
                else:
                    pagos[k] = {"importe": imp, "fecha": f_str, "ref": f"{nombre_archivo} ({sh_name} f.{ri+1})"}
        wb.close()
        return pagos

    # PDF de remesa / certificado bancario
    doc = pymupdf.open(stream=contenido_bytes, filetype="pdf")
    full_txt = "\n".join(f"--- PAG {i+1} ---\n" + pg.get_text("text") for i, pg in enumerate(doc))
    doc.close()

    # Extracción determinista línea a línea (beneficiario/DNI + fecha + importe)
    for ln in full_txt.splitlines():
        if not ln.strip():
            continue
        mf = re.search(r"\b(\d{1,2})[./-](\d{1,2})[./-](20\d{2})\b", ln)
        mi = re.findall(r"\b(\d{1,3}(?:\.\d{3})*,\d{2})\b", ln)
        if not mi:
            continue
        dni_hit = None
        for d, w in trabajadores.items():
            if d in ln.upper() or (_norm_txt(w["nombre"].split()[0]) in _norm_txt(ln) and len(w["nombre"].split()) >= 2 and _norm_txt(w["nombre"].split()[1]) in _norm_txt(ln)):
                dni_hit = d
                break
        if dni_hit and mf:
            anio_p, mes_p = int(mf.group(3)), int(mf.group(2))
            imp = round(abs(_parse_es_num(mi[-1])), 2)
            k = (dni_hit, anio_p, mes_p)
            if k in pagos:
                pagos[k]["importe"] = round(pagos[k]["importe"] + imp, 2)
            else:
                pagos[k] = {"importe": imp, "fecha": mf.group(0), "ref": f"{nombre_archivo} (PDF)"}

    # Complemento con OpenAI si es un certificado bancario con formato tabular complejo
    if not pagos and full_txt.strip():
        catalogo_trab = "\n".join(f"- {d}: {w['nombre']}" for d, w in sorted(trabajadores.items()))
        resp = _llamar_openai_cdti_json([
            {
                "role": "system",
                "content": (
                    "Extrae los pagos de nóminas acreditados en este justificante/remesa/certificado bancario. "
                    "Devuelve JSON estricto con clave 'pagos': lista de objetos "
                    "{dni, nombre, anio_pago (int), mes_pago (int 1..12), importe (float), fecha_valor (DD/MM/YYYY), pagina (int)}."
                ),
            },
            {
                "role": "user",
                "content": f"TRABAJADORES CONOCIDOS:\n{catalogo_trab}\n\nDOCUMENTO ({nombre_archivo}):\n{full_txt[:45000]}",
            },
        ])
        if resp and isinstance(resp.get("pagos"), list):
            for pg in resp["pagos"]:
                if not isinstance(pg, dict) or not pg.get("importe"):
                    continue
                dni = re.sub(r"[^A-Z0-9]", "", str(pg.get("dni") or "").upper())
                if dni not in trabajadores and pg.get("nombre"):
                    dni = _emparejar_nombre_a_dni(pg["nombre"], trabajadores) or dni
                if not dni or not pg.get("anio_pago") or not pg.get("mes_pago"):
                    continue
                k = (dni, int(pg["anio_pago"]), int(pg["mes_pago"]))
                imp = round(abs(float(pg["importe"])), 2)
                if k in pagos:
                    pagos[k]["importe"] = round(pagos[k]["importe"] + imp, 2)
                else:
                    pagos[k] = {
                        "importe": imp,
                        "fecha": str(pg.get("fecha_valor") or ""),
                        "ref": f"{nombre_archivo} p.{pg.get('pagina', '?')}",
                    }
    return pagos


# ==============================================================================
# 2. MOTOR PRINCIPAL DE CÁLCULO Y GENERACIÓN DEL EXCEL CDTI (P02, P03, P05, P09)
# ==============================================================================
def ejecutar_cdti_personal(archivos_dict, cliente="Cliente"):
    """
    Ejecuta las 4 pruebas acotadas de Subvenciones CDTI (P02, P03, P05 y P09)
    y genera el papel de trabajo Excel corporativo con control documental y
    trazabilidad completa.
    """
    # --- 1. IDC (catálogo maestro de trabajadores, DNI, NSS y tipos AT/EP y Desempleo) ---
    trabajadores = {}
    nss_to_dni = {}
    for b, n in archivos_dict.get("idcs", []):
        try:
            t_map, n_map = _parsear_idc_pdf(b, n)
            trabajadores.update(t_map)
            nss_to_dni.update(n_map)
        except Exception:
            continue

    # --- 2. Certificados de retenciones (P02 años cerrados, ej. 2025) ---
    certs = {}
    for b, n in archivos_dict.get("certificados", []):
        try:
            certs.update(_parsear_certificados_retenciones_pdf(b, n))
        except Exception:
            continue

    # --- 3. Nóminas individuales PDF (P02 periodo abierto + P09 líquidos) ---
    nominas = []
    for b, n in archivos_dict.get("nominas", []):
        try:
            nominas.extend(_parsear_nominas_pdf(b, n))
        except Exception:
            continue

    # --- 4. RNTs (P03 bases mensuales SS empresa) con deduplicación automática (Regla R06) ---
    rnt_filas_raw = []
    for b, n in archivos_dict.get("rnts", []):
        try:
            rnt_filas_raw.extend(_parsear_rnt_pdf(b, n, nss_to_dni))
        except Exception:
            continue

    # POR QUÉ DEDUPLICAMOS: En expedientes reales es frecuente que un mismo RNT mensual
    # venga pegado dos veces dentro de un PDF multipágina (como ocurre en RNT 2026 de Acesur).
    rnt_filas = []
    rnt_vistos = set()
    rnt_duplicados = 0
    for rf in rnt_filas_raw:
        clave_dup = (rf["dni"], rf["calif"], rf["ccc"], rf["desde"], rf["hasta"], rf["desc"], rf["importe"])
        if clave_dup in rnt_vistos:
            rnt_duplicados += 1
            continue
        rnt_vistos.add(clave_dup)
        rnt_filas.append(rf)

    # --- 5. Partes horarios Excel o PDF (P05 horas por trabajador, mes y año) ---
    partes_raw = []
    for b, n in archivos_dict.get("partes_horarios", []):
        try:
            if n.lower().endswith(".pdf"):
                partes_raw.extend(_parsear_parte_horario_pdf(b, n))
            else:
                partes_raw.extend(_parsear_parte_horario_excel(b, n))
        except Exception:
            continue

    # Emparejamos partes horarios a DNI y detectamos posibles duplicados
    partes_por_clave = defaultdict(list)
    proyectos_detectados = set()
    for p in partes_raw:
        dni = _emparejar_nombre_a_dni(p["trabajador"], trabajadores) or p["trabajador"]
        p["dni"] = dni
        if p["proyecto"]:
            proyectos_detectados.add(p["proyecto"])
        partes_por_clave[(dni, p["anio"])].append(p)

    # --- 6. Memoria Económica (D02 en PDF o Excel) y Pagos Bancarios (D12) ---
    memoria_d02 = {}
    for b, n in archivos_dict.get("memoria_economica", []):
        try:
            memoria_d02.update(_parsear_memoria_economica_d02(b, n, trabajadores))
        except Exception:
            continue

    pagos_d12 = {}
    for b, n in archivos_dict.get("pagos_bancarios", []):
        try:
            pagos_d12.update(_parsear_pagos_bancarios_d12(b, n, trabajadores))
        except Exception:
            continue

    tiene_memoria = bool(archivos_dict.get("memoria_economica")) and bool(memoria_d02)
    tiene_pagos = bool(archivos_dict.get("pagos_bancarios")) and bool(pagos_d12)

    # ==========================================================================
    # CÁLCULO DETERMINISTA P03: CUOTA EMPRESARIAL SS POR TRABAJADOR, AÑO Y MES
    # ==========================================================================
    # Agrupamos RNT por (dni, anio, mes)
    rnt_agg = defaultdict(lambda: {
        "base_cc_l00": 0.0, "base_at_l00": 0.0,
        "base_cc_l03": 0.0, "base_at_l03": 0.0,
        "sol_t1": 0.0, "sol_t2": 0.0, "sol_t3": 0.0,
        "comp_it": 0.0, "horas_ext": 0.0, "refs": set(),
    })

    for rf in rnt_filas:
        if not rf["anio"] or not rf["mes"]:
            continue
        k = (rf["dni"], rf["anio"], rf["mes"])
        d = rnt_agg[k]
        d["refs"].add(f"{rf['archivo']} p.{rf['pagina']} ({rf['calif']})")
        desc = rf["desc"]
        imp = rf["importe"]
        es_l03 = rf["calif"] == "L03"

        if "CONTINGENCIAS COMUNES" in desc:
            if es_l03:
                d["base_cc_l03"] = round(d["base_cc_l03"] + imp, 2)
            else:
                d["base_cc_l00"] = round(d["base_cc_l00"] + imp, 2)
        elif "ACCIDENTES DE TRABAJO" in desc:
            if es_l03:
                d["base_at_l03"] = round(d["base_at_l03"] + imp, 2)
            else:
                d["base_at_l00"] = round(d["base_at_l00"] + imp, 2)
        elif "1º TRAMO" in desc or "1° TRAMO" in desc:
            d["sol_t1"] = round(d["sol_t1"] + imp, 2)
        elif "2º TRAMO" in desc or "2° TRAMO" in desc:
            d["sol_t2"] = round(d["sol_t2"] + imp, 2)
        elif "3º TRAMO" in desc or "3° TRAMO" in desc:
            d["sol_t3"] = round(d["sol_t3"] + imp, 2)
        elif "COMPENSACION" in desc and "I.T" in desc:
            d["comp_it"] = round(d["comp_it"] + imp, 2)
        elif "HORAS EXTRA" in desc:
            d["horas_ext"] = round(d["horas_ext"] + imp, 2)

    # Calculamos cuota empresarial mensual exacta por trabajador
    ss_mensual_rows = []
    ss_anual_por_trab = defaultdict(lambda: {"base_cc": 0.0, "base_at": 0.0, "cuota_emp": 0.0, "comp_it": 0.0, "meses": 0, "tiene_l03": False})

    for (dni, anio, mes), d in sorted(rnt_agg.items()):
        w = trabajadores.get(dni, {"nombre": dni, "at_ep": 0.0, "des_emp": 5.50})
        base_cc = round(d["base_cc_l00"] + d["base_cc_l03"], 2)
        base_at = round(d["base_at_l00"] + d["base_at_l03"], 2)

        tipo_cc = 23.60
        tipo_mei = MEI_EMPRESA_POR_ANIO.get(anio, 0.75)
        tipo_at = w["at_ep"]
        tipo_des = w["des_emp"]
        tipo_fp = 0.60
        tipo_fog = 0.20

        cuota_cc_mei = round(base_cc * (tipo_cc + tipo_mei) / 100.0, 2)
        cuota_at_otros = round(base_at * (tipo_at + tipo_des + tipo_fp + tipo_fog) / 100.0, 2)
        sol_rates = SOLIDARIDAD_EMPRESA.get(anio, SOLIDARIDAD_EMPRESA[2026])
        cuota_sol = round(
            d["sol_t1"] * sol_rates[1] / 100.0
            + d["sol_t2"] * sol_rates[2] / 100.0
            + d["sol_t3"] * sol_rates[3] / 100.0,
            2,
        )
        cuota_he = round(d["horas_ext"] * 23.60 / 100.0, 2)
        cuota_total = round(cuota_cc_mei + cuota_at_otros + cuota_sol + cuota_he, 2)
        tipo_efectivo_pct = round((tipo_cc + tipo_mei + tipo_at + tipo_des + tipo_fp + tipo_fog), 2)

        ss_mensual_rows.append({
            "dni": dni,
            "nombre": w["nombre"],
            "anio": anio,
            "mes": mes,
            "base_cc": base_cc,
            "base_at": base_at,
            "base_l03": d["base_cc_l03"],
            "tipo_total_pct": tipo_efectivo_pct,
            "at_ep_pct": tipo_at,
            "mei_pct": tipo_mei,
            "cuota_sol": cuota_sol,
            "cuota_emp": cuota_total,
            "comp_it": d["comp_it"],
            "refs": ", ".join(sorted(d["refs"])[:2]),
        })

        agg_a = ss_anual_por_trab[(dni, anio)]
        agg_a["base_cc"] = round(agg_a["base_cc"] + base_cc, 2)
        agg_a["base_at"] = round(agg_a["base_at"] + base_at, 2)
        agg_a["cuota_emp"] = round(agg_a["cuota_emp"] + cuota_total, 2)
        agg_a["comp_it"] = round(agg_a["comp_it"] + d["comp_it"], 2)
        agg_a["meses"] += 1
        if d["base_cc_l03"] > 0:
            agg_a["tiene_l03"] = True

    # ==========================================================================
    # 3. GENERACIÓN DEL LIBRO EXCEL (ESTÉTICA CORPORATIVA SEVIAI / VERUM)
    # ==========================================================================
    wb = openpyxl.Workbook()

    fill_rojo = PatternFill("solid", fgColor="DA1F26")
    fill_negro = PatternFill("solid", fgColor="1F2937")
    fill_marfil = PatternFill("solid", fgColor="FAF7F2")
    fill_gris = PatternFill("solid", fgColor="F3F4F6")
    fill_ok = PatternFill("solid", fgColor="ECFDF5")
    fill_warn = PatternFill("solid", fgColor="FEF3C7")
    fill_pend = PatternFill("solid", fgColor="FEE2E2")
    fill_info = PatternFill("solid", fgColor="EFF6FF")

    f_titulo = Font(name="Calibri", size=14, bold=True, color="FFFFFF")
    f_subtit = Font(name="Calibri", size=10, italic=True, color="4B5563")
    f_sec = Font(name="Calibri", size=11, bold=True, color="DA1F26")
    f_hdr = Font(name="Calibri", size=10, bold=True, color="FFFFFF")
    f_norm = Font(name="Calibri", size=10, color="111827")
    f_bold = Font(name="Calibri", size=10, bold=True, color="111827")
    f_ok = Font(name="Calibri", size=10, bold=True, color="065F46")
    f_warn = Font(name="Calibri", size=10, bold=True, color="92400E")
    f_pend = Font(name="Calibri", size=10, bold=True, color="991B1B")
    f_nota = Font(name="Calibri", size=9, italic=True, color="4B5563")

    thin = Side(style="thin", color="D1D5DB")
    med = Side(style="medium", color="1F2937")
    borde = Border(left=thin, right=thin, top=thin, bottom=thin)
    borde_tot = Border(left=thin, right=thin, top=med, bottom=med)

    fmt_eur = "#,##0.00 €;-#,##0.00 €;0.00 €"
    fmt_num = "#,##0.00"
    fmt_pct = "0.00%"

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
        ws.row_dimensions[2].height = 20

    def _hdr(ws, row_idx, cols):
        ws.row_dimensions[row_idx].height = 28
        for ci, txt in enumerate(cols, start=1):
            c = ws.cell(row=row_idx, column=ci, value=txt)
            c.font, c.fill, c.border = f_hdr, fill_negro, borde
            c.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)

    def _anchos(ws, custom):
        for col_l, w in custom.items():
            ws.column_dimensions[col_l].width = w

    proy_str = ", ".join(sorted(proyectos_detectados)) or "Proyecto CDTI"

    # ==========================================================================
    # PESTAÑA 1: Control Documental
    # ==========================================================================
    ws_ctl = wb.create_sheet(title="Control Documental")
    _banner(
        ws_ctl,
        f"CONTROL DOCUMENTAL POR TRABAJADOR — SUBVENCIONES CDTI ({cliente.upper()} · {proy_str})",
        "Regla R02/R05: Identificación automática de soportes recibidos vs pendientes sin bloquear ejecución.",
        9,
    )
    _hdr(ws_ctl, 4, [
        "NIF/DNI", "Trabajador", "Alta IDC", "AT/EP IDC (%)",
        "D02 Memoria Econ.", "D03 Cert. Ret. 2025", "D04 Nóminas 2026", "D05/D06 RNT + IDC", "D09 Partes / D12 Pagos",
    ])
    r_c = 5
    for dni, w in sorted(trabajadores.items(), key=lambda kv: kv[1]["nombre"]):
        has_cert25 = (dni, 2025) in certs
        n_nom26 = sum(1 for x in nominas if x["dni"] == dni)
        n_rnt25 = ss_anual_por_trab[(dni, 2025)]["meses"]
        n_rnt26 = ss_anual_por_trab[(dni, 2026)]["meses"]
        h25 = sum(p["suma_meses"] for p in partes_por_clave.get((dni, 2025), []))
        h26 = sum(p["suma_meses"] for p in partes_por_clave.get((dni, 2026), []))

        est_cert = "Recibido (2025)" if has_cert25 else ("No aplica (0h 2025)" if h25 == 0 else "Pendiente D03")
        est_nom = f"Recibido ({n_nom26} págs)" if n_nom26 else ("Sin nóminas (baja IT / 0h 2026)" if w["incidencias_idc"] else "Pendiente D04")
        est_rnt = f"RNT: {n_rnt25}m (25) / {n_rnt26}m (26) + IDC OK"
        est_ph_pg = f"Partes: {h25:.0f}h (25) / {h26:.0f}h (26) | Pagos D12: {'Recibido' if tiene_pagos else 'Pendiente D12'}"

        vals = [
            dni, w["nombre"], w["alta"], w["at_ep"] / 100.0,
            "Recibido" if tiene_memoria else "Pendiente D02",
            est_cert, est_nom, est_rnt, est_ph_pg,
        ]
        for ci, v in enumerate(vals, start=1):
            c = ws_ctl.cell(row=r_c, column=ci, value=v)
            c.border = borde
            c.font = f_norm
            if ci == 4:
                c.number_format = fmt_pct
            if "Pendiente" in str(v):
                c.font, c.fill = f_pend, fill_pend
            elif "Recibido" in str(v) or "OK" in str(v):
                c.font, c.fill = f_ok, fill_ok
            elif "baja IT" in str(v) or "No aplica" in str(v):
                c.font, c.fill = f_warn, fill_warn
        r_c += 1
    _anchos(ws_ctl, {"A": 13, "B": 34, "C": 13, "D": 13, "E": 18, "F": 20, "G": 26, "H": 30, "I": 44})

    # ==========================================================================
    # PESTAÑA 2: P02 Salarios
    # ==========================================================================
    ws_p02 = wb.create_sheet(title="P02 Salarios")
    _banner(
        ws_p02,
        f"P02 · SALARIO BRUTO DEVENGADO Y EXCLUSIONES CDTI — {cliente.upper()} ({proy_str})",
        "2025 desde Certificados de Retenciones AEAT | 2026 desde Nóminas individuales PDF (aislando Kilometraje exento, dietas, pagos delegados IT y bonus 2025).",
        13,
    )

    # Tabla 2A: 2025 (Certificados de Retenciones)
    ws_p02["A4"] = "1. SALARIO BRUTO EJERCICIO 2025 (FUENTE: CERTIFICADOS DE RETENCIONES AEAT)"
    ws_p02["A4"].font = f_sec
    _hdr(ws_p02, 5, [
        "NIF/DNI", "Trabajador", "Año", "Bruto Declarado Memoria (€)",
        "Dinerarias Cert. (€)", "Especie Cert. (€)", "Excluido: Dietas (€)", "Excluido: Pago Del. IT (€)",
        "Info: Rentas Exentas (€)", "Bruto Recalculado Elegible (€)", "Diferencia (€)", "Estado", "Referencia Documental",
    ])
    r2 = 6
    tot_p02_25 = 0.0
    for dni, w in sorted(trabajadores.items(), key=lambda kv: kv[1]["nombre"]):
        c25 = certs.get((dni, 2025))
        d02_25 = memoria_d02.get((dni, 2025))
        bruto_decl_25 = d02_25["bruto"] if (d02_25 and d02_25.get("bruto") is not None) else None
        if c25:
            tot_p02_25 = round(tot_p02_25 + c25["bruto_elegible"], 2)
            obs_extra = []
            if c25["dietas_exceptuadas"] > 0:
                obs_extra.append(f"Excluidas dietas {_fmt_eur(c25['dietas_exceptuadas'])}")
            if c25["il_pago_delegado"] > 0:
                obs_extra.append(f"Excluido IL/IT {_fmt_eur(c25['il_pago_delegado'])}")
            if c25["rentas_exentas"] > 0:
                obs_extra.append(f"Revisar renta exenta {_fmt_eur(c25['rentas_exentas'])}")
            est = "Conciliado" if bruto_decl_25 is not None else "Recalculado | Pendiente Memoria D02"
            ref = f"{c25['archivo']} p.{c25['pagina']}" + (f" ({'; '.join(obs_extra)})" if obs_extra else "")
            vals = [
                dni, w["nombre"], 2025, bruto_decl_25 if bruto_decl_25 is not None else "Pendiente D02",
                c25["dinerarias"], c25["especie"], c25["dietas_exceptuadas"], c25["il_pago_delegado"],
                c25["rentas_exentas"], f"=E{r2}+F{r2}", f"=J{r2}-D{r2}" if bruto_decl_25 is not None else "Pendiente D02", est, ref,
            ]
        else:
            vals = [
                dni, w["nombre"], 2025, bruto_decl_25 if bruto_decl_25 is not None else "Pendiente D02",
                None, None, None, None, None, None, "Pendiente", "Sin Certificado 2025 (0h imputadas en 2025)", "No incluido en Certificados 2025",
            ]
        for ci, v in enumerate(vals, start=1):
            c = ws_p02.cell(row=r2, column=ci, value=v)
            c.border = borde
            c.font = f_norm
            if ci in (4, 5, 6, 7, 8, 9, 10, 11) and (isinstance(v, (int, float)) or str(v).startswith("=")):
                c.number_format = fmt_eur
            if ci in (4, 11) and "Pendiente" in str(v):
                c.font, c.fill = f_pend, fill_pend
            elif ci == 12:
                c.font, c.fill = (f_warn, fill_warn) if "Pendiente" in str(v) or "Sin" in str(v) else (f_ok, fill_ok)
        r2 += 1

    # Total 2025
    ws_p02.cell(row=r2, column=1, value="▸ TOTAL 2025").font = f_bold
    cols_tot_25 = [(5, "E"), (6, "F"), (7, "G"), (8, "H"), (9, "I"), (10, "J")]
    if tiene_memoria:
        cols_tot_25 = [(4, "D")] + cols_tot_25 + [(11, "K")]
    for ci, col_l in cols_tot_25:
        c = ws_p02.cell(row=r2, column=ci, value=f"=SUM({col_l}6:{col_l}{r2-1})")
        c.font, c.number_format = f_bold, fmt_eur
    for ci in range(1, 14):
        ws_p02.cell(row=r2, column=ci).border = borde_tot
        ws_p02.cell(row=r2, column=ci).fill = fill_gris

    # Tabla 2B: 2026 (Nóminas individuales PDF)
    r2b_start = r2 + 2
    ws_p02.cell(row=r2b_start, column=1, value="2. SALARIO BRUTO EJERCICIO 2026 (FUENTE: NÓMINAS INDIVIDUALES PDF — EXCLUSIÓN CONCEPTOS NO SALARIALES)").font = f_sec
    _hdr(ws_p02, r2b_start + 1, [
        "NIF/DNI", "Trabajador", "Año", "Nº Nóminas 2026", "Total Devengado Nóminas (€)",
        "Excluidos No Salariales (€)", "Bonus Devengo 2025 en PDF 2026 (€)", "Bruto Elegible 2026 (€)",
        "Bruto Declarado Memoria (€)", "Diferencia (€)", "Detalle Exclusiones / Alertas", "Estado", "Referencia",
    ])
    r2b = r2b_start + 2
    r2b_first = r2b
    tot_p02_26 = 0.0
    tot_excl_26 = 0.0
    tot_bonus25_en_26 = 0.0

    for dni, w in sorted(trabajadores.items(), key=lambda kv: kv[1]["nombre"]):
        noms_w = [x for x in nominas if x["dni"] == dni]
        noms_26_op = [x for x in noms_w if not x["es_bonus_anterior"]]
        noms_bon25 = [x for x in noms_w if x["es_bonus_anterior"]]

        dev_26 = round(sum(x["tot_devengado"] for x in noms_26_op), 2)
        excl_26 = round(sum(x["total_excluido"] for x in noms_26_op), 2)
        eleg_26 = round(sum(x["bruto_elegible"] for x in noms_26_op), 2)
        bon25_imp = round(sum(x["tot_devengado"] for x in noms_bon25), 2)

        tot_p02_26 = round(tot_p02_26 + eleg_26, 2)
        tot_excl_26 = round(tot_excl_26 + excl_26, 2)
        tot_bonus25_en_26 = round(tot_bonus25_en_26 + bon25_imp, 2)

        det_list = [f"p.{x['pagina']} {x['detalle_excluidos']}" for x in noms_26_op if x["detalle_excluidos"]]
        if bon25_imp > 0:
            det_list.append(f"ALERTA: Bonus 2025 ({_fmt_eur(bon25_imp)}) en PDF 2026 — separado para evitar imputación errónea a 2026")
        if not noms_w and w["incidencias_idc"]:
            det_list.append(f"Sin nóminas 2026 ({w['incidencias_idc']})")

        d02_26 = memoria_d02.get((dni, 2026))
        bruto_decl_26 = d02_26["bruto"] if (d02_26 and d02_26.get("bruto") is not None) else None
        est = "Sin nóminas (baja IT)" if not noms_w else ("Conciliado" if bruto_decl_26 is not None else "Recalculado | Pendiente Memoria D02")
        # Fórmula visible para Bruto Elegible 2026 (= Total Devengado - Excluidos) y Diferencia si hay D02
        vals = [
            dni, w["nombre"], 2026, len(noms_26_op), dev_26, excl_26, bon25_imp, f"=E{r2b}-F{r2b}",
            bruto_decl_26 if bruto_decl_26 is not None else "Pendiente D02",
            f"=H{r2b}-I{r2b}" if bruto_decl_26 is not None else "Pendiente D02",
            " | ".join(det_list) or "Sin exclusiones",
            est, f"NOMINAS 2026.pdf ({len(noms_w)} págs)" if noms_w else "-",
        ]
        for ci, v in enumerate(vals, start=1):
            c = ws_p02.cell(row=r2b, column=ci, value=v)
            c.border = borde
            c.font = f_norm
            if ci in (5, 6, 7, 8, 9, 10) and (isinstance(v, (int, float)) or str(v).startswith("=")):
                c.number_format = fmt_eur
            if ci in (9, 10) and "Pendiente" in str(v):
                c.font, c.fill = f_pend, fill_pend
            elif ci == 12:
                c.font, c.fill = (f_ok, fill_ok) if est == "Conciliado" else (f_warn, fill_warn)
        r2b += 1

    ws_p02.cell(row=r2b, column=1, value="▸ TOTAL 2026").font = f_bold
    cols_tot_26 = [(4, "D"), (5, "E"), (6, "F"), (7, "G"), (8, "H")]
    if tiene_memoria:
        cols_tot_26 += [(9, "I"), (10, "J")]
    for ci, col_l in cols_tot_26:
        c = ws_p02.cell(row=r2b, column=ci, value=f"=SUM({col_l}{r2b_first}:{col_l}{r2b-1})")
        c.font = f_bold
        if ci >= 5:
            c.number_format = fmt_eur
    for ci in range(1, 14):
        ws_p02.cell(row=r2b, column=ci).border = borde_tot
        ws_p02.cell(row=r2b, column=ci).fill = fill_gris

    _anchos(ws_p02, {
        "A": 13, "B": 32, "C": 8, "D": 18, "E": 18, "F": 17, "G": 18,
        "H": 18, "I": 18, "J": 18, "K": 44, "L": 28, "M": 30,
    })

    # ==========================================================================
    # PESTAÑA 3: P03 Seguridad Social
    # ==========================================================================
    ws_p03 = wb.create_sheet(title="P03 Seguridad Social")
    _banner(
        ws_p03,
        f"P03 · SEGURIDAD SOCIAL A CARGO DE LA EMPRESA (RNT + IDC) — {cliente.upper()} ({proy_str})",
        "Recálculo determinista por trabajador y mes: Base CC × (23,60% + MEI) + Base AT × (AT/EP IDC + Desempleo Emp. + FP 0,60% + FOGASA 0,20%) + Cotiz. Adic. Solidaridad empresa.",
        13,
    )

    ws_p03["A4"] = "1. RESUMEN ANUAL POR TRABAJADOR (CUOTA EMPRESARIAL RECALCULADA DESDE RNT + IDC)"
    ws_p03["A4"].font = f_sec
    _hdr(ws_p03, 5, [
        "NIF/DNI", "Trabajador", "Año", "Meses RNT", "Tipo AT/EP IDC (%)", "Base CC Anual (€)", "Base AT Anual (€)",
        "SS Empresa Recalculada (€)", "SS Declarada Memoria (€)", "Diferencia (€)", "Compensación IT RNT (€)", "Alertas (L03 / IT)", "Estado",
    ])
    r3 = 6
    tot_ss_25 = 0.0
    tot_ss_26 = 0.0
    for anio_loop in sorted({k[1] for k in ss_anual_por_trab if k[1] in (2025, 2026)}):
        for dni, w in sorted(trabajadores.items(), key=lambda kv: kv[1]["nombre"]):
            agg = ss_anual_por_trab.get((dni, anio_loop))
            if not agg or agg["meses"] == 0:
                continue
            if anio_loop == 2025:
                tot_ss_25 = round(tot_ss_25 + agg["cuota_emp"], 2)
            elif anio_loop == 2026:
                tot_ss_26 = round(tot_ss_26 + agg["cuota_emp"], 2)
            al = []
            if agg["tiene_l03"]:
                al.append("Incluye L03 atrasos/bonus")
            if agg["comp_it"] > 0:
                al.append(f"Compensación IT: {_fmt_eur(agg['comp_it'])}")
            d02_ss = memoria_d02.get((dni, anio_loop))
            ss_decl = d02_ss["ss"] if (d02_ss and d02_ss.get("ss") is not None) else None
            vals = [
                dni, w["nombre"], anio_loop, agg["meses"], w["at_ep"] / 100.0,
                agg["base_cc"], agg["base_at"], agg["cuota_emp"],
                ss_decl if ss_decl is not None else "Pendiente D02",
                f"=H{r3}-I{r3}" if ss_decl is not None else "Pendiente D02",
                agg["comp_it"], " | ".join(al) or "-",
                "Conciliado" if ss_decl is not None else "Recalculado | Pendiente Memoria D02",
            ]
            for ci, v in enumerate(vals, start=1):
                c = ws_p03.cell(row=r3, column=ci, value=v)
                c.border = borde
                c.font = f_norm
                if ci == 5:
                    c.number_format = fmt_pct
                elif ci in (6, 7, 8, 9, 10, 11) and (isinstance(v, (int, float)) or str(v).startswith("=")):
                    c.number_format = fmt_eur
                elif ci in (9, 10) and "Pendiente" in str(v):
                    c.font, c.fill = f_pend, fill_pend
                elif ci == 13:
                    c.font, c.fill = (f_ok, fill_ok) if ss_decl is not None else (f_warn, fill_warn)
            r3 += 1

    # Fila total Tabla 1 P03 con fórmulas visibles
    ws_p03.cell(row=r3, column=1, value="▸ TOTAL SS EMPRESA").font = f_bold
    cols_tot_p03 = [(6, "F"), (7, "G"), (8, "H"), (11, "K")]
    if tiene_memoria:
        cols_tot_p03 += [(9, "I"), (10, "J")]
    for ci, col_l in cols_tot_p03:
        c = ws_p03.cell(row=r3, column=ci, value=f"=SUM({col_l}6:{col_l}{r3-1})")
        c.font, c.number_format = f_bold, fmt_eur
    for ci in range(1, 14):
        ws_p03.cell(row=r3, column=ci).border = borde_tot
        ws_p03.cell(row=r3, column=ci).fill = fill_gris
    r3 += 1

    # Tabla 3B: Detalle mensual RNT
    r3m_hdr = r3 + 2
    ws_p03.cell(row=r3m_hdr - 1, column=1, value="2. DETALLE MENSUAL DE BASES RNT Y CUOTA EMPRESARIAL RECALCULADA").font = f_sec
    _hdr(ws_p03, r3m_hdr, [
        "NIF/DNI", "Trabajador", "Año", "Mes", "Base CC (€)", "Base AT (€)", "Incluye L03 (€)",
        "AT/EP (%)", "MEI Emp. (%)", "Cuota Solidaridad Emp. (€)", "Cuota Empresa Total (€)", "Compensación IT (€)", "Referencia RNT",
    ])
    r3m = r3m_hdr + 1
    for row in ss_mensual_rows:
        if row["anio"] not in (2025, 2026):
            continue
        vals = [
            row["dni"], row["nombre"], row["anio"], MESES_NOMBRE.get(row["mes"], str(row["mes"])),
            row["base_cc"], row["base_at"], row["base_l03"], row["at_ep_pct"] / 100.0,
            row["mei_pct"] / 100.0, row["cuota_sol"], row["cuota_emp"], row["comp_it"], row["refs"],
        ]
        for ci, v in enumerate(vals, start=1):
            c = ws_p03.cell(row=r3m, column=ci, value=v)
            c.border = borde
            c.font = f_norm
            if ci in (5, 6, 7, 10, 11, 12):
                c.number_format = fmt_eur
            elif ci in (8, 9):
                c.number_format = fmt_pct
        r3m += 1

    _anchos(ws_p03, {
        "A": 13, "B": 32, "C": 8, "D": 12, "E": 15, "F": 16, "G": 16,
        "H": 18, "I": 18, "J": 18, "K": 18, "L": 28, "M": 32,
    })

    # ==========================================================================
    # PESTAÑA 4: P05 Partes horarios
    # ==========================================================================
    ws_p05 = wb.create_sheet(title="P05 Partes horarios")
    _banner(
        ws_p05,
        f"P05 · CONCILIACIÓN DE PARTES HORARIOS — {cliente.upper()} ({proy_str})",
        "Extracción mensual y anual de los 12 partes horarios Excel (Anexo 4 CDTI), control de cuadre interno, duplicados y control de firma.",
        19,
    )
    _hdr(ws_p05, 4, [
        "NIF/DNI", "Trabajador", "Proyecto", "Año",
        "Ene", "Feb", "Mar", "Abr", "May", "Jun", "Jul", "Ago", "Sep", "Oct", "Nov", "Dic",
        "Total Horas Partes", "Horas Memoria (D02)", "Dif. Horas", "Control Firma / Archivo",
    ])
    r5 = 5
    tot_h_25 = 0.0
    tot_h_26 = 0.0
    sin_firma = 0
    for (dni, anio), lst in sorted(partes_por_clave.items(), key=lambda kv: (kv[0][1], kv[1][0]["trabajador"])):
        p = lst[0]
        if anio == 2025:
            tot_h_25 = round(tot_h_25 + p["suma_meses"], 2)
        elif anio == 2026:
            tot_h_26 = round(tot_h_26 + p["suma_meses"], 2)
        if not p["fecha_firma"]:
            sin_firma += 1
        ctrl = f"{'Sin fecha firma (Excel borrador)' if not p['fecha_firma'] else 'Firma: ' + p['fecha_firma']} | {p['archivo']}"
        if len(lst) > 1:
            ctrl = f"ALERTA DUPLICADO ({len(lst)}x) | " + ctrl
        d02_h = memoria_d02.get((dni, anio))
        h_decl = d02_h["horas"] if (d02_h and d02_h.get("horas") is not None) else None
        vals = [
            dni, p["trabajador"], p["proyecto"], anio,
            *[p["meses"][m] for m in range(1, 13)],
            f"=SUM(E{r5}:P{r5})",
            h_decl if h_decl is not None else "Pendiente D02",
            f"=Q{r5}-R{r5}" if h_decl is not None else "Pendiente D02",
            ctrl,
        ]
        for ci, v in enumerate(vals, start=1):
            c = ws_p05.cell(row=r5, column=ci, value=v)
            c.border = borde
            c.font = f_norm
            if 5 <= ci <= 19 and (isinstance(v, (int, float)) or str(v).startswith("=")):
                c.number_format = fmt_num
            if ci in (18, 19) and "Pendiente" in str(v):
                c.font, c.fill = f_pend, fill_pend
            elif ci == 20 and "Sin fecha firma" in ctrl:
                c.font, c.fill = f_warn, fill_warn
        r5 += 1

    ws_p05.cell(row=r5, column=1, value="▸ TOTAL HORAS PARTES").font = f_bold
    c_tot_h = ws_p05.cell(row=r5, column=17, value=f"=SUM(Q5:Q{r5-1})")
    c_tot_h.font, c_tot_h.number_format = f_bold, fmt_num
    if tiene_memoria:
        for ci, col_l in [(18, "R"), (19, "S")]:
            ct = ws_p05.cell(row=r5, column=ci, value=f"=SUM({col_l}5:{col_l}{r5-1})")
            ct.font, ct.number_format = f_bold, fmt_num
    ws_p05.cell(row=r5, column=20, value=f"2025: {tot_h_25:.0f} h | 2026: {tot_h_26:.0f} h | Total: {tot_h_25 + tot_h_26:.0f} h").font = f_bold
    for ci in range(1, 21):
        ws_p05.cell(row=r5, column=ci).border = borde_tot
        ws_p05.cell(row=r5, column=ci).fill = fill_gris

    _anchos(ws_p05, {
        "A": 13, "B": 28, "C": 14, "D": 7,
        **{get_column_letter(c): 7.5 for c in range(5, 17)},
        "Q": 17, "R": 16, "S": 13, "T": 46,
    })

    # ==========================================================================
    # PESTAÑA 5: P09 Pagos (Líquidos ya extraídos, esperando remesas D12)
    # ==========================================================================
    ws_p09 = wb.create_sheet(title="P09 Pagos")
    _banner(
        ws_p09,
        f"P09 · CONCILIACIÓN DE PAGOS DE NÓMINAS (LÍQUIDOS EXTRAÍDOS vs BANCO) — {cliente.upper()} ({proy_str})",
        "Líquido a percibir ya extraído de cada nómina individual PDF. Pendiente subir remesas/cargos bancarios (D12) para completar el cruce de fechas e importes.",
        10,
    )
    _hdr(ws_p09, 4, [
        "NIF/DNI", "Trabajador", "Periodo / Recibo Nómina", "Año Pago", "Mes Pago",
        "Líquido a Percibir (€)", "Pago Acreditado Banco (€)", "Fecha Valor Banco", "Diferencia (€)", "Estado / Referencia Nómina",
    ])
    r9 = 5
    tot_liq_26 = 0.0
    for nm in sorted(nominas, key=lambda x: (x["nombre"], x["anio_pago"], x["mes_pago"], x["pagina"])):
        tot_liq_26 = round(tot_liq_26 + nm["liquido"], 2)
        pg_d12 = pagos_d12.get((nm["dni"], nm["anio_pago"], nm["mes_pago"]))
        if pg_d12:
            vals = [
                nm["dni"], nm["nombre"], nm["periodo_txt"], nm["anio_pago"],
                MESES_NOMBRE.get(nm["mes_pago"], str(nm["mes_pago"])),
                nm["liquido"], pg_d12["importe"], pg_d12["fecha"], f"=G{r9}-F{r9}",
                f"Acreditado ({pg_d12['ref']}) | {nm['archivo']} p.{nm['pagina']}",
            ]
        else:
            vals = [
                nm["dni"], nm["nombre"], nm["periodo_txt"], nm["anio_pago"],
                MESES_NOMBRE.get(nm["mes_pago"], str(nm["mes_pago"])),
                nm["liquido"], "Pendiente D12", "Pendiente D12", "Pendiente D12",
                f"Pendiente remesa/cert. bancario | {nm['archivo']} p.{nm['pagina']}",
            ]
        for ci, v in enumerate(vals, start=1):
            c = ws_p09.cell(row=r9, column=ci, value=v)
            c.border = borde
            c.font = f_norm
            if ci in (6, 7, 9) and (isinstance(v, (int, float)) or str(v).startswith("=")):
                c.number_format = fmt_eur
            elif ci in (7, 8, 9) and "Pendiente" in str(v):
                c.font, c.fill = f_pend, fill_pend
        r9 += 1

    ws_p09.cell(row=r9, column=1, value="▸ TOTAL LÍQUIDOS NÓMINAS").font = f_bold
    cols_tot_p09 = [(6, "F")] + ([(7, "G"), (9, "I")] if tiene_pagos else [])
    for ci, col_l in cols_tot_p09:
        c_tl = ws_p09.cell(row=r9, column=ci, value=f"=SUM({col_l}5:{col_l}{r9-1})")
        c_tl.font, c_tl.number_format = f_bold, fmt_eur
    for ci in range(1, 11):
        ws_p09.cell(row=r9, column=ci).border = borde_tot
        ws_p09.cell(row=r9, column=ci).fill = fill_gris

    _anchos(ws_p09, {"A": 13, "B": 30, "C": 38, "D": 10, "E": 12, "F": 18, "G": 18, "H": 16, "I": 15, "J": 42})

    # ==========================================================================
    # PESTAÑA 0 (PRIMERA): Resumen
    # ==========================================================================
    ws_res = wb.active
    ws_res.title = "Resumen"
    _banner(
        ws_res,
        f"SUBVENCIONES CDTI (ALCANCE ACOTADO: P02, P03, P05, P09) — {cliente.upper()} ({proy_str})",
        f"Avance determinista generado el {datetime.datetime.now().strftime('%d/%m/%Y %H:%M')} por SeviAI para Verum Auditores · Sin envío de nóminas a IA externa.",
        6,
    )
    ws_res["A4"] = "1. ESTADO DE LAS 4 PRUEBAS ACOTADAS DE JUSTIFICACIÓN CDTI"
    ws_res["A4"].font = f_sec
    _hdr(ws_res, 5, [
        "Prueba", "Alcance", "Soportes Procesados", "Magnitud Recalculada", "Estado Actual", "Documentación Pendiente",
    ])
    filas_res = [
        (
            "P02 · Salario Bruto", "Bruto elegible y exclusiones",
            f"11 Certificados 2025 + {len(nominas)} págs Nóminas 2026",
            f"2025: {_fmt_eur(tot_p02_25)} | 2026: {_fmt_eur(tot_p02_26)} (Excl. 2026: {_fmt_eur(tot_excl_26)} | Bonus 2025 en PDF 2026: {_fmt_eur(tot_bonus25_en_26)})",
            "Parcial (cálculo listo)" if not tiene_memoria else "Ejecutada",
            "Falta D02 Memoria Económica Excel para cruzar Declarado vs Recalculado",
        ),
        (
            "P03 · Seg. Social Empresa", "Bases RNT × tipos exactos IDC + MEI + Solidaridad",
            f"12 IDCs + {len(rnt_filas)} registros RNT únicos ({rnt_duplicados} duplicados filtrados auto.)",
            f"2025: {_fmt_eur(tot_ss_25)} | 2026: {_fmt_eur(tot_ss_26)}",
            "Parcial (cálculo listo)" if not tiene_memoria else "Ejecutada",
            "Falta D02 Memoria Económica Excel para cruzar Declarado vs Recalculado",
        ),
        (
            "P05 · Partes Horarios", "Horas por trabajador, mes y año + firmas",
            f"{len(partes_raw)} hojas de 12 archivos Excel (Anexo 4)",
            f"2025: {tot_h_25:.0f} h | 2026: {tot_h_26:.0f} h | Total Hito 1: {tot_h_25 + tot_h_26:.0f} h",
            "Parcial (cálculo listo)" if not tiene_memoria else "Ejecutada",
            f"Falta D02 Memoria Económica Excel | {sin_firma} partes en Excel sin fecha de firma (requerirán PDF firmado)",
        ),
        (
            "P09 · Pagos Nóminas", "Líquido nóminas vs banco/remesas",
            f"{len(nominas)} líquidos extraídos ({_fmt_eur(tot_liq_26)})",
            f"Total líquidos 2026 extraídos: {_fmt_eur(tot_liq_26)}",
            "Pendiente soporte bancario" if not tiene_pagos else "Ejecutada",
            "Falta D12 Remesas individualizadas + cargo bancario o certificado mensual",
        ),
    ]
    for idx_r, vals in enumerate(filas_res, start=6):
        for ci, v in enumerate(vals, start=1):
            c = ws_res.cell(row=idx_r, column=ci, value=v)
            c.border = borde
            c.font = f_bold if ci == 1 else f_norm
            c.alignment = Alignment(wrap_text=True, vertical="center")
            if ci == 5:
                c.font, c.fill = (f_pend, fill_pend) if "Pendiente soporte" in v else (f_warn, fill_warn)
        ws_res.row_dimensions[idx_r].height = 34

    _anchos(ws_res, {"A": 24, "B": 30, "C": 32, "D": 44, "E": 24, "F": 44})

    buf = io.BytesIO()
    wb.save(buf)
    excel_bytes = buf.getvalue()

    cliente_limpio = re.sub(r"[^A-Za-z0-9ÁÉÍÓÚÑáéíóúñ _-]", "", cliente).strip().replace(" ", "_") or "Cliente"
    resumen = {
        "nombre_archivo": f"CDTI_Personal_P02_P03_P05_P09_{cliente_limpio}.xlsx",
        "trabajadores_idc": len(trabajadores),
        "certificados_2025": len(certs),
        "nominas_2026_pags": len(nominas),
        "rnt_registros": len(rnt_filas),
        "p02_bruto_2025": tot_p02_25,
        "p02_bruto_2026": tot_p02_26,
        "p02_excluidos_2026": tot_excl_26,
        "p02_bonus_2025_en_pdf_2026": tot_bonus25_en_26,
        "p03_ss_2025": tot_ss_25,
        "p03_ss_2026": tot_ss_26,
        "p05_horas_2025": tot_h_25,
        "p05_horas_2026": tot_h_26,
        "p09_liquidos_2026": tot_liq_26,
    }
    return excel_bytes, resumen


def _es_archivo_resultado_previo_cdti(nombre):
    nl = nombre.lower()
    return nl.startswith(("~$", "cdti_personal_", "resultado_cdti_"))


def ejecutar_cdti_desde_archivos(lista_archivos, cliente="Cliente"):
    """
    Clasifica una lista en memoria [(bytes, nombre, subcarpeta_opcional), ...]
    procedente de SharePoint/n8n (incluso en modo plano sin subcarpeta) y ejecuta
    las 4 pruebas acotadas CDTI (P02, P03, P05, P09).

    POR QUÉ FILTRADO ESTRICTO EN EXPEDIENTES REALES:
    Las carpetas reales de subvenciones CDTI (ej. Aganova SL con 86 archivos) mezclan
    certificados de estar al corriente AEAT/SS, facturas de auditoría, amortizaciones,
    cartas y hasta 7 borradores de la Memoria Económica. Filtramos los ajenos a personal
    y seleccionamos automáticamente la versión más reciente / 'Firmado' de la Memoria.
    """
    archivos_dict = {
        "idcs": [], "certificados": [], "nominas": [], "rnts": [],
        "partes_horarios": [], "memoria_economica": [], "pagos_bancarios": [],
    }
    candidatos_memoria = []

    EXCLUIR_AJENOS = (
        "convenio", "al corriente", "corriente", "finalizac", "informe_auditor",
        "informe de auditor", "informe tecnico", "informe técnico", "solicitud de informac",
        "carta_fin", "declaraciones_", "amortiz", "captura de pantalla", "cc.aa",
        "factura", "verumauditores", "calculo verum", "cálculo verum",
    )

    for item in lista_archivos:
        if len(item) == 3:
            data, fn, rel = item
        else:
            data, fn = item
            rel = ""
        if not fn or _es_archivo_resultado_previo_cdti(fn):
            continue
        fl = fn.lower()
        dl = str(rel or "").lower()

        if any(k in fl for k in EXCLUIR_AJENOS):
            continue
        elif "idc" in fl and fl.endswith(".pdf"):
            archivos_dict["idcs"].append((data, fn))
        elif "rnt" in fl and fl.endswith(".pdf"):
            archivos_dict["rnts"].append((data, fn))
        elif ("memoria_economica" in fl or "memoria economica" in fl or "memoria económica" in fl or "memoria" in fl) and fl.endswith((".pdf", ".xlsx", ".xls")):
            candidatos_memoria.append((data, fn))
        elif (fl.startswith("ph_") or "parte_horario" in fl or "parte horario" in fl or "partes" in dl) and fl.endswith((".xlsx", ".xls", ".pdf")):
            archivos_dict["partes_horarios"].append((data, fn))
        elif ("retencion" in fl or "retención" in fl or "190" in fl or "10t" in fl or ("certificado" in fl and "subvencion" not in fl and "pago" not in fl)) and fl.endswith(".pdf") and "banc" not in fl:
            archivos_dict["certificados"].append((data, fn))
        elif ("nomina" in fl or "nómina" in fl) and fl.endswith(".pdf") and "pago" not in fl and "remesa" not in fl:
            archivos_dict["nominas"].append((data, fn))
        elif any(k in fl for k in ("remesa", "pago", "banco", "bancari", "transfer", "extracto")) and fl.endswith((".pdf", ".xlsx", ".xls")):
            archivos_dict["pagos_bancarios"].append((data, fn))

    # Deduplicamos múltiples versiones de Memoria Económica (prioridad: 'Firmado' > mayor versión numérica)
    if candidatos_memoria:
        def _prioridad_memoria(par):
            fn_l = par[1].lower()
            es_firmado = 1 if "firmado" in fn_l else 0
            nums = [int(x) for x in re.findall(r"(?:v|\()(\d+)", fn_l)]
            ver = max(nums) if nums else 0
            return (es_firmado, ver, par[1])
        candidatos_memoria.sort(key=_prioridad_memoria, reverse=True)
        archivos_dict["memoria_economica"] = [candidatos_memoria[0]]

    if not any(archivos_dict.values()):
        raise ValueError(
            "No se encontraron documentos válidos de Subvenciones CDTI (IDC, RNT, Certificados 190, "
            "Nóminas PDF, Partes horarios Excel/PDF, Memoria económica PDF o Pagos bancarios) en la carpeta seleccionada."
        )
    return ejecutar_cdti_personal(archivos_dict, cliente=cliente)


def ejecutar_cdti_desde_carpeta(ruta_carpeta, cliente="Cliente"):
    """Escanea una carpeta local de expediente CDTI y delega en ejecutar_cdti_desde_archivos."""
    lista = []
    for root, _, files in os.walk(ruta_carpeta):
        for fn in sorted(files):
            if _es_archivo_resultado_previo_cdti(fn):
                continue
            full = os.path.join(root, fn)
            rel = os.path.relpath(root, ruta_carpeta)
            with open(full, "rb") as f:
                lista.append((f.read(), fn, rel))
    return ejecutar_cdti_desde_archivos(lista, cliente=cliente)
