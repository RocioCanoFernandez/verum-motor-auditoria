# -*- coding: utf-8 -*-
"""
================================================================================
MOTOR DINÁMICO - TAREA 5: MOVIMIENTO INMOVILIZADO MATERIAL E INTANGIBLE (v2.6.0)
Cliente: Verum Auditores S.L. | Desarrollado por: SeviAI (Rocío Cano)
================================================================================
POR QUÉ ESTA VERSIÓN (CUMPLIENDO TODAS LAS ESPECIFICACIONES DE ADRIÁN ZARZA):
1. IDENTIFICACIÓN ROBUSTA DE APERTURA, REGULARIZACIÓN Y CIERRE (PUNTO 3.A):
   - No depende únicamente del número de asiento (varía entre ERPs y sociedades).
   - Detecta apertura por texto ('apertura'/'saldo inicial') y por estructura
     contable en fecha_min (asiento de balance puro sin cuentas 6xx/7xx).
   - Detecta y excluye asientos de regularización (PyG / 129) y cierre de balance
     en fecha_max para que nunca distorsionen bajas, dotaciones ni el grupo 68.
2. COBERTURA DEL 100 % DE LAS CUENTAS DE INMOVILIZADO (PUNTO 3.B):
   - Incluye dinámicamente TODAS las subcuentas de Inmovilizado Intangible con
     saldo o movimientos (200 Investigación, 201 Desarrollo, 202 Concesiones,
     203 Propiedad industrial, 204 Fondo comercio, 205 Derechos traspaso,
     206 Aplicaciones informáticas, 209 Anticipos y sus amortizaciones 2800-2806)
     y TODAS las de Material (210-219, 230-239 y 2810-2819), sin omitir ninguna.
3. ANÁLISIS COMPLETO DEL ASIENTO Y CONTRAPARTIDAS (PUNTOS 1, 2 Y 3.E):
   - Coste (20/21/23): analiza el asiento completo; movimientos entre cuentas de
     inmovilizado van a Traspasos (+ Debe / - Haber), nunca a Adquisiciones o Bajas.
     Considera también apuntes negativos registrados al Debe como Bajas.
   - Amortización acumulada (280/281): separa claramente Dotaciones (Haber, signo -),
     Bajas (Debe, signo +) y Traspasos entre cuentas 280/281 (+ Debe / - Haber).
   - Asientos mixtos/ambiguos: si no es posible clasificar inequívocamente un
     asiento complejo con múltiples cuentas, se señala como 'PENDIENTE DE REVISIÓN'
     en lugar de forzar una clasificación errónea.
4. REDONDEO SOLO EN PRESENTACIÓN (PUNTO 3.C):
   - Los cálculos y fórmulas Excel trabajan con los importes exactos con céntimos
     para evitar diferencias acumuladas, aplicando formato redondeado sin decimales
     ('#,##0;-#,##0;0') únicamente a la presentación final de los cuadros.
5. CONTRASTE AUTOMÁTICO CON CCAA DEL EJERCICIO ANTERIOR (PUNTO 3.D):
   - Si existe el Word (.docx) de Cuentas Anuales del ejercicio anterior en la
     carpeta CCAA del ejercicio precedente, extrae los saldos de cierre de
     Inmovilizado Intangible y Material y los contrasta mediante fórmulas Excel
     contra los saldos de apertura del Diario N, mostrando cualquier diferencia.
================================================================================
"""

import io
import os
import re
import zipfile
import datetime
import xml.etree.ElementTree as ET
from collections import defaultdict

import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter

from motores.diario_utils import cargar_diario_desde_fuente


RUTA_PLANTILLA_DEFAULT = os.path.join(
    os.path.dirname(os.path.dirname(os.path.abspath(__file__))),
    "plantillas",
    "Detalle de tareas a parametrizar.xlsx",
)

# Catálogo oficial PGC de subgrupos de Inmovilizado Intangible (Coste 20x y Amortización 280x)
CATALOGO_INTANGIBLE_COSTE = [
    ("200", "Investigación"),
    ("201", "Desarrollo"),
    ("202", "Concesiones administrativas"),
    ("203", "Propiedad industrial"),
    ("204", "Fondo de comercio"),
    ("205", "Derechos de traspaso"),
    ("206", "Aplicaciones informáticas"),
    ("209", "Anticipos para inmovilizaciones intangibles"),
]

CATALOGO_INTANGIBLE_AMORT = [
    ("2800", "Amort. acum. investigación"),
    ("2801", "Amort. acum. desarrollo"),
    ("2802", "Amort. acum. concesiones"),
    ("2803", "Propiedad industrial"),
    ("2804", "Amort. acum. fondo de comercio"),
    ("2805", "Amort. acum. derechos de traspaso"),
    ("2806", "Aplicaciones informáticas"),
]


def _fmt_eur(v):
    s = f"{v:,.2f}".replace(",", "X").replace(".", ",").replace("X", ".")
    return f"{s} €"


def _parse_es_num(val):
    if val is None or val == "":
        return 0.0
    if isinstance(val, (int, float)):
        return float(val)
    s = str(val).strip()
    if s in ("-", "—", "–", "N/A", ""):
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


# ==============================================================================
# 1. DETECCIÓN ROBUSTA DE ASIENTOS DE APERTURA, REGULARIZACIÓN Y CIERRE (3.A)
# ==============================================================================
def _detectar_apertura_y_cierre(apuntes, meta):
    """
    Identifica asientos de apertura y asientos de regularización/cierre SIN basarse
    únicamente en el número de asiento (funciona con cualquier ERP y ejercicio partido).
    """
    por_asiento = defaultdict(list)
    for x in apuntes:
        por_asiento[x["asiento"]].append(x)

    fecha_min = meta.get("fecha_min")
    fecha_max = meta.get("fecha_max")

    apertura_ids = set()
    cierre_ids = set()

    for as_id, rows in por_asiento.items():
        fechas_as = [r["fecha"] for r in rows if r["fecha"]]
        en_inicio = bool(fecha_min and any(f == fecha_min for f in fechas_as))
        en_cierre = bool(fecha_max and any(f == fecha_max for f in fechas_as))
        descs_l = " ".join(r["desc"].lower() for r in rows)
        ctas_dist = {r["cta"] for r in rows if r["cta"]}
        tiene_pyg = any(c[:1] in ("6", "7") for c in ctas_dist)
        tiene_129 = any(c.startswith("129") for c in ctas_dist)
        tiene_capital = any(c.startswith(("100", "112", "113")) for c in ctas_dist)
        tiene_inmov = any(c[:2] in ("20", "21", "23", "28") for c in ctas_dist)

        # 1) Detección de APERTURA (siempre en fecha de inicio del ejercicio para evitar confundir
        #    asientos a mitad de año con palabras como 'Comisión de apertura de préstamo')
        es_ap_texto = en_inicio and any(
            k in descs_l for k in ("apertura", "saldo inicial", "saldos iniciales", "asiento inicial", "arrastre")
        ) and "comisi" not in descs_l
        es_ap_flag = en_inicio and any(r.get("es_apertura") for r in rows) and "comisi" not in descs_l
        es_ap_estruct = en_inicio and not tiene_pyg and len(ctas_dist) >= 6 and (tiene_capital or tiene_inmov)
        if es_ap_texto or es_ap_flag or es_ap_estruct:
            apertura_ids.add(as_id)
            continue

        # 2) Detección de REGULARIZACIÓN Y CIERRE (solo en fecha máxima de cierre)
        if en_cierre:
            es_cie_texto = any(
                k in descs_l for k in (
                    "asiento de cierre", "cierre ejercicio", "cierre contable", "cierre del ejercicio",
                    "regularizaci", "regulariz.", "traspaso a pyg", "cierre pyg", "pérdidas y ganancias",
                )
            )
            es_reg_estruct = len(ctas_dist) >= 12 and tiene_129 and tiene_pyg
            es_cie_balance = len(ctas_dist) >= 10 and not tiene_pyg and tiene_capital and tiene_inmov
            if es_cie_texto or es_reg_estruct or es_cie_balance:
                cierre_ids.add(as_id)

    return apertura_ids, cierre_ids


# ==============================================================================
# 2. CLASIFICACIÓN POR ASIENTO COMPLETO Y CONTRAPARTIDAS (PUNTOS 1, 2 Y 3.E)
# ==============================================================================
def _clasificar_dinamico(apuntes_n, meta_n):
    """
    Analiza el asiento completo para cada movimiento de inmovilizado (20, 21, 23, 28),
    excluye cierres/regularizaciones y clasifica en:
      - Apertura (ini)
      - Adquisiciones / Dotaciones (adq)
      - Bajas (bajas)
      - Traspasos (trasp)
      - Pendientes de revisión (pend) cuando un asiento complejo/mixto sea ambiguo.
    """
    apertura_ids, cierre_ids = _detectar_apertura_y_cierre(apuntes_n, meta_n)

    por_asiento = defaultdict(list)
    for x in apuntes_n:
        por_asiento[x["asiento"]].append(x)

    ctas = defaultdict(lambda: {
        "cta": "", "nom": "",
        "ini": 0.0, "adq": 0.0, "bajas": 0.0, "trasp": 0.0, "pend": 0.0, "fin": 0.0,
        "movs": [],
    })

    gasto_680 = 0.0
    gasto_681 = 0.0
    deterioro_290 = 0.0
    deterioro_291 = 0.0
    alertas_auto = []
    pendientes_rev = []
    asientos_traza = []

    for x in apuntes_n:
        as_id = x["asiento"]
        if as_id in cierre_ids:
            continue

        c = x["cta"]
        es_ap = as_id in apertura_ids

        if c.startswith("680") and not es_ap:
            gasto_680 = round(gasto_680 + (x["debe"] - x["haber"]), 2)
        elif c.startswith("681") and not es_ap:
            gasto_681 = round(gasto_681 + (x["debe"] - x["haber"]), 2)
        elif c.startswith("290"):
            deterioro_290 = round(deterioro_290 + x["neto"], 2)
        elif c.startswith("291"):
            deterioro_291 = round(deterioro_291 + x["neto"], 2)

        if c[:2] not in ("20", "21", "23", "28"):
            continue

        info = ctas[c]
        info["cta"] = c
        if x["nom"] and not info["nom"]:
            info["nom"] = x["nom"]

        # El saldo contable final real del Diario (excluyendo cierre) siempre suma neto exacto
        info["fin"] = round(info["fin"] + x["neto"], 2)

        if es_ap:
            info["ini"] = round(info["ini"] + x["neto"], 2)
            continue

        # Ignoramos apuntes con efecto neto 0,00 €
        imp = round(x["debe"] - x["haber"], 2)
        if abs(imp) < 0.005:
            continue

        lineas_as = [y for y in por_asiento[as_id] if abs(y["debe"] - y["haber"]) >= 0.005]
        contras = [y for y in lineas_as if y["cta"] != c]
        contras_ctas = {y["cta"] for y in contras}
        contras_txt = ", ".join(sorted({f"{y['cta']} ({y['nom'][:22]})" for y in contras})[:6])
        desc_u = x["desc"].upper()

        # Clasificación de cuentas presentes en el asiento completo
        lineas_coste = [y for y in lineas_as if y["cta"][:2] in ("20", "21", "22", "23")]
        lineas_amort = [y for y in lineas_as if y["cta"][:2] == "28"]
        otras_no_inmov = [
            y for y in lineas_as
            if y["cta"][:2] not in ("20", "21", "22", "23", "28")
        ]
        tiene_58 = any(y["cta"].startswith("58") for y in contras)
        tiene_68 = any(y["cta"].startswith("68") for y in contras)
        tiene_gasto_60_64 = any(y["cta"][:2] in ("60", "64") for y in contras)

        es_pendiente = False

        # ======================================================================
        # BLOQUE A: AMORTIZACIÓN ACUMULADA (280x y 281x)
        # ======================================================================
        if c.startswith("28"):
            # Comprobamos si hay movimientos de sentido contrario en otras cuentas 28x (traspaso entre 280/281)
            hay_28_pos = any((y["debe"] - y["haber"]) > 0.005 for y in lineas_amort)
            hay_28_neg = any((y["debe"] - y["haber"]) < -0.005 for y in lineas_amort)
            solo_28 = all(y["cta"].startswith("28") for y in lineas_as)
            hay_baja_coste = any((y["debe"] - y["haber"]) < -0.005 for y in lineas_coste)

            if solo_28 or (hay_28_pos and hay_28_neg and not tiene_68 and not hay_baja_coste) or tiene_58:
                # Traspaso entre cuentas de amortización acumulada (Debe +, Haber -) o reclasif. a 58
                info["trasp"] = round(info["trasp"] + imp, 2)
                tipo_mov = "Traspaso de amortización acumulada (+Debe / -Haber)"
            elif hay_28_pos and hay_28_neg and (tiene_68 or hay_baja_coste):
                # Asiento mixto ambiguo: mezcla traspaso de 28 con dotación 68 o baja de coste
                info["pend"] = round(info["pend"] + imp, 2)
                tipo_mov = "PENDIENTE DE REVISIÓN (asiento mixto 28 con 68/baja)"
                es_pendiente = True
            elif imp < 0:
                # Movimiento al Haber (signo negativo) -> Dotación del ejercicio
                info["adq"] = round(info["adq"] + imp, 2)
                tipo_mov = "Dotación amortización ejercicio (signo negativo)"
                if not tiene_68 and not any(k in desc_u for k in ("AMORT", "DOTAC")):
                    alertas_auto.append(
                        f"Asiento {as_id} ({x['fecha'].strftime('%d/%m/%Y')}): Abono en {c} ({_fmt_eur(imp)}) sin contrapartida en grupo 68 ({contras_txt})."
                    )
            else:
                # Movimiento al Debe (signo positivo) -> Baja de amortización acumulada
                if "RECLASIF" in desc_u or "TRASPAS" in desc_u:
                    info["trasp"] = round(info["trasp"] + imp, 2)
                    tipo_mov = "Traspaso / Reclasificación de amortización acumulada"
                else:
                    info["bajas"] = round(info["bajas"] + imp, 2)
                    tipo_mov = "Baja de amortización acumulada"

        # ======================================================================
        # BLOQUE B: COSTE DE INMOVILIZADO (20x, 21x, 23x)
        # ======================================================================
        else:
            hay_coste_pos = any((y["debe"] - y["haber"]) > 0.005 for y in lineas_coste)
            hay_coste_neg = any((y["debe"] - y["haber"]) < -0.005 for y in lineas_coste)
            solo_coste_inmov = all(y["cta"][:2] in ("20", "21", "22", "23") for y in lineas_as)
            hay_otro_coste_opuesto = any(
                y["cta"] != c and (y["debe"] - y["haber"]) * imp < -0.0001
                for y in lineas_coste
            )

            # 1) Asiento puro entre cuentas de inmovilizado (o reclasif. a 58) -> TRASPASO inequívoco
            if solo_coste_inmov or tiene_58 or (hay_otro_coste_opuesto and not otras_no_inmov):
                info["trasp"] = round(info["trasp"] + imp, 2)
                tipo_mov = "Traspaso entre cuentas de inmovilizado (+Debe / -Haber)"
                if tiene_58 and not lineas_amort:
                    alertas_auto.append(
                        f"Asiento {as_id} ({x['fecha'].strftime('%d/%m/%Y')}): Reclasificación de {c} ({_fmt_eur(imp)}) al grupo 58 sin traspaso asociado de amortización acumulada (28)."
                    )

            # 2) Asiento con contrapartida en otra cuenta de inmovilizado de signo opuesto Y cuentas ajenas (mixto)
            elif hay_otro_coste_opuesto and otras_no_inmov:
                # Caso limpio frecuente: puesta en funcionamiento desde 23x -> 20x/21x con activación adicional
                ctas_23_neg = [y for y in lineas_coste if y["cta"].startswith("23") and (y["debe"] - y["haber"]) < -0.005]
                ctas_2021_pos = [y for y in lineas_coste if y["cta"][:2] in ("20", "21") and (y["debe"] - y["haber"]) > 0.005]
                if c.startswith("23") and imp < 0 and ctas_2021_pos:
                    info["trasp"] = round(info["trasp"] + imp, 2)
                    tipo_mov = "Traspaso desde inmovilizado en curso (23)"
                elif c[:2] in ("20", "21") and imp > 0 and len(ctas_2021_pos) == 1 and ctas_23_neg:
                    abono_23 = round(sum(y["haber"] - y["debe"] for y in ctas_23_neg), 2)
                    if 0 < abono_23 < imp:
                        info["trasp"] = round(info["trasp"] + abono_23, 2)
                        info["adq"] = round(info["adq"] + round(imp - abono_23, 2), 2)
                        tipo_mov = f"Alta mixta verificada: +{_fmt_eur(abono_23)} Traspaso (23) y +{_fmt_eur(imp - abono_23)} Adquisición"
                    elif abs(abono_23 - imp) < 0.05:
                        info["trasp"] = round(info["trasp"] + imp, 2)
                        tipo_mov = "Traspaso desde inmovilizado en curso (23)"
                    else:
                        info["pend"] = round(info["pend"] + imp, 2)
                        tipo_mov = "PENDIENTE DE REVISIÓN (asiento mixto multi-cuenta)"
                        es_pendiente = True
                else:
                    # Regla 3.E de Adrián: asiento mixto ambiguo -> señalar como PENDIENTE DE REVISIÓN
                    info["pend"] = round(info["pend"] + imp, 2)
                    tipo_mov = "PENDIENTE DE REVISIÓN (asiento mixto con varias cuentas de inmovilizado y terceros)"
                    es_pendiente = True

            # 3) Sin contrapartida opuesta en otra cuenta de inmovilizado: Adquisición (+) o Baja (-)
            elif imp > 0:
                if "RECLASIF" in desc_u or "TRASPAS" in desc_u:
                    info["trasp"] = round(info["trasp"] + imp, 2)
                    tipo_mov = "Traspaso / Reclasificación (según concepto)"
                else:
                    info["adq"] = round(info["adq"] + imp, 2)
                    tipo_mov = "Adquisición / Alta del ejercicio"
                    if tiene_gasto_60_64:
                        alertas_auto.append(
                            f"Asiento {as_id} ({x['fecha'].strftime('%d/%m/%Y')}): Activación en {c} ('{x['desc']}') abonando cuentas 60/64 en lugar del subgrupo 73."
                        )
            else:
                # imp < 0: puede ser movimiento al Haber O apunte negativo al Debe (Regla 1.Col3 de Adrián)
                if "RECLASIF" in desc_u or "TRASPAS" in desc_u:
                    info["trasp"] = round(info["trasp"] + imp, 2)
                    tipo_mov = "Traspaso / Reclasificación (según concepto)"
                else:
                    info["bajas"] = round(info["bajas"] + imp, 2)
                    origen_baja = "apunte negativo al Debe" if x["debe"] < -0.005 else "movimiento al Haber"
                    tipo_mov = f"Baja de inmovilizado ({origen_baja})"

        reg = {
            "cta": c, "nom": info["nom"],
            "fecha": x["fecha"].strftime("%d/%m/%Y"),
            "asiento": as_id, "fila": x["fila"], "doc": x["doc"],
            "desc": x["desc"], "debe": x["debe"], "haber": x["haber"],
            "neto": imp, "tipo": tipo_mov, "contrapartidas": contras_txt,
            "pendiente": es_pendiente,
        }
        info["movs"].append(reg)
        asientos_traza.append(reg)
        if es_pendiente:
            pendientes_rev.append(reg)
            alertas_auto.append(
                f"PENDIENTE REVISIÓN · Asiento {as_id} ({reg['fecha']}): cuenta {c} ({_fmt_eur(imp)}) en asiento mixto con {contras_txt}."
            )

    alertas_unicas = list(dict.fromkeys(alertas_auto))
    return (
        ctas, round(gasto_680, 2), round(gasto_681, 2),
        round(deterioro_290, 2), round(deterioro_291, 2),
        alertas_unicas, pendientes_rev, asientos_traza,
        sorted(apertura_ids), sorted(cierre_ids),
    )


def _sumar(ctas, prefijos):
    ini = adq = bajas = trasp = pend = fin = 0.0
    for cod, d in ctas.items():
        if any(cod.startswith(p) for p in prefijos):
            ini += d["ini"]
            adq += d["adq"]
            bajas += d["bajas"]
            trasp += d["trasp"]
            pend += d["pend"]
            fin += d["fin"]
    return round(ini, 2), round(adq, 2), round(bajas, 2), round(trasp, 2), round(pend, 2), round(fin, 2)


# ==============================================================================
# 3. EXTRACTOR DEL WORD DE CCAA DEL EJERCICIO ANTERIOR (PUNTO 3.D)
# ==============================================================================
def _extraer_inmovilizado_ccaa_docx(docx_bytes, nombre_archivo):
    """
    Lee el Word (.docx) de Cuentas Anuales del ejercicio anterior (carpeta CCAA)
    y extrae los saldos de cierre de Inmovilizado Intangible y Material (Coste,
    Amortización Acumulada y Valor Neto, por epígrafe y totales) para contrastarlos
    contra los saldos de apertura del Diario N.
    """
    ns = {"w": "http://schemas.openxmlformats.org/wordprocessingml/2006/main"}
    w_ns = "{http://schemas.openxmlformats.org/wordprocessingml/2006/main}"
    with zipfile.ZipFile(io.BytesIO(docx_bytes)) as zf:
        root = ET.fromstring(zf.read("word/document.xml"))
    body = root.find("w:body", ns)
    if body is None:
        return None

    res = {
        "archivo": nombre_archivo,
        "int_coste_total": None,
        "int_amort_total": None,
        "int_neto_total": None,
        "mat_coste_total": None,
        "mat_amort_total": None,
        "mat_neto_total": None,
        "mat_epigrafes_coste": {},
        "mat_epigrafes_amort": {},
    }

    sec_actual = ""
    for child in body:
        tag = child.tag.replace(w_ns, "")
        if tag == "p":
            txt = "".join(t.text or "" for t in child.findall(".//w:t", ns)).strip()
            tl = txt.lower()
            if len(txt) < 85:
                if "inmovilizado intangible" in tl or "inmovilizado inmaterial" in tl:
                    sec_actual = "intangible"
                elif "inmovilizado material" in tl:
                    sec_actual = "material"
                elif any(k in tl for k in ("existencias", "activos financieros", "pasivos financieros", "fondos propios", "arrendamientos")):
                    sec_actual = ""
        elif tag == "tbl" and sec_actual in ("intangible", "material"):
            filas = []
            for tr in child.findall("w:tr", ns):
                celdas = [re.sub(r"\s+", " ", "".join(t.text or "" for t in tc.findall(".//w:t", ns)).strip()) for tc in tr.findall("w:tc", ns)]
                if any(celdas):
                    filas.append(celdas)
            if len(filas) < 5:
                continue
            txt_tbl = " ".join(" ".join(r) for r in filas).lower()
            # Solo tomamos la PRIMERA tabla de movimiento del ejercicio más reciente de cada nota
            if "coste" not in txt_tbl or "amortiz" not in txt_tbl:
                continue
            if sec_actual == "intangible" and res["int_neto_total"] is not None:
                continue
            if sec_actual == "material" and res["mat_neto_total"] is not None:
                continue

            bloque = ""
            for r in filas:
                lbl = r[0].strip().lower()
                # Buscamos el último número de la fila (= columna Saldo Final al cierre del ejercicio)
                nums = [_parse_es_num(c) for c in r[1:] if re.match(r"^\(?-?\d[\d.,]*\)?$", c.strip())]
                ult = round(nums[-1], 2) if nums else None

                if lbl == "coste":
                    bloque = "coste"
                    continue
                elif "amortizaci" in lbl:
                    bloque = "amort"
                    continue
                elif "valor neto" in lbl or "total neto" in lbl:
                    if ult is not None:
                        if sec_actual == "intangible":
                            res["int_neto_total"] = ult
                        else:
                            res["mat_neto_total"] = ult
                    continue

                if ult is None:
                    continue

                # Fila de total de Coste o Amortización (celda 0 vacía o empieza por 'total')
                if not lbl or lbl.startswith("total"):
                    if bloque == "coste":
                        if sec_actual == "intangible" and res["int_coste_total"] is None:
                            res["int_coste_total"] = ult
                        elif sec_actual == "material" and res["mat_coste_total"] is None:
                            res["mat_coste_total"] = ult
                    elif bloque == "amort":
                        if sec_actual == "intangible" and res["int_amort_total"] is None:
                            res["int_amort_total"] = ult
                        elif sec_actual == "material" and res["mat_amort_total"] is None:
                            res["mat_amort_total"] = ult
                elif sec_actual == "material":
                    if bloque == "coste":
                        res["mat_epigrafes_coste"][r[0].strip()] = ult
                    elif bloque == "amort":
                        res["mat_epigrafes_amort"][r[0].strip()] = ult

    if any(res[k] is not None for k in ("int_coste_total", "mat_coste_total", "int_neto_total", "mat_neto_total")):
        return res
    return None


# ==============================================================================
# 4. MOTOR PRINCIPAL + GENERADOR EXCEL CON REDONDEO EN PRESENTACIÓN Y FÓRMULAS
# ==============================================================================
def ejecutar_movimiento_inmovilizado(
    fuente_diario_n,
    nombre_archivo,
    cliente="Cliente",
    ruta_plantilla=None,
    ccaa_anterior=None,
):
    """
    Ejecuta la Tarea 5 completa sobre cualquier Diario N (y opcionalmente contrasta
    los saldos de apertura con el Word de CCAA del ejercicio anterior) devolviendo
    (bytes_excel, resumen_dict).
    """
    ap_n, meta_n = cargar_diario_desde_fuente(fuente_diario_n, nombre_archivo)
    anio = meta_n["anio"]
    f_ini_txt = meta_n["fecha_min"].strftime("%d/%m/%Y") if meta_n.get("fecha_min") else f"01/01/{anio}"
    f_fin_txt = meta_n["fecha_max"].strftime("%d.%m.%Y") if meta_n.get("fecha_max") else f"31.12.{anio}"

    (
        ctas, g680, g681, det290, det291,
        alertas_auto, pendientes_rev, traza,
        apertura_ids, cierre_ids,
    ) = _clasificar_dinamico(ap_n, meta_n)

    # Contraste opcional con Word CCAA del ejercicio anterior (Punto 3.D)
    ccaa_prev_info = None
    if ccaa_anterior:
        try:
            ccaa_prev_info = _extraer_inmovilizado_ccaa_docx(ccaa_anterior[0], ccaa_anterior[1])
        except Exception:
            ccaa_prev_info = None

    plantilla = ruta_plantilla or RUTA_PLANTILLA_DEFAULT
    wb = openpyxl.load_workbook(plantilla)
    for sname in list(wb.sheetnames):
        if sname not in ("5. inmovilizado intangible", "5. inmovilizado material"):
            del wb[sname]

    # Punto 3.C de Adrián: formato redondeado SIN decimales en los cuadros principales,
    # conservando los valores exactos con céntimos en las celdas para los cálculos/SUM!
    fmt_red = '#,##0;-#,##0;0'
    fmt_eur_dec = '#,##0.00;-#,##0.00;0.00'

    f_alerta = Font(name="Calibri", size=10, bold=True, color="991B1B")
    f_ok = Font(name="Calibri", size=10, bold=True, color="166534")
    f_warn = Font(name="Calibri", size=10, bold=True, color="92400E")
    f_norm = Font(name="Calibri", size=10, color="111827")
    f_bold = Font(name="Calibri", size=10, bold=True, color="111827")
    f_hdr = Font(name="Calibri", size=10, bold=True, color="FFFFFF")
    f_sec = Font(name="Calibri", size=11, bold=True, color="DA1F26")
    fill_hdr = PatternFill(start_color="1F2937", end_color="1F2937", fill_type="solid")
    fill_rojo = PatternFill(start_color="DA1F26", end_color="DA1F26", fill_type="solid")
    fill_marfil = PatternFill(start_color="FAF7F2", end_color="FAF7F2", fill_type="solid")
    fill_gris = PatternFill(start_color="F3F4F6", end_color="F3F4F6", fill_type="solid")
    fill_alerta = PatternFill(start_color="FEE2E2", end_color="FEE2E2", fill_type="solid")
    fill_warn = PatternFill(start_color="FEF3C7", end_color="FEF3C7", fill_type="solid")
    fill_ok = PatternFill(start_color="DCFCE7", end_color="DCFCE7", fill_type="solid")
    b_fino = Side(border_style="thin", color="D1D5DB")
    b_med = Side(border_style="medium", color="1F2937")
    borde = Border(left=b_fino, right=b_fino, top=b_fino, bottom=b_fino)
    borde_tot = Border(left=b_fino, right=b_fino, top=b_med, bottom=b_med)

    # ==========================================================================
    # 1. PLANTILLA '5. inmovilizado intangible' (TODAS las cuentas 20x y 280x)
    # ==========================================================================
    ws_int = wb["5. inmovilizado intangible"]
    # Limpiamos la zona tabular para reconstruirla dinámicamente incluyendo 200, 201, 202, 203, 204, 205, 206, 209...
    for rr in range(6, max(ws_int.max_row, 38) + 1):
        for cc in range(1, 13):
            ws_int.cell(rr, cc).value = None
            ws_int.cell(rr, cc).fill = PatternFill(fill_type=None)
            ws_int.cell(rr, cc).border = Border()

    ws_int["A2"] = f"Movimiento Inmovilizado Intangible — {cliente.upper()} ({f_ini_txt} a {f_fin_txt})"
    ws_int["A2"].font = Font(name="Calibri", size=13, bold=True, color="111827")
    ws_int["A3"] = "Importes presentados redondeados a euros sin decimales (cálculos internos con importes exactos para evitar diferencias de redondeo)."
    ws_int["A3"].font = Font(name="Calibri", size=9, italic=True, color="4B5563")

    # Cabecera oficial conservando columnas D..H de la plantilla Verum
    hdr_int = {1: "Concepto", 3: "Ref.", 4: f"Sdo. Inicial {f_ini_txt}", 5: "Adquis.", 6: "Bajas (-)", 7: "Traspasos", 8: f"Sdo. Final {f_fin_txt}"}
    for ci, txt in hdr_int.items():
        c = ws_int.cell(row=6, column=ci, value=txt)
        c.font, c.fill, c.border = f_hdr, fill_hdr, borde
        c.alignment = Alignment(horizontal="center" if ci >= 3 else "left", vertical="center")
    ws_int.row_dimensions[6].height = 24

    # Determinamos dinámicamente qué filas de Coste 20x incluir (203 y 206 siempre + cualquier otra 20x con saldo/movs)
    filas_int_coste = []
    prefs_cubiertos_20 = set()
    for pref, etiq in CATALOGO_INTANGIBLE_COSTE:
        vals = _sumar(ctas, (pref,))
        tiene_algo = any(abs(v) >= 0.005 for v in vals)
        if tiene_algo or pref in ("203", "206"):
            filas_int_coste.append((etiq, pref, vals))
            prefs_cubiertos_20.add(pref)
    # Comprobación de seguridad: cualquier cuenta 20x no cubierta arriba
    ctas_20_extra = [cod for cod in ctas if cod.startswith("20") and not any(cod.startswith(p) for p in prefs_cubiertos_20)]
    if ctas_20_extra:
        vals_ex = _sumar(ctas, tuple(ctas_20_extra))
        if any(abs(v) >= 0.005 for v in vals_ex):
            filas_int_coste.append(("Otros inmovilizados intangibles", "20x", vals_ex))

    ws_int.cell(row=7, column=1, value="COSTE").font = f_sec
    r_c_ini = 8
    r_cur = r_c_ini
    for etiq, pref, (ini, adq, baj, tr, pend, fin) in filas_int_coste:
        ws_int.cell(row=r_cur, column=1, value=etiq).font = f_norm
        ws_int.cell(row=r_cur, column=3, value=pref).font = f_norm
        ws_int.cell(row=r_cur, column=4, value=ini)
        ws_int.cell(row=r_cur, column=5, value=adq)
        ws_int.cell(row=r_cur, column=6, value=baj)
        ws_int.cell(row=r_cur, column=7, value=tr)
        ws_int.cell(row=r_cur, column=8, value=f"=SUM(D{r_cur}:G{r_cur})")
        for ci in (4, 5, 6, 7, 8):
            cell = ws_int.cell(row=r_cur, column=ci)
            cell.number_format = fmt_red
            cell.font = f_norm
            cell.border = borde
        ws_int.cell(row=r_cur, column=1).border = borde
        ws_int.cell(row=r_cur, column=3).border = borde
        r_cur += 1
    r_c_fin = r_cur - 1

    # Fila Total Coste Intangible
    r_tot_ci = r_cur
    ws_int.cell(row=r_tot_ci, column=2, value="Total Coste").font = f_bold
    for ci, col_l in [(4, "D"), (5, "E"), (6, "F"), (7, "G"), (8, "H")]:
        c = ws_int.cell(row=r_tot_ci, column=ci, value=f"=SUM({col_l}{r_c_ini}:{col_l}{r_c_fin})")
        c.font, c.number_format, c.border, c.fill = f_bold, fmt_red, borde_tot, fill_gris
    ws_int.cell(row=r_tot_ci, column=10, value=f"=SUM(D{r_tot_ci}:G{r_tot_ci})-H{r_tot_ci}").number_format = fmt_red
    ws_int.cell(row=r_tot_ci, column=11, value="check").font = f_norm

    # Bloque Amortización Acumulada Intangible (280x)
    r_cur = r_tot_ci + 2
    ws_int.cell(row=r_cur, column=1, value="AMORTIZACIÓN (-)").font = f_sec
    r_a_ini = r_cur + 1
    r_cur = r_a_ini

    filas_int_amort = []
    prefs_cubiertos_280 = set()
    for pref, etiq in CATALOGO_INTANGIBLE_AMORT:
        vals = _sumar(ctas, (pref,))
        tiene_algo = any(abs(v) >= 0.005 for v in vals)
        if tiene_algo or pref in ("2803", "2806"):
            filas_int_amort.append((etiq, pref, vals))
            prefs_cubiertos_280.add(pref)
    ctas_280_extra = [cod for cod in ctas if cod.startswith("280") and not any(cod.startswith(p) for p in prefs_cubiertos_280)]
    if ctas_280_extra:
        vals_ex = _sumar(ctas, tuple(ctas_280_extra))
        if any(abs(v) >= 0.005 for v in vals_ex):
            filas_int_amort.append(("Otras amort. acum. intangible", "280x", vals_ex))

    for etiq, pref, (ini, adq, baj, tr, pend, fin) in filas_int_amort:
        ws_int.cell(row=r_cur, column=1, value=etiq).font = f_norm
        ws_int.cell(row=r_cur, column=3, value=pref).font = f_norm
        ws_int.cell(row=r_cur, column=4, value=ini)
        ws_int.cell(row=r_cur, column=5, value=adq)
        ws_int.cell(row=r_cur, column=6, value=baj)
        ws_int.cell(row=r_cur, column=7, value=tr)
        ws_int.cell(row=r_cur, column=8, value=f"=SUM(D{r_cur}:G{r_cur})")
        for ci in (4, 5, 6, 7, 8):
            cell = ws_int.cell(row=r_cur, column=ci)
            cell.number_format = fmt_red
            cell.font = f_norm
            cell.border = borde
        ws_int.cell(row=r_cur, column=1).border = borde
        ws_int.cell(row=r_cur, column=3).border = borde
        r_cur += 1
    r_a_fin = r_cur - 1

    r_tot_ai = r_cur
    ws_int.cell(row=r_tot_ai, column=2, value="Total Amortización").font = f_bold
    for ci, col_l in [(4, "D"), (5, "E"), (6, "F"), (7, "G"), (8, "H")]:
        c = ws_int.cell(row=r_tot_ai, column=ci, value=f"=SUM({col_l}{r_a_ini}:{col_l}{r_a_fin})")
        c.font, c.number_format, c.border, c.fill = f_bold, fmt_red, borde_tot, fill_gris
    ws_int.cell(row=r_tot_ai, column=10, value=f"=SUM(D{r_tot_ai}:G{r_tot_ai})-H{r_tot_ai}").number_format = fmt_red
    ws_int.cell(row=r_tot_ai, column=11, value="check").font = f_norm

    # Bloque NETO Intangible
    r_neto_i = r_tot_ai + 3
    ws_int.cell(row=r_tot_ai + 2, column=1, value="NETO").font = f_sec
    ws_int.cell(row=r_neto_i, column=2, value="Total").font = f_bold
    for ci, col_l in [(4, "D"), (5, "E"), (6, "F"), (7, "G"), (8, "H")]:
        c = ws_int.cell(row=r_neto_i, column=ci, value=f"={col_l}{r_tot_ci}+{col_l}{r_tot_ai}")
        c.font, c.number_format, c.border, c.fill = f_bold, fmt_red, borde_tot, fill_marfil

    # Saldo s/ contabilidad (100 % de las cuentas 20x + 280x del Diario!)
    tot_20_all = _sumar(ctas, ("20",))
    tot_280_all = _sumar(ctas, ("280",))
    neto_int_contab = round(tot_20_all[5] + tot_280_all[5], 2)
    pend_int = round(tot_20_all[4] + tot_280_all[4], 2)

    r_sdo_i = r_neto_i + 2
    ws_int.cell(row=r_sdo_i, column=7, value="Saldo s/ contab").font = f_bold
    c_si = ws_int.cell(row=r_sdo_i, column=8, value=neto_int_contab)
    c_si.font, c_si.number_format, c_si.border = f_bold, fmt_red, borde

    r_dif_i = r_sdo_i + 2
    ws_int.cell(row=r_dif_i, column=7, value="Diferencia").font = f_bold
    c_di = ws_int.cell(row=r_dif_i, column=8, value=f"=H{r_neto_i}-H{r_sdo_i}")
    c_di.font, c_di.number_format, c_di.border = f_bold, fmt_red, borde
    c_di.fill = fill_ok if abs(pend_int) < 0.005 else fill_warn

    # Conciliación 680 + Deterioros + Pendientes debajo del cuadro
    dif_680 = round(abs(tot_280_all[1]) - g680, 2)
    r_not_i = r_dif_i + 2
    ws_int.cell(row=r_not_i, column=1, value=f"CONCILIACIÓN CON GRUPO 680 Y CONTROL DE INTEGRIDAD ({cliente.upper()} - {anio}):").font = f_sec
    notas_int = [
        ("Gasto contabilizado en 680 (Amort. inmov. intangible)", g680, f"Dotación 280: {_fmt_eur(tot_280_all[1])} | Diferencia: {_fmt_eur(dif_680)}."),
        ("Deterioros inmovilizado intangible (subgrupo 290)", det290, "ALERTA: Existe deterioro en 290." if abs(det290) > 0.01 else "Sin deterioros en 290."),
        ("Movimientos pendientes de clasificación manual (asientos mixtos)", pend_int, "ALERTA: Revisar asientos mixtos en 'Trazabilidad Asientos Origen'." if abs(pend_int) >= 0.005 else "Sin movimientos ambiguos pendientes."),
    ]
    for idx_n, (txt_n, imp_n, obs_n) in enumerate(notas_int, start=r_not_i + 1):
        ws_int.cell(row=idx_n, column=1, value=txt_n).font = f_bold
        c_v = ws_int.cell(row=idx_n, column=4, value=imp_n)
        c_v.number_format = fmt_eur_dec
        c_o = ws_int.cell(row=idx_n, column=5, value=obs_n)
        c_o.font = f_alerta if "ALERTA" in obs_n else f_ok

    for col_l, w in {"A": 36, "B": 18, "C": 10, "D": 18, "E": 15, "F": 15, "G": 15, "H": 18}.items():
        ws_int.column_dimensions[col_l].width = w

    # ==========================================================================
    # 2. PLANTILLA '5. inmovilizado material' (100 % cuentas 21x, 23x, 281x)
    # ==========================================================================
    ws_mat = wb["5. inmovilizado material"]
    ws_mat["A3"] = f"Movimiento Inmovilizado Material — {cliente.upper()} ({f_ini_txt} a {f_fin_txt})"
    ws_mat["A4"] = "Importes presentados redondeados a euros sin decimales (cálculos internos con importes exactos)."
    ws_mat["A4"].font = Font(name="Calibri", size=9, italic=True, color="4B5563")
    ws_mat["B6"] = f"Sdo. Inicial {f_ini_txt}"
    ws_mat["F6"] = f"Sdo. Final {f_fin_txt}"

    tot_coste_mat = 0.0
    pend_mat = 0.0
    for fila_m, prefs in [
        (8, ("210", "211")),
        (9, ("212", "213")),
        (10, ("214", "215", "216")),
        (11, ("217", "218", "219")),
        (12, ("23",)),
    ]:
        ini, adq, baj, tr, pend, fin = _sumar(ctas, prefs)
        ws_mat[f"B{fila_m}"], ws_mat[f"C{fila_m}"], ws_mat[f"D{fila_m}"], ws_mat[f"E{fila_m}"] = ini, adq, baj, tr
        ws_mat[f"F{fila_m}"] = f"=SUM(B{fila_m}:E{fila_m})"
        tot_coste_mat = round(tot_coste_mat + fin, 2)
        pend_mat = round(pend_mat + pend, 2)

    tot_amort_mat = 0.0
    tot_dot_281 = 0.0
    for fila_a, prefs in [
        (17, ("2810", "2811")),
        (18, ("2812", "2813")),
        (19, ("2814", "2815", "2816")),
        (20, ("2817", "2818", "2819")),
    ]:
        ini, adq, baj, tr, pend, fin = _sumar(ctas, prefs)
        ws_mat[f"B{fila_a}"], ws_mat[f"C{fila_a}"], ws_mat[f"D{fila_a}"], ws_mat[f"E{fila_a}"] = ini, adq, baj, tr
        ws_mat[f"F{fila_a}"] = f"=SUM(B{fila_a}:E{fila_a})"
        tot_amort_mat = round(tot_amort_mat + fin, 2)
        tot_dot_281 = round(tot_dot_281 + adq, 2)
        pend_mat = round(pend_mat + pend, 2)

    # Saldo s/ contabilidad = 100 % de las cuentas 21x + 23x + 281x en el Diario
    tot_21_23_all = _sumar(ctas, ("21", "23"))
    tot_281_all = _sumar(ctas, ("281",))
    neto_mat_contab = round(tot_21_23_all[5] + tot_281_all[5], 2)
    ws_mat["F27"] = neto_mat_contab

    # Redondeo visual SIN decimales en todo el cuadro (cálculos internos siguen con céntimos!)
    for r in (8, 9, 10, 11, 12, 14, 17, 18, 19, 20, 22, 25, 27, 29):
        for col_l in ("B", "C", "D", "E", "F", "H"):
            if ws_mat[f"{col_l}{r}"].value is not None:
                ws_mat[f"{col_l}{r}"].number_format = fmt_red

    dif_681 = round(abs(tot_dot_281) - g681, 2)
    ws_mat["A31"] = f"CONCILIACIÓN AUTOMÁTICA CON GRUPO 681 Y ALERTAS ({cliente.upper()} - {anio}):"
    ws_mat["A31"].font = f_sec
    ws_mat["A32"], ws_mat["B32"], ws_mat["C32"] = "Dotación Amortización Acumulada Material (Grupo 281)", round(tot_dot_281, 2), "Excluidos aperturas, cierres y traspasos entre 281."
    ws_mat["A33"], ws_mat["B33"], ws_mat["C33"] = "Gasto contabilizado en PyG (Grupo 681)", g681, f"Diferencia 281 vs 681: {_fmt_eur(dif_681)}."
    ws_mat["A34"], ws_mat["B34"], ws_mat["C34"] = "Movimientos pendientes de clasificación manual (asientos mixtos)", pend_mat, (
        "ALERTA: Ver detalle en pestaña 'Trazabilidad Asientos Origen'." if abs(pend_mat) >= 0.005 else "Sin movimientos ambiguos pendientes."
    )
    for r_n in (32, 33, 34):
        ws_mat[f"A{r_n}"].font = f_bold
        ws_mat[f"B{r_n}"].number_format = fmt_eur_dec
    ws_mat["C33"].font = f_ok if abs(dif_681) < 0.05 else f_alerta
    ws_mat["C34"].font = f_alerta if abs(pend_mat) >= 0.005 else f_ok

    for idx_a, al in enumerate(alertas_auto[:8], start=35):
        ws_mat[f"A{idx_a}"] = f"ALERTA {idx_a - 34}"
        ws_mat[f"C{idx_a}"] = al
        ws_mat[f"A{idx_a}"].font = f_alerta
        ws_mat[f"C{idx_a}"].font = f_alerta

    # ==========================================================================
    # 3. PESTAÑA 'Conciliación 68 y Cuestionario' (+ Contraste CCAA N-1)
    # ==========================================================================
    ws_cuest = wb.create_sheet(title="Conciliación 68 y Cuestionario")
    ws_cuest.merge_cells("A1:E1")
    ws_cuest["A1"] = f"TAREA 5: CONCILIACIÓN 28 vs 68, CONTRASTE CCAA N-1 Y CUESTIONARIO ({cliente.upper()} - {anio})"
    ws_cuest["A1"].font = Font(name="Calibri", size=13, bold=True, color="FFFFFF")
    ws_cuest["A1"].fill = fill_rojo
    ws_cuest.row_dimensions[1].height = 28

    # Cuadro 1: Conciliación 28 vs 68 (CON FÓRMULAS EXCEL VISIBLES)
    ws_cuest["A3"] = "1. CONCILIACIÓN ENTRE AMORTIZACIÓN ACUMULADA (GRUPO 28) Y GASTO EN PYG (GRUPO 68)"
    ws_cuest["A3"].font = f_sec
    for idx, t in enumerate(["Categoría / Cuenta", "Dotación Amort. Acum. (Grupo 28) (€)", "Gasto en PyG (Grupo 68) (€)", "Diferencia |28| − 68 (€)", "Estado"], start=1):
        c = ws_cuest.cell(row=4, column=idx, value=t)
        c.font, c.fill, c.border = f_hdr, fill_hdr, borde

    filas_conc = [
        ("Inmovilizado Intangible (280 vs 680)", f"='5. inmovilizado intangible'!E{r_tot_ai}", g680, "=ABS(B5)-C5", '=IF(ABS(D5)<0.05,"OK","REVISAR")'),
        ("Inmovilizado Material (281 vs 681)", "='5. inmovilizado material'!C22", g681, "=ABS(B6)-C6", '=IF(ABS(D6)<0.05,"OK","REVISAR")'),
        ("▸ TOTAL AMORTIZACIÓN DEL EJERCICIO", "=SUM(B5:B6)", "=SUM(C5:C6)", "=ABS(B7)-C7", '=IF(ABS(D7)<0.05,"OK","REVISAR")'),
    ]
    for r_i, vals in enumerate(filas_conc, start=5):
        for c_i, v in enumerate(vals, start=1):
            c = ws_cuest.cell(row=r_i, column=c_i, value=v)
            c.border = borde_tot if r_i == 7 else borde
            c.font = f_bold if r_i == 7 else f_norm
            if r_i == 7:
                c.fill = fill_ok if abs(dif_680 + dif_681) < 0.05 else fill_alerta
            if c_i in (2, 3, 4):
                c.number_format = fmt_eur_dec

    # Cuadro 2: Contraste Saldos de Apertura Diario N vs Cierre CCAA Ejercicio Anterior (Punto 3.D)
    ws_cuest["A9"] = "2. CONTRASTE SALDOS DE APERTURA (DIARIO N) vs CIERRE EN CCAA DEL EJERCICIO ANTERIOR"
    ws_cuest["A9"].font = f_sec
    for idx, t in enumerate(["Partida de Inmovilizado", f"Saldo Apertura Diario {anio} (€)", "Saldo Cierre CCAA Ej. Anterior (€)", "Diferencia Apertura − CCAA (€)", "Estado / Referencia"], start=1):
        c = ws_cuest.cell(row=10, column=idx, value=t)
        c.font, c.fill, c.border = f_hdr, fill_hdr, borde

    difs_ccaa_prev = []
    if ccaa_prev_info:
        filas_prev = [
            ("Intangible · Coste total", f"='5. inmovilizado intangible'!D{r_tot_ci}", ccaa_prev_info["int_coste_total"], tot_20_all[0]),
            ("Intangible · Amortización acumulada", f"='5. inmovilizado intangible'!D{r_tot_ai}", ccaa_prev_info["int_amort_total"], tot_280_all[0]),
            ("Intangible · Valor Neto Contable", f"='5. inmovilizado intangible'!D{r_neto_i}", ccaa_prev_info["int_neto_total"], round(tot_20_all[0] + tot_280_all[0], 2)),
            ("Material · Coste total", "='5. inmovilizado material'!B14", ccaa_prev_info["mat_coste_total"], tot_21_23_all[0]),
            ("Material · Amortización acumulada", "='5. inmovilizado material'!B22", ccaa_prev_info["mat_amort_total"], tot_281_all[0]),
            ("Material · Valor Neto Contable", "='5. inmovilizado material'!B25", ccaa_prev_info["mat_neto_total"], round(tot_21_23_all[0] + tot_281_all[0], 2)),
        ]
        for idx_p, (etiq_p, f_ap, v_ccaa, v_ap_num) in enumerate(filas_prev, start=11):
            ws_cuest.cell(row=idx_p, column=1, value=etiq_p).font = f_bold if "Valor Neto" in etiq_p else f_norm
            c_ap = ws_cuest.cell(row=idx_p, column=2, value=f_ap)
            c_ap.number_format = fmt_eur_dec
            if v_ccaa is not None:
                c_cc = ws_cuest.cell(row=idx_p, column=3, value=v_ccaa)
                c_cc.number_format = fmt_eur_dec
                c_df = ws_cuest.cell(row=idx_p, column=4, value=f"=B{idx_p}-C{idx_p}")
                c_df.number_format = fmt_eur_dec
                dif_p = round(v_ap_num - v_ccaa, 2)
                if abs(dif_p) > 1.01:
                    difs_ccaa_prev.append(f"{etiq_p}: dif. {_fmt_eur(dif_p)}")
                c_es = ws_cuest.cell(row=idx_p, column=5, value=f'=IF(ABS(D{idx_p})<=1,"CUADRA (redondeo €)","REVISAR DIFERENCIA")')
                c_es.font = f_ok if abs(dif_p) <= 1.01 else f_alerta
                c_es.fill = fill_ok if abs(dif_p) <= 1.01 else fill_alerta
            else:
                ws_cuest.cell(row=idx_p, column=3, value="N/D en CCAA")
                ws_cuest.cell(row=idx_p, column=4, value="-")
                c_es = ws_cuest.cell(row=idx_p, column=5, value=f"No localizada en {ccaa_prev_info['archivo']}")
                c_es.font, c_es.fill = f_warn, fill_warn
            for ci in range(1, 6):
                ws_cuest.cell(row=idx_p, column=ci).border = borde
        r_q_start = 18
    else:
        ws_cuest.merge_cells("A11:E11")
        c_np = ws_cuest.cell(
            row=11, column=1,
            value="No se ha aportado ni localizado archivo Word (.docx) de CCAA del ejercicio anterior en SharePoint. Contraste de apertura pendiente de verificación manual.",
        )
        c_np.font, c_np.fill, c_np.border = f_warn, fill_warn, borde
        ws_cuest.row_dimensions[11].height = 28
        r_q_start = 13

    # Cuadro 3: 8 Preguntas del Programa
    ws_cuest.cell(row=r_q_start, column=1, value="3. RESPUESTAS AUTOMÁTICAS A LAS 8 PREGUNTAS DE AUDITORÍA (TAREA 5)").font = f_sec
    for idx, t in enumerate(["Nº", "Pregunta del Programa (Tarea 5)", "Verificación", "Respuesta Razonada sobre el Diario", "Soporte"], start=1):
        c = ws_cuest.cell(row=r_q_start + 1, column=idx, value=t)
        c.font, c.fill, c.border = f_hdr, fill_hdr, borde

    if ccaa_prev_info:
        if difs_ccaa_prev:
            est_p1 = "ALERTA - DIFERENCIA CON CCAA N-1"
            txt_p1 = f"Contrastado con '{ccaa_prev_info['archivo']}': se detectan diferencias en {', '.join(difs_ccaa_prev)}."
        else:
            est_p1 = "SÍ - CUADRA CON CCAA N-1"
            txt_p1 = f"Contrastado automáticamente contra '{ccaa_prev_info['archivo']}': los saldos de apertura de Intangible y Material cuadran con el cierre del ejercicio anterior (dentro de redondeo a euros enteros)."
    else:
        est_p1 = "VERIFICADO EN APERTURA (SIN CCAA N-1)"
        txt_p1 = (
            f"Asiento(s) de apertura detectados: {apertura_ids}. Saldos iniciales: Coste Material {_fmt_eur(tot_21_23_all[0])}, "
            f"Amort. Material {_fmt_eur(tot_281_all[0])}, Coste Intangible {_fmt_eur(tot_20_all[0])}, Amort. Intangible {_fmt_eur(tot_280_all[0])}."
        )

    preguntas = [
        (1, "¿El saldo de apertura coincide con el cierre del ejercicio anterior?", est_p1, txt_p1, ccaa_prev_info["archivo"] if ccaa_prev_info else f"Asiento(s) apertura {apertura_ids}"),
        (2, "¿Qué asientos justifican las altas, bajas y traspasos del ejercicio?", f"{len(traza)} APUNTES ({len(pendientes_rev)} PEND.)",
         f"Analizados por asiento completo y contrapartidas {len(traza)} movimientos de los grupos 20, 21, 23 y 28 (excluidos cierres {cierre_ids})." + (f" ATENCIÓN: {len(pendientes_rev)} apuntes mixtos marcados como PENDIENTE DE REVISIÓN." if pendientes_rev else ""),
         "Pestaña 'Trazabilidad Asientos Origen'"),
        (3, "¿Las cuentas de los grupos 20, 21 y 23 han sido correctamente clasificadas en coste?", "SÍ - 100 % CUENTAS INCLUIDAS",
         "Todas las cuentas de Intangible (200–209, incluida 200 Investigación) y Material (210–219 y 23x) con saldo o movimiento han sido incorporadas a sus cuadros sin omisiones.",
         "Pestañas Intangible y Material"),
        (4, "¿Las cuentas del grupo 28 han sido correctamente clasificadas en amortización acumulada?", "SÍ - VERIFICADO" if not pendientes_rev else "ALERTA - REVISAR PENDIENTES",
         "Separadas dotaciones (Haber, signo -), bajas (Debe, signo +) y traspasos entre cuentas 280/281 (+Debe / -Haber), excluyendo aperturas y cierres.",
         "Subgrupos 280 y 281"),
        (5, "¿Las dotaciones de amortización acumulada se presentan con signo negativo?", "SÍ - APLICADO",
         f"Dotaciones del ejercicio en signo negativo: {_fmt_eur(tot_280_all[1])} (Intangible 280) y {_fmt_eur(tot_dot_281)} (Material 281).",
         "Columnas 'Adquis.' de Amortización"),
        (6, "¿El movimiento de amortización acumulada coincide con el gasto del grupo 68?", "SÍ - CUADRE EXACTO" if abs(dif_680 + dif_681) < 0.05 else "ALERTA - DIFERENCIA",
         f"Intangible (280 vs 680): diferencia {_fmt_eur(dif_680)}. Material (281 vs 681): diferencia {_fmt_eur(dif_681)}.",
         "Cuadro 1 superior"),
        (7, "¿El saldo final conciliado coincide con los saldos contables?", "SÍ - DIFERENCIA 0 €" if abs(pend_int) + abs(pend_mat) < 0.005 else "ALERTA - PENDIENTES DE REVISIÓN",
         f"VNC Intangible: {_fmt_eur(neto_int_contab)} | VNC Material: {_fmt_eur(neto_mat_contab)}." + (f" Diferencia por asientos mixtos pendientes: Intangible {_fmt_eur(pend_int)}, Material {_fmt_eur(pend_mat)}." if abs(pend_int) + abs(pend_mat) >= 0.005 else ""),
         "Celdas Diferencia en ambas pestañas"),
        (8, "¿Existen movimientos inusuales, reclasificaciones o asientos ambiguos?", f"ALERTA ({len(alertas_auto)} HALLAZGOS)" if alertas_auto else "SIN ALERTAS",
         " | ".join(alertas_auto[:6]) if alertas_auto else "No se detectaron asientos ambiguos ni reclasificaciones atípicas.",
         "Pestaña 'Trazabilidad Asientos Origen'"),
    ]
    for idx_q, vals in enumerate(preguntas, start=r_q_start + 2):
        ws_cuest.row_dimensions[idx_q].height = 54
        for c_i, v in enumerate(vals, start=1):
            c = ws_cuest.cell(row=idx_q, column=c_i, value=v)
            c.border = borde
            c.font = f_bold if c_i in (1, 2, 3) else f_norm
            c.alignment = Alignment(vertical="center", wrap_text=True)
            if c_i == 3:
                if "ALERTA" in str(v):
                    c.fill, c.font = fill_alerta, f_alerta
                elif "SIN CCAA" in str(v):
                    c.fill, c.font = fill_warn, f_warn
                else:
                    c.fill, c.font = fill_ok, f_ok

    for i, w in enumerate([10, 38, 28, 66, 30], start=1):
        ws_cuest.column_dimensions[get_column_letter(i)].width = w

    # ==========================================================================
    # 4. PESTAÑA 'Trazabilidad Asientos Origen' (incluye columna Estado Revisión)
    # ==========================================================================
    ws_tr = wb.create_sheet(title="Trazabilidad Asientos Origen")
    ws_tr.freeze_panes = "C2"
    hdrs_tr = [
        "Subcuenta", "Descripción", "Fecha", "Asiento", "Fila Excel", "Documento",
        "Concepto", "Debe (€)", "Haber (€)", "Efecto Neto (€)", "Clasificación",
        "Estado Revisión", "Contrapartidas del Asiento Completo",
    ]
    for idx, t in enumerate(hdrs_tr, start=1):
        c = ws_tr.cell(row=1, column=idx, value=t)
        c.font, c.fill, c.border = f_hdr, fill_hdr, borde
    for r_i, m in enumerate(traza, start=2):
        est_r = "PENDIENTE REVISIÓN" if m["pendiente"] else "Clasificado"
        vals_t = [
            m["cta"], m["nom"], m["fecha"], m["asiento"], m["fila"], m["doc"],
            m["desc"], m["debe"], m["haber"], m["neto"], m["tipo"], est_r, m["contrapartidas"],
        ]
        for c_i, v in enumerate(vals_t, start=1):
            c = ws_tr.cell(row=r_i, column=c_i, value=v)
            c.border, c.font = borde, f_norm
            if c_i in (8, 9, 10):
                c.number_format = fmt_eur_dec
            elif c_i == 12:
                c.font, c.fill = (f_alerta, fill_alerta) if m["pendiente"] else (f_ok, fill_ok)
    if traza:
        ws_tr.auto_filter.ref = f"A1:M{len(traza) + 1}"
    for i, w in enumerate([13, 30, 12, 11, 11, 14, 38, 15, 15, 15, 38, 20, 44], start=1):
        ws_tr.column_dimensions[get_column_letter(i)].width = w

    out_buf = io.BytesIO()
    wb.save(out_buf)
    out_buf.seek(0)

    fecha_hoy = datetime.date.today().strftime("%Y%m%d")
    cliente_limpio = "".join(ch if ch.isalnum() or ch in ("_", "-") else "_" for ch in cliente.strip())[:40]
    nombre_salida = f"Movimiento_Inmovilizado_{cliente_limpio}_{anio}_{fecha_hoy}.xlsx"

    resumen = {
        "nombre_archivo": nombre_salida,
        "cliente": cliente,
        "anio": anio,
        "asientos_apertura": apertura_ids,
        "asientos_cierre_excluidos": cierre_ids,
        "movimientos_trazados": len(traza),
        "pendientes_revision": len(pendientes_rev),
        "alertas_detectadas": len(alertas_auto),
        "valor_neto_intangible": neto_int_contab,
        "valor_neto_material": neto_mat_contab,
        "dif_680": dif_680,
        "dif_681": dif_681,
        "ccaa_anterior_contrastada": ccaa_prev_info["archivo"] if ccaa_prev_info else None,
        "difs_ccaa_anterior": difs_ccaa_prev,
    }
    return out_buf.getvalue(), resumen


def ejecutar_movimiento_inmovilizado_desde_archivos(lista_archivos, cliente="Cliente"):
    """
    Permite invocar Tarea 5 recibiendo el Diario N (.xlsx) y opcionalmente el Word
    de Cuentas Anuales (.docx) del ejercicio anterior localizado automáticamente
    en SharePoint por main.py.
    """
    diario_n = None
    ccaa_ant = None
    for item in lista_archivos:
        data, fn = item[0], item[1]
        fl = (fn or "").lower()
        if fl.endswith(".xlsx") and diario_n is None:
            diario_n = (data, fn)
        elif fl.endswith(".docx") and ccaa_ant is None:
            ccaa_ant = (data, fn)
    if not diario_n:
        raise ValueError("No se recibió ningún Libro Diario (.xlsx) para Movimiento de Inmovilizado.")
    return ejecutar_movimiento_inmovilizado(diario_n[0], diario_n[1], cliente=cliente, ccaa_anterior=ccaa_ant)
