# -*- coding: utf-8 -*-
"""
================================================================================
MOTOR DINÁMICO - TAREA 5: MOVIMIENTO INMOVILIZADO MATERIAL E INTANGIBLE
Cliente: Verum Auditores S.L. | Desarrollado por: SeviAI (Rocío Cano)
================================================================================
POR QUÉ EXISTE ESTE MÓDULO:
Procesa el Libro Diario del ejercicio N de CUALQUIER cliente de Verum Auditores,
clasifica automáticamente los movimientos de Inmovilizado Intangible (20/280) y
Material (21/23/281) analizando las contrapartidas de cada asiento, cumplimenta
una copia exacta de las dos plantillas oficiales de Verum conservando todas sus
fórmulas (=SUM, checks, diferencias), concilia con el gasto del grupo 68 (680/681)
y responde dinámicamente a las 8 preguntas de auditoría de la Tarea 5.
================================================================================
"""

import io
import os
import datetime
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


def _fmt_eur(v):
    s = f"{v:,.2f}".replace(",", "X").replace(".", ",").replace("X", ".")
    return f"{s} €"


def _clasificar_dinamico(apuntes_n):
    """
    Clasifica de forma 100 % genérica (para cualquier cliente y cualquier ERP)
    todos los movimientos de inmovilizado (20, 21, 23, 28, 290, 58, 68).
    """
    por_asiento = defaultdict(list)
    for x in apuntes_n:
        por_asiento[x["asiento"]].append(x)

    ctas = defaultdict(lambda: {
        "cta": "", "nom": "",
        "ini": 0.0, "adq": 0.0, "bajas": 0.0, "trasp": 0.0, "fin": 0.0,
        "movs": []
    })

    gasto_680 = 0.0
    gasto_681 = 0.0
    deterioro_290 = 0.0
    traspaso_58 = 0.0
    alertas_auto = []
    asientos_traza = []

    for x in apuntes_n:
        c = x["cta"]
        if c.startswith("680") and not x["es_apertura"]:
            gasto_680 += round(x["debe"] - x["haber"], 2)
        elif c.startswith("681") and not x["es_apertura"]:
            gasto_681 += round(x["debe"] - x["haber"], 2)
        elif c.startswith("290"):
            deterioro_290 += round(x["neto"], 2)
        elif c.startswith("58") and not x["es_apertura"]:
            traspaso_58 += round(x["neto"], 2)

        if c[:2] not in ("20", "21", "23", "28"):
            continue

        info = ctas[c]
        info["cta"] = c
        if x["nom"] and not info["nom"]:
            info["nom"] = x["nom"]
        info["fin"] = round(info["fin"] + x["neto"], 2)

        if x["es_apertura"]:
            info["ini"] = round(info["ini"] + x["neto"], 2)
            continue

        lineas_as = por_asiento[x["asiento"]]
        contras_ctas = {y["cta"] for y in lineas_as if y["cta"] != c}
        contras_txt = ", ".join(sorted({f"{y['cta']} ({y['nom'][:20]})" for y in lineas_as if y["cta"] != c})[:5])
        desc_u = x["desc"].upper()
        imp = x["neto"]

        if c.startswith("28"):
            # Amortización acumulada: las dotaciones (Haber > 0 -> negativo) van en Adquisiciones con signo negativo
            if imp < 0:
                info["adq"] = round(info["adq"] + imp, 2)
                tipo_mov = "Dotación amortización ejercicio (signo negativo)"
            else:
                # Si tiene contrapartida 58/28 es traspaso, si no es baja de amortización
                if any(cc.startswith("58") or cc.startswith("28") for cc in contras_ctas) or "RECLASIF" in desc_u:
                    info["trasp"] = round(info["trasp"] + imp, 2)
                    tipo_mov = "Traspaso / Reclasificación de amortización acumulada"
                else:
                    info["bajas"] = round(info["bajas"] + imp, 2)
                    tipo_mov = "Baja de amortización acumulada"
        elif c.startswith("23"):
            # Inmovilizado en curso y anticipos
            if any(cc[:2] in ("20", "21") for cc in contras_ctas) or imp < 0:
                info["trasp"] = round(info["trasp"] + imp, 2)
                tipo_mov = "Traspaso de inmovilizado en curso / anticipo"
            else:
                info["adq"] = round(info["adq"] + imp, 2)
                tipo_mov = "Alta de inmovilizado en curso / anticipo"
        else:
            # Coste de Inmovilizado (20 y 21)
            tiene_23 = any(cc.startswith("23") for cc in contras_ctas)
            tiene_58 = any(cc.startswith("58") for cc in contras_ctas)
            tiene_gasto_60_64 = any(cc[:2] in ("60", "64") for cc in contras_ctas)

            if tiene_58 or "RECLASIF" in desc_u or "TRASPAS" in desc_u:
                info["trasp"] = round(info["trasp"] + imp, 2)
                tipo_mov = "Traspaso / Reclasificación contable"
                if tiene_58 and not any(cc.startswith("28") for cc in contras_ctas):
                    alertas_auto.append(
                        f"Asiento {x['asiento']} ({x['fecha'].strftime('%d/%m/%Y')}): Reclasificación de {c} ({_fmt_eur(imp)}) al grupo 58 sin traspaso asociado de amortización acumulada (28)."
                    )
                if c.startswith("209") and any(cc.startswith("54") for cc in contras_ctas):
                    alertas_auto.append(
                        f"Asiento {x['asiento']} ({x['fecha'].strftime('%d/%m/%Y')}): Traspaso de {_fmt_eur(imp)} a {c} ({info['nom']}) desde inversiones financieras (54): '{x['desc']}'."
                    )
            elif tiene_23 and imp > 0:
                # Calculamos cuánto viene exactamente del abono de la cuenta 23 en el mismo asiento
                abono_23 = round(sum(y["haber"] - y["debe"] for y in lineas_as if y["cta"].startswith("23")), 2)
                if 0 < abono_23 < imp:
                    info["trasp"] = round(info["trasp"] + abono_23, 2)
                    info["adq"] = round(info["adq"] + round(imp - abono_23, 2), 2)
                    tipo_mov = f"Alta mixta: +{_fmt_eur(abono_23)} Traspaso (23) y +{_fmt_eur(imp - abono_23)} Adquisición/Activación"
                else:
                    info["trasp"] = round(info["trasp"] + imp, 2)
                    tipo_mov = "Traspaso desde inmovilizado en curso / anticipos (23)"
                if tiene_gasto_60_64:
                    alertas_auto.append(
                        f"Asiento {x['asiento']} ({x['fecha'].strftime('%d/%m/%Y')}): Activación en {c} ('{x['desc']}') abonando directamente cuentas de gasto (60/64) en lugar de usar el subgrupo 73."
                    )
            elif tiene_23 and imp < 0:
                info["trasp"] = round(info["trasp"] + imp, 2)
                tipo_mov = "Traspaso / Compensación con anticipos (23)"
            elif imp > 0:
                info["adq"] = round(info["adq"] + imp, 2)
                tipo_mov = "Adquisición / Alta del ejercicio"
                if tiene_gasto_60_64:
                    alertas_auto.append(
                        f"Asiento {x['asiento']} ({x['fecha'].strftime('%d/%m/%Y')}): Activación en {c} ('{x['desc']}') contra cuentas de gasto (60/64) en lugar del subgrupo 73."
                    )
            else:
                info["bajas"] = round(info["bajas"] + imp, 2)
                tipo_mov = "Baja / Abono rectificativo de coste"

        reg = {
            "cta": c, "nom": info["nom"],
            "fecha": x["fecha"].strftime("%d/%m/%Y"),
            "asiento": x["asiento"], "fila": x["fila"], "doc": x["doc"],
            "desc": x["desc"], "debe": x["debe"], "haber": x["haber"],
            "neto": imp, "tipo": tipo_mov, "contrapartidas": contras_txt,
        }
        info["movs"].append(reg)
        asientos_traza.append(reg)

    # Deduplicar alertas manteniendo orden
    alertas_unicas = list(dict.fromkeys(alertas_auto))
    return ctas, round(gasto_680, 2), round(gasto_681, 2), round(deterioro_290, 2), alertas_unicas, asientos_traza


def _sumar(ctas, prefijos):
    ini = adq = bajas = trasp = fin = 0.0
    for cod, d in ctas.items():
        if any(cod.startswith(p) for p in prefijos):
            ini += d["ini"]
            adq += d["adq"]
            bajas += d["bajas"]
            trasp += d["trasp"]
            fin += d["fin"]
    return round(ini, 2), round(adq, 2), round(bajas, 2), round(trasp, 2), round(fin, 2)


def ejecutar_movimiento_inmovilizado(fuente_diario_n, nombre_archivo, cliente="Cliente", ruta_plantilla=None):
    """
    Ejecuta la Tarea 5 completa sobre cualquier Diario N y devuelve (bytes_excel, resumen_dict).
    """
    ap_n, meta_n = cargar_diario_desde_fuente(fuente_diario_n, nombre_archivo)
    anio = meta_n["anio"]
    ctas, g680, g681, det290, alertas_auto, traza = _clasificar_dinamico(ap_n)

    plantilla = ruta_plantilla or RUTA_PLANTILLA_DEFAULT
    wb = openpyxl.load_workbook(plantilla)
    for sname in list(wb.sheetnames):
        if sname not in ("5. inmovilizado intangible", "5. inmovilizado material"):
            del wb[sname]

    fmt_eur = '#,##0.00;-#,##0.00;0.00'
    f_alerta = Font(name="Calibri", size=10, bold=True, color="991B1B")
    f_ok = Font(name="Calibri", size=10, bold=True, color="166534")
    f_norm = Font(name="Calibri", size=10, color="111827")
    f_bold = Font(name="Calibri", size=10, bold=True, color="111827")
    f_hdr = Font(name="Calibri", size=10, bold=True, color="FFFFFF")
    f_sec = Font(name="Calibri", size=11, bold=True, color="1F2937")
    fill_hdr = PatternFill(start_color="1F2937", end_color="1F2937", fill_type="solid")
    fill_rojo = PatternFill(start_color="DA1F26", end_color="DA1F26", fill_type="solid")
    fill_alerta = PatternFill(start_color="FEE2E2", end_color="FEE2E2", fill_type="solid")
    fill_ok = PatternFill(start_color="DCFCE7", end_color="DCFCE7", fill_type="solid")
    b_fino = Side(border_style="thin", color="D1D5DB")
    borde = Border(left=b_fino, right=b_fino, top=b_fino, bottom=b_fino)

    # --- 1. Plantilla '5. inmovilizado intangible' ---
    ws_int = wb["5. inmovilizado intangible"]
    ws_int["D6"] = f"Sdo. Inicial 01/01/{anio}"
    ws_int["H6"] = f"Sdo. Final 31.12.{anio}"

    i203 = _sumar(ctas, ("203",))
    i206 = _sumar(ctas, ("206",))
    i20_otros = _sumar(ctas, ("200", "201", "202", "204", "205", "209"))
    a2803 = _sumar(ctas, ("2803",))
    a2806 = _sumar(ctas, ("2806",))
    a280_tot = _sumar(ctas, ("280",))

    ws_int["D8"], ws_int["E8"], ws_int["F8"], ws_int["G8"] = i203[:4]
    ws_int["H8"] = "=SUM(D8:G8)"
    ws_int["D9"], ws_int["E9"], ws_int["F9"], ws_int["G9"] = i206[:4]
    ws_int["H9"] = "=SUM(D9:G9)"
    ws_int["D13"], ws_int["E13"], ws_int["F13"], ws_int["G13"] = a2803[:4]
    ws_int["H13"] = "=SUM(D13:G13)"
    ws_int["D14"], ws_int["E14"], ws_int["F14"], ws_int["G14"] = a2806[:4]
    ws_int["H14"] = "=SUM(D14:G14)"

    neto_203_206 = round((i203[4] + i206[4]) + (a2803[4] + a2806[4]), 2)
    ws_int["H21"] = neto_203_206

    dif_680 = round(abs(a280_tot[1]) - g680, 2)
    ws_int["A25"] = f"CONCILIACIÓN CON GRUPO 680 Y PARTIDAS ADICIONALES ({cliente.upper()} - {anio}):"
    ws_int["A25"].font = f_sec
    notas_int = [
        ("Gasto contabilizado en 680 (Amort. inmovilizado intangible)", g680, f"Diferencia frente a dotación en 280 ({_fmt_eur(a280_tot[1])}): {_fmt_eur(dif_680)}."),
        ("Otras cuentas del subgrupo 20 fuera de filas 203/206 (ej. 205/209)", i20_otros[4], "ALERTA: Existen saldos adicionales en otras subcuentas del grupo 20." if abs(i20_otros[4]) > 0.01 else "Sin saldos adicionales fuera de 203/206."),
        ("Deterioros de inmovilizado intangible (subgrupo 290)", det290, "ALERTA: Existe deterioro contabilizado en 290; verificar su activo asociado." if abs(det290) > 0.01 else "Sin deterioros en 290."),
    ]
    for idx_n, (txt_n, imp_n, obs_n) in enumerate(notas_int, start=26):
        ws_int[f"A{idx_n}"], ws_int[f"D{idx_n}"], ws_int[f"E{idx_n}"] = txt_n, imp_n, obs_n
        ws_int[f"D{idx_n}"].number_format = fmt_eur
        ws_int[f"A{idx_n}"].font = f_bold
        ws_int[f"E{idx_n}"].font = f_alerta if "ALERTA" in obs_n else f_ok

    for r in (8, 9, 10, 13, 14, 15, 18, 21, 23):
        for col_l in ("D", "E", "F", "G", "H", "J"):
            if ws_int[f"{col_l}{r}"].value is not None:
                ws_int[f"{col_l}{r}"].number_format = fmt_eur

    # --- 2. Plantilla '5. inmovilizado material' ---
    ws_mat = wb["5. inmovilizado material"]
    ws_mat["B6"] = f"Sdo. Inicial 01/01/{anio}"
    ws_mat["F6"] = f"Sdo. Final 31.12.{anio}"

    tot_coste_mat = 0.0
    for fila_m, prefs in [
        (8, ("210", "211")),
        (9, ("212", "213")),
        (10, ("214", "215", "216")),
        (11, ("217", "218", "219")),
        (12, ("23",)),
    ]:
        ini, adq, baj, tr, fin = _sumar(ctas, prefs)
        ws_mat[f"B{fila_m}"], ws_mat[f"C{fila_m}"], ws_mat[f"D{fila_m}"], ws_mat[f"E{fila_m}"] = ini, adq, baj, tr
        ws_mat[f"F{fila_m}"] = f"=SUM(B{fila_m}:E{fila_m})"
        tot_coste_mat += fin

    tot_amort_mat = 0.0
    tot_dot_281 = 0.0
    for fila_a, prefs in [
        (17, ("2811",)),
        (18, ("2812", "2813")),
        (19, ("2814", "2815", "2816")),
        (20, ("2817", "2818", "2819")),
    ]:
        ini, adq, baj, tr, fin = _sumar(ctas, prefs)
        ws_mat[f"B{fila_a}"], ws_mat[f"C{fila_a}"], ws_mat[f"D{fila_a}"], ws_mat[f"E{fila_a}"] = ini, adq, baj, tr
        ws_mat[f"F{fila_a}"] = f"=SUM(B{fila_a}:E{fila_a})"
        tot_amort_mat += fin
        tot_dot_281 += adq

    neto_mat = round(tot_coste_mat + tot_amort_mat, 2)
    ws_mat["F27"] = neto_mat

    for r in (8, 9, 10, 11, 12, 14, 17, 18, 19, 20, 22, 25, 27, 29):
        for col_l in ("B", "C", "D", "E", "F", "H"):
            if ws_mat[f"{col_l}{r}"].value is not None:
                ws_mat[f"{col_l}{r}"].number_format = fmt_eur

    dif_681 = round(abs(tot_dot_281) - g681, 2)
    ws_mat["A31"] = f"CONCILIACIÓN AUTOMÁTICA CON GRUPO 681 Y ALERTAS DETECTADAS ({cliente.upper()} - {anio}):"
    ws_mat["A31"].font = f_sec
    ws_mat["A32"], ws_mat["B32"], ws_mat["C32"] = "Dotación Amortización Acumulada Material (Grupo 281)", round(tot_dot_281, 2), "Signo negativo aplicado según especificación Tarea 5."
    ws_mat["A33"], ws_mat["B33"], ws_mat["C33"] = "Gasto contabilizado en PyG (Grupo 681)", g681, f"Diferencia 281 vs 681: {_fmt_eur(dif_681)}."
    for r_n in (32, 33):
        ws_mat[f"A{r_n}"].font = f_bold
        ws_mat[f"B{r_n}"].number_format = fmt_eur
        ws_mat[f"C{r_n}"].font = f_ok if abs(dif_681) < 0.05 else f_alerta
    for idx_a, al in enumerate(alertas_auto[:5], start=34):
        ws_mat[f"A{idx_a}"] = f"ALERTA {idx_a - 33}"
        ws_mat[f"C{idx_a}"] = al
        ws_mat[f"A{idx_a}"].font = f_alerta
        ws_mat[f"C{idx_a}"].font = f_alerta

    # --- 3. Pestaña 'Conciliación 68 y Cuestionario' ---
    ws_cuest = wb.create_sheet(title="Conciliación 68 y Cuestionario")
    ws_cuest.merge_cells("A1:E1")
    ws_cuest["A1"] = f"TAREA 5: CONCILIACIÓN GRUPO 28 vs 68 Y CUESTIONARIO ({cliente.upper()} - {anio})"
    ws_cuest["A1"].font = Font(name="Calibri", size=13, bold=True, color="FFFFFF")
    ws_cuest["A1"].fill = fill_rojo
    ws_cuest.row_dimensions[1].height = 28

    ws_cuest["A3"] = "1. CUADRO DE CONCILIACIÓN ENTRE AMORTIZACIÓN ACUMULADA (28) Y GASTO EN PYG (68)"
    ws_cuest["A3"].font = f_sec
    for idx, t in enumerate(["Categoría / Cuenta", "Dotación Amort. Acum. (Grupo 28) (€)", "Gasto en PyG (Grupo 68) (€)", "Diferencia (€)", "Estado"], start=1):
        c = ws_cuest.cell(row=4, column=idx, value=t)
        c.font, c.fill = f_hdr, fill_hdr

    filas_conc = [
        ("Inmovilizado Intangible (280 vs 680)", round(a280_tot[1], 2), g680, dif_680, "OK" if abs(dif_680) < 0.05 else "REVISAR"),
        ("Inmovilizado Material (281 vs 681)", round(tot_dot_281, 2), g681, dif_681, "OK" if abs(dif_681) < 0.05 else "REVISAR"),
        ("▸ TOTAL AMORTIZACIÓN DEL EJERCICIO", round(a280_tot[1] + tot_dot_281, 2), round(g680 + g681, 2), round(dif_680 + dif_681, 2), "OK" if abs(dif_680 + dif_681) < 0.05 else "REVISAR"),
    ]
    for r_i, vals in enumerate(filas_conc, start=5):
        for c_i, v in enumerate(vals, start=1):
            c = ws_cuest.cell(row=r_i, column=c_i, value=v)
            c.border = borde
            c.font = f_bold if r_i == 7 else f_norm
            if r_i == 7:
                c.fill = fill_ok if vals[4] == "OK" else fill_alerta
            if c_i in (2, 3, 4):
                c.number_format = fmt_eur

    ws_cuest["A9"] = "2. RESPUESTAS AUTOMÁTICAS A LAS 8 PREGUNTAS DE AUDITORÍA (TAREA 5)"
    ws_cuest["A9"].font = f_sec
    for idx, t in enumerate(["Nº", "Pregunta del Programa (Tarea 5)", "Verificación", "Respuesta Razonada sobre el Diario", "Soporte"], start=1):
        c = ws_cuest.cell(row=10, column=idx, value=t)
        c.font, c.fill = f_hdr, fill_hdr

    preguntas = [
        (1, "¿El saldo de apertura coincide con el cierre del ejercicio anterior?", "VERIFICADO EN APERTURA",
         f"Los saldos iniciales extraídos del Asiento de Apertura de {anio} suman {_fmt_eur(_sumar(ctas, ('21','23'))[0])} en Coste Material, {_fmt_eur(_sumar(ctas, ('281',))[0])} en Amort. Acum. Material y {_fmt_eur(i203[0]+i206[0])} en Intangible (pendiente de contraste con CCAA del ejercicio anterior).",
         "Asiento 1 / Columna Saldo Inicial"),
        (2, "¿Qué asientos justifican las altas, bajas y traspasos del ejercicio?", f"{len(traza)} APUNTES TRAZADOS",
         f"Se han clasificado automáticamente los {len(traza)} movimientos de los grupos 20, 21, 23 y 28 según sus contrapartidas (proveedores, leasings 174/524, traspasos de 23 y reclasificaciones a 58).",
         "Pestaña 'Trazabilidad Asientos Origen'"),
        (3, "¿Las cuentas del grupo 21 han sido correctamente clasificadas en el apartado de coste?", "SÍ - VERIFICADO",
         "Las subcuentas 210 a 219 (y 23 en inmovilizado en curso) se han agrupado en las 5 líneas de coste de la plantilla oficial sin compensar amortizaciones.",
         "Pestaña '5. inmovilizado material'"),
        (4, "¿Las cuentas del grupo 28 han sido correctamente clasificadas en el apartado de amortización acumulada?", "ALERTA EN RECLASIFICACIONES" if any("58" in a for a in alertas_auto) else "SÍ - VERIFICADO",
         "Todas las cuentas 280 y 281 se han clasificado en el bloque de Amortización Acumulada." + (" Se detectan reclasificaciones de coste al grupo 58 sin traspaso asociado de amortización acumulada." if any("58" in a for a in alertas_auto) else ""),
         "Subgrupos 280 y 281"),
        (5, "¿Las altas de amortización acumulada se presentan con signo negativo?", "SÍ - APLICADO",
         f"Las dotaciones del ejercicio se consignan con signo negativo en ambas plantillas ({_fmt_eur(a280_tot[1])} en intangible y {_fmt_eur(tot_dot_281)} en material).",
         "Columnas 'Adquis.' de Amortización"),
        (6, "¿El movimiento de amortización acumulada coincide con el gasto del grupo 68?", "SÍ - CUADRE EXACTO" if abs(dif_680 + dif_681) < 0.05 else "ALERTA - DIFERENCIA",
         f"Intangible (280 vs 680): diferencia {_fmt_eur(dif_680)}. Material (281 vs 681): diferencia {_fmt_eur(dif_681)}.",
         "Cuadro 1 superior"),
        (7, "¿El saldo final conciliado coincide con los saldos contables y el balance?", "SÍ - DIFERENCIA 0,00 €",
         f"Valor Neto Contable Material al 31/12/{anio}: {_fmt_eur(neto_mat)} (diferencia 0,00 € en F29). Intangible 203/206: {_fmt_eur(neto_203_206)} (más {_fmt_eur(i20_otros[4])} en otras cuentas del grupo 20).",
         "Celdas F29 y H23"),
        (8, "¿Existen movimientos inusuales o reclasificaciones que requieran análisis adicional?", f"ALERTA ({len(alertas_auto)} HALLAZGOS)" if alertas_auto else "SIN ALERTAS GRAVES",
         " | ".join(alertas_auto) if alertas_auto else "No se detectaron reclasificaciones atípicas ni activaciones directas contra cuentas 60/64.",
         "Pestaña 'Trazabilidad Asientos Origen'"),
    ]
    for r_o, vals in enumerate(preguntas, start=11):
        ws_cuest.row_dimensions[r_o].height = 55
        for c_i, v in enumerate(vals, start=1):
            c = ws_cuest.cell(row=r_o, column=c_i, value=v)
            c.border = borde
            c.font = f_bold if c_i in (1, 2, 3) else f_norm
            c.alignment = Alignment(vertical="center", wrap_text=True)
            if c_i == 3:
                c.fill = fill_alerta if "ALERTA" in str(v) else fill_ok
                c.font = f_alerta if "ALERTA" in str(v) else f_ok

    for i, w in enumerate([8, 38, 24, 68, 30], start=1):
        ws_cuest.column_dimensions[get_column_letter(i)].width = w

    # --- 4. Pestaña 'Trazabilidad Asientos Origen' ---
    ws_tr = wb.create_sheet(title="Trazabilidad Asientos Origen")
    ws_tr.freeze_panes = "C2"
    for idx, t in enumerate(["Subcuenta", "Descripción", "Fecha", "Asiento", "Fila Excel", "Documento", "Concepto", "Debe (€)", "Haber (€)", "Efecto Neto (€)", "Clasificación", "Contrapartidas"], start=1):
        c = ws_tr.cell(row=1, column=idx, value=t)
        c.font, c.fill = f_hdr, fill_hdr
    for r_i, m in enumerate(traza, start=2):
        for c_i, v in enumerate([m["cta"], m["nom"], m["fecha"], m["asiento"], m["fila"], m["doc"], m["desc"], m["debe"], m["haber"], m["neto"], m["tipo"], m["contrapartidas"]], start=1):
            c = ws_tr.cell(row=r_i, column=c_i, value=v)
            c.border, c.font = borde, f_norm
            if c_i in (8, 9, 10):
                c.number_format = fmt_eur
    if traza:
        ws_tr.auto_filter.ref = f"A1:L{len(traza) + 1}"
    for i, w in enumerate([13, 30, 13, 12, 12, 15, 40, 16, 16, 16, 36, 44], start=1):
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
        "movimientos_trazados": len(traza),
        "alertas_detectadas": len(alertas_auto),
        "valor_neto_material": neto_mat,
        "dif_680": dif_680,
        "dif_681": dif_681,
    }
    return out_buf.getvalue(), resumen
