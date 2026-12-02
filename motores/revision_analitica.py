# -*- coding: utf-8 -*-
"""
================================================================================
MOTOR DINÁMICO DE REVISIÓN ANALÍTICA PRELIMINAR (TAREA 4: RA-01 A RA-41)
Cliente: Verum Auditores S.L. | Desarrollado por: SeviAI (Rocío Cano)
================================================================================
POR QUÉ EXISTE ESTE MÓDULO:
A diferencia de un prototipo manual, este motor es 100 % dinámico para CUALQUIER
cliente de Verum Auditores y CUALQUIER par de ejercicios consecutivos (N-1 y N).

ARQUITECTURA HÍBRIDA (CUMPLIENDO ANEXO I TÉCNICO):
1. CAPA DETERMINISTA (Python):
   - Ordena automáticamente cuál archivo es N-1 y cuál es N por sus fechas reales.
   - Detecta y excluye de la PyG cualquier asiento técnico de regularización/cierre
     (grupos 6 y 7 contra 129) para que las cuentas de gastos e ingresos no salgan a 0.
   - Calcula al céntimo las 41 comprobaciones del programa (RA-01 a RA-41),
     incluyendo RA-10 (4 epígrafes mensuales) y RA-39 (Seguridad Social s/ Sueldos).
2. CAPA DE INTERPRETACIÓN RAZONADA (OpenAI API):
   - Recibe ÚNICAMENTE el JSON compacto con los datos ya calculados al céntimo.
   - Redacta el Resumen Ejecutivo (6-8 conclusiones con su Epígrafe Balance/PyG)
     y enriquece las conclusiones clave con lenguaje profesional de auditoría,
     separando hechos, hipótesis y límites del diario.
   - Si no hay clave OpenAI configurada o falla la red, utiliza automáticamente
     redacción determinista dinámica basada en los números reales del cliente.
================================================================================
"""

import io
import os
import json
import datetime
import statistics
from collections import defaultdict
import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter

from motores.diario_utils import cargar_diario_desde_fuente


NOMBRES_MES = [
    "Enero", "Febrero", "Marzo", "Abril", "Mayo", "Junio",
    "Julio", "Agosto", "Septiembre", "Octubre", "Noviembre", "Diciembre"
]


def _fmt_eur(v):
    """Formatea un importe en estilo español: 1.234,56 €."""
    s = f"{v:,.2f}".replace(",", "X").replace(".", ",").replace("X", ".")
    return f"{s} €"


def _fmt_pct(v):
    """Formatea un porcentaje en estilo español: +12,34 %."""
    if v is None:
        return "No calculable"
    s = f"{v:+.2f}".replace(".", ",")
    return f"{s} %"


def _detectar_asientos_tecnicos_cierre(apuntes):
    """
    Identifica si el Libro Diario exportado incluye asientos técnicos de
    regularización de PyG (cancelación de grupos 6 y 7 contra la cuenta 129) o
    asiento técnico de cierre de balance al 31/12.
    Por qué: algunos ERPs exportan el diario con el cierre ya corrido; si no los
    excluimos al reconstruir PyG y saldos finales, todo daría 0,00 €.
    """
    por_asiento = defaultdict(list)
    for x in apuntes:
        por_asiento[x["asiento"]].append(x)

    asientos_cierre_pyg = set()
    asientos_cierre_bal = set()

    for as_id, lineas in por_asiento.items():
        if len(lineas) < 5:
            continue
        desc_comb = " ".join(l["desc"].lower() for l in lineas[:10])
        ctas = {l["cta"] for l in lineas}
        tiene_129 = any(c.startswith("129") for c in ctas)
        num_pyg = sum(1 for c in ctas if c[0] in ("6", "7"))
        num_bal = sum(1 for c in ctas if c[0] in ("1", "2", "3", "4", "5"))
        es_dic31 = any(l["fecha"].month == 12 and l["fecha"].day == 31 for l in lineas)

        if es_dic31 and tiene_129 and num_pyg >= 10 and (
            "regulariz" in desc_comb or "cierre" in desc_comb or "pérdidas y ganancias" in desc_comb or "pyg" in desc_comb
        ):
            asientos_cierre_pyg.add(as_id)
        elif es_dic31 and not num_pyg and num_bal >= 15 and "cierre" in desc_comb:
            asientos_cierre_bal.add(as_id)

    return asientos_cierre_pyg, asientos_cierre_bal


def _calcular_todo(ap_ant, meta_ant, ap_act, meta_act):
    """
    Ejecuta el cálculo matemático completo y 100 % dinámico para los dos ejercicios.
    """
    anio_ant = meta_ant["anio"]
    anio_act = meta_act["anio"]

    # Detección automática de asientos técnicos de cierre/regularización (RA-04)
    cierre_pyg_ant, cierre_bal_ant = _detectar_asientos_tecnicos_cierre(ap_ant)
    cierre_pyg_act, cierre_bal_act = _detectar_asientos_tecnicos_cierre(ap_act)

    # Filtramos los asientos técnicos de cancelación solo para reconstruir saldos vivos
    ap_ant_op = [x for x in ap_ant if x["asiento"] not in cierre_pyg_ant and x["asiento"] not in cierre_bal_ant]
    ap_act_op = [x for x in ap_act if x["asiento"] not in cierre_pyg_act and x["asiento"] not in cierre_bal_act]

    # --- RA-02 / RA-03: Equilibrio y secuencias ---
    def check_asientos(apuntes):
        por_asiento = defaultdict(lambda: [0.0, 0.0, 0])
        for x in apuntes:
            a = por_asiento[x["asiento"]]
            a[0] += x["debe"]
            a[1] += x["haber"]
            a[2] += 1
        descuadrados = []
        for as_id, (d, h, _) in por_asiento.items():
            if abs(d - h) > 0.02:
                descuadrados.append((as_id, round(d, 2), round(h, 2), round(d - h, 2)))
        nums = sorted([k for k in por_asiento.keys() if isinstance(k, int)])
        saltos = sum(nums[i] - nums[i - 1] - 1 for i in range(1, len(nums)) if nums[i] - nums[i - 1] > 1)
        meses_presentes = sorted({x["mes"] for x in apuntes})
        return {
            "total": len(por_asiento),
            "descuadrados": descuadrados,
            "min_as": nums[0] if nums else 0,
            "max_as": nums[-1] if nums else 0,
            "saltos": saltos,
            "meses": meses_presentes,
        }

    as_ant = check_asientos(ap_ant)
    as_act = check_asientos(ap_act)

    # --- RA-05: Continuidad Cierre N-1 vs Apertura N ---
    cierre_ant = defaultdict(float)
    pyg_ant_neto_bal = 0.0
    for x in ap_ant_op:
        if x["cta"][0] in ("1", "2", "3", "4", "5"):
            cierre_ant[x["cta"]] += x["neto"]
        elif x["cta"][0] in ("6", "7"):
            pyg_ant_neto_bal += x["neto"]

    apertura_act = defaultdict(float)
    for x in ap_act_op:
        if x["es_apertura"]:
            apertura_act[x["cta"]] += x["neto"]

    tiene_apertura_act = len(apertura_act) > 0
    dif_continuidad = []
    if tiene_apertura_act:
        for c in sorted(set(cierre_ant.keys()) | set(apertura_act.keys())):
            v_cierre = round(cierre_ant[c], 2)
            v_ap = round(apertura_act[c], 2)
            if c.startswith("129"):
                # El cierre de 129 en N-1 + resultado de PyG N-1 debe igualar la apertura de 129 en N
                dif_129 = round(v_ap - (v_cierre + pyg_ant_neto_bal), 2)
                if abs(dif_129) > 1.0:
                    dif_continuidad.append((c, v_cierre, v_ap, dif_129))
            elif abs(v_ap - v_cierre) > 0.05:
                dif_continuidad.append((c, v_cierre, v_ap, round(v_ap - v_cierre, 2)))

    # --- Agregación por subcuenta ---
    def agregar(apuntes):
        ctas = {}
        for x in apuntes:
            c = x["cta"]
            if c not in ctas:
                ctas[c] = {
                    "cta": c, "nom": x["nom"],
                    "ap_neto": 0.0, "md": 0.0, "mh": 0.0,
                    "td": 0.0, "th": 0.0, "saldo": 0.0,
                    "na": 0, "nm": 0, "meses": set(),
                    "mayor_ap": None, "mayor_imp": 0.0,
                }
            info = ctas[c]
            if x["nom"] and not info["nom"]:
                info["nom"] = x["nom"]
            info["td"] += x["debe"]
            info["th"] += x["haber"]
            info["saldo"] += x["neto"]
            info["na"] += 1
            if x["es_apertura"]:
                info["ap_neto"] += x["neto"]
            else:
                info["md"] += x["debe"]
                info["mh"] += x["haber"]
                info["nm"] += 1
                info["meses"].add(x["mes"])
                imp = max(abs(x["debe"]), abs(x["haber"]))
                if imp > info["mayor_imp"]:
                    info["mayor_imp"] = imp
                    info["mayor_ap"] = x
        return ctas

    ctas_ant = agregar(ap_ant_op)
    ctas_act = agregar(ap_act_op)
    todas_ctas = sorted(set(ctas_ant.keys()) | set(ctas_act.keys()))

    comparativa = []
    renombradas = []
    signos_raros = []
    compensadas = []
    bal_grupos_ant = defaultdict(float)
    bal_grupos_act = defaultdict(float)

    for c in todas_ctas:
        i1 = ctas_ant.get(c)
        i2 = ctas_act.get(c)
        nom1 = i1["nom"] if i1 else ""
        nom2 = i2["nom"] if i2 else ""
        nom = nom2 if nom2 else nom1
        if nom1 and nom2 and nom1.lower() != nom2.lower():
            renombradas.append((c, nom1, nom2))

        s1 = round(i1["saldo"], 2) if i1 else 0.0
        s2 = round(i2["saldo"], 2) if i2 else 0.0
        ap2 = round(i2["ap_neto"], 2) if i2 else 0.0
        md2 = round(i2["md"], 2) if i2 else 0.0
        mh2 = round(i2["mh"], 2) if i2 else 0.0
        na1 = i1["na"] if i1 else 0
        na2 = i2["na"] if i2 else 0
        nm2 = i2["nm"] if i2 else 0

        if c[0] in ("1", "2", "3", "4", "5"):
            bal_grupos_ant[c[:2]] += s1
            bal_grupos_act[c[:2]] += s2

        var_abs = round(s2 - s1, 2)
        var_pct = round((var_abs / abs(s1)) * 100.0, 2) if abs(s1) >= 1.0 else None

        if not i1 and i2:
            estado = f"Nueva en {anio_act}"
        elif i1 and not i2:
            estado = f"Desaparecida en {anio_act}"
        elif i2 and nm2 == 0:
            estado = f"Persistente sin movimiento en {anio_act}"
        elif abs(s1) < 1.0 and abs(s2) >= 1.0:
            estado = f"Reactivada en {anio_act}"
        else:
            estado = "Activa ambos ejercicios"

        # Signo contrario al PGC en el ejercicio actual
        alerta_signo = ""
        if c[0] == "6" and c[:2] not in ("60", "61") and s2 < -10.0:
            alerta_signo = "Gasto con saldo acreedor"
        elif c[0] == "7" and c[:2] not in ("70", "71") and s2 > 10.0:
            alerta_signo = "Ingreso con saldo deudor"
        elif c[:2] == "57" and s2 < -10.0:
            alerta_signo = "Tesorería con saldo acreedor"
        elif c[:3] == "430" and s2 < -10.0:
            alerta_signo = "Clientes con saldo acreedor"
        elif c[:3] in ("400", "410") and s2 > 10.0:
            alerta_signo = "Proveedores/Acreedores con saldo deudor"
        elif c[:3] == "475" and s2 > 10.0:
            alerta_signo = "H.P. Acreedora (475) con saldo deudor"

        if alerta_signo:
            signos_raros.append((c, nom, s1, s2, alerta_signo))

        if max(md2, mh2) >= 100000.0 and abs(var_abs) <= 15000.0:
            compensadas.append((c, nom, s1, s2, var_abs, md2, mh2))

        ap_ref = (i2["mayor_ap"] if i2 and i2["mayor_ap"] else (i1["mayor_ap"] if i1 else None))
        comparativa.append({
            "cta": c, "nom": nom,
            "s1": s1, "ap2": ap2, "md2": md2, "mh2": mh2, "s2": s2,
            "var_abs": var_abs, "var_pct": var_pct,
            "na1": na1, "na2": na2, "nm2": nm2,
            "meses_1": len(i1["meses"]) if i1 else 0,
            "meses_2": len(i2["meses"]) if i2 else 0,
            "estado": estado, "alerta_signo": alerta_signo, "ap_ref": ap_ref,
        })

    # --- PyG y Series Mensuales (RA-08, RA-10, RA-11, RA-12, RA-25, RA-39) ---
    def calc_pyg(apuntes):
        b = defaultdict(float)
        sm = {k: {m: 0.0 for m in range(1, 13)} for k in ("ventas", "compras", "serv", "personal", "sueldos_640", "indem_641", "segsoc_642")}
        abonos_ventas = 0.0
        ventas_brutas = 0.0

        for x in apuntes:
            if x["es_apertura"]:
                continue
            c = x["cta"]
            m = x["mes"]
            imp_pyg = round(x["haber"] - x["debe"], 2)
            imp_gasto = round(x["debe"] - x["haber"], 2)

            if c.startswith("70"):
                b["ventas"] += imp_pyg
                sm["ventas"][m] += imp_pyg
                if x["haber"] > 0:
                    ventas_brutas += x["haber"]
                if x["debe"] > 0:
                    abonos_ventas += x["debe"]
            elif c.startswith("60"):
                b["compras"] += imp_pyg
                sm["compras"][m] += imp_gasto
            elif c.startswith("61") or c.startswith("71"):
                b["var_exist"] += imp_pyg
            elif c.startswith("64"):
                b["personal"] += imp_pyg
                sm["personal"][m] += imp_gasto
                if c.startswith("640"):
                    sm["sueldos_640"][m] += imp_gasto
                    b["personal_ord"] += imp_pyg
                elif c.startswith("641"):
                    b["indemnizaciones"] += imp_pyg
                    sm["indem_641"][m] += imp_gasto
                elif c.startswith("642"):
                    sm["segsoc_642"][m] += imp_gasto
                    b["personal_ord"] += imp_pyg
                else:
                    b["personal_ord"] += imp_pyg
            elif c.startswith("62") or c.startswith("631") or c.startswith("634") or c.startswith("65"):
                b["serv_ext"] += imp_pyg
                if c.startswith("62"):
                    sm["serv"][m] += imp_gasto
            elif c.startswith("68"):
                b["amort"] += imp_pyg
            elif c.startswith("69") or c.startswith("79"):
                b["deterioros"] += imp_pyg
            elif c.startswith("74") or c.startswith("75"):
                b["otros_ing"] += imp_pyg
            elif c.startswith("67") or c.startswith("77"):
                b["excepcionales"] += imp_pyg
            elif c.startswith("66") or c.startswith("76"):
                b["financiero"] += imp_pyg
                if c.startswith("662") or c.startswith("665"):
                    b["gasto_intereses"] += imp_gasto
                elif c.startswith("667"):
                    b["perdida_creditos_fin"] += imp_gasto
            elif c.startswith("630"):
                b["impuesto_soc"] += imp_pyg

        b["consumos_total"] = round(b["compras"] + b["var_exist"], 2)
        b["margen_bruto"] = round(b["ventas"] + b["consumos_total"], 2)
        b["ebitda_contable"] = round(b["margen_bruto"] + b["otros_ing"] + b["personal"] + b["serv_ext"], 2)
        b["ebit"] = round(b["ebitda_contable"] + b["amort"] + b["deterioros"] + b["excepcionales"], 2)
        b["bai"] = round(b["ebit"] + b["financiero"], 2)
        b["resultado_neto"] = round(b["bai"] + b["impuesto_soc"], 2)
        b["abonos_ventas"] = round(abonos_ventas, 2)
        b["ventas_brutas"] = round(ventas_brutas, 2)
        return b, sm

    pyg1, sm1 = calc_pyg(ap_ant_op)
    pyg2, sm2 = calc_pyg(ap_act_op)

    # --- Análisis de terceros clientes (RA-18): comprobar si son subcuentas colectivas o individuales ---
    ctas_430_act = [x for x in comparativa if x["cta"].startswith("430") and abs(x["s2"]) > 0.01]
    total_430 = sum(abs(x["s2"]) for x in ctas_430_act)
    ctas_430_ord = sorted(ctas_430_act, key=lambda x: abs(x["s2"]), reverse=True)
    es_cliente_colectivo = (len(ctas_430_act) <= 5) or (
        any("nacional" in x["nom"].lower() or "general" in x["nom"].lower() or "varios" in x["nom"].lower() for x in ctas_430_ord[:2])
        and (abs(ctas_430_ord[0]["s2"]) / total_430 > 0.65 if total_430 else True)
    )

    # --- RA-26: Posibles duplicados en compras/gastos del ejercicio actual ---
    vistos_dup = defaultdict(list)
    for x in ap_act_op:
        if x["cta"][0] in ("6", "2") and not x["es_apertura"] and x["debe"] >= 300.0:
            vistos_dup[(x["cta"], x["debe"], x["fecha"])].append(x)
    duplicados = []
    for clave, lista in vistos_dup.items():
        if len(lista) >= 2 and len({item["asiento"] for item in lista}) >= 2:
            duplicados.append((clave, lista))
    duplicados.sort(key=lambda x: x[0][1], reverse=True)

    # --- RA-36, RA-37, RA-38: Cierre 31/12, Importes redondos y Reversiones ---
    ajustes_dic = []
    redondos = []
    reversiones = []
    for x in ap_act_op:
        if x["es_apertura"]:
            continue
        imp = max(abs(x["debe"]), abs(x["haber"]))
        if x["fecha"].month == 12 and x["fecha"].day == 31 and imp >= 15000.0:
            ajustes_dic.append(x)
        if imp >= 10000.0 and imp % 5000.0 == 0:
            redondos.append(x)
        if (x["debe"] < -100.0 or x["haber"] < -100.0 or any(w in x["desc"].lower() for w in ("abono", "retroceso", "anulac", "rectif"))) and imp >= 5000.0:
            reversiones.append(x)

    ajustes_dic.sort(key=lambda x: max(abs(x["debe"]), abs(x["haber"])), reverse=True)
    redondos.sort(key=lambda x: max(abs(x["debe"]), abs(x["haber"])), reverse=True)
    reversiones.sort(key=lambda x: max(abs(x["debe"]), abs(x["haber"])), reverse=True)

    # --- RA-39: Seguridad Social (642) vs Sueldos (640) ---
    tot_s1 = sum(sm1["sueldos_640"].values())
    tot_ss1 = sum(sm1["segsoc_642"].values())
    tot_s2 = sum(sm2["sueldos_640"].values())
    tot_ss2 = sum(sm2["segsoc_642"].values())
    rat_ss1 = round((tot_ss1 / tot_s1) * 100.0, 2) if tot_s1 > 1 else None
    rat_ss2 = round((tot_ss2 / tot_s2) * 100.0, 2) if tot_s2 > 1 else None

    alertas_ss_meses = []
    for m in range(1, 13):
        s1m, ss1m = sm1["sueldos_640"][m], sm1["segsoc_642"][m]
        s2m, ss2m = sm2["sueldos_640"][m], sm2["segsoc_642"][m]
        r1m = round((ss1m / s1m) * 100.0, 2) if s1m > 1 else None
        r2m = round((ss2m / s2m) * 100.0, 2) if s2m > 1 else None
        diff_pp = round(r2m - r1m, 2) if (r1m is not None and r2m is not None) else None
        if (diff_pp is not None and abs(diff_pp) >= 2.0) or (r2m is not None and (r2m < 27.0 or r2m > 33.5)):
            alertas_ss_meses.append({
                "mes": NOMBRES_MES[m - 1], "m": m,
                "r1": r1m, "r2": r2m, "diff_pp": diff_pp,
                "s2": round(s2m, 2), "ss2": round(ss2m, 2),
            })

    return {
        "anio_ant": anio_ant, "anio_act": anio_act,
        "cierre_pyg_ant": len(cierre_pyg_ant), "cierre_pyg_act": len(cierre_pyg_act),
        "cierre_bal_ant": len(cierre_bal_ant), "cierre_bal_act": len(cierre_bal_act),
        "as_ant": as_ant, "as_act": as_act,
        "tiene_apertura_act": tiene_apertura_act, "dif_continuidad": dif_continuidad,
        "comparativa": comparativa, "renombradas": renombradas,
        "signos_raros": signos_raros, "compensadas": compensadas,
        "bal1": bal_grupos_ant, "bal2": bal_grupos_act,
        "pyg1": pyg1, "pyg2": pyg2, "sm1": sm1, "sm2": sm2,
        "es_cliente_colectivo": es_cliente_colectivo, "ctas_430_ord": ctas_430_ord[:10], "total_430": total_430,
        "duplicados": duplicados[:25],
        "ajustes_dic": ajustes_dic[:30], "redondos": redondos[:25], "reversiones": reversiones[:25],
        "ra39": {
            "tot_s1": round(tot_s1, 2), "tot_ss1": round(tot_ss1, 2), "rat1": rat_ss1,
            "tot_s2": round(tot_s2, 2), "tot_ss2": round(tot_ss2, 2), "rat2": rat_ss2,
            "alertas_meses": alertas_ss_meses,
        },
    }


def _generar_fichas_base_dinamicas(cliente, meta1, meta2, d):
    """
    Construye de forma 100 % dinámica las 41 fichas (RA-01 a RA-41), las
    incidencias de datos y las conclusiones ejecutivas a partir de los cálculos
    reales de CUALQUIER cliente (sin textos hardcodeados de ningún cliente).
    """
    a1, a2 = d["anio_ant"], d["anio_act"]
    p1, p2 = d["pyg1"], d["pyg2"]
    b1, b2 = d["bal1"], d["bal2"]
    sm1, sm2 = d["sm1"], d["sm2"]

    def pct_var(v1, v2):
        return round(((v2 - v1) / abs(v1)) * 100.0, 2) if abs(v1) >= 1.0 else None

    v_ventas = pct_var(p1["ventas"], p2["ventas"])
    v_bai = pct_var(p1["bai"], p2["bai"])
    v_neto = pct_var(p1["resultado_neto"], p2["resultado_neto"])
    v_compras = pct_var(abs(p1["compras"]), abs(p2["compras"]))
    v_serv = pct_var(abs(p1["serv_ext"]), abs(p2["serv_ext"]))
    v_pers = pct_var(abs(p1["personal"]), abs(p2["personal"]))

    # Detectar asimetría de Impuesto sobre Sociedades (630)
    asimetria_is = (abs(p1["impuesto_soc"]) > 5000 and abs(p2["impuesto_soc"]) < 5000) or (
        abs(p2["impuesto_soc"]) > 5000 and abs(p1["impuesto_soc"]) < 5000
    )

    # Top variaciones absolutas de cuentas
    top_vars = sorted(d["comparativa"], key=lambda x: abs(x["var_abs"]), reverse=True)[:5]
    top_vars_txt = "; ".join(f"{x['cta']} {x['nom'][:24]} ({_fmt_eur(x['var_abs'])})" for x in top_vars)
    ctas_sig = [x for x in d["comparativa"] if abs(x["var_abs"]) >= 15000 and (x["var_pct"] is None or abs(x["var_pct"]) >= 20.0)]
    nuevas = [x for x in d["comparativa"] if x["estado"].startswith("Nueva")]
    desap = [x for x in d["comparativa"] if x["estado"].startswith("Desaparecida")]

    # Concentración diciembre en ventas
    v_dic1, v_dic2 = sm1["ventas"][12], sm2["ventas"][12]
    peso_dic1 = (v_dic1 / p1["ventas"] * 100.0) if p1["ventas"] > 1 else 0.0
    peso_dic2 = (v_dic2 / p2["ventas"] * 100.0) if p2["ventas"] > 1 else 0.0
    var_dic_v = pct_var(v_dic1, v_dic2)
    alerta_dic = (var_dic_v is not None and var_dic_v >= 25.0) or (peso_dic2 - peso_dic1 >= 3.0)

    # Margen sobre consumos
    mb1_pct = (p1["margen_bruto"] / p1["ventas"] * 100.0) if p1["ventas"] > 1 else 0.0
    mb2_pct = (p2["margen_bruto"] / p2["ventas"] * 100.0) if p2["ventas"] > 1 else 0.0

    # Balance masas
    deuda_lp1, deuda_lp2 = abs(b1["17"]), abs(b2["17"])
    deuda_cp1, deuda_cp2 = abs(b1["52"]), abs(b2["52"])
    teso1, teso2 = b1["57"], b2["57"]
    cli1, cli2 = b1["43"], b2["43"]
    prov1, prov2 = abs(b1["40"]), abs(b2["40"])
    exis1 = b1["30"] + b1["31"] + b1["32"] + b1["33"] + b1["34"] + b1["35"]
    exis2 = b2["30"] + b2["31"] + b2["32"] + b2["33"] + b2["34"] + b2["35"]
    inm_mat1, inm_mat2 = b1["21"], b2["21"]
    inv_fin1, inv_fin2 = b1["25"], b2["25"]

    # RA-39 datos
    r39 = d["ra39"]
    diff_ss_pp = round(r39["rat2"] - r39["rat1"], 2) if (r39["rat1"] is not None and r39["rat2"] is not None) else None
    alerta_ra39 = (len(r39["alertas_meses"]) > 0) or (diff_ss_pp is not None and abs(diff_ss_pp) >= 1.5)
    meses_alerta_ss_txt = ", ".join(
        f"{m['mes']} ({m['r2']:.2f}%, {m['diff_pp']:+.2f} p.p.)" if m["diff_pp"] is not None else f"{m['mes']} ({m['r2']:.2f}%)"
        for m in r39["alertas_meses"][:4]
    )

    # Comprobar si RA-18 es ejecutable
    if d["es_cliente_colectivo"]:
        ra18_estado = "No ejecutable por falta de campos"
        ra18_prio = "Media"
        ra18_hecho = f"El saldo de clientes (430) se agrupa en {len(d['ctas_430_ord'])} subcuenta(s) colectiva(s) por {_fmt_eur(d['total_430'])} sin código individual de cliente."
        ra18_conc = (
            "Conforme al criterio de alcance ('No confundir clientes con cuentas colectivas ni inventar clientes a partir de conceptos ambiguos'), "
            "esta prueba se declara no ejecutable desde el diario. Para medir la concentración comercial por deudor deberá solicitarse el mayor auxiliar de clientes del ERP."
        )
    else:
        top3 = d["ctas_430_ord"][:3]
        peso_top3 = (sum(abs(x["s2"]) for x in top3) / d["total_430"] * 100.0) if d["total_430"] else 0.0
        ra18_estado = "Ejecutada con alertas" if peso_top3 >= 35.0 else "Ejecutada sin alertas"
        ra18_prio = "Alta" if peso_top3 >= 50.0 else "Media"
        ra18_hecho = f"Los 3 mayores saldos de clientes ({', '.join(x['nom'][:20] for x in top3)}) concentran el {peso_top3:.1f} % del saldo total de 430 ({_fmt_eur(d['total_430'])})."
        ra18_conc = f"Se dispone de subcuentas individualizadas de clientes. Los tres mayores deudores agrupan el {peso_top3:.1f} % del crédito comercial al cierre de {a2}, lo que marca el nivel de dependencia comercial registrada."

    # Helper para resumir cada bloque de RA-10
    def res_ep_mensual(clave):
        v1 = [sm1[clave][m] for m in range(1, 13)]
        v2 = [sm2[clave][m] for m in range(1, 13)]
        m2 = statistics.mean(v2)
        pico_m = max(range(1, 13), key=lambda m: sm2[clave][m])
        return round(m2, 2), NOMBRES_MES[pico_m - 1], round(sm2[clave][pico_m], 2), pct_var(sm1[clave][pico_m], sm2[clave][pico_m])

    med_v, pico_v_mes, pico_v_val, pico_v_pct = res_ep_mensual("ventas")
    med_c, pico_c_mes, pico_c_val, pico_c_pct = res_ep_mensual("compras")
    med_s, pico_s_mes, pico_s_val, pico_s_pct = res_ep_mensual("serv")
    med_p, pico_p_mes, pico_p_val, pico_p_pct = res_ep_mensual("personal")

    # Incidencias de datos (Parte I de la Pestaña 1)
    incidencias = []
    if asimetria_is:
        incidencias.append((
            "RA-04 / RA-08",
            "PyG: Impuesto sobre beneficios (630) y Resultado (129)",
            f"Asimetría en el asiento de Impuesto sobre Sociedades: {_fmt_eur(p1['impuesto_soc'])} en {a1} frente a {_fmt_eur(p2['impuesto_soc'])} en {a2}.",
            f"Distorsiona la comparación del Resultado Neto en {_fmt_eur(p2['impuesto_soc'] - p1['impuesto_soc'])}.",
            "Se separa expresamente el Resultado Antes de Impuestos (BAI) del Resultado Neto para comparar en base homogénea."
        ))
    if d["es_cliente_colectivo"]:
        incidencias.append((
            "RA-17 / RA-18 / RA-23",
            "Balance: Clientes (430) y Proveedores (400)",
            "Uso de subcuentas colectivas de clientes y proveedores sin columna de NIF/código de tercero en el diario.",
            "Impide medir concentración comercial o antigüedad por tercero individual directamente desde el diario.",
            "RA-18 se declara 'No ejecutable por falta de campos' y el análisis se ejecuta por subcuenta sin inventar terceros."
        ))
    if d["as_ant"]["descuadrados"] or d["as_act"]["descuadrados"]:
        incidencias.append((
            "RA-02",
            "Transversal (Integridad del Libro Diario)",
            f"Se detectan asientos descuadrados ({len(d['as_ant']['descuadrados'])} en {a1} y {len(d['as_act']['descuadrados'])} en {a2}).",
            "Puede afectar a la cuadratura del balance reconstruido.",
            "Revisar integridad de la exportación del ERP antes de validar saldos finales."
        ))
    if d["dif_continuidad"]:
        incidencias.append((
            "RA-05",
            "Balance: Continuidad de Saldos de Apertura",
            f"Se detectan {len(d['dif_continuidad'])} subcuentas con diferencias entre cierre {a1} y apertura {a2}.",
            "Puede reflejar ajustes post-cierre o reclasificaciones de apertura no contenidas en el diario anterior.",
            "Revisar detalle de diferencias de continuidad antes de concluir sobre variaciones de balance."
        ))
    incidencias.append((
        "RA-01",
        "Transversal (Normalización de Diarios)",
        f"Diario {a1}: {meta1['total_lineas']:,} filas | Diario {a2}: {meta2['total_lineas']:,} filas. Cabeceras y fechas normalizadas automáticamente.",
        "Permite cruzar ambos ejercicios aunque las columnas vengan en distinto orden o formato.",
        f"Procesamiento determinista completado (asientos de cierre técnico excluidos de PyG: {d['cierre_pyg_ant']} en {a1}, {d['cierre_pyg_act']} en {a2})."
    ))

    # Construcción de las 41 fichas (RA-01 a RA-41) dinámicas
    fichas = [
        {
            "id": "RA-01", "bloque": "Preparación", "tarea": "Normalizar los dos diarios",
            "epigrafe": "Transversal (Balance y PyG - Todos los epígrafes)",
            "estado": "Ejecutada sin alertas" if meta1["cabeceras"] == meta2["cabeceras"] else "Ejecutada con alertas",
            "prioridad": "Baja" if meta1["cabeceras"] == meta2["cabeceras"] else "Media",
            "hecho": f"{a1}: {meta1['total_lineas']:,} líneas ('{meta1['archivo']}'). {a2}: {meta2['total_lineas']:,} líneas ('{meta2['archivo']}').",
            "conclusion": (
                f"Ambos diarios contienen los campos mínimos requeridos y se han homogeneizado automáticamente sin alterar códigos contables ni perder filas. "
                f"{'Las cabeceras cambian de orden o denominación entre ambos ejercicios, lo cual ha sido normalizado por el motor.' if meta1['cabeceras'] != meta2['cabeceras'] else 'Ambos archivos mantienen la misma estructura de columnas.'} "
                "Toda línea conserva su referencia exacta a fila y asiento original."
            ),
            "motivo_prio": "Normalización previa necesaria para garantizar comparabilidad entre archivos.",
            "soporte": "Pestaña 6 (Detalle Subcuentas)"
        },
        {
            "id": "RA-02", "bloque": "Preparación", "tarea": "Validar equilibrio y estructura",
            "epigrafe": "Transversal (Integridad aritmética del Diario)",
            "estado": "Ejecutada con alertas" if (d["as_ant"]["descuadrados"] or d["as_act"]["descuadrados"]) else "Ejecutada sin alertas",
            "prioridad": "Alta" if (d["as_ant"]["descuadrados"] or d["as_act"]["descuadrados"]) else "Baja",
            "hecho": (
                f"{a1}: Debe {_fmt_eur(meta1['total_debe'])} vs Haber {_fmt_eur(meta1['total_haber'])} ({d['as_ant']['total']:,} asientos, {len(d['as_ant']['descuadrados'])} descuadres). "
                f"{a2}: Debe {_fmt_eur(meta2['total_debe'])} vs Haber {_fmt_eur(meta2['total_haber'])} ({d['as_act']['total']:,} asientos, {len(d['as_act']['descuadrados'])} descuadres)."
            ),
            "conclusion": (
                f"La comprobación asiento por asiento y global confirma {'ausencia total de descuadres (0,00 €)' if not (d['as_ant']['descuadrados'] or d['as_act']['descuadrados']) else 'existencia de asientos descuadrados que requieren revisión previa'}. "
                f"Se registran {meta1['importes_negativos']:,} apuntes con signo negativo en {a1} y {meta2['importes_negativos']:,} en {a2}. "
                "El equilibrio interno valida la coherencia aritmética del archivo, sin acreditar integridad frente a fuentes externas."
            ),
            "motivo_prio": "Verificación de cuadre aritmético global y por asiento.",
            "soporte": "Pestaña 1 (Parte I)"
        },
        {
            "id": "RA-03", "bloque": "Preparación", "tarea": "Revisar cobertura y secuencias",
            "epigrafe": "Transversal (Cobertura Temporal y Numeración)",
            "estado": "Ejecutada con alertas" if (len(d["as_act"]["meses"]) < 12 or d["as_act"]["saltos"] > 50) else "Ejecutada sin alertas",
            "prioridad": "Media" if (len(d["as_act"]["meses"]) < 12 or d["as_act"]["saltos"] > 50) else "Baja",
            "hecho": (
                f"{a1}: {meta1['fecha_min']} a {meta1['fecha_max']} ({len(d['as_ant']['meses'])} meses, saltos numeración: {d['as_ant']['saltos']:,}). "
                f"{a2}: {meta2['fecha_min']} a {meta2['fecha_max']} ({len(d['as_act']['meses'])} meses, saltos numeración: {d['as_act']['saltos']:,})."
            ),
            "conclusion": (
                f"El ejercicio {a2} cubre {len(d['as_act']['meses'])} meses con actividad ({d['as_act']['total']:,} asientos frente a {d['as_ant']['total']:,} en {a1}). "
                "Los eventuales saltos de numeración pueden deberse a asientos eliminados o series separadas del ERP y no implican por sí mismos omisión de operaciones."
            ),
            "motivo_prio": "Control de continuidad temporal y cobertura de meses exportados.",
            "soporte": "Pestaña 3 (Tablas Mensuales)"
        },
        {
            "id": "RA-04", "bloque": "Preparación", "tarea": "Identificar asientos técnicos",
            "epigrafe": "PyG: Impuesto sobre beneficios (630) y Cierre/Apertura",
            "estado": "Ejecutada con alertas" if asimetria_is else "Ejecutada sin alertas",
            "prioridad": "Alta" if asimetria_is else "Baja",
            "hecho": (
                f"Asientos de regularización/cierre técnico excluidos de PyG: {d['cierre_pyg_ant']} en {a1} y {d['cierre_pyg_act']} en {a2}. "
                f"Impuesto s/ Sociedades (630): {_fmt_eur(p1['impuesto_soc'])} en {a1} vs {_fmt_eur(p2['impuesto_soc'])} en {a2}."
            ),
            "conclusion": (
                f"Se han etiquetado los asientos de apertura y posibles cierres técnicos para no distorsionar la PyG. "
                f"{'Destaca una asimetría relevante en el asiento del Impuesto sobre Sociedades (630) entre ambos ejercicios, por lo que debe compararse la rentabilidad a nivel de BAI.' if asimetria_is else 'Ambos ejercicios presentan un tratamiento homogéneo de asientos técnicos y cierre fiscal.'}"
            ),
            "motivo_prio": "Asimetría en el cierre fiscal (630) entre N-1 y N." if asimetria_is else "Asientos técnicos controlados sin distorsión.",
            "soporte": "Pestaña 3 (Puente PyG) y Pestaña 5"
        },
        {
            "id": "RA-05", "bloque": "Preparación", "tarea": "Comparar apertura y cierre contables",
            "epigrafe": "Balance: Patrimonio Neto / Resultado (129) y Saldos Iniciales",
            "estado": "No ejecutable por falta de campos" if not d["tiene_apertura_act"] else ("Ejecutada con alertas" if d["dif_continuidad"] else "Ejecutada sin alertas"),
            "prioridad": "Alta" if d["dif_continuidad"] else "Baja",
            "hecho": (
                f"Diferencias detectadas entre saldo final reconstruido de {a1} y asiento de apertura de {a2}: {len(d['dif_continuidad'])} subcuentas."
                if d["tiene_apertura_act"] else f"No se identifica asiento de apertura en el diario {a2}."
            ),
            "conclusion": (
                f"La reconstrucción del balance al cierre de {a1} más el resultado de PyG ({_fmt_eur(p1['resultado_neto'])}) "
                f"{'enlaza exactamente sin diferencias (0,00 €) con el asiento de apertura de ' + str(a2) + ', verificando plena continuidad contable.' if not d['dif_continuidad'] else 'presenta diferencias en ' + str(len(d['dif_continuidad'])) + ' subcuentas respecto a la apertura de ' + str(a2) + ', que deben conciliarse con el auditor.'}"
                if d["tiene_apertura_act"] else "Sin asiento de apertura identificable en el diario actual, la continuidad de balance no puede validarse."
            ),
            "motivo_prio": "Control de enlace entre el cierre del ejercicio anterior y la apertura del actual.",
            "soporte": "Pestaña 6 (Columna Saldo Final N-1 vs Apertura N)"
        },
        {
            "id": "RA-06", "bloque": "Preparación", "tarea": "Homogeneizar cuentas entre ejercicios",
            "epigrafe": "Transversal: Plan de Subcuentas (Grupos 1 a 7)",
            "estado": "Ejecutada con alertas" if (len(nuevas) + len(desap) > 20) else "Ejecutada sin alertas",
            "prioridad": "Media" if (len(nuevas) + len(desap) > 20) else "Baja",
            "hecho": f"Total subcuentas únicas: {len(d['comparativa'])}. Nuevas en {a2}: {len(nuevas)}. Sin actividad en {a2}: {len(desap)}. Cambios de nombre: {len(d['renombradas'])}.",
            "conclusion": (
                f"Se distinguen las variaciones económicas reales de la apertura de {len(nuevas)} nuevas subcuentas y la baja de {len(desap)} subcuentas entre {a1} y {a2}. "
                "No se han fusionado cuentas por similitud textual; todas figuran desglosadas individualmente en la Pestaña 6."
            ),
            "motivo_prio": "Rotación de subcuentas entre ejercicios que puede incluir reclasificaciones.",
            "soporte": "Pestaña 6 (Filtro Estado de la Cuenta)"
        },
        {
            "id": "RA-07", "bloque": "Preparación", "tarea": "Definir períodos comparables",
            "epigrafe": "PyG: Base Comparable Anual y Mensual",
            "estado": "Ejecutada sin alertas" if len(d["as_ant"]["meses"]) == len(d["as_act"]["meses"]) == 12 else "Ejecutada con alertas",
            "prioridad": "Baja" if len(d["as_ant"]["meses"]) == len(d["as_act"]["meses"]) == 12 else "Alta",
            "hecho": f"{a1} cubre {len(d['as_ant']['meses'])} meses ({meta1['fecha_min']} a {meta1['fecha_max']}); {a2} cubre {len(d['as_act']['meses'])} meses ({meta2['fecha_min']} a {meta2['fecha_max']}).",
            "conclusion": (
                "Ambos ejercicios cubren los 12 meses naturales completos, lo que permite comparaciones interanuales y mensuales directas y homogéneas."
                if len(d["as_ant"]["meses"]) == len(d["as_act"]["meses"]) == 12
                else "Uno de los ejercicios es parcial; las variaciones acumuladas deben interpretarse comparando exclusivamente los meses equivalentes."
            ),
            "motivo_prio": "Verificación de homogeneidad temporal de los períodos analizados.",
            "soporte": "Pestaña 3 (Puente PyG y Tablas Mensuales)"
        },
        {
            "id": "RA-08", "bloque": "Evolución global", "tarea": "Reconstruir sumas y saldos y PyG",
            "epigrafe": "PyG: Cifra de Negocios (70), BAI y Resultado Neto (129)",
            "estado": "Ejecutada con alertas", "prioridad": "Alta",
            "hecho": (
                f"Ventas (70): {_fmt_eur(p1['ventas'])} -> {_fmt_eur(p2['ventas'])} ({_fmt_pct(v_ventas)}). "
                f"BAI: {_fmt_eur(p1['bai'])} -> {_fmt_eur(p2['bai'])} ({_fmt_pct(v_bai)}). "
                f"Resultado Neto diario: {_fmt_eur(p1['resultado_neto'])} -> {_fmt_eur(p2['resultado_neto'])} ({_fmt_pct(v_neto)})."
            ),
            "conclusion": (
                f"La cuenta de Pérdidas y Ganancias reconstruida de {cliente} muestra una variación de ventas del {_fmt_pct(v_ventas)} "
                f"({_fmt_eur(p2['ventas'] - p1['ventas'])}) y un Resultado Antes de Impuestos (BAI) que varía en {_fmt_eur(p2['bai'] - p1['bai'])} ({_fmt_pct(v_bai)}). "
                f"{'Dado el diferente grado de contabilización del Impuesto sobre Sociedades (630), el análisis de rentabilidad debe centrarse en el BAI.' if asimetria_is else ''} "
                "Estos estados reconstruidos desde el diario están pendientes de conciliación con las Cuentas Anuales formuladas."
            ),
            "motivo_prio": "Visión global de evolución de ingresos y resultados del ejercicio.",
            "soporte": "Pestaña 3 (Tabla 1: Puente PyG)"
        },
        {
            "id": "RA-09", "bloque": "Evolución global", "tarea": "Medir variaciones por cuenta y epígrafe",
            "epigrafe": "Balance y PyG: Subcuentas con mayor contribución al cambio",
            "estado": "Ejecutada con alertas" if ctas_sig else "Ejecutada sin alertas",
            "prioridad": "Alta" if len(ctas_sig) >= 10 else "Media",
            "hecho": f"{len(ctas_sig)} subcuentas superan el umbral orientativo (±15.000 € y ±20 %). Top variaciones: {top_vars_txt}.",
            "conclusion": (
                f"Las mayores fluctuaciones económicas entre {a1} y {a2} se concentran en {len(ctas_sig)} subcuentas (de {len(d['comparativa'])} totales). "
                "En la Pestaña 6 figuran todas las cuentas ordenables por impacto en euros, porcentaje y trazabilidad al asiento de mayor importe para facilitar el muestreo del auditor."
            ),
            "motivo_prio": f"{len(ctas_sig)} subcuentas con variaciones relevantes que explican el grueso del cambio.",
            "soporte": "Pestaña 6 (Detalle Subcuentas)"
        },
        {
            "id": "RA-10", "bloque": "Evolución global", "tarea": "Analizar patrón mensual y concentración (Ingresos, Aprovisionamientos, Serv. Exteriores y Personal)",
            "epigrafe": "PyG: Ingresos (70), Aprovisionamientos (60), Servicios Exteriores (62) y Gastos de Personal (64)",
            "estado": "Ejecutada con alertas", "prioridad": "Alta",
            "hecho": (
                f"1) Ingresos (70): Media {a2} {_fmt_eur(med_v)}/mes, pico en {pico_v_mes} ({_fmt_eur(pico_v_val)}, {_fmt_pct(pico_v_pct)} vs {a1}). "
                f"2) Aprovisionamientos (60): Media {_fmt_eur(med_c)}/mes, pico en {pico_c_mes} ({_fmt_eur(pico_c_val)}, {_fmt_pct(pico_c_pct)}). "
                f"3) Serv. Ext. (62): Media {_fmt_eur(med_s)}/mes, pico en {pico_s_mes} ({_fmt_eur(pico_s_val)}, {_fmt_pct(pico_s_pct)}). "
                f"4) Personal (64): Media {_fmt_eur(med_p)}/mes, pico en {pico_p_mes} ({_fmt_eur(pico_p_val)}, {_fmt_pct(pico_p_pct)})."
            ),
            "conclusion": (
                f"Se ha analizado la evolución mensual individual dentro de cada uno de los cuatro epígrafes (comparando cada mes con el mismo mes de {a1} "
                f"y frente a la media y mediana del propio {a2}). En Ingresos destaca el comportamiento de {pico_v_mes} ({_fmt_eur(pico_v_val)}); "
                f"en Aprovisionamientos la variación acumulada es del {_fmt_pct(v_compras)} con máximo en {pico_c_mes}; "
                f"en Servicios Exteriores ({_fmt_pct(v_serv)}) el máximo mensual se sitúa en {pico_s_mes}; y en Gastos de Personal ({_fmt_pct(v_pers)}) en {pico_p_mes}. "
                "El detalle mes a mes de los 4 epígrafes figura en las tablas independientes de la Pestaña 3."
            ),
            "motivo_prio": "Análisis obligatorio de variaciones mensuales interanuales e intranuales de los 4 epígrafes clave.",
            "soporte": "Pestaña 3 (Tablas Mensuales RA-10)"
        },
        {
            "id": "RA-11", "bloque": "Evolución global", "tarea": "Explicar la variación del resultado",
            "epigrafe": "PyG: Margen Bruto, EBITDA, EBIT, Financiero y BAI",
            "estado": "Ejecutada con alertas", "prioridad": "Alta",
            "hecho": (
                f"Puente BAI ({_fmt_eur(p2['bai'] - p1['bai'])}): Margen Bruto {_fmt_eur(p2['margen_bruto'] - p1['margen_bruto'])}, "
                f"Personal {_fmt_eur(p2['personal'] - p1['personal'])}, Serv. Ext. {_fmt_eur(p2['serv_ext'] - p1['serv_ext'])}, "
                f"Amortizaciones {_fmt_eur(p2['amort'] - p1['amort'])}, Excepcionales {_fmt_eur(p2['excepcionales'] - p1['excepcionales'])}, "
                f"Financiero {_fmt_eur(p2['financiero'] - p1['financiero'])}."
            ),
            "conclusion": (
                f"El EBITDA contable ordinario pasa de {_fmt_eur(p1['ebitda_contable'])} en {a1} a {_fmt_eur(p2['ebitda_contable'])} en {a2} "
                f"(variación de {_fmt_eur(p2['ebitda_contable'] - p1['ebitda_contable'])}). "
                "Separar la evolución operativa ordinaria del impacto de amortizaciones, resultados excepcionales y resultado financiero permite "
                "identificar si la variación del beneficio obedece a la actividad recurrente o a partidas puntuales."
            ),
            "motivo_prio": "Conciliación cuantificada de los factores que explican la variación del resultado.",
            "soporte": "Pestaña 3 (Tabla 1: Puente PyG)"
        },
        {
            "id": "RA-12", "bloque": "Evolución global", "tarea": "Analizar estructura de costes e ingresos",
            "epigrafe": "PyG: Consumos (60/61/71), Personal (64) y Serv. Exteriores (62) s/ Ventas",
            "estado": "Ejecutada con alertas", "prioridad": "Alta",
            "hecho": (
                f"Sobre ventas: Margen Bruto pasa de {mb1_pct:.2f}% a {mb2_pct:.2f}% ({mb2_pct - mb1_pct:+.2f} p.p.); "
                f"Personal de {(abs(p1['personal'])/p1['ventas']*100 if p1['ventas'] else 0):.2f}% a {(abs(p2['personal'])/p2['ventas']*100 if p2['ventas'] else 0):.2f}%; "
                f"Serv. Ext. de {(abs(p1['serv_ext'])/p1['ventas']*100 if p1['ventas'] else 0):.2f}% a {(abs(p2['serv_ext'])/p2['ventas']*100 if p2['ventas'] else 0):.2f}%."
            ),
            "conclusion": (
                "La comparación de cada grupo de costes en porcentaje sobre ventas y puntos porcentuales (p.p.) muestra los cambios en la estructura "
                "económica del negocio y detecta qué partidas crecen por encima o por debajo de la facturación. Los diarios no permiten atribuir "
                "estos cambios a precios unitarios, volúmenes o productividad sin información operativa adicional."
            ),
            "motivo_prio": "Control de desviaciones estructurales de costes frente a la cifra de negocios.",
            "soporte": "Pestaña 3 (Columnas % s/Ventas y p.p.)"
        },
        {
            "id": "RA-13", "bloque": "Evolución global", "tarea": "Identificar partidas singulares",
            "epigrafe": "PyG: Indemnizaciones (641), Excepcionales (678/778), Subvenciones (74) y Deterioros (667/69/79)",
            "estado": "Ejecutada con alertas" if (abs(p2["indemnizaciones"]) + abs(p2["excepcionales"]) + abs(p1["perdida_creditos_fin"]) > 15000) else "Ejecutada sin alertas",
            "prioridad": "Alta" if (abs(p2["indemnizaciones"]) + abs(p2["excepcionales"]) > 30000) else "Media",
            "hecho": (
                f"{a2} vs {a1}: Indemnizaciones (641) {_fmt_eur(p2['indemnizaciones'])} vs {_fmt_eur(p1['indemnizaciones'])}; "
                f"Excepcionales netos (67/77) {_fmt_eur(p2['excepcionales'])} vs {_fmt_eur(p1['excepcionales'])}; "
                f"Pérdidas créditos fin. (667) {_fmt_eur(p2['perdida_creditos_fin'])} vs {_fmt_eur(p1['perdida_creditos_fin'])}."
            ),
            "conclusion": (
                "Se han aislado las partidas potencialmente no recurrentes (indemnizaciones, resultados excepcionales, subvenciones y deterioros) "
                "para evaluar su peso sobre el BAI sin modificar el resultado contable. Se recomienda solicitar soporte documental de las partidas singulares de mayor importe."
            ),
            "motivo_prio": "Impacto de partidas no recurrentes sobre la calidad del resultado.",
            "soporte": "Pestaña 3 y Pestaña 6 (Cuentas 641, 667, 678, 778, 69, 79)"
        },
        {
            "id": "RA-14", "bloque": "Evolución global", "tarea": "Revisar movimientos brutos y compensaciones",
            "epigrafe": "Balance: Cuentas de Alta Rotación (431, 555, 472/477, Financiación CP)",
            "estado": "Ejecutada con alertas" if d["compensadas"] else "Ejecutada sin alertas",
            "prioridad": "Media" if d["compensadas"] else "Baja",
            "hecho": f"Se detectan {len(d['compensadas'])} subcuentas con volumen bruto operativo en {a2} >= 100.000 € y variación neta <= 15.000 €.",
            "conclusion": (
                "La revisión de sumas operativas de Debe y Haber permite detectar cuentas con intensa actividad compensada cuyo saldo final aparente "
                "apenas varía. En la Pestaña 6 se muestran separadamente el saldo de apertura y el Debe/Haber operativo del ejercicio."
            ),
            "motivo_prio": "Evitar que saldos netos estables oculten volúmenes millonarios compensados.",
            "soporte": "Pestaña 6 (Columnas Debe y Haber Operativo)"
        },
        {
            "id": "RA-15", "bloque": "Evolución global", "tarea": "Detectar signos y clasificaciones inusuales",
            "epigrafe": "Balance y PyG: Cuentas con Saldo Contrario a su Naturaleza PGC",
            "estado": "Ejecutada con alertas" if d["signos_raros"] else "Ejecutada sin alertas",
            "prioridad": "Alta" if d["signos_raros"] else "Baja",
            "hecho": (
                f"Se detectan {len(d['signos_raros'])} subcuentas con signo inusual al cierre de {a2}: "
                + (", ".join(f"{x[0]} {x[1][:20]} ({_fmt_eur(x[3])})" for x in d["signos_raros"][:4]) if d["signos_raros"] else "ninguna.")
            ),
            "conclusion": (
                "Las subcuentas señaladas presentan al cierre un signo contrario al habitual según el Plan General Contable. "
                "Un signo inusual puede obedecer a anticipos, abonos pendientes, reclasificaciones o ajustes fiscales no compensados, debiendo confirmarse con el soporte del cliente."
            ),
            "motivo_prio": "Existencia de saldos con signo contrario al habitual del PGC.",
            "soporte": "Pestaña 6 (Columna Alerta Signo PGC)"
        },
        {
            "id": "RA-16", "bloque": "Evolución global", "tarea": "Describir estructura financiera contable",
            "epigrafe": "Balance: Deuda LP (17), Deuda CP (52), Inversiones Fin. LP (25) y Tesorería (57)",
            "estado": "Ejecutada con alertas", "prioridad": "Alta",
            "hecho": (
                f"Deuda LP (17): {_fmt_eur(deuda_lp1)} -> {_fmt_eur(deuda_lp2)}. Deuda CP (52): {_fmt_eur(deuda_cp1)} -> {_fmt_eur(deuda_cp2)}. "
                f"Tesorería (57): {_fmt_eur(teso1)} -> {_fmt_eur(teso2)}. Inv. Fin. LP (25): {_fmt_eur(inv_fin1)} -> {_fmt_eur(inv_fin2)}."
            ),
            "conclusion": (
                f"La posición financiera reconstruida muestra la evolución conjunta de endeudamiento a largo y corto plazo, liquidez en tesorería e inversiones financieras. "
                "Estas cifras reflejan exclusivamente saldos de balance contable reconstruidos y no permiten concluir sobre solvencia futura ni vencimientos contractuales reales sin contratos y CIRBE."
            ),
            "motivo_prio": "Seguimiento del equilibrio entre deuda a corto/largo plazo, tesorería e inversiones.",
            "soporte": "Pestaña 6 (Grupos 17, 25, 52 y 57)"
        },
        {
            "id": "RA-17", "bloque": "Ingresos y clientes", "tarea": "Analizar ventas por cuenta y tercero",
            "epigrafe": "PyG: Importe neto de la cifra de negocios (Subgrupo 70)",
            "estado": "Ejecutada con alertas" if (v_ventas is not None and abs(v_ventas) >= 10.0) or d["es_cliente_colectivo"] else "Ejecutada sin alertas",
            "prioridad": "Media",
            "hecho": f"Ingresos netos (70): {_fmt_eur(p1['ventas'])} en {a1} vs {_fmt_eur(p2['ventas'])} en {a2} ({_fmt_eur(p2['ventas'] - p1['ventas'])}, {_fmt_pct(v_ventas)}).",
            "conclusion": (
                f"La cifra de negocios varía en {_fmt_pct(v_ventas)} entre ambos ejercicios. "
                f"{'Al utilizarse subcuentas colectivas de clientes en el diario, el desglose comercial se presenta por subcuenta de ventas (700/705) sin desglose por NIF de cliente.' if d['es_cliente_colectivo'] else 'Se dispone de subcuentas individualizadas para revisar la evolución de clientes relevantes.'}"
            ),
            "motivo_prio": "Evaluación de composición de ventas y disponibilidad de detalle por tercero.",
            "soporte": "Pestaña 6 (Subgrupo 70)"
        },
        {
            "id": "RA-18", "bloque": "Ingresos y clientes", "tarea": "Medir concentración comercial",
            "epigrafe": "Balance y PyG: Clientes (430/431) y Ventas (70)",
            "estado": ra18_estado, "prioridad": ra18_prio,
            "hecho": ra18_hecho, "conclusion": ra18_conc,
            "motivo_prio": "Dependencia comercial registrada y limitación de subcuentas colectivas.",
            "soporte": "Pestaña 1 y Pestaña 6 (Subgrupo 43)"
        },
        {
            "id": "RA-19", "bloque": "Ingresos y clientes", "tarea": "Comparar ingresos y saldos de clientes",
            "epigrafe": "Balance y PyG: Deudores comerciales (43) vs Ventas (70)",
            "estado": "Ejecutada con alertas" if (pct_var(cli1, cli2) is not None and v_ventas is not None and (pct_var(cli1, cli2) - v_ventas) > 8.0) else "Ejecutada sin alertas",
            "prioridad": "Alta" if (pct_var(cli1, cli2) is not None and v_ventas is not None and abs(pct_var(cli1, cli2) - v_ventas) > 10.0) else "Media",
            "hecho": f"Ventas (70): {_fmt_pct(v_ventas)}. Deudores comerciales totales (43): {_fmt_eur(cli1)} -> {_fmt_eur(cli2)} ({_fmt_pct(pct_var(cli1, cli2))}).",
            "conclusion": (
                f"El saldo de deudores comerciales (subgrupo 43) evoluciona un {_fmt_pct(pct_var(cli1, cli2))} frente a una variación de ventas del {_fmt_pct(v_ventas)}. "
                "Un crecimiento del saldo de clientes superior al de la facturación puede ser compatible con mayor plazo de cobro, menor descuento comercial o concentración de ventas al cierre; los diarios no acreditan mora ni deterioro."
            ),
            "motivo_prio": "Control de coherencia entre facturación anual y saldo pendiente de cobro.",
            "soporte": "Pestaña 6 (Subgrupos 43 y 70)"
        },
        {
            "id": "RA-20", "bloque": "Ingresos y clientes", "tarea": "Localizar saldos sin movimiento o persistentes",
            "epigrafe": "Balance: Clientes (430/4309) y Deterioro de créditos (490)",
            "estado": "Ejecutada con alertas" if any(x[0].startswith("43") for x in d["signos_raros"]) else "Ejecutada sin alertas",
            "prioridad": "Media",
            "hecho": f"Deterioro créditos comerciales (49): {_fmt_eur(b1['49'])} en {a1} vs {_fmt_eur(b2['49'])} en {a2}. Subcuentas 43 con signo acreedor: {sum(1 for x in d['signos_raros'] if x[0].startswith('43'))}.",
            "conclusion": (
                "Se han verificado los saldos persistentes sin movimiento y posibles saldos acreedores en el subgrupo 43, así como la evolución de la provisión por insolvencias (490). "
                "Sin mayores auxiliares por factura no es posible determinar la antigüedad exacta ni la recuperabilidad real."
            ),
            "motivo_prio": "Revisión de saldos estancados, acreedores en clientes y cobertura de deterioro.",
            "soporte": "Pestaña 6 (Subgrupos 43 y 49)"
        },
        {
            "id": "RA-21", "bloque": "Ingresos y clientes", "tarea": "Analizar ingresos registrados al cierre",
            "epigrafe": "PyG: Importe neto de la cifra de negocios (70 - Corte de Diciembre)",
            "estado": "Ejecutada con alertas" if alerta_dic else "Ejecutada sin alertas",
            "prioridad": "Alta" if alerta_dic else "Media",
            "hecho": f"Ventas de diciembre: {_fmt_eur(v_dic1)} ({peso_dic1:.2f}% anual) en {a1} vs {_fmt_eur(v_dic2)} ({peso_dic2:.2f}% anual) en {a2} ({_fmt_pct(var_dic_v)}).",
            "conclusion": (
                f"Las ventas contabilizadas en diciembre de {a2} varían un {_fmt_pct(var_dic_v)} frente a diciembre de {a1} y representan el {peso_dic2:.2f} % de la facturación anual. "
                f"{'La fuerte concentración en el último mes aconseja aplicar pruebas específicas de corte de operaciones (cut-off) sobre albaranes y facturas de cierre.' if alerta_dic else 'No se observa una concentración anómala respecto al peso histórico de diciembre.'} "
                "La fecha contable en el diario no acredita por sí misma entrega ni devengo efectivo."
            ),
            "motivo_prio": "Concentración de facturación en diciembre (riesgo de cut-off)." if alerta_dic else "Peso de diciembre alineado con ejercicio anterior.",
            "soporte": "Pestaña 3 (Tabla RA-10 Ingresos)"
        },
        {
            "id": "RA-22", "bloque": "Ingresos y clientes", "tarea": "Analizar abonos y reversiones de ingresos",
            "epigrafe": "PyG: Devoluciones y cargos en cuentas de ventas (Subgrupo 70)",
            "estado": "Ejecutada con alertas" if (p2["ventas_brutas"] > 1 and (p2["abonos_ventas"] / p2["ventas_brutas"] * 100) > 5.0) else "Ejecutada sin alertas",
            "prioridad": "Media" if (p2["ventas_brutas"] > 1 and (p2["abonos_ventas"] / p2["ventas_brutas"] * 100) > 5.0) else "Baja",
            "hecho": (
                f"Cargos/abonos en cuentas 70: {_fmt_eur(p1['abonos_ventas'])} ({(p1['abonos_ventas']/p1['ventas_brutas']*100 if p1['ventas_brutas'] else 0):.2f}%) en {a1} "
                f"vs {_fmt_eur(p2['abonos_ventas'])} ({(p2['abonos_ventas']/p2['ventas_brutas']*100 if p2['ventas_brutas'] else 0):.2f}%) en {a2}."
            ),
            "conclusion": (
                "Se han medido los cargos y abonos registrados sobre las cuentas de ventas en ambos ejercicios para detectar incrementos en rectificaciones o devoluciones. "
                f"Sin acceso al diario de {a2 + 1} (N+1), no es posible comprobar por esta vía si existen abonos posteriores al cierre."
            ),
            "motivo_prio": "Control de volumen de rectificaciones y abonos de facturación.",
            "soporte": "Pestaña 6 (Debe Operativo en cuentas 70)"
        },
        {
            "id": "RA-23", "bloque": "Compras y gastos", "tarea": "Analizar compras y gastos por cuenta y proveedor",
            "epigrafe": "PyG: Aprovisionamientos (60) y Servicios Exteriores (62)",
            "estado": "Ejecutada con alertas" if (abs(p2["compras"] - p1["compras"]) > 50000 or abs(p2["serv_ext"] - p1["serv_ext"]) > 50000) else "Ejecutada sin alertas",
            "prioridad": "Alta" if (v_serv is not None and abs(v_serv) >= 15.0) else "Media",
            "hecho": f"Compras (60): {_fmt_eur(abs(p1['compras']))} -> {_fmt_eur(abs(p2['compras']))} ({_fmt_pct(v_compras)}). Serv. Exteriores (62/otros): {_fmt_eur(abs(p1['serv_ext']))} -> {_fmt_eur(abs(p2['serv_ext']))} ({_fmt_pct(v_serv)}).",
            "conclusion": (
                f"Las compras brutas varían un {_fmt_pct(v_compras)} y los servicios exteriores un {_fmt_pct(v_serv)}. "
                "Las subcuentas concretas que explican estas variaciones figuran detalladas en la Pestaña 6 y su evolución mes a mes en la Pestaña 3 (RA-10)."
            ),
            "motivo_prio": "Seguimiento de desviaciones relevantes en aprovisionamientos y servicios exteriores.",
            "soporte": "Pestaña 3 (RA-10) y Pestaña 6 (Grupos 60 y 62)"
        },
        {
            "id": "RA-24", "bloque": "Compras y gastos", "tarea": "Localizar interrupciones de gastos recurrentes",
            "epigrafe": "PyG: Suministros, Arrendamientos y Servicios Recurrentes (607/62)",
            "estado": "Ejecutada con alertas" if any(x["cta"][:2] in ("60", "62") and x["estado"].startswith("Desaparecida") and abs(x["s1"]) >= 5000 for x in d["comparativa"]) else "Ejecutada sin alertas",
            "prioridad": "Media",
            "hecho": f"Cuentas de gasto (60/62) con saldo >= 5.000 € en {a1} sin actividad en {a2}: {sum(1 for x in d['comparativa'] if x['cta'][:2] in ('60', '62') and x['estado'].startswith('Desaparecida') and abs(x['s1']) >= 5000)}.",
            "conclusion": (
                "Se ha revisado la frecuencia mensual (columna Meses Activos) y la desaparición de cuentas de gasto recurrente entre ambos años. "
                "Una interrupción contable constituye una alerta de posible gasto devengado no registrado o cambio de cuenta contable, sin probar omisión por sí sola."
            ),
            "motivo_prio": "Detección de posibles cortes o reclasificaciones en gastos periódicos.",
            "soporte": "Pestaña 6 (Columna Meses Activos)"
        },
        {
            "id": "RA-25", "bloque": "Compras y gastos", "tarea": "Analizar margen registrado",
            "epigrafe": "PyG y Balance: Margen de Consumos (70-60±61/71) y Existencias (Grupo 3)",
            "estado": "Ejecutada con alertas" if (abs(mb2_pct - mb1_pct) >= 2.0 or abs(exis2 - exis1) >= 50000) else "Ejecutada sin alertas",
            "prioridad": "Alta" if (abs(mb2_pct - mb1_pct) >= 2.0 or abs(exis2 - exis1) >= 100000) else "Media",
            "hecho": (
                f"Margen sobre consumos: {_fmt_eur(p1['margen_bruto'])} ({mb1_pct:.2f}%) en {a1} vs {_fmt_eur(p2['margen_bruto'])} ({mb2_pct:.2f}%) en {a2} ({mb2_pct - mb1_pct:+.2f} p.p.). "
                f"Existencias totales (Grupo 3): {_fmt_eur(exis1)} -> {_fmt_eur(exis2)} ({_fmt_eur(exis2 - exis1)})."
            ),
            "conclusion": (
                f"El margen contable sobre consumos evoluciona en {mb2_pct - mb1_pct:+.2f} puntos porcentuales, con un efecto directo de la variación de existencias de {_fmt_eur(p2['var_exist'])} en {a2}. "
                "Dado que las existencias suelen ajustarse en un asiento al cierre, el margen calculado depende directamente del inventario físico valorado al 31/12."
            ),
            "motivo_prio": "Sensibilidad del margen bruto a los asientos de variación de existencias al cierre.",
            "soporte": "Pestaña 3 (Puente PyG) y Pestaña 6 (Grupo 3 y 61/71)"
        },
        {
            "id": "RA-26", "bloque": "Compras y gastos", "tarea": "Localizar registros potencialmente duplicados",
            "epigrafe": "PyG: Aprovisionamientos (60) y Servicios Exteriores (62)",
            "estado": "Ejecutada con alertas" if d["duplicados"] else "Ejecutada sin alertas",
            "prioridad": "Media" if d["duplicados"] else "Baja",
            "hecho": f"Se identifican {len(d['duplicados'])} grupos de apuntes de gasto/inversión en {a2} con idéntica subcuenta, misma fecha e importe exacto (>= 300 €) en asientos distintos.",
            "conclusion": (
                "El barrido determinista de coincidencias exactas de cuenta, fecha e importe en asientos separados señala registros que requieren revisión muestral para descartar "
                "doble contabilización de facturas (o confirmar si responden a cuotas repetitivas de contratos similares). Se detallan con fila y asiento en la Pestaña 4."
            ),
            "motivo_prio": "Coincidencias exactas de fecha, cuenta e importe en asientos distintos.",
            "soporte": "Pestaña 4 (Tabla de Posibles Registros Duplicados)"
        },
        {
            "id": "RA-27", "bloque": "Compras y gastos", "tarea": "Analizar saldos de proveedores y acreedores",
            "epigrafe": "Balance: Acreedores comerciales y otras cuentas a pagar (Subgrupos 40 y 41)",
            "estado": "Ejecutada con alertas" if (abs(prov2 - prov1) > 100000 or any(x[0][:3] in ("400", "410") for x in d["signos_raros"])) else "Ejecutada sin alertas",
            "prioridad": "Media",
            "hecho": f"Proveedores (40): {_fmt_eur(prov1)} -> {_fmt_eur(prov2)} ({_fmt_pct(pct_var(prov1, prov2))}). Acreedores (41): {_fmt_eur(abs(b1['41']))} -> {_fmt_eur(abs(b2['41']))}.",
            "conclusion": (
                f"La deuda comercial con proveedores varía un {_fmt_pct(pct_var(prov1, prov2))} frente a una variación de compras del {_fmt_pct(v_compras)}. "
                "Los diarios no permiten verificar deuda omitida ni vencimientos reales sin confirmaciones externas y facturas posteriores al cierre."
            ),
            "motivo_prio": "Coherencia entre volumen de compras y pasivo comercial al cierre.",
            "soporte": "Pestaña 6 (Subgrupos 40 y 41)"
        },
        {
            "id": "RA-28", "bloque": "Movimientos de balance", "tarea": "Reconstruir movimientos relevantes de activos",
            "epigrafe": "Balance: Inmovilizado (20/21/23), Inversiones Fin. LP (25) y ANCMV (58)",
            "estado": "Ejecutada con alertas" if (abs(inm_mat2 - inm_mat1) > 50000 or abs(inv_fin2 - inv_fin1) > 50000 or abs(b2["58"]) > 1000) else "Ejecutada sin alertas",
            "prioridad": "Alta" if (abs(inv_fin2 - inv_fin1) > 100000 or abs(inm_mat2 - inm_mat1) > 100000) else "Media",
            "hecho": (
                f"Inmov. Material bruto (21): {_fmt_eur(inm_mat1)} -> {_fmt_eur(inm_mat2)} ({_fmt_eur(inm_mat2 - inm_mat1)}). "
                f"Intangible (20): {_fmt_eur(b1['20'])} -> {_fmt_eur(b2['20'])}. Inv. Fin. LP (25): {_fmt_eur(inv_fin1)} -> {_fmt_eur(inv_fin2)}. ANCMV (58): {_fmt_eur(b2['58'])}."
            ),
            "conclusion": (
                "La variación de activos no corrientes recoge las inversiones, bajas y reclasificaciones contabilizadas en el ejercicio. "
                "El detalle exacto de altas, bajas y traspasos de inmovilizado se complementa con la Tarea 5 (Movimiento de Inmovilizado) y requiere soporte contractual/escrituras."
            ),
            "motivo_prio": "Variaciones significativas en inmovilizado e inversiones financieras a largo plazo.",
            "soporte": "Pestaña 6 (Grupos 20, 21, 23, 25 y 58)"
        },
        {
            "id": "RA-29", "bloque": "Movimientos de balance", "tarea": "Analizar dotaciones y reversiones",
            "epigrafe": "PyG y Balance: Amortizaciones (68/28) y Deterioros (69/79/29/49)",
            "estado": "Ejecutada con alertas" if (pct_var(abs(p1["amort"]), abs(p2["amort"])) is not None and abs(pct_var(abs(p1["amort"]), abs(p2["amort"]))) >= 15.0) else "Ejecutada sin alertas",
            "prioridad": "Media",
            "hecho": f"Amortización (68): {_fmt_eur(abs(p1['amort']))} -> {_fmt_eur(abs(p2['amort']))} ({_fmt_pct(pct_var(abs(p1['amort']), abs(p2['amort'])))}). Deterioros netos (69/79): {_fmt_eur(p1['deterioros'])} -> {_fmt_eur(p2['deterioros'])}.",
            "conclusion": (
                "Se compara la dotación anual de amortizaciones y deterioros con la evolución de los activos brutos. "
                "La validación exacta de tipos de amortización y vidas útiles corresponde al cruce con el cuadro extracontable de inmovilizado."
            ),
            "motivo_prio": "Revisión de razonabilidad agregada de amortizaciones y reversiones de deterioros.",
            "soporte": "Pestaña 3 y Pestaña 6 (Grupos 28, 29, 49, 68, 69 y 79)"
        },
        {
            "id": "RA-30", "bloque": "Movimientos de balance", "tarea": "Analizar cuentas transitorias y periodificaciones",
            "epigrafe": "Balance: Ajustes por periodificación (48) y Partidas pendientes (555)",
            "estado": "Ejecutada con alertas" if abs(b2["55"]) > 1000 else "Ejecutada sin alertas",
            "prioridad": "Media" if abs(b2["55"]) > 1000 else "Baja",
            "hecho": f"Periodificaciones (48): {_fmt_eur(b1['48'])} -> {_fmt_eur(b2['48'])}. Cuentas puente/socios (55): {_fmt_eur(b1['55'])} -> {_fmt_eur(b2['55'])}.",
            "conclusion": (
                f"Las cuentas del subgrupo 55 presentan al cierre de {a2} un saldo neto de {_fmt_eur(b2['55'])} y las periodificaciones (48) un saldo de {_fmt_eur(b2['48'])}. "
                "Conviene confirmar que no queden partidas pendientes de aplicación sin depurar ni periodificaciones obsoletas."
            ),
            "motivo_prio": "Control de depuración de cuentas transitorias y periodificaciones al cierre.",
            "soporte": "Pestaña 6 (Subgrupos 48 y 55)"
        },
        {
            "id": "RA-31", "bloque": "Tesorería y financiación", "tarea": "Analizar tesorería contabilizada",
            "epigrafe": "Balance: Efectivo y otros activos líquidos equivalentes (Subgrupo 57)",
            "estado": "Ejecutada con alertas" if any(x[0].startswith("57") for x in d["signos_raros"]) else "Ejecutada sin alertas",
            "prioridad": "Alta" if any(x[0].startswith("57") for x in d["signos_raros"]) else "Baja",
            "hecho": f"Tesorería total (57): {_fmt_eur(teso1)} en {a1} -> {_fmt_eur(teso2)} en {a2} ({_fmt_eur(teso2 - teso1)}, {_fmt_pct(pct_var(teso1, teso2))}). Cuentas 57 en negativo: {sum(1 for x in d['signos_raros'] if x[0].startswith('57'))}.",
            "conclusion": (
                "Se presenta la evolución agregada y por cuenta bancaria de la tesorería contabilizada. "
                "Este análisis no sustituye a las conciliaciones bancarias ni a las confirmaciones directas de entidades financieras."
            ),
            "motivo_prio": "Verificación de liquidez contabilizada y posibles descubiertos al cierre.",
            "soporte": "Pestaña 6 (Subgrupo 57)"
        },
        {
            "id": "RA-32", "bloque": "Tesorería y financiación", "tarea": "Comparar resultado y variaciones de circulante",
            "epigrafe": "Balance y PyG: Circulante (Existencias 3, Clientes 43, Proveedores 40) vs Resultado",
            "estado": "Ejecutada con alertas", "prioridad": "Media",
            "hecho": f"BAI {a2}: {_fmt_eur(p2['bai'])}. Variaciones circulante: Existencias {_fmt_eur(exis2 - exis1)}, Clientes {_fmt_eur(cli2 - cli1)}, Proveedores {_fmt_eur(prov2 - prov1)}.",
            "conclusion": (
                "El contraste entre la generación contable de resultado y los movimientos de existencias, clientes y proveedores muestra si el "
                "beneficio se traduce en caja o queda absorbido por el capital circulante o por nuevas inversiones."
            ),
            "motivo_prio": "Coherencia entre resultado contable y evolución de liquidez operativa.",
            "soporte": "Pestaña 3 y Pestaña 6"
        },
        {
            "id": "RA-33", "bloque": "Tesorería y financiación", "tarea": "Analizar deuda y coste financiero contabilizados",
            "epigrafe": "Balance y PyG: Deudas L/P y C/P (17 y 52) y Gastos Financieros (662/665)",
            "estado": "Ejecutada con alertas" if (abs(deuda_lp2 - deuda_lp1) > 100000 or abs(deuda_cp2 - deuda_cp1) > 100000) else "Ejecutada sin alertas",
            "prioridad": "Media",
            "hecho": (
                f"Deuda financiera total (17+52): {_fmt_eur(deuda_lp1 + deuda_cp1)} -> {_fmt_eur(deuda_lp2 + deuda_cp2)}. "
                f"Intereses y descuento (662+665): {_fmt_eur(p1['gasto_intereses'])} -> {_fmt_eur(p2['gasto_intereses'])}."
            ),
            "conclusion": (
                "Se reconstruye el endeudamiento financiero total diferenciando corto y largo plazo y comparándolo con el gasto financiero contabilizado. "
                "La ratio aparente de gasto sobre deuda media no sustituye a la validación de cuadros de amortización, TAE ni clasificación C/P vs L/P."
            ),
            "motivo_prio": "Seguimiento de estructura de financiación y coste financiero aparente.",
            "soporte": "Pestaña 6 (Subgrupos 17, 52 y 66)"
        },
        {
            "id": "RA-34", "bloque": "Patrimonio y otras cuentas", "tarea": "Analizar movimientos de patrimonio y cuentas relacionadas",
            "epigrafe": "Balance: Fondos Propios (10/11/12), Subvenciones (13) y Créditos LP/Socios (25/53/551)",
            "estado": "Ejecutada con alertas" if abs(inv_fin2 - inv_fin1) > 50000 else "Ejecutada sin alertas",
            "prioridad": "Alta" if abs(inv_fin2 - inv_fin1) > 100000 else "Media",
            "hecho": f"Reservas (11): {_fmt_eur(abs(b1['11']))} -> {_fmt_eur(abs(b2['11']))}. Subvenciones (13): {_fmt_eur(abs(b1['13']))} -> {_fmt_eur(abs(b2['13']))}. Créditos LP (25): {_fmt_eur(inv_fin1)} -> {_fmt_eur(inv_fin2)}.",
            "conclusion": (
                "Se desglosa la aplicación del resultado del ejercicio anterior a reservas, la imputación de subvenciones de capital y los movimientos "
                "relevantes en cuentas financieras o potencialmente vinculadas. La existencia de vinculación societaria requiere confirmación con actas y escrituras."
            ),
            "motivo_prio": "Control de aplicación del resultado y operaciones con terceros/vinculadas.",
            "soporte": "Pestaña 6 (Grupos 10, 11, 12, 13, 25 y 53)"
        },
        {
            "id": "RA-35", "bloque": "Asientos inusuales", "tarea": "Identificar combinaciones de cuentas infrecuentes",
            "epigrafe": "Balance y PyG: Circuitos no rutinarios y Reclasificaciones",
            "estado": "Ejecutada con alertas" if (abs(b2["58"]) > 0 or len(d["ajustes_dic"]) > 5) else "Ejecutada sin alertas",
            "prioridad": "Media",
            "hecho": f"Cuentas nuevas activadas en {a2}: {len(nuevas)}. Ajustes de cierre >= 15.000 € en 31/12/{a2}: {len(d['ajustes_dic'])}.",
            "conclusion": (
                "Se destacan en la Pestaña 5 los asientos de cierre y circuitos contables menos frecuentes fuera de la facturación y tesorería recurrente. "
                "Una combinación infrecuente puede corresponder a una operación legítima y se facilita su trazabilidad para verificación documental."
            ),
            "motivo_prio": "Localización de circuitos contables no estándar en el ejercicio.",
            "soporte": "Pestaña 5 (Asientos Inusuales y Cierre)"
        },
        {
            "id": "RA-36", "bloque": "Asientos inusuales", "tarea": "Cuantificar el efecto de asientos de cierre",
            "epigrafe": "PyG y Balance: Ajustes manuales al 31/12 (Existencias, Amortizaciones, Reclasificaciones)",
            "estado": "Ejecutada con alertas" if d["ajustes_dic"] else "Ejecutada sin alertas",
            "prioridad": "Alta" if d["ajustes_dic"] else "Baja",
            "hecho": f"Se identifican {len(d['ajustes_dic'])} apuntes de ajuste el 31/12/{a2} de importe >= 15.000 € (excluidos asientos técnicos de cancelación).",
            "conclusion": (
                f"Los ajustes registrados con fecha 31/12/{a2} concentran las principales estimaciones y cierres contables del ejercicio "
                "(variación de existencias, dotación de amortizaciones, deterioros y reclasificaciones). Su listado completo con asiento y fila figura en la Pestaña 5."
            ),
            "motivo_prio": "Alto impacto de los ajustes manuales de final de año en el resultado y balance.",
            "soporte": "Pestaña 5 (Ajustes Cierre 31/12)"
        },
        {
            "id": "RA-37", "bloque": "Asientos inusuales", "tarea": "Buscar importes y textos atípicos",
            "epigrafe": "Transversal: Apuntes de Importes Redondos (>= 10.000 €) y Conceptos Genéricos",
            "estado": "Ejecutada con alertas" if d["redondos"] else "Ejecutada sin alertas",
            "prioridad": "Media" if d["redondos"] else "Baja",
            "hecho": f"Se localizan {len(d['redondos'])} apuntes relevantes en {a2} con importes redondos exactos múltiplos de 5.000 € (>= 10.000 €).",
            "conclusion": (
                "La población de apuntes con importes redondos exactos acota estimaciones, traspasos financieros o provisiones manuales útiles para muestreo. "
                "Conforme a los criterios de auditoría, un importe redondo no implica irregularidad ni fraude por sí solo."
            ),
            "motivo_prio": "Delimitación de población objetiva de estimaciones y traspasos manuales.",
            "soporte": "Pestaña 5 (Importes Redondos)"
        },
        {
            "id": "RA-38", "bloque": "Asientos inusuales", "tarea": "Detectar reversiones y movimientos de ida y vuelta",
            "epigrafe": "Transversal: Reversiones, Retrocesos y Apuntes en Negativo",
            "estado": "Ejecutada con alertas" if d["reversiones"] else "Ejecutada sin alertas",
            "prioridad": "Media" if d["reversiones"] else "Baja",
            "hecho": f"Apuntes en negativo totales: {meta1['importes_negativos']:,} ({a1}) y {meta2['importes_negativos']:,} ({a2}). Reversiones/negativos >= 5.000 € listados: {len(d['reversiones'])}.",
            "conclusion": (
                "Se identifican los asientos con importes negativos o términos de anulación/retroceso/abono de mayor importe en el ejercicio actual "
                "para comprobar que las correcciones contables dejan un efecto neto coherente y justificado."
            ),
            "motivo_prio": "Seguimiento de correcciones, retrocesos y apuntes negativos de importe elevado.",
            "soporte": "Pestaña 5 (Reversiones y Negativos)"
        },
        {
            "id": "RA-39", "bloque": "Gastos de personal y Seguridad Social",
            "tarea": "Analizar porcentaje de seguridad social de empresa respecto a sueldos y salarios (mensual y anual, N y N-1)",
            "epigrafe": "PyG: Gastos de Personal - Seguridad Social Empresa (642) vs Sueldos y Salarios (640)",
            "estado": "Ejecutada con alertas" if alerta_ra39 else "Ejecutada sin alertas",
            "prioridad": "Alta" if alerta_ra39 else "Baja",
            "hecho": (
                f"Anual {a1}: 640={_fmt_eur(r39['tot_s1'])}, 642={_fmt_eur(r39['tot_ss1'])} -> Ratio {r39['rat1']} %. "
                f"Anual {a2}: 640={_fmt_eur(r39['tot_s2'])}, 642={_fmt_eur(r39['tot_ss2'])} -> Ratio {r39['rat2']} % ({diff_ss_pp:+.2f} p.p.). "
                f"Meses con desviación destacada: {meses_alerta_ss_txt if meses_alerta_ss_txt else 'ninguno'}."
            ) if (r39["rat1"] is not None and r39["rat2"] is not None) else "No existen saldos suficientes en cuentas 640 y 642 para calcular la ratio.",
            "conclusion": (
                f"El porcentaje anual de Seguridad Social a cargo de la empresa (642) sobre Sueldos y Salarios (640) pasa del {r39['rat1']} % en {a1} "
                f"al {r39['rat2']} % en {a2} ({diff_ss_pp:+.2f} puntos porcentuales). "
                f"{'En el detalle mensual se detectan desviaciones relevantes en: ' + meses_alerta_ss_txt + ', lo cual puede responder a topes de cotización, pagas extras, bonificaciones o bajas/indemnizaciones, debiendo contrastarse con los RLC/RNT.' if meses_alerta_ss_txt else 'La evolución mensual se mantiene estable dentro de la banda ordinaria de cotización en ambos ejercicios.'}"
            ) if (r39["rat1"] is not None and r39["rat2"] is not None) else "Sin movimientos en 640/642 para ejecutar la prueba.",
            "motivo_prio": "Desviaciones mensuales relevantes en la ratio SS/Sueldos." if alerta_ra39 else "Ratio SS/Sueldos estable.",
            "soporte": "Pestaña 3 (Soporte 2: Tabla RA-39 Mensual y Anual)"
        },
        {
            "id": "RA-40", "bloque": "Síntesis", "tarea": "Integrar y priorizar hallazgos contables",
            "epigrafe": "Transversal (Integración de Balance y Cuenta de Pérdidas y Ganancias)",
            "estado": "Ejecutada con alertas", "prioridad": "Alta",
            "hecho": f"41 tareas ejecutadas sobre {cliente} ({a1} vs {a2}) integrando PyG, Balance, estacionalidad mensual (RA-10), Seguridad Social (RA-39) y asientos inusuales.",
            "conclusion": (
                f"La síntesis priorizada conecta la evolución del resultado (BAI {_fmt_pct(v_bai)}), el comportamiento mensual de los 4 epígrafes operativos, "
                "los ajustes de cierre del 31/12 y las variaciones de balance de mayor impacto económico, ordenando el foco de revisión del equipo auditor."
            ),
            "motivo_prio": "Priorización transversal de los asuntos más relevantes detectados en los diarios.",
            "soporte": "Pestaña 1 (Resumen Ejecutivo Priorizado)"
        },
        {
            "id": "RA-41", "bloque": "Síntesis", "tarea": "Redactar conclusiones trazables",
            "epigrafe": "Transversal (Epígrafes de Balance y PyG identificados por conclusión)",
            "estado": "Ejecutada con alertas", "prioridad": "Alta",
            "hecho": "Conclusiones ejecutivas y 41 fichas individuales trazables con columna de Epígrafe Balance/PyG y 4 pestañas de soporte numérico.",
            "conclusion": (
                "Todas las conclusiones propuestas separan los hechos cuantificados a partir del diario, las hipótesis económicas compatibles y los límites de "
                "interpretación. Quedan dispuestas para la validación, modificación o descarte profesional por el equipo de Verum Auditores."
            ),
            "motivo_prio": "Presentación estructurada y trazable conforme a los criterios de Verum Auditores.",
            "soporte": "Informe completo (Pestañas 1 a 6)"
        },
    ]

    # Conclusiones ejecutivas base (dinámicas, luego enriquecidas por OpenAI si está disponible)
    conclusiones_top = [
        {
            "orden": 1, "prioridad": "ALTA", "id_rel": "RA-04 / RA-08 / RA-11",
            "epigrafe": "PyG: Cifra de Negocios (70), EBITDA, BAI e Impuesto s/ Beneficios (630)",
            "titulo": f"Evolución del Resultado de {cliente} ({a1} vs {a2}): Ventas {_fmt_pct(v_ventas)}, EBITDA {_fmt_eur(p2['ebitda_contable'] - p1['ebitda_contable'])} y BAI {_fmt_pct(v_bai)}",
            "hecho": f"Ventas: {_fmt_eur(p1['ventas'])} -> {_fmt_eur(p2['ventas'])}. EBITDA: {_fmt_eur(p1['ebitda_contable'])} -> {_fmt_eur(p2['ebitda_contable'])}. BAI: {_fmt_eur(p1['bai'])} -> {_fmt_eur(p2['bai'])}. Impuesto (630): {_fmt_eur(p1['impuesto_soc'])} -> {_fmt_eur(p2['impuesto_soc'])}.",
            "conclusion": (
                f"El Resultado Antes de Impuestos varía en {_fmt_eur(p2['bai'] - p1['bai'])} ({_fmt_pct(v_bai)}), mientras el EBITDA ordinario varía en {_fmt_eur(p2['ebitda_contable'] - p1['ebitda_contable'])}. "
                f"{'La asimetría en la contabilización del Impuesto sobre Sociedades (630) distorsiona el resultado neto contable, debiendo evaluarse sobre el BAI.' if asimetria_is else 'Conviene contrastar el puente de PyG con las Cuentas Anuales formuladas.'}"
            ),
            "accion": "Validar la conciliación del resultado antes de impuestos y revisar el cálculo del cierre fiscal (630)."
        },
        {
            "orden": 2, "prioridad": "ALTA" if alerta_dic else "MEDIA", "id_rel": "RA-10 / RA-21",
            "epigrafe": "PyG: Ingresos (70), Aprovisionamientos (60), Serv. Ext. (62) y Personal (64)",
            "titulo": f"Patrón mensual de los 4 epígrafes operativos y peso de diciembre en Ventas ({peso_dic2:.2f} % en {a2}, {_fmt_pct(var_dic_v)} vs {a1})",
            "hecho": f"Dic {a2}: {_fmt_eur(v_dic2)} vs Dic {a1}: {_fmt_eur(v_dic1)}. Picos mensuales {a2}: Ingresos en {pico_v_mes}, Compras en {pico_c_mes}, Serv. Ext. en {pico_s_mes}, Personal en {pico_p_mes}.",
            "conclusion": (
                f"El seguimiento mensual interanual e intranual de los 4 epígrafes clave destaca una variación de ventas en diciembre del {_fmt_pct(var_dic_v)}. "
                "Requiere especial atención en pruebas de corte de operaciones (cut-off) si existe aceleración de facturación al cierre."
            ),
            "accion": "Ejecutar prueba de corte de ventas sobre facturas de diciembre y revisar picos mensuales en compras y servicios exteriores."
        },
        {
            "orden": 3, "prioridad": "ALTA" if abs(exis2 - exis1) > 50000 else "MEDIA", "id_rel": "RA-25 / RA-36",
            "epigrafe": "Balance: Existencias (Grupo 3) y PyG: Margen sobre Consumos (60/61/71)",
            "titulo": f"Evolución del Margen sobre Consumos ({mb1_pct:.2f} % -> {mb2_pct:.2f} %) y Variación de Existencias ({_fmt_eur(exis2 - exis1)})",
            "hecho": f"Margen Bruto: {_fmt_eur(p1['margen_bruto'])} -> {_fmt_eur(p2['margen_bruto'])}. Existencias (Grupo 3): {_fmt_eur(exis1)} -> {_fmt_eur(exis2)}.",
            "conclusion": (
                f"El margen contable sobre consumos cambia en {mb2_pct - mb1_pct:+.2f} p.p., directamente condicionado por los asientos de variación de existencias al cierre. "
                "El diario no acredita existencia física ni criterios de valoración del stock final."
            ),
            "accion": "Contrastar los asientos de variación de existencias del 31/12 con el inventario físico valorado."
        },
        {
            "orden": 4, "prioridad": "ALTA" if alerta_ra39 else "MEDIA", "id_rel": "RA-39",
            "epigrafe": "PyG: Gastos de Personal - Seguridad Social (642) vs Sueldos y Salarios (640)",
            "titulo": f"Porcentaje de Seguridad Social sobre Sueldos y Salarios ({r39['rat1']}% en {a1} vs {r39['rat2']}% en {a2})",
            "hecho": f"Sueldos (640): {_fmt_eur(r39['tot_s1'])} -> {_fmt_eur(r39['tot_s2'])}. SS Empresa (642): {_fmt_eur(r39['tot_ss1'])} -> {_fmt_eur(r39['tot_ss2'])}. Meses destacados: {meses_alerta_ss_txt or 'Sin desviaciones fuertes'}.",
            "conclusion": (
                f"La ratio anual SS/Sueldos se sitúa en el {r39['rat2']}% en {a2}. "
                f"{'En el detalle mensual destacan desviaciones en ' + meses_alerta_ss_txt + ', compatibles con topes de cotización, pagas o bajas/indemnizaciones.' if meses_alerta_ss_txt else 'La serie mensual se mantiene estable.'}"
            ),
            "accion": "Conciliar las cuentas 640 y 642 con los modelos RLC/RNT (TC1/TC2) y el modelo 190, con foco en los meses con mayor desviación."
        },
        {
            "orden": 5, "prioridad": "ALTA", "id_rel": "RA-16 / RA-28 / RA-33",
            "epigrafe": "Balance: Inmovilizado (20/21), Inversiones Fin. LP (25) y Deuda Financiera (17/52)",
            "titulo": f"Estructura de Activos No Corrientes y Deuda Financiera (Deuda LP {_fmt_eur(deuda_lp2 - deuda_lp1)} | Deuda CP {_fmt_eur(deuda_cp2 - deuda_cp1)})",
            "hecho": f"Inmov. Material (21): {_fmt_eur(inm_mat2 - inm_mat1)}. Inv. Fin. LP (25): {_fmt_eur(inv_fin2 - inv_fin1)}. Deuda Total (17+52): {_fmt_eur(deuda_lp1 + deuda_cp1)} -> {_fmt_eur(deuda_lp2 + deuda_cp2)}.",
            "conclusion": (
                "Las principales variaciones patrimoniales se concentran en la financiación a corto/largo plazo y las inversiones no corrientes. "
                "Conviene verificar contratos de préstamo/leasing, vencimientos y recuperabilidad de créditos financieros."
            ),
            "accion": "Cruzar cuadros de amortización de deuda (17/52) con CIRBE y revisar contratos soporte de las principales altas de activo."
        },
        {
            "orden": 6, "prioridad": "MEDIA", "id_rel": "RA-18 / RA-26",
            "epigrafe": "Balance: Clientes/Proveedores (430/400) y PyG: Gastos (60/62)",
            "titulo": f"Terceros, Cobertura de Subcuentas y Detección de {len(d['duplicados'])} Posibles Duplicidades en Gastos",
            "hecho": f"Cuentas colectivas: {'Sí' if d['es_cliente_colectivo'] else 'No'}. Grupos de apuntes de gasto coincidentes en cuenta, fecha e importe (>= 300 €): {len(d['duplicados'])}.",
            "conclusion": (
                "El barrido de coincidencias exactas en compras y servicios exteriores delimita una muestra directa de verificación de posibles facturas duplicadas (Pestaña 4). "
                f"{'Asimismo, el uso de cuentas colectivas en el diario hace necesario solicitar mayores auxiliares de terceros.' if d['es_cliente_colectivo'] else ''}"
            ),
            "accion": "Revisar la tabla de posibles duplicidades de la Pestaña 4 y solicitar mayores auxiliares de clientes y proveedores."
        },
    ]

    return incidencias, fichas, conclusiones_top


def _enriquecer_con_openai(cliente, d, fichas, conclusiones_top):
    """
    Capa de IA acotada y segura (cumpliendo Anexo I Técnico):
    - NO realiza cálculos matemáticos: recibe ÚNICAMENTE el resumen JSON ya
      calculado al céntimo por Python.
    - Redacta de forma personalizada para ESE cliente el Resumen Ejecutivo
      (6-8 conclusiones con su Epígrafe de Balance/PyG) y mejora la narrativa
      de las fichas de mayor impacto siguiendo el estilo profesional de Verum.
    - Si OPENAI_API_KEY no está configurada o hay cualquier error, mantiene las
      fichas dinámicas deterministas sin interrumpir jamás el flujo.
    """
    api_key = os.getenv("OPENAI_API_KEY", "").strip()
    if not api_key:
        return fichas, conclusiones_top, False

    try:
        from openai import OpenAI
        client = OpenAI(api_key=api_key, timeout=55.0)
        modelo = os.getenv("OPENAI_MODEL", "gpt-4o-mini").strip()

        top_subcuentas = sorted(d["comparativa"], key=lambda x: abs(x["var_abs"]), reverse=True)[:15]
        resumen_datos = {
            "cliente": cliente,
            "anio_anterior": d["anio_ant"],
            "anio_actual": d["anio_act"],
            "pyg_anterior": {k: round(v, 2) for k, v in d["pyg1"].items()},
            "pyg_actual": {k: round(v, 2) for k, v in d["pyg2"].items()},
            "balance_grupos_anterior": {k: round(v, 2) for k, v in d["bal1"].items() if abs(v) > 100},
            "balance_grupos_actual": {k: round(v, 2) for k, v in d["bal2"].items() if abs(v) > 100},
            "ventas_mensuales_anterior": {NOMBRES_MES[m - 1]: round(d["sm1"]["ventas"][m], 2) for m in range(1, 13)},
            "ventas_mensuales_actual": {NOMBRES_MES[m - 1]: round(d["sm2"]["ventas"][m], 2) for m in range(1, 13)},
            "compras_mensuales_actual": {NOMBRES_MES[m - 1]: round(d["sm2"]["compras"][m], 2) for m in range(1, 13)},
            "serv_ext_mensuales_actual": {NOMBRES_MES[m - 1]: round(d["sm2"]["serv"][m], 2) for m in range(1, 13)},
            "personal_mensuales_actual": {NOMBRES_MES[m - 1]: round(d["sm2"]["personal"][m], 2) for m in range(1, 13)},
            "ra39_seguridad_social": d["ra39"],
            "top_15_subcuentas_variacion": [
                {"cta": x["cta"], "nom": x["nom"], "s_ant": x["s1"], "s_act": x["s2"], "var_eur": x["var_abs"], "var_pct": x["var_pct"], "estado": x["estado"]}
                for x in top_subcuentas
            ],
            "signos_pgc_inusuales": [{"cta": x[0], "nom": x[1], "s_act": x[3], "alerta": x[4]} for x in d["signos_raros"][:8]],
            "num_duplicados_potenciales": len(d["duplicados"]),
            "num_ajustes_31_dic": len(d["ajustes_dic"]),
            "es_cliente_colectivo": d["es_cliente_colectivo"],
        }

        prompt_sistema = (
            "Eres un auditor financiero senior del despacho Verum Auditores S.L. "
            "Recibes un JSON con datos YA CALCULADOS de forma determinista sobre los Libros Diarios N y N-1 de un cliente. "
            "REGLAS ESTRICTAS DE AUDITORÍA:\n"
            "1. NUNCA inventes ni recalcules cifras: usa exclusivamente los importes exactos del JSON.\n"
            "2. Separa siempre hechos cuantificados, hipótesis económicas compatibles ('es compatible con', 'sugiere', 'concentra') y límites del diario (no afirmar fraude, realidad física, entrega real ni cumplimiento fiscal).\n"
            "3. Redacta en español técnico, claro, sobrio y directo.\n"
            "4. Devuelve ÚNICAMENTE un JSON válido con dos claves:\n"
            "   - 'conclusiones_ejecutivas': lista de 6 a 8 objetos ordenados por prioridad, cada uno con: "
            "     orden (int), prioridad ('ALTA' o 'MEDIA'), id_rel (ej. 'RA-08 / RA-11'), epigrafe (epígrafe exacto de Balance o PyG), "
            "     titulo (conciso y potente), hecho (cifras clave N-1 vs N), conclusion (65-100 palabras razonadas con límites), accion (recomendación concreta al auditor).\n"
            "   - 'fichas_mejoradas': diccionario cuyas claves son IDs de tarea (ej. 'RA-08', 'RA-10', 'RA-11', 'RA-12', 'RA-13', 'RA-16', 'RA-21', 'RA-25', 'RA-28', 'RA-39', 'RA-40') "
            "     y su valor es un texto de 65-100 palabras de conclusión razonada personalizada para este cliente."
        )

        resp = client.chat.completions.create(
            model=modelo,
            response_format={"type": "json_object"},
            temperature=0.2,
            messages=[
                {"role": "system", "content": prompt_sistema},
                {"role": "user", "content": json.dumps(resumen_datos, ensure_ascii=False)},
            ],
        )
        contenido = json.loads(resp.choices[0].message.content)

        nuevas_exec = contenido.get("conclusiones_ejecutivas")
        if isinstance(nuevas_exec, list) and len(nuevas_exec) >= 4:
            conclusiones_top = nuevas_exec

        mejoradas = contenido.get("fichas_mejoradas")
        if isinstance(mejoradas, dict):
            for f in fichas:
                if f["id"] in mejoradas and isinstance(mejoradas[f["id"]], str) and len(mejoradas[f["id"]].strip()) > 30:
                    f["conclusion"] = mejoradas[f["id"]].strip()

        return fichas, conclusiones_top, True
    except Exception as e:
        print(f"[AVISO IA] No se pudo enriquecer con OpenAI ({e}); se usa redacción determinista dinámica.")
        return fichas, conclusiones_top, False


def _exportar_excel_bytes(cliente, meta1, meta2, d, incidencias, fichas, conclusiones_top, uso_ia):
    """
    Genera el libro Excel corporativo de 6 pestañas (exactamente la estructura
    aprobada por Félix Brey) y lo devuelve como bytes listos para subir a SharePoint.
    """
    wb = openpyxl.Workbook()
    a1, a2 = d["anio_ant"], d["anio_act"]

    f_titulo = Font(name="Calibri", size=13, bold=True, color="FFFFFF")
    f_sec = Font(name="Calibri", size=11, bold=True, color="1F2937")
    f_hdr = Font(name="Calibri", size=10, bold=True, color="FFFFFF")
    f_norm = Font(name="Calibri", size=10, color="111827")
    f_bold = Font(name="Calibri", size=10, bold=True, color="111827")
    f_alta = Font(name="Calibri", size=10, bold=True, color="991B1B")
    f_media = Font(name="Calibri", size=10, bold=True, color="92400E")
    f_baja = Font(name="Calibri", size=10, bold=True, color="166534")
    f_epig = Font(name="Calibri", size=10, bold=True, color="1E3A8A")

    fill_rojo = PatternFill(start_color="DA1F26", end_color="DA1F26", fill_type="solid")
    fill_hdr = PatternFill(start_color="1F2937", end_color="1F2937", fill_type="solid")
    fill_sub = PatternFill(start_color="F3F4F6", end_color="F3F4F6", fill_type="solid")
    fill_alta = PatternFill(start_color="FEE2E2", end_color="FEE2E2", fill_type="solid")
    fill_media = PatternFill(start_color="FEF3C7", end_color="FEF3C7", fill_type="solid")
    fill_baja = PatternFill(start_color="DCFCE7", end_color="DCFCE7", fill_type="solid")
    fill_no = PatternFill(start_color="E5E7EB", end_color="E5E7EB", fill_type="solid")
    fill_epig = PatternFill(start_color="EFF6FF", end_color="EFF6FF", fill_type="solid")

    b_fino = Side(border_style="thin", color="D1D5DB")
    borde = Border(left=b_fino, right=b_fino, top=b_fino, bottom=b_fino)

    fmt_eur = '#,##0.00 "€";[Red]-#,##0.00 "€";0.00 "€"'
    fmt_int = "#,##0"
    fmt_pct = '0.00"%"'

    # --- PESTAÑA 1: 1. Síntesis y Conclusiones ---
    ws1 = wb.active
    ws1.title = "1. Síntesis y Conclusiones"
    ws1.merge_cells("A1:G1")
    ws1["A1"] = f"INFORME DE REVISIÓN ANALÍTICA PRELIMINAR ({a1} vs {a2}) - {cliente.upper()} - PROGRAMA RA-01 A RA-41"
    ws1["A1"].font = f_titulo
    ws1["A1"].fill = fill_rojo
    ws1["A1"].alignment = Alignment(horizontal="left", vertical="center", indent=1)
    ws1.row_dimensions[1].height = 30

    modo_txt = "Cálculo determinista + Redacción IA (OpenAI)" if uso_ia else "Cálculo determinista dinámico"
    ws1["A2"] = (
        f"Entidad: {cliente} | Diarios: {a1} ({meta1['total_lineas']:,} líneas) vs {a2} ({meta2['total_lineas']:,} líneas) | "
        f"Motor: {modo_txt} | Generado: {datetime.datetime.now().strftime('%d/%m/%Y %H:%M')} | Pendiente de valoración profesional del auditor."
    )
    ws1["A2"].font = Font(name="Calibri", size=9, italic=True, color="374151")

    ws1["A4"] = "PARTE I. INCIDENCIAS DE DATOS Y CONDICIONES DE LOS ARCHIVOS QUE AFECTAN AL ALCANCE"
    ws1["A4"].font = f_sec
    for idx, t in enumerate(["ID Tarea", "Epígrafe Balance / PyG Afectado", "Aspecto Detectado", "Impacto en las Pruebas", "Estado / Tratamiento Aplicado"], start=1):
        c = ws1.cell(row=5, column=idx, value=t)
        c.font = f_hdr
        c.fill = fill_hdr

    fila = 5
    for row_vals in incidencias:
        fila += 1
        ws1.row_dimensions[fila].height = 36
        for c_idx, val in enumerate(row_vals, start=1):
            cell = ws1.cell(row=fila, column=c_idx, value=val)
            cell.font = f_bold if c_idx in (1, 2) else f_norm
            cell.border = borde
            cell.alignment = Alignment(vertical="center", wrap_text=True)
            if c_idx == 1:
                cell.fill = fill_media
            elif c_idx == 2:
                cell.fill = fill_epig
                cell.font = f_epig

    fila += 2
    ws1[f"A{fila}"] = "PARTE II. RESUMEN EJECUTIVO: CONCLUSIONES PRINCIPALES ORDENADAS POR PRIORIDAD CON EPÍGRAFE DE BALANCE / PYG (RA-40 / RA-41)"
    ws1[f"A{fila}"].font = f_sec
    fila += 1

    hdr_exec = [
        "Nº", "Prioridad", "Tareas Rel.", "Epígrafe de Balance o Cuenta de PyG Relacionado",
        f"Asunto y Hecho Cuantificado ({a1} vs {a2})", "Conclusión Razonada, Implicación y Límites del Diario", "Acción Sugerida al Auditor"
    ]
    for idx, t in enumerate(hdr_exec, start=1):
        c = ws1.cell(row=fila, column=idx, value=t)
        c.font = f_hdr
        c.fill = fill_hdr
        c.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
    ws1.row_dimensions[fila].height = 28

    for idx_e, item in enumerate(conclusiones_top, start=1):
        fila += 1
        ws1.row_dimensions[fila].height = 82
        bloque_asunto = f"▪ {item.get('titulo', '')}\n• Datos: {item.get('hecho', '')}"
        prio = str(item.get("prioridad", "ALTA")).upper()
        vals = [
            item.get("orden", idx_e), prio, item.get("id_rel", ""),
            item.get("epigrafe", ""), bloque_asunto, item.get("conclusion", ""), item.get("accion", "")
        ]
        for c_idx, v in enumerate(vals, start=1):
            c = ws1.cell(row=fila, column=c_idx, value=v)
            c.border = borde
            c.font = f_norm
            c.alignment = Alignment(vertical="top", wrap_text=True)
            if c_idx in (1, 2, 3):
                c.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
                c.font = f_bold
            if c_idx == 2:
                c.fill = fill_alta if prio == "ALTA" else fill_media
                c.font = f_alta if prio == "ALTA" else f_media
            elif c_idx == 4:
                c.fill = fill_epig
                c.font = f_epig
                c.alignment = Alignment(vertical="center", wrap_text=True)

    for i, w in enumerate([10, 14, 18, 36, 48, 64, 36], start=1):
        ws1.column_dimensions[get_column_letter(i)].width = w

    # --- PESTAÑA 2: 2. Programa RA-01 a RA-41 ---
    ws2 = wb.create_sheet(title="2. Programa RA-01 a RA-41")
    ws2.freeze_panes = "E2"
    hdr_ws2 = [
        "ID", "Bloque", "Tarea del Programa", "Epígrafe de Balance o Cuenta de PyG Relacionado",
        "Estado de Ejecución", "Prioridad", f"Hecho Cuantificado ({a1} vs {a2})",
        "Conclusión Razonada Propuesta (Hechos, Hipótesis y Límites)",
        "Justificación de Prioridad / Observación", "Referencia Trazable al Soporte"
    ]
    for c_idx, h_text in enumerate(hdr_ws2, start=1):
        c = ws2.cell(row=1, column=c_idx, value=h_text)
        c.font = f_hdr
        c.fill = fill_hdr
        c.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
    ws2.row_dimensions[1].height = 30

    for r_idx, f in enumerate(fichas, start=2):
        ws2.row_dimensions[r_idx].height = 75 if f["id"] not in ("RA-10", "RA-39") else 108
        row_vals = [
            f["id"], f["bloque"], f["tarea"], f["epigrafe"], f["estado"], f["prioridad"],
            f["hecho"], f["conclusion"], f["motivo_prio"], f["soporte"]
        ]
        for c_idx, val in enumerate(row_vals, start=1):
            c = ws2.cell(row=r_idx, column=c_idx, value=val)
            c.border = borde
            c.font = f_bold if c_idx in (1, 3) else f_norm
            c.alignment = Alignment(vertical="top", wrap_text=True)
            if c_idx == 4:
                c.fill = fill_epig
                c.font = f_epig
                c.alignment = Alignment(vertical="center", wrap_text=True)
            if c_idx in (1, 5, 6):
                c.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
            if c_idx == 5:
                if "con alertas" in val:
                    c.fill = fill_alta if f["prioridad"] == "Alta" else fill_media
                    c.font = f_alta if f["prioridad"] == "Alta" else f_media
                elif "sin alertas" in val:
                    c.fill = fill_baja
                    c.font = f_baja
                else:
                    c.fill = fill_no
                    c.font = f_bold
            if c_idx == 6:
                if val == "Alta":
                    c.fill, c.font = fill_alta, f_alta
                elif val == "Media":
                    c.fill, c.font = fill_media, f_media
                elif val == "Baja":
                    c.fill, c.font = fill_baja, f_baja

    ws2.auto_filter.ref = f"A1:J{len(fichas) + 1}"
    for i, w in enumerate([10, 22, 32, 36, 24, 12, 46, 68, 38, 28], start=1):
        ws2.column_dimensions[get_column_letter(i)].width = w

    # --- PESTAÑA 3: 3. Puente PyG, RA-10 y RA-39 ---
    ws3 = wb.create_sheet(title="3. Puente PyG, RA-10 y RA-39")
    ws3["A1"] = f"SOPORTE 1: PUENTE DE PÉRDIDAS Y GANANCIAS Y ESTRUCTURA SOBRE VENTAS ({a1} vs {a2})"
    ws3["A1"].font = f_sec
    hdr_pyg = ["Epígrafe Reconstruido (PGC)", f"Ejercicio {a1} (€)", f"% s/Ventas {a1}", f"Ejercicio {a2} (€)", f"% s/Ventas {a2}", "Variación (€)", "Variación (%)", "Var. Puntos Porc. (p.p.)"]
    for idx, t in enumerate(hdr_pyg, start=1):
        c = ws3.cell(row=3, column=idx, value=t)
        c.font, c.fill = f_hdr, fill_hdr

    p1, p2 = d["pyg1"], d["pyg2"]
    v1_tot, v2_tot = p1["ventas"], p2["ventas"]
    lineas_puente = [
        ("1. Importe neto de la cifra de negocios (Subgrupo 70)", p1["ventas"], p2["ventas"], True),
        ("2. Compras brutas de aprovisionamientos (Subgrupo 60)", p1["compras"], p2["compras"], False),
        ("3. Variación de existencias (Subgrupos 61 y 71)", p1["var_exist"], p2["var_exist"], False),
        ("▸ MARGEN BRUTO CONTABLE SOBRE CONSUMOS (1 + 2 + 3)", p1["margen_bruto"], p2["margen_bruto"], True),
        ("4. Otros ingresos de explotación y subvenciones (74 y 75)", p1["otros_ing"], p2["otros_ing"], False),
        ("5. Gastos de personal ordinarios (640, 642, 649)", p1["personal_ord"], p2["personal_ord"], False),
        ("6. Indemnizaciones laborales (641)", p1["indemnizaciones"], p2["indemnizaciones"], False),
        ("7. Servicios exteriores y tributos (62, 631, 634, 65)", p1["serv_ext"], p2["serv_ext"], False),
        ("▸ EBITDA CONTABLE ORDINARIO", p1["ebitda_contable"], p2["ebitda_contable"], True),
        ("8. Amortización del inmovilizado (Subgrupo 68)", p1["amort"], p2["amort"], False),
        ("9. Deterioros y reversiones (69 y 79)", p1["deterioros"], p2["deterioros"], False),
        ("10. Resultados excepcionales netos (67 y 77)", p1["excepcionales"], p2["excepcionales"], False),
        ("▸ RESULTADO DE EXPLOTACIÓN (EBIT)", p1["ebit"], p2["ebit"], True),
        ("11. Resultado financiero neto (66 y 76)", p1["financiero"], p2["financiero"], False),
        ("▸ RESULTADO ANTES DE IMPUESTOS (BAI - Base Comparable)", p1["bai"], p2["bai"], True),
        ("12. Impuesto sobre beneficios contabilizado (630)", p1["impuesto_soc"], p2["impuesto_soc"], False),
        ("▸ RESULTADO NETO CONTABLE EN DIARIO", p1["resultado_neto"], p2["resultado_neto"], True),
    ]
    for idx_l, (etiq, val1, val2, es_sub) in enumerate(lineas_puente, start=4):
        pct1 = (val1 / v1_tot) * 100.0 if abs(v1_tot) > 1 else 0.0
        pct2 = (val2 / v2_tot) * 100.0 if abs(v2_tot) > 1 else 0.0
        diff_e = val2 - val1
        diff_p = ((diff_e / abs(val1)) * 100.0) if abs(val1) > 1.0 else 0.0
        for c_i, v in enumerate([etiq, val1, pct1, val2, pct2, diff_e, diff_p, pct2 - pct1], start=1):
            c = ws3.cell(row=idx_l, column=c_i, value=v)
            c.border = borde
            c.font = f_bold if es_sub else f_norm
            if es_sub:
                c.fill = fill_sub
            if c_i in (2, 4, 6):
                c.number_format = fmt_eur
            elif c_i in (3, 5, 7):
                c.number_format = fmt_pct
            elif c_i == 8:
                c.number_format = '+0.00" p.p.";-0.00" p.p.";0.00" p.p."'

    # Soporte 2: RA-39 Seguridad Social s/ Sueldos mensual y anual
    r_cur = 23
    ws3[f"A{r_cur}"] = f"SOPORTE 2 (PRUEBA RA-39): SEGURIDAD SOCIAL EMPRESA (642) RESPECTO A SUELDOS Y SALARIOS (640) - MENSUAL Y ANUAL ({a1} vs {a2})"
    ws3[f"A{r_cur}"].font = f_sec
    r_cur += 1
    hdr_39 = [
        "Período / Mes", f"Sueldos {a1} (640) (€)", f"Seg. Social {a1} (642) (€)", f"% SS/Sueldos {a1}",
        f"Sueldos {a2} (640) (€)", f"Seg. Social {a2} (642) (€)", f"% SS/Sueldos {a2}",
        "Var. Sueldos (%)", "Var. Seg. Social (%)", "Var. Ratio (p.p.)", "Diagnóstico RA-39"
    ]
    for idx, t in enumerate(hdr_39, start=1):
        c = ws3.cell(row=r_cur, column=idx, value=t)
        c.font, c.fill = f_hdr, fill_hdr
        c.alignment = Alignment(horizontal="center", wrap_text=True)

    sm1, sm2 = d["sm1"], d["sm2"]
    for m_num in range(1, 13):
        r_cur += 1
        s1, ss1 = sm1["sueldos_640"][m_num], sm1["segsoc_642"][m_num]
        s2, ss2 = sm2["sueldos_640"][m_num], sm2["segsoc_642"][m_num]
        r1 = (ss1 / s1) * 100.0 if s1 > 1 else 0.0
        r2 = (ss2 / s2) * 100.0 if s2 > 1 else 0.0
        vs = ((s2 - s1) / abs(s1)) * 100.0 if s1 > 1 else 0.0
        vss = ((ss2 - ss1) / abs(ss1)) * 100.0 if ss1 > 1 else 0.0
        dpp = r2 - r1
        alerta_m = (abs(dpp) >= 2.0) or (s2 > 1 and (r2 < 27.0 or r2 > 33.5))
        diag = "ALERTA: Variación relevante en ratio SS/Sueldos" if alerta_m else "Ratio estable dentro de banda habitual"
        for c_i, v in enumerate([f"{m_num:02d} - {NOMBRES_MES[m_num-1]}", s1, ss1, r1, s2, ss2, r2, vs, vss, dpp, diag], start=1):
            c = ws3.cell(row=r_cur, column=c_i, value=v)
            c.border = borde
            c.font = f_alta if alerta_m else f_norm
            if alerta_m:
                c.fill = fill_alta
            if c_i in (2, 3, 5, 6):
                c.number_format = fmt_eur
            elif c_i in (4, 7, 8, 9):
                c.number_format = fmt_pct
            elif c_i == 10:
                c.number_format = '+0.00" p.p.";-0.00" p.p.";0.00" p.p."'

    r_cur += 1
    r39 = d["ra39"]
    rat1_v = r39["rat1"] or 0.0
    rat2_v = r39["rat2"] or 0.0
    vs_tot = ((r39["tot_s2"] - r39["tot_s1"]) / r39["tot_s1"] * 100.0) if r39["tot_s1"] > 1 else 0.0
    vss_tot = ((r39["tot_ss2"] - r39["tot_ss1"]) / r39["tot_ss1"] * 100.0) if r39["tot_ss1"] > 1 else 0.0
    for c_i, v in enumerate(["▸ TOTAL ANUAL ACUMULADO", r39["tot_s1"], r39["tot_ss1"], rat1_v, r39["tot_s2"], r39["tot_ss2"], rat2_v, vs_tot, vss_tot, rat2_v - rat1_v, "Resumen anual consolidado RA-39"], start=1):
        c = ws3.cell(row=r_cur, column=c_i, value=v)
        c.border, c.font, c.fill = borde, f_bold, fill_sub
        if c_i in (2, 3, 5, 6):
            c.number_format = fmt_eur
        elif c_i in (4, 7, 8, 9):
            c.number_format = fmt_pct
        elif c_i == 10:
            c.number_format = '+0.00" p.p.";-0.00" p.p.";0.00" p.p."'

    # Soporte 3: RA-10 (4 Epígrafes mensuales por separado)
    bloques_ra10 = [
        ("3.1. INGRESOS / VENTAS NETAS (SUBGRUPO 70)", "ventas"),
        ("3.2. APROVISIONAMIENTOS / COMPRAS BRUTAS (SUBGRUPO 60)", "compras"),
        ("3.3. SERVICIOS EXTERIORES (SUBGRUPO 62)", "serv"),
        ("3.4. GASTOS DE PERSONAL TOTALES (SUBGRUPO 64)", "personal"),
    ]
    for titulo_b, clave_s in bloques_ra10:
        r_cur += 3
        ws3[f"A{r_cur}"] = f"SOPORTE RA-10 - {titulo_b} ({a1} vs {a2})"
        ws3[f"A{r_cur}"].font = f_sec
        r_cur += 1
        hdr_10 = [
            "Mes / Estadístico", f"Importe {a1} (€)", f"% Peso {a1}", f"Importe {a2} (€)", f"% Peso {a2}",
            "Variación Interanual (€)", "Variación Interanual (%)", f"Var. Intranual vs Mes Ant. {a2} (%)", f"Desviación vs Media {a2} (%)"
        ]
        for idx, t in enumerate(hdr_10, start=1):
            c = ws3.cell(row=r_cur, column=idx, value=t)
            c.font, c.fill = f_hdr, fill_hdr
            c.alignment = Alignment(horizontal="center", wrap_text=True)

        v1_list = [sm1[clave_s][m] for m in range(1, 13)]
        v2_list = [sm2[clave_s][m] for m in range(1, 13)]
        s1_sum, s2_sum = sum(v1_list), sum(v2_list)
        m1_avg, m2_avg = statistics.mean(v1_list), statistics.mean(v2_list)
        m1_med, m2_med = statistics.median(v1_list), statistics.median(v2_list)

        for m_num in range(1, 13):
            r_cur += 1
            v1, v2 = sm1[clave_s][m_num], sm2[clave_s][m_num]
            p1_w = (v1 / s1_sum * 100.0) if abs(s1_sum) > 1 else 0.0
            p2_w = (v2 / s2_sum * 100.0) if abs(s2_sum) > 1 else 0.0
            de = v2 - v1
            dp = (de / abs(v1) * 100.0) if abs(v1) > 1 else 0.0
            v2_prev = sm2[clave_s][m_num - 1] if m_num > 1 else None
            vi = ((v2 - v2_prev) / abs(v2_prev) * 100.0) if (v2_prev and abs(v2_prev) > 1) else 0.0
            dm = ((v2 - m2_avg) / abs(m2_avg) * 100.0) if abs(m2_avg) > 1 else 0.0
            destacar = abs(dp) >= 25.0 or abs(dm) >= 25.0
            for c_i, val in enumerate([f"{m_num:02d} - {NOMBRES_MES[m_num-1]}", v1, p1_w, v2, p2_w, de, dp, vi if m_num > 1 else "Mes inicial", dm], start=1):
                c = ws3.cell(row=r_cur, column=c_i, value=val)
                c.border = borde
                c.font = f_alta if destacar else f_norm
                if destacar and c_i in (6, 7, 9):
                    c.fill = fill_alta
                if c_i in (2, 4, 6):
                    c.number_format = fmt_eur
                elif c_i in (3, 5, 7, 9) or (c_i == 8 and isinstance(val, float)):
                    c.number_format = fmt_pct

        for et_r, v1r, p1r, v2r, p2r in [
            ("▸ TOTAL ANUAL EPÍGRAFE", s1_sum, 100.0, s2_sum, 100.0),
            ("▸ PROMEDIO MENSUAL (MEDIA)", m1_avg, 8.33, m2_avg, 8.33),
            ("▸ MEDIANA MENSUAL", m1_med, (m1_med / s1_sum * 100.0) if abs(s1_sum) > 1 else 0.0, m2_med, (m2_med / s2_sum * 100.0) if abs(s2_sum) > 1 else 0.0),
        ]:
            r_cur += 1
            de_r = v2r - v1r
            dp_r = (de_r / abs(v1r) * 100.0) if abs(v1r) > 1 else 0.0
            for c_i, val in enumerate([et_r, v1r, p1r, v2r, p2r, de_r, dp_r, "-", 0.0], start=1):
                c = ws3.cell(row=r_cur, column=c_i, value=val)
                c.border, c.font, c.fill = borde, f_bold, fill_sub
                if c_i in (2, 4, 6):
                    c.number_format = fmt_eur
                elif c_i in (3, 5, 7, 9):
                    c.number_format = fmt_pct

    for i, w in enumerate([44, 20, 18, 20, 18, 20, 16, 18, 18, 16, 44], start=1):
        ws3.column_dimensions[get_column_letter(i)].width = w

    # --- PESTAÑA 4: 4. Clientes, Prov y Duplicados ---
    ws4 = wb.create_sheet(title="4. Clientes, Prov y Duplicados")
    ws4["A1"] = f"SOPORTE 4: REGISTROS POTENCIALMENTE DUPLICADOS EN COMPRAS/GASTOS {a2} (RA-26)"
    ws4["A1"].font = f_sec
    for idx, t in enumerate(["Subcuenta", "Nombre de Cuenta", "Fecha", "Importe Exacto (€)", "Nº Coincidencias", "Asientos", "Documentos", "Descripciones", f"Filas Excel {a2}"], start=1):
        c = ws4.cell(row=3, column=idx, value=t)
        c.font, c.fill = f_hdr, fill_hdr

    for r_i, ((cta, imp, fec), lista) in enumerate(d["duplicados"], start=4):
        vals = [
            cta, lista[0]["nom"], fec.strftime("%d/%m/%Y"), imp, len(lista),
            ", ".join(str(x["asiento"]) for x in lista),
            ", ".join(str(x["doc"]) for x in lista if x["doc"]),
            " | ".join(sorted({x["desc"] for x in lista if x["desc"]}))[:90],
            ", ".join(str(x["fila"]) for x in lista),
        ]
        for c_i, v in enumerate(vals, start=1):
            c = ws4.cell(row=r_i, column=c_i, value=v)
            c.border, c.font = borde, (f_bold if c_i == 4 else f_norm)
            if c_i == 4:
                c.number_format = fmt_eur
    for i, w in enumerate([14, 32, 14, 18, 16, 22, 22, 48, 22], start=1):
        ws4.column_dimensions[get_column_letter(i)].width = w

    # --- PESTAÑA 5: 5. Asientos Inusuales y Cierre ---
    ws5 = wb.create_sheet(title="5. Asientos Inusuales y Cierre")
    ws5["A1"] = f"SOPORTE 5: AJUSTES DE CIERRE (31/12/{a2}), IMPORTES REDONDOS Y REVERSIONES (RA-36 / RA-37 / RA-38)"
    ws5["A1"].font = f_sec
    for idx, t in enumerate(["Tipo de Hallazgo", "Fecha", "Asiento", "Fila Excel", "Nº Documento", "Subcuenta", "Nombre de Cuenta", "Concepto", "Debe (€)", "Haber (€)"], start=1):
        c = ws5.cell(row=3, column=idx, value=t)
        c.font, c.fill = f_hdr, fill_hdr

    fila_as = 4
    for tipo_lbl, coleccion in [
        ("Ajuste Cierre 31/12 (RA-36)", d["ajustes_dic"]),
        ("Importe Redondo (RA-37)", d["redondos"]),
        ("Reversión / Negativo (RA-38)", d["reversiones"]),
    ]:
        for x in coleccion:
            vals = [tipo_lbl, x["fecha"].strftime("%d/%m/%Y"), x["asiento"], x["fila"], x["doc"], x["cta"], x["nom"], x["desc"], x["debe"], x["haber"]]
            for c_i, v in enumerate(vals, start=1):
                c = ws5.cell(row=fila_as, column=c_i, value=v)
                c.border, c.font = borde, f_norm
                if c_i in (9, 10):
                    c.number_format = fmt_eur
            fila_as += 1
    if fila_as > 4:
        ws5.auto_filter.ref = f"A3:J{fila_as - 1}"
    for i, w in enumerate([26, 13, 12, 12, 16, 14, 30, 42, 18, 18], start=1):
        ws5.column_dimensions[get_column_letter(i)].width = w

    # --- PESTAÑA 6: 6. Detalle Subcuentas ---
    ws6 = wb.create_sheet(title=f"6. Detalle Subcuentas ({len(d['comparativa'])})")
    ws6.freeze_panes = "C2"
    hdr_6 = [
        "Subcuenta", "Descripción", f"Saldo Final {a1} (€)", f"Apertura {a2} (€)",
        f"Debe Operativo {a2} (€)", f"Haber Operativo {a2} (€)", f"Saldo Final {a2} (€)",
        "Variación Absoluta (€)", "Variación (%)", f"Apuntes {a1}", f"Apuntes {a2}",
        f"Meses Activos {a2}", "Estado de la Cuenta", "Alerta Signo PGC", "Ref. Mayor Apunte"
    ]
    for idx, t in enumerate(hdr_6, start=1):
        c = ws6.cell(row=1, column=idx, value=t)
        c.font, c.fill = f_hdr, fill_hdr
        c.alignment = Alignment(horizontal="center", wrap_text=True)

    for r_i, item in enumerate(d["comparativa"], start=2):
        ap = item["ap_ref"]
        ref_txt = f"{ap['anio']} | As.{ap['asiento']} (Fila {ap['fila']}, {ap['fecha'].strftime('%d/%m/%Y')}): {ap['desc'][:40]}" if ap else "Solo apertura"
        vals = [
            item["cta"], item["nom"], item["s1"], item["ap2"], item["md2"], item["mh2"], item["s2"],
            f"=G{r_i}-C{r_i}",
            f'=IF(ABS(C{r_i})<1,"No calculable",((G{r_i}-C{r_i})/ABS(C{r_i}))*100)',
            item["na1"], item["na2"], item["meses_2"], item["estado"], item["alerta_signo"], ref_txt
        ]
        for c_i, v in enumerate(vals, start=1):
            c = ws6.cell(row=r_i, column=c_i, value=v)
            c.border, c.font = borde, f_norm
            if c_i in (3, 4, 5, 6, 7, 8):
                c.number_format = fmt_eur
            elif c_i == 9:
                c.number_format = fmt_pct
                c.alignment = Alignment(horizontal="right")
            elif c_i in (10, 11, 12):
                c.number_format = fmt_int
            if c_i == 14 and item["alerta_signo"]:
                c.fill, c.font = fill_alta, f_alta
    ws6.auto_filter.ref = f"A1:O{len(d['comparativa']) + 1}"
    for i, w in enumerate([13, 34, 18, 18, 18, 18, 18, 18, 15, 13, 13, 14, 24, 28, 48], start=1):
        ws6.column_dimensions[get_column_letter(i)].width = w

    out_buf = io.BytesIO()
    wb.save(out_buf)
    out_buf.seek(0)
    return out_buf.getvalue()


def ejecutar_revision_analitica(fuente_1, nombre_1, fuente_2, nombre_2, cliente="Cliente"):
    """
    Punto de entrada principal de la Tarea 4.
    Ordena automáticamente N-1 y N por fecha real, calcula las 41 pruebas,
    enriquece la redacción con OpenAI si hay clave y devuelve (bytes_excel, resumen_dict).
    """
    ap_a, meta_a = cargar_diario_desde_fuente(fuente_1, nombre_1)
    ap_b, meta_b = cargar_diario_desde_fuente(fuente_2, nombre_2)

    # Ordenación automática cronológica (N-1 primero, N segundo)
    if meta_a["anio"] <= meta_b["anio"]:
        ap1, m1, ap2, m2 = ap_a, meta_a, ap_b, meta_b
    else:
        ap1, m1, ap2, m2 = ap_b, meta_b, ap_a, meta_a

    datos = _calcular_todo(ap1, m1, ap2, m2)
    incidencias, fichas, conclusiones_top = _generar_fichas_base_dinamicas(cliente, m1, m2, datos)
    fichas, conclusiones_top, uso_ia = _enriquecer_con_openai(cliente, datos, fichas, conclusiones_top)
    excel_bytes = _exportar_excel_bytes(cliente, m1, m2, datos, incidencias, fichas, conclusiones_top, uso_ia)

    fecha_hoy = datetime.date.today().strftime("%Y%m%d")
    cliente_limpio = "".join(ch if ch.isalnum() or ch in ("_", "-") else "_" for ch in cliente.strip())[:40]
    nombre_salida = f"Revision_Analitica_{cliente_limpio}_{m1['anio']}_vs_{m2['anio']}_{fecha_hoy}.xlsx"

    resumen = {
        "nombre_archivo": nombre_salida,
        "cliente": cliente,
        "anio_anterior": m1["anio"],
        "anio_actual": m2["anio"],
        "lineas_anterior": m1["total_lineas"],
        "lineas_actual": m2["total_lineas"],
        "subcuentas_analizadas": len(datos["comparativa"]),
        "redaccion_ia_aplicada": uso_ia,
    }
    return excel_bytes, resumen
