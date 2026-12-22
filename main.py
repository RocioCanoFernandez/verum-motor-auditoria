# -*- coding: utf-8 -*-
"""
================================================================================
SERVIDOR PRINCIPAL FASTAPI - MOTOR DE AUDITORÍA + LANZADOR VERUM (SEVIAI)
Cliente: Verum Auditores S.L. | Desarrollado por: SeviAI (Rocío Cano)
================================================================================
POR QUÉ ESTA ARQUITECTURA EN UN SOLO CONTENEDOR DOCKER:
1. Expone el "Lanzador Operativo Verum" en la raíz ('/') para que los auditores
   puedan seleccionar cualquier cliente de su SharePoint y lanzar las pruebas
   en 1 clic sin modificar su estructura de carpetas.
2. Expone los endpoints deterministas + IA ('/api/v1/revision-analitica' y
   '/api/v1/movimiento-inmovilizado') que tu servidor n8n invoca con los
   diarios descargados desde SharePoint para obtener el Excel terminado.
3. Actúa como puente seguro hacia los webhooks de n8n para evitar problemas de
   CORS en el navegador de los auditores.
================================================================================
"""

import os
import re
import hmac
import time
import json
import asyncio
import logging
import datetime
from collections import defaultdict, deque
import httpx
from urllib.parse import quote
from fastapi import FastAPI, UploadFile, File, Form, Header, HTTPException, Request
from fastapi.responses import Response, FileResponse, JSONResponse
from fastapi.staticfiles import StaticFiles

from motores.revision_analitica import ejecutar_revision_analitica
from motores.movimiento_inmovilizado import (
    ejecutar_movimiento_inmovilizado,
    ejecutar_movimiento_inmovilizado_desde_archivos,
)
from motores.area_personal import (
    ejecutar_area_personal_desde_archivos,
    _es_archivo_resultado_previo,
)
from motores.deuda_financiera import ejecutar_deuda_financiera_desde_archivos
from motores.revision_ccaa import ejecutar_revision_ccaa_desde_archivos
from motores.cdti_personal import ejecutar_cdti_desde_archivos
from motores.circularizacion_cp01 import ejecutar_circularizacion_cp01_desde_archivos

# Logger estructurado de auditoría y accesos (visible en tiempo real en logs de Easypanel)
logging.basicConfig(level=logging.INFO, format="%(asctime)s [%(levelname)s] %(message)s")
logger = logging.getLogger("verum.security")

# Variables de entorno configurables en Easypanel
# POR QUÉ SIN VALOR POR DEFECTO EN LANZADOR_PIN:
# Nunca debe existir una clave real o por defecto en el repositorio GitHub. Si la
# variable LANZADOR_PIN no está configurada en Easypanel, el acceso queda bloqueado.
API_SECRET_KEY = os.getenv("API_SECRET_KEY", "").strip()
LANZADOR_PIN = os.getenv("LANZADOR_PIN", "").strip()
N8N_BASE_URL = os.getenv("N8N_BASE_URL", "https://n8n-n8n.npfusf.easypanel.host").rstrip("/")

# Control anti fuerza bruta (máx. 5 intentos fallidos por IP en 15 minutos) y registro en memoria
MAX_INTENTOS_FALLIDOS = 5
VENTANA_BLOQUEO_SEG = 900
_intentos_fallidos_ip: dict[str, deque] = defaultdict(deque)
_registro_accesos: deque = deque(maxlen=500)

app = FastAPI(
    title="SeviAI - Motor de Auditoría Verum Auditores",
    version="2.6.0",
    description="Motor determinista + IA para automatización de pruebas de auditoría conectado a SharePoint vía n8n.",
)

STATIC_DIR = os.path.join(os.path.dirname(os.path.abspath(__file__)), "static")
if os.path.isdir(STATIC_DIR):
    app.mount("/static", StaticFiles(directory=STATIC_DIR), name="static")


def _ip_cliente(request: Request | None) -> str:
    """Obtiene la IP real del cliente detrás del proxy inverso de Easypanel."""
    if request is None:
        return "desconocida"
    xff = request.headers.get("x-forwarded-for", "").split(",")[0].strip()
    if xff:
        return xff
    xri = request.headers.get("x-real-ip", "").strip()
    if xri:
        return xri
    return request.client.host if request.client else "desconocida"


def _registrar_evento(evento: str, ip: str, ok: bool, detalle: dict | None = None):
    """Guarda trazabilidad de accesos y ejecuciones en logs de servidor y buffer consultable."""
    entrada = {
        "ts": datetime.datetime.now(datetime.timezone.utc).isoformat(),
        "evento": evento,
        "ip": ip,
        "ok": ok,
        **(detalle or {}),
    }
    _registro_accesos.append(entrada)
    nivel = logging.INFO if ok else logging.WARNING
    logger.log(nivel, "AUDIT_LOG %s", json.dumps(entrada, ensure_ascii=False))


def _comprobar_rate_limit(ip: str):
    """Bloquea temporalmente IPs con múltiples intentos fallidos de clave."""
    ahora = time.time()
    cola = _intentos_fallidos_ip[ip]
    while cola and (ahora - cola[0]) > VENTANA_BLOQUEO_SEG:
        cola.popleft()
    if len(cola) >= MAX_INTENTOS_FALLIDOS:
        _registrar_evento("rate_limit_bloqueo", ip, False, {"intentos_15m": len(cola)})
        raise HTTPException(
            status_code=429,
            detail="Demasiados intentos fallidos. Espera 15 minutos antes de volver a intentarlo.",
        )


def _verificar_api_key(x_api_key: str | None):
    """Protege los endpoints internos llamados desde n8n y administración."""
    if not API_SECRET_KEY or not x_api_key or not hmac.compare_digest(x_api_key.strip(), API_SECRET_KEY):
        raise HTTPException(status_code=401, detail="API Key inválida o ausente.")


def _verificar_pin(x_lanzador_pin: str | None, request: Request | None = None):
    """Protege el acceso al Lanzador Web privado de Verum Auditores sin clave por defecto."""
    ip = _ip_cliente(request)
    _comprobar_rate_limit(ip)
    if not LANZADOR_PIN:
        _registrar_evento("acceso_sin_pin_configurado", ip, False)
        raise HTTPException(
            status_code=503,
            detail="Acceso bloqueado por seguridad: configure LANZADOR_PIN en el servidor.",
        )
    pin_recibido = (x_lanzador_pin or "").strip()
    if not pin_recibido or not hmac.compare_digest(pin_recibido, LANZADOR_PIN):
        _intentos_fallidos_ip[ip].append(time.time())
        _registrar_evento("pin_invalido", ip, False, {"ruta": str(request.url.path) if request else ""})
        raise HTTPException(status_code=401, detail="Código de acceso incorrecto.")


# ==============================================================================
# 1. SALUD, AUDITORÍA DE ACCESOS Y LANZADOR WEB PRIVADO
# ==============================================================================
@app.get("/health")
def healthcheck():
    """Comprobación de estado para Easypanel y monitorización de SeviAI."""
    return {
        "status": "ok",
        "service": "SeviAI Motor Auditoria Verum",
        "openai_configured": bool(os.getenv("OPENAI_API_KEY", "").strip()),
        "pin_configured": bool(LANZADOR_PIN),
        "n8n_base_url": N8N_BASE_URL,
    }


@app.get("/api/admin/access-log")
def consultar_registro_accesos(x_api_key: str | None = Header(default=None)):
    """
    Permite a SeviAI / Ciberseguridad revisar los últimos 500 accesos, intentos
    fallidos y ejecuciones lanzadas. Protegido exclusivamente por API_SECRET_KEY.
    """
    _verificar_api_key(x_api_key)
    return {"total": len(_registro_accesos), "eventos": list(_registro_accesos)}


@app.get("/")
def servir_lanzador():
    """Sirve la pantalla limpia del Lanzador Operativo para los auditores de Verum."""
    return FileResponse(os.path.join(STATIC_DIR, "index.html"))


@app.post("/api/auth/verify")
async def verificar_acceso(request: Request):
    """Valida el PIN corporativo introducido por el auditor y registra el acceso."""
    ip = _ip_cliente(request)
    _comprobar_rate_limit(ip)
    if not LANZADOR_PIN:
        _registrar_evento("login_sin_pin_configurado", ip, False)
        raise HTTPException(
            status_code=503,
            detail="Acceso bloqueado por seguridad: configure LANZADOR_PIN en el servidor.",
        )

    body = await request.json()
    pin = str(body.get("pin", "")).strip()
    nombre = str(body.get("nombre", "")).strip()[:80]
    email = str(body.get("email", "")).strip()[:120]

    if not pin or not hmac.compare_digest(pin, LANZADOR_PIN):
        _intentos_fallidos_ip[ip].append(time.time())
        _registrar_evento("login_denegado", ip, False, {"nombre": nombre, "email": email})
        raise HTTPException(status_code=401, detail="Código de acceso incorrecto.")

    _intentos_fallidos_ip.pop(ip, None)
    _registrar_evento("login_ok", ip, True, {"nombre": nombre, "email": email})
    return {"ok": True}


# ==============================================================================
# 2. PUENTE SEGURO DEL LANZADOR HACIA N8N <-> SHAREPOINT DE VERUM
# ==============================================================================
@app.get("/api/lanzador/clientes")
async def listar_clientes_sharepoint(request: Request, x_lanzador_pin: str | None = Header(default=None)):
    """Consulta a n8n la lista real de carpetas dentro de CLIENTES en SharePoint."""
    _verificar_pin(x_lanzador_pin, request)
    _registrar_evento("listar_clientes", _ip_cliente(request), True)
    url = f"{N8N_BASE_URL}/webhook/verum-sp-explorar"
    try:
        async with httpx.AsyncClient(timeout=45.0) as client:
            resp = await client.post(url, json={"accion": "listar_clientes"})
            resp.raise_for_status()
            return resp.json()
    except Exception as e:
        raise HTTPException(status_code=502, detail=f"Error consultando clientes en SharePoint vía n8n: {e}")


@app.post("/api/lanzador/explorar")
async def explorar_carpeta_sharepoint(request: Request, x_lanzador_pin: str | None = Header(default=None)):
    """Consulta a n8n el contenido (subcarpetas y archivos) de una carpeta de SharePoint."""
    _verificar_pin(x_lanzador_pin, request)
    payload = await request.json()
    _registrar_evento("explorar_carpeta", _ip_cliente(request), True, {"folder_id": str(payload.get("folder_id", ""))[:60]})
    url = f"{N8N_BASE_URL}/webhook/verum-sp-explorar"
    try:
        async with httpx.AsyncClient(timeout=45.0) as client:
            resp = await client.post(url, json={"accion": "explorar_carpeta", "folder_id": payload.get("folder_id", "")})
            resp.raise_for_status()
            return resp.json()
    except Exception as e:
        raise HTTPException(status_code=502, detail=f"Error explorando carpeta en SharePoint vía n8n: {e}")


async def _recolectar_archivos_sharepoint(client, carpetas_ids, max_profundidad=2):
    """
    Explora recursivamente hasta `max_profundidad` niveles en SharePoint (vía n8n)
    para reunir todos los archivos .xlsx, .xls y .pdf de una carpeta de área
    (Personal: MOD_111, Nominas_Mensual, RLC... | Deuda Financiera: Cartas
    circularización, Cuadros amortización, CIRBE, Diario...) sin marcarlos uno a uno.
    """
    url_exp = f"{N8N_BASE_URL}/webhook/verum-sp-explorar"
    archivos_encontrados = []
    vistos_ids = set()
    carpetas_visitadas = set()

    async def _explorar(fid, profundidad, ruta_rel=""):
        if not fid or fid in carpetas_visitadas or profundidad > max_profundidad:
            return
        carpetas_visitadas.add(fid)
        r = await client.post(url_exp, json={"accion": "explorar_carpeta", "folder_id": fid})
        r.raise_for_status()
        data = r.json()

        for a in data.get("archivos") or []:
            aid = a.get("id")
            aname = a.get("name", "")
            al = aname.lower()
            if not aid or aid in vistos_ids:
                continue
            if not al.endswith((".xlsx", ".xls", ".xlt", ".pdf", ".docx", ".jpg", ".jpeg", ".png")):
                continue
            if _es_archivo_resultado_previo(aname) or al.startswith((
                "deuda_financiera_", "revision_ccaa_", "cdti_personal_", "circularizacion_cp01_", "resultado_"
            )):
                continue
            vistos_ids.add(aid)
            archivos_encontrados.append({"id": aid, "name": aname, "subcarpeta": ruta_rel})

        if profundidad < max_profundidad:
            subcarpetas = data.get("carpetas") or []
            for sub in subcarpetas:
                sub_nom = sub.get("name", "")
                nueva_rel = f"{ruta_rel}/{sub_nom}".strip("/")
                await _explorar(sub.get("id"), profundidad + 1, nueva_rel)

    for fid in carpetas_ids:
        await _explorar(fid, 0, "")

    return archivos_encontrados


async def _buscar_ccaa_ejercicio_anterior_sharepoint(client, cliente_id, nombre_diario_n):
    """
    Punto 3.D (Adrián Zarza): Cuando se ejecuta Tarea 5 (Movimiento de Inmovilizado),
    busca automáticamente en la carpeta raíz del cliente en SharePoint la carpeta de
    auditoría del ejercicio anterior (ej. 'Audit 2025') -> subcarpeta 'CCAA' -> archivo
    Word (.docx) de Cuentas Anuales del ejercicio anterior para contrastar la apertura.
    Nunca lanza error si no existe carpeta del ejercicio anterior.
    """
    if not cliente_id:
        return None
    try:
        url_exp = f"{N8N_BASE_URL}/webhook/verum-sp-explorar"
        # Detectamos el año del Diario N para buscar N-1 (ej. '2025_26' -> 2026 -> buscar 2025)
        anios_fn = [int(x) for x in re.findall(r"(20\d{2})", str(nombre_diario_n or ""))]
        m_part = re.search(r"20(\d{2})[_/-](\d{2})", str(nombre_diario_n or ""))
        if m_part:
            anio_n = 2000 + int(m_part.group(2))
        elif anios_fn:
            anio_n = max(anios_fn)
        else:
            anio_n = datetime.date.today().year
        anio_prev = str(anio_n - 1)

        r_root = await client.post(url_exp, json={"accion": "explorar_carpeta", "folder_id": cliente_id})
        if r_root.status_code >= 400:
            return None
        carpetas_root = (r_root.json().get("carpetas") or [])

        # Buscamos carpeta del ejercicio anterior (ej. 'Audit 2025', '2025', 'Auditoría 2025')
        carp_prev = [
            c for c in carpetas_root
            if anio_prev in c.get("name", "") and str(anio_n) not in c.get("name", "")
        ]
        if not carp_prev:
            return None

        async def _buscar_docx_ccaa(fid, depth=0):
            if depth > 2:
                return None
            r = await client.post(url_exp, json={"accion": "explorar_carpeta", "folder_id": fid})
            if r.status_code >= 400:
                return None
            d = r.json()
            # Primero revisamos archivos .docx en esta carpeta si estamos dentro de CCAA o nivel raíz N-1
            for a in d.get("archivos") or []:
                an = (a.get("name") or "")
                al = an.lower()
                if al.endswith(".docx") and not al.startswith("~$") and not any(
                    k in al for k in ("cuestionario", "solicitud", "carta", "contrato", "propuesta")
                ):
                    if any(k in al for k in ("ccaa", "cc.aa", "cuentas", "memoria")):
                        return {"id": a.get("id"), "name": an}
            # Exploramos subcarpetas priorizando las que se llamen CCAA / Cuentas Anuales / Memoria
            subs = d.get("carpetas") or []
            subs_prio = sorted(
                subs,
                key=lambda s: 0 if any(k in (s.get("name") or "").lower() for k in ("ccaa", "cc.aa", "cuentas", "memoria")) else 1,
            )
            for sub in subs_prio:
                sn = (sub.get("name") or "").lower()
                if depth == 0 or any(k in sn for k in ("ccaa", "cc.aa", "cuentas", "memoria")):
                    hit = await _buscar_docx_ccaa(sub.get("id"), depth + 1)
                    if hit:
                        return hit
            return None

        for cp in carp_prev[:2]:
            encontrado = await _buscar_docx_ccaa(cp.get("id"), 0)
            if encontrado:
                logger.info(f"CCAA ejercicio anterior localizada automáticamente: {encontrado['name']}")
                return encontrado
    except Exception as ex:
        logger.warning(f"Búsqueda automática de CCAA anterior omitida: {ex}")
    return None


@app.post("/api/lanzador/ejecutar")
async def lanzar_prueba_via_n8n(request: Request, x_lanzador_pin: str | None = Header(default=None)):
    """
    Envía la orden de ejecución al flujo orquestador de n8n, que descarga los
    archivos desde SharePoint, llama a este motor y guarda el resultado de vuelta
    en la carpeta del área del cliente en SharePoint.
    """
    _verificar_pin(x_lanzador_pin, request)
    payload = await request.json()
    _registrar_evento(
        "ejecutar_prueba",
        _ip_cliente(request),
        True,
        {
            "cliente": str(payload.get("cliente", ""))[:80],
            "tarea": str(payload.get("tarea", ""))[:40],
            "email": str(payload.get("email_aviso", ""))[:120],
        },
    )
    url = f"{N8N_BASE_URL}/webhook/verum-sp-ejecutar"
    try:
        # Timeout de 7 minutos porque procesar diarios + múltiples PDFs escaneados con OpenAI Vision puede tardar 40-150s
        async with httpx.AsyncClient(timeout=420.0) as client:
            # Si es prueba multidocumento por carpetas, recolectamos todos los archivos y subcarpetas
            tarea_sol = payload.get("tarea")
            if tarea_sol in ("area_personal", "deuda_financiera", "revision_ccaa", "cdti_personal", "circularizacion_cp01") and payload.get("carpetas_origen"):
                carpetas_ids = [cid for cid in payload["carpetas_origen"] if cid]
                archivos_rec = await _recolectar_archivos_sharepoint(client, carpetas_ids, max_profundidad=2)
                if not archivos_rec:
                    etiquetas = {
                        "area_personal": "Área de Personal",
                        "deuda_financiera": "Deuda Financiera (DF01)",
                        "revision_ccaa": "Revisión CCAA (Omisiones en Memoria)",
                        "cdti_personal": "Subvenciones CDTI (Personal)",
                        "circularizacion_cp01": "Circularización Clientes/Proveedores (CP01)",
                    }
                    etiqueta = etiquetas.get(tarea_sol, tarea_sol)
                    raise HTTPException(
                        status_code=400,
                        detail=f"No se encontraron archivos válidos (.xlsx, .xls, .xlt, .pdf, .docx o imagen) en las carpetas seleccionadas para {etiqueta}.",
                    )
                payload["archivos"] = archivos_rec

            # Si es Tarea 5 (Movimiento Inmovilizado), buscamos automáticamente el Word de CCAA del ejercicio anterior (Punto 3.D)
            if tarea_sol == "movimiento_inmovilizado" and payload.get("cliente_id") and payload.get("archivos"):
                nombre_d_n = payload["archivos"][0].get("name", "")
                ccaa_prev = await _buscar_ccaa_ejercicio_anterior_sharepoint(client, payload.get("cliente_id"), nombre_d_n)
                if ccaa_prev:
                    payload["archivos"].append(ccaa_prev)

            resp = await client.post(url, json=payload)
            if resp.status_code >= 400:
                txt_err = resp.text[:400]
                if "resourceLocked" in txt_err or "locked" in txt_err.lower():
                    raise HTTPException(
                        status_code=409,
                        detail="El archivo Excel de salida ya existe y está abierto en SharePoint/Excel. Ciérralo antes de volver a lanzar la prueba.",
                    )
                # Devolvemos 422 (en lugar de 502) para que el proxy inverso no tape el mensaje real con una página HTML genérica
                raise HTTPException(status_code=422, detail=f"Error en el flujo de procesamiento (n8n HTTP {resp.status_code}): {txt_err}")
            return resp.json()
    except HTTPException:
        raise
    except Exception as e:
        raise HTTPException(status_code=502, detail=f"Error ejecutando la prueba en n8n: {e}")


# ==============================================================================
# 3. ENDPOINTS DE CÁLCULO DETERMINISTA + IA (LLAMADOS POR N8N)
# ==============================================================================
@app.post("/api/v1/revision-analitica")
async def endpoint_revision_analitica(
    cliente: str = Form("Cliente"),
    archivo_1: UploadFile = File(...),
    archivo_2: UploadFile = File(...),
    x_api_key: str | None = Header(default=None),
):
    """
    Recibe dos archivos Excel de Libros Diarios (en cualquier orden: detecta N-1 y N
    por fechas), ejecuta las 41 pruebas (RA-01 a RA-41) + OpenAI y devuelve el .xlsx.
    """
    _verificar_api_key(x_api_key)
    try:
        bytes_1 = await archivo_1.read()
        bytes_2 = await archivo_2.read()
        excel_bytes, resumen = ejecutar_revision_analitica(
            bytes_1, archivo_1.filename or "diario_1.xlsx",
            bytes_2, archivo_2.filename or "diario_2.xlsx",
            cliente=cliente,
        )
        nombre_seguro = quote(resumen["nombre_archivo"])
        return Response(
            content=excel_bytes,
            media_type="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
            headers={
                "Content-Disposition": f"attachment; filename=\"{resumen['nombre_archivo']}\"; filename*=UTF-8''{nombre_seguro}",
                "X-Result-Filename": resumen["nombre_archivo"],
                "X-Result-Summary": json.dumps(resumen, ensure_ascii=True),
            },
        )
    except ValueError as ve:
        raise HTTPException(status_code=400, detail=str(ve))
    except Exception as e:
        raise HTTPException(status_code=500, detail=f"Error procesando Revisión Analítica: {e}")


@app.post("/api/v1/movimiento-inmovilizado")
async def endpoint_movimiento_inmovilizado(
    cliente: str = Form("Cliente"),
    diario_n: UploadFile = File(...),
    x_api_key: str | None = Header(default=None),
):
    """
    Recibe el Libro Diario del ejercicio N, cumplimenta las dos plantillas oficiales
    de Verum (5. inmovilizado intangible y 5. inmovilizado material) y devuelve el .xlsx.
    """
    _verificar_api_key(x_api_key)
    try:
        bytes_n = await diario_n.read()
        excel_bytes, resumen = ejecutar_movimiento_inmovilizado(
            bytes_n, diario_n.filename or "diario_n.xlsx", cliente=cliente
        )
        nombre_seguro = quote(resumen["nombre_archivo"])
        return Response(
            content=excel_bytes,
            media_type="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
            headers={
                "Content-Disposition": f"attachment; filename=\"{resumen['nombre_archivo']}\"; filename*=UTF-8''{nombre_seguro}",
                "X-Result-Filename": resumen["nombre_archivo"],
                "X-Result-Summary": json.dumps(resumen, ensure_ascii=True),
            },
        )
    except ValueError as ve:
        raise HTTPException(status_code=400, detail=str(ve))
    except Exception as e:
        raise HTTPException(status_code=500, detail=f"Error procesando Movimiento de Inmovilizado: {e}")


@app.post("/api/v1/ejecutar-desde-urls")
async def endpoint_ejecutar_desde_urls(
    request: Request,
    x_api_key: str | None = Header(default=None),
):
    """
    Endpoint unificado llamado por n8n:
    Recibe JSON con { cliente, tarea, archivos: [{ name, download_url }, ...] },
    descarga los archivos temporales de SharePoint en memoria (sin almacenar nada
    en disco ni tocar credenciales OAuth), ejecuta el motor correspondiente y
    devuelve directamente el archivo Excel (.xlsx) terminado para que n8n lo suba
    a la carpeta destino del cliente en SharePoint.
    """
    _verificar_api_key(x_api_key)
    try:
        payload = await request.json()
        cliente = str(payload.get("cliente", "Cliente")).strip() or "Cliente"
        tarea = str(payload.get("tarea", "revision_analitica")).strip()
        archivos_meta = payload.get("archivos") or []

        if not archivos_meta:
            raise HTTPException(status_code=400, detail="No se recibieron archivos para procesar.")

        # Descargamos los archivos en paralelo (máx. 8 simultáneos) para procesar +30 archivos en pocos segundos
        sem = asyncio.Semaphore(8)

        async def _descargar_uno(client, item):
            dl_url = item.get("download_url")
            if not dl_url:
                raise HTTPException(status_code=400, detail=f"Falta download_url para el archivo {item.get('name')}")
            async with sem:
                r = await client.get(dl_url)
                r.raise_for_status()
                return (r.content, item.get("name", "archivo.xlsx"), item.get("subcarpeta", ""))

        async with httpx.AsyncClient(timeout=120.0, follow_redirects=True) as client:
            descargados = await asyncio.gather(*[_descargar_uno(client, it) for it in archivos_meta])

        if tarea == "revision_analitica":
            if len(descargados) < 2:
                raise HTTPException(status_code=400, detail="La Revisión Analítica requiere exactamente 2 archivos Excel.")
            excel_bytes, resumen = ejecutar_revision_analitica(
                descargados[0][0], descargados[0][1],
                descargados[1][0], descargados[1][1],
                cliente=cliente,
            )
        elif tarea == "movimiento_inmovilizado":
            excel_bytes, resumen = ejecutar_movimiento_inmovilizado_desde_archivos(
                descargados,
                cliente=cliente,
            )
        elif tarea == "area_personal":
            excel_bytes, resumen = ejecutar_area_personal_desde_archivos(
                descargados,
                cliente=cliente,
            )
        elif tarea == "deuda_financiera":
            excel_bytes, resumen = ejecutar_deuda_financiera_desde_archivos(
                descargados,
                cliente=cliente,
            )
        elif tarea == "revision_ccaa":
            excel_bytes, resumen = ejecutar_revision_ccaa_desde_archivos(
                descargados,
                cliente=cliente,
            )
        elif tarea == "cdti_personal":
            excel_bytes, resumen = ejecutar_cdti_desde_archivos(
                descargados,
                cliente=cliente,
            )
        elif tarea == "circularizacion_cp01":
            excel_bytes, resumen = ejecutar_circularizacion_cp01_desde_archivos(
                descargados,
                cliente=cliente,
            )
        else:
            raise HTTPException(status_code=400, detail=f"Tarea no soportada: {tarea}")

        nombre_seguro = quote(resumen["nombre_archivo"])
        return Response(
            content=excel_bytes,
            media_type="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
            headers={
                "Content-Disposition": f"attachment; filename=\"{resumen['nombre_archivo']}\"; filename*=UTF-8''{nombre_seguro}",
                "X-Result-Filename": resumen["nombre_archivo"],
                "X-Result-Summary": json.dumps(resumen, ensure_ascii=True),
            },
        )
    except HTTPException:
        raise
    except ValueError as ve:
        raise HTTPException(status_code=400, detail=str(ve))
    except Exception as e:
        raise HTTPException(status_code=500, detail=f"Error ejecutando prueba '{payload.get('tarea', '')}': {e}")

