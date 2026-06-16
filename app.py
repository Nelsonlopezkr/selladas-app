"""
╔══════════════════════════════════════════════════════════════════╗
║         COOPIDROGAS — Sistema de Control de Selladas             ║
║         Backend v7.0  |  Flask  |  2026                          ║
║         Autor: Nelson Lopez                                       ║
║                                                                   ║
║  NOVEDADES v7:                                                    ║
║   - Puestos de descarga por ruta (P10, P20, P30, P40...)         ║
║   - Una ruta puede tener N droguerías (puestos)                  ║
║   - Estado independiente por puesto                               ║
║   - Bug fix: contador de selladas por operario corregido          ║
║   - Compatibilidad total con rutas antiguas (sin puestos)        ║
╚══════════════════════════════════════════════════════════════════╝
"""

from flask import (Flask, render_template, request,
redirect, url_for, jsonify, session, Response)
from werkzeug.security import generate_password_hash, check_password_hash
from datetime import datetime, date, timedelta
from functools import wraps
import json, os, shutil, logging, re, uuid, csv, io, time
from collections import defaultdict
from exportar import (
    exportar_rutas_xlsx,
    exportar_operarios_xlsx,
    exportar_novedades_xlsx,
    exportar_historial_ruta_xlsx,
    exportar_dashboard_xlsx,
    exportar_auditoria_xlsx,
    exportar_dashboard_pdf,
)

# ──────────────────────────────────────────────────────────────────
#  CONFIGURACIÓN
# ──────────────────────────────────────────────────────────────────
app = Flask(__name__)
_secret = os.environ.get("SECRET_KEY", "coop_dev_secret_2026_CHANGE_IN_PROD")
app.secret_key = _secret
app.config.update(
    SESSION_COOKIE_HTTPONLY=True,
    SESSION_COOKIE_SAMESITE="Lax",
    PERMANENT_SESSION_LIFETIME=28800,
)

logging.basicConfig(
    level=logging.INFO,
    format="%(asctime)s [%(levelname)s] %(message)s",
    datefmt="%Y-%m-%d %H:%M:%S",
)
logger = logging.getLogger("coopidrogas")

# ──────────────────────────────────────────────────────────────────
#  CONSTANTES
# ──────────────────────────────────────────────────────────────────
DATA_FILE          = "data.json"
MAX_HISTORIAL      = 1000
MAX_SOLICITUDES    = 500
MAX_AUDITORIA      = 2000
LOGIN_MAX_INTENTOS = 5
LOGIN_VENTANA_SEG  = 300

# ──────────────────────────────────────────────────────────────────
#  ESTADO EN MEMORIA
# ──────────────────────────────────────────────────────────────────
rutas:              dict = {}
usuarios:           list = []
solicitudes:        list = []
auditoria:          list = []
CUBETAS_BASE:       dict = {}
PREFIJOS:           dict = {}
CATALOGO:           list = []
PRODUCTOS_POR_RUTA: dict = {}
TURNOS:             dict = {}

_sell_counter:   int  = 0
_login_intentos: dict = defaultdict(list)

# ══════════════════════════════════════════════════════════════════
#  REPOSITORIOS
# ══════════════════════════════════════════════════════════════════

class RutaRepository:
    @staticmethod
    def get_all(): return rutas
    @staticmethod
    def get(rid): return rutas.get(rid)
    @staticmethod
    def save(rid, data):
        rutas[rid] = data; guardar()
    @staticmethod
    def delete(rid):
        if rid in rutas:
            rutas.pop(rid); guardar(); return True
        return False
    @staticmethod
    def stats_global():
        total   = len(rutas)
        fin     = sum(1 for r in rutas.values() if r.get("estado") == "finalizada")
        proceso = sum(1 for r in rutas.values() if r.get("estado") == "en_proceso")
        return {
            "total": total, "finalizadas": fin, "en_proceso": proceso,
            "pendientes": total - fin - proceso,
            "escaneos": sum(r.get("selladas_actual", 0) for r in rutas.values()),
            "errores":  sum(r.get("errores", 0) for r in rutas.values()),
        }

class UsuarioRepository:
    @staticmethod
    def get_all(): return usuarios
    @staticmethod
    def get(username): return next((u for u in usuarios if u["username"] == username), None)
    @staticmethod
    def create(data):
        if any(u["username"] == data["username"] for u in usuarios): return False
        usuarios.append(data); guardar(); return True
    @staticmethod
    def update(username, changes):
        u = UsuarioRepository.get(username)
        if not u: return False
        u.update(changes); guardar(); return True
    @staticmethod
    def delete(username):
        before = len(usuarios)
        usuarios[:] = [u for u in usuarios if u["username"] != username]
        if len(usuarios) < before: guardar(); return True
        return False

class NovedadRepository:
    @staticmethod
    def get_all(): return solicitudes
    @staticmethod
    def get(nid): return next((s for s in solicitudes if s.get("id") == nid), None)
    @staticmethod
    def create(data):
        solicitudes.append(data)
        if len(solicitudes) > MAX_SOLICITUDES:
            solicitudes[:] = solicitudes[-MAX_SOLICITUDES:]
        guardar(); return data
    @staticmethod
    def update(nid, changes):
        n = NovedadRepository.get(nid)
        if not n: return False
        n.update(changes); guardar(); return True
    @staticmethod
    def delete(nid):
        before = len(solicitudes)
        solicitudes[:] = [s for s in solicitudes if s.get("id") != nid]
        if len(solicitudes) < before: guardar(); return True
        return False
    @staticmethod
    def pendientes_count(): return sum(1 for s in solicitudes if s.get("estado","pendiente") == "pendiente")
    @staticmethod
    def stats():
        total = len(solicitudes)
        pend  = sum(1 for s in solicitudes if s.get("estado") == "pendiente")
        apro  = sum(1 for s in solicitudes if s.get("estado") == "aprobada")
        rech  = sum(1 for s in solicitudes if s.get("estado") == "rechazada")
        pt    = {}
        for s in solicitudes:
            t = s.get("tipo","otro"); pt[t] = pt.get(t,0)+1
        return {"total":total,"pendientes":pend,"aprobadas":apro,"rechazadas":rech,"por_tipo":pt}

# ──────────────────────────────────────────────────────────────────
#  PERSISTENCIA JSON ATÓMICA
# ──────────────────────────────────────────────────────────────────

def guardar():
    tmp = DATA_FILE + ".tmp"
    try:
        existing = {}
        try:
            with open(DATA_FILE, "r", encoding="utf-8") as f:
                existing = json.load(f)
        except Exception:
            pass
        existing.update({"rutas":rutas,"usuarios":usuarios,"solicitudes":solicitudes,"auditoria":auditoria})
        with open(tmp, "w", encoding="utf-8") as f:
            json.dump(existing, f, ensure_ascii=False, indent=2)
        shutil.move(tmp, DATA_FILE)
    except OSError as exc:
        logger.error("Error al guardar: %s", exc); raise

def cargar():
    global rutas, usuarios, solicitudes, auditoria
    global CUBETAS_BASE, PREFIJOS, CATALOGO, PRODUCTOS_POR_RUTA, TURNOS
    try:
        with open(DATA_FILE, "r", encoding="utf-8") as f:
            data = json.load(f)
        rutas       = data.get("rutas", {})
        usuarios    = data.get("usuarios", [])
        solicitudes = data.get("solicitudes", [])
        auditoria   = data.get("auditoria", [])
        CUBETAS_BASE       = data.get("cubetas", {})
        PREFIJOS           = data.get("prefijos", {})
        CATALOGO           = sorted(data.get("catalogo", []))
        PRODUCTOS_POR_RUTA = data.get("productos_por_ruta", {})
        TURNOS             = data.get("config", {}).get("turnos", {})
        logger.info("Data cargada: %d rutas, %d usuarios, %d novedades",
                    len(rutas), len(usuarios), len(solicitudes))
    except FileNotFoundError:
        logger.warning("data.json no encontrado — iniciando vacío")
    except json.JSONDecodeError as exc:
        logger.error("data.json corrupto (%s)", exc)

# ──────────────────────────────────────────────────────────────────
#  AUDITORÍA
# ──────────────────────────────────────────────────────────────────

def _audit(accion, detalle="", nivel="info"):
    entrada = {
        "id":      str(uuid.uuid4())[:8].upper(),
        "fecha":   _today_str(), "hora": _now_str(),
        "usuario": session.get("usuario","sistema"),
        "rol":     session.get("rol","-"),
        "turno":   session.get("turno",""),
        "accion":  accion, "detalle": detalle, "nivel": nivel,
        "ip":      request.remote_addr if request else "–",
    }
    auditoria.append(entrada)
    if len(auditoria) > MAX_AUDITORIA:
        auditoria[:] = auditoria[-MAX_AUDITORIA:]

# ──────────────────────────────────────────────────────────────────
#  RATE LIMITING
# ──────────────────────────────────────────────────────────────────

def _check_rate_limit(ip):
    ahora = time.time()
    _login_intentos[ip] = [t for t in _login_intentos[ip] if t > ahora - LOGIN_VENTANA_SEG]
    return len(_login_intentos[ip]) >= LOGIN_MAX_INTENTOS

def _registrar_intento(ip): _login_intentos[ip].append(time.time())

# ──────────────────────────────────────────────────────────────────
#  GENERADORES DE ID
# ──────────────────────────────────────────────────────────────────

def _recalcular_sell_counter():
    global _sell_counter
    maximo = 0; patron = re.compile(r"^SELL-(\d+)$")
    for r in rutas.values():
        # Buscar en historial y productos de la ruta (sin puestos)
        for fuente in (r.get("historial",[]), r.get("productos",[])):
            for item in fuente:
                m = patron.match(item.get("sell_id","") or "")
                if m: maximo = max(maximo, int(m.group(1)))
        # También buscar en puestos si existen
        for p in r.get("puestos", []):
            for fuente in (p.get("historial",[]), p.get("productos",[])):
                for item in fuente:
                    m = patron.match(item.get("sell_id","") or "")
                    if m: maximo = max(maximo, int(m.group(1)))
    _sell_counter = maximo

def generar_sell_id():
    global _sell_counter; _sell_counter += 1
    return f"SELL-{_sell_counter:04d}"

def generar_id(): return str(uuid.uuid4())[:8].upper()

# ──────────────────────────────────────────────────────────────────
#  HELPERS DE TIEMPO
# ──────────────────────────────────────────────────────────────────

def _now_str():   return datetime.now().strftime("%H:%M:%S")
def _today_str(): return date.today().isoformat()
def _ts():        return datetime.now().strftime("%Y-%m-%d %H:%M:%S")

# ──────────────────────────────────────────────────────────────────
#  HELPERS DE NEGOCIO — RUTAS SIN PUESTOS (compatibilidad)
# ──────────────────────────────────────────────────────────────────

def get_cubetas_set(ruta_data): return set(ruta_data.get("cubetas_escaneadas", []))

def crear_productos_para_ruta(ruta_id, productos_custom=None):
    if productos_custom:
        return [{
            "sell_id": generar_sell_id(), "codigo": str(i+1).zfill(3),
            "nombre": p["nombre"].strip(), "actual": 0,
            "total": max(1,int(p.get("total",1))), "embalaje": 1,
        } for i,p in enumerate(productos_custom) if p.get("nombre","").strip()]
    nombres = PRODUCTOS_POR_RUTA.get(ruta_id, [])
    return [{
        "sell_id": generar_sell_id(), "codigo": str(i+1).zfill(3),
        "nombre": n, "actual": 0, "total": 2, "embalaje": 1,
    } for i,n in enumerate(nombres)]

def ruta_esta_completa(r):
    # Para rutas con puestos
    puestos = r.get("puestos", [])
    if puestos:
        return bool(puestos) and all(p.get("estado") == "finalizada" for p in puestos)
    # Para rutas sin puestos (modelo antiguo)
    prods = r.get("productos",[])
    return bool(prods) and all(p["actual"] >= p["total"] for p in prods)

def estado_ruta(r):
    if r.get("fin"):    return "finalizada"
    if r.get("inicio"): return "en_proceso"
    return "pendiente"

def estadisticas_ruta(r):
    """Stats de ruta — soporta ambos modelos (con y sin puestos)."""
    puestos = r.get("puestos", [])
    if puestos:
        # Modelo nuevo: agregar stats de todos los puestos
        total   = sum(p.get("selladas_total",  0) for p in puestos)
        actual  = sum(p.get("selladas_actual", 0) for p in puestos)
        errores = sum(p.get("errores", 0)         for p in puestos)
        total_prods   = sum(len(p.get("productos",[])) for p in puestos)
        prods_ok      = sum(
            sum(1 for prod in p.get("productos",[]) if prod.get("actual",0) >= prod.get("total",1))
            for p in puestos
        )
        puestos_ok = sum(1 for p in puestos if p.get("estado") == "finalizada")
        return {
            "total_items":     total,
            "completados":     actual,
            "faltantes":       total - actual,
            "porcentaje":      round((actual/total)*100,1) if total>0 else 0,
            "prods_completos": prods_ok,
            "total_prods":     total_prods,
            "errores":         errores,
            "selladas_actual": actual,
            "selladas_total":  total,
            "estado":          estado_ruta(r),
            "es_masiva":       r.get("es_masiva", False),
            "tiene_puestos":   True,
            "puestos_total":   len(puestos),
            "puestos_ok":      puestos_ok,
        }
    # Modelo antiguo sin puestos
    prods  = r.get("productos",[])
    total  = sum(p["total"]  for p in prods)
    actual = sum(p["actual"] for p in prods)
    return {
        "total_items":     total,
        "completados":     actual,
        "faltantes":       total - actual,
        "porcentaje":      round((actual/total)*100,1) if total>0 else 0,
        "prods_completos": sum(1 for p in prods if p["actual"]>=p["total"]),
        "total_prods":     len(prods),
        "errores":         r.get("errores",0),
        "selladas_actual": r.get("selladas_actual",0),
        "selladas_total":  r.get("selladas_total",0),
        "estado":          estado_ruta(r),
        "es_masiva":       r.get("es_masiva",False),
        "tiene_puestos":   False,
        "puestos_total":   0,
        "puestos_ok":      0,
    }

# ──────────────────────────────────────────────────────────────────
#  HELPERS DE NEGOCIO — PUESTOS DE DESCARGA (modelo nuevo)
# ──────────────────────────────────────────────────────────────────

def estadisticas_puesto(p):
    """Stats individuales de un puesto de descarga."""
    prods  = p.get("productos", [])
    total  = sum(x.get("total",  0) for x in prods)
    actual = sum(x.get("actual", 0) for x in prods)
    return {
        "puesto_id":       p.get("puesto_id", ""),
        "orden":           p.get("orden", 0),
        "drogeria":        p.get("drogeria", ""),
        "direccion":       p.get("direccion", ""),
        "ciudad":          p.get("ciudad", ""),
        "estado":          p.get("estado", "pendiente"),
        "inicio":          p.get("inicio"),
        "fin":             p.get("fin"),
        "total_items":     total,
        "completados":     actual,
        "faltantes":       total - actual,
        "porcentaje":      round((actual/total)*100,1) if total>0 else 0,
        "prods_completos": sum(1 for x in prods if x.get("actual",0) >= x.get("total",1)),
        "total_prods":     len(prods),
        "selladas_actual": p.get("selladas_actual", 0),
        "selladas_total":  p.get("selladas_total",  0),
        "errores":         p.get("errores", 0),
    }

def puesto_esta_completo(p):
    """True si todos los productos del puesto están completos."""
    prods = p.get("productos", [])
    return bool(prods) and all(x.get("actual",0) >= x.get("total",1) for x in prods)

def recalcular_estado_ruta_con_puestos(r):
    """Recalcula el estado global de la ruta basado en sus puestos."""
    puestos = r.get("puestos", [])
    if not puestos:
        return
    r["selladas_actual"] = sum(p.get("selladas_actual", 0) for p in puestos)
    r["errores"]         = sum(p.get("errores", 0)         for p in puestos)
    if all(p.get("estado") == "finalizada" for p in puestos):
        r["estado"] = "finalizada"
    elif any(p.get("estado") != "pendiente" for p in puestos):
        r["estado"] = "en_proceso"
    else:
        r["estado"] = "pendiente"

def _crear_puesto_dict(puesto_id, orden, drogeria, direccion, ciudad, productos):
    """Crea la estructura de un puesto nuevo."""
    sell_total = sum(p["total"] for p in productos)
    return {
        "puesto_id":          puesto_id,
        "orden":              orden,
        "drogeria":           drogeria,
        "direccion":          direccion,
        "ciudad":             ciudad,
        "estado":             "pendiente",
        "inicio":             None,
        "fin":                None,
        "duracion":           None,
        "selladas_actual":    0,
        "selladas_total":     sell_total,
        "cubetas_escaneadas": [],
        "errores":            0,
        "historial":          [],
        "productos":          productos,
    }

# ──────────────────────────────────────────────────────────────────
#  HELPERS INTERNOS RUTA
# ──────────────────────────────────────────────────────────────────

def _agregar_historial(r, entrada):
    r["historial"].append(entrada)
    if len(r["historial"]) > MAX_HISTORIAL:
        r["historial"] = r["historial"][-MAX_HISTORIAL:]

def _validar_codigo(codigo):
    return bool(codigo) and bool(re.match(r"^[A-Z0-9\-_]{1,30}$", codigo))

def _nueva_ruta_dict(meta, prods):
    return {
        **meta, "es_masiva": False, "productos": prods,
        "selladas_total": sum(p["total"] for p in prods),
        "selladas_actual": 0, "unidades_escaneadas": 0, "errores": 0,
        "inicio": None, "fin": None, "duracion": None,
        "fecha_creacion": _today_str(), "historial": [],
        "estado": "pendiente", "cubetas_escaneadas": [],
        "puestos": [],   # vacío = ruta clásica sin puestos
    }

def _migrar_ruta(r):
    r.setdefault("estado", estado_ruta(r))
    r.setdefault("es_masiva", False)
    r.setdefault("cubetas_escaneadas", [])
    r.setdefault("fecha_creacion", _today_str())
    r.setdefault("unidades_escaneadas", 0)
    r.setdefault("puestos", [])   # compatibilidad: rutas antiguas sin puestos
    if r.get("productos"):
        r["selladas_total"] = sum(p["total"] for p in r["productos"])
    for p in r.get("productos",[]):
        if not p.get("sell_id"): p["sell_id"] = generar_sell_id()
    # Migrar también los puestos si existen
    for puesto in r.get("puestos", []):
        puesto.setdefault("cubetas_escaneadas", [])
        puesto.setdefault("historial", [])
        puesto.setdefault("errores", 0)
        for prod in puesto.get("productos", []):
            if not prod.get("sell_id"): prod["sell_id"] = generar_sell_id()

# ──────────────────────────────────────────────────────────────────
#  REPORTES — Lógica centralizada
# ──────────────────────────────────────────────────────────────────

def generar_reporte_turnos():
    resultado = {}
    for tid, tinfo in TURNOS.items():
        usuarios_t = [u for u in usuarios if u.get("turno") == tid]
        usernames  = {u["username"] for u in usuarios_t}
        rutas_t    = {rid: r for rid, r in rutas.items() if r.get("usuario") in usernames}
        esc    = sum(r.get("selladas_actual",0) for r in rutas_t.values())
        err    = sum(r.get("errores",0)         for r in rutas_t.values())
        fin    = sum(1 for r in rutas_t.values() if r.get("estado")=="finalizada")
        pen    = sum(1 for r in rutas_t.values() if r.get("estado")=="pendiente")
        proc   = sum(1 for r in rutas_t.values() if r.get("estado")=="en_proceso")
        total_sell = sum(r.get("selladas_total",0) for r in rutas_t.values())
        resultado[tid] = {
            "info": tinfo, "operarios": len(usuarios_t),
            "rutas": len(rutas_t), "escaneos": esc, "errores": err,
            "finalizadas": fin, "pendientes": pen, "en_proceso": proc,
            "selladas_total": total_sell,
            "eficiencia": round((1-err/max(esc,1))*100,1),
            "cumplimiento": round((esc/max(total_sell,1))*100,1),
        }
    return resultado

def generar_reporte_operarios():
    """
    Genera el reporte de operarios.
    BUG FIX v7: ahora incluye selladas_total correctamente.
    """
    resultado = []
    for u in usuarios:
        if u.get("rol") == "admin": continue
        username  = u["username"]
        ruta_id   = u.get("ruta")
        ruta_data = rutas.get(ruta_id, {})
        esc        = ruta_data.get("selladas_actual", 0)
        err        = ruta_data.get("errores", 0)
        # BUG FIX: selladas_total ahora se incluye en el resultado
        sell_total = ruta_data.get("selladas_total", 0)
        estado     = estado_ruta(ruta_data) if ruta_data else "sin ruta"
        novs       = sum(1 for s in solicitudes if s.get("usuario") == username)
        efic       = round((1 - err/max(esc,1))*100,1) if esc>0 else 0
        cumpl      = round((esc/max(sell_total,1))*100,1) if sell_total>0 else 0
        # Contar puestos si aplica
        puestos_ruta  = ruta_data.get("puestos", [])
        puestos_total = len(puestos_ruta)
        puestos_ok    = sum(1 for p in puestos_ruta if p.get("estado") == "finalizada")
        resultado.append({
            "username":       username,
            "nombre":         u.get("nombre_completo", username),
            "turno":          u.get("turno", "–"),
            "cargo":          u.get("cargo", "Operario"),
            "ruta":           ruta_id or "–",
            "escaneos":       esc,
            "selladas_total": sell_total,   # ← BUG FIX: antes faltaba este campo
            "errores":        err,
            "novedades":      novs,
            "eficiencia":     efic,
            "cumplimiento":   cumpl,
            "estado":         estado,
            "activo":         u.get("activo", True),
            "tiene_puestos":  puestos_total > 0,
            "puestos_total":  puestos_total,
            "puestos_ok":     puestos_ok,
        })
    resultado.sort(key=lambda x: x["escaneos"], reverse=True)
    return resultado

def generar_kpis_globales():
    gs      = RutaRepository.stats_global()
    nov     = NovedadRepository.stats()
    total_p = 0
    prods_ok = 0
    for r in rutas.values():
        puestos = r.get("puestos", [])
        if puestos:
            for p in puestos:
                prods = p.get("productos", [])
                total_p  += len(prods)
                prods_ok += sum(1 for x in prods if x.get("actual",0) >= x.get("total",1))
        else:
            prods = r.get("productos", [])
            total_p  += len(prods)
            prods_ok += sum(1 for x in prods if x.get("actual",0) >= x.get("total",1))
    cumpl = round((prods_ok/max(total_p,1))*100,1)
    efic  = round((1-gs["errores"]/max(gs["escaneos"],1))*100,1) if gs["escaneos"]>0 else 100
    return {
        **gs, "cumplimiento": cumpl, "eficiencia": efic,
        "novedades_pend":    nov["pendientes"],
        "total_novedades":   nov["total"],
        "operarios_activos": sum(1 for r in rutas.values() if r.get("estado")=="en_proceso"),
    }

def generar_datos_graficas():
    por_hora     = defaultdict(int)
    por_hora_err = defaultdict(int)
    for r in rutas.values():
        # Historial global de la ruta (incluye puestos)
        for h in r.get("historial",[]):
            hora = h.get("hora","")[:2]
            if hora.isdigit():
                if h.get("error"): por_hora_err[hora] += 1
                else:              por_hora[hora] += 1

    horas = [f"{h:02d}" for h in range(6,22)]
    serie_escaneos = [por_hora.get(h,0)     for h in horas]
    serie_errores  = [por_hora_err.get(h,0) for h in horas]

    rep_t  = generar_reporte_turnos()
    turnos_labels = [rep_t[t]["info"]["nombre"] for t in rep_t]
    turnos_esc    = [rep_t[t]["escaneos"]    for t in rep_t]
    turnos_efic   = [rep_t[t]["eficiencia"]  for t in rep_t]
    turnos_err    = [rep_t[t]["errores"]     for t in rep_t]

    estados = {"pendiente":0,"en_proceso":0,"finalizada":0}
    for r in rutas.values():
        e = estado_ruta(r)
        estados[e] = estados.get(e,0)+1

    return {
        "horas":          horas,
        "serie_escaneos": serie_escaneos,
        "serie_errores":  serie_errores,
        "turnos_labels":  turnos_labels,
        "turnos_esc":     turnos_esc,
        "turnos_efic":    turnos_efic,
        "turnos_err":     turnos_err,
        "estados":        estados,
    }

# ──────────────────────────────────────────────────────────────────
#  HELPERS API
# ──────────────────────────────────────────────────────────────────

def api_error(msg, tipo, ruta_data=None, status=200):
    p = {"ok":False,"mensaje":msg,"tipo":tipo}
    if ruta_data is not None:
        p["errores"]   = ruta_data.get("errores",0)
        p["historial"] = ruta_data.get("historial",[])
    return jsonify(p), status

def api_ok(data): return jsonify({"ok":True,**data}), 200

# ──────────────────────────────────────────────────────────────────
#  INICIALIZACIÓN
# ──────────────────────────────────────────────────────────────────

def init_datos():
    rutas_iniciales = {
        "R18": {"usuario":"operario1","planilla":"000245","drogeria":"LAS VILLAS",       "direccion":"CR 13 #58-67",       "ciudad":"Bogotá"},
        "R19": {"usuario":"operario2","planilla":"000246","drogeria":"DROGUERÍA CENTRAL", "direccion":"AV 19 #100-30",      "ciudad":"Bogotá"},
        "R20": {"usuario":"operario3","planilla":"000247","drogeria":"FARMACIA NORTE",    "direccion":"CL 170 #15-20",      "ciudad":"Bogotá"},
        "R21": {"usuario":"operario4","planilla":"000248","drogeria":"DROGAS EL COUNTRY", "direccion":"CR 15 #118-75",      "ciudad":"Bogotá"},
        "R22": {"usuario":"operario5","planilla":"000249","drogeria":"FARMAPLUS SUR",     "direccion":"AV 1 DE MAYO #45-12","ciudad":"Bogotá"},
        "R23": {"usuario":"operario6","planilla":"000250","drogeria":"DROGUERÍA KENNEDY", "direccion":"CL 38 SUR #80-15",   "ciudad":"Bogotá"},
    }
    for rid, meta in rutas_iniciales.items():
        if rid not in rutas:
            prods = crear_productos_para_ruta(rid)
            rutas[rid] = _nueva_ruta_dict(meta, prods)
        else:
            _migrar_ruta(rutas[rid])

    if not usuarios:
        usuarios.append({
            "username":"admin","password":generate_password_hash("1234"),
            "rol":"admin","ruta":None,"nombre_completo":"Administrador",
            "cargo":"Administrador","turno":None,"activo":True,"fecha_creacion":_today_str(),
        })
        asigs = [
            ("operario1","R18","henry"),("operario2","R19","german"),
            ("operario3","R20","jhonny"),("operario4","R21","henry"),
            ("operario5","R22","german"),("operario6","R23","jhonny"),
        ]
        for uname, rid, turno in asigs:
            usuarios.append({
                "username":uname,"password":generate_password_hash("1234"),
                "rol":"operario","ruta":rid,
                "nombre_completo":uname.capitalize(),
                "cargo":"Operario de bodega",
                "turno":turno,"activo":True,"fecha_creacion":_today_str(),
            })
    else:
        for u in usuarios:
            u.setdefault("nombre_completo", u["username"].capitalize())
            u.setdefault("cargo","Administrador" if u.get("rol")=="admin" else "Operario")
            u.setdefault("turno", None)
            u.setdefault("activo", True)
            u.setdefault("fecha_creacion", _today_str())
    guardar()

# ──────────────────────────────────────────────────────────────────
#  DECORADORES
# ──────────────────────────────────────────────────────────────────

def login_required(fn):
    @wraps(fn)
    def wrapper(*args, **kwargs):
        if "usuario" not in session: return redirect(url_for("login"))
        return fn(*args, **kwargs)
    return wrapper

def admin_required(fn):
    @wraps(fn)
    def wrapper(*args, **kwargs):
        if session.get("rol") != "admin": return redirect(url_for("login"))
        return fn(*args, **kwargs)
    return wrapper

def operario_solo_su_ruta(fn):
    @wraps(fn)
    def wrapper(*args, **kwargs):
        if session.get("rol") != "admin":
            rid = kwargs.get("ruta_id") or request.form.get("ruta_id","")
            propia = get_ruta_del_usuario()
            if rid and propia and rid != propia:
                return redirect(url_for("ruta_view", ruta_id=propia))
        return fn(*args, **kwargs)
    return wrapper

def get_ruta_del_usuario():
    username = session.get("usuario")
    for u in usuarios:
        if u["username"] == username: return u.get("ruta")
    return None

def get_usuario_actual():
    username = session.get("usuario")
    return next((u for u in usuarios if u["username"] == username), None)

# ══════════════════════════════════════════════════════════════════
#  RUTAS — AUTENTICACIÓN
# ══════════════════════════════════════════════════════════════════

@app.route("/", methods=["GET","POST"])
@app.route("/login", methods=["GET","POST"])
def login():
    if "usuario" in session:
        dest = "admin" if session.get("rol")=="admin" else "ruta_view"
        return redirect(url_for(dest))

    error = None; ip = request.remote_addr
    if request.method == "POST":
        username = request.form.get("usuario","").strip()
        password = request.form.get("password","")
        if _check_rate_limit(ip):
            error = "Demasiados intentos fallidos. Espera 5 minutos."
            _audit("LOGIN_BLOQUEADO",f"IP {ip} bloqueada","warning")
            return render_template("login.html", error=error)
        if not username or not password:
            error = "Completa todos los campos"
        else:
            uo = next((u for u in usuarios if u["username"]==username), None)
            if uo and check_password_hash(uo["password"], password):
                if not uo.get("activo", True):
                    error = "Usuario inactivo. Contacta al administrador."
                else:
                    session.permanent = True
                    session["usuario"] = username
                    session["rol"]     = uo["rol"]
                    session["turno"]   = uo.get("turno")
                    _login_intentos.pop(ip, None)
                    _audit("LOGIN", f"Acceso exitoso — rol: {uo['rol']}")
                    guardar()
                    if uo["rol"] == "admin":
                        return redirect(url_for("admin"))
                    ruta = uo.get("ruta") or (list(rutas.keys())[0] if rutas else "")
                    return redirect(url_for("ruta_view", ruta_id=ruta))
            else:
                _registrar_intento(ip)
                _audit("LOGIN_FALLIDO",f"Intento fallido: {username}","warning")
                resta = LOGIN_MAX_INTENTOS - len(_login_intentos[ip])
                error = f"Usuario o contraseña incorrectos. ({resta} intentos restantes)"
    return render_template("login.html", error=error)

@app.route("/logout")
def logout():
    _audit("LOGOUT","Sesión cerrada"); guardar()
    session.clear(); return redirect(url_for("login"))

# ══════════════════════════════════════════════════════════════════
#  RUTAS — VISTA OPERARIO
# ══════════════════════════════════════════════════════════════════

@app.route("/ruta")
@app.route("/ruta/<ruta_id>")
@login_required
@operario_solo_su_ruta
def ruta_view(ruta_id=None):
    if ruta_id is None:
        ruta_id = get_ruta_del_usuario() or (list(rutas.keys())[0] if rutas else None)
    if not ruta_id or ruta_id not in rutas:
        return render_template("login.html", error="Ruta no encontrada"), 404
    ruta_actual = rutas[ruta_id]

    # ── Si tiene puestos, usar la vista especializada de puestos ──
    if ruta_actual.get("puestos"):
        return redirect(url_for("ruta_puestos_view", ruta_id=ruta_id))

    stats      = estadisticas_ruta(ruta_actual)
    u_actual   = get_usuario_actual() or {}
    turno_id   = u_actual.get("turno") or session.get("turno")
    turno_info = TURNOS.get(turno_id, {}) if turno_id else {}

    return render_template("ruta.html",
        productos=ruta_actual.get("productos", []),
        puestos=[],
        puesto_activo=None,
        usuario=session["usuario"], rol=session.get("rol"),
        fecha=datetime.now().strftime("%d/%m/%Y"),
        rutas=rutas, ruta_id=ruta_id, ruta_actual=ruta_actual,
        stats=stats, catalogo=CATALOGO,
        turno_info=turno_info, turno_id=turno_id, usuario_obj=u_actual,
    )


@app.route("/ruta_puestos/<ruta_id>")
@login_required
@operario_solo_su_ruta
def ruta_puestos_view(ruta_id=None):
    """Vista optimizada para tablet con puestos de descarga."""
    if not ruta_id or ruta_id not in rutas:
        return render_template("login.html", error="Ruta no encontrada"), 404
    ruta_actual = rutas[ruta_id]

    # Si la ruta NO tiene puestos, redirigir a la vista clásica
    if not ruta_actual.get("puestos"):
        return redirect(url_for("ruta_view", ruta_id=ruta_id))

    u_actual   = get_usuario_actual() or {}
    turno_id   = u_actual.get("turno") or session.get("turno")
    turno_info = TURNOS.get(turno_id, {}) if turno_id else {}

    # Construir lista de puestos con stats calculados
    puestos_vista = []
    for p in sorted(ruta_actual.get("puestos", []), key=lambda x: x.get("orden", 0)):
        prods  = p.get("productos", [])
        total  = sum(x.get("total",  0) for x in prods)
        actual = sum(x.get("actual", 0) for x in prods)
        pv = dict(p)  # copia para no mutar el original
        pv["selladas_total"]  = total
        pv["selladas_actual"] = actual
        pv["porcentaje"]      = round((actual / total) * 100) if total > 0 else 0
        pv["errores"]         = p.get("errores", 0)
        puestos_vista.append(pv)

    stats = estadisticas_ruta(ruta_actual)

    return render_template("ruta_puestos.html",
        ruta_id=ruta_id,
        ruta_actual=ruta_actual,
        puestos=puestos_vista,
        stats=stats,
        usuario=session["usuario"],
        rol=session.get("rol"),
        turno_id=turno_id,
        turno_info=turno_info,
        fecha=datetime.now().strftime("%d/%m/%Y"),
        rutas=rutas,
    )

# ══════════════════════════════════════════════════════════════════
#  RUTAS — PANEL ADMINISTRADOR
# ══════════════════════════════════════════════════════════════════

@app.route("/admin")
@login_required
@admin_required
def admin():
    stats_rutas   = {rid: estadisticas_ruta(r) for rid,r in rutas.items()}
    kpis          = generar_kpis_globales()
    rep_turnos    = generar_reporte_turnos()
    rep_operarios = generar_reporte_operarios()
    graficas      = generar_datos_graficas()
    return render_template("admin.html",
        usuarios=usuarios, rutas=rutas, solicitudes=solicitudes,
        stats_rutas=stats_rutas, catalogo=CATALOGO,
        kpis=kpis, rep_turnos=rep_turnos, rep_operarios=rep_operarios,
        auditoria=auditoria[-100:][::-1], turnos=TURNOS,
        graficas=graficas,
    )

# ══════════════════════════════════════════════════════════════════
#  RUTAS — DASHBOARD
# ══════════════════════════════════════════════════════════════════

@app.route("/dashboard")
@login_required
@admin_required
def dashboard():
    kpis          = generar_kpis_globales()
    rep_turnos    = generar_reporte_turnos()
    rep_operarios = generar_reporte_operarios()
    graficas      = generar_datos_graficas()
    nov_stats     = NovedadRepository.stats()
    return render_template("dashboard.html",
        kpis=kpis, rep_turnos=rep_turnos,
        rep_operarios=rep_operarios, graficas=graficas,
        nov_stats=nov_stats, turnos=TURNOS,
        solicitudes=solicitudes, rutas=rutas,
        usuario=session["usuario"],
    )

# ══════════════════════════════════════════════════════════════════
#  RUTAS — REPORTES
# ══════════════════════════════════════════════════════════════════

@app.route("/reportes")
@login_required
@admin_required
def reportes():
    rep_turnos    = generar_reporte_turnos()
    rep_operarios = generar_reporte_operarios()
    kpis          = generar_kpis_globales()
    nov_stats     = NovedadRepository.stats()
    return render_template("reportes.html",
        rep_turnos=rep_turnos, rep_operarios=rep_operarios,
        kpis=kpis, nov_stats=nov_stats,
        turnos=TURNOS, rutas=rutas, usuarios=usuarios,
        solicitudes=solicitudes, usuario=session["usuario"],
    )

# ══════════════════════════════════════════════════════════════════
#  CRUD USUARIOS
# ══════════════════════════════════════════════════════════════════

@app.route("/crear_usuario", methods=["POST"])
@login_required
@admin_required
def crear_usuario():
    username = request.form.get("username","").strip()
    password = request.form.get("password","").strip()
    rol      = request.form.get("rol","operario")
    nombre   = request.form.get("nombre_completo", username).strip()
    cargo    = request.form.get("cargo","Operario de bodega").strip()
    turno    = request.form.get("turno","").strip() or None
    if not username or not password or len(password)<4: return redirect(url_for("admin"))
    if rol not in ("admin","operario","supervisor"): rol = "operario"
    if turno and turno not in TURNOS: turno = None
    ok = UsuarioRepository.create({
        "username":username,"password":generate_password_hash(password),
        "rol":rol,"ruta":None,"nombre_completo":nombre,"cargo":cargo,
        "turno":turno,"activo":True,"fecha_creacion":_today_str(),
    })
    if ok: _audit("CREAR_USUARIO",f"Usuario {username} ({rol}) creado")
    return redirect(url_for("admin"))

@app.route("/editar_usuario/<username>", methods=["POST"])
@login_required
@admin_required
def editar_usuario(username):
    u = UsuarioRepository.get(username)
    if not u: return redirect(url_for("admin"))
    nueva_pw = request.form.get("password","").strip()
    changes  = {
        "rol":             request.form.get("rol", u["rol"]),
        "nombre_completo": request.form.get("nombre_completo", u.get("nombre_completo","")).strip() or u.get("nombre_completo",username),
        "cargo":           request.form.get("cargo", u.get("cargo","")).strip() or u.get("cargo",""),
        "turno":           request.form.get("turno","").strip() or None,
        "activo":          request.form.get("activo","1") == "1",
    }
    if changes["turno"] and changes["turno"] not in TURNOS: changes["turno"] = u.get("turno")
    if nueva_pw and len(nueva_pw)>=4: changes["password"] = generate_password_hash(nueva_pw)
    UsuarioRepository.update(username, changes)
    _audit("EDITAR_USUARIO",f"Usuario {username} actualizado")
    return redirect(url_for("admin"))

@app.route("/eliminar_usuario/<username>")
@login_required
@admin_required
def eliminar_usuario(username):
    if username == session.get("usuario"): return redirect(url_for("admin"))
    if UsuarioRepository.delete(username):
        _audit("ELIMINAR_USUARIO",f"Usuario {username} eliminado","warning")
    return redirect(url_for("admin"))

@app.route("/asignar_ruta", methods=["POST"])
@login_required
@admin_required
def asignar_ruta():
    username = request.form.get("username","")
    ruta_id  = request.form.get("ruta","") or None
    u = UsuarioRepository.get(username)
    if not u: return redirect(url_for("admin"))
    u["ruta"] = ruta_id
    if ruta_id and ruta_id in rutas: rutas[ruta_id]["usuario"] = username
    guardar(); _audit("ASIGNAR_RUTA",f"Ruta {ruta_id} → {username}")
    return redirect(url_for("admin"))

# ══════════════════════════════════════════════════════════════════
#  CRUD RUTAS — CLÁSICA (sin puestos)
# ══════════════════════════════════════════════════════════════════

@app.route("/crear_ruta", methods=["POST"])
@login_required
@admin_required
def crear_ruta():
    ruta_id   = request.form.get("ruta_id","").strip().upper()
    planilla  = request.form.get("planilla","").strip()
    drogeria  = request.form.get("drogeria","").strip()
    direccion = request.form.get("direccion","").strip()
    ciudad    = request.form.get("ciudad","").strip()
    es_masiva = request.form.get("es_masiva","") == "1"
    if not all([ruta_id,planilla]): return redirect(url_for("admin"))
    if ruta_id in rutas or not re.match(r"^[A-Z0-9_-]{1,10}$", ruta_id): return redirect(url_for("admin"))

    nombres = request.form.getlist("prod_nombre[]")
    totales = request.form.getlist("prod_total[]")
    custom  = []
    for nombre, total in zip(nombres, totales):
        nombre = nombre.strip()
        if not nombre: continue
        try: total_int = max(1,int(total))
        except: total_int = 1
        custom.append({"nombre":nombre,"total":total_int})

    prods = crear_productos_para_ruta(ruta_id, custom if custom else None)
    meta  = {
        "usuario":None,"planilla":planilla,
        "drogeria":drogeria or "Sin nombre",
        "direccion":direccion or "",
        "ciudad":ciudad or "Bogotá"
    }
    rd = _nueva_ruta_dict(meta, prods)
    rd["es_masiva"] = es_masiva
    RutaRepository.save(ruta_id, rd)
    _audit("CREAR_RUTA",f"Ruta {ruta_id} — {drogeria} ({len(prods)} prods)")
    return redirect(url_for("admin"))

# ══════════════════════════════════════════════════════════════════
#  CRUD RUTAS — CON PUESTOS DE DESCARGA (nuevo)
# ══════════════════════════════════════════════════════════════════

@app.route("/crear_ruta_puestos", methods=["POST"])
@login_required
@admin_required
def crear_ruta_puestos():
    """
    Crea una ruta con múltiples puestos de descarga.
    Cada puesto es una droguería con sus propios productos.
    Numeración de puestos: P10, P20, P30, P40...
    """
    ruta_id  = request.form.get("ruta_id","").strip().upper()
    planilla = request.form.get("planilla","").strip()
    ciudad   = request.form.get("ciudad","Bogotá").strip()
    es_masiva = request.form.get("es_masiva","") == "1"

    if not ruta_id or not planilla:
        return redirect(url_for("admin"))
    if ruta_id in rutas or not re.match(r"^[A-Z0-9_-]{1,10}$", ruta_id):
        return redirect(url_for("admin"))

    # Leer puestos del formulario
    puesto_ids    = request.form.getlist("puesto_id[]")
    drogeria_lst  = request.form.getlist("puesto_drogeria[]")
    direccion_lst = request.form.getlist("puesto_direccion[]")
    ciudad_lst    = request.form.getlist("puesto_ciudad[]")

    puestos = []
    for i, pid in enumerate(puesto_ids):
        pid = pid.strip().upper()
        if not pid:
            pid = f"P{(i+1)*10}"

        drog = drogeria_lst[i].strip()  if i < len(drogeria_lst)  else ""
        dire = direccion_lst[i].strip() if i < len(direccion_lst) else ""
        ciu  = ciudad_lst[i].strip()    if i < len(ciudad_lst)    else ciudad

        if not drog:
            continue  # omitir puestos sin droguería

        # Productos del puesto i+1
        nombres = request.form.getlist(f"puesto_prod_nombre_{i+1}[]")
        totales = request.form.getlist(f"puesto_prod_total_{i+1}[]")
        prods = []
        for nombre, total in zip(nombres, totales):
            nombre = nombre.strip()
            if not nombre: continue
            try: total_int = max(1, int(total))
            except: total_int = 1
            prods.append({
                "sell_id": generar_sell_id(),
                "codigo":  str(len(prods)+1).zfill(3),
                "nombre":  nombre,
                "actual":  0,
                "total":   total_int,
            })

        puestos.append(_crear_puesto_dict(pid, i+1, drog, dire, ciu, prods))

    if not puestos:
        return redirect(url_for("admin"))

    sell_total_global = sum(p["selladas_total"] for p in puestos)
    rd = {
        "usuario":            None,
        "planilla":           planilla,
        "ciudad":             ciudad,
        "es_masiva":          es_masiva,
        "puestos":            puestos,
        "productos":          [],      # vacío: esta ruta usa puestos
        "selladas_total":     sell_total_global,
        "selladas_actual":    0,
        "cubetas_escaneadas": [],      # global para detectar duplicados entre puestos
        "errores":            0,
        "inicio":             None,
        "fin":                None,
        "duracion":           None,
        "estado":             "pendiente",
        "historial":          [],
        "fecha_creacion":     _today_str(),
    }
    RutaRepository.save(ruta_id, rd)
    _audit("CREAR_RUTA_PUESTOS",
           f"Ruta {ruta_id} con {len(puestos)} puestos — {sell_total_global} selladas")
    return redirect(url_for("admin"))

@app.route("/agregar_puesto/<ruta_id>", methods=["POST"])
@login_required
@admin_required
def agregar_puesto(ruta_id):
    """Agrega un nuevo puesto de descarga a una ruta existente."""
    if ruta_id not in rutas:
        return jsonify({"ok":False,"error":"Ruta no encontrada"}), 404
    rd = rutas[ruta_id]

    data      = request.get_json(silent=True) or {}
    drogeria  = str(data.get("drogeria","")).strip()
    direccion = str(data.get("direccion","")).strip()
    ciudad    = str(data.get("ciudad","Bogotá")).strip()
    productos_data = data.get("productos", [])

    if not drogeria:
        return jsonify({"ok":False,"error":"La droguería es obligatoria"}), 400

    puestos  = rd.setdefault("puestos", [])
    next_num = (len(puestos) + 1) * 10
    pid      = f"P{next_num}"
    orden    = len(puestos) + 1

    prods = []
    for item in productos_data:
        nombre = str(item.get("nombre","")).strip()
        if not nombre: continue
        try: total = max(1, int(item.get("total",1)))
        except: total = 1
        prods.append({
            "sell_id": generar_sell_id(),
            "codigo":  str(len(prods)+1).zfill(3),
            "nombre":  nombre,
            "actual":  0,
            "total":   total,
        })

    nuevo_puesto = _crear_puesto_dict(pid, orden, drogeria, direccion, ciudad, prods)
    puestos.append(nuevo_puesto)

    # Recalcular total global
    rd["selladas_total"] = sum(p["selladas_total"] for p in puestos)
    guardar()
    _audit("AGREGAR_PUESTO", f"Puesto {pid} ({drogeria}) → Ruta {ruta_id}")
    return jsonify({
        "ok":True,
        "puesto_id":pid,
        "puestos_total":len(puestos),
        "selladas_total":rd["selladas_total"],
    })

@app.route("/eliminar_ruta/<ruta_id>")
@login_required
@admin_required
def eliminar_ruta(ruta_id):
    for u in usuarios:
        if u.get("ruta") == ruta_id: u["ruta"] = None
    if RutaRepository.delete(ruta_id):
        _audit("ELIMINAR_RUTA",f"Ruta {ruta_id} eliminada","warning")
    return redirect(url_for("admin"))

@app.route("/resetear_ruta/<ruta_id>")
@login_required
@admin_required
def resetear_ruta(ruta_id):
    if ruta_id not in rutas: return redirect(url_for("admin"))
    r = rutas[ruta_id]

    # Resetear campos globales
    r.update({
        "selladas_actual":    0,
        "unidades_escaneadas":0,
        "errores":            0,
        "inicio":             None,
        "fin":                None,
        "duracion":           None,
        "historial":          [],
        "estado":             "pendiente",
        "cubetas_escaneadas": [],
    })

    # Resetear productos (ruta clásica)
    for p in r.get("productos",[]): p["actual"] = 0

    # Resetear puestos si existen
    for puesto in r.get("puestos",[]):
        puesto.update({
            "estado":             "pendiente",
            "inicio":             None,
            "fin":                None,
            "duracion":           None,
            "selladas_actual":    0,
            "cubetas_escaneadas": [],
            "errores":            0,
            "historial":          [],
        })
        for prod in puesto.get("productos",[]): prod["actual"] = 0

    guardar()
    _audit("RESETEAR_RUTA",f"Ruta {ruta_id} reseteada","warning")
    return redirect(url_for("admin"))

@app.route("/agregar_productos/<ruta_id>", methods=["POST"])
@login_required
@admin_required
def agregar_productos(ruta_id):
    if ruta_id not in rutas:
        return api_error("Ruta no encontrada","ruta_invalida",status=404)
    data = request.get_json(silent=True) or {}
    nuevos = data.get("productos",[])
    ro = rutas[ruta_id]; agregados = []

    # Si la ruta tiene puestos, agregar al primer puesto pendiente
    puestos = ro.get("puestos", [])
    if puestos:
        puesto_dest_id = data.get("puesto_id","")
        if puesto_dest_id:
            destino = next((p for p in puestos if p["puesto_id"]==puesto_dest_id), None)
        else:
            destino = next((p for p in puestos if p.get("estado")!="finalizada"), puestos[0])
        if not destino:
            return jsonify({"ok":False,"error":"Puesto no encontrado"})
        for item in nuevos:
            nombre = str(item.get("nombre","")).strip()
            if not nombre: continue
            try: total = max(1,int(item.get("total",1)))
            except: total = 1
            p = {"sell_id":generar_sell_id(),"codigo":str(len(destino["productos"])+1).zfill(3),
                 "nombre":nombre,"actual":0,"total":total}
            destino["productos"].append(p); agregados.append(p)
        destino["selladas_total"] = sum(p["total"] for p in destino["productos"])
        ro["selladas_total"]      = sum(p["selladas_total"] for p in puestos)
    else:
        for item in nuevos:
            nombre = str(item.get("nombre","")).strip()
            if not nombre: continue
            try: total = max(1,int(item.get("total",1)))
            except: total = 1
            p = {"sell_id":generar_sell_id(),"codigo":str(len(ro["productos"])+1).zfill(3),
                 "nombre":nombre,"actual":0,"total":total,"embalaje":1}
            ro["productos"].append(p); agregados.append(p)
        ro["selladas_total"] = sum(p["total"] for p in ro["productos"])

    guardar()
    _audit("AGREGAR_PRODUCTOS",f"{len(agregados)} productos → {ruta_id}")
    return jsonify({"ok":True,"agregados":len(agregados),"stats":estadisticas_ruta(ro)})

# ══════════════════════════════════════════════════════════════════
#  ESCANEO — SOPORTA RUTAS CON Y SIN PUESTOS
# ══════════════════════════════════════════════════════════════════

@app.route("/scan", methods=["POST"])
@login_required
def scan():
    codigo    = request.form.get("codigo",   "").strip().upper()
    ruta_id   = request.form.get("ruta_id",  "").strip()
    puesto_id = request.form.get("puesto_id","").strip()   # "" si ruta clásica
    hora      = _now_str()

    if ruta_id not in rutas:
        return api_error("Ruta no encontrada","ruta_invalida")

    rd      = rutas[ruta_id]
    puestos = rd.get("puestos", [])

    # ── RUTA CON PUESTOS ──────────────────────────────────────────
    if puestos:
        return _scan_con_puestos(rd, ruta_id, puestos, puesto_id, codigo, hora)

    # ── RUTA CLÁSICA (sin puestos) ────────────────────────────────
    return _scan_clasico(rd, ruta_id, codigo, hora)


def _scan_con_puestos(rd, ruta_id, puestos, puesto_id, codigo, hora):
    """Lógica de escaneo para rutas con puestos de descarga."""

    # Validaciones básicas
    if rd.get("estado") == "finalizada":
        return api_error("✅ Toda la ruta ya fue completada","ruta_finalizada")
    if not codigo:
        return api_error("Código vacío","codigo_vacio")
    if not _validar_codigo(codigo):
        return api_error(f"❌ Formato inválido: {codigo}","codigo_formato_invalido")

    # Detectar duplicado a nivel GLOBAL de ruta
    if codigo in set(rd.get("cubetas_escaneadas",[])):
        rd["errores"] = rd.get("errores",0) + 1
        guardar()
        return api_error(f"⚠️ Cubeta {codigo} ya fue escaneada en esta ruta","duplicado",rd)

    # Encontrar puesto activo
    if puesto_id:
        puesto = next((p for p in puestos if p["puesto_id"] == puesto_id), None)
    else:
        # Si no viene puesto_id, usar el primero no finalizado
        puesto = next(
            (p for p in sorted(puestos, key=lambda x: x.get("orden",0))
             if p.get("estado") != "finalizada"),
            None
        )
    if not puesto:
        return api_error("No hay puestos activos en esta ruta","sin_puesto_activo")
    if puesto.get("estado") == "finalizada":
        return api_error(
            f"El puesto {puesto['puesto_id']} ({puesto['drogeria']}) ya fue completado",
            "puesto_finalizado"
        )

    # Resolver código → producto
    prod_nombre, cantidad = _resolver_codigo(codigo)
    if prod_nombre is None:
        puesto["errores"] = puesto.get("errores",0) + 1
        entrada_err = {
            "sell_id":None,"hora":hora,"cubeta":codigo,
            "producto":"N/A","cantidad":0,"error":True,
            "mensaje":"Código no reconocido","puesto_id":puesto["puesto_id"]
        }
        puesto.setdefault("historial",[]).append(entrada_err)
        rd.setdefault("historial",[]).append(entrada_err)
        recalcular_estado_ruta_con_puestos(rd)
        guardar()
        return api_error(f"❌ Código {codigo} no reconocido","codigo_invalido",rd)

    # Verificar que el producto pertenezca a este puesto
    nombres_puesto = {p["nombre"] for p in puesto.get("productos",[])}
    if prod_nombre not in nombres_puesto:
        puesto["errores"] = puesto.get("errores",0) + 1
        entrada_err = {
            "sell_id":None,"hora":hora,"cubeta":codigo,
            "producto":prod_nombre,"cantidad":0,"error":True,
            "mensaje":f"{prod_nombre} no pertenece al puesto {puesto['puesto_id']}",
            "puesto_id":puesto["puesto_id"]
        }
        puesto.setdefault("historial",[]).append(entrada_err)
        rd.setdefault("historial",[]).append(entrada_err)
        recalcular_estado_ruta_con_puestos(rd)
        guardar()
        return api_error(
            f"⛔ {prod_nombre} no está en el puesto {puesto['puesto_id']} — {puesto['drogeria']}",
            "producto_no_en_puesto", rd
        )

    # Registrar inicio del puesto y de la ruta
    if puesto.get("inicio") is None:
        puesto["inicio"] = hora
        puesto["estado"] = "en_proceso"
    if rd.get("inicio") is None:
        rd["inicio"] = hora

    # Registrar cubeta globalmente
    rd.setdefault("cubetas_escaneadas",[]).append(codigo)

    # Actualizar producto
    sid = generar_sell_id()
    completado = False; ya_completo = False
    for prod in puesto.get("productos",[]):
        if prod["nombre"] == prod_nombre:
            if prod["actual"] >= prod["total"]:
                ya_completo = True
                puesto["errores"] = puesto.get("errores",0) + 1
            else:
                prod["actual"] += cantidad
                if prod["actual"] >= prod["total"]: completado = True
            break

    msg = (f"✅ {prod_nombre} ya estaba completo en {puesto['drogeria']}" if ya_completo
           else f"🎯 ¡{prod_nombre} completado en {puesto['drogeria']}!" if completado
           else f"📦 {prod_nombre} → {puesto['drogeria']} registrado")

    puesto["selladas_actual"] = puesto.get("selladas_actual",0) + 1

    entrada = {
        "sell_id":sid,"hora":hora,"fecha":_today_str(),"cubeta":codigo,
        "producto":prod_nombre,"cantidad":cantidad,
        "error":False,"mensaje":msg,
        "puesto_id":puesto["puesto_id"],
        "drogeria":puesto["drogeria"]
    }
    puesto.setdefault("historial",[]).append(entrada)
    rd.setdefault("historial",[]).append(entrada)

    # ¿Se completó el puesto?
    puesto_fin = False
    if puesto_esta_completo(puesto) and not puesto.get("fin"):
        puesto["fin"]    = hora
        puesto["estado"] = "finalizada"
        puesto_fin       = True
        try:
            delta = datetime.strptime(hora,"%H:%M:%S") - datetime.strptime(puesto["inicio"],"%H:%M:%S")
            m,s = divmod(int(delta.total_seconds()),60)
            puesto["duracion"] = f"{m}m {s}s"
        except: puesto["duracion"] = None
        _audit("PUESTO_FINALIZADO", f"Ruta {ruta_id} puesto {puesto['puesto_id']} — {puesto['drogeria']}")

    # Recalcular estado global de la ruta
    recalcular_estado_ruta_con_puestos(rd)

    # ¿Se completó toda la ruta?
    ruta_fin = False
    if rd["estado"] == "finalizada" and not rd.get("fin"):
        rd["fin"] = hora
        try:
            delta = datetime.strptime(hora,"%H:%M:%S") - datetime.strptime(rd["inicio"],"%H:%M:%S")
            m,s = divmod(int(delta.total_seconds()),60)
            rd["duracion"] = f"{m}m {s}s"
        except: rd["duracion"] = None
        ruta_fin = True
        _audit("RUTA_FINALIZADA",f"Ruta {ruta_id} — todos los puestos completados")

    guardar()
    stats_global = estadisticas_ruta(rd)
    stats_puesto = estadisticas_puesto(puesto)

    return jsonify({
        "ok":True,
        "sell_id":sid,
        "producto":prod_nombre,
        "msg_producto":msg,
        "producto_completado":completado,
        "ya_estaba_completo":ya_completo,
        "puesto_finalizado":puesto_fin,
        "finalizada_ahora":ruta_fin,
        "codigo":codigo,
        "ruta":ruta_id,
        "puesto_id":puesto["puesto_id"],
        "drogeria":puesto["drogeria"],
        "ciudad":puesto.get("ciudad",""),
        "cantidad":cantidad,
        "inicio":rd["inicio"],
        "fin":rd.get("fin"),
        "duracion":rd.get("duracion"),
        "estado":rd["estado"],
        "productos":puesto.get("productos",[]),
        "historial":puesto.get("historial",[]),
        "stats":stats_puesto,
        "stats_global":stats_global,
        "puestos_resumen":[estadisticas_puesto(p) for p in rd.get("puestos",[])],
    })


def _scan_clasico(rd, ruta_id, codigo, hora):
    """Lógica de escaneo original para rutas sin puestos (compatibilidad total)."""
    productos_ruta = rd.get("productos",[])
    if rd.get("estado") == "finalizada":
        return api_error("✅ Esta planilla ya fue completada","ruta_finalizada")
    if not codigo:
        return api_error("Código vacío","codigo_vacio")
    if not _validar_codigo(codigo):
        return api_error(f"❌ Formato inválido: {codigo}","codigo_formato_invalido",rd)
    if codigo in get_cubetas_set(rd):
        rd["errores"] += 1
        _agregar_historial(rd,{"sell_id":None,"hora":hora,"cubeta":codigo,
            "producto":"N/A","cantidad":0,"error":True,"mensaje":"Cubeta duplicada en esta ruta"})
        guardar(); return api_error(f"⚠️ Cubeta {codigo} ya fue escaneada","duplicado",rd)

    prod_nombre, cantidad = _resolver_codigo(codigo)
    if prod_nombre is None:
        rd["errores"] += 1
        _agregar_historial(rd,{"sell_id":None,"hora":hora,"cubeta":codigo,
            "producto":"N/A","cantidad":0,"error":True,"mensaje":"Código no reconocido"})
        guardar(); return api_error(f"❌ Código {codigo} no reconocido","codigo_invalido",rd)

    nombres_en_ruta = {p["nombre"] for p in productos_ruta}
    if prod_nombre not in nombres_en_ruta:
        rd["errores"] += 1
        _agregar_historial(rd,{"sell_id":None,"hora":hora,"cubeta":codigo,
            "producto":prod_nombre,"cantidad":0,"error":True,"mensaje":f"Producto no pertenece a {ruta_id}"})
        guardar(); return api_error(f"⛔ {prod_nombre} no está en {ruta_id}","producto_no_en_ruta",rd)

    rd["cubetas_escaneadas"].append(codigo)
    if rd["inicio"] is None: rd["inicio"] = hora; rd["estado"] = "en_proceso"
    sid = generar_sell_id(); completado = False; ya_completo = False
    for p in productos_ruta:
        if p["nombre"] == prod_nombre:
            if p["actual"] >= p["total"]: ya_completo = True; rd["errores"] += 1
            else:
                p["actual"] += cantidad
                if p["actual"] >= p["total"]: completado = True
            break

    msg = (f"✅ {prod_nombre} ya estaba completado" if ya_completo
           else f"🎯 ¡{prod_nombre} completado!" if completado
           else f"📦 {prod_nombre} registrado")
    rd["selladas_actual"] += 1
    _agregar_historial(rd,{"sell_id":sid,"hora":hora,"fecha":_today_str(),"cubeta":codigo,
        "producto":prod_nombre,"cantidad":cantidad,"error":False,"mensaje":msg})
    stats = estadisticas_ruta(rd); fin_ahora = False
    if ruta_esta_completa(rd) and not rd["fin"]:
        rd["fin"] = hora; rd["estado"] = "finalizada"
        try:
            delta = datetime.strptime(hora,"%H:%M:%S") - datetime.strptime(rd["inicio"],"%H:%M:%S")
            m,s = divmod(int(delta.total_seconds()),60); rd["duracion"] = f"{m}m {s}s"
        except: rd["duracion"] = None
        stats = estadisticas_ruta(rd); fin_ahora = True
        _audit("RUTA_FINALIZADA",f"Ruta {ruta_id} completada")
    guardar()
    return jsonify({
        "ok":True,"sell_id":sid,"producto":prod_nombre,"msg_producto":msg,
        "producto_completado":completado,"ya_estaba_completo":ya_completo,
        "finalizada_ahora":fin_ahora,"codigo":codigo,"ruta":ruta_id,
        "drogeria":rd.get("drogeria",""),"direccion":rd.get("direccion",""),
        "ciudad":rd.get("ciudad",""),
        "cantidad":cantidad,"inicio":rd["inicio"],"fin":rd.get("fin"),
        "duracion":rd.get("duracion"),"estado":rd["estado"],
        "productos":productos_ruta,"historial":rd["historial"],"stats":stats,
        "puestos_resumen":[],
    })


def _resolver_codigo(codigo):
    """Resuelve un código de cubeta a (producto, cantidad). Retorna (None, 0) si no reconoce."""
    if codigo in CUBETAS_BASE:
        info = CUBETAS_BASE[codigo]
        return info["producto"], info["cantidad"]
    prefijo = codigo[:3]
    if prefijo in PREFIJOS:
        return PREFIJOS[prefijo], 1
    return None, 0

# ══════════════════════════════════════════════════════════════════
#  API HISTORIAL MULTI-DÍA
# ══════════════════════════════════════════════════════════════════

@app.route("/api/historial/<ruta_id>")
@login_required
def api_historial(ruta_id):
    """Devuelve el historial completo de una ruta con filtros opcionales.

    Query params:
        fecha       — filtra por fecha exacta (YYYY-MM-DD), ej: ?fecha=2026-05-16
        desde       — filtra desde esta fecha inclusive (YYYY-MM-DD)
        hasta       — filtra hasta esta fecha inclusive (YYYY-MM-DD)
        solo_errores— "1" para ver solo registros con error
        page        — número de página (1-based, default 1)
        per_page    — registros por página (default 100, máx 500)
    """
    if ruta_id not in rutas:
        return jsonify({"ok": False, "error": "Ruta no encontrada"}), 404

    rd = rutas[ruta_id]
    historial = list(rd.get("historial", []))

    # ── Filtros ────────────────────────────────────────────────────
    fecha_exacta = request.args.get("fecha", "").strip()
    desde        = request.args.get("desde", "").strip()
    hasta        = request.args.get("hasta", "").strip()
    solo_errores = request.args.get("solo_errores", "0") == "1"

    if fecha_exacta:
        historial = [h for h in historial if h.get("fecha") == fecha_exacta]
    else:
        if desde:
            historial = [h for h in historial if h.get("fecha","") >= desde]
        if hasta:
            historial = [h for h in historial if h.get("fecha","") <= hasta]
    if solo_errores:
        historial = [h for h in historial if h.get("error")]

    # ── Paginación ─────────────────────────────────────────────────
    try:    per_page = min(int(request.args.get("per_page", 100)), 500)
    except: per_page = 100
    try:    page = max(1, int(request.args.get("page", 1)))
    except: page = 1

    total   = len(historial)
    # Más recientes primero
    historial_ord = list(reversed(historial))
    inicio  = (page - 1) * per_page
    pagina  = historial_ord[inicio: inicio + per_page]

    # ── Fechas disponibles (para el selector de días) ──────────────
    todas_fechas = sorted(set(
        h.get("fecha", _today_str())
        for h in rd.get("historial", [])
        if h.get("fecha")
    ), reverse=True)

    return jsonify({
        "ok":            True,
        "ruta_id":       ruta_id,
        "total":         total,
        "page":          page,
        "per_page":      per_page,
        "pages":         max(1, -(-total // per_page)),   # ceil division
        "historial":     pagina,
        "fechas_disponibles": todas_fechas,
        "filtros": {
            "fecha":       fecha_exacta,
            "desde":       desde,
            "hasta":       hasta,
            "solo_errores":solo_errores,
        }
    })


@app.route("/api/historial_fechas/<ruta_id>")
@login_required
def api_historial_fechas(ruta_id):
    """Devuelve solo la lista de fechas disponibles y conteos para el selector de días."""
    if ruta_id not in rutas:
        return jsonify({"ok": False, "error": "Ruta no encontrada"}), 404
    rd = rutas[ruta_id]
    conteo = {}
    for h in rd.get("historial", []):
        f = h.get("fecha", _today_str())
        conteo[f] = conteo.get(f, 0) + 1
    fechas = [{"fecha": f, "total": conteo[f]} for f in sorted(conteo, reverse=True)]
    return jsonify({"ok": True, "fechas": fechas})


# ══════════════════════════════════════════════════════════════════
#  API NOVEDADES
# ══════════════════════════════════════════════════════════════════

@app.route("/alerta", methods=["POST"])
@login_required
def alerta():
    data = request.get_json(silent=True) or {}
    obs  = str(data.get("observacion","")).strip()
    if not obs: return jsonify({"ok":False,"error":"Observación vacía"}),400
    nov = NovedadRepository.create({
        "id":generar_id(),"usuario":session["usuario"],
        "ruta_id":data.get("ruta_id",""),"tipo":data.get("tipo","otro"),
        "accion":data.get("accion",""),"observacion":obs[:500],
        "hora":_now_str(),"fecha":_today_str(),"leida":False,
        "estado":"pendiente","admin_nota":None,"fecha_resolucion":None,
    })
    _audit("NOVEDAD",f"Novedad tipo {nov['tipo']} en ruta {nov['ruta_id']}")
    return jsonify({"ok":True,"id":nov["id"]})

@app.route("/api/solicitudes_pendientes")
@login_required
def solicitudes_pendientes():
    return jsonify({"count":NovedadRepository.pendientes_count()})

@app.route("/api/marcar_leidas", methods=["POST"])
@login_required
@admin_required
def marcar_leidas():
    for s in solicitudes: s["leida"] = True
    guardar(); return jsonify({"ok":True})

@app.route("/api/aprobar_novedad/<nid>", methods=["POST"])
@login_required
@admin_required
def aprobar_novedad(nid):
    data = request.get_json(silent=True) or {}
    nota = str(data.get("nota","")).strip()
    ok   = NovedadRepository.update(nid,{"estado":"aprobada",
        "admin_nota":nota or "Aprobada por administrador",
        "fecha_resolucion":_today_str(),"hora_resolucion":_now_str(),
        "admin_usuario":session.get("usuario"),"leida":True})
    if not ok: return jsonify({"ok":False,"error":"Novedad no encontrada"}),404
    _audit("APROBAR_NOVEDAD",f"Novedad {nid} aprobada")
    return jsonify({"ok":True,"mensaje":"Novedad aprobada exitosamente"})

@app.route("/api/rechazar_novedad/<nid>", methods=["POST"])
@login_required
@admin_required
def rechazar_novedad(nid):
    data = request.get_json(silent=True) or {}
    nota = str(data.get("nota","")).strip()
    if not nota: return jsonify({"ok":False,"error":"Debes proporcionar una razón"}),400
    ok = NovedadRepository.update(nid,{"estado":"rechazada","admin_nota":nota,
        "fecha_resolucion":_today_str(),"hora_resolucion":_now_str(),
        "admin_usuario":session.get("usuario"),"leida":True})
    if not ok: return jsonify({"ok":False,"error":"Novedad no encontrada"}),404
    _audit("RECHAZAR_NOVEDAD",f"Novedad {nid} rechazada")
    return jsonify({"ok":True,"mensaje":"Novedad rechazada"})

@app.route("/api/eliminar_novedad/<nid>", methods=["POST"])
@login_required
@admin_required
def eliminar_novedad(nid):
    if NovedadRepository.delete(nid):
        _audit("ELIMINAR_NOVEDAD",f"Novedad {nid} eliminada","warning")
        return jsonify({"ok":True,"mensaje":"Novedad eliminada"})
    return jsonify({"ok":False,"error":"Novedad no encontrada"}),404

# ══════════════════════════════════════════════════════════════════
#  API DATOS EN TIEMPO REAL
# ══════════════════════════════════════════════════════════════════

@app.route("/api/stats/<ruta_id>")
@login_required
def api_stats(ruta_id):
    if ruta_id not in rutas: return jsonify({"ok":False,"error":"Ruta no encontrada"}),404
    if session.get("rol") != "admin":
        if get_ruta_del_usuario() != ruta_id: return jsonify({"ok":False,"error":"Sin permisos"}),403
    r = rutas[ruta_id]
    stats = estadisticas_ruta(r)
    puestos_stats = [estadisticas_puesto(p) for p in r.get("puestos",[])]
    return jsonify({"ok":True,"stats":stats,"puestos":puestos_stats})

@app.route("/api/puestos/<ruta_id>")
@login_required
def api_puestos(ruta_id):
    """Retorna el estado de todos los puestos de una ruta."""
    if ruta_id not in rutas: return jsonify({"ok":False,"error":"Ruta no encontrada"}),404
    r = rutas[ruta_id]
    puestos = r.get("puestos",[])
    return jsonify({
        "ok":True,
        "ruta_id":ruta_id,
        "tiene_puestos":len(puestos)>0,
        "puestos":[estadisticas_puesto(p) for p in puestos],
        "stats_global":estadisticas_ruta(r),
    })

@app.route("/api/dashboard_data")
@login_required
@admin_required
def dashboard_data():
    return jsonify({
        "ok":True,
        "kpis":            generar_kpis_globales(),
        "turnos":          generar_reporte_turnos(),
        "operarios":       generar_reporte_operarios(),
        "novedades_stats": NovedadRepository.stats(),
        "graficas":        generar_datos_graficas(),
        "timestamp":       _ts(),
    })

@app.route("/api/reporte_turnos")
@login_required
@admin_required
def reporte_turnos_api():
    return jsonify({"ok":True,"turnos":generar_reporte_turnos()})

@app.route("/api/reporte_operarios")
@login_required
@admin_required
def reporte_operarios_api():
    return jsonify({"ok":True,"operarios":generar_reporte_operarios()})

@app.route("/api/auditoria")
@login_required
@admin_required
def api_auditoria():
    page     = max(1,int(request.args.get("page",1)))
    per_page = min(200,int(request.args.get("per_page",50)))
    nivel    = request.args.get("nivel","")
    registros = list(reversed(auditoria))
    if nivel: registros = [r for r in registros if r.get("nivel")==nivel]
    total  = len(registros)
    inicio = (page-1)*per_page
    return jsonify({"ok":True,"registros":registros[inicio:inicio+per_page],
        "total":total,"page":page,"per_page":per_page,"pages":(total+per_page-1)//per_page})

# ══════════════════════════════════════════════════════════════════
#  MANUAL
# ══════════════════════════════════════════════════════════════════

@app.route("/manual")
@login_required
def manual():
    return render_template("manual.html", rol=session.get("rol","operario"))




# ══════════════════════════════════════════════════════════════════
#  EXPORTACIÓN XLSX
# ══════════════════════════════════════════════════════════════════

@app.route("/exportar/rutas.xlsx")
@login_required
@admin_required
def exportar_rutas_xlsx_route():
    buf = exportar_rutas_xlsx(rutas, TURNOS, usuarios)
    return Response(
        buf.read(),
        mimetype="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        headers={"Content-Disposition": f"attachment;filename=rutas_{_today_str()}.xlsx"},
    )


@app.route("/exportar/operarios.xlsx")
@login_required
@admin_required
def exportar_operarios_xlsx_route():
    rep = generar_reporte_operarios()
    buf = exportar_operarios_xlsx(rep, TURNOS)
    return Response(
        buf.read(),
        mimetype="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        headers={"Content-Disposition": f"attachment;filename=operarios_{_today_str()}.xlsx"},
    )


@app.route("/exportar/novedades.xlsx")
@login_required
@admin_required
def exportar_novedades_xlsx_route():
    buf = exportar_novedades_xlsx(solicitudes)
    return Response(
        buf.read(),
        mimetype="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        headers={"Content-Disposition": f"attachment;filename=novedades_{_today_str()}.xlsx"},
    )


@app.route("/exportar/historial/<ruta_id>.xlsx")
@login_required
@admin_required
def exportar_historial_xlsx_route(ruta_id):
    if ruta_id not in rutas:
        return jsonify({"error": "Ruta no encontrada"}), 404
    buf = exportar_historial_ruta_xlsx(ruta_id, rutas[ruta_id])
    return Response(
        buf.read(),
        mimetype="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        headers={"Content-Disposition": f"attachment;filename=historial_{ruta_id}_{_today_str()}.xlsx"},
    )


@app.route("/exportar/dashboard.xlsx")
@login_required
@admin_required
def exportar_dashboard_xlsx_route():
    kpis          = generar_kpis_globales()
    rep_turnos    = generar_reporte_turnos()
    rep_operarios = generar_reporte_operarios()
    buf = exportar_dashboard_xlsx(
        kpis, rep_turnos, rep_operarios, rutas, solicitudes, TURNOS
    )
    return Response(
        buf.read(),
        mimetype="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        headers={"Content-Disposition": f"attachment;filename=dashboard_{_today_str()}.xlsx"},
    )


@app.route("/exportar/auditoria.xlsx")
@login_required
@admin_required
def exportar_auditoria_xlsx_route():
    buf = exportar_auditoria_xlsx(auditoria)
    return Response(
        buf.read(),
        mimetype="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        headers={"Content-Disposition": f"attachment;filename=auditoria_{_today_str()}.xlsx"},
    )


# ══════════════════════════════════════════════════════════════════
#  EXPORTACIÓN PDF
# ══════════════════════════════════════════════════════════════════

@app.route("/exportar/dashboard.pdf")
@login_required
@admin_required
def exportar_dashboard_pdf_route():
    kpis          = generar_kpis_globales()
    rep_turnos    = generar_reporte_turnos()
    rep_operarios = generar_reporte_operarios()
    buf = exportar_dashboard_pdf(
        kpis, rep_turnos, rep_operarios, rutas, solicitudes
    )
    return Response(
        buf.read(),
        mimetype="application/pdf",
        headers={"Content-Disposition": f"attachment;filename=dashboard_{_today_str()}.pdf"},
    )

# ══════════════════════════════════════════════════════════════════
#  EXPORTACIÓN CSV
# ══════════════════════════════════════════════════════════════════

def _csv_response(rows, headers, filename):
    """Helper: construye una respuesta CSV."""
    output = io.StringIO()
    writer = csv.writer(output)
    writer.writerow(headers)
    writer.writerows(rows)
    return Response(
        output.getvalue(),
        mimetype="text/csv; charset=utf-8",
        headers={"Content-Disposition": f"attachment;filename={filename}"},
    )


@app.route("/exportar/rutas.csv")
@login_required
@admin_required
def exportar_rutas_csv():
    headers = ["ID", "Droguería", "Ciudad", "Planilla", "Operario",
               "Estado", "Escaneos", "Total", "Progreso%", "Errores",
               "Inicio", "Fin", "Duración", "Puestos"]
    rows = []
    for rid, r in sorted(rutas.items()):
        st  = estadisticas_ruta(r)
        rows.append([
            rid, r.get("drogeria",""), r.get("ciudad",""),
            r.get("planilla",""), r.get("usuario","–"),
            st["estado"], st["selladas_actual"], st["selladas_total"],
            st["porcentaje"], st["errores"],
            r.get("inicio","–"), r.get("fin","–"), r.get("duracion","–"),
            len(r.get("puestos",[])),
        ])
    return _csv_response(rows, headers, f"rutas_{_today_str()}.csv")


@app.route("/exportar/operarios.csv")
@login_required
@admin_required
def exportar_operarios_csv():
    headers = ["Usuario", "Nombre", "Turno", "Ruta", "Escaneos",
               "Errores", "Novedades", "Eficiencia%", "Cumplimiento%", "Estado"]
    rep = generar_reporte_operarios()
    rows = [[
        op["username"], op.get("nombre",""), op.get("turno","–"),
        op.get("ruta","–"), op.get("escaneos",0), op.get("errores",0),
        op.get("novedades",0), op.get("eficiencia",0),
        op.get("cumplimiento",0), op.get("estado","–"),
    ] for op in rep]
    return _csv_response(rows, headers, f"operarios_{_today_str()}.csv")


@app.route("/exportar/turnos.csv")
@login_required
@admin_required
def exportar_turnos_csv():
    headers = ["Turno", "Operarios", "Rutas", "Escaneos",
               "Finalizadas", "Pendientes", "En proceso",
               "Errores", "Eficiencia%", "Cumplimiento%"]
    rep = generar_reporte_turnos()
    rows = [[
        t["info"].get("nombre", tid),
        t.get("operarios",0), t.get("rutas",0), t.get("escaneos",0),
        t.get("finalizadas",0), t.get("pendientes",0), t.get("en_proceso",0),
        t.get("errores",0), t.get("eficiencia",0), t.get("cumplimiento",0),
    ] for tid, t in rep.items()]
    return _csv_response(rows, headers, f"turnos_{_today_str()}.csv")


@app.route("/exportar/historial/<ruta_id>.csv")
@login_required
@admin_required
def exportar_historial_csv(ruta_id):
    if ruta_id not in rutas:
        return jsonify({"error": "Ruta no encontrada"}), 404
    r = rutas[ruta_id]
    headers = ["SELL-ID", "Hora", "Cubeta", "Producto",
               "Cantidad", "Error", "Mensaje", "Puesto"]
    rows = [[
        h.get("sell_id","–") or "–",
        h.get("hora",""), h.get("cubeta",""),
        h.get("producto",""), h.get("cantidad",0),
        "Sí" if h.get("error") else "No",
        h.get("mensaje",""),
        h.get("puesto_id","–") or "–",
    ] for h in r.get("historial",[])]
    return _csv_response(rows, headers, f"historial_{ruta_id}_{_today_str()}.csv")

@app.route("/api/cubetas")
@login_required
@admin_required
def api_cubetas():
    page     = max(1,int(request.args.get("page",1)))
    per_page = min(200,int(request.args.get("per_page",50)))
    fr       = request.args.get("ruta","").strip()
    q        = request.args.get("q","").strip().lower()
    cl = [{"codigo":k,**v} for k,v in CUBETAS_BASE.items()]
    if fr: cl = [c for c in cl if c["ruta"]==fr]
    if q:  cl = [c for c in cl if q in c["codigo"].lower() or q in c["producto"].lower()]
    total = len(cl); inicio = (page-1)*per_page
    return jsonify({"ok":True,"cubetas":cl[inicio:inicio+per_page],
        "total":total,"page":page,"per_page":per_page,"pages":(total+per_page-1)//per_page})

# ══════════════════════════════════════════════════════════════════
#  MANEJO DE ERRORES
# ══════════════════════════════════════════════════════════════════

@app.errorhandler(404)
def not_found(e):
    if request.is_json: return jsonify({"ok":False,"error":"Recurso no encontrado"}),404
    return render_template("login.html",error="Página no encontrada"),404

@app.errorhandler(500)
def server_error(e):
    logger.error("Error interno: %s", e)
    if request.is_json: return jsonify({"ok":False,"error":"Error interno"}),500
    return render_template("login.html",error="Error interno — contacta al administrador"),500

# ══════════════════════════════════════════════════════════════════
#  ARRANQUE
# ══════════════════════════════════════════════════════════════════

cargar()
_recalcular_sell_counter()
init_datos()

if __name__ == "__main__":
    debug = os.environ.get("FLASK_DEBUG","false").lower() == "true"
    port  = int(os.environ.get("PORT",5000))
    logger.info("🚀 Coopidrogas v2.0 iniciando en puerto %d", port)
    app.run(debug=debug, host="0.0.0.0", port=port)