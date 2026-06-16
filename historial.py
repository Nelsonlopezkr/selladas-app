"""
routes/historial.py
-------------------
Blueprint para el historial de selladas.
Agregar a app.py:
    from routes.historial import historial_bp
    app.register_blueprint(historial_bp)
"""

from flask import Blueprint, request, jsonify, render_template
from models import db, Sellada          # ajusta el import a tu modelo
from sqlalchemy import or_, func
from datetime import datetime, date

historial_bp = Blueprint('historial', __name__, url_prefix='/historial')


# ── Página principal ────────────────────────────────────────────────────────
@historial_bp.route('/')
def index():
    return render_template('historial_selladas.html')


# ── API: datos de la tabla con filtrado, orden y paginación ─────────────────
@historial_bp.route('/api/datos')
def api_datos():
    """
    Query params:
        q          – búsqueda libre (ruta, operario, observaciones)
        estado     – filtro de estado ('', 'completado', 'pendiente', 'error')
        orden      – columna a ordenar  (timestamp | ruta | operario | estado)
        dir        – dirección          (asc | desc)
        pagina     – página actual      (default 1)
        por_pagina – registros/página   (default 15)
        fecha_ini  – YYYY-MM-DD
        fecha_fin  – YYYY-MM-DD
    """
    q          = request.args.get('q', '').strip()
    estado     = request.args.get('estado', '')
    orden      = request.args.get('orden', 'timestamp')
    direccion  = request.args.get('dir', 'desc')
    pagina     = max(1, int(request.args.get('pagina', 1)))
    por_pagina = min(100, max(5, int(request.args.get('por_pagina', 15))))
    fecha_ini  = request.args.get('fecha_ini', '')
    fecha_fin  = request.args.get('fecha_fin', '')

    query = Sellada.query

    # ── Búsqueda libre ──────────────────────────────────────────────────────
    if q:
        like = f'%{q}%'
        query = query.filter(or_(
            Sellada.ruta.ilike(like),
            Sellada.operario.ilike(like),
            Sellada.observaciones.ilike(like),
        ))

    # ── Filtro de estado ────────────────────────────────────────────────────
    if estado:
        query = query.filter(Sellada.estado == estado)

    # ── Filtro de fechas ────────────────────────────────────────────────────
    if fecha_ini:
        try:
            query = query.filter(Sellada.timestamp >= datetime.fromisoformat(fecha_ini))
        except ValueError:
            pass
    if fecha_fin:
        try:
            query = query.filter(Sellada.timestamp <= datetime.fromisoformat(fecha_fin + 'T23:59:59'))
        except ValueError:
            pass

    # ── Ordenamiento ────────────────────────────────────────────────────────
    columnas_validas = {'timestamp', 'ruta', 'operario', 'estado', 'escaneos'}
    col = orden if orden in columnas_validas else 'timestamp'
    col_obj = getattr(Sellada, col)
    col_ord = col_obj.desc() if direccion == 'desc' else col_obj.asc()
    query = query.order_by(col_ord)

    # ── Paginación ──────────────────────────────────────────────────────────
    total    = query.count()
    paginas  = max(1, -(-total // por_pagina))          # ceil division
    registros = query.offset((pagina - 1) * por_pagina).limit(por_pagina).all()

    return jsonify({
        'ok': True,
        'total': total,
        'pagina': pagina,
        'paginas': paginas,
        'por_pagina': por_pagina,
        'datos': [_serializar(r) for r in registros],
    })


# ── API: resumen / badges de estado ─────────────────────────────────────────
@historial_bp.route('/api/resumen')
def api_resumen():
    hoy = date.today()
    total    = Sellada.query.count()
    hoy_cnt  = Sellada.query.filter(func.date(Sellada.timestamp) == hoy).count()
    estados  = db.session.query(Sellada.estado, func.count()).group_by(Sellada.estado).all()
    return jsonify({
        'ok': True,
        'total': total,
        'hoy': hoy_cnt,
        'estados': {e: c for e, c in estados},
    })


# ── Serialización ────────────────────────────────────────────────────────────
def _serializar(s: Sellada) -> dict:
    """
    Ajusta los campos a los que existan en tu modelo.
    Si tu modelo tiene nombres distintos, cámbialos aquí.
    """
    ts: datetime = s.timestamp
    return {
        'id':           s.id,
        'ruta':         getattr(s, 'ruta', '—') or '—',
        'operario':     getattr(s, 'operario', '—') or '—',
        'fecha':        ts.strftime('%d/%m/%Y') if ts else '—',
        'hora':         ts.strftime('%H:%M:%S') if ts else '—',
        'timestamp_iso': ts.isoformat() if ts else None,
        'estado':       getattr(s, 'estado', 'procesado') or 'procesado',
        'observaciones': getattr(s, 'observaciones', '') or '',
        'escaneos':     getattr(s, 'escaneos', 1) or 1,
        'codigo_qr':    getattr(s, 'codigo_qr', '') or '',
    }