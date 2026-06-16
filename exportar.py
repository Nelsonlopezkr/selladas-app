"""
╔══════════════════════════════════════════════════════════════════╗
║  exportar.py — Exportaciones profesionales Coopidrogas v3.0      ║
║  Formatos: XLSX (openpyxl) · PDF (reportlab)                     ║
║  Autor: Nelson Lopez · Mayo 2026                                  ║
╚══════════════════════════════════════════════════════════════════╝
"""

import io
from datetime import datetime
from openpyxl import Workbook
from openpyxl.styles import (
    Font, PatternFill, Alignment, Border, Side,
    GradientFill, numbers
)
from openpyxl.utils import get_column_letter
from openpyxl.drawing.image import Image as XLImage
from openpyxl.chart import BarChart, PieChart, Reference
from openpyxl.chart.series import DataPoint


# ═══════════════════════════════════════════════════════════════════
#  PALETA CORPORATIVA
# ═══════════════════════════════════════════════════════════════════
C_NAVY        = "0F172A"   # Fondo oscuro encabezados
C_BRAND       = "4F46E5"   # Indigo principal
C_BRAND_LIGHT = "EEF2FF"   # Indigo claro fondo
C_AMBER       = "D97706"   # Naranja/ámbar texto
C_AMBER_BG    = "FEF3C7"   # Fondo ámbar claro
C_AMBER_DARK  = "B45309"   # Ámbar oscuro
C_GREEN       = "059669"   # Verde success texto
C_GREEN_BG    = "D1FAE5"   # Verde claro fondo
C_GREEN_DARK  = "065F46"   # Verde oscuro
C_RED         = "DC2626"   # Rojo error texto
C_RED_BG      = "FEE2E2"   # Rojo claro fondo
C_BLUE        = "2563EB"   # Azul info texto
C_BLUE_BG     = "DBEAFE"   # Azul claro fondo
C_VIOLET      = "7C3AED"   # Violeta
C_VIOLET_BG   = "EDE9FE"   # Violeta claro
C_SLATE       = "475569"   # Texto secundario
C_SLATE_LIGHT = "F1F5F9"   # Fondo alterno filas
C_BORDER      = "CBD5E1"   # Bordes suaves
C_WHITE       = "FFFFFF"
C_BLACK       = "000000"

# Colores para turnos
TURNO_COLORS = {
    "henry":  {"fg": C_AMBER,  "bg": C_AMBER_BG},
    "german": {"fg": C_BLUE,   "bg": C_BLUE_BG},
    "jhonny": {"fg": C_GREEN,  "bg": C_GREEN_BG},
}

# ═══════════════════════════════════════════════════════════════════
#  HELPERS DE ESTILO
# ═══════════════════════════════════════════════════════════════════

def _side(style="thin", color=C_BORDER):
    return Side(style=style, color=color)

def _border(style="thin", color=C_BORDER):
    s = _side(style, color)
    return Border(left=s, right=s, top=s, bottom=s)

def _border_bottom_only(color=C_BORDER, style="medium"):
    return Border(bottom=Side(style=style, color=color))

def _fill(hex_color):
    return PatternFill("solid", fgColor=hex_color)

def _font(bold=False, size=10, color=C_BLACK, name="Calibri", italic=False):
    return Font(name=name, bold=bold, size=size, color=color, italic=italic)

def _align(h="left", v="center", wrap=False):
    return Alignment(horizontal=h, vertical=v, wrap_text=wrap)

def _apply_cell(cell, value=None, font=None, fill=None,
                alignment=None, border=None, number_format=None):
    if value is not None:
        cell.value = value
    if font:
        cell.font = font
    if fill:
        cell.fill = fill
    if alignment:
        cell.alignment = alignment
    if border:
        cell.border = border
    if number_format:
        cell.number_format = number_format

def _auto_ancho(ws, minimo=8, maximo=55):
    for col in ws.columns:
        max_len = 0
        col_letter = get_column_letter(col[0].column)
        for cell in col:
            try:
                val = str(cell.value) if cell.value is not None else ""
                max_len = max(max_len, len(val))
            except Exception:
                pass
        ws.column_dimensions[col_letter].width = max(minimo, min(maximo, max_len + 4))


# ═══════════════════════════════════════════════════════════════════
#  BLOQUE CABECERA CORPORATIVA
# ═══════════════════════════════════════════════════════════════════

def _cabecera(ws, titulo, subtitulo="", n_cols=10, start_row=1):
    """Dibuja el bloque de cabecera corporativa en la hoja."""
    fecha_str = datetime.now().strftime("%d de %B de %Y, %H:%M")

    # ── Fila 1: Banda de color oscuro con emoji + empresa
    ws.merge_cells(
        start_row=start_row, start_column=1,
        end_row=start_row, end_column=n_cols
    )
    c = ws.cell(row=start_row, column=1)
    c.value = "💊  COOPIDROGAS — COOPERATIVA NACIONAL DE DROGUISTAS DETALLISTAS"
    c.font = _font(bold=True, size=12, color=C_WHITE, name="Calibri")
    c.fill = _fill(C_NAVY)
    c.alignment = _align("center")
    ws.row_dimensions[start_row].height = 28

    # ── Fila 2: Título del reporte
    ws.merge_cells(
        start_row=start_row + 1, start_column=1,
        end_row=start_row + 1, end_column=n_cols
    )
    c2 = ws.cell(row=start_row + 1, column=1)
    c2.value = titulo.upper()
    c2.font = _font(bold=True, size=18, color=C_BRAND, name="Calibri")
    c2.fill = _fill(C_BRAND_LIGHT)
    c2.alignment = _align("center")
    ws.row_dimensions[start_row + 1].height = 38

    # ── Fila 3: Subtítulo + fecha
    ws.merge_cells(
        start_row=start_row + 2, start_column=1,
        end_row=start_row + 2, end_column=n_cols
    )
    c3 = ws.cell(row=start_row + 2, column=1)
    c3.value = (subtitulo + "   |   " if subtitulo else "") + f"Generado el {fecha_str}"
    c3.font = _font(size=9, color=C_SLATE, italic=True)
    c3.fill = _fill(C_SLATE_LIGHT)
    c3.alignment = _align("center")
    ws.row_dimensions[start_row + 2].height = 18

    # ── Fila 4: Separador vacío
    ws.merge_cells(
        start_row=start_row + 3, start_column=1,
        end_row=start_row + 3, end_column=n_cols
    )
    ws.row_dimensions[start_row + 3].height = 6

    return start_row + 4  # Primera fila disponible después de la cabecera


def _fila_encabezado(ws, fila, columnas, color_bg=C_BRAND, color_fg=C_WHITE,
                     altura=22):
    """Escribe encabezados de tabla con estilo."""
    for col_idx, texto in enumerate(columnas, 1):
        c = ws.cell(row=fila, column=col_idx, value=texto)
        c.font = _font(bold=True, size=9, color=color_fg)
        c.fill = _fill(color_bg)
        c.alignment = _align("center")
        c.border = _border("thin", color_bg)
    ws.row_dimensions[fila].height = altura


def _fila_datos(ws, fila, valores, alterno=False, altura=17,
                color_par=C_SLATE_LIGHT, color_impar=C_WHITE):
    """Escribe una fila de datos con estilos alternos."""
    bg = color_par if alterno else color_impar
    for col_idx, val in enumerate(valores, 1):
        c = ws.cell(row=fila, column=col_idx, value=val)
        c.font = _font(size=9)
        c.fill = _fill(bg)
        c.alignment = _align("left", wrap=False)
        c.border = _border("thin", C_BORDER)
    ws.row_dimensions[fila].height = altura


def _fila_total(ws, fila, n_cols, label="TOTALES", valores_dict=None):
    """Escribe una fila de totales/resumen al final de la tabla."""
    for col in range(1, n_cols + 1):
        c = ws.cell(row=fila, column=col)
        c.fill = _fill(C_BRAND_LIGHT)
        c.font = _font(bold=True, size=9, color=C_BRAND)
        c.border = _border("medium", C_BRAND)
        c.alignment = _align("center")
    ws.cell(row=fila, column=1).value = label
    ws.cell(row=fila, column=1).alignment = _align("left")
    if valores_dict:
        for col_idx, val in valores_dict.items():
            ws.cell(row=fila, column=col_idx).value = val
    ws.row_dimensions[fila].height = 20


def _badge_cell(ws, fila, col, texto, color_fg, color_bg):
    """Aplica estilo de badge/etiqueta a una celda."""
    c = ws.cell(row=fila, column=col, value=texto)
    c.font = _font(bold=True, size=8, color=color_fg)
    c.fill = _fill(color_bg)
    c.alignment = _align("center")
    c.border = _border("thin", color_fg)


def _hoja_info(wb):
    """Agrega hoja de información del sistema al workbook."""
    ws = wb.create_sheet("ℹ️ Información")
    ws.sheet_view.showGridLines = False

    # Header
    ws.merge_cells("A1:D1")
    c = ws.cell(row=1, column=1, value="💊  COOPIDROGAS — Información del Sistema")
    c.font = _font(bold=True, size=14, color=C_WHITE)
    c.fill = _fill(C_NAVY)
    c.alignment = _align("center")
    ws.row_dimensions[1].height = 30

    info_rows = [
        ("Sistema",        "Coopidrogas — Control de Selladas"),
        ("Versión",        "v2.0.0"),
        ("Módulo",         "Exportación de Reportes"),
        ("Fecha exportación", datetime.now().strftime("%d/%m/%Y %H:%M:%S")),
        ("Entorno",        "Producción"),
        ("Desarrollado por", "Nelson Lopez — Ingeniero de Sistemas"),
        ("Empresa",        "Cooperativa Nacional de Droguistas Detallistas"),
        ("Ciudad",         "Bogotá D.C., Colombia"),
        ("Año",            "2026"),
    ]

    for i, (lbl, val) in enumerate(info_rows, 3):
        ws.cell(row=i, column=1, value=lbl).font = _font(bold=True, size=10, color=C_BRAND)
        ws.cell(row=i, column=1).fill = _fill(C_BRAND_LIGHT)
        ws.cell(row=i, column=1).alignment = _align("right")
        ws.cell(row=i, column=2, value=val).font = _font(size=10)
        ws.cell(row=i, column=2).alignment = _align("left")
        ws.row_dimensions[i].height = 18

    ws.column_dimensions["A"].width = 25
    ws.column_dimensions["B"].width = 50

    # Nota de pie
    ws.merge_cells("A13:D13")
    nota = ws.cell(row=13, column=1,
                   value="Este archivo fue generado automáticamente. No modificar manualmente.")
    nota.font = _font(size=8, color=C_SLATE, italic=True)
    nota.alignment = _align("center")


# ═══════════════════════════════════════════════════════════════════
#  1. EXPORTAR RUTAS — XLSX
# ═══════════════════════════════════════════════════════════════════

def exportar_rutas_xlsx(rutas, turnos, usuarios):
    """
    Exporta todas las rutas a XLSX profesional con 3 hojas:
      · Resumen ejecutivo  · Por turno  · Información
    """
    wb = Workbook()

    # ── HOJA 1: Resumen ejecutivo ─────────────────────────────────
    ws = wb.active
    ws.title = "📊 Rutas"
    ws.sheet_view.showGridLines = False
    ws.freeze_panes = "A6"

    COLS = [
        "ID Ruta", "Droguería", "Ciudad", "Planilla", "Operario",
        "Turno", "Estado", "Escaneos", "Total Sell.", "Progreso %",
        "Prods OK", "Total Prods", "Errores", "Inicio", "Fin",
        "Duración", "Fecha Creación",
    ]
    N = len(COLS)

    data_row = _cabecera(ws, "Reporte de Rutas y Entregas",
                         "Detalle operativo de todas las rutas activas", N)
    _fila_encabezado(ws, data_row, COLS, color_bg=C_BRAND)

    estado_badges = {
        "finalizada":  (C_GREEN,  C_GREEN_BG),
        "en_proceso":  (C_BLUE,   C_BLUE_BG),
        "pendiente":   (C_AMBER,  C_AMBER_BG),
    }

    tot_esc = tot_err = tot_fin = 0

    for i, (rid, r) in enumerate(sorted(rutas.items())):
        fila = data_row + 1 + i
        prods     = r.get("productos", [])
        prods_ok  = sum(1 for p in prods if p.get("actual", 0) >= p.get("total", 1))
        sell_act  = r.get("selladas_actual", 0)
        sell_tot  = r.get("selladas_total", 0)
        pct       = round((sell_act / sell_tot) * 100, 1) if sell_tot > 0 else 0
        errores   = r.get("errores", 0)
        estado    = r.get("estado", "pendiente")

        u_obj        = next((u for u in usuarios if u["username"] == r.get("usuario", "")), {})
        turno_id     = u_obj.get("turno", "")
        turno_nombre = turnos.get(turno_id, {}).get("nombre", "–") if turno_id else "–"

        alterno = (i % 2 == 1)
        _fila_datos(ws, fila, [
            rid, r.get("drogeria", ""), r.get("ciudad", ""),
            r.get("planilla", ""), r.get("usuario", "–"),
            turno_nombre, estado,
            sell_act, sell_tot, pct,
            prods_ok, len(prods), errores,
            r.get("inicio", "–"), r.get("fin", "–"),
            r.get("duracion", "–"), r.get("fecha_creacion", "–"),
        ], alterno=alterno)

        # Badge estado
        fg, bg = estado_badges.get(estado, (C_SLATE, C_SLATE_LIGHT))
        _badge_cell(ws, fila, 7,
                    {"finalizada": "✅ Finalizada",
                     "en_proceso": "🔵 En proceso",
                     "pendiente":  "⏳ Pendiente"}.get(estado, estado),
                    fg, bg)

        # Progreso coloreado
        pct_cell = ws.cell(row=fila, column=10)
        if pct >= 100:
            pct_cell.font = _font(bold=True, size=9, color=C_GREEN)
        elif pct >= 50:
            pct_cell.font = _font(bold=True, size=9, color=C_AMBER)
        else:
            pct_cell.font = _font(bold=True, size=9, color=C_RED)
        pct_cell.number_format = '0.0"%"'

        # Errores coloreados
        if errores > 0:
            e_cell = ws.cell(row=fila, column=13)
            e_cell.font = _font(bold=True, size=9, color=C_RED)

        tot_esc += sell_act
        tot_err += errores
        if estado == "finalizada":
            tot_fin += 1

    # Fila de totales
    total_fila = data_row + 1 + len(rutas)
    _fila_total(ws, total_fila, N, "📊 TOTALES", {
        8:  tot_esc,
        13: tot_err,
    })
    # Finalizadas en columna Estado
    ws.cell(row=total_fila, column=7, value=f"{tot_fin} finalizadas").font = _font(bold=True, size=9, color=C_GREEN)

    # Anchos fijos por columna
    ancho_map = {1:8, 2:28, 3:14, 4:10, 5:12, 6:12, 7:16,
                 8:10, 9:10, 10:11, 11:10, 12:10, 13:9,
                 14:10, 15:10, 16:12, 17:14}
    for col_idx, ancho in ancho_map.items():
        ws.column_dimensions[get_column_letter(col_idx)].width = ancho

    # ── HOJA 2: Por turno ─────────────────────────────────────────
    ws2 = wb.create_sheet("⏱️ Por Turno")
    ws2.sheet_view.showGridLines = False

    COLS2 = [
        "Turno", "Color ID", "Operarios", "Rutas Asignadas",
        "Total Escaneos", "Rutas Finalizadas", "Rutas Pendientes",
        "En Proceso", "Total Errores", "Eficiencia %", "Cumplimiento %",
    ]
    N2 = len(COLS2)
    dr2 = _cabecera(ws2, "Comparativa por Turnos de Trabajo",
                    "Henry · Germán · Jhonny", N2)
    _fila_encabezado(ws2, dr2, COLS2, color_bg=C_NAVY)

    for i, (tid, tinfo) in enumerate(turnos.items()):
        fila = dr2 + 1 + i
        usuarios_t   = [u for u in usuarios if u.get("turno") == tid]
        usernames_t  = {u["username"] for u in usuarios_t}
        rutas_t      = {rid: r for rid, r in rutas.items() if r.get("usuario") in usernames_t}
        esc          = sum(r.get("selladas_actual", 0) for r in rutas_t.values())
        err          = sum(r.get("errores", 0)         for r in rutas_t.values())
        fin          = sum(1 for r in rutas_t.values() if r.get("estado") == "finalizada")
        pen          = sum(1 for r in rutas_t.values() if r.get("estado") == "pendiente")
        proc         = sum(1 for r in rutas_t.values() if r.get("estado") == "en_proceso")
        sell_tot     = sum(r.get("selladas_total", 0) for r in rutas_t.values())
        efic         = round((1 - err / max(esc, 1)) * 100, 1)
        cumpl        = round((esc / max(sell_tot, 1)) * 100, 1)

        _fila_datos(ws2, fila, [
            tinfo.get("nombre", tid), tid.upper(),
            len(usuarios_t), len(rutas_t),
            esc, fin, pen, proc, err, efic, cumpl,
        ], alterno=(i % 2 == 1), altura=22)

        # Color del turno en col 1
        tc = TURNO_COLORS.get(tid, {"fg": C_SLATE, "bg": C_SLATE_LIGHT})
        ws2.cell(row=fila, column=1).font  = _font(bold=True, size=11, color=tc["fg"])
        ws2.cell(row=fila, column=1).fill  = _fill(tc["bg"])

        # Eficiencia coloreada
        ef_c = ws2.cell(row=fila, column=10)
        ef_c.font = _font(bold=True, size=10,
                          color=C_GREEN if efic >= 95 else C_AMBER if efic >= 80 else C_RED)

        # Barra visual de cumplimiento (texto)
        bloques = int(cumpl / 10)
        ws2.cell(row=fila, column=11).value = f"{'█' * bloques}{'░' * (10 - bloques)}  {cumpl}%"
        ws2.cell(row=fila, column=11).font  = _font(bold=True, size=9, color=C_GREEN if cumpl >= 90 else C_AMBER)

    for col_idx, ancho in enumerate([18, 10, 12, 16, 16, 18, 16, 12, 14, 13, 22], 1):
        ws2.column_dimensions[get_column_letter(col_idx)].width = ancho

    _hoja_info(wb)

    buf = io.BytesIO()
    wb.save(buf)
    buf.seek(0)
    return buf


# ═══════════════════════════════════════════════════════════════════
#  2. EXPORTAR OPERARIOS — XLSX
# ═══════════════════════════════════════════════════════════════════

def exportar_operarios_xlsx(rep_operarios, turnos):
    """
    Ranking completo de operarios con desempeño individual.
    """
    wb = Workbook()
    ws = wb.active
    ws.title = "👷 Ranking Operarios"
    ws.sheet_view.showGridLines = False
    ws.freeze_panes = "A6"

    COLS = [
        "#", "Usuario", "Nombre Completo", "Turno", "Cargo",
        "Ruta Asignada", "Escaneos", "Total Esperado",
        "Errores", "Novedades", "Eficiencia %", "Cumplimiento %", "Estado",
    ]
    N = len(COLS)
    dr = _cabecera(ws, "Ranking de Operarios por Desempeño",
                   "Ordenado de mayor a menor productividad", N)
    _fila_encabezado(ws, dr, COLS, color_bg=C_VIOLET, color_fg=C_WHITE)

    MEDALLAS = {0: "🥇", 1: "🥈", 2: "🥉"}

    for i, op in enumerate(rep_operarios):
        fila = dr + 1 + i
        turno_nombre = turnos.get(op.get("turno", ""), {}).get("nombre", "–")
        tc = TURNO_COLORS.get(op.get("turno", ""), {"fg": C_SLATE, "bg": C_SLATE_LIGHT})

        _fila_datos(ws, fila, [
            MEDALLAS.get(i, str(i + 1)),
            op["username"],
            op.get("nombre", op["username"]),
            turno_nombre,
            op.get("cargo", "Operario"),
            op.get("ruta", "–"),
            op.get("escaneos", 0),
            0,  # sell_tot – relleno abajo
            op.get("errores", 0),
            op.get("novedades", 0),
            op.get("eficiencia", 0),
            op.get("cumplimiento", 0),
            op.get("estado", "–"),
        ], alterno=(i % 2 == 1))

        # Medalla con fondo
        num_c = ws.cell(row=fila, column=1)
        num_c.font     = _font(bold=True, size=13)
        num_c.alignment = _align("center")

        # Turno badge
        tc_c = ws.cell(row=fila, column=4)
        tc_c.font = _font(bold=True, size=9, color=tc["fg"])
        tc_c.fill = _fill(tc["bg"])
        tc_c.alignment = _align("center")

        # Eficiencia
        efic = op.get("eficiencia", 0)
        ef_c = ws.cell(row=fila, column=11)
        ef_c.font = _font(bold=True, size=9,
                          color=C_GREEN if efic >= 95 else C_AMBER if efic >= 80 else C_RED)

        # Cumplimiento barra
        cumpl = op.get("cumplimiento", 0)
        bloques = int(cumpl / 10)
        cm_c = ws.cell(row=fila, column=12)
        cm_c.value = f"{'█' * bloques}{'░' * (10 - bloques)}  {cumpl}%"
        cm_c.font  = _font(bold=True, size=9,
                           color=C_GREEN if cumpl >= 90 else C_AMBER if cumpl >= 60 else C_RED)

        # Estado badge
        est = op.get("estado", "–")
        fg2, bg2 = {
            "finalizada":  (C_GREEN,  C_GREEN_BG),
            "en_proceso":  (C_BLUE,   C_BLUE_BG),
            "pendiente":   (C_AMBER,  C_AMBER_BG),
            "sin ruta":    (C_SLATE,  C_SLATE_LIGHT),
        }.get(est, (C_SLATE, C_SLATE_LIGHT))
        _badge_cell(ws, fila, 13,
                    {"finalizada": "✅ Finalizada",
                     "en_proceso": "🔵 En proceso",
                     "pendiente":  "⏳ Pendiente",
                     "sin ruta":   "— Sin ruta"}.get(est, est),
                    fg2, bg2)

        # Errores coloreados
        if op.get("errores", 0) > 0:
            ws.cell(row=fila, column=9).font = _font(bold=True, size=9, color=C_RED)

    # Anchos
    for col_idx, ancho in enumerate([5, 14, 26, 12, 18, 12, 10, 12, 9, 11, 13, 22, 16], 1):
        ws.column_dimensions[get_column_letter(col_idx)].width = ancho

    # ── Hoja resumen turno ────────────────────────────────────────
    ws2 = wb.create_sheet("📊 Resumen por Turno")
    ws2.sheet_view.showGridLines = False
    COLS2 = ["Turno", "N° Operarios", "Total Escaneos", "Total Errores",
             "Eficiencia Prom.", "Cumplimiento Prom."]
    dr2 = _cabecera(ws2, "Resumen Agrupado por Turno", "", len(COLS2))
    _fila_encabezado(ws2, dr2, COLS2, color_bg=C_NAVY)

    turnos_ids = list(turnos.keys())
    for i, tid in enumerate(turnos_ids):
        fila = dr2 + 1 + i
        ops_t = [op for op in rep_operarios if op.get("turno") == tid]
        if not ops_t:
            _fila_datos(ws2, fila, [turnos.get(tid, {}).get("nombre", tid), 0, 0, 0, "–", "–"])
            continue
        esc_t  = sum(op.get("escaneos", 0) for op in ops_t)
        err_t  = sum(op.get("errores", 0)  for op in ops_t)
        efic_t = round(sum(op.get("eficiencia", 0) for op in ops_t) / len(ops_t), 1)
        cumpl_t = round(sum(op.get("cumplimiento", 0) for op in ops_t) / len(ops_t), 1)

        _fila_datos(ws2, fila, [
            turnos.get(tid, {}).get("nombre", tid),
            len(ops_t), esc_t, err_t,
            f"{efic_t}%", f"{cumpl_t}%",
        ], alterno=(i % 2 == 1), altura=22)

        tc = TURNO_COLORS.get(tid, {"fg": C_SLATE, "bg": C_SLATE_LIGHT})
        ws2.cell(row=fila, column=1).font = _font(bold=True, size=11, color=tc["fg"])
        ws2.cell(row=fila, column=1).fill = _fill(tc["bg"])

    for col_idx, ancho in enumerate([18, 14, 16, 14, 18, 20], 1):
        ws2.column_dimensions[get_column_letter(col_idx)].width = ancho

    _hoja_info(wb)
    buf = io.BytesIO()
    wb.save(buf)
    buf.seek(0)
    return buf


# ═══════════════════════════════════════════════════════════════════
#  3. EXPORTAR NOVEDADES — XLSX
# ═══════════════════════════════════════════════════════════════════

def exportar_novedades_xlsx(solicitudes):
    """
    Historial completo de novedades e incidencias con colores por estado.
    """
    wb = Workbook()
    ws = wb.active
    ws.title = "📋 Novedades"
    ws.sheet_view.showGridLines = False
    ws.freeze_panes = "A6"

    COLS = [
        "ID", "Fecha", "Hora", "Ruta", "Operario",
        "Tipo de Novedad", "Acción Sugerida", "Observación",
        "Estado", "Nota Administrador", "Resuelto por", "Fecha Resolución",
    ]
    N = len(COLS)
    dr = _cabecera(ws, "Reporte de Novedades e Incidencias",
                   "Historial completo de incidencias reportadas por operarios", N)
    _fila_encabezado(ws, dr, COLS, color_bg=C_VIOLET)

    TIPO_LABELS = {
        "no_encontrado": "🔍 No encontrado",
        "dano":          "⚠️ Producto dañado",
        "faltante":      "📦 Faltante en bodega",
        "otro":          "📝 Otro",
    }
    ESTADO_STYLE = {
        "pendiente":  ("⏳ Pendiente",  C_AMBER,  C_AMBER_BG),
        "aprobada":   ("✅ Aprobada",   C_GREEN,  C_GREEN_BG),
        "rechazada":  ("❌ Rechazada",  C_RED,    C_RED_BG),
    }

    for i, s in enumerate(reversed(solicitudes)):
        fila = dr + 1 + i
        estado = s.get("estado", "pendiente")
        est_txt, est_fg, est_bg = ESTADO_STYLE.get(estado, (estado, C_SLATE, C_SLATE_LIGHT))

        _fila_datos(ws, fila, [
            s.get("id", ""),
            s.get("fecha", ""),
            s.get("hora", ""),
            s.get("ruta_id", ""),
            s.get("usuario", ""),
            TIPO_LABELS.get(s.get("tipo", ""), s.get("tipo", "")),
            s.get("accion", "–"),
            s.get("observacion", ""),
            est_txt,
            s.get("admin_nota", "–") or "–",
            s.get("admin_usuario", "–") or "–",
            s.get("fecha_resolucion", "–") or "–",
        ], alterno=(i % 2 == 1))

        # Badge estado
        _badge_cell(ws, fila, 9, est_txt, est_fg, est_bg)

        # Observación con wrap
        obs_c = ws.cell(row=fila, column=8)
        obs_c.alignment = _align("left", wrap=True)
        ws.row_dimensions[fila].height = 30

    # Anchos
    for col_idx, ancho in enumerate([8, 12, 8, 8, 12, 20, 20, 40, 15, 35, 14, 14], 1):
        ws.column_dimensions[get_column_letter(col_idx)].width = ancho

    # ── Hoja resumen de novedades ──────────────────────────────────
    ws2 = wb.create_sheet("📊 Resumen")
    ws2.sheet_view.showGridLines = False
    dr2 = _cabecera(ws2, "Resumen de Novedades", "", 4)

    resumen_data = [
        ("Total de novedades",  len(solicitudes),                                   C_SLATE,  C_SLATE_LIGHT),
        ("⏳ Pendientes",       sum(1 for s in solicitudes if s.get("estado") == "pendiente"),  C_AMBER,  C_AMBER_BG),
        ("✅ Aprobadas",        sum(1 for s in solicitudes if s.get("estado") == "aprobada"),   C_GREEN,  C_GREEN_BG),
        ("❌ Rechazadas",       sum(1 for s in solicitudes if s.get("estado") == "rechazada"),  C_RED,    C_RED_BG),
    ]
    for j, (lbl, val, fg, bg) in enumerate(resumen_data, dr2):
        ws2.merge_cells(start_row=j, start_column=1, end_row=j, end_column=2)
        c1 = ws2.cell(row=j, column=1, value=lbl)
        c1.font  = _font(bold=True, size=11, color=fg)
        c1.fill  = _fill(bg)
        c1.alignment = _align("left")
        c2 = ws2.cell(row=j, column=3, value=val)
        c2.font  = _font(bold=True, size=18, color=fg)
        c2.fill  = _fill(bg)
        c2.alignment = _align("center")
        ws2.row_dimensions[j].height = 30
        for col in range(1, 5):
            ws2.cell(row=j, column=col).border = _border("thin", C_BORDER)

    for col_idx, ancho in enumerate([20, 10, 10, 10], 1):
        ws2.column_dimensions[get_column_letter(col_idx)].width = ancho

    _hoja_info(wb)
    buf = io.BytesIO()
    wb.save(buf)
    buf.seek(0)
    return buf


# ═══════════════════════════════════════════════════════════════════
#  4. EXPORTAR HISTORIAL DE RUTA — XLSX
# ═══════════════════════════════════════════════════════════════════

def exportar_historial_ruta_xlsx(ruta_id, ruta_data):
    """
    Dos hojas: historial de escaneos + estado de productos.
    """
    wb = Workbook()

    # ── HOJA 1: Historial de escaneos ─────────────────────────────
    ws = wb.active
    ws.title = f"📦 Historial {ruta_id}"
    ws.sheet_view.showGridLines = False
    ws.freeze_panes = "A6"

    drogeria = ruta_data.get("drogeria", "")
    COLS = ["SELL-ID", "Hora", "Código Cubeta", "Producto",
            "Cantidad", "Resultado", "Mensaje"]
    N = len(COLS)
    dr = _cabecera(ws, f"Historial de Escaneos — Ruta {ruta_id}",
                   f"{drogeria}  ·  {ruta_data.get('ciudad', '')}  ·  Planilla {ruta_data.get('planilla', '')}", N)
    _fila_encabezado(ws, dr, COLS, color_bg=C_NAVY)

    historial = ruta_data.get("historial", [])
    for i, h in enumerate(historial):
        fila = dr + 1 + i
        es_error = h.get("error", False)
        _fila_datos(ws, fila, [
            h.get("sell_id", "–") or "–",
            h.get("hora", ""),
            h.get("cubeta", ""),
            h.get("producto", ""),
            h.get("cantidad", 0),
            "❌ Error" if es_error else "✅ OK",
            h.get("mensaje", ""),
        ], alterno=(i % 2 == 1))

        if es_error:
            for col in range(1, N + 1):
                c = ws.cell(row=fila, column=col)
                c.fill = _fill(C_RED_BG)
                c.font = _font(size=9, color=C_RED)
        else:
            res_c = ws.cell(row=fila, column=6)
            res_c.font  = _font(bold=True, size=9, color=C_GREEN)
            res_c.fill  = _fill(C_GREEN_BG)

    # Fila resumen al final
    final = dr + 1 + len(historial)
    total_ok  = sum(1 for h in historial if not h.get("error"))
    total_err = sum(1 for h in historial if h.get("error"))
    _fila_total(ws, final, N, "📊 RESUMEN", {
        5: f"{total_ok} OK / {total_err} errores",
    })

    for col_idx, ancho in enumerate([12, 10, 16, 28, 10, 12, 40], 1):
        ws.column_dimensions[get_column_letter(col_idx)].width = ancho

    # ── HOJA 2: Estado de productos ───────────────────────────────
    ws2 = wb.create_sheet(f"📊 Productos {ruta_id}")
    ws2.sheet_view.showGridLines = False
    ws2.freeze_panes = "A6"

    COLS2 = ["SELL-ID", "Cód.", "Producto", "Registrado",
             "Total Esperado", "Faltante", "Progreso %", "Estado"]
    N2 = len(COLS2)
    dr2 = _cabecera(ws2, f"Estado de Productos — Ruta {ruta_id}",
                    f"{drogeria}", N2)
    _fila_encabezado(ws2, dr2, COLS2, color_bg=C_BRAND)

    prods = ruta_data.get("productos", [])
    for i, p in enumerate(prods):
        fila = dr2 + 1 + i
        actual  = p.get("actual", 0)
        total   = p.get("total", 1)
        faltante = max(0, total - actual)
        pct = round((actual / total) * 100, 1) if total > 0 else 0
        estado = "✅ Completo" if actual >= total else ("🟡 Parcial" if actual > 0 else "⬜ Pendiente")

        _fila_datos(ws2, fila, [
            p.get("sell_id", ""), p.get("codigo", ""),
            p.get("nombre", ""), actual, total, faltante, pct, estado,
        ], alterno=(i % 2 == 1))

        # Color por estado
        fg3, bg3 = (
            (C_GREEN,  C_GREEN_BG)  if actual >= total else
            (C_AMBER,  C_AMBER_BG)  if actual > 0 else
            (C_SLATE,  C_SLATE_LIGHT)
        )
        _badge_cell(ws2, fila, 8, estado, fg3, bg3)
        pct_c = ws2.cell(row=fila, column=7)
        pct_c.font = _font(bold=True, size=9, color=fg3)

        if faltante > 0:
            ws2.cell(row=fila, column=6).font = _font(bold=True, size=9, color=C_RED)

    for col_idx, ancho in enumerate([12, 6, 30, 12, 14, 10, 12, 16], 1):
        ws2.column_dimensions[get_column_letter(col_idx)].width = ancho

    _hoja_info(wb)
    buf = io.BytesIO()
    wb.save(buf)
    buf.seek(0)
    return buf


# ═══════════════════════════════════════════════════════════════════
#  5. EXPORTAR DASHBOARD — XLSX
# ═══════════════════════════════════════════════════════════════════

def exportar_dashboard_xlsx(kpis, rep_turnos, rep_operarios, rutas, solicitudes, turnos):
    """
    Reporte ejecutivo completo: KPIs + Turnos + Ranking + Rutas + Novedades.
    """
    wb = Workbook()

    # ══ HOJA 1: KPIs EJECUTIVOS ══════════════════════════════════
    ws_kpi = wb.active
    ws_kpi.title = "🎯 KPIs Ejecutivos"
    ws_kpi.sheet_view.showGridLines = False

    dr = _cabecera(ws_kpi, "Dashboard Ejecutivo — KPIs Operativos",
                   "Indicadores clave de desempeño del sistema", 6)

    # Tarjetas de KPI en grid 3x2
    KPI_DATA = [
        ("⚡", "Escaneos Totales",       kpis.get("escaneos", 0),          C_AMBER,  C_AMBER_BG),
        ("✅", "Cumplimiento %",          f"{kpis.get('cumplimiento', 0)}%", C_GREEN,  C_GREEN_BG),
        ("🎯", "Eficiencia %",           f"{kpis.get('eficiencia', 0)}%",   C_BRAND,  C_BRAND_LIGHT),
        ("⚠️", "Errores Detectados",     kpis.get("errores", 0),            C_RED,    C_RED_BG),
        ("👷", "Operarios Activos",       kpis.get("operarios_activos", 0),  C_BLUE,   C_BLUE_BG),
        ("📋", "Novedades Pendientes",    kpis.get("novedades_pend", 0),     C_VIOLET, C_VIOLET_BG),
        ("🗺️", "Total de Rutas",         kpis.get("total", 0),              C_NAVY,   C_BRAND_LIGHT),
        ("🏁", "Rutas Finalizadas",       kpis.get("finalizadas", 0),        C_GREEN,  C_GREEN_BG),
        ("⏳", "Rutas Pendientes",        kpis.get("pendientes", 0),         C_AMBER,  C_AMBER_BG),
        ("🔄", "Rutas En Proceso",        kpis.get("en_proceso", 0),         C_BLUE,   C_BLUE_BG),
        ("📊", "Total Novedades",         kpis.get("total_novedades", 0),    C_VIOLET, C_VIOLET_BG),
        ("✅", "Novedades Resueltas",
         kpis.get("total_novedades", 0) - kpis.get("novedades_pend", 0),    C_GREEN,  C_GREEN_BG),
    ]

    # Encabezado tabla KPI
    _fila_encabezado(ws_kpi, dr, ["Icono", "Indicador", "Valor", "Icono", "Indicador", "Valor"],
                     color_bg=C_NAVY)

    # 2 columnas de KPIs
    for idx in range(0, len(KPI_DATA), 2):
        fila = dr + 1 + idx // 2
        for offset, kpi_idx in enumerate([idx, idx + 1]):
            if kpi_idx >= len(KPI_DATA):
                break
            ico, lbl, val, fg, bg = KPI_DATA[kpi_idx]
            col_base = 1 + offset * 3

            c_ico = ws_kpi.cell(row=fila, column=col_base, value=ico)
            c_ico.font = _font(size=16)
            c_ico.fill = _fill(bg)
            c_ico.alignment = _align("center")
            c_ico.border = _border("thin", C_BORDER)

            c_lbl = ws_kpi.cell(row=fila, column=col_base + 1, value=lbl)
            c_lbl.font = _font(bold=True, size=10, color=fg)
            c_lbl.fill = _fill(bg)
            c_lbl.alignment = _align("left")
            c_lbl.border = _border("thin", C_BORDER)

            c_val = ws_kpi.cell(row=fila, column=col_base + 2, value=val)
            c_val.font = _font(bold=True, size=18, color=fg)
            c_val.fill = _fill(bg)
            c_val.alignment = _align("center")
            c_val.border = _border("thin", C_BORDER)

        ws_kpi.row_dimensions[fila].height = 36

    for col_idx, ancho in enumerate([6, 28, 16, 6, 28, 16], 1):
        ws_kpi.column_dimensions[get_column_letter(col_idx)].width = ancho

    # ══ HOJA 2: TURNOS ══════════════════════════════════════════
    ws_t = wb.create_sheet("⏱️ Comparativa Turnos")
    ws_t.sheet_view.showGridLines = False

    COLS_T = [
        "Turno", "Operarios", "Rutas", "Escaneos",
        "Finalizadas", "Pendientes", "En Proceso",
        "Errores", "Eficiencia %", "Cumplimiento %", "Productividad",
    ]
    NT = len(COLS_T)
    drt = _cabecera(ws_t, "Comparativa de Turnos de Trabajo",
                    "Henry  ·  Germán  ·  Jhonny", NT)
    _fila_encabezado(ws_t, drt, COLS_T, color_bg=C_NAVY, altura=24)

    max_esc = max((t.get("escaneos", 1) for t in rep_turnos.values()), default=1)

    for i, (tid, t) in enumerate(rep_turnos.items()):
        fila = drt + 1 + i
        esc  = t.get("escaneos", 0)
        efic = t.get("eficiencia", 0)
        cumpl = t.get("cumplimiento", 0)
        bloques = int((esc / max_esc) * 10) if max_esc > 0 else 0
        prod_bar = "█" * bloques + "░" * (10 - bloques)

        _fila_datos(ws_t, fila, [
            t["info"].get("nombre", tid),
            t.get("operarios", 0),
            t.get("rutas", 0),
            esc,
            t.get("finalizadas", 0),
            t.get("pendientes", 0),
            t.get("en_proceso", 0),
            t.get("errores", 0),
            f"{efic}%",
            f"{cumpl}%",
            prod_bar,
        ], alterno=False, altura=28)

        tc = TURNO_COLORS.get(tid, {"fg": C_SLATE, "bg": C_SLATE_LIGHT})
        n_c = ws_t.cell(row=fila, column=1)
        n_c.font  = _font(bold=True, size=14, color=tc["fg"])
        n_c.fill  = _fill(tc["bg"])
        n_c.alignment = _align("center")

        ef_c = ws_t.cell(row=fila, column=9)
        ef_c.font = _font(bold=True, size=11,
                          color=C_GREEN if efic >= 95 else C_AMBER if efic >= 80 else C_RED)

        pr_c = ws_t.cell(row=fila, column=11)
        pr_c.font  = _font(bold=True, size=9, color=tc["fg"])
        pr_c.fill  = _fill(tc["bg"])

    for col_idx, ancho in enumerate([16, 12, 10, 14, 14, 14, 12, 10, 14, 14, 20], 1):
        ws_t.column_dimensions[get_column_letter(col_idx)].width = ancho

    # ══ HOJA 3: RANKING OPERARIOS ════════════════════════════════
    ws_op = wb.create_sheet("🏆 Ranking Operarios")
    ws_op.sheet_view.showGridLines = False
    ws_op.freeze_panes = "A6"

    COLS_OP = [
        "#", "Operario", "Nombre", "Turno",
        "Ruta", "Escaneos", "Errores",
        "Eficiencia %", "Cumplimiento %", "Estado",
    ]
    NOP = len(COLS_OP)
    drop = _cabecera(ws_op, "Ranking General de Operarios",
                     "Ordenado por volumen de escaneos", NOP)
    _fila_encabezado(ws_op, drop, COLS_OP, color_bg=C_VIOLET, altura=22)

    MEDALLAS = {0: "🥇", 1: "🥈", 2: "🥉"}
    for i, op in enumerate(rep_operarios):
        fila = drop + 1 + i
        tid   = op.get("turno", "")
        tc    = TURNO_COLORS.get(tid, {"fg": C_SLATE, "bg": C_SLATE_LIGHT})
        efic  = op.get("eficiencia", 0)
        cumpl = op.get("cumplimiento", 0)
        est   = op.get("estado", "–")

        _fila_datos(ws_op, fila, [
            MEDALLAS.get(i, str(i + 1)),
            op["username"],
            op.get("nombre", op["username"]),
            turnos.get(tid, {}).get("nombre", "–"),
            op.get("ruta", "–"),
            op.get("escaneos", 0),
            op.get("errores", 0),
            f"{efic}%",
            f"{cumpl}%",
            est,
        ], alterno=(i % 2 == 1))

        ws_op.cell(row=fila, column=1).font = _font(bold=True, size=13)
        ws_op.cell(row=fila, column=1).alignment = _align("center")

        tc_c = ws_op.cell(row=fila, column=4)
        tc_c.font = _font(bold=True, size=9, color=tc["fg"])
        tc_c.fill = _fill(tc["bg"])
        tc_c.alignment = _align("center")

        ef_c = ws_op.cell(row=fila, column=8)
        ef_c.font = _font(bold=True, size=9,
                          color=C_GREEN if efic >= 95 else C_AMBER if efic >= 80 else C_RED)

        fg2, bg2 = {
            "finalizada": (C_GREEN, C_GREEN_BG),
            "en_proceso": (C_BLUE,  C_BLUE_BG),
            "pendiente":  (C_AMBER, C_AMBER_BG),
        }.get(est, (C_SLATE, C_SLATE_LIGHT))
        _badge_cell(ws_op, fila, 10,
                    {"finalizada": "✅ Finalizada",
                     "en_proceso": "🔵 En proceso",
                     "pendiente":  "⏳ Pendiente"}.get(est, est),
                    fg2, bg2)

        if op.get("errores", 0) > 0:
            ws_op.cell(row=fila, column=7).font = _font(bold=True, size=9, color=C_RED)

    for col_idx, ancho in enumerate([5, 14, 26, 12, 10, 12, 9, 13, 14, 16], 1):
        ws_op.column_dimensions[get_column_letter(col_idx)].width = ancho

    # ══ HOJA 4: ESTADO RUTAS ════════════════════════════════════
    ws_r = wb.create_sheet("🗺️ Estado Rutas")
    ws_r.sheet_view.showGridLines = False
    ws_r.freeze_panes = "A6"

    COLS_R = [
        "Ruta", "Droguería", "Ciudad", "Operario", "Turno",
        "Estado", "Escaneos", "Total", "Progreso %",
        "Errores", "Inicio", "Fin", "Duración",
    ]
    NR = len(COLS_R)
    drr = _cabecera(ws_r, "Estado de Rutas en Tiempo Real",
                    "Progreso y métricas de cada ruta activa", NR)
    _fila_encabezado(ws_r, drr, COLS_R, color_bg=C_BLUE)

    for i, (rid, r) in enumerate(sorted(rutas.items())):
        fila = drr + 1 + i
        sell_act = r.get("selladas_actual", 0)
        sell_tot = r.get("selladas_total", 0)
        pct = round((sell_act / sell_tot) * 100, 1) if sell_tot > 0 else 0
        est = r.get("estado", "pendiente")
        u_obj = next((u for u in [] if False), {})  # filled by caller context
        tid = ""

        _fila_datos(ws_r, fila, [
            rid, r.get("drogeria", ""), r.get("ciudad", ""),
            r.get("usuario", "–"), "–",
            est, sell_act, sell_tot, pct,
            r.get("errores", 0),
            r.get("inicio", "–") or "–",
            r.get("fin", "–") or "–",
            r.get("duracion", "–") or "–",
        ], alterno=(i % 2 == 1))

        fg_e, bg_e = {
            "finalizada": (C_GREEN, C_GREEN_BG),
            "en_proceso": (C_BLUE,  C_BLUE_BG),
            "pendiente":  (C_AMBER, C_AMBER_BG),
        }.get(est, (C_SLATE, C_SLATE_LIGHT))
        _badge_cell(ws_r, fila, 6,
                    {"finalizada": "✅ Finalizada",
                     "en_proceso": "🔵 En proceso",
                     "pendiente":  "⏳ Pendiente"}.get(est, est),
                    fg_e, bg_e)

        pct_c = ws_r.cell(row=fila, column=9)
        pct_c.font = _font(bold=True, size=9,
                           color=C_GREEN if pct >= 100 else C_AMBER if pct >= 50 else C_RED)

    for col_idx, ancho in enumerate([8, 28, 14, 12, 12, 16, 11, 11, 12, 9, 10, 10, 12], 1):
        ws_r.column_dimensions[get_column_letter(col_idx)].width = ancho

    # ══ HOJA 5: NOVEDADES ════════════════════════════════════════
    ws_n = wb.create_sheet("📋 Novedades")
    ws_n.sheet_view.showGridLines = False

    COLS_N = ["ID", "Fecha", "Hora", "Ruta", "Operario",
              "Tipo", "Estado", "Observación", "Nota Admin"]
    NN = len(COLS_N)
    drn = _cabecera(ws_n, "Historial de Novedades",
                    "Incidencias reportadas por operarios", NN)
    _fila_encabezado(ws_n, drn, COLS_N, color_bg=C_VIOLET)

    TIPO_L = {
        "no_encontrado": "🔍 No encontrado",
        "dano":          "⚠️ Dañado",
        "faltante":      "📦 Faltante",
        "otro":          "📝 Otro",
    }
    EST_S = {
        "pendiente":  ("⏳ Pendiente", C_AMBER, C_AMBER_BG),
        "aprobada":   ("✅ Aprobada",  C_GREEN, C_GREEN_BG),
        "rechazada":  ("❌ Rechazada", C_RED,   C_RED_BG),
    }
    for i, s in enumerate(reversed(solicitudes)):
        fila = drn + 1 + i
        est = s.get("estado", "pendiente")
        et, ef, eb = EST_S.get(est, (est, C_SLATE, C_SLATE_LIGHT))

        _fila_datos(ws_n, fila, [
            s.get("id", ""), s.get("fecha", ""), s.get("hora", ""),
            s.get("ruta_id", ""), s.get("usuario", ""),
            TIPO_L.get(s.get("tipo", ""), s.get("tipo", "")),
            et, s.get("observacion", ""), s.get("admin_nota", "–") or "–",
        ], alterno=(i % 2 == 1))

        _badge_cell(ws_n, fila, 7, et, ef, eb)
        ws_n.cell(row=fila, column=8).alignment = _align("left", wrap=True)
        ws_n.row_dimensions[fila].height = 24

    for col_idx, ancho in enumerate([8, 12, 8, 8, 12, 18, 15, 40, 35], 1):
        ws_n.column_dimensions[get_column_letter(col_idx)].width = ancho

    _hoja_info(wb)
    buf = io.BytesIO()
    wb.save(buf)
    buf.seek(0)
    return buf


# ═══════════════════════════════════════════════════════════════════
#  6. EXPORTAR AUDITORÍA — XLSX
# ═══════════════════════════════════════════════════════════════════

def exportar_auditoria_xlsx(auditoria):
    """Bitácora completa de auditoría del sistema."""
    wb = Workbook()
    ws = wb.active
    ws.title = "🔍 Bitácora"
    ws.sheet_view.showGridLines = False
    ws.freeze_panes = "A6"

    COLS = ["ID", "Fecha", "Hora", "Usuario", "Rol",
            "Turno", "Acción", "Detalle", "Nivel", "IP"]
    N = len(COLS)
    dr = _cabecera(ws, "Bitácora de Auditoría del Sistema",
                   "Registro completo de actividad y accesos", N)
    _fila_encabezado(ws, dr, COLS, color_bg=C_NAVY)

    NIVEL_STYLE = {
        "info":    ("ℹ️ Info",    C_BLUE,   C_BLUE_BG),
        "warning": ("⚠️ Warning", C_AMBER,  C_AMBER_BG),
        "error":   ("❌ Error",   C_RED,    C_RED_BG),
    }

    for i, a in enumerate(reversed(auditoria)):
        fila = dr + 1 + i
        nivel = a.get("nivel", "info")
        nt, nf, nb = NIVEL_STYLE.get(nivel, (nivel, C_SLATE, C_SLATE_LIGHT))

        _fila_datos(ws, fila, [
            a.get("id", ""),
            a.get("fecha", ""),
            a.get("hora", ""),
            a.get("usuario", ""),
            a.get("rol", ""),
            a.get("turno", "–") or "–",
            a.get("accion", ""),
            a.get("detalle", ""),
            nt,
            a.get("ip", ""),
        ], alterno=(i % 2 == 1))

        _badge_cell(ws, fila, 9, nt, nf, nb)

        # Rol badge
        rol = a.get("rol", "")
        rf, rb = (C_AMBER, C_AMBER_BG) if rol == "admin" else (C_BLUE, C_BLUE_BG)
        ws.cell(row=fila, column=5).font = _font(bold=True, size=9, color=rf)
        ws.cell(row=fila, column=5).fill = _fill(rb)

    for col_idx, ancho in enumerate([8, 12, 10, 14, 10, 10, 22, 40, 13, 14], 1):
        ws.column_dimensions[get_column_letter(col_idx)].width = ancho

    _hoja_info(wb)
    buf = io.BytesIO()
    wb.save(buf)
    buf.seek(0)
    return buf


# ═══════════════════════════════════════════════════════════════════
#  7. EXPORTAR DASHBOARD — PDF PROFESIONAL
# ═══════════════════════════════════════════════════════════════════

def exportar_dashboard_pdf(kpis, rep_turnos, rep_operarios, rutas, solicitudes):
    """
    Genera un PDF ejecutivo completo del dashboard en formato apaisado.
    Diseño: portada + KPIs + turnos + ranking + rutas + footer.
    """
    from reportlab.platypus import (
        SimpleDocTemplate, Paragraph, Spacer, Table, TableStyle,
        HRFlowable, PageBreak, KeepTogether,
    )
    from reportlab.lib.pagesizes import landscape, A4
    from reportlab.lib.styles import getSampleStyleSheet, ParagraphStyle
    from reportlab.lib.units import cm, mm
    from reportlab.lib import colors
    from reportlab.lib.enums import TA_CENTER, TA_LEFT, TA_RIGHT

    buf = io.BytesIO()
    PAGE = landscape(A4)
    MW   = PAGE[0] - 2 * cm   # Margen ancho útil

    doc = SimpleDocTemplate(
        buf,
        pagesize=PAGE,
        rightMargin=1.5 * cm, leftMargin=1.5 * cm,
        topMargin=1.8 * cm,   bottomMargin=1.5 * cm,
        title="Coopidrogas — Dashboard Ejecutivo",
        author="Nelson Lopez",
        subject="Reporte operativo de selladas",
    )

    # ── Paleta reportlab ──────────────────────────────────────────
    RL_NAVY    = colors.HexColor("#0F172A")
    RL_BRAND   = colors.HexColor("#4F46E5")
    RL_BRAND_L = colors.HexColor("#EEF2FF")
    RL_AMBER   = colors.HexColor("#D97706")
    RL_AMBER_L = colors.HexColor("#FEF3C7")
    RL_GREEN   = colors.HexColor("#059669")
    RL_GREEN_L = colors.HexColor("#D1FAE5")
    RL_RED     = colors.HexColor("#DC2626")
    RL_RED_L   = colors.HexColor("#FEE2E2")
    RL_BLUE    = colors.HexColor("#2563EB")
    RL_BLUE_L  = colors.HexColor("#DBEAFE")
    RL_VIOLET  = colors.HexColor("#7C3AED")
    RL_VIOLET_L= colors.HexColor("#EDE9FE")
    RL_SLATE   = colors.HexColor("#475569")
    RL_SLATE_L = colors.HexColor("#F1F5F9")
    RL_BORDER  = colors.HexColor("#CBD5E1")
    RL_WHITE   = colors.white

    TURNO_RL = {
        "henry":  (RL_AMBER,  RL_AMBER_L),
        "german": (RL_BLUE,   RL_BLUE_L),
        "jhonny": (RL_GREEN,  RL_GREEN_L),
    }

    # ── Estilos de párrafo ────────────────────────────────────────
    def _p(text, fs=9, bold=False, color=None, align=TA_LEFT, italic=False, leading=None):
        from reportlab.lib.styles import ParagraphStyle
        s = ParagraphStyle(
            "custom",
            fontName=("Helvetica-Bold" if bold else "Helvetica-Oblique" if italic else "Helvetica"),
            fontSize=fs,
            textColor=color or RL_SLATE,
            alignment=align,
            leading=leading or (fs * 1.35),
            spaceAfter=0,
        )
        return Paragraph(str(text), s)

    def _h(color=RL_BORDER, width="100%", thickness=0.5):
        return HRFlowable(width=width, thickness=thickness, color=color, spaceAfter=4)

    # ── Table style helpers ───────────────────────────────────────
    def _ts_header(bg, fg=colors.white, fontsize=8):
        return [
            ("BACKGROUND",    (0, 0), (-1, 0), bg),
            ("TEXTCOLOR",     (0, 0), (-1, 0), fg),
            ("FONTNAME",      (0, 0), (-1, 0), "Helvetica-Bold"),
            ("FONTSIZE",      (0, 0), (-1, 0), fontsize),
            ("ALIGN",         (0, 0), (-1, 0), "CENTER"),
            ("BOTTOMPADDING", (0, 0), (-1, 0), 6),
            ("TOPPADDING",    (0, 0), (-1, 0), 6),
        ]

    def _ts_body(alt_bg=RL_SLATE_L):
        return [
            ("ROWBACKGROUNDS", (0, 1), (-1, -1), [colors.white, alt_bg]),
            ("FONTNAME",       (0, 1), (-1, -1), "Helvetica"),
            ("FONTSIZE",       (0, 1), (-1, -1), 8),
            ("ALIGN",          (0, 1), (-1, -1), "CENTER"),
            ("ALIGN",          (0, 1), (1, -1),  "LEFT"),
            ("TOPPADDING",     (0, 1), (-1, -1), 4),
            ("BOTTOMPADDING",  (0, 1), (-1, -1), 4),
        ]

    def _ts_grid(color=RL_BORDER, lw=0.4):
        return [("GRID", (0, 0), (-1, -1), lw, color)]

    def _ts_roundcorners():
        return [
            ("ROWBACKGROUNDS", (0, 0), (-1, 0), [RL_NAVY]),
            ("ROUNDEDCORNERS", [4, 4, 4, 4]),
        ]

    def _make_ts(*groups):
        style = []
        for g in groups:
            style.extend(g)
        return TableStyle(style)

    def _section_title(text, color=RL_BRAND, icon=""):
        return [
            Spacer(1, 0.3 * cm),
            _h(color, thickness=2),
            _p(f"{icon}  {text}" if icon else text, fs=12, bold=True, color=color),
            _h(color, thickness=0.5),
            Spacer(1, 0.15 * cm),
        ]

    # ── Numeración de páginas ─────────────────────────────────────
    fecha_gen = datetime.now().strftime("%d/%m/%Y %H:%M")

    def on_page(canvas, doc_obj):
        canvas.saveState()
        # Header line
        canvas.setStrokeColor(RL_BRAND)
        canvas.setLineWidth(2)
        canvas.line(1.5 * cm, PAGE[1] - 1.2 * cm,
                    PAGE[0] - 1.5 * cm, PAGE[1] - 1.2 * cm)
        # Header text
        canvas.setFont("Helvetica-Bold", 8)
        canvas.setFillColor(RL_NAVY)
        canvas.drawString(1.5 * cm, PAGE[1] - 1.0 * cm,
                          "💊 COOPIDROGAS — Dashboard Ejecutivo")
        canvas.setFont("Helvetica", 7)
        canvas.setFillColor(RL_SLATE)
        canvas.drawRightString(PAGE[0] - 1.5 * cm, PAGE[1] - 1.0 * cm,
                               f"Generado: {fecha_gen}")
        # Footer line
        canvas.setStrokeColor(RL_BORDER)
        canvas.setLineWidth(0.5)
        canvas.line(1.5 * cm, 1.0 * cm, PAGE[0] - 1.5 * cm, 1.0 * cm)
        canvas.setFont("Helvetica", 7)
        canvas.setFillColor(RL_SLATE)
        canvas.drawString(1.5 * cm, 0.6 * cm,
                          "© 2026 Nelson Lopez — Coopidrogas — Control de Selladas")
        canvas.drawRightString(PAGE[0] - 1.5 * cm, 0.6 * cm,
                               f"Página {doc_obj.page}")
        canvas.restoreState()

    # ══════════════════════════════════════════════════════════════
    #  CONTENIDO
    # ══════════════════════════════════════════════════════════════
    story = []

    # ── PORTADA ───────────────────────────────────────────────────
    portada_data = [[
        _p("💊", fs=48, align=TA_CENTER),
    ]]
    story.append(Spacer(1, 1.5 * cm))

    # Caja de portada
    portada_style = [
        ("BACKGROUND", (0, 0), (-1, -1), RL_BRAND),
        ("ALIGN",      (0, 0), (-1, -1), "CENTER"),
        ("VALIGN",     (0, 0), (-1, -1), "MIDDLE"),
        ("TOPPADDING", (0, 0), (-1, -1), 20),
        ("BOTTOMPADDING", (0, 0), (-1, -1), 20),
        ("ROUNDEDCORNERS", [8, 8, 8, 8]),
    ]
    t_portada = Table([[
        _p("COOPIDROGAS", fs=32, bold=True, color=RL_WHITE, align=TA_CENTER),
    ]], colWidths=[MW])
    t_portada.setStyle(TableStyle(portada_style))
    story.append(t_portada)
    story.append(Spacer(1, 0.4 * cm))

    story.append(_p("DASHBOARD EJECUTIVO — REPORTE OPERATIVO DE SELLADAS",
                    fs=14, bold=True, color=RL_BRAND, align=TA_CENTER))
    story.append(Spacer(1, 0.2 * cm))
    story.append(_p(f"Generado el {fecha_gen}  ·  Sistema de Control de Selladas v2.0.0",
                    fs=9, color=RL_SLATE, align=TA_CENTER, italic=True))
    story.append(Spacer(1, 0.6 * cm))
    story.append(_h(RL_BRAND, thickness=2))
    story.append(Spacer(1, 0.3 * cm))

    # ── KPIs EN GRID ──────────────────────────────────────────────
    story.extend(_section_title("Indicadores Clave de Desempeño", RL_BRAND, "🎯"))

    KPI_GROUPS = [
        [
            ("⚡", "Escaneos Totales",   kpis.get("escaneos", 0),          RL_AMBER,  RL_AMBER_L),
            ("✅", "Cumplimiento",        f"{kpis.get('cumplimiento',0)}%",  RL_GREEN,  RL_GREEN_L),
            ("🎯", "Eficiencia",          f"{kpis.get('eficiencia',0)}%",    RL_BRAND,  RL_BRAND_L),
            ("⚠️", "Errores",            kpis.get("errores", 0),            RL_RED,    RL_RED_L),
            ("👷", "Op. Activos",         kpis.get("operarios_activos", 0),  RL_BLUE,   RL_BLUE_L),
            ("📋", "Nov. Pendientes",     kpis.get("novedades_pend", 0),     RL_VIOLET, RL_VIOLET_L),
        ],
        [
            ("🗺️", "Total Rutas",        kpis.get("total", 0),              RL_NAVY,   RL_BRAND_L),
            ("🏁", "Finalizadas",         kpis.get("finalizadas", 0),        RL_GREEN,  RL_GREEN_L),
            ("⏳", "Pendientes",          kpis.get("pendientes", 0),         RL_AMBER,  RL_AMBER_L),
            ("🔄", "En Proceso",          kpis.get("en_proceso", 0),         RL_BLUE,   RL_BLUE_L),
            ("📊", "Total Novedades",     kpis.get("total_novedades", 0),    RL_VIOLET, RL_VIOLET_L),
            ("✅", "Nov. Resueltas",
             kpis.get("total_novedades", 0) - kpis.get("novedades_pend", 0),RL_GREEN,  RL_GREEN_L),
        ],
    ]

    col_w_kpi = [MW / 6] * 6
    for group in KPI_GROUPS:
        kpi_cells = []
        for ico, lbl, val, fg, bg in group:
            cell_content = Table([
                [_p(ico, fs=18, align=TA_CENTER)],
                [_p(str(val), fs=20, bold=True, color=fg, align=TA_CENTER)],
                [_p(lbl, fs=7, color=RL_SLATE, align=TA_CENTER)],
            ], colWidths=[MW / 6 - 0.4 * cm])
            cell_content.setStyle(TableStyle([
                ("BACKGROUND", (0, 0), (-1, -1), bg),
                ("ALIGN",      (0, 0), (-1, -1), "CENTER"),
                ("TOPPADDING", (0, 0), (-1, -1), 6),
                ("BOTTOMPADDING", (0, 0), (-1, -1), 6),
                ("ROUNDEDCORNERS", [4, 4, 4, 4]),
            ]))
            kpi_cells.append(cell_content)

        t_kpi = Table([kpi_cells], colWidths=col_w_kpi)
        t_kpi.setStyle(TableStyle([
            ("ALIGN",   (0, 0), (-1, -1), "CENTER"),
            ("VALIGN",  (0, 0), (-1, -1), "MIDDLE"),
            ("LEFTPADDING",  (0, 0), (-1, -1), 3),
            ("RIGHTPADDING", (0, 0), (-1, -1), 3),
        ]))
        story.append(t_kpi)
        story.append(Spacer(1, 0.2 * cm))

    # ── COMPARATIVA TURNOS ────────────────────────────────────────
    story.append(PageBreak())
    story.extend(_section_title("Comparativa por Turnos de Trabajo", RL_NAVY, "⏱️"))

    encabezados_t = [
        _p("Turno",         fs=8, bold=True, color=RL_WHITE, align=TA_CENTER),
        _p("Operarios",     fs=8, bold=True, color=RL_WHITE, align=TA_CENTER),
        _p("Rutas",         fs=8, bold=True, color=RL_WHITE, align=TA_CENTER),
        _p("Escaneos",      fs=8, bold=True, color=RL_WHITE, align=TA_CENTER),
        _p("Finalizadas",   fs=8, bold=True, color=RL_WHITE, align=TA_CENTER),
        _p("Pendientes",    fs=8, bold=True, color=RL_WHITE, align=TA_CENTER),
        _p("En Proceso",    fs=8, bold=True, color=RL_WHITE, align=TA_CENTER),
        _p("Errores",       fs=8, bold=True, color=RL_WHITE, align=TA_CENTER),
        _p("Eficiencia",    fs=8, bold=True, color=RL_WHITE, align=TA_CENTER),
        _p("Cumplimiento",  fs=8, bold=True, color=RL_WHITE, align=TA_CENTER),
    ]
    t_data = [encabezados_t]
    t_style_extra = []

    for row_idx, (tid, t) in enumerate(rep_turnos.items()):
        efic  = t.get("eficiencia", 0)
        cumpl = t.get("cumplimiento", 0)
        tc_rl = TURNO_RL.get(tid, (RL_SLATE, RL_SLATE_L))

        row = [
            _p(t["info"].get("nombre", tid), fs=11, bold=True, color=tc_rl[0], align=TA_CENTER),
            _p(str(t.get("operarios", 0)),   fs=9, align=TA_CENTER),
            _p(str(t.get("rutas", 0)),        fs=9, align=TA_CENTER),
            _p(str(t.get("escaneos", 0)),     fs=10, bold=True, color=tc_rl[0], align=TA_CENTER),
            _p(str(t.get("finalizadas", 0)),  fs=9, color=RL_GREEN, align=TA_CENTER),
            _p(str(t.get("pendientes", 0)),   fs=9, color=RL_AMBER, align=TA_CENTER),
            _p(str(t.get("en_proceso", 0)),   fs=9, color=RL_BLUE,  align=TA_CENTER),
            _p(str(t.get("errores", 0)),      fs=9, color=RL_RED,   align=TA_CENTER),
            _p(f"{efic}%",                    fs=10, bold=True,
               color=RL_GREEN if efic >= 95 else RL_AMBER if efic >= 80 else RL_RED,
               align=TA_CENTER),
            _p(f"{cumpl}%",                   fs=10, bold=True,
               color=RL_GREEN if cumpl >= 90 else RL_AMBER,
               align=TA_CENTER),
        ]
        t_data.append(row)
        data_row_idx = row_idx + 1
        t_style_extra.extend([
            ("BACKGROUND",  (0, data_row_idx), (0, data_row_idx), tc_rl[1]),
            ("BOTTOMPADDING", (0, data_row_idx), (-1, data_row_idx), 10),
            ("TOPPADDING",    (0, data_row_idx), (-1, data_row_idx), 10),
        ])

    cw_t = [2.5*cm, 1.8*cm, 1.6*cm, 2.2*cm, 2.2*cm, 2.2*cm, 2.2*cm, 1.8*cm, 2.2*cm, 2.2*cm]
    t_turnos = Table(t_data, colWidths=cw_t, repeatRows=1)
    ts_t = _ts_header(RL_NAVY) + _ts_body() + _ts_grid() + t_style_extra
    t_turnos.setStyle(TableStyle(ts_t))
    story.append(t_turnos)
    story.append(Spacer(1, 0.5 * cm))

    # ── RANKING OPERARIOS ─────────────────────────────────────────
    story.extend(_section_title("Ranking de Operarios por Desempeño", RL_VIOLET, "🏆"))

    MEDALLAS_PDF = {0: "🥇", 1: "🥈", 2: "🥉"}
    enc_op = [
        _p("#",             fs=8, bold=True, color=RL_WHITE, align=TA_CENTER),
        _p("Nombre",        fs=8, bold=True, color=RL_WHITE, align=TA_LEFT),
        _p("Turno",         fs=8, bold=True, color=RL_WHITE, align=TA_CENTER),
        _p("Ruta",          fs=8, bold=True, color=RL_WHITE, align=TA_CENTER),
        _p("Escaneos",      fs=8, bold=True, color=RL_WHITE, align=TA_CENTER),
        _p("Errores",       fs=8, bold=True, color=RL_WHITE, align=TA_CENTER),
        _p("Eficiencia",    fs=8, bold=True, color=RL_WHITE, align=TA_CENTER),
        _p("Cumplimiento",  fs=8, bold=True, color=RL_WHITE, align=TA_CENTER),
        _p("Estado",        fs=8, bold=True, color=RL_WHITE, align=TA_CENTER),
    ]
    op_data = [enc_op]
    op_style_extra = []

    for idx, op in enumerate(rep_operarios[:15]):
        efic  = op.get("eficiencia", 0)
        cumpl = op.get("cumplimiento", 0)
        est   = op.get("estado", "–")
        tid   = op.get("turno", "")
        tc_rl = TURNO_RL.get(tid, (RL_SLATE, RL_SLATE_L))
        est_color = {
            "finalizada": RL_GREEN,
            "en_proceso": RL_BLUE,
            "pendiente":  RL_AMBER,
        }.get(est, RL_SLATE)

        row = [
            _p(MEDALLAS_PDF.get(idx, str(idx + 1)), fs=12, align=TA_CENTER),
            _p(op.get("nombre", op["username"]),      fs=8,  bold=(idx < 3), align=TA_LEFT),
            _p(tc_rl[0] and rep_turnos.get(tid, {}).get("info", {}).get("nombre", tid) or "–",
               fs=8, bold=True, color=tc_rl[0], align=TA_CENTER),
            _p(op.get("ruta", "–"),                   fs=8,  align=TA_CENTER),
            _p(str(op.get("escaneos", 0)),             fs=9,  bold=True, color=RL_AMBER, align=TA_CENTER),
            _p(str(op.get("errores", 0)),              fs=8,
               color=RL_RED if op.get("errores", 0) > 0 else RL_GREEN, align=TA_CENTER),
            _p(f"{efic}%",                             fs=9,  bold=True,
               color=RL_GREEN if efic >= 95 else RL_AMBER if efic >= 80 else RL_RED,
               align=TA_CENTER),
            _p(f"{cumpl}%",                            fs=9,  bold=True,
               color=RL_GREEN if cumpl >= 90 else RL_AMBER, align=TA_CENTER),
            _p({"finalizada": "✅ OK", "en_proceso": "🔵 Act.",
                "pendiente": "⏳ Pend.", "sin ruta": "—"}.get(est, est),
               fs=7, color=est_color, align=TA_CENTER),
        ]
        op_data.append(row)
        if idx < 3:
            op_style_extra.append(("BACKGROUND", (0, idx + 1), (-1, idx + 1),
                                   [RL_AMBER_L, RL_SLATE_L, RL_SLATE_L][idx]))

    cw_op = [1.2*cm, 4.5*cm, 2*cm, 1.5*cm, 2.2*cm, 1.8*cm, 2.5*cm, 2.5*cm, 2.2*cm]
    t_op = Table(op_data, colWidths=cw_op, repeatRows=1)
    ts_op = _ts_header(RL_VIOLET) + _ts_body() + _ts_grid() + op_style_extra
    t_op.setStyle(TableStyle(ts_op))
    story.append(t_op)

    # ── ESTADO DE RUTAS ───────────────────────────────────────────
    story.append(PageBreak())
    story.extend(_section_title("Estado de Rutas Activas", RL_BLUE, "🗺️"))

    enc_r = [
        _p("Ruta",       fs=8, bold=True, color=RL_WHITE, align=TA_CENTER),
        _p("Droguería",  fs=8, bold=True, color=RL_WHITE, align=TA_LEFT),
        _p("Ciudad",     fs=8, bold=True, color=RL_WHITE, align=TA_CENTER),
        _p("Operario",   fs=8, bold=True, color=RL_WHITE, align=TA_CENTER),
        _p("Estado",     fs=8, bold=True, color=RL_WHITE, align=TA_CENTER),
        _p("Escaneos",   fs=8, bold=True, color=RL_WHITE, align=TA_CENTER),
        _p("Total",      fs=8, bold=True, color=RL_WHITE, align=TA_CENTER),
        _p("Progreso",   fs=8, bold=True, color=RL_WHITE, align=TA_CENTER),
        _p("Errores",    fs=8, bold=True, color=RL_WHITE, align=TA_CENTER),
        _p("Duración",   fs=8, bold=True, color=RL_WHITE, align=TA_CENTER),
    ]
    r_data = [enc_r]

    for i, (rid, r) in enumerate(sorted(rutas.items())):
        sell_act = r.get("selladas_actual", 0)
        sell_tot = r.get("selladas_total", 0)
        pct  = round((sell_act / sell_tot) * 100, 1) if sell_tot > 0 else 0
        est  = r.get("estado", "pendiente")
        errores = r.get("errores", 0)
        est_lbl = {"finalizada": "✅ OK", "en_proceso": "🔵 Act.", "pendiente": "⏳ Pend."}.get(est, est)
        est_c   = {"finalizada": RL_GREEN, "en_proceso": RL_BLUE, "pendiente": RL_AMBER}.get(est, RL_SLATE)
        pct_c   = RL_GREEN if pct >= 100 else RL_AMBER if pct >= 50 else RL_RED

        r_data.append([
            _p(rid,                     fs=9, bold=True, color=RL_AMBER, align=TA_CENTER),
            _p(r.get("drogeria", "")[:22], fs=8, align=TA_LEFT),
            _p(r.get("ciudad", ""),     fs=8, align=TA_CENTER),
            _p(r.get("usuario", "–") or "–", fs=8, align=TA_CENTER),
            _p(est_lbl,                 fs=8, bold=True, color=est_c, align=TA_CENTER),
            _p(str(sell_act),           fs=9, bold=True, color=RL_AMBER, align=TA_CENTER),
            _p(str(sell_tot),           fs=8, align=TA_CENTER),
            _p(f"{pct}%",              fs=9, bold=True, color=pct_c, align=TA_CENTER),
            _p(str(errores),            fs=8,
               color=RL_RED if errores > 0 else RL_GREEN, align=TA_CENTER),
            _p(r.get("duracion", "–") or "–", fs=8, align=TA_CENTER),
        ])

    cw_r = [1.3*cm, 5.5*cm, 2.2*cm, 2.2*cm, 2*cm, 2*cm, 1.6*cm, 2*cm, 1.6*cm, 2*cm]
    t_r = Table(r_data, colWidths=cw_r, repeatRows=1)
    ts_r = _ts_header(RL_BLUE) + _ts_body() + _ts_grid()
    t_r.setStyle(TableStyle(ts_r))
    story.append(t_r)

    # ── NOVEDADES ─────────────────────────────────────────────────
    if solicitudes:
        story.append(Spacer(1, 0.4 * cm))
        story.extend(_section_title("Resumen de Novedades e Incidencias", RL_VIOLET, "📋"))

        nov_pend  = sum(1 for s in solicitudes if s.get("estado") == "pendiente")
        nov_aprob = sum(1 for s in solicitudes if s.get("estado") == "aprobada")
        nov_rech  = sum(1 for s in solicitudes if s.get("estado") == "rechazada")

        resumen_nov = Table([
            [
                _p(f"Total: {len(solicitudes)}",  fs=11, bold=True, color=RL_SLATE,  align=TA_CENTER),
                _p(f"⏳ Pendientes: {nov_pend}",  fs=11, bold=True, color=RL_AMBER,  align=TA_CENTER),
                _p(f"✅ Aprobadas: {nov_aprob}",  fs=11, bold=True, color=RL_GREEN,  align=TA_CENTER),
                _p(f"❌ Rechazadas: {nov_rech}",  fs=11, bold=True, color=RL_RED,    align=TA_CENTER),
            ]
        ], colWidths=[MW / 4] * 4)
        resumen_nov.setStyle(TableStyle([
            ("BACKGROUND",    (0, 0), (0, 0), RL_SLATE_L),
            ("BACKGROUND",    (1, 0), (1, 0), RL_AMBER_L),
            ("BACKGROUND",    (2, 0), (2, 0), RL_GREEN_L),
            ("BACKGROUND",    (3, 0), (3, 0), RL_RED_L),
            ("TOPPADDING",    (0, 0), (-1, -1), 10),
            ("BOTTOMPADDING", (0, 0), (-1, -1), 10),
            ("GRID",          (0, 0), (-1, -1), 0.5, RL_BORDER),
        ]))
        story.append(resumen_nov)

        # Tabla detalle novedades (máx 20)
        if solicitudes:
            story.append(Spacer(1, 0.3 * cm))
            TIPO_L_PDF = {
                "no_encontrado": "No encontrado",
                "dano": "Producto dañado",
                "faltante": "Faltante",
                "otro": "Otro",
            }
            enc_n = [
                _p("Fecha",     fs=8, bold=True, color=RL_WHITE, align=TA_CENTER),
                _p("Ruta",      fs=8, bold=True, color=RL_WHITE, align=TA_CENTER),
                _p("Operario",  fs=8, bold=True, color=RL_WHITE, align=TA_CENTER),
                _p("Tipo",      fs=8, bold=True, color=RL_WHITE, align=TA_CENTER),
                _p("Estado",    fs=8, bold=True, color=RL_WHITE, align=TA_CENTER),
                _p("Observación", fs=8, bold=True, color=RL_WHITE, align=TA_LEFT),
            ]
            n_data = [enc_n]
            for s in list(reversed(solicitudes))[:20]:
                est_n = s.get("estado", "pendiente")
                est_c_n = {
                    "pendiente": RL_AMBER, "aprobada": RL_GREEN, "rechazada": RL_RED,
                }.get(est_n, RL_SLATE)
                n_data.append([
                    _p(f"{s.get('fecha','')} {s.get('hora','')}", fs=7, align=TA_CENTER),
                    _p(s.get("ruta_id", ""),  fs=8, bold=True, color=RL_AMBER, align=TA_CENTER),
                    _p(s.get("usuario", ""),  fs=8, align=TA_CENTER),
                    _p(TIPO_L_PDF.get(s.get("tipo", ""), s.get("tipo", "")), fs=7, align=TA_CENTER),
                    _p({"pendiente": "⏳ Pend.", "aprobada": "✅ OK", "rechazada": "❌ Rech."}.get(est_n, est_n),
                       fs=8, bold=True, color=est_c_n, align=TA_CENTER),
                    _p((s.get("observacion", "") or "")[:60], fs=7, align=TA_LEFT),
                ])

            cw_n = [2.5*cm, 1.5*cm, 2.5*cm, 2.5*cm, 2*cm, 8*cm]
            t_n = Table(n_data, colWidths=cw_n, repeatRows=1)
            ts_n = _ts_header(RL_VIOLET) + _ts_body() + _ts_grid()
            t_n.setStyle(TableStyle(ts_n))
            story.append(t_n)

    # ── FOOTER FINAL ──────────────────────────────────────────────
    story.append(Spacer(1, 0.8 * cm))
    story.append(_h(RL_BRAND, thickness=2))
    story.append(Spacer(1, 0.2 * cm))
    story.append(_p(
        "© 2026 Nelson Lopez  ·  Coopidrogas — Cooperativa Nacional de Droguistas Detallistas  "
        "·  Sistema de Control de Selladas v2.0.0  ·  Bogotá, Colombia",
        fs=7, color=RL_SLATE, align=TA_CENTER, italic=True,
    ))

    doc.build(story, onFirstPage=on_page, onLaterPages=on_page)
    buf.seek(0)
    return buf