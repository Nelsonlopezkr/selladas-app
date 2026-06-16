"""
╔══════════════════════════════════════════════════════════════════╗
║  exportar_pdf_mejorado.py                                        ║
║  Función exportar_dashboard_pdf — versión profesional con logo   ║
║  Autor: Nelson Lopez · Mayo 2026                                  ║
║                                                                   ║
║  INSTRUCCIONES DE USO:                                           ║
║  1. Copia la función exportar_dashboard_pdf de este archivo      ║
║     y reemplaza la existente en exportar.py (al final del todo). ║
║  2. Agrega los imports nuevos indicados en la sección IMPORTS.   ║
║  3. Pon tu logo en: static/img/logo_coopidrogas.png             ║
║     (cualquier PNG, recomendado 320×100 px aprox.)               ║
╚══════════════════════════════════════════════════════════════════╝
"""

# ──────────────────────────────────────────────────────────────────
#  IMPORTS NUEVOS (agregar al inicio de exportar.py si no están)
# ──────────────────────────────────────────────────────────────────
import io
import os
from datetime import datetime


# ══════════════════════════════════════════════════════════════════
#  FUNCIÓN PRINCIPAL — REEMPLAZA LA EXISTENTE EN exportar.py
# ══════════════════════════════════════════════════════════════════

def exportar_dashboard_pdf(kpis, rep_turnos, rep_operarios, rutas, solicitudes,
                           logo_path=None):
    """
    Genera un PDF ejecutivo completo del dashboard en formato apaisado.
    Diseño profesional: portada con logo + KPIs visuales + turnos +
    ranking + rutas + novedades + header/footer con logo en cada página.

    Args:
        kpis           – dict de KPIs globales
        rep_turnos     – dict de reportes por turno
        rep_operarios  – lista de operarios con métricas
        rutas          – dict de todas las rutas
        solicitudes    – lista de novedades
        logo_path      – ruta al PNG del logo (opcional, se auto-detecta)

    Returns:
        BytesIO con el PDF listo para enviar como Response.
    """
    from reportlab.platypus import (
        SimpleDocTemplate, Paragraph, Spacer, Table, TableStyle,
        HRFlowable, PageBreak, KeepTogether, Image as RLImage,
    )
    from reportlab.lib.pagesizes import landscape, A4
    from reportlab.lib.styles import ParagraphStyle
    from reportlab.lib.units import cm
    from reportlab.lib import colors
    from reportlab.lib.enums import TA_CENTER, TA_LEFT, TA_RIGHT
    from reportlab.lib.utils import ImageReader
    from reportlab.graphics.shapes import Drawing, Rect, String, Line
    from reportlab.graphics import renderPDF

    # ── Auto-detección del logo ────────────────────────────────────
    if logo_path is None:
        candidatos = [
            "static/img/logo_coopidrogas.png",
            "static/img/logo.png",
            os.path.join(os.path.dirname(__file__), "static", "img", "logo_coopidrogas.png"),
        ]
        for c in candidatos:
            if os.path.isfile(c):
                logo_path = c
                break

    # ── Paleta corporativa ─────────────────────────────────────────
    C_NAVY      = colors.HexColor("#0F172A")
    C_BRAND     = colors.HexColor("#4F46E5")   # Indigo principal
    C_BRAND_L   = colors.HexColor("#EEF2FF")
    C_BRAND_D   = colors.HexColor("#3730A3")   # Indigo oscuro
    C_AMBER     = colors.HexColor("#D97706")
    C_AMBER_L   = colors.HexColor("#FEF3C7")
    C_GREEN     = colors.HexColor("#059669")
    C_GREEN_L   = colors.HexColor("#D1FAE5")
    C_RED       = colors.HexColor("#DC2626")
    C_RED_L     = colors.HexColor("#FEE2E2")
    C_BLUE      = colors.HexColor("#2563EB")
    C_BLUE_L    = colors.HexColor("#DBEAFE")
    C_VIOLET    = colors.HexColor("#7C3AED")
    C_VIOLET_L  = colors.HexColor("#EDE9FE")
    C_SLATE     = colors.HexColor("#475569")
    C_SLATE_L   = colors.HexColor("#F1F5F9")
    C_BORDER    = colors.HexColor("#CBD5E1")
    C_WHITE     = colors.white
    C_GOLD      = colors.HexColor("#F59E0B")   # Amarillo medalla
    C_SILVER    = colors.HexColor("#94A3B8")
    C_BRONZE    = colors.HexColor("#B45309")

    TURNO_COLORS = {
        "henry":  (C_AMBER,  C_AMBER_L),
        "german": (C_BLUE,   C_BLUE_L),
        "jhonny": (C_GREEN,  C_GREEN_L),
    }

    # ── Página y márgenes ─────────────────────────────────────────
    PAGE = landscape(A4)
    PW, PH = PAGE                       # 841.9 × 595.3 pts aprox.
    ML = MR = 1.4 * cm
    MT = 2.0 * cm
    MB = 1.6 * cm
    MW = PW - ML - MR                   # Ancho útil

    buf = io.BytesIO()
    doc = SimpleDocTemplate(
        buf,
        pagesize=PAGE,
        leftMargin=ML, rightMargin=MR,
        topMargin=MT,  bottomMargin=MB,
        title="Coopidrogas — Dashboard Ejecutivo",
        author="Nelson Lopez",
        subject="Reporte operativo de selladas",
    )

    fecha_gen = datetime.now().strftime("%d/%m/%Y  %H:%M")

    # ── Helper: cargar logo como ImageReader (PNG→RGB seguro) ─────
    def _cargar_logo_reader(path):
        """Carga el logo y lo convierte a RGB para compatibilidad ReportLab."""
        try:
            from PIL import Image as PILImage
            pil = PILImage.open(path).convert("RGBA")
            bg = PILImage.new("RGBA", pil.size, (255, 255, 255, 255))
            bg.paste(pil, mask=pil.split()[3])
            rgb = bg.convert("RGB")
            b = io.BytesIO()
            rgb.save(b, "PNG")
            b.seek(0)
            return ImageReader(b), pil.size   # (reader, (w_px, h_px))
        except Exception:
            return None, None

    logo_reader, logo_size_px = _cargar_logo_reader(logo_path) if logo_path else (None, None)

    # ── Tamaño del logo en el documento ──────────────────────────
    LOGO_H = 0.85 * cm     # Altura en el header (pequeño)
    LOGO_W = LOGO_H * (logo_size_px[0] / logo_size_px[1]) if logo_size_px else 0
    LOGO_H_PORTADA = 2.2 * cm
    LOGO_W_PORTADA = LOGO_H_PORTADA * (logo_size_px[0] / logo_size_px[1]) if logo_size_px else 0

    # ── Helper: párrafo rápido ────────────────────────────────────
    _PS_CACHE = {}

    def _p(text, fs=9, bold=False, italic=False, color=None,
           align=TA_LEFT, leading=None, space_before=0, space_after=0):
        key = (fs, bold, italic, str(color), align, leading)
        if key not in _PS_CACHE:
            fn = ("Helvetica-Bold"    if bold
                  else "Helvetica-Oblique" if italic
                  else "Helvetica")
            _PS_CACHE[key] = ParagraphStyle(
                f"ps_{key}",
                fontName=fn, fontSize=fs,
                textColor=color or C_SLATE,
                alignment=align,
                leading=leading or max(fs * 1.3, fs + 2),
                spaceBefore=space_before,
                spaceAfter=space_after,
            )
        return Paragraph(str(text), _PS_CACHE[key])

    def _hr(color=C_BORDER, thickness=0.5, width="100%", space_after=3):
        return HRFlowable(width=width, thickness=thickness,
                          color=color, spaceAfter=space_after)

    def _sp(h=0.25):
        return Spacer(1, h * cm)

    # ── Encabezado de sección ─────────────────────────────────────
    def _section(text, color=C_BRAND, icono=""):
        label = f"  {icono}  {text}" if icono else f"  {text}"
        row = Table(
            [[_p(label, fs=10, bold=True, color=C_WHITE, align=TA_LEFT)]],
            colWidths=[MW],
        )
        row.setStyle(TableStyle([
            ("BACKGROUND",    (0, 0), (-1, -1), color),
            ("TOPPADDING",    (0, 0), (-1, -1), 5),
            ("BOTTOMPADDING", (0, 0), (-1, -1), 5),
            ("LEFTPADDING",   (0, 0), (-1, -1), 8),
            ("ROUNDEDCORNERS", [4, 4, 4, 4]),
        ]))
        return [_sp(0.3), row, _sp(0.2)]

    # ── Table style helpers ───────────────────────────────────────
    def _ts(*groups):
        style = []
        for g in groups:
            style.extend(g)
        return TableStyle(style)

    def _th(bg=C_BRAND, fg=C_WHITE, fs=8):
        return [
            ("BACKGROUND",    (0, 0), (-1, 0), bg),
            ("TEXTCOLOR",     (0, 0), (-1, 0), fg),
            ("FONTNAME",      (0, 0), (-1, 0), "Helvetica-Bold"),
            ("FONTSIZE",      (0, 0), (-1, 0), fs),
            ("ALIGN",         (0, 0), (-1, 0), "CENTER"),
            ("TOPPADDING",    (0, 0), (-1, 0), 6),
            ("BOTTOMPADDING", (0, 0), (-1, 0), 6),
        ]

    def _tb(alt=C_SLATE_L):
        return [
            ("ROWBACKGROUNDS", (0, 1), (-1, -1), [C_WHITE, alt]),
            ("FONTNAME",       (0, 1), (-1, -1), "Helvetica"),
            ("FONTSIZE",       (0, 1), (-1, -1), 8),
            ("TOPPADDING",     (0, 1), (-1, -1), 4),
            ("BOTTOMPADDING",  (0, 1), (-1, -1), 4),
        ]

    def _tg(color=C_BORDER, lw=0.35):
        return [("GRID", (0, 0), (-1, -1), lw, color)]

    # ── Barra de progreso visual (Drawing) ────────────────────────
    def _barra(pct, w=80, h=8, fg=C_BRAND, bg=C_BORDER):
        """Retorna un Drawing con una barra de progreso coloreada."""
        pct = max(0.0, min(100.0, float(pct)))
        d = Drawing(w, h + 4)
        # Fondo
        d.add(Rect(0, 2, w, h, fillColor=bg, strokeColor=None))
        # Relleno
        fill_w = w * pct / 100
        if fill_w > 0:
            color = (C_GREEN if pct >= 100 else
                     C_AMBER if pct >= 60  else C_RED)
            d.add(Rect(0, 2, fill_w, h, fillColor=color, strokeColor=None))
        return d

    # ══════════════════════════════════════════════════════════════
    #  HEADER/FOOTER EN CADA PÁGINA
    # ══════════════════════════════════════════════════════════════
    def on_page(canvas, doc_obj):
        canvas.saveState()

        # ── Banda superior azul oscuro ─────────────────────────────
        canvas.setFillColor(C_NAVY)
        canvas.rect(0, PH - 1.35 * cm, PW, 1.35 * cm, fill=1, stroke=0)

        # Logo en el header (si existe)
        if logo_reader:
            logo_x = ML
            logo_y = PH - 1.35 * cm + (1.35 * cm - LOGO_H) / 2
            canvas.drawImage(logo_reader, logo_x, logo_y,
                             width=LOGO_W, height=LOGO_H,
                             preserveAspectRatio=True, mask="auto")
            texto_x = ML + LOGO_W + 0.3 * cm
        else:
            canvas.setFillColor(C_WHITE)
            canvas.setFont("Helvetica-Bold", 9)
            canvas.drawString(ML, PH - 0.85 * cm, "COOPIDROGAS")
            texto_x = ML + 3.5 * cm

        # Nombre del reporte en el header
        canvas.setFillColor(C_BORDER)
        canvas.setFont("Helvetica-Bold", 8)
        canvas.drawString(texto_x, PH - 0.82 * cm,
                          "DASHBOARD EJECUTIVO — CONTROL DE SELLADAS")

        # Fecha + página en el header (derecha)
        canvas.setFillColor(C_BORDER)
        canvas.setFont("Helvetica", 7)
        canvas.drawRightString(PW - MR, PH - 0.75 * cm,
                               f"{fecha_gen}  |  Pág. {doc_obj.page}")

        # Línea acento brand
        canvas.setFillColor(C_BRAND)
        canvas.rect(0, PH - 1.45 * cm, PW, 0.10 * cm, fill=1, stroke=0)

        # ── Banda inferior ─────────────────────────────────────────
        canvas.setFillColor(C_SLATE_L)
        canvas.rect(0, 0, PW, 0.9 * cm, fill=1, stroke=0)

        canvas.setFillColor(C_SLATE)
        canvas.setFont("Helvetica", 6.5)
        canvas.drawString(ML, 0.32 * cm,
                          "© 2026 Nelson Lopez  ·  Coopidrogas — Cooperativa Nacional de Droguistas Detallistas  ·  v2.0.0")
        canvas.drawRightString(PW - MR, 0.32 * cm,
                               "Sistema de Control de Selladas")

        canvas.restoreState()

    # ══════════════════════════════════════════════════════════════
    #  CONSTRUCCIÓN DEL STORY
    # ══════════════════════════════════════════════════════════════
    story = []

    # ── ① PORTADA ─────────────────────────────────────────────────
    story.append(_sp(0.8))

    # Caja portada con degradado simulado (dos rectángulos)
    portada_inner = []

    # Logo grande en portada
    if logo_reader:
        logo_cell = Table(
            [[RLImage(logo_path, width=LOGO_W_PORTADA, height=LOGO_H_PORTADA)]],
            colWidths=[MW * 0.35],
        )
        logo_cell.setStyle(TableStyle([
            ("ALIGN",   (0, 0), (-1, -1), "CENTER"),
            ("VALIGN",  (0, 0), (-1, -1), "MIDDLE"),
            ("BACKGROUND", (0, 0), (-1, -1), C_BRAND_D),
            ("TOPPADDING",    (0, 0), (-1, -1), 20),
            ("BOTTOMPADDING", (0, 0), (-1, -1), 20),
        ]))
        portada_inner.append(logo_cell)
    else:
        left_cell = Table(
            [[_p("💊", fs=48, align=TA_CENTER, color=C_WHITE)]],
            colWidths=[MW * 0.35],
        )
        left_cell.setStyle(TableStyle([
            ("BACKGROUND",    (0, 0), (-1, -1), C_BRAND_D),
            ("ALIGN",         (0, 0), (-1, -1), "CENTER"),
            ("TOPPADDING",    (0, 0), (-1, -1), 20),
            ("BOTTOMPADDING", (0, 0), (-1, -1), 20),
        ]))
        portada_inner.append(left_cell)

    # Texto derecho de portada
    right_content = Table([
        [_p("COOPIDROGAS", fs=28, bold=True, color=C_WHITE, align=TA_LEFT)],
        [_p("COOPERATIVA NACIONAL DE DROGUISTAS DETALLISTAS",
            fs=8, italic=True, color=C_BORDER, align=TA_LEFT)],
        [_sp(0.3)],
        [_p("DASHBOARD EJECUTIVO", fs=18, bold=True, color=C_GOLD, align=TA_LEFT)],
        [_p("REPORTE OPERATIVO DE SELLADAS", fs=11, color=C_BRAND_L, align=TA_LEFT)],
        [_sp(0.2)],
        [_p(f"Generado el {fecha_gen}", fs=8, italic=True, color=C_SLATE_L, align=TA_LEFT)],
        [_p("Sistema de Control de Selladas  v2.0.0", fs=7, color=C_SLATE, align=TA_LEFT)],
    ], colWidths=[MW * 0.65 - 0.5 * cm])
    right_content.setStyle(TableStyle([
        ("BACKGROUND",    (0, 0), (-1, -1), C_BRAND),
        ("TOPPADDING",    (0, 0), (-1, -1), 8),
        ("BOTTOMPADDING", (0, 0), (-1, -1), 4),
        ("LEFTPADDING",   (0, 0), (-1, -1), 20),
    ]))
    portada_inner.append(right_content)

    portada = Table([portada_inner], colWidths=[MW * 0.35, MW * 0.65])
    portada.setStyle(TableStyle([
        ("VALIGN", (0, 0), (-1, -1), "MIDDLE"),
        ("LEFTPADDING",  (0, 0), (-1, -1), 0),
        ("RIGHTPADDING", (0, 0), (-1, -1), 0),
        ("TOPPADDING",   (0, 0), (-1, -1), 0),
        ("BOTTOMPADDING",(0, 0), (-1, -1), 0),
    ]))
    story.append(portada)
    story.append(_sp(0.5))

    # Línea divisora portada
    story.append(_hr(C_BRAND, thickness=2.5, space_after=6))

    # Resumen ejecutivo de rutas (mini-stats en portada)
    total_r  = kpis.get("total", 0)
    fin_r    = kpis.get("finalizadas", 0)
    proc_r   = kpis.get("en_proceso", 0)
    pend_r   = kpis.get("pendientes", 0)
    tasa_fin = round((fin_r / max(total_r, 1)) * 100)

    mini_stats = [
        (str(total_r),  "Rutas totales",    C_BRAND, C_BRAND_L),
        (str(fin_r),    "Finalizadas",       C_GREEN, C_GREEN_L),
        (str(proc_r),   "En proceso",        C_BLUE,  C_BLUE_L),
        (str(pend_r),   "Pendientes",        C_AMBER, C_AMBER_L),
        (f"{tasa_fin}%","Tasa finalización", C_GREEN if tasa_fin >= 80 else C_AMBER, C_GREEN_L),
    ]
    mini_cells = []
    for val, lbl, fg, bg in mini_stats:
        c = Table([
            [_p(val, fs=18, bold=True, color=fg, align=TA_CENTER)],
            [_p(lbl, fs=6.5, color=C_SLATE, align=TA_CENTER)],
        ], colWidths=[MW / 5 - 0.2 * cm])
        c.setStyle(TableStyle([
            ("BACKGROUND",    (0, 0), (-1, -1), bg),
            ("TOPPADDING",    (0, 0), (-1, -1), 7),
            ("BOTTOMPADDING", (0, 0), (-1, -1), 7),
            ("LEFTPADDING",   (0, 0), (-1, -1), 4),
            ("RIGHTPADDING",  (0, 0), (-1, -1), 4),
        ]))
        mini_cells.append(c)

    t_mini = Table([mini_cells], colWidths=[MW / 5] * 5)
    t_mini.setStyle(TableStyle([
        ("ALIGN",  (0, 0), (-1, -1), "CENTER"),
        ("VALIGN", (0, 0), (-1, -1), "MIDDLE"),
        ("LEFTPADDING",  (0, 0), (-1, -1), 2),
        ("RIGHTPADDING", (0, 0), (-1, -1), 2),
    ]))
    story.append(t_mini)

    # ── ② KPIs DETALLADOS ─────────────────────────────────────────
    story.append(PageBreak())
    story.extend(_section("Indicadores Clave de Desempeño (KPIs)", C_BRAND, ""))

    KPI_ROWS = [
        [
            ("Escaneos Totales",      kpis.get("escaneos", 0),         "",      C_AMBER,  C_AMBER_L),
            ("Cumplimiento",          f"{kpis.get('cumplimiento',0)}%", "",      C_GREEN,  C_GREEN_L),
            ("Eficiencia",            f"{kpis.get('eficiencia',0)}%",   "",      C_BRAND,  C_BRAND_L),
            ("Errores Detectados",    kpis.get("errores", 0),           "",      C_RED,    C_RED_L),
            ("Operarios Activos",     kpis.get("operarios_activos", 0), "",      C_BLUE,   C_BLUE_L),
            ("Novedades Pendientes",  kpis.get("novedades_pend", 0),    "",      C_VIOLET, C_VIOLET_L),
        ],
        [
            ("Total de Rutas",        kpis.get("total", 0),             "",      C_NAVY,   C_BRAND_L),
            ("Rutas Finalizadas",     kpis.get("finalizadas", 0),       "",      C_GREEN,  C_GREEN_L),
            ("Rutas En Proceso",      kpis.get("en_proceso", 0),        "",      C_BLUE,   C_BLUE_L),
            ("Rutas Pendientes",      kpis.get("pendientes", 0),        "",      C_AMBER,  C_AMBER_L),
            ("Total Novedades",       kpis.get("total_novedades", 0),   "",      C_VIOLET, C_VIOLET_L),
            ("Novedades Resueltas",
             kpis.get("total_novedades", 0) - kpis.get("novedades_pend", 0),
             "", C_GREEN, C_GREEN_L),
        ],
    ]

    CW_KPI = [MW / 6] * 6
    for row_data in KPI_ROWS:
        cells = []
        for lbl, val, _icon, fg, bg in row_data:
            inner = Table([
                [_p(str(val), fs=22, bold=True, color=fg, align=TA_CENTER)],
                [_p(lbl, fs=6.5, color=C_SLATE, align=TA_CENTER)],
            ], colWidths=[MW / 6 - 0.3 * cm])
            inner.setStyle(TableStyle([
                ("BACKGROUND",    (0, 0), (-1, -1), bg),
                ("ALIGN",         (0, 0), (-1, -1), "CENTER"),
                ("VALIGN",        (0, 0), (-1, -1), "MIDDLE"),
                ("TOPPADDING",    (0, 0), (-1, -1), 10),
                ("BOTTOMPADDING", (0, 0), (-1, -1), 10),
                ("ROUNDEDCORNERS", [5, 5, 5, 5]),
                ("BOX", (0, 0), (-1, -1), 0.5, fg),
            ]))
            cells.append(inner)

        t = Table([cells], colWidths=CW_KPI)
        t.setStyle(TableStyle([
            ("ALIGN",         (0, 0), (-1, -1), "CENTER"),
            ("VALIGN",        (0, 0), (-1, -1), "MIDDLE"),
            ("LEFTPADDING",   (0, 0), (-1, -1), 3),
            ("RIGHTPADDING",  (0, 0), (-1, -1), 3),
            ("TOPPADDING",    (0, 0), (-1, -1), 3),
            ("BOTTOMPADDING", (0, 0), (-1, -1), 3),
        ]))
        story.append(t)
        story.append(_sp(0.15))

    # ── ③ COMPARATIVA TURNOS ──────────────────────────────────────
    story.append(PageBreak())
    story.extend(_section("Comparativa por Turnos de Trabajo", C_NAVY, ""))

    # Tarjetas de turno lado a lado
    turno_cards = []
    for tid, t in rep_turnos.items():
        efic    = t.get("eficiencia", 0)
        cumpl   = t.get("cumplimiento", 0)
        fg, bg  = TURNO_COLORS.get(tid, (C_SLATE, C_SLATE_L))
        nombre  = t["info"].get("nombre", tid)

        card_rows = [
            [_p(nombre.upper(), fs=13, bold=True, color=fg, align=TA_CENTER)],
            [_p(f"{t.get('operarios',0)} operarios  ·  {t.get('rutas',0)} rutas",
                fs=7, italic=True, color=C_SLATE, align=TA_CENTER)],
            [_sp(0.15)],
            [Table([[
                Table([[_p(str(t.get("escaneos",0)), fs=16, bold=True, color=fg, align=TA_CENTER)],
                        [_p("Escaneos", fs=6, color=C_SLATE, align=TA_CENTER)]], colWidths=[2.5*cm]),
                Table([[_p(str(t.get("finalizadas",0)), fs=16, bold=True, color=C_GREEN, align=TA_CENTER)],
                        [_p("Finalizadas", fs=6, color=C_SLATE, align=TA_CENTER)]], colWidths=[2.5*cm]),
                Table([[_p(str(t.get("errores",0)), fs=16, bold=True,
                           color=C_RED if t.get("errores",0) > 0 else C_GREEN, align=TA_CENTER)],
                        [_p("Errores", fs=6, color=C_SLATE, align=TA_CENTER)]], colWidths=[2.5*cm]),
            ]], colWidths=[MW / len(rep_turnos) - 0.5*cm])],
            [_sp(0.15)],
            # Barra eficiencia
            [Table([[
                _p("Eficiencia:", fs=7, bold=True, color=C_SLATE),
                _barra(efic, w=int((MW / len(rep_turnos) - 3.5*cm) * 2.83), h=7, fg=fg),
                _p(f"{efic}%", fs=8, bold=True,
                   color=C_GREEN if efic >= 95 else C_AMBER if efic >= 80 else C_RED),
            ]], colWidths=[2.2*cm, MW / len(rep_turnos) - 4.5*cm, 1.2*cm])],
            # Barra cumplimiento
            [Table([[
                _p("Cumplimiento:", fs=7, bold=True, color=C_SLATE),
                _barra(cumpl, w=int((MW / len(rep_turnos) - 3.5*cm) * 2.83), h=7, fg=fg),
                _p(f"{cumpl}%", fs=8, bold=True,
                   color=C_GREEN if cumpl >= 90 else C_AMBER),
            ]], colWidths=[2.2*cm, MW / len(rep_turnos) - 4.5*cm, 1.2*cm])],
        ]

        card = Table(card_rows, colWidths=[MW / len(rep_turnos) - 0.5 * cm])
        card.setStyle(TableStyle([
            ("BACKGROUND",    (0, 0), (-1, -1), bg),
            ("TOPPADDING",    (0, 0), (-1, -1), 6),
            ("BOTTOMPADDING", (0, 0), (-1, -1), 6),
            ("LEFTPADDING",   (0, 0), (-1, -1), 10),
            ("RIGHTPADDING",  (0, 0), (-1, -1), 10),
            ("ROWBACKGROUNDS",(0, 0), (-1, -1), [bg]),
            ("BOX", (0, 0), (-1, -1), 1.5, fg),
            ("ROUNDEDCORNERS", [6, 6, 6, 6]),
        ]))
        turno_cards.append(card)

    cw_t = [MW / len(rep_turnos)] * len(rep_turnos)
    t_turnos = Table([turno_cards], colWidths=cw_t)
    t_turnos.setStyle(TableStyle([
        ("ALIGN",         (0, 0), (-1, -1), "CENTER"),
        ("VALIGN",        (0, 0), (-1, -1), "TOP"),
        ("LEFTPADDING",   (0, 0), (-1, -1), 5),
        ("RIGHTPADDING",  (0, 0), (-1, -1), 5),
    ]))
    story.append(t_turnos)
    story.append(_sp(0.4))

    # Tabla detallada de turnos
    enc_t = [
        _p("Turno",        fs=8, bold=True, color=C_WHITE, align=TA_CENTER),
        _p("Operarios",    fs=8, bold=True, color=C_WHITE, align=TA_CENTER),
        _p("Rutas",        fs=8, bold=True, color=C_WHITE, align=TA_CENTER),
        _p("Escaneos",     fs=8, bold=True, color=C_WHITE, align=TA_CENTER),
        _p("Finalizadas",  fs=8, bold=True, color=C_WHITE, align=TA_CENTER),
        _p("Pendientes",   fs=8, bold=True, color=C_WHITE, align=TA_CENTER),
        _p("En Proceso",   fs=8, bold=True, color=C_WHITE, align=TA_CENTER),
        _p("Errores",      fs=8, bold=True, color=C_WHITE, align=TA_CENTER),
        _p("Eficiencia",   fs=8, bold=True, color=C_WHITE, align=TA_CENTER),
        _p("Cumplimiento", fs=8, bold=True, color=C_WHITE, align=TA_CENTER),
    ]
    td_data = [enc_t]
    td_extra = []
    for idx, (tid, t) in enumerate(rep_turnos.items()):
        efic  = t.get("eficiencia", 0)
        cumpl = t.get("cumplimiento", 0)
        fg, bg = TURNO_COLORS.get(tid, (C_SLATE, C_SLATE_L))
        td_data.append([
            _p(t["info"].get("nombre", tid), fs=10, bold=True, color=fg, align=TA_CENTER),
            _p(str(t.get("operarios",0)), fs=9, align=TA_CENTER),
            _p(str(t.get("rutas",0)),     fs=9, align=TA_CENTER),
            _p(str(t.get("escaneos",0)),  fs=10, bold=True, color=fg, align=TA_CENTER),
            _p(str(t.get("finalizadas",0)), fs=9, color=C_GREEN, align=TA_CENTER),
            _p(str(t.get("pendientes",0)),  fs=9, color=C_AMBER, align=TA_CENTER),
            _p(str(t.get("en_proceso",0)),  fs=9, color=C_BLUE,  align=TA_CENTER),
            _p(str(t.get("errores",0)), fs=9,
               color=C_RED if t.get("errores",0)>0 else C_GREEN, align=TA_CENTER),
            _p(f"{efic}%", fs=9, bold=True,
               color=C_GREEN if efic>=95 else C_AMBER if efic>=80 else C_RED, align=TA_CENTER),
            _p(f"{cumpl}%", fs=9, bold=True,
               color=C_GREEN if cumpl>=90 else C_AMBER, align=TA_CENTER),
        ])
        td_extra.extend([
            ("BACKGROUND", (0, idx+1), (0, idx+1), bg),
            ("TOPPADDING",    (0, idx+1), (-1, idx+1), 8),
            ("BOTTOMPADDING", (0, idx+1), (-1, idx+1), 8),
        ])

    cw_td = [2.2*cm, 1.8*cm, 1.6*cm, 2.2*cm, 2.2*cm, 2.2*cm, 2.2*cm, 1.8*cm, 2.3*cm, 2.4*cm]
    t_td = Table(td_data, colWidths=cw_td, repeatRows=1)
    t_td.setStyle(_ts(_th(C_NAVY), _tb(), _tg(), td_extra))
    story.append(t_td)

    # ── ④ RANKING OPERARIOS ───────────────────────────────────────
    story.append(PageBreak())
    story.extend(_section("Ranking de Operarios por Desempeño", C_VIOLET, ""))

    MEDALLAS = {0: "Oro", 1: "Plata", 2: "Bronce"}
    COLOR_MEDALLA = {0: C_GOLD, 1: C_SILVER, 2: C_BRONZE}

    enc_op = [
        _p("#",             fs=8, bold=True, color=C_WHITE, align=TA_CENTER),
        _p("Operario",      fs=8, bold=True, color=C_WHITE, align=TA_LEFT),
        _p("Turno",         fs=8, bold=True, color=C_WHITE, align=TA_CENTER),
        _p("Ruta",          fs=8, bold=True, color=C_WHITE, align=TA_CENTER),
        _p("Escaneos",      fs=8, bold=True, color=C_WHITE, align=TA_CENTER),
        _p("Errores",       fs=8, bold=True, color=C_WHITE, align=TA_CENTER),
        _p("Eficiencia",    fs=8, bold=True, color=C_WHITE, align=TA_CENTER),
        _p("Cumplimiento",  fs=8, bold=True, color=C_WHITE, align=TA_CENTER),
        _p("Estado",        fs=8, bold=True, color=C_WHITE, align=TA_CENTER),
    ]
    op_data  = [enc_op]
    op_extra = []

    for idx, op in enumerate(rep_operarios[:15]):
        efic  = op.get("eficiencia", 0)
        cumpl = op.get("cumplimiento", 0)
        est   = op.get("estado", "–")
        tid   = op.get("turno", "")
        fg_t, bg_t = TURNO_COLORS.get(tid, (C_SLATE, C_SLATE_L))

        # Color del número de posición
        c_pos = COLOR_MEDALLA.get(idx, C_SLATE)
        pos_txt = ("1ro" if idx==0 else "2do" if idx==1 else "3ro" if idx==2 else str(idx+1))

        est_map = {
            "finalizada": ("Finalizada", C_GREEN),
            "en_proceso": ("En proceso", C_BLUE),
            "pendiente":  ("Pendiente",  C_AMBER),
            "sin ruta":   ("Sin ruta",   C_SLATE),
        }
        est_lbl, est_col = est_map.get(est, (est, C_SLATE))

        turno_nombre = rep_turnos.get(tid, {}).get("info", {}).get("nombre", tid) if tid else "–"

        op_data.append([
            _p(pos_txt, fs=9, bold=True, color=c_pos, align=TA_CENTER),
            _p(op.get("nombre", op.get("username", "")), fs=8,
               bold=(idx < 3), align=TA_LEFT),
            _p(turno_nombre, fs=8, bold=True, color=fg_t, align=TA_CENTER),
            _p(op.get("ruta", "–"), fs=8, align=TA_CENTER),
            _p(str(op.get("escaneos", 0)), fs=9, bold=True,
               color=C_AMBER, align=TA_CENTER),
            _p(str(op.get("errores", 0)), fs=8,
               color=C_RED if op.get("errores",0)>0 else C_GREEN, align=TA_CENTER),
            _p(f"{efic}%", fs=9, bold=True,
               color=C_GREEN if efic>=95 else C_AMBER if efic>=80 else C_RED,
               align=TA_CENTER),
            _p(f"{cumpl}%", fs=9, bold=True,
               color=C_GREEN if cumpl>=90 else C_AMBER, align=TA_CENTER),
            _p(est_lbl, fs=7, bold=True, color=est_col, align=TA_CENTER),
        ])

        # Resaltar top 3
        if idx < 3:
            bg_row = [C_AMBER_L, C_SLATE_L, colors.HexColor("#FFF7ED")][idx]
            op_extra.append(("BACKGROUND", (0, idx+1), (-1, idx+1), bg_row))
            op_extra.append(("FONTNAME",   (0, idx+1), (-1, idx+1), "Helvetica-Bold"))

        # Color turno en columna 3
        op_extra.append(("BACKGROUND", (2, idx+1), (2, idx+1), bg_t))

    cw_op = [1.2*cm, 4.5*cm, 2.2*cm, 1.5*cm, 2.0*cm, 1.8*cm, 2.4*cm, 2.4*cm, 2.4*cm]
    t_op = Table(op_data, colWidths=cw_op, repeatRows=1)
    t_op.setStyle(_ts(_th(C_VIOLET), _tb(), _tg(), op_extra))
    story.append(t_op)

    # ── ⑤ ESTADO DE RUTAS ─────────────────────────────────────────
    story.append(PageBreak())
    story.extend(_section("Estado de Rutas Activas en Tiempo Real", C_BLUE, ""))

    enc_r = [
        _p("Ruta",      fs=8, bold=True, color=C_WHITE, align=TA_CENTER),
        _p("Droguería", fs=8, bold=True, color=C_WHITE, align=TA_LEFT),
        _p("Ciudad",    fs=8, bold=True, color=C_WHITE, align=TA_CENTER),
        _p("Operario",  fs=8, bold=True, color=C_WHITE, align=TA_CENTER),
        _p("Estado",    fs=8, bold=True, color=C_WHITE, align=TA_CENTER),
        _p("Escaneos",  fs=8, bold=True, color=C_WHITE, align=TA_CENTER),
        _p("Total",     fs=8, bold=True, color=C_WHITE, align=TA_CENTER),
        _p("Avance",    fs=8, bold=True, color=C_WHITE, align=TA_CENTER),
        _p("Barra",     fs=8, bold=True, color=C_WHITE, align=TA_CENTER),
        _p("Errores",   fs=8, bold=True, color=C_WHITE, align=TA_CENTER),
        _p("Duración",  fs=8, bold=True, color=C_WHITE, align=TA_CENTER),
    ]
    r_data  = [enc_r]
    r_extra = []

    for i, (rid, r) in enumerate(sorted(rutas.items())):
        sell_act = r.get("selladas_actual", 0)
        sell_tot = r.get("selladas_total", 0)
        pct      = round((sell_act / sell_tot) * 100, 1) if sell_tot > 0 else 0
        est      = r.get("estado", "pendiente")
        err      = r.get("errores", 0)

        est_map_r = {
            "finalizada": ("Finalizada", C_GREEN,  C_GREEN_L),
            "en_proceso": ("En proceso", C_BLUE,   C_BLUE_L),
            "pendiente":  ("Pendiente",  C_AMBER,  C_AMBER_L),
        }
        est_lbl, est_col, est_bg = est_map_r.get(est, (est, C_SLATE, C_SLATE_L))
        pct_col = C_GREEN if pct >= 100 else C_AMBER if pct >= 50 else C_RED

        barra_w = 55  # pts → ajusta si cambias colWidths
        r_data.append([
            _p(rid,                           fs=9, bold=True, color=C_AMBER, align=TA_CENTER),
            _p(r.get("drogeria","")[:22],     fs=8, align=TA_LEFT),
            _p(r.get("ciudad","")[:10],       fs=7, color=C_SLATE, align=TA_CENTER),
            _p(r.get("usuario","–") or "–",   fs=8, align=TA_CENTER),
            _p(est_lbl, fs=8, bold=True, color=est_col, align=TA_CENTER),
            _p(str(sell_act),  fs=9, bold=True, color=C_AMBER, align=TA_CENTER),
            _p(str(sell_tot),  fs=8, color=C_SLATE, align=TA_CENTER),
            _p(f"{pct}%", fs=9, bold=True, color=pct_col, align=TA_CENTER),
            _barra(pct, w=barra_w, h=7),
            _p(str(err), fs=8, color=C_RED if err > 0 else C_GREEN, align=TA_CENTER),
            _p(r.get("duracion","–") or "–",  fs=7, color=C_SLATE, align=TA_CENTER),
        ])
        r_extra.append(("BACKGROUND", (4, i+1), (4, i+1), est_bg))

    cw_r = [1.3*cm, 5.0*cm, 2.0*cm, 2.0*cm, 2.2*cm, 1.8*cm, 1.6*cm, 1.6*cm, 2.2*cm, 1.5*cm, 2.0*cm]
    t_r = Table(r_data, colWidths=cw_r, repeatRows=1)
    t_r.setStyle(_ts(_th(C_BLUE), _tb(), _tg(), r_extra))
    story.append(t_r)

    # ── ⑥ NOVEDADES ───────────────────────────────────────────────
    if solicitudes:
        story.append(_sp(0.4))
        story.extend(_section("Novedades e Incidencias Reportadas", C_VIOLET, ""))

        nov_pend  = sum(1 for s in solicitudes if s.get("estado") == "pendiente")
        nov_apro  = sum(1 for s in solicitudes if s.get("estado") == "aprobada")
        nov_rech  = sum(1 for s in solicitudes if s.get("estado") == "rechazada")

        resumen_nov_cells = [
            Table([[_p(str(len(solicitudes)), fs=16, bold=True, color=C_SLATE,  align=TA_CENTER)],
                   [_p("Total",      fs=7,  color=C_SLATE, align=TA_CENTER)]], colWidths=[MW/4-0.2*cm]),
            Table([[_p(str(nov_pend), fs=16, bold=True, color=C_AMBER,  align=TA_CENTER)],
                   [_p("Pendientes", fs=7,  color=C_SLATE, align=TA_CENTER)]], colWidths=[MW/4-0.2*cm]),
            Table([[_p(str(nov_apro), fs=16, bold=True, color=C_GREEN,  align=TA_CENTER)],
                   [_p("Aprobadas",  fs=7,  color=C_SLATE, align=TA_CENTER)]], colWidths=[MW/4-0.2*cm]),
            Table([[_p(str(nov_rech), fs=16, bold=True, color=C_RED,    align=TA_CENTER)],
                   [_p("Rechazadas", fs=7,  color=C_SLATE, align=TA_CENTER)]], colWidths=[MW/4-0.2*cm]),
        ]
        for cell, bg in zip(resumen_nov_cells, [C_SLATE_L, C_AMBER_L, C_GREEN_L, C_RED_L]):
            cell.setStyle(TableStyle([
                ("BACKGROUND",    (0, 0), (-1, -1), bg),
                ("TOPPADDING",    (0, 0), (-1, -1), 8),
                ("BOTTOMPADDING", (0, 0), (-1, -1), 8),
                ("ALIGN",         (0, 0), (-1, -1), "CENTER"),
            ]))

        t_nov_res = Table([resumen_nov_cells], colWidths=[MW/4]*4)
        t_nov_res.setStyle(TableStyle([
            ("ALIGN",  (0, 0), (-1, -1), "CENTER"),
            ("LEFTPADDING",  (0, 0), (-1, -1), 3),
            ("RIGHTPADDING", (0, 0), (-1, -1), 3),
        ]))
        story.append(t_nov_res)
        story.append(_sp(0.25))

        TIPO_L = {
            "no_encontrado": "No encontrado",
            "dano":          "Dano",
            "faltante":      "Faltante",
            "otro":          "Otro",
        }
        enc_n = [
            _p("Fecha/Hora",   fs=8, bold=True, color=C_WHITE, align=TA_CENTER),
            _p("Ruta",         fs=8, bold=True, color=C_WHITE, align=TA_CENTER),
            _p("Operario",     fs=8, bold=True, color=C_WHITE, align=TA_CENTER),
            _p("Tipo",         fs=8, bold=True, color=C_WHITE, align=TA_CENTER),
            _p("Estado",       fs=8, bold=True, color=C_WHITE, align=TA_CENTER),
            _p("Observacion",  fs=8, bold=True, color=C_WHITE, align=TA_LEFT),
        ]
        n_data  = [enc_n]
        n_extra = []

        for i, s in enumerate(list(reversed(solicitudes))[:18]):
            est_n = s.get("estado", "pendiente")
            est_map_n = {
                "pendiente": ("Pendiente", C_AMBER),
                "aprobada":  ("Aprobada",  C_GREEN),
                "rechazada": ("Rechazada", C_RED),
            }
            et, ec = est_map_n.get(est_n, (est_n, C_SLATE))

            n_data.append([
                _p(f"{s.get('fecha','')}\n{s.get('hora','')}",
                   fs=7, align=TA_CENTER),
                _p(s.get("ruta_id", ""), fs=8, bold=True, color=C_AMBER, align=TA_CENTER),
                _p(s.get("usuario", ""), fs=8, align=TA_CENTER),
                _p(TIPO_L.get(s.get("tipo",""), s.get("tipo","")), fs=7, align=TA_CENTER),
                _p(et, fs=8, bold=True, color=ec, align=TA_CENTER),
                _p((s.get("observacion","") or "")[:65], fs=7, align=TA_LEFT),
            ])
            n_extra.append(("BACKGROUND", (4, i+1), (4, i+1),
                            C_AMBER_L if est_n=="pendiente" else
                            C_GREEN_L if est_n=="aprobada" else C_RED_L))

        cw_n = [2.5*cm, 1.5*cm, 2.5*cm, 2.4*cm, 2.0*cm, 8.0*cm]
        t_n = Table(n_data, colWidths=cw_n, repeatRows=1)
        t_n.setStyle(_ts(_th(C_VIOLET), _tb(), _tg(), n_extra))
        story.append(t_n)

    # ── ⑦ CIERRE ──────────────────────────────────────────────────
    story.append(_sp(0.5))
    story.append(_hr(C_BRAND, thickness=2))
    story.append(_sp(0.2))
    story.append(_p(
        f"© 2026 Nelson Lopez  ·  Coopidrogas — Cooperativa Nacional de Droguistas Detallistas  "
        f"·  Sistema de Control de Selladas v2.0.0  ·  Bogotá, Colombia  ·  {fecha_gen}",
        fs=7, italic=True, color=C_SLATE, align=TA_CENTER,
    ))

    # ── Construir ─────────────────────────────────────────────────
    doc.build(story, onFirstPage=on_page, onLaterPages=on_page)
    buf.seek(0)
    return buf


# ══════════════════════════════════════════════════════════════════
#  PRUEBA LOCAL (ejecuta: python exportar_pdf_mejorado.py)
# ══════════════════════════════════════════════════════════════════
if __name__ == "__main__":
    # Datos de prueba mínimos
    kpis_test = {
        "escaneos": 142, "cumplimiento": 68.4, "eficiencia": 100.0,
        "errores": 0, "operarios_activos": 3, "novedades_pend": 1,
        "total": 8, "finalizadas": 1, "en_proceso": 3, "pendientes": 4,
        "total_novedades": 1,
    }
    turnos_test = {
        "henry":  {"info":{"nombre":"Henry","badge":"badge-orange"},
                   "operarios":2,"rutas":3,"escaneos":62,"errores":0,
                   "finalizadas":1,"pendientes":1,"en_proceso":1,
                   "selladas_total":120,"eficiencia":100.0,"cumplimiento":51.7},
        "german": {"info":{"nombre":"German","badge":"badge-blue"},
                   "operarios":2,"rutas":2,"escaneos":48,"errores":0,
                   "finalizadas":0,"pendientes":2,"en_proceso":2,
                   "selladas_total":80,"eficiencia":100.0,"cumplimiento":60.0},
        "jhonny": {"info":{"nombre":"Jhonny","badge":"badge-green"},
                   "operarios":2,"rutas":3,"escaneos":32,"errores":0,
                   "finalizadas":0,"pendientes":1,"en_proceso":2,
                   "selladas_total":100,"eficiencia":100.0,"cumplimiento":32.0},
    }
    ops_test = [
        {"username":"operario1","nombre":"Operario 1","turno":"henry","ruta":"R18",
         "escaneos":62,"errores":0,"novedades":0,"eficiencia":100.0,"cumplimiento":100.0,"estado":"finalizada"},
        {"username":"operario2","nombre":"Operario 2","turno":"german","ruta":"R19",
         "escaneos":28,"errores":0,"novedades":0,"eficiencia":100.0,"cumplimiento":70.0,"estado":"en_proceso"},
        {"username":"operario3","nombre":"Operario 3","turno":"jhonny","ruta":"R20",
         "escaneos":20,"errores":0,"novedades":0,"eficiencia":100.0,"cumplimiento":50.0,"estado":"en_proceso"},
    ]
    rutas_test = {
        "R18": {"drogeria":"LAS VILLAS","ciudad":"Bogota","usuario":"operario1",
                "estado":"finalizada","selladas_actual":30,"selladas_total":30,
                "errores":0,"inicio":"07:42","fin":"07:45","duracion":"3m 2s"},
        "R19": {"drogeria":"DROGUERIA CENTRAL","ciudad":"Bogota","usuario":"operario2",
                "estado":"en_proceso","selladas_actual":4,"selladas_total":20,
                "errores":0,"inicio":"08:22","fin":None,"duracion":None},
        "R20": {"drogeria":"FARMACIA NORTE","ciudad":"Bogota","usuario":"operario3",
                "estado":"pendiente","selladas_actual":0,"selladas_total":20,
                "errores":0,"inicio":None,"fin":None,"duracion":None},
    }
    solicitudes_test = [
        {"id":"5DCC","usuario":"admin","ruta_id":"R23","tipo":"no_encontrado",
         "accion":"esperar","observacion":"No se encuentra la sellada",
         "hora":"19:33","fecha":"2026-05-12","estado":"aprobada",
         "admin_nota":"Se autoriza despacho con rotulo manual"},
    ]

    buf = exportar_dashboard_pdf(
        kpis_test, turnos_test, ops_test, rutas_test, solicitudes_test
    )

    out_path = "/home/claude/dashboard_mejorado.pdf"
    with open(out_path, "wb") as f:
        f.write(buf.read())
    print(f"PDF generado: {out_path}  ({os.path.getsize(out_path):,} bytes)")