"""
Servicio de generación de PDF con ReportLab.
Produce reportes profesionales para rutas y sesiones de escaneo.
"""
import io
from datetime import datetime

from reportlab.lib import colors
from reportlab.lib.pagesizes import A4, landscape
from reportlab.lib.styles import getSampleStyleSheet, ParagraphStyle
from reportlab.lib.units import cm, mm
from reportlab.lib.enums import TA_CENTER, TA_LEFT, TA_RIGHT
from reportlab.platypus import (
    SimpleDocTemplate, Paragraph, Spacer, Table, TableStyle,
    HRFlowable, KeepTogether, PageBreak,
)
from reportlab.pdfbase import pdfmetrics
from reportlab.pdfbase.ttfonts import TTFont
from reportlab.graphics.shapes import Drawing, Rect, String
from reportlab.graphics import renderPDF

# ── Paleta corporativa ────────────────────────────────────────────────────────
AZUL_OSCURO  = colors.HexColor("#0F2A4A")
AZUL_MEDIO   = colors.HexColor("#1A4A7A")
AZUL_CLARO   = colors.HexColor("#2E86C1")
ACENTO       = colors.HexColor("#F39C12")
VERDE        = colors.HexColor("#27AE60")
ROJO         = colors.HexColor("#E74C3C")
GRIS_CLARO   = colors.HexColor("#F4F6F9")
GRIS_MEDIO   = colors.HexColor("#BDC3C7")
BLANCO       = colors.white
NEGRO        = colors.HexColor("#1A1A2E")


def _header_footer(canvas, doc, empresa="LogísticaApp", ruta_nombre=""):
    """Dibuja encabezado y pie de página en cada hoja."""
    canvas.saveState()
    w, h = doc.pagesize

    # ── Franja superior ──────────────────────────────────────────────────────
    canvas.setFillColor(AZUL_OSCURO)
    canvas.rect(0, h - 2*cm, w, 2*cm, fill=1, stroke=0)

    # Logo textual
    canvas.setFillColor(BLANCO)
    canvas.setFont("Helvetica-Bold", 14)
    canvas.drawString(1.5*cm, h - 1.3*cm, "▣  LogísticaApp")

    # Nombre de ruta en encabezado
    canvas.setFont("Helvetica", 9)
    canvas.setFillColor(GRIS_MEDIO)
    canvas.drawRightString(w - 1.5*cm, h - 0.9*cm, ruta_nombre)

    # ── Línea acento ─────────────────────────────────────────────────────────
    canvas.setFillColor(ACENTO)
    canvas.rect(0, h - 2.15*cm, w, 0.15*cm, fill=1, stroke=0)

    # ── Pie de página ────────────────────────────────────────────────────────
    canvas.setFillColor(AZUL_OSCURO)
    canvas.rect(0, 0, w, 1.2*cm, fill=1, stroke=0)

    canvas.setFillColor(GRIS_MEDIO)
    canvas.setFont("Helvetica", 7.5)
    fecha_str = datetime.now().strftime("%d/%m/%Y %H:%M")
    canvas.drawString(1.5*cm, 0.42*cm, f"Generado: {fecha_str}  |  Sistema de Gestión Logística")
    canvas.drawRightString(w - 1.5*cm, 0.42*cm, f"Página {doc.page}")

    canvas.restoreState()


def generar_reporte_sesion(sesion, tabla_comparativa: list) -> bytes:
    """
    Genera el PDF completo de una sesión de escaneo.
    Retorna los bytes del PDF.
    """
    buffer = io.BytesIO()
    doc = SimpleDocTemplate(
        buffer,
        pagesize=A4,
        leftMargin=1.5*cm,
        rightMargin=1.5*cm,
        topMargin=2.8*cm,
        bottomMargin=2*cm,
        title=f"Reporte Sesión #{sesion.id}",
        author="LogísticaApp",
        subject=f"Ruta {sesion.ruta.nombre}",
    )

    ruta_nombre = f"Ruta: {sesion.ruta.nombre}"
    styles = _build_styles()
    story = []

    # ── Bloque de título ───────────────────────────────────────────────────
    story.append(Spacer(1, 0.5*cm))
    story.append(Paragraph("REPORTE DE ESCANEO", styles["titulo_principal"]))
    story.append(Paragraph(sesion.ruta.nombre.upper(), styles["subtitulo"]))
    story.append(HRFlowable(width="100%", thickness=2, color=ACENTO, spaceAfter=0.4*cm))

    # ── Tarjetas de resumen ────────────────────────────────────────────────
    story.append(_tabla_resumen(sesion, styles))
    story.append(Spacer(1, 0.6*cm))

    # ── Tabla comparativa ──────────────────────────────────────────────────
    story.append(Paragraph("TABLA COMPARATIVA DE ESCANEOS", styles["seccion"]))
    story.append(Spacer(1, 0.2*cm))
    story.append(_tabla_comparativa_pdf(tabla_comparativa, styles))
    story.append(Spacer(1, 0.6*cm))

    # ── Totales ────────────────────────────────────────────────────────────
    story.append(_tabla_totales(sesion, styles))
    story.append(Spacer(1, 0.6*cm))

    # ── Errores ────────────────────────────────────────────────────────────
    errores = list(sesion.errores_sesion.all())
    if errores:
        story.append(Paragraph("ERRORES DETECTADOS", styles["seccion"]))
        story.append(Spacer(1, 0.2*cm))
        story.append(_tabla_errores(errores, styles))
        story.append(Spacer(1, 0.6*cm))

    # ── Observaciones ──────────────────────────────────────────────────────
    story.append(_bloque_observaciones(sesion, styles))

    # ── Estado final ───────────────────────────────────────────────────────
    story.append(Spacer(1, 0.4*cm))
    story.append(_estado_final(sesion, styles))

    doc.build(
        story,
        onFirstPage=lambda c, d: _header_footer(c, d, ruta_nombre=ruta_nombre),
        onLaterPages=lambda c, d: _header_footer(c, d, ruta_nombre=ruta_nombre),
    )
    return buffer.getvalue()


# ── Builders de secciones ─────────────────────────────────────────────────────

def _tabla_resumen(sesion, styles) -> Table:
    hora_inicio = sesion.hora_inicio.strftime("%d/%m/%Y %H:%M") if sesion.hora_inicio else "—"
    hora_fin = sesion.hora_fin.strftime("%d/%m/%Y %H:%M") if sesion.hora_fin else "En progreso"
    duracion = f"{sesion.duracion_minutos} min" if sesion.duracion_minutos else "—"

    data = [
        [
            _celda_info("ID SESIÓN", f"#{sesion.id:04d}", styles),
            _celda_info("RUTA", sesion.ruta.nombre, styles),
            _celda_info("OPERARIO", sesion.operario.nombre, styles),
        ],
        [
            _celda_info("INICIO", hora_inicio, styles),
            _celda_info("FINALIZACIÓN", hora_fin, styles),
            _celda_info("DURACIÓN", duracion, styles),
        ],
    ]
    t = Table(data, colWidths=["33%", "33%", "34%"])
    t.setStyle(TableStyle([
        ("BACKGROUND", (0, 0), (-1, -1), GRIS_CLARO),
        ("ROWBACKGROUND", (0, 1), (-1, 1), colors.white),
        ("BOX", (0, 0), (-1, -1), 0.5, GRIS_MEDIO),
        ("INNERGRID", (0, 0), (-1, -1), 0.5, GRIS_MEDIO),
        ("TOPPADDING", (0, 0), (-1, -1), 8),
        ("BOTTOMPADDING", (0, 0), (-1, -1), 8),
        ("LEFTPADDING", (0, 0), (-1, -1), 10),
    ]))
    return t


def _celda_info(etiqueta: str, valor: str, styles) -> list:
    return [
        Paragraph(etiqueta, styles["etiqueta_celda"]),
        Paragraph(str(valor), styles["valor_celda"]),
    ]


def _tabla_comparativa_pdf(tabla: list, styles) -> Table:
    ENCABEZADO = [
        Paragraph("CÓDIGO", styles["th"]),
        Paragraph("DESCRIPCIÓN", styles["th"]),
        Paragraph("EST. ESPERADO", styles["th"]),
        Paragraph("EST. ESCANEADO", styles["th"]),
        Paragraph("HORA", styles["th"]),
        Paragraph("DIFERENCIA", styles["th"]),
        Paragraph("RESULTADO", styles["th"]),
    ]
    data = [ENCABEZADO]

    colores_resultado = {
        "correcto": VERDE,
        "error": ROJO,
        "pendiente": colors.HexColor("#F39C12"),
        "advertencia": colors.HexColor("#8E44AD"),
    }

    style_cmds = [
        ("BACKGROUND", (0, 0), (-1, 0), AZUL_OSCURO),
        ("TEXTCOLOR", (0, 0), (-1, 0), BLANCO),
        ("FONTNAME", (0, 0), (-1, 0), "Helvetica-Bold"),
        ("FONTSIZE", (0, 0), (-1, 0), 8),
        ("TOPPADDING", (0, 0), (-1, 0), 8),
        ("BOTTOMPADDING", (0, 0), (-1, 0), 8),
        ("ROWBACKGROUND", (0, 1), (-1, -1), colors.white),
        ("ROWBACKGROUND", (0, 2), (-1, -2), GRIS_CLARO),
        ("FONTSIZE", (0, 1), (-1, -1), 7.5),
        ("TOPPADDING", (0, 1), (-1, -1), 5),
        ("BOTTOMPADDING", (0, 1), (-1, -1), 5),
        ("LEFTPADDING", (0, 0), (-1, -1), 6),
        ("RIGHTPADDING", (0, 0), (-1, -1), 6),
        ("BOX", (0, 0), (-1, -1), 0.5, GRIS_MEDIO),
        ("INNERGRID", (0, 0), (-1, -1), 0.3, GRIS_MEDIO),
        ("VALIGN", (0, 0), (-1, -1), "MIDDLE"),
    ]

    for i, fila in enumerate(tabla, start=1):
        resultado = fila.get("resultado", "correcto")
        color_badge = colores_resultado.get(resultado, GRIS_MEDIO)
        badge_text = resultado.upper()

        # Alternar filas
        if i % 2 == 0:
            style_cmds.append(("BACKGROUND", (0, i), (-1, i), GRIS_CLARO))

        # Resaltar errores
        if resultado == "error":
            style_cmds.append(("BACKGROUND", (0, i), (-1, i), colors.HexColor("#FEF0F0")))
            style_cmds.append(("TEXTCOLOR", (0, i), (0, i), ROJO))
        elif resultado == "pendiente":
            style_cmds.append(("BACKGROUND", (0, i), (-1, i), colors.HexColor("#FFFBF0")))

        data.append([
            Paragraph(f"<b>{fila['codigo']}</b>", styles["td_code"]),
            Paragraph(fila.get("descripcion", "—")[:40], styles["td"]),
            Paragraph(fila.get("estado_esperado", "—"), styles["td_centro"]),
            Paragraph(fila.get("estado_escaneado", "—"), styles["td_centro"]),
            Paragraph(fila.get("hora_escaneo", "—"), styles["td_centro"]),
            Paragraph(fila.get("diferencia", "—")[:45], styles["td_small"]),
            Paragraph(badge_text, _badge_style(resultado)),
        ])

    t = Table(
        data,
        colWidths=[2.5*cm, 4*cm, 2.3*cm, 2.5*cm, 1.8*cm, 3.5*cm, 2.4*cm],
        repeatRows=1,
    )
    t.setStyle(TableStyle(style_cmds))
    return t


def _badge_style(resultado: str) -> ParagraphStyle:
    colores_bg = {
        "correcto": "#27AE60",
        "error": "#E74C3C",
        "pendiente": "#F39C12",
        "advertencia": "#8E44AD",
    }
    bg = colores_bg.get(resultado, "#95A5A6")
    return ParagraphStyle(
        f"badge_{resultado}",
        fontName="Helvetica-Bold",
        fontSize=6.5,
        textColor=colors.white,
        backColor=colors.HexColor(bg),
        alignment=TA_CENTER,
        borderPadding=(2, 4, 2, 4),
        leading=10,
    )


def _tabla_totales(sesion, styles) -> Table:
    pct = sesion.porcentaje_completado

    data = [
        [
            Paragraph("RESUMEN DE TOTALES", styles["seccion_inline"]),
            "", "", "",
        ],
        [
            _stat_box("Total Esperadas", str(sesion.total_esperadas), AZUL_CLARO, styles),
            _stat_box("Total Escaneadas", str(sesion.total_escaneadas), AZUL_MEDIO, styles),
            _stat_box("Correctas", str(sesion.total_correctas), VERDE, styles),
            _stat_box("Errores", str(sesion.total_errores), ROJO if sesion.total_errores > 0 else GRIS_MEDIO, styles),
        ],
        [
            Paragraph(f"Completitud: {pct}%", styles["completitud"]),
            "", "", "",
        ],
    ]
    t = Table(data, colWidths=["25%", "25%", "25%", "25%"])
    t.setStyle(TableStyle([
        ("SPAN", (0, 0), (-1, 0)),
        ("SPAN", (0, 2), (-1, 2)),
        ("BACKGROUND", (0, 0), (-1, 0), AZUL_OSCURO),
        ("TEXTCOLOR", (0, 0), (-1, 0), BLANCO),
        ("ALIGN", (0, 0), (-1, -1), "CENTER"),
        ("VALIGN", (0, 0), (-1, -1), "MIDDLE"),
        ("TOPPADDING", (0, 0), (-1, -1), 6),
        ("BOTTOMPADDING", (0, 0), (-1, -1), 6),
        ("BOX", (0, 0), (-1, -1), 1, AZUL_OSCURO),
        ("INNERGRID", (0, 1), (-1, 1), 0.5, GRIS_MEDIO),
        ("BACKGROUND", (0, 2), (-1, 2), GRIS_CLARO),
    ]))
    return t


def _stat_box(label, value, color, styles):
    return [
        Paragraph(label, styles["stat_label"]),
        Paragraph(value, _stat_value_style(color)),
    ]


def _stat_value_style(color) -> ParagraphStyle:
    return ParagraphStyle(
        "stat_val",
        fontName="Helvetica-Bold",
        fontSize=22,
        textColor=color,
        alignment=TA_CENTER,
        leading=26,
    )


def _tabla_errores(errores, styles) -> Table:
    ETIQUETAS = {
        "cubeta_duplicada": "Duplicada",
        "cubeta_no_registrada": "No Registrada",
        "codigo_invalido": "Código Inválido",
        "cubeta_fuera_de_ruta": "Fuera de Ruta",
        "diferencia_estado": "Diferencia",
        "escaneo_incompleto": "Incompleto",
    }

    data = [[
        Paragraph("#", styles["th"]),
        Paragraph("TIPO ERROR", styles["th"]),
        Paragraph("CÓDIGO", styles["th"]),
        Paragraph("DESCRIPCIÓN", styles["th"]),
        Paragraph("HORA", styles["th"]),
    ]]

    for i, err in enumerate(errores, 1):
        data.append([
            Paragraph(str(i), styles["td_centro"]),
            Paragraph(ETIQUETAS.get(err.tipo_error, err.tipo_error), styles["td_error"]),
            Paragraph(err.codigo_involucrado or "—", styles["td_code"]),
            Paragraph(err.descripcion or "—", styles["td_small"]),
            Paragraph(err.hora_error.strftime("%H:%M:%S") if err.hora_error else "—", styles["td_centro"]),
        ])

    t = Table(data, colWidths=[0.8*cm, 3.2*cm, 3*cm, 8*cm, 2*cm], repeatRows=1)
    t.setStyle(TableStyle([
        ("BACKGROUND", (0, 0), (-1, 0), ROJO),
        ("TEXTCOLOR", (0, 0), (-1, 0), BLANCO),
        ("FONTNAME", (0, 0), (-1, 0), "Helvetica-Bold"),
        ("FONTSIZE", (0, 0), (-1, 0), 8),
        ("FONTSIZE", (0, 1), (-1, -1), 7.5),
        ("BACKGROUND", (0, 1), (-1, -1), colors.HexColor("#FEF0F0")),
        ("ROWBACKGROUND", (0, 2), (-1, -2), colors.white),
        ("BOX", (0, 0), (-1, -1), 0.5, ROJO),
        ("INNERGRID", (0, 0), (-1, -1), 0.3, colors.HexColor("#FADBD8")),
        ("TOPPADDING", (0, 0), (-1, -1), 5),
        ("BOTTOMPADDING", (0, 0), (-1, -1), 5),
        ("LEFTPADDING", (0, 0), (-1, -1), 6),
        ("VALIGN", (0, 0), (-1, -1), "MIDDLE"),
    ]))
    return t


def _bloque_observaciones(sesion, styles) -> Table:
    obs = sesion.observaciones or "Sin observaciones registradas."
    data = [
        [Paragraph("OBSERVACIONES", styles["th"])],
        [Paragraph(obs, styles["td"])],
    ]
    t = Table(data, colWidths=["100%"])
    t.setStyle(TableStyle([
        ("BACKGROUND", (0, 0), (0, 0), AZUL_OSCURO),
        ("TEXTCOLOR", (0, 0), (0, 0), BLANCO),
        ("BACKGROUND", (0, 1), (0, 1), GRIS_CLARO),
        ("BOX", (0, 0), (-1, -1), 0.5, GRIS_MEDIO),
        ("TOPPADDING", (0, 0), (-1, -1), 8),
        ("BOTTOMPADDING", (0, 0), (-1, -1), 8),
        ("LEFTPADDING", (0, 0), (-1, -1), 10),
    ]))
    return t


def _estado_final(sesion, styles) -> Table:
    if sesion.total_errores == 0 and sesion.porcentaje_completado == 100:
        estado_txt = "✓  RUTA COMPLETADA SIN ERRORES"
        bg = VERDE
    elif sesion.total_errores > 0 and sesion.porcentaje_completado == 100:
        estado_txt = "⚠  RUTA COMPLETADA CON ERRORES"
        bg = colors.HexColor("#E67E22")
    else:
        estado_txt = "✗  RUTA INCOMPLETA"
        bg = ROJO

    data = [[Paragraph(estado_txt, styles["estado_final"])]]
    t = Table(data, colWidths=["100%"])
    t.setStyle(TableStyle([
        ("BACKGROUND", (0, 0), (-1, -1), bg),
        ("ALIGN", (0, 0), (-1, -1), "CENTER"),
        ("TOPPADDING", (0, 0), (-1, -1), 14),
        ("BOTTOMPADDING", (0, 0), (-1, -1), 14),
        ("ROUNDEDCORNERS", [4, 4, 4, 4]),
    ]))
    return t


# ── Estilos ───────────────────────────────────────────────────────────────────

def _build_styles() -> dict:
    base = getSampleStyleSheet()
    return {
        "titulo_principal": ParagraphStyle(
            "titulo_principal",
            fontName="Helvetica-Bold",
            fontSize=20,
            textColor=AZUL_OSCURO,
            alignment=TA_CENTER,
            spaceAfter=4,
            leading=24,
        ),
        "subtitulo": ParagraphStyle(
            "subtitulo",
            fontName="Helvetica",
            fontSize=12,
            textColor=AZUL_CLARO,
            alignment=TA_CENTER,
            spaceAfter=8,
            leading=16,
        ),
        "seccion": ParagraphStyle(
            "seccion",
            fontName="Helvetica-Bold",
            fontSize=10,
            textColor=AZUL_OSCURO,
            spaceBefore=6,
            spaceAfter=4,
            borderPadding=(0, 0, 4, 0),
        ),
        "seccion_inline": ParagraphStyle(
            "seccion_inline",
            fontName="Helvetica-Bold",
            fontSize=9,
            textColor=BLANCO,
            alignment=TA_CENTER,
        ),
        "etiqueta_celda": ParagraphStyle(
            "etiqueta_celda",
            fontName="Helvetica-Bold",
            fontSize=7,
            textColor=AZUL_MEDIO,
            spaceAfter=2,
        ),
        "valor_celda": ParagraphStyle(
            "valor_celda",
            fontName="Helvetica",
            fontSize=9,
            textColor=NEGRO,
            leading=12,
        ),
        "th": ParagraphStyle(
            "th",
            fontName="Helvetica-Bold",
            fontSize=8,
            textColor=BLANCO,
            alignment=TA_CENTER,
        ),
        "td": ParagraphStyle(
            "td",
            fontName="Helvetica",
            fontSize=7.5,
            textColor=NEGRO,
            leading=10,
        ),
        "td_code": ParagraphStyle(
            "td_code",
            fontName="Helvetica-Bold",
            fontSize=7.5,
            textColor=AZUL_OSCURO,
        ),
        "td_centro": ParagraphStyle(
            "td_centro",
            fontName="Helvetica",
            fontSize=7.5,
            alignment=TA_CENTER,
            textColor=NEGRO,
        ),
        "td_small": ParagraphStyle(
            "td_small",
            fontName="Helvetica",
            fontSize=7,
            textColor=NEGRO,
            leading=9,
        ),
        "td_error": ParagraphStyle(
            "td_error",
            fontName="Helvetica-Bold",
            fontSize=7.5,
            textColor=ROJO,
        ),
        "stat_label": ParagraphStyle(
            "stat_label",
            fontName="Helvetica",
            fontSize=7.5,
            textColor=GRIS_MEDIO,
            alignment=TA_CENTER,
        ),
        "completitud": ParagraphStyle(
            "completitud",
            fontName="Helvetica-Bold",
            fontSize=10,
            textColor=AZUL_OSCURO,
            alignment=TA_CENTER,
        ),
        "estado_final": ParagraphStyle(
            "estado_final",
            fontName="Helvetica-Bold",
            fontSize=13,
            textColor=BLANCO,
            alignment=TA_CENTER,
        ),
        "observaciones_body": ParagraphStyle(
            "obs_body",
            fontName="Helvetica",
            fontSize=8.5,
            textColor=NEGRO,
            leading=12,
        ),
    }