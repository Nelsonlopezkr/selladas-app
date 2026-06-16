from reportlab.lib.pagesizes import letter
from reportlab.platypus import SimpleDocTemplate, Paragraph, Spacer, PageBreak, Table, TableStyle, Image
from reportlab.lib.styles import getSampleStyleSheet, ParagraphStyle
from reportlab.lib.units import inch
from reportlab.lib import colors
from reportlab.lib.enums import TA_CENTER, TA_LEFT, TA_JUSTIFY

# Crear documento
doc = SimpleDocTemplate(
    "/home/claude/Guia_Reportes_Estadisticas.pdf",
    pagesize=letter,
    rightMargin=72,
    leftMargin=72,
    topMargin=72,
    bottomMargin=72
)

# Estilos
styles = getSampleStyleSheet()

# Estilo personalizado para título
title_style = ParagraphStyle(
    'CustomTitle',
    parent=styles['Heading1'],
    fontSize=24,
    textColor=colors.HexColor('#1E2761'),
    spaceAfter=30,
    alignment=TA_CENTER,
    fontName='Helvetica-Bold'
)

subtitle_style = ParagraphStyle(
    'CustomSubtitle',
    parent=styles['Heading2'],
    fontSize=18,
    textColor=colors.HexColor('#2C5F2D'),
    spaceAfter=12,
    spaceBefore=12,
    fontName='Helvetica-Bold'
)

heading3_style = ParagraphStyle(
    'CustomHeading3',
    parent=styles['Heading3'],
    fontSize=14,
    textColor=colors.HexColor('#065A82'),
    spaceAfter=10,
    spaceBefore=10,
    fontName='Helvetica-Bold'
)

normal_style = ParagraphStyle(
    'CustomNormal',
    parent=styles['Normal'],
    fontSize=11,
    spaceAfter=12,
    alignment=TA_JUSTIFY,
    fontName='Helvetica'
)

# Contenido del documento
story = []

# Portada
story.append(Spacer(1, 2*inch))
story.append(Paragraph("COOPIDROGAS", title_style))
story.append(Spacer(1, 0.3*inch))
story.append(Paragraph("Guía de Reportes y Estadísticas", subtitle_style))
story.append(Spacer(1, 0.2*inch))
story.append(Paragraph("Sistema de Control de Selladas", normal_style))
story.append(Spacer(1, 0.5*inch))
story.append(Paragraph("Versión 2.0.0 | Mayo 2026", normal_style))
story.append(PageBreak())

# Introducción
story.append(Paragraph("1. Introducción", title_style))
story.append(Paragraph(
    "Esta guía proporciona información detallada sobre cómo generar, interpretar y utilizar "
    "los reportes y estadísticas del sistema Coopidrogas. Los reportes son herramientas "
    "fundamentales para la toma de decisiones estratégicas y la optimización de operaciones.",
    normal_style
))
story.append(Spacer(1, 0.2*inch))

# Tipos de Reportes
story.append(Paragraph("2. Tipos de Reportes Disponibles", subtitle_style))

# 2.1 Reporte de Rutas
story.append(Paragraph("2.1 Reporte de Rutas y Entregas", heading3_style))
story.append(Paragraph(
    "Este reporte consolida información sobre el desempeño de las rutas de distribución. "
    "Incluye métricas clave como:",
    normal_style
))

rutas_data = [
    ['Métrica', 'Descripción', 'Utilidad'],
    ['Total de Rutas', 'Número total de rutas ejecutadas en el período', 'Medir volumen operativo'],
    ['Tasa de Éxito', 'Porcentaje de entregas exitosas vs total', 'Evaluar eficiencia general'],
    ['Tiempo Promedio', 'Duración media de las rutas', 'Optimizar planificación'],
    ['Entregas por Ruta', 'Promedio de entregas por ruta', 'Balancear carga de trabajo'],
    ['Cobertura Geográfica', 'Zonas atendidas en el período', 'Identificar áreas de expansión']
]

rutas_table = Table(rutas_data, colWidths=[1.8*inch, 2.5*inch, 2*inch])
rutas_table.setStyle(TableStyle([
    ('BACKGROUND', (0, 0), (-1, 0), colors.HexColor('#1E2761')),
    ('TEXTCOLOR', (0, 0), (-1, 0), colors.whitesmoke),
    ('ALIGN', (0, 0), (-1, -1), 'LEFT'),
    ('FONTNAME', (0, 0), (-1, 0), 'Helvetica-Bold'),
    ('FONTSIZE', (0, 0), (-1, 0), 10),
    ('BOTTOMPADDING', (0, 0), (-1, 0), 12),
    ('BACKGROUND', (0, 1), (-1, -1), colors.white),
    ('GRID', (0, 0), (-1, -1), 0.5, colors.grey),
    ('FONTSIZE', (0, 1), (-1, -1), 9),
    ('TOPPADDING', (0, 1), (-1, -1), 8),
    ('BOTTOMPADDING', (0, 1), (-1, -1), 8),
]))
story.append(rutas_table)
story.append(Spacer(1, 0.3*inch))

# 2.2 Reporte de Novedades
story.append(Paragraph("2.2 Reporte de Novedades e Incidencias", heading3_style))
story.append(Paragraph(
    "Analiza las incidencias reportadas durante las entregas, permitiendo identificar "
    "patrones y áreas de mejora:",
    normal_style
))

novedades_data = [
    ['Categoría', 'Información Incluida', 'Beneficio'],
    ['Tipos de Novedad', 'Clasificación de incidencias más frecuentes', 'Prevención proactiva'],
    ['Zonas Críticas', 'Áreas con mayor concentración de problemas', 'Enfoque de recursos'],
    ['Operarios', 'Desempeño individual en manejo de novedades', 'Capacitación dirigida'],
    ['Tiempo Resolución', 'Duración promedio de atención de incidencias', 'Mejora de procesos'],
    ['Tendencias', 'Evolución temporal de las novedades', 'Predicción y planificación']
]

novedades_table = Table(novedades_data, colWidths=[1.8*inch, 2.5*inch, 2*inch])
novedades_table.setStyle(TableStyle([
    ('BACKGROUND', (0, 0), (-1, 0), colors.HexColor('#2C5F2D')),
    ('TEXTCOLOR', (0, 0), (-1, 0), colors.whitesmoke),
    ('ALIGN', (0, 0), (-1, -1), 'LEFT'),
    ('FONTNAME', (0, 0), (-1, 0), 'Helvetica-Bold'),
    ('FONTSIZE', (0, 0), (-1, 0), 10),
    ('BOTTOMPADDING', (0, 0), (-1, 0), 12),
    ('BACKGROUND', (0, 1), (-1, -1), colors.white),
    ('GRID', (0, 0), (-1, -1), 0.5, colors.grey),
    ('FONTSIZE', (0, 1), (-1, -1), 9),
    ('TOPPADDING', (0, 1), (-1, -1), 8),
    ('BOTTOMPADDING', (0, 1), (-1, -1), 8),
]))
story.append(novedades_table)
story.append(Spacer(1, 0.3*inch))

# 2.3 Reporte Operativo
story.append(Paragraph("2.3 Reporte Operativo General", heading3_style))
story.append(Paragraph(
    "Dashboard ejecutivo con KPIs clave del negocio:",
    normal_style
))

operativo_data = [
    ['KPI', 'Definición', 'Meta Sugerida'],
    ['Entregas Diarias', 'Promedio de entregas completadas por día', '> 500'],
    ['% Cumplimiento', 'Porcentaje de rutas completadas satisfactoriamente', '> 95%'],
    ['Eficiencia Operario', 'Entregas por hora por operario', '> 15'],
    ['Tiempo Ciclo', 'Tiempo promedio desde asignación hasta entrega', '< 4 horas'],
    ['Índice Calidad', 'Relación entregas exitosas vs novedades', '> 98%'],
    ['Utilización Flota', 'Porcentaje de uso de vehículos disponibles', '> 85%']
]

operativo_table = Table(operativo_data, colWidths=[1.8*inch, 2.5*inch, 1.5*inch])
operativo_table.setStyle(TableStyle([
    ('BACKGROUND', (0, 0), (-1, 0), colors.HexColor('#065A82')),
    ('TEXTCOLOR', (0, 0), (-1, 0), colors.whitesmoke),
    ('ALIGN', (0, 0), (-1, -1), 'LEFT'),
    ('FONTNAME', (0, 0), (-1, 0), 'Helvetica-Bold'),
    ('FONTSIZE', (0, 0), (-1, 0), 10),
    ('BOTTOMPADDING', (0, 0), (-1, 0), 12),
    ('BACKGROUND', (0, 1), (-1, -1), colors.white),
    ('GRID', (0, 0), (-1, -1), 0.5, colors.grey),
    ('FONTSIZE', (0, 1), (-1, -1), 9),
    ('TOPPADDING', (0, 1), (-1, -1), 8),
    ('BOTTOMPADDING', (0, 1), (-1, -1), 8),
]))
story.append(operativo_table)
story.append(PageBreak())

# Cómo Generar Reportes
story.append(Paragraph("3. Cómo Generar Reportes", subtitle_style))
story.append(Paragraph("3.1 Proceso Paso a Paso", heading3_style))

steps = [
    "Acceda al módulo 'Reportes' desde el menú principal",
    "Seleccione el tipo de reporte que desea generar",
    "Configure los filtros necesarios (fechas, operarios, rutas, etc.)",
    "Elija el nivel de detalle: Resumen Ejecutivo, Detallado o Completo",
    "Seleccione el formato de salida: PDF, Excel o CSV",
    "Haga clic en 'Generar Reporte'",
    "Espere mientras el sistema procesa la información",
    "Descargue o visualice el reporte generado"
]

for i, step in enumerate(steps, 1):
    story.append(Paragraph(f"{i}. {step}", normal_style))

story.append(Spacer(1, 0.3*inch))

story.append(Paragraph("3.2 Filtros Disponibles", heading3_style))
story.append(Paragraph(
    "Los reportes pueden personalizarse usando los siguientes filtros:",
    normal_style
))

filtros_data = [
    ['Filtro', 'Descripción', 'Ejemplo'],
    ['Rango de Fechas', 'Período a analizar', '01/05/2026 - 08/05/2026'],
    ['Operarios', 'Filtrar por uno o varios operarios específicos', 'Juan Pérez, Ana Gómez'],
    ['Rutas', 'Seleccionar rutas específicas', 'R15, R18, R22'],
    ['Estado', 'Filtrar por estado de entrega', 'Exitosas, Fallidas, Pendientes'],
    ['Zona Geográfica', 'Limitar a ciertas áreas', 'Norte, Sur, Centro'],
    ['Tipo de Novedad', 'Filtrar incidencias por categoría', 'Producto averiado, Cliente ausente']
]

filtros_table = Table(filtros_data, colWidths=[1.5*inch, 2.5*inch, 2.3*inch])
filtros_table.setStyle(TableStyle([
    ('BACKGROUND', (0, 0), (-1, 0), colors.HexColor('#1E2761')),
    ('TEXTCOLOR', (0, 0), (-1, 0), colors.whitesmoke),
    ('ALIGN', (0, 0), (-1, -1), 'LEFT'),
    ('FONTNAME', (0, 0), (-1, 0), 'Helvetica-Bold'),
    ('FONTSIZE', (0, 0), (-1, 0), 10),
    ('BOTTOMPADDING', (0, 0), (-1, 0), 12),
    ('BACKGROUND', (0, 1), (-1, -1), colors.white),
    ('GRID', (0, 0), (-1, -1), 0.5, colors.grey),
    ('FONTSIZE', (0, 1), (-1, -1), 9),
    ('TOPPADDING', (0, 1), (-1, -1), 8),
    ('BOTTOMPADDING', (0, 1), (-1, -1), 8),
]))
story.append(filtros_table)
story.append(PageBreak())

# Interpretación de Estadísticas
story.append(Paragraph("4. Interpretación de Estadísticas", subtitle_style))

story.append(Paragraph("4.1 Indicadores Clave de Desempeño (KPIs)", heading3_style))
story.append(Paragraph(
    "Los KPIs son métricas que permiten evaluar el éxito de las operaciones. "
    "A continuación se explica cómo interpretar los principales indicadores:",
    normal_style
))
story.append(Spacer(1, 0.2*inch))

story.append(Paragraph("<b>Tasa de Cumplimiento de Rutas</b>", normal_style))
story.append(Paragraph(
    "• <b>Verde (≥ 95%):</b> Excelente desempeño. Las operaciones están funcionando óptimamente.<br/>"
    "• <b>Amarillo (85-94%):</b> Aceptable pero requiere atención. Identifique causas de incumplimiento.<br/>"
    "• <b>Rojo (< 85%):</b> Crítico. Se requiere intervención inmediata y análisis de causas raíz.",
    normal_style
))
story.append(Spacer(1, 0.15*inch))

story.append(Paragraph("<b>Tiempo Promedio de Entrega</b>", normal_style))
story.append(Paragraph(
    "Mide la eficiencia operativa. Tiempos muy altos pueden indicar: rutas mal planificadas, "
    "tráfico excesivo, problemas en direcciones, o baja productividad de operarios. "
    "Analice por zona geográfica y horario para identificar patrones.",
    normal_style
))
story.append(Spacer(1, 0.15*inch))

story.append(Paragraph("<b>Índice de Novedades</b>", normal_style))
story.append(Paragraph(
    "Relación entre entregas exitosas y novedades reportadas. Un índice alto de novedades "
    "puede señalar problemas en: calidad de información de clientes, embalaje de productos, "
    "capacitación de operarios, o condiciones externas (clima, seguridad).",
    normal_style
))
story.append(Spacer(1, 0.3*inch))

# Gráficos y Visualizaciones
story.append(Paragraph("4.2 Tipos de Gráficos Disponibles", heading3_style))

graficos_data = [
    ['Tipo de Gráfico', 'Uso Recomendado', 'Visualiza'],
    ['Barras', 'Comparar volúmenes entre categorías', 'Entregas por operario, Rutas por zona'],
    ['Líneas', 'Tendencias temporales', 'Evolución mensual, Patrones semanales'],
    ['Circular (Pie)', 'Distribución porcentual', 'Tipos de novedades, Estados de entrega'],
    ['Mapa de Calor', 'Intensidad geográfica', 'Zonas con mayor actividad/problemas'],
    ['Área Apilada', 'Composición y tendencia', 'Desglose de entregas por tipo en el tiempo'],
    ['Scatter Plot', 'Relaciones entre variables', 'Tiempo vs eficiencia, Distancia vs entregas']
]

graficos_table = Table(graficos_data, colWidths=[1.3*inch, 2.2*inch, 2.8*inch])
graficos_table.setStyle(TableStyle([
    ('BACKGROUND', (0, 0), (-1, 0), colors.HexColor('#2C5F2D')),
    ('TEXTCOLOR', (0, 0), (-1, 0), colors.whitesmoke),
    ('ALIGN', (0, 0), (-1, -1), 'LEFT'),
    ('FONTNAME', (0, 0), (-1, 0), 'Helvetica-Bold'),
    ('FONTSIZE', (0, 0), (-1, 0), 10),
    ('BOTTOMPADDING', (0, 0), (-1, 0), 12),
    ('BACKGROUND', (0, 1), (-1, -1), colors.white),
    ('GRID', (0, 0), (-1, -1), 0.5, colors.grey),
    ('FONTSIZE', (0, 1), (-1, -1), 9),
    ('TOPPADDING', (0, 1), (-1, -1), 8),
    ('BOTTOMPADDING', (0, 1), (-1, -1), 8),
]))
story.append(graficos_table)
story.append(PageBreak())

# Análisis Avanzado
story.append(Paragraph("5. Análisis Avanzado", subtitle_style))

story.append(Paragraph("5.1 Análisis de Tendencias", heading3_style))
story.append(Paragraph(
    "El análisis de tendencias permite identificar patrones a lo largo del tiempo:",
    normal_style
))
story.append(Paragraph(
    "• <b>Tendencia ascendente:</b> Crecimiento en volumen o mejora en eficiencia<br/>"
    "• <b>Tendencia descendente:</b> Reducción de actividad o deterioro de desempeño<br/>"
    "• <b>Estacionalidad:</b> Patrones que se repiten en períodos específicos<br/>"
    "• <b>Picos anómalos:</b> Eventos extraordinarios que requieren investigación",
    normal_style
))
story.append(Spacer(1, 0.3*inch))

story.append(Paragraph("5.2 Análisis Comparativo", heading3_style))
story.append(Paragraph(
    "Compare períodos, operarios, zonas o rutas para identificar mejores prácticas:",
    normal_style
))

comparativo_data = [
    ['Comparación', 'Objetivo', 'Acción Resultante'],
    ['Mes actual vs anterior', 'Evaluar evolución', 'Reforzar mejoras o corregir deterioros'],
    ['Operario A vs B', 'Identificar best practices', 'Capacitación cruzada'],
    ['Zona Norte vs Sur', 'Optimizar recursos', 'Reasignar personal o vehículos'],
    ['Mañana vs Tarde', 'Distribución de carga', 'Ajustar horarios de salida'],
    ['Ruta R15 vs R18', 'Eficiencia de planificación', 'Rediseñar rutas menos eficientes']
]

comparativo_table = Table(comparativo_data, colWidths=[1.8*inch, 2.2*inch, 2.3*inch])
comparativo_table.setStyle(TableStyle([
    ('BACKGROUND', (0, 0), (-1, 0), colors.HexColor('#065A82')),
    ('TEXTCOLOR', (0, 0), (-1, 0), colors.whitesmoke),
    ('ALIGN', (0, 0), (-1, -1), 'LEFT'),
    ('FONTNAME', (0, 0), (-1, 0), 'Helvetica-Bold'),
    ('FONTSIZE', (0, 0), (-1, 0), 10),
    ('BOTTOMPADDING', (0, 0), (-1, 0), 12),
    ('BACKGROUND', (0, 1), (-1, -1), colors.white),
    ('GRID', (0, 0), (-1, -1), 0.5, colors.grey),
    ('FONTSIZE', (0, 1), (-1, -1), 9),
    ('TOPPADDING', (0, 1), (-1, -1), 8),
    ('BOTTOMPADDING', (0, 1), (-1, -1), 8),
]))
story.append(comparativo_table)
story.append(Spacer(1, 0.3*inch))

# Mejores Prácticas
story.append(Paragraph("6. Mejores Prácticas en Uso de Reportes", subtitle_style))

story.append(Paragraph("6.1 Frecuencia Recomendada", heading3_style))
frecuencia_data = [
    ['Reporte', 'Frecuencia', 'Razón'],
    ['Dashboard Operativo', 'Diaria', 'Monitoreo continuo de operaciones'],
    ['Reporte de Rutas', 'Semanal', 'Evaluación de desempeño y ajustes'],
    ['Análisis de Novedades', 'Semanal', 'Identificación temprana de problemas'],
    ['Reporte Ejecutivo', 'Mensual', 'Toma de decisiones estratégicas'],
    ['Análisis Comparativo', 'Mensual', 'Benchmarking y mejora continua'],
    ['Auditoría Completa', 'Trimestral', 'Revisión profunda y proyecciones']
]

frecuencia_table = Table(frecuencia_data, colWidths=[2*inch, 1.8*inch, 2.5*inch])
frecuencia_table.setStyle(TableStyle([
    ('BACKGROUND', (0, 0), (-1, 0), colors.HexColor('#1E2761')),
    ('TEXTCOLOR', (0, 0), (-1, 0), colors.whitesmoke),
    ('ALIGN', (0, 0), (-1, -1), 'LEFT'),
    ('FONTNAME', (0, 0), (-1, 0), 'Helvetica-Bold'),
    ('FONTSIZE', (0, 0), (-1, 0), 10),
    ('BOTTOMPADDING', (0, 0), (-1, 0), 12),
    ('BACKGROUND', (0, 1), (-1, -1), colors.white),
    ('GRID', (0, 0), (-1, -1), 0.5, colors.grey),
    ('FONTSIZE', (0, 1), (-1, -1), 9),
    ('TOPPADDING', (0, 1), (-1, -1), 8),
    ('BOTTOMPADDING', (0, 1), (-1, -1), 8),
]))
story.append(frecuencia_table)
story.append(Spacer(1, 0.3*inch))

story.append(Paragraph("6.2 Consejos para Análisis Efectivo", heading3_style))
consejos = [
    "Establezca una línea base antes de implementar cambios para medir impacto",
    "No se enfoque solo en un KPI; analice el conjunto completo de métricas",
    "Documente las conclusiones de cada análisis para seguimiento futuro",
    "Compare siempre períodos equivalentes (mismo día de semana, misma época del año)",
    "Investigue las anomalías antes de tomar decisiones basadas en datos atípicos",
    "Comparta reportes relevantes con el equipo para alineación de objetivos",
    "Use exportación a Excel para análisis personalizado adicional",
    "Archive reportes históricos para análisis de largo plazo"
]

for consejo in consejos:
    story.append(Paragraph(f"• {consejo}", normal_style))

story.append(PageBreak())

# Casos de Uso
story.append(Paragraph("7. Casos de Uso Prácticos", subtitle_style))

story.append(Paragraph("7.1 Escenario: Aumento en Novedades", heading3_style))
story.append(Paragraph(
    "<b>Situación:</b> El reporte mensual muestra un aumento del 25% en novedades comparado con el mes anterior.",
    normal_style
))
story.append(Paragraph("<b>Análisis recomendado:</b>", normal_style))
story.append(Paragraph(
    "1. Generar reporte detallado de novedades filtrado por tipo<br/>"
    "2. Identificar si el aumento es generalizado o específico de ciertas categorías<br/>"
    "3. Analizar distribución geográfica: ¿afecta a todas las zonas?<br/>"
    "4. Revisar desempeño por operario: ¿es problema de capacitación?<br/>"
    "5. Verificar cambios externos: nuevos clientes, cambios de proveedor, etc.<br/>"
    "6. Establecer plan de acción según hallazgos",
    normal_style
))
story.append(Spacer(1, 0.3*inch))

story.append(Paragraph("7.2 Escenario: Optimización de Rutas", heading3_style))
story.append(Paragraph(
    "<b>Situación:</b> Se necesita reducir el tiempo promedio de entrega en un 15%.",
    normal_style
))
story.append(Paragraph("<b>Análisis recomendado:</b>", normal_style))
story.append(Paragraph(
    "1. Generar reporte de rutas con tiempo detallado por entrega<br/>"
    "2. Identificar rutas con mayores tiempos promedio<br/>"
    "3. Analizar componentes del tiempo: traslado vs tiempo en cliente<br/>"
    "4. Comparar rutas similares para identificar best practices<br/>"
    "5. Usar análisis geográfico para reagrupar entregas<br/>"
    "6. Implementar cambios piloto y medir impacto con reportes comparativos",
    normal_style
))
story.append(Spacer(1, 0.3*inch))

# Contacto y Soporte
story.append(PageBreak())
story.append(Paragraph("8. Soporte y Contacto", subtitle_style))
story.append(Paragraph(
    "Para asistencia con reportes, análisis de datos o interpretación de estadísticas:",
    normal_style
))
story.append(Spacer(1, 0.2*inch))

contacto_data = [
    ['Canal', 'Información'],
    ['Email', 'reportes@coopidrogas.com'],
    ['Teléfono', '+57 (1) 234-5678 ext. 120'],
    ['Soporte Técnico', 'soporte@coopidrogas.com'],
    ['Horario', 'Lunes a viernes 8:00 AM - 6:00 PM']
]

contacto_table = Table(contacto_data, colWidths=[2*inch, 4.3*inch])
contacto_table.setStyle(TableStyle([
    ('BACKGROUND', (0, 0), (-1, 0), colors.HexColor('#2C5F2D')),
    ('TEXTCOLOR', (0, 0), (-1, 0), colors.whitesmoke),
    ('ALIGN', (0, 0), (-1, -1), 'LEFT'),
    ('FONTNAME', (0, 0), (-1, 0), 'Helvetica-Bold'),
    ('FONTSIZE', (0, 0), (-1, 0), 10),
    ('BOTTOMPADDING', (0, 0), (-1, 0), 12),
    ('BACKGROUND', (0, 1), (-1, -1), colors.white),
    ('GRID', (0, 0), (-1, -1), 0.5, colors.grey),
    ('FONTSIZE', (0, 1), (-1, -1), 10),
    ('TOPPADDING', (0, 1), (-1, -1), 8),
    ('BOTTOMPADDING', (0, 1), (-1, -1), 8),
]))
story.append(contacto_table)
story.append(Spacer(1, 0.5*inch))

# Footer
story.append(Spacer(1, 1*inch))
story.append(Paragraph(
    "© 2026 Coopidrogas - Sistema de Control de Selladas",
    ParagraphStyle(
        'Footer',
        parent=styles['Normal'],
        fontSize=9,
        textColor=colors.grey,
        alignment=TA_CENTER
    )
))

# Generar PDF
doc.build(story)
print("Guía de Reportes y Estadísticas generada exitosamente")