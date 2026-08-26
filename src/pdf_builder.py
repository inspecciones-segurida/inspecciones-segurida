"""Genera el PDF institucional directamente con ReportLab."""
import os, re, textwrap
from reportlab.lib import colors
from reportlab.lib.pagesizes import LETTER
from reportlab.lib.units import cm, inch
from reportlab.lib.styles import getSampleStyleSheet, ParagraphStyle
from reportlab.lib.enums import TA_LEFT, TA_CENTER, TA_JUSTIFY, TA_RIGHT
from reportlab.platypus import (
    SimpleDocTemplate, Paragraph, Spacer, Image, Table, TableStyle,
    PageBreak, KeepTogether, HRFlowable
)
from reportlab.platypus.flowables import KeepInFrame
from reportlab.lib.colors import HexColor, white, black
import sys
sys.path.insert(0, os.path.dirname(os.path.dirname(os.path.abspath(__file__))))
import config

# ── Colores ───────────────────────────────────────────────────────────────────
C_PRIMARY   = HexColor(config.COLOR_PRIMARY)
C_SECONDARY = HexColor(config.COLOR_SECONDARY)
C_ACCENT    = HexColor(config.COLOR_ACCENT)
C_TABLE_HDR = HexColor(config.COLOR_TABLE_HDR)
C_TABLE_ALT = HexColor(config.COLOR_TABLE_ALT)
C_TEXT      = HexColor(config.COLOR_TEXT)
C_GRAY      = HexColor('#666666')
C_LGRAY     = HexColor('#DDDDDD')

W, H = LETTER   # 612 x 792 pts
MARGIN = 2.54 * cm

# ── Estilos ───────────────────────────────────────────────────────────────────
def _styles():
    ss = getSampleStyleSheet()
    base_font = 'Helvetica'
    bold_font = 'Helvetica-Bold'
    italic_font = 'Helvetica-Oblique'

    styles = {
        'title': ParagraphStyle('DocTitle', fontName=bold_font, fontSize=24,
                                 textColor=C_PRIMARY, alignment=TA_CENTER, spaceAfter=12),
        'subtitle': ParagraphStyle('DocSub', fontName=bold_font, fontSize=16,
                                    textColor=C_SECONDARY, alignment=TA_CENTER, spaceAfter=8),
        'cover_label': ParagraphStyle('CovLabel', fontName=bold_font, fontSize=12,
                                       textColor=C_TEXT, alignment=TA_CENTER, spaceAfter=4),
        'h1': ParagraphStyle('H1', fontName=bold_font, fontSize=14,
                               textColor=C_PRIMARY, spaceBefore=18, spaceAfter=8,
                               borderPadding=(0, 0, 4, 0)),
        'h2': ParagraphStyle('H2', fontName=bold_font, fontSize=12,
                               textColor=C_SECONDARY, spaceBefore=12, spaceAfter=6),
        'h3': ParagraphStyle('H3', fontName=bold_font, fontSize=10.5,
                               textColor=C_PRIMARY, spaceBefore=10, spaceAfter=4),
        'body': ParagraphStyle('Body', fontName=base_font, fontSize=10,
                                leading=14, alignment=TA_JUSTIFY, spaceAfter=6),
        'italic': ParagraphStyle('Italic', fontName=italic_font, fontSize=9,
                                  textColor=C_GRAY, alignment=TA_LEFT, spaceAfter=4),
        'interp_label': ParagraphStyle('InterpLbl', fontName=bold_font, fontSize=10,
                                        textColor=C_TEXT, spaceAfter=2),
        'interp': ParagraphStyle('Interp', fontName=base_font, fontSize=10,
                                  leading=14, alignment=TA_JUSTIFY, spaceAfter=6),
        'note': ParagraphStyle('Note', fontName=italic_font, fontSize=8,
                                textColor=C_GRAY, spaceAfter=4),
        'universe': ParagraphStyle('Univ', fontName=italic_font, fontSize=8.5,
                                    textColor=C_GRAY, spaceAfter=4),
        'chart_cap': ParagraphStyle('ChartCap', fontName=italic_font, fontSize=8.5,
                                     textColor=HexColor('#444444'), alignment=TA_CENTER, spaceAfter=6),
        'footer': ParagraphStyle('Footer', fontName=italic_font, fontSize=8,
                                  textColor=C_GRAY, alignment=TA_CENTER),
        'conclusion_item': ParagraphStyle('ConcItem', fontName=base_font, fontSize=10,
                                           leading=14, spaceAfter=5, leftIndent=12),
    }
    return styles


def _header_footer(canvas, doc):
    canvas.saveState()
    # Header line
    canvas.setStrokeColor(C_PRIMARY)
    canvas.setLineWidth(1)
    canvas.line(MARGIN, H - MARGIN + 8, W - MARGIN, H - MARGIN + 8)
    canvas.setFont('Helvetica', 8)
    canvas.setFillColor(C_PRIMARY)
    canvas.drawString(MARGIN, H - MARGIN + 12, config.HEADER_TITLE)
    # Footer
    canvas.setStrokeColor(C_LGRAY)
    canvas.line(MARGIN, MARGIN - 8, W - MARGIN, MARGIN - 8)
    canvas.setFont('Helvetica-Oblique', 7.5)
    canvas.setFillColor(C_GRAY)
    footer_txt = f"{config.INSTITUTION} – {config.PROJECT_NAME} | {config.REPORT_DATE}"
    canvas.drawCentredString(W / 2, MARGIN - 16, footer_txt)
    canvas.drawRightString(W - MARGIN, MARGIN - 16, f"Página {doc.page}")
    canvas.restoreState()


def _clean(label):
    return re.sub(r'^\d+[a-z]?[\.\)]\s*', '', str(label)).strip()


def _freq_table_flowable(analysis, styles):
    t = analysis['type']
    n_valid   = analysis['n_valid']
    n_missing = analysis['n_missing']

    if t == 'categorical':
        rows_data = analysis['table'][analysis['table']['Respuesta'] != 'Total']
        col_widths = [8 * cm, 3 * cm, 3.5 * cm]
        data = [['Respuesta', 'Frecuencia', '% Válido']]
        for i, (_, row) in enumerate(rows_data.iterrows()):
            data.append([
                Paragraph(str(row['Respuesta']), ParagraphStyle('tc', fontName='Helvetica', fontSize=9)),
                str(int(row['Frecuencia'])),
                f"{row['Porcentaje válido']:.1f}%"
            ])
        data.append([Paragraph('<b>Total válido</b>', ParagraphStyle('tc', fontName='Helvetica-Bold', fontSize=9)),
                     str(n_valid), '100.0%'])
        if n_missing:
            data.append([Paragraph('<i>Sin respuesta</i>', ParagraphStyle('tc', fontName='Helvetica-Oblique', fontSize=9,
                                                                           textColor=C_GRAY)),
                         str(n_missing), '–'])

    elif t == 'multiple_response':
        tbl_data = analysis['table'].sort_values('Frecuencia', ascending=False)
        col_widths = [8 * cm, 3 * cm, 3.5 * cm]
        data = [['Categoría', 'Frecuencia', '% del total']]
        for i, (_, row) in enumerate(tbl_data.iterrows()):
            data.append([
                Paragraph(str(row['Categoría']), ParagraphStyle('tc', fontName='Helvetica', fontSize=9)),
                str(int(row['Frecuencia'])),
                f"{row['% del total']:.1f}%"
            ])

    elif t == 'numeric':
        summ = analysis.get('summary') or {}
        if not summ:
            return []
        col_widths = [max(2 * cm, (W - 2 * MARGIN) / len(summ))] * len(summ)
        data = [list(summ.keys()), [str(v) for v in summ.values()]]

    else:
        return []

    style = [
        ('BACKGROUND', (0, 0), (-1, 0), C_TABLE_HDR),
        ('TEXTCOLOR', (0, 0), (-1, 0), white),
        ('FONTNAME', (0, 0), (-1, 0), 'Helvetica-Bold'),
        ('FONTSIZE', (0, 0), (-1, -1), 9),
        ('ALIGN', (1, 0), (-1, -1), 'CENTER'),
        ('ALIGN', (0, 0), (0, -1), 'LEFT'),
        ('VALIGN', (0, 0), (-1, -1), 'MIDDLE'),
        ('ROWBACKGROUNDS', (0, 1), (-1, -1), [white, C_TABLE_ALT]),
        ('GRID', (0, 0), (-1, -1), 0.5, C_LGRAY),
        ('LEFTPADDING', (0, 0), (-1, -1), 6),
        ('RIGHTPADDING', (0, 0), (-1, -1), 6),
        ('TOPPADDING', (0, 0), (-1, -1), 4),
        ('BOTTOMPADDING', (0, 0), (-1, -1), 4),
    ]
    # Bold last row for categorical
    if t == 'categorical' and n_missing:
        style.append(('TEXTCOLOR', (0, -1), (-1, -1), C_GRAY))
    tbl = Table(data, colWidths=col_widths, repeatRows=1)
    tbl.setStyle(TableStyle(style))
    return [tbl]


def _question_block(analysis, chart_path, chart_id_label, interpretation, styles):
    """Retorna lista de flowables para una pregunta."""
    elements = []
    q = analysis['question']
    n_valid   = analysis['n_valid']
    n_missing = analysis['n_missing']
    n_total   = n_valid + n_missing

    # Título
    elements.append(Paragraph(q, styles['h3']))

    # Universo
    elements.append(Paragraph(
        f"Total: {n_total}   |   Válidos: {n_valid}   |   Sin respuesta: {n_missing}",
        styles['universe']
    ))

    # Gráfico
    if chart_path and os.path.exists(chart_path):
        try:
            from PIL import Image as PILImage
            with PILImage.open(chart_path) as pim:
                iw, ih = pim.size
            # Scale to fit within page width, max height 9cm
            max_w = 13 * cm
            max_h = 9 * cm
            scale = min(max_w / iw, max_h / ih, 1.0)
            img = Image(chart_path, width=iw * scale, height=ih * scale)
            img.hAlign = 'CENTER'
            elements.append(img)
            if chart_id_label:
                elements.append(Paragraph(f"{chart_id_label}. {_clean(q)}", styles['chart_cap']))
        except Exception as e:
            pass

    # Interpretación
    interp_para = Paragraph(
        f"<b>Interpretación:</b> {interpretation}",
        styles['interp']
    )
    elements.append(interp_para)

    # Tabla
    tbl_elements = _freq_table_flowable(analysis, styles)
    elements.extend(tbl_elements)

    # Separador
    elements.append(HRFlowable(width='100%', thickness=0.5, color=C_LGRAY, spaceAfter=8))

    # Nota de respuesta múltiple
    if analysis['type'] == 'multiple_response':
        elements.append(Paragraph(
            f"Nota: Pregunta de respuesta múltiple. Porcentajes calculados sobre N={n_total}. No suman 100%.",
            styles['note']
        ))

    return elements


def _build_conclusions(styles, hog_analyses, com_analyses):
    elements = []
    elements.append(Paragraph('VII. Conclusiones Generales', styles['h1']))
    elements.append(HRFlowable(width='100%', thickness=1.5, color=C_PRIMARY, spaceAfter=10))

    hog_key = [
        '10. Condición del servicio eléctrico', '18. Calidad del servicio eléctrico',
        '22. ¿Paga sin retraso la factura?', '31. ¿Cuántas horas de energía recibe diariamente?',
        '32. ¿Tiene usted inversor?', '34. ¿Tiene planta eléctrica?',
        '43. ¿El alumbrado público es suficiente y adecuado?', '44. Condiciones del alumbrado público',
        '8. Principal fuente de ingreso', '14. ¿Consumo subsidiado por Bono Luz?',
    ]
    com_key = [
        '10. Condición del servicio eléctrico', '26. Calidad del servicio eléctrico',
        '22. ¿Paga regularmente el servicio eléctrico?',
        '30. ¿Cómo afectan las horas/calidad del servicio a sus clientes?',
        '33. ¿Ha perdido materia prima u oportunidad de negocio (últimos 6 meses)?',
        '34. Fuente principal cuando no hay suministro',
        '4. Tipo de establecimiento', '16. Consumo mensual (KWH)',
    ]

    def top_cat(a):
        if a['type'] == 'categorical' and 'table' in a:
            rows = a['table'][a['table']['Respuesta'] != 'Total']
            if not rows.empty:
                r = rows.iloc[0]
                return _clean(str(r['Respuesta'])), float(r['Porcentaje válido'])
        if a['type'] == 'multiple_response' and 'table' in a:
            rows = a['table'].sort_values('Frecuencia', ascending=False)
            if not rows.empty:
                r = rows.iloc[0]
                return str(r['Categoría']), float(r['% del total'])
        return None, None

    elements.append(Paragraph('Hogares', styles['h2']))
    elements.append(Paragraph(
        "A continuación se presentan los principales hallazgos del diagnóstico de hogares:",
        styles['body']
    ))
    n = 1
    for q in hog_key:
        for a in hog_analyses:
            if a['col'] == q and a['n_valid'] > 0:
                cat, pct = top_cat(a)
                if cat and pct is not None:
                    label = _clean(q)
                    elements.append(Paragraph(
                        f"{n}. <b>{label}:</b> La respuesta predominante fue '{cat}', "
                        f"representando el {pct:.1f}% de los {a['n_valid']} hogares con respuesta válida.",
                        styles['conclusion_item']
                    ))
                    n += 1
                break

    elements.append(Spacer(1, 0.3 * cm))
    elements.append(Paragraph('Comercios', styles['h2']))
    elements.append(Paragraph(
        "Los principales hallazgos del diagnóstico de establecimientos comerciales:",
        styles['body']
    ))
    n = 1
    for q in com_key:
        for a in com_analyses:
            if a['col'] == q and a['n_valid'] > 0:
                cat, pct = top_cat(a)
                if cat and pct is not None:
                    label = _clean(q)
                    elements.append(Paragraph(
                        f"{n}. <b>{label}:</b> La respuesta predominante fue '{cat}', "
                        f"representando el {pct:.1f}% de los {a['n_valid']} comercios con respuesta válida.",
                        styles['conclusion_item']
                    ))
                    n += 1
                break

    elements.append(Spacer(1, 0.3 * cm))
    elements.append(Paragraph(
        f"Los resultados del diagnóstico constituyen la línea de base para el seguimiento y evaluación "
        f"del {config.PROJECT_NAME}, {config.LOT}, subproyecto {config.SUBPROJECT}. "
        f"Las conclusiones aquí presentadas derivan exclusivamente de los datos recopilados en campo.",
        ParagraphStyle('note2', fontName='Helvetica-Oblique', fontSize=9, textColor=C_GRAY,
                       alignment=TA_JUSTIFY, spaceAfter=6)
    ))
    return elements


def build_pdf(hog_analyses, com_analyses, chart_map, interpret_map):
    os.makedirs(config.PDF_DIR, exist_ok=True)
    styles = _styles()

    doc = SimpleDocTemplate(
        config.OUTPUT_PDF,
        pagesize=LETTER,
        leftMargin=MARGIN, rightMargin=MARGIN,
        topMargin=MARGIN + 0.5 * cm, bottomMargin=MARGIN + 0.5 * cm,
        title=config.PROJECT_NAME,
        author=config.INSTITUTION,
    )

    story = []

    # ── PORTADA ──────────────────────────────────────────────────────────────
    story.append(Spacer(1, 3 * cm))
    story.append(Paragraph(config.INSTITUTION, styles['title']))
    story.append(Spacer(1, 0.5 * cm))
    story.append(HRFlowable(width='80%', thickness=2, color=C_PRIMARY, spaceAfter=16))
    story.append(Paragraph(config.PROJECT_NAME.upper(), styles['subtitle']))
    story.append(Spacer(1, 1.5 * cm))
    for label, value in [
        ('Subproyecto:', config.SUBPROJECT),
        ('Lote:', config.LOT),
        ('Fecha:', config.REPORT_DATE),
        ('País:', config.COUNTRY),
    ]:
        story.append(Paragraph(f"<b>{label}</b> {value}", styles['cover_label']))
    story.append(PageBreak())

    # ── I. INTRODUCCIÓN ───────────────────────────────────────────────────────
    story.append(Paragraph('I. Introducción', styles['h1']))
    story.append(HRFlowable(width='100%', thickness=1.5, color=C_PRIMARY, spaceAfter=10))
    intro = (
        f"El presente informe corresponde al diagnóstico social y comercial realizado en el marco del "
        f"programa {config.PROJECT_NAME} de {config.INSTITUTION}, {config.LOT}. El estudio tiene como "
        f"objetivo identificar las características sociodemográficas y económicas de los hogares y "
        f"comercios ubicados en el área de influencia del subproyecto {config.SUBPROJECT}, así como "
        f"evaluar la percepción de los usuarios respecto al servicio eléctrico recibido. La información "
        f"fue recolectada mediante encuestas estructuradas aplicadas a una muestra representativa de "
        f"hogares y establecimientos comerciales en la zona de intervención."
    )
    story.append(Paragraph(intro, styles['body']))
    story.append(PageBreak())

    # ── II. LEVANTAMIENTO ─────────────────────────────────────────────────────
    story.append(Paragraph('II. Levantamiento de la Línea de Base', styles['h1']))
    story.append(HRFlowable(width='100%', thickness=1.5, color=C_PRIMARY, spaceAfter=10))
    story.append(Paragraph(
        "El levantamiento de información se realizó a través de un proceso de encuestación participativa "
        "que incluyó visitas directas a los hogares y establecimientos comerciales del área de subproyecto. "
        "El equipo de encuestadores aplicó formularios digitales diseñados para capturar variables sociales, "
        "económicas y relacionadas con el servicio eléctrico.",
        styles['body']
    ))
    story.append(PageBreak())

    # ── III. EVALUACIÓN PARTICIPATIVA ─────────────────────────────────────────
    story.append(Paragraph('III. Evaluación Participativa del Estado de la Infraestructura', styles['h1']))
    story.append(HRFlowable(width='100%', thickness=1.5, color=C_PRIMARY, spaceAfter=10))
    story.append(Paragraph(
        "En el marco de la Evaluación Participativa, se desarrollaron actividades de socialización con "
        "los actores clave del área de intervención. Estas actividades permitieron identificar las "
        "principales necesidades y expectativas de la comunidad en relación con el servicio eléctrico, "
        "así como validar los resultados preliminares del diagnóstico con los propios beneficiarios.",
        styles['body']
    ))
    story.append(PageBreak())

    # ── IV. PRESENTACIÓN DE RESULTADOS ───────────────────────────────────────
    story.append(Paragraph('IV. Presentación de los Resultados del Diagnóstico', styles['h1']))
    story.append(HRFlowable(width='100%', thickness=1.5, color=C_PRIMARY, spaceAfter=10))
    story.append(Paragraph(
        "Los resultados del diagnóstico fueron presentados a las partes interesadas del proyecto, "
        "incluyendo representantes de la empresa distribuidora, autoridades locales y líderes "
        "comunitarios. En este espacio se discutieron los principales hallazgos y se establecieron "
        "compromisos de seguimiento para el período de implementación del subproyecto.",
        styles['body']
    ))
    story.append(PageBreak())

    # ── ANEXO 1: HOGARES ─────────────────────────────────────────────────────
    story.append(Paragraph('ANEXO 1. Resultados de las Encuestas de Hogares', styles['h1']))
    story.append(HRFlowable(width='100%', thickness=1.5, color=C_PRIMARY, spaceAfter=10))
    story.append(Paragraph(
        f"El análisis comprende {len(hog_analyses)} variables levantadas en la encuesta de hogares "
        f"({config.HOUSEHOLDS_SHEET}). Los datos son calculados directamente desde el Excel de campo.",
        styles['body']
    ))
    story.append(Spacer(1, 0.3 * cm))

    hog_chart_counter = 1
    for analysis in hog_analyses:
        col = analysis['col']
        chart_path = chart_map.get(('hogares', col))
        interpretation = interpret_map.get(('hogares', col), '')
        chart_label = f"Gráfico H-{hog_chart_counter}" if chart_path else ""
        if chart_path:
            hog_chart_counter += 1
        block = _question_block(analysis, chart_path, chart_label, interpretation, styles)
        story.extend(block)

    story.append(PageBreak())

    # ── VI. COMERCIOS ─────────────────────────────────────────────────────────
    story.append(Paragraph('VI. Resultados de las Encuestas de Comercios', styles['h1']))
    story.append(HRFlowable(width='100%', thickness=1.5, color=C_PRIMARY, spaceAfter=10))
    story.append(Paragraph(
        f"El análisis comprende {len(com_analyses)} variables levantadas en la encuesta de comercios "
        f"({config.BUSINESSES_SHEET}).",
        styles['body']
    ))
    story.append(Spacer(1, 0.3 * cm))

    com_chart_counter = 1
    for analysis in com_analyses:
        col = analysis['col']
        chart_path = chart_map.get(('comercios', col))
        interpretation = interpret_map.get(('comercios', col), '')
        chart_label = f"Gráfico C-{com_chart_counter}" if chart_path else ""
        if chart_path:
            com_chart_counter += 1
        block = _question_block(analysis, chart_path, chart_label, interpretation, styles)
        story.extend(block)

    story.append(PageBreak())

    # ── VII. CONCLUSIONES ─────────────────────────────────────────────────────
    story.extend(_build_conclusions(styles, hog_analyses, com_analyses))

    # Build
    doc.build(story, onFirstPage=_header_footer, onLaterPages=_header_footer)
    print(f"  ✓ PDF guardado: {config.OUTPUT_PDF}")
