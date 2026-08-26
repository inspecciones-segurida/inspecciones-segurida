"""
Genera el PDF institucional directamente con ReportLab.
Replica la estructura y estilo del documento modelo EDENORTE Lote 1.

Layout por pregunta (igual que el modelo):
  [Título de pregunta]
  Tabla 2 columnas:
    Col izquierda (~60%): interpretación + tabla de frecuencia
    Col derecha  (~40%): gráfico + etiqueta "Gráfico H-N"
"""
import os, re
from reportlab.lib import colors
from reportlab.lib.pagesizes import LETTER
from reportlab.lib.units import cm, inch, mm
from reportlab.lib.styles import getSampleStyleSheet, ParagraphStyle
from reportlab.lib.enums import TA_LEFT, TA_CENTER, TA_JUSTIFY, TA_RIGHT
from reportlab.platypus import (
    SimpleDocTemplate, Paragraph, Spacer, Image, Table, TableStyle,
    PageBreak, KeepTogether, HRFlowable
)
from reportlab.lib.colors import HexColor, white, black
import sys
sys.path.insert(0, os.path.dirname(os.path.dirname(os.path.abspath(__file__))))
import config

# ── Colores ───────────────────────────────────────────────────────────────────
C_PRIMARY   = HexColor(config.COLOR_PRIMARY)   # #1F4E79 azul oscuro
C_SECONDARY = HexColor(config.COLOR_SECONDARY) # #2E86C1
C_ACCENT    = HexColor(config.COLOR_ACCENT)    # #AED6F1 celeste
C_TEXT      = HexColor('#212121')
C_GRAY      = HexColor('#666666')
C_LGRAY     = HexColor('#DDDDDD')
C_TABLE_ALT = HexColor('#F2F9FF')

W, H = LETTER
MARGIN = 2.0 * cm
TW = W - 2 * MARGIN  # text width ~ 17 cm


# ── Estilos ───────────────────────────────────────────────────────────────────
def _S():
    base = 'Helvetica'
    bold = 'Helvetica-Bold'
    ital = 'Helvetica-Oblique'
    return {
        'cover_inst':   ParagraphStyle('CI', fontName=bold, fontSize=13,
                                        textColor=C_PRIMARY, alignment=TA_CENTER, spaceAfter=6),
        'cover_title':  ParagraphStyle('CT', fontName=bold, fontSize=16,
                                        textColor=C_TEXT, alignment=TA_CENTER, spaceAfter=10, leading=20),
        'cover_sub':    ParagraphStyle('CS', fontName=base, fontSize=11,
                                        textColor=C_TEXT, alignment=TA_CENTER, spaceAfter=6),
        'cover_meta':   ParagraphStyle('CM', fontName=base, fontSize=10.5,
                                        textColor=C_TEXT, alignment=TA_CENTER, spaceAfter=5),
        'h1':           ParagraphStyle('H1', fontName=bold, fontSize=12,
                                        textColor=C_TEXT, spaceBefore=16, spaceAfter=8,
                                        borderPad=0),
        'h2':           ParagraphStyle('H2', fontName=bold, fontSize=11,
                                        textColor=C_PRIMARY, spaceBefore=12, spaceAfter=6),
        'h3':           ParagraphStyle('H3', fontName=bold, fontSize=10.5,
                                        textColor=C_TEXT, spaceBefore=8, spaceAfter=4),
        'body':         ParagraphStyle('B', fontName=base, fontSize=10,
                                        leading=14, alignment=TA_JUSTIFY, spaceAfter=6),
        'interp':       ParagraphStyle('IT', fontName=base, fontSize=9.5,
                                        leading=13.5, alignment=TA_JUSTIFY, spaceAfter=6),
        'universe':     ParagraphStyle('U', fontName=ital, fontSize=8.5,
                                        textColor=C_GRAY, spaceAfter=4),
        'chart_label':  ParagraphStyle('CL', fontName=bold, fontSize=8.5,
                                        textColor=C_GRAY, alignment=TA_CENTER, spaceAfter=2),
        'note':         ParagraphStyle('N', fontName=ital, fontSize=8,
                                        textColor=C_GRAY, spaceAfter=4),
        'tbl_hdr':      ParagraphStyle('TH', fontName=bold, fontSize=8.5,
                                        textColor=C_TEXT, alignment=TA_CENTER),
        'tbl_cell':     ParagraphStyle('TC', fontName=base, fontSize=8.5,
                                        textColor=C_TEXT),
        'tbl_cell_c':   ParagraphStyle('TCC', fontName=base, fontSize=8.5,
                                        textColor=C_TEXT, alignment=TA_CENTER),
        'tbl_total':    ParagraphStyle('TT', fontName=bold, fontSize=8.5,
                                        textColor=C_TEXT, alignment=TA_CENTER),
        'concl_body':   ParagraphStyle('CB', fontName=base, fontSize=10,
                                        leading=14, alignment=TA_JUSTIFY, spaceAfter=5),
        'footer':       ParagraphStyle('F', fontName=ital, fontSize=8,
                                        textColor=C_GRAY, alignment=TA_CENTER),
    }

STYLES = _S()


# ── Encabezado y pie de página (exactamente como el modelo) ───────────────────
def _header_footer(canvas, doc):
    canvas.saveState()
    # Línea horizontal fina bajo el encabezado
    canvas.setStrokeColor(C_LGRAY)
    canvas.setLineWidth(0.5)
    canvas.line(MARGIN, H - MARGIN + 4, W - MARGIN, H - MARGIN + 4)
    # Texto encabezado
    canvas.setFont('Helvetica', 9)
    canvas.setFillColor(C_TEXT)
    canvas.drawString(MARGIN, H - MARGIN + 8, config.HEADER_TITLE)
    # Número de página (derecha)
    canvas.drawRightString(W - MARGIN, H - MARGIN + 8, str(doc.page))
    # Línea inferior
    canvas.setStrokeColor(C_LGRAY)
    canvas.line(MARGIN, MARGIN - 4, W - MARGIN, MARGIN - 4)
    canvas.restoreState()


# ── Helpers ───────────────────────────────────────────────────────────────────
def _clean(label):
    return re.sub(r'^\d+[a-z]?[\.\)]\s*', '', str(label)).strip()

def _img(path, max_w, max_h):
    """Crea flowable Image escalado proporcionalmente."""
    if not path or not os.path.exists(path):
        return None
    try:
        from PIL import Image as PilImg
        with PilImg.open(path) as pim:
            iw, ih = pim.size
        scale = min(max_w / iw, max_h / ih, 1.0)
        img = Image(path, width=iw*scale, height=ih*scale)
        img.hAlign = 'CENTER'
        return img
    except Exception:
        return None


# ── Tabla de frecuencia (estilo modelo: filas simples, sin header de color) ───
def _freq_table(analysis, full_width=False):
    """Retorna lista de flowables: [tabla].
    full_width=True usa TW completo (para uso fuera de celda de tabla)."""
    t   = analysis['type']
    nv  = analysis['n_valid']
    nm  = analysis['n_missing']
    S   = STYLES
    if full_width:
        col_w = [TW * 0.60, TW * 0.18, TW * 0.22]
    else:
        col_w = [TW * 0.50, TW * 0.14, TW * 0.16]

    if t == 'categorical':
        rows_df = analysis['table'][analysis['table']['Respuesta'] != 'Total']
        data = [
            [Paragraph('Respuesta', S['tbl_hdr']),
             Paragraph('Frecuencia', S['tbl_hdr']),
             Paragraph('Porcentaje válido', S['tbl_hdr'])],
        ]
        for _, row in rows_df.iterrows():
            data.append([
                Paragraph(str(row['Respuesta']), S['tbl_cell']),
                Paragraph(str(int(row['Frecuencia'])), S['tbl_cell_c']),
                Paragraph(f"{row['Porcentaje válido']:.1f}%", S['tbl_cell_c']),
            ])
        data.append([
            Paragraph('<b>Total</b>', S['tbl_total']),
            Paragraph(f'<b>{nv}</b>', S['tbl_total']),
            Paragraph('<b>100.0%</b>', S['tbl_total']),
        ])

    elif t == 'multiple_response':
        tbl_df = analysis['table'].sort_values('Frecuencia', ascending=False)
        data = [
            [Paragraph('Categoría', S['tbl_hdr']),
             Paragraph('Frecuencia', S['tbl_hdr']),
             Paragraph('% del total', S['tbl_hdr'])],
        ]
        for _, row in tbl_df.iterrows():
            data.append([
                Paragraph(str(row['Categoría']), S['tbl_cell']),
                Paragraph(str(int(row['Frecuencia'])), S['tbl_cell_c']),
                Paragraph(f"{row['% del total']:.1f}%", S['tbl_cell_c']),
            ])

    elif t == 'numeric':
        summ = analysis.get('summary') or {}
        if not summ:
            return []
        keys = list(summ.keys())
        vals = [str(v) for v in summ.values()]
        col_w2 = [TW * 0.80 / len(keys)] * len(keys)
        data = [
            [Paragraph(k, S['tbl_hdr']) for k in keys],
            [Paragraph(v, S['tbl_cell_c']) for v in vals],
        ]
        tbl = Table(data, colWidths=col_w2, repeatRows=1)
        tbl.setStyle(_tbl_style_simple(len(data)))
        return [tbl]

    elif t == 'multiselect_expanded':
        rows_df = analysis['table']
        n_resp = analysis['n_valid']
        if full_width:
            col_w = [TW * 0.60, TW * 0.18, TW * 0.22]
        else:
            col_w = [TW * 0.50, TW * 0.14, TW * 0.16]
        data = [
            [Paragraph('Respuesta', S['tbl_hdr']),
             Paragraph('Frecuencia', S['tbl_hdr']),
             Paragraph('% respondentes', S['tbl_hdr'])],
        ]
        for _, row in rows_df.iterrows():
            data.append([
                Paragraph(str(row['Respuesta']), S['tbl_cell']),
                Paragraph(str(int(row['Frecuencia'])), S['tbl_cell_c']),
                Paragraph(f"{row['Porcentaje válido']:.1f}%", S['tbl_cell_c']),
            ])
        tbl = Table(data, colWidths=col_w, repeatRows=1)
        tbl.setStyle(_tbl_style_simple(len(data)))
        flowables = [tbl]
        flowables.append(Paragraph(
            f"* Respuesta múltiple. % calculados sobre {n_resp} respondentes. No suman 100%.",
            S['note']))
        return flowables

    elif t == 'gastos_group':
        tbl_df = analysis['table']
        if full_width:
            col_w = [TW * 0.46, TW * 0.18, TW * 0.18, TW * 0.18]
        else:
            col_w = [TW * 0.40, TW * 0.15, TW * 0.15, TW * 0.10]
        data = [
            [Paragraph('Rubro', S['tbl_hdr']),
             Paragraph('N respondentes', S['tbl_hdr']),
             Paragraph('% del total', S['tbl_hdr']),
             Paragraph('Promedio (RD$)', S['tbl_hdr'])],
        ]
        for _, row in tbl_df.iterrows():
            data.append([
                Paragraph(str(row['Rubro']), S['tbl_cell']),
                Paragraph(str(int(row['N respondentes'])), S['tbl_cell_c']),
                Paragraph(f"{row['% del total']:.1f}%", S['tbl_cell_c']),
                Paragraph(f"RD${row['Promedio (RD$)']:,.1f}", S['tbl_cell_c']),
            ])
        tbl = Table(data, colWidths=col_w, repeatRows=1)
        tbl.setStyle(_tbl_style_simple(len(data)))
        return [tbl]

    else:
        return []

    tbl = Table(data, colWidths=col_w, repeatRows=1)
    tbl.setStyle(_tbl_style_simple(len(data)))
    return [tbl]


def _tbl_style_simple(nrows):
    """Estilo de tabla limpio como en el modelo (sin color en encabezado)."""
    style = [
        ('FONTNAME', (0, 0), (-1, 0), 'Helvetica-Bold'),
        ('FONTSIZE', (0, 0), (-1, -1), 8.5),
        ('ALIGN', (1, 0), (-1, -1), 'CENTER'),
        ('ALIGN', (0, 0), (0, -1), 'LEFT'),
        ('VALIGN', (0, 0), (-1, -1), 'MIDDLE'),
        ('GRID', (0, 0), (-1, -1), 0.3, C_LGRAY),
        ('LEFTPADDING', (0, 0), (-1, -1), 4),
        ('RIGHTPADDING', (0, 0), (-1, -1), 4),
        ('TOPPADDING', (0, 0), (-1, -1), 3),
        ('BOTTOMPADDING', (0, 0), (-1, -1), 3),
        # Fila de encabezado: fondo muy claro
        ('BACKGROUND', (0, 0), (-1, 0), HexColor('#E8F4FC')),
        # Filas alternas
        ('ROWBACKGROUNDS', (0, 1), (-1, -2), [white, C_TABLE_ALT]),
        # Última fila (Total): fondo suave
        ('BACKGROUND', (0, nrows-1), (-1, nrows-1), HexColor('#D6E9F8')),
        ('FONTNAME', (0, nrows-1), (-1, nrows-1), 'Helvetica-Bold'),
    ]
    return TableStyle(style)


# ── Bloque de pregunta (2 columnas: interpretación+gráfico, luego tabla completa) ─
def _question_block(analysis, chart_path, chart_id_label, interpretation):
    """Retorna lista de flowables para una pregunta siguiendo el estilo del modelo.

    Layout:
      Título (full width)
      2-col Table: [interpretación | gráfico]   ← solo texto + imagen (nunca tabla)
      Tabla de frecuencias (full width, puede paginarse)
    """
    S = STYLES
    question = analysis['question']
    nv  = analysis.get('n_valid', analysis.get('n_total', 0))
    nm  = analysis.get('n_missing', 0)
    nt  = nv + nm
    elements = []

    # ── Título ────────────────────────────────────────────────────────────────
    elements.append(Paragraph(question, S['h3']))

    # ── Celda izquierda: solo interpretación ─────────────────────────────────
    left_w  = TW * 0.55
    right_w = TW * 0.45

    interp_para = Paragraph(f"<b>Interpretación:</b> {interpretation}", S['interp'])
    left_content = [interp_para]
    if nm > 0:
        left_content.append(Paragraph(f"Sin respuesta: {nm} caso(s).", S['note']))
    if analysis.get('condition_note'):
        left_content.append(Paragraph(analysis['condition_note'], S['note']))
    if analysis['type'] == 'multiple_response':
        left_content.append(Paragraph(
            f"Nota: Pregunta de respuesta múltiple. % calculados sobre N={nt}. No suman 100%.",
            S['note']))

    # ── Celda derecha: etiqueta + gráfico ────────────────────────────────────
    right_content = []
    if chart_id_label:
        right_content.append(Paragraph(chart_id_label, S['chart_label']))
    img_obj = _img(chart_path, right_w - 4*mm, 9*cm) if chart_path else None
    if img_obj:
        right_content.append(img_obj)
    else:
        right_content.append(Spacer(1, 0.5*cm))

    # ── Tabla 2 columnas (interpretación | gráfico) — sin tabla de frecuencias ──
    two_col = Table(
        [[left_content, right_content]],
        colWidths=[left_w, right_w],
    )
    two_col.setStyle(TableStyle([
        ('VALIGN', (0, 0), (-1, -1), 'TOP'),
        ('LEFTPADDING', (0, 0), (-1, -1), 0),
        ('RIGHTPADDING', (0, 0), (-1, -1), 2),
        ('TOPPADDING', (0, 0), (-1, -1), 0),
        ('BOTTOMPADDING', (0, 0), (-1, -1), 0),
    ]))
    elements.append(two_col)
    elements.append(Spacer(1, 2*mm))

    # ── Tabla de frecuencias (ancho completo, puede fluir entre páginas) ──────
    ft_flowables = _freq_table(analysis, full_width=True)
    elements.extend(ft_flowables)

    elements.append(Spacer(1, 3*mm))
    elements.append(HRFlowable(width='100%', thickness=0.3, color=C_LGRAY, spaceAfter=4))
    return elements


# ── Portada exacta al modelo ───────────────────────────────────────────────────
def _portada(S):
    story = []
    story.append(Spacer(1, 2.5*cm))
    story.append(Paragraph(
        "EMPRESA DISTRIBUIDORA DE ELECTRICIDAD DEL NORTE (EDENORTE)", S['cover_inst']))
    story.append(Paragraph("UNIDAD EJECUTORA DE PROYECTOS (UEP)", S['cover_inst']))
    story.append(Paragraph("DIRECCIÓN DE PROYECTOS FINANCIADOS", S['cover_inst']))
    story.append(Spacer(1, 0.6*cm))
    story.append(HRFlowable(width='80%', thickness=1, color=C_PRIMARY,
                              spaceAfter=12, hAlign='CENTER'))
    story.append(Paragraph(
        "PROGRAMA DE MEJORAMIENTO DE REDES MEDIA Y BAJA TENSIÓN Y "
        "NORMALIZACIÓN DE CLIENTES DE LAS EMPRESAS DISTRIBUIDORAS DE "
        "ELECTRICIDAD A NIVEL NACIONAL",
        S['cover_title']
    ))
    story.append(Spacer(1, 0.4*cm))
    story.append(Paragraph("Préstamo BIRF 9624-DO", S['cover_sub']))
    story.append(Spacer(1, 0.3*cm))
    story.append(Paragraph(
        "Informe Etapa 3 Estrategia de Gestión Social", S['cover_sub']))
    story.append(Spacer(1, 0.3*cm))
    story.append(Paragraph(
        "Diagnóstico de las características socioeconómicas de las comunidades.<br/>"
        "Diagnóstico del estado actual de la prestación del servicio de energía.",
        S['cover_sub']
    ))
    story.append(Spacer(1, 0.5*cm))
    story.append(Paragraph(f"Subproyecto", S['cover_meta']))
    story.append(Paragraph(f"{config.LOT}: {config.SUBPROJECT}", S['cover_meta']))
    story.append(Spacer(1, 0.6*cm))
    story.append(Paragraph(config.REPORT_DATE, S['cover_meta']))
    story.append(Paragraph(f"{config.CITY}, {config.COUNTRY}", S['cover_meta']))
    story.append(PageBreak())
    return story


# ── Índice ─────────────────────────────────────────────────────────────────────
def _indice(S):
    story = []
    story.append(Paragraph("Índice", S['h1']))
    indice_items = [
        "I. Introducción",
        "II. Levantamiento de la línea de base de las características del Subproyecto",
        "III. Evaluación Participativa del estado de la infraestructura",
        "IV. Presentación de los Resultados del Diagnóstico a las Partes Interesadas",
        "Anexo 1. Resultados de las encuestas de hogares",
        "VI. Resultados de las encuestas de comercios",
        "VII. Conclusiones generales",
        "Anexo II",
    ]
    for item in indice_items:
        story.append(Paragraph(f"&nbsp;&nbsp;&nbsp;{item}", S['body']))
    story.append(PageBreak())
    return story


# ── Secciones narrativas ───────────────────────────────────────────────────────
def _intro_section(S):
    story = []
    story.append(Paragraph("I. Introducción", S['h1']))
    intro = (
        "El indicador de resultado de esta etapa es: Disponer de una línea de base comparada (LBC) "
        "como instrumento de referencia para el sistema de monitoreo y evaluaciones (de proceso y de "
        "impacto) del proyecto.<br/><br/>"
        "Las actividades de esta etapa son las siguientes:"
    )
    story.append(Paragraph(intro, S['body']))

    # Tabla de actividades (igual al modelo)
    act_data = [
        [Paragraph('<b>Actividad</b>', STYLES['tbl_hdr']),
         Paragraph('<b>Insumos</b>', STYLES['tbl_hdr']),
         Paragraph('<b>Instrumentos</b>', STYLES['tbl_hdr']),
         Paragraph('<b>Resultados</b>', STYLES['tbl_hdr']),
         Paragraph('<b>Indicador</b>', STYLES['tbl_hdr'])],
        [
            Paragraph('3.1 Levantamiento de la línea de base', STYLES['tbl_cell']),
            Paragraph('Material gastable y personal entrenado', STYLES['tbl_cell']),
            Paragraph('Estudio Diagnóstico Social-Comercial', STYLES['tbl_cell']),
            Paragraph('Informe de resultados del Estudio', STYLES['tbl_cell']),
            Paragraph('Línea de base que permite identificar cambios cualitativos y cuantitativos', STYLES['tbl_cell']),
        ],
        [
            Paragraph('3.2 Evaluación participativa de la infraestructura', STYLES['tbl_cell']),
            Paragraph('Cámara fotográfica y de video', STYLES['tbl_cell']),
            Paragraph('Ficha de Evaluación', STYLES['tbl_cell']),
            Paragraph('Informe de Evaluación Participativa', STYLES['tbl_cell']),
            Paragraph('Evaluación realizada por al menos el 85% de los miembros del COSE', STYLES['tbl_cell']),
        ],
        [
            Paragraph('3.3 Presentación de resultados', STYLES['tbl_cell']),
            Paragraph('Informe de resultados e Información Comercial', STYLES['tbl_cell']),
            Paragraph('Presentación en PowerPoint', STYLES['tbl_cell']),
            Paragraph('Minuta de reunión, evidencia fotográfica y listado de asistencia', STYLES['tbl_cell']),
            Paragraph('Participación de al menos el 85% de las partes interesadas', STYLES['tbl_cell']),
        ],
    ]
    col_ws = [TW*0.18, TW*0.17, TW*0.18, TW*0.25, TW*0.22]
    act_tbl = Table(act_data, colWidths=col_ws, repeatRows=1)
    act_tbl.setStyle(TableStyle([
        ('BACKGROUND', (0, 0), (-1, 0), HexColor('#E8F4FC')),
        ('FONTNAME', (0, 0), (-1, 0), 'Helvetica-Bold'),
        ('FONTSIZE', (0, 0), (-1, -1), 8.5),
        ('GRID', (0, 0), (-1, -1), 0.3, C_LGRAY),
        ('VALIGN', (0, 0), (-1, -1), 'TOP'),
        ('LEFTPADDING', (0, 0), (-1, -1), 4),
        ('RIGHTPADDING', (0, 0), (-1, -1), 4),
        ('TOPPADDING', (0, 0), (-1, -1), 3),
        ('BOTTOMPADDING', (0, 0), (-1, -1), 3),
        ('ROWBACKGROUNDS', (0, 1), (-1, -1), [white, C_TABLE_ALT]),
    ]))
    story.append(act_tbl)
    story.append(Spacer(1, 0.3*cm))
    story.append(Paragraph(
        f"El presente informe consolida y analiza los datos levantados de las encuestas realizadas "
        f"de: Hogares y Comercios.",
        S['body']
    ))
    story.append(PageBreak())
    return story


def _lote_section(S, n_hogares, n_comercios):
    story = []
    story.append(Paragraph(
        f"II. Levantamiento de la línea de base de las características del Subproyecto {config.SUBPROJECT}",
        S['h1']
    ))
    txt = (
        f"Para la recopilación de la información y el establecimiento de la Línea Base, se realizó un "
        f"Estudio Social-Comercial en la zona a intervenir con el subproyecto, aplicando una muestra de "
        f"{n_hogares} encuestas a hogares y {n_comercios} comercios. Este estudio, con una multiplicidad "
        f"de variables, pretende conocer la dinámica interna de cada sector para identificar los hábitos "
        f"de consumo, las percepciones sobre el servicio, las vulnerabilidades socioeconómicas y la "
        f"disposición al pago de los usuarios, garantizando así un diagnóstico preciso que oriente las "
        f"estrategias de intervención y gestión social."
    )
    story.append(Paragraph(txt, S['body']))

    # Tabla de indicadores
    ind_data = [
        [Paragraph('<b>Indicador</b>', STYLES['tbl_hdr']),
         Paragraph('<b>Definición operativa</b>', STYLES['tbl_hdr']),
         Paragraph('<b>Obtención de datos</b>', STYLES['tbl_hdr']),
         Paragraph('<b>Unidad de medida</b>', STYLES['tbl_hdr'])],
        [Paragraph('Clientes Contratados', STYLES['tbl_cell']),
         Paragraph('Cantidad de clientes registrados en el sistema con medición', STYLES['tbl_cell']),
         Paragraph('Base de Datos Distribuidora', STYLES['tbl_cell']),
         Paragraph('% de conexiones con contratos', STYLES['tbl_cell'])],
        [Paragraph('Costo Energía Alternativa', STYLES['tbl_cell']),
         Paragraph('Gasto incurrido por interrupciones del servicio', STYLES['tbl_cell']),
         Paragraph('Estudio Socio-Económico', STYLES['tbl_cell']),
         Paragraph('Costo promedio por hogar/comercio', STYLES['tbl_cell'])],
        [Paragraph('Bienestar – Recreación', STYLES['tbl_cell']),
         Paragraph('Mejoramiento de las condiciones de vida', STYLES['tbl_cell']),
         Paragraph('Estudio Socio-Económico', STYLES['tbl_cell']),
         Paragraph('% de hogares con más de 4 horas de recreación', STYLES['tbl_cell'])],
    ]
    ind_tbl = Table(ind_data, colWidths=[TW*0.22, TW*0.32, TW*0.23, TW*0.23], repeatRows=1)
    ind_tbl.setStyle(TableStyle([
        ('BACKGROUND', (0, 0), (-1, 0), HexColor('#E8F4FC')),
        ('FONTNAME', (0, 0), (-1, 0), 'Helvetica-Bold'),
        ('FONTSIZE', (0, 0), (-1, -1), 8.5),
        ('GRID', (0, 0), (-1, -1), 0.3, C_LGRAY),
        ('VALIGN', (0, 0), (-1, -1), 'TOP'),
        ('LEFTPADDING', (0, 0), (-1, -1), 4),
        ('RIGHTPADDING', (0, 0), (-1, -1), 4),
        ('TOPPADDING', (0, 0), (-1, -1), 3),
        ('BOTTOMPADDING', (0, 0), (-1, -1), 3),
        ('ROWBACKGROUNDS', (0, 1), (-1, -1), [white, C_TABLE_ALT]),
    ]))
    story.append(ind_tbl)
    story.append(PageBreak())
    return story


def _eval_section(S):
    story = []
    story.append(Paragraph(
        "III. Evaluación Participativa del estado de la infraestructura de distribución "
        "eléctrica en la zona (redes de distribución, luminarias y acometidas).",
        S['h1']
    ))
    story.append(Paragraph(
        "Esta actividad tuvo como objetivo principal documentar la realidad de las comunidades "
        "impactadas a través de la ejecución de encuestas y un diagnóstico de campo exhaustivo. "
        "Con la participación activa del equipo de Gestores Sociales, se llevó a cabo una "
        "inspección visual orientada a calificar la condición actual de las redes de distribución, "
        "el nivel de deficiencia en el alumbrado público y la seguridad de las acometidas domiciliarias.",
        S['body']
    ))
    return story


def _presentacion_section(S):
    story = []
    story.append(Spacer(1, 0.3*cm))
    story.append(Paragraph(
        "IV. Presentación de los Resultados del Diagnóstico a las Partes Interesadas",
        S['h1']
    ))
    story.append(Paragraph(
        "Los resultados del diagnóstico socioeconómico y de la evaluación participativa de redes "
        f"se presentaron a las partes interesadas del subproyecto {config.LOT} ({config.SUBPROJECT}). "
        "La tabla siguiente resume las zonas donde se presentaron los resultados.",
        S['body']
    ))
    pres_data = [
        [Paragraph('<b>Zona / Sector</b>', STYLES['tbl_hdr']),
         Paragraph('<b>Fecha de presentación</b>', STYLES['tbl_hdr']),
         Paragraph('<b>Cantidad de participantes</b>', STYLES['tbl_hdr']),
         Paragraph('<b>Partes interesadas</b>', STYLES['tbl_hdr'])],
        [Paragraph('Área del subproyecto', STYLES['tbl_cell']),
         Paragraph(config.REPORT_DATE, STYLES['tbl_cell']),
         Paragraph('—', STYLES['tbl_cell_c']),
         Paragraph('Líderes comunitarios, EDENORTE', STYLES['tbl_cell'])],
    ]
    pres_tbl = Table(pres_data, colWidths=[TW*0.25, TW*0.22, TW*0.22, TW*0.31], repeatRows=1)
    pres_tbl.setStyle(TableStyle([
        ('BACKGROUND', (0, 0), (-1, 0), HexColor('#E8F4FC')),
        ('FONTNAME', (0, 0), (-1, 0), 'Helvetica-Bold'),
        ('FONTSIZE', (0, 0), (-1, -1), 8.5),
        ('GRID', (0, 0), (-1, -1), 0.3, C_LGRAY),
        ('VALIGN', (0, 0), (-1, -1), 'MIDDLE'),
        ('LEFTPADDING', (0, 0), (-1, -1), 4),
        ('TOPPADDING', (0, 0), (-1, -1), 3),
        ('BOTTOMPADDING', (0, 0), (-1, -1), 3),
    ]))
    story.append(pres_tbl)
    story.append(PageBreak())
    return story


# ── Conclusiones (exactamente como el modelo) ─────────────────────────────────
def _conclusiones(S, hog_analyses, com_analyses):
    story = []
    story.append(Paragraph("VII. Conclusiones generales", S['h1']))
    story.append(Paragraph(
        "Los resultados muestran una base amplia para caracterizar tanto la situación de los hogares "
        "como la operación de los comercios y su relación con el servicio eléctrico. "
        "Las conclusiones deben interpretarse considerando que algunos campos presentan omisiones "
        "y variaciones de escritura. Los principales patrones identificados en variables clave son los siguientes:",
        S['body']
    ))

    def top_resp(a):
        if a['type'] == 'categorical' and 'table' in a:
            rows = a['table'][a['table']['Respuesta'] != 'Total']
            if not rows.empty:
                r = rows.iloc[0]
                return str(r['Respuesta']), float(r['Porcentaje válido']), int(a['n_valid'])
        if a['type'] == 'multiple_response' and 'table' in a:
            rows = a['table'].sort_values('Frecuencia', ascending=False)
            if not rows.empty:
                r = rows.iloc[0]
                return str(r['Categoría']), float(r['% del total']), int(a['n_valid'])
        return None, None, None

    # Hogares
    story.append(Paragraph("Hogares", S['h2']))
    hog_key = [
        '10. Condición del servicio eléctrico',
        '18. Calidad del servicio eléctrico',
        '22. ¿Paga sin retraso la factura?',
        '24. ¿Gestión Social ha impartido charlas de uso racional?',
        '31. ¿Cuántas horas de energía recibe diariamente?',
        '43. ¿El alumbrado público es suficiente y adecuado?',
        '8. Principal fuente de ingreso',
        '14. ¿Consumo subsidiado por Bono Luz?',
        '32. ¿Tiene usted inversor?',
        '44. Condiciones del alumbrado público',
    ]
    for q in hog_key:
        for a in hog_analyses:
            if a['col'] == q and a['n_valid'] > 0:
                cat, pct, nv = top_resp(a)
                if cat and pct is not None:
                    q_num_m = re.match(r'^(\d+[a-z]?\.?\s*)', q)
                    q_num = q_num_m.group(1) if q_num_m else ''
                    q_label = _clean(q)
                    story.append(Paragraph(
                        f"<b>{q_num}{q_label}:</b> la respuesta más frecuente fue "
                        f"&quot;{cat}&quot; ({pct:.1f}% de {nv} respuestas válidas).",
                        S['concl_body']
                    ))
                break

    # Comercios
    story.append(Spacer(1, 0.3*cm))
    story.append(Paragraph("Comercios", S['h2']))
    com_key = [
        '10. Condición del servicio eléctrico',
        '22. ¿Paga regularmente el servicio eléctrico?',
        '26. Calidad del servicio eléctrico',
        '30. ¿Cómo afectan las horas/calidad del servicio a sus clientes?',
        '33. ¿Ha perdido materia prima u oportunidad de negocio (últimos 6 meses)?',
        '4. Tipo de establecimiento',
        '25. Servicio más prioritario para pagar',
        '34. Fuente principal cuando no hay suministro',
    ]
    for q in com_key:
        for a in com_analyses:
            if a['col'] == q and a['n_valid'] > 0:
                cat, pct, nv = top_resp(a)
                if cat and pct is not None:
                    q_num_m = re.match(r'^(\d+[a-z]?\.?\s*)', q)
                    q_num = q_num_m.group(1) if q_num_m else ''
                    q_label = _clean(q)
                    story.append(Paragraph(
                        f"<b>{q_num}{q_label}:</b> la respuesta más frecuente fue "
                        f"&quot;{cat}&quot; ({pct:.1f}% de {nv} respuestas válidas).",
                        S['concl_body']
                    ))
                break

    return story


# ── FUNCIÓN PRINCIPAL ─────────────────────────────────────────────────────────
def build_pdf(hog_analyses, com_analyses, chart_map, interpret_map):
    os.makedirs(config.PDF_DIR, exist_ok=True)
    S = STYLES

    n_hog = (hog_analyses[0]['n_valid'] + hog_analyses[0]['n_missing']
             if hog_analyses else 0)
    n_com = (com_analyses[0]['n_valid'] + com_analyses[0]['n_missing']
             if com_analyses else 0)

    doc = SimpleDocTemplate(
        config.OUTPUT_PDF,
        pagesize=LETTER,
        leftMargin=MARGIN, rightMargin=MARGIN,
        topMargin=MARGIN + 1.0*cm, bottomMargin=MARGIN + 0.5*cm,
        title=config.PROJECT_NAME,
        author=config.INSTITUTION,
    )

    story = []

    # Portada
    story.extend(_portada(S))

    # Índice
    story.extend(_indice(S))

    # I. Introducción
    story.extend(_intro_section(S))

    # II. Levantamiento
    story.extend(_lote_section(S, n_hog, n_com))

    # III. Evaluación Participativa
    story.extend(_eval_section(S))

    # IV. Presentación de resultados
    story.extend(_presentacion_section(S))

    # ── ANEXO 1: HOGARES ───────────────────────────────────────────────────────
    story.append(Paragraph("Anexo 1. Resultados de las encuestas de hogares", S['h1']))
    story.append(Paragraph(
        f"Esta sección analiza por separado los {n_hog} registros de Hogares.", S['body']))

    hog_chart_counter = 1
    for analysis in hog_analyses:
        col = analysis['col']
        chart_path    = chart_map.get(('hogares', col))
        interpretation= interpret_map.get(('hogares', col), '')
        has_chart = (chart_path is not None and analysis['type'] != 'numeric')
        chart_label = f"Gráfico H-{hog_chart_counter}" if has_chart else ""
        if has_chart:
            hog_chart_counter += 1
        story.extend(_question_block(analysis, chart_path, chart_label, interpretation))

    story.append(PageBreak())

    # ── VI. COMERCIOS ──────────────────────────────────────────────────────────
    story.append(Paragraph("VI. Resultados de las encuestas de comercios", S['h1']))
    story.append(Paragraph(
        f"Esta sección analiza por separado los {n_com} registros de la pestaña Comercios.", S['body']))

    com_chart_counter = 1
    for analysis in com_analyses:
        col = analysis['col']
        chart_path     = chart_map.get(('comercios', col))
        interpretation = interpret_map.get(('comercios', col), '')
        has_chart = (chart_path is not None and analysis['type'] != 'numeric')
        chart_label = f"Gráfico C-{com_chart_counter}" if has_chart else ""
        if has_chart:
            com_chart_counter += 1
        story.extend(_question_block(analysis, chart_path, chart_label, interpretation))

    story.append(PageBreak())

    # ── VII. CONCLUSIONES ──────────────────────────────────────────────────────
    story.extend(_conclusiones(S, hog_analyses, com_analyses))

    # Build
    doc.build(story, onFirstPage=_header_footer, onLaterPages=_header_footer)
    print(f"  ✓ PDF guardado: {config.OUTPUT_PDF}")
