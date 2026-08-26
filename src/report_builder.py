"""Construye el documento Word institucional."""
import os, re, io
from docx import Document
from docx.shared import Pt, Cm, RGBColor, Inches
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.enum.table import WD_TABLE_ALIGNMENT
from docx.oxml.ns import qn
from docx.oxml import OxmlElement
import sys
sys.path.insert(0, os.path.dirname(os.path.dirname(os.path.abspath(__file__))))
import config

# ─── Helpers de color ────────────────────────────────────────────────────────
def _rgb(hex_color):
    h = hex_color.lstrip('#')
    return RGBColor(int(h[0:2], 16), int(h[2:4], 16), int(h[4:6], 16))

def _set_cell_bg(cell, hex_color):
    tc = cell._tc
    tcPr = tc.get_or_add_tcPr()
    shd = OxmlElement('w:shd')
    shd.set(qn('w:val'), 'clear')
    shd.set(qn('w:color'), 'auto')
    shd.set(qn('w:fill'), hex_color.lstrip('#'))
    tcPr.append(shd)

def _set_cell_borders(table):
    """Borde sutil para todas las celdas de la tabla."""
    for row in table.rows:
        for cell in row.cells:
            tcPr = cell._tc.get_or_add_tcPr()
            borders = OxmlElement('w:tcBorders')
            for side in ('top', 'left', 'bottom', 'right', 'insideH', 'insideV'):
                b = OxmlElement(f'w:{side}')
                b.set(qn('w:val'), 'single')
                b.set(qn('w:sz'), '4')
                b.set(qn('w:space'), '0')
                b.set(qn('w:color'), 'BFBFBF')
                borders.append(b)
            tcPr.append(borders)

def _keep_with_next(paragraph):
    pPr = paragraph._p.get_or_add_pPr()
    kwn = OxmlElement('w:keepWithNext')
    pPr.append(kwn)

def _page_break(doc):
    doc.add_page_break()

# ─── Estilos base ─────────────────────────────────────────────────────────────
def _setup_styles(doc):
    styles = doc.styles
    # Normal
    normal = styles['Normal']
    normal.font.name = config.FONT_NAME
    normal.font.size = Pt(config.FONT_SIZE_BODY)
    # Heading 1
    h1 = styles['Heading 1']
    h1.font.name = config.FONT_NAME
    h1.font.size = Pt(15)
    h1.font.bold = True
    h1.font.color.rgb = _rgb(config.COLOR_PRIMARY)
    # Heading 2
    h2 = styles['Heading 2']
    h2.font.name = config.FONT_NAME
    h2.font.size = Pt(13)
    h2.font.bold = True
    h2.font.color.rgb = _rgb(config.COLOR_SECONDARY)
    # Heading 3
    h3 = styles['Heading 3']
    h3.font.name = config.FONT_NAME
    h3.font.size = Pt(11)
    h3.font.bold = True
    h3.font.color.rgb = _rgb(config.COLOR_PRIMARY)

# ─── Encabezado y pie de página ───────────────────────────────────────────────
def _add_header_footer(section):
    header = section.header
    p = header.paragraphs[0] if header.paragraphs else header.add_paragraph()
    p.clear()
    p.alignment = WD_ALIGN_PARAGRAPH.RIGHT
    run = p.add_run(config.HEADER_TITLE)
    run.font.name = config.FONT_NAME
    run.font.size = Pt(9)
    run.font.color.rgb = _rgb(config.COLOR_PRIMARY)
    # Línea separadora
    pPr = p._p.get_or_add_pPr()
    pBdr = OxmlElement('w:pBdr')
    bottom = OxmlElement('w:bottom')
    bottom.set(qn('w:val'), 'single')
    bottom.set(qn('w:sz'), '6')
    bottom.set(qn('w:space'), '1')
    bottom.set(qn('w:color'), config.COLOR_PRIMARY.lstrip('#'))
    pBdr.append(bottom)
    pPr.append(pBdr)

    footer = section.footer
    fp = footer.paragraphs[0] if footer.paragraphs else footer.add_paragraph()
    fp.clear()
    fp.alignment = WD_ALIGN_PARAGRAPH.CENTER
    run = fp.add_run(f"{config.INSTITUTION} – {config.PROJECT_NAME} | {config.REPORT_DATE} | ")
    run.font.name = config.FONT_NAME
    run.font.size = Pt(8)
    run.font.color.rgb = _rgb('#666666')
    # Número de página
    fldChar1 = OxmlElement('w:fldChar')
    fldChar1.set(qn('w:fldCharType'), 'begin')
    instrText = OxmlElement('w:instrText')
    instrText.text = 'PAGE'
    fldChar2 = OxmlElement('w:fldChar')
    fldChar2.set(qn('w:fldCharType'), 'end')
    run2 = fp.add_run()
    run2._r.append(fldChar1)
    run2._r.append(instrText)
    run2._r.append(fldChar2)
    run2.font.size = Pt(8)

# ─── Portada ──────────────────────────────────────────────────────────────────
def _add_cover(doc):
    section = doc.sections[0]
    section.page_height = Cm(27.94)
    section.page_width  = Cm(21.59)
    section.top_margin    = Cm(config.MARGINS_CM)
    section.bottom_margin = Cm(config.MARGINS_CM)
    section.left_margin   = Cm(config.MARGINS_CM + 0.5)
    section.right_margin  = Cm(config.MARGINS_CM)
    _add_header_footer(section)

    doc.add_paragraph()
    doc.add_paragraph()

    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    run = p.add_run(config.INSTITUTION)
    run.font.name = config.FONT_NAME
    run.font.size = Pt(28)
    run.font.bold = True
    run.font.color.rgb = _rgb(config.COLOR_PRIMARY)

    p2 = doc.add_paragraph()
    p2.alignment = WD_ALIGN_PARAGRAPH.CENTER
    run2 = p2.add_run(config.PROJECT_NAME.upper())
    run2.font.name = config.FONT_NAME
    run2.font.size = Pt(20)
    run2.font.bold = True
    run2.font.color.rgb = _rgb(config.COLOR_SECONDARY)

    doc.add_paragraph()

    for label, value in [
        ("Subproyecto:", config.SUBPROJECT),
        ("Lote:", config.LOT),
        ("Fecha:", config.REPORT_DATE),
        ("País:", config.COUNTRY),
    ]:
        p3 = doc.add_paragraph()
        p3.alignment = WD_ALIGN_PARAGRAPH.CENTER
        r_label = p3.add_run(label + " ")
        r_label.font.name = config.FONT_NAME
        r_label.font.size = Pt(12)
        r_label.font.bold = True
        r_label.font.color.rgb = _rgb(config.COLOR_TEXT)
        r_val = p3.add_run(value)
        r_val.font.name = config.FONT_NAME
        r_val.font.size = Pt(12)
        r_val.font.color.rgb = _rgb(config.COLOR_TEXT)

    _page_break(doc)

# ─── Párrafo de texto ──────────────────────────────────────────────────────────
def _add_body_text(doc, text, bold=False, italic=False, color=None, size=None, align=WD_ALIGN_PARAGRAPH.JUSTIFY):
    p = doc.add_paragraph()
    p.alignment = align
    pf = p.paragraph_format
    pf.space_after = Pt(4)
    run = p.add_run(text)
    run.font.name = config.FONT_NAME
    run.font.size = Pt(size or config.FONT_SIZE_BODY)
    run.bold = bold
    run.italic = italic
    if color:
        run.font.color.rgb = _rgb(color)
    return p

# ─── Tabla de frecuencia ──────────────────────────────────────────────────────
def _add_freq_table(doc, analysis, chart_id_label):
    t = analysis['type']
    n_valid   = analysis['n_valid']
    n_missing = analysis['n_missing']
    n_total   = n_valid + n_missing

    if t == 'categorical':
        tbl_data = analysis['table']
        rows_data = tbl_data[tbl_data['Respuesta'] != 'Total']
        total_row = tbl_data[tbl_data['Respuesta'] == 'Total']

        headers = ['Respuesta', 'Frecuencia', 'Porcentaje válido']
        table = doc.add_table(rows=1, cols=3)
        table.alignment = WD_TABLE_ALIGNMENT.CENTER
        table.style = 'Table Grid'

        # Encabezado
        hdr_cells = table.rows[0].cells
        for i, h in enumerate(headers):
            hdr_cells[i].text = h
            hdr_cells[i].paragraphs[0].runs[0].font.bold = True
            hdr_cells[i].paragraphs[0].runs[0].font.name = config.FONT_NAME
            hdr_cells[i].paragraphs[0].runs[0].font.size = Pt(9)
            hdr_cells[i].paragraphs[0].runs[0].font.color.rgb = _rgb('#FFFFFF')
            _set_cell_bg(hdr_cells[i], config.COLOR_TABLE_HDR)
            hdr_cells[i].paragraphs[0].alignment = WD_ALIGN_PARAGRAPH.CENTER

        for idx, row in rows_data.iterrows():
            row_cells = table.add_row().cells
            row_cells[0].text = str(row['Respuesta'])
            row_cells[1].text = str(int(row['Frecuencia']))
            row_cells[2].text = f"{row['Porcentaje válido']:.1f}%"
            for c in row_cells:
                c.paragraphs[0].runs[0].font.name = config.FONT_NAME
                c.paragraphs[0].runs[0].font.size = Pt(9)
            row_cells[1].paragraphs[0].alignment = WD_ALIGN_PARAGRAPH.CENTER
            row_cells[2].paragraphs[0].alignment = WD_ALIGN_PARAGRAPH.CENTER
            # Filas alternas
            if idx % 2 == 0:
                for c in row_cells:
                    _set_cell_bg(c, config.COLOR_TABLE_ALT)

        # Fila total
        if not total_row.empty:
            tr = table.add_row().cells
            tr[0].text = 'Total válido'
            tr[1].text = str(int(total_row.iloc[0]['Frecuencia']))
            tr[2].text = '100.0%'
            for c in tr:
                c.paragraphs[0].runs[0].font.bold = True
                c.paragraphs[0].runs[0].font.name = config.FONT_NAME
                c.paragraphs[0].runs[0].font.size = Pt(9)
                _set_cell_bg(c, '#D6E4F0')
            tr[1].paragraphs[0].alignment = WD_ALIGN_PARAGRAPH.CENTER
            tr[2].paragraphs[0].alignment = WD_ALIGN_PARAGRAPH.CENTER

        # Fila sin respuesta
        if n_missing > 0:
            mr = table.add_row().cells
            mr[0].text = 'Sin respuesta'
            mr[1].text = str(n_missing)
            mr[2].text = '–'
            for c in mr:
                c.paragraphs[0].runs[0].font.italic = True
                c.paragraphs[0].runs[0].font.name = config.FONT_NAME
                c.paragraphs[0].runs[0].font.size = Pt(9)
                c.paragraphs[0].runs[0].font.color.rgb = _rgb('#777777')

    elif t == 'multiple_response':
        tbl_data = analysis['table'].sort_values('Frecuencia', ascending=False)
        headers = ['Categoría', 'Frecuencia', '% del total']
        table = doc.add_table(rows=1, cols=3)
        table.alignment = WD_TABLE_ALIGNMENT.CENTER
        table.style = 'Table Grid'

        hdr_cells = table.rows[0].cells
        for i, h in enumerate(headers):
            hdr_cells[i].text = h
            hdr_cells[i].paragraphs[0].runs[0].font.bold = True
            hdr_cells[i].paragraphs[0].runs[0].font.name = config.FONT_NAME
            hdr_cells[i].paragraphs[0].runs[0].font.size = Pt(9)
            hdr_cells[i].paragraphs[0].runs[0].font.color.rgb = _rgb('#FFFFFF')
            _set_cell_bg(hdr_cells[i], config.COLOR_TABLE_HDR)
            hdr_cells[i].paragraphs[0].alignment = WD_ALIGN_PARAGRAPH.CENTER

        for idx, row in tbl_data.iterrows():
            rc = table.add_row().cells
            rc[0].text = str(row['Categoría'])
            rc[1].text = str(int(row['Frecuencia']))
            rc[2].text = f"{row['% del total']:.1f}%"
            for c in rc:
                c.paragraphs[0].runs[0].font.name = config.FONT_NAME
                c.paragraphs[0].runs[0].font.size = Pt(9)
            if idx % 2 == 0:
                for c in rc:
                    _set_cell_bg(c, config.COLOR_TABLE_ALT)

        note_p = doc.add_paragraph()
        note_p.alignment = WD_ALIGN_PARAGRAPH.LEFT
        rn = note_p.add_run(f"Nota: Pregunta de respuesta múltiple. Los % se calculan sobre el total de encuestados (N={analysis['n_total']}). Los porcentajes no suman 100%.")
        rn.font.italic = True
        rn.font.size = Pt(8)
        rn.font.name = config.FONT_NAME
        rn.font.color.rgb = _rgb('#555555')

    elif t in ('multiselect_expanded',):
        tbl_data = analysis['table'].sort_values('Frecuencia', ascending=False)
        headers = ['Respuesta', 'Frecuencia', 'Porcentaje válido']
        table = doc.add_table(rows=1, cols=3)
        table.alignment = WD_TABLE_ALIGNMENT.CENTER
        table.style = 'Table Grid'
        hdr_cells = table.rows[0].cells
        for i, h in enumerate(headers):
            hdr_cells[i].text = h
            hdr_cells[i].paragraphs[0].runs[0].font.bold = True
            hdr_cells[i].paragraphs[0].runs[0].font.name = config.FONT_NAME
            hdr_cells[i].paragraphs[0].runs[0].font.size = Pt(9)
            hdr_cells[i].paragraphs[0].runs[0].font.color.rgb = _rgb('#FFFFFF')
            _set_cell_bg(hdr_cells[i], config.COLOR_TABLE_HDR)
            hdr_cells[i].paragraphs[0].alignment = WD_ALIGN_PARAGRAPH.CENTER
        for idx, row in tbl_data.iterrows():
            rc = table.add_row().cells
            rc[0].text = str(row['Respuesta'])
            rc[1].text = str(int(row['Frecuencia']))
            rc[2].text = f"{row['Porcentaje válido']:.1f}%"
            for c in rc:
                c.paragraphs[0].runs[0].font.name = config.FONT_NAME
                c.paragraphs[0].runs[0].font.size = Pt(9)
            rc[1].paragraphs[0].alignment = WD_ALIGN_PARAGRAPH.CENTER
            rc[2].paragraphs[0].alignment = WD_ALIGN_PARAGRAPH.CENTER
            if idx % 2 == 0:
                for c in rc: _set_cell_bg(c, config.COLOR_TABLE_ALT)
        note_p = doc.add_paragraph()
        rn = note_p.add_run(
            f"Nota: Pregunta de respuesta múltiple. % calculados sobre {analysis['n_valid']} respondentes. "
            f"Los porcentajes no suman 100%.")
        rn.font.italic = True; rn.font.size = Pt(8)
        rn.font.name = config.FONT_NAME; rn.font.color.rgb = _rgb('#555555')
        _set_cell_borders(table)
        doc.add_paragraph()
        return

    elif t == 'gastos_group':
        tbl_data = analysis['table']
        headers = ['Rubro', 'N respondentes', '% del total', 'Promedio (RD$)']
        table = doc.add_table(rows=1, cols=4)
        table.alignment = WD_TABLE_ALIGNMENT.CENTER
        table.style = 'Table Grid'
        hdr_cells = table.rows[0].cells
        for i, h in enumerate(headers):
            hdr_cells[i].text = h
            hdr_cells[i].paragraphs[0].runs[0].font.bold = True
            hdr_cells[i].paragraphs[0].runs[0].font.name = config.FONT_NAME
            hdr_cells[i].paragraphs[0].runs[0].font.size = Pt(9)
            hdr_cells[i].paragraphs[0].runs[0].font.color.rgb = _rgb('#FFFFFF')
            _set_cell_bg(hdr_cells[i], config.COLOR_TABLE_HDR)
            hdr_cells[i].paragraphs[0].alignment = WD_ALIGN_PARAGRAPH.CENTER
        for idx, row in tbl_data.iterrows():
            rc = table.add_row().cells
            rc[0].text = str(row['Rubro'])
            rc[1].text = str(int(row['N respondentes']))
            rc[2].text = f"{row['% del total']:.1f}%"
            rc[3].text = f"RD${row['Promedio (RD$)']:,.1f}"
            for c in rc:
                c.paragraphs[0].runs[0].font.name = config.FONT_NAME
                c.paragraphs[0].runs[0].font.size = Pt(9)
            for c in rc[1:]: c.paragraphs[0].alignment = WD_ALIGN_PARAGRAPH.CENTER
            if idx % 2 == 0:
                for c in rc: _set_cell_bg(c, config.COLOR_TABLE_ALT)
        _set_cell_borders(table)
        doc.add_paragraph()
        return

    elif t == 'numeric':
        summ = analysis.get('summary')
        if not summ:
            return
        headers = list(summ.keys())
        table = doc.add_table(rows=2, cols=len(headers))
        table.alignment = WD_TABLE_ALIGNMENT.CENTER
        table.style = 'Table Grid'
        hdr_cells = table.rows[0].cells
        val_cells = table.rows[1].cells
        for i, h in enumerate(headers):
            hdr_cells[i].text = h
            hdr_cells[i].paragraphs[0].runs[0].font.bold = True
            hdr_cells[i].paragraphs[0].runs[0].font.name = config.FONT_NAME
            hdr_cells[i].paragraphs[0].runs[0].font.size = Pt(9)
            hdr_cells[i].paragraphs[0].runs[0].font.color.rgb = _rgb('#FFFFFF')
            _set_cell_bg(hdr_cells[i], config.COLOR_TABLE_HDR)
            hdr_cells[i].paragraphs[0].alignment = WD_ALIGN_PARAGRAPH.CENTER
            val_cells[i].text = str(summ[h])
            val_cells[i].paragraphs[0].runs[0].font.name = config.FONT_NAME
            val_cells[i].paragraphs[0].runs[0].font.size = Pt(9)
            val_cells[i].paragraphs[0].alignment = WD_ALIGN_PARAGRAPH.CENTER
            _set_cell_bg(val_cells[i], config.COLOR_TABLE_ALT)

    _set_cell_borders(table)
    doc.add_paragraph()

# ─── Imagen de gráfico ────────────────────────────────────────────────────────
def _add_chart_image(doc, chart_path, chart_id_label, caption):
    if not chart_path or not os.path.exists(chart_path):
        return
    p_img = doc.add_paragraph()
    p_img.alignment = WD_ALIGN_PARAGRAPH.CENTER
    run = p_img.add_run()
    run.add_picture(chart_path, width=Inches(5.5))

    p_cap = doc.add_paragraph()
    p_cap.alignment = WD_ALIGN_PARAGRAPH.CENTER
    rc = p_cap.add_run(f"{chart_id_label}. {caption}")
    rc.font.italic = True
    rc.font.size = Pt(8.5)
    rc.font.name = config.FONT_NAME
    rc.font.color.rgb = _rgb('#444444')
    doc.add_paragraph()

# ─── Sección de una pregunta ──────────────────────────────────────────────────
def _add_question_section(doc, analysis, chart_path, chart_id_label, interpretation):
    question = analysis['question']
    q_clean = re.sub(r'^\d+[a-z]?\.\s*', '', question).strip()

    # Título de la pregunta
    h = doc.add_heading(question, level=3)
    h.alignment = WD_ALIGN_PARAGRAPH.LEFT
    _keep_with_next(h)

    # Universo
    n_valid   = analysis['n_valid']
    n_missing = analysis['n_missing']
    n_total   = n_valid + n_missing
    p_uni = doc.add_paragraph()
    p_uni.alignment = WD_ALIGN_PARAGRAPH.LEFT
    ru = p_uni.add_run(f"Total de registros: {n_total}   |   Respuestas válidas: {n_valid}   |   Sin respuesta: {n_missing}")
    ru.font.size = Pt(8.5)
    ru.font.italic = True
    ru.font.name = config.FONT_NAME
    ru.font.color.rgb = _rgb('#555555')
    _keep_with_next(p_uni)

    # Gráfico
    if chart_path:
        _add_chart_image(doc, chart_path, chart_id_label, q_clean)

    # Interpretación
    p_it = doc.add_paragraph()
    p_it.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
    pf = p_it.paragraph_format
    pf.space_after = Pt(4)
    rl = p_it.add_run("Interpretación: ")
    rl.font.bold = True
    rl.font.name = config.FONT_NAME
    rl.font.size = Pt(config.FONT_SIZE_BODY)
    ri = p_it.add_run(interpretation)
    ri.font.name = config.FONT_NAME
    ri.font.size = Pt(config.FONT_SIZE_BODY)

    # Tabla
    _add_freq_table(doc, analysis, chart_id_label)

    # Línea separadora ligera
    sep = doc.add_paragraph()
    pPr = sep._p.get_or_add_pPr()
    pBdr = OxmlElement('w:pBdr')
    bot = OxmlElement('w:bottom')
    bot.set(qn('w:val'), 'single')
    bot.set(qn('w:sz'), '2')
    bot.set(qn('w:color'), 'DDDDDD')
    pBdr.append(bot)
    pPr.append(pBdr)

# ─── Secciones narrativas ─────────────────────────────────────────────────────
INTRO_TEXT = """El presente informe corresponde al diagnóstico social y comercial realizado en el marco del programa {project} de {institution}, {lot}. El estudio tiene como objetivo identificar las características sociodemográficas y económicas de los hogares y comercios ubicados en el área de influencia del subproyecto {subproject}, así como evaluar la percepción de los usuarios respecto al servicio eléctrico recibido.

La información fue recolectada mediante encuestas estructuradas aplicadas a una muestra representativa de hogares y establecimientos comerciales en la zona de intervención. Los resultados presentados en este documento reflejan el análisis estadístico de los datos levantados en campo, los cuales constituyen la línea de base para el seguimiento y evaluación del proyecto."""

METHODOLOGY_TEXT = """El levantamiento de información se realizó a través de un proceso de encuestación participativa que incluyó visitas directas a los hogares y establecimientos comerciales del área de subproyecto. El equipo de encuestadores aplicó formularios digitales diseñados para capturar variables sociales, económicas y relacionadas con el servicio eléctrico.

Los instrumentos de recolección contemplaron preguntas sobre composición familiar, condición socioeconómica, acceso al servicio eléctrico, calidad del suministro, hábitos de pago, y percepción general del servicio. La supervisión del proceso estuvo a cargo de coordinadores de campo que verificaron la coherencia y completitud de los formularios aplicados."""

PARTICIPATORY_TEXT = """En el marco de la Evaluación Participativa, se desarrollaron actividades de socialización con los actores clave del área de intervención. Estas actividades permitieron identificar las principales necesidades y expectativas de la comunidad en relación con el servicio eléctrico, así como validar los resultados preliminares del diagnóstico con los propios beneficiarios del proyecto.

Los hallazgos de esta evaluación se integran en el análisis general y constituyen un insumo fundamental para la planificación de las acciones de mejora del servicio."""

PRESENTATION_TEXT = """Los resultados del diagnóstico fueron presentados a las partes interesadas del proyecto, incluyendo representantes de la empresa distribuidora, autoridades locales y líderes comunitarios. En este espacio se discutieron los principales hallazgos y se establecieron compromisos de seguimiento para el período de implementación del subproyecto.

La presentación permitió validar la información levantada e identificar oportunidades de mejora en la prestación del servicio y en la relación con los usuarios."""


def build_doc(hog_analyses, com_analyses, chart_map, interpret_map):
    """
    hog_analyses, com_analyses: listas de dict de análisis
    chart_map: {(population, col) → chart_path}
    interpret_map: {(population, col) → interpretación}
    """
    doc = Document()
    _setup_styles(doc)
    _add_cover(doc)

    # ── I. Introducción ────────────────────────────────────────────────────
    doc.add_heading('I. Introducción', level=1)
    _add_body_text(doc, INTRO_TEXT.format(
        project=config.PROJECT_NAME, institution=config.INSTITUTION,
        lot=config.LOT, subproject=config.SUBPROJECT
    ))
    _page_break(doc)

    # ── II. Levantamiento ──────────────────────────────────────────────────
    doc.add_heading('II. Levantamiento de la Línea de Base', level=1)
    _add_body_text(doc, METHODOLOGY_TEXT)
    _page_break(doc)

    # ── III. Evaluación Participativa ──────────────────────────────────────
    doc.add_heading('III. Evaluación Participativa del Estado de la Infraestructura', level=1)
    _add_body_text(doc, PARTICIPATORY_TEXT)
    _page_break(doc)

    # ── IV. Presentación de Resultados ────────────────────────────────────
    doc.add_heading('IV. Presentación de los Resultados del Diagnóstico', level=1)
    _add_body_text(doc, PRESENTATION_TEXT)
    _page_break(doc)

    # ── ANEXO 1: HOGARES ──────────────────────────────────────────────────
    doc.add_heading('ANEXO 1. Resultados de las Encuestas de Hogares', level=1)
    _add_body_text(doc, f"El análisis a continuación comprende {sum(1 for a in hog_analyses if a['n_valid'] > 0)} variables levantadas en la encuesta de hogares. Los datos provienen de la hoja '{config.HOUSEHOLDS_SHEET}' del archivo de registro de campo.")
    doc.add_paragraph()

    hog_chart_counter = 1
    for analysis in hog_analyses:
        col = analysis['col']
        chart_path = chart_map.get(('hogares', col))
        interpretation = interpret_map.get(('hogares', col), '')
        chart_label = f"Gráfico H-{hog_chart_counter}" if chart_path else ""
        if chart_path:
            hog_chart_counter += 1
        _add_question_section(doc, analysis, chart_path, chart_label, interpretation)

    _page_break(doc)

    # ── VI. COMERCIOS ─────────────────────────────────────────────────────
    doc.add_heading('VI. Resultados de las Encuestas de Comercios', level=1)
    _add_body_text(doc, f"El análisis a continuación comprende {sum(1 for a in com_analyses if a['n_valid'] > 0)} variables levantadas en la encuesta de establecimientos comerciales. Los datos provienen de la hoja '{config.BUSINESSES_SHEET}'.")
    doc.add_paragraph()

    com_chart_counter = 1
    for analysis in com_analyses:
        col = analysis['col']
        chart_path = chart_map.get(('comercios', col))
        interpretation = interpret_map.get(('comercios', col), '')
        chart_label = f"Gráfico C-{com_chart_counter}" if chart_path else ""
        if chart_path:
            com_chart_counter += 1
        _add_question_section(doc, analysis, chart_path, chart_label, interpretation)

    _page_break(doc)

    # ── VII. CONCLUSIONES ─────────────────────────────────────────────────
    doc.add_heading('VII. Conclusiones Generales', level=1)
    _build_conclusions(doc, hog_analyses, com_analyses)

    # Guardar
    os.makedirs(config.WORD_DIR, exist_ok=True)
    doc.save(config.OUTPUT_DOCX)
    print(f"  ✓ Word guardado: {config.OUTPUT_DOCX}")
    return doc


def _top_category(analysis):
    if analysis['type'] == 'categorical' and 'table' in analysis:
        rows = analysis['table'][analysis['table']['Respuesta'] != 'Total']
        if not rows.empty:
            r = rows.iloc[0]
            import re
            cat = re.sub(r'^\d+[\.\)]\s*', '', str(r['Respuesta'])).strip()
            pct = r['Porcentaje válido']
            return cat, pct
    if analysis['type'] == 'multiple_response' and 'table' in analysis:
        rows = analysis['table'].sort_values('Frecuencia', ascending=False)
        if not rows.empty:
            r = rows.iloc[0]
            cat = str(r['Categoría'])
            pct = r['% del total']
            return cat, pct
    return None, None


def _build_conclusions(doc, hog_analyses, com_analyses):
    import re
    # Hogares
    doc.add_heading('Hogares', level=2)
    _add_body_text(doc, "A continuación se presentan los principales hallazgos del diagnóstico de hogares:", bold=False)

    hog_key_qs = [
        '10. Condición del servicio eléctrico',
        '18. Calidad del servicio eléctrico',
        '22. ¿Paga sin retraso la factura?',
        '31. ¿Cuántas horas de energía recibe diariamente?',
        '32. ¿Tiene usted inversor?',
        '34. ¿Tiene planta eléctrica?',
        '43. ¿El alumbrado público es suficiente y adecuado?',
        '44. Condiciones del alumbrado público',
        '8. Principal fuente de ingreso',
        '14. ¿Consumo subsidiado por Bono Luz?',
    ]

    n_items = 0
    for q in hog_key_qs:
        for a in hog_analyses:
            if a['col'] == q and a['n_valid'] > 0:
                cat, pct = _top_category(a)
                if cat and pct is not None:
                    label = re.sub(r'^\d+[a-z]?\.\s*', '', q).strip()
                    p = doc.add_paragraph(style='List Number')
                    run = p.add_run(f"{label}: ")
                    run.font.bold = True
                    run.font.name = config.FONT_NAME
                    run.font.size = Pt(10.5)
                    run2 = p.add_run(
                        f"La respuesta predominante fue '{cat}', representando el {pct:.1f}% "
                        f"de los {a['n_valid']} hogares con respuesta válida."
                    )
                    run2.font.name = config.FONT_NAME
                    run2.font.size = Pt(10.5)
                    n_items += 1
                break

    doc.add_paragraph()

    # Comercios
    doc.add_heading('Comercios', level=2)
    _add_body_text(doc, "Los principales hallazgos del diagnóstico de establecimientos comerciales son:", bold=False)

    com_key_qs = [
        '10. Condición del servicio eléctrico',
        '26. Calidad del servicio eléctrico',
        '22. ¿Paga regularmente el servicio eléctrico?',
        '29. Horas de energía eléctrica que recibe diariamente',
        '30. ¿Cómo afectan las horas/calidad del servicio a sus clientes?',
        '33. ¿Ha perdido materia prima u oportunidad de negocio (últimos 6 meses)?',
        '34. Fuente principal cuando no hay suministro',
        '4. Tipo de establecimiento',
        '6. El local comercial es',
        '16. Consumo mensual (KWH)',
    ]

    for q in com_key_qs:
        for a in com_analyses:
            if a['col'] == q and a['n_valid'] > 0:
                cat, pct = _top_category(a)
                if cat and pct is not None:
                    label = re.sub(r'^\d+[a-z]?\.\s*', '', q).strip()
                    p = doc.add_paragraph(style='List Number')
                    run = p.add_run(f"{label}: ")
                    run.font.bold = True
                    run.font.name = config.FONT_NAME
                    run.font.size = Pt(10.5)
                    run2 = p.add_run(
                        f"La respuesta predominante fue '{cat}', representando el {pct:.1f}% "
                        f"de los {a['n_valid']} comercios con respuesta válida."
                    )
                    run2.font.name = config.FONT_NAME
                    run2.font.size = Pt(10.5)
                break

    doc.add_paragraph()
    _add_body_text(doc,
        f"Los resultados del diagnóstico constituyen la línea de base para el seguimiento y evaluación "
        f"del {config.PROJECT_NAME}, {config.LOT}, subproyecto {config.SUBPROJECT}. "
        f"Las conclusiones aquí presentadas derivan exclusivamente de los datos recopilados en campo "
        f"durante el proceso de encuestación.",
        italic=True, color='#444444'
    )
