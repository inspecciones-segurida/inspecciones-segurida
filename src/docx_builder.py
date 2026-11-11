"""Construcción del informe Word (python-docx) con la estructura del documento modelo.

Estructura:
  Portada · Índice · I. Introducción · II. Levantamiento de la línea de base ·
  III. Evaluación Participativa · IV. Presentación de resultados ·
  Anexo 1. Resultados de las encuestas de hogares · VI. Resultados de las encuestas de
  comercios · VII. Conclusiones generales · Anexo II. Nota metodológica y control de calidad

Cada pregunta: título → gráfico → interpretación → tabla → nota de base.
"""
from datetime import datetime

from docx import Document
from docx.enum.section import WD_SECTION
from docx.enum.table import WD_TABLE_ALIGNMENT, WD_CELL_VERTICAL_ALIGNMENT
from docx.enum.text import WD_ALIGN_PARAGRAPH, WD_BREAK, WD_TAB_ALIGNMENT
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Pt, Cm, RGBColor, Emu

import config
from src.utils import fmt_pct, fmt_num, Log

MESES = ["enero", "febrero", "marzo", "abril", "mayo", "junio", "julio", "agosto", "septiembre",
         "octubre", "noviembre", "diciembre"]


def _rgb(hexs):
    h = hexs.lstrip("#")
    return RGBColor(int(h[0:2], 16), int(h[2:4], 16), int(h[4:6], 16))


C = {k: _rgb(v) for k, v in config.COLORS.items()}


# ─────────────────────────────────────────────────────────────────────────────
# Helpers XML
# ─────────────────────────────────────────────────────────────────────────────
def _add_field(par, instr, placeholder=""):
    r = par.add_run()
    f1 = OxmlElement("w:fldChar"); f1.set(qn("w:fldCharType"), "begin")
    r._r.append(f1)
    r2 = par.add_run()
    it = OxmlElement("w:instrText"); it.set(qn("xml:space"), "preserve"); it.text = f" {instr} "
    r2._r.append(it)
    r3 = par.add_run()
    f2 = OxmlElement("w:fldChar"); f2.set(qn("w:fldCharType"), "separate")
    r3._r.append(f2)
    r4 = par.add_run(placeholder)
    r5 = par.add_run()
    f3 = OxmlElement("w:fldChar"); f3.set(qn("w:fldCharType"), "end")
    r5._r.append(f3)
    return r4


def _shade(cell, hexcolor):
    tcPr = cell._tc.get_or_add_tcPr()
    sh = OxmlElement("w:shd")
    sh.set(qn("w:val"), "clear"); sh.set(qn("w:color"), "auto"); sh.set(qn("w:fill"), hexcolor.lstrip("#"))
    tcPr.append(sh)


def _cell_borders(cell, **kw):
    tcPr = cell._tc.get_or_add_tcPr()
    b = tcPr.find(qn("w:tcBorders"))
    if b is None:
        b = OxmlElement("w:tcBorders"); tcPr.append(b)
    for edge, (sz, color) in kw.items():
        e = OxmlElement(f"w:{edge}")
        e.set(qn("w:val"), "single" if sz else "nil"); e.set(qn("w:sz"), str(sz))
        e.set(qn("w:space"), "0"); e.set(qn("w:color"), color.lstrip("#"))
        b.append(e)


def _table_borders(tbl, color="BFBFBF", sz=4, inside_v=False):
    tblPr = tbl._tbl.tblPr
    b = OxmlElement("w:tblBorders")
    for edge in ["top", "left", "bottom", "right", "insideH", "insideV"]:
        e = OxmlElement(f"w:{edge}")
        on = edge in ("top", "bottom", "insideH") or (inside_v and edge in ("insideV", "left", "right"))
        e.set(qn("w:val"), "single" if on else "nil"); e.set(qn("w:sz"), str(sz))
        e.set(qn("w:space"), "0"); e.set(qn("w:color"), color)
        b.append(e)
    tblPr.append(b)


def _cant_split(row, header=False):
    trPr = row._tr.get_or_add_trPr()
    e = OxmlElement("w:cantSplit"); trPr.append(e)
    if header:
        h = OxmlElement("w:tblHeader"); trPr.append(h)


def _cell_margins(tbl, top=40, bottom=40, left=90, right=90):
    tblPr = tbl._tbl.tblPr
    m = OxmlElement("w:tblCellMar")
    for k, v in dict(top=top, bottom=bottom, left=left, right=right).items():
        e = OxmlElement(f"w:{k}"); e.set(qn("w:w"), str(v)); e.set(qn("w:type"), "dxa"); m.append(e)
    tblPr.append(m)


def _para_border_bottom(par, color, sz=6):
    pPr = par._p.get_or_add_pPr()
    b = OxmlElement("w:pBdr")
    e = OxmlElement("w:bottom")
    e.set(qn("w:val"), "single"); e.set(qn("w:sz"), str(sz)); e.set(qn("w:space"), "1")
    e.set(qn("w:color"), color.lstrip("#"))
    b.append(e); pPr.append(b)


def _placeholder(par, what):
    r = par.add_run(f"[COMPLETAR: {what}]")
    r.font.color.rgb = C["placeholder"]
    r.bold = True
    return r


# ─────────────────────────────────────────────────────────────────────────────
class ReportBuilder:
    def __init__(self, populations, interpretations, conclusions, findings, checks):
        self.pops = populations
        self.interp = interpretations
        self.concl = conclusions
        self.findings = findings
        self.checks = checks
        self.doc = Document()
        self._setup()

    # ── estilos y página ────────────────────────────────────────────────────
    def _setup(self):
        d = self.doc
        sec = d.sections[0]
        if config.PAGE_SIZE.lower() == "a4":
            sec.page_width, sec.page_height = Cm(21.0), Cm(29.7)
        else:
            sec.page_width, sec.page_height = Cm(21.59), Cm(27.94)
        m = config.MARGINS_CM
        sec.top_margin, sec.bottom_margin = Cm(m["top"]), Cm(m["bottom"])
        sec.left_margin, sec.right_margin = Cm(m["left"]), Cm(m["right"])
        sec.header_distance, sec.footer_distance = Cm(1.2), Cm(1.0)
        self.text_width = sec.page_width - sec.left_margin - sec.right_margin

        st = d.styles
        normal = st["Normal"]
        normal.font.name = config.FONT_NAME
        normal.font.size = Pt(config.FONT_SIZE_BODY)
        normal.font.color.rgb = C["text"]
        normal.element.rPr.rFonts.set(qn("w:eastAsia"), config.FONT_NAME)
        pf = normal.paragraph_format
        pf.space_after = Pt(6); pf.line_spacing = 1.12
        pf.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
        pf.widow_control = True
        for name, size, color, before, after in [("Heading 1", 15, "primary", 6, 10),
                                                 ("Heading 2", 12.5, "primary", 14, 6),
                                                 ("Heading 3", 11.5, "text", 12, 4),
                                                 ("Title", 20, "primary", 0, 6)]:
            s = st[name]
            s.font.name = config.FONT_NAME
            s.font.size = Pt(size)
            s.font.bold = True
            s.font.italic = False
            s.font.color.rgb = C[color]
            rpr = s.element.get_or_add_rPr()
            rf = rpr.find(qn("w:rFonts"))
            if rf is None:
                rf = OxmlElement("w:rFonts"); rpr.append(rf)
            for a in ("w:ascii", "w:hAnsi", "w:eastAsia", "w:cs"):
                rf.set(qn(a), config.FONT_NAME)
            for a in ("w:asciiTheme", "w:hAnsiTheme", "w:eastAsiaTheme", "w:cstheme"):
                if rf.get(qn(a)) is not None:
                    del rf.attrib[qn(a)]
            s.paragraph_format.space_before = Pt(before)
            s.paragraph_format.space_after = Pt(after)
            s.paragraph_format.keep_with_next = True
            s.paragraph_format.alignment = WD_ALIGN_PARAGRAPH.LEFT
        for lvl in (1, 2):
            try:
                ts = st[f"TOC {lvl}"]
            except KeyError:
                ts = st.add_style(f"TOC {lvl}", 1)
            ts.font.name = config.FONT_NAME
            ts.font.size = Pt(11 if lvl == 1 else 10.5)
            ts.font.bold = lvl == 1
            ts.paragraph_format.left_indent = Cm(0 if lvl == 1 else 0.6)
            ts.paragraph_format.space_after = Pt(4)
        # estilos propios
        for name, size, color, italic, bold, align in [
                ("Nota", 8.5, "muted", True, False, WD_ALIGN_PARAGRAPH.LEFT),
                ("Tabla", config.FONT_SIZE_TABLE, "text", False, False, WD_ALIGN_PARAGRAPH.LEFT),
                ("Interpretacion", 10.5, "text", False, False, WD_ALIGN_PARAGRAPH.JUSTIFY),
                ("Portada", 12, "text", False, False, WD_ALIGN_PARAGRAPH.CENTER)]:
            s = st.add_style(name, 1)
            s.base_style = st["Normal"]
            s.font.size = Pt(size); s.font.italic = italic; s.font.bold = bold
            s.font.color.rgb = C[color]
            s.paragraph_format.alignment = align
            s.paragraph_format.space_after = Pt(2 if name == "Tabla" else 4)
            s.paragraph_format.space_before = Pt(0)
            if name == "Tabla":
                s.paragraph_format.line_spacing = 1.0
        # que Word actualice campos (índice) al abrir
        settings = d.settings.element
        uf = OxmlElement("w:updateFields"); uf.set(qn("w:val"), "true")
        settings.append(uf)
        # idioma
        lang = OxmlElement("w:lang"); lang.set(qn("w:val"), "es-DO")
        normal.element.rPr.append(lang)

    def _header_footer(self, sec):
        sec.different_first_page_header_footer = True
        hp = sec.header.paragraphs[0]
        hp.style = self.doc.styles["Normal"]
        hp.paragraph_format.alignment = WD_ALIGN_PARAGRAPH.LEFT
        hp.paragraph_format.tab_stops.add_tab_stop(self.text_width, WD_TAB_ALIGNMENT.RIGHT)
        r = hp.add_run(config.HEADER_TITLE)
        r.font.size = Pt(9); r.font.color.rgb = C["muted"]
        hp.add_run("\t")
        pr = _add_field(hp, "PAGE", "1")
        for run in hp.runs[-5:]:
            run.font.size = Pt(9); run.font.color.rgb = C["muted"]
        _para_border_bottom(hp, config.COLORS["accent"], 6)
        fp = sec.footer.paragraphs[0]
        fp.style = self.doc.styles["Normal"]
        fp.paragraph_format.alignment = WD_ALIGN_PARAGRAPH.CENTER
        lot = self.lot
        parts = [config.INSTITUTION, lot, (f"Subproyecto {config.SUBPROJECT}" if config.SUBPROJECT else "")]
        r = fp.add_run(" · ".join(p for p in parts if p))
        r.font.size = Pt(8); r.font.color.rgb = C["muted"]

    # ── utilidades de contenido ─────────────────────────────────────────────
    def p(self, text="", style=None, bold_prefix=None, align=None, keep=False, size=None, space_after=None):
        par = self.doc.add_paragraph(style=style)
        if bold_prefix:
            r = par.add_run(bold_prefix); r.bold = True
        if text:
            r = par.add_run(text)
            if size:
                r.font.size = Pt(size)
        if align is not None:
            par.paragraph_format.alignment = align
        if keep:
            par.paragraph_format.keep_with_next = True
        if space_after is not None:
            par.paragraph_format.space_after = Pt(space_after)
        return par

    def h(self, text, level):
        return self.doc.add_heading(text, level)

    def page_break(self):
        self.doc.add_paragraph().add_run().add_break(WD_BREAK.PAGE)

    def table(self, header, rows, widths_cm, align=None, total_rows=(), keep=True, font=None, note=None):
        """Tabla institucional: encabezado azul claro, filas finas, totales en negrita.
        `note` se agrega como última fila combinada (sin bordes) para que nunca se separe."""
        t = self.doc.add_table(rows=1 + len(rows) + (1 if note else 0), cols=len(header))
        t.alignment = WD_TABLE_ALIGNMENT.CENTER
        t.autofit = False
        _table_borders(t, color=config.COLORS["accent"].lstrip("#"))
        _cell_margins(t)
        align = align or (["L"] + ["C"] * (len(header) - 1))
        amap = {"L": WD_ALIGN_PARAGRAPH.LEFT, "C": WD_ALIGN_PARAGRAPH.CENTER, "R": WD_ALIGN_PARAGRAPH.RIGHT}
        for i, row in enumerate([header] + rows):
            tr = t.rows[i]
            _cant_split(tr, header=(i == 0))
            is_total = (i - 1) in total_rows
            for j, val in enumerate(row):
                cell = tr.cells[j]
                cell.width = Cm(widths_cm[j])
                cell.vertical_alignment = WD_CELL_VERTICAL_ALIGNMENT.CENTER
                par = cell.paragraphs[0]
                par.style = self.doc.styles["Tabla"]
                par.paragraph_format.alignment = amap[align[j]] if i else (
                    WD_ALIGN_PARAGRAPH.LEFT if align[j] == "L" else WD_ALIGN_PARAGRAPH.CENTER)
                r = par.add_run("" if val is None else str(val))
                if font:
                    r.font.size = Pt(font)
                if i == 0:
                    r.bold = True; r.font.color.rgb = C["primary"]
                    _shade(cell, config.COLORS["light"])
                elif is_total:
                    r.bold = True
                    _shade(cell, "F2F2F2")
                if keep:
                    par.paragraph_format.keep_with_next = True
        if note:
            tr = t.rows[-1]
            _cant_split(tr)
            cell = tr.cells[0].merge(tr.cells[-1])
            nil = (0, "FFFFFF")
            _cell_borders(cell, bottom=nil, left=nil, right=nil)
            par = cell.paragraphs[0]
            par.style = self.doc.styles["Nota"]
            par.paragraph_format.space_before = Pt(2)
            par.add_run(note)
        for j, w in enumerate(widths_cm):
            t.columns[j].width = Cm(w)
        return t

    # ── portada ─────────────────────────────────────────────────────────────
    def cover(self):
        d = self.doc
        sp = lambda n: self.p("", space_after=n)
        sp(30)
        for i, line in enumerate([config.INSTITUTION_FULL] + config.INSTITUTION_UNITS):
            par = self.p(line, "Portada", space_after=2)
            par.runs[0].bold = True; par.runs[0].font.color.rgb = C["primary"]
            par.runs[0].font.size = Pt(13 if i == 0 else 12)
        sp(10)
        rule = self.p("", "Portada", space_after=14)
        _para_border_bottom(rule, config.COLORS["primary"], 12)
        par = self.p(config.PROJECT_NAME, "Portada", space_after=16)
        par.runs[0].bold = True; par.runs[0].font.size = Pt(16)
        par.paragraph_format.line_spacing = 1.2
        self.p(config.LOAN, "Portada", space_after=10).runs[0].font.size = Pt(12)
        par = self.p(config.REPORT_STAGE, "Portada", space_after=10)
        par.runs[0].bold = True
        for line in config.REPORT_SUBTITLE:
            self.p(line, "Portada", space_after=2).runs[0].font.size = Pt(11)
        sp(24)
        par = self.p("Subproyecto", "Portada", space_after=2)
        par = self.doc.add_paragraph(style="Portada")
        r = par.add_run(f"{self.lot}: " if self.lot else ""); r.bold = True
        if config.SUBPROJECT:
            par.add_run(config.SUBPROJECT).bold = True
        else:
            _placeholder(par, "subproyecto en config.py")
        sp(40)
        par = self.doc.add_paragraph(style="Portada")
        par.add_run(self.report_date)
        par = self.doc.add_paragraph(style="Portada")
        if config.CITY:
            par.add_run(f"{config.CITY}, {config.COUNTRY}")
        else:
            _placeholder(par, "ciudad"); par.add_run(f", {config.COUNTRY}")
        self.page_break()

    def toc(self):
        par = self.p("Índice", align=WD_ALIGN_PARAGRAPH.LEFT)
        par.runs[0].bold = True; par.runs[0].font.size = Pt(15); par.runs[0].font.color.rgb = C["primary"]
        par = self.doc.add_paragraph()
        _add_field(par, 'TOC \\o "1-2" \\h \\z \\u', "Haga clic derecho y seleccione «Actualizar campo» para generar el índice.")
        self.page_break()

    # ── secciones narrativas ────────────────────────────────────────────────
    def intro(self):
        self.h("I. Introducción", 1)
        self.p("El indicador de resultado de esta etapa es: disponer de una línea de base comparada (LBC) "
               "como instrumento de referencia para el sistema de monitoreo y evaluaciones (de proceso y de "
               "impacto) del proyecto.")
        self.p("Las actividades de esta etapa son las siguientes:", keep=True)
        rows = [
            ["3.1 Levantamiento de la línea de base", "Material gastable y personal entrenado",
             "Estudio Diagnóstico Social-Comercial", "Informe de resultados del estudio",
             "Línea de base que permite identificar cambios cualitativos y cuantitativos"],
            ["3.2 Evaluación participativa de la infraestructura", "Cámara fotográfica y de video",
             "Ficha de evaluación", "Informe de evaluación participativa",
             "Evaluación realizada por al menos el 85% de los miembros del COSE"],
            ["3.3 Presentación de resultados", "Informe de resultados e información comercial",
             "Presentación en PowerPoint", "Minuta de reunión, evidencia fotográfica y listado de asistencia",
             "Participación de al menos el 85% de las partes interesadas"],
        ]
        self.table(["Actividad", "Insumos", "Instrumentos", "Resultados", "Indicador"], rows,
                   [3.1, 2.9, 3.0, 3.4, 4.1], align=["L"] * 5, font=9)
        self.p("", space_after=4)
        n_h = self.pops["hogares"][1]["n_rows"] if "hogares" in self.pops else 0
        n_c = self.pops["comercios"][1]["n_rows"] if "comercios" in self.pops else 0
        self.p(f"El presente informe consolida y analiza los datos levantados mediante las encuestas aplicadas "
               f"a {n_h} hogares y {n_c} comercios del área de intervención"
               f"{' (' + self.lot + ')' if self.lot else ''}. Todos los resultados estadísticos se calculan "
               "directamente a partir de las bases de datos de las encuestas.")

    def baseline(self):
        sub = config.SUBPROJECT
        self.h(f"II. Levantamiento de la línea de base de las características del Subproyecto"
               f"{' ' + sub if sub else ''}", 1)
        n_h = self.pops["hogares"][1]["n_rows"] if "hogares" in self.pops else 0
        n_c = self.pops["comercios"][1]["n_rows"] if "comercios" in self.pops else 0
        self.p(f"Para la recopilación de la información y el establecimiento de la línea de base se realizó un "
               f"estudio social-comercial en la zona a intervenir con el subproyecto, aplicando {n_h} encuestas "
               f"a hogares y {n_c} encuestas a comercios. Este estudio, con una multiplicidad de variables, "
               "permite conocer la dinámica interna de cada sector para identificar los hábitos de consumo, las "
               "percepciones sobre el servicio, las vulnerabilidades socioeconómicas y la disposición de pago de "
               "los usuarios, como insumo para orientar las estrategias de intervención y gestión social.")
        # cobertura
        rows = []
        periods = []
        for pop, (vars_, info) in self.pops.items():
            df = info["df"]
            z = df["Zona"].value_counts() if "Zona" in df.columns else {}
            nz = int(df["Zona"].isna().sum()) if "Zona" in df.columns else 0
            rows.append([pop.capitalize(), info["n_rows"], z.get("Urbana", 0), z.get("Rural", 0), nz])
            if info.get("date_ok") is not None and len(info["date_ok"]):
                periods.append(info["date_ok"])
        self.p("La tabla siguiente resume la cobertura del levantamiento según la zona registrada en cada "
               "formulario.", keep=True)
        self.table(["Población", "Encuestas", "Zona urbana", "Zona rural", "Sin dato de zona"], rows,
                   [4.0, 2.8, 2.8, 2.8, 3.2], total_rows=())
        if periods:
            import pandas as pd
            allp = pd.concat(periods).sort_values()
            a, b = allp.quantile(0.02), allp.quantile(0.98)
            core = allp[(allp >= a) & (allp <= b)]
            a, b = core.min(), core.max()
            ntot = sum(p[1]["n_rows"] for p in self.pops.values())
            self.p("", space_after=2)
            self.p(f"Según las fechas consignadas en los formularios, el trabajo de campo se concentró entre el "
                   f"{a.day} de {MESES[a.month - 1]} y el {b.day} de {MESES[b.month - 1]} de {b.year} "
                   f"({len(core)} de {ntot} formularios). Las fechas restantes son atípicas, ilegibles o presentan "
                   "errores de escritura y se documentan en el control de calidad (Anexo II).")
        # indicadores
        self.p("Los indicadores de la línea de base y su valor de referencia obtenido de las encuestas son:", keep=True)
        rows = self._indicator_rows()
        self.table(["Indicador", "Definición operativa", "Obtención de datos", "Unidad de medida",
                    "Valor de referencia (encuestas)"], rows, [2.9, 3.6, 2.6, 3.0, 4.4], align=["L"] * 5, font=9)
        self.p("", space_after=2)

    def _indicator_rows(self):
        vh = {v["number"]: v for v in self.pops.get("hogares", ([], None))[0]}
        rows = []
        v10 = vh.get("10")
        val = "—"
        if v10 is not None and v10.get("table") is not None:
            t = v10["table"]
            med = t.loc[t["Código"].astype(str) == "2", "Porcentaje válido"].sum()
            con = t.loc[t["Código"].astype(str).isin(["2", "3"]), "Porcentaje válido"].sum()
            val = (f"{fmt_pct(med)} de los hogares declara contrato con medidor y {fmt_pct(con)} algún tipo de "
                   f"contrato (P10, n={v10['n_valid']}). El dato oficial procede de la base de la distribuidora.")
        rows.append(["Clientes contratados", "Cantidad de clientes registrados en el sistema con medición",
                     "Base de datos de la distribuidora", "% de conexiones con contrato", val])
        v38 = vh.get("38")
        val = "—"
        if v38 is not None and v38.get("summary"):
            s = v38["summary"]
            val = (f"Hogares: mediana RD$ {fmt_num(s['Mediana'])}, promedio RD$ {fmt_num(s['Promedio'])} "
                   f"mensuales (P38, n={s['Válidos']}).")
        vc = {v["number"]: v for v in self.pops.get("comercios", ([], None))[0]}
        v35 = vc.get("35")
        if v35 is not None and v35.get("summary"):
            s = v35["summary"]
            val += (f" Comercios: mediana RD$ {fmt_num(s['Mediana'])}, promedio RD$ {fmt_num(s['Promedio'])} "
                    f"(P35, n={s['Válidos']}).")
        rows.append(["Costo de energía alternativa", "Gasto incurrido por interrupciones del servicio",
                     "Estudio socioeconómico", "Costo promedio por hogar/comercio", val])
        v29 = vh.get("29")
        val = "—"
        if v29 is not None and v29.get("values"):
            vals = v29["values"]
            pct = sum(1 for x in vals if x > 4) / len(vals) * 100
            val = f"{fmt_pct(pct)} de los hogares reporta más de 4 horas diarias de recreación (P29, n={len(vals)})."
        rows.append(["Bienestar – recreación", "Mejoramiento de las condiciones de vida",
                     "Estudio socioeconómico", "% de hogares con más de 4 horas de recreación", val])
        return rows

    def participatory(self):
        self.h("III. Evaluación Participativa del estado de la infraestructura de distribución eléctrica en la "
               "zona (redes de distribución, luminarias y acometidas)", 1)
        self.p("Esta actividad tiene como objetivo documentar la realidad de las comunidades impactadas mediante "
               "la ejecución de encuestas y un diagnóstico de campo. Con la participación del equipo de gestores "
               "sociales se realiza una inspección visual orientada a calificar la condición actual de las redes "
               "de distribución, el nivel de deficiencia en el alumbrado público y la seguridad de las acometidas "
               "domiciliarias.")
        vh = {v["number"]: v for v in self.pops.get("hogares", ([], None))[0]}
        v43, v44 = vh.get("43"), vh.get("44")
        if v43 is not None and v44 is not None and v43.get("table") is not None:
            t43, t44 = v43["table"], v44["table"]
            no = t43.loc[t43["Código"].astype(str) == "2", "Porcentaje válido"].sum()
            malo = t44.loc[t44["Código"].astype(str) == "3", "Porcentaje válido"].sum()
            self.p(f"Como referencia desde la perspectiva de los usuarios, {fmt_pct(no)} de los hogares encuestados "
                   f"considera que el alumbrado público no es suficiente ni adecuado (P43, n={v43['n_valid']}) y "
                   f"{fmt_pct(malo)} califica sus condiciones como malas (P44, n={v44['n_valid']}).")
        par = self.p("Los resultados de la ficha de evaluación de infraestructura no forman parte de las bases de "
                     "datos de encuestas utilizadas para este informe. ", style="Nota")
        _placeholder(par, "resultados de la evaluación participativa de infraestructura")

    def presentation(self):
        self.h("IV. Presentación de los Resultados del Diagnóstico a las Partes Interesadas", 1)
        self.p("Los resultados del diagnóstico socioeconómico y de la evaluación participativa de redes se "
               "presentan a las partes interesadas del subproyecto. La tabla siguiente resume las zonas donde se "
               "presentaron los resultados.", keep=True)
        pres = config.STAKEHOLDER_PRESENTATIONS
        if pres:
            rows = [[r.get("zona", ""), r.get("fecha", ""), r.get("participantes", ""), r.get("partes", "")]
                    for r in pres]
            self.table(["Zona / Sector", "Fecha de presentación", "Cantidad de participantes",
                        "Partes interesadas"], rows, [4.4, 3.6, 3.6, 4.9], align=["L", "C", "C", "L"])
        else:
            par = self.p("La información de las presentaciones no está contenida en las encuestas. ", style="Nota")
            _placeholder(par, "config.STAKEHOLDER_PRESENTATIONS (zona, fecha, participantes, partes interesadas)")

    # ── bloques de preguntas ────────────────────────────────────────────────
    def methodology_note(self, pop):
        noun = "hogares" if pop == "hogares" else "comercios"
        vars_, info = self.pops[pop]
        n_cond = sum(1 for v in vars_ if v.get("filter"))
        n_multi = sum(1 for v in vars_ if v["kind"] in ("multiple", "count_group", "numeric_group"))
        self.p(f"Esta sección analiza los {info['n_rows']} registros de la base de {noun} "
               f"(archivo «{info['file']}», hoja «{info['sheet']}»). Para cada pregunta se presenta el gráfico, la "
               "interpretación descriptiva y la tabla de frecuencias o el resumen estadístico. Los porcentajes "
               "corresponden al porcentaje válido, es decir, se calculan sobre las respuestas efectivamente "
               "registradas en cada pregunta; las respuestas «No sabe / No responde» se consideran respuestas "
               f"válidas y se muestran en gris. {n_cond} preguntas son condicionadas (se aplican solo a un subgrupo) "
               f"y {n_multi} admiten respuesta múltiple; en esos casos se indica el universo correspondiente.")

    def _base_note(self, v):
        noun = "hogares" if v["population"] == "hogares" else "comercios"
        k = v["kind"]
        parts = []
        if v.get("filter"):
            parts.append(f"Universo: {v['universe_n']} {noun} ({v['filter']['desc']})")
        else:
            parts.append(f"Universo: {v['universe_n']} {noun}")
        if k in ("count_group", "numeric_group"):
            parts.append(f"{noun} con información: {v['n_valid']}")
        else:
            parts.append(f"respuestas válidas: {v['n_valid']}")
        if v.get("n_missing"):
            parts.append(f"sin respuesta: {v['n_missing']}")
        if v.get("n_out_filter"):
            parts.append(f"fuera del salto (excluidos): {v['n_out_filter']}")
        if k == "numeric" and v.get("n_out_range"):
            parts.append(f"fuera de rango (excluidos): {v['n_out_range']}")
        if k == "numeric" and v.get("nsnr_n"):
            parts.append(f"no sabe: {v['nsnr_n']}")
        cols = v["letters"][0] + (("–" + v["letters"][-1]) if len(v["letters"]) > 1 else "")
        return "; ".join(parts) + f". Fuente: hoja «{v['sheet']}», columna(s) {cols}."

    def question(self, v, chart_path):
        pop = v["population"]
        noun = "hogares" if pop == "hogares" else "comercios"
        self.h(f"{v['number']}. {v['title']}", 3)
        if chart_path:
            par = self.doc.add_paragraph()
            par.paragraph_format.alignment = WD_ALIGN_PARAGRAPH.CENTER
            par.paragraph_format.keep_with_next = True
            par.paragraph_format.space_after = Pt(4)
            par.add_run().add_picture(chart_path, width=Cm(14.0))
        par = self.p(self.interp[(pop, v["key"])], "Interpretacion", bold_prefix="Interpretación: ",
                     keep=v["kind"] != "empty")
        k = v["kind"]
        note = self._base_note(v)
        if k in ("categorical", "multiple"):
            t = v["table"]
            rows = [[r["Respuesta"], r["Frecuencia"], fmt_pct(r["Porcentaje válido"])] for _, r in t.iterrows()]
            if k == "categorical":
                rows.append(["Total", v["n_valid"], fmt_pct(100)])
                hdr = ["Respuesta", "Frecuencia", "Porcentaje válido"]
                tot = (len(rows) - 1,)
            else:
                rows.append([f"Total de {noun} que respondieron", v["n_valid"], "—"])
                rows.append(["Total de menciones", v.get("n_mentions", int(t["Frecuencia"].sum())), "—"])
                hdr = ["Respuesta", "Frecuencia", f"% de {noun} que respondieron"]
                tot = (len(rows) - 2, len(rows) - 1)
            self.table(hdr, rows, [9.6, 2.8, 3.6], total_rows=tot, note=note)
        elif k == "numeric":
            s = v["summary"]
            pre = "RD$ " if ("RD$" in v["key"] or "Costo" in v["key"]) else ""
            rows = [[s["Válidos"], pre + fmt_num(s["Promedio"]), pre + fmt_num(s["Mediana"]),
                     pre + fmt_num(s["Mínimo"]), pre + fmt_num(s["Máximo"])]]
            self.table(["Válidos", "Promedio", "Mediana", "Mínimo", "Máximo"], rows, [2.6, 3.4, 3.4, 3.2, 3.4],
                       align=["C"] * 5, note=note)
        elif k == "count_group":
            t = v["table"]
            rows = [[r["Respuesta"], r["Frecuencia"], fmt_pct(r["Porcentaje válido"]), r["Total personas"]]
                    for _, r in t.iterrows()]
            rows.append(["Hogares que detallaron el tipo", v["n_valid"], "—", int(t["Total personas"].sum())])
            self.table(["Tipo de discapacidad", "Hogares", "% de hogares", "Total de personas"], rows,
                       [7.0, 2.8, 3.0, 3.2], total_rows=(len(rows) - 1,), note=note)
        elif k == "numeric_group":
            t = v["table"]
            rows = [[r["Respuesta"], r["Registros"], fmt_pct(r["Porcentaje"]), fmt_num(r["Promedio"]),
                     fmt_num(r["Mediana"]), fmt_num(r["Mínimo"]), fmt_num(r["Máximo"])] for _, r in t.iterrows()]
            self.table(["Rubro", noun.capitalize(), "%", "Promedio RD$", "Mediana RD$", "Mínimo RD$", "Máximo RD$"],
                       rows, [4.6, 1.7, 1.6, 2.2, 2.1, 2.0, 2.2], font=8.5, note=note)
        if k != "empty":
            sp = self.p("", space_after=0)
            sp.paragraph_format.line_spacing = Pt(10)

    def results(self, pop, heading, prefix, chart_map):
        self.h(heading, 1)
        self.methodology_note(pop)
        for v in self.pops[pop][0]:
            self.question(v, chart_map.get((pop, v["key"])))

    # ── conclusiones y anexo ────────────────────────────────────────────────
    def conclusions(self):
        self.h("VII. Conclusiones generales", 1)
        nh = self.pops["hogares"][1]["n_rows"] if "hogares" in self.pops else 0
        nc = self.pops["comercios"][1]["n_rows"] if "comercios" in self.pops else 0
        self.p(f"Los resultados de las {nh} encuestas de hogares y {nc} encuestas de comercios permiten "
               "caracterizar la situación socioeconómica de la población y su relación con el servicio eléctrico. "
               "Las conclusiones se basan exclusivamente en las distribuciones observadas y deben leerse "
               "considerando el universo de cada pregunta. Los principales resultados en las variables clave son "
               "los siguientes:")
        for pop, title in [("hogares", "Hogares"), ("comercios", "Comercios")]:
            if pop not in self.concl:
                continue
            self.h(title, 2)
            theme = None
            for c in self.concl[pop]:
                if c["theme"] != theme:
                    theme = c["theme"]
                    par = self.p(theme, keep=True, space_after=2)
                    par.runs[0].bold = True; par.runs[0].font.color.rgb = C["secondary"]
                    par.paragraph_format.space_before = Pt(6)
                par = self.p(c["text"], bold_prefix=f"{c['number']}. {c['title']}: ", space_after=4)
                par.paragraph_format.left_indent = Cm(0.4)
        n_issues = len(Log.issues)
        alta = sum(1 for i in Log.issues if i["Severidad"] == "Alta")
        self.h("Consideraciones sobre la calidad de los datos", 2)
        self.p(f"El control de calidad identificó {n_issues} observaciones sobre los datos ({alta} de severidad alta), "
               "entre ellas respuestas registradas fuera de los saltos del cuestionario, respuestas que marcan varias "
               "opciones en preguntas de opción única, valores numéricos fuera de rango y posibles registros "
               "duplicados. Ningún dato fue eliminado de las bases originales; el tratamiento aplicado se detalla en "
               "el Anexo II y en el archivo de validación.")

    def annex(self):
        self.h("Anexo II. Nota metodológica y control de calidad de los datos", 1)
        self.h("Criterios de cálculo", 2)
        items = [
            "Porcentaje válido = frecuencia de la categoría ÷ total de respuestas válidas de la pregunta × 100. "
            "Las celdas vacías no se incluyen en el denominador.",
            "Las respuestas «No sabe / No responde» se conservan como respuesta válida y se muestran como categoría "
            "propia (en gris en los gráficos).",
            "Preguntas condicionadas: el universo se limita al subgrupo que cumple la condición del salto. Las "
            "respuestas registradas por casos fuera del subgrupo no se eliminan del Excel, pero se excluyen del "
            "cálculo y se reportan.",
            f"Respuestas combinadas (p. ej. «2,3»): si representan al menos el "
            f"{config.MULTI_RESPONSE_THRESHOLD:.0%} de las respuestas, la pregunta se analiza como de respuesta "
            "múltiple (porcentajes sobre respondientes, no suman 100%); en caso contrario, la combinación se muestra "
            "como categoría propia.",
            "Variables numéricas: se reportan válidos, promedio, mediana, mínimo y máximo. Los valores fuera del rango "
            "lógico (p. ej. más de 24 horas diarias) se excluyen del cálculo y se documentan; los valores atípicos "
            "plausibles se conservan.",
            "Las preguntas con categorías ordinales (escalas, rangos) se presentan en el orden de la escala; el resto, "
            "de mayor a menor frecuencia.",
        ]
        for it in items:
            par = self.doc.add_paragraph(it, style="List Bullet")
            par.paragraph_format.space_after = Pt(3)
        self.h("Resumen del control de calidad", 2)
        errs = [c for c in self.checks if c["Resultado"] != "OK"]
        self.p(f"Se ejecutaron {len(self.checks)} controles matemáticos automáticos (suma de frecuencias, suma de "
               "porcentajes, recuento independiente desde el Excel original, denominadores y coherencia entre "
               f"interpretaciones y tablas), con {len(self.checks) - len(errs)} resultados correctos y "
               f"{len(errs)} errores.")
        import collections
        cnt = collections.Counter((i["Población"], i["Tipo"], i["Severidad"]) for i in Log.issues)
        cases = collections.defaultdict(int)
        for i in Log.issues:
            cases[(i["Población"], i["Tipo"], i["Severidad"])] += int(i["Casos"] or 0)
        rank = {"Alta": 0, "Media": 1, "Baja": 2}
        rows = [[p.capitalize(), t, s, n, cases[(p, t, s)] or "—"]
                for (p, t, s), n in sorted(cnt.items(), key=lambda kv: (kv[0][0], rank[kv[0][2]], kv[0][1]))]
        self.p("Observaciones detectadas en los datos (detalle completo en validacion_resultados.txt y en la hoja "
               "«Inconsistencias» de resultados_estadisticos.xlsx):", keep=True)
        self.table(["Población", "Tipo de observación", "Severidad", "Variables", "Casos"], rows,
                   [2.4, 7.4, 2.2, 2.0, 2.0], align=["L", "L", "C", "C", "C"], font=9, keep=False)
        self.p("", space_after=2)
        # principales observaciones de severidad alta
        alta = [i for i in Log.issues if i["Severidad"] == "Alta"]
        if alta:
            self.p("Observaciones de severidad alta:", keep=True).runs[0].bold = True
            for i in alta:
                par = self.doc.add_paragraph(f"[{i['Población']}] {i['Columna']}: {i['Detalle']}", style="List Bullet")
                par.paragraph_format.space_after = Pt(2)
                for r in par.runs:
                    r.font.size = Pt(9.5)

    # ── ensamblado ──────────────────────────────────────────────────────────
    def build(self, chart_map, path, lot, report_date):
        self.lot = lot
        self.report_date = report_date
        self._header_footer(self.doc.sections[0])
        self.cover()
        self.toc()
        self.intro()
        self.baseline()
        self.participatory()
        self.presentation()
        self.page_break()
        if "hogares" in self.pops:
            self.results("hogares", "Anexo 1. Resultados de las encuestas de hogares", "H", chart_map)
            self.page_break()
        if "comercios" in self.pops:
            self.results("comercios", "VI. Resultados de las encuestas de comercios", "C", chart_map)
            self.page_break()
        self.conclusions()
        self.page_break()
        self.annex()
        cp = self.doc.core_properties
        cp.title = "Diagnóstico social y comercial"
        cp.author = config.INSTITUTION
        cp.subject = f"{lot} {config.SUBPROJECT}".strip()
        self.doc.save(path)
        return path


def default_report_date():
    now = datetime.now()
    return f"{MESES[now.month - 1].capitalize()} {now.year}"
