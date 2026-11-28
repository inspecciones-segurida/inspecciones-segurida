#!/usr/bin/env python3
"""
Construye el informe Word del Lote 3 tomando como base el documento del Lote 5:
  * conserva portada, logotipos, estilos, encabezado/pie, TOC y secciones I–IV (texto actualizado);
  * regenera ANEXO 1, ANEXO 2 y ANEXO 3 con el mismo formato XML de títulos, tablas, gráficos e interpretaciones.
Uso: build_docx_lote3.py <ref_unpacked_dir> <stats.json> <charts_dir> <out.docx> [toc_pages.json]
"""
import json, os, re, sys, shutil, zipfile, hashlib
from xml.sax.saxutils import escape
from PIL import Image

REF, STATS, CHARTS, OUT = sys.argv[1:5]
TOCP = json.load(open(sys.argv[5])) if len(sys.argv) > 5 and os.path.exists(sys.argv[5]) else {}
D = json.load(open(STATS))
META = D['meta']
GH, GC = META['groups_h'], META['groups_c']

# ═══════════════ helpers XML (copiados del formato del documento de referencia) ═══════════════
SZ = '<w:sz w:val="24"/><w:szCs w:val="24"/>'
BRD = ('<w:tcBorders><w:top w:val="single" w:sz="4" w:space="0" w:color="BFBFBF"/>'
       '<w:left w:val="single" w:sz="4" w:space="0" w:color="BFBFBF"/>'
       '<w:bottom w:val="single" w:sz="4" w:space="0" w:color="BFBFBF"/>'
       '<w:right w:val="single" w:sz="4" w:space="0" w:color="BFBFBF"/></w:tcBorders>')


def t(s):
    return f'<w:t xml:space="preserve">{escape(s)}</w:t>'


def heading1(text, bm_id, bm_name):
    return (f'<w:p><w:pPr><w:pStyle w:val="Ttulo1"/></w:pPr><w:bookmarkStart w:id="{bm_id}" w:name="{bm_name}"/>'
            f'<w:r>{t(text)}</w:r><w:bookmarkEnd w:id="{bm_id}"/></w:p>')


def heading3(text):
    return (f'<w:p><w:pPr><w:pStyle w:val="Ttulo3"/><w:keepNext/><w:rPr>{SZ}</w:rPr></w:pPr>'
            f'<w:r><w:rPr>{SZ}</w:rPr>{t(text)}</w:r></w:p>')


def body(text, after=160, bold_lead=None, italic=False, size=24, color=None, keep=False):
    rp = f'<w:sz w:val="{size}"/><w:szCs w:val="{size}"/>' + ('<w:i/>' if italic else '') + (f'<w:color w:val="{color}"/>' if color else '')
    rp_full = ('<w:i/>' if italic else '') + (f'<w:color w:val="{color}"/>' if color else '') + f'<w:sz w:val="{size}"/><w:szCs w:val="{size}"/>'
    runs = ''
    if bold_lead:
        runs += f'<w:r><w:rPr><w:b/>{rp_full}</w:rPr>{t(bold_lead)}</w:r>'
    runs += f'<w:r><w:rPr>{rp_full}</w:rPr>{t(text)}</w:r>'
    kn = '<w:keepNext/>' if keep else ''
    return (f'<w:p><w:pPr>{kn}<w:spacing w:after="{after}"/><w:jc w:val="both"/><w:rPr>{rp_full}</w:rPr></w:pPr>{runs}</w:p>')


def interp(text):
    return (f'<w:p><w:pPr><w:spacing w:before="120" w:after="240"/><w:jc w:val="both"/><w:rPr>{SZ}</w:rPr></w:pPr>'
            f'<w:r><w:rPr><w:b/>{SZ}</w:rPr>{t("Interpretación: ")}</w:r><w:r><w:rPr>{SZ}</w:rPr>{t(text)}</w:r></w:p>')


def cell(text, w, fill=None, bold=False, white=False, center=True, keep=True, size=24):
    shd = f'<w:shd w:val="clear" w:color="auto" w:fill="{fill}"/>' if fill else ''
    rpr = ('<w:b/>' if bold else '') + ('<w:color w:val="FFFFFF"/>' if white else '') + f'<w:sz w:val="{size}"/><w:szCs w:val="{size}"/>'
    jc = '<w:jc w:val="center"/>' if center else ''
    kn = '<w:keepNext/>' if keep else ''
    return (f'<w:tc><w:tcPr><w:tcW w:w="{w}" w:type="dxa"/>{BRD}{shd}<w:vAlign w:val="center"/></w:tcPr>'
            f'<w:p><w:pPr>{kn}<w:spacing w:after="0" w:line="240" w:lineRule="auto"/>{jc}<w:rPr>{rpr}</w:rPr></w:pPr>'
            f'<w:r><w:rPr>{rpr}</w:rPr>{t(text)}</w:r></w:p></w:tc>')


def table(header, rows, total, widths, size=24):
    tw = sum(widths)
    x = (f'<w:tbl><w:tblPr><w:tblStyle w:val="Tablaconcuadrcula"/><w:tblW w:w="{tw}" w:type="dxa"/>'
         f'<w:tblLayout w:type="fixed"/>'
         f'<w:tblLook w:val="04A0" w:firstRow="1" w:lastRow="0" w:firstColumn="1" w:lastColumn="0" w:noHBand="0" w:noVBand="1"/></w:tblPr><w:tblGrid>'
         + ''.join(f'<w:gridCol w:w="{w}"/>' for w in widths) + '</w:tblGrid>')
    x += ('<w:tr><w:trPr><w:cantSplit/><w:trHeight w:val="256"/><w:tblHeader/></w:trPr>'
          + ''.join(cell(h, w, '1F4E79', True, True, True, True, size) for h, w in zip(header, widths)) + '</w:tr>')
    for i, r in enumerate(rows):
        fill = 'EBF5FB' if i % 2 == 0 else None
        x += ('<w:tr><w:trPr><w:cantSplit/><w:trHeight w:val="256"/></w:trPr>'
              + ''.join(cell(str(v), w, fill, False, False, j > 0, True, size) for j, (v, w) in enumerate(zip(r, widths))) + '</w:tr>')
    if total:
        x += ('<w:tr><w:trPr><w:cantSplit/><w:trHeight w:val="256"/></w:trPr>'
              + ''.join(cell(str(v), w, 'D6E4F0', True, False, j > 0, False, size) for j, (v, w) in enumerate(zip(total, widths))) + '</w:tr>')
    return x + '</w:tbl>'


IMG_RELS = []   # (rid, target)
_docpr = [3000]


def image(path, width_in=6.0):
    im = Image.open(path)
    w, h = im.size
    cx = int(width_in * 914400)
    cy = int(cx * h / w)
    rid = f'rIdL3img{len(IMG_RELS) + 1}'
    name = f'l3_{os.path.basename(path)}'
    IMG_RELS.append((rid, name, path))
    _docpr[0] += 1
    i = _docpr[0]
    return (f'<w:p><w:pPr><w:spacing w:before="60" w:after="60"/><w:jc w:val="center"/></w:pPr><w:r><w:rPr><w:noProof/></w:rPr><w:drawing>'
            f'<wp:inline distT="0" distB="0" distL="0" distR="0"><wp:extent cx="{cx}" cy="{cy}"/><wp:effectExtent l="0" t="0" r="0" b="0"/>'
            f'<wp:docPr id="{i}" name="Gráfico {i}"/><wp:cNvGraphicFramePr><a:graphicFrameLocks xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" noChangeAspect="1"/></wp:cNvGraphicFramePr>'
            f'<a:graphic xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/picture">'
            f'<pic:pic xmlns:pic="http://schemas.openxmlformats.org/drawingml/2006/picture"><pic:nvPicPr><pic:cNvPr id="{i}" name="{name}"/><pic:cNvPicPr/></pic:nvPicPr>'
            f'<pic:blipFill><a:blip r:embed="{rid}"/><a:stretch><a:fillRect/></a:stretch></pic:blipFill>'
            f'<pic:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="{cx}" cy="{cy}"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></pic:spPr></pic:pic>'
            f'</a:graphicData></a:graphic></wp:inline></w:drawing></w:r></w:p>')


def page_break():
    return '<w:p><w:r><w:br w:type="page"/></w:r></w:p>'


# ═══════════════ formato numérico ═══════════════
def P(x):
    return f'{x:.2f}%'


def M(x, dec=2):
    return f'RD${x:,.{dec}f}'


def num(x):
    return f'{x:,.0f}' if float(x).is_integer() else f'{x:,.1f}'


def cs(n):
    return f'{n} caso' if n == 1 else f'{n} casos'


def q(s):
    return f'“{s}”'


def join_es(parts):
    parts = list(parts)
    if len(parts) == 1:
        return parts[0]
    return ', '.join(parts[:-1]) + ' y ' + parts[-1]


# ═══════════════ textos de base / cobertura ═══════════════
BASE_NOUN = {
    ('hogares', 'ALL'): 'los hogares encuestados',
    ('hogares', 'SIN'): 'los hogares con conexión sin contrato',
    ('hogares', 'MED'): 'los hogares con contrato con medidor',
    ('hogares', 'CON'): 'los hogares con contrato',
    ('hogares', 'P4=Sí'): 'las personas con discapacidad reportadas',
    ('hogares', 'P32=Sí'): 'los hogares que poseen inversor',
    ('hogares', 'P34=Sí'): 'los hogares que poseen planta eléctrica',
    ('hogares', 'P39=Sí'): 'los hogares con personas realizando estudios',
    ('hogares', 'P40=Virtual/Ambas'): 'los hogares con estudios en modalidad virtual o mixta',
    ('comercios', 'ALL'): 'los comercios encuestados',
    ('comercios', 'SIN'): 'los comercios con conexión sin contrato',
    ('comercios', 'CON'): 'los comercios con contrato',
    ('comercios', 'P14=No'): 'los comercios no conformes con la medición',
    ('comercios', 'P31=Sí'): 'los comercios que deben usar reductores o elevadores',
}
POS = {'Muy satisfecho', 'Satisfecho', 'Muy buena', 'Buena', 'Bueno'}
NEG = {'Insatisfecho', 'Muy insatisfecho', 'Mala', 'Muy mala', 'Malo'}


def base_line(it, pop):
    """Nota de base de cálculo bajo cada título (cobertura y denominador)."""
    unit = 'hogares' if pop == 'hogares' else 'comercios'
    if it['kind'] == 'gastos':
        return (f'Base: {it["univ_desc"]}. Los promedios y medianas se calculan solo con los hogares que reportan un monto '
                f'mayor que cero en cada rubro; las celdas vacías no se incluyen.')
    if it['num'] == '5' and pop == 'hogares':
        s = (f'Base: {it["univ_desc"]} ({it["U"]} hogares). Se contabilizan {it["n"]} personas con discapacidad reportadas en '
             f'{it["hh_valid"]} hogares; porcentaje calculado sobre el total de personas reportadas.')
        if it['nonresp']:
            s += f' {it["nonresp"]} hogar(es) del universo no detallaron el tipo de discapacidad.'
        if it['outside']:
            s += f' {it["outside"]} registro(s) con P4 = No consignaron datos en esta pregunta y no se contabilizan.'
        return s
    s = f'Base: {it["univ_desc"]} — universo aplicable: {it["U"]} {unit}; respuestas válidas (denominador): {it["n"]}'
    extra = []
    if it['nonresp']:
        extra.append(f'sin respuesta: {it["nonresp"]}')
    if it.get('excluded'):
        extra.append(f'valores fuera de rango excluidos: {it["excluded"]}')
    if it['outside']:
        extra.append(f'respuestas fuera del flujo del cuestionario no contabilizadas: {it["outside"]}')
    if extra:
        s += '; ' + '; '.join(extra)
    s += '.'
    if it.get('note'):
        s += ' ' + it['note']
    return s


# ═══════════════ interpretaciones ═══════════════
def coverage_sentence(it, pop):
    unit = 'hogares' if pop == 'hogares' else 'comercios'
    k = it['univ_key']
    if k == 'ALL':
        if it['nonresp'] or it.get('excluded'):
            miss = it['nonresp'] + it.get('excluded', 0)
            return (f'Los porcentajes se calcularon sobre {it["n"]} respuestas válidas, dado que {miss} '
                    f'{"registro no consignó" if miss == 1 else "registros no consignaron"} una respuesta válida.')
        return ''
    noun = BASE_NOUN[(pop, k)]
    if it['n'] == it['U'] and not it['nonresp']:
        return f'Esta pregunta corresponde exclusivamente a {noun} ({it["U"]} {unit}), y todos registraron respuesta válida.'
    s = f'Esta pregunta corresponde exclusivamente a {noun} ({it["U"]} {unit}), de los cuales {it["n"]} registraron respuesta válida'
    if it['nonresp']:
        s += f' y {it["nonresp"]} no respondieron'
    return s + '.'


def interp_freq(it, pop, idx):
    rows = it['rows']
    n = it['n']
    T = it['title']
    k = it['univ_key']
    noun = BASE_NOUN[(pop, k)]
    resp = 'de las respuestas válidas' if (it['n'] != it['U'] or k != 'ALL') else f'de {noun}'
    nsnr = [r for r in rows if r[0].startswith('No sabe') or r[0] == 'No responde']
    main = [r for r in rows if r not in nsnr]
    main_sorted = sorted(main, key=lambda r: -r[1])
    out = []
    a = main_sorted[0]
    v = idx % 3
    if len(main_sorted) > 1 and main_sorted[1][1] == a[1]:
        tied = [r for r in main_sorted if r[1] == a[1]]
        out.append(f'En la pregunta «{T}», las opciones ' + join_es([q(r[0]) for r in tied]) +
                   f' comparten la mayor frecuencia, con {cs(a[1])} cada una ({P(a[2])} {resp}).')
        rest = main_sorted[len(tied):]
    else:
        if v == 0:
            out.append(f'Respecto a la pregunta «{T}», la respuesta predominante fue {q(a[0])}, con {cs(a[1])} que representan el {P(a[2])} {resp}.')
        elif v == 1:
            out.append(f'En relación con «{T}», la categoría más frecuente correspondió a {q(a[0])}, que concentra el {P(a[2])} {resp} ({cs(a[1])}).')
        else:
            out.append(f'Los resultados para «{T}» muestran que {q(a[0])} fue la opción predominante, alcanzando el {P(a[2])} ({a[1]} de {n} respuestas válidas).')
        if len(main_sorted) > 1:
            b = main_sorted[1]
            if v == 1:
                out.append(f'Le sigue {q(b[0])}, con {cs(b[1])} ({P(b[2])}).')
            else:
                out.append(f'En segundo lugar se ubicó {q(b[0])}, con {cs(b[1])} ({P(b[2])}).')
            if len(main_sorted) == 2 and not nsnr:
                out.append(f'La diferencia entre ambas respuestas es de {a[2] - b[2]:.2f} puntos porcentuales.')
        rest = main_sorted[2:]
    if rest:
        if len(rest) <= 6:
            out.append('En menor proporción se registraron ' + join_es([f'{q(r[0])} ({P(r[2])})' for r in rest]) + '.')
        else:
            top = rest[:4]
            other = rest[4:]
            out.append('En menor proporción se registraron ' + join_es([f'{q(r[0])} ({P(r[2])})' for r in top]) +
                       f'; las {len(other)} categorías restantes suman en conjunto el {P(sum(r[2] for r in other))}.')
    for r in nsnr:
        if r[1] == a[1]:
            out.append(f'La opción {q(r[0])} registró la misma frecuencia que la respuesta predominante ({cs(r[1])}; {P(r[2])}).')
        elif r[2] >= 10:
            out.append(f'Cabe destacar que el {P(r[2])} ({cs(r[1])}) respondió {q(r[0])}, una proporción relevante de encuestados sin información sobre este aspecto.')
        else:
            out.append(f'La opción {q(r[0])} reunió {cs(r[1])} ({P(r[2])}).')
    labs = {r[0] for r in rows}
    if len(labs & (POS | NEG)) >= 3:
        pos = sum(r[1] for r in rows if r[0] in POS)
        neg = sum(r[1] for r in rows if r[0] in NEG)
        posl = join_es([q(x) for x in [r[0] for r in rows if r[0] in POS]])
        negl = join_es([q(x) for x in [r[0] for r in rows if r[0] in NEG]])
        if pos and neg:
            out.append(f'En términos agregados, las valoraciones positivas ({posl}) suman el {P(100 * pos / n)}, frente a un {P(100 * neg / n)} de valoraciones negativas ({negl}).')
    extra = CUSTOM.get((pop, it['num']))
    if extra:
        out.append(extra(it))
    cov = coverage_sentence(it, pop)
    if cov:
        out.append(cov)
    return ' '.join(out)


def cum(it, labels):
    return sum(r[2] for r in it['rows'] if r[0] in labels)


def cumf(it, labels):
    return sum(r[1] for r in it['rows'] if r[0] in labels)


CUSTOM = {
    ('hogares', '3'): lambda it: (f'En conjunto, los hogares de 2 a 4 integrantes representan el {P(cum(it, ["2 personas", "3 personas", "4 personas"]))} de la muestra, '
                                  f'mientras que los hogares con 5 o más integrantes suman el {P(sum(r[2] for r in it["rows"] if int(r[0].split()[0]) >= 5))}.'),
    ('hogares', '10'): lambda it: (f'En conjunto, {GH["MED"] + GH["EST"]} hogares ({P(100 * (GH["MED"] + GH["EST"]) / 360)}) cuentan con algún tipo de contrato, '
                                   f'lo que define los universos de análisis de las preguntas segmentadas 11 a 29.'),
    ('hogares', '31'): lambda it: (f'Los rangos de 16 horas o más acumulan el {P(cum(it, ["De 16 a 20 horas", "De 20 a 24 horas"]))} de los hogares, '
                                   f'mientras que las franjas inferiores a 16 horas suman el {P(cum(it, ["Menos de 10 horas", "De 10 a 14 horas", "De 14 a 16 horas"]))}.'),
    ('hogares', '15'): lambda it: (f'En conjunto, el {P(cum(it, ["RD$501 a RD$1,000", "RD$1,001 a RD$1,700"]))} de los hogares con contrato paga entre RD$501 y RD$1,700 mensuales.'),
    ('comercios', '10'): lambda it: (f'De esta forma, {GC["CON"]} comercios ({P(100 * GC["CON"] / 32)}) tienen contrato y constituyen el universo de las preguntas 12 a 28, '
                                     f'mientras que los {GC["SIN"]} comercios sin contrato responden la pregunta 11 y continúan en la pregunta 29.'),
    ('comercios', '9'): lambda it: (f'Excluyendo la opción “No sabe / no responde”, los tres rangos superiores a RD$20,000 mensuales reúnen '
                                    f'en conjunto {cumf(it, ["RD$20,001 a RD$30,000", "RD$30,001 a RD$40,000", "Más de RD$40,000"])} comercios '
                                    f'({P(cum(it, ["RD$20,001 a RD$30,000", "RD$30,001 a RD$40,000", "Más de RD$40,000"]))} del total).'),
}


def interp_ranges(it, pop, idx):
    rows = sorted(it['rows'], key=lambda r: -r[3])
    n = it['n']; T = it['title']; s = it['summary']
    out = []
    a = rows[0]
    out.append(f'Respecto a la pregunta «{T}», el rango predominante fue {q(a[0])}, con {cs(a[3])} que representan el {P(a[4])} de las respuestas válidas.')
    if len(rows) > 1 and rows[1][3] > 0:
        b = rows[1]
        out.append(f'Le sigue {q(b[0])}, con {cs(b[3])} ({P(b[4])}).')
    rest = [r for r in rows[2:] if r[3] > 0]
    if rest:
        out.append('En menor proporción se ubicaron ' + join_es([f'{q(r[0])} ({P(r[4])})' for r in rest]) + '.')
    zero = [r for r in rows if r[3] == 0]
    if zero:
        out.append('No se registraron casos en ' + join_es([q(r[0]) for r in zero]) + '.')
    if it['money']:
        out.append(f'El costo promedio reportado es de {M(s["media"])} y la mediana de {M(s["mediana"])}, con valores entre {M(s["minimo"], 0)} y {M(s["maximo"], 0)}; '
                   f'la diferencia entre promedio y mediana refleja la influencia de algunos valores altos.' if s['media'] > 1.3 * s['mediana'] else
                   f'El costo promedio reportado es de {M(s["media"])} y la mediana de {M(s["mediana"])}, con valores entre {M(s["minimo"], 0)} y {M(s["maximo"], 0)}.')
    else:
        out.append(f'El promedio se sitúa en {s["media"]:.2f} {it["unit"]} y la mediana en {num(s["mediana"])} {it["unit"]} (mínimo {num(s["minimo"])}, máximo {num(s["maximo"])}).')
    if it.get('excluded'):
        out.append(f'Se excluyó {it["excluded"]} registro con un valor fuera del rango posible (más de 24 horas diarias), reportado como inconsistencia en el archivo de control.')
    cov = coverage_sentence(it, pop)
    if cov:
        out.append(cov)
    return ' '.join(out)


def interp_gastos(it):
    rows = it['rows']
    cov = sorted(rows, key=lambda r: -r['n'])
    avg = sorted([r for r in rows if r['n'] > 0], key=lambda r: -r['media'])
    a = cov[0]
    out = [f'De los {len(rows)} rubros de gasto mensual consultados, {q(a["rubro"])} registró la mayor cobertura, con {a["n"]} hogares ({P(a["cobertura"])}), '
           f'un promedio de {M(a["media"])} y una mediana de {M(a["mediana"])} (rango de {M(a["minimo"], 0)} a {M(a["maximo"], 0)}).']
    nxt = cov[1:4]
    out.append('Le siguen en cobertura ' + join_es([f'{q(r["rubro"])} ({r["n"]} hogares; {P(r["cobertura"])}; promedio {M(r["media"])})' for r in nxt]) + '.')
    top = avg[0]
    if top['rubro'] != a['rubro']:
        out.append(f'En términos de monto, el mayor promedio corresponde a {q(top["rubro"])} ({M(top["media"])}).')
    else:
        b = avg[1]
        out.append(f'En términos de monto, después de {q(top["rubro"])} el mayor promedio corresponde a {q(b["rubro"])} ({M(b["media"])}, n = {b["n"]}).')
    el = next(r for r in rows if r['rubro'] == 'Electricidad')
    out.append(f'El gasto en electricidad fue reportado por {el["n"]} hogares ({P(el["cobertura"])}), con un promedio de {M(el["media"])} y una mediana de {M(el["mediana"])}.')
    low = [r for r in cov if r['n'] < 20]
    if low:
        out.append('Los rubros con menor cobertura fueron ' + join_es([f'{q(r["rubro"])} (n = {r["n"]})' for r in low]) +
                   ', por lo que sus promedios deben leerse con cautela.')
    return ' '.join(out)


def interp_disc(it):
    rows = it['rows']
    a, b = rows[0], rows[1]
    rest = rows[2:]
    s = (f'En los {it["hh_valid"]} hogares que detallaron el tipo de discapacidad se reportaron {it["n"]} personas. La categoría con mayor presencia fue '
         f'{q(a[0])}, con {a[1]} personas ({P(a[2])}), seguida de {q(b[0])}, con {b[1]} ({P(b[2])}). ')
    if rest:
        s += 'En menor proporción se registraron ' + join_es([f'{q(r[0])} ({r[1]}; {P(r[2])})' for r in rest]) + '. '
    s += ('La categoría “Otros” agrupa condiciones descritas libremente por los encuestados (por ejemplo, limitaciones físicas en extremidades y condiciones crónicas). '
          'Esta pregunta corresponde exclusivamente a los hogares que declararon residir personas con discapacidad en la pregunta 4.')
    return s


# ═══════════════ secciones de anexos ═══════════════
W3 = [3141, 3141, 3141]


def item_xml(it, pop, idx):
    pre = 'H' if pop == 'hogares' else 'C'
    x = heading3(f'{it["num"]}. {it["title"]}')
    x += body(base_line(it, pop), after=80, italic=True, size=20, color='595959', keep=True)
    if it['kind'] == 'gastos':
        rows = [(r['rubro'], r['n'], P(r['cobertura']), f'{r["media"]:,.2f}', f'{r["mediana"]:,.2f}', f'{r["minimo"]:,.0f}', f'{r["maximo"]:,.0f}') for r in it['rows']]
        x += table(['Rubro de gasto', 'Válidos (n)', 'Cobertura', 'Promedio (RD$)', 'Mediana (RD$)', 'Mínimo (RD$)', 'Máximo (RD$)'],
                   rows, None, [2223, 1100, 1150, 1300, 1250, 1200, 1200], size=20)
    elif it['kind'] == 'ranges':
        money = it['money']
        f = (lambda v: f'{v:,.0f}') if money else (lambda v: num(v))
        rows = [(r[0], f(r[1]), f(r[2]) if r[2] < 10**8 else '—', r[3], P(r[4])) for r in it['rows']]
        tot = ('Total', '', '', it['n'], P(100.0 * sum(r[3] for r in it['rows']) / it['n']))
        x += table(['Rango (RD$)' if money else 'Rango', 'Desde', 'Hasta', 'Frecuencia', 'Porcentaje'], rows, tot, [2623, 1600, 1600, 1800, 1800])
        s = it['summary']
        srows = [('Promedio', M(s['media']) if money else f'{s["media"]:.2f}'), ('Mediana', M(s['mediana']) if money else num(s['mediana'])),
                 ('Mínimo', M(s['minimo'], 0) if money else num(s['minimo'])), ('Máximo', M(s['maximo'], 0) if money else num(s['maximo']))]
        x += body('', after=0, size=12)
        x += table(['Resumen estadístico (n = %d)' % it['n'], 'Valor'], srows, None, [4711, 4712])
    else:
        first = it.get('first_col', 'Respuesta')
        rows = [(r[0], r[1], P(r[2])) for r in it['rows']]
        tot = ('Total', it['n'], P(100.0 * sum(r[1] for r in it['rows']) / it['n']))
        x += table([first, 'Frecuencia', 'Porcentaje'], rows, tot, W3)
    x += heading3(f'Gráfico {it["num"]}. {it["title"]}')
    x += image(os.path.join(CHARTS, f'{pre}_{it["num"]}.png'), 6.0)
    if it['kind'] == 'gastos':
        txt = interp_gastos(it)
    elif it['kind'] == 'ranges':
        txt = interp_ranges(it, pop, idx)
    elif pop == 'hogares' and it['num'] == '5':
        txt = interp_disc(it)
    else:
        txt = interp_freq(it, pop, idx)
    it['interpretacion'] = txt
    x += interp(txt)
    return x


def anexo1():
    x = heading1('ANEXO 1. Resultados de las Encuestas de Hogares', 900001, '_Toc240312846')
    x += body('Esta sección analiza por separado los 360 registros de Hogares.', color='1F2D3D')
    x += body(f'Bases de cálculo. Las preguntas 1 a 10 y 30 a 44 corresponden a la totalidad de los 360 hogares. Las preguntas 11 a 29 '
              f'se calculan únicamente sobre el grupo al que aplican según la condición del servicio eléctrico (pregunta 10): la pregunta 11 sobre los '
              f'{GH["SIN"]} hogares con conexión sin contrato (que luego pasan a la pregunta 30); las preguntas 12a y 12b sobre los {GH["MED"]} hogares con contrato con medidor; '
              f'y las preguntas 13 a 29 sobre los {GH["CON"]} hogares con contrato ({GH["MED"]} con medidor y {GH["EST"]} con consumo estimado). Las preguntas 5, 33, 35, 40, 41 y 42 '
              f'dependen además de una respuesta previa (filtro), indicado en cada caso. Las celdas vacías por salto del cuestionario se tratan como “no aplica” y no se contabilizan; '
              f'las respuestas registradas por encuestados a quienes no correspondía la pregunta se reportan como inconsistencias en el archivo de control y tampoco se contabilizan. '
              f'El porcentaje se calcula como frecuencia / respuestas válidas × 100.')
    for i, it in enumerate(D['items']['hogares']):
        x += item_xml(it, 'hogares', i)
    return x


def anexo2():
    x = page_break() + heading1('ANEXO 2. Resultados de las Encuestas de Comercios', 900002, '_Toc240312933')
    x += body('Esta sección analiza por separado los 32 registros de Comercios.', color='1F2D3D')
    x += body(f'Bases de cálculo. Las preguntas 1 a 10 y 29 a 35 corresponden a la totalidad de los 32 comercios. La pregunta 11 se calcula sobre los '
              f'{GC["SIN"]} comercios con conexión sin contrato, que luego pasan a la pregunta 29; las preguntas 12 a 28 se calculan sobre los {GC["CON"]} comercios con contrato '
              f'({GC["MED"]} con medidor y {GC["EST"]} de consumo estimado). Las preguntas 15 y 32 dependen además de una respuesta previa, indicado en cada caso. '
              f'Las celdas vacías por salto del cuestionario no se contabilizan y el porcentaje se calcula sobre las respuestas válidas de cada pregunta.')
    for i, it in enumerate(D['items']['comercios']):
        x += item_xml(it, 'comercios', i + 1)
    return x


def anexo3():
    x = page_break() + heading1('ANEXO 3. Imágenes', 900003, '_Toc240313002')
    x += body('Pendiente de completar: los archivos suministrados para el Lote 3 no incluyen el registro fotográfico del levantamiento de campo, '
              'de las reuniones ni de la evaluación participativa. Este espacio se reserva para incorporar dichas imágenes.', color='1F2D3D')
    return x


# ═══════════════ ensamblaje ═══════════════
def main():
    work = OUT + '.d'
    if os.path.exists(work):
        shutil.rmtree(work)
    shutil.copytree(REF, work)
    dp = os.path.join(work, 'word', 'document.xml')
    s = open(dp, encoding='utf8').read()
    b = s.find('<w:body>') + len('<w:body>')
    a = s.find('ANEXO 1. Resultados de las Encuestas de Hogares</w:t>', s.find('ANEXO 1. Resultados') + 50)
    a = s.rfind('<w:p ', 0, a)
    head, pre = s[:b], s[b:a]
    sect = s[s.rfind('<w:sectPr'):]

    # --- actualización de textos de las secciones iniciales ---
    rep = [
        ('Lote 5: COTU 103', 'Lote 3: BPER-102'),
        ('Agosto, 2026', 'Noviembre, 2026'),
        ('aplicando una muestra de 364 encuestas a hogares y 46 comercios,',
         'aplicando una muestra de 360 encuestas a hogares y 32 comercios en sectores del municipio de Bonao, provincia Monseñor Nouel (región Cibao Sur), levantadas durante el mes de octubre de 2026,'),
    ]
    for o, n_ in rep:
        assert pre.count(o) == 1, o
        pre = pre.replace(o, n_)
    # párrafo metodológico tras «El presente informe consolida…»
    i = pre.find('El presente informe consolida')
    st = pre.rfind('<w:p ', 0, i)
    en = pre.find('</w:p>', i) + 6
    par = pre[st:en]
    new = par.replace(re.search(r'El presente informe consolida[^<]*', par).group(0),
                      escape('El universo de análisis del Lote 3 está compuesto por 392 encuestas: 360 a hogares y 32 a comercios. '
                             'Todas las frecuencias, porcentajes y estadísticos se calcularon directamente desde la base de datos del levantamiento, '
                             'respetando los saltos del cuestionario: cada pregunta se calcula sobre los encuestados a quienes correspondía responderla '
                             'según la condición del servicio eléctrico (pregunta 10) y los filtros previos, y el porcentaje se obtiene sobre las respuestas '
                             'válidas de cada pregunta. Las bases de cálculo se indican bajo el título de cada tabla.'))
    new = re.sub(r'w14:paraId="[0-9A-F]+"', 'w14:paraId="6A3B1C01"', new, count=1)
    pre = pre[:en] + new + pre[en:]

    # --- TOC: actualizar números de página y enlace del Anexo 2 ---
    pre = pre.replace('<w:r><w:t xml:space="preserve">ANEXO 2. </w:t></w:r><w:hyperlink w:anchor="_Toc240312933" w:history="1"><w:r><w:t>Resultados de las Encuestas de Comercios</w:t></w:r>',
                      '<w:hyperlink w:anchor="_Toc240312933" w:history="1"><w:r><w:t>ANEXO 2. Resultados de las Encuestas de Comercios</w:t></w:r>')
    pre = re.sub(r'(<w:r>)(<w:rPr>(?:(?!</w:rPr>).)*</w:rPr>)?(<w:t xml:space="preserve">ANEXO 2\. </w:t></w:r>)', '', pre)
    assert pre.count('<w:t>Resultados de las Encuestas de Comercios</w:t>') == 1
    pre = pre.replace('<w:t>Resultados de las Encuestas de Comercios</w:t>', '<w:t>ANEXO 2. Resultados de las Encuestas de Comercios</w:t>')
    for bm, pg in TOCP.items():
        pre = re.sub(r'(PAGEREF ' + bm + r' \\h </w:instrText>.*?<w:t>)\d+(</w:t>)', lambda m: m.group(1) + str(pg) + m.group(2), pre, count=1, flags=re.S)

    newbody = pre + anexo1() + anexo2() + anexo3()
    s = head + newbody + sect
    open(dp, 'w', encoding='utf8').write(s)

    # --- relaciones e imágenes ---
    rp = os.path.join(work, 'word', '_rels', 'document.xml.rels')
    r = open(rp, encoding='utf8').read()
    used = set(re.findall(r'r:(?:embed|id)="([^"]+)"', s))
    rels = re.findall(r'<Relationship [^>]+/>', r)
    keep = []
    for rel in rels:
        rid = re.search(r'Id="([^"]+)"', rel).group(1)
        typ = re.search(r'Type="([^"]+)"', rel).group(1)
        tgt = re.search(r'Target="([^"]+)"', rel).group(1)
        if typ.endswith('/image') or typ.endswith('/chart'):
            if rid not in used:
                p = os.path.join(work, 'word', tgt)
                if os.path.exists(p):
                    os.remove(p)
                continue
        keep.append(rel)
    media = os.path.join(work, 'word', 'media')
    for rid, name, path in IMG_RELS:
        shutil.copy(path, os.path.join(media, name))
        keep.append(f'<Relationship Id="{rid}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/image" Target="media/{name}"/>')
    r = r[:r.find('<Relationship ')] + ''.join(keep) + '</Relationships>'
    open(rp, 'w', encoding='utf8').write(r)
    # quitar gráficos incrustados del documento de referencia (ya no usados)
    if os.path.isdir(os.path.join(work, 'word', 'charts')):
        shutil.rmtree(os.path.join(work, 'word', 'charts'))
    ct = os.path.join(work, '[Content_Types].xml')
    c = open(ct, encoding='utf8').read()
    c = re.sub(r'<Override PartName="/word/charts/[^>]+/>', '', c)
    c = re.sub(r'<Override PartName="/word/embeddings/[^>]+/>', '', c)
    open(ct, 'w', encoding='utf8').write(c)
    emb = os.path.join(work, 'word', 'embeddings')
    if os.path.isdir(emb):
        shutil.rmtree(emb)
    # propiedades del documento
    cp = os.path.join(work, 'docProps', 'core.xml')
    if os.path.exists(cp):
        cc = open(cp, encoding='utf8').read()
        cc = re.sub(r'Lote\s*5', 'Lote 3', cc)
        open(cp, 'w', encoding='utf8').write(cc)

    # --- empaquetar ---
    if os.path.exists(OUT):
        os.remove(OUT)
    with zipfile.ZipFile(OUT, 'w', zipfile.ZIP_DEFLATED) as z:
        # [Content_Types].xml primero
        z.write(ct, '[Content_Types].xml')
        for root, dirs, files in os.walk(work):
            for f in files:
                full = os.path.join(root, f)
                arc = os.path.relpath(full, work)
                if arc == '[Content_Types].xml':
                    continue
                z.write(full, arc)
    shutil.rmtree(work)
    # guardar interpretaciones para el control
    json.dump(D, open(STATS.replace('.json', '_final.json'), 'w'), ensure_ascii=False, indent=1)
    print('docx ok', OUT, 'imgs', len(IMG_RELS))


main()
