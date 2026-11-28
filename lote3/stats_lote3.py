#!/usr/bin/env python3
"""
Motor estadístico – Informe de Diagnóstico Social y Comercial, LOTE 3.

Calcula todas las tablas desde el Excel respetando los saltos del cuestionario:
  * Universo de cada pregunta = registros que DEBÍAN responderla (según P10 y filtros previos).
  * Respuestas válidas      = respuestas no vacías dentro del universo.
  * Sin respuesta           = registros del universo con celda vacía (se reportan, no se imputan).
  * Fuera de flujo          = respuestas registradas por encuestados a quienes NO correspondía
                              la pregunta (inconsistencias de salto): se reportan y NO se contabilizan.
  * Porcentaje              = frecuencia / respuestas válidas × 100.
"""
import re, sys, json
import pandas as pd
import numpy as np

XLSX = sys.argv[1] if len(sys.argv) > 1 else 'encuestas_edenorte_lote3.xlsx'

# ───────────────────────── utilidades ─────────────────────────
def strip_code(v):
    s = str(v).strip()
    s = re.sub(r'\s+', ' ', s)
    return re.sub(r'^\d+(,\d+)*\.\s*', '', s)

def code_of(v):
    m = re.match(r'^(\d+(?:,\d+)*)\.', str(v).strip())
    return m.group(1) if m else None

def is_blank(v):
    return v is None or (isinstance(v, float) and np.isnan(v)) or (isinstance(v, str) and v.strip() == '')

NSNR = ('No sabe', 'No responde', 'No sabe / no responde', 'No sabe / No responde')

def pct(f, n):
    return round(100.0 * f / n, 2) if n else 0.0

# ───────────────────────── carga ─────────────────────────
H = pd.read_excel(XLSX, sheet_name='Hogares')
C = pd.read_excel(XLSX, sheet_name='Comercios')
assert len(H) == 360, len(H)
assert len(C) == 32, len(C)
HC = list(H.columns); CC = list(C.columns)

def hcol(prefix):
    m = [c for c in HC if c.startswith(prefix)]
    assert len(m) == 1, (prefix, m); return m[0]

def ccol(prefix):
    m = [c for c in CC if c.startswith(prefix)]
    assert len(m) == 1, (prefix, m); return m[0]

# grupos por condición eléctrica (P10)
h10 = H[hcol('10. ')].map(strip_code)
c10 = C[ccol('10. ')].map(strip_code)
HG = {
    'ALL': pd.Series(True, index=H.index),
    'SIN': h10.eq('Conexión sin contrato'),
    'MED': h10.eq('Contrato con medidor'),
    'EST': h10.eq('Contrato con consumo estimado'),
}
HG['CON'] = HG['MED'] | HG['EST']
CG = {
    'ALL': pd.Series(True, index=C.index),
    'SIN': c10.eq('Conexión sin contrato'),
    'MED': c10.eq('Contrato con medidor'),
    'EST': c10.eq('Contrato de consumo estimado'),
}
CG['CON'] = CG['MED'] | CG['EST']
assert HG['SIN'].sum() + HG['MED'].sum() + HG['EST'].sum() == 360
assert CG['SIN'].sum() + CG['MED'].sum() + CG['EST'].sum() == 32

UNIV_TXT_H = {
    'ALL': 'Todos los hogares encuestados',
    'SIN': 'Hogares con conexión sin contrato (P10)',
    'MED': 'Hogares con contrato con medidor (P10)',
    'CON': 'Hogares con contrato: con medidor y con consumo estimado (P10)',
}
UNIV_TXT_C = {
    'ALL': 'Todos los comercios encuestados',
    'SIN': 'Comercios con conexión sin contrato (P10)',
    'CON': 'Comercios con contrato: con medidor y de consumo estimado (P10)',
}

# ───────────────────────── etiquetas de opciones múltiples ─────────────────────────
MULTI_LABELS = {
    'h8': {'1': 'Salario', '2': 'Remesas internacionales', '3': 'Aportes de familiares en el país', '4': 'Rentas',
           '5': 'Negocio propio', '6': 'Pensiones/jubilaciones', '7': 'Subsidio del gobierno', '8': 'Otra'},
    'h26': {'1': 'Teléfono', '3': 'Internet', '4': 'Cable', '5': 'Electricidad', '6': 'Agua potable'},
    'h37': {'1': 'Inversor', '2': 'Planta', '3': 'Velas/velones', '4': 'Lámparas', '6': 'Paneles solares',
            '7': 'Lámparas o focos recargables'},
    'c25': {'3': 'Internet', '5': 'Electricidad', '6': 'Agua potable'},
    'c34': {'1': 'Inversor', '2': 'Planta', '3': 'Velas/velones', '4': 'Lámparas', '7': 'Lámparas o focos recargables'},
}

def multi_label(v, key):
    code = code_of(v)
    if code is None or ',' not in code:
        return strip_code(v)
    parts = code.split(',')
    lab = MULTI_LABELS[key]
    if len(parts) >= 4 or any(p not in lab for p in parts):
        return 'Cuatro o más servicios' if key == 'h26' else 'Combinación: ' + code
    return ' + '.join(lab[p] for p in parts)

def multi_mentions(series, key):
    """Menciones por opción individual (respuesta múltiple), para el archivo de control."""
    cnt = {}
    for v in series:
        code = code_of(v)
        codes = code.split(',') if code else [None]
        for cd in codes:
            name = MULTI_LABELS[key].get(cd, f'Código {cd}') if cd else strip_code(v)
            cnt[name] = cnt.get(name, 0) + 1
    return sorted(cnt.items(), key=lambda kv: -kv[1])

# ───────────────────────── normalización tipo de establecimiento (C4) ─────────────────────────
C4_MAP = {
    'Colmado': 'Colmado', 'Colm. Caba.': 'Colmado', 'Colmado Los 4': 'Colmado',
    'Com. Manuel': 'Comercio (sin especificar)', 'Com. Metrasa': 'Comercio (sin especificar)',
    'Supermercado': 'Supermercado',
    'Banca': 'Banca de lotería', 'Banca Real': 'Banca de lotería',
    'Barbería/Peluquería': 'Barbería/Peluquería', 'Barbería El Chovi': 'Barbería/Peluquería',
    'Salón': 'Salón de belleza/uñas', 'Salón Idalmy': 'Salón de belleza/uñas', 'Centro de uñas': 'Salón de belleza/uñas',
    'Taller': 'Taller', 'Taller Caracol': 'Taller',
    'Almacen': 'Almacén', 'Farmacia': 'Farmacia', 'Papeleria': 'Papelería', 'Tienda': 'Tienda',
    'Ferretería Hierras': 'Ferretería',
}

# ───────────────────────── núcleo de cálculo ─────────────────────────
ITEMS = {'hogares': [], 'comercios': []}
INCONS = []   # (encuesta, No., pregunta, tipo, detalle)

def base_counts(df, col, univ_mask, sheet, qlabel, univ_desc):
    s = df[col]
    answered = s.map(lambda v: not is_blank(v))
    in_u = univ_mask
    valid_mask = answered & in_u
    nonresp_mask = (~answered) & in_u
    outside_mask = answered & (~in_u)
    for idx in df.index[outside_mask]:
        INCONS.append((sheet, df.at[idx, 'No.'], qlabel, 'Respuesta fuera de flujo (no aplicaba)',
                       f'P10={strip_code(df.at[idx, df.columns[40 if sheet=="Hogares" else 22]])}; '
                       f'respuesta registrada: {strip_code(s[idx])}'))
    for idx in df.index[nonresp_mask]:
        INCONS.append((sheet, df.at[idx, 'No.'], qlabel, 'Sin respuesta dentro del universo aplicable',
                       f'P10={strip_code(df.at[idx, df.columns[40 if sheet=="Hogares" else 22]])}'))
    return valid_mask, int(in_u.sum()), int(valid_mask.sum()), int(nonresp_mask.sum()), int(outside_mask.sum())


def add_freq(target, df, col, *, num, title, chart_title, univ, univ_key, order=None, labeler=None,
             sheet='Hogares', note=None, extra=None, mentions_key=None, short=None):
    qlabel = f'P{num}'
    valid, U, n, nr, out = base_counts(df, col, univ, sheet, qlabel, univ_key)
    vals = df.loc[valid, col]
    lab = vals.map(labeler) if labeler else vals.map(strip_code)
    vc = lab.value_counts()
    if order == 'code':
        # orden del cuestionario (códigos), NS/NR al final
        codes = {}
        for v in vals:
            l = labeler(v) if labeler else strip_code(v)
            c = code_of(v)
            codes[l] = float(c.split(',')[0]) if c else 1e9
        keys = sorted(vc.index, key=lambda k: (k in NSNR, codes.get(k, 1e9)))
    elif isinstance(order, list):
        keys = [k for k in order if k in vc.index] + [k for k in vc.index if k not in order]
    else:
        keys = sorted(vc.index, key=lambda k: (k in NSNR or k.startswith('No sabe'), -vc[k], k))
    rows = [(k, int(vc[k]), pct(vc[k], n)) for k in keys]
    assert sum(r[1] for r in rows) == n
    it = dict(sheet=sheet, num=str(num), title=title, chart_title=chart_title, kind='freq',
              univ_key=univ_key, univ_desc=(UNIV_TXT_H if sheet == 'Hogares' else UNIV_TXT_C).get(univ_key, univ_key),
              U=U, n=n, nonresp=nr, outside=out, rows=rows, note=note, short=short or title)
    if mentions_key:
        it['mentions'] = multi_mentions(vals, mentions_key)
    if extra: it.update(extra)
    target.append(it)
    return it


def add_ranges(target, df, col, *, num, title, chart_title, univ, univ_key, bins, sheet='Hogares',
               money=False, invalid=None, note=None, unit=''):
    qlabel = f'P{num}'
    valid, U, n, nr, out = base_counts(df, col, univ, sheet, qlabel, univ_key)
    v = pd.to_numeric(df.loc[valid, col], errors='coerce')
    bad = v.isna()
    if invalid is not None:
        bad = bad | invalid(v)
    for idx in v.index[bad]:
        INCONS.append((sheet, df.at[idx, 'No.'], qlabel, 'Valor fuera de rango / no numérico (excluido)',
                       f'valor registrado: {df.at[idx, col]}'))
    v = v[~bad]
    n = int(len(v))
    rows = []
    for (lab, lo, hi, lo_incl) in bins:
        m = (v > lo if not lo_incl else v >= lo) & (v <= hi)
        rows.append((lab, lo, hi, int(m.sum()), pct(m.sum(), n)))
    assert sum(r[3] for r in rows) == n, (title, sum(r[3] for r in rows), n)
    summ = dict(n=n, media=float(v.mean()), mediana=float(v.median()), minimo=float(v.min()), maximo=float(v.max()))
    target.append(dict(sheet=sheet, num=str(num), title=title, chart_title=chart_title, kind='ranges',
                       univ_key=univ_key,
                       univ_desc=(UNIV_TXT_H if sheet == 'Hogares' else UNIV_TXT_C).get(univ_key, univ_key),
                       U=U, n=n, nonresp=nr, outside=out, excluded=int(bad.sum()), rows=rows, summary=summ,
                       money=money, note=note, unit=unit, short=title))


# ═════════════════════════ HOGARES ═════════════════════════
T = ITEMS['hogares']; A = HG['ALL']
add_freq(T, H, hcol('1. '), num=1, title='¿Quién es el jefe del hogar?', chart_title='Jefe del hogar', univ=A, univ_key='ALL')
add_freq(T, H, hcol('2. '), num=2, title='Género del jefe de hogar', chart_title='Género del jefe de hogar', univ=A, univ_key='ALL')
add_freq(T, H, hcol('3. '), num=3, title='¿Cuántas personas viven en el hogar?', chart_title='Personas por hogar',
         univ=A, univ_key='ALL', labeler=lambda v: f'{int(v)} persona' + ('' if int(v) == 1 else 's'),
         order=[f'{k} persona' + ('' if k == 1 else 's') for k in range(1, 20)])
q4 = add_freq(T, H, hcol('4. '), num=4, title='¿Residen personas con discapacidad?', chart_title='Residen personas con discapacidad',
              univ=A, univ_key='ALL')

# P5 – personas con discapacidad por tipo (universo: P4 = Sí)
u5 = H[hcol('4. ')].map(strip_code).eq('Sí')
dcols = [c for c in HC if c.startswith('5. ')]
types = {'Visual': 'Visual', 'Auditiva': 'Auditiva', 'Motora': 'Motora', 'Intelectual/Cognitiva': 'Intelectual/Cognitiva', 'Otro': 'Otros'}
persons = {v: 0 for v in types.values()}
hh_with_data = 0; otros_desc = []
any5 = H[dcols].apply(lambda r: any(not is_blank(x) for x in r), axis=1)
for idx in H.index[any5 & ~u5]:
    INCONS.append(('Hogares', H.at[idx, 'No.'], 'P5', 'Respuesta fuera de flujo (no aplicaba)',
                   f'P4={strip_code(H.at[idx, hcol("4. ")])}; registra datos de discapacidad'))
for idx in H.index[u5]:
    row_has = False
    for c in dcols:
        t = types[c.split('· ')[1]]
        v = H.at[idx, c]
        if is_blank(v): continue
        try:
            k = int(float(v))
        except Exception:
            k = 1; otros_desc.append(str(v))   # descripción textual en "Otro": se cuenta 1 persona
        if k > 0: row_has = True
        persons[t] += k
    if row_has: hh_with_data += 1
    else:
        INCONS.append(('Hogares', H.at[idx, 'No.'], 'P5', 'Sin respuesta dentro del universo aplicable', 'P4=Sí sin tipo de discapacidad registrado'))
tot5 = sum(persons.values())
rows5 = sorted([(k, v, pct(v, tot5)) for k, v in persons.items() if v > 0], key=lambda r: -r[1])
T.append(dict(sheet='Hogares', num='5', title='Cantidad de personas con discapacidad, por tipo de discapacidad',
              chart_title='Personas con discapacidad por tipo', kind='freq', first_col='Categoría',
              univ_key='P4=Sí', univ_desc='Hogares que declararon residir personas con discapacidad (P4 = Sí)',
              U=int(u5.sum()), n=tot5, hh_valid=hh_with_data, nonresp=int(u5.sum()) - hh_with_data,
              outside=int((any5 & ~u5).sum()), rows=rows5, unit_noun='personas', otros_desc=otros_desc,
              short='Personas con discapacidad por tipo'))

add_freq(T, H, hcol('6. '), num=6, title='Tipo de vivienda', chart_title='Tipo de vivienda', univ=A, univ_key='ALL')

# P7 – gastos por rubro
gcols = [c for c in HC if c.startswith('7. ')]
g_rows = []
for c in gcols:
    v = pd.to_numeric(H[c], errors='coerce').dropna()
    v = v[v > 0]
    g_rows.append(dict(rubro=c.split('· ')[1], n=int(len(v)), cobertura=pct(len(v), 360),
                       media=float(v.mean()) if len(v) else 0, mediana=float(v.median()) if len(v) else 0,
                       minimo=float(v.min()) if len(v) else 0, maximo=float(v.max()) if len(v) else 0))
g_rows.sort(key=lambda r: -r['n'])
T.append(dict(sheet='Hogares', num='7', title='Gastos aproximados por rubro (RD$)', chart_title='Gasto mensual promedio por rubro (RD$)',
              kind='gastos', univ_key='ALL', univ_desc='Todos los hogares encuestados (cobertura = hogares que reportan gasto en el rubro / 360)',
              U=360, n=360, nonresp=0, outside=0, rows=g_rows, short='Gastos por rubro'))

add_freq(T, H, hcol('8. '), num=8, title='Principal fuente de ingreso', chart_title='Principal fuente de ingreso', univ=A,
         univ_key='ALL', labeler=lambda v: multi_label(v, 'h8'), mentions_key='h8',
         note='Las respuestas con más de una fuente se presentan como combinación, tal como fueron registradas.')
add_freq(T, H, hcol('9. '), num=9, title='¿Dispone de algún subsidio del Estado?', chart_title='Dispone de subsidio del Estado', univ=A, univ_key='ALL')
add_freq(T, H, hcol('10. '), num=10, title='Condición del servicio eléctrico', chart_title='Condición del servicio eléctrico', univ=A, univ_key='ALL')
add_freq(T, H, hcol('11. '), num=11, title='Razones que le han impedido contratarse', chart_title='Razones que le han impedido contratarse',
         univ=HG['SIN'], univ_key='SIN')
add_freq(T, H, hcol('12a. '), num='12a', title='Consumo mensual (KWH)', chart_title='Consumo mensual (KWH)', univ=HG['MED'], univ_key='MED', order='code')
add_freq(T, H, hcol('12b. '), num='12b', title='¿Qué tiempo tiene con el medidor?', chart_title='Tiempo con el medidor', univ=HG['MED'], univ_key='MED', order='code')
C_ = HG['CON']
add_freq(T, H, hcol('13. '), num=13, title='¿Qué tiempo tiene contratado?', chart_title='Tiempo contratado', univ=C_, univ_key='CON', order='code')
add_freq(T, H, hcol('14. '), num=14, title='¿Consumo subsidiado por Bono Luz?', chart_title='Consumo subsidiado por Bono Luz', univ=C_, univ_key='CON')
add_freq(T, H, hcol('15. '), num=15, title='¿Cuánto paga al mes por electricidad?', chart_title='Pago mensual por electricidad', univ=C_, univ_key='CON', order='code')
add_freq(T, H, hcol('16. '), num=16, title='¿Sabe leer el medidor correctamente?', chart_title='Sabe leer el medidor', univ=C_, univ_key='CON')
add_freq(T, H, hcol('17. '), num=17, title='Satisfacción con la medición del consumo', chart_title='Satisfacción con la medición del consumo', univ=C_, univ_key='CON')
add_freq(T, H, hcol('18. '), num=18, title='Calidad del servicio eléctrico', chart_title='Calidad del servicio eléctrico', univ=C_, univ_key='CON')
add_freq(T, H, hcol('19. '), num=19, title='¿Recibe la factura todos los meses a tiempo?', chart_title='Recibe la factura a tiempo', univ=C_, univ_key='CON')
add_freq(T, H, hcol('20. '), num=20, title='¿La factura es fácil de comprender?', chart_title='La factura es fácil de comprender', univ=C_, univ_key='CON')
add_freq(T, H, hcol('21. '), num=21, title='¿Cómo prefiere recibir su factura?', chart_title='Preferencia de recepción de la factura', univ=C_, univ_key='CON')
add_freq(T, H, hcol('22. '), num=22, title='¿Paga sin retraso la factura?', chart_title='Paga sin retraso la factura', univ=C_, univ_key='CON')
add_freq(T, H, hcol('23. '), num=23, title='¿Hay oficinas o estafetas de pago en la localidad?', chart_title='Oficinas o estafetas de pago en la localidad', univ=C_, univ_key='CON')
add_freq(T, H, hcol('24. '), num=24, title='¿Gestión Social ha impartido charlas de uso racional?', chart_title='Charlas de uso racional', univ=C_, univ_key='CON')
add_freq(T, H, hcol('25. '), num=25, title='¿Las reclamaciones han tenido respuesta adecuada?', chart_title='Respuesta adecuada a reclamaciones', univ=C_, univ_key='CON')
add_freq(T, H, hcol('26. '), num=26, title='Servicio más prioritario para pagar', chart_title='Servicio más prioritario para pagar', univ=C_, univ_key='CON',
         labeler=lambda v: multi_label(v, 'h26'), mentions_key='h26',
         note='Las respuestas con más de un servicio se presentan como combinación, tal como fueron registradas.')
add_freq(T, H, hcol('27. '), num=27, title='Atención recibida en oficinas comerciales', chart_title='Atención en oficinas comerciales', univ=C_, univ_key='CON')
add_freq(T, H, hcol('28. '), num=28, title='Atención y trato de las brigadas técnicas', chart_title='Atención de las brigadas técnicas', univ=C_, univ_key='CON')
add_ranges(T, H, hcol('29. '), num=29, title='Horas de recreación diarias por la energía recibida', chart_title='Horas de recreación diarias',
           univ=C_, univ_key='CON', unit='horas',
           bins=[('0 – 2 horas', 0, 2, True), ('Más de 2 a 4 horas', 2, 4, False), ('Más de 4 a 6 horas', 4, 6, False),
                 ('Más de 6 a 8 horas', 6, 8, False), ('Más de 8 a 10 horas', 8, 10, False), ('Más de 10 horas', 10, 24, False)],
           invalid=lambda v: (v < 0) | (v > 24))
add_freq(T, H, hcol('30. '), num=30, title='¿Las horas de energía le permiten dormir bien?', chart_title='Las horas de energía permiten dormir bien', univ=A, univ_key='ALL')
add_freq(T, H, hcol('31. '), num=31, title='¿Cuántas horas de energía recibe diariamente?', chart_title='Horas de energía diarias', univ=A, univ_key='ALL', order='code')
add_freq(T, H, hcol('32. '), num=32, title='¿Tiene usted inversor?', chart_title='Tiene inversor', univ=A, univ_key='ALL')
u33 = H[hcol('32. ')].map(strip_code).eq('Sí')
add_freq(T, H, hcol('33. '), num=33, title='¿Cuántas baterías tiene su inversor?', chart_title='Baterías del inversor', univ=u33, univ_key='P32=Sí',
         order='code', extra=dict(univ_desc='Hogares que tienen inversor (P32 = Sí)'))
add_freq(T, H, hcol('34. '), num=34, title='¿Tiene planta eléctrica?', chart_title='Tiene planta eléctrica', univ=A, univ_key='ALL')
u35 = H[hcol('34. ')].map(strip_code).eq('Sí')
add_freq(T, H, hcol('35. '), num=35, title='¿De cuántos kilos es su planta?', chart_title='Capacidad de la planta', univ=u35, univ_key='P34=Sí',
         order='code', extra=dict(univ_desc='Hogares que tienen planta eléctrica (P34 = Sí)'))
add_freq(T, H, hcol('36. '), num=36, title='Aparatos de control de voltaje', chart_title='Aparatos de control de voltaje', univ=A, univ_key='ALL')
add_freq(T, H, hcol('37. '), num=37, title='Fuente principal de generación cuando no hay suministro', chart_title='Fuente principal cuando no hay suministro',
         univ=A, univ_key='ALL', labeler=lambda v: multi_label(v, 'h37'), mentions_key='h37',
         note='Las respuestas con más de una fuente se presentan como combinación, tal como fueron registradas.')
MONEY_BINS = [('Hasta RD$200', 0, 200, True), ('RD$201 – RD$500', 200, 500, False),
              ('RD$501 – RD$1,000', 500, 1000, False), ('Más de RD$1,000', 1000, 10**9, False)]
add_ranges(T, H, hcol('38. '), num=38, title='Costo promedio mensual de esa fuente (RD$)', chart_title='Costo mensual de la fuente alternativa (RD$)',
           univ=A, univ_key='ALL', bins=MONEY_BINS, money=True)
add_freq(T, H, hcol('39. '), num=39, title='¿Personas del hogar realizando estudios?', chart_title='Personas del hogar realizando estudios', univ=A, univ_key='ALL')
u40 = H[hcol('39. ')].map(strip_code).eq('Sí')
add_freq(T, H, hcol('40. '), num=40, title='¿Los estudios que realiza, lo hace de manera virtual o presencial?', chart_title='Modalidad de los estudios',
         univ=u40, univ_key='P39=Sí', extra=dict(univ_desc='Hogares con personas realizando estudios (P39 = Sí)'))
add_freq(T, H, hcol('41. '), num=41, title='¿Las horas del servicio eléctrico permiten a los estudiantes hacer tareas?',
         chart_title='Las horas de servicio permiten hacer tareas', univ=u40, univ_key='P39=Sí',
         extra=dict(univ_desc='Hogares con personas realizando estudios (P39 = Sí)'))
u42 = u40 & H[hcol('40. ')].map(lambda v: strip_code(v) in ('Virtual', 'Ambas') if not is_blank(v) else False)
add_freq(T, H, hcol('42. '), num=42, title='Cuando toma clases virtuales, ¿cuál es la opción que se presenta con mayor frecuencia?',
         chart_title='Situación más frecuente en clases virtuales', univ=u42, univ_key='P40=Virtual/Ambas', order='code',
         extra=dict(univ_desc='Hogares con estudios en modalidad virtual o mixta (P40 = Virtual o Ambas)'))
add_freq(T, H, hcol('43. '), num=43, title='¿El alumbrado público es suficiente y adecuado?', chart_title='Alumbrado público suficiente y adecuado', univ=A, univ_key='ALL')
add_freq(T, H, hcol('44. '), num=44, title='Condiciones del alumbrado público', chart_title='Condiciones del alumbrado público', univ=A, univ_key='ALL', order='code')

# ═════════════════════════ COMERCIOS ═════════════════════════
T = ITEMS['comercios']; A = CG['ALL']; K = CG['CON']
S = 'Comercios'
add_freq(T, C, ccol('1. '), num=1, title='Género del dueño del negocio', chart_title='Género del dueño del negocio', univ=A, univ_key='ALL', sheet=S)
add_freq(T, C, ccol('2. '), num=2, title='Nacionalidad del dueño', chart_title='Nacionalidad del dueño', univ=A, univ_key='ALL', sheet=S)
add_freq(T, C, ccol('3. '), num=3, title='Responsable o encargado del negocio', chart_title='Responsable o encargado del negocio', univ=A, univ_key='ALL', sheet=S)
add_freq(T, C, ccol('4. '), num=4, title='Tipo de establecimiento', chart_title='Tipo de establecimiento', univ=A, univ_key='ALL', sheet=S,
         labeler=lambda v: C4_MAP.get(str(v).strip(), str(v).strip()),
         note='Respuesta abierta; los nombres registrados se agruparon por tipo de negocio (ver archivo de control).')
add_freq(T, C, ccol('5. '), num=5, title='¿Cuál es la cantidad de empleados que tiene el negocio?', chart_title='Cantidad de empleados', univ=A, univ_key='ALL', sheet=S,
         labeler=lambda v: f'{int(v)} empleado' + ('' if int(v) == 1 else 's'),
         order=[f'{k} empleado' + ('' if k == 1 else 's') for k in range(0, 50)])
add_freq(T, C, ccol('6. '), num=6, title='El local comercial es', chart_title='Tenencia del local comercial', univ=A, univ_key='ALL', sheet=S)
add_freq(T, C, ccol('7. '), num=7, title='¿El local está compartido con vivienda?', chart_title='Local compartido con vivienda', univ=A, univ_key='ALL', sheet=S)
add_freq(T, C, ccol('8. '), num=8, title='Ubicación del negocio', chart_title='Ubicación del negocio', univ=A, univ_key='ALL', sheet=S)
add_freq(T, C, ccol('9. '), num=9, title='Costo mensual de operación', chart_title='Costo mensual de operación', univ=A, univ_key='ALL', sheet=S, order='code')
add_freq(T, C, ccol('10. '), num=10, title='Condición del servicio eléctrico', chart_title='Condición del servicio eléctrico', univ=A, univ_key='ALL', sheet=S)
add_freq(T, C, ccol('11. '), num=11, title='Razones por las que no tiene contrato', chart_title='Razones por las que no tiene contrato', univ=CG['SIN'], univ_key='SIN', sheet=S)
add_freq(T, C, ccol('12. '), num=12, title='¿Qué tiempo tiene con el medidor?', chart_title='Tiempo con el medidor', univ=K, univ_key='CON', sheet=S, order='code')
add_freq(T, C, ccol('13. '), num=13, title='¿Sabe leer el medidor?', chart_title='Sabe leer el medidor', univ=K, univ_key='CON', sheet=S)
add_freq(T, C, ccol('14. '), num=14, title='¿Conforme con la medición de su consumo?', chart_title='Conforme con la medición de su consumo', univ=K, univ_key='CON', sheet=S)
u15 = K & C[ccol('14. ')].map(lambda v: strip_code(v) == 'No' if not is_blank(v) else False)
add_freq(T, C, ccol('15. '), num=15, title='¿Por qué no está satisfecho con la medición?', chart_title='Motivo de insatisfacción con la medición',
         univ=u15, univ_key='P14=No', sheet=S,
         extra=dict(univ_desc='Comercios con contrato que no están conformes con la medición (P14 = No)'))
add_freq(T, C, ccol('16. '), num=16, title='Consumo mensual (KWH)', chart_title='Consumo mensual (KWH)', univ=K, univ_key='CON', sheet=S, order='code')
add_freq(T, C, ccol('17. '), num=17, title='¿Cuánto paga al mes por electricidad?', chart_title='Pago mensual por electricidad', univ=K, univ_key='CON', sheet=S, order='code')
add_freq(T, C, ccol('18. '), num=18, title='¿Su consumo se mantiene sin variaciones?', chart_title='Consumo sin variaciones', univ=K, univ_key='CON', sheet=S)
add_freq(T, C, ccol('19. '), num=19, title='¿Recibe su factura a tiempo mensualmente?', chart_title='Recibe la factura a tiempo', univ=K, univ_key='CON', sheet=S)
add_freq(T, C, ccol('20. '), num=20, title='¿Por cuál vía la recibe?', chart_title='Vía de recepción de la factura', univ=K, univ_key='CON', sheet=S,
         note='La opción abierta 20b «Otra vía (especifique)» no registró respuestas.')
add_freq(T, C, ccol('21. '), num=21, title='¿La factura es fácil de comprender?', chart_title='La factura es fácil de comprender', univ=K, univ_key='CON', sheet=S)
add_freq(T, C, ccol('22. '), num=22, title='¿Paga regularmente el servicio eléctrico?', chart_title='Paga regularmente el servicio', univ=K, univ_key='CON', sheet=S)
add_freq(T, C, ccol('23. '), num=23, title='¿Dónde paga frecuentemente su factura?', chart_title='Lugar de pago de la factura', univ=K, univ_key='CON', sheet=S)
add_freq(T, C, ccol('24. '), num=24, title='¿Gestión Social ha impartido charlas de uso racional?', chart_title='Charlas de uso racional', univ=K, univ_key='CON', sheet=S)
add_freq(T, C, ccol('25. '), num=25, title='Servicio más prioritario para pagar', chart_title='Servicio más prioritario para pagar', univ=K, univ_key='CON', sheet=S,
         labeler=lambda v: multi_label(v, 'c25'), mentions_key='c25',
         note='Las respuestas con más de un servicio se presentan como combinación, tal como fueron registradas.')
add_freq(T, C, ccol('26. '), num=26, title='Calidad del servicio eléctrico', chart_title='Calidad del servicio eléctrico', univ=K, univ_key='CON', sheet=S)
add_freq(T, C, ccol('27. '), num=27, title='Atención recibida en oficinas comerciales', chart_title='Atención en oficinas comerciales', univ=K, univ_key='CON', sheet=S)
add_freq(T, C, ccol('28. '), num=28, title='Atención y trato de las brigadas técnicas', chart_title='Atención de las brigadas técnicas', univ=K, univ_key='CON', sheet=S)
add_ranges(T, C, ccol('29. '), num=29, title='Horas de energía eléctrica que recibe diariamente', chart_title='Horas de energía diarias',
           univ=A, univ_key='ALL', sheet=S, unit='horas',
           bins=[('1 – 5 horas', 1, 5, True), ('6 – 10 horas', 6, 10, True), ('11 – 15 horas', 11, 15, True),
                 ('16 – 20 horas', 16, 20, True), ('21 – 24 horas', 21, 24, True)],
           invalid=lambda v: (v < 0) | (v > 24))
add_freq(T, C, ccol('30. '), num=30, title='¿Cómo afectan las horas/calidad del servicio a sus clientes?', chart_title='Efecto del servicio sobre los clientes', univ=A, univ_key='ALL', sheet=S)
add_freq(T, C, ccol('31. '), num=31, title='¿Debe usar reductores o elevadores de voltaje?', chart_title='Uso de reductores o elevadores de voltaje', univ=A, univ_key='ALL', sheet=S)
u32 = C[ccol('31. ')].map(strip_code).eq('Sí')
add_freq(T, C, ccol('32. '), num=32, title='Aparatos de control de voltaje que dispone', chart_title='Aparatos de control de voltaje', univ=u32, univ_key='P31=Sí', sheet=S,
         extra=dict(univ_desc='Comercios que deben usar reductores o elevadores de voltaje (P31 = Sí)'))
add_freq(T, C, ccol('33. '), num=33, title='En los últimos 6 meses, ¿ha perdido materia prima u oportunidad de negocio por la calidad del servicio eléctrico?',
         chart_title='Pérdida de materia prima u oportunidad de negocio', univ=A, univ_key='ALL', sheet=S)
add_freq(T, C, ccol('34. '), num=34, title='Cuando no tiene suministro de energía eléctrica, ¿cuál es su principal fuente de energía o iluminación?',
         chart_title='Fuente principal cuando no hay suministro', univ=A, univ_key='ALL', sheet=S,
         labeler=lambda v: multi_label(v, 'c34'), mentions_key='c34',
         note='Las respuestas con más de una fuente se presentan como combinación, tal como fueron registradas.')
add_ranges(T, C, ccol('35. '), num=35, title='¿Cuál es el costo promedio mensual de esa fuente (RD$) de energía o iluminación?',
           chart_title='Costo mensual de la fuente alternativa (RD$)', univ=A, univ_key='ALL', sheet=S, bins=MONEY_BINS, money=True)

# ───────────────────────── salida ─────────────────────────
meta = dict(
    n_hog=len(H), n_com=len(C),
    groups_h={k: int(v.sum()) for k, v in HG.items()},
    groups_c={k: int(v.sum()) for k, v in CG.items()},
    zona_h=H['Zona'].value_counts().to_dict(),
    c4_map=C4_MAP,
)
out = dict(meta=meta, items=ITEMS,
           incons=[list(map(lambda x: x if isinstance(x, str) else (int(x) if isinstance(x, (int, np.integer)) else str(x)), r)) for r in INCONS])
json.dump(out, open(sys.argv[2] if len(sys.argv) > 2 else 'stats.json', 'w'), ensure_ascii=False, indent=1, default=float)
print('OK', len(ITEMS['hogares']), len(ITEMS['comercios']), 'incons', len(INCONS))
print(meta['groups_h'], meta['groups_c'])
