#!/usr/bin/env python3
"""
Archivo de control estadístico (.xlsx) + verificación independiente contra el Excel original.
Uso: control_lote3.py <encuestas.xlsx> <stats_final.json> <salida.xlsx>
"""
import sys, json, re
import pandas as pd
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter

XLSX, STATS, OUT = sys.argv[1:4]
D = json.load(open(STATS))
H = pd.read_excel(XLSX, sheet_name='Hogares')
C = pd.read_excel(XLSX, sheet_name='Comercios')

HDR = PatternFill('solid', fgColor='1F4E79'); ALT = PatternFill('solid', fgColor='EBF5FB'); TOT = PatternFill('solid', fgColor='D6E4F0')
WF = Font(bold=True, color='FFFFFF', name='Calibri'); BF = Font(bold=True, name='Calibri')
thin = Side(style='thin', color='BFBFBF'); BOX = Border(left=thin, right=thin, top=thin, bottom=thin)
ERRORS = []


def sheet(wb, name, header, rows, widths, pct_cols=(), money_cols=()):
    ws = wb.create_sheet(name)
    ws.append(header)
    for c in ws[1]:
        c.fill = HDR; c.font = WF; c.alignment = Alignment(horizontal='center', vertical='center', wrap_text=True); c.border = BOX
    for r in rows:
        ws.append(r)
    for i, w in enumerate(widths, 1):
        ws.column_dimensions[get_column_letter(i)].width = w
    for row in ws.iter_rows(min_row=2):
        for c in row:
            c.border = BOX
            c.alignment = Alignment(vertical='top', wrap_text=True)
            if c.column in pct_cols:
                c.number_format = '0.00%'
            if c.column in money_cols:
                c.number_format = '#,##0.00'
    ws.freeze_panes = 'A2'
    return ws


# ─────────── verificación independiente (lógica directa, sin reutilizar el motor) ───────────
def sc(v):
    return re.sub(r'^\d+(,\d+)*\.\s*', '', re.sub(r'\s+', ' ', str(v).strip()))


def indep(df, colprefix, mask):
    col = [c for c in df.columns if c.startswith(colprefix)][0]
    s = df.loc[mask, col].dropna()
    s = s[s.astype(str).str.strip() != '']
    return len(s)


h10 = H[[c for c in H.columns if c.startswith('10. ')][0]].map(sc)
c10 = C[[c for c in C.columns if c.startswith('10. ')][0]].map(sc)
HM = {'ALL': H.index == H.index, 'SIN': h10.eq('Conexión sin contrato').values, 'MED': h10.eq('Contrato con medidor').values,
      'CON': h10.isin(['Contrato con medidor', 'Contrato con consumo estimado']).values}
CM = {'ALL': C.index == C.index, 'SIN': c10.eq('Conexión sin contrato').values, 'CON': c10.isin(['Contrato con medidor', 'Contrato de consumo estimado']).values}

wb = Workbook(); wb.remove(wb.active)

# 1. Resumen
m = D['meta']
res = [
    ('Hogares (hoja «Hogares»)', len(H), 360, 'OK' if len(H) == 360 else 'ERROR'),
    ('Comercios (hoja «Comercios»)', len(C), 32, 'OK' if len(C) == 32 else 'ERROR'),
    ('Total', len(H) + len(C), 392, 'OK' if len(H) + len(C) == 392 else 'ERROR'),
    ('Hogares – Conexión sin contrato (P10)', m['groups_h']['SIN'], '', 'Universo P11'),
    ('Hogares – Contrato con medidor (P10)', m['groups_h']['MED'], '', 'Universo P12a–P12b'),
    ('Hogares – Contrato con consumo estimado (P10)', m['groups_h']['EST'], '', ''),
    ('Hogares – Con contrato (medidor + estimado)', m['groups_h']['CON'], '', 'Universo P13–P29'),
    ('Comercios – Conexión sin contrato (P10)', m['groups_c']['SIN'], '', 'Universo P11'),
    ('Comercios – Contrato con medidor (P10)', m['groups_c']['MED'], '', ''),
    ('Comercios – Contrato de consumo estimado (P10)', m['groups_c']['EST'], '', ''),
    ('Comercios – Con contrato (medidor + estimado)', m['groups_c']['CON'], '', 'Universo P12–P28'),
]
ws = sheet(wb, 'Resumen', ['Concepto', 'Registros en Excel', 'Cantidad oficial', 'Control / uso'], res, [48, 18, 16, 28])
ws.append([]); ws.append(['Fórmula del porcentaje: Frecuencia / Respuestas válidas de la pregunta × 100. Las celdas vacías por salto no se contabilizan.'])
ws.append(['Las respuestas registradas por encuestados a quienes no correspondía la pregunta se listan en la hoja «Inconsistencias» y no se contabilizan.'])

# 2. Matriz de control
mx = []
for pop, df, MM in (('hogares', H, HM), ('comercios', C, CM)):
    for it in D['items'][pop]:
        if it['kind'] == 'gastos':
            dist = '; '.join(f"{r['rubro']}: n={r['n']}" for r in it['rows'])
            denom = 'n por rubro'
        elif it['kind'] == 'ranges':
            dist = '; '.join(f'{r[0]}: {r[3]} ({r[4]:.2f}%)' for r in it['rows'])
            denom = it['n']
        else:
            dist = '; '.join(f'{r[0]}: {r[1]} ({r[2]:.2f}%)' for r in it['rows'])
            denom = it['n']
        cond = {'ALL': 'Todas', 'SIN': 'Conexión sin contrato', 'MED': 'Contrato con medidor',
                'CON': 'Con contrato (medidor + consumo estimado)'}.get(it['univ_key'], it['univ_key'])
        # verificación independiente del n válido (preguntas simples)
        chk = ''
        if it['kind'] in ('freq', 'ranges') and not (pop == 'hogares' and it['num'] == '5') and it['univ_key'] in MM:
            pref = f"{it['num']}. "
            nn = indep(df, pref, MM[it['univ_key']]) - it.get('excluded', 0)
            chk = 'OK' if nn == it['n'] else f'DIFERENCIA ({nn})'
            if chk != 'OK':
                ERRORS.append((pop, it['num'], nn, it['n']))
            tot = sum(r[1] for r in it['rows']) if it['kind'] == 'freq' else sum(r[3] for r in it['rows'])
            if tot != it['n']:
                ERRORS.append((pop, it['num'], 'suma', tot, it['n']))
        mx.append((pop.capitalize(), it['num'], it['title'], it['univ_desc'], cond, it['U'], it['n'] if it['kind'] != 'gastos' else 360,
                   it['nonresp'], it['outside'], it.get('excluded', 0), denom, dist, chk or 'Revisado'))
sheet(wb, 'Matriz_control', ['Encuesta', 'Pregunta', 'Título', 'Población a la que corresponde', 'Condición de servicio aplicable',
                             'Debían responder (universo)', 'Respuestas válidas', 'Vacías dentro del universo', 'Respuestas fuera de flujo (no contabilizadas)',
                             'Valores fuera de rango excluidos', 'Denominador utilizado', 'Frecuencias y porcentajes calculados', 'Verificación independiente'],
      mx, [11, 9, 40, 40, 26, 13, 12, 12, 16, 12, 12, 80, 14])

# 3–4. Frecuencias (con fórmula de porcentaje)
for pop, name in (('hogares', 'Frecuencias_Hogares'), ('comercios', 'Frecuencias_Comercios')):
    ws = wb.create_sheet(name)
    ws.append(['Pregunta', 'Título', 'Respuesta / rango', 'Frecuencia', 'Denominador (válidas)', 'Porcentaje (fórmula)', 'Porcentaje en informe'])
    for c in ws[1]:
        c.fill = HDR; c.font = WF; c.alignment = Alignment(horizontal='center', wrap_text=True)
    for it in D['items'][pop]:
        if it['kind'] == 'gastos':
            continue
        start = ws.max_row + 1
        for i, r in enumerate(it['rows']):
            lab, f, p = (r[0], r[1], r[2]) if it['kind'] == 'freq' else (r[0], r[3], r[4])
            rr = ws.max_row + 1
            ws.append([it['num'], it['title'], lab, f, it['n'], f'=D{rr}/E{rr}', p / 100])
            if i % 2 == 0:
                for c in ws[rr]: c.fill = ALT
        rr = ws.max_row + 1
        ws.append([it['num'], it['title'], 'Total', f'=SUM(D{start}:D{rr-1})', it['n'], f'=D{rr}/E{rr}', None])
        for c in ws[rr]: c.fill = TOT; c.font = BF
    for row in ws.iter_rows(min_row=2):
        row[5].number_format = '0.00%'; row[6].number_format = '0.00%'
    for i, w in enumerate([9, 50, 42, 11, 13, 13, 13], 1):
        ws.column_dimensions[get_column_letter(i)].width = w
    ws.freeze_panes = 'A2'

# 5. Gastos (P7) y resúmenes numéricos
g = next(it for it in D['items']['hogares'] if it['num'] == '7')
sheet(wb, 'P7_Gastos_Hogares', ['Rubro', 'Válidos (n, monto > 0)', 'Cobertura (n/360)', 'Promedio RD$', 'Mediana RD$', 'Mínimo RD$', 'Máximo RD$'],
      [(r['rubro'], r['n'], r['cobertura'] / 100, r['media'], r['mediana'], r['minimo'], r['maximo']) for r in g['rows']],
      [30, 18, 16, 14, 14, 14, 14], pct_cols=(3,), money_cols=(4, 5, 6, 7))
nr = []
for pop in ('hogares', 'comercios'):
    for it in D['items'][pop]:
        if it['kind'] == 'ranges':
            s = it['summary']
            nr.append((pop.capitalize(), it['num'], it['title'], s['n'], round(100 * s['n'] / it['U'], 2) / 100, s['media'], s['mediana'], s['minimo'], s['maximo']))
sheet(wb, 'Resumenes_numericos', ['Encuesta', 'Pregunta', 'Título', 'n válidos', 'Cobertura (n/universo)', 'Promedio', 'Mediana', 'Mínimo', 'Máximo'],
      nr, [11, 9, 50, 10, 14, 12, 12, 12, 12], pct_cols=(5,), money_cols=(6, 7, 8, 9))

# 6. Menciones (respuesta múltiple)
mm = []
for pop in ('hogares', 'comercios'):
    for it in D['items'][pop]:
        for lab, f in it.get('mentions', []):
            mm.append((pop.capitalize(), it['num'], it['title'], lab, f, it['n'], f / it['n']))
sheet(wb, 'Menciones_multiples', ['Encuesta', 'Pregunta', 'Título', 'Opción (mención individual)', 'Menciones', 'Encuestados válidos', '% de encuestados'],
      mm, [11, 9, 40, 34, 11, 14, 14], pct_cols=(7,))

# 7. P5 detalle
p5 = next(it for it in D['items']['hogares'] if it['num'] == '5')
sheet(wb, 'P5_Discapacidad', ['Tipo', 'Personas', '% sobre personas reportadas'], [(r[0], r[1], r[2] / 100) for r in p5['rows']] +
      [('Total', p5['n'], 1.0), ('Hogares con P4 = Sí (universo)', p5['U'], None), ('Hogares que detallaron el tipo', p5['hh_valid'], None),
       ('Descripciones textuales en «Otro» (contadas como 1 persona)', '; '.join(p5['otros_desc']), None)], [50, 60, 16], pct_cols=(3,))

# 8. Agrupación tipo de establecimiento
c4 = C[[c for c in C.columns if c.startswith('4. ')][0]].astype(str).str.strip().value_counts()
sheet(wb, 'C4_Agrupacion', ['Valor registrado en Excel', 'Frecuencia', 'Categoría usada en el informe'],
      [(k, int(v), m['c4_map'].get(k, k)) for k, v in c4.items()], [30, 11, 32])

# 9. Inconsistencias
sheet(wb, 'Inconsistencias', ['Encuesta', 'No. de encuesta', 'Pregunta', 'Tipo de incidencia', 'Detalle'], D['incons'], [11, 14, 10, 42, 70])

# 10. Interpretaciones
it_rows = [(pop.capitalize(), it['num'], it['title'], it.get('interpretacion', '')) for pop in ('hogares', 'comercios') for it in D['items'][pop]]
sheet(wb, 'Interpretaciones', ['Encuesta', 'Pregunta', 'Título', 'Interpretación incluida en el informe'], it_rows, [11, 9, 40, 120])

wb.move_sheet('Matriz_control', offset=1 - wb.sheetnames.index('Matriz_control'))
wb.save(OUT)
print('control ok', OUT, 'errores', ERRORS)
sys.exit(1 if ERRORS else 0)
