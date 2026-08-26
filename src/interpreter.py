"""Genera interpretaciones descriptivas automáticas en español profesional."""
import re

def _clean(label):
    return re.sub(r'^\d+[\.\)]\s*', '', str(label)).strip()

def _fmt_pct(v):
    return f"{v:.1f}%"

def interpret_categorical(analysis):
    tbl = analysis['table']
    q   = analysis['question'].split('.')[-1].strip() if '.' in analysis['question'] else analysis['question']
    q   = q.rstrip('?').strip()
    rows = tbl[tbl['Respuesta'] != 'Total']
    if len(rows) == 0:
        return "No se registraron respuestas válidas para esta variable."

    r1 = rows.iloc[0]
    cat1 = _clean(r1['Respuesta'])
    pct1 = r1.get('Porcentaje válido', 0)
    frq1 = int(r1['Frecuencia'])
    n_valid = analysis['n_valid']
    n_miss  = analysis['n_missing']
    pop     = analysis['population']

    intro_templates = [
        f"Respecto a la variable {q}, la respuesta predominante fue '{cat1}', "
        f"con {frq1} casos que representan el {_fmt_pct(pct1)} de los {pop} con respuesta válida.",
        f"En relación con {q}, la categoría más frecuente correspondió a '{cat1}', "
        f"concentrando el {_fmt_pct(pct1)} de las respuestas ({frq1} casos).",
        f"Los resultados para {q} muestran que '{cat1}' fue la opción predominante, "
        f"alcanzando el {_fmt_pct(pct1)} ({frq1} casos).",
    ]
    import hashlib
    idx = int(hashlib.md5(q.encode()).hexdigest(), 16) % len(intro_templates)
    text = intro_templates[idx]

    if len(rows) >= 2:
        r2 = rows.iloc[1]
        cat2 = _clean(r2['Respuesta'])
        pct2 = r2.get('Porcentaje válido', 0)
        frq2 = int(r2['Frecuencia'])
        text += (f" En segundo lugar se ubicó '{cat2}', con {frq2} casos ({_fmt_pct(pct2)}).")

    if len(rows) >= 3:
        rest = rows.iloc[2:]
        minors = [f"'{_clean(r['Respuesta'])}' ({_fmt_pct(r['Porcentaje válido'])})" for _, r in rest.iterrows()]
        if len(minors) == 1:
            text += f" En menor proporción se registró {minors[0]}."
        else:
            text += f" En menor proporción se ubicaron {', '.join(minors[:-1])} y {minors[-1]}."

    if n_miss > 0:
        text += f" Se registraron {n_miss} caso(s) sin respuesta."

    cond_note = analysis.get('condition_note')
    if cond_note:
        text += f" {cond_note}"

    return text


def interpret_numeric(analysis):
    summ = analysis.get('summary')
    q = analysis['question'].split('.')[-1].strip() if '.' in analysis['question'] else analysis['question']
    q = q.rstrip('?').strip()
    if not summ:
        return "No se contó con valores numéricos válidos para esta variable."

    text = (
        f"Los resultados para {q} muestran que, sobre {summ['Válidos']} registros válidos, "
        f"el valor promedio fue de {summ['Promedio']}, con una mediana de {summ['Mediana']}. "
        f"El rango observado osciló entre {summ['Mínimo']} y {summ['Máximo']}."
    )
    cond_note = analysis.get('condition_note')
    if cond_note:
        text += f" {cond_note}"
    return text


def interpret_multiple(analysis):
    tbl = analysis['table']
    q = analysis['question']
    q_short = q.split('·')[0].strip()
    n_total = analysis['n_total']

    rows = tbl.sort_values('Frecuencia', ascending=False)
    if len(rows) == 0:
        return "No se registraron respuestas para esta variable."

    r1 = rows.iloc[0]
    cat1 = _clean(r1['Categoría'])
    pct1 = r1['% del total']
    frq1 = int(r1['Frecuencia'])

    text = (
        f"En cuanto a {q_short}, se trata de una pregunta de respuesta múltiple, "
        f"por lo que los porcentajes se calculan sobre el total de {n_total} encuestados y no suman 100%. "
        f"La subcategoría más frecuente fue '{cat1}', presente en {frq1} casos ({_fmt_pct(pct1)} del total)."
    )
    if len(rows) >= 2:
        r2 = rows.iloc[1]
        cat2 = _clean(r2['Categoría'])
        pct2 = r2['% del total']
        text += f" Le siguió '{cat2}' con el {_fmt_pct(pct2)}."
    return text


def interpret_gastos(analysis):
    tbl = analysis['table']
    if tbl.empty:
        return "No se registraron datos de gastos para esta variable."
    top = tbl.iloc[0]
    n_total = analysis['n_total']
    text = (
        f"Respecto a los {len(tbl)} rubros de gasto mensual consultados, "
        f"el promedio más alto corresponde a '{top['Rubro']}' con RD$ {top['Promedio (RD$)']:,.1f} "
        f"({top['% del total']:.0f}% de la muestra)."
    )
    if len(tbl) >= 2:
        r2 = tbl.iloc[1]
        text += (f" Le siguió '{r2['Rubro']}' con un promedio de RD$ {r2['Promedio (RD$)']:,.1f} "
                 f"({r2['% del total']:.0f}% de la muestra).")
    # Mencionar electricidad si está en la tabla
    elec_row = tbl[tbl['Rubro'].str.contains('lectricidad', case=False, na=False)]
    if not elec_row.empty:
        e = elec_row.iloc[0]
        text += (f" El rubro de Electricidad registró un promedio mensual de "
                 f"RD$ {e['Promedio (RD$)']:,.1f} ({e['% del total']:.0f}% de la muestra).")
    return text


def interpret_multiselect_expanded(analysis):
    tbl = analysis['table']
    q = analysis['question'].split('.')[-1].strip().rstrip('?').strip()
    n_valid = analysis['n_valid']
    n_combo = analysis.get('n_combo', 0)
    if tbl.empty:
        return "No se registraron respuestas válidas para esta variable."
    r1 = tbl.iloc[0]
    cat1 = str(r1['Respuesta'])
    pct1 = r1['Porcentaje válido']
    frq1 = int(r1['Frecuencia'])
    text = (
        f"Respecto a la variable {q}, se trata de una pregunta de respuesta múltiple, "
        f"por lo que los porcentajes se calculan sobre {n_valid} respondentes y no suman 100%. "
        f"La opción más seleccionada fue '{cat1}', presente en {frq1} casos "
        f"({_fmt_pct(pct1)} de los respondentes)."
    )
    if len(tbl) >= 2:
        r2 = tbl.iloc[1]
        cat2 = str(r2['Respuesta'])
        pct2 = r2['Porcentaje válido']
        text += f" En segundo lugar se ubicó '{cat2}' con el {_fmt_pct(pct2)}."
    if n_combo > 0:
        text += (f" Se registraron {n_combo} caso(s) en que el encuestado seleccionó "
                 f"varias opciones simultáneamente.")
    return text


def auto_interpret(analysis):
    t = analysis['type']
    if t == 'categorical':
        return interpret_categorical(analysis)
    if t == 'numeric':
        return interpret_numeric(analysis)
    if t == 'multiple_response':
        return interpret_multiple(analysis)
    if t == 'gastos_group':
        return interpret_gastos(analysis)
    if t == 'multiselect_expanded':
        return interpret_multiselect_expanded(analysis)
    return ""
