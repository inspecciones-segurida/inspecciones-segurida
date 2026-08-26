"""Calcula estadísticas para cada variable."""
import numpy as np
import pandas as pd
import re

# Columnas que son metadatos (no preguntas)
META_COLS = {
    'No.', 'Fecha', 'Lote', 'Entrevistador', 'Supervisor',
    'Distrito municipal', 'Municipio', 'Provincia', 'Región',
    'Sector', 'Subsector', 'Subproyecto', 'Zona',
    'Archivo de origen', 'Registrado el'
}

# Prefijo de gastos (grupo numérico con promedios por categoría)
GASTOS_PREFIX = '7. Gastos aproximados por rubro (RD$)'

# Preguntas que son sub-columnas de respuesta múltiple (prefijo compartido)
# Gastos ya NO está aquí: se maneja como tipo 'gastos_group'
MULTI_PREFIXES_HOG = [
    '5. Cantidad de personas por discapacidad',
]
MULTI_PREFIXES_COM = []

# Columnas que tienen respuesta múltiple codificada en un solo campo
# "3,5,6. 3,5,6" → se expanden en opciones individuales
MULTISELECT_ENCODED_HOG = {
    '26. Servicio más prioritario para pagar',
    '37. Fuente principal cuando no hay suministro',
}
MULTISELECT_ENCODED_COM = {
    '25. Servicio más prioritario para pagar',
    '34. Fuente principal cuando no hay suministro',
}

# Preguntas condicionadas hogares: {col → (col_padre, valor_padre)}
# valor_padre puede ser str, lista de str, o None (sin contrato)
CONDITIONAL_HOG = {
    '33. ¿Cuántas baterías tiene su inversor?':    ('32. ¿Tiene usted inversor?', '1. Sí'),
    '35. ¿De cuántos kilos es su planta?':          ('34. ¿Tiene planta eléctrica?', '1. Sí'),
    '11. Razones que le han impedido contratarse':  ('10. Condición del servicio eléctrico',
                                                      ['1. Conexión sin contrato', '4. No tiene servicio eléctrico']),
    '12a. Consumo mensual (KWH)':                   ('10. Condición del servicio eléctrico', '2. Contrato con medidor'),
    '12b. ¿Qué tiempo tiene con el medidor?':       ('10. Condición del servicio eléctrico', '2. Contrato con medidor'),
    '40. Modalidad de los estudios':                ('39. ¿Personas del hogar realizando estudios?', '1. Sí'),
    '41. ¿Las horas de servicio permiten hacer tareas?': ('39. ¿Personas del hogar realizando estudios?', '1. Sí'),
    '42. En clases virtuales, lo más frecuente es': ('40. Modalidad de los estudios', '2. Virtual'),
}
CONDITIONAL_COM = {
    '11. Razones por las que no tiene contrato': ('10. Condición del servicio eléctrico',
                                                   ['3. Conexión sin contrato']),
    '12. ¿Qué tiempo tiene con el medidor?':    ('10. Condición del servicio eléctrico', '1. Contrato con medidor'),
    '13. ¿Sabe leer el medidor?':               ('10. Condición del servicio eléctrico', '1. Contrato con medidor'),
    '14. ¿Conforme con la medición de su consumo?': ('10. Condición del servicio eléctrico', '1. Contrato con medidor'),
    '15. ¿Por qué no está satisfecho con la medición?': ('14. ¿Conforme con la medición de su consumo?', '2. No'),
    '32. Aparatos de control de voltaje que dispone': ('31. ¿Debe usar reductores o elevadores de voltaje?', '1. Sí'),
}

# Variables numéricas (estadísticas descriptivas)
NUMERIC_COLS = {
    '29. Horas de recreación diarias por la energía recibida',
    '38. Costo promedio mensual de esa fuente (RD$)',
    '35. Costo promedio mensual de esa fuente (RD$)',   # comercios
    '29. Horas de energía eléctrica que recibe diariamente',  # comercios
}


def _is_meta(col):
    return col in META_COLS

def _is_gastos(col):
    return col.startswith(GASTOS_PREFIX)

# ── Limpieza de etiquetas de categorías ──────────────────────────────────────
_PREFIX_RE = re.compile(r'^\d+[\.\)]\s*')

def _clean_cat(val):
    """Elimina prefijo numérico 'N. ' de etiquetas de categorías."""
    s = str(val).strip()
    return _PREFIX_RE.sub('', s).strip()


# ── Series filtrada por condición ─────────────────────────────────────────────
def _get_valid_series(df, col, condition=None):
    """Retorna la serie filtrada por condición si aplica."""
    s = df[col]
    if condition:
        parent_col, parent_val = condition
        if isinstance(parent_val, list):
            mask = df[parent_col].isin(parent_val)
        elif parent_val is not None:
            mask = df[parent_col] == parent_val
        else:
            # Fallback: no contrato (valores que no contienen 'Contrato')
            mask = ~df[parent_col].fillna('').str.contains('Contrato', case=False)
        s = s[mask]
    return s


# ── Tabla de frecuencias (categórica) ─────────────────────────────────────────
def freq_table(series):
    """Tabla de frecuencias para variables categóricas, con etiquetas limpias."""
    valid = series.dropna()
    total_valid = len(valid)

    counts = valid.value_counts(dropna=True).reset_index()
    counts.columns = ['Respuesta', 'Frecuencia']

    # Limpiar prefijos numéricos de las etiquetas
    counts['Respuesta'] = counts['Respuesta'].apply(_clean_cat)

    counts = counts.sort_values('Frecuencia', ascending=False).reset_index(drop=True)
    counts['Porcentaje válido'] = (counts['Frecuencia'] / total_valid * 100).round(1)

    total_row = pd.DataFrame({
        'Respuesta': ['Total'],
        'Frecuencia': [total_valid],
        'Porcentaje válido': [100.0]
    })
    counts = pd.concat([counts, total_row], ignore_index=True)
    return counts, total_valid, len(series) - total_valid


# ── Resumen numérico ──────────────────────────────────────────────────────────
def numeric_summary(series):
    """Resumen estadístico para variables numéricas."""
    s = pd.to_numeric(series, errors='coerce').dropna()
    if len(s) == 0:
        return None
    return {
        'Válidos': len(s),
        'Promedio': round(s.mean(), 2),
        'Mediana': round(s.median(), 2),
        'Mínimo': round(s.min(), 2),
        'Máximo': round(s.max(), 2),
        'Desv. estándar': round(s.std(), 2),
    }


# ── Análisis de grupo de gastos ───────────────────────────────────────────────
def analyze_gastos_group(df, prefix):
    """Calcula promedio, N y % de respuesta por categoría de gasto."""
    cols = [c for c in df.columns if c.startswith(prefix)]
    n_total = len(df)
    rows = []
    for col in cols:
        label = col.replace(prefix + ' · ', '').strip()
        series = pd.to_numeric(df[col], errors='coerce')
        n_valid = series.notna().sum()
        avg = round(series.mean(), 1) if n_valid > 0 else 0.0
        pct = round(n_valid / n_total * 100, 1)
        rows.append({
            'Rubro': label,
            'N respondentes': n_valid,
            '% del total': pct,
            'Promedio (RD$)': avg,
        })
    tbl = pd.DataFrame(rows).sort_values('Promedio (RD$)', ascending=False).reset_index(drop=True)
    return tbl, n_total


# ── Análisis de respuesta múltiple por prefijo ────────────────────────────────
def analyze_multi_group(df, prefix):
    """Analiza columnas de respuesta múltiple con mismo prefijo (presencia/ausencia)."""
    cols = [c for c in df.columns if c.startswith(prefix)]
    result = []
    n_total = len(df)
    for col in cols:
        label = col.replace(prefix + ' · ', '').strip()
        valid = df[col].dropna()
        freq = len(valid)
        pct = round(freq / n_total * 100, 1)
        result.append({'Categoría': label, 'Frecuencia': freq, '% del total': pct})
    return pd.DataFrame(result), n_total


# ── Expansión de respuesta múltiple codificada en un solo campo ───────────────
def expand_multiselect_column(series):
    """
    Para columnas donde varios valores se codifican como "3,5,6. 3,5,6":
    - Extrae el mapeo código→etiqueta de los valores simples ("3. Internet")
    - Expande los multi-select contando cada opción individualmente
    Retorna: (dict label→count, n_total_respondentes, n_combo)
    """
    single_re = re.compile(r'^(\d+)\.\s+(.+)$')
    multi_re  = re.compile(r'^([\d,|]+)[\.\s]')

    # 1. Construir mapeo código → etiqueta desde valores simples
    code_to_label = {}
    for raw in series.dropna().unique():
        raw = str(raw).strip()
        m = single_re.match(raw)
        if m:
            code_to_label[m.group(1)] = _clean_cat(m.group(2))

    # 2. Contar opciones expandidas
    label_counts = {}
    n_resp = 0
    n_combo = 0

    for raw in series.dropna():
        raw = str(raw).strip()
        m = multi_re.match(raw)
        if not m:
            continue
        # normalizar separadores (| también aparece en COM)
        codes_str = re.sub(r'[|]', ',', m.group(1))
        codes = [c.strip() for c in codes_str.split(',') if c.strip()]
        if len(codes) > 1:
            n_combo += 1
        for code in codes:
            label = code_to_label.get(code, f'Opción {code}')
            label_counts[label] = label_counts.get(label, 0) + 1
        n_resp += 1

    return label_counts, code_to_label, n_resp, n_combo


def analyze_multiselect_encoded(df, col, n_total_df):
    """Analiza una columna de respuesta múltiple codificada como un solo campo."""
    series = df[col]
    n_missing = series.isna().sum()
    n_respondentes = series.notna().sum()

    label_counts, code_map, n_resp, n_combo = expand_multiselect_column(series)

    rows = []
    for label, count in sorted(label_counts.items(), key=lambda x: -x[1]):
        pct = round(count / n_respondentes * 100, 1) if n_respondentes > 0 else 0.0
        rows.append({'Respuesta': label, 'Frecuencia': count, 'Porcentaje válido': pct})

    tbl = pd.DataFrame(rows) if rows else pd.DataFrame(columns=['Respuesta', 'Frecuencia', 'Porcentaje válido'])
    return tbl, n_respondentes, n_missing, n_combo


# ── Número de pregunta para ordenar ──────────────────────────────────────────
def _extract_question_number(col):
    m = re.match(r'^(\d+[a-z]?)[\.\s]', col)
    if m:
        try:
            return float(m.group(1).replace('a', '.1').replace('b', '.2'))
        except Exception:
            return 0
    return 999


# ── Análisis completo de un DataFrame ────────────────────────────────────────
def analyze_dataframe(df, population, conditional_map, multi_prefixes,
                      multiselect_encoded_cols=None):
    """Produce lista de análisis para cada variable."""
    if multiselect_encoded_cols is None:
        multiselect_encoded_cols = set()

    results = []
    processed_prefixes = set()
    gastos_done = False
    n_total_df = len(df)

    for col in df.columns:
        if _is_meta(col):
            continue

        # ── Grupo de gastos ──────────────────────────────────────────────
        if _is_gastos(col):
            if not gastos_done:
                gastos_done = True
                tbl, n_total = analyze_gastos_group(df, GASTOS_PREFIX)
                results.append({
                    'population': population,
                    'col': GASTOS_PREFIX,
                    'question': GASTOS_PREFIX,
                    'type': 'gastos_group',
                    'table': tbl,
                    'n_total': n_total,
                    'n_valid': n_total,
                    'n_missing': 0,
                    'condition': None,
                    'condition_note': None,
                })
            continue

        # ── Respuesta múltiple por prefijo (ej: discapacidad) ───────────
        matched_prefix = None
        for pfx in multi_prefixes:
            if col.startswith(pfx):
                matched_prefix = pfx
                break

        if matched_prefix:
            if matched_prefix in processed_prefixes:
                continue
            processed_prefixes.add(matched_prefix)
            tbl, n_total = analyze_multi_group(df, matched_prefix)
            results.append({
                'population': population,
                'col': matched_prefix,
                'question': matched_prefix,
                'type': 'multiple_response',
                'table': tbl,
                'n_total': n_total,
                'n_valid': n_total,
                'n_missing': 0,
                'condition': None,
                'condition_note': None,
            })
            continue

        # ── Respuesta múltiple codificada en un campo ────────────────────
        if col in multiselect_encoded_cols:
            tbl, n_valid, n_missing, n_combo = analyze_multiselect_encoded(df, col, n_total_df)
            note = (f"Pregunta de respuesta múltiple. Los porcentajes se calculan sobre "
                    f"{n_valid} respondentes. Se detectaron {n_combo} registro(s) con "
                    f"selección combinada.")
            results.append({
                'population': population,
                'col': col,
                'question': col,
                'type': 'multiselect_expanded',
                'table': tbl,
                'n_total': n_total_df,
                'n_valid': n_valid,
                'n_missing': n_missing,
                'n_combo': n_combo,
                'condition': None,
                'condition_note': note,
            })
            continue

        # ── Condición / filtro ───────────────────────────────────────────
        cond_raw = conditional_map.get(col)
        cond_note = None
        if cond_raw:
            parent_col, parent_val = cond_raw
            if isinstance(parent_val, list):
                vals_str = ' o '.join(f"'{v}'" for v in parent_val)
                cond_note = (f"Variable aplicada exclusivamente a quienes respondieron "
                             f"{vals_str} en '{parent_col}'.")
            elif parent_val:
                cond_note = (f"Variable aplicada exclusivamente a quienes respondieron "
                             f"'{_clean_cat(parent_val)}' en '{parent_col}'.")
            else:
                cond_note = f"Variable aplicada a quienes no tienen contrato."

        series = _get_valid_series(df, col, cond_raw)
        n_total = len(series)
        n_missing = series.isna().sum()
        n_valid = n_total - n_missing

        # ── Variable numérica explícita ──────────────────────────────────
        if col in NUMERIC_COLS:
            summ = numeric_summary(series)
            results.append({
                'population': population,
                'col': col,
                'question': col,
                'type': 'numeric',
                'summary': summ,
                'raw_series': series,
                'n_total': n_total,
                'n_valid': n_valid if summ is None else summ['Válidos'],
                'n_missing': n_missing,
                'condition': cond_raw,
                'condition_note': cond_note,
            })
            continue

        # ── Variable numérica detectada ──────────────────────────────────
        num_s = pd.to_numeric(series, errors='coerce')
        if num_s.notna().sum() > 0 and num_s.notna().sum() == n_valid:
            # Es toda numérica (ej: "3. ¿Cuántas personas viven en el hogar?")
            summ = numeric_summary(num_s)
            if summ:
                results.append({
                    'population': population,
                    'col': col,
                    'question': col,
                    'type': 'numeric',
                    'summary': summ,
                    'raw_series': series,
                    'n_total': n_total,
                    'n_valid': summ['Válidos'],
                    'n_missing': n_missing,
                    'condition': cond_raw,
                    'condition_note': cond_note,
                })
                continue

        # ── Categórica ───────────────────────────────────────────────────
        tbl, tv, tm = freq_table(series)
        results.append({
            'population': population,
            'col': col,
            'question': col,
            'type': 'categorical',
            'table': tbl,
            'n_total': n_total,
            'n_valid': tv,
            'n_missing': tm + n_missing,
            'condition': cond_raw,
            'condition_note': cond_note,
        })

    return results
