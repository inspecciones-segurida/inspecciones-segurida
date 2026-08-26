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

# Preguntas que son sub-columnas de respuesta múltiple (prefijo compartido)
MULTI_PREFIXES_HOG = [
    '5. Cantidad de personas por discapacidad',
    '7. Gastos aproximados por rubro (RD$)',
]
MULTI_PREFIXES_COM = []

# Preguntas condicionadas hogares: {col → condición (col_padre, valor_padre)}
CONDITIONAL_HOG = {
    '33. ¿Cuántas baterías tiene su inversor?': ('32. ¿Tiene usted inversor?', '1. Sí'),
    '35. ¿De cuántos kilos es su planta?':     ('34. ¿Tiene planta eléctrica?', '1. Sí'),
    '11. Razones que le han impedido contratarse': ('10. Condición del servicio eléctrico', None),  # Sólo sin contrato
    '12a. Consumo mensual (KWH)':               ('10. Condición del servicio eléctrico', '2. Contrato con medidor'),
    '12b. ¿Qué tiempo tiene con el medidor?':  ('10. Condición del servicio eléctrico', '2. Contrato con medidor'),
    '40. Modalidad de los estudios':            ('39. ¿Personas del hogar realizando estudios?', '1. Sí'),
    '41. ¿Las horas de servicio permiten hacer tareas?': ('39. ¿Personas del hogar realizando estudios?', '1. Sí'),
    '42. En clases virtuales, lo más frecuente es': ('40. Modalidad de los estudios', '2. Virtual'),
}
CONDITIONAL_COM = {
    '11. Razones por las que no tiene contrato': ('10. Condición del servicio eléctrico', None),
    '12. ¿Qué tiempo tiene con el medidor?':    ('10. Condición del servicio eléctrico', '1. Contrato con medidor'),
    '13. ¿Sabe leer el medidor?':               ('10. Condición del servicio eléctrico', '1. Contrato con medidor'),
    '14. ¿Conforme con la medición de su consumo?': ('10. Condición del servicio eléctrico', '1. Contrato con medidor'),
    '15. ¿Por qué no está satisfecho con la medición?': ('14. ¿Conforme con la medición de su consumo?', '2. No'),
    '32. Aparatos de control de voltaje que dispone': ('31. ¿Debe usar reductores o elevadores de voltaje?', '1. Sí'),
}

# Variables numéricas (se muestran estadísticas descriptivas)
NUMERIC_COLS = {
    '3. ¿Cuántas personas viven en el hogar?',
    '29. Horas de recreación diarias por la energía recibida',
    '38. Costo promedio mensual de esa fuente (RD$)',
    '35. Costo promedio mensual de esa fuente (RD$)',   # comercios
    '29. Horas de energía eléctrica que recibe diariamente',  # comercios (object→numeric)
}

# Cols de gastos (todas numéricas)
GASTO_PATTERN = re.compile(r'7\. Gastos aproximados por rubro')


def _is_meta(col):
    return col in META_COLS

def _is_gastos(col):
    return bool(GASTO_PATTERN.match(col))

def _get_valid_series(df, col, condition=None):
    """Retorna la serie filtrada por condición si aplica."""
    s = df[col]
    if condition:
        parent_col, parent_val = condition
        if parent_val is not None:
            mask = df[parent_col] == parent_val
        else:
            # Condición genérica: no tiene contrato
            mask = ~df[parent_col].isin(['2. Contrato con medidor', '1. Contrato con medidor'])
        s = s[mask]
    return s

def freq_table(series):
    """Tabla de frecuencias para variables categóricas."""
    valid = series.dropna()
    total_valid = len(valid)
    counts = valid.value_counts(dropna=True).reset_index()
    counts.columns = ['Respuesta', 'Frecuencia']
    counts = counts.sort_values('Frecuencia', ascending=False).reset_index(drop=True)
    counts['Porcentaje válido'] = (counts['Frecuencia'] / total_valid * 100).round(1)
    total_row = pd.DataFrame({
        'Respuesta': ['Total'],
        'Frecuencia': [total_valid],
        'Porcentaje válido': [100.0]
    })
    counts = pd.concat([counts, total_row], ignore_index=True)
    return counts, total_valid, len(series) - total_valid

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

def analyze_multi_group(df, prefix):
    """Analiza columnas de respuesta múltiple con mismo prefijo."""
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

def _extract_question_number(col):
    m = re.match(r'^(\d+[a-z]?)[\.\s]', col)
    if m:
        try:
            return float(m.group(1).replace('a', '.1').replace('b', '.2'))
        except:
            return 0
    return 999

def analyze_dataframe(df, population, conditional_map, multi_prefixes):
    """Produce lista de análisis para cada variable."""
    results = []
    processed_prefixes = set()

    for col in df.columns:
        if _is_meta(col):
            continue

        # Agrupar respuesta múltiple por prefijo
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

        # Condición / filtro
        cond_raw = conditional_map.get(col)
        cond_note = None
        if cond_raw:
            parent_col, parent_val = cond_raw
            if parent_val:
                cond_note = f"Variable aplicada exclusivamente a quienes respondieron '{parent_val}' en '{parent_col}'."
            else:
                cond_note = f"Variable aplicada a quienes NO tienen contrato en '{parent_col}'."

        series = _get_valid_series(df, col, cond_raw)
        n_total = len(series)
        n_missing = series.isna().sum()
        n_valid = n_total - n_missing

        # Gastos → numérica
        if _is_gastos(col) or col in NUMERIC_COLS:
            summ = numeric_summary(series)
            results.append({
                'population': population,
                'col': col,
                'question': col,
                'type': 'numeric',
                'summary': summ,
                'n_total': n_total,
                'n_valid': n_valid,
                'n_missing': n_missing,
                'condition': cond_raw,
                'condition_note': cond_note,
            })
            continue

        # Intentar numérico
        num_s = pd.to_numeric(series, errors='coerce')
        if num_s.notna().sum() > n_valid * 0.8 and col in NUMERIC_COLS:
            summ = numeric_summary(num_s)
            results.append({
                'population': population,
                'col': col,
                'question': col,
                'type': 'numeric',
                'summary': summ,
                'n_total': n_total,
                'n_valid': n_valid,
                'n_missing': n_missing,
                'condition': cond_raw,
                'condition_note': cond_note,
            })
            continue

        # Categórica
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
