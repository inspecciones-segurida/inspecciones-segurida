"""Carga, limpia y estructura los datos del Excel."""
import re
import pandas as pd
import numpy as np
import sys, os
sys.path.insert(0, os.path.dirname(os.path.dirname(os.path.abspath(__file__))))
import config

_TRANSFORMATIONS = []

def _log(msg):
    _TRANSFORMATIONS.append(msg)

def _normalize_text(s):
    if not isinstance(s, str):
        return s
    return s.strip()

def _normalize_col(series, col_name):
    """Normaliza espacios y unifica mayúsculas/minúsculas si son claramente iguales."""
    if series.dtype != object:
        return series
    cleaned = series.apply(lambda x: x.strip() if isinstance(x, str) else x)
    # Detectar variantes de Sí/No
    si_variants  = {"si", "sí", "SI", "SÍ", "Si", "Sí"}
    no_variants  = {"no", "NO", "No"}
    replaced_si = replaced_no = 0
    def fix_yn(x):
        nonlocal replaced_si, replaced_no
        if isinstance(x, str):
            xs = x.strip()
            if xs in si_variants and xs != "1. Sí":
                replaced_si += 1
                return "1. Sí"
            if xs in no_variants and xs != "2. No":
                replaced_no += 1
                return "2. No"
        return x
    # Solo normalizar si la columna tiene respuestas sí/no sueltas
    sample = cleaned.dropna().unique()
    raw_yns = [v for v in sample if isinstance(v, str) and v.strip() in si_variants | no_variants]
    if raw_yns:
        cleaned = cleaned.apply(fix_yn)
        if replaced_si or replaced_no:
            _log(f"[NORM] '{col_name}': {replaced_si} 'Sí' y {replaced_no} 'No' normalizados.")
    return cleaned

def _check_duplicates(df, sheet_name):
    dup = df[df.duplicated(subset=['No.'], keep=False)]
    if not dup.empty:
        nos = dup['No.'].unique().tolist()
        _log(f"[WARN] '{sheet_name}': Números de encuesta duplicados: {nos}")
    return dup

def load_sheet(sheet_name):
    df = pd.read_excel(config.EXCEL_FILE, sheet_name=sheet_name, header=0)
    _log(f"[LOAD] Hoja '{sheet_name}': {len(df)} filas, {len(df.columns)} columnas.")
    # Normalizar todas las columnas de texto
    for col in df.columns:
        df[col] = _normalize_col(df[col], col)
    _check_duplicates(df, sheet_name)
    return df

def load_all():
    hog = load_sheet(config.HOUSEHOLDS_SHEET)
    com = load_sheet(config.BUSINESSES_SHEET)
    return hog, com

def get_transformations():
    return list(_TRANSFORMATIONS)
