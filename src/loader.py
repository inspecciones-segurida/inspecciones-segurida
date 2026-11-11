"""Lectura de los Excel, detección de hojas y normalización no destructiva.

Los archivos originales nunca se modifican: se leen en memoria y toda limpieza se
aplica sobre una copia (DataFrame). Cada transformación queda registrada en Log.
"""
import os
import re
import unicodedata

import numpy as np
import openpyxl
import pandas as pd

import config
from src.utils import Log, parse_code


def _detect_sheet(path, wanted, keyword):
    wb = openpyxl.load_workbook(path, read_only=True)
    names = wb.sheetnames
    wb.close()
    if wanted and wanted in names:
        return wanted, names
    for n in names:
        if keyword in unicodedata.normalize("NFKD", n).lower():
            return n, names
    if len(names) == 1:
        return names[0], names
    raise ValueError(f"No se pudo identificar la hoja de '{keyword}' en {path}: {names}")


def _norm_cell(x):
    """Recorta espacios y colapsa espacios internos; vacío -> NaN."""
    if x is None:
        return np.nan
    if isinstance(x, float) and np.isnan(x):
        return np.nan
    if isinstance(x, str):
        s = re.sub(r"\s+", " ", x).strip()
        return np.nan if s == "" else s
    return x


def _canon_case(series, pop, col):
    """Unifica variantes que difieren SOLO en mayúsculas/minúsculas o tildes de
    sí/si cuando representan inequívocamente la misma categoría."""
    vals = series.dropna()
    vals = vals[vals.map(lambda v: isinstance(v, str))]
    if vals.empty:
        return series
    groups = {}
    for v, n in vals.value_counts().items():
        groups.setdefault(v.lower(), []).append((v, n))
    mapping = {}
    for variants in groups.values():
        if len(variants) > 1:
            canon = max(variants, key=lambda t: t[1])[0]
            for v, n in variants:
                if v != canon:
                    mapping[v] = canon
                    Log.transform(pop, col, "Normalización de mayúsculas",
                                  f"'{v}' → '{canon}'", int(n))
    return series.replace(mapping) if mapping else series


def load_population(pop):
    path = config.HOUSEHOLDS_FILE if pop == "hogares" else config.BUSINESSES_FILE
    wanted = config.HOUSEHOLDS_SHEET if pop == "hogares" else config.BUSINESSES_SHEET
    keyword = "hogar" if pop == "hogares" else "comerc"
    sheet, all_sheets = _detect_sheet(path, wanted, keyword)

    raw = pd.read_excel(path, sheet_name=sheet, dtype=object)
    info = dict(population=pop, file=os.path.basename(path), path=path, sheet=sheet,
                all_sheets=all_sheets, n_rows=len(raw), n_cols=raw.shape[1],
                columns=list(raw.columns))
    Log.transform(pop, "(hoja)", "Lectura", f"Archivo '{info['file']}', hoja '{sheet}': "
                  f"{len(raw)} registros, {raw.shape[1]} columnas", len(raw))

    df = raw.copy()
    n_blank = 0
    for c in df.columns:
        before = df[c].map(lambda x: isinstance(x, str) and x.strip() == "").sum()
        n_blank += int(before)
        df[c] = df[c].map(_norm_cell)
        if re.match(r"^\d", str(c)):
            df[c] = _canon_case(df[c], pop, c)
    if n_blank:
        Log.transform(pop, "(todas)", "Celdas vacías", "Cadenas vacías o solo espacios tratadas "
                      "como valor faltante (vacío)", n_blank)

    # Recodificaciones documentadas de texto libre
    for col, mapping in config.RECODES.get(pop, {}).items():
        if col in df.columns:
            for old, new in mapping.items():
                n = int((df[col] == old).sum())
                if n:
                    df[col] = df[col].replace(old, new)
                    Log.transform(pop, col, "Recodificación (config.RECODES)",
                                  f"'{old}' → '{new}'", n)
    # Filas totalmente vacías en preguntas
    qcols = [c for c in df.columns if re.match(r"^\d", str(c))]
    empty_rows = df[qcols].isna().all(axis=1)
    if empty_rows.any():
        Log.issue(pop, "(registro)", "Registro sin respuestas",
                  f"{int(empty_rows.sum())} registro(s) sin ninguna respuesta en las preguntas", int(empty_rows.sum()))
    info["raw"] = raw
    return df, info


def data_quality_checks(df, info):
    """Controles de calidad sobre metadatos (no alteran los datos)."""
    pop = info["population"]
    if "No." in df.columns:
        ids = df["No."].dropna().astype(str)
        dup = ids[ids.duplicated(keep=False)]
        if not dup.empty:
            Log.issue(pop, "No.", "Número de encuesta duplicado",
                      f"Números repetidos: {sorted(set(dup), key=lambda x: (len(x), x))}", int(dup.nunique()))
        miss = int(df["No."].isna().sum())
        if miss:
            Log.issue(pop, "No.", "Número de encuesta vacío",
                      f"{miss} registro(s) sin número de encuesta", miss, "Baja")
    if "Archivo de origen" in df.columns:
        f = df["Archivo de origen"].dropna()
        dup = f[f.duplicated(keep=False)]
        if not dup.empty:
            Log.issue(pop, "Archivo de origen", "Archivo de origen repetido",
                      f"Mismo formulario digitalizado en más de un registro: {sorted(set(dup))}"
                      " (posible registro duplicado; se conservan ambos)", int(len(dup)), "Alta")
    if "Fecha" in df.columns:
        parsed = df["Fecha"].map(parse_date)
        info["dates"] = parsed
        ok = parsed.dropna()
        bad = df["Fecha"][parsed.isna() & df["Fecha"].notna()]
        if len(ok):
            # Fechas atípicas: fuera de ±45 días alrededor de la mediana
            med = ok.median()
            atyp = ok[(ok - med).abs() > pd.Timedelta(days=45)]
            if len(atyp):
                Log.issue(pop, "Fecha", "Fecha atípica",
                          "Fechas alejadas del periodo de levantamiento: "
                          + ", ".join(sorted(set(df.loc[atyp.index, 'Fecha'].astype(str)))), len(atyp), "Baja")
            info["date_ok"] = ok[(ok - med).abs() <= pd.Timedelta(days=45)]
        if len(bad):
            Log.issue(pop, "Fecha", "Fecha inválida",
                      "Valores no interpretables como fecha: " + ", ".join(sorted(set(bad.astype(str)))),
                      len(bad), "Baja")
        n_fmt = df["Fecha"].dropna().astype(str).map(lambda s: re.sub(r"\d", "9", s)).nunique()
        if n_fmt > 1:
            Log.issue(pop, "Fecha", "Formatos de fecha heterogéneos",
                      f"{n_fmt} formatos de escritura distintos (dd-mm-aaaa, dd/mm/aa, ...)", None, "Baja")
    for c in ["Municipio", "Distrito municipal", "Provincia", "Sector", "Subproyecto", "Entrevistador"]:
        if c in df.columns:
            n = df[c].nunique()
            if n > 5:
                Log.issue(pop, c, "Variantes de escritura en metadatos",
                          f"{n} valores distintos con variantes ortográficas/transcripción (p. ej. "
                          + ", ".join(f"'{v}'" for v in df[c].value_counts().index[:4]) +
                          "). No se normalizan automáticamente; no afectan a las preguntas.", n, "Baja")


def parse_date(s):
    if not isinstance(s, str):
        if isinstance(s, (pd.Timestamp,)):
            return s
        return pd.NaT
    m = re.match(r"^\s*(\d{1,2})[-/](\d{1,2})[-/](\d{2,4})\s*$", s)
    if not m:
        return pd.NaT
    d, mth, y = int(m.group(1)), int(m.group(2)), int(m.group(3))
    if y < 100:
        y += 2000
    try:
        return pd.Timestamp(year=y, month=mth, day=d)
    except ValueError:
        return pd.NaT


def detect_lot(dfs):
    lots = set()
    for df in dfs:
        if "Lote" in df.columns:
            lots |= set(df["Lote"].dropna().astype(str))
    return lots.pop() if len(lots) == 1 else ""


def codes_of(value):
    codes, _ = parse_code(value)
    return codes or []
