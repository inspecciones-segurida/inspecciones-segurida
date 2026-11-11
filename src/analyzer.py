"""Clasificación de variables y cálculo de estadísticas.

Cada pregunta del Excel se convierte en un diccionario "variable" con:
  population, key, cols, letters, number, title, kind, universe_n, n_answered,
  n_missing, n_out_filter, filter_desc, table (DataFrame), summary (dict), notes.

kind ∈ {categorical, multiple, numeric, numeric_group, count_group, empty}
"""
import re

import numpy as np
import pandas as pd

import config
from src.utils import Log, parse_code, question_number, strip_number, is_nsnr, is_na, col_letter


# ─────────────────────────────────────────────────────────────────────────────
# Helpers
# ─────────────────────────────────────────────────────────────────────────────
def _is_meta(col):
    return col in config.META_COLUMNS or question_number(str(col)) is None


def _to_number(x):
    if isinstance(x, (int, float, np.integer, np.floating)) and not (isinstance(x, float) and np.isnan(x)):
        return float(x)
    if isinstance(x, str):
        s = x.strip().replace("RD$", "").replace(" ", "")
        if re.fullmatch(r"-?\d+([.,]\d+)?", s):
            return float(s.replace(",", "."))
    return None


def _numeric_share(series):
    s = series.dropna()
    if s.empty:
        return 0.0
    return s.map(lambda x: _to_number(x) is not None).mean()


def _is_coded(series):
    s = series.dropna()
    s = s[s.map(lambda v: isinstance(v, str))]
    if s.empty:
        return False
    return s.map(lambda v: parse_code(v)[0] is not None).mean() >= 0.8


def _valid_range(col):
    for pat, rng in config.VALID_RANGES.items():
        if re.search(pat, col):
            return rng
    return None


def _ordinal(labels, col):
    txt = " ".join(labels)
    return any(re.search(p, txt, flags=re.I) for p in config.ORDINAL_HINTS)


def _filter_mask(df, pop, key):
    cond = config.CONDITIONAL_QUESTIONS.get(pop, {}).get(key)
    if not cond:
        return pd.Series(True, index=df.index), None
    parent, codes, desc = cond
    if parent not in df.columns:
        Log.issue(pop, key, "Filtro no aplicable", f"La columna filtro '{parent}' no existe; "
                  "se analiza sin filtro", None, "Alta")
        return pd.Series(True, index=df.index), None
    if codes is None:
        mask = df[parent].notna()
    else:
        mask = df[parent].map(lambda v: bool(set(parse_code(v)[0] or []) & set(codes)))
    return mask, dict(parent=parent, codes=codes, desc=desc)


def summarize_numeric(values):
    s = pd.Series(values, dtype=float).dropna()
    if s.empty:
        return None
    return {
        "Válidos": int(len(s)), "Promedio": float(s.mean()), "Mediana": float(s.median()),
        "Mínimo": float(s.min()), "Máximo": float(s.max()),
        "Desv. estándar": float(s.std(ddof=1)) if len(s) > 1 else 0.0,
        "P25": float(s.quantile(.25)), "P75": float(s.quantile(.75)), "Suma": float(s.sum()),
    }


# ─────────────────────────────────────────────────────────────────────────────
# Constructores por tipo
# ─────────────────────────────────────────────────────────────────────────────
def _base(pop, key, cols, df, info, mask, cond):
    letters = [col_letter(list(info["columns"]).index(c)) for c in cols]
    num = question_number(key)
    answered_any = df[cols].notna().any(axis=1)
    v = dict(population=pop, key=key, cols=cols, letters=letters, number=num,
             title=strip_number(key), sheet=info["sheet"], file=info["file"],
             n_records=len(df), universe_n=int(mask.sum()),
             n_answered=int((answered_any & mask).sum()),
             n_out_filter=int((answered_any & ~mask).sum()),
             filter=cond, notes=[], nsnr_n=0)
    v["n_missing"] = v["universe_n"] - v["n_answered"]
    if cond and v["n_out_filter"]:
        Log.issue(pop, key, "Respuesta fuera del salto (filtro)",
                  f"{v['n_out_filter']} registro(s) respondieron sin cumplir la condición "
                  f"'{cond['parent']}' ∈ {cond['codes'] or 'cualquier respuesta'}. Se excluyen del "
                  f"universo de esta pregunta (no se borran del Excel).", v["n_out_filter"], "Media")
    return v


def analyze_categorical(df, pop, col, info, mask, cond):
    v = _base(pop, col, [col], df, info, mask, cond)
    s = df.loc[mask, col].dropna()
    parsed = s.map(parse_code)
    # mapa código → etiqueta a partir de respuestas simples
    code_label = {}
    for codes, label in parsed:
        if codes and len(codes) == 1 and label:
            code_label.setdefault(codes[0], label)
    is_combo = parsed.map(lambda t: bool(t[0]) and len(t[0]) > 1)
    n_combo = int(is_combo.sum())
    multi = col in config.MULTI_RESPONSE_FORCE or (
        len(s) and n_combo / len(s) >= config.MULTI_RESPONSE_THRESHOLD)

    def lab(code):
        if code not in code_label:
            Log.issue(pop, col, "Código sin etiqueta", f"El código '{code}' aparece solo dentro de "
                      "respuestas combinadas y no tiene etiqueta en la columna", None, "Baja")
            code_label[code] = f"Código {code}"
        return code_label[code]

    rows = []
    if multi:
        v["kind"] = "multiple"
        counts = {}
        for codes, label in parsed:
            for c in (codes or [label]):
                counts[c] = counts.get(c, 0) + 1
        for c, n in counts.items():
            label = lab(c) if re.fullmatch(r"\d+", str(c)) else c
            rows.append(dict(Respuesta=label, Código=c, Frecuencia=n, Original=f"{c}. {label}",
                             NSNR=is_nsnr(c, label)))
        Log.transform(pop, col, "Respuesta múltiple",
                      f"{n_combo} de {len(s)} respuestas ({n_combo/len(s):.1%}) combinan varias opciones "
                      f"(formato 'a,b. a,b'); la pregunta se analiza como de respuesta múltiple: "
                      f"cada opción se cuenta por separado y el % se calcula sobre {len(s)} "
                      f"respondientes (no suma 100%).", n_combo)
        v["n_mentions"] = int(sum(counts.values()))
    else:
        v["kind"] = "categorical"
        for value, n in s.value_counts().items():
            codes, label = parse_code(value)
            if codes and len(codes) > 1:
                label = "Combinación: " + " + ".join(lab(c) for c in codes)
                Log.issue(pop, col, "Respuesta combinada en pregunta de opción única",
                          f"'{value}' ({n} caso/s) marca varias opciones. Se conserva como categoría "
                          f"propia '{label}' (umbral de respuesta múltiple no alcanzado).", int(n))
            code = codes[0] if codes and len(codes) == 1 else (",".join(codes) if codes else None)
            rows.append(dict(Respuesta=label, Código=code, Frecuencia=int(n), Original=value,
                             NSNR=is_nsnr(code, label) or is_na(label)))
    tbl = pd.DataFrame(rows)
    n_valid = len(s)
    if tbl.empty:
        v["kind"] = "empty"
        return v
    tbl["Porcentaje válido"] = tbl["Frecuencia"] / n_valid * 100
    # Orden: ordinal → por código; nominal → frecuencia descendente; NS/NR al final
    labels = tbl["Respuesta"].astype(str).tolist()
    ordinal = _ordinal(labels, col) and tbl["Código"].notna().all()
    v["ordinal"] = bool(ordinal)

    def code_key(c):
        try:
            return float(str(c).split(",")[0]) + (0.5 if "," in str(c) else 0)
        except ValueError:
            return 1e9
    if ordinal:
        tbl["_o"] = tbl["Código"].map(code_key)
        tbl = tbl.sort_values(["NSNR", "_o"]).drop(columns="_o")
    else:
        tbl = tbl.sort_values(["NSNR", "Frecuencia"], ascending=[True, False], kind="stable")
    v["table"] = tbl.reset_index(drop=True)
    v["n_valid"] = n_valid
    v["nsnr_n"] = int(tbl.loc[tbl["NSNR"], "Frecuencia"].sum()) if not multi else \
        int(s.map(lambda x: is_nsnr((parse_code(x)[0] or [None])[0], parse_code(x)[1])).sum())
    v["n_categories"] = len(tbl)
    v["code_label"] = code_label
    return v


def analyze_numeric(df, pop, col, info, mask, cond):
    v = _base(pop, col, [col], df, info, mask, cond)
    v["kind"] = "numeric"
    s = df.loc[mask, col].dropna()
    nums, nsnr, invalid = [], 0, []
    for x in s:
        n = _to_number(x)
        if n is None:
            if isinstance(x, str) and (is_nsnr(None, x) or is_nsnr(parse_code(x)[0] and parse_code(x)[0][0], x)):
                nsnr += 1
            else:
                invalid.append(x)
        else:
            nums.append(n)
    if nsnr:
        Log.transform(pop, col, "No sabe / No responde en variable numérica",
                      f"{nsnr} respuesta(s) 'No sabe' se contabilizan aparte y no entran en el cálculo", nsnr)
    if invalid:
        Log.issue(pop, col, "Valor no numérico", f"Valores de texto en variable numérica, excluidos del "
                  f"cálculo: {invalid}", len(invalid))
    rng = _valid_range(col)
    out = []
    if rng:
        out = [n for n in nums if n < rng[0] or n > rng[1]]
        if out:
            Log.issue(pop, col, "Valor fuera de rango lógico",
                      f"Valores {sorted(out)} fuera del rango válido {rng[0]}–{rng[1]}; se excluyen del "
                      f"cálculo estadístico (se conservan en el Excel).", len(out), "Alta")
        nums = [n for n in nums if rng[0] <= n <= rng[1]]
    summ = summarize_numeric(nums)
    if summ and len(nums) >= 8 and not rng:
        q1, q3 = np.percentile(nums, [25, 75])
        iqr = q3 - q1
        hi = q3 + 3 * iqr
        outl = sorted(n for n in nums if n > hi and iqr > 0)
        if outl:
            Log.issue(pop, col, "Valor atípico extremo (se conserva)",
                      f"Valores superiores a Q3+3·RIC ({hi:,.0f}): {outl}. Se incluyen en el cálculo; "
                      f"la mediana es más representativa que el promedio.", len(outl), "Media")
            v["outliers"] = outl
    v.update(summary=summ, values=nums, nsnr_n=nsnr, n_invalid=len(invalid), n_out_range=len(out),
             excluded_out_range=sorted(out), excluded_invalid=invalid,
             n_valid=len(nums), integer=all(float(n).is_integer() for n in nums))
    if not summ:
        v["kind"] = "empty"
    return v


def analyze_group(df, pop, prefix, cols, info, mask, cond):
    v = _base(pop, prefix, cols, df, info, mask, cond)
    count_group = prefix in config.COUNT_GROUPS
    v["kind"] = "count_group" if count_group else "numeric_group"
    rows, all_vals = [], {}
    base_n = v["n_answered"]
    for c in cols:
        item = c.split(config.GROUP_SEPARATOR, 1)[1].strip()
        s = df.loc[mask, c].dropna()
        nums, invalid = [], []
        for x in s:
            n = _to_number(x)
            (nums if n is not None else invalid).append(n if n is not None else x)
        if invalid:
            Log.issue(pop, c, "Valor no numérico", f"Texto en subcolumna numérica: {invalid}; "
                      "no entra en el cálculo", len(invalid), "Baja")
        summ = summarize_numeric(nums) or {}
        if count_group:
            pos = [n for n in nums if n > 0]
            rows.append({"Respuesta": item, "Frecuencia": len(pos),
                         "Porcentaje válido": (len(pos) / base_n * 100) if base_n else 0,
                         "Total personas": int(sum(pos)), "Registros con valor": len(nums),
                         "Columna": c})
        else:
            rows.append({"Respuesta": item, "Registros": len(nums),
                         "Porcentaje": (len(nums) / base_n * 100) if base_n else 0,
                         **{k: summ.get(k) for k in ["Promedio", "Mediana", "Mínimo", "Máximo",
                                                      "Desv. estándar", "P25", "P75"]},
                         "Ceros": sum(1 for n in nums if n == 0), "Columna": c})
            if nums and len(nums) >= 8:
                q1, q3 = np.percentile(nums, [25, 75])
                hi = q3 + 3 * (q3 - q1)
                outl = sorted(n for n in nums if n > hi and q3 > q1)
                if outl:
                    Log.issue(pop, c, "Valor atípico extremo (se conserva)",
                              f"Montos superiores a Q3+3·RIC ({hi:,.0f}): {[int(o) for o in outl]}", len(outl))
        all_vals[item] = nums
    tbl = pd.DataFrame(rows)
    sort_col = "Frecuencia" if count_group else "Registros"
    v["table"] = tbl.sort_values(sort_col, ascending=False, kind="stable").reset_index(drop=True)
    v["n_valid"] = base_n
    v["values"] = all_vals
    if not count_group:
        zeros = int(tbl["Ceros"].sum())
        if zeros:
            Log.transform(pop, prefix, "Montos iguales a cero",
                          f"{zeros} montos registrados como 0 se consideran respuesta válida (gasto nulo "
                          "declarado); las celdas vacías se interpretan como rubro no reportado.", zeros)
    return v


def analyze_empty(df, pop, col, info, mask, cond):
    v = _base(pop, col, [col], df, info, mask, cond)
    v.update(kind="empty", n_valid=0)
    Log.issue(pop, col, "Pregunta sin respuestas", "La columna no contiene ninguna respuesta", 0, "Baja")
    return v


# ─────────────────────────────────────────────────────────────────────────────
def analyze_population(df, info):
    pop = info["population"]
    variables, seen_groups = [], set()
    for col in df.columns:
        if _is_meta(col):
            continue
        if config.GROUP_SEPARATOR in col:
            prefix = col.split(config.GROUP_SEPARATOR, 1)[0].strip()
            if prefix in seen_groups:
                continue
            seen_groups.add(prefix)
            cols = [c for c in df.columns if c.startswith(prefix + config.GROUP_SEPARATOR)]
            mask, cond = _filter_mask(df, pop, prefix)
            variables.append(analyze_group(df, pop, prefix, cols, info, mask, cond))
            continue
        mask, cond = _filter_mask(df, pop, col)
        s = df[col].dropna()
        if s.empty:
            variables.append(analyze_empty(df, pop, col, info, mask, cond))
        elif _numeric_share(s) >= 0.85 and not _is_coded(s):
            variables.append(analyze_numeric(df, pop, col, info, mask, cond))
        else:
            variables.append(analyze_categorical(df, pop, col, info, mask, cond))
    for i, v in enumerate(variables):
        v["order"] = i + 1
    return variables


def cross_checks(df, pop):
    """Controles de coherencia entre preguntas relacionadas (solo se reportan)."""
    if pop == "hogares":
        a, b = "1. ¿Quién es el jefe del hogar?", "2. Género del jefe de hogar"
        if a in df.columns and b in df.columns:
            j = df[a].map(lambda x: (parse_code(x)[0] or [None])[0])
            g = df[b].map(lambda x: (parse_code(x)[0] or [None])[0])
            n1 = int(((j == "1") & (g == "2")).sum())
            n2 = int(((j == "2") & (g == "1")).sum())
            if n1 or n2:
                Log.issue(pop, f"{a} / {b}", "Incoherencia entre preguntas",
                          f"{n1} registro(s) con jefe 'Padre' y género 'Femenino'; {n2} con jefe 'Madre' "
                          "y género 'Masculino'. Se conservan tal como fueron registrados.", n1 + n2)
        a = "4. ¿Residen personas con discapacidad?"
        cols = [c for c in df.columns if c.startswith("5. ")]
        if a in df.columns and cols:
            yes = df[a].map(lambda x: (parse_code(x)[0] or [None])[0] == "1")
            nodet = int((yes & df[cols].isna().all(axis=1)).sum())
            if nodet:
                Log.issue(pop, "5. Cantidad de personas por discapacidad", "Detalle faltante",
                          f"{nodet} hogar(es) declararon personas con discapacidad sin detallar el tipo", nodet, "Baja")
