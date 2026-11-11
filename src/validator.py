"""Control matemático y de consistencia previo a la publicación.

Las frecuencias se recalculan por una vía independiente (directamente desde el
Excel original, sin la capa de normalización) y se comparan con las tablas del
informe. También se verifica que todo porcentaje citado en una interpretación
exista en la tabla correspondiente.
"""
import re
from datetime import datetime

import numpy as np
import pandas as pd

import config
from src.utils import Log, parse_code, fmt_pct

CHECKS = []


def _rec(v, control, ok, detail=""):
    CHECKS.append(dict(Población=v["population"], Pregunta=f"{v['number']}. {v['title']}",
                       Columna=", ".join(v["letters"]), Control=control,
                       Resultado="OK" if ok else "ERROR", Detalle=detail))
    return ok


def _raw_series(info, col):
    s = info["raw"][col]
    return s.map(lambda x: re.sub(r"\s+", " ", x).strip() if isinstance(x, str) else x) \
            .replace("", np.nan)


def _raw_mask(info, v):
    f = v.get("filter")
    raw = info["raw"]
    if not f:
        return pd.Series(True, index=raw.index)
    p = _raw_series(info, f["parent"])
    if f["codes"] is None:
        return p.notna()
    return p.map(lambda x: bool(set(parse_code(x)[0] or []) & set(f["codes"])))


def check_variable(v, info, interpretation):
    k = v["kind"]
    _rec(v, "Universo = respondidos + sin respuesta",
         v["universe_n"] == v["n_answered"] + v["n_missing"],
         f"{v['universe_n']} = {v['n_answered']} + {v['n_missing']}")
    if k in ("categorical", "multiple"):
        t = v["table"]
        mask = _raw_mask(info, v)
        raw = _raw_series(info, v["cols"][0])[mask].dropna()
        if k == "categorical":
            _rec(v, "Σ frecuencias = respuestas válidas", int(t["Frecuencia"].sum()) == v["n_valid"],
                 f"{int(t['Frecuencia'].sum())} vs {v['n_valid']}")
            sp = t["Porcentaje válido"].round(1).sum()
            _rec(v, "Σ porcentajes ≈ 100%", abs(sp - 100) <= 0.5, f"{sp:.1f}%")
            # recuento independiente (insensible a mayúsculas, como la normalización documentada)
            rl = raw.astype(str).str.lower()
            bad = []
            for _, r in t.iterrows():
                n_raw = int((rl == str(r["Original"]).lower()).sum())
                for old, new in config.RECODES.get(v["population"], {}).get(v["key"], {}).items():
                    if new == r["Original"]:
                        n_raw += int((raw == old).sum())
                if n_raw != r["Frecuencia"]:
                    bad.append(f"{r['Respuesta']}: tabla {r['Frecuencia']} / Excel {n_raw}")
            _rec(v, "Recuento independiente desde el Excel original", not bad, "; ".join(bad))
        else:
            _rec(v, "Respuesta múltiple: Σ frecuencias ≥ respondientes",
                 int(t["Frecuencia"].sum()) >= v["n_valid"], f"{int(t['Frecuencia'].sum())} ≥ {v['n_valid']}")
            _rec(v, "Respuesta múltiple: cada % ≤ 100%", (t["Porcentaje válido"] <= 100).all())
            codes = raw.map(lambda x: set(parse_code(x)[0] or []))
            bad = []
            for _, r in t.iterrows():
                n_raw = int(codes.map(lambda s: str(r["Código"]) in s).sum())
                if n_raw != r["Frecuencia"]:
                    bad.append(f"{r['Respuesta']}: {r['Frecuencia']} vs {n_raw}")
            _rec(v, "Recuento independiente desde el Excel original", not bad, "; ".join(bad))
        _rec(v, "Respuestas válidas = no vacías dentro del universo", len(raw) == v["n_valid"],
             f"{len(raw)} vs {v['n_valid']}")
        dup = t["Respuesta"].astype(str).str.lower().duplicated().any()
        _rec(v, "Sin categorías duplicadas", not dup)
        pcts = set(fmt_pct(p) for p in t["Porcentaje válido"])
    elif k == "numeric":
        s = v["summary"]
        ok = s["Mínimo"] <= s["Mediana"] <= s["Máximo"] and s["Mínimo"] <= s["Promedio"] <= s["Máximo"]
        _rec(v, "Mínimo ≤ mediana, promedio ≤ máximo", ok,
             f"min {s['Mínimo']}, med {s['Mediana']}, prom {s['Promedio']:.2f}, max {s['Máximo']}")
        tot = v["n_valid"] + v["nsnr_n"] + v["n_invalid"] + v["n_out_range"]
        _rec(v, "Válidos + NS/NR + no numéricos + fuera de rango = respondidos", tot == v["n_answered"],
             f"{tot} vs {v['n_answered']}")
        pcts = set(fmt_pct(p) for _, _, p in v.get("distribution", []))
    elif k == "count_group":
        t = v["table"]
        _rec(v, "Hogares por tipo ≤ hogares que detallaron", (t["Frecuencia"] <= v["n_valid"]).all())
        pcts = set(fmt_pct(p) for p in t["Porcentaje válido"])
    elif k == "numeric_group":
        t = v["table"].dropna(subset=["Mediana"])
        ok = ((t["Mínimo"] <= t["Mediana"]) & (t["Mediana"] <= t["Máximo"])).all()
        _rec(v, "Por rubro: mínimo ≤ mediana ≤ máximo", bool(ok))
        pcts = set(fmt_pct(p) for p in v["table"]["Porcentaje"])
    else:
        pcts = set()
    # porcentajes citados en la interpretación deben existir en la tabla
    if interpretation and k != "empty":
        cited = set(re.findall(r"\d+,\d%", interpretation))
        from src.interpreter import _rating_sentence
        extra = set()
        if k in ("categorical", "multiple"):
            _, pos, neg = _rating_sentence(v, v["table"])
            if pos is not None:
                extra = {fmt_pct(pos), fmt_pct(neg)}
            extra |= {fmt_pct(v["table"].loc[v["table"]["NSNR"], "Porcentaje válido"].sum())}
        missing = cited - pcts - extra
        _rec(v, "Porcentajes de la interpretación presentes en la tabla", not missing,
             ", ".join(sorted(missing)))


def check_all(populations, interpretations):
    CHECKS.clear()
    for pop, (vars_, info) in populations.items():
        for v in vars_:
            check_variable(v, info, interpretations.get((pop, v["key"])))
    return CHECKS


def write_report(populations, path, diag_info):
    errs = [c for c in CHECKS if c["Resultado"] != "OK"]
    L = []
    L += ["=" * 78, "INFORME DE VALIDACIÓN DE RESULTADOS", "=" * 78,
          f"Generado: {datetime.now():%Y-%m-%d %H:%M}", ""]
    L.append("1. FUENTES")
    for pop, (vars_, info) in populations.items():
        L.append(f"  - {pop.capitalize()}: archivo '{info['file']}', hoja '{info['sheet']}', "
                 f"{info['n_rows']} registros, {info['n_cols']} columnas, {len(vars_)} variables analizadas.")
    L += ["", "2. CONTROL MATEMÁTICO",
          f"  Controles ejecutados: {len(CHECKS)}  ·  Correctos: {len(CHECKS) - len(errs)}  ·  Errores: {len(errs)}"]
    for e in errs:
        L.append(f"  ✗ [{e['Población']}] {e['Pregunta']} – {e['Control']}: {e['Detalle']}")
    if not errs:
        L.append("  ✓ Todas las frecuencias, porcentajes, totales y denominadores son consistentes.")
    L += ["", "3. INCONSISTENCIAS DETECTADAS EN LOS DATOS (no corregidas; documentadas)"]
    for sev in ["Alta", "Media", "Baja"]:
        items = [i for i in Log.issues if i["Severidad"] == sev]
        if items:
            L.append(f"  Severidad {sev} ({len(items)}):")
            for i in items:
                L.append(f"   • [{i['Población']}] {i['Columna']} — {i['Tipo']}: {i['Detalle']}")
    L += ["", "4. TRANSFORMACIONES APLICADAS (sobre copia en memoria; los Excel originales no se modifican)"]
    for t in Log.transformations:
        n = f" [{t['Casos']} casos]" if t["Casos"] is not None else ""
        L.append(f"   • [{t['Población']}] {t['Columna']} — {t['Acción']}: {t['Detalle']}{n}")
    L += ["", "5. DETALLE DE CONTROLES POR VARIABLE"]
    for c in CHECKS:
        L.append(f"   [{c['Resultado']}] {c['Población']} · {c['Pregunta'][:60]} · {c['Control']}"
                 + (f" ({c['Detalle']})" if c["Detalle"] else ""))
    with open(path, "w", encoding="utf-8") as f:
        f.write("\n".join(L) + "\n")
    return errs
