"""Excel auditable de resultados (resultados_estadisticos.xlsx)."""
import pandas as pd

import config
from src.utils import Log


def _freq_rows(variables):
    rows = []
    for v in variables:
        common = dict(Hoja=v["sheet"], Columna_Excel=", ".join(v["letters"]),
                      Pregunta=f"{v['number']}. {v['title']}", Tipo=v["kind"],
                      Universo=v["universe_n"], Respuestas_válidas=v.get("n_valid"),
                      Sin_respuesta=v["n_missing"], Fuera_de_salto=v.get("n_out_filter", 0),
                      Filtro=(v["filter"]["desc"] if v.get("filter") else ""), Gráfico=v.get("chart_id", ""))
        if v["kind"] in ("categorical", "multiple"):
            for _, r in v["table"].iterrows():
                rows.append({**common, "Respuesta": r["Respuesta"], "Valor_original": r["Original"],
                             "Frecuencia": int(r["Frecuencia"]),
                             "Porcentaje_válido": round(float(r["Porcentaje válido"]), 2),
                             "NS/NR": "Sí" if r["NSNR"] else ""})
        elif v["kind"] == "count_group":
            for _, r in v["table"].iterrows():
                rows.append({**common, "Respuesta": r["Respuesta"], "Valor_original": r["Columna"],
                             "Frecuencia": int(r["Frecuencia"]),
                             "Porcentaje_válido": round(float(r["Porcentaje válido"]), 2),
                             "Total_personas": int(r["Total personas"])})
        elif v["kind"] == "numeric" and v.get("distribution"):
            for lab, c, p in v["distribution"]:
                rows.append({**common, "Respuesta": f"Intervalo {lab}", "Frecuencia": c,
                             "Porcentaje_válido": round(p, 2)})
        elif v["kind"] == "empty":
            rows.append({**common, "Respuesta": "(sin respuestas)", "Frecuencia": 0})
    return pd.DataFrame(rows)


def _num_rows(variables):
    rows = []
    for v in variables:
        base = dict(Hoja=v["sheet"], Pregunta=f"{v['number']}. {v['title']}", Universo=v["universe_n"],
                    Filtro=(v["filter"]["desc"] if v.get("filter") else ""))
        if v["kind"] == "numeric" and v.get("summary"):
            s = v["summary"]
            rows.append({**base, "Columna_Excel": v["letters"][0], "Rubro": "",
                         **{k: round(val, 2) for k, val in s.items()},
                         "NS/NR": v["nsnr_n"], "No_numéricos": v["n_invalid"],
                         "Fuera_de_rango_excluidos": ", ".join(map(str, v["excluded_out_range"])),
                         "Atípicos_conservados": ", ".join(map(str, v.get("outliers", [])))})
        elif v["kind"] == "numeric_group":
            for _, r in v["table"].iterrows():
                letter = v["letters"][v["cols"].index(r["Columna"])]
                rows.append({**base, "Columna_Excel": letter, "Rubro": r["Respuesta"],
                             "Válidos": r["Registros"],
                             **{k: (round(r[k], 2) if pd.notna(r[k]) else None)
                                for k in ["Promedio", "Mediana", "Mínimo", "Máximo", "Desv. estándar", "P25", "P75"]},
                             "Ceros": r["Ceros"]})
    return pd.DataFrame(rows)


def export(populations, checks, findings, path):
    with pd.ExcelWriter(path, engine="xlsxwriter") as xw:
        wb = xw.book
        hdr = wb.add_format({"bold": True, "bg_color": config.COLORS["primary"], "font_color": "white",
                             "border": 1, "text_wrap": True, "valign": "vcenter"})
        res = []
        for pop, (vars_, info) in populations.items():
            kinds = pd.Series([v["kind"] for v in vars_]).value_counts().to_dict()
            res.append({"Población": pop.capitalize(), "Archivo": info["file"], "Hoja": info["sheet"],
                        "Registros": info["n_rows"], "Columnas": info["n_cols"],
                        "Variables analizadas": len(vars_),
                        "Categóricas": kinds.get("categorical", 0), "Respuesta múltiple": kinds.get("multiple", 0),
                        "Numéricas": kinds.get("numeric", 0),
                        "Grupos numéricos": kinds.get("numeric_group", 0) + kinds.get("count_group", 0),
                        "Sin respuestas": kinds.get("empty", 0),
                        "Condicionadas": sum(1 for v in vars_ if v.get("filter"))})
        sheets = [("Resumen", pd.DataFrame(res))]
        for pop, label in [("hogares", "Hogares"), ("comercios", "Comercios")]:
            if pop in populations:
                sheets.append((f"{label}_Frecuencias", _freq_rows(populations[pop][0])))
                sheets.append((f"{label}_Numericas", _num_rows(populations[pop][0])))
        sheets.append(("Validaciones", pd.DataFrame(checks)))
        sheets.append(("Inconsistencias", pd.DataFrame(Log.issues or [{"Detalle": "Ninguna"}])))
        sheets.append(("Transformaciones", pd.DataFrame(Log.transformations)))
        sheets.append(("Hallazgos", pd.DataFrame(findings)))
        for name, df in sheets:
            df.to_excel(xw, sheet_name=name, index=False)
            ws = xw.sheets[name]
            for j, c in enumerate(df.columns):
                ws.write(0, j, c, hdr)
                width = min(60, max(10, int(df[c].astype(str).str.len().quantile(.9)) + 2 if len(df) else 12, len(str(c)) + 2))
                ws.set_column(j, j, width)
            ws.freeze_panes(1, 0)
            if len(df):
                ws.autofilter(0, 0, len(df), len(df.columns) - 1)
