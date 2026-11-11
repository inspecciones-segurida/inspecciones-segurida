"""Interpretaciones descriptivas automáticas (español institucional).

Reglas: solo se describen hechos que se derivan directamente de la tabla de la
variable (categoría predominante, segunda categoría, minoritarias, universo,
casos sin respuesta). No se emiten juicios causales ni valorativos.
"""
import re

import config
from src.utils import fmt_pct, fmt_num, parse_code


def _noun(v, plural=True):
    return ("hogares" if plural else "hogar") if v["population"] == "hogares" else \
        ("comercios" if plural else "comercio")


def _q(v):
    """Referencia a la pregunta: «la pregunta «¿...?»» o «la variable «...»»."""
    t = v["title"].strip()
    if t.startswith("¿"):
        return f"la pregunta «{t}»"
    return f"la variable «{t}»"


def _lbl(x):
    return f"«{x}»"


def _concentration(p):
    if p >= 99.95:
        return "la totalidad"
    if p >= 90:
        return "prácticamente la totalidad"
    if p >= 75:
        return "una amplia mayoría"
    if p > 50:
        return "la mayoría"
    if abs(p - 50) < 0.05:
        return "la mitad"
    return None


def _join(items):
    items = list(items)
    if len(items) <= 1:
        return "".join(items)
    return ", ".join(items[:-1]) + " y " + items[-1]


def _universe_sentence(v):
    f = v.get("filter")
    out = []
    if f:
        out.append(f"Esta pregunta se aplicó exclusivamente a {f['desc']} ({v['universe_n']} {_noun(v)}), "
                   f"por lo que los porcentajes se calculan sobre sus {v['n_valid']} respuestas válidas.")
        if v.get("n_out_filter"):
            out.append(f"Otros {v['n_out_filter']} registro(s) respondieron sin cumplir la condición del salto "
                       "y no se consideran (ver Anexo II).")
    if v.get("n_missing"):
        out.append(f"No se registró respuesta en {v['n_missing']} caso(s)"
                   + (" del subgrupo." if f else "."))
    return " ".join(out)


OPENERS = [
    "Respecto a {q}, la respuesta predominante fue {c}, con {p} de los {n} {noun} con respuesta válida ({f} casos).",
    "En relación con {q}, la categoría más frecuente correspondió a {c}, que concentró {p} de las respuestas ({f} casos).",
    "Los resultados muestran que, en cuanto a {q}, {c} fue la opción más señalada, con {p} ({f} de {n} respuestas válidas).",
    "Al analizar {q}, se observa que {c} reunió {p} de las respuestas válidas ({f} casos).",
    "En lo que concierne a {q}, la respuesta que obtuvo mayor proporción fue {c}, con {p} ({f} casos).",
]
SECONDS = [
    " En segundo lugar se ubicó {c}, con {p} ({f} casos).",
    " Le siguió {c}, con {p} ({f} casos).",
    " A continuación se encuentra {c}, que representó {p} ({f} casos).",
]
MAJORITY = [
    " Es decir, {adj} de los {noun} que respondieron se ubicó en esta categoría.",
    " Esta proporción representa {adj} de las respuestas válidas.",
]


def _rating_sentence(v, tbl):
    for sc in config.RATING_SCALES.values():
        if re.search(sc["pattern"], v["key"]) and v.get("ordinal"):
            codes = tbl["Código"].astype(str)
            pos = tbl.loc[codes.isin(sc["pos"]), "Porcentaje válido"].sum()
            neg = tbl.loc[codes.isin(sc["neg"]), "Porcentaje válido"].sum()
            return (f" En conjunto, {fmt_pct(pos)} de los {_noun(v)} se declaró {sc['pos_label']}"
                    if "satisf" in sc["pos_label"] else
                    f" En conjunto, {fmt_pct(pos)} calificó el servicio como {sc['pos_label']}") + \
                f", frente a {fmt_pct(neg)} que indicó {sc['neg_label']}.", pos, neg
    return "", None, None


def interpret_categorical(v):
    tbl = v["table"]
    i = v["order"]
    n = v["n_valid"]
    noun = _noun(v)
    multi = v["kind"] == "multiple"
    ranked = tbl.sort_values("Frecuencia", ascending=False, kind="stable")
    real = ranked[~ranked["NSNR"]]
    top = ranked.iloc[0]
    q = _q(v)
    txt = ""
    if multi:
        txt = (f"Se trata de una pregunta de respuesta múltiple: cada {_noun(v, False)} pudo señalar más "
               f"de una opción, por lo que los porcentajes se calculan sobre los {n} {noun} que "
               f"respondieron y su suma supera el 100% ({v.get('n_mentions', 0)} menciones en total). ")
    if len(ranked) == 1:
        txt += (f"Respecto a {q}, la totalidad de los {n} {noun} con respuesta válida "
                f"indicó {_lbl(top['Respuesta'])}.")
    else:
        second = ranked.iloc[1]
        if top["Frecuencia"] == second["Frecuencia"]:
            txt += (f"En relación con {q}, {_lbl(top['Respuesta'])} y {_lbl(second['Respuesta'])} "
                    f"compartieron la mayor frecuencia, con {fmt_pct(top['Porcentaje válido'])} cada una "
                    f"({top['Frecuencia']} casos).")
            rest = ranked.iloc[2:]
        else:
            txt += OPENERS[i % len(OPENERS)].format(q=q, c=_lbl(top["Respuesta"]),
                                                   p=fmt_pct(top["Porcentaje válido"]),
                                                   n=n, noun=noun, f=top["Frecuencia"])
            adj = _concentration(top["Porcentaje válido"])
            if adj and not multi:
                txt += MAJORITY[i % len(MAJORITY)].format(adj=adj, noun=noun)
            elif adj and multi:
                txt += f" Esta opción fue mencionada por {adj} de los {noun} que respondieron."
            txt += SECONDS[i % len(SECONDS)].format(c=_lbl(second["Respuesta"]),
                                                   p=fmt_pct(second["Porcentaje válido"]),
                                                   f=second["Frecuencia"])
            rest = ranked.iloc[2:]
        rest_real = rest[~rest["NSNR"]]
        if len(rest_real):
            items = [f"{_lbl(r['Respuesta'])} ({fmt_pct(r['Porcentaje válido'])})" for _, r in rest_real.iterrows()]
            if len(items) > 6:
                txt += (f" En menor proporción se ubicaron {_join(items[:5])}; las restantes "
                        f"{len(items) - 5} categorías registraron, cada una, {fmt_pct(rest_real.iloc[5]['Porcentaje válido'])} o menos.")
            elif len(items) == 1:
                txt += f" En menor proporción se registró {items[0]}."
            else:
                txt += f" En menor proporción se ubicaron {_join(items)}."
    # NS/NR cuando no es la categoría principal ni la segunda
    ns = tbl[tbl["NSNR"]]
    shown = set(ranked.iloc[:2]["Respuesta"])
    for _, r in ns.iterrows():
        if r["Respuesta"] not in shown:
            txt += (f" Un {fmt_pct(r['Porcentaje válido'])} ({r['Frecuencia']} casos) respondió "
                    f"{_lbl(r['Respuesta'])}.")
    if len(real) and ranked.iloc[0]["NSNR"]:
        txt += (f" Cabe destacar que la respuesta más frecuente corresponde a {_lbl(top['Respuesta'])}, "
                f"y que entre quienes ofrecieron una respuesta concreta la más señalada fue "
                f"{_lbl(real.iloc[0]['Respuesta'])} ({fmt_pct(real.iloc[0]['Porcentaje válido'])}).")
    rs, _, _ = _rating_sentence(v, tbl)
    txt += rs
    combos = tbl[tbl["Respuesta"].astype(str).str.startswith("Combinación:")]
    if len(combos):
        txt += (f" Se registraron {int(combos['Frecuencia'].sum())} respuesta(s) que marcaron más de una "
                "opción en una pregunta de opción única; se presentan como categoría propia, sin reasignarlas.")
    u = _universe_sentence(v)
    return (txt + (" " + u if u else "")).strip()


def _unit(v):
    t = v["key"]
    if "RD$" in t or re.search(r"[Cc]osto|[Gg]asto|paga", t):
        return "RD$ ", ""
    if re.search(r"[Hh]oras", t):
        return "", " horas"
    if re.search(r"personas", t):
        return "", " personas"
    if re.search(r"empleados", t):
        return "", " empleados"
    return "", ""


def interpret_numeric(v):
    s = v["summary"]
    pre, suf = _unit(v)
    f = lambda x: f"{pre}{fmt_num(x)}{suf}"
    q = _q(v)
    txt = (f"Respecto a {q}, sobre {s['Válidos']} respuestas válidas se obtuvo un promedio de "
           f"{f(s['Promedio'])} y una mediana de {f(s['Mediana'])}; los valores reportados oscilaron entre "
           f"{f(s['Mínimo'])} y {f(s['Máximo'])}.")
    dist = v.get("distribution")
    if dist:
        top = max(dist, key=lambda t: t[1])
        txt += (f" El intervalo con mayor concentración fue {_lbl(top[0])}, con {fmt_pct(top[2])} de los casos.")
    if s["Mediana"] > 0 and s["Promedio"] > 1.3 * s["Mediana"]:
        txt += (" El promedio es sensiblemente superior a la mediana debido a valores elevados en un número "
                "reducido de casos, por lo que la mediana describe mejor el valor típico.")
    if v.get("n_out_range"):
        txt += (f" Se excluyeron del cálculo {v['n_out_range']} valor(es) fuera del rango lógico de la "
                f"variable ({', '.join(fmt_num(x) for x in v['excluded_out_range'])}), documentados en el "
                "control de calidad.")
    if v.get("nsnr_n"):
        txt += f" Además, {v['nsnr_n']} caso(s) indicaron no saber la respuesta."
    u = _universe_sentence(v)
    return (txt + (" " + u if u else "")).strip()


def interpret_count_group(v):
    tbl = v["table"]
    n = v["n_valid"]
    top = tbl.iloc[0]
    others = [f"{_lbl(r['Respuesta'].lower())} ({r['Frecuencia']} hogares, {fmt_pct(r['Porcentaje válido'])})"
              for _, r in tbl.iloc[1:].iterrows() if r["Frecuencia"] > 0]
    total = int(tbl["Total personas"].sum())
    txt = (f"Se trata de una pregunta de respuesta múltiple, ya que un mismo hogar puede reportar personas con "
           f"distintos tipos de discapacidad; los porcentajes se calculan sobre los {n} hogares que detallaron "
           f"esta información. El tipo de discapacidad más reportado fue {_lbl(top['Respuesta'].lower())}, presente en "
           f"{top['Frecuencia']} hogares ({fmt_pct(top['Porcentaje válido'])}).")
    if others:
        txt += f" Le siguieron {_join(others)}."
    txt += f" En total se contabilizaron {total} personas con discapacidad en estos hogares."
    u = _universe_sentence(v)
    return (txt + (" " + u if u else "")).strip()


def interpret_numeric_group(v):
    tbl = v["table"]
    n = v["n_valid"]
    most = tbl.sort_values("Registros", ascending=False).iloc[:3]
    hi = tbl.dropna(subset=["Mediana"]).sort_values("Mediana", ascending=False).iloc[:3]
    txt = (f"Cada {_noun(v, False)} podía reportar montos en varios rubros, por lo que los resultados se presentan "
           f"por rubro y no suman 100%. Sobre los {n} {_noun(v)} que reportaron al menos un gasto, los rubros "
           f"declarados con mayor frecuencia fueron "
           + _join(f"{_lbl(r['Respuesta'].lower())} ({r['Registros']} {_noun(v)}, {fmt_pct(r['Porcentaje'])})"
                   for _, r in most.iterrows()) + ". "
           f"En términos de monto, las medianas más altas correspondieron a "
           + _join(f"{_lbl(r['Respuesta'].lower())} (RD$ {fmt_num(r['Mediana'])})" for _, r in hi.iterrows())
           + ". Las medianas se calculan solo entre quienes reportaron el rubro.")
    elec = tbl[tbl["Respuesta"].str.contains("Electricidad", case=False)]
    if len(elec):
        e = elec.iloc[0]
        txt += (f" Para el rubro de electricidad, {e['Registros']} {_noun(v)} reportaron un gasto con una mediana de "
                f"RD$ {fmt_num(e['Mediana'])} y un promedio de RD$ {fmt_num(e['Promedio'])}.")
    u = _universe_sentence(v)
    return (txt + (" " + u if u else "")).strip()


def interpret_empty(v):
    f = v.get("filter")
    base = (f"aplicable a {f['desc']} ({v['universe_n']} {_noun(v)})" if f else
            f"aplicada a los {v['n_records']} {_noun(v)}")
    return (f"No se registraron respuestas válidas para esta pregunta, {base}. Por esta razón no se "
            "presenta gráfico ni tabla de frecuencias.")


def interpret(v):
    return {"categorical": interpret_categorical, "multiple": interpret_categorical,
            "numeric": interpret_numeric, "count_group": interpret_count_group,
            "numeric_group": interpret_numeric_group}.get(v["kind"], interpret_empty)(v)
