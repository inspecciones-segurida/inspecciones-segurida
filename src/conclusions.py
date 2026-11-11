"""Conclusiones generales y detección de resultados importantes.

Todas las frases se construyen a partir de las tablas ya calculadas; no se
introduce ningún valor externo.
"""
import re

import config
from src.utils import fmt_pct, fmt_num
from src.interpreter import _rating_sentence, _unit, _noun

THEMES = [
    ("Servicio eléctrico y continuidad", r"Condición del servicio|[Hh]oras de energía|horas/calidad|Calidad del servicio|dormir"),
    ("Medición y consumo", r"medidor|[Mm]edición|Consumo|KWH"),
    ("Facturación y pago", r"[Ff]actura|[Pp]aga|prioritario|estafeta"),
    ("Satisfacción y atención", r"Atención|Satisfacción|reclamaciones|Gestión Social"),
    ("Alumbrado público", r"[Aa]lumbrado"),
    ("Vulnerabilidad social", r"discapacidad|subsidio|Bono Luz|ingreso|jefe|Género|Gastos"),
    ("Fuentes alternativas y pérdidas", r"inversor|planta|[Ff]uente principal|Costo promedio|voltaje|perdido"),
]


def theme_of(v):
    for name, pat in THEMES:
        if re.search(pat, v["key"]):
            return name
    return "Caracterización general"


def _top(v):
    t = v["table"].sort_values("Frecuencia", ascending=False, kind="stable")
    real = t[~t["NSNR"]]
    return t.iloc[0], (real.iloc[0] if len(real) else None)


def conclusion_line(v):
    """Una frase por variable clave, al estilo '10. Condición del servicio eléctrico: ...'."""
    k = v["kind"]
    nv = v["n_valid"]
    base = (f"{nv} {_noun(v)} del subgrupo" if v.get("filter") else f"{nv} respuestas válidas")
    if k in ("categorical", "multiple"):
        top, real = _top(v)
        if top["NSNR"] and real is not None:
            s = (f"la respuesta más frecuente fue «{top['Respuesta']}» ({fmt_pct(top['Porcentaje válido'])}); "
                 f"entre las respuestas concretas predominó «{real['Respuesta']}» ({fmt_pct(real['Porcentaje válido'])})")
        else:
            s = (f"la respuesta más frecuente fue «{top['Respuesta']}», con {fmt_pct(top['Porcentaje válido'])}")
        rs, pos, neg = _rating_sentence(v, v["table"])
        if pos is not None:
            s += f"; {fmt_pct(pos)} se ubicó en valoraciones positivas y {fmt_pct(neg)} en negativas"
        if k == "multiple":
            s += " (respuesta múltiple)"
        return f"{s}, sobre {base}."
    if k == "numeric":
        su = v["summary"]
        pre, suf = _unit(v)
        if su["Mediana"] > 0 and su["Promedio"] > 1.3 * su["Mediana"]:
            return (f"mediana de {pre}{fmt_num(su['Mediana'])}{suf}, sobre {su['Válidos']} respuestas válidas; el "
                    f"promedio ({pre}{fmt_num(su['Promedio'])}{suf}) está influido por un número reducido de valores "
                    "elevados.")
        return (f"promedio de {pre}{fmt_num(su['Promedio'])}{suf} y mediana de {pre}{fmt_num(su['Mediana'])}{suf}, "
                f"sobre {su['Válidos']} respuestas válidas.")
    if k == "count_group":
        t = v["table"].iloc[0]
        return (f"el tipo más reportado fue «{t['Respuesta']}» ({t['Frecuencia']} hogares, "
                f"{fmt_pct(t['Porcentaje válido'])} de los {nv} hogares que detallaron el tipo).")
    if k == "numeric_group":
        t = v["table"].sort_values("Registros", ascending=False).iloc[0]
        e = v["table"][v["table"]["Respuesta"].str.contains("Electricidad", case=False)]
        s = (f"el rubro reportado con mayor frecuencia fue «{t['Respuesta']}» (mediana RD$ {fmt_num(t['Mediana'])})")
        if len(e):
            s += f"; el gasto en electricidad presentó una mediana de RD$ {fmt_num(e.iloc[0]['Mediana'])}"
        return s + "."
    return None


def build_conclusions(variables, pop):
    keys = config.CONCLUSION_KEYS.get(pop, [])
    by_num = {v["number"]: v for v in variables}
    lines = []
    for k in keys:
        v = by_num.get(k)
        if not v or v["kind"] == "empty" or not v.get("n_valid"):
            continue
        txt = conclusion_line(v)
        if txt:
            lines.append(dict(number=v["number"], title=v["title"], text=txt, theme=theme_of(v)))
    order = [t for t, _ in THEMES] + ["Caracterización general"]
    order = ["Caracterización general"] + [t for t in order if t != "Caracterización general"]
    lines.sort(key=lambda c: order.index(c["theme"]))   # estable: conserva el orden de preguntas
    return lines


def key_findings(variables):
    """Hallazgos destacados: concentración alta, resultados bajos y NS/NR elevado."""
    out = []
    for v in variables:
        if v["kind"] not in ("categorical", "multiple") or not v.get("n_valid"):
            continue
        t = v["table"]
        top = t.sort_values("Frecuencia", ascending=False).iloc[0]
        rec = dict(Población=v["population"], Pregunta=f"{v['number']}. {v['title']}",
                   Tema=theme_of(v), n=v["n_valid"])
        if top["Porcentaje válido"] >= 75 and len(t) > 1:
            out.append({**rec, "Hallazgo": "Alta concentración",
                        "Detalle": f"«{top['Respuesta']}» concentra {fmt_pct(top['Porcentaje válido'])}"})
        ns = t[t["NSNR"]]["Porcentaje válido"].sum()
        if ns >= 25:
            out.append({**rec, "Hallazgo": "Desconocimiento elevado (NS/NR)",
                        "Detalle": f"{fmt_pct(ns)} respondió no saber / no responder"})
        if v["n_valid"] < 30:
            out.append({**rec, "Hallazgo": "Base reducida",
                        "Detalle": f"Solo {v['n_valid']} respuestas válidas: interpretar con cautela"})
        rs, pos, neg = _rating_sentence(v, t)
        if neg is not None and neg >= 20:
            out.append({**rec, "Hallazgo": "Valoración negativa relevante",
                        "Detalle": f"{fmt_pct(neg)} de valoraciones negativas"})
    return out
