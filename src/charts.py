"""Gráficos institucionales (matplotlib) con identidad visual única.

Barras horizontales de un solo tono azul; "No sabe / No responde" en gris.
Cada imagen incluye numeración (Gráfico H-n / C-n), título, etiquetas n (%) y fuente.
Los valores dibujados provienen directamente de la tabla de la variable, por lo que
gráfico y tabla siempre coinciden.
"""
import os
import re
import textwrap

import matplotlib
matplotlib.use("Agg")
import matplotlib.pyplot as plt
import matplotlib.ticker
from matplotlib import font_manager
import numpy as np

import config
from src.utils import fmt_pct, fmt_num

C = config.COLORS


def _setup_font():
    names = {f.name for f in font_manager.fontManager.ttflist}
    fam = config.CHART_FONT if config.CHART_FONT in names else "DejaVu Sans"
    plt.rcParams.update({
        "font.family": fam, "font.size": 10, "axes.edgecolor": C["grid"],
        "axes.labelcolor": C["text"], "xtick.color": C["muted"], "ytick.color": C["text"],
        "axes.spines.top": False, "axes.spines.right": False,
        "figure.dpi": 100, "savefig.dpi": config.CHART_DPI,
    })


_setup_font()

WIDTH_IN = 6.3   # ≈ 16 cm (ancho útil de la página)


def _slug(text, n=40):
    s = re.sub(r"[^\w]+", "_", text, flags=re.U).strip("_")
    return s[:n]


def _esc(text):
    """Evita que matplotlib interprete '$' como fórmula (p. ej. 'RD$')."""
    return str(text).replace("$", r"\$")


def _wrap(label, width=38):
    return _esc("\n".join(textwrap.wrap(str(label), width)) or str(label))


def _source(v):
    pop = "hogares" if v["population"] == "hogares" else "comercios"
    lot = config.LOT or ""
    base = f"n = {v['n_valid']:,}".replace(",", ".")
    return f"Fuente: Encuesta de {pop}{(', ' + lot) if lot else ''}. {base}."


def _hbar(labels, values, annotations, colors, chart_id, title, source, xlabel, path, xmax=None):
    n = len(labels)
    wrapped = [_wrap(l) for l in labels]
    lines = sum(max(1, w.count("\n") + 1) for w in wrapped)
    height = max(1.45, 0.25 * max(n, lines * 0.8) + 1.05)
    fig = plt.figure(figsize=(WIDTH_IN, height))
    top_pad = 0.36 / height
    bottom_pad = 0.46 / height
    ax = fig.add_axes([0.36, bottom_pad + 0.08 / height, 0.56, 1 - top_pad - bottom_pad - 0.1 / height])
    y = np.arange(n)
    bar_h = 0.66 if n > 2 else 0.55
    ax.barh(y, values, height=bar_h, color=colors, edgecolor="white", linewidth=0.8, zorder=3)
    ax.set_yticks(y)
    ax.set_yticklabels(wrapped, fontsize=9.5)
    ax.invert_yaxis()
    vmax = xmax or (max(values) if len(values) and max(values) > 0 else 1)
    ax.set_xlim(0, vmax * 1.22)
    ax.xaxis.grid(True, color=C["grid"], linewidth=0.6, zorder=0)
    ax.tick_params(axis="x", labelsize=8.5, length=0)
    ax.xaxis.set_major_formatter(matplotlib.ticker.FuncFormatter(lambda x, _: fmt_num(x)))
    ax.tick_params(axis="y", length=0, pad=6)
    ax.spines["left"].set_color(C["muted"])
    ax.spines["bottom"].set_visible(False)
    if xlabel:
        ax.set_xlabel(_esc(xlabel), fontsize=8.5, color=C["muted"])
    for yi, val, ann in zip(y, values, annotations):
        ax.text(val + vmax * 0.015, yi, _esc(ann), va="center", ha="left", fontsize=9, color=C["text"], zorder=4)
    title_txt = "\n".join(textwrap.wrap(title, 80))
    fig.text(0.0, 1.0, _esc(chart_id + ". " + title_txt), ha="left", va="top", fontsize=10.5,
             fontweight="bold", color=C["primary"])
    fig.text(0.0, 0.0, _esc(source), ha="left", va="bottom", fontsize=8, color=C["muted"], style="italic")
    fig.savefig(path, bbox_inches="tight", pad_inches=0.08, facecolor="white")
    plt.close(fig)
    return path


def chart_categorical(v, chart_id):
    tbl = v["table"]
    labels = tbl["Respuesta"].tolist()
    pct = tbl["Porcentaje válido"].tolist()
    freq = tbl["Frecuencia"].tolist()
    colors = [C["nsnr"] if ns else C["primary"] for ns in tbl["NSNR"]]
    ann = [f"{fmt_pct(p)} ({f})" for p, f in zip(pct, freq)]
    xlabel = ("% de respondientes (respuesta múltiple)" if v["kind"] == "multiple"
              else "Porcentaje válido (%)")
    path = os.path.join(config.CHARTS_DIR, f"{chart_id.replace(' ', '_')}_{_slug(v['title'])}.png")
    return _hbar(labels, pct, ann, colors, chart_id, v["title"],
                 _source(v), xlabel, path, xmax=max(pct))


def chart_count_group(v, chart_id):
    tbl = v["table"]
    path = os.path.join(config.CHARTS_DIR, f"{chart_id.replace(' ', '_')}_{_slug(v['title'])}.png")
    ann = [f"{fmt_pct(p)} ({f})" for p, f in zip(tbl["Porcentaje válido"], tbl["Frecuencia"])]
    return _hbar(tbl["Respuesta"].tolist(), tbl["Porcentaje válido"].tolist(), ann,
                 [C["primary"]] * len(tbl), chart_id, v["title"],
                 _source(v), "% de hogares con personas con discapacidad (respuesta múltiple)", path)


def chart_numeric_group(v, chart_id):
    tbl = v["table"].dropna(subset=["Mediana"])
    tbl = tbl.sort_values("Mediana", ascending=False)
    path = os.path.join(config.CHARTS_DIR, f"{chart_id.replace(' ', '_')}_{_slug(v['title'])}.png")
    ann = [f"RD$ {fmt_num(m)}  (n={r})" for m, r in zip(tbl["Mediana"], tbl["Registros"])]
    return _hbar(tbl["Respuesta"].tolist(), tbl["Mediana"].tolist(), ann,
                 [C["primary"]] * len(tbl), chart_id, f"{v['title']} – gasto mediano mensual",
                 _source(v), "Mediana del monto reportado (RD$)", path)


def numeric_bins(values, integer):
    """Distribución de una variable numérica: valores individuales si son pocos
    enteros; si no, intervalos 'redondos'."""
    vals = np.array(values, dtype=float)
    uniq = np.unique(vals)
    if integer and len(uniq) <= 10:
        labels = [fmt_num(u) for u in uniq]
        counts = [int((vals == u).sum()) for u in uniq]
        return labels, counts
    lo, hi = vals.min(), vals.max()
    # cortes por cuantiles redondeados a cifras "limpias"
    qs = np.unique(np.quantile(vals, [0, .2, .4, .6, .8, 1.0]))

    def nice(x):
        if x <= 0:
            return 0
        mag = 10 ** np.floor(np.log10(x))
        for m in (1, 2, 2.5, 5, 10):
            if x <= m * mag:
                return m * mag
        return 10 * mag
    edges = sorted({lo} | {nice(q) for q in qs[1:-1]} | {hi})
    edges = [e for i, e in enumerate(edges) if i == 0 or e > edges[i - 1]]
    labels, counts = [], []
    for i in range(len(edges) - 1):
        a, b = edges[i], edges[i + 1]
        if i == 0:
            m = (vals >= a) & (vals <= b)
            lab = f"{fmt_num(a)} a {fmt_num(b)}"
        elif i == len(edges) - 2:
            m = vals > a
            lab = f"Más de {fmt_num(a)}"
        else:
            m = (vals > a) & (vals <= b)
            lab = f"Más de {fmt_num(a)} a {fmt_num(b)}"
        labels.append(lab)
        counts.append(int(m.sum()))
    return labels, counts


def chart_numeric(v, chart_id):
    labels, counts = numeric_bins(v["values"], v.get("integer", False))
    n = sum(counts)
    pct = [c / n * 100 for c in counts]
    path = os.path.join(config.CHARTS_DIR, f"{chart_id.replace(' ', '_')}_{_slug(v['title'])}.png")
    ann = [f"{fmt_pct(p)} ({c})" for p, c in zip(pct, counts)]
    v["distribution"] = list(zip(labels, counts, pct))
    return _hbar(labels, pct, ann, [C["primary"]] * len(labels), chart_id,
                 v["title"], _source(v), "Porcentaje de respuestas válidas (%)", path)


def draw(v, chart_id):
    os.makedirs(config.CHARTS_DIR, exist_ok=True)
    k = v["kind"]
    if k in ("categorical", "multiple"):
        return chart_categorical(v, chart_id)
    if k == "numeric":
        return chart_numeric(v, chart_id)
    if k == "count_group":
        return chart_count_group(v, chart_id)
    if k == "numeric_group":
        return chart_numeric_group(v, chart_id)
    return None
