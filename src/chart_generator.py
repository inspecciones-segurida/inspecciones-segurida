"""Genera gráficos profesionales para cada variable."""
import os
import textwrap
import matplotlib
matplotlib.use('Agg')
import matplotlib.pyplot as plt
import matplotlib.patches as mpatches
import numpy as np
import sys
sys.path.insert(0, os.path.dirname(os.path.dirname(os.path.abspath(__file__))))
import config

plt.rcParams.update({
    'font.family': 'DejaVu Sans',
    'font.size': 8,
    'axes.spines.top': False,
    'axes.spines.right': False,
    'axes.spines.left': False,
    'axes.grid': True,
    'axes.grid.axis': 'x',
    'grid.color': '#E8E8E8',
    'grid.linewidth': 0.5,
    'figure.facecolor': 'white',
    'axes.facecolor': 'white',
})

# Colores institucionales — azul oscuro principal
BAR_COLOR_MAIN = config.COLOR_PRIMARY      # #1F4E79
BAR_COLORS = [
    "#1F4E79", "#2E86C1", "#5DADE2", "#85C1E9",
    "#AED6F1", "#154360", "#1A5276", "#21618C",
]

def _wrap(label, width=28):
    return '\n'.join(textwrap.wrap(str(label), width))

def _clean_label(label):
    import re
    return re.sub(r'^\d+[\.\)]\s*', '', str(label)).strip()

def _chart_path(chart_id):
    return os.path.join(config.CHARTS_DIR, f"{chart_id}.png")

# ── GRÁFICO DE BARRAS HORIZONTALES (para la mayoría de variables) ─────────────
def bar_horizontal(table, title, chart_id, pct_col='Porcentaje válido', small=True):
    """Barras horizontales — tamaño compacto para layout 2 columnas."""
    df = table[table['Respuesta'] != 'Total'].copy()
    df = df.sort_values('Frecuencia', ascending=True).reset_index(drop=True)
    labels = [_clean_label(r) for r in df['Respuesta']]
    values = df['Frecuencia'].tolist()
    pcts   = df[pct_col].tolist() if pct_col in df.columns else [None]*len(values)

    n = len(labels)
    if small:
        fig_w = 4.5
        fig_h = max(1.8, n * 0.45)
    else:
        fig_w = 7.0
        fig_h = max(2.5, n * 0.55)

    fig, ax = plt.subplots(figsize=(fig_w, fig_h))

    # Color principal para todas las barras (estilo del modelo)
    bar_color = BAR_COLOR_MAIN
    bars = ax.barh(
        range(n), values,
        color=bar_color,
        edgecolor='white', linewidth=0.3, height=0.6
    )
    ax.set_yticks(range(n))
    ax.set_yticklabels([_wrap(l, 28 if small else 38) for l in labels], fontsize=7.5)
    ax.set_xlabel('Frecuencia', fontsize=7.5)
    ax.tick_params(axis='x', labelsize=7)

    # Etiquetas
    max_v = max(values) if values else 1
    for bar, p in zip(bars, pcts):
        w = bar.get_width()
        label_txt = f"{int(w)} ({p:.1f}%)" if p is not None else f"{int(w)}"
        ax.text(w + max_v * 0.01, bar.get_y() + bar.get_height()/2,
                label_txt, va='center', ha='left', fontsize=7, color='#333333')

    ax.set_xlim(0, max_v * 1.30)
    ax.spines['bottom'].set_color('#CCCCCC')
    ax.tick_params(left=False)
    plt.tight_layout(pad=0.3)
    path = _chart_path(chart_id)
    fig.savefig(path, dpi=160, bbox_inches='tight', facecolor='white')
    plt.close(fig)
    return path

# ── GRÁFICO NUMÉRICO (histograma simple) ─────────────────────────────────────
def numeric_chart(series_values, title, chart_id):
    """Mini boxplot/histograma para variables numéricas."""
    import pandas as pd
    vals = pd.to_numeric(series_values, errors='coerce').dropna()
    if len(vals) < 2:
        return None

    fig, ax = plt.subplots(figsize=(4.0, 1.8))
    ax.boxplot(vals, vert=False, patch_artist=True,
               boxprops=dict(facecolor=config.COLOR_ACCENT, color=BAR_COLOR_MAIN),
               medianprops=dict(color=BAR_COLOR_MAIN, linewidth=2),
               whiskerprops=dict(color='#888888'),
               capprops=dict(color='#888888'),
               flierprops=dict(marker='o', color='#888888', markersize=3))
    ax.set_yticks([])
    ax.set_xlabel('Valor', fontsize=7.5)
    ax.tick_params(axis='x', labelsize=7)
    ax.spines['left'].set_visible(False)
    ax.spines['top'].set_visible(False)
    ax.spines['right'].set_visible(False)
    plt.tight_layout(pad=0.3)
    path = _chart_path(chart_id)
    fig.savefig(path, dpi=160, bbox_inches='tight', facecolor='white')
    plt.close(fig)
    return path

# ── GRÁFICO RESPUESTA MÚLTIPLE ───────────────────────────────────────────────
def multi_response_bar(table, title, chart_id, n_total, small=False):
    df = table.sort_values('Frecuencia', ascending=True).copy()
    labels = [_clean_label(c) for c in df['Categoría']]
    values = df['Frecuencia'].tolist()
    pcts   = df['% del total'].tolist()

    n = len(labels)
    fig_w = 5.5 if not small else 4.5
    fig_h = max(2.0, n * 0.5)
    fig, ax = plt.subplots(figsize=(fig_w, fig_h))

    bars = ax.barh(
        range(n), pcts,
        color=BAR_COLOR_MAIN,
        edgecolor='white', linewidth=0.3, height=0.6
    )
    ax.set_yticks(range(n))
    ax.set_yticklabels([_wrap(l, 30) for l in labels], fontsize=7.5)
    ax.set_xlabel('% del total de encuestados', fontsize=7.5)

    for bar, v in zip(bars, values):
        w = bar.get_width()
        ax.text(w + 0.3, bar.get_y() + bar.get_height()/2,
                f"{v} ({w:.1f}%)", va='center', ha='left', fontsize=7, color='#333333')

    ax.set_xlim(0, max(pcts) * 1.35 if pcts else 10)
    ax.spines['bottom'].set_color('#CCCCCC')
    ax.tick_params(left=False)
    plt.tight_layout(pad=0.3)
    path = _chart_path(chart_id)
    fig.savefig(path, dpi=160, bbox_inches='tight', facecolor='white')
    plt.close(fig)
    return path

# ── GRÁFICO DE GASTOS (barras horizontales de promedios) ─────────────────────
def gastos_chart(table, title, chart_id):
    """Barras horizontales de promedio de gasto por rubro."""
    df = table.copy()
    df = df.sort_values('Promedio (RD$)', ascending=True).reset_index(drop=True)
    labels = df['Rubro'].tolist()
    values = df['Promedio (RD$)'].tolist()
    pcts   = df['% del total'].tolist()

    n = len(labels)
    fig_w = 6.0
    fig_h = max(2.5, n * 0.40)

    fig, ax = plt.subplots(figsize=(fig_w, fig_h))
    bars = ax.barh(
        range(n), values,
        color=BAR_COLOR_MAIN,
        edgecolor='white', linewidth=0.3, height=0.6
    )
    ax.set_yticks(range(n))
    ax.set_yticklabels([_wrap(l, 30) for l in labels], fontsize=7)
    ax.set_xlabel('Promedio mensual (RD$)', fontsize=7.5)

    max_v = max(values) if values else 1
    for bar, p, pct in zip(bars, values, pcts):
        w = bar.get_width()
        label_txt = f"RD${int(w):,} ({pct:.0f}%)"
        ax.text(w + max_v * 0.01, bar.get_y() + bar.get_height()/2,
                label_txt, va='center', ha='left', fontsize=6.5, color='#333333')

    ax.set_xlim(0, max_v * 1.45)
    ax.spines['bottom'].set_color('#CCCCCC')
    ax.tick_params(left=False)
    plt.tight_layout(pad=0.3)
    path = _chart_path(chart_id)
    fig.savefig(path, dpi=160, bbox_inches='tight', facecolor='white')
    plt.close(fig)
    return path


# ── SELECTOR PRINCIPAL ────────────────────────────────────────────────────────
def choose_and_draw(analysis, chart_id, small=True):
    t = analysis['type']
    question = analysis['question']

    if t == 'multiple_response':
        return multi_response_bar(analysis['table'], question, chart_id,
                                   analysis['n_total'], small=small)
    if t == 'multiselect_expanded':
        return bar_horizontal(analysis['table'], question, chart_id,
                              pct_col='Porcentaje válido', small=small)
    if t == 'gastos_group':
        return gastos_chart(analysis['table'], question, chart_id)
    if t == 'numeric':
        return None
    if t == 'categorical':
        return bar_horizontal(analysis['table'], question, chart_id, small=small)
    return None
