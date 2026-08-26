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
    'font.size': 9,
    'axes.spines.top': False,
    'axes.spines.right': False,
    'axes.grid': True,
    'axes.grid.axis': 'x',
    'grid.color': config.COLOR_GRID,
    'grid.linewidth': 0.5,
    'figure.facecolor': 'white',
    'axes.facecolor': 'white',
})

BAR_COLORS = config.BAR_COLORS

def _wrap(label, width=30):
    return '\n'.join(textwrap.wrap(str(label), width))

def _clean_label(label):
    """Quita prefijos de opción tipo '1. ', '2. '."""
    import re
    return re.sub(r'^\d+[\.\)]\s*', '', str(label)).strip()

def _chart_path(chart_id):
    path = os.path.join(config.CHARTS_DIR, f"{chart_id}.png")
    return path

def bar_horizontal(table, title, chart_id, xlabel="Frecuencia", pct_col='Porcentaje válido'):
    """Barras horizontales para variables categóricas."""
    df = table[table['Respuesta'] != 'Total'].copy()
    df = df.sort_values('Frecuencia', ascending=True)
    labels = [_clean_label(r) for r in df['Respuesta']]
    values = df['Frecuencia'].tolist()
    pcts   = df[pct_col].tolist() if pct_col in df.columns else [None]*len(values)

    n = len(labels)
    height = max(2.5, n * 0.55)
    fig, ax = plt.subplots(figsize=(8, height))

    bars = ax.barh(
        range(n), values,
        color=[BAR_COLORS[i % len(BAR_COLORS)] for i in range(n)],
        edgecolor='white', linewidth=0.5, height=0.65
    )
    ax.set_yticks(range(n))
    ax.set_yticklabels([_wrap(l, 35) for l in labels], fontsize=8.5)
    ax.set_xlabel(xlabel, fontsize=9)

    # Etiquetas de valor
    for i, (bar, p) in enumerate(zip(bars, pcts)):
        w = bar.get_width()
        label = f"{int(w)}" if p is None else f"{int(w)}  ({p}%)"
        ax.text(w + max(values)*0.01, bar.get_y() + bar.get_height()/2,
                label, va='center', ha='left', fontsize=8, color=config.COLOR_TEXT)

    ax.set_xlim(0, max(values) * 1.25)
    ax.set_title(_wrap(title, 70), fontsize=10, color=config.COLOR_PRIMARY,
                 fontweight='bold', pad=10, loc='left')
    ax.text(1, -0.05, f"Fuente: {config.INSTITUTION} – {config.PROJECT_NAME}",
            transform=ax.transAxes, fontsize=7, color='gray', ha='right')
    plt.tight_layout()
    path = _chart_path(chart_id)
    fig.savefig(path, dpi=150, bbox_inches='tight')
    plt.close(fig)
    return path

def bar_vertical(table, title, chart_id, ylabel="Frecuencia", pct_col='Porcentaje válido'):
    """Barras verticales."""
    df = table[table['Respuesta'] != 'Total'].copy()
    labels = [_clean_label(r) for r in df['Respuesta']]
    values = df['Frecuencia'].tolist()
    pcts   = df[pct_col].tolist() if pct_col in df.columns else [None]*len(values)

    n = len(labels)
    fig, ax = plt.subplots(figsize=(max(5, n*1.2), 4.5))

    bars = ax.bar(
        range(n), values,
        color=[BAR_COLORS[i % len(BAR_COLORS)] for i in range(n)],
        edgecolor='white', linewidth=0.5, width=0.65
    )
    ax.set_xticks(range(n))
    ax.set_xticklabels([_wrap(l, 18) for l in labels], fontsize=8.5, ha='center')
    ax.set_ylabel(ylabel, fontsize=9)
    ax.grid(axis='y', color=config.COLOR_GRID, linewidth=0.5)
    ax.grid(axis='x', visible=False)

    for bar, p in zip(bars, pcts):
        h = bar.get_height()
        label = f"{int(h)}" if p is None else f"{int(h)}\n({p}%)"
        ax.text(bar.get_x() + bar.get_width()/2, h + max(values)*0.01,
                label, va='bottom', ha='center', fontsize=8, color=config.COLOR_TEXT)

    ax.set_ylim(0, max(values) * 1.20)
    ax.set_title(_wrap(title, 70), fontsize=10, color=config.COLOR_PRIMARY,
                 fontweight='bold', pad=10, loc='left')
    ax.text(1, -0.12, f"Fuente: {config.INSTITUTION} – {config.PROJECT_NAME}",
            transform=ax.transAxes, fontsize=7, color='gray', ha='right')
    plt.tight_layout()
    path = _chart_path(chart_id)
    fig.savefig(path, dpi=150, bbox_inches='tight')
    plt.close(fig)
    return path

def multi_response_bar(table, title, chart_id, n_total):
    """Barras horizontales para respuesta múltiple (% sobre total encuestados)."""
    df = table.sort_values('Frecuencia', ascending=True).copy()
    labels = [_clean_label(c) for c in df['Categoría']]
    values = df['Frecuencia'].tolist()
    pcts   = df['% del total'].tolist()

    n = len(labels)
    height = max(2.5, n * 0.55)
    fig, ax = plt.subplots(figsize=(8, height))

    bars = ax.barh(
        range(n), pcts,
        color=[BAR_COLORS[i % len(BAR_COLORS)] for i in range(n)],
        edgecolor='white', linewidth=0.5, height=0.65
    )
    ax.set_yticks(range(n))
    ax.set_yticklabels([_wrap(l, 35) for l in labels], fontsize=8.5)
    ax.set_xlabel("% del total de encuestados", fontsize=9)

    for i, (bar, v) in enumerate(zip(bars, values)):
        w = bar.get_width()
        ax.text(w + 0.5, bar.get_y() + bar.get_height()/2,
                f"{v}  ({w}%)", va='center', ha='left', fontsize=8, color=config.COLOR_TEXT)

    ax.set_xlim(0, max(pcts) * 1.30)
    note = f"Nota: Respuesta múltiple – los % no suman 100%. N total = {n_total}"
    ax.set_title(_wrap(title, 70), fontsize=10, color=config.COLOR_PRIMARY,
                 fontweight='bold', pad=10, loc='left')
    ax.text(0, -0.08, note, transform=ax.transAxes, fontsize=7, color='gray')
    ax.text(1, -0.08, f"Fuente: {config.INSTITUTION} – {config.PROJECT_NAME}",
            transform=ax.transAxes, fontsize=7, color='gray', ha='right')
    plt.tight_layout()
    path = _chart_path(chart_id)
    fig.savefig(path, dpi=150, bbox_inches='tight')
    plt.close(fig)
    return path

def choose_and_draw(analysis, chart_id):
    """Selecciona tipo de gráfico y lo genera."""
    t = analysis['type']
    question = analysis['question']

    if t == 'multiple_response':
        return multi_response_bar(analysis['table'], question, chart_id, analysis['n_total'])

    if t == 'numeric':
        return None  # Sin gráfico para numéricas (solo estadísticos)

    if t == 'categorical':
        tbl = analysis['table']
        n_cats = len(tbl) - 1  # excluir fila Total
        if n_cats <= 6:
            return bar_horizontal(tbl, question, chart_id)
        else:
            return bar_horizontal(tbl, question, chart_id)

    return None
