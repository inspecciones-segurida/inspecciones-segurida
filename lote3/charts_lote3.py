#!/usr/bin/env python3
"""Gráficos del informe Lote 3 – mismo estilo que el informe de referencia (barras horizontales azul institucional)."""
import json, sys, os, textwrap
import matplotlib
matplotlib.use('Agg')
import matplotlib.pyplot as plt
from matplotlib.ticker import MaxNLocator

BAR = '#1E4A71'      # color de barras muestreado del informe de referencia
GRID = '#E3E3E3'
TXT = '#222222'
plt.rcParams['font.family'] = 'DejaVu Sans'


def money(v, dec=0):
    return f'RD${v:,.{dec}f}'


def hbar(labels, values, annots, title, path, xlabel=None):
    k = len(labels)
    h = max(2.4, 0.58 * k + 1.25)
    fig, ax = plt.subplots(figsize=(9.0, h), dpi=200)
    wl = ['\n'.join(textwrap.wrap(l, 30)) for l in labels]
    y = list(range(k))[::-1]
    ax.barh(y, values, height=0.6, color=BAR, zorder=2)
    vmax = max(values) if max(values) > 0 else 1
    for yi, v, a in zip(y, values, annots):
        ax.text(v + vmax * 0.012, yi, a, va='center', ha='left', fontsize=14, color="#333333", zorder=4)
    ax.set_yticks(y)
    ax.set_yticklabels(wl, fontsize=14, color=TXT)
    ax.set_xlim(0, vmax * 1.28)
    ax.xaxis.set_major_locator(MaxNLocator(nbins=6, integer=True))
    ax.tick_params(axis='x', labelsize=13, colors=TXT)
    ax.tick_params(axis='y', length=0)
    ax.grid(axis='x', color=GRID, linewidth=1, zorder=3)
    ax.set_axisbelow(False)
    for s in ('top', 'right', 'left'):
        ax.spines[s].set_visible(False)
    ax.spines['bottom'].set_color('#BBBBBB')
    ax.set_ylim(-0.6, k - 0.4)
    ax.set_title(title, fontsize=16, color=TXT, pad=10)
    if xlabel:
        ax.set_xlabel(xlabel, fontsize=12, color=TXT)
    if xlabel and 'RD$' in xlabel:
        ax.xaxis.set_major_formatter(matplotlib.ticker.FuncFormatter(lambda v, p: f'{v:,.0f}'))
    fig.tight_layout()
    fig.savefig(path, dpi=200, facecolor='white')
    plt.close(fig)
    return h


def make(it, path):
    n = it['n']
    if it['kind'] == 'gastos':
        rows = [r for r in it['rows'] if r['n'] > 0]
        rows = sorted(rows, key=lambda r: -r['media'])
        return hbar([r['rubro'] for r in rows], [r['media'] for r in rows],
                    [f"{money(r['media'], 1)} (n={r['n']})" for r in rows],
                    it['chart_title'], path, xlabel='Promedio mensual (RD$)')
    if it['kind'] == 'ranges':
        labs = [r[0] for r in it['rows']]; vals = [r[3] for r in it['rows']]
        ann = [f'{r[3]} ({r[4]:.2f}%)' for r in it['rows']]
        return hbar(labs, vals, ann, f"{it['chart_title']} (N={n})", path)
    labs = [r[0] for r in it['rows']]; vals = [r[1] for r in it['rows']]
    ann = [f'{r[1]} ({r[2]:.2f}%)' for r in it['rows']]
    return hbar(labs, vals, ann, f"{it['chart_title']} (N={n})", path)


if __name__ == '__main__':
    d = json.load(open(sys.argv[1]))
    out = sys.argv[2]
    os.makedirs(out, exist_ok=True)
    for pop, pre in (('hogares', 'H'), ('comercios', 'C')):
        for it in d['items'][pop]:
            p = os.path.join(out, f"{pre}_{it['num']}.png")
            make(it, p)
    print('charts ok')
