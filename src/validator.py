"""Valida consistencia matemática de tablas de frecuencia."""
import pandas as pd
import os, sys
sys.path.insert(0, os.path.dirname(os.path.dirname(os.path.abspath(__file__))))
import config

_issues = []

def check_categorical(analysis):
    tbl = analysis['table']
    col = analysis['col']
    n_valid_stated = analysis['n_valid']
    rows = tbl[tbl['Respuesta'] != 'Total']
    sum_freq = rows['Frecuencia'].sum()
    sum_pct  = rows['Porcentaje válido'].sum()

    if abs(sum_freq - n_valid_stated) > 1:
        _issues.append(
            f"INCONSISTENCIA: '{col}' – suma de frecuencias ({sum_freq}) "
            f"≠ n_valid ({n_valid_stated})."
        )
    if abs(sum_pct - 100.0) > 1.5:
        _issues.append(
            f"INCONSISTENCIA: '{col}' – suma de porcentajes ({sum_pct:.1f}%) "
            f"no aproxima 100%."
        )

def check_all(all_analyses):
    for a in all_analyses:
        if a['type'] == 'categorical':
            check_categorical(a)

def write_report(transformations):
    os.makedirs(config.VAL_DIR, exist_ok=True)
    lines = ["=" * 60, "INFORME DE VALIDACIÓN", "=" * 60, ""]
    lines.append("── TRANSFORMACIONES APLICADAS ──")
    for t in transformations:
        lines.append(f"  {t}")
    lines.append("")
    lines.append("── INCONSISTENCIAS DETECTADAS ──")
    if _issues:
        for i in _issues:
            lines.append(f"  {i}")
    else:
        lines.append("  Ninguna inconsistencia detectada.")
    content = "\n".join(lines)
    with open(config.OUTPUT_VAL, 'w', encoding='utf-8') as f:
        f.write(content)
    return content

def get_issues():
    return list(_issues)
