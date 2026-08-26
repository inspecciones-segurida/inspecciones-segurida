#!/usr/bin/env python3
"""
Generador automático de informe diagnóstico social y comercial.
Uso: python generate_report.py
"""
import os, sys, subprocess

# Ensure src is importable
sys.path.insert(0, os.path.join(os.path.dirname(__file__), 'src'))
import config

def ensure_dirs():
    for d in [config.CHARTS_DIR, config.WORD_DIR, config.PDF_DIR, config.VAL_DIR, config.OUTPUT_DIR]:
        os.makedirs(d, exist_ok=True)

def main():
    print("=" * 60)
    print("GENERADOR DE INFORME DIAGNÓSTICO SOCIAL Y COMERCIAL")
    print("=" * 60)

    ensure_dirs()

    # ── PASO 1-4: Cargar datos ────────────────────────────────────────────
    print("\n[1/7] Cargando y normalizando datos del Excel...")
    from src.data_loader import load_all, get_transformations
    hog_df, com_df = load_all()
    transformations = get_transformations()
    print(f"  Hogares : {len(hog_df)} registros, {len(hog_df.columns)} columnas")
    print(f"  Comercios: {len(com_df)} registros, {len(com_df.columns)} columnas")

    # ── PASO 5-9: Analizar variables ──────────────────────────────────────
    print("\n[2/7] Analizando variables...")
    from src.analyzer import (
        analyze_dataframe, CONDITIONAL_HOG, CONDITIONAL_COM,
        MULTI_PREFIXES_HOG, MULTI_PREFIXES_COM,
        MULTISELECT_ENCODED_HOG, MULTISELECT_ENCODED_COM,
    )
    hog_analyses = analyze_dataframe(hog_df, 'hogares', CONDITIONAL_HOG, MULTI_PREFIXES_HOG,
                                     multiselect_encoded_cols=MULTISELECT_ENCODED_HOG)
    com_analyses = analyze_dataframe(com_df, 'comercios', CONDITIONAL_COM, MULTI_PREFIXES_COM,
                                     multiselect_encoded_cols=MULTISELECT_ENCODED_COM)
    print(f"  Hogares : {len(hog_analyses)} variables analizadas")
    print(f"  Comercios: {len(com_analyses)} variables analizadas")

    # ── PASO 10-11: Gráficos ──────────────────────────────────────────────
    print("\n[3/7] Generando gráficos...")
    from src.chart_generator import choose_and_draw
    chart_map = {}
    hog_c = com_c = 0
    for a in hog_analyses:
        if a['type'] == 'numeric':
            continue
        cid = f"H_{hog_c+1:03d}_{a['col'][:30].replace('/', '_').replace(' ', '_')}"
        path = choose_and_draw(a, cid)
        chart_map[('hogares', a['col'])] = path
        if path:
            hog_c += 1
    for a in com_analyses:
        if a['type'] == 'numeric':
            continue
        cid = f"C_{com_c+1:03d}_{a['col'][:30].replace('/', '_').replace(' ', '_')}"
        path = choose_and_draw(a, cid)
        chart_map[('comercios', a['col'])] = path
        if path:
            com_c += 1
    print(f"  Hogares : {hog_c} gráficos generados")
    print(f"  Comercios: {com_c} gráficos generados")

    # ── PASO 12: Interpretaciones ─────────────────────────────────────────
    print("\n[4/7] Generando interpretaciones...")
    from src.interpreter import auto_interpret
    interpret_map = {}
    for a in hog_analyses:
        interpret_map[('hogares', a['col'])] = auto_interpret(a)
    for a in com_analyses:
        interpret_map[('comercios', a['col'])] = auto_interpret(a)

    # ── PASO 13-15: Documento Word ────────────────────────────────────────
    print("\n[5/7] Construyendo documento Word...")
    from src.report_builder import build_doc
    build_doc(hog_analyses, com_analyses, chart_map, interpret_map)

    # ── PASO 16: Validaciones ─────────────────────────────────────────────
    print("\n[6/7] Ejecutando validaciones matemáticas...")
    from src.validator import check_all, write_report, get_issues
    check_all(hog_analyses + com_analyses)
    val_report = write_report(transformations)
    issues = get_issues()
    if issues:
        print(f"  ⚠ {len(issues)} inconsistencia(s) detectada(s) – ver {config.OUTPUT_VAL}")
    else:
        print("  ✓ Sin inconsistencias detectadas")

    # ── PASO 17: Excel de estadísticas ────────────────────────────────────
    print("\n[7/7] Exportando Excel de resultados...")
    from src.stats_exporter import export
    export(hog_analyses, com_analyses, transformations, issues)

    # ── PASO 18: Generar PDF directamente ────────────────────────────────
    print("\nGenerando PDF (ReportLab)...")
    from src.pdf_builder import build_pdf
    build_pdf(hog_analyses, com_analyses, chart_map, interpret_map)

    print("\n" + "=" * 60)
    print("PROCESO COMPLETADO")
    print("=" * 60)
    print(f"  Word : {config.OUTPUT_DOCX}")
    print(f"  PDF  : {config.OUTPUT_PDF}")
    print(f"  Stats: {config.OUTPUT_STATS}")
    print(f"  Validación: {config.OUTPUT_VAL}")
    print(f"  Gráficos  : {config.CHARTS_DIR}/")
    print("=" * 60)


def _convert_to_pdf():
    """Convierte el Word a PDF usando LibreOffice."""
    docx = config.OUTPUT_DOCX
    out_dir = config.PDF_DIR
    if not os.path.exists(docx):
        print("  ✗ Word no encontrado, omitiendo PDF.")
        return
    # Intentar LibreOffice
    for cmd in ['libreoffice', 'libreoffice7.6', 'libreoffice7.5', 'soffice']:
        try:
            result = subprocess.run(
                [cmd, '--headless', '--convert-to', 'pdf', '--outdir', out_dir, docx],
                capture_output=True, text=True, timeout=120
            )
            if result.returncode == 0:
                # Renombrar si necesario
                base = os.path.splitext(os.path.basename(docx))[0]
                generated = os.path.join(out_dir, base + '.pdf')
                if generated != config.OUTPUT_PDF and os.path.exists(generated):
                    os.rename(generated, config.OUTPUT_PDF)
                print(f"  ✓ PDF guardado: {config.OUTPUT_PDF}")
                return
        except (FileNotFoundError, subprocess.TimeoutExpired):
            continue
    print("  ⚠ LibreOffice no disponible. PDF no generado.")
    print("    Instale LibreOffice para conversión automática.")


if __name__ == '__main__':
    main()
