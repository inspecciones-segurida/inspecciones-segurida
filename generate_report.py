#!/usr/bin/env python3
"""
Generador automático del informe «Diagnóstico social y comercial».

Uso:
    python generate_report.py            # flujo completo (Word + PDF + Excel + validación)
    python generate_report.py --no-pdf   # sin conversión a PDF

Todo valor del informe se calcula desde los Excel configurados en config.py.
"""
import os
import shutil
import sys

sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
import config  # noqa: E402
from src.utils import Log  # noqa: E402


def step(n, text):
    print(f"\n[PASO {n:>2}] {text}")


def main(make_pdf=True):
    print("=" * 70)
    print("GENERADOR DE INFORME – DIAGNÓSTICO SOCIAL Y COMERCIAL")
    print("=" * 70)
    for d in (config.OUTPUT_DIR, config.VAL_DIR):
        os.makedirs(d, exist_ok=True)
    if os.path.isdir(config.CHARTS_DIR):
        shutil.rmtree(config.CHARTS_DIR)
    os.makedirs(config.CHARTS_DIR)

    from src.loader import load_population, data_quality_checks, detect_lot
    from src.analyzer import analyze_population, cross_checks
    from src import charts, interpreter, conclusions, validator, stats_exporter, profiler
    from src.docx_builder import ReportBuilder, default_report_date

    step(1, "Estructura del documento modelo: plantilla codificada en src/docx_builder.py"
         + (f" (modelo PDF disponible: {config.MODEL_PDF})" if os.path.exists(config.MODEL_PDF) else ""))

    step(3, "Lectura de Excel y detección de hojas")
    populations = {}
    for pop in ("hogares", "comercios"):
        path = config.HOUSEHOLDS_FILE if pop == "hogares" else config.BUSINESSES_FILE
        if not path or not os.path.exists(path):
            print(f"  ⚠ No se encontró el archivo de {pop}: {path}")
            continue
        df, info = load_population(pop)
        info["df"] = df
        data_quality_checks(df, info)
        cross_checks(df, pop)
        populations[pop] = (None, info)
        print(f"  {pop:<10} {info['file']} · hoja «{info['sheet']}» · {info['n_rows']} registros · {info['n_cols']} columnas")

    lot = config.LOT or detect_lot([p[1]["df"] for p in populations.values()])
    config.LOT = lot
    report_date = config.REPORT_DATE or default_report_date()

    step(5, "Detección, clasificación y análisis de variables (pasos 5–9)")
    for pop, (_, info) in list(populations.items()):
        vars_ = analyze_population(info["df"], info)
        populations[pop] = (vars_, info)
        kinds = {}
        for v in vars_:
            kinds[v["kind"]] = kinds.get(v["kind"], 0) + 1
        print(f"  {pop:<10} {len(vars_)} variables · {kinds} · condicionadas: "
              f"{sum(1 for v in vars_ if v.get('filter'))}")

    step(11, "Generación de gráficos")
    chart_map = {}
    for pop, (vars_, _) in populations.items():
        pre, k = ("H" if pop == "hogares" else "C"), 0
        for v in vars_:
            if v["kind"] == "empty":
                continue
            k += 1
            v["chart_id"] = f"Gráfico {pre}-{k}"
            chart_map[(pop, v["key"])] = charts.draw(v, v["chart_id"])
        print(f"  {pop:<10} {k} gráficos")

    step(12, "Interpretaciones automáticas")
    interp = {(pop, v["key"]): interpreter.interpret(v)
              for pop, (vars_, _) in populations.items() for v in vars_}

    step(13, "Conclusiones y hallazgos")
    concl = {pop: conclusions.build_conclusions(vars_, pop) for pop, (vars_, _) in populations.items()}
    findings = [f for _, (vars_, _) in populations.items() for f in conclusions.key_findings(vars_)]
    print(f"  {sum(len(c) for c in concl.values())} conclusiones · {len(findings)} hallazgos destacados")

    step(16, "Validaciones matemáticas")
    checks = validator.check_all(populations, interp)
    errs = validator.write_report(populations, config.OUTPUT_VAL, None)
    print(f"  {len(checks)} controles · {len(errs)} errores · {len(Log.issues)} observaciones en los datos")
    if errs:
        for e in errs[:20]:
            print(f"   ✗ {e['Pregunta']} – {e['Control']}: {e['Detalle']}")
        print("  ✗ Hay errores de control matemático: el informe NO se genera.")
        sys.exit(1)

    profiler.write(populations, config.OUTPUT_DIAG)
    stats_exporter.export(populations, checks, findings, config.OUTPUT_STATS)
    print(f"  Excel de resultados: {config.OUTPUT_STATS}")

    step(14, "Construcción del documento Word")
    ReportBuilder(populations, interp, concl, findings, checks).build(chart_map, config.OUTPUT_DOCX, lot, report_date)

    if make_pdf:
        step(15, "Actualización del índice y conversión a PDF (LibreOffice)")
        from src import pdf_export, visual_check
        pdf_export.convert(config.OUTPUT_DOCX, config.OUTPUT_PDF)
        step(17, "Revisión visual y controles de paginación")
        res = visual_check.run(config.OUTPUT_PDF)
        print(f"  {res['pages']} páginas · hojas de contacto en {config.PREVIEW_DIR}")
        for i in res["layout_issues"]:
            print(f"   ⚠ {i}")
        with open(config.OUTPUT_VAL, "a", encoding="utf-8") as f:
            f.write("\n6. CONTROLES DE PAGINACIÓN DEL PDF\n")
            f.write(f"   Páginas: {res['pages']}\n")
            for i in res["layout_issues"] or ["Sin observaciones."]:
                f.write(f"   • {i}\n")

    print("\n" + "=" * 70)
    print("PROCESO COMPLETADO")
    for label, p in [("Word", config.OUTPUT_DOCX), ("PDF", config.OUTPUT_PDF), ("Estadísticas", config.OUTPUT_STATS),
                     ("Validación", config.OUTPUT_VAL), ("Diagnóstico", config.OUTPUT_DIAG), ("Gráficos", config.CHARTS_DIR)]:
        print(f"  {label:<13}: {os.path.relpath(p, config.BASE_DIR)}")
    print("=" * 70)


if __name__ == "__main__":
    main(make_pdf="--no-pdf" not in sys.argv)
